#include "IpcServer.hpp"

#include "IpcHost.hpp"
#include "IpcProtocol.hpp"

#include <aclapi.h>
#include <sddl.h>
#include <wincodec.h>
#include <wrl/client.h>

#include <array>
#include <cstdlib>
#include <string>

#include "nlohmann/json.hpp"

#ifndef PCKVM_VERSION
#define PCKVM_VERSION "dev"
#endif

using json = nlohmann::json;
using Microsoft::WRL::ComPtr;
namespace ipc = pckvm::ipc;

namespace {

void logIpc(const std::string& msg) {
    OutputDebugStringA(("[Ipc] " + msg + "\n").c_str());
}

std::wstring widen(const std::string& s) {
    if (s.empty()) return {};
    int n = MultiByteToWideChar(CP_UTF8, 0, s.data(), static_cast<int>(s.size()), nullptr, 0);
    std::wstring w(static_cast<std::size_t>(n), L'\0');
    MultiByteToWideChar(CP_UTF8, 0, s.data(), static_cast<int>(s.size()), w.data(), n);
    return w;
}

std::string narrow(const std::wstring& w) {
    if (w.empty()) return {};
    int n = WideCharToMultiByte(CP_UTF8, 0, w.data(), static_cast<int>(w.size()), nullptr, 0, nullptr, nullptr);
    std::string s(static_cast<std::size_t>(n), '\0');
    WideCharToMultiByte(CP_UTF8, 0, w.data(), static_cast<int>(w.size()), s.data(), n, nullptr, nullptr);
    return s;
}

// ---- explicit DACL: current user + SYSTEM only (RV4) ----------------------
// Owns the descriptor/ACL/SID buffers for the lifetime of the server.
class PipeSecurity {
public:
    bool build() {
        // Current user's SID from the process token.
        HANDLE token = nullptr;
        if (!OpenProcessToken(GetCurrentProcess(), TOKEN_QUERY, &token)) return false;
        DWORD len = 0;
        GetTokenInformation(token, TokenUser, nullptr, 0, &len);
        userBuf_.resize(len);
        BOOL ok = GetTokenInformation(token, TokenUser, userBuf_.data(), len, &len);
        CloseHandle(token);
        if (!ok) return false;
        PSID userSid = reinterpret_cast<TOKEN_USER*>(userBuf_.data())->User.Sid;

        // Local System well-known SID.
        if (!ConvertStringSidToSidA("S-1-5-18", &systemSid_)) return false;

        EXPLICIT_ACCESSW ea[2] = {};
        ea[0].grfAccessPermissions = FILE_ALL_ACCESS;
        ea[0].grfAccessMode = SET_ACCESS;
        ea[0].grfInheritance = NO_INHERITANCE;
        ea[0].Trustee.TrusteeForm = TRUSTEE_IS_SID;
        ea[0].Trustee.TrusteeType = TRUSTEE_IS_USER;
        ea[0].Trustee.ptstrName = reinterpret_cast<LPWSTR>(userSid);

        ea[1].grfAccessPermissions = FILE_ALL_ACCESS;
        ea[1].grfAccessMode = SET_ACCESS;
        ea[1].grfInheritance = NO_INHERITANCE;
        ea[1].Trustee.TrusteeForm = TRUSTEE_IS_SID;
        ea[1].Trustee.TrusteeType = TRUSTEE_IS_WELL_KNOWN_GROUP;
        ea[1].Trustee.ptstrName = reinterpret_cast<LPWSTR>(systemSid_);

        if (SetEntriesInAclW(2, ea, nullptr, &acl_) != ERROR_SUCCESS) return false;

        sd_ = static_cast<PSECURITY_DESCRIPTOR>(LocalAlloc(LPTR, SECURITY_DESCRIPTOR_MIN_LENGTH));
        if (!sd_ || !InitializeSecurityDescriptor(sd_, SECURITY_DESCRIPTOR_REVISION)) return false;
        if (!SetSecurityDescriptorDacl(sd_, TRUE, acl_, FALSE)) return false;

        sa_.nLength = sizeof(sa_);
        sa_.lpSecurityDescriptor = sd_;
        sa_.bInheritHandle = FALSE;
        return true;
    }

    SECURITY_ATTRIBUTES* attributes() { return &sa_; }

    ~PipeSecurity() {
        if (acl_) LocalFree(acl_);
        if (sd_) LocalFree(sd_);
        if (systemSid_) LocalFree(systemSid_);
    }

private:
    std::vector<BYTE> userBuf_;
    PSID systemSid_ = nullptr;
    PACL acl_ = nullptr;
    PSECURITY_DESCRIPTOR sd_ = nullptr;
    SECURITY_ATTRIBUTES sa_{};
};

// ---- overlapped wait that also honors the stop event ----------------------
enum class WaitOutcome { Completed, Stop, Timeout, Failed };

// Waits for `ov` to finish or for the stop event to fire. On stop/timeout the
// pending op is cancelled and drained. On completion, `bytes`/`lastErr` describe
// the result (lastErr can be ERROR_MORE_DATA for a partial message-mode read).
WaitOutcome waitOp(HANDLE pipe, OVERLAPPED* ov, HANDLE stopEvent, DWORD timeoutMs,
                   DWORD& bytes, DWORD& lastErr) {
    HANDLE handles[2] = {ov->hEvent, stopEvent};
    DWORD w = WaitForMultipleObjects(2, handles, FALSE, timeoutMs);
    if (w == WAIT_OBJECT_0 + 1) {
        CancelIoEx(pipe, ov);
        GetOverlappedResult(pipe, ov, &bytes, TRUE);
        return WaitOutcome::Stop;
    }
    if (w == WAIT_TIMEOUT) {
        CancelIoEx(pipe, ov);
        GetOverlappedResult(pipe, ov, &bytes, TRUE);
        return WaitOutcome::Timeout;
    }
    if (w != WAIT_OBJECT_0) {  // WAIT_FAILED (e.g. a bad event handle)
        lastErr = GetLastError();
        CancelIoEx(pipe, ov);
        GetOverlappedResult(pipe, ov, &bytes, TRUE);
        return WaitOutcome::Failed;
    }
    BOOL ok = GetOverlappedResult(pipe, ov, &bytes, FALSE);
    lastErr = ok ? ERROR_SUCCESS : GetLastError();
    return WaitOutcome::Completed;
}

// ---- WIC screenshot encoding ----------------------------------------------
struct EncodeParams {
    bool jpeg = false;
    int quality = 85;
    int maxEdge = 1568;
    bool full = false;
    bool hasRegion = false;
    UINT rx = 0, ry = 0, rw = 0, rh = 0;
};

struct EncodeResult {
    UINT outWidth = 0, outHeight = 0;   // dimensions of the written image
    UINT srcWidth = 0, srcHeight = 0;   // the region that was captured (full frame if no crop)
    UINT offsetX = 0, offsetY = 0;      // top-left of that region in native target pixels
};

HRESULT encodeFrame(const IpcFrame& f, const EncodeParams& p, const std::wstring& path,
                    EncodeResult& outMeta) {
    ComPtr<IWICImagingFactory> factory;
    HRESULT hr = CoCreateInstance(CLSID_WICImagingFactory, nullptr, CLSCTX_INPROC_SERVER,
                                  IID_PPV_ARGS(&factory));
    if (FAILED(hr)) return hr;

    ComPtr<IWICBitmap> bitmap;
    // The capture buffer is 32-bit but the 4th byte is undefined padding (RGB32/BGRX),
    // NOT a real alpha channel. Declaring the source as 32bppBGR (the opaque X-variant)
    // makes WIC ignore that byte and treat the image as fully opaque, so a driver that
    // zero-fills the padding does not produce a transparent (blank) screenshot.
    hr = factory->CreateBitmapFromMemory(
        f.width, f.height, GUID_WICPixelFormat32bppBGR, f.stride,
        static_cast<UINT>(f.bgra.size()), const_cast<BYTE*>(f.bgra.data()), &bitmap);
    if (FAILED(hr)) return hr;

    ComPtr<IWICBitmapSource> source;
    hr = bitmap.As(&source);
    if (FAILED(hr)) return hr;

    UINT curW = f.width, curH = f.height;

    // Optional crop to a region.
    if (p.hasRegion && p.rw > 0 && p.rh > 0 &&
        p.rx + p.rw <= curW && p.ry + p.rh <= curH) {
        ComPtr<IWICBitmapClipper> clipper;
        hr = factory->CreateBitmapClipper(&clipper);
        if (FAILED(hr)) return hr;
        WICRect rc{static_cast<INT>(p.rx), static_cast<INT>(p.ry),
                   static_cast<INT>(p.rw), static_cast<INT>(p.rh)};
        hr = clipper->Initialize(source.Get(), &rc);
        if (FAILED(hr)) return hr;
        source.Reset();
        clipper.As(&source);
        curW = p.rw;
        curH = p.rh;
        outMeta.offsetX = p.rx;
        outMeta.offsetY = p.ry;
    }

    // Record the pre-scale source size (cropped region, or full frame) and the offset,
    // so the caller can map image pixels back to native target coordinates.
    outMeta.srcWidth = curW;
    outMeta.srcHeight = curH;

    // Optional downscale to fit maxEdge on the long side.
    if (!p.full && p.maxEdge > 0) {
        const UINT longEdge = curW > curH ? curW : curH;
        if (longEdge > static_cast<UINT>(p.maxEdge)) {
            const double s = static_cast<double>(p.maxEdge) / static_cast<double>(longEdge);
            UINT nw = static_cast<UINT>(curW * s + 0.5);
            UINT nh = static_cast<UINT>(curH * s + 0.5);
            if (nw < 1) nw = 1;
            if (nh < 1) nh = 1;
            ComPtr<IWICBitmapScaler> scaler;
            hr = factory->CreateBitmapScaler(&scaler);
            if (FAILED(hr)) return hr;
            hr = scaler->Initialize(source.Get(), nw, nh, WICBitmapInterpolationModeFant);
            if (FAILED(hr)) return hr;
            source.Reset();
            scaler.As(&source);
            curW = nw;
            curH = nh;
        }
    }

    ComPtr<IWICStream> stream;
    hr = factory->CreateStream(&stream);
    if (FAILED(hr)) return hr;
    hr = stream->InitializeFromFilename(path.c_str(), GENERIC_WRITE);
    if (FAILED(hr)) return hr;

    ComPtr<IWICBitmapEncoder> encoder;
    hr = factory->CreateEncoder(p.jpeg ? GUID_ContainerFormatJpeg : GUID_ContainerFormatPng,
                                nullptr, &encoder);
    if (FAILED(hr)) return hr;
    hr = encoder->Initialize(stream.Get(), WICBitmapEncoderNoCache);
    if (FAILED(hr)) return hr;

    ComPtr<IWICBitmapFrameEncode> frame;
    ComPtr<IPropertyBag2> props;
    hr = encoder->CreateNewFrame(&frame, &props);
    if (FAILED(hr)) return hr;

    if (p.jpeg && props) {
        PROPBAG2 opt{};
        opt.pstrName = const_cast<wchar_t*>(L"ImageQuality");
        VARIANT v{};
        v.vt = VT_R4;
        v.fltVal = static_cast<float>(p.quality < 1 ? 1 : (p.quality > 100 ? 100 : p.quality)) / 100.0f;
        props->Write(1, &opt, &v);
    }
    hr = frame->Initialize(props.Get());
    if (FAILED(hr)) return hr;
    hr = frame->SetSize(curW, curH);
    if (FAILED(hr)) return hr;
    // Opaque 24-bit output — no alpha channel, so the screenshot can never read as
    // transparent regardless of the source padding byte.
    WICPixelFormatGUID fmt = GUID_WICPixelFormat24bppBGR;
    frame->SetPixelFormat(&fmt);

    hr = frame->WriteSource(source.Get(), nullptr);
    if (FAILED(hr)) return hr;
    hr = frame->Commit();
    if (FAILED(hr)) return hr;
    hr = encoder->Commit();
    if (FAILED(hr)) return hr;

    outMeta.outWidth = curW;
    outMeta.outHeight = curH;
    return S_OK;
}

// Small helpers to read forwarded params (client sends flag values as strings).
std::string paramStr(const json& params, const char* key, const std::string& def = {}) {
    if (params.contains(key) && params[key].is_string()) return params[key].get<std::string>();
    return def;
}
bool paramBool(const json& params, const char* key) {
    if (!params.contains(key)) return false;
    if (params[key].is_boolean()) return params[key].get<bool>();
    if (params[key].is_string()) {
        std::string v = params[key].get<std::string>();
        return v == "1" || v == "true" || v == "on" || v == "yes";
    }
    return false;
}
long paramLong(const json& params, const char* key, long def) {
    std::string s = paramStr(params, key);
    if (s.empty()) return def;
    return std::strtol(s.c_str(), nullptr, 10);
}

// Split a comma-separated flag value (e.g. "left,right") into trimmed tokens.
std::vector<std::string> splitCsv(const std::string& s) {
    std::vector<std::string> out;
    std::size_t start = 0;
    while (start <= s.size()) {
        std::size_t comma = s.find(',', start);
        std::string tok = s.substr(start, comma == std::string::npos ? std::string::npos : comma - start);
        // trim spaces
        while (!tok.empty() && tok.front() == ' ') tok.erase(tok.begin());
        while (!tok.empty() && tok.back() == ' ') tok.pop_back();
        if (!tok.empty()) out.push_back(tok);
        if (comma == std::string::npos) break;
        start = comma + 1;
    }
    return out;
}

}  // namespace

// ---- IpcServer ------------------------------------------------------------

IpcServer::IpcServer(IpcHost& host, std::string instance, unsigned long sessionId)
    : host_(host), instance_(std::move(instance)), sessionId_(sessionId) {
    pipePath_ = ipc::PipePath(sessionId_, instance_);
}

IpcServer::~IpcServer() { stop(); }

bool IpcServer::start() {
    if (running_.load()) return true;

    static PipeSecurity security;  // built once; buffers live for process lifetime
    static bool securityReady = security.build();
    if (!securityReady) {
        logIpc("failed to build pipe DACL; refusing to start");
        return false;
    }

    stopEvent_ = CreateEventA(nullptr, TRUE, FALSE, nullptr);
    if (!stopEvent_) return false;

    for (std::size_t i = 0; i < kPipeInstances; ++i) {
        DWORD openMode = PIPE_ACCESS_DUPLEX | FILE_FLAG_OVERLAPPED;
        // The first instance claims the name exclusively. Without this, a process that
        // pre-created a pipe of the same name would own its security descriptor, and our
        // CreateNamedPipe would silently *attach* under that foreign DACL — bypassing the
        // user+SYSTEM restriction entirely. With the flag, creating an already-owned name
        // fails, so we detect the collision and refuse to start instead.
        if (i == 0) openMode |= FILE_FLAG_FIRST_PIPE_INSTANCE;
        HANDLE pipe = CreateNamedPipeA(
            pipePath_.c_str(),
            openMode,
            PIPE_TYPE_MESSAGE | PIPE_READMODE_MESSAGE | PIPE_WAIT | PIPE_REJECT_REMOTE_CLIENTS,
            static_cast<DWORD>(kPipeInstances),
            static_cast<DWORD>(ipc::kMaxMessageBytes),
            static_cast<DWORD>(ipc::kMaxMessageBytes),
            0, security.attributes());
        if (pipe == INVALID_HANDLE_VALUE) {
            const DWORD e = GetLastError();
            if (i == 0 && (e == ERROR_ACCESS_DENIED || e == ERROR_PIPE_BUSY || e == ERROR_ALREADY_EXISTS)) {
                logIpc("pipe '" + pipePath_ + "' already exists (another instance or a squatter); refusing to start");
            } else {
                logIpc("CreateNamedPipe failed (win32 " + std::to_string(e) + ")");
            }
            stop();
            return false;
        }
        pipes_.push_back(pipe);
    }

    running_.store(true);
    for (std::size_t i = 0; i < pipes_.size(); ++i) {
        workers_.emplace_back([this, i]() { workerLoop(i); });
    }
    logIpc("listening on " + pipePath_);
    return true;
}

void IpcServer::stop() {
    if (stopEvent_) SetEvent(stopEvent_);
    running_.store(false);
    for (HANDLE p : pipes_) {
        if (p != INVALID_HANDLE_VALUE) CancelIoEx(p, nullptr);
    }
    for (auto& t : workers_) {
        if (t.joinable()) t.join();
    }
    workers_.clear();
    for (HANDLE p : pipes_) {
        if (p != INVALID_HANDLE_VALUE) {
            DisconnectNamedPipe(p);
            CloseHandle(p);
        }
    }
    pipes_.clear();
    if (stopEvent_) {
        CloseHandle(stopEvent_);
        stopEvent_ = nullptr;
    }
}

void IpcServer::workerLoop(std::size_t index) {
    CoInitializeEx(nullptr, COINIT_MULTITHREADED);
    HANDLE pipe = pipes_[index];
    HANDLE opEvent = CreateEventA(nullptr, TRUE, FALSE, nullptr);
    if (!opEvent) {
        // Without an event we cannot do overlapped waits; exit rather than busy-spin.
        logIpc("worker could not create its event; exiting");
        CoUninitialize();
        return;
    }

    while (running_.load()) {
        // ---- wait for a client ----
        OVERLAPPED ov{};
        ov.hEvent = opEvent;
        ResetEvent(opEvent);
        BOOL connected = ConnectNamedPipe(pipe, &ov);
        DWORD err = GetLastError();
        if (!connected && err == ERROR_IO_PENDING) {
            DWORD bytes = 0, e2 = 0;
            WaitOutcome wo = waitOp(pipe, &ov, stopEvent_, INFINITE, bytes, e2);
            if (wo == WaitOutcome::Stop) break;
            if (wo != WaitOutcome::Completed) { DisconnectNamedPipe(pipe); continue; }
        } else if (!connected && err != ERROR_PIPE_CONNECTED) {
            if (!running_.load()) break;
            DisconnectNamedPipe(pipe);
            continue;
        }

        // ---- read one message (grow on ERROR_MORE_DATA) ----
        std::string request;
        bool readOk = true;
        for (;;) {
            std::array<char, 8192> chunk{};
            OVERLAPPED rov{};
            rov.hEvent = opEvent;
            ResetEvent(opEvent);
            BOOL r = ReadFile(pipe, chunk.data(), static_cast<DWORD>(chunk.size()), nullptr, &rov);
            DWORD rerr = GetLastError();
            if (!r && rerr != ERROR_IO_PENDING && rerr != ERROR_MORE_DATA) { readOk = false; break; }
            DWORD bytes = 0, ferr = 0;
            WaitOutcome wo = waitOp(pipe, &rov, stopEvent_, kIoTimeoutMs, bytes, ferr);
            if (wo != WaitOutcome::Completed) { readOk = false; break; }
            request.append(chunk.data(), bytes);
            if (request.size() > ipc::kMaxMessageBytes) { readOk = false; break; }
            if (ferr == ERROR_MORE_DATA) continue;  // partial; keep reading
            break;                                  // full message
        }
        if (!running_.load()) break;

        // ---- dispatch + reply ----
        if (readOk && !request.empty()) {
            std::string replyStr = dispatch(request);
            OVERLAPPED wov{};
            wov.hEvent = opEvent;
            ResetEvent(opEvent);
            BOOL w = WriteFile(pipe, replyStr.data(), static_cast<DWORD>(replyStr.size()), nullptr, &wov);
            DWORD werr = GetLastError();
            if (w || werr == ERROR_IO_PENDING) {
                DWORD bytes = 0, e2 = 0;
                waitOp(pipe, &wov, stopEvent_, kIoTimeoutMs, bytes, e2);
            }
            // Wait for the client to read the reply and close its end before disconnecting,
            // WITHOUT an unbounded FlushFileBuffers (which blocks uncancellably until the
            // client reads and can wedge shutdown). This drain read is stop-gated and
            // time-bounded: it completes with ERROR_BROKEN_PIPE once the client has read the
            // reply and closed, so delivery is preserved but a stalled client cannot hang us.
            char drain[64];
            OVERLAPPED dov{};
            dov.hEvent = opEvent;
            ResetEvent(opEvent);
            BOOL dr = ReadFile(pipe, drain, sizeof(drain), nullptr, &dov);
            if (!dr && GetLastError() == ERROR_IO_PENDING) {
                DWORD bytes = 0, e2 = 0;
                waitOp(pipe, &dov, stopEvent_, kIoTimeoutMs, bytes, e2);
            }
        }
        DisconnectNamedPipe(pipe);
    }

    if (opEvent) CloseHandle(opEvent);
    CoUninitialize();
}

std::string IpcServer::dispatch(const std::string& rawRequest) {
    // Type-safe field readers: return the default when a field is absent OR the wrong JSON
    // type, so a malformed message can never make nlohmann throw out of this worker thread
    // (an escaping exception would std::terminate the whole GUI app).
    auto fieldStr = [](const json& j, const char* k) -> std::string {
        auto it = j.find(k);
        return (it != j.end() && it->is_string()) ? it->get<std::string>() : std::string();
    };
    auto fieldInt = [](const json& j, const char* k, int def) -> int {
        auto it = j.find(k);
        return (it != j.end() && it->is_number_integer()) ? it->get<int>() : def;
    };
    auto fieldObj = [](const json& j, const char* k) -> json {
        auto it = j.find(k);
        return (it != j.end() && it->is_object()) ? *it : json::object();
    };
    auto standaloneError = [](const char* code, const std::string& message) -> std::string {
        return json{{"ok", false},
                    {"protocolVersion", ipc::kProtocolVersion},
                    {"error", {{"code", code}, {"message", message}}}}
            .dump();
    };

    json req;
    try {
        req = json::parse(rawRequest);
    } catch (const std::exception& ex) {
        return standaloneError(ipc::kErrBadRequest, std::string("malformed JSON: ") + ex.what());
    }
    if (!req.is_object()) {
        return standaloneError(ipc::kErrBadRequest, "request must be a JSON object");
    }

    const std::string requestId = fieldStr(req, "requestId");
    auto reply = [&](json body) -> std::string {
        body["protocolVersion"] = ipc::kProtocolVersion;
        if (!requestId.empty()) body["requestId"] = requestId;
        return body.dump();
    };
    auto fail = [&](const char* code, const std::string& message) -> std::string {
        return reply(json{{"ok", false}, {"error", {{"code", code}, {"message", message}}}});
    };

    const int clientProto = fieldInt(req, "protocolVersion", 0);
    if (clientProto != ipc::kProtocolVersion) {
        return fail(ipc::kErrProtocolMismatch,
                    "client protocol " + std::to_string(clientProto) +
                        " != server " + std::to_string(ipc::kProtocolVersion));
    }

    const std::string cmd = fieldStr(req, "cmd");
    const json params = fieldObj(req, "params");

    // One command at a time (RV5).
    std::lock_guard<std::mutex> exec(execMutex_);

    if (cmd == ipc::kCmdPing) {
        return reply(json{{"ok", true},
                          {"result", {{"pong", true}, {"instance", instance_}, {"appVersion", PCKVM_VERSION}}}});
    }

    if (cmd == ipc::kCmdGetState) {
        IpcStateSnapshot s = host_.ipcSnapshotState();
        long long ageMs = -1;
        if (s.hasFrame) {
            ageMs = std::chrono::duration_cast<std::chrono::milliseconds>(
                        std::chrono::steady_clock::now() - s.lastFrameTime)
                        .count();
        }
        json result = {
            {"appVersion", s.appVersion.empty() ? std::string(PCKVM_VERSION) : s.appVersion},
            {"instance", s.instance},
            {"purpose", s.purpose},
            {"targetLayout", s.targetLayout},
            {"video", {{"capturing", s.videoCapturing}, {"device", s.videoDevice},
                       {"width", s.videoWidth}, {"height", s.videoHeight},
                       {"hasFrame", s.hasFrame}, {"frameId", s.frameId},
                       {"captureGeneration", s.captureGeneration}, {"lastFrameAgeMs", ageMs}}},
            {"serial", {{"connected", s.serialConnected}, {"port", s.serialPort}, {"baud", s.serialBaud}}},
            {"input", {{"captureEnabled", s.inputCaptureEnabled},
                       {"relativeCaptureActive", s.relativeCaptureActive}, {"menuOpen", s.menuOpen}}},
            {"keepAlive", {{"enabled", s.keepAliveEnabled}, {"intervalSeconds", s.keepAliveIntervalSeconds}}},
            {"remoteControlEnabled", s.remoteControlEnabled},
            {"bridgeAbsoluteMouse", s.bridgeAbsoluteMouse},
        };
        return reply(json{{"ok", true}, {"result", result}});
    }

    if (cmd == ipc::kCmdSession) {
        auto infoJson = [](const IpcSessionInfo& info) -> json {
            return {
                {"state", IpcSessionStateName(info.state)},
                {"purpose", info.purpose},
                {"pausedReason", info.pausedReason},
                {"ttlRemainingMs", info.ttlRemainingMs},
                {"remoteControlEnabled", info.remoteControlEnabled},
            };
        };
        std::string sub;
        if (req.contains("args") && req["args"].is_array() && !req["args"].empty() &&
            req["args"][0].is_string()) {
            sub = req["args"][0].get<std::string>();
        }
        if (sub == "status") {
            return reply(json{{"ok", true}, {"result", infoJson(host_.ipcSessionStatus())}});
        }
        IpcSessionResult sr;
        if (sub == "acquire") {
            sr = host_.ipcSessionAcquire(static_cast<int>(paramLong(params, "ttl", 300)),
                                         paramStr(params, "purpose"));
        } else if (sub == "release") {
            sr = host_.ipcSessionRelease();
        } else if (sub == "pause") {
            sr = host_.ipcSessionPause(paramStr(params, "reason"));
        } else if (sub == "resume") {
            sr = host_.ipcSessionResume();
        } else {
            return fail(ipc::kErrBadRequest,
                        "session subcommand must be acquire|release|pause|resume|status");
        }
        if (!sr.ok) {
            json body = {{"ok", false},
                         {"error", {{"code", sr.errorCode.empty() ? ipc::kErrInternal : sr.errorCode},
                                    {"message", sr.errorMessage}}},
                         {"result", infoJson(sr.info)}};
            return reply(body);
        }
        return reply(json{{"ok", true}, {"result", infoJson(sr.info)}});
    }

    auto injectFail = [&](const IpcInjectResult& ir) -> std::string {
        json body = {{"ok", false},
                     {"error", {{"code", ir.errorCode.empty() ? ipc::kErrInternal : ir.errorCode},
                                {"message", ir.errorMessage}}}};
        if (!ir.unmapped.empty()) body["result"] = {{"unmapped", ir.unmapped}};
        return reply(body);
    };

    if (cmd == ipc::kCmdInjectMouse) {
        IpcMouseAction ma;
        std::string move = paramStr(params, "move");
        if (!move.empty()) {
            int dx = 0, dy = 0;
            if (sscanf_s(move.c_str(), "%d,%d", &dx, &dy) != 2) {
                return fail(ipc::kErrBadRequest, "--move must be 'dx,dy'");
            }
            ma.hasMove = true;
            ma.dx = dx;
            ma.dy = dy;
        }
        ma.down = splitCsv(paramStr(params, "down"));
        ma.up = splitCsv(paramStr(params, "up"));
        ma.click = splitCsv(paramStr(params, "click"));
        ma.doubleClick = paramBool(params, "double");
        ma.wheel = static_cast<int>(paramLong(params, "wheel", 0));
        ma.pan = static_cast<int>(paramLong(params, "pan", 0));
        ma.releaseAll = paramBool(params, "release-all");
        IpcInjectResult ir = host_.ipcInjectMouse(ma);
        if (!ir.ok) return injectFail(ir);
        return reply(json{{"ok", true}, {"result", {{"injected", "mouse"}}}});
    }

    if (cmd == ipc::kCmdInjectKeyboard) {
        IpcKeyboardAction ka;
        ka.tap = splitCsv(paramStr(params, "tap"));
        ka.down = splitCsv(paramStr(params, "down"));
        ka.up = splitCsv(paramStr(params, "up"));
        ka.type = paramStr(params, "type");
        ka.layout = paramStr(params, "layout");
        ka.releaseAll = paramBool(params, "release-all");
        IpcInjectResult ir = host_.ipcInjectKeyboard(ka);
        if (!ir.ok) return injectFail(ir);
        json result = {{"injected", "keyboard"}};
        if (!ir.unmapped.empty()) result["unmapped"] = ir.unmapped;  // chars we could not type
        return reply(json{{"ok", true}, {"result", result}});
    }

    if (cmd == ipc::kCmdGetImage) {
        IpcFrame frame;
        if (!host_.ipcCopyLatestFrame(frame)) {
            return fail(ipc::kErrNoFrame, "no video frame captured yet");
        }
        EncodeParams p;
        const std::string fmt = paramStr(params, "format", "png");
        p.jpeg = (fmt == "jpeg" || fmt == "jpg");
        p.quality = static_cast<int>(paramLong(params, "quality", 85));
        p.maxEdge = static_cast<int>(paramLong(params, "max-edge", 1568));
        p.full = paramBool(params, "full");
        std::string region = paramStr(params, "region");
        if (!region.empty()) {
            int x = 0, y = 0, w = 0, h = 0;
            if (sscanf_s(region.c_str(), "%d,%d,%d,%d", &x, &y, &w, &h) != 4) {
                return fail(ipc::kErrBadRequest, "region must be 'x,y,w,h'");
            }
            // Reject rather than silently clamp/drop, so the caller never believes it got a
            // crop it did not (the response would otherwise look like success).
            if (x < 0 || y < 0 || w <= 0 || h <= 0 ||
                static_cast<UINT>(x) + static_cast<UINT>(w) > frame.width ||
                static_cast<UINT>(y) + static_cast<UINT>(h) > frame.height) {
                return fail(ipc::kErrBadRequest,
                            "region " + region + " is out of bounds for the " +
                                std::to_string(frame.width) + "x" + std::to_string(frame.height) + " frame");
            }
            p.hasRegion = true;
            p.rx = static_cast<UINT>(x);
            p.ry = static_cast<UINT>(y);
            p.rw = static_cast<UINT>(w);
            p.rh = static_cast<UINT>(h);
        }

        // Resolve output path: --out, else %TEMP%\pckvm\frame-<instance>-latest.<ext>.
        const char* ext = p.jpeg ? "jpg" : "png";
        std::string outPath = paramStr(params, "out");
        if (outPath.empty()) {
            char tmp[MAX_PATH]{};
            GetTempPathA(MAX_PATH, tmp);
            std::string dir = std::string(tmp) + "pckvm\\";
            CreateDirectoryA(dir.c_str(), nullptr);
            outPath = dir + "frame-" + instance_ + "-latest." + ext;
        }

        EncodeResult meta;
        HRESULT hr = encodeFrame(frame, p, widen(outPath), meta);
        if (FAILED(hr)) {
            char buf[64];
            sprintf_s(buf, "0x%08lX", static_cast<unsigned long>(hr));
            return fail(ipc::kErrInternal, std::string("image encode failed (hr ") + buf + ")");
        }

        // scale maps image pixels to native pixels *within the captured region*:
        //   nativeX = regionX + imageX / scale,  nativeY = regionY + imageY / scale
        const double scale = meta.srcWidth > 0 ? static_cast<double>(meta.outWidth) / meta.srcWidth : 1.0;
        json result = {
            {"path", outPath},
            {"format", p.jpeg ? "jpeg" : "png"},
            {"imageWidth", meta.outWidth},
            {"imageHeight", meta.outHeight},
            {"targetWidth", frame.width},    // full native screen size
            {"targetHeight", frame.height},
            {"regionX", meta.offsetX},        // captured region in native pixels (0,0 = full frame)
            {"regionY", meta.offsetY},
            {"regionWidth", meta.srcWidth},
            {"regionHeight", meta.srcHeight},
            {"scale", scale},
            {"frameId", frame.frameId},
        };
        return reply(json{{"ok", true}, {"result", result}});
    }

    if (cmd == ipc::kCmdHelp) {
        return reply(json{{"ok", true},
                          {"result", {{"note", "run 'pckvmctl help' on the client for the full manifest"}}}});
    }

    return fail(ipc::kErrUnknownCommand, "unknown command '" + cmd + "'");
}
