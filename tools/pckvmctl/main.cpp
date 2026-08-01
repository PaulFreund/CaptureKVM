// -----------------------------------------------------------------------------
// pckvmctl — command-line client for a running pckvm instance.
//
// Contract (see docs/cli-ipc-design.md §7): stdout carries exactly ONE JSON
// object for every outcome, success or failure — including local argument and
// connection errors. Nothing but crashes goes to stderr.
//
//   exit 0  success
//   exit 1  command error (the server returned an "error" object)
//   exit 2  connection / usage error (still a JSON "error" object on stdout)
//
// Output format: default = one compact JSON line; --pretty = indented JSON;
// --human = plain text for a person.
// -----------------------------------------------------------------------------

#include <windows.h>

#include <shellapi.h>

#include <cstdio>
#include <cstdlib>
#include <map>
#include <set>
#include <string>
#include <vector>

#include "IpcProtocol.hpp"
#include "nlohmann/json.hpp"

using json = nlohmann::json;
namespace ipc = pckvm::ipc;

namespace {

// ---- Output --------------------------------------------------------------

enum class Format { Compact, Pretty, Human };

// Render one response object to stdout in the requested format, then return the
// process exit code implied by it.
int emit(const json& obj, Format fmt, int exitCode) {
    std::string text;
    if (fmt == Format::Human) {
        // A person-friendly flattening; JSON stays available via the default.
        if (obj.value("ok", false)) {
            text = "ok\n";
            if (obj.contains("result")) {
                for (auto it = obj["result"].begin(); it != obj["result"].end(); ++it) {
                    text += "  " + it.key() + ": " + it.value().dump() + "\n";
                }
            }
        } else {
            const auto& err = obj.contains("error") ? obj["error"] : json::object();
            text = "error: " + err.value("code", std::string("INTERNAL")) + "\n";
            if (err.contains("message")) text += "  " + err.value("message", std::string()) + "\n";
            if (err.contains("hint")) text += "  hint: " + err.value("hint", std::string()) + "\n";
        }
    } else {
        text = obj.dump(fmt == Format::Pretty ? 2 : -1);
        text += "\n";
    }
    std::fputs(text.c_str(), stdout);
    return exitCode;
}

json makeError(const char* code, const std::string& message, const std::string& hint = {}) {
    json e = {{"ok", false}, {"error", {{"code", code}, {"message", message}}}};
    if (!hint.empty()) e["error"]["hint"] = hint;
    return e;
}

// ---- Parsed command line -------------------------------------------------

struct Args {
    std::string command;
    std::string instance;                 // --instance, empty = auto
    Format format = Format::Compact;
    unsigned timeoutMs = 10000;           // response deadline; connect uses a shorter one
    std::vector<std::string> positional;  // leftover non-flag tokens (e.g. "help get-image")
    json params = json::object();         // forwarded flags become request params
    bool usageError = false;
    std::string usageMessage;
};

// Turn "--foo bar" / "--foo" / "--foo=bar" into params["foo"] = "bar" | true.
Args parseArgs(int argc, char** argv) {
    Args a;
    // The command is the first non-flag argument, wherever it sits — so both
    // `pckvmctl get-state --instance X` and `pckvmctl --instance X get-state` work. Value-taking
    // flags like --instance consume their value, so they never swallow the command.
    bool haveCommand = false;
    for (int i = 1; i < argc; ++i) {
        std::string tok = argv[i];
        if (tok.rfind("--", 0) != 0) {
            if (!haveCommand) { a.command = tok; haveCommand = true; }
            else { a.positional.push_back(tok); }
            continue;
        }
        std::string key = tok.substr(2);
        std::string value;
        bool hasValue = false;
        if (auto eq = key.find('='); eq != std::string::npos) {
            value = key.substr(eq + 1);
            key = key.substr(0, eq);
            hasValue = true;
        } else if (i + 1 < argc && std::string(argv[i + 1]).rfind("--", 0) != 0) {
            value = argv[++i];
            hasValue = true;
        }

        // Client-local flags that never travel to the server.
        if (key == "pretty") {
            a.format = Format::Pretty;
        } else if (key == "human") {
            a.format = Format::Human;
        } else if (key == "instance") {
            a.instance = value;
        } else if (key == "timeout-ms") {
            a.timeoutMs = value.empty() ? a.timeoutMs : static_cast<unsigned>(std::strtoul(value.c_str(), nullptr, 10));
        } else {
            // Everything else is a request parameter for the server.
            a.params[key] = hasValue ? json(value) : json(true);
        }
    }
    if (!haveCommand) {
        a.usageError = true;
        a.usageMessage = "no command given";
    }
    return a;
}

// ---- Session / instance discovery ---------------------------------------

unsigned long currentSessionId() {
    DWORD sid = 0;
    ProcessIdToSessionId(GetCurrentProcessId(), &sid);
    return sid;
}

// Enumerate "\\.\pipe\" and return the instance names belonging to our session.
std::vector<std::string> discoverInstances() {
    std::vector<std::string> found;
    const unsigned long ourSid = currentSessionId();
    WIN32_FIND_DATAA fd{};
    HANDLE h = FindFirstFileA("\\\\.\\pipe\\*", &fd);
    if (h == INVALID_HANDLE_VALUE) return found;
    do {
        std::string instance;
        if (ipc::ParsePipeLeafName(fd.cFileName, ourSid, instance)) {
            found.push_back(instance);
        }
    } while (FindNextFileA(h, &fd));
    FindClose(h);
    return found;
}

// ---- Pipe client (overlapped, deadline-bounded so it can never hang) ------

struct PipeResult {
    bool ok = false;
    json error;  // populated when ok == false
};

// Run one overlapped op to completion or timeout; on timeout, cancel cleanly.
// Returns the Win32 success flag; `bytes` gets the transferred count and
// `lastErr` the error (so callers can special-case ERROR_MORE_DATA).
bool awaitOverlapped(HANDLE pipe, OVERLAPPED& ov, DWORD timeoutMs, DWORD& bytes, DWORD& lastErr) {
    if (WaitForSingleObject(ov.hEvent, timeoutMs) == WAIT_TIMEOUT) {
        CancelIoEx(pipe, &ov);
        GetOverlappedResult(pipe, &ov, &bytes, TRUE);  // drain the cancellation
        lastErr = WAIT_TIMEOUT;
        return false;
    }
    BOOL r = GetOverlappedResult(pipe, &ov, &bytes, FALSE);
    lastErr = r ? ERROR_SUCCESS : GetLastError();
    return r != FALSE;
}

// Send `request` to `instance`, read one message back, parse it as JSON.
// All failures come back as a populated `error` object (never an exception).
PipeResult transact(const std::string& instance, const json& request,
                    unsigned timeoutMs, json& responseOut) {
    PipeResult res;
    const std::string path = ipc::PipePath(currentSessionId(), instance);

    // Connect, waiting briefly for a busy server to free an instance.
    HANDLE pipe = INVALID_HANDLE_VALUE;
    for (int attempt = 0; attempt < 2; ++attempt) {
        pipe = CreateFileA(path.c_str(), GENERIC_READ | GENERIC_WRITE, 0, nullptr,
                           OPEN_EXISTING, FILE_FLAG_OVERLAPPED, nullptr);
        if (pipe != INVALID_HANDLE_VALUE) break;
        if (GetLastError() != ERROR_PIPE_BUSY) break;
        if (!WaitNamedPipeA(path.c_str(), 3000)) break;
    }
    if (pipe == INVALID_HANDLE_VALUE) {
        const DWORD e = GetLastError();
        res.error = makeError(ipc::kErrNotConnected,
                              "cannot reach instance '" + instance + "' (win32 error " + std::to_string(e) + ")",
                              "is pckvm running? try: pckvmctl list");
        return res;
    }

    DWORD mode = PIPE_READMODE_MESSAGE;
    SetNamedPipeHandleState(pipe, &mode, nullptr, nullptr);

    HANDLE evt = CreateEventA(nullptr, TRUE, FALSE, nullptr);
    auto cleanup = [&]() {
        if (evt) CloseHandle(evt);
        CloseHandle(pipe);
    };

    // ---- write the request ----
    const std::string payload = request.dump();
    if (payload.size() > ipc::kMaxMessageBytes) {
        res.error = makeError(ipc::kErrBadRequest, "request exceeds max message size");
        cleanup();
        return res;
    }
    {
        OVERLAPPED ov{};
        ov.hEvent = evt;
        ResetEvent(evt);
        DWORD bytes = 0, err = 0;
        BOOL started = WriteFile(pipe, payload.data(), static_cast<DWORD>(payload.size()), nullptr, &ov);
        if (!started && GetLastError() != ERROR_IO_PENDING) {
            res.error = makeError(ipc::kErrInternal, "write failed (win32 " + std::to_string(GetLastError()) + ")");
            cleanup();
            return res;
        }
        if (!awaitOverlapped(pipe, ov, timeoutMs, bytes, err)) {
            res.error = makeError(err == WAIT_TIMEOUT ? ipc::kErrOutcomeUnknown : ipc::kErrInternal,
                                  "write did not complete in time");
            cleanup();
            return res;
        }
    }

    // ---- read one message back (message mode; grow on ERROR_MORE_DATA) ----
    std::string reply;
    reply.reserve(4096);
    for (;;) {
        std::vector<char> chunk(8192);
        OVERLAPPED ov{};
        ov.hEvent = evt;
        ResetEvent(evt);
        DWORD bytes = 0, err = 0;
        BOOL started = ReadFile(pipe, chunk.data(), static_cast<DWORD>(chunk.size()), nullptr, &ov);
        if (!started && GetLastError() != ERROR_IO_PENDING && GetLastError() != ERROR_MORE_DATA) {
            res.error = makeError(ipc::kErrOutcomeUnknown, "read failed (win32 " + std::to_string(GetLastError()) + ")");
            cleanup();
            return res;
        }
        bool completed = awaitOverlapped(pipe, ov, timeoutMs, bytes, err);
        reply.append(chunk.data(), bytes);
        if (reply.size() > ipc::kMaxMessageBytes) {
            res.error = makeError(ipc::kErrInternal, "response exceeds max message size");
            cleanup();
            return res;
        }
        if (completed) break;              // full message received
        if (err == ERROR_MORE_DATA) continue;  // partial; keep reading the rest
        res.error = makeError(err == WAIT_TIMEOUT ? ipc::kErrOutcomeUnknown : ipc::kErrInternal,
                              "response did not complete in time");
        cleanup();
        return res;
    }
    cleanup();

    try {
        responseOut = json::parse(reply);
    } catch (const std::exception& ex) {
        res.error = makeError(ipc::kErrInternal, std::string("malformed response: ") + ex.what());
        return res;
    }
    res.ok = true;
    return res;
}

// ---- Local commands ------------------------------------------------------

int cmdList(const Args& a) {
    const auto instances = discoverInstances();
    json result = {{"instances", json::array()}};
    for (const auto& name : instances) {
        // A cheap reachability probe: try to open, don't transact.
        const std::string path = ipc::PipePath(currentSessionId(), name);
        HANDLE h = CreateFileA(path.c_str(), GENERIC_READ, 0, nullptr, OPEN_EXISTING, 0, nullptr);
        const bool reachable = (h != INVALID_HANDLE_VALUE) || GetLastError() == ERROR_PIPE_BUSY;
        if (h != INVALID_HANDLE_VALUE) CloseHandle(h);
        result["instances"].push_back({{"name", name}, {"pipe", path}, {"reachable", reachable}});
    }
    return emit(json{{"ok", true}, {"result", result}}, a.format, 0);
}

// The manifest is the single source of truth for what the tool accepts: the help output and
// the flag validator both read it, so they cannot drift apart.
json buildManifest() {
    json manifest = {
        {"protocolVersion", ipc::kProtocolVersion},
        {"commands", json::array({
            json{{"name", ipc::kCmdList},     {"summary", "enumerate running pckvm instances in this session"}},
            json{{"name", ipc::kCmdGetState}, {"summary", "liveness + config snapshot of an instance"}},
            json{{"name", ipc::kCmdGetImage},
                 {"summary", "write a screenshot to a file; returns path, image/target dims, scale"},
                 {"usage", "get-image [--out PATH] [--format png|jpeg] [--max-edge N] [--full] [--region x,y,w,h]"}},
            json{{"name", ipc::kCmdGetText},
                 {"summary", "OCR the screen (or a region) to text with per-line bounding boxes"},
                 {"usage", "get-text [--region x,y,w,h] [--lang en|de] [--scale N] [--expect TEXT]"},
                 {"note", "line boxes (x,y,w,h) are in native target pixels, so they double as click "
                          "targets; small regions are auto-upscaled so OCR engages (override with "
                          "--scale N); OCR language packs must be installed on the host. --expect TEXT "
                          "adds result.matched (true|false, normalized case/space-tolerant substring test) "
                          "so a post-type verify is one boolean instead of an OCR read"}},
            json{{"name", ipc::kCmdPing},     {"summary", "check a server is reachable (no side effects)"}},
            json{{"name", ipc::kCmdSession},
                 {"summary", "hold/release the automation lease that gates injection"},
                 {"usage", "session acquire|release|pause|resume|status [--ttl N] [--purpose STR] [--reason STR]"},
                 {"note", "acquire returns result.token, the session-owner token. Capture it and pass it as "
                          "--token on every inject-mouse/inject-keyboard; injects without it are refused "
                          "(NOT_LEASE_OWNER). Keep it in the driving context only — never hand it to a read-only "
                          "helper such as a perception subagent."}},
            json{{"name", ipc::kCmdRequestHuman},
                 {"summary", "hand control to the operator for a step you must not do (password, 2FA, consent)"},
                 {"usage", "request-human --reason STR [--wait-seconds N]"},
                 {"note", "pauses the session (operator sees the reason on-screen and regains input), then "
                          "waits up to ~90s for them to hand back with the hand-back hotkey (default "
                          "Ctrl+Alt+B; the reclaim key Ctrl+Alt+N only ever TAKES control). On resumed:true the step is "
                          "done; on waiting:true keep waiting by polling `session status` until state is "
                          "agent-active (re-calling request-human re-pauses if they already handed back). Only "
                          "the operator can lift a request-human pause; an agent `session resume` is refused."}},
            json{{"name", ipc::kCmdInjectMouse},
                 {"summary", "inject relative mouse motion, buttons, and wheel (needs a session)"},
                 {"usage", "inject-mouse --token T [--move dx,dy | --move-to x,y] [--down B] [--up B] "
                           "[--click B [--double]] [--wheel N] [--pan N] [--release-all] "
                           "[--expect-text STR [--expect-region x,y,w,h]]   (B = left|right|middle|x1|x2)"},
                 {"moveTo", "--move-to x,y positions the pointer at an exact target-native pixel (the "
                            "coordinate space of get-text boxes / get-image) in one report — no corner-slam. "
                            "Needs an absolute-capable bridge; refused with BAD_REQUEST on a relative-only "
                            "instance (bridgeAbsoluteMouse=false, e.g. SINA), where you use --move dx,dy."},
                 {"note", "--expect-text STR is a focus/context guard: the host OCRs --expect-region (or the "
                          "whole frame) and REFUSES the inject with PRECONDITION_UNMET unless STR is on screen, "
                          "returning what it saw. Use it so a click/type can't fire into the wrong window when "
                          "the screen isn't what you assumed."}},
            json{{"name", ipc::kCmdInjectKeyboard},
                 {"summary", "inject keys, combos, and text (needs a session)"},
                 {"usage", "inject-keyboard --token T [--tap COMBO[,COMBO]] [--down K] [--up K] [--type TEXT] "
                           "[--layout de|us] [--release-all] [--expect-text STR [--expect-region x,y,w,h]]"},
                 {"keyNames", "letters a-z, digits, f1-f24, enter esc tab space backspace delete "
                              "home end pageup pagedown insert up down left right; modifiers "
                              "ctrl shift alt win (l/r variants, altgr); combos like ctrl+alt+del; "
                              "raw escape hatch usage:0xNN / mod:0xNN"},
                 {"note", "--expect-text STR guards the inject: the host OCRs --expect-region (or the whole "
                          "frame) and REFUSES with PRECONDITION_UNMET unless STR is on screen. Gate a type on "
                          "the field/page being present so keystrokes can't land in the wrong place (or become "
                          "page shortcuts) after a mis-click."}},
            json{{"name", ipc::kCmdHelp},     {"summary", "this help; 'help --json' for the machine manifest"}},
        })},
        {"globalFlags", json::array({
            "--instance <name>  target a specific instance (required when >1 runs)",
            "--pretty           indented JSON",
            "--human            plain-text output",
            "--timeout-ms <n>   response deadline (default 10000)",
        })},
        {"workflow", "Closed loop: session acquire (keep result.token) -> get-image/get-text -> decide -> "
                     "inject-* --token <that token> -> get-text (exact text) or get-image to verify -> ... -> "
                     "session release. Injection needs remote control enabled in settings, an agent-active "
                     "session, and the matching --token. For steps you must not do (passwords, 2FA, consent) "
                     "call request-human. The operator can seize control at any time with the reclaim hotkey "
                     "(default Ctrl+Alt+N, which pauses every instance) and hand it back with the separate "
                     "hand-back hotkey (default Ctrl+Alt+B, only on the screen they are on); while paused, "
                     "injection is refused, so check session status if an inject returns NO_ACTIVE_SESSION."},
        {"notes", "stdout is always one JSON object. exit 0 ok / 1 command error / 2 connection or usage error."},
    };
    return manifest;
}

// Flags each command accepts, mirroring the server's param reads. Unknown flags used to be
// forwarded silently and ignored — `--key`/`--combo` returned {"injected":"keyboard"} while doing
// nothing, and the *next* --type then landed wherever focus happened to be (it typed a URL into
// Finder once, and sent a stray message on a production box). Silent success is the worst failure
// mode for a tool that drives a real machine, so unknown flags are now a hard error.
const std::map<std::string, std::set<std::string>>& commandFlags() {
    static const std::map<std::string, std::set<std::string>> table = {
        {ipc::kCmdList,           {}},
        {ipc::kCmdPing,           {}},
        {ipc::kCmdGetState,       {}},
        {ipc::kCmdHelp,           {"json"}},
        {ipc::kCmdGetImage,       {"out", "format", "max-edge", "full", "region"}},
        {ipc::kCmdGetText,        {"region", "lang", "scale", "expect"}},
        {ipc::kCmdSession,        {"ttl", "purpose", "reason"}},
        {ipc::kCmdRequestHuman,   {"reason", "wait-seconds"}},
        {ipc::kCmdInjectMouse,    {"token", "move", "move-to", "down", "up", "click", "double",
                                   "wheel", "pan", "release-all",
                                   "expect-text", "expect-region", "lang"}},
        {ipc::kCmdInjectKeyboard, {"token", "tap", "down", "up", "type", "layout", "release-all",
                                   "expect-text", "expect-region", "lang"}},
    };
    return table;
}

// Common wrong guesses -> the flag that actually exists. These are the ones that cost real
// driving time before the silent no-op was diagnosed.
std::string flagSuggestion(const std::string& command, const std::string& flag) {
    static const std::map<std::string, std::string> keyboardAliases = {
        {"key", "tap"},   {"keys", "tap"},   {"combo", "tap"}, {"combos", "tap"},
        {"press", "tap"}, {"hotkey", "tap"}, {"text", "type"}, {"string", "type"},
    };
    static const std::map<std::string, std::string> mouseAliases = {
        {"button", "click"}, {"scroll", "wheel"}, {"moveto", "move"}, {"move-to", "move"},
    };
    const auto& aliases = (command == ipc::kCmdInjectKeyboard) ? keyboardAliases : mouseAliases;
    if (auto it = aliases.find(flag); it != aliases.end()) return it->second;
    return {};
}

// Reject unknown flags before anything is sent. Returns true if the command line is clean.
bool validateFlags(const Args& a, json& errorOut) {
    const auto it = commandFlags().find(a.command);
    if (it == commandFlags().end()) return true;  // unknown command: let the server say so
    const auto& allowed = it->second;
    for (const auto& [flag, value] : a.params.items()) {
        if (allowed.count(flag) != 0) continue;
        std::string hint;
        if (const std::string better = flagSuggestion(a.command, flag); !better.empty()) {
            hint = "did you mean --" + better + "?";
        } else {
            hint = "valid flags for " + a.command + ":";
            for (const auto& f : allowed) hint += " --" + f;
            if (allowed.empty()) hint += " (none)";
        }
        hint += "   see: pckvmctl " + a.command + " --help";
        errorOut = makeError(ipc::kErrBadRequest,
                             "unknown flag --" + flag + " for '" + a.command + "'", hint);
        return false;
    }
    return true;
}

// Per-subcommand help. Handled before instance discovery and before the lease check, so
// `<sub> --help` works with no instance running and no session held — previously it failed with
// INSTANCE_REQUIRED / NOT_LEASE_OWNER, which is exactly why the real flag list went undiscovered.
int cmdHelpFor(const Args& a) {
    const json manifest = buildManifest();
    for (const auto& c : manifest["commands"]) {
        if (c.value("name", std::string()) != a.command) continue;
        if (a.format != Format::Human) {
            return emit(json{{"ok", true}, {"result", c}}, a.format, 0);
        }
        std::string text = a.command + " — " + c.value("summary", std::string()) + "\n";
        if (c.contains("usage")) text += "\nUsage:\n  pckvmctl " + c.value("usage", std::string()) + "\n";
        if (c.contains("keyNames")) text += "\nKey names:\n  " + c.value("keyNames", std::string()) + "\n";
        if (c.contains("note")) text += "\nNotes:\n  " + c.value("note", std::string()) + "\n";
        text += "\nGlobal flags:\n";
        for (const auto& f : manifest["globalFlags"]) text += "  " + f.get<std::string>() + "\n";
        std::fputs(text.c_str(), stdout);
        return 0;
    }
    return emit(makeError(ipc::kErrBadRequest, "unknown command '" + a.command + "'",
                          "try: pckvmctl help"),
                a.format, 2);
}

int cmdHelp(const Args& a) {
    json manifest = buildManifest();
    if (a.params.contains("json") || a.format != Format::Human) {
        return emit(json{{"ok", true}, {"result", manifest}}, a.format, 0);
    }
    // --human: print a readable overview.
    std::string text = "pckvmctl — control a running pckvm instance\n\nCommands:\n";
    for (const auto& c : manifest["commands"]) {
        text += "  " + c.value("name", std::string()) + "\t" + c.value("summary", std::string()) + "\n";
    }
    text += "\nGlobal flags:\n";
    for (const auto& f : manifest["globalFlags"]) text += "  " + f.get<std::string>() + "\n";
    std::fputs(text.c_str(), stdout);
    return 0;
}

// ---- Forward a server command --------------------------------------------

int cmdForward(const Args& a) {
    // Resolve which instance to talk to.
    std::string instance = a.instance;
    if (instance.empty()) {
        const auto found = discoverInstances();
        if (found.empty()) {
            return emit(makeError(ipc::kErrNotConnected, "no pckvm instance found",
                                  "start pckvm, or check: pckvmctl list"),
                        a.format, 2);
        }
        if (found.size() > 1) {
            return emit(makeError(ipc::kErrInstanceRequired,
                                  "multiple instances running; choose one with --instance",
                                  "see: pckvmctl list"),
                        a.format, 2);
        }
        instance = found.front();
    }

    // Build the request envelope.
    LARGE_INTEGER qpc{};
    QueryPerformanceCounter(&qpc);
    const std::string reqId =
        std::to_string(GetCurrentProcessId()) + "-" + std::to_string(qpc.QuadPart);
    json request = {
        {"protocolVersion", ipc::kProtocolVersion},
        {"requestId", reqId},
        {"cmd", a.command},
        {"params", a.params},
    };
    for (const auto& p : a.positional) request["args"].push_back(p);

    json response;
    PipeResult r = transact(instance, request, a.timeoutMs, response);
    if (!r.ok) {
        return emit(r.error, a.format, 2);
    }
    const bool ok = response.value("ok", false);
    return emit(response, a.format, ok ? 0 : 1);
}

// request-human: pause the session for the operator, then wait (bounded) for them to hand
// control back. The wait is bounded so it survives the agent's own tool timeout — if it
// returns waiting:true, the agent simply calls request-human again to keep waiting.
int cmdRequestHuman(const Args& a) {
    std::string instance = a.instance;
    if (instance.empty()) {
        const auto found = discoverInstances();
        if (found.empty()) {
            return emit(makeError(ipc::kErrNotConnected, "no pckvm instance found",
                                  "start pckvm, or check: pckvmctl list"), a.format, 2);
        }
        if (found.size() > 1) {
            return emit(makeError(ipc::kErrInstanceRequired,
                                  "multiple instances running; choose one with --instance",
                                  "see: pckvmctl list"), a.format, 2);
        }
        instance = found.front();
    }

    auto makeReq = [&](const char* cmd, const json& params, const json& args) {
        LARGE_INTEGER qpc{};
        QueryPerformanceCounter(&qpc);
        json req = {
            {"protocolVersion", ipc::kProtocolVersion},
            {"requestId", std::to_string(GetCurrentProcessId()) + "-" + std::to_string(qpc.QuadPart)},
            {"cmd", cmd},
            {"params", params},
        };
        if (!args.empty()) req["args"] = args;
        return req;
    };

    // 1) Pause for the human (records the reason -> shown in the on-screen banner).
    json pauseResp;
    {
        PipeResult r = transact(instance, makeReq(ipc::kCmdRequestHuman, a.params, json::array()),
                                a.timeoutMs, pauseResp);
        if (!r.ok) return emit(r.error, a.format, 2);
        if (!pauseResp.value("ok", false)) return emit(pauseResp, a.format, 1);
    }

    // 2) Poll session status until the operator hands control back (agent-active), the session
    //    ends (idle), or our bounded wait elapses (still paused -> caller re-invokes).
    long waitSeconds = 90;
    if (a.params.contains("wait-seconds") && a.params["wait-seconds"].is_string()) {
        const long v = std::strtol(a.params["wait-seconds"].get<std::string>().c_str(), nullptr, 10);
        if (v > 0) waitSeconds = v;
    }
    const DWORD start = GetTickCount();
    const DWORD budgetMs = static_cast<DWORD>(waitSeconds) * 1000u;
    for (;;) {
        Sleep(1500);
        if (GetTickCount() - start >= budgetMs) {
            return emit(json{{"ok", true},
                             {"result", {{"resumed", false}, {"waiting", true}, {"state", "paused-for-human"},
                                         {"hint", "operator has not handed back yet; keep waiting by polling "
                                                  "`session status` until state is agent-active (they hand back with "
                                                  "the hand-back hotkey, default Ctrl+Alt+B). Only call request-human "
                                                  "again to change the reason - it re-pauses if they already handed back."}}}},
                        a.format, 0);
        }
        json statusResp;
        PipeResult r = transact(instance, makeReq(ipc::kCmdSession, json::object(), json::array({"status"})),
                                a.timeoutMs, statusResp);
        if (!r.ok) continue;  // transient poll failure: keep waiting within the budget, don't abort
        std::string state;
        if (statusResp.contains("result") && statusResp["result"].is_object()) {
            state = statusResp["result"].value("state", std::string());
        }
        if (state == "agent-active") {
            return emit(json{{"ok", true}, {"result", {{"resumed", true}, {"state", state}}}}, a.format, 0);
        }
        if (state == "idle") {
            return emit(json{{"ok", true},
                             {"result", {{"resumed", false}, {"sessionEnded", true}, {"state", state}}}},
                        a.format, 0);
        }
        // else still paused-for-human -> keep polling until resumed, ended, or budget elapsed
    }
}

}  // namespace

namespace {
std::string wideToUtf8(const wchar_t* w) {
    if (!w || !*w) return {};
    int n = WideCharToMultiByte(CP_UTF8, 0, w, -1, nullptr, 0, nullptr, nullptr);
    if (n <= 0) return {};
    std::string s(static_cast<std::size_t>(n - 1), '\0');
    WideCharToMultiByte(CP_UTF8, 0, w, -1, s.data(), n, nullptr, nullptr);
    return s;
}
}  // namespace

int main() {
    // Read the UNICODE command line and convert to UTF-8 ourselves. The ANSI argv would
    // mangle non-ASCII --type text (umlauts, etc.) before it reaches the target.
    int wargc = 0;
    LPWSTR* wargv = CommandLineToArgvW(GetCommandLineW(), &wargc);
    std::vector<std::string> store;
    store.reserve(wargc > 0 ? static_cast<std::size_t>(wargc) : 1);
    for (int i = 0; i < wargc; ++i) store.push_back(wideToUtf8(wargv[i]));
    if (wargv) LocalFree(wargv);

    std::vector<char*> argv;
    for (auto& s : store) argv.push_back(const_cast<char*>(s.c_str()));
    argv.push_back(nullptr);

    Args a = parseArgs(static_cast<int>(store.size()), argv.data());
    if (a.usageError) {
        return emit(makeError(ipc::kErrBadRequest, a.usageMessage,
                              "try: pckvmctl help"),
                    a.format, 2);
    }
    // `--help` on any subcommand prints that command's usage and exits, before instance discovery
    // or any lease check — so it works with nothing running and no session held.
    if (a.params.contains("help") && a.command != ipc::kCmdHelp) return cmdHelpFor(a);
    // Refuse unknown flags rather than forwarding them to be silently ignored.
    if (json flagError; !validateFlags(a, flagError)) return emit(flagError, a.format, 2);
    if (a.command == ipc::kCmdList) return cmdList(a);
    if (a.command == ipc::kCmdHelp) return cmdHelp(a);
    if (a.command == ipc::kCmdRequestHuman) return cmdRequestHuman(a);
    return cmdForward(a);
}
