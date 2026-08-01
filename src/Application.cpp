#define _CRT_RAND_S  // enable rand_s (OS CSPRNG); must precede any <stdlib.h>, which Windows.h pulls in
#include "Application.hpp"
#include "DeviceEnumeration.hpp"
#include "IpcServer.hpp"

#ifndef MOD_NOREPEAT
#define MOD_NOREPEAT 0x4000
#endif


#include <algorithm>
#include <array>
#include <chrono>
#include <cctype>
#include <cstdlib>
#include <cstring>
#include <filesystem>
#include <fstream>
#include <iomanip>
#include <sstream>
#include <string>
#include <string_view>
#include <stdexcept>
#include <thread>
#include <cmath>
#include <shellapi.h>

namespace
{
    // 128 random bits from the OS CSPRNG (rand_s -> RtlGenRandom), hex-encoded -> the session-owner
    // token. Binding injection to this token means a client that lacks it (e.g. something speaking raw
    // JSON to the pipe) is refused NOT_LEASE_OWNER. CAVEAT: the owner must pass the token on the
    // pckvmctl command line, so a same-user process that scrapes process command lines (WMI) during a
    // live inject could observe it. The token is therefore defense-in-depth, NOT a full substitute for
    // confining the perception tier — which is why the scout is still not run on the classified box.
    // Defined here (before its use in ipcSessionAcquire) so it is in scope.
    std::string generateSessionToken()
    {
        unsigned int w[4] = {0, 0, 0, 0};
        for (unsigned int& x : w)
        {
            if (rand_s(&x) != 0) x = 0;  // rand_s only fails on a bad argument, which cannot happen here
        }
        std::ostringstream oss;
        oss << std::hex << std::setfill('0');
        for (unsigned int x : w) oss << std::setw(8) << x;
        return oss.str();
    }

    constexpr wchar_t kWindowClassName[] = L"PCKVM.GC573.Window";
    constexpr int kDefaultWidth = 1920;
    constexpr int kDefaultHeight = 1080;

    constexpr UINT_PTR kTimerRenderDuringInteraction = 0x7101;
    const std::string kAudioSourceVideoSentinel = "@video";
    constexpr unsigned int kSerialBaudRateDefault = 6000000;

    std::wstring utf8ToWide(const std::string& text)
    {
        if (text.empty())
        {
            return L"";
        }
        const int required = MultiByteToWideChar(CP_UTF8, 0, text.c_str(), static_cast<int>(text.size()), nullptr, 0);
        if (required <= 0)
        {
            return L"";
        }
        std::wstring result(static_cast<std::size_t>(required), L'\0');
        MultiByteToWideChar(CP_UTF8, 0, text.c_str(), static_cast<int>(text.size()), result.data(), required);
        return result;
    }

    void logApp(const std::string& message)
    {
        std::ofstream("pckvm.log", std::ios::app) << message << '\n';
    }
}

Application::Application() = default;
Application::~Application()
{
    running_ = false;
    if (ipcServer_)
    {
        ipcServer_->stop();
        ipcServer_.reset();
    }
    inputCaptureManager_.setEnabled(false);
    microphoneCapture_.stop();
    audioPlayback_.stop();
    serialStreamer_.stop();
    directShowCapture_.stop();
    renderer_.shutdown();
    unregisterMenuHotkey();
    destroyWindow();
}

// -----------------------------------------------------------------------------
// IPC host seams. These are the ONLY entry points the IPC server threads use to
// read app state; everything is copied out under a lock so the server never
// races the main/render threads (docs RV6).
// -----------------------------------------------------------------------------

std::string Application::resolveInstanceName() const
{
    if (!settings_.instanceName.empty())
    {
        return settings_.instanceName;
    }
    // Derive from the directory the exe lives in, e.g. "DRV CaptureKVMBridge" -> "DRV".
    wchar_t buf[MAX_PATH];
    const DWORD n = GetModuleFileNameW(nullptr, buf, static_cast<DWORD>(std::size(buf)));
    std::string dirName;
    if (n > 0)
    {
        std::filesystem::path exePath(buf, buf + n);
        dirName = exePath.parent_path().filename().string();
    }
    // First whitespace-delimited token, keeping only filesystem/pipe-safe chars.
    std::string token;
    for (char c : dirName)
    {
        if (std::isspace(static_cast<unsigned char>(c)))
        {
            if (!token.empty()) break;
            continue;
        }
        if (std::isalnum(static_cast<unsigned char>(c)) || c == '-' || c == '_')
        {
            token.push_back(c);
        }
    }
    return token.empty() ? std::string("pckvm") : token;
}

void Application::publishIpcSnapshot()
{
    IpcStateSnapshot s;
    s.instance = resolveInstanceName();
    s.purpose = settings_.purpose;
    s.targetLayout = settings_.targetLayout;

    s.videoCapturing = running_;
    s.videoDevice = directShowCapture_.currentDeviceFriendlyName();
    s.videoWidth = currentSourceWidth_.load(std::memory_order_acquire);
    s.videoHeight = currentSourceHeight_.load(std::memory_order_acquire);
    const std::uint64_t frames = frameCounter_.load(std::memory_order_acquire);
    s.hasFrame = frames > 0;
    s.frameId = frames;
    s.captureGeneration = 0;
    const std::int64_t frameMs = lastFrameSteadyMs_.load(std::memory_order_acquire);
    s.lastFrameTime = std::chrono::steady_clock::time_point(std::chrono::milliseconds(frameMs));

    s.serialConnected = serialStreamer_.isConnected();
    s.serialPort = settings_.inputTargetDevice;
    s.serialBaud = settings_.serialBaudRate;

    s.inputCaptureEnabled = settings_.inputCaptureEnabled;
    s.relativeCaptureActive = inputCaptureManager_.relativeCaptureActive();
    s.menuOpen = overlay_.isMenuVisible();

    s.keepAliveEnabled = settings_.keepAliveEnabled;
    s.keepAliveIntervalSeconds = settings_.keepAliveIntervalSeconds;
    s.remoteControlEnabled = settings_.remoteControlEnabled;
    s.bridgeAbsoluteMouse = settings_.bridgeAbsoluteMouse;

    std::lock_guard<std::mutex> lock(ipcSnapshotMutex_);
    ipcSnapshot_ = std::move(s);
}

IpcStateSnapshot Application::ipcSnapshotState()
{
    std::lock_guard<std::mutex> lock(ipcSnapshotMutex_);
    return ipcSnapshot_;
}

bool Application::ipcCopyLatestFrame(IpcFrame& out)
{
    std::scoped_lock lock(frameMutex_);
    if (frameCounter_.load(std::memory_order_acquire) == 0)
    {
        return false;
    }
    const CpuFrame& src = frames_[frontBufferIndex_];
    if (src.data.empty() || src.width == 0 || src.height == 0)
    {
        return false;
    }
    out.width = src.width;
    out.height = src.height;
    out.stride = src.stride;
    out.timestamp100ns = src.timestamp100ns;
    out.frameId = frameCounter_.load(std::memory_order_acquire);
    out.bgra = src.data;  // copy; encoding happens off the lock
    return true;
}

// -----------------------------------------------------------------------------
// Automation session (leased ownership + human-in-the-loop, docs §8e).
//   Idle ── acquire ─▶ AgentActive ── pause ─▶ PausedForHuman
//     ▲                    │  ▲                     │
//     └──── release ───────┘  └──────  resume  ─────┘
// Physical input is forwarded to the target only in Idle/PausedForHuman; while the agent
// holds it (AgentActive), physical input is suspended and only injected input flows.
// -----------------------------------------------------------------------------

bool Application::ipcRemoteControlEnabled()
{
    std::lock_guard<std::mutex> lock(sessionMutex_);
    return settings_.remoteControlEnabled;
}

IpcSessionInfo Application::sessionInfoLocked() const
{
    IpcSessionInfo info;
    info.state = sessionState_;
    info.purpose = sessionPurpose_;
    info.pausedReason = sessionPausedReason_;
    info.remoteControlEnabled = settings_.remoteControlEnabled;
    if (sessionState_ != IpcSessionState::Idle && sessionTtlSeconds_ > 0)
    {
        // While paused, the TTL is held — measure to the pause instant, not "now".
        const auto ref = (sessionState_ == IpcSessionState::PausedForHuman)
                             ? sessionPausedTime_
                             : std::chrono::steady_clock::now();
        const auto elapsed = std::chrono::duration_cast<std::chrono::milliseconds>(ref - sessionAcquiredTime_).count();
        const long long ttlMs = static_cast<long long>(sessionTtlSeconds_) * 1000;
        info.ttlRemainingMs = ttlMs > elapsed ? (ttlMs - elapsed) : 0;
    }
    return info;
}

void Application::applySessionForwarding()
{
    // Called with sessionMutex_ held. Suspend physical forwarding only while AgentActive; the
    // take-back hotkey is armed whenever a session exists (agent-active or paused).
    inputCaptureManager_.setForwardingSuspended(sessionState_ == IpcSessionState::AgentActive);
    inputCaptureManager_.setSessionActive(sessionState_ != IpcSessionState::Idle);
}

// Shared, lock-held session transitions (caller holds sessionMutex_). Used by the IPC
// pause/resume/request-human paths and the operator take-back hotkey so the behaviour is
// identical however the transition is triggered.
void Application::pauseForHumanLocked(const std::string& reason, bool requiresHuman, bool byOperator)
{
    if (sessionState_ != IpcSessionState::AgentActive)
    {
        return;
    }
    sessionState_ = IpcSessionState::PausedForHuman;
    sessionPausedReason_ = reason;
    sessionResumeRequiresHuman_ = requiresHuman;
    pauseByOperator_ = byOperator;  // an operator take-back is sticky; it must not auto-expire
    sessionPausedTime_ = std::chrono::steady_clock::now();
    applySessionForwarding();
    inputCaptureManager_.releaseAllInjected();  // hand a clean device state back to the human
    logApp("[Session] paused for human (" + reason + ")");
}

void Application::resumeLocked()
{
    if (sessionState_ != IpcSessionState::PausedForHuman)
    {
        return;
    }
    // Don't count the paused interval against the TTL (the lease is held while paused).
    sessionAcquiredTime_ += (std::chrono::steady_clock::now() - sessionPausedTime_);
    sessionState_ = IpcSessionState::AgentActive;
    sessionPausedReason_.clear();
    sessionResumeRequiresHuman_ = false;
    applySessionForwarding();
    logApp("[Session] resumed");
}

// Operator-driven take-back / hand-back (Ctrl+Alt+P). Runs on the UI thread from the posted
// WM_INPUT_CAPTURE_TOGGLE_PAUSE message: agent-active -> paused (human reclaims); paused ->
// resumed (control handed back); idle -> nothing.
void Application::toggleSessionPauseFromHost()
{
    std::lock_guard<std::mutex> lock(sessionMutex_);
    if (sessionState_ == IpcSessionState::AgentActive)
    {
        pauseForHumanLocked("operator took control", /*requiresHuman=*/true, /*byOperator=*/true);
    }
    else if (sessionState_ == IpcSessionState::PausedForHuman)
    {
        // Release any physically-held modifier keys (notably those of this hand-back combo) on the
        // target while forwarding is still active, so nothing stays stuck down once we resume and
        // the key-ups get dropped. clearModifierState publishes a zeroed report here (it only
        // suppresses that publish once forwarding is suspended).
        inputCaptureManager_.clearModifierState();
        resumeLocked();
    }
}

// Take-back broadcast from another pckvm instance (see takebackBroadcastMessage): some instance saw
// the hotkey, decided the operator wasn't on its screen, and told everyone to hand control back.
// Pause-only on purpose — a keypress aimed at one screen must never resume a session on another,
// so this can only ever move control toward the operator.
void Application::pauseSessionFromHost()
{
    std::lock_guard<std::mutex> lock(sessionMutex_);
    if (sessionState_ == IpcSessionState::AgentActive)
    {
        pauseForHumanLocked("operator took control", /*requiresHuman=*/true, /*byOperator=*/true);
    }
}

// Hand-back counterpart: PausedForHuman -> AgentActive, on the operator's own screen only. Never
// pauses, so the hand-back gesture can't take control away from an operator by accident either.
void Application::resumeSessionFromHost()
{
    std::lock_guard<std::mutex> lock(sessionMutex_);
    if (sessionState_ == IpcSessionState::PausedForHuman)
    {
        // Release any physically-held modifier keys (notably this combo's own) on the target while
        // forwarding is still active, so nothing stays stuck down once the key-ups get dropped.
        inputCaptureManager_.clearModifierState();
        resumeLocked();
    }
}

std::string Application::pauseHotkeyLabel() const
{
    return hotkeyLabel(settings_.pauseHotkey);
}

std::string Application::resumeHotkeyLabel() const
{
    return hotkeyLabel(settings_.resumeHotkey);
}

std::string Application::hotkeyLabel(const HotkeyConfig& h) const
{
    // settings_ is only mutated on the UI thread (startup + overlay), same thread as the banner.
    std::string s;
    if (h.requireCtrl) s += "Ctrl+";
    if (h.requireShift) s += "Shift+";
    if (h.requireAlt) s += "Alt+";
    if (h.requireWin) s += "Win+";
    const unsigned vk = h.virtualKey;
    if ((vk >= 'A' && vk <= 'Z') || (vk >= '0' && vk <= '9'))
    {
        s += static_cast<char>(vk);
    }
    else
    {
        std::ostringstream oss;
        oss << "VK_0x" << std::uppercase << std::hex << std::setw(2) << std::setfill('0') << vk;
        s += oss.str();
    }
    return s;
}

IpcSessionResult Application::ipcSessionAcquire(int ttlSeconds, const std::string& purpose)
{
    std::lock_guard<std::mutex> lock(sessionMutex_);
    IpcSessionResult r;
    if (!settings_.remoteControlEnabled)
    {
        r.errorCode = "REMOTE_CONTROL_DISABLED";
        r.errorMessage = "remote control is disabled; enable it in settings first";
        r.info = sessionInfoLocked();
        return r;
    }
    // SAFETY: never grant agent control unless the operator's take-back hotkey is actually armed
    // (the low-level keyboard hook is installed). Otherwise the agent could inject with no way for
    // the operator to reclaim. This couples "agent may act" to "operator may reclaim".
    if (!inputCaptureManager_.isEnabled())
    {
        r.errorCode = "RECLAIM_UNAVAILABLE";
        r.errorMessage = "input capture (and the take-back hotkey) is not active; enable it before "
                         "granting agent control so control can always be reclaimed";
        r.info = sessionInfoLocked();
        return r;
    }
    if (sessionState_ != IpcSessionState::Idle)
    {
        r.errorCode = "SESSION_BUSY";
        r.errorMessage = "an automation session is already active";
        r.info = sessionInfoLocked();
        return r;
    }
    sessionState_ = IpcSessionState::AgentActive;
    sessionPurpose_ = purpose;
    sessionPausedReason_.clear();
    sessionResumeRequiresHuman_ = false;  // a fresh lease starts without a pending human checkpoint
    sessionOwnerToken_ = generateSessionToken();  // bind injection to this acquirer
    // Clamp the agent-chosen TTL to a hard ceiling so a misbehaving agent can't disable the
    // unattended auto-release by requesting a near-infinite lease.
    int ttl = ttlSeconds > 0 ? ttlSeconds : kDefaultTtlSeconds;
    sessionTtlSeconds_ = ttl > kMaxTtlSeconds ? kMaxTtlSeconds : ttl;
    sessionAcquiredTime_ = std::chrono::steady_clock::now();
    applySessionForwarding();
    inputCaptureManager_.releaseAllInjected();  // start the handoff from a known-zero device state
    logApp("[Session] acquired (" + (purpose.empty() ? std::string("no purpose") : purpose) + ")");
    r.ok = true;
    r.token = sessionOwnerToken_;  // returned ONLY here — the acquirer keeps it; never in session status
    r.info = sessionInfoLocked();
    return r;
}

IpcSessionResult Application::ipcSessionRelease()
{
    std::lock_guard<std::mutex> lock(sessionMutex_);
    IpcSessionResult r;
    if (sessionState_ == IpcSessionState::PausedForHuman && sessionResumeRequiresHuman_)
    {
        // Refuse: otherwise the agent could release a human-required pause and re-acquire to
        // bypass the checkpoint (defeating a request-human or an operator take-back). Only the
        // operator's hotkey lifts it; it also self-expires after kMaxPauseSeconds.
        r.errorCode = "RELEASE_REQUIRES_HUMAN";
        r.errorMessage = "cannot release a human-required pause; the operator hands back with " + resumeHotkeyLabel();
        r.info = sessionInfoLocked();
        return r;
    }
    sessionState_ = IpcSessionState::Idle;
    sessionPurpose_.clear();
    sessionPausedReason_.clear();
    sessionResumeRequiresHuman_ = false;
    sessionOwnerToken_.clear();
    applySessionForwarding();
    inputCaptureManager_.releaseAllInjected();  // fail-safe: drop any held keys/buttons
    logApp("[Session] released");
    r.ok = true;
    r.info = sessionInfoLocked();
    return r;
}

IpcSessionResult Application::ipcSessionPause(const std::string& reason)
{
    std::lock_guard<std::mutex> lock(sessionMutex_);
    IpcSessionResult r;
    if (sessionState_ == IpcSessionState::Idle)
    {
        r.errorCode = "NO_SESSION";
        r.errorMessage = "no automation session to pause";
        r.info = sessionInfoLocked();
        return r;
    }
    // `session pause` is an agent self-pause, so the agent may resume it (requiresHuman=false).
    pauseForHumanLocked(reason, /*requiresHuman=*/false);  // no-op unless AgentActive
    r.ok = true;
    r.info = sessionInfoLocked();
    return r;
}

IpcSessionResult Application::ipcSessionResume()
{
    std::lock_guard<std::mutex> lock(sessionMutex_);
    IpcSessionResult r;
    if (sessionState_ != IpcSessionState::PausedForHuman)
    {
        r.errorCode = "NOT_PAUSED";
        r.errorMessage = "session is not paused";
        r.info = sessionInfoLocked();
        return r;
    }
    if (sessionResumeRequiresHuman_)
    {
        // A request-human or operator take-back can only be lifted by the operator's hotkey, so
        // an agent cannot un-pause its own human checkpoint over IPC.
        r.errorCode = "RESUME_REQUIRES_HUMAN";
        r.errorMessage = "this pause can only be lifted by the operator (" + resumeHotkeyLabel() + ")";
        r.info = sessionInfoLocked();
        return r;
    }
    resumeLocked();
    r.ok = true;
    r.info = sessionInfoLocked();
    return r;
}

IpcSessionResult Application::ipcRequestHuman(const std::string& reason)
{
    std::lock_guard<std::mutex> lock(sessionMutex_);
    IpcSessionResult r;
    if (sessionState_ == IpcSessionState::Idle)
    {
        r.errorCode = "NO_SESSION";
        r.errorMessage = "no active session; acquire one before requesting a human";
        r.info = sessionInfoLocked();
        return r;
    }
    if (sessionState_ == IpcSessionState::AgentActive)
    {
        pauseForHumanLocked(reason, /*requiresHuman=*/true);
    }
    else
    {
        // Already paused (e.g. by an operator take-back or a prior request): surface the current
        // ask and keep it human-required. Do NOT re-run the AgentActive->Paused transition (that
        // would falsely re-pause a just-resumed session on a racing re-invoke), and do NOT touch
        // sessionPausedTime_ — it is both the max-pause reference and the reference resumeLocked
        // uses to credit the paused interval back to the TTL, so moving it would wrongly charge
        // the human's deliberation time against the lease.
        sessionPausedReason_ = reason;
        sessionResumeRequiresHuman_ = true;
        logApp("[Session] request-human reason updated (" + reason + ")");
    }
    r.ok = true;
    r.info = sessionInfoLocked();
    return r;
}

IpcSessionInfo Application::ipcSessionStatus()
{
    std::lock_guard<std::mutex> lock(sessionMutex_);
    return sessionInfoLocked();
}

void Application::checkSessionExpiry()
{
    std::lock_guard<std::mutex> lock(sessionMutex_);
    if (sessionState_ == IpcSessionState::Idle)
    {
        return;
    }
    const auto now = std::chrono::steady_clock::now();
    bool expire = false;
    if (sessionState_ == IpcSessionState::AgentActive && sessionTtlSeconds_ > 0)
    {
        if (std::chrono::duration_cast<std::chrono::seconds>(now - sessionAcquiredTime_).count() >= sessionTtlSeconds_)
        {
            expire = true;
        }
    }
    else if (sessionState_ == IpcSessionState::PausedForHuman && !pauseByOperator_)
    {
        // An operator take-back is sticky — control stays with the operator until they hand back or
        // release, so it never reverts to the agent. Only an agent-initiated pause (request-human /
        // session pause) self-expires after being forgotten.
        if (std::chrono::duration_cast<std::chrono::seconds>(now - sessionPausedTime_).count() >= kMaxPauseSeconds)
        {
            expire = true;
        }
    }
    if (expire)
    {
        logApp("[Session] expired; releasing");
        sessionState_ = IpcSessionState::Idle;
        sessionPurpose_.clear();
        sessionPausedReason_.clear();
        sessionResumeRequiresHuman_ = false;
        sessionOwnerToken_.clear();
        applySessionForwarding();
        inputCaptureManager_.releaseAllInjected();  // fail-safe: drop any held keys/buttons
    }
}

void Application::startExpiryWatchdog()
{
    if (watchdogRunning_.exchange(true, std::memory_order_acq_rel))
    {
        return;  // already running
    }
    expiryWatchdog_ = std::thread([this]() {
        while (watchdogRunning_.load(std::memory_order_acquire))
        {
            checkSessionExpiry();  // thread-safe (locks sessionMutex_); independent of the render loop
            checkRenderStall();    // release the session if the reclaim/UI thread has stalled
            std::this_thread::sleep_for(std::chrono::milliseconds(200));
        }
    });
}

void Application::stopExpiryWatchdog()
{
    if (!watchdogRunning_.exchange(false, std::memory_order_acq_rel))
    {
        return;
    }
    if (expiryWatchdog_.joinable())
    {
        expiryWatchdog_.join();
    }
}

void Application::forceReleaseSessionForOperator(const std::string& reason)
{
    // Operator-authorized hard release: ends any session regardless of a human-required hold (that
    // guard only stops the AGENT from releasing). Used when the operator takes full control by other
    // means (e.g. disabling input capture).
    std::lock_guard<std::mutex> lock(sessionMutex_);
    if (sessionState_ == IpcSessionState::Idle)
    {
        return;
    }
    logApp("[Session] force-released by operator (" + reason + ")");
    sessionState_ = IpcSessionState::Idle;
    sessionPurpose_.clear();
    sessionPausedReason_.clear();
    sessionResumeRequiresHuman_ = false;
    sessionOwnerToken_.clear();
    applySessionForwarding();
    inputCaptureManager_.releaseAllInjected();
}

void Application::checkRenderStall()
{
    const std::int64_t last = lastRenderActivityMs_.load(std::memory_order_acquire);
    if (last == 0)
    {
        return;  // render loop hasn't started yet
    }
    const std::int64_t nowMs = std::chrono::duration_cast<std::chrono::milliseconds>(
                                   std::chrono::steady_clock::now().time_since_epoch())
                                   .count();
    if (nowMs - last < kRenderStallReleaseMs)
    {
        return;  // render loop is healthy
    }
    std::lock_guard<std::mutex> lock(sessionMutex_);
    if (sessionState_ == IpcSessionState::AgentActive)
    {
        // The render/UI thread hosts the take-back hotkey and the banner. If it has stalled, the
        // operator cannot reclaim or even see the state, so the agent must not keep control.
        logApp("[Session] render/UI thread stalled; releasing session for safety");
        sessionState_ = IpcSessionState::Idle;
        sessionPurpose_.clear();
        sessionPausedReason_.clear();
        sessionResumeRequiresHuman_ = false;
        sessionOwnerToken_.clear();
        applySessionForwarding();
        inputCaptureManager_.releaseAllInjected();
    }
}

namespace
{
    std::int8_t clampToInt8(int v)
    {
        return static_cast<std::int8_t>(std::clamp(v, -128, 127));
    }
}

IpcInjectResult Application::ipcInjectMouse(const IpcMouseAction& a)
{
    IpcInjectResult r;
    {
        std::lock_guard<std::mutex> lock(sessionMutex_);
        if (!settings_.remoteControlEnabled)
        {
            r.errorCode = "REMOTE_CONTROL_DISABLED";
            r.errorMessage = "remote control is disabled";
            return r;
        }
        if (sessionState_ != IpcSessionState::AgentActive)
        {
            r.errorCode = "NO_ACTIVE_SESSION";
            r.errorMessage = "acquire an agent-active session first (pckvmctl session acquire)";
            return r;
        }
        if (a.token != sessionOwnerToken_)
        {
            r.errorCode = "NOT_LEASE_OWNER";
            r.errorMessage = "inject refused: present the session-owner token from `session acquire` "
                             "(--token). Only the tier that holds the lease may inject.";
            return r;
        }
    }

    // Absolute positioning needs a bridge whose firmware enumerates the absolute HID interface.
    // Fail loudly on a relative-only instance (e.g. SINA) rather than silently sending reports the
    // bridge will misparse — the caller learns to use --move dx,dy instead.
    if (a.hasMoveTo && !settings_.bridgeAbsoluteMouse)
    {
        r.errorCode = "BAD_REQUEST";
        r.errorMessage = "--move-to needs an absolute-capable bridge; this instance is relative-only "
                         "(bridgeAbsoluteMouse is false). Use --move dx,dy.";
        return r;
    }

    if (a.releaseAll)
    {
        inputCaptureManager_.releaseInjectedMouse();
        r.ok = true;
        return r;
    }

    // Validate all button names before doing anything (so a typo does not half-execute).
    auto bitOf = [](const std::string& n) { return InputCaptureManager::mouseButtonNameToBit(n); };
    for (const auto* list : {&a.down, &a.up, &a.click})
    {
        for (const auto& b : *list)
        {
            if (bitOf(b) == 0)
            {
                r.errorCode = "BAD_REQUEST";
                r.errorMessage = "unknown mouse button '" + b + "' (use left|right|middle|x1|x2)";
                return r;
            }
        }
    }

    // Execute atomically: buttons-down -> move -> wheel -> clicks -> buttons-up.
    for (const auto& b : a.down) inputCaptureManager_.injectMouseButton(bitOf(b), true);
    if (a.hasMove)
    {
        // Bound the magnitude so an absurd value cannot spin the chunk loop for a very long time.
        constexpr int kMaxMove = 20000;
        inputCaptureManager_.injectMouseMove(std::clamp(a.dx, -kMaxMove, kMaxMove),
                                             std::clamp(a.dy, -kMaxMove, kMaxMove));
    }
    if (a.hasMoveTo)
        inputCaptureManager_.injectMouseMoveAbsolute(a.absX, a.absY);
    if (a.wheel != 0 || a.pan != 0)
        inputCaptureManager_.injectMouseWheel(clampToInt8(a.wheel), clampToInt8(a.pan));
    for (const auto& b : a.click)
    {
        const int taps = a.doubleClick ? 2 : 1;
        for (int i = 0; i < taps; ++i)
        {
            inputCaptureManager_.injectMouseButton(bitOf(b), true);
            inputCaptureManager_.injectMouseButton(bitOf(b), false);
        }
    }
    for (const auto& b : a.up) inputCaptureManager_.injectMouseButton(bitOf(b), false);
    r.ok = true;
    return r;
}

IpcInjectResult Application::ipcInjectKeyboard(const IpcKeyboardAction& a)
{
    IpcInjectResult r;
    {
        std::lock_guard<std::mutex> lock(sessionMutex_);
        if (!settings_.remoteControlEnabled)
        {
            r.errorCode = "REMOTE_CONTROL_DISABLED";
            r.errorMessage = "remote control is disabled";
            return r;
        }
        if (sessionState_ != IpcSessionState::AgentActive)
        {
            r.errorCode = "NO_ACTIVE_SESSION";
            r.errorMessage = "acquire an agent-active session first (pckvmctl session acquire)";
            return r;
        }
        if (a.token != sessionOwnerToken_)
        {
            r.errorCode = "NOT_LEASE_OWNER";
            r.errorMessage = "inject refused: present the session-owner token from `session acquire` "
                             "(--token). Only the tier that holds the lease may inject.";
            return r;
        }
    }

    if (a.releaseAll)
    {
        inputCaptureManager_.releaseInjectedKeys();
        r.ok = true;
        return r;
    }

    // Resolve a hold token to either a modifier bit or a key usage.
    auto resolveHold = [](const std::string& tok, std::uint8_t& mod, std::uint8_t& usage) -> bool {
        mod = InputCaptureManager::modifierNameToBit(tok);
        if (mod != 0) { usage = 0; return true; }
        usage = InputCaptureManager::keyNameToUsage(tok);
        return usage != 0;
    };

    // Validate everything first.
    for (const auto* list : {&a.down, &a.up})
    {
        for (const auto& t : *list)
        {
            std::uint8_t m = 0, u = 0;
            if (!resolveHold(t, m, u))
            {
                r.errorCode = "BAD_REQUEST";
                r.errorMessage = "unknown key or modifier '" + t + "'";
                return r;
            }
        }
    }
    for (const auto& combo : a.tap)
    {
        std::uint8_t u = 0, m = 0;
        if (!InputCaptureManager::parseKeyCombo(combo, u, m))
        {
            r.errorCode = "BAD_REQUEST";
            r.errorMessage = "unknown key combo '" + combo + "'";
            return r;
        }
    }
    std::string layout = a.layout;
    if (layout.empty())
    {
        std::lock_guard<std::mutex> lock(sessionMutex_);
        layout = settings_.targetLayout;
    }
    if (!a.type.empty() && layout != "de" && layout != "us")
    {
        r.errorCode = "BAD_REQUEST";
        r.errorMessage = "unknown layout '" + layout + "' (use de|us)";
        return r;
    }

    // Execute: hold-down -> taps -> release-up.
    for (const auto& t : a.down)
    {
        std::uint8_t m = 0, u = 0;
        resolveHold(t, m, u);
        if (m != 0) inputCaptureManager_.injectModifier(m, true);
        else inputCaptureManager_.injectKeyUsage(u, true);
    }
    for (const auto& combo : a.tap)
    {
        std::uint8_t u = 0, m = 0;
        InputCaptureManager::parseKeyCombo(combo, u, m);
        inputCaptureManager_.injectKeyTap(u, m);
    }
    if (!a.type.empty())
    {
        inputCaptureManager_.injectType(a.type, layout, r.unmapped);
    }
    for (const auto& t : a.up)
    {
        std::uint8_t m = 0, u = 0;
        resolveHold(t, m, u);
        if (m != 0) inputCaptureManager_.injectModifier(m, false);
        else inputCaptureManager_.injectKeyUsage(u, false);
    }
    r.ok = true;
    return r;
}

int Application::run()
{
    {
        std::ofstream("pckvm.log", std::ios::trunc) << "[App] Launching viewer" << std::endl;
    }
    logApp("[App] Starting initialization");

    loadPersistentSettings();
    parseCommandLine();
    audioEnabled_ = shouldEnableCaptureAudio();
    logApp(std::string("[App] Audio capture ") + (audioEnabled_ ? "enabled" : "disabled"));

    if (!createWindow(kDefaultWidth, kDefaultHeight))
    {
        logApp("[App] Failed to create window");
        return EXIT_FAILURE;
    }

    if (!registerMenuHotkey())
    {
        logApp("[App] Failed to register menu hotkey");
    }

    if (!renderer_.initialize(hwnd_))
    {
        logApp("[App] Failed to initialize renderer");
        destroyWindow();
        return EXIT_FAILURE;
    }
    logApp("[App] Renderer initialized");

    if (!overlay_.initialize(hwnd_, renderer_))
    {
        logApp("[App] Failed to initialize ImGui overlay");
        // Continue without overlay
    }

    running_ = true;

    logApp("[App] Starting DirectShow capture");

    try
    {
        DirectShowCapture::Options captureOptions;
        captureOptions.deviceMoniker = settings_.videoDeviceMoniker;
        captureOptions.enableAudio = audioEnabled_;
        captureOptions.desiredWidth = settings_.videoPreferredWidth;
        captureOptions.desiredHeight = settings_.videoPreferredHeight;

        directShowCapture_.start([this](const DirectShowCapture::Frame& frame) {
            handleFrame(frame);
        }, captureOptions);
        logApp("[App] DirectShow capture started successfully");
    }
    catch (const std::exception& ex)
    {
        running_ = false;
        logApp(std::string("[App] DirectShow capture start failed: ") + ex.what());
        return EXIT_FAILURE;
    }
    catch (...)
    {
        running_ = false;
        logApp("[App] DirectShow capture start failed: unknown exception");
        return EXIT_FAILURE;
    }


    serialStreamer_.start();
    applySerialTargetSetting();
    applyInputCaptureSetting();
    applyMicrophoneCaptureSetting();
    applyAudioPlaybackSetting();

    {
        DWORD sessionId = 0;
        ProcessIdToSessionId(GetCurrentProcessId(), &sessionId);
        const std::string instance = resolveInstanceName();
        publishIpcSnapshot();  // seed a snapshot before the server can be queried
        ipcServer_ = std::make_unique<IpcServer>(*this, instance, sessionId);
        if (ipcServer_->start())
        {
            logApp("[App] IPC server listening on " + ipcServer_->pipePath());
        }
        else
        {
            logApp("[App] IPC server failed to start");
            ipcServer_.reset();
        }
    }

    // SAFETY: enforce the lease TTL / max-pause on a dedicated thread, independent of the render
    // loop, so a UI/render stall can never leave the agent injecting with the auto-release frozen.
    startExpiryWatchdog();
    logApp("[App] Entering render loop");
    renderLoop();
    logApp("[App] Render loop exited");
    stopExpiryWatchdog();

    if (ipcServer_)
    {
        ipcServer_->stop();
        ipcServer_.reset();
    }

    inputCaptureManager_.setEnabled(false);
    microphoneCapture_.stop();
    audioPlayback_.stop();
    serialStreamer_.stop();

    directShowCapture_.stop();
    logApp("[App] DirectShow capture stopped");
    std::string captureError = directShowCapture_.consumeLastError();
    const bool anyFrames = frameCounter_.load(std::memory_order_acquire) > 0;

    overlay_.shutdown();
    renderer_.shutdown();
    logApp("[App] Renderer shutdown");

    if (captureError.empty() && !anyFrames)
    {
        const std::string deviceLabel = directShowCapture_.currentDeviceFriendlyName();
        captureError = "No video frames received from '" + (deviceLabel.empty() ? std::string("the selected capture device") : deviceLabel) + "'. Confirm a valid input signal and that no other application is using the device.";
    }

    if (!captureError.empty())
    {
        logApp(std::string("[App] Reporting error: ") + captureError);
    }

    unregisterMenuHotkey();
    destroyWindow();
    logApp("[App] Window destroyed");

    return captureError.empty() ? EXIT_SUCCESS : EXIT_FAILURE;
}

void Application::parseCommandLine()
{
    int argc = 0;
    LPWSTR* argv = CommandLineToArgvW(GetCommandLineW(), &argc);
    if (!argv)
    {
        return;
    }

    bool enableAudio = settings_.audioPlaybackEnabled;
    for (int i = 1; i < argc; ++i)
    {
        std::wstring_view arg(argv[i]);
        if (arg == L"--enable-audio" || arg == L"--audio")
        {
            enableAudio = true;
        }
        else if (arg == L"--disable-audio" || arg == L"--no-audio")
        {
            enableAudio = false;
        }
    }

    if (enableAudio != settings_.audioPlaybackEnabled)
    {
        settings_.audioPlaybackEnabled = enableAudio;
        if (settings_.audioPlaybackEnabled && settings_.audioDeviceMoniker.empty())
        {
            settings_.audioDeviceMoniker = kAudioSourceVideoSentinel;
        }
        savePersistentSettings();
    }

    audioEnabled_ = shouldEnableCaptureAudio();
    LocalFree(argv);
}

LRESULT CALLBACK Application::windowProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam)
{
    if (msg == WM_NCCREATE)
    {
        auto* cs = reinterpret_cast<CREATESTRUCT*>(lParam);
        auto* self = static_cast<Application*>(cs->lpCreateParams);
        SetWindowLongPtr(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
        return TRUE;
    }

    auto* self = reinterpret_cast<Application*>(GetWindowLongPtr(hwnd, GWLP_USERDATA));
    if (!self)
    {
        return DefWindowProc(hwnd, msg, wParam, lParam);
    }

    // Cross-instance take-back. RegisterWindowMessage ids are resolved at runtime, so this can't be
    // a switch case and has to be tested before the switch.
    //
    // Every instance gets this, including the one whose hook saw the key, and each answers for
    // ITSELF: the screen the operator is on toggles (so they can hand control back too), everyone
    // else only pauses. Deciding here rather than in the hook is the point — the hook that fires is
    // whichever instance started last, and letting it decide for the fleet meant the operator's own
    // screen could never resume.
    if (msg == takebackBroadcastMessage())
    {
        if (wParam == kTakebackReclaim)
        {
            // Emergency path: every instance pauses, no ownership test. The operator pressed the
            // key to TAKE control, so this must never hand any machine to an agent, and it must
            // not depend on us correctly guessing which screen they meant.
            self->pauseSessionFromHost();
        }
        else if (self->inputCaptureManager_.isOperatorsInstance())
        {
            // Hand-back: only the screen the operator is actually on resumes. Guessing wrong here
            // just means nothing resumes, which is the harmless direction.
            self->resumeSessionFromHost();
        }
        self->requestImmediateRender();  // update the banner right away
        return 0;
    }

    if (self->overlay_.processEvent(hwnd, msg, wParam, lParam))
    {
        return 1;
    }

    switch (msg)
    {
    case WM_SIZE:
    {
        const UINT width = LOWORD(lParam);
        const UINT height = HIWORD(lParam);
        self->renderer_.onResize(width, height);
        logApp("[App] WM_SIZE -> " + std::to_string(width) + "x" + std::to_string(height));
        self->updateInputCaptureBounds();
        return 0;
    }
    case WM_MOVE:
        self->updateInputCaptureBounds();
        return 0;
    case WM_ENTERSIZEMOVE:
        SetTimer(hwnd, kTimerRenderDuringInteraction, 16, nullptr);
        self->renderFrame(true);
        return 0;
    case WM_EXITSIZEMOVE:
        KillTimer(hwnd, kTimerRenderDuringInteraction);
        self->renderFrame(true);
        self->updateInputCaptureBounds();
        return 0;
    case WM_TIMER:
        if (wParam == kTimerRenderDuringInteraction)
        {
            self->renderFrame(true);
            return 0;
        }
        return 0;
    case WM_ACTIVATEAPP:
        if (wParam)
        {
            self->registerMenuHotkey();
        }
        else
        {
            self->unregisterMenuHotkey();
            self->inputCaptureManager_.clearModifierState();
        }
        self->updateInputCaptureBounds();
        return 0;
    case WM_SETFOCUS:
        self->registerMenuHotkey();
        self->updateInputCaptureBounds();
        return 0;
    case WM_KILLFOCUS:
        self->unregisterMenuHotkey();
        self->inputCaptureManager_.clearModifierState();
        self->updateInputCaptureBounds();
        return 0;
    case WM_SHOWWINDOW:
        if (!wParam)
        {
            self->inputCaptureManager_.clearModifierState();
        }
        self->updateInputCaptureBounds();
        return 0;
    case WM_ACTIVATE:
        if (LOWORD(wParam) == WA_INACTIVE)
        {
            self->inputCaptureManager_.clearModifierState();
        }
        self->updateInputCaptureBounds();
        return 0;
    case WM_KEYDOWN:
        if (wParam == VK_F11)
        {
            self->toggleFullscreen();
            return 0;
        }
        if (wParam == 'G')
        {
            const bool newState = !self->renderer_.debugGradientEnabled();
            self->renderer_.setDebugGradient(newState);
            return 0;
        }
        break;
    case WM_GETMINMAXINFO:
        if (self->applyLockedWindowSize(reinterpret_cast<MINMAXINFO*>(lParam)))
        {
            return 0;
        }
        break;
    case WM_HOTKEY:
        if (self->ignoreMenuHotkeyUntil_ != 0)
        {
            const DWORD now = GetTickCount();
            if (now <= self->ignoreMenuHotkeyUntil_)
            {
                self->ignoreMenuHotkeyUntil_ = 0;
                return 0;
            }
            self->ignoreMenuHotkeyUntil_ = 0;
        }
        if (wParam == self->menuHotkeyId_ && self->isMenuHotkeySatisfied())
        {
            self->showSettingsMenu();
            return 0;
        }
        break;
    case WM_INPUT_CAPTURE_SHOW_MENU:
        self->ignoreMenuHotkeyUntil_ = GetTickCount() + 250;
        self->showSettingsMenu();
        return 0;
    case WM_INPUT_CAPTURE_TOGGLE_FULLSCREEN:
        self->toggleFullscreen();
        return 0;
    case WM_INPUT_CAPTURE_TOGGLE_PAUSE:
        self->toggleSessionPauseFromHost();
        self->requestImmediateRender();  // update the banner right away
        return 0;
    case WM_INPUT_CAPTURE_UPDATE_CLIP:
        self->inputCaptureManager_.applyCursorClip(wParam != 0);
        return 0;
    case WM_CLOSE:
        logApp("[App] WM_CLOSE received");
        break;
    case WM_DESTROY:
        logApp("[App] WM_DESTROY received");
        PostQuitMessage(0);
        return 0;
    default:
        break;
    }

    return DefWindowProc(hwnd, msg, wParam, lParam);
}

bool Application::createWindow(int width, int height)
{
    logApp("[App] Registering window class");
    WNDCLASSEXW wc{};
    wc.cbSize = sizeof(WNDCLASSEX);
    wc.style = CS_HREDRAW | CS_VREDRAW;
    wc.lpfnWndProc = &Application::windowProc;
    wc.hInstance = GetModuleHandle(nullptr);
    wc.hCursor = LoadCursor(nullptr, IDC_ARROW);
    wc.lpszClassName = kWindowClassName;

    if (!RegisterClassExW(&wc))
    {
        logApp("[App] RegisterClassExW failed");
        return false;
    }
    classRegistered_ = true;

    DWORD style = WS_OVERLAPPEDWINDOW | WS_VISIBLE;
    RECT rect{0, 0, width, height};
    AdjustWindowRect(&rect, style, FALSE);

    hwnd_ = CreateWindowExW(
        WS_EX_APPWINDOW,
        kWindowClassName,
        L"CaptureKVM",
        style,
        CW_USEDEFAULT,
        CW_USEDEFAULT,
        rect.right - rect.left,
        rect.bottom - rect.top,
        nullptr,
        nullptr,
        GetModuleHandle(nullptr),
        this);

    if (!hwnd_)
    {
        logApp("[App] CreateWindowExW failed");
        return false;
    }

    if (!SetWindowTextW(hwnd_, L"CaptureKVM"))
    {
        logApp("[App] SetWindowTextW failed");
    }

    ShowWindow(hwnd_, SW_SHOW);
    UpdateWindow(hwnd_);
    inputCaptureManager_.setTargetWindow(hwnd_);
    updateInputCaptureBounds();
    RECT initialClient{};
    if (GetClientRect(hwnd_, &initialClient))
    {
        lockedClientWidth_ = initialClient.right - initialClient.left;
        lockedClientHeight_ = initialClient.bottom - initialClient.top;
    }
    updateWindowResizeMode();
    logApp("[App] Window created");
    return true;
}

void Application::destroyWindow()
{
    if (hwnd_)
    {
        inputCaptureManager_.setCaptureRegion(RECT{}, false);
        inputCaptureManager_.setTargetWindow(nullptr);
        DestroyWindow(hwnd_);
        hwnd_ = nullptr;
    }
    if (classRegistered_)
    {
        UnregisterClassW(kWindowClassName, GetModuleHandle(nullptr));
        classRegistered_ = false;
    }
}

void Application::handleFrame(const DirectShowCapture::Frame& frame)
{
    lastFrameSteadyMs_.store(
        std::chrono::duration_cast<std::chrono::milliseconds>(
            std::chrono::steady_clock::now().time_since_epoch())
            .count(),
        std::memory_order_release);
    std::scoped_lock lock(frameMutex_);

    int backIndex = 1 - frontBufferIndex_;
    CpuFrame& dst = frames_[backIndex];

    dst.timestamp100ns = frame.timestamp100ns;

    const std::uint32_t frameWidth = frame.width;
    const std::uint32_t frameHeight = frame.height;
    const std::uint32_t stride = frame.stride != 0 ? frame.stride : frameWidth * 4;

    dst.width = frameWidth;
    dst.height = frameHeight;

    const std::uint32_t knownWidth = currentSourceWidth_.load(std::memory_order_acquire);
    const std::uint32_t knownHeight = currentSourceHeight_.load(std::memory_order_acquire);
    if (frameWidth != knownWidth || frameHeight != knownHeight)
    {
        pendingSourceWidth_.store(frameWidth, std::memory_order_release);
        pendingSourceHeight_.store(frameHeight, std::memory_order_release);
        sourceChangePending_.store(true, std::memory_order_release);
    }

    inputCaptureManager_.setTargetResolution(static_cast<int>(frameWidth), static_cast<int>(frameHeight));

    const std::size_t requiredBytes = static_cast<std::size_t>(stride) * frameHeight;
    if (frame.dataSize < requiredBytes)
    {
        logApp("[App] Warning: frame data shorter than expected (" + std::to_string(frame.dataSize) + " < " + std::to_string(requiredBytes) + ")");
    }

    dst.stride = stride;
    dst.data.resize(requiredBytes);

    const bool bottomUp = frame.bottomUp;

    if (frame.data && frame.dataSize > 0)
    {
        const auto* srcRows = static_cast<const std::uint8_t*>(frame.data);
        if (!bottomUp)
        {
            for (std::uint32_t y = 0; y < frameHeight; ++y)
            {
                const std::size_t offset = static_cast<std::size_t>(y) * stride;
                const std::size_t copyBytes = std::min<std::size_t>(stride, frame.dataSize - offset);
                std::memcpy(dst.data.data() + offset, srcRows + offset, copyBytes);
                if (copyBytes < stride)
                {
                    std::memset(dst.data.data() + offset + copyBytes, 0, stride - copyBytes);
                }
            }
        }
        else
        {
            for (std::uint32_t y = 0; y < frameHeight; ++y)
            {
                const std::uint32_t srcIndex = frameHeight - 1 - y;
                const std::size_t srcOffset = static_cast<std::size_t>(srcIndex) * stride;
                const std::size_t dstOffset = static_cast<std::size_t>(y) * stride;
                const std::size_t copyBytes = std::min<std::size_t>(stride, frame.dataSize - srcOffset);
                std::memcpy(dst.data.data() + dstOffset, srcRows + srcOffset, copyBytes);
                if (copyBytes < stride)
                {
                    std::memset(dst.data.data() + dstOffset + copyBytes, 0, stride - copyBytes);
                }
            }
        }
    }
    else
    {
        std::memset(dst.data.data(), 0, dst.data.size());
    }

    static std::atomic<bool> loggedPixels{false};
    if (!loggedPixels.exchange(true))
    {
        logApp("[App] Stored frame size=" + std::to_string(dst.data.size()) + " stride=" + std::to_string(dst.stride));
        auto logPixel = [&](const char* label, std::size_t row, std::size_t col) {
            if (row < dst.height && col < dst.width)
            {
                const std::size_t offset = row * dst.stride + col * 4;
                if (offset + 3 < dst.data.size())
                {
                    const auto* px = dst.data.data() + offset;
                    std::ostringstream oss;
                    oss << "[App] Sample pixel " << label << " (row=" << row << ", col=" << col << ") = "
                        << std::hex << std::uppercase
                        << std::setw(2) << std::setfill('0') << static_cast<int>(px[0])
                        << std::setw(2) << static_cast<int>(px[1])
                        << std::setw(2) << static_cast<int>(px[2])
                        << std::setw(2) << static_cast<int>(px[3]);
                    logApp(oss.str());
                }
            }
        };
        logPixel("top-left", 0, 0);
        logPixel("center", dst.height / 2, dst.width / 2);
        logPixel("bottom-right", dst.height - 1, dst.width - 1);
    }

    frontBufferIndex_ = backIndex;
    frameCounter_.fetch_add(1, std::memory_order_acq_rel);

    static std::atomic<bool> logged{false};
    if (!logged.exchange(true))
    {
        logApp("[App] First frame received: " + std::to_string(dst.width) + "x" + std::to_string(dst.height) + " stride=" + std::to_string(dst.stride));
    }
}

void Application::renderLoop()
{
    MSG msg = {};

    while (running_)
    {
        while (PeekMessage(&msg, nullptr, 0, 0, PM_REMOVE))
        {
            if (msg.message == WM_QUIT)
            {
                logApp("[App] WM_QUIT in render loop");
                running_ = false;
                break;
            }
            TranslateMessage(&msg);
            DispatchMessage(&msg);
        }

        processPendingSourceDimensions();
        renderFrame(false);
    }
}

void Application::loadPersistentSettings()
{
    settings_ = settingsManager_.load();
    // Honor the saved bridge port (inputTargetDevice). Clearing it here forced serial
    // auto-detection, which grabs the *first* matching bridge — wrong when several bridges
    // are attached: a pckvmctl instance must stay pinned to its own COM port (and a dead
    // port like COM99 must stay a deliberate no-op, not silently resolve to a real bridge).
    if (settings_.menuHotkey.virtualKey == 0)
    {
        settings_.menuHotkey = SettingsManager::defaultMenuHotkey();
    }
    if (settings_.pauseHotkey.virtualKey == 0)
    {
        settings_.pauseHotkey = SettingsManager::defaultPauseHotkey();
    }
    if (settings_.serialBaudRate == 0)
    {
        settings_.serialBaudRate = kSerialBaudRateDefault;
    }
    if (settings_.audioPlaybackEnabled && settings_.audioDeviceMoniker.empty())
    {
        settings_.audioDeviceMoniker = kAudioSourceVideoSentinel;
    }
    settings_.mouseAbsoluteMode = false;
    inputCaptureManager_.setAbsoluteMode(settings_.mouseAbsoluteMode);
    inputCaptureManager_.setInjectReportDelayMs(settings_.injectReportDelayMs);
    inputCaptureManager_.setInjectMoveDelayMs(settings_.injectMoveDelayMs);
    inputCaptureManager_.setPauseHotkey(settings_.pauseHotkey.virtualKey,
                                        settings_.pauseHotkey.requireCtrl,
                                        settings_.pauseHotkey.requireShift,
                                        settings_.pauseHotkey.requireAlt,
                                        settings_.pauseHotkey.requireWin);
    inputCaptureManager_.setResumeHotkey(settings_.resumeHotkey.virtualKey,
                                         settings_.resumeHotkey.requireCtrl,
                                         settings_.resumeHotkey.requireShift,
                                         settings_.resumeHotkey.requireAlt,
                                         settings_.resumeHotkey.requireWin);
    audioEnabled_ = shouldEnableCaptureAudio();
}

void Application::savePersistentSettings()
{
    settingsManager_.save(settings_);
}

bool Application::registerMenuHotkey()
{
    if (!hwnd_)
    {
        menuHotkeyRegistered_ = false;
        inputCaptureManager_.setMenuChordEnabled(false);
        return false;
    }

    unregisterMenuHotkey();

    HotkeyConfig hotkey = settings_.menuHotkey;
    if (hotkey.virtualKey == 0)
    {
        hotkey = SettingsManager::defaultMenuHotkey();
        settings_.menuHotkey = hotkey;
        savePersistentSettings();
    }

    UINT modifiers = MOD_NOREPEAT;
    if (hotkey.requireCtrl || hotkey.requireRightCtrl)
    {
        modifiers |= MOD_CONTROL;
    }
    if (hotkey.requireShift)
    {
        modifiers |= MOD_SHIFT;
    }
    if (hotkey.requireAlt)
    {
        modifiers |= MOD_ALT;
    }
    if (hotkey.requireWin)
    {
        modifiers |= MOD_WIN;
    }

    inputCaptureManager_.setMenuChordEnabled(true);

    if (RegisterHotKey(hwnd_, static_cast<int>(menuHotkeyId_), modifiers, static_cast<UINT>(hotkey.virtualKey)))
    {
        menuHotkeyRegistered_ = true;
        return true;
    }

    menuHotkeyRegistered_ = false;
    return false;
}

void Application::unregisterMenuHotkey()
{
    if (hwnd_ && menuHotkeyRegistered_)
    {
        UnregisterHotKey(hwnd_, static_cast<int>(menuHotkeyId_));
    }
    menuHotkeyRegistered_ = false;
    inputCaptureManager_.setMenuChordEnabled(false);
}

void Application::showSettingsMenu()
{
    overlay_.toggleMenu(*this);
}

void Application::setKeepAliveEnabled(bool enabled)
{
    settings_.keepAliveEnabled = enabled;
    lastKeepAliveTime_ = std::chrono::steady_clock::now();
    savePersistentSettings();
}

void Application::setKeepAliveIntervalSeconds(unsigned int seconds)
{
    if (seconds < 5) seconds = 5;     // floor — anything faster is silly
    if (seconds > 3600) seconds = 3600; // cap — one hour
    settings_.keepAliveIntervalSeconds = seconds;
    savePersistentSettings();
}

void Application::processKeepAlive()
{
    if (!settings_.keepAliveEnabled) return;
    if (!settings_.inputCaptureEnabled) return;

    const auto now = std::chrono::steady_clock::now();
    const auto elapsed = std::chrono::duration_cast<std::chrono::seconds>(now - lastKeepAliveTime_).count();
    if (elapsed < static_cast<long long>(settings_.keepAliveIntervalSeconds)) {
        return;
    }
    lastKeepAliveTime_ = now;

    // Send a tiny relative mouse jiggle: +1 px right then -1 px right.
    // Net movement is zero pixels but resets idle timers on the target OS.
    // Skip if the user is actively interacting (cursor is captured) to avoid
    // perturbing real input.
    if (inputCaptureManager_.relativeCaptureActive()) {
        return;
    }

    std::array<std::uint8_t, 5> jiggle{};
    jiggle[0] = 0;                                       // buttons
    jiggle[1] = static_cast<std::uint8_t>(1);            // dx = +1
    jiggle[2] = 0;                                       // dy
    jiggle[3] = 0;                                       // wheel
    jiggle[4] = 0;                                       // pan
    serialStreamer_.publishMouseReport(jiggle);

    jiggle[1] = static_cast<std::uint8_t>(-1);           // dx = -1
    serialStreamer_.publishMouseReport(jiggle);
}

bool Application::isMenuHotkeySatisfied() const
{
    const HotkeyConfig& hotkey = settings_.menuHotkey.virtualKey != 0 ? settings_.menuHotkey : SettingsManager::defaultMenuHotkey();

    if (hotkey.chordVirtualKey != 0)
    {
        if ((GetAsyncKeyState(static_cast<int>(hotkey.chordVirtualKey)) & 0x8000) == 0)
        {
            return false;
        }
    }

    if (hotkey.requireRightCtrl)
    {
        if ((GetAsyncKeyState(VK_RCONTROL) & 0x8000) == 0)
        {
            return false;
        }
    }
    else if (hotkey.requireCtrl)
    {
        if ((GetAsyncKeyState(VK_CONTROL) & 0x8000) == 0)
        {
            return false;
        }
    }

    if (hotkey.requireShift && (GetAsyncKeyState(VK_SHIFT) & 0x8000) == 0)
    {
        return false;
    }
    if (hotkey.requireAlt && (GetAsyncKeyState(VK_MENU) & 0x8000) == 0)
    {
        return false;
    }
    if (hotkey.requireWin)
    {
        const bool leftWin = (GetAsyncKeyState(VK_LWIN) & 0x8000) != 0;
        const bool rightWin = (GetAsyncKeyState(VK_RWIN) & 0x8000) != 0;
        if (!(leftWin || rightWin))
        {
            return false;
        }
    }

    return true;
}

void Application::applyAudioPlaybackSetting()
{
    const bool useVideoAudio = shouldUseVideoAudio();
    if (settings_.audioPlaybackEnabled && useVideoAudio && settings_.audioDeviceMoniker != kAudioSourceVideoSentinel)
    {
        if (settings_.audioDeviceMoniker.empty() || settings_.audioDeviceMoniker == settings_.videoDeviceMoniker)
        {
            settings_.audioDeviceMoniker = kAudioSourceVideoSentinel;
            savePersistentSettings();
        }
    }

    const bool desiredCaptureAudio = shouldEnableCaptureAudio();

    if (desiredCaptureAudio != audioEnabled_)
    {
        audioEnabled_ = desiredCaptureAudio;
        restartVideoCapture();
    }

    if (settings_.audioPlaybackEnabled && !useVideoAudio)
    {
        if (!settings_.audioDeviceMoniker.empty())
        {
            audioPlayback_.start(settings_.audioDeviceMoniker);
        }
        else
        {
            audioPlayback_.stop();
        }
    }
    else
    {
        audioPlayback_.stop();
    }
}

void Application::applyInputCaptureSetting()
{
    settings_.mouseAbsoluteMode = false;
    inputCaptureManager_.setAbsoluteMode(false);
    inputCaptureManager_.setEnabled(settings_.inputCaptureEnabled);
    if (menuHotkeyRegistered_)
    {
        inputCaptureManager_.setMenuChordEnabled(true);
    }
    else
    {
        inputCaptureManager_.setMenuChordEnabled(false);
    }
}

void Application::applyMicrophoneCaptureSetting()
{
    if (settings_.microphoneCaptureEnabled)
    {
        microphoneCapture_.start(settings_.microphoneDeviceId, serialStreamer_, settings_.microphoneAutoGain);
    }
    else
    {
        microphoneCapture_.stop();
    }
}

void Application::applySerialTargetSetting()
{
    if (!serialStreamer_.isRunning())
    {
        serialStreamer_.start();
    }
    const unsigned int baud = settings_.serialBaudRate == 0 ? kSerialBaudRateDefault : settings_.serialBaudRate;
    serialStreamer_.setBaudRate(baud);
    const std::wstring preferred = utf8ToWide(settings_.inputTargetDevice);
    serialStreamer_.setPreferredPort(preferred);
    serialStreamer_.requestReconnect();
}

void Application::setAudioPlaybackEnabled(bool enabled)
{
    if (settings_.audioPlaybackEnabled == enabled)
    {
        return;
    }

    settings_.audioPlaybackEnabled = enabled;
    if (settings_.audioPlaybackEnabled && settings_.audioDeviceMoniker.empty())
    {
        settings_.audioDeviceMoniker = kAudioSourceVideoSentinel;
    }
    savePersistentSettings();
    logApp(std::string("[App] Audio playback toggled -> ") + (settings_.audioPlaybackEnabled ? "enabled" : "disabled"));
    applyAudioPlaybackSetting();
}

void Application::setMicrophoneCaptureEnabled(bool enabled)
{
    if (settings_.microphoneCaptureEnabled == enabled)
    {
        return;
    }

    settings_.microphoneCaptureEnabled = enabled;
    savePersistentSettings();
    logApp(std::string("[App] Microphone capture toggled -> ") + (settings_.microphoneCaptureEnabled ? "enabled" : "disabled"));
    applyMicrophoneCaptureSetting();
}

void Application::setInputCaptureEnabled(bool enabled)
{
    if (settings_.inputCaptureEnabled == enabled)
    {
        return;
    }

    settings_.inputCaptureEnabled = enabled;
    savePersistentSettings();
    logApp(std::string("[App] Input capture toggled -> ") + (settings_.inputCaptureEnabled ? "enabled" : "disabled"));
    if (!enabled)
    {
        // Disabling capture tears down the take-back hook; end any agent session first so the agent
        // can never be left injecting while the operator has no armed hotkey to reclaim with.
        forceReleaseSessionForOperator("input capture disabled");
    }
    applyInputCaptureSetting();
}

void Application::selectVideoDevice(const std::string& moniker)
{
    if (settings_.videoDeviceMoniker == moniker)
    {
        return;
    }

    settings_.videoDeviceMoniker = moniker;
    settings_.videoPreferredWidth = 0;
    settings_.videoPreferredHeight = 0;
    savePersistentSettings();
    logApp(std::string("[App] Selected video capture device: ") + settings_.videoDeviceMoniker);
    restartVideoCapture();
    if (settings_.audioDeviceMoniker == kAudioSourceVideoSentinel && settings_.audioPlaybackEnabled)
    {
        applyAudioPlaybackSetting();
    }
    requestImmediateRender();
}

void Application::setVideoResolution(std::uint32_t width, std::uint32_t height)
{
    if (width == 0 || height == 0)
    {
        width = 0;
        height = 0;
    }

    if (settings_.videoPreferredWidth == width && settings_.videoPreferredHeight == height)
    {
        return;
    }

    settings_.videoPreferredWidth = width;
    settings_.videoPreferredHeight = height;
    savePersistentSettings();

    if (width == 0 || height == 0)
    {
        logApp("[App] Video resolution preference -> auto");
    }
    else
    {
        logApp("[App] Video resolution preference -> " + std::to_string(width) + "x" + std::to_string(height));
    }

    restartVideoCapture();
    requestImmediateRender();
}

void Application::selectAudioDevice(const std::string& moniker)
{
    std::string newMoniker = moniker.empty() ? kAudioSourceVideoSentinel : moniker;
    if (settings_.audioDeviceMoniker == newMoniker)
    {
        return;
    }

    settings_.audioDeviceMoniker = newMoniker;
    savePersistentSettings();
    const std::string logLabel = (settings_.audioDeviceMoniker == kAudioSourceVideoSentinel) ? std::string("video source audio") : settings_.audioDeviceMoniker;
    logApp(std::string("[App] Selected audio capture device: ") + logLabel);
    applyAudioPlaybackSetting();
    requestImmediateRender();
}

void Application::selectMicrophoneDevice(const std::string& endpointId)
{
    if (settings_.microphoneDeviceId == endpointId)
    {
        return;
    }

    settings_.microphoneDeviceId = endpointId;
    savePersistentSettings();
    logApp(std::string("[App] Selected microphone device: ") + settings_.microphoneDeviceId);
    if (settings_.microphoneCaptureEnabled)
    {
        applyMicrophoneCaptureSetting();
    }
    requestImmediateRender();
}

void Application::setVideoAllowResizing(bool enabled)
{
    if (settings_.videoAllowResizing == enabled)
    {
        return;
    }

    settings_.videoAllowResizing = enabled;
    savePersistentSettings();
    logApp(std::string("[App] Video allow resizing -> ") + (settings_.videoAllowResizing ? "enabled" : "disabled"));
    updateWindowResizeMode();

    if (!settings_.videoAllowResizing)
    {
        const std::uint32_t srcW = currentSourceWidth_.load(std::memory_order_acquire);
        const std::uint32_t srcH = currentSourceHeight_.load(std::memory_order_acquire);
        if (srcW > 0 && srcH > 0)
        {
            lockedClientWidth_ = static_cast<int>(srcW);
            lockedClientHeight_ = static_cast<int>(srcH);
        }
        else if (hwnd_)
        {
            RECT client{};
            if (GetClientRect(hwnd_, &client))
            {
                lockedClientWidth_ = client.right - client.left;
                lockedClientHeight_ = client.bottom - client.top;
            }
        }

        if (lockedClientWidth_ > 0 && lockedClientHeight_ > 0)
        {
            resizeWindowToClient(lockedClientWidth_, lockedClientHeight_);
        }
    }

    updateInputCaptureBounds();
    requestImmediateRender();
}

void Application::setVideoAspectMode(VideoAspectMode mode)
{
    if (settings_.videoAspectMode == mode)
    {
        return;
    }

    settings_.videoAspectMode = mode;
    savePersistentSettings();
    logApp(std::string("[App] Video aspect mode -> ") + std::to_string(static_cast<unsigned int>(mode)));
    updateInputCaptureBounds();
    requestImmediateRender();
}

void Application::requestImmediateRender()
{
    forceRender_.store(true, std::memory_order_release);
}

bool Application::uploadLatestFrame()
{
    std::unique_lock<std::mutex> lock(frameMutex_, std::try_to_lock);
    if (!lock.owns_lock())
    {
        return false;
    }

    const std::uint64_t latest = frameCounter_.load(std::memory_order_acquire);
    if (latest == lastPresentedFrame_)
    {
        return false;
    }

    const CpuFrame& src = frames_[frontBufferIndex_];
    if (src.data.empty() || src.width == 0 || src.height == 0)
    {
        return false;
    }

    renderer_.uploadFrame(src.data.data(), src.stride, src.width, src.height);
    lastPresentedFrame_ = latest;
    return true;
}

void Application::processPendingSourceDimensions()
{
    if (!sourceChangePending_.load(std::memory_order_acquire))
    {
        return;
    }

    const std::uint32_t newWidth = pendingSourceWidth_.load(std::memory_order_acquire);
    const std::uint32_t newHeight = pendingSourceHeight_.load(std::memory_order_acquire);
    if (newWidth != 0 && newHeight != 0)
    {
        applySourceDimensions(newWidth, newHeight);
    }
    sourceChangePending_.store(false, std::memory_order_release);
}

void Application::renderFrame(bool forcePresent)
{
    // Render-loop heartbeat: the watchdog uses this to detect a stalled UI thread (which hosts the
    // take-back hotkey + banner) and force-release any agent session so control cannot be held while
    // the operator's reclaim path is frozen.
    lastRenderActivityMs_.store(
        std::chrono::duration_cast<std::chrono::milliseconds>(
            std::chrono::steady_clock::now().time_since_epoch())
            .count(),
        std::memory_order_release);
    processPendingSourceDimensions();
    overlay_.newFrame();
    overlay_.buildUI(*this);
    overlay_.endFrame();
    // Sync menu visibility to input manager every frame — covers all close paths
    // (Escape, close button, clicking outside) without needing explicit callbacks.
    inputCaptureManager_.setMenuOpen(overlay_.isMenuVisible());
    processKeepAlive();
    checkSessionExpiry();  // enforce lease TTL / max-pause timeout
    publishIpcSnapshot();  // keep the IPC get-state view fresh

    const bool uploaded = uploadLatestFrame();
    const bool forced = forcePresent || forceRender_.exchange(false, std::memory_order_acq_rel);
    const bool overlayHasDraw = overlay_.hasDrawData();
    const bool hasFrame = (lastPresentedFrame_ != 0);

    if (uploaded || forced || overlayHasDraw || (forcePresent && hasFrame))
    {
        renderer_.render([&](ID3D12GraphicsCommandList* cmdList) {
            overlay_.render(cmdList);
        });
    }
    else if (!forcePresent)
    {
        std::this_thread::sleep_for(std::chrono::milliseconds(1));
    }
}

void Application::selectBridgeDevice(const SerialPortInfo& info, bool autoSelect)
{
    unsigned int suggestedBaud = settings_.serialBaudRate == 0 ? kSerialBaudRateDefault : settings_.serialBaudRate;
    if (!classifyBridgeDevice(info, &suggestedBaud))
    {
        if (suggestedBaud == 0)
        {
            suggestedBaud = kSerialBaudRateDefault;
        }
    }

    const bool deviceChanged = settings_.inputTargetDevice != info.portName;
    const bool baudChanged = settings_.serialBaudRate != suggestedBaud;
    if (!deviceChanged && !baudChanged && autoSelect)
    {
        return;
    }

    settings_.inputTargetDevice = info.portName;
    settings_.serialBaudRate = suggestedBaud;
    savePersistentSettings();

    logApp(std::string("[App] Bridge device -> ") + info.portName + " (baud " + std::to_string(suggestedBaud) + ")");

    serialStreamer_.setBaudRate(suggestedBaud);

    std::wstring preferred = utf8ToWide(info.portName);
    serialStreamer_.setPreferredPort(preferred);
    serialStreamer_.requestReconnect();
}

bool Application::classifyBridgeDevice(const SerialPortInfo& info, unsigned int* outBaud) const
{
    constexpr unsigned int kBaudEsp = kSerialBaudRateDefault;
    constexpr unsigned int kBaudAlt = kSerialBaudRateDefault;

    const std::string friendlyLower = toLowerCopy(info.friendlyName);
    const std::string descLower = toLowerCopy(info.deviceDescription);

    auto hardwareMatch = [&](const std::string& vidToken, const std::string& pidToken) {
        for (const auto& id : info.hardwareIds)
        {
            std::string idLower = toLowerCopy(id);
            if (idLower.find(vidToken) != std::string::npos && idLower.find(pidToken) != std::string::npos)
            {
                return true;
            }
        }
        return false;
    };

    const bool isEsp = hardwareMatch("vid_303a", "pid_1001") ||
                       friendlyLower.find("usb jtag/serial debug unit") != std::string::npos ||
                       descLower.find("usb jtag/serial debug unit") != std::string::npos;

    const bool isAlt = hardwareMatch("vid_1a86", "pid_55d3") ||
                       friendlyLower.find("usb single serial") != std::string::npos ||
                       descLower.find("usb single serial") != std::string::npos;

    const bool isCh340 = hardwareMatch("vid_1a86", "pid_7523") ||
                         friendlyLower.find("ch340") != std::string::npos ||
                         descLower.find("ch340") != std::string::npos;

    const bool isCp210x = hardwareMatch("vid_10c4", "pid_ea60") ||
                          friendlyLower.find("cp210x") != std::string::npos ||
                          descLower.find("cp210x") != std::string::npos;

    if (!isEsp && !isAlt && !isCh340 && !isCp210x)
    {
        return false;
    }

    if (outBaud)
    {
        *outBaud = isCp210x ? 3000000 : (isCh340 ? 2000000 : (isAlt ? kBaudAlt : kBaudEsp));
    }
    return true;
}

std::string Application::toLowerCopy(const std::string& text)
{
    std::string result = text;
    std::transform(result.begin(), result.end(), result.begin(), [](unsigned char ch) {
        return static_cast<char>(std::tolower(ch));
    });
    return result;
}

void Application::applySourceDimensions(std::uint32_t width, std::uint32_t height)
{
    if (width == 0 || height == 0)
    {
        return;
    }

    currentSourceWidth_.store(width, std::memory_order_release);
    currentSourceHeight_.store(height, std::memory_order_release);
    static std::uint32_t lastLoggedWidth = 0;
    static std::uint32_t lastLoggedHeight = 0;
    if (width != lastLoggedWidth || height != lastLoggedHeight)
    {
        logApp("[App] Active capture resolution -> " + std::to_string(width) + "x" + std::to_string(height));
        lastLoggedWidth = width;
        lastLoggedHeight = height;
    }

    lockedClientWidth_ = static_cast<int>(width);
    lockedClientHeight_ = static_cast<int>(height);

    if (hwnd_)
    {
        resizeWindowToClient(static_cast<int>(width), static_cast<int>(height));
        updateWindowResizeMode();
        updateInputCaptureBounds();
    }
}

bool Application::resizeWindowToClient(int width, int height)
{
    if (!hwnd_ || width <= 0 || height <= 0)
    {
        return false;
    }

    RECT current{};
    if (!GetClientRect(hwnd_, &current))
    {
        return false;
    }

    const int currentWidth = current.right - current.left;
    const int currentHeight = current.bottom - current.top;
    if (currentWidth == width && currentHeight == height)
    {
        return false;
    }

    RECT desired{0, 0, width, height};
    DWORD style = static_cast<DWORD>(GetWindowLongPtr(hwnd_, GWL_STYLE));
    DWORD exStyle = static_cast<DWORD>(GetWindowLongPtr(hwnd_, GWL_EXSTYLE));
    if (!AdjustWindowRectEx(&desired, style, FALSE, exStyle))
    {
        return false;
    }

    const int windowWidth = desired.right - desired.left;
    const int windowHeight = desired.bottom - desired.top;

    if (!SetWindowPos(hwnd_, nullptr, 0, 0, windowWidth, windowHeight,
                      SWP_NOZORDER | SWP_NOMOVE | SWP_NOACTIVATE | SWP_NOSENDCHANGING))
    {
        return false;
    }

    return true;
}

void Application::updateWindowResizeMode()
{
    if (!hwnd_)
    {
        return;
    }

    LONG_PTR style = GetWindowLongPtr(hwnd_, GWL_STYLE);
    if (style == 0)
    {
        return;
    }

    const LONG_PTR desiredStyle = settings_.videoAllowResizing
        ? (style | WS_THICKFRAME | WS_MAXIMIZEBOX)
        : (style & ~(WS_THICKFRAME | WS_MAXIMIZEBOX));

    if (desiredStyle != style)
    {
        SetWindowLongPtr(hwnd_, GWL_STYLE, desiredStyle);
        SetWindowPos(hwnd_, nullptr, 0, 0, 0, 0,
                     SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
    }
}

void Application::toggleFullscreen()
{
    if (!hwnd_)
    {
        return;
    }

    if (!isFullscreen_)
    {
        preFullscreenStyle_ = static_cast<DWORD>(GetWindowLongPtr(hwnd_, GWL_STYLE));
        GetWindowRect(hwnd_, &preFullscreenRect_);

        HMONITOR monitor = MonitorFromWindow(hwnd_, MONITOR_DEFAULTTONEAREST);
        MONITORINFO mi{};
        mi.cbSize = sizeof(mi);
        GetMonitorInfo(monitor, &mi);

        const DWORD newStyle = (preFullscreenStyle_ & ~(WS_CAPTION | WS_THICKFRAME | WS_MINIMIZEBOX | WS_MAXIMIZEBOX | WS_SYSMENU)) | WS_POPUP;
        SetWindowLongPtr(hwnd_, GWL_STYLE, static_cast<LONG_PTR>(newStyle));
        SetWindowPos(hwnd_, HWND_TOP,
                     mi.rcMonitor.left, mi.rcMonitor.top,
                     mi.rcMonitor.right - mi.rcMonitor.left,
                     mi.rcMonitor.bottom - mi.rcMonitor.top,
                     SWP_FRAMECHANGED | SWP_NOACTIVATE);
        isFullscreen_ = true;
    }
    else
    {
        SetWindowLongPtr(hwnd_, GWL_STYLE, static_cast<LONG_PTR>(preFullscreenStyle_));
        SetWindowPos(hwnd_, nullptr,
                     preFullscreenRect_.left, preFullscreenRect_.top,
                     preFullscreenRect_.right - preFullscreenRect_.left,
                     preFullscreenRect_.bottom - preFullscreenRect_.top,
                     SWP_FRAMECHANGED | SWP_NOACTIVATE | SWP_NOZORDER);
        isFullscreen_ = false;
    }

    updateInputCaptureBounds();
}

bool Application::applyLockedWindowSize(MINMAXINFO* info) const
{
    if (!info || settings_.videoAllowResizing || !hwnd_ || lockedClientWidth_ <= 0 || lockedClientHeight_ <= 0 || isFullscreen_)
    {
        return false;
    }

    RECT rect{0, 0, lockedClientWidth_, lockedClientHeight_};
    DWORD style = static_cast<DWORD>(GetWindowLongPtr(hwnd_, GWL_STYLE));
    DWORD exStyle = static_cast<DWORD>(GetWindowLongPtr(hwnd_, GWL_EXSTYLE));
    if (!AdjustWindowRectEx(&rect, style, FALSE, exStyle))
    {
        return false;
    }

    const int width = rect.right - rect.left;
    const int height = rect.bottom - rect.top;
    info->ptMinTrackSize.x = width;
    info->ptMinTrackSize.y = height;
    info->ptMaxTrackSize.x = width;
    info->ptMaxTrackSize.y = height;
    return true;
}

RECT Application::computeVideoViewport(const RECT& clientRect, bool& valid) const
{
    valid = false;
    RECT viewport{0, 0, 0, 0};

    const LONG clientWidth = clientRect.right - clientRect.left;
    const LONG clientHeight = clientRect.bottom - clientRect.top;
    if (clientWidth <= 0 || clientHeight <= 0)
    {
        return viewport;
    }

    const std::uint32_t srcWidth = currentSourceWidth_.load(std::memory_order_acquire);
    const std::uint32_t srcHeight = currentSourceHeight_.load(std::memory_order_acquire);
    if (srcWidth == 0 || srcHeight == 0)
    {
        return viewport;
    }

    switch (settings_.videoAspectMode)
    {
    case VideoAspectMode::Stretch:
        viewport.left = 0;
        viewport.top = 0;
        viewport.right = clientWidth;
        viewport.bottom = clientHeight;
        valid = true;
        return viewport;

    case VideoAspectMode::Maintain:
    {
        const double srcAspect = static_cast<double>(srcWidth) / static_cast<double>(srcHeight);
        const double clientAspect = static_cast<double>(clientWidth) / static_cast<double>(clientHeight);
        constexpr double epsilon = 1e-4;

        int viewportWidth = static_cast<int>(clientWidth);
        int viewportHeight = static_cast<int>(clientHeight);
        if (std::abs(clientAspect - srcAspect) > epsilon)
        {
            if (clientAspect > srcAspect)
            {
                viewportHeight = static_cast<int>(clientHeight);
                viewportWidth = static_cast<int>(std::round(static_cast<double>(viewportHeight) * srcAspect));
            }
            else
            {
                viewportWidth = static_cast<int>(clientWidth);
                viewportHeight = static_cast<int>(std::round(static_cast<double>(viewportWidth) / srcAspect));
            }
        }

        viewportWidth = std::max(1, std::min(viewportWidth, static_cast<int>(clientWidth)));
        viewportHeight = std::max(1, std::min(viewportHeight, static_cast<int>(clientHeight)));

        const int offsetX = (static_cast<int>(clientWidth) - viewportWidth) / 2;
        const int offsetY = (static_cast<int>(clientHeight) - viewportHeight) / 2;

        viewport.left = offsetX;
        viewport.top = offsetY;
        viewport.right = offsetX + viewportWidth;
        viewport.bottom = offsetY + viewportHeight;
        valid = true;
        return viewport;
    }

    case VideoAspectMode::Capture:
    {
        double scale = std::min<double>(static_cast<double>(clientWidth) / static_cast<double>(srcWidth),
                                        static_cast<double>(clientHeight) / static_cast<double>(srcHeight));
        if (scale <= 0.0)
        {
            scale = 1.0;
        }
        if (scale > 1.0)
        {
            scale = 1.0; // never upscale beyond native resolution
        }

        int viewportWidth = static_cast<int>(std::round(static_cast<double>(srcWidth) * scale));
        int viewportHeight = static_cast<int>(std::round(static_cast<double>(srcHeight) * scale));
        viewportWidth = std::max(1, std::min(viewportWidth, static_cast<int>(clientWidth)));
        viewportHeight = std::max(1, std::min(viewportHeight, static_cast<int>(clientHeight)));
        const int offsetX = (static_cast<int>(clientWidth) - viewportWidth) / 2;
        const int offsetY = (static_cast<int>(clientHeight) - viewportHeight) / 2;
        viewport.left = offsetX;
        viewport.top = offsetY;
        viewport.right = offsetX + viewportWidth;
        viewport.bottom = offsetY + viewportHeight;
        valid = true;
        return viewport;
    }
    }

    return viewport;
}

void Application::updateInputCaptureBounds()
{
    if (!hwnd_ || !IsWindowVisible(hwnd_))
    {
        inputCaptureManager_.setCaptureRegion(RECT{}, false);
        inputCaptureManager_.setVideoViewport(RECT{}, false);
        renderer_.setViewportRect(0.0f, 0.0f, 0.0f, 0.0f);
        return;
    }

    RECT client{};
    if (!GetClientRect(hwnd_, &client))
    {
        inputCaptureManager_.setCaptureRegion(RECT{}, false);
        inputCaptureManager_.setVideoViewport(RECT{}, false);
        return;
    }

    POINT topLeft{client.left, client.top};
    POINT bottomRight{client.right, client.bottom};
    ClientToScreen(hwnd_, &topLeft);
    ClientToScreen(hwnd_, &bottomRight);

    RECT screenRect{topLeft.x, topLeft.y, bottomRight.x, bottomRight.y};

    const bool windowHasArea = (screenRect.right > screenRect.left) && (screenRect.bottom > screenRect.top);
    const bool windowActive = !IsIconic(hwnd_) && GetForegroundWindow() == hwnd_ && windowHasArea;
    inputCaptureManager_.setCaptureRegion(screenRect, windowActive);

    bool viewportValid = false;
    RECT viewportClient = computeVideoViewport(client, viewportValid);

    if (!viewportValid)
    {
        inputCaptureManager_.setVideoViewport(RECT{}, false);
        const LONG clientWidth = client.right - client.left;
        const LONG clientHeight = client.bottom - client.top;
        renderer_.setViewportRect(0.0f,
                                  0.0f,
                                  static_cast<float>(std::max<LONG>(clientWidth, 0)),
                                  static_cast<float>(std::max<LONG>(clientHeight, 0)));
        return;
    }

    RECT viewportScreen{
        topLeft.x + viewportClient.left,
        topLeft.y + viewportClient.top,
        topLeft.x + viewportClient.right,
        topLeft.y + viewportClient.bottom
    };

    inputCaptureManager_.setVideoViewport(viewportScreen, viewportValid && windowActive);

    renderer_.setViewportRect(static_cast<float>(viewportClient.left),
                              static_cast<float>(viewportClient.top),
                              static_cast<float>(viewportClient.right - viewportClient.left),
                              static_cast<float>(viewportClient.bottom - viewportClient.top));
}

bool Application::shouldUseVideoAudio() const
{
    if (settings_.audioDeviceMoniker.empty())
    {
        return true;
    }
    if (settings_.audioDeviceMoniker == kAudioSourceVideoSentinel)
    {
        return true;
    }
    if (!settings_.videoDeviceMoniker.empty() && settings_.audioDeviceMoniker == settings_.videoDeviceMoniker)
    {
        return true;
    }
    return false;
}

bool Application::shouldEnableCaptureAudio() const
{
    return settings_.audioPlaybackEnabled && shouldUseVideoAudio();
}

void Application::restartVideoCapture()
{
    if (!running_)
    {
        return;
    }

    logApp("[App] Restarting video capture with updated settings");
    directShowCapture_.stop();

    {
        std::lock_guard<std::mutex> lock(frameMutex_);
        frames_[0] = CpuFrame{};
        frames_[1] = CpuFrame{};
    }
    frameCounter_.store(0, std::memory_order_release);
    lastPresentedFrame_ = 0;

    try
    {
        DirectShowCapture::Options options;
        options.deviceMoniker = settings_.videoDeviceMoniker;
        options.enableAudio = audioEnabled_;
        options.desiredWidth = settings_.videoPreferredWidth;
        options.desiredHeight = settings_.videoPreferredHeight;
        directShowCapture_.start([this](const DirectShowCapture::Frame& frame) {
            handleFrame(frame);
        }, options);
        logApp("[App] Video capture restarted successfully");
    }
    catch (const std::exception& ex)
    {
        logApp(std::string("[App] Failed to restart capture: ") + ex.what());
    }
    catch (...)
    {
        logApp("[App] Failed to restart capture: unknown error");
    }
}
