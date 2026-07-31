#pragma once

// -----------------------------------------------------------------------------
// The seam between the IPC server thread and the rest of pckvm.
//
// The IPC server must never poke at Application internals directly (that would
// race the main/render threads — see docs/cli-ipc-design.md RV6). Instead the
// Application implements IpcHost and hands the server two things safely:
//   * an immutable state snapshot (published by the main thread), and
//   * a locked copy of the latest video frame.
// Both are plain values the server can use off-thread.
// -----------------------------------------------------------------------------

#include <chrono>
#include <cstdint>
#include <string>
#include <vector>

// A cheap, immutable point-in-time view of the app, for `get-state`.
struct IpcStateSnapshot {
    std::string appVersion;
    std::string instance;
    std::string purpose;        // human label, e.g. "SINA prod" / "Mac test"
    std::string targetLayout;   // "de" | "us"

    // video
    bool          videoCapturing = false;
    std::string   videoDevice;
    std::uint32_t videoWidth = 0;
    std::uint32_t videoHeight = 0;
    bool          hasFrame = false;
    std::uint64_t frameId = 0;
    std::uint32_t captureGeneration = 0;
    std::chrono::steady_clock::time_point lastFrameTime{};

    // serial bridge
    bool          serialConnected = false;
    std::string   serialPort;
    unsigned      serialBaud = 0;

    // input
    bool inputCaptureEnabled = false;
    bool relativeCaptureActive = false;
    bool menuOpen = false;

    // config / capabilities
    bool     keepAliveEnabled = false;
    unsigned keepAliveIntervalSeconds = 0;
    bool     remoteControlEnabled = false;  // injection gate (later steps)
    bool     bridgeAbsoluteMouse = false;   // manually-configured capability
};

// ---- Automation session (leased ownership + human-in-the-loop) --------------
enum class IpcSessionState { Idle, AgentActive, PausedForHuman };

inline const char* IpcSessionStateName(IpcSessionState s) {
    switch (s) {
        case IpcSessionState::AgentActive: return "agent-active";
        case IpcSessionState::PausedForHuman: return "paused-for-human";
        default: return "idle";
    }
}

struct IpcSessionInfo {
    IpcSessionState state = IpcSessionState::Idle;
    std::string purpose;         // label recorded at acquire
    std::string pausedReason;    // why we paused (if PausedForHuman)
    long long ttlRemainingMs = 0;
    bool remoteControlEnabled = false;
};

// Result of a session mutation: ok, or an error code/message the server relays verbatim.
struct IpcSessionResult {
    bool ok = false;
    std::string errorCode;
    std::string errorMessage;
    IpcSessionInfo info;
    // Session-owner capability token, minted by `acquire` and returned ONLY to the acquiring
    // caller. Required on every subsequent inject. Deliberately never surfaced by `session
    // status`, so a same-user read-only client (the kvm-scout perception tier) cannot learn it.
    std::string token;
};

// ---- Injection actions ------------------------------------------------------
// One inject-mouse invocation, executed atomically in a fixed order:
// buttons-down -> move -> wheel/pan -> buttons-up (so a drag is expressible in one call).
struct IpcMouseAction {
    bool hasMove = false;
    int dx = 0, dy = 0;
    // Absolute positioning to a target-native pixel (from a get-text box / get-image). Needs an
    // absolute-capable bridge; refused (loudly) on a relative-only instance like SINA.
    bool hasMoveTo = false;
    int absX = 0, absY = 0;
    std::vector<std::string> down;   // buttons to press and hold
    std::vector<std::string> up;     // buttons to release
    std::vector<std::string> click;  // buttons to press+release
    bool doubleClick = false;
    int wheel = 0;
    int pan = 0;
    bool releaseAll = false;         // release every injected button
    std::string token;               // session-owner token from `acquire`; required to inject
};

// One inject-keyboard invocation. tap combos are pressed/released around any held modifiers.
struct IpcKeyboardAction {
    std::vector<std::string> tap;    // each entry a combo, e.g. "ctrl+alt+del" or "a"
    std::vector<std::string> down;   // keys/modifiers to hold
    std::vector<std::string> up;     // keys/modifiers to release
    std::string type;                // literal text to type (layout-mapped)
    std::string layout;              // per-call layout override ("de"|"us"); empty = configured
    bool releaseAll = false;         // zero report — release everything
    std::string token;               // session-owner token from `acquire`; required to inject
};

struct IpcInjectResult {
    bool ok = false;
    std::string errorCode;
    std::string errorMessage;
    // For --type: characters that could not be mapped to the target layout.
    std::vector<std::string> unmapped;
};

// A locked copy of one video frame: top-down BGRA, ready for WIC to encode.
struct IpcFrame {
    std::uint32_t width = 0;
    std::uint32_t height = 0;
    std::uint32_t stride = 0;         // bytes per row (>= width*4)
    std::uint64_t timestamp100ns = 0;
    std::uint64_t frameId = 0;
    std::vector<std::uint8_t> bgra;   // width*height in BGRA, top-down
};

class IpcHost {
public:
    virtual ~IpcHost() = default;

    // Cheap, thread-safe. Returns the most recently published snapshot.
    virtual IpcStateSnapshot ipcSnapshotState() = 0;

    // Copies the latest complete frame under the frame lock. Returns false if
    // no frame has been captured yet.
    virtual bool ipcCopyLatestFrame(IpcFrame& out) = 0;

    // ---- Automation session -------------------------------------------------
    // Whether injection is permitted at all (the settings gate). All of these are
    // safe to call from the IPC worker threads.
    virtual bool ipcRemoteControlEnabled() = 0;
    virtual IpcSessionResult ipcSessionAcquire(int ttlSeconds, const std::string& purpose) = 0;
    virtual IpcSessionResult ipcSessionRelease() = 0;
    virtual IpcSessionResult ipcSessionPause(const std::string& reason) = 0;
    virtual IpcSessionResult ipcSessionResume() = 0;
    // Agent asks the operator to take over a step. Like pause, but flags the pause as
    // human-required (only the operator's hotkey may lift it) and refreshes the reason/timer
    // even if already paused, so the current ask is what the banner shows.
    virtual IpcSessionResult ipcRequestHuman(const std::string& reason) = 0;
    virtual IpcSessionInfo ipcSessionStatus() = 0;

    // Injection — permitted only while an agent-active session is held. Return an error
    // (with code) otherwise.
    virtual IpcInjectResult ipcInjectMouse(const IpcMouseAction& action) = 0;
    virtual IpcInjectResult ipcInjectKeyboard(const IpcKeyboardAction& action) = 0;
};
