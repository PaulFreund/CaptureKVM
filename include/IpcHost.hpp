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
};
