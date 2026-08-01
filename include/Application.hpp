#pragma once

#define UNICODE

#include "DirectShowCapture.hpp"
#include "D3DRenderer.hpp"
#include "Settings.hpp"
#include "SerialStreamer.hpp"
#include "InputCapture.hpp"
#include "MicrophoneCapture.hpp"
#include "AudioPlayback.hpp"
#include "OverlayUI.hpp"
#include "DeviceEnumeration.hpp"
#include "IpcHost.hpp"

#include <Windows.h>
#include <atomic>
#include <chrono>
#include <cstdint>
#include <memory>
#include <mutex>
#include <thread>
#include <string>
#include <vector>

class IpcServer;

class Application : public IpcHost {
public:
    Application();
    ~Application();

    int run();

    // IpcHost — thread-safe seams for the IPC server (docs RV6).
    IpcStateSnapshot ipcSnapshotState() override;
    bool ipcCopyLatestFrame(IpcFrame& out) override;
    bool ipcRemoteControlEnabled() override;
    IpcSessionResult ipcSessionAcquire(int ttlSeconds, const std::string& purpose) override;
    IpcSessionResult ipcSessionRelease() override;
    IpcSessionResult ipcSessionPause(const std::string& reason) override;
    IpcSessionResult ipcSessionResume() override;
    IpcSessionResult ipcRequestHuman(const std::string& reason) override;
    IpcSessionInfo ipcSessionStatus() override;
    IpcInjectResult ipcInjectMouse(const IpcMouseAction& action) override;
    IpcInjectResult ipcInjectKeyboard(const IpcKeyboardAction& action) override;

    // The configured take-back hotkey as a readable label (e.g. "Ctrl+Shift+P"), for the banner.
    std::string pauseHotkeyLabel() const;   // the reclaim gesture, e.g. "Ctrl+Alt+N"
    std::string resumeHotkeyLabel() const;  // the hand-back gesture, e.g. "Ctrl+Alt+B"
    std::string hotkeyLabel(const HotkeyConfig& h) const;

private:
    friend class OverlayUI;
    struct CpuFrame {
        std::uint32_t width = 0;
        std::uint32_t height = 0;
        std::uint32_t stride = 0;
        std::uint64_t timestamp100ns = 0;
        std::vector<std::uint8_t> data;
    };

    static LRESULT CALLBACK windowProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam);
    bool createWindow(int width, int height);
    void destroyWindow();
    void handleFrame(const DirectShowCapture::Frame& frame);
    void renderLoop();
    void parseCommandLine();
    void loadPersistentSettings();
    void savePersistentSettings();
    bool registerMenuHotkey();
    void unregisterMenuHotkey();
    void showSettingsMenu();
    bool isMenuHotkeySatisfied() const;
    void applyAudioPlaybackSetting();
    void applyInputCaptureSetting();
    void applyMicrophoneCaptureSetting();
    void applySerialTargetSetting();
    void updateInputCaptureBounds();
    void restartVideoCapture();
    bool shouldUseVideoAudio() const;
    bool shouldEnableCaptureAudio() const;
    void applySourceDimensions(std::uint32_t width, std::uint32_t height);
    bool resizeWindowToClient(int width, int height);
    void updateWindowResizeMode();
    bool applyLockedWindowSize(MINMAXINFO* info) const;
    RECT computeVideoViewport(const RECT& clientRect, bool& valid) const;
    bool uploadLatestFrame();
    void renderFrame(bool forcePresent);
    void toggleFullscreen();
    void setAudioPlaybackEnabled(bool enabled);
    void setMicrophoneCaptureEnabled(bool enabled);
    void setInputCaptureEnabled(bool enabled);
    void selectVideoDevice(const std::string& moniker);
    void selectAudioDevice(const std::string& moniker);
    void selectMicrophoneDevice(const std::string& endpointId);
    void setVideoResolution(std::uint32_t width, std::uint32_t height);
    void setVideoAllowResizing(bool enabled);
    void setVideoAspectMode(VideoAspectMode mode);
    void setKeepAliveEnabled(bool enabled);
    void setKeepAliveIntervalSeconds(unsigned int seconds);
    void processKeepAlive();
    void requestImmediateRender();
    std::string resolveInstanceName() const;
    void publishIpcSnapshot();
    void processPendingSourceDimensions();
    void selectBridgeDevice(const SerialPortInfo& info, bool autoSelect);
    bool classifyBridgeDevice(const SerialPortInfo& info, unsigned int* outBaud) const;
    static std::string toLowerCopy(const std::string& text);
    HWND hwnd() const { return hwnd_; }
    AppSettings& settings() { return settings_; }
    const AppSettings& settings() const { return settings_; }
    std::uint32_t currentCaptureWidth() const { return currentSourceWidth_.load(std::memory_order_acquire); }
    std::uint32_t currentCaptureHeight() const { return currentSourceHeight_.load(std::memory_order_acquire); }

    HWND hwnd_ = nullptr;
    D3DRenderer renderer_;
    DirectShowCapture directShowCapture_;

    std::mutex frameMutex_;
    CpuFrame frames_[2];
    std::atomic<std::uint64_t> frameCounter_{0};
    std::atomic<std::int64_t> lastFrameSteadyMs_{0};  // steady-clock ms of the latest frame
    std::uint64_t lastPresentedFrame_ = 0;
    int frontBufferIndex_ = 0;
    bool running_ = false;
    bool classRegistered_ = false;
    bool audioEnabled_ = false;

    SerialStreamer serialStreamer_;
    InputCaptureManager inputCaptureManager_{serialStreamer_};
    MicrophoneCapture microphoneCapture_;
    AudioPlayback audioPlayback_;
    OverlayUI overlay_;

    SettingsManager settingsManager_;
    AppSettings settings_{};
    unsigned int menuHotkeyId_ = 1;
    DWORD ignoreMenuHotkeyUntil_ = 0;
    bool menuHotkeyRegistered_ = false;
    std::atomic<std::uint32_t> pendingSourceWidth_{0};
    std::atomic<std::uint32_t> pendingSourceHeight_{0};
    std::atomic<bool> sourceChangePending_{false};
    std::atomic<std::uint32_t> currentSourceWidth_{0};
    std::atomic<std::uint32_t> currentSourceHeight_{0};
    int lockedClientWidth_ = 0;
    int lockedClientHeight_ = 0;
    std::atomic<bool> forceRender_{false};
    bool isFullscreen_ = false;
    RECT preFullscreenRect_{};
    DWORD preFullscreenStyle_ = 0;
    std::chrono::steady_clock::time_point lastKeepAliveTime_{std::chrono::steady_clock::now()};

    std::unique_ptr<IpcServer> ipcServer_;
    std::mutex ipcSnapshotMutex_;
    IpcStateSnapshot ipcSnapshot_;

    // Automation session state (guarded by sessionMutex_). Mutated from IPC threads and
    // from the render loop (TTL/pause-timeout expiry).
    void applySessionForwarding();  // reflect state onto the input manager + refresh snapshot
    void checkSessionExpiry();      // enforce TTL and max-pause timeout
    void startExpiryWatchdog();     // run checkSessionExpiry on a thread independent of the render loop
    void stopExpiryWatchdog();
    void checkRenderStall();        // release a session if the render/UI thread (reclaim path) stalls
    void forceReleaseSessionForOperator(const std::string& reason);  // operator hard release
    void pauseForHumanLocked(const std::string& reason, bool requiresHuman, bool byOperator = false);
    void resumeLocked();                                  // PausedForHuman -> AgentActive (lock held)
    void toggleSessionPauseFromHost();  // operator take-back/hand-back hotkey (UI thread)
    // Pause-only counterpart, driven by the cross-instance take-back broadcast. Never resumes.
    void pauseSessionFromHost();
    // Resume-only counterpart (the hand-back gesture), on the operator's own screen. Never pauses.
    void resumeSessionFromHost();
    IpcSessionInfo sessionInfoLocked() const;  // build info while holding sessionMutex_
    std::mutex sessionMutex_;
    IpcSessionState sessionState_ = IpcSessionState::Idle;
    std::string sessionPurpose_;
    std::string sessionPausedReason_;
    // When paused for a human-required reason (request-human or an operator take-back), only the
    // operator's hotkey may resume — an agent `session resume` over IPC is refused, so a
    // misbehaving/injected agent cannot lift its own human checkpoint.
    bool sessionResumeRequiresHuman_ = false;
    // An operator take-back (Ctrl+Alt+N) is sticky: it never auto-expires back to an agent-acquirable
    // Idle, so a walked-away operator's control can't silently revert to the agent.
    bool pauseByOperator_ = false;
    // Capability token minted at acquire and returned only to the acquiring caller; every inject must
    // present it (see ipcInjectMouse/Keyboard). This binds injection to the lease OWNER, so a same-user
    // read-only client (the kvm-scout perception tier) that can reach the pipe still cannot inject under
    // the owner's live lease. Empty exactly when the session is Idle.
    std::string sessionOwnerToken_;
    int sessionTtlSeconds_ = 0;
    std::chrono::steady_clock::time_point sessionAcquiredTime_{};
    std::chrono::steady_clock::time_point sessionPausedTime_{};
    static constexpr int kMaxPauseSeconds = 900;   // a forgotten paused session self-releases
    static constexpr int kDefaultTtlSeconds = 300;
    static constexpr int kMaxTtlSeconds = 900;     // hard ceiling on an agent-requested lease TTL
    static constexpr int kRenderStallReleaseMs = 1500;  // release a session if the UI thread stalls this long
    std::thread expiryWatchdog_;                   // enforces the lease TTL off the render thread
    std::atomic<bool> watchdogRunning_{false};
    std::atomic<std::int64_t> lastRenderActivityMs_{0};  // render-loop heartbeat for the stall detector
};
