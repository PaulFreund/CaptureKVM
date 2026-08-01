#pragma once

#include <string>
#include <filesystem>

struct HotkeyConfig {
    unsigned int virtualKey = 0;
    unsigned int chordVirtualKey = 0;
    bool requireCtrl = false;
    bool requireRightCtrl = false;
    bool requireShift = false;
    bool requireAlt = false;
    bool requireWin = false;
};

enum class VideoAspectMode : unsigned int {
    Stretch = 0,
    Maintain = 1,
    Capture = 2,
};

struct AppSettings {
    std::string videoDeviceMoniker;
    std::string audioDeviceMoniker;
    bool audioPlaybackEnabled = true;
    bool microphoneCaptureEnabled = false;
    std::string microphoneDeviceId;
    bool microphoneAutoGain = true;
    bool inputCaptureEnabled = true;
    bool mouseAbsoluteMode = true;
    std::string inputTargetDevice;
    unsigned int serialBaudRate = 6000000;
    unsigned int videoPreferredWidth = 0;
    unsigned int videoPreferredHeight = 0;
    bool videoAllowResizing = true;
    VideoAspectMode videoAspectMode = VideoAspectMode::Maintain;
    bool keepAliveEnabled = false;
    unsigned int keepAliveIntervalSeconds = 60;
    // Remote-control (pckvmctl) settings.
    std::string instanceName;                 // empty = derive from the exe directory
    std::string purpose;                      // human label surfaced in get-state
    std::string targetLayout = "de";          // keyboard layout for --type mapping
    bool remoteControlEnabled = false;        // gate for injection commands (later steps)
    bool bridgeAbsoluteMouse = false;         // manually-configured absolute-mouse capability
    // Milliseconds paced between injected HID reports. The old single-slot bridge firmware
    // needed ~8 ms so bursts didn't collapse; a bridge running the per-type FIFO firmware can
    // drop this toward 0. Per-instance so a mixed fleet (some bridges flashed, some not) stays
    // correct. Default 8 = safe on un-flashed bridges.
    unsigned int injectReportDelayMs = 8;
    // Milliseconds paced between the <=127 px chunks of a SINGLE relative mouse move. Separate
    // from injectReportDelayMs because a move is the one operation that fans out into hundreds of
    // reports: positioning the pointer means slamming to a corner and moving back, ~158 chunks. At
    // 8 ms that is ~2.6 s per click — and worse than it looks, since nothing here calls
    // timeBeginPeriod, so every Sleep(8) rounds up to the ~15.6 ms scheduler tick. The bridge FIFO
    // firmware absorbs the burst (128-deep queue, one report drained per 125 us microframe), so a
    // flashed bridge can run this at 0 and take a click from ~2.6 s to ~40 ms. Default 8 = the old
    // behaviour, safe on un-flashed bridges.
    unsigned int injectMoveDelayMs = 8;
    HotkeyConfig menuHotkey;
    // Hand-back hotkey (default Ctrl+Alt+B): gives control back to the agent on the screen the
    // operator is on. Deliberately a separate KEY from pauseHotkey rather than a modifier variant —
    // the reclaim tolerates extra modifiers, so a Shift variant would be ambiguous with it, and the
    // ambiguity would resolve to "hand control to the agent", which is the wrong way to fail.
    HotkeyConfig resumeHotkey;
    // Operator take-back / hand-back hotkey. Per-instance so each target can dodge its own
    // conflicts (e.g. SINA already uses Ctrl+Alt+P). Default: Ctrl+Alt+N.
    // WARNING (German/QWERTZ): AltGr is delivered as Ctrl+Alt, so a Ctrl+Alt hotkey whose key has
    // an AltGr glyph (Q=@, E=EUR, etc.) can be triggered by ordinary typing. The default 'N' has no
    // AltGr glyph and is safe; avoid Ctrl+Alt + an AltGr-bearing letter when reconfiguring.
    HotkeyConfig pauseHotkey;
};

class SettingsManager {
public:
    SettingsManager();

    AppSettings load();
    void save(const AppSettings& settings) const;

    [[nodiscard]] const std::filesystem::path& settingsFile() const noexcept { return settingsFile_; }

    static HotkeyConfig defaultMenuHotkey();
    static HotkeyConfig defaultPauseHotkey();
    static HotkeyConfig defaultResumeHotkey();

private:
    std::filesystem::path settingsFile_;
    static std::filesystem::path determineSettingsPath();
};
