#pragma once

#include <Windows.h>

#include <atomic>
#include <cstdint>
#include <mutex>
#include <string>
#include <vector>
#include <array>

constexpr UINT WM_INPUT_CAPTURE_SHOW_MENU = WM_APP + 0x201;
constexpr UINT WM_INPUT_CAPTURE_UPDATE_CLIP = WM_APP + 0x202;
constexpr UINT WM_INPUT_CAPTURE_TOGGLE_FULLSCREEN = WM_APP + 0x203;
// Operator take-back / resume hotkey (Ctrl+Alt+P): toggles the automation session between
// agent-active and paused-for-human. Posted from the keyboard hook, handled on the UI thread.
constexpr UINT WM_INPUT_CAPTURE_TOGGLE_PAUSE = WM_APP + 0x204;

// Cross-instance take-back broadcast. Every pckvm instance installs a GLOBAL low-level keyboard
// hook, so with two targets running they all see the take-back press and the first hook in the
// chain consumes it — which would pause whichever instance happened to hook first rather than the
// one the operator meant. When an instance decides the press wasn't for it, it posts this to
// HWND_BROADCAST instead. RegisterWindowMessage hands every process the same runtime id, so all
// instances receive it. Deliberately PAUSE-ONLY: a broadcast can only move control toward the
// operator, never hand it back, so a press meant for one screen can never resume another.
UINT takebackBroadcastMessage();

// wParam of that broadcast: which gesture the operator made. Kept explicit rather than implied,
// because the two mean opposite things and only one of them is safe to guess wrong.
constexpr WPARAM kTakebackReclaim = 0;   // operator TAKES control — every instance pauses
constexpr WPARAM kTakebackHandback = 1;  // operator GIVES control back — only their screen resumes

class SerialStreamer;

class InputCaptureManager {
public:
    explicit InputCaptureManager(SerialStreamer& streamer);
    ~InputCaptureManager();

    void setEnabled(bool enabled);
    [[nodiscard]] bool isEnabled() const noexcept { return enabled_.load(std::memory_order_acquire); }
    void setAbsoluteMode(bool absolute);
    [[nodiscard]] bool isAbsoluteMode() const noexcept { return absoluteMode_.load(std::memory_order_acquire); }
    void setCaptureRegion(const RECT& screenRect, bool valid);
    void setTargetWindow(HWND hwnd);
    void setTargetResolution(int width, int height);
    void setVideoViewport(const RECT& viewport, bool valid);
    void setMenuChordEnabled(bool enabled);
    // Milliseconds paced between injected HID reports. 8 suits the old single-slot bridge;
    // a FIFO-firmware bridge can run this at 0. Thread-safe.
    void setInjectReportDelayMs(unsigned ms) { injectReportDelayMs_.store(ms, std::memory_order_release); }
    // Pacing between the chunks of one relative move (see AppSettings::injectMoveDelayMs). Split
    // from the report delay because a single move fans out into hundreds of reports. Thread-safe.
    void setInjectMoveDelayMs(unsigned ms) { injectMoveDelayMs_.store(ms, std::memory_order_release); }
    [[nodiscard]] bool relativeCaptureActive() const noexcept { return relativeCaptureActive_.load(std::memory_order_acquire); }
    void requestCursorUncapture();
    void setMenuOpen(bool open);
    void applyCursorClip(bool enable);
    void clearModifierState();

    // True when this instance is the screen the operator is actually on — our window is foreground,
    // or the pointer is over it. Each instance answers this for ITSELF when the take-back broadcast
    // arrives: whoever claims the operator toggles, everyone else pauses. Public because the answer
    // is needed on the UI thread (Application::windowProc), not just inside the hook.
    [[nodiscard]] bool isOperatorsInstance() const;

    // While suspended (the agent holds an automation session), physical input is not
    // forwarded to the target — only injected input flows. Thread-safe.
    void setForwardingSuspended(bool suspended) { forwardingSuspended_.store(suspended, std::memory_order_release); }
    [[nodiscard]] bool forwardingSuspended() const noexcept { return forwardingSuspended_.load(std::memory_order_acquire); }

    // True whenever an automation session exists (agent-active OR paused-for-human). Gates the
    // operator take-back hotkey so it only fires (and is swallowed) while there's a session to
    // pause/resume. Thread-safe.
    void setSessionActive(bool active) { sessionActive_.store(active, std::memory_order_release); }

    // Configure the operator take-back / hand-back hotkey (per-instance, so each target can avoid
    // its own conflicts). Modifiers are matched exactly. Thread-safe.
    void setPauseHotkey(UINT vk, bool ctrl, bool shift, bool alt, bool win)
    {
        pauseHotkeyVk_.store(vk, std::memory_order_release);
        pauseReqCtrl_.store(ctrl, std::memory_order_release);
        pauseReqShift_.store(shift, std::memory_order_release);
        pauseReqAlt_.store(alt, std::memory_order_release);
        pauseReqWin_.store(win, std::memory_order_release);
    }

    // The hand-back gesture (default Ctrl+Alt+B). Must use a DIFFERENT non-modifier key from the
    // reclaim, not reclaim+Shift: the reclaim tolerates extra modifiers by design, so a
    // Shift-based hand-back would be indistinguishable from a reclaim with Shift held.
    void setResumeHotkey(UINT vk, bool ctrl, bool shift, bool alt, bool win)
    {
        resumeHotkeyVk_.store(vk, std::memory_order_release);
        resumeReqCtrl_.store(ctrl, std::memory_order_release);
        resumeReqShift_.store(shift, std::memory_order_release);
        resumeReqAlt_.store(alt, std::memory_order_release);
        resumeReqWin_.store(win, std::memory_order_release);
    }

    // ---- Injection API (driven by the IPC automation session) ---------------
    // These maintain their own injected HID state, independent of the physical hook state,
    // and publish boot-format reports. Safe to call from the IPC threads.
    void injectMouseMove(int dx, int dy);                       // relative, split into <=127 chunks
    void injectMouseMoveAbsolute(int targetX, int targetY);     // absolute, one report to a native pixel
    void injectMouseButton(std::uint8_t buttonBit, bool down);  // update injected buttons + send
    void injectMouseWheel(std::int8_t wheel, std::int8_t pan);
    void releaseInjectedMouse();                                // release all injected buttons
    void injectKeyUsage(std::uint8_t usage, bool down);         // add/remove a held key + send
    void injectModifier(std::uint8_t modBit, bool down);
    void injectKeyTap(std::uint8_t usage, std::uint8_t modifiers);  // mods+key down then up
    // Type UTF-8 text using the target keyboard layout ("de"|"us"). Characters that cannot
    // be mapped are appended to unmappedOut (as UTF-8 strings) and skipped.
    void injectType(const std::string& utf8, const std::string& layout,
                    std::vector<std::string>& unmappedOut);
    void releaseInjectedKeys();                                 // zero keyboard report
    void releaseAllInjected();                                  // both mouse buttons and keys

    // Name/usage helpers (static, no state).
    static std::uint8_t mouseButtonNameToBit(const std::string& name);  // left|right|middle|x1|x2
    static std::uint8_t modifierNameToBit(const std::string& name);     // ctrl|shift|alt|win|...
    static std::uint8_t keyNameToUsage(const std::string& name);        // a|enter|f1|usage:0x04|...
    // Parse "ctrl+alt+del" into a modifier mask + the final non-modifier key usage.
    static bool parseKeyCombo(const std::string& combo, std::uint8_t& usageOut, std::uint8_t& modsOut);
    // Map one Unicode code point to a HID usage + modifier mask for the given layout.
    static bool charToKeystroke(char32_t cp, const std::string& layout,
                                std::uint8_t& usageOut, std::uint8_t& modsOut);

private:
    static LRESULT CALLBACK keyboardProc(int code, WPARAM wParam, LPARAM lParam);
    static LRESULT CALLBACK mouseProc(int code, WPARAM wParam, LPARAM lParam);
    // Returns true (and posts WM_INPUT_CAPTURE_TOGGLE_PAUSE) if this event is the operator
    // take-back hotkey while a session is active — so keyboardProc consumes it. Checked before
    // the forwarding gate, so it works even while the agent holds the target.
    bool checkPauseHotkey(WPARAM wParam, const KBDLLHOOKSTRUCT& data);
    // Track the operator's physical modifier keys straight from the hook (before the capture can
    // consume them), so the take-back never depends on GetAsyncKeyState — which goes blind to
    // modifiers the capture swallows while the cursor is over the video.
    void trackPauseModifiers(WPARAM wParam, const KBDLLHOOKSTRUCT& data);
    static bool shouldConsumeKeyboard(const KBDLLHOOKSTRUCT& data);
    static bool shouldBlockMouse(const MSLLHOOKSTRUCT& data, WPARAM wParam);

    void installHooks();
    void removeHooks();

    void handleKeyboardEvent(WPARAM wParam, const KBDLLHOOKSTRUCT& data);
    void handleMouseEvent(WPARAM wParam, const MSLLHOOKSTRUCT& data);
    void updateModifierState(UINT vk, UINT scanCode, bool extended, bool keyDown);

    void sendKeyboardReport();
    void resetKeyboardState();
    static bool isModifierVirtualKey(UINT vk);
    static std::uint8_t translateVirtualKeyToUsage(UINT vk, UINT scanCode, bool extended);
    std::uint8_t currentModifierBits() const;
    void updateMouseButtonState(WPARAM wParam, const MSLLHOOKSTRUCT& data);
    std::uint8_t currentMouseButtonBits() const;
    bool sendAbsoluteMouseState(POINT point, std::uint8_t buttons, std::int8_t wheel, std::int8_t pan);
    [[nodiscard]] bool isWithinCaptureBounds(POINT pt) const;
    [[nodiscard]] bool getCaptureBounds(RECT& rect) const;
    [[nodiscard]] bool getVideoBounds(RECT& rect) const;
    [[nodiscard]] bool isPointOnTargetWindow(POINT pt) const;
    void startRelativeCapture(const MSLLHOOKSTRUCT& data);
    void stopRelativeCapture(bool suspend);
    void ensureCursorHidden(bool hidden);
    void requestCursorClip(bool enable);
    bool computeClipRect(RECT& rect) const;
    static bool isMouseButtonDownMessage(WPARAM wParam);

    SerialStreamer& streamer_;
    std::atomic<bool> enabled_{false};
    std::atomic<bool> absoluteMode_{false};
    std::atomic<bool> captureBoundsValid_{false};
    std::atomic<HWND> targetWindow_{nullptr};
    std::atomic<bool> menuChordEnabled_{false};
    std::atomic<int> targetWidth_{1920};
    std::atomic<int> targetHeight_{1080};
    std::atomic<bool> relativeCaptureActive_{false};
    std::atomic<bool> sessionActive_{false};        // a session (agent/paused) exists; gates take-back hotkey
    std::atomic<unsigned> injectReportDelayMs_{8};  // pacing between injected reports; see setter
    std::atomic<unsigned> injectMoveDelayMs_{8};    // pacing within one relative move; see setter
    // Take-back hotkey config (default Ctrl+Alt+N); set from AppSettings::pauseHotkey.
    std::atomic<UINT> pauseHotkeyVk_{'N'};
    std::atomic<bool> pauseReqCtrl_{true};
    std::atomic<bool> pauseReqShift_{false};
    std::atomic<bool> pauseReqAlt_{true};
    std::atomic<bool> pauseReqWin_{false};
    // Hand-back hotkey config (default Ctrl+Alt+B); see setResumeHotkey for why it is a separate key.
    std::atomic<UINT> resumeHotkeyVk_{'B'};
    std::atomic<bool> resumeReqCtrl_{true};
    std::atomic<bool> resumeReqShift_{false};
    std::atomic<bool> resumeReqAlt_{true};
    std::atomic<bool> resumeReqWin_{false};
    // Physical modifier state for the take-back, tracked from the hook's own key events (see
    // trackPauseModifiers) — reliable regardless of cursor position, unlike GetAsyncKeyState.
    std::atomic<bool> pauseModCtrl_{false};
    std::atomic<bool> pauseModShift_{false};
    std::atomic<bool> pauseModAlt_{false};
    std::atomic<bool> pauseModWin_{false};
    HHOOK keyboardHook_ = nullptr;
    HHOOK mouseHook_ = nullptr;
    POINT lastMousePoint_{};
    bool hasLastMousePoint_ = false;
    std::vector<std::uint8_t> activeKeys_;
    bool keyboardOverflow_ = false;
    RECT captureBounds_{};
    RECT videoBounds_{};
    mutable std::mutex boundsMutex_;
    std::atomic<bool> videoBoundsValid_{false};
    bool leftCtrl_ = false;
    bool rightCtrl_ = false;
    bool leftShift_ = false;
    bool rightShift_ = false;
    bool leftAlt_ = false;
    bool rightAlt_ = false;
    bool leftWin_ = false;
    bool rightWin_ = false;
    bool menuChordLatched_ = false;
    bool pauseHotkeyLatched_ = false;  // edge latch so a held Ctrl+Alt+P fires once, not per repeat
    std::atomic<bool> relativeCaptureSuspended_{false};
    std::atomic<bool> forwardingSuspended_{false};
    POINT relativeAnchorPoint_{};

    // Injected HID state (guarded by injectMutex_), kept separate from the physical hook state.
    std::mutex injectMutex_;
    std::uint8_t injectedButtons_ = 0;
    std::uint8_t injectedModifiers_ = 0;
    std::vector<std::uint8_t> injectedKeys_;
    void sendInjectedKeyboardLocked();  // build+publish from injected modifiers/keys
    bool cursorHidden_ = false;
    bool cursorClipped_ = false;
    bool skipNextRelativeEvent_ = false;
    bool leftButtonDown_ = false;
    bool rightButtonDown_ = false;
    bool middleButtonDown_ = false;
    bool xButton1Down_ = false;
    bool xButton2Down_ = false;
    mutable std::mutex relativeMutex_;

    static InputCaptureManager* instance_;
    static std::mutex instanceMutex_;
};
