#include "InputCapture.hpp"
#include "SerialStreamer.hpp"

#include <algorithm>
#include <array>
#include <cstdint>
#include <cstdlib>
#include <fstream>
#include <string>
#include <vector>
#include <limits>
#include <cmath>

namespace
{
    constexpr std::uint8_t kHidModifierLeftCtrl = 0x01;
    constexpr std::uint8_t kHidModifierLeftShift = 0x02;
    constexpr std::uint8_t kHidModifierLeftAlt = 0x04;
    constexpr std::uint8_t kHidModifierLeftGui = 0x08;
    constexpr std::uint8_t kHidModifierRightCtrl = 0x10;
    constexpr std::uint8_t kHidModifierRightShift = 0x20;
    constexpr std::uint8_t kHidModifierRightAlt = 0x40;
    constexpr std::uint8_t kHidModifierRightGui = 0x80;

    constexpr int kMouseDeltaMax = 127;
    constexpr int kMouseDeltaMin = -127;

    // Pacing between injected HID reports is per-instance (AppSettings::injectReportDelayMs,
    // pushed in via InputCaptureManager::setInjectReportDelayMs). The old single-slot bridge
    // needed ~8 ms so a burst didn't collapse before USB drained it; a bridge running the
    // per-type FIFO firmware absorbs the burst and can run this at 0.

    void logInput(const std::string& message)
    {
        std::ofstream("pckvm.log", std::ios::app) << message << '\n';
    }

    std::int8_t clampInt8(int value)
    {
        return static_cast<std::int8_t>(std::clamp(value, kMouseDeltaMin, kMouseDeltaMax));
    }

    constexpr UINT kMenuHotkeyVirtualKey = 'M';

    bool isMenuModifierKey(UINT vk)
    {
        switch (vk)
        {
        case VK_CONTROL:
        case VK_LCONTROL:
        case VK_RCONTROL:
        case VK_MENU:
        case VK_LMENU:
        case VK_RMENU:
            return true;
        default:
            return false;
        }
    }

    bool isMenuChordKey(UINT vk)
    {
        return (vk == kMenuHotkeyVirtualKey) || isMenuModifierKey(vk);
    }
}

InputCaptureManager* InputCaptureManager::instance_ = nullptr;
std::mutex InputCaptureManager::instanceMutex_;

InputCaptureManager::InputCaptureManager(SerialStreamer& streamer)
    : streamer_(streamer)
{
}

InputCaptureManager::~InputCaptureManager()
{
    stopRelativeCapture(false);
    removeHooks();
}

void InputCaptureManager::setEnabled(bool enabled)
{
    const bool current = enabled_.load(std::memory_order_acquire);
    if (enabled && !current)
    {
        relativeCaptureSuspended_.store(false, std::memory_order_release);
        activeKeys_.clear();
        keyboardOverflow_ = false;
        hasLastMousePoint_ = false;
        menuChordLatched_ = false;
        skipNextRelativeEvent_ = false;
        menuChordEnabled_.store(false, std::memory_order_release);
        installHooks();
    }
    else if (!enabled && current)
    {
        enabled_.store(false, std::memory_order_release);
        stopRelativeCapture(false);
        removeHooks();
        menuChordLatched_ = false;
        skipNextRelativeEvent_ = false;
        menuChordEnabled_.store(false, std::memory_order_release);
        requestCursorClip(false);
    }
}

void InputCaptureManager::setAbsoluteMode(bool absolute)
{
    const bool previous = absoluteMode_.exchange(absolute, std::memory_order_acq_rel);
    if (previous == absolute)
    {
        return;
    }

    hasLastMousePoint_ = false;
    lastMousePoint_ = POINT{};
    if (absolute)
    {
        stopRelativeCapture(false);
        relativeCaptureSuspended_.store(false, std::memory_order_release);
        requestCursorClip(false);
    }
    else
    {
        relativeCaptureSuspended_.store(false, std::memory_order_release);
        if (relativeCaptureActive_.load(std::memory_order_acquire))
        {
            requestCursorClip(true);
        }
    }
    logInput(std::string("[Input] Mouse mode -> ") + (absolute ? "absolute" : "relative"));
}

void InputCaptureManager::setMenuChordEnabled(bool enabled)
{
    menuChordEnabled_.store(enabled, std::memory_order_release);
}

void InputCaptureManager::setCaptureRegion(const RECT& screenRect, bool valid)
{
    bool changed = false;
    {
        std::lock_guard<std::mutex> lock(boundsMutex_);
        const bool previousValid = captureBoundsValid_.load(std::memory_order_relaxed);
        if (previousValid != valid)
        {
            changed = true;
        }
        else if (valid)
        {
            changed = captureBounds_.left != screenRect.left ||
                      captureBounds_.top != screenRect.top ||
                      captureBounds_.right != screenRect.right ||
                      captureBounds_.bottom != screenRect.bottom;
        }

        captureBounds_ = screenRect;
        captureBoundsValid_.store(valid, std::memory_order_release);
        if (!valid)
        {
            videoBoundsValid_.store(false, std::memory_order_release);
        }
    }
    if (!valid)
    {
        hasLastMousePoint_ = false;
        stopRelativeCapture(false);
    }
    if (changed)
    {
        logInput(std::string("[Input] Capture region -> ") + (valid ? "active" : "inactive"));
    }
}

void InputCaptureManager::setTargetWindow(HWND hwnd)
{
    targetWindow_.store(hwnd, std::memory_order_release);
    if (!hwnd)
    {
        ReleaseCapture();
        ClipCursor(nullptr);
        cursorClipped_ = false;
    }
}

void InputCaptureManager::setTargetResolution(int width, int height)
{
    if (width <= 0 || height <= 0)
    {
        return;
    }

    targetWidth_.store(width, std::memory_order_release);
    targetHeight_.store(height, std::memory_order_release);
}

void InputCaptureManager::setVideoViewport(const RECT& viewport, bool valid)
{
    std::lock_guard<std::mutex> lock(boundsMutex_);
    videoBounds_ = viewport;
    videoBoundsValid_.store(valid, std::memory_order_release);
}

bool InputCaptureManager::getVideoBounds(RECT& rect) const
{
    if (!videoBoundsValid_.load(std::memory_order_acquire))
    {
        return false;
    }

    std::lock_guard<std::mutex> lock(boundsMutex_);
    if (!videoBoundsValid_.load(std::memory_order_relaxed))
    {
        return false;
    }
    rect = videoBounds_;
    return true;
}

void InputCaptureManager::requestCursorUncapture()
{
    stopRelativeCapture(true);
}

void InputCaptureManager::setMenuOpen(bool open)
{
    if (open)
    {
        stopRelativeCapture(true);
    }
    else
    {
        relativeCaptureSuspended_.store(false, std::memory_order_release);
    }
}

bool InputCaptureManager::isWithinCaptureBounds(POINT pt) const
{
    RECT bounds{};
    if (!getCaptureBounds(bounds))
    {
        return false;
    }

    if (!(pt.x >= bounds.left && pt.x < bounds.right && pt.y >= bounds.top && pt.y < bounds.bottom))
    {
        return false;
    }

    HWND target = targetWindow_.load(std::memory_order_acquire);
    if (!target)
    {
        return true;
    }

    HWND hitWindow = WindowFromPoint(pt);
    if (!hitWindow)
    {
        return false;
    }

    HWND root = GetAncestor(hitWindow, GA_ROOT);
    if (!root)
    {
        root = hitWindow;
    }

    return root == target;
}

bool InputCaptureManager::isPointOnTargetWindow(POINT pt) const
{
    HWND target = targetWindow_.load(std::memory_order_acquire);
    if (!target)
    {
        return false;
    }

    HWND hitWindow = WindowFromPoint(pt);
    if (!hitWindow)
    {
        return false;
    }

    HWND root = GetAncestor(hitWindow, GA_ROOT);
    if (!root)
    {
        root = hitWindow;
    }

    return root == target;
}

bool InputCaptureManager::getCaptureBounds(RECT& rect) const
{
    if (!captureBoundsValid_.load(std::memory_order_acquire))
    {
        return false;
    }

    std::lock_guard<std::mutex> lock(boundsMutex_);
    if (!captureBoundsValid_.load(std::memory_order_relaxed))
    {
        return false;
    }

    rect = captureBounds_;
    return true;
}

void InputCaptureManager::installHooks()
{
    {
        std::lock_guard<std::mutex> guard(instanceMutex_);
        if (instance_ && instance_ != this)
        {
            logInput("[Input] Another instance already installed hooks; skipping");
            enabled_.store(false, std::memory_order_release);
            return;
        }
        instance_ = this;
    }

    HINSTANCE module = GetModuleHandleW(nullptr);
    keyboardHook_ = SetWindowsHookExW(WH_KEYBOARD_LL, &InputCaptureManager::keyboardProc, module, 0);
    mouseHook_ = SetWindowsHookExW(WH_MOUSE_LL, &InputCaptureManager::mouseProc, module, 0);

    if (!keyboardHook_ || !mouseHook_)
    {
        logInput("[Input] Failed to install low-level hooks");
        removeHooks();
        enabled_.store(false, std::memory_order_release);
        return;
    }

    enabled_.store(true, std::memory_order_release);
    resetKeyboardState();
    logInput("[Input] Keyboard and mouse hooks installed");
}

void InputCaptureManager::removeHooks()
{
    if (keyboardHook_)
    {
        UnhookWindowsHookEx(keyboardHook_);
        keyboardHook_ = nullptr;
    }
    if (mouseHook_)
    {
        UnhookWindowsHookEx(mouseHook_);
        mouseHook_ = nullptr;
    }

    {
        std::lock_guard<std::mutex> guard(instanceMutex_);
        if (instance_ == this)
        {
            instance_ = nullptr;
        }
    }

    logInput("[Input] Hooks removed");
    resetKeyboardState();
    hasLastMousePoint_ = false;
}

LRESULT CALLBACK InputCaptureManager::keyboardProc(int code, WPARAM wParam, LPARAM lParam)
{
    if (code != HC_ACTION)
    {
        return CallNextHookEx(nullptr, code, wParam, lParam);
    }

    KBDLLHOOKSTRUCT* data = reinterpret_cast<KBDLLHOOKSTRUCT*>(lParam);
    InputCaptureManager* self = nullptr;
    {
        std::lock_guard<std::mutex> guard(instanceMutex_);
        self = instance_;
    }

    if (self && self->enabled_.load(std::memory_order_acquire))
    {
        // Keep the take-back's modifier view current from the raw hook events, before the capture
        // can consume Ctrl/Alt (which would hide them from GetAsyncKeyState).
        self->trackPauseModifiers(wParam, *data);
        // Operator take-back / resume hotkey is checked first — before the cursor-bounds gate
        // and before forwarding suspension — so the operator can always reclaim (or hand back)
        // control while the agent holds the session, regardless of where the cursor is.
        if (self->checkPauseHotkey(wParam, *data))
        {
            return 1;  // consume the hotkey
        }

        const bool within = self->shouldConsumeKeyboard(*data);
        const UINT vkCode = static_cast<UINT>(data->vkCode);
        const bool chordEnabled = self->menuChordEnabled_.load(std::memory_order_acquire);
        const bool isChordKey = chordEnabled && isMenuChordKey(vkCode);

        if (within || isChordKey)
        {
            self->handleKeyboardEvent(wParam, *data);
        }

        const bool menuChordActive = self->menuChordLatched_;
        const bool allowChordKey = isChordKey && menuChordActive;
        const bool allowThrough = !within || allowChordKey;

        if (allowThrough)
        {
            return CallNextHookEx(nullptr, code, wParam, lParam);
        }

        return 1;
    }

    return CallNextHookEx(nullptr, code, wParam, lParam);
}

bool InputCaptureManager::shouldConsumeKeyboard(const KBDLLHOOKSTRUCT& data)
{
    (void)data;

    POINT cursor{};
    if (!GetCursorPos(&cursor))
    {
        return false;
    }

    InputCaptureManager* self = nullptr;
    {
        std::lock_guard<std::mutex> guard(instanceMutex_);
        self = instance_;
    }

    if (!self)
    {
        return false;
    }

    return self->isWithinCaptureBounds(cursor);
}

LRESULT CALLBACK InputCaptureManager::mouseProc(int code, WPARAM wParam, LPARAM lParam)
{
    if (code != HC_ACTION)
    {
        return CallNextHookEx(nullptr, code, wParam, lParam);
    }

    MSLLHOOKSTRUCT* data = reinterpret_cast<MSLLHOOKSTRUCT*>(lParam);
    InputCaptureManager* self = nullptr;
    {
        std::lock_guard<std::mutex> guard(instanceMutex_);
        self = instance_;
    }

    if (self && self->enabled_.load(std::memory_order_acquire))
    {
        self->handleMouseEvent(wParam, *data);

        if (shouldBlockMouse(*data, wParam))
        {
            return 1;
        }
    }

    return CallNextHookEx(nullptr, code, wParam, lParam);
}

void InputCaptureManager::trackPauseModifiers(WPARAM wParam, const KBDLLHOOKSTRUCT& data)
{
    if ((data.flags & LLKHF_INJECTED) != 0) return;  // only the operator's physical keys, not our injects
    const bool down = (wParam == WM_KEYDOWN || wParam == WM_SYSKEYDOWN);
    const bool up = (wParam == WM_KEYUP || wParam == WM_SYSKEYUP);
    if (!down && !up) return;
    switch (data.vkCode)
    {
        case VK_LCONTROL: case VK_RCONTROL: case VK_CONTROL:
            pauseModCtrl_.store(down, std::memory_order_release); break;
        case VK_LMENU: case VK_RMENU: case VK_MENU:
            pauseModAlt_.store(down, std::memory_order_release); break;
        case VK_LSHIFT: case VK_RSHIFT: case VK_SHIFT:
            pauseModShift_.store(down, std::memory_order_release); break;
        case VK_LWIN: case VK_RWIN:
            pauseModWin_.store(down, std::memory_order_release); break;
        default: break;
    }
}

UINT takebackBroadcastMessage()
{
    // Registered once per process; the OS hands every process the same id for a given name, which
    // is what makes a PostMessage(HWND_BROADCAST, ...) reach the other pckvm instances.
    static const UINT message = RegisterWindowMessageW(L"pckvm.takeback.pressed");
    return message;
}

bool InputCaptureManager::isOperatorsInstance() const
{
    const HWND mine = targetWindow_.load(std::memory_order_acquire);
    if (mine != nullptr)
    {
        const HWND foreground = GetForegroundWindow();
        // Compare the owner root too, so our own menu/dialog being focused still counts as us.
        if (foreground == mine ||
            (foreground != nullptr && GetAncestor(foreground, GA_ROOTOWNER) == mine))
        {
            return true;
        }
    }
    // Foreground is not the only signal: while an agent drives, the operator often watches without
    // having clicked the window, so their input never focused it. A cursor resting over our window
    // says "this is the screen I'm on" just as well.
    //
    // This deliberately does NOT use getVideoBounds/getCaptureBounds: those are published by
    // updateInputCaptureBounds, which marks them valid only while this window is FOREGROUND
    // (see Application::updateInputCaptureBounds, `windowActive`). Reading them here made the
    // cursor test dead code — it could only ever succeed in the case the foreground test above had
    // already caught, so ownership silently collapsed to "am I foreground". Ask the OS directly
    // instead, which works regardless of focus.
    POINT cursor{};
    if (mine != nullptr && GetCursorPos(&cursor))
    {
        RECT windowRect{};
        if (GetWindowRect(mine, &windowRect) && PtInRect(&windowRect, cursor) != FALSE)
        {
            // Inside our rectangle, but another window may be stacked on top of us there. Only
            // claim ownership if we are actually the window under the pointer.
            const HWND under = WindowFromPoint(cursor);
            if (under == mine || (under != nullptr && GetAncestor(under, GA_ROOTOWNER) == mine))
            {
                return true;
            }
        }
    }
    return false;
}

bool InputCaptureManager::checkPauseHotkey(WPARAM wParam, const KBDLLHOOKSTRUCT& data)
{
    // Two distinct gestures, never one toggle:
    //   reclaim  (default Ctrl+Alt+N) — the operator TAKES control. Pauses every instance.
    //   handback (default Ctrl+Alt+B) — the operator GIVES control back, on their screen only.
    // They were one toggling key before. With two machines that made the pair swap on every press,
    // and worse, it meant the emergency key could hand control TO an agent: press it while already
    // paused and the machine you are looking at starts driving again. A panic key must never do
    // that, so the reclaim now only ever pauses.
    //
    // They also deliberately use different LETTERS rather than reclaim+Shift. The reclaim tolerates
    // extra modifiers on purpose (a stray Shift must never block it), so a Shift-based hand-back
    // would be indistinguishable from a reclaim pressed with Shift held — and would resolve to the
    // dangerous meaning.
    const UINT vk = static_cast<UINT>(data.vkCode);
    const bool isReclaimKey = (vk == pauseHotkeyVk_.load(std::memory_order_acquire));
    const bool isHandbackKey = (vk == resumeHotkeyVk_.load(std::memory_order_acquire));
    if (!isReclaimKey && !isHandbackKey)
    {
        return false;
    }
    const bool active = sessionActive_.load(std::memory_order_acquire);
    const bool keyUp = (wParam == WM_KEYUP || wParam == WM_SYSKEYUP);
    if (keyUp)
    {
        // Release the latch so the next physical press can fire again; consume the matching
        // up only if we consumed its down (keeps a lone P-up from leaking to host/target).
        const bool wasLatched = pauseHotkeyLatched_;
        pauseHotkeyLatched_ = false;
        return active && wasLatched;
    }
    const bool keyDown = (wParam == WM_KEYDOWN || wParam == WM_SYSKEYDOWN);
    if (!keyDown || (data.flags & LLKHF_INJECTED) != 0 || !active)
    {
        return false;
    }
    if (pauseHotkeyLatched_)
    {
        return true;  // OS auto-repeat while held: consume but do not toggle again
    }
    // A modifier is HELD if EITHER the hook-tracked state OR the live hardware poll says so — each
    // covers the other's blind spot. The tracker (trackPauseModifiers) catches modifiers the capture
    // consumed while the cursor is over the video, where GetAsyncKeyState reads not-pressed. And
    // GetAsyncKeyState catches modifiers the hook never observed: keys directed at a higher-integrity
    // (elevated/UIPI) window, injected/Sticky-Keys/assistive-tech modifiers, a modifier held from
    // before the hook installed, and it reports either L/R side of the generic VK. Neither source
    // false-positives on a truly-unheld key (GetAsyncKeyState reads live hardware; the tracker is
    // cleared at hook install). This is an EMERGENCY reclaim, so require the configured modifiers HELD
    // but tolerate extra ones — a stray Shift or Win must never block the operator from reclaiming.
    const bool ctrl = pauseModCtrl_.load(std::memory_order_acquire) || ((GetAsyncKeyState(VK_CONTROL) & 0x8000) != 0);
    const bool shift = pauseModShift_.load(std::memory_order_acquire) || ((GetAsyncKeyState(VK_SHIFT) & 0x8000) != 0);
    const bool alt = pauseModAlt_.load(std::memory_order_acquire) || ((GetAsyncKeyState(VK_MENU) & 0x8000) != 0);
    const bool win = pauseModWin_.load(std::memory_order_acquire) || (((GetAsyncKeyState(VK_LWIN) | GetAsyncKeyState(VK_RWIN)) & 0x8000) != 0);
    const bool wantCtrl  = isReclaimKey ? pauseReqCtrl_.load(std::memory_order_acquire)  : resumeReqCtrl_.load(std::memory_order_acquire);
    const bool wantShift = isReclaimKey ? pauseReqShift_.load(std::memory_order_acquire) : resumeReqShift_.load(std::memory_order_acquire);
    const bool wantAlt   = isReclaimKey ? pauseReqAlt_.load(std::memory_order_acquire)   : resumeReqAlt_.load(std::memory_order_acquire);
    const bool wantWin   = isReclaimKey ? pauseReqWin_.load(std::memory_order_acquire)   : resumeReqWin_.load(std::memory_order_acquire);
    if ((wantCtrl && !ctrl) || (wantShift && !shift) || (wantAlt && !alt) || (wantWin && !win))
    {
        return false;
    }
    pauseHotkeyLatched_ = true;  // fire exactly once per physical press
    // Broadcast the EVENT, never a decision. Every instance installs a global hook, so they all see
    // this press — but the first hook in the chain consumes it, and the others then never run. Hooks
    // fire in reverse installation order, so "first" is simply whichever pckvm started last.
    //
    // An earlier version had the deciding instance ask isOperatorsInstance() here and, if the answer
    // was no, broadcast a pause-everyone. That let exactly one instance decide for the whole fleet:
    // with two running, the last-started one always answered for both, so the operator's own screen
    // never got to toggle. Observed live: with the cursor on the Mac, both paused (the other instance
    // broadcast) and the Mac could then never be resumed, because a pause-only broadcast has no way
    // to hand control back. Resuming worked only from the instance whose hook happened to run first.
    //
    // So: consume the key (it must not reach the target) and tell everyone WHICH gesture happened.
    // wParam carries it; every instance, including this one, then acts on its own UI thread.
    //
    // A reclaim needs no ownership test at all — every instance pauses — which is exactly what an
    // emergency path should be: it cannot fail because we guessed the wrong screen. Ownership is
    // consulted only for the hand-back, where getting it wrong merely means nothing resumes.
    PostMessage(HWND_BROADCAST, takebackBroadcastMessage(),
                isReclaimKey ? kTakebackReclaim : kTakebackHandback, 0);
    return true;
}

void InputCaptureManager::handleKeyboardEvent(WPARAM wParam, const KBDLLHOOKSTRUCT& data)
{
    const bool keyDown = (wParam == WM_KEYDOWN || wParam == WM_SYSKEYDOWN);
    const bool keyUp = (wParam == WM_KEYUP || wParam == WM_SYSKEYUP);
    if (!keyDown && !keyUp)
    {
        return;
    }

    // While an automation session holds the target, physical keystrokes are not forwarded.
    // (The host-side pause hotkey is handled separately, before this point, once added.)
    if (forwardingSuspended_.load(std::memory_order_acquire))
    {
        return;
    }

    const UINT vk = static_cast<UINT>(data.vkCode);
    const bool extended = (data.flags & LLKHF_EXTENDED) != 0;
    const bool injected = (data.flags & LLKHF_INJECTED) != 0;
    const bool chordEnabled = menuChordEnabled_.load(std::memory_order_acquire);
    const bool chordCandidate = chordEnabled && isMenuChordKey(vk);

    if (!chordCandidate && !injected)
    {
        POINT cursor{};
        if (!GetCursorPos(&cursor) || !isWithinCaptureBounds(cursor))
        {
            return;
        }
    }

    if (vk == VK_F11 && keyDown && !injected)
    {
        HWND target = targetWindow_.load(std::memory_order_acquire);
        if (target)
        {
            PostMessage(target, WM_INPUT_CAPTURE_TOGGLE_FULLSCREEN, 0, 0);
        }
        return;
    }

    // Right Ctrl releases mouse capture without opening the menu (industry-standard KVM key).
    // Uses suspend=true so moving back into the window does not immediately re-lock;
    // a deliberate click is required to re-engage.
    if (vk == VK_RCONTROL && extended && keyDown && !injected)
    {
        if (relativeCaptureActive_.load(std::memory_order_acquire))
        {
            stopRelativeCapture(true);
            return; // consume the key — don't forward to remote
        }
    }

    updateModifierState(vk, data.scanCode, extended, keyDown);

    const bool ctrlActive = leftCtrl_ || rightCtrl_;
    const bool altActive = leftAlt_ || rightAlt_;
    const bool menuChord = chordEnabled && ctrlActive && altActive;
    const bool isMenuKey = chordEnabled && (vk == kMenuHotkeyVirtualKey);

    if (isMenuKey)
    {
        if (menuChord && keyDown)
        {
            if (!menuChordLatched_)
            {
                menuChordLatched_ = true;
                stopRelativeCapture(false);
                HWND target = targetWindow_.load(std::memory_order_acquire);
                if (target)
                {
                    PostMessage(target, WM_INPUT_CAPTURE_SHOW_MENU, 0, 0);
                    PostMessage(target, WM_INPUT_CAPTURE_UPDATE_CLIP, 0, 0);
                }
            }
            return;
        }

        if (menuChordLatched_)
        {
            if (keyUp || !menuChord)
            {
                menuChordLatched_ = false;
                if (relativeCaptureActive_.load(std::memory_order_acquire))
                {
                    requestCursorClip(true);
                }
            }
            return;
        }
    }
    else if (menuChordLatched_ && chordEnabled && !menuChord && keyUp && isMenuModifierKey(vk))
    {
        menuChordLatched_ = false;
        if (relativeCaptureActive_.load(std::memory_order_acquire))
        {
            requestCursorClip(true);
        }
        // fall through so releases reach the remote endpoint
    }

    if (!isModifierVirtualKey(vk))
    {
        const std::uint8_t usage = translateVirtualKeyToUsage(vk, data.scanCode, extended);
        if (usage != 0)
        {
            if (keyDown)
            {
                if (std::find(activeKeys_.begin(), activeKeys_.end(), usage) == activeKeys_.end())
                {
                    if (activeKeys_.size() < 6)
                    {
                        activeKeys_.push_back(usage);
                        keyboardOverflow_ = false;
                    }
                    else
                    {
                        keyboardOverflow_ = true;
                    }
                }
            }
            else if (keyUp)
            {
                auto it = std::find(activeKeys_.begin(), activeKeys_.end(), usage);
                if (it != activeKeys_.end())
                {
                    activeKeys_.erase(it);
                }
                keyboardOverflow_ = false;
            }
        }
    }

    sendKeyboardReport();
}

void InputCaptureManager::updateModifierState(UINT vk, UINT scanCode, bool extended, bool keyDown)
{
    UINT effectiveVk = vk;
    if (vk == VK_SHIFT || vk == VK_CONTROL || vk == VK_MENU)
    {
        UINT mapped = MapVirtualKey(scanCode, MAPVK_VSC_TO_VK_EX);
        if (mapped != 0)
        {
            effectiveVk = mapped;
        }
        else if (vk == VK_CONTROL)
        {
            effectiveVk = extended ? VK_RCONTROL : VK_LCONTROL;
        }
        else if (vk == VK_MENU)
        {
            effectiveVk = extended ? VK_RMENU : VK_LMENU;
        }
        else if (vk == VK_SHIFT)
        {
            effectiveVk = (scanCode == 0x36) ? VK_RSHIFT : VK_LSHIFT;
        }
    }

    switch (effectiveVk)
    {
    case VK_LCONTROL: leftCtrl_ = keyDown; break;
    case VK_RCONTROL: rightCtrl_ = keyDown; break;
    case VK_LSHIFT: leftShift_ = keyDown; break;
    case VK_RSHIFT: rightShift_ = keyDown; break;
    case VK_LMENU: leftAlt_ = keyDown; break;
    case VK_RMENU: rightAlt_ = keyDown; break;
    case VK_LWIN: leftWin_ = keyDown; break;
    case VK_RWIN: rightWin_ = keyDown; break;
    default:
        break;
    }
}

void InputCaptureManager::handleMouseEvent(WPARAM wParam, const MSLLHOOKSTRUCT& data)
{
    // While an automation session holds the target, physical mouse input is not forwarded
    // (only injected input flows). Release any relative capture so the host cursor is free.
    if (forwardingSuspended_.load(std::memory_order_acquire))
    {
        if (relativeCaptureActive_.load(std::memory_order_acquire))
        {
            stopRelativeCapture(false);
        }
        return;
    }

    const bool absoluteMode = absoluteMode_.load(std::memory_order_acquire);
    const bool injected = (data.flags & LLMHF_INJECTED) != 0;

    // In relative mode, SetCursorPos(anchor) fires an injected WM_MOUSEMOVE back through
    // the hook. Skip it — it carries no real movement and would send a zero-delta report,
    // effectively halving the usable poll rate.
    if (!absoluteMode && injected)
    {
        return;
    }

    const bool insideBounds = isWithinCaptureBounds(data.pt);
    if (!insideBounds && !injected)
    {
        hasLastMousePoint_ = false;
        if (!absoluteMode)
        {
            stopRelativeCapture(false);
        }
        return;
    }

    if (absoluteMode)
    {
        stopRelativeCapture(false);
    }

    if (!absoluteMode)
    {
        if (!relativeCaptureActive_.load(std::memory_order_acquire))
        {
            startRelativeCapture(data);
            if (!relativeCaptureActive_.load(std::memory_order_acquire))
            {
                hasLastMousePoint_ = false;
                return;
            }
        }

        if (skipNextRelativeEvent_ && wParam == WM_MOUSEMOVE)
        {
            skipNextRelativeEvent_ = false;
            return;
        }
    }

    std::int8_t wheel = 0;
    std::int8_t pan = 0;
    if (wParam == WM_MOUSEWHEEL)
    {
        const int steps = static_cast<int>(static_cast<SHORT>(HIWORD(data.mouseData))) / WHEEL_DELTA;
        wheel = clampInt8(steps);
    }
    else if (wParam == WM_MOUSEHWHEEL)
    {
        const int steps = static_cast<int>(static_cast<SHORT>(HIWORD(data.mouseData))) / WHEEL_DELTA;
        pan = clampInt8(steps);
    }

    updateMouseButtonState(wParam, data);
    std::uint8_t buttons = currentMouseButtonBits();

    if (absoluteMode)
    {
        if (sendAbsoluteMouseState(data.pt, buttons, wheel, pan))
        {
            lastMousePoint_ = data.pt;
            hasLastMousePoint_ = true;
        }
        else
        {
            hasLastMousePoint_ = false;
        }
        return;
    }
    else
    {
        POINT anchor{};
        {
            std::lock_guard<std::mutex> lock(relativeMutex_);
            anchor = relativeAnchorPoint_;
        }

        if (!relativeCaptureActive_.load(std::memory_order_acquire))
        {
            return;
        }

        int dx = data.pt.x - anchor.x;
        int dy = data.pt.y - anchor.y;

        // Split large deltas into multiple reports — boot-protocol mouse uses int8 (±127 max).
        // Without splitting, a fast flick of 300px would be truncated to 127px.
        std::int8_t rem_wheel = wheel;
        std::int8_t rem_pan   = pan;
        do
        {
            std::int8_t dx8 = clampInt8(dx);
            std::int8_t dy8 = clampInt8(dy);
            dx -= dx8;
            dy -= dy8;

            std::array<std::uint8_t, 5> report{};
            report[0] = static_cast<std::uint8_t>(buttons & 0x1F);
            report[1] = static_cast<std::uint8_t>(dx8);
            report[2] = static_cast<std::uint8_t>(dy8);
            report[3] = static_cast<std::uint8_t>(rem_wheel);
            report[4] = static_cast<std::uint8_t>(rem_pan);
            rem_wheel = 0; // only include wheel/pan in the first chunk
            rem_pan   = 0;

            streamer_.publishMouseReport(report);
        } while (dx != 0 || dy != 0);

        SetCursorPos(anchor.x, anchor.y);
    }
}

bool InputCaptureManager::shouldBlockMouse(const MSLLHOOKSTRUCT& data, WPARAM wParam)
{
    (void)data;

    InputCaptureManager* self = nullptr;
    {
        std::lock_guard<std::mutex> guard(instanceMutex_);
        self = instance_;
    }

    if (!self)
    {
        return false;
    }

    if (self->absoluteMode_.load(std::memory_order_acquire))
    {
        return false;
    }

    if (!self->relativeCaptureActive_.load(std::memory_order_acquire))
    {
        return false;
    }

    switch (wParam)
    {
    case WM_MOUSEMOVE:
    case WM_MOUSEWHEEL:
    case WM_MOUSEHWHEEL:
    case WM_LBUTTONDOWN:
    case WM_LBUTTONUP:
    case WM_RBUTTONDOWN:
    case WM_RBUTTONUP:
    case WM_MBUTTONDOWN:
    case WM_MBUTTONUP:
    case WM_XBUTTONDOWN:
    case WM_XBUTTONUP:
        return true;
    default:
        break;
    }

    return false;
}

std::uint8_t InputCaptureManager::currentModifierBits() const
{
    std::uint8_t bits = 0;
    if (leftCtrl_) bits |= kHidModifierLeftCtrl;
    if (leftShift_) bits |= kHidModifierLeftShift;
    if (leftAlt_) bits |= kHidModifierLeftAlt;
    if (leftWin_) bits |= kHidModifierLeftGui;
    if (rightCtrl_) bits |= kHidModifierRightCtrl;
    if (rightShift_) bits |= kHidModifierRightShift;
    if (rightAlt_) bits |= kHidModifierRightAlt;
    if (rightWin_) bits |= kHidModifierRightGui;
    return bits;
}


void InputCaptureManager::sendKeyboardReport()
{
    std::array<std::uint8_t, 8> report{};
    report[0] = currentModifierBits();

    if (keyboardOverflow_)
    {
        std::fill(report.begin() + 2, report.end(), 0x01);
    }
    else
    {
        std::size_t index = 2;
        for (std::uint8_t usage : activeKeys_)
        {
            if (index >= report.size())
            {
                break;
            }
            report[index++] = usage;
        }
    }

    streamer_.publishKeyboardReport(report);
}

void InputCaptureManager::resetKeyboardState()
{
    activeKeys_.clear();
    keyboardOverflow_ = false;
    leftCtrl_ = rightCtrl_ = leftShift_ = rightShift_ = false;
    leftAlt_ = rightAlt_ = leftWin_ = rightWin_ = false;
    menuChordLatched_ = false;
    pauseHotkeyLatched_ = false;
    // Clear the take-back modifier tracker on hook (re)install/remove so a disable/enable cycle can't
    // strand a stale held-state (a false-positive source). The GetAsyncKeyState OR-fallback in
    // checkPauseHotkey covers live modifier state until the hook re-observes the operator's keys.
    pauseModCtrl_.store(false, std::memory_order_release);
    pauseModAlt_.store(false, std::memory_order_release);
    pauseModShift_.store(false, std::memory_order_release);
    pauseModWin_.store(false, std::memory_order_release);
    skipNextRelativeEvent_ = false;
    leftButtonDown_ = rightButtonDown_ = middleButtonDown_ = false;
    xButton1Down_ = xButton2Down_ = false;
    std::array<std::uint8_t, 8> report{};
    streamer_.publishKeyboardReport(report);
}

void InputCaptureManager::clearModifierState()
{
    const bool hadButtons = leftButtonDown_ || rightButtonDown_ || middleButtonDown_ || xButton1Down_ || xButton2Down_;

    // Clear the PHYSICAL hook flags either way.
    leftCtrl_ = rightCtrl_ = leftShift_ = rightShift_ = false;
    leftAlt_ = rightAlt_ = leftWin_ = rightWin_ = false;
    menuChordLatched_ = false;
    leftButtonDown_ = rightButtonDown_ = middleButtonDown_ = false;
    xButton1Down_ = xButton2Down_ = false;

    // But do NOT publish a physical zero report while an automation session owns the device —
    // that would clobber the agent's held injected keys/buttons on the target. The device keeps
    // reflecting the injected state; physical flags are re-synced when forwarding resumes.
    if (forwardingSuspended_.load(std::memory_order_acquire))
    {
        return;
    }

    sendKeyboardReport();

    if (hadButtons)
    {
        if (absoluteMode_.load(std::memory_order_acquire) && hasLastMousePoint_)
        {
            (void)sendAbsoluteMouseState(lastMousePoint_, 0, 0, 0);
        }
        else if (!absoluteMode_.load(std::memory_order_acquire) && relativeCaptureActive_.load(std::memory_order_acquire))
        {
            std::array<std::uint8_t, 5> report{};
            streamer_.publishMouseReport(report);
        }
    }
}

void InputCaptureManager::updateMouseButtonState(WPARAM wParam, const MSLLHOOKSTRUCT& data)
{
    switch (wParam)
    {
    case WM_LBUTTONDOWN:
    case WM_LBUTTONDBLCLK:
        leftButtonDown_ = true;
        break;
    case WM_LBUTTONUP:
        leftButtonDown_ = false;
        break;
    case WM_RBUTTONDOWN:
    case WM_RBUTTONDBLCLK:
        rightButtonDown_ = true;
        break;
    case WM_RBUTTONUP:
        rightButtonDown_ = false;
        break;
    case WM_MBUTTONDOWN:
    case WM_MBUTTONDBLCLK:
        middleButtonDown_ = true;
        break;
    case WM_MBUTTONUP:
        middleButtonDown_ = false;
        break;
    case WM_XBUTTONDOWN:
    case WM_XBUTTONUP:
    case WM_XBUTTONDBLCLK:
    {
        const WORD buttonFlags = HIWORD(data.mouseData);
        const bool pressed = (wParam == WM_XBUTTONDOWN) || (wParam == WM_XBUTTONDBLCLK);
        if (buttonFlags & XBUTTON1)
        {
            xButton1Down_ = pressed;
        }
        if (buttonFlags & XBUTTON2)
        {
            xButton2Down_ = pressed;
        }
        break;
    }
    default:
        break;
    }
}

std::uint8_t InputCaptureManager::currentMouseButtonBits() const
{
    std::uint8_t bits = 0;
    if (leftButtonDown_) bits |= 0x01;
    if (rightButtonDown_) bits |= 0x02;
    if (middleButtonDown_) bits |= 0x04;
    if (xButton1Down_) bits |= 0x08;
    if (xButton2Down_) bits |= 0x10;
    return bits;
}

bool InputCaptureManager::sendAbsoluteMouseState(POINT point, std::uint8_t buttons, std::int8_t wheel, std::int8_t pan)
{
    RECT bounds{};
    if (!getCaptureBounds(bounds))
    {
        return false;
    }

    RECT videoBounds{};
    bool haveVideoBounds = getVideoBounds(videoBounds);
    if (!haveVideoBounds)
    {
        videoBounds = bounds;
    }

    if (haveVideoBounds)
    {
        if (point.x < videoBounds.left || point.x >= videoBounds.right ||
            point.y < videoBounds.top || point.y >= videoBounds.bottom)
        {
            return false;
        }
    }

    const long width = std::max<long>(videoBounds.right - videoBounds.left, 1);
    const long height = std::max<long>(videoBounds.bottom - videoBounds.top, 1);

    const long clampedX = std::clamp<long>(point.x - videoBounds.left, 0, width - 1);
    const long clampedY = std::clamp<long>(point.y - videoBounds.top, 0, height - 1);

    int targetW = targetWidth_.load(std::memory_order_acquire);
    int targetH = targetHeight_.load(std::memory_order_acquire);
    if (targetW <= 0)
    {
        targetW = width;
    }
    if (targetH <= 0)
    {
        targetH = height;
    }

    const long scaledX = (width > 1) ? (clampedX * static_cast<long long>(targetW - 1) / std::max<long>(width - 1, 1)) : 0;
    const long scaledY = (height > 1) ? (clampedY * static_cast<long long>(targetH - 1) / std::max<long>(height - 1, 1)) : 0;

    constexpr std::uint16_t kAbsoluteMax = static_cast<std::uint16_t>(std::numeric_limits<short>::max()); // 32767
    const double normX = (targetW > 1) ? static_cast<double>(scaledX) / static_cast<double>(targetW - 1) : 0.0;
    const double normY = (targetH > 1) ? static_cast<double>(scaledY) / static_cast<double>(targetH - 1) : 0.0;

    const std::uint16_t absX = static_cast<std::uint16_t>(std::clamp<long>(static_cast<long>(std::lround(normX * kAbsoluteMax)), 0, kAbsoluteMax));
    const std::uint16_t absY = static_cast<std::uint16_t>(std::clamp<long>(static_cast<long>(std::lround(normY * kAbsoluteMax)), 0L, static_cast<long>(kAbsoluteMax)));

    std::array<std::uint8_t, 7> report{};
    report[0] = static_cast<std::uint8_t>(buttons & 0x1F);
    report[1] = static_cast<std::uint8_t>((absX >> 8) & 0xFF);
    report[2] = static_cast<std::uint8_t>(absX & 0xFF);
    report[3] = static_cast<std::uint8_t>((absY >> 8) & 0xFF);
    report[4] = static_cast<std::uint8_t>(absY & 0xFF);
    report[5] = static_cast<std::uint8_t>(wheel);
    report[6] = static_cast<std::uint8_t>(pan);

    streamer_.publishMouseAbsoluteReport(report);
    return true;
}

bool InputCaptureManager::isModifierVirtualKey(UINT vk)
{
    switch (vk)
    {
    case VK_LSHIFT:
    case VK_RSHIFT:
    case VK_SHIFT:
    case VK_LCONTROL:
    case VK_RCONTROL:
    case VK_CONTROL:
    case VK_LMENU:
    case VK_RMENU:
    case VK_MENU:
    case VK_LWIN:
    case VK_RWIN:
        return true;
    default:
        return false;
    }
}

std::uint8_t InputCaptureManager::translateVirtualKeyToUsage(UINT vk, UINT scanCode, bool extended)
{
    // Alphabetic keys
    if (vk >= 'A' && vk <= 'Z')
    {
        return static_cast<std::uint8_t>(0x04 + (vk - 'A'));
    }

    // Number row (shiftless values)
    if (vk >= '1' && vk <= '9')
    {
        return static_cast<std::uint8_t>(0x1E + (vk - '1'));
    }
    if (vk == '0')
    {
        return 0x27;
    }

    // OEM symbol keys: use physical scan code → HID so the mapping is
    // layout-independent. VK_OEM_* codes are character-based and differ
    // between layouts (e.g. VK_OEM_MINUS is the German '-' key, but its
    // physical slot is the US '/' slot → HID 0x38, not 0x2D).
    if (!extended)
    {
        switch (scanCode & 0xFF)
        {
        case 0x29: return 0x35; // ` / ~  (DE: ^ / °)
        case 0x0C: return 0x2D; // - / _  (DE: ß / ?)
        case 0x0D: return 0x2E; // = / +  (DE: ´ / `)
        case 0x1A: return 0x2F; // [ / {  (DE: ü / Ü)
        case 0x1B: return 0x30; // ] / }  (DE: + / *)
        case 0x2B: return 0x31; // \ / |  (DE: # / ')
        case 0x27: return 0x33; // ; / :  (DE: ö / Ö)
        case 0x28: return 0x34; // ' / "  (DE: ä / Ä)
        case 0x33: return 0x36; // , / <
        case 0x34: return 0x37; // . / >
        case 0x35: return 0x38; // / / ?  (DE: - / _)
        case 0x56: return 0x64; // Non-US extra key (DE: < / >)
        default:   break;
        }
    }

    switch (vk)
    {
    case VK_RETURN:
        return extended ? 0x58 : 0x28;
    case VK_ESCAPE:
        return 0x29;
    case VK_BACK:
        return 0x2A;
    case VK_TAB:
        return 0x2B;
    case VK_SPACE:
        return 0x2C;
    case VK_CAPITAL:
        return 0x39;
    case VK_F1:
    case VK_F2:
    case VK_F3:
    case VK_F4:
    case VK_F5:
    case VK_F6:
    case VK_F7:
    case VK_F8:
    case VK_F9:
    case VK_F10:
    case VK_F11:
    case VK_F12:
        return static_cast<std::uint8_t>(0x3A + (vk - VK_F1));
    case VK_PRINT:
    case VK_SNAPSHOT:
        return 0x46;
    case VK_SCROLL:
        return 0x47;
    case VK_PAUSE:
        return 0x48;
    case VK_INSERT:
        return 0x49;
    case VK_HOME:
        return 0x4A;
    case VK_PRIOR: // Page Up
        return 0x4B;
    case VK_DELETE:
        return 0x4C;
    case VK_END:
        return 0x4D;
    case VK_NEXT: // Page Down
        return 0x4E;
    case VK_RIGHT:
        return 0x4F;
    case VK_LEFT:
        return 0x50;
    case VK_DOWN:
        return 0x51;
    case VK_UP:
        return 0x52;
    case VK_NUMLOCK:
        return 0x53;
    case VK_DIVIDE:
        return 0x54;
    case VK_MULTIPLY:
        return 0x55;
    case VK_SUBTRACT:
        return 0x56;
    case VK_ADD:
        return 0x57;
    case VK_SEPARATOR:
        return 0x58;
    case VK_DECIMAL:
        return 0x63;
    case VK_CLEAR:
        return 0x5D;
    case VK_APPS:
        return 0x65;
    }

    if (vk >= VK_NUMPAD1 && vk <= VK_NUMPAD9)
    {
        return static_cast<std::uint8_t>(0x59 + (vk - VK_NUMPAD1));
    }
    if (vk == VK_NUMPAD0)
    {
        return 0x62;
    }

    if (vk >= VK_F13 && vk <= VK_F24)
    {
        return static_cast<std::uint8_t>(0x68 + (vk - VK_F13));
    }

    return 0;
}


bool InputCaptureManager::isMouseButtonDownMessage(WPARAM wParam)
{
    switch (wParam)
    {
    case WM_LBUTTONDOWN:
    case WM_RBUTTONDOWN:
    case WM_MBUTTONDOWN:
    case WM_XBUTTONDOWN:
        return true;
    default:
        return false;
    }
}

void InputCaptureManager::startRelativeCapture(const MSLLHOOKSTRUCT& data)
{
    if (absoluteMode_.load(std::memory_order_acquire))
    {
        return;
    }

    // Suspended after an explicit release (Right Ctrl / menu open).
    // Require a deliberate click inside the capture area to re-engage,
    // so that mouse-over alone does not immediately re-lock the cursor.
    if (relativeCaptureSuspended_.load(std::memory_order_acquire))
    {
        return;
    }

    bool activated = false;
    POINT anchor = data.pt;
    RECT bounds{};
    if (getCaptureBounds(bounds))
    {
        anchor.x = std::clamp(anchor.x, bounds.left, bounds.right - 1);
        anchor.y = std::clamp(anchor.y, bounds.top, bounds.bottom - 1);
    }
    {
        std::lock_guard<std::mutex> lock(relativeMutex_);
        if (relativeCaptureActive_.load(std::memory_order_acquire))
        {
            return;
        }

        relativeAnchorPoint_ = anchor;
        relativeCaptureActive_.store(true, std::memory_order_release);
        relativeCaptureSuspended_.store(false, std::memory_order_release);
        ensureCursorHidden(true);
        skipNextRelativeEvent_ = true;
        activated = true;
    }

    if (activated)
    {
        SetCursorPos(anchor.x, anchor.y);
        requestCursorClip(true);
    }

    lastMousePoint_ = anchor;
    hasLastMousePoint_ = true;
}

void InputCaptureManager::stopRelativeCapture(bool suspend)
{
    const bool wasActive = relativeCaptureActive_.exchange(false, std::memory_order_acq_rel);

    {
        std::lock_guard<std::mutex> lock(relativeMutex_);
        if (wasActive)
        {
            ensureCursorHidden(false);
        }
    }

    if (wasActive)
    {
        requestCursorClip(false);
    }

    relativeCaptureSuspended_.store(suspend, std::memory_order_release);

    if (wasActive)
    {
        hasLastMousePoint_ = false;
    }

    skipNextRelativeEvent_ = false;
}

void InputCaptureManager::ensureCursorHidden(bool hidden)
{
    if (cursorHidden_ == hidden)
    {
        return;
    }

    if (hidden)
    {
        while (ShowCursor(FALSE) >= 0) {}
    }
    else
    {
        while (ShowCursor(TRUE) < 0) {}
    }

    cursorHidden_ = hidden;
}

void InputCaptureManager::applyCursorClip(bool enable)
{
    HWND target = targetWindow_.load(std::memory_order_acquire);
    if (!target)
    {
        return;
    }

    if (enable)
    {
        RECT clipRect{};
        if (!computeClipRect(clipRect))
        {
            ReleaseCapture();
            ClipCursor(nullptr);
            cursorClipped_ = false;
            return;
        }

        SetCapture(target);
        cursorClipped_ = ClipCursor(&clipRect) != FALSE;
    }
    else
    {
        ReleaseCapture();
        ClipCursor(nullptr);
        cursorClipped_ = false;
    }
}

void InputCaptureManager::requestCursorClip(bool enable)
{
    HWND target = targetWindow_.load(std::memory_order_acquire);
    if (!target)
    {
        return;
    }

    DWORD windowThread = GetWindowThreadProcessId(target, nullptr);
    if (windowThread == GetCurrentThreadId())
    {
        applyCursorClip(enable);
        return;
    }

    PostMessage(target, WM_INPUT_CAPTURE_UPDATE_CLIP, enable ? 1 : 0, 0);
}

bool InputCaptureManager::computeClipRect(RECT& rect) const
{
    HWND target = targetWindow_.load(std::memory_order_acquire);
    if (!target)
    {
        return false;
    }

    RECT client{};
    if (!GetClientRect(target, &client))
    {
        return false;
    }

    POINT topLeft{client.left, client.top};
    POINT bottomRight{client.right, client.bottom};
    if (!ClientToScreen(target, &topLeft) || !ClientToScreen(target, &bottomRight))
    {
        return false;
    }

    rect.left = topLeft.x;
    rect.top = topLeft.y;
    rect.right = bottomRight.x;
    rect.bottom = bottomRight.y;

    if (rect.right <= rect.left || rect.bottom <= rect.top)
    {
        return false;
    }

    rect.right -= 1;
    rect.bottom -= 1;

    if (rect.right < rect.left)
    {
        rect.right = rect.left;
    }
    if (rect.bottom < rect.top)
    {
        rect.bottom = rect.top;
    }

    return true;
}

// -----------------------------------------------------------------------------
// Injection API. Maintains injected HID state (buttons / modifiers / keys) that
// is independent of the physical hook state, and publishes boot-format reports.
// Called from the IPC automation-session threads; guarded by injectMutex_.
// -----------------------------------------------------------------------------

void InputCaptureManager::injectMouseMove(int dx, int dy)
{
    std::lock_guard<std::mutex> lock(injectMutex_);
    if (!forwardingSuspended_.load(std::memory_order_acquire)) return;  // session ended; drop
    // Split into <=127 px chunks so large moves are not truncated (matches the physical path).
    do
    {
        const std::int8_t dx8 = clampInt8(dx);
        const std::int8_t dy8 = clampInt8(dy);
        dx -= dx8;
        dy -= dy8;
        std::array<std::uint8_t, 5> report{
            static_cast<std::uint8_t>(injectedButtons_ & 0x1F),
            static_cast<std::uint8_t>(dx8),
            static_cast<std::uint8_t>(dy8),
            0, 0};
        streamer_.publishMouseReport(report);
        // Stop promptly if the session paused/ended mid-move so injectMutex_ frees quickly: a
        // pause (operator take-back) blocks on it to release held input, and without this a long
        // clamped move could hold it — and thus stall the take-back — for over a second.
        if (!forwardingSuspended_.load(std::memory_order_acquire)) break;
        // Paced separately from single-report injects: a move is chunked into <=127 px steps, so a
        // corner-slam is ~158 reports and any per-chunk sleep is multiplied by that. Skip the call
        // outright at 0 — Sleep(0) still yields the rest of the timeslice, which at this fan-out is
        // exactly the cost we're removing.
        if (const unsigned moveDelay = injectMoveDelayMs_.load(std::memory_order_acquire); moveDelay != 0)
        {
            Sleep(moveDelay);
        }
    } while (dx != 0 || dy != 0);
}

void InputCaptureManager::injectMouseMoveAbsolute(int targetX, int targetY)
{
    std::lock_guard<std::mutex> lock(injectMutex_);
    if (!forwardingSuspended_.load(std::memory_order_acquire)) return;  // session ended; drop
    // The agent supplies a target-native pixel (a get-text box or get-image coordinate). One report
    // places the pointer there exactly — no corner-slam, no relative accumulation, no per-chunk
    // pacing. Normalise to the 0..32767 HID logical range the absolute descriptor uses; the math
    // mirrors sendAbsoluteMouseState (the physical-capture path) so both agree.
    const int targetW = std::max(targetWidth_.load(std::memory_order_acquire), 1);
    const int targetH = std::max(targetHeight_.load(std::memory_order_acquire), 1);
    const long cx = std::clamp<long>(targetX, 0, targetW - 1);
    const long cy = std::clamp<long>(targetY, 0, targetH - 1);
    constexpr std::uint16_t kAbsoluteMax = 32767;
    const double normX = (targetW > 1) ? static_cast<double>(cx) / (targetW - 1) : 0.0;
    const double normY = (targetH > 1) ? static_cast<double>(cy) / (targetH - 1) : 0.0;
    const auto absX = static_cast<std::uint16_t>(std::lround(normX * kAbsoluteMax));
    const auto absY = static_cast<std::uint16_t>(std::lround(normY * kAbsoluteMax));
    std::array<std::uint8_t, 7> report{
        static_cast<std::uint8_t>(injectedButtons_ & 0x1F),
        static_cast<std::uint8_t>((absX >> 8) & 0xFF), static_cast<std::uint8_t>(absX & 0xFF),
        static_cast<std::uint8_t>((absY >> 8) & 0xFF), static_cast<std::uint8_t>(absY & 0xFF),
        0, 0};
    streamer_.publishMouseAbsoluteReport(report);
}

void InputCaptureManager::injectMouseButton(std::uint8_t buttonBit, bool down)
{
    std::lock_guard<std::mutex> lock(injectMutex_);
    if (!forwardingSuspended_.load(std::memory_order_acquire)) return;  // session ended; drop
    if (down)
    {
        injectedButtons_ |= buttonBit;
    }
    else
    {
        injectedButtons_ &= static_cast<std::uint8_t>(~buttonBit);
    }
    std::array<std::uint8_t, 5> report{static_cast<std::uint8_t>(injectedButtons_ & 0x1F), 0, 0, 0, 0};
    streamer_.publishMouseReport(report);
    Sleep(injectReportDelayMs_.load(std::memory_order_acquire));
}

void InputCaptureManager::injectMouseWheel(std::int8_t wheel, std::int8_t pan)
{
    std::lock_guard<std::mutex> lock(injectMutex_);
    if (!forwardingSuspended_.load(std::memory_order_acquire)) return;  // session ended; drop
    std::array<std::uint8_t, 5> report{
        static_cast<std::uint8_t>(injectedButtons_ & 0x1F), 0, 0,
        static_cast<std::uint8_t>(wheel), static_cast<std::uint8_t>(pan)};
    streamer_.publishMouseReport(report);
    Sleep(injectReportDelayMs_.load(std::memory_order_acquire));
}

void InputCaptureManager::releaseInjectedMouse()
{
    std::lock_guard<std::mutex> lock(injectMutex_);
    injectedButtons_ = 0;
    std::array<std::uint8_t, 5> report{0, 0, 0, 0, 0};
    streamer_.publishMouseReport(report);
}

void InputCaptureManager::sendInjectedKeyboardLocked()
{
    std::array<std::uint8_t, 8> report{};
    report[0] = injectedModifiers_;
    for (std::size_t i = 0; i < injectedKeys_.size() && i < 6; ++i)
    {
        report[2 + i] = injectedKeys_[i];
    }
    streamer_.publishKeyboardReport(report);
    Sleep(injectReportDelayMs_.load(std::memory_order_acquire));
}

void InputCaptureManager::injectKeyUsage(std::uint8_t usage, bool down)
{
    if (usage == 0)
    {
        return;
    }
    std::lock_guard<std::mutex> lock(injectMutex_);
    if (!forwardingSuspended_.load(std::memory_order_acquire)) return;  // session ended; drop
    auto it = std::find(injectedKeys_.begin(), injectedKeys_.end(), usage);
    if (down)
    {
        if (it == injectedKeys_.end() && injectedKeys_.size() < 6)
        {
            injectedKeys_.push_back(usage);
        }
    }
    else if (it != injectedKeys_.end())
    {
        injectedKeys_.erase(it);
    }
    sendInjectedKeyboardLocked();
}

void InputCaptureManager::injectModifier(std::uint8_t modBit, bool down)
{
    std::lock_guard<std::mutex> lock(injectMutex_);
    if (!forwardingSuspended_.load(std::memory_order_acquire)) return;  // session ended; drop
    if (down)
    {
        injectedModifiers_ |= modBit;
    }
    else
    {
        injectedModifiers_ &= static_cast<std::uint8_t>(~modBit);
    }
    sendInjectedKeyboardLocked();
}

void InputCaptureManager::injectKeyTap(std::uint8_t usage, std::uint8_t modifiers)
{
    std::lock_guard<std::mutex> lock(injectMutex_);
    if (!forwardingSuspended_.load(std::memory_order_acquire)) return;  // session ended; drop
    const std::uint8_t savedMods = injectedModifiers_;
    if (modifiers != 0)
    {
        injectedModifiers_ |= modifiers;
        sendInjectedKeyboardLocked();
    }
    if (usage != 0)
    {
        const bool alreadyHeld =
            std::find(injectedKeys_.begin(), injectedKeys_.end(), usage) != injectedKeys_.end();
        if (!alreadyHeld && injectedKeys_.size() < 6)
        {
            injectedKeys_.push_back(usage);
            sendInjectedKeyboardLocked();
            injectedKeys_.pop_back();
            sendInjectedKeyboardLocked();
        }
    }
    if (injectedModifiers_ != savedMods)
    {
        injectedModifiers_ = savedMods;
        sendInjectedKeyboardLocked();
    }
}

void InputCaptureManager::releaseInjectedKeys()
{
    std::lock_guard<std::mutex> lock(injectMutex_);
    injectedModifiers_ = 0;
    injectedKeys_.clear();
    sendInjectedKeyboardLocked();
}

void InputCaptureManager::releaseAllInjected()
{
    releaseInjectedKeys();
    releaseInjectedMouse();
}

std::uint8_t InputCaptureManager::mouseButtonNameToBit(const std::string& name)
{
    if (name == "left") return 0x01;
    if (name == "right") return 0x02;
    if (name == "middle") return 0x04;
    if (name == "x1") return 0x08;
    if (name == "x2") return 0x10;
    return 0;
}

std::uint8_t InputCaptureManager::modifierNameToBit(const std::string& name)
{
    if (name == "ctrl" || name == "lctrl" || name == "control") return 0x01;
    if (name == "shift" || name == "lshift") return 0x02;
    if (name == "alt" || name == "lalt") return 0x04;
    if (name == "win" || name == "lwin" || name == "meta" || name == "gui") return 0x08;
    if (name == "rctrl") return 0x10;
    if (name == "rshift") return 0x20;
    if (name == "ralt" || name == "altgr") return 0x40;
    if (name == "rwin") return 0x80;
    if (name.rfind("mod:", 0) == 0)
    {
        return static_cast<std::uint8_t>(std::strtoul(name.c_str() + 4, nullptr, 0) & 0xFF);
    }
    return 0;
}

std::uint8_t InputCaptureManager::keyNameToUsage(const std::string& name)
{
    if (name.empty()) return 0;
    if (name.rfind("usage:", 0) == 0)
    {
        return static_cast<std::uint8_t>(std::strtoul(name.c_str() + 6, nullptr, 0) & 0xFF);
    }
    if (name.size() == 1)
    {
        const char c = name[0];
        if (c >= 'a' && c <= 'z') return static_cast<std::uint8_t>(0x04 + (c - 'a'));
        if (c >= 'A' && c <= 'Z') return static_cast<std::uint8_t>(0x04 + (c - 'A'));
        if (c >= '1' && c <= '9') return static_cast<std::uint8_t>(0x1E + (c - '1'));
        if (c == '0') return 0x27;
    }
    if (name == "enter" || name == "return") return 0x28;
    if (name == "esc" || name == "escape") return 0x29;
    if (name == "backspace") return 0x2A;
    if (name == "tab") return 0x2B;
    if (name == "space") return 0x2C;
    if (name == "delete" || name == "del") return 0x4C;
    if (name == "insert" || name == "ins") return 0x49;
    if (name == "home") return 0x4A;
    if (name == "end") return 0x4D;
    if (name == "pageup" || name == "pgup") return 0x4B;
    if (name == "pagedown" || name == "pgdn") return 0x4E;
    if (name == "right") return 0x4F;
    if (name == "left") return 0x50;
    if (name == "down") return 0x51;
    if (name == "up") return 0x52;
    if (name == "capslock") return 0x39;
    if (name.size() >= 2 && (name[0] == 'f' || name[0] == 'F'))
    {
        const int n = std::atoi(name.c_str() + 1);
        if (n >= 1 && n <= 12) return static_cast<std::uint8_t>(0x3A + (n - 1));
        if (n >= 13 && n <= 24) return static_cast<std::uint8_t>(0x68 + (n - 13));
    }
    return 0;
}

bool InputCaptureManager::parseKeyCombo(const std::string& combo, std::uint8_t& usageOut,
                                        std::uint8_t& modsOut)
{
    usageOut = 0;
    modsOut = 0;
    bool haveKey = false;
    std::size_t start = 0;
    while (start <= combo.size())
    {
        const std::size_t plus = combo.find('+', start);
        const std::string token =
            combo.substr(start, plus == std::string::npos ? std::string::npos : plus - start);
        if (!token.empty())
        {
            const std::uint8_t mod = modifierNameToBit(token);
            if (mod != 0)
            {
                modsOut |= mod;
            }
            else
            {
                const std::uint8_t usage = keyNameToUsage(token);
                if (usage == 0) return false;  // unknown token
                usageOut = usage;
                haveKey = true;
            }
        }
        if (plus == std::string::npos) break;
        start = plus + 1;
    }
    return haveKey || modsOut != 0;
}

bool InputCaptureManager::charToKeystroke(char32_t cp, const std::string& layout,
                                          std::uint8_t& usageOut, std::uint8_t& modsOut)
{
    constexpr std::uint8_t SH = 0x02;  // left shift
    constexpr std::uint8_t AG = 0x40;  // right alt (AltGr)
    usageOut = 0;
    modsOut = 0;
    const bool de = (layout == "de");

    switch (cp)
    {
        case U' ':  usageOut = 0x2C; return true;
        case U'\t': usageOut = 0x2B; return true;
        case U'\n': usageOut = 0x28; return true;
        case U'\r': return false;  // ignore CR
        default: break;
    }

    // Letters. On QWERTZ, y and z are swapped relative to the US usages.
    if (cp >= U'a' && cp <= U'z')
    {
        const char c = static_cast<char>(cp);
        if (de && c == 'z') { usageOut = 0x1C; return true; }
        if (de && c == 'y') { usageOut = 0x1D; return true; }
        usageOut = static_cast<std::uint8_t>(0x04 + (c - 'a'));
        return true;
    }
    if (cp >= U'A' && cp <= U'Z')
    {
        std::uint8_t u = 0, m = 0;
        charToKeystroke(static_cast<char32_t>(cp - U'A' + U'a'), layout, u, m);
        usageOut = u;
        modsOut = SH;
        return true;
    }

    if (!de)
    {
        switch (cp)
        {
            case U'1': usageOut=0x1E; return true; case U'!': usageOut=0x1E; modsOut=SH; return true;
            case U'2': usageOut=0x1F; return true; case U'@': usageOut=0x1F; modsOut=SH; return true;
            case U'3': usageOut=0x20; return true; case U'#': usageOut=0x20; modsOut=SH; return true;
            case U'4': usageOut=0x21; return true; case U'$': usageOut=0x21; modsOut=SH; return true;
            case U'5': usageOut=0x22; return true; case U'%': usageOut=0x22; modsOut=SH; return true;
            case U'6': usageOut=0x23; return true; case U'^': usageOut=0x23; modsOut=SH; return true;
            case U'7': usageOut=0x24; return true; case U'&': usageOut=0x24; modsOut=SH; return true;
            case U'8': usageOut=0x25; return true; case U'*': usageOut=0x25; modsOut=SH; return true;
            case U'9': usageOut=0x26; return true; case U'(': usageOut=0x26; modsOut=SH; return true;
            case U'0': usageOut=0x27; return true; case U')': usageOut=0x27; modsOut=SH; return true;
            case U'-': usageOut=0x2D; return true; case U'_': usageOut=0x2D; modsOut=SH; return true;
            case U'=': usageOut=0x2E; return true; case U'+': usageOut=0x2E; modsOut=SH; return true;
            case U'[': usageOut=0x2F; return true; case U'{': usageOut=0x2F; modsOut=SH; return true;
            case U']': usageOut=0x30; return true; case U'}': usageOut=0x30; modsOut=SH; return true;
            case U'\\':usageOut=0x31; return true; case U'|': usageOut=0x31; modsOut=SH; return true;
            case U';': usageOut=0x33; return true; case U':': usageOut=0x33; modsOut=SH; return true;
            case U'\'':usageOut=0x34; return true; case U'"': usageOut=0x34; modsOut=SH; return true;
            case U'`': usageOut=0x35; return true; case U'~': usageOut=0x35; modsOut=SH; return true;
            case U',': usageOut=0x36; return true; case U'<': usageOut=0x36; modsOut=SH; return true;
            case U'.': usageOut=0x37; return true; case U'>': usageOut=0x37; modsOut=SH; return true;
            case U'/': usageOut=0x38; return true; case U'?': usageOut=0x38; modsOut=SH; return true;
            default: return false;
        }
    }

    // DE QWERTZ: digits/symbols, umlauts, and the AltGr characters used in code.
    switch (cp)
    {
        case U'1': usageOut=0x1E; return true; case U'!': usageOut=0x1E; modsOut=SH; return true;
        case U'2': usageOut=0x1F; return true; case U'"': usageOut=0x1F; modsOut=SH; return true;
        case U'3': usageOut=0x20; return true; case U'§': usageOut=0x20; modsOut=SH; return true;  // paragraph (shift+3)
        case U'4': usageOut=0x21; return true; case U'$': usageOut=0x21; modsOut=SH; return true;
        case U'5': usageOut=0x22; return true; case U'%': usageOut=0x22; modsOut=SH; return true;
        case U'6': usageOut=0x23; return true; case U'&': usageOut=0x23; modsOut=SH; return true;
        case U'7': usageOut=0x24; return true; case U'/': usageOut=0x24; modsOut=SH; return true;
        case U'8': usageOut=0x25; return true; case U'(': usageOut=0x25; modsOut=SH; return true;
        case U'9': usageOut=0x26; return true; case U')': usageOut=0x26; modsOut=SH; return true;
        case U'0': usageOut=0x27; return true; case U'=': usageOut=0x27; modsOut=SH; return true;
        case U'ß': usageOut=0x2D; return true;              // ß
        case U'?': usageOut=0x2D; modsOut=SH; return true;
        case U'{': usageOut=0x24; modsOut=AG; return true;       // AltGr+7
        case U'[': usageOut=0x25; modsOut=AG; return true;       // AltGr+8
        case U']': usageOut=0x26; modsOut=AG; return true;       // AltGr+9
        case U'}': usageOut=0x27; modsOut=AG; return true;       // AltGr+0
        case U'\\':usageOut=0x2D; modsOut=AG; return true;       // AltGr+ß
        case U'@': usageOut=0x14; modsOut=AG; return true;       // AltGr+q
        case U'€': usageOut=0x08; modsOut=AG; return true;  // € AltGr+e
        case U'ü': usageOut=0x2F; return true; case U'Ü': usageOut=0x2F; modsOut=SH; return true;  // ü Ü
        case U'+': usageOut=0x30; return true; case U'*': usageOut=0x30; modsOut=SH; return true;
        case U'~': usageOut=0x30; modsOut=AG; return true;       // AltGr++
        case U'ö': usageOut=0x33; return true; case U'Ö': usageOut=0x33; modsOut=SH; return true;  // ö Ö
        case U'ä': usageOut=0x34; return true; case U'Ä': usageOut=0x34; modsOut=SH; return true;  // ä Ä
        case U'#': usageOut=0x32; return true; case U'\'': usageOut=0x32; modsOut=SH; return true;
        case U'°': usageOut=0x35; modsOut=SH; return true;  // degree. NB '^' is a DE dead key: leave it
                                                            // unmapped rather than silently composing.
        case U',': usageOut=0x36; return true; case U';': usageOut=0x36; modsOut=SH; return true;
        case U'.': usageOut=0x37; return true; case U':': usageOut=0x37; modsOut=SH; return true;
        case U'-': usageOut=0x38; return true; case U'_': usageOut=0x38; modsOut=SH; return true;
        case U'<': usageOut=0x64; return true; case U'>': usageOut=0x64; modsOut=SH; return true;
        case U'|': usageOut=0x64; modsOut=AG; return true;       // AltGr+<
        default: return false;
    }
}

void InputCaptureManager::injectType(const std::string& utf8, const std::string& layout,
                                     std::vector<std::string>& unmappedOut)
{
    std::size_t i = 0;
    while (i < utf8.size())
    {
        const unsigned char c0 = static_cast<unsigned char>(utf8[i]);
        char32_t cp = c0;
        std::size_t len = 1;
        auto cont = [&](std::size_t k) { return static_cast<char32_t>(static_cast<unsigned char>(utf8[i + k]) & 0x3F); };
        if (c0 < 0x80) { cp = c0; len = 1; }
        else if ((c0 >> 5) == 0x6 && i + 1 < utf8.size()) { cp = ((c0 & 0x1F) << 6) | cont(1); len = 2; }
        else if ((c0 >> 4) == 0xE && i + 2 < utf8.size()) { cp = ((c0 & 0x0F) << 12) | (cont(1) << 6) | cont(2); len = 3; }
        else if ((c0 >> 3) == 0x1E && i + 3 < utf8.size()) { cp = ((c0 & 0x07) << 18) | (cont(1) << 12) | (cont(2) << 6) | cont(3); len = 4; }

        if (cp == U'\r')  // ignore carriage return; not an un-typable character
        {
            i += len;
            continue;
        }
        if (!forwardingSuspended_.load(std::memory_order_acquire))
        {
            break;  // session ended mid-type; stop
        }
        std::uint8_t usage = 0, mods = 0;
        if (charToKeystroke(cp, layout, usage, mods) && usage != 0)
        {
            injectKeyTap(usage, mods);
        }
        else
        {
            unmappedOut.push_back(utf8.substr(i, len));
        }
        i += len;
    }
}
