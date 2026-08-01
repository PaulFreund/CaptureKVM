# pckvmctl — CLI Remote-Control for CaptureKVM (Design Document)

Status: **Draft / brainstorm** — decisions marked ✅, open questions marked ❓
Date: 2026-07-08 (body); revised through 2026-07-20 (§8a–8e)

> **Reading order / authority.** §1–8 are the original draft. §8a–8e are later revision
> rounds (design review, code-work reframe, external review, human-in-the-loop) that
> **supersede** parts of the body. Where they conflict, **the later section wins.** Inline
> `⇒ superseded by …` pointers mark the spots. The §1–8 text is kept for rationale, not as
> the implementation spec — build from §8c/§8d/§8e.

## 1. Goal

A CLI tool (`pckvmctl.exe`) that talks to a **running pckvm instance** over local IPC and
lets an AI agent (Claude Code) or scripts drive the KVM: query state, grab screenshots of
the captured video, and inject keyboard/mouse input into the target machine.

Explicitly chosen **instead of MCP**: a plain CLI is callable from any agent's shell tool
with zero setup, self-documents via `help`, and composes with pipes/scripts.

## 2. Architecture

```
+------------------+       Named Pipe        +------------------+   COM5/7    +--------+   USB   +--------+
|  pckvmctl.exe    | <====================>  |  pckvm.exe       | ==========> | Bridge | ======> | Target |
|  (CLI client)    |  JSON req/resp (UTF-8)  |  (IPC server     |  TLV frames | ESP32  |  HID    |        |
+------------------+                         |   thread)        |             +--------+         +--------+
                                             +------------------+
```

- **Server**: a small IPC thread inside pckvm. Never touches the render loop directly;
  communicates with the rest of the app through the existing thread-safe seams
  (`SerialStreamer::publish*`, atomics, frame mutex).
- **Client**: `pckvmctl`, a new CMake target in the same repo (shares protocol header).
  No runtime dependencies beyond Win32.

## 3. IPC transport — ✅ Windows Named Pipes (message mode)

| Option | Verdict | Reason |
|---|---|---|
| **Named Pipe, `PIPE_TYPE_MESSAGE`** | ✅ chosen | Kernel-local, no firewall prompts, **message mode gives free framing** (1 `WriteFile` = 1 `ReadFile`, no length prefix / delimiter parsing needed for JSON), built-in client SID security, native Win32 fit for this codebase |
| TCP loopback | ✗ | Windows Firewall dialogs, TCP stack overhead, needs message framing, port collisions between the two instances |
| AF_UNIX on Windows | ✗ | Works since Win10 1803 but has no message mode, needs framing, less idiomatic, socket file cleanup issues |
| Shared memory + events | ✗ | Fastest but far more code; irrelevant at our message rates |

Key constraint honored: `PIPE_TYPE_MESSAGE | PIPE_READMODE_MESSAGE`, `PIPE_ACCESS_DUPLEX`.
⇒ **superseded by RV5 (§8c):** do **not** use blocking `PIPE_WAIT` + a single serve→disconnect
loop. Use overlapped I/O, a stop event, `CancelIoEx`, and a few concurrent pipe instances
(agents launch parallel `pckvmctl` calls); serialize command *execution* with a mutex.

### Multi-instance support (DRV + BDR run in parallel!)

- Pipe name: `\\.\pipe\pckvm.<instanceName>`
- `instanceName` comes from a new `settings.json` key `"instanceName"` (✅ default derived
  from the directory containing `pckvm.exe`, e.g. `DRV CaptureKVMBridge` → `DRV`; override
  via the settings key). ⇒ **refined by §8c:** when auto-deriving, use a sanitized dir
  basename + a stable path hash (not just the first token, which collides), and include the
  **Windows session ID** in the pipe name.
- `pckvmctl --instance DRV <command>`; with **exactly one** running instance the flag is
  optional (auto-discovery).
- Discovery: enumerate `\\.\pipe\` (via `FindFirstFile` on `\\.\pipe\*`) for the
  `pckvm.` prefix → `pckvmctl list` prints all reachable instances.

### Security

⇒ **superseded by RV4 (§8c) — the original claims here were wrong.**
- ~~Default DACL (same user only) is sufficient.~~ **False.** The default named-pipe DACL is
  *not* same-user-only (grants broader default access, accepts remote clients). Build an
  **explicit DACL** with the logon SID (+ optionally SYSTEM) and set
  `PIPE_REJECT_REMOTE_CLIENTS`.
- `FILE_FLAG_FIRST_PIPE_INSTANCE` **is** the squat defence (this was corrected during the IPC
  code review — see RV4 in §8c). Create the first instance with it so an already-owned pipe
  name fails creation and the server refuses to start rather than attaching under a squatter's
  security descriptor.
- Still valid: reject messages > 64 KiB; no secrets in the protocol.

## 4. Wire protocol — ✅ JSON, one object per pipe message

Request:
```json
{ "cmd": "inject-keyboard", "id": 1, "params": { ... } }
```
Response (always mirrors `id`):
```json
{ "id": 1, "ok": true,  "result": { ... } }
{ "id": 1, "ok": false, "error": { "code": "NOT_CONNECTED", "message": "serial bridge not connected" } }
```

- UTF-8, no envelope/length needed (message mode frames it).
- `protocolVersion` returned by `get-state`; client warns on mismatch. ⇒ **superseded by RV7
  (§8c):** carry `protocolVersion` on **every** request/response and reject a mismatch before
  any side effect; replace `"id": 1` with a globally unique `requestId` (enables dedup /
  `OUTCOME_UNKNOWN` on a connection lost mid-action).
- Error codes are SCREAMING_SNAKE strings, not numbers (self-explaining for agents).
- JSON library: ✅ **nlohmann/json** single header into `third_party/` (most common,
  header-only, ideal at our message sizes; RapidJSON perf irrelevant here).
  The hand-rolled parser in `Settings.cpp` stays untouched (separate concern).

## 5. Commands (v1)

### 5.1 `help` — agent-teachable self-description
- `pckvmctl help` → human/agent-readable overview of every command.
- `pckvmctl help --json` → machine-readable schema (command → params → types → examples).
- `pckvmctl help <command>` → detailed page incl. key-name table for keyboard.
- Every error response may include a `"hint"` field pointing at the right `help` page.

### 5.2 `get-state`
Returns everything an agent needs to decide "is this thing alive":
```json
{
  "ok": true,
  "result": {
    "protocolVersion": 1,
    "appVersion": "<git describe>",
    "instance": "DRV",
    "video":  { "capturing": true, "device": "HDPro 1", "width": 1920, "height": 1200,
                "lastFrameAgeMs": 16 },
    "serial": { "connected": true, "port": "COM7", "baud": 2000000 },
    "input":  { "captureEnabled": true, "relativeCaptureActive": false, "menuOpen": false },
    "keepAlive": { "enabled": true, "intervalSeconds": 60 }
  }
}
```

### 5.3 `get-image` — ✅ file on disk, path in response (NOT base64 on stdout)
Research result: agents (Claude Code) read images natively via file path with the Read
tool; models want ≤1568 px on the long edge (≈1.15 MP), cost ≈ `(w*h)/750` tokens.
Base64 on stdout would be ingested as *text* tokens — far worse than useless. PNG is
preferred for UI/text crispness; JPEG when size matters.

```
pckvmctl get-image [--out <path>] [--format png|jpeg] [--quality 85] [--max-edge 1568] [--full]
                    [--region x,y,w,h] [--wait-new | --min-frame-id N]   # ⇒ added by §8b / RV8
```
- Default: PNG, downscaled to 1568 px long edge (1920×1200 → 1568×980 ≈ 2 000 tokens).
- `--full`: native resolution, no downscale.
- Default output: `%TEMP%\pckvm\frame-<instance>-latest.png` (**overwrite**) + a ring of the
  last ~10; `--out` keeps a specific file. (⇒ §8a refinement — was `-<timestamp>`.)
- Response includes coordinate-space + freshness fields (⇒ R2/RV8): `path`, `imageWidth/Height`,
  `targetWidth/Height`, `scale`, `frameId`, `captureGeneration`, `capturedAgeMs`.
- Encoder: ✅ **WIC** (Windows Imaging Component) — PNG/JPEG + high-quality scaler,
  zero new dependencies. Server-side encode from the existing `CpuFrame` (BGRA, under
  `frameMutex_`), copy-then-encode so the render loop never blocks.
- ❓ open: also embed a tiny thumbnail as base64 in the JSON for quick sanity checks?
  (leaning **no** — keep responses small, path is enough)

### 5.4 `inject-mouse`
The bridge accepts **relative** boot-format reports only (5 bytes) — mirror exactly that:
```
pckvmctl inject-mouse --move 40,-10                # relative delta (auto-split into ±127 chunks)
pckvmctl inject-mouse --down left                  # press & hold
pckvmctl inject-mouse --up left
pckvmctl inject-mouse --click left [--double]      # press+release (+optional second click)
pckvmctl inject-mouse --wheel -3  --pan 1
pckvmctl inject-mouse --move 100,0 --down left     # combinable; order: buttons-down, move, wheel, buttons-up
```
- Buttons: `left|right|middle|x1|x2`.
- Server keeps an **injected-button state** so `--move` while holding keeps the button bit
  set in every report (HID reports are absolute button state + relative motion).
- Deltas > ±127 are split into chained reports server-side (same logic as InputCapture).

#### `--move-to x,y` — ✅ in v1, two paths depending on bridge capability

**Preferred path — absolute HID as a per-board firmware capability** (`APP_ENABLE_ABS_MOUSE`,
Kconfig build flag, default OFF):
- When enabled, the firmware exposes a **third, dedicated HID interface** for absolute
  mouse only: 16-bit X/Y (0..32767 normalized), **no Report ID** (single-report interface
  needs none), `subclass=0, proto=0`. The main boot mouse stays byte-identical.
- Why this does not repeat the earlier SINA failure: back then the problem was Report-ID
  prefixed reports resp. **two competing `proto=2` boot-mouse interfaces**. A none-protocol
  digitizer-style interface alongside one boot mouse is ordinary multi-interface HID.
- The SINA board keeps the flag OFF → descriptor unchanged → zero risk to the working
  setup. The Mac/Windows board gets pixel-exact `move-to` with no acceleration issues
  (absolute coordinates bypass pointer acceleration entirely).
- Reactivation cost is low: `TUD_HID_REPORT_DESC_ABSMOUSE_16BIT` exists in git history
  (`6eb82d8`), TLV type 0x04 (MouseAbsolute) is still parsed by the firmware, and the host
  still has `publishMouseAbsoluteReport` — only the final send path was cut.
- Host capability flag: `settings.json` `"bridgeAbsoluteMouse": true|false` (no TLV
  back-channel for auto-discovery; that's v2). Exposed in `get-state`.

**Fallback path — corner slam + chunked deltas** (bridge without the capability):
1. ~40 large negative deltas force the cursor to a guaranteed (0,0).
2. Chunked deltas to the requested (x,y).
3. **Accuracy caveat (documented in `help`)**: target-side pointer acceleration breaks the
   counts→pixels mapping (Windows "Enhance pointer precision"; macOS always accelerates).
   Exact on Windows with pointer speed 6/11 + acceleration off. Agents should verify with
   `get-image` and correct with small `--move` deltas (closed loop).

`move-to` picks the path automatically; response says which was used:
`{"method": "absolute"|"slam", "assumedPosition": [x,y], "accurate": true|false}`.

### 5.5 `inject-keyboard`
Bridge format: 8-byte boot report (modifier bits + up to 6 usage codes). API must support
combos and press/release explicitly:

```
pckvmctl inject-keyboard --tap a                    # press+release
pckvmctl inject-keyboard --tap ctrl+alt+del         # combo: modifiers held around key tap
pckvmctl inject-keyboard --down ctrl --down shift   # hold modifiers
pckvmctl inject-keyboard --tap esc --up ctrl --up shift
pckvmctl inject-keyboard --type "Hello Wörld!"      # text → sequence of taps (layout-aware)
pckvmctl inject-keyboard --release-all              # panic button: zero report
```
- Key names: HID usage names (`a`..`z`, `0`..`9`, `f1`..`f24`, `enter`, `esc`, `tab`,
  `space`, `backspace`, `delete`, `home`, `end`, `pageup`, `pagedown`, arrows,
  `ctrl|lctrl|rctrl`, `shift|…`, `alt|altgr|…`, `win|…`) **plus** raw escape hatch
  `usage:0x04` / `mod:0x01`. Full table in `help inject-keyboard`.
- Server keeps **injected-keyboard state** (active modifiers + keys) and emits correct
  report sequences; `--tap x+y+z` automatically orders modifier-down → key-down →
  key-up → modifier-up.
- `--type`: maps chars → usage+shift/AltGr for the **target layout**. ✅ decided —
  **not discoverable, so configurable + agent-probeable**:
  - The HID protocol has no layout back-channel (the only target→bridge feedback is the
    LED output report — Caps/Num state, no layout info). The target OS alone decides how
    usage codes map to characters, so automatic detection is impossible at our layer.
  - Config chain: `settings.json` key `"targetLayout"` (default `de`) → CLI `--layout`
    per call → runtime `set-config --layout <de|us>` (persists to settings) so an agent
    can switch after probing without touching files. `get-state` reports the active layout.
  - **Probe recipe documented in `help layout`** for agents: focus a safe text field on
    the target, `inject-keyboard --tap usage:0x1C` (types `y` on US, `z` on QWERTZ) plus
    one or two symbol keys, `get-image`, read what appeared, then `set-config --layout …`.
  - Mapping tables live in `IpcProtocol.hpp` (start with `de` + `us`; extensible).
- Timing: **poll-paced** back-to-back reports (endpoint `bInterval=1`), gated by the RV1 FIFO,
  with **report-sequence minimization** (transition-merge → ~N+1 reports per distinct-key run;
  see §8b "Bulk keyboard entry"). `--delay-ms` slows it for picky lockscreens; not a fixed 8 ms.

### 5.6 `list`
Discovers running instances (see §3): `{ "instances": [ { "name": "DRV", "pipe": "..." }, ... ] }`

### 5.7 `set-config`
Runtime-adjustable settings, persisted through the existing `SettingsManager`:
```
pckvmctl set-config --layout us          # target keyboard layout (after a probe)
pckvmctl set-config --keep-alive on --keep-alive-interval 120
```
Returns the resulting effective config (same shape as the `get-state` fields it touches).

## 6. Interaction with real user input

⇒ **superseded by RV3 (§8c) + §8e.** The original "document it, don't solve it" policy is
replaced by a **leased automation session** that disables local capture while the agent
holds it and force-releases everything on expiry/disconnect/pause. Kept for context:

Injected reports go through the same `SerialStreamer::publish*` queues as hook input, so
serial-level interleaving is safe. BUT: hook input and injected input each maintain their
own button/modifier state and can fight (e.g. user holds Shift physically while agent
releases all) — which is exactly why the lease (not mere documentation) is required.

## 7. CLI conventions

- stdout: **exactly one JSON object for EVERY outcome** — success *and* local failures (arg
  parse, usage, connection). Nothing goes to stderr except crashes. (⇒ RV8/§8c; corrects the
  earlier "errors on stderr".)
- Output-format flags (reconciled — the draft had a `--pretty`/`--human` clash):
  - default = single compact JSON line (agents parse directly),
  - `--pretty` = indented JSON (still machine-parseable),
  - `--human` = human-readable text prose (not JSON).
- Exit codes: `0` ok, `1` command error (JSON `error` object on stdout), `2` connection/usage
  error (**still a JSON `error` object on stdout**, non-zero exit for scripts).
- Timeout: separate connect/write/read deadlines via overlapped I/O (⇒ RV5), `--timeout-ms`
  override.
- All commands accept `--instance <name>` (**mandatory for injection when >1 instance runs** —
  RV3).

## 8. Implementation plan (v1)

1. `include/IpcServer.hpp` + `src/IpcServer.cpp` — pipe server thread, JSON dispatch,
   injected-input state machines (kbd/mouse), WIC encoder for `get-image`.
2. Wire into `Application`: start/stop in `run()`; accessor snapshot struct for
   `get-state`; frame copy under `frameMutex_`.
3. `tools/pckvmctl/main.cpp` — argument parsing (hand-rolled, no dependency), pipe client,
   `help` content.
4. `third_party/nlohmann/json.hpp` (single header).
5. CMake: new target `pckvmctl`; shared header `include/IpcProtocol.hpp` (command names,
   error codes, key-name table — single source of truth for `help`).
6. Docs: `docs/pckvmctl.md` usage guide (what `help` prints, in repo form).
7. **Firmware (CaptureKVMBridge)**: `APP_ENABLE_ABS_MOUSE` Kconfig flag → third HID
   instance with the 16-bit absolute descriptor (restore from `6eb82d8`), reconnect
   `send_mouse_abs_report_now`. Flash only onto the non-SINA board.

Rough order: protocol header → server skeleton + get-state → pckvmctl + help →
inject-keyboard → inject-mouse → get-image → firmware abs-mouse flag → move-to →
polish (list, timeouts, release-all).

## 8a. Design review — revisions after critique (2026-07-08)

Five changes to the original draft, kept here so the reasoning is not lost:

### R1 — Single input state machine (reuse InputCaptureManager) ✅
Do **not** put a keyboard/mouse state machine in the IPC server. `InputCaptureManager`
already owns HID state (active modifiers, held buttons, 6KRO `activeKeys_`) and the report
builders (`translateVirtualKeyToUsage`, `clampInt8`, delta splitting, button bits). Two
state machines feeding the same `SerialStreamer` would desync (server holds Shift, hook
releases all). Instead add an **injection API** to InputCaptureManager
(`injectKeyTap/Down/Up`, `injectMouse`, `injectMoveTo`, `injectType`, `releaseAllInjected`)
that shares that one state. The IPC server becomes a thin JSON→method translator. Layout
translation (`de`/`us`) lives in one place.

### R2 — Explicit coordinate-space contract ✅
`get-image` downscales (1568 px) but the target is native (e.g. 1920×1200). If `move-to`
took only target coordinates, an agent clicking pixel (x,y) *seen in the scaled image*
would miss. Therefore:
- `get-image` response returns `imageWidth/Height`, `targetWidth/Height`, `scale`.
- `move-to` gains `--space image|target|normalized` (default **image** — agents reason in
  what they see). Server converts to target space before slam/absolute.

### R3 — Safety guard (SINA is a government secure system) ✅
- `settings.json` `"remoteControlEnabled"` (default **false**) — injection commands fail
  with a clear message until a human enables it. `get-state`/`get-image` stay allowed.
- With more than one running instance, `--instance` is **mandatory** for injection (no
  auto-select) so an agent can't type into the wrong (SINA) box by accident.
- Optional `"purpose"` label in settings (e.g. "SINA prod" / "Mac test"), surfaced in
  `get-state` for agent confirmation.
- `inject-* --release-all` panic reset retained.

### R4 — LED output report as the one real back-channel (protocol allows it now, impl v2)
HID is not fully one-way: the target sends **output reports** (Caps/Num/Scroll-Lock) which
TinyUSB delivers via `tud_hid_set_report_cb`. Currently ignored. Plan: bridge captures the
LED report → new **reverse** TLV type → `get-state` exposes `capsLock/numLock`. Useful for
stuck-caps detection and as a clean yes/no signal for layout probing (toggle Caps, watch
the LED echo). Design the TLV protocol for a reverse direction **now**; implement v2.

### R5 — `help --json` as a full capability manifest ✅
Primary requirement ("help so Claude can learn") gets first-class treatment: `help --json`
emits the complete machine manifest (commands, param types, enums, examples, key-name
table, layout-probe recipe, the get-image→decide→inject→get-image closed-loop workflow).
One call teaches the whole tool.

### Smaller refinements
- **Screenshot hygiene**: default `frame-<instance>-latest.png` (overwrite) + ring of last
  ~10; `--out` for explicit keep. Avoids hundreds of temp PNGs over a session.
- **Concurrency**: allow a few concurrent pipe instances, serialize command execution with
  a mutex — agents launch parallel `pckvmctl` calls.
- **Testability**: `--dry-run` (validate + print frames, don't send) and `ping`/`get-state`
  that work with no bridge connected, for development without a target.

### Deliberately NOT changed
- **Client language = C++** (shares `IpcProtocol.hpp`, dependency-free, coherent with the
  CMake/MSVC repo) over Python (faster to iterate, agent-readable, but needs a runtime and
  duplicates the protocol). C++ keeps one protocol source of truth.
- **Second TLV transport (USB-Serial/JTAG, COM6/COM8)**: the bridge accepts TLV on both
  CH340 and USB-Serial/JTAG in parallel (confirmed in boot log: `serial_tlv` + `uart_tlv`).
  Injection could bypass a running pckvm via COM6, but that fragments state and
  GetImage/GetState still need pckvm — so IPC-through-pckvm stays the main path. Keep the
  direct-serial route only as a documented fallback for injection when pckvm isn't running.

## 8b. Reframe — the real goal is *code work* on isolated machines (2026-07-08)

Clarified intent: the CLI exists so **Claude Code can do software development on machines
reachable only through CaptureKVM** (video out + synthetic HID in, no target-side agent,
no shell/filesystem/clipboard/network). This is "computer use through a KVM." It raises the
bar well above "inject clicks" and changes what we must build.

### The actual bottleneck is text I/O in BOTH directions
1. **Code IN**: typing files at ~8 ms/char is slow; dropped keystrokes and layout-mismatched
   symbols (`{}[]|\/@~`) are permanent, silent bugs. Worst case for code.
2. **Text OUT**: terminal output, errors, file contents come back only via OCR of
   screenshots — lossy for code (`l/1/I`, `O/0`, indentation).
3. **Loop latency/cost**: type→wait→screenshot→read→decide is multi-second; hundreds of
   full-frame screenshots at ~2000 tokens each is expensive.

The §5 primitives are the universal control layer but make code work *possible and painful*.
Two tiers close the gap.

### Tier 1 — excellent vision+HID (works on ANY target, incl. SINA)
- **`get-text` (OCR)** — server-side OCR via **`Windows.Media.Ocr`** (built into Windows,
  offline, zero dependency, C++/WinRT). Returns text + bounding boxes. Cheap text tokens
  instead of a 2000-token image when Claude only needs to read; also yields click targets.
  Highest cost/latency lever for the dev loop.
- **Region capture** — `get-image --region x,y,w,h`: just the terminal/error. Smaller,
  cheaper, sharper OCR.
- **Verified typing + `--type-file`** — type chunk → screenshot region → confirm → retry
  mismatch. Reliable code entry. Layout-correctness (QWERTZ/US) is mandatory here.
- **`wait --stable` / `wait --change`** — block until the screen settles/changes instead of
  polling screenshots. Cuts round-trips and tokens.

### Tier 2 — USB mass storage: ❌ DECIDED NO (2026-07-20)
Rejected. Would need a HID+Audio+MSC composite, SINA blocks USB storage anyway, and the user
declined it generally. Bulk code transfer therefore stays on the **verified-typing** path
(below) — which makes `--type-file` + report-minimization the primary code-in mechanism, not
a fallback.

### Bulk keyboard entry — fast, reliable typing (replaces the mass-storage lever)
"Multiple keystrokes per package" resolves at two layers:
- **IPC/CLI layer**: `--type "…"` / `--type-file` carry the whole payload in **one** call; the
  server expands it. No per-char process/pipe round-trip. (Already the design.)
- **HID layer**: you *cannot* pack multiple keystrokes into one report — the 8-byte boot report
  is a **state snapshot**, and USB delivers one report per poll. The win is **report-sequence
  minimization**, not bigger packets:
  - **Transition-merge**: release-previous + press-next in the *same* report → **N+1** reports
    for a run of distinct keys (e.g. `[c][a][t][ ]` for "cat"), vs 2N naive. Extra reports only
    where a key **repeats** (`aa` needs an intervening zero report) or the **modifier state
    changes** (case / AltGr).
  - Deliver **poll-paced** back-to-back (endpoint already declares `bInterval=1` = 125 µs on the
    HS port) instead of a fixed 8 ms; **gated by the RV1 FIFO** so no state is dropped.
  - **Correctness rule**: pace ≤ one report per actual poll interval — faster and a merged
    transition silently loses a key. The **verified-typing loop** (`--type-file`: type chunk →
    screenshot region → confirm → retry mismatch) is the safety net that makes merging safe.
  - Net: bulk typing ~1–2 min for a large file (was ~10 min at 2N × 8 ms).

### Honest limitation
Code work through the KVM is inherently vision+HID: reading is OCR-lossy, writing is paced by
USB polling. The above makes both channels as good as physics allows, but it stays slower than
a native shell — KVM is for operating the machine + editing, not a high-throughput file pipe.

### Sequencing
1. Tier-1 control primitives (§5) — foundation, universal.
2. `get-text` early — cheap, high-leverage, no new hardware.
3. Verified typing / `--type-file` with report-minimization, region capture, wait-for —
   dev-loop quality; this is now the code-transfer path (mass storage is out).

### Open decisions
- ✅ USB mass storage — **decided NO**.
- ✅ Build OCR into pckvm (`Windows.Media.Ocr`) — **decided YES; built 2026-07-21** (below).

### Built (2026-07-21)
`get-text` shipped: `Windows.Media.Ocr` over the latest frame (or `--region`), returning the
full text plus a per-line bounding box in **native target pixels** (so boxes double as click
targets). OCR runs inside the server off a locked frame copy — it never touches the render
thread. A missing language pack returns a clear error listing the installed recognizers.

Live-tested against a real target, which sharpened the fidelity picture:
- **Normal-sized UI text reads well** — a dense browser code-review page (menus, URL, titles,
  pipeline/merge status) came back cleanly. That is the actual code-work case, and it works.
- **Small anti-aliased text is the weak spot** — 12 px body text mis-read `pckvmctl` as
  `pg&ymqtl`. The pixels *do* carry the glyphs (a human/vision reads them fine), so this is
  engine weakness, not capture loss.
- **Auto-upscaling** — the engine returns *nothing* for a tiny crop (~150×22) and reads small
  glyphs poorly, so `get-text` enlarges small regions (WIC/Fant) until the short edge clears
  ~48 px before recognition; a full 1080p frame stays at 1×. This flips small regions from
  empty → correct and recovers borderline glyphs (a menu clock's `13:58` that the full-frame
  pass had merged to `1358`). `--scale N` overrides. It does **not** rescue genuinely-degraded
  small non-dictionary tokens — upscaling a blurred `pckvmctl` still mis-reads.
- **Guidance**: `get-text` is the cheap, deterministic first pass and gives exact text for most
  UI. For tiny/ambiguous text, fall back to `get-image` + the agent's own vision; for code-work,
  keep the target's font size readable. OCR complements the screenshot, it does not replace it.

## 8c. External review — accepted revisions (2026-07-08)

An external review (conducted against a stale `D:\prj` checkout on a different branch) raised
reliability gaps. Verified against **this** worktree; accepted items below. Two review claims
were stale-tree artifacts: the firmware is *already* the 2-interface no-Report-ID split
(`feature/split-hid-interfaces`), and `keepAlive` *does* exist here (committed `d4acf75`).

### Reliability blockers (must fix before exposing injection)
- **RV1 — Firmware HID FIFO.** Replace the single overwriteable `s_pending_*` slot
  (usb_hs_device.c) with an **ordered, bounded, non-coalescing** per-type FIFO. Boot reports
  are state, not events: a key-down/key-up pair or accumulated relative deltas must not
  collapse. On overflow: signal failure upstream, don't silently drop.
- **RV2 — Truthful delivery + host drop-policy.** `SerialStreamer::publish*` is fire-and-forget
  and the bounded (1024) queue currently drops **keyboard before mouse**
  (trimQueuesLocked, mic→kbd→mouse). Fix drop order (never sacrifice input under load) or add
  backpressure/a completion fence. `ok` means **queued | serial-written | bridge-accepted** —
  never "target executed" (no ACK channel exists; that's the LED back-channel, §8a R4, v2).
- **RV3 — Input ownership + fail-safe release.** Physical and injected reports each carry only
  their own half of the boot-report state and would overwrite each other; `--release-all` could
  release a key the user physically holds. v1: **leased exclusive automation session** — disables
  local capture, has a TTL, and force-releases all keys/buttons on expiry, disconnect, shutdown,
  and serial reconnect. v2: a proper `InputArbiter` merging both sources (supersedes §6).

### IPC correctness (Win32)
- **RV4 — Pipe security.** Do NOT rely on the default DACL (it is not same-user-only). Build an
  explicit DACL with the current-user SID (+ SYSTEM) and set `PIPE_REJECT_REMOTE_CLIENTS`.
  **Correction (from the IPC code review):** `FILE_FLAG_FIRST_PIPE_INSTANCE` *does* matter and
  IS the squat defence — an earlier note here (and §3) had this backwards. A named pipe's
  security descriptor is bound by the *first* creator; a later `CreateNamedPipe` on an existing
  name without the flag silently *attaches* under whatever SD the first creator set. So a
  squatter who pre-creates the name governs access and our DACL is ignored. Creating the first
  instance WITH `FILE_FLAG_FIRST_PIPE_INSTANCE` makes an already-owned name fail, so we detect
  the collision and refuse to start instead of serving under a foreign DACL. Implemented in
  `IpcServer::start()`.
- **RV5 — Framing & cancellation.** Message mode still returns `ERROR_MORE_DATA` when the read
  buffer is smaller than the message (loop or reject on cumulative size); the **client** handle
  starts in byte-read mode → `SetNamedPipeHandleState(PIPE_READMODE_MESSAGE)`. Use overlapped
  I/O + a stop event + `CancelIoEx` + separate connect/write/read deadlines so shutdown can't
  hang and one idle client can't monopolize the instance.
- **RV6 — Thread-safe state access.** The IPC thread must not read `Application::settings()`
  references or overlay/app state directly. Parse on the IPC thread, then **marshal** reads and
  mutations through a main-thread command queue; publish an immutable `StateSnapshot` for cheap
  reads. Make settings writes **atomic** (temp file + replace) and return whether persistence
  actually succeeded (Settings.cpp currently truncates and returns void).

### Protocol — observe/act semantics for closed-loop automation
- **RV7** — every request/response carries `protocolVersion`; mismatch is rejected **before**
  side effects. Replace `id:1` with a globally unique `requestId`. On a connection lost after a
  click/type may have executed, return `OUTCOME_UNKNOWN` (or dedup by requestId).
- **RV8** — state/image responses include `frameId`, `captureGeneration`, host receive time;
  add `get-image --min-frame-id N` / `--wait-new` so an agent can *prove* the screenshot is
  newer than its action. (Generalizes §8a R2.)

### Firmware process
- **RV9** — pin the exact firmware baseline; add **descriptor snapshot + enumeration tests**
  to the plan; test SINA / Windows / macOS independently. Absolute mouse is a **manually
  configured** setting, not a detected capability: expose `absoluteMouseConfigured` +
  `verified:false` until a real handshake exists.

### Secondary (accepted)
- **stdout = exactly one JSON object for EVERY outcome**, including local arg/usage/connection
  errors; add `--human` for text. (Revises §7.)
- Instance name: explicit setting, else sanitized dir basename + stable path hash; **include the
  Windows session ID** in the pipe name.
- `move-to` slam path: require `--allow-approximate`; reject while a button is held unless the
  request is an explicit drag.
- `--type`: reject unsupported Unicode with the failing char + index; document Caps Lock /
  dead-key / AltGr / IME limits.
- `get-image`: temp-file retention/cleanup (ring), record frame receipt time (already
  copy-under-lock-then-encode-outside-lock, §5.3).

### Deployment scope (important)
- **RV10 — local same-machine only.** Named pipes are reachable only by an agent running on the
  **same Windows host** as pckvm. A cloud/remote agent (Codex cloud, a remote Claude env) cannot
  reach the pipe. State this explicitly; if remote is ever needed it's a separate authenticated
  transport, not this IPC.

### Relationship to the `feature/ai` branch
`feature/ai` embeds Node/V8 + an OpenAI Computer-Use loop + web UI/WS **inside** pckvm.exe.
Decision: the **named pipe is the canonical automation API**; do not bake libnode + a model
provider + an unauthenticated web server into CaptureKVM's trusted core. Later, extract the
useful parts of `feature/ai` into an **optional external `pckvm-agent` sidecar** that also
speaks the pipe (web UI / WS streaming / turnkey loop):

```
pckvm.exe
  └─ named-pipe automation API
       ├─ pckvmctl      → Claude Code / Codex / scripts   (canonical)
       └─ pckvm-agent   → web UI / WS streaming / OpenAI loop   (optional sidecar)
```

Parity: CLI matches or exceeds `feature/ai` on **KVM control** (and is stronger on layout,
multi-instance, state, security, fault isolation). It intentionally omits the embedded agent
loop, web UI, in-viewer JS, and **live frame streaming** — only streaming is a genuine
capability gap (latency-sensitive interactive tasks); the rest is orchestration Claude Code
already provides.

## 8d. Revised v1 build order (supersedes §8 sequencing)

1. **Secure, cancellable IPC core**: overlapped pipe server w/ logon-SID DACL +
   `PIPE_REJECT_REMOTE_CLIENTS` + stop-event/`CancelIoEx`; main-thread command queue +
   `StateSnapshot`; `list`, `get-state`, `get-image` (frameId + `--wait-new`, region, temp ring).
2. **Truthful ordered delivery**: firmware per-type FIFO (RV1); host drop-policy/backpressure +
   honest `ok` semantics (RV2). — ✅ FIFO + backpressure built 2026-07-21 (§8f).
3. **Input arbiter / leased session** (RV3) + **atomic action batches**: `tap`, `type`,
   `click`, `wheel`, `move`, `drag` — drag/chords must be atomic, not multi-command.
4. **Closed-loop sync**: fresh-frame fences wired through inject→`get-image`.
5. **get-text (OCR)** — ✅ built 2026-07-21; high-leverage, no hardware (§8b "Built").
6. **Absolute mouse** — only after descriptor validation (RV9); expose `verified:false`.
7. **Later**: persistent holds, runtime config, approximate slam positioning; LED back-channel
   (§8a R4); `pckvm-agent` sidecar. (USB mass storage — decided NO, §8b.)

## 8f. Built: firmware FIFO + host pacing setting (2026-07-21)

The bridge kept **one** pending HID report per type; a burst that arrived faster than the USB
endpoint drained overwrote the slot, so only its last frame survived (RV1 — the "only H typed"
collapse). The host worked around it by pacing 8 ms between reports.

**Firmware** (`CaptureKVMBridge/main/usb_hs_device.c`): the single slots are now per-type
**FreeRTOS queues** (128 deep). The producer (UART task) enqueues each report in order; the
consumer (poll task) drains peek→send→pop, so a busy endpoint leaves a report queued rather than
dropping it. When the queue is momentarily full the producer blocks briefly (backpressure — safe
because the UART task outranks the poll task and the driver has a 32 KB RX buffer); a *sustained*
overflow drops the newest report and counts it, instead of silently collapsing the burst.

**Host** (`AppSettings::injectReportDelayMs`, default 8): the per-report pacing is now a
**per-instance setting** rather than a global constant, so a mixed fleet stays correct — a bridge
still on the old firmware keeps 8 ms; a FIFO-flashed bridge runs at 0. Applied through
`InputCaptureManager::setInjectReportDelayMs`.

**Verified live** (Mac bridge flashed, host at delay 0): a 37-char burst and a 114-char burst
(~228 reports, well past the 128-deep queue) both typed **exactly**, with zero drops — the
backpressure self-paced the over-length burst to USB drain rate. The old single-slot firmware
collapsed both.

**Both bridges flashed (2026-07-21) — and the pacing turns out to be target-dependent, not just
firmware-dependent.** The COM7 bridge drives a **SINA-virtualized VDI**, which samples the USB HID
endpoint far more slowly than a native host. At delay 0 the host outran that drain and dropped
characters part-way through a burst (the start typed, then it degraded); at delay 8 the identical
burst typed exactly. So `injectReportDelayMs` is genuinely **per-instance**: a FIFO bridge in
front of a fast native target (the Mac) runs at 0, but one in front of SINA still needs ~8 ms. The
FIFO helps everywhere, but it cannot remove the target's own endpoint-drain limit — it only stops
the bridge from *adding* loss on top of it. (Reaching the COM7 bridge at all first required the
"pin each instance to its own bridge port" fix — see that commit — since the streamer had been
auto-detecting the first bridge and never trying COM7.)

Still open (RV2's honest-`ok` half): the drop counter is logged on the bridge but not yet reported
back to the host; a bridge→host status channel is future work, as is verified/chunked typing for
inputs long enough to outrun the UART buffer.

## 8e. Human-in-the-loop: sessions, pause/resume, handoff (2026-07-08)

Driving a shared physical machine (esp. SINA) needs first-class human handoff — for physical
actions the agent can't do, for everything the agent is forbidden to do (passwords, CAPTCHAs,
2FA, consent), and as a safety brake. Built on the RV3 lease; **host-side only** (no firmware
change — the bridge just receives fewer reports while paused). Reuses existing pckvm machinery:
the ImGui overlay, the Ctrl+Alt+M hotkey/chord system, and the capture-suspend mechanism
(`setMenuOpen` / `relativeCaptureSuspended_`).

### Session state machine (extends RV3)
```
IDLE ──acquire──▶ AGENT_ACTIVE ──pause / request-human──▶ PAUSED_FOR_HUMAN
  ▲                   │  ▲                                     │
  └──── release ──────┘  └───────────── resume ───────────────┘
```
- **IDLE**: human owns input, local hooks live, no injection.
- **AGENT_ACTIVE**: agent holds lease, local capture suspended, agent injects.
- **PAUSED_FOR_HUMAN**: agent yielded — local hooks **re-enabled** for the human, injection
  blocked, **lease preserved** (nothing else grabs it), agent blocked waiting.

### `request-human` — the "user must do this themselves" primitive
```
pckvmctl request-human --wait --message "Insert smartcard + enter SINA PIN, then Resume"
```
1. → PAUSED_FOR_HUMAN; all injected keys/buttons **force-released**.
2. Local hooks re-enabled so the human can drive the target directly.
3. pckvm **overlay** shows the message + [Resume]/[Abort]; window is foregrounded/flashed.
4. CLI **blocks** → `{resumed:true}` | `{aborted:true}` | `{timedout:true}`.
5. On resume the agent MUST re-screenshot (stale-frame guard below).

This is *how* the agent honors the safety rules (no password/CAPTCHA/2FA entry): a forbidden
field is a `request-human`, not a failure.

### Human-initiated pause — always available, even mid-injection
A dedicated **host-side hotkey** (chord, like Ctrl+Alt+M) snaps the session to PAUSED_FOR_HUMAN.
It works even while the agent is injecting because pckvm's keyboard hook runs on the **host** and
intercepts the chord before it could reach the target — independent of the target-injection
channel. Emergency brake; second press / overlay [Resume] hands back.

### Fail-safe guarantees
- Every exit from AGENT_ACTIVE force-releases all held keys/buttons (no stuck modifiers) — same
  guarantee as RV3 expiry/disconnect/shutdown.
- **Resume forces a fresh frame**: ownership change bumps `captureGeneration` (RV8), so any
  `get-image` older than the resume is rejected — the agent can't act on the human's now-stale
  pre-break view.
- **Pause-aware TTL**: lease TTL held while paused (walked-away human keeps the session), but a
  separate configurable **max-pause timeout** aborts cleanly so a forgotten session can't pin
  the machine.

### Commands
```
session acquire [--ttl 300] [--purpose "..."]   # → AGENT_ACTIVE
session pause [--reason "..."]                   # agent yields
session resume                                   # agent side (human uses overlay/hotkey)
session status                                   # state, holder, purpose, held inputs, ttl
session release                                  # → IDLE, fail-safe release
request-human --wait --message "..."             # pause + surface message + block for human
```

### Build placement
Folds into §8d step 3 (input arbiter / leased session) — the state machine, `request-human`,
overlay banner+buttons, and the host-side pause hotkey ship together with the lease, since
fail-safe release and ownership are the same mechanism.

## 9. Sources consulted

- [Claude vision docs — formats, 1568 px / 1.15 MP guidance, token formula](https://platform.claude.com/docs/en/build-with-claude/vision)
- [Claude Code image handling — file paths are the native input](https://devtools.shingoirie.com/blog/en/claude-code-screenshot-ui-workflow/), [felloai.com overview](https://felloai.com/claude-code-images/)
- [Named pipe modes — PIPE_READMODE_MESSAGE semantics (Microsoft Learn)](https://learn.microsoft.com/en-us/windows/win32/ipc/named-pipe-type-read-and-wait-modes)
- [Named pipe client flow (Microsoft Learn)](https://learn.microsoft.com/en-us/windows/win32/ipc/named-pipe-client)
- [Offensive Windows IPC — named pipe security model](https://csandker.io/2021/01/10/Offensive-Windows-IPC-1-NamedPipes.html)
- [Pipes vs sockets trade-offs (Baeldung)](https://www.baeldung.com/cs/pipes-vs-sockets)
- [nlohmann/json — single header integration](https://json.nlohmann.me/integration/)
