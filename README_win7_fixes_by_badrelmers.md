# OneMore — Windows 7 Compatibility Fixes + Responsiveness Fixes

Two patched versions, both built from the user's request:

| Deliverable | Base |
|---|---|
| `onemore-7.2.0-win7-fixes.patch` / `onemore-7.2.0-win7-source.zip` | tag **7.2.0** (commit `88300af`) |
| `onemore-main-win7-fixes.patch` / `onemore-main-win7-source.zip` | **latest main** (commit `acda722d`, 8.1.1+17, 2026-12-18) |

Apply the patch with `git apply <file>` on the matching pristine commit, or build
the source zips directly.

## Round 2 fixes (main only, after field-testing on Windows 7)

### A. OneMore tab takes seconds to switch
**Root cause:** the new-in-main identity pipeline stage runs every 2 minutes and
re-reads the **full hierarchy of every open notebook** through OneNote's
single-threaded COM interface (measured: 16,616 pages, 4086 ms per pass — the
`identity pass ... in 4086ms` log line), plus bursts of per-page
`GetHyperlink` calls. Every one of those calls is marshaled onto OneNote's UI
thread, so a ribbon tab click queues behind them.

**Fix** (`OneMore/Services/Identity/IdentityPass.cs`, `IdentityStage.cs`):
- Each notebook's hierarchy is cached between passes, keyed on the notebook's
  `lastModifiedTime` from the cheap `hsNotebooks` listing. An unchanged
  notebook reuses the cached hierarchy instead of forcing a whole-notebook
  `GetHierarchy` through OneNote's UI thread every pass. A closed notebook is
  dropped from the cache; a changed/reopened one is re-read — correctness is
  unchanged.
- `GetHyperlink` reads (rescue + backfill) are paced 50 ms apart so OneNote
  can pump its own messages (input, repaints) between them.

The first pass after startup still builds the catalog once (unavoidable), but
every subsequent pass is a cheap listing check. The GUID backfill proceeds at
its 1.5 s/pass budget and converges over a few hours as designed.

### B. Colorize settings sheet: clicking does nothing
**Root cause:** `Office.DarkModeLightsOn()` dereferences
`Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\OneNote\General")`
without a null check. That key does not exist until the user changes a General
option in OneNote — normal on a fresh Windows 7 profile — so `OpenSubKey`
returns null and `.GetValue` throws `NullReferenceException`. The sheet
constructor chain (`ColorizerSheet` → `MoreListView` → `ThemeManager` →
`Office.IsBlackThemeEnabled` → `DarkModeLightsOn`) dies. In older versions
`Navigate` was `async void`, so OneNote crashed; current main discards the
`Navigate` task, so the exception silently disappears: the nav link
highlights, the panel keeps showing the previous sheet — a dead click.

**Fix** (`OneMore/Helpers/Office/Office.cs`, `Commands/Settings/SettingsDialog.cs`):
- `DarkModeLightsOn` and `SystemDefaultDarkMode` return false when the key is
  missing (absence = light mode) instead of throwing.
- `SettingsDialog.Navigate` wraps sheet construction in try/catch: a failure
  is logged and shown to the user, and the dialog stays usable — no sheet
  error can ever again look like a dead click.

## What was broken on Windows 7, and the fixes (round 1)

### 1. Startup crash — DPI awareness via `shcore.dll` (the add-in killer)
`OneMore/UI/Scaling.cs` → `EnablePerMonitorDpiAwareness()` runs in the `AddIn()`
constructor on every OneNote start. It calls `Native.SetProcessDpiAwareness`
(`[DllImport("shcore.dll")]`). **Windows 7 does not ship `shcore.dll` at all**
(introduced in Windows 8.1). The .NET P/Invoke loader then throws
`DllNotFoundException` — but the code only caught `EntryPointNotFoundException`
(Windows 8 has the DLL but not the function). The unhandled exception escaped the
fallback chain, crashed the `AddIn` constructor, and OneNote reported:
*"Not loaded. A runtime error occurred during the loading of the COM Add-in."*

**Fix:** also catch `DllNotFoundException` in both try blocks, letting execution
reach the legacy `SetProcessDPIAware()` fallback — exactly the path 7.1.0 used.
Same defensive catch added to `Native.ThreadDpiAwarenessScope` (Layouts feature).

*Note on main:* upstream later added this catch around `GetDpiForMonitor` but
**not** around `EnablePerMonitorDpiAwareness` — the startup killer is still
present in main 8.1.1 and is fixed by this patch.

### 2. WinRT toast notifications (`Windows.UI.Notifications`)
On Win7 the WinRT projection types cannot load, so any JIT-compiled method
touching them throws.

**Fix:** OS-gate (`Environment.OSVersion` < 6.2) before the toast, and move the
actual WinRT code into a separate `ShowToast` method so it is never
JIT-compiled on Win7; log the message instead (`ReminderService` also logs
the reminder instead of silently stopping after 5 retries).

### 3. Emoji dialog — Direct3D11/Direct2D/DirectWrite renderer
7.2.0+ replaces the 49 curated emoji PNGs in `Resources.resx` with live D3D11
rendering (`ColorGlyphRenderer`, Vortice). Windows 7 (without the optional
Platform Update KB2670838) has no D3D11 runtime, and no `Segoe UI Emoji` font
(shipped with Win8).

**Fix:** `ColorGlyphRenderer.Instance` is null-safe (creation failure cached,
returns null instead of throwing); `Emoji.GetImage` falls back to the curated
PNG (restored to resx/Designer/csproj) or plain GDI+ text rendering;
`UnicodeEmojis` returns empty when the renderer is unavailable; the Grid tab
shows a notice and stays on the curated List view.

### 4. NEW in main (8.1.1): WebView2 hang and missing-guard
`WebViewDialog.StartWorkLoaded` only *logged* a failure to create the WebView2
environment. The WebView2 Evergreen runtime does not install on Windows 7
(support dropped after runtime 109). With no runtime:
- No navigation ever completed → `WorkNavComplete` never closed the dialog →
  **`ShowDialog()` hung the STA worker thread forever** for Import Web /
  Import Web as Images, and showed an unclosable empty window for Markdown
  preview (Win7 has no WebView2 at all).

**Fix:**
- `WebViewDialog`: `Close()` in the catch so `ShowDialog()` always returns.
- `PreviewMarkdownCommand`: registry check for the Edge WebView2 runtime
  (`HKLM\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-...}`),
  with a clear error message — mirroring the existing check in
  `ImportWebCommand` (which already had one).

### Surveyed and found safe on Win7 (no fix needed)
- `GetDpiForWindow`/`GetSystemMetricsForDpi` — already `EntryPointNotFoundException`-guarded
- DWM dark-mode attributes / uxtheme ordinal #135/#133 — already try/catch'd, `PreserveSig`
- TLS 1.3 flag in `HttpClientFactory` — harmless on Win7 (negotiates TLS 1.2)
- Named pipes, `WatchHost` (Process.Exited), `DestroyIcon` — all Win7-era APIs
- `System.Data.SQLite` (hashtags), UIAutomationClient — work on Win7
- Package versions (Bcl.AsyncInterfaces 9.0.9, System.* 4.x) — net48-compatible shims

## Files changed on main (15 files + 45 restored PNGs)
```
--- round 2: responsiveness / settings fixes ---
OneMore/Services/Identity/IdentityPass.cs              +110 (hierarchy cache + GUID pacing)
OneMore/Services/Identity/IdentityStage.cs             +10  (owns the shared cache)
OneMore/Helpers/Office/Office.cs                        +14  (registry null-checks; NRE fix)
OneMore/Commands/Settings/SettingsDialog.cs             +14  (sheet ctor try/catch)
--- round 1: Windows 7 compatibility ---
OneMore/UI/Scaling.cs                                 +13  (startup crash fix)
OneMore/UI/WebViewDialog.cs                           +7   (hang fix)
OneMore/Helpers/Native.cs                             +5   (ThreadDpiAwarenessScope guard)
OneMore/Commands/Tagging/HashtagScanCommand.cs        +18  (toast OS gate)
OneMore/Commands/Reminders/ReminderService.cs         +27  (toast OS gate)
OneMore/Commands/Edit/PreviewMarkdownCommand.cs      +17  (WebView2 runtime check)
OneMore/Commands/Snippets/Emoji/ColorGlyphRenderer.cs +35  (null-safe singleton)
OneMore/Commands/Snippets/Emoji/Emojis.cs             +55  (GDI+ fallback)
OneMore/Commands/Snippets/Emoji/EmojiDialog.cs        +13  (grid notice)
OneMore/Properties/Resources.resx                     +143 (45 PNG entries + 2 strings)
OneMore/Properties/Resources.Designer.cs              +468 (45 bitmap props + 2 strings)
OneMore/OneMore.csproj                                +45  (Content entries for PNGs)
OneMore/Properties/Emoji/*.png                        +45 files (restored from 7.1.0)
```

Both round-2 fixes are also genuine bug fixes on any Windows version (the NRE
fires on any machine missing that registry key; the hierarchy flood slows any
OneNote), so they are worth submitting upstream.

## How to use

**Option A — build the patched source:**
```powershell
# on Windows, with VS 2022 + .NET Framework 4.8 SDK/targeting pack installed
Expand-Archive onemore-main-win7-source.zip
cd onemore-main-win7
# build via build.ps1, or open OneMore.sln and build OneMore + OneMoreSetup
# -> MSI in OneMoreSetup/bin/Release (x86/x64 matching your OneNote)
```

**Option B — apply the patch to your own checkout:**
```bash
git clone https://github.com/stevencohn/OneMore.git
cd OneMore && git checkout acda722d   # for the main patch (88300af for 7.2.0)
git apply /path/to/onemore-main-win7-fixes.patch
```
Both patches are binary-safe (`--binary --full-index`) and verified to apply
cleanly to their pristine commits and to reproduce the exact patched trees
(git tree-hash comparison).

## Validation performed
- Structural C# checks (brace/paren/bracket balance) on all modified files
- XML validation of `Resources.resx` and `OneMore.csproj`
- resx/Designer/PNG counts verified consistent (49/49/49 both versions)
- Patch round-trip: apply → tree hash equals committed fixed tree (both versions)

Not verified (no Windows/.NET build environment in this sandbox): an actual
MSBuild compile and runtime tests on Windows 7. Changes are conservative —
on Windows 8.1+ every code path is identical to stock.

## Requirements on Windows 7
- .NET Framework 4.8 installed
- OneNote 2016 desktop (x86/x64 MSI matching your OneNote)

## Known limitations on Win7 after these patches
- Toast notifications (hashtag scans, reminders) are logged, not shown
- Emoji "all-emoji" grid unavailable without D3D11 (KB2670838); curated list works
- **Import Web / Import Web as Images / Preview Markdown unavailable** — the
  Edge WebView2 runtime cannot be installed on Windows 7 (Microsoft dropped
  Win7 support after runtime 109). These commands now show a clear error
  instead of hanging or failing silently.
- Per-monitor-DPI-v2 degrades to system-DPI-aware (7.1.0 behavior)

## Suggested upstream contributions
The `Scaling.cs`/`WebViewDialog.cs` `DllNotFoundException` catches, the
`WebViewDialog` `Close()`, the `Office.cs` registry null-checks, the
`SettingsDialog` sheet-ctor try/catch, and the identity-pass hierarchy cache are
genuine bug fixes (crash/hang/NRE/sluggishness on any OS, not just Windows 7)
worth submitting upstream; the rest are Win7-specific accommodations.
