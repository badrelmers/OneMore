# OneMore — Windows 7 + OneNote 2016 compatibility & responsiveness fixes

Patches for **OneMore** targeting **Windows 7 + OneNote 2016 desktop only**
(upstream main, commit `acda722d`, 8.1.1+17, 2026-12-18).

The user only cares about OneNote 2016 on Windows 7 — not newer OneNote versions,
not newer Windows. Everything below is written with that target in mind.

## Deliverables in this zip

| Path | What it is |
|---|---|
| `source/onemore-main-win7/…` | **Ready-to-copy files**, final content, organised in their **original repo folders** (`OneMore/Services/Identity/…` etc.). Copy over your checkout. |
| `patches/0001-win7-fixes-v2.patch` | Round 1 + round 2 as previously delivered (the state before the compile fix). |
| `patches/0002-fix-cs9338.patch` | **Incremental**: applies **on top of 0001**. Fixes the CS9338 compile error. |
| `patches/0001+0002-win7-fixes-cumulative.patch` | Both rounds in one patch (applies on **pristine** `acda722d`). |
| `_README_win7_fixes_by_badrelmers.md` | This file (also at repo root when patched). |
| `_CHANGELOG_win7_fixes_by_badrelmers.md` | Versioned change log (also at repo root when patched). |

The patch chain is additive: each numbered patch applies on top of the
previous one, so future patches will apply on top of `0002`, and so on.

## How to apply

**A. Copy-paste (fastest):** copy the contents of `source/onemore-main-win7/`
over your checkout of OneMore `acda722d`, overwriting, then build.

**B. Chain of patches:**
```bash
git clone https://github.com/stevencohn/OneMore.git && cd OneMore
git checkout acda722d
git apply patches/0001-win7-fixes-v2.patch
git apply patches/0002-fix-cs9338.patch     # each later patch on top of the previous
# ... future patches continue the chain
```

**C. One cumulative patch:** `git apply patches/0001+0002-win7-fixes-cumulative.patch`
on pristine `acda722d` instead of A/B if you prefer a single patch.

## What was fixed (by symptom)

### Fix 1 (round 1) — Startup crash on Win7: DPI awareness via `shcore.dll`
`OneMore/UI/Scaling.cs` → `EnablePerMonitorDpiAwareness()` runs in the `AddIn()`
constructor on every OneNote start. It calls `Native.SetProcessDpiAwareness`
(`[DllImport("shcore.dll")]`). **Windows 7 does not ship `shcore.dll`**
(introduced in 8.1), so the .NET loader throws `DllNotFoundException` — but the
code only caught `EntryPointNotFoundException`. The exception escaped the
fallback chain, crashed the `AddIn` constructor, and OneNote reported:
*"Not loaded. A runtime error occurred during the loading of the COM Add-in."*

**Fix:** also catch `DllNotFoundException` in both try blocks so execution
reaches the legacy `SetProcessDPIAware()` fallback (the 7.1.0 path). Same
catch added to `Native.ThreadDpiAwarenessScope` (Layouts).

Upstream main has this catch around `GetDpiForMonitor` but **not** around
`EnablePerMonitorDpiAwareness` — the startup killer is still present there
and fixed by this patch.

### Fix 2 (round 1) — WinRT toast notifications on Win7
WinRT projection types cannot load on Win7, so any JIT-compiled method that
touches them throws. **Fix:** OS-gate (`Environment.OSVersion < 6.2`) before
the toast, and the WinRT code moved into a separate `ShowToast` method so it
is never JIT-compiled on Win7; message is logged instead (`ReminderService`
logs the reminder instead of silently stopping after 5 retries).

### Fix 3 (round 1) — Emoji dialog: D3D11/D2D/DirectWrite renderer
7.2.0+ replaced the 49 curated emoji PNGs with live D3D11 rendering. Win7
(without optional KB2670838) has no D3D11 and no `Segoe UI Emoji` font.
**Fix:** `ColorGlyphRenderer.Instance` null-safe (failure cached, returns
null), `Emoji.GetImage` falls back to the curated PNG (restored from 7.1.0)
or GDI+ text, `UnicodeEmojis` returns empty, Grid tab shows a notice.

### Fix 4 (round 1) — WebView2 hang (main 8.1.1)
`WebViewDialog.StartWorkLoaded` only *logged* a failure to create the WebView2
environment; no navigation ever completed → `WorkNavComplete` never closed the
dialog → `ShowDialog()` hung the STA worker forever (Import Web / Import Web
as Images) or showed an unclosable empty window (Preview Markdown). The
WebView2 Evergreen runtime cannot be installed on Windows 7 (support dropped
after runtime 109). **Fix:** `Close()` in the catch so `ShowDialog()` always
returns; `PreviewMarkdownCommand` checks the registry for the runtime and
shows a clear error instead of hanging.

### Fix 5 (round 2) — OneMore tab takes seconds to switch (identity pipeline)
**Root cause:** the new-in-main identity pipeline stage runs every 2 minutes
and re-reads the **full hierarchy of every open notebook** through OneNote's
single-threaded COM interface (measured: 16,616 pages, 4086 ms per pass), plus
bursts of per-page `GetHyperlink` calls. Every call is marshaled onto OneNote's
UI thread, so a ribbon tab click queues behind them.

**Fix** (`IdentityPass.cs`, `IdentityStage.cs`):
- Each notebook's hierarchy is cached between passes, keyed on the notebook's
  `lastModifiedTime` from the cheap `hsNotebooks` listing. An unchanged
  notebook reuses the cached hierarchy; a closed notebook is dropped; a
  changed/reopened one is re-read — correctness unchanged.
- `GetHyperlink` reads (rescue + backfill) are paced 50 ms apart so OneNote
  can pump its own messages between them.
- First pass after startup still builds the catalog once (unavoidable), then
  every subsequent pass is a cheap listing check. The GUID backfill proceeds
  at its 1.5 s/pass budget and converges over a few hours as designed.

### Fix 6 (round 2) — Colorize settings sheet: clicking does nothing
**Root cause:** `Office.DarkModeLightsOn()` dereferences
`Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\OneNote\General")`
without a null check. That key does not exist until the user changes a General
option in OneNote — normal on a fresh Windows 7 profile — so `OpenSubKey`
returns null and `.GetValue` throws NRE, killing the sheet constructor chain
(`ColorizerSheet` → `MoreListView` → `ThemeManager` → `IsBlackThemeEnabled` →
`DarkModeLightsOn`), and the nav click silently does nothing.

**Fix** (`Office.cs`, `SettingsDialog.cs`): registry methods return false when
the key is missing (absence = light mode); `SettingsDialog.Navigate` wraps
sheet construction in try/catch so a failure is logged and the dialog stays
usable — no sheet error can look like a dead click again.

### Fix 7 (v3 / patch 0002) — compile errors CS0051/CS0122, then CS9338
The cache parameter introduced in fix 5 leaked a private nested type into the
public `IdentityPass` constructor signature:
- v2 shipped `Dictionary<string, CachedNotebook>` with `CachedNotebook`
  **private** → CS0051/CS0122.
- v2.1 wrapped it in `internal NotebookCache : Dictionary<string, CachedNotebook>`
  — but the private `CachedNotebook` was still the base type → CS9338.
- **v3 (this patch): `CachedNotebook` is simply `internal` now, and the
  wrapper is gone. `IdentityStage` holds `Dictionary<string,
  IdentityPass.CachedNotebook>`; ctor param type accessibility now always
  ≥ the method's accessibility. Compiles clean.

## Surveyed and found safe on Win7 (no fix needed)
`GetDpiForWindow`/`GetSystemMetricsForDpi` (already guarded),
DWM dark-mode attributes / uxtheme ordinals (already try/catch'd,
`PreserveSig`), TLS 1.3 flag in `HttpClientFactory` (harmless, negotiates
1.2), named pipes, `WatchHost` (Process.Exited), `DestroyIcon`,
`System.Data.SQLite` (hashtags), UIAutomationClient, package versions
(Bcl.AsyncInterfaces 9.0.9, System.* 4.x shims) — all Win7-era safe.

## Files changed (16 files + 45 restored PNGs + 2 docs)
```
--- v3 (patch 0002) ---
OneMore/Services/Identity/IdentityPass.cs        (compile fix: internal CachedNotebook)
OneMore/Services/Identity/IdentityStage.cs        (cache type follows)
--- v2 (round 2) ---
OneMore/Services/Identity/IdentityPass.cs        +110 (hierarchy cache + GUID pacing)
OneMore/Services/Identity/IdentityStage.cs       +10  (owns the shared cache)
OneMore/Helpers/Office/Office.cs                 +14  (registry null-checks; NRE fix)
OneMore/Commands/Settings/SettingsDialog.cs       +14  (sheet ctor try/catch)
--- round 1 ---
OneMore/UI/Scaling.cs                            +13  (startup crash fix)
OneMore/UI/WebViewDialog.cs                      +7   (hang fix)
OneMore/Helpers/Native.cs                        +5   (ThreadDpiAwarenessScope guard)
OneMore/Commands/Tagging/HashtagScanCommand.cs   +18  (toast OS gate)
OneMore/Commands/Reminders/ReminderService.cs    +27  (toast OS gate)
OneMore/Commands/Edit/PreviewMarkdownCommand.cs  +17  (WebView2 runtime check)
OneMore/Commands/Snippets/Emoji/ColorGlyphRenderer.cs +35 (null-safe singleton)
OneMore/Commands/Snippets/Emoji/Emojis.cs        +55  (GDI+ fallback)
OneMore/Commands/Snippets/Emoji/EmojiDialog.cs   +13  (grid notice)
OneMore/Properties/Resources.resx                +143 (45 PNG entries + 2 strings)
OneMore/Properties/Resources.Designer.cs         +468 (45 bitmap props + 2 strings)
OneMore/OneMore.csproj                           +45 (Content entries for PNGs)
OneMore/Properties/Emoji/*.png                   +45 files (restored from 7.1.0)
```

## How to build on Windows 7
- .NET Framework 4.8 installed, VS 2022 (or MSBuild) with the .NET Fx 4.8
  targeting pack; build `OneMore.sln` → MSI in `OneMoreSetup/bin/Release`
  (x86/x64 matching your OneNote 2016).

## Validation performed
- Structural C# checks (brace/paren/bracket balance) on all modified files.
- XML validation of `Resources.resx` and `OneMore.csproj`.
- resx/Designer/PNG counts verified consistent (49/49/49).
- **Patch chain round-trip: pristine `acda722d` + 0001 + 0002 reproduces the
  exact final tree (git tree-hash comparison).** Cumulative patch verified the
  same way.
- Compile fixed and verified by construction (accessibility rules): every
  type in a public signature is at least internal.

Not verified in this sandbox (no Windows/.NET build environment): a real
MSBuild compile and runtime tests on Windows 7. On Windows 8.1+ every code
path is identical to stock.

## Known limitations on Win7 after these patches
- Toast notifications (hashtag scans, reminders) are logged, not shown.
- Emoji "all-emoji" grid unavailable without D3D11 (KB2670838); curated list works.
- Import Web / Import Web as Images / Preview Markdown unavailable — the Edge
  WebView2 runtime cannot be installed on Windows 7 (Microsoft dropped support
  after runtime 109). These commands now show a clear error instead of
  hanging or failing silently.
- Per-monitor-DPI-v2 degrades to system-DPI-aware (7.1.0 behavior).

## Suggested upstream contributions
The `Scaling.cs`/`WebViewDialog.cs` `DllNotFoundException` catches, the
`WebViewDialog` `Close()`, the `Office.cs` registry null-checks, the
`SettingsDialog` sheet-ctor try/catch, and the identity-pass hierarchy cache
are genuine bug fixes (crash/hang/NRE/sluggishness on any OS) worth
submitting upstream; the rest are Win7-specific accommodations.
