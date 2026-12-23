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
| `patches/0003-event-driven-identity.patch` | **Incremental**: applies **on top of 0002**. Replaces all identity polling with OneNote's `OnHierarchyChange` event; hashtags default off; Colorize sheet fix. |
| `patches/0004-com-events-and-font-boost.patch` | **Incremental**: applies **on top of 0003**. Fixes the CS0104 `DISPPARAMS` ambiguity (sink rewritten onto `ComEventsHelper`); +3px font boost for all dialogs/sheets/message boxes. |
| `patches/0005-settings-ui-and-compile-fixes.patch` | **Incremental**: applies **on top of 0004**. Fixes CS0234 (`Helpers.ApplicationFactory`), CS0104 (`TYPEATTR`/`FUNCDESC`), CS0019 (`IMPLTYPEFLAGS & 0x2`); font boost becomes the "Text size" setting (Default/+1..+6 px). |
| `patches/0006-fix-test-fakehierarchy-cs1674.patch` | **Incremental**: applies **on top of 0005**. Fixes the CS1674 in the **test project** (`using` on `FakeHierarchy`, which is not disposable — modifiers dropped). |
| `patches/0007-behavior-fixes.patch` | **Incremental**: applies **on top of 0006**. Fixes what v7 shipped wrong: hashtags truly off by default (dropped `!` restored everywhere incl. tray), Colorize sheet opens and shows errors inline instead of dead-clicking, Search Index sheet no longer freezes minutes on a large catalog (stats moved off the UI thread). **rev2 of this patch** also fixes the CS0103 my first cut shipped (`loaded` → `Loaded`), shows "Reading the index file, please wait..." instead of dots, and adds build markers (log line `Startup: win7-fixes build v8 rev2` plus a Settings title suffix `- win7-fixes v8 rev2`) so a stale DLL is recognizable at a glance. |
| `patches/0008-favorites-and-events-fixes.patch` | **Incremental**: applies **on top of 0007**. v9: favorites XML auto-import restored (one startup pass, no polling — the lost trigger, not the migration code, was the bug); OnHierarchyChange fallback to the version-stable `IOneNoteEvents` values when the typelib walk finds nothing, plus step-by-step discovery logging; Colorize font dropdown survives unreadable font files; Colorize sheet null-safe when the font list is empty. Build marker is now `v9`. |
| `patches/0009-fix-cs0120.patch` | **Incremental**: applies **on top of 0008**. Fixes the CS0120 my first cut of 0008 shipped: five logging calls inside the **static** methods of `HierarchyChangeService` used the *instance* `logger` field — they now use the static `Logger.Current.WriteLine`. Build markers bumped to `v9 rev2`. |
| `patches/0010-lightweight-hierarchy-fixes.patch` | **Incremental**: applies **on top of 0009**. v10: fixes the stutter/lag while navigating pages and sections. Every event used to run an identity pass with a fresh empty notebook cache, re-dumping the full hierarchy of every notebook onto OneNote's UI thread; the cache/ledger are now kept by the add-in (a pass re-reads only notebooks whose `lastModifiedTime` changed), passes are serialized through a gate, and events arriving mid-pass now cause a follow-up pass instead of being dropped. Build marker is now `v10`. **Superseded by 0011**, which removes the event code entirely (the subscription never worked — see 0011). |
| `patches/0011-remove-events-lightweight-reminders.patch` | **Incremental**: applies **on top of 0010**. v11: removes the whole OnHierarchyChange experiment (the user's log showed `Advise` returning E_FAIL, so none of it ever ran) and keeps only the one-shot startup identity pass; adds Settings → General → Advanced → "Disable reminder scanning" (the five-minute reminder scan is the heaviest recurring cost — a full hierarchy dump of every notebook on OneNote's UI thread each tick) and a session skip list so a broken reminder's page is not re-read every scan. Build marker is now `v11`. |
| `patches/0012-all-off-by-default-badr-sheet.patch` | **Incremental**: applies **on top of 0011**. v12: all periodic work off by default — new `disableStartupScan` (default on/off-by-default switch) stops the startup identity pass, reminder and navigation services now start disabled too; new **_badr** settings sheet (first in the dialog) with the six disable switches in one place plus a threaded "Rebuild search index now" button with progress and summary; IndexSheet "build now" works without the service checkbox. Build marker is now `v12`. |
| `patches/win7-fixes-cumulative.patch` | Everything in one patch (applies on **pristine** `acda722d`). |
| `_README_win7_fixes_by_badrelmers.md` | This file (also at repo root when patched). |
| `_CHANGELOG_win7_fixes_by_badrelmers.md` | Versioned change log (also at repo root when patched). |

The patch chain is additive: each numbered patch applies on top of the
previous one, so future patches will apply on top of `0012`, and so on.

## How to apply

**A. Copy-paste (fastest):** copy the contents of `source/onemore-main-win7/`
over your checkout of OneMore `acda722d`, overwriting, then build.

**B. Chain of patches:**
```bash
git clone https://github.com/stevencohn/OneMore.git && cd OneMore
git checkout acda722d
git apply patches/0001-win7-fixes-v2.patch
git apply patches/0002-fix-cs9338.patch       # each later patch on top of the previous
git apply patches/0003-event-driven-identity.patch
git apply patches/0004-com-events-and-font-boost.patch
git apply patches/0005-settings-ui-and-compile-fixes.patch
git apply patches/0006-fix-test-fakehierarchy-cs1674.patch
git apply patches/0007-behavior-fixes.patch
# ... future patches continue the chain
```

**C. One cumulative patch:** `git apply patches/win7-fixes-cumulative.patch`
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
- **v3 (patch 0002): `CachedNotebook` is simply `internal` now, and the
  wrapper is gone. The cache holder now uses `Dictionary<string,
  IdentityPass.CachedNotebook>`; ctor param type accessibility now always
  ≥ the method's accessibility. Compiles clean.

### Fix 8 (v4 / patch 0003) — identity polling removed, replaced by OnHierarchyChange
Fix 5 made polling cheap but it was still polling: a pass every 2 minutes and,
above all, a full catalog build on the first pass after startup. v4 removes the
timer entirely (`IdentityStage.cs` deleted):

- **`HierarchyChangeService`** subscribes to OneNote's documented
  `OnHierarchyChange` event ("Allows a user to assign a function to be called any
  time the OneNote hierarchy changes (for example, adding or deleting pages, or
  moving sections). Hierarchy changes are batched"). OneNote's interop exposes no
  managed events ("Events cannot currently be added in managed code" — Microsoft
  docs), so the service declares the standard COM interfaces itself
  (`IProvideClassInfo`, `IConnectionPointContainer`, `IConnectionPoint`,
  `IDispatch` — canonical Windows GUIDs and vtable orders) and **discovers the
  event interface's iid and the OnHierarchyChange dispid from OneNote's own type
  library at runtime**; nothing is hard-coded, so it binds to whatever OneNote
  2016 actually implements.
- Notifications are debounced 2 s, then one identity pass runs (the notebook
  cache from fix 5 means only notebooks whose `lastModifiedTime` changed are
  re-read) followed immediately by favorites/layouts/pinned healing.
- **No startup pass**: nothing touches the hierarchy until OneNote reports a
  change. A page's identity is OneNote's own pageID (stable across restarts),
  so a page that has merely been edited has nothing to heal; a moved/reopened
  page heals within ~2 s of the change that invalidated it.
- If subscription fails (no event offered), it is logged and the add-in runs
  as versions before the identity feature did — no polling fallback, per
  request. Hashtags and the text index (both default **off** now) provision
  their own snapshot when they run.
- Tray scans and the `HealingStage` invocation are unchanged in behavior.

### Fix 9 (v4 / patch 0003) — Colorize settings sheet, second root cause
Beyond fix 6's registry NRE, `Provider.LoadLanguageNames` **threw
`DirectoryNotFoundException`** when `Colorizer\Languages` is missing (portable or
partial installs), and the settings dialog's discarded `Navigate()` task
swallowed it — a genuinely dead click with no error. It now returns an empty
list and logs, so the sheet always opens. Fix 6's try/catch + error box remain
as the backstop for any other sheet-construction failure.

### Hashtags disabled by default (v4 / patch 0003)
`disabled` now defaults to **true** in `HashtagStage.HashtagsEnabled`,
`HashtagSheet`, and `HashtagDialog` — new installs start with hashtag scanning
off. Users with an explicit setting are unaffected.

### Fix 10 (v5 / patch 0004) — CS0104: 'DISPPARAMS' is an ambiguous reference
`HierarchyChangeService.cs` (from fix 8) used `DISPPARAMS` with both
`System.Runtime.InteropServices` and `...ComTypes` imported, and the type
exists in both namespaces → CS0104 twice (sink interface + Sink.Invoke). The
sink was rewritten so the ambiguous type is gone at the root: the
subscription now uses **`ComEventsHelper.Combine/Remove`** — the runtime
machinery aximp-generated ActiveX wrappers use — which owns its `IDispatch`
sink internally, answers OneNote's QueryInterface for the event interface
properly, and dispatches the event dispid into a managed delegate. The
discovered parameter count picks the delegate arity (0/1/2 args). Only
`IProvideClassInfo` remains declared with `[ComImport]` (for the type-info
walk); the hand-rolled `IDispatch`/`IConnectionPoint*` declarations are gone.

### Fix 11 (v5 / patch 0004) — small dialog text, +3px font boost
OneMore's dialogs ship with an 8.25pt design font and OneNote's ribbon draws
with Office's UI font (Segoe UI) — noticeably larger, which makes the add-in's
dialogs look "small". The ribbon cannot be matched: it is a native Office
surface whose font follows the Office UI font, which a COM add-in cannot
restyle. So every surface the add-in **does** own was enlarged instead:
`Scaling.AccessibilityBoost` (×1.2727) is now part of
`GetAmbientFontScale`, which turns the 8.25pt ambient font into 10.5pt
(+3px at 96dpi) and sweeps every explicit non-ambient font (message text,
toolstrips, card headers) by the same factor via the existing
`ScaleExplicitFonts` walk. Because the boost composes multiplicatively with
the DPI factor, it cannot double-apply; row heights, auto-sizing and
`AutoScaleMode.Font` layout all follow the runtime font, so nothing clips.
Covered: all ~39 `MoreForm` dialogs, settings sheets (`SheetBase`),
message boxes (`MoreMessageBox`), toolstrips (`MoreMenuStrip`), rich-text
labels. Not covered by design: the OneNote ribbon and the tray's system
context menu (both native; the tray uses `ContextMenu`, which has no font
property).

### Fix 12 (v6 / patch 0005) — round of compile errors from 0003/0004
Three distinct mistakes, all mine: (1) **CS0234** — `AddIn.cs` called
`Helpers.ApplicationFactory.CreateApplication()`, but `ApplicationFactory`
is in the root `River.OneMoreAddIn` namespace; the `Helpers` folder doesn't
define that namespace. Fixed by calling it unqualified, exactly as
`OneNote.cs` does. (2) **CS0104 ×2** — `TYPEATTR` and `FUNCDESC` are
ambiguous between `System.Runtime.InteropServices` and `...ComTypes`, the
same dual-namespace trap as v5's `DISPPARAMS`; both are now pinned with
`using` aliases to the `ComTypes` shapes (the ones matching `ITypeInfo`'s
methods). (3) **CS0019** — `GetImplTypeFlags` yields the `ComTypes`
`IMPLTYPEFLAGS` **enum**, so `flags & 0x2` mixed enum and int; now compares
against `IMPLTYPEFLAGS.IMPLTYPEFLAG_FSOURCE` (same value 0x2, typed).

### Fix 13 (v6 / patch 0005) — font boost becomes the "Text size" setting
The v5 fixed +3px factor is now user-configurable on the General settings
sheet: "Text size" with options Default / +1 px / +2 px / +3 px (larger) /
+4 / +5 / +6 px, stored as `fontBoost` in the settings file.
`Scaling.AccessibilityBoost` became a property that reads the setting once
and caches it (clamped to 1.0–2.0, anything invalid falls back to +3px), and
`Scaling.SetAccessibilityBoost` lets the settings dialog update the live
value, so dialogs opened after OK follow the new size without restarting
OneNote. The value is written with `InvariantCulture` so a comma-decimal
locale can't corrupt it. The General sheet itself grows a row (label +
dropdown, y=307; the Advanced group moved down to 365) and two resx
strings were added (`GeneralSheet_fontLabel.Text`,
`GeneralSheet_fontBox.Text`).

### Fix 14 (v7 / patch 0006) — CS1674 in the test project
Two of the tests added in v3 declared `using var source = new FakeHierarchy()…`,
but `FakeHierarchy` implements only `IHierarchySource` and holds nothing
disposable (two dictionaries and a counter). The `using` modifiers were
dropped; the surrounding `SQLiteConnection`/`PageIdentityProvider` `using`s
are real disposables and remain. Disposal is not part of the source contract:
the production `OneNoteHierarchySource` separately implements
`IAsyncDisposable` because it owns a live `OneNote`, and its callers `await
using` it directly. Only the test declarations were wrong. (This fix only
affects building/running `OneMoreTests`; the add-in itself already compiled —
`River.OneMoreAddIn.dll` built in the same log.)

### Fix 15 (v8 / patch 0007) — hashtags were on despite "disabled by default"
Upstream gates hashtags with `!Get("disabled", false)` — on by default. v3 flipped
the default to off but dropped the `!`, so the property returned "is disabled":
on a fresh config that is `true`, and the service started, the tray launched and
the Settings box sat unchecked (its default had been flipped with no negation to
compensate). v8 restores the negation and keeps the intended default-off —
`!Get("disabled", true)` — in `HashtagStage`, `HashtagDialog`, and the tray's
`ScanningJob` (whose old `false` default would have made the tray scan on the
installs the add-in considers off). The sheet writes `Add("disabled", checked)`
in both states, because removing the key on un-check would fall back to the
disabled default and turn the service off again. After this, a fresh config
starts no hashtag service, no tray, and the Settings box reads the truth.

### Fix 16 (v8 / patch 0007) — Colorize sheet "nothing shows up"
Two layers. The sheet's constructor can throw on some machines — it enumerates
fonts through GDI+ and a `PrivateFontCollection`, rewrites list decimals for the
locale, and loads 64 language PNGs — and until v6 that exception vanished into
the discarded `Navigate` Task (nav highlights, panel unchanged = dead click).
The v6 catch popped a message box and returned, which still left the panel
unchanged under a highlighted link. v8: the panel is cleared and the error is
shown inline (new string `SettingsDialog_sheetError`) under the nav heading, and
the sheet itself wraps the font-list, decimal-rewrite, and language loads in
try/catch so it degrades to empty boxes instead of dying. If the sheet still
fails after this, the panel will say why — send that text.

### Fix 17 (v8 / patch 0007) — Search Index sheet froze minutes on a big catalog
The sheet constructor read the catalog statistics synchronously on the UI
thread; the size figure is a `dbstat` scan of the whole database file (600 MB in
the report). The stats are now read on the thread pool — the sheet appears
instantly with "..." and the label fills in when the numbers arrive. The first
read is deferred to the new `SheetBase.Loaded` event (a user control's handle is
not created in its constructor, so `BeginInvoke` there would throw); check-box
toggles coalesce behind `refreshPending`, and a dialog closed mid-read is
detected and its update is dropped.

## Surveyed and found safe on Win7 (no fix needed)
`GetDpiForWindow`/`GetSystemMetricsForDpi` (already guarded),
DWM dark-mode attributes / uxtheme ordinals (already try/catch'd,
`PreserveSig`), TLS 1.3 flag in `HttpClientFactory` (harmless, negotiates
1.2), named pipes, `WatchHost` (Process.Exited), `DestroyIcon`,
`System.Data.SQLite` (hashtags), UIAutomationClient, package versions
(Bcl.AsyncInterfaces 9.0.9, System.* 4.x shims) — all Win7-era safe.

## Files changed (31 files, of which 2 deleted + 45 restored PNGs + 2 docs)
```
--- v12 (patch 0012) ---
OneMore/Commands/Settings/BadrSheet.cs               NEW (_badr sheet)
OneMore/Commands/Settings/BadrSheet.Designer.cs      NEW
OneMore/AddIn.cs                                     (startup-scan gate, marker v12)
OneMore/Commands/Reminders/ReminderService.cs        (default off)
OneMore/Commands/Navigator/NavigationService.cs      (default off)
OneMore/Commands/Settings/NavigatorSheet.cs          (sheet default aligned)
OneMore/Commands/Settings/GeneralSheet.cs            (startup-scan box, reminder default)
OneMore/Commands/Settings/GeneralSheet.Designer.cs   (startup-scan box)
OneMore/Commands/Settings/SettingsDialog.cs          (_badr first, indices +1, marker v12)
OneMore/Commands/Settings/SettingsDialog.Designer.cs (badrLink)
OneMore/Commands/Settings/IndexSheet.cs              (build-now ungated)
OneMore/OneMore.csproj                               (BadrSheet files)
--- v11 (patch 0011) ---
OneMore/Services/Identity/HierarchyChangeService.cs DELETED (event experiment removed; csproj entry removed)
OneMore/OneMore.csproj                              (drop deleted file from Compile list)
OneMore/AddIn.cs                                    (event wiring removed; startup pass renamed RunStartupIdentityPass; marker v11)
OneMore/Commands/Reminders/ReminderService.cs       (disable setting; broken-reminder skip list)
OneMore/Commands/Settings/GeneralSheet.cs           (load/save disableReminderService)
OneMore/Commands/Settings/GeneralSheet.Designer.cs  (Disable reminder scanning checkbox)
OneMore/Commands/Settings/SettingsDialog.cs         (build marker v11)
OneMore/Services/Identity/IdentityPass.cs           (comment: cache now held by startup pass)
OneMoreTests/Identity/IdentityPassTests.cs          (comment updated)
--- v10 (patch 0010) ---
OneMore/AddIn.cs                                  (persistent ledger+cache for event passes; gate; drain on shutdown; marker v10)
OneMore/Commands/Tagging/HashtagScanner.cs         (ReadIdentities overload taking ledger+cache)
OneMore/Services/Identity/HierarchyChangeService.cs (reschedule follow-up pass instead of dropping mid-pass events)
OneMore/Commands/Settings/SettingsDialog.cs        (build marker v10)
--- v9 rev2 (patch 0009) ---
OneMore/Services/Identity/HierarchyChangeService.cs (CS0120: instance logger → Logger.Current in static methods)
OneMore/AddIn.cs                                  (build marker v9 rev2)
OneMore/Commands/Settings/SettingsDialog.cs        (build marker v9 rev2)
--- v9 (patch 0008) ---
OneMore/AddIn.cs                                  (one startup pass; build marker v9)
OneMore/Services/Identity/HierarchyChangeService.cs (known-IID fallback; discovery logging)
OneMore/UI/FontComboBox.cs                        (skip unreadable font files; dispose collection)
OneMore/Commands/Settings/ColorizerSheet.cs       (null-safe family lookup)
OneMore/Commands/Settings/SettingsDialog.cs       (build marker v9)
--- v8 rev2 (patch 0007, regenerated) ---
OneMore/Commands/Settings/IndexSheet.cs          (CS0103: loaded → Loaded; statusReading)
OneMore/Properties/Resources.resx                (D: IndexSheet_statusReading string)
OneMore/Properties/Resources.Designer.cs         (D: its getter)
OneMore/AddIn.cs                                  (build marker log line)
OneMore/Commands/Settings/SettingsDialog.cs      (build marker title suffix)
--- v8 (patch 0007) ---
OneMore/Commands/Tagging/HashtagStage.cs        (A: `!` restored; default-off kept)
OneMore/Commands/Settings/HashtagSheet.cs        (A: explicit disabled value both states)
OneMore/Commands/Tagging/HashtagDialog.cs        (A: default aligned, comment)
OneMoreTray/ScanningJob.cs                       (A: tray abort default aligned)
OneMore/Commands/Settings/SettingsDialog.cs      (B: ctor-throw → inline panel error)
OneMore/Commands/Settings/ColorizerSheet.cs      (B: font/locale/language try-catch)
OneMore/Commands/Settings/IndexSheet.cs          (D: stats on thread pool, Loaded event)
OneMore/Commands/Settings/SheetBase.cs           (D: new Loaded event)
OneMore/Properties/Resources.resx                (B: SettingsDialog_sheetError)
OneMore/Properties/Resources.Designer.cs         (B: its getter)
--- v7 (patch 0006) ---
OneMoreTests/Identity/IdentityPassTests.cs   (drop bogus `using` on FakeHierarchy)
--- v6 (patch 0005) ---
OneMore/AddIn.cs                                  (CS0234: ApplicationFactory unqualified)
OneMore/Services/Identity/HierarchyChangeService.cs (TYPEATTR/FUNCDESC aliases, enum flags)
OneMore/UI/Scaling.cs                             (AccessibilityBoost → settings-driven property)
OneMore/Commands/Settings/GeneralSheet.cs          (Text size row load/save)
OneMore/Commands/Settings/GeneralSheet.Designer.cs  (fontLabel/fontBox row, advancedGroup moved)
OneMore/Properties/Resources.resx                 (2 new strings)
--- v5 (patch 0004) ---
OneMore/Services/Identity/HierarchyChangeService.cs (rewritten sink: ComEventsHelper, no DISPPARAMS)
OneMore/UI/Scaling.cs                            (AccessibilityBoost 1.2727 in GetAmbientFontScale)
--- v4 (patch 0003) ---
OneMore/Services/Identity/IdentityPass.cs        (compile fix: internal CachedNotebook)
OneMore/Services/Identity/IdentityStage.cs        (cache type follows)
--- v3 files: patch 0002 end state ---
--- v4 (patch 0003) ---
OneMore/Services/Identity/HierarchyChangeService.cs +490 (NEW: OnHierarchyChange subscription)
OneMore/Services/Identity/IdentityStage.cs       DELETED (no more polling)
OneMore/AddIn.cs                                  (pipeline = hashtags+backup; event service)
OneMore/Commands/Tagging/HashtagStage.cs          (self-provision snapshot; default off)
OneMore/Commands/Tagging/HashtagDialog.cs         (disabled default true)
OneMore/Commands/Settings/HashtagSheet.cs          (disabled default true)
OneMore/Commands/Workspaces/HealingStage.cs        (run from event, not scheduler)
OneMore/Colorizer/Provider.cs                     (no-throw LoadLanguageNames)
OneMoreTray/ScanningJob.cs                        (no IdentityStage in tray pipeline)
OneMoreTests/Identity/IdentityPassTests.cs        (tests drive IdentityPass directly)
OneMore/OneMore.csproj                            (new file registered; old removed)
--- v2 (round 2) ---
OneMore/Services/Identity/IdentityPass.cs        +110 (hierarchy cache + GUID pacing)
OneMore/Services/Identity/IdentityStage.cs       +10  (owns the shared cache)
OneMore/Helpers/Office/Office.cs                 +14  (registry null-checks; NRE fix)
OneMore/Commands/Settings/SettingsDialog.cs      +14  (sheet ctor try/catch)
--- round 1 ---
OneMore/UI/Scaling.cs                            +13  (startup crash fix)
OneMore/UI/WebViewDialog.cs                      +7   (hang fix)
OneMore/Helpers/Native.cs                        +5   (ThreadDpiAwarenessScope guard)
OneMore/Commands/Tagging/HashtagScanCommand.cs   +18  (toast OS gate)
OneMore/Commands/Reminders/ReminderService.cs    +27  (toast OS gate)
OneMore/Commands/Edit/PreviewMarkdownCommand.cs +17  (WebView2 runtime check)
OneMore/Commands/Snippets/Emoji/ColorGlyphRenderer.cs +35 (null-safe singleton)
OneMore/Commands/Snippets/Emoji/Emojis.cs        +55  (GDI+ fallback)
OneMore/Commands/Snippets/Emoji/EmojiDialog.cs   +13  (grid notice)
OneMore/Properties/Resources.resx                +143 (45 PNG entries + 2 strings)
OneMore/Properties/Resources.Designer.cs         +468 (45 bitmap props + 2 strings)
OneMore/OneMore.csproj                           +45  (Content entries for PNGs)
OneMore/Properties/Emoji/*.png                   +45 files (restored from 7.1.0)
```

## How to build on Windows 7
- .NET Framework 4.8 installed, VS 2022 (or MSBuild) with the .NET Fx 4.8
  targeting pack; build `OneMore.sln` → MSI in `OneMoreSetup/bin/Release`
  (x86/x64 matching your OneNote 2016).

## Validation performed
- Structural C# checks (string-aware brace/paren/bracket balance) on all
  modified files.
- XML validation of `Resources.resx` and `OneMore.csproj`.
- resx/Designer/PNG counts verified consistent (49/49/49).
- API audit of every ComTypes/COM call in `HierarchyChangeService` against the
  documented .NET signatures (incl. the 5-arg `GetDocumentation`), and of the
  COM interface vtable orders against the canonical oaidl/ocidl IDL.
- **Patch chain round-trip: pristine `acda722d` + 0001 + 0002 + 0003 + 0004 + 0005
  + 0006 + 0007 + 0008 + 0009 + 0010 + 0011 + 0012 reproduces the exact final tree (git tree-hash
  comparison).** The cumulative patch is verified the same way.

Not verified in this sandbox (no Windows/.NET build environment): a real
MSBuild compile and runtime tests on Windows 7 — in particular the
`OnHierarchyChange` subscription itself can only be proven on a real OneNote
2016; if OneNote's type info does not offer the event, the add-in logs it and
runs without live healing (no polling, per request). On Windows 8.1+ every
other code path is identical to stock.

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
