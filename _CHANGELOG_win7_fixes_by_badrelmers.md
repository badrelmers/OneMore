# Changelog — OneMore Windows 7 / OneNote 2016 fixes (by badrelmers)

Format loosely based on Keep-a-Changelog; one entry per delivered patch.
Base: upstream OneMore main `acda722d` (8.1.1+17, 2026-12-18).

## [v13] — 2026-12-23
### Changed
- Search no longer depends on the search index *service*. Before, the index file was only
  consulted when the background indexing service was enabled and its first database read had
  finished; the gate was `IndexConsumer.IsEnabled()` inside `IndexedHits.Load`. Now the only
  question is whether an index file exists on the disk — an index built once (by the service
  or by a manual rebuild) is searched whenever it is there, service on or off.
- The Search dialog has a new checkbox, **"Search index only (fast)"**, on by default (Ctrl+F).
  Checked: the search reads *only* the index file — notebooks are not scanned live at all;
  pages changed or added since the last index are not searched, and the result summary says
  how many pages were skipped for that reason. Unchecked: a pure live search — the index file
  is not used at all. When there is no index file to search, the dialog shows a card that
  says so and what to do (build it from Settings → _badr, or uncheck to search live) instead
  of silently falling back to a slow scan.
- While the index answers, the status line shows progress: how many pages the index holds,
  then how many paragraphs have been checked, how many matched, and the elapsed seconds —
  so it is always visible that something is happening during a long full-file scan.
- Emoji and table-of-contents searches (which never use the index) disable the checkbox, and
  the current-page exception (the live page was always read even when indexed) no longer
  applies to index-only searches: nothing is read from OneNote.

### _badr sheet
- A separator line between the service switches and the search index tools.
- "Rebuild search index now" gains notebook scope, as the Search index sheet has: an
  "Index all notebooks" checkbox plus a "Select the notebooks to index" link opening the
  same picker; the rebuild covers what is chosen.
- New "Delete the index" link: empties the index file, gives its disk space back (VACUUM),
  keeps the notebook choices; asks first and reports how many pages were removed.
- The sheet now shows the index status line (pages / paragraphs / MB, read in the
  background so the dialog never freezes), refreshed after a rebuild or a delete.

## [v13 r2] — 2026-12-24
### Fixed
- The search dialog no longer stops responding while an index-only search runs. The results
  loop was answered entirely from memory with no real async work between pages, and the
  posted continuations of `Task.Yield` outrank mouse input in the Windows message queue, so
  clicks (Cancel included) could not be dispatched until the whole scope had been walked. The
  engine now gives the UI thread up for a real timer interval (`Task.Delay(1)`) whenever the
  loop has held it for more than 30 ms, so input and paint are never starved. The index-file
  read itself was already on the thread pool; the 0.5 s progress report was not the cause
  (it is a non-blocking `BeginInvoke`, two messages a second).
- The search dialog intro keeps the query-syntax sentence ("Enter words in any order...") and
  appends the index-only sentence after it when "Search index only (fast)" is checked, instead
  of replacing it.
- _badr no longer asks to restart OneNote when only the index switches or the notebook scope
  changed. The index stage reads its settings again every cycle, so a scope change takes
  effect on its own; the only switch on the sheet that is read once at startup is the
  navigation service, and that is the only one that still asks.
### Added
- Favorites are now mirrored to `FavoritesMirror.xml`, a plain XML file of their own in the
  same folder as OneMore.db. The database stays the single source of truth and every change
  writes through to the mirror; the mirror is read only when the database is created empty
  (deleted or lost), restoring the favorites with fresh ids and deduplicating repeated
  targets. Deleting the index file — or the whole database — no longer takes the favorites
  with it. Dropping the favorites schema deliberately (Settings, Favorites) also removes the
  mirror, so a deliberate start-over stays a start-over.

## [v13 r1] — 2026-12-24
### Fixed
- Compile errors of the first v13 build:
  - `BadrSheet.Designer.cs` referenced `System.Drawing.Padding`, which does not exist —
    padding is a `System.Windows.Forms` type (CS0234).
  - The Regex-finder overload of `IndexedHits.Load` did not take the new `indexOnly` /
    `onStatus` parameters, so the public overload's inner call could not resolve (CS1503).
  - The new resource keys were added to `Resources.resx` but editing a .resx outside Visual
    Studio does not regenerate `Resources.Designer.cs`, so every `Resx.SearchDialog_*`
    reference failed (CS0117). The eight generated properties are now part of the patch, in
    the generator's own style and sorted order; the audit checks all `Resx.` references
    project-wide against the generated properties so this cannot happen again.
  - The unused `components` warning (CS0414) is gone: the sheet's `Dispose` now disposes the
    designer container as every stock sheet does.

## [v12 r1] — 2026-12-23
### Fixed
- CS0234 compile error in the new _badr sheet: it imported
  `River.OneMoreAddIn.Services.TextIndex`, but the TextIndex classes live in
  `River.OneMoreAddIn.TextIndex` (the folder is `Services/TextIndex` but the namespace is
  not; the same trap IndexSheet avoids with its own `using River.OneMoreAddIn.TextIndex`).
- Runtime bug the compiler cannot catch: the Settings dialog's nav links carry their sheet
  index in `Tag`; inserting `_badr` at index 0 without retagging would have made the
  "General Options" and "Backup" links both open the wrong sheet. All 25 links are retagged
  to match the new order (verified 1:1 against the navLinks array).

## [v12] — 2026-12-23
### Changed
- **Everything periodic is now off by default.** New `disableStartupScan` setting (default
  true) stops the one-shot startup identity pass — the ~8s/25% CPU burst at OneNote startup —
  including favorites healing and the one-time favorites-XML import (the favorites dialog
  still heals on demand when opened). The reminder service (`disableReminderService`, default
  true) and the navigation service (`NavigatorSheet`/`disabled`, default true) now also start
  off. Hashtags, the search index (unless the installer turned it on) and backups were
  already off by default. With a fresh settings file, OneMore now starts zero background
  loops: no hierarchy dumps, no polling, no page reads.
- **Why the navigator default flipped:** the user measured glitches on nearly every page
  click (7 of 10 clicks in 20s), which the 5-minute reminder theory could not explain. The
  navigation service polls every 1.25s and, each time you settle on a page, walks the UI
  Automation tree of the nav pane (NavPaneScroller), resolves the page and checks the
  recycle bin through COM — that per-click work is the stutter. It is now opt-in.

### Added
- **New "_badr" settings sheet, first in the Settings dialog** (above General Options): one
  place with the six switches — disable startup scan, disable reminder service, disable
  hashtag service, disable navigation service, disable index service, disable backup service.
  Each checkbox reads and writes the same setting its own sheet uses, so the two views can
  never disagree. Plus a **"Rebuild search index now"** button: runs the same build the
  background service would, once, on the thread pool (UI never freezes), with live progress
  ("Indexing... N of M pages") and a summary line (pages indexed, seconds, cancel note);
  clicking again cancels. Works whether or not the index service is enabled.
- **IndexSheet "Build the index now" no longer requires the service checkbox.** The build
  link is clickable whenever the index database is usable; the background service stays a
  separate choice.

## [v11] — 2026-12-23
### Removed
- **The entire OnHierarchyChange experiment (v4–v10).** The user's log proved the COM event
  subscription never worked on their machine: `IConnectionPoint.Advise` returns E_FAIL
  (0x80004005), OneNote's Application object exposes no `IProvideClassInfo`, and Microsoft
  documents that events "cannot currently be added" for this API. `HierarchyChangeService`
  is deleted, its wiring and the AddIn's event-driven passes with it; the csproj entry is
  removed too. The one-shot **startup identity pass stays** (it is what imports favorites
  and heals them once per session); it keeps the persistent ledger/cache and the
  serialization gate, now renamed `RunStartupIdentityPass`.

### Added
- **Reminder scan can be disabled** (Settings → General → Advanced Options → "Disable
  reminder scanning"). The five-minute reminder scan is the heaviest recurring cost stock
  OneMore pays: every tick it dumps the full hierarchy of every open notebook at page scope
  (one `GetHierarchy`, serviced on OneNote's UI thread) plus one page read per reminder
  candidate — which is the periodic stutter seen while navigating. Default is unchanged
  (enabled, exactly stock); with the box checked the loop never starts. The Reminders menu
  and its commands keep working either way.
- **Broken-reminder skip list** (session-only): a reminder whose paragraph is no longer on
  its page is remembered with the page's `lastModifiedTime`, and its page is not re-read on
  every scan until the page is edited (the hierarchy dump each scan carries the times, so
  the check is free). Previously a permanently broken reminder cost one page read every
  five minutes, forever.

## [v10] — 2026-12-23
### Fixed
- **Stuttering and lag while navigating pages/sections** (the reason for this release). Every
  OnHierarchyChange event fired during navigation ran an identity pass with a fresh, empty
  notebook cache, re-reading the full hierarchy of every notebook. Those reads are COM calls
  executed synchronously on OneNote's own UI thread — the thread that paints scrolling and
  handles clicks — so bursts of them starved OneNote's message pump. `IdentityPass` was designed
  to take a persistent cache ("re-reading every page of every notebook on every pass floods
  OneNote's UI thread with COM calls") but the event driver never kept one between passes.
  The cache and retry ledger are now owned by the add-in and shared by every pass, so a pass
  re-reads only the notebooks whose `lastModifiedTime` actually changed.
- Passes are serialized through a gate: the startup pass and event passes can no longer run
  concurrently and double the work pushed onto OneNote's UI thread.
- Events arriving while a pass was running were silently dropped; a long navigation burst
  could end with nothing run since the pass that was already going. They now cause one
  follow-up pass each round (debounced, coalesced).

## [v9 rev2] — 2026-12-22
### Fixed
- **CS0120 in 0008 (my mistake)**: the five discovery-logging calls I added sit inside
  the **static** methods `FindEventInterface`/`ReadDispid` but used the *instance*
  `logger` field inherited from `Loggable` — "An object reference is required for the
  non-static field". They now use the static `Logger.Current.WriteLine`, the same
  pattern `FontComboBox` uses. Build markers bumped to `v9 rev2`.

## [v9] — 2026-12-22
### Fixed
- **Favorites no longer auto-imported from the old XML file**: the migration itself
  (`MigrateFavoritesFile` in `FavoritesProvider`) was never touched — what was lost
  was its *trigger*. Upstream's pipeline ran the healing stage on its first cycle,
  which constructs `FavoritesProvider`, which runs the XML→DB import once when the
  table is empty; my event-driven build only ran healing from `OnHierarchyChange`,
  and that event never subscribed on this machine (see the next item), so the trigger
  never fired. Restored as **one startup pass** — after the ribbon is up, the add-in
  runs a single identity pass + healing on the thread pool (no timer, no polling;
  the event still drives everything after that). This one pass also constructs the
  layouts, pinned-notes, and page-identity catalogs, whose upgrade paths had lost
  the same startup trigger.
- **`hierarchy service could not find OnHierarchyChange`**: the event IS supported by
  OneNote 2016 — it lives on the `IOneNoteEvents` dispinterface
  (`{E2E1511D-502D-4BD0-8B3A-8A89A05CDCAE}`, `OnHierarchyChange` dispid 2, the same
  values OneNote 2010–2016 ship, read from the Microsoft-signed interop assembly).
  My typelib walk failed to find it on this machine, so the service now falls back to
  those known values when the walk yields nothing; the walk itself now logs each step
  (no `IProvideClassInfo`, no coclass info, no source interface, walk exception), so
  the next log pinpoints which step failed if the fallback ever matters.
- **Colorize font dropdown empty + crash on click**: `FontComboBox.LoadFontFamilies`
  called `PrivateFontCollection.AddFontFile` on every `*.otf` in the Windows Fonts
  folder and one of them threw `FileNotFoundException`, killing the whole list (the
  dropdown rendered empty) and crashing the sheet on focus (the ctor try/catch is
  not on the `OnGotFocus` re-entry path). An unreadable font file is now logged and
  skipped, so the list fills with every readable font.
- **"Value cannot be null" when reopening the Colorize sheet**: with the font boxes
  empty, `familyBox.Items.IndexOf(null)` threw `ArgumentNullException`. Both family
  lookups are now null-safe (unmatched still yields -1, no selection, no throw).

## [v8 rev2] — 2026-12-22
### Fixed
- **CS0103 in 0007 (my typo)**: I referenced the new `Loaded` event with lowercase
  `loaded` in `IndexSheet`'s constructor — C# is case-sensitive, so 0007 did not
  compile (`error CS0103: The name 'loaded' does not exist`). Fixed at both sites.
- **"..." placeholder replaced**: while the index statistics are being read the sheet
  now shows a real sentence, `Reading the index file, please wait...` (new resx string
  `IndexSheet_statusReading`), instead of bare dots.
- **Build markers added** to settle the "row not visible" question once: the log now
  writes `Startup: win7-fixes build v8 rev2` right before `Startup: ready`, and the
  Settings dialog title reads `OneMore Settings - win7-fixes v8 rev2`. A v7/v8 build
  that shows no suffix and no such log line is not built from this source — compare
  those two markers against what you run before reporting "feature missing".

## [v8] — 2026-12-22
### Fixed
- **Hashtags ran despite "disabled by default" (A)**: my v3 gate dropped upstream's `!`
  when it flipped the default, so `HashtagsEnabled` literally returned "is disabled" —
  on a fresh config that is `true`, the service started, the tray launched, and the
  Settings checkbox appeared unchecked (its default was also flipped). Restored the
  negation with the intended default-off: `!Get("disabled", true)` in `HashtagStage`,
  and the same `Get("disabled", true)` (now meaning "is disabled") in `HashtagDialog`
  and the tray's `ScanningJob` (was `false`, which would have made the tray scan on
  installs the add-in considers off). The sheet now writes an explicit `disabled`
  value in both states — `Add("disabled", checked)` — because with a default of
  disabled, removing the key on un-check would have silently re-disabled it.
- **Colorize settings sheet showed nothing (B)**: two layers. First, the sheet's
  constructor can throw on some machines (font enumeration through GDI+ and
  `PrivateFontCollection`, locale-decimal rewriting, language PNGs); the dialog's
  constructor-throw path popped an error box and returned, leaving the nav link
  highlighted over the previous sheet — and the user's report was "nothing shows up",
  the discarded-`Task` symptom my v6 catch already targeted but handled badly. Now the
  panel is cleared and shows the error inline under the nav heading (new resx string
  `SettingsDialog_sheetError`), and the sheet itself degrades gracefully: the
  font-listing, locale-decimal rewrite, and language loading are each try/caught so
  the sheet always opens.
- **Search Index sheet froze for minutes on a 600 MB index (D)**: the sheet's
  constructor read the catalog statistics synchronously on the UI thread — the size
  figure is a `dbstat` scan of the whole file. The stats are now read on the thread
  pool and the label fills in when they arrive ("..." meanwhile); the first read
  waits for the sheet's new `Loaded` event (a sheet's handle is not created in its
  constructor, so `BeginInvoke` there would throw), toggles coalesce behind
  `refreshPending`, and a dialog closed mid-read is detected and dropped.
- **Text size row missing (C)**: no code defect — the row, resx strings, boost
  plumbing, and live update are all present in v5+. The reported symptom matches
  running a DLL from before v5; the row will appear with this build. (Listed here so
  the report is accounted for.)

### Patch numbering
- `0007-*.patch` applies **on top of 0006**; cumulative is pristine → v8.

## [v7] — 2026-12-22
### Fixed
- **CS1674 ×2 in `IdentityPassTests.cs` (394, 426)**: two of my tests declared
  `using var source = new FakeHierarchy()…`, but `FakeHierarchy` holds only
  dictionaries — nothing to dispose — so it doesn't implement `IDisposable`.
  The `IHierarchySource` contract has no `Dispose` either; disposal belongs to the
  concrete production source (`OneNoteHierarchySource` owns a live `OneNote` and
  implements `IAsyncDisposable`, `await using`'d by its callers). The bogus `using`
  modifiers were dropped; the `SQLiteConnection`/`PageIdentityProvider` `using`s
  around them are real and stay.

### Patch numbering
- `0006-fix-test-fakehierarchy-cs1674.patch` applies **on top of 0005**.
- Cumulative `win7-fixes-cumulative.patch` = pristine → v7 in one patch.

## [v6] — 2026-12-22
### Fixed
- **CS0234 in `AddIn.cs`**: my v4 event code called `Helpers.ApplicationFactory…`,
  but `ApplicationFactory` lives in the root `River.OneMoreAddIn` namespace (the
  `Helpers` folder does not define that namespace). Now called unqualified, exactly
  as `OneNote.cs` does.
- **CS0104 ×2 in `HierarchyChangeService.cs`**: `TYPEATTR`/`FUNCDESC` are ambiguous
  between `System.Runtime.InteropServices` and `...ComTypes` (same trap as v5's
  `DISPPARAMS`). Pinned with `using TYPEATTR = System.Runtime.InteropServices.ComTypes.TYPEATTR;`
  (and `FUNCDESC`, `IMPLTYPEFLAGS`) aliases at the top of the file.
- **CS0019 in `HierarchyChangeService.cs`**: `GetImplTypeFlags` yields the
  `ComTypes.IMPLTYPEFLAGS` enum, so `flags & 0x2` is enum-±-int (illegal). Now
  `flags & IMPLTYPEFLAGS.IMPLTYPEFLAG_FSOURCE` — same value, typed correctly.

### Changed
- **Font boost is now a user setting** ("Text size", General settings sheet):
  options Default / +1..+6 px (Default = +3 px). Stored as `fontBoost` in the
  GeneralSheet collection; `Scaling.AccessibilityBoost` is now a property that reads
  the setting once and caches it, and `Scaling.SetAccessibilityBoost` lets the
  settings dialog update the live value so dialogs opened afterwards follow without
  restarting OneNote. Saved with `InvariantCulture` so decimal separators survive
  non-English locales.

### Patch numbering
- `0005-settings-ui-and-compile-fixes.patch` applies **on top of 0004**.
- Cumulative `win7-fixes-cumulative.patch` = pristine → v6 in one patch.

## [v5] — 2026-12-21
### Fixed
- **CS0104 compile errors** in `HierarchyChangeService.cs`: `DISPPARAMS` is ambiguous
  between `System.Runtime.InteropServices` and `...ComTypes` when both namespaces are
  imported. The event sink was rewritten so the ambiguous type is gone entirely: the
  subscription now goes through `System.Runtime.InteropServices.ComEventsHelper` — the
  same runtime machinery aximp-generated ActiveX wrappers use — which owns its own
  `IDispatch` sink internally, answers OneNote's QueryInterface properly, and dispatches
  the event dispid into a managed delegate. The event iid, dispid, and parameter count
  are still discovered from OneNote's own type library at runtime; the delegate arity is
  chosen to match the discovered parameter count (0, 1, or 2).
- The `IConnectionPoint`/`IConnectionPointContainer`/`IDispatch` ComImport declarations
  were dropped (only `IProvideClassInfo` remains, for the type-info walk).

### Added
- **Bigger dialog text**: `Scaling.AccessibilityBoost` (×1.2727) is now part of
  `Scaling.GetAmbientFontScale`, enlarging every dialog, settings sheet, and message box
  the add-in owns: the 8.25pt design font becomes 10.5pt (+3px at 96dpi) and every
  explicit non-ambient font (9pt message text, toolstrips, card headers) is scaled by the
  same factor by the existing explicit-font sweep. The factor composes multiplicatively
  with the DPI scale, so it cannot double-apply, and layout (row heights, auto-size,
  `AutoScaleMode.Font`) follows because everything is derived from the runtime font.
  The OneNote ribbon itself is not affected: it is a native Office surface whose font
  follows the Office UI font, which a COM add-in cannot restyle.

### Patch numbering
- `0004-com-events-and-font-boost.patch` applies **on top of 0003**.
- Cumulative `win7-fixes-cumulative.patch` = pristine → v5 in one patch.

## [v4] — 2026-12-19
### Removed
- **All identity polling.** The `IdentityStage` (2-minute timer pass) and its startup
  catalog build are gone — file deleted, pipeline no longer schedules it. Identity
  passes now run only when OneNote itself raises `OnHierarchyChange`.
- No first-pass-after-startup: nothing reads any notebook at startup; the first pass
  happens on the first real hierarchy change after startup.

### Added
- **`HierarchyChangeService`** (`OneMore/Services/Identity/`): subscribes to OneNote's
  documented `OnHierarchyChange` event through a COM connection point — the OneNote
  interop exposes no managed events (Microsoft docs: "Events cannot currently be added in
  managed code"), so the service declares `IProvideClassInfo`/`IConnectionPoint(Container)`/
  `IDispatch` (canonical Windows GUIDs and vtable orders from oaidl/ocidl IDL) and reads
  the event interface's iid and the `OnHierarchyChange` dispid from OneNote's own type
  library at runtime — nothing is hard-coded. A 2-second debounce coalesces notification
  storms, then runs one identity pass (notebook cache: only changed notebooks re-read)
  followed immediately by favorites/layouts/pinned healing.
- **Hashtags disabled by default**: new installs start with hashtag scanning off
  (`disabled` now defaults to true in `HashtagStage`, `HashtagSheet`, `HashtagDialog`).
  Existing users with an explicit setting are unaffected.

### Fixed
- **Colorize settings sheet dead click** (second root cause): `Provider.LoadLanguageNames`
  threw `DirectoryNotFoundException` when the `Colorizer\Languages` folder is absent
  (portable/partial installs); the settings dialog's discarded `Navigate()` task swallowed
  it. It now returns an empty list with a log line, so the sheet always opens.
- `HealingStage.Interval` no longer depends on the deleted `IdentityStage.PassInterval`.

### Changed
- `AddIn.cs`: pipeline = `HashtagStage` + `BackupStage` only; `HierarchyChangeService`
  started at startup, unhooked at shutdown. `HashtagStage.Run` provisions its own
  identity snapshot (`HashtagScanner.ReadIdentities`) when no earlier stage provided one,
  so the tray and the text-index consumer still work. Tests updated to drive
  `IdentityPass` directly.

### Patch numbering
- `0003-event-driven-identity.patch` applies **on top of 0002** (the v3 state).
- Cumulative `0001+0002+0003-win7-fixes-cumulative.patch` = pristine → v4 in one patch.

## [v3] — 2026-12-19
### Fixed
- **CS9338 compile error** in v2.1: the internal `NotebookCache` wrapper
  inherited `Dictionary<string, CachedNotebook>` but `CachedNotebook` was
  still private, so the base type was less accessible than the derived class.
  v3 drops the wrapper entirely and makes `IdentityPass.CachedNotebook`
  itself `internal`. `IdentityStage` now holds
  `Dictionary<string, IdentityPass.CachedNotebook>`. Compiles clean.
- Also resolves the earlier CS0051/CS0122 (see v2).

### Added
- This changelog and `_README_win7_fixes_by_badrelmers.md` at the repo root
  (part of the patch, so they land in your checkout too).

### Patch numbering
- `0002-fix-cs9338.patch` applies **on top of 0001** (v2 state).
- `0001+0002-win7-fixes-cumulative.patch` = pristine → v3 in one patch.

## [v2] — 2026-12-19 (round 2: responsiveness / settings; superseded by v3)
### Fixed
- **OneMore tab takes seconds to switch** (identity pipeline): new pass every
  2 min re-read the full hierarchy of every open notebook through OneNote's
  single-threaded COM (measured 16,616 pages ≈ 4086 ms/pass) + bursts of
  per-page `GetHyperlink`; every call marshals onto OneNote's UI thread.
  Fix: notebook hierarchy cached between passes keyed on `lastModifiedTime`
  from the cheap `hsNotebooks` listing (unchanged notebook → reuse cache,
  closed → dropped, changed/reopened → re-read); `GetHyperlink` reads paced
  50 ms apart. First pass after startup still builds the catalog once, then
  passes are cheap listing checks; GUID backfill converges over hours.
- **Colorize settings sheet dead click**: `Office.DarkModeLightsOn()` NRE
  when `HKCU\Software\Microsoft\Office\16.0\OneNote\General` missing
  (normal on fresh Win7 profiles) killed the sheet constructor chain and
  the click silently did nothing. Fix: registry methods return false on
  missing key; `SettingsDialog.Navigate` try/catches sheet construction.
### Introduced (fixed in v3)
- v2.0: CS0051/CS0122 (private `CachedNotebook` in public ctor signature).
- v2.1: CS9338 (NotebookCache wrapper still had private base type).

## [v1] — 2026-12-19 (round 1: Windows 7 compatibility)
### Fixed
- **Startup crash** — `DllNotFoundException` for `shcore.dll` (not on Win7;
  only `EntryPointNotFoundException` was caught) escaped the fallback chain
  and crashed the `AddIn` constructor → "Not loaded. A runtime error
  occurred during the loading of the COM Add-in." Now caught; falls back to
  `SetProcessDPIAware()` (7.1.0 path). Also `Native.ThreadDpiAwarenessScope`.
- **WinRT toasts** — OS-gated (`OSVersion < 6.2`), WinRT code isolated in a
  separate non-JIT-compiled method, message logged instead; `ReminderService`
  logs the reminder instead of silently stopping after 5 retries.
- **Emoji dialog** — `ColorGlyphRenderer` null-safe (failure cached), curated
  PNG list restored from 7.1.0 (45 PNGs back to resx/Designer/csproj), GDI+
  text fallback, grid tab notice when renderer unavailable.
- **WebView2 hang** — `WebViewDialog.StartWorkLoaded` only logged
  environment failure → `ShowDialog()` hung forever (Import Web / as Images)
  or unclosable empty window (Preview Markdown). `Close()` now in the catch;
  `PreviewMarkdownCommand` checks the Edge WebView2 runtime registry key
  and shows a clear error. (Runtime 109 is the last on Win7.)
