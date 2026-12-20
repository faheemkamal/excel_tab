# Workbook Tabs for Excel

Tabs for your open workbooks in Excel for Windows: one tab per workbook, right above the
grid, like a web browser - and **one Excel window** instead of a separate window per workbook.
Click a tab to switch, middle-click to close, drag to reorder, **Ctrl+Alt+Left / Right** to
switch from the keyboard. Split tabs into several windows and merge them back from the
right-click menu.

It is a small native add-in (two DLLs, about 300 KB each, no .NET or other runtime needed) for
**Excel 2013, 2016, 2019, 2021, 2024 and Microsoft 365** on Windows, 64-bit or 32-bit.

```
 ┌──────────────────────────────────────────────────────────────────────────┐
 │ Home  Insert  Page Layout  Formulas  Data  Review  View        (ribbon)  │
 │ A1   fx                                                    (formula bar) │
 │  Budget 2026.xlsx ●  │ ▔Sales Report.xlsx ✕▔ │  Book3  │    ← the tabs   │
 │      A        B        C        D        E                               │
 │  1                                                                       │
```

## Install

1. Download `WorkbookTabs-<version>.zip` from the
   [latest release](https://github.com/faheemkamal/excel_tab/releases/latest) (it is also in this
   repository's `release` folder) and **extract it** (right-click → *Extract All…*).
2. Close Excel.
3. Double-click **`Install.cmd`** in the extracted folder.
4. Start Excel.

No administrator rights are needed: everything is installed for your Windows user only, into
`%LOCALAPPDATA%\WorkbookTabs`. The same package works for 64-bit and 32-bit Office. To update,
just run the new `Install.cmd` (with Excel closed).

If you used another tab add-in before (such as *Office Tab*), the installer finds it and offers
to switch it off, so you don't get two tab bars.

**Uninstall:** close Excel and double-click `Uninstall.cmd`.

## Using it

| Action | How |
|---|---|
| Switch workbook | Click its tab, or **Ctrl+Alt+Right** / **Ctrl+Alt+Left** for the next / previous tab |
| Close a workbook | Middle-click the tab, or click its **✕** (Excel asks to save as usual) |
| Reorder tabs | Drag a tab left or right |
| New workbook | Double-click the empty part of the tab bar |
| Many workbooks | Tabs shrink to fit; when they no longer fit, scroll with the mouse wheel or use the **⌄** button for a list of all workbooks |
| More commands | Right-click a tab: *Close Other Tabs*, *Close Tabs to the Right*, *Close All*, *Save*, *Save All*, *Copy Full Path*, *Open Containing Folder*, *New Workbook* |
| Unsaved changes | A dot **●** appears on the tab |
| Ribbon missing in a window | Right-click a tab: *Restore Ribbon in This Window* (normally repaired automatically) |
| Turn tabs on/off | **View** tab → **Workbook Tabs** group → *Show Workbook Tabs* |

### One window, and tab groups (single-window mode, on by default)

Since Excel 2013 every workbook is a separate window. In single-window mode the add-in shows
**one Excel window per tab group**: clicking a tab swaps that workbook into the same window, and
the windows of the other workbooks are hidden - no extra taskbar buttons, no extra Alt+Tab
entries. New and opened workbooks appear as a new tab in the current window.

To work with several windows (for example two workbooks side by side, or on two monitors),
**right-click a tab**:

- **Move to New Window** - takes the tab out of this window into a window of its own (its own
  tab group). Use it to put workbooks side by side.
- **Move to Window ▸** - adds the tab to one of your other windows.
- **Merge All Windows Into This One** - brings every tab back into this window.

Ctrl+Alt+Left / Right cycle through the tabs of the window you are in. Excel's own
Ctrl+Tab and *View → Switch Windows* keep working too.

Turn single-window mode off (View tab → Workbook Tabs → *Single-Window Mode*, or right-click a
tab → *Options*) to get Excel's normal separate windows back, each showing all tabs.

### Options

Right-click any tab → **Options**:

- **Single-window mode** - described above.
- **Show close buttons on tabs** - the ✕ on the current and the hovered tab.
- **Double-click empty space for a new workbook**.
- **Colors** - *Automatic* follows the Office theme (dark with the *Black* / *Dark Gray*
  themes), or force *Light* / *Dark*.
- **Hide tabs** - turn them back on from the View tab.

Settings are stored in `HKEY_CURRENT_USER\Software\WorkbookTabs`.

## Troubleshooting

**No tabs after installing**

1. Excel → *File* → *Options* → *Add-ins*. At the bottom, *Manage:* **COM Add-ins** → *Go…*.
   Make sure **Workbook Tabs for Excel** is ticked.
2. If it is not in that list, look under *Manage:* **Disabled Items** → *Go…*; enable it there
   if it is listed, then restart Excel.
3. Check the **View** tab: *Show Workbook Tabs* must be ticked.
4. Some company PCs only allow signed add-ins (*Trust Center* → *Add-ins* → *Require Application
   Add-ins to be signed by Trusted Publisher*). This add-in is not signed, so your IT department
   would have to allow it.

**A workbook seems to be missing**: it is a tab - look in the tab bar (or the ⌄ list) of each
of your Excel windows. Switching single-window mode off or disabling the add-in shows every
workbook window again.

**The ribbon and the title bar icons are missing in a window** (a plain Windows title bar, with
the formula bar right under it): Excel takes down the ribbon of a hidden window and puts it back
only when the window is activated after it is on screen again. Showing a window and activating it
in one step does not count (Windows activates a window half-way through showing it). Since 1.1.4
the add-in shows a workbook window first and activates it afterwards, and it never shows a window
Excel has not shown yet. As a safety net it checks every visible workbook window about once a
second; a window that has lost its ribbon is activated anew, without hiding it, so whatever you
copied can still be pasted. Only if that is not enough, and only while nothing is copied (no
"marching ants"), it hides the window for an instant and shows it again (behind a picture of
itself, so nothing blinks). Right-click any tab > **Restore Ribbon in This Window** does this on
demand. The log file describes the first few cases in detail ("Ribbon report for window ...").
If the ribbon still goes missing, please send the log file; switching single-window mode off
avoids hiding and re-showing windows altogether.

**Cells showing `#NAME?` with the formula `=GET.TOOLBAR(7,"Ribbon")`**: version 1.1.3 asked
Excel about the ribbon with an old Excel 4.0 macro function, and Excel sometimes wrote that into
the active cell instead. 1.1.4 no longer asks Excel anything like that. To find such cells in a
workbook: Ctrl+F → *Options* → *Within: Workbook*, *Look in: Formulas* → find `TOOLBAR`. Put the
original contents back; with AutoSave on, *File → Info → Version History* has the earlier
versions of the file.

**Ctrl+Alt+Left / Right does nothing**: finish editing the cell first (Enter or Esc); tabs do
not switch while a cell is being edited. On some PCs the graphics driver uses Ctrl+Alt+arrow
keys to rotate the screen; switch those driver hotkeys off in the graphics settings.

**Log file**: `%LOCALAPPDATA%\WorkbookTabs\WorkbookTabs.log` (right-click a tab → *Options* →
*About* shows the path). For more detail, set the DWORD value `VerboseLog` = `1` under
`HKEY_CURRENT_USER\Software\WorkbookTabs` and restart Excel.

## How it works

- Excel loads the add-in at start-up as a regular **COM add-in** (`IDTExtensibility2`),
  registered per user under `HKCU\Software\Microsoft\Office\Excel\Addins\WorkbookTabs.Connect`.
- Every Excel window (`XLMAIN`) holds the grid area `XLDESK`. The add-in subclasses `XLDESK`
  and adds a 30-pixel band to its **non-client area** (`WM_NCCALCSIZE`), so Excel's own layout
  naturally places the grid below the band. The tab bar is a small child window laid exactly
  over the band. A safety net keeps the grid (`EXCEL7`) inside the remaining area should Excel
  ever size it from the old dimensions.
- The list of tabs comes from the Excel object model (`Workbooks` → `Windows`, `Window.Hwnd`,
  `Caption`, `Saved`, …), refreshed on Excel's application events (`WorkbookOpen`,
  `NewWorkbook`, `WindowActivate`, `WorkbookAfterSave`, `SheetChange`, …) and by a light poll
  once per second as a fallback.
- Single-window mode: each tab group has one window on screen; the other workbook windows of
  the group are hidden with `ShowWindow(SW_HIDE)` and, when their tab is clicked, placed exactly
  where the group's window is (`SetWindowPlacement`) before the previous one is hidden. A
  thread-local CBT hook creates new Excel windows directly in the right place; windows that
  Excel activates by itself (Ctrl+Tab, closing a workbook) are brought on screen in place.
  Hidden windows are always shown again when the add-in or the mode is switched off.
- Switching uses `Window.Activate`, closing uses `Window.Close` - exactly what Excel's own
  commands do, so save prompts, AutoRecover etc. behave normally.
- Ctrl+Alt+Left / Right come from a thread-local keyboard hook on Excel's UI thread.
- The **View** tab checkboxes come from a small ribbon extension (`IRibbonExtensibility`).
- Per-monitor DPI aware, follows the Office dark theme, and removes itself cleanly when the
  add-in is switched off in *COM Add-ins*.

## Building from source

The add-in is plain C++17/Win32 (`src/`). It cross-compiles with mingw-w64 on Linux, or on
Windows with [MSYS2](https://www.msys2.org/) (`pacman -S mingw-w64-x86_64-gcc mingw-w64-i686-gcc`):

```bash
./build.sh      # -> build/x64/WorkbookTabs64.dll and build/x86/WorkbookTabs32.dll
./package.sh    # -> release/WorkbookTabs-1.1.4.zip (DLLs + installer)
```

### Publishing a version

1. Set the new version in `package.sh` (`VERSION=`), `src/common.h` (`WT_VERSION`) and
   `src/version.rc`.
2. Run `./package.sh` and commit the new `release/WorkbookTabs-<version>.zip` (remove the old one).
3. Add a section `## <version> – <date>` at the top of `CHANGELOG.md`.
4. Merge into `main`. The **Publish release** workflow (`.github/workflows/release.yml`) then
   tags that commit `v<version>` and publishes the release with the zip and that changelog
   section - once per version. It can also be started by hand: **Actions** tab → *Publish
   release* → *Run workflow*.

### Tests

`test/fakeexcel.cpp` is a test harness that imitates the parts of Excel the add-in relies on:
the window structure (`XLMAIN` › `XLDESK` › `EXCEL7`, ribbon, formula bar, status bar), the object
model (`Application`, `Workbooks`, `Workbook`, `Windows`, `Window`) and the `AppEvents` connection
point. It loads the real DLL through COM (`CoCreateInstance` → `OnConnection`) exactly as Excel
does, then clicks, drags, closes, creates, resizes, maximises, minimises, splits and merges
windows, presses Ctrl+Alt+arrow keys (as real keyboard input), simulates Excel activating,
showing and moving windows by itself, and checks the results. Like Office, the fake Excel draws
its own title bar as part of the ribbon, and it builds new windows hidden before showing them: a
window that something else shows before Excel does never gets its ribbon (Windows' plain title
bar appears instead). It behaves the way a real Excel's log showed: hiding a window takes its
ribbon down, and only an activation after Excel has seen the window shown puts it back; hiding
the active window ends cut/copy mode. The tests check that every window the add-in shows has its
ribbon, that whatever was copied survives switching tabs and ribbon repairs, and that the add-in
never runs Excel 4.0 macro functions. They also simulate a window losing its ribbon later, a
window nothing can repair, a ribbon left un-laid-out (right after a window is shown again, much
later, or until Excel is ready after a delay) and a ribbon hidden on purpose that must be left
alone. It also runs in a "pessimistic"
mode where the host ignores the reserved band when sizing the grid. `test/run-wine-tests.sh`
runs everything under Wine on Linux.

Current result: **340 of 340 checks pass** for both the 64-bit and the 32-bit DLL, in both modes.
The harness models Excel's documented window structure and object model; it is not Excel itself,
so please report anything that behaves differently in real Excel (with the log file).
