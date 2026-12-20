Workbook Tabs for Excel 1.1.4
=============================

Tabs for your open workbooks in Excel for Windows (Excel 2013 - Microsoft 365,
64-bit or 32-bit): one tab per workbook, right above the grid, in ONE window.

INSTALL / UPDATE
  1. Close Excel.
  2. Double-click Install.cmd (in this folder - extract the zip first).
  3. Start Excel.
  No administrator rights are needed; it installs for your Windows user only.
  If another tab add-in (such as Office Tab) is switched on, the installer
  offers to switch it off so you don't get two tab bars.

UNINSTALL
  Close Excel and double-click Uninstall.cmd.

USING IT
  Click a tab ............... switch to that workbook
  Ctrl+Alt+Right / Left ..... next / previous tab
  Middle-click / x .......... close it (Excel asks to save as usual)
  Drag a tab ................ reorder
  Double-click empty space .. new workbook
  Right-click a tab ......... Close Other Tabs, Close Tabs to the Right, Close All,
                              Save, Save All, Copy Full Path, Open Containing Folder,
                              New Workbook, Move to New Window, Move to Window,
                              Merge All Windows, Options
  Dot on a tab .............. the workbook has unsaved changes
  View tab > Workbook Tabs .. turn the tabs / single-window mode / close buttons on or off

ONE WINDOW, AND TAB GROUPS (single-window mode, on by default)
  All workbooks share one Excel window: clicking a tab swaps the workbook in,
  and the other workbook windows stay hidden (no extra taskbar buttons).
  Want two workbooks side by side? Right-click a tab > Move to New Window.
  Right-click > Move to Window adds a tab to another window;
  Merge All Windows Into This One brings everything back together.

RIBBON MISSING IN A WINDOW? (plain Windows title bar, no ribbon)
  The add-in now shows a workbook window first and activates it afterwards -
  the order in which Excel puts the ribbon back - and checks every window about
  once a second: a window that has lost its ribbon is activated anew, so what
  you copied can still be pasted. You can also right-click any tab > Restore
  Ribbon in This Window. If it still happens, please send the log file (path
  below).

CELLS SHOWING #NAME? WITH =GET.TOOLBAR(7,"Ribbon")?
  Version 1.1.3 could write this formula into the active cell while it repaired
  a ribbon. 1.1.4 does not. Find such cells with Ctrl+F > Options > Within:
  Workbook, Look in: Formulas, find: TOOLBAR - and put the original contents
  back (with AutoSave: File > Info > Version History).

NO TABS?
  Excel > File > Options > Add-ins > Manage: COM Add-ins > Go...
  Make sure "Workbook Tabs for Excel" is ticked. If it is missing there, look
  under Manage: Disabled Items, enable it, and restart Excel.
  Log file: %LOCALAPPDATA%\WorkbookTabs\WorkbookTabs.log
