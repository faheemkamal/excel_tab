# Changelog

Every version is published on the [Releases](https://github.com/faheemkamal/excel_tab/releases)
page with its installer, `WorkbookTabs-<version>.zip`.

## 1.1.4 – 2026-12-20

- **Fixed:** version 1.1.3 could write `=GET.TOOLBAR(7,"Ribbon")` into the active cell (the cell
  shows `#NAME?`) while it repaired a missing ribbon. 1.1.4 never asks Excel anything like that.
  If you used 1.1.3, search your workbooks for it: **Ctrl+F → Options → Within: Workbook, Look
  in: Formulas →** find `TOOLBAR`, and put the original contents back (with AutoSave on:
  **File → Info → Version History**).
- **Fixed:** a workbook switched to with its tab could come up without its ribbon and title bar.
  The add-in now shows the workbook's window first and activates it afterwards – the order in
  which Excel puts the ribbon back.
- **Fixed:** repairing a missing ribbon could cancel what you had copied (the "marching ants").
  Repairs now keep Excel's cut/copy mode.
- The tab that takes the place of a tab moved with **Move to Window** gets its ribbon as well.

## 1.1.3 – 2026-12-19

- The add-in never shows a new workbook window before Excel has finished setting it up.
- A window that shows Windows' plain title bar instead of Office's (no ribbon) is recognised and
  repaired.
- New: right-click a tab → **Restore Ribbon in This Window**.
- The log describes the first few ribbon problems of a session in detail.
- **Known problem, fixed in 1.1.4:** it could write `=GET.TOOLBAR(7,"Ribbon")` into the active
  cell. Please update.

## 1.1.2 – 2026-12-18

- Every workbook window's ribbon is checked about once a second, not only right after a tab
  switch, and repairs continue with growing pauses until Excel can show the ribbon.

## 1.1.1 – 2026-12-18

- A window whose ribbon is not laid out after it was shown again is repaired (resized by one
  pixel and back).

## 1.1.0 – 2026-12-18

- **Ctrl+Alt+Left / Right** switch to the previous / next tab.
- One Excel window per tab group: the other workbook windows are hidden (no extra taskbar
  buttons or Alt+Tab entries), and new or opened workbooks appear as a tab in the current window.
- Right-click a tab: **Move to New Window**, **Move to Window**, **Merge All Windows Into This
  One**. *Close Other Tabs* and *Close All* act on the window the menu was opened in.

## 1.0.0 – 2026-12-18

- First version: a tab for every open workbook right above the grid. Click to switch,
  middle-click or ✕ to close, drag to reorder, double-click the empty part of the bar for a new
  workbook; right-click menu (Close Others, Close All, Save All, Copy Path, Open Folder, …);
  a dot on tabs with unsaved changes; a list of all tabs when they do not fit; dark mode that
  follows the Office theme; switches on the **View** tab. Excel 2013 – Microsoft 365, 64-bit and
  32-bit Office.
