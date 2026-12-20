// Workbook Tabs for Excel - shared declarations.
// Native COM add-in that shows one tab per open workbook window above the grid.
#pragma once

#ifndef UNICODE
#define UNICODE
#endif
#ifndef _UNICODE
#define _UNICODE
#endif
#ifndef WINVER
#define WINVER 0x0601
#endif
#ifndef _WIN32_WINNT
#define _WIN32_WINNT 0x0601
#endif
#ifndef _WIN32_IE
#define _WIN32_IE 0x0800
#endif
#ifndef WIN32_LEAN_AND_MEAN
#define WIN32_LEAN_AND_MEAN
#endif
#ifndef NOMINMAX
#define NOMINMAX
#endif

#include <windows.h>
#include <windowsx.h>
#include <ole2.h>
#include <oleauto.h>
#include <olectl.h>
#include <ocidl.h>
#include <commctrl.h>
#include <shellapi.h>
#include <shlobj.h>

#include <string>
#include <vector>

#define WT_NAME     L"Workbook Tabs for Excel"
#define WT_PROGID   L"WorkbookTabs.Connect"
#define WT_REGKEY   L"Software\\WorkbookTabs"
#define WT_VERSION  L"1.1.4"
#define WT_CLSID_STR L"{CC654D52-4670-4117-97E4-ED048A962179}"

extern HINSTANCE g_hInst;

extern const CLSID CLSID_WorkbookTabs;
extern const IID IID_IDTExtensibility2;     // {B65AD801-ABAF-11D0-BB8B-00A0C90F2744}
extern const IID IID_IRibbonExtensibility;  // {000C0396-0000-0000-C000-000000000046}
extern const IID DIID_AppEvents;            // {00024413-0000-0000-C000-000000000046}

// Excel Application event DISPIDs (from the Excel type library, AppEvents dispinterface).
enum : DISPID {
    XL_WindowResize = 0x0612,
    XL_WindowActivate = 0x0614,
    XL_WindowDeactivate = 0x0615,
    XL_SheetSelectionChange = 0x0616,
    XL_SheetBeforeDoubleClick = 0x0617,
    XL_SheetBeforeRightClick = 0x0618,
    XL_SheetActivate = 0x0619,
    XL_SheetDeactivate = 0x061A,
    XL_SheetCalculate = 0x061B,
    XL_SheetChange = 0x061C,
    XL_NewWorkbook = 0x061D,
    XL_WorkbookOpen = 0x061F,
    XL_WorkbookActivate = 0x0620,
    XL_WorkbookDeactivate = 0x0621,
    XL_WorkbookBeforeClose = 0x0622,
    XL_WorkbookBeforeSave = 0x0623,
    XL_WorkbookNewSheet = 0x0625,
    XL_WorkbookAddinInstall = 0x0626,
    XL_WorkbookAddinUninstall = 0x0627,
    XL_ProtectedViewWindowOpen = 0x0B57,
    XL_ProtectedViewWindowBeforeEdit = 0x0B59,
    XL_ProtectedViewWindowBeforeClose = 0x0B5A,
    XL_ProtectedViewWindowActivate = 0x0B5D,
    XL_WorkbookAfterSave = 0x0B5F,
};

// Office add-in interfaces, declared here so no Office SDK / type library is needed.
enum ext_ConnectMode {
    ext_cm_AfterStartup = 0, ext_cm_Startup = 1, ext_cm_External = 2,
    ext_cm_CommandLine = 3, ext_cm_Solution = 4, ext_cm_UISetup = 5
};
enum ext_DisconnectMode {
    ext_dm_HostShutdown = 0, ext_dm_UserClosed = 1, ext_dm_UISetupComplete = 2, ext_dm_SolutionClosed = 3
};

struct IDTExtensibility2 : public IDispatch {
    virtual HRESULT STDMETHODCALLTYPE OnConnection(IDispatch* Application, ext_ConnectMode ConnectMode,
                                                   IDispatch* AddInInst, SAFEARRAY** custom) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnDisconnection(ext_DisconnectMode RemoveMode, SAFEARRAY** custom) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnAddInsUpdate(SAFEARRAY** custom) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnStartupComplete(SAFEARRAY** custom) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnBeginShutdown(SAFEARRAY** custom) = 0;
};

struct IRibbonExtensibility : public IDispatch {
    virtual HRESULT STDMETHODCALLTYPE GetCustomUI(BSTR RibbonID, BSTR* RibbonXml) = 0;
};

// ---- logging (log.cpp) ----
void LogInit();
void Log(const wchar_t* fmt, ...);
void LogV(const wchar_t* fmt, ...);   // only written when verbose logging is enabled
std::wstring LogPath();

// ---- settings (settings.cpp) ----
enum ThemeMode { THEME_AUTO = 0, THEME_LIGHT = 1, THEME_DARK = 2 };
struct Settings {
    bool showTabs = true;       // show the tab strip at all
    bool alignWindows = true;   // "single-window mode": switching tabs puts the window in the same place
    bool showClose = true;      // close (x) button on active / hovered tab
    bool dblClickNew = true;    // double-click on empty strip area creates a workbook
    bool verbose = false;       // verbose logging
    int theme = THEME_AUTO;
    bool titleBarSeen = false;  // Excel was seen drawing its own title bars (ribbon check)
    void Load();
    void Save() const;
    void SaveTitleBarSeen() const;
};
extern Settings g_settings;

// ---- misc helpers (settings.cpp) ----
UINT DpiForWindow(HWND hwnd);
inline int Scale(int v, UINT dpi) { return MulDiv(v, (int)dpi, 96); }
bool OfficeUsesDarkTheme(int excelMajor);

// Height of the tab strip at 96 DPI.
const int kStripHeight96 = 30;
