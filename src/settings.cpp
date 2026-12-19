// User settings (HKCU\Software\WorkbookTabs) and small system helpers.
#include "common.h"

Settings g_settings;

static DWORD ReadDword(HKEY root, const wchar_t* sub, const wchar_t* name, DWORD def) {
    DWORD v = 0, cb = sizeof(v), type = 0;
    HKEY k;
    if (RegOpenKeyExW(root, sub, 0, KEY_QUERY_VALUE, &k) != ERROR_SUCCESS) return def;
    LONG r = RegQueryValueExW(k, name, nullptr, &type, reinterpret_cast<BYTE*>(&v), &cb);
    RegCloseKey(k);
    return (r == ERROR_SUCCESS && type == REG_DWORD) ? v : def;
}

static void WriteDword(HKEY root, const wchar_t* sub, const wchar_t* name, DWORD v) {
    HKEY k;
    if (RegCreateKeyExW(root, sub, 0, nullptr, 0, KEY_SET_VALUE, nullptr, &k, nullptr) != ERROR_SUCCESS) return;
    RegSetValueExW(k, name, 0, REG_DWORD, reinterpret_cast<const BYTE*>(&v), sizeof(v));
    RegCloseKey(k);
}

void Settings::Load() {
    showTabs = ReadDword(HKEY_CURRENT_USER, WT_REGKEY, L"ShowTabs", 1) != 0;
    alignWindows = ReadDword(HKEY_CURRENT_USER, WT_REGKEY, L"SingleWindowMode", 1) != 0;
    showClose = ReadDword(HKEY_CURRENT_USER, WT_REGKEY, L"ShowCloseButtons", 1) != 0;
    dblClickNew = ReadDword(HKEY_CURRENT_USER, WT_REGKEY, L"DoubleClickNewWorkbook", 1) != 0;
    verbose = ReadDword(HKEY_CURRENT_USER, WT_REGKEY, L"VerboseLog", 0) != 0;
    DWORD t = ReadDword(HKEY_CURRENT_USER, WT_REGKEY, L"Theme", THEME_AUTO);
    theme = (t <= THEME_DARK) ? (int)t : THEME_AUTO;
    titleBarSeen = ReadDword(HKEY_CURRENT_USER, WT_REGKEY, L"OfficeTitleBarSeen", 0) != 0;
}

void Settings::SaveTitleBarSeen() const {
    WriteDword(HKEY_CURRENT_USER, WT_REGKEY, L"OfficeTitleBarSeen", titleBarSeen ? 1 : 0);
}

void Settings::Save() const {
    WriteDword(HKEY_CURRENT_USER, WT_REGKEY, L"ShowTabs", showTabs ? 1 : 0);
    WriteDword(HKEY_CURRENT_USER, WT_REGKEY, L"SingleWindowMode", alignWindows ? 1 : 0);
    WriteDword(HKEY_CURRENT_USER, WT_REGKEY, L"ShowCloseButtons", showClose ? 1 : 0);
    WriteDword(HKEY_CURRENT_USER, WT_REGKEY, L"DoubleClickNewWorkbook", dblClickNew ? 1 : 0);
    WriteDword(HKEY_CURRENT_USER, WT_REGKEY, L"Theme", (DWORD)theme);
}

UINT DpiForWindow(HWND hwnd) {
    typedef UINT(WINAPI * PFN)(HWND);
    static PFN pGetDpiForWindow =
        reinterpret_cast<PFN>(GetProcAddress(GetModuleHandleW(L"user32.dll"), "GetDpiForWindow"));
    if (pGetDpiForWindow && hwnd) {
        UINT d = pGetDpiForWindow(hwnd);
        if (d) return d;
    }
    HDC dc = GetDC(nullptr);
    int d = dc ? GetDeviceCaps(dc, LOGPIXELSY) : 96;
    if (dc) ReleaseDC(nullptr, dc);
    return d > 0 ? (UINT)d : 96;
}

// Office theme: HKCU\Software\Microsoft\Office\16.0\Common\UI Theme
//   0 = Colorful, 3 = Dark Gray, 4 = Black, 5 = White, 6 = Use system setting.
bool OfficeUsesDarkTheme(int excelMajor) {
    if (g_settings.theme == THEME_DARK) return true;
    if (g_settings.theme == THEME_LIGHT) return false;
    if (excelMajor != 0 && excelMajor < 16) return false;
    DWORD t = ReadDword(HKEY_CURRENT_USER, L"Software\\Microsoft\\Office\\16.0\\Common", L"UI Theme", 0);
    if (t == 3 || t == 4) return true;
    if (t == 6) {
        DWORD light = ReadDword(HKEY_CURRENT_USER,
                                L"Software\\Microsoft\\Windows\\CurrentVersion\\Themes\\Personalize",
                                L"AppsUseLightTheme", 1);
        return light == 0;
    }
    return false;
}
