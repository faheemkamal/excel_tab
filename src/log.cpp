// Small append-only log in %LOCALAPPDATA%\WorkbookTabs\WorkbookTabs.log
#include "common.h"
#include <cstdarg>
#include <cwchar>

static wchar_t g_logPath[MAX_PATH] = L"";

std::wstring LogPath() { return g_logPath; }

void LogInit() {
    if (g_logPath[0]) return;
    wchar_t base[MAX_PATH] = L"";
    if (FAILED(SHGetFolderPathW(nullptr, CSIDL_LOCAL_APPDATA, nullptr, 0, base))) return;
    std::wstring dir = std::wstring(base) + L"\\WorkbookTabs";
    CreateDirectoryW(dir.c_str(), nullptr);
    std::wstring path = dir + L"\\WorkbookTabs.log";
    WIN32_FILE_ATTRIBUTE_DATA fad = {};
    if (GetFileAttributesExW(path.c_str(), GetFileExInfoStandard, &fad) &&
        (fad.nFileSizeHigh != 0 || fad.nFileSizeLow > 512 * 1024)) {
        MoveFileExW(path.c_str(), (path + L".old").c_str(), MOVEFILE_REPLACE_EXISTING);
    }
    lstrcpynW(g_logPath, path.c_str(), MAX_PATH);
}

static void LogWrite(const wchar_t* fmt, va_list ap) {
    wchar_t msg[1024];
    _vsnwprintf(msg, 1023, fmt, ap);
    msg[1023] = 0;
    SYSTEMTIME st;
    GetLocalTime(&st);
    wchar_t line[1200];
    _snwprintf(line, 1199, L"%04u-%02u-%02u %02u:%02u:%02u.%03u [%lu] %ls\r\n",
               st.wYear, st.wMonth, st.wDay, st.wHour, st.wMinute, st.wSecond, st.wMilliseconds,
               GetCurrentProcessId(), msg);
    line[1199] = 0;
    OutputDebugStringW(line);
    if (!g_logPath[0]) return;
    HANDLE f = CreateFileW(g_logPath, FILE_APPEND_DATA, FILE_SHARE_READ | FILE_SHARE_WRITE, nullptr,
                           OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (f == INVALID_HANDLE_VALUE) return;
    char utf8[4096];
    int n = WideCharToMultiByte(CP_UTF8, 0, line, -1, utf8, sizeof(utf8), nullptr, nullptr);
    DWORD written = 0;
    if (n > 1) WriteFile(f, utf8, (DWORD)(n - 1), &written, nullptr);
    CloseHandle(f);
}

void Log(const wchar_t* fmt, ...) {
    va_list ap;
    va_start(ap, fmt);
    LogWrite(fmt, ap);
    va_end(ap);
}

void LogV(const wchar_t* fmt, ...) {
    if (!g_settings.verbose) return;
    va_list ap;
    va_start(ap, fmt);
    LogWrite(fmt, ap);
    va_end(ap);
}
