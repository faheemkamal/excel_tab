// Tab model + Excel synchronisation + per-window hosts.
#pragma once
#include "common.h"
#include "disp.h"

struct TabInfo {
    HWND hwnd = nullptr;        // XLMAIN window of this workbook window
    std::wstring caption;       // Window.Caption (falls back to Workbook.Name)
    std::wstring fullName;      // Workbook.FullName
    std::wstring path;          // Workbook.Path ("" = never saved)
    bool saved = true;          // Workbook.Saved
    bool readOnly = false;      // Workbook.ReadOnly
    bool operator==(const TabInfo& o) const {
        return hwnd == o.hwnd && saved == o.saved && readOnly == o.readOnly && caption == o.caption &&
               fullName == o.fullName && path == o.path;
    }
    bool operator!=(const TabInfo& o) const { return !(*this == o); }
};

enum Cmd : int {
    CMD_NONE = 0,
    CMD_ACTIVATE,
    CMD_CLOSE,
    CMD_CLOSE_OTHERS,
    CMD_CLOSE_RIGHT,
    CMD_CLOSE_ALL,
    CMD_SAVE,
    CMD_SAVE_ALL,
    CMD_COPY_PATH,
    CMD_OPEN_FOLDER,
    CMD_NEW,
    CMD_OPT_ALIGN,
    CMD_OPT_CLOSEBTN,
    CMD_OPT_DBLCLICK,
    CMD_OPT_THEME_AUTO,
    CMD_OPT_THEME_LIGHT,
    CMD_OPT_THEME_DARK,
    CMD_HIDE_TABS,
    CMD_SHOW_TABS,
    CMD_ABOUT,
    CMD_MINIMIZE_GROUP,  // internal: a workbook window was minimised in single-window mode
};

// One Host per Excel top-level window (XLMAIN). It subclasses the XLDESK child (the area that
// holds the grid), reserves a band at its top as non-client area, and keeps the tab strip
// window positioned over that band.
class Host {
public:
    explicit Host(HWND frame) : frame_(frame) {}
    bool Attach();
    void Detach();
    void AddRef() { ++refs_; }
    void Release() { if (--refs_ == 0) delete this; }

    HWND Frame() const { return frame_; }
    HWND Desk() const { return desk_; }
    HWND Strip() const { return strip_; }
    bool Dead() const { return dead_; }
    void OnStripDestroyed() { strip_ = nullptr; }

    int ReservedHeight() const;
    void Reposition();
    void FixGrid();

    static HWND FindDesk(HWND frame);

private:
    ~Host() = default;
    void PaintReserved();
    static LRESULT CALLBACK DeskProc(HWND, UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR);

    HWND frame_ = nullptr;
    HWND desk_ = nullptr;
    HWND strip_ = nullptr;
    bool subclassed_ = false;
    bool frameSubclassed_ = false;
    bool dead_ = false;
    bool inFix_ = false;
    bool inRepos_ = false;
    int refs_ = 1;
};

class EventSink;

class Manager {
public:
    bool Start(IDispatch* app);
    void Stop();
    bool Running() const { return running_; }

    void OnStartupComplete();
    void OnExcelEvent(DISPID id);
    void ScheduleSync(UINT delayMs);

    // Commands are queued and executed from the manager's own message window, so the
    // window that asked for them (a strip, which Excel may destroy) is never on the stack.
    void PostCmd(int cmd, HWND target, HWND from);
    void MoveTab(int from, int to);

    void SetOption(int cmd, bool value);
    bool GetOption(int cmd) const;

    const std::vector<TabInfo>& Tabs() const { return tabs_; }
    int IndexOf(HWND h) const;
    const TabInfo* Find(HWND h) const;
    bool Dark() const { return dark_; }
    int ExcelMajor() const { return excelMajor_; }

    void InvalidateStrips(bool relayout);
    void OnStripDestroyed(HWND strip);
    void OnHostDead();
    void OnFrameMinimized(HWND frame);

private:
    struct PendingCmd { int cmd; HWND target; HWND from; };
    struct PendingAlign { HWND hwnd; HWND ref; DWORD when; };

    static LRESULT CALLBACK MsgProc(HWND, UINT, WPARAM, LPARAM);
    void ShowAbout(HWND owner);
    void MinimizeGroup(HWND minimized);
    void SyncNow();
    bool Enumerate(std::vector<TabInfo>& out);
    HWND ActiveHwnd();
    void UpdateHosts();
    Host* FindHost(HWND frame) const;
    void DetachAll();
    void RunPending();
    void Execute(const PendingCmd& c);
    Disp FindWindowObj(HWND frame);
    void SwitchTo(HWND target, HWND from);
    void AlignWindow(HWND target, HWND ref);
    bool CloseWindow(HWND target);
    void SaveWorkbook(HWND target, HWND from);
    void CheckTheme();

    Disp app_;
    IConnectionPoint* cp_ = nullptr;
    DWORD cookie_ = 0;
    EventSink* sink_ = nullptr;
    HWND msgWnd_ = nullptr;
    std::vector<TabInfo> tabs_;
    std::vector<Host*> hosts_;
    std::vector<PendingCmd> pending_;
    std::vector<PendingAlign> pendingAlign_;
    std::vector<std::pair<HWND, int>> attachFailures_;
    int partialCount_ = 0;
    bool running_ = false;
    bool syncing_ = false;
    bool executing_ = false;
    bool syncTimer_ = false;
    bool groupMinimizing_ = false;
    DWORD syncDue_ = 0;
    HWND lastActive_ = nullptr;
    bool dark_ = false;
    int excelMajor_ = 0;
    bool loggedHwndFailure_ = false;
};

extern Manager g_mgr;

// Ribbon (addin.cpp)
void RibbonInvalidate();

// Strip window (strip.cpp)
HWND Strip_Create(HWND frame);
void Strip_Invalidate(HWND strip, bool relayout);

// Test hooks understood by the strip window (used by the test harness only).
#define WM_WT_TEST_COUNT   (WM_APP + 0x50)  // -> number of tabs laid out
#define WM_WT_TEST_TABRECT (WM_APP + 0x51)  // wParam=index, lParam=RECT* (client coords) -> 1 if ok
#define WM_WT_TEST_CAPTION (WM_APP + 0x52)  // wParam=index, lParam=wchar_t[260] -> length
#define WM_WT_TEST_FLAGS   (WM_APP + 0x53)  // wParam=index -> bit0 active, bit1 unsaved, bit2 overflow
