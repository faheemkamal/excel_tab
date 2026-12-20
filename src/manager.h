// Tab model + Excel synchronisation + tab groups + per-window hosts.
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
    int group = 0;              // tab group = one on-screen window (single-window mode)
    bool operator==(const TabInfo& o) const {
        return hwnd == o.hwnd && saved == o.saved && readOnly == o.readOnly && group == o.group &&
               caption == o.caption && fullName == o.fullName && path == o.path;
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
    CMD_GROUP_NEW,     // move the tab into a new window of its own
    CMD_GROUP_MOVE,    // move the tab into the window of group <arg>
    CMD_GROUP_MERGE,   // move every tab into this window
    CMD_PREV_TAB,      // Ctrl+Alt+Left
    CMD_NEXT_TAB,      // Ctrl+Alt+Right
    CMD_OPT_ALIGN,
    CMD_OPT_CLOSEBTN,
    CMD_OPT_DBLCLICK,
    CMD_OPT_THEME_AUTO,
    CMD_OPT_THEME_LIGHT,
    CMD_OPT_THEME_DARK,
    CMD_HIDE_TABS,
    CMD_SHOW_TABS,
    CMD_ABOUT,
    CMD_RESTORE_RIBBON,  // repair the ribbon of the window the menu was opened in
    CMD_ACTIVATED,     // internal: Excel activated a workbook window by itself (Ctrl+Tab, closing, ...)
};

// What the ribbon check found in a workbook window (manager.cpp, "Ribbon health").
enum RibbonKind : int {
    RIBBON_OK = 0,
    RIBBON_NO_TITLEBAR,  // Windows' own title bar shown: Office's title bar and the ribbon are missing
    RIBBON_SQUASHED,     // the grid starts clearly higher than in the other workbook windows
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
    void Stop(bool restoreWindows = true);  // false while Excel itself is exiting
    bool Running() const { return running_; }

    void OnStartupComplete();
    void OnExcelEvent(DISPID id);
    void ScheduleSync(UINT delayMs);

    // Commands are queued and executed from the manager's own message window, so the
    // window that asked for them (a strip, which Excel may destroy) is never on the stack.
    void PostCmd(int cmd, HWND target, HWND from, int arg = 0);
    void MoveTabBefore(HWND moving, HWND before);  // before == nullptr: end of its window

    void SetOption(int cmd, bool value);
    bool GetOption(int cmd) const;

    const std::vector<TabInfo>& Tabs() const { return tabs_; }
    int IndexOf(HWND h) const;
    const TabInfo* Find(HWND h) const;
    bool Dark() const { return dark_; }
    int ExcelMajor() const { return excelMajor_; }

    // Tab groups (single-window mode): every group is one window on screen; the other
    // workbook windows of the group are hidden and take its place when their tab is clicked.
    bool Grouping() const { return g_settings.showTabs && g_settings.alignWindows; }
    void StripTabs(HWND frame, std::vector<HWND>& out) const;  // tabs shown in this window
    int GroupOf(HWND h) const;
    int GroupSize(int id) const;
    struct GroupLabel { int id; std::wstring label; };
    void OtherGroups(HWND frame, std::vector<GroupLabel>& out) const;

    void InvalidateStrips(bool relayout);
    void OnStripDestroyed(HWND strip);
    void OnHostDead();

    // Hooks (host.cpp / manager.cpp)
    void OnFrameActivated(HWND frame);
    void OnFrameMoved(HWND frame);
    void OnFrameUserMove(HWND frame);
    void OnFrameSizeMove(bool inLoop);
    void OnFrameDestroying(HWND frame);
    void OnFrameCreating(HWND frame, CREATESTRUCTW* cs);
    bool OnHotkey(HWND root, bool next);

private:
    struct PendingCmd { int cmd; HWND target; HWND from; int arg; };
    struct GroupInfo {
        int id = 0;
        HWND shown = nullptr;          // the window currently on screen for this group
        WINDOWPLACEMENT place = {};    // where that window is (last known, not minimised)
        RECT rect = {};
        bool maximized = false;
        bool hasPlace = false;
        int goodTop = 0;               // where the grid area starts in a healthy window (ribbon laid out)
        HWND settleHwnd = nullptr;     // a new window Excel may still move: keep it in place
        DWORD settleUntil = 0;
        int settleTries = 0;
    };
    struct Recent { HWND hwnd; DWORD when; };

    static LRESULT CALLBACK MsgProc(HWND, UINT, WPARAM, LPARAM);
    void ShowAbout(HWND owner);
    void SyncNow();
    bool Enumerate(std::vector<TabInfo>& out);
    HWND ActiveHwnd();
    bool ExcelBusy();
    void UpdateHosts();
    Host* FindHost(HWND frame) const;
    void DetachAll();
    void RunPending();
    void Execute(const PendingCmd& c);
    Disp FindWindowObj(HWND frame);
    void ActivateViaExcel(HWND target);
    void SwitchTo(HWND target, HWND from);
    bool CloseWindow(HWND target);
    void SaveWorkbook(HWND target, HWND from);
    void CheckTheme();

    // groups
    void AssignGroups(std::vector<TabInfo>& tabs);
    void Reconcile(HWND active, DWORD now);
    GroupInfo* FindGroup(int id);
    int NewGroup();
    std::vector<HWND> Members(int id) const;
    HWND Neighbor(int id, HWND leaving) const;
    void SetGroup(HWND h, int id, bool toEnd);
    void Snapshot(GroupInfo& g);
    bool AtPlace(HWND w, const GroupInfo& g) const;
    bool MayShow(HWND w) const;
    void PlaceAndShow(HWND w, const GroupInfo& g, const wchar_t* via);
    void ShowNoActivate(HWND w, const GroupInfo& g, const wchar_t* via);
    void ShowQuietly(HWND w, const GroupInfo& g);
    bool SwitchShown(GroupInfo& g, HWND target);
    void HideWindow(HWND h);
    void ShowAllHidden();
    bool IsRecent(HWND h, DWORD now) const;
    bool IsFresh(HWND h, DWORD now) const;
    void StartSettle(int gid, HWND w, DWORD now);
    void ShowActive(HWND h);
    void SplitTab(HWND t);
    void MoveTabToGroup(HWND t, int dst);
    void MergeAll(HWND into);

    // Ribbon health: a workbook window that comes up without its ribbon (and Office's title bar),
    // or with the ribbon area laid out too small, is repaired step by step (see manager.cpp).
    struct LayoutWatch { HWND hwnd; DWORD start; int step; };
    struct Unnudge { HWND hwnd; int cx, cy; bool zoomed; DWORD due; };
    struct Repair { HWND hwnd; int attempts; DWORD nextAt; int kind; bool reported; bool waitLogged; };
    struct WinHistory {  // what happened to a workbook window, for the log
        HWND hwnd = nullptr;
        DWORD created = 0;          // 0: before the add-in started
        DWORD firstVisible = 0;     // first seen on screen
        bool shownFirstByUs = false;
        int shows = 0;              // shown by the add-in
        DWORD lastShown = 0;
        const wchar_t* lastVia = nullptr;
        int hides = 0;              // hidden by the add-in
        int repairs = 0;            // shown again by a ribbon repair
    };
    static int ContentTop(HWND frame);
    bool TitleBarKnown() const;
    bool HasWindowsTitleBar(HWND w) const;
    void LearnTitleBar(HWND w);
    int ExpectedTop(HWND w, HWND* sample);
    int RibbonKind(HWND w, int top, int ref);
    bool IsWatched(HWND w) const;
    void WatchLayout(HWND w);
    void CheckLayouts();
    void CheckRibbons(DWORD now);
    void CheckRibbon(HWND w, DWORD now);
    void RestoreRibbon(HWND w);
    void ReportRibbon(HWND w, int kind, int top, int ref, HWND sample, bool force);
    bool CanRepair();
    bool CutCopyActive();
    HWND FocusWindow();
    void Reactivate(HWND w);
    void Visit(HWND w);
    void Reshow(HWND w);
    void DumpLayout(HWND frame, const wchar_t* label);
    void EnsureLayoutTimer();
    void Nudge(HWND w);
    WinHistory& History(HWND w);
    void NoteShown(HWND w, const wchar_t* via);

    Disp app_;
    IConnectionPoint* cp_ = nullptr;
    DWORD cookie_ = 0;
    EventSink* sink_ = nullptr;
    HWND msgWnd_ = nullptr;
    HHOOK kbdHook_ = nullptr;
    HHOOK cbtHook_ = nullptr;
    std::vector<TabInfo> tabs_;
    std::vector<Host*> hosts_;
    std::vector<PendingCmd> pending_;
    std::vector<GroupInfo> groups_;
    std::vector<HWND> hidden_;                       // windows hidden by us
    std::vector<Recent> recent_;                     // windows that appeared a moment ago
    std::vector<LayoutWatch> layoutWatch_;
    std::vector<Unnudge> unnudge_;
    bool layoutTimer_ = false;
    std::vector<Repair> repairs_;                 // windows whose ribbon is missing, being repaired
    std::vector<std::pair<HWND, int>> verified_;  // layouts taken as intended (repairs changed nothing)
    std::vector<std::pair<HWND, DWORD>> watchAgain_;  // ribbon checks due at a given time
    std::vector<WinHistory> history_;
    int reports_ = 0;                             // detailed ribbon reports written this session
    bool officeTitleBar_ = false;                 // seen this session: Excel draws its own title bars
    HWND restoreCheck_ = nullptr;                 // Restore Ribbon: log the result at restoreDue_
    DWORD restoreDue_ = 0;
    HWND escalate_ = nullptr;                     // Restore Ribbon: show the window again if still needed
    DWORD escalateDue_ = 0;
    HWND focusWnd_ = nullptr;                     // hidden window that holds the activation for an instant
    HWND awaitHwnd_ = nullptr;                    // active window Excel has not shown yet
    DWORD awaitSince_ = 0;
    bool sizeMove_ = false;                       // the user is moving / sizing an Excel window
    std::vector<std::pair<HWND, int>> createdIn_;    // new window -> group it was created for
    std::vector<std::pair<HWND, int>> attachFailures_;
    std::vector<std::pair<HWND, std::vector<DWORD>>> hideLog_;  // to detect fighting with Excel
    std::vector<HWND> unmanaged_;                    // windows we stopped hiding
    int nextGroup_ = 1;
    int partialCount_ = 0;
    bool running_ = false;
    bool syncing_ = false;
    bool executing_ = false;
    bool syncTimer_ = false;
    bool synced_ = false;  // first enumeration done (windows found later are "new")
    bool placing_ = false;
    DWORD syncDue_ = 0;
    HWND lastActive_ = nullptr;
    bool dark_ = false;
    int excelMajor_ = 0;
    bool loggedHwndFailure_ = false;
    bool loggedHiddenVisible_ = false;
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
#define WM_WT_TEST_CMD     (WM_APP + 0x54)  // wParam=MAKEWPARAM(cmd, tab index), lParam=arg: run a menu command
#define WM_WT_TEST_GROUP   (WM_APP + 0x55)  // -> group id of this window (0 = none)
