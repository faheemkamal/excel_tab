#include "manager.h"
#include <algorithm>
#include <cstring>

Manager g_mgr;

namespace {
const wchar_t kMsgClass[] = L"WorkbookTabsMsgWnd";
const UINT_PTR TIMER_SYNC = 1;
const UINT_PTR TIMER_POLL = 2;
const UINT_PTR TIMER_LAYOUT = 3;
const UINT WM_WT_RUNCMDS = WM_APP + 1;
const UINT WM_WT_CLEANUP = WM_APP + 2;
const DWORD kRecentMs = 1500;   // a new window may stay on screen this long before it is activated
const DWORD kSettleMs = 1000;   // keep a newly shown window in its group's place (Excel may move it once)
const HRESULT XL_E_BUSY = (HRESULT)0x800AC472;  // Excel is busy, e.g. a cell is being edited

bool IsUrl(const std::wstring& s) {
    return _wcsnicmp(s.c_str(), L"http://", 7) == 0 || _wcsnicmp(s.c_str(), L"https://", 8) == 0;
}

void CopyText(HWND owner, const std::wstring& text) {
    if (!OpenClipboard(owner)) return;
    EmptyClipboard();
    size_t bytes = (text.size() + 1) * sizeof(wchar_t);
    HGLOBAL g = GlobalAlloc(GMEM_MOVEABLE, bytes);
    if (g) {
        void* p = GlobalLock(g);
        if (p) {
            memcpy(p, text.c_str(), bytes);
            GlobalUnlock(g);
            if (!SetClipboardData(CF_UNICODETEXT, g)) GlobalFree(g);
        } else {
            GlobalFree(g);
        }
    }
    CloseClipboard();
}

void OpenFolder(const std::wstring& fullName, const std::wstring& dir) {
    if (fullName.empty() || IsUrl(fullName)) return;
    LPITEMIDLIST pidl = ILCreateFromPathW(fullName.c_str());
    if (pidl) {
        HRESULT hr = SHOpenFolderAndSelectItems(pidl, 0, nullptr, 0);
        ILFree(pidl);
        if (SUCCEEDED(hr)) return;
    }
    if (!dir.empty()) ShellExecuteW(nullptr, L"open", dir.c_str(), nullptr, nullptr, SW_SHOWNORMAL);
}

// No show/hide animation for workbook windows, so switching tabs is instant.
void DisableTransitions(HWND h) {
    typedef HRESULT(WINAPI * PFN)(HWND, DWORD, LPCVOID, DWORD);
    static PFN pSet = [] {
        HMODULE m = GetModuleHandleW(L"dwmapi.dll");
        if (!m) m = LoadLibraryExW(L"dwmapi.dll", nullptr, LOAD_LIBRARY_SEARCH_SYSTEM32);
        return m ? reinterpret_cast<PFN>(GetProcAddress(m, "DwmSetWindowAttribute")) : nullptr;
    }();
    if (pSet && h) {
        BOOL on = TRUE;
        pSet(h, 3 /* DWMWA_TRANSITIONS_FORCEDISABLED */, &on, sizeof(on));
    }
}

// Ctrl+Alt+Left / Ctrl+Alt+Right: previous / next tab.
LRESULT CALLBACK KeyboardProc(int code, WPARAM vk, LPARAM lp) {
    if (code == HC_ACTION && !(lp & 0x80000000) && (vk == VK_LEFT || vk == VK_RIGHT) &&
        (GetKeyState(VK_CONTROL) & 0x8000) && (GetKeyState(VK_MENU) & 0x8000) && !(GetKeyState(VK_SHIFT) & 0x8000) &&
        !(GetKeyState(VK_LWIN) & 0x8000) && !(GetKeyState(VK_RWIN) & 0x8000)) {
        HWND focus = GetFocus();
        HWND root = GetAncestor(focus ? focus : GetActiveWindow(), GA_ROOT);
        try {
            if (root && g_mgr.OnHotkey(root, vk == VK_RIGHT)) return 1;  // handled: Excel does not see it
        } catch (...) {
        }
    }
    return CallNextHookEx(nullptr, code, vk, lp);
}

// Puts a new Excel window where its tab group is before it is ever shown (no flashing).
LRESULT CALLBACK CbtProc(int code, WPARAM wp, LPARAM lp) {
    if (code == HCBT_CREATEWND && lp) {
        CBT_CREATEWNDW* c = reinterpret_cast<CBT_CREATEWNDW*>(lp);
        if (c->lpcs && !(c->lpcs->style & WS_CHILD)) {
            wchar_t cls[16] = L"";
            if (GetClassNameW(reinterpret_cast<HWND>(wp), cls, 16) && !lstrcmpW(cls, L"XLMAIN")) {
                try {
                    g_mgr.OnFrameCreating(reinterpret_cast<HWND>(wp), c->lpcs);
                } catch (...) {
                }
            }
        }
    }
    return CallNextHookEx(nullptr, code, wp, lp);
}
}  // namespace

// ---------------------------------------------------------------------------------------------
// Excel AppEvents sink. Every interesting event just schedules a (debounced) resync.
class EventSink : public IDispatch {
public:
    explicit EventSink(Manager* m) : mgr_(m) {}
    void Disconnect() { mgr_ = nullptr; }

    STDMETHODIMP QueryInterface(REFIID riid, void** ppv) override {
        if (!ppv) return E_POINTER;
        if (IsEqualIID(riid, IID_IUnknown) || IsEqualIID(riid, IID_IDispatch) || IsEqualIID(riid, DIID_AppEvents)) {
            *ppv = static_cast<IDispatch*>(this);
            AddRef();
            return S_OK;
        }
        *ppv = nullptr;
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() override { return (ULONG)InterlockedIncrement(&refs_); }
    STDMETHODIMP_(ULONG) Release() override {
        LONG r = InterlockedDecrement(&refs_);
        if (r == 0) delete this;
        return (ULONG)r;
    }
    STDMETHODIMP GetTypeInfoCount(UINT* n) override { if (n) *n = 0; return S_OK; }
    STDMETHODIMP GetTypeInfo(UINT, LCID, ITypeInfo** t) override { if (t) *t = nullptr; return E_NOTIMPL; }
    STDMETHODIMP GetIDsOfNames(REFIID, LPOLESTR*, UINT, LCID, DISPID*) override { return E_NOTIMPL; }
    STDMETHODIMP Invoke(DISPID id, REFIID, LCID, WORD, DISPPARAMS*, VARIANT* result, EXCEPINFO*, UINT*) override {
        if (result) VariantInit(result);
        try {
            if (mgr_) mgr_->OnExcelEvent(id);
        } catch (...) {
        }
        return S_OK;
    }

private:
    virtual ~EventSink() = default;
    LONG refs_ = 1;
    Manager* mgr_;
};

// ---------------------------------------------------------------------------------------------
bool Manager::Start(IDispatch* app) {
    if (running_) return true;
    app_ = Disp(app);
    std::wstring ver = app_.GetStr(L"Version");
    excelMajor_ = _wtoi(ver.c_str());
    long build = app_.GetLong(L"Build", 0);
    Log(L"%ls %ls (%d-bit) loaded into Excel %ls, build %ld", WT_NAME, WT_VERSION, (int)(sizeof(void*) * 8),
        ver.c_str(), build);
    if (excelMajor_ != 0 && excelMajor_ < 15) {
        Log(L"Excel 2013 or newer is required; the add-in stays idle.");
        app_.reset();
        return false;
    }

    static bool registered = false;
    if (!registered) {
        WNDCLASSEXW wc = {};
        wc.cbSize = sizeof(wc);
        wc.lpfnWndProc = MsgProc;
        wc.hInstance = g_hInst;
        wc.lpszClassName = kMsgClass;
        registered = RegisterClassExW(&wc) != 0 || GetLastError() == ERROR_CLASS_ALREADY_EXISTS;
    }
    // Create the message window per-monitor DPI aware: window positions computed while handling
    // its messages are then in physical pixels on every monitor.
    typedef HANDLE(WINAPI * PFN_SetThreadCtx)(HANDLE);
    static PFN_SetThreadCtx pSetCtx = reinterpret_cast<PFN_SetThreadCtx>(
        GetProcAddress(GetModuleHandleW(L"user32.dll"), "SetThreadDpiAwarenessContext"));
    HANDLE oldCtx = pSetCtx ? pSetCtx(reinterpret_cast<HANDLE>(static_cast<INT_PTR>(-4))) : nullptr;  // PMv2
    msgWnd_ = CreateWindowExW(0, kMsgClass, L"", 0, 0, 0, 0, 0, HWND_MESSAGE, nullptr, g_hInst, nullptr);
    if (oldCtx) pSetCtx(oldCtx);
    if (!msgWnd_) {
        Log(L"Could not create the message window (error %lu)", GetLastError());
        app_.reset();
        return false;
    }
    SetWindowLongPtrW(msgWnd_, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(this));

    IConnectionPointContainer* cpc = nullptr;
    if (SUCCEEDED(app_.get()->QueryInterface(IID_IConnectionPointContainer, reinterpret_cast<void**>(&cpc))) && cpc) {
        if (SUCCEEDED(cpc->FindConnectionPoint(DIID_AppEvents, &cp_)) && cp_) {
            sink_ = new EventSink(this);
            HRESULT hr = cp_->Advise(sink_, &cookie_);
            if (FAILED(hr)) {
                Log(L"Subscribing to Excel events failed (0x%08lX)", (unsigned long)hr);
                cookie_ = 0;
            }
        }
        cpc->Release();
    }
    if (!cookie_) Log(L"Excel events are unavailable; using polling only.");

    // Thread-local hooks on Excel's UI thread (no DLL injection): keyboard shortcuts, and
    // placing new Excel windows where their tab group is.
    kbdHook_ = SetWindowsHookExW(WH_KEYBOARD, KeyboardProc, nullptr, GetCurrentThreadId());
    cbtHook_ = SetWindowsHookExW(WH_CBT, CbtProc, nullptr, GetCurrentThreadId());
    if (!kbdHook_ || !cbtHook_) Log(L"Installing hooks failed (error %lu)", GetLastError());

    running_ = true;
    synced_ = false;
    CheckTheme();
    SetTimer(msgWnd_, TIMER_POLL, 1000, nullptr);
    ScheduleSync(0);
    return true;
}

void Manager::Stop(bool restoreWindows) {
    bool was = running_;
    running_ = false;
    if (kbdHook_) UnhookWindowsHookEx(kbdHook_);
    if (cbtHook_) UnhookWindowsHookEx(cbtHook_);
    kbdHook_ = cbtHook_ = nullptr;
    if (cp_) {
        if (cookie_) cp_->Unadvise(cookie_);
        cp_->Release();
        cp_ = nullptr;
    }
    cookie_ = 0;
    if (sink_) {
        sink_->Disconnect();
        sink_->Release();
        sink_ = nullptr;
    }
    if (restoreWindows) ShowAllHidden();  // never leave a workbook window invisible
    hidden_.clear();
    DetachAll();
    if (msgWnd_) {
        KillTimer(msgWnd_, TIMER_SYNC);
        KillTimer(msgWnd_, TIMER_POLL);
        KillTimer(msgWnd_, TIMER_LAYOUT);
        SetWindowLongPtrW(msgWnd_, GWLP_USERDATA, 0);
        DestroyWindow(msgWnd_);
        msgWnd_ = nullptr;
    }
    syncTimer_ = false;
    layoutTimer_ = false;
    layoutWatch_.clear();
    unnudge_.clear();
    repairs_.clear();
    verified_.clear();
    watchAgain_.clear();
    history_.clear();
    reports_ = 0;
    officeTitleBar_ = false;
    restoreCheck_ = nullptr;
    escalate_ = nullptr;
    awaitHwnd_ = nullptr;
    if (focusWnd_) DestroyWindow(focusWnd_);
    focusWnd_ = nullptr;
    sizeMove_ = false;
    tabs_.clear();
    pending_.clear();
    groups_.clear();
    recent_.clear();
    createdIn_.clear();
    attachFailures_.clear();
    hideLog_.clear();
    unmanaged_.clear();
    lastActive_ = nullptr;
    app_.reset();
    if (was) Log(L"Disconnected.");
}

void Manager::OnStartupComplete() { ScheduleSync(0); }

void Manager::OnExcelEvent(DISPID id) {
    switch (id) {
    case XL_SheetChange:
        ScheduleSync(250);  // only the "unsaved" dot can change
        break;
    case XL_NewWorkbook:
    case XL_WorkbookOpen:
    case XL_WindowActivate:
    case XL_WindowDeactivate:
    case XL_WorkbookActivate:
    case XL_WorkbookDeactivate:
    case XL_WorkbookAfterSave:
    case XL_WorkbookAddinInstall:
    case XL_WorkbookAddinUninstall:
    case XL_ProtectedViewWindowOpen:
    case XL_ProtectedViewWindowBeforeClose:
    case XL_ProtectedViewWindowBeforeEdit:
    case XL_ProtectedViewWindowActivate:
        ScheduleSync(15);
        break;
    case XL_WorkbookBeforeClose:
    case XL_WorkbookBeforeSave:
        ScheduleSync(100);
        break;
    default:
        break;  // selection changes, calculation, ... are irrelevant
    }
}

void Manager::ScheduleSync(UINT delayMs) {
    if (!running_ || !msgWnd_) return;
    DWORD due = GetTickCount() + delayMs;
    if (syncTimer_ && (LONG)(due - syncDue_) >= 0) return;  // an earlier sync is already queued
    syncDue_ = due;
    syncTimer_ = true;
    SetTimer(msgWnd_, TIMER_SYNC, delayMs ? delayMs : USER_TIMER_MINIMUM, nullptr);
}

LRESULT CALLBACK Manager::MsgProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    Manager* m = reinterpret_cast<Manager*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    try {
        if (m && m->running_) {
            switch (msg) {
            case WM_TIMER:
                if (wp == TIMER_SYNC) {
                    KillTimer(hwnd, TIMER_SYNC);
                    m->syncTimer_ = false;
                    m->SyncNow();
                    return 0;
                }
                if (wp == TIMER_POLL) {
                    m->CheckTheme();
                    m->SyncNow();
                    return 0;
                }
                if (wp == TIMER_LAYOUT) {
                    m->CheckLayouts();
                    return 0;
                }
                break;
            case WM_WT_RUNCMDS:
                m->RunPending();
                return 0;
            case WM_WT_CLEANUP:
                m->ScheduleSync(0);
                return 0;
            }
        }
    } catch (...) {
        Log(L"Unexpected exception in message handler %u", msg);
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

// ---------------------------------------------------------------------------------------------
// Synchronisation with the Excel object model.

bool Manager::Enumerate(std::vector<TabInfo>& out) {
    HRESULT hr = S_OK;
    Disp wbs = app_.GetObj(L"Workbooks", &hr);
    if (!wbs) return false;  // typically Excel is in cell-edit mode; try again later
    long n = wbs.GetLong(L"Count", -1, &hr);
    if (n < 0) return false;
    bool partial = false;
    for (long i = 1; i <= n; ++i) {
        Disp wb = wbs.Item(i, &hr);
        if (!wb) { partial = true; continue; }
        TabInfo base;
        std::wstring name = wb.GetStr(L"Name");
        base.fullName = wb.GetStr(L"FullName");
        base.path = wb.GetStr(L"Path");
        base.saved = wb.GetBool(L"Saved", true);
        base.readOnly = wb.GetBool(L"ReadOnly", false);
        Disp wins = wb.GetObj(L"Windows", &hr);
        if (!wins) { partial = true; continue; }
        long wn = wins.GetLong(L"Count", 0);
        for (long j = 1; j <= wn; ++j) {
            Disp w = wins.Item(j);
            if (!w) { partial = true; continue; }
            HRESULT hh = S_OK;
            HWND h = w.GetHwnd(L"Hwnd", &hh);
            if (!h) {
                if (!loggedHwndFailure_) {
                    Log(L"Window.Hwnd is not available (0x%08lX); Excel 2013 or newer is required.", (unsigned long)hh);
                    loggedHwndFailure_ = true;
                }
                continue;
            }
            if (!IsWindow(h)) continue;
            if (!w.GetBool(L"Visible", true)) {
                // Hidden in Excel (View > Hide, PERSONAL.XLSB): no tab - unless we hid it ourselves.
                if (std::find(hidden_.begin(), hidden_.end(), h) == hidden_.end()) continue;
                if (!loggedHiddenVisible_) {
                    LogV(L"Excel reports windows hidden by the add-in as invisible");
                    loggedHiddenVisible_ = true;
                }
            }
            bool dup = false;
            for (const TabInfo& t : out)
                if (t.hwnd == h) { dup = true; break; }
            if (dup) continue;
            TabInfo t = base;
            t.hwnd = h;
            t.caption = w.GetStr(L"Caption");
            if (t.caption.empty()) t.caption = name;
            out.push_back(std::move(t));
        }
    }
    // A partial enumeration usually means a workbook is half-way through opening or closing.
    // Skip it (to avoid tabs flickering in and out) unless it keeps happening.
    if (partial && ++partialCount_ < 3) return false;
    partialCount_ = 0;
    return true;
}

HWND Manager::ActiveHwnd() {
    Disp aw = app_.GetObj(L"ActiveWindow");
    return aw ? aw.GetHwnd(L"Hwnd") : nullptr;
}

// True while Excel cannot take commands, e.g. while a cell is being edited.
bool Manager::ExcelBusy() {
    HRESULT hr = S_OK;
    bool ready = app_.GetBool(L"Ready", true, &hr);
    if (hr == XL_E_BUSY) return true;
    return SUCCEEDED(hr) && !ready;
}

void Manager::SyncNow() {
    if (!running_ || syncing_) return;
    syncing_ = true;
    std::vector<TabInfo> found;
    if (!Enumerate(found)) {
        syncing_ = false;
        return;
    }
    DWORD now = GetTickCount();
    // Keep the user's tab order and groups; append windows we have not seen before.
    std::vector<TabInfo> merged;
    merged.reserve(found.size());
    for (const TabInfo& t : tabs_)
        for (TabInfo& f : found)
            if (f.hwnd == t.hwnd) {
                f.group = t.group;
                merged.push_back(f);
                break;
            }
    for (TabInfo& f : found) {
        bool known = false;
        for (const TabInfo& m : merged)
            if (m.hwnd == f.hwnd) { known = true; break; }
        if (!known) {
            f.group = 0;
            merged.push_back(f);
            if (synced_) recent_.push_back({ f.hwnd, now });
        }
    }
    history_.erase(std::remove_if(history_.begin(), history_.end(), [](const WinHistory& h) { return !IsWindow(h.hwnd); }),
                   history_.end());
    for (const TabInfo& t : merged) {
        if (!IsWindowVisible(t.hwnd)) continue;
        WinHistory& h = History(t.hwnd);
        if (h.firstVisible) continue;
        h.firstVisible = now;  // Excel has shown it (the add-in notes the windows it shows itself)
        if (synced_) recent_.push_back({ t.hwnd, now });  // a new window: leave it on screen for a moment
    }
    synced_ = true;

    recent_.erase(std::remove_if(recent_.begin(), recent_.end(),
                                 [now](const Recent& r) { return now - r.when > kRecentMs || !IsWindow(r.hwnd); }),
                  recent_.end());
    hidden_.erase(std::remove_if(hidden_.begin(), hidden_.end(), [](HWND h) { return !IsWindow(h); }), hidden_.end());
    unmanaged_.erase(std::remove_if(unmanaged_.begin(), unmanaged_.end(), [](HWND h) { return !IsWindow(h); }),
                     unmanaged_.end());
    hideLog_.erase(std::remove_if(hideLog_.begin(), hideLog_.end(),
                                  [](const std::pair<HWND, std::vector<DWORD>>& e) { return !IsWindow(e.first); }),
                   hideLog_.end());

    if (Grouping()) {
        AssignGroups(merged);
    } else {
        for (TabInfo& t : merged) t.group = 0;
        groups_.clear();
    }
    createdIn_.erase(std::remove_if(createdIn_.begin(), createdIn_.end(),
                                    [&merged](const std::pair<HWND, int>& c) {
                                        if (!IsWindow(c.first)) return true;
                                        for (const TabInfo& t : merged)
                                            if (t.hwnd == c.first) return true;  // assigned
                                        return false;
                                    }),
                     createdIn_.end());
    bool changed = merged != tabs_;
    tabs_.swap(merged);

    HWND active = ActiveHwnd();
    // While Excel itself is hidden (Application.Visible = False, e.g. by a macro) leave windows alone.
    if (Grouping() && app_.GetBool(L"Visible", true)) Reconcile(active, now);
    if (active && IndexOf(active) >= 0) lastActive_ = active;

    UpdateHosts();
    if (changed) InvalidateStrips(true);
    CheckRibbons(now);
    syncing_ = false;
}

int Manager::IndexOf(HWND h) const {
    for (size_t i = 0; i < tabs_.size(); ++i)
        if (tabs_[i].hwnd == h) return (int)i;
    return -1;
}

const TabInfo* Manager::Find(HWND h) const {
    int i = IndexOf(h);
    return i >= 0 ? &tabs_[i] : nullptr;
}

Host* Manager::FindHost(HWND frame) const {
    for (Host* h : hosts_)
        if (h->Frame() == frame) return h;
    return nullptr;
}

void Manager::UpdateHosts() {
    for (size_t i = 0; i < hosts_.size();) {
        Host* h = hosts_[i];
        bool keep = g_settings.showTabs && !h->Dead() && IsWindow(h->Frame()) && IndexOf(h->Frame()) >= 0 &&
                    h->Strip() != nullptr;
        if (!keep) {
            hosts_.erase(hosts_.begin() + i);
            h->Detach();
            h->Release();
        } else {
            ++i;
        }
    }
    attachFailures_.erase(std::remove_if(attachFailures_.begin(), attachFailures_.end(),
                                         [](const std::pair<HWND, int>& f) { return !IsWindow(f.first); }),
                          attachFailures_.end());
    if (!g_settings.showTabs) return;
    for (size_t k = 0; k < tabs_.size(); ++k) {
        HWND frame = tabs_[k].hwnd;
        if (FindHost(frame)) continue;
        if (GetWindowThreadProcessId(frame, nullptr) != GetCurrentThreadId()) continue;
        std::pair<HWND, int>* failure = nullptr;
        for (auto& f : attachFailures_)
            if (f.first == frame) failure = &f;
        if (failure && failure->second >= 10) continue;
        Host* h = new Host(frame);
        if (h->Attach()) {
            hosts_.push_back(h);
            DisableTransitions(frame);
            LogV(L"Tabs attached to window %p (%ls)", frame, tabs_[k].caption.c_str());
        } else {
            h->Detach();
            h->Release();
            if (failure) {
                if (++failure->second == 10)
                    Log(L"Giving up on window %p (%ls): could not attach the tab bar", frame, tabs_[k].caption.c_str());
            } else {
                attachFailures_.push_back({ frame, 1 });
            }
        }
    }
}

void Manager::DetachAll() {
    std::vector<Host*> hs;
    hs.swap(hosts_);
    for (Host* h : hs) {
        h->Detach();
        h->Release();
    }
}

void Manager::InvalidateStrips(bool relayout) {
    for (Host* h : hosts_)
        if (h->Strip()) Strip_Invalidate(h->Strip(), relayout);
}

void Manager::OnStripDestroyed(HWND strip) {
    for (Host* h : hosts_)
        if (h->Strip() == strip) h->OnStripDestroyed();
    ScheduleSync(50);
}

void Manager::OnHostDead() {
    if (msgWnd_) PostMessageW(msgWnd_, WM_WT_CLEANUP, 0, 0);
}

void Manager::CheckTheme() {
    bool d = OfficeUsesDarkTheme(excelMajor_);
    if (d != dark_) {
        dark_ = d;
        InvalidateStrips(false);
    }
}

void Manager::MoveTabBefore(HWND moving, HWND before) {
    int from = IndexOf(moving);
    if (from < 0 || moving == before) return;
    TabInfo t = tabs_[from];
    tabs_.erase(tabs_.begin() + from);
    int to = before ? IndexOf(before) : -1;
    if (to < 0) {  // after the last tab of the same window
        to = (int)tabs_.size();
        for (int i = (int)tabs_.size() - 1; i >= 0; --i)
            if (!Grouping() || tabs_[i].group == t.group) { to = i + 1; break; }
    }
    tabs_.insert(tabs_.begin() + to, t);
    InvalidateStrips(true);
}

// ---------------------------------------------------------------------------------------------
// Tab groups. In single-window mode every group is one window on screen: the workbook windows
// of a group share one position and only the selected one is visible; the others are hidden
// (no taskbar button, not in Alt+Tab) until their tab is clicked.

Manager::GroupInfo* Manager::FindGroup(int id) {
    for (GroupInfo& g : groups_)
        if (g.id == id) return &g;
    return nullptr;
}

int Manager::NewGroup() {
    GroupInfo g;
    g.id = nextGroup_++;
    groups_.push_back(g);
    return g.id;
}

int Manager::GroupOf(HWND h) const {
    int i = IndexOf(h);
    return i >= 0 ? tabs_[i].group : 0;
}

int Manager::GroupSize(int id) const {
    int n = 0;
    for (const TabInfo& t : tabs_)
        if (t.group == id) ++n;
    return n;
}

std::vector<HWND> Manager::Members(int id) const {
    std::vector<HWND> m;
    for (const TabInfo& t : tabs_)
        if (t.group == id) m.push_back(t.hwnd);
    return m;
}

// The add-in shows a window only if it is on screen already or the add-in hid it itself. A window
// Excel has not shown yet is still being set up (showing it early can leave it without its ribbon
// and title bar), and a window Excel has hidden itself is Excel's business.
bool Manager::MayShow(HWND w) const {
    return IsWindow(w) && (IsWindowVisible(w) || std::find(hidden_.begin(), hidden_.end(), w) != hidden_.end());
}

void Manager::NoteShown(HWND w, const wchar_t* via) {
    WinHistory& h = History(w);
    DWORD now = GetTickCount();
    if (!h.firstVisible) {
        h.firstVisible = now;
        h.shownFirstByUs = true;
    }
    h.shows++;
    h.lastShown = now;
    h.lastVia = via;
}

HWND Manager::Neighbor(int id, HWND leaving) const {
    std::vector<HWND> m;
    for (HWND h : Members(id))
        if (h == leaving || MayShow(h)) m.push_back(h);
    auto it = std::find(m.begin(), m.end(), leaving);
    if (it == m.end()) return m.empty() ? nullptr : m.front();
    if (it + 1 != m.end()) return *(it + 1);
    if (it != m.begin()) return *(it - 1);
    return nullptr;
}

void Manager::SetGroup(HWND h, int id, bool toEnd) {
    int i = IndexOf(h);
    if (i < 0) return;
    tabs_[i].group = id;
    if (!toEnd) return;
    TabInfo t = tabs_[i];
    tabs_.erase(tabs_.begin() + i);
    int to = (int)tabs_.size();
    for (int k = (int)tabs_.size() - 1; k >= 0; --k)
        if (tabs_[k].group == id) { to = k + 1; break; }
    tabs_.insert(tabs_.begin() + to, t);
}

void Manager::StripTabs(HWND frame, std::vector<HWND>& out) const {
    out.clear();
    int gid = Grouping() ? GroupOf(frame) : 0;
    for (const TabInfo& t : tabs_)
        if (!gid || t.group == gid) out.push_back(t.hwnd);
}

void Manager::OtherGroups(HWND frame, std::vector<GroupLabel>& out) const {
    out.clear();
    if (!Grouping()) return;
    int mine = GroupOf(frame);
    for (const GroupInfo& g : groups_) {
        if (g.id == mine) continue;
        std::vector<HWND> m = Members(g.id);
        if (m.empty()) continue;
        HWND head = (g.shown && GroupOf(g.shown) == g.id) ? g.shown : m.front();
        const TabInfo* t = Find(head);
        std::wstring label = t ? t->caption : std::wstring(L"Window");
        if (m.size() > 1) label += L"  (+" + std::to_wstring(m.size() - 1) + L" more)";
        out.push_back({ g.id, label });
    }
}

bool Manager::IsRecent(HWND h, DWORD now) const {
    for (const Recent& r : recent_)
        if (r.hwnd == h && now - r.when <= kRecentMs) return true;
    return false;
}

// A window Excel has only just opened (or not shown yet): Excel may still move it.
bool Manager::IsFresh(HWND h, DWORD now) const {
    if (IsRecent(h, now)) return true;
    for (const WinHistory& x : history_)
        if (x.hwnd == h) return !x.firstVisible || now - x.firstVisible <= kRecentMs;
    return false;
}

// Keeps a window Excel has just opened in its group's place for a moment (Excel may move it once).
void Manager::StartSettle(int gid, HWND w, DWORD now) {
    if (GroupInfo* g = FindGroup(gid)) {
        g->settleHwnd = w;
        g->settleUntil = now + kSettleMs;
        g->settleTries = 0;
    }
}

void Manager::Snapshot(GroupInfo& g) {
    HWND w = g.shown;
    if (!w || !IsWindow(w) || !IsWindowVisible(w) || IsIconic(w)) return;
    WINDOWPLACEMENT p = {};
    p.length = sizeof(p);
    if (!GetWindowPlacement(w, &p)) return;
    g.place = p;
    GetWindowRect(w, &g.rect);
    g.maximized = IsZoomed(w) != FALSE;
    g.hasPlace = true;
    int top = ContentTop(w);
    if (top > 0) {
        // Never learn the reference from a window whose ribbon seems to be missing (unless that
        // layout was taken as intended after repairs changed nothing).
        bool accepted = false;
        for (const std::pair<HWND, int>& v : verified_)
            if (v.first == w && v.second == top) accepted = true;
        if (g.goodTop == 0 || top + Scale(24, DpiForWindow(w)) >= g.goodTop || accepted) g.goodTop = top;
    }
}

bool Manager::AtPlace(HWND w, const GroupInfo& g) const {
    if (!g.hasPlace) return true;
    if (IsIconic(w)) return false;
    if (g.maximized)
        return IsZoomed(w) && MonitorFromWindow(w, MONITOR_DEFAULTTONEAREST) ==
                                  MonitorFromRect(&g.rect, MONITOR_DEFAULTTONEAREST);
    if (IsZoomed(w)) return false;
    RECT r;
    GetWindowRect(w, &r);
    return EqualRect(&r, &g.rect) != FALSE;
}

// Shows (and activates) a window exactly where its group is. A hidden window is first put on
// screen without being activated, and activated once it is visible: Excel sets up a window's
// ribbon (and Office's title bar) when the window is activated while Excel knows that it is on
// screen. Showing and activating it in one step - Windows activates a window half-way through
// showing it - left windows without their ribbon.
void Manager::PlaceAndShow(HWND w, const GroupInfo& g, const wchar_t* via) {
    if (!MayShow(w)) {
        LogV(L"Not showing window %p (%ls): Excel has not shown it yet", w, via);
        return;
    }
    bool wasVisible = IsWindowVisible(w) != FALSE;
    bool wasIconic = IsIconic(w) != FALSE;
    bool activeBefore = GetActiveWindow() == w;  // Excel activated it while it was hidden
    placing_ = true;
    DisableTransitions(w);
    if (!wasVisible) ShowQuietly(w, g);
    if (g.hasPlace) {
        if (g.maximized) {
            HMONITOR want = MonitorFromRect(&g.rect, MONITOR_DEFAULTTONEAREST);
            if (MonitorFromWindow(w, MONITOR_DEFAULTTONEAREST) != want) {
                MONITORINFO mi = {};
                mi.cbSize = sizeof(mi);
                if (GetMonitorInfoW(want, &mi)) {
                    if (IsZoomed(w) || IsIconic(w)) ShowWindow(w, SW_SHOWNOACTIVATE);
                    SetWindowPos(w, nullptr, mi.rcWork.left, mi.rcWork.top, mi.rcWork.right - mi.rcWork.left,
                                 mi.rcWork.bottom - mi.rcWork.top, SWP_NOZORDER | SWP_NOACTIVATE);
                }
            }
            if (!IsZoomed(w)) ShowWindow(w, SW_MAXIMIZE);  // it is on screen: activating it here is fine
        } else {
            if (IsZoomed(w) || IsIconic(w)) {
                WINDOWPLACEMENT p = g.place;
                p.length = sizeof(p);
                p.flags = 0;
                p.showCmd = SW_SHOWNOACTIVATE;
                SetWindowPlacement(w, &p);
            }
            RECT r;
            GetWindowRect(w, &r);
            if (!EqualRect(&r, &g.rect))
                SetWindowPos(w, nullptr, g.rect.left, g.rect.top, g.rect.right - g.rect.left,
                             g.rect.bottom - g.rect.top, SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
        }
    } else if (IsIconic(w)) {
        ShowWindow(w, SW_SHOWNOACTIVATE);
    }
    if (!wasVisible || wasIconic) {
        if (GetActiveWindow() != w) {
            SetActiveWindow(w);
            SetForegroundWindow(w);
        } else if (activeBefore) {
            Reactivate(w);  // it was activated while hidden: once more, now that it is on screen
        } else {
            SetForegroundWindow(w);
        }
    }
    placing_ = false;
    hidden_.erase(std::remove(hidden_.begin(), hidden_.end(), w), hidden_.end());
    if (!wasVisible) NoteShown(w, via);
    WatchLayout(w);
}

// Puts a hidden window on screen without activating it, right behind the window it replaces (which
// covers it until it is activated), in its group's place as far as that can be done while it is
// hidden (a window can only be maximised while it is shown).
void Manager::ShowQuietly(HWND w, const GroupInfo& g) {
    HWND front = (g.shown && g.shown != w && IsWindowVisible(g.shown) && !IsIconic(g.shown)) ? g.shown : nullptr;
    if (front) SetWindowPos(w, front, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
    if (g.hasPlace && !g.maximized && (IsZoomed(w) || IsIconic(w))) {
        WINDOWPLACEMENT p = g.place;
        p.length = sizeof(p);
        p.flags = 0;
        p.showCmd = SW_SHOWNOACTIVATE;  // restored, at the group's place, not activated
        SetWindowPlacement(w, &p);
        return;
    }
    if (g.hasPlace && !g.maximized && !IsZoomed(w) && !IsIconic(w)) {
        RECT r;
        GetWindowRect(w, &r);
        if (!EqualRect(&r, &g.rect))
            SetWindowPos(w, nullptr, g.rect.left, g.rect.top, g.rect.right - g.rect.left, g.rect.bottom - g.rect.top,
                         SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOOWNERZORDER);  // still hidden: moves invisibly
    }
    ShowWindow(w, IsIconic(w) ? SW_SHOWNOACTIVATE : SW_SHOWNA);
}

// Shows a hidden window of a group without activating it (used while Excel closes a window).
void Manager::ShowNoActivate(HWND w, const GroupInfo& g, const wchar_t* via) {
    if (!MayShow(w)) {
        LogV(L"Not showing window %p (%ls): Excel has not shown it yet", w, via);
        return;
    }
    bool wasVisible = IsWindowVisible(w) != FALSE;
    placing_ = true;
    DisableTransitions(w);
    if (g.hasPlace && !g.maximized && !IsZoomed(w) && !IsIconic(w))
        SetWindowPos(w, nullptr, g.rect.left, g.rect.top, g.rect.right - g.rect.left, g.rect.bottom - g.rect.top,
                     SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOOWNERZORDER);  // still hidden: moves invisibly
    ShowWindow(w, SW_SHOWNA);
    placing_ = false;
    hidden_.erase(std::remove(hidden_.begin(), hidden_.end(), w), hidden_.end());
    if (!wasVisible) NoteShown(w, via);
    if (GroupInfo* gg = FindGroup(g.id)) {
        if (!AtPlace(w, *gg)) {  // size/state still off: fix it as soon as it is active
            gg->settleHwnd = w;
            gg->settleUntil = GetTickCount() + kSettleMs;
            gg->settleTries = 0;
        }
        WatchLayout(w);
    }
}

void Manager::HideWindow(HWND h) {
    if (!IsWindow(h) || std::find(unmanaged_.begin(), unmanaged_.end(), h) != unmanaged_.end()) return;
    if (std::find(hidden_.begin(), hidden_.end(), h) == hidden_.end()) hidden_.push_back(h);
    if (!IsWindowVisible(h)) return;
    DisableTransitions(h);
    placing_ = true;
    ShowWindow(h, SW_HIDE);
    placing_ = false;
    History(h).hides++;
}

void Manager::ShowAllHidden() {
    std::vector<HWND> hs;
    hs.swap(hidden_);
    for (HWND h : hs)
        if (IsWindow(h) && !IsWindowVisible(h)) {
            DisableTransitions(h);
            ShowWindow(h, SW_SHOWNA);
            NoteShown(h, L"showing every window");
        }
}

// Makes <target> the window on screen for group <g>: it takes the place of the current one,
// which is then hidden. Returns false, changing nothing, while Excel has not shown <target> yet.
bool Manager::SwitchShown(GroupInfo& g, HWND target) {
    if (!MayShow(target)) return false;
    int gid = g.id;
    HWND prev = g.shown;
    if (prev && prev != target && IsWindow(prev)) Snapshot(g);
    if (!g.hasPlace && IsWindowVisible(target) && !IsIconic(target)) {
        g.shown = target;
        Snapshot(g);
    }
    if (!IsWindowVisible(target) || IsIconic(target) || !AtPlace(target, g)) PlaceAndShow(target, g, L"tab switch");
    GroupInfo* gg = FindGroup(gid);
    if (!gg) return true;
    gg->shown = target;
    if (prev != target) WatchLayout(target);
    if (prev && prev != target && IsWindow(prev) && GroupOf(prev) == gid) HideWindow(prev);
    return true;
}

void Manager::AssignGroups(std::vector<TabInfo>& tabs) {
    int def = 0;  // new windows join the window that was active before them
    for (const TabInfo& t : tabs)
        if (t.hwnd == lastActive_ && t.group && FindGroup(t.group)) def = t.group;
    for (TabInfo& t : tabs) {
        if (t.group && FindGroup(t.group)) continue;
        int gid = 0;
        for (const auto& c : createdIn_)
            if (c.first == t.hwnd) gid = c.second;
        if (!gid || !FindGroup(gid)) gid = def;
        if (!gid || !FindGroup(gid)) gid = groups_.empty() ? NewGroup() : groups_.front().id;
        t.group = gid;
        if (!def) def = gid;
    }
    groups_.erase(std::remove_if(groups_.begin(), groups_.end(),
                                 [&tabs](const GroupInfo& g) {
                                     for (const TabInfo& t : tabs)
                                         if (t.group == g.id) return false;
                                     return true;
                                 }),
                  groups_.end());
}

void Manager::Reconcile(HWND active, DWORD now) {
    // 1. The active workbook window is the one on screen for its group.
    if (active && IndexOf(active) >= 0) {
        int gid = GroupOf(active);
        GroupInfo* g = FindGroup(gid);
        if (g && (g->shown != active || !IsWindowVisible(active))) {
            if (!MayShow(active)) {
                // Excel is still setting this window up and shows it when it is ready: wait for
                // that (looking again every moment for a few seconds), never show it before.
                if (awaitHwnd_ != active) {
                    awaitHwnd_ = active;
                    awaitSince_ = now;
                    LogV(L"Waiting for Excel to show window %p", active);
                }
                if (now - awaitSince_ < 5000) ScheduleSync(60);
            } else {
                bool fresh = IsFresh(active, now);
                if (SwitchShown(*g, active) && fresh) StartSettle(gid, active, now);
            }
        }
    }
    // 2. Every group shows exactly one window, at the group's place.
    for (size_t gi = 0; gi < groups_.size(); ++gi) {
        int gid = groups_[gi].id;
        std::vector<HWND> members = Members(gid);
        if (members.empty()) continue;
        GroupInfo* g = &groups_[gi];
        if (!g->shown || !IsWindow(g->shown) || GroupOf(g->shown) != gid) {
            HWND pick = nullptr;
            for (HWND m : members)
                if (IsWindowVisible(m)) { pick = m; break; }
            if (!pick) {
                for (HWND m : members)
                    if (MayShow(m)) { pick = m; break; }
                if (pick) {
                    ShowNoActivate(pick, *g, L"window of its group");
                    g = FindGroup(gid);
                    if (!g) continue;
                } else {
                    pick = members.front();  // Excel shows it when it is ready
                }
            }
            g->shown = pick;
        }
        bool settling = g->settleHwnd && g->settleHwnd == g->shown && (LONG)(now - g->settleUntil) < 0;
        if (settling) {
            if (g->hasPlace && GetActiveWindow() == g->shown && IsWindowVisible(g->shown) && !AtPlace(g->shown, *g) &&
                g->settleTries < 1) {
                ++g->settleTries;
                PlaceAndShow(g->shown, *g, L"keeping a new window in place");
                g = FindGroup(gid);
                if (!g) continue;
            }
        } else {
            g->settleHwnd = nullptr;
            Snapshot(*g);
        }
        HWND shown = g->shown;
        for (HWND m : members) {
            if (m == shown || !IsWindowVisible(m) || IsRecent(m, now)) continue;
            if (std::find(unmanaged_.begin(), unmanaged_.end(), m) != unmanaged_.end()) continue;
            if (std::find(hidden_.begin(), hidden_.end(), m) != hidden_.end()) {
                // We hid it before and something showed it again. If Excel keeps doing that,
                // stop fighting over this window.
                auto it = std::find_if(hideLog_.begin(), hideLog_.end(),
                                       [m](const std::pair<HWND, std::vector<DWORD>>& e) { return e.first == m; });
                if (it == hideLog_.end()) {
                    hideLog_.push_back({ m, {} });
                    it = hideLog_.end() - 1;
                }
                std::vector<DWORD>& times = it->second;
                times.erase(std::remove_if(times.begin(), times.end(), [now](DWORD t) { return now - t > 30000; }),
                            times.end());
                times.push_back(now);
                if (times.size() > 3) {
                    Log(L"Excel keeps showing window %p again; leaving it visible", m);
                    unmanaged_.push_back(m);
                    hidden_.erase(std::remove(hidden_.begin(), hidden_.end(), m), hidden_.end());
                    continue;
                }
            }
            HideWindow(m);
        }
    }
}

// Excel activated a workbook window by itself (Ctrl+Tab, View > Switch Windows, after a close,
// a macro, ...). Bring that window on screen in place of its group's current one.
void Manager::ShowActive(HWND h) {
    if (!Grouping() || !IsWindow(h) || GetActiveWindow() != h || !app_.GetBool(L"Visible", true)) return;
    int gid = GroupOf(h);
    GroupInfo* g = FindGroup(gid);
    if (!g) {
        ScheduleSync(0);
        return;
    }
    if (g->shown != h || !IsWindowVisible(h)) {
        DWORD now = GetTickCount();
        bool fresh = IsFresh(h, now);
        if (SwitchShown(*g, h) && fresh) StartSettle(gid, h, now);
    }
    lastActive_ = h;
}

void Manager::SplitTab(HWND t) {
    if (!Grouping()) return;
    int src = GroupOf(t);
    GroupInfo* gs = FindGroup(src);
    if (!gs || GroupSize(src) < 2) return;
    Snapshot(*gs);
    GroupInfo ref = *gs;
    HWND next = gs->shown == t ? Neighbor(src, t) : nullptr;
    int gid = NewGroup();  // may move groups_ in memory: look groups up again below
    SetGroup(t, gid, false);
    if (next) {
        if (GroupInfo* g = FindGroup(src)) {  // the old window now shows the neighbouring tab
            g->shown = next;
            PlaceAndShow(next, *g, L"next tab after Move to New Window");
        }
    }
    // The new window gets the size of the old one, moved a little so both can be seen.
    HMONITOR mon = ref.hasPlace ? MonitorFromRect(&ref.rect, MONITOR_DEFAULTTONEAREST)
                                : MonitorFromWindow(t, MONITOR_DEFAULTTONEAREST);
    MONITORINFO mi = {};
    mi.cbSize = sizeof(mi);
    GetMonitorInfoW(mon, &mi);
    RECT work = mi.rcWork;
    RECT r;
    if (ref.hasPlace && !ref.maximized) {
        r = ref.rect;
    } else {
        int w = work.right - work.left, h = work.bottom - work.top;
        r = { work.left + w / 8, work.top + h / 10, work.right - w / 8, work.bottom - h / 10 };
    }
    int off = Scale(40, DpiForWindow(t));
    OffsetRect(&r, off, off);
    if (r.right > work.right) OffsetRect(&r, work.right - r.right, 0);
    if (r.bottom > work.bottom) OffsetRect(&r, 0, work.bottom - r.bottom);
    if (r.left < work.left) OffsetRect(&r, work.left - r.left, 0);
    if (r.top < work.top) OffsetRect(&r, 0, work.top - r.top);
    GroupInfo* gn = FindGroup(gid);
    if (!gn) return;
    gn->place.length = sizeof(WINDOWPLACEMENT);
    if (!GetWindowPlacement(t, &gn->place)) gn->place = ref.place;
    gn->rect = r;
    gn->maximized = false;
    gn->hasPlace = true;
    gn->goodTop = ref.goodTop;
    gn->shown = t;
    PlaceAndShow(t, *gn, L"Move to New Window");
    if ((gn = FindGroup(gid))) Snapshot(*gn);
    ActivateViaExcel(t);
    lastActive_ = t;
    InvalidateStrips(true);
    ScheduleSync(30);
}

void Manager::MoveTabToGroup(HWND t, int dst) {
    if (!Grouping()) return;
    int src = GroupOf(t);
    if (!src || src == dst || !FindGroup(dst) || !FindGroup(src)) return;
    GroupInfo* gs = FindGroup(src);
    Snapshot(*gs);
    HWND next = gs->shown == t ? Neighbor(src, t) : nullptr;
    SetGroup(t, dst, true);
    if (next) {
        if (GroupInfo* g = FindGroup(src)) {  // the old window keeps showing a tab
            g->shown = next;
            PlaceAndShow(next, *g, L"next tab after Move to Window");
        }
    }
    if (GroupInfo* gd = FindGroup(dst)) {
        Snapshot(*gd);
        SwitchShown(*gd, t);
    }
    ActivateViaExcel(t);
    lastActive_ = t;
    InvalidateStrips(true);
    ScheduleSync(30);  // a window that lost its last tab disappears at the next sync
}

void Manager::MergeAll(HWND into) {
    if (!Grouping()) return;
    int dst = GroupOf(into);
    GroupInfo* gd = FindGroup(dst);
    if (!gd) return;
    Snapshot(*gd);
    HWND keep = (gd->shown && IsWindow(gd->shown)) ? gd->shown : into;
    for (TabInfo& t : tabs_) t.group = dst;
    groups_.erase(std::remove_if(groups_.begin(), groups_.end(), [dst](const GroupInfo& g) { return g.id != dst; }),
                  groups_.end());
    if ((gd = FindGroup(dst))) gd->shown = keep;
    for (const TabInfo& t : tabs_)
        if (t.hwnd != keep) HideWindow(t.hwnd);
    if (GetActiveWindow() != keep) ActivateViaExcel(keep);
    InvalidateStrips(true);
    ScheduleSync(30);
}

// ---------------------------------------------------------------------------------------------
// Ribbon health
//
// Office 2013 and newer draw the title bar of a workbook window themselves, as part of the ribbon.
// Rarely an Excel window comes up without it: Windows' plain title bar is shown and the ribbon and
// the Quick Access Toolbar are missing ("no title bar"). Less clear-cut, the ribbon area can be
// laid out too small: the grid then starts clearly higher than in the other workbook windows
// ("squashed"). Visible workbook windows are checked right after the add-in shows them and with
// every sync (about once a second); a wrong layout has to last a moment before anything is done.
// The repairs are spaced out further each time and limited in number:
//   - squashed: the window is resized by one pixel and back, so Excel lays it out again (once it is
//     also activated anew);
//   - no title bar: the window is activated anew while it is on screen (an inactive window for an
//     instant, behind a picture of the screen); if that is not enough, it is hidden for an instant
//     and shown again behind a picture of itself - but not while Excel is in cut/copy mode, which
//     hiding the window the user works in would end.
// The add-in never asks Excel to evaluate anything for this (Excel 4.0 macro functions such as
// GET.TOOLBAR could end up in a worksheet cell).
// A layout the repairs do not change is in the end taken as intended (for example Auto-hide
// Ribbon). "Restore Ribbon" on the tab menu starts the repairs again by hand. The first few cases
// in a session are described in detail in the log.

namespace {
const wchar_t kCoverClass[] = L"WorkbookTabsCover";
const wchar_t kFocusClass[] = L"WorkbookTabsFocus";
const DWORD kRepairGrace = 250;                                     // a wrong layout must last this long
const DWORD kRepairGap[] = { 400, 1000, 2000, 4000, 8000, 16000 };  // pause after each attempt
const int kMaxRepairs = (int)(sizeof(kRepairGap) / sizeof(kRepairGap[0]));
const int kMaxReports = 3;                                          // detailed log reports per session
const DWORD kNewWindowCalm = 3000;  // no re-showing a window during its first seconds on screen

void DwmFlushNow() {
    typedef HRESULT(WINAPI * PFN)();
    static PFN pFlush = [] {
        HMODULE m = GetModuleHandleW(L"dwmapi.dll");
        if (!m) m = LoadLibraryExW(L"dwmapi.dll", nullptr, LOAD_LIBRARY_SEARCH_SYSTEM32);
        return m ? reinterpret_cast<PFN>(GetProcAddress(m, "DwmFlush")) : nullptr;
    }();
    if (pFlush) pFlush();
}

LRESULT CALLBACK CoverProc(HWND h, UINT m, WPARAM wp, LPARAM lp) {
    switch (m) {
    case WM_ERASEBKGND:
        return 1;
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(h, &ps);
        HBITMAP bmp = reinterpret_cast<HBITMAP>(GetWindowLongPtrW(h, GWLP_USERDATA));
        if (dc && bmp) {
            HDC mem = CreateCompatibleDC(dc);
            HGDIOBJ old = SelectObject(mem, bmp);
            RECT rc;
            GetClientRect(h, &rc);
            BitBlt(dc, 0, 0, rc.right, rc.bottom, mem, 0, 0, SRCCOPY);
            SelectObject(mem, old);
            DeleteDC(mem);
        }
        EndPaint(h, &ps);
        return 0;
    }
    case WM_MOUSEACTIVATE:
        return MA_NOACTIVATE;
    case WM_NCDESTROY: {
        HBITMAP bmp = reinterpret_cast<HBITMAP>(SetWindowLongPtrW(h, GWLP_USERDATA, 0));
        if (bmp) DeleteObject(bmp);
        break;
    }
    }
    return DefWindowProcW(h, m, wp, lp);
}

// A borderless window that shows what is on screen at <r> right now.
HWND CreateCover(const RECT& r) {
    static bool registered = false;
    if (!registered) {
        WNDCLASSEXW wc = {};
        wc.cbSize = sizeof(wc);
        wc.lpfnWndProc = CoverProc;
        wc.hInstance = g_hInst;
        wc.lpszClassName = kCoverClass;
        registered = RegisterClassExW(&wc) != 0 || GetLastError() == ERROR_CLASS_ALREADY_EXISTS;
        if (!registered) return nullptr;
    }
    int cx = r.right - r.left, cy = r.bottom - r.top;
    if (cx <= 0 || cy <= 0) return nullptr;
    HDC screen = GetDC(nullptr);
    if (!screen) return nullptr;
    HDC mem = CreateCompatibleDC(screen);
    HBITMAP bmp = mem ? CreateCompatibleBitmap(screen, cx, cy) : nullptr;
    if (bmp) {
        HGDIOBJ old = SelectObject(mem, bmp);
        BitBlt(mem, 0, 0, cx, cy, screen, r.left, r.top, SRCCOPY | CAPTUREBLT);
        SelectObject(mem, old);
    }
    if (mem) DeleteDC(mem);
    ReleaseDC(nullptr, screen);
    if (!bmp) return nullptr;
    HWND cover = CreateWindowExW(WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE, kCoverClass, L"", WS_POPUP, r.left, r.top, cx, cy,
                                 nullptr, nullptr, g_hInst, nullptr);
    if (!cover) {
        DeleteObject(bmp);
        return nullptr;
    }
    SetWindowLongPtrW(cover, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(bmp));
    return cover;
}

void LogChildWindow(HWND c, HWND frame, int depth) {
    wchar_t cls[64] = L"", title[48] = L"";
    GetClassNameW(c, cls, 64);
    GetWindowTextW(c, title, 48);
    RECT r;
    GetWindowRect(c, &r);
    MapWindowPoints(HWND_DESKTOP, frame, reinterpret_cast<POINT*>(&r), 2);
    Log(L"   %ls%ls \"%ls\" at %ld,%ld size %ldx%ld%ls", depth > 1 ? L"   " : L"", cls, title, r.left, r.top,
        r.right - r.left, r.bottom - r.top, IsWindowVisible(c) ? L"" : L" (hidden)");
}

int MetricForDpi(int index, UINT dpi) {
    typedef int(WINAPI * PFN)(int, UINT);
    static PFN pGet =
        reinterpret_cast<PFN>(GetProcAddress(GetModuleHandleW(L"user32.dll"), "GetSystemMetricsForDpi"));
    if (pGet) return pGet(index, dpi);
    HDC dc = GetDC(nullptr);
    int sys = dc ? GetDeviceCaps(dc, LOGPIXELSY) : 96;
    if (dc) ReleaseDC(nullptr, dc);
    return MulDiv(GetSystemMetrics(index), (int)dpi, sys > 0 ? sys : 96);
}

// Height of a window's frame above its client area: Windows' title bar plus the border, or only
// the border when the application draws its own title bar (Office does).
int TopFrameHeight(HWND w) {
    RECT wr;
    POINT p = { 0, 0 };
    if (!GetWindowRect(w, &wr) || !ClientToScreen(w, &p)) return -1;
    return p.y - wr.top;
}

// The smallest frame above the client area that means "Windows draws this window's title bar".
int CaptionThreshold(UINT dpi) {
    int border = MetricForDpi(SM_CYSIZEFRAME, dpi) + MetricForDpi(SM_CXPADDEDBORDER, dpi);
    return border + MetricForDpi(SM_CYCAPTION, dpi) * 2 / 3;
}

const wchar_t* KindName(int kind) {
    switch (kind) {
    case RIBBON_NO_TITLEBAR: return L"Windows' own title bar is shown, the ribbon and Office's title bar are missing";
    case RIBBON_SQUASHED: return L"the ribbon area is laid out too small";
    default: return L"the window looks normal";
    }
}

// coll("name"), e.g. CommandBars("Ribbon").
Disp ItemByName(const Disp& coll, const wchar_t* name) {
    if (!coll) return Disp();
    VARIANT a;
    VariantInit(&a);
    a.vt = VT_BSTR;
    a.bstrVal = SysAllocString(name);
    VARIANT r;
    VariantInit(&r);
    HRESULT hr = coll.Invoke(L"Item", DISPATCH_PROPERTYGET | DISPATCH_METHOD, &r, 1, &a);
    VariantClear(&a);
    Disp d = SUCCEEDED(hr) ? DispFromVariant(r) : Disp();
    VariantClear(&r);
    return d;
}

std::wstring Ago(DWORD now, DWORD t) {
    if (!t) return L"never";
    wchar_t b[40];
    _snwprintf(b, 40, L"%lu ms ago", (unsigned long)(now - t));
    b[39] = 0;
    return b;
}
}  // namespace

// Where the grid area (XLDESK) starts, in the window's client coordinates: below the title bar,
// the ribbon and the formula bar in a healthy window; much higher when the ribbon is missing.
// Also valid for hidden windows (they keep their last layout).
int Manager::ContentTop(HWND frame) {
    HWND desk = Host::FindDesk(frame);
    if (!desk || !(GetWindowLongPtrW(desk, GWL_STYLE) & WS_VISIBLE)) return -1;
    RECT r;
    GetWindowRect(desk, &r);
    POINT p = { r.left, r.top };
    ScreenToClient(frame, &p);
    return p.y;
}

bool Manager::TitleBarKnown() const { return officeTitleBar_ || g_settings.titleBarSeen; }

// True if Windows draws this window's title bar (Office normally draws its own).
bool Manager::HasWindowsTitleBar(HWND w) const {
    if (!IsWindow(w) || IsIconic(w)) return false;
    return TopFrameHeight(w) >= CaptionThreshold(DpiForWindow(w));
}

// Learns from healthy windows that this Excel draws its own title bars (remembered across sessions,
// so a broken window is recognised even when it is the only one).
void Manager::LearnTitleBar(HWND w) {
    if (officeTitleBar_ || !IsWindow(w) || !IsWindowVisible(w) || IsIconic(w)) return;
    UINT dpi = DpiForWindow(w);
    int threshold = CaptionThreshold(dpi);
    int frame = TopFrameHeight(w);
    // Office's title bar and at least the ribbon tabs above the grid: not a window in full-screen
    // or Auto-hide Ribbon mode, which has no title bar at all.
    if (frame < 0 || frame >= threshold || ContentTop(w) < threshold * 5 / 2) return;
    officeTitleBar_ = true;
    Log(L"Excel draws its own title bars here (frame above the client area %d px, Windows' title bar would be "
        L"%d px or more; grid at %d px)",
        frame, threshold, ContentTop(w));
    if (!g_settings.titleBarSeen) {
        g_settings.titleBarSeen = true;
        g_settings.SaveTitleBarSeen();
    }
}

// Where the grid starts in the other workbook windows of this Excel (hidden ones included; windows
// that are being repaired or have lost their title bar are left out). The window shown before is
// the fallback when there are no others. <sample> receives a window with that layout (for the log).
int Manager::ExpectedTop(HWND w, HWND* sample) {
    UINT dpi = DpiForWindow(w);
    bool known = TitleBarKnown();
    std::vector<std::pair<int, HWND>> tops;
    for (const TabInfo& t : tabs_) {
        HWND o = t.hwnd;
        if (o == w || !IsWindow(o) || IsIconic(o) || DpiForWindow(o) != dpi) continue;
        bool suspect = known && HasWindowsTitleBar(o);
        for (const Repair& r : repairs_)
            if (r.hwnd == o) suspect = true;
        if (suspect) continue;
        int top = ContentTop(o);
        if (top > 0) tops.push_back({ top, o });
    }
    if (!tops.empty()) {
        std::sort(tops.begin(), tops.end(),
                  [](const std::pair<int, HWND>& a, const std::pair<int, HWND>& b) { return a.first < b.first; });
        const std::pair<int, HWND>& m = tops[tops.size() / 2];  // median (upper one for an even count)
        if (sample) *sample = m.second;
        return m.first;
    }
    if (sample) *sample = nullptr;
    GroupInfo* g = FindGroup(GroupOf(w));
    return g ? g->goodTop : 0;
}

int Manager::RibbonKind(HWND w, int top, int ref) {
    LearnTitleBar(w);
    if (HasWindowsTitleBar(w) && TitleBarKnown()) return RIBBON_NO_TITLEBAR;
    if (ref > 0 && top >= 0 && top + Scale(24, DpiForWindow(w)) < ref) return RIBBON_SQUASHED;
    return RIBBON_OK;
}

bool Manager::IsWatched(HWND w) const {
    for (const LayoutWatch& c : layoutWatch_)
        if (c.hwnd == w) return true;
    return false;
}

void Manager::WatchLayout(HWND w) {
    if (!w || !msgWnd_ || !running_) return;
    DWORD now = GetTickCount();
    // A window shown again is judged afresh.
    repairs_.erase(std::remove_if(repairs_.begin(), repairs_.end(), [w](const Repair& r) { return r.hwnd == w; }),
                   repairs_.end());
    verified_.erase(std::remove_if(verified_.begin(), verified_.end(),
                                   [w](const std::pair<HWND, int>& v) { return v.first == w; }),
                    verified_.end());
    bool found = false;
    for (LayoutWatch& c : layoutWatch_)
        if (c.hwnd == w) {
            c.start = now;
            c.step = 0;
            found = true;
        }
    if (!found) layoutWatch_.push_back({ w, now, 0 });
    EnsureLayoutTimer();
}

void Manager::EnsureLayoutTimer() {
    if (!layoutTimer_ && msgWnd_) {
        SetTimer(msgWnd_, TIMER_LAYOUT, 50, nullptr);
        layoutTimer_ = true;
    }
}

void Manager::OnFrameSizeMove(bool inLoop) { sizeMove_ = inLoop; }

// One pixel smaller now, back to the old size a moment later (see CheckLayouts): Excel lays the
// window out again.
void Manager::Nudge(HWND w) {
    RECT r;
    GetWindowRect(w, &r);
    int cx = r.right - r.left, cy = r.bottom - r.top;
    if (cx < 50 || cy < 50) return;
    placing_ = true;
    SetWindowPos(w, nullptr, 0, 0, cx - 1, cy - 1, SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
    placing_ = false;
    unnudge_.push_back({ w, cx, cy, IsZoomed(w) != FALSE, GetTickCount() + 60 });
    EnsureLayoutTimer();  // CheckLayouts gives the window its size back
}

// Repairs change activation for an instant, so they wait until the user works in Excel (not in
// another program), no cell is being edited, no dialog is open, no mouse button is down and no
// window is being moved or sized.
bool Manager::CanRepair() {
    if (sizeMove_ || (GetKeyState(VK_LBUTTON) & 0x8000) || (GetKeyState(VK_RBUTTON) & 0x8000)) return false;
    HWND fg = GetForegroundWindow();
    if (!fg || GetWindowThreadProcessId(fg, nullptr) != GetCurrentThreadId()) return false;
    return !ExcelBusy();
}

// Excel's cut/copy mode: cells have been copied or cut and can still be pasted.
bool Manager::CutCopyActive() {
    HRESULT hr = S_OK;
    long mode = app_.GetLong(L"CutCopyMode", 0, &hr);
    return SUCCEEDED(hr) && mode != 0;
}

// A hidden window of the add-in that can hold the activation for an instant.
HWND Manager::FocusWindow() {
    if (focusWnd_ && IsWindow(focusWnd_)) return focusWnd_;
    static bool registered = false;
    if (!registered) {
        WNDCLASSEXW wc = {};
        wc.cbSize = sizeof(wc);
        wc.lpfnWndProc = DefWindowProcW;
        wc.hInstance = g_hInst;
        wc.lpszClassName = kFocusClass;
        registered = RegisterClassExW(&wc) != 0 || GetLastError() == ERROR_CLASS_ALREADY_EXISTS;
    }
    focusWnd_ = registered ? CreateWindowExW(WS_EX_TOOLWINDOW, kFocusClass, L"", WS_POPUP, 0, 0, 0, 0, nullptr, nullptr,
                                             g_hInst, nullptr)
                           : nullptr;
    return focusWnd_;
}

// Activates <w> anew while it is on screen: Excel sets up a window's ribbon when the window is
// activated while visible. In between, the activation rests on a hidden window of the add-in for
// an instant; no Excel window is hidden, so Excel's cut/copy mode is kept.
void Manager::Reactivate(HWND w) {
    HWND f = FocusWindow();
    HWND cover = nullptr;
    if (f) SetActiveWindow(f);
    if (!f || GetActiveWindow() != f) {  // could not activate the hidden window: use a visible one
        RECT r;
        GetWindowRect(w, &r);
        cover = CreateCover(r);
        if (cover) {
            HWND above = GetWindow(w, GW_HWNDPREV);
            SetWindowPos(cover, above ? above : HWND_TOP, 0, 0, 0, 0,
                         SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_SHOWWINDOW | SWP_NOOWNERZORDER);
            UpdateWindow(cover);
            SetActiveWindow(cover);
        }
    }
    SetActiveWindow(w);
    SetForegroundWindow(w);
    if (cover) DestroyWindow(cover);
    History(w).repairs++;
}

// Activates a window that is not the active one for an instant, then the window the user works in
// again - behind a picture of the screen, so nothing seems to move.
void Manager::Visit(HWND w) {
    HWND back = GetActiveWindow();
    if (!back || back == w || !IsWindowVisible(back)) {
        Reactivate(w);
        return;
    }
    RECT r, rb;
    GetWindowRect(w, &r);
    GetWindowRect(back, &rb);
    UnionRect(&r, &r, &rb);
    HWND cover = CreateCover(r);
    placing_ = true;
    if (cover) {
        SetWindowPos(cover, HWND_TOPMOST, 0, 0, 0, 0,
                     SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_SHOWWINDOW | SWP_NOOWNERZORDER);
        UpdateWindow(cover);
        DwmFlushNow();
    }
    SetActiveWindow(w);
    SetActiveWindow(back);
    SetForegroundWindow(back);
    RedrawWindow(w, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_FRAME | RDW_ALLCHILDREN | RDW_UPDATENOW);
    RedrawWindow(back, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_FRAME | RDW_ALLCHILDREN | RDW_UPDATENOW);
    DwmFlushNow();
    placing_ = false;
    if (cover) DestroyWindow(cover);
    History(w).repairs++;
}

// Hides the window for an instant and shows it again, which makes Excel set up its ribbon again.
// A picture of the window covers it meanwhile, and activation stays inside Excel.
void Manager::Reshow(HWND w) {
    RECT r;
    GetWindowRect(w, &r);
    bool active = GetActiveWindow() == w;
    HWND cover = CreateCover(r);
    placing_ = true;
    if (cover) {
        HWND above = GetWindow(w, GW_HWNDPREV);  // directly above <w> in the z-order
        SetWindowPos(cover, above ? above : HWND_TOP, 0, 0, 0, 0,
                     SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_SHOWWINDOW | SWP_NOOWNERZORDER);
        UpdateWindow(cover);
        DwmFlushNow();
        if (active) SetActiveWindow(cover);
    }
    ShowWindow(w, SW_HIDE);
    ShowWindow(w, SW_SHOWNA);
    RedrawWindow(w, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_FRAME | RDW_ALLCHILDREN | RDW_UPDATENOW);
    DwmFlushNow();
    if (active) {
        SetActiveWindow(w);
        SetForegroundWindow(w);
    }
    placing_ = false;
    if (cover) DestroyWindow(cover);
    History(w).repairs++;
}

void Manager::DumpLayout(HWND frame, const wchar_t* label) {
    if (!frame || !IsWindow(frame)) return;
    RECT wr;
    GetWindowRect(frame, &wr);
    Log(L"Layout of the %ls window %p (%ldx%ld, DPI %u, grid at %d px):", label, frame, wr.right - wr.left,
        wr.bottom - wr.top, DpiForWindow(frame), ContentTop(frame));
    int lines = 0;
    for (HWND c = GetWindow(frame, GW_CHILD); c && lines < 30; c = GetWindow(c, GW_HWNDNEXT)) {
        LogChildWindow(c, frame, 1);
        ++lines;
        int sub = 0;
        for (HWND g = GetWindow(c, GW_CHILD); g && sub < 4 && lines < 30; g = GetWindow(g, GW_HWNDNEXT)) {
            LogChildWindow(g, frame, 2);
            ++sub;
            ++lines;
        }
    }
}

Manager::WinHistory& Manager::History(HWND w) {
    for (WinHistory& h : history_)
        if (h.hwnd == w) return h;
    WinHistory h;
    h.hwnd = w;
    history_.push_back(h);
    return history_.back();
}

// Everything the log needs to find out why a window lost its ribbon. <force>: also beyond the
// first few reports of the session (Restore Ribbon chosen by the user).
void Manager::ReportRibbon(HWND w, int kind, int top, int ref, HWND sample, bool force) {
    if (!force && reports_ >= kMaxReports) return;
    ++reports_;
    DWORD now = GetTickCount();
    RECT wr = {};
    GetWindowRect(w, &wr);
    UINT dpi = DpiForWindow(w);
    const TabInfo* t = Find(w);
    Log(L"Ribbon report for window %p \"%ls\": %ls", w, t ? t->caption.c_str() : L"", KindName(kind));
    Log(L"  grid at %d px (other windows: %d px); frame above the client area %d px (Windows' title bar: %d px or "
        L"more); %ldx%ld at %ld,%ld%ls; DPI %u; style %08lX, extended style %08lX",
        top, ref, TopFrameHeight(w), CaptionThreshold(dpi), wr.right - wr.left, wr.bottom - wr.top, wr.left, wr.top,
        IsZoomed(w) ? L", maximized" : L"", dpi, (unsigned long)GetWindowLongPtrW(w, GWL_STYLE),
        (unsigned long)GetWindowLongPtrW(w, GWL_EXSTYLE));
    if (ExcelBusy()) {
        Log(L"  Excel is busy (a cell is being edited or a dialog is open)");
    } else {
        HWND aw = ActiveHwnd();
        HRESULT hr = S_OK;
        bool full = app_.GetBool(L"DisplayFullScreen", false, &hr);
        Disp bar = ItemByName(app_.GetObj(L"CommandBars"), L"Ribbon");
        long height = bar ? bar.GetLong(L"Height", -1) : -1;
        Log(L"  Excel: %ls the active window (%ls in Windows); full screen %ls; cut/copy mode %ls; "
            L"CommandBars(\"Ribbon\") %ls, height %ld",
            aw == w ? L"it is" : L"it is not", GetActiveWindow() == w ? L"active" : L"not active",
            SUCCEEDED(hr) ? (full ? L"on" : L"off") : L"unknown", CutCopyActive() ? L"on" : L"off",
            bar ? L"found" : L"not found", height);
    }
    const WinHistory& h = History(w);
    Log(L"  history: created %ls; first on screen %ls%ls; shown by the add-in %d times (last %ls%ls%ls); hidden by "
        L"the add-in %d times; repaired %d times",
        h.created ? Ago(now, h.created).c_str() : L"before the add-in started", Ago(now, h.firstVisible).c_str(),
        h.firstVisible ? (h.shownFirstByUs ? L", shown first by the add-in" : L", shown first by Excel") : L"",
        h.shows, Ago(now, h.lastShown).c_str(), h.lastVia ? L", " : L"", h.lastVia ? h.lastVia : L"", h.hides,
        h.repairs);
    DumpLayout(w, L"affected");
    if (sample && sample != w) DumpLayout(sample, L"normal");
}

// Judges one visible window and, if its ribbon is missing, takes the next repair step when due.
void Manager::CheckRibbon(HWND w, DWORD now) {
    if (!IsWindow(w) || !IsWindowVisible(w) || IsIconic(w)) return;
    for (const Unnudge& u : unnudge_)
        if (u.hwnd == w) return;  // a refresh is still in progress
    int top = ContentTop(w);
    if (top < 0) return;
    HWND sample = nullptr;
    int ref = ExpectedTop(w, &sample);
    int kind = RibbonKind(w, top, ref);
    auto vit = std::find_if(verified_.begin(), verified_.end(), [w](const std::pair<HWND, int>& v) { return v.first == w; });
    if (vit != verified_.end() && vit->second != top) {  // the layout changed since: judge afresh
        verified_.erase(vit);
        vit = verified_.end();
    }
    bool missing = kind != RIBBON_OK && vit == verified_.end();
    auto it = std::find_if(repairs_.begin(), repairs_.end(), [w](const Repair& r) { return r.hwnd == w; });
    if (!missing) {
        if (it != repairs_.end()) {
            if (it->attempts > 0) Log(L"The ribbon of window %p is back (after %d repair step(s))", w, it->attempts);
            repairs_.erase(it);
        }
        return;
    }
    if (it == repairs_.end()) {  // first seen: the layout must last a moment before anything is done
        repairs_.push_back({ w, 0, now + kRepairGrace, kind, false, false });
        EnsureLayoutTimer();
        watchAgain_.push_back({ w, now + kRepairGrace + 20 });
        return;
    }
    it->kind = kind;
    if ((LONG)(now - it->nextAt) < 0) return;
    if (it->attempts >= kMaxRepairs) {
        Log(L"The ribbon of window %p is still missing after %d repair steps (%ls; grid at %d px, other windows at "
            L"%d px); leaving the window as it is",
            w, it->attempts, KindName(kind), top, ref);
        if (kind == RIBBON_NO_TITLEBAR && !officeTitleBar_ && g_settings.titleBarSeen) {
            // Judged only from earlier sessions and nothing helped: do not rely on that any more.
            g_settings.titleBarSeen = false;
            g_settings.SaveTitleBarSeen();
        }
        verified_.push_back({ w, top });
        repairs_.erase(it);
        return;
    }
    int step = it->attempts;
    bool reported = it->reported;
    bool active = GetActiveWindow() == w;
    enum { NUDGE, REACTIVATE, VISIT, RESHOW } action = NUDGE;
    if (kind == RIBBON_NO_TITLEBAR) {
        if (!CanRepair()) {  // try again in a moment
            it->nextAt = now + 1000;
            watchAgain_.push_back({ w, it->nextAt + 20 });
            EnsureLayoutTimer();
            return;
        }
        const WinHistory& h = History(w);
        if (h.firstVisible && now - h.firstVisible < kNewWindowCalm) {
            // A window Excel has only just shown may still be getting its ribbon: give it time.
            it->nextAt = h.firstVisible + kNewWindowCalm;
            watchAgain_.push_back({ w, it->nextAt + 20 });
            EnsureLayoutTimer();
            return;
        }
        if (!active) {
            action = VISIT;
        } else if (step == 0) {
            action = REACTIVATE;
        } else if (CutCopyActive()) {
            // Hiding the window the user works in would end Excel's cut/copy mode (what was copied
            // could not be pasted any more): only gentle steps until nothing is copied.
            if (step == 1) {
                action = REACTIVATE;
            } else {
                if (!it->waitLogged) {
                    Log(L"The ribbon of window %p is still missing; waiting until nothing is copied (Excel's "
                        L"cut/copy mode) before showing the window again",
                        w);
                    it->waitLogged = true;
                }
                it->nextAt = now + 2000;
                watchAgain_.push_back({ w, it->nextAt + 20 });
                EnsureLayoutTimer();
                return;
            }
        } else {
            action = RESHOW;
        }
    } else if (step == 1 && active && CanRepair()) {
        action = REACTIVATE;
    }
    if (!reported) ReportRibbon(w, kind, top, ref, sample, false);
    bool copying = CutCopyActive();
    static const wchar_t* const kActionName[] = { L"refreshing the layout", L"activating the window again",
                                                  L"activating the window for a moment",
                                                  L"showing the window again" };
    Log(L"The ribbon of window %p is missing (grid at %d px, other windows at %d px, frame %d px): %ls (step %d)%ls",
        w, top, ref, TopFrameHeight(w), kActionName[action], step + 1, copying ? L"; cut/copy mode on" : L"");
    switch (action) {
    case REACTIVATE: Reactivate(w); break;
    case VISIT: Visit(w); break;
    case RESHOW: Reshow(w); break;
    default: Nudge(w); break;
    }
    if (copying && !CutCopyActive()) Log(L"Excel's cut/copy mode ended during that step");
    it = std::find_if(repairs_.begin(), repairs_.end(), [w](const Repair& r) { return r.hwnd == w; });
    if (it == repairs_.end()) return;
    it->attempts = step + 1;
    it->reported = true;
    it->nextAt = GetTickCount() + kRepairGap[step];
    watchAgain_.push_back({ w, it->nextAt + 20 });
    EnsureLayoutTimer();
}

// "Restore Ribbon" from the tab menu: the window is activated anew right away; if the ribbon is
// still missing a moment later, the window is hidden for an instant and shown again.
void Manager::RestoreRibbon(HWND w) {
    if (!IsWindow(w) || !IsWindowVisible(w) || IsIconic(w)) return;
    int top = ContentTop(w);
    HWND sample = nullptr;
    int ref = ExpectedTop(w, &sample);
    int kind = RibbonKind(w, top, ref);
    Log(L"Restore Ribbon chosen for window %p", w);
    ReportRibbon(w, kind, top, ref, sample, true);
    if (ExcelBusy()) {
        Log(L"Excel is busy; nothing done");
        MessageBeep(MB_OK);
        return;
    }
    Reactivate(w);
    DWORD now = GetTickCount();
    escalate_ = w;
    escalateDue_ = now + 400;
    restoreCheck_ = w;
    restoreDue_ = now + 1500;
    EnsureLayoutTimer();
}

void Manager::CheckLayouts() {
    DWORD now = GetTickCount();
    // Finish nudges: give the windows their size back (unless something else changed it meanwhile).
    for (size_t i = 0; i < unnudge_.size();) {
        Unnudge& u = unnudge_[i];
        if ((LONG)(now - u.due) < 0) { ++i; continue; }
        if (IsWindow(u.hwnd) && (IsZoomed(u.hwnd) != FALSE) == u.zoomed && !IsIconic(u.hwnd)) {
            RECT r;
            GetWindowRect(u.hwnd, &r);
            if (r.right - r.left == u.cx - 1 && r.bottom - r.top == u.cy - 1) {
                placing_ = true;
                SetWindowPos(u.hwnd, nullptr, 0, 0, u.cx, u.cy,
                             SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
                placing_ = false;
            }
        }
        unnudge_.erase(unnudge_.begin() + i);
    }
    // Quick checks of windows the add-in has just shown, and repairs that are due.
    static const DWORD kDue[] = { 150, 500, 1200, 2500 };
    const int kSteps = (int)(sizeof(kDue) / sizeof(kDue[0]));
    std::vector<HWND> due;
    for (size_t i = 0; i < layoutWatch_.size();) {
        LayoutWatch& c = layoutWatch_[i];
        bool drop = !IsWindow(c.hwnd);
        if (!drop && now - c.start >= kDue[c.step]) {
            due.push_back(c.hwnd);
            if (++c.step >= kSteps) drop = true;
        }
        if (drop) layoutWatch_.erase(layoutWatch_.begin() + i);
        else ++i;
    }
    for (size_t i = 0; i < watchAgain_.size();) {
        if ((LONG)(now - watchAgain_[i].second) >= 0) {
            if (std::find(due.begin(), due.end(), watchAgain_[i].first) == due.end()) due.push_back(watchAgain_[i].first);
            watchAgain_.erase(watchAgain_.begin() + i);
        } else {
            ++i;
        }
    }
    for (HWND w : due) CheckRibbon(w, now);
    if (escalate_ && (LONG)(now - escalateDue_) >= 0) {
        HWND w = escalate_;
        escalate_ = nullptr;
        if (IsWindow(w) && IsWindowVisible(w) && !IsIconic(w)) {
            HWND sample = nullptr;
            int top = ContentTop(w), ref = ExpectedTop(w, &sample);
            if (RibbonKind(w, top, ref) != RIBBON_OK) {
                Log(L"Restore Ribbon: still missing in window %p; showing the window again%ls", w,
                    CutCopyActive() ? L" (this ends Excel's cut/copy mode)" : L"");
                Reshow(w);
                Nudge(w);
            }
            WatchLayout(w);
        }
    }
    if (restoreCheck_ && (LONG)(now - restoreDue_) >= 0) {
        HWND w = restoreCheck_;
        restoreCheck_ = nullptr;
        if (IsWindow(w)) {
            HWND sample = nullptr;
            int top = ContentTop(w), ref = ExpectedTop(w, &sample);
            Log(L"After Restore Ribbon: window %p: %ls (grid at %d px, other windows at %d px, frame %d px)", w,
                KindName(RibbonKind(w, top, ref)), top, ref, TopFrameHeight(w));
        }
    }
    if (layoutWatch_.empty() && unnudge_.empty() && watchAgain_.empty() && !restoreCheck_ && !escalate_ && layoutTimer_) {
        KillTimer(msgWnd_, TIMER_LAYOUT);
        layoutTimer_ = false;
    }
}

// With every sync (at least once a second): every visible workbook window is judged, whatever
// happened to it and however late.
void Manager::CheckRibbons(DWORD now) {
    repairs_.erase(std::remove_if(repairs_.begin(), repairs_.end(), [](const Repair& r) { return !IsWindow(r.hwnd); }),
                   repairs_.end());
    verified_.erase(std::remove_if(verified_.begin(), verified_.end(),
                                   [](const std::pair<HWND, int>& v) { return !IsWindow(v.first); }),
                    verified_.end());
    std::vector<HWND> windows;
    if (Grouping()) {
        for (const GroupInfo& g : groups_)
            if (g.shown) windows.push_back(g.shown);
    } else {
        for (const TabInfo& t : tabs_) windows.push_back(t.hwnd);
    }
    if (!officeTitleBar_)
        for (const TabInfo& t : tabs_) LearnTitleBar(t.hwnd);
    for (HWND w : windows)
        if (!IsWatched(w)) CheckRibbon(w, now);
}

// ---------------------------------------------------------------------------------------------
// Hooks

void Manager::OnFrameActivated(HWND frame) {
    if (running_ && Grouping()) PostCmd(CMD_ACTIVATED, frame, frame);
}

// The user started moving, sizing, maximising or restoring a window: never undo that.
void Manager::OnFrameUserMove(HWND frame) {
    for (GroupInfo& g : groups_)
        if (g.settleHwnd == frame) g.settleHwnd = nullptr;
}

void Manager::OnFrameMoved(HWND frame) {
    if (!running_ || !Grouping() || placing_) return;
    DWORD now = GetTickCount();
    for (const GroupInfo& g : groups_)
        if (g.settleHwnd == frame && (LONG)(now - g.settleUntil) < 0) {
            ScheduleSync(0);
            return;
        }
}

// A workbook window is being destroyed (closed). If it was the one on screen for its group,
// show the neighbouring tab right away, so the window does not seem to vanish.
void Manager::OnFrameDestroying(HWND frame) {
    hidden_.erase(std::remove(hidden_.begin(), hidden_.end(), frame), hidden_.end());
    if (!running_ || !Grouping()) return;
    int gid = GroupOf(frame);
    GroupInfo* g = FindGroup(gid);
    if (!g || g->shown != frame) return;
    Snapshot(*g);
    HWND next = Neighbor(gid, frame);
    g->shown = next;
    if (next) ShowNoActivate(next, *g, L"next tab after a close");
    ScheduleSync(30);
}

void Manager::OnFrameCreating(HWND frame, CREATESTRUCTW* cs) {
    if (running_) History(frame).created = GetTickCount();
    if (!running_ || !Grouping() || !cs) return;
    int gid = (lastActive_ && IsWindow(lastActive_)) ? GroupOf(lastActive_) : 0;
    GroupInfo* g = gid ? FindGroup(gid) : nullptr;
    if (!g) return;
    createdIn_.push_back({ frame, gid });
    RECT r;
    if (g->shown && IsWindow(g->shown) && IsWindowVisible(g->shown) && !IsIconic(g->shown)) {
        if (IsZoomed(g->shown)) {
            MONITORINFO mi = {};
            mi.cbSize = sizeof(mi);
            if (!GetMonitorInfoW(MonitorFromWindow(g->shown, MONITOR_DEFAULTTONEAREST), &mi)) return;
            r = mi.rcWork;
        } else {
            GetWindowRect(g->shown, &r);
        }
    } else if (g->hasPlace) {
        r = g->rect;
    } else {
        return;
    }
    cs->x = r.left;
    cs->y = r.top;
    cs->cx = r.right - r.left;
    cs->cy = r.bottom - r.top;
}

bool Manager::OnHotkey(HWND root, bool next) {
    if (!running_ || !g_settings.showTabs || IndexOf(root) < 0) return false;
    PostCmd(next ? CMD_NEXT_TAB : CMD_PREV_TAB, root, root);
    return true;
}

// ---------------------------------------------------------------------------------------------
// Options

void Manager::SetOption(int cmd, bool v) {
    switch (cmd) {
    case CMD_SHOW_TABS: g_settings.showTabs = v; break;
    case CMD_OPT_ALIGN: g_settings.alignWindows = v; break;
    case CMD_OPT_CLOSEBTN: g_settings.showClose = v; break;
    case CMD_OPT_DBLCLICK: g_settings.dblClickNew = v; break;
    default: return;
    }
    g_settings.Save();
    if (!Grouping()) {  // every workbook window becomes a normal, independent window again
        std::vector<HWND> back = hidden_;
        ShowAllHidden();
        for (HWND h : back) WatchLayout(h);
        groups_.clear();
        for (TabInfo& t : tabs_) t.group = 0;
    }
    if (cmd == CMD_SHOW_TABS) {
        if (!v) DetachAll();
        else if (running_) UpdateHosts();
    }
    InvalidateStrips(true);
    ScheduleSync(0);
    RibbonInvalidate();
}

bool Manager::GetOption(int cmd) const {
    switch (cmd) {
    case CMD_SHOW_TABS: return g_settings.showTabs;
    case CMD_OPT_ALIGN: return g_settings.alignWindows;
    case CMD_OPT_CLOSEBTN: return g_settings.showClose;
    case CMD_OPT_DBLCLICK: return g_settings.dblClickNew;
    default: return false;
    }
}

// ---------------------------------------------------------------------------------------------
// Commands

void Manager::PostCmd(int cmd, HWND target, HWND from, int arg) {
    if (!running_ || !msgWnd_ || cmd == CMD_NONE) return;
    pending_.push_back({ cmd, target, from, arg });
    PostMessageW(msgWnd_, WM_WT_RUNCMDS, 0, 0);
}

void Manager::RunPending() {
    if (executing_) return;  // the outer loop picks new commands up
    executing_ = true;
    while (running_ && !pending_.empty()) {
        PendingCmd c = pending_.front();
        pending_.erase(pending_.begin());
        Execute(c);
    }
    executing_ = false;
}

Disp Manager::FindWindowObj(HWND frame) {
    if (!frame) return Disp();
    Disp wins = app_.GetObj(L"Windows");
    long n = wins ? wins.GetLong(L"Count", 0) : 0;
    for (long i = 1; i <= n; ++i) {
        Disp w = wins.Item(i);
        if (w && w.GetHwnd(L"Hwnd") == frame) return w;
    }
    return Disp();
}

void Manager::ActivateViaExcel(HWND target) {
    Disp w = FindWindowObj(target);
    HRESULT hr = w ? w.Call(L"Activate") : E_FAIL;
    if (FAILED(hr)) {
        LogV(L"Window.Activate failed (0x%08lX); activating the window directly", (unsigned long)hr);
        SetForegroundWindow(target);
    }
}

void Manager::SwitchTo(HWND target, HWND from) {
    if (!IsWindow(target)) {
        ScheduleSync(0);
        return;
    }
    if (target == from && IsWindowVisible(target) && !IsIconic(target)) return;
    if (ExcelBusy()) {  // e.g. a cell is being edited: finish that first (Enter / Esc)
        MessageBeep(MB_OK);
        return;
    }
    if (Grouping()) {
        if (GroupInfo* g = FindGroup(GroupOf(target))) SwitchShown(*g, target);
    } else if (IsIconic(target)) {
        ShowWindow(target, SW_RESTORE);
    }
    ActivateViaExcel(target);
    lastActive_ = target;
    ScheduleSync(20);
}

// Returns false if the window is still open afterwards (e.g. the user pressed Cancel).
bool Manager::CloseWindow(HWND target) {
    Disp w = FindWindowObj(target);
    if (!w) return !IsWindow(target);
    VARIANT r;
    VariantInit(&r);
    HRESULT hr = w.Call(L"Close", 0, nullptr, &r);
    bool cancelled = FAILED(hr) || (r.vt == VT_BOOL && r.boolVal == VARIANT_FALSE && IsWindow(target));
    VariantClear(&r);
    if (FAILED(hr)) LogV(L"Window.Close failed (0x%08lX)", (unsigned long)hr);
    ScheduleSync(20);
    return !cancelled;
}

void Manager::SaveWorkbook(HWND target, HWND from) {
    Disp w = FindWindowObj(target);
    Disp wb = w ? w.GetObj(L"Parent") : Disp();
    if (!wb) return;
    if (!wb.GetStr(L"Path").empty()) {
        HRESULT hr = wb.Call(L"Save");
        if (FAILED(hr)) Log(L"Save failed (0x%08lX)", (unsigned long)hr);
        return;
    }
    // Never saved before: switch to it and run Excel's own Save command (shows "Save As").
    if (target != from) SwitchTo(target, from);
    Disp bars = app_.GetObj(L"CommandBars");
    VARIANT a;
    VariantInit(&a);
    a.vt = VT_BSTR;
    a.bstrVal = SysAllocString(L"FileSave");
    HRESULT hr = bars ? bars.Call(L"ExecuteMso", 1, &a) : E_FAIL;
    VariantClear(&a);
    if (FAILED(hr)) {
        Disp dlgs = app_.GetObj(L"Dialogs");
        Disp dlg = dlgs ? dlgs.Item(5 /* xlDialogSaveAs */) : Disp();
        if (dlg) dlg.Call(L"Show");
    }
}

void Manager::ShowAbout(HWND owner) {
    std::wstring msg = std::wstring(WT_NAME) + L" " + WT_VERSION + (sizeof(void*) == 8 ? L" (64-bit)" : L" (32-bit)") +
                       L"\n\nShows every open workbook as a tab above the grid.\n\n"
                       L"\x2022 Click a tab to switch workbooks (Ctrl+Alt+Left / Right from the keyboard).\n"
                       L"\x2022 Middle-click or press x to close a tab.\n"
                       L"\x2022 Drag tabs to reorder them.\n"
                       L"\x2022 Right-click a tab: Move to New Window, Move to Window, Merge All Windows, ...\n"
                       L"\x2022 Double-click the empty part of the bar for a new workbook.\n"
                       L"\x2022 Ribbon missing in a window? Right-click a tab > Restore Ribbon in This Window.\n"
                       L"\x2022 Turn the bar on or off on the View tab (Workbook Tabs group).\n\n"
                       L"Log file:\n" +
                       LogPath();
    MessageBoxW(owner && IsWindow(owner) ? owner : nullptr, msg.c_str(), WT_NAME, MB_OK | MB_ICONINFORMATION);
}

void Manager::Execute(const PendingCmd& c) {
    switch (c.cmd) {
    case CMD_ACTIVATE:
        SwitchTo(c.target, c.from);
        break;
    case CMD_ACTIVATED:
        ShowActive(c.target);
        break;
    case CMD_PREV_TAB:
    case CMD_NEXT_TAB: {
        std::vector<HWND> list;
        StripTabs(c.from, list);
        int n = (int)list.size();
        int i = (int)(std::find(list.begin(), list.end(), c.from) - list.begin());
        if (n > 1 && i < n) SwitchTo(list[(i + (c.cmd == CMD_NEXT_TAB ? 1 : n - 1)) % n], c.from);
        break;
    }
    case CMD_CLOSE:
        CloseWindow(c.target);
        break;
    case CMD_CLOSE_OTHERS:
    case CMD_CLOSE_RIGHT:
    case CMD_CLOSE_ALL: {
        std::vector<HWND> list;  // the tabs of the window the command came from
        StripTabs(c.from ? c.from : c.target, list);
        int idx = (int)(std::find(list.begin(), list.end(), c.target) - list.begin());
        std::vector<HWND> victims;
        for (int i = 0; i < (int)list.size(); ++i) {
            if (c.cmd == CMD_CLOSE_OTHERS && list[i] == c.target) continue;
            if (c.cmd == CMD_CLOSE_RIGHT && i <= idx) continue;
            victims.push_back(list[i]);
        }
        for (HWND h : victims) {
            if (!running_) break;
            if (!IsWindow(h)) continue;
            if (!CloseWindow(h)) break;  // user cancelled a save prompt: stop here
        }
        if (running_ && c.cmd != CMD_CLOSE_ALL && IsWindow(c.target) && c.target != ActiveHwnd())
            SwitchTo(c.target, nullptr);
        break;
    }
    case CMD_SAVE:
        SaveWorkbook(c.target, c.from);
        break;
    case CMD_SAVE_ALL: {
        Disp wbs = app_.GetObj(L"Workbooks");
        long n = wbs ? wbs.GetLong(L"Count", 0) : 0;
        for (long i = 1; i <= n; ++i) {
            Disp wb = wbs.Item(i);
            if (!wb || wb.GetBool(L"Saved", true) || wb.GetBool(L"ReadOnly", false)) continue;
            if (wb.GetStr(L"Path").empty()) continue;  // never saved: needs a file name, skip
            HRESULT hr = wb.Call(L"Save");
            if (FAILED(hr)) Log(L"Save failed for %ls (0x%08lX)", wb.GetStr(L"Name").c_str(), (unsigned long)hr);
        }
        break;
    }
    case CMD_COPY_PATH: {
        const TabInfo* t = Find(c.target);
        if (t && !t->fullName.empty()) CopyText(msgWnd_, t->fullName);
        break;
    }
    case CMD_OPEN_FOLDER: {
        const TabInfo* t = Find(c.target);
        if (t) OpenFolder(t->fullName, t->path);
        break;
    }
    case CMD_NEW: {
        if (c.from && IsWindow(c.from)) lastActive_ = c.from;
        Disp wbs = app_.GetObj(L"Workbooks");
        HRESULT hr = wbs ? wbs.Call(L"Add") : E_FAIL;
        if (FAILED(hr)) Log(L"Workbooks.Add failed (0x%08lX)", (unsigned long)hr);
        break;
    }
    case CMD_GROUP_NEW:
        SplitTab(c.target);
        break;
    case CMD_GROUP_MOVE:
        MoveTabToGroup(c.target, c.arg);
        break;
    case CMD_GROUP_MERGE:
        MergeAll(c.from);
        break;
    case CMD_OPT_ALIGN:
    case CMD_OPT_CLOSEBTN:
    case CMD_OPT_DBLCLICK:
        SetOption(c.cmd, !GetOption(c.cmd));
        break;
    case CMD_OPT_THEME_AUTO:
    case CMD_OPT_THEME_LIGHT:
    case CMD_OPT_THEME_DARK:
        g_settings.theme = c.cmd == CMD_OPT_THEME_LIGHT ? THEME_LIGHT : c.cmd == CMD_OPT_THEME_DARK ? THEME_DARK : THEME_AUTO;
        g_settings.Save();
        dark_ = !OfficeUsesDarkTheme(excelMajor_);  // force a repaint
        CheckTheme();
        break;
    case CMD_HIDE_TABS:
        SetOption(CMD_SHOW_TABS, false);
        break;
    case CMD_SHOW_TABS:
        SetOption(CMD_SHOW_TABS, true);
        break;
    case CMD_ABOUT:
        ShowAbout(c.from);
        break;
    case CMD_RESTORE_RIBBON:
        RestoreRibbon(c.from && IsWindow(c.from) ? c.from : c.target);
        break;
    default:
        break;
    }
    ScheduleSync(30);
}
