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
    expectedTop_ = 0;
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

HWND Manager::Neighbor(int id, HWND leaving) const {
    std::vector<HWND> m = Members(id);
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
    int dock = TopDockHeight(w);
    bool healthy = dock >= 0 ? dock >= Scale(20, DpiForWindow(w)) : !IsWatched(w);
    if (top > 0 && healthy) g.goodTop = top;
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

// Shows (and activates) a window exactly where its group is.
void Manager::PlaceAndShow(HWND w, const GroupInfo& g) {
    placing_ = true;
    DisableTransitions(w);
    if (g.hasPlace) {
        WINDOWPLACEMENT p = g.place;
        p.length = sizeof(p);
        p.flags = 0;
        p.showCmd = g.maximized ? SW_SHOWMAXIMIZED : SW_SHOWNORMAL;
        SetWindowPlacement(w, &p);
        if (g.maximized) {
            HMONITOR want = MonitorFromRect(&g.rect, MONITOR_DEFAULTTONEAREST);
            if (MonitorFromWindow(w, MONITOR_DEFAULTTONEAREST) != want) {
                MONITORINFO mi = {};
                mi.cbSize = sizeof(mi);
                if (GetMonitorInfoW(want, &mi)) {
                    ShowWindow(w, SW_RESTORE);
                    SetWindowPos(w, nullptr, mi.rcWork.left, mi.rcWork.top, mi.rcWork.right - mi.rcWork.left,
                                 mi.rcWork.bottom - mi.rcWork.top, SWP_NOZORDER | SWP_NOACTIVATE);
                    ShowWindow(w, SW_MAXIMIZE);
                }
            }
        } else {
            RECT r;
            GetWindowRect(w, &r);
            if (!EqualRect(&r, &g.rect))
                SetWindowPos(w, nullptr, g.rect.left, g.rect.top, g.rect.right - g.rect.left,
                             g.rect.bottom - g.rect.top, SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
        }
    } else {
        ShowWindow(w, IsIconic(w) ? SW_RESTORE : SW_SHOW);
    }
    placing_ = false;
    hidden_.erase(std::remove(hidden_.begin(), hidden_.end(), w), hidden_.end());
    WatchLayout(w, g.goodTop);
}

// Shows a hidden window of a group without activating it (used while Excel closes a window).
void Manager::ShowNoActivate(HWND w, const GroupInfo& g) {
    placing_ = true;
    DisableTransitions(w);
    if (g.hasPlace && !g.maximized && !IsZoomed(w) && !IsIconic(w))
        SetWindowPos(w, nullptr, g.rect.left, g.rect.top, g.rect.right - g.rect.left, g.rect.bottom - g.rect.top,
                     SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOOWNERZORDER);  // still hidden: moves invisibly
    ShowWindow(w, SW_SHOWNA);
    placing_ = false;
    hidden_.erase(std::remove(hidden_.begin(), hidden_.end(), w), hidden_.end());
    if (GroupInfo* gg = FindGroup(g.id)) {
        if (!AtPlace(w, *gg)) {  // size/state still off: fix it as soon as it is active
            gg->settleHwnd = w;
            gg->settleUntil = GetTickCount() + kSettleMs;
            gg->settleTries = 0;
        }
        WatchLayout(w, gg->goodTop);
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
}

void Manager::ShowAllHidden() {
    std::vector<HWND> hs;
    hs.swap(hidden_);
    for (HWND h : hs)
        if (IsWindow(h) && !IsWindowVisible(h)) {
            DisableTransitions(h);
            ShowWindow(h, SW_SHOWNA);
        }
}

// Makes <target> the window on screen for group <g>: it takes the place of the current one,
// which is then hidden.
void Manager::SwitchShown(GroupInfo& g, HWND target) {
    int gid = g.id;
    HWND prev = g.shown;
    if (prev && prev != target && IsWindow(prev)) Snapshot(g);
    if (!g.hasPlace && IsWindowVisible(target) && !IsIconic(target)) {
        g.shown = target;
        Snapshot(g);
    }
    if (!IsWindowVisible(target) || IsIconic(target) || !AtPlace(target, g)) PlaceAndShow(target, g);
    GroupInfo* gg = FindGroup(gid);
    if (!gg) return;
    gg->shown = target;
    if (prev != target) WatchLayout(target, gg->goodTop);
    if (prev && prev != target && IsWindow(prev) && GroupOf(prev) == gid) HideWindow(prev);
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
            bool fresh = IsRecent(active, now);
            SwitchShown(*g, active);
            g = FindGroup(gid);
            if (g && fresh) {  // Excel may still move a window it has just opened
                g->settleHwnd = active;
                g->settleUntil = now + kSettleMs;
                g->settleTries = 0;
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
                pick = members.front();
                ShowNoActivate(pick, *g);
                g = FindGroup(gid);
                if (!g) continue;
            }
            g->shown = pick;
        }
        bool settling = g->settleHwnd && g->settleHwnd == g->shown && (LONG)(now - g->settleUntil) < 0;
        if (settling) {
            if (g->hasPlace && GetActiveWindow() == g->shown && IsWindowVisible(g->shown) && !AtPlace(g->shown, *g) &&
                g->settleTries < 1) {
                ++g->settleTries;
                PlaceAndShow(g->shown, *g);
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
    if (g->shown != h || !IsWindowVisible(h)) SwitchShown(*g, h);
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
            PlaceAndShow(next, *g);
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
    PlaceAndShow(t, *gn);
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
            ShowNoActivate(next, *g);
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
// Ribbon layout watch

// Where the grid area (XLDESK) starts, in the window's client coordinates. Below the title bar,
// the ribbon and the formula bar in a healthy window; much higher when the ribbon is missing.
int Manager::ContentTop(HWND frame) {
    HWND desk = Host::FindDesk(frame);
    if (!desk || !IsWindowVisible(desk)) return -1;
    RECT r;
    GetWindowRect(desk, &r);
    POINT p = { r.left, r.top };
    ScreenToClient(frame, &p);
    return p.y;
}

// Height of Excel's top command-bar area, which holds the ribbon and the title-bar icons:
// -1 if the window has no such area (unknown layout), 0 if it is hidden or empty.
int Manager::TopDockHeight(HWND frame) {
    HWND dock = FindWindowExW(frame, nullptr, L"MsoCommandBarDock", L"MsoDockTop");
    if (!dock) return -1;
    if (!IsWindowVisible(dock)) return 0;
    RECT r;
    GetWindowRect(dock, &r);
    return r.bottom - r.top;
}

// True if the ribbon of <w> is missing: its command-bar area is empty and the grid starts clearly
// higher than in a window whose ribbon is there. <refTop> is the grid position in the window shown
// before (used when the command-bar area cannot be found).
bool Manager::RibbonMissing(HWND w, int refTop) {
    int top = ContentTop(w);
    if (top < 0) return false;
    UINT dpi = DpiForWindow(w);
    int dock = TopDockHeight(w);
    if (dock >= Scale(20, dpi)) {
        expectedTop_ = top;  // ribbon present: remember where the grid starts
        return false;
    }
    int tolerance = Scale(24, dpi);
    if (dock < 0) return refTop > 0 && top + tolerance < refTop;
    int ref = std::max(refTop, expectedTop_);
    return ref > 0 && top + tolerance < ref;
}

bool Manager::IsWatched(HWND w) const {
    for (const LayoutWatch& c : layoutWatch_)
        if (c.hwnd == w) return true;
    return false;
}

void Manager::WatchLayout(HWND w, int refTop) {
    if (!w || !msgWnd_ || !running_) return;
    DWORD now = GetTickCount();
    // A window shown again starts a fresh repair episode.
    repairs_.erase(std::remove_if(repairs_.begin(), repairs_.end(), [w](const Repair& r) { return r.hwnd == w; }),
                   repairs_.end());
    bool found = false;
    for (LayoutWatch& c : layoutWatch_)
        if (c.hwnd == w) {
            c.refTop = refTop;
            c.start = now;
            c.step = 0;
            found = true;
        }
    if (!found) layoutWatch_.push_back({ w, refTop, now, 0, 0 });
    EnsureLayoutTimer();
}

void Manager::EnsureLayoutTimer() {
    if (!layoutTimer_ && msgWnd_) {
        SetTimer(msgWnd_, TIMER_LAYOUT, 50, nullptr);
        layoutTimer_ = true;
    }
}

// One pixel smaller now, back to the old size a moment later (see CheckLayouts): Excel lays
// the window out again, including the ribbon.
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
    // Check watched windows a few times after they were shown.
    static const DWORD kDue[] = { 150, 500, 1200, 2500 };
    const int kSteps = (int)(sizeof(kDue) / sizeof(kDue[0]));
    for (size_t i = 0; i < layoutWatch_.size();) {
        LayoutWatch& c = layoutWatch_[i];
        bool drop = !IsWindow(c.hwnd);
        if (!drop && now - c.start >= kDue[c.step]) {
            bool nudging = false;
            for (const Unnudge& u : unnudge_)
                if (u.hwnd == c.hwnd) nudging = true;
            if (!nudging && IsWindowVisible(c.hwnd) && !IsIconic(c.hwnd) && c.nudges < 3 &&
                RibbonMissing(c.hwnd, c.refTop)) {
                Log(L"The ribbon of window %p was not laid out (grid at %d px, command bar %d px, expected %d px): "
                    L"refreshing",
                    c.hwnd, ContentTop(c.hwnd), TopDockHeight(c.hwnd), std::max(c.refTop, expectedTop_));
                Nudge(c.hwnd);
                ++c.nudges;
            }
            if (++c.step >= kSteps) drop = true;
        }
        if (drop) layoutWatch_.erase(layoutWatch_.begin() + i);
        else ++i;
    }
    if (layoutWatch_.empty() && unnudge_.empty() && layoutTimer_) {
        KillTimer(msgWnd_, TIMER_LAYOUT);
        layoutTimer_ = false;
    }
}

// Runs with every sync (at least once a second): any visible workbook window whose ribbon is
// missing - whatever the cause, and however late - is refreshed, with growing pauses so a ribbon
// that is hidden on purpose (e.g. "Auto-hide Ribbon") is not resized over and over.
void Manager::CheckRibbons(DWORD now) {
    static const DWORD kPause[] = { 1000, 2000, 4000, 8000, 15000, 30000, 60000 };
    const int kMaxAttempts = (int)(sizeof(kPause) / sizeof(kPause[0]));
    repairs_.erase(std::remove_if(repairs_.begin(), repairs_.end(), [](const Repair& r) { return !IsWindow(r.hwnd); }),
                   repairs_.end());
    std::vector<HWND> windows;
    if (Grouping()) {
        for (const GroupInfo& g : groups_)
            if (g.shown) windows.push_back(g.shown);
    } else {
        for (const TabInfo& t : tabs_) windows.push_back(t.hwnd);
    }
    for (HWND w : windows) {
        if (!IsWindow(w) || !IsWindowVisible(w) || IsIconic(w) || IsWatched(w)) continue;
        bool nudging = false;
        for (const Unnudge& u : unnudge_)
            if (u.hwnd == w) nudging = true;
        if (nudging) continue;
        GroupInfo* g = Grouping() ? FindGroup(GroupOf(w)) : nullptr;
        bool missing = RibbonMissing(w, g ? g->goodTop : 0);
        auto it = std::find_if(repairs_.begin(), repairs_.end(), [w](const Repair& r) { return r.hwnd == w; });
        if (!missing) {
            if (it != repairs_.end()) {
                if (it->attempts > 0) Log(L"The ribbon of window %p is back (after %d refreshes)", w, it->attempts);
                repairs_.erase(it);
            }
            continue;
        }
        if (it == repairs_.end()) {
            repairs_.push_back({ w, 0, now });
            it = repairs_.end() - 1;
        }
        if (it->attempts >= kMaxAttempts || (LONG)(now - it->nextAt) < 0) continue;
        Log(L"The ribbon of window %p is missing (grid at %d px, command bar %d px, expected %d px): refreshing (%d)",
            w, ContentTop(w), TopDockHeight(w), expectedTop_, it->attempts + 1);
        Nudge(w);
        it->nextAt = now + kPause[it->attempts];
        ++it->attempts;
    }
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
    if (next) ShowNoActivate(next, *g);
    ScheduleSync(30);
}

void Manager::OnFrameCreating(HWND frame, CREATESTRUCTW* cs) {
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
        int ref = 0;
        for (const GroupInfo& g : groups_) ref = std::max(ref, g.goodTop);
        std::vector<HWND> back = hidden_;
        ShowAllHidden();
        for (HWND h : back) WatchLayout(h, ref);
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
    default:
        break;
    }
    ScheduleSync(30);
}
