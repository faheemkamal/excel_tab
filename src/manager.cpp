#include "manager.h"
#include <algorithm>
#include <cstring>

Manager g_mgr;

namespace {
const wchar_t kMsgClass[] = L"WorkbookTabsMsgWnd";
const UINT_PTR TIMER_SYNC = 1;
const UINT_PTR TIMER_POLL = 2;
const UINT WM_WT_RUNCMDS = WM_APP + 1;
const UINT WM_WT_CLEANUP = WM_APP + 2;
const DWORD kAlignWindowMs = 5000;  // new windows activated within this time get aligned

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
    // its messages (single-window mode) are then in physical pixels on every monitor.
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

    running_ = true;
    CheckTheme();
    SetTimer(msgWnd_, TIMER_POLL, 1000, nullptr);
    ScheduleSync(0);
    return true;
}

void Manager::Stop() {
    bool was = running_;
    running_ = false;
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
    DetachAll();
    if (msgWnd_) {
        KillTimer(msgWnd_, TIMER_SYNC);
        KillTimer(msgWnd_, TIMER_POLL);
        SetWindowLongPtrW(msgWnd_, GWLP_USERDATA, 0);
        DestroyWindow(msgWnd_);
        msgWnd_ = nullptr;
    }
    syncTimer_ = false;
    tabs_.clear();
    pending_.clear();
    attachFailures_.clear();
    pendingAlign_.clear();
    lastActive_ = nullptr;
    app_.reset();
    if (was) Log(L"Disconnected.");
}

void Manager::OnStartupComplete() { ScheduleSync(0); }

// Called (via the frame subclass in host.cpp) when a workbook window has just been minimised.
void Manager::OnFrameMinimized(HWND frame) {
    if (!running_ || !g_settings.alignWindows || groupMinimizing_ || IndexOf(frame) < 0) return;
    PostCmd(CMD_MINIMIZE_GROUP, frame, frame);
}

// All workbook windows sit on top of each other in single-window mode, so minimising the front
// one would just uncover the next workbook. Minimise the others on the same monitor as well.
void Manager::MinimizeGroup(HWND minimized) {
    if (!g_settings.alignWindows || !IsWindow(minimized) || !IsIconic(minimized)) return;
    HMONITOR mon = MonitorFromWindow(minimized, MONITOR_DEFAULTTONEAREST);  // uses the restore position
    std::vector<HWND> others;
    for (const TabInfo& t : tabs_)
        if (t.hwnd != minimized && IsWindowVisible(t.hwnd) && !IsIconic(t.hwnd) &&
            MonitorFromWindow(t.hwnd, MONITOR_DEFAULTTONEAREST) == mon)
            others.push_back(t.hwnd);
    groupMinimizing_ = true;
    for (HWND h : others) ShowWindow(h, SW_SHOWMINNOACTIVE);
    groupMinimizing_ = false;
}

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
            if (!w.GetBool(L"Visible", true)) continue;  // e.g. PERSONAL.XLSB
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

void Manager::SyncNow() {
    if (!running_ || syncing_) return;
    syncing_ = true;
    std::vector<TabInfo> found;
    if (!Enumerate(found)) {
        syncing_ = false;
        return;
    }
    // Keep the user's tab order; append windows we have not seen before.
    std::vector<TabInfo> merged;
    merged.reserve(found.size());
    std::vector<HWND> added;
    for (const TabInfo& t : tabs_)
        for (const TabInfo& f : found)
            if (f.hwnd == t.hwnd) { merged.push_back(f); break; }
    for (const TabInfo& f : found) {
        bool known = false;
        for (const TabInfo& m : merged)
            if (m.hwnd == f.hwnd) { known = true; break; }
        if (!known) { merged.push_back(f); added.push_back(f.hwnd); }
    }
    bool changed = merged != tabs_;
    tabs_.swap(merged);

    HWND active = ActiveHwnd();
    DWORD now = GetTickCount();
    // Single-window mode: a workbook that was just opened/created takes the place of the window
    // that was active before it.
    if (lastActive_ && IsWindow(lastActive_) && IndexOf(lastActive_) >= 0)
        for (HWND h : added) pendingAlign_.push_back({ h, lastActive_, now });
    for (size_t i = 0; i < pendingAlign_.size();) {
        PendingAlign& p = pendingAlign_[i];
        bool expired = (now - p.when) > kAlignWindowMs || !IsWindow(p.hwnd) || !IsWindow(p.ref);
        if (!expired && p.hwnd == active) {
            if (g_settings.alignWindows && p.ref != active) AlignWindow(p.hwnd, p.ref);
            expired = true;
        }
        if (expired) pendingAlign_.erase(pendingAlign_.begin() + i);
        else ++i;
    }
    if (active && IndexOf(active) >= 0) lastActive_ = active;

    UpdateHosts();
    if (changed) InvalidateStrips(true);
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

void Manager::MoveTab(int from, int to) {
    int n = (int)tabs_.size();
    if (from < 0 || from >= n || to < 0 || to >= n || from == to) return;
    TabInfo t = tabs_[from];
    tabs_.erase(tabs_.begin() + from);
    tabs_.insert(tabs_.begin() + to, t);
    InvalidateStrips(true);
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
    if (cmd == CMD_SHOW_TABS) {
        if (!v) DetachAll();
        else if (running_) UpdateHosts();
        ScheduleSync(0);
    } else {
        InvalidateStrips(true);
    }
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

void Manager::PostCmd(int cmd, HWND target, HWND from) {
    if (!running_ || !msgWnd_ || cmd == CMD_NONE) return;
    pending_.push_back({ cmd, target, from });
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

void Manager::AlignWindow(HWND target, HWND ref) {
    if (!IsWindow(target) || !IsWindow(ref) || target == ref || IsIconic(ref)) return;
    WINDOWPLACEMENT pr = {};
    pr.length = sizeof(pr);
    if (!GetWindowPlacement(ref, &pr)) return;
    HMONITOR refMon = MonitorFromWindow(ref, MONITOR_DEFAULTTONEAREST);
    if (IsZoomed(ref)) {
        if (IsZoomed(target) && MonitorFromWindow(target, MONITOR_DEFAULTTONEAREST) == refMon) return;
        WINDOWPLACEMENT p = pr;
        p.length = sizeof(p);
        p.flags = 0;
        p.showCmd = SW_SHOWMAXIMIZED;
        SetWindowPlacement(target, &p);
        if (MonitorFromWindow(target, MONITOR_DEFAULTTONEAREST) != refMon) {
            // The restore position of the reference window is on another monitor; maximise the
            // target on the reference window's monitor explicitly.
            MONITORINFO mi = {};
            mi.cbSize = sizeof(mi);
            if (GetMonitorInfoW(refMon, &mi)) {
                ShowWindow(target, SW_SHOWNOACTIVATE);
                SetWindowPos(target, nullptr, mi.rcWork.left, mi.rcWork.top, mi.rcWork.right - mi.rcWork.left,
                             mi.rcWork.bottom - mi.rcWork.top, SWP_NOZORDER | SWP_NOACTIVATE);
                ShowWindow(target, SW_MAXIMIZE);
            }
        }
    } else {
        RECT rr;
        GetWindowRect(ref, &rr);
        if (IsZoomed(target) || IsIconic(target)) {
            WINDOWPLACEMENT p = pr;
            p.length = sizeof(p);
            p.flags = 0;
            p.showCmd = SW_SHOWNOACTIVATE;
            SetWindowPlacement(target, &p);
        }
        RECT rt;
        GetWindowRect(target, &rt);
        if (!EqualRect(&rt, &rr))
            SetWindowPos(target, nullptr, rr.left, rr.top, rr.right - rr.left, rr.bottom - rr.top,
                         SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
    }
}

void Manager::SwitchTo(HWND target, HWND from) {
    if (!IsWindow(target)) {
        ScheduleSync(0);
        return;
    }
    if (target == from) return;
    if (g_settings.alignWindows && from && IsWindow(from) && !IsIconic(from)) AlignWindow(target, from);
    else if (IsIconic(target)) ShowWindow(target, SW_RESTORE);
    Disp w = FindWindowObj(target);
    HRESULT hr = w ? w.Call(L"Activate") : E_FAIL;
    if (FAILED(hr)) {
        LogV(L"Window.Activate failed (0x%08lX); activating the window directly", (unsigned long)hr);
        SetForegroundWindow(target);
    }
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
                       L"\x2022 Click a tab to switch workbooks.\n"
                       L"\x2022 Middle-click or press x to close a tab.\n"
                       L"\x2022 Drag tabs to reorder them.\n"
                       L"\x2022 Right-click a tab for more commands and options.\n"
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
    case CMD_CLOSE:
        CloseWindow(c.target);
        break;
    case CMD_CLOSE_OTHERS:
    case CMD_CLOSE_RIGHT:
    case CMD_CLOSE_ALL: {
        int idx = IndexOf(c.target);
        std::vector<HWND> victims;
        for (size_t i = 0; i < tabs_.size(); ++i) {
            HWND h = tabs_[i].hwnd;
            if (c.cmd == CMD_CLOSE_OTHERS && h == c.target) continue;
            if (c.cmd == CMD_CLOSE_RIGHT && (idx < 0 || (int)i <= idx)) continue;
            victims.push_back(h);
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
    case CMD_MINIMIZE_GROUP:
        MinimizeGroup(c.target);
        break;
    default:
        break;
    }
    ScheduleSync(30);
}
