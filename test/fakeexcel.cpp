// Test harness for Workbook Tabs: a fake "Excel" that reproduces the window structure
// (XLMAIN > XLDESK > EXCEL7 plus ribbon / formula bar / status bar), the parts of the object model
// the add-in uses (Application, Workbooks, Workbook, Windows, Window, CommandBars) and the AppEvents
// connection point. It loads the real add-in DLL through COM, exactly like Excel does
// (CoCreateInstance on the registered CLSID -> IDTExtensibility2), then runs scripted UI tests.
//
// Flags: --pessimistic  the desk does NOT resize the grid on WM_SIZE; the frame sizes the grid
//                       from the desk's full window size instead (worst case for the add-in)
//        --raise-desk   the frame's layout code raises XLDESK to the top of the z-order
#ifndef UNICODE
#define UNICODE
#endif
#ifndef _UNICODE
#define _UNICODE
#endif
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX
#include <windows.h>
#include <windowsx.h>
#include <ole2.h>
#include <oleauto.h>
#include <olectl.h>
#include <ocidl.h>
#include <algorithm>
#include <cstdarg>
#include <cstdio>
#include <cstring>
#include <cwctype>
#include <functional>
#include <string>
#include <vector>

// ---- the add-in's identity and the Office interfaces ----
static const CLSID CLSID_WorkbookTabs = { 0xCC654D52, 0x4670, 0x4117, { 0x97, 0xE4, 0xED, 0x04, 0x8A, 0x96, 0x21, 0x79 } };
static const IID IID_IDTExtensibility2 = { 0xB65AD801, 0xABAF, 0x11D0, { 0xBB, 0x8B, 0x00, 0xA0, 0xC9, 0x0F, 0x27, 0x44 } };
static const IID IID_IRibbonExtensibility = { 0x000C0396, 0x0000, 0x0000, { 0xC0, 0, 0, 0, 0, 0, 0, 0x46 } };
static const IID DIID_AppEvents = { 0x00024413, 0x0000, 0x0000, { 0xC0, 0, 0, 0, 0, 0, 0, 0x46 } };
enum ext_ConnectMode { ext_cm_AfterStartup = 0, ext_cm_Startup = 1 };
enum ext_DisconnectMode { ext_dm_HostShutdown = 0, ext_dm_UserClosed = 1 };
struct IDTExtensibility2 : public IDispatch {
    virtual HRESULT STDMETHODCALLTYPE OnConnection(IDispatch*, ext_ConnectMode, IDispatch*, SAFEARRAY**) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnDisconnection(ext_DisconnectMode, SAFEARRAY**) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnAddInsUpdate(SAFEARRAY**) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnStartupComplete(SAFEARRAY**) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnBeginShutdown(SAFEARRAY**) = 0;
};
struct IRibbonExtensibility : public IDispatch {
    virtual HRESULT STDMETHODCALLTYPE GetCustomUI(BSTR, BSTR*) = 0;
};
enum : DISPID {
    XL_WindowActivate = 0x0614, XL_SheetChange = 0x061C, XL_NewWorkbook = 0x061D, XL_WorkbookOpen = 0x061F,
    XL_WorkbookBeforeClose = 0x0622, XL_WorkbookAfterSave = 0x0B5F, XL_SheetSelectionChange = 0x0616
};
#define WM_WT_TEST_COUNT (WM_APP + 0x50)
#define WM_WT_TEST_TABRECT (WM_APP + 0x51)
#define WM_WT_TEST_CAPTION (WM_APP + 0x52)
#define WM_WT_TEST_FLAGS (WM_APP + 0x53)
#define WM_WT_TEST_CMD (WM_APP + 0x54)
#define WM_WT_TEST_GROUP (WM_APP + 0x55)
// add-in command ids used by the tests (src/manager.h)
enum { CMD_GROUP_NEW = 11, CMD_GROUP_MOVE = 12, CMD_GROUP_MERGE = 13, CMD_RESTORE_RIBBON = 25 };

// ---- test bookkeeping ----
static int g_pass = 0, g_fail = 0;
static void Check(bool ok, const char* fmt, ...) {
    char buf[600];
    va_list ap;
    va_start(ap, fmt);
    vsnprintf(buf, sizeof(buf), fmt, ap);
    va_end(ap);
    printf("%s  %s\n", ok ? "PASS" : "FAIL", buf);
    fflush(stdout);
    (ok ? g_pass : g_fail)++;
}
static void Note(const char* fmt, ...) {
    va_list ap;
    va_start(ap, fmt);
    printf("----  ");
    vprintf(fmt, ap);
    printf("\n");
    va_end(ap);
    fflush(stdout);
}
static std::string Narrow(const std::wstring& w) {
    char b[1024];
    WideCharToMultiByte(CP_UTF8, 0, w.c_str(), -1, b, sizeof(b), nullptr, nullptr);
    return b;
}
static void Pump(int ms) {
    DWORD end = GetTickCount() + ms;
    MSG msg;
    do {
        while (PeekMessageW(&msg, nullptr, 0, 0, PM_REMOVE)) {
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
        Sleep(5);
    } while ((LONG)(GetTickCount() - end) < 0);
}

// ---- generic IDispatch with named members ----
class DispObj : public IDispatch {
public:
    using Fn = std::function<HRESULT(WORD, DISPPARAMS*, VARIANT*)>;
    virtual ~DispObj() = default;
    void Add(const wchar_t* name, Fn fn) {
        names_.push_back(name);
        fns_.push_back(std::move(fn));
    }
    STDMETHODIMP QueryInterface(REFIID riid, void** ppv) override {
        if (!ppv) return E_POINTER;
        if (IsEqualIID(riid, IID_IUnknown) || IsEqualIID(riid, IID_IDispatch)) {
            *ppv = static_cast<IDispatch*>(this);
            AddRef();
            return S_OK;
        }
        return QueryExtra(riid, ppv);
    }
    virtual HRESULT QueryExtra(REFIID, void** ppv) {
        *ppv = nullptr;
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() override { return (ULONG)++refs_; }
    STDMETHODIMP_(ULONG) Release() override { return (ULONG)--refs_; }  // owned by the harness
    STDMETHODIMP GetTypeInfoCount(UINT* n) override { *n = 0; return S_OK; }
    STDMETHODIMP GetTypeInfo(UINT, LCID, ITypeInfo**) override { return E_NOTIMPL; }
    STDMETHODIMP GetIDsOfNames(REFIID, LPOLESTR* names, UINT n, LCID, DISPID* ids) override {
        for (UINT i = 0; i < n; i++) ids[i] = DISPID_UNKNOWN;
        for (size_t k = 0; k < names_.size(); k++)
            if (!lstrcmpiW(names_[k], names[0])) {
                ids[0] = (DISPID)(k + 1);
                return n == 1 ? S_OK : DISP_E_UNKNOWNNAME;
            }
        if (std::find(unknown.begin(), unknown.end(), std::wstring(names[0])) == unknown.end())
            unknown.push_back(names[0]);
        return DISP_E_UNKNOWNNAME;
    }
    STDMETHODIMP Invoke(DISPID id, REFIID, LCID, WORD flags, DISPPARAMS* p, VARIANT* res, EXCEPINFO*, UINT*) override {
        if (id < 1 || id > (DISPID)fns_.size()) return DISP_E_MEMBERNOTFOUND;
        VARIANT dummy;
        VariantInit(&dummy);
        HRESULT hr = fns_[id - 1](flags, p, res ? res : &dummy);
        VariantClear(&dummy);
        return hr;
    }
    LONG refs_ = 1;
    static std::vector<std::wstring> unknown;

private:
    std::vector<const wchar_t*> names_;
    std::vector<Fn> fns_;
};
std::vector<std::wstring> DispObj::unknown;

static HRESULT RetStr(VARIANT* r, const std::wstring& s) { VariantInit(r); r->vt = VT_BSTR; r->bstrVal = SysAllocString(s.c_str()); return S_OK; }
static HRESULT RetBool(VARIANT* r, bool b) { VariantInit(r); r->vt = VT_BOOL; r->boolVal = b ? VARIANT_TRUE : VARIANT_FALSE; return S_OK; }
static HRESULT RetLong(VARIANT* r, long v) { VariantInit(r); r->vt = VT_I4; r->lVal = v; return S_OK; }
static HRESULT RetDisp(VARIANT* r, IDispatch* d) { VariantInit(r); r->vt = VT_DISPATCH; r->pdispVal = d; if (d) d->AddRef(); return S_OK; }
static long ArgLong(DISPPARAMS* p, UINT i) {
    if (!p || i >= p->cArgs) return 0;
    VARIANT t;
    VariantInit(&t);
    long v = 0;
    if (SUCCEEDED(VariantChangeType(&t, &p->rgvarg[p->cArgs - 1 - i], 0, VT_I4))) v = t.lVal;
    return v;
}
static std::wstring ArgStr(DISPPARAMS* p, UINT i) {
    if (!p || i >= p->cArgs) return L"";
    VARIANT t;
    VariantInit(&t);
    std::wstring s;
    if (SUCCEEDED(VariantChangeType(&t, &p->rgvarg[p->cArgs - 1 - i], 0, VT_BSTR)) && t.bstrVal) s = t.bstrVal;
    VariantClear(&t);
    return s;
}
static VARIANT VDisp(IDispatch* d) { VARIANT v; VariantInit(&v); v.vt = VT_DISPATCH; v.pdispVal = d; return v; }
static VARIANT VBool(bool b) { VARIANT v; VariantInit(&v); v.vt = VT_BOOL; v.boolVal = b ? VARIANT_TRUE : VARIANT_FALSE; return v; }

// ---- fake Excel objects ----
struct FakeWorkbook;
struct FakeWindow : DispObj {
    HWND frame = nullptr, ribbon = nullptr, formula = nullptr, desk = nullptr, grid = nullptr, status = nullptr;
    FakeWorkbook* wb = nullptr;
    bool visible = true;
    bool collapsed = false;     // simulated ribbon not laid out
    DWORD shownAt = 0;
    SIZE sizeAtShow = {};
    int collapsedLayouts = 0;   // how often the frame was laid out without its ribbon
    bool ribbonOff = false;     // ribbon hidden on purpose (like "Auto-hide Ribbon")
    int sizeEvents = 0;         // WM_SIZE messages received
    // Like Office 2013+, the window draws its own title bar as part of the ribbon. Without it,
    // Windows' plain title bar is shown and the ribbon is missing.
    bool titleBar = true;
    bool building = false;      // Excel is still setting the window up; it shows it when ready
    bool shownEarly = false;    // something else showed it before Excel did
    bool wasHidden = false;     // hidden since it was last shown
    int hides = 0;              // WM_SHOWWINDOW(FALSE) received
    // What the log of a real Excel showed: hiding a window takes its ribbon down; the ribbon comes
    // back when the window is activated after Excel has seen it shown (WM_WINDOWPOSCHANGED with
    // SWP_SHOWWINDOW). An activation that happens half-way through showing does not count.
    bool shownFlag = false;     // Excel's own idea of "on screen"
    bool docksDown = false;     // ribbon taken down because the window was hidden
    bool stuck = false;         // test: nothing brings this window's ribbon back
};
struct FakeWorkbook : DispObj {
    std::wstring name, path;
    bool saved = true, readOnly = false;
    std::vector<FakeWindow*> windows;
    DispObj windowsColl;
};
struct FakeApp;
struct ConnPoint : IConnectionPoint {
    FakeApp* app = nullptr;
    STDMETHODIMP QueryInterface(REFIID riid, void** ppv) override {
        if (IsEqualIID(riid, IID_IUnknown) || IsEqualIID(riid, IID_IConnectionPoint)) { *ppv = this; return S_OK; }
        *ppv = nullptr;
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() override { return 2; }
    STDMETHODIMP_(ULONG) Release() override { return 1; }
    STDMETHODIMP GetConnectionInterface(IID* p) override { *p = DIID_AppEvents; return S_OK; }
    STDMETHODIMP GetConnectionPointContainer(IConnectionPointContainer** pp) override;
    STDMETHODIMP Advise(IUnknown* sink, DWORD* cookie) override;
    STDMETHODIMP Unadvise(DWORD cookie) override;
    STDMETHODIMP EnumConnections(IEnumConnections** pp) override { *pp = nullptr; return E_NOTIMPL; }
};
struct ConnPointContainer : IConnectionPointContainer {
    FakeApp* app = nullptr;
    STDMETHODIMP QueryInterface(REFIID riid, void** ppv) override {
        if (IsEqualIID(riid, IID_IUnknown) || IsEqualIID(riid, IID_IConnectionPointContainer)) { *ppv = this; return S_OK; }
        *ppv = nullptr;
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() override { return 2; }
    STDMETHODIMP_(ULONG) Release() override { return 1; }
    STDMETHODIMP EnumConnectionPoints(IEnumConnectionPoints** pp) override { *pp = nullptr; return E_NOTIMPL; }
    STDMETHODIMP FindConnectionPoint(REFIID riid, IConnectionPoint** pp) override;
};
struct FakeApp : DispObj {
    std::vector<FakeWorkbook*> workbooks;
    std::vector<FakeWindow*> closed;
    FakeWindow* active = nullptr;
    DispObj workbooksColl, windowsColl, commandBars, ribbonBar;
    std::vector<IDispatch*> sinks;
    ConnPoint cp;
    ConnPointContainer cpc;
    int bookCounter = 3;
    int executeMso = 0, saves = 0, adds = 0, activates = 0, closes = 0;
    HRESULT QueryExtra(REFIID riid, void** ppv) override {
        if (IsEqualIID(riid, IID_IConnectionPointContainer)) { *ppv = &cpc; return S_OK; }
        *ppv = nullptr;
        return E_NOINTERFACE;
    }
    std::vector<FakeWindow*> AllWindows() {
        std::vector<FakeWindow*> v;
        for (FakeWorkbook* wb : workbooks)
            for (FakeWindow* w : wb->windows) v.push_back(w);
        return v;
    }
};
static FakeApp* g_app = nullptr;
static HINSTANCE g_inst = nullptr;
static bool g_pessimistic = false, g_raiseDesk = false;
static bool g_ready = true;           // Application.Ready (false = a cell is being edited)
static bool g_moveNewWindows = false; // Excel moves a freshly opened window a moment later
static bool g_appVisible = true;      // Application.Visible
// Simulated Excel quirk: when something other than Excel shows a window again, its ribbon is not
// laid out (height 0, grid right below the title bar) until the window is really resized later.
static bool g_flakyRibbon = false;
static DWORD g_ribbonReadyMs = 0;   // the ribbon can only be laid out this long after the window was shown
static int g_formulaH = 24;
static DWORD g_buildMs = 150;       // how long Excel takes to set up a new window before showing it
static bool g_excelShowing = false; // Excel itself is showing a window right now
static int g_xlmCalls = 0;          // Application.ExecuteExcel4Macro calls (must stay 0)
static int g_cutCopy = 0;           // Application.CutCopyMode: 1 = cells copied (marching ants)

STDMETHODIMP ConnPoint::GetConnectionPointContainer(IConnectionPointContainer** pp) { *pp = &app->cpc; return S_OK; }
STDMETHODIMP ConnPoint::Advise(IUnknown* sink, DWORD* cookie) {
    IDispatch* d = nullptr;
    if (!sink || FAILED(sink->QueryInterface(DIID_AppEvents, reinterpret_cast<void**>(&d))) || !d) return CONNECT_E_CANNOTCONNECT;
    app->sinks.push_back(d);
    *cookie = (DWORD)app->sinks.size();
    return S_OK;
}
STDMETHODIMP ConnPoint::Unadvise(DWORD cookie) {
    if (cookie == 0 || cookie > app->sinks.size() || !app->sinks[cookie - 1]) return CONNECT_E_NOCONNECTION;
    app->sinks[cookie - 1]->Release();
    app->sinks[cookie - 1] = nullptr;
    return S_OK;
}
STDMETHODIMP ConnPointContainer::FindConnectionPoint(REFIID riid, IConnectionPoint** pp) {
    if (IsEqualIID(riid, DIID_AppEvents)) { *pp = &app->cp; return S_OK; }
    *pp = nullptr;
    return CONNECT_E_NOCONNECTION;
}

static void Fire(DISPID id, std::vector<VARIANT> args) {
    std::reverse(args.begin(), args.end());
    DISPPARAMS dp = { args.empty() ? nullptr : args.data(), nullptr, (UINT)args.size(), 0 };
    std::vector<IDispatch*> sinks = g_app->sinks;
    for (IDispatch* s : sinks)
        if (s) s->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &dp, nullptr, nullptr, nullptr);
}

static FakeWindow* WindowFromFrame(HWND frame) {
    if (!g_app) return nullptr;
    for (FakeWindow* w : g_app->AllWindows())
        if (w->frame == frame) return w;
    return nullptr;
}

static void ActivateFake(FakeWindow* w) {
    g_app->activates++;
    if (IsIconic(w->frame)) ShowWindow(w->frame, SW_RESTORE);
    SetWindowPos(w->frame, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE);
    SetForegroundWindow(w->frame);
    SetActiveWindow(w->frame);
    if (g_app->active != w) {
        g_app->active = w;
        Fire(XL_WindowActivate, { VDisp(w->wb), VDisp(w) });
    }
}

static bool CloseFakeWindow(FakeWindow* w) {
    FakeWorkbook* wb = w->wb;
    if (wb->windows.size() == 1) {
        VARIANT_BOOL cancel = VARIANT_FALSE;
        VARIANT c;
        VariantInit(&c);
        c.vt = VT_BYREF | VT_BOOL;
        c.pboolVal = &cancel;
        Fire(XL_WorkbookBeforeClose, { VDisp(wb), c });
        if (cancel) return false;
    }
    g_app->closes++;
    bool wasActive = g_app->active == w;
    wb->windows.erase(std::find(wb->windows.begin(), wb->windows.end(), w));
    if (wb->windows.empty())
        g_app->workbooks.erase(std::find(g_app->workbooks.begin(), g_app->workbooks.end(), wb));
    if (wasActive) g_app->active = nullptr;
    HWND f = w->frame;
    w->frame = nullptr;
    g_app->closed.push_back(w);
    DestroyWindow(f);
    if (!g_app->active && !g_app->workbooks.empty()) ActivateFake(g_app->workbooks.back()->windows.back());
    return true;
}

static void LayoutFrame(HWND frame) {
    FakeWindow* w = WindowFromFrame(frame);
    if (!w || !w->status) return;
    RECT rc;
    GetClientRect(frame, &rc);
    const int ribbonH = (w->collapsed || w->ribbonOff || !w->titleBar) ? 0 : 96, statusH = 22;
    if (w->collapsed) w->collapsedLayouts++;
    int deskTop = ribbonH + g_formulaH;
    int deskBottom = std::max<int>(deskTop, rc.bottom - statusH);
    HDWP dwp = BeginDeferWindowPos(4);
    dwp = DeferWindowPos(dwp, w->ribbon, nullptr, 0, 0, rc.right, ribbonH, SWP_NOZORDER | SWP_NOACTIVATE);
    dwp = DeferWindowPos(dwp, w->formula, nullptr, 0, ribbonH, rc.right, g_formulaH, SWP_NOZORDER | SWP_NOACTIVATE);
    dwp = DeferWindowPos(dwp, w->status, nullptr, 0, deskBottom, rc.right, statusH, SWP_NOZORDER | SWP_NOACTIVATE);
    dwp = DeferWindowPos(dwp, w->desk, g_raiseDesk ? HWND_TOP : nullptr, 0, deskTop, rc.right, deskBottom - deskTop,
                         (g_raiseDesk ? 0 : SWP_NOZORDER) | SWP_NOACTIVATE);
    EndDeferWindowPos(dwp);
    if (g_pessimistic) {
        RECT dr;
        GetWindowRect(w->desk, &dr);  // ignores the desk's client area on purpose
        SetWindowPos(w->grid, nullptr, 0, 0, dr.right - dr.left, dr.bottom - dr.top, SWP_NOZORDER | SWP_NOACTIVATE);
    }
}

static void FrameChanged(HWND frame) {
    SetWindowPos(frame, nullptr, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
}
// The window loses Office's title bar and its ribbon: Windows draws a plain title bar.
static void DetachTitleBar(FakeWindow* w) {
    w->titleBar = false;
    ShowWindow(w->ribbon, SW_HIDE);
    FrameChanged(w->frame);
    LayoutFrame(w->frame);
}
static void AttachTitleBar(FakeWindow* w) {
    w->titleBar = true;
    ShowWindow(w->ribbon, SW_SHOWNA);
    FrameChanged(w->frame);
    LayoutFrame(w->frame);
}

static void FillSolid(HDC dc, RECT r, COLORREF c) {
    HBRUSH b = CreateSolidBrush(c);
    FillRect(dc, &r, b);
    DeleteObject(b);
}

static LRESULT CALLBACK FrameProc(HWND h, UINT m, WPARAM wp, LPARAM lp) {
    switch (m) {
    case WM_NCCALCSIZE:
        if (wp) {
            FakeWindow* w = WindowFromFrame(h);
            if (w && w->titleBar) {  // the title bar is drawn inside the client area (by the ribbon)
                NCCALCSIZE_PARAMS* p = reinterpret_cast<NCCALCSIZE_PARAMS*>(lp);
                LONG top = p->rgrc[0].top;
                LRESULT r = DefWindowProcW(h, m, wp, lp);
                p->rgrc[0].top = top + (IsZoomed(h) ? GetSystemMetrics(SM_CYSIZEFRAME) + GetSystemMetrics(SM_CXPADDEDBORDER) : 0);
                return r;
            }
        }
        break;
    case WM_SIZE: {
        FakeWindow* w = WindowFromFrame(h);
        if (w) {
            w->sizeEvents++;
            if (w->collapsed && GetTickCount() - w->shownAt > std::max<DWORD>(100, g_ribbonReadyMs) &&
                (LOWORD(lp) != w->sizeAtShow.cx || HIWORD(lp) != w->sizeAtShow.cy))
                w->collapsed = false;  // a real resize later on: the ribbon is laid out again
        }
        LayoutFrame(h);
        return 0;
    }
    case WM_SHOWWINDOW:
        if (FakeWindow* w = WindowFromFrame(h)) {
            if (!wp) {
                w->hides++;
                w->wasHidden = true;
                if (g_app->active == w) g_cutCopy = 0;  // Excel ends cut/copy mode when its active window is hidden
                w->docksDown = true;                    // and takes the ribbon of a hidden window down
                if (w->titleBar) DetachTitleBar(w);
            } else if (w->building && !g_excelShowing) {
                // Shown before Excel has set it up: it never gets its ribbon and title bar.
                w->shownEarly = true;
                PostMessageW(h, WM_APP + 10, 0, 0);
            } else {
                w->wasHidden = false;
            }
        }
        if (wp && g_flakyRibbon) {
            FakeWindow* w = WindowFromFrame(h);
            if (w) {
                RECT rc;
                GetClientRect(h, &rc);
                w->collapsed = true;
                w->shownAt = GetTickCount();
                w->sizeAtShow = { rc.right, rc.bottom };
                PostMessageW(h, WM_APP + 8, 0, 0);  // Excel lays the window out without its ribbon
            }
        }
        break;
    case WM_APP + 8:
        LayoutFrame(h);
        return 0;
    case WM_WINDOWPOSCHANGED:
        if (FakeWindow* w = WindowFromFrame(h)) {
            const WINDOWPOS* pos = reinterpret_cast<const WINDOWPOS*>(lp);
            if (pos->flags & SWP_SHOWWINDOW) w->shownFlag = true;
            if (pos->flags & SWP_HIDEWINDOW) w->shownFlag = false;
        }
        break;
    case WM_APP + 9:
        if (FakeWindow* w = WindowFromFrame(h))
            if (w->docksDown && !w->stuck) {
                w->docksDown = false;
                if (!w->titleBar) AttachTitleBar(w);
            }
        return 0;
    case WM_APP + 10:
        if (FakeWindow* w = WindowFromFrame(h)) DetachTitleBar(w);
        return 0;
    case WM_ACTIVATE:
        if (LOWORD(wp) != WA_INACTIVE) {
            FakeWindow* w = WindowFromFrame(h);
            if (w && w->docksDown && w->shownFlag && !w->stuck)
                PostMessageW(h, WM_APP + 9, 0, 0);  // activated while on screen: Excel puts the ribbon back
            if (w && g_app->active != w) {
                g_app->active = w;
                Fire(XL_WindowActivate, { VDisp(w->wb), VDisp(w) });
            }
        }
        break;
    case WM_TIMER:
        if (wp == 78) {  // Excel has set the new window up: it shows and activates it
            KillTimer(h, 78);
            FakeWindow* w = WindowFromFrame(h);
            if (w && w->building) {
                w->building = false;
                if (!IsWindowVisible(h)) {
                    g_excelShowing = true;
                    ShowWindow(h, SW_SHOWNORMAL);
                    g_excelShowing = false;
                }
                UpdateWindow(h);
                g_app->active = nullptr;
                ActivateFake(w);
            }
            return 0;
        }
        if (wp == 77) {  // simulate Excel applying a stored window position shortly after opening
            KillTimer(h, 77);
            RECT r;
            GetWindowRect(h, &r);
            SetWindowPos(h, nullptr, r.left + 80, r.top + 60, r.right - r.left - 120, r.bottom - r.top - 90,
                         SWP_NOZORDER | SWP_NOACTIVATE);
            return 0;
        }
        break;
    case WM_CLOSE: {
        FakeWindow* w = WindowFromFrame(h);
        if (w) { CloseFakeWindow(w); return 0; }
        break;
    }
    case WM_ERASEBKGND: {
        RECT r;
        GetClientRect(h, &r);
        FillSolid((HDC)wp, r, RGB(200, 200, 200));
        return 1;
    }
    }
    return DefWindowProcW(h, m, wp, lp);
}

static LRESULT CALLBACK DeskProc(HWND h, UINT m, WPARAM wp, LPARAM lp) {
    switch (m) {
    case WM_SIZE:
        if (!g_pessimistic) {  // MDI-client-like behaviour: the maximised grid fills the client area
            HWND grid = FindWindowExW(h, nullptr, L"EXCEL7", nullptr);
            if (grid) SetWindowPos(grid, nullptr, 0, 0, LOWORD(lp), HIWORD(lp), SWP_NOZORDER | SWP_NOACTIVATE);
        }
        return 0;
    case WM_ERASEBKGND: {
        RECT r;
        GetClientRect(h, &r);
        FillSolid((HDC)wp, r, RGB(90, 90, 90));  // dark: any gap shows up in screenshots
        return 1;
    }
    }
    return DefWindowProcW(h, m, wp, lp);
}

static LRESULT CALLBACK GridProc(HWND h, UINT m, WPARAM wp, LPARAM lp) {
    if (m == WM_SIZE) { InvalidateRect(h, nullptr, TRUE); return 0; }
    if (m == WM_PAINT) {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(h, &ps);
        RECT r;
        GetClientRect(h, &r);
        FillSolid(dc, r, RGB(255, 255, 255));
        HFONT f = CreateFontW(-12, 0, 0, 0, FW_NORMAL, 0, 0, 0, DEFAULT_CHARSET, 0, 0, 0, 0, L"Segoe UI");
        HGDIOBJ of = SelectObject(dc, f);
        SetBkMode(dc, TRANSPARENT);
        const int colW = 72, rowH = 20, hdrW = 40, tabsH = 26;
        FillSolid(dc, { 0, 0, r.right, rowH }, RGB(240, 240, 240));
        FillSolid(dc, { 0, 0, hdrW, r.bottom }, RGB(240, 240, 240));
        HPEN pen = CreatePen(PS_SOLID, 1, RGB(218, 218, 218));
        HGDIOBJ op = SelectObject(dc, pen);
        for (int x = hdrW, c = 0; x < r.right; x += colW, ++c) {
            MoveToEx(dc, x, 0, nullptr);
            LineTo(dc, x, r.bottom - tabsH);
            wchar_t s[2] = { (wchar_t)(L'A' + c % 26), 0 };
            RECT t = { x, 0, x + colW, rowH };
            DrawTextW(dc, s, 1, &t, DT_CENTER | DT_VCENTER | DT_SINGLELINE);
        }
        for (int y = rowH, n = 1; y < r.bottom - tabsH; y += rowH, ++n) {
            MoveToEx(dc, 0, y, nullptr);
            LineTo(dc, r.right, y);
            wchar_t s[8];
            wsprintfW(s, L"%d", n);
            RECT t = { 0, y, hdrW, y + rowH };
            DrawTextW(dc, s, -1, &t, DT_CENTER | DT_VCENTER | DT_SINGLELINE);
        }
        wchar_t title[128];
        GetWindowTextW(h, title, 128);
        RECT cell = { hdrW + 6, rowH * 2, r.right, rowH * 3 };
        DrawTextW(dc, title, -1, &cell, DT_LEFT | DT_VCENTER | DT_SINGLELINE);
        // sheet-tab bar at the bottom: must stay fully visible
        FillSolid(dc, { 0, r.bottom - tabsH, r.right, r.bottom }, RGB(198, 239, 206));
        RECT tb = { 12, r.bottom - tabsH, r.right, r.bottom };
        DrawTextW(dc, L"Sheet1    Sheet2    Sheet3", -1, &tb, DT_LEFT | DT_VCENTER | DT_SINGLELINE);
        SelectObject(dc, op);
        DeleteObject(pen);
        SelectObject(dc, of);
        DeleteObject(f);
        EndPaint(h, &ps);
        return 0;
    }
    return DefWindowProcW(h, m, wp, lp);
}

static LRESULT CALLBACK BandProc(HWND h, UINT m, WPARAM wp, LPARAM lp) {
    if (m == WM_PAINT) {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(h, &ps);
        RECT r;
        GetClientRect(h, &r);
        wchar_t cls[32];
        GetClassNameW(h, cls, 32);
        SetBkMode(dc, TRANSPARENT);
        HFONT f = CreateFontW(-12, 0, 0, 0, FW_NORMAL, 0, 0, 0, DEFAULT_CHARSET, 0, 0, 0, 0, L"Segoe UI");
        HGDIOBJ of = SelectObject(dc, f);
        if (!lstrcmpW(cls, L"MsoCommandBarDock")) {
            FillSolid(dc, r, RGB(250, 250, 250));
            FillSolid(dc, { 0, 0, r.right, 30 }, RGB(16, 124, 65));
            SetTextColor(dc, RGB(255, 255, 255));
            wchar_t t[128];
            GetWindowTextW(GetParent(h), t, 128);
            std::wstring title = std::wstring(t) + L" - Fake Excel (test harness)";
            RECT tr = { 10, 0, r.right, 30 };
            DrawTextW(dc, title.c_str(), -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE);
            SetTextColor(dc, RGB(60, 60, 60));
            RECT rr = { 10, 30, r.right, r.bottom };
            DrawTextW(dc, L"File   Home   Insert   Page Layout   Formulas   Data   Review   View", -1, &rr,
                      DT_LEFT | DT_TOP | DT_SINGLELINE);
        } else if (!lstrcmpW(cls, L"FakeFormula")) {
            FillSolid(dc, r, RGB(255, 255, 255));
            FillSolid(dc, { 0, r.bottom - 1, r.right, r.bottom }, RGB(210, 210, 210));
            RECT tr = { 10, 0, r.right, r.bottom };
            SetTextColor(dc, RGB(90, 90, 90));
            DrawTextW(dc, L"A1     fx", -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE);
        } else {
            FillSolid(dc, r, RGB(235, 235, 235));
            RECT tr = { 10, 0, r.right, r.bottom };
            DrawTextW(dc, L"Ready", -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE);
        }
        SelectObject(dc, of);
        DeleteObject(f);
        EndPaint(h, &ps);
        return 0;
    }
    return DefWindowProcW(h, m, wp, lp);
}

static void RegisterClasses() {
    struct { const wchar_t* name; WNDPROC proc; } cls[] = {
        { L"XLMAIN", FrameProc }, { L"XLDESK", DeskProc }, { L"EXCEL7", GridProc },
        { L"MsoCommandBarDock", BandProc }, { L"FakeFormula", BandProc }, { L"FakeStatus", BandProc } };
    for (auto& c : cls) {
        WNDCLASSEXW wc = {};
        wc.cbSize = sizeof(wc);
        wc.lpfnWndProc = c.proc;
        wc.hInstance = g_inst;
        wc.hCursor = LoadCursorW(nullptr, reinterpret_cast<LPCWSTR>(IDC_ARROW));
        wc.lpszClassName = c.name;
        RegisterClassExW(&wc);
    }
}

static FakeWorkbook* CreateFakeWorkbook(const std::wstring& name, const std::wstring& path, int x, int y,
                                        int w = 1000, int h = 680, bool show = true);

static void SetupWindowMembers(FakeWindow* w) {
    w->Add(L"Hwnd", [w](WORD, DISPPARAMS*, VARIANT* r) { return RetLong(r, (long)(LONG_PTR)w->frame); });
    w->Add(L"Caption", [w](WORD, DISPPARAMS*, VARIANT* r) {
        std::wstring c = w->wb->name;
        if (w->wb->windows.size() > 1) {
            size_t i = std::find(w->wb->windows.begin(), w->wb->windows.end(), w) - w->wb->windows.begin();
            c += L":" + std::to_wstring(i + 1);
        }
        return RetStr(r, c);
    });
    w->Add(L"Visible", [w](WORD, DISPPARAMS*, VARIANT* r) { return RetBool(r, w->visible); });
    w->Add(L"Activate", [w](WORD, DISPPARAMS*, VARIANT* r) {
        if (!w->frame) return (HRESULT)DISP_E_EXCEPTION;
        ActivateFake(w);
        VariantInit(r);
        return S_OK;
    });
    w->Add(L"Close", [w](WORD, DISPPARAMS*, VARIANT* r) {
        if (!w->frame) return (HRESULT)DISP_E_EXCEPTION;
        return RetBool(r, CloseFakeWindow(w));
    });
    w->Add(L"Parent", [w](WORD, DISPPARAMS*, VARIANT* r) { return RetDisp(r, w->wb); });
}

static void SetupWorkbookMembers(FakeWorkbook* wb) {
    wb->Add(L"Name", [wb](WORD, DISPPARAMS*, VARIANT* r) { return RetStr(r, wb->name); });
    wb->Add(L"FullName", [wb](WORD, DISPPARAMS*, VARIANT* r) {
        return RetStr(r, wb->path.empty() ? wb->name : wb->path + L"\\" + wb->name);
    });
    wb->Add(L"Path", [wb](WORD, DISPPARAMS*, VARIANT* r) { return RetStr(r, wb->path); });
    wb->Add(L"Saved", [wb](WORD, DISPPARAMS*, VARIANT* r) { return RetBool(r, wb->saved); });
    wb->Add(L"ReadOnly", [wb](WORD, DISPPARAMS*, VARIANT* r) { return RetBool(r, wb->readOnly); });
    wb->Add(L"Windows", [wb](WORD, DISPPARAMS*, VARIANT* r) { return RetDisp(r, &wb->windowsColl); });
    wb->Add(L"Save", [wb](WORD, DISPPARAMS*, VARIANT* r) {
        wb->saved = true;
        g_app->saves++;
        Fire(XL_WorkbookAfterSave, { VDisp(wb), VBool(true) });
        VariantInit(r);
        return S_OK;
    });
    wb->windowsColl.Add(L"Count", [wb](WORD, DISPPARAMS*, VARIANT* r) { return RetLong(r, (long)wb->windows.size()); });
    wb->windowsColl.Add(L"Item", [wb](WORD, DISPPARAMS* p, VARIANT* r) {
        long i = ArgLong(p, 0);
        if (i < 1 || i > (long)wb->windows.size()) return (HRESULT)DISP_E_BADINDEX;
        return RetDisp(r, wb->windows[i - 1]);
    });
}

static FakeWorkbook* CreateFakeWorkbook(const std::wstring& name, const std::wstring& path, int x, int y, int w, int h,
                                        bool show) {
    FakeWorkbook* wb = new FakeWorkbook();
    wb->name = name;
    wb->path = path;
    SetupWorkbookMembers(wb);
    g_app->workbooks.push_back(wb);
    FakeWindow* win = new FakeWindow();
    win->wb = wb;
    SetupWindowMembers(win);
    wb->windows.push_back(win);
    win->frame = CreateWindowExW(0, L"XLMAIN", (name + L" - Excel").c_str(), WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN, x, y,
                                 w, h, nullptr, nullptr, g_inst, nullptr);
    win->ribbon = CreateWindowExW(0, L"MsoCommandBarDock", L"MsoDockTop", WS_CHILD | WS_VISIBLE, 0, 0, 0, 0, win->frame, nullptr, g_inst, nullptr);
    win->formula = CreateWindowExW(0, L"FakeFormula", L"", WS_CHILD | WS_VISIBLE, 0, 0, 0, 0, win->frame, nullptr, g_inst, nullptr);
    win->desk = CreateWindowExW(0, L"XLDESK", L"", WS_CHILD | WS_VISIBLE | WS_CLIPCHILDREN, 0, 0, 0, 0, win->frame, nullptr, g_inst, nullptr);
    win->grid = CreateWindowExW(0, L"EXCEL7", name.c_str(), WS_CHILD | WS_VISIBLE, 0, 0, 0, 0, win->desk, nullptr, g_inst, nullptr);
    win->status = CreateWindowExW(0, L"FakeStatus", L"", WS_CHILD | WS_VISIBLE, 0, 0, 0, 0, win->frame, nullptr, g_inst, nullptr);
    FrameChanged(win->frame);  // now with its own title bar
    LayoutFrame(win->frame);
    {   // initial grid size (Excel creates it filling the desk)
        RECT dc;
        GetClientRect(win->desk, &dc);
        SetWindowPos(win->grid, nullptr, 0, 0, dc.right, dc.bottom, SWP_NOZORDER | SWP_NOACTIVATE);
    }
    if (!show) return wb;
    ShowWindow(win->frame, SW_SHOWNORMAL);
    UpdateWindow(win->frame);
    ActivateFake(win);
    return wb;
}

static void SetupApp() {
    g_app = new FakeApp();
    g_app->cp.app = g_app;
    g_app->cpc.app = g_app;
    FakeApp* a = g_app;
    a->Add(L"Version", [](WORD, DISPPARAMS*, VARIANT* r) { return RetStr(r, L"16.0"); });
    a->Add(L"Build", [](WORD, DISPPARAMS*, VARIANT* r) { return RetLong(r, 19328); });
    a->Add(L"Ready", [](WORD, DISPPARAMS*, VARIANT* r) { return RetBool(r, g_ready); });
    a->Add(L"Visible", [](WORD, DISPPARAMS*, VARIANT* r) { return RetBool(r, g_appVisible); });
    a->Add(L"Hwnd", [a](WORD, DISPPARAMS*, VARIANT* r) { return RetLong(r, a->active ? (long)(LONG_PTR)a->active->frame : 0); });
    a->Add(L"Workbooks", [a](WORD, DISPPARAMS*, VARIANT* r) { return RetDisp(r, &a->workbooksColl); });
    a->Add(L"Windows", [a](WORD, DISPPARAMS*, VARIANT* r) { return RetDisp(r, &a->windowsColl); });
    a->Add(L"ActiveWindow", [a](WORD, DISPPARAMS*, VARIANT* r) { return RetDisp(r, a->active); });
    a->Add(L"CommandBars", [a](WORD, DISPPARAMS*, VARIANT* r) { return RetDisp(r, &a->commandBars); });
    a->commandBars.Add(L"ExecuteMso", [a](WORD, DISPPARAMS*, VARIANT* r) { a->executeMso++; VariantInit(r); return S_OK; });
    a->commandBars.Add(L"Item", [a](WORD, DISPPARAMS* p, VARIANT* r) {
        if (ArgStr(p, 0) != L"Ribbon") return (HRESULT)DISP_E_BADINDEX;
        return RetDisp(r, &a->ribbonBar);
    });
    a->ribbonBar.Add(L"Height", [a](WORD, DISPPARAMS*, VARIANT* r) {
        return RetLong(r, a->active && a->active->titleBar && !a->active->ribbonOff ? 96 : 0);
    });
    a->ribbonBar.Add(L"Visible", [](WORD, DISPPARAMS*, VARIANT* r) { return RetBool(r, true); });
    a->Add(L"DisplayFullScreen", [](WORD, DISPPARAMS*, VARIANT* r) { return RetBool(r, false); });
    a->Add(L"CutCopyMode", [](WORD, DISPPARAMS*, VARIANT* r) {
        return g_cutCopy ? RetLong(r, g_cutCopy) : RetBool(r, false);
    });
    // Real Excel could put such a call into a worksheet cell: the add-in must never use it.
    a->Add(L"ExecuteExcel4Macro", [](WORD, DISPPARAMS*, VARIANT* r) {
        g_xlmCalls++;
        return RetBool(r, true);
    });
    a->workbooksColl.Add(L"Count", [a](WORD, DISPPARAMS*, VARIANT* r) { return RetLong(r, (long)a->workbooks.size()); });
    a->workbooksColl.Add(L"Item", [a](WORD, DISPPARAMS* p, VARIANT* r) {
        long i = ArgLong(p, 0);
        if (i < 1 || i > (long)a->workbooks.size()) return (HRESULT)DISP_E_BADINDEX;
        return RetDisp(r, a->workbooks[i - 1]);
    });
    a->workbooksColl.Add(L"Add", [a](WORD, DISPPARAMS*, VARIANT* r) {
        a->adds++;
        std::wstring name = L"Book" + std::to_wstring(++a->bookCounter);
        // Excel opens it elsewhere, and sets it up (hidden) before it shows it: the new window is
        // already the active one while it is still being built.
        FakeWorkbook* wb = CreateFakeWorkbook(name, L"", 260, 180, 900, 620, false);
        FakeWindow* nw = wb->windows[0];
        nw->building = true;
        a->active = nw;
        Fire(XL_NewWorkbook, { VDisp(wb) });
        Fire(XL_WindowActivate, { VDisp(wb), VDisp(nw) });
        SetTimer(nw->frame, 78, g_buildMs, nullptr);
        if (g_moveNewWindows) SetTimer(nw->frame, 77, g_buildMs + 300, nullptr);
        return RetDisp(r, wb);
    });
    a->windowsColl.Add(L"Count", [a](WORD, DISPPARAMS*, VARIANT* r) { return RetLong(r, (long)a->AllWindows().size()); });
    a->windowsColl.Add(L"Item", [a](WORD, DISPPARAMS* p, VARIANT* r) {
        std::vector<FakeWindow*> all = a->AllWindows();
        long i = ArgLong(p, 0);
        if (i < 1 || i > (long)all.size()) return (HRESULT)DISP_E_BADINDEX;
        return RetDisp(r, all[i - 1]);
    });
}

// ---- helpers for driving the add-in's tab strip ----
static HWND StripOf(FakeWindow* w) { return w && w->frame ? FindWindowExW(w->frame, nullptr, L"WorkbookTabsStrip", nullptr) : nullptr; }
static int TabCount(HWND strip) { return strip ? (int)SendMessageW(strip, WM_WT_TEST_COUNT, 0, 0) : -1; }
static RECT TabRect(HWND strip, int i) { RECT r = {}; SendMessageW(strip, WM_WT_TEST_TABRECT, i, (LPARAM)&r); return r; }
static std::wstring TabCaption(HWND strip, int i) {
    wchar_t b[260] = L"";
    SendMessageW(strip, WM_WT_TEST_CAPTION, i, (LPARAM)b);
    return b;
}
static int TabFlags(HWND strip, int i) { return (int)SendMessageW(strip, WM_WT_TEST_FLAGS, i, 0); }
static std::string Captions(HWND strip) {
    std::string s;
    int n = TabCount(strip);
    for (int i = 0; i < n; i++) s += (i ? " | " : "") + Narrow(TabCaption(strip, i));
    return s;
}
static POINT Center(RECT r) { return { (r.left + r.right) / 2, (r.top + r.bottom) / 2 }; }
static void Click(HWND s, POINT p) {
    SendMessageW(s, WM_MOUSEMOVE, 0, MAKELPARAM(p.x, p.y));
    SendMessageW(s, WM_LBUTTONDOWN, MK_LBUTTON, MAKELPARAM(p.x, p.y));
    SendMessageW(s, WM_LBUTTONUP, 0, MAKELPARAM(p.x, p.y));
}
static void MiddleClick(HWND s, POINT p) {
    SendMessageW(s, WM_MBUTTONDOWN, MK_MBUTTON, MAKELPARAM(p.x, p.y));
    SendMessageW(s, WM_MBUTTONUP, 0, MAKELPARAM(p.x, p.y));
}
static void DoubleClick(HWND s, POINT p) {
    SendMessageW(s, WM_LBUTTONDOWN, MK_LBUTTON, MAKELPARAM(p.x, p.y));
    SendMessageW(s, WM_LBUTTONUP, 0, MAKELPARAM(p.x, p.y));
    SendMessageW(s, WM_LBUTTONDBLCLK, MK_LBUTTON, MAKELPARAM(p.x, p.y));
    SendMessageW(s, WM_LBUTTONUP, 0, MAKELPARAM(p.x, p.y));
}
static void Drag(HWND s, POINT from, POINT to) {
    SendMessageW(s, WM_LBUTTONDOWN, MK_LBUTTON, MAKELPARAM(from.x, from.y));
    SendMessageW(s, WM_MOUSEMOVE, MK_LBUTTON, MAKELPARAM(from.x + 12, from.y));
    SendMessageW(s, WM_MOUSEMOVE, MK_LBUTTON, MAKELPARAM(to.x, to.y));
    SendMessageW(s, WM_LBUTTONUP, 0, MAKELPARAM(to.x, to.y));
}

static RECT ScreenClient(HWND h) {
    RECT r;
    GetClientRect(h, &r);
    MapWindowPoints(h, HWND_DESKTOP, reinterpret_cast<POINT*>(&r), 2);
    return r;
}
static RECT ScreenWindow(HWND h) {
    RECT r;
    GetWindowRect(h, &r);
    return r;
}

// Verifies that the strip sits exactly on top of the grid area and that the grid is fully visible.
static void CheckLayout(FakeWindow* w, const char* label) {
    HWND strip = StripOf(w);
    Check(strip != nullptr, "%s: tab strip exists in %s", label, Narrow(w->wb->name).c_str());
    if (!strip) return;
    RECT dc = ScreenClient(w->desk), dw = ScreenWindow(w->desk), sr = ScreenWindow(strip);
    RECT gc = ScreenClient(w->grid);
    Check((GetWindowLongPtrW(strip, GWL_STYLE) & WS_VISIBLE) != 0, "%s: strip visible", label);
    Check(sr.bottom == dc.top && sr.left == dc.left && sr.right == dc.right && sr.top >= dw.top,
          "%s: strip covers the band above the grid (strip %ld,%ld-%ld,%ld desk client top %ld)", label, sr.left,
          sr.top, sr.right, sr.bottom, dc.top);
    Check(sr.bottom - sr.top == 30, "%s: strip height is 30 px at 96 DPI (got %ld)", label, sr.bottom - sr.top);
    Check(gc.top == dc.top && gc.bottom == dc.bottom && gc.left == dc.left && gc.right == dc.right,
          "%s: grid fills the remaining area exactly (grid %ld-%ld, desk client %ld-%ld)", label, gc.top, gc.bottom,
          dc.top, dc.bottom);
    Check(GetWindow(w->desk, GW_HWNDPREV) == strip, "%s: strip is directly above XLDESK in z-order", label);
}

static void CheckNoStrips(const char* label) {
    bool none = true, restored = true;
    for (FakeWindow* w : g_app->AllWindows()) {
        if (StripOf(w)) none = false;
        RECT dc = ScreenClient(w->desk), dw = ScreenWindow(w->desk), gc = ScreenClient(w->grid);
        if (dc.top != dw.top || gc.bottom != dc.bottom || gc.top != dc.top) restored = false;
    }
    Check(none, "%s: no tab strips remain", label);
    int hiddenLeft = 0;
    for (FakeWindow* w : g_app->AllWindows())
        if (!IsWindowVisible(w->frame)) hiddenLeft++;
    Check(hiddenLeft == 0, "%s: every workbook window is visible again (%d still hidden)", label, hiddenLeft);
    Check(restored, "%s: XLDESK and grid are back to their original size", label);
}

static void SaveShot(HWND frame, const char* file) {
    SetWindowPos(frame, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
    RedrawWindow(frame, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN | RDW_UPDATENOW | RDW_FRAME);
    Pump(250);
    RECT r;
    GetWindowRect(frame, &r);
    int w = r.right - r.left, h = r.bottom - r.top;
    HDC screen = GetDC(nullptr);
    HDC mem = CreateCompatibleDC(screen);
    BITMAPINFO bi = {};
    bi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bi.bmiHeader.biWidth = w;
    bi.bmiHeader.biHeight = h;
    bi.bmiHeader.biPlanes = 1;
    bi.bmiHeader.biBitCount = 24;
    void* bits = nullptr;
    HBITMAP dib = CreateDIBSection(screen, &bi, DIB_RGB_COLORS, &bits, nullptr, 0);
    HGDIOBJ old = SelectObject(mem, dib);
    BitBlt(mem, 0, 0, w, h, screen, r.left, r.top, SRCCOPY);
    GdiFlush();
    int stride = ((w * 3 + 3) / 4) * 4;
    BITMAPFILEHEADER fh = {};
    fh.bfType = 0x4D42;
    fh.bfOffBits = sizeof(fh) + sizeof(BITMAPINFOHEADER);
    fh.bfSize = fh.bfOffBits + stride * h;
    FILE* f = fopen(file, "wb");
    if (f) {
        fwrite(&fh, sizeof(fh), 1, f);
        fwrite(&bi.bmiHeader, sizeof(BITMAPINFOHEADER), 1, f);
        fwrite(bits, stride * h, 1, f);
        fclose(f);
    }
    SelectObject(mem, old);
    DeleteObject(dib);
    DeleteDC(mem);
    ReleaseDC(nullptr, screen);
    Note("screenshot %s", file);
}

static HRESULT CallByName(IDispatch* d, const wchar_t* name, std::vector<VARIANT> args, VARIANT* result) {
    DISPID id;
    LPOLESTR n = const_cast<LPOLESTR>(name);
    HRESULT hr = d->GetIDsOfNames(IID_NULL, &n, 1, LOCALE_USER_DEFAULT, &id);
    if (FAILED(hr)) return hr;
    std::reverse(args.begin(), args.end());
    DISPPARAMS dp = { args.empty() ? nullptr : args.data(), nullptr, (UINT)args.size(), 0 };
    return d->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_METHOD, &dp, result, nullptr, nullptr);
}

static bool SameRect(HWND a, HWND b) {
    RECT ra, rb;
    GetWindowRect(a, &ra);
    GetWindowRect(b, &rb);
    return EqualRect(&ra, &rb) != FALSE;
}

// ---- helpers for the single-window / tab-group tests ----
static int VisibleFrames() {
    int n = 0;
    for (FakeWindow* w : g_app->AllWindows())
        if (IsWindowVisible(w->frame)) n++;
    return n;
}
static int GroupOfWin(FakeWindow* w) { HWND s = StripOf(w); return s ? (int)SendMessageW(s, WM_WT_TEST_GROUP, 0, 0) : 0; }
static void RunCmd(HWND strip, int cmd, int tab, int arg) {
    SendMessageW(strip, WM_WT_TEST_CMD, MAKEWPARAM(cmd, tab), arg);
}
static int ActiveTabIndex(HWND strip) {
    for (int i = 0; i < TabCount(strip); i++)
        if (TabFlags(strip, i) & 1) return i;
    return -1;
}
static void SendHotkey(WORD vk) {  // Ctrl+Alt+<vk>, as real keyboard input
    INPUT in[6] = {};
    WORD keys[3] = { VK_CONTROL, VK_MENU, vk };
    for (int i = 0; i < 3; i++) {
        in[i].type = INPUT_KEYBOARD;
        in[i].ki.wVk = keys[i];
        if (keys[i] == VK_LEFT || keys[i] == VK_RIGHT) in[i].ki.dwFlags = KEYEVENTF_EXTENDEDKEY;
    }
    for (int i = 0; i < 3; i++) {
        in[3 + i] = in[2 - i];
        in[3 + i].ki.dwFlags |= KEYEVENTF_KEYUP;
    }
    SendInput(6, in, sizeof(INPUT));
}
static int ContentTopOf(FakeWindow* w) {  // where the grid area starts in the window's client area
    RECT r;
    GetWindowRect(w->desk, &r);
    POINT p = { r.left, r.top };
    ScreenToClient(w->frame, &p);
    return p.y;
}
// Excel lays a window out again without its ribbon (late, without any tab switch).
static void BreakRibbon(FakeWindow* w) {
    RECT rc;
    GetClientRect(w->frame, &rc);
    w->collapsed = true;
    w->shownAt = GetTickCount();
    w->sizeAtShow = { rc.right, rc.bottom };
    LayoutFrame(w->frame);
}
// Simulates Excel taking a window's ribbon down while it stays on screen (as hiding it does).
static void BreakTitleBar(FakeWindow* w) {
    w->docksDown = true;
    DetachTitleBar(w);
}
static int BrokenShown() {  // windows on screen without their ribbon and title bar
    int n = 0;
    for (FakeWindow* w : g_app->AllWindows())
        if (IsWindowVisible(w->frame) && !w->titleBar) n++;
    return n;
}
static int ShownEarly() {
    int n = 0;
    for (FakeWindow* w : g_app->AllWindows())
        if (w->shownEarly) n++;
    return n;
}
static int FrameTop(FakeWindow* w) {  // height of the frame above the client area
    RECT r;
    GetWindowRect(w->frame, &r);
    POINT p = { 0, 0 };
    ClientToScreen(w->frame, &p);
    return p.y - r.top;
}
static FakeWindow* FindByName(const std::string& name) {
    for (FakeWindow* w : g_app->AllWindows())
        if (Narrow(w->wb->name) == name) return w;
    return nullptr;
}

int main() {
    g_inst = GetModuleHandleW(nullptr);
    const char* cmd = GetCommandLineA();
    g_pessimistic = strstr(cmd, "--pessimistic") != nullptr;
    g_raiseDesk = strstr(cmd, "--raise-desk") != nullptr;
    const std::string tag = g_pessimistic ? "p_" : "";
    Note("mode: %s%s", g_pessimistic ? "pessimistic grid sizing" : "normal grid sizing", g_raiseDesk ? ", desk raised on layout" : "");

    OleInitialize(nullptr);
    RegisterClasses();
    SetupApp();
    FakeWorkbook* wb1 = CreateFakeWorkbook(L"Budget 2026.xlsx", L"C:\\Data", 40, 30);
    FakeWorkbook* wb2 = CreateFakeWorkbook(L"Sales Report Q4 - Final.xlsx", L"C:\\Data", 70, 60);
    FakeWorkbook* wb3 = CreateFakeWorkbook(L"Book3", L"", 100, 90);
    Pump(200);

    // ---- load the add-in exactly like Excel: CoCreateInstance + IDTExtensibility2 ----
    IDTExtensibility2* addin = nullptr;
    HRESULT hr = CoCreateInstance(CLSID_WorkbookTabs, nullptr, CLSCTX_INPROC_SERVER, IID_IDTExtensibility2,
                                  reinterpret_cast<void**>(&addin));
    Check(SUCCEEDED(hr) && addin, "CoCreateInstance(WorkbookTabs.Connect) via registry (hr=0x%08lX)", (unsigned long)hr);
    if (!addin) return 1;
    IRibbonExtensibility* ribbon = nullptr;
    hr = addin->QueryInterface(IID_IRibbonExtensibility, reinterpret_cast<void**>(&ribbon));
    Check(SUCCEEDED(hr) && ribbon, "add-in implements IRibbonExtensibility");
    BSTR xml = nullptr;
    if (ribbon) ribbon->GetCustomUI(SysAllocString(L"Microsoft.Excel.Workbook"), &xml);
    Check(xml && wcsstr(xml, L"wtShowTabs") && wcsstr(xml, L"TabView"), "GetCustomUI returns the View-tab group");
    if (xml) {
        FILE* f = fopen("ribbon.xml", "wb");
        if (f) { std::string s = Narrow(xml); fwrite(s.data(), 1, s.size(), f); fclose(f); }
    }
    SAFEARRAY* custom = nullptr;
    hr = addin->OnConnection(g_app, ext_cm_Startup, nullptr, &custom);
    Check(SUCCEEDED(hr), "OnConnection");
    addin->OnStartupComplete(&custom);
    Check(g_app->sinks.size() == 1 && g_app->sinks[0], "add-in subscribed to AppEvents");
    IDispatch* addinDisp = nullptr;
    addin->QueryInterface(IID_IDispatch, reinterpret_cast<void**>(&addinDisp));
    DispObj ribbonUI;
    int invalidates = 0;
    ribbonUI.Add(L"Invalidate", [&](WORD, DISPPARAMS*, VARIANT* r) { invalidates++; VariantInit(r); return S_OK; });
    hr = CallByName(addinDisp, L"WT_OnRibbonLoad", { VDisp(&ribbonUI) }, nullptr);
    Check(SUCCEEDED(hr), "ribbon onLoad callback (hr=0x%08lX)", (unsigned long)hr);
    Pump(700);

    // ---- initial state: three tabs, ONE window on screen ----
    FakeWindow* w1 = wb1->windows[0];
    FakeWindow* w2 = wb2->windows[0];
    FakeWindow* w3 = wb3->windows[0];
    for (FakeWindow* w : { w1, w2, w3 }) CheckLayout(w, "initial");
    HWND s3 = StripOf(w3);
    Check(TabCount(s3) == 3, "3 tabs in the strip (got %d)", TabCount(s3));
    Check(Captions(s3) == "Budget 2026.xlsx | Sales Report Q4 - Final.xlsx | Book3", "tabs in workbook order: %s",
          Captions(s3).c_str());
    Check((TabFlags(s3, 2) & 1) && !(TabFlags(s3, 0) & 1), "Book3's own tab is the active one in its window");
    Check(VisibleFrames() == 1 && IsWindowVisible(w3->frame), "single-window mode: only Book3's window is on screen (%d visible)",
          VisibleFrames());
    Check(Captions(StripOf(w1)) == Captions(s3), "the hidden windows carry the same tabs");
    SaveShot(w3->frame, (tag + "01_initial.bmp").c_str());

    // ---- click a tab: that workbook takes the window's place, the previous one is hidden ----
    Click(s3, Center(TabRect(s3, 0)));
    Pump(500);
    Check(g_app->active == w1, "clicking tab 1 activates 'Budget 2026.xlsx'");
    Check(IsWindowVisible(w1->frame) && !IsWindowVisible(w3->frame) && VisibleFrames() == 1,
          "Budget is on screen, Book3's window is hidden (%d visible)", VisibleFrames());
    Check(SameRect(w1->frame, w3->frame), "Budget's window took exactly Book3's place");
    Check(GetForegroundWindow() == w1->frame, "Budget's window is in front");
    Check(w1->titleBar && BrokenShown() == 0, "and it has its ribbon and title bar right away (no repair needed)");
    CheckLayout(w1, "after switch");
    SaveShot(w1->frame, (tag + "02_after_switch.bmp").c_str());
    RECT groupRect;
    GetWindowRect(w1->frame, &groupRect);

    // ---- unsaved indicator ----
    wb2->saved = false;
    Fire(XL_SheetChange, { VDisp(wb2), VDisp(wb2) });
    Pump(600);
    HWND s1 = StripOf(w1);
    Check((TabFlags(s1, 1) & 2) != 0, "unsaved workbook shows the unsaved marker");
    Check((TabFlags(s1, 0) & 2) == 0, "saved workbook has no unsaved marker");
    POINT hov = Center(TabRect(s1, 2));
    SendMessageW(s1, WM_MOUSEMOVE, 0, MAKELPARAM(hov.x, hov.y));
    SaveShot(w1->frame, (tag + "03_unsaved_and_hover.bmp").c_str());
    SendMessageW(s1, WM_MOUSELEAVE, 0, 0);

    // ---- drag tab 1 to the end ----
    RECT last = TabRect(s1, 2);
    Drag(s1, Center(TabRect(s1, 0)), POINT{ last.right - 5, (last.top + last.bottom) / 2 });
    Pump(300);
    Check(Captions(s1) == "Sales Report Q4 - Final.xlsx | Book3 | Budget 2026.xlsx", "drag reorders tabs: %s",
          Captions(s1).c_str());
    Check(Captions(StripOf(w2)) == Captions(s1), "the new order is in every window of the group");

    // ---- middle-click closes a (hidden) workbook ----
    MiddleClick(s1, Center(TabRect(s1, 0)));
    Pump(600);
    Check(w2->frame == nullptr, "middle-click closed 'Sales Report'");
    Check(TabCount(s1) == 2, "2 tabs left (got %d): %s", TabCount(s1), Captions(s1).c_str());
    Check(g_app->active == w1 && VisibleFrames() == 1, "the current workbook stays on screen alone");

    // ---- double-click on empty space: new workbook, created right in the window's place ----
    RECT sr;
    GetClientRect(s1, &sr);
    DoubleClick(s1, POINT{ sr.right - 40, sr.bottom / 2 });
    Pump(900);
    Check(g_app->adds == 1, "double-click on empty space created a workbook");
    FakeWindow* w4 = g_app->workbooks.back()->windows[0];
    Check(g_app->active == w4, "the new workbook is active");
    Check(SameRect(w4->frame, w1->frame), "it opened in the same place");
    Check(VisibleFrames() == 1 && IsWindowVisible(w4->frame), "and the previous workbook was hidden (%d visible)", VisibleFrames());
    HWND s4 = StripOf(w4);
    Check(TabCount(s4) == 3 && Narrow(TabCaption(s4, 2)) == "Book4", "new tab appended at the end: %s", Captions(s4).c_str());
    CheckLayout(w4, "new workbook");
    Check(!w4->shownEarly && w4->titleBar, "the add-in waited for Excel to show the new window (it has its ribbon)");

    // ---- Excel moves a freshly opened window a moment later: it is put back in place ----
    g_moveNewWindows = true;
    VARIANT nr;
    VariantInit(&nr);
    CallByName(&g_app->workbooksColl, L"Add", {}, &nr);
    VariantClear(&nr);
    Pump(1200);
    g_moveNewWindows = false;
    FakeWindow* w5 = g_app->workbooks.back()->windows[0];
    Check(g_app->active == w5 && SameRect(w5->frame, w4->frame), "a window Excel moved right after opening is back in place");
    Check(VisibleFrames() == 1, "still one window on screen (%d)", VisibleFrames());

    // ---- a workbook Excel takes a while to set up: the add-in waits until Excel shows it ----
    {
        FakeWindow* before = g_app->active;
        g_buildMs = 900;
        VARIANT r;
        VariantInit(&r);
        CallByName(&g_app->workbooksColl, L"Add", {}, &r);
        VariantClear(&r);
        FakeWindow* slow = g_app->workbooks.back()->windows[0];
        Pump(450);
        Check(!IsWindowVisible(slow->frame) && IsWindowVisible(before->frame) && VisibleFrames() == 1,
              "a window Excel is still setting up is not shown early; the current one stays on screen (%d visible)",
              VisibleFrames());
        Pump(1300);
        Check(g_app->active == slow && IsWindowVisible(slow->frame) && !IsWindowVisible(before->frame) &&
                  VisibleFrames() == 1 && SameRect(slow->frame, before->frame),
              "once Excel shows it, it takes the window's place (%d visible)", VisibleFrames());
        Check(!slow->shownEarly && slow->titleBar, "and it has its ribbon and title bar");
        CheckLayout(slow, "slowly opened workbook");
        g_buildMs = 150;
        // close it again so the rest of the tests see the same workbooks as before
        CallByName(slow, L"Close", {}, &r);
        VariantClear(&r);
        Pump(700);
        Check(g_app->active == before && IsWindowVisible(before->frame) && VisibleFrames() == 1,
              "closing it brings the previous workbook back (%d visible)", VisibleFrames());
    }

    // ---- close button on the active tab: the neighbouring tab appears in the same place ----
    HWND s5 = StripOf(w5);
    int ai = ActiveTabIndex(s5);
    RECT t5 = TabRect(s5, ai);
    POINT closePt = { t5.right - 6 - 8, (t5.top + t5.bottom) / 2 };
    SendMessageW(s5, WM_MOUSEMOVE, 0, MAKELPARAM(closePt.x, closePt.y));
    SaveShot(w5->frame, (tag + "04_close_hover.bmp").c_str());
    Click(s5, closePt);
    Pump(700);
    Check(w5->frame == nullptr, "close button closed Book5");
    FakeWindow* now = g_app->active;
    RECT nowRect = {};
    if (now) GetWindowRect(now->frame, &nowRect);
    Check(now && IsWindowVisible(now->frame) && VisibleFrames() == 1 && EqualRect(&nowRect, &groupRect),
          "another tab took its place in the same window (%d visible)", VisibleFrames());
    for (FakeWindow* w : g_app->AllWindows())
        Check(TabCount(StripOf(w)) == 3, "strip of %s shows 3 tabs", Narrow(w->wb->name).c_str());
    Pump(500);
    Check(BrokenShown() == 0, "the workbook that took the closed one's place has its ribbon");

    // ---- keyboard: Ctrl+Alt+Right / Ctrl+Alt+Left ----
    FakeWindow* kb = g_app->active;
    HWND skb = StripOf(kb);
    int ki = ActiveTabIndex(skb), kn = TabCount(skb);
    std::string expectNext = Narrow(TabCaption(skb, (ki + 1) % kn));
    SendHotkey(VK_RIGHT);
    Pump(700);
    Check(g_app->active && Narrow(g_app->active->wb->name) == expectNext,
          "Ctrl+Alt+Right switches to the next tab (%s)", expectNext.c_str());
    SendHotkey(VK_LEFT);
    Pump(700);
    Check(g_app->active == kb, "Ctrl+Alt+Left switches back");
    Check(VisibleFrames() == 1, "one window on screen after keyboard switching (%d)", VisibleFrames());
    Check(BrokenShown() == 0, "every window shown by the keyboard switching has its ribbon");

    // ---- while a cell is being edited, tabs do not switch ----
    g_ready = false;
    HWND sk = StripOf(g_app->active);
    int other = ActiveTabIndex(sk) == 0 ? 1 : 0;
    FakeWindow* stay = g_app->active;
    Click(sk, Center(TabRect(sk, other)));
    Pump(400);
    Check(g_app->active == stay && VisibleFrames() == 1, "no switching while Excel is busy (cell edit mode)");
    g_ready = true;

    // ---- Excel activates a hidden workbook by itself (Ctrl+Tab, Switch Windows) ----
    FakeWindow* hiddenW = nullptr;
    for (FakeWindow* w : g_app->AllWindows())
        if (!IsWindowVisible(w->frame)) hiddenW = w;
    ActivateFake(hiddenW);
    Pump(600);
    RECT hr2;
    GetWindowRect(hiddenW->frame, &hr2);
    Check(IsWindowVisible(hiddenW->frame) && VisibleFrames() == 1 && EqualRect(&hr2, &groupRect),
          "a workbook Excel activates by itself comes on screen in the same place");
    Check(hiddenW->titleBar, "with its ribbon (Excel activated it while it was hidden; it is activated again)");

    // ---- something shows a hidden window again: it is hidden again ----
    FakeWindow* reshow = nullptr;
    for (FakeWindow* w : g_app->AllWindows())
        if (!IsWindowVisible(w->frame)) reshow = w;
    ShowWindow(reshow->frame, SW_SHOWNA);
    Pump(1400);
    Check(!IsWindowVisible(reshow->frame) && VisibleFrames() == 1, "a hidden window shown from outside is hidden again");

    // ---- a macro hides Excel (Application.Visible = False): the add-in must not show windows ----
    g_appVisible = false;
    FakeWindow* shownBefore = g_app->active;
    for (FakeWindow* w : g_app->AllWindows())
        if (IsWindowVisible(w->frame)) ShowWindow(w->frame, SW_HIDE);
    Pump(1400);
    Check(VisibleFrames() == 0, "while Excel is hidden by a macro, no window is shown (%d visible)", VisibleFrames());
    g_appVisible = true;
    ShowWindow(shownBefore->frame, SW_SHOW);
    Pump(1400);
    Check(VisibleFrames() == 1 && IsWindowVisible(shownBefore->frame), "when Excel is visible again, one window (%d)",
          VisibleFrames());
    Check(shownBefore->titleBar, "and it has its ribbon (repaired after the macro showed it)");

    // ---- many workbooks: tabs shrink, then overflow with an 'all tabs' button ----
    while (g_app->AllWindows().size() < 11) {  // like pressing Ctrl+N several times
        VARIANT r;
        VariantInit(&r);
        CallByName(&g_app->workbooksColl, L"Add", {}, &r);
        VariantClear(&r);
        Pump(250);
    }
    Pump(600);
    HWND sa = StripOf(g_app->active);
    Check(TabCount(sa) == 11, "11 tabs (got %d)", TabCount(sa));
    Check((TabFlags(sa, 0) & 4) != 0, "overflow button shown when tabs do not fit");
    Check(VisibleFrames() == 1, "only one window on screen with 11 workbooks open (%d)", VisibleFrames());
    Check(ShownEarly() == 0, "no new window was shown before Excel had set it up (%d were)", ShownEarly());
    RECT rl = TabRect(sa, ActiveTabIndex(sa));
    GetClientRect(sa, &sr);
    Check(rl.right <= sr.right - 32 && rl.left >= 4, "active tab scrolled into view (%ld-%ld of %ld)", rl.left, rl.right, sr.right);
    SaveShot(g_app->active->frame, (tag + "05_overflow.bmp").c_str());

    // ---- resize, maximise, formula bar height change: strip follows ----
    FakeWindow* wa = g_app->active;  // opened a moment ago: user changes must win over keeping it in place
    SendMessageW(wa->frame, WM_ENTERSIZEMOVE, 0, 0);  // like dragging the border with the mouse
    SetWindowPos(wa->frame, nullptr, 20, 20, 1300, 820, SWP_NOZORDER);
    SendMessageW(wa->frame, WM_EXITSIZEMOVE, 0, 0);
    Pump(300);
    CheckLayout(wa, "resized");
    RECT ur;
    GetWindowRect(wa->frame, &ur);
    Check(ur.left == 20 && ur.top == 20 && ur.right - ur.left == 1300, "the user's resize of a just-opened window is kept");
    SendMessageW(wa->frame, WM_SYSCOMMAND, SC_MAXIMIZE, 0);  // like clicking the maximise button
    Pump(300);
    Check(IsZoomed(wa->frame) != FALSE, "the user's maximise is kept");
    CheckLayout(wa, "maximized");
    g_formulaH = 64;
    LayoutFrame(wa->frame);
    Pump(300);
    CheckLayout(wa, "taller formula bar");
    g_formulaH = 24;
    LayoutFrame(wa->frame);
    Pump(300);

    // ---- switching from a maximised window: the next workbook is maximised in its place ----
    HWND sm = StripOf(wa);
    Click(sm, Center(TabRect(sm, ActiveTabIndex(sm) == 0 ? 1 : 0)));
    Pump(500);
    FakeWindow* first = g_app->active;
    Check(first != wa && IsZoomed(first->frame) && !IsWindowVisible(wa->frame) && VisibleFrames() == 1,
          "switching from a maximised window shows the next workbook maximised in its place");
    CheckLayout(first, "switched while maximized");
    ShowWindow(first->frame, SW_RESTORE);
    Pump(300);

    // ---- minimise: nothing else pops up; restoring and switching works ----
    FakeWindow* front = g_app->active;
    ShowWindow(front->frame, SW_MINIMIZE);
    Pump(600);
    int others = 0;
    for (FakeWindow* w : g_app->AllWindows())
        if (w != front && IsWindowVisible(w->frame)) others++;
    Check(others == 0, "minimising the window does not uncover another workbook (%d visible)", others);
    ShowWindow(front->frame, SW_RESTORE);
    ActivateFake(front);
    Pump(300);
    HWND sf = StripOf(front);
    Click(sf, Center(TabRect(sf, ActiveTabIndex(sf) == 0 ? 1 : 0)));
    Pump(600);
    {
        RECT a = {}, b = {};
        GetWindowRect(g_app->active->frame, &a);
        GetWindowRect(front->frame, &b);
        Check(g_app->active != front && IsWindowVisible(g_app->active->frame) && !IsIconic(g_app->active->frame) &&
                  EqualRect(&a, &b) && VisibleFrames() == 1,
              "after restoring, switching tabs still swaps the workbook in place (active %ld,%ld-%ld,%ld zoomed=%d, "
              "front %ld,%ld-%ld,%ld zoomed=%d, %d visible, same=%d)",
              a.left, a.top, a.right, a.bottom, (int)IsZoomed(g_app->active->frame), b.left, b.top, b.right, b.bottom,
              (int)IsZoomed(front->frame), VisibleFrames(), (int)(g_app->active == front));
    }

    // ---- healthy windows are left alone: no refresh after a normal switch ----
    {
        FakeWindow* from = g_app->active;
        HWND sh = StripOf(from);
        Click(sh, Center(TabRect(sh, ActiveTabIndex(sh) == 0 ? 1 : 0)));
        Pump(150);
        FakeWindow* to = g_app->active;
        int before = to->sizeEvents, hidesBefore = to->hides;
        Pump(2800);
        Check(to != from && to->sizeEvents == before && to->hides == hidesBefore,
              "a window shown normally is left alone afterwards (%d extra resizes, %d hides)", to->sizeEvents - before,
              to->hides - hidesBefore);
    }

    // ---- Excel does not lay out the ribbon of a window shown again: the add-in fixes it ----
    {
        g_flakyRibbon = true;
        FakeWindow* rb = g_app->active;
        int goodTop = ContentTopOf(rb);
        HWND srb = StripOf(rb);
        Click(srb, Center(TabRect(srb, ActiveTabIndex(srb) == 0 ? 1 : 0)));
        Pump(1500);
        FakeWindow* rt = g_app->active;
        Check(rt != rb && rt->collapsedLayouts > 0, "simulated Excel quirk: the window was first laid out without its ribbon");
        Check(ContentTopOf(rt) == goodTop, "the add-in made Excel lay the ribbon out again (grid at %d px, expected %d px)",
              ContentTopOf(rt), goodTop);
        Check(SameRect(rt->frame, rb->frame), "and the window has exactly its old size and place again");
        CheckLayout(rt, "after ribbon refresh");
        g_flakyRibbon = false;
    }

    // ---- the ribbon goes missing later, without any tab switch: the regular check repairs it ----
    {
        FakeWindow* w = g_app->active;
        int goodTop = ContentTopOf(w);
        BreakRibbon(w);
        int brokenTop = ContentTopOf(w);
        Pump(2500);
        Check(brokenTop < goodTop && ContentTopOf(w) == goodTop,
              "a ribbon that goes missing later is repaired too (grid %d -> %d px, expected %d px)", brokenTop,
              ContentTopOf(w), goodTop);
    }

    // ---- Excel can only lay the ribbon out after 2.5 s: repairs keep trying until it works ----
    {
        g_flakyRibbon = true;
        g_ribbonReadyMs = 2500;
        FakeWindow* rb = g_app->active;
        int goodTop = ContentTopOf(rb);
        HWND srb = StripOf(rb);
        Click(srb, Center(TabRect(srb, ActiveTabIndex(srb) == 0 ? 1 : 0)));
        Pump(6000);
        FakeWindow* rt = g_app->active;
        Check(rt != rb && rt->collapsedLayouts > 0 && ContentTopOf(rt) == goodTop,
              "a ribbon that is only ready after 2.5 s is repaired as well (grid at %d px, expected %d px)",
              ContentTopOf(rt), goodTop);
        Check(SameRect(rt->frame, rb->frame), "the window keeps its size and place");
        g_flakyRibbon = false;
        g_ribbonReadyMs = 0;
    }

    // ---- a ribbon hidden on purpose (like Auto-hide Ribbon) is not fought over ----
    {
        FakeWindow* w = g_app->active;
        w->ribbonOff = true;
        LayoutFrame(w->frame);
        int before = w->sizeEvents, hidesBefore = w->hides;
        Pump(8000);
        int refreshes = (w->sizeEvents - before) / 2;
        Check(refreshes >= 1 && refreshes <= 5, "a ribbon hidden on purpose gets only a few refresh attempts (%d in 8 s)",
              refreshes);
        Check(w->hides == hidesBefore, "and that window is never hidden and shown again for it (%d hides)",
              w->hides - hidesBefore);
        w->ribbonOff = false;
        LayoutFrame(w->frame);
        Pump(1500);
        CheckLayout(w, "ribbon shown again");
    }

    // ---- something copied in one workbook can be pasted in another: switching keeps cut/copy mode ----
    {
        FakeWindow* from = g_app->active;
        HWND sc = StripOf(from);
        g_cutCopy = 1;
        Click(sc, Center(TabRect(sc, ActiveTabIndex(sc) == 0 ? 1 : 0)));
        Pump(800);
        FakeWindow* to = g_app->active;
        Check(to != from && g_cutCopy == 1, "switching tabs keeps what was copied (cut/copy mode still on)");
        Check(to->titleBar && BrokenShown() == 0, "and the workbook switched to has its ribbon and title bar");
        g_cutCopy = 0;
    }

    // ---- the window loses Office's title bar and its ribbon later (Windows' plain title bar is shown) ----
    {
        FakeWindow* w = g_app->active;
        ActivateFake(w);
        Pump(300);
        int healthyFrame = FrameTop(w), goodTop = ContentTopOf(w);
        RECT before = ScreenWindow(w->frame);
        int hidesBefore = w->hides;
        BreakTitleBar(w);
        Check(FrameTop(w) > healthyFrame + 10, "simulated failure: Windows' title bar is shown (frame %d -> %d px)",
              healthyFrame, FrameTop(w));
        Pump(3000);
        RECT after = ScreenWindow(w->frame);
        Check(w->titleBar && ContentTopOf(w) == goodTop && FrameTop(w) == healthyFrame,
              "a window without its title bar and ribbon gets them back (grid at %d px, expected %d px)",
              ContentTopOf(w), goodTop);
        Check(w->hides == hidesBefore, "by activating it anew, without hiding it (%d hides)", w->hides - hidesBefore);
        Check(IsWindowVisible(w->frame) && g_app->active == w && GetForegroundWindow() == w->frame &&
                  EqualRect(&before, &after) && VisibleFrames() == 1,
              "it stays the active window, in front, in the same place (%d visible)", VisibleFrames());
        CheckLayout(w, "after the title bar repair");
        SaveShot(w->frame, (tag + "08_after_titlebar_repair.bmp").c_str());
    }

    // ---- the same while something is copied: repaired, and the copy can still be pasted ----
    {
        FakeWindow* w = g_app->active;
        int hidesBefore = w->hides;
        g_cutCopy = 1;
        BreakTitleBar(w);
        Pump(3000);
        Check(w->titleBar && g_cutCopy == 1 && w->hides == hidesBefore,
              "a ribbon lost while cells are copied is repaired and cut/copy mode stays on (%d hides)",
              w->hides - hidesBefore);
        g_cutCopy = 0;
    }

    // ---- nothing helps: never hidden while something is copied; a few attempts; then Restore Ribbon ----
    {
        FakeWindow* w = g_app->active;
        int hidesBefore = w->hides;
        w->stuck = true;
        g_cutCopy = 1;
        BreakTitleBar(w);
        Pump(7000);
        Check(!w->titleBar && w->hides == hidesBefore && g_cutCopy == 1,
              "while cells are copied, a window that is not repaired yet is never hidden (%d hides; copy %s)",
              w->hides - hidesBefore, g_cutCopy ? "kept" : "lost");
        g_cutCopy = 0;
        Pump(9000);
        int tries = w->hides - hidesBefore;
        Check(!w->titleBar && tries >= 1 && tries <= 4,
              "once nothing is copied: a window nothing can repair gets only a few attempts (%d in 9 s)", tries);
        Check(IsWindowVisible(w->frame) && g_app->active == w && VisibleFrames() == 1,
              "and it stays on screen as the active window (%d visible)", VisibleFrames());
        w->stuck = false;
        HWND sw = StripOf(w);
        RunCmd(sw, CMD_RESTORE_RIBBON, ActiveTabIndex(sw), 0);
        Pump(1200);
        Check(w->titleBar && IsWindowVisible(w->frame) && g_app->active == w,
              "Restore Ribbon in This Window brings the ribbon back");
        CheckLayout(w, "after Restore Ribbon");
    }

    // ---- tab groups: Move to New Window ----
    FakeWindow* A = g_app->active;
    HWND sA = StripOf(A);
    int nA = TabCount(sA);
    int idxT = ActiveTabIndex(sA) == 0 ? 1 : 0;
    std::string capT = Narrow(TabCaption(sA, idxT));
    RunCmd(sA, CMD_GROUP_NEW, idxT, 0);
    Pump(700);
    FakeWindow* T = FindByName(capT);
    Check(T && g_app->active == T, "Move to New Window: '%s' is active in its own window", capT.c_str());
    Check(VisibleFrames() == 2 && IsWindowVisible(A->frame) && IsWindowVisible(T->frame),
          "two windows on screen now (%d)", VisibleFrames());
    Check(TabCount(StripOf(T)) == 1 && TabCount(sA) == nA - 1, "the tab left the first window (%d -> %d tabs)", nA,
          TabCount(sA));
    Check(GroupOfWin(T) != GroupOfWin(A) && GroupOfWin(T) != 0, "it is a separate tab group");
    {
        RECT rt = ScreenWindow(T->frame), ra = ScreenWindow(A->frame);
        Check(!SameRect(T->frame, A->frame),
              "the new window is offset so both can be seen (new %ld,%ld-%ld,%ld zoomed=%d, old %ld,%ld-%ld,%ld zoomed=%d)",
              rt.left, rt.top, rt.right, rt.bottom, (int)IsZoomed(T->frame), ra.left, ra.top, ra.right, ra.bottom,
              (int)IsZoomed(A->frame));
    }
    Pump(300);
    Check(BrokenShown() == 0, "both windows have their ribbon after Move to New Window");
    CheckLayout(T, "split window");
    SaveShot(T->frame, (tag + "07_split.bmp").c_str());

    // a second one
    int idxU = ActiveTabIndex(sA) == 0 ? 1 : 0;
    std::string capU = Narrow(TabCaption(sA, idxU));
    RunCmd(sA, CMD_GROUP_NEW, idxU, 0);
    Pump(700);
    FakeWindow* U = FindByName(capU);
    Check(U && g_app->active == U && VisibleFrames() == 3, "second Move to New Window: three windows (%d)", VisibleFrames());

    // ---- Move to Window: U joins T's window ----
    int gT = GroupOfWin(T);
    RunCmd(StripOf(U), CMD_GROUP_MOVE, 0, gT);
    Pump(700);
    Check(g_app->active == U && GroupOfWin(U) == gT, "Move to Window: '%s' joined '%s''s window", capU.c_str(), capT.c_str());
    Check(VisibleFrames() == 2 && !IsWindowVisible(T->frame) && SameRect(U->frame, T->frame),
          "it took that window's place; the other tab there is hidden (%d visible)", VisibleFrames());
    HWND sU = StripOf(U);
    Check(TabCount(sU) == 2 && Narrow(TabCaption(sU, 1)) == capU, "it was added as the last tab of that window: %s",
          Captions(sU).c_str());
    Check(TabCount(sA) == nA - 2, "the first window kept its other %d tabs", TabCount(sA));
    Pump(300);
    Check(BrokenShown() == 0, "every window on screen has its ribbon after Move to Window");

    // keyboard switching stays within a window's own tabs
    SendHotkey(VK_LEFT);
    Pump(700);
    Check(g_app->active == T && IsWindowVisible(T->frame) && !IsWindowVisible(U->frame) && VisibleFrames() == 2,
          "Ctrl+Alt+Left cycles through the tabs of that window only");

    // ---- Merge All Windows ----
    int total = (int)g_app->AllWindows().size();
    RunCmd(sA, CMD_GROUP_MERGE, 0, 0);
    Pump(700);
    Check(VisibleFrames() == 1 && IsWindowVisible(A->frame), "Merge All Windows: one window again (%d)", VisibleFrames());
    Check(TabCount(sA) == total, "all %d tabs in one window (got %d)", total, TabCount(sA));

    // ---- dark theme (Office "Black" theme) ----
    HKEY k;
    if (RegCreateKeyExW(HKEY_CURRENT_USER, L"Software\\Microsoft\\Office\\16.0\\Common", 0, nullptr, 0, KEY_SET_VALUE,
                        nullptr, &k, nullptr) == ERROR_SUCCESS) {
        DWORD v = 4;
        RegSetValueExW(k, L"UI Theme", 0, REG_DWORD, reinterpret_cast<BYTE*>(&v), sizeof(v));
        RegCloseKey(k);
    }
    Pump(1500);
    SaveShot(g_app->active->frame, (tag + "06_dark.bmp").c_str());
    RegDeleteKeyValueW(HKEY_CURRENT_USER, L"Software\\Microsoft\\Office\\16.0\\Common", L"UI Theme");
    Pump(1200);

    // ---- single-window mode off: independent windows, all visible, every tab everywhere ----
    DispObj ctlSingle;
    ctlSingle.Add(L"Id", [](WORD, DISPPARAMS*, VARIANT* r) { return RetStr(r, L"wtSingleWindow"); });
    CallByName(addinDisp, L"WT_OnCheck", { VDisp(&ctlSingle), VBool(false) }, nullptr);
    Pump(600);
    Check(VisibleFrames() == total, "single-window mode off: all %d workbook windows visible (%d)", total, VisibleFrames());
    Check(TabCount(StripOf(g_app->active)) == total, "every window lists every tab");
    {
        FakeWindow* user = g_app->active;
        Pump(3000);
        Check(BrokenShown() == 0, "every window shown again gets its ribbon (each is activated for a moment) - %d without",
              BrokenShown());
        Check(g_app->active == user && GetForegroundWindow() == user->frame,
              "and the window the user works in stays the active one");
    }
    CallByName(addinDisp, L"WT_OnCheck", { VDisp(&ctlSingle), VBool(true) }, nullptr);
    Pump(900);
    Check(VisibleFrames() == 1, "single-window mode on again: one window (%d)", VisibleFrames());

    // ---- ribbon checkbox: hide and show the tabs ----
    DispObj ctl;
    ctl.Add(L"Id", [](WORD, DISPPARAMS*, VARIANT* r) { return RetStr(r, L"wtShowTabs"); });
    VARIANT res;
    VariantInit(&res);
    CallByName(addinDisp, L"WT_GetPressed", { VDisp(&ctl) }, &res);
    Check(res.vt == VT_BOOL && res.boolVal == VARIANT_TRUE, "ribbon getPressed(Show Workbook Tabs) = true");
    int invBefore = invalidates;
    CallByName(addinDisp, L"WT_OnCheck", { VDisp(&ctl), VBool(false) }, nullptr);
    Pump(400);
    CheckNoStrips("tabs hidden via ribbon");
    Check(invalidates > invBefore, "ribbon was invalidated after the change");
    VariantInit(&res);
    CallByName(addinDisp, L"WT_GetPressed", { VDisp(&ctl) }, &res);
    Check(res.vt == VT_BOOL && res.boolVal == VARIANT_FALSE, "ribbon getPressed now false");
    CallByName(addinDisp, L"WT_OnCheck", { VDisp(&ctl), VBool(true) }, nullptr);
    Pump(900);
    for (FakeWindow* w : g_app->AllWindows()) CheckLayout(w, "tabs shown again");
    Check(VisibleFrames() == 1, "tabs back: one window again (%d)", VisibleFrames());

    // ---- disable / re-enable the add-in (File > Options > COM Add-ins) ----
    addin->OnDisconnection(ext_dm_UserClosed, &custom);
    Pump(400);
    CheckNoStrips("add-in disconnected");
    Check(g_app->sinks.empty() || !g_app->sinks[0], "event subscription removed");
    addin->OnConnection(g_app, ext_cm_AfterStartup, nullptr, &custom);
    Pump(900);
    for (FakeWindow* w : g_app->AllWindows()) CheckLayout(w, "re-connected");
    Check(VisibleFrames() == 1, "re-connected: one window again (%d)", VisibleFrames());

    Check(ShownEarly() == 0, "no window was ever shown before Excel had set it up (%d were)", ShownEarly());
    Check(g_xlmCalls == 0, "the add-in never asks Excel to run Excel 4.0 macro functions (%d calls)", g_xlmCalls);

    // ---- shutdown ----
    addin->OnBeginShutdown(&custom);
    addin->OnDisconnection(ext_dm_HostShutdown, &custom);
    Pump(200);
    {
        bool none = true;
        for (FakeWindow* w : g_app->AllWindows())
            if (StripOf(w)) none = false;
        Check(none, "host shutdown: no tab strips remain");
    }
    if (ribbon) ribbon->Release();
    if (addinDisp) addinDisp->Release();
    ULONG left = addin->Release();
    Check(left == 0, "add-in object released cleanly (refcount %lu)", left);

    if (!DispObj::unknown.empty()) {
        std::string s;
        for (auto& u : DispObj::unknown) s += Narrow(u) + " ";
        Note("object-model names the add-in asked for that the fake does not implement: %s", s.c_str());
    }
    for (FakeWindow* w : g_app->AllWindows()) DestroyWindow(w->frame);
    Pump(100);
    printf("\nRESULT: %d passed, %d failed\n", g_pass, g_fail);
    fflush(stdout);
    OleUninitialize();
    return g_fail ? 2 : 0;
}
