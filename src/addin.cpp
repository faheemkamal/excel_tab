// COM plumbing: the add-in object Excel creates (IDTExtensibility2 + ribbon), the class factory,
// and the DLL exports including per-user (no admin) registration.
#include "manager.h"
#include <new>

HINSTANCE g_hInst = nullptr;

// {CC654D52-4670-4117-97E4-ED048A962179}
const CLSID CLSID_WorkbookTabs = { 0xCC654D52, 0x4670, 0x4117, { 0x97, 0xE4, 0xED, 0x04, 0x8A, 0x96, 0x21, 0x79 } };
const IID IID_IDTExtensibility2 = { 0xB65AD801, 0xABAF, 0x11D0, { 0xBB, 0x8B, 0x00, 0xA0, 0xC9, 0x0F, 0x27, 0x44 } };
const IID IID_IRibbonExtensibility = { 0x000C0396, 0x0000, 0x0000, { 0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46 } };
const IID DIID_AppEvents = { 0x00024413, 0x0000, 0x0000, { 0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46 } };

namespace {

IDispatch* g_ribbonUI = nullptr;

const wchar_t kRibbonXml[] =
    LR"XML(<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" onLoad="WT_OnRibbonLoad">
  <ribbon>
    <tabs>
      <tab idMso="TabView">
        <group id="WorkbookTabsGroup" label="Workbook Tabs">
          <checkBox id="wtShowTabs" label="Show Workbook Tabs" onAction="WT_OnCheck" getPressed="WT_GetPressed"
            screentip="Show Workbook Tabs"
            supertip="Show a tab for every open workbook above the grid. Click a tab to switch workbooks, middle-click to close, drag to reorder, right-click for more."/>
          <checkBox id="wtSingleWindow" label="Single-Window Mode" onAction="WT_OnCheck" getPressed="WT_GetPressed"
            screentip="Single-Window Mode"
            supertip="One Excel window per tab group: switching tabs swaps the workbook inside the same window and the other workbook windows stay hidden. Right-click a tab to move it to a new window or into another window."/>
          <checkBox id="wtCloseButtons" label="Close Buttons on Tabs" onAction="WT_OnCheck" getPressed="WT_GetPressed"
            screentip="Close Buttons on Tabs"
            supertip="Show a close button on the current tab and on the tab under the mouse pointer."/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>)XML";

enum : DISPID { DISPID_RIBBON_LOAD = 1001, DISPID_RIBBON_CHECK = 1002, DISPID_RIBBON_PRESSED = 1003 };

int RibbonIdToCmd(const std::wstring& id) {
    if (id == L"wtShowTabs") return CMD_SHOW_TABS;
    if (id == L"wtSingleWindow") return CMD_OPT_ALIGN;
    if (id == L"wtCloseButtons") return CMD_OPT_CLOSEBTN;
    return CMD_NONE;
}

class Connect final : public IDTExtensibility2, public IRibbonExtensibility {
public:
    Connect() = default;

    // IUnknown
    STDMETHODIMP QueryInterface(REFIID riid, void** ppv) override {
        if (!ppv) return E_POINTER;
        *ppv = nullptr;
        if (IsEqualIID(riid, IID_IUnknown) || IsEqualIID(riid, IID_IDispatch) || IsEqualIID(riid, IID_IDTExtensibility2))
            *ppv = static_cast<IDTExtensibility2*>(this);
        else if (IsEqualIID(riid, IID_IRibbonExtensibility))
            *ppv = static_cast<IRibbonExtensibility*>(this);
        else
            return E_NOINTERFACE;
        AddRef();
        return S_OK;
    }
    STDMETHODIMP_(ULONG) AddRef() override { return (ULONG)InterlockedIncrement(&refs_); }
    STDMETHODIMP_(ULONG) Release() override {
        LONG r = InterlockedDecrement(&refs_);
        if (r == 0) delete this;
        return (ULONG)r;
    }

    // IDispatch: Office calls the ribbon callbacks by name through this.
    STDMETHODIMP GetTypeInfoCount(UINT* n) override { if (n) *n = 0; return S_OK; }
    STDMETHODIMP GetTypeInfo(UINT, LCID, ITypeInfo** t) override { if (t) *t = nullptr; return E_NOTIMPL; }
    STDMETHODIMP GetIDsOfNames(REFIID, LPOLESTR* names, UINT count, LCID, DISPID* ids) override {
        if (!names || !ids) return E_POINTER;
        HRESULT hr = S_OK;
        for (UINT i = 0; i < count; ++i) {
            ids[i] = DISPID_UNKNOWN;
            if (i == 0 && names[0]) {
                if (!lstrcmpiW(names[0], L"WT_OnRibbonLoad")) ids[0] = DISPID_RIBBON_LOAD;
                else if (!lstrcmpiW(names[0], L"WT_OnCheck")) ids[0] = DISPID_RIBBON_CHECK;
                else if (!lstrcmpiW(names[0], L"WT_GetPressed")) ids[0] = DISPID_RIBBON_PRESSED;
                else hr = DISP_E_UNKNOWNNAME;
            } else {
                hr = DISP_E_UNKNOWNNAME;
            }
        }
        return hr;
    }
    STDMETHODIMP Invoke(DISPID id, REFIID, LCID, WORD, DISPPARAMS* p, VARIANT* result, EXCEPINFO*, UINT*) override {
        try {
            UINT n = p ? p->cArgs : 0;
            auto arg = [&](UINT i) -> VARIANT& { return p->rgvarg[n - 1 - i]; };  // natural order
            switch (id) {
            case DISPID_RIBBON_LOAD:
                if (n >= 1) {
                    Disp ui = DispFromVariant(arg(0));
                    if (g_ribbonUI) g_ribbonUI->Release();
                    g_ribbonUI = ui.get();
                    if (g_ribbonUI) g_ribbonUI->AddRef();
                }
                if (result) VariantInit(result);
                return S_OK;
            case DISPID_RIBBON_CHECK:
                if (n >= 2) {
                    Disp ctl = DispFromVariant(arg(0));
                    int cmd = RibbonIdToCmd(ctl.GetStr(L"Id"));
                    if (cmd) g_mgr.SetOption(cmd, VariantToBool(arg(1), false));
                }
                if (result) VariantInit(result);
                return S_OK;
            case DISPID_RIBBON_PRESSED: {
                bool v = false;
                if (n >= 1) {
                    Disp ctl = DispFromVariant(arg(0));
                    int cmd = RibbonIdToCmd(ctl.GetStr(L"Id"));
                    v = cmd ? g_mgr.GetOption(cmd) : false;
                }
                if (result) {
                    VariantInit(result);
                    result->vt = VT_BOOL;
                    result->boolVal = v ? VARIANT_TRUE : VARIANT_FALSE;
                }
                if (n >= 2) {  // VBA-style "ByRef returnedVal" calling convention, just in case
                    VARIANT& out = arg(1);
                    if (out.vt == (VT_BYREF | VT_VARIANT) && out.pvarVal) {
                        VariantClear(out.pvarVal);
                        out.pvarVal->vt = VT_BOOL;
                        out.pvarVal->boolVal = v ? VARIANT_TRUE : VARIANT_FALSE;
                    } else if (out.vt == (VT_BYREF | VT_BOOL) && out.pboolVal) {
                        *out.pboolVal = v ? VARIANT_TRUE : VARIANT_FALSE;
                    }
                }
                return S_OK;
            }
            }
        } catch (...) {
            return E_FAIL;
        }
        return DISP_E_MEMBERNOTFOUND;
    }

    // IDTExtensibility2
    STDMETHODIMP OnConnection(IDispatch* app, ext_ConnectMode mode, IDispatch*, SAFEARRAY**) override {
        try {
            LogInit();
            g_settings.Load();
            if (connected_ || g_mgr.Running()) return S_OK;
            connected_ = true;
            LogV(L"OnConnection (mode %d)", (int)mode);
            INITCOMMONCONTROLSEX icc = { sizeof(icc), ICC_WIN95_CLASSES };
            InitCommonControlsEx(&icc);
            if (app) g_mgr.Start(app);
        } catch (...) {
            Log(L"OnConnection: unexpected exception");
        }
        return S_OK;
    }
    STDMETHODIMP OnDisconnection(ext_DisconnectMode mode, SAFEARRAY**) override {
        try {
            LogV(L"OnDisconnection (mode %d)", (int)mode);
            if (connected_) {
                connected_ = false;
                g_mgr.Stop(mode != ext_dm_HostShutdown);  // Excel exiting: no need to re-show windows
            }
            if (g_ribbonUI) {
                IDispatch* r = g_ribbonUI;
                g_ribbonUI = nullptr;
                r->Release();
            }
        } catch (...) {
        }
        return S_OK;
    }
    STDMETHODIMP OnAddInsUpdate(SAFEARRAY**) override { return S_OK; }
    STDMETHODIMP OnStartupComplete(SAFEARRAY**) override {
        if (connected_) g_mgr.OnStartupComplete();
        return S_OK;
    }
    STDMETHODIMP OnBeginShutdown(SAFEARRAY**) override { return S_OK; }

    // IRibbonExtensibility
    STDMETHODIMP GetCustomUI(BSTR, BSTR* xml) override {
        if (!xml) return E_POINTER;
        *xml = SysAllocString(kRibbonXml);
        return *xml ? S_OK : E_OUTOFMEMORY;
    }

private:
    ~Connect() = default;
    LONG refs_ = 1;
    bool connected_ = false;
};

class Factory final : public IClassFactory {
public:
    STDMETHODIMP QueryInterface(REFIID riid, void** ppv) override {
        if (!ppv) return E_POINTER;
        if (IsEqualIID(riid, IID_IUnknown) || IsEqualIID(riid, IID_IClassFactory)) {
            *ppv = static_cast<IClassFactory*>(this);
            return S_OK;
        }
        *ppv = nullptr;
        return E_NOINTERFACE;
    }
    STDMETHODIMP_(ULONG) AddRef() override { return 2; }
    STDMETHODIMP_(ULONG) Release() override { return 1; }
    STDMETHODIMP CreateInstance(IUnknown* outer, REFIID riid, void** ppv) override {
        if (!ppv) return E_POINTER;
        *ppv = nullptr;
        if (outer) return CLASS_E_NOAGGREGATION;
        Connect* c = new (std::nothrow) Connect();
        if (!c) return E_OUTOFMEMORY;
        HRESULT hr = c->QueryInterface(riid, ppv);
        c->Release();
        return hr;
    }
    STDMETHODIMP LockServer(BOOL) override { return S_OK; }
};

Factory g_factory;

LONG SetStr(const std::wstring& sub, const wchar_t* name, const std::wstring& value) {
    HKEY k;
    LONG r = RegCreateKeyExW(HKEY_CURRENT_USER, sub.c_str(), 0, nullptr, 0, KEY_SET_VALUE, nullptr, &k, nullptr);
    if (r != ERROR_SUCCESS) return r;
    r = RegSetValueExW(k, name, 0, REG_SZ, reinterpret_cast<const BYTE*>(value.c_str()),
                       (DWORD)((value.size() + 1) * sizeof(wchar_t)));
    RegCloseKey(k);
    return r;
}

LONG SetDword(const std::wstring& sub, const wchar_t* name, DWORD value) {
    HKEY k;
    LONG r = RegCreateKeyExW(HKEY_CURRENT_USER, sub.c_str(), 0, nullptr, 0, KEY_SET_VALUE, nullptr, &k, nullptr);
    if (r != ERROR_SUCCESS) return r;
    r = RegSetValueExW(k, name, 0, REG_DWORD, reinterpret_cast<const BYTE*>(&value), sizeof(value));
    RegCloseKey(k);
    return r;
}

}  // namespace

void RibbonInvalidate() {
    if (g_ribbonUI) Disp(g_ribbonUI).Call(L"Invalidate");
}

extern "C" BOOL WINAPI DllMain(HINSTANCE inst, DWORD reason, LPVOID) {
    if (reason == DLL_PROCESS_ATTACH) {
        g_hInst = inst;
        DisableThreadLibraryCalls(inst);
    }
    return TRUE;
}

STDAPI DllGetClassObject(REFCLSID rclsid, REFIID riid, LPVOID* ppv) {
    if (!ppv) return E_POINTER;
    *ppv = nullptr;
    if (!IsEqualCLSID(rclsid, CLSID_WorkbookTabs)) return CLASS_E_CLASSNOTAVAILABLE;
    return g_factory.QueryInterface(riid, ppv);
}

// Never unload: Excel windows keep pointers to window procedures that live in this DLL.
STDAPI DllCanUnloadNow() { return S_FALSE; }

// Per-user registration (HKCU): no administrator rights needed. A 32-bit process writing
// Software\Classes\CLSID is redirected to the 32-bit registry view automatically, so running the
// matching regsvr32 for each DLL registers it for the matching Office bitness.
STDAPI DllRegisterServer() {
    wchar_t path[MAX_PATH];
    DWORD n = GetModuleFileNameW(g_hInst, path, MAX_PATH);
    if (!n || n >= MAX_PATH) return SELFREG_E_CLASS;
    const std::wstring clsid = L"Software\\Classes\\CLSID\\" WT_CLSID_STR;
    const std::wstring addin = L"Software\\Microsoft\\Office\\Excel\\Addins\\" WT_PROGID;
    LONG r = ERROR_SUCCESS;
    r |= SetStr(clsid, nullptr, WT_NAME);
    r |= SetStr(clsid + L"\\InprocServer32", nullptr, path);
    r |= SetStr(clsid + L"\\InprocServer32", L"ThreadingModel", L"Apartment");
    r |= SetStr(clsid + L"\\ProgID", nullptr, WT_PROGID);
    r |= SetStr(L"Software\\Classes\\" WT_PROGID, nullptr, WT_NAME);
    r |= SetStr(L"Software\\Classes\\" WT_PROGID L"\\CLSID", nullptr, WT_CLSID_STR);
    r |= SetStr(addin, L"FriendlyName", WT_NAME);
    r |= SetStr(addin, L"Description", L"Shows every open workbook as a tab above the grid.");
    r |= SetDword(addin, L"LoadBehavior", 3);
    return r == ERROR_SUCCESS ? S_OK : SELFREG_E_CLASS;
}

STDAPI DllUnregisterServer() {
    RegDeleteTreeW(HKEY_CURRENT_USER, L"Software\\Classes\\CLSID\\" WT_CLSID_STR);
    RegDeleteTreeW(HKEY_CURRENT_USER, L"Software\\Classes\\" WT_PROGID);
    RegDeleteTreeW(HKEY_CURRENT_USER, L"Software\\Microsoft\\Office\\Excel\\Addins\\" WT_PROGID);
    return S_OK;
}
