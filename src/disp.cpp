#include "disp.h"

HRESULT Disp::Invoke(const wchar_t* name, WORD flags, VARIANT* result, int argc, const VARIANT* args) const {
    if (!p_) return E_POINTER;
    if (argc < 0 || argc > 8) return E_INVALIDARG;
    DISPID id = DISPID_UNKNOWN;
    LPOLESTR names[1] = { const_cast<LPOLESTR>(name) };
    HRESULT hr = p_->GetIDsOfNames(IID_NULL, names, 1, LOCALE_USER_DEFAULT, &id);
    if (FAILED(hr)) {
        LogV(L"GetIDsOfNames(%ls) failed: 0x%08lX", name, (unsigned long)hr);
        return hr;
    }
    VARIANT rev[8];
    for (int i = 0; i < argc; ++i) rev[i] = args[argc - 1 - i];  // shallow copies; caller owns
    DISPPARAMS dp = {};
    dp.rgvarg = argc ? rev : nullptr;
    dp.cArgs = (UINT)argc;
    DISPID putId = DISPID_PROPERTYPUT;
    if (flags & (DISPATCH_PROPERTYPUT | DISPATCH_PROPERTYPUTREF)) {
        dp.rgdispidNamedArgs = &putId;
        dp.cNamedArgs = 1;
    }
    EXCEPINFO ei = {};
    UINT argErr = 0;
    VARIANT tmp;
    VariantInit(&tmp);
    hr = p_->Invoke(id, IID_NULL, LOCALE_USER_DEFAULT, flags, &dp, result ? result : &tmp, &ei, &argErr);
    if (hr == DISP_E_EXCEPTION) {
        if (ei.pfnDeferredFillIn) ei.pfnDeferredFillIn(&ei);
        HRESULT sc = ei.scode ? ei.scode : hr;
        LogV(L"%ls raised 0x%08lX: %ls", name, (unsigned long)sc, ei.bstrDescription ? ei.bstrDescription : L"");
        SysFreeString(ei.bstrSource);
        SysFreeString(ei.bstrDescription);
        SysFreeString(ei.bstrHelpFile);
        hr = sc;
    } else if (FAILED(hr)) {
        LogV(L"Invoke(%ls) failed: 0x%08lX", name, (unsigned long)hr);
    }
    VariantClear(&tmp);
    return hr;
}

Disp DispFromVariant(const VARIANT& v) {
    if (v.vt == VT_DISPATCH) return Disp(v.pdispVal);
    if (v.vt == (VT_DISPATCH | VT_BYREF) && v.ppdispVal) return Disp(*v.ppdispVal);
    if (v.vt == (VT_VARIANT | VT_BYREF) && v.pvarVal) return DispFromVariant(*v.pvarVal);
    IUnknown* unk = nullptr;
    if (v.vt == VT_UNKNOWN) unk = v.punkVal;
    else if (v.vt == (VT_UNKNOWN | VT_BYREF) && v.ppunkVal) unk = *v.ppunkVal;
    if (unk) {
        IDispatch* d = nullptr;
        if (SUCCEEDED(unk->QueryInterface(IID_IDispatch, reinterpret_cast<void**>(&d))) && d) return Disp(d, false);
    }
    return Disp();
}

bool VariantToBool(const VARIANT& v, bool def) {
    VARIANT t;
    VariantInit(&t);
    bool r = def;
    if (SUCCEEDED(VariantChangeType(&t, const_cast<VARIANT*>(&v), 0, VT_BOOL))) r = (t.boolVal != VARIANT_FALSE);
    VariantClear(&t);
    return r;
}

std::wstring VariantToStr(const VARIANT& v) {
    if (v.vt == VT_BSTR) return v.bstrVal ? std::wstring(v.bstrVal, SysStringLen(v.bstrVal)) : std::wstring();
    VARIANT t;
    VariantInit(&t);
    std::wstring s;
    if (SUCCEEDED(VariantChangeType(&t, const_cast<VARIANT*>(&v), 0, VT_BSTR)) && t.bstrVal)
        s.assign(t.bstrVal, SysStringLen(t.bstrVal));
    VariantClear(&t);
    return s;
}

Disp Disp::GetObj(const wchar_t* name, HRESULT* phr) const {
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = Get(name, &v);
    Disp d = SUCCEEDED(hr) ? DispFromVariant(v) : Disp();
    VariantClear(&v);
    if (SUCCEEDED(hr) && !d) hr = E_NOINTERFACE;
    if (phr) *phr = hr;
    return d;
}

Disp Disp::Item(long index, HRESULT* phr) const {
    VARIANT arg;
    VariantInit(&arg);
    arg.vt = VT_I4;
    arg.lVal = index;
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = Invoke(L"Item", DISPATCH_METHOD | DISPATCH_PROPERTYGET, &v, 1, &arg);
    Disp d = SUCCEEDED(hr) ? DispFromVariant(v) : Disp();
    VariantClear(&v);
    if (SUCCEEDED(hr) && !d) hr = E_NOINTERFACE;
    if (phr) *phr = hr;
    return d;
}

std::wstring Disp::GetStr(const wchar_t* name, HRESULT* phr) const {
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = Get(name, &v);
    std::wstring s;
    if (SUCCEEDED(hr)) s = VariantToStr(v);
    VariantClear(&v);
    if (phr) *phr = hr;
    return s;
}

long Disp::GetLong(const wchar_t* name, long def, HRESULT* phr) const {
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = Get(name, &v);
    long r = def;
    if (SUCCEEDED(hr)) {
        VARIANT t;
        VariantInit(&t);
        if (SUCCEEDED(VariantChangeType(&t, &v, 0, VT_I4))) r = t.lVal;
        else hr = DISP_E_TYPEMISMATCH;
        VariantClear(&t);
    }
    VariantClear(&v);
    if (phr) *phr = hr;
    return r;
}

bool Disp::GetBool(const wchar_t* name, bool def, HRESULT* phr) const {
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = Get(name, &v);
    bool r = def;
    if (SUCCEEDED(hr)) r = VariantToBool(v, def);
    VariantClear(&v);
    if (phr) *phr = hr;
    return r;
}

// Window handles are 32-bit significant even in 64-bit Windows; Excel returns them as Long
// (or LongPtr). Truncate to 32 bits and sign-extend, which is the documented HWND conversion.
HWND Disp::GetHwnd(const wchar_t* name, HRESULT* phr) const {
    VARIANT v;
    VariantInit(&v);
    HRESULT hr = Get(name, &v);
    HWND h = nullptr;
    if (SUCCEEDED(hr)) {
        VARIANT t;
        VariantInit(&t);
        if (SUCCEEDED(VariantChangeType(&t, &v, 0, VT_I8)))
            h = reinterpret_cast<HWND>(static_cast<LONG_PTR>(static_cast<LONG>(t.llVal & 0xFFFFFFFF)));
        else
            hr = DISP_E_TYPEMISMATCH;
        VariantClear(&t);
    }
    VariantClear(&v);
    if (phr) *phr = hr;
    return h;
}
