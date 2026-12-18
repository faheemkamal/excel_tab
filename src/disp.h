// Minimal late-bound IDispatch wrapper used to talk to the Excel object model by name.
#pragma once
#include "common.h"
#include <utility>

class Disp {
public:
    Disp() = default;
    explicit Disp(IDispatch* p, bool addRef = true) : p_(p) { if (p_ && addRef) p_->AddRef(); }
    Disp(const Disp& o) : p_(o.p_) { if (p_) p_->AddRef(); }
    Disp(Disp&& o) noexcept : p_(o.p_) { o.p_ = nullptr; }
    Disp& operator=(Disp o) { std::swap(p_, o.p_); return *this; }
    ~Disp() { if (p_) p_->Release(); }

    IDispatch* get() const { return p_; }
    explicit operator bool() const { return p_ != nullptr; }
    void reset() { if (p_) { IDispatch* t = p_; p_ = nullptr; t->Release(); } }

    // args are given in natural (left-to-right) order.
    HRESULT Invoke(const wchar_t* name, WORD flags, VARIANT* result, int argc = 0, const VARIANT* args = nullptr) const;
    HRESULT Get(const wchar_t* name, VARIANT* result) const { return Invoke(name, DISPATCH_PROPERTYGET, result); }
    HRESULT Call(const wchar_t* name, int argc = 0, const VARIANT* args = nullptr, VARIANT* result = nullptr) const {
        return Invoke(name, DISPATCH_METHOD, result, argc, args);
    }
    Disp GetObj(const wchar_t* name, HRESULT* phr = nullptr) const;
    Disp Item(long index, HRESULT* phr = nullptr) const;
    std::wstring GetStr(const wchar_t* name, HRESULT* phr = nullptr) const;
    long GetLong(const wchar_t* name, long def, HRESULT* phr = nullptr) const;
    bool GetBool(const wchar_t* name, bool def, HRESULT* phr = nullptr) const;
    HWND GetHwnd(const wchar_t* name, HRESULT* phr = nullptr) const;

private:
    IDispatch* p_ = nullptr;
};

Disp DispFromVariant(const VARIANT& v);
bool VariantToBool(const VARIANT& v, bool def);
std::wstring VariantToStr(const VARIANT& v);
