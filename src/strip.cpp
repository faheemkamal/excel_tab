// The tab strip window: painting, hit-testing, mouse input, menus and tooltips.
#include "manager.h"
#include <algorithm>
#include <cstddef>
#include <cstdlib>
#include <new>

namespace {

const wchar_t kStripClass[] = L"WorkbookTabsStrip";
#ifndef WM_DPICHANGED_AFTERPARENT
#define WM_DPICHANGED_AFTERPARENT 0x02E3
#endif
#ifndef WM_MOUSEHWHEEL
#define WM_MOUSEHWHEEL 0x020E
#endif
// TOOLINFOW without lpReserved: accepted by every common-controls version.
const UINT kToolInfoSize = (UINT)(offsetof(TOOLINFOW, lParam) + sizeof(LPARAM));

enum Part { PART_NONE = 0, PART_TAB, PART_CLOSE, PART_DROPDOWN };

struct Palette {
    COLORREF bg, border, activeBg, hoverBg, text, textInactive, accent, closeHover, dirty, sep, ddHover;
};
const Palette kLight = { RGB(243, 243, 243), RGB(210, 210, 210), RGB(255, 255, 255), RGB(228, 228, 228),
                         RGB(32, 32, 32),    RGB(84, 84, 84),    RGB(16, 124, 65),   RGB(204, 204, 204),
                         RGB(16, 124, 65),   RGB(196, 196, 196), RGB(222, 222, 222) };
const Palette kDark = { RGB(41, 41, 41),   RGB(72, 72, 72),    RGB(28, 28, 28),    RGB(58, 58, 58),
                        RGB(242, 242, 242), RGB(192, 192, 192), RGB(91, 186, 128),  RGB(86, 86, 86),
                        RGB(91, 186, 128),  RGB(84, 84, 84),    RGB(64, 64, 64) };

struct Metrics {
    int top, left, padX, closeSz, closeMargin, minW, maxW, ddW, sepInset, accentH, textGap, scrollStep;
};
Metrics GetMetrics(UINT dpi) {
    if (!dpi) dpi = 96;
    Metrics m;
    m.top = Scale(5, dpi);
    m.left = Scale(4, dpi);
    m.padX = Scale(10, dpi);
    m.closeSz = Scale(16, dpi);
    m.closeMargin = Scale(6, dpi);
    m.minW = Scale(96, dpi);
    m.maxW = Scale(240, dpi);
    m.ddW = Scale(28, dpi);
    m.sepInset = Scale(7, dpi);
    m.accentH = std::max(2, Scale(2, dpi));
    m.textGap = Scale(4, dpi);
    m.scrollStep = Scale(80, dpi);
    return m;
}

struct StripState {
    HWND hwnd = nullptr;
    HWND frame = nullptr;
    HWND tip = nullptr;
    int busy = 0;
    bool destroyed = false;
    bool needLayout = true;
    bool ensureActive = true;
    UINT fontDpi = 0;
    HFONT font = nullptr, fontActive = nullptr, glyph = nullptr;
    bool glyphMdl2 = false;
    std::vector<HWND> order;   // tab -> Excel window, as laid out
    std::vector<RECT> rects;   // tab rectangles in content coordinates (not scrolled)
    int viewLeft = 0, viewRight = 0;
    int scrollX = 0, maxScroll = 0;
    bool overflow = false;
    RECT dd = {};              // overflow ("all tabs") button
    int hover = -1, hoverPart = PART_NONE;
    bool tracking = false;
    int pressIdx = -1, pressPart = PART_NONE;
    POINT pressPt = {};
    bool dragging = false;
    int dropIdx = -1;
    int midIdx = -1;
    int tipTools = 0;
    std::wstring tipText;
};

void FreeFonts(StripState* s) {
    if (s->font) DeleteObject(s->font);
    if (s->fontActive) DeleteObject(s->fontActive);
    if (s->glyph) DeleteObject(s->glyph);
    s->font = s->fontActive = s->glyph = nullptr;
    s->fontDpi = 0;
}

// Keeps the state alive while the window procedure is on the stack (menus run nested loops in
// which Excel may destroy the window).
struct Busy {
    StripState* s;
    explicit Busy(StripState* st) : s(st) { ++s->busy; }
    ~Busy() {
        if (--s->busy == 0 && s->destroyed) {
            FreeFonts(s);
            delete s;
        }
    }
};

bool FaceIs(HWND hwnd, HFONT f, const wchar_t* face) {
    HDC dc = GetDC(hwnd);
    if (!dc) return false;
    HGDIOBJ old = SelectObject(dc, f);
    wchar_t got[LF_FACESIZE] = L"";
    GetTextFaceW(dc, LF_FACESIZE, got);
    SelectObject(dc, old);
    ReleaseDC(hwnd, dc);
    return lstrcmpiW(got, face) == 0;
}

void EnsureFonts(StripState* s, UINT dpi) {
    if (s->font && s->fontDpi == dpi) return;
    FreeFonts(s);
    LOGFONTW lf = {};
    lf.lfHeight = -MulDiv(9, (int)dpi, 72);
    lf.lfWeight = FW_NORMAL;
    lf.lfCharSet = DEFAULT_CHARSET;
    lf.lfQuality = CLEARTYPE_QUALITY;
    lstrcpynW(lf.lfFaceName, L"Segoe UI", LF_FACESIZE);
    s->font = CreateFontIndirectW(&lf);
    lf.lfWeight = FW_SEMIBOLD;
    s->fontActive = CreateFontIndirectW(&lf);
    LOGFONTW gf = {};
    gf.lfHeight = -MulDiv(10, (int)dpi, 96);
    gf.lfCharSet = DEFAULT_CHARSET;
    gf.lfQuality = CLEARTYPE_QUALITY;
    lstrcpynW(gf.lfFaceName, L"Segoe MDL2 Assets", LF_FACESIZE);
    s->glyph = CreateFontIndirectW(&gf);
    s->glyphMdl2 = s->glyph && FaceIs(s->hwnd, s->glyph, L"Segoe MDL2 Assets");
    if (!s->glyphMdl2 && s->glyph) {  // no icon font (pre-Windows 10): icons are drawn with lines
        DeleteObject(s->glyph);
        s->glyph = nullptr;
    }
    s->fontDpi = dpi;
}

// The tabs of this window (its tab group), in display order.
std::vector<HWND> CurrentTabs(const StripState* s) {
    std::vector<HWND> list;
    g_mgr.StripTabs(s->frame, list);
    return list;
}

bool OrderMismatch(const StripState* s) {
    return CurrentTabs(s) != s->order;
}

RECT TabRect(const StripState* s, int i) {
    RECT r = s->rects[i];
    OffsetRect(&r, -s->scrollX, 0);
    return r;
}

RECT CloseRect(const Metrics& m, const RECT& tab) {
    int cy = (tab.top + tab.bottom) / 2;
    RECT r = { tab.right - m.closeMargin - m.closeSz, cy - m.closeSz / 2, tab.right - m.closeMargin, 0 };
    r.bottom = r.top + m.closeSz;
    return r;
}

void UpdateTooltips(StripState* s) {
    if (!s->tip) return;
    for (int i = 0; i < s->tipTools; ++i) {
        TOOLINFOW ti = {};
        ti.cbSize = kToolInfoSize;
        ti.hwnd = s->hwnd;
        ti.uId = (UINT_PTR)i;
        SendMessageW(s->tip, TTM_DELTOOLW, 0, reinterpret_cast<LPARAM>(&ti));
    }
    s->tipTools = 0;
    for (int i = 0; i < (int)s->rects.size(); ++i) {
        TOOLINFOW ti = {};
        ti.cbSize = kToolInfoSize;
        ti.uFlags = TTF_SUBCLASS;
        ti.hwnd = s->hwnd;
        ti.uId = (UINT_PTR)i;
        ti.rect = TabRect(s, i);
        ti.rect.left = std::max<LONG>(ti.rect.left, s->viewLeft);
        ti.rect.right = std::min<LONG>(ti.rect.right, s->viewRight);
        if (ti.rect.right <= ti.rect.left) SetRectEmpty(&ti.rect);
        ti.lpszText = LPSTR_TEXTCALLBACKW;
        SendMessageW(s->tip, TTM_ADDTOOLW, 0, reinterpret_cast<LPARAM>(&ti));
        ++s->tipTools;
    }
}

void Layout(StripState* s) {
    s->needLayout = false;
    std::vector<HWND> list = CurrentTabs(s);
    UINT dpi = DpiForWindow(s->hwnd);
    EnsureFonts(s, dpi);
    Metrics m = GetMetrics(dpi);
    RECT rc;
    GetClientRect(s->hwnd, &rc);
    int n = (int)list.size();
    if (list != s->order) s->ensureActive = true;
    s->order = list;
    s->rects.assign(n, RECT{});
    std::vector<int> want(n);
    HDC dc = GetDC(s->hwnd);
    for (int i = 0; i < n; ++i) {
        const TabInfo* t = g_mgr.Find(list[i]);
        std::wstring caption = t ? t->caption : std::wstring();
        HGDIOBJ old = SelectObject(dc, list[i] == s->frame ? s->fontActive : s->font);
        SIZE sz = {};
        GetTextExtentPoint32W(dc, caption.c_str(), (int)caption.size(), &sz);
        SelectObject(dc, old);
        int w = m.padX + sz.cx + m.textGap + m.closeSz + m.closeMargin;
        want[i] = std::max(m.minW, std::min(m.maxW, w));
    }
    ReleaseDC(s->hwnd, dc);

    s->viewLeft = m.left;
    s->viewRight = std::max<int>(m.left, rc.right - m.left);
    int avail = s->viewRight - s->viewLeft;
    int total = 0;
    for (int w : want) total += w;
    s->overflow = false;
    if (n > 0 && total > avail) {
        auto sumCap = [&](int cap) {
            int t = 0;
            for (int w : want) t += std::min(w, cap);
            return t;
        };
        int cap = m.minW;
        if (sumCap(m.minW) > avail) {
            s->overflow = true;
            s->viewRight = std::max(s->viewLeft, s->viewRight - m.ddW);
        } else {
            int lo = m.minW, hi = m.maxW;
            while (lo < hi) {
                int mid = (lo + hi + 1) / 2;
                if (sumCap(mid) <= avail) lo = mid;
                else hi = mid - 1;
            }
            cap = lo;
        }
        for (int& w : want) w = std::min(w, cap);
    }
    int x = s->viewLeft;
    for (int i = 0; i < n; ++i) {
        s->rects[i] = { x, m.top, x + want[i], rc.bottom };
        x += want[i];
    }
    s->maxScroll = std::max(0, x - s->viewRight);
    if (!s->overflow) s->scrollX = 0;
    if (s->ensureActive) {
        for (int i = 0; i < n; ++i) {
            if (s->order[i] != s->frame) continue;
            if (s->rects[i].left - s->scrollX < s->viewLeft) s->scrollX = s->rects[i].left - s->viewLeft;
            if (s->rects[i].right - s->scrollX > s->viewRight) s->scrollX = s->rects[i].right - s->viewRight;
        }
        s->ensureActive = false;
    }
    s->scrollX = std::max(0, std::min(s->scrollX, s->maxScroll));
    if (s->overflow) s->dd = { rc.right - m.left - m.ddW, m.top, rc.right - m.left, rc.bottom - 1 };
    else SetRectEmpty(&s->dd);
    UpdateTooltips(s);
}

void EnsureLayout(StripState* s) {
    if (s->needLayout || OrderMismatch(s) || s->fontDpi != DpiForWindow(s->hwnd)) Layout(s);
}

struct Hit {
    int part = PART_NONE;
    int idx = -1;
};

Hit HitTest(StripState* s, POINT pt) {
    Hit h;
    RECT rc;
    GetClientRect(s->hwnd, &rc);
    if (!PtInRect(&rc, pt)) return h;
    if (s->overflow && PtInRect(&s->dd, pt)) {
        h.part = PART_DROPDOWN;
        return h;
    }
    if (pt.x < s->viewLeft || pt.x >= s->viewRight) return h;
    Metrics m = GetMetrics(s->fontDpi);
    for (int i = 0; i < (int)s->rects.size(); ++i) {
        RECT r = TabRect(s, i);
        if (pt.x >= r.left && pt.x < r.right && pt.y >= r.top && pt.y < r.bottom) {
            h.idx = i;
            h.part = PART_TAB;
            if (g_settings.showClose) {
                RECT c = CloseRect(m, r);
                InflateRect(&c, 1, 1);
                if (PtInRect(&c, pt)) h.part = PART_CLOSE;
            }
            return h;
        }
    }
    return h;
}

void Fill(HDC dc, const RECT& r, COLORREF c) {
    SetDCBrushColor(dc, c);
    FillRect(dc, &r, static_cast<HBRUSH>(GetStockObject(DC_BRUSH)));
}

void FillRound(HDC dc, const RECT& r, COLORREF c, int radius) {
    HGDIOBJ ob = SelectObject(dc, GetStockObject(DC_BRUSH));
    HGDIOBJ op = SelectObject(dc, GetStockObject(DC_PEN));
    SetDCBrushColor(dc, c);
    SetDCPenColor(dc, c);
    RoundRect(dc, r.left, r.top, r.right, r.bottom, radius, radius);
    SelectObject(dc, ob);
    SelectObject(dc, op);
}

void DrawGlyph(HDC dc, const RECT& r, const wchar_t* text, COLORREF color, HFONT font) {
    HGDIOBJ old = SelectObject(dc, font);
    SetTextColor(dc, color);
    RECT t = r;
    DrawTextW(dc, text, -1, &t, DT_SINGLELINE | DT_CENTER | DT_VCENTER | DT_NOPREFIX);
    SelectObject(dc, old);
}

// Close icon: the "ChromeClose" glyph of Segoe MDL2 Assets, or two diagonal lines without it.
void DrawCloseIcon(const StripState* s, HDC dc, const RECT& r, COLORREF color) {
    if (s->glyphMdl2) {
        DrawGlyph(dc, r, L"\xE8BB", color, s->glyph);
        return;
    }
    int h = Scale(4, s->fontDpi);
    int cx = (r.left + r.right) / 2, cy = (r.top + r.bottom) / 2;
    HPEN pen = CreatePen(PS_SOLID, std::max(1, Scale(1, s->fontDpi)), color);
    HGDIOBJ op = SelectObject(dc, pen);
    MoveToEx(dc, cx - h, cy - h, nullptr);
    LineTo(dc, cx + h + 1, cy + h + 1);
    MoveToEx(dc, cx + h, cy - h, nullptr);
    LineTo(dc, cx - h - 1, cy + h + 1);
    SelectObject(dc, op);
    DeleteObject(pen);
}

// "All tabs" button icon: the "ChevronDown" glyph, or a drawn chevron.
void DrawChevronIcon(const StripState* s, HDC dc, const RECT& r, COLORREF color) {
    if (s->glyphMdl2) {
        DrawGlyph(dc, r, L"\xE70D", color, s->glyph);
        return;
    }
    int w = Scale(4, s->fontDpi);
    int cx = (r.left + r.right) / 2, cy = (r.top + r.bottom) / 2;
    HPEN pen = CreatePen(PS_SOLID, std::max(1, Scale(1, s->fontDpi)), color);
    HGDIOBJ op = SelectObject(dc, pen);
    POINT pts[3] = { { cx - w, cy - w / 2 }, { cx, cy + w / 2 }, { cx + w + 1, cy - w / 2 - 1 } };
    Polyline(dc, pts, 3);
    SelectObject(dc, op);
    DeleteObject(pen);
}

void Paint(StripState* s, HDC hdc) {
    EnsureLayout(s);
    const Palette& p = g_mgr.Dark() ? kDark : kLight;
    Metrics m = GetMetrics(s->fontDpi);
    RECT rc;
    GetClientRect(s->hwnd, &rc);
    int w = rc.right, h = rc.bottom;
    if (w <= 0 || h <= 0) return;
    HDC mem = CreateCompatibleDC(hdc);
    HBITMAP bmp = CreateCompatibleBitmap(hdc, w, h);
    if (!mem || !bmp) {
        if (bmp) DeleteObject(bmp);
        if (mem) DeleteDC(mem);
        return;
    }
    HGDIOBJ oldBmp = SelectObject(mem, bmp);
    HGDIOBJ oldFont = SelectObject(mem, s->font);
    SetBkMode(mem, TRANSPARENT);

    Fill(mem, rc, p.bg);
    Fill(mem, RECT{ 0, h - 1, w, h }, p.border);  // baseline under inactive tabs

    HRGN clip = CreateRectRgn(s->viewLeft, 0, s->viewRight, h);
    SelectClipRgn(mem, clip);
    int n = (int)std::min(s->order.size(), s->rects.size());
    for (int i = 0; i < n; ++i) {
        RECT r = TabRect(s, i);
        if (r.right <= s->viewLeft || r.left >= s->viewRight) continue;
        const TabInfo* tp = g_mgr.Find(s->order[i]);
        if (!tp) continue;
        const TabInfo& t = *tp;
        bool active = t.hwnd == s->frame;
        bool hover = i == s->hover && !s->dragging;
        if (active) {
            Fill(mem, r, p.activeBg);
            Fill(mem, RECT{ r.left, r.top, r.left + 1, r.bottom }, p.border);
            Fill(mem, RECT{ r.right - 1, r.top, r.right, r.bottom }, p.border);
            Fill(mem, RECT{ r.left, r.top, r.right, r.top + m.accentH }, p.accent);
        } else {
            if (hover) Fill(mem, RECT{ r.left, r.top, r.right, r.bottom - 1 }, p.hoverBg);
            bool nextSpecial = i + 1 < n && (s->order[i + 1] == s->frame || i + 1 == s->hover);
            if (!hover && !nextSpecial)
                Fill(mem, RECT{ r.right - 1, r.top + m.sepInset, r.right, r.bottom - m.sepInset + 1 }, p.sep);
        }
        RECT c = CloseRect(m, r);
        if (g_settings.showClose && (active || hover)) {
            if (i == s->hover && s->hoverPart == PART_CLOSE) FillRound(mem, c, p.closeHover, Scale(4, s->fontDpi));
            DrawCloseIcon(s, mem, c, active ? p.text : p.textInactive);
        } else if (!t.saved) {
            DrawGlyph(mem, c, L"\x25CF", p.dirty, s->font);
        }
        RECT tr = { r.left + m.padX, r.top + (active ? m.accentH / 2 : 0), c.left - m.textGap, r.bottom };
        SelectObject(mem, active ? s->fontActive : s->font);
        SetTextColor(mem, active ? p.text : p.textInactive);
        DrawTextW(mem, t.caption.c_str(), (int)t.caption.size(), &tr,
                  DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_END_ELLIPSIS | DT_NOPREFIX);
    }
    if (s->dragging && s->dropIdx >= 0 && n > 0) {
        int x = (s->dropIdx < n ? s->rects[s->dropIdx].left : s->rects[n - 1].right) - s->scrollX;
        Fill(mem, RECT{ x - 1, m.top, x + 1, h }, p.accent);
    }
    SelectClipRgn(mem, nullptr);
    DeleteObject(clip);

    if (s->overflow) {
        if (s->hoverPart == PART_DROPDOWN) FillRound(mem, s->dd, p.ddHover, Scale(4, s->fontDpi));
        DrawChevronIcon(s, mem, s->dd, p.text);
    }

    BitBlt(hdc, 0, 0, w, h, mem, 0, 0, SRCCOPY);
    SelectObject(mem, oldFont);
    SelectObject(mem, oldBmp);
    DeleteObject(bmp);
    DeleteDC(mem);
}

std::wstring EscapeAmp(const std::wstring& s) {
    std::wstring r;
    for (wchar_t c : s) {
        r += c;
        if (c == L'&') r += L'&';
    }
    return r;
}

void ShowTabList(StripState* s) {
    HMENU menu = CreatePopupMenu();
    if (!menu) return;
    std::vector<HWND> targets = s->order;
    for (size_t i = 0; i < targets.size(); ++i) {
        const TabInfo* t = g_mgr.Find(targets[i]);
        if (!t) continue;
        std::wstring label = EscapeAmp(t->caption);
        if (!t->saved) label += L"  \x25CF";
        AppendMenuW(menu, MF_STRING | (targets[i] == s->frame ? MF_CHECKED : 0), 1000 + i, label.c_str());
    }
    RECT r = s->dd;
    MapWindowPoints(s->hwnd, HWND_DESKTOP, reinterpret_cast<POINT*>(&r), 2);
    HWND hwnd = s->hwnd, frame = s->frame;
    int cmd = (int)TrackPopupMenuEx(menu, TPM_RETURNCMD | TPM_RIGHTALIGN | TPM_TOPALIGN | TPM_NONOTIFY, r.right,
                                    r.bottom, hwnd, nullptr);
    DestroyMenu(menu);
    if (cmd >= 1000 && cmd - 1000 < (int)targets.size()) g_mgr.PostCmd(CMD_ACTIVATE, targets[cmd - 1000], frame);
}

void ShowContextMenu(StripState* s, POINT screen, int idx) {
    HWND target = (idx >= 0 && idx < (int)s->order.size()) ? s->order[idx] : nullptr;
    const TabInfo* t = target ? g_mgr.Find(target) : nullptr;
    if (!t) target = nullptr;
    int n = (int)s->order.size();  // the tabs of this window
    int pos = target ? idx : -1;
    std::vector<Manager::GroupLabel> others;  // the other windows (tab groups)
    g_mgr.OtherGroups(s->frame, others);
    HMENU menu = CreatePopupMenu();
    HMENU opt = CreatePopupMenu();
    HMENU theme = CreatePopupMenu();
    HMENU moveTo = CreatePopupMenu();
    if (!menu || !opt || !theme || !moveTo) {
        if (menu) DestroyMenu(menu);
        if (opt) DestroyMenu(opt);
        if (theme) DestroyMenu(theme);
        if (moveTo) DestroyMenu(moveTo);
        return;
    }
    bool moveToUsed = false;
    if (t) {
        bool hasFile = !t->path.empty();
        bool isUrl = _wcsnicmp(t->fullName.c_str(), L"http", 4) == 0;
        AppendMenuW(menu, MF_STRING, CMD_CLOSE, L"&Close");
        AppendMenuW(menu, MF_STRING | (n > 1 ? 0 : MF_GRAYED), CMD_CLOSE_OTHERS, L"Close &Other Tabs");
        AppendMenuW(menu, MF_STRING | (pos >= 0 && pos < n - 1 ? 0 : MF_GRAYED), CMD_CLOSE_RIGHT,
                    L"Close Tabs to the &Right");
        AppendMenuW(menu, MF_STRING, CMD_CLOSE_ALL, L"Close &All");
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(menu, MF_STRING | (t->readOnly ? MF_GRAYED : 0), CMD_SAVE, L"&Save");
        AppendMenuW(menu, MF_STRING, CMD_SAVE_ALL, L"Sa&ve All");
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(menu, MF_STRING | (hasFile ? 0 : MF_GRAYED), CMD_COPY_PATH, L"Copy Full &Path");
        AppendMenuW(menu, MF_STRING | (hasFile && !isUrl ? 0 : MF_GRAYED), CMD_OPEN_FOLDER,
                    L"Open Containing &Folder");
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(menu, MF_STRING, CMD_NEW, L"&New Workbook");
    } else {
        AppendMenuW(menu, MF_STRING, CMD_NEW, L"&New Workbook");
        AppendMenuW(menu, MF_STRING, CMD_SAVE_ALL, L"Sa&ve All");
        AppendMenuW(menu, MF_STRING | (n ? 0 : MF_GRAYED), CMD_CLOSE_ALL, L"Close &All");
    }
    if (g_mgr.Grouping()) {  // tab groups: each group is its own window
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        if (t) {
            AppendMenuW(menu, MF_STRING | (n > 1 ? 0 : MF_GRAYED), CMD_GROUP_NEW, L"Move to New &Window");
            for (size_t k = 0; k < others.size(); ++k)
                AppendMenuW(moveTo, MF_STRING, 2000 + k, EscapeAmp(others[k].label).c_str());
            AppendMenuW(menu, MF_POPUP | (others.empty() ? MF_GRAYED : 0), reinterpret_cast<UINT_PTR>(moveTo),
                        L"&Move to Window");
            moveToUsed = true;
        }
        AppendMenuW(menu, MF_STRING | (others.empty() ? MF_GRAYED : 0), CMD_GROUP_MERGE,
                    L"Mer&ge All Windows Into This One");
    }
    if (!moveToUsed) DestroyMenu(moveTo);
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(menu, MF_STRING, CMD_RESTORE_RIBBON, L"Restore &Ribbon in This Window");
    AppendMenuW(opt, MF_STRING | (g_settings.alignWindows ? MF_CHECKED : 0), CMD_OPT_ALIGN,
                L"&Single-window mode (one Excel window per tab group)");
    AppendMenuW(opt, MF_STRING | (g_settings.showClose ? MF_CHECKED : 0), CMD_OPT_CLOSEBTN,
                L"Show &close buttons on tabs");
    AppendMenuW(opt, MF_STRING | (g_settings.dblClickNew ? MF_CHECKED : 0), CMD_OPT_DBLCLICK,
                L"&Double-click empty space for a new workbook");
    AppendMenuW(theme, MF_STRING | (g_settings.theme == THEME_AUTO ? MF_CHECKED : 0), CMD_OPT_THEME_AUTO,
                L"&Automatic (follow Office theme)");
    AppendMenuW(theme, MF_STRING | (g_settings.theme == THEME_LIGHT ? MF_CHECKED : 0), CMD_OPT_THEME_LIGHT, L"&Light");
    AppendMenuW(theme, MF_STRING | (g_settings.theme == THEME_DARK ? MF_CHECKED : 0), CMD_OPT_THEME_DARK, L"&Dark");
    AppendMenuW(opt, MF_POPUP, reinterpret_cast<UINT_PTR>(theme), L"Co&lors");
    AppendMenuW(opt, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(opt, MF_STRING, CMD_HIDE_TABS, L"&Hide tabs (turn back on: View tab > Show Workbook Tabs)");
    AppendMenuW(opt, MF_STRING, CMD_ABOUT, L"&About Workbook Tabs...");
    AppendMenuW(menu, MF_POPUP, reinterpret_cast<UINT_PTR>(opt), L"O&ptions");
    HWND hwnd = s->hwnd, frame = s->frame;
    int cmd = (int)TrackPopupMenuEx(menu, TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_NONOTIFY, screen.x, screen.y, hwnd,
                                    nullptr);
    DestroyMenu(menu);  // also destroys the sub-menus
    if (cmd >= 2000 && cmd - 2000 < (int)others.size())
        g_mgr.PostCmd(CMD_GROUP_MOVE, target, frame, others[cmd - 2000].id);
    else if (cmd > 0 && cmd < 1000)
        g_mgr.PostCmd(cmd, target, frame);
}

void ResetPress(StripState* s) {
    s->pressIdx = -1;
    s->pressPart = PART_NONE;
    s->dragging = false;
    s->dropIdx = -1;
}

bool HandleMessage(StripState* s, UINT msg, WPARAM wp, LPARAM lp, LRESULT* res) {
    HWND hwnd = s->hwnd;
    *res = 0;
    switch (msg) {
    case WM_CREATE:
        s->tip = CreateWindowExW(WS_EX_TOPMOST | WS_EX_TOOLWINDOW, TOOLTIPS_CLASSW, nullptr,
                                 WS_POPUP | TTS_NOPREFIX | TTS_ALWAYSTIP, CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT,
                                 CW_USEDEFAULT, hwnd, nullptr, g_hInst, nullptr);
        if (s->tip) SendMessageW(s->tip, TTM_SETMAXTIPWIDTH, 0, Scale(520, DpiForWindow(hwnd)));
        return true;
    case WM_ERASEBKGND:
        *res = 1;
        return true;
    case WM_SIZE:
        s->needLayout = true;
        s->ensureActive = true;
        InvalidateRect(hwnd, nullptr, FALSE);
        return true;
    case WM_DPICHANGED_AFTERPARENT:
        s->needLayout = true;
        InvalidateRect(hwnd, nullptr, FALSE);
        return true;
    case WM_PAINT: {
        PAINTSTRUCT ps;
        HDC dc = BeginPaint(hwnd, &ps);
        if (dc) Paint(s, dc);
        EndPaint(hwnd, &ps);
        return true;
    }
    case WM_MOUSEMOVE: {
        POINT pt = { GET_X_LPARAM(lp), GET_Y_LPARAM(lp) };
        if (!s->tracking) {
            TRACKMOUSEEVENT tme = { sizeof(tme), TME_LEAVE, hwnd, 0 };
            if (TrackMouseEvent(&tme)) s->tracking = true;
        }
        EnsureLayout(s);
        if (s->pressPart == PART_TAB && GetCapture() == hwnd) {
            if (!s->dragging && std::abs(pt.x - s->pressPt.x) > GetSystemMetrics(SM_CXDRAG) && s->order.size() > 1)
                s->dragging = true;
            if (s->dragging) {
                int n = (int)s->rects.size(), drop = n;
                for (int i = 0; i < n; ++i) {
                    RECT r = TabRect(s, i);
                    if (pt.x < (r.left + r.right) / 2) { drop = i; break; }
                }
                if (drop != s->dropIdx) {
                    s->dropIdx = drop;
                    InvalidateRect(hwnd, nullptr, FALSE);
                }
                return true;
            }
        }
        Hit h = HitTest(s, pt);
        if (h.idx != s->hover || h.part != s->hoverPart) {
            s->hover = h.idx;
            s->hoverPart = h.part;
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        return true;
    }
    case WM_MOUSELEAVE:
        s->tracking = false;
        if (s->hover != -1 || s->hoverPart != PART_NONE) {
            s->hover = -1;
            s->hoverPart = PART_NONE;
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        return true;
    case WM_LBUTTONDOWN:
    case WM_LBUTTONDBLCLK: {
        POINT pt = { GET_X_LPARAM(lp), GET_Y_LPARAM(lp) };
        EnsureLayout(s);
        Hit h = HitTest(s, pt);
        if (msg == WM_LBUTTONDBLCLK && h.part == PART_NONE) {
            if (g_settings.dblClickNew) g_mgr.PostCmd(CMD_NEW, nullptr, s->frame);
            return true;
        }
        if (h.part == PART_DROPDOWN) {
            ShowTabList(s);
            return true;
        }
        if (h.part == PART_TAB || h.part == PART_CLOSE) {
            s->pressIdx = h.idx;
            s->pressPart = h.part;
            s->pressPt = pt;
            s->dragging = false;
            s->dropIdx = -1;
            SetCapture(hwnd);
        }
        return true;
    }
    case WM_LBUTTONUP: {
        POINT pt = { GET_X_LPARAM(lp), GET_Y_LPARAM(lp) };
        int pressIdx = s->pressIdx, pressPart = s->pressPart, dropIdx = s->dropIdx;
        bool dragging = s->dragging;
        ResetPress(s);
        if (GetCapture() == hwnd) ReleaseCapture();
        if (pressIdx >= 0 && pressIdx < (int)s->order.size()) {
            HWND target = s->order[pressIdx];
            Hit h = HitTest(s, pt);
            if (dragging) {
                // Drop before the tab at dropIdx (or at the end of this window's tabs).
                if (dropIdx >= 0 && dropIdx != pressIdx && dropIdx != pressIdx + 1) {
                    HWND before = dropIdx < (int)s->order.size() ? s->order[dropIdx] : nullptr;
                    g_mgr.MoveTabBefore(target, before);
                }
            } else if (pressPart == PART_CLOSE && h.part == PART_CLOSE && h.idx == pressIdx) {
                g_mgr.PostCmd(CMD_CLOSE, target, s->frame);
            } else if (pressPart == PART_TAB && h.idx == pressIdx && target != s->frame) {
                g_mgr.PostCmd(CMD_ACTIVATE, target, s->frame);
            }
        }
        InvalidateRect(hwnd, nullptr, FALSE);
        return true;
    }
    case WM_CAPTURECHANGED:
        if (reinterpret_cast<HWND>(lp) != hwnd && s->pressPart != PART_NONE) {
            ResetPress(s);
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        return true;
    case WM_MBUTTONDOWN: {
        POINT pt = { GET_X_LPARAM(lp), GET_Y_LPARAM(lp) };
        EnsureLayout(s);
        Hit h = HitTest(s, pt);
        s->midIdx = (h.part == PART_TAB || h.part == PART_CLOSE) ? h.idx : -1;
        return true;
    }
    case WM_MBUTTONUP: {
        POINT pt = { GET_X_LPARAM(lp), GET_Y_LPARAM(lp) };
        Hit h = HitTest(s, pt);
        if (s->midIdx >= 0 && h.idx == s->midIdx && h.idx < (int)s->order.size())
            g_mgr.PostCmd(CMD_CLOSE, s->order[h.idx], s->frame);
        s->midIdx = -1;
        return true;
    }
    case WM_CONTEXTMENU: {
        POINT screen = { GET_X_LPARAM(lp), GET_Y_LPARAM(lp) };
        EnsureLayout(s);
        int idx = -1;
        if (screen.x == -1 && screen.y == -1) {
            for (int i = 0; i < (int)s->order.size(); ++i)
                if (s->order[i] == s->frame) idx = i;
            RECT r = idx >= 0 ? TabRect(s, idx) : RECT{ 0, 0, 0, 0 };
            screen = { r.left, r.bottom };
            ClientToScreen(hwnd, &screen);
        } else {
            POINT pt = screen;
            ScreenToClient(hwnd, &pt);
            idx = HitTest(s, pt).idx;
        }
        ShowContextMenu(s, screen, idx);
        return true;
    }
    case WM_MOUSEWHEEL:
    case WM_MOUSEHWHEEL:
        if (s->overflow) {
            int delta = GET_WHEEL_DELTA_WPARAM(wp);
            if (msg == WM_MOUSEWHEEL) delta = -delta;
            Metrics m = GetMetrics(s->fontDpi);
            s->scrollX = std::max(0, std::min(s->maxScroll, s->scrollX + (delta > 0 ? m.scrollStep : -m.scrollStep)));
            UpdateTooltips(s);
            InvalidateRect(hwnd, nullptr, FALSE);
        }
        return true;
    case WM_NOTIFY: {
        NMHDR* nh = reinterpret_cast<NMHDR*>(lp);
        if (nh && nh->hwndFrom == s->tip && nh->code == TTN_GETDISPINFOW) {
            NMTTDISPINFOW* di = reinterpret_cast<NMTTDISPINFOW*>(lp);
            int i = (int)nh->idFrom;
            s->tipText.clear();
            const TabInfo* t = (i >= 0 && i < (int)s->order.size()) ? g_mgr.Find(s->order[i]) : nullptr;
            if (t) {
                s->tipText = t->caption;
                if (!t->fullName.empty() && t->fullName != t->caption) s->tipText += L"\n" + t->fullName;
                if (!t->saved) s->tipText += L"\nUnsaved changes";
                if (t->readOnly) s->tipText += L"\nRead-only";
            }
            di->lpszText = const_cast<wchar_t*>(s->tipText.c_str());
            di->hinst = nullptr;
            return true;
        }
        return false;
    }
    // ---- test hooks (used by the automated test harness) ----
    case WM_WT_TEST_COUNT:
        EnsureLayout(s);
        *res = (LRESULT)s->order.size();
        return true;
    case WM_WT_TEST_TABRECT: {
        EnsureLayout(s);
        int i = (int)wp;
        if (i < 0 || i >= (int)s->rects.size() || !lp) return true;
        *reinterpret_cast<RECT*>(lp) = TabRect(s, i);
        *res = 1;
        return true;
    }
    case WM_WT_TEST_CAPTION: {
        EnsureLayout(s);
        int i = (int)wp;
        const TabInfo* t = (i >= 0 && i < (int)s->order.size()) ? g_mgr.Find(s->order[i]) : nullptr;
        if (!t || !lp) return true;
        lstrcpynW(reinterpret_cast<wchar_t*>(lp), t->caption.c_str(), 260);
        *res = (LRESULT)t->caption.size();
        return true;
    }
    case WM_WT_TEST_FLAGS: {
        EnsureLayout(s);
        int i = (int)wp;
        const TabInfo* t = (i >= 0 && i < (int)s->order.size()) ? g_mgr.Find(s->order[i]) : nullptr;
        LRESULT f = s->overflow ? 4 : 0;
        if (t) f |= (t->hwnd == s->frame ? 1 : 0) | (t->saved ? 0 : 2);
        *res = f;
        return true;
    }
    case WM_WT_TEST_CMD: {  // run a context-menu command on tab HIWORD(wp) as if picked from the menu
        EnsureLayout(s);
        int i = (int)HIWORD(wp);
        HWND target = (i >= 0 && i < (int)s->order.size()) ? s->order[i] : nullptr;
        g_mgr.PostCmd((int)LOWORD(wp), target, s->frame, (int)lp);
        *res = 1;
        return true;
    }
    case WM_WT_TEST_GROUP:
        *res = g_mgr.GroupOf(s->frame);
        return true;
    case WM_NCDESTROY:
        s->destroyed = true;
        s->tip = nullptr;  // owned popup, destroyed by Windows together with us
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
        g_mgr.OnStripDestroyed(hwnd);
        return false;
    }
    return false;
}

LRESULT CALLBACK StripProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    StripState* s = reinterpret_cast<StripState*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    if (msg == WM_NCCREATE) {
        s = new (std::nothrow) StripState();
        if (!s) return FALSE;
        s->hwnd = hwnd;
        s->frame = reinterpret_cast<CREATESTRUCTW*>(lp)->hwndParent;
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(s));
    }
    if (!s) return DefWindowProcW(hwnd, msg, wp, lp);
    Busy busy(s);
    try {
        LRESULT r = 0;
        if (HandleMessage(s, msg, wp, lp, &r)) return r;
    } catch (...) {
        Log(L"Unexpected exception in tab strip (message %u)", msg);
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

}  // namespace

HWND Strip_Create(HWND frame) {
    static bool registered = false;
    if (!registered) {
        WNDCLASSEXW wc = {};
        wc.cbSize = sizeof(wc);
        wc.style = CS_DBLCLKS;
        wc.lpfnWndProc = StripProc;
        wc.hInstance = g_hInst;
        wc.hCursor = LoadCursorW(nullptr, reinterpret_cast<LPCWSTR>(IDC_ARROW));
        wc.lpszClassName = kStripClass;
        registered = RegisterClassExW(&wc) != 0 || GetLastError() == ERROR_CLASS_ALREADY_EXISTS;
        if (!registered) return nullptr;
    }
    // A child window must have the same DPI awareness as its parent; Excel is per-monitor aware.
    typedef HANDLE(WINAPI * PFN_GetWindowCtx)(HWND);
    typedef HANDLE(WINAPI * PFN_SetThreadCtx)(HANDLE);
    HMODULE user32 = GetModuleHandleW(L"user32.dll");
    static PFN_GetWindowCtx pGet =
        reinterpret_cast<PFN_GetWindowCtx>(GetProcAddress(user32, "GetWindowDpiAwarenessContext"));
    static PFN_SetThreadCtx pSet =
        reinterpret_cast<PFN_SetThreadCtx>(GetProcAddress(user32, "SetThreadDpiAwarenessContext"));
    HANDLE oldCtx = nullptr;
    if (pGet && pSet) {
        HANDLE ctx = pGet(frame);
        if (ctx) oldCtx = pSet(ctx);
    }
    HWND h = CreateWindowExW(WS_EX_NOPARENTNOTIFY, kStripClass, L"", WS_CHILD | WS_CLIPSIBLINGS | WS_CLIPCHILDREN, 0, 0,
                             0, 0, frame, nullptr, g_hInst, nullptr);
    DWORD err = GetLastError();
    if (oldCtx) pSet(oldCtx);
    SetLastError(err);
    return h;
}

void Strip_Invalidate(HWND strip, bool relayout) {
    StripState* s = reinterpret_cast<StripState*>(GetWindowLongPtrW(strip, GWLP_USERDATA));
    if (!s || s->destroyed) return;
    if (relayout) s->needLayout = true;
    InvalidateRect(strip, nullptr, FALSE);
}
