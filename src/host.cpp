// Host: embeds the tab strip into one Excel window.
//
// Excel 2013+ gives every workbook window its own top-level "XLMAIN" window. Inside it, the
// "XLDESK" child holds the grid ("EXCEL7"). We subclass XLDESK and add a band to its non-client
// area (WM_NCCALCSIZE), which pushes the grid down without fighting Excel's own layout code. The
// tab strip is a sibling of XLDESK placed exactly over that band.
#include "manager.h"
#include <algorithm>

namespace {
const UINT_PTR kDeskSubclassId = 0x57544253;   // 'WTBS'
const UINT_PTR kGridSubclassId = 0x57544247;   // 'WTBG'
const UINT_PTR kFrameSubclassId = 0x57544246;  // 'WTBF'

// Watches the Excel window itself (it only observes; Excel's own handling is unchanged):
// activation (Excel switching windows by itself), moves (keeping new windows in place) and
// destruction (showing the next tab of the same window while a workbook closes).
LRESULT CALLBACK FrameProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR) {
    if (msg == WM_NCDESTROY) {
        RemoveWindowSubclass(hwnd, FrameProc, id);
        return DefSubclassProc(hwnd, msg, wp, lp);
    }
    if (msg == WM_DESTROY) {
        try {
            g_mgr.OnFrameDestroying(hwnd);
        } catch (...) {
        }
    }
    if (msg == WM_ENTERSIZEMOVE) g_mgr.OnFrameSizeMove(true);
    if (msg == WM_EXITSIZEMOVE) g_mgr.OnFrameSizeMove(false);
    if (msg == WM_ENTERSIZEMOVE || msg == WM_NCLBUTTONDBLCLK || msg == WM_SYSCOMMAND) {
        UINT sc = (UINT)(wp & 0xFFF0);
        if (msg != WM_SYSCOMMAND || sc == SC_MOVE || sc == SC_SIZE || sc == SC_MAXIMIZE || sc == SC_RESTORE ||
            sc == SC_MINIMIZE)
            g_mgr.OnFrameUserMove(hwnd);
    }
    LRESULT r = DefSubclassProc(hwnd, msg, wp, lp);
    try {
        if (msg == WM_ACTIVATE && LOWORD(wp) != WA_INACTIVE) g_mgr.OnFrameActivated(hwnd);
        else if (msg == WM_WINDOWPOSCHANGED) g_mgr.OnFrameMoved(hwnd);
    } catch (...) {
    }
    return r;
}
#ifndef WM_DPICHANGED_AFTERPARENT
#define WM_DPICHANGED_AFTERPARENT 0x02E3
#endif

BOOL CALLBACK FindGridProc(HWND h, LPARAM lp) {
    wchar_t cls[16] = L"";
    if (GetClassNameW(h, cls, 16) && lstrcmpW(cls, L"EXCEL7") == 0) {
        *reinterpret_cast<HWND*>(lp) = h;
        return FALSE;
    }
    return TRUE;
}

LRESULT CALLBACK GridProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR ref);

// Grid subclass bookkeeping lives here (not in Host) so a destroyed Host never dangles.
struct GridLink {
    HWND grid;
    HWND desk;
};
std::vector<GridLink> g_grids;

void ClampGrid(HWND grid, HWND desk, WINDOWPOS* p) {
    if (!IsWindow(desk)) return;
    RECT dc;
    GetClientRect(desk, &dc);
    RECT gw;
    GetWindowRect(grid, &gw);
    MapWindowPoints(HWND_DESKTOP, desk, reinterpret_cast<POINT*>(&gw), 2);
    RECT gc;
    GetClientRect(grid, &gc);
    POINT o = { 0, 0 };
    ClientToScreen(grid, &o);
    ScreenToClient(desk, &o);
    int insetLeft = o.x - gw.left;
    int insetTop = o.y - gw.top;
    int insetRight = (gw.right - gw.left) - insetLeft - gc.right;
    int insetBottom = (gw.bottom - gw.top) - insetTop - gc.bottom;
    int x = (p->flags & SWP_NOMOVE) ? gw.left : p->x;
    int y = (p->flags & SWP_NOMOVE) ? gw.top : p->y;
    // Only the normal case: the grid fills the whole desk width and starts at its top.
    if (x + insetLeft > dc.left + 2 || x + p->cx - insetRight < dc.right - 2) return;
    if (std::abs(y + insetTop - dc.top) > 2) return;
    int maxCy = dc.bottom + insetBottom - y;
    if (maxCy > 0 && p->cy > maxCy) p->cy = maxCy;
}

LRESULT CALLBACK GridProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR ref) {
    if (msg == WM_WINDOWPOSCHANGING && lp) {
        WINDOWPOS* p = reinterpret_cast<WINDOWPOS*>(lp);
        if (!(p->flags & SWP_NOSIZE)) ClampGrid(hwnd, reinterpret_cast<HWND>(ref), p);
    } else if (msg == WM_NCDESTROY) {
        RemoveWindowSubclass(hwnd, GridProc, id);
        g_grids.erase(std::remove_if(g_grids.begin(), g_grids.end(),
                                     [hwnd](const GridLink& l) { return l.grid == hwnd; }),
                      g_grids.end());
    }
    return DefSubclassProc(hwnd, msg, wp, lp);
}

void SubclassGrid(HWND grid, HWND desk) {
    for (const GridLink& l : g_grids)
        if (l.grid == grid) return;
    if (SetWindowSubclass(grid, GridProc, kGridSubclassId, reinterpret_cast<DWORD_PTR>(desk)))
        g_grids.push_back({ grid, desk });
}

void UnsubclassGridsOf(HWND desk) {
    for (size_t i = 0; i < g_grids.size();) {
        if (g_grids[i].desk == desk) {
            if (IsWindow(g_grids[i].grid)) RemoveWindowSubclass(g_grids[i].grid, GridProc, kGridSubclassId);
            g_grids.erase(g_grids.begin() + i);
        } else {
            ++i;
        }
    }
}
}  // namespace

HWND Host::FindDesk(HWND frame) {
    HWND desk = FindWindowExW(frame, nullptr, L"XLDESK", nullptr);
    if (desk) return desk;
    // Fallback in case the class name ever changes: the parent of the grid window.
    HWND grid = nullptr;
    EnumChildWindows(frame, FindGridProc, reinterpret_cast<LPARAM>(&grid));
    if (grid) {
        HWND p = GetParent(grid);
        if (p && p != frame) return p;
    }
    return nullptr;
}

int Host::ReservedHeight() const {
    return Scale(kStripHeight96, DpiForWindow(desk_ ? desk_ : frame_));
}

bool Host::Attach() {
    if (!IsWindow(frame_)) return false;
    desk_ = FindDesk(frame_);
    if (!desk_) {
        LogV(L"Window %p: no XLDESK child yet", frame_);
        return false;
    }
    if (GetWindowThreadProcessId(desk_, nullptr) != GetCurrentThreadId()) {
        Log(L"Window %p belongs to another thread; skipped", frame_);
        return false;
    }
    strip_ = Strip_Create(frame_);
    if (!strip_) {
        Log(L"Creating the tab strip for window %p failed (error %lu)", frame_, GetLastError());
        return false;
    }
    if (!SetWindowSubclass(desk_, DeskProc, kDeskSubclassId, reinterpret_cast<DWORD_PTR>(this))) {
        Log(L"Subclassing XLDESK of window %p failed", frame_);
        DestroyWindow(strip_);
        strip_ = nullptr;
        return false;
    }
    subclassed_ = true;
    frameSubclassed_ = SetWindowSubclass(frame_, FrameProc, kFrameSubclassId, 0) != FALSE;
    // Let Windows recompute the non-client area so the reserved band appears.
    SetWindowPos(desk_, nullptr, 0, 0, 0, 0,
                 SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
    FixGrid();
    Reposition();
    return true;
}

void Host::Detach() {
    HWND desk = desk_;
    if (frameSubclassed_) {
        frameSubclassed_ = false;
        if (IsWindow(frame_)) RemoveWindowSubclass(frame_, FrameProc, kFrameSubclassId);
    }
    if (subclassed_) {
        subclassed_ = false;
        if (IsWindow(desk)) {
            UnsubclassGridsOf(desk);
            RemoveWindowSubclass(desk, DeskProc, kDeskSubclassId);
            SetWindowPos(desk, nullptr, 0, 0, 0, 0,
                         SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
            // If Excel did not grow the grid back by itself, do it.
            HWND grid = FindWindowExW(desk, nullptr, L"EXCEL7", nullptr);
            if (grid) {
                RECT dc, gw, gc;
                GetClientRect(desk, &dc);
                GetWindowRect(grid, &gw);
                GetClientRect(grid, &gc);
                POINT o = { 0, 0 };
                ClientToScreen(grid, &o);
                ScreenToClient(desk, &o);
                int clientBottom = o.y + gc.bottom;
                bool fillsWidth = o.x <= dc.left + 2 && o.x + gc.right >= dc.right - 2;
                if (fillsWidth && std::abs(o.y - dc.top) <= 2 && clientBottom < dc.bottom) {
                    SetWindowPos(grid, nullptr, 0, 0, gw.right - gw.left,
                                 (gw.bottom - gw.top) + (dc.bottom - clientBottom),
                                 SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
                }
            }
        }
    }
    if (strip_) {
        HWND s = strip_;
        strip_ = nullptr;
        if (IsWindow(s)) DestroyWindow(s);
    }
    dead_ = true;
}

void Host::Reposition() {
    if (inRepos_ || !strip_ || !subclassed_ || !IsWindow(desk_) || !IsWindow(strip_)) return;
    inRepos_ = true;
    RECT cr;
    GetClientRect(desk_, &cr);
    POINT tl = { 0, 0 };
    ClientToScreen(desk_, &tl);
    RECT wr;
    GetWindowRect(desk_, &wr);
    int band = ReservedHeight();
    int top = std::max<int>(tl.y - band, wr.top);
    int height = tl.y - top;
    POINT p = { tl.x, top };
    ScreenToClient(frame_, &p);
    bool visible = (GetWindowLongPtrW(desk_, GWL_STYLE) & WS_VISIBLE) && height > 0 && cr.right > 0;
    // Keep the strip directly above XLDESK in the z-order (but below anything Excel puts above
    // XLDESK, such as the File/backstage view).
    HWND prev = GetWindow(desk_, GW_HWNDPREV);
    UINT flags = SWP_NOACTIVATE | SWP_NOOWNERZORDER | (visible ? SWP_SHOWWINDOW : SWP_HIDEWINDOW);
    HWND after = HWND_TOP;
    if (prev == strip_) flags |= SWP_NOZORDER;
    else if (prev) after = prev;
    SetWindowPos(strip_, after, p.x, p.y, cr.right - cr.left, height, flags);
    inRepos_ = false;
}

// Make sure the grid does not extend below the (now smaller) client area of XLDESK. Normally
// Excel resizes it by itself; this covers the case where it does not.
void Host::FixGrid() {
    if (inFix_ || !subclassed_ || !IsWindow(desk_)) return;
    HWND grid = FindWindowExW(desk_, nullptr, L"EXCEL7", nullptr);
    if (!grid) return;
    inFix_ = true;
    SubclassGrid(grid, desk_);
    RECT dc, gw, gc;
    GetClientRect(desk_, &dc);
    GetWindowRect(grid, &gw);
    GetClientRect(grid, &gc);
    POINT o = { 0, 0 };
    ClientToScreen(grid, &o);
    ScreenToClient(desk_, &o);
    bool fillsWidth = o.x <= dc.left + 2 && o.x + gc.right >= dc.right - 2;
    int overflow = (o.y + gc.bottom) - dc.bottom;
    if (fillsWidth && std::abs(o.y - dc.top) <= 2 && overflow > 0) {
        int h = (gw.bottom - gw.top) - overflow;
        if (h > 0)
            SetWindowPos(grid, nullptr, 0, 0, gw.right - gw.left, h,
                         SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOOWNERZORDER);
    }
    inFix_ = false;
}

// Fills the reserved band when the strip is not covering it (e.g. while it is hidden), so it never
// shows stale pixels. When the strip is visible it paints the band itself.
void Host::PaintReserved() {
    if (!subclassed_ || !IsWindow(desk_)) return;
    if (strip_ && IsWindowVisible(strip_)) return;
    RECT wr, cr;
    GetWindowRect(desk_, &wr);
    GetClientRect(desk_, &cr);
    POINT tl = { 0, 0 };
    ClientToScreen(desk_, &tl);
    int top = tl.y - wr.top;
    int left = tl.x - wr.left;
    RECT band = { left, std::max(0, top - ReservedHeight()), left + cr.right, top };
    if (band.bottom <= band.top || band.right <= band.left) return;
    // DCX_CLIPSIBLINGS keeps us from painting over the strip itself.
    HDC dc = GetDCEx(desk_, nullptr, DCX_WINDOW | DCX_CLIPSIBLINGS | DCX_CACHE);
    if (!dc) return;
    SetDCBrushColor(dc, g_mgr.Dark() ? RGB(41, 41, 41) : RGB(243, 243, 243));
    FillRect(dc, &band, static_cast<HBRUSH>(GetStockObject(DC_BRUSH)));
    ReleaseDC(desk_, dc);
}

LRESULT CALLBACK Host::DeskProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp, UINT_PTR id, DWORD_PTR ref) {
    Host* h = reinterpret_cast<Host*>(ref);
    if (!h) return DefSubclassProc(hwnd, msg, wp, lp);
    h->AddRef();  // keep alive even if the manager drops it while we are on the stack
    LRESULT r = 0;
    switch (msg) {
    case WM_NCCALCSIZE:
        r = DefSubclassProc(hwnd, msg, wp, lp);
        if (h->subclassed_ && lp) {
            RECT* rc = wp ? &reinterpret_cast<NCCALCSIZE_PARAMS*>(lp)->rgrc[0] : reinterpret_cast<RECT*>(lp);
            rc->top = std::min<LONG>(rc->top + h->ReservedHeight(), rc->bottom);
        }
        break;
    case WM_WINDOWPOSCHANGED:
        r = DefSubclassProc(hwnd, msg, wp, lp);
        h->Reposition();
        h->FixGrid();
        break;
    case WM_SIZE:
        r = DefSubclassProc(hwnd, msg, wp, lp);
        h->FixGrid();
        break;
    case WM_SHOWWINDOW:
        r = DefSubclassProc(hwnd, msg, wp, lp);
        if (h->strip_ && IsWindow(h->strip_)) ShowWindow(h->strip_, wp ? SW_SHOWNA : SW_HIDE);
        break;
    case WM_NCPAINT:
        r = DefSubclassProc(hwnd, msg, wp, lp);
        h->PaintReserved();
        break;
    case WM_DPICHANGED_AFTERPARENT:
        r = DefSubclassProc(hwnd, msg, wp, lp);
        if (h->subclassed_)
            SetWindowPos(hwnd, nullptr, 0, 0, 0, 0,
                         SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
        break;
    case WM_DESTROY:
        h->dead_ = true;
        g_mgr.OnHostDead();
        r = DefSubclassProc(hwnd, msg, wp, lp);
        break;
    case WM_NCDESTROY:
        RemoveWindowSubclass(hwnd, DeskProc, id);
        h->subclassed_ = false;
        h->dead_ = true;
        r = DefSubclassProc(hwnd, msg, wp, lp);
        break;
    default:
        r = DefSubclassProc(hwnd, msg, wp, lp);
        break;
    }
    h->Release();
    return r;
}
