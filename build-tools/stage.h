// The preacher's TV: a live copy of whatever is on the projector, with the time under it.
//   /stage  "screen" "projector screen" helper-pid "words file" copy
//           the words file has lines such as alert=, live=1, next=, title=, text= (| for a new line) and peek= (a picture);
//           clock=1 fills the screen with the time, cue= is a steady bar (green with go=1);
//           script=a text file|stamp fills the screen with it, at=, rate=, stop= (letters, letters a second) and size= say where;
//           "copy" copies the screen instead of mirroring it
//   /mirror "screen" "source screen" helper-pid      the same copy, full size with no clock: the baptism camera from the hall TV
//   /number "screen" n      shows a big number for a few seconds, to tell the screens apart
// A screen is a Windows name such as \\.\DISPLAY2, or left,top,right,bottom for testing.
#include <shellapi.h>
typedef struct { DWORD dwFlags; RECT rcDestination, rcSource; BYTE opacity; BOOL fVisible, fSourceClientAreaOnly; } THUMB;
static HRESULT(WINAPI *dReg)(HWND, HWND, HANDLE *), (WINAPI *dUn)(HANDLE), (WINAPI *dSet)(HANDLE, const THUMB *), (WINAPI *dGet)(HWND, DWORD, void *, DWORD);
static const wchar_t *seekName; static RECT seekBox; static int seekOk;
static BOOL CALLBACK mon(HMONITOR m, HDC d, LPRECT r, LPARAM p) { MONITORINFOEXW i; i.cbSize = sizeof i; if (GetMonitorInfoW(m, (MONITORINFO *)&i) && !lstrcmpiW(i.szDevice, seekName)) { seekBox = i.rcMonitor; seekOk = 1; } return TRUE; }
static int screenBox(const wchar_t *name, RECT *r) {
  if (name[0] != L'\\') return swscanf(name, L"%ld,%ld,%ld,%ld", &r->left, &r->top, &r->right, &r->bottom) == 4;
  seekName = name; seekOk = 0; EnumDisplayMonitors(NULL, NULL, mon, 0); if (seekOk) *r = seekBox; return seekOk;
}
static struct { HWND w, src; HANDLE th, parent; RECT me, proj, last; int blit, strip; wchar_t *meName, *projName, time[16]; HFONT font; DWORD top, since; wchar_t *file, alert[80], title[120], text[4000], next[120], peek[300]; int mid, copy, tick, plain, live, shown, clock, go; wchar_t cue[80]; void *pic; HMODULE gp; } G;

// The front-most window that covers the projector: a slide show, the baptism camera or signs.
static BOOL CALLBACK front(HWND h, LPARAM out) {
  RECT r, x; wchar_t c[64] = L""; int cloak = 0;
  if (h == G.w || !IsWindowVisible(h) || IsIconic(h) || !GetWindowRect(h, &r) || !IntersectRect(&x, &r, &G.proj)) return TRUE;
  if (GetWindowLongW(h, GWL_EXSTYLE) & WS_EX_TRANSPARENT) return TRUE;
  if (dGet && SUCCEEDED(dGet(h, 14, &cloak, sizeof cloak)) && cloak) return TRUE;
  GetClassNameW(h, c, 64); if (!lstrcmpW(c, L"Progman") || !lstrcmpW(c, L"WorkerW") || !lstrcmpW(c, L"GsStage") || !lstrcmpW(c, L"GsNumber") || (G.plain && !lstrcmpW(c, L"GsMirror"))) return TRUE;
  if ((double)(x.right - x.left) * (x.bottom - x.top) < .85 * (G.proj.right - G.proj.left) * (G.proj.bottom - G.proj.top)) return TRUE;
  *(HWND *)out = h; return FALSE;
}
// The sermon script. It scrolls here, so it moves smoothly however busy the dashboard is.
typedef struct { int a, len, y, h; } PARA;
static struct { wchar_t src[420], pos[64], *t; PARA *p; int np, w, px, tall, size, on; double at, rate, stop, base, shown; DWORD t0; HDC m; HBITMAP bm; HGDIOBJ old; HFONT f; int mw, mh; } S;
#define SCR (S.on && !G.text[0])
static void loadScript(void) {
  static char *b; wchar_t f[420]; DWORD n = 0, got = 0; free(S.t); S.t = NULL; free(S.p); S.p = NULL; S.np = 0; S.w = 0; S.on = 0; S.shown = -1; lstrcpyW(f, S.src); wchar_t *bar = wcschr(f, L'|'); if (bar) *bar = 0; if (!f[0]) return;
  HANDLE h = CreateFileW(f, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, NULL, OPEN_EXISTING, 0, NULL); if (h == INVALID_HANDLE_VALUE) return;
  n = GetFileSize(h, NULL); if (n && n < 4000000 && (b = malloc(n))) { if (ReadFile(h, b, n, &got, NULL) && got) { S.t = malloc((got + 2) * sizeof(wchar_t)); if (S.t) { int k = MultiByteToWideChar(CP_UTF8, 0, b, (int)got, S.t, (int)got + 1); S.t[k] = 0; if (S.t[0] == 0xFEFF) S.t[0] = L' '; } } free(b); } CloseHandle(h); if (!S.t) return;
  int c = 1; for (wchar_t *q = S.t; *q; q++) c += *q == L'\n'; if (!(S.p = calloc(c, sizeof(PARA)))) return;
  int a = 0; for (int i = 0;; i++) if (!S.t[i] || S.t[i] == L'\n') { S.p[S.np].a = a; S.p[S.np++].len = i - a; a = i + 1; if (!S.t[i]) break; }
  S.on = 1;
}
static void layScript(HDC d, int W, int H) { // how tall each paragraph is at this size
  int px = H * S.size / 1000, y = 0; if (px < 12) px = 12; if (S.w == W && S.px == px) return; S.w = W; S.px = px; if (S.f) DeleteObject(S.f);
  S.f = CreateFontW(-px, 0, 0, 0, FW_SEMIBOLD, 0, 0, 0, DEFAULT_CHARSET, 0, 0, ANTIALIASED_QUALITY, 0, L"Segoe UI"); HGDIOBJ o = SelectObject(d, S.f); int side = H / 13;
  for (int i = 0; i < S.np; i++) { PARA *p = S.p + i; RECT q = { side, 0, W - side, 0 }; p->y = y; if (p->len) { DrawTextW(d, S.t + p->a, p->len, &q, DT_LEFT | DT_WORDBREAK | DT_NOPREFIX | DT_CALCRECT); p->h = q.bottom; } else p->h = px * 4 / 10; y += p->h + (p->len ? px * 3 / 10 : 0); }
  S.tall = y; SelectObject(d, o);
}
static double lineAt(double at) { for (int i = S.np - 1; i >= 0; i--) if (S.p[i].a <= at) return S.p[i].y + S.p[i].h * min(1.0, (at - S.p[i].a) / (S.p[i].len + 1)); return 0; }
static int moveScript(void) { // where it is now, gliding when it is told to jump
  double was = S.shown, want = S.base + S.rate * (GetTickCount() - S.t0) / 1000.0; if (want > S.stop) want = max(S.stop, S.base); if (!S.w) { S.at = want; return 1; }
  double y = lineAt(S.at = want); if (S.shown < 0) S.shown = y; else { double k = y - S.shown; S.shown += (k > -1 && k < 1) ? k : k * .22; } return S.shown != was;
}
static void script(HDC d, int W, int H) {
  if (!S.m || S.mw != W || S.mh != H) { if (S.m) { SelectObject(S.m, S.old); DeleteObject(S.bm); DeleteDC(S.m); } S.m = CreateCompatibleDC(d); S.bm = CreateCompatibleBitmap(d, W, H); S.old = SelectObject(S.m, S.bm); S.mw = W; S.mh = H; }
  RECT all = { 0, 0, W, H }; FillRect(S.m, &all, GetStockObject(BLACK_BRUSH)); layScript(S.m, W, H); if (S.shown < 0) S.shown = lineAt(S.at);
  int side = H / 13, line = H * 30 / 100, off = (int)(S.shown + .5) - line, top = H / 28; if (off < -top) off = -top; HGDIOBJ o = SelectObject(S.m, S.f); SetBkMode(S.m, TRANSPARENT);
  for (int i = 0; i < S.np; i++) { PARA *p = S.p + i; int y = p->y - off; if (y + p->h < 0 || !p->len) continue; if (y > H) break; RECT q = { side, y, W - side, y + p->h }; SetTextColor(S.m, S.t[p->a] == 0xBB ? RGB(110, 200, 255) : RGB(255, 255, 255)); DrawTextW(S.m, S.t + p->a, p->len, &q, DT_LEFT | DT_WORDBREAK | DT_NOPREFIX); }
  SelectObject(S.m, o); int y = (int)(S.shown + .5) - off + S.px * 7 / 10, k = side / 4; POINT tri[3] = { { side / 4, y - k }, { side / 4, y + k }, { side / 4 + k * 3 / 2, y } }; // the place to read
  HBRUSH g = CreateSolidBrush(RGB(90, 196, 255)); HGDIOBJ ob = SelectObject(S.m, g), op = SelectObject(S.m, GetStockObject(NULL_PEN)); Polygon(S.m, tri, 3); SelectObject(S.m, ob); SelectObject(S.m, op); DeleteObject(g);
  BitBlt(d, 0, 0, W, H, S.m, 0, 0, SRCCOPY);
}
#define CLEAR (!G.text[0] && !G.clock && !SCR) /* nothing is drawn over the slide */
static int wide(void) { return (G.me.right - G.me.left) * (G.pic ? 72 : 100) / 100; } // the next slide sits at the right
static RECT dest(int sw, int sh) { // as large as fits above the clock, never stretched
  if (SCR) { int W = G.me.right - G.me.left, H = G.me.bottom - G.me.top, g = G.strip / 14, h = G.strip - g * 2, w = (int)((double)h * sw / sh); RECT q = { W - g - w, H - g - h, W - g, H - g }; return q; } // small, beside the clock
  int W = wide(), H = G.me.bottom - G.me.top - G.strip, in = G.alert[0] ? (G.me.bottom - G.me.top) / 45 + 2 : 0; W -= in * 2; H -= in; double k = min((double)W / sw, (double)H / sh);
  int w = (int)(sw * k + .5), h = (int)(sh * k + .5); RECT r = { in + (W - w) / 2, in + (H - h) / 2, in + (W + w) / 2, in + (H + h) / 2 }; return r;
}
// The next slide, read with the picture reader that is part of Windows.
static int (WINAPI *pLoad)(const wchar_t *, void **), (WINAPI *pFree)(void *), (WINAPI *pW)(void *, UINT *), (WINAPI *pH)(void *, UINT *), (WINAPI *pFrom)(HDC, void **), (WINAPI *pDraw)(void *, void *, INT, INT, INT, INT), (WINAPI *pDel)(void *), (WINAPI *pMode)(void *, int);
static void loadPic(const wchar_t *f) {
  if (G.pic) { pFree(G.pic); G.pic = NULL; } if (!f[0]) return;
  if (!G.gp) {
    struct { UINT32 v; void *cb; BOOL a, b; } in = { 1, NULL, FALSE, FALSE }; ULONG_PTR tok; int (WINAPI *up)(ULONG_PTR *, void *, void *);
    if (!(G.gp = LoadLibraryExW(L"gdiplus.dll", NULL, 0x800))) return;
#define GP(p, n) p = (void *)GetProcAddress(G.gp, n)
    GP(up, "GdiplusStartup"); GP(pLoad, "GdipLoadImageFromFile"); GP(pFree, "GdipDisposeImage"); GP(pW, "GdipGetImageWidth"); GP(pH, "GdipGetImageHeight"); GP(pFrom, "GdipCreateFromHDC"); GP(pDraw, "GdipDrawImageRectI"); GP(pDel, "GdipDeleteGraphics"); GP(pMode, "GdipSetInterpolationMode"); if (!up || up(&tok, &in, NULL)) pLoad = NULL;
  }
  if (!pLoad || pLoad(f, &G.pic)) G.pic = NULL;
}
static const wchar_t *part(const wchar_t *all, const wchar_t *key, wchar_t *out, int max) {
  int n = lstrlenW(key); out[0] = 0; for (const wchar_t *p = all; p && *p; p = wcschr(p, L'\n'), p = p ? p + 1 : p) if (!wcsncmp(p, key, n) && p[n] == L'=') { int i = 0; for (p += n + 1; *p && *p != L'\n' && *p != L'\r' && i < max - 1; p++) out[i++] = *p; out[i] = 0; break; } return out;
}
static void place(void);
// Words from the booth. A closed dashboard cannot take them down, so they are ignored then.
static void readWords(void) {
  static char b[16000]; static wchar_t all[8000], x[4000]; DWORD n = 0; HANDLE f = INVALID_HANDLE_VALUE; int again = 0, fit = 0; all[0] = 0;
  if (G.file && !(G.parent && WaitForSingleObject(G.parent, 0) == WAIT_OBJECT_0)) f = CreateFileW(G.file, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, NULL, OPEN_EXISTING, 0, NULL);
  if (f != INVALID_HANDLE_VALUE) { if (ReadFile(f, b, sizeof b, &n, NULL) && n) { n = MultiByteToWideChar(CP_UTF8, 0, b, (int)n, all, 7999); all[n] = 0; } CloseHandle(f); }
#define TAKE(k, to) part(all, k, x, sizeof to / 2); if (lstrcmpW(x, to)) { lstrcpyW(to, x); again = 1
  TAKE(L"alert", G.alert); fit = 1; G.since = GetTickCount(); } TAKE(L"title", G.title); } TAKE(L"text", G.text); } TAKE(L"next", G.next); } TAKE(L"peek", G.peek); fit = 1; loadPic(x); }
  TAKE(L"cue", G.cue); fit = 1; }
  part(all, L"go", x, 9); if ((x[0] == L'1') != G.go) { G.go = !G.go; again = 1; }
  part(all, L"mid", x, 9); if ((x[0] == L'1') != G.mid) { G.mid = !G.mid; again = 1; }
  part(all, L"clock", x, 9); if ((x[0] == L'1') != G.clock) { G.clock = !G.clock; again = 1; }
  part(all, L"live", x, 9); if ((x[0] == L'1') != G.live) { G.live = !G.live; again = 1; }
  part(all, L"script", x, 419); if (lstrcmpW(x, S.src)) { int was = S.on; lstrcpyW(S.src, x); loadScript(); if (was != S.on) fit = 1; again = 1; S.pos[0] = 0; }
  if (S.on) {
    static wchar_t v[4][16]; part(all, L"at", v[0], 15); part(all, L"rate", v[1], 15); part(all, L"stop", v[2], 15); part(all, L"size", v[3], 15); wchar_t now[64]; swprintf(now, 64, L"%ls/%ls/%ls", v[0], v[1], v[2]);
    if (lstrcmpW(now, S.pos)) { lstrcpyW(S.pos, now); S.base = wcstod(v[0], NULL); S.rate = wcstod(v[1], NULL); S.stop = wcstod(v[2], NULL); S.t0 = GetTickCount(); }
    int z = _wtoi(v[3]); if (z != S.size) { S.size = z ? z : 85; S.w = 0; S.shown = -1; again = 1; }
  }
  if (fit) place(); else if (again) InvalidateRect(G.w, NULL, FALSE);
}
// An alert flashes for six seconds, then again for a moment every six, so it is seen even if the first was missed.
static int dimNow(void) { DWORD t = GetTickCount() - G.since; return (t < 6000 || (t - 6000) % 6000 > 4200) && t / 400 % 2; }
static void place(void) {
  G.strip = G.plain ? 0 : (G.me.bottom - G.me.top) * (G.alert[0] || G.cue[0] ? 24 : SCR ? 18 : 14) / 100; if (G.font) DeleteObject(G.font);
  G.font = CreateFontW(-(G.me.bottom - G.me.top) * 10 / 100, 0, 0, 0, FW_SEMIBOLD, 0, 0, 0, DEFAULT_CHARSET, 0, 0, ANTIALIASED_QUALITY, 0, L"Bahnschrift");
  SetWindowPos(G.w, HWND_TOPMOST, G.me.left, G.me.top, G.me.right - G.me.left, G.me.bottom - G.me.top, SWP_NOACTIVATE | SWP_SHOWWINDOW); SetRectEmpty(&G.last); InvalidateRect(G.w, NULL, TRUE);
}
static void drop(void) { if (G.th) { dUn(G.th); G.th = NULL; } }
static int aim(HANDLE th, const RECT *win) { // which part of the window to copy, and where to
  RECT x; IntersectRect(&x, win, &G.proj); THUMB t = { 1 | 2 | 4 | 8, dest(x.right - x.left, x.bottom - x.top), x, 255, CLEAR || (SCR && !G.alert[0] && !G.cue[0]), FALSE };
  OffsetRect(&t.rcSource, -win->left, -win->top); return SUCCEEDED(dSet(th, &t));
}
static void follow(void) {
  HWND s = NULL; RECT r; wchar_t c[32] = L""; EnumWindows(front, (LPARAM)&s); if (s && !GetWindowRect(s, &r)) s = NULL;
  if (s) GetClassNameW(s, c, 32);
  int copy = G.copy || !lstrcmpW(c, L"GsMirror"); // a copy of a copy would come out blank
  if (s != G.src) { // the new picture goes up before the old one is let go, so there is no flash
    HANDLE now = NULL; if (s && !(!copy && dReg && SUCCEEDED(dReg(G.w, s, &now)) && now && aim(now, &r))) { if (now) dUn(now); now = NULL; }
    drop(); G.th = now; G.src = s; G.blit = s && !now; if (s) G.last = r; if (!now) InvalidateRect(G.w, NULL, TRUE);
  } else if (G.th && !EqualRect(&r, &G.last)) { G.last = r; aim(G.th, &r); }
  if (!CLEAR) return; // large print or the clock is drawn over the slide
  if (G.blit) { // if Windows will not mirror the window, copy the screen instead
    HDC d = GetDC(G.w), scr = GetDC(NULL); int sw = G.proj.right - G.proj.left, sh = G.proj.bottom - G.proj.top; RECT q = dest(sw, sh);
    SetStretchBltMode(d, HALFTONE); SetBrushOrgEx(d, 0, 0, NULL); StretchBlt(d, q.left, q.top, q.right - q.left, q.bottom - q.top, scr, G.proj.left, G.proj.top, sw, sh, SRCCOPY); ReleaseDC(NULL, scr); ReleaseDC(G.w, d);
  }
}
static void words(HDC d, RECT r, const wchar_t *t, HFONT f, COLORREF c) { HGDIOBJ o = SelectObject(d, f); SetBkMode(d, TRANSPARENT); SetTextColor(d, c); DrawTextW(d, t, -1, &r, DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX); SelectObject(d, o); }
// Large print: a heading, then words as big as will fit.
static void panel(HDC d, RECT up) {
  int W = up.right, H = up.bottom, pad = H / 18, top = pad; static wchar_t t[4000]; lstrcpyW(t, G.text); for (wchar_t *p = t; *p; p++) if (*p == L'|') *p = L'\n';
  HDC m = CreateCompatibleDC(d); HBITMAP bm = CreateCompatibleBitmap(d, W, H); HGDIOBJ o = SelectObject(m, bm); HBRUSH k = CreateSolidBrush(G.mid ? RGB(0, 0, 0) : RGB(8, 14, 18)); FillRect(m, &up, k); DeleteObject(k); SetBkMode(m, TRANSPARENT);
  if (G.title[0]) { HFONT f = CreateFontW(-H * 8 / 100, 0, 0, 0, FW_BOLD, 0, 0, 0, DEFAULT_CHARSET, 0, 0, ANTIALIASED_QUALITY, 0, L"Bahnschrift"); HGDIOBJ q = SelectObject(m, f); RECT r = { pad, top, W - pad, top + H * 10 / 100 }; SetTextColor(m, RGB(90, 196, 245)); DrawTextW(m, G.title, -1, &r, DT_LEFT | DT_SINGLELINE | DT_VCENTER | DT_END_ELLIPSIS | DT_NOPREFIX); SelectObject(m, q); DeleteObject(f); top = r.bottom + pad / 2; }
  for (int px = H * 15 / 100;; px -= 2) {
    HFONT f = CreateFontW(-px, 0, 0, 0, FW_SEMIBOLD, 0, 0, 0, DEFAULT_CHARSET, 0, 0, ANTIALIASED_QUALITY, 0, L"Bahnschrift"); HGDIOBJ q = SelectObject(m, f); RECT r = { pad, top, W - pad, top }; DrawTextW(m, t, -1, &r, DT_LEFT | DT_WORDBREAK | DT_CALCRECT | DT_NOPREFIX);
    int ok = (r.bottom <= H - pad / 2 && r.right <= W - pad) || px <= 16; if (ok) { int th = r.bottom - r.top; r.right = W - pad; if (G.mid) r.top = (H - th) / 2; r.bottom = H; SetTextColor(m, RGB(255, 255, 255)); DrawTextW(m, t, -1, &r, (G.mid ? DT_CENTER : DT_LEFT) | DT_WORDBREAK | DT_NOPREFIX); } SelectObject(m, q); DeleteObject(f); if (ok) break;
  }
  BitBlt(d, 0, 0, W, H, m, 0, 0, SRCCOPY); SelectObject(m, o); DeleteObject(bm); DeleteDC(m);
}
static void small_(HDC d, RECT r, const wchar_t *t, int px, COLORREF c, UINT how) { HFONT f = CreateFontW(-px, 0, 0, 0, FW_SEMIBOLD, 0, 0, 0, DEFAULT_CHARSET, 0, 0, ANTIALIASED_QUALITY, 0, L"Bahnschrift"); HGDIOBJ q = SelectObject(d, f); SetBkMode(d, TRANSPARENT); SetTextColor(d, c); DrawTextW(d, t, -1, &r, how | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX); SelectObject(d, q); DeleteObject(f); }
static LRESULT CALLBACK stageProc(HWND w, UINT m, WPARAM a, LPARAM b) {
  if (m == WM_TIMER) {
    SYSTEMTIME t; wchar_t s[16]; GetLocalTime(&t); swprintf(s, 16, L"%d:%02d %ls", t.wHour % 12 ? t.wHour % 12 : 12, t.wMinute, t.wHour < 12 ? L"AM" : L"PM");
    if (lstrcmpW(s, G.time)) { lstrcpyW(G.time, s); RECT r; GetClientRect(w, &r); if (!G.clock) r.top = r.bottom - G.strip; InvalidateRect(w, &r, FALSE); }
    follow(); if (++G.tick % 5 == 0) readWords();
    if (SCR && moveScript()) { RECT r; GetClientRect(w, &r); r.bottom -= G.strip; InvalidateRect(w, &r, FALSE); }
    if (G.alert[0]) { static int was; int now = dimNow(); if (now != was) { was = now; InvalidateRect(w, NULL, FALSE); } }
    // The dashboard has closed. Stay only while slides are still up, such as during a live stream.
    if (G.parent && WaitForSingleObject(G.parent, 0) == WAIT_OBJECT_0) { wchar_t c[64] = L""; if (G.src) GetClassNameW(G.src, c, 64); if (G.plain || lstrcmpW(c, L"screenClass")) { DestroyWindow(w); return 0; } }
    if (GetTickCount() - G.top > 2000) { G.top = GetTickCount(); SetWindowPos(w, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE); }
    return 0;
  }
  if (m == WM_DISPLAYCHANGE) { if (!screenBox(G.meName, &G.me) || !screenBox(G.projName, &G.proj)) DestroyWindow(w); else place(); return 0; }
  if (m == WM_ERASEBKGND) return 1;
  if (m == WM_PAINT) {
    PAINTSTRUCT p; HDC d = BeginPaint(w, &p); RECT r; GetClientRect(w, &r); RECT c = { 0, r.bottom - G.strip, r.right, r.bottom }, up = { 0, 0, r.right, r.bottom - G.strip };
    int dim = dimNow(); int see = CLEAR || (SCR && !G.alert[0] && !G.cue[0]); if (G.th && see != G.shown) { THUMB v = { 8 }; v.fVisible = see; dSet(G.th, &v); }
    G.shown = see; int big = G.clock && !G.text[0] && !SCR; const wchar_t *say = G.alert[0] ? G.alert : G.cue; if (G.text[0]) panel(d, up); else if (SCR) script(d, up.right, up.bottom);
    else if (big) { HDC m2 = CreateCompatibleDC(d); HBITMAP b2 = CreateCompatibleBitmap(d, up.right, up.bottom); HGDIOBJ o2 = SelectObject(m2, b2); FillRect(m2, &up, GetStockObject(BLACK_BRUSH)); HFONT f = CreateFontW(-r.bottom * 34 / 100, 0, 0, 0, FW_SEMIBOLD, 0, 0, 0, DEFAULT_CHARSET, 0, 0, ANTIALIASED_QUALITY, 0, L"Bahnschrift"); words(m2, up, G.time, f, RGB(255, 255, 255)); DeleteObject(f); BitBlt(d, 0, 0, up.right, up.bottom, m2, 0, 0, SRCCOPY); SelectObject(m2, o2); DeleteObject(b2); DeleteDC(m2); }
    else if (!G.blit) FillRect(d, &up, GetStockObject(BLACK_BRUSH));
    else { int sw = G.proj.right - G.proj.left, sh = G.proj.bottom - G.proj.top; RECT q = dest(sw, sh), e = { 0, 0, q.left, up.bottom }, f = { q.right, 0, up.right, up.bottom }, g = { 0, 0, up.right, q.top }, h = { 0, q.bottom, up.right, up.bottom }; HBRUSH k = GetStockObject(BLACK_BRUSH); FillRect(d, &e, k); FillRect(d, &f, k); FillRect(d, &g, k); FillRect(d, &h, k); }
    if (G.pic && CLEAR && G.strip) { // the next slide
      UINT pw = 1, ph = 1; void *g = NULL; int x0 = wide() + r.right / 100, bw = r.right - x0 - r.right / 60; pW(G.pic, &pw); pH(G.pic, &ph); int bh = bw * (int)ph / (int)(pw ? pw : 1), y0 = (up.bottom - bh) / 2; RECT lab = { x0, y0 - r.bottom / 16, x0 + bw, y0 };
      small_(d, lab, L"Next slide", r.bottom / 26, RGB(169, 181, 187), DT_LEFT); if (!pFrom(d, &g) && g) { pMode(g, 7); pDraw(g, G.pic, x0, y0, bw, bh); pDel(g); }
    }
    HDC md = CreateCompatibleDC(d); HBITMAP bm = CreateCompatibleBitmap(d, r.right, G.strip); HGDIOBJ o = SelectObject(md, bm); RECT z = { 0, 0, r.right, G.strip };
    FillRect(md, &z, GetStockObject(BLACK_BRUSH)); 
    int H = r.bottom, half = r.right / 2; SIZE ts; HGDIOBJ oz = SelectObject(md, G.font); GetTextExtentPoint32W(md, G.time, lstrlenW(G.time), &ts); SelectObject(md, oz);
    if (!say[0]) {
      if (!big) words(md, z, G.time, G.font, RGB(255, 255, 255));
      if (G.live) { RECT v = { G.strip / 4, G.strip / 4, G.strip / 4 + G.strip * 3 / 2, G.strip * 3 / 4 }; HBRUSH rd = CreateSolidBrush(RGB(216, 50, 40)); FillRect(md, &v, rd); DeleteObject(rd); small_(md, v, L"LIVE", H * 5 / 100, RGB(255, 255, 255), DT_CENTER); }
      if (G.next[0] && !SCR) { RECT v = { half + ts.cx / 2 + G.strip / 3, 0, r.right - G.strip / 4, G.strip }; small_(md, v, G.next, H * 42 / 1000, RGB(169, 200, 214), DT_RIGHT); }
    }
    else { // the words take most of the bar, flashing if it is an alert, and the time moves to the right
      SIZE k = ts; HGDIOBJ of;
      RECT tr = { r.right - k.cx - G.strip / 2, 0, r.right, G.strip }, ar = { 0, 0, tr.left, G.strip }, in = { G.strip / 4, 0, tr.left - G.strip / 4, G.strip };
      int cue = !G.alert[0]; HBRUSH am = CreateSolidBrush(cue ? G.go ? RGB(24, 122, 62) : RGB(12, 79, 143) : dim ? RGB(110, 78, 10) : RGB(255, 190, 40)); FillRect(md, &ar, am); DeleteObject(am);
      int px = G.strip * 62 / 100; HFONT f = NULL; for (;; px -= 4) { if (f) DeleteObject(f); f = CreateFontW(-px, 0, 0, 0, FW_BOLD, 0, 0, 0, DEFAULT_CHARSET, 0, 0, ANTIALIASED_QUALITY, 0, L"Bahnschrift"); of = SelectObject(md, f); GetTextExtentPoint32W(md, say, lstrlenW(say), &k); SelectObject(md, of); if (k.cx <= in.right - in.left || px < 20) break; }
      words(md, in, say, f, cue ? RGB(255, 255, 255) : dim ? RGB(255, 235, 190) : RGB(20, 16, 4)); DeleteObject(f); words(md, tr, G.time, G.font, RGB(255, 255, 255));
    }
    BitBlt(d, 0, c.top, r.right, G.strip, md, 0, 0, SRCCOPY); SelectObject(md, o); DeleteObject(bm); DeleteDC(md);
    if (G.alert[0]) { HBRUSH e = CreateSolidBrush(dim ? RGB(60, 42, 6) : RGB(255, 190, 40)); int b = H / 45; RECT s1 = { 0, 0, r.right, b }, s2 = { 0, b, b, c.top }, s3 = { r.right - b, b, r.right, c.top }; FillRect(d, &s1, e); FillRect(d, &s2, e); FillRect(d, &s3, e); DeleteObject(e); }
    EndPaint(w, &p); return 0;
  }
  if (m == WM_SETCURSOR) { SetCursor(NULL); return TRUE; }
  if (m == WM_MOUSEACTIVATE) return MA_NOACTIVATE;
  if (m == WM_DESTROY) { drop(); PostQuitMessage(0); return 0; }
  return DefWindowProcW(w, m, a, b);
}
static LRESULT CALLBACK numProc(HWND w, UINT m, WPARAM a, LPARAM b) {
  if (m == WM_TIMER) { DestroyWindow(w); return 0; }
  if (m == WM_DESTROY) { PostQuitMessage(0); return 0; }
  if (m == WM_PAINT) { PAINTSTRUCT p; HDC d = BeginPaint(w, &p); RECT r; wchar_t t[8]; GetClientRect(w, &r); GetWindowTextW(w, t, 8); HBRUSH k = CreateSolidBrush(RGB(12, 79, 143)); FillRect(d, &r, k); DeleteObject(k); HFONT f = CreateFontW(-r.bottom * 78 / 100, 0, 0, 0, FW_BOLD, 0, 0, 0, DEFAULT_CHARSET, 0, 0, ANTIALIASED_QUALITY, 0, L"Bahnschrift"); words(d, r, t, f, RGB(255, 255, 255)); DeleteObject(f); EndPaint(w, &p); return 0; }
  return DefWindowProcW(w, m, a, b);
}
static int pump(void) { MSG m; while (GetMessageW(&m, NULL, 0, 0) > 0) { TranslateMessage(&m); DispatchMessageW(&m); } return 0; }
// Closes a preacher's screen that is already up, and waits for it to go.
static void endWin(const wchar_t *c) { for (int i = 0; i < 30; i++) { HWND o = FindWindowW(c, NULL); if (!o) return; if (i % 10 == 0) PostMessageW(o, WM_CLOSE, 0, 0); Sleep(100); } }
static void endStage(void) { endWin(L"GsStage"); endWin(L"GsMirror"); }
static int extra(HINSTANCE h) { // 1 when the command line was for one of these windows
  int n = 0; wchar_t **a = CommandLineToArgvW(GetCommandLineW(), &n); if (!a || n < 4) return 0;
  G.plain = !lstrcmpW(a[1], L"/mirror"); int st = G.plain || !lstrcmpW(a[1], L"/stage"), nu = !lstrcmpW(a[1], L"/number"); if (!st && !nu) return 0;
  HANDLE(WINAPI *dpi)(HANDLE) = (void *)GetProcAddress(GetModuleHandleW(L"user32"), "SetThreadDpiAwarenessContext"); if (dpi) dpi((HANDLE)-4); // real pixels on every screen
  WNDCLASSW c = { 0 }; c.hInstance = h; c.lpfnWndProc = st ? stageProc : numProc; c.lpszClassName = G.plain ? L"GsMirror" : st ? L"GsStage" : L"GsNumber"; c.hCursor = LoadCursor(NULL, IDC_ARROW); RegisterClassW(&c);
  if (nu) {
    RECT r; if (!screenBox(a[2], &r)) return 1; int s = (r.bottom - r.top) / 2;
    HWND w = CreateWindowExW(WS_EX_TOPMOST | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE, c.lpszClassName, a[3], WS_POPUP, (r.left + r.right - s) / 2, (r.top + r.bottom - s) / 2, s, s, NULL, NULL, h, NULL);
    ShowWindow(w, SW_SHOWNOACTIVATE); SetTimer(w, 1, 6000, NULL); pump(); return 1;
  }
  G.meName = a[2]; G.projName = a[3]; if (!screenBox(a[2], &G.me) || !screenBox(a[3], &G.proj) || EqualRect(&G.me, &G.proj)) return 1;
  if (n > 4) G.parent = OpenProcess(SYNCHRONIZE, FALSE, (DWORD)_wtoi(a[4]));
  if (n > 5) G.file = a[5]; G.copy = n > 6 && !lstrcmpW(a[6], L"copy");
  HMODULE dw = LoadLibraryExW(L"dwmapi.dll", NULL, 0x800); if (dw) { dReg = (void *)GetProcAddress(dw, "DwmRegisterThumbnail"); dUn = (void *)GetProcAddress(dw, "DwmUnregisterThumbnail"); dSet = (void *)GetProcAddress(dw, "DwmUpdateThumbnailProperties"); dGet = (void *)GetProcAddress(dw, "DwmGetWindowAttribute"); }
  endWin(c.lpszClassName); G.shown = 1; SetThreadExecutionState(ES_CONTINUOUS | ES_DISPLAY_REQUIRED | ES_SYSTEM_REQUIRED);
  G.w = CreateWindowExW(WS_EX_TOPMOST | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE, c.lpszClassName, L"Service Dashboard Preacher", WS_POPUP, G.me.left, G.me.top, 100, 100, NULL, NULL, h, NULL); if (!G.w) return 1;
  place(); SetTimer(G.w, 1, 50, NULL); pump(); return 1;
}
