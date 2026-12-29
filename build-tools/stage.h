// The preacher's TV: a live copy of whatever is on the projector, with the time under it.
//   /stage  "screen" "projector screen" helper-pid "alert file" copy
//           the alert file holds a few words from the booth; "copy" copies the screen instead of mirroring it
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
static struct { HWND w, src; HANDLE th, parent; RECT me, proj, last; int blit, strip; wchar_t *meName, *projName, time[16]; HFONT font; DWORD top, since; wchar_t *file, alert[80]; int copy, tick, plain; } G;

// The front-most window that covers the projector: a slide show, the baptism camera or signs.
static BOOL CALLBACK front(HWND h, LPARAM out) {
  RECT r, x; wchar_t c[64] = L""; int cloak = 0;
  if (h == G.w || !IsWindowVisible(h) || IsIconic(h) || !GetWindowRect(h, &r) || !IntersectRect(&x, &r, &G.proj)) return TRUE;
  if (GetWindowLongW(h, GWL_EXSTYLE) & WS_EX_TRANSPARENT) return TRUE;
  if (dGet && SUCCEEDED(dGet(h, 14, &cloak, sizeof cloak)) && cloak) return TRUE;
  GetClassNameW(h, c, 64); if (!lstrcmpW(c, L"Progman") || !lstrcmpW(c, L"WorkerW") || !lstrcmpW(c, L"GsStage") || !lstrcmpW(c, L"GsNumber")) return TRUE;
  if ((double)(x.right - x.left) * (x.bottom - x.top) < .85 * (G.proj.right - G.proj.left) * (G.proj.bottom - G.proj.top)) return TRUE;
  *(HWND *)out = h; return FALSE;
}
static RECT dest(int sw, int sh) { // as large as fits above the clock, never stretched
  int W = G.me.right - G.me.left, H = G.me.bottom - G.me.top - G.strip; double k = min((double)W / sw, (double)H / sh);
  int w = (int)(sw * k + .5), h = (int)(sh * k + .5); RECT r = { (W - w) / 2, (H - h) / 2, (W + w) / 2, (H + h) / 2 }; return r;
}
// Words from the booth. A closed dashboard cannot take them down, so they are ignored then.
static void readAlert(void) {
  char b[320]; wchar_t t[80] = L""; DWORD n = 0; HANDLE f = INVALID_HANDLE_VALUE;
  if (G.file && !(G.parent && WaitForSingleObject(G.parent, 0) == WAIT_OBJECT_0)) f = CreateFileW(G.file, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, NULL, OPEN_EXISTING, 0, NULL);
  if (f != INVALID_HANDLE_VALUE) { if (ReadFile(f, b, sizeof b, &n, NULL) && n) { n = MultiByteToWideChar(CP_UTF8, 0, b, (int)n, t, 79); t[n] = 0; } CloseHandle(f); }
  if (lstrcmpW(t, G.alert)) { lstrcpyW(G.alert, t); G.since = GetTickCount(); InvalidateRect(G.w, NULL, FALSE); }
}
static void place(void) {
  G.strip = G.plain ? 0 : (G.me.bottom - G.me.top) * 14 / 100; if (G.font) DeleteObject(G.font);
  G.font = CreateFontW(-G.strip * 74 / 100, 0, 0, 0, FW_SEMIBOLD, 0, 0, 0, DEFAULT_CHARSET, 0, 0, ANTIALIASED_QUALITY, 0, L"Bahnschrift");
  SetWindowPos(G.w, HWND_TOPMOST, G.me.left, G.me.top, G.me.right - G.me.left, G.me.bottom - G.me.top, SWP_NOACTIVATE | SWP_SHOWWINDOW); SetRectEmpty(&G.last); InvalidateRect(G.w, NULL, TRUE);
}
static void drop(void) { if (G.th) { dUn(G.th); G.th = NULL; } }
static int aim(HANDLE th, const RECT *win) { // which part of the window to copy, and where to
  RECT x; IntersectRect(&x, win, &G.proj); THUMB t = { 1 | 2 | 4 | 8, dest(x.right - x.left, x.bottom - x.top), x, 255, TRUE, FALSE };
  OffsetRect(&t.rcSource, -win->left, -win->top); return SUCCEEDED(dSet(th, &t));
}
static void follow(void) {
  HWND s = NULL; RECT r; EnumWindows(front, (LPARAM)&s); if (s && !GetWindowRect(s, &r)) s = NULL;
  if (s != G.src) { // the new picture goes up before the old one is let go, so there is no flash
    HANDLE now = NULL; if (s && !(!G.copy && dReg && SUCCEEDED(dReg(G.w, s, &now)) && now && aim(now, &r))) { if (now) dUn(now); now = NULL; }
    drop(); G.th = now; G.src = s; G.blit = s && !now; if (s) G.last = r; if (!now) InvalidateRect(G.w, NULL, TRUE);
  } else if (G.th && !EqualRect(&r, &G.last)) { G.last = r; aim(G.th, &r); }
  if (G.blit) { // if Windows will not mirror the window, copy the screen instead
    HDC d = GetDC(G.w), scr = GetDC(NULL); int sw = G.proj.right - G.proj.left, sh = G.proj.bottom - G.proj.top; RECT q = dest(sw, sh);
    SetStretchBltMode(d, HALFTONE); SetBrushOrgEx(d, 0, 0, NULL); StretchBlt(d, q.left, q.top, q.right - q.left, q.bottom - q.top, scr, G.proj.left, G.proj.top, sw, sh, SRCCOPY); ReleaseDC(NULL, scr); ReleaseDC(G.w, d);
  }
}
static void words(HDC d, RECT r, const wchar_t *t, HFONT f, COLORREF c) { HGDIOBJ o = SelectObject(d, f); SetBkMode(d, TRANSPARENT); SetTextColor(d, c); DrawTextW(d, t, -1, &r, DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX); SelectObject(d, o); }
static LRESULT CALLBACK stageProc(HWND w, UINT m, WPARAM a, LPARAM b) {
  if (m == WM_TIMER) {
    SYSTEMTIME t; wchar_t s[16]; GetLocalTime(&t); swprintf(s, 16, L"%d:%02d %ls", t.wHour % 12 ? t.wHour % 12 : 12, t.wMinute, t.wHour < 12 ? L"AM" : L"PM");
    if (lstrcmpW(s, G.time)) { lstrcpyW(G.time, s); RECT r; GetClientRect(w, &r); r.top = r.bottom - G.strip; InvalidateRect(w, &r, FALSE); }
    follow(); if (++G.tick % 5 == 0) readAlert();
    if (G.alert[0] && GetTickCount() - G.since < 4600) { RECT r; GetClientRect(w, &r); r.top = r.bottom - G.strip; InvalidateRect(w, &r, FALSE); }
    // The dashboard has closed. Stay only while slides are still up, such as during a live stream.
    if (G.parent && WaitForSingleObject(G.parent, 0) == WAIT_OBJECT_0) { wchar_t c[64] = L""; if (G.src) GetClassNameW(G.src, c, 64); if (G.plain || lstrcmpW(c, L"screenClass")) { DestroyWindow(w); return 0; } }
    if (GetTickCount() - G.top > 2000) { G.top = GetTickCount(); SetWindowPos(w, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE); }
    return 0;
  }
  if (m == WM_DISPLAYCHANGE) { if (!screenBox(G.meName, &G.me) || !screenBox(G.projName, &G.proj)) DestroyWindow(w); else place(); return 0; }
  if (m == WM_ERASEBKGND) return 1;
  if (m == WM_PAINT) {
    PAINTSTRUCT p; HDC d = BeginPaint(w, &p); RECT r; GetClientRect(w, &r); RECT c = { 0, r.bottom - G.strip, r.right, r.bottom }, up = { 0, 0, r.right, r.bottom - G.strip };
    if (!G.blit) FillRect(d, &up, GetStockObject(BLACK_BRUSH));
    else { int sw = G.proj.right - G.proj.left, sh = G.proj.bottom - G.proj.top; RECT q = dest(sw, sh), e = { 0, 0, q.left, up.bottom }, f = { q.right, 0, up.right, up.bottom }, g = { 0, 0, up.right, q.top }, h = { 0, q.bottom, up.right, up.bottom }; HBRUSH k = GetStockObject(BLACK_BRUSH); FillRect(d, &e, k); FillRect(d, &f, k); FillRect(d, &g, k); FillRect(d, &h, k); }
    HDC md = CreateCompatibleDC(d); HBITMAP bm = CreateCompatibleBitmap(d, r.right, G.strip); HGDIOBJ o = SelectObject(md, bm); RECT z = { 0, 0, r.right, G.strip };
    FillRect(md, &z, GetStockObject(BLACK_BRUSH)); 
    if (!G.alert[0]) words(md, z, G.time, G.font, RGB(255, 255, 255));
    else { // the words take most of the bar, flashing at first, and the time moves to the right
      SIZE k; HGDIOBJ of = SelectObject(md, G.font); GetTextExtentPoint32W(md, G.time, lstrlenW(G.time), &k); SelectObject(md, of);
      RECT tr = { r.right - k.cx - G.strip / 2, 0, r.right, G.strip }, ar = { 0, 0, tr.left, G.strip }, in = { G.strip / 4, 0, tr.left - G.strip / 4, G.strip };
      int dim = GetTickCount() - G.since < 4500 && (GetTickCount() - G.since) / 450 % 2; HBRUSH am = CreateSolidBrush(dim ? RGB(110, 78, 10) : RGB(255, 190, 40)); FillRect(md, &ar, am); DeleteObject(am);
      int px = G.strip * 66 / 100; HFONT f = NULL; for (;; px -= 4) { if (f) DeleteObject(f); f = CreateFontW(-px, 0, 0, 0, FW_BOLD, 0, 0, 0, DEFAULT_CHARSET, 0, 0, ANTIALIASED_QUALITY, 0, L"Bahnschrift"); of = SelectObject(md, f); GetTextExtentPoint32W(md, G.alert, lstrlenW(G.alert), &k); SelectObject(md, of); if (k.cx <= in.right - in.left || px < 20) break; }
      words(md, in, G.alert, f, dim ? RGB(255, 235, 190) : RGB(20, 16, 4)); DeleteObject(f); words(md, tr, G.time, G.font, RGB(255, 255, 255));
    }
    BitBlt(d, 0, c.top, r.right, G.strip, md, 0, 0, SRCCOPY); SelectObject(md, o); DeleteObject(bm); DeleteDC(md); EndPaint(w, &p); return 0;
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
static void endStage(void) { for (int i = 0; i < 30; i++) { HWND o = FindWindowW(L"GsStage", NULL); if (!o) return; if (i % 10 == 0) PostMessageW(o, WM_CLOSE, 0, 0); Sleep(100); } }
static int extra(HINSTANCE h) { // 1 when the command line was for one of these windows
  int n = 0; wchar_t **a = CommandLineToArgvW(GetCommandLineW(), &n); if (!a || n < 4) return 0;
  G.plain = !lstrcmpW(a[1], L"/mirror"); int st = G.plain || !lstrcmpW(a[1], L"/stage"), nu = !lstrcmpW(a[1], L"/number"); if (!st && !nu) return 0;
  HANDLE(WINAPI *dpi)(HANDLE) = (void *)GetProcAddress(GetModuleHandleW(L"user32"), "SetThreadDpiAwarenessContext"); if (dpi) dpi((HANDLE)-4); // real pixels on every screen
  WNDCLASSW c = { 0 }; c.hInstance = h; c.lpfnWndProc = st ? stageProc : numProc; c.lpszClassName = st ? L"GsStage" : L"GsNumber"; c.hCursor = LoadCursor(NULL, IDC_ARROW); RegisterClassW(&c);
  if (nu) {
    RECT r; if (!screenBox(a[2], &r)) return 1; int s = (r.bottom - r.top) / 2;
    HWND w = CreateWindowExW(WS_EX_TOPMOST | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE, c.lpszClassName, a[3], WS_POPUP, (r.left + r.right - s) / 2, (r.top + r.bottom - s) / 2, s, s, NULL, NULL, h, NULL);
    ShowWindow(w, SW_SHOWNOACTIVATE); SetTimer(w, 1, 6000, NULL); pump(); return 1;
  }
  G.meName = a[2]; G.projName = a[3]; if (!screenBox(a[2], &G.me) || !screenBox(a[3], &G.proj) || EqualRect(&G.me, &G.proj)) return 1;
  if (n > 4) G.parent = OpenProcess(SYNCHRONIZE, FALSE, (DWORD)_wtoi(a[4]));
  if (n > 5) G.file = a[5]; G.copy = n > 6 && !lstrcmpW(a[6], L"copy");
  HMODULE dw = LoadLibraryExW(L"dwmapi.dll", NULL, 0x800); if (dw) { dReg = (void *)GetProcAddress(dw, "DwmRegisterThumbnail"); dUn = (void *)GetProcAddress(dw, "DwmUnregisterThumbnail"); dSet = (void *)GetProcAddress(dw, "DwmUpdateThumbnailProperties"); dGet = (void *)GetProcAddress(dw, "DwmGetWindowAttribute"); }
  endStage(); SetThreadExecutionState(ES_CONTINUOUS | ES_DISPLAY_REQUIRED | ES_SYSTEM_REQUIRED);
  G.w = CreateWindowExW(WS_EX_TOPMOST | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE, c.lpszClassName, L"Service Dashboard Preacher", WS_POPUP, G.me.left, G.me.top, 100, 100, NULL, NULL, h, NULL); if (!G.w) return 1;
  place(); SetTimer(G.w, 1, 50, NULL); pump(); return 1;
}
