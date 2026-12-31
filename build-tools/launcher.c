// Service Dashboard.exe - starts the local helper, which opens the home screen.
//   (nothing)   start, or reopen the window if it is already running; stays to restart the helper if it crashes
//   /startup    the same, right after signing in to Windows: full screen, with vMix behind it
//   /running    exit 0 if it is running, 1 if not
//   /live       exit 1 if it is streaming now, 0 if not
//   /stop       ask it to close, exit 0 once it has
//   /stage and /number are in stage.h
#include <windows.h>
#include <winhttp.h>
#include <wchar.h>
#define PORT 8770
#include "stage.h"
static wchar_t head[256] = L"X-Dashboard: 1\r\n";
// The running helper only listens to someone who can read its key file.
static wchar_t keyFile[MAX_PATH + 32];
static void key(const wchar_t *dir) {
  wchar_t *f = keyFile; char k[128]; DWORD n = 0; swprintf(f, MAX_PATH + 32, L"%.259ls\\app\\session.key", dir);
  HANDLE h = CreateFileW(f, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, NULL, OPEN_EXISTING, 0, NULL); if (h == INVALID_HANDLE_VALUE) return;
  if (ReadFile(h, k, sizeof k - 1, &n, NULL) && n) { k[n] = 0; for (DWORD i = 0; i < n; i++) if (k[i] <= ' ' || k[i] == ';') { k[i] = 0; break; } swprintf(head, 256, L"X-Dashboard: 1\r\nCookie: gsdash=%hs\r\n", k); }
  CloseHandle(h);
}
static int ask(const wchar_t *verb, const wchar_t *path) {
  int code = 0; HINTERNET s = WinHttpOpen(L"George Street", WINHTTP_ACCESS_TYPE_NO_PROXY, NULL, NULL, 0), c = NULL, r = NULL;
  if (s) { WinHttpSetTimeouts(s, 1500, 1500, 3000, 3000); c = WinHttpConnect(s, L"localhost", PORT, 0); }
  if (c) r = WinHttpOpenRequest(c, verb, path, NULL, NULL, NULL, 0);
  if (r && WinHttpSendRequest(r, head, (DWORD)-1, NULL, 0, 0, 0) && WinHttpReceiveResponse(r, NULL)) {
    DWORD v = 0, n = sizeof v;
    if (WinHttpQueryHeaders(r, WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER, NULL, &v, &n, NULL)) code = (int)v;
  }
  if (r) WinHttpCloseHandle(r); if (c) WinHttpCloseHandle(c); if (s) WinHttpCloseHandle(s);
  return code;
}
static int fail(const wchar_t *m) { MessageBoxW(NULL, m, L"Service Dashboard", MB_OK | MB_ICONWARNING); return 1; }
// An update that was cut short, by a power cut for example, leaves a note naming its setup file. It is run again from there.
static int repair(const wchar_t *dir) {
  wchar_t f[MAX_PATH + 32], p[600], cmd[1400]; DWORD n = 0; STARTUPINFOW si = { sizeof si }; PROCESS_INFORMATION pi;
  swprintf(f, MAX_PATH + 32, L"%ls\\app\\updating.txt", dir);
  HANDLE h = CreateFileW(f, GENERIC_READ, FILE_SHARE_READ, NULL, OPEN_EXISTING, 0, NULL); if (h == INVALID_HANDLE_VALUE) return 0;
  if (!ReadFile(h, p, sizeof p - 2, &n, NULL)) n = 0; CloseHandle(h); p[n / 2] = 0;
  if (GetFileAttributesW(p) == INVALID_FILE_ATTRIBUTES) { fail(L"The last update did not finish. Run the Service Dashboard setup file again."); return 0; }
  if (MessageBoxW(NULL, L"The last update did not finish.\n\nPress OK to finish it now. It takes about a minute, and nothing you saved is lost.", L"Service Dashboard", MB_OKCANCEL | MB_ICONWARNING) != IDOK) return 0;
  swprintf(cmd, 1400, L"\"%ls\" /S /OPEN /D=%ls", p, dir);
  if (!CreateProcessW(NULL, cmd, NULL, NULL, FALSE, 0, NULL, NULL, &si, &pi)) { fail(L"The setup file did not run. Download it again from GitHub."); return 0; }
  CloseHandle(pi.hThread); CloseHandle(pi.hProcess); return 1;
}
int WINAPI wWinMain(HINSTANCE h, HINSTANCE p, PWSTR args, int show) {
  if (extra(h)) return 0;
  // /api/apps answers 200 in versions before 1.7
  if (wcsstr(args, L"/running")) return ask(L"GET", L"/api/hello") == 200 || ask(L"GET", L"/api/apps") == 200 ? 0 : 1;
  const wchar_t *stop = wcsstr(args, L"/stop"), *live = wcsstr(args, L"/live");
  if (live || stop) { // followed by "folder"
    const wchar_t *w = live ? live : stop, *q = wcschr(w, L'"'), *f = q ? q + 1 : w + 5; while (!q && *f == L' ') f++;
    if (*f) { wchar_t d[MAX_PATH]; wcsncpy(d, f, MAX_PATH - 1); d[MAX_PATH - 1] = 0; wchar_t *e = q ? wcschr(d, L'"') : NULL; if (e) *e = 0; key(d); }
    if (live) return ask(L"GET", L"/api/live") == 423;
    // Its last act is to delete its key file, so that is watched; older copies are asked over the web.
    int had = keyFile[0] && GetFileAttributesW(keyFile) != INVALID_FILE_ATTRIBUTES;
    ask(L"POST", L"/api/quit");
    for (int i = 0; i < 80; i++) {
      if (had ? GetFileAttributesW(keyFile) == INVALID_FILE_ATTRIBUTES : !ask(L"GET", L"/api/apps")) { endStage(); return 0; }
      Sleep(250); if (had && i % 20 == 19 && !ask(L"GET", L"/api/hello")) { endStage(); return 0; }
    }
    return 1;
  }
  wchar_t dir[MAX_PATH], sys[MAX_PATH], script[MAX_PATH + 32], cmd[1400];
  DWORD n = GetModuleFileNameW(NULL, dir, MAX_PATH); if (!n || n >= MAX_PATH) return fail(L"This folder's name is too long. Install to a shorter one.");
  wchar_t *cut = wcsrchr(dir, L'\\'); if (cut) *cut = 0;
  HANDLE busy = OpenMutexW(SYNCHRONIZE, FALSE, L"ServiceDashboardSetup"); // setup is replacing the files right now
  if (busy) { CloseHandle(busy); return fail(L"An update is being put in place. Give it a minute, then open Service Dashboard again."); }
  if (repair(dir)) return 0;
  swprintf(script, MAX_PATH + 32, L"%ls\\app\\server.ps1", dir);
  if (GetFileAttributesW(script) == INVALID_FILE_ATTRIBUTES) return fail(L"Part of the software is missing. Run the Service Dashboard setup again.");
  GetSystemDirectoryW(sys, MAX_PATH);
  // Only one starts the helper, and keeps this until it closes. Any other waits until that one is up, then only brings its window forward.
  HANDLE one = CreateMutexW(NULL, TRUE, L"ServiceDashboardOpen"); int second = GetLastError() == ERROR_ALREADY_EXISTS;
  for (int i = 0; second && i < 150 && ask(L"GET", L"/api/hello") != 200; i++) { DWORD w = WaitForSingleObject(one, 700); if (w == WAIT_OBJECT_0 || w == WAIT_ABANDONED) second = 0; }
  // Stays in the background while the helper runs. If the helper ever stops by itself, it is started
  // again with the same key, so the window that is open carries on where it was.
  for (int again = 0;; again++) {
    swprintf(cmd, 1400, L"\"%ls\\WindowsPowerShell\\v1.0\\powershell.exe\" -NoProfile -ExecutionPolicy Bypass -STA -File \"%ls\"%ls", sys, script, again ? L" -Resume" : wcsstr(args, L"/startup") ? L" -Startup" : L"");
    STARTUPINFOW si = { sizeof si }; PROCESS_INFORMATION pi; DWORD code = 0, began = GetTickCount();
    wchar_t title[] = L"Service Dashboard helper"; si.lpTitle = title; si.dwFlags = STARTF_USESHOWWINDOW; si.wShowWindow = SW_SHOWMINNOACTIVE;
    if (!CreateProcessW(NULL, cmd, NULL, NULL, FALSE, CREATE_NEW_CONSOLE, NULL, dir, &si, &pi)) return fail(L"Windows could not start the software. Restart the PC and try again.");
    WaitForSingleObject(pi.hProcess, INFINITE); GetExitCodeProcess(pi.hProcess, &code);
    CloseHandle(pi.hThread); CloseHandle(pi.hProcess);
    if (!code || second) return 0;
    if (GetTickCount() - began < 12000 || again >= 20) return fail(L"The software started and then stopped.\n\nTo see why, open \"Start Dashboard\" in the George Street folder and send a photo of the message to Blue Ridge Communications.");
    Sleep(400);
  }
}
