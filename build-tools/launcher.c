// Service Dashboard.exe - starts the local helper, which opens the home screen.
//   (nothing)   start, or reopen the window if it is already running
//   /running    exit 0 if it is running, 1 if not
//   /stop       ask it to close, exit 0 once it has
//   /stage and /number are in stage.h
#include <windows.h>
#include <winhttp.h>
#include <wchar.h>
#define PORT 8770
#include "stage.h"
static wchar_t head[256] = L"X-Dashboard: 1\r\n";
// The running helper only listens to someone who can read its key file.
static void key(const wchar_t *dir) {
  wchar_t f[MAX_PATH + 32]; char k[128]; DWORD n = 0; swprintf(f, MAX_PATH + 32, L"%.259ls\\app\\session.key", dir);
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
int WINAPI wWinMain(HINSTANCE h, HINSTANCE p, PWSTR args, int show) {
  if (extra(h)) return 0;
  // /api/apps answers 200 in versions before 1.7
  if (wcsstr(args, L"/running")) return ask(L"GET", L"/api/hello") == 200 || ask(L"GET", L"/api/apps") == 200 ? 0 : 1;
  const wchar_t *stop = wcsstr(args, L"/stop");
  if (stop) {
    const wchar_t *q = wcschr(stop, L'"'); // /stop "folder"
    if (q) { wchar_t d[MAX_PATH]; wcsncpy(d, q + 1, MAX_PATH - 1); d[MAX_PATH - 1] = 0; wchar_t *e = wcschr(d, L'"'); if (e) *e = 0; key(d); }
    ask(L"POST", L"/api/quit");
    for (int i = 0; i < 20; i++) { if (!ask(L"GET", L"/api/apps")) { endStage(); return 0; } Sleep(250); }
    return 1;
  }
  wchar_t dir[MAX_PATH], sys[MAX_PATH], script[MAX_PATH + 32], cmd[1400];
  DWORD n = GetModuleFileNameW(NULL, dir, MAX_PATH); if (!n || n >= MAX_PATH) return fail(L"This folder's name is too long. Install to a shorter one.");
  wchar_t *cut = wcsrchr(dir, L'\\'); if (cut) *cut = 0;
  swprintf(script, MAX_PATH + 32, L"%ls\\app\\server.ps1", dir);
  if (GetFileAttributesW(script) == INVALID_FILE_ATTRIBUTES) return fail(L"Part of the software is missing. Run the Service Dashboard setup again.");
  GetSystemDirectoryW(sys, MAX_PATH);
  swprintf(cmd, 1400, L"\"%ls\\WindowsPowerShell\\v1.0\\powershell.exe\" -NoProfile -ExecutionPolicy Bypass -STA -File \"%ls\"", sys, script);
  STARTUPINFOW si = { sizeof si }; PROCESS_INFORMATION pi;
  wchar_t title[] = L"Service Dashboard helper"; si.lpTitle = title; si.dwFlags = STARTF_USESHOWWINDOW; si.wShowWindow = SW_SHOWMINNOACTIVE;
  if (!CreateProcessW(NULL, cmd, NULL, NULL, FALSE, CREATE_NEW_CONSOLE, NULL, dir, &si, &pi)) return fail(L"Windows could not start the software. Restart the PC and try again.");
  DWORD code = 0; int ended = WaitForSingleObject(pi.hProcess, 12000) == WAIT_OBJECT_0;
  if (ended) GetExitCodeProcess(pi.hProcess, &code);
  CloseHandle(pi.hThread); CloseHandle(pi.hProcess);
  if (ended && code) return fail(L"The software started and then stopped.\n\nTo see why, open \"Start Dashboard\" in the George Street folder and send a photo of the message to Blue Ridge Communications.");
  return 0;
}
