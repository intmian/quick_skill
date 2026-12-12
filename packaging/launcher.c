#define UNICODE
#define WIN32_LEAN_AND_MEAN
#include <windows.h>

// Keep the private runtime next to the app, independent of the caller's cwd.
int WINAPI WinMain(HINSTANCE module, HINSTANCE prev, LPSTR args, int show) {
    wchar_t folder[32768], interpreter[32768];
    DWORD n = GetModuleFileNameW(NULL, folder, 32768);
    if (!n || n >= 32740) goto fail;
    while (n && folder[n - 1] != L'\\') n--;
    if (!n) goto fail;
    folder[n] = 0;
    lstrcatW(folder, L"runtime");
    lstrcpyW(interpreter, folder);
    lstrcatW(interpreter, L"\\pythonw.exe");
    wchar_t command[] = L"pythonw.exe -B -m gui";
    wchar_t smoke[] = L"pythonw.exe -B -m gui --smoke-test";
    BOOL testing = lstrcmpA(args, "--smoke-test") == 0;
    STARTUPINFOW si = { .cb = sizeof(si) };
    PROCESS_INFORMATION pi = {0};
    if (!CreateProcessW(interpreter, testing ? smoke : command, NULL, NULL,
                        FALSE, 0, NULL, folder, &si, &pi)) goto fail;
    CloseHandle(pi.hThread);
    WaitForSingleObject(pi.hProcess, INFINITE);
    DWORD code = 1;
    GetExitCodeProcess(pi.hProcess, &code);
    CloseHandle(pi.hProcess);
    if (!code || testing) return (int) code;
fail:
    MessageBoxW(NULL, L"Quick Skill could not start. Extract the entire ZIP to a writable folder.",
                L"Quick Skill", MB_OK | MB_ICONERROR);
    return 1;
}
