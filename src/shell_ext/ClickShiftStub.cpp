// ClickShiftStub.cpp — Ultra-lightweight native launcher for ClickShift.
//
// Modes:
//   (no args / Start Menu) : Immediately launch the active ClickShift.exe.
//   --startup              : Windows logon entry (HKCU\...\Run\ClickShift).
//                            Spawns a detached IDLE-priority --startup-wait
//                            helper and exits in <5 ms with <150 KB Disk I/O
//                            so Task Manager reports "Low" Startup Impact.
//   --startup-wait         : Waits 25 s at 0% CPU / 0 I/O for Windows logon
//                            to settle, then starts `ClickShift.exe run --startup`
//                            at BELOW_NORMAL_PRIORITY_CLASS (unless already running).

#ifndef UNICODE
#define UNICODE
#endif
#ifndef _UNICODE
#define _UNICODE
#endif
#define WIN32_LEAN_AND_MEAN

#include <windows.h>
#include <shlwapi.h>
#include <wchar.h>
#include <wctype.h>

namespace {

// Minimal RAII wide-string buffer backed by the Win32 process heap so we do not
// link libstdc++ into ClickShiftStub.exe (keeps the binary ~80 KB on disk).
struct WStr {
    wchar_t* data = nullptr;
    size_t len = 0;
    size_t cap = 0;

    WStr() = default;
    ~WStr() { clear_free(); }

    WStr(const WStr&) = delete;
    WStr& operator=(const WStr&) = delete;

    WStr(WStr&& other) noexcept : data(other.data), len(other.len), cap(other.cap) {
        other.data = nullptr;
        other.len = 0;
        other.cap = 0;
    }

    WStr& operator=(WStr&& other) noexcept {
        if (this != &other) {
            clear_free();
            data = other.data;
            len = other.len;
            cap = other.cap;
            other.data = nullptr;
            other.len = 0;
            other.cap = 0;
        }
        return *this;
    }

    void clear_free() {
        if (data) {
            HeapFree(GetProcessHeap(), 0, data);
            data = nullptr;
        }
        len = 0;
        cap = 0;
    }

    bool reserve(size_t need) {
        if (need + 1 <= cap) return true;
        size_t newCap = cap ? cap * 2 : 256;
        while (newCap < need + 1) newCap *= 2;
        HANDLE heap = GetProcessHeap();
        wchar_t* p = data
            ? static_cast<wchar_t*>(HeapReAlloc(heap, 0, data, newCap * sizeof(wchar_t)))
            : static_cast<wchar_t*>(HeapAlloc(heap, 0, newCap * sizeof(wchar_t)));
        if (!p) return false;
        data = p;
        cap = newCap;
        data[len] = 0;
        return true;
    }

    bool append_n(const wchar_t* s, size_t n) {
        if (!s || n == 0) return true;
        if (!reserve(len + n)) return false;
        wmemcpy(data + len, s, n);
        len += n;
        data[len] = 0;
        return true;
    }

    bool append(const wchar_t* s) {
        return s ? append_n(s, wcslen(s)) : true;
    }

    bool push(wchar_t c) {
        if (!reserve(len + 1)) return false;
        data[len++] = c;
        data[len] = 0;
        return true;
    }

    bool empty() const { return len == 0; }
    const wchar_t* c_str() const { return data ? data : L""; }
};

static bool EqualsIgnoreCase(const wchar_t* a, const wchar_t* b) {
    return a && b && _wcsicmp(a, b) == 0;
}

static bool StartsWithIgnoreCase(const wchar_t* s, const wchar_t* prefix) {
    if (!s || !prefix) return false;
    size_t n = wcslen(prefix);
    return _wcsnicmp(s, prefix, n) == 0;
}

static bool EndsWithIgnoreCase(const wchar_t* s, const wchar_t* suffix) {
    if (!s || !suffix) return false;
    size_t sl = wcslen(s);
    size_t fl = wcslen(suffix);
    return sl >= fl && _wcsicmp(s + (sl - fl), suffix) == 0;
}

static bool ContainsIgnoreCase(const wchar_t* haystack, const wchar_t* needle) {
    return haystack && needle && StrStrIW(haystack, needle) != nullptr;
}

static bool IsValidExeFile(const wchar_t* path) {
    if (!path || wcslen(path) < 5) return false;
    DWORD attrs = GetFileAttributesW(path);
    if (attrs == INVALID_FILE_ATTRIBUTES || (attrs & FILE_ATTRIBUTE_DIRECTORY)) return false;
    if (!EndsWithIgnoreCase(path, L".exe")) return false;
    LPCWSTR fname = PathFindFileNameW(path);
    if (fname) {
        if (EqualsIgnoreCase(fname, L"python.exe") ||
            EqualsIgnoreCase(fname, L"pythonw.exe") ||
            StartsWithIgnoreCase(fname, L"python3") ||
            EqualsIgnoreCase(fname, L"clickshiftstub.exe")) {
            return false;
        }
    }
    return true;
}

static WStr ReadRegString(HKEY root, const wchar_t* subkey, const wchar_t* valueName) {
    WStr out;
    wchar_t buf[1024];
    buf[0] = 0;
    DWORD cb = sizeof(buf);
    LONG rc = RegGetValueW(root, subkey, valueName, RRF_RT_REG_SZ, nullptr, buf, &cb);
    if (rc == ERROR_SUCCESS && buf[0]) {
        out.append(buf);
        return out;
    }
    if (rc == ERROR_MORE_DATA && cb > sizeof(buf)) {
        size_t chars = cb / sizeof(wchar_t) + 1;
        if (out.reserve(chars)) {
            if (RegGetValueW(root, subkey, valueName, RRF_RT_REG_SZ, nullptr, out.data, &cb) == ERROR_SUCCESS &&
                out.data[0]) {
                out.len = wcslen(out.data);
                return out;
            }
            out.clear_free();
        }
    }
    return out;
}

static WStr ExtractExeFromCommand(const wchar_t* raw) {
    WStr out;
    if (!raw) return out;
    while (*raw == L' ' || *raw == L'\t') ++raw;
    if (!*raw) return out;
    if (*raw == L'"') {
        const wchar_t* endQ = wcschr(raw + 1, L'"');
        if (endQ && endQ > raw + 1) {
            out.append_n(raw + 1, static_cast<size_t>(endQ - (raw + 1)));
            if (IsValidExeFile(out.c_str())) return out;
            out.clear_free();
        }
        return out;
    }
    const wchar_t* cur = raw;
    while (const wchar_t* hit = StrStrIW(cur, L".exe")) {
        const wchar_t* endExe = hit + 4;
        if (*endExe == 0 || *endExe == L' ' || *endExe == L'\t') {
            out.clear_free();
            out.append_n(raw, static_cast<size_t>(endExe - raw));
            if (IsValidExeFile(out.c_str())) return out;
        }
        cur = endExe;
    }
    if (IsValidExeFile(raw)) {
        out.clear_free();
        out.append(raw);
    } else {
        out.clear_free();
    }
    return out;
}

static WStr FindLatestDownloadsExe() {
    WStr bestPath;
    wchar_t userProfile[MAX_PATH];
    userProfile[0] = 0;
    if (GetEnvironmentVariableW(L"USERPROFILE", userProfile, MAX_PATH) == 0) return bestPath;

    WStr dir;
    dir.append(userProfile);
    dir.append(L"\\Downloads");

    WStr pattern;
    pattern.append(dir.c_str());
    pattern.append(L"\\ClickShift*.exe");

    WIN32_FIND_DATAW fd = {};
    HANDLE hFind = FindFirstFileW(pattern.c_str(), &fd);
    if (hFind == INVALID_HANDLE_VALUE) return bestPath;

    ULARGE_INTEGER bestTime = {};
    do {
        if (fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) continue;
        WStr candidate;
        candidate.append(dir.c_str());
        candidate.append(L"\\");
        candidate.append(fd.cFileName);
        if (!IsValidExeFile(candidate.c_str())) continue;
        ULARGE_INTEGER cur = {};
        cur.LowPart = fd.ftLastWriteTime.dwLowDateTime;
        cur.HighPart = fd.ftLastWriteTime.dwHighDateTime;
        if (bestPath.empty() || cur.QuadPart >= bestTime.QuadPart) {
            bestTime = cur;
            bestPath = static_cast<WStr&&>(candidate);
        }
    } while (FindNextFileW(hFind, &fd));
    FindClose(hFind);
    return bestPath;
}

static WStr QuoteWindowsArg(const wchar_t* arg) {
    WStr out;
    if (!arg || !*arg) {
        out.append(L"\"\"");
        return out;
    }
    bool needQuote = false;
    size_t n = wcslen(arg);
    for (size_t i = 0; i < n; ++i) {
        wchar_t c = arg[i];
        if (c == L' ' || c == L'\t' || c == L'\n' || c == L'\v' || c == L'"') {
            needQuote = true;
            break;
        }
    }
    if (!needQuote && arg[n - 1] != L'\\') {
        out.append(arg);
        return out;
    }
    out.push(L'"');
    size_t backslashes = 0;
    for (size_t i = 0; i < n; ++i) {
        wchar_t ch = arg[i];
        if (ch == L'\\') {
            backslashes++;
        } else if (ch == L'"') {
            for (size_t j = 0; j < backslashes * 2 + 1; ++j) out.push(L'\\');
            out.push(L'"');
            backslashes = 0;
        } else {
            for (size_t j = 0; j < backslashes; ++j) out.push(L'\\');
            out.push(ch);
            backslashes = 0;
        }
    }
    for (size_t j = 0; j < backslashes * 2; ++j) out.push(L'\\');
    out.push(L'"');
    return out;
}

static WStr GetSelfPath() {
    WStr out;
    wchar_t buf[MAX_PATH * 2];
    DWORD n = GetModuleFileNameW(nullptr, buf, MAX_PATH * 2);
    if (n > 0 && n < MAX_PATH * 2) {
        out.append_n(buf, n);
    }
    return out;
}

static WStr FindClickShiftExe() {
    WStr selfPath = GetSelfPath();
    WStr siblingExe;
    if (!selfPath.empty()) {
        WStr selfDir;
        selfDir.append(selfPath.c_str());
        PathRemoveFileSpecW(selfDir.data);
        selfDir.len = wcslen(selfDir.data);
        siblingExe.append(selfDir.c_str());
        siblingExe.append(L"\\ClickShift.exe");

        // 1. Packaged Store MSIX inside WindowsApps always runs its bundled ClickShift.exe.
        if (ContainsIgnoreCase(selfDir.c_str(), L"\\WindowsApps\\") &&
            IsValidExeFile(siblingExe.c_str())) {
            return siblingExe;
        }
    }

    // 2. Active EXE registered in HKCU\Software\ClickShift\ExePath (most up-to-date portable EXE).
    WStr regExe = ReadRegString(HKEY_CURRENT_USER, L"Software\\ClickShift", L"ExePath");
    if (!regExe.empty() && IsValidExeFile(regExe.c_str())) return regExe;

    // 3. Sibling ClickShift.exe next to ClickShiftStub.exe (e.g. %LOCALAPPDATA%\ClickShift\ClickShift.exe).
    if (!siblingExe.empty() && IsValidExeFile(siblingExe.c_str())) return siblingExe;

    // 4. Startup Run key entry (IsValidExeFile rejects ClickShiftStub.exe to prevent self-recursion).
    WStr runCmd = ReadRegString(HKEY_CURRENT_USER,
                                L"Software\\Microsoft\\Windows\\CurrentVersion\\Run",
                                L"ClickShift");
    if (!runCmd.empty()) {
        WStr exe = ExtractExeFromCommand(runCmd.c_str());
        if (!exe.empty()) return exe;
    }

    // 5. Default install path in %LOCALAPPDATA%\ClickShift.
    wchar_t localApp[MAX_PATH];
    localApp[0] = 0;
    if (GetEnvironmentVariableW(L"LOCALAPPDATA", localApp, MAX_PATH) > 0) {
        WStr fallback;
        fallback.append(localApp);
        fallback.append(L"\\ClickShift\\ClickShift.exe");
        if (IsValidExeFile(fallback.c_str())) return fallback;
    }

    // 6. Latest ClickShift*.exe in %USERPROFILE%\Downloads.
    return FindLatestDownloadsExe();
}

static bool IsMutexPresent(const wchar_t* name) {
    HANDLE h = OpenMutexW(SYNCHRONIZE, FALSE, name);
    if (h) {
        CloseHandle(h);
        return true;
    }
    return false;
}

static bool LaunchProcess(const wchar_t* exe, const wchar_t* args, DWORD flags, bool hideWindow) {
    WStr cmdLine = QuoteWindowsArg(exe);
    if (args && args[0]) {
        cmdLine.push(L' ');
        cmdLine.append(args);
    }
    if (!cmdLine.data) return false;

    STARTUPINFOW si = {};
    si.cb = sizeof(si);
    if (hideWindow) {
        si.dwFlags = STARTF_USESHOWWINDOW;
        si.wShowWindow = SW_HIDE;
    }
    PROCESS_INFORMATION pi = {};
    if (!CreateProcessW(exe, cmdLine.data, nullptr, nullptr, FALSE,
                        flags, nullptr, nullptr, &si, &pi)) {
        return false;
    }
    CloseHandle(pi.hThread);
    CloseHandle(pi.hProcess);
    return true;
}

static WStr TrimWhitespace(const wchar_t* s) {
    WStr out;
    if (!s) return out;
    while (*s == L' ' || *s == L'\t' || *s == L'\r' || *s == L'\n') ++s;
    size_t n = wcslen(s);
    while (n > 0 && (s[n - 1] == L' ' || s[n - 1] == L'\t' || s[n - 1] == L'\r' || s[n - 1] == L'\n')) {
        --n;
    }
    out.append_n(s, n);
    return out;
}

}  // namespace

int WINAPI wWinMain(HINSTANCE, HINSTANCE, PWSTR lpCmdLine, int) {
    WStr arg = TrimWhitespace(lpCmdLine);

    // Mode 1: Fast Windows logon hook -> spawn detached delayed helper and exit immediately.
    // Keeps Task Manager Startup Impact at "Low" (<5 ms CPU, <150 KB Disk I/O).
    if (EqualsIgnoreCase(arg.c_str(), L"--startup")) {
        if (IsMutexPresent(L"Local\\ClickShiftDaemonActive") ||
            IsMutexPresent(L"Local\\ClickShiftStartupWait")) {
            return 0;
        }
        WStr self = GetSelfPath();
        if (self.empty()) return 0;
        LaunchProcess(
            self.c_str(),
            L"--startup-wait",
            DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP | IDLE_PRIORITY_CLASS,
            true);
        return 0;
    }

    // Mode 2: Detached silent delay helper -> waits for Windows logon to settle at 0% CPU/I/O,
    // then launches the main ClickShift daemon at BELOW_NORMAL_PRIORITY_CLASS.
    if (EqualsIgnoreCase(arg.c_str(), L"--startup-wait")) {
        HANDLE hWait = CreateMutexW(nullptr, FALSE, L"Local\\ClickShiftStartupWait");
        if (hWait && GetLastError() == ERROR_ALREADY_EXISTS) {
            CloseHandle(hWait);
            return 0;
        }
        SetPriorityClass(GetCurrentProcess(), IDLE_PRIORITY_CLASS);

        // Wait 25 seconds in 1-second slices; exit early if user already started ClickShift.
        for (int i = 0; i < 25; ++i) {
            if (IsMutexPresent(L"Local\\ClickShiftDaemonActive")) {
                if (hWait) CloseHandle(hWait);
                return 0;
            }
            Sleep(1000);
        }
        if (!IsMutexPresent(L"Local\\ClickShiftDaemonActive")) {
            WStr exe = FindClickShiftExe();
            if (!exe.empty()) {
                LaunchProcess(
                    exe.c_str(),
                    L"run --startup",
                    CREATE_NEW_PROCESS_GROUP | BELOW_NORMAL_PRIORITY_CLASS,
                    false);
            }
        }
        if (hWait) CloseHandle(hWait);
        return 0;
    }

    // Mode 3: Interactive launch (Start Menu / Windows Search / explicit CLI forwarding).
    WStr exe = FindClickShiftExe();
    if (exe.empty()) {
        MessageBoxW(nullptr,
                    L"ClickShift executable could not be found. Run ClickShift Setup again.",
                    L"ClickShift", MB_OK | MB_ICONWARNING);
        return 1;
    }

    if (LaunchProcess(exe.c_str(), arg.empty() ? nullptr : arg.c_str(),
                      CREATE_NEW_PROCESS_GROUP, false)) {
        return 0;
    }

    MessageBoxW(nullptr,
                L"ClickShift could not be started. Try opening ClickShift from your Downloads or install folder.",
                L"ClickShift", MB_OK | MB_ICONERROR);
    return 1;
}
