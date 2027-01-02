#ifdef _WIN32
#include <windows.h>

static BOOL g_dark_mode = TRUE;

typedef HRESULT (WINAPI *pfnDwmSetWindowAttribute)(HWND, DWORD, LPCVOID, DWORD);

typedef struct IconWindowSearch {
    DWORD pid;
    HWND hwnd;
} IconWindowSearch;

/* Must match show_title() in src/presenter.blood. */
static const wchar_t SHOW_TITLE[] = L"Blood Office Slide Show";

static BOOL is_show_window(HWND hwnd) {
    wchar_t title[64];
    return GetWindowTextW(hwnd, title, 64) > 0 && lstrcmpW(title, SHOW_TITLE) == 0;
}

static BOOL CALLBACK find_process_window(HWND hwnd, LPARAM lparam) {
    IconWindowSearch *search = (IconWindowSearch *)lparam;
    DWORD pid = 0;
    GetWindowThreadProcessId(hwnd, &pid);
    if (pid != search->pid) return TRUE;
    if (!IsWindowVisible(hwnd)) return TRUE;
    if (GetWindow(hwnd, GW_OWNER) != NULL) return TRUE;
    if (is_show_window(hwnd)) return TRUE;
    search->hwnd = hwnd;
    return FALSE;
}

static HWND find_main_hwnd(void) {
    IconWindowSearch search;
    search.pid = GetCurrentProcessId();
    search.hwnd = NULL;
    EnumWindows(find_process_window, (LPARAM)&search);
    return search.hwnd;
}

static BOOL CALLBACK find_show_window(HWND hwnd, LPARAM lparam) {
    IconWindowSearch *search = (IconWindowSearch *)lparam;
    DWORD pid = 0;
    GetWindowThreadProcessId(hwnd, &pid);
    if (pid != search->pid || !is_show_window(hwnd)) return TRUE;
    search->hwnd = hwnd;
    return FALSE;
}

typedef struct ScreenSearch {
    HMONITOR taken;
    RECT area;
    BOOL found;
} ScreenSearch;

static BOOL CALLBACK find_other_screen(HMONITOR screen, HDC dc, LPRECT area, LPARAM lparam) {
    ScreenSearch *search = (ScreenSearch *)lparam;
    (void)dc;
    if (screen == search->taken) return TRUE;
    search->area = *area;
    search->found = TRUE;
    return FALSE;
}

/* Moves the show window to a screen the editor is not on. Returns 0 when there is none. */
int blood_office_show_on_other_screen(void) {
    IconWindowSearch show = { GetCurrentProcessId(), NULL };
    ScreenSearch screen = { NULL, { 0, 0, 0, 0 }, FALSE };
    HWND editor = find_main_hwnd();
    EnumWindows(find_show_window, (LPARAM)&show);
    if (editor == NULL || show.hwnd == NULL) return 0;
    screen.taken = MonitorFromWindow(editor, MONITOR_DEFAULTTONEAREST);
    EnumDisplayMonitors(NULL, NULL, find_other_screen, (LPARAM)&screen);
    if (!screen.found) return 0;
    return SetWindowPos(show.hwnd, NULL, screen.area.left + 40, screen.area.top + 40, 0, 0,
                        SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE) ? 1 : 0;
}

static void apply_dwm_theme(HWND hwnd, BOOL dark) {
    if (!hwnd) return;
    HMODULE dwm = LoadLibraryW(L"dwmapi.dll");
    if (dwm) {
        pfnDwmSetWindowAttribute fn = (pfnDwmSetWindowAttribute)(void *)GetProcAddress(dwm, "DwmSetWindowAttribute");
        if (fn) {
            BOOL val = dark ? TRUE : FALSE;
            COLORREF cap = dark ? 0x00000000 : 0x00FFFFFF;
            COLORREF txt = dark ? 0x00FFFFFF : 0x00000000;
            fn(hwnd, 20, &val, sizeof(val));
            fn(hwnd, 19, &val, sizeof(val));
            fn(hwnd, 35, &cap, sizeof(cap));
            fn(hwnd, 36, &txt, sizeof(txt));
        }
        FreeLibrary(dwm);
    }
    SetWindowPos(hwnd, NULL, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
    RedrawWindow(hwnd, NULL, NULL, RDW_FRAME | RDW_INVALIDATE | RDW_UPDATENOW);
}

static DWORD WINAPI install_icon_thread(LPVOID param) {
    (void)param;
    HINSTANCE instance = GetModuleHandleW(NULL);
    HICON big = (HICON)LoadImageW(instance, MAKEINTRESOURCEW(1), IMAGE_ICON,
                                  GetSystemMetrics(SM_CXICON), GetSystemMetrics(SM_CYICON), LR_DEFAULTCOLOR);
    HICON small = (HICON)LoadImageW(instance, MAKEINTRESOURCEW(1), IMAGE_ICON,
                                    GetSystemMetrics(SM_CXSMICON), GetSystemMetrics(SM_CYSMICON), LR_DEFAULTCOLOR);
    for (int attempt = 0; attempt < 400; ++attempt) {
        HWND hwnd = find_main_hwnd();
        if (hwnd != NULL) {
            if (big != NULL) SendMessageW(hwnd, WM_SETICON, ICON_BIG, (LPARAM)big);
            if (small != NULL) SendMessageW(hwnd, WM_SETICON, ICON_SMALL, (LPARAM)small);
            apply_dwm_theme(hwnd, g_dark_mode);
            return 0;
        }
        Sleep(25);
    }
    return 0;
}

void blood_office_install_window_icon(void) {
    HANDLE thread = CreateThread(NULL, 0, install_icon_thread, NULL, 0, NULL);
    if (thread != NULL) CloseHandle(thread);
}

void blood_office_set_dark_titlebar(int dark) {
    g_dark_mode = dark ? TRUE : FALSE;
    HWND hwnd = find_main_hwnd();
    if (hwnd != NULL) {
        apply_dwm_theme(hwnd, g_dark_mode);
    }
}
#else
void blood_office_install_window_icon(void) {}
void blood_office_set_dark_titlebar(int dark) { (void)dark; }
int blood_office_show_on_other_screen(void) { return 0; }
#endif

#ifndef __APPLE__
void blood_office_zoom_window(void) {}
#endif
