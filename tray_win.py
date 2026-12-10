# -*- coding: utf-8 -*-
"""Значок у системному треї Windows на чистому WinAPI (ctypes), без сторонніх бібліотек.

Колір значка = поточний стан, підказка = стан і час, спливаюче сповіщення при зміні,
меню: Відкрити панель / Генератор / Надіслати звіт / Вийти.
"""
import ctypes
import ctypes.wintypes as wt

user32 = ctypes.WinDLL("user32", use_last_error=True)
shell32 = ctypes.WinDLL("shell32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

LRESULT = ctypes.c_ssize_t
WNDPROC = ctypes.WINFUNCTYPE(LRESULT, wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM)

WM_DESTROY, WM_CLOSE, WM_COMMAND, WM_TIMER, WM_NULL = 0x0002, 0x0010, 0x0111, 0x0113, 0x0000
WM_APP = 0x8000
WM_TRAY = WM_APP + 1
WM_LBUTTONUP, WM_LBUTTONDBLCLK, WM_RBUTTONUP = 0x0202, 0x0203, 0x0205
NIM_ADD, NIM_MODIFY, NIM_DELETE = 0, 1, 2
NIF_MESSAGE, NIF_ICON, NIF_TIP, NIF_INFO = 0x01, 0x02, 0x04, 0x10
NIIF_INFO = 0x01
MF_STRING, MF_SEPARATOR, MF_CHECKED = 0x0000, 0x0800, 0x0008
TPM_RIGHTBUTTON, TPM_RETURNCMD, TPM_NONOTIFY = 0x0002, 0x0100, 0x0080
IMAGE_ICON, LR_LOADFROMFILE, LR_DEFAULTSIZE = 1, 0x0010, 0x0040
MB_YESNO, MB_ICONQUESTION, MB_SETFOREGROUND, MB_TOPMOST = 0x04, 0x20, 0x10000, 0x40000
IDYES = 6
ID_OPEN, ID_GEN, ID_REPORT, ID_BAT, ID_QUIT = 1, 2, 3, 4, 9


class WNDCLASSW(ctypes.Structure):
    _fields_ = [("style", wt.UINT), ("lpfnWndProc", WNDPROC), ("cbClsExtra", ctypes.c_int),
                ("cbWndExtra", ctypes.c_int), ("hInstance", wt.HINSTANCE), ("hIcon", wt.HICON),
                ("hCursor", wt.HANDLE), ("hbrBackground", wt.HBRUSH), ("lpszMenuName", wt.LPCWSTR),
                ("lpszClassName", wt.LPCWSTR)]


class NOTIFYICONDATAW(ctypes.Structure):
    _fields_ = [("cbSize", wt.DWORD), ("hWnd", wt.HWND), ("uID", wt.UINT), ("uFlags", wt.UINT),
                ("uCallbackMessage", wt.UINT), ("hIcon", wt.HICON), ("szTip", wt.WCHAR * 128),
                ("dwState", wt.DWORD), ("dwStateMask", wt.DWORD), ("szInfo", wt.WCHAR * 256),
                ("uTimeoutOrVersion", wt.UINT), ("szInfoTitle", wt.WCHAR * 64), ("dwInfoFlags", wt.DWORD),
                ("guidItem", ctypes.c_ubyte * 16), ("hBalloonIcon", wt.HICON)]


def _sig(fn, args, res):
    fn.argtypes, fn.restype = args, res


_sig(user32.DefWindowProcW, [wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM], LRESULT)
_sig(user32.RegisterClassW, [ctypes.POINTER(WNDCLASSW)], wt.ATOM)
_sig(user32.CreateWindowExW, [wt.DWORD, wt.LPCWSTR, wt.LPCWSTR, wt.DWORD, ctypes.c_int, ctypes.c_int,
                              ctypes.c_int, ctypes.c_int, wt.HWND, wt.HMENU, wt.HINSTANCE, wt.LPVOID], wt.HWND)
_sig(user32.DestroyWindow, [wt.HWND], wt.BOOL)
_sig(user32.LoadImageW, [wt.HINSTANCE, wt.LPCWSTR, wt.UINT, ctypes.c_int, ctypes.c_int, wt.UINT], wt.HANDLE)
_sig(user32.DestroyIcon, [wt.HICON], wt.BOOL)
_sig(user32.CreatePopupMenu, [], wt.HMENU)
_sig(user32.AppendMenuW, [wt.HMENU, wt.UINT, ctypes.c_size_t, wt.LPCWSTR], wt.BOOL)
_sig(user32.SetMenuDefaultItem, [wt.HMENU, wt.UINT, wt.UINT], wt.BOOL)
_sig(user32.TrackPopupMenu, [wt.HMENU, wt.UINT, ctypes.c_int, ctypes.c_int, ctypes.c_int, wt.HWND, wt.LPVOID],
     ctypes.c_int)
_sig(user32.DestroyMenu, [wt.HMENU], wt.BOOL)
_sig(user32.GetCursorPos, [ctypes.POINTER(wt.POINT)], wt.BOOL)
_sig(user32.SetForegroundWindow, [wt.HWND], wt.BOOL)
_sig(user32.PostMessageW, [wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM], wt.BOOL)
_sig(user32.SetTimer, [wt.HWND, ctypes.c_size_t, wt.UINT, wt.LPVOID], ctypes.c_size_t)
_sig(user32.KillTimer, [wt.HWND, ctypes.c_size_t], wt.BOOL)
_sig(user32.GetMessageW, [ctypes.POINTER(wt.MSG), wt.HWND, wt.UINT, wt.UINT], wt.BOOL)
_sig(user32.TranslateMessage, [ctypes.POINTER(wt.MSG)], wt.BOOL)
_sig(user32.DispatchMessageW, [ctypes.POINTER(wt.MSG)], LRESULT)
_sig(user32.PostQuitMessage, [ctypes.c_int], None)
_sig(user32.MessageBoxW, [wt.HWND, wt.LPCWSTR, wt.LPCWSTR, wt.UINT], ctypes.c_int)
_sig(user32.RegisterWindowMessageW, [wt.LPCWSTR], wt.UINT)
_sig(shell32.Shell_NotifyIconW, [wt.DWORD, ctypes.POINTER(NOTIFYICONDATAW)], wt.BOOL)
_sig(kernel32.GetModuleHandleW, [wt.LPCWSTR], wt.HMODULE)


class Tray:
    def __init__(self, icons, get_state, on_open, on_toggle_gen, on_send_report, on_quit, logger=None,
                 on_toggle_bat=None, get_message=None):
        self.icon_paths = icons          # {код стану: шлях до .ico}
        self.get_state = get_state       # -> {"code", "tip", "generator", "label"}
        self.on_open = on_open
        self.on_toggle_gen = on_toggle_gen
        self.on_send_report = on_send_report
        self.on_quit = on_quit
        self.on_toggle_bat = on_toggle_bat
        self.get_message = get_message   # -> (заголовок, текст) або None – довільні сповіщення
        self.log = logger
        self.hwnd = None
        self.hicons = {}
        self._last = None
        self._taskbar_created = -1
        self._proc = WNDPROC(self._wndproc)  # тримаємо посилання, інакше GC зламає вікно

    # ---------- службове
    def _safe(self, fn, *a):
        try:
            fn(*a)
        except Exception:
            if self.log:
                self.log.exception("Трей: помилка дії")

    def _nid(self, flags):
        nid = NOTIFYICONDATAW()
        nid.cbSize = ctypes.sizeof(NOTIFYICONDATAW)
        nid.hWnd = self.hwnd
        nid.uID = 1
        nid.uFlags = flags
        return nid

    def _apply(self, msg, st, balloon=None):
        nid = self._nid(NIF_MESSAGE | NIF_ICON | NIF_TIP | (NIF_INFO if balloon else 0))
        nid.uCallbackMessage = WM_TRAY
        nid.hIcon = self.hicons.get(st["code"]) or self.hicons.get("UNKNOWN")
        nid.szTip = st["tip"][:127]
        if balloon:
            nid.szInfoTitle = balloon[0][:63]
            nid.szInfo = balloon[1][:255]
            nid.dwInfoFlags = NIIF_INFO
        shell32.Shell_NotifyIconW(msg, ctypes.byref(nid))

    def _refresh(self, force=False):
        try:
            st = self.get_state()
        except Exception:
            return
        key = (st["code"], st["tip"])
        if not force and key == self._last:
            return
        balloon = None
        if self._last is not None and self._last[0] != st["code"]:
            balloon = (st["label"], st["tip"].split("\n")[-1])
        self._last = key
        self._apply(NIM_ADD if force else NIM_MODIFY, st, balloon)

    def _menu(self):
        st = self.get_state()
        h = user32.CreatePopupMenu()
        user32.AppendMenuW(h, MF_STRING, ID_OPEN, "Відкрити панель")
        user32.AppendMenuW(h, MF_SEPARATOR, 0, None)
        user32.AppendMenuW(h, MF_STRING | (MF_CHECKED if st["generator"] else 0), ID_GEN,
                           "Працюємо від генератора")
        if self.on_toggle_bat:
            user32.AppendMenuW(h, MF_STRING | (MF_CHECKED if st.get("backup") == "BATTERY" else 0), ID_BAT,
                               "Працюємо " + st.get("battery_label", "від EcoFlow").lower())
        user32.AppendMenuW(h, MF_STRING, ID_REPORT, "Надіслати тижневий звіт")
        user32.AppendMenuW(h, MF_SEPARATOR, 0, None)
        user32.AppendMenuW(h, MF_STRING, ID_QUIT, "Вийти")
        user32.SetMenuDefaultItem(h, ID_OPEN, 0)
        pt = wt.POINT()
        user32.GetCursorPos(ctypes.byref(pt))
        user32.SetForegroundWindow(self.hwnd)
        cmd = user32.TrackPopupMenu(h, TPM_RIGHTBUTTON | TPM_RETURNCMD | TPM_NONOTIFY,
                                    pt.x, pt.y, 0, self.hwnd, None)
        user32.PostMessageW(self.hwnd, WM_NULL, 0, 0)
        user32.DestroyMenu(h)
        if cmd == ID_OPEN:
            self._safe(self.on_open)
        elif cmd == ID_GEN:
            q = "Генератор вимкнули?" if st["generator"] else "Позначити, що офіс працює від генератора?"
            if self._ask(q):
                self._safe(self.on_toggle_gen)
                self._refresh()
        elif cmd == ID_BAT:
            on = st.get("backup") == "BATTERY"
            name = st.get("battery_label", "від EcoFlow").lower()
            q = f"Офіс більше не працює {name}?" if on else f"Позначити, що офіс працює {name}?"
            if self._ask(q):
                self._safe(self.on_toggle_bat)
                self._refresh()
        elif cmd == ID_REPORT:
            if self._ask("Надіслати тижневий звіт отримувачам з налаштувань?"):
                self._safe(self.on_send_report)
        elif cmd == ID_QUIT:
            if self._ask("Зупинити моніторинг світла?\n\nПоки програма вимкнена, "
                         "у журналі буде «Моніторинг не працював»."):
                user32.DestroyWindow(self.hwnd)

    def _ask(self, text):
        return user32.MessageBoxW(self.hwnd, text, "Моніторинг світла",
                                  MB_YESNO | MB_ICONQUESTION | MB_SETFOREGROUND | MB_TOPMOST) == IDYES

    # ---------- віконна процедура
    def _wndproc(self, hwnd, msg, wparam, lparam):
        try:
            if msg == WM_TRAY:
                ev = lparam & 0xFFFF
                if ev == WM_RBUTTONUP:
                    self._menu()
                elif ev == WM_LBUTTONDBLCLK:
                    self._safe(self.on_open)
                return 0
            if msg == WM_TIMER:
                self._refresh()
                if self.get_message:
                    m = self.get_message()
                    if m:
                        st = self.get_state()
                        self._apply(NIM_MODIFY, st, m)
                return 0
            if msg == self._taskbar_created:  # Провідник перезапустився – повертаємо значок
                self._last = None
                self._refresh(force=True)
                return 0
            if msg == WM_DESTROY:
                user32.KillTimer(hwnd, 1)
                shell32.Shell_NotifyIconW(NIM_DELETE, ctypes.byref(self._nid(0)))
                for h in self.hicons.values():
                    if h:
                        user32.DestroyIcon(h)
                self._safe(self.on_quit)
                user32.PostQuitMessage(0)
                return 0
        except Exception:
            if self.log:
                self.log.exception("Трей: помилка обробки повідомлення")
        return user32.DefWindowProcW(hwnd, msg, wparam, lparam)

    # ---------- запуск / зупинка
    def run(self):
        hinst = kernel32.GetModuleHandleW(None)
        wc = WNDCLASSW()
        wc.lpfnWndProc = self._proc
        wc.hInstance = hinst
        wc.lpszClassName = "PowerMonitorTrayWindow"
        user32.RegisterClassW(ctypes.byref(wc))
        self.hwnd = user32.CreateWindowExW(0, wc.lpszClassName, "Power Monitor", 0, 0, 0, 0, 0,
                                           None, None, hinst, None)
        if not self.hwnd:
            raise OSError(f"CreateWindowExW: {ctypes.get_last_error()}")
        self._taskbar_created = user32.RegisterWindowMessageW("TaskbarCreated")
        for code, path in self.icon_paths.items():
            self.hicons[code] = user32.LoadImageW(None, path, IMAGE_ICON, 0, 0, LR_LOADFROMFILE | LR_DEFAULTSIZE)
        self._refresh(force=True)
        user32.SetTimer(self.hwnd, 1, 3000, None)
        msg = wt.MSG()
        while user32.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
            user32.TranslateMessage(ctypes.byref(msg))
            user32.DispatchMessageW(ctypes.byref(msg))

    def stop(self):
        if self.hwnd:
            user32.PostMessageW(self.hwnd, WM_CLOSE, 0, 0)


if __name__ == "__main__":  # швидка перевірка: python tray_win.py
    import os
    import sys
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from power_monitor import ensure_icons
    state = {"gen": False}
    Tray(ensure_icons(),
         lambda: {"code": "GENERATOR" if state["gen"] else "GRID", "tip": "Тест трею\nСвітло є",
                  "generator": state["gen"], "label": "Тест"},
         on_open=lambda: print("open"), on_toggle_gen=lambda: state.update(gen=not state["gen"]),
         on_send_report=lambda: print("report"), on_quit=lambda: print("quit")).run()
