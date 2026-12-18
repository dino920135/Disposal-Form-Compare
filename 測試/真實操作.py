"""真的移動滑鼠、按鍵盤來操作程式（測試用）。

Windows 用 SendInput（和人操作一樣經過系統的輸入佇列），Linux（Xvfb）用 xdotool。
每個動作做完會讓畫面處理一下事件（pump），測試接著就能檢查結果。

座標是螢幕座標（Tk 的 winfo_rootx／winfo_rooty）。Windows 要在建立視窗前呼叫 dpi_aware()，
Tk 和滑鼠的座標才會一致。
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import threading
import time

WIN = sys.platform == "win32"

if WIN:
    import ctypes
    from ctypes import wintypes

    _u32 = ctypes.windll.user32
    _u32.FindWindowW.restype = wintypes.HWND
    _u32.FindWindowW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR]
    _u32.SendMessageW.restype = ctypes.c_ssize_t
    _u32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    _u32.GetMenuItemRect.argtypes = [wintypes.HWND, wintypes.HMENU, wintypes.UINT, ctypes.POINTER(wintypes.RECT)]
    _ULONG_PTR = ctypes.c_size_t

    class _MOUSE(ctypes.Structure):
        _fields_ = [("dx", wintypes.LONG), ("dy", wintypes.LONG), ("mouseData", wintypes.DWORD),
                    ("dwFlags", wintypes.DWORD), ("time", wintypes.DWORD), ("dwExtraInfo", _ULONG_PTR)]

    class _KEYB(ctypes.Structure):
        _fields_ = [("wVk", wintypes.WORD), ("wScan", wintypes.WORD), ("dwFlags", wintypes.DWORD),
                    ("time", wintypes.DWORD), ("dwExtraInfo", _ULONG_PTR)]

    class _HW(ctypes.Structure):
        _fields_ = [("uMsg", wintypes.DWORD), ("wParamL", wintypes.WORD), ("wParamH", wintypes.WORD)]

    class _U(ctypes.Union):
        _fields_ = [("mi", _MOUSE), ("ki", _KEYB), ("hi", _HW)]

    class _INPUT(ctypes.Structure):
        _fields_ = [("type", wintypes.DWORD), ("u", _U)]

    _MOVE, _ABS, _VDESK = 0x0001, 0x8000, 0x4000
    _BTN = {1: (0x0002, 0x0004), 3: (0x0008, 0x0010), 2: (0x0020, 0x0040)}  # 左、右、中：(按下, 放開)
    _KEYUP = 0x0002
    _VK = {"return": 0x0D, "space": 0x20, "tab": 0x09, "escape": 0x1B, "backspace": 0x08, "delete": 0x2E,
           "up": 0x26, "down": 0x28, "left": 0x25, "right": 0x27, "home": 0x24, "end": 0x23,
           "ctrl": 0x11, "control": 0x11, "shift": 0x10, "alt": 0x12, "minus": 0xBD}
    _VK.update({f"f{i}": 0x6F + i for i in range(1, 13)})

    def _send(*inputs):
        arr = (_INPUT * len(inputs))(*inputs)
        _u32.SendInput(len(inputs), arr, ctypes.sizeof(_INPUT))

    def _mouse(flags, x=0, y=0):
        i = _INPUT(type=0)
        i.u.mi = _MOUSE(x, y, 0, flags, 0, 0)
        return i

    def _key(vk, up=False):
        i = _INPUT(type=1)
        i.u.ki = _KEYB(vk, 0, _KEYUP if up else 0, 0, 0)
        return i

    def _vk(name):
        n = name.lower()
        if n in _VK:
            return _VK[n]
        if len(n) == 1 and (n.isalnum()):
            return ord(n.upper())
        raise ValueError(f"不認得的按鍵：{name}")

    def _move(x, y):
        vx, vy = _u32.GetSystemMetrics(76), _u32.GetSystemMetrics(77)  # 虛擬桌面左上
        vw, vh = _u32.GetSystemMetrics(78), _u32.GetSystemMetrics(79)
        _send(_mouse(_MOVE | _ABS | _VDESK, round((x - vx) * 65535 / max(1, vw - 1)),
                     round((y - vy) * 65535 / max(1, vh - 1))))

    def _down(btn):
        _send(_mouse(_BTN[btn][0]))

    def _up(btn):
        _send(_mouse(_BTN[btn][1]))

    def _keydown(name):
        _send(_key(_vk(name)))

    def _keyup(name):
        _send(_key(_vk(name), up=True))
else:
    _XDO = shutil.which("xdotool")
    _XK = {"return": "Return", "space": "space", "tab": "Tab", "escape": "Escape", "backspace": "BackSpace",
           "delete": "Delete", "up": "Up", "down": "Down", "left": "Left", "right": "Right", "home": "Home",
           "end": "End", "ctrl": "ctrl", "control": "ctrl", "shift": "shift", "alt": "alt", "minus": "minus"}

    def _x(*args):
        if not _XDO:
            raise RuntimeError("Linux 上要先安裝 xdotool（apt install xdotool）")
        subprocess.run([_XDO, *map(str, args)], check=True)

    def _xk(name):
        n = name.lower()
        return _XK.get(n, name if len(name) > 1 else n)

    def _move(x, y):
        _x("mousemove", int(x), int(y))  # 不用 --sync：游標已經在那裡時會一直等

    def _down(btn):
        _x("mousedown", btn)

    def _up(btn):
        _x("mouseup", btn)

    def _keydown(name):
        _x("keydown", _xk(name))

    def _keyup(name):
        _x("keyup", _xk(name))


def dpi_aware():
    """Windows：建立視窗前呼叫，Tk 回報的座標才是螢幕實際像素（和滑鼠一致）。"""
    if WIN:
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass


def pump(app, ms=120):
    """讓程式處理輸入事件 ms 毫秒（真的輸入要經過系統佇列，不會馬上到）。"""
    end = time.time() + ms / 1000
    while True:
        try:
            app.update()
        except Exception:
            return
        if time.time() >= end:
            return
        time.sleep(0.01)


def center(w, x=None, y=None):
    """元件上的螢幕座標：預設中心；給 x、y 就是元件內的位置。"""
    w.update_idletasks()
    return (w.winfo_rootx() + (w.winfo_width() // 2 if x is None else x),
            w.winfo_rooty() + (w.winfo_height() // 2 if y is None else y))


def move(app, x, y, ms=40):
    _move(x, y)
    pump(app, ms)


def click(app, w, x=None, y=None, button=1, mods=(), double=False, ms=150):
    """移滑鼠到元件 w 上（中心或元件內 x, y）按一下。mods：("ctrl",)、("shift",)…"""
    if not w.winfo_ismapped():
        raise AssertionError(f"要點的元件沒有顯示在畫面上：{w}")
    sx, sy = center(w, x, y)
    click_at(app, sx, sy, button, mods, double, ms)


def click_at(app, sx, sy, button=1, mods=(), double=False, ms=150):
    """在螢幕座標 (sx, sy) 按一下。"""
    move(app, sx, sy)
    for m in mods:
        _keydown(m)
    try:
        for _ in range(2 if double else 1):
            _down(button)
            if button == 3:
                # 右鍵：按下和放開都送出去之後才讓程式處理。Windows 的右鍵選單在「按下」時就開始並卡住主執行緒，
                # 若先處理按下，放開要等選單關掉才送得出去：選單開著時系統以為右鍵還按著，點選單項目會點不到
                # （選單關掉、點擊落到後面的清單）。這就是 Windows 回歸測試 03 偶爾失敗的原因。
                time.sleep(0.02)
            else:
                pump(app, 20)
            _up(button)
            pump(app, 20)
    finally:
        for m in reversed(mods):
            _keyup(m)
    pump(app, ms)


def drag(app, w, x, y, dx, dy, steps=8, ms=150):
    """在元件 w 的 (x, y) 按住左鍵，分 steps 步移動 (dx, dy) 後放開。"""
    sx, sy = center(w, x, y)
    move(app, sx, sy)
    _down(1)
    pump(app, 60)
    for k in range(1, steps + 1):
        move(app, sx + dx * k // steps, sy + dy * k // steps, 30)
    pump(app, 100)


def drag_release(app, ms=150):
    _up(1)
    pump(app, ms)


def key(app, name, mods=(), ms=120):
    """按一個鍵（送到目前有焦點的視窗）。name：a、Return、space、Tab、Escape、Down、F3…"""
    for m in mods:
        _keydown(m)
    try:
        _keydown(name)
        _keyup(name)
    finally:
        for m in reversed(mods):
            _keyup(m)
    pump(app, ms)


def type_text(app, text, ms=120):
    """打英數字（中文請用剪貼簿＋Ctrl+V）。"""
    for ch in text:
        if ch == "-":
            key(app, "minus", ms=0)
        elif ch == " ":
            key(app, "space", ms=0)
        elif ch.isupper():
            key(app, ch.lower(), mods=("shift",), ms=0)
        else:
            key(app, ch, ms=0)
    pump(app, ms)


def later(delay, fn):
    """delay 秒後在另一個執行緒做 fn（Windows 的右鍵選單會卡住主執行緒，要從外面按鍵）。"""
    t = threading.Thread(target=lambda: (time.sleep(delay), fn()), daemon=True)
    t.start()
    return t


def menu_steps(menu, index):
    """從選單最上面按幾次「↓」會到第 index 項。Windows 原生選單停用的項目也會經過；Tk（Linux）會跳過。"""
    n = 0
    for i in range(index + 1):
        if menu.type(i) in ("separator", "tearoff"):
            continue
        if not WIN and str(menu.entrycget(i, "state")) == "disabled":
            continue
        n += 1
    return n


def menu_index(menu, label_part):
    for i in range(menu.index("end") + 1):
        if menu.type(i) not in ("separator", "tearoff") and label_part in menu.entrycget(i, "label"):
            return i
    raise AssertionError(f"選單裡沒有「{label_part}」")


def _press_raw(name):
    _keydown(name)
    _keyup(name)


_pick = {}
pick_log = []  # 右鍵選單每一步的紀錄（測試失敗時印出來查原因）


def _patch_menus():
    import tkinter as tk
    if getattr(tk.Menu, "_real_input_patched", False):
        return
    orig = tk.Menu.tk_popup

    def tk_popup(self, x, y, entry=""):
        label = _pick.pop("label", None)
        if label is not None:  # 選單內容已經排好：先找到項目，再從另一個執行緒點（Windows 選單開著時主執行緒會停住）
            try:
                idx = menu_index(self, label)
                n = menu_steps(self, idx)
                pick_log.append(("popup", x, y, idx, self.entrycget(idx, "label"), self.entrycget(idx, "state"),
                                 round(time.time(), 2)))
            except AssertionError as e:
                _pick["error"] = str(e)
                idx, n = None, 0
            state = {"open": True}
            _pick["busy"] = True

            def go():
                try:
                    _choose(idx, n, state)
                finally:
                    _pick.pop("busy", None)
            if WIN:
                later(0.6, go)
            later(4.0, lambda: _dismiss(state))  # 保險：選不到時把選單關掉，測試記失敗，不要卡住
            if not WIN:  # Tk（Linux）選單：放開右鍵時滑鼠若在項目上會觸發或關掉選單；選單開在滑鼠右下一點
                x, y = x + 6, y + 6
            try:
                return orig(self, x, y, entry)
            finally:
                state["open"] = False
                if not WIN:  # Tk 自己畫的選單：選單排好後算出項目位置，真的用滑鼠點（按 ↓ 在程式忙時會漏掉）
                    self.after(400, lambda: _click_tk_item(self, idx))
        return orig(self, x, y, entry)

    tk.Menu.tk_popup = tk_popup
    tk.Menu._real_input_patched = True


def _click_tk_item(menu, idx):
    """Linux：在主執行緒算出 Tk 選單項目的螢幕位置，再從另一個執行緒真的用滑鼠點。"""
    if idx is None:
        _pick.pop("busy", None)
        _press_raw("escape")
        return
    menu.update_idletasks()
    y0 = menu.yposition(idx)
    end = menu.index("end")
    y1 = menu.yposition(idx + 1) if idx < end else menu.winfo_height()
    x = menu.winfo_rootx() + menu.winfo_width() // 2
    y = menu.winfo_rooty() + (y0 + y1) // 2

    def go():
        try:
            _move(x, y)
            time.sleep(0.15)
            _down(1)
            time.sleep(0.05)
            _up(1)
        finally:
            _pick.pop("busy", None)
    later(0, go)


def _choose(idx, n, state):
    """點選單項目。Windows：找到開著的原生選單（#32768），用 GetMenuItemRect 取得項目位置，真的用滑鼠點。
    Linux（Tk 自己畫的選單）：按 ↓ n 次再按 Enter。"""
    if idx is None:
        _press_raw("escape")
        return
    if WIN:
        # 等選單真的顯示在畫面上（程式忙時 tk_popup 會晚一點才出現；選單還沒出來就點，會點到後面的清單）
        _u32.FindWindowW.restype = wintypes.HWND
        _u32.WindowFromPoint.argtypes = [wintypes.POINT]
        _u32.WindowFromPoint.restype = wintypes.HWND
        t0 = time.time()
        while time.time() - t0 < 3.0:
            hwnd = _u32.FindWindowW("#32768", None)
            if hwnd and _u32.IsWindowVisible(hwnd):
                hmenu = _u32.SendMessageW(hwnd, 0x01E1, 0, 0)  # MN_GETHMENU
                rc = wintypes.RECT()
                if hmenu and _u32.GetMenuItemRect(None, hmenu, idx, ctypes.byref(rc)):
                    cx, cy = (rc.left + rc.right) // 2, (rc.top + rc.bottom) // 2
                    under = _u32.WindowFromPoint(wintypes.POINT(cx, cy))
                    pick_log.append(("menu", hwnd, (rc.left, rc.top, rc.right, rc.bottom), under == hwnd,
                                     round(time.time(), 2)))
                    if under == hwnd:
                        time.sleep(0.1)  # 選單動畫跑完
                        _move(cx, cy)
                        time.sleep(0.15)
                        pick_log.append(("before-click", bool(_u32.IsWindowVisible(hwnd)),
                                         _u32.WindowFromPoint(wintypes.POINT(cx, cy)) == hwnd, round(time.time(), 2)))
                        _down(1)
                        time.sleep(0.05)
                        _up(1)
                        return
            time.sleep(0.05)
        _pick["error"] = "等不到選單出現在畫面上"
    # Tk 選單出現在滑鼠下面，滑鼠停的那一項會被選起來；先把滑鼠移開，↓ 才會從第一項開始數
    _move(2, 2)
    time.sleep(0.15)
    for _ in range(n):
        _press_raw("down")
        time.sleep(0.08)
    time.sleep(0.1)
    _press_raw("return")


def _dismiss(state):
    if state.get("open"):
        _pick["error"] = "選單沒有選到項目（已自動關閉）"
        _press_raw("escape")
        time.sleep(0.3)
        if state.get("open"):
            _move(2, 2)
            _down(1)
            _up(1)


def right_click_pick(app, w, x, y, label_part, ms=600):
    """在元件 w 的 (x, y) 按右鍵，再用鍵盤（↓…Enter）選含 label_part 的選單項目。
    回傳錯誤訊息（找不到項目時），成功回傳 None。"""
    _patch_menus()
    _pick.clear()
    _pick["label"] = label_part
    click(app, w, x, y, button=3, ms=100)
    pump(app, ms)
    if WIN:
        pump(app, 400)
    if "label" in _pick:  # 按右鍵後沒有出現選單
        _pick.clear()
        return "按右鍵後沒有出現選單"
    t0 = time.time()
    while _pick.get("busy") and time.time() - t0 < 6:  # 等選單真的選完（↓ 按好幾次要一點時間）
        pump(app, 50)
    pump(app, 200)
    return _pick.pop("error", None)
