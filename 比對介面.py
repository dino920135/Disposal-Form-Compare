"""報廢需求單比對 — 視窗介面。

整套報廢流程：
  ① 第一輪檢查：辨識需求單，和清冊比對（登錄系統前先找出填錯的、已報廢過的）
  ② 登錄系統：複製登錄清單給財產系統的書籤；登錄不了的把結果貼回來，標成「無法登錄」
  ③ 下載殘值處理清冊：從系統下載物品殘值處理清冊 PDF，按「選擇殘值處理清冊…」選它
  ④ 第二輪比對：和殘值處理清冊、清冊比對
辨識結果會暫存，第二輪不用重新辨識。檢查後可把判斷錯誤的欄位或整頁標記為「已確認無誤」，
紀錄會保存，下次執行自動沿用。全部在本機執行。
"""
from __future__ import annotations

import ctypes
import datetime as dt
import json
import os
import queue
import shutil
import sys
import threading
import time
import traceback
from collections import OrderedDict
import tkinter as tk
import tkinter.font  # noqa: F401  （tk.font 需要先匯入）
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from PIL import Image, ImageDraw, ImageFont, ImageTk

import 報廢比對 as core
import 柔和主題 as soft
import 標籤 as labels
import 排序引導 as sorter
import 列印 as printing

VERSION = "1.6a"  # 版本：發佈檔（zip、Actions 下載）名稱的後綴「_v0.1」，視窗標題也會顯示

OK, DIFF, CHECK, CONFIRMED, EXCLUDED, FIXED, NOTREG, REDUCED, ATTACH = (
    core.OK, core.DIFF, core.CHECK, core.CONFIRMED, core.EXCLUDED, core.FIXED, core.NOTREG, core.REDUCED, core.ATTACH)
SKIPPED = core.SKIPPED
ALL = (*core.STATUSES, *SKIPPED)
# 霧藍柔和極簡配色（柔和主題.py）：灰藍底、白色圓角卡片、主色藍只用在主要按鈕與目前位置，其他顏色只表示狀態
_P = soft.P
BG_APP = _P["bg"]        # 視窗底色
SURFACE = _P["surface"]  # 卡片
TEXT = _P["text"]
TEXT2 = _P["text2"]      # 次要文字
SEP = _P["border"]       # 分隔線、卡片邊框
FILL = _P["subtle"]      # 卡片裡的淺底區塊
ACCENT = _P["primary"]
ACCENT_DOWN = soft.darken(ACCENT, .1)
ACCENT_SOFT = _P["sel"]  # 選取的列
GREEN, RED, ORANGE, PURPLE = _P["ok"], _P["bad"], _P["chk"], "#6F3A93"
GREEN_DOT = _P["ok_box"]
LINE = "#C9D2DE"         # 步驟之間的線、未完成的圓圈
# 已確認無誤、已修改和「一致」同樣用綠色，畫面比較單純；文字仍會標示狀態，前面加符號（不只靠顏色分辨）
FG = {OK: GREEN, DIFF: RED, CHECK: ORANGE, CONFIRMED: GREEN, FIXED: GREEN, EXCLUDED: "#566170", NOTREG: PURPLE,
      REDUCED: "#2C6670", ATTACH: "#6B6355"}
BG = {OK: _P["ok_bg"], DIFF: _P["bad_bg"], CHECK: _P["chk_bg"], CONFIRMED: _P["ok_bg"], FIXED: _P["ok_bg"],
      EXCLUDED: "#E8ECF1", NOTREG: "#F1E8F7", REDUCED: "#DDEFF0", ATTACH: "#EEEBE4", "running": "#E6EDFB"}
SYM = {OK: "✓", DIFF: "✕", CHECK: "?", CONFIRMED: "✓", FIXED: "✓", EXCLUDED: "—", NOTREG: "⊘", REDUCED: "⊖", ATTACH: "↳",
       "running": "…"}


def sym(res):
    """狀態前面加符號：✓ 一致、✕ 不一致、? 需確認（色弱也分得出來）。"""
    return f"{SYM[res]} {res}" if res in SYM else res
# 清單、欄位表的列：沒問題的列維持白底，只有要處理的列上色，一眼就看到
ROW_BG = {**{k: soft.mix(v, SURFACE, .35) for k, v in BG.items()}, OK: SURFACE, CONFIRMED: SURFACE, FIXED: SURFACE}
ROW_FG = {**FG, OK: TEXT, CONFIRMED: GREEN, FIXED: GREEN}
BOX_RGB = {OK: soft.rgb(_P["ok_box"]), DIFF: soft.rgb(_P["bad_box"]), CHECK: soft.rgb(_P["chk_box"]),
           CONFIRMED: soft.rgb(_P["ok_box"]), FIXED: soft.rgb(_P["ok_box"])}
BOX_OK, BOX_EMPTY = "☑", "☐"  # 已修改欄的勾選框
UI_FONT = "Microsoft JhengHei UI"
# 步驟：（名稱、步驟條上的預設短字、說明）
STEPS = [
    ("第一輪檢查", "辨識、和清冊比對", "辨識需求單，和清冊比對。填錯的先改紙本；已報廢過的標「無法登錄」。"),
    ("登錄系統", "複製清單、貼回結果", "複製登錄清單，到財產系統用書籤批次登錄；登錄不了的，把書籤的結果貼回來。"),
    ("查當時單號", "減損中、已減損的", "系統勾不上（減損中）和清冊上已減損的品項：用書籤查當時的殘值處理清冊單號，查完貼回來。"),
    ("下載殘值處理清冊", "選擇檔案", "從財產系統下載殘值處理清冊 PDF，按「選擇殘值處理清冊…」選它。"),
    ("第二輪比對", "和已登錄的品項對", "確認殘值處理清冊上的品項和已登錄的一致（編號、分號），看有沒有登錄錯或漏掉。"),
]

# 每一步的小步驟（按步驟面板的「ⓘ 步驟說明」，彈出 a、b、c…）
SUBSTEPS = [
    ["選需求單掃描 PDF（按住 Ctrl 可以選好幾個，或選整個資料夾）、清冊 Excel；點檔名可以換",
     "按「開始檢查」，等辨識、比對完",
     "按「開始審核」一頁一頁處理：填錯的改紙本按「已修改」，程式判斷錯按「整頁無異常」，沒讀到編號按「手動填寫」",
     "系統登錄不了（之前報廢過）的按「無法登錄」"],
    ["按「複製登錄清單」",
     "到「{k}帳務異動登錄」建好減損異動單，點書籤按「從剪貼簿貼上」，選處理方式",
     "明細按「新增」→ 書籤按「開始批次登錄」→ 做完按「複製結果」",
     "回到程式按「是」匯入登錄結果（或按「貼上登錄結果…」）"],
    ["按「複製/貼上查詢清單…」",
     "到「{k}管理 › 異動單列表（入帳/取消入帳）」，點書籤按「從剪貼簿貼上」→「開始查詢」",
     "查完按書籤的「複製結果」，回到程式匯入"],
    ["從財產系統下載{k}殘值處理清冊 PDF",
     "按「選擇殘值處理清冊…」選下載的 PDF（可以選好幾個，或按「選擇資料夾…」）"],
    ["按「開始比對」",
     "按「開始審核」：已登錄卻不在殘值處理清冊上的是不一致；殘值處理清冊上有、沒有對到的列在「殘值處理清冊未對應」",
     "按「紙本排序…」，照殘值處理清冊的順序排紙本",
     "要印紙本：按「列印殘值處理清冊…」（A4 橫向、雙面、彩色都設好了）",
     "按「開啟報表」看結果"],
]


def substeps_text(i, kind="物品"):
    """kind：這批是財產還是物品（系統的頁面名稱不同）。"""
    return "\n".join(f"{chr(ord('a') + k)}.\u00a0{t.replace('{k}', kind or '物品')}" for k, t in enumerate(SUBSTEPS[i]))


KIND_AUTO = "自動判斷"  # 「這批的資訊」類別：沒指定時依清冊判斷


# 可自訂快捷鍵的動作：(名稱, 預設鍵)。設定存在 介面設定.json
ACTIONS = {
    "prev": ("上一筆待處理（包含剛處理過的）", "w"),
    "next": ("下一筆未處理", "s"),
    "fixed": ("已修改（紙本已改好）", "a"),
    "page_ok": ("整頁無異常", "d"),
    "correct": ("更正編號／分號（沒讀到的頁：手動填寫）", "e"),
    "notreg": ("無法登錄", "n"),
}
# 「查清冊」下面列出的資料
FIND_FIELDS = ("名稱", "狀態", "廠牌", "型式", "單價", "保管人", "保管單位", "購置日期", "入帳日期", "可報廢日期", "這次的需求單")
# 在預覽圖上按住拖移：方向 → 動作
GESTURE_ACTIONS = {"fixed": "已修改", "field_ok": "欄位無異常", "page_ok": "整頁無異常", "unmark": "取消標記",
                   "correct": "更正編號／分號", "notreg": "無法登錄", "none": "（不做事）"}
GESTURE_DEFAULT = {"up": "fixed", "down": "field_ok", "left": "unmark", "right": "page_ok"}
GESTURE_MIN = 40  # 拖超過幾像素才算


class Spinner(tk.Canvas):
    """旋轉的圓環（辨識中）。start() 開始轉、stop() 停下並清空。"""

    def __init__(self, master, size=16, bg=None, color=None):
        super().__init__(master, width=size, height=size, bg=bg or BG_APP, highlightthickness=0)
        self.size, self.color, self.angle, self.job = size, color or ACCENT, 90, None

    def start(self):
        if self.job is None:
            self._tick()

    def stop(self):
        if self.job is not None:
            self.after_cancel(self.job)
            self.job = None
        self.delete("all")

    def _tick(self):
        self.delete("all")
        p, s = 2, self.size - 2
        self.create_oval(p, p, s, s, outline=LINE, width=2)
        self.create_arc(p, p, s, s, start=self.angle, extent=110, style="arc", outline=self.color, width=2)
        self.angle = (self.angle - 24) % 360
        self.job = self.after(50, self._tick)


class _Multi:
    """同一個資訊顯示在好幾個地方（例如殘值處理清冊資料夾的檔案數）：configure 一次全部更新。"""

    def __init__(self, *widgets):
        self.widgets = widgets

    def configure(self, **kw):
        for w in self.widgets:
            w.configure(**kw)

    def cget(self, key):
        return self.widgets[0].cget(key)


MIN_ZOOM, MAX_ZOOM = 0.5, 4.0   # 預覽圖 Ctrl+滾輪縮放範圍（相對符合寬度）
MAX_PREVIEW_PX = 4400           # 放大後預覽圖最寬幾像素（太大會慢）
CROP_MAX_H = 110                # 欄位放大圖最高幾像素
CROP_SMALL_H = 72               # 空間不夠時（小螢幕、欄位表展開）原圖區的高度
TABLE_MIN_ROWS = 5              # 欄位表展開時至少看得到幾列
PREVIEW_MIN_H = 120             # 預覽圖最矮幾像素
LAYOUT_FILE = core.LAYOUT_FILE  # 分隔線位置、資料夾設定有沒有展開
# 欄位表排序：有問題的排前面
FIELD_ORDER = {DIFF: 0, CHECK: 1, CONFIRMED: 2, FIXED: 2, OK: 3}


# ---------- 防抖：亂按、按住不放時同一個動作只算一次
DEBOUNCE_MS = 250  # 同一個按鈕／快捷鍵在這段時間內再按，不算


class _Button(ttk.Button):
    """按鈕：DEBOUNCE_MS 內連按只算一次（連點兩下不會做兩次）。"""

    def __init__(self, master=None, **kw):
        self._last_hit = 0.0
        if "command" in kw:
            kw["command"] = self._wrap(kw["command"])
        super().__init__(master, **kw)

    def _wrap(self, fn):
        if not callable(fn):
            return fn

        def run(*a):
            now = time.monotonic()
            if now - self._last_hit < DEBOUNCE_MS / 1000:
                return None
            self._last_hit = now
            return fn(*a)
        return run

    def configure(self, cnf=None, **kw):
        if "command" in kw:
            kw["command"] = self._wrap(kw["command"])
        return super().configure(cnf, **kw)

    config = configure


ttk.Button = _Button  # 這個程式裡的 ttk.Button 都用有防抖的


def _short_name(name, n=28):
    """太長的檔名中間用「…」省略（完整路徑在提示裡）。"""
    return name if len(name) <= n else name[:n - 10] + "…" + name[-9:]


PATH_SEP = "|"  # 需求單掃描、清冊可以選好幾個檔案或資料夾，存成一個字串用「|」隔開（Windows 檔名不能有「|」）


def _parts(value):
    """路徑字串拆成各個檔案或資料夾。"""
    return [Path(s.strip()) for s in str(value).split(PATH_SEP) if s.strip()]


def _paths_text(value):
    """提示裡顯示的完整路徑：一行一個。"""
    return "\n".join(map(str, _parts(value))) or "（還沒選）"


class Tooltip:
    """滑鼠停在元件上一下，顯示說明（text 可以是函式，顯示時才取值）。"""

    def __init__(self, widget, text, delay=500):
        self.w, self.text, self.delay, self.tip, self.job = widget, text, delay, None, None
        widget.bind("<Enter>", self._enter, add="+")
        widget.bind("<Leave>", self._leave, add="+")
        widget.bind("<ButtonPress>", self._leave, add="+")

    def _enter(self, _e):
        self._leave()
        self.job = self.w.after(self.delay, self._show)

    def _leave(self, _e=None):
        if self.job:
            self.w.after_cancel(self.job)
            self.job = None
        if self.tip:
            self.tip.destroy()
            self.tip = None

    def _show(self):
        self.job = None
        text = self.text() if callable(self.text) else self.text
        if not text:
            return
        self.tip = tk.Toplevel(self.w)
        self.tip.wm_overrideredirect(True)
        self.tip.geometry(f"+{self.w.winfo_rootx() + 8}+{self.w.winfo_rooty() + self.w.winfo_height() + 4}")
        tk.Label(self.tip, text=text, bg=SURFACE, fg=TEXT, relief="solid", bd=1, font=(UI_FONT, 9),
                 justify="left", padx=6, pady=3).pack()


_FONTS = {}


def _font(size):
    """預覽圖上的字（同一個大小只載入一次）。"""
    if size not in _FONTS:
        _FONTS[size] = _load_font(size)
    return _FONTS[size]


def _load_font(size):
    for name in ("msjh.ttc", "msjhbd.ttc", "mingliu.ttc"):
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            pass
    return ImageFont.load_default()


def fmt_secs(s):
    s = int(s)
    return f"{s // 60}:{s % 60:02d}"


# ---------------------------------------------------------------- 背景工作


class RegisterCache:
    """清冊不常變：程式一開就在背景預先載入，比對時直接用。
    用檔名＋修改時間＋大小判斷，清冊檔案換了或改過才重新讀。比對時清冊只讀不改，可以重複使用。"""

    class _Load:
        def __init__(self, key):
            self.key, self.value, self.error = key, None, None
            self.done = threading.Event()

    def __init__(self, on_loaded):
        self.lock = threading.Lock()
        self.cur = None
        self.on_loaded = on_loaded  # 在背景執行緒呼叫 (key, value, error)

    @staticmethod
    def signature(files):
        sig = []
        for p in files:
            try:
                st = p.stat()
                sig.append((str(p), st.st_mtime_ns, st.st_size))
            except OSError:
                sig.append((str(p), 0, 0))
        return tuple(sig)

    def preload(self, files):
        """開始在背景讀（同樣的檔案已經讀好或正在讀就不重讀）。回傳這次的載入紀錄。"""
        key = self.signature(files)
        with self.lock:
            if self.cur is not None and self.cur.key == key:
                return self.cur
            ld = self.cur = self._Load(key)
        if not files:  # 沒有清冊：不用讀
            ld.done.set()
            return ld

        def run():
            try:
                ld.value = core.load_register(files)
            except Exception as e:  # 讀不了（例如檔案壞掉）：下次再試
                ld.error = e
                with self.lock:
                    if self.cur is ld:
                        self.cur = None
            ld.done.set()
            self.on_loaded(key, ld.value, ld.error)

        threading.Thread(target=run, daemon=True).start()
        return ld

    def get(self, files):
        """比對用（在背景執行緒呼叫）：已經預先載入好就直接回傳，還在讀就等它讀完。"""
        ld = self.preload(files)
        ld.done.wait()
        if ld.error is not None:
            raise ld.error
        return ld.value

    def current(self):
        with self.lock:
            return self.cur


def worker(first_round, form_files, ledger_files, register_files, ov: core.Overrides,
           stop: threading.Event, q: queue.Queue, reg_cache: "RegisterCache | None" = None):
    """在背景執行緒跑辨識與比對；用 queue 把進度送回畫面。報表由畫面端產生（要套用人工確認）。
    first_round=True 時不讀殘值處理清冊、只和清冊比對。辨識過的掃描檔直接用暫存，不重新辨識。"""
    try:
        ledger, empty = None, []
        if not first_round:
            ledger = []
            for p in ledger_files:
                got = core.read_ledger(p)
                if not got:
                    empty.append(p)  # 讀不到品項：格式可能不同（畫面上提示，可以複製遮掉內容的結構）
                ledger += got
        # 沒有清冊時是 None：入帳日期不比對。清冊通常在開程式時已經預先載入好了
        register = reg_cache.get(register_files) if reg_cache else core.load_register(register_files)
        q.put(("ledger", None if ledger is None else len(ledger), len(register) if register is not None else None, empty))

        # 每份掃描檔：完整暫存、上次辨識到一半的頁、要辨識的文件（打不開的檔案記成一頁「辨識失敗」，不中斷整批）
        plan = [(p, *core.open_forms(p)) for p in form_files]

        def n_pages(cached, doc):
            return len(cached) if cached is not None else (doc.page_count if doc is not None else 1)
        q.put(("file_pages", {p.name: n_pages(c, d) for p, _k, c, _done, d, _e in plan}))
        q.put(("total", sum(n_pages(c, d) for _p, _k, c, _done, d, _e in plan),
               sum(len(c) if c is not None else len(done) for _p, _k, c, done, _d, _e in plan)))

        matcher = core.Matcher(ledger, register, ov=ov)

        last_main = {}  # 每個檔案前一張需求單的頁碼（附頁歸到這一張）

        def finish(idx, f, name, pno):
            """比對一頁；分號寫一段的拆成每一件，各佔清單一列。回傳這頁佔了幾列。"""
            kids = core.expand_forms([f], ov)
            if ov is not None and all(ov.is_attach(c) for c in kids):
                for c in kids:
                    c.attach_to = last_main.get(c.file, 0)
            else:
                last_main[f.file] = f.page
            for k, c in enumerate(kids):
                if k:  # 第 2 件起：清單多一列（共用這頁的掃描圖）
                    page_start(idx + k, name, pno, f.preview)
                if c is not f:
                    ov.apply_correction(c)  # 某一件自己的更正
                row, det = core.skip_row(c, ov), []
                if row is None:
                    row, det = matcher.check(c)
                q.put(("page_done", idx + k, row, det, k == len(kids) - 1))  # 最後一件才算完成一頁
            return len(kids)

        started = set()  # 已經送過 page_start 的 idx

        def page_start(i, name, pno, img):
            started.add(i)
            q.put(("page_start", i, name, pno, img))

        idx = 0
        for p, key, cached, done, doc, err in plan:
            if cached is not None:
                for f in cached:
                    if stop.is_set():
                        q.put(("stopped",))
                        return
                    page_start(idx, p.name, f.page, f.preview)
                    idx += finish(idx, f, p.name, f.page)
                continue
            if doc is None:  # 檔案打不開
                f = core.failed_page(p.name, 1, f"檔案打不開：{err}")
                page_start(idx, p.name, 1, None)
                idx += finish(idx, f, p.name, 1)
                continue
            results = []
            for pno in range(1, doc.page_count + 1):
                if stop.is_set():
                    q.put(("stopped",))
                    return
                f = done.get(pno)
                if f is not None:  # 上次中斷前已經辨識好
                    page_start(idx, p.name, pno, f.preview)
                else:
                    # 一頁出錯只標記這頁（需確認），其他頁照常辨識；辨識好的每頁馬上存，中斷後可以接著做
                    f = core.safe_process_page(
                        doc, pno, p.name,
                        on_render=lambda img, i=idx, n=p.name, pg=pno: page_start(i, n, pg, img))
                    if idx not in started:  # 連影像都轉不出來，沒送過 page_start
                        page_start(idx, p.name, pno, f.preview)
                    core.save_page_cache(key, f)
                results.append(f)
                idx += finish(idx, f, p.name, pno)
            core.save_cached_forms(p, results, key)

        unmatched = [it for it in (ledger or []) if not it.matched_by]
        q.put(("done", ledger, unmatched, core.ledger_self_check(ledger or []), register))
    except core.OcrUnavailable as e:
        q.put(("error", str(e)))
    except Exception:
        q.put(("error", traceback.format_exc()))


# ---------------------------------------------------------------- 畫面


def gesture_layouts(dirs, w, h, gap=4):
    """拖移選項排成一組的幾種排法，由好到差：十字（上／左右／下）、兩排（預覽很矮時）、一直行（預覽很窄時）。
    每種是 ({方向: (x, y)}, 整組寬, 整組高)，每個選項都是 w×h。"""
    def grid(rows):
        rows = [r for r in ([k for k in r if k in dirs] for r in rows) if r]
        total = max(len(r) for r in rows) * (w + gap) - gap
        cells = {}
        for i, r in enumerate(rows):
            x0 = (total - len(r) * (w + gap) + gap) / 2
            cells.update({k: (x0 + j * (w + gap), i * (h + gap)) for j, k in enumerate(r)})
        return cells, total, len(rows) * (h + gap) - gap
    return [grid(r) for r in ((("up",), ("left", "right"), ("down",)), (("up", "down"), ("left", "right")),
                              (("up",), ("left",), ("right",), ("down",)))]


def place_beside(avoid, at, sizes, view, gap=14):
    """把一組東西放在 avoid 旁邊（下、上、右、左依序試），整組都在 view 裡。sizes 是幾種排法的（寬, 高），由好到差：
    用第一個不會蓋到 avoid 的；都會蓋到（預覽很小、欄位放得很大）就挑不蓋到 at 這一點、而且蓋到最少的。
    回傳 (第幾種排法, x, y)。"""
    vx0, vy0, vx1, vy1 = view
    near = (at[0] - 12, at[1] - 12, at[0] + 12, at[1] + 12)

    def covered(x, y, w, h, b):
        return max(0, min(x + w, b[2]) - max(x, b[0])) * max(0, min(y + h, b[3]) - max(y, b[1]))

    best = None
    for n, (w, h) in enumerate(sizes):
        outside = max(0, w - (vx1 - vx0)) + max(0, h - (vy1 - vy0))  # 這種排法比預覽還大
        for b in (avoid, near):
            for x, y in ((at[0] - w / 2, b[3] + gap), (at[0] - w / 2, b[1] - gap - h),
                         (b[2] + gap, at[1] - h / 2), (b[0] - gap - w, at[1] - h / 2)):
                x, y = max(vx0, min(x, vx1 - w)), max(vy0, min(y, vy1 - h))
                score = (outside, covered(x, y, w, h, near), covered(x, y, w, h, avoid))
                if best is None or score < best[0]:
                    best = (score, n, x, y)
        if not any(best[0]):
            break
    return best[1:]



class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"報廢需求單比對 v{VERSION}")
        # 圖示：打包成 exe 時在解壓目錄（_MEIPASS），開發時在程式旁
        icon = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)) / "icon.ico"
        if icon.exists():
            self.iconbitmap(default=str(icon))
        self.minsize(960, 620)
        self.state("zoomed")  # 最大化，避免被工作列擋住
        for name in ("TkDefaultFont", "TkTextFont", "TkHeadingFont", "TkMenuFont"):
            tk.font.nametofont(name).configure(family=UI_FONT, size=10)

        self.q = queue.Queue()
        self.stop_evt = threading.Event()
        self.thread = None
        self.results = {}       # idx -> (row, details)，程式原始判定
        self.raw_pages = {}     # idx -> 尚未辨識完的預覽圖
        self.ov = core.Overrides(core.data_path(core.OVERRIDE_FILE))
        self.final = None       # 完成後的 (ledger, unmatched, self_probs, register)；第一輪 ledger 是 None
        self.first_round = True  # 目前的結果是第一輪檢查還是第二輪比對
        self.copied = False     # 這次第一輪的登錄清單複製過了
        self.shown = None       # 目前預覽的頁 idx
        self.sel_field = None
        self.total = 0
        self.file_pages = {}  # 這次掃描每個檔案的總頁數（標題「第 102 / 250 頁」）
        try:  # 開程式前就在剪貼簿裡的舊結果不算「剛複製的」，切回程式時不問
            self._clip_seen = hash(self.clipboard_get())
        except tk.TclError:
            self._clip_seen = None
        self.done_pages = 0
        self.t0 = None
        self.report = None
        self.dirty = False      # 報表產生後又有人工確認變更
        self.multi_files = False
        self._photo = None
        self._img_h = self._img_w = 0
        self._zoom = 1.0        # 預覽圖實際顯示倍率（相對 preview 圖）
        self._uzoom = 1.0       # 使用者縮放（Ctrl+滾輪），1＝符合寬度
        self._crop_photo = None
        self._field_from_canvas = False  # 欄位是在預覽圖上點選的：不要自動捲動
        self._row_order = []    # 需求單清單所有列（含檔名列）依原本順序；篩選時用來排回去
        self._filter = None     # 只顯示這個結果（點上方統計數字）；None＝全部
        self._resize_job = None
        # 預覽圖快取：縮放好的頁面底圖 (idx, 圖, 寬度) → RGBA；換頁、選欄位、標記時只重畫上面的框
        self._base_cache, self._base_lock = OrderedDict(), threading.Lock()
        self._prefetch_job, self._canvas_w = None, 0
        self._img_item = None

        self._problem_pages = set()  # 這次結果裡曾經是待處理的頁（W 可以回到剛處理過的）
        self._size, self._adapt_job, self._compact = None, None, False
        self._center_pending = False
        self._build()
        self._refresh_counts_of_inputs()
        self.after(100, self._poll)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.bind("<FocusIn>", self._on_focus_in)
        # 快速鍵（只在主視窗；對話框裡不會觸發）
        self.bind("<F3>", lambda e: None if self._key_repeat(e) else self.goto_pending(1))
        self.bind("<Shift-F3>", lambda e: None if self._key_repeat(e) else self.goto_pending(-1))
        self.bind("<Control-f>", lambda e: (self.ent_search.focus_set(), self.ent_search.select_range(0, "end")))
        self.bind("<Control-F>", lambda e: (self.ent_search.focus_set(), self.ent_search.select_range(0, "end")))
        self.bind("<Control-g>", lambda e: self.open_register_search())
        self.bind("<Control-G>", lambda e: self.open_register_search())
        self.bind("<Control-0>", lambda e: self.reset_zoom())
        self.bind("<KeyPress>", self._on_key)  # 自訂快捷鍵（W／S／A／D…）
        # 防抖：按住不放（系統自動重複）、短時間連按，同一個快捷鍵只算一次
        self._held, self._key_last = set(), {}
        self.bind_all("<KeyRelease>", lambda e: self._held.discard(e.keysym), add="+")
        self.bind("<Configure>", self._on_resize, add="+")
        self.bind("<Configure>", lambda e: e.widget is self and self._hint_win and self.after_idle(self._place_hint), add="+")  # 視窗移動：彈出的步驟說明跟著走

    # ---------- 版面
    def _setup_style(self):
        """霧藍柔和極簡：灰藍底、白色圓角卡片；主要按鈕立體，其他按鈕平面。"""
        self.configure(bg=BG_APP)
        self.option_add("*Label.background", BG_APP)
        self.option_add("*Label.foreground", TEXT)
        st = ttk.Style(self)
        st.theme_use("clam")  # Windows 原生主題不能改按鈕顏色
        st.configure(".", background=BG_APP, foreground=TEXT, font=(UI_FONT, 10), bordercolor=SEP,
                     lightcolor=BG_APP, darkcolor=BG_APP, troughcolor=SEP, focuscolor=BG_APP,
                     selectbackground=ACCENT_SOFT, selectforeground=TEXT)
        st.configure("TLabel", background=BG_APP, foreground=TEXT)
        st.configure("Sub.TLabel", foreground=TEXT2)

        def button(name, bg, fg, active, pressed, disabled_bg, disabled_fg, **kw):
            st.configure(name, background=bg, foreground=fg, borderwidth=0, relief="flat", focusthickness=0,
                         lightcolor=bg, darkcolor=bg, bordercolor=bg, **kw)
            states = [("disabled", disabled_bg), ("pressed", pressed), ("active", active)]
            st.map(name, background=states, lightcolor=states, darkcolor=states, bordercolor=states,
                   foreground=[("disabled", disabled_fg)])

        button("TButton", FILL, TEXT, "#dfdfe5", "#d4d4da", "#f0f0f3", "#b0b0b5", padding=(14, 6))
        button("Accent.TButton", ACCENT, "#ffffff", "#1a86ff", ACCENT_DOWN, "#b8d6ff", "#ffffff",
               padding=(16, 6), font=(UI_FONT, 10, "bold"))
        button("Big.TButton", FILL, TEXT, "#dfdfe5", "#d4d4da", "#f0f0f3", "#b0b0b5",
               padding=(16, 10), font=(UI_FONT, 11))
        button("BigAccent.TButton", ACCENT, "#ffffff", "#1a86ff", ACCENT_DOWN, "#b8d6ff", "#ffffff",
               padding=(16, 10), font=(UI_FONT, 11, "bold"))
        button("Act.TButton", FILL, TEXT, "#dfdfe5", "#d4d4da", "#f0f0f3", "#b0b0b5", padding=(10, 6))  # 下方動作按鈕
        button("Link.TButton", SURFACE, ACCENT, "#f2f7ff", "#e5f0ff", SURFACE, "#b0b0b5", padding=(8, 6))
        # 分段切換（全部頁面／審核待處理）
        st.configure("Seg.Toolbutton", background=FILL, foreground=TEXT2, padding=(16, 5), borderwidth=0,
                     relief="flat", anchor="center", lightcolor=FILL, darkcolor=FILL, bordercolor=FILL,
                     font=(UI_FONT, 10))
        seg = [("selected", SURFACE), ("active", "#dfdfe5")]
        st.map("Seg.Toolbutton", background=seg, lightcolor=seg, darkcolor=seg, bordercolor=seg,
               foreground=[("disabled", "#b0b0b5"), ("selected", TEXT)], relief=[("selected", "flat")])

        st.configure("Treeview", background=SURFACE, fieldbackground=SURFACE, foreground=TEXT, rowheight=30,
                     borderwidth=0, relief="flat", bordercolor=SEP, lightcolor=SURFACE, darkcolor=SURFACE)
        st.map("Treeview", background=[("selected", ACCENT_SOFT)], foreground=[("selected", TEXT)])
        st.configure("Treeview.Heading", background=SURFACE, foreground=TEXT2, font=(UI_FONT, 9, "bold"),
                     relief="flat", borderwidth=0, padding=(6, 5), lightcolor=SURFACE, darkcolor=SURFACE,
                     bordercolor=SEP)
        st.map("Treeview.Heading", background=[("active", "#f5f5f7")])
        st.configure("TNotebook", background=BG_APP, borderwidth=0, tabmargins=(0, 0, 0, 0),
                     lightcolor=BG_APP, darkcolor=BG_APP, bordercolor=BG_APP)
        st.configure("TNotebook.Tab", background=BG_APP, foreground=TEXT2, padding=(14, 6), borderwidth=0,
                     lightcolor=BG_APP, darkcolor=BG_APP, bordercolor=BG_APP)
        tab = [("selected", SURFACE)]
        st.map("TNotebook.Tab", background=tab, lightcolor=tab, darkcolor=tab, bordercolor=tab,
               foreground=[("selected", TEXT), ("disabled", "#b0b0b5")], padding=[("selected", (14, 6))],
               expand=[("selected", (0, 0, 0, 0))])
        st.configure("TEntry", fieldbackground=SURFACE, bordercolor="#d2d2d7", lightcolor=SURFACE,
                     darkcolor=SURFACE, padding=(6, 4))
        st.map("TEntry", bordercolor=[("focus", ACCENT)], lightcolor=[("focus", ACCENT)])
        # 下拉選單：clam 預設唯讀時是灰底、箭頭是灰色方塊；改成和輸入框一樣白底細框
        st.configure("TCombobox", fieldbackground=SURFACE, background=SURFACE, bordercolor="#d2d2d7",
                     lightcolor=SURFACE, darkcolor=SURFACE, arrowcolor=TEXT2, padding=(6, 3))
        st.map("TCombobox", fieldbackground=[("readonly", SURFACE), ("disabled", FILL)],
               background=[("active", FILL), ("pressed", FILL), ("readonly", SURFACE)],
               bordercolor=[("focus", ACCENT)], lightcolor=[("focus", SURFACE)],
               selectbackground=[("readonly", SURFACE)], selectforeground=[("readonly", TEXT)],
               foreground=[("readonly", TEXT)])
        for o in ("Vertical", "Horizontal"):
            st.configure(f"{o}.TScrollbar", background=LINE, troughcolor=SURFACE, bordercolor=SURFACE,
                         lightcolor=LINE, darkcolor=LINE, arrowcolor=TEXT2, gripcount=0, arrowsize=12)
            st.map(f"{o}.TScrollbar", background=[("active", "#aeaeb2")])
        st.configure("Horizontal.TProgressbar", background=ACCENT, troughcolor="#e5e5ea", bordercolor="#e5e5ea",
                     lightcolor=ACCENT, darkcolor=ACCENT, thickness=6)
        st.configure("TCheckbutton", background=BG_APP, foreground=TEXT, indicatorbackground=SURFACE,
                     indicatorforeground=ACCENT)
        st.map("TCheckbutton", background=[("active", BG_APP)])
        st.configure("TRadiobutton", background=BG_APP, foreground=TEXT, indicatorbackground=SURFACE,
                     indicatorforeground=ACCENT)
        st.map("TRadiobutton", background=[("active", BG_APP)])

        # 進度滑桿（紙本排序）：和進度條同色，可以拖
        st.configure("Horizontal.TScale", background=ACCENT, troughcolor="#d5dce6", bordercolor="#d5dce6",
                     lightcolor=ACCENT, darkcolor=ACCENT, gripcount=0, sliderlength=26, borderwidth=0)
        st.map("Horizontal.TScale", background=[("active", ACCENT_DOWN)])

        # 圓角、立體的圖片樣式（螢幕縮放 150% 時圖也放大）
        try:
            sc = max(1.0, self.winfo_fpixels("1i") / 96)
        except tk.TclError:
            sc = 1.0
        self.soft = sk = soft.Soft(self, st, sc, font=(UI_FONT, 10))
        sk.button("TButton", "secondary", pad=(14, 6))
        sk.button("Act.TButton", "secondary", pad=(10, 6))
        sk.button("Big.TButton", "secondary", pad=(16, 6), font=(UI_FONT, 11))
        sk.button("Accent.TButton", "primary", pad=(18, 6), font=(UI_FONT, 10, "bold"))
        sk.button("BigAccent.TButton", "primary", pad=(16, 6), font=(UI_FONT, 11, "bold"))
        sk.button("Link.TButton", "ghost", pad=(10, 6), font=(UI_FONT, 10, "bold"))
        self.card_pad = sk.card("Card.TFrame")
        # 放在白色卡片上的版本（S. 開頭）：同樣的圖，邊角底色換成白色（_fit_styles 自動換）
        for name in ("TButton", "Act.TButton", "Big.TButton", "Accent.TButton", "BigAccent.TButton", "Link.TButton",
                     "TFrame", "TLabel", "Sub.TLabel", "TCheckbutton", "TRadiobutton", "TNotebook"):
            st.configure(f"S.{name}", background=SURFACE)
            if name.endswith("TButton"):
                st.map(f"S.{name}", background=soft.same_bg(SURFACE))
        st.map("S.TCheckbutton", background=[("active", SURFACE)])
        st.map("S.TRadiobutton", background=[("active", SURFACE)])
        st.configure("S.TNotebook.Tab", background=SURFACE, lightcolor=SURFACE, darkcolor=SURFACE, bordercolor=SURFACE)
        tab = [("selected", ACCENT_SOFT)]
        st.map("S.TNotebook.Tab", background=tab, lightcolor=tab, darkcolor=tab, bordercolor=tab)
        st.configure("S.TNotebook", lightcolor=SURFACE, darkcolor=SURFACE, bordercolor=SURFACE)
        # 統計膠囊：一般、篩選中（加外框）
        self._chip_style = {}
        for n, k in enumerate(ALL):
            sk.chip(f"Chip{n}.TLabel", BG[k], FG[k])
            sk.chip(f"ChipOn{n}.TLabel", BG[k], FG[k], border=FG[k])
            self._chip_style[k] = (f"Chip{n}.TLabel", f"ChipOn{n}.TLabel")

    _SURFACE_CLASSES = ("TFrame", "TLabel", "TCheckbutton", "TRadiobutton", "TNotebook", "TButton")

    def _bg_of(self, w):
        """元件看起來的底色（tk 元件用 bg，ttk 元件看樣式）。"""
        try:
            if isinstance(w, ttk.Widget):
                return ttk.Style(self).lookup(w.cget("style") or w.winfo_class(), "background")
            return w.cget("bg")
        except tk.TclError:
            return BG_APP

    def _fit_styles(self, root=None):
        """白色卡片裡的 ttk 元件換成「S.」樣式（底色白色）；灰藍底上的換回原本的。"""
        stack = [root or self]
        while stack:
            w = stack.pop()
            stack.extend(w.winfo_children())
            if not isinstance(w, ttk.Widget) or w.winfo_class() not in self._SURFACE_CLASSES:
                continue
            if isinstance(w, ttk.Frame) and str(w.cget("style")).endswith("Card.TFrame"):
                continue
            self._fit_style(w)

    def _fit_style(self, w, name=None):
        base = name or str(w.cget("style")) or w.winfo_class()
        if base.startswith("S."):
            base = base[2:]
        parent = w.nametowidget(w.winfo_parent())
        on_card = self._bg_of(parent).lower() == SURFACE.lower() or (
            isinstance(parent, ttk.Frame) and str(parent.cget("style")).endswith("Card.TFrame"))
        want = f"S.{base}" if on_card else base
        if str(w.cget("style")) != want and not (want == w.winfo_class() and not w.cget("style")):
            w.configure(style=want)

    def _btn_style(self, b, name):
        """換按鈕樣式（主要／次要），同時配合它所在的底色。"""
        self._fit_style(b, name)

    def _build(self):
        self._setup_style()
        self._layout = self._load_layout()
        self.keys = {a: d for a, (_n, d) in ACTIONS.items()}
        self.keys.update({a: str(k).lower() for a, k in (self._layout.get("keys") or {}).items() if a in ACTIONS})
        self.gestures = dict(GESTURE_DEFAULT)
        self.gestures.update({d: a for d, a in (self._layout.get("gestures") or {}).items()
                              if d in GESTURE_DEFAULT and a in GESTURE_ACTIONS})
        # 需求單掃描、清冊、殘值處理清冊：一個或好幾個檔案（按住 Ctrl 選），或整個資料夾。
        # 沒選過時是程式旁的預設資料夾（需求單掃描只用最新的一份；清冊只有一個時才直接用）
        last = self._layout.get("inputs") or {}
        def _last(key, folder):
            if last.get(key) == "":  # 按過「開始新的一批」、還沒選：要重新選
                return ""
            ok = [p for p in _parts(last.get(key) or "") if p.exists()]  # 上次選的，還在的才沿用
            return PATH_SEP.join(map(str, ok)) if ok else str(core.HERE / folder)
        self.var_forms = tk.StringVar(value=_last("forms", "需求單掃描"))
        self.var_register = tk.StringVar(value=_last("register", "清冊"))
        self.var_ledger = tk.StringVar(value=_last("ledger", "殘值處理清冊"))
        # 這批的資訊：類別（財產／物品）、案名、單號（登錄系統後才有）。下次打開沿用，「開始新的一批」清空
        b = self._layout.get("batch") or {}
        self.var_kind = tk.StringVar(value=b.get("kind") if b.get("kind") in ("財產", "物品") else KIND_AUTO)
        self.var_case = tk.StringVar(value=b.get("name") or "")
        self.var_docno = tk.StringVar(value=b.get("no") or "")
        self._batch_after = None
        for v in (self.var_kind, self.var_case, self.var_docno):
            v.trace_add("write", self._on_batch_change)

        # 上方：程式名稱、步驟條、資料夾設定（白色標題列）
        hdr = tk.Frame(self, bg=SURFACE)
        hdr.pack(fill="x")
        inner = tk.Frame(hdr, bg=SURFACE, padx=20, pady=10)
        inner.pack(fill="x")
        self.lbl_app = tk.Label(inner, text="報廢需求單比對", bg=SURFACE, font=(UI_FONT, 12, "bold"))
        self.lbl_app.pack(side="left", padx=(0, 28))
        self.btn_folders = ttk.Button(inner, text="資料夾 ▾", width=-1, command=self._toggle_folders)
        self.btn_folders.pack(side="right")
        ttk.Button(inner, text="快捷鍵", width=-1, command=self.open_keys_dialog).pack(side="right", padx=(0, 6))
        self.btn_labels = ttk.Button(inner, text="產生標籤…", width=-1, command=self.open_labels)
        self.btn_labels.pack(side="right", padx=(0, 6))
        Tooltip(self.btn_labels, "用清冊或這次需求單上的品項產生財產／物品標籤（Word）")
        self.btn_find = ttk.Button(inner, text="查清冊…", width=-1, command=self.open_register_search)
        self.btn_find.pack(side="right", padx=(0, 6))
        Tooltip(self.btn_find, "輸入編號、分號，看清冊上的名稱、單價、保管人、狀態（Ctrl+G）；不用先選需求單")
        self.btn_new = ttk.Button(inner, text="比對新文件", width=-1, command=self.new_document)
        self.btn_new.pack(side="right", padx=(0, 6))
        Tooltip(self.btn_new, "換一份需求單掃描 PDF，從第 1 步重新跑一次（清冊沿用現在選的）")
        bar = self.step_bar = tk.Frame(inner, bg=SURFACE)
        bar.pack(side="left")
        self.steps, self.step_lines = [], []
        for i, (title, short, desc) in enumerate(STEPS):
            if i:
                ln = tk.Frame(bar, bg=LINE, height=2, width=32)
                ln.pack(side="left", padx=10)
                self.step_lines.append(ln)
            s = tk.Frame(bar, bg=SURFACE, cursor="hand2")
            s.pack(side="left")
            cv = tk.Canvas(s, width=28, height=28, bg=SURFACE, highlightthickness=0, cursor="hand2")
            cv.pack(side="left", padx=(0, 8))
            tx = tk.Frame(s, bg=SURFACE, cursor="hand2")
            tx.pack(side="left")
            t = tk.Label(tx, text=title, bg=SURFACE, font=(UI_FONT, 10, "bold"), anchor="w", cursor="hand2")
            t.pack(anchor="w")
            sub = tk.Label(tx, text=short, bg=SURFACE, fg=TEXT2, font=(UI_FONT, 9), anchor="w", cursor="hand2")
            sub.pack(anchor="w")
            for w in (s, cv, tx, t, sub):
                w.bind("<Button-1>", lambda e, k=i: self._view_step(k))
            Tooltip(s, desc)
            self.steps.append(dict(cv=cv, title=t, sub=sub, short=short))
        self._fold_row = tk.Frame(self, bg=SEP, height=1)
        self._fold_row.pack(fill="x")
        # 資料夾路徑（很少改）：按「資料夾」才展開
        self.folder_grid = ttk.Frame(self, padding=(20, 8, 20, 0))
        self._path_row(self.folder_grid, 0, "需求單掃描", self.var_forms, kind="forms")
        self._path_row(self.folder_grid, 1, "清冊", self.var_register, kind="register")
        self._path_row(self.folder_grid, 2, "殘值處理清冊", self.var_ledger, kind="ledger")
        self.folder_grid.columnconfigure(1, weight=1)

        # 目前這一步：標題、說明、需要的資料、這一步的按鈕（其他步驟的按鈕不顯示）
        wrap = self._step_wrap = ttk.Frame(self, padding=(20, 14, 20, 0))
        wrap.pack(fill="x")
        card_out = ttk.Frame(wrap, style="Card.TFrame", padding=4)
        card_out.pack(fill="x")
        card = tk.Frame(card_out, bg=SURFACE)
        card.pack(fill="x", padx=6, pady=4)
        self.panels = []
        for i, (title, _short, desc) in enumerate(STEPS):
            p = tk.Frame(card, bg=SURFACE, padx=22, pady=14)
            left = tk.Frame(p, bg=SURFACE)
            left.pack(side="left", fill="x", expand=True)
            # 這一步的小步驟 a、b、c… 不佔畫面：按「ⓘ 步驟說明」才彈出來（關掉後記住，下次不再自動開）
            info = tk.Frame(left, bg=SURFACE)
            info.pack(anchor="w")
            hint = tk.Label(info, text="ⓘ 步驟說明", bg=SURFACE, fg=ACCENT, cursor="hand2", font=(UI_FONT, 10))
            hint.pack(side="left", padx=(0, 22))
            hint.bind("<Button-1>", lambda e: self.toggle_hint())
            Tooltip(hint, lambda k=i: "" if self._hint_win else self.step_hint(k) + "\n\n（按一下釘在畫面上）")
            stl = tk.Label(info, text="", bg=SURFACE, fg=TEXT2, font=(UI_FONT, 10, "bold"), anchor="w")
            stl.pack(side="left", padx=(0, 22))
            btns = tk.Frame(p, bg=SURFACE)
            btns.pack(side="right", anchor="center", before=left)  # 先排按鈕：視窗窄時擠的是說明文字，不是按鈕
            nxt = None
            if i < len(STEPS) - 1:  # 這一步做完時變成藍色主按鈕（_update_cards）
                nxt = ttk.Button(btns, text=f"下一步：{STEPS[i + 1][0]} ▶", style="Link.TButton", takefocus=0,
                                 command=lambda k=i + 1: self._view_step(k))
                nxt.pack(side="right", padx=(10, 0))
            self.panels.append(dict(frame=p, info=info, status=stl, btns=btns, hint=hint, next=nxt))
        P = [pp["btns"] for pp in self.panels]
        f_forms = self._folder_chip(self.panels[0]["info"], "需求單掃描", self.var_forms, kind="forms")
        f_reg = self._folder_chip(self.panels[0]["info"], "清冊", self.var_register, kind="register")
        led = [self._folder_chip(self.panels[k]["info"], "殘值處理清冊", self.var_ledger, kind="ledger") for k in (3, 4)]
        self.lbl_forms_n, self.lbl_register_n, self.lbl_ledger_n = f_forms, f_reg, _Multi(*led)  # 起步卡建好後也會更新那邊
        for pp in self.panels:  # 「ⓘ 步驟說明」每一步都放最前面
            first = pp["info"].pack_slaves()[0]
            if first is not pp["hint"]:
                pp["hint"].pack(side="left", padx=(0, 22), before=first)
        self.btn_round1 = ttk.Button(P[0], text="▶ 開始檢查", style="Accent.TButton", command=lambda: self.start(True))
        self.btn_round1.pack(side="right", padx=(8, 0))
        self.btn_review1 = ttk.Button(P[0], text="開始審核", style="Accent.TButton", command=self.enter_review)
        self.btn_paste = ttk.Button(P[1], text="貼上登錄結果…", command=self.paste_reg_results)
        self.btn_paste.pack(side="right", padx=(8, 0))
        self.btn_copy = ttk.Button(P[1], text="複製登錄清單", style="Accent.TButton", command=self.copy_reg_list)
        self.btn_copy.pack(side="right", padx=(8, 0))
        # ③ 查當時單號：無法登錄（減損中）和已減損的頁
        self.btn_lookup = ttk.Button(P[2], text="複製/貼上查詢清單…", style="Accent.TButton", command=self.lookup_docs)
        self.btn_lookup.pack(side="right", padx=(8, 0))
        Tooltip(self.btn_lookup, "複製無法登錄、已減損品項的編號、分號，\n"
                                 "用書籤到異動單列表頁查當時的殘值處理清冊單號，查完貼回來，寫進報表")
        self.btn_ledger_dir = ttk.Button(P[3], text="選擇資料夾…", command=lambda: self._choose_file("ledger", folder=True))
        self.btn_ledger_dir.pack(side="right", padx=(8, 0))
        self.btn_open_ledger = ttk.Button(P[3], text="選擇殘值處理清冊…", style="Accent.TButton",
                                          command=lambda: self._choose_file("ledger"))
        self.btn_open_ledger.pack(side="right", padx=(8, 0))
        Tooltip(self.btn_open_ledger, "選從財產系統下載的殘值處理清冊 PDF（可以按住 Ctrl 選好幾個）")
        # 列印：第二輪比對完才出現（確認殘值處理清冊沒問題再印），和紙本排序放在一起
        self.btn_print = ttk.Button(P[4], text="列印殘值處理清冊…", command=self.open_print)
        Tooltip(self.btn_print, "把選的殘值處理清冊印出來，設定都選好了：\n" + printing.SETTINGS)
        self.btn_round2 = ttk.Button(P[4], text="▶ 開始比對", style="Accent.TButton", command=lambda: self.start(False))
        self.btn_round2.pack(side="right", padx=(8, 0))
        self.btn_review2 = ttk.Button(P[4], text="開始審核", style="Accent.TButton", command=self.enter_review)
        self.btn_sort = ttk.Button(P[4], text="紙本排序…", command=self.open_paper_sort)
        Tooltip(self.btn_sort, "把需求單紙本照殘值處理清冊的順序排好：程式一張一張告訴你放第幾堆")
        self.btn_new_batch = ttk.Button(P[4], text="開始新的一批…", command=self.new_batch)
        Tooltip(self.btn_new_batch, "這批做完了：清掉畫面上的結果，回到第一步，重新選需求單掃描、殘值處理清冊\n"
                                    "（清冊沿用；報表、人工確認紀錄和檔案都不會刪）")
        self._view, self._auto_cur = 0, None

        # 結果列：統計（點了篩選）、進度（辨識中才有進度條、停止）、報表。審核模式用步驟面板的「開始審核」進入
        prog = self._prog_row = ttk.Frame(self, padding=(20, 12, 20, 0))
        prog.pack(fill="x")
        line = ttk.Frame(prog)
        line.pack(fill="x")
        self.var_mode = tk.StringVar(value="list")
        self._in_review = False
        # 排版優先順序：統計數字 → 按鈕 → 進度文字 → 進度條（視窗窄時後面的先被壓縮）
        self.lbl_round = tk.Label(line, text="", font=(UI_FONT, 10, "bold"), fg=TEXT2)
        self.lbl_round.pack(side="left", padx=(0, 8))
        Tooltip(self.lbl_round, lambda: ("第一輪檢查：需求單和清冊比對" if self.first_round else "第二輪比對：殘值處理清冊和已登錄的品項比對（編號、分號）")
                if self.lbl_round.cget("text") else "")
        self.chips = {}
        for key in (OK, DIFF, CHECK, CONFIRMED, FIXED, REDUCED, NOTREG, ATTACH, EXCLUDED):
            c = ttk.Label(line, text="", style=self._chip_style[key][0], cursor="hand2")
            c.pack(side="left", padx=(0, 6))
            c.bind("<Button-1>", lambda e, k=key: self.set_filter(k))
            Tooltip(c, "點一下只顯示這一類的頁，再點一次顯示全部")
            self.chips[key] = c
        # 第二輪：殘值處理清冊上有、但沒對到已登錄頁的品項（有的時候才顯示，紅色，點了看清單）
        self.chip_un = ttk.Label(line, text="", style=self._chip_style[DIFF][0], cursor="hand2")
        self.chip_un.bind("<Button-1>", lambda e: self.show_unmatched())
        Tooltip(self.chip_un, "殘值處理清冊上有、但沒有對到任何已登錄的需求單：\n"
                              "可能漏登、登錯編號分號，或多登了，要查明。點一下看清單")
        self.btn_report = ttk.Button(line, text="開啟報表", command=self.open_report, state="disabled", width=14)
        self.btn_report.pack(side="right")
        self.lbl_batch = self._batch_chip(line)  # 每一步都看得到；視窗窄時擠的是進度文字
        self.btn_stop = ttk.Button(line, text="■ 停止", command=self.stop, state="disabled", width=7)
        self.lbl_prog = ttk.Label(line, text="", anchor="w", style="Sub.TLabel")
        self.lbl_prog.pack(side="left", fill="x", expand=True, padx=(8, 6))
        Tooltip(self.lbl_prog, lambda: self.lbl_prog.cget("text"))  # 視窗窄被截掉時可以看完整
        self._update_chips()
        self.pbar = ttk.Progressbar(line, mode="determinate", length=160)  # 辨識中才顯示（_show_running）

        # 主區：左清單、右預覽。分隔線可以拖，位置會記住（介面設定.json）
        sash = dict(sashwidth=10, sashrelief="flat", bg=BG_APP, bd=0, opaqueresize=True)
        self.pw = pw = tk.PanedWindow(self, orient="horizontal", **sash)
        pw.pack(fill="both", expand=True, padx=20, pady=(12, 16))
        self.left_card = lc = ttk.Frame(pw, style="Card.TFrame", padding=(14, 10, 14, 12))
        pw.add(lc, minsize=300, stretch="always")
        left = ttk.Notebook(lc)
        left.pack(fill="both", expand=True)
        self.nb = left
        f1 = ttk.Frame(left)
        left.add(f1, text="需求單")
        # 清單上方：搜尋編號、篩選狀態、跳到下一筆待處理
        tb = ttk.Frame(f1)
        tb.pack(side="top", fill="x", pady=(2, 4))
        ttk.Label(tb, text="搜尋編號").pack(side="left")
        self.var_search = tk.StringVar()
        self.ent_search = ttk.Entry(tb, textvariable=self.var_search, width=20, font=("Consolas", 10))
        self.ent_search.pack(side="left", padx=(4, 0))
        Tooltip(self.ent_search, "打編號或分號的一部分（Ctrl+F），可以空格分開打編號和分號；Esc 清除，Enter 跳到第一筆")
        self.var_search.trace_add("write", lambda *a: self._apply_filter(keep_shown=False))
        self.ent_search.bind("<Escape>", lambda e: self.clear_filter())
        self.ent_search.bind("<Return>", lambda e: self._goto_first_visible())
        # 篩選中才顯示的第二列：目前的篩選條件、顯示全部
        self.filter_bar = ttk.Frame(f1)
        self._filter_anchor = tb
        self.btn_clear_filter = ttk.Button(self.filter_bar, text="✕ 顯示全部", command=self.clear_filter)
        self.btn_clear_filter.pack(side="left")
        self.lbl_filter = ttk.Label(self.filter_bar, text="", foreground=ACCENT)
        self.lbl_filter.pack(side="left", padx=(6, 0))
        self.btn_next = ttk.Button(tb, text="下一筆待處理 ▶", command=lambda: self.goto_pending(1))
        self.btn_next.pack(side="right")
        Tooltip(self.btn_next, lambda: f"跳到下一頁「不一致／需確認」的頁（{self._key('next') + '、' if self._key('next') else ''}F3）")
        self.btn_prev = ttk.Button(tb, text="◀", width=3, command=lambda: self.goto_problem(-1))
        self.btn_prev.pack(side="right", padx=(0, 2))
        Tooltip(self.btn_prev, lambda: f"上一筆待處理，包含剛處理過的（{self._key('prev') or '—'}；Shift+F3 只跳還沒處理的）")
        # values：(已修改格, 頁, 編號, 結果, 說明, 顯示的結果)；畫面只顯示 頁／編號／結果，說明在右邊預覽標題下
        self.tree = self._make_tree(
            f1, [("fix", "已修改", 70), ("page", "頁", 80), ("key", "編號-分號", 230), ("res", "結果", 110),
                 ("note", "說明", 400), ("resx", "結果", 150)], selectmode="extended")
        self.tree.configure(displaycolumns=("page", "key", "resx"))
        self.tree.column("resx", stretch=True)
        self.tree.bind("<<TreeviewSelect>>", self._on_select_page)
        self.tree.bind("<Button-1>", self._on_tree_click)
        self.tree.tag_configure("filehdr", background=FILL, foreground=TEXT, font=(UI_FONT, 10, "bold"))
        self.tree.bind("<Button-3>", self._page_menu)
        self.tree.bind("<Control-a>", self._select_all_pages)
        self.tree.bind("<Control-A>", self._select_all_pages)
        for k in (*core.STATUSES, NOTREG, REDUCED, ATTACH, "running"):
            self.tree.tag_configure(k, background=ROW_BG[k], foreground=ROW_FG.get(k, TEXT2))
        self.tree.tag_configure(EXCLUDED, background=BG[EXCLUDED], foreground=FG[EXCLUDED],
                                font=(UI_FONT, 10, "overstrike"))  # 劃除線
        self.menu = tk.Menu(self, tearoff=False)
        self.menu.add_command(label="✔ 整頁無異常", command=lambda: self.mark_page(True))
        self.menu.add_command(label="↶ 取消標記", command=self.unmark)
        self.menu.add_separator()
        self.menu.add_command(label="☑ 已修改", command=self.toggle_fixed)
        self.menu.add_command(label="✎ 更正編號／分號…", command=self.correct_key)
        self.menu.add_command(label="✖ 無法登錄", command=self.toggle_notreg)
        self.menu.add_command(label="⊘ 抽除此頁", command=self.toggle_exclude)
        self.menu.add_command(label="✓ 已登錄", command=self.toggle_registered)
        self.menu.add_command(label="↳ 設為附頁", command=self.toggle_attach)

        f2 = ttk.Frame(left)
        left.add(f2, text="殘值處理清冊未對應")  # 殘值處理清冊的兩個分頁只在第 3、4 步顯示（_update_cards）
        self.tree_un = self._make_tree(
            f2, [("file", "殘值處理清冊", 150), ("page", "頁", 40), ("key", "編號-分號", 170), ("name", "名稱", 150), ("bm", "廠牌/型式", 200)])
        f3 = ttk.Frame(left)
        left.add(f3, text="殘值處理清冊自我檢查")
        self._ledger_tabs = (f2, f3)
        self.tree_self = self._make_tree(
            f3, [("file", "殘值處理清冊", 150), ("page", "頁", 40), ("key", "編號-分號", 170), ("msg", "問題", 380)])
        # 無法登錄：依當時的殘值處理清冊單號＋案名分組（一張單一列，展開是那張單的需求單頁）
        f4 = ttk.Frame(left)
        left.add(f4, text="無法登錄")
        bar = ttk.Frame(f4)
        bar.pack(fill="x", pady=(3, 3))
        ttk.Button(bar, text="複製表格", style="Act.TButton", command=self._copy_notreg_table).pack(side="right")
        b_nx = ttk.Button(bar, text="⊘ 抽除選取的頁", style="Act.TButton", command=self._exclude_from_nr)
        b_nx.pack(side="right", padx=(0, 8))
        Tooltip(b_nx, "到系統確認已經處理過的，選取那幾頁或整張單（可用 Ctrl、Shift 多選）後按這裡抽除。\n要恢復：在「需求單」清單那幾頁按右鍵選「↺ 恢復」")
        b_cl = ttk.Button(bar, text="收合", style="Act.TButton", command=lambda: self._open_notreg_groups(False))
        b_cl.pack(side="right", padx=3)
        Tooltip(b_cl, "全部收合：只看單號")
        b_op = ttk.Button(bar, text="展開", style="Act.TButton", command=lambda: self._open_notreg_groups(True))
        b_op.pack(side="right")
        Tooltip(b_op, "全部展開：看每張單有哪幾頁")
        self.lbl_nr = ttk.Label(f4, text="", style="Sub.TLabel")  # 自己一行：按鈕多時才不會被擠掉
        self.lbl_nr.pack(fill="x", padx=(4, 0), pady=(0, 3), after=bar)
        nr = ttk.Frame(f4)
        nr.pack(fill="both", expand=True)
        # 不用表格：每張殘值處理清冊一張「卡片」垂直排（單號、案名在上，下面每頁一行），窄的時候案名自動換行
        self.tree_nr = ttk.Treeview(nr, columns=(), show="tree", selectmode="extended")
        self.tree_nr.column("#0", width=300, stretch=True)
        self.tree_nr.tag_configure("group", font=(UI_FONT, 10, "bold"), background=FILL, foreground=TEXT)
        self.tree_nr.tag_configure("name", background=FILL, foreground=TEXT2)
        self.tree_nr.tag_configure("pending", foreground=TEXT2)
        self.tree_nr.tag_configure("spacer", background=SURFACE)
        self.tree_nr.tag_configure("reduced", foreground=FG[REDUCED])
        self._nr_w = 0
        self.tree_nr.bind("<Configure>", self._on_nr_resize, add="+")
        sbn = ttk.Scrollbar(nr, orient="vertical", command=self.tree_nr.yview)
        self.tree_nr.configure(yscrollcommand=sbn.set)
        sbn.pack(side="right", fill="y")
        self.tree_nr.pack(fill="both", expand=True)
        self.tree_nr.bind("<<TreeviewSelect>>", self._on_select_notreg)
        for ev in ("<<TreeviewOpen>>", "<<TreeviewClose>>"):
            self.tree_nr.bind(ev, lambda e: self.after(10, self._remember_nr_open))
        self._nr_closed = set()  # 使用者收合的組（重新整理後維持）

        right = self.right_pane = ttk.Frame(pw, style="Card.TFrame", padding=(14, 10, 14, 12))
        pw.add(right, minsize=420, stretch="always")
        head = ttk.Frame(right)  # 頁名、圖例、自動顯示同一列
        head.pack(fill="x", padx=(6, 0))
        self.lbl_page = ttk.Label(head, text="頁面預覽", font=(UI_FONT, 11, "bold"))
        self.lbl_page.pack(side="left")
        self.spin_page = Spinner(head)  # 預覽的這頁還在辨識時顯示
        self.var_follow = tk.BooleanVar(value=True)
        self.chk_follow = ttk.Checkbutton(head, text="自動顯示最新一頁", variable=self.var_follow)  # 辨識中才顯示
        self.lbl_zoom = ttk.Label(head, text="", style="Sub.TLabel", cursor="hand2")
        self.lbl_zoom.pack(side="right", padx=(0, 10))
        self.lbl_zoom.bind("<Button-1>", lambda e: self.reset_zoom())
        Tooltip(self.lbl_zoom, "Ctrl+滾輪放大縮小預覽圖（以滑鼠位置為中心），Shift+滾輪左右捲動；點這裡或按 Ctrl+0 回到符合寬度\n"
                "在欄位上按右鍵有快速操作；按住往上下左右拖可以直接標記（右上「快捷鍵」可以設定方向）")
        legend = self.legend = ttk.Frame(head)
        legend.pack(side="right", padx=(0, 10))
        for k, text in ((OK, "沒問題"), (CHECK, "需確認"), (DIFF, "不一致")):
            tk.Label(legend, text="■", fg=FG[k], font=(UI_FONT, 10)).pack(side="left")
            ttk.Label(legend, text=text + " ").pack(side="left")
        tk.Label(legend, text="□", fg="#f09628", font=(UI_FONT, 10)).pack(side="left")
        ttk.Label(legend, text="欄位標題").pack(side="left")
        Tooltip(legend, "預覽圖上的框：綠色＝一致／已確認無誤／已修改，黃色＝需確認，紅色＝不一致；橘色框是欄位標題")
        self._legend_want, self._head = True, head
        head.bind("<Configure>", lambda e: self._fit_head())

        self.lbl_note = ttk.Label(right, text="", style="Sub.TLabel", anchor="w", justify="left")  # 這頁的說明（清單不再顯示）
        self.lbl_note.pack(fill="x", padx=(8, 0))
        self._note_full, self._note_w = "", 0
        self.lbl_note.bind("<Configure>", self._on_note_resize)
        Tooltip(self.lbl_note, lambda: getattr(self, "_note_full", ""))
        self.vp = vp = tk.PanedWindow(right, orient="vertical", **sash)
        vp.pack(fill="both", expand=True, pady=(4, 0), padx=(6, 0))
        cf = ttk.Frame(vp)
        vp.add(cf, minsize=120, stretch="always")
        self.canvas = tk.Canvas(cf, bg=FILL, highlightthickness=0, cursor="hand2")
        sb = ttk.Scrollbar(cf, orient="vertical", command=self.canvas.yview)
        self.hsb = ttk.Scrollbar(cf, orient="horizontal", command=self.canvas.xview)  # 放大時才顯示
        self.canvas.configure(yscrollcommand=sb.set, xscrollcommand=self.hsb.set)
        sb.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)
        self.canvas.bind("<Configure>", self._on_canvas_resize)
        self.canvas.bind("<MouseWheel>", lambda e: self.canvas.yview_scroll(-e.delta // 120 * 3, "units"))
        self.canvas.bind("<Shift-MouseWheel>", lambda e: self.canvas.xview_scroll(-e.delta // 120 * 3, "units"))
        self.canvas.bind("<Control-MouseWheel>", self._on_zoom_wheel)
        self.canvas.bind("<ButtonPress-1>", self._on_canvas_press)
        self.canvas.bind("<B1-Motion>", self._on_canvas_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_canvas_release)
        self.canvas.bind("<Button-3>", self._on_canvas_menu)

        df = self.details = ttk.Frame(vp)
        vp.add(df, minsize=80, stretch="always")
        act = self.act = ttk.Frame(df)
        act.pack(side="bottom", fill="x", pady=(6, 0))
        r1 = self._act_r1 = ttk.Frame(act)
        r1.pack(fill="x")
        self.lbl_r1 = ttk.Label(r1, text="程式判斷錯了：", width=13, style="Sub.TLabel")
        self.lbl_r1.pack(side="left")
        self.btn_mark_field = ttk.Button(r1, text="✔ 欄位無異常", command=lambda: self.mark_fields(True), state="disabled", style="Act.TButton")
        self.btn_mark_field.pack(side="left")
        self.btn_mark_page = ttk.Button(r1, text="✔ 整頁無異常", command=lambda: self.mark_page(True), state="disabled", style="Act.TButton")
        self.btn_mark_page.pack(side="left", padx=4)
        self.btn_unmark = ttk.Button(r1, text="↶ 取消標記", command=self.unmark, state="disabled", style="Act.TButton")
        self.btn_unmark.pack(side="left")
        r2 = self._act_r2 = ttk.Frame(act)
        r2.pack(fill="x", pady=(4, 0))
        self.lbl_r2 = ttk.Label(r2, text="這張需求單：", width=13, style="Sub.TLabel")
        self.lbl_r2.pack(side="left")
        Tooltip(self.lbl_r2, "在左邊清單用 Ctrl 或 Shift 可以選好幾頁（Ctrl+A 全選），\n這一排按鈕和「整頁標記為無異常」就會套用到全部選取的頁")
        self.btn_fixed = ttk.Button(r2, text="☑ 已修改", command=self.toggle_fixed, state="disabled", style="Act.TButton")
        self.btn_fixed.pack(side="left")
        self.btn_correct = ttk.Button(r2, text="✎ 更正編號／分號", command=self.correct_key, state="disabled", style="Act.TButton")
        self.btn_correct.pack(side="left", padx=(4, 0))
        self.btn_notreg = ttk.Button(r2, text="✖ 無法登錄", command=self.toggle_notreg, state="disabled", style="Act.TButton")
        self.btn_notreg.pack(side="left", padx=(4, 0))
        self.btn_registered = ttk.Button(r2, text="✓ 已登錄", command=self.toggle_registered, state="disabled", style="Act.TButton")
        self.btn_registered.pack(side="left", padx=(4, 0))
        Tooltip(self.btn_registered, "這張已經登錄進系統了（例如貼回登錄結果之前就登錄過）：\n之後複製登錄清單不再列入，再登錄失敗也不會被標成無法登錄")
        self.btn_attach = ttk.Button(r1, text="↳ 設為附頁", command=self.toggle_attach, state="disabled", style="Act.TButton")
        self.btn_attach.pack(side="left", padx=(4, 0))
        Tooltip(self.btn_attach, "照片、附件、印到第二頁的那張：歸到前一張需求單，不列入比對。\n"
                                 "沒有需求單表格的頁會自動判成附頁；判錯了再按一次「不是附頁」")
        self.btn_exclude = ttk.Button(r1, text="⊘ 抽除此頁", command=self.toggle_exclude, state="disabled", style="Act.TButton")
        self.btn_exclude.pack(side="left", padx=(4, 0))
        # 底部只放現在能按的按鈕；取消標記比較少用，只放在右鍵選單（按鈕留著給狀態判斷）
        self._act_rows = ((r1, (self.btn_mark_field, self.btn_mark_page)),
                          (r2, (self.btn_fixed, self.btn_correct, self.btn_notreg, self.btn_registered)))
        # 整張紙的處理（附頁、抽除）放第一排右邊（第二排放不下）
        self._act_right = {r1: (self.btn_attach, self.btn_exclude)}
        self.btn_unmark.pack_forget()
        # 選取欄位時，在欄位表上方顯示該欄位的原始解析度掃描圖（比預覽圖清楚）
        # 選取的欄位：左半邊是放大的掃描原圖，右半邊是和清冊（第二輪還有殘值處理清冊）的對照，各佔一半
        # 高度固定（不隨欄位內容變），換欄位、換頁時預覽圖才不會上下跳；文字太長就截斷，滑鼠停著看完整內容
        # 做法：每一塊的行數固定（標題一行、值固定列數、說明固定兩行、原圖區固定高），高度自然就不變，各平台字型都準
        self.crop_box = tk.Frame(df, bg=SURFACE)
        self.crop_box.rowconfigure(0, weight=1)
        self.crop_box.columnconfigure((0, 1), weight=1, uniform="half")
        cl = tk.Frame(self.crop_box, bg=FILL, padx=12, pady=8)
        cl.grid(row=0, column=0, sticky="nsew", padx=(0, 5))
        self.lbl_crop_title = tk.Label(cl, text="", bg=FILL, fg=TEXT2, font=(UI_FONT, 9, "bold"), anchor="w")
        self.lbl_crop_title.pack(anchor="w", fill="x")
        self.crop_hold = tk.Frame(cl, bg=FILL, height=CROP_MAX_H)  # 原圖區固定高度
        self.crop_hold.pack_propagate(False)
        self.crop_hold.pack(fill="x", pady=(4, 0))
        self.lbl_crop_img = tk.Label(self.crop_hold, bg=FILL, fg=TEXT2, bd=0, anchor="nw", justify="left")
        self.lbl_crop_img.pack(anchor="nw")
        cr = self.cmp_box = tk.Frame(self.crop_box, bg=FILL, padx=14, pady=8)
        cr.grid(row=0, column=1, sticky="nsew", padx=(5, 0))
        self.lbl_cmp_head = tk.Label(cr, text="", bg=FILL, font=(UI_FONT, 10, "bold"), anchor="w")
        self.lbl_cmp_head.pack(anchor="w", fill="x")
        self.cmp_rows = tk.Frame(cr, bg=FILL)
        self.cmp_rows.pack(anchor="w", fill="x", pady=(4, 0))
        self.cmp_rows.columnconfigure(1, weight=1)
        self._cmp_cells = []  # 需求單／殘值處理清冊／清冊三列，建一次重複使用（不再每次刪掉重建）
        for k in range(3):
            lab = tk.Label(self.cmp_rows, text="", bg=FILL, fg=TEXT2, anchor="w")
            val = tk.Label(self.cmp_rows, text="", bg=FILL, fg=TEXT, anchor="w", font=("Consolas", 12, "bold"))
            lab.grid(row=k, column=0, sticky="w", padx=(0, 12))
            val.grid(row=k, column=1, sticky="ew")
            Tooltip(val, lambda v=val: getattr(v, "_full", ""))
            self._cmp_cells.append((lab, val))
        self.lbl_cmp_why = tk.Label(cr, text="", bg=FILL, fg=TEXT2, anchor="nw", justify="left")
        self.lbl_cmp_why.pack(anchor="w", fill="x", pady=(4, 0))
        Tooltip(self.lbl_cmp_why, lambda: getattr(self.lbl_cmp_why, "_full", ""))
        self._crop_w = 0
        self._cmp_last = None
        self.crop_box.bind("<Configure>", self._on_crop_resize)
        for w in (cl, self.crop_hold, self.lbl_crop_img):
            Tooltip(w, "這個欄位的掃描原圖（比預覽清楚）。在預覽圖上點別的欄位框可以換")
        # 細項欄位表：預設收合，按「顯示全部欄位」才展開
        fb = self.fields_bar = ttk.Frame(df)
        fb.pack(side="top", fill="x", pady=(2, 2))
        self.btn_fields = ttk.Button(fb, text="", style="Link.TButton", takefocus=0, command=self.toggle_fields)
        self.btn_fields.pack(side="left")
        self.tree_f = self._make_tree(
            df, [("field", "欄位", 110), ("form", "需求單（辨識）", 170), ("ledger", "殘值處理清冊", 150), ("reg", "清冊", 150), ("res", "結果", 115), ("why", "說明", 300)],
            selectmode="extended")
        for k in ALL:
            self.tree_f.tag_configure(k, background=ROW_BG[k], foreground=ROW_FG[k])
        self.tree_f.bind("<<TreeviewSelect>>", self._on_select_field)
        self._fields_open = bool(self._layout.get("fields_open", False))
        self._crop_level = 0  # 欄位表展開、空間不夠時：0 原圖對照正常、1 原圖改矮、2 先收起原圖對照
        self._apply_fields_open()
        self.vp.bind("<Configure>", lambda e: self._fit_details_soon(), add="+")
        self.vp.bind("<ButtonRelease-1>", self._remember_open_split, add="+")  # 自己拖分隔線：記住想要的位置
        self._show_placeholder()
        self._build_start_card()
        self._update_cards()
        if self._layout.get("folders_open"):
            self._toggle_folders()
        self._build_review()
        self._fit_styles()
        self.after(300, self._restore_sashes)
        if not self._layout.get("tour_done"):  # 第一次打開：自動開始導覽
            self.after(900, lambda: self._start_shown and not self._running() and self.start_tour())

    def _build_start_card(self):
        """剛打開、還沒檢查時：中間一張起步卡（放掃描檔 → 放清冊 → 開始檢查），清單和預覽等有資料才出現。"""
        card = self.start_card = tk.Frame(self, bg=BG_APP)
        outer = ttk.Frame(card, style="Card.TFrame", padding=4)
        outer.place(relx=0.5, rely=0.42, anchor="center")
        box = tk.Frame(outer, bg=SURFACE, padx=34, pady=26)
        box.pack(padx=6, pady=4)
        tk.Label(box, text="開始之前", bg=SURFACE, font=(UI_FONT, 17, "bold")).grid(row=0, column=0, columnspan=4, sticky="w")
        tk.Label(box, text="照順序做這幾件事，程式會辨識需求單並和清冊比對。", bg=SURFACE, fg=TEXT2
                 ).grid(row=1, column=0, columnspan=4, sticky="w", pady=(2, 16))
        rows = (("選擇需求單掃描 PDF（一頁一張）", "forms"),
                ("選擇清冊 Excel（財產、物品都可以）", "register"))
        self._sc_n = []
        for k, (text, var) in enumerate(rows):
            r = 2 + k
            cv = tk.Canvas(box, width=28, height=28, bg=SURFACE, highlightthickness=0)
            cv.create_oval(2, 2, 26, 26, fill=ACCENT, outline="")
            cv.create_text(14, 14, text=str(k + 1), fill="#ffffff", font=(UI_FONT, 10, "bold"))
            cv.grid(row=r, column=0, sticky="n", pady=6, padx=(0, 12))
            tk.Label(box, text=text, bg=SURFACE, font=(UI_FONT, 11), anchor="w").grid(row=r, column=1, sticky="w", pady=6)
            n = tk.Label(box, text="", bg=SURFACE, font=(UI_FONT, 10, "bold"), anchor="w", justify="left",
                         wraplength=250)  # 檔名很長時換行，視窗窄也不會把按鈕擠出去
            n.grid(row=r, column=2, sticky="w", padx=(16, 16))
            self._sc_n.append(n)
            bb = tk.Frame(box, bg=SURFACE)
            bb.grid(row=r, column=3, sticky="e")
            b = ttk.Button(bb, text="選擇檔案…", command=lambda k=var: self._choose_file(k))
            b.pack(side="left")
            bd = ttk.Button(bb, text="選擇資料夾…", command=lambda k=var: self._choose_file(k, folder=True))
            bd.pack(side="left", padx=(6, 0))
            setattr(self, f"btn_choose_{var}", b)
            setattr(self, f"btn_choose_{var}_dir", bd)
        cv = tk.Canvas(box, width=28, height=28, bg=SURFACE, highlightthickness=0)
        cv.create_oval(2, 2, 26, 26, fill=ACCENT, outline="")
        cv.create_text(14, 14, text="3", fill="#ffffff", font=(UI_FONT, 10, "bold"))
        cv.grid(row=4, column=0, sticky="n", pady=6, padx=(0, 12))
        tk.Label(box, text="這批的資訊（可以之後再填）", bg=SURFACE, font=(UI_FONT, 11), anchor="w"
                 ).grid(row=4, column=1, sticky="w", pady=6)
        bi = tk.Frame(box, bg=SURFACE)
        bi.grid(row=4, column=2, columnspan=2, sticky="w", padx=(16, 0), pady=6)
        tk.Label(bi, text="類別", bg=SURFACE, fg=TEXT2).pack(side="left")
        self.cb_kind_start = ttk.Combobox(bi, textvariable=self.var_kind, values=(KIND_AUTO, "財產", "物品"),
                                          state="readonly", width=9)
        self.cb_kind_start.pack(side="left", padx=(6, 14))
        Tooltip(self.cb_kind_start, "財產的單價和清冊的「列帳價值」比；物品和「帳面價值」比。\n自動判斷：依清冊上對到的品項")
        tk.Label(bi, text="案名", bg=SURFACE, fg=TEXT2).pack(side="left")
        self.ent_case_start = ttk.Entry(bi, textvariable=self.var_case, width=24)
        self.ent_case_start.pack(side="left", padx=(6, 0))
        Tooltip(self.ent_case_start, "報表檔名和報表總覽會帶上案名，之後比較好找")
        cv = tk.Canvas(box, width=28, height=28, bg=SURFACE, highlightthickness=0)
        cv.create_oval(2, 2, 26, 26, fill=ACCENT, outline="")
        cv.create_text(14, 14, text="4", fill="#ffffff", font=(UI_FONT, 10, "bold"))
        cv.grid(row=5, column=0, pady=(14, 0), padx=(0, 12))
        tk.Label(box, text="開始檢查（辨識完會告訴你哪些頁要審核）", bg=SURFACE, font=(UI_FONT, 11), anchor="w"
                 ).grid(row=5, column=1, columnspan=2, sticky="w", pady=(14, 0))
        self.btn_start = ttk.Button(box, text="▶ 開始檢查", style="Accent.TButton", command=lambda: self.start(True))
        self.btn_start.grid(row=5, column=3, sticky="e", pady=(14, 0))
        tk.Label(box, text="可以一次選好幾個檔案（按住 Ctrl），或按「選擇資料夾…」用整個資料夾；選過的下次打開會記住。",
                 bg=SURFACE, fg=TEXT2
                 ).grid(row=6, column=0, columnspan=4, sticky="w", pady=(18, 0))
        self.btn_tour = ttk.Button(box, text="第一次用？看操作導覽（1 分鐘）", style="Link.TButton",
                                   command=self.start_tour)
        self.btn_tour.grid(row=7, column=0, columnspan=4, sticky="w", pady=(10, 0))
        # 檔案數同時顯示在起步卡和步驟面板
        self.lbl_forms_n = _Multi(self.lbl_forms_n, self._sc_n[0])
        self.lbl_register_n = _Multi(self.lbl_register_n, self._sc_n[1])
        self._start_shown = False

    # ---------- 操作導覽（第一次打開自動出現；起步卡「看操作導覽」可以再看）
    def _tour_steps(self):
        st = lambda k: self.steps[k]["title"].master.master  # noqa: E731  步驟條上的第 k 步
        return [
            (self.step_bar, "五個步驟",
             "整個流程分五步，照順序做就好。藍色圓圈是現在該做的，綠色勾勾是做完的；點步驟可以看那一步。"),
            (self.btn_choose_forms, "① 選需求單掃描檔",
             "把報廢需求單掃描成 PDF（一頁一張），按這裡選，可以按住 Ctrl 選好幾個；"
             "「選擇資料夾…」是用整個資料夾。選過的下次打開會記住。"),
            (self.btn_choose_register, "② 選清冊",
             "選財產系統匯出的清冊 Excel，可以選好幾個或整個資料夾。財產、物品清冊都選時，"
             "登錄清單會分兩次複製（書籤一次只能登錄一種）。"),
            (self.btn_start, "③ 開始檢查",
             "程式會辨識每一頁並和清冊比對。辨識完按「開始審核」：一次看一頁，填錯的先改紙本，"
             "按 Enter（已修改）或空白鍵（無異常），這頁的欄位都處理完就跳下一筆。"),
            (st(1), "第 2 步：登錄系統",
             "複製登錄清單，到財產系統用「報廢登錄書籤」批次登錄；書籤複製結果後回到程式，程式會問你要不要匯入。"),
            (st(2), "第 3 步：查當時單號",
             "系統勾不上（減損中）和清冊上已減損的品項，用書籤查當時的殘值處理清冊單號，查完貼回來。"),
            (st(3), "第 4、5 步：殘值處理清冊",
             "從系統下載殘值處理清冊 PDF，按「選擇殘值處理清冊…」選它，再按「第二輪比對」，確認清冊上的品項和已登錄的相符。"),
            (self.btn_labels, "其他",
             "右上角可以產生財產／物品標籤、設定快捷鍵。忘記怎麼用時，起步卡的「看操作導覽」可以再看一次。"),
        ]

    def start_tour(self):
        """操作導覽：一步一步框出畫面上的位置並說明。←／→ 或 Enter 換步，Esc 結束。"""
        self.end_tour(save=False)
        self._tour = dict(i=0, steps=self._tour_steps(), ring=[tk.Frame(self, bg=ACCENT) for _ in range(4)])
        self._close_hint()  # 導覽時先收起彈出的步驟說明，免得擋住
        edge = self._tour["box"] = tk.Frame(self, bg=ACCENT, padx=2, pady=2)  # 藍色外框
        box = tk.Frame(edge, bg=SURFACE, padx=18, pady=14)
        box.pack()
        self._tour["n"] = tk.Label(box, text="", bg=SURFACE, fg=TEXT2, font=(UI_FONT, 9))
        self._tour["n"].pack(anchor="w")
        self._tour["title"] = tk.Label(box, text="", bg=SURFACE, font=(UI_FONT, 13, "bold"))
        self._tour["title"].pack(anchor="w", pady=(2, 4))
        self._tour["text"] = tk.Label(box, text="", bg=SURFACE, fg=TEXT, wraplength=420, justify="left",
                                      font=(UI_FONT, 10))
        self._tour["text"].pack(anchor="w")
        row = tk.Frame(box, bg=SURFACE)
        row.pack(fill="x", pady=(12, 0))
        self.btn_tour_skip = ttk.Button(row, text="略過導覽", style="Link.TButton", command=self.end_tour)
        self.btn_tour_skip.pack(side="left")
        self.btn_tour_next = ttk.Button(row, text="下一步 ▶", style="Accent.TButton", command=lambda: self._tour_go(1))
        self.btn_tour_next.pack(side="right")
        self.btn_tour_prev = ttk.Button(row, text="◀ 上一步", command=lambda: self._tour_go(-1))
        self.btn_tour_prev.pack(side="right", padx=(0, 6))
        self._fit_styles(box)
        for seq, d in (("<Right>", 1), ("<Return>", 1), ("<Left>", -1)):
            self.bind(seq, lambda e, d=d: self._tour_key(e, d), add="+")
        self.bind("<Escape>", lambda e: self._tour_key(e, 0), add="+")
        self._tour_show()

    def _tour_on(self):
        return bool(getattr(self, "_tour", None))

    def _tour_key(self, e, d):
        if not self._tour_on():
            return None
        if self._key_repeat(e):
            return "break"
        if d:
            self._tour_go(d)
        else:
            self.end_tour()
        return "break"

    def _tour_go(self, d):
        t = self._tour
        i = t["i"] + d
        if i >= len(t["steps"]):
            return self.end_tour()
        t["i"] = max(0, i)
        self._tour_show()

    def _tour_show(self):
        t = self._tour
        target, title, text = t["steps"][t["i"]]
        n = len(t["steps"])
        t["n"].configure(text=f"操作導覽 {t['i'] + 1} / {n}")
        t["title"].configure(text=title)
        t["text"].configure(text=text)
        self.btn_tour_next.configure(text="完成 ✓" if t["i"] == n - 1 else "下一步 ▶")
        if t["i"]:
            self.btn_tour_prev.pack(side="right", padx=(0, 6))
        else:
            self.btn_tour_prev.pack_forget()
        self.update_idletasks()
        # 框出目標（四條藍線），說明卡放在目標下面（放不下就放上面），左右不超出視窗
        x = target.winfo_rootx() - self.winfo_rootx()
        y = target.winfo_rooty() - self.winfo_rooty()
        w, h, pad, th = target.winfo_width(), target.winfo_height(), 5, 3
        top, bot, lft, rgt = t["ring"]
        top.place(x=x - pad, y=y - pad, width=w + 2 * pad, height=th)
        bot.place(x=x - pad, y=y + h + pad - th, width=w + 2 * pad, height=th)
        lft.place(x=x - pad, y=y - pad, width=th, height=h + 2 * pad)
        rgt.place(x=x + w + pad - th, y=y - pad, width=th, height=h + 2 * pad)
        for r in t["ring"]:
            r.lift()
        box = t["box"]
        bw, bh = box.winfo_reqwidth(), box.winfo_reqheight()
        W, H = self.winfo_width(), self.winfo_height()
        bx = min(max(10, x + w // 2 - bw // 2), max(10, W - bw - 10))
        by = y + h + pad + 10
        card = self.start_card.winfo_children()[0] if self._start_shown else None
        if card is not None and str(target).startswith(str(card)):  # 起步卡上的按鈕：說明放在卡片下面，不蓋住其他列
            by = card.winfo_rooty() - self.winfo_rooty() + card.winfo_height() + 16
            bx = card.winfo_rootx() - self.winfo_rootx() + (card.winfo_width() - bw) // 2
        if by + bh > H - 10:
            by = max(10, y - pad - 10 - bh)
        box.place(x=bx, y=by)
        box.lift()
        self.btn_tour_next.focus_set()

    def end_tour(self, save=True):
        t = getattr(self, "_tour", None)
        if t:
            for w in (*t["ring"], t["box"]):
                w.destroy()
        self._tour = None
        self.after_idle(self._sync_hint)
        if save and not self._layout.get("tour_done"):
            self._layout["tour_done"] = True
            self._save_layout()

    def _show_start_card(self, on):
        if on == self._start_shown:
            return
        self._start_shown = on
        if on:
            for w in (self._step_wrap, self._prog_row, self.pw):
                w.pack_forget()
            self.start_card.pack(fill="both", expand=True)
        else:
            self.start_card.pack_forget()
            self._step_wrap.pack(fill="x")
            self._prog_row.pack(fill="x")
            self.pw.pack(fill="both", expand=True, padx=20, pady=(12, 16))
            self.after(50, self._restore_sashes)  # 起步卡時清單、預覽沒排版，分隔線重新放

    def _path_row(self, parent, r, label, var, kind=None):
        ttk.Label(parent, text=label).grid(row=r, column=0, sticky="w", pady=1)
        ent = ttk.Entry(parent, textvariable=var)
        ent.grid(row=r, column=1, sticky="ew", padx=8, pady=1)
        var.trace_add("write", lambda *a: self._refresh_counts_of_inputs())
        if kind:  # 選檔案（可以好幾個）或整個資料夾
            ttk.Button(parent, text="檔案…", width=7,
                       command=lambda: self._choose_file(kind)).grid(row=r, column=2, pady=1)
            ttk.Button(parent, text="資料夾…", width=8,
                       command=lambda: self._choose_file(kind, folder=True)).grid(row=r, column=3, pady=1, padx=(4, 0))
        else:
            ttk.Button(parent, text="瀏覽…", width=7, command=lambda: self._browse(var)).grid(row=r, column=2, pady=1)
        ttk.Button(parent, text="開啟", width=5,
                   command=lambda: self._open_folder(var)).grid(row=r, column=4, pady=1, padx=(4, 0))

    # ---------- 這批的資訊（類別、案名、單號）
    def _batch(self):
        """{"kind": 指定的類別（自動判斷是空的）, "name": 案名, "no": 單號}"""
        k = self.var_kind.get()
        return {"kind": k if k in ("財產", "物品") else "", "name": self.var_case.get().strip(),
                "no": self.var_docno.get().strip()}

    def _kind(self):
        """這批的類別：有指定用指定的；沒有就依清冊判斷（需求單對到的品項多數是哪種）。不知道是空字串。"""
        forced = self._batch()["kind"]
        if forced:
            return forced
        register = self.final[3] if self.final else self._label_register()
        return core.guess_kind(self._forms() if self.results else [], register)

    def _batch_text(self):
        b = self._batch()
        k = b["kind"] or (f"{self._kind()}（自動）" if self._kind() else KIND_AUTO)
        name = b["name"] if len(b["name"]) <= 14 else b["name"][:13] + "…"
        return f"{k}｜{name or '案名未填'}" + (f"｜單號 {b['no']}" if b["no"] else "")

    def _batch_chip(self, parent):
        """結果列右邊的「這批：財產｜案名」：點一下改。"""
        bg = ttk.Style(self).lookup("TFrame", "background") or BG_APP
        box = tk.Frame(parent, bg=bg)
        box.pack(side="right", padx=(6, 14))
        tk.Label(box, text="這批：", bg=bg, fg=TEXT2).pack(side="left")
        n = tk.Label(box, text=self._batch_text(), bg=bg, fg=ACCENT, cursor="hand2")
        n.pack(side="left")
        n.bind("<Button-1>", lambda e: self.open_batch_dialog())
        Tooltip(n, "這批的類別（財產／物品）、案名、單號；點一下修改")
        return n

    def _on_batch_change(self, *_):
        self._layout["batch"] = self._batch()
        if self._batch_after:
            self.after_cancel(self._batch_after)
        self._batch_after = self.after(400, self._batch_changed)  # 打字時等停下來

    def _batch_changed(self):
        if self._batch_after:
            self.after_cancel(self._batch_after)
        self._batch_after = None
        self._save_layout()
        self._refresh_batch()
        if self.final:
            ledger, _un, _probs, register = self.final
            if ledger is not None:  # 單號改了：重新檢查殘值處理清冊是不是這批的
                probs = core.ledger_self_check(ledger) + core.ledger_doc_check(ledger, self._batch()["no"])
                self.final = (ledger, _un, probs, register)
                self._refresh_ledger_tabs()
            self._mark_dirty()
            self._update_cards()

    def _refresh_batch(self):
        """類別或案名改了：更新「這批」的摘要和步驟說明（財產、物品在系統裡是不同頁面）。"""
        if not hasattr(self, "panels"):
            return
        self.lbl_batch.configure(text=self._batch_text())
        k = self._kind() or "物品"
        if self._hint_win:
            self._hint_body.configure(text=self.step_hint(self._hint_step))

    def open_batch_dialog(self):
        dlg = self._dialog("這批的資訊")
        frm = ttk.Frame(dlg, padding=16)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="這批的資訊", font=(UI_FONT, 14, "bold")).grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Label(frm, text="改了馬上生效，下次打開沿用；按「開始新的一批」會清空。", style="Sub.TLabel"
                  ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(2, 12))
        guess = core.guess_kind(self._forms() if self.results else [],
                                self.final[3] if self.final else self._label_register())
        rows = (("類別", ttk.Combobox(frm, textvariable=self.var_kind, values=(KIND_AUTO, "財產", "物品"),
                                       state="readonly", width=12),
                 "財產的單價和清冊的「列帳價值」比，物品和「帳面價值」比；登錄清單、步驟說明也會跟著換。\n"
                 + (f"自動判斷：依清冊，這批是{guess}。" if guess else "自動判斷：依清冊上對到的品項（還判斷不出來）。")),
                ("案名", ttk.Entry(frm, textvariable=self.var_case, width=36),
                 "報表檔名和報表總覽會帶上案名。"),
                ("單號", ttk.Entry(frm, textvariable=self.var_docno, width=36),
                 "登錄系統、建好減損異動單後才有，可以先空著（好幾個用「、」隔開）。\n"
                 "第二輪比對時：空著會從殘值處理清冊自動填入；有填的話，殘值處理清冊不是這個單號會提醒你。\n"
                 "查當時單號時，查到這批自己的單號會去掉。"))
        self._batch_widgets = {}
        for i, (label, w, hint) in enumerate(rows):
            ttk.Label(frm, text=label).grid(row=2 + 2 * i, column=0, sticky="w", padx=(0, 10))
            w.grid(row=2 + 2 * i, column=1, sticky="w")
            ttk.Label(frm, text=hint, style="Sub.TLabel", justify="left"
                      ).grid(row=3 + 2 * i, column=1, sticky="w", pady=(2, 10))
            self._batch_widgets[label] = w
        b = ttk.Frame(frm)
        b.grid(row=9, column=0, columnspan=2, sticky="e")

        def close():
            self._batch_changed()  # 馬上套用，不等打字停下來
            dlg.destroy()
        ttk.Button(b, text="完成", style="Accent.TButton", command=close).pack(side="right")
        dlg.protocol("WM_DELETE_WINDOW", close)
        dlg.bind("<Return>", lambda e: close())
        rows[1][1].focus_set()
        return dlg

    def _folder_chip(self, parent, name, var, kind=None):
        """摘要：「名稱：檔名」或「名稱：N 個檔案」。滑鼠停著顯示完整路徑。
        需求單掃描、清冊：點一下選別的檔案；其他：點一下開啟資料夾。
        回傳顯示檔案數的標籤。"""
        box = tk.Frame(parent, bg=SURFACE)
        box.pack(side="left", padx=(0, 22), before=parent.winfo_children()[0])
        tk.Label(box, text=name + "：", bg=SURFACE, fg=TEXT2).pack(side="left")
        n = tk.Label(box, text="", bg=SURFACE, cursor="hand2")
        n.pack(side="left")
        if kind == "forms":
            n.bind("<Button-1>", lambda e: self._choose_file(kind))
            Tooltip(n, lambda: "\n".join([str(p) for p in self._form_files()] or ["還沒選檔案"])
                    + "\n（點一下換檔案，可以按住 Ctrl 選好幾個；要用整個資料夾請按右上「資料夾」）")
        elif kind:
            n.bind("<Button-1>", lambda e: self._choose_file(kind))
            Tooltip(n, lambda: f"{_paths_text(var.get())}\n（點一下換檔案，可以選好幾個；要用整個資料夾請按右上「資料夾」）")
        else:
            n.bind("<Button-1>", lambda e: self._open_folder(var))
            Tooltip(n, lambda: f"{var.get()}\n（點一下開啟資料夾；要換資料夾請按右上「資料夾」）")
        return n

    def _choose_file(self, kind, folder=False):
        """選需求單掃描 PDF、清冊 Excel 或殘值處理清冊 PDF：可以一次選好幾個檔案（Ctrl／Shift），
        或 folder=True 選整個資料夾（裡面的檔案全部用）。記住下次打開沿用。"""
        var, default, what, types = {
            "forms": (self.var_forms, "需求單掃描", "需求單掃描", [("PDF", "*.pdf")]),
            "register": (self.var_register, "清冊", "清冊",
                         [("Excel", " ".join("*" + e for e in core.REGISTER_EXTS))]),
            "ledger": (self.var_ledger, "殘值處理清冊", "殘值處理清冊", [("PDF", "*.pdf")]),
        }[kind]
        cur = _parts(var.get())
        first = cur[0] if cur else None
        start = (first.parent if first.is_file() else first) if first and first.exists() else core.HERE / default
        if folder:
            d = filedialog.askdirectory(parent=self, title=f"選擇{what}資料夾（裡面的檔案全部用）",
                                        initialdir=str(start), mustexist=True)
            if not d:
                return False
            value = str(Path(d))
        else:
            fs = filedialog.askopenfilenames(parent=self, title=f"選擇{what}檔（可以按住 Ctrl 選好幾個）",
                                             initialdir=str(start), filetypes=types)
            if not fs:
                return False
            if isinstance(fs, str):  # 有些 Tk 版本回傳一個字串
                fs = self.tk.splitlist(fs)
            fs = sorted(map(Path, fs), key=lambda p: p.name)
            value = PATH_SEP.join(map(str, fs))
        inputs = self._layout.setdefault("inputs", {})
        inputs[kind] = value  # 先記再換路徑：換路徑時會看是不是自己選的資料夾
        var.set(value)
        self._refresh_counts_of_inputs()
        self._save_layout()
        return True

    # ---------- 查清冊：輸入編號、分號，看清冊上的資料
    FIND_MAX = 300  # 清單最多列幾筆

    def open_register_search(self):
        """「查清冊」視窗：不用選需求單，打編號（一部分也可以）、分號就列出清冊上符合的品項。"""
        fd = getattr(self, "fd", None)
        if fd and fd["dlg"].winfo_exists():
            fd["dlg"].lift()
            return
        dlg = self._dialog("查清冊")
        frm = ttk.Frame(dlg, padding=18)
        frm.pack(fill="both", expand=True)
        fd = self.fd = dict(dlg=dlg, items=[], reg=None, job=None)
        ttk.Label(frm, text="查清冊", font=(UI_FONT, 13, "bold")).pack(anchor="w")
        ttk.Label(frm, text="編號打一部分也可以；分號前面的 0 不用打，可以寫一段（1-9）。只填一個也可以。",
                  style="Sub.TLabel").pack(anchor="w", pady=(2, 10))
        q = ttk.Frame(frm)
        q.pack(fill="x", pady=(0, 6))
        fd["var_id"], fd["var_sub"] = tk.StringVar(), tk.StringVar()
        ttk.Label(q, text="編號").pack(side="left")
        fd["ent_id"] = ttk.Entry(q, textvariable=fd["var_id"], width=24)
        fd["ent_id"].pack(side="left", padx=(6, 16))
        ttk.Label(q, text="分號").pack(side="left")
        fd["ent_sub"] = ttk.Entry(q, textvariable=fd["var_sub"], width=12)
        fd["ent_sub"].pack(side="left", padx=(6, 16))
        fd["btn_clear"] = ttk.Button(q, text="清除", command=self._find_clear)
        fd["btn_clear"].pack(side="left")
        fd["lbl"] = ttk.Label(frm, text=" ")
        fd["lbl"].pack(anchor="w", pady=(2, 4))
        lf = ttk.Frame(frm)
        lf.pack(fill="both", expand=True)
        cols = (("key", "編號－分號", 190, "w"), ("name", "名稱", 210, "w"), ("price", "單價", 90, "e"),
                ("date", "購置日期", 90, "center"), ("keeper", "保管人", 90, "w"), ("status", "狀態", 80, "center"))
        tv = fd["tree"] = ttk.Treeview(lf, columns=[c[0] for c in cols], show="headings", height=8, selectmode="browse")
        for c, t, w, a in cols:
            tv.heading(c, text=t)
            tv.column(c, width=w, minwidth=40, stretch=c == "name", anchor=a)
        tv.tag_configure("gone", foreground=ORANGE)
        sb = ttk.Scrollbar(lf, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        # 下面列出選到那一筆的全部資料（清單放不下的廠牌、型式、保管單位…）
        det = ttk.Frame(frm)
        det.pack(fill="x", pady=(10, 0))
        fd["det"] = {}
        for i, k in enumerate(FIND_FIELDS):
            r, c = divmod(i, 2)
            ttk.Label(det, text=k, style="Sub.TLabel").grid(row=r, column=c * 2, sticky="nw", padx=(0, 10), pady=1)
            v = fd["det"][k] = ttk.Label(det, text=" ", wraplength=270, justify="left")
            v.grid(row=r, column=c * 2 + 1, sticky="nw", pady=1)
            det.columnconfigure(c * 2 + 1, weight=1, minsize=280)
        b = ttk.Frame(frm)
        b.pack(fill="x", pady=(10, 0))
        ttk.Button(b, text="關閉", command=dlg.destroy).pack(side="right")
        for v in (fd["var_id"], fd["var_sub"]):
            v.trace_add("write", lambda *a: self._find_later())
        for e in (fd["ent_id"], fd["ent_sub"]):
            e.bind("<Return>", lambda ev: self._find_run())
            e.bind("<Down>", lambda ev: self._find_move(1))
            e.bind("<Up>", lambda ev: self._find_move(-1))
        tv.bind("<<TreeviewSelect>>", lambda e: self._find_show())
        self._fit_styles(frm)
        self._find_run()
        dlg.after(80, fd["ent_id"].focus_force)

    def _find_later(self):
        """打字停一下再查（清冊可能上萬筆，不要每個字都查）。"""
        fd = self.fd
        if fd["job"]:
            fd["dlg"].after_cancel(fd["job"])
        fd["job"] = fd["dlg"].after(150, self._find_run)

    def _find_clear(self):
        fd = self.fd
        fd["var_id"].set("")
        fd["var_sub"].set("")
        self._find_run()
        fd["ent_id"].focus_set()

    def _find_run(self):
        fd = self.fd
        if fd["job"]:
            fd["dlg"].after_cancel(fd["job"])
            fd["job"] = None
        a, b = fd["var_id"].get().strip(), fd["var_sub"].get().strip()
        reg = self._label_register()
        items = reg.search(a, b) if reg else []
        if reg is None:
            files = self._register_files()
            ld = self.reg_cache.current()
            if files and not (ld is not None and ld.done.is_set() and ld.error is not None):
                txt, color = "清冊還在讀，讀好會自動查…", TEXT2
                fd["job"] = fd["dlg"].after(300, self._find_run)
            else:
                txt, color = ("清冊讀不到，請檢查檔案。" if files else "還沒選清冊：請先關掉這個視窗，在第 1 步選清冊 Excel。"), RED
        elif not a and not b:
            txt, color = f"清冊共 {len(reg)} 筆，請輸入編號或分號。", TEXT2
        elif not items:
            txt, color = "清冊上沒有符合的品項。", RED
        else:
            more = f"（只列前 {self.FIND_MAX} 筆，請多打幾個字）" if len(items) > self.FIND_MAX else ""
            txt, color = f"找到 {len(items)} 筆{more}", TEXT
        fd["lbl"].configure(text=txt, foreground=color)
        tv = fd["tree"]
        tv.delete(*tv.get_children())
        fd["items"] = items = items[:self.FIND_MAX]
        for i, it in enumerate(items):
            v = it.values
            tv.insert("", "end", iid=str(i), tags=("gone",) if it.status and "現存" not in it.status else (), values=(
                f"{v.get('編號', '')}－{v.get('分號', '')}", v.get("名稱", ""), core.register_value("單價", it) or "",
                v.get("購置日期", ""), v.get("保管人", ""), it.status or "—"))
        if items:
            tv.selection_set("0")
        self._find_show()

    def _find_move(self, step):
        """在輸入框按 ↑↓：換看上一筆、下一筆，不用離開輸入框。"""
        tv = self.fd["tree"]
        n = len(self.fd["items"])
        if n:
            cur = int(tv.selection()[0]) if tv.selection() else -1
            i = str(min(n - 1, max(0, cur + step)))
            tv.selection_set(i)
            tv.see(i)
        return "break"

    def _find_show(self):
        """下面的詳細資料：選到的那一筆；這次掃描裡有它的需求單就寫在哪一頁。"""
        fd = self.fd
        sel = fd["tree"].selection()
        it = fd["items"][int(sel[0])] if sel and int(sel[0]) < len(fd["items"]) else None
        vals = {}
        if it is not None:
            vals = {k: core.register_value(k, it) if k in core.REGISTER_COLUMNS else it.values.get(k) for k in FIND_FIELDS}
            vals["狀態"] = it.status
            key = core.match_key(it.values.get("編號"), it.values.get("分號"))
            pages = [f"{_short_name(f.file)} {core.page_text(f)}" for f in self._forms() if f.ok and f.mkey == key]
            vals["這次的需求單"] = "、".join(pages[:3]) + ("…" if len(pages) > 3 else "") if pages else "沒有"
        for k, lb in fd["det"].items():
            lb.configure(text=" " if it is None else vals.get(k) or "—")

    # ---------- 需求單掃描：選的檔案、資料夾；沒選過只用預設資料夾裡最新的一份
    def _is_default(self, kind, var, folder):
        """還沒自己選過，用的是程式旁的預設資料夾。"""
        v = var.get()
        return v == str(core.HERE / folder) and (self._layout.get("inputs") or {}).get(kind) != v

    def _form_files(self):
        """這次要比對的需求單掃描檔：選的檔案和資料夾裡的 PDF。
        還沒選過（程式旁的「需求單掃描」資料夾）只用最新的一份，舊的掃描檔不會一起跑。"""
        fs = self._pdfs(self.var_forms.get())
        if len(fs) > 1 and self._is_default("forms", self.var_forms, "需求單掃描"):
            return [max(fs, key=lambda f: f.stat().st_mtime)]
        return fs

    def _toggle_folders(self):
        if self.folder_grid.winfo_ismapped():
            self.folder_grid.pack_forget()
            self.btn_folders.configure(text="資料夾 ▾")
        else:
            self.folder_grid.pack(fill="x", after=self._fold_row)
            self.btn_folders.configure(text="資料夾 ▴")
        self.after_idle(self._adapt)  # 展開時下面空間變少：小步驟說明先收起來

    def _build_review(self):
        """審核模式右邊的面板：一次一頁，主要動作做大按鈕＋快速鍵，做完自動跳下一筆。"""
        self.review_panel = ttk.Frame(self.pw, style="Card.TFrame", padding=4)
        rp = tk.Frame(self.review_panel, bg=SURFACE, padx=18, pady=14)
        rp.pack(fill="both", expand=True, padx=6, pady=4)
        top = tk.Frame(rp, bg=SURFACE)
        top.pack(fill="x")
        tk.Label(top, text="審核待處理", bg=SURFACE, font=(UI_FONT, 12, "bold")).pack(side="left")
        self.lbl_rv_count = tk.Label(top, text="", bg=SURFACE, fg=TEXT2)
        self.lbl_rv_count.pack(side="right")
        self.rv_bar = ttk.Progressbar(rp, mode="determinate")
        self.rv_bar.pack(fill="x", pady=(8, 14))
        krow = tk.Frame(rp, bg=SURFACE)  # 編號和結果同一列
        krow.pack(fill="x")
        self.lbl_rv_key = tk.Label(krow, text="", bg=SURFACE, font=("Consolas", 18, "bold"), anchor="w")
        self.lbl_rv_key.pack(side="left")
        self.lbl_rv_badge = tk.Label(krow, text="", bg=SURFACE, font=(UI_FONT, 9, "bold"), padx=8, pady=1)
        self.lbl_rv_badge.pack(side="left", padx=(10, 0))
        self.lbl_rv_where = tk.Label(rp, text="", bg=SURFACE, fg=TEXT2, anchor="w", justify="left", wraplength=340)
        self.lbl_rv_where.pack(anchor="w", pady=(4, 10), fill="x")
        # 下方的動作按鈕固定在面板底部（先排，空間不夠時不會被上面的欄位擠掉）
        bottom = tk.Frame(rp, bg=SURFACE)
        bottom.pack(side="bottom", fill="x")
        # 有問題的欄位：放在可以捲動的區域，欄位多的時候用滾輪看
        box = tk.Frame(rp, bg=SURFACE)
        box.pack(fill="both", expand=True)
        self.rv_scroll = tk.Canvas(box, bg=SURFACE, highlightthickness=0, bd=0)
        self.rv_vsb = ttk.Scrollbar(box, orient="vertical", command=self.rv_scroll.yview)
        self.rv_scroll.configure(yscrollcommand=self.rv_vsb.set)
        self.rv_scroll.pack(side="left", fill="both", expand=True)
        self.rv_issues = tk.Frame(self.rv_scroll, bg=SURFACE)
        self._rv_win = self.rv_scroll.create_window(0, 0, anchor="nw", window=self.rv_issues)
        self.rv_issues.bind("<Configure>", lambda e: self._rv_scroll_update())
        self.rv_scroll.bind("<Configure>", lambda e: (self.rv_scroll.itemconfigure(self._rv_win, width=e.width),
                                                      self._rv_scroll_update()))
        for w in (self.rv_scroll, self.rv_issues):
            w.bind("<MouseWheel>", self._rv_wheel)
            w.bind("<Button-4>", lambda e: self.rv_scroll.yview_scroll(-2, "units"))
            w.bind("<Button-5>", lambda e: self.rv_scroll.yview_scroll(2, "units"))
        rp = bottom  # 以下（說明、按鈕）都放在底部固定區
        self.lbl_rv_hint = tk.Label(rp, text="處理完會自動跳到下一筆", bg=SURFACE, fg=TEXT2, anchor="w", justify="left",
                                    wraplength=340)
        self.lbl_rv_hint.pack(anchor="w", fill="x", pady=(10, 0))
        self.rv_btns = {}
        for key, text, style, cmd in (
                ("fixed", "已修改　（Enter）", "BigAccent.TButton", self.rv_fixed),
                ("ok", "整頁無異常　（Space）", "Big.TButton", self.rv_ok),
                ("correct", "更正編號／分號…　（E）", "Big.TButton", self.correct_key),
                ("notreg", "無法登錄　（N）", "Big.TButton", self.rv_notreg)):
            b = ttk.Button(rp, text=text, style=style, command=cmd, takefocus=0)
            b.pack(fill="x", pady=(6, 0))
            self.rv_btns[key] = b
        nav = tk.Frame(rp, bg=SURFACE)  # 上一筆、下一筆各佔一半，不會被擠出面板
        nav.pack(fill="x", pady=(12, 0))
        nav.columnconfigure((0, 1), weight=1, uniform="nav")
        self.rv_btns["prev"] = ttk.Button(nav, text="◀ 上一筆", takefocus=0, command=lambda: self.goto_problem(-1))
        self.rv_btns["prev"].grid(row=0, column=0, sticky="ew", padx=(0, 3))
        self.rv_btns["skip"] = ttk.Button(nav, text="下一筆 ▶（Tab）", takefocus=0, command=lambda: self.goto_pending(1))
        self.rv_btns["skip"].grid(row=0, column=1, sticky="ew", padx=(3, 0))
        ttk.Button(rp, text="回到全部頁面（Esc）", style="Link.TButton", takefocus=0,
                   command=self.exit_review).pack(fill="x", pady=(6, 0))
        for key in ("fixed", "ok", "correct", "notreg"):
            Tooltip(self.rv_btns[key], {
                "fixed": "需求單確實填錯，紙本已經改好",
                "ok": "程式讀錯或判斷錯了，這頁其實沒問題",
                "correct": "編號或分號讀錯、寫錯：改成正確的，馬上重新比對。\n這頁讀不到編號時：照紙本自己填，一樣會比對",
                "notreg": "財產系統登錄不了（多半之前報廢過）：不列入比對",
            }[key])
        # 審核模式的快速鍵（只在主視窗；對話框、搜尋框裡不會觸發）
        for seq, fn in (("<Return>", self.rv_fixed), ("<KP_Enter>", self.rv_fixed), ("<space>", self.rv_ok),
                        ("<Tab>", lambda: self.goto_pending(1)), ("<Escape>", self.exit_review)):
            self.bind(seq, lambda e, fn=fn: self._rv_key(e, fn))

    def _rv_scroll_update(self):
        """有問題的欄位區：內容比區域高才顯示捲軸。"""
        c = self.rv_scroll
        c.configure(scrollregion=c.bbox("all") or (0, 0, 0, 0))
        need = self.rv_issues.winfo_reqheight() > c.winfo_height() + 1
        if need and not self.rv_vsb.winfo_manager():
            self.rv_vsb.pack(side="right", fill="y", before=c)
        elif not need and self.rv_vsb.winfo_manager():
            self.rv_vsb.pack_forget()
            c.yview_moveto(0)

    def _rv_wheel(self, e):
        if self.rv_vsb.winfo_manager():
            self.rv_scroll.yview_scroll(-e.delta // 120 * 2 or (-1 if e.delta > 0 else 1), "units")

    # ---------- 審核模式（一次一頁）
    def _can_review(self):
        return self.final is not None and not self._running() and bool(self.results)

    def enter_review(self):
        self.var_mode.set("review")
        self._apply_mode()

    def exit_review(self):
        self.var_mode.set("list")
        self._apply_mode()

    def _apply_mode(self):
        review = self.var_mode.get() == "review"
        if review == self._in_review:
            return
        if review and not self._can_review():
            self.var_mode.set("list")
            return
        w = max(1, self.pw.winfo_width())
        if review:
            try:
                self._split_h = round(self.pw.sash_coord(0)[0] / w, 4)  # 記住清單模式的分隔線
            except tk.TclError:
                pass
            self.pw.forget(self.left_card)
            self.pw.add(self.review_panel, minsize=340, stretch="never", width=self._review_width())
            self.act.pack_forget()
            self._step_wrap.pack_forget()  # 審核時專心看需求單：步驟說明先收起來
            self._in_review = True
            self._review_set = {i for i in self.results if self._row_status(i) in (DIFF, CHECK)}
            self._size_review_panel()
            if self._pending() and (self.shown is None or self._row_status(self.shown) not in (DIFF, CHECK)):
                self.goto_pending(1)
            else:
                self._show(self.shown)
            self.canvas.focus_set()
        else:
            self.pw.forget(self.review_panel)
            self.pw.add(self.left_card, before=self.right_pane, minsize=300, stretch="always")
            self._step_wrap.pack(fill="x", before=self._prog_row)
            self._in_review = False
            self._update_action_buttons()
            frac = getattr(self, "_split_h", 0.42)
            self.after_idle(lambda: self.pw.sash_place(0, int(self.pw.winfo_width() * frac), 0))
            if self.shown is not None and self._is_listed(str(self.shown)):
                self.tree.see(str(self.shown))
        self._update_cards()
        self._need_key = None  # 切換模式後下面那塊高度不同：重新量一次
        self.after(60, self._fit_details_soon)

    def _key_repeat(self, e):
        """這次按鍵要不要忽略：按住不放的自動重複（還沒放開又來一次），或 DEBOUNCE_MS 內又按同一個鍵。"""
        k = e.keysym
        now = time.monotonic()
        seen = getattr(self, "_key_seen", {})
        self._key_seen = seen
        # 還按著：系統自動重複會一直送「按下」（間隔不到 1 秒）。超過 1 秒才又來，表示「放開」漏掉了，當成新的一次
        held = k in self._held and now - seen.get(k, 0) < 1.1
        seen[k] = now
        self._held.add(k)
        if held or now - self._key_last.get(k, 0) < DEBOUNCE_MS / 1000:
            return True
        self._key_last[k] = now
        return False

    def _rv_key(self, e, fn):
        if not self._in_review or isinstance(e.widget, (ttk.Entry, tk.Entry)):
            return None
        if self._key_repeat(e):
            return "break"
        fn()
        return "break"

    def _rv_pending_now(self):
        return self.shown in self.results and self._row_status(self.shown) in (DIFF, CHECK)

    def _rv_next(self):
        if self._pending():
            self.goto_pending(1)
        else:
            self._update_review_panel()

    def _rv_status(self):
        return self._row_status(self.shown) if self.shown in self.results else None

    def _open_fields(self, idx=None):
        """這頁還沒處理的欄位：(不一致的欄位名稱, 需確認的欄位名稱)。"""
        idx = self.shown if idx is None else idx
        if idx not in self.results:
            return [], []
        det = self._eff(idx)[1]
        return [d[2] for d in det if d[5] == DIFF], [d[2] for d in det if d[5] == CHECK]

    def fix_fields(self, names, on=True):
        """單一欄位已修改（紙本這一格改好了）。同一張需求單拆開的其他件，同一個欄位一起標。"""
        if self.shown not in self.results or not names:
            return
        idxs = [self.shown, *self._siblings(self.shown)]
        with self.ov.batch():
            for j in idxs:
                for d in self._eff(j)[1]:
                    if d[2] in names and (d[5] in (DIFF, CHECK) if on else self.ov.has_fixed_field(d)):
                        self.ov.set_fixed_field(d, on)
        self._after_mark(idxs)

    def _rv_after(self):
        """審核模式：這頁都處理完才跳下一筆；還有沒處理的欄位就留在這頁。"""
        if not self._rv_pending_now():
            return self._rv_next()
        return self._update_review_panel()

    def rv_fixed(self):
        st = self._rv_status()
        if st == FIXED:  # 回到剛處理過的頁：再按一次是取消
            return self.toggle_fixed()
        if st not in (DIFF, CHECK):
            return None
        diff, check = self._open_fields()
        if diff or check:
            # 先標不一致的欄位；需確認的留給使用者一格一格看（再按 Enter＝已修改、Space＝無異常）
            self.fix_fields(set(diff or check))
        elif core.can_fix(self._eff(self.shown)[0]):  # 沒有欄位明細（例如沒讀到編號）：整頁標
            self.toggle_fixed()
        return self._rv_after()

    def rv_ok(self):
        st = self._rv_status()
        if st == CONFIRMED and self.ov.has_page(self.results[self.shown][0]):
            return self.mark_page(False)
        if st not in (DIFF, CHECK):
            return None
        self.mark_page(True)
        return self._rv_next()

    def rv_notreg(self):
        st = self._rv_status()
        if st == NOTREG:
            return self.toggle_notreg()
        if st not in (DIFF, CHECK):
            return None
        self.toggle_notreg()
        return self._rv_next()

    def _update_review_panel(self):
        if not self._in_review:
            return
        pend = [i for i in sorted(self.results) if self._row_status(i) in (DIFF, CHECK)]
        self._review_set |= set(pend)
        total = len(self._review_set)
        done = total - len(pend)
        self.lbl_rv_count.configure(text=f"已處理 {done} / {total}")
        self.rv_bar.configure(maximum=max(1, total), value=done if total else 1)
        for w in self.rv_issues.winfo_children():
            w.destroy()
        cur = self.shown if self.shown in self.results else None
        if not pend:
            self.lbl_rv_key.configure(text="全部處理完了 ✓", font=(UI_FONT, 17, "bold"))
            self.lbl_rv_badge.configure(text="", bg=SURFACE)
            nxt = "回到全部頁面後按「下一步：登錄系統」。" if self.first_round else "按上方「開啟報表」看比對結果。"
            self.lbl_rv_where.configure(text="沒有不一致、需確認的頁了。\n" + nxt)
            ttk.Button(self.rv_issues, text="回到全部頁面", style="Accent.TButton", takefocus=0,
                       command=self.exit_review).pack(anchor="w")
            for b in self.rv_btns.values():
                b.configure(state="disabled")
            return
        if cur is None:
            return
        (f, item, res, note), det = self._eff(cur)
        self.lbl_rv_key.configure(text=f.key if f.ok and f.key else "（沒讀到編號）", font=("Consolas", 18, "bold"))
        self.lbl_rv_badge.configure(text=sym(res), bg=BG[res], fg=FG[res])
        name = f.values.get("名稱", "") if f.ok else ""
        where = f"{f.file}　{self._page_label(f.file, f.page, f.part)}" + ((f"　{name}" if self._size and self._size[1] else f"\n{name}") if name else "")
        if item:
            where += f"\n↔ 殘值處理清冊第 {item.page} 頁"
        self.lbl_rv_where.configure(text=where)
        probs = [d for d in det if d[5] in (DIFF, CHECK)]
        handled = [d for d in det if d[5] in (FIXED, CONFIRMED) and str(d[6]).startswith("原判定")]
        if cur != getattr(self, "_rv_last", None):  # 換頁：捲回最上面
            self._rv_last = cur
            self.rv_scroll.yview_moveto(0)
        wrap = max(200, self.rv_scroll.winfo_width() - 40)
        for d in probs + handled:  # 還沒處理的在上面；處理過的（✓）列在下面，看得出這頁還剩哪些
            fname, fv, lv, r, why = d[2:7]
            rv = d[7] if len(d) > 7 else None
            box = tk.Frame(self.rv_issues, bg=BG[r], padx=12, pady=8)
            box.pack(fill="x", pady=(0, 6))
            tk.Label(box, text=f"{fname}　{sym(r)}", bg=BG[r], fg=FG[r], font=(UI_FONT, 10, "bold"), anchor="w").pack(anchor="w")
            if self.first_round:
                vals = [f"需求單　{fv or '—'}", f"清冊　　{'—' if rv is None else rv}"]
            else:
                vals = ([f"已登錄　{fv}"] if fv else []) + [f"殘值處理清冊　{'—' if lv is None else lv}",
                                                          f"清冊　　{'—' if rv is None else rv}"]
            tk.Label(box, text="\n".join(vals), bg=BG[r], font=("Consolas", 10), anchor="w", justify="left",
                     wraplength=wrap).pack(anchor="w")
            if why:
                tk.Label(box, text=why, bg=BG[r], fg=TEXT2, anchor="w", justify="left", wraplength=wrap).pack(anchor="w")
        if not probs and note and (not handled or res in (DIFF, CHECK)):  # 整頁的問題（例如編號重複）
            tk.Label(self.rv_issues, text=note, bg=BG[res], fg=FG[res], padx=12, pady=8, anchor="w", justify="left",
                     wraplength=wrap).pack(fill="x")
        for w in self.rv_issues.winfo_children():  # 滑鼠在欄位上也能用滾輪捲
            for x in (w, *w.winfo_children()):
                x.bind("<MouseWheel>", self._rv_wheel)
                x.bind("<Button-4>", lambda e: self.rv_scroll.yview_scroll(-2, "units"))
                x.bind("<Button-5>", lambda e: self.rv_scroll.yview_scroll(2, "units"))
        self.after_idle(self._rv_scroll_update)
        pending_now = res in (DIFF, CHECK)
        idle = self.final is not None and not self._running()
        k = self._key
        page_marked = res == CONFIRMED and self.ov.has_page(self.results[cur][0])
        tgt = [d[2] for d in probs if d[5] == DIFF] or [d[2] for d in probs]  # 按「已修改」會標的欄位
        fix_txt = "取消已修改" if res == FIXED else "已修改" + (
            f"：{'、'.join(tgt)}" if 0 < len(tgt) <= 2 else f"（{len(tgt)} 個欄位）" if tgt else "")
        self.rv_btns["fixed"].configure(
            text=fix_txt + self._keys_hint("Enter", k("fixed")),
            state="normal" if (pending_now or res == FIXED) and core.can_fix(self._eff(cur)[0]) else "disabled")
        self.rv_btns["ok"].configure(
            text=("取消標記" if page_marked else "其餘欄位無異常" if handled and pending_now else "整頁無異常")
            + self._keys_hint("Space", k("page_ok")),
            state="normal" if pending_now or page_marked else "disabled")
        self.rv_btns["notreg"].configure(
            text=("取消無法登錄" if res == NOTREG else "無法登錄") + self._keys_hint(k("notreg")),
            state="normal" if (pending_now or res == NOTREG) and idle else "disabled")
        self.rv_btns["correct"].configure(text=self._correct_text(f) + "…" + self._keys_hint(k("correct")),
                                          state="normal" if idle and res != EXCLUDED else "disabled")
        self.rv_btns["prev"].configure(text="◀ 上一筆" + self._keys_hint(k("prev")), state="normal")
        self.rv_btns["skip"].configure(text="下一筆 ▶" + self._keys_hint(k("next") or "Tab"),
                                       state="normal" if len(pend) > 1 or not pending_now else "disabled")
        self.lbl_rv_hint.configure(text=(
            f"這頁還有 {len(probs)} 個欄位要處理，都處理完才會跳到下一筆" if handled and probs else
            "欄位處理完了，但這頁還有要確認的（見上面）：看過按 Enter（已修改）或 Space（無異常）" if handled else
            "這頁的欄位都處理完才會跳到下一筆") if pending_now else
                                   f"這頁已處理（{res}）。要改的話按下面的取消，或按 {k('next') or 'Tab'} 到下一筆")

    # ---------- 步驟條
    # ---------- 步驟說明（彈出的小視窗，不佔版面）
    _hint_win = None

    def step_hint(self, i):
        """第 i 步的小步驟 a、b、c…（財產、物品在系統裡是不同頁面）。"""
        return substeps_text(i, self._kind() or "物品")

    def toggle_hint(self):
        """按「ⓘ 步驟說明」：打開或關掉。記住開關，換步驟時跟著顯示那一步的說明。"""
        self._layout["hint_open"] = not self._hint_win
        self._save_layout()
        self._close_hint()
        self._sync_hint()

    def _close_hint(self):
        if self._hint_win:
            try:
                self._hint_win.destroy()
            except tk.TclError:
                pass
        self._hint_win = None

    def _sync_hint(self):
        """要開著的時候：顯示目前這一步的說明，放在「ⓘ 步驟說明」正下方（蓋在清單上面，不推擠版面）。"""
        if not hasattr(self, "panels"):
            return
        # 剛換步驟時面板還沒畫出來（winfo_ismapped 還是 False），所以看有沒有排進版面
        want = (self._layout.get("hint_open") and not self._in_review and getattr(self, "_tour", None) is None
                and self._step_wrap.winfo_manager() and self.panels[self._view]["frame"].winfo_manager())
        if not want:
            self._close_hint()
            return
        if self._hint_win and self._hint_step != self._view:
            self._close_hint()
        if not self._hint_win:
            i = self._hint_step = self._view
            win = self._hint_win = tk.Toplevel(self)
            win.wm_overrideredirect(True)
            win.transient(self)
            box = tk.Frame(win, bg=SURFACE, highlightthickness=1, highlightbackground=ACCENT, padx=14, pady=10)
            box.pack(fill="both", expand=True)
            head = tk.Frame(box, bg=SURFACE)
            head.pack(fill="x")
            tk.Label(head, text=f"第 {i + 1} 步：{STEPS[i][0]}", bg=SURFACE, fg=ACCENT,
                     font=(UI_FONT, 10, "bold")).pack(side="left")
            x = tk.Label(head, text="✕", bg=SURFACE, fg=TEXT2, cursor="hand2", font=(UI_FONT, 10), padx=4)
            x.pack(side="right")
            x.bind("<Button-1>", lambda e: self.toggle_hint())
            Tooltip(x, "關掉（之後按「ⓘ 步驟說明」再打開）")
            self._hint_body = tk.Label(box, text=self.step_hint(i), bg=SURFACE, fg=TEXT, justify="left",
                                       anchor="w", wraplength=640, font=(UI_FONT, 10))
            self._hint_body.pack(anchor="w", pady=(6, 0))
        self._place_hint()

    def _place_hint(self):
        win = self._hint_win
        if not win:
            return
        link = self.panels[self._hint_step]["hint"]
        try:
            win.update_idletasks()
            x = link.winfo_rootx() - 4
            x = max(self.winfo_rootx() + 4, min(x, self.winfo_rootx() + self.winfo_width() - win.winfo_reqwidth() - 8))
            win.geometry(f"+{x}+{link.winfo_rooty() + link.winfo_height() + 6}")
        except tk.TclError:
            pass

    def _view_step(self, k):
        self._view = k
        self._update_cards()

    def _draw_step(self, i, state, viewed):
        s = self.steps[i]
        cv = s["cv"]
        cv.delete("all")
        if state == "done":
            cv.create_oval(2, 2, 26, 26, fill=GREEN_DOT, outline="")
            cv.create_text(14, 14, text="✓", fill="#ffffff", font=(UI_FONT, 10, "bold"))
        elif state == "cur":
            cv.create_oval(2, 2, 26, 26, fill=ACCENT, outline="")
            cv.create_text(14, 14, text=str(i + 1), fill="#ffffff", font=(UI_FONT, 10, "bold"))
        else:
            cv.create_oval(2, 2, 26, 26, fill=SURFACE, outline=LINE, width=1.5)
            cv.create_text(14, 14, text=str(i + 1), fill=TEXT2, font=(UI_FONT, 10, "bold"))
        s["title"].configure(fg=ACCENT if viewed else (TEXT if state != "todo" else TEXT2))

    # ---------- 版面記憶（分隔線位置）
    def _load_layout(self):
        try:
            return json.loads(core.data_path(LAYOUT_FILE).read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}

    def _save_layout(self):
        try:
            w, h = self.pw.winfo_width(), self.vp.winfo_height()
            if w < 100 or h < 100:  # 視窗還沒排好：只存快捷鍵，分隔線沿用上次
                data = dict(self._layout, keys=self.keys, gestures=self.gestures, batch=self._batch())
                core.data_path(LAYOUT_FILE).write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
                return
            split = self._split_h if self._in_review else round(self.pw.sash_coord(0)[0] / w, 4)
            data = {"split_h": split,
                    # 欄位表展開時存「自己想要的位置」（空間不夠被往上推的位置不算）
                    "split_v": round(self._open_frac(), 4) if self._fields_open else self._layout.get("split_v", 0.55),
                    "fields_open": self._fields_open,
                    "folders_open": bool(self.folder_grid.winfo_ismapped()),
                    "keys": self.keys, "gestures": self.gestures, "inputs": self._layout.get("inputs") or {},
                    "batch": self._batch(), "tour_done": bool(self._layout.get("tour_done")),
                    "hint_open": bool(self._layout.get("hint_open"))}
            core.data_path(LAYOUT_FILE).write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
        except (OSError, tk.TclError):
            pass  # 記不住位置不影響使用

    def _restore_sashes(self):
        """分隔線放回上次的位置（用比例記，換螢幕解析度也適用）；第一次用預設比例。"""
        w, h = self.pw.winfo_width(), self.vp.winfo_height()
        if w < 100 or h < 100:  # 視窗還沒排好
            return self.after(200, self._restore_sashes)
        fh = min(0.8, max(0.2, float(self._layout.get("split_h", 0.42))))
        fv = min(0.85, max(0.2, float(self._layout.get("split_v", 0.55))))
        self.pw.sash_place(0, int(w * fh), 0)
        if self._fields_open:  # 欄位表展開：照上次自己拖的位置（欄位表至少看得到幾列）
            self._fit_open_table(sash=int(h * fv))
        else:
            self._fit_details_soon()

    def _make_tree(self, parent, cols, selectmode="browse"):
        tv = ttk.Treeview(parent, columns=[c[0] for c in cols], show="headings", selectmode=selectmode)
        for cid, text, w in cols:
            tv.heading(cid, text=text, anchor="w")
            tv.column(cid, width=w, anchor="w", stretch=(cid in ("note", "msg", "why", "bm")))
        sb = ttk.Scrollbar(parent, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        tv.pack(fill="both", expand=True)
        tv.scrollbar = sb
        return tv

    def _browse(self, var):
        d = filedialog.askdirectory(initialdir=var.get() or str(core.HERE))
        if d:
            var.set(d)

    def _open_folder(self, var):
        ps = _parts(var.get())
        default = {str(self.var_forms): "需求單掃描", str(self.var_register): "清冊",
                   str(self.var_ledger): "殘值處理清冊"}.get(str(var), "")
        p = ps[0] if ps else core.HERE / default
        if p.is_file():  # 選的是檔案：開它所在的資料夾
            p = p.parent
        p.mkdir(parents=True, exist_ok=True)
        os.startfile(p)

    def _pdfs(self, value, exts=(".pdf",)):
        """選的檔案和資料夾裡、副檔名對的檔案（資料夾裡的依檔名排序；重複的只算一次）。"""
        out = []
        for p in _parts(value):
            if p.is_file():
                fs = [p] if p.suffix.lower() in exts else []
            elif p.is_dir():
                fs = sorted(f for f in p.iterdir()
                            if f.is_file() and f.suffix.lower() in exts and not f.name.startswith("~$"))
            else:
                fs = []
            out += [f for f in fs if f not in out]
        return out

    def _register_files(self):
        """這次用的清冊：選的檔案和資料夾裡的 Excel 全部讀（財產、物品清冊可以一起；
        登錄清單一次只列一種，見 core.registration_list）。還沒選過、預設資料夾裡有好幾個時不讀，要先選。"""
        return [] if self._register_many() else self._pdfs(self.var_register.get(), core.REGISTER_EXTS)

    def _register_many(self):
        """還沒選過清冊、預設資料夾裡有好幾個（例如財產、物品都在）：回傳個數，其他情況是 0。"""
        if not self._is_default("register", self.var_register, "清冊"):
            return 0
        n = len(self._pdfs(self.var_register.get(), core.REGISTER_EXTS))
        return n if n > 1 else 0

    def _refresh_counts_of_inputs(self):
        # 資料夾檔案數只在這裡數（換資料夾、回到程式時），步驟面板更新時直接用，不用每次讀磁碟
        self._n_files = {"ledger": len(self._pdfs(self.var_ledger.get())),
                         "reg": len(self._register_files())}
        fs = self._form_files()
        if not fs:
            self.lbl_forms_n.configure(text="還沒選檔案", foreground=RED)
        else:
            newest = len(self._pdfs(self.var_forms.get())) > len(fs)  # 沒選過：預設資料夾裡最新的一份
            self.lbl_forms_n.configure(text=(_short_name(fs[0].name) if len(fs) == 1 else f"{len(fs)} 個 PDF")
                                       + ("（最新的一份）" if newest else ""), foreground=TEXT)
        fs, ps = self._pdfs(self.var_ledger.get()), _parts(self.var_ledger.get())
        if len(ps) == 1 and ps[0].is_file():
            text = _short_name(fs[0].name) if fs else "不是 PDF"
        else:
            text = f"{len(fs)} 個 PDF" if fs else "還沒選檔案"
        self.lbl_ledger_n.configure(text=text, foreground=TEXT if fs else RED)
        self._preload_register()
        if hasattr(self, "panels"):
            self._update_cards()

    # ---------- 清冊預先載入
    def _preload_register(self, *_):
        """清冊資料夾的檔案有變（或剛開程式）就在背景重新讀；沒變就什麼都不做。打字改路徑時等停下來再讀。"""
        if not hasattr(self, "reg_cache"):  # 剛開程式：馬上開始讀
            self.reg_cache = RegisterCache(lambda key, value, error: self.q.put(("register", key, value, error)))
            self._reg_after = None
            self._do_preload_register()
            return
        if getattr(self, "_reg_after", None):
            self.after_cancel(self._reg_after)
        self._reg_after = self.after(300, self._do_preload_register)

    def _do_preload_register(self):
        self._reg_after = None
        files = self._register_files()
        ld = self.reg_cache.preload(files)
        self._show_register_state(ld, files)

    def _show_register_state(self, ld, files):
        n = len(files)
        what = _short_name(files[0].name) if n == 1 else f"{n} 個 Excel"
        if not n:
            many = self._register_many()
            text, color = f"資料夾裡有 {many} 個清冊，請選要用的" if many else "還沒選檔案", RED
        elif ld is None or not ld.done.is_set():
            text, color = f"{what}，載入中…", TEXT2
        elif ld.error is not None:
            text, color = f"{what}，讀取失敗", RED
        else:
            text, color = f"{what}，已載入 {len(ld.value or []):,} 筆", GREEN
        self.lbl_register_n.configure(text=text, foreground=color)
        self._refresh_batch()  # 類別自動判斷看清冊

    def _on_register_loaded(self, key, error):
        ld = self.reg_cache.current()
        files = self._register_files()
        if ld is None and error is not None and RegisterCache.signature(files) == key:
            self.lbl_register_n.configure(text=f"{len(files)} 個 Excel，讀取失敗", foreground=RED)
            if not self._running():  # 比對中的錯誤由比對那邊顯示
                messagebox.showerror("清冊讀取失敗", f"清冊讀不了，請確認檔案：\n{error}")
            return
        if ld is not None and ld.key == key:
            self._show_register_state(ld, files)
            if hasattr(self, "lb") and self._labels_shown():
                self._labels_refresh(reload=True)

    def _popup(self, menu, e):
        """右鍵選單。Windows 的 tk_popup 要等選單關掉才回來：這段期間不做切回程式的檢查
        （重新整理資料夾數量、讀剪貼簿會讓原生選單自己關掉，點下去變成點到後面的清單）。"""
        self._menu_open = True
        try:
            menu.tk_popup(e.x_root, e.y_root)
        finally:
            self._menu_open = False

    def _on_focus_in(self, event):
        if event.widget is self:
            self._held.clear()  # 在別的視窗放開的鍵收不到放開事件：回來時重算
        # 回到程式時檢查清冊有沒有換（只比對修改時間、大小，很快）
        if event.widget is self and not self._running() and not getattr(self, "_menu_open", False):
            self._refresh_counts_of_inputs()  # 也會檢查清冊（_preload_register）
            if not getattr(self, "_clip_job", None):
                self._clip_job = self.after(200, self._check_clip_results)

    def _check_clip_results(self):
        """從書籤按「複製結果」後切回程式：剪貼簿是書籤的結果就問要不要匯入（同一份只問一次）。"""
        self._clip_job = None
        if getattr(self, "_menu_open", False):
            return
        if not self.final or self._running() or any(
                isinstance(w, tk.Toplevel) and w.winfo_viewable() for w in self.winfo_children()):
            return  # 還沒檢查完、或已經開著視窗（貼上登錄結果的視窗自己會貼）
        try:
            clip = self.clipboard_get()
        except tk.TclError:
            return
        lookup = core.LOOKUP_RESULT_HEADER in clip
        if not lookup and core.RESULT_HEADER not in clip:
            return
        sig = hash(clip)
        if sig == getattr(self, "_clip_seen", None):
            return
        self._clip_seen = sig
        n = sum(1 for ln in clip.splitlines() if ln.strip() and not ln.startswith("#"))
        what = "查當時單號的結果" if lookup else "登錄結果"
        if not messagebox.askyesno("偵測到書籤的結果", f"剪貼簿裡有書籤剛複製的{what}（{n} 筆）。\n\n要匯入嗎？"):
            return
        if lookup:
            self._import_lookup(clip, self)
        else:
            self._import_reg_text(clip, self)

    # ---------- 步驟
    def _pending(self):
        return sum(1 for row, _ in self._all_eff() if row[2] in (DIFF, CHECK))

    def _update_cards(self):
        running = self._running()
        have = self.final is not None
        nf = getattr(self, "_n_files", None) or {}
        n_ledger, n_reg = nf.get("ledger", 0), nf.get("reg", 0)
        effs = [row for row, _ in self._all_eff()]
        active = sum(1 for r in effs if r[2] not in SKIPPED)
        pending = sum(1 for r in effs if r[2] in (DIFF, CHECK))
        notreg = sum(1 for r in effs if r[2] == NOTREG)
        reduced = sum(1 for r in effs if r[2] == REDUCED)
        extra = "、".join(t for t in (f"無法登錄 {notreg} 頁" if notreg else "", f"已減損 {reduced} 頁" if reduced else "") if t)
        done_txt = (f"完成：{active} 頁" if pending else f"完成：{active} 頁都沒問題 ✓") + (f"（另有{extra}）" if extra else "")

        # 每一步的狀態文字：st 放在步驟面板，sub 是步驟條上的短字
        st = [""] * len(STEPS)
        sub = [s[1] for s in STEPS]
        # ③ 查當時單號：無法登錄、已減損的頁，還沒查的頁數
        look = [r[0] for r in effs if r[2] in (NOTREG, REDUCED) and r[0].ok]
        n_wait = sum(1 for f in look if not any(self.ov.notreg_doc(f)[k] for k in (0, 3)))
        if running:
            k = 0 if self.first_round else 4
            st[k], sub[k] = "進行中…", "進行中…"
        if have and self.first_round:
            st[0] = done_txt
            sub[0] = "要審核" if pending else "完成 ✓"
            ready = len(core.registration_list(effs, self.final[3], self.ov, self._batch()["kind"])[1])
            n_done = sum(1 for f in self._forms() if self.ov.is_registered(f) and not self.ov.is_excluded(f))
            st[1] = f"可登錄 {ready} 頁" + (f"｜已登錄 {n_done} 頁" if n_done else "") + \
                (f"｜無法登錄 {notreg} 頁" if notreg else "") + ("｜清單已複製" if self.copied else "")
            sub[1] = "清單已複製" if self.copied else f"可登錄 {ready} 頁"
        elif not running and not have:
            st[0] = "需要：需求單掃描、清冊" if not n_reg else ""
            st[1] = "先完成第一輪檢查"
        if have and look:
            st[2] = f"要查 {len(look)} 頁（{extra}）：" + (f"還沒查 {n_wait} 頁" if n_wait else "都查過了 ✓")
            sub[2] = f"還沒查 {n_wait} 頁" if n_wait else "完成 ✓"
        elif have:
            st[2], sub[2] = "沒有要查的頁 ✓", "不用查"
        st[3] = "" if n_ledger else "還沒選殘值處理清冊"
        sub[3] = f"殘值處理清冊 {n_ledger} 個 PDF" if n_ledger else "還沒有殘值處理清冊"
        n_un = self._n_unmatched()
        if have and not self.first_round:
            st[4] = done_txt
            if n_un:  # 殘值處理清冊上有、沒有對到已登錄的頁：漏登、登錯或多登，要查明
                st[4] = f"完成：{active} 頁" + (f"（另有{extra}）" if extra else "") + \
                    f"｜殘值處理清冊未對應 {n_un} 筆，要查明"
            sub[4] = "要審核" if pending or n_un else "完成 ✓"

        # 目前該做哪一步（藍色圓圈）
        if running:
            cur = 0 if self.first_round else 4
        elif not have:
            cur = 0
        elif not self.first_round:
            cur = 4
        elif pending:
            cur = 0
        elif not self.copied:
            cur = 1
        elif n_wait:
            cur = 2
        else:
            cur = 4 if n_ledger else 3
        if cur != self._auto_cur:  # 該做的步驟變了：面板跟著切過去
            self._auto_cur = cur
            self._view = cur
        finished = have and not self.first_round and not pending and not running and not n_un
        for i, s in enumerate(self.steps):
            state = "done" if i < cur or (finished and i == cur) else ("cur" if i == cur else "todo")
            self._draw_step(i, state, i == self._view)
            s["sub"].configure(text=sub[i], fg=RED if sub[i] == "要審核" or sub[i].startswith("還沒有") else TEXT2)
        for i, p in enumerate(self.panels):
            if i == self._view:
                if not p["frame"].winfo_manager():
                    p["frame"].pack(fill="x")
            elif p["frame"].winfo_manager():
                p["frame"].pack_forget()
            warn = st[i].startswith(("需要", "資料夾內還沒有", "還沒選")) or "要查明" in st[i]
            p["status"].configure(text=st[i], fg=RED if warn else (GREEN if "✓" in st[i] else TEXT2))

        can_run = "disabled" if running else "normal"
        can_sort = have and not self.first_round and not running and bool(self.final and self.final[0])
        if can_sort and not self.btn_sort.winfo_manager():
            self.btn_sort.pack(side="right", padx=(8, 0))
            self.btn_print.pack(side="right", padx=(8, 0))
            self.btn_new_batch.pack(side="right", padx=(8, 0))
        elif not can_sort and self.btn_sort.winfo_manager():
            self.btn_sort.pack_forget()
            self.btn_print.pack_forget()
            self.btn_new_batch.pack_forget()
        if not getattr(self, "_hint_job", None):  # 換步驟、按鈕多了少了：彈出的步驟說明跟著換、對齊
            def sync():
                self._hint_job = None
                self._sync_hint()
            self._hint_job = self.after_idle(sync)
        self.btn_round1.configure(state=can_run)
        self.btn_round2.configure(state=can_run)
        ok1 = have and self.first_round and not running
        self.btn_copy.configure(state="normal" if ok1 else "disabled")
        self.btn_paste.configure(state="normal" if have and not running else "disabled")
        # 有待處理時「開始審核」是主要按鈕，重新檢查變成次要
        for k, (btn_run, btn_rv, first) in enumerate(((self.btn_round1, self.btn_review1, True),
                                                       (self.btn_round2, self.btn_review2, False))):
            show_rv = have and not running and self.first_round == first and pending > 0
            if show_rv:
                btn_rv.configure(text=f"開始審核（{pending} 頁）")
                if not btn_rv.winfo_manager():
                    btn_rv.pack(side="right", padx=(8, 0), before=btn_run)
            elif btn_rv.winfo_manager():
                btn_rv.pack_forget()
            redo = have and self.first_round == first
            self._btn_style(btn_run, "TButton" if show_rv or (redo and first and not pending) else "Accent.TButton")
            btn_run.configure(text=("重新檢查" if first else "重新比對") if redo else ("▶ 開始檢查" if first else "▶ 開始比對"))
        # 這一步做完了：「下一步」變成藍色主按鈕（這一步原本的主按鈕變次要）
        done = [have and self.first_round and not pending and not running,
                have and self.first_round and self.copied and not running,
                have and not n_wait and not running,
                bool(n_ledger) and have and not running, False]
        for i, p in enumerate(self.panels):
            if p["next"] is not None:
                self._btn_style(p["next"], "Accent.TButton" if done[i] else "Link.TButton")
        self._btn_style(self.btn_copy, "TButton" if done[1] else "Accent.TButton")
        self._btn_style(self.btn_open_ledger, "TButton" if done[3] else "Accent.TButton")
        self._btn_style(self.btn_lookup, "TButton" if done[2] else "Accent.TButton")
        self.btn_lookup.configure(state="normal" if have and look and not running else "disabled")
        self.btn_print.configure(state="normal" if n_ledger else "disabled")
        self.btn_new.configure(state="normal" if self.results and not running else "disabled")
        # 殘值處理清冊的兩個分頁：只在第 4、5 步（下載殘值處理清冊、第二輪比對）顯示
        if hasattr(self, "_ledger_tabs"):
            want = self._view in (3, 4) or (have and not self.first_round)
            for t in self._ledger_tabs:
                if want:
                    self.nb.add(t)
                else:
                    self.nb.hide(t)
        if hasattr(self, "start_card"):
            self._show_start_card(not running and not have and not self.results and not self.raw_pages and self._view == 0)

    # ---------- 結果（套用人工確認後）
    def _eff(self, idx):
        row, det = self.results[idx]
        return core.effective(row, det, self.ov)

    def _all_eff(self):
        return [self._eff(i) for i in sorted(self.results)] if hasattr(self, "results") else []

    def _forms(self):
        return [self.results[i][0][0] for i in sorted(self.results)]

    def _refresh_row(self, idx):
        row, _ = self._eff(idx)
        f, _item, res, note = row
        box = (BOX_OK if res == FIXED else BOX_EMPTY) if core.can_fix(row) else ""
        reg = self.ov.is_registered(f) and res != EXCLUDED
        if reg:
            note = "【已登錄】" + note
        # 第二輪：第一輪按過「整頁無異常」的頁，註明已人工檢查
        checked = not self.first_round and res not in SKIPPED and res != CONFIRMED and self.ov.was_checked(f)
        if checked:
            note = "【第一輪已人工檢查】" + note
        resx = (f"{box} " if box else "　 ") + sym(res) + ("・已登錄" if reg else "") + ("・已人工檢查" if checked else "")
        self.tree.item(str(idx), values=(box, core.page_text(f), f.key if f.ok else "", res, note, resx), tags=(res,))

    def _update_chips(self):
        counts = {k: 0 for k in ALL}
        for (row, _det) in self._all_eff():
            counts[row[2]] += 1
        chips = list(self.chips.items())
        for n, (k, lb) in enumerate(chips):
            lb.configure(text=f"{SYM[k]} {k} {counts[k]}")
            if k in (*SKIPPED, CONFIRMED, FIXED) and not counts[k]:
                lb.pack_forget()  # 沒有的就不顯示，畫面比較乾淨
            elif not lb.winfo_manager() and k in (*SKIPPED, CONFIRMED, FIXED):
                # 放回統計數字那一段：排在後面第一個有顯示的數字前面（排版優先）
                nxt = next((c for _k, c in chips[n + 1:] if c.winfo_manager()), getattr(self, "btn_report", None))
                lb.pack(side="left", padx=(0, 6), **({"before": nxt} if nxt is not None else {}))
            lb.configure(style=self._chip_style[k][1 if self._filter == k else 0])
        pending = counts[DIFF] + counts[CHECK]
        self._problem_pages |= {i for i in self.results if self._row_status(i) in (DIFF, CHECK)}
        n_un = self._n_unmatched()
        self.chip_un.configure(text=f"⚠ 殘值處理清冊未對應 {n_un}")
        if n_un and not self.chip_un.winfo_manager():
            self.chip_un.pack(side="left", padx=(0, 6), before=self.lbl_prog)
        elif not n_un and self.chip_un.winfo_manager():
            self.chip_un.pack_forget()
        if hasattr(self, "btn_next"):
            self.btn_next.configure(text="下一筆待處理 ▶" if pending else "看殘值處理清冊未對應 ▶" if n_un
                                    else "沒有待處理 ✓")
        self._apply_filter()
        if hasattr(self, "panels"):
            self._update_cards()

    # ---------- 動作
    def start(self, first_round: bool):
        if not self._form_files() and not self._choose_file("forms"):  # 還沒選：直接開選檔視窗
            return
        if first_round and not self._register_files() \
                and not self._choose_file("register"):
            return
        forms = self._form_files()
        register = self._register_files()
        ledger = [] if first_round else self._pdfs(self.var_ledger.get())
        if not forms or (first_round and not register):
            return
        if not first_round and not ledger:  # 還沒選：直接開選檔視窗
            if not self._choose_file("ledger"):
                return
            ledger = self._pdfs(self.var_ledger.get())
            if not ledger:
                return
        self._clear_results(first_round)
        self.multi_files = len(forms) > 1  # 好幾個 PDF 時，清單在每個檔案前加一列檔名
        self.var_follow.set(True)
        self.t0 = time.time()
        self.stop_evt.clear()
        self.btn_stop.configure(state="normal")
        self._show_running(True)
        self._busy(True)
        self.btn_report.configure(state="disabled", text="開啟報表")
        self.lbl_prog.configure(text="準備中…")
        self.pbar.configure(value=0, maximum=1)
        self.thread = threading.Thread(
            target=worker, args=(first_round, forms, ledger, register, self.ov, self.stop_evt, self.q, self.reg_cache),
            daemon=True)
        self.thread.start()
        self._update_chips()

    def new_batch(self):
        """開始新的一批：清掉畫面上這批的結果、回到第一步；需求單掃描、殘值處理清冊要重新選（清冊沿用）。
        報表、人工確認紀錄和所有檔案都不動。"""
        if self._running():
            messagebox.showinfo("請稍候", "請等檢查完成後再開始新的一批。", parent=self)
            return
        if not messagebox.askokcancel(
                "開始新的一批",
                "畫面上這批的結果會清掉，回到第一步。\n"
                "需求單掃描、殘值處理清冊要重新選檔案；清冊沿用。\n"
                "這批的資訊（案名、單號）清空，類別改回自動判斷。\n\n"
                "報表、人工確認紀錄和所有檔案都不會刪。", parent=self):
            return
        if self.final and self.dirty:  # 標記過但還沒更新報表：先存好
            self.write_report()
        self._clear_results(True)
        inputs = self._layout.setdefault("inputs", {})
        for kind, var in (("forms", self.var_forms), ("ledger", self.var_ledger)):
            inputs[kind] = ""  # 空字串＝要重新選（下次打開也一樣）
            var.set("")
        inputs.pop("forms_list", None)  # v1.6 的需求單清單（已拿掉）
        self.var_kind.set(KIND_AUTO)
        self.var_case.set("")
        self.var_docno.set("")
        self._batch_changed()
        self.btn_report.configure(state="disabled", text="開啟報表")
        self.lbl_prog.configure(text="新的一批：請選需求單掃描檔")
        self.pbar.configure(value=0, maximum=1)
        self._view = 0
        self._refresh_counts_of_inputs()
        self._update_cards()
        self._update_chips()

    def _clear_results(self, first_round=True):
        """清掉畫面上的結果（開始檢查、開始新的一批共用）。人工確認紀錄、報表檔案不動。"""
        self.exit_review()  # 執行中看的是正在辨識的頁
        for tv in (self.tree, self.tree_un, self.tree_self, self.tree_f):
            tv.delete(*tv.get_children())
        self.tree.delete(*[i for i in self._row_order if self.tree.exists(i)])  # 篩選時被藏起來的列
        self._row_order = []
        self._filter = None
        self.var_search.set("")
        self.results.clear()
        self.raw_pages.clear()
        self._problem_pages = set()
        self.ov = core.Overrides(core.data_path(core.OVERRIDE_FILE))
        self.final = None
        self.first_round = first_round
        if first_round:
            self.copied = False
        self.lbl_round.configure(text="第一輪檢查" if first_round else "第二輪比對")
        # 第一輪沒有殘值處理清冊：不顯示殘值處理清冊欄位與分頁
        self.tree_f["displaycolumns"] = [c for c in ("field", "form", "ledger", "reg", "res", "why")
                                         if not (first_round and c == "ledger")]
        # 第二輪不再比需求單上寫的內容：第一欄改成「已登錄」（只有編號、分號有值）
        self.tree_f.heading("form", text="需求單（辨識）" if first_round else "已登錄")
        state = "disabled" if first_round else "normal"
        self.nb.tab(1, text="殘值處理清冊未對應", state=state)
        self.nb.tab(2, text="殘值處理清冊自我檢查", state=state)
        self.nb.tab(3, text="無法登錄")
        self.tree_nr.delete(*self.tree_nr.get_children())
        self.lbl_nr.configure(text="")
        self.nb.select(0)
        self.total = self.done_pages = 0
        self.multi_files = False
        self._last_file = None
        self.report = None
        self.dirty = False
        self.shown = None

    def new_document(self):
        """「比對新文件」：換一份需求單掃描檔（可以按住 Ctrl 選好幾個），從第 1 步重新跑。"""
        if not self._running() and self._choose_file("forms"):
            self._restart_flow()

    def _restart_flow(self):
        """要比對的需求單換了：從第 1 步重新跑（清冊沿用；上一份的標記都已經存檔）。"""
        if self.final and self.dirty:  # 上一份標記過但還沒更新報表：先存好
            self.write_report()
        folder = core.HERE / "殘值處理清冊"
        old = self._pdfs(self.var_ledger.get())
        if old and self.var_ledger.get() == str(folder):  # 預設資料夾：移到「已完成」
            what, how = "「殘值處理清冊」資料夾裡還有", "按「是」會移到裡面的「已完成」子資料夾（不會刪除）"
        else:  # 自己選的檔案、資料夾：只取消選擇，不動檔案
            what, how = "現在選的殘值處理清冊是這", "按「是」會取消選擇（檔案不會動），第 4 步再選新的"
        if old and messagebox.askyesno("上一批的殘值處理清冊", (
                f"{what} {len(old)} 個 PDF：\n"
                + "\n".join(f"・{p.name}" for p in old[:5]) + ("\n…" if len(old) > 5 else "")
                + f"\n\n是上一批的嗎？{how}，第二輪才不會和舊的比對。")):
            if self.var_ledger.get() == str(folder):
                dest = folder / "已完成" / dt.datetime.now().strftime("%Y%m%d_%H%M%S")
                bad = []
                for p in old:
                    try:
                        dest.mkdir(parents=True, exist_ok=True)
                        shutil.move(str(p), str(dest / p.name))
                    except OSError:  # 例如 PDF 還開著
                        bad.append(p.name)
                if bad:
                    messagebox.showwarning("有檔案移不了", "這些檔案可能正開著，請關掉後自己移走：\n" + "\n".join(bad))
            else:
                self._layout.setdefault("inputs", {})["ledger"] = ""
                self.var_ledger.set("")
                self._save_layout()
            self._refresh_counts_of_inputs()
        self._view = 0
        self.start(True)

    # ---------- 列印殘值處理清冊
    def open_print(self):
        """列印殘值處理清冊：選印表機、選哪幾份，其他設定固定（列印.SETTINGS）。"""
        files = self._pdfs(self.var_ledger.get())
        if not files:
            return
        try:
            names, default = printing.printers()
        except (printing.PrintError, OSError) as e:
            messagebox.showerror("不能列印", str(e))
            return
        if not names:
            messagebox.showwarning("沒有印表機", "這台電腦還沒有安裝印表機。")
            return
        dlg = self._dialog("列印殘值處理清冊")
        dlg.resizable(False, False)
        frm = ttk.Frame(dlg, padding=18)
        frm.pack(fill="both", expand=True)
        pr = self.pr = dict(dlg=dlg, vars=[], busy=False, stop=threading.Event())
        ttk.Label(frm, text="印表機").pack(anchor="w")
        last = self._layout.get("printer")
        pr["var"] = tk.StringVar(value=last if last in names else default if default in names else names[0])
        pr["cb"] = ttk.Combobox(frm, textvariable=pr["var"], values=names, state="readonly", width=52)
        pr["cb"].pack(anchor="w", fill="x", pady=(2, 0))
        pr["lbl_dup"] = ttk.Label(frm, text="", foreground=ORANGE)
        pr["lbl_dup"].pack(anchor="w", pady=(2, 8))
        ttk.Label(frm, text="要印的檔案").pack(anchor="w")
        for p in files:
            try:
                n = printing.page_count(p)
            except Exception:  # 檔案壞掉、還在下載
                n = 0
            v = tk.BooleanVar(value=bool(n))
            c = ttk.Checkbutton(frm, text=f"{_short_name(p.name, 40)}（{n} 頁）" if n else f"{_short_name(p.name, 40)}（打不開）",
                                variable=v, command=self._print_state)
            if not n:
                c.state(["disabled"])
            c.pack(anchor="w", padx=(6, 0))
            pr["vars"].append((v, p, n))
        ttk.Label(frm, text="列印設定（固定）：" + printing.SETTINGS, style="Sub.TLabel", wraplength=430,
                  justify="left").pack(anchor="w", pady=(10, 0))
        pr["lbl"] = ttk.Label(frm, text=" ", wraplength=430, justify="left")
        pr["lbl"].pack(anchor="w", pady=(8, 0))
        b = ttk.Frame(frm)
        b.pack(fill="x", pady=(10, 0))
        pr["btn"] = ttk.Button(b, text="列印", style="Accent.TButton", command=self._print_go)
        pr["btn"].pack(side="right")
        pr["btn_close"] = ttk.Button(b, text="關閉", command=self._print_close)
        pr["btn_close"].pack(side="right", padx=(0, 6))
        pr["cb"].bind("<<ComboboxSelected>>", lambda e: self._print_state())
        dlg.protocol("WM_DELETE_WINDOW", self._print_close)
        dlg.bind("<Escape>", lambda e: self._print_close())
        self._print_state()

    def _print_chosen(self):
        return [(p, n) for v, p, n in self.pr["vars"] if v.get()]

    def _print_state(self):
        pr = self.pr
        if pr["busy"]:
            return
        try:
            dup = printing.can_duplex(pr["var"].get())
        except (printing.PrintError, OSError):
            dup = True
        pr["lbl_dup"].configure(text=" " if dup else "這台印表機（或驅動程式設定）沒有雙面列印，會印成單面")
        ch = self._print_chosen()
        pr["btn"].configure(text=f"列印（{len(ch)} 份檔案，共 {sum(n for _p, n in ch)} 頁）",
                            state="normal" if ch else "disabled")

    def _print_go(self):
        pr, printer = self.pr, self.pr["var"].get()
        ch = self._print_chosen()
        if pr["busy"] or not ch:
            return
        self._layout["printer"] = printer  # 下次先選這台
        pr["busy"] = True
        pr["stop"].clear()
        pr["btn"].configure(state="disabled")
        pr["btn_close"].configure(text="停止列印")
        pr["lbl"].configure(text="準備中…", foreground=TEXT)

        def run():  # 背景送印，畫面不會卡住
            done = 0
            try:
                for p, _n in ch:
                    done += printing.print_pdf(p, printer, stop=pr["stop"], progress=lambda i, n, name=p.name: self.q.put(
                        ("print", pr, f"送出 {_short_name(name)} 第 {i} / {n} 頁…", None)))
                    if pr["stop"].is_set():
                        break
                self.q.put(("print", pr, f"已送到「{printer}」，共 {done} 頁" if done else "沒有列印（已取消）", bool(done)))
            except Exception as e:
                self.q.put(("print", pr, f"列印失敗：{e}" + (f"（前面 {done} 頁已送出）" if done else ""), False))
        threading.Thread(target=run, daemon=True).start()

    def _print_event(self, pr, text, ok):
        """ok：None 還在送、True 送完、False 失敗或取消。"""
        if ok is not None:
            pr["busy"] = False
        if not pr["dlg"].winfo_exists():
            return
        pr["lbl"].configure(text=text, foreground=TEXT if ok is None else GREEN if ok else RED)
        if ok is not None:
            pr["btn_close"].configure(text="關閉")
            self._print_state()

    def _print_close(self):
        if self.pr["busy"]:  # 送印中：先停止，目前這份的列印工作會取消
            self.pr["stop"].set()
            self.pr["lbl"].configure(text="正在停止…")
        else:
            self.pr["dlg"].destroy()

    def stop(self):
        self.stop_evt.set()
        self.btn_stop.configure(state="disabled")
        self.lbl_prog.configure(text="正在停止（等目前這頁處理完）…")

    def write_report(self):
        """依目前的人工確認狀態產生報表（每次都是新檔名，舊報表開著也沒關係）。"""
        ledger, _unmatched, self_probs, register = self.final
        idxs = sorted(self.results)
        rows = [self.results[i][0] for i in idxs]
        details = [d for i in idxs for d in self.results[i][1]]
        rows, details = core.apply_overrides(rows, details, self.ov)
        forms = [r[0] for r in rows]
        out = core.default_report_path(self.first_round, self._batch()["name"])
        self.config(cursor="watch")
        self.update_idletasks()
        try:
            core.write_report(out, forms, ledger, rows, details, self_probs, self.ov, register,
                              first_round=self.first_round, batch=dict(self._batch(), kind=self._kind()))
        finally:
            self.config(cursor="")
        self.report = out
        self.dirty = False
        self.btn_report.configure(state="normal", text="開啟報表")
        return out

    def open_report(self):
        if self.final and (self.dirty or not self.report):
            out = self.write_report()
            self.lbl_prog.configure(text=f"報表已更新：{out.name}")
        if self.report and self.report.exists():
            os.startfile(self.report)

    def _busy(self, on):
        """辨識中的圓環只放在預覽標題旁（_page_spinner）；結束時收起來。"""
        if not on:
            self._page_spinner(False)

    def _page_spinner(self, on):
        if on:
            if not self.spin_page.winfo_manager():
                self.spin_page.pack(side="left", padx=(8, 0), after=self.lbl_page)
            self.spin_page.start()
        elif self.spin_page.winfo_manager():
            self.spin_page.stop()
            self.spin_page.pack_forget()

    def _show_running(self, on):
        """辨識中：進度條、停止、自動顯示最新一頁；跑完收起來，只留一行完成訊息。"""
        for w, kw in ((self.pbar, dict(side="left", padx=(8, 0), before=self.lbl_prog)),
                      (self.btn_stop, dict(side="right", padx=6, after=self.btn_report)),
                      (self.chk_follow, dict(side="right"))):
            if on and not w.winfo_manager():
                w.pack(**kw)
            elif not on and w.winfo_manager():
                w.pack_forget()

    def _finish_buttons(self):
        self._busy(False)
        self.btn_stop.configure(state="disabled")
        self._show_running(False)
        self._update_cards()

    def _on_close(self):
        self.stop_evt.set()
        self._save_layout()
        self.destroy()

    # ---------- ② 登錄系統
    def copy_reg_list(self):
        if not (self.final and self.first_round) or self._running():
            messagebox.showinfo("請先做第一輪檢查", "登錄清單用第一輪檢查的結果產生，請先按「① 開始檢查」。")
            return
        rows = [r for r, _ in self._all_eff()]
        text, included, skipped, kind = core.registration_list(rows, self.final[3], self.ov, self._batch()["kind"])
        if not included:
            n_done = sum(1 for _r, why in skipped if why.startswith("已經登錄過"))
            messagebox.showwarning("沒有可以登錄的", "目前沒有可以登錄的需求單。" +
                                   (f"\n已經登錄過的有 {n_done} 頁。" if n_done else "") +
                                   "\n不一致、需確認的頁面處理好（改紙本後勾「已修改」，或標記無異常）才會列入。")
            return
        self.clipboard_clear()
        self.clipboard_append(text)
        self.update()
        self.copied = True
        self._update_cards()

        dlg = self._dialog("登錄清單")
        frm = ttk.Frame(dlg, padding=14)
        frm.pack(fill="both", expand=True)
        sells = text.count(core.SELL_HEADER)
        n_lines = text.count("\n") - sells
        where = f"{'財產' if kind and '財產' in kind else '物品'}帳務異動登錄"
        self._reg_where = where  # 測試用
        ttk.Label(frm, text=f"已複製，請至「{where}」", font=(UI_FONT, 15, "bold")).pack(anchor="w")
        ttk.Label(frm, text=f"{len(included)} 頁（{n_lines} 行）已在剪貼簿" + (f"，類別：{kind}" if kind else ""),
                  font=(UI_FONT, 10, "bold")).pack(anchor="w", pady=(4, 0))
        ttk.Label(frm, style="Sub.TLabel", justify="left", text=(
            "到財產系統的報廢頁面點「報廢批次登錄」書籤，貼上清單後開始批次登錄（同一編號、分號相連的會合併成一行）。\n"
            "登錄不了的品項，按書籤的「複製結果」，再回來按「貼上登錄結果…」。"
            + (f"\n「{core.SELL_HEADER}」是每件的預估變賣收入（清冊單價的 1/100），處理方式選「變賣」時才會用到。" if sells else ""))).pack(anchor="w", pady=(2, 6))
        box = tk.Text(frm, height=min(14, n_lines + sells + 2), width=60, font=("Consolas", 10))
        box.insert("1.0", text)
        box.configure(state="disabled")
        box.pack(fill="both", expand=True)
        done = [s for s in skipped if s[1].startswith("已經登錄過")]
        skipped = [s for s in skipped if not s[1].startswith("已經登錄過")]
        if done:
            ttk.Label(frm, text=f"已經登錄過的 {len(done)} 頁沒有列入（之前貼回的登錄結果是成功的）。",
                      foreground="#2b7a3d").pack(anchor="w", pady=(8, 0))
        if skipped:
            ttk.Label(frm, text=f"沒列入的 {len(skipped)} 頁（處理好之後再按一次「複製登錄清單」）：",
                      foreground=FG[DIFF]).pack(anchor="w", pady=(8, 2))
            sk = tk.Text(frm, height=min(8, len(skipped) + 1), width=60, font=(UI_FONT, 9))
            sk.insert("1.0", "\n".join(f"{r[0].file} 第{r[0].page}頁　{r[0].key}：{why}" for r, why in skipped))
            sk.configure(state="disabled")
            sk.pack(fill="both", expand=True)
        b = ttk.Frame(frm)
        b.pack(fill="x", pady=(10, 0))
        ttk.Button(b, text="關閉", command=dlg.destroy).pack(side="right")
        ttk.Button(b, text="再複製一次", command=lambda: (self.clipboard_clear(), self.clipboard_append(text))
                   ).pack(side="right", padx=4)

    def paste_reg_results(self):
        if not self.final or self._running():
            messagebox.showinfo("請稍候", "請等檢查完成後再貼上登錄結果。")
            return
        dlg = self._dialog("貼上登錄結果")
        frm = ttk.Frame(dlg, padding=14)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="系統登錄不了的品項，會標成「無法登錄」，不列入比對", font=(UI_FONT, 11, "bold")).pack(anchor="w")
        ttk.Label(frm, style="Sub.TLabel", justify="left", text=(
            "書籤登錄完按「複製結果」，貼在下面（Ctrl+V）。\n"
            "也可以自己打登錄不了的清單，一行一筆：編號 分號 原因（原因可省略），例如：5010101-01 123 已報廢")
                  ).pack(anchor="w", pady=(2, 6))
        box = tk.Text(frm, height=14, width=70, font=("Consolas", 10))
        box.pack(fill="both", expand=True)
        try:
            clip = self.clipboard_get()
            if core.RESULT_HEADER in clip or core.LOOKUP_RESULT_HEADER in clip:
                box.insert("1.0", clip)
        except tk.TclError:
            pass
        box.focus_set()

        def do_import():
            text = box.get("1.0", "end")
            try:
                self._clip_seen = hash(self.clipboard_get())  # 切回程式時不用再問一次
            except tk.TclError:
                pass
            if core.LOOKUP_RESULT_HEADER in text:  # 貼的是「查當時單號」的結果：照樣收
                if self._import_lookup(text, dlg):
                    dlg.destroy()
                return
            self._import_reg_text(text, dlg, close=dlg.destroy)

        b = ttk.Frame(frm)
        b.pack(fill="x", pady=(10, 0))
        ttk.Button(b, text="取消", command=dlg.destroy).pack(side="right")
        ttk.Button(b, text="匯入", style="Accent.TButton", command=do_import).pack(side="right", padx=4)

    def _import_reg_text(self, text, parent, close=None):
        """匯入書籤的登錄結果（close：讀到內容後先關掉貼上視窗）。成功回傳 True。"""
        results = core.parse_reg_results(text)
        failed = [r for r in results if r[2]]
        unsure = [r for r in results if r[2] == core.UNSURE]
        if not results:
            messagebox.showwarning("讀不到內容", "沒有讀到「編號 分號」，請確認貼上的內容。", parent=parent)
            return False
        n = core.apply_reg_results(self._forms(), results, self.ov)
        if close is not None:
            close()
        self._rematch()
        ok_n = len(results) - len(failed)
        msg = f"共 {len(results)} 筆。"
        if ok_n:
            msg += f"\n成功 {ok_n} 筆，記成「已登錄」{n['registered']} 頁（之後複製登錄清單不會再列入）。"
        if failed:
            msg += f"\n登錄失敗 {len(failed)} 筆，已把 {n['marked']} 頁標成「無法登錄」。"
        missing = n["missing"]
        if n["ignored"]:
            msg += (f"\n\n有 {n['ignored']} 頁是之前已經登錄成功的，這次失敗是因為系統裡已經建立了，"
                    "所以沒有標成「無法登錄」。")
        if n["cleared"]:
            msg += f"\n\n有 {n['cleared']} 頁原本標成「無法登錄」，這次登錄成功，已取消無法登錄。"
        if unsure:
            msg += (f"\n\n其中 {len(unsure)} 筆是書籤勾不上、跳過的（可能已經處理過），也標成了「無法登錄」。\n"
                    "請到系統搜尋確認；已經處理過的，選取該頁按「⊘ 抽除此頁」移除。")
        if missing:
            msg += f"\n\n有 {missing} 筆在需求單中找不到對應的頁面（編號、分號可能不同），請自己檢查。"
        messagebox.showinfo("已匯入登錄結果", msg)

        return True

    # ---------- 無法登錄品項：查當時的殘值處理清冊單號
    def lookup_docs(self):
        if not self.final or self._running():
            messagebox.showinfo("請稍候", "請等檢查完成後再查。")
            return
        text, pages, n = core.lookup_list([r for r, _ in self._all_eff()])
        if not n:
            messagebox.showinfo("沒有要查的頁", "目前沒有「無法登錄」或「已減損」的需求單。")
            return
        self.clipboard_clear()
        self.clipboard_append(text)
        dlg = self._dialog("查當時單號")
        frm = ttk.Frame(dlg, padding=14)
        frm.pack(fill="both", expand=True)
        k = self._kind() or "物品"
        self._lookup_where = where = f"{k}管理 › 異動單列表（入帳/取消入帳）"
        ttk.Label(frm, text=f"已複製，請至「{where}」", font=(UI_FONT, 15, "bold")).pack(anchor="w")
        ttk.Label(frm, text=f"{n} 筆（無法登錄、已減損共 {pages} 頁）的編號、分號已在剪貼簿",
                  font=(UI_FONT, 10, "bold")).pack(anchor="w", pady=(4, 0))
        ttk.Label(frm, style="Sub.TLabel", justify="left", text=(
            f"1. 到財產系統「{k}管理」的異動單列表頁，切到「入帳/取消入帳」分頁。\n"
            "2. 點「報廢批次登錄」書籤，按「從剪貼簿貼上」，再按「開始查詢」。\n"
            "3. 查完按書籤的「複製結果」，貼在下面（Ctrl+V），按「匯入」。單號會寫進報表的「無法登錄」工作表。")
                  ).pack(anchor="w", pady=(2, 6))
        lst = tk.Text(frm, height=min(6, text.count("\n") + 1), width=70, font=("Consolas", 10), background="#f4f4f4")
        lst.insert("1.0", text)
        lst.configure(state="disabled")
        lst.pack(fill="x")
        ttk.Button(frm, text="再複製一次", command=lambda: (self.clipboard_clear(), self.clipboard_append(text))
                   ).pack(anchor="e", pady=(4, 8))
        ttk.Label(frm, text="書籤查完的結果：").pack(anchor="w")
        box = tk.Text(frm, height=10, width=70, font=("Consolas", 10))
        box.pack(fill="both", expand=True)

        def fill_from_clipboard():
            try:
                clip = self.clipboard_get()
            except tk.TclError:
                return
            if core.LOOKUP_RESULT_HEADER in clip and not box.get("1.0", "end").strip():
                box.insert("1.0", clip)
        dlg.bind("<FocusIn>", lambda e: fill_from_clipboard() if e.widget is dlg else None)  # 從書籤複製完回來就自動貼上

        def do_import():
            if self._import_lookup(box.get("1.0", "end"), dlg):
                dlg.destroy()

        b = ttk.Frame(frm)
        b.pack(fill="x", pady=(10, 0))
        ttk.Button(b, text="關閉", command=dlg.destroy).pack(side="right")
        ttk.Button(b, text="匯入", style="Accent.TButton", command=do_import).pack(side="right", padx=4)

    def _import_lookup(self, text, parent):
        """匯入書籤查回來的當時單號。成功回傳 True。"""
        results = core.parse_lookup_results(text)
        if not results:
            messagebox.showwarning("讀不到內容", "沒有讀到「編號 分號 單號」，請確認貼上的是書籤「複製結果」的內容。", parent=parent)
            return False
        reduced = [r[0] for r, _ in self._all_eff() if r[2] == REDUCED]
        found, empty, missing = core.apply_lookup_results(self._forms(), results, self.ov, reduced,
                                                          own=self._batch()["no"])
        self._refresh_notreg_tab()
        self._update_cards()
        self._mark_dirty()
        msg = f"共 {len(results)} 筆：{found} 頁查到單號"
        if empty:
            msg += f"，{empty} 頁查不到（報表「查詢備註」寫了原因）"
        msg += "。\n按「更新並開啟報表」，在「無法登錄」工作表看單號。"
        if missing:
            msg += f"\n\n有 {missing} 筆對不到標成「無法登錄」的頁（編號、分號不同，或已經取消無法登錄）。"
        messagebox.showinfo("已匯入當時單號", msg, parent=parent)
        return True

    # ---------- 產生標籤（Word）
    def _label_register(self):
        """目前載入好的清冊；還在讀或讀不到時回傳 None。"""
        ld = self.reg_cache.current() if hasattr(self, "reg_cache") else None
        if ld is None or not ld.done.is_set() or ld.error is not None:
            return None
        return ld.value

    def _form_label_items(self, register):
        """這次需求單上的品項（依頁序、不重複；抽除的頁不算；清冊找不到的跳過）。回傳 (品項, 找不到的頁數)。"""
        items, seen, missing = [], set(), 0
        for idx in sorted(self.results):
            f, _item, res, _note = self._eff(idx)[0]
            if res == EXCLUDED or not f.ok:
                continue
            it = register.lookup(f.values.get("編號"), f.values.get("分號")) if register else None
            if it is None:
                missing += 1
                continue
            k = register.key(it.values.get("編號"), it.values.get("分號"))
            if k not in seen:
                seen.add(k)
                items.append(it)
        return items, missing

    def _labels_shown(self):
        w = getattr(self, "lb", {}).get("frame")
        return w is not None and w.winfo_exists()

    def open_labels(self):
        """右上「產生標籤…」：開一個視窗（標籤不是清單，不放在左邊分頁）。"""
        if self._labels_shown():
            self.lb["frame"].lift()
            return
        dlg = self._dialog("產生標籤")
        self._build_labels_tab(dlg)
        self._labels_refresh(reload=True)
        bar = ttk.Frame(dlg, padding=(14, 0, 14, 12))
        bar.pack(fill="x")
        ttk.Button(bar, text="關閉", command=dlg.destroy).pack(side="right")

    def _build_labels_tab(self, tab):
        """標籤分頁：選保管單位／保管人（和原「產生文件」程式相同），選紙張，產生 Word。"""
        frm = ttk.Frame(tab, padding=(14, 12))
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="產生財產／物品標籤", font=(UI_FONT, 13, "bold")).pack(anchor="w")
        ttk.Label(frm, style="Sub.TLabel", wraplength=520, justify="left",
                  text="用清冊資料產生 Word 標籤，A4 一頁 27 張（3 欄 × 9 列），版面和原「產生文件」程式相同。"
                  ).pack(anchor="w", pady=(2, 10))
        lb = self.lb = dict(frame=tab, units=[], keepers=[], reg=None, form_items=[], missing=0)
        lb["var_src"] = var_src = tk.StringVar(value="filter")
        lb["var_unit"], lb["var_keeper"] = var_unit, var_keeper = tk.StringVar(), tk.StringVar()
        lb["var_paper"] = var_paper = tk.StringVar(value=labels.PAPERS[0])
        box = ttk.Frame(frm)
        box.pack(fill="x")
        ttk.Label(box, text="要印哪些", font=(UI_FONT, 10, "bold")).grid(row=0, column=0, sticky="nw", padx=(0, 14))
        lb["rb_filter"] = ttk.Radiobutton(box, text="依保管單位／保管人（清冊中現存的品項）", value="filter", variable=var_src)
        lb["rb_filter"].grid(row=0, column=1, columnspan=2, sticky="w")
        fr = ttk.Frame(box)
        fr.grid(row=1, column=1, columnspan=2, sticky="w", padx=(22, 0), pady=2)
        ttk.Label(fr, text="保管單位").pack(side="left")
        lb["cb_unit"] = cb_unit = ttk.Combobox(fr, textvariable=var_unit, width=20)
        cb_unit.pack(side="left", padx=(6, 12))
        ttk.Label(fr, text="保管人").pack(side="left")
        lb["cb_keeper"] = cb_keeper = ttk.Combobox(fr, textvariable=var_keeper, width=16)
        cb_keeper.pack(side="left", padx=(6, 0))
        for cb in (cb_unit, cb_keeper):
            Tooltip(cb, "可以只填一個；打幾個字會列出符合的")
        lb["rb_forms"] = ttk.Radiobutton(box, text="這次需求單上的品項", value="forms", variable=var_src)
        lb["rb_forms"].grid(row=4, column=1, columnspan=2, sticky="w", pady=(8, 0))
        lb["lbl_forms"] = ttk.Label(box, style="Sub.TLabel", text="")
        lb["lbl_forms"].grid(row=5, column=1, columnspan=2, sticky="w", padx=(22, 0))
        lb["rb_search"] = ttk.Radiobutton(box, text="用編號、分號搜尋整份清冊", value="search", variable=var_src)
        lb["rb_search"].grid(row=6, column=1, columnspan=2, sticky="w", pady=(8, 0))
        sr = ttk.Frame(box)
        sr.grid(row=7, column=1, columnspan=2, sticky="w", padx=(22, 0), pady=2)
        lb["picked"], lb["found"], lb["find_job"] = {}, [], None  # picked：加入清單的品項（可以搜尋好幾次，一起印）
        lb["var_id"], lb["var_sub"] = tk.StringVar(), tk.StringVar()
        ttk.Label(sr, text="編號").pack(side="left")
        lb["ent_id"] = ttk.Entry(sr, textvariable=lb["var_id"], width=20)
        lb["ent_id"].pack(side="left", padx=(6, 12))
        ttk.Label(sr, text="分號").pack(side="left")
        lb["ent_sub"] = ttk.Entry(sr, textvariable=lb["var_sub"], width=10)
        lb["ent_sub"].pack(side="left", padx=(6, 12))
        Tooltip(lb["ent_id"], "打一部分也可以；也可以直接貼「編號-分號」")
        Tooltip(lb["ent_sub"], "前面的 0 不用打；可以寫一段，例如 1-9")
        lb["btn_add"] = ttk.Button(sr, text="加入清單", command=self._labels_add)
        lb["btn_add"].pack(side="left", padx=(0, 6))
        lb["btn_clear"] = ttk.Button(sr, text="清空清單", command=self._labels_clear)
        lb["btn_clear"].pack(side="left")
        lb["lbl_find"] = ttk.Label(box, style="Sub.TLabel", text=" ")
        lb["lbl_find"].grid(row=8, column=1, columnspan=2, sticky="w", padx=(22, 0))
        ttk.Label(box, text="紙張", font=(UI_FONT, 10, "bold")).grid(row=9, column=0, sticky="nw", padx=(0, 14), pady=(12, 0))
        pp = ttk.Frame(box)
        pp.grid(row=9, column=1, columnspan=2, sticky="w", pady=(12, 0))
        lb["rb_paper"] = {}
        for p in labels.PAPERS:
            lb["rb_paper"][p] = ttk.Radiobutton(pp, text=p, value=p, variable=var_paper)
            lb["rb_paper"][p].pack(side="left", padx=(0, 16))
        ttk.Label(box, style="Sub.TLabel", text="專用標籤紙：不印格線；白紙：印格線，印出來自己剪").grid(row=10, column=1, columnspan=2, sticky="w")

        def typed(cb, key):
            t = cb.get().strip()
            allv = lb[key]
            cb.configure(values=[v for v in allv if t in v] if t else allv)
            var_src.set("filter")
            self._labels_refresh()
        cb_unit.bind("<KeyRelease>", lambda e: typed(cb_unit, "units"))
        cb_keeper.bind("<KeyRelease>", lambda e: typed(cb_keeper, "keepers"))
        for cb in (cb_unit, cb_keeper):
            cb.bind("<<ComboboxSelected>>", lambda e: (var_src.set("filter"), self._labels_refresh()))
        var_src.trace_add("write", lambda *a: self._labels_refresh())
        for v in (lb["var_id"], lb["var_sub"]):
            v.trace_add("write", lambda *a: self._labels_find_later())
        for e in (lb["ent_id"], lb["ent_sub"]):
            e.bind("<Return>", lambda ev: self._labels_add())
        lb["lbl_n"] = ttk.Label(frm, text="", font=(UI_FONT, 11, "bold"))
        lb["lbl_n"].pack(anchor="w", pady=(14, 0))
        # 勾選清單：預設全勾，取消勾的不印（點一下切換；選好幾列按空白鍵一起切換）
        lb["unchecked"], lb["shown_keys"] = set(), None
        lb["var_q"] = var_q = tk.StringVar()
        tb = ttk.Frame(frm)
        tb.pack(fill="x", pady=(6, 2))
        ttk.Label(tb, text="只印勾選的：").pack(side="left")
        lb["btn_all"] = ttk.Button(tb, text="全選", command=lambda: self._labels_check_all(True))
        lb["btn_all"].pack(side="left", padx=(0, 6))
        lb["btn_none"] = ttk.Button(tb, text="全不選", command=lambda: self._labels_check_all(False))
        lb["btn_none"].pack(side="left")
        lb["ent_q"] = ttk.Entry(tb, textvariable=var_q, width=18)
        lb["ent_q"].pack(side="right")
        ttk.Label(tb, text="在清單裡找").pack(side="right", padx=(0, 6))
        Tooltip(lb["ent_q"], "打編號、名稱或保管人的幾個字，只列出符合的（全選／全不選只作用在列出來的）")
        lf = ttk.Frame(frm)
        lf.pack(fill="both", expand=True)
        cols = ("chk", "code", "name", "keeper")
        lb["tree"] = tv = ttk.Treeview(lf, columns=cols, show="headings", height=8, selectmode="extended")
        for c, t, w, st in (("chk", "印", 44, False), ("code", "編號－分號", 170, False),
                            ("name", "名稱", 200, True), ("keeper", "保管人", 90, False)):
            tv.heading(c, text=t)
            tv.column(c, width=w, minwidth=w if c == "chk" else 40, stretch=st, anchor="center" if c == "chk" else "w")
        sb = ttk.Scrollbar(lf, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")

        def click(e):
            if tv.identify_region(e.x, e.y) != "cell":
                return None
            row = tv.identify_row(e.y)
            if row and not (e.state & 0x0005):  # 按著 Ctrl／Shift 是多選，不切換
                self._labels_toggle([row])
            return None
        tv.bind("<ButtonRelease-1>", click)
        tv.bind("<space>", lambda e: (self._labels_toggle(list(tv.selection())), "break")[1])
        var_q.trace_add("write", lambda *a: self._labels_fill_tree(force=True))
        b = ttk.Frame(frm)
        b.pack(fill="x", pady=(10, 0))
        lb["btn_go"] = ttk.Button(b, text="產生 Word 標籤…", style="Accent.TButton", command=self.make_labels)
        lb["btn_go"].pack(side="left")

    def _labels_refresh(self, reload=False):
        """重新算要印幾張；reload：清冊或比對結果可能換了，重讀保管單位／保管人清單。"""
        lb = self.lb
        if reload or lb["reg"] is None:
            reg = lb["reg"] = self._label_register()
            lb["units"] = sorted({it.values.get("保管單位", "") for it in reg.items} - {""}) if reg else []
            lb["keepers"] = sorted({it.values.get("保管人", "") for it in reg.items} - {""}) if reg else []
            lb["cb_unit"].configure(values=lb["units"])
            lb["cb_keeper"].configure(values=lb["keepers"])
            lb["form_items"], lb["missing"] = self._form_label_items(reg) if reg and self.results else ([], 0)
            n = len(lb["form_items"])
            lb["rb_forms"].configure(state="normal" if n else "disabled",
                                     text=f"這次需求單上的品項（{n} 筆）" if n else "這次需求單上的品項（比對完才有）")
            lb["lbl_forms"].configure(text=f"另有 {lb['missing']} 頁在清冊找不到，不會印")
            (lb["lbl_forms"].grid if lb["missing"] else lb["lbl_forms"].grid_remove)()
            # 清冊可能換了：加入過的品項用新清冊的資料，新清冊沒有的拿掉
            old, lb["picked"] = list(lb["picked"].values()), {}
            for it in old:
                now = reg.lookup(it.values.get("編號"), it.values.get("分號")) if reg else None
                if now is not None:
                    lb["picked"][self._label_key(now)] = now
            self._labels_find()
            if not n and lb["var_src"].get() == "forms":
                lb["var_src"].set("filter")
        self._labels_fill_tree()
        its = self._labels_chosen()
        cands = self._labels_candidates()
        if lb["reg"] is None:
            txt, color = "清冊還沒載入好（看步驟 1 的「清冊：已載入 N 筆」）", RED
        elif its:
            part = f"（勾了 {len(its)} / {len(cands)} 筆）" if len(its) < len(cands) else ""
            txt, color = f"共 {len(its)} 張標籤，{(len(its) + labels.PER_PAGE - 1) // labels.PER_PAGE} 頁{part}", TEXT
        elif cands:
            txt, color = f"{len(cands)} 筆都沒勾，請在下面勾要印的", RED
        elif lb["var_src"].get() == "search":
            txt, color = "請輸入編號或分號，按「加入清單」", TEXT2
        elif lb["var_src"].get() == "filter" and not (lb["var_unit"].get().strip() or lb["var_keeper"].get().strip()):
            txt, color = "請選擇保管單位或保管人", TEXT2
        else:
            txt, color = "沒有符合的品項（保管單位、保管人要和清冊上完全相同）", RED
        lb["lbl_n"].configure(text=txt, foreground=color)
        lb["btn_go"].configure(state="normal" if its else "disabled")

    def _label_key(self, it):
        return "|".join(map(str, self.lb["reg"].key(it.values.get("編號"), it.values.get("分號"))))

    def _labels_chosen(self):
        """要印的：符合條件、而且清單上有勾的。"""
        off = self.lb["unchecked"]
        return [it for it in self._labels_candidates() if self._label_key(it) not in off]

    def _labels_fill_tree(self, force=False):
        """勾選清單：列出符合條件的品項（搜尋框有字時只列符合的）。條件沒變就不重建，捲動位置不跳。"""
        lb = self.lb
        tv = lb["tree"]
        q = lb["var_q"].get().strip()
        cands = self._labels_candidates()
        if q:
            cands = [it for it in cands if any(q in str(it.values.get(k, "")) for k in ("編號", "分號", "名稱", "保管人", "保管單位"))
                     or q in "{}-{}".format(it.values.get("編號", ""), it.values.get("分號", ""))]
        keys = tuple(self._label_key(it) for it in cands)
        if not force and keys == lb["shown_keys"]:
            return
        lb["shown_keys"] = keys
        tv.delete(*tv.get_children())
        for it, k in zip(cands, keys):
            v = it.values
            tv.insert("", "end", iid=k, values=("☑" if k not in lb["unchecked"] else "☐",
                                                 f"{v.get('編號', '')}-{v.get('分號', '')}",
                                                 v.get("名稱", "") + ("（已減損）" if "減損" in it.status else ""), v.get("保管人", "")))
        st = "normal" if keys else "disabled"
        lb["btn_all"].configure(state=st)
        lb["btn_none"].configure(state=st)
        lb["btn_clear"].configure(state="normal" if lb["picked"] else "disabled")

    LABEL_ADD_MAX = 500  # 一次最多加入幾筆（只打一兩個字會符合上萬筆）

    def _labels_find_later(self):
        """打字停一下再找（清冊可能上萬筆）。"""
        lb = self.lb
        if lb["find_job"]:
            lb["frame"].after_cancel(lb["find_job"])
        lb["find_job"] = lb["frame"].after(150, self._labels_find)

    def _labels_find(self):
        """用編號、分號在整份清冊找，寫出找到幾筆（按「加入清單」才放進下面的清單）。"""
        lb = self.lb
        if lb["find_job"]:
            lb["frame"].after_cancel(lb["find_job"])
            lb["find_job"] = None
        a, b, reg = lb["var_id"].get().strip(), lb["var_sub"].get().strip(), lb["reg"]
        found = {}
        for it in reg.search(a, b) if reg else []:  # 清冊上同一個編號、分號有好幾列時只算一筆，現存的優先
            found.setdefault(self._label_key(it), reg.lookup(it.values.get("編號"), it.values.get("分號")) or it)
        lb["found"] = list(found.values())
        n, new = len(found), sum(k not in lb["picked"] for k in found)
        many = n > self.LABEL_ADD_MAX
        if reg is None or not (a or b):
            txt, color = "可以搜尋好幾次，加入的會一起印", TEXT2
        elif not n:
            txt, color = "清冊上沒有符合的品項", RED
        elif many:
            txt, color = f"符合的有 {n} 筆，太多了，請多打幾個字", RED
        elif not new:
            txt, color = f"找到 {n} 筆，都已經在清單裡", TEXT2
        else:
            txt, color = f"找到 {n} 筆" + (f"（{n - new} 筆已經在清單裡）" if new < n else "") + "，按「加入清單」或 Enter", TEXT
        lb["lbl_find"].configure(text=txt, foreground=color)
        lb["btn_add"].configure(state="normal" if new and not many else "disabled")

    def _labels_add(self):
        """把找到的加入清單。已減損的也列出來，但先不勾（平常不印）。"""
        lb = self.lb
        self._labels_find()
        if "disabled" in str(lb["btn_add"].cget("state")):
            return
        for it in lb["found"]:
            k = self._label_key(it)
            if k not in lb["picked"]:
                lb["picked"][k] = it
                (lb["unchecked"].add if "減損" in it.status else lb["unchecked"].discard)(k)
        lb["var_q"].set("")  # 清單有篩選的話先清掉，才看得到剛加入的
        if lb["var_src"].get() != "search":
            lb["var_src"].set("search")
        self._labels_refresh()
        self._labels_find()
        lb["ent_id"].focus_set()
        lb["ent_id"].selection_range(0, "end")

    def _labels_clear(self):
        self.lb["picked"].clear()
        self._labels_refresh()
        self._labels_find()

    def _labels_toggle(self, rows):
        lb = self.lb
        if not rows:
            return
        on = any(r in lb["unchecked"] for r in rows)  # 有沒勾的就全部勾起來，否則全部取消
        self._labels_set(rows, on)

    def _labels_check_all(self, on):
        self._labels_set(list(self.lb["tree"].get_children()), on)

    def _labels_set(self, rows, on):
        lb = self.lb
        for r in rows:
            (lb["unchecked"].discard if on else lb["unchecked"].add)(r)
            if lb["tree"].exists(r):
                lb["tree"].set(r, "chk", "☑" if on else "☐")
        self._labels_refresh()

    def _labels_candidates(self):
        """符合「要印哪些」條件的品項（還沒看勾選）。"""
        lb = self.lb
        reg = lb["reg"]
        if reg is None:
            return []
        if lb["var_src"].get() == "forms":
            return lb["form_items"]
        if lb["var_src"].get() == "search":
            return list(lb["picked"].values())
        u, k = lb["var_unit"].get().strip(), lb["var_keeper"].get().strip()
        if not u and not k:
            return []
        return [it for it in reg.items if (not u or it.values.get("保管單位", "") == u)
                and (not k or it.values.get("保管人", "") == k) and "減損" not in it.status]

    def make_labels(self):
        its = self._labels_chosen()
        if not its:
            return
        name = f"標籤_{time.strftime('%Y%m%d_%H%M%S')}.docx"
        folder = core.HERE / core.REPORT_DIR
        folder.mkdir(exist_ok=True)
        path = filedialog.asksaveasfilename(title="儲存標籤", defaultextension=".docx", initialdir=str(folder),
                                            initialfile=name, filetypes=[("Word 文件", "*.docx")])
        if not path:
            return
        try:
            labels.save([labels.from_register_item(it) for it in its], path, self.lb["var_paper"].get())
        except PermissionError:
            messagebox.showerror("存不了", "檔案可能正在 Word 裡開著，請關掉後再按一次。")
            return
        self.last_labels = Path(path)
        self.lb["lbl_n"].configure(text=f"已存成 {Path(path).name}（{len(its)} 張）", foreground=GREEN)
        messagebox.showinfo("已產生標籤", f"已存成 {Path(path).name}（{len(its)} 張）。\n\n{labels.NOTICE}")
        try:
            os.startfile(path)
        except Exception:
            pass

    # ---------- 紙本排序引導（照殘值處理清冊的順序）
    def _paper_sheets(self):
        """清單的列 → 紙：同一頁拆開的每一件是同一張紙。回傳 {代表這張紙的 idx（第一件）: [這張紙的 idx…]}，照掃描順序。
        整張都已抽除的不在這疊裡；抽除的需求單後面的附頁也跟著一起抽走。"""
        pages = {}
        for i in sorted(self.results):
            f = self.results[i][0][0]
            pages.setdefault((f.file, f.page), []).append(i)
        gone = {p for p, idxs in pages.items() if all(self.results[i][0][2] == EXCLUDED for i in idxs)}
        out = {}
        for p, idxs in pages.items():
            row = self.results[idxs[0]][0]
            if p in gone or (row[2] == ATTACH and (row[0].file, row[0].attach_to) in gone):
                continue
            out[idxs[0]] = idxs
        return out

    def _paper_order(self):
        """(現在由上到下＝掃描順序, 排好後由上到下＝清冊順序, 清冊上沒有的紙)。每張紙用結果的 idx 代表。
        一張紙有好幾件時，排在清冊上最前面那一件的位置；附頁緊跟在它的需求單後面。"""
        ledger = self.final[0] or []
        rank = {id(it): n for n, it in enumerate(ledger)}
        sheets = self._paper_sheets()
        scan = list(sheets)
        by_page = {(self.results[i][0][0].file, self.results[i][0][0].page): i for i in scan}

        def owner(i):  # 附頁 → 它的需求單那張紙（前面沒有需求單的就是自己）
            f, _item, res, _note = self.results[i][0]
            return by_page.get((f.file, f.attach_to), i) if res == ATTACH else i

        def pos(i):  # 這張紙在清冊上的位置；沒有的排最後
            return min(rank.get(id(self.results[j][0][1]), len(ledger)) for j in sheets[i])

        target = sorted(scan, key=lambda i: (pos(owner(i)), owner(i), i))
        missing = {i for i in scan if pos(owner(i)) == len(ledger)}
        return scan, target, missing

    def _sheet_text(self, i, total=True):
        """這張紙的頁碼和編號（total：頁碼後面要不要寫總頁數）。"""
        f = self.results[i][0][0]
        many = len({r[0][0].file for r in self.results.values()}) > 1  # 好幾個掃描檔時加上檔名
        where = (f"{Path(f.file).stem} " if many else "") + (self._page_label(f.file, f.page) if total else f"第 {f.page} 頁")
        if self.results[i][0][2] == ATTACH:
            return f"{where}　" + (f"第 {f.attach_to} 頁的附頁" if f.attach_to else "附頁")
        more = f" 等 {f.part[1]} 件" if f.part else ""
        return f"{where}　{f.key if f.ok else '（沒讀到編號）'}{more}"

    def open_paper_sort(self):
        """紙本排序引導視窗：選堆數 → 一張一張提示放第幾堆 → 每輪結束提示怎麼疊 → 排好。"""
        if not (self.final and self.final[0] and self.results):
            return
        scan, target, missing = self._paper_order()
        if not scan:
            messagebox.showinfo("沒有要排的需求單", "這次的需求單都已抽除，沒有要排的紙本。")
            return
        dlg = self._dialog("紙本排序（照殘值處理清冊）")
        ps = self.ps = dict(dlg=dlg, scan=scan, target=target, missing=missing, plan=None, p=0, j=0,
                            moves=sorter.make_moves(scan, target), how=None, show_first=False)
        frm = ps["frm"] = tk.Frame(dlg, bg=BG_APP, padx=22, pady=18)
        frm.pack(fill="both", expand=True)
        dlg.bind("<Right>", lambda e: self._ps_key(e, 1))
        dlg.bind("<Return>", lambda e: self._ps_key(e, 1))
        dlg.bind("<space>", lambda e: self._ps_key(e, 1))
        dlg.bind("<Left>", lambda e: self._ps_key(e, -1))
        dlg.bind("<BackSpace>", lambda e: self._ps_key(e, -1))
        self._ps_setup()

    def _ps_clear(self):
        self._held.clear()  # 按鍵當下換畫面：放開事件會送到已經刪掉的按鈕而漏掉，先當作已放開
        self.ps["since"] = time.monotonic()
        for w in self.ps["frm"].winfo_children():
            w.destroy()

    def _ps_setup(self):
        ps = self.ps
        self._ps_clear()
        frm, n = ps["frm"], len(ps["scan"])
        fs = [r[0][0] for r in self.results.values()]
        gone = len({(f.file, f.page) for f in fs}) - n
        special = any(f.part for f in fs) or any(r[0][2] == ATTACH for r in self.results.values())
        ttk.Label(frm, text="把需求單紙本照殘值處理清冊的順序排好", font=(UI_FONT, 13, "bold")).pack(anchor="w")
        ttk.Label(frm, style="Sub.TLabel", wraplength=560, justify="left", text=(
            f"共 {n} 張" + (f"（已抽除的 {gone} 張不排，請先從紙本抽出來，它們的附頁也一起）" if gone else "")
            + "。先把紙本照掃描的順序疊好（第 1 頁在最上面，正面朝上）。"
            + (f"\n清冊上沒有的 {len(ps['missing'])} 張會排在最後。" if ps["missing"] else "")
            + ("\n一張寫好幾件的，排在清冊上最前面那一件的位置；附頁跟在它的需求單後面。" if special else ""))).pack(anchor="w", pady=(4, 12))
        m = len(ps["moves"])
        ps["lbl_bad"] = ttk.Label(frm, font=(UI_FONT, 11, "bold"),
                                  text=f"{m} 張的位置不對，其他 {n - m} 張不用動" if m else "已經照清冊順序，不用排")
        ps["lbl_bad"].pack(anchor="w", pady=(0, 6))
        ps["plan"] = None
        ps["var_k"] = var = tk.IntVar(value=ps.get("k") or sorter.suggest_piles(n))
        ps["var_how"] = how = tk.StringVar()

        def option(value, detail):
            rb = ttk.Radiobutton(frm, value=value, variable=how, command=lambda: ps.update(how=value))
            rb.pack(anchor="w", pady=(4, 0))
            row = ttk.Frame(frm)
            row.pack(anchor="w", padx=(24, 0))
            ttk.Label(row, style="Sub.TLabel", text=detail).pack(side="left")
            return rb, row
        ps["rb_insert"], _row = option("insert", "一次一張：從整疊抽出來，插到畫面寫的那張下面")
        ps["rb_deal"], row = option("deal", "從最上面一張一張拿，照數字放到那一堆最上面（桌上由左到右是第 1、2…堆）")
        row = ttk.Frame(frm)
        row.pack(anchor="w", padx=(24, 0), pady=(4, 0))
        ttk.Label(row, text="桌上分幾堆：").pack(side="left")
        ps["spin"] = ttk.Spinbox(row, from_=2, to=sorter.MAX_PILES, width=4, textvariable=var, command=self._ps_hint)
        ps["spin"].pack(side="left")
        ps["spin"].bind("<KeyRelease>", lambda e: self._ps_hint())
        ps["lbl_hint"] = ttk.Label(row, text="", style="Sub.TLabel")
        ps["lbl_hint"].pack(side="left", padx=(10, 0))
        b = ttk.Frame(frm)
        b.pack(fill="x", pady=(16, 0))
        ttk.Label(b, style="Sub.TLabel", text="開始後：Enter／空白鍵／→ 下一張，← 上一張").pack(side="left")
        ps["btn_go"] = ttk.Button(b, text="開始 ▶", style="Accent.TButton", command=self._ps_begin)
        ps["btn_go"].pack(side="right")
        self._ps_hint()
        self._fit_styles(frm)

    def _ps_k(self):
        try:
            return min(sorter.MAX_PILES, max(2, int(self.ps["var_k"].get())))
        except (tk.TclError, ValueError):
            return 2

    def _ps_hint(self):
        """兩種做法各要動幾次；沒有自己選過的話，選比較快的那種。"""
        ps = self.ps
        n, k, m = len(ps["scan"]), self._ps_k(), len(ps["moves"])
        p = sorter.n_passes(n, k)
        fast = "insert" if sorter.insert_is_faster(m, n, k) else "deal"
        mark = {fast: "　← 建議"}
        ps["rb_insert"].configure(text=f"抽出再插回：動 {2 * m} 次（{m} 張，抽、插各一次）" + mark.get("insert", ""))
        ps["rb_deal"].configure(text=f"分堆重發：動 {n * p} 次（{n} 張 × {p} 輪）" + mark.get("deal", ""))
        ps["lbl_hint"].configure(text=f"→ 發 {p} 輪；堆越多輪數越少")
        ps["var_how"].set(ps["how"] or fast)

    def _ps_begin(self):
        ps = self.ps
        ps["p"], ps["j"] = 0, 0
        ps["mode"] = ps["var_how"].get()
        if ps["mode"] == "insert":
            if ps["moves"]:
                self._ps_move_screen()
            else:
                self._ps_done_screen()
        else:
            ps["k"] = self._ps_k()
            ps["plan"] = sorter.make_plan(ps["scan"], ps["target"], ps["k"])
            self._ps_deal_screen()
        ps["dlg"].center()  # 換成大小不同的畫面：重新放到中間

    def _ps_move_screen(self):
        """「抽出再插回」：一次一張，抽出哪張、插到哪張的下面。"""
        ps = self.ps
        self._ps_clear()
        frm = ps["frm"]
        ps["lbl_where"] = ttk.Label(frm, text="", style="Sub.TLabel")
        ps["lbl_where"].pack(anchor="w")
        tk.Frame(frm, bg=BG_APP, width=810, height=1).pack()
        box = tk.Frame(frm, bg=BG_APP)
        box.pack(fill="x", pady=(14, 6))
        box.columnconfigure(1, weight=1, minsize=420)
        for r, k in ((0, "out"), (2, "in")):
            ps[f"lbl_{k}_do"] = tk.Label(box, text="", bg=BG_APP, fg=ACCENT, font=(UI_FONT, 22, "bold"))
            ps[f"lbl_{k}_do"].grid(row=r, column=0, sticky="w", padx=(0, 18), pady=(10, 0))
            ps[f"lbl_{k}"] = tk.Label(box, text="", bg=BG_APP, fg=TEXT, font=(UI_FONT, 16, "bold"), anchor="w")
            ps[f"lbl_{k}"].grid(row=r, column=1, sticky="w", pady=(10, 0))
            ps[f"lbl_{k}_at"] = ttk.Label(box, text="", style="Sub.TLabel")
            ps[f"lbl_{k}_at"].grid(row=r + 1, column=1, sticky="w")
        b = ttk.Frame(frm)
        b.pack(fill="x", pady=(16, 0))
        ps["btn_next"] = ttk.Button(b, text="插好了 ▶", style="Accent.TButton", command=lambda: self._ps_step(1))
        ps["btn_next"].pack(side="right")
        ps["btn_prev"] = ttk.Button(b, text="◀ 上一張", command=lambda: self._ps_step(-1))
        ps["btn_prev"].pack(side="right", padx=(0, 6))
        self._fit_styles(frm)
        self._ps_show_move()

    def _ps_show_move(self):
        ps = self.ps
        mv = ps["moves"][ps["j"]]
        ps["lbl_where"].configure(text=f"還有 {len(ps['moves']) - ps['j']} 張要換位置")
        ps["lbl_out_do"].configure(text="抽出")
        ps["lbl_out"].configure(text=self._sheet_text(mv.sheet, total=False))
        ps["lbl_out_at"].configure(text=f"從上面數第 {mv.at} 張")
        top = mv.under is None
        ps["lbl_in_do"].configure(text="放到" if top else "插到")
        ps["lbl_in"].configure(text="整疊最上面" if top else f"{self._sheet_text(mv.under, total=False)}　的下面")
        ps["lbl_in_at"].configure(text="" if top else f"抽出後從上面數第 {mv.under_at} 張")
        ps["btn_prev"].configure(state="normal" if ps["j"] else "disabled")
        ps["btn_next"].focus_set()

    def _ps_piles(self):
        """這一輪發完時每一疊（堆）有哪些紙：[[(第幾張拿到, 紙), …], …]，每疊第一個是最先放的（在最下面）。"""
        piles = [[] for _ in range(self.ps["k"])]
        for n, (sheet, d) in enumerate(self.ps["plan"][self.ps["p"]].deal):
            piles[d].append((n, sheet))
        return piles

    def _ps_table(self, frm, top=False):
        """每疊的第一張是哪張（top：再加一欄最上面那張，疊起來前可以核對）。兩種寬度一樣，換畫面時視窗不會忽大忽小。"""
        piles = self._ps_piles()
        cols = [("pile", "疊", 70), ("n", "這輪第幾張", 90), ("first", "這疊的第一張（在最下面）", 650)]
        if top:
            cols[1:] = [("count", "張數", 60), ("first", "這疊的第一張（在最下面）", 340), ("top", "最上面那張", 340)]
        box = ttk.Frame(frm, style="Card.TFrame", padding=6)
        box.pack(fill="x", pady=(12, 0))
        tv = ttk.Treeview(box, columns=[c for c, _t, _w in cols], show="headings", height=min(len(piles), 8),
                          selectmode="none", takefocus=0)
        for c, t, w in cols:
            tv.heading(c, text=t, anchor="w")
            tv.column(c, width=w, anchor="w", stretch=c in ("first", "top"))
        tv.tag_configure("now", background=ACCENT_SOFT)
        for d, pile in enumerate(piles):
            first = self._sheet_text(pile[0][1], total=False) if pile else "（這輪沒有）"
            last = "" if not pile else "同一張" if len(pile) == 1 else self._sheet_text(pile[-1][1], total=False)
            vals = (f"第 {d + 1} 堆", len(pile), first, last) if top else \
                   (f"第 {d + 1} 堆", pile[0][0] + 1 if pile else "—", first)
            tv.insert("", "end", iid=str(d), values=vals)
        if len(piles) > 8:
            sb = ttk.Scrollbar(box, orient="vertical", command=tv.yview)
            tv.configure(yscrollcommand=sb.set)
            sb.pack(side="right", fill="y")
        tv.pack(side="left", fill="both", expand=True)
        return tv

    def _ps_slide(self, v):
        """拖進度滑桿：跳到這一輪的第幾張。"""
        ps = self.ps
        j = max(0, min(len(ps["plan"][ps["p"]].deal) - 1, round(float(v))))
        if j != ps["j"]:
            ps["j"] = j
            self._ps_show()

    def _ps_deal_screen(self):
        ps = self.ps
        self._ps_clear()
        frm = ps["frm"]
        deal = ps["plan"][ps["p"]].deal
        ps["lbl_where"] = ttk.Label(frm, text="", style="Sub.TLabel")
        ps["lbl_where"].pack(anchor="w")
        # 進度滑桿：拖到這一輪的任何一張（點一下軌道直接跳到那裡）
        sc = ps["scale"] = ttk.Scale(frm, from_=0, to=max(1, len(deal) - 1), orient="horizontal", takefocus=0,
                                     command=self._ps_slide)
        sc.pack(fill="x", pady=(6, 4))
        if len(deal) < 2:
            sc.state(["disabled"])

        def jump(e):
            if "slider" not in sc.identify(e.x, e.y) and not sc.instate(["disabled"]):
                sc.set(sc.get(e.x, e.y))
                sc.update_idletasks()  # 滑塊移到滑鼠下面，按住可以接著拖
        sc.bind("<Button-1>", jump)
        tk.Frame(frm, bg=BG_APP, width=810, height=1).pack()  # 固定最小寬度：換下一張時字長不同，視窗也不會忽大忽小
        ps["lbl_pile"] = tk.Label(frm, text="", bg=BG_APP, fg=ACCENT, font=(UI_FONT, 54, "bold"), width=8)
        ps["lbl_pile"].pack(pady=(14, 4))
        ps["lbl_sheet"] = ttk.Label(frm, text="", font=(UI_FONT, 15))
        ps["lbl_sheet"].pack(padx=40)
        ps["lbl_first"] = ttk.Label(frm, text=" ", foreground=ACCENT, font=(UI_FONT, 10, "bold"))
        ps["lbl_first"].pack(pady=(4, 0))
        ps["tree"] = self._ps_table(frm) if ps["show_first"] else None
        b = ttk.Frame(frm)
        b.pack(fill="x", pady=(16, 0))
        ps["btn_next"] = ttk.Button(b, text="放好了，下一張 ▶", style="Accent.TButton", command=lambda: self._ps_step(1))
        ps["btn_next"].pack(side="right")
        ps["btn_prev"] = ttk.Button(b, text="◀ 上一張", command=lambda: self._ps_step(-1))
        ps["btn_prev"].pack(side="right", padx=(0, 6))
        ps["btn_first"] = ttk.Button(b, text="收起每堆第一張" if ps["show_first"] else "看每堆第一張", command=self._ps_toggle_first)
        ps["btn_first"].pack(side="left", padx=(0, 24))
        self._fit_styles(frm)
        self._ps_show()

    def _ps_toggle_first(self):
        """發牌畫面平常只寫手上這張；要核對每堆的第一張是哪張時再展開。"""
        self.ps["show_first"] = not self.ps["show_first"]
        self._ps_deal_screen()

    def _ps_show(self):
        ps = self.ps
        deal = ps["plan"][ps["p"]].deal
        sheet, pile = deal[ps["j"]]
        ps["lbl_where"].configure(text=f"第 {ps['p'] + 1} 輪，共 {len(ps['plan'])} 輪　這輪還有 {len(deal) - ps['j']} 張")
        ps["lbl_pile"].configure(text=f"放第 {pile + 1} 堆")
        ps["lbl_sheet"].configure(text=self._sheet_text(sheet, total=False))
        is_first = all(d != pile for _s, d in deal[:ps["j"]])
        ps["lbl_first"].configure(text="★ 這堆的第一張" if is_first else " ")
        ps["scale"].set(ps["j"])
        if ps["tree"] is not None:
            for iid in ps["tree"].get_children():
                ps["tree"].item(iid, tags=("now",) if iid == str(pile) else ())
            ps["tree"].see(str(pile))
        ps["btn_prev"].configure(state="normal" if ps["j"] or ps["p"] else "disabled")
        ps["btn_next"].focus_set()

    def _ps_key(self, e, d):
        ps = getattr(self, "ps", None)
        if not ps or self._key_repeat(e):  # 按住不放、連按：不連發（放開才算下一次）
            return "break"
        if ps.get("mode") == "insert" and "lbl_out" in ps and ps["lbl_out"].winfo_exists():
            self._ps_step(d)
            return "break"
        if ps.get("plan") is None or "lbl_pile" not in ps or not ps["lbl_pile"].winfo_exists():
            # 「疊好了」：剛換到這個畫面 0.6 秒內的按鍵不算（按住 Enter 不放才不會跳過疊牌）
            if d > 0 and ps.get("collect_btn") is not None and ps["collect_btn"].winfo_exists() \
                    and time.monotonic() - ps.get("since", 0) > 0.6:
                ps["collect_btn"].invoke()
            return "break"
        self._ps_step(d)
        return "break"

    def _ps_step(self, d):
        ps = self.ps
        if ps["mode"] == "insert":
            j = ps["j"] + d
            if j >= len(ps["moves"]):
                self._ps_done_screen()
            elif j >= 0:
                ps["j"] = j
                self._ps_show_move()
            return None
        deal = ps["plan"][ps["p"]].deal
        j = ps["j"] + d
        if j < 0:
            if ps["p"] == 0:
                return
            ps["p"] -= 1
            ps["j"] = len(ps["plan"][ps["p"]].deal) - 1
            return self._ps_deal_screen()
        if j >= len(deal):
            return self._ps_collect_screen()
        ps["j"] = j
        self._ps_show()

    def _ps_collect_screen(self):
        ps = self.ps
        self._ps_clear()
        frm, k, last = ps["frm"], ps["k"], ps["p"] == len(ps["plan"]) - 1
        top_first = ps["plan"][ps["p"]].top_first
        ttk.Label(frm, text=f"第 {ps['p'] + 1} 輪發完了：把堆疊起來", font=(UI_FONT, 13, "bold")).pack(anchor="w")
        order = (f"第 1 堆放最上面，第 2 堆放在它下面……第 {k} 堆在最下面" if top_first else
                 f"第 {k} 堆放最上面，第 {k - 1} 堆放在它下面……第 1 堆在最下面")
        ps["lbl_collect"] = ttk.Label(frm, text=f"每一堆整疊不要翻面、不要打散：{order}（正面朝上）。",
                                      wraplength=520, justify="left")
        ps["lbl_collect"].pack(anchor="w", pady=(6, 0))
        self._ps_table(frm, top=True)
        nxt = ps["target"][0] if last else ps["plan"][ps["p"] + 1].deal[0][0]
        ps["lbl_top"] = ttk.Label(frm, text=("疊好後最上面那張" if last else f"疊好後最上面那張（第 {ps['p'] + 2} 輪第一張）")
                                  + f"應該是：{self._sheet_text(nxt, total=False)}", font=(UI_FONT, 10, "bold"))
        ps["lbl_top"].pack(anchor="w", pady=(10, 12))
        b = ttk.Frame(frm)
        b.pack(fill="x")
        if last:
            ttk.Label(frm, style="Sub.TLabel", text="疊好後，由上到下就是殘值處理清冊的順序。").pack(anchor="w")
            ps["collect_btn"] = ttk.Button(b, text="疊好了 ✓", style="Accent.TButton", command=self._ps_done_screen)
        else:
            ps["collect_btn"] = ttk.Button(b, text=f"疊好了，開始第 {ps['p'] + 2} 輪 ▶", style="Accent.TButton",
                                           command=self._ps_next_pass)
        ps["collect_btn"].pack(side="right")
        ttk.Button(b, text="◀ 回到這輪最後一張", command=self._ps_back_to_deal).pack(side="right", padx=(0, 6))
        self._fit_styles(frm)
        ps["collect_btn"].focus_set()

    def _ps_back_to_deal(self):
        self.ps["j"] = len(self.ps["plan"][self.ps["p"]].deal) - 1
        self._ps_deal_screen()

    def _ps_next_pass(self):
        self.ps["p"] += 1
        self.ps["j"] = 0
        self._ps_deal_screen()

    def _ps_done_screen(self):
        ps = self.ps
        self._ps_clear()
        frm = ps["frm"]
        ttk.Label(frm, text="排好了 ✓", font=(UI_FONT, 13, "bold"), foreground=GREEN).pack(anchor="w")
        ttk.Label(frm, style="Sub.TLabel", text="由上到下應該是這個順序（可以抽幾張核對）：").pack(anchor="w", pady=(4, 6))
        lb = ps["list"] = tk.Listbox(frm, height=12, width=56, font=(UI_FONT, 10), activestyle="none")
        lb.pack(fill="both", expand=True)
        for n, i in enumerate(ps["target"]):
            lb.insert("end", f"{n + 1:>4}. {self._sheet_text(i)}" + ("　（清冊上沒有）" if i in ps["missing"] else ""))
        b = ttk.Frame(frm)
        b.pack(fill="x", pady=(12, 0))
        ttk.Button(b, text="關閉", command=ps["dlg"].destroy).pack(side="right")
        ps["collect_btn"] = None
        self._fit_styles(frm)

    def _dialog(self, title, at=None):
        """對話框，放在主視窗中間；at：改成蓋在這個元件上面（不擋住其他地方）。"""
        dlg = tk.Toplevel(self)
        dlg.title(title)
        dlg.transient(self)
        dlg.configure(bg=BG_APP)
        dlg.bind("<Escape>", lambda e: dlg.destroy())
        dlg.after(50, dlg.grab_set)

        def center():  # 放在主視窗中間
            dlg.update_idletasks()
            x = self.winfo_rootx() + (self.winfo_width() - dlg.winfo_reqwidth()) // 2
            y = self.winfo_rooty() + max(40, (self.winfo_height() - dlg.winfo_reqheight()) // 3)
            if at is not None and at.winfo_ismapped():
                x = at.winfo_rootx() + (at.winfo_width() - dlg.winfo_reqwidth()) // 2
                x = min(x, self.winfo_rootx() + self.winfo_width() - dlg.winfo_reqwidth() - 10)
            dlg.geometry(f"+{max(0, x)}+{max(0, y)}")
        dlg.after(10, center)
        dlg.center = center
        return dlg

    # ---------- 人工確認
    def _selected_fields(self):
        if self.shown not in self.results:
            return []
        names = {self.tree_f.item(i, "values")[0] for i in self.tree_f.selection()}
        return [d for d in self.results[self.shown][1] if d[2] in names]

    def mark_fields(self, on=True):
        sel = [d for d in self._selected_fields() if d[5] != OK]
        names = {d[2] for d in sel}
        idxs = [self.shown] if sel else []
        with self.ov.batch():
            for d in sel:
                self.ov.set_field(d, on)
            # 同一張需求單拆開的其他件：紙本是同一張，同一個欄位一起標
            for j in self._siblings(self.shown):
                hit = False
                for d in self.results[j][1]:
                    if d[2] in names and d[5] != OK:
                        self.ov.set_field(d, on)
                        hit = True
                if hit:
                    idxs.append(j)
        if on:
            self._learn_typos(sel)
        self._after_mark(idxs)

    def mark_page(self, on=True):
        idxs = self._targets("page", self._with_siblings(self._sel_pages()))[0]
        with self.ov.batch():
            for i in idxs:
                self.ov.set_page(self.results[i][0], on)
        self._after_mark(idxs)

    def _learn_typos(self, details):
        """單一欄位標成無異常的文字欄位（名稱、廠牌、型式）：記進錯字對照表，下次自動更正。
        整頁標記不記（整頁可能是因為別的原因放行，不一定是辨識錯字）。"""
        try:
            n = core.learn_typos(details)
        except OSError:
            return
        if n:
            self.lbl_prog.configure(text=f"已記下 {n} 個辨識錯字（{core.TYPO_FILE}），下次自動更正")

    def unmark(self):
        """取消：有選欄位就取消那些欄位（目前顯示的頁），同時取消選取的頁的整頁標記。"""
        idxs = self._targets("page", self._with_siblings(self._sel_pages()))[0]
        names = {d[2] for d in self._selected_fields()}
        with self.ov.batch():
            for d in self._selected_fields():
                self.ov.set_field(d, False)
                self.ov.set_fixed_field(d, False)
            for j in self._siblings(self.shown) if names else ():
                for d in self.results[j][1]:
                    if d[2] in names:
                        self.ov.set_field(d, False)
                        self.ov.set_fixed_field(d, False)
            for i in idxs:
                self.ov.set_page(self.results[i][0], False)
        self._after_mark(idxs)

    # ---------- 多選：選取的頁
    def _sel_pages(self):
        """清單中選取的需求單頁（可多選）；沒選就是目前顯示的這頁。"""
        if self._in_review:  # 審核模式一次只處理畫面上這一頁
            return [self.shown] if self.shown in self.results else []
        sel = [int(i) for i in self.tree.selection() if i.isdigit() and int(i) in self.results]
        if not sel and self.shown in self.results:
            sel = [self.shown]
        return sel

    def _siblings(self, i):
        """同一張需求單（一段分號）拆開的其他件。"""
        if i not in self.results:
            return []
        f = self.results[i][0][0]
        if not f.part:
            return []
        return [j for j in sorted(self.results) if j != i and self.results[j][0][0].part
                and self.results[j][0][0].parent_sig == f.parent_sig]

    def _with_siblings(self, idxs):
        out = list(idxs)
        for i in idxs:
            out += [j for j in self._siblings(i) if j not in out]
        return out

    def _select_all_pages(self, _e=None):
        self.tree.selection_set([str(i) for i in sorted(self.results) if self.tree.exists(str(i))])
        return "break"

    def _elig(self, kind, i):
        """第 i 頁可以做這個動作嗎？"""
        f, _item, res, _note = self.results[i][0]
        if kind == "page":
            return res not in (OK, *SKIPPED)
        if kind == "fixed":
            return core.can_fix(self._eff(i)[0])
        if kind == "notreg":
            return res not in (EXCLUDED, ATTACH)
        if kind == "reg":
            return f.ok and res not in (EXCLUDED, ATTACH)
        if kind == "attach":
            return res != EXCLUDED
        return True  # excl

    def _is_on(self, kind, i):
        row = self.results[i][0]
        f, res = row[0], row[2]
        return {"page": lambda: self.ov.has_page(row), "fixed": lambda: self.ov.is_fixed(f) or self.ov.has_fixed_fields(f),
                "notreg": lambda: res == NOTREG, "excl": lambda: res == EXCLUDED,
                "reg": lambda: self.ov.is_registered(f), "attach": lambda: res == ATTACH}[kind]()

    def _targets(self, kind, idxs=None):
        """(選取的頁中可以做的, 是否全部都已經是開的)。全部都開的 → 按鈕是「取消」，否則一律打開。"""
        idxs = self._sel_pages() if idxs is None else idxs
        t = [i for i in idxs if self._elig(kind, i)]
        return t, bool(t) and all(self._is_on(kind, i) for i in t)

    def _toggle_many(self, kind, what, apply):
        if not self._can_rematch(what):
            return
        idxs, all_on = self._targets(kind)
        if not idxs:
            return
        with self.ov.batch():
            for i in idxs:
                apply(self.results[i][0][0], not all_on)
        self._rematch()

    # ---------- 抽除、無法登錄、更正編號（會重新比對）
    def _running(self):
        return self.final is None and bool(self.thread and self.thread.is_alive())

    _reread_thread = None

    def _can_rematch(self, what):
        if self.shown not in self.results:
            return False
        if self._running() or not self.final or (self._reread_thread and self._reread_thread.is_alive()):
            messagebox.showinfo("請稍候", f"請等檢查完成後再{what}。")
            return False
        return True

    def toggle_exclude(self):
        self._toggle_many("excl", "抽除", self.ov.set_excluded)

    def toggle_attach(self):
        """設為附頁（照片、附件、印到第二頁的那張）或取消；同一張拆開的每一件一起。"""
        if not self._can_rematch("標記"):
            return
        idxs, all_on = self._targets("attach", self._with_siblings(self._sel_pages()))
        if not idxs:
            return
        with self.ov.batch():
            for i in idxs:
                self.ov.set_attach(self.results[i][0][0], not all_on)
        # 不是附頁、但當初沒讀到編號分號的頁：重新辨識（鉛筆記號、污漬擋到時會再試去掉淡筆跡）
        unread = sorted({(f.file, f.page) for f in (self.results[i][0][0] for i in idxs)
                         if all_on and not f.ok and not f.manual})
        if unread:
            self._reread_pages(unread)
        else:
            self._rematch()

    def _reread_pages(self, pages):
        """重新辨識幾頁（背景執行），寫回暫存後重新比對這一輪。"""
        paths = {p.name: p for p in self._form_files()}
        todo = [(paths[n], pg) for n, pg in pages if n in paths]
        if not todo:
            self._rematch()
            return
        self.lbl_prog.configure(text=f"重新辨識 {len(todo)} 頁…")
        self.configure(cursor="watch")
        got = {}

        def work():
            for p, pg in todo:
                try:
                    got[(p.name, pg)] = core.reread_page(p, pg)
                except Exception as e:  # 檔案被移走、電腦不能辨識…
                    got[(p.name, pg)] = e
        th = threading.Thread(target=work, daemon=True)
        th.start()
        self._reread_thread = th

        def poll():
            if th.is_alive():
                self.after(200, poll)
                return
            self._reread_thread = None
            self.configure(cursor="")
            bad = [f"第{pg}頁" for (_n, pg), r in sorted(got.items()) if not getattr(r, "ok", False)]
            no_ocr = next((r for r in got.values() if isinstance(r, core.OcrUnavailable)), None)
            self._rerun()  # 用新的暫存重新比對（不用再辨識別的頁）
            if no_ocr:
                messagebox.showinfo("重新辨識", f"這台電腦不能辨識，{'、'.join(bad)}沒有重新辨識：{no_ocr}\n"
                                    "請看掃描圖，按「更正編號／分號」照紙本填。", parent=self)
            elif bad:
                messagebox.showinfo("重新辨識", f"{'、'.join(bad)}重新辨識後還是沒讀到編號、分號。\n"
                                    "請看掃描圖，按「更正編號／分號」照紙本填。", parent=self)
        self.after(200, poll)

    def toggle_notreg(self):
        self._toggle_many("notreg", "標記", lambda f, on: self.ov.set_notreg(f, on, "人工標記"))

    def toggle_registered(self):
        """這幾張需求單已經登錄進系統（或取消）：複製登錄清單時不再列入，再登錄失敗也不標成無法登錄。"""
        def apply(f, on):
            self.ov.set_registered(f, on, "人工標記", save=False)
            if on and self.ov.is_notreg(f):  # 已經登錄進去了，就不是無法登錄
                self.ov.set_notreg(f, False)
        self._toggle_many("reg", "標記", apply)

    def _exclude_from_nr(self):
        """「無法登錄」分頁：抽除選取的頁（選單號＝那張單底下的所有頁）。"""
        tv = self.tree_nr
        idxs = set()
        for iid in tv.selection():
            if iid.startswith("p:"):
                idxs.add(int(iid[2:]))
            elif iid.startswith("n:"):  # 點到案名那幾行＝選那張單
                idxs.update(int(c[2:]) for c in tv.get_children(tv.parent(iid)) if c.startswith("p:"))
            elif iid.startswith("g:"):
                idxs.update(int(c[2:]) for c in tv.get_children(iid) if c.startswith("p:"))
        idxs = sorted(i for i in idxs if i in self.results and self.results[i][0][2] != EXCLUDED)
        if not idxs:
            messagebox.showinfo("沒有選取", "請先在表格中選取要抽除的頁或單號（可用 Ctrl、Shift 多選）。")
            return
        if self._running() or not self.final:
            messagebox.showinfo("請稍候", "請等檢查完成後再抽除。")
            return
        if not messagebox.askokcancel("抽除", f"抽除選取的 {len(idxs)} 頁？\n\n"
                                      "抽除後就不列入比對和報表。要恢復：在「需求單」清單選那幾頁按「↺ 恢復」。"):
            return
        with self.ov.batch():
            for i in idxs:
                self.ov.set_excluded(self.results[i][0][0], True)
        self._rematch()

    @staticmethod
    def _correct_text(f):
        """讀不到編號或分號的頁（或已經自己填過）：按鈕寫「手動填寫」，比較找得到。"""
        return "手動填寫編號／分號" if not f.ok or f.manual else "更正編號／分號"

    def correct_key(self):
        if not self._can_rematch("更正"):
            return
        if len(self._sel_pages()) > 1:
            messagebox.showinfo("一次一頁", "更正編號／分號一次只能改一頁，請在清單只選一頁。")
            return
        f = self.results[self.shown][0][0]
        orig = {k: (f.orig[k][0] if k in f.orig else f.values.get(k, "")) for k in ("編號", "分號")}
        dlg = self._dialog("更正編號／分號")
        dlg.resizable(False, False)
        frm = ttk.Frame(dlg, padding=16)
        frm.pack()
        ttk.Label(frm, text=f"{f.file} {core.page_text(f)}", font=(UI_FONT, 11, "bold")).grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Label(frm, text=f"原辨識：{orig['編號']}　{orig['分號']}", style="Sub.TLabel").grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(0, 8))
        vars_ = {}
        for r, k in enumerate(("編號", "分號"), 2):
            ttk.Label(frm, text=k).grid(row=r, column=0, sticky="w", pady=3)
            v = tk.StringVar(value=f.values.get(k, ""))
            e = ttk.Entry(frm, textvariable=v, width=28, font=("Consolas", 11))
            e.grid(row=r, column=1, sticky="w", padx=(8, 0), pady=3)
            vars_[k] = (v, e)
        tip = ("辨識錯了、紙本上的編號已經改正，或程式撈到別件的清冊資料時使用。\n"
               "按確定後就照這個編號比對（值沒改也一樣），所有欄位重新查殘值處理清冊和清冊，\n"
               "不會再自動猜別的編號。要恢復自動判斷，按「還原成辨識值」。\n"
               "一張寫好幾件時，分號可以填一段或好幾段（例如 0000001-0000003、0000005、0000007-0000009），\n"
               "會拆成每一件各一列。")
        if f.part:
            tip = (f"這張寫的是一段分號「{f.range_sub}」，這是第 {f.part[0]}／{f.part[1]} 件。\n"
                   "只改這一件：分號填一個；整段讀錯或寫錯：分號填整段（例如 0000001-0000003、0000005）。\n" + tip)
        ttk.Label(frm, style="Sub.TLabel", justify="left", text=tip).grid(
            row=4, column=0, columnspan=2, sticky="w", pady=(8, 0))

        def ok(_e=None):
            # 兩個值都存（沒改也存）：記成「人工確認的編號」，比對時不再猜別的編號
            vals = {k: v.get() for k, (v, _e2) in vars_.items()}
            if not all(core.norm_code(x) for x in vals.values()):
                messagebox.showwarning("編號不完整", "編號和分號都要填。", parent=dlg)
                return
            if core.sub_range(vals["分號"]):
                # 填的是一段分號：存在整頁（拆開的件存在拆開前那一頁），件數會變，整個重新比對（用辨識暫存，很快）
                self.ov.set_correction(f, vals, sig=f.parent_sig or None)
                dlg.destroy()
                self._rerun()
                return
            self.ov.set_correction(f, vals)
            dlg.destroy()
            self._rematch()

        def reset():
            # 拆開的件：自己沒有更正、但整段改過 → 整段還原（件數會變，整個重新比對）
            if f.part and not self.ov.correction(f) and self.ov.keys.get(f.parent_sig):
                self.ov.set_correction(f, None, sig=f.parent_sig)
                dlg.destroy()
                self._rerun()
                return
            self.ov.set_correction(f, None)
            dlg.destroy()
            self._rematch()

        b = ttk.Frame(frm)
        b.grid(row=5, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(b, text="還原成辨識值", command=reset).pack(side="left")
        ttk.Button(b, text="取消", command=dlg.destroy).pack(side="left", padx=4)
        ttk.Button(b, text="確定", style="Accent.TButton", command=ok).pack(side="left")
        dlg.bind("<Return>", ok)
        vars_["分號"][1].focus_set()
        vars_["分號"][1].select_range(0, "end")

    def _rerun(self):
        """件數會變的更正（改了整段分號）：整個這一輪重新比對。辨識用暫存，不重新辨識。"""
        self.start(self.first_round)

    def _rematch(self):
        """抽除、無法登錄、更正編號後重新比對（不需重新辨識）。"""
        ledger = self.final[0]
        idxs = sorted(self.results)
        rows, details = core.match(self._forms(), ledger, self.ov, self.final[3])
        by_form = {}
        for d in details:
            by_form.setdefault(id(d[0]), []).append(d)
        for i, row in zip(idxs, rows):
            self.results[i] = (row, by_form.get(id(row[0]), []))
            self._refresh_row(i)
        self._refresh_ledger_tabs()
        self._update_chips()
        self._show(self.shown)
        self._mark_dirty()

    def _mark_dirty(self):
        """人工標記改變後，報表需要更新。"""
        if self.final:
            self.dirty = True
            self.btn_report.configure(state="normal", text="更新並開啟報表")

    # ---------- 已修改（紙本已更正）
    def toggle_fixed(self, idx=None):
        base = self._sel_pages() if idx is None else [idx] if idx in self.results else []
        idxs, all_on = self._targets("fixed", self._with_siblings(base))
        if not idxs:
            return
        with self.ov.batch():
            for i in idxs:
                f = self.results[i][0][0]
                self.ov.set_fixed(f, not all_on)
                if all_on:  # 取消：一格一格標的已修改也一起取消
                    self.ov.clear_fixed_fields(f)
        for i in idxs:
            self._refresh_row(i)
        self._update_chips()
        if self.shown in idxs:
            keep = [self.tree_f.item(i, "values")[0] for i in self.tree_f.selection()]
            self._show(self.shown, keep_fields=keep)
        self._update_action_buttons()
        self._mark_dirty()

    def _on_tree_click(self, e):
        """點結果前面的 ☐／☑ 就切換「已修改」。"""
        if self.tree.identify_region(e.x, e.y) != "cell" or self.tree.identify_column(e.x) != "#3":
            return None
        iid = self.tree.identify_row(e.y)
        bb = self.tree.bbox(iid, "resx") if iid else None
        if not bb or e.x > bb[0] + 26:
            return None
        if iid.isdigit() and int(iid) in self.results and self.tree.set(iid, "fix"):
            self.toggle_fixed(int(iid))
        return None

    def _ledger_unreadable(self, files):
        """殘值處理清冊讀不到任何品項：多半是格式和程式認得的不同。可以複製遮掉內容的結構，貼給開發者調整。"""
        names = "、".join(Path(f).name for f in files)
        if messagebox.askyesno(
                "殘值處理清冊讀不到品項",
                f"{names} 讀不到任何「編號-分號」，可能是格式和程式認得的不同（例如財產和物品的殘值處理清冊排法不一樣）。"
                "這個檔案的品項都會變成「已登錄卻不在殘值處理清冊上」。\n\n"
                "要複製這個檔案的結構嗎？數字、英文、品名都會遮掉，只留標題常用字；貼給開發者就能調整。", parent=self):
            text = "\n\n".join(f"檔案 {i + 1}\n" + core.ledger_layout_text(Path(f)) for i, f in enumerate(files))
            self.clipboard_clear()
            self.clipboard_append(text)
            self._ledger_layout = text  # 測試用
            messagebox.showinfo("已複製", "檔案結構已複製到剪貼簿，可以直接貼上（Ctrl+V）。", parent=self)

    def _n_unmatched(self):
        """第二輪：殘值處理清冊上沒對到已登錄頁的品項數（第一輪、還沒比對是 0）。"""
        fin = self.final
        return len(fin[1]) if fin and fin[0] is not None and not self.first_round else 0

    def show_unmatched(self):
        """切到「殘值處理清冊未對應」分頁（審核模式先回清單）。"""
        if self._in_review:
            self.exit_review()
        try:
            self.nb.select(1)
        except tk.TclError:
            return
        self.lbl_prog.configure(text=f"殘值處理清冊上有 {self._n_unmatched()} 筆沒對到已登錄的需求單："
                                     "可能漏登、登錯編號分號，或多登了，要查明")

    def _refresh_ledger_tabs(self):
        self._refresh_notreg_tab()
        ledger, _old, self_probs, register = self.final
        for tv in (self.tree_un, self.tree_self):
            tv.delete(*tv.get_children())
        if ledger is None:  # 第一輪沒有殘值處理清冊
            return
        unmatched = [it for it in ledger if not it.matched_by]
        self.final = (ledger, unmatched, self_probs, register)
        for it in unmatched:
            self.tree_un.insert("", "end", values=(it.file, it.page, it.key, it.name, it.brand_model))
        for it, msg in self_probs:
            self.tree_self.insert("", "end", values=(it.file, it.page, it.key, msg))
        self.nb.tab(1, text=("⚠ " if unmatched else "") + f"殘值處理清冊未對應（{len(unmatched)}）")
        self.nb.tab(2, text=f"殘值處理清冊自我檢查（{len(self_probs)}）")

    # ---------- 無法登錄分頁
    def _notreg_groups(self):
        """[(分組鍵, 單號, 案名, [(idx, f, 入帳日期, 備註)])]，排序：查到單號的 → 查不到 → 還沒查。"""
        groups = {}
        for idx in sorted(self.results):
            row, _ = self._eff(idx)
            f, _item, res, _note = row
            if res not in (NOTREG, REDUCED):
                continue
            no, name, date, note = self.ov.notreg_doc(f)
            k = (0, no, name) if no else (1, "", "") if note else (2, "", "")
            groups.setdefault(k, []).append((idx, f, date, note))
        return [(k, k[1], k[2], groups[k]) for k in sorted(groups)]

    def _page_label(self, file, page, part=()):
        """「第 102 / 250 頁」：後面是這次掃描這個檔案的總頁數（還不知道時只寫第幾頁）。
        一張寫一段分號、拆成好幾件時加「（第 2／9 件）」。"""
        n = (getattr(self, "file_pages", None) or {}).get(file)
        s = f"第 {page} / {n} 頁" if n else f"第 {page} 頁"
        return s + (f"（第 {part[0]}／{part[1]} 件）" if part else "")

    def _on_nr_resize(self, e):
        if abs(e.width - self._nr_w) > 12:
            self._nr_w = e.width
            self.after_idle(self._refresh_notreg_tab)

    def _refresh_notreg_tab(self):
        tv = self.tree_nr
        tv.delete(*tv.get_children())
        if not getattr(self, "results", None):
            return
        groups = self._notreg_groups()
        pages = sum(len(g[3]) for g in groups)
        n_red = sum(1 for g in groups for it in g[3] if self.results[it[0]][0][2] == REDUCED)
        title = "無法登錄／已減損" if n_red else "無法登錄"
        self.nb.tab(3, text=f"{title}（{pages}）" if pages else "無法登錄")
        n_doc = sum(1 for g in groups if g[0][0] == 0)
        n_wait = sum(len(g[3]) for g in groups if g[0][0] == 2)
        self.lbl_nr.configure(text=(f"{pages} 頁，分屬 {n_doc} 張單" + (f"；{n_wait} 頁還沒查（第 3 步）" if n_wait else ""))
                              if pages else "沒有無法登錄、已減損的頁。")
        font = tk.font.Font(font=(UI_FONT, 10))
        width = max(160, (tv.winfo_width() if tv.winfo_width() > 50 else 300) - 46)
        for n_g, (k, no, name, items) in enumerate(groups):
            gid = f"g:{k}"
            if n_g:  # 卡片之間的空白
                tv.insert("", "end", iid=f"s:{k}", text="", tags=("spacer",))
            label = (f"殘值處理清冊單號 {no}" if k[0] == 0 else "查不到單號" if k[0] == 1 else "還沒查單號（第 3 步）") + \
                f"　（{len(items)} 頁）"
            tv.insert("", "end", iid=gid, text=label, open=gid not in self._nr_closed,
                      tags=("group",) + (("pending",) if k[0] else ()))
            dates = "、".join(dict.fromkeys(d for _i, _f, d, _n in items if d))
            head = [f"案名：{name}"] if name else []
            if dates:
                head.append(f"入帳日期：{dates}")
            j = 0
            for line in head:  # 案名太長：照寬度換成好幾行
                for part in self._clip(line, font, width, lines=4).split("\n"):
                    tv.insert(gid, "end", iid=f"n:{k}:{j}", text=part, tags=("name",))
                    j += 1
            for idx, f, d, n in items:
                res = self.results[idx][0][2]
                page = self._page_label(f.file, f.page, f.part)
                if self.multi_files:
                    page = f"{f.file} {page}"
                key = f"{core.norm_code(f.values.get('編號'))}　分號 {f.values.get('分號', '')}" if f.ok else "（沒讀到編號）"
                extra = "　".join(t for t in ("⊖ 已減損" if res == REDUCED else "", n) if t)
                tv.insert(gid, "end", iid=f"p:{idx}", text=f"　{page}　{key}" + (f"　{extra}" if extra else ""),
                          tags=(("reduced",) if res == REDUCED else ()))

    def _on_select_notreg(self, _e=None):
        sel = self.tree_nr.selection()
        if not sel:
            return
        iid = self.tree_nr.focus() if self.tree_nr.focus() in sel else sel[0]
        if iid.startswith("p:"):  # 點需求單頁：右邊顯示那一頁
            self._show(int(iid[2:]))
        elif iid.startswith("s:"):  # 卡片之間的空白不能選
            self.tree_nr.selection_remove(iid)
        else:  # 點單號：記住展開／收合
            self.after(10, self._remember_nr_open)

    def _remember_nr_open(self):
        for gid in self.tree_nr.get_children():
            if gid.startswith("g:"):
                (self._nr_closed.discard if self.tree_nr.item(gid, "open") else self._nr_closed.add)(gid)

    def _open_notreg_groups(self, on):
        for gid in self.tree_nr.get_children():
            self.tree_nr.item(gid, open=on)
        self._remember_nr_open()

    def _copy_notreg_table(self):
        lines = ["當時殘值處理清冊單號\t當時案名\t當時入帳日期\t編號-分號\t掃描檔\t頁\t備註"]
        for k, no, name, items in self._notreg_groups():
            for _idx, f, d, n in items:
                lines.append("\t".join([no or ("（查不到單號）" if k[0] == 1 else "（還沒查）"), name, d,
                                        f.key if f.ok else "", f.file, str(f.page), n]))
        if len(lines) == 1:
            messagebox.showinfo("沒有資料", "沒有無法登錄的頁。")
            return
        self.clipboard_clear()
        self.clipboard_append("\n".join(lines))
        self.lbl_nr.configure(text=f"已複製 {len(lines) - 1} 列（可以直接貼到 Excel）")

    def _after_mark(self, idxs=()):
        if self.shown not in self.results:
            return
        for i in {self.shown, *idxs}:
            self._refresh_row(i)
        self._update_chips()
        keep = [self.tree_f.item(i, "values")[0] for i in self.tree_f.selection()]
        self._show(self.shown, keep_fields=keep)
        self._mark_dirty()

    def _page_menu(self, e):
        iid = self.tree.identify_row(e.y)
        if not (iid.isdigit() and int(iid) in self.results):
            return
        if iid not in self.tree.selection():  # 在選取範圍外按右鍵：改選這一頁；範圍內：保留多選
            self.tree.selection_set(iid)
        self.tree.focus(iid)
        self._show(int(iid))
        st = self._action_state()
        n = st["n"]
        many = f"（{n} 頁）" if n > 1 else ""
        self.menu.entryconfigure(0, label="✔ 整頁無異常" + many, state=st["page"][0])
        self.menu.entryconfigure(1, label="↶ 取消標記" + many, state=st["unmark"])
        self.menu.entryconfigure(3, label=("☐ 取消已修改" if st["fixed"][1] else "☑ 已修改") + many,
                                 state=st["fixed"][0])
        self.menu.entryconfigure(4, label=f"✎ {self._correct_text(self.results[int(iid)][0][0])}…", state=st["correct"])
        self.menu.entryconfigure(5, label=("↺ 取消無法登錄" if st["notreg"][1] else "✖ 無法登錄") + many,
                                 state=st["notreg"][0])
        self.menu.entryconfigure(6, label=("↺ 恢復" + ("此頁" if n == 1 else f"選取的 {n} 頁")) if st["excl"][1]
                                 else ("⊘ 抽除此頁" if n == 1 else f"⊘ 抽除選取的 {n} 頁"),
                                 state=st["excl"][0])
        self.menu.entryconfigure(7, label=("↺ 取消已登錄" if st["reg"][1] else "✓ 已登錄") + many,
                                 state=st["reg"][0])
        self.menu.entryconfigure(8, label=("↺ 不是附頁" if st["attach"][1] else "↳ 設為附頁") + many,
                                 state=st["attach"][0])
        self._popup(self.menu, e)

    def _action_state(self):
        """選取的頁能做哪些動作：{動作: (state, 全部都已經是開的)}。"""
        idxs = self._sel_pages()
        idle = bool(idxs) and self.final is not None and not self._running()
        st = {"n": len(idxs)}
        linked = self._with_siblings(idxs)  # 整頁無異常、已修改：同一張需求單拆開的每一件一起
        for kind in ("page", "fixed", "notreg", "excl", "reg", "attach"):
            tg, on = self._targets(kind, linked if kind in ("page", "fixed", "attach") else idxs)
            needs_idle = kind in ("notreg", "excl", "reg", "attach")  # 這些會重新比對
            st[kind] = ("normal" if tg and (idle or not needs_idle) else "disabled", on)
        pg = self._targets("page", linked)[0]
        st["unpage"] = "normal" if any(self.ov.has_page(self.results[i][0]) for i in pg) else "disabled"
        one = idxs[0] if len(idxs) == 1 else None
        # 沒讀到編號或分號的頁也可以更正（自己輸入編號、分號後就照它比對）
        st["correct"] = ("normal" if idle and one is not None and self.results[one][0][2] != EXCLUDED else "disabled")
        fields = one is not None and one == self.shown and self.results[one][0][2] not in SKIPPED and any(
            self.ov.has_field(d) for d in self.results[one][1])
        st["unmark"] = "normal" if st["unpage"] == "normal" or fields else "disabled"
        return st

    def _update_action_buttons(self):
        has = self.shown in self.results
        row = self.results[self.shown][0] if has else None
        sel = self._selected_fields()
        st = self._action_state()
        n = st["n"]
        self.lbl_r2.configure(text=self._t("這張需求單：", "這張：") if n <= 1 else f"已選 {n} 頁：",
                              foreground=TEXT2 if n <= 1 else ACCENT)
        # 欄位只看右邊顯示的這一頁；選好幾頁時不提供，免得以為會套用到全部
        self.btn_mark_field.configure(state="normal" if n <= 1 and any(d[5] != OK for d in sel) else "disabled")
        self.btn_mark_page.configure(state=st["page"][0])
        self.btn_unmark.configure(state=st["unmark"])
        self.btn_exclude.configure(text=self._t("↺ 恢復此頁", "↺ 恢復") if st["excl"][1] and n <= 1 else "↺ 恢復" if st["excl"][1]
                                   else self._t("⊘ 抽除此頁", "⊘ 抽除") if n <= 1 else "⊘ 抽除", state=st["excl"][0])
        self.btn_notreg.configure(text=self._t("↺ 取消無法登錄", "↺ 取消") if st["notreg"][1] else "✖ 無法登錄",
                                  state=st["notreg"][0])
        text = self._correct_text(row[0]) if has else "更正編號／分號"
        self.btn_correct.configure(text="✎ " + self._t(text, text[:-5]), state=st["correct"])
        self.btn_registered.configure(text=self._t("↺ 取消已登錄", "↺ 取消") if st["reg"][1] else "✓ 已登錄",
                                      state=st["reg"][0])
        self.btn_fixed.configure(text=self._t("☐ 取消已修改", "☐ 取消") if st["fixed"][1] else "☑ 已修改",
                                 state=st["fixed"][0])
        self.btn_attach.configure(text="↺ 不是附頁" if st["attach"][1] else self._t("↳ 設為附頁", "↳ 附頁"),
                                  state=st["attach"][0])
        self._layout_actions(has and n >= 1)
        self._update_review_panel()

    def _layout_actions(self, any_sel):
        """底部按鈕：沒選頁時整排藏起來；選了只排出現在能按的（排列順序固定）。"""
        if self._in_review:
            return
        shown_rows = 0
        for r, btns in self._act_rows:
            rbtns = self._act_right.get(r, ())
            on = [b for b in btns if str(b.cget("state")) == "normal"] if any_sel else []
            right = [b for b in rbtns if str(b.cget("state")) == "normal"] if any_sel else []
            if [b for b in btns if b.winfo_manager()] != on or [b for b in rbtns if b.winfo_manager()] != right:
                for b in (*btns, *rbtns):
                    b.pack_forget()
                for k, b in enumerate(on):
                    b.pack(side="left", padx=(4 if k else 0, 0))
                for k, b in enumerate(reversed(right)):  # 最後一個在最右邊
                    b.pack(side="right", padx=(4, 0))
            want = bool(on or right)
            if want and not r.winfo_manager():  # 第一排永遠在上面
                if r is self._act_r1:
                    r.pack(fill="x", **({"before": self._act_r2} if self._act_r2.winfo_manager() else {}))
                else:
                    r.pack(fill="x", pady=(4, 0))
            elif not want and r.winfo_manager():
                r.pack_forget()
            shown_rows += want
        if shown_rows and not self.act.winfo_manager():
            self.act.pack(side="bottom", fill="x", pady=(6, 0), before=self.fields_bar)
        elif not shown_rows and self.act.winfo_manager():
            self.act.pack_forget()

    # ---------- 進度事件
    def _poll(self):
        try:
            while True:
                self._handle(self.q.get_nowait())
        except queue.Empty:
            pass
        if self.t0 and self.thread and self.thread.is_alive():
            self._update_progress_label()
        self.after(100, self._poll)

    def _handle(self, ev):
        kind = ev[0]
        if kind == "print":
            self._print_event(*ev[1:])
        elif kind == "register":
            self._on_register_loaded(ev[1], ev[3])
        elif kind == "ledger":
            parts = []
            if ev[1] is not None:
                parts.append(f"殘值處理清冊 {ev[1]} 筆")
            parts.append(f"清冊 {ev[2]} 筆" if ev[2] is not None else "未提供清冊（入帳日期不比對）")
            self.lbl_prog.configure(text="、".join(parts))
            if len(ev) > 3 and ev[3]:
                self.after(10, lambda files=ev[3]: self._ledger_unreadable(files))
        elif kind == "file_pages":
            self.file_pages = ev[1]
        elif kind == "total":
            self.total = ev[1]
            self.cached_pages = ev[2]
            self.pbar.configure(maximum=max(1, ev[1]))
        elif kind == "page_start":
            _, idx, name, pno, img = ev
            self.raw_pages[idx] = (name, pno, img)
            if self._start_shown:  # 開始辨識：起步卡換成清單和預覽
                self._show_start_card(False)
            if self.multi_files and name != self._last_file:  # 檔案分隔列（不能選）
                self.tree.insert("", "end", iid=f"file:{idx}", values=("", "檔案", name, "", "", ""), tags=("filehdr",))
                self._row_order.append(f"file:{idx}")
            self._last_file = name
            self.tree.insert("", "end", iid=str(idx), values=("", f"第{pno}頁", "", "辨識中…", "", "　 … 辨識中"), tags=("running",))
            self._row_order.append(str(idx))
            self._apply_filter()
            if self.var_follow.get():
                self._show(idx)
                self._apply_filter()  # 正在辨識的這頁一定顯示
                if self._is_listed(str(idx)):
                    self.tree.see(str(idx))
        elif kind == "page_done":
            _, idx, row, det, *more = ev
            self.results[idx] = (row, det)
            self.raw_pages.pop(idx, None)
            self._refresh_row(idx)
            if not more or more[0]:  # 一頁拆成好幾件時，最後一件才算完成一頁
                self.done_pages += 1
            self.pbar.configure(value=self.done_pages)
            self._update_chips()
            if self.var_follow.get() or self.shown == idx:
                self._show(idx)
        elif kind == "done":
            _, ledger, unmatched, self_probs, register = ev
            filled = ""
            if ledger is not None:
                nos = core.ledger_doc_nos(ledger)
                if not self._batch()["no"] and len(nos) == 1:  # 單號還沒填：用殘值處理清冊上的
                    self.var_docno.set(nos[0])
                    self._batch_changed()
                    filled = f"；單號 {nos[0]} 已從殘值處理清冊填入「這批的資訊」"
                self_probs = list(self_probs) + core.ledger_doc_check(ledger, self._batch()["no"])
            self.final = (ledger, unmatched, self_probs, register)
            self._refresh_batch()  # 自動判斷的類別：比對完才知道
            self._refresh_ledger_tabs()
            self.lbl_prog.configure(text="產生 Excel 報表…")
            self.update_idletasks()
            out = self.write_report()
            reused = f"（{self.cached_pages} 頁沿用辨識）" if getattr(self, "cached_pages", 0) else ""
            failed = sum(1 for f in self._forms() if f.error)
            failed_txt = f"，{failed} 頁辨識失敗（已標成需確認，再執行一次會重試）" if failed else ""
            self.lbl_prog.configure(
                text=f"完成 {self.done_pages} 頁{reused}，{fmt_secs(time.time() - self.t0)}，已產生報表{failed_txt}{filled}")
            self._finish_buttons()
            self._update_chips()
            self._update_action_buttons()
        elif kind == "stopped":
            self.lbl_prog.configure(
                text=f"已停止（完成 {self.done_pages}/{self.total} 頁，未產生報表；辨識好的頁已保存，下次會接著做）")
            self.thread = None
            self._finish_buttons()
        elif kind == "error":
            self.thread = None
            self._finish_buttons()
            self.lbl_prog.configure(text="發生錯誤")
            messagebox.showerror("發生錯誤", ev[1][-2000:])

    def _update_progress_label(self):
        if not self.total or self.done_pages >= self.total:
            return
        el = time.time() - self.t0
        txt = f"第 {self.done_pages + 1} / {self.total} 頁　已用 {fmt_secs(el)}"
        if self.done_pages:
            txt += f"　預估剩餘 {fmt_secs(el / self.done_pages * (self.total - self.done_pages))}"
        self.lbl_prog.configure(text=txt)

    # ---------- 預覽
    def _on_select_page(self, _e=None):
        sel = self.tree.selection()
        if not sel:
            return
        hdr = [i for i in sel if not i.isdigit()]
        if hdr:  # 檔名分隔列不能選
            self.tree.selection_remove(*hdr)
            if len(hdr) == len(sel) and self.shown is not None and self.tree.exists(str(self.shown)):
                self.tree.selection_set(str(self.shown))
            return
        foc = self.tree.focus()
        idx = int(foc) if foc in sel else int(sel[-1])  # 多選時右邊顯示最後點的那一頁
        if idx != self.shown:
            latest = max(list(self.results) + list(self.raw_pages), default=idx)
            if self.thread and self.thread.is_alive() and idx != latest:
                self.var_follow.set(False)  # 使用者在看別頁，就不要自動跳走
            self._show(idx)
        else:
            self._update_action_buttons()

    def _on_select_field(self, _e=None):
        sel = self.tree_f.selection()
        self.sel_field = self.tree_f.item(sel[0], "values")[0] if sel else None
        self._update_action_buttons()
        self._update_crop()
        self._render_soon()
        from_canvas, self._field_from_canvas = self._field_from_canvas, False
        if self.sel_field and self.shown in self.results and not from_canvas:  # 把該欄位捲到畫面中間
            self._center_pending = False
            self._center_on_problem()

    def _show(self, idx, keep_fields=()):
        if self.shown != idx:
            self.sel_field = None
            self.canvas.yview_moveto(0)
            self.canvas.xview_moveto(0)
            self._center_pending = True  # 畫好後捲到有問題的欄位（不要停在文件頂端）
        self.shown = idx
        if idx is None:
            return
        if self._filtering():  # 換頁後，前一頁不符合篩選的就藏起來
            self._apply_filter()
        if self._is_listed(str(idx)) and str(idx) not in self.tree.selection():  # 多選時不要把選取清掉
            self.tree.selection_set(str(idx))
        self.tree_f.delete(*self.tree_f.get_children())
        if idx in self.results:
            (f, item, res, note), det = self._eff(idx)
            ledger_txt = f"　↔　殘值處理清冊第{item.page}頁" if item else ""
            self.lbl_page.configure(text=f"{f.file} {self._page_label(f.file, f.page, f.part)}　{sym(res)}{ledger_txt}", foreground=FG[res])
            self.after_idle(self._fit_head)
            self._set_note(("【已登錄】" if self.ov.is_registered(f) and res != EXCLUDED else "") + (note or ""))
            # 有問題的欄位排前面（不一致 → 需確認 → 已確認／已修改 → 一致），同一類維持原本順序
            for d in sorted(det, key=lambda d: FIELD_ORDER.get(d[5], 3)):
                fname, fv, lv, r, why = d[2:7]
                rv = d[7] if len(d) > 7 else None
                iid = self.tree_f.insert("", "end", tags=(r,), values=(
                    fname, fv, "—" if lv is None else lv, "—" if rv is None else rv, r, why))
                if fname in keep_fields:
                    self.tree_f.selection_add(iid)
            if not det:
                self.tree_f.insert("", "end", values=("（整頁）", "", "", "", res, note), tags=(res,))
            elif not keep_fields:  # 先選第一個有問題的欄位（沒有就第一個）：下面顯示放大的掃描圖和清冊對照
                kids = self.tree_f.get_children()
                first = next((i for i in kids if self.tree_f.item(i, "tags")[0] in (DIFF, CHECK)), kids[0] if kids else None)
                if first:
                    self.tree_f.selection_set(first)
                    self.sel_field = self.tree_f.item(first, "values")[0]
            if not self._fields_open:
                n = len(self.tree_f.get_children())
                self.btn_fields.configure(text=f"▸ 顯示全部欄位（{n}）")
        elif idx in self.raw_pages:
            self._set_note("")
            name, pno, _ = self.raw_pages[idx]
            self.lbl_page.configure(text=f"{name} {self._page_label(name, pno)}　辨識中…", foreground=ACCENT)
        self._page_spinner(idx in self.raw_pages)
        self._update_action_buttons()
        self._update_crop()
        self._render_soon()

    def _set_note(self, text):
        """預覽標題下的說明：固定一行（太長截斷，完整內容滑鼠停著看、或在欄位表「說明」欄）。
        這一行一直在，沒有說明時是空白，預覽圖才不會因為有沒有說明而上下跳。"""
        self._note_full = text
        w = self.lbl_note.winfo_width()
        if w < 50:
            w = max(300, self.vp.winfo_width() - 20)
        self.lbl_note.configure(text=self._clip(text, self.lbl_note.cget("font") or ttk.Style().lookup("Sub.TLabel", "font") or "TkDefaultFont", w - 12) if text else " ")

    def _fit_head(self):
        """預覽標題列：頁名太長時先收起圖例，不讓圖例被擠爛、文字疊在一起。"""
        head = getattr(self, "_head", None)
        if head is None:
            return
        used = sum(w.winfo_reqwidth() + 12 for w in head.pack_slaves() if w is not self.legend)
        fits = used + self.legend.winfo_reqwidth() + 40 <= head.winfo_width()
        on = self._legend_want and fits
        if on and not self.legend.winfo_manager():
            self.legend.pack(side="right", padx=(0, 10), after=self.lbl_zoom)
        elif not on and self.legend.winfo_manager():
            self.legend.pack_forget()

    def _on_note_resize(self, e):
        if abs(e.width - self._note_w) > 8:
            self._note_w = e.width
            self.after_idle(lambda: self._set_note(self._note_full))

    def _schedule_render(self):
        if self._resize_job:
            self.after_cancel(self._resize_job)
        self._resize_job = self.after(80, self._render)

    def _on_canvas_resize(self, e):
        """預覽區變寬變窄才要重畫（下面按鈕出現、消失只改高度，不用重畫）。"""
        if e.width != self._canvas_w:
            self._canvas_w = e.width
            self._schedule_render()

    BASE_CACHE_MAX = 12  # 快取幾頁縮好的底圖（一頁約 5 MB）

    def _base_image(self, key, img, cw):
        """縮放好的頁面底圖（RGBA）。有快取就直接用；放大用 BILINEAR（快），縮小用 LANCZOS（清楚）。"""
        k = (key, id(img), cw)
        with self._base_lock:
            hit = self._base_cache.get(k)
            if hit is not None and hit[0] is img:  # 存著原圖：id 被別的圖重用時不會拿錯
                self._base_cache.move_to_end(k)
                return hit[1]
        z = cw / img.shape[1]
        im = Image.fromarray(img).resize((cw, max(1, int(img.shape[0] * z))), Image.BILINEAR if z > 1 else Image.LANCZOS)
        im = im.convert("RGBA")
        with self._base_lock:
            self._base_cache[k] = (img, im)
            while len(self._base_cache) > self.BASE_CACHE_MAX:
                self._base_cache.popitem(last=False)
        return im

    def _prefetch(self):
        """背景先把接下來可能看的頁（前後一頁、下一筆待處理）縮好，換頁時不用等。"""
        self._prefetch_job = None
        if self.shown not in self.results:
            return
        cw = self._display_width(self.results[self.shown][0][0].preview)
        if not cw:
            return
        listed = [int(i) for i in self.tree.get_children() if i.isdigit()]
        want = []
        if self.shown in listed:
            k = listed.index(self.shown)
            want += listed[k + 1:k + 2] + listed[max(0, k - 1):k]
        nxt = next((i for i in sorted(self.results) if i > self.shown and self._row_status(i) in (DIFF, CHECK)), None)
        if nxt is not None:
            want.append(nxt)
        jobs = [(i, self.results[i][0][0].preview) for i in dict.fromkeys(want) if i in self.results]
        jobs = [(i, img) for i, img in jobs if img is not None]
        if jobs:
            threading.Thread(target=lambda: [self._base_image(i, img, cw) for i, img in jobs], daemon=True).start()

    def _display_width(self, img):
        if img is None:
            return 0
        fit = max(200, self.canvas.winfo_width() - 4)
        return int(min(fit * self._uzoom, MAX_PREVIEW_PX))

    def _show_placeholder(self, text=None):
        self.canvas.delete("all")
        self._img_item = None
        self.canvas.create_text(20, 20, anchor="nw", fill=TEXT2, font=(UI_FONT, 12), text=text or
                                "按上方的「開始檢查」或「開始比對」後，這裡會顯示正在辨識的頁面，\n並用顏色標出讀到的欄位與比對結果。")
        self._img_h = 0

    def _render_soon(self):
        """等這一輪事件處理完再畫一次（換頁接著自動選欄位時，只畫一次）。"""
        if getattr(self, "_render_idle", None) is None:
            self._render_idle = self.after_idle(self._render)

    def _render(self):
        if getattr(self, "_render_idle", None) is not None:
            self.after_cancel(self._render_idle)
        self._render_idle = None
        self._resize_job = None
        idx = self.shown
        if idx is None:
            return self._show_placeholder()
        boxes, scale, field_res, running, page_res, item = {}, 1.0, {}, False, OK, None
        if idx in self.results:
            (f, item, page_res, _n), det = self._eff(idx)
            img, boxes, scale = f.preview, f.boxes, f.scale
            field_res = {d[2]: d[5] for d in det}
        elif idx in self.raw_pages:
            img = self.raw_pages[idx][2]
            running = True
        else:
            return
        if img is None:  # 辨識失敗、連影像都轉不出來
            self._show_placeholder("這一頁沒有預覽圖（掃描檔可能有問題），請看下方的說明。")
            return
        cw = self._display_width(img)
        self._zoom = z = cw / img.shape[1]
        base = self._base_image(idx, img, cw)
        over = Image.new("RGBA", base.size, (0, 0, 0, 0))
        d = ImageDraw.Draw(over)
        # 框和字直接畫在顯示大小上（不用每次縮放整張圖）
        k = scale * z
        px = lambda v: max(1, round(v * z))
        font_tag, font_banner = _font(max(9, round(20 * z))), _font(max(12, round(40 * z)))
        if page_res in SKIPPED:  # 已抽除／無法登錄：整頁變淡、蓋上字樣，不畫欄位框
            boxes = {}
            banner = {EXCLUDED: ("已抽除（不列入比對）", (120, 120, 120, 220)),
                      REDUCED: ("清冊：已減損（不用登錄系統）", (44, 102, 112, 220)),
                      ATTACH: ("附頁（不列入比對）", (107, 99, 85, 220))}.get(
                page_res, ("系統無法登錄（不列入比對）", (91, 74, 138, 220)))
            d.rectangle([0, 0, *base.size], fill=(255, 255, 255, 150))
            d.rectangle([0, 0, base.size[0], px(70)], fill=banner[1])
            d.text((px(20), px(12)), banner[0], fill=(255, 255, 255, 255), font=font_banner)
        for fname in self._box_order(boxes, field_res):  # 處理過的先畫（在下面），還沒處理的後畫（在上面）
            lab, val = boxes[fname]
            if fname not in field_res:
                # 沒有比對對象的欄位（殘值處理清冊、清冊都找不到）：用灰色框只標出讀到的位置
                rgb, tag = (120, 120, 120), fname
            else:
                r = field_res.get(fname, page_res)
                rgb, tag = BOX_RGB[r], f"{fname}　{r}"
            sel = fname == self.sel_field
            lx, ly, lw, lh = (v * k for v in lab)
            d.rectangle([lx, ly, lx + lw, ly + lh], outline=(240, 150, 40, 220), width=px(2))
            x, y, w, h = (v * k for v in val)
            d.rectangle([x, y, x + w, y + h], fill=rgb + (110 if sel else 70,), outline=rgb + (255,), width=px(6 if sel else 3))
            tw = d.textlength(tag, font=font_tag)
            d.rectangle([x, y - px(26), x + tw + px(10), y], fill=rgb + (235,))
            d.text((x + px(5), y - px(25)), tag, fill=(255, 255, 255, 255), font=font_tag)
        if running:
            d.rectangle([0, 0, base.size[0], px(70)], fill=(47, 111, 214, 200))
            d.text((px(20), px(12)), "辨識中…", fill=(255, 255, 255, 255), font=font_banner)
        out = Image.alpha_composite(base, over)
        # 同樣大小就沿用同一張 PhotoImage、同一個畫布物件（比每次建新的快）
        if self._photo is not None and self._img_item is not None and \
                (self._photo.width(), self._photo.height()) == out.size:
            self._photo.paste(out)
        else:
            self._photo = ImageTk.PhotoImage(out)
            self.canvas.delete("all")
            self._img_item = self.canvas.create_image(0, 0, anchor="nw", image=self._photo)
        self._img_w, self._img_h = out.size
        self.canvas.configure(scrollregion=(0, 0, out.size[0], out.size[1]))
        zoomed = self._uzoom != 1.0
        if zoomed and not self.hsb.winfo_manager():
            self.hsb.pack(side="bottom", fill="x", before=self.canvas)
        elif not zoomed and self.hsb.winfo_manager():
            self.hsb.pack_forget()
        self.lbl_zoom.configure(text=f"縮放 {round(self._uzoom * 100)}%" if zoomed else self._t("右鍵／拖移可快速標記", "說明"))
        if self._center_pending and idx in self.results:
            self._center_pending = False
            self._center_on_problem()
        self._draw_gesture()  # 拖移中重畫了預覽：提示也要畫回去
        if idx in self.results and self._prefetch_job is None:
            self._prefetch_job = self.after(150, self._prefetch)

    # ---------- 預覽縮放、點選欄位
    def _on_zoom_wheel(self, e):
        """Ctrl+滾輪：以滑鼠位置為中心放大縮小。"""
        if not self._img_w:
            return
        old = self._uzoom
        new = min(MAX_ZOOM, max(MIN_ZOOM, old * (1.25 if e.delta > 0 else 0.8)))
        if abs(new - 1.0) < 0.05:  # 回到符合寬度時對齊 100%
            new = 1.0
        if new == old:
            return
        # 滑鼠所在的點在整張圖上的相對位置，縮放後放回滑鼠底下
        fx = self.canvas.canvasx(e.x) / self._img_w
        fy = self.canvas.canvasy(e.y) / self._img_h
        self._uzoom = new
        self._render()
        if self._img_w and self._img_h:
            self.canvas.xview_moveto(max(0.0, fx - e.x / self._img_w))
            self.canvas.yview_moveto(max(0.0, fy - e.y / self._img_h))

    def reset_zoom(self):
        if self._uzoom != 1.0:
            self._uzoom = 1.0
            self.canvas.xview_moveto(0)
            self._render()

    # ---------- 預覽圖：點選、右鍵選單、拖移快速操作
    @staticmethod
    def _box_order(boxes, field_res):
        """欄位框由下到上的順序：處理過的（已確認、已修改）最下面，沒問題的中間，還沒處理的（不一致、需確認）最上面。
        辨識錯誤時框會重疊：處理完的那格退到後面，被蓋住的就露出來、點得到。同一層照原本的順序（sorted 是穩定排序）。"""
        rank = {CONFIRMED: 0, FIXED: 0, DIFF: 2, CHECK: 2}
        return sorted(boxes, key=lambda n: rank.get(field_res.get(n), 1))

    def _field_at(self, e):
        """滑鼠底下是哪個欄位（值格或標題格）；框重疊時取畫在最上面的。沒有就回傳 None。"""
        if self.shown not in self.results or not self._zoom:
            return None
        (f, *_), det = self._eff(self.shown)
        order = self._box_order(f.boxes, {d[2]: d[5] for d in det})[::-1]  # 由上到下
        k = self._zoom * (f.scale or 1.0)
        x, y = self.canvas.canvasx(e.x) / k, self.canvas.canvasy(e.y) / k
        for part in (1, 0):  # 先找值格，再找標題格（值格是主要的框）
            for fname in order:
                bx, by, bw, bh = f.boxes[fname][part]
                if bx <= x <= bx + bw and by <= y <= by + bh:
                    return fname
        return None

    def _select_field(self, fname):
        for iid in self.tree_f.get_children():
            if self.tree_f.item(iid, "values")[0] == fname:
                self._field_from_canvas = True
                self.tree_f.selection_set(iid)
                self.tree_f.see(iid)
                return True
        return False

    def _on_canvas_click(self, e):
        """在預覽圖上點欄位框：在下方欄位表選取該欄位（並顯示放大的掃描圖）。"""
        hit = self._field_at(e)
        if hit:
            self._select_field(hit)

    def _on_canvas_press(self, e):
        self.canvas.focus_set()
        self._drag = None
        if self.shown not in self.results:
            return
        self._drag = dict(x=e.x, y=e.y, field=self._field_at(e), dir=None)
        self._on_canvas_click(e)

    def _drag_dir(self, e, d=None):
        d = d or self._drag
        dx, dy = e.x - d["x"], e.y - d["y"]
        if max(abs(dx), abs(dy)) < GESTURE_MIN:
            return None
        if abs(dx) > abs(dy):
            return "right" if dx > 0 else "left"
        return "down" if dy > 0 else "up"

    def _on_canvas_drag(self, e):
        d = getattr(self, "_drag", None)
        if not d or max(abs(e.x - d["x"]), abs(e.y - d["y"])) < 8:
            return
        d["dir"] = self._drag_dir(e)
        d["ex"], d["ey"] = e.x, e.y
        self._draw_gesture()

    def _draw_gesture(self):
        """拖移時畫出四個方向各是什麼動作（目前方向的那個變藍色）。四個選項排成一組（通常是十字），
        整組放在按下的欄位旁邊、預覽看得到的範圍內：不會被邊框切到，也不會蓋住欄位或彼此重疊。"""
        c = self.canvas
        c.delete("gesture")
        d = getattr(self, "_drag", None)
        if not d or "ex" not in d:
            return
        ox, oy = c.canvasx(d["x"]), c.canvasy(d["y"])
        c.create_line(ox, oy, c.canvasx(d["ex"]), c.canvasy(d["ey"]), fill=ACCENT, width=3, tags="gesture")
        c.create_oval(ox - 6, oy - 6, ox + 6, oy + 6, fill=ACCENT, outline="", tags="gesture")
        arrow = {"up": "↑", "down": "↓", "left": "←", "right": "→"}
        acts = {k: f"{arrow[k]} {GESTURE_ACTIONS[self.gestures.get(k, 'none')]}" for k in ("up", "left", "right", "down")
                if self.gestures.get(k, "none") != "none"}
        if acts:
            bold = tk.font.Font(family=UI_FONT, size=11, weight="bold")  # 用粗體量：變藍色時大小不變
            w = max(bold.measure(t) for t in acts.values()) + 20
            h = bold.metrics("linespace") + 8
            vx, vy, vw, vh = c.canvasx(0), c.canvasy(0), c.winfo_width(), c.winfo_height()
            lays = gesture_layouts(list(acts), w, h)
            n, x0, y0 = place_beside(self._gesture_avoid(d, ox, oy), (ox, oy), [(cw, ch) for _c, cw, ch in lays],
                                     (vx + 8, vy + 8, vx + vw - 8, vy + vh - 8))
            cells, cw, ch = lays[n]
            c.create_rectangle(x0 - 6, y0 - 6, x0 + cw + 6, y0 + ch + 6, fill=BG_APP, outline=LINE, tags=("gesture", "gesture_card"))
            for k, (x, y) in cells.items():
                on = k == d["dir"]
                c.create_rectangle(x0 + x, y0 + y, x0 + x + w, y0 + y + h, fill=ACCENT if on else SURFACE,
                                   outline=ACCENT if on else LINE, tags=("gesture", "gesture_box"))
                c.create_text(x0 + x + w / 2, y0 + y + h / 2, text=acts[k], tags=("gesture", "gesture_text"),
                              fill="#ffffff" if on else TEXT, font=(UI_FONT, 11, "bold" if on else "normal"))

    def _gesture_avoid(self, d, ox, oy):
        """拖移選項不要蓋到的範圍（畫布座標）：按下的欄位（標題和值）；沒按在欄位上就是按下的位置四周。"""
        x0, y0, x1, y1 = ox - 24, oy - 24, ox + 24, oy + 24
        f = self.results[self.shown][0][0] if self.shown in self.results else None
        if f is not None and self._zoom and d["field"] in f.boxes:
            k = self._zoom * (f.scale or 1.0)
            for bx, by, bw, bh in f.boxes[d["field"]]:
                x0, y0, x1, y1 = min(x0, bx * k), min(y0, by * k), max(x1, (bx + bw) * k), max(y1, (by + bh) * k)
        return x0, y0, x1, y1

    def _on_canvas_release(self, e):
        d, self._drag = getattr(self, "_drag", None), None
        self.canvas.delete("gesture")
        if not d or not d.get("dir"):
            return
        direction = self._drag_dir(e, d)
        act = self.gestures.get(direction, "none") if direction else "none"
        if act == "none":
            return
        arrow = {"up": "↑", "down": "↓", "left": "←", "right": "→"}[direction]
        self.lbl_prog.configure(text=f"拖移 {arrow}：{GESTURE_ACTIONS[act]}" + (f"（{d['field']}）" if d["field"] else ""))
        if act == "fixed" and d["field"]:  # 拖在欄位框上：只算這一格
            act = "field_fixed"
        self._do_action(act, d["field"])

    def _canvas_menu_items(self, field):
        """預覽圖右鍵選單的項目：(文字, 動作, 可不可以按)；None 是分隔線。"""
        if self.shown not in self.results:
            return []
        (f, _item, res, _note), det = self._eff(self.shown)
        raw = self.results[self.shown][0][2]
        idle = self.final is not None and not self._running()
        fres = next((d[5] for d in det if d[2] == field), None) if field else None
        marked = res not in SKIPPED and (self.ov.has_page(self.results[self.shown][0]) or
                                         any(self.ov.has_field(d) for d in self.results[self.shown][1]) or
                                         self.ov.has_fixed_fields(f))
        ffixed = bool(field) and any(self.ov.has_fixed_field(d) for d in det if d[2] == field)
        items = []
        if field:
            items.append((f"欄位：{field}" + (f"（{fres}）" if fres else ""), None, False))
        items += [
            ("✔ 欄位無異常", "field_ok", bool(field) and fres in (DIFF, CHECK)),
            ("✔ 整頁無異常", "page_ok", raw not in (OK, *SKIPPED) and res in (DIFF, CHECK)),
            ("↶ 取消標記", "unmark", marked),
            None,
            ("☐ 取消這一欄已修改" if ffixed else "☑ 這一欄已修改", "field_fixed",
             bool(field) and (ffixed or fres in (DIFF, CHECK))),
            ("☐ 取消已修改" if res == FIXED else "☑ 整頁已修改", "fixed", core.can_fix(self._eff(self.shown)[0])),
            (f"✎ {self._correct_text(f)}…", "correct", idle and res != EXCLUDED),
            ("↺ 取消無法登錄" if res == NOTREG else "✖ 無法登錄", "notreg", idle and res != EXCLUDED),
            ("↺ 不是附頁" if res == ATTACH else "↳ 設為附頁", "attach", idle and res != EXCLUDED),
            ("↺ 恢復此頁" if res == EXCLUDED else "⊘ 抽除此頁", "exclude", idle),
            None,
        ]
        arrow = {"up": "↑", "down": "↓", "left": "←", "right": "→"}
        tip = "　".join(f"{arrow[k]}{GESTURE_ACTIONS[v]}" for k, v in self.gestures.items() if v != "none")
        if tip:
            items.append((f"拖移：{tip}", None, False))
        items.append(("快捷鍵與拖移設定…", "settings", True))
        return items

    def _on_canvas_menu(self, e):
        field = self._field_at(e)
        if field:
            self._select_field(field)
        items = self._canvas_menu_items(field)
        if not items:
            return
        m = tk.Menu(self, tearoff=False)
        for it in items:
            if it is None:
                m.add_separator()
                continue
            text, act, ok = it
            m.add_command(label=text, state="normal" if ok else "disabled",
                          command=(lambda a=act: self._do_action(a, field)) if act else None)
        self._popup(m, e)

    # ---------- 快捷鍵、拖移的動作
    def _do_action(self, act, field=None):
        """快捷鍵、拖移、右鍵選單共用。審核模式下，處理完會自動跳下一筆。"""
        rv = self._in_review
        if not rv and act in ("fixed", "page_ok", "unmark", "correct", "notreg", "exclude", "attach") \
                and self.shown in self.results and self.tree.exists(str(self.shown)) \
                and self.tree.selection() != (str(self.shown),):
            self.tree.selection_set(str(self.shown))  # 快捷鍵、拖移、預覽右鍵只改畫面上這一頁（多選的頁用下方按鈕）
            self.tree.focus(str(self.shown))
            self.update_idletasks()
        if act == "prev":
            self.goto_problem(-1)
        elif act == "next":
            self.goto_pending(1)
        elif act == "fixed":
            self.rv_fixed() if rv else self.toggle_fixed()
        elif act == "page_ok":
            self.rv_ok() if rv else self.mark_page(True)
        elif act == "field_fixed":
            if field and self._select_field(field):
                d = next((d for d in self._eff(self.shown)[1] if d[2] == field), None)
                if d is not None and self.ov.has_fixed_field(d):
                    self.fix_fields({field}, False)
                elif d is not None and d[5] in (DIFF, CHECK):
                    self.fix_fields({field})
                if rv and not self._rv_pending_now():
                    self._rv_next()
        elif act == "field_ok":
            if field and self._select_field(field):
                self.mark_fields(True)
                if rv and not self._rv_pending_now():
                    self._rv_next()
        elif act == "unmark":
            self.unmark()
        elif act == "correct":
            self.correct_key()
        elif act == "notreg":
            self.rv_notreg() if rv else self.toggle_notreg()
        elif act == "exclude":
            self.toggle_exclude()
        elif act == "attach":
            self.toggle_attach()
        elif act == "settings":
            self.open_keys_dialog()

    def _on_key(self, e):
        """自訂快捷鍵（單一按鍵，不分大小寫）。搜尋框裡、按著 Ctrl／Alt 時不算。"""
        if isinstance(e.widget, (tk.Entry, ttk.Entry, ttk.Combobox)) or e.state & (0x4 | 0x20000):
            return None
        if str(e.widget.winfo_toplevel()) != str(self):
            return None
        k = (e.keysym or "").lower()
        for act, key in self.keys.items():
            if key and k == key:
                if not self._key_repeat(e):
                    self._do_action(act)
                return "break"
        return None

    def _key(self, act):
        """顯示用的按鍵名稱（例如「A」）；沒設定就是空字串。"""
        k = self.keys.get(act, "")
        return k.upper() if len(k) == 1 else k

    def _keys_hint(self, *parts):
        """按鈕上的快捷鍵說明，例如「（Enter／A）」。"""
        ps = [p for p in parts if p]
        return f"（{'／'.join(ps)}）" if ps else ""

    def open_keys_dialog(self):
        dlg = self._dialog("快捷鍵與拖移設定")
        dlg.resizable(False, False)
        frm = ttk.Frame(dlg, padding=18)
        frm.pack()
        ttk.Label(frm, text="快捷鍵", font=(UI_FONT, 12, "bold")).grid(row=0, column=0, columnspan=3, sticky="w")
        ttk.Label(frm, text="點按鍵再按想要的鍵（字母、數字或 F1～F12）；Backspace 清除。搜尋框裡打字不會觸發。",
                  style="Sub.TLabel").grid(row=1, column=0, columnspan=3, sticky="w", pady=(2, 8))
        keys = dict(self.keys)
        btns = {}

        def show():
            for a, b in btns.items():
                k = keys.get(a, "")
                b.configure(text=(k.upper() if len(k) == 1 else k) or "（無）")

        def record(act):
            btns[act].configure(text="請按鍵…")

            def got(e):
                dlg.unbind("<KeyPress>")
                k = (e.keysym or "").lower()
                if k == "backspace":
                    keys[act] = ""
                elif k == "escape":
                    pass
                elif (len(k) == 1 and k.isalnum()) or (k.startswith("f") and k[1:].isdigit()):
                    for other, v in keys.items():  # 同一個鍵只能給一個動作
                        if v == k and other != act:
                            keys[other] = ""
                    keys[act] = k
                show()
                return "break"
            dlg.bind("<KeyPress>", got)

        r = 2
        for act, (name, _d) in ACTIONS.items():
            ttk.Label(frm, text=name).grid(row=r, column=0, sticky="w", pady=2)
            b = ttk.Button(frm, width=10, takefocus=0, command=lambda a=act: record(a))
            b.grid(row=r, column=1, sticky="w", padx=(12, 0), pady=2)
            btns[act] = b
            r += 1
        ttk.Label(frm, text="審核模式另外固定：Enter 已修改、Space 整頁無異常、Tab 下一筆、Esc 回到全部頁面；F3／Shift+F3 也能跳待處理。",
                  style="Sub.TLabel", wraplength=460, justify="left").grid(row=r, column=0, columnspan=3, sticky="w", pady=(6, 14))
        r += 1
        ttk.Label(frm, text="在預覽圖上按住滑鼠拖移", font=(UI_FONT, 12, "bold")).grid(row=r, column=0, columnspan=3, sticky="w")
        r += 1
        ttk.Label(frm, text="在欄位上按住往某個方向拖一段再放開，就做那個動作（拖的時候畫面會顯示四個方向）。",
                  style="Sub.TLabel").grid(row=r, column=0, columnspan=3, sticky="w", pady=(2, 8))
        r += 1
        names = list(GESTURE_ACTIONS.values())
        rev = {v: k for k, v in GESTURE_ACTIONS.items()}
        gvars = {}
        for d, label in (("up", "往上 ↑"), ("down", "往下 ↓"), ("left", "往左 ←"), ("right", "往右 →")):
            ttk.Label(frm, text=label).grid(row=r, column=0, sticky="w", pady=2)
            v = tk.StringVar(value=GESTURE_ACTIONS[self.gestures.get(d, "none")])
            ttk.Combobox(frm, textvariable=v, values=names, state="readonly", width=22).grid(
                row=r, column=1, columnspan=2, sticky="w", padx=(12, 0), pady=2)
            gvars[d] = v
            r += 1

        def reset():
            keys.clear()
            keys.update({a: d for a, (_n, d) in ACTIONS.items()})
            for d, v in gvars.items():
                v.set(GESTURE_ACTIONS[GESTURE_DEFAULT[d]])
            show()

        def ok():
            self.keys = keys
            self.gestures = {d: rev.get(v.get(), "none") for d, v in gvars.items()}
            self._save_layout()
            self._refresh_key_labels()
            dlg.destroy()

        b = ttk.Frame(frm)
        b.grid(row=r, column=0, columnspan=3, sticky="ew", pady=(16, 0))
        ttk.Button(b, text="還原預設", command=reset, takefocus=0).pack(side="left")
        ttk.Button(b, text="確定", style="Accent.TButton", command=ok, takefocus=0).pack(side="right")
        ttk.Button(b, text="取消", command=dlg.destroy, takefocus=0).pack(side="right", padx=6)
        show()
        self._keys_dlg = dlg
        dlg.key_btns = btns  # 測試用
        return dlg

    def _refresh_key_labels(self):
        """快捷鍵改了：更新按鈕上的說明。"""
        self._update_review_panel()

    def goto_problem(self, step=-1):
        """上一筆（或下一筆）待處理，包含剛剛處理過、已經不是待處理的頁（方便回去改）。"""
        probs = sorted(self._problem_pages | {i for i in self.results if self._row_status(i) in (DIFF, CHECK)})
        probs = [i for i in probs if i in self.results]
        if not probs:
            self.lbl_prog.configure(text="沒有待處理的頁")
            return
        cur = self.shown if self.shown is not None else (-1 if step > 0 else 1 << 30)
        nxt = [i for i in probs if i > cur] if step > 0 else [i for i in reversed(probs) if i < cur]
        target = nxt[0] if nxt else (probs[0] if step > 0 else probs[-1])
        if not self._is_listed(str(target)) and self._filtering():
            self.clear_filter()
        self._jump(target)
        st = self._row_status(target)
        self.lbl_prog.configure(text=f"第 {probs.index(target) + 1} / {len(probs)} 筆有問題的頁（{st}）")

    # ---------- 視窗大小改變：調整版面
    def _on_resize(self, e):
        if e.widget is not self:
            return
        if self._adapt_job:
            self.after_cancel(self._adapt_job)
        self._adapt_job = self.after(120, self._adapt)

    def _fit_top(self):
        """最上面一列（程式名稱、步驟條、右上的按鈕）放不下時：先收起程式名稱（視窗標題就有），
        再把右上的按鈕改短名稱。用實際量到的寬度判斷（螢幕縮放 150% 時字比較大，只看視窗寬度不準）。"""
        inner = self.btn_folders.master
        w = inner.winfo_width()
        if w < 200:
            return
        wide = bool(self._size and self._size[2])
        for show_app, labels, new in ((wide, "產生標籤…", "比對新文件"),
                                      (False, "產生標籤…", "比對新文件"),
                                      (False, "標籤…", "新文件")):
            if self.btn_labels.cget("text") != labels:
                self.btn_labels.configure(text=labels)
            if self.btn_new.cget("text") != new:
                self.btn_new.configure(text=new)
            if show_app and not self.lbl_app.winfo_manager():
                self.lbl_app.pack(side="left", padx=(0, 28), before=self.step_bar)
            elif not show_app and self.lbl_app.winfo_manager():
                self.lbl_app.pack_forget()
            inner.update_idletasks()
            if inner.winfo_reqwidth() <= w:
                break

    def _adapt(self):
        """依視窗大小調整：窄的時候收起次要文字、按鈕用短名稱；矮的時候步驟面板只留標題和按鈕。"""
        self._adapt_job = None
        w, h = self.winfo_width(), self.winfo_height()
        if w < 200:
            return
        if self.folder_grid.winfo_manager():
            h -= self.folder_grid.winfo_reqheight()
        size = ("xs" if w < 1060 else "s" if w < 1280 else "m", h < 800, w >= 1500, w >= 1400)
        if size == self._size:
            self._fit_top()
            return
        self._size = size
        narrow, short, wide, roomy = size
        show = lambda wd, on, **kw: (wd.pack(**kw) if on and not wd.winfo_manager() else
                                     wd.pack_forget() if not on and wd.winfo_manager() else None)
        # 五個步驟：夠寬才顯示程式名稱，步驟之間的線依寬度縮短
        show(self.lbl_app, wide, side="left", padx=(0, 28), before=self.step_bar)
        brief = {"第一輪檢查": "第一輪", "第二輪比對": "第二輪", "下載殘值處理清冊": "下載清冊"}
        for s, (title, _short, _desc) in zip(self.steps, STEPS):
            show(s["sub"], narrow == "m", anchor="w")
            s["title"].configure(text=title if narrow == "m" else brief.get(title, title))  # 窄的時候讓位給右邊的按鈕
        for c in self.step_lines:
            c.configure(width=32 if wide else 16 if roomy else 8)
            c.pack_configure(padx=10 if roomy else 5 if narrow == "m" else 2)
        for p in self.panels:
            p["frame"].configure(pady=8 if short else 12)
        st = ttk.Style(self)  # 矮的時候大按鈕變矮一點，審核面板的欄位區才有空間
        # 圖片按鈕的內距在柔和主題裡；這裡只在不矮的時候多加一點高度
        st.configure("Big.TButton", padding=(0, 0 if short else 3))
        st.configure("BigAccent.TButton", padding=(0, 0 if short else 3))
        show(self.lbl_round, narrow == "m", side="left", padx=(0, 8), before=self.chips[OK])
        self._compact = narrow != "m"
        st.configure("Act.TButton", padding=(-4, 0) if narrow == "xs" else 0)
        self.lbl_r1.configure(width=13 if narrow == "m" else 9, text=self._t("程式判斷錯了：", "判斷錯了："))
        self.lbl_r2.configure(width=13 if narrow == "m" else 9)
        self._legend_want = narrow == "m"
        self._fit_head()
        widths = {"page": 80, "key": 230, "resx": 150} if narrow == "m" else {"page": 64, "key": 170, "resx": 120}
        for cid, wd in widths.items():
            self.tree.column(cid, width=wd)
        self._render()
        self._update_action_buttons()
        self._fit_top()
        if self._in_review:
            self._size_review_panel()

    def _review_width(self):
        return int(min(460, max(340, self.winfo_width() * 0.3)))

    def _size_review_panel(self):
        rw = self._review_width()
        for lb in (self.lbl_rv_where,):
            lb.configure(wraplength=rw - 60)
        self.after_idle(lambda: self.pw.sash_place(0, max(380, self.pw.winfo_width() - rw - 10), 0))

    def _t(self, full, brief):
        return brief if self._compact else full

    def _center_on_problem(self):
        """換頁後自動捲到要看的地方：第一個有問題的欄位；都沒問題就捲到表格中間（不要停在文件頂端）。"""
        idx = self.shown
        if idx not in self.results or not self._img_h:
            return
        (f, _i, _r, _n), det = self._eff(idx)
        boxes = f.boxes
        if not boxes:
            return
        target = self.sel_field if self.sel_field in boxes else next(
            (d[2] for d in sorted(det, key=lambda d: FIELD_ORDER.get(d[5], 3)) if d[5] in (DIFF, CHECK) and d[2] in boxes), None)
        if target:
            (lx, ly, lw, lh), (x, y, w, h) = boxes[target]
            x1, y1, x2, y2 = min(lx, x), min(ly, y), max(lx + lw, x + w), max(ly + lh, y + h)
        else:  # 整個表格的範圍
            pts = [b for pair in boxes.values() for b in pair]
            x1, y1 = min(b[0] for b in pts), min(b[1] for b in pts)
            x2, y2 = max(b[0] + b[2] for b in pts), max(b[1] + b[3] for b in pts)
        k = f.scale * self._zoom
        ch, cw = self.canvas.winfo_height(), self.canvas.winfo_width()
        cy, cx = (y1 + y2) / 2 * k, (x1 + x2) / 2 * k
        self.canvas.yview_moveto(max(0.0, (cy - ch / 2) / self._img_h))
        if self._img_w > cw:
            self.canvas.xview_moveto(max(0.0, (cx - cw / 2) / self._img_w))

    # ---------- 細項欄位表（預設收合）
    def toggle_fields(self):
        self._fields_open = not self._fields_open
        self._apply_fields_open()

    def _apply_fields_open(self):
        tv, sb = self.tree_f, self.tree_f.scrollbar
        n = len(tv.get_children())
        if self._fields_open:
            if not tv.winfo_manager():
                sb.pack(side="right", fill="y")
                tv.pack(fill="both", expand=True)
            self.btn_fields.configure(text="▾ 收合欄位表")
            self.after_idle(self._place_open_sash)
        else:
            if tv.winfo_manager():
                tv.pack_forget()
                sb.pack_forget()
            self.btn_fields.configure(text=f"▸ 顯示全部欄位（{n}）" if n else "▸ 顯示全部欄位")
            if self._crop_level:  # 欄位表收起來：原圖對照恢復原樣
                self._set_crop_level(0)
                self.after_idle(self._update_crop)
            self._fit_details_soon()

    def _crop_h(self):
        """原圖區該用的高度（小螢幕或空間不夠時矮一點）。"""
        return CROP_SMALL_H if self.vp.winfo_height() <= 560 or self._crop_level >= 1 else CROP_MAX_H

    def _set_crop_level(self, level):
        self._crop_level = level
        if level >= 2:
            if self.crop_box.winfo_manager():
                self.crop_box.pack_forget()
            return
        if int(self.crop_hold.cget("height")) != self._crop_h():
            self.crop_hold.configure(height=self._crop_h())
        if not self.crop_box.winfo_manager() and self.shown is not None:
            self.crop_box.pack(side="top", fill="x", pady=(4, 2), before=self.fields_bar)

    def _act_reserve(self):
        """下面按鈕列會隨頁面多一列少一列：收起來的那幾列先把空間留好（審核模式不顯示這些按鈕）。"""
        if self._in_review:
            return 0
        row_h = max([self.btn_mark_field.winfo_reqheight() + 4]
                    + [r.winfo_reqheight() + 4 for r, _ in self._act_rows if r.winfo_manager()])
        return sum(row_h for r, _ in self._act_rows if not r.winfo_manager())

    def _table_need(self):
        """欄位表至少要的高度：標題列＋TABLE_MIN_ROWS 列（固定留這麼多，換頁時分隔線才不會跳）。"""
        tv = self.tree_f
        rh = int(ttk.Style().lookup("Treeview", "rowheight") or 30)
        kids = tv.get_children()
        bb = tv.bbox(kids[0]) if kids and tv.winfo_ismapped() else None
        if bb and 0 < bb[1] < 3 * rh and not tv.yview()[0]:  # 第一列的位置＝標題列的高度（量得到最準）
            head = bb[1]
        else:  # 量不到：用標題字型估（螢幕縮放 150% 時標題列比資料列高）
            f = tk.font.Font(root=self, font=ttk.Style().lookup("Treeview.Heading", "font") or (UI_FONT, 9, "bold"))
            head = f.metrics("linespace") + 14
        return head + rh * TABLE_MIN_ROWS + 6

    def _fit_open_table(self, sash=None):
        """欄位表展開時，讓欄位表至少看得到 TABLE_MIN_ROWS 列。空間不夠就依序：
        分隔線往上（預覽圖最矮 PREVIEW_MIN_H）→ 原圖區改矮 → 先收起原圖對照（欄位表本身就有各欄位的值）。
        sash：想要的分隔線位置（展開時用上次的比例；其他時候用目前位置，使用者自己拖的不動，除非欄位表會太矮）。"""
        h = self.vp.winfo_height()
        if h < 100:
            return
        sw = int(self.vp.cget("sashwidth"))
        need = self._table_need()
        room = h - PREVIEW_MIN_H - sw  # 預覽圖縮到最矮時，下面這塊有多高
        for level in (0, 1, 2):  # 選第一個放得下的（原圖對照能留就留）
            self._set_crop_level(level)
            self.details.update_idletasks()
            # 欄位表以外：原圖對照、按鈕（含換頁時才會出現的按鈕列）
            other = self.details.winfo_reqheight() - self.tree_f.winfo_reqheight() + self._act_reserve()
            if room - other >= need:
                break
        if sash is None:
            try:
                sash = self.vp.sash_coord(0)[1]
            except tk.TclError:
                return
        want = max(PREVIEW_MIN_H, min(int(sash), h - sw - other - need))
        try:
            if abs(self.vp.sash_coord(0)[1] - want) > 2:
                self.vp.sash_place(0, 0, want)
        except tk.TclError:
            pass

    def _open_frac(self):
        """欄位表展開時，使用者想要的分隔線位置（比例）：這次自己拖過就用拖的，不然用上次存的。"""
        f = getattr(self, "_want_split_v", None)
        if f is None:
            f = float(self._layout.get("split_v", 0.55))
        return min(0.85, max(0.2, f))

    def _remember_open_split(self, _e=None):
        if self._fields_open and self.vp.winfo_height() >= 100:
            self._want_split_v = self.vp.sash_coord(0)[1] / self.vp.winfo_height()

    def _place_open_sash(self):
        """展開欄位表：照上次的比例，但欄位表至少看得到幾列。"""
        self._fit_open_table(sash=self.vp.winfo_height() * self._open_frac())

    def _fit_details_soon(self):
        if not getattr(self, "_fit_job", None):
            self._fit_job = self.after_idle(self._fit_details)

    def _fit_details(self):
        """欄位表收合時：下面這塊剛好放得下原圖對照和按鈕，其他空間都給預覽圖。"""
        self._fit_job = None
        if self._fields_open:  # 欄位表展開：視窗大小變了才調（自己拖的位置不動，除非欄位表會太矮）
            h = self.vp.winfo_height()
            last, self._vp_last_h = getattr(self, "_vp_last_h", 0), h
            low = self.tree_f.winfo_ismapped() and self.tree_f.winfo_height() < self._table_need() - 8  # 原圖對照後來才出現，把欄位表擠矮了
            if h >= 100 and (abs(h - last) > 4 or low):  # 變矮時往上推，變高時回到自己想要的位置
                self._fit_open_table(sash=h * self._open_frac())
            return
        self._vp_last_h = self.vp.winfo_height()
        h = self.vp.winfo_height()
        if h < 100:
            return
        sw = int(self.vp.cget("sashwidth"))

        def measure():
            self.details.update_idletasks()  # 先讓剛改的版面算好，不然量到的是上一頁的高度
            return self.details.winfo_reqheight() + 4 + self._act_reserve()

        # 下面按鈕列會隨頁面多一列少一列：只往上推不往回縮（視窗大小變了才重算），預覽圖才不會每換一頁就跳
        key = (self.vp.winfo_width(), h // 8, self._in_review)
        if getattr(self, "_need_key", None) != key:
            self._need_key, self._need_max = key, 0
            if self._crop_level:  # 視窗變了：原圖區先恢復，放不下再改矮
                self._set_crop_level(0)
        need = measure()
        if need > h - PREVIEW_MIN_H - sw and self._crop_level < 1 and self.shown is not None:
            # 放不下（例如資料夾設定展開、視窗很小）：原圖改矮，「顯示全部欄位」和按鈕才不會被擠出畫面
            self._set_crop_level(1)
            self._need_max = 0
            need = measure()
        need = self._need_max = max(need, self._need_max)
        try:
            cur = self.vp.sash_coord(0)[1]
        except tk.TclError:
            return
        want = max(PREVIEW_MIN_H, h - need - sw)
        if abs(cur - want) > 2:
            self.vp.sash_place(0, 0, want)

    def _on_crop_resize(self, e):
        if abs(e.width - self._crop_w) > 8:  # 寬度變了：原圖重新縮放到半邊寬
            self._crop_w = e.width
            self.after_idle(self._update_crop)

    def _half_text_w(self):
        """右半邊可放文字的寬度（像素）。"""
        w = self.crop_box.winfo_width()
        if w < 50:
            w = self.details.winfo_width()
        return max(120, w // 2 - 5 - 2 * 14 - 6)

    @staticmethod
    def _clip(text, font, width, lines=1):
        """把文字截到 lines 行、每行 width 像素以內（超過就加「…」）。回傳已換好行的字串。"""
        f = tk.font.Font(font=font)
        out, rest = [], str(text or "").replace("\n", " ")
        while rest and len(out) < lines:
            n = len(rest)
            if f.measure(rest) > width:
                lo, hi = 1, n
                while lo < hi:  # 二分找這行放得下幾個字
                    mid = (lo + hi + 1) // 2
                    if f.measure(rest[:mid]) <= width:
                        lo = mid
                    else:
                        hi = mid - 1
                n = lo
            out.append(rest[:n])
            rest = rest[n:]
        if rest:
            last = out[-1]
            while last and f.measure(last + "…") > width:
                last = last[:-1]
            out[-1] = last + "…"
        return "\n".join(out)

    def _update_compare(self, d):
        """右半邊：這個欄位需求單、（殘值處理清冊、）清冊的值和判定。只改文字和顏色，不重建元件。"""
        self._cmp_last = d
        nrow = 2 if self.first_round else 3
        if d is None:  # 沒選欄位：一樣保留行數（空白），高度才不會變
            self.cmp_box.configure(bg=FILL)
            self.cmp_rows.configure(bg=FILL)
            self.lbl_cmp_head.configure(text=" ", bg=FILL)
            for k, (lab, val) in enumerate(self._cmp_cells):
                lab.configure(text=" ", bg=FILL)
                val.configure(text=" ", bg=FILL)
                val._full = ""
                (lab.grid, lab.grid_remove)[k >= nrow]()
                (val.grid, val.grid_remove)[k >= nrow]()
            self.lbl_cmp_why.configure(text=" \n ", bg=FILL)
            self.lbl_cmp_why._full = ""
            return
        fname, fv, lv, r, why = d[2:7]
        rv = d[7] if len(d) > 7 else None
        bg = BG.get(r, FILL)
        tw = self._half_text_w()
        self.cmp_box.configure(bg=bg)
        self.cmp_rows.configure(bg=bg)
        self.lbl_cmp_head.configure(text=self._clip(f"{fname}　{sym(r)}", self.lbl_cmp_head.cget("font"), tw),
                                    bg=bg, fg=FG.get(r, TEXT))
        if self.first_round:
            rows = [("需求單（辨識）", fv), ("清冊", rv)]
        else:  # 第二輪：殘值處理清冊 ↔ 已登錄（編號、分號）；名稱只列出來參考
            rows = ([("已登錄", fv)] if fv else []) + [("殘值處理清冊", lv)] + ([("清冊", rv)] if rv is not None else [])
        lab_f = tk.font.Font(font=self._cmp_cells[0][0].cget("font"))
        lw = max(lab_f.measure(t) for t, _ in rows) + 12 + 4  # 左欄寬度取最寬的標題
        for k, (lab, val) in enumerate(self._cmp_cells):
            if k < len(rows):
                t, v = rows[k]
                v = "—" if v in (None, "") else str(v)
                lab.configure(text=t, bg=bg)
                val.configure(text=self._clip(v, val.cget("font"), max(40, tw - lw)), bg=bg)
                val._full = v
                lab.grid()
                val.grid()
            else:
                lab.grid_remove()
                val.grid_remove()
        wt = self._clip(why, self.lbl_cmp_why.cget("font"), tw, lines=2) or " "
        self.lbl_cmp_why.configure(text=wt if "\n" in wt else wt + "\n ", bg=bg)  # 固定兩行
        self.lbl_cmp_why._full = why or ""

    def _update_crop(self):
        """選了一個欄位：左邊是該欄位的原始掃描圖（300 DPI，比預覽圖清楚很多），右邊是和清冊的對照。
        這一塊一直保持同樣高度（沒選欄位時顯示提示），所以換頁、換欄位時預覽圖不會跳。"""
        img, det = None, None
        if self.sel_field and self.shown in self.results:
            img = self.results[self.shown][0][0].crops.get(self.sel_field)
            det = next((d for d in self._eff(self.shown)[1] if d[2] == self.sel_field), None)
        maxh = self._crop_h()  # 小螢幕、欄位表展開空間不夠：原圖矮一點，預覽和欄位表才有空間
        if int(self.crop_hold.cget("height")) != maxh:
            self.crop_hold.configure(height=maxh)
        if not self.crop_box.winfo_manager() and self._crop_level < 2:  # 欄位表展開時先收起來的就不放回去
            self.crop_box.pack(side="top", fill="x", pady=(4, 2), before=self.fields_bar)
        self._update_compare(det)
        if det is None:
            self.lbl_crop_title.configure(text=" ")
            msg = "辨識中…" if self.shown in self.raw_pages else "在預覽圖上點欄位框，這裡會放大原圖並和清冊對照"
            msg = self._clip(msg, self.lbl_crop_img.cget("font"), self._half_text_w(), lines=3) if self.shown is not None else ""
            self.lbl_crop_img.configure(image="", text=msg, bg=FILL)
            self._crop_photo = None
            self._fit_details_soon()
            return
        self.lbl_crop_title.configure(text=self._clip(f"{self.sel_field}　掃描原圖", self.lbl_crop_title.cget("font"),
                                                      self._half_text_w()))
        if img is None or not getattr(img, "size", 0):
            self.lbl_crop_img.configure(image="", text="（這個欄位沒有掃描圖）", bg=FILL)
            self._crop_photo = None
            self._fit_details_soon()
            return
        h, w = img.shape[:2]
        avail = self._half_text_w() + 2
        s = min(maxh / h, avail / w, 1.5)
        size = (max(1, int(w * s)), max(1, int(h * s)))
        cache = self.__dict__.setdefault("_crop_cache", OrderedDict())
        hit = cache.get((id(img), size))
        im = hit[1] if hit is not None and hit[0] is img else None
        if im is None:
            im = Image.fromarray(img).resize(size, Image.LANCZOS)
            cache[(id(img), size)] = (img, im)
            while len(cache) > 60:
                cache.popitem(last=False)
        photo = ImageTk.PhotoImage(im)
        self.lbl_crop_img.configure(image=photo, text="", bg=FILL)
        self._crop_photo = photo
        self._fit_details_soon()

    # ---------- 篩選、搜尋、跳到待處理
    def _row_status(self, idx):
        return self._eff(idx)[0][2] if idx in self.results else "running"

    def _search_tokens(self):
        return [core.norm_code(t) for t in self.var_search.get().split() if core.norm_code(t)]

    def _matches(self, idx):
        if self._filter is not None and self._row_status(idx) != self._filter:
            return False
        tokens = self._search_tokens()
        if tokens:
            if idx not in self.results:
                return False
            f = self.results[idx][0][0]
            if not f.ok:
                return False
            hay = " ".join({f.key, f.ocr_key or ""})
            return all(t in hay for t in tokens)
        return True

    def _filtering(self):
        return self._filter is not None or bool(self._search_tokens())

    def _is_listed(self, iid):
        """這一列目前有顯示在清單上（沒有被篩選藏起來）。"""
        return self.tree.exists(iid) and iid in self.tree.get_children()

    def _apply_filter(self, keep_shown=True):
        """依篩選、搜尋決定清單顯示哪些列（藏起來的列用 detach，順序照原本的）。
        keep_shown：正在看的那頁即使不符合也留著（標記後結果變了，不會一下子消失）。"""
        if not hasattr(self, "tree"):
            return
        want, hdr = [], None
        for iid in self._row_order:
            if iid.startswith("file:"):
                hdr = iid
                continue
            idx = int(iid)
            if self._matches(idx) or (keep_shown and idx == self.shown):
                if hdr:
                    want.append(hdr)
                    hdr = None
                want.append(iid)
        if list(self.tree.get_children()) != want:
            self.tree.detach(*self.tree.get_children())
            for iid in want:
                self.tree.move(iid, "", "end")
        on = self._filtering()
        if on:
            n = sum(1 for i in want if not i.startswith("file:"))
            total = sum(1 for i in self._row_order if not i.startswith("file:"))
            what = "、".join(x for x in (f"只顯示「{self._filter}」" if self._filter else "",
                                         f"搜尋「{self.var_search.get().strip()}」" if self._search_tokens() else "") if x)
            self.lbl_filter.configure(text=f"{what}：{n} / {total} 頁")
            if not self.filter_bar.winfo_manager():
                self.filter_bar.pack(side="top", fill="x", pady=(0, 4), after=self._filter_anchor)
        elif self.filter_bar.winfo_manager():
            self.filter_bar.pack_forget()

    def set_filter(self, status):
        """點統計數字：只顯示這一類；再點一次（或點別類）切換。"""
        if self._in_review:  # 篩選是清單的功能：先回到全部頁面
            self.exit_review()
        self._filter = None if self._filter == status else status
        for k, lb in self.chips.items():
            lb.configure(style=self._chip_style[k][1 if self._filter == k else 0])
        self._apply_filter(keep_shown=False)
        self._ensure_shown_listed()

    def clear_filter(self):
        self._filter = None
        for lb in self.chips.values():
            lb.configure(relief="flat")
        if self.var_search.get():
            self.var_search.set("")  # 會觸發 _apply_filter
        else:
            self._apply_filter()
        if self.shown is not None and self._is_listed(str(self.shown)):
            self.tree.see(str(self.shown))

    def _ensure_shown_listed(self):
        """正在看的頁被篩掉了：改顯示篩選後的第一頁。"""
        if self.shown is not None and self._is_listed(str(self.shown)):
            self.tree.see(str(self.shown))
            return
        self._goto_first_visible(focus=False)

    def _goto_first_visible(self, focus=True):
        first = next((i for i in self.tree.get_children() if i.isdigit()), None)
        if first is None:
            return
        self._jump(int(first))
        if focus:
            self.tree.focus_set()

    def _jump(self, idx):
        if self._running():
            self.var_follow.set(False)  # 使用者在看別頁，就不要自動跳走
        self._show(idx)
        if self._is_listed(str(idx)):
            self.tree.see(str(idx))
            self.tree.focus(str(idx))

    def goto_pending(self, step=1):
        """跳到下一筆（step=-1 上一筆）「不一致／需確認」的頁；到底了從頭繞回來。
        有篩選時先在篩選結果裡找，篩選結果裡沒有待處理的才取消篩選。"""
        pend = [i for i in sorted(self.results) if self._row_status(i) in (DIFF, CHECK)]
        if not pend:
            if self._n_unmatched():  # 頁都處理完了，還有殘值處理清冊上沒對到的品項
                self.show_unmatched()
                return
            self.lbl_prog.configure(text="沒有待處理的頁了")
            return
        listed = [i for i in pend if self._is_listed(str(i))]
        if not listed:
            self.clear_filter()
            listed = pend
        cur = self.shown if self.shown is not None else (-1 if step > 0 else 1 << 30)
        nxt = [i for i in listed if i > cur] if step > 0 else [i for i in reversed(listed) if i < cur]
        target = nxt[0] if nxt else (listed[0] if step > 0 else listed[-1])
        self._jump(target)
        # 總數固定是這次結果裡出現過的待處理頁數（修好一筆不會讓總數變少），另外寫剩幾筆
        probs = sorted(i for i in (self._problem_pages | set(pend)) if i in self.results)
        if self._filtering() and len(listed) < len(pend):
            text = f"篩選中：待處理第 {listed.index(target) + 1} / {len(listed)} 筆"
        else:
            text = f"待處理第 {probs.index(target) + 1} / {len(probs)} 筆，剩 {len(pend)} 筆"
        self.lbl_prog.configure(text=text + "（F3 下一筆、Shift+F3 上一筆）")


def main():
    import argparse
    ap = argparse.ArgumentParser(description="報廢需求單比對（視窗介面）")
    ap.add_argument("--forms", help="需求單掃描資料夾（預設：程式旁的「需求單掃描」）")
    ap.add_argument("--ledger", help="殘值處理清冊 PDF 或資料夾，好幾個用「|」隔開（預設：程式旁的「殘值處理清冊」）")
    ap.add_argument("--register", help="清冊資料夾（預設：程式旁的「清冊」）")
    ap.add_argument("--autostart", action="store_true", help="開啟後自動開始第二輪比對")
    ap.add_argument("--autostart-first", action="store_true", help="開啟後自動開始第一輪檢查")
    ap.add_argument("--smoke-exit", type=float, metavar="秒", help="（測試用）開啟後幾秒自動關閉，確認打包的程式能正常啟動")
    a, _ = ap.parse_known_args()
    try:  # 高解析度螢幕不模糊
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    old, new = core.HERE / "減損單", core.HERE / "殘值處理清冊"
    if old.is_dir() and not new.exists():  # v1.2 起資料夾改名：舊的「減損單」資料夾直接改名沿用
        try:
            old.rename(new)
        except OSError:
            pass
    core.tidy_files()  # 舊版散在程式旁的報表、設定收進資料夾
    for d in ("需求單掃描", "殘值處理清冊", "清冊"):  # 第一次使用時建立資料夾
        (core.HERE / d).mkdir(exist_ok=True)
    app = App()
    if a.forms:
        app._layout.setdefault("inputs", {})["forms"] = a.forms  # 用參數指定：當成自己選的，資料夾裡的全部比對
        app.var_forms.set(a.forms)
    if a.ledger:
        app.var_ledger.set(a.ledger)
    if a.register:
        app.var_register.set(a.register)
    if a.autostart_first:
        app.after(500, lambda: app.start(True))
    elif a.autostart:
        app.after(500, lambda: app.start(False))
    if a.smoke_exit:
        app.after(int(a.smoke_exit * 1000), app._on_close)
    app.mainloop()


if __name__ == "__main__":
    main()
