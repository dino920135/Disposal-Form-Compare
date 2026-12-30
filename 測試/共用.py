"""測試共用的工具：工作資料夾、假清冊、檢查、操作介面。

每個測試都在「測試/輸出/<測試名稱>」裡跑（報表、人工確認紀錄、辨識暫存都寫在那裡），
不會碰到程式資料夾裡真實的需求單掃描、清冊、殘值處理清冊。只用「測試/假資料」裡的假檔。
"""
from __future__ import annotations

import json
import ctypes
import faulthandler
import os
import shutil
import sys
import time
import traceback
from pathlib import Path
from unittest import mock

sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")
WIN = sys.platform == "win32"
faulthandler.dump_traceback_later(int(os.environ.get("TEST_HANG_SECONDS", "150")), exit=True)  # 卡住時印出卡在哪裡再結束
if not WIN:  # Linux（Xvfb）：沒有 Windows 文字辨識，用存好的辨識結果（假資料/辨識結果）
    for _name in ("winrt", "winrt.windows", "winrt.windows.globalization", "winrt.windows.graphics",
                  "winrt.windows.graphics.imaging", "winrt.windows.media", "winrt.windows.media.ocr",
                  "winrt.windows.storage", "winrt.windows.storage.streams"):
        sys.modules[_name] = mock.MagicMock()

T = Path(__file__).resolve().parent  # 測試資料夾
P = T.parent                         # 程式資料夾
D = T / "假資料"
OUT = T / "輸出"
SHARED_CACHE = OUT / "_共用辨識暫存"  # 假需求單辨識一次就好，各測試共用
sys.path.insert(0, str(P))

import 報廢比對 as core  # noqa: E402
import 真實操作 as real  # noqa: E402

OCR_FIXTURE = D / "辨識結果"  # 假需求單在 Windows 上真的辨識過一次的結果（辨識暫存的 zip，用檔案內容雜湊當檔名）


def real_ocr():
    """這台電腦能不能真的辨識：有繁體中文 OCR 才行。設 TEST_OCR=fixture 強制用存好的結果，=real 強制真的辨識。"""
    want = os.environ.get("TEST_OCR", "")
    if want in ("fixture", "real"):
        return want == "real"
    if not WIN:
        return False
    try:
        from winrt.windows.globalization import Language
        from winrt.windows.media.ocr import OcrEngine
        return OcrEngine.try_create_from_language(Language("zh-Hant-TW")) is not None
    except Exception:
        return False


REAL_OCR = real_ocr()
if os.environ.get("TEST_OCR") == "fixture":
    # 和 GitHub CI 一樣（沒有繁中 OCR）：真的要辨識時丟出 OcrUnavailable，本機也測得出「不小心要辨識」的地方
    def _no_ocr(*_a, **_k):
        raise core.OcrUnavailable("TEST_OCR=fixture：測試指定不真的辨識")
    core.ocr_words = _no_ocr

FORMS_PDF = D / "假需求單.pdf"      # 3 頁：第1頁 123 正確、第2頁 123 單價／型式填錯、第3頁 999（殘值處理清冊沒有）
HARD_PDF = D / "假需求單_歪斜.pdf"  # 同樣內容，掃描比較歪
LEDGER_PDF = D / "假減損單.pdf"     # 1 筆：123456789-0000123 AAA BBB CCC 8,888

_fails: list[str] = []
_count = [0]


# ---------- 檢查
def section(title):
    print(f"\n■ {title}", flush=True)


def check(cond, label, detail=""):
    _count[0] += 1
    if cond:
        print(f"  ✔ {label}", flush=True)
    else:
        _fails.append(label)
        print(f"  ✘ {label}" + (f"\n      實際：{detail}" if detail != "" else ""), flush=True)
    return bool(cond)


def eq(actual, expected, label):
    return check(actual == expected, label, f"{actual!r}（應該是 {expected!r}）")


def has(text, part, label):
    return check(part in str(text), label, f"{str(text)[:200]!r} 裡沒有 {part!r}")


def finish():
    print(f"\n共 {_count[0]} 項檢查，{len(_fails)} 項失敗", flush=True)
    for f in _fails:
        print(f"  ✘ {f}")
    sys.exit(1 if _fails or not _count[0] else 0)


# ---------- 工作資料夾、假資料
def register_rows(override=None):
    """假財產清冊：123、124 現存（124 和 123 是一樣的品項），999 已減損。override = {分號: {欄位: 值}}"""
    rows = [["123456789", "123", "AAA", "BBB", "CCC", 8888, "現存", "101/01/01", "101/01/01", "總務科", "王小明", "109/01/01", 1234],
            ["123456789", "124", "AAA", "BBB", "CCC", 8888, "現存", "101/01/01", "101/01/01", "總務科", "李大華", "109/01/01", 1234],
            ["123456789", "999", "AAA", "BBB", "CCC", 8888, "減損", "101/01/01", "101/01/01", "總務科", "王小明", "109/01/01", 1234]]
    # 財產清冊沒有「單價」欄：需求單的單價（折舊前）和「列帳價值」比；最後的「帳面價值」是折舊後的，不能拿來比
    head = ["財產編號", "分號", "財產名稱", "廠牌", "型式規格", "列帳價值", "資料狀態", "入帳日期", "購置日期",
            "保管單位", "保管人", "可報廢日期", "帳面價值"]  # 保管單位～可報廢日期只給標籤用（都是假資料）
    for r in rows:
        for k, v in (override or {}).get(r[1], {}).items():
            r[head.index(k)] = v
    return head, rows


def write_register(folder: Path, override=None, extra_rows=()):
    from openpyxl import Workbook
    folder.mkdir(parents=True, exist_ok=True)
    head, rows = register_rows(override)
    wb = Workbook()
    ws = wb.active
    ws.append(["財產清冊（測試假資料）"])
    ws.append([])
    ws.append(head)
    for r in [*rows, *extra_rows]:
        ws.append(r)
    wb.save(folder / "假財產清冊.xlsx")
    return folder


def workdir(name, forms=(FORMS_PDF,), register_override=None, cache=True, tick_all=True):
    """建立「測試/輸出/<name>」：需求單掃描、清冊、殘值處理清冊各一個子資料夾（和程式預設的資料夾名稱相同）。
    tick_all：好幾份需求單時全部選好（像上次選過）；False＝什麼都沒選過，程式只用最新的一份。"""
    w = OUT / name
    shutil.rmtree(w, ignore_errors=True)
    w.mkdir(parents=True)
    core.HERE = w
    (w / "需求單掃描").mkdir()
    for f in forms:
        shutil.copy(f, w / "需求單掃描")
    (w / "殘值處理清冊").mkdir()
    shutil.copy(LEDGER_PDF, w / "殘值處理清冊")
    write_register(w / "清冊", register_override)
    layout = {"tour_done": True}  # 不要自動跳出操作導覽
    if tick_all and len(forms) > 1:
        layout["inputs"] = {"forms": "|".join(str(w / "需求單掃描" / Path(f).name) for f in forms)}
    (w / "介面設定.json").write_text(json.dumps(layout, ensure_ascii=False), encoding="utf-8")
    if not REAL_OCR:  # 不能辨識（或指定用存好的結果）：放入存好的辨識結果，程式會當成辨識過
        shutil.copytree(OCR_FIXTURE, w / core.CACHE_DIR)
    elif cache and SHARED_CACHE.exists():
        shutil.copytree(SHARED_CACHE, w / core.CACHE_DIR, dirs_exist_ok=True)
    return w


def save_shared_cache(w: Path):
    src = w / core.CACHE_DIR
    if REAL_OCR and src.exists() and not SHARED_CACHE.exists():
        shutil.copytree(src, SHARED_CACHE)


# ---------- 介面
def walk(w):
    yield w
    for c in w.winfo_children():
        yield from walk(c)


class UI:
    """開程式、等辨識完、找按鈕。出錯或逾時就關掉程式並記成失敗，不會卡住。"""

    def __init__(self, name, timeout=300, **kw):
        real.dpi_aware()
        self.w = workdir(name, **kw)
        import 比對介面 as ui
        self.ui = ui
        if not WIN and not getattr(ui.App, "_linux_patched", False):  # Linux 的 Tk 沒有 .ico 圖示和「最大化」
            ui.App.iconbitmap = lambda self, *a, **k: None
            _state = ui.App.state
            ui.App.state = lambda self, *a: _state(self) if a and a[0] == "zoomed" else _state(self, *a)
            ui.App._linux_patched = True
        self.msgs = []
        mb = ui.messagebox
        mb.showinfo = lambda *a, **k: self.msgs.append(("info", *a[:2]))
        mb.showwarning = lambda *a, **k: self.msgs.append(("warning", *a[:2]))
        mb.showerror = lambda *a, **k: self.msgs.append(("error", *a[:2]))
        mb.askokcancel = lambda *a, **k: (self.msgs.append(("ask", *a[:2])), True)[1]
        mb.askyesno = lambda *a, **k: (self.msgs.append(("ask", *a[:2])), True)[1]
        self.saved_as = self.w / "標籤.docx"  # 「另存新檔」對話框是系統的，不能點：直接回答存到這裡
        ui.filedialog.asksaveasfilename = lambda *a, **k: str(self.saved_as)
        self.opened = []
        ui.os.startfile = lambda p, *a: self.opened.append(str(p))  # 不要真的開 Word／Excel
        self.app = ui.App()
        self.app.report_callback_exception = self._exc
        self.timeout = timeout
        self._front()

    def _front(self):
        """視窗放到最上層、固定位置，真的滑鼠才點得到。"""
        self.window(1440, 880)
        a = self.app
        a.attributes("-topmost", True)
        a.lift()
        a.update()

    def window(self, w, h):
        """把視窗設成 w×h（100% 縮放時的大小）。螢幕縮放 150% 時放大成 1.5 倍，
        和平常看到的版面一樣；螢幕放不下就最大化（平常開程式就是最大化）。回傳是否最大化。"""
        a = self.app
        s = a.winfo_fpixels("1i") / 96 if WIN else 1.0
        W, H = round(w * s), round(h * s)
        if WIN:
            rc = (ctypes.c_long * 4)()
            ctypes.windll.user32.SystemParametersInfoW(0x30, 0, rc, 0)  # 工作區（不含工作列）
            if W > rc[2] - rc[0] or H + round(40 * s) > rc[3] - rc[1]:  # 加上標題列放不下
                a.state("zoomed")
                a.update()
                return True
        try:
            a.state("normal")
        except Exception:
            pass
        a.geometry(f"{W}x{H}+0+0")
        a.update()
        return False

    # 執行
    def _exc(self, typ, val, tb):
        traceback.print_exception(typ, val, tb)
        check(False, f"程式出錯：{typ.__name__}: {val}")
        self.close()

    def close(self):
        """結束這個視窗：先停住事件迴圈，真正關掉視窗在 run() 裡迴圈停了之後做。
        （在程式自己的事件裡直接關視窗，Windows 上有時關不乾淨，留下的事件會跑到下一個視窗裡出錯）"""
        save_shared_cache(self.w)
        self._cancel_jobs()
        try:
            self.app.quit()
        except Exception:
            pass

    def _cancel_jobs(self):
        try:
            # 程式還排著的計時器一起取消，關掉後才不會報錯。用 Tcl 的 after cancel：after_cancel 會順便刪掉
            # 計時器的 Python 回呼，但有些計時器是子元件排的，子元件關掉時又刪一次 → 關視窗失敗
            for job in self.app.tk.splitlist(self.app.tk.call("after", "info")):
                self.app.tk.call("after", "cancel", job)
        except Exception as e:
            print("  （取消計時器失敗）", e)

    def _destroy(self):
        """事件迴圈停了之後才關視窗（不在任何事件裡面）。"""
        self._cancel_jobs()
        try:
            self.app.update()  # 把排著的畫面更新做完，關的時候才不會有做到一半的事件
        except Exception:
            pass
        self._cancel_jobs()
        try:
            self.app.destroy()
        except Exception as e:
            print("  （關閉視窗失敗）", e)

    def run(self, first):
        """first(self) 是第一個步驟；每個步驟做完要呼叫下一步，最後呼叫 self.close()。"""
        def boom():
            check(False, f"逾時（{self.timeout} 秒）")
            self.close()
        self.app.after(300, lambda: first(self))
        self.app.after(self.timeout * 1000, boom)
        self.app.mainloop()
        self._destroy()

    def start(self, first_round, then):
        self.app.start(first_round)
        self.wait_done(then)

    def wait_done(self, then):
        a = self.app
        if a.final is None or not a.q.empty() or (a.thread and a.thread.is_alive()):
            a.after(200, lambda: self.wait_done(then))
            return
        a.after(300, lambda: then(self))

    def wait(self, cond, then, label, limit=60, _t0=None):
        t0 = _t0 or time.time()
        if cond():
            return then(self)
        if time.time() - t0 > limit:
            check(False, f"等不到：{label}")
            return self.close()
        self.app.after(100, lambda: self.wait(cond, then, label, limit, t0))

    # 讀畫面
    def rows(self):
        """左側清單每一頁：(已修改, 頁, 編號-分號, 結果, 說明)"""
        tv = self.app.tree
        return [tv.item(i, "values") for i in tv.get_children() if i.isdigit()]

    def results(self):
        return [r[3] for r in self.rows()]

    def fields(self):
        """右下欄位明細：(欄位, 需求單, 殘值處理清冊, 清冊, 結果, 說明)"""
        tv = self.app.tree_f
        return [tv.item(i, "values") for i in tv.get_children()]

    def field(self, name):
        return next((v for v in self.fields() if v[0] == name), None)

    def chips(self):
        return {k: int(c.cget("text").split()[-1]) for k, c in self.app.chips.items()}

    def card(self, i):
        """第 i 步的狀態文字（步驟面板）。"""
        return self.app.panels[i]["status"].cget("text")

    def last_msg(self):
        return self.msgs[-1][2] if self.msgs else ""

    # 操作：全部用真的滑鼠、鍵盤（真實操作.py），和人操作一樣
    def pump(self, ms=150):
        real.pump(self.app, ms)

    def click(self, w, x=None, y=None, **kw):
        """點畫面上的元件（按鈕、連結…）。"""
        real.click(self.app, w, x, y, **kw)

    def drag(self, w, x, y, dx, dy):
        """在元件 w 的 (x, y) 按住滑鼠左鍵拖 (dx, dy) 後放開。"""
        real.drag(self.app, w, x, y, dx, dy)
        real.drag_release(self.app)

    def key(self, name, mods=(), ms=150):
        real.key(self.app, name, mods, ms)

    def type(self, text):
        real.type_text(self.app, text)

    def step(self, i):
        """點上方步驟條的第 i 步（0 起算），下面換成那一步的面板。"""
        self.click(self.app.steps[i]["title"])

    def tab(self, i):
        """點左邊的第 i 個分頁（需求單／殘值處理清冊未對應／殘值處理清冊自我檢查／無法登錄；殘值處理清冊的兩個只在第 3、4 步顯示）。"""
        nb = self.app.nb
        nb.update_idletasks()
        for x in range(4, nb.winfo_width(), 6):
            for y in (8, 14, 20):
                try:
                    if nb.index(f"@{x},{y}") == i and nb.identify(x, y):
                        return self.click(nb, x + 10, y)
                except Exception:
                    continue
        raise AssertionError(f"找不到第 {i} 個分頁")

    def row_xy(self, tv, iid, col="#2"):
        """表格某一列（某欄）的中心，相對於表格。預設第 2 欄（避開清單第一欄的已修改格）。"""
        tv.see(iid)
        self.app.update()
        bb = tv.bbox(iid, col) or tv.bbox(iid)
        if bb and bb[1] + bb[3] > tv.winfo_height():  # see() 可能只露出半列：再捲一列
            tv.yview_scroll(1, "units")
            self.app.update()
            bb = tv.bbox(iid, col) or tv.bbox(iid)
        x, y, w, h = bb
        return x + min(w // 2, 40), y + h // 2

    def click_row(self, tv, iid, col="#2", **kw):
        x, y = self.row_xy(tv, iid, col)
        self.click(tv, x, y, **kw)

    def select(self, *idxs):
        """在左邊清單點這幾頁（第一頁直接點，其他按住 Ctrl 點）。"""
        a = self.app
        if a._in_review:
            self.key("Escape")
        if str(a.nb.select()) != str(a.nb.tabs()[0]):
            self.tab(0)
        for k, i in enumerate(idxs):
            self.click_row(a.tree, str(i), mods=("ctrl",) if k else ())
        self.pump(150)
        got = sorted(int(i) for i in a.tree.selection() if i.isdigit())
        check(got == sorted(idxs), f"清單點選第 {', '.join(str(i + 1) for i in idxs)} 頁", got)

    def select_field(self, name):
        """點右下欄位表的某個欄位（欄位表收合時先按「顯示全部欄位」展開）。"""
        tv = self.app.tree_f
        if not self.app._fields_open:
            self.click(self.app.btn_fields)
            self.pump(200)
        iid = next(i for i in tv.get_children() if tv.item(i, "values")[0] == name)
        self.click_row(tv, iid, "#1")

    def pick(self, cb, value):
        """下拉選單：點右邊的箭頭打開，再點清單裡的那一項。"""
        self.click(cb, cb.winfo_width() - 8, cb.winfo_height() // 2)
        self.pump(250)
        tkc = self.app.tk.call
        lst = str(tkc("ttk::combobox::PopdownWindow", cb)) + ".f.l"  # 下拉的清單（Tk 內部元件）
        i = list(cb.cget("values")).index(value)
        tkc(lst, "see", i)
        self.pump(50)
        x, y, w, h = (int(v) for v in self.app.tk.splitlist(tkc(lst, "bbox", i)))
        real.click_at(self.app, int(tkc("winfo", "rootx", lst)) + x + 20, int(tkc("winfo", "rooty", lst)) + y + h // 2)
        self.pump(150)

    def right_click_row(self, idx, label):
        """在清單第 idx 頁按右鍵，選含 label 的選單項目。"""
        tv = self.app.tree
        x, y = self.row_xy(tv, str(idx))
        real.pick_log.clear()
        Tip = self.ui.Tooltip
        if not getattr(Tip, "_logged", False):  # 診斷：提示框什麼時候跳出來（Windows 選單開著時跳出來會把選單關掉？）
            orig_show = Tip._show

            def _show(tip, _orig=orig_show):
                real.pick_log.append(("tooltip", str(tip.w), round(time.time(), 2)))
                return _orig(tip)
            Tip._show, Tip._logged = _show, True
        real.pick_log.append(("target", idx, x, y, tv.winfo_rootx(), tv.winfo_rooty(), round(time.time(), 2)))
        err = real.right_click_pick(self.app, tv, x, y, label)
        info = dict(選取=tv.selection(), 顯示=self.app.shown, 紀錄=list(real.pick_log),
                    現在列位置=tv.bbox(str(idx)), 清單位置=(tv.winfo_rootx(), tv.winfo_rooty()))
        print(f"      [右鍵] {label}：{info}", flush=True)
        check(err is None, f"右鍵選單選「{label}」", err)
        check(tv.selection() == (str(idx),) or str(idx) in tv.selection(), f"右鍵點在第 {idx} 列上", info)

    def dialogs(self):
        return [w for w in self.app.winfo_children() if isinstance(w, self.ui.tk.Toplevel) and w.winfo_exists()]

    def close_dialogs(self):
        """按對話框的「關閉／取消」（沒有就按右上角 ×：Escape 不一定有綁）。"""
        for d in self.dialogs():
            b = next((w for w in walk(d) if isinstance(w, self.ui.ttk.Button) and w.cget("text") in ("關閉", "取消")), None)
            if b is not None and b.winfo_ismapped():
                self.click(b)
            else:
                d.destroy()
        self.pump(100)

    def button(self, parent, text):
        return next(w for w in walk(parent) if isinstance(w, self.ui.ttk.Button) and w.cget("text") == text)

    def wait_dialog(self, n_before, limit=3.0):
        t0 = time.time()
        while time.time() - t0 < limit:
            self.pump(50)
            ds = self.dialogs()
            if len(ds) > n_before:
                ds[-1].update()
                self.pump(150)
                return ds[-1]
        raise AssertionError("按了之後沒有出現對話框")

    def paste_results(self, text):
        """② 貼上登錄結果：複製結果 → 按「貼上登錄結果…」（會自動貼上剪貼簿）→ 按「匯入」。"""
        a = self.app
        a.clipboard_clear()
        a.clipboard_append(text)
        self.step(1)
        n = len(self.dialogs())
        self.click(a.btn_paste)
        dlg = self.wait_dialog(n)
        box = next(w for w in walk(dlg) if isinstance(w, self.ui.tk.Text))
        if box.get("1.0", "end").strip() != text.strip():  # 沒自動貼上：點文字框按 Ctrl+V
            self.click(box)
            self.key("v", ("ctrl",))
        self.click(self.button(dlg, "匯入"))
        self.pump(200)

    def lookup_import(self, text):
        """③ 查當時單號：按「複製/貼上查詢清單…」→ 把書籤查回來的結果貼進下面的框（Ctrl+V）→ 按「匯入」。"""
        a = self.app
        self.step(2)
        n = len(self.dialogs())
        self.click(a.btn_lookup)
        dlg = self.wait_dialog(n)
        a.clipboard_clear()
        a.clipboard_append(text)
        box = [w for w in walk(dlg) if isinstance(w, self.ui.tk.Text)][-1]
        self.click(box)
        if not box.get("1.0", "end").strip():
            self.key("v", ("ctrl",))
        self.click(self.button(dlg, "匯入"))
        self.pump(200)

    def correct(self, idx, sub=None, code=None, button="確定"):
        """「更正編號／分號」：點那一頁、按按鈕，在框裡改值（None＝不改）後按確定／還原成辨識值。"""
        a = self.app
        self.select(idx)
        n = len(self.dialogs())
        self.click(a.btn_correct)
        dlg = self.wait_dialog(n)
        ents = [w for w in walk(dlg) if isinstance(w, self.ui.ttk.Entry)]
        for e, v in ((ents[0], code), (ents[1], sub)):
            if v is not None:
                self.click(e)
                self.key("End")
                for _ in range(len(e.get())):
                    self.key("BackSpace", ms=0)
                self.type(v)
        self.click(self.button(dlg, button))
        self.pump(200)

    def shot(self, name, dlg=None):
        """存畫面截圖到工作資料夾（看版面用，不影響結果）。dlg：開著的對話框，留在最上面。"""
        from PIL import ImageGrab
        a = self.app
        a.attributes("-topmost", True)
        (dlg or a).lift()
        a.update()
        a.after(400)
        a.update()
        x, y = a.winfo_rootx(), a.winfo_rooty()
        try:
            ImageGrab.grab(bbox=(x, y, x + a.winfo_width(), y + a.winfo_height())).save(self.w / name)
        except Exception as e:  # 截圖失敗不算測試失敗
            print("  （截圖失敗）", e)
