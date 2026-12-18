"""介面自動測試：用假資料（22 頁需求單、清冊）跑完第一輪，操作審核模式、快捷鍵、拖移、右鍵選單、
不同視窗大小，檢查結果並截圖。Windows（GitHub Actions）和 Linux（Xvfb）都能跑。

用法：python tests/ui_smoke.py [截圖資料夾]
失敗時結束碼不是 0。
"""
import faulthandler
import json
import subprocess
import sys
import tempfile
import time
import traceback
from pathlib import Path
from unittest import mock

for _s in (sys.stdout, sys.stderr):  # Windows 主控台預設不是 UTF-8：中文訊息印不出來會當掉
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
WIN = sys.platform == "win32"
faulthandler.dump_traceback_later(240, exit=True)  # 卡住時印出卡在哪裡再結束（不要一直等）
if not WIN:  # Linux 沒有 Windows 文字辨識：用假模組（這個測試不辨識）
    for name in ("winrt", "winrt.windows", "winrt.windows.globalization", "winrt.windows.graphics",
                 "winrt.windows.graphics.imaging", "winrt.windows.media", "winrt.windows.media.ocr",
                 "winrt.windows.storage", "winrt.windows.storage.streams"):
        sys.modules[name] = mock.MagicMock()

import numpy as np  # noqa: E402
from PIL import Image, ImageDraw, ImageFont  # noqa: E402

import 報廢比對 as core  # noqa: E402
import 比對介面 as ui  # noqa: E402

sys.path.insert(0, str(ROOT / "測試"))
import 真實操作 as real  # noqa: E402  真的移動滑鼠、按鍵盤（Windows：SendInput；Linux：xdotool）

SHOTS = Path(sys.argv[1] if len(sys.argv) > 1 else ROOT / "smoke_shots")
SHOTS.mkdir(parents=True, exist_ok=True)
core.HERE = Path(tempfile.mkdtemp(prefix="ui_smoke_"))  # 人工確認紀錄、報表、版面設定都寫到暫存資料夾
(core.HERE / "介面設定.json").write_text('{"tour_done": true}', encoding="utf-8")  # 不要自動跳出操作導覽
FONTS = (["C:/Windows/Fonts/msjh.ttc", "C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/mingliu.ttc",
          "C:/Windows/Fonts/simsun.ttc", "C:/Windows/Fonts/arial.ttf"] if WIN else
         ["/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"])
FONT = next((f for f in FONTS if Path(f).exists()), None)


def _tt(size):
    return ImageFont.truetype(FONT, size) if FONT else ImageFont.load_default()

if not WIN:
    ui.UI_FONT = "WenQuanYi Zen Hei"
    ui._font = _tt
    ui.App.state = lambda self, *a: None
    ui.App.iconbitmap = lambda self, *a, **k: None
ui.os.startfile = lambda p: None

FIELDS = ["編號", "分號", "名稱", "廠牌", "型式", "單價", "購置日期", "入帳日期"]


def all_widgets(w):
    yield w
    for c in w.winfo_children():
        yield from all_widgets(c)


def make_form(i, vals):
    W, H = 900, 1500
    im = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(im)
    ft, fl, fv = (_tt(s) for s in (34, 24, 30))
    d.text((W // 2 - 150, 80), "財產報廢需求單", fill="black", font=ft)
    d.text((60, 150), "申請單位：總務處　　申請日期：115/12/10", fill="black", font=fl)
    x0, y0, cw, rh = 60, 520, 195, 80  # 表格在頁面中段：測試「自動捲到欄位」
    boxes = {}
    for k, fname in enumerate(FIELDS):
        r, c = divmod(k, 2)
        lx, ly = x0 + c * 2 * cw, y0 + r * rh
        d.rectangle([lx, ly, lx + cw, ly + rh], outline="black", width=2)
        d.rectangle([lx + cw, ly, lx + 2 * cw, ly + rh], outline="black", width=2)
        d.text((lx + 14, ly + 24), fname, fill="black", font=fl)
        d.text((lx + cw + 14, ly + 20), vals.get(fname, ""), fill=(30, 40, 120), font=fv)
        boxes[fname] = ((lx, ly, cw, rh), (lx + cw, ly, cw, rh))
    d.text((x0, y0 + 4 * rh + 40), "報廢原因：老舊故障，維修不符經濟效益", fill="black", font=fl)
    for k, t in enumerate(("保管人", "單位主管", "財產管理")):
        d.text((x0 + k * 290, H - 160), t, fill="black", font=fl)
    arr = np.array(im)
    crops = {f: arr[b[1][1]:b[1][1] + b[1][3], b[1][0]:b[1][0] + b[1][2]].copy() for f, b in boxes.items()}
    f = core.FormResult(file="需求單掃描_1215.pdf", page=i + 1, ok=True, values=dict(vals), crops=crops,
                        boxes=boxes, preview=arr, scale=1.0)
    f.ocr_key = f.key
    return f


def make_data():
    base = [("3140101-03", str(180 + k), "個人電腦", "ASUS", "D500SE", "25800", "108/03/15", "108/04/02") for k in range(14)]
    base += [("3140208-11", str(k), "雷射印表機", "HP", "M404dn", "12500", "106/09/01", "106/09/20") for k in range(1, 9)]
    forms, items = [], []
    for i, b in enumerate(base):
        vals = dict(zip(FIELDS, b))
        rv, status = dict(vals), "現存"
        if i == 3:
            rv["單價"] = "28500"
        if i == 6:
            vals["購置日期"] = "1O8/03/1"
        if i == 15:
            vals["名稱"] = "印表機"
        if i == 9:
            status = "報廢中"  # 不是已減損：仍是要審核的不一致頁
        if i == 18:
            rv["廠牌"] = "EPSON"
        if i == 12:  # 很多欄位都不一樣：測試審核面板捲動
            rv.update({"名稱": "筆記型電腦", "廠牌": "ACER", "型式": "TMP214", "單價": "31000", "購置日期": "109/01/02"})
        forms.append(make_form(i, vals))
        items.append(core.RegisterItem("財產", "財產清冊_1210.xlsx", i + 2, status, rv))
    return forms, core.Register(items)


class Smoke:
    def __init__(self):
        real.dpi_aware()
        self.app = ui.App()
        self.app.attributes("-topmost", True)  # 真的滑鼠才點得到
        if WIN:
            self.app.state("normal")  # 程式預設最大化；測試要自己調大小
        self.app.geometry("1440x900+0+0")
        print("螢幕", self.app.winfo_screenwidth(), "x", self.app.winfo_screenheight(), "字型", FONT, flush=True)
        self.fails, self.steps, self.n = [], [], 0

    def check(self, cond, what):
        print(("  ok   " if cond else "  FAIL ") + what, flush=True)
        if not cond:
            self.fails.append(what)

    def settle(self, ms=400):
        end = time.time() + ms / 1000
        while time.time() < end:
            self.app.update()
            time.sleep(0.02)

    def shot(self, name):
        self.settle(300)
        self.n += 1
        out = SHOTS / f"{self.n:02d}_{name}.png"
        a = self.app
        try:
            if WIN:
                from PIL import ImageGrab
                x, y = a.winfo_rootx(), a.winfo_rooty()
                ImageGrab.grab((x, y, x + a.winfo_width(), y + a.winfo_height()), all_screens=True).save(out)
            else:
                subprocess.run(["import", "-window", "root", "-crop",
                                f"{a.winfo_width()}x{a.winfo_height()}+0+0", str(out)], check=True)
        except Exception as e:  # 截圖失敗不算測試失敗
            print("  (截圖失敗)", e)

    def resize(self, w, h):
        self.app.geometry(f"{w}x{h}+0+0")
        self.settle(700)

    def key(self, ch):
        """真的按鍵盤（焦點在預覽上，就像看著預覽按鍵）。"""
        self.app.focus_force()
        self.app.canvas.focus_force()
        self.settle(80)
        real.key(self.app, ch)
        self.settle(250)

    def click(self, w, x=None, y=None, **kw):
        real.click(self.app, w, x, y, **kw)
        self.settle(200)

    def goto(self, i):
        """清單模式：點左邊清單的那一頁；審核模式沒有清單，直接換頁。"""
        a = self.app
        if a._in_review:
            a._jump(i)
        else:
            tv = a.tree
            tv.see(str(i))
            a.update()
            x, y, w, h = tv.bbox(str(i), "#2")
            if y + h > tv.winfo_height():  # see() 可能只露出半列：再捲一列
                tv.yview_scroll(1, "units")
                a.update()
                x, y, w, h = tv.bbox(str(i), "#2")
            self.click(tv, x + min(w // 2, 40), y + h // 2)
        self.settle(400)

    def enter_review(self):
        a = self.app
        self.click(a.btn_review1 if a.btn_review1.winfo_ismapped() else a.btn_review2)  # 步驟面板的「開始審核」
        self.settle(400)

    def exit_review(self):
        self.key("Escape")

    def drag_field(self, x, y, dy, shot=None):
        """在預覽 (x, y) 按住滑鼠、往上／下拖 dy 再放開。"""
        c = self.app.canvas
        real.drag(self.app, c, x, y, 0, dy)
        self.settle(150)
        showing = bool(c.find_withtag("gesture"))
        if shot:
            self.shot(shot)
        real.drag_release(self.app)
        self.settle(300)
        return showing

    def feed(self, forms, register):
        a = self.app
        a.first_round = True
        a.file_pages = {forms[0].file: len(forms)}  # 標題「第 N / 22 頁」
        a.lbl_round.configure(text="第一輪檢查")
        a.tree_f["displaycolumns"] = ["field", "form", "reg", "res", "why"]
        rows, det = core.match(forms, None, a.ov, register)
        by = {}
        for d in det:
            by.setdefault(id(d[0]), []).append(d)
        a.t0 = time.time()
        a._handle(("total", len(forms), 0))
        for i, (f, row) in enumerate(zip(forms, rows)):
            a._handle(("page_start", i, f.file, f.page, f.preview))
            a._handle(("page_done", i, row, by.get(id(f), [])))
        a._handle(("done", None, [], [], register))
        self.settle(500)

    def field_xy(self, fname):
        """欄位值格中心在畫面（canvas 視窗）上的座標。"""
        a = self.app
        f = a.results[a.shown][0][0]
        x, y, w, h = f.boxes[fname][1]
        k = f.scale * a._zoom
        return int((x + w / 2) * k - a.canvas.canvasx(0)), int((y + h / 2) * k - a.canvas.canvasy(0))

    def run(self):
        a = self.app
        forms, register = make_data()
        self.settle(800)
        self.shot("start_empty")
        self.check(a.start_card.winfo_ismapped() and not a.pw.winfo_ismapped(), "剛打開：只有起步卡，清單和預覽還沒出現")
        self.check(a.btn_start.winfo_ismapped(), "起步卡有「開始檢查」")
        self.check(not a.pbar.winfo_ismapped() and not a.btn_stop.winfo_ismapped(), "沒在辨識：沒有進度條、停止")

        print("辨識中的旋轉圖示")
        a._busy(True)
        a._handle(("page_start", 0, forms[0].file, 1, forms[0].preview))
        self.settle(300)
        self.check(not any(isinstance(w, ui.Spinner) and w is not a.spin_page and w.winfo_ismapped()
                           for w in all_widgets(a)), "只有一個圓環（右上角進度列沒有）")
        self.check(a.spin_page.job is not None and a.spin_page.winfo_ismapped(), "預覽標題旁的圓環在轉（這頁辨識中）")
        self.shot("spinner")
        for tv in (a.tree,):
            tv.delete(*tv.get_children())
        a._row_order, a.raw_pages, a.shown = [], {}, None
        a._busy(False)
        self.check(a.spin_page.job is None and not a.spin_page.winfo_ismapped(), "完成後圓環收起來")

        print("第一輪結果")
        self.feed(forms, register)
        self.check(a._pending() == 6, f"待處理 6 頁（實際 {a._pending()}）")
        self.check(a.btn_review1.winfo_ismapped(), "步驟面板有「開始審核」")
        self.check(not a.start_card.winfo_ismapped() and a.pw.winfo_ismapped(), "有結果：起步卡收起來，清單和預覽出現")
        self.check(a.nb.tab(1, "state") == "hidden" and a.nb.tab(2, "state") == "hidden", "第一步不顯示殘值處理清冊的分頁")
        self.check("6" not in a.btn_next.cget("text") and "6" not in a.steps[0]["sub"].cget("text"),
                   "待處理頁數只寫在「開始審核」按鈕和統計數字")
        self.shot("list_1440")

        print("視窗大小")
        for w, h in ((1024, 640), (1280, 760), (1920, 1080), (1440, 900)):
            self.resize(w, h)
            right = a.btn_folders.winfo_rootx() + a.btn_folders.winfo_width() - a.winfo_rootx()
            bar_end = a.step_bar.winfo_rootx() + a.step_bar.winfo_width() - a.winfo_rootx()
            self.check(right <= a.winfo_width() + 1, f"{w}x{h}：右上按鈕沒有被擠出視窗（{right} ≤ {a.winfo_width()}）")
            self.check(bar_end <= a.btn_folders.winfo_rootx() - a.winfo_rootx(), f"{w}x{h}：步驟條沒有蓋到按鈕")
            vis = [b for _r, bs in a._act_rows for b in bs if b.winfo_ismapped()]
            act_end = max((b.winfo_rootx() + b.winfo_width() for b in vis), default=0) - a.winfo_rootx()
            self.check(act_end <= a.winfo_width(), f"{w}x{h}：預覽下方的按鈕都看得到（{act_end} ≤ {a.winfo_width()}）")
            self.shot(f"list_{w}x{h}")

        print("換頁自動捲到有問題的欄位")
        self.goto(3)  # 第 4 頁：單價不一致，表格在頁面中段
        self.settle(500)
        top = a.canvas.yview()[0]
        self.check(top > 0.05, f"預覽沒有停在文件頂端（yview {top:.2f}）")
        x, y = self.field_xy("單價")
        self.check(0 < y < a.canvas.winfo_height(), f"「單價」欄位在預覽畫面裡（y={y}，高 {a.canvas.winfo_height()}）")
        self.check(not a.tree_f.winfo_ismapped() and a.crop_box.winfo_ismapped(), "細項欄位表預設收合，下面是原圖＋清冊對照")
        self.check("單價" in a.lbl_cmp_head.cget("text") and "不一致" in a.lbl_cmp_head.cget("text"),
                   f"對照自動選第一個有問題的欄位（{a.lbl_cmp_head.cget('text')}）")
        lw = a.crop_hold.master.winfo_width()
        rw = a.cmp_box.winfo_width()
        self.check(abs(lw - rw) <= 12, f"原圖和清冊對照各佔一半（{lw} / {rw}）")

        print("換頁、換欄位時預覽圖不跳動，文字不超出框")
        hs = set()
        for i in (2, 3, 4, 6, 9, 10):
            self.goto(i)
            self.settle(250)
            hs.add((a.canvas.winfo_height(), a.crop_box.winfo_height()))
        self.check(len(hs) == 1, f"換了 6 頁，預覽和對照框高度都一樣（{sorted(hs)}）")
        long_why = "近似：需求單和清冊只差一點（可能是辨識錯字），對照掃描圖確認後就按「欄位無異常」" * 2
        a._update_compare(("", "", "型式", "X" * 60, "", ui.CHECK, long_why, "Y" * 60))
        self.settle(200)
        right = a.cmp_box.winfo_rootx() + a.cmp_box.winfo_width() - int(a.cmp_box.cget("padx")) + 2
        ws = (a.lbl_cmp_why, a.lbl_cmp_head, *[v for _, v in a._cmp_cells if v.winfo_ismapped()])
        over = [(w.cget("text")[:12], w.winfo_rootx() + w.winfo_reqwidth() - right) for w in ws
                if w.winfo_rootx() + w.winfo_reqwidth() > right]
        why = a.lbl_cmp_why.cget("text")
        self.check(not over and why.count("\n") <= 1 and why.endswith("…"),
                   f"很長的說明最多兩行、截斷加「…」，值和說明都在框內（超出 {over}）")
        self.check(a.crop_box.winfo_height() in {h for _, h in hs}, "長文字不會把對照框撐高")
        self.shot("compare_long_text")
        self.goto(3)
        self.settle(300)

        print("審核模式＋快捷鍵 W／S／A／D")
        diffs = [i for i in sorted(a.results) if a._row_status(i) in (ui.DIFF, ui.CHECK)]
        a.tree.selection_set([str(i) for i in diffs])  # 清單多選了好幾頁，進審核後只能改畫面上這一頁
        a.update()
        self.enter_review()
        self.settle(600)
        self.check(a._in_review and a.review_panel.winfo_ismapped(), "進入審核模式")
        self.shot("review")
        first = a.shown
        p0 = a._pending()
        self.key("a")
        self.check(a._pending() == p0 - 1, f"A＝已修改，待處理 {p0} → {a._pending()}")
        self.check(a.shown != first, "處理完自動跳下一筆")
        self.check(sum(1 for i in diffs if a._row_status(i) == ui.FIXED) == 1, "清單多選時，審核的 A 只改這一頁")
        self.key("w")
        self.check(a.shown == first, f"W＝回到上一筆（剛處理過的），第 {a.shown} 筆")
        self.check(a._row_status(first) == ui.FIXED, "上一筆現在是「已修改」")
        self.shot("review_back_to_done")
        self.key("a")
        self.check(a._row_status(first) in (ui.DIFF, ui.CHECK) and a._pending() == p0, "在已處理的頁再按 A＝取消已修改")
        self.key("s")
        second = a.shown
        self.check(second != first and a._row_status(second) in (ui.DIFF, ui.CHECK), "S＝下一筆未處理")
        self.key("d")
        self.check(a._row_status(second) == ui.CONFIRMED, "D＝整頁標記為無異常")
        self.check(a._pending() == p0 - 1, f"待處理剩 {a._pending()}")
        self.exit_review()
        self.settle(300)
        before = {i: a._row_status(i) for i in a.results}
        self.click(a.ent_search)  # 點搜尋框，真的打一個 a
        real.key(a, "a")
        self.settle(200)
        after = {i: a._row_status(i) for i in a.results}
        self.check(before == after, f"搜尋框裡打字不會觸發快捷鍵（{[i for i in a.results if before[i] != after[i]]}）")
        a.var_search.set("")
        self.settle(200)

        print("拖移快速操作")
        self.goto(18)  # 第 19 頁：廠牌不一致
        self.settle(500)
        st0 = a._row_status(18)
        x, y = self.field_xy("廠牌")
        c = a.canvas
        self.check(self.drag_field(x, y, -90, shot="gesture_up"), "拖移時顯示四個方向的動作")
        self.check(st0 in (ui.DIFF, ui.CHECK) and a._row_status(18) == ui.FIXED, f"往上拖＝已修改（{st0} → {a._row_status(18)}）")
        self.check(not c.find_withtag("gesture"), "放開後提示消失")
        self.goto(15)  # 第 16 頁：名稱需確認／不一致
        self.settle(500)
        x, y = self.field_xy("名稱")
        self.drag_field(x, y, 90)
        self.check(a._row_status(15) == ui.CONFIRMED, f"往下拖＝這個欄位無異常（{a._row_status(15)}）")
        self.click(c, x, y)
        self.settle(200)
        self.check(a.sel_field == "名稱", "只是點一下＝選取欄位，不做事")

        print("右鍵選單")
        items = a._canvas_menu_items("名稱")
        labels = [it[0] for it in items if it]
        self.check(any("欄位無異常" in t for t in labels) and any("抽除此頁" in t for t in labels)
                   and any("更正編號" in t for t in labels), "右鍵選單有欄位、整頁、更正、抽除等動作")
        self.check(any(it and it[1] == "unmark" and it[2] for it in items), "已標記的頁可以「取消標記」")
        tgt = next(i for i in sorted(a.results) if a._row_status(i) in (ui.DIFF, ui.CHECK))
        self.goto(tgt)
        fx = next(d[2] for d in a.results[tgt][1] if d[5] != ui.OK and d[2] in a.results[tgt][0][0].boxes)
        x, y = self.field_xy(fx)
        err = real.right_click_pick(a, a.canvas, x, y, "整頁無異常")
        self.settle(300)
        self.check(err is None and a._row_status(tgt) == ui.CONFIRMED,
                   f"真的按右鍵選「整頁無異常」（第 {tgt + 1} 頁：{a._row_status(tgt)}{'，' + err if err else ''}）")

        print("快捷鍵設定")
        self.click(next(w for w in all_widgets(a) if isinstance(w, ui.ttk.Button) and w.cget("text") == "快捷鍵"))
        self.settle(400)
        dlg = next(w for w in a.winfo_children() if isinstance(w, ui.tk.Toplevel) and hasattr(w, "key_btns"))
        self.shot("keys_dialog")
        self.click(dlg.key_btns["fixed"])  # 點「已修改」的按鍵，再按 F
        dlg.focus_force()  # Xvfb 沒有視窗管理員，點了不會自動切換焦點（Windows 會）
        self.settle(80)
        real.key(a, "f")
        self.settle(200)
        self.click(next(w for w in all_widgets(dlg) if isinstance(w, ui.ttk.Button) and w.cget("text") == "確定"))
        saved = json.loads((core.HERE / ui.LAYOUT_FILE).read_text(encoding="utf-8"))
        self.check(saved.get("keys", {}).get("fixed") == "f", "快捷鍵存進 介面設定.json")
        tgt = next(i for i in sorted(a.results) if a._row_status(i) in (ui.DIFF, ui.CHECK))
        self.goto(tgt)
        self.settle(300)
        self.key("f")
        self.check(a._row_status(tgt) == ui.FIXED, f"改成 F 之後按 F＝已修改（第 {tgt + 1} 頁：{a._row_status(tgt)}）")

        print("小視窗的審核面板：按鈕固定在底部、欄位多時可以捲動")
        self.resize(1024, 640)
        self.enter_review()
        self.settle(400)
        self.goto(12)
        self.settle(600)
        rp = a.review_panel
        bottom = rp.winfo_rooty() + rp.winfo_height()
        right = rp.winfo_rootx() + rp.winfo_width()
        inside = all(b.winfo_ismapped() and b.winfo_rooty() + b.winfo_height() <= bottom and
                     b.winfo_rootx() + b.winfo_width() <= right for b in a.rv_btns.values())
        self.check(inside, "審核按鈕都完整顯示在面板裡")
        self.check(a.rv_vsb.winfo_ismapped(), "欄位多的時候出現捲軸")
        self.shot("review_small_many_fields")
        self.exit_review()
        self.resize(1440, 900)

        print("審核全部做完")
        self.enter_review()
        self.settle(300)
        for _ in range(10):
            if a._pending():
                self.key("d")
        self.check(a._pending() == 0, "全部處理完")
        self.check("全部處理完了" in a.lbl_rv_key.cget("text"), "審核面板顯示「全部處理完了」")
        self.shot("review_done")
        self.exit_review()
        self.settle(300)
        self.check(a._view == 1, "步驟條自動換到「登錄系統」")
        self.shot("step2")

        a.destroy()
        return not self.fails


if __name__ == "__main__":
    try:
        ok = Smoke().run()
    except Exception:
        traceback.print_exc()
        ok = False
    print("全部通過" if ok else "有失敗", flush=True)
    sys.exit(0 if ok else 1)
