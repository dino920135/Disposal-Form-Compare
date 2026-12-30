"""附頁（開畫面）：需求單後面的照片、印到第二頁的那張，自動判成「附頁」、歸到前一張需求單，不列入比對；
可以改成不是附頁、也可以把一般的頁設為附頁；抽除按鈕在下方。
假資料：假需求單_附頁.pdf = 假需求單第 1 頁、照片頁（隨機形狀，沒有表格）、只有簽章欄的頁、假需求單第 2 頁。"""
from openpyxl import load_workbook

from 共用 import D, REAL_OCR, UI, check, core, eq, finish, has, section

section("自動判斷")
f = core.FormResult("x.pdf", 2)
check(core.looks_attach(f), "什麼都沒讀到 → 附頁")
f = core.FormResult("x.pdf", 2, values={"分號": "0000123", "名稱": "AAA"})
check(not core.looks_attach(f), "有讀到分號（多半是掃描不清楚的需求單）→ 不是附頁，留給使用者更正")
f = core.FormResult("x.pdf", 2, ok=True, values={"編號": "1", "分號": "2"})
check(not core.looks_attach(f), "讀得到編號、分號的需求單不是附頁")
fs = [core.FormResult("a.pdf", 1, ok=True, values={"編號": "1", "分號": "2"}), core.FormResult("a.pdf", 2),
      core.FormResult("a.pdf", 3), core.FormResult("b.pdf", 1)]
core.assign_attachments(fs, core.Overrides(None))
eq([x.attach_to for x in fs], [0, 1, 1, 0], "附頁歸到同一個檔案的前一張；別的檔案第一頁前面沒有需求單")

f = core.FormResult("x.pdf", 2, form_like=True)
check(not core.looks_attach(f), "有「需求單」標題、只是欄位沒讀到（鉛筆記號擋到）→ 不是附頁")
eq(core.FormResult("x.pdf", 2).form_like, None, "舊暫存不知道有沒有標題：照舊規則判斷")
import numpy as np  # noqa: E402
g = np.full((4, 4), 255, np.uint8)
g[0, 0], g[1, 1], g[2, 2] = 30, 130, 200
eq(core.lighten(g, 120)[[0, 1, 2], [0, 1, 2]].tolist(), [30, 255, 255], "去鉛筆：比 120 淡的筆跡變白，黑字留著")

u = UI("20_附頁", forms=(D / "假需求單_附頁.pdf",))
app = u.app
if not REAL_OCR:
    # 不能真的辨識（GitHub CI）：重新辨識改成拿存好的辨識結果（第一次開畫面時記下來），照樣測寫回暫存、重新比對
    import copy  # noqa: E402
    _saved = {}

    def _fake_page(doc, pno, file_name, *a, **k):
        if not _saved:
            _saved.update({f.page: f for f in core.load_cached_forms(app._form_files()[0])})
        return copy.deepcopy(_saved[pno])
    core.safe_process_page = _fake_page


def r1(u):
    if not REAL_OCR:
        core.safe_process_page(None, 1, "")  # 先記下存好的辨識結果（之後會故意改壞暫存）
    section("照片、簽章頁自動變成附頁")
    eq([r[3] for r in u.rows()][1:3], ["附頁", "附頁"], "第 2、3 頁是附頁")
    has(u.rows()[1][4], "第1頁的附頁", "說明寫屬於第 1 頁")
    has(u.rows()[2][4], "第1頁的附頁", "第 3 頁也屬於第 1 頁（第 2 頁是附頁，不算需求單）")
    check(u.rows()[3][3] != "附頁", "第 4 頁是需求單", u.rows()[3][3])
    has(app.chips[core.ATTACH].cget("text"), "附頁 2", "統計顯示附頁 2")
    text = core.registration_list([r for r, _ in app._all_eff()], app.final[3], app.ov)[0]
    check("附頁" not in text and text.count("\n") >= 1, "登錄清單不含附頁", text)

    section("下方按鈕：附頁、抽除")
    u.select(1)
    check(app.btn_attach.winfo_ismapped(), "附頁的頁：下方有「不是附頁」按鈕")
    eq(app.btn_attach.cget("text"), "↺ 不是附頁", "按鈕文字")
    check(app.btn_exclude.winfo_ismapped(), "抽除按鈕放回下方")
    u.click(app.btn_attach)
    u.wait(idle, r1b, "不是附頁：重新辨識完")


def idle():
    """重新辨識、重新比對都做完了。"""
    return app._reread_thread is None and app.final is not None and not (app.thread and app.thread.is_alive()) \
        and app.q.empty()


def r1b(u):
    u.pump(300)
    eq(u.results()[1], "需確認", "改成不是附頁 → 重新辨識（照片頁還是讀不到）→ 需確認")
    has(u.rows()[1][4], "找不到需求單表格", "說明")
    has(u.last_msg(), "重新辨識後還是沒讀到編號、分號", "提示照紙本填")
    u.select(1)
    u.click(app.btn_attach)
    eq(u.results()[1], "附頁", "再按一次又變回附頁")
    eq(app.ov.attach, {}, "和自動判斷一樣就不用記")

    section("把需求單設為附頁（例如印了兩份）")
    u.select(3)
    eq(app.btn_attach.cget("text"), "↳ 設為附頁", "一般的頁：設為附頁")
    u.click(app.btn_attach)
    eq(u.results()[3], "附頁", "第 4 頁變成附頁")
    has(u.rows()[3][4], "第1頁的附頁", "屬於第 1 頁")
    check("自動判斷" not in u.rows()[3][4], "人工設的不寫自動判斷")

    section("抽除按鈕")
    u.select(2)
    u.click(app.btn_exclude)
    eq(u.results()[2], "已抽除", "按下方的抽除")
    u.click(app.btn_exclude)
    eq(u.results()[2], "附頁", "恢復後還是附頁")

    section("報表")
    wb = load_workbook(app.write_report())
    check("附頁" in wb.sheetnames, "報表有附頁工作表", wb.sheetnames)
    ws = wb["附頁"]
    eq([(r[1], r[2]) for r in ws.iter_rows(min_row=2, values_only=True)], [(2, 1), (3, 1), (4, 1)],
       "附頁工作表：第 2、3、4 頁都屬於第 1 頁")
    u.start(True, r2)


def r2(u):
    section("重跑沿用")
    eq([r[3] for r in u.rows()][1:], ["附頁", "附頁", "附頁"], "重跑後附頁的設定還在")
    u.select(3)
    u.click(app.btn_attach)
    check(u.results()[3] != "附頁", "取消後第 4 頁回到一般的頁", u.results()[3])
    eq(app.ov.attach, {}, "紀錄清掉")

    section("舊暫存：需求單被當成附頁（當初沒讀到欄位）→ 按「不是附頁」重新辨識")
    pdf = app._form_files()[0]
    forms = core.load_cached_forms(pdf)
    old = forms[0]
    forms[0] = core.FormResult(old.file, old.page, preview=old.preview, scale=old.scale, note=core.NOTE_NO_TABLE)
    core.save_cached_forms(pdf, forms)
    u.start(True, r3)


def r3(u):
    eq(u.results()[0], "附頁", "舊暫存裡沒讀到欄位的第 1 頁被判成附頁")
    u.select(0)
    u.click(app.btn_attach)
    u.wait(idle, r4, "不是附頁：重新辨識完")


def r4(u):
    u.pump(300)
    has(u.rows()[0][2], "123456789", "重新辨識讀到編號")
    check(u.results()[0] not in ("附頁", "需確認"), "第 1 頁回到一般的比對結果", u.results()[0])
    f = core.load_cached_forms(app._form_files()[0])[0]
    check(f.ok, "新的辨識結果寫回暫存", f.ok)
    if REAL_OCR:  # 存好的辨識結果是舊版做的，沒有「有沒有需求單標題」
        check(f.form_like is True, "真的辨識：讀到需求單標題", f.form_like)
    u.close()


u.run(lambda u: u.start(True, r1))
finish()
