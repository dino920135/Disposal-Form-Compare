"""辨識改進：辨識前處理（去格線、底色，轉黑白、放大）、清冊近似比對（標「近似」要人確認）、
錯字對照表（標成無異常時記下，下次自動更正並標「已自動更正」）、寫成好幾行的欄位（每行接成一行再辨識）。
真的點擊介面；只用假資料。假需求單_換行.pdf：假需求單第 1 頁，名稱「數位式行車紀錄⏎器」、型式「ABC-12⏎34」（標楷體）。"""
import cv2
import numpy as np

from 共用 import D, REAL_OCR, UI, check, core, eq, finish, has, section, workdir

section("辨識前處理")
img = np.full((90, 420), 215, np.uint8)  # 灰底
cv2.putText(img, "TMP214", (60, 55), cv2.FONT_HERSHEY_SIMPLEX, 0.9, 60, 2)
img[0:3, :] = 30          # 格線
img[:, 0:3] = 30
img[72:74, 40:380] = 90   # 底線
out = core.prep_cell(img)
check(out is not None, "有字的格子有結果")
eq(int(np.percentile(out, 50)), 255, "底色變白")
check(out.min() < 60, "字變黑", int(out.min()))
dark = out < 128
check(not any(dark[r].mean() > 0.6 for r in range(out.shape[0])), "橫的格線、底線去掉了")
check(not any(dark[:, c].mean() > 0.6 for c in range(out.shape[1])), "直的格線去掉了")
ys = np.nonzero(dark.any(axis=1))[0]
check(40 <= ys.max() - ys.min() <= 80, "字放大到約 56 像素高", ys.max() - ys.min())
eq(core.prep_cell(np.full((80, 300), 240, np.uint8)), None, "空白格回傳 None")
blank_lines = np.full((80, 300), 240, np.uint8)
blank_lines[0:3, :] = 20
blank_lines[:, 297:] = 20
eq(core.prep_cell(blank_lines), None, "只有格線的空白格也算空白")

section("清冊近似比對")
eq(core.same("名稱", "印表橋", "印表機"), core.CHECK, "中文差一個字：近似（需確認，不自動算一致）")
eq(core.same("型式", "TMP2l4", "TMP214"), core.CHECK, "英數字型式差一個字：近似")
eq(core.same("型式", "AB-123", "AB-124"), core.DIFF, "英數字的數字真的不同：不一致（不算近似）")
eq(core.same("型式", "CC D", "CCC"), core.DIFF, "C 和 D 不是常搞混的字：不一致")
eq(core.same("名稱", "筆記型電腦", "印表機"), core.DIFF, "差很多：不一致")
eq(core.same("單價", "8880", "8888"), core.DIFF, "單價要完全一致")
eq(core.same("編號", "123456788", "123456789"), core.DIFF, "編號要完全一致")
eq(core.same("購置日期", "101/01/02", "101/01/01"), core.DIFF, "日期要完全一致")
reg = core.RegisterItem("財產", "x.xlsx", 2, "現存", {"名稱": "印表機"})
out = core.compare_field("名稱", "印表橋", None, reg)
eq(out[3], core.CHECK, "近似的欄位：需確認")
has(out[4], "近似", "說明寫「近似」")

section("寫成好幾行的欄位")
mask = np.zeros((120, 400), np.uint8)
mask[10:40, 20:380] = 255   # 第一行
mask[70:78, 20:60] = 255    # 第二行只有一個字，掃描後中間的細筆畫淡掉，上下斷開
mask[84:100, 20:60] = 255
eq(core.text_bands(mask), [(10, 40), (70, 100)], "兩行；斷開的字併回一行")
one = np.zeros((100, 400), np.uint8)
one[15:45, 20:380] = 255
one[85:88, 300:303] = 255   # 離字很遠的雜點
eq(core.text_bands(one), [(15, 45)], "一行；雜點不算一行")
cell = np.full((90, 420), 255, np.uint8)
cv2.putText(cell, "TMP214", (60, 55), cv2.FONT_HERSHEY_SIMPLEX, 0.9, 40, 2)
eq(core.ocr_unwrapped(cell), None, "只有一行：不另外辨識")
eq(core.ocr_unwrapped(np.full((90, 420), 245, np.uint8)), None, "空白格：不另外辨識")
if REAL_OCR:
    w = workdir("12_辨識改進_換行", forms=(D / "假需求單_換行.pdf",))
    f = core.read_forms(w / "需求單掃描" / "假需求單_換行.pdf", None)[0]
    eq(f.values.get("名稱"), "數位式行車紀錄器", "名稱「數位式行車紀錄⏎器」：第二行自己一個字也讀到")
    check(any("器" not in a for a in f.alts.get("名稱", [])), "整頁辨識漏掉「器」的結果留著當備選", f.alts.get("名稱"))
    eq(f.values.get("型式"), "ABC-1234", "型式「ABC-12⏎34」：換行的地方不多空白")
    eq(f.values.get("編號"), "123456789", "其他欄位照常")

section("錯字對照表（核心）")
workdir("12_辨識改進_核心")  # 錯字對照表寫在測試的工作資料夾
t = core.load_typos()
check(t.learn("名稱", "印表橋", "印表機"), "記下錯字")
check(not t.learn("名稱", "筆記型電腦", "印表機"), "差太多的不記（多半是別名，不是錯字）")
check(not t.learn("單價", "8880", "8888"), "數字欄位不記")
t.save()
t2 = core.load_typos()
eq(t2.fix("名稱", "印表橋"), "印表機", "存檔後讀回來")
eq(t2.fix("名稱", "印表機"), None, "沒有對照的不動")

section("錯字對照表（開畫面：標成無異常 → 重跑自動更正）")
u = UI("12_辨識改進")
app = u.app


def r1(u):
    eq(u.results()[1], "不一致", "第2頁：型式 CCD、單價 8,880 和清冊不同")
    u.select(1)
    u.select_field("型式")
    u.click(app.btn_mark_field)
    eq(u.field("型式")[4], "已確認無誤", "型式標成無異常")
    typos = core.load_typos()
    eq(typos.fix("型式", "CCD"), "CCC", "自動記進錯字對照表：CCD → CCC")
    has(app.lbl_prog.cget("text"), "已記下 1 個辨識錯字", "畫面提示記下了")
    app.ov.set_field(next(d for d in app.results[1][1] if d[2] == "型式"), False)  # 拿掉人工確認，看自動更正
    u.step(0)
    u.click(app.btn_round1)  # 重新檢查
    u.wait_done(r2)


def r2(u):
    u.select(1)
    fld = u.field("型式")
    eq(fld[4], "一致", "重跑：型式自動更正後和清冊一致")
    has(fld[5], "已自動更正：辨識「CC D」→「CCC」", "說明寫已自動更正（辨識結果 CC D）")
    has(u.rows()[1][4], "型式已自動更正", "清單的說明也看得到")
    eq(u.field("單價")[4], "不一致", "單價（數字）不會自動更正")
    u.close()


u.run(lambda u: u.start(True, r1))
finish()
