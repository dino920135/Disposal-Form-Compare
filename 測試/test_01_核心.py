"""核心（不開畫面）：辨識與辨識暫存、第一輪和清冊比對、已修改、更正編號、登錄清單、登錄結果、報表、
各種「-」寫法、英文字母結尾的編號、查當時單號的清單與結果、.xls 物品清冊。只用假資料。"""
import time

from openpyxl import load_workbook

from 共用 import D, FORMS_PDF, REAL_OCR, core, eq, finish, has, check, section, workdir, save_shared_cache

w = workdir("01_核心", cache=False)
pdf = w / "需求單掃描" / FORMS_PDF.name
register = core.load_register(sorted((w / "清冊").iterdir()))

if REAL_OCR:
    section("辨識與辨識暫存（真的辨識）")
    forms = core.read_forms(pdf, None)
    cache = list((w / core.CACHE_DIR).iterdir())
    eq(len(cache), 1, "辨識結果存進辨識暫存")
else:
    section("辨識暫存（這台沒有繁中 OCR：用存好的辨識結果；真的辨識在每週／手動的完整測試跑）")
    forms = core.load_cached_forms(pdf)
    check(forms is not None, "存好的辨識結果對得上假需求單（檔案內容沒變）")
eq([f.key for f in forms], ["123456789-0000123", "123456789-0000123", "123456789-0000999"], "辨識出 3 頁的編號-分號")
t = time.time()
forms2 = core.load_cached_forms(pdf)
check(time.time() - t < 2, "讀暫存很快（不重新辨識）")
eq([f.values for f in forms2], [f.values for f in forms], "暫存讀回的值和辨識結果相同")
check(all(f.preview is not None and f.crops for f in forms2), "暫存裡有預覽圖和欄位小圖")
save_shared_cache(w)

ov = core.Overrides(w / core.OVERRIDE_FILE)


def run():
    rows, det = core.match(forms2, None, ov, register)
    return core.apply_overrides(rows, det, ov)


section("第一輪（和清冊比對）")
rows, det = run()
eq([r[2] for r in rows], ["一致", "不一致", "已減損"], "結果：第1頁一致、第2頁填錯、第3頁清冊已減損")
has(rows[1][3], "單價：需求單「8,880」／清冊「8,888」", "第2頁指出單價不同")
has(rows[1][3], "與 假需求單.pdf 第1頁 的需求單編號重複", "第2頁指出編號重複")
has(rows[2][3], "不用登錄系統", "第3頁已減損：不用登錄系統")
text, inc, skip, kind = core.registration_list(rows, register)
eq(text.split("\n"), ["#PTOOL財產報廢", "123456789 123"], "登錄清單只列沒問題的")
eq(kind, "財產", "清冊類別是財產")
eq(len(skip), 1, "有問題的第2頁沒列入登錄清單（已減損的第3頁本來就不列）")

section("已修改＋更正分號")
ov.set_fixed(forms2[1], True)
ov.set_correction(forms2[2], {"分號": "998"})
rows, det = run()
eq(rows[1][2], "已修改", "第2頁勾已修改")
has(rows[1][3], "【已修改，原判定：不一致】", "說明保留原判定")
has(rows[2][3], "同編號的分號 123、124 名稱、單價、購置日期都相符，分號可能寫錯", "更正成清冊沒有的 998：提示分號可能寫錯")
ov.set_correction(forms2[2], {"分號": "0000124"})
rows, det = run()
eq(rows[2][2], "一致", "更正成 124 後一致")
eq(rows[2][0].key, "123456789-0000124", "更正後的編號-分號")
text, inc, skip, kind = core.registration_list(rows, register)
eq(text.split("\n"), ["#PTOOL財產報廢", "123456789 123-124"], "登錄清單：連續分號合併成範圍")
has(str(skip), "重複，只列一次", "重複的頁只列一次")

section("登錄結果貼回")
res = core.parse_reg_results("#PTOOL報廢結果\n123456789\t123\t成功\t\n123456789\t124\t失敗\t系統查無此財產\n55555 1-3 ❌ 找不到")
eq(res[:2], [("123456789", "123", False, ""), ("123456789", "124", True, "系統查無此財產")], "解析書籤結果")
eq(len(res), 5, "自己打的「55555 1-3」展開成 3 筆")
st = core.apply_reg_results(forms2, res, ov)
eq((st["marked"], st["registered"], st["missing"]), (1, 2, 3), "標無法登錄 1 頁、已登錄 2 頁、對不到 3 筆")
rows, det = run()
eq(rows[2][2], "無法登錄", "失敗的頁標成無法登錄")
check(ov.is_registered(forms2[0]) and ov.is_registered(forms2[1]), "成功的頁記成已登錄")
text, *_ = core.registration_list(rows, register, ov)
eq(text.split("\n")[1:], [], "已登錄的不再列入登錄清單")

section("第二輪：殘值處理清冊 ↔ 已登錄（名稱、單價、日期和清冊比，次要）")
L = lambda sub, name="AAA", price="8,888": core.LedgerItem("殘值處理清冊.pdf", 1, "A1", "123456789", sub, name, "BBB/CCC", name,
                                                            "101/01/01", "1", price, price)
m = core.Matcher([L("0000123", name="AAX")], register, ov=ov)
r0, d0 = m.check(forms2[0])
eq(r0[2], "需確認", "編號分號對得上、名稱和清冊不同 → 需確認（次要）")
has(r0[3], "次要：殘值處理清冊和清冊的名稱不同", "說明寫次要")
eq([d[2] for d in d0][:2], ["編號", "分號"], "編號、分號排在最前面")
m = core.Matcher([L("0000555")], register, ov=ov)
r0, _ = m.check(forms2[0])
eq(r0[2], "不一致", "已登錄的品項不在殘值處理清冊上 → 不一致")
has(r0[3], "已登錄，卻不在殘值處理清冊裡", "說明")
check(not ov.was_checked(forms2[0]), "第一輪沒按過整頁無異常")
ov.set_page(core.match(forms2, None, ov, register)[0][0], True)
check(ov.was_checked(forms2[0]), "第一輪按過整頁無異常：第二輪看得出已人工檢查")
ov.set_page(core.match(forms2, None, ov, register)[0][0], False)

section("報表")
out = w / "第一輪.xlsx"
core.write_report(out, forms2, None, rows, det, [], ov, register, first_round=True)
wb = load_workbook(out)
eq(wb.sheetnames, ["總覽", "需求單結果", "欄位明細", "無法登錄", "無法登錄（依單號）"], "工作表")
nr = list(wb["無法登錄"].iter_rows(values_only=True))
eq((nr[1][3], nr[1][4], nr[1][5], nr[1][7]), ("假需求單.pdf", 3, "123456789-0000124", "系統查無此財產"), "無法登錄工作表")
head = [c.value for c in wb["需求單結果"][1]]
eq(head[-1], "已登錄系統", "需求單結果有「已登錄系統」欄")

section("取消更正")
ov.set_correction(forms2[2], None)
core.match(forms2, None, ov, register)
eq(forms2[2].key, "123456789-0000999", "取消更正後恢復辨識值")

section("「-」的各種寫法、「一」")
for a in ("AB－123", "AB—123", "AB–123", "AB−123", "AB一123", "ABㄧ123", "Ａ Ｂ－１２３"):
    eq(core.same("型式", a, "AB-123"), core.OK, f"型式 {a} ＝ AB-123")
for a, b in (("桌子一張", "桌子-張"), ("冷氣一台", "冷氣－台"), ("一般桌", "-般桌")):
    eq(core.same("名稱", a, b), core.OK, f"其他字都相同時「一」當成「-」：{a} ＝ {b}")
check(core.same("名稱", "桌子一張", "桌子-椅") != core.OK, "其他字不同就不算一致：桌子一張 ≠ 桌子-椅")
eq(core.same("名稱", "桌子一張", "桌子張"), core.CHECK, "少一個字是需確認：桌子一張／桌子張")
eq(core.same("型式", "AB-123", "AB-124"), core.DIFF, "AB-123 ≠ AB-124")
eq(core.same("編號", "501030101A", "501030101B"), core.DIFF, "編號 501030101A ≠ 501030101B")
for a in ("3140101一03", "3140101ー03", "3140101—03"):
    eq(core.norm_code(a), "3140101-03", f"編號 {a} 整理成 3140101-03")

section("英文字母結尾的編號")
eq(core.norm_code("501030101b"), "501030101B", "保留結尾字母（大小寫視為相同）")
check(core.norm_code("501030101A") != core.norm_code("501030101B"), "501030101A 和 501030101B 不同")
eq(core.norm_code("5O1030101B"), "501030101B", "夾在數字中間的 O 當成 0")
check(core.numeric_key("編號", "501030101B"), "結尾一個字母的編號不會判成讀不到")
eq(core._ranges(["180", "181", "182", "190", "5", "A1"]), "5,180-182,190,A1", "分號範圍合併")

section("查當時單號")
ov2 = core.Overrides(None)
for f in forms2:
    ov2.set_notreg(f, True, "測試")
rows2, _ = core.match(forms2, None, ov2, register)
rows2, _ = core.apply_overrides(rows2, [], ov2)
text, pages, n = core.lookup_list(rows2)
eq(text.split("\n"), ["#PTOOL查減損單號", "123456789 123,999"], "查單號清單（重複的只列一次）")
res = core.parse_lookup_results("#PTOOL減損單號結果\n123456789\t123\tA1130001\t113/05/02\t\t113年度第一批報廢\n"
                                "123456789\t999\t\t\t查無異動單\t")
eq(res[0], ("123456789", "123", "A1130001", "113/05/02", "", "113年度第一批報廢"), "解析查詢結果（含案名）")
eq(core.parse_lookup_results("#PTOOL減損單號結果\n123456789\t123\tA1\t113/05/02\t")[0][5], "", "舊格式（沒有案名）也讀得到")
eq(core.apply_lookup_results(forms2, res, ov2), (2, 1, 0), "2 頁查到單號、1 頁查不到")
eq(ov2.notreg_doc(forms2[0]), ("A1130001", "113年度第一批報廢", "113/05/02", ""), "單號、案名、入帳日期存進紀錄")
ov2.set_notreg(forms2[0], False)
ov2.set_notreg(forms2[0], True, "測試")
eq(ov2.notreg_doc(forms2[0])[0], "", "取消無法登錄後單號一起清掉")

section("一次改很多頁只存一次檔")
ov3 = core.Overrides(w / "批次.json")
n_save = [0]
real_save = core.Overrides.save
core.Overrides.save = lambda self: (n_save.__setitem__(0, n_save[0] + (0 if getattr(self, "_hold", 0) else 1)), real_save(self))[1]
with ov3.batch():
    for f in forms2:
        ov3.set_excluded(f, True)
core.Overrides.save = real_save
eq(n_save[0], 1, "批次修改 3 頁只存 1 次")
check(all(core.Overrides(w / "批次.json").is_excluded(f) for f in forms2), "存檔內容正確")

section(".xls 物品清冊和 .xlsx 財產清冊")
reg = core.load_register(sorted((D / "清冊_xls與xlsx").iterdir()))
check(reg.lookup("123456789", "0000999") is not None, ".xls 物品清冊讀得到（分號前面的 0 不影響）")
check(reg.lookup("123456789", "123") is not None, ".xlsx 財產清冊讀得到")

finish()
