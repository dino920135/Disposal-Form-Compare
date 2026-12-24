"""核心（不開畫面）：辨識與辨識暫存、第一輪和清冊比對、已修改、更正編號、登錄清單、登錄結果、報表、
各種「-」寫法、英文字母結尾的編號、查當時單號的清單與結果、.xls 物品清冊。只用假資料。"""
from pathlib import Path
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
eq(text.split("\n"), ["#PTOOL財產報廢", "123456789 123", "#變賣收入 123456789 123 89"], "登錄清單只列沒問題的")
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
eq(text.split("\n"), ["#PTOOL財產報廢", "123456789 123-124", "#變賣收入 123456789 123-124 89"], "登錄清單：連續分號合併成範圍，後面附變賣收入（8,888 的 1/100）")
eq([core.sell_amount(v) for v in ("12345", "12,350", "8888", "50", "49", "0", "", None, "無")], [123, 124, 89, 1, 0, 0, None, None, None],
   "變賣收入：單價的 1/100，四捨五入到整數；沒有單價就不寫")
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

section("第二輪：殘值處理清冊 ↔ 已登錄（只比編號、分號）")
L = lambda sub, name="AAA", price="8,888": core.LedgerItem("殘值處理清冊.pdf", 1, "A1", "123456789", sub, name, "BBB/CCC", name,
                                                            "101/01/01", "1", price, price)
m = core.Matcher([L("0000123", name="AAX", price="1")], register, ov=ov)
r0, d0 = m.check(forms2[0])
eq((r0[2], r0[3]), ("一致", ""), "編號分號對得上就一致；名稱、單價和清冊不同也不管")
eq([d[2] for d in d0], ["編號", "分號", "名稱"], "欄位明細：編號、分號排最前面，加上殘值處理清冊的名稱（參考），沒有單價、日期")
eq((d0[2][4], d0[2][5]), ("AAX", "一致"), "名稱只是參考，不比對")
m = core.Matcher([L("0000555")], register, ov=ov)
r0, _ = m.check(forms2[0])
eq(r0[2], "不一致", "已登錄的品項不在殘值處理清冊上 → 不一致")
has(r0[3], "已登錄，卻不在殘值處理清冊裡", "說明")
check(not ov.was_checked(forms2[0]), "第一輪沒按過整頁無異常")
ov.set_page(core.match(forms2, None, ov, register)[0][0], True)
check(ov.was_checked(forms2[0]), "第一輪按過整頁無異常：第二輪看得出已人工檢查")
ov.set_page(core.match(forms2, None, ov, register)[0][0], False)

section("查清冊")
R = core.Register([core.RegisterItem("物品", "x", i, st, {"編號": a, "分號": b}) for i, (a, b, st) in enumerate([
    ("501030101A", "0000002", "現存"), ("501030101A", "0000010", "現存"), ("501030101A", "0000001", "減損"),
    ("501030101B", "0000001", "現存"), ("3140101-03", "0000001", "現存"), ("99501030101A", "0000001", "現存")])])
S = lambda a="", b="": [f"{i.values['編號']}/{int(i.values['分號'])}" for i in R.search(a, b)]
eq(S("501030101a"), ["501030101A/1", "501030101A/2", "501030101A/10", "99501030101A/1"], "只填編號：完全相同的在前、分號照數字排，大小寫不分")
eq(S("50103", "1"), ["501030101A/1", "501030101B/1", "99501030101A/1"], "編號打一部分＋分號（前面的 0 不用打）")
eq(S("", "0000010"), ["501030101A/10"], "只填分號")
eq(S("501030101A", "1-2"), ["501030101A/1", "501030101A/2", "99501030101A/1"], "分號寫一段")
eq(S("501030101A-0000002"), ["501030101A/2"], "編號欄直接貼「編號-分號」")
eq(S("3140101-03"), ["3140101-03/1"], "編號本身有「-」")
eq((S(), S("777"), S("", "－")), ([], [], []), "沒填、找不到：空的")

section("版本先後（寫入使用說明）")
import 寫入使用說明 as notes  # noqa: E402
eq(sorted(["1.5", "1.4a", "1.10", "1.4", "1.4b"], key=notes.vkey), ["1.4", "1.4a", "1.4b", "1.5", "1.10"], "1.4 < 1.4a < 1.4b < 1.5")
check(notes.changelog("1.4a") and notes.changelog("1.4") and notes.changelog("1.4a") != notes.changelog("1.4"), "更新紀錄分得出 v1.4 和 v1.4a")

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

section("「.」的各種寫法")
for a in ("V2．0", "V2。0", "V2｡0", "V2‧0", "V2·0", "V2・0", "V2･0", "V2•0", "V2﹒0"):
    eq(core.same("型式", a, "V2.0"), core.OK, f"型式 {a} ＝ V2.0")
eq(core.same("名稱", "3。5吋硬碟", "3.5吋硬碟"), core.OK, "名稱 3。5吋硬碟 ＝ 3.5吋硬碟")
eq(core.same("單價", "1。5", "1.5"), core.OK, "單價 1。5 ＝ 1.5")
eq(core.same("購置日期", "101．01．01", "101/01/01"), core.OK, "日期 101．01．01 ＝ 101/01/01")
eq(core.same("型式", "V20", "V2.0"), core.CHECK, "漏讀「.」是需確認：V20／V2.0")
eq(core.same("型式", "V2,0", "V2.0"), core.CHECK, "「.」讀成「,」是需確認：V2,0／V2.0")
eq(core.same("型式", "V2.1", "V2.0"), core.DIFF, "數字不同還是不一致：V2.1 ≠ V2.0")

section("辨識多出來的空白（中文旁邊、括號裡面）")
eq(core.tidy_spaces("( 周鑫 ) ABC-123"), "(周鑫) ABC-123", "括號裡、中文旁的空白拿掉")
eq(core.tidy_spaces("95 冷氣機"), "95冷氣機", "數字和中文之間的空白拿掉")
eq(core.tidy_spaces("HP LaserJet 1020"), "HP LaserJet 1020", "英文字之間的空白保留")
eq(core.tidy_values({"名稱": "95 冷氣機", "分號": "0000123 一 0000125"}), {"名稱": "95冷氣機", "分號": "0000123 一 0000125"},
   "分號不動（靠空白判斷漏讀的符號）")
import json as _json, tempfile as _tf
_p = Path(_tf.mkdtemp()) / "紀錄.json"
_p.write_text(_json.dumps({"fields": {"a.pdf|1|型式|( 周鑫)ABC|None|(周鑫)ABC": "t"}}), encoding="utf-8")
_ov = core.Overrides(_p)
_d = (core.FormResult("a.pdf", 1, ok=True, values={}), None, "型式", "(周鑫)ABC", None, None, None, "(周鑫)ABC")
check(_ov.has_field(_d), "以前（有空白時）標的欄位無異常還對得上")
_ov.set_field(_d, False)
check(not _ov.has_field(_d) and not _ov.fields, "取消也取消得掉")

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

section("財產、物品清冊一起選：登錄清單一次只列一種")
mixed = [(forms2[0], None, "一致", ""), (forms2[2], None, "一致", "")]  # 123 是財產、999 是物品
ov2 = core.Overrides(w / "混合清冊_人工確認紀錄.json")
text, inc, skip, kind = core.registration_list(mixed, reg, ov2)
eq((text.split("\n"), kind), (["#PTOOL財產報廢", "123456789 123", "#變賣收入 123456789 123 89"], "財產"), "先列一種（一樣多時列先出現的財產）")
eq(len(skip), 1, "物品的那一頁沒列入")
has(skip[0][1], "這是物品，這次的清單是財產", "說明為什麼沒列入")
has(skip[0][1], "再按一次「複製登錄清單」", "說明怎麼登錄另一種")
core.apply_reg_results(forms2, [("123456789", "123", False, "")], ov2)  # 財產登錄完、貼回結果
text, inc, skip, kind = core.registration_list(mixed, reg, ov2)
eq((text.split("\n"), kind), (["#PTOOL物品報廢", "123456789 999", "#變賣收入 123456789 999 89"], "物品"), "再複製一次就是物品")

finish()
