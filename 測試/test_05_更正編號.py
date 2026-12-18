"""更正編號／分號（開畫面）：更正後重新查清冊和殘值處理清冊（所有欄位一起更新）、分號前面的 0 不影響、
值沒改按確定也記成人工確認（不再猜別的編號）、還原成辨識值。假清冊的 124 名稱、單價和 123 不同。只用假資料。"""
from 共用 import UI, check, eq, finish, has, section

u = UI("05_更正編號", register_override={"124": {"財產名稱": "ZZZ名稱", "帳面價值": 5000}})
app = u.app


def r1(u):
    section("第一輪：更正成 124，清冊資料跟著換")
    u.select(0)
    eq(u.field("名稱")[3], "AAA", "更正前清冊名稱是 123 的 AAA")
    u.correct(0, sub="124")
    u.select(0)
    eq(u.rows()[0][2], "123456789-124", "清單顯示更正後的編號")
    eq(u.field("名稱")[3], "ZZZ名稱", "清冊名稱改成 124 的")
    eq(u.field("單價")[3], "5,000", "清冊單價改成 124 的")
    eq(u.field("名稱")[4], "不一致", "名稱和需求單不同 → 不一致")
    u.start(False, r2)


def r2(u):
    section("第二輪：殘值處理清冊只有 123，不會用 123 的資料代替")
    u.select(0)
    has(u.rows()[0][4], "殘值處理清冊上沒有", "殘值處理清冊沒有 124")
    eq(u.rows()[0][3], "不一致", "殘值處理清冊沒有 → 不一致")
    eq(u.field("編號")[3], "123456789", "編號列的清冊值是 124 那筆的")
    u.correct(0, sub="123")
    u.select(0)
    eq(u.rows()[0][3], "一致", "改回 123（殘值處理清冊是 0000123）→ 一致")

    section("值沒改按確定＝人工確認")
    u.correct(0)
    f = app.results[0][0][0]
    check(app.ov.correction(f) and f.locked, "記成人工確認的編號", app.ov.correction(f))
    u.select(0)
    has(u.field("編號")[5], "已人工確認", "編號欄說明寫已人工確認")
    u.correct(0, button="還原成辨識值")
    f = app.results[0][0][0]
    check(not app.ov.correction(f) and not f.locked, "還原成辨識值後取消人工確認")
    u.close()


u.run(lambda u: u.start(True, r1))
finish()
