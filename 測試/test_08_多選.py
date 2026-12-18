"""多選（開畫面）：清單多選後按鈕／右鍵套用到全部、有的有有的沒有時一律打開、更正編號只能一頁、
Ctrl+A、右鍵在範圍內保留多選、「無法登錄」分頁抽除整張單、一次改很多頁只存一次檔。只用假資料。"""
from 共用 import UI, check, core, eq, finish, has, section

saves = [0]
_save = core.Overrides.save


def counting_save(self):
    if self.path and not getattr(self, "_hold", 0):
        saves[0] += 1
    _save(self)


core.Overrides.save = counting_save
u = UI("08_多選", register_override={"999": {"資料狀態": "報廢中"}})  # 第3頁仍是不一致
app = u.app


def r1(u):
    section("選 3 頁")
    u.select(0, 1, 2)
    eq(app.lbl_r2.cget("text"), "已選 3 頁：", "按鈕列左邊顯示已選頁數")
    eq(str(app.btn_correct.cget("state")), "disabled", "更正編號停用")
    eq(str(app.btn_mark_field.cget("state")), "disabled", "欄位標記停用")
    check(app.btn_notreg.winfo_ismapped() and not app.btn_correct.winfo_ismapped() and not app.btn_mark_field.winfo_ismapped(),
          "底部只顯示能按的按鈕")
    saves[0] = 0
    u.click(app.btn_notreg)
    eq(u.results(), ["無法登錄"] * 3, "3 頁一起標無法登錄")
    eq(saves[0], 1, "只存 1 次檔")
    eq(app.btn_notreg.cget("text"), "↺ 取消無法登錄", "全部都是 → 按鈕變成取消")
    u.click(app.btn_notreg)
    check("無法登錄" not in u.results(), "再按一次一起取消")

    section("有的有、有的沒有")
    u.select(0)
    u.click(app.btn_notreg)
    u.select(0, 1)
    eq(app.btn_notreg.cget("text"), "✖ 無法登錄", "混合時按鈕是「無法登錄」")
    u.click(app.btn_notreg)
    eq(u.results()[:2], ["無法登錄", "無法登錄"], "按下去兩頁都變成無法登錄")
    check(u.results()[2] != "無法登錄", "沒選的第3頁不受影響")

    section("已登錄、已修改")
    u.select(0, 1, 2)
    u.click(app.btn_registered)
    check(all(app.ov.is_registered(app.results[i][0][0]) for i in range(3)), "3 頁一起已登錄")
    check("無法登錄" not in u.results(), "標已登錄時無法登錄一起取消")
    check(str(app.btn_correct.cget("state")) == "disabled" and not app.btn_correct.winfo_ismapped(),
          "多選時沒有「更正」按鈕（一次只能改一頁）")
    u.click_row(app.tree, "0")
    u.key("a", ("ctrl",))
    eq(len(app.tree.selection()), 3, "Ctrl+A 全選")
    u.click(app.btn_fixed)
    eq(u.results(), ["一致", "已修改", "已修改"], "全選勾已修改：一致的頁跳過")
    u.click(app.btn_registered)

    section("右鍵")
    app.menu.tk_popup = lambda *a: None
    u.select(0, 1)
    u.click_row(app.tree, "1", button=3)  # 真的按右鍵（選單先不顯示，只看選單內容）
    eq(app.tree.selection(), ("0", "1"), "在選取範圍內按右鍵：保留多選")
    eq(app.menu.entrycget(6, "label"), "⊘ 抽除選取的 2 頁", "選單寫出頁數")
    u.click_row(app.tree, "2", button=3)
    eq(app.tree.selection(), ("2",), "在範圍外按右鍵：只選那一頁")
    eq(app.menu.entrycget(6, "label"), "⊘ 抽除此頁", "單頁的選單文字")

    section("「無法登錄」分頁抽除整張單")
    u.select(0, 1, 2)
    u.click(app.btn_notreg)
    u.lookup_import("#PTOOL減損單號結果\n123456789\t123\tA1130001\t113/05/02\t\t113年度第一批報廢\n")
    tv = app.tree_nr
    g = tv.get_children()[0]
    eq(tv.item(g, "text"), "殘值處理清冊單號 A1130001　（2 頁）", "第一張卡片是 A1130001")
    u.tab(3)
    u.click_row(tv, g, "#0")
    u.click(u.button(app.nb, "⊘ 抽除選取的頁"))
    has(u.msgs[-1][2], "抽除選取的 2 頁", "抽除前確認頁數")
    eq(u.results(), ["已抽除", "已抽除", "無法登錄"], "那張單底下的 2 頁都抽除")
    eq(app.nb.tab(3, "text"), "無法登錄（1）", "分頁跟著更新")
    del app.menu.tk_popup  # 換回真的右鍵選單
    u.select(0, 1)
    u.right_click_row(1, "恢復選取的 2 頁")
    eq(u.results(), ["無法登錄"] * 3, "一起恢復")
    u.close()


u.run(lambda u: u.start(True, r1))
finish()
