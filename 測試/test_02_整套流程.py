"""整套流程（開畫面）：① 第一輪 → 更正分號、勾已修改 → ② 複製登錄清單、貼回登錄結果 → ④ 第二輪。
另外：書籤勾不上（待確認）的也標成無法登錄，抽除後不再列入。只用假資料。"""
from 共用 import UI, check, core, eq, finish, has, section, walk

u = UI("02_整套流程")
app = u.app


def r1(u):
    section("① 第一輪檢查")
    eq(u.results(), ["一致", "不一致", "已減損"], "結果：一致、不一致（填錯）、已減損（清冊已減損）")
    has(u.card(0), "完成", "①卡片顯示完成")
    check(app.report and app.report.exists(), "產生第一輪報表")

    section("更正分號、勾已修改")
    u.correct(2, sub="124")
    eq(u.rows()[2][2:4], ("123456789-124", "一致"), "第3頁更正成 124 後一致")
    u.select(1)
    u.click(app.btn_fixed)
    eq(u.rows()[1][3], "已修改", "第2頁勾已修改")
    eq(u.rows()[1][0], "☑", "清單上的已修改欄打勾")

    section("② 複製登錄清單、貼回登錄結果")
    u.step(1)
    desc = app.step_hint(1).replace("\xa0", " ")
    check(desc.startswith("a. 按「複製登錄清單」") and "\nd. " in desc, "② 的步驟說明有小步驟 a～d", desc)
    check(app._hint_win is None, "步驟說明一開始沒有彈出（不佔畫面）", app._layout.get("hint_open"))
    u.click(app.panels[1]["hint"])
    u.pump(300)
    check(app._hint_win is not None and app._hint_win.winfo_ismapped(), "按「ⓘ 步驟說明」：彈出小視窗", app._hint_win)
    has(app._hint_body.cget("text"), "複製登錄清單", "彈出的是 ② 的說明")
    u.step(2)
    u.pump(300)
    check(app._hint_win is not None and app._hint_step == 2 and "異動單列表" in app._hint_body.cget("text"),
          "開著的時候換到 ③：說明跟著換", app._hint_body.cget("text") if app._hint_win else None)
    u.click(app.panels[2]["hint"])
    u.pump(300)
    check(app._hint_win is None and app._layout.get("hint_open") is False, "再按一次關掉，並記住不要自動開", app._layout.get("hint_open"))
    u.step(1)
    u.pump(300)
    check(app._hint_win is None, "關掉後換步驟也不會再跳出來")
    u.click(app.btn_copy)
    eq(app.clipboard_get(), "#PTOOL財產報廢\n123456789 123-124\n#變賣收入 123456789 123-124 89", "剪貼簿是登錄清單（重複的只列一次、連續分號合併）")
    d = u.dialogs()[-1]
    labels_txt = [w.cget("text") for w in walk(d) if isinstance(w, u.ui.ttk.Label)]
    check("已複製，請至「財產帳務異動登錄」" in labels_txt, "彈窗寫「已複製，請至財產帳務異動登錄」", labels_txt[:2])
    u.close_dialogs()
    u.paste_results("#PTOOL報廢結果\n123456789\t123\t成功\t\n123456789\t124\t失敗\t系統查無此財產")
    eq(u.results(), ["一致", "已修改", "無法登錄"], "登錄失敗的第3頁變成無法登錄")
    has(u.rows()[0][4], "【已登錄】", "登錄成功的頁顯示已登錄")
    eq(u.chips()["無法登錄"], 1, "統計：無法登錄 1")
    has(u.card(1), "已登錄 2 頁", "②卡片顯示已登錄頁數")
    u.start(False, r2)


def r2(u):
    section("④ 第二輪比對（沿用第一輪的辨識和標記）")
    eq(u.results(), ["一致", "已修改", "無法登錄"], "第二輪結果")
    has(u.card(4), "完成：2 頁都沒問題 ✓（另有無法登錄 1 頁）", "⑤卡片")
    has(app.lbl_prog.cget("text"), "3 頁沿用辨識", "不重新辨識")
    check(app.report.name.startswith("比對結果_"), "產生第二輪報表", app.report.name)
    eq(app.report.parent.name, "報表", "報表放在「報表」資料夾")
    eq(sorted(p.name for p in core.HERE.iterdir() if p.is_file()), [], "程式旁沒有散落的檔案")
    check(not app.chip_un.winfo_ismapped(), "都對到時不顯示「殘值處理清冊未對應」")

    section("殘值處理清冊有品項沒對到：要查明，不能顯示沒問題")
    for i in (0, 1):  # 抽掉第 1、2 頁（都是 123）→ 殘值處理清冊上的 123 沒有對到的頁
        u.select(i)
        u.click(app.btn_exclude)
    eq(u.results()[:2], ["已抽除", "已抽除"], "抽掉第 1、2 頁")
    check(app.chip_un.winfo_ismapped() and "未對應 1" in app.chip_un.cget("text"), "統計列出現紅色「殘值處理清冊未對應 1」",
          app.chip_un.cget("text"))
    has(u.card(4), "殘值處理清冊未對應 1 筆，要查明", "⑤卡片寫要查明")
    check("都沒問題" not in u.card(4), "⑤卡片不寫都沒問題", u.card(4))
    eq(app.steps[4]["sub"].cget("text"), "要審核", "步驟條寫要審核")
    has(app.nb.tab(1, "text"), "⚠", "分頁名稱加 ⚠")
    eq(app.btn_next.cget("text"), "看殘值處理清冊未對應 ▶", "下一筆按鈕改成看未對應")
    u.click(app.btn_next)
    eq(app.nb.index(app.nb.select()), 1, "按了切到「殘值處理清冊未對應」分頁")
    u.tab(0)
    for i in (0, 1):
        u.select(i)
        u.click(app.btn_exclude)
    check(not app.chip_un.winfo_ismapped(), "恢復後「未對應」消失")
    u.close()


u.run(lambda u: u.start(True, r1))

section("書籤勾不上（待確認）")
u = UI("02_整套流程_勾不上")
app = u.app


def stuck(u):
    u.paste_results("#PTOOL報廢結果\n123456789\t123\t待確認\t勾不上，已跳過（可能已經處理過），請到系統確認\n"
                    "123456789\t999\t失敗\t搜尋結果是空的\n123456789\t555\t待確認\t勾不上，已跳過")
    eq(u.results(), ["無法登錄"] * 3, "勾不上的和失敗的都標成無法登錄")
    has(u.rows()[0][4], "勾不上", "說明寫勾不上")
    has(u.rows()[2][4], "搜尋結果是空的", "失敗的說明保留原因")
    has(u.last_msg(), "其中 2 筆是書籤勾不上", "匯入訊息說明勾不上的筆數")
    has(u.last_msg(), "有 1 筆在需求單中找不到對應的頁面", "對不到的也有說明")
    u.select(0)
    u.right_click_row(0, "抽除此頁")
    eq(u.results()[0], "已抽除", "確認處理過的抽除")
    u.close()


u.run(lambda u: u.start(True, stuck))
finish()
