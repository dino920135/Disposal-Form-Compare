"""整套流程（開畫面）：① 第一輪 → 更正分號、勾已修改 → ② 複製登錄清單、貼回登錄結果 → ④ 第二輪。
另外：書籤勾不上（待確認）的也標成無法登錄，抽除後不再列入。只用假資料。"""
from 共用 import UI, check, eq, finish, has, section, walk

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
    desc = app.panels[1]["desc"]
    check(desc.winfo_ismapped() and desc.cget("text").startswith("a. 按「複製登錄清單」") and "\nd. " in desc.cget("text"),
          "點上方「登錄系統」：下面列出小步驟 a～d", desc.cget("text"))
    u.click(app.btn_copy)
    eq(app.clipboard_get(), "#PTOOL財產報廢\n123456789 123-124", "剪貼簿是登錄清單（重複的只列一次、連續分號合併）")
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
