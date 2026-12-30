"""這批的資訊（類別、案名、單號）與財產的單價（開畫面）：
財產清冊的單價看「列帳價值」（折舊前，不看帳面價值），物品清冊看「帳面價值」；類別自動判斷／手動指定；
起步卡、步驟面板的「這批：…」、對話框；步驟說明跟著類別換；登錄清單照指定的類別；
報表檔名、總覽帶案名；第二輪單號自動填入、不是這批的單號提醒；查當時單號去掉這批自己的單號；
開始新的一批清空。只用假資料。"""
import json

from openpyxl import Workbook, load_workbook

from 共用 import UI, check, core, eq, finish, has, section

u = UI("27_這批的資訊")
app = u.app


def layout_batch():
    return json.loads(core.data_path(core.LAYOUT_FILE).read_text(encoding="utf-8")).get("batch")


def r0(u):
    section("財產清冊的單價看列帳價值")
    reg = core.read_register(next((u.w / "清冊").glob("*.xlsx")))
    eq([(it.kind, it.values.get("單價")) for it in reg[:1]], [("財產", "8888")], "財產：用列帳價值 8888，不用帳面價值 1234")
    wb = Workbook()
    ws = wb.active
    ws.append(["物品編號", "分號", "物品名稱", "帳面價值", "單價", "資料狀態"])
    ws.append(["501030101B", "1", "椅子", 10, 500, "現存"])
    wb.save(u.w / "假物品清冊_比對用.xlsx")
    it = core.read_register(u.w / "假物品清冊_比對用.xlsx")[0]
    eq((it.kind, it.values.get("單價")), ("物品", "10"), "物品：用帳面價值（有單價欄也一樣）")

    section("單號、報表檔名")
    eq(core.split_doc_nos("1151210001、1151210002 1151210003"), ["1151210001", "1151210002", "1151210003"], "單號可以寫好幾個")
    eq(core.drop_own_docs("A1、B2", "舊案、新案", "", "B2"), ("A1", "舊案", ""), "查到的單號去掉這批自己的")
    eq(core.drop_own_docs("B2", "新案", "", "B2"), ("", "", "只查到這批自己的單號，沒有以前的減損單"), "只查到自己的")
    eq(core.drop_own_docs("A1", "舊案", "", ""), ("A1", "舊案", ""), "沒填單號就不動")
    name = core.default_report_path(True, "115年 第1批/財產").name
    check(name.startswith("第一輪檢查_115年_第1批_財產_"), "報表檔名帶案名（不能用的字換成 _）", name)

    section("起步卡")
    check(app._start_shown and app.cb_kind_start.winfo_ismapped() and app.ent_case_start.winfo_ismapped(),
          "起步卡有類別、案名")
    eq(app.var_kind.get(), "自動判斷", "類別預設自動判斷")
    app.var_case.set("測試案")
    u.wait(lambda: "財產（自動）｜測試案" in app.lbl_batch.cget("text"), r0b, "清冊載入後判斷出財產")


def r0b(u):
    has(app.lbl_batch.cget("text"), "財產（自動）｜測試案", "步驟面板：這批：財產（自動）｜測試案")
    u.pump(600)  # 打字停下來才存
    eq(layout_batch(), {"kind": "", "name": "測試案", "no": ""}, "記在介面設定（下次打開沿用）")
    u.start(True, r1)


def r1(u):
    section("第一輪：報表、步驟說明")
    check(app.report and "測試案" in app.report.name, "報表檔名有案名", app.report)
    ws = load_workbook(app.report)["總覽"]
    eq([(ws.cell(i, 1).value, ws.cell(i, 2).value) for i in (1, 2)], [("案名", "測試案"), ("類別", "財產")],
       "總覽最上面是案名、類別")
    has(app.step_hint(1), "財產帳務異動登錄", "② 說明：財產帳務異動登錄")
    has(app.step_hint(2), "財產管理 › 異動單列表", "③ 說明：財產管理")
    u.select(1)
    u.click(app.btn_fixed)
    has(u.card(1), "可登錄 1 頁", "自動判斷：可登錄 1 頁")

    section("類別改成物品")
    app.var_kind.set("物品")
    app._batch_changed()
    has(app.lbl_batch.cget("text"), "物品｜測試案", "摘要改成物品")
    has(app.step_hint(1), "物品帳務異動登錄", "② 說明跟著換")
    has(u.card(1), "可登錄 0 頁", "清冊上是財產：一頁都不能登錄")
    _text, inc, skipped, kind = core.registration_list([r for r, _ in app._all_eff()], app.final[3], app.ov, "物品")
    eq((len(inc), kind), (0, "物品"), "登錄清單照指定的類別")
    check(any("這批設定的類別是物品" in why for _r, why in skipped), "沒列入的說明：這批設定的類別是物品",
          [why for _r, why in skipped])
    check(app.dirty, "報表要更新（案名、類別在報表裡）")

    section("對話框")
    n = len(u.dialogs())
    dlg = app.open_batch_dialog()
    u.pump(200)
    eq(len(u.dialogs()), n + 1, "打開「這批的資訊」")
    eq(sorted(app._batch_widgets), ["單號", "案名", "類別"], "有類別、案名、單號")
    app.var_kind.set("自動判斷")
    u.button(dlg, "完成").invoke()
    u.pump(200)
    eq(len(u.dialogs()), n, "按完成關掉")
    has(app.lbl_batch.cget("text"), "財產（自動）", "改回自動判斷")
    eq(layout_batch()["kind"], "", "介面設定也改回自動")
    u.start(False, r2)


def doc_probs():
    """自我檢查裡和單號有關的（假減損單本身還有一筆總價不對的）。"""
    return [m for _it, m in app.final[2] if "單號" in m]


def r2(u):
    section("第二輪：單號")
    eq(app.var_docno.get(), "1151210001", "單號空著：從殘值處理清冊填入")
    has(app.lbl_prog.cget("text"), "單號 1151210001 已從殘值處理清冊填入", "完成訊息有說")
    has(app.lbl_batch.cget("text"), "單號 1151210001", "摘要顯示單號")
    eq(doc_probs(), [], "單號相同：自我檢查沒有單號的問題")
    base = len(app.final[2])
    app.var_docno.set("1159999999")
    app._batch_changed()
    probs = doc_probs()
    check(len(probs) == 1 and "不是這批的單號" in probs[0], "單號不同：自我檢查提醒選錯檔案", probs)
    eq(app.nb.tab(2, "text"), f"殘值處理清冊自我檢查（{base + 1}）", "分頁標題多 1 筆")
    app.var_docno.set("1159999999、1151210001")
    app._batch_changed()
    eq(doc_probs(), [], "單號寫好幾個，其中一個對：不提醒")
    app.write_report()
    ws = load_workbook(app.report)["總覽"]
    eq(ws.cell(3, 1).value, "單號", "總覽有單號")

    section("開始新的一批：清空")
    app.new_batch()
    u.pump(300)
    eq((app.var_kind.get(), app.var_case.get(), app.var_docno.get()), ("自動判斷", "", ""), "類別、案名、單號清空")
    eq(layout_batch(), {"kind": "", "name": "", "no": ""}, "介面設定也清空")
    u.close()


u.run(r0)
finish()
