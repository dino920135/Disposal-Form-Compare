"""選檔案（開畫面）：需求單掃描、清冊一次處理一個檔案。起步卡按「選擇檔案…」選 PDF、Excel，
顯示檔名、清冊讀好筆數；選過的檔案記在介面設定，下次沿用；沒選就按開始檢查時直接跳出選檔視窗。只用假資料。"""
import json
import shutil

from 共用 import FORMS_PDF, HARD_PDF, UI, check, core, eq, finish, has, real, section

u = UI("13_選檔", forms=(FORMS_PDF, HARD_PDF))
app = u.app
ui = u.ui
picked = []
answer = {}


def fake_open(*a, **k):
    picked.append(k.get("title", ""))
    return answer.pop("next", "")


ui.filedialog.askopenfilename = fake_open
# 另一個資料夾裡的檔案（不是程式旁的預設資料夾）
other = u.w / "別的地方"
other.mkdir()
shutil.copy(FORMS_PDF, other / "這次的需求單.pdf")
shutil.copy(next((u.w / "清冊").iterdir()), other / "這次的清冊.xlsx")


def s0(u):
    section("操作導覽")
    check(not app._tour_on(), "導覽看過（介面設定記著）就不自動出現")
    u.click(app.btn_tour)
    check(app._tour_on() and app._tour["box"].winfo_ismapped(), "按「看操作導覽」出現導覽卡")
    has(app._tour["n"].cget("text"), "1 / 8", "第 1 步")
    check(not app.btn_tour_prev.winfo_ismapped(), "第 1 步沒有「上一步」")
    real.key(app, "Right", ms=300)
    has(app._tour["n"].cget("text"), "2 / 8", "按 → 下一步")
    ring = app._tour["ring"][0]
    tx = app.btn_choose_forms.winfo_rootx()
    check(ring.winfo_rootx() <= tx and abs(ring.winfo_rooty() - app.btn_choose_forms.winfo_rooty()) < 10,
          "藍框框住「選擇檔案…」", (ring.winfo_rootx(), ring.winfo_rooty(), tx, app.btn_choose_forms.winfo_rooty()))
    u.click(app.btn_tour_prev)
    has(app._tour["n"].cget("text"), "1 / 8", "按「上一步」")
    for _ in range(7):
        u.click(app.btn_tour_next)
        u.pump(300)
    eq(app.btn_tour_next.cget("text"), "完成 ✓", "最後一步是「完成」")
    u.click(app.btn_tour_next)
    check(not app._tour_on(), "按完成就關掉")
    u.click(app.btn_tour)
    real.key(app, "Escape", ms=200)
    check(not app._tour_on(), "Esc 結束導覽")
    s1(u)


def s1(u):
    section("起步卡選檔案")
    check(app.btn_choose_forms.winfo_ismapped(), "起步卡有「選擇檔案…」")
    answer["next"] = str(other / "這次的需求單.pdf")
    u.click(app.btn_choose_forms)
    has(picked[-1], "需求單", "開的是選需求單的視窗")
    eq(app.var_forms.get(), str(other / "這次的需求單.pdf"), "記下選的 PDF")
    has(app._sc_n[0].cget("text"), "這次的需求單.pdf", "起步卡顯示檔名")
    answer["next"] = str(other / "這次的清冊.xlsx")
    u.click(app.btn_choose_register)
    has(picked[-1], "清冊", "開的是選清冊的視窗")
    u.wait(lambda: "這次的清冊.xlsx，已載入" in app._sc_n[1].cget("text"), s2, "清冊讀好")


def s2(u):
    has(app._sc_n[1].cget("text"), "這次的清冊.xlsx，已載入 3 筆", "清冊顯示檔名和筆數")
    saved = json.loads((core.HERE / ui.LAYOUT_FILE).read_text(encoding="utf-8")).get("inputs", {})
    saved = {k: saved[k] for k in ("forms", "register")}
    eq(saved, {"forms": str(other / "這次的需求單.pdf"), "register": str(other / "這次的清冊.xlsx")}, "記在介面設定，下次沿用")
    u.start(True, s3)


def s3(u):
    section("只處理選的那一個檔案")
    eq(sorted({app.results[i][0][0].file for i in app.results}), ["這次的需求單.pdf"], "只辨識選的 PDF（資料夾裡另外兩個不算）")
    eq(len(app.results), 3, "3 頁")
    section("沒選檔案就按開始：直接跳出選檔視窗")
    app.var_forms.set(str(u.w / "空資料夾"))
    n = len(picked)
    app.start(True)  # 選檔視窗按取消
    eq(len(picked), n + 1, "跳出選需求單的視窗")
    eq(len(app.results), 3, "按取消就不開始")
    section("一次只讀一種清冊")
    reg_dir = u.w / "清冊"
    shutil.copy(next(reg_dir.iterdir()), reg_dir / "另一種清冊.xlsx")  # 資料夾裡財產、物品清冊都在
    app.var_forms.set(str(other / "這次的需求單.pdf"))
    app.var_register.set(str(reg_dir))
    u.wait(lambda: "請選一個" in app._sc_n[1].cget("text"), s4, "清冊資料夾有兩個")


def s4(u):
    has(app._sc_n[1].cget("text"), "資料夾裡有 2 個清冊，請選一個", "資料夾裡有兩個清冊：不讀，要先選一個")
    eq(app._register_files(), [], "不會兩個一起讀")
    n = len(picked)
    app.start(True)
    eq(len(picked), n + 1, "按開始檢查直接跳出選清冊的視窗")
    has(picked[-1], "清冊", "選清冊")
    u.close()


u.run(s0)
finish()
