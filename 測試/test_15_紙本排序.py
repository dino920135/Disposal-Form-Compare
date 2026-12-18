"""紙本排序引導（開畫面）：第二輪比對後，第 5 步「紙本排序…」一張一張提示放第幾堆、每輪怎麼疊，
照著提示在測試裡「真的」排一疊假紙，最後要和殘值處理清冊順序一樣（清冊上沒有的排最後）。
另外用很多張亂序的紙驗證排序方法（不開畫面）。只用假資料。"""
import random
import re

from 共用 import FORMS_PDF, HARD_PDF, UI, check, eq, finish, has, real, section
import 排序引導 as sorter  # noqa: E402

section("排序方法（很多張亂序，各種堆數）")
bad = 0
for _ in range(400):
    n, k = random.randint(1, 300), random.randint(2, 16)
    target = list(range(n))
    random.shuffle(target)
    plan = sorter.make_plan(list(range(n)), target, k)
    stack = list(range(n))
    for ps in plan:  # 照著做：從上面拿、放到那堆最上面，再照指定順序疊
        piles = [[] for _ in range(k)]
        for s, d in ps.deal:
            piles[d].insert(0, s)
        order = range(k) if ps.top_first else range(k - 1, -1, -1)
        stack = [s for j in order for s in piles[j]]
    bad += stack != target or len(plan) != sorter.n_passes(n, k)
eq(bad, 0, "400 次亂序都排對，輪數正確")
eq(sorter.suggest_piles(250), 10, "250 張建議 10 堆（3 輪）")
eq(sorter.suggest_piles(60), 8, "60 張建議 8 堆（2 輪）")

u = UI("15_紙本排序", forms=(FORMS_PDF, HARD_PDF))
app = u.app


def r1(u):
    u.start(False, r2)


def r2(u):
    section("第 5 步：紙本排序")
    u.step(4)
    check(app.btn_sort.winfo_ismapped(), "第二輪比對後有「紙本排序…」")
    n = len(u.dialogs())
    u.click(app.btn_sort)
    u.wait_dialog(n)
    ps = app.ps
    scan, target = ps["scan"], ps["target"]
    eq(len(scan), 6, "6 張")
    check(ps["missing"] >= 1, "有清冊上沒有的頁（排最後）", ps["missing"])
    ps["var_k"].set(2)
    app._ps_hint()
    has(ps["lbl_hint"].cget("text"), "發 3 輪", "2 堆、6 張 → 3 輪")
    u.click(ps["btn_go"])
    stack, piles, passes = list(scan), None, 0
    while True:
        if "lbl_pile" in ps and ps["lbl_pile"].winfo_exists():  # 發牌畫面：照畫面拿最上面那張放到第幾堆
            piles = piles or [[] for _ in range(2)]
            m = re.search(r"放第 (\d+) 堆", ps["lbl_pile"].cget("text"))
            sheet = stack.pop(0)
            check(app._sheet_text(sheet) == ps["lbl_sheet"].cget("text"), f"畫面上的頁碼／編號就是手上那張（{sheet}）")
            piles[int(m.group(1)) - 1].insert(0, sheet)
            real.key(ps["dlg"], "Return", ms=300)
        elif ps.get("collect_btn") is not None and ps["collect_btn"].winfo_exists():  # 疊起來：照畫面上的文字
            txt = ps["lbl_collect"].cget("text")
            order = [0, 1] if txt.find("第 1 堆放最上面") >= 0 else [1, 0]
            stack = [s for j in order for s in piles[j]]
            piles, passes = None, passes + 1
            last = "✓" in ps["collect_btn"].cget("text")
            if passes == 1:  # 剛換到「疊起來」馬上又按 Enter（例如按住不放）：不算，不會跳過疊牌
                real.key(ps["dlg"], "Return", ms=100)
                check(ps["collect_btn"].winfo_exists() and "lbl_collect" in ps and ps["lbl_collect"].winfo_exists(),
                      "剛換畫面就按 Enter 不會跳過「疊起來」")
            u.click(ps["collect_btn"])
            u.pump(300)  # 防抖：同一個鍵 0.25 秒內再按不算
            if last:
                break
        else:
            check(False, "畫面卡住")
            break
    eq(passes, 3, "發了 3 輪")
    eq(stack, target, "照提示排完，由上到下就是清冊順序")
    eq(ps["list"].size(), 6, "最後列出排好的順序")
    has(ps["list"].get("end"), "清冊上沒有", "清冊上沒有的在最後")
    u.close_dialogs()
    u.close()


u.run(lambda u: u.start(True, r1))
finish()
