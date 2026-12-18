"""防抖（開畫面）：亂按、按住不放時同一個動作只算一次。連點兩下按鈕只做一次；快捷鍵連按兩下只算一次；
按住不放（系統自動重複）只算一次；隔一下再按就正常。只用假資料。"""
from 共用 import UI, check, eq, finish, real, section

u = UI("14_防抖")
app = u.app
ui = u.ui
hits = []


def s1(u):
    section("按鈕連點兩下")
    b = ui.ttk.Button(app.start_card, text="測試按鈕", command=lambda: hits.append("btn"))
    b.place(x=10, y=10)
    u.pump(200)
    u.click(b, double=True)
    eq(hits.count("btn"), 1, "連點兩下只做一次")
    u.pump(400)
    u.click(b)
    eq(hits.count("btn"), 2, "隔一下再點就正常")
    b.destroy()
    u.start(True, s2)


def s2(u):
    section("快捷鍵連按、按住不放")
    app.goto_pending = lambda d=1: hits.append(("F3", d))  # F3 跳下一筆待處理：只數次數
    app.focus_force()
    u.pump(300)
    real.key(app, "F3", ms=0)
    real.key(app, "F3", ms=150)
    eq(hits.count(("F3", 1)), 1, "連按兩下 F3 只算一次")
    u.pump(400)
    real._keydown("F3")  # 按住不放：系統會一直送「按下」
    for _ in range(4):
        u.pump(120)
        real._keydown("F3")
    real._keyup("F3")
    u.pump(200)
    eq(hits.count(("F3", 1)), 2, "按住不放只算一次")
    u.pump(400)
    real.key(app, "F3", ms=200)
    eq(hits.count(("F3", 1)), 3, "放開、隔一下再按就正常")
    check(not app._held, "放開後沒有記成還按著")
    u.close()


u.run(s1)
finish()
