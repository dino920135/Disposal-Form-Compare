"""報廢批次登錄書籤：先跑 build.py 壓縮，再用不顯示視窗的 Edge 開「報廢登錄書籤/mock_scrap.html」測試頁（全部是假資料）。
原始碼（scrap.js）和壓縮後（_test_min.js，瀏覽器實際執行的內容）都跑。
沒有安裝 Edge 時這個測試略過（結束碼 2）。"""
import html
import os
import re
import shutil
import subprocess
import sys
import uuid
from concurrent.futures import ThreadPoolExecutor
from urllib.parse import quote

from 共用 import OUT, P, check, finish, has, section

B = P / "報廢登錄書籤"
EDGE = next((p for p in (r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                         r"C:\Program Files\Microsoft\Edge\Application\msedge.exe") if os.path.exists(p)), None)
if not EDGE:
    print("找不到 Microsoft Edge，略過書籤測試")
    sys.exit(2)
W = OUT / "10_書籤"
shutil.rmtree(W, ignore_errors=True)
W.mkdir(parents=True)

section("壓縮書籤")
r = subprocess.run([sys.executable, str(B / "build.py")], capture_output=True, text=True, encoding="utf-8",
                   errors="replace", env={**os.environ, "PYTHONIOENCODING": "utf-8"})
check(r.returncode == 0, "build.py 成功", r.stderr[-300:])
check((B / "_test_min.js").exists() and (B / "安裝書籤.html").exists(), "產生壓縮檔和安裝頁")


def kill_profile(prof):
    """只關掉用這個測試設定檔開的 Edge。"""
    subprocess.run(["powershell", "-NoProfile", "-Command",
                    "Get-CimInstance Win32_Process -Filter \"Name='msedge.exe'\" | "
                    f"Where-Object {{ $_.CommandLine -like '*{prof}*' }} | "
                    "ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"],
                   capture_output=True)


def mock(query, timeout=150):
    prof = W / f"edge_{uuid.uuid4().hex[:8]}"
    url = (B / "mock_scrap.html").as_uri() + "?" + query
    try:
        p = subprocess.run([EDGE, "--headless=new", f"--user-data-dir={prof}", "--allow-file-access-from-files",
                            "--disable-breakpad", "--no-first-run", "--virtual-time-budget=120000", "--dump-dom", url],
                           capture_output=True, timeout=timeout)
        out = p.stdout.decode("utf-8", "replace")
    except subprocess.TimeoutExpired:
        out = "TIMEOUT"
    finally:
        kill_profile(prof)
        shutil.rmtree(prof, ignore_errors=True)
    m = re.search(r'<pre id="result">(.*?)</pre>', out, re.S)
    return html.unescape(m.group(1)) if m else out[:300]


LETTER = quote("#PTOOL財產報廢\n501030101B 834")
CASES = {
    "登錄（原始碼）": "autotest=1",
    "登錄（壓縮後）": "src=min&autotest=1",
    "物品頁": "src=min&autotest=1&kind=goods",
    "勾不上": "src=min&autotest=1&stuck=000002",
    "暫存後勾選框藏起來": "src=min&autotest=1&hiddencb=1",
    "選編號要按「>」": "src=min&autotest=1&codemode=sel",
    "選編號要雙擊": "src=min&autotest=1&codemode=dbl",
    "英文字母結尾的編號": f"src=min&autotest=1&btext={LETTER}",
    "清單類別和頁面不同": "src=min&autotest=1&wrongkind=1",
    "處理方式要手動選": "src=min&autotest=1&manual=1",
    "貼錯成移動單清單": "src=min&autotest=2",
    "查當時單號": "src=min&lookup=1&autotest=3",
    "查當時單號（不送請求）": "src=min&lookup=1&autotest=3&noxhr=1",
    "查當時單號（不在入帳分頁）": "src=min&lookup=1&autotest=3&tab=0",
}
with ThreadPoolExecutor(4) as ex:
    res = dict(zip(CASES, ex.map(mock, CASES.values())))
(W / "結果.txt").write_text("\n\n".join(f"######## {k}\n{v}" for k, v in res.items()), encoding="utf-8")

REG_OK = ["3140101-03\t1\t成功", "3140101-03\t5\t成功", "3140101-03\t50\t成功", "5010105-01\t123\t成功",
          "3140101-03\t999\t失敗\t搜尋結果是空的", "9999999-99\t1\t失敗\t「編號」清單中找不到"]


def common(name, out):
    check("TIMEOUT" not in out, f"{name}：沒有逾時")
    has(out, "ALERTS: []", f"{name}：沒有按到不該按的按鈕")


for name in ("登錄（原始碼）", "登錄（壓縮後）", "選編號要按「>」", "選編號要雙擊", "暫存後勾選框藏起來"):
    section(name)
    out = res[name]
    common(name, out)
    has(out, "沒填處理方式：MSG: 清單有問題", "沒填處理方式會提示")
    has(out, "收合鈕：−→+(收)→−(開)  字重=800 字級=22px", "右上收合鈕：大字黑色粗體，收合顯示 +、展開顯示 −")
    has(out, "這次暫存 6 筆；✅ 4 批、⚠ 0 批、⏭ 0 批、❓ 0 批、❌ 2 批", "4 批成功、2 批失敗")
    has(out, "第二次（不應重做）  已建立=6  設定次數=4", "重跑不會重做")
    for line in REG_OK:
        has(out, line, f"結果：{line.split(chr(9))[0]} {line.split(chr(9))[1]} {line.split(chr(9))[2]}")

section("物品頁")
common("物品頁", res["物品頁"])
has(res["物品頁"], "【物品】共 8 筆", "物品清單")
has(res["物品頁"], "✅ 4 批", "物品頁登錄成功")

section("勾不上")
out = res["勾不上"]
common("勾不上", out)
has(out, "⚠ 3140101-03 分號 1～3（3 筆） 勾不上分號 2", "同一批能勾的照常登錄，勾不上的標 ⚠")
has(out, "3140101-03\t2\t待確認\t勾不上", "勾不上的結果是待確認")
has(out, "設定：3140101-03/000001,3140101-03/000003", "分號 1、3 照常設定")

section("英文字母結尾的編號")
out = res["英文字母結尾的編號"]
common("字母", out)
has(out, "設定：501030101B/000834", "選到 501030101B")
check("501030101A" not in out, "沒有動到 501030101A")

section("清單類別和頁面不同")
has(res["清單類別和頁面不同"], "這是財產的頁面，但清單是物品報廢", "停下來提示")
has(res["清單類別和頁面不同"], "已建立=0", "沒有登錄任何東西")

section("處理方式要手動選")
has(res["處理方式要手動選"], "手動提示次數=1", "只有第一批請你選")
has(res["處理方式要手動選"], "5010105-01/000123 → 02 變賣", "後面的批次沿用你選的")

section("貼錯成移動單清單")
has(res["貼錯成移動單清單"], "這是移動單的清單，請改用「財產／物品移動」書籤", "移動單清單擋下來")
has(res["貼錯成移動單清單"], "多了「第二大隊 王大明」", "移動單格式擋下來")

LOOK = ["3140101-03\t7\tA1120009\t112/03/04\t\t112年度報廢", "3140101-03\t9\t\t\t有 1 張單，但不是減損（類別：移動）",
        "3140101-03\t10\t\t\t查無異動單", "501030101B\t834\tA1130001\t113/05/02\t\t113年度第一批報廢",
        "501030101B\t835\tA1130001\t113/05/02\t\t113年度第一批報廢"]
for name in ("查當時單號", "查當時單號（不送請求）"):
    section(name)
    out = res[name]
    common(name, out)
    has(out, "按鈕=開始查詢  處理方式欄看得到=false", "切成查單號模式")
    has(out, "✅ 查到 3 筆、⚠ 不是減損 1 筆、❌ 查無 1 筆、查詢失敗 1 筆", "查詢結果統計")
    has(out, "第二次（不應重查）搜尋次數增加=0", "重跑不會重查")
    for line in LOOK:
        has(out, line, f"結果：{line.split(chr(9))[0]} {line.split(chr(9))[1]}")

section("查當時單號（不在入帳分頁）")
has(res["查當時單號（不在入帳分頁）"], "請先切到「入帳/取消入帳」分頁", "提示先切分頁")
has(res["查當時單號（不在入帳分頁）"], "搜尋次數=0", "沒有開始查")

print(f"\n（測試頁的完整輸出：{W / '結果.txt'}）")
finish()
