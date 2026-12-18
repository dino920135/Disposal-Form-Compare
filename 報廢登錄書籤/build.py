"""把 scrap.js 壓成一行 javascript: 書籤，輸出 bookmarklet.txt、安裝書籤.html。用法：python build.py
（和「財產／物品移動」書籤分開；壓縮規則相同）
"""
import html
import re
from pathlib import Path
from urllib.parse import unquote

HERE = Path(__file__).resolve().parent


def minify(src: str) -> str:
    src = re.sub(r"/\*.*?\*/", " ", src, flags=re.S)  # scrap.js 只用 /* */ 註解，字串裡也沒有 /*
    lines = [ln.strip() for ln in src.splitlines()]
    return " ".join(ln for ln in lines if ln)


def bookmarklet(src: str) -> str:
    # % 和 # 在網址裡有特殊意義，先編碼，避免瀏覽器把書籤截斷
    return "javascript:" + minify(src).replace("%", "%25").replace("#", "%23")


PAGE = """<!DOCTYPE html>
<html lang="zh-Hant"><head><meta charset="utf-8"><title>安裝：報廢批次登錄書籤</title>
<style>
body{{margin:0;background:#EDF1F6;color:#1D2633;font:15px/1.75 "Microsoft JhengHei UI","Microsoft JhengHei","PingFang TC","Noto Sans TC",sans-serif}}
main{{max-width:820px;margin:32px auto;padding:0 16px}}
section{{background:#fff;border:1px solid #DCE2EA;border-radius:16px;padding:20px 28px;margin:0 0 16px;box-shadow:0 1px 3px rgba(29,38,51,.06),0 6px 18px rgba(29,38,51,.05)}}
h2{{margin:0 0 4px;font-size:22px}} h3{{margin:0 0 6px;font-size:17px}} p,li{{color:#1D2633}} .sub{{color:#5A6676}}
ol{{padding-left:22px;margin:0}} li{{margin:2px 0}} b{{color:#1D2633}}
a.bm{{display:inline-block;padding:8px 18px;color:#fff;font-weight:700;text-decoration:none;border-radius:10px;border:1px solid #2F4FA8;
background:linear-gradient(#5677D6,#3B5FC4 55%,#3456B8);box-shadow:0 2px 0 #2B4794,0 4px 10px rgba(59,95,196,.35)}}
a.bm:hover{{background:linear-gradient(#6584DC,#4467CB 55%,#3A5DC0)}}
textarea{{width:100%;height:120px;box-sizing:border-box;font:12px Consolas,monospace;color:#1D2633;background:#F4F6FA;border:1px solid #DCE2EA;border-radius:10px;padding:8px 10px}}
textarea:focus{{outline:none;border-color:#3B5FC4;box-shadow:0 0 0 3px rgba(59,95,196,.15)}}
.note{{color:#5A6676;font-size:13px;text-align:center}}
</style></head><body><main>
<section>
<h2>安裝「報廢批次登錄」書籤</h2>
<p class="sub">這是報廢（減損）專用的書籤，和「財產／物品移動」書籤是分開的，兩個可以同時放在書籤列上。</p>
<p><b>方法一</b>：按 Ctrl+Shift+B 顯示書籤列，把下面的<b>藍色按鈕</b>拖到書籤列上。</p>
<p><a class="bm" href="{href}">報廢批次登錄</a></p>
<p><b>方法二</b>：在書籤列按右鍵 →「新增網頁」，名稱填「報廢批次登錄」，網址貼上下面整段（點一下框就會全選）。</p>
<textarea readonly onclick="this.select()">{text}</textarea>
</section>
<section>
<h3>使用方法</h3>
<ol>
<li>在「報廢需求單比對」程式做完第一輪檢查，按「<b>複製登錄清單</b>」。</li>
<li>在財產系統建好減損異動單（主檔的減損原因自己選），停在明細，<b>先不要按「新增」</b>。</li>
<li>點書籤，按「<b>從剪貼簿貼上</b>」（或在框裡按 Ctrl+V），清單會自動檢查；從下拉選單選「<b>處理方式</b>」（整批相同，例如「銷毀」）。</li>
<li>在明細按「新增」，再按書籤的「<b>開始批次登錄</b>」。每一批書籤會：選編號 → 填分號起訖 → 搜尋 → 勾選 → 按「設定異動資料」→ 選處理方式 → 確定。</li>
<li>編號找不到、搜尋結果是空的（多半是已經報廢過），那一批會標 ❌，書籤繼續做下一批。</li>
<li>勾不上的（多半是已經處理過）會記下來、跳過，不會停下來；做完會列出「請到系統搜尋確認」的編號、分號。</li>
<li>處理方式在選項裡找不到或有好幾個像的，書籤會停下來請你手動選，選好自動繼續，後面的批次也會用你選的。</li>
<li>做完按「<b>複製結果</b>」，回到比對程式：程式會自動偵測剛複製的結果，問你要不要匯入（也可以按「<b>貼上登錄結果…</b>」）。登錄不了的頁會標成「無法登錄」。</li>
<li>檢查後<b>自己</b>按「下一步」，在確認頁看過再按「完成」。</li>
</ol>
</section>
<section>
<h3>查無法登錄品項當時的殘值處理清冊單號</h3>
<ol>
<li>在比對程式的「③ 查當時單號」按「<b>複製/貼上查詢清單…</b>」（系統勾不上的和清冊上已減損的品項）。</li>
<li>到財產系統「物品管理」的異動單列表頁，切到「<b>入帳/取消入帳</b>」分頁。</li>
<li>點書籤，按「從剪貼簿貼上」，標題會變成「查當時單號」，按「<b>開始查詢</b>」。書籤每個分號查一次，只留異動類別是「減損」的單。</li>
<li>查完按「<b>複製結果</b>」，回到比對程式（會自動問要不要匯入，或在視窗裡貼上、按「匯入」）。單號和案名會寫進報表，同一張單的歸在一起。</li>
<li>書籤只會選編號、填分號、按搜尋讀結果，<b>不會</b>按入帳、查看、新增等任何按鈕。</li>
</ol>
</section>
<p class="note">書籤只在你目前開著的系統頁面裡動作，不會把資料傳到其他地方。</p>
</main></body></html>
"""


def main():
    bm = bookmarklet((HERE / "scrap.js").read_text(encoding="utf-8"))
    (HERE / "bookmarklet.txt").write_text(bm, encoding="utf-8")
    # 給 mock_scrap.html?src=min 測試用：瀏覽器實際執行的內容（網址解碼後）
    (HERE / "_test_min.js").write_text(unquote(bm[len("javascript:"):]), encoding="utf-8")
    (HERE / "安裝書籤.html").write_text(PAGE.format(href=html.escape(bm, quote=True), text=html.escape(bm)), encoding="utf-8")
    print(f"bookmarklet.txt：{len(bm)} 字；安裝書籤.html 已產生")


if __name__ == "__main__":
    main()
