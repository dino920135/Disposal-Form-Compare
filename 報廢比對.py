"""報廢需求單（掃描 PDF）與物品殘值處理清冊（系統產出 PDF）比對工具。

全部在本機執行：文字辨識使用 Windows 內建 OCR（繁體中文 zh-Hant-TW），不會連網。

用法：
    python 報廢比對.py                      # 使用預設資料夾（需求單掃描\、殘值處理清冊\）
    python 報廢比對.py --forms A.pdf B.pdf --ledger 殘值處理清冊.pdf --out 結果.xlsx
    python 報廢比對.py --debug              # 另存每頁的格線/欄位標示圖到 debug\，供排查
"""
from __future__ import annotations

import argparse
import asyncio
import contextlib
import copy
import datetime as dt
import difflib
import hashlib
import json
import os
import re
import shutil
import sys
import tempfile
import unicodedata
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import cv2
import numpy as np
import pdfplumber
import pymupdf
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from winrt.windows.globalization import Language
from winrt.windows.graphics.imaging import BitmapPixelFormat, SoftwareBitmap
from winrt.windows.media.ocr import OcrEngine
from winrt.windows.storage.streams import DataWriter

# 資料夾、報表、人工確認紀錄都放在程式旁邊；打包成 exe 時是 exe 所在的資料夾
HERE = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
DPI = 300

# 需求單上要讀取的欄位：欄位名稱 -> 標題格可能出現的文字（OCR 後、去掉方框與空白）
FORM_FIELDS = {
    "編號": ["編號", "物品編", "財產編"],  # 標題換行時「號」常被漏掉
    "分號": ["分號", "物品分", "財產分"],
    "名稱": ["名稱", "品名", "物品名"],
    "廠牌": ["廠牌"],
    "型式": ["型式"],
    "單價": ["單價"],
    "購置日期": ["購置日期", "購置"],
    "入帳日期": ["入帳日期", "入帳"],  # 殘值處理清冊沒有，和清冊比對
}

# ---------------------------------------------------------------- 正規化


# 長得像「-」的字一律當成「-」：全形－、各種破折號（‐‑‒–—―）、減號 −、軟連字號、
# 日文長音 ー／ｰ、小型與全形連字號 ﹘﹣－、框線 ─━、橫筆 ㇐ 等（辨識結果和系統 PDF、清冊常混用）
_DASHES = "­‐‑‒–—―⁃−─━⎯⸺⸻" \
          "ー㇐﹘﹣－ｰ"
_DASH_RE = re.compile(f"[{_DASHES}]")
# 國字「一」（或注音「ㄧ」）夾在英文字母或數字中間（AB一123、3140101一03），是「-」被辨識成國字
_ONE_AS_DASH = re.compile(r"(?<=[0-9A-Za-z])[一ㄧ](?=[0-9A-Za-z])")
# 比較兩個值時：其他字都一樣、只差在「一」和「-」的，也算相同（例如「桌子一張」和「桌子-張」）
_ONE_DASH_EQ = str.maketrans({"一": "-", "ㄧ": "-"})


# 長得像「.」的字一律當成「.」（全形．、小型﹒ NFKC 就會變半形；這些不會）：
# 句號。｡、間隔號‧·・･、圓點•∙⋅（手寫的小數點、型號裡的點常被辨識成這些）
_DOT_MAP = str.maketrans({c: "." for c in "。｡‧·・･•∙⋅"})


def norm_dash(s: str) -> str:
    """把各種「-」統一成半形 -（先做 NFKC，全形英數字才會變半形）。"""
    return _ONE_AS_DASH.sub("-", _DASH_RE.sub("-", s))


def norm_text(s: str | None) -> str:
    """文字欄位比較用：全形轉半形、各種「-」「.」統一、去空白、英文轉大寫。"""
    s = norm_dash(unicodedata.normalize("NFKC", s or "").translate(_DOT_MAP))
    return re.sub(r"\s+", "", s).upper()


_DIGIT_FIX = str.maketrans({"O": "0", "o": "0", "Q": "0", "D": "0", "I": "1", "l": "1", "|": "1", "i": "1"})


# 辨識常把數字讀成長得像的字母（0→O/Q/D、1→I/l）
_CODE_CONFUSE = str.maketrans({"O": "0", "Q": "0", "D": "0", "I": "1", "L": "1"})


def _fix_code_run(m):
    """一段連續的「數字＋像數字的字母」：有真的數字才修正；最後一個字母保留（物品編號結尾的英文字母，例如 501030101B）。"""
    run = m.group()
    if not re.search(r"\d", run):
        return run
    if run[-1] in "OQDIL":
        return run[:-1].translate(_CODE_CONFUSE) + run[-1]
    return run.translate(_CODE_CONFUSE)


def norm_code(s: str | None) -> str:
    """編號/分號：保留數字、英文字母、連字號（物品編號可能以字母結尾：501030101A 和 501030101B 是不同的品項，
    使用者回報以前字母被去掉，兩件被當成同一件、撈到別件的清冊資料）。
    各種「-」和 ~ 都當成 -；數字中間被讀成 O、l 的改回 0、1，結尾的字母保留。"""
    s = norm_dash(unicodedata.normalize("NFKC", s or "")).upper().replace("~", "-").replace("|", "1")
    s = re.sub(r"[^0-9A-Z-]", "", s)
    return re.sub(r"[0-9OQDIL]+", _fix_code_run, s).strip("-")


def parse_number(s: str | None):
    s = unicodedata.normalize("NFKC", s or "").translate(_DOT_MAP).translate(_DIGIT_FIX)
    s = re.sub(r"[,\s元$]", "", s)
    m = re.search(r"-?\d+(\.\d+)?", s)
    return float(m.group()) if m else None


def parse_date(s: str | None):
    s = unicodedata.normalize("NFKC", s or "").translate(_DIGIT_FIX)
    m = re.search(r"(\d{2,4})\D+(\d{1,2})\D+(\d{1,2})", s)
    if not m:
        m = re.fullmatch(r"\s*(\d{2,3})(\d{2})(\d{2})\s*", re.sub(r"\D", "", s) or "x")
    if not m:
        return None
    y, mo, d = (int(g) for g in m.groups())
    if y > 1911:  # 西元轉民國
        y -= 1911
    return (y, mo, d)


def fmt_date(t):
    return f"{t[0]:03d}/{t[1]:02d}/{t[2]:02d}" if t else ""


def fmt_num(v):
    if v is None:
        return ""
    return f"{int(v):,}" if float(v).is_integer() else f"{v:,}"


# ---------------------------------------------------------------- 殘值處理清冊


@dataclass
class LedgerItem:
    file: str
    page: int
    doc_no: str
    item_id: str
    sub_no: str
    name: str
    brand_model: str
    name_cell: str
    buy_date: str
    qty: str
    unit_price: str
    total: str
    matched_by: list = field(default_factory=list)

    @property
    def key(self):
        return f"{self.item_id}-{self.sub_no}"

    @property
    def mkey(self):  # 比對用：分號前面的 0 不算
        return match_key(self.item_id, self.sub_no)


# 殘值處理清冊的「編號-分號」：物品寫「-」，財產寫「/」（999999999/0000123）；編號本身可以有「-」，最後一段是分號
_LEDGER_CODE = re.compile(r"([0-9A-Za-z][0-9A-Za-z-]*)[/-](\d+)")
# 沒有標題列時的欄位位置（物品殘值處理清冊：物品性質｜編號-分號/名稱/廠牌型式｜購置日期｜數量｜單價｜總價）：(欄, 格子裡第幾行)
_LEDGER_DEFAULT_COLS = {"code": (1, 0), "date": (2, 0), "qty": (3, 0), "unit": (4, 0), "total": (5, 0)}


def _cell_lines(c):
    return [ln.strip() for ln in (c or "").split("\n") if ln.strip()]


def _ledger_cols(row):
    """標題列 → 每個欄位在 (第幾欄, 格子裡第幾行)；不是標題列回傳 None。
    財產、物品的殘值處理清冊排法不同，所以照標題找，不照固定位置。財產的一格疊好幾個值
    （「報廢…價值／列帳價值／帳面價值 (單價)」「減損原因／帳面價值 (總價)」），單價、總價取「帳面價值」那一行
    （數量 × 單價 ＝ 總價 的自我檢查才對得起來）。標題的「(單價)」「(總價)」那一行只是註記，資料沒有對應的行。"""
    cells = [[re.sub(r"\s+", "", unicodedata.normalize("NFKC", ln)) for ln in _cell_lines(c)] for c in row]
    code = next((i for i, ls in enumerate(cells) if any("編號" in ln for ln in ls)), None)
    if code is None:
        return None

    def find(words, prefer=None, skip=()):
        for i, ls in enumerate(cells):
            text = "".join(ls)
            if i <= code or not any(w in text for w in words) or any(s in text for s in skip):
                continue
            real = [ln for ln in ls if not re.fullmatch(r"\(.*\)", ln)]
            li = next((k for k, ln in enumerate(real) if ln == prefer), 0) if prefer else 0
            return i, li
        return None
    cols = {"code": (code, 0),
            "date": find(("購置日期", "取得日期", "購置", "取得")),
            "qty": find(("數量",)),
            "unit": find(("(單價)", "單價"), "帳面價值", ("變賣", "處理方式")),
            "total": find(("(總價)", "總價", "總值", "金額"), "帳面價值", ("變賣", "處理方式"))}
    for k, d in (("date", 1), ("qty", 2), ("unit", 3), ("total", 4)):
        if cols[k] is None:
            cols[k] = (code + d, 0)
    return cols


def _ledger_code(cell):
    """格子裡找「編號-分號」那一行（前面可能還有「動產」之類的字）。回傳 (編號, 分號, 後面的行) 或 None。"""
    lines = _cell_lines(cell)
    flat = [unicodedata.normalize("NFKC", ln).replace(" ", "") for ln in lines]
    for k, ln in enumerate(flat):
        # 編號、分號分成兩行（「3140101-03」下一行「-0000123」或「0000123」）：先看這種，
        # 不然財產編號本身的「-03」會被當成分號
        nxt = flat[k + 1] if k + 1 < len(flat) else ""
        if re.fullmatch(r"[0-9A-Za-z][0-9A-Za-z-]*", ln) and re.search(r"\d", ln) and re.fullmatch(r"[/-]?\d{7}", nxt):
            return ln.strip("-"), nxt.lstrip("/-"), lines[k + 2:]
        m = _LEDGER_CODE.fullmatch(ln)
        if m and re.search(r"\d", m.group(1)):
            return m.group(1), m.group(2), lines[k + 1:]
    return None


def read_ledger(path: Path) -> list[LedgerItem]:
    items = []
    cols = dict(_LEDGER_DEFAULT_COLS)
    with pdfplumber.open(path) as pdf:
        for pno, page in enumerate(pdf.pages, 1):
            text = page.extract_text() or ""
            m = re.search(r"(?:殘值處理清冊單號|減損單號|清冊單號)[:：]\s*(\S+)", text)
            doc_no = m.group(1) if m else ""
            for table in page.extract_tables():
                for row in table:
                    if not row:
                        continue
                    head = _ledger_cols(row)
                    if head is not None:  # 標題列：之後的列（含下一頁沒有標題的表格）照這個位置讀
                        cols = head
                        continue

                    def val(k):
                        c, li = cols[k]
                        ls = _cell_lines(row[c]) if c < len(row) else []
                        return ls[li] if li < len(ls) else ""
                    found = _ledger_code(row[cols["code"][0]] if cols["code"][0] < len(row) else "")
                    if found is None:  # 編號不在預期的欄：整列找
                        found = next((f for f in map(_ledger_code, row) if f), None)
                    if found is None:
                        continue
                    item_id, sub_no, rest = found
                    # 名稱一行（「名稱/別名」，沒有別名時結尾是「/」）；廠牌/型式太長會折成好幾行，接起來
                    name = rest[0].rstrip("/") if rest else ""
                    bm = "".join(rest[1:])
                    items.append(LedgerItem(
                        file=path.name, page=pno, doc_no=doc_no,
                        item_id=norm_code(item_id), sub_no=norm_code(sub_no),
                        name=name, brand_model=bm, name_cell="\n".join(rest),
                        buy_date=val("date"), qty=val("qty"), unit_price=val("unit"), total=val("total"),
                    ))
    return items


# 診斷用：讀不到品項時，把檔案結構（標題、表格的欄位排法）複製給開發者看；數字、英文、品名都遮掉，只留標題常用字
_LAYOUT_WORDS = sorted("""財產 物品 動產 不動產 編號 分號 名稱 別名 廠牌 型式 規格 購置 取得 日期 數量 單位 單價 總價 總值 金額 帳面 列帳
價值 減損 原因 使用 年限 可報廢 處理 方式 預估 變賣 收入 性質 殘值 清冊 單號 案名 頁次 公務用 區分 類別 土地 房屋 建築 用途
存置 地點 保管 報廢 廢棄 銷毀 備註 合計 小計 共 頁""".split(), key=len, reverse=True)


def _mask(s: str) -> str:
    out, i = [], 0
    s = unicodedata.normalize("NFKC", s or "")
    while i < len(s):
        w = next((w for w in _LAYOUT_WORDS if s.startswith(w, i)), None)
        if w:
            out.append(w)
            i += len(w)
            continue
        c = s[i]
        out.append("9" if c.isdigit() else "A" if c.isascii() and c.isalpha() else "〇" if re.match(_CJK, c) else c)
        i += 1
    return "".join(out)


def ledger_layout_text(path: Path, pages: int = 2, rows: int = 4) -> str:
    """殘值處理清冊的結構（遮掉內容）：每頁前幾行文字、每個表格前幾列。給「讀不到品項」時複製用。"""
    lines = [f"# 殘值處理清冊結構（數字→9、英文→A、品名等文字→〇）"]
    try:
        with pdfplumber.open(path) as pdf:
            lines.append(f"頁數 {len(pdf.pages)}")
            for pno, page in enumerate(pdf.pages[:pages], 1):
                text = [ln for ln in (page.extract_text() or "").splitlines() if ln.strip()]
                lines.append(f"== 第 {pno} 頁，文字前 6 行：")
                lines += ["  " + _mask(ln) for ln in text[:6]]
                tables = page.extract_tables()
                lines.append(f"  表格 {len(tables)} 個")
                for ti, table in enumerate(tables):
                    lines.append(f"  -- 表格 {ti + 1}（{len(table)} 列）")
                    for row in table[:rows]:
                        lines.append("    " + " ｜ ".join(_mask(c or "").replace("\n", "⏎") for c in row))
    except Exception as e:  # 診斷本身失敗也要給得出東西
        lines.append(f"讀取失敗：{type(e).__name__}")
    return "\n".join(lines)


# ---------------------------------------------------------------- 財產／物品清冊（系統匯出的 Excel）

REGISTER_EXTS = (".xlsx", ".xlsm", ".xls")
# 欄位名稱 -> 清冊上可能的標題（依序找第一個有的）
REGISTER_COLUMNS = {
    "編號": ["財產編號", "物品編號"],
    "分號": ["分號"],
    "名稱": ["財產名稱", "物品名稱"],
    "廠牌": ["廠牌"],
    "型式": ["型式規格", "型式"],
    "單價": ["帳面價值", "單價", "列帳價值", "原值", "取得價值"],  # 物品清冊；財產清冊看 REGISTER_PRICE
    "購置日期": ["購置日期"],
    "入帳日期": ["入帳日期"],
}
# 需求單上的單價要和清冊哪一欄比：物品清冊看「帳面價值」；
# 財產清冊看「列帳價值」（折舊前），財產的「帳面價值」多半是折舊後的，最後才用
REGISTER_PRICE = {
    "財產": ["列帳價值", "單價", "原值", "取得價值", "帳面價值"],
    "物品": REGISTER_COLUMNS["單價"],
}
# 不比對、只拿來印標籤的欄位
REGISTER_EXTRA = {
    "保管單位": ["保管單位"],
    "保管人": ["保管人"],
    "可報廢日期": ["可報廢日期"],
}
HEADER_SCAN_ROWS = 10


@dataclass
class RegisterItem:
    kind: str      # 財產 / 物品
    file: str
    row: int
    status: str    # 資料狀態（現存、減損…）
    values: dict   # 欄位名稱 -> 文字


def _cell_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return f"{v.year - 1911:03d}/{v.month:02d}/{v.day:02d}"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _excel_rows(path: Path):
    """逐列讀 Excel（所有工作表），儲存格轉成文字。"""
    if path.suffix.lower() == ".xls":
        import xlrd
        book = xlrd.open_workbook(str(path))
        for sh in book.sheets():
            for r in range(sh.nrows):
                row = []
                for c in range(sh.ncols):
                    cell = sh.cell(r, c)
                    v = cell.value
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        v = xlrd.xldate_as_datetime(v, book.datemode)
                    row.append(_cell_text(v))
                yield sh.name, row
    else:
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    yield ws.title, [_cell_text(v) for v in row]
        finally:
            wb.close()


def read_register(path: Path) -> list[RegisterItem]:
    """讀財產或物品清冊：在每個工作表前 10 列找「財產編號」或「物品編號」標題列。"""
    items = []
    header, sheet, scanned = None, None, 0
    for sname, row in _excel_rows(path):
        if sname != sheet:  # 換工作表，重新找標題列
            header, sheet, scanned = None, sname, 0
        heads = [re.sub(r"\s+", "", unicodedata.normalize("NFKC", h)) for h in row]
        if header is None:
            scanned += 1
            if scanned <= HEADER_SCAN_ROWS and ("財產編號" in heads or "物品編號" in heads):
                header = heads
                kind = "財產" if "財產編號" in heads else "物品"
                cols = {}
                for fname, names in {**REGISTER_COLUMNS, **REGISTER_EXTRA}.items():
                    for n in (REGISTER_PRICE[kind] if fname == "單價" else names):
                        if n in heads:
                            cols[fname] = heads.index(n)
                            break
                status_col = heads.index("資料狀態") if "資料狀態" in heads else None
                row_no = scanned
            continue
        row_no += 1
        vals = {f: (row[i] if i < len(row) else "") for f, i in cols.items()}
        if not vals.get("編號"):
            continue  # 空白列、合計列
        status = row[status_col] if status_col is not None and status_col < len(row) else ""
        items.append(RegisterItem(kind, path.name, row_no, status, vals))
    return items


class Register:
    """清冊索引：用 (編號, 分號) 找品項；分號 0000123 和 123 視為相同。"""

    def __init__(self, items: list[RegisterItem]):
        self.items = items
        self.index, self.by_id = {}, {}
        for it in items:
            self.index.setdefault(self.key(it.values.get("編號"), it.values.get("分號")), []).append(it)
            self.by_id.setdefault(norm_code(it.values.get("編號")), []).append(it)

    @staticmethod
    def key(item_id, sub_no):
        return norm_code(item_id), _sub(sub_no)

    def lookup(self, item_id, sub_no) -> RegisterItem | None:
        found = self.index.get(self.key(item_id, sub_no))
        if not found:
            return None
        return next((it for it in found if "現存" in it.status), found[0])  # 有好幾列時優先取現存

    def __len__(self):
        return len(self.items)

    def search(self, item_id="", sub_no="") -> list[RegisterItem]:
        """「查清冊」：編號打一部分也可以，分號要整個相同（前面的 0 不算；可以寫一段 1-9）。只填一個也可以。
        編號欄也可以直接貼「編號-分號」。編號完全相同的排前面，再依編號、分號排。"""
        code = norm_code(item_id)
        raw = str(sub_no or "").strip()
        subs = None
        if raw:
            subs = {_sub(s) for s in sub_range(raw) or [raw] if norm_code(s)}
        if not code and not subs:
            return []
        pair = None
        if code and subs is None and "-" in code:  # 貼了「編號-分號」（編號本身也可能有「-」，兩種都找）
            a, b = code.rsplit("-", 1)
            pair = (a, _sub(b))
        out = []
        for (cid, sub), its in self.index.items():
            if (code in cid and (subs is None or sub in subs)) or (cid, sub) == pair:
                rank = 0 if cid == code or (cid, sub) == pair else 1
                out += [((rank, cid, len(sub), sub, it.row), it) for it in its]
        out.sort(key=lambda t: t[0])
        return [it for _k, it in out]


def load_register(paths) -> Register | None:
    items = []
    for p in paths:
        items += read_register(Path(p))
    return Register(items) if paths else None


# ---------------------------------------------------------------- OCR


_engine = None


class OcrUnavailable(RuntimeError):
    """這台電腦不能辨識（沒有繁體中文 OCR 語言）：每一頁都會失敗，整批停下來，不逐頁標記。"""


def ocr_words(gray: np.ndarray):
    """回傳 [(text, x, y, w, h)]，每個 word 一筆，依行序。"""
    global _engine
    if _engine is None:
        _engine = OcrEngine.try_create_from_language(Language("zh-Hant-TW"))
        if _engine is None:
            # 以前用 sys.exit：在介面的背景執行緒裡只會讓執行緒默默結束，畫面一直停在「辨識中」
            raise OcrUnavailable("此電腦沒有安裝繁體中文 OCR 語言（設定 > 時間與語言 > 語言 > 中文(台灣) > 選用功能：光學字元辨識）。")

    async def run():
        dw = DataWriter()
        dw.write_bytes(np.ascontiguousarray(gray).tobytes())
        bmp = SoftwareBitmap.create_copy_from_buffer(dw.detach_buffer(), BitmapPixelFormat.GRAY8, gray.shape[1], gray.shape[0])
        return await _engine.recognize_async(bmp)

    res = asyncio.run(run())
    out = []
    for li, line in enumerate(res.lines):
        for w in line.words:
            r = w.bounding_rect
            out.append((w.text, r.x, r.y, r.width, r.height, li))
    return out


# ---------------------------------------------------------------- 影像：轉正、找格線


def deskew(gray: np.ndarray) -> np.ndarray:
    """投影法找傾斜角：轉到某角度時，表格橫線會集中在少數幾列，水平投影的變異數最大。"""
    h, w = gray.shape
    s = 800 / w
    small = cv2.resize(gray, (800, int(h * s)), interpolation=cv2.INTER_AREA)
    bw = cv2.threshold(small, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1]
    sh, sw = bw.shape

    def score(a):
        M = cv2.getRotationMatrix2D((sw / 2, sh / 2), a, 1.0)
        r = cv2.warpAffine(bw, M, (sw, sh), flags=cv2.INTER_NEAREST, borderValue=0)
        return float(np.var(r.sum(axis=1, dtype=np.float64)))

    best = max(np.arange(-6, 6.01, 0.25), key=score)
    best = max(np.arange(best - 0.25, best + 0.251, 0.05), key=score)
    if abs(best) < 0.05:
        return gray
    M = cv2.getRotationMatrix2D((w / 2, h / 2), float(best), 1.0)
    return cv2.warpAffine(gray, M, (w, h), flags=cv2.INTER_LINEAR, borderValue=255)


def ocr_cell(crop: np.ndarray, stretch: float = 1.0, prep: bool = True) -> str:
    """單獨辨識一個儲存格。prep：先做前處理（prep_cell：去格線、底色，轉黑白、放大）。
    stretch>1 會把字橫向拉寬：中文 OCR 常把緊靠的「01」誤認成「叭」，拉開字距可避免。"""
    if prep:
        c = prep_cell(crop)
        if c is None:
            return ""
    else:
        h, w = crop.shape
        m = max(4, int(min(h, w) * 0.06))
        c = crop[m:h - m, m:w - m]
        if c.size == 0 or c.min() > 160:  # 空白格
            return ""
    c = cv2.resize(c, None, fx=stretch, fy=1.0, interpolation=cv2.INTER_CUBIC)
    c = cv2.copyMakeBorder(c, 30, 30, 30, 30, cv2.BORDER_CONSTANT, value=255)
    return join_words(ocr_words(c))


def _cell_ink(crop: np.ndarray):
    """單格裡的字：去掉邊緣、格線、小雜點。回傳 (內框灰階圖, 字的遮罩)；空白格回傳 None。"""
    if crop is None or crop.size == 0:
        return None
    h, w = crop.shape
    m = max(3, int(min(h, w) * 0.06))
    g = crop[m:h - m, m:w - m]
    if g.size == 0 or g.min() > 160:
        return None
    ch, cw = g.shape
    block = max(15, (min(ch, cw) // 2) | 1)  # 和 prep_cell 一樣：自適應二值化，掃描後變淡的細筆畫也抓得到
    ink = cv2.adaptiveThreshold(g, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, block, 12)
    ink &= (g < 200).astype(np.uint8) * 255
    lines = cv2.morphologyEx(ink, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (max(25, int(cw * 0.45)), 1)))
    lines |= cv2.morphologyEx(ink, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(25, int(ch * 0.8)))))
    ink &= ~cv2.dilate(lines, np.ones((3, 3), np.uint8))
    n, lab, stats, _ = cv2.connectedComponentsWithStats(ink, connectivity=8)
    keep = np.zeros_like(ink)
    for i in range(1, n):
        if stats[i, cv2.CC_STAT_AREA] >= 6:
            keep[lab == i] = 255
    return g, keep


def text_bands(keep: np.ndarray):
    """字的遮罩裡一行一行字的上下範圍 [(y0, y1)]。上下分開的筆畫（「器」「噸」）併成一行；太矮的（雜點、標點）不算一行。"""
    rows = (keep > 0).sum(axis=1) > max(1, keep.shape[1] * 0.002)
    bands, y, h = [], 0, len(rows)
    while y < h:
        if rows[y]:
            y0 = y
            while y < h and rows[y]:
                y += 1
            bands.append([y0, y])
        y += 1
    if not bands:
        return []
    for _ in range(2):  # 第一次的高度可能是斷開的半行，合併後再算一次
        big = max(b[1] - b[0] for b in bands)
        merged = [bands[0]]
        for b in bands[1:]:
            if b[0] - merged[-1][1] < big * 0.25:
                merged[-1][1] = b[1]
            else:
                merged.append(b)
        bands = merged
    # 還是太矮的多半是一個字斷開的一部分：離旁邊一行很近就併過去，不然太矮的當雜點
    while len(bands) > 1:
        big = max(b[1] - b[0] for b in bands)
        i = min(range(len(bands)), key=lambda k: bands[k][1] - bands[k][0])
        if bands[i][1] - bands[i][0] >= big * 0.6:
            break
        near = [(bands[i][0] - bands[i - 1][1], i - 1) if i > 0 else (1e9, i),
                (bands[i + 1][0] - bands[i][1], i + 1) if i + 1 < len(bands) else (1e9, i)]
        gap, j = min(near)
        if gap < big * 0.5:
            a, b = min(i, j), max(i, j)
            bands[a:b + 1] = [[bands[a][0], bands[b][1]]]
        elif bands[i][1] - bands[i][0] < big * 0.35:
            del bands[i]
        else:
            break
    return [(a, b) for a, b in bands]


def ocr_unwrapped(crop: np.ndarray):
    """格子裡的字寫成好幾行時：把每一行剪下來（原圖灰階）接成一行再辨識。
    Windows 辨識常漏掉自己一行的一兩個字（「數位式行車紀錄⏎器」的「器」），接成一行就不會漏；
    換行的地方不加空白（和殘值處理清冊折行的接法一樣）。只有一行（或空白格）回傳 None。"""
    got = _cell_ink(crop)
    if got is None:
        return None
    g, keep = got
    bands = text_bands(keep)
    if len(bands) < 2:
        return None
    hmax = max(b - a for a, b in bands)
    pad = max(3, hmax // 8)
    H = hmax + 2 * pad
    gap = max(4, int(hmax * 0.3))
    pieces, spans, x = [], [], 30
    for y0, y1 in bands:
        cols = np.nonzero(keep[y0:y1].any(axis=0))[0]
        a, b = max(0, y0 - pad), min(g.shape[0], y1 + pad)
        part = g[a:b, max(0, cols.min() - pad):cols.max() + 1 + pad]
        top = (H - part.shape[0]) // 2
        part = cv2.copyMakeBorder(part, top, H - part.shape[0] - top, 0, 0, cv2.BORDER_CONSTANT, value=255)
        spans.append((x, x + part.shape[1]))
        pieces += [part, np.full((H, gap), 255, np.uint8)]
        x += part.shape[1] + gap
    line = np.hstack(pieces[:-1])
    k = min(3.0, max(1.0, PREP_TEXT_HEIGHT / hmax))  # 字太小就放大（和 prep_cell 一樣），小字比較不會讀錯
    if k > 1.01:
        line = cv2.resize(line, None, fx=k, fy=k, interpolation=cv2.INTER_CUBIC)
        spans = [(30 + (a - 30) * k, 30 + (b - 30) * k) for a, b in spans]
    line = cv2.copyMakeBorder(line, 30, 30, 30, 30, cv2.BORDER_CONSTANT, value=255)
    per = [[] for _ in spans]
    for wd in ocr_words(line):
        cx = wd[1] + wd[3] / 2
        i = min(range(len(spans)), key=lambda k: 0 if spans[k][0] <= cx <= spans[k][1] else min(abs(cx - spans[k][0]), abs(cx - spans[k][1])))
        per[i].append(wd)
    return "".join(join_words(ws) for ws in per)


PREP_TEXT_HEIGHT = 56  # 前處理後字的高度（像素）：太小的字放大到這個高度，OCR 比較準


def prep_cell(crop: np.ndarray):
    """辨識前處理：只留欄位裡的字。
    1. 去掉邊緣（格線常常壓到格子裡）
    2. 自適應二值化：底色（灰底、黃底、陰影）變白，字變黑
    3. 去掉橫、直的長線（格線、底線）和小雜點
    4. 裁到字的範圍，字太小就放大到約 PREP_TEXT_HEIGHT 像素高
    回傳白底黑字的灰階圖；空白格回傳 None。"""
    if crop is None or crop.size == 0:
        return None
    h, w = crop.shape
    m = max(3, int(min(h, w) * 0.04))
    c = crop[m:h - m, m:w - m]
    if c.size == 0 or c.min() > 160:
        return None
    ch, cw = c.shape
    block = max(15, (min(ch, cw) // 2) | 1)
    ink = cv2.adaptiveThreshold(c, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, block, 12)
    ink &= (c < 200).astype(np.uint8) * 255  # 很淺的底色、陰影不算字
    lines = cv2.morphologyEx(ink, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (max(25, int(cw * 0.45)), 1)))
    lines |= cv2.morphologyEx(ink, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(25, int(ch * 0.8)))))
    ink &= ~cv2.dilate(lines, np.ones((3, 3), np.uint8))
    n, lab, stats, _ = cv2.connectedComponentsWithStats(ink, connectivity=8)
    keep = np.zeros_like(ink)
    min_area = max(4, int(ch * ch * 0.002))
    for i in range(1, n):
        if stats[i, cv2.CC_STAT_AREA] >= min_area:
            keep[lab == i] = 255
    ys, xs = np.nonzero(keep)
    if len(ys) == 0:
        return None
    y0, y1, x0, x1 = ys.min(), ys.max() + 1, xs.min(), xs.max() + 1
    pad = 6
    y0, x0 = max(0, y0 - pad), max(0, x0 - pad)
    y1, x1 = min(ch, y1 + pad), min(cw, x1 + pad)
    # 字的部分保留原本的灰階（邊緣比較平滑），其他地方全白；再把字拉到接近全黑
    near = cv2.dilate(keep, np.ones((3, 3), np.uint8)) > 0
    g = np.where(near, c, 255).astype(np.float32)
    lo = float(np.percentile(c[keep > 0], 10))
    g = np.clip((g - lo) * 255.0 / max(1.0, 235.0 - lo), 0, 255).astype(np.uint8)
    out = g[y0:y1, x0:x1]
    text_h = y1 - y0 - 2 * pad
    k = min(3.0, max(1.0, PREP_TEXT_HEIGHT / max(1, text_h)))
    if k > 1.01:
        out = cv2.resize(out, None, fx=k, fy=k, interpolation=cv2.INTER_CUBIC)
    return out


def find_cells(gray: np.ndarray):
    """找出表格中所有儲存格的外框 (x, y, w, h)。"""
    bw = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 31, 15)
    h, w = bw.shape
    k = DPI / 200
    horiz = cv2.morphologyEx(bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (int(70 * k), 1)))
    vert = cv2.morphologyEx(bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, int(40 * k))))
    grid = cv2.dilate(horiz | vert, np.ones((5, 5), np.uint8))
    n, labels, stats, _ = cv2.connectedComponentsWithStats(255 - grid, connectivity=4)
    cells = []
    for i in range(1, n):
        x, y, cw, ch, area = stats[i]
        if x <= 2 or y <= 2 or x + cw >= w - 2 or y + ch >= h - 2:
            continue  # 表格外的背景
        if cw < 25 * k or ch < 20 * k or area < 0.5 * cw * ch:
            continue
        cells.append((int(x), int(y), int(cw), int(ch)))
    return cells


# ---------------------------------------------------------------- 需求單


@dataclass
class FormResult:
    file: str
    page: int
    ok: bool = False
    values: dict = field(default_factory=dict)   # 欄位 -> 辨識文字
    crops: dict = field(default_factory=dict)    # 欄位 -> 掃描圖片 (np.ndarray)
    alts: dict = field(default_factory=dict)     # 欄位 -> 投票落選的其他辨識結果
    boxes: dict = field(default_factory=dict)    # 欄位 -> (標題格, 值格) 的 (x, y, w, h)
    preview: np.ndarray | None = None            # 縮小的頁面圖（介面用）
    scale: float = 1.0                           # preview 相對 boxes 座標的縮放
    base: str = "一致"                           # 不看欄位時的整頁結果（編號重複等會是需確認）
    note: str = ""
    ocr_key: str = ""                            # 辨識當下的編號-分號；人工更正後仍用它識別這一頁
    orig: dict = field(default_factory=dict)     # 人工更正過的欄位 -> (原辨識值, 原落選值)
    locked: bool = False                         # 編號、分號經人工確認（更正視窗按了確定）：比對時不猜別的編號
    manual: bool = False                         # 沒讀到編號或分號的頁，使用者在更正視窗自己輸入了（比對時當成有讀到）
    part: tuple = ()                             # 一張寫一段分號（0000001-0000009）拆成好幾件時：(第幾件, 共幾件)
    range_sub: str = ""                          # 拆開前紙本上寫的那一段分號
    parent_sig: str = ""                         # 拆開前那一頁的識別碼（改整段分號時，更正紀錄存在這裡）
    parent_locked: bool = False                  # 整段分號經人工確認過：每一件都不猜別的編號
    attach_to: int = 0                           # 附頁：屬於同一個檔案的第幾頁需求單（0＝前面沒有）
    form_like: bool | None = None                # 頁面上有「…需求單」標題（None＝舊暫存，不知道）：有的話不自動判成附頁
    error: str = ""                              # 辨識這頁時發生錯誤（這頁標成需確認，其他頁照常辨識；不存進暫存，下次重試）

    @property
    def key(self):
        return f"{norm_code(self.values.get('編號'))}-{norm_code(self.values.get('分號'))}"

    def alt_pairs(self):
        ids = [self.values.get("編號")] + self.alts.get("編號", [])
        subs = [self.values.get("分號")] + self.alts.get("分號", [])
        return [(norm_code(a), norm_code(b)) for a in ids for b in subs]

    def alt_keys(self):
        return [f"{a}-{b}" for a, b in self.alt_pairs()]

    @property
    def mkey(self):
        """比對用的編號-分號：分號前面的 0 不算（辨識到 0000123、人工更正打 123 都對得上）。
        畫面顯示和人工確認紀錄仍用 key，舊紀錄不會失效。"""
        return match_key(self.values.get("編號"), self.values.get("分號"))

    def alt_mkeys(self):
        return [match_key(a, b) for a, b in self.alt_pairs()]


_CJK = r"[　-鿿＀-￯]"


def tidy_spaces(s: str) -> str:
    """辨識會在中文和英數字、括號之間多一個空白（「( 周鑫」「95 冷氣」）：中文旁邊、括號裡面的空白拿掉，
    看起來才和清冊一樣（比對本來就不看空白）。英文字之間的空白（「AB CD」）保留。"""
    s = re.sub(rf"(?<={_CJK}) +| +(?={_CJK})", "", s or "")
    return re.sub(r"(?<=[(\[]) +| +(?=[)\]])", "", s)


def join_words(words):
    words = sorted(words, key=lambda t: (t[5], t[1]))
    s = " ".join(t[0] for t in words)
    return re.sub(rf"(?<={_CJK}) (?={_CJK})", "", s)


def tidy_values(values: dict) -> dict:
    """文字欄位（名稱、廠牌、型式）拿掉中文旁的空白；數字欄位不動（分號靠空白判斷漏讀的「-」「、」在哪）。"""
    return {k: v if k in NUMERIC_FIELDS else tidy_spaces(v) for k, v in values.items()}


NUMERIC_FIELDS = {"編號", "分號", "單價", "購置日期", "入帳日期"}


def numeric_score(s: str) -> float:
    """字串中「像數字/日期」字元的比例，空字串為 0。"""
    s = re.sub(r"\s", "", norm_dash(unicodedata.normalize("NFKC", s or "")))
    if not s:
        return 0.0
    return sum(ch.isdigit() or ch in "/,.-" for ch in s) / len(s)


def numeric_key(fname, s):
    """數字欄位的比較值；讀不出來回傳 None。"""
    if fname in ("編號", "分號"):
        # 編號、分號：數字（可以有 -），最後可以有一個英文字母（501030101B）；夾雜中文或其他符號算讀不到
        t = re.sub(r"\s", "", norm_dash(unicodedata.normalize("NFKC", s or "")))
        if not t or re.search(r"[^0-9A-Za-z\-~|.,]", t):
            return None
        c = norm_code(s)
        return c if re.fullmatch(r"\d[\d-]*[A-Z]?", c) else None
    if numeric_score(s) < 0.99:
        return None
    if fname == "單價":
        return parse_number(s)
    return parse_date(s)


def vote(fname, reads):
    """多次辨識結果投票。回傳 (採用的文字, 其他不同的辨識結果)。"""
    keyed = [(numeric_key(fname, r), r) for r in reads]
    valid = [(k, r) for k, r in keyed if k is not None]
    if not valid:
        return reads[0], []
    counts = {}
    for k, _ in valid:
        counts[k] = counts.get(k, 0) + 1
    best = max(counts, key=lambda k: (counts[k], -[kk for kk, _ in valid].index(k)))
    chosen = next(r for k, r in valid if k == best)
    others = list(dict.fromkeys(r for k, r in valid if k != best))
    return chosen, others


def label_key(s: str) -> str:
    return re.sub(r"[\s□囗口☐■◻:：]", "", unicodedata.normalize("NFKC", s))


def extract_form(gray: np.ndarray, debug: bool = False):
    cells = find_cells(gray)
    words = ocr_words(gray)
    cell_words = {i: [] for i in range(len(cells))}
    for wd in words:
        cx, cy = wd[1] + wd[3] / 2, wd[2] + wd[4] / 2
        for i, (x, y, cw, ch) in enumerate(cells):
            if x <= cx <= x + cw and y <= cy <= y + ch:
                cell_words[i].append(wd)
                break
    cell_text = {i: join_words(ws) for i, ws in cell_words.items()}
    # 有「…需求單」標題的頁是需求單（鉛筆記號、污漬擋到欄位時也不會被當成附頁）；附表、附件不算
    page_txt_all = re.sub(r"\s", "", join_words(words))
    form_like = "需求單" in page_txt_all and not re.search(r"附表|附件|清單", page_txt_all[:60])

    def find_label(keys):
        # 標題格字數少；右上「編號：___(本欄位由綜企科填寫)」那種長格排除
        cands = [i for i in cell_text
                 if any(k in label_key(cell_text[i]) for k in keys) and len(label_key(cell_text[i])) <= 16]
        return min(cands, key=lambda i: len(label_key(cell_text[i]))) if cands else None

    def left_neighbor(i):
        x, y, cw, ch = cells[i]
        cands = [j for j, (x2, y2, cw2, ch2) in enumerate(cells)
                 if j != i and abs(y2 - y) < 20 and abs(y2 + ch2 - y - ch) < 20 and x2 + cw2 <= x + 15]
        return max(cands, key=lambda j: cells[j][0]) if cands else None

    labels = {f: find_label(k) for f, k in FORM_FIELDS.items()}
    # 標題 OCR 失敗時用位置推：同一列由左到右是 編號、分號、名稱、廠牌、型式
    if labels["分號"] is None:
        for right in ("名稱", "廠牌"):
            if labels[right] is not None:
                n = left_neighbor(labels[right])
                if right == "廠牌" and n is not None:
                    n = left_neighbor(n)
                labels["分號"] = n
                break
    if labels["分號"] is not None:
        sub_y = cells[labels["分號"]][1]
        if labels["編號"] is None or abs(cells[labels["編號"]][1] - sub_y) > 20:
            labels["編號"] = left_neighbor(labels["分號"])

    def cell_below(i):
        lx, ly, lw, lh = cells[i]
        below = []
        for j, (x, y, cw, ch) in enumerate(cells):
            if j == i or not (ly + lh - 10 <= y <= ly + lh + 40):
                continue
            overlap = min(lx + lw, x + cw) - max(lx, x)
            if overlap > 0.5 * min(lw, cw):
                below.append((overlap, j))
        return max(below)[1] if below else None

    values, crops, found, alts = {}, {}, {}, {}
    for fname in FORM_FIELDS:
        lab = labels[fname]
        # 標題 OCR 失敗時用位置推：單價在編號值的下方、購置日期在分號值的下方
        upper = {"單價": "編號", "購置日期": "分號", "入帳日期": "名稱"}.get(fname)
        if lab is None and upper in found:
            lab = cell_below(found[upper][1])
        if lab is None:
            continue
        j = cell_below(lab)
        if j is None:
            continue
        found[fname] = (lab, j)
        x, y, cw, ch = cells[j]
        crops[fname] = gray[y:y + ch, x:x + cw]
        page_txt = cell_text[j]
        if fname in NUMERIC_FIELDS:
            # 數字欄位辨識四次（整頁、單格原圖拉寬 1.6 倍、前處理後拉寬 1.6、2.2 倍）再投票
            reads = [page_txt, ocr_cell(crops[fname], 1.6, prep=False)] + [ocr_cell(crops[fname], s) for s in (1.6, 2.2)]
            values[fname], alts[fname] = vote(fname, reads)
        else:
            # 文字欄位：整頁辨識為主；前處理後的單格辨識結果不同時當作備選（和清冊相符時會提示「其中一次相符」）
            cell_txt = tidy_spaces(ocr_cell(crops[fname]))
            values[fname] = tidy_spaces(page_txt) if page_txt.strip() else cell_txt
            # 寫成好幾行：每行接成一行再辨識一次（自己一行的一兩個字常被漏掉）；讀到的字比較多就採用
            flat = tidy_spaces(ocr_unwrapped(crops[fname]) or "")
            if norm_text(flat) and len(norm_text(flat)) >= len(norm_text(values[fname])):
                values[fname] = flat
            others = [s for s in (tidy_spaces(page_txt), cell_txt) if s.strip()]
            others = list(dict.fromkeys(s for s in others if norm_text(s) != norm_text(values[fname])))
            if others:
                alts[fname] = others

    boxes = {fname: (cells[lab], cells[j]) for fname, (lab, j) in found.items()}
    vis = None
    if debug:  # 青色=所有格子，橘色=標題格，紅色=讀取的值
        vis = cv2.cvtColor(gray, cv2.COLOR_GRAY2BGR)
        for (x, y, cw, ch) in cells:
            cv2.rectangle(vis, (x, y), (x + cw, y + ch), (200, 200, 0), 2)
        for fname, (lab, j) in found.items():
            for idx, col in ((lab, (0, 160, 255)), (j, (0, 0, 255))):
                x, y, cw, ch = cells[idx]
                cv2.rectangle(vis, (x, y), (x + cw, y + ch), col, 4)
    return dict(values=values, crops=crops, alts=alts, boxes=boxes, form_like=form_like), vis


PREVIEW_WIDTH = 1100  # 介面預覽圖的寬度（像素）
PENCIL_LEVELS = (150, 120, 100)  # 讀不到時：比這個淡的筆跡（鉛筆）去掉再讀
NOTE_NO_TABLE = "此頁找不到需求單表格（可能是附件頁，或掃描品質不佳）"
NOTE_UNREAD = ("這頁是需求單，但沒讀到編號或分號（可能被鉛筆記號、污漬擋到）："
               "請按「更正編號／分號」照紙本填")


def _has_key(values) -> bool:
    return all(str(values.get(k) or "").strip() for k in ("編號", "分號"))


def _read_score(info):
    """哪一次讀得比較好：先看有沒有讀到編號、分號，再看讀到幾個欄位。"""
    v = info["values"]
    return (_has_key(v), sum(1 for x in v.values() if str(x or "").strip()))


def lighten(gray: np.ndarray, level: int) -> np.ndarray:
    """比 level 淡的筆跡變白（印刷字和格線是黑的，鉛筆是灰的）。"""
    return np.where(gray > level, 255, gray).astype(np.uint8)


def process_page(page, file_name: str, pno: int, debug_dir: Path | None = None, on_render=None) -> FormResult:
    """辨識一頁需求單。on_render(預覽圖) 會在影像轉好、開始辨識前呼叫，供介面先顯示頁面。"""
    pix = page.get_pixmap(dpi=DPI, colorspace=pymupdf.csGRAY)
    gray = np.frombuffer(pix.samples, np.uint8).reshape(pix.h, pix.w).copy()
    if on_render:
        s = PREVIEW_WIDTH / gray.shape[1]
        on_render(cv2.resize(gray, None, fx=s, fy=s, interpolation=cv2.INTER_AREA))
    best = None
    for rot in (0, 180, 90, 270):  # 掃描方向不對時自動轉
        g = gray if rot == 0 else np.ascontiguousarray(np.rot90(gray, k=rot // 90))
        g = deskew(g)
        info, vis = extract_form(g, debug_dir is not None)
        if best is None or _read_score(info) > _read_score(best[0]):
            best = (info, vis, g)
        if _has_key(info["values"]):
            break
    if not _has_key(best[0]["values"]) and best[0]["form_like"]:
        # 有需求單標題卻讀不到（照片、附件不試，省時間）。鉛筆記號（比印刷字淡）畫過格線或標題時，格子會被切開、讀不到：把淡的筆跡去掉再讀一次
        g = best[2]
        for level in PENCIL_LEVELS:
            info, vis = extract_form(lighten(g, level), debug_dir is not None)
            info["form_like"] = info["form_like"] or best[0]["form_like"]
            if _read_score(info) > _read_score(best[0]):
                best = (info, vis, g)
            if _has_key(best[0]["values"]):
                break
    info, vis, g = best
    values = info["values"]
    if vis is not None:
        cv2.imencode(".png", vis)[1].tofile(str(debug_dir / f"{Path(file_name).stem}_p{pno}.png"))
    r = FormResult(file_name, pno, **info)
    r.ocr_key = r.key
    r.scale = PREVIEW_WIDTH / g.shape[1]
    r.preview = cv2.resize(g, None, fx=r.scale, fy=r.scale, interpolation=cv2.INTER_AREA)
    missing = [f for f in FORM_FIELDS if f not in values]
    if not _has_key(values) or len(values) <= 3:
        r.note = NOTE_UNREAD if r.form_like else NOTE_NO_TABLE
    else:
        r.ok = True
        if missing:
            r.note = "找不到欄位：" + "、".join(missing)
    return r


def failed_page(file_name: str, pno: int, err: BaseException | str, page=None) -> FormResult:
    """辨識失敗的頁：標成需確認（ok=False），盡量附上預覽圖讓使用者看紙本。"""
    msg = err if isinstance(err, str) else f"{type(err).__name__}: {err}"
    r = FormResult(file_name, pno, error=msg,
                   note=f"這頁辨識失敗（{msg}），其他頁照常處理；請重新執行再試一次，或看掃描圖人工確認")
    if page is not None:
        try:
            dpi = max(30, int(PREVIEW_WIDTH / max(1.0, page.rect.width) * 72))
            pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY)
            r.preview = np.frombuffer(pix.samples, np.uint8).reshape(pix.h, pix.w).copy()
            r.scale = r.preview.shape[1] / (page.rect.width / 72 * DPI)
        except Exception:
            pass  # 連預覽圖都轉不出來：只顯示錯誤訊息
    return r


def safe_process_page(doc, pno: int, file_name: str, debug_dir: Path | None = None, on_render=None) -> FormResult:
    """辨識第 pno 頁（從 1 起算）；這頁出錯時回傳 failed_page，不中斷整批。
    OcrUnavailable（電腦不能辨識）每一頁都會失敗，照樣往外丟。"""
    page = None
    try:
        page = doc.load_page(pno - 1)
        return process_page(page, file_name, pno, debug_dir, on_render)
    except OcrUnavailable:
        raise
    except Exception as e:  # 掃描檔壞頁、影像處理或 OCR 例外等
        return failed_page(file_name, pno, e, page)


def open_forms(path: Path):
    """準備辨識一份掃描檔：回傳 (暫存鍵, 完整暫存或 None, 已辨識的頁 {頁碼: FormResult}, 文件或 None, 錯誤或 None)。
    有完整暫存就不開 PDF；沒有的話把上次中斷前辨識好的頁讀出來，只辨識剩下的。"""
    try:
        key = cache_key(path)
    except OSError as e:
        return None, None, {}, None, e
    cached = load_cached_forms(path, key)
    if cached is not None:
        return key, cached, {}, None, None
    try:
        doc = pymupdf.open(path)
    except Exception as e:  # 檔案壞掉、不是 PDF
        return key, None, {}, None, e
    return key, None, load_page_cache(path.name, key), doc, None


def reread_page(pdf: Path, pno: int) -> FormResult:
    """重新辨識一頁（不用暫存），結果寫回暫存：之後重新比對就用新的。"""
    with pymupdf.open(pdf) as doc:
        f = safe_process_page(doc, pno, pdf.name)
    if f.error:
        return f
    try:
        key = cache_key(pdf)
    except OSError:
        return f
    forms = load_cached_forms(pdf, key)
    if forms is not None:
        forms = [f if g.page == pno else g for g in forms]
        save_cached_forms(pdf, forms, key)
    else:
        save_page_cache(key, f)
    return f


def read_forms(path: Path, debug_dir: Path | None) -> list[FormResult]:
    if debug_dir:  # 要輸出格線圖：一律重新辨識
        key, cached, done, doc, err = cache_key(path), None, {}, None, None
        try:
            doc = pymupdf.open(path)
        except Exception as e:
            err = e
    else:
        key, cached, done, doc, err = open_forms(path)
    if cached is not None:
        print(f"  （沿用之前的辨識結果，共 {len(cached)} 頁）")
        return cached
    if err is not None:
        print(f"  {path.name} 打不開：{err}")
        return [failed_page(path.name, 1, f"檔案打不開：{err}")]
    if done:
        print(f"  （上次辨識到一半，沿用已完成的 {len(done)} 頁）")
    results = []
    for pno in range(1, doc.page_count + 1):
        r = done.get(pno)
        if r is None:
            r = safe_process_page(doc, pno, path.name, debug_dir)
            save_page_cache(key, r)
        results.append(r)
        print(f"  {path.name} 第{pno}頁：{'編號 ' + r.key if r.ok else r.note}")
    save_cached_forms(path, results, key)
    for r in results:
        r.preview = None  # 命令列模式不需要預覽圖，省記憶體
    return results


# ---------------------------------------------------------------- 辨識暫存
# 第一輪檢查和第二輪比對之間隔了登錄系統、下載殘值處理清冊，可能已經關過程式；
# 辨識結果依掃描檔內容存起來，同一份掃描檔第二次不用重新辨識。
# 格式：一個 zip（meta.json＋PNG 圖），不用 pickle，暫存檔被換掉也不會執行任何程式碼。
# 辨識中每做完一頁就先存到「<雜湊>.part」資料夾（p頁碼.json＋PNG），中途停止、當機或關掉程式，
# 下次只辨識剩下的頁；整份做完才合併成 zip、刪掉 .part。辨識失敗的頁不存，下次會重試。

CACHE_DIR = "辨識暫存"
REPORT_DIR = "報表"       # 第一輪檢查、比對結果的 Excel（v1.4a 以前直接放在程式旁）
DATA_DIR = "設定與紀錄"   # 人工確認紀錄、介面設定、錯字對照表（v1.4a 以前直接放在程式旁）
_REPORT_NAME = re.compile(r"(第一輪檢查|比對結果)_\d{8}_\d{6}(\.xlsx|_登錄清單\.txt)")


def data_path(name: str) -> Path:
    """設定、紀錄檔的位置：「設定與紀錄」資料夾。舊版放在程式旁的檔案第一次用到時搬進去；
    搬不動（例如正開著）就先繼續用舊位置的，標記不會不見，下次再搬。"""
    new, old = HERE / DATA_DIR / name, HERE / name
    try:
        new.parent.mkdir(exist_ok=True)
        if old.is_file() and not new.exists():
            os.replace(old, new)
    except OSError:
        if old.is_file() and not new.exists():
            return old
    return new


def tidy_files() -> list[str]:
    """開程式時把舊版散在程式旁的檔案收進資料夾；只搬程式自己產生的檔名，不刪除、不覆蓋。
    回傳這次搬不動的檔名（正用 Excel 開著的報表，下次開程式再搬）。"""
    bad = []
    for name in (OVERRIDE_FILE, LAYOUT_FILE, TYPO_FILE):
        old, new = HERE / name, data_path(name)
        if new != old and old.is_file():  # 兩邊都有（又用舊版跑過）：用資料夾裡的，舊位置的改名留著
            spare = new.with_name(f"{new.stem}_舊位置_{dt.datetime.now():%Y%m%d_%H%M%S}{new.suffix}")
            try:
                os.replace(old, spare)
            except OSError:
                pass
        if old.is_file():
            bad.append(name)
    for p in sorted(HERE.iterdir()):
        if not _REPORT_NAME.fullmatch(p.name) or not p.is_file():
            continue
        dest = HERE / REPORT_DIR / p.name
        try:
            dest.parent.mkdir(exist_ok=True)
            if not dest.exists():
                os.replace(p, dest)
        except OSError:
            pass
        if p.exists():
            bad.append(p.name)
    return bad
CACHE_VERSION = 1


def cache_key(pdf: Path) -> str:
    """掃描檔內容的雜湊（檔名改了也認得；內容換了就重新辨識）。"""
    h = hashlib.sha1()
    with open(pdf, "rb") as fp:
        for chunk in iter(lambda: fp.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _cache_file(pdf: Path, key: str | None = None) -> Path:
    return HERE / CACHE_DIR / f"{key or cache_key(pdf)}.zip"


def _part_dir(key: str) -> Path:
    return HERE / CACHE_DIR / f"{key}.part"


def _page_meta(f: FormResult) -> dict:
    values = {**f.values, **{k: v for k, (v, _a) in f.orig.items()}}  # 存原辨識值（人工更正另存在人工確認紀錄）
    alts = {**f.alts, **{k: a for k, (_v, a) in f.orig.items() if a}}
    return dict(page=f.page, ok=f.ok and not f.manual, values=values, alts=alts, boxes=f.boxes,
                scale=f.scale, note=f.note, ocr_key=f.ocr_key, form_like=f.form_like)


def _form_from_meta(name: str, m: dict) -> FormResult:
    return FormResult(name, m["page"], ok=m["ok"], values=tidy_values(m["values"]), alts=m["alts"],
                      boxes={k: tuple(tuple(b) for b in v) for k, v in m["boxes"].items()},
                      scale=m["scale"], note=m["note"], ocr_key=m["ocr_key"], form_like=m.get("form_like"))


def _png(img) -> bytes:
    return cv2.imencode(".png", img)[1].tobytes()


def _unpng(b: bytes):
    return cv2.imdecode(np.frombuffer(b, np.uint8), cv2.IMREAD_GRAYSCALE)


def save_page_cache(key: str | None, f: FormResult):
    """辨識完一頁就存起來（中斷後可以接著做）。辨識失敗的頁不存。"""
    if not key or f.error:
        return
    try:
        d = _part_dir(key)
        d.mkdir(parents=True, exist_ok=True)
        fields = list(FORM_FIELDS)
        if f.preview is not None:
            (d / f"p{f.page}.png").write_bytes(_png(f.preview))
        for fname, img in f.crops.items():
            if img is not None and img.size:
                (d / f"p{f.page}_{fields.index(fname)}.png").write_bytes(_png(img))
        # json 最後寫（先寫暫存檔再改名）：有 json 就代表這頁的圖都存好了
        tmp = d / f"p{f.page}.json.tmp"
        tmp.write_text(json.dumps({"version": CACHE_VERSION, **_page_meta(f)}, ensure_ascii=False), "utf-8")
        os.replace(tmp, d / f"p{f.page}.json")
    except OSError:
        pass  # 暫存只是加速，存不了不影響結果


def load_page_cache(name: str, key: str | None) -> dict[int, FormResult]:
    """上次辨識到一半存下來的頁 {頁碼: FormResult}；沒有或壞掉的頁就略過（重新辨識）。"""
    out = {}
    if not key:
        return out
    d = _part_dir(key)
    if not d.is_dir():
        return out
    fields = list(FORM_FIELDS)
    for js in d.glob("p*.json"):
        try:
            m = json.loads(js.read_text("utf-8"))
            if m.get("version") != CACHE_VERSION:
                continue
            f = _form_from_meta(name, m)
            png = d / f"p{f.page}.png"
            if png.exists():
                f.preview = _unpng(png.read_bytes())
            for j, fname in enumerate(fields):
                c = d / f"p{f.page}_{j}.png"
                if c.exists():
                    f.crops[fname] = _unpng(c.read_bytes())
            out[f.page] = f
        except (OSError, ValueError, KeyError, TypeError):
            continue
    return out


def save_cached_forms(pdf: Path, forms: list[FormResult], key: str | None = None):
    """整份辨識完：合併成一個 zip。有辨識失敗的頁時不合併，保留逐頁暫存，下次只重試失敗的頁。"""
    try:
        key = key or cache_key(pdf)
        if any(f.error for f in forms):
            for f in forms:
                save_page_cache(key, f)  # 確保成功的頁都在逐頁暫存裡
            return
        out = _cache_file(pdf, key)
        out.parent.mkdir(exist_ok=True)
        fields = list(FORM_FIELDS)
        meta = []
        tmp = out.with_suffix(".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_STORED) as z:  # PNG 已經壓過
            for i, f in enumerate(forms):
                meta.append(_page_meta(f))
                if f.preview is not None:
                    z.writestr(f"p{i}.png", _png(f.preview))
                for fname, img in f.crops.items():
                    if img is not None and img.size:
                        z.writestr(f"p{i}_{fields.index(fname)}.png", _png(img))
            z.writestr("meta.json", json.dumps({"version": CACHE_VERSION, "pages": meta}, ensure_ascii=False))
        os.replace(tmp, out)
        shutil.rmtree(_part_dir(key), ignore_errors=True)
    except OSError:
        pass  # 暫存只是加速，存不了不影響結果


def load_cached_forms(pdf: Path, key: str | None = None) -> list[FormResult] | None:
    try:
        p = _cache_file(pdf, key)
        if not p.exists():
            return None
        fields = list(FORM_FIELDS)
        forms = []
        with zipfile.ZipFile(p) as z:
            d = json.loads(z.read("meta.json"))
            if d.get("version") != CACHE_VERSION:
                return None
            names = set(z.namelist())
            for i, m in enumerate(d["pages"]):
                f = _form_from_meta(Path(pdf).name, m)
                if f"p{i}.png" in names:
                    f.preview = _unpng(z.read(f"p{i}.png"))
                for j, fname in enumerate(fields):
                    if f"p{i}_{j}.png" in names:
                        f.crops[fname] = _unpng(z.read(f"p{i}_{j}.png"))
                forms.append(f)
        return forms
    except (OSError, ValueError, KeyError, TypeError, zipfile.BadZipFile):
        return None  # 暫存壞掉就重新辨識


# ---------------------------------------------------------------- 比對

OK, DIFF, CHECK = "一致", "不一致", "需確認"
CONFIRMED = "已確認無誤"  # 程式判定有問題，但使用者檢查後標記為無異常
FIXED = "已修改"          # 需求單確實有錯，使用者已在紙本上改好
EXCLUDED = "已抽除"       # 誤放進來、已抽出的需求單：不列入比對與統計
NOTREG = "無法登錄"       # 系統登錄不了（多半之前已報廢過）：不列入比對，殘值處理清冊上也不會有
REDUCED = "已減損"        # 清冊上資料狀態是「已減損」：已經報廢過，不用登錄系統（第 3 步查當時單號）
ATTACH = "附頁"           # 需求單後面的照片、附件、印到第二頁的那張：歸到前一張需求單，不列入比對
SKIPPED = (EXCLUDED, NOTREG, REDUCED, ATTACH)
RANK = {EXCLUDED: -1, NOTREG: -1, REDUCED: -1, ATTACH: -1, OK: 0, CONFIRMED: 1, FIXED: 1, CHECK: 2, DIFF: 3}
STATUSES = (OK, CONFIRMED, FIXED, CHECK, DIFF)


SRC_LEDGER, SRC_REG = "殘值處理清冊", "清冊"
DATE_FIELDS = ("購置日期", "入帳日期")


def ledger_value(fname, item: LedgerItem | None):
    """殘值處理清冊上這個欄位的值；沒有殘值處理清冊品項、或殘值處理清冊沒有這個欄位（入帳日期）時回傳 None。"""
    if item is None:
        return None
    if fname == "編號":
        return item.item_id
    if fname == "分號":
        return item.sub_no
    if fname == "名稱":
        return item.name
    if fname in ("廠牌", "型式"):  # 殘值處理清冊是「廠牌/型式」合併一格
        parts = item.brand_model.split("/", 1)
        return parts[0] if fname == "廠牌" else (parts[1] if len(parts) > 1 else "")
    if fname == "單價":
        return item.unit_price
    if fname == "購置日期":
        return item.buy_date
    return None


def register_value(fname, reg: "RegisterItem | None"):
    return None if reg is None else reg.values.get(fname)


def _sub(s):
    """分號比對用：只有數字，像數字的字母（結尾的 O 也是）都當數字；前面的 0 不算。"""
    s = norm_code(s).translate(_CODE_CONFUSE)
    return s.lstrip("0") or "0"


def match_key(item_id, sub_no):
    """比對用的「編號-分號」：分號 0000123 和 123 視為相同（和清冊的查法一致）。"""
    return f"{norm_code(item_id)}-{_sub(sub_no)}"


def same(fname, x, y):
    """比較兩個來源的同一欄位 → OK / DIFF / CHECK（中文只差一點，可能是辨識錯字）。"""
    if fname == "編號":
        return OK if norm_code(x) == norm_code(y) else DIFF
    if fname == "分號":  # 0000123 和 123 視為相同
        return OK if _sub(x) == _sub(y) else DIFF
    if fname == "單價":
        a, b = parse_number(x), parse_number(y)
        return OK if a is not None and b is not None and abs(a - b) < 0.005 else DIFF
    if fname in DATE_FIELDS:
        a, b = parse_date(x), parse_date(y)
        return OK if a and a == b else DIFF
    a, b = norm_text(x), norm_text(y)
    if a == b or a.translate(_ONE_DASH_EQ) == b.translate(_ONE_DASH_EQ):  # 周圍的字都相同，只差「一」和「-」
        return OK
    if fname == "名稱" and (b.startswith(a + "/") or a.startswith(b + "/")):  # 「名稱/別名」
        return OK
    if a and b and (a.replace(".", "") == b.replace(".", "") or a.replace(",", ".") == b.replace(",", ".")):
        return CHECK  # 只差一個「.」（辨識漏掉或讀成「,」）：要人確認
    if a and b and near(a, b):
        return CHECK  # 近似：多半是辨識錯字，要人確認（不自動當成一致）
    return DIFF


_OCR_LOOKALIKE = str.maketrans({"O": "0", "o": "0", "Q": "0", "D": "0", "I": "1", "l": "1", "L": "1", "|": "1", "i": "1",
                                "S": "5", "s": "5", "B": "8", "Z": "2", "z": "2", "G": "6", " ": "", "　": ""})


def near(a: str, b: str) -> bool:
    """文字欄位「近似」（多半是辨識錯字，要人確認）：
    - 有中文：相似度 ≥ 0.6（差一兩個字）
    - 英數字（型式、廠牌）：只差在辨識常搞混的字（O/0、l/1、S/5、B/8…）或空白；
      數字本身不同（AB-123 和 AB-124）是真的不同，不算近似"""
    if re.search(_CJK, a + b):
        return difflib.SequenceMatcher(None, a, b).ratio() >= 0.6
    return a.translate(_OCR_LOOKALIKE).upper() == b.translate(_OCR_LOOKALIKE).upper()


def compare_field(fname, form_val, item: LedgerItem | None, reg: "RegisterItem | None" = None):
    """需求單的一個欄位，和殘值處理清冊、清冊分別比對（殘值處理清冊與清冊都是系統產出、彼此一致，不互相比）。
    回傳 (需求單顯示值, 殘值處理清冊值, 清冊值, 結果, 說明)；殘值處理清冊、清冊都沒有這個欄位時回傳 None（不列入）。"""
    fv = (form_val or "").strip()
    lv, rv = ledger_value(fname, item), register_value(fname, reg)
    if lv is None and rv is None:
        return None
    if fname == "單價" and rv is not None and parse_number(rv) is not None:
        rv = fmt_num(parse_number(rv))  # 清冊是純數字，加千分位和殘值處理清冊一致
    disp = fv
    if fname == "單價" and parse_number(fv) is not None:
        disp = fmt_num(parse_number(fv))
    elif fname in DATE_FIELDS and parse_date(fv):
        disp = fmt_date(parse_date(fv))

    # 需求單讀不到
    if fname in NUMERIC_FIELDS and numeric_key(fname, fv) is None:
        return disp, lv, rv, CHECK, "需求單上讀不到" + ("數字" if fname == "單價" else "日期" if fname in DATE_FIELDS else "編號")
    if fname not in NUMERIC_FIELDS and not fv:
        if all(not norm_text(v) for v in (lv, rv) if v is not None):
            return disp, lv, rv, OK, ""
        return disp, lv, rv, CHECK, "需求單此欄空白或讀不到"

    fails = {}  # 來源 -> 結果
    for src, v in ((SRC_LEDGER, lv), (SRC_REG, rv)):
        if v is not None:
            r = same(fname, fv, v)
            if r != OK:
                fails[src] = r
    if not fails:
        return disp, lv, rv, OK, ""
    res = DIFF if DIFF in fails.values() else CHECK
    why = f"需求單與{'、'.join(fails)}不同"
    if res == CHECK:
        why = f"近似：需求單和{'、'.join(fails)}只差一點，多半是辨識錯字；看掃描圖沒問題就按「欄位無異常」"
    return disp, lv, rv, res, why


# ---------------------------------------------------------------- 錯字對照表

TYPO_FILE = "錯字對照表.json"
TEXT_FIELDS = ("名稱", "廠牌", "型式")  # 只有文字欄位會自動更正；編號、分號、單價、日期一律要完全一致


class Typos:
    """辨識錯字對照表：{欄位: {辨識結果: 正確值}}，存在「設定與紀錄」資料夾的 錯字對照表.json（可以用記事本改）。

    使用者把文字欄位標成「無異常」（掃描圖上的字其實是對的，只是辨識錯）時，
    記下「辨識結果 → 清冊（或殘值處理清冊）上的值」；下次辨識出一樣的錯字就自動更正，並在說明寫「已自動更正」。"""

    def __init__(self, path: Path | None = None):
        self.path = path
        self.map: dict[str, dict[str, str]] = {}
        if path and path.exists():
            try:
                d = json.loads(path.read_text(encoding="utf-8"))
                self.map = {f: {str(k): str(v) for k, v in (d.get(f) or {}).items()} for f in TEXT_FIELDS}
            except (OSError, ValueError, AttributeError):
                self.map = {}

    def fix(self, fname, text):
        """有對照就回傳正確值，沒有回傳 None。"""
        if fname not in TEXT_FIELDS or not text:
            return None
        return self.map.get(fname, {}).get(norm_text(text))

    def learn(self, fname, wrong, right) -> bool:
        """記下一筆錯字。差太多的（相似度 < 0.5，多半不是辨識錯字，例如別名）不記。"""
        w, r = norm_text(wrong), (right or "").strip()
        if fname not in TEXT_FIELDS or not w or not r or w == norm_text(r):
            return False
        if difflib.SequenceMatcher(None, w, norm_text(r)).ratio() < 0.5:
            return False
        if self.map.get(fname, {}).get(w) == r:
            return False
        self.map.setdefault(fname, {})[w] = r
        return True

    def save(self):
        if not self.path:
            return
        data = {"說明": "辨識錯字對照表：欄位 → {辨識結果: 正確值}。可以直接刪改；整個檔案刪掉就重新開始記。"}
        data.update({f: dict(sorted(m.items())) for f, m in self.map.items() if m})
        self.path.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")


def load_typos() -> Typos:
    return Typos(data_path(TYPO_FILE))


def learn_typos(details, typos: Typos | None = None) -> int:
    """從使用者確認無異常的欄位學錯字：details 是 (需求單, 殘值處理清冊品項, 欄位, 需求單值, 殘值處理清冊值, 結果, 說明, 清冊值)。
    回傳新記的筆數（有新的就存檔）。"""
    typos = typos or load_typos()
    n = 0
    for d in details:
        f, _item, fname, _fv, lv, res, _why, rv = d[:8]
        if res == OK or fname not in TEXT_FIELDS or fname in getattr(f, "orig", {}):
            continue
        raw = f.values.get(fname, "")
        if raw and typos.fix(fname, raw):
            continue  # 已經自動更正過
        if typos.learn(fname, raw, rv if rv else lv):
            n += 1
    if n:
        typos.save()
    return n


class Matcher:
    """逐張比對需求單與殘值處理清冊、清冊（介面可以每辨識完一頁就比對一頁）。

    ledger 是 None 時是「第一輪檢查」：還沒登錄系統、沒有殘值處理清冊，只和清冊比對，
    並檢查清冊上的資料狀態（不是現存的，多半已經報廢過，系統登錄不了）。"""

    def __init__(self, ledger: list[LedgerItem] | None, register: "Register | None" = None, typos: Typos | None = None,
                 ov: "Overrides | None" = None):
        self.typos = typos if typos is not None else load_typos()
        self.ov = ov  # 第二輪：看哪些頁已登錄
        self.first_round = ledger is None
        self.by_key = {}
        for it in ledger or []:
            self.by_key.setdefault(it.mkey, []).append(it)
        self.register = register
        self.seen = {}

    def check(self, f: FormResult):
        """回傳 (row, details)。row = (需求單, 殘值處理清冊品項或 None, 結果, 說明)
        details 每筆 = (需求單, 殘值處理清冊品項, 欄位, 需求單值, 殘值處理清冊值, 結果, 說明, 清冊值)"""
        details = []
        row = self._check(f, details)
        return row, details

    def _reg_lookup(self, item_id, sub_no):
        return self.register.lookup(item_id, sub_no) if self.register else None

    def _check(self, f: FormResult, details: list):
        by_key, seen = self.by_key, self.seen
        if not f.ok:
            return (f, None, CHECK, f.note)
        if self.first_round:
            return self._check_register(f, details)
        return self._check_ledger(f, details)

    def _check_ledger(self, f: FormResult, details: list):
        """第二輪：不再比需求單上寫的內容，只確認「已登錄的品項」和殘值處理清冊上的品項一致（編號、分號），
        避免登錄系統時打錯或漏掉。殘值處理清冊和清冊都是同一個財產系統匯出的，內容不用再互相比對。
        殘值處理清冊上有、但沒有任何已登錄頁對到的，會列在「殘值處理清冊未對應」。"""
        by_key, seen = self.by_key, self.seen
        reg = self._reg_lookup(f.values.get("編號"), f.values.get("分號"))
        if reg is not None and is_reduced_status(reg.status):
            f.base = REDUCED
            return reduced_row(f, reg)
        registered = self.ov is None or self.ov.is_registered(f)
        cand = by_key.get(f.mkey)
        note = []
        if f.mkey in seen:
            note.append(f"與 {seen[f.mkey]} 的編號重複")
        seen.setdefault(f.mkey, f"{f.file} {page_text(f)}")
        if not cand and ambiguous_subs(f.values.get("分號")):
            f.base = CHECK
            return (f, None, CHECK, AMBIGUOUS_MSG.format(s=f.values.get("分號", "").strip()))
        if not cand:
            msg = (f"殘值處理清冊上沒有 {f.key}：已登錄，卻不在殘值處理清冊裡（漏掉了？）" if registered else
                   f"殘值處理清冊上沒有 {f.key}，第 2 步也沒有登錄成功的紀錄：請確認有沒有登錄")
            for fname in ("編號", "分號"):
                details.append((f, None, fname, f.values.get(fname, ""), None, DIFF, "殘值處理清冊上沒有這筆",
                                register_value(fname, reg)))
            f.base = DIFF
            return (f, None, DIFF, "；".join([msg, *note]))
        item = cand[0]
        if len(cand) > 1:
            note.append(f"殘值處理清冊中有 {len(cand)} 筆相同編號")
        item.matched_by.append(f)
        worst = CHECK if note else OK
        if not registered:  # 殘值處理清冊上有就表示登錄了（可能是自己在系統裡登錄的），只附註
            note.append("第 2 步沒有登錄成功的紀錄，但殘值處理清冊上有這筆")
        tag = "已登錄" if registered else "需求單"
        for fname in ("編號", "分號"):  # 主要：編號、分號對得上
            why = f"{tag}的品項在殘值處理清冊上"
            if fname in f.orig:
                why += f"；已人工更正，原辨識「{f.orig[fname][0]}」"
            elif f.locked:
                why += "；已人工確認"
            details.append((f, item, fname, f.values.get(fname, ""), ledger_value(fname, item), OK,
                            why, register_value(fname, reg)))
        name = ledger_value("名稱", item)
        if name:  # 殘值處理清冊上的名稱：方便認出是哪一件（只是參考，不比對）
            details.append((f, item, "名稱", "", name, OK, "殘值處理清冊上的名稱（參考，不比對）", None))
        f.base = worst
        return (f, item, worst, "；".join(note))

    def _check_register(self, f: FormResult, details: list):
        """第一輪：只和清冊比對。"""
        R = self.register
        if R is None:
            return (f, None, CHECK, "未提供清冊，無法檢查")
        note = []
        reg = R.lookup(f.values.get("編號"), f.values.get("分號"))
        if reg is None and not f.locked:  # 落選的辨識結果中有對得上的 → 多半是辨識誤差（人工確認過編號的不換）
            for a, b in f.alt_pairs():
                reg = R.lookup(a, b)
                if reg is not None:
                    note.append(f"編號辨識不穩定（{f.key} 或 {a}-{b}），已依 {a}-{b} 比對，請看圖確認")
                    break
        if reg is None and ambiguous_subs(f.values.get("分號")):
            f.base = CHECK
            return (f, None, CHECK, AMBIGUOUS_MSG.format(s=f.values.get("分號", "").strip()))
        if reg is None:
            msg = f"清冊中找不到此編號 {f.key}（編號、分號可能寫錯，或已不在清冊中）"
            # 同一編號下，名稱、單價、購置日期都相符的其他分號 → 分號多半寫錯
            alike = [it for it in R.by_id.get(norm_code(f.values.get("編號")), [])
                     if (not it.status or "現存" in it.status) and all((compare_field(fn, f.values.get(fn), None, it) or (0, 0, 0, OK))[3] == OK
                            for fn in ("名稱", "單價", "購置日期"))]
            if alike:
                subs = "、".join(dict.fromkeys(it.values.get("分號", "") for it in alike[:5]))
                msg += f"；同編號的分號 {subs} 名稱、單價、購置日期都相符，分號可能寫錯"
            f.base = DIFF
            return (f, None, DIFF, msg)
        if f.mkey in self.seen:
            note.append(f"與 {self.seen[f.mkey]} 的需求單編號重複")
        self.seen.setdefault(f.mkey, f"{f.file} {page_text(f)}")
        worst = CHECK if note else OK
        if is_reduced_status(reg.status):
            f.base = REDUCED
            return reduced_row(f, reg)
        if reg.status and "現存" not in reg.status:
            note.append(f"清冊上資料狀態為「{reg.status}」，可能已經報廢過，系統會登錄不了")
            worst = DIFF
        f.base = worst
        return self._fields(f, None, reg, worst, note, details)

    def _fields(self, f, item, reg, worst, note, details):
        """逐欄比對，結果加進 details；回傳整頁的 row。"""
        for fname in FORM_FIELDS:
            raw = f.values.get(fname)
            auto = None if fname in f.orig else self.typos.fix(fname, raw)  # 人工更正過的不動
            out = compare_field(fname, auto or raw, item, reg)
            if out is None:
                continue  # 殘值處理清冊、清冊都沒有這個欄位
            fv, lv, rv, res, why = out
            if auto:
                why = "；".join(x for x in (why, f"已自動更正：辨識「{raw}」→「{auto}」（錯字對照表）") if x)
                note.append(f"{fname}已自動更正（辨識「{raw}」→「{auto}」）")
            if res == DIFF and any((compare_field(fname, a, item, reg) or (0, 0, 0, DIFF))[3] == OK
                                   for a in f.alts.get(fname, [])):
                res, why = CHECK, "多次辨識結果不同，其中一次相符，請看掃描圖確認"
            elif res == OK and f.alts.get(fname):
                why = "多次辨識結果不同，已採多數"
            if fname not in f.values:
                res, why = CHECK, "需求單上找不到此欄位"
            if fname in f.orig:
                was = f.orig[fname][0]
                why = "；".join(x for x in (why, f"已人工更正，原辨識「{was}」" if was else "已人工輸入（需求單上沒讀到）") if x)
            elif f.locked and fname in ("編號", "分號"):
                why = "；".join(x for x in (why, "已人工確認") if x)
            details.append((f, item, fname, fv, lv, res, why, rv))
            worst = max(worst, res, key=RANK.get)
            if res != OK:
                parts = [f"需求單「{fv}」"]
                if lv is not None:
                    parts.append(f"殘值處理清冊「{lv}」")
                if rv is not None:
                    parts.append(f"清冊「{rv}」")
                note.append(f"{fname}：{'／'.join(parts)}" + (f"（{why}）" if why else ""))
        return (f, item, worst, "；".join(note))


def excluded_row(f):
    return (f, None, EXCLUDED, "已抽除，不列入比對")


def looks_attach(f) -> bool:
    """看起來是附頁：編號、分號都沒讀到，其他欄位也幾乎沒有（照片、附件，或印到第二頁的那張）。
    有讀到編號或分號的（多半是掃描不清楚的需求單）不算，留給使用者更正。"""
    if f.form_like:  # 有需求單標題：是需求單，只是欄位沒讀到（鉛筆記號、污漬），留給使用者更正
        return False
    return not f.ok and not str(f.values.get("編號") or "").strip() and not str(f.values.get("分號") or "").strip() \
        and len(f.values) <= 3


def attach_row(f, auto: bool):
    whose = f"第{f.attach_to}頁的附頁" if f.attach_to else "附頁（同一個檔案前面沒有需求單，請確認）"
    return (f, None, ATTACH, whose + "，不列入比對" + ("（自動判斷：這頁沒有需求單表格）" if auto else ""))


def assign_attachments(forms, ov: "Overrides | None"):
    """依頁序把附頁歸到同一個檔案前一張需求單（拆開的每一件算同一張）。"""
    last = {}
    for f in forms:
        if ov is not None and ov.is_attach(f):
            f.attach_to = last.get(f.file, 0)
        else:
            f.attach_to = 0
            last[f.file] = f.page


def notreg_row(f, reason=""):
    return (f, None, NOTREG, f"系統無法登錄{'（' + reason + '）' if reason else ''}，不列入比對")


def is_reduced_status(status) -> bool:
    """清冊 B 欄（資料狀態）是「已減損」。"""
    st = str(status or "")
    return "減損" in st and "現存" not in st


def reduced_row(f, reg=None):
    return (f, None, REDUCED, "清冊上資料狀態為「已減損」：已經報廢過，不用登錄系統；第 3 步查當時的殘值處理清冊單號")


RANGE_MAX = 300  # 一張需求單最多拆幾件（超過多半是辨識錯，不拆）


_SUB_SEP = r"[、,;.丶及和]"  # 好幾段分號之間的分隔（全形，，；．先經 NFKC 轉成半形）
SUB_WIDTH = 7  # 系統裡的分號是 7 位數（0000123）


def _merged_range(raw: str):
    """兩個分號中間的符號整個沒讀到（0 0 0 01 2 3 0000124、0000123 0000124）→ (起號, 迄號)。
    沒讀到的可能是「-」也可能是「、」（0000123、0000125 和 0000123-0000125 讀起來一模一樣，
    猜成一段會多出 0000124），所以只有兩個號碼剛好連號（「-」和「、」結果一樣）才拆；
    其他的回傳 None，畫面提示用更正自己填。必須剛好兩個完整的 7 位數、第 7 位和第 8 位之間有空白或其他字。"""
    pos = [i for i, ch in enumerate(raw) if ch in "0123456789OoQDIl|"]
    if len(pos) != 2 * SUB_WIDTH or pos[SUB_WIDTH] - pos[SUB_WIDTH - 1] < 2:
        return None
    d = norm_code("".join(raw[i] for i in pos))
    if not d.isdigit() or int(d[SUB_WIDTH:]) != int(d[:SUB_WIDTH]) + 1:
        return None
    return d[:SUB_WIDTH], d[SUB_WIDTH:]


def sub_range(s) -> list[str] | None:
    """分號寫一段或好幾段 → 每一件的分號，補零照第一個號碼的位數。可以寫：
    0000001-0000009、0000001~0000009、1至9、迄號只寫後幾位（0000001-9），
    或連號、跳號混在一起（0000001-0000003、0000005、0000007-9）；後面的號碼只寫後幾位時用第一個號碼補齊。
    只有一個分號、或看起來是辨識錯（迄號比起號小、000-0123、有分號 0、超過 RANGE_MAX 件）就回傳 None。"""
    t = unicodedata.normalize("NFKC", re.sub(r"[至到]", "-", str(s or "")))
    t = re.sub(r"(?<=\d)\s*[一ㄧ]\s*(?=\d)", "-", t)  # 「-」常被讀成「一」，前後還有空白（0000123 一 0000124）
    parts = [x for x in re.split(_SUB_SEP, t) if x.strip()]
    segs = []
    for x in parts:
        m = re.fullmatch(r"(\d+)(?:-(\d+))?", norm_code(x))
        if not m:
            return None
        seg = (m.group(1), m.group(2))
        if seg[1] is None and len(seg[0]) > SUB_WIDTH:  # 超過 7 位數：多半是「-」沒讀到，兩個分號黏在一起
            seg = _merged_range(x)
            if seg is None:
                return None  # 分不出來就不拆（一列，可以用更正自己填）
        segs.append(seg)
    if not segs or (len(segs) == 1 and segs[0][1] is None):
        return None  # 只有一個分號
    base = segs[0][0]

    def full(x, ref):  # 只寫後幾位：前面用 ref 補齊（0000001-9 → 0000009）
        return ref[:len(ref) - len(x)] + x if len(x) < len(ref) else x

    nums = []
    for a, b in segs:
        a = full(a, base)
        if b is None:
            nums.append(int(a))
            continue
        if len(b) > len(a) and a.startswith("0"):
            return None  # 例如 000-0123：多半是分號中間多讀到一個「-」
        lo, hi = int(a), int(full(b, a))
        if hi <= lo:
            return None
        nums += range(lo, hi + 1)
        if len(nums) > RANGE_MAX:
            return None
    nums = list(dict.fromkeys(nums))  # 重複的只算一次
    if len(nums) < 2 or len(nums) > RANGE_MAX or 0 in nums:
        return None
    w = len(base) if base.startswith("0") else 0
    return [str(n).zfill(w) for n in nums]


def ambiguous_subs(s) -> bool:
    """分號讀到好幾個號碼黏在一起（例如 0000123 0000124 0000126：「-」和「、」都沒讀到），分不出怎麼拆。"""
    return sub_range(s) is None and len(re.sub(r"\D", "", norm_code(s))) > SUB_WIDTH


AMBIGUOUS_MSG = ("分號讀到好幾個號碼（{s}），中間的「-」或「、」沒讀到，分不出是一段還是跳號："
                 "請按「更正編號／分號」照紙本填（例如 0000123-0000124、0000126），會拆成每一件一列")


def split_form(f: FormResult) -> list[FormResult]:
    """一張需求單寫一段分號 → 拆成每一件一個 FormResult（共用掃描圖；名稱、單價、日期每一件都一樣）。
    不是一段就回傳 [f]。拆開後每一件各自比對、各自標記（識別碼用編號＋那一件的分號）。"""
    if not f.ok:
        return [f]
    subs = sub_range(f.values.get("分號"))
    if not subs:
        return [f]
    out = []
    for k, s in enumerate(subs, 1):
        c = copy.copy(f)
        c.values = {**f.values, "分號": s}
        c.alts = {fn: a for fn, a in f.alts.items() if fn != "分號"}
        c.orig, c.manual, c.locked = {}, False, f.locked
        c.part, c.range_sub = (k, len(subs)), f.values.get("分號", "")
        c.parent_sig, c.parent_locked = Overrides.excl_sig(f), f.locked
        c.ocr_key = f"{norm_code(c.values.get('編號'))}-{norm_code(s)}"
        out.append(c)
    return out


def expand_forms(forms, ov: "Overrides | None" = None) -> list[FormResult]:
    """辨識好的頁 → 比對用的每一件（先套整頁的人工更正，例如改了整段分號，再拆）。"""
    out = []
    for f in forms:
        if ov is not None:
            ov.apply_correction(f)
        out += split_form(f)
    return out


def page_text(f) -> str:
    """「第3頁」；一張拆成好幾件時「第3頁（2/9）」。"""
    return f"第{f.page}頁" + (f"（{f.part[0]}/{f.part[1]}）" if f.part else "")


def skip_row(f, ov: "Overrides | None"):
    """抽除或標記無法登錄的頁面回傳對應的 row；要比對的回傳 None。"""
    if ov is None:
        return None
    if ov.is_excluded(f):
        return excluded_row(f)
    if ov.is_attach(f):
        return attach_row(f, ov.attach_flag(f) is None)
    if ov.is_notreg(f):
        return notreg_row(f, ov.notreg_reason(f))
    return None


def match(forms: list[FormResult], ledger: list[LedgerItem] | None, ov: "Overrides | None" = None,
          register: "Register | None" = None):
    """比對全部需求單（ledger 是 None 時為第一輪檢查，只和清冊比對）。
    抽除、無法登錄的頁面不參與比對（也不會佔用殘值處理清冊品項）；人工更正的編號、分號會先套用。"""
    for it in ledger or []:
        it.matched_by = []
    if ov is not None:
        for f in forms:
            ov.apply_correction(f)  # 先套更正（輸入了編號的頁就不是附頁），再決定附頁屬於哪一張
    assign_attachments(forms, ov)
    m = Matcher(ledger, register, ov=ov)
    rows, details = [], []
    for f in forms:
        if ov is not None:
            ov.apply_correction(f)
        skip = skip_row(f, ov)
        if skip:
            rows.append(skip)
            continue
        row, det = m.check(f)
        rows.append(row)
        details += det
    return rows, details


# ---------------------------------------------------------------- 人工確認


class Overrides:
    """人工確認紀錄：使用者檢查後標記為「無異常」的欄位或整頁。

    存成 JSON，下次執行同一份掃描檔時自動沿用。紀錄的識別碼包含辨識到的值與殘值處理清冊的值，
    只要其中一邊變了（例如重新掃描、殘值處理清冊更新），舊的確認就不會套用。
    """

    def __init__(self, path: Path | None):
        self.path = path
        self.pages, self.fields, self.excluded, self.fixed = {}, {}, {}, {}
        self.notreg, self.keys, self.registered = {}, {}, {}
        self.docs = {}  # 已減損頁查到的當時單號（無法登錄的存在 notreg 裡）
        self.attach = {}  # 人工設為附頁（on=True）或不是附頁（on=False）；沒紀錄的照自動判斷
        self.fixed_fields = {}  # 單一欄位「已修改」（紙本這一格改好了）；識別碼和欄位無異常一樣（field_sig）
        if path and path.exists():
            try:
                d = json.loads(path.read_text("utf-8"))
                self.pages, self.fields = d.get("pages", {}), d.get("fields", {})
                self.excluded, self.fixed = d.get("excluded", {}), d.get("fixed", {})
                self.notreg, self.keys = d.get("notreg", {}), d.get("keys", {})
                self.registered = d.get("registered", {})
                self.docs = d.get("docs", {})
                self.attach = d.get("attach", {})
                self.fixed_fields = d.get("fixed_fields", {})
            except (ValueError, OSError):
                pass

    # 無法登錄：系統查不到、或之前已報廢過的品項
    def is_notreg(self, f):
        return self.excl_sig(f) in self.notreg

    def notreg_reason(self, f):
        v = self.notreg.get(self.excl_sig(f))
        return v.get("reason", "") if isinstance(v, dict) else ""

    def notreg_time(self, f):
        v = self.notreg.get(self.excl_sig(f))
        return v.get("time", "") if isinstance(v, dict) else ""

    def set_notreg(self, f, on: bool, reason: str = ""):
        sig = self.excl_sig(f)
        if on:
            self.notreg[sig] = {"time": dt.datetime.now().strftime("%Y-%m-%d %H:%M"), "reason": reason}
        else:
            self.notreg.pop(sig, None)  # 查到的當時單號一起消失
        self.save()

    # 已登錄：書籤回報登錄成功（或使用者自己標）的頁。之後複製登錄清單不再列入，
    # 再登錄時系統當然找不到它（已經建立了），所以失敗的結果也不會把它標成「無法登錄」
    def is_registered(self, f):
        return self.excl_sig(f) in self.registered

    def registered_time(self, f):
        v = self.registered.get(self.excl_sig(f))
        return v.get("time", "") if isinstance(v, dict) else ""

    def set_registered(self, f, on: bool, note: str = "", save: bool = True):
        sig = self.excl_sig(f)
        if on:
            self.registered[sig] = {"time": dt.datetime.now().strftime("%Y-%m-%d %H:%M"), "note": note}
        else:
            self.registered.pop(sig, None)
        if save:
            self.save()

    # 無法登錄品項當時的殘值處理清冊單號（書籤「查當時單號」查回來的）
    def notreg_doc(self, f) -> tuple[str, str, str, str]:
        """(單號, 案名, 入帳日期, 備註)；還沒查過是空字串。"""
        v = self.notreg.get(self.excl_sig(f))
        if not isinstance(v, dict):
            v = self.docs.get(self.excl_sig(f))
        if not isinstance(v, dict):
            return "", "", "", ""
        return v.get("doc_no", ""), v.get("doc_name", ""), v.get("doc_date", ""), v.get("doc_note", "")

    def set_notreg_doc(self, f, no: str, date: str, note: str, name: str = "", save: bool = True):
        v = self.notreg.get(self.excl_sig(f))
        if not isinstance(v, dict):  # 不是無法登錄（已減損的頁）：另外存
            v = self.docs.setdefault(self.excl_sig(f), {})
        v.update(doc_no=no, doc_name=name, doc_date=date, doc_note=note)
        if save:
            self.save()
        return True

    # 人工更正編號、分號（辨識錯，或紙本已改正）
    def correction(self, f) -> dict:
        return self.keys.get(self.excl_sig(f), {})

    def set_correction(self, f, values: dict | None, sig: str | None = None):
        """sig：直接指定識別碼（例如一段分號拆開的頁，改整段時存在拆開前那一頁）。"""
        sig = sig or self.excl_sig(f)
        values = {k: v.strip() for k, v in (values or {}).items() if v and v.strip()}
        if values:
            self.keys[sig] = values
        else:
            self.keys.pop(sig, None)
        self.save()

    def apply_correction(self, f):
        """把人工更正的值套到辨識結果：先還原成原辨識值，再套目前的更正（可以重複呼叫）。"""
        for fname, (v, alts) in f.orig.items():
            f.values[fname] = v
            if alts:
                f.alts[fname] = alts
        f.orig = {}
        f.locked = False
        if f.manual:  # 先回到「沒讀到編號」的狀態
            f.ok = f.manual = False
        if not f.ok:
            # 沒讀到編號或分號的頁：使用者自己輸入了編號和分號，就照它比對（其他沒讀到的欄位會是需確認）
            corr = self.correction(f)
            if norm_code(corr.get("編號")) and norm_code(corr.get("分號")):
                f.ok = f.manual = f.locked = True
                for fname, v in corr.items():
                    if norm_code(v) != norm_code(f.values.get(fname)):  # 讀得到、沒改的不算更正
                        f.orig[fname] = (f.values.get(fname, ""), f.alts.pop(fname, []))
                        f.values[fname] = v
            return
        corr = self.correction(f)
        # 有紀錄＝使用者在更正視窗按過確定（值和辨識的一樣也算：確認這就是正確的編號）；拆開的每一件看整段有沒有確認過
        f.locked = bool(corr) or f.parent_locked
        for fname, v in corr.items():
            if norm_code(v) != norm_code(f.values.get(fname)):
                f.orig[fname] = (f.values.get(fname, ""), f.alts.pop(fname, []))
                f.values[fname] = v

    # 已修改：和抽除一樣以檔名＋頁碼＋編號識別（重新比對後說明文字變了也不會失效）
    def is_fixed(self, f):
        return self.excl_sig(f) in self.fixed

    def fixed_time(self, f):
        return self.fixed.get(self.excl_sig(f), "")

    def set_fixed(self, f, on: bool):
        self._set("fixed", self.excl_sig(f), on)

    # 單一欄位已修改：一頁有好幾格錯時，一格一格標（整頁的「已修改」見上面）
    def has_fixed_field(self, d):
        return self._match("fixed_fields", self.field_sig(d)) is not None

    def set_fixed_field(self, d, on: bool):
        self._set("fixed_fields", self.field_sig(d), on)

    def has_fixed_fields(self, f):
        prefix = f"{f.file}|{f.page}|"
        return any(k.startswith(prefix) for k in self.fixed_fields)

    def clear_fixed_fields(self, f):
        """取消這一頁所有欄位的已修改（取消整頁已修改時一起取消）。"""
        prefix = f"{f.file}|{f.page}|"
        for k in [k for k in self.fixed_fields if k.startswith(prefix)]:
            del self.fixed_fields[k]
        self.save()

    # 附頁：自動判斷（looks_attach），使用者可以改（設為附頁／不是附頁）
    def attach_flag(self, f):
        v = self.attach.get(self.excl_sig(f))
        return v.get("on") if isinstance(v, dict) else None

    def is_attach(self, f):
        flag = self.attach_flag(f)
        return looks_attach(f) if flag is None else bool(flag)

    def set_attach(self, f, on: bool):
        sig = self.excl_sig(f)
        if on == looks_attach(f):
            self.attach.pop(sig, None)  # 和自動判斷一樣就不用記
        else:
            self.attach[sig] = {"on": on, "time": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}
        self.save()

    # 抽除：以檔名＋頁碼＋辨識到的編號識別（不含比對結果，抽除後重新比對也不會失效；
    # 用辨識當下的編號，人工更正編號後也不會失效）
    @staticmethod
    def excl_sig(f):
        # 沒讀到編號、使用者自己輸入的頁（manual）仍用「沒讀到」識別，輸入前後的紀錄才對得上
        return f"{f.file}|{f.page}|{(f.ocr_key or f.key) if f.ok and not f.manual else ''}"

    def is_excluded(self, f):
        return self.excl_sig(f) in self.excluded

    def excluded_time(self, f):
        return self.excluded.get(self.excl_sig(f), "")

    def set_excluded(self, f, on: bool):
        self._set("excluded", self.excl_sig(f), on)

    @staticmethod
    def page_sig(row):
        f, item, res, note = row
        return f"{f.file}|{f.page}|{f.key if f.ok else ''}|{res}|{note}"

    @staticmethod
    def field_sig(d):
        f, fname, fv, lv = d[0], d[2], d[3], d[4]
        rv = d[7] if len(d) > 7 else None
        return f"{f.file}|{f.page}|{fname}|{fv}|{lv}" + (f"|{rv}" if rv is not None else "")

    def _match(self, name, sig):
        """紀錄裡對應這個簽章的鍵；空白不算（辨識結果拿掉中文旁的空白以前存的紀錄也對得上）。沒有回傳 None。"""
        table = getattr(self, name)
        if sig in table:
            return sig
        ver = getattr(self, "_ver", 0)
        cache = getattr(self, "_loose", {})
        if cache.get(name, (None,))[0] != ver:
            cache[name] = (ver, {re.sub(r"\s+", "", k): k for k in table})
            self._loose = cache
        k = cache[name][1].get(re.sub(r"\s+", "", sig))
        if k is not None and k not in table:  # 別處直接刪掉的（例如取消整頁已修改）：重建
            cache.pop(name)
            return self._match(name, sig)
        return k

    def has_page(self, row):
        return self._match("pages", self.page_sig(row)) is not None

    def was_checked(self, f) -> bool:
        """這頁曾經按過「整頁無異常」（第一輪的標記也算：第二輪結果不同，標記不會套用，但可以註明已人工檢查）。"""
        prefix = f"{f.file}|{f.page}|{f.key if f.ok else ''}|"
        return any(k.startswith(prefix) for k in self.pages)

    def has_field(self, d):
        return self._match("fields", self.field_sig(d)) is not None

    def set_page(self, row, on: bool):
        self._set("pages", self.page_sig(row), on)

    def set_field(self, d, on: bool):
        self._set("fields", self.field_sig(d), on)

    def _set(self, name, sig, on):
        table = getattr(self, name)
        if on:
            table[sig] = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        else:
            table.pop(self._match(name, sig) or sig, None)
        self._ver = getattr(self, "_ver", 0) + 1
        self.save()

    @contextlib.contextmanager
    def batch(self):
        """一次改很多頁時，最後只存一次檔。"""
        self._hold = getattr(self, "_hold", 0) + 1
        try:
            yield self
        finally:
            self._hold -= 1
            self.save()

    def save(self):
        if self.path and not getattr(self, "_hold", 0):
            self.path.write_text(json.dumps({"pages": self.pages, "fields": self.fields, "excluded": self.excluded,
                                             "fixed": self.fixed, "notreg": self.notreg, "keys": self.keys,
                                             "registered": self.registered, "docs": self.docs,
                                             "attach": self.attach, "fixed_fields": self.fixed_fields},
                                            ensure_ascii=False, indent=1), "utf-8")


def effective(row, det, ov: Overrides | None):
    """套用人工確認後的 (row, details)。"""
    if ov is None or row[2] in SKIPPED:
        return row, det
    f, item, res, note = row
    page_ok = res != OK and ov.has_page(row)
    new_det, confirmed, fixed = [], [], []
    worst = OK if page_ok else f.base
    for d in det:
        r, why = d[5], d[6]
        if r != OK and ov.has_fixed_field(d):  # 這一格紙本改好了（比整頁無異常優先）
            why = f"原判定：{r}，紙本已修改"
            r = FIXED
            fixed.append(d[2])
        elif r != OK and (page_ok or ov.has_field(d)):
            why = f"原判定：{r}，已人工確認無誤"
            r = CONFIRMED
            confirmed.append(d[2])
        new_det.append(d[:5] + (r, why) + tuple(d[7:]))
        worst = max(worst, r, key=RANK.get)
    if not det:  # 找不到編號、讀不到表格等，只能整頁確認
        worst = CONFIRMED if page_ok else res
    elif worst in (OK, CONFIRMED, FIXED) and (confirmed or fixed or page_ok):
        worst = FIXED if fixed else CONFIRMED  # 有一格是改過的，整頁就是已修改
    if page_ok:
        note = f"【整頁已人工確認無誤】{note}"
    elif confirmed or fixed:  # 拿掉已處理欄位的那段說明，另外註明
        done = confirmed + fixed
        parts = [p for p in note.split("；") if p and not any(p.startswith(c + "：") for c in done)]
        if confirmed:
            parts.append(f"已人工確認：{'、'.join(confirmed)}")
        note = "；".join(parts)
    if fixed:
        note = f"【已修改：{'、'.join(fixed)}】{note}"
    # 已修改：紙本已改好，整頁視為完成（保留原判定，欄位明細不變）
    if worst in (DIFF, CHECK) and ov.is_fixed(f):
        note = f"【已修改，原判定：{worst}】{note}"
        worst = FIXED
    return (f, item, worst, note), new_det


def can_fix(row) -> bool:
    """這一頁可以勾「已修改」嗎？（有問題的頁才需要；已抽除的不行）"""
    return row[2] in (DIFF, CHECK, FIXED)


def apply_overrides(rows, details, ov: Overrides | None):
    by_form = {}
    for d in details:
        by_form.setdefault(id(d[0]), []).append(d)
    new_rows, new_details = [], []
    for row in rows:
        r, det = effective(row, by_form.get(id(row[0]), []), ov)
        new_rows.append(r)
        new_details += det
    return new_rows, new_details


OVERRIDE_FILE = "人工確認紀錄.json"
LAYOUT_FILE = "介面設定.json"


# ---------------------------------------------------------------- 登錄系統（給財產系統的書籤）

REG_READY = (OK, CONFIRMED, FIXED)  # 這些狀態的需求單可以登錄


def _sub_sort(s):
    return (0, int(s), "") if s.isdigit() else (1, 0, s)


def _ranges(subs):
    """[180,181,182,190] → '180-182,190'（純數字分號合併連續的；其他照原樣）。"""
    nums = sorted({int(s) for s in subs if s.isdigit()})
    out, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        out.append(str(nums[i]) if i == j else f"{nums[i]}-{nums[j]}")
        i = j + 1
    out += sorted({s for s in subs if not s.isdigit()})
    return ",".join(out)


SELL_HEADER = "#變賣收入"  # 登錄清單後面附的金額：# 開頭，舊版書籤會當成說明跳過


def sell_amount(price) -> int | None:
    """處理方式是「變賣」時要填的「預估變賣收入」：清冊單價的 1/100，四捨五入到整數。沒有單價回傳 None。"""
    v = parse_number(price)
    if v is None or v < 0:
        return None
    return int((Decimal(str(v)) / 100).quantize(Decimal(1), ROUND_HALF_UP))


def registration_list(rows, register: "Register | None", ov: "Overrides | None" = None, kind: str = ""):
    """第一輪檢查後，可以登錄系統的編號、分號清單（書籤「紙本批次登錄」的格式：一行「編號 分號」，分號可寫範圍）。
    後面附每一件的變賣金額（一行「#變賣收入 編號 分號 金額」），處理方式選「變賣」時書籤用它填「預估變賣收入」。
    rows 要是套用人工確認後的結果。已登錄過的（ov 有紀錄）不列入。回傳 (文字, 列入的 rows, 沒列入的 [(row, 原因)], 類別)。
    kind：這批設定的類別（財產／物品）；空的＝自動，用清冊上數量多的那種。"""
    seen, by_id, included, skipped, kinds, ready = {}, {}, [], [], Counter(), []
    sells = {}  # (編號, 變賣金額) → 分號
    for row in rows:
        f, _item, res, _note = row
        if res in SKIPPED:
            continue
        if ov is not None and ov.is_registered(f):
            skipped.append((row, f"已經登錄過（{ov.registered_time(f)}），不再列入"))
            continue
        if res not in REG_READY:
            skipped.append((row, f"{res}，請先處理（改好紙本後勾「已修改」，或確認沒問題）"))
            continue
        reg = register.lookup(f.values.get("編號"), f.values.get("分號")) if register is not None else None
        if register is not None and reg is None:
            skipped.append((row, "清冊中找不到這個編號；紙本改過的話，請用「更正編號／分號」改成正確的"))
            continue
        k = (norm_code(f.values.get("編號")), _sub(f.values.get("分號")))
        if k in seen:
            skipped.append((row, f"和 {seen[k]} 重複，只列一次"))
            continue
        seen[k] = f"{f.file} {page_text(f)}"
        ready.append((row, k, reg))
        if reg is not None:
            kinds[reg.kind] += 1
    # 書籤一次只能登錄一種（財產、物品是不同頁面）：清冊選了好幾種時，先列數量多的那種，
    # 另一種列在「沒列入」；登錄完、貼回結果後（變成已登錄）再複製一次，就只剩另一種
    forced = bool(kind)
    if not forced:
        kind = kinds.most_common(1)[0][0] if kinds else ""
    for row, k, reg in ready:
        kd = reg.kind if reg is not None else ""
        if kd and kd != kind:
            skipped.append((row, f"這是{kd}，這批設定的類別是{kind}（書籤一次只能登錄一種）："
                                 f"要登錄{kd}，請把「這批的資訊」的類別改成{kd}或「自動判斷」" if forced else
                                 f"這是{kd}，這次的清單是{kind}（書籤一次只能登錄一種）："
                                 f"{kind}登錄完、貼回登錄結果後，再按一次「複製登錄清單」"))
            continue
        by_id.setdefault(k[0], []).append(k[1])
        included.append(row)
        amount = sell_amount(register_value("單價", reg)) if reg is not None else None
        if amount is not None:
            sells.setdefault((k[0], amount), []).append(k[1])
    lines = [f"#PTOOL{kind}報廢"] + [f"{i} {_ranges(subs)}" for i, subs in sorted(by_id.items())]
    lines += [f"{SELL_HEADER} {i} {_ranges(subs)} {amount}" for (i, amount), subs in sorted(sells.items())]
    return "\n".join(lines), included, skipped, kind


def guess_kind(forms, register: "Register | None") -> str:
    """這批是財產還是物品：需求單在清冊上對到的品項多數是哪種；還沒比對時看清冊（只有一種才算）。"""
    if register is None:
        return ""
    kinds = Counter()
    for f in forms:
        reg = register.lookup(f.values.get("編號"), f.values.get("分號")) if f.ok else None
        if reg is not None:
            kinds[reg.kind] += 1
    if kinds:
        return kinds.most_common(1)[0][0]
    every = {it.kind for it in register.items}
    return every.pop() if len(every) == 1 else ""


def split_doc_nos(text) -> list[str]:
    """「這批的資訊」的單號：可以寫好幾個（、，空白隔開）。"""
    return [s for s in re.split(r"[、,，;；\s]+", unicodedata.normalize("NFKC", str(text or "")).strip()) if s]


def ledger_doc_nos(ledger) -> list[str]:
    """殘值處理清冊上的單號（照出現順序，不重複）。"""
    return list(dict.fromkeys(it.doc_no for it in ledger or [] if it.doc_no))


def ledger_doc_check(ledger, batch_no) -> list:
    """殘值處理清冊的單號不是這批的（選錯檔案？）：每個檔案的每個單號列一次，接在「殘值處理清冊自我檢查」。"""
    mine = set(split_doc_nos(batch_no))
    if not mine:
        return []
    probs, seen = [], set()
    for it in ledger or []:
        no = unicodedata.normalize("NFKC", it.doc_no or "").strip()
        if (it.file, no) in seen:
            continue
        seen.add((it.file, no))
        if not no:
            probs.append((it, f"這個檔案讀不到殘值處理清冊單號，無法確認是不是這批的（{'、'.join(sorted(mine))}）"))
        elif no not in mine:
            n = sum(1 for x in ledger if x.file == it.file and x.doc_no == it.doc_no)
            probs.append((it, f"單號 {no} 不是這批的單號（{'、'.join(sorted(mine))}）：選錯殘值處理清冊了嗎？"
                              f"這個檔案有 {n} 筆是這個單號"))
    return probs


RESULT_HEADER = "#PTOOL報廢結果"
UNSURE = "待確認"  # 書籤勾不上、跳過的（多半已經處理過）
FAIL_WORDS = ("❌", "失敗", "找不到", "查無", "無法", "已報廢", "已減損", "不存在", "沒有")


def _expand_subs(s):
    out = []
    for part in re.split(r"[,，、]", s):
        m = re.fullmatch(r"(\d+)\s*[-~～]\s*(\d+)", part.strip())
        if m and int(m.group(2)) >= int(m.group(1)) and int(m.group(2)) - int(m.group(1)) < 1000:
            out += [str(n) for n in range(int(m.group(1)), int(m.group(2)) + 1)]
        elif part.strip():
            out.append(part.strip())
    return out


def parse_reg_results(text: str):
    """書籤「複製結果」貼回來的登錄結果 → [(編號, 分號, 失敗?, 說明)]。
    標準格式（第一行 #PTOOL報廢結果）一行一筆：編號<Tab>分號<Tab>成功/失敗/待確認<Tab>原因。
    「待確認」＝書籤勾不上、跳過了（多半已經處理過）：失敗? 為 UNSURE（也算失敗，一樣標成無法登錄；
    使用者到系統確認後，已經處理過的用「抽除此頁」移除）。
    沒有第一行時當成自己打的「登錄不了的清單」：每一行「編號 分號 [原因]」都算失敗。"""
    manual = RESULT_HEADER not in unicodedata.normalize("NFKC", text or "")
    out = []
    for raw in (text or "").splitlines():
        raw = raw.strip()
        ln = unicodedata.normalize("NFKC", raw)  # 編號、分號用正規化後的；原因保留原本的寫法（全形標點）
        if not ln or ln.startswith("#"):
            continue
        tabbed = "\t" in ln
        parts = [p.strip() for p in ln.split("\t")] if tabbed else ln.split(None, 2)
        if len(parts) < 2 or not re.search(r"\d", parts[0]) or not re.match(r"\d", parts[1]):
            continue
        rest = " ".join(parts[2:])
        if tabbed:
            rest_raw = " ".join(p.strip() for p in raw.split("\t")[2:])
        else:
            rest_raw = raw.split(None, 2)[2] if len(raw.split(None, 2)) > 2 else ""
        if not manual and len(parts) > 2 and parts[2] == UNSURE:
            failed = UNSURE
        else:
            failed = manual or any(w in rest for w in FAIL_WORDS)
        reason = re.sub(r"^(成功|失敗|待確認|[✅❌⚠⏭❓]\s*)\s*", "", rest_raw).strip()
        for s in _expand_subs(parts[1]):
            out.append((norm_code(parts[0]), norm_code(s), failed, reason))
    return out


def apply_reg_results(forms, results, ov: "Overrides"):
    """套用書籤的登錄結果：
    - 成功的頁記成「已登錄」（之後複製登錄清單不再列入）；原本標成無法登錄的取消。
    - 失敗的頁標成「無法登錄」；但已經登錄過的頁不標（再登錄一次系統當然找不到它）。
    回傳 dict：marked 新標無法登錄頁數、missing 對不到頁的失敗筆數、registered 新記已登錄頁數、
    ignored 已登錄過所以沒標的頁數、cleared 這次成功而取消無法登錄的頁數。"""
    by_key = {}
    for f in forms:
        if f.ok and not ov.is_excluded(f):
            by_key.setdefault((norm_code(f.values.get("編號")), _sub(f.values.get("分號"))), []).append(f)
    n = dict(marked=0, missing=0, registered=0, ignored=0, cleared=0)
    for item_id, sub, failed, reason in results:
        fs = by_key.get((item_id, _sub(sub)), [])
        if failed and not fs:
            n["missing"] += 1
        for f in fs:
            if not failed:
                if not ov.is_registered(f):
                    ov.set_registered(f, True, reason, save=False)
                    n["registered"] += 1
                if ov.is_notreg(f):
                    ov.notreg.pop(ov.excl_sig(f), None)
                    n["cleared"] += 1
            elif ov.is_registered(f):
                n["ignored"] += 1
            elif not ov.is_notreg(f):
                ov.set_notreg(f, True, reason or "系統登錄失敗")
                n["marked"] += 1
    ov.save()
    return n


# ---------------------------------------------------------------- 無法登錄品項：查當時的殘值處理清冊單號

LOOKUP_HEADER = "#PTOOL查減損單號"
LOOKUP_RESULT_HEADER = "#PTOOL減損單號結果"


def lookup_list(rows):
    """所有「無法登錄」「已減損」頁的編號、分號（給書籤「查當時單號」）：重複的只列一次，同編號分號相連的合併成範圍。
    回傳 (文字, 頁數, 品項數)。"""
    by_id, seen, pages = {}, set(), 0
    for f, _item, res, _note in rows:
        if res not in (NOTREG, REDUCED) or not f.ok:
            continue
        pages += 1
        k = (norm_code(f.values.get("編號")), _sub(f.values.get("分號")))
        if not k[0] or k in seen:
            continue
        seen.add(k)
        by_id.setdefault(k[0], []).append(k[1])
    lines = [LOOKUP_HEADER] + [f"{i} {_ranges(subs)}" for i, subs in sorted(by_id.items())]
    return "\n".join(lines), pages, len(seen)


def parse_lookup_results(text: str):
    """書籤查回來的結果 → [(編號, 分號, 單號, 入帳日期, 備註, 案名)]。
    一行一筆：編號<Tab>分號<Tab>單號<Tab>入帳日期<Tab>備註<Tab>案名（單號、案名可以有好幾個，用「、」隔開，順序對齊；
    查不到是空的；舊版書籤沒有案名欄）。
    也接受自己打的「編號 分號 單號」（空白隔開）。"""
    out = []
    for raw in (text or "").splitlines():
        raw = raw.strip()
        ln = unicodedata.normalize("NFKC", raw)
        if not ln or ln.startswith("#"):
            continue
        parts = [p.strip() for p in raw.split("\t")] if "\t" in raw else raw.split(None, 2)
        if len(parts) < 2:
            continue
        item_id, subs = norm_code(parts[0]), unicodedata.normalize("NFKC", parts[1])
        if not item_id or not re.match(r"\d", subs):
            continue
        no, date, note, name = (parts + ["", "", "", ""])[2:6]
        for s in _expand_subs(subs):
            out.append((item_id, norm_code(s), no.strip(), date.strip(), note.strip(), name.strip()))
    return out


def drop_own_docs(no, name, note, own):
    """查回來的單號裡去掉這批自己的（剛登錄、還沒入帳的不會在入帳分頁，但入帳後再查就會查到）。
    單號、案名用「、」隔開，順序對齊。回傳 (單號, 案名, 備註)。"""
    own = set(split_doc_nos(own))
    nos = [s.strip() for s in no.split("、")] if no else []
    if not own or not any(unicodedata.normalize("NFKC", s) in own for s in nos):
        return no, name, note
    names = [s.strip() for s in name.split("、")] if name else []
    names += [""] * (len(nos) - len(names))
    keep = [(s, n) for s, n in zip(nos, names) if unicodedata.normalize("NFKC", s) not in own]
    if not keep:
        return "", "", "只查到這批自己的單號，沒有以前的減損單"
    return "、".join(s for s, _ in keep), "、".join(n for _, n in keep).strip("、"), note


def apply_lookup_results(forms, results, ov: "Overrides", reduced=(), own=""):
    """把查到的當時單號填進「無法登錄」「已減損」的頁（reduced：已減損的頁）。
    own：這批自己的單號（查到的話去掉）。回傳 (填了單號的頁數, 查不到單號的頁數, 對不到這些頁的筆數)。"""
    by_key = {}
    reduced = {id(f) for f in reduced}
    for f in forms:
        if f.ok and (ov.is_notreg(f) or id(f) in reduced) and not ov.is_excluded(f):
            by_key.setdefault((norm_code(f.values.get("編號")), _sub(f.values.get("分號"))), []).append(f)
    found = empty = missing = 0
    for item_id, sub, no, date, note, name in results:
        no, name, note = drop_own_docs(no, name, note, own)
        fs = by_key.get((item_id, _sub(sub)), [])
        if not fs:
            missing += 1
        for f in fs:
            ov.set_notreg_doc(f, no, date, note or ("" if no else "查不到"), name, save=False)
            if no:
                found += 1
            else:
                empty += 1
    ov.save()
    return found, empty, missing


def ledger_self_check(ledger: list[LedgerItem]):
    """殘值處理清冊本身的問題：數量 × 單價 ≠ 總價。"""
    probs = []
    for it in ledger:
        q, u, t = parse_number(it.qty), parse_number(it.unit_price), parse_number(it.total)
        if None not in (q, u, t) and abs(q * u - t) > 0.5:
            probs.append((it, f"數量 {fmt_num(q)} × 單價 {fmt_num(u)} = {fmt_num(q * u)}，但總價為 {fmt_num(t)}"))
    return probs


# ---------------------------------------------------------------- Excel 報表

FILL = {
    OK: PatternFill("solid", fgColor="E2F0D9"),
    DIFF: PatternFill("solid", fgColor="F8CBAD"),
    CHECK: PatternFill("solid", fgColor="FFE699"),
    CONFIRMED: PatternFill("solid", fgColor="E2F0D9"),  # 與「一致」同為綠色
    FIXED: PatternFill("solid", fgColor="E2F0D9"),
    EXCLUDED: PatternFill("solid", fgColor="E7E6E6"),
    ATTACH: PatternFill("solid", fgColor="EDEBE6"),
    NOTREG: PatternFill("solid", fgColor="E4DFEC"),
    REDUCED: PatternFill("solid", fgColor="DDEFF0"),
}
HEAD_FILL = PatternFill("solid", fgColor="D9E1F2")


GROUP_FILLS = (PatternFill("solid", fgColor="EEF3FB"), PatternFill("solid", fgColor="FFFFFF"))


def _notreg_sheets(wb, notreg, ov):
    """「無法登錄」工作表（同一張單的排在一起，每組交替底色）＋「無法登錄（依單號）」（一張單一列）。"""
    def doc(f):
        return ov.notreg_doc(f) if ov else ("", "", "", "")

    def gkey(f):
        no, name, _date, _note = doc(f)
        return (0 if no else 1, no, name)  # 查不到單號的放最後

    def subkey(f):
        return (norm_code(f.values.get("編號")), _sub_sort(_sub(f.values.get("分號"))), f.file, f.page)

    rows = sorted(notreg, key=lambda r: (gkey(r[0]), subkey(r[0])))
    ws = _sheet(wb, "無法登錄", ["當時殘值處理清冊單號", "當時案名", "當時入帳日期", "掃描檔", "頁", "編號-分號",
                                 "標記時間", "原因", "查詢備註"], [22, 30, 14, 26, 5, 24, 18, 50, 30])
    last, shade = None, 1
    for f, _item, res, _note in rows:
        no, name, date, note = doc(f)
        if gkey(f) != last:
            last, shade = gkey(f), 1 - shade
        reason = "清冊上已減損（不用登錄）" if res == REDUCED else (ov.notreg_reason(f) if ov else "") or "系統無法登錄"
        ws.append([no, name, date, f.file, f.page, f.key if f.ok else "", ov.notreg_time(f) if ov else "",
                   reason, note])
        for c in range(1, 10):
            ws.cell(ws.max_row, c).fill = GROUP_FILLS[shade]
        ws.cell(ws.max_row, 8).fill = FILL[res if res in FILL else NOTREG]

    # 依單號：一張單（單號＋案名）一列；同編號的分號合併成範圍
    groups = {}
    for f, _item, _res, _note in rows:
        no, name, date, note = doc(f)
        g = groups.setdefault(gkey(f), {"no": no, "name": name, "dates": [], "subs": {}, "pages": [], "notes": []})
        if date and date not in g["dates"]:
            g["dates"].append(date)
        if not no and note and note not in g["notes"]:
            g["notes"].append(note)
        if f.ok:
            g["subs"].setdefault(norm_code(f.values.get("編號")), []).append(_sub(f.values.get("分號")))
        g["pages"].append(f"{f.file} {page_text(f)}")
    ws2 = _sheet(wb, "無法登錄（依單號）", ["當時殘值處理清冊單號", "當時案名", "當時入帳日期", "頁數", "編號 分號", "需求單", "說明"],
                 [22, 30, 14, 6, 40, 40, 30])
    for k in sorted(groups):
        g = groups[k]
        items = "\n".join(f"{i} {_ranges(sorted(set(s), key=_sub_sort))}" for i, s in sorted(g["subs"].items()))
        ws2.append([g["no"] or "（查不到單號）", g["name"], "、".join(g["dates"]), len(g["pages"]), items,
                    "\n".join(g["pages"]), "、".join(g["notes"])])
        for c in (5, 6, 7):
            ws2.cell(ws2.max_row, c).alignment = Alignment(wrap_text=True, vertical="top")


def _sheet(wb, title, headers, widths):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w
        cell = ws.cell(1, c)
        cell.font = Font(bold=True)
        cell.fill = HEAD_FILL
    ws.freeze_panes = "A2"
    return ws


def _add_crop(ws, img, row, col, tmpdir, idx):
    if img is None or img.size == 0:
        return
    h, w = img.shape[:2]
    scale = min(45 / h, 260 / w, 1.0)
    small = cv2.resize(img, (max(1, int(w * scale)), max(1, int(h * scale))), interpolation=cv2.INTER_AREA)
    p = Path(tmpdir) / f"c{idx}.png"
    cv2.imencode(".png", small)[1].tofile(str(p))
    xl = XLImage(str(p))
    ws.add_image(xl, f"{get_column_letter(col)}{row}")
    ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 15, small.shape[0] * 0.78 + 4)


def write_report(out: Path, forms, ledger, rows, details, self_probs, ov: "Overrides | None" = None,
                 register: "Register | None" = None, first_round: bool = False, batch: dict | None = None):
    """first_round=True：第一輪檢查（登錄系統前、只和清冊比對），不列殘值處理清冊相關的欄位與工作表。
    batch：這批的資訊 {"kind": 財產／物品, "name": 案名, "no": 單號}，有填的列在總覽最上面。"""
    ledger = ledger or []
    wb = Workbook()
    ws0 = wb.active
    ws0.title = "總覽"
    excluded = [r for r in rows if r[2] == EXCLUDED]
    attached = [r for r in rows if r[2] == ATTACH]
    notreg = [r for r in rows if r[2] in (NOTREG, REDUCED)]  # 「無法登錄」工作表也列已減損的（一起查當時單號）
    n_red = sum(1 for r in rows if r[2] == REDUCED)
    rows = [r for r in rows if r[2] not in SKIPPED]
    cnt = {k: sum(1 for r in rows if r[2] == k) for k in STATUSES}
    unmatched = [it for it in ledger if not it.matched_by]
    extra = "、".join(s for s in (f"{len(attached)} 頁附頁" if attached else "",
                                  f"{len(excluded)} 頁已抽除" if excluded else "",
                                  f"{len(notreg) - n_red} 頁系統無法登錄" if len(notreg) - n_red else "",
                                  f"{n_red} 頁清冊上已減損" if n_red else "") if s)
    batch = batch or {}
    summary = [(a, batch.get(k), None) for a, k in (("案名", "name"), ("類別", "kind"), ("單號", "no")) if batch.get(k)]
    summary += [  # (標題, 值, 底色)
        ("檢查階段", "第一輪檢查（登錄系統前，和清冊比對）" if first_round else "第二輪比對（殘值處理清冊和已登錄的品項比對）", None),
        ("產生時間", dt.datetime.now().strftime("%Y-%m-%d %H:%M"), None),
        ("需求單頁數", f"{len(rows)}（另有 {extra}，不列入）" if extra else len(rows), None),
        ("　全部一致", cnt[OK], OK),
        ("　有不一致", cnt[DIFF], DIFF),
        ("　需人工確認", cnt[CHECK], CHECK),
        ("　已人工確認無誤", cnt[CONFIRMED], CONFIRMED),
        ("　已修改（紙本已更正）", cnt[FIXED], FIXED),
    ]
    if not first_round:
        summary += [
            ("殘值處理清冊品項數", len(ledger), None),
            ("　沒有對應需求單的品項" + ("（要查明：漏登、登錯或多登？）" if unmatched else ""), len(unmatched),
             DIFF if unmatched else None),
            ("　殘值處理清冊本身有疑義", len(self_probs), None),
        ]
    summary += [
        ("清冊品項數", len(register) if register is not None else "（未提供清冊，入帳日期未比對）", None),
        ("", "", None),
        ("說明", "「不一致」：已登錄的品項不在殘值處理清冊上（編號、分號對不到）。殘值處理清冊上有、但沒有已登錄的頁對到的，列在「殘值處理清冊未對應」。"
         if not first_round else "「不一致」：需求單和清冊的數字、日期、編號或文字不同，或清冊上已不是現存。", None),
        ("", "「需確認」：辨識不確定或差異很小，請看「欄位明細」中的掃描圖判斷。", None),
        ("", "「已確認無誤」：程式判定有問題，但已由人工檢查標記為無異常（說明欄保留原判定）。", None),
        ("", "「已修改」：需求單確實有錯，已在紙本上更正（說明欄保留原判定）。", None),
        ("", "本報表由程式自動比對，文字辨識仍可能出錯，最終請以人工確認為準。", None),
    ]
    for i, (a, b, k) in enumerate(summary, 1):
        ws0.append((a, b))
        if k:
            ws0.cell(i, 2).fill = FILL[k]
    ws0.column_dimensions["A"].width = 26
    ws0.column_dimensions["B"].width = 80

    head1 = ["掃描檔", "頁", "編號-分號(辨識)", "結果", "說明"]
    if not first_round:
        head1 += ["殘值處理清冊檔", "殘值處理清冊頁", "殘值處理清冊單號"]
    head1 += ["已登錄系統"]
    ws1 = _sheet(wb, "需求單結果", head1, [26, 5, 24, 12, 80] + ([] if first_round else [22, 8, 14]) + [16])
    order = {DIFF: 0, CHECK: 1, FIXED: 2, CONFIRMED: 3, OK: 4}
    for f, item, res, note in sorted(rows, key=lambda r: (order[r[2]], r[0].file, r[0].page)):
        line = [f.file, f.page, f.key if f.ok else "", res, note]
        if not first_round:
            line += [item.file if item else "", item.page if item else "", item.doc_no if item else ""]
        line += [ov.registered_time(f) if ov is not None and ov.is_registered(f) else ""]
        ws1.append(line)
        ws1.cell(ws1.max_row, 4).fill = FILL[res]
        ws1.cell(ws1.max_row, 5).alignment = Alignment(wrap_text=True, vertical="top")

    head2 = ["掃描檔", "頁", "編號-分號", "欄位", "需求單(辨識)"] + ([] if first_round else ["殘值處理清冊"]) + \
            ["清冊", "結果", "說明", "掃描圖（僅非一致列）"]
    ws2 = _sheet(wb, "欄位明細", head2, [26, 5, 24, 10, 26] + ([] if first_round else [26]) + [26, 12, 40, 40])
    res_col, img_col = len(head2) - 2, len(head2)
    with tempfile.TemporaryDirectory() as tmp:
        n = 0
        for d in details:
            f, item, fname, fv, lv, res, why = d[:7]
            rv = d[7] if len(d) > 7 else None
            line = [f.file, f.page, item.key if item else f.key, fname, fv]
            if not first_round:
                line.append("—" if lv is None else lv)
            ws2.append(line + ["—" if rv is None else rv, res, why])
            r = ws2.max_row
            ws2.cell(r, res_col).fill = FILL[res]
            if res != OK:
                n += 1
                _add_crop(ws2, f.crops.get(fname), r, img_col, tmp, n)
        ws2.auto_filter.ref = f"A1:{get_column_letter(img_col - 1)}{ws2.max_row}"

        if not first_round:
            ws3 = _sheet(wb, "殘值處理清冊未對應", ["殘值處理清冊檔", "頁", "殘值處理清冊單號", "編號-分號", "名稱", "廠牌/型式", "說明"],
                         [22, 5, 14, 24, 24, 24, 30])
            for it in unmatched:
                ws3.append([it.file, it.page, it.doc_no, it.key, it.name, it.brand_model, "沒有對應的報廢需求單"])
                ws3.cell(ws3.max_row, 7).fill = FILL[CHECK]

            ws4 = _sheet(wb, "殘值處理清冊自我檢查", ["殘值處理清冊檔", "頁", "殘值處理清冊單號", "編號-分號", "問題"], [22, 5, 14, 24, 60])
            for it, msg in self_probs:
                ws4.append([it.file, it.page, it.doc_no, it.key, msg])
                ws4.cell(ws4.max_row, 5).fill = FILL[CHECK]

        if notreg:
            _notreg_sheets(wb, notreg, ov)

        if attached:
            ws7 = _sheet(wb, "附頁", ["掃描檔", "頁", "屬於第幾頁的需求單", "說明"], [26, 5, 18, 60])
            for f, _item, _res, note in attached:
                ws7.append([f.file, f.page, f.attach_to or "", note])
                ws7.cell(ws7.max_row, 4).fill = FILL[ATTACH]

        if excluded:
            ws5 = _sheet(wb, "已抽除", ["掃描檔", "頁", "編號-分號(辨識)", "抽除時間", "說明"], [26, 5, 24, 18, 40])
            for f, _item, _res, note in excluded:
                ws5.append([f.file, f.page, f.key if f.ok else "", ov.excluded_time(f) if ov else "", note])
                ws5.cell(ws5.max_row, 5).fill = FILL[EXCLUDED]

        wb.save(out)


# ---------------------------------------------------------------- main


def default_report_path(first_round: bool = False, name: str = "") -> Path:
    """報表檔名：第一輪檢查／比對結果＋案名（有填的話）＋時間。"""
    folder = HERE / REPORT_DIR
    folder.mkdir(exist_ok=True)
    name = re.sub(r'[\\/:*?"<>|\s]+', "_", str(name or "").strip()).strip("._")[:40]
    return folder / f"{'第一輪檢查' if first_round else '比對結果'}_{name + '_' if name else ''}{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx"


def collect(paths, default_dir: Path, exts=(".pdf",)):
    if paths:
        return [Path(p) for p in paths]
    default_dir.mkdir(exist_ok=True)
    return sorted(p for p in default_dir.iterdir()
                  if p.suffix.lower() in exts and not p.name.startswith("~$"))  # ~$ 是 Excel 開啟中的暫存檔


def main():
    ap = argparse.ArgumentParser(description="比對報廢需求單掃描檔與物品殘值處理清冊")
    ap.add_argument("--forms", nargs="*", help="報廢需求單掃描 PDF（預設：需求單掃描 資料夾內全部 PDF）")
    ap.add_argument("--ledger", nargs="*", help="物品殘值處理清冊 PDF（預設：殘值處理清冊 資料夾內全部 PDF）")
    ap.add_argument("--register", nargs="*", help="財產／物品清冊 Excel（預設：清冊 資料夾內全部 Excel，選填）")
    ap.add_argument("--out", help="輸出 Excel 檔名（預設：比對結果_日期時間.xlsx）")
    ap.add_argument("--debug", action="store_true", help="輸出每頁的格線辨識圖到 debug 資料夾")
    ap.add_argument("--first", action="store_true",
                    help="第一輪檢查：登錄系統前，只和清冊比對（不需要殘值處理清冊），並輸出登錄清單")
    a = ap.parse_args()

    form_files = collect(a.forms, HERE / "需求單掃描")
    register = load_register(collect(a.register, HERE / "清冊", REGISTER_EXTS))
    if a.first:
        ledger_files, ledger = [], None
        if not form_files or register is None:
            print("第一輪檢查需要：「需求單掃描」資料夾的掃描 PDF，以及「清冊」資料夾的財產／物品清冊 Excel。")
            return 1
    else:
        ledger_files, ledger = collect(a.ledger, HERE / "殘值處理清冊"), []
        if not form_files or not ledger_files:
            print("請把報廢需求單掃描 PDF 放到「需求單掃描」資料夾，物品殘值處理清冊 PDF 放到「殘值處理清冊」資料夾後再執行。")
            return 1
    for p in ledger_files:
        items = read_ledger(p)
        print(f"讀取殘值處理清冊 {p.name}：{len(items)} 筆品項")
        ledger += items
    print(f"讀取清冊：{len(register)} 筆" if register is not None else "未提供清冊（入帳日期不比對）")

    debug_dir = None
    if a.debug:
        debug_dir = HERE / "debug"
        debug_dir.mkdir(exist_ok=True)
    forms = []
    try:
        for p in form_files:
            print(f"辨識需求單 {p.name} …")
            forms += read_forms(p, debug_dir)
    except OcrUnavailable as e:
        print(f"錯誤：{e}")
        return 1
    failed = [f for f in forms if f.error]
    if failed:
        print(f"注意：{len(failed)} 頁辨識失敗，已標成需確認（再執行一次會只重試這些頁）：" +
              "、".join(f"{f.file} 第{f.page}頁" for f in failed[:10]) + ("…" if len(failed) > 10 else ""))

    # 套用之前在介面上做的抽除與人工確認
    ov = Overrides(data_path(OVERRIDE_FILE))
    forms = expand_forms(forms, ov)  # 一張寫一段分號的拆成每一件
    rows, details = match(forms, ledger, ov, register)
    rows, details = apply_overrides(rows, details, ov)
    self_probs = ledger_self_check(ledger or [])
    out = Path(a.out) if a.out else default_report_path(a.first)
    write_report(out, forms, ledger, rows, details, self_probs, ov, register, first_round=a.first)

    cnt = {k: sum(1 for r in rows if r[2] == k) for k in (*STATUSES, *SKIPPED)}
    print(f"\n完成：一致 {cnt[OK]}、不一致 {cnt[DIFF]}、需確認 {cnt[CHECK]}、已人工確認 {cnt[CONFIRMED]}、"
          f"已修改 {cnt[FIXED]}、無法登錄 {cnt[NOTREG]}、已抽除 {cnt[EXCLUDED]}、附頁 {cnt[ATTACH]}" +
          ("" if a.first else f"；殘值處理清冊未對應 {sum(1 for it in ledger if not it.matched_by)} 筆"))
    print(f"報表：{out}")
    if a.first:
        text, included, skipped, _kind = registration_list(rows, register)
        lst = out.with_name(out.stem + "_登錄清單.txt")
        lst.write_text(text + "\n", "utf-8")
        print(f"登錄清單（{len(included)} 頁）：{lst}")
        for row, why in skipped:
            print(f"  沒列入：{row[0].file} 第{row[0].page}頁 {row[0].key}：{why}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
