"""一批發票 PDF → 一張 Excel 總表（只處理有文字層的 PDF；看不準的一律標出來，不猜數字）。
PDF invoices -> one Excel sheet. Only PDFs with a text layer; anything uncertain is flagged, never guessed.

只處理「有文字層」的 PDF（電子發票、系統開出的帳單）。掃描檔或照片沒有文字，會標成「需人工／需 OCR」，
不會亂猜數字。

執行：python -I invoice_extract.py config.json 發票資料夾 輸出.xlsx 報告.json
config.json（可省略，用預設中英文別名）：
{"fields": {"invoice_no": ["發票號碼", "Invoice No"], "date": ["日期", "Date"], "vendor": ["賣方", "From"],
            "subtotal": ["銷售額", "Subtotal"], "tax": ["稅額", "Tax"], "total": ["總計", "Total"]}}

守恆：讀到的 PDF 數 = 成功列數 + 需人工確認列數，每個檔案都有一列，不會有檔案憑空消失。
金額檢查：銷售額＋稅額 ≠ 總計（差超過 1）就標「金額對不上」。
"""
import json
import re
import sys
from pathlib import Path

DEFAULT_FIELDS = {
    "invoice_no": ["發票號碼", "發票字軌", "Invoice No", "Invoice Number", "Invoice #", "Invoice"],
    "date": ["發票日期", "開立日期", "日期", "Invoice Date", "Date"],
    "vendor": ["賣方", "營業人名稱", "公司名稱", "From", "Seller", "Vendor"],
    "buyer_id": ["買方統編", "買受人統一編號", "統一編號", "Tax ID", "VAT No"],
    "subtotal": ["銷售額", "未稅金額", "小計", "Subtotal", "Sub-total", "Net"],
    "tax": ["營業稅", "稅額", "Tax", "VAT", "GST"],
    "total": ["總計", "應付金額", "合計", "含稅金額", "Total Due", "Amount Due", "Total"],
}
MONEY = ("subtotal", "tax", "total")
NUM = r"(?:NT\$|US\$|\$|€|£|NTD|TWD|USD)?\s*([0-9][0-9,]*(?:\.[0-9]{1,2})?)"
DATE = r"(\d{4}[-/.年]\s?\d{1,2}[-/.月]\s?\d{1,2}日?|\d{1,2}/\d{1,2}/\d{4}|\d{3}[-/.年]\s?\d{1,2}[-/.月]\s?\d{1,2}日?)"


MAX_PAGES = 50          # 安全：單一 PDF 頁數上限（受限執行環境可用 PDF_MAX_PAGES 調整）


class TooManyPages(ValueError):
    pass


def pdf_text(path, max_pages=None):
    import pdfplumber
    import os
    limit = max_pages or int(os.environ.get("PDF_MAX_PAGES", MAX_PAGES))
    with pdfplumber.open(path) as pdf:
        if len(pdf.pages) > limit:
            raise TooManyPages(f"{len(pdf.pages)} 頁，超過上限 {limit} 頁")
        return "\n".join((p.extract_text() or "") for p in pdf.pages)


def _find(text, aliases, pattern):
    for a in sorted(aliases, key=len, reverse=True):          # 長的別名先比（「發票日期」先於「日期」）
        m = re.search(re.escape(a) + r"\s*[:：#]?\s*" + pattern, text, re.I)
        if m:
            return m.group(1).strip()
    return None


def to_number(s):
    try:
        return float(s.replace(",", "")) if s is not None else None
    except ValueError:
        return None


def extract(text, fields=None):
    f = {**DEFAULT_FIELDS, **(fields or {})}
    row = {
        "invoice_no": _find(text, f["invoice_no"], r"([A-Z]{2}[-\s]?\d{8}|[A-Za-z0-9][A-Za-z0-9\-/]{2,30})"),
        "date": _find(text, f["date"], DATE),
        "vendor": _find(text, f["vendor"], r"([^\n]{2,60})"),
        "buyer_id": _find(text, f["buyer_id"], r"(\d{8})"),
    }
    for k in MONEY:
        row[k] = to_number(_find(text, f[k], NUM))
    # 幣別：有 NT$／TWD／元 → TWD；否則有 US$／USD／$ → USD；都沒有就當 TWD 並標出來
    if re.search(r"NT\$|NTD|TWD|新臺幣|新台幣|元", text):
        row["currency"] = "TWD"
    elif re.search(r"US\$|USD|\$", text):
        row["currency"] = "USD"
    elif re.search(r"營業稅|統一編號|統編|電子發票", text):      # 台灣統一發票的用語
        row["currency"] = "TWD"
    elif re.search(r"€|EUR", text):
        row["currency"] = "EUR"
    else:
        row["currency"] = "TWD?"
    problems = []
    if not text.strip():
        problems.append("PDF 沒有文字層（可能是掃描檔）→ 需人工／需 OCR")
    for k in ("invoice_no", "date", "total"):
        if row[k] in (None, ""):
            problems.append(f"找不到{ {'invoice_no': '發票號碼', 'date': '日期', 'total': '總計'}[k] }")
    if None not in (row["subtotal"], row["tax"], row["total"]) and abs(row["subtotal"] + row["tax"] - row["total"]) > 1:
        problems.append("銷售額＋稅額 ≠ 總計")
    row["status"] = "需人工確認" if problems else "OK"
    row["problems"] = "；".join(problems)
    return row


def run(folder, fields=None):
    files = sorted(p for p in Path(folder).iterdir() if p.suffix.lower() == ".pdf")
    rows, seen = [], {}
    for p in files:
        try:
            row = extract(pdf_text(p), fields)
        except TooManyPages as e:
            row = {"status": "需人工確認", "problems": f"PDF {e}（安全限制，請拆檔或人工處理）"}
        except Exception as e:                                   # 壞檔也要留一列，不能消失
            row = {"status": "需人工確認", "problems": f"讀不了這個檔案：{type(e).__name__}"}
        row = {"file": p.name, **row}
        key = row.get("invoice_no")
        if key and key in seen:
            row["status"] = "需人工確認"
            row["problems"] = "；".join(x for x in (row.get("problems"), f"發票號碼跟 {seen[key]} 重複") if x)
        elif key:
            seen[key] = p.name
        rows.append(row)
    ok = sum(r["status"] == "OK" for r in rows)
    report = {"files": len(files), "ok": ok, "needs_review": len(rows) - ok,
              "total_by_currency_ok_rows": {c: round(sum(r.get("total") or 0 for r in rows
                                                         if r["status"] == "OK" and r.get("currency") == c), 2)
                                            for c in sorted({r.get("currency") for r in rows if r["status"] == "OK"})},
              "conservation_ok": len(rows) == len(files)}
    return rows, report


COLUMNS = [("file", "檔名"), ("status", "狀態"), ("problems", "需確認的地方"), ("invoice_no", "發票號碼"),
           ("date", "日期"), ("vendor", "賣方"), ("buyer_id", "買方統編"), ("subtotal", "銷售額"), ("tax", "稅額"),
           ("total", "總計"), ("currency", "幣別")]


def neutralize(wb, keep=lambda ws, cell: False):
    """安全：客戶資料裡以 = 開頭的文字會被 Excel 當成公式（公式注入，例如 =HYPERLINK、DDE）。
    除了工具自己刻意寫的公式（keep），所有公式儲存格一律改成純文字。"""
    n = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.data_type == "f" and not keep(ws, c):
                    c.data_type = "s"
                    n += 1
    return n


def write_xlsx(rows, report, out):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "發票總表"
    ws.append([c for _, c in COLUMNS])
    for c in ws[1]:
        c.font = Font(bold=True)
    yellow = PatternFill("solid", fgColor="FFF2CC")
    for r in rows:
        ws.append([r.get(k) for k, _ in COLUMNS])
        if r["status"] != "OK":
            for c in ws[ws.max_row]:
                c.fill = yellow
    for col, w in zip("ABCDEFGHIJK", (22, 10, 34, 16, 14, 24, 12, 12, 10, 12, 8)):
        ws.column_dimensions[col].width = w
    s = wb.create_sheet("摘要")
    for k, label in (("files", "PDF 數"), ("ok", "自動完成"), ("needs_review", "需人工確認"),
                     ("total_by_currency_ok_rows", "自動完成的總計（依幣別，不同幣別不相加）"),
                     ("conservation_ok", "每個檔案都有一列")):
        s.append([label, json.dumps(report[k], ensure_ascii=False) if isinstance(report[k], dict) else report[k]])
    neutralize(wb)
    wb.save(out)


def main(argv):
    cfg = json.loads(Path(argv[1]).read_text(encoding="utf-8")) if argv[1] != "-" else {}
    rows, report = run(argv[2], cfg.get("fields"))
    write_xlsx(rows, report, argv[3])
    Path(argv[4]).write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False))
    return 0 if report["conservation_ok"] else 2


if __name__ == "__main__":
    sys.exit(main(sys.argv))
