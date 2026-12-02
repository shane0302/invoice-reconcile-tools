"""品項明細 → 一本 Excel 請款單／Invoice（每張一個分頁，含公式）＋總表。
Line items -> an Excel invoice workbook (one sheet per invoice, live formulas) plus a summary.

**法律說明**：台灣的統一發票必須透過財政部電子發票系統或核准的方式開立。這個工具只做「請款單／商業 Invoice」
（例如給國外客戶的英文 Invoice、給客戶的請款明細），**不是**統一發票。

執行：python -I invoice_make.py config.json 品項.csv 輸出.xlsx 報告.json
品項.csv 欄位：invoice_no, date, client, item, qty, unit_price（invoice_no 相同的列會合在同一張）
config.json：{"seller": "公司名稱", "seller_info": ["地址", "Email"], "tax_rate": 0.05, "currency": "TWD",
              "lang": "zh", "payment_terms": "收到後 30 天內付款"}
驗證：每張的公式結果（數量×單價、小計、稅、總計）都用 Python 另外算一次，寫進報告；總表加總＝各張總計加總。
"""
import json
import sys
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

LABELS = {
    "zh": {"title": "請款單", "no": "單號", "date": "日期", "to": "客戶", "item": "品項", "qty": "數量",
           "price": "單價", "amount": "金額", "subtotal": "小計", "tax": "稅額", "total": "總計",
           "terms": "付款條件", "index": "請款單總表", "note": "本文件為請款單，非統一發票"},
    "en": {"title": "INVOICE", "no": "Invoice No", "date": "Date", "to": "Bill To", "item": "Description",
           "qty": "Qty", "price": "Unit Price", "amount": "Amount", "subtotal": "Subtotal", "tax": "Tax",
           "total": "Total", "terms": "Payment Terms", "index": "Invoice Register", "note": ""},
}
REQUIRED = ("invoice_no", "date", "client", "item", "qty", "unit_price")


def _round(x, places=0):
    q = Decimal(1).scaleb(-places)
    return float(Decimal(str(x)).quantize(q, rounding=ROUND_HALF_UP))


def group(rows):
    """依單號分組；同一單號的客戶與日期必須一致，否則列為錯誤，不硬合。"""
    invoices, errors = {}, []
    for i, r in enumerate(rows, 2):
        missing = [k for k in REQUIRED if str(r.get(k, "")).strip() in ("", "nan", "None")]
        if missing:
            errors.append(f"第 {i} 列缺少：{', '.join(missing)}")
            continue
        try:
            qty, price = float(str(r["qty"]).replace(",", "")), float(str(r["unit_price"]).replace(",", ""))
        except ValueError:
            errors.append(f"第 {i} 列數量或單價不是數字")
            continue
        no = str(r["invoice_no"]).strip()
        inv = invoices.setdefault(no, {"no": no, "date": str(r["date"]).strip(), "client": str(r["client"]).strip(),
                                       "lines": []})
        if inv["client"] != str(r["client"]).strip() or inv["date"] != str(r["date"]).strip():
            errors.append(f"第 {i} 列：單號 {no} 的客戶或日期跟前面不一致")
            continue
        inv["lines"].append({"item": str(r["item"]).strip(), "qty": qty, "price": price})
    return list(invoices.values()), errors


def compute(inv, tax_rate, places):
    amounts = [_round(l["qty"] * l["price"], places) for l in inv["lines"]]
    subtotal = _round(sum(amounts), places)
    tax = _round(subtotal * tax_rate, places)
    return {"amounts": amounts, "subtotal": subtotal, "tax": tax, "total": _round(subtotal + tax, places)}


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


def build(invoices, cfg, out):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    lang = cfg.get("lang", "zh")
    L = LABELS[lang]
    rate = float(cfg.get("tax_rate", 0))
    places = 0 if cfg.get("currency", "TWD") == "TWD" else 2
    fmt = "#,##0" if places == 0 else "#,##0.00"
    wb = Workbook()
    idx = wb.active
    idx.title = L["index"][:31]
    idx.append([L["no"], L["date"], L["to"], L["subtotal"], L["tax"], L["total"]])
    for c in idx[1]:
        c.font = Font(bold=True)
    checks = []
    for inv in invoices:
        exp = compute(inv, rate, places)
        ws = wb.create_sheet(inv["no"][:31])
        ws["A1"] = f"{L['title']}"
        ws["A1"].font = Font(bold=True, size=16)
        ws["A2"] = cfg.get("seller", "")
        for k, line in enumerate(cfg.get("seller_info", []), 3):
            ws.cell(row=k, column=1, value=line)
        ws["E2"], ws["F2"] = L["no"], inv["no"]
        ws["E3"], ws["F3"] = L["date"], inv["date"]
        ws["E4"], ws["F4"] = L["to"], inv["client"]
        head = 7
        for col, key in enumerate(("item", "qty", "price", "amount"), 1):
            ws.cell(row=head, column=col, value=L[key]).font = Font(bold=True)
        r = head
        for line in inv["lines"]:
            r += 1
            ws.cell(row=r, column=1, value=line["item"])
            ws.cell(row=r, column=2, value=line["qty"])
            ws.cell(row=r, column=3, value=line["price"]).number_format = fmt
            ws.cell(row=r, column=4, value=f"=ROUND(B{r}*C{r},{places})").number_format = fmt
        first, last = head + 1, r
        ws.cell(row=r + 2, column=3, value=L["subtotal"])
        ws.cell(row=r + 2, column=4, value=f"=ROUND(SUM(D{first}:D{last}),{places})").number_format = fmt
        ws.cell(row=r + 3, column=3, value=f"{L['tax']}（{rate:.0%}）" if lang == "zh" else f"{L['tax']} ({rate:.0%})")
        ws.cell(row=r + 3, column=4, value=f"=ROUND(D{r + 2}*{rate},{places})").number_format = fmt
        ws.cell(row=r + 4, column=3, value=L["total"]).font = Font(bold=True)
        t = ws.cell(row=r + 4, column=4, value=f"=D{r + 2}+D{r + 3}")
        t.number_format, t.font = fmt, Font(bold=True)
        ws.cell(row=r + 6, column=1, value=f"{L['terms']}：{cfg.get('payment_terms', '')}" if lang == "zh"
                else f"{L['terms']}: {cfg.get('payment_terms', '')}")
        if L["note"]:
            ws.cell(row=r + 7, column=1, value=L["note"]).alignment = Alignment(wrap_text=False)
        for col, w in zip("ABCDEF", (36, 8, 12, 14, 12, 18)):
            ws.column_dimensions[col].width = w
        sheet = ws.title.replace("'", "''")
        idx.append([inv["no"], inv["date"], inv["client"], f"='{sheet}'!D{r + 2}", f"='{sheet}'!D{r + 3}",
                    f"='{sheet}'!D{r + 4}"])
        for c in idx[idx.max_row][3:]:
            c.number_format = fmt
        checks.append({"no": inv["no"], "lines": len(inv["lines"]), **{k: exp[k] for k in ("subtotal", "tax", "total")}})
    n = idx.max_row
    idx.append(["", "", L["total"], f"=SUM(D2:D{n})", f"=SUM(E2:E{n})", f"=SUM(F2:F{n})"])
    # 只有 D 欄（金額公式）與總表 D～F 欄是工具自己寫的公式；客戶給的文字一律不能變成公式
    neutralize(wb, keep=lambda ws, c: c.column_letter == "D" or (ws is idx and c.column_letter in "DEF"))
    wb.save(out)
    return checks


def main(argv):
    import pandas as pd
    cfg = json.loads(Path(argv[1]).read_text(encoding="utf-8"))
    src = Path(argv[2])
    df = pd.read_excel(src, dtype=str) if src.suffix.lower() in (".xlsx", ".xls") else pd.read_csv(src, dtype=str, encoding="utf-8-sig")
    invoices, errors = group(df.to_dict("records"))
    checks = build(invoices, cfg, argv[3])
    report = {"rows": len(df), "invoices": len(invoices), "lines": sum(c["lines"] for c in checks),
              "errors": errors, "grand_total": round(sum(c["total"] for c in checks), 2), "invoices_detail": checks,
              "conservation_ok": sum(c["lines"] for c in checks) + len(errors) == len(df)}
    Path(argv[4]).write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")
    print(json.dumps({k: v for k, v in report.items() if k != "invoices_detail"}, ensure_ascii=False))
    return 0 if report["conservation_ok"] else 2


if __name__ == "__main__":
    sys.exit(main(sys.argv))
