"""可信任技能：兩表對帳——訂單 vs 撥款、帳單 vs 銀行明細（程式是人寫、有測試的；模型最多只產生設定檔）。

執行（完全本機、不連網、不呼叫任何模型）：
    python -I reconcile_tables.py config.json 左表 右表 輸出.xlsx 報告.json

config.json（只有 left/right 的 name、key、amount 是必填）：
{
  "lang": "en",                                   # en 或 zh（報表語言；預設 zh，相容舊設定）
  "left":  {"name": "Orders",  "key": "Name", "amount": "Total", "currency": "Currency"},
  "right": {"name": "Payouts", "key": "Invoice Number", "amount": "Net", "currency": "Currency", "fee": "Fee"},
  "key": {"strip_prefixes": ["INV-"], "strip_leading_zeros": false},
  "tolerance": 0.01,
  "fee": {"percent": 3.49, "fixed": 0.49},        # 手續費只能來自明確設定或右表的 fee 欄位，程式不會猜費率
  "fee_rate": 0.06,                               # 舊格式：純百分比（等於 {"percent": 6}）
  "currency": "USD",                              # 沒有幣別欄位的那一邊用這個預設幣別
  "thresholds": {"min_pair_rate": 0.5, "max_mismatch_rate": 0.2}
}

每一列只會落在一個類別；報告分開兩件事：
- 資料完整性（conservation_ok）：每一列輸入都有被歸類、沒有遺失。
- 對帳可信度（warnings / deliverable）：配對率太低、金額不符太多、金額讀不出來、編號格式疑似不一致時，
  一律標成不可直接交付（deliverable=false），不會把可疑的結果當成正常。
"""
import json
import re
import sys
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

import pandas as pd

CATS = ("matched", "fee_difference", "amount_mismatch", "refund", "currency_mismatch", "unparseable_amount",
        "only_left", "only_right", "duplicate_key", "counterpart_duplicate", "key_conflict", "missing_key")
PAIR_CATS = CATS[:6]
CENT = Decimal("0.01")
SYMBOLS = (("US$", "USD"), ("NT$", "TWD"), ("HK$", "HKD"), ("A$", "AUD"), ("C$", "CAD"), ("€", "EUR"), ("£", "GBP"),
           ("¥", "JPY"), ("元", "TWD"))
CODES = ("USD", "EUR", "GBP", "TWD", "JPY", "HKD", "AUD", "CAD", "CNY", "SGD")
BLOCKING = ("CONSERVATION_FAILED", "LOW_PAIR_RATE", "HIGH_MISMATCH_RATE", "MANY_UNPARSEABLE", "KEY_FORMAT_SUSPECT")

LABELS = {
    "en": {"matched": "Matched", "fee_difference": "Fee differences", "amount_mismatch": "Amount mismatches",
           "refund": "Refunds", "currency_mismatch": "Currency mismatches", "unparseable_amount": "Unreadable amounts",
           "only_left": "Only in {L}", "only_right": "Only in {R}", "duplicate_key": "Duplicate IDs",
           "counterpart_duplicate": "Duplicate on other side", "key_conflict": "ID conflicts", "missing_key": "Missing ID",
           "summary": "Summary", "readme": "Read Me", "key": "ID", "category": "Category", "diff": "Difference",
           "expected_fee": "Expected fee", "note": "Needs review because", "item": "Item", "value": "Value"},
    "zh": {"matched": "相符", "fee_difference": "手續費差額", "amount_mismatch": "金額不符", "refund": "退款",
           "currency_mismatch": "幣別不同", "unparseable_amount": "金額無法辨識", "only_left": "只在{L}",
           "only_right": "只在{R}", "duplicate_key": "重複鍵", "counterpart_duplicate": "對方重複待人工",
           "key_conflict": "編號衝突", "missing_key": "缺少編號", "summary": "摘要", "readme": "說明", "key": "鍵",
           "category": "類別", "diff": "差額", "expected_fee": "預期手續費", "note": "需要人工確認的原因",
           "item": "項目", "value": "數量"},
}
WARN_TEXT = {
    "CONSERVATION_FAILED": "Some input rows are not accounted for in the result. Do not deliver.",
    "LOW_PAIR_RATE": "Only {pair_rate:.0%} of records could be paired. The ID columns or ID formats are probably wrong.",
    "HIGH_MISMATCH_RATE": "{mismatch_rate:.0%} of paired records have different amounts. Check the amount columns and the fee settings.",
    "MANY_UNPARSEABLE": "Many amounts could not be read as numbers. Check the amount column and the file format.",
    "KEY_FORMAT_SUSPECT": "Many IDs look the same once symbols, letters and leading zeros are ignored (e.g. 'SO-00123' vs '123'). Configure the ID prefixes before delivering.",
    "KEY_CONFLICTS": "Some different IDs in the same file look identical after normalization; they were not merged and need a manual check.",
    "DUPLICATES": "Some IDs appear more than once in the same file; they were not paired automatically.",
    "REFUNDS": "Refunds or negative amounts were found; they are listed for manual review.",
    "CURRENCY_MISMATCH": "Some paired records are in different currencies; no conversion was done.",
    "FEE_DIFFERENCES": "Some differences are exactly the configured processing fee.",
}
README_EN = [
    "This workbook compares two files record by record using the ID column and the amount column.",
    "Each input row appears in exactly one sheet. 'Summary' shows the counts and whether the result is ready to deliver.",
    "Matched: same amount (within the tolerance). Fee differences: the difference equals the configured fee (or the fee column).",
    "Amount mismatches, refunds, currency mismatches, unreadable amounts, duplicates and ID conflicts need a human check.",
    "Limits: amounts are compared as numbers only (no currency conversion). Scanned PDFs and images are not read.",
    "Fees are never guessed: they come only from the stated settings or from a fee column in the file.",
]


def read_table(path):
    p = Path(path)
    if p.suffix.lower() in (".xlsx", ".xls"):
        return pd.read_excel(p, dtype=str)
    for enc in ("utf-8-sig", "cp950", "utf-8"):
        try:
            return pd.read_csv(p, dtype=str, encoding=enc, keep_default_na=False)
        except UnicodeDecodeError:
            continue
    raise ValueError(f"讀不出 {p.name} 的編碼")


def _blank(v):
    return v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() in ("", "nan", "NaN", "None")


def parse_amount(v):
    """回傳 (Decimal 或 None, 從文字看出的幣別或 None)。(12.50) 與 -12.50 是負數。"""
    if _blank(v):
        return None, None
    s = str(v).strip()
    cur = None
    for sym, code in SYMBOLS:
        if sym in s:
            cur = code
            s = s.replace(sym, "")
    for code in CODES:
        if re.search(rf"\b{code}\b", s, re.I):
            cur = cur or code
            s = re.sub(rf"\b{code}\b", "", s, flags=re.I)
    s = s.replace("$", "").replace(",", "").replace(" ", "").replace(" ", "")
    s = s.translate(str.maketrans("０１２３４５６７８９．－，", "0123456789.-,")).replace(",", "")
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    if s.endswith("-"):
        neg, s = True, s[:-1]
    if not re.fullmatch(r"[-+]?\d+(\.\d+)?", s):
        return None, cur
    try:
        d = Decimal(s)
    except InvalidOperation:
        return None, cur
    return (-d if neg else d), cur


def to_amount(v):
    """相容舊介面：回傳 float 或 None。"""
    d, _ = parse_amount(v)
    return float(d) if d is not None else None


def norm_key(raw, kc):
    s = str(raw).strip()
    if s.startswith("#"):
        s = s[1:].strip()
    s = s.lower()
    for p in kc.get("strip_prefixes") or []:
        if p and s.startswith(str(p).lower()):
            s = s[len(str(p)):].strip()
            break
    if kc.get("strip_leading_zeros"):
        s = s.lstrip("0") or "0"
    return s


def _loose(k):
    """只用來偵測「編號格式疑似不一致」：只留數字（沒有數字就只留字母數字）、去掉前導零。"""
    d = re.sub(r"\D", "", k)
    return (d.lstrip("0") or "0") if d else re.sub(r"[^0-9a-z]", "", k)


def _prep(df, side, kc, default_cur):
    for col in (side["key"], side["amount"]) + tuple(c for c in (side.get("currency"), side.get("fee")) if c):
        if col not in df.columns:
            raise ValueError(f"{side['name']}缺少欄位「{col}」（現有：{', '.join(map(str, df.columns))}）")
    rows = []
    for i, r in df.reset_index(drop=True).iterrows():
        raw = "" if _blank(r[side["key"]]) else str(r[side["key"]]).strip()
        amt, sym_cur = parse_amount(r[side["amount"]])
        col_cur = str(r[side["currency"]]).strip().upper() if side.get("currency") and not _blank(r[side["currency"]]) else None
        fee = parse_amount(r[side["fee"]])[0] if side.get("fee") else None
        rows.append({"row": i + 2, "raw": raw, "key": norm_key(raw, kc) if raw else "", "amount": amt,
                     "amount_text": "" if _blank(r[side["amount"]]) else str(r[side["amount"]]),
                     "unparseable": amt is None, "currency": col_cur or sym_cur or default_cur, "fee": fee})
    return rows


def _q(d):
    return d.quantize(CENT, rounding=ROUND_HALF_UP)


def reconcile(left_df, right_df, cfg):
    kc = cfg.get("key") or {}
    tol = Decimal(str(cfg.get("tolerance", 0.5)))
    fee_cfg = cfg.get("fee") or ({"percent": float(cfg["fee_rate"]) * 100, "fixed": 0} if cfg.get("fee_rate") is not None else None)
    th = {"min_pair_rate": 0.5, "max_mismatch_rate": 0.2, **(cfg.get("thresholds") or {})}
    default_cur = (cfg.get("currency") or "").upper() or None
    L = _prep(left_df, cfg["left"], kc, default_cur)
    R = _prep(right_df, cfg["right"], kc, default_cur)
    out = []                                         # 每個歸類一筆（配對算一筆、未配對或重複每列一筆）

    def add(cat, key, l=None, r=None, diff=None, exp_fee=None, note=""):
        out.append({"category": cat, "key": key, "left": l, "right": r, "diff": diff, "expected_fee": exp_fee, "note": note})

    def groups(rows):
        g = {}
        for x in rows:
            if x["key"]:
                g.setdefault(x["key"], []).append(x)
        return g
    gl, gr = groups(L), groups(R)
    conflicts = {k for g in (gl, gr) for k, v in g.items() if len({x["raw"] for x in v}) > 1}
    dupl = {k for k, v in gl.items() if len(v) > 1 and k not in conflicts}
    dupr = {k for k, v in gr.items() if len(v) > 1 and k not in conflicts}
    for side, rows in (("left", L), ("right", R)):
        for x in rows:
            if not x["key"]:
                add("missing_key", "", **{side: x}, note="ID is empty")
    for k in sorted(set(gl) | set(gr)):
        lv, rv = gl.get(k, []), gr.get(k, [])
        if k in conflicts:
            for x in lv:
                add("key_conflict", k, l=x, note="different IDs in one file normalize to the same ID")
            for x in rv:
                add("key_conflict", k, r=x, note="different IDs in one file normalize to the same ID")
            continue
        if k in dupl or k in dupr:
            for x in lv:
                add("duplicate_key" if k in dupl else "counterpart_duplicate", k, l=x,
                    note="ID appears more than once" if k in dupl else "the other file has this ID more than once")
            for x in rv:
                add("duplicate_key" if k in dupr else "counterpart_duplicate", k, r=x,
                    note="ID appears more than once" if k in dupr else "the other file has this ID more than once")
            continue
        if lv and not rv:
            add("only_left", k, l=lv[0])
            continue
        if rv and not lv:
            add("only_right", k, r=rv[0])
            continue
        a, b = lv[0], rv[0]
        if a["unparseable"] or b["unparseable"]:
            add("unparseable_amount", k, a, b, note="amount is not a number")
        elif a["currency"] and b["currency"] and a["currency"] != b["currency"]:
            add("currency_mismatch", k, a, b, note=f"{a['currency']} vs {b['currency']}")
        elif a["amount"] < 0 or b["amount"] < 0:
            add("refund", k, a, b, diff=_q(a["amount"] - b["amount"]), note="negative amount (refund?)")
        else:
            diff = _q(a["amount"] - b["amount"])
            if abs(diff) <= tol:
                add("matched", k, a, b, diff=diff)
                continue
            exp = None
            if fee_cfg:
                exp = _q(a["amount"] * Decimal(str(fee_cfg.get("percent", 0))) / 100 + Decimal(str(fee_cfg.get("fixed", 0))))
            elif b["fee"] is not None:
                exp = _q(abs(b["fee"]))
            if exp is not None and abs(diff - exp) <= tol:
                add("fee_difference", k, a, b, diff=diff, exp_fee=exp)
            else:
                add("amount_mismatch", k, a, b, diff=diff, exp_fee=exp, note="amounts differ")
    report = _self_check(L, R, out, th)
    return report, out


def _self_check(L, R, out, th):
    c = {k: 0 for k in CATS}
    for x in out:
        c[x["category"]] += 1
    rows_l = sum(1 for x in out if x["left"] is not None)
    rows_r = sum(1 for x in out if x["right"] is not None)
    paired = sum(c[k] for k in PAIR_CATS)
    base = min(len(L), len(R)) or 1
    pair_rate = paired / base
    mismatch_rate = c["amount_mismatch"] / paired if paired else 0.0
    warnings = []
    if rows_l != len(L) or rows_r != len(R):
        warnings.append("CONSERVATION_FAILED")
    if pair_rate < th["min_pair_rate"]:
        warnings.append("LOW_PAIR_RATE")
        ll = {_loose(x["key"]) for x in L if x["key"]}
        rr = {_loose(x["key"]) for x in R if x["key"]}
        if len(ll & rr) >= max(3, 2 * paired) and len(ll & rr) > paired:
            warnings.append("KEY_FORMAT_SUSPECT")
    if paired and mismatch_rate > th["max_mismatch_rate"]:
        warnings.append("HIGH_MISMATCH_RATE")
    if any(sum(x["unparseable"] for x in T) > 0.05 * max(len(T), 1) for T in (L, R)):
        warnings.append("MANY_UNPARSEABLE")
    for code, cats in (("KEY_CONFLICTS", ("key_conflict",)), ("DUPLICATES", ("duplicate_key",)),
                       ("REFUNDS", ("refund",)), ("CURRENCY_MISMATCH", ("currency_mismatch",)),
                       ("FEE_DIFFERENCES", ("fee_difference",))):
        if any(c[k] for k in cats):
            warnings.append(code)
    rep = {"rows_left": len(L), "rows_right": len(R), **c, "paired": paired, "pair_rate": round(pair_rate, 4),
           "mismatch_rate": round(mismatch_rate, 4), "conservation_ok": "CONSERVATION_FAILED" not in warnings,
           "warnings": warnings, "deliverable": not any(w in BLOCKING for w in warnings),
           # 舊欄位名稱（相容）
           "fee_diff": c["fee_difference"], "mismatched": c["amount_mismatch"],
           "dup_left": sum(1 for x in out if x["category"] == "duplicate_key" and x["left"] is not None),
           "dup_right": sum(1 for x in out if x["category"] == "duplicate_key" and x["right"] is not None),
           "blocked_left": sum(1 for x in out if x["category"] == "counterpart_duplicate" and x["left"] is not None),
           "blocked_right": sum(1 for x in out if x["category"] == "counterpart_duplicate" and x["right"] is not None)}
    rep["details"] = [{"key": x["key"], "category": x["category"]} for x in out]
    return rep


def sheets_for(report, out, cfg):
    lang = cfg.get("lang", "zh") if cfg.get("lang") in LABELS else "zh"
    T = LABELS[lang]
    Ln, Rn = cfg["left"]["name"], cfg["right"]["name"]

    def num(d):
        return float(d) if isinstance(d, Decimal) else d

    def row(x):
        l, r = x["left"] or {}, x["right"] or {}
        return {T["key"]: l.get("raw") or r.get("raw") or x["key"], f"{Ln} ID": l.get("raw"), f"{Ln} amount" if lang == "en" else f"{Ln}金額": num(l.get("amount")),
                f"{Ln} row" if lang == "en" else f"{Ln}列": l.get("row"),
                f"{Rn} ID": r.get("raw"), f"{Rn} amount" if lang == "en" else f"{Rn}金額": num(r.get("amount")),
                f"{Rn} row" if lang == "en" else f"{Rn}列": r.get("row"),
                T["diff"]: num(x["diff"]), T["expected_fee"]: num(x["expected_fee"]), T["note"]: x["note"]}
    summary = [{T["item"]: "Ready to deliver" if lang == "en" else "可直接交付",
                T["value"]: ("YES" if report["deliverable"] else "NO - needs review") if lang == "en"
                else ("是" if report["deliverable"] else "否，需要人工確認")}]
    summary += [{T["item"]: k, T["value"]: report[k]} for k in ("rows_left", "rows_right", "paired", "pair_rate", "mismatch_rate")]
    summary += [{T["item"]: T[k].format(L=Ln, R=Rn), T["value"]: report[k]} for k in CATS]
    summary += [{T["item"]: f"WARNING {w}", T["value"]: WARN_TEXT[w].format(**report)} for w in report["warnings"]]
    sheets = {T["summary"]: pd.DataFrame(summary)}
    if lang == "en":
        sheets[T["readme"]] = pd.DataFrame({"": README_EN})
    for k in CATS:
        items = [row(x) for x in out if x["category"] == k]
        if items or k in ("matched", "fee_difference", "amount_mismatch", "only_left", "only_right"):
            sheets[T[k].format(L=Ln, R=Rn)[:31]] = pd.DataFrame(items, columns=list(row({"left": None, "right": None,
                                                                                              "key": "", "diff": None,
                                                                                              "expected_fee": None,
                                                                                              "note": ""}).keys()))
    return sheets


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


def main(argv):
    cfg_path, left, right, out_xlsx, out_report = argv[1:6]
    cfg = json.loads(Path(cfg_path).read_text(encoding="utf-8-sig"))
    report, out = reconcile(read_table(left), read_table(right), cfg)
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as w:
        for name, df in sheets_for(report, out, cfg).items():
            df.to_excel(w, sheet_name=name[:31], index=False)
    from openpyxl import load_workbook
    wb = load_workbook(out_xlsx)
    neutralize(wb)
    wb.save(out_xlsx)
    Path(out_report).write_text(json.dumps(report, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
    print(json.dumps({k: v for k, v in report.items() if k != "details"}, ensure_ascii=False, default=str))
    return 0 if report["deliverable"] else 2


if __name__ == "__main__":
    sys.exit(main(sys.argv))
