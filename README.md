# Invoice & Payout Reconciliation Tools (free, offline)

Three small Python tools for online sellers and bookkeepers. They run **on your own computer**; your files are
never uploaded anywhere, and no AI service is called.

| Tool | What it does |
|---|---|
| `tools/reconcile_tables.py` | Reconcile two tables (store orders vs PayPal/Stripe/platform payouts, invoices vs bank statement): matched, difference is exactly the fee, amount mismatch, only in one file, duplicates |
| `tools/invoice_extract.py` | A folder of PDF invoices/bills -> one Excel sheet. Totals that don't add up, duplicate invoice numbers and scanned pages are flagged with the reason, **never guessed** |
| `tools/invoice_make.py` | Line items (CSV) -> an Excel invoice workbook, one sheet per invoice with live formulas, plus a summary |

Every tool writes a report with a **conservation check**: every input row must end up somewhere in the output.

## Install

```
pip install -r requirements.txt
```

## Try it (all files in `examples/` are fictional)

```
python tools/reconcile_tables.py examples/config_en.json examples/orders_sample.csv examples/payouts_sample.csv reconciliation.xlsx report.json
python tools/invoice_extract.py - examples/invoices invoices.xlsx report.json
python tools/invoice_make.py examples/invoice_config.json examples/line_items.csv invoices_out.xlsx report.json
```

The reconciliation example finds 6 orders whose difference is exactly the processing fee, 2 orders with no payout
and 1 payout with no order. The invoice example reads 8 PDFs: 4 are fine, and 4 are flagged on purpose (tax
doesn't add up, duplicate number, missing total, scanned page).

Use your own files by writing a config with your column names:

```json
{"lang": "en", "left":  {"name": "Orders",  "key": "order_id",  "amount": "order_total"},
               "right": {"name": "Payouts", "key": "reference", "amount": "net_amount", "fee": "fee"}}
```

## Want more?

- **AI-agent version for Shopify, PayPal & Stripe** (presets for the standard exports, Shopify line-item rows and
  PayPal withdrawals handled, privacy-safe column inspection, one-command use from Claude Code or Codex):
  [Payout Reconciler on Capafy](https://capafy.ai/agent/2228953099)
- **Done for you**: send your exports and get the reconciled workbook back:
  [Fiverr: reconcile your Shopify, PayPal and Stripe payouts in Excel](https://www.fiverr.com/genesiscore_168/reconcile-your-shopify-paypal-and-stripe-payouts-in-excel)

## Limits

- `invoice_extract` reads PDFs that have a text layer. Scanned pages and photos need OCR and are listed for you to
  check.
- `invoice_make` makes commercial invoices / billing statements. It does not issue tax-authority e-invoices
  (for example Taiwan's 統一發票).
- No currency conversion: different currencies are never added together.

## License

MIT, see [LICENSE](LICENSE).

---

## 中文說明

三個在**你自己電腦上**執行的免費小工具，資料不會上傳，也不呼叫任何 AI 服務：

- **reconcile_tables**：兩張表對帳（訂單 vs 平台撥款、帳單 vs 銀行明細）。結果分成：相符、差額剛好是手續費、金額不符、只在一邊、重複。
- **invoice_extract**：把一批發票 PDF 整理成一張 Excel 總表。金額對不上、號碼重複、掃描檔都會標出原因，**不猜數字**。
- **invoice_make**：把品項明細 CSV 做成 Excel 請款單，每張一個分頁，含公式。

中文範例：

```
python tools/reconcile_tables.py examples/config.json examples/示範_訂單.csv examples/示範_撥款.csv 對帳結果.xlsx 報告.json
```

`invoice_make` 產生的是請款單／商業 Invoice，**不是**統一發票；統一發票要透過財政部電子發票系統開立。
