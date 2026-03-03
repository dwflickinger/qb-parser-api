# QuickBooks Report Parser API

Parse QuickBooks financial reports (P&L, Balance Sheet, AR/AP Aging, Trial Balance) from CSV, XLSX, or PDF into clean structured JSON.

## Endpoints

- `POST /parse` — Parse a QB report file (multipart/form-data)
- `POST /detect` — Auto-detect report type without full parsing
- `GET /health` — Health check
- `GET /supported-formats` — List supported report types and formats

## Usage

```bash
curl -X POST https://your-url.vercel.app/parse \
  -F "file=@my-pnl.xlsx" \
  -F "report_type=pnl"
```

## Supported Report Types
- `pnl` — Profit & Loss
- `balance_sheet` — Balance Sheet
- `ar_aging` — AR Aging Summary
- `ap_aging` — AP Aging Summary
- `general` — General Ledger / Trial Balance
