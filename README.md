## Honeywell Flour Mills Plc — Financial Model & DCF Valuation

A full three-statement financial model and discounted cash flow (DCF) valuation
for Honeywell Flour Mills Plc (NGX: HONYFLOUR), a Nigerian wheat-based foods
manufacturer (flour, semolina, pasta, and noodles) majority-owned by Flour
Mills of Nigeria Plc.

Honeywell's financial year ends **31 March** (FY2025 = Apr 2024–Mar 2025), and
the forecast covers FY2026–FY2030 on that basis. Figures are in **NGN'000**
unless otherwise stated; shares are in millions and per-share figures in NGN.

### What's inside
- **Historicals**: FY2021–FY2025 income statement, balance sheet, and cash
  flow, built from audited financial statements.
- **Forecast**: Explicit 5-year projection (FY2026–FY2030) of revenue,
  margins, working capital, capex, and financing. Revenue growth starts at
  the FY2021–FY2025 median and fades 10% (relative) per year; net operating
  gains, impairment, and finance income are normalised at historical medians
  rather than held at FY2025 levels (FY2025 finance income was largely
  FX-driven); the finance-cost rate uses the historical median so the
  FX-distorted FY2024 does not dominate.
- **DCF Valuation**: FCFF-based intrinsic valuation using a bottom-up WACC
  (CAPM cost of equity, post-tax cost of debt) and terminal growth
  assumption. FCFF tax is EBIT × marginal tax rate. The equity bridge deducts
  borrowings and the lease liability and adds cash and long-term loan
  receivables.
- **Sensitivity analysis**: WACC (±1% and ±2% around base) vs. terminal
  growth rate sensitivity on the **implied share price**.

### Structure
| Tab | Purpose |
|---|---|
| Cover Page | Company overview and model summary |
| Model Guide | Navigation, assumption key, and review notes |
| Historicals | FY2021–FY2025 reported financials |
| Input | Editable driver assumptions |
| Calculation | Supporting schedules (WACC, working capital, D&A, debt) |
| Income Statement | Full P&L, historical and forecast |
| Statement of Financial Position | Balance sheet, historical and forecast |
| Cashflow Statement | CFO/CFI/CFF and FCFF build |
| Valuation | DCF, WACC build-up, implied share price |

### Applying the review fixes
The workbook is binary, so the model-review fixes ship as a reproducible
script rather than a committed .xlsx:

```bash
pip install openpyxl
python3 apply_fixes.py "HONEYWELL FINANCIAL MODEL FORECASTING 2026 - 2030.xlsx"
```

This writes a `*_fixed.xlsx` copy (use `--in-place` to overwrite). Open the
result in Excel or LibreOffice Calc to recalculate cached values. After the
fixes the balance sheet still balances in every forecast year, WACC is
~29.1%, and the implied share price is ~NGN 13.82 vs. the NGN 16.85 reference
price in the model.

### Known limitations / next steps
- **Basis**: the income-statement extraction matches Company figures while
  the balance sheet matches Group figures in the FY2025 annual report.
  Re-extract on a single basis before relying on the outputs.
- Capex/D&A are not yet linked to the PPE schedule and capacity; working
  capital days, dividend/cash policy, and WACC input sources (beta, equity
  risk premium, share-price date) need documenting.
- Rebase to FY2026 actuals and roll the forecast to FY2027–FY2031.

### Status
Built on FY2021–FY2025 audited actuals with a 5-year explicit forecast
(FY2026–FY2030). Periodic rebasing planned as new audited results are
released.

### Disclaimer
Built for educational and personal analytical purposes. Not investment
advice.
