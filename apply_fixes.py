#!/usr/bin/env python3
"""Apply the model-review fixes to the Honeywell Flour Mills workbook.

Usage:
    python3 apply_fixes.py "HONEYWELL FINANCIAL MODEL FORECASTING 2026 - 2030.xlsx"
    python3 apply_fixes.py workbook.xlsx --in-place

By default a ``*_fixed.xlsx`` copy is written next to the input file.
Requires openpyxl (``pip install openpyxl``). Open the result in Excel or
LibreOffice Calc so formulas recalculate and cached values refresh.

Fixes applied
-------------
1. Fiscal calendar: Honeywell's financial year ends 31 March, so every
   timing block is moved from Jan-Dec to Apr-Mar (FY2025 = Apr 2024-Mar 2025,
   forecast FY2026-FY2030 = Apr 2025-Mar 2030).
2. Normalised forecast items: net operating gains, impairment and finance
   income were held flat at FY2025 levels (finance income was largely
   FX-driven). They now use the FY2021-FY2025 median, consistent with the
   existing revenue-growth and tax assumptions.
3. Revenue growth fades 10% (relative) per year from the historical median
   instead of staying flat for five years.
4. Finance-cost rate uses the historical median instead of the mean, which
   was distorted by FY2024 (finance costs were 108% of borrowings, driven by
   FX losses rather than interest). The WACC cost of debt is now linked to
   that input instead of being hardcoded.
5. FCFF tax is now EBIT x marginal tax rate (the WACC tax rate), instead of
   total income tax on PBT, which included finance income/costs.
6. Equity bridge now also deducts the lease liability and adds long-term
   loan receivables, instead of only borrowings less cash.
7. Sensitivity table now shows implied share price (not enterprise value),
   with WACC at +/-1% and +/-2% around the base case, using explicit
   formulas instead of an Excel data table.
8. Polish: company location corrected to Nigeria, typos fixed, TEMPLATE
   sheet removed, units/basis notes added to the Model Guide.

Not fixed here (needs source data / analyst judgement): the income statement
matches Company figures while the balance sheet matches Group figures in the
FY2025 annual report, so the extraction should be redone on a single basis;
capex/D&A linkage to PPE and capacity; working-capital days; dividend/cash
policy; WACC input sources (beta, ERP, share-price date); rebasing to FY2026
actuals.
"""

import argparse
import datetime as dt
import os
import sys

try:
    import openpyxl
except ImportError:  # pragma: no cover
    sys.exit("openpyxl is required: pip install openpyxl")

FORECAST_COLS = ["N", "O", "P", "Q", "R"]  # FY2026-FY2030
ALL_COLS = ["I", "J", "K", "L", "M"] + FORECAST_COLS  # FY2021-FY2030

TYPO_FIXES = {
    "Uniited States": "Nigeria",
    "Model Navigatiom": "Model Navigation",
    "Income Startement Assumptions": "Income Statement Assumptions",
    "Retained Earrnings Schedule": "Retained Earnings Schedule",
    "Net Cash from Financiang Activities": "Net Cash from Financing Activities",
    "Current Liabilites": "Current Liabilities",
    "Other Current Liabilites": "Other Current Liabilities",
    "Free CashFlow to the Firm": "Free Cash Flow to the Firm",
}


def fix_timing_blocks(wb):
    """Move every Jan-Dec timing block to Honeywell's Apr-Mar fiscal year."""
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, dt.datetime):
                    # FY<year> runs 1 Apr <year-1> to 31 Mar <year>.
                    if (cell.value.month, cell.value.day) == (1, 1):
                        cell.value = dt.datetime(cell.value.year - 1, 4, 1)
                    elif (cell.value.month, cell.value.day) == (12, 31):
                        cell.value = dt.datetime(cell.value.year, 3, 31)


def fix_inputs(wb):
    ws = wb["INPUT"]
    # Revenue growth: median in FY2026, then fade 10% relative per year.
    ws["N11"] = "=MEDIAN($I11:$M11)"
    for prev, col in zip(FORECAST_COLS, FORECAST_COLS[1:]):
        ws[f"{col}11"] = f"={prev}11*0.9"
    # Normalise one-off-heavy lines at the historical median.
    for row in (14, 15, 17):  # operating gains, impairment, finance income
        for col in FORECAST_COLS:
            ws[f"{col}{row}"] = f"=MEDIAN($I{row}:$M{row})"
    # Finance-cost rate: median, so FY2024 FX distortion does not dominate.
    for col in FORECAST_COLS:
        ws[f"{col}18"] = "=MEDIAN($I18:$M18)"
    # CALCULATION bypassed INPUT for these lines (it rolled FY2025 forward
    # directly), so link it to the normalised inputs.
    calc = wb["CALCULATION"]
    for row in (14, 15, 17):
        for col in FORECAST_COLS:
            calc[f"{col}{row}"] = f"=INPUT!{col}{row}"


def fix_valuation(wb):
    ws = wb["VALUATION"]
    # Link pre-tax cost of debt to the (now median) finance-cost input.
    ws["F18"] = "=-INPUT!N18"
    ws["D19"] = "Marginal tax rate"
    # FCFF tax on EBIT at the marginal rate.
    ws["D42"] = "Tax on EBIT"
    for col in FORECAST_COLS:
        ws[f"{col}42"] = f"=-{col}41*$F$19"
    # Fuller equity bridge.
    ws["D52"], ws["E52"] = "Enterprise Value", "=SUM(N50:S50)"
    ws["D53"] = "Less: Borrowings"
    ws["E53"] = ("='STATEMENT OF FINANCIAL POSITION'!M43"
                 "+'STATEMENT OF FINANCIAL POSITION'!M52")
    ws["D54"] = "Less: Lease liability"
    ws["E54"] = "='STATEMENT OF FINANCIAL POSITION'!M45"
    ws["D55"] = "Add: Cash and cash equivalents"
    ws["E55"] = "='STATEMENT OF FINANCIAL POSITION'!M25"
    ws["D56"] = "Add: Long-term loan receivables"
    ws["E56"] = "='STATEMENT OF FINANCIAL POSITION'!M16"
    ws["D57"], ws["E57"] = "Equity Value", "=E52-E53-E54+E55+E56"
    ws["D58"], ws["E58"] = "Outstanding Shares (million)", "=F27"
    ws["D59"], ws["E59"] = "Implied Share Price", "=E57/(E58*1000)"
    ws["D60"], ws["E60"] = "Current Share Price", "=F26"
    ws["D61"], ws["E61"] = "Implied upside/(downside)", "=E59/E60-1"
    ws["E61"].number_format = '0.0%'
    for row in range(52, 62):
        if row != 61:
            ws[f"E{row}"].number_format = '#,##0.00_);[Red](#,##0.00)'

    # Sensitivity: implied share price, explicit formulas (no data table).
    ws["D65"] = "Sensitivity Table (implied share price, NGN)"
    ws["I67"] = "WACC AND TERMINAL GROWTH SENSITIVITY ANALYSIS"
    ws["H67"] = "WACC \\ g"
    ws["H68"] = "=E59"
    growth = [0.02, 0.03, 0.04, 0.05, 0.06]
    for j, g in enumerate(growth):
        col = chr(ord("I") + j)
        ws[f"{col}68"] = g
        ws[f"{col}68"].number_format = '0.00%'
    for i, delta in enumerate([-0.02, -0.01, 0.0, 0.01, 0.02]):
        row = 69 + i
        ws[f"H{row}"] = f"=$F$34{delta:+.2f}" if delta else "=$F$34"
        ws[f"H{row}"].number_format = '0.00%'
        for j in range(len(growth)):
            col = chr(ord("I") + j)
            # EV(w,g) from forecast FCFF, then the same equity bridge.
            ev = (
                f"($N$46/(1+$H{row})^1+$O$46/(1+$H{row})^2"
                f"+$P$46/(1+$H{row})^3+$Q$46/(1+$H{row})^4"
                f"+$R$46/(1+$H{row})^5"
                f"+($R$46*(1+{col}$68)/($H{row}-{col}$68))/(1+$H{row})^5)"
            )
            ws[f"{col}{row}"] = f"=({ev}-$E$53-$E$54+$E$55+$E$56)/($E$58*1000)"
            ws[f"{col}{row}"].number_format = '#,##0.00'
    # The old revenue-growth sensitivity heading had no table under it.
    if ws["I76"].value and "REVENUE GROWTH" in str(ws["I76"].value):
        ws["I76"] = None


def fix_polish(wb):
    if "TEMPLATE" in wb.sheetnames:
        del wb["TEMPLATE"]
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    for wrong, right in TYPO_FIXES.items():
                        if wrong in cell.value:
                            cell.value = cell.value.replace(wrong, right)
    guide = wb["MODEL GUIDE"]
    notes = [
        "Units: NGN'000 unless otherwise stated; shares in millions; "
        "per-share figures in NGN.",
        "Fiscal year ends 31 March (FY2025 = Apr 2024-Mar 2025).",
        "Basis warning: income statement extraction matches Company figures "
        "while the balance sheet matches Group figures in the FY2025 annual "
        "report - re-extract on a single basis before relying on outputs.",
        "Forecast operating gains, impairment and finance income are "
        "normalised at FY2021-FY2025 medians; revenue growth fades 10% "
        "relative per year from the historical median.",
        "FCFF tax = EBIT x marginal tax rate. Equity bridge deducts "
        "borrowings and lease liability, adds cash and long-term loan "
        "receivables.",
    ]
    row = guide.max_row + 2
    guide.cell(row=row, column=2, value="Review Notes")
    for note in notes:
        row += 1
        guide.cell(row=row, column=3, value=note)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", help="Path to the .xlsx model")
    parser.add_argument("--in-place", action="store_true",
                        help="Overwrite the input instead of writing *_fixed.xlsx")
    args = parser.parse_args()

    wb = openpyxl.load_workbook(args.workbook)
    fix_timing_blocks(wb)
    fix_inputs(wb)
    fix_valuation(wb)
    fix_polish(wb)
    wb.calculation.fullCalcOnLoad = True

    if args.in_place:
        out = args.workbook
    else:
        stem, ext = os.path.splitext(args.workbook)
        out = f"{stem}_fixed{ext}"
    wb.save(out)
    print(f"Wrote {out}")
    print("Open it in Excel/LibreOffice Calc to recalculate cached values.")


if __name__ == "__main__":
    main()
