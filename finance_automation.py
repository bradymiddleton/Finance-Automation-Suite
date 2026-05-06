"""
============================================================
  Finance Automation Suite
  Author: Brady Middleton
  Description:
      Automates three core finance workflows commonly found
      in Sales Finance and FP&A environments:
        1. Variance Analysis   — Budget vs. Actual with flagging
        2. P&L Summary         — Revenue, costs, and margin reporting
        3. Rebate Reconciliation — Match rebates to qualifying deals

      Outputs a formatted, multi-tab Excel workbook ready for
      stakeholder review or Power BI ingestion.

  Dependencies: pandas, numpy, openpyxl
  Usage: python finance_automation.py
============================================================
"""

import pandas as pd
import numpy as np
from datetime import date
from openpyxl import load_workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter


# ─────────────────────────────────────────────────────────────
# SECTION 1 — SAMPLE DATA GENERATION
# In production, replace these with: pd.read_csv(), pd.read_excel(),
# or a SQL query via sqlalchemy / pyodbc.
# ─────────────────────────────────────────────────────────────

def generate_variance_data() -> pd.DataFrame:
    """
    Simulates a quarterly budget vs. actual dataset by region and category.
    Replace with live ERP/FP&A export in production.
    """
    np.random.seed(42)
    regions     = ["North America", "EMEA", "APAC", "Latin America"]
    categories  = ["Hardware Revenue", "Software Revenue", "Services", "Rebates Paid", "COGS"]
    quarters    = ["Q1", "Q2", "Q3", "Q4"]

    rows = []
    for quarter in quarters:
        for region in regions:
            for category in categories:
                budget = np.random.randint(500_000, 5_000_000)
                # Inject realistic variance: some over, some under
                variance_pct = np.random.uniform(-0.20, 0.25)
                actual = int(budget * (1 + variance_pct))
                rows.append({
                    "Quarter":  quarter,
                    "Region":   region,
                    "Category": category,
                    "Budget":   budget,
                    "Actual":   actual,
                })
    return pd.DataFrame(rows)


def generate_pl_data() -> pd.DataFrame:
    """
    Simulates monthly P&L line items across product lines.
    Replace with live GL / ERP export in production.
    """
    np.random.seed(7)
    months       = pd.date_range("2025-01-01", periods=12, freq="MS")
    product_lines = ["GPU — Data Center", "GPU — Gaming", "CPU — EPYC", "Embedded & Adaptive"]

    rows = []
    for month in months:
        for product in product_lines:
            revenue      = np.random.randint(10_000_000, 80_000_000)
            cogs         = int(revenue * np.random.uniform(0.35, 0.55))
            opex         = int(revenue * np.random.uniform(0.10, 0.20))
            gross_profit = revenue - cogs
            operating_income = gross_profit - opex
            rows.append({
                "Month":            month.strftime("%b %Y"),
                "Product Line":     product,
                "Revenue":          revenue,
                "COGS":             cogs,
                "Gross Profit":     gross_profit,
                "Gross Margin %":   round(gross_profit / revenue * 100, 2),
                "OpEx":             opex,
                "Operating Income": operating_income,
                "Op. Margin %":     round(operating_income / revenue * 100, 2),
            })
    return pd.DataFrame(rows)


def generate_rebate_data() -> pd.DataFrame:
    """
    Simulates a deal register and a separate rebate claims log.
    Reconciliation matches claims to qualifying deals.
    Replace with CRM / pricing tool exports in production.
    """
    np.random.seed(99)
    deal_ids  = [f"DEAL-{str(i).zfill(4)}" for i in range(1, 51)]
    customers = [f"Customer {chr(65 + i % 26)}{i // 26}" for i in range(50)]

    deals = pd.DataFrame({
        "Deal ID":          deal_ids,
        "Customer":         customers,
        "Deal Value":       np.random.randint(100_000, 2_000_000, 50),
        "Discount %":       np.random.uniform(0.05, 0.30, 50).round(4),
        "Rebate Eligible":  np.random.choice([True, False], 50, p=[0.6, 0.4]),
        "Close Date":       pd.date_range("2025-01-01", periods=50, freq="7D").strftime("%Y-%m-%d"),
    })

    # Rebate claims — only a subset of eligible deals file claims
    eligible_ids = deals[deals["Rebate Eligible"]]["Deal ID"].tolist()
    claimed_ids  = np.random.choice(eligible_ids, size=int(len(eligible_ids) * 0.75), replace=False)

    claims = pd.DataFrame({
        "Deal ID":       claimed_ids,
        "Claimed Amount": [
            int(deals.loc[deals["Deal ID"] == d, "Deal Value"].values[0]
                * deals.loc[deals["Deal ID"] == d, "Discount %"].values[0]
                * np.random.uniform(0.85, 1.05))   # slight claim variance
            for d in claimed_ids
        ]
    })

    return deals, claims


# ─────────────────────────────────────────────────────────────
# SECTION 2 — ANALYSIS FUNCTIONS
# ─────────────────────────────────────────────────────────────

VARIANCE_FLAG_THRESHOLD = 0.10   # Flag if variance exceeds ±10%


def run_variance_analysis(df: pd.DataFrame) -> pd.DataFrame:
    """
    Computes variance ($) and variance (%) between budget and actual.
    Flags rows that exceed the defined threshold for review.
    """
    df = df.copy()
    df["Variance $"]   = df["Actual"] - df["Budget"]
    df["Variance %"]   = ((df["Actual"] - df["Budget"]) / df["Budget"] * 100).round(2)
    df["Status"]       = df["Variance %"].apply(
        lambda v: "⚠ Over Budget" if v > VARIANCE_FLAG_THRESHOLD * 100
                  else ("✓ Under Budget" if v < -VARIANCE_FLAG_THRESHOLD * 100
                  else "✓ On Track")
    )
    # Summary pivot: total budget vs actual by region
    summary = (
        df.groupby(["Quarter", "Region"])
          .agg(Budget=("Budget", "sum"), Actual=("Actual", "sum"))
          .reset_index()
    )
    summary["Variance $"] = summary["Actual"] - summary["Budget"]
    summary["Variance %"] = ((summary["Variance $"] / summary["Budget"]) * 100).round(2)

    flagged_count = (df["Status"] != "✓ On Track").sum()
    print(f"  [Variance Analysis] {len(df)} line items processed — "
          f"{flagged_count} flagged for review.")
    return df, summary


def run_pl_summary(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Produces a full P&L detail table and an aggregated monthly summary.
    """
    monthly = (
        df.groupby("Month")
          .agg(
              Revenue         =("Revenue",          "sum"),
              COGS            =("COGS",              "sum"),
              Gross_Profit    =("Gross Profit",      "sum"),
              OpEx            =("OpEx",              "sum"),
              Operating_Income=("Operating Income",  "sum"),
          )
          .reset_index()
    )
    monthly.columns = ["Month", "Revenue", "COGS", "Gross Profit", "OpEx", "Operating Income"]
    monthly["Gross Margin %"] = (monthly["Gross Profit"] / monthly["Revenue"] * 100).round(2)
    monthly["Op. Margin %"]   = (monthly["Operating Income"] / monthly["Revenue"] * 100).round(2)

    print(f"  [P&L Summary] {len(df)} product-month rows processed — "
          f"12-month operating income: ${monthly['Operating Income'].sum():,.0f}")
    return df, monthly


def run_rebate_reconciliation(deals: pd.DataFrame, claims: pd.DataFrame) -> pd.DataFrame:
    """
    Merges deal register with rebate claims.
    Flags: Approved, Unclaimed (eligible but no claim), Ineligible, Over-claimed.
    """
    recon = deals.merge(claims, on="Deal ID", how="left")

    # Expected rebate = deal value × discount %
    recon["Expected Rebate"] = (recon["Deal Value"] * recon["Discount %"]).astype(int)
    recon["Claimed Amount"]  = recon["Claimed Amount"].fillna(0).astype(int)
    recon["Variance $"]      = recon["Claimed Amount"] - recon["Expected Rebate"]

    def classify(row):
        if not row["Rebate Eligible"]:
            return "Ineligible"
        if row["Claimed Amount"] == 0:
            return "⚠ Unclaimed"
        if row["Claimed Amount"] > row["Expected Rebate"] * 1.05:
            return "⚠ Over-Claimed"
        return "✓ Approved"

    recon["Recon Status"] = recon.apply(classify, axis=1)

    unclaimed    = (recon["Recon Status"] == "⚠ Unclaimed").sum()
    over_claimed = (recon["Recon Status"] == "⚠ Over-Claimed").sum()
    approved     = (recon["Recon Status"] == "✓ Approved").sum()
    print(f"  [Rebate Recon] {len(recon)} deals — "
          f"{approved} approved, {unclaimed} unclaimed, {over_claimed} over-claimed.")
    return recon


# ─────────────────────────────────────────────────────────────
# SECTION 3 — EXCEL EXPORT WITH FORMATTING
# ─────────────────────────────────────────────────────────────

# Color palette
RED_FILL    = PatternFill("solid", fgColor="FFDCE0")
GREEN_FILL  = PatternFill("solid", fgColor="D6F4D6")
YELLOW_FILL = PatternFill("solid", fgColor="FFF3CD")
HEADER_FILL = PatternFill("solid", fgColor="1A1A2E")
SUBHDR_FILL = PatternFill("solid", fgColor="ED1C24")

HEADER_FONT  = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
SUBHDR_FONT  = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
BODY_FONT    = Font(name="Calibri", size=10)
TITLE_FONT   = Font(name="Calibri", bold=True, size=14, color="1A1A2E")
META_FONT    = Font(name="Calibri", size=9, color="888888")

CURRENCY_FMT = '#,##0'
PERCENT_FMT  = '0.00"%"'
THIN_BORDER  = Border(
    bottom=Side(style="thin", color="CCCCCC"),
    right =Side(style="thin", color="EEEEEE"),
)


def style_header_row(ws, row_num: int, n_cols: int, fill=HEADER_FILL, font=HEADER_FONT):
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=row_num, column=col)
        cell.fill  = fill
        cell.font  = font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def write_title_block(ws, title: str, subtitle: str):
    """Writes a two-row title block at the top of a sheet."""
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 16
    t = ws.cell(row=1, column=1, value=title)
    t.font      = TITLE_FONT
    t.alignment = Alignment(vertical="center")
    s = ws.cell(row=2, column=1, value=subtitle)
    s.font      = META_FONT
    s.alignment = Alignment(vertical="center")


def auto_width(ws, min_w=10, max_w=40):
    """Auto-fit column widths based on content."""
    for col in ws.columns:
        length = max((len(str(c.value)) if c.value else 0) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(length + 2, min_w), max_w)


def apply_currency_cols(ws, col_indices: list, start_row: int, end_row: int):
    for r in range(start_row, end_row + 1):
        for c in col_indices:
            ws.cell(row=r, column=c).number_format = CURRENCY_FMT


def apply_percent_cols(ws, col_indices: list, start_row: int, end_row: int):
    for r in range(start_row, end_row + 1):
        for c in col_indices:
            ws.cell(row=r, column=c).number_format = PERCENT_FMT


def export_to_excel(
    variance_detail, variance_summary,
    pl_detail, pl_monthly,
    recon,
    output_path: str
):
    """
    Writes all analysis outputs to a formatted multi-tab Excel workbook.
    """
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:

        # ── TAB 1: Variance Detail ───────────────────────────────────────
        variance_detail.to_excel(writer, sheet_name="Variance Detail", index=False, startrow=3)
        ws = writer.sheets["Variance Detail"]
        write_title_block(ws, "Variance Analysis — Budget vs. Actual",
                          f"Generated: {date.today()}  |  Flag threshold: ±{VARIANCE_FLAG_THRESHOLD*100:.0f}%")
        style_header_row(ws, 4, len(variance_detail.columns))
        # Conditional row coloring
        for row in ws.iter_rows(min_row=5, max_row=ws.max_row):
            status = row[-1].value or ""
            fill   = GREEN_FILL if "Under" in status else (RED_FILL if "Over" in status else None)
            if fill:
                for cell in row:
                    cell.fill = fill
            for cell in row:
                cell.font   = BODY_FONT
                cell.border = THIN_BORDER
        apply_currency_cols(ws, [4, 5, 6], 5, ws.max_row)   # Budget, Actual, Variance $
        apply_percent_cols(ws,  [7],        5, ws.max_row)   # Variance %
        auto_width(ws)

        # ── TAB 2: Variance Summary ──────────────────────────────────────
        variance_summary.to_excel(writer, sheet_name="Variance Summary", index=False, startrow=3)
        ws2 = writer.sheets["Variance Summary"]
        write_title_block(ws2, "Variance Summary — By Quarter & Region", f"Generated: {date.today()}")
        style_header_row(ws2, 4, len(variance_summary.columns))
        for row in ws2.iter_rows(min_row=5, max_row=ws2.max_row):
            for cell in row:
                cell.font = BODY_FONT; cell.border = THIN_BORDER
        apply_currency_cols(ws2, [3, 4, 5], 5, ws2.max_row)
        apply_percent_cols(ws2,  [6],        5, ws2.max_row)
        auto_width(ws2)

        # ── TAB 3: P&L Detail ───────────────────────────────────────────
        pl_detail.to_excel(writer, sheet_name="P&L Detail", index=False, startrow=3)
        ws3 = writer.sheets["P&L Detail"]
        write_title_block(ws3, "Profit & Loss — Product Line Detail", f"Generated: {date.today()}")
        style_header_row(ws3, 4, len(pl_detail.columns))
        for row in ws3.iter_rows(min_row=5, max_row=ws3.max_row):
            for cell in row:
                cell.font = BODY_FONT; cell.border = THIN_BORDER
        apply_currency_cols(ws3, [3, 4, 5, 7, 8], 5, ws3.max_row)
        apply_percent_cols(ws3,  [6, 9],            5, ws3.max_row)
        auto_width(ws3)

        # ── TAB 4: P&L Monthly Summary ──────────────────────────────────
        pl_monthly.to_excel(writer, sheet_name="P&L Monthly Summary", index=False, startrow=3)
        ws4 = writer.sheets["P&L Monthly Summary"]
        write_title_block(ws4, "P&L Monthly Summary — All Product Lines", f"Generated: {date.today()}")
        style_header_row(ws4, 4, len(pl_monthly.columns))
        for row in ws4.iter_rows(min_row=5, max_row=ws4.max_row):
            oi = row[5].value or 0
            fill = GREEN_FILL if oi > 0 else RED_FILL
            for cell in row:
                cell.fill = fill; cell.font = BODY_FONT; cell.border = THIN_BORDER
        apply_currency_cols(ws4, [2, 3, 4, 5, 6], 5, ws4.max_row)
        apply_percent_cols(ws4,  [7, 8],            5, ws4.max_row)
        auto_width(ws4)

        # ── TAB 5: Rebate Reconciliation ────────────────────────────────
        recon.to_excel(writer, sheet_name="Rebate Reconciliation", index=False, startrow=3)
        ws5 = writer.sheets["Rebate Reconciliation"]
        write_title_block(ws5, "Rebate Reconciliation — Deal Register vs. Claims",
                          f"Generated: {date.today()}  |  Over-claim tolerance: 5%")
        style_header_row(ws5, 4, len(recon.columns))
        status_col = list(recon.columns).index("Recon Status") + 1
        for row in ws5.iter_rows(min_row=5, max_row=ws5.max_row):
            status = row[status_col - 1].value or ""
            fill   = (GREEN_FILL  if "Approved"    in status else
                      RED_FILL    if "Over-Claimed" in status else
                      YELLOW_FILL if "Unclaimed"   in status else None)
            if fill:
                for cell in row:
                    cell.fill = fill
            for cell in row:
                cell.font = BODY_FONT; cell.border = THIN_BORDER
        apply_currency_cols(ws5, [3, 7, 8, 9], 5, ws5.max_row)
        apply_percent_cols(ws5,  [4],            5, ws5.max_row)
        auto_width(ws5)

    print(f"\n  ✓ Workbook saved → {output_path}")


# ─────────────────────────────────────────────────────────────
# SECTION 4 — MAIN
# ─────────────────────────────────────────────────────────────

def main():
    print("\n Finance Automation Suite")
    print(" " + "─" * 44)

    print("\n [1/3] Running Variance Analysis...")
    raw_variance            = generate_variance_data()
    variance_detail, variance_summary = run_variance_analysis(raw_variance)

    print("\n [2/3] Running P&L Summary...")
    raw_pl                  = generate_pl_data()
    pl_detail, pl_monthly   = run_pl_summary(raw_pl)

    print("\n [3/3] Running Rebate Reconciliation...")
    deals, claims           = generate_rebate_data()
    recon                   = run_rebate_reconciliation(deals, claims)

    print("\n Exporting to Excel...")
    export_to_excel(
        variance_detail, variance_summary,
        pl_detail, pl_monthly,
        recon,
        output_path="finance_automation_output.xlsx"
    )

    print("\n ✓ All analyses complete.")
    print(" ─" * 23)
    print(f"   Variance rows flagged : {(variance_detail['Status'] != '✓ On Track').sum()}")
    print(f"   12-mo operating income: ${pl_monthly['Operating Income'].sum():>15,.0f}")
    print(f"   Rebate claims approved : {(recon['Recon Status'] == '✓ Approved').sum()}")
    print(f"   Unclaimed rebates      : {(recon['Recon Status'] == '⚠ Unclaimed').sum()}")
    print()


if __name__ == "__main__":
    main()
