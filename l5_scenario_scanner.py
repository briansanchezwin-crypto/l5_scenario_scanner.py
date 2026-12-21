import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

REPORT_FILE = "amazon_fpa_report.xlsx"
df = pd.read_excel(REPORT_FILE, sheet_name="P&L Variance")

# Recalculate in Python so it works even before Excel evaluates L4 formulas
df["Var vs OP2 ($M)"] = df["Actual_Rev ($M)"] - df["OP2_Rev ($M)"]
df["Var vs OP2 (%)"] = (
    (df["Var vs OP2 ($M)"] / df["OP2_Rev ($M)"]).fillna(0) * 100
).round(2)
df["COGS (% of Rev)"] = (
    (df["COGS ($M)"] / df["Actual_Rev ($M)"]).fillna(0) * 100
).round(2)
df["Gross Profit ($M)"] = df["Actual_Rev ($M)"] - df["COGS ($M)"]
df["Gross Margin (%)"] = (
    (df["Gross Profit ($M)"] / df["Actual_Rev ($M)"]).fillna(0) * 100
).round(2)
df["OPEX (% of Rev)"] = (
    (df["OPEX ($M)"] / df["Actual_Rev ($M)"]).fillna(0) * 100
).round(2)
df["Operating Income ($M)"] = df["Gross Profit ($M)"] - df["OPEX ($M)"]
df["Operating Margin (%)"] = (
    (df["Operating Income ($M)"] / df["Actual_Rev ($M)"]).fillna(0) * 100
).round(2)

monthly = df[df["Month"] != "FY Total"].copy()
tot = df[df["Month"] == "FY Total"].iloc[0]

# ==============================================================================
# 1. GENERATE EXECUTIVE WBR / MBR COMMENTARY & RED FLAGS
# ==============================================================================
summary_lines = []

op2_var = tot["Var vs OP2 ($M)"]
op2_pct = tot["Var vs OP2 (%)"]
direction = "beat" if op2_var >= 0 else "missed"
summary_lines.append(
    f"• Full-Year Topline: Actual revenue of ${tot['Actual_Rev ($M)']:.2f}M"
    f" {direction} OP2 by ${abs(op2_var):.2f}M ({op2_pct:+.2f}%), delivering"
    f" ${tot['Operating Income ($M)']:.2f}M in Operating Income"
    f" ({tot['Operating Margin (%)']:.2f}% margin)."
)

summary_lines.append(
    "• Cost Structure (Vertical): COGS accounted for"
    f" {tot['COGS (% of Rev)']:.2f}% of revenue (Gross Margin:"
    f" {tot['Gross Margin (%)']:.2f}%), while OPEX represented"
    f" {tot['OPEX (% of Rev)']:.2f}% of revenue."
)

misses = monthly[monthly["Var vs OP2 ($M)"] < 0]
if not misses.empty:
  worst = misses.loc[misses["Var vs OP2 ($M)"].idxmin()]
  summary_lines.append(
      f"• Key Topline Risk: {len(misses)} month(s) missed OP2, led by"
      f" {worst['Month']} (${worst['Var vs OP2 ($M)']:+.2f}M /"
      f" {worst['Var vs OP2 (%)']:+.2f}% vs. OP2)."
  )
else:
  summary_lines.append(
      "• Key Topline Highlight: Every month met or beat OP2 revenue targets."
  )

low_margin = monthly[monthly["Operating Margin (%)"] < 10.0]
if not low_margin.empty:
  lowest = low_margin.loc[low_margin["Operating Margin (%)"].idxmin()]
  summary_lines.append(
      f"• Margin Compression Alert: {lowest['Month']} hit a low of"
      f" {lowest['Operating Margin (%)']:.2f}% operating margin (COGS:"
      f" {lowest['COGS (% of Rev)']:.2f}%, OPEX:"
      f" {lowest['OPEX (% of Rev)']:.2f}%)—investigate operational drivers."
  )

# ==============================================================================
# 2. BUILD DYNAMIC L5 SCENARIO MODEL & EXECUTIVE SUMMARY TABS
# ==============================================================================
scenarios_setup = [
    ("Base Case (FY Actuals)", 0.00, 0.00, 0.00),
    ("Downside: Volume -5%, OPEX +5%", -0.05, -0.05, 0.05),
    ("Upside: Volume +5%, OPEX Flat", 0.05, 0.05, 0.00),
    ("Cost Squeeze: Rev Flat, COGS +5%", 0.00, 0.05, 0.00),
    ("Efficiency Push: Rev Flat, OPEX -8%", 0.00, 0.00, -0.08),
]

with pd.ExcelWriter(
    REPORT_FILE, engine="openpyxl", mode="a", if_sheet_exists="replace"
) as writer:
  wb = writer.book

  ws_scen = wb.create_sheet("L5 What-If Scenarios")

  header_fill = PatternFill(
      start_color="232F3E", end_color="232F3E", fill_type="solid"
  )
  input_fill = PatternFill(
      start_color="D9E1F2", end_color="D9E1F2", fill_type="solid"
  )
  header_font = Font(bold=True, color="FFFFFF")
  blue_input_font = Font(bold=True, color="0000FF")
  thin_border = Border(
      left=Side(style="thin", color="D9D9D9"),
      right=Side(style="thin", color="D9D9D9"),
      top=Side(style="thin", color="D9D9D9"),
      bottom=Side(style="thin", color="D9D9D9"),
  )

  headers = [
      "Scenario Name",
      "Rev Change (%)",
      "COGS Change (%)",
      "OPEX Change (%)",
      "Projected Rev ($M)",
      "Projected COGS ($M)",
      "Projected OPEX ($M)",
      "Operating Income ($M)",
      "OI Impact vs Base ($M)",
      "Operating Margin (%)",
  ]
  ws_scen.append(headers)
  for cell in ws_scen[1]:
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center")

  tot_row_idx = len(df) + 1

  for idx, (name, rev_chg, cogs_chg, opex_chg) in enumerate(
      scenarios_setup, start=2
  ):
    ws_scen[f"A{idx}"] = name
    ws_scen[f"B{idx}"] = rev_chg
    ws_scen[f"C{idx}"] = cogs_chg
    ws_scen[f"D{idx}"] = opex_chg

    ws_scen[f"E{idx}"] = f"='P&L Variance'!$D${tot_row_idx}*(1+B{idx})"
    ws_scen[f"F{idx}"] = f"='P&L Variance'!$E${tot_row_idx}*(1+C{idx})"
    ws_scen[f"G{idx}"] = f"='P&L Variance'!$F${tot_row_idx}*(1+D{idx})"
    ws_scen[f"H{idx}"] = f"=E{idx}-F{idx}-G{idx}"
    ws_scen[f"I{idx}"] = f"=H{idx}-$H$2"
    ws_scen[f"J{idx}"] = f"=IFERROR((H{idx}/E{idx})*100, 0)"

    for col in ["B", "C", "D"]:
      ws_scen[f"{col}{idx}"].fill = input_fill
      ws_scen[f"{col}{idx}"].font = blue_input_font
      ws_scen[f"{col}{idx}"].number_format = "+0.0%;-0.0%;0.0%"
      ws_scen[f"{col}{idx}"].border = thin_border

    for col in ["E", "F", "G", "H", "I"]:
      ws_scen[f"{col}{idx}"].number_format = "$#,##0.00"
      ws_scen[f"{col}{idx}"].border = thin_border

    ws_scen[f"J{idx}"].number_format = '0.00"%"'
    ws_scen[f"J{idx}"].border = thin_border

  ws_scen["A8"] = (
      "Note: Blue cells (Columns B–D) are live inputs—change any % in Excel to"
      " test new VP scenarios."
  )
  ws_scen["A8"].font = Font(italic=True, color="595959")

  for col in ws_scen.columns:
    max_len = max(len(str(cell.value or "")) for cell in col)
    ws_scen.column_dimensions[col[0].column_letter].width = max(max_len + 4, 16)

  ws_exec = wb.create_sheet("Executive Summary")
  ws_exec["A1"] = "WBR / MBR Executive Commentary (Auto-Generated)"
  ws_exec["A1"].font = header_font
  ws_exec["A1"].fill = header_fill

  for r_idx, line in enumerate(summary_lines, start=3):
    ws_exec[f"A{r_idx}"] = line
    ws_exec[f"A{r_idx}"].font = Font(size=11)

  ws_exec.column_dimensions["A"].width = 115

print("Done! All 3 tabs are formatted and ready in amazon_fpa_report.xlsx.")
