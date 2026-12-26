import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

# ==============================================================================
# 1. CHANGE THESE SETTINGS TO MATCH YOUR PORTAL EXPORT
# ==============================================================================
INPUT_FILE = "portal_data.xlsx"
OUTPUT_FILE = "amazon_fpa_report.xlsx"

COLUMN_MAP = {
    "Month": "Month",
    "OP1_Rev ($M)": "OP1_Rev ($M)",
    "OP2_Rev ($M)": "OP2_Rev ($M)",
    "Actual_Rev ($M)": "Actual_Rev ($M)",
    "COGS ($M)": "COGS ($M)",
    "OPEX ($M)": "OPEX ($M)",
}
# ==============================================================================

# --- 2. AUTO-DETECT THE RIGHT TAB & LOAD DATA ---
expected_cols = [
    "Month",
    "OP1_Rev ($M)",
    "OP2_Rev ($M)",
    "Actual_Rev ($M)",
    "COGS ($M)",
    "OPEX ($M)",
]

excel_file = pd.ExcelFile(INPUT_FILE)
df = None

for sheet in excel_file.sheet_names:
  temp_df = excel_file.parse(sheet).rename(columns=COLUMN_MAP)
  if all(col in temp_df.columns for col in expected_cols):
    df = temp_df[expected_cols].copy()
    print(f"Loaded data from tab: '{sheet}'")
    break

if df is None:
  raise ValueError(
      f"Could not find required columns {expected_cols} on any tab in"
      f" '{INPUT_FILE}'. Tabs checked: {excel_file.sheet_names}"
  )

# Drop blank rows & remove pre-existing total rows so numbers don't double
df = df.dropna(subset=["Month"])
df = df[
    ~df["Month"]
    .astype(str)
    .str.strip()
    .str.lower()
    .isin(["total", "fy total", "grand total", "ytd total"])
].reset_index(drop=True)


def clean_currency(series: pd.Series) -> np.ndarray:
  """Handles $, commas, dashes, -$12.50, ($12.50), and $(12.50) formats cleanly."""
  s = series.fillna(0).astype(str).str.strip()
  s = s.replace({"-": "0", "--": "0", "": "0", "nan": "0", "None": "0"})
  s = s.str.replace(r"[\$,]", "", regex=True).str.strip()
  is_neg = s.str.startswith("(") & s.str.endswith(")")
  s = s.str.replace(r"[\(\)]", "", regex=True).str.strip()
  vals = pd.to_numeric(s, errors="coerce").fillna(0.0)
  return np.where(is_neg, -vals, vals)


num_cols = [
    "OP1_Rev ($M)",
    "OP2_Rev ($M)",
    "Actual_Rev ($M)",
    "COGS ($M)",
    "OPEX ($M)",
]
for col in num_cols:
  df[col] = clean_currency(df[col])


def safe_ratio(num, denom):
  """Returns true decimal ratio (e.g., 0.125 = 12.50%) for Excel % compatibility."""
  return np.where(denom != 0, np.round(num / denom, 6), 0.0)


# --- 3. CORE P&L, VERTICAL & VARIANCE KPIs ---
df["Var vs OP1 ($M)"] = df["Actual_Rev ($M)"] - df["OP1_Rev ($M)"]
df["Var vs OP1 (%)"] = safe_ratio(df["Var vs OP1 ($M)"], df["OP1_Rev ($M)"])
df["Var vs OP2 ($M)"] = df["Actual_Rev ($M)"] - df["OP2_Rev ($M)"]
df["Var vs OP2 (%)"] = safe_ratio(df["Var vs OP2 ($M)"], df["OP2_Rev ($M)"])

df["COGS (% of Rev)"] = safe_ratio(df["COGS ($M)"], df["Actual_Rev ($M)"])
df["Gross Profit ($M)"] = df["Actual_Rev ($M)"] - df["COGS ($M)"]
df["Gross Margin (%)"] = safe_ratio(df["Gross Profit ($M)"], df["Actual_Rev ($M)"])

df["OPEX (% of Rev)"] = safe_ratio(df["OPEX ($M)"], df["Actual_Rev ($M)"])
df["Operating Income ($M)"] = df["Gross Profit ($M)"] - df["OPEX ($M)"]
df["Operating Margin (%)"] = safe_ratio(
    df["Operating Income ($M)"], df["Actual_Rev ($M)"]
)
df["Revenue MoM (%)"] = (
    df["Actual_Rev ($M)"].pct_change().replace([np.inf, -np.inf], 0).fillna(0)
).round(6)

# --- 4. FULL-YEAR TOTAL ROW ---
tot_op1 = df["OP1_Rev ($M)"].sum()
tot_op2 = df["OP2_Rev ($M)"].sum()
tot_act = df["Actual_Rev ($M)"].sum()
tot_cogs = df["COGS ($M)"].sum()
tot_opex = df["OPEX ($M)"].sum()
tot_gp = df["Gross Profit ($M)"].sum()
tot_oi = df["Operating Income ($M)"].sum()

total_row = pd.DataFrame([{
    "Month": "FY Total",
    "OP1_Rev ($M)": tot_op1,
    "OP2_Rev ($M)": tot_op2,
    "Actual_Rev ($M)": tot_act,
    "COGS ($M)": tot_cogs,
    "OPEX ($M)": tot_opex,
    "Var vs OP1 ($M)": tot_act - tot_op1,
    "Var vs OP1 (%)": round((tot_act - tot_op1) / tot_op1, 6) if tot_op1 else 0.0,
    "Var vs OP2 ($M)": tot_act - tot_op2,
    "Var vs OP2 (%)": round((tot_act - tot_op2) / tot_op2, 6) if tot_op2 else 0.0,
    "COGS (% of Rev)": round(tot_cogs / tot_act, 6) if tot_act else 0.0,
    "Gross Profit ($M)": tot_gp,
    "Gross Margin (%)": round(tot_gp / tot_act, 6) if tot_act else 0.0,
    "OPEX (% of Rev)": round(tot_opex / tot_act, 6) if tot_act else 0.0,
    "Operating Income ($M)": tot_oi,
    "Operating Margin (%)": round(tot_oi / tot_act, 6) if tot_act else 0.0,
    "Revenue MoM (%)": None,
}])

final_df = pd.concat([df, total_row], ignore_index=True)

# --- 5. GENERATE EXECUTIVE WBR / MBR COMMENTARY & RED FLAGS ---
monthly = final_df[final_df["Month"] != "FY Total"].copy()
tot = final_df[final_df["Month"] == "FY Total"].iloc[0]
summary_lines = []

op2_var = tot["Var vs OP2 ($M)"]
op2_pct = tot["Var vs OP2 (%)"] * 100
direction = "beat" if op2_var >= 0 else "missed"
summary_lines.append(
    f"• Full-Year Topline: Actual revenue of ${tot['Actual_Rev ($M)']:.2f}M"
    f" {direction} OP2 by ${abs(op2_var):.2f}M ({op2_pct:+.2f}%), delivering"
    f" ${tot['Operating Income ($M)']:.2f}M in Operating Income"
    f" ({tot['Operating Margin (%)'] * 100:.2f}% margin)."
)

summary_lines.append(
    "• Cost Structure (Vertical): COGS accounted for"
    f" {tot['COGS (% of Rev)'] * 100:.2f}% of revenue (Gross Margin:"
    f" {tot['Gross Margin (%)'] * 100:.2f}%), while OPEX represented"
    f" {tot['OPEX (% of Rev)'] * 100:.2f}% of revenue."
)

if not monthly.empty:
  misses = monthly[monthly["Var vs OP2 ($M)"] < 0]
  if not misses.empty:
    worst = misses.loc[misses["Var vs OP2 ($M)"].idxmin()]
    summary_lines.append(
        f"• Key Topline Risk: {len(misses)} month(s) missed OP2, led by"
        f" {worst['Month']} (${worst['Var vs OP2 ($M)']:+.2f}M /"
        f" {worst['Var vs OP2 (%)'] * 100:+.2f}% vs. OP2)."
    )
  else:
    summary_lines.append(
        "• Key Topline Highlight: Every month met or beat OP2 revenue targets."
    )

  low_margin = monthly[monthly["Operating Margin (%)"] < 0.10]
  if not low_margin.empty:
    lowest = low_margin.loc[low_margin["Operating Margin (%)"].idxmin()]
    summary_lines.append(
        f"• Margin Compression Alert: {lowest['Month']} hit a low of"
        f" {lowest['Operating Margin (%)'] * 100:.2f}% operating margin (COGS:"
        f" {lowest['COGS (% of Rev)'] * 100:.2f}%, OPEX:"
        f" {lowest['OPEX (% of Rev)'] * 100:.2f}%)—investigate operational drivers."
    )

# --- 6. EXPORT ALL 3 TABS WITH LIVE FORMULAS & EXECUTIVE-FIRST ORDER ---
with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
  SHEET_NAME = "P&L Variance"
  final_df.to_excel(writer, sheet_name=SHEET_NAME, index=False)
  wb = writer.book
  ws = writer.sheets[SHEET_NAME]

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

  col_map = {
      col: get_column_letter(idx + 1)
      for idx, col in enumerate(final_df.columns)
  }

  for cell in ws[1]:
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center", wrap_text=True)
  ws.row_dimensions[1].height = 28
  ws.freeze_panes = "B2"

  c_op1 = col_map["OP1_Rev ($M)"]
  c_op2 = col_map["OP2_Rev ($M)"]
  c_act = col_map["Actual_Rev ($M)"]
  c_cogs = col_map["COGS ($M)"]
  c_opex = col_map["OPEX ($M)"]
  c_v_op1_d = col_map["Var vs OP1 ($M)"]
  c_v_op1_p = col_map["Var vs OP1 (%)"]
  c_v_op2_d = col_map["Var vs OP2 ($M)"]
  c_v_op2_p = col_map["Var vs OP2 (%)"]
  c_cogs_p = col_map["COGS (% of Rev)"]
  c_gp = col_map["Gross Profit ($M)"]
  c_gm_p = col_map["Gross Margin (%)"]
  c_opex_p = col_map["OPEX (% of Rev)"]
  c_oi = col_map["Operating Income ($M)"]
  c_om_p = col_map["Operating Margin (%)"]
  c_mom_p = col_map["Revenue MoM (%)"]

  currency_cols = [
      c_op1, c_op2, c_act, c_cogs, c_opex, c_v_op1_d, c_v_op2_d, c_gp, c_oi
  ]
  pct_cols = [
      c_v_op1_p, c_v_op2_p, c_cogs_p, c_gm_p, c_opex_p, c_om_p, c_mom_p
  ]

  last_row = ws.max_row
  for r in range(2, last_row + 1):
    ws[f"{c_v_op1_d}{r}"] = f"={c_act}{r}-{c_op1}{r}"
    ws[f"{c_v_op1_p}{r}"] = f"=IFERROR({c_v_op1_d}{r}/{c_op1}{r}, 0)"
    ws[f"{c_v_op2_d}{r}"] = f"={c_act}{r}-{c_op2}{r}"
    ws[f"{c_v_op2_p}{r}"] = f"=IFERROR({c_v_op2_d}{r}/{c_op2}{r}, 0)"
    ws[f"{c_cogs_p}{r}"] = f"=IFERROR({c_cogs}{r}/{c_act}{r}, 0)"
    ws[f"{c_gp}{r}"] = f"={c_act}{r}-{c_cogs}{r}"
    ws[f"{c_gm_p}{r}"] = f"=IFERROR({c_gp}{r}/{c_act}{r}, 0)"
    ws[f"{c_opex_p}{r}"] = f"=IFERROR({c_opex}{r}/{c_act}{r}, 0)"
    ws[f"{c_oi}{r}"] = f"={c_gp}{r}-{c_opex}{r}"
    ws[f"{c_om_p}{r}"] = f"=IFERROR({c_oi}{r}/{c_act}{r}, 0)"

    if 3 <= r < last_row:
      ws[f"{c_mom_p}{r}"] = f"=IFERROR(({c_act}{r}-{c_act}{r-1})/{c_act}{r-1}, 0)"

    if r == last_row:
      for sum_col in [c_op1, c_op2, c_act, c_cogs, c_opex, c_gp, c_oi]:
        ws[f"{sum_col}{r}"] = f"=SUM({sum_col}2:{sum_col}{last_row-1})"

    for col_let in currency_cols:
      ws[f"{col_let}{r}"].number_format = "$#,##0.00"
      ws[f"{col_let}{r}"].border = thin_border
    for col_let in pct_cols:
      if ws[f"{col_let}{r}"].value is not None:
        ws[f"{col_let}{r}"].number_format = "0.00%"
      ws[f"{col_let}{r}"].border = thin_border
    ws[f"{col_map['Month']}{r}"].border = thin_border

  for cell in ws[last_row]:
    cell.font = Font(bold=True)
    cell.fill = input_fill

  ws.column_dimensions["A"].width = 14
  for col_idx in range(2, len(final_df.columns) + 1):
    ws.column_dimensions[get_column_letter(col_idx)].width = 18

  # --- TAB 2: L5 WHAT-IF SCENARIOS ---
  ws_scen = wb.create_sheet("L5 What-If Scenarios")
  ws_scen.freeze_panes = "B2"
  scen_headers = [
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
      "Margin Impact vs Base (bps)",
  ]
  ws_scen.append(scen_headers)
  for cell in ws_scen[1]:
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center", wrap_text=True)
  ws_scen.row_dimensions[1].height = 28

  scenarios_setup = [
      ("Base Case (FY Actuals)", 0.00, 0.00, 0.00),
      ("Downside: Volume -5%, OPEX +5%", -0.05, -0.05, 0.05),
      ("Upside: Volume +5%, OPEX Flat", 0.05, 0.05, 0.00),
      ("Cost Squeeze: Rev Flat, COGS +5%", 0.00, 0.05, 0.00),
      ("Efficiency Push: Rev Flat, OPEX -8%", 0.00, 0.00, -0.08),
  ]

  for idx, (name, rev_chg, cogs_chg, opex_chg) in enumerate(
      scenarios_setup, start=2
  ):
    ws_scen[f"A{idx}"] = name
    ws_scen[f"A{idx}"].border = thin_border
    ws_scen[f"B{idx}"] = rev_chg
    ws_scen[f"C{idx}"] = cogs_chg
    ws_scen[f"D{idx}"] = opex_chg

    ws_scen[f"E{idx}"] = f"='{SHEET_NAME}'!${c_act}${last_row}*(1+B{idx})"
    ws_scen[f"F{idx}"] = f"='{SHEET_NAME}'!${c_cogs}${last_row}*(1+C{idx})"
    ws_scen[f"G{idx}"] = f"='{SHEET_NAME}'!${c_opex}${last_row}*(1+D{idx})"
    ws_scen[f"H{idx}"] = f"=E{idx}-F{idx}-G{idx}"
    ws_scen[f"I{idx}"] = f"=H{idx}-$H$2"
    ws_scen[f"J{idx}"] = f"=IFERROR(H{idx}/E{idx}, 0)"
    ws_scen[f"K{idx}"] = f"=(J{idx}-$J$2)*10000"

    for col in ["B", "C", "D"]:
      ws_scen[f"{col}{idx}"].fill = input_fill
      ws_scen[f"{col}{idx}"].font = blue_input_font
      ws_scen[f"{col}{idx}"].number_format = "+0.0%;-0.0%;0.0%"
      ws_scen[f"{col}{idx}"].border = thin_border
    for col in ["E", "F", "G", "H"]:
      ws_scen[f"{col}{idx}"].number_format = "$#,##0.00"
      ws_scen[f"{col}{idx}"].border = thin_border
    ws_scen[f"I{idx}"].number_format = "+$#,##0.00;-$#,##0.00;$0.00"
    ws_scen[f"I{idx}"].border = thin_border
    ws_scen[f"J{idx}"].number_format = "0.00%"
    ws_scen[f"J{idx}"].border = thin_border
    ws_scen[f"K{idx}"].number_format = '+0" bps";-0" bps";0" bps"'
    ws_scen[f"K{idx}"].border = thin_border

  note_row = len(scenarios_setup) + 3
  ws_scen[f"A{note_row}"] = (
      "Note 1: Blue cells (Columns B–D) are live inputs—change any % in Excel"
      " to test new scenarios."
  )
  ws_scen[f"A{note_row}"].font = Font(italic=True, color="595959")
  ws_scen[f"A{note_row + 1}"] = (
      "Note 2: Volume scenarios assume 100% variable COGS scaling; adjust"
      " Column C manually for fixed-cost absorption."
  )
  ws_scen[f"A{note_row + 1}"].font = Font(italic=True, color="595959")

  col_widths = {
      "A": 38,
      "B": 16,
      "C": 16,
      "D": 16,
      "E": 19,
      "F": 19,
      "G": 19,
      "H": 20,
      "I": 21,
      "J": 19,
      "K": 22,
  }
  for col_letter, width in col_widths.items():
    ws_scen.column_dimensions[col_letter].width = width

  # --- TAB 3: EXECUTIVE SUMMARY ---
  ws_exec = wb.create_sheet("Executive Summary")
  ws_exec["A1"] = "WBR / MBR Executive Commentary (Auto-Generated)"
  ws_exec["A1"].font = header_font
  ws_exec["A1"].fill = header_fill
  for r_idx, line in enumerate(summary_lines, start=3):
    ws_exec[f"A{r_idx}"] = line
    ws_exec[f"A{r_idx}"].font = Font(size=11)
  ws_exec.column_dimensions["A"].width = 115

  # Reorder sheets: Executive Summary -> L5 What-If Scenarios -> P&L Variance
  wb._sheets = [
      wb["Executive Summary"],
      wb["L5 What-If Scenarios"],
      wb["P&L Variance"],
  ]

print(f"Done! All 3 tabs exported to '{OUTPUT_FILE}' in executive-first order.")
