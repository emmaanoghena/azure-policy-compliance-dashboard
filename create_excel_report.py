"""
create_excel_report.py
Generates the Azure_Policy_Compliance_Report.xlsx workbook from compliance data.
"""

import json
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import (Alignment, Border, Font, GradientFill,
                              PatternFill, Side)
from openpyxl.utils import get_column_letter

# ── Config ────────────────────────────────────────────────────────────────────

SUMMARY_JSON = "data/compliance_summary.json"
RAW_CSV = "data/azure_policy_compliance.csv"
OUTPUT = "output/Azure_Policy_Compliance_Report.xlsx"

with open(SUMMARY_JSON) as f:
    S = json.load(f)

df = pd.read_csv(RAW_CSV)

# ── Color Palette ─────────────────────────────────────────────────────────────

C = {
    "azure_dark": "001429",
    "azure_blue": "0078D4",
    "azure_light": "D0E8F8",
    "header_bg": "0D1E35",
    "header_fg": "E8F0FE",
    "subheader_bg": "1A3655",
    "subheader_fg": "C8DAEF",
    "section_bg": "E8F4FD",
    "compliant": "00B377",
    "compliant_bg": "D6F5EC",
    "warning": "E8941A",
    "warning_bg": "FFF0D4",
    "critical": "C83245",
    "critical_bg": "FAD7DC",
    "high": "E55A1C",
    "high_bg": "FDE8DF",
    "medium": "D4841A",
    "medium_bg": "FFF0D4",
    "low": "3A7FA8",
    "low_bg": "DCF0FA",
    "white": "FFFFFF",
    "light_gray": "F5F7FA",
    "border_color": "C5D3E0",
    "text_dark": "0D1E35",
    "text_mid": "3A5070",
    "kpi_bg": "F0F6FB",
}

def fill(hex_color):
    return PatternFill("solid", start_color=hex_color, fgColor=hex_color)

def font(bold=False, size=11, color="0D1E35", italic=False, name="Arial"):
    return Font(name=name, bold=bold, size=size, color=color, italic=italic)

def align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def border(style="thin", color="C5D3E0"):
    s = Side(border_style=style, color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def thin_border():
    return border("thin", C["border_color"])

def apply_header_row(ws, row, cols, bg=None, fg=None):
    bg = bg or C["header_bg"]
    fg = fg or C["header_fg"]
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill(bg)
        cell.font = font(bold=True, color=fg, size=10)
        cell.alignment = align("center")
        cell.border = thin_border()

def style_data_row(ws, row, cols, alt=False):
    bg = C["light_gray"] if alt else C["white"]
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill(bg)
        cell.font = font(size=10)
        cell.alignment = align("left", "center")
        cell.border = thin_border()

def sev_fill(severity):
    mapping = {
        "Critical": C["critical_bg"],
        "High": C["high_bg"],
        "Medium": C["medium_bg"],
        "Low": C["low_bg"],
    }
    return fill(mapping.get(severity, C["white"]))

def sev_font(severity):
    mapping = {
        "Critical": C["critical"],
        "High": C["high"],
        "Medium": C["medium"],
        "Low": C["low"],
    }
    return font(bold=True, size=10, color=mapping.get(severity, C["text_dark"]))

def rate_fill(rate):
    if rate >= 90: return fill(C["compliant_bg"])
    if rate >= 70: return fill(C["warning_bg"])
    return fill(C["critical_bg"])

def rate_font(rate):
    if rate >= 90: return font(bold=True, size=10, color=C["compliant"])
    if rate >= 70: return font(bold=True, size=10, color=C["warning"])
    return font(bold=True, size=10, color=C["critical"])

def set_col_widths(ws, widths):
    for col, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width

def section_title(ws, row, col, text, span=1):
    cell = ws.cell(row=row, column=col, value=text)
    cell.fill = fill(C["section_bg"])
    cell.font = font(bold=True, size=11, color=C["azure_blue"])
    cell.alignment = align("left", "center")
    cell.border = Border(bottom=Side(border_style="medium", color=C["azure_blue"]))
    if span > 1:
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + span - 1)

wb = Workbook()

# ─────────────────────────────────────────────────────────────────────────────
# TAB 1: Executive Summary
# ─────────────────────────────────────────────────────────────────────────────

ws1 = wb.active
ws1.title = "Executive Summary"
ws1.sheet_view.showGridLines = False

# Title block
ws1.row_dimensions[1].height = 50
ws1.merge_cells("A1:H1")
c = ws1["A1"]
c.value = "AZURE POLICY COMPLIANCE REPORT"
c.fill = fill(C["azure_dark"])
c.font = Font(name="Arial", bold=True, size=18, color=C["white"])
c.alignment = align("center", "center")

ws1.merge_cells("A2:H2")
c = ws1["A2"]
c.value = f"Executive Summary  ·  Generated: {S['generated_at'][:10]}  ·  5 Subscriptions  ·  4 Frameworks"
c.fill = fill(C["azure_blue"])
c.font = Font(name="Arial", size=11, color=C["white"])
c.alignment = align("center", "center")
ws1.row_dimensions[2].height = 22

ws1.row_dimensions[3].height = 12

# KPI Cards row
section_title(ws1, 4, 1, "KEY PERFORMANCE INDICATORS", span=8)
ws1.row_dimensions[4].height = 28

kpi_headers = ["Metric", "Value", "Status", "", "Metric", "Value", "Status", ""]
for i, h in enumerate(kpi_headers, 1):
    ws1.cell(row=5, column=i, value=h)
apply_header_row(ws1, 5, 8, C["subheader_bg"], C["subheader_fg"])

k = S["kpis"]
kpis_left = [
    ("Overall Compliance Rate", f"{k['overall_compliance_rate']:.1f}%", "rate", k["overall_compliance_rate"]),
    ("Total Policies Evaluated", f"{k['total_evaluated']:,}", "info", None),
    ("Compliant Findings", f"{k['total_compliant']:,}", "good", None),
    ("Non-Compliant Findings", f"{k['total_non_compliant']:,}", "bad", None),
]
kpis_right = [
    ("Exempt Findings", f"{k['total_exempt']:,}", "info", None),
    ("Overdue Remediations", f"{k['overdue_findings']:,}", "bad", None),
    ("Risk Score (Weighted)", f"{k['risk_score']:,}", "bad", None),
    ("Risk % of Maximum", f"{k['risk_pct']:.1f}%", "bad", None),
]

for i, (label, value, kind, rate) in enumerate(kpis_left):
    r = 6 + i
    ws1.row_dimensions[r].height = 22
    ws1.cell(row=r, column=1, value=label).fill = fill(C["kpi_bg"])
    ws1.cell(row=r, column=1).font = font(size=10)
    ws1.cell(row=r, column=1).border = thin_border()
    ws1.cell(row=r, column=1).alignment = align("left", "center")
    val_cell = ws1.cell(row=r, column=2, value=value)
    val_cell.font = font(bold=True, size=11)
    val_cell.alignment = align("center", "center")
    val_cell.border = thin_border()
    if kind == "rate" and rate is not None:
        val_cell.fill = rate_fill(rate)
        val_cell.font = rate_font(rate)
    elif kind == "good":
        val_cell.fill = fill(C["compliant_bg"])
        val_cell.font = font(bold=True, size=11, color=C["compliant"])
    elif kind == "bad":
        val_cell.fill = fill(C["critical_bg"])
        val_cell.font = font(bold=True, size=11, color=C["critical"])
    else:
        val_cell.fill = fill(C["kpi_bg"])

    ws1.cell(row=r, column=3).border = thin_border()
    ws1.cell(row=r, column=4).border = thin_border()

for i, (label, value, kind, rate) in enumerate(kpis_right):
    r = 6 + i
    ws1.cell(row=r, column=5, value=label).fill = fill(C["kpi_bg"])
    ws1.cell(row=r, column=5).font = font(size=10)
    ws1.cell(row=r, column=5).border = thin_border()
    ws1.cell(row=r, column=5).alignment = align("left", "center")
    val_cell = ws1.cell(row=r, column=6, value=value)
    val_cell.font = font(bold=True, size=11)
    val_cell.alignment = align("center", "center")
    val_cell.border = thin_border()
    if kind == "bad":
        val_cell.fill = fill(C["critical_bg"])
        val_cell.font = font(bold=True, size=11, color=C["critical"])
    elif kind == "good":
        val_cell.fill = fill(C["compliant_bg"])
        val_cell.font = font(bold=True, size=11, color=C["compliant"])
    else:
        val_cell.fill = fill(C["kpi_bg"])
    ws1.cell(row=r, column=7).border = thin_border()
    ws1.cell(row=r, column=8).border = thin_border()

ws1.row_dimensions[11].height = 12
section_title(ws1, 12, 1, "SEVERITY DISTRIBUTION — NON-COMPLIANT FINDINGS", span=8)
ws1.row_dimensions[12].height = 28

sev_headers = ["Severity", "Count", "% of Non-Compliant", "Risk Weight", "Weighted Score", "", "", ""]
for i, h in enumerate(sev_headers, 1):
    ws1.cell(row=13, column=i, value=h)
apply_header_row(ws1, 13, 8, C["subheader_bg"], C["subheader_fg"])

total_nc = k["total_non_compliant"]
sev_weights = {"Critical": 10, "High": 5, "Medium": 2, "Low": 1}
for i, sev in enumerate(["Critical", "High", "Medium", "Low"]):
    r = 14 + i
    count = S["severity_distribution"][sev]
    pct = count / total_nc * 100 if total_nc > 0 else 0
    weighted = count * sev_weights[sev]
    ws1.row_dimensions[r].height = 20
    for col in range(1, 9):
        ws1.cell(row=r, column=col).fill = fill(C["white"] if i % 2 == 0 else C["light_gray"])
        ws1.cell(row=r, column=col).border = thin_border()
    ws1.cell(row=r, column=1, value=sev).fill = sev_fill(sev)
    ws1.cell(row=r, column=1).font = sev_font(sev)
    ws1.cell(row=r, column=1).alignment = align("center", "center")
    ws1.cell(row=r, column=2, value=count).alignment = align("center", "center")
    ws1.cell(row=r, column=2).font = font(bold=True, size=10)
    ws1.cell(row=r, column=3, value=pct / 100).number_format = "0.0%"
    ws1.cell(row=r, column=3).alignment = align("center", "center")
    ws1.cell(row=r, column=4, value=sev_weights[sev]).alignment = align("center", "center")
    ws1.cell(row=r, column=5, value=weighted).alignment = align("center", "center")
    ws1.cell(row=r, column=5).font = font(bold=True, size=10)

set_col_widths(ws1, [32, 18, 22, 16, 18, 14, 14, 14])
ws1.freeze_panes = "A3"

# ─────────────────────────────────────────────────────────────────────────────
# TAB 2: By Subscription
# ─────────────────────────────────────────────────────────────────────────────

ws2 = wb.create_sheet("By Subscription")
ws2.sheet_view.showGridLines = False

ws2.merge_cells("A1:J1")
c = ws2["A1"]
c.value = "COMPLIANCE BY SUBSCRIPTION"
c.fill = fill(C["azure_dark"])
c.font = Font(name="Arial", bold=True, size=14, color=C["white"])
c.alignment = align("center", "center")
ws2.row_dimensions[1].height = 36

headers = ["Subscription", "Total", "Compliant", "Non-Compliant", "Exempt",
           "Rate %", "Status", "Critical NC", "High NC", "Med/Low NC"]
for i, h in enumerate(headers, 1):
    ws2.cell(row=2, column=i, value=h)
apply_header_row(ws2, 2, len(headers))
ws2.row_dimensions[2].height = 24

sorted_subs = sorted(S["by_subscription"], key=lambda x: x["compliance_rate"])
for ri, sub in enumerate(sorted_subs):
    r = 3 + ri
    ws2.row_dimensions[r].height = 22
    alt = ri % 2 == 1
    for col in range(1, len(headers) + 1):
        ws2.cell(row=r, column=col).fill = fill(C["light_gray"] if alt else C["white"])
        ws2.cell(row=r, column=col).font = font(size=10)
        ws2.cell(row=r, column=col).border = thin_border()
        ws2.cell(row=r, column=col).alignment = align("center", "center")

    ws2.cell(row=r, column=1, value=sub["subscription"]).alignment = align("left", "center")
    ws2.cell(row=r, column=2, value=sub["total"])
    ws2.cell(row=r, column=3, value=sub["compliant"]).fill = fill(C["compliant_bg"])
    ws2.cell(row=r, column=3).font = font(bold=True, size=10, color=C["compliant"])
    ws2.cell(row=r, column=4, value=sub["non_compliant"]).fill = fill(C["critical_bg"])
    ws2.cell(row=r, column=4).font = font(bold=True, size=10, color=C["critical"])
    ws2.cell(row=r, column=5, value=sub["exempt"])

    rate_cell = ws2.cell(row=r, column=6, value=sub["compliance_rate"] / 100)
    rate_cell.number_format = "0.0%"
    rate_cell.fill = rate_fill(sub["compliance_rate"])
    rate_cell.font = rate_font(sub["compliance_rate"])

    status = "✅ GOOD" if sub["compliance_rate"] >= 90 else ("⚠ REVIEW" if sub["compliance_rate"] >= 70 else "❌ AT RISK")
    status_cell = ws2.cell(row=r, column=7, value=status)
    if sub["compliance_rate"] >= 90:
        status_cell.fill = fill(C["compliant_bg"]); status_cell.font = font(bold=True, size=10, color=C["compliant"])
    elif sub["compliance_rate"] >= 70:
        status_cell.fill = fill(C["warning_bg"]); status_cell.font = font(bold=True, size=10, color=C["warning"])
    else:
        status_cell.fill = fill(C["critical_bg"]); status_cell.font = font(bold=True, size=10, color=C["critical"])

    sb = sub["severity_breakdown"]
    ws2.cell(row=r, column=8, value=sb.get("Critical", 0)).fill = fill(C["critical_bg"])
    ws2.cell(row=r, column=8).font = font(bold=True, size=10, color=C["critical"])
    ws2.cell(row=r, column=9, value=sb.get("High", 0)).fill = fill(C["high_bg"])
    ws2.cell(row=r, column=9).font = font(bold=True, size=10, color=C["high"])
    ws2.cell(row=r, column=10, value=sb.get("Medium", 0) + sb.get("Low", 0))

set_col_widths(ws2, [30, 10, 14, 16, 10, 12, 14, 13, 10, 13])
ws2.freeze_panes = "A3"

# ─────────────────────────────────────────────────────────────────────────────
# TAB 3: By Category
# ─────────────────────────────────────────────────────────────────────────────

ws3 = wb.create_sheet("By Category")
ws3.sheet_view.showGridLines = False

ws3.merge_cells("A1:I1")
c = ws3["A1"]
c.value = "COMPLIANCE BY POLICY CATEGORY"
c.fill = fill(C["azure_dark"])
c.font = Font(name="Arial", bold=True, size=14, color=C["white"])
c.alignment = align("center", "center")

headers3 = ["Category", "Total", "Compliant", "Non-Compliant", "Rate %",
            "Status", "Critical NC", "High NC", "Med/Low NC"]
for i, h in enumerate(headers3, 1):
    ws3.cell(row=2, column=i, value=h)
apply_header_row(ws3, 2, len(headers3))
ws3.row_dimensions[2].height = 24

for ri, cat in enumerate(S["by_category"]):
    r = 3 + ri
    ws3.row_dimensions[r].height = 22
    alt = ri % 2 == 1
    for col in range(1, len(headers3) + 1):
        ws3.cell(row=r, column=col).fill = fill(C["light_gray"] if alt else C["white"])
        ws3.cell(row=r, column=col).border = thin_border()
        ws3.cell(row=r, column=col).alignment = align("center", "center")
        ws3.cell(row=r, column=col).font = font(size=10)

    ws3.cell(row=r, column=1, value=cat["category"]).alignment = align("left", "center")
    ws3.cell(row=r, column=2, value=cat["total"])
    ws3.cell(row=r, column=3, value=cat["compliant"])
    ws3.cell(row=r, column=4, value=cat["non_compliant"])
    rate_cell = ws3.cell(row=r, column=5, value=cat["compliance_rate"] / 100)
    rate_cell.number_format = "0.0%"
    rate_cell.fill = rate_fill(cat["compliance_rate"])
    rate_cell.font = rate_font(cat["compliance_rate"])
    status = "✅ GOOD" if cat["compliance_rate"] >= 90 else ("⚠ REVIEW" if cat["compliance_rate"] >= 70 else "❌ AT RISK")
    ws3.cell(row=r, column=6, value=status)
    sb = cat["severity_breakdown"]
    ws3.cell(row=r, column=7, value=sb.get("Critical", 0))
    ws3.cell(row=r, column=8, value=sb.get("High", 0))
    ws3.cell(row=r, column=9, value=sb.get("Medium", 0) + sb.get("Low", 0))

set_col_widths(ws3, [22, 10, 14, 16, 12, 14, 13, 10, 13])
ws3.freeze_panes = "A3"

# ─────────────────────────────────────────────────────────────────────────────
# TAB 4: By Framework
# ─────────────────────────────────────────────────────────────────────────────

ws4 = wb.create_sheet("By Framework")
ws4.sheet_view.showGridLines = False

ws4.merge_cells("A1:G1")
c = ws4["A1"]
c.value = "COMPLIANCE BY REGULATORY FRAMEWORK"
c.fill = fill(C["azure_dark"])
c.font = Font(name="Arial", bold=True, size=14, color=C["white"])
c.alignment = align("center", "center")
ws4.row_dimensions[1].height = 36

headers4 = ["Framework", "Total", "Compliant", "Non-Compliant", "Rate %", "Status", "Gap to 90%"]
for i, h in enumerate(headers4, 1):
    ws4.cell(row=2, column=i, value=h)
apply_header_row(ws4, 2, len(headers4))
ws4.row_dimensions[2].height = 24

for ri, fw in enumerate(S["by_framework"]):
    r = 3 + ri
    ws4.row_dimensions[r].height = 22
    alt = ri % 2 == 1
    for col in range(1, len(headers4) + 1):
        ws4.cell(row=r, column=col).fill = fill(C["light_gray"] if alt else C["white"])
        ws4.cell(row=r, column=col).border = thin_border()
        ws4.cell(row=r, column=col).alignment = align("center", "center")
        ws4.cell(row=r, column=col).font = font(size=10)
    ws4.cell(row=r, column=1, value=fw["framework"]).alignment = align("left", "center")
    ws4.cell(row=r, column=2, value=fw["total"])
    ws4.cell(row=r, column=3, value=fw["compliant"])
    ws4.cell(row=r, column=4, value=fw["non_compliant"])
    rate_cell = ws4.cell(row=r, column=5, value=fw["compliance_rate"] / 100)
    rate_cell.number_format = "0.0%"
    rate_cell.fill = rate_fill(fw["compliance_rate"])
    rate_cell.font = rate_font(fw["compliance_rate"])
    status = "✅ GOOD" if fw["compliance_rate"] >= 90 else ("⚠ REVIEW" if fw["compliance_rate"] >= 70 else "❌ AT RISK")
    ws4.cell(row=r, column=6, value=status)
    gap = max(0, 90 - fw["compliance_rate"]) / 100
    gap_cell = ws4.cell(row=r, column=7, value=gap)
    gap_cell.number_format = "0.0%"
    if gap > 0:
        gap_cell.fill = fill(C["warning_bg"])
        gap_cell.font = font(bold=True, size=10, color=C["warning"])

# Framework × Subscription matrix
ws4.row_dimensions[8].height = 12
section_title(ws4, 9, 1, "FRAMEWORK × SUBSCRIPTION COMPLIANCE MATRIX", span=7)
ws4.row_dimensions[9].height = 28

sub_names = [s["subscription"] for s in S["by_subscription"]]
fw_names = [f["framework"] for f in S["by_framework"]]

ws4.cell(row=10, column=1, value="Framework")
apply_header_row(ws4, 10, len(sub_names) + 1, C["subheader_bg"], C["subheader_fg"])
for i, sub in enumerate(sub_names):
    ws4.cell(row=10, column=2 + i, value=sub.split(" - ")[-1])
    ws4.column_dimensions[get_column_letter(2 + i)].width = 16

for ri, fw in enumerate(fw_names):
    r = 11 + ri
    ws4.row_dimensions[r].height = 20
    ws4.cell(row=r, column=1, value=fw).fill = fill(C["kpi_bg"])
    ws4.cell(row=r, column=1).font = font(size=10, bold=True)
    ws4.cell(row=r, column=1).border = thin_border()
    ws4.cell(row=r, column=1).alignment = align("left", "center")
    for si, sub in enumerate(sub_names):
        rate = S["framework_subscription_matrix"].get(fw, {}).get(sub, 0)
        rate_c = ws4.cell(row=r, column=2 + si, value=rate / 100)
        rate_c.number_format = "0.0%"
        rate_c.fill = rate_fill(rate)
        rate_c.font = rate_font(rate)
        rate_c.alignment = align("center", "center")
        rate_c.border = thin_border()

set_col_widths(ws4, [35, 16, 14, 16, 12, 14, 14])
ws4.freeze_panes = "A3"

# ─────────────────────────────────────────────────────────────────────────────
# TAB 5: Non-Compliant Details

# ─────────────────────────────────────────────────────────────────────────────

ws5 = wb.create_sheet("Non-Compliant Details")
ws5.sheet_view.showGridLines = False

ws5.merge_cells("A1:J1")
c = ws5["A1"]
c.value = "NON-COMPLIANT FINDINGS — FULL DETAILS"

c.fill = fill(C["azure_dark"])

c.font = Font(name="Arial", bold=True, size=14, color=C["white"])

c.alignment = align("center", "center")
ws5.row_dimensions[1].height = 36


nc_df = df[df["compliance_state"] == "NonCompliant"].copy()
headers5 = ["Subscription", "Framework", "Category", "Policy", "Severity",
            "Resource Type", "Assigned Owner", "Last Evaluated", "Remediation Due", "Days Overdue"]
for i, h in enumerate(headers5, 1):
    ws5.cell(row=2, column=i, value=h)
apply_header_row(ws5, 2, len(headers5))
ws5.row_dimensions[2].height = 24
ws5.freeze_panes = "A3"
ws5.auto_filter.ref = f"A2:J2"

today = datetime(2026, 5, 31)
for ri, (_, row) in enumerate(nc_df.iterrows()):
    r = 3 + ri
    alt = ri % 2 == 1
    for col in range(1, len(headers5) + 1):
        ws5.cell(row=r, column=col).fill = fill(C["light_gray"] if alt else C["white"])

        ws5.cell(row=r, column=col).border = thin_border()
        ws5.cell(row=r, column=col).font = font(size=9)
        ws5.cell(row=r, column=col).alignment = align("left", "center", wrap=False)


    ws5.cell(row=r, column=1, value=row["subscription_name"])
    ws5.cell(row=r, column=2, value=row["policy_initiative"])
    ws5.cell(row=r, column=3, value=row["category"])
    ws5.cell(row=r, column=4, value=row["policy_definition"])
    sev_c = ws5.cell(row=r, column=5, value=row["severity"])
    sev_c.fill = sev_fill(row["severity"])
    sev_c.font = sev_font(row["severity"])
    sev_c.alignment = align("center", "center")
    ws5.cell(row=r, column=6, value=row["resource_type"].split("/")[-1])
    ws5.cell(row=r, column=7, value=row["assigned_owner"])
    ws5.cell(row=r, column=8, value=str(row["last_evaluated"])[:10])
    ws5.cell(row=r, column=9, value=str(row["remediation_due"]) if pd.notna(row.get("remediation_due")) else "")
    # days overdue

    try:

        due = datetime.strptime(str(row["remediation_due"])[:10], "%Y-%m-%d") if pd.notna(row.get("remediation_due")) else None
        days_od = max(0, (today - due).days) if due and due < today else 0

    except Exception:
        days_od = 0
    od_c = ws5.cell(row=r, column=10, value=days_od if days_od > 0 else "")
    if days_od > 0:
        od_c.fill = fill(C["critical_bg"])
        od_c.font = font(bold=True, size=9, color=C["critical"])
        od_c.alignment = align("center", "center")

set_col_widths(ws5, [28, 26, 18, 42, 12, 28, 22, 16, 16, 14])

# ─────────────────────────────────────────────────────────────────────────────
# TAB 6: Remediation Tracker
# ─────────────────────────────────────────────────────────────────────────────

ws6 = wb.create_sheet("Remediation Tracker")
ws6.sheet_view.showGridLines = False

ws6.merge_cells("A1:H1")
c = ws6["A1"]
c.value = "REMEDIATION TRACKER — TOP NON-COMPLIANT POLICIES"
c.fill = fill(C["azure_dark"])
c.font = Font(name="Arial", bold=True, size=14, color=C["white"])
c.alignment = align("center", "center")
ws6.row_dimensions[1].height = 36

headers6 = ["Policy", "Severity", "Category", "Framework", "Affected Resources",
            "Assigned Owner", "Remediation Due", "Days Overdue"]
for i, h in enumerate(headers6, 1):
    ws6.cell(row=2, column=i, value=h)
apply_header_row(ws6, 2, len(headers6))
ws6.row_dimensions[2].height = 24
ws6.freeze_panes = "A3"

for ri, p in enumerate(S["top_non_compliant_policies"]):
    r = 3 + ri
    ws6.row_dimensions[r].height = 22
    alt = ri % 2 == 1
    for col in range(1, len(headers6) + 1):
        ws6.cell(row=r, column=col).fill = fill(C["light_gray"] if alt else C["white"])
        ws6.cell(row=r, column=col).border = thin_border()
        ws6.cell(row=r, column=col).font = font(size=10)
        ws6.cell(row=r, column=col).alignment = align("center", "center")

    ws6.cell(row=r, column=1, value=p["policy"]).alignment = align("left", "center")
    sev_c = ws6.cell(row=r, column=2, value=p["severity"])
    sev_c.fill = sev_fill(p["severity"])
    sev_c.font = sev_font(p["severity"])
    ws6.cell(row=r, column=3, value=p["category"])
    ws6.cell(row=r, column=4, value=p["framework"].replace(" v2.0","").replace(" v3","").replace(":2022",""))
    ws6.cell(row=r, column=5, value=p["affected_resources"]).font = font(bold=True, size=10, color=C["azure_blue"])
    ws6.cell(row=r, column=6, value=p["assigned_owner"])
    ws6.cell(row=r, column=7, value=p["remediation_due"] or "")
    od = p["days_overdue"]
    od_c = ws6.cell(row=r, column=8, value=f"+{od}d" if od > 0 else "On Track")
    if od > 0:
        od_c.fill = fill(C["critical_bg"])
        od_c.font = font(bold=True, size=10, color=C["critical"])
    else:
        od_c.fill = fill(C["compliant_bg"])
        od_c.font = font(bold=True, size=10, color=C["compliant"])

# Aging analysis section
ws6.row_dimensions[14].height = 12
section_title(ws6, 15, 1, "REMEDIATION AGING ANALYSIS", span=8)
ws6.row_dimensions[15].height = 28

aging_headers = ["Aging Bucket", "Count", "% of Non-Compliant", "Risk Level"]
for i, h in enumerate(aging_headers, 1):
    ws6.cell(row=16, column=i, value=h)
apply_header_row(ws6, 16, 4, C["subheader_bg"], C["subheader_fg"])

ag = S["remediation_aging"]
total_nc_count = ag["on_track"] + ag["1_7_days"] + ag["8_30_days"] + ag["31_plus_days"]
aging_rows = [
    ("On Track (Not Overdue)", ag["on_track"], C["compliant_bg"], C["compliant"], "Low"),
    ("1–7 Days Overdue", ag["1_7_days"], C["warning_bg"], C["warning"], "Medium"),
    ("8–30 Days Overdue", ag["8_30_days"], C["high_bg"], C["high"], "High"),
    ("31+ Days Overdue", ag["31_plus_days"], C["critical_bg"], C["critical"], "Critical"),
]
for ri, (label, count, bg, fg, risk) in enumerate(aging_rows):
    r = 17 + ri
    ws6.row_dimensions[r].height = 20
    ws6.cell(row=r, column=1, value=label).fill = fill(bg)
    ws6.cell(row=r, column=1).font = font(bold=True, size=10, color=fg)
    ws6.cell(row=r, column=1).border = thin_border()
    ws6.cell(row=r, column=1).alignment = align("left", "center")
    ws6.cell(row=r, column=2, value=count).font = font(bold=True, size=10)
    ws6.cell(row=r, column=2).border = thin_border()
    ws6.cell(row=r, column=2).alignment = align("center", "center")
    pct_c = ws6.cell(row=r, column=3, value=count / total_nc_count if total_nc_count > 0 else 0)
    pct_c.number_format = "0.0%"
    pct_c.border = thin_border()
    pct_c.alignment = align("center", "center")
    risk_c = ws6.cell(row=r, column=4, value=risk)
    risk_c.fill = fill(bg)
    risk_c.font = font(bold=True, size=10, color=fg)
    risk_c.border = thin_border()
    risk_c.alignment = align("center", "center")

set_col_widths(ws6, [42, 12, 18, 24, 18, 22, 16, 14])

# ─────────────────────────────────────────────────────────────────────────────
# TAB 7: Raw Data
# ─────────────────────────────────────────────────────────────────────────────

ws7 = wb.create_sheet("Raw Data")
ws7.sheet_view.showGridLines = False

ws7.merge_cells("A1:L1")
c = ws7["A1"]
c.value = f"RAW COMPLIANCE DATA  ·  {len(df):,} Records  ·  Generated {datetime.now().strftime('%Y-%m-%d')}"
c.fill = fill(C["azure_dark"])
c.font = Font(name="Arial", bold=True, size=12, color=C["white"])
c.alignment = align("center", "center")
ws7.row_dimensions[1].height = 30

raw_cols = ["subscription_name", "policy_initiative", "policy_definition", "category",
            "compliance_state", "severity", "resource_type", "assigned_owner",
            "last_evaluated", "remediation_due"]

display_headers = ["Subscription", "Framework", "Policy Definition", "Category",
                   "Compliance State", "Severity", "Resource Type", "Owner",
                   "Last Evaluated", "Remediation Due"]

for i, h in enumerate(display_headers, 1):
    ws7.cell(row=2, column=i, value=h)
apply_header_row(ws7, 2, len(display_headers))
ws7.row_dimensions[2].height = 22
ws7.freeze_panes = "A3"
ws7.auto_filter.ref = f"A2:{get_column_letter(len(display_headers))}2"

CHUNK = 2000
for ri in range(min(CHUNK, len(df))):
    r = 3 + ri
    row = df.iloc[ri]
    alt = ri % 2 == 1
    for col in range(1, len(display_headers) + 1):
        cell = ws7.cell(row=r, column=col)
        cell.fill = fill(C["light_gray"] if alt else C["white"])
        cell.font = font(size=9)
        cell.border = thin_border()
        cell.alignment = align("left", "center")

    for ci, col_name in enumerate(raw_cols):
        val = row[col_name] if pd.notna(row[col_name]) else ""
        c = ws7.cell(row=r, column=ci + 1, value=str(val)[:80] if val else "")
        if col_name == "compliance_state":
            if val == "Compliant":
                c.fill = fill(C["compliant_bg"]); c.font = font(size=9, color=C["compliant"], bold=True)
            elif val == "NonCompliant":
                c.fill = fill(C["critical_bg"]); c.font = font(size=9, color=C["critical"], bold=True)
        if col_name == "severity":
            c.fill = sev_fill(str(val))
            c.font = Font(name="Arial", size=9, bold=True,
                          color={"Critical": C["critical"], "High": C["high"],
                                 "Medium": C["medium"], "Low": C["low"]}.get(str(val), C["text_dark"]))

set_col_widths(ws7, [26, 24, 40, 18, 16, 12, 28, 22, 16, 14])

# ─────────────────────────────────────────────────────────────────────────────
# Save
# ─────────────────────────────────────────────────────────────────────────────

wb.save(OUTPUT)
print(f"Workbook saved → {OUTPUT}")
print(f"  Tabs: {[ws.title for ws in wb.worksheets]}")
print(f"  Raw Data rows: {min(CHUNK, len(df)):,} (of {len(df):,} total)")
