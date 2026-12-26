"""
Automated Multi-Invoice Text/PDF -> Clean Formula-Driven Excel Pipeline
Author: Amar Zenad (AI Workflow & Business Data Automation)
Usage: python 03_python_invoice_pdf_to_excel_pipeline.py
"""
import os
import re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

SAMPLE_RAW_INVOICES = [
    "INV-2026-101 | 2026-12-01 | شركة الأفق للتوريدات | Riyadh | Paid | Subtotal: 4200.00 | VAT: 630.00 | Total: 4830.00",
    "INV-2026-102 | 2026-12-03 | مؤسسة النخبة التقنية | Jeddah | Paid | Subtotal: 7850.00 | VAT: 1177.50 | Total: 9027.50",
    "INV-2026-102 | 2026-12-03 | مؤسسة النخبة التقنية | Jeddah | Paid | Subtotal: 7850.00 | VAT: 1177.50 | Total: 9027.50",  # intentional duplicate
    "INV-2026-103 | 2026-12-05 | Al-Riyadh Logistics LLC | Riyadh | Pending | Subtotal: 3100.00 | VAT: 465.00 | Total: 3565.00",
    "INV-2026-104 | 2026-12-07 | متجر ريف للقهوة المختصة | Dammam | Paid | Subtotal: 5400.00 | VAT: 810.00 | Total: 6210.00",
    "INV-2026-105 | 2026-12-10 | عيادة سما التجميلية | Amman | Overdue | Subtotal: 2600.00 | VAT: 390.00 | Total: 2990.00",
    "INV-2026-106 | 2026-12-12 | شركة البنيان العقارية | Riyadh | Paid | Subtotal: 12500.00 | VAT: 1875.00 | Total: 14375.00",
    "INV-2026-107 | 2026-12-15 | Gulf Smart Retail | Dubai | Pending | Subtotal: 6400.00 | VAT: 900.00 | Total: 7300.00",  # intentional VAT mismatch flag
]

PATTERN = re.compile(
    r"^(?P<inv>INV-[\d-]+)\s*\|\s*(?P<date>\d{4}-\d{2}-\d{2})\s*\|\s*"
    r"(?P<vendor>[^|]+)\|\s*(?P<city>[^|]+)\|\s*(?P<status>[^|]+)\|\s*"
    r"Subtotal:\s*(?P<sub>[\d.]+)\s*\|\s*VAT:\s*(?P<vat>[\d.]+)\s*\|\s*Total:\s*(?P<tot>[\d.]+)$"
)


def parse_and_deduplicate(lines):
    seen = set()
    records = []
    dupes = 0
    for line in lines:
        parts = [p.strip() for p in line.split("|")]
        if len(parts) != 8:
            continue
        inv_id = parts[0]
        if inv_id in seen:
            dupes += 1
            continue
        seen.add(inv_id)
        sub = float(parts[5].split(":")[1].strip())
        vat = float(parts[6].split(":")[1].strip())
        tot = float(parts[7].split(":")[1].strip())
        records.append({
            "inv_id": inv_id,
            "date": parts[1],
            "vendor": parts[2],
            "city": parts[3],
            "status": parts[4],
            "subtotal": sub,
            "reported_vat": vat,
            "reported_total": tot,
        })
    return records, dupes


def export_excel(records, dupes, out_path):
    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "Executive_Summary"
    ws_sum.views.sheetView[0].showGridLines = True

    ws_reg = wb.create_sheet("Clean_Invoices_Register")

    navy = PatternFill("solid", fgColor="0F172A")
    teal = PatternFill("solid", fgColor="0D9488")
    soft = PatternFill("solid", fgColor="F1F5F9")
    ok_fill = PatternFill("solid", fgColor="DCFCE7")
    warn_fill = PatternFill("solid", fgColor="FEF3C7")
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Register sheet headers
    headers = [
        "Invoice ID", "Date", "Vendor / Client", "City", "Status",
        "Subtotal", "Reported VAT", "Expected 15% VAT", "Verified Total", "Audit Check"
    ]
    ws_reg.append(headers)
    for col_idx in range(1, len(headers) + 1):
        c = ws_reg.cell(row=1, column=col_idx)
        c.fill = navy
        c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    ws_reg.row_dimensions[1].height = 28

    for idx, r in enumerate(records, start=2):
        ws_reg.cell(idx, 1, r["inv_id"])
        ws_reg.cell(idx, 2, r["date"])
        ws_reg.cell(idx, 3, r["vendor"])
        ws_reg.cell(idx, 4, r["city"])
        ws_reg.cell(idx, 5, r["status"])
        ws_reg.cell(idx, 6, r["subtotal"]).number_format = "#,##0.00"
        ws_reg.cell(idx, 7, r["reported_vat"]).number_format = "#,##0.00"
        ws_reg.cell(idx, 8, f"=ROUND(F{idx}*0.15,2)").number_format = "#,##0.00"
        ws_reg.cell(idx, 9, f"=F{idx}+G{idx}").number_format = "#,##0.00"
        ws_reg.cell(idx, 10, f'=IF(ABS(G{idx}-H{idx})<0.01,"OK","VAT_MISMATCH")')
        for col_idx in range(1, 11):
            cell = ws_reg.cell(idx, col_idx)
            cell.font = Font(name="Calibri", size=10.5, color="0F172A")
            cell.border = border
            if col_idx in (1, 2, 4, 5, 10):
                cell.alignment = Alignment(horizontal="center", vertical="center")
        is_mismatch = abs(r["reported_vat"] - round(r["subtotal"] * 0.15, 2)) >= 0.01
        ws_reg.cell(idx, 10).fill = warn_fill if is_mismatch else ok_fill

    last_row = len(records) + 1
    tot_row = last_row + 1
    ws_reg.cell(tot_row, 5, "TOTAL").font = Font(name="Calibri", size=11, bold=True)
    for col_idx, col_ltr in ((6, "F"), (7, "G"), (8, "H"), (9, "I")):
        c = ws_reg.cell(tot_row, col_idx, f"=SUM({col_ltr}2:{col_ltr}{last_row})")
        c.font = Font(name="Calibri", size=11, bold=True)
        c.number_format = "#,##0.00"
        c.fill = soft
        c.border = border

    widths = [16, 13, 28, 13, 12, 14, 14, 16, 15, 16]
    for i, w in enumerate(widths, start=1):
        ws_reg.column_dimensions[get_column_letter(i)].width = w

    # Executive Summary sheet
    ws_sum.merge_cells("A1:D1")
    ws_sum["A1"] = "Automated Invoice Extraction & Audit Dashboard"
    ws_sum["A1"].fill = navy
    ws_sum["A1"].font = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    ws_sum["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.row_dimensions[1].height = 34

    kpis = [
        ("Unique Invoices Processed", f"=COUNTA(Clean_Invoices_Register!A2:A{last_row})", "#,##0"),
        ("Duplicate Invoices Removed", dupes, "#,##0"),
        ("Total Revenue (Verified)", f"=SUM(Clean_Invoices_Register!I2:I{last_row})", "#,##0.00"),
        ("Paid Revenue", f'=SUMIF(Clean_Invoices_Register!E2:E{last_row},"Paid",Clean_Invoices_Register!I2:I{last_row})', "#,##0.00"),
        ("Pending / Overdue Balance", f'=SUM(Clean_Invoices_Register!I2:I{last_row})-SUMIF(Clean_Invoices_Register!E2:E{last_row},"Paid",Clean_Invoices_Register!I2:I{last_row})', "#,##0.00"),
        ("VAT Audit Flags Found", f'=COUNTIF(Clean_Invoices_Register!J2:J{last_row},"VAT_MISMATCH")', "#,##0"),
    ]
    ws_sum["A3"] = "KPI Metric"
    ws_sum["B3"] = "Live Value"
    for col in ("A", "B"):
        ws_sum[f"{col}3"].fill = teal
        ws_sum[f"{col}3"].font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        ws_sum[f"{col}3"].alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.row_dimensions[3].height = 24

    for r_i, (label, formula, num_fmt) in enumerate(kpis, start=4):
        ws_sum[f"A{r_i}"] = label
        ws_sum[f"B{r_i}"] = formula
        ws_sum[f"A{r_i}"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
        ws_sum[f"B{r_i}"].font = Font(name="Calibri", size=11, bold=True, color="0D9488")
        ws_sum[f"B{r_i}"].number_format = num_fmt
        ws_sum[f"B{r_i}"].alignment = Alignment(horizontal="right")
        ws_sum[f"A{r_i}"].border = border
        ws_sum[f"B{r_i}"].border = border
        ws_sum.row_dimensions[r_i].height = 22

    ws_sum.column_dimensions["A"].width = 32
    ws_sum.column_dimensions["B"].width = 20
    wb.save(out_path)


if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.abspath(__file__))
    recs, dup_cnt = parse_and_deduplicate(SAMPLE_RAW_INVOICES)
    out = os.path.join(base_dir, "03_demo_extracted_invoices.xlsx")
    export_excel(recs, dup_cnt, out)
    print(f"PIPELINE_OK: {len(recs)} unique invoices, {dup_cnt} duplicates removed -> {out}")
