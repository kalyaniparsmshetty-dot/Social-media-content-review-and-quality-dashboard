"""
build_dashboard.py
--------------------
Builds Social_Media_Content_Review_Dashboard.xlsx from review_log_enriched.csv.

Sheets:
  1. Raw Data       - full review log
  2. Daily Summary  - SUMIFS/COUNTIFS formulas rolled up by date
  3. Reviewer Perf  - SUMIFS/COUNTIFS formulas rolled up by reviewer
  4. Dashboard      - KPI cards + charts referencing the summary sheets
"""

import csv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList

FONT_NAME = "Arial"
NAVY = "1F3864"
LIGHT_BLUE = "DCE6F1"
WHITE_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=11)
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
TITLE_FONT = Font(name=FONT_NAME, bold=True, size=16, color=NAVY)
KPI_LABEL_FONT = Font(name=FONT_NAME, size=10, color="555555")
KPI_VALUE_FONT = Font(name=FONT_NAME, bold=True, size=20, color=NAVY)
THIN = Side(style="thin", color="B7C6DA")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

INPUT_CSV = "review_log_enriched.csv"
OUTPUT_XLSX = "Social_Media_Content_Review_Dashboard.xlsx"


def load_rows():
    with open(INPUT_CSV, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def style_header_row(ws, row_idx, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.font = WHITE_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER


def autofit(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def build_raw_data(wb, rows):
    ws = wb.active
    ws.title = "Raw Data"
    headers = list(rows[0].keys())
    ws.append(headers)
    style_header_row(ws, 1, len(headers))

    numeric_fields = {"confidence": float, "handling_time_seconds": int}

    for row in rows:
        out_row = []
        for h in headers:
            val = row[h]
            if h in numeric_fields:
                try:
                    val = numeric_fields[h](val)
                except (ValueError, TypeError):
                    pass
            out_row.append(val)
        ws.append(out_row)
    for r in range(2, len(rows) + 2):
        for c in range(1, len(headers) + 1):
            ws.cell(row=r, column=c).border = BORDER
            ws.cell(row=r, column=c).font = Font(name=FONT_NAME, size=9)
    ws.freeze_panes = "A2"
    autofit(ws, [10, 14, 10, 40, 16, 14, 10, 10, 40, 12, 14, 19, 12, 18, 10, 10, 19, 12])
    return headers


def build_daily_summary(wb, rows):
    ws = wb.create_sheet("Daily Summary")
    dates = sorted(set(r["review_date"] for r in rows))

    headers = ["Date", "Total Reviewed", "Allowed", "Restricted", "Escalated",
               "Escalation Rate %", "Avg Handling Time (sec)", "QA Checked", "QA Accuracy %"]
    ws.append(headers)
    style_header_row(ws, 1, len(headers))

    raw_n = None  # filled after Raw Data built; use fixed last row via formula range
    last_row = None

    for i, d in enumerate(dates, start=2):
        rd_range = f"'Raw Data'!$R$2:$R$100000"   # review_date column (R)
        decision_range = f"'Raw Data'!$H$2:$H$100000"  # decision column (H)
        time_range = f"'Raw Data'!$N$2:$N$100000"  # handling_time_seconds (N)
        qa_rev_range = f"'Raw Data'!$O$2:$O$100000"  # qa_reviewed (O)
        qa_agree_range = f"'Raw Data'!$P$2:$P$100000"  # qa_agrees (P)

        ws.cell(row=i, column=1, value=d)
        ws.cell(row=i, column=2, value=f'=COUNTIF({rd_range},A{i})')
        ws.cell(row=i, column=3, value=f'=COUNTIFS({rd_range},A{i},{decision_range},"Allow")')
        ws.cell(row=i, column=4, value=f'=COUNTIFS({rd_range},A{i},{decision_range},"Restrict")')
        ws.cell(row=i, column=5, value=f'=COUNTIFS({rd_range},A{i},{decision_range},"Escalate")')
        ws.cell(row=i, column=6, value=f'=IF(B{i}=0,0,E{i}/B{i})')
        ws.cell(row=i, column=7, value=f'=IFERROR(AVERAGEIF({rd_range},A{i},{time_range}),0)')
        ws.cell(row=i, column=8, value=f'=COUNTIFS({rd_range},A{i},{qa_rev_range},"Yes")')
        ws.cell(row=i, column=9, value=(
            f'=IFERROR(COUNTIFS({rd_range},A{i},{qa_agree_range},"Yes")'
            f'/COUNTIFS({rd_range},A{i},{qa_rev_range},"Yes"),0)'
        ))
        last_row = i

    for r in range(2, last_row + 1):
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER
            cell.font = Font(name=FONT_NAME, size=10)
            if c == 6 or c == 9:
                cell.number_format = "0.0%"
            if c == 7:
                cell.number_format = "0.0"

    autofit(ws, [12, 14, 10, 12, 12, 16, 20, 12, 14])
    ws.freeze_panes = "A2"
    return last_row


def build_reviewer_perf(wb, rows):
    ws = wb.create_sheet("Reviewer Perf")
    reviewers = sorted(set(r["reviewer"] for r in rows))

    headers = ["Reviewer", "Total Reviewed", "Escalated", "Escalation Rate %",
               "Avg Handling Time (sec)", "QA Checked", "QA Accuracy %"]
    ws.append(headers)
    style_header_row(ws, 1, len(headers))

    rev_range = "'Raw Data'!$M$2:$M$100000"       # reviewer column (M)
    decision_range = "'Raw Data'!$H$2:$H$100000"  # decision (H)
    time_range = "'Raw Data'!$N$2:$N$100000"      # handling_time_seconds (N)
    qa_rev_range = "'Raw Data'!$O$2:$O$100000"    # qa_reviewed (O)
    qa_agree_range = "'Raw Data'!$P$2:$P$100000"  # qa_agrees (P)

    last_row = None
    for i, rv in enumerate(reviewers, start=2):
        ws.cell(row=i, column=1, value=rv)
        ws.cell(row=i, column=2, value=f'=COUNTIF({rev_range},A{i})')
        ws.cell(row=i, column=3, value=f'=COUNTIFS({rev_range},A{i},{decision_range},"Escalate")')
        ws.cell(row=i, column=4, value=f'=IF(B{i}=0,0,C{i}/B{i})')
        ws.cell(row=i, column=5, value=f'=IFERROR(AVERAGEIF({rev_range},A{i},{time_range}),0)')
        ws.cell(row=i, column=6, value=f'=COUNTIFS({rev_range},A{i},{qa_rev_range},"Yes")')
        ws.cell(row=i, column=7, value=(
            f'=IFERROR(COUNTIFS({rev_range},A{i},{qa_agree_range},"Yes")'
            f'/COUNTIFS({rev_range},A{i},{qa_rev_range},"Yes"),0)'
        ))
        last_row = i

    for r in range(2, last_row + 1):
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER
            cell.font = Font(name=FONT_NAME, size=10)
            if c in (4, 7):
                cell.number_format = "0.0%"
            if c == 5:
                cell.number_format = "0.0"

    autofit(ws, [16, 14, 10, 16, 20, 12, 14])
    ws.freeze_panes = "A2"
    return last_row


def build_dashboard(wb, daily_last_row, reviewer_last_row, total_rows):
    ws = wb.create_sheet("Dashboard", 0)
    ws.sheet_view.showGridLines = False

    ws.merge_cells("B2:H2")
    ws["B2"] = "Social Media Content Review & Quality Dashboard"
    ws["B2"].font = TITLE_FONT

    ws.merge_cells("B3:H3")
    ws["B3"] = "Practice project — synthetic review-queue data, refreshed via formulas from Raw Data"
    ws["B3"].font = Font(name=FONT_NAME, italic=True, size=10, color="666666")

    # --- KPI cards ---
    kpis = [
        ("Total Reviewed", f"=SUM('Daily Summary'!B2:B{daily_last_row})", "0"),
        ("Overall Escalation Rate", f"=SUM('Daily Summary'!E2:E{daily_last_row})/SUM('Daily Summary'!B2:B{daily_last_row})", "0.0%"),
        ("Avg Handling Time (sec)", f"=AVERAGE('Raw Data'!N2:N{total_rows+1})", "0.0"),
        ("QA Accuracy", f"=SUMPRODUCT(('Raw Data'!P2:P{total_rows+1}=\"Yes\")*1)/SUMPRODUCT(('Raw Data'!O2:O{total_rows+1}=\"Yes\")*1)", "0.0%"),
    ]
    start_col = 2
    for i, (label, formula, fmt) in enumerate(kpis):
        col = start_col + i * 2
        col_letter = get_column_letter(col)
        end_letter = get_column_letter(col + 1)
        ws.merge_cells(f"{col_letter}5:{end_letter}5")
        ws.merge_cells(f"{col_letter}6:{end_letter}7")
        label_cell = ws[f"{col_letter}5"]
        label_cell.value = label
        label_cell.font = KPI_LABEL_FONT
        label_cell.alignment = Alignment(horizontal="left")

        val_cell = ws[f"{col_letter}6"]
        val_cell.value = formula
        val_cell.number_format = fmt
        val_cell.font = KPI_VALUE_FONT
        val_cell.alignment = Alignment(horizontal="left", vertical="center")

        for rr in (5, 6, 7):
            for cc in (col, col + 1):
                ws.cell(row=rr, column=cc).fill = PatternFill("solid", fgColor=LIGHT_BLUE)

    # --- Charts ---
    # 1. Review volume over time (line)
    vol_chart = LineChart()
    vol_chart.title = "Daily Review Volume"
    vol_chart.style = 2
    vol_chart.y_axis.title = "Items Reviewed"
    vol_chart.x_axis.title = "Date"
    data = Reference(wb["Daily Summary"], min_col=2, min_row=1, max_row=daily_last_row)
    cats = Reference(wb["Daily Summary"], min_col=1, min_row=2, max_row=daily_last_row)
    vol_chart.add_data(data, titles_from_data=True)
    vol_chart.set_categories(cats)
    vol_chart.height, vol_chart.width = 8, 16
    ws.add_chart(vol_chart, "B10")

    # 2. Escalation rate over time (line)
    esc_chart = LineChart()
    esc_chart.title = "Daily Escalation Rate"
    esc_chart.style = 10
    esc_chart.y_axis.title = "Escalation Rate"
    esc_chart.y_axis.numFmt = "0%"
    esc_chart.x_axis.title = "Date"
    data2 = Reference(wb["Daily Summary"], min_col=6, min_row=1, max_row=daily_last_row)
    esc_chart.add_data(data2, titles_from_data=True)
    esc_chart.set_categories(cats)
    esc_chart.height, esc_chart.width = 8, 16
    ws.add_chart(esc_chart, "K10")

    # 3. Decision mix (pie) - totals via helper cells
    ws["B27"] = "Decision"
    ws["C27"] = "Count"
    ws["B28"] = "Allow"
    ws["C28"] = f"=SUM('Daily Summary'!C2:C{daily_last_row})"
    ws["B29"] = "Restrict"
    ws["C29"] = f"=SUM('Daily Summary'!D2:D{daily_last_row})"
    ws["B30"] = "Escalate"
    ws["C30"] = f"=SUM('Daily Summary'!E2:E{daily_last_row})"
    for r in (27, 28, 29, 30):
        ws[f"B{r}"].font = Font(name=FONT_NAME, size=10, bold=(r == 27))
        ws[f"C{r}"].font = Font(name=FONT_NAME, size=10, bold=(r == 27))

    pie = PieChart()
    pie.title = "Decision Mix (Allow / Restrict / Escalate)"
    pdata = Reference(ws, min_col=3, min_row=27, max_row=30)
    pcats = Reference(ws, min_col=2, min_row=28, max_row=30)
    pie.add_data(pdata, titles_from_data=True)
    pie.set_categories(pcats)
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    pie.dataLabels.showVal = False
    pie.dataLabels.showCatName = False
    pie.dataLabels.showSerName = False
    pie.dataLabels.showLegendKey = False
    pie.height, pie.width = 8, 10
    ws.add_chart(pie, "B33")

    # 4. Reviewer productivity (bar)
    bar = BarChart()
    bar.title = "Items Reviewed by Reviewer"
    bar.y_axis.title = "Items Reviewed"
    bar.x_axis.title = "Reviewer"
    bdata = Reference(wb["Reviewer Perf"], min_col=2, min_row=1, max_row=reviewer_last_row)
    bcats = Reference(wb["Reviewer Perf"], min_col=1, min_row=2, max_row=reviewer_last_row)
    bar.add_data(bdata, titles_from_data=True)
    bar.set_categories(bcats)
    bar.height, bar.width = 8, 10
    ws.add_chart(bar, "K33")

    autofit(ws, [3] + [14] * 12)

    # Print/page setup so the dashboard previews cleanly on one landscape page
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = "A1:T58"


def main():
    rows = load_rows()
    wb = Workbook()
    headers = build_raw_data(wb, rows)
    daily_last_row = build_daily_summary(wb, rows)
    reviewer_last_row = build_reviewer_perf(wb, rows)
    build_dashboard(wb, daily_last_row, reviewer_last_row, len(rows))

    wb.save(OUTPUT_XLSX)
    print(f"Saved {OUTPUT_XLSX}")


if __name__ == "__main__":
    main()
