# Social Media Content Review & Quality Dashboard (Practice Project)

An Excel/Power-BI-style dashboard built on top of the Content Moderation &
Policy Classification project's output, simulating a moderation team's daily
review-queue performance. All data is **synthetic**.

## What this project does
1. **Enriches** the moderation log with reviewer assignment, handling time,
   and QA re-check outcomes (`enrich_data.py`).
2. **Builds a live Excel workbook** (`build_dashboard.py`) with:
   - `Raw Data` — the full enriched review log
   - `Daily Summary` — SUMIFS/COUNTIFS/AVERAGEIF roll-ups by date (volume,
     escalation rate, avg handling time, QA accuracy)
   - `Reviewer Perf` — the same roll-ups by reviewer, for productivity tracking
   - `Dashboard` — KPI cards + charts (review volume trend, escalation rate
     trend, decision mix pie chart, reviewer productivity bar chart), all
     driven by formulas so the workbook recalculates if Raw Data changes

## How to run
```bash
python enrich_data.py     # creates review_log_enriched.csv
python build_dashboard.py # creates Social_Media_Content_Review_Dashboard.xlsx
```

## Dashboard KPIs (on the sample data)
- 260 items reviewed
- 16.5% overall escalation rate
- 65.8 sec average handling time
- 95.8% QA accuracy (agreement rate on QA-rechecked items)

## Files
| File | Purpose |
|---|---|
| `review_log_raw.csv` | Input — moderation decisions from the classification project |
| `enrich_data.py` | Adds reviewer, handling time, QA re-check fields |
| `review_log_enriched.csv` | Enriched review log (input to the workbook) |
| `build_dashboard.py` | Builds the Excel workbook with formulas + charts |
| `Social_Media_Content_Review_Dashboard.xlsx` | Final dashboard deliverable |
