"""
enrich_data.py
---------------
Takes the moderation log (from the Content Moderation project) and enriches
it with reviewer assignment + handling-time fields to simulate a real
moderation team's review queue. Output feeds the Excel/Power BI dashboard.
"""

import csv
import random
from datetime import datetime, timedelta

random.seed(7)

INPUT_FILE = "review_log_raw.csv"
OUTPUT_FILE = "review_log_enriched.csv"

REVIEWERS = ["A. Rao", "S. Fernandes", "K. Shetty", "M. Iqbal", "P. Nair"]

def enrich():
    with open(INPUT_FILE, newline="", encoding="utf-8") as f:
        rows = list(csv.DictReader(f))

    for row in rows:
        row["reviewer"] = random.choice(REVIEWERS)

        # Handling time: escalations take longer, Safe items are fast
        if row["decision"] == "Escalate":
            base = random.randint(90, 240)
        elif row["decision"] == "Restrict":
            base = random.randint(40, 120)
        else:
            base = random.randint(10, 45)
        row["handling_time_seconds"] = base

        # QA re-check: ~15% of items get a second reviewer QA pass;
        # QA agrees with original decision ~93% of the time (used for accuracy KPI)
        row["qa_reviewed"] = "Yes" if random.random() < 0.15 else "No"
        if row["qa_reviewed"] == "Yes":
            row["qa_agrees"] = "Yes" if random.random() < 0.93 else "No"
        else:
            row["qa_agrees"] = ""

        submitted = datetime.strptime(row["submitted_at"], "%Y-%m-%d %H:%M:%S")
        review_completed = submitted + timedelta(seconds=base, minutes=random.randint(1, 30))
        row["review_completed_at"] = review_completed.strftime("%Y-%m-%d %H:%M:%S")
        row["review_date"] = review_completed.strftime("%Y-%m-%d")

    fieldnames = list(rows[0].keys())
    with open(OUTPUT_FILE, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

    print(f"Wrote {len(rows)} enriched rows to {OUTPUT_FILE}")


if __name__ == "__main__":
    enrich()
