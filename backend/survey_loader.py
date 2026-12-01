"""
survey_loader.py
================
Maps categorical survey responses (data/survey_responses.csv) into the
6 numerical workload features used by Tawazon's Random Forest model and
combines them with the test workforce (data/test.csv) for database seeding.
"""

import os
from typing import Union
import pandas as pd

HOURS_MAP = {
    "Less than 4 hours": 3.5,
    "4 to 6 hours": 5.0,
    "7 to 8 hours": 7.5,
    "9 to 10 hours": 9.5,
    "More than 10 hours": 11.0,
}

OVERTIME_MAP = {
    "No overtime": 0.0,
    "1 to 5 hours": 3.0,
    "6 to 10 hours": 8.0,
    "More than 10 hours": 14.0,
}

ABSENCE_MAP = {
    "Never absent": 0,
    "1 to 2 days": 2,
    "3 to 5 days": 4,
    "6 days or more": 7,
}

LATE_MAP = {
    "Never late": 0,
    "Not applicable to my job": 0,
    "1 to 2 times": 2,
    "3 to 5 times": 4,
    "6 times or more": 7,
}

TASKS_MAP = {
    "1 to 5 tasks": 4,
    "6 to 10 tasks": 8,
    "11 to 15 tasks": 13,
    "More than 15 tasks": 18,
}

VACATION_MAP = {
    "No leave taken": 0,
    "1 to 5 days": 3,
    "6 to 15 days": 10,
    "16 days or more": 20,
    "Don't remember": 8,
}


def load_survey_as_workforce(survey_csv_path: Union[str, os.PathLike]) -> pd.DataFrame:
    """Convert survey_responses.csv rows into unified workforce DataFrame format."""
    if not os.path.exists(survey_csv_path):
        return pd.DataFrame()

    raw = pd.read_csv(survey_csv_path, encoding="utf-8-sig")
    if raw.empty:
        return pd.DataFrame()

    records = []
    for _, row in raw.iterrows():
        pid = str(row["Participant ID"]).strip()
        emp_type = str(row.get("Employment type", "")).strip()
        note_ar = row.get("Additional comments (original Arabic)")
        note_en = row.get("Additional comments (English translation)")
        impact = str(row.get("Impact of work pressure on personal and family life", "")).strip()

        parts = [p for p in (emp_type, f"Impact: {impact}" if impact else "") if p]
        if pd.notna(note_ar) and str(note_ar).strip():
            parts.append(str(note_ar).strip())
        elif pd.notna(note_en) and str(note_en).strip():
            parts.append(str(note_en).strip())

        records.append({
            "employee_id": pid,
            "name": f"Participant {pid}",
            "gender": None,
            "age": None,
            "avg_daily_hours": HOURS_MAP.get(str(row["Average daily working hours"]).strip(), 7.5),
            "overtime_hours_week": OVERTIME_MAP.get(str(row["Weekly overtime hours"]).strip(), 0.0),
            "absence_days_month": ABSENCE_MAP.get(str(row["Days absent (last month)"]).strip(), 0),
            "late_arrivals_month": LATE_MAP.get(str(row["Times late (last month)"]).strip(), 0),
            "tasks_assigned": TASKS_MAP.get(str(row["Number of concurrent tasks"]).strip(), 4),
            "vacation_days_last_year": VACATION_MAP.get(str(row["Annual leave days (last 12 months)"]).strip(), 8),
            "feedback": " | ".join(parts),
        })

    return pd.DataFrame(records)


def load_combined_workforce(
    test_csv_path: Union[str, os.PathLike],
    survey_csv_path: Union[str, os.PathLike],
) -> pd.DataFrame:
    """Load test employees (160) plus survey participants (42) into one DataFrame."""
    frames = []
    if os.path.exists(test_csv_path):
        frames.append(pd.read_csv(test_csv_path))

    survey_df = load_survey_as_workforce(survey_csv_path)
    if not survey_df.empty:
        frames.append(survey_df)

    if not frames:
        return pd.DataFrame()

    combined = pd.concat(frames, ignore_index=True)
    if "feedback" in combined.columns:
        combined["feedback"] = combined["feedback"].fillna("")
    return combined
