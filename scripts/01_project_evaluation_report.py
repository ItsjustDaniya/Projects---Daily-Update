"""
Project Evaluation Daily Report Generator — Extended
=====================================================
Produces two output sheets in Google Sheets:
  1. daily_summary     — per-date / per-module summary with:
                          • Total Submissions (12AM-11AM)
                          • New Add-ons (11AM-11:59PM)
                          • Total New Submissions (sum of above two)
                          • Last Day Evaluations
                          • Pending Evaluations (CURRENT snapshot, not per-date)
                          • Per-mentor breakdown of last-day evals
  2. mentor_deep_dive  — per-mentor / per-date breakdown (unchanged)
Usage:
    python project_evaluation_report_extended.py
    python project_evaluation_report_extended.py --date 2024-03-21
    python project_evaluation_report_extended.py --export out
    python project_evaluation_report_extended.py --no-push
Auth: this file no longer imports common.sheets_auth.get_client() — it's now
self-contained via SERVICE_ACCOUNT_JSON (same pattern as the other pipeline
scripts), so it has no cross-module dependency. This script never touched
Metabase, so no METABASE_API_KEY is needed here.
"""
# ─────────────────────────────────────────────────────────────────────────────
# CELL 1 — Imports
# ─────────────────────────────────────────────────────────────────────────────
import argparse
import json
from datetime import timezone, timedelta
import pandas as pd
from common.batch_scope import filter_eligible_batches
import gspread
from gspread_dataframe import set_with_dataframe
import os
import sys
from google.oauth2.service_account import Credentials
# -------------------- ENV & AUTH --------------------
service_account_json = os.getenv("SERVICE_ACCOUNT_JSON")
if not service_account_json:
    raise ValueError("❌ Missing environment variable: SERVICE_ACCOUNT_JSON")
service_info = json.loads(service_account_json)
creds = Credentials.from_service_account_info(
    service_info,
    scopes=[
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ],
)
gc = gspread.authorize(creds)
print("🔎 ENV CHECK")
print(f"   SA client_email    : {service_info.get('client_email')}")
def safe_open_sheet(title):
    """gc.open() wrapped to fail with an actionable message (the exact
    service-account email to share the sheet with) instead of a bare
    SpreadsheetNotFound traceback."""
    try:
        return gc.open(title)
    except gspread.exceptions.SpreadsheetNotFound:
        raise RuntimeError(
            f"❌ Could not open Google Sheet '{title}'. Either the title "
            f"doesn't match exactly, or it hasn't been shared with this "
            f"service account: {service_info.get('client_email')}. "
            "Share it as Editor, then re-run."
        )
def safe_open_by_key(key):
    """Same as safe_open_sheet, but for gc.open_by_key()."""
    try:
        return gc.open_by_key(key)
    except gspread.exceptions.SpreadsheetNotFound:
        raise RuntimeError(
            f"❌ Could not open Google Sheet with key '{key}'. Share it with "
            f"this service account as Editor: {service_info.get('client_email')}"
        )
# ─────────────────────────────────────────────────────────────────────────────
# CELL 2 — Configuration
# ─────────────────────────────────────────────────────────────────────────────
SPREADSHEET_NAME_2 = "calender - 2"
MENTOR_SHEET       = "Project_evaluations"
REPORT_MODULES = [
    "DS 02 Spreadsheets",
    "DS 04 SQL",
    "DS 03 Power BI",
    "DS 06 EDA 1",
    "DS 07 EDA 2",
    "DS 08 ML 1",
    "DS 09 ML 2",
    "DS 09 MLops",
    "DS Deep Learning",   # id 210 — add this
]
OUTPUT_SHEET_KEY    = "1FhjCMl4pQI-yiYNdo64IRZLGkUaNSAqbraENZdT3CAE"
OUTPUT_SHEET_DAILY  = "daily_summary"
OUTPUT_SHEET_MENTOR = "mentor_deep_dive"
SCORE_PASS_THRESHOLD = 8   # marks_obtained >= this → "Passed"
EXCLUDED_BATCHES = [
    "Spreadsheets (T)",
    "DA SQL - Advantage August 2025",
    "DA Spreadsheets - Advantage August 2025",
    "DS Power BI - July & Aug-Adv 2025",
]
NIGHT_START_H = 0
NIGHT_END_H   = 11
DAY_START_H   = 11
IST = timezone(timedelta(hours=5, minutes=30))
RESUB_BUCKETS = [
    ("Re-Sub Attempt 1",    lambda lvl: lvl == 2),
    ("Re-Sub Attempt 2",    lambda lvl: lvl == 3),
    ("Re-Sub Attempt 3",    lambda lvl: lvl == 4),
    ("Re-Sub Attempts 4-6", lambda lvl: (lvl >= 5) & (lvl <= 7)),
    ("Re-Sub Attempts 7-10",lambda lvl: (lvl >= 8) & (lvl <= 11)),
    ("Re-Sub Attempts 10+", lambda lvl: lvl >= 12),
]
# ─────────────────────────────────────────────────────────────────────────────
# CELL 3 — Load data from Google Sheets
# ─────────────────────────────────────────────────────────────────────────────
def load_from_gsheets() -> pd.DataFrame:
    spreadsheet = safe_open_by_key("1gUshIBjLIVh4CqhVACVirqkPuHx6muCZIvXcXRY9qG4")
    worksheet   = spreadsheet.worksheet(MENTOR_SHEET)
    print(f"✓ Connected to '{SPREADSHEET_NAME_2}' → '{MENTOR_SHEET}'")
    records = worksheet.get_all_records(numericise_ignore=["all"])
    df = pd.DataFrame(records)
    print(f"✓ Fetched {len(df):,} rows  |  {len(df.columns)} columns")
    return df
# ─────────────────────────────────────────────────────────────────────────────
# CELL 4 — Parse & clean
# ─────────────────────────────────────────────────────────────────────────────
def to_ist_naive(col: pd.Series) -> pd.Series:
    dt = pd.to_datetime(col, format="mixed", utc=False, errors="coerce")
    if dt.dt.tz is not None:
        dt = dt.dt.tz_convert(IST).dt.tz_localize(None)
    return dt
PROJECT_KEYS = ['user_id', 'course_id', 'assignment_id', 'question_id']
def parse_and_clean(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = df.columns.str.strip()
    df = filter_eligible_batches(df)
    df["user_id"] = df["user_id"].astype(str).str.strip()
    df = df[df["Submission Time"].astype(str).str.strip().ne("")].copy()
    df["submission_dt"]   = to_ist_naive(df["Submission Time"])
    df["feedback_dt"]     = to_ist_naive(df["feedback_given_time"])
    for col in PROJECT_KEYS + ['submission_id']:
        df[col] = df[col].astype('string').str.strip()
        if df[col].isna().any() or df[col].isin(['', 'nan', 'None']).any():
            raise ValueError(f'Missing {col}')
    df['_sid'] = pd.to_numeric(df['submission_id'], errors='raise')
    if df.empty or df['_sid'].duplicated().any() or df['submission_dt'].isna().any():
        raise ValueError('Invalid or duplicate submissions. Retaining previous report.')
    df = df.sort_values(['submission_dt', '_sid']).copy()
    df['attempt_number'] = df.groupby(PROJECT_KEYS).cumcount() + 1
    print(f"Unique submissions: {len(df):,}")
    df["submission_date"] = df["submission_dt"].dt.normalize()
    df["feedback_date"]   = df["feedback_dt"].dt.normalize()
    df["mentor_name"]       = df["mentor_name"].astype(str).str.strip()
    df["Evaluation Status"] = df["Evaluation Status"].astype(str).str.strip().str.lower()
    if (df['Evaluation Status'].eq('evaluated') != df['feedback_dt'].notna()).any():
        raise ValueError('Completed feedback and evaluation status differ')
    df["Module_name"]       = df["Module_name"].astype(str).str.strip()
    df["marks_obtained"]         = pd.to_numeric(df["marks_obtained"],         errors="coerce")
    df["marks_submission_level"] = pd.to_numeric(df["marks_submission_level"], errors="coerce")
    df["is_new_submission"] = df["attempt_number"] == 1
    df["is_resubmission"]   = df["attempt_number"] > 1
    df["score_passed"]      = df["marks_submission_level"] >= SCORE_PASS_THRESHOLD
    df = df[df["Module_name"].isin(REPORT_MODULES)].copy()
    print(f"✓ After cleaning: {len(df):,} rows  |  Modules: {df['Module_name'].unique().tolist()}")
    return df
# ─────────────────────────────────────────────────────────────────────────────
# CELL 5 — Pending evaluations helper (current-snapshot logic)
# ─────────────────────────────────────────────────────────────────────────────
def _build_submitted_base(df: pd.DataFrame) -> pd.DataFrame:
    base = df[
        df["submission_dt"].notna() &
        df["Submission Status"].astype(str).str.strip().str.lower().eq("submitted")
    ].copy()
    batch_col    = base["Batch"].astype(str).str.strip()
    exclude_mask = batch_col.isin(EXCLUDED_BATCHES)
    base         = base[~exclude_mask].copy()
    print(f"  ↳ Excluded {exclude_mask.sum():,} rows from test/advantage batches")
    return base
PENDING_CUTOFF_DATE  = pd.Timestamp("2025-01-01")
OUTPUT_SHEET_PENDING = "pending_raw"
def latest_pending(submitted: pd.DataFrame, cutoff: pd.Timestamp) -> pd.DataFrame:
    """One pending record per learner and project question, using an exclusive IST cutoff."""
    rows = submitted.loc[
        submitted["submission_dt"].lt(cutoff)
    ].copy()
    rows["user_id"] = rows["user_id"].astype(str).str.strip()
    rows = rows.loc[~rows["user_id"].isin(["", "nan", "None"])].copy()
    keys = PROJECT_KEYS
    rows["_sid"] = pd.to_numeric(rows["submission_id"], errors="coerce")
    # A score can be inherited from an older attempt. Only a completed
    # feedback record on this submission closes it, including zero scores.
    rows["_done"] = rows["feedback_dt"].ge(rows["submission_dt"]) & rows["feedback_dt"].lt(cutoff)
    rows["latest_eval_date"] = rows["feedback_date"].where(rows["_done"])
    rows = rows.sort_values(['submission_dt', '_sid'])
    rows['_prior'] = rows['marks_submission_level'].where(rows['_done'])
    rows['_prior'] = rows.groupby(keys)['_prior'].ffill()
    rows["latest_eval_date"] = rows.groupby(keys)["latest_eval_date"].transform("max")
    latest = rows.sort_values(
        ["submission_dt", "_sid", "_done", "feedback_dt"],
        na_position="first", kind="stable"
    ).drop_duplicates(keys, keep="last")
    pending = latest.loc[~latest["_done"]].copy()
    pending = pending.loc[pending['submission_dt'].ge(PENDING_CUTOFF_DATE)].copy()
    pending['marks_obtained'] = pending['_prior']
    return pending

def pending_as_of(submitted: pd.DataFrame, as_of_date: pd.Timestamp, module: str) -> int:
    return len(latest_pending(submitted.loc[submitted["Module_name"].eq(module)], as_of_date))

def _in_window(series: pd.Series, start_h: int, end_h: int) -> pd.Series:
    h = series.dt.hour
    return (h >= start_h) & (h < end_h)
# ─────────────────────────────────────────────────────────────────────────────
# CELL 5b — Build pending raw (student-level list, today's snapshot)
# ─────────────────────────────────────────────────────────────────────────────
def build_pending_raw(df: pd.DataFrame) -> pd.DataFrame:
    submitted = _build_submitted_base(df)
    as_of     = pd.Timestamp.now(tz=IST).normalize().tz_localize(None)
    result = latest_pending(submitted, as_of + pd.Timedelta(days=1))
    result["pending_type"] = "Pending"
    result.loc[result["submission_date"].eq(as_of) & result["attempt_number"].eq(1), "pending_type"] = "New Submission"
    result['total_submissions'] = result['attempt_number']
    result["Submission Time"]  = result["submission_dt"].dt.strftime("%Y-%m-%d %H:%M:%S")
    result["submission_date"]  = result["submission_date"].astype(str)
    result["latest_eval_date"] = result["latest_eval_date"].astype(str).replace("NaT", "Never evaluated")
    output = result[[
        "Module_name", "pending_type", "user_id", "student_name", "Batch",
        "submission_date", "Submission Time",
        "total_submissions", "marks_obtained", "latest_eval_date",
    ]].sort_values(["Module_name", "pending_type", "submission_date"]).reset_index(drop=True)
    print(f"✓ Pending raw: {len(output)} students")
    print(output.groupby(["Module_name", "pending_type"]).size().to_string())
    return output
# ─────────────────────────────────────────────────────────────────────────────
# CELL 6 — Daily summary
# ─────────────────────────────────────────────────────────────────────────────
def build_daily_summary(
    df: pd.DataFrame,
    target_date: "pd.Timestamp | None" = None,
) -> pd.DataFrame:
    sub        = df[df["submission_dt"].notna()].copy()
    night      = sub[_in_window(sub["submission_dt"], NIGHT_START_H, NIGHT_END_H)]
    day        = sub[_in_window(sub["submission_dt"], DAY_START_H, 24)]
    evaluated  = df[
        df["Evaluation Status"].eq("evaluated") &
        df["feedback_dt"].notna()
    ].copy()
    submitted_base = _build_submitted_base(df)
    today = pd.Timestamp.now(tz=IST).normalize().tz_localize(None)
    if target_date is not None:
        all_dates = [pd.Timestamp(target_date)]
    else:
        earliest  = min(df["submission_dt"].dropna().min(), df["feedback_dt"].dropna().min())
        all_dates = pd.date_range(start=pd.Timestamp(earliest).normalize(), end=today, freq="D").tolist()
    # ── CURRENT pending snapshot (NOT per-date) ──────────────────────────────
    # Pending evaluations is a point-in-time state, not a daily event count. If we
    # wrote a value on every date, any date-range SUM in the dashboard would stack
    # the same un-evaluated submission once per day → inflated "cumulative" totals.
    # Instead we compute the pending count ONCE, as of the latest date in the
    # report (the "anchor" = today for a full run), and write it on that single
    # row only; every other date gets 0. So the dashboard's SUM over a range that
    # includes the anchor returns the true current pending, and any submission
    # already evaluated by now simply isn't counted.
    anchor_date = max(all_dates)
    current_pending = {
        m: pending_as_of(submitted_base, anchor_date + pd.Timedelta(days=1), m)
        for m in REPORT_MODULES
    }
    all_mentors = sorted(
        m for m in evaluated["mentor_name"].dropna().unique()
        if m and m not in ("nan", "")
    )
    rows = []
    for mod in REPORT_MODULES:
        for date in all_dates:
            prev_date = date - pd.Timedelta(days=1)
            n_night = int(((night["Module_name"] == mod) & (night["submission_date"] == date)).sum())
            n_day   = int(((day["Module_name"] == mod)   & (day["submission_date"]   == date)).sum())
            n_total = n_night + n_day
            last_eval   = evaluated[
                (evaluated["Module_name"] == mod) &
                (evaluated["feedback_date"] == prev_date)
            ]
            n_last_eval = len(last_eval)
            # Snapshot pending only on the anchor (latest) date; 0 everywhere else.
            n_pending = current_pending[mod] if date == anchor_date else 0
            row = {
                "Module"                        : mod,
                "Date"                          : date.date(),
                "Total Submissions (12AM-11AM)" : n_night,
                "New Add-ons (11AM-11:59PM)"    : n_day,
                "Total New Submissions"         : n_total,
                "Last Day Evaluations"          : n_last_eval,
                "Pending Evaluations"           : n_pending,
            }
            mentor_counts = last_eval.groupby("mentor_name").size()
            for mentor in all_mentors:
                row[f"By {mentor}"] = int(mentor_counts.get(mentor, 0))
            rows.append(row)
    report = pd.DataFrame(rows)
    metric_cols = [
        "Total Submissions (12AM-11AM)",
        "New Add-ons (11AM-11:59PM)",
        "Last Day Evaluations",
        "Pending Evaluations",
    ]
    report = report[report[metric_cols].sum(axis=1) > 0].reset_index(drop=True)
    print(f"✓ Daily summary: {len(report)} rows across {report['Module'].nunique()} module(s)")
    return report
# ─────────────────────────────────────────────────────────────────────────────
# CELL 7 — Mentor deep-dive
# ─────────────────────────────────────────────────────────────────────────────
def build_mentor_deep_dive(
    df: pd.DataFrame,
    target_date: "pd.Timestamp | None" = None,
) -> pd.DataFrame:
    evaluated = df[
        df["Evaluation Status"].eq("evaluated") &
        df["feedback_dt"].notna() &
        df["mentor_name"].notna() &
        df["mentor_name"].ne("") &
        df["mentor_name"].ne("nan")
    ].copy()
    if target_date is not None:
        target_ts = pd.Timestamp(target_date).normalize()
        evaluated = evaluated[evaluated["feedback_date"] == target_ts]
    rows = []
    for (mod, mentor, fdate), grp in evaluated.groupby(
        ["Module_name", "mentor_name", "feedback_date"]
    ):
        g_lvl      = grp["attempt_number"]
        scores     = grp["marks_submission_level"].dropna()
        new_subs   = int((g_lvl == 1).sum())
        total_resub= int((g_lvl > 1).sum())
        total      = len(grp)
        count_pass = int(grp["score_passed"].sum())
        count_fail = int((scores < SCORE_PASS_THRESHOLD).sum())
        pass_rate  = round(count_pass / len(scores) * 100, 1) if len(scores) else None
        min_score  = float(scores.min())            if len(scores) > 0 else None
        max_score  = float(scores.max())            if len(scores) > 0 else None
        avg_score  = round(float(scores.mean()), 2) if len(scores) > 0 else None
        row = {
            "Module"                    : mod,
            "Mentor"                    : mentor,
            "Evaluation Date"           : (fdate + pd.Timedelta(days=1)).date(),
            "New Submissions Evaluated" : new_subs,
        }
        for bucket_name, bucket_fn in RESUB_BUCKETS:
            row[bucket_name] = int(bucket_fn(g_lvl).sum())
        row["Total Re-Submissions Evaluated"] = total_resub
        row["Total Evaluations"]              = total
        row["Min Score Given"]                = min_score
        row["Max Score Given"]                = max_score
        row["Avg Score Given"]                = avg_score
        row[f"Count Score >= {SCORE_PASS_THRESHOLD} (Passed)"] = count_pass
        row[f"Count Score <  {SCORE_PASS_THRESHOLD} (Below)"]  = count_fail
        row["Pass Rate %"]                    = pass_rate
        rows.append(row)
    report = pd.DataFrame(rows).sort_values(
        ["Module", "Mentor", "Evaluation Date"]
    ).reset_index(drop=True)
    print(
        f"✓ Mentor deep-dive: {len(report)} rows  |  "
        f"{report['Mentor'].nunique()} mentor(s)  |  "
        f"{report['Module'].nunique()} module(s)"
    )
    return report
# ─────────────────────────────────────────────────────────────────────────────
# CELL 8 — Display helpers
# ─────────────────────────────────────────────────────────────────────────────
def display_daily_summary(report: pd.DataFrame) -> None:
    if report.empty:
        print("\n  No data found.\n")
        return
    pd.set_option("display.max_columns", None)
    pd.set_option("display.width", 220)
    mentor_cols = [c for c in report.columns if c.startswith("By ")]
    print("\n" + "=" * 85)
    print("  PROJECT EVALUATION — DAILY SUMMARY")
    print("=" * 85)
    for (mod, date), grp in report.groupby(["Module", "Date"]):
        r = grp.iloc[0]
        print(f"\n  Module : {mod}   |   Date : {date}")
        print(f"  {'-'*60}")
        print(f"  {'Total Submissions (12AM-11AM)':<42}: {int(r['Total Submissions (12AM-11AM)'])}")
        print(f"  {'New Add-ons (11AM-11:59PM)':<42}: {int(r['New Add-ons (11AM-11:59PM)'])}")
        print(f"  {'Total New Submissions':<42}: {int(r['Total New Submissions'])}")
        print(f"  {'Last Day Evaluations':<42}: {int(r['Last Day Evaluations'])}")
        print(f"  {'Pending Evaluations (current)':<42}: {int(r['Pending Evaluations'])}")
        active = [(c, int(r[c])) for c in mentor_cols if int(r[c]) > 0]
        if active:
            print(f"\n  Mentor breakdown (last day):")
            for col, cnt in active:
                print(f"    {col:<46}: {cnt}")
    print("\n" + "=" * 85 + "\n")
def display_mentor_deep_dive(report: pd.DataFrame) -> None:
    if report.empty:
        print("\n  No mentor data found.\n")
        return
    pd.set_option("display.max_columns", None)
    pd.set_option("display.width", 260)
    bucket_cols = [b[0] for b in RESUB_BUCKETS]
    print("\n" + "=" * 100)
    print("  MENTOR DEEP-DIVE REPORT")
    print("=" * 100)
    for (mod, mentor), grp in report.groupby(["Module", "Mentor"]):
        print(f"\n  Module : {mod}   |   Mentor : {mentor}")
        print(f"  {'-'*80}")
        for _, r in grp.iterrows():
            resub_parts = "  ".join(f"{b}={int(r[b])}" for b in bucket_cols if int(r[b]) > 0)
            resub_str   = f"  [{resub_parts}]" if resub_parts else ""
            print(
                f"  {str(r['Evaluation Date']):<14} | "
                f"New: {int(r['New Submissions Evaluated']):>3}  "
                f"Re-sub: {int(r['Total Re-Submissions Evaluated']):>3}{resub_str}  "
                f"Total: {int(r['Total Evaluations']):>3}  |  "
                f"min={r['Min Score Given']}  max={r['Max Score Given']}  avg={r['Avg Score Given']}  |  "
                f"Pass(≥{SCORE_PASS_THRESHOLD})={int(r[f'Count Score >= {SCORE_PASS_THRESHOLD} (Passed)']):>3}  "
                f"Below={int(r[f'Count Score <  {SCORE_PASS_THRESHOLD} (Below)']):>3}  "
                f"Pass%={r['Pass Rate %']}%"
            )
    print("\n" + "=" * 100 + "\n")
# ─────────────────────────────────────────────────────────────────────────────
# CELL 9 — Push to Google Sheets
# ─────────────────────────────────────────────────────────────────────────────
def _get_or_create_tab(spreadsheet, tab_name: str):
    try:
        return spreadsheet.worksheet(tab_name)
    except gspread.WorksheetNotFound:
        print(f"  Creating new tab '{tab_name}' …")
        return spreadsheet.add_worksheet(title=tab_name, rows=5000, cols=60)
def push_to_sheets(daily_report, mentor_report, pending_report) -> None:
    sheet = safe_open_by_key(OUTPUT_SHEET_KEY)
    # Preserve existing Looker column positions even when a mentor has no evaluations.
    existing = sheet.worksheet(OUTPUT_SHEET_DAILY).row_values(1)
    mentor_headers = list(dict.fromkeys(h for h in existing if h.startswith('By ')))
    legacy = 'By Palash Tripathi'
    anchor = 'By Poorvi Bafna Bafna'
    if legacy not in mentor_headers and anchor in mentor_headers:
        mentor_headers.insert(mentor_headers.index(anchor), legacy)
    base = [h for h in daily_report.columns if not h.startswith('By ')]
    added = [h for h in daily_report.columns if h.startswith('By ') and h not in mentor_headers]
    daily_report = daily_report.reindex(columns=base + mentor_headers + added, fill_value=0)
    import numbers, datetime
    requests = []
    def cell(v):
        if pd.isna(v) or str(v) == '':
            return {}
        if isinstance(v, (pd.Timestamp, datetime.datetime, datetime.date)):
            v = (pd.Timestamp(v) - pd.Timestamp('1899-12-30')) / pd.Timedelta(days=1)
            return {'userEnteredValue': {'numberValue': float(v)}, 'userEnteredFormat': {'numberFormat': {'type': 'DATE', 'pattern': 'yyyy-mm-dd'}}}
        val = {'numberValue': float(v)} if isinstance(v, numbers.Real) else {'stringValue': str(v)}
        return {'userEnteredValue': val}
    for tab, data in [
        (OUTPUT_SHEET_DAILY,   daily_report),
        (OUTPUT_SHEET_MENTOR,  mentor_report),
        (OUTPUT_SHEET_PENDING, pending_report),
    ]:
        ws = _get_or_create_tab(sheet, tab)
        if data.columns.duplicated().any() or not len(data.columns) or (data.empty and tab != OUTPUT_SHEET_PENDING):
            raise ValueError(f'Invalid output for {tab}')
        if len(data) + 1 > ws.row_count or len(data.columns) > ws.col_count:
            ws.resize(rows=max(ws.row_count, len(data)+1), cols=max(ws.col_count, len(data.columns)))
        rows = [{'values': [cell(v) for v in row]} for row in [list(data.columns), *data.itertuples(index=False, name=None)]]
        width = len(data.columns)
        if tab == OUTPUT_SHEET_DAILY:
            old = ws.row_values(1)
            if any(h and not h.startswith('By ') for h in old[width:]):
                raise ValueError('Unexpected non-mentor column beyond daily report')
            width = max(width, len(old))
        requests.append({'updateCells': {'range': {'sheetId': ws.id, 'startRowIndex': 0, 'startColumnIndex': 0, 'endColumnIndex': width}, 'rows': rows, 'fields': 'userEnteredValue,userEnteredFormat.numberFormat'}})
        print(f'Validated {tab}: {len(data)} rows')
    sheet.batch_update({'requests': requests})
    if sheet.worksheet(OUTPUT_SHEET_DAILY).row_values(1) != list(daily_report.columns):
        raise ValueError('Daily summary header verification failed')
    print('Published all three tabs atomically and verified daily headers')
# ─────────────────────────────────────────────────────────────────────────────
# CELL 10 — CLI argument parsing
# ─────────────────────────────────────────────────────────────────────────────
def _parse_args():
    parser = argparse.ArgumentParser(description="Project Evaluation Report Generator")
    parser.add_argument("--date",    type=str, default=None,
                        help="Run for a single date (YYYY-MM-DD). Omit for full history.")
    parser.add_argument("--export",  type=str, default=None,
                        help="CSV export prefix. E.g. --export out → out_daily.csv, out_mentor.csv")
    parser.add_argument("--no-push", action="store_true",
                        help="Skip writing back to Google Sheets.")
    args, _ = parser.parse_known_args()
    return args
# ─────────────────────────────────────────────────────────────────────────────
# CELL 11 — Run
# ─────────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    args          = _parse_args()
    target_date   = pd.Timestamp(args.date) if args.date else None
    do_push       = not args.no_push
    export_prefix = args.export
else:
    target_date   = None
    do_push       = True
    export_prefix = None
raw = load_from_gsheets()
df = parse_and_clean(raw)
daily_report   = build_daily_summary(df,    target_date=target_date)
mentor_report  = build_mentor_deep_dive(df, target_date=target_date)
pending_report = build_pending_raw(df)
display_daily_summary(daily_report)
display_mentor_deep_dive(mentor_report)
if export_prefix:
    daily_report.to_csv(f"{export_prefix}_daily.csv",    index=False)
    mentor_report.to_csv(f"{export_prefix}_mentor.csv",  index=False)
    pending_report.to_csv(f"{export_prefix}_pending.csv", index=False)
    print(f"✓ Exported CSVs with prefix '{export_prefix}'")
if do_push:
    print("\nPushing to Google Sheets …")
    push_to_sheets(daily_report, mentor_report, pending_report)
    print("✓ All tabs updated.")
