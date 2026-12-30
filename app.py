import streamlit as st
import pandas as pd
import re
import threading
import io
import datetime
import zoneinfo
import os
import requests
import smtplib
import time
import hmac
import hashlib
from email.mime.text import MIMEText
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
# =============================================================================
# SECTION 1: SYSTEM CONFIGURATION & CONSTANTS
# =============================================================================
st.set_page_config(page_title="WOC - Time Tracking System", layout="wide", page_icon="📝")
# Endpoints for writing data
REGISTRATION_FORM_URL = "https://docs.google.com/forms/d/e/1FAIpQLSdY6ydD4YLYQEicFkk21DIRefUTT5ht8v4lbdZVr6hSbGOBAA/formResponse"
LOG_ENTRY_FORM_URL    = "https://docs.google.com/forms/d/1G8flLQrWJWGl5CwOEUe48zuAPre5mhJrbanx33uSkZk/formResponse"
# Endpoints for reading data
SHEET_ID       = "1zop4YKXKA1H8Iv89YwkGpP4c4YlGGFgz5jDYLT3psik"
TIMESHEETS_GID = "742432797"
ACCOUNTS_GID   = "1781560298"

# ── CORRECTION REQUEST TRACKING ──────────────────────────────────────────────
# Correction requests used to exist only as emails in the admin's inbox, so
# nothing recorded which ones had been handled. This log gives every request an
# ID and a status, so the admin panel can show an actual queue and email the
# instructor automatically when their fix is applied.
#
# The log is APPEND-ONLY, exactly like time entries: a request writes one row
# with Status = "open", and resolving it writes a SECOND row with the same
# Request ID and Status = "resolved". The newest row per ID wins. Nothing is
# ever edited or deleted, which keeps a clean audit trail on grant-billed data
# and means no service-account or write credentials are required.
#
# ── SETUP (do this once) ─────────────────────────────────────────────────────
# Create a Google Form with these 8 questions, all SHORT ANSWER except where
# noted, and link its responses to a new tab in the same Sheet:
#    1. Request ID         5. Entry Summary   (paragraph)
#    2. Status             6. Request Type
#    3. Instructor Name    7. Details         (paragraph)
#    4. Instructor Email   8. Actioned By
# Then submit one test response, open the live form, view page source, and copy
# each "entry.XXXXXXXXX" ID into the dict below. Put the response tab's gid in
# CORRECTIONS_GID.
#
# 🛟 UNTIL THIS IS CONFIGURED the app behaves exactly as it does today: requests
# still email the admin, the queue simply stays hidden. Nothing breaks.
CORRECTIONS_FORM_URL = ""      # e.g. "https://docs.google.com/forms/d/e/XXXX/formResponse"
CORRECTIONS_GID      = ""      # e.g. "123456789"
CORRECTIONS_FIELDS = {
    "request_id":  "entry.PASTE_ID_HERE",
    "status":      "entry.PASTE_ID_HERE",
    "name":        "entry.PASTE_ID_HERE",
    "email":       "entry.PASTE_ID_HERE",
    "entry_block": "entry.PASTE_ID_HERE",
    "req_type":    "entry.PASTE_ID_HERE",
    "details":     "entry.PASTE_ID_HERE",
    "actioned_by": "entry.PASTE_ID_HERE",
}
def _correction_fields_ready():
    """False while any form field is still a copy-paste placeholder."""
    return all("PASTE_ID_HERE" not in v for v in CORRECTIONS_FIELDS.values())
def corrections_log_enabled():
    """True only when the corrections Form AND Sheet tab are both configured."""
    return (bool(CORRECTIONS_FORM_URL)
            and bool(CORRECTIONS_GID)
            and _correction_fields_ready())
# =============================================================================
# SECTION 2: CUSTOM CSS — color-coded rows, metric bar, mobile nav
# =============================================================================
st.markdown("""
<style>
/* ── Color-coded activity badge pills ── */
.badge {
    display: inline-block;
    padding: 2px 10px;
    border-radius: 12px;
    font-size: 12px;
    font-weight: 700;
    letter-spacing: 0.5px;
}
.badge-NOFA   { background:#DBEAFE; color:#1D4ED8; }
.badge-CARP   { background:#DCFCE7; color:#15803D; }
.badge-WOC    { background:#FEF3C7; color:#B45309; }
.badge-TRICAP { background:#FFE4E6; color:#BE123C; }
.badge-MDHHS  { background:#E0F2FE; color:#0369A1; }
.badge-BWELL  { background:#CCFBF1; color:#0F766E; }
.badge-OTHER  { background:#F1F5F9; color:#475569; }
/* ── Persistent hours bar ── */
.hours-bar {
    background: linear-gradient(135deg, #7B2CBF 0%, #9D4EDD 100%);
    border-radius: 12px;
    padding: 14px 24px;
    margin-bottom: 18px;
    display: flex;
    align-items: center;
    gap: 32px;
    flex-wrap: wrap;
}
.hours-bar .metric { text-align: center; }
.hours-bar .metric .val {
    font-size: 26px;
    font-weight: 800;
    color: #ffffff;
    line-height: 1;
}
.hours-bar .metric .lbl {
    font-size: 11px;
    color: #E0AAFF;
    text-transform: uppercase;
    letter-spacing: 1px;
    margin-top: 2px;
}
.hours-bar .divider {
    width: 1px; height: 40px;
    background: rgba(255,255,255,0.25);
}
.hours-bar .period-label {
    font-size: 13px;
    color: #E0AAFF;
    margin-left: auto;
}
/* ── Mobile-friendly nav ── */
@media (max-width: 640px) {
    .nav-btn { font-size: 12px !important; padding: 6px 4px !important; }
}
/* ── Admin panel highlight ── */
.admin-badge {
    display: inline-block;
    background: #7B2CBF;
    color: white;
    font-size: 11px;
    font-weight: 700;
    padding: 2px 10px;
    border-radius: 20px;
    letter-spacing: 1px;
    margin-left: 8px;
    vertical-align: middle;
}
/* ── Duplicate warning ── */
.dup-warning {
    background: #FEF9C3;
    border-left: 4px solid #EAB308;
    padding: 10px 16px;
    border-radius: 6px;
    font-size: 14px;
    margin-bottom: 8px;
}
/* ════════════════════════════════════════════════════════════════════════
   FOLDABLE + PHONE LAYOUTS  (built around the iPhone Duo, works for any
   screen of the same size). Browser sizes, in CSS pixels:
       closed          ≈ 466 wide × 678 tall   → "compact"  rules
       open, upright   ≈ 626 wide × 890 tall   → "open"     rules
       open, sideways  ≈ 890 wide × 626 tall   → desktop layout + "short" rules
   The rules key off the SIZE of the screen, not the device name, so the page
   re-flows by itself the moment the phone is opened, closed or rotated.
   ════════════════════════════════════════════════════════════════════════ */
/* Keep content clear of rounded corners / the side Dynamic Island. */
[data-testid="stMainBlockContainer"], .main .block-container {
    padding-left:  max(1rem, env(safe-area-inset-left))  !important;
    padding-right: max(1rem, env(safe-area-inset-right)) !important;
}
.woc-table td, .woc-table th { padding: 6px 10px; }
/* ── COMPACT: phone closed (and ordinary phones) ── */
@media (max-width: 559px) {
    [data-testid="stMainBlockContainer"], .main .block-container {
        padding-top: 2.75rem !important;
        padding-bottom: 3rem !important;
    }
    .woc-banner { padding: 10px 14px !important; margin: 6px 0 14px 0 !important; }
    .woc-banner h1 { font-size: 21px !important; }
    .woc-banner p  { font-size: 12.5px !important; }
    /* Hours bar becomes a tidy 2 × 2 grid instead of a ragged wrap. */
    .hours-bar {
        display: grid; grid-template-columns: 1fr 1fr;
        gap: 12px 8px; padding: 12px 14px;
    }
    .hours-bar .divider { display: none; }
    .hours-bar .metric .val { font-size: 22px; }
    .hours-bar .period-label { grid-column: 1 / -1; margin-left: 0; text-align: center; }
    /* History table: tighter cells so all six columns fit without scrolling. */
    .woc-table { font-size: 12px !important; }
    .woc-table td, .woc-table th { padding: 5px 4px !important; }
    .woc-table .act { max-width: 96px !important; }
    .badge { padding: 2px 6px; font-size: 10.5px; }
    /* Finger-sized tap targets. */
    .stButton button, .stDownloadButton button { min-height: 44px; width: 100%; }
    h2 { font-size: 1.35rem !important; }
    h3 { font-size: 1.15rem !important; }
}
/* ── OPEN, UPRIGHT: Streamlit stacks every column below 640px, which would
      waste the inner screen. Keep columns side by side here. ── */
@media (min-width: 560px) and (max-width: 640px) {
    [data-testid="stHorizontalBlock"] { flex-wrap: nowrap !important; gap: 0.75rem !important; }
    [data-testid="stColumn"], [data-testid="column"] { min-width: 0 !important; }
    .hours-bar { gap: 14px; padding: 14px 16px; justify-content: space-between; }
    .hours-bar .divider { display: none; }
    .hours-bar .period-label { flex-basis: 100%; margin-left: 0; text-align: center; }
    .woc-table { font-size: 12.5px !important; }
    .woc-table td, .woc-table th { padding: 6px 5px !important; }
    .woc-table .act { max-width: 200px !important; }
    .stButton button, .stDownloadButton button { min-height: 44px; }
    /* Narrow side-by-side buttons wrap their label instead of cutting it off. */
    .stButton button p, .stDownloadButton button p { white-space: normal !important; }
    h2 { font-size: 1.5rem !important; }
    h3 { font-size: 1.25rem !important; }
    h4 { font-size: 1.05rem !important; }
    /* The history table needs the full width here; its totals drop below it. */
    [data-testid="stHorizontalBlock"]:has(.woc-table) { flex-wrap: wrap !important; }
    [data-testid="stHorizontalBlock"]:has(.woc-table) > [data-testid="stColumn"],
    [data-testid="stHorizontalBlock"]:has(.woc-table) > [data-testid="column"] {
        min-width: 100% !important;
    }
}
/* ── SHORT: closed, or open and held sideways. Shrink the header so the
      working part of the page starts above the fold. ── */
@media (max-height: 720px) {
    [data-testid="stMainBlockContainer"], .main .block-container { padding-top: 2.75rem !important; }
    [data-testid="stImage"] img { max-width: 150px !important; }
    .woc-banner { padding: 8px 16px !important; margin: 4px 0 12px 0 !important; }
    .woc-banner h1 { font-size: 21px !important; }
    .woc-banner p  { font-size: 12.5px !important; margin-top: 2px !important; }
}
</style>
""", unsafe_allow_html=True)
# =============================================================================
# SECTION 3: UI HEADERS & BADGE HELPERS
# =============================================================================
def render_woc_header():
    logo_filename = "woclogo.png"
    if os.path.exists(logo_filename):
        st.image(logo_filename, width=280)
    st.markdown(
        """
        <div class="woc-banner" style="background-color: #7B2CBF; padding: 15px 20px; border-radius: 10px;
                    margin-top: 10px; margin-bottom: 25px;">
            <h1 style="color: white; margin: 0; font-family: 'Calibri', sans-serif;
                       font-size: 30px; font-weight: bold; letter-spacing: 0.5px;">
                Women of Colors, Inc.</h1>
            <p style="color: #E0AAFF; margin: 4px 0 0 0; font-size: 16px;
                      font-family: 'Calibri', sans-serif;">
                Saginaw Community Prevention &amp; Training Program Hub</p>
        </div>
        """,
        unsafe_allow_html=True
    )
CODE_COLORS = {
    "NOFA":   "NOFA",
    "CARP":   "CARP",
    "WOC":    "WOC",
    "TRICAP": "TRICAP",
    "MDHHS":  "MDHHS",
    "BWELL":  "BWELL",
    "BEWELL": "BWELL",   # legacy code — older entries saved as BeWell
}
def code_badge(code):
    cls = CODE_COLORS.get(str(code).strip().upper(), "OTHER")
    return f'<span class="badge badge-{cls}">{code}</span>'
def hours_to_hhmm(decimal_hours):
    """Convert 1.75 → '1:45' safely with rounding to prevent 1:60 bugs"""
    try:
        total_minutes = int(round(float(decimal_hours) * 60))
        h = total_minutes // 60
        m = total_minutes % 60
        return f"{h}:{m:02d}"
    except Exception:
        return str(decimal_hours)
def safe_hours(value):
    """Convert a raw Hours cell (which may be blank, text, or numeric) to a float.

    Google Sheets sometimes returns blanks or stray text in numeric columns.
    The old astype(float) approach would either crash the whole page or silently
    corrupt totals. This always returns a clean float."""
    try:
        v = float(value)
        if v != v:  # NaN check
            return 0.0
        return v
    except (ValueError, TypeError):
        return 0.0
def safe_minutes(value):
    """Convert a raw Minutes cell to a clean int, tolerating blanks/NaN/text."""
    try:
        v = float(value)
        if v != v:  # NaN check
            return 0
        return int(round(v))
    except (ValueError, TypeError):
        return 0
# 🩹 SICK TIME DETECTION
# ---------------------------------------------------------------------------
# The Google Form has no dedicated "entry type" field, and the Code column
# holds the GRANT (CARP, NOFA, WOC...), not the activity. Sick entries are
# identifiable because build_entry_fields() writes the Activity as
# "Sick - <Grant>" (e.g. "Sick - CARP"). Description is checked as a
# belt-and-braces fallback in case a row was hand-edited in the Sheet.
#
# NOTE: sick time BILLS TO THE GRANT. This helper only decides whether a row
# should ALSO be echoed into the Sick memo column on the Excel timesheet — it
# never removes hours from a grant column.
def is_sick_entry(row):
    """True if a log row represents sick / paid leave."""
    for field in ("Activity", "Description"):
        try:
            if str(row.get(field, "")).strip().upper().startswith("SICK"):
                return True
        except AttributeError:
            continue
    return False
# =============================================================================
# SECTION 4: DATA FETCHING & MAPPING HELPERS
# =============================================================================
def map_columns(df, rules):
    cols_map = {}
    for col in df.columns:
        c_lower = str(col).lower().strip()
        if ".1" in c_lower or ".2" in c_lower:
            continue
        for standard_name, keywords in rules.items():
            if standard_name not in cols_map:
                if any(kw in c_lower for kw in keywords):
                    cols_map[standard_name] = col
                    break
    if len(cols_map) >= max(1, len(rules) - 2):
        result = pd.DataFrame()
        for standard_name, actual_col in cols_map.items():
            result[standard_name] = df[actual_col]
        return result, True
    return df.copy(), False
def _csv_url(gid):
    return f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=csv&gid={gid}"
def _fetch_csv_with_retry(url, max_attempts=3):
    """Fetch a CSV URL with exponential backoff on failure."""
    for attempt in range(max_attempts):
        try:
            return pd.read_csv(url)
        except Exception as e:
            if attempt == max_attempts - 1:
                raise e
            time.sleep(2 ** attempt)
# ── SELF-SERVICE EDITS (append-only edit log) ───────────────────────────────
# The app can only APPEND rows to the Sheet (through the Google Form); it can
# never change or remove one. So an edit is recorded as a NEW row that names
# the row it replaces, and a delete is recorded as a zero-hour row that names
# the row it removes. The marker rides in the Description column:
#     "Training - NOFA [[REPLACES 11/8/2026 14:03:22]]"   ← an edit
#     "[[DELETES 11/8/2026 14:03:22]]"                    ← a delete
# The value inside the marker is the original row's Sheet Timestamp.
#
# When the app loads the Sheet it hides every replaced/deleted row and strips
# the marker text, so totals, the history table and both Excel files only ever
# see the current version. The original rows are NEVER touched, which keeps a
# full audit trail on grant-billed time — the admin panel shows it.
#
# ⚠️ Anything that reads the RAW Sheet (a pivot table, a formula on another
# tab) will still count the old rows. Use the app's numbers, or filter out
# rows that another row REPLACES/DELETES.
EDIT_MARKER_RE = r"\[\[(REPLACES|DELETES) (.+?)\]\]"
# Staff may edit or delete their own entries until this many days after the
# pay period containing the entry has ended. After that the entry locks and
# changes go through the correction request to the payroll admin. Set to 0 to
# lock a period the moment it ends.
EDIT_GRACE_DAYS = 3
def make_edit_marker(action, original_timestamp):
    """action is 'REPLACES' or 'DELETES'."""
    return f"[[{action} {str(original_timestamp).strip()}]]"
def apply_edit_log(df):
    """Split the raw log into (active_rows, history_rows).

    active_rows  — what every total and export should use.
    history_rows — the rows that were edited away or deleted, with
                   '_action' ('Edited' / 'Deleted') and '_changed_on'.
    A marker is only honored when it comes from the SAME instructor as the
    row it points at, so one person's row can never remove another's."""
    empty_hist = df.iloc[0:0].copy()
    needed = {"Timestamp", "Description", "Instructor Name"}
    if df.empty or not needed.issubset(df.columns):
        return df, empty_hist
    df = df.copy()
    desc    = df["Description"].astype(str)
    found   = desc.str.extract(EDIT_MARKER_RE)
    df["_edit_action"] = found[0]
    df["_edit_target"] = found[1].astype(str).str.strip()
    # Strip the marker so it never shows on screen or in the Excel reports.
    has_marker = df["_edit_action"].notna()
    df.loc[has_marker, "Description"] = (
        desc[has_marker].str.replace(EDIT_MARKER_RE, "", regex=True).str.strip())
    name_key = df["Instructor Name"].astype(str).str.strip().str.lower()
    ts_key   = df["Timestamp"].astype(str).str.strip()
    # (instructor, original timestamp) → (action, when the change was made)
    removed = {}
    for i in df.index[has_marker]:
        removed[(name_key[i], df.at[i, "_edit_target"])] = (
            df.at[i, "_edit_action"], ts_key[i])
    row_keys     = list(zip(name_key, ts_key))
    is_removed   = pd.Series([k in removed for k in row_keys], index=df.index)
    is_void_row  = df["_edit_action"] == "DELETES"   # the zero-hour delete row itself
    history = df[is_removed].copy()
    history["_action"] = [
        "Deleted" if removed[k][0] == "DELETES" else "Edited"
        for k, r in zip(row_keys, is_removed) if r]
    history["_changed_on"] = [removed[k][1] for k, r in zip(row_keys, is_removed) if r]
    active = df[~is_removed & ~is_void_row].copy()
    drop_cols = ["_edit_action", "_edit_target"]
    return (active.drop(columns=drop_cols, errors="ignore"),
            history.drop(columns=drop_cols, errors="ignore"))
@st.cache_data(ttl=60)
def fetch_timesheets_raw():
    return _read_timesheets()


def _read_timesheets(strict=False):
    try:
        raw = _fetch_csv_with_retry(_csv_url(TIMESHEETS_GID))
        rules = {
            "Timestamp":        ["timestamp"],
            "Date":            ["date"],
            "Instructor Name": ["instructor", "name", "staff"],
            "Time In":         ["time in"],
            "Time Out":        ["time out"],
            "Activity":        ["activity"],
            "Code":            ["code"],
            "Category":        ["category"],
            "Description":     ["description"],
            "Minutes":         ["minutes"],
            "Hours":           ["hours"],
        }
        df, mapped = map_columns(raw, rules)
        required = {"Timestamp", "Date", "Instructor Name", "Description", "Time In", "Time Out"}
        if strict and (raw.empty or not mapped or not required.issubset(df.columns)):
            raise ValueError("Could not verify timesheet columns")
        if not mapped:
            if len(raw.columns) >= 11:
                df = raw.copy()
                df.columns = (
                    ["Timestamp", "Date", "Instructor Name", "Time In", "Time Out",
                     "Activity", "Code", "Category", "Description", "Minutes", "Hours"]
                    + list(raw.columns[11:])
                )
                st.warning("⚠️ Timesheet columns could not be auto-detected — using positional "
                           "fallback. Check Google Sheet headers if data looks wrong.")
            else:
                st.error("🛑 Timesheet sheet structure is unrecognised. Contact your admin.")
                return pd.DataFrame(columns=["Timestamp","Date","Instructor Name","Time In",
                                           "Time Out","Activity","Code","Category",
                                           "Description","Minutes","Hours"])
        if "Code" in df.columns:
            df["Code"] = (df["Code"].astype(str).str.strip()
                          .replace({"MPHI": "CARP", "mphi": "CARP",
                                   # BeWell was renamed BWell — older entries
                                   # saved as BEWELL count under BWell.
                                   "BEWELL": "BWELL", "BeWell": "BWELL", "bewell": "BWELL"}))
        # 🛠️ DATA HYGIENE: force Hours/Minutes to clean numbers ONCE at the source.
        # Blank cells, text, or stray characters in the Sheet previously crashed
        # astype(float)/astype(int) downstream or silently skewed totals.
        if "Hours" in df.columns:
            df["Hours"] = pd.to_numeric(df["Hours"], errors="coerce").fillna(0.0)
        if "Minutes" in df.columns:
            df["Minutes"] = pd.to_numeric(df["Minutes"], errors="coerce").fillna(0)
        return df
    except Exception as e:
        if strict:
            raise
        st.error(f"🛑 Timesheet Database Connection Error (after retries): {e}")
        return pd.DataFrame(columns=["Timestamp","Date","Instructor Name","Time In",
                                   "Time Out","Activity","Code","Category",
                                   "Description","Minutes","Hours"])
# ── ONE-TIME TUTORIALS ("what's new" walkthroughs) ──────────────────────────
# The app has to REMEMBER who has already seen a tutorial, or it would pop up
# at every login. A browser cookie can't be trusted for that (iPhones erase
# them after a week, and a second device would never know), so the app notes
# it in the Sheet instead: when someone finishes or skips a tutorial, one
# zero-hour row is appended to the log with this in the Description column:
#     "[[SEEN edit-tour-v1]] finished"
# split_notice_rows() pulls those rows out before anything else reads the log,
# so they never appear in totals, the history table, or either Excel file.
#
# To show a NEW tutorial to everyone later, change TOUR_ID (for example to
# "edit-tour-v2") — nobody has "seen" the new ID, so it appears once more.
TOUR_ID          = "edit-tour-v1"
NOTICE_MARKER_RE = r"\[\[SEEN (.+?)\]\]"
def split_notice_rows(df):
    """Return (log_without_notice_rows, {(instructor_lowercase, tour_id), ...})."""
    if df.empty or not {"Description", "Instructor Name"}.issubset(df.columns):
        return df, set()
    tour = df["Description"].astype(str).str.extract(NOTICE_MARKER_RE)[0]
    is_notice = tour.notna()
    if not is_notice.any():
        return df, set()
    names  = df.loc[is_notice, "Instructor Name"].astype(str).str.strip().str.lower()
    viewed = set(zip(names, tour[is_notice].astype(str).str.strip()))
    return df[~is_notice].copy(), viewed
def fetch_tour_viewers():
    """Everyone who has already finished or skipped a tutorial."""
    return split_notice_rows(fetch_timesheets_raw())[1]
def fetch_timesheets():
    """Keep the source audit log intact. Count identical timestamped copies once."""
    return _active_rows(fetch_timesheets_raw())


def _active_rows(raw):
    rows = split_notice_rows(raw)[0]
    fields = ["Timestamp", "Instructor Name", "Date", "Time In", "Time Out",
              "Activity", "Code", "Category", "Description", "Minutes", "Hours"]
    if not rows.empty and set(fields).issubset(rows.columns):
        stamped = rows["Timestamp"].fillna("").astype(str).str.strip().ne("")
        repeated = stamped & rows.duplicated(subset=fields, keep="first")
        copies = rows.duplicated(fields, keep=False)
        rows = rows.loc[~repeated].copy()
        rows["_repeat_copy"] = (stamped.loc[rows.index] &
                                copies.loc[rows.index])
    return apply_edit_log(rows)[0]


def _span(start, end):
    def minutes(value):
        for fmt in ("%I:%M %p", "%H:%M", "%H:%M:%S"):
            try:
                t = datetime.datetime.strptime(str(value).strip(), fmt)
                return t.hour * 60 + t.minute
            except ValueError:
                continue
        raise ValueError("Unrecognized clock time")
    a, b = minutes(start), minutes(end)
    if a >= b:
        raise ValueError("Invalid time range")
    return a, b


def _duration_matches(elapsed, minutes, hours):
    """Accept decimal hours rounded to the nearest hundredth."""
    try:
        return (elapsed > 0 and float(minutes) == elapsed and
                abs(float(hours) - elapsed / 60) <= 0.005001)
    except (ValueError, TypeError):
        return False


def integrity_report(frame):
    """Inspect active shifts only. Do not change time or infer paid hours."""
    records, intervals = [], {}
    for _, row in frame.iterrows():
        name = str(row.get("Instructor Name", "")).strip()
        day = str(row.get("ParsedDate", row.get("Date", "")))
        start, end = row.get("Time In", ""), row.get("Time Out", "")
        minutes, hours = row.get("Minutes"), row.get("Hours")
        issues, elapsed = [], None
        if row.get("_repeat_copy", False):
            issues.append("Identical copies counted once")
        try:
            a, b = _span(start, end)
        except ValueError:
            issues.append("Invalid clock times")
        else:
            elapsed = b - a
            if not _duration_matches(elapsed, minutes, hours):
                issues.append("Check clock times, minutes and hours")
            key = (" ".join(name.casefold().split()), day)
            intervals.setdefault(key, []).append((a, b, len(records)))
        records.append({"Employee": name, "Date": day, "Code": str(row.get("Code", "")),
                        "In": str(start), "Out": str(end), "Clock minutes": elapsed,
                        "Recorded minutes": minutes, "Recorded hours": hours, "Review": issues})
    for group in intervals.values():
        group.sort()
        for pos, (a, b, idx) in enumerate(group):
            for j in range(pos + 1, len(group)):
                c, d, other = group[j]
                if c >= b:
                    break
                reason = "Duplicate shift" if (a, b) == (c, d) else "Overlapping shifts"
                for k in (idx, other):
                    if reason not in records[k]["Review"]:
                        records[k]["Review"].append(reason)
    flagged = [r for r in records if r["Review"]]
    for item in flagged:
        item["Review"] = "; ".join(item["Review"])
    return pd.DataFrame(sorted(flagged, key=lambda r: (r["Date"], r["Employee"])))


def show_integrity(period, history, start, end):
    st.markdown("### Timesheet Integrity Report")
    all_dates = st.checkbox("Review all available work dates", key="integrity_all_dates")
    frame = history if all_dates else period
    scope = "all available dates" if all_dates else f"{start} to {end}"
    st.caption(f"All staff • {scope} • Active entries with valid work dates. No records are changed.")
    if frame.empty:
        st.info("No shifts in this period.")
        return
    report = integrity_report(frame)
    if report.empty:
        st.success(f"No time conflicts found in {len(frame)} entries.")
        return
    st.warning(f"{len(report)} of {len(frame)} entries need review. Confirm flagged times before payroll.")
    st.dataframe(report, use_container_width=True, hide_index=True)
    # Neutralize spreadsheet formula prefixes in exported text.
    safe = report.copy()
    for col in safe.select_dtypes(exclude="number"):
        safe[col] = safe[col].map(lambda v: "'" + v if isinstance(v, str)
                                  and v.lstrip().startswith(("=", "+", "-", "@")) else v)
    st.download_button("Download flagged entries (CSV)",
                       data=safe.to_csv(index=False).encode("utf-8-sig"),
                       file_name="WOC_integrity_" + ("all" if all_dates else f"{start}_{end}") + ".csv",
                       mime="text/csv", key="integrity_csv")


def export_ready(frame):
    """Called for both staff and admin before either workbook is built."""
    report = integrity_report(frame)
    if not report.empty:
        st.warning("Review these entries before payroll. Recorded hours have not been changed.")
        st.dataframe(report, use_container_width=True, hide_index=True)
    for day, block in frame.groupby("ParsedDate"):
        try:
            spans = sorted(_span(a, b) for a, b in zip(block["Time In"], block["Time Out"]))
        except (KeyError, ValueError):
            st.error(f"Download paused: review clock times for {day}.")
            return False
        if any(left[1] > right[0] for left, right in zip(spans, spans[1:])):
            st.error(f"Download paused: duplicate or overlapping time on {day}. Correct the entries first.")
            return False
    return True


@st.cache_resource
def _write_gate():
    # Shared across sessions in this Streamlit process. Google Forms itself
    # has no uniqueness constraint, so reports also check the stored rows.
    return threading.Lock(), {}


def _guarded_log(data):
    person = str(data["entry.1822017875"]).strip().casefold()
    day = data["entry.1205527392"]
    marker = re.search(EDIT_MARKER_RE, str(data["entry.693720626"]))
    target = marker.group(2).strip() if marker else None
    delete = marker and marker.group(1) == "DELETES"
    span = None if delete else _span(data["entry.1148008178"], data["entry.1036423098"])
    if span and not _duration_matches(span[1] - span[0], data["entry.2039394575"],
                                      data["entry.1380701779"]):
        return False, "Time totals do not match the clock times. Review and resubmit."
    lock, pending = _write_gate()
    # Serialize only the reservation, not network calls for unrelated users.
    with lock:
        now = time.monotonic()
        for key in list(pending):
            if pending[key] <= now:
                del pending[key]
        for who, date, interval, original in pending:
            if who != person:
                continue
            if ((target and original == target) or
                    (date == day and span and interval and
                     span[0] < interval[1] and interval[0] < span[1])):
                return False, "A matching save is pending. Check history before submitting again."
        key = (person, day, span, target)
        pending[key] = float("inf")
    sent = False
    try:
        # Bypass the normal 60-second dashboard cache on writes.
        active = _active_rows(_read_timesheets(strict=True))
        mine = active[active["Instructor Name"].astype(str).str.strip().str.casefold() == person]
        if target:
            hit = mine["Timestamp"].astype(str).str.strip() == target
            if hit.sum() != 1:
                return False, "The original entry changed or is ambiguous. Refresh your history."
            mine = mine.loc[~hit]
        if span:
            dates = pd.to_datetime(mine["Date"], errors="coerce").dt.strftime("%Y-%m-%d")
            for _, row in mine.loc[dates == day].iterrows():
                a, b = _span(row["Time In"], row["Time Out"])
                if span[0] < b and a < span[1]:
                    return False, "This time overlaps an existing entry. Refresh your history."
        sent = True
        return _send_log(data)
    finally:
        with lock:
            if sent:
                # Even a timeout may mean the form accepted the entry.
                pending[key] = time.monotonic() + 180
            else:
                pending.pop(key, None)

def fetch_edit_history():
    """The original rows that staff later edited or deleted (audit trail)."""
    return apply_edit_log(split_notice_rows(fetch_timesheets_raw())[0])[1]
def clear_timesheet_cache():
    fetch_timesheets_raw.clear()
def entry_is_editable(entry_date, today, anchor_date):
    """True while the entry's own pay period is still open for self-edits."""
    try:
        idx        = (entry_date - anchor_date).days // 14
        period_end = anchor_date + datetime.timedelta(days=idx * 14 + 13)
        return today <= period_end + datetime.timedelta(days=EDIT_GRACE_DAYS)
    except Exception:
        return False
def split_activity_label(label, structure):
    """'Training - NOFA' → ('Training', 'NOFA'). Returns (None, None) when the
    saved Activity no longer matches the current activity list."""
    label = str(label).strip()
    if label in structure:
        return label, structure[label][0]
    if " - " in label:
        base, grant = label.rsplit(" - ", 1)
        if base in structure:
            return base, (grant if grant in structure[base] else None)
    return None, None
def post_log_row(entry_date, name, time_in, time_out, activity, code,
                 category, description, minutes, hours):
    """Append one row to the Timesheets log. Returns (ok, error)."""
    form_data = {
        "entry.1205527392": entry_date.strftime("%Y-%m-%d") if hasattr(entry_date, "strftime") else str(entry_date),
        "entry.1822017875": str(name).strip(),
        "entry.1148008178": time_in,
        "entry.1036423098": time_out,
        "entry.1565734482": activity,
        "entry.1863736208": code,
        "entry.835834590":  category,
        "entry.693720626":  description,
        "entry.2039394575": minutes,
        "entry.1380701779": hours,
    }
    if activity == "(app notice)":
        return _send_log(form_data)
    try:
        return _guarded_log(form_data)
    except Exception:
        return False, "Could not verify the latest entries. Refresh your history before trying again."


def _send_log(form_data):
    try:
        res = requests.post(LOG_ENTRY_FORM_URL, data=form_data, timeout=10)
        if res.ok:
            return True, ""
        return False, f"Form returned HTTP {res.status_code}. Check history before retrying."
    except requests.RequestException:
        return False, "Save status unknown. Check history before trying again."
    finally:
        clear_timesheet_cache()

@st.cache_data(ttl=60)
def fetch_accounts():
    try:
        raw = _fetch_csv_with_retry(_csv_url(ACCOUNTS_GID))
        rules = {
            "Timestamp":       ["timestamp"],
            "Instructor Name": ["instructor", "name"],
            "Email Address":   ["email"],
            "PIN":             ["pin"],
        }
        df, mapped = map_columns(raw, rules)
        if not mapped:
            if len(raw.columns) >= 4:
                df = raw.copy()
                df.columns = (["Timestamp", "Instructor Name", "Email Address", "PIN"]
                              + list(raw.columns[4:]))
                st.warning("⚠️ Accounts columns could not be auto-detected — using positional "
                           "fallback. Check Sheet headers if logins fail.")
            else:
                st.error("🛑 Accounts sheet structure is unrecognised. Contact your admin.")
                return pd.DataFrame(columns=["Timestamp","Instructor Name","Email Address","PIN"])
        return df
    except Exception as e:
        st.error(f"🛑 Account Profile Connection Error (after retries): {e}")
        return pd.DataFrame(columns=["Timestamp","Instructor Name","Email Address","PIN"])
@st.cache_data(ttl=60)
def fetch_corrections():
    """Read the append-only corrections log. Empty frame when not configured."""
    cols = ["Timestamp", "Request ID", "Status", "Instructor Name",
            "Instructor Email", "Entry Summary", "Request Type",
            "Details", "Actioned By"]
    if not corrections_log_enabled():
        return pd.DataFrame(columns=cols)
    try:
        raw = _fetch_csv_with_retry(_csv_url(CORRECTIONS_GID))
        # ⚠️ Keywords here are deliberately SPECIFIC. map_columns() matches by
        # substring and first-match-wins, so a loose keyword like "instructor"
        # would let the "Instructor Email" column get claimed by the
        # "Instructor Name" rule (and "Request Type" by "Request ID"). Exact
        # phrases keep the mapping correct no matter what order the Form
        # questions are in.
        rules = {
            "Timestamp":        ["timestamp"],
            "Request ID":        ["request id", "req id"],
            "Status":            ["status"],
            "Instructor Name":  ["instructor name"],
            "Instructor Email": ["instructor email"],
            "Entry Summary":    ["entry summary"],
            "Request Type":     ["request type"],
            "Details":          ["details"],
            "Actioned By":      ["actioned by"],
        }
        df, mapped = map_columns(raw, rules)
        if not mapped:
            if len(raw.columns) >= 9:
                df = raw.copy()
                df.columns = cols + list(raw.columns[9:])
                st.warning("⚠️ Corrections log columns could not be auto-detected — "
                           "using positional fallback. Check the Sheet headers.")
            else:
                st.error("🛑 Corrections log structure is unrecognised.")
                return pd.DataFrame(columns=cols)
        for c in cols:
            if c not in df.columns:
                df[c] = ""
        return df
    except Exception as e:
        st.error(f"🛑 Corrections Log Connection Error (after retries): {e}")
        return pd.DataFrame(columns=cols)
def latest_correction_state(corr_df):
    """Collapse the append-only log to ONE current row per Request ID.

    Resolving a request appends a second row rather than editing the first, so
    the newest row for each ID is the truth. Sorting by the Sheet's own
    Timestamp (not row order) keeps this correct even if rows arrive late."""
    if corr_df.empty or "Request ID" not in corr_df.columns:
        return corr_df
    df = corr_df.copy()
    df["Request ID"] = df["Request ID"].astype(str).str.strip()
    df = df[df["Request ID"].str.len() > 0]
    if df.empty:
        return df
    df["_ts"] = pd.to_datetime(df["Timestamp"], errors="coerce")
    df = df.sort_values("_ts", na_position="first")
    df = df.groupby("Request ID", as_index=False).last()
    return df.drop(columns=["_ts"], errors="ignore")
def make_request_id(instructor_name, sheet_timestamp):
    """Short, collision-resistant ID: REQ-YYYYMMDD-XXXX.

    Sequential numbering would require reading the sheet and would race when
    two people submit at once, so the suffix is a hash of the instructor plus
    the entry's own Sheet timestamp instead."""
    seed = f"{instructor_name}|{sheet_timestamp}|{datetime.datetime.now().isoformat()}"
    tag  = hashlib.sha256(seed.encode()).hexdigest()[:4].upper()
    return f"REQ-{datetime.datetime.now().strftime('%Y%m%d')}-{tag}"
def post_correction_row(request_id, status, name, email, entry_block,
                        req_type, details, actioned_by):
    """Append one row to the corrections log. Returns (ok, error)."""
    if not corrections_log_enabled():
        return False, "Corrections log not configured"
    try:
        payload = {
            CORRECTIONS_FIELDS["request_id"]:  request_id,
            CORRECTIONS_FIELDS["status"]:      status,
            CORRECTIONS_FIELDS["name"]:        name,
            CORRECTIONS_FIELDS["email"]:       email,
            CORRECTIONS_FIELDS["entry_block"]: entry_block,
            CORRECTIONS_FIELDS["req_type"]:    req_type,
            CORRECTIONS_FIELDS["details"]:     details,
            CORRECTIONS_FIELDS["actioned_by"]: actioned_by,
        }
        res = requests.post(CORRECTIONS_FORM_URL, data=payload, timeout=10)
        if res.status_code in (200, 302):
            return True, ""
        return False, f"Form returned HTTP {res.status_code}"
    except Exception as e:
        return False, str(e)
def latest_account_row(matches):
    """Return the NEWEST matching account row, ordered by the Sheet's own
    Timestamp rather than by row position.

    ⚠️ WHY THIS EXISTS: re-registering with the same name is the documented
    PIN-reset path (see the recovery email), so when a person appears more
    than once, only the newest row holds their current PIN. The old code took
    the bottom-most row, which is only correct while the Accounts tab happens
    to be in chronological order. That tab can be sorted or rearranged by
    hand at any time — and currently is — so the bottom row is NOT reliably
    the newest. Picking the wrong one hands someone their OLD PIN and locks
    them out with no error message explaining why.

    Rows with blank or unparseable timestamps sort to the OLDEST position, so
    a row with a good timestamp always wins over one without. If no timestamp
    in the group parses at all, the stable sort preserves sheet order and the
    behaviour falls back to exactly what it was before.

    Returns a single row (Series), or None when there are no matches."""
    if matches is None or matches.empty:
        return None
    if "Timestamp" not in matches.columns:
        return matches.iloc[-1]
    ordered = matches.copy()
    ordered["_ts"] = pd.to_datetime(ordered["Timestamp"], errors="coerce")
    ordered = ordered.sort_values("_ts", na_position="first", kind="stable")
    return ordered.iloc[-1]
def lookup_instructor_email(name, accounts_df):
    """Most recent registered email for an instructor, or '' if none."""
    if accounts_df is None or accounts_df.empty:
        return ""
    if "Instructor Name" not in accounts_df.columns or \
       "Email Address" not in accounts_df.columns:
        return ""
    hit = accounts_df[
        accounts_df["Instructor Name"].astype(str).str.strip().str.lower()
        == str(name).strip().lower()
    ]
    if hit.empty:
        return ""
    newest = latest_account_row(hit)
    return str(newest["Email Address"]).strip()
# =============================================================================
# SECTION 5: EMAIL HELPER
# =============================================================================
def send_pin_email(recipient_email, recipient_name, user_pin):
    if "smtp" in st.secrets:
        try:
            APP_URL = "https://woc-time-tracker-ipumn9okebctvt3b3eqtj6.streamlit.app/"

            email_body = (
                f"Hello {recipient_name},\n\n"
                f"Your current PIN for the WOC Time Tracking Hub is: {user_pin}\n\n"
                f"HOW TO RESET YOUR PIN:\n"
                f"If you want to change your PIN to a new number, simply go to the app and use the 'Create Custom Account / PIN' tab. "
                f"Registering again with your exact same name and a new PIN will automatically overwrite this old one!\n\n"
                f"Access the app here: {APP_URL}\n\n"
                f"Regards,\nWomen of Colors Payroll Admin"
            )

            msg = MIMEText(email_body)
            msg['Subject'] = "WOC Time Tracker - PIN Recovery & Reset"
            msg['From']    = st.secrets["smtp"]["username"]
            msg['To']      = recipient_email

            with smtplib.SMTP_SSL(st.secrets["smtp"]["server"], int(st.secrets["smtp"]["port"])) as server:
                server.login(st.secrets["smtp"]["username"], st.secrets["smtp"]["password"])
                server.sendmail(st.secrets["smtp"]["username"], [recipient_email], msg.as_string())
            return True, "Success"
        except Exception as e:
            return False, str(e)
    return False, "Fallback"
def send_correction_complete_email(recipient_email, recipient_name,
                                   entry_block, what_changed, request_id):
    """Tell the instructor their correction has been applied.

    Deliberately specific about WHAT changed — a vague "your timesheet was
    corrected" just produces a reply asking what changed, which defeats the
    purpose of automating it. Returns (ok, error_message)."""
    if "smtp" not in st.secrets:
        return False, "SMTP not configured"
    if not str(recipient_email).strip():
        return False, "No email address on file for this instructor"
    try:
        APP_URL = "https://woc-time-tracker-ipumn9okebctvt3b3eqtj6.streamlit.app/"
        body = (
            f"Hello {recipient_name},\n\n"
            f"The timesheet correction you requested has been applied.\n\n"
            f"WHAT CHANGED:\n{what_changed.strip()}\n\n"
            f"ENTRY:\n{entry_block}\n"
            f"No action is needed on your part. If you download your Excel "
            f"timesheet again, it will show the corrected figures.\n\n"
            f"If this still doesn't look right, just reply to this email.\n\n"
            f"Access the app here: {APP_URL}\n\n"
            f"Reference: {request_id}\n\n"
            f"Regards,\nWomen of Colors Payroll Admin"
        )
        msg = MIMEText(body)
        msg['Subject'] = f"Your timesheet correction is complete — {request_id}"
        msg['From']    = st.secrets["smtp"]["username"]
        msg['To']      = recipient_email
        # BCC the admin so there is a sent-record independent of the log.
        admin_addr = st.secrets.get("admin", {}).get(
            "correction_email", st.secrets["smtp"]["username"]
        )
        recipients = [recipient_email]
        if admin_addr and admin_addr != recipient_email:
            recipients.append(admin_addr)
        with smtplib.SMTP_SSL(st.secrets["smtp"]["server"],
                              int(st.secrets["smtp"]["port"])) as server:
            server.login(st.secrets["smtp"]["username"], st.secrets["smtp"]["password"])
            server.sendmail(st.secrets["smtp"]["username"], recipients, msg.as_string())
        return True, ""
    except Exception as e:
        return False, str(e)
def send_correction_email(instructor_name, entry_block, request_type, details):
    """Email an entry-correction request to the payroll admin.

    Recipient priority: st.secrets['admin']['correction_email'] if set,
    otherwise the SMTP username (the payroll admin's own account).
    Returns (ok, error_message)."""
    if "smtp" not in st.secrets:
        return False, "SMTP not configured"
    try:
        admin_addr = st.secrets.get("admin", {}).get(
            "correction_email", st.secrets["smtp"]["username"]
        )
        body = (
            f"A timesheet correction request was submitted from the WOC Time Tracking Hub.\n\n"
            f"REQUEST TYPE: {request_type}\n\n"
            f"ENTRY TO CORRECT:\n{entry_block}\n"
            f"REQUESTED CHANGE (in the instructor's words):\n{details if details.strip() else '(none provided — delete request)'}\n\n"
            f"HOW TO APPLY THIS FIX:\n"
            f"1. Open the Timesheets tab of the Google Sheet.\n"
            f"2. Find the row using the Sheet Timestamp shown above (or the date + times).\n"
            f"3. Edit the cells or delete the entire row.\n"
            f"4. The app refreshes its data within 60 seconds — no restart needed.\n\n"
            f"Regards,\nWOC Time Tracking Hub (automated message)"
        )
        msg = MIMEText(body)
        msg['Subject'] = f"Timesheet Correction Request — {instructor_name}"
        msg['From']    = st.secrets["smtp"]["username"]
        msg['To']      = admin_addr
        with smtplib.SMTP_SSL(st.secrets["smtp"]["server"], int(st.secrets["smtp"]["port"])) as server:
            server.login(st.secrets["smtp"]["username"], st.secrets["smtp"]["password"])
            server.sendmail(st.secrets["smtp"]["username"], [admin_addr], msg.as_string())
        return True, ""
    except Exception as e:
        return False, str(e)
# =============================================================================
# SECTION 5.5: SIGNED SESSION TOKENS  (fixes the ?user= login bypass)
# =============================================================================
# Previously, anyone could log in as any instructor by typing ?user=Name in
# the URL — the app trusted the name with no verification. Now the URL must
# also carry an expiry and an HMAC signature computed with a server-side
# secret. Without the secret, a valid signature cannot be forged, so typing
# ?user=Jane no longer works.
#
# Setup: add to your Streamlit secrets (any long random string, 30+ chars):
#   [auth]
#   token_secret = "paste-a-long-random-string-here"
#
# If token_secret is NOT configured, the app fails SAFE: no login URLs are
# written and sessions simply end on refresh (users log in again with PIN).
# The old insecure behavior is never used as a fallback.
#
# Note: a signed URL is still a "keep me logged in" link — anyone who copies
# someone's full URL is logged in as them until it expires. That's the same
# tradeoff as a browser cookie; tokens expire after TOKEN_DAYS_VALID days.
TOKEN_DAYS_VALID = 14
def _auth_secret():
    return str(st.secrets.get("auth", {}).get("token_secret", "")).strip()
def make_login_token(name, is_admin):
    """Create (expiry, signature) for a login URL, or None if no secret set."""
    secret = _auth_secret()
    if not secret:
        return None
    exp     = int(time.time()) + TOKEN_DAYS_VALID * 86400
    role    = "admin" if is_admin else "user"
    payload = f"{name.strip().lower()}|{exp}|{role}"
    sig     = hmac.new(secret.encode(), payload.encode(), hashlib.sha256).hexdigest()
    return exp, sig
# ── LOGGED-OUT LINKS ────────────────────────────────────────────────────────
# Logging out used to clear only the browser's session, so a stay-logged-in
# link that had been copied or bookmarked kept working until it expired. Now
# logging out puts that link's signature on a cancelled list that every
# session checks.
#
# ⚠️ The list lives in the app's memory. It is shared by all users, but it is
# wiped whenever the app restarts (a new deploy, or Streamlit waking the app
# after it has been idle), and a link cancelled before the restart works again
# until its normal expiry. To cancel EVERY link for good, change token_secret
# in the Streamlit secrets — that signs everyone out at once.
@st.cache_resource
def _revoked_tokens():
    return {}     # signature → expiry time (kept only until the link would expire anyway)
def revoke_login_token(sig, exp_str):
    """Cancel one stay-logged-in link. Safe to call with blanks."""
    sig = str(sig or "").strip()
    if not sig:
        return
    try:
        exp = int(exp_str)
    except (ValueError, TypeError):
        exp = int(time.time()) + TOKEN_DAYS_VALID * 86400
    store = _revoked_tokens()
    now = time.time()
    for old in [k for k, v in store.items() if v < now]:
        store.pop(old, None)          # forget links that have expired anyway
    store[sig] = exp
def verify_login_token(name, exp_str, role, sig):
    """Return True only if the URL's signature is valid and unexpired."""
    secret = _auth_secret()
    if not secret or not name or not exp_str or not sig or role not in ("admin", "user"):
        return False
    try:
        exp = int(exp_str)
    except (ValueError, TypeError):
        return False
    if time.time() > exp:
        return False
    payload  = f"{str(name).strip().lower()}|{exp}|{role}"
    expected = hmac.new(secret.encode(), payload.encode(), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(expected, str(sig)):
        return False
    return str(sig) not in _revoked_tokens()
def set_login_query_params(name, is_admin):
    """Write a signed stay-logged-in URL, or none at all if no secret is set."""
    token = make_login_token(name, is_admin)
    if token:
        exp, sig = token
        st.query_params["user"] = name
        st.query_params["exp"]  = str(exp)
        st.query_params["role"] = "admin" if is_admin else "user"
        st.query_params["auth"] = sig
    else:
        # Fail safe: never write an unauthenticated ?user= URL.
        st.query_params.clear()
# =============================================================================
# SECTION 6: DUPLICATE DETECTION HELPER
# =============================================================================
def check_duplicate(entry_date, time_in, time_out, name, df):
    """Returns True if an identical entry already exists in the cached data."""
    if df.empty or "ParsedDate" not in df.columns:
        return False
    match = df[
        (df["Instructor Name"].astype(str).str.strip().str.lower() == name.strip().lower()) &
        (df["ParsedDate"] == entry_date) &
        (df["Time In"].astype(str).str.strip()  == time_in.strip()) &
        (df["Time Out"].astype(str).str.strip() == time_out.strip())
    ]
    return not match.empty
def check_overlap(entry_date, start_dt, end_dt, name, df):
    """Returns a list of existing same-day entries whose time range overlaps
    the proposed one. Catches partial double-counting the exact-duplicate
    check misses (e.g. logging 9:00–10:00 and then 9:30–10:30).

    Back-to-back entries (9:00–10:00 followed by 10:00–11:00) do NOT count
    as overlapping. Rows with unparseable times are skipped rather than
    blocking the save."""
    if df.empty or "ParsedDate" not in df.columns:
        return []
    day_rows = df[
        (df["Instructor Name"].astype(str).str.strip().str.lower() == name.strip().lower()) &
        (df["ParsedDate"] == entry_date)
    ]
    conflicts = []
    for _, row in day_rows.iterrows():
        try:
            ex_start = datetime.datetime.strptime(
                f"{entry_date} {str(row.get('Time In','')).strip()}", "%Y-%m-%d %I:%M %p")
            ex_end   = datetime.datetime.strptime(
                f"{entry_date} {str(row.get('Time Out','')).strip()}", "%Y-%m-%d %I:%M %p")
        except (ValueError, TypeError):
            continue
        # Standard interval-overlap test with strict inequalities so that
        # touching boundaries (10:00 end / 10:00 start) are allowed.
        if start_dt < ex_end and end_dt > ex_start:
            conflicts.append(
                f"{str(row.get('Time In','')).strip()} – {str(row.get('Time Out','')).strip()}"
                f" ({str(row.get('Activity','')).strip()})"
            )
    return conflicts
# =============================================================================
# SECTION 7: EXCEL GENERATION HELPERS (Hoisted for Performance)
# =============================================================================
def _make_styles():
    """Shared Excel Style Factory"""
    thin = Border(
        left=Side(style='thin', color='CCCCCC'),
        right=Side(style='thin', color='CCCCCC'),
        top=Side(style='thin', color='CCCCCC'),
        bottom=Side(style='thin', color='CCCCCC'),
    )
    shaded   = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    subtotal = PatternFill(start_color="EDE9FE", end_color="EDE9FE", fill_type="solid")
    sickfill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    return {
        "title":    Font(name="Calibri", size=14, bold=True),
        "bold":     Font(name="Calibri", size=11, bold=True),
        "regular":  Font(name="Calibri", size=11),
        "small":    Font(name="Calibri", size=9, italic=True),
        "cursive":  Font(name="Brush Script MT", size=16, italic=True, color="002060"),
        "check_ok": Font(name="Calibri", size=11, bold=True, color="15803D"),
        "sick":     Font(name="Calibri", size=11, bold=True, color="B45309"),
        "thin":     thin,
        "shaded":   shaded,
        "subtotal": subtotal,
        "sickfill": sickfill,
    }
# Only active grants are available for new entries. Keep the original column
# order for historical exports without reassigning hours to another grant.
ACTIVE_GRANT_HEADERS = ("NOFA", "WOC", "TRICAP", "CARP", "MDHHS", "BWell")
RETIRED_CODES = {"JJ": 2}  # original zero-based position among grant headers

def report_grants(period_data):
    headers = list(ACTIVE_GRANT_HEADERS)
    if "Code" in period_data:
        codes = period_data["Code"].astype(str).str.strip().str.upper()
        for code, position in RETIRED_CODES.items():
            if codes.eq(code).any():
                headers.insert(position, code)
    columns = {label.upper(): col for col, label in enumerate(headers, 7)}
    columns["BEWELL"] = columns["BWELL"]
    return headers, columns

# ── MANAGER / SUPERVISOR NAME ON THE OFFICIAL TIMESHEET ────────────────────
# Everyone defaults to Evelyn McGovern. The people listed in the override map
# report to someone else, so their timesheet shows that supervisor instead.
# Keys are lower-cased with spaces collapsed, so "jawain  swint" or
# "Evelyn Mcgovern" typed at login still match.
DEFAULT_SUPERVISOR   = "Evelyn McGovern"
SUPERVISOR_OVERRIDES = {
    "jawain swint":    "Vicki Hill",
    "evelyn mcgovern": "Vicki Hill",
}
# ── TARGET HOURS ON THE OFFICIAL TIMESHEET ─────────────────────────────────
# "Total Target Hours" for one two-week pay period. Everyone gets the default
# unless they are listed in the override map (part-time staff, for example).
# Keys follow the same rule as the supervisor map: lower case, single spaces.
DEFAULT_TARGET_HOURS   = 75.0
TARGET_HOURS_OVERRIDES = {
    # "jane doe": 40.0,
}
def target_hours_for(instr):
    """Return the pay-period target hours to print on this employee's timesheet."""
    key = " ".join(str(instr or "").split()).lower()
    return float(TARGET_HOURS_OVERRIDES.get(key, DEFAULT_TARGET_HOURS))
# ── FISCAL YEAR LABEL ON THE ADDITIONAL HOURS REPORT ───────────────────────
# The title used to say "FY20" no matter the date. It is now worked out from
# the pay period's end date. Month 10 = a fiscal year that starts October 1
# and is named for the year it ENDS in (Oct 2026 – Sep 2027 is FY27), which is
# how the State of Michigan and federal grants count. Change the month if
# WOC's reporting year starts elsewhere (1 = calendar year, 7 = July 1).
FISCAL_YEAR_START_MONTH = 10
def fiscal_year_label(d):
    """'FY27' for a date in the fiscal year ending in 2027."""
    year = d.year + 1 if (FISCAL_YEAR_START_MONTH > 1 and d.month >= FISCAL_YEAR_START_MONTH) else d.year
    return f"FY{year % 100:02d}"
def supervisor_for(instr):
    """Return the manager name to print on this employee's timesheet."""
    key = " ".join(str(instr or "").split()).lower()
    return SUPERVISOR_OVERRIDES.get(key, DEFAULT_SUPERVISOR)

@st.cache_data(ttl=60)
def build_timesheet_bytes(instr, p_start, p_end, period_data_json, today_str):
    """Cached Excel generation — only rebuilds when data or period changes.

    ACCURACY FIXES (v2):
    1. All hour values written to cells are rounded to 2 decimals. Repeated
       float addition previously produced cells like 2.4899999999999998,
       which made totals look wrong in Excel.
    2. Hours are coerced with pd.to_numeric — blank/text cells no longer
       crash generation or silently drop from totals.
    3. A 'Column Subtotals' row now sums each grant column AND the Hours
       Worked column using live Excel SUM formulas, so the printed subtotals
       can never disagree with the visible daily cells.
    4. A 'Balance Check' cell verifies (in Excel, live) that the grant
       columns add up to the Hours Worked total, flagging any mismatch.
    5. Hours logged under an unrecognized grant code are no longer silently
       dropped from the grant columns — they are totaled and flagged in a
       warning row so payroll can see exactly where a mismatch comes from.
    6. 'Actual Hours Worked' is now a formula pointing at the subtotal row
       instead of a separately computed number, guaranteeing agreement.

    SICK TIME (v3):
    7. Sick / paid-leave hours are broken out into a memo column plus a
       summary block, so the President can see them on the timesheet instead
       of only on the Additional Hours Report. Sick hours REMAIN in their
       grant column because sick time bills to the grant; the memo column is
       excluded from the Balance Check so it can never double-count. The
       column and summary only appear when the period contains sick time.
    """
    period_data = pd.read_json(io.StringIO(period_data_json), orient="records")
    wb = Workbook()
    ws = wb.active
    ws.title = "Time Sheet"
    ws.sheet_view.showGridLines  = True
    ws.print_options.gridLines   = True
    ws.page_setup.orientation    = 'landscape'
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    # 🖨️ Fit to ONE page WIDE, but let the height flow naturally. The old
    # fitToHeight = 1 forced Excel to shrink the font to squeeze BOTH
    # dimensions onto a single sheet, which is what made the printout tiny.
    ws.page_setup.fitToWidth   = 1
    ws.page_setup.fitToHeight  = 0
    ws.page_margins.left   = 0.3
    ws.page_margins.right  = 0.3
    ws.page_margins.top    = 0.4
    ws.page_margins.bottom = 0.4
    ws.print_title_rows = '7:9'     # repeat headers if it runs onto page 2
    S = _make_styles()
    # 🛠️ Numeric hygiene: coerce Hours ONCE so every sum below is trustworthy.
    if "Hours" in period_data.columns:
        period_data["Hours"] = pd.to_numeric(period_data["Hours"], errors="coerce").fillna(0.0)
    if "Date" in period_data.columns:
        period_data["ParsedDate"] = pd.to_datetime(period_data["Date"], errors='coerce').dt.date
    # ── SICK PRE-SCAN: decide whether the Sick memo column exists at all ────
    if not period_data.empty:
        period_data["_sick"] = period_data.apply(is_sick_entry, axis=1)
        sick_total = round(float(period_data.loc[period_data["_sick"], "Hours"].sum()), 2)
    else:
        period_data["_sick"] = False
        sick_total = 0.0
    has_sick    = sick_total > 0.009
    grant_headers, code_col_map = report_grants(period_data)
    last_grant_col = max(code_col_map.values())
    sick_col = last_grant_col + 1
    sick_grant_col = sick_col + 1
    last_col = sick_grant_col if has_sick else last_grant_col
    # Period-wide sick totals per grant code, for the footer summary.
    period_sick_by_grant = {}
    if has_sick:
        for _, _sr in period_data[period_data["_sick"]].iterrows():
            _c = str(_sr.get("Code", "")).strip().upper() or "(blank)"
            period_sick_by_grant[_c] = round(
                period_sick_by_grant.get(_c, 0.0) + safe_hours(_sr.get("Hours", 0.0)), 2)
    def _fmt_sick_grants(d):
        """'CARP 3.50 / TRICAP 2.00', or just 'CARP' when there's only one."""
        if not d:
            return ""
        if len(d) == 1:
            return next(iter(d))
        return " / ".join(f"{k} {v:.2f}" for k, v in sorted(d.items(), key=lambda kv: -kv[1]))
    def _fmt_sick_grants_totals(d):
        """Always shows hours per grant — used on the subtotal/summary rows."""
        return " / ".join(f"{k} {v:.2f}" for k, v in sorted(d.items(), key=lambda kv: -kv[1]))
    ws["A1"] = "BiWeekly Employee Time Sheet";  ws["A1"].font = S["title"]
    ws["A2"] = "Women of Colors";               ws["A2"].font = S["bold"]
    ws["A3"] = "Employee Details:";             ws["A3"].font = S["bold"]
    ws["D3"] = f"Name :  {instr}";              ws["D3"].font = S["regular"]
    ws["G3"] = "Email: payroll@yeoandyeo.com";  ws["G3"].font = S["regular"]
    ws["A4"] = "Manager Details:";              ws["A4"].font = S["bold"]
    ws["D4"] = f"Name: {supervisor_for(instr)}";    ws["D4"].font = S["regular"]
    ws["G4"] = "Fax: 989-793-0186";             ws["G4"].font = S["regular"]
    ws["A5"] = f"Period Start Date: {p_start.strftime('%m/%d/%Y')}"; ws["A5"].font = S["bold"]
    ws["E5"] = f"Period End Date:  {p_end.strftime('%m/%d/%Y')}";   ws["E5"].font = S["bold"]
    # Grant code columns — plus the Sick memo column when the period needs it.
    # Row 7 reads "Memo Only" above the Sick column so nobody mistakes it for
    # another grant. Row 9 labels the daily entries.
    for col_idx, text in enumerate(
            ["", "", "", "", "", "Total Hours"] + grant_headers
            + (["Memo Only"] if has_sick else []), 1):
        if text:
            c = ws.cell(row=7, column=col_idx, value=text)
            c.font = S["bold"]
            c.alignment = Alignment(horizontal="center", wrap_text=True)
            if text == "Memo Only":
                c.fill = S["sickfill"]
    if has_sick:
        # "Memo Only" spans BOTH memo columns so the banner reads correctly.
        ws.merge_cells(start_row=7, start_column=sick_col, end_row=7, end_column=sick_grant_col)
        ws.cell(row=7, column=sick_grant_col).fill = S["sickfill"]
    for col_idx, text in enumerate(
            ["", "Day", "Date", "Time In", "Time Out", "Hours Worked"] + grant_headers
            + (["Sick", "Sick Grant"] if has_sick else []), 1):
        if text:
            c = ws.cell(row=9, column=col_idx, value=text)
            c.font = S["bold"]
            c.alignment = Alignment(horizontal="center")
            if text in ("Sick", "Sick Grant"):
                c.fill = S["sickfill"]
    days_in_period = max(1, (p_end - p_start).days + 1)
    date_list      = [p_start + datetime.timedelta(days=x) for x in range(days_in_period)]
    r = 10
    first_data_row  = r
    unmapped_hours  = 0.0
    unmapped_codes  = set()
    sick_days       = []
    for idx, d in enumerate(date_list):
        if idx == 7:
            r += 1
        ws.cell(row=r, column=2, value=d.strftime("%A")).font        = S["regular"]
        ws.cell(row=r, column=3, value=d.strftime("%Y-%m-%d")).font = S["regular"]
        day_logs = period_data[period_data['ParsedDate'] == d] if "ParsedDate" in period_data.columns else pd.DataFrame()
        if not day_logs.empty:
            ws.cell(row=r, column=4, value=" / ".join(day_logs['Time In'].astype(str).tolist())).font  = S["regular"]
            ws.cell(row=r, column=5, value=" / ".join(day_logs['Time Out'].astype(str).tolist())).font = S["regular"]
            # 🛠️ Round the daily total so the cell holds a clean 2-decimal value
            ws.cell(row=r, column=6, value=round(float(day_logs['Hours'].sum()), 2)).font = S["regular"]

            for c_idx in range(7, last_col + 1):
                if c_idx == sick_grant_col:
                    continue          # text column — a 0 here would read as an error
                c = ws.cell(row=r, column=c_idx, value=0)
                c.font = S["regular"]; c.fill = S["shaded"]; c.border = S["thin"]
            day_sick = 0.0
            day_sick_by_grant = {}
            for _, rl in day_logs.iterrows():
                code = str(rl.get('Code', '')).strip().upper()
                hw   = safe_hours(rl.get('Hours', 0.0))
                # 🩹 Sick rows are echoed into the memo column FIRST, then fall
                # through to the grant column below — there is no 'continue'
                # here on purpose, because sick time bills to the grant.
                if has_sick and bool(rl.get('_sick', False)):
                    day_sick += hw
                    # Remember WHICH grant this sick time billed to. A single
                    # day can hold sick time against more than one grant
                    # (e.g. CARP in the morning, Tri-Cap in the afternoon),
                    # so this is a per-code tally, not a single label.
                    _sk = code if code else "(blank)"
                    day_sick_by_grant[_sk] = round(day_sick_by_grant.get(_sk, 0.0) + hw, 2)
                    prev_sick = ws.cell(row=r, column=sick_col).value or 0.0
                    sc = ws.cell(row=r, column=sick_col,
                                  value=round(float(prev_sick) + hw, 2))
                    sc.font = S["sick"]; sc.border = S["thin"]; sc.fill = S["sickfill"]
                if code in code_col_map:
                    ci  = code_col_map[code]
                    cv  = ws.cell(row=r, column=ci).value or 0.0
                    # 🛠️ Round after every accumulation to kill float drift
                    ac  = ws.cell(row=r, column=ci, value=round(float(cv) + hw, 2))
                    ac.font = S["regular"]; ac.border = S["thin"]
                    ac.fill = PatternFill(fill_type=None)
                elif hw > 0:
                    # 🛠️ Previously these hours vanished from the grant columns
                    # with no trace — the #1 cause of "totals don't add up".
                    unmapped_hours += hw
                    unmapped_codes.add(code if code else "(blank)")
            if day_sick > 0.009:
                _glabel = _fmt_sick_grants(day_sick_by_grant)
                gc = ws.cell(row=r, column=sick_grant_col, value=_glabel)
                gc.font = S["sick"]; gc.border = S["thin"]; gc.fill = S["sickfill"]
                gc.alignment = Alignment(horizontal="center")
                sick_days.append(f"{d.strftime('%m/%d')} {_glabel} ({day_sick:.2f})")
        else:
            for c_idx in range(4, last_col + 1):
                if c_idx == sick_grant_col:
                    continue          # text column — leave blank, not 0
                c = ws.cell(row=r, column=c_idx, value=0)
                c.font = S["regular"]; c.fill = S["shaded"]; c.border = S["thin"]
        r += 1
    last_data_row = r - 1
    # ── COLUMN SUBTOTALS ROW (live Excel SUM formulas) ──────────────────────
    subtotal_row = r
    lbl = ws.cell(row=subtotal_row, column=2, value="Column Subtotals:")
    lbl.font = S["bold"]; lbl.fill = S["subtotal"]
    ws.cell(row=subtotal_row, column=3).fill = S["subtotal"]
    ws.cell(row=subtotal_row, column=4).fill = S["subtotal"]
    ws.cell(row=subtotal_row, column=5).fill = S["subtotal"]
    for c_idx in range(6, last_col + 1):
        if c_idx == sick_grant_col:
            # Text column — SUM would print a meaningless 0. Show the
            # period-wide split instead, e.g. "CARP 9.00" or
            # "CARP 5.50 / TRICAP 3.50".
            gcell = ws.cell(row=subtotal_row, column=c_idx,
                            value=_fmt_sick_grants_totals(period_sick_by_grant))
            gcell.font = S["sick"]; gcell.fill = S["subtotal"]; gcell.border = S["thin"]
            gcell.alignment = Alignment(horizontal="center")
            continue
        col_letter = get_column_letter(c_idx)
        cell = ws.cell(
            row=subtotal_row, column=c_idx,
            value=f"=ROUND(SUM({col_letter}{first_data_row}:{col_letter}{last_data_row}),2)"
        )
        cell.font = S["bold"]; cell.fill = S["subtotal"]; cell.border = S["thin"]
        cell.number_format = "0.00"
    r += 1
    # ── BALANCE / VALIDATION CHECK ROW ──────────────────────────────────────
    # Verifies inside Excel itself that grant columns sum to the Hours
    # Worked column (F). If anyone edits the file later, the check stays live.
    # The Sick memo column is EXCLUDED on purpose — those hours are
    # already counted inside a grant column, so including it would double-count.
    bal_last  = get_column_letter(last_grant_col)
    check_row = r
    ws.cell(row=check_row, column=2, value="Grant Columns Total:").font = S["bold"]
    gtot = ws.cell(row=check_row, column=3,
                   value=f"=ROUND(SUM(G{subtotal_row}:{bal_last}{subtotal_row}),2)")
    gtot.font = S["bold"]; gtot.number_format = "0.00"
    _bc = ws.cell(row=check_row, column=5, value="Balance Check:")
    _bc.font = S["bold"]; _bc.alignment = Alignment(horizontal="right")
    chk = ws.cell(
        row=check_row, column=6,
        value=(
            f'=IF(ABS(F{subtotal_row}-SUM(G{subtotal_row}:{bal_last}{subtotal_row}))<0.02,'
            f'"GRANT TOTALS MATCH",'
            f'"MISMATCH: "&TEXT(F{subtotal_row}-SUM(G{subtotal_row}:{bal_last}{subtotal_row}),"0.00")&" hrs unaccounted")'
        )
    )
    chk.font = S["check_ok"]
    r += 1
    # ── SICK MEMO FOOTNOTE (only when the period contains sick time) ────────
    if has_sick:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=last_col)
        note = ws.cell(row=r, column=2, value=(
            "Sick hours are billed to the grant and are ALREADY INCLUDED in their grant "
            "column above. The Sick and Sick Grant columns are a memo breakout only, "
            "showing how much leave was taken and which grant it was charged to. They "
            "are not added to any total."))
        note.font = Font(name="Calibri", size=9, italic=True, color="B45309")
        note.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
        ws.row_dimensions[r].height = 26
        r += 1
    if "_repeat_copy" in period_data and period_data["_repeat_copy"].any():
        flagged = period_data.loc[period_data["_repeat_copy"], "ParsedDate"]
        days = ", ".join(sorted(set(flagged.astype(str))))
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=last_col)
        review = ws.cell(row=r, column=2, value=(
            f"PAYROLL REVIEW: Identical timestamped copies counted once on {days}. "
            "Verify against the original log before approval."))
        review.font = Font(name="Calibri", size=10, bold=True, color="B45309")
        review.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 40
        r += 1
    # ── UNMAPPED-CODE WARNING ROW (only appears when needed) ────────────────
    if unmapped_hours > 0.009:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=last_col)
        warn = ws.cell(
            row=r, column=2,
            value=(f"WARNING: {round(unmapped_hours, 2):.2f} hrs were logged under "
                   f"unrecognized grant code(s) [{', '.join(sorted(unmapped_codes))}] and are "
                   f"included in Hours Worked but NOT in any grant column. Correct these "
                   f"entries in the log to balance this timesheet.")
        )
        warn.font = Font(name="Calibri", size=10, bold=True, color="B45309")
        warn.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
        ws.row_dimensions[r].height = 26
        r += 1
    r += 1
    ws.cell(row=r, column=2, value="Total Target Hours:").font   = S["bold"]
    ws.cell(row=r, column=3, value=target_hours_for(instr)).font = S["bold"]
    r += 1
    ws.cell(row=r, column=2, value="Actual Hours Worked:").font = S["bold"]
    # 🛠️ These now reference the subtotal formula, so they can never disagree
    # with the daily grid above (the old version computed them separately).
    actual_c3 = ws.cell(row=r, column=3, value=f"=F{subtotal_row}")
    actual_c3.font = S["bold"]; actual_c3.number_format = "0.00"
    actual_c6 = ws.cell(row=r, column=6, value=f"=F{subtotal_row}")
    actual_c6.font = S["bold"]; actual_c6.number_format = "0.00"
    r += 1
    # ── SICK SUMMARY BLOCK (only when the period contains sick time) ────────
    # This is the President's line: total hours, how much of it was leave,
    # how much was actually worked, and exactly which days.
    if has_sick:
        sl = get_column_letter(sick_col)
        ws.cell(row=r, column=2, value=" of which Sick / Paid Leave:").font = S["sick"]
        sick_cell = ws.cell(row=r, column=3, value=f"={sl}{subtotal_row}")
        sick_cell.font = S["sick"]; sick_cell.number_format = "0.00"
        sick_cell.fill = S["sickfill"]
        _sd = ws.cell(row=r, column=5, value="Sick day(s):")
        _sd.font = S["bold"]; _sd.alignment = Alignment(horizontal="right")
        ws.cell(row=r, column=6, value=", ".join(sick_days)).font = S["small"]
        r += 1
        # Explicit per-grant answer: exactly which grant carried the sick time.
        ws.cell(row=r, column=2, value=" Sick billed to grant:").font = S["sick"]
        gsum = ws.cell(row=r, column=3, value=_fmt_sick_grants_totals(period_sick_by_grant))
        gsum.font = S["sick"]; gsum.fill = S["sickfill"]
        r += 1
        ws.cell(row=r, column=2, value=" Hours Actually Worked:").font = S["bold"]
        worked_cell = ws.cell(row=r, column=3,
                              value=f"=ROUND(F{subtotal_row}-{sl}{subtotal_row},2)")
        worked_cell.font = S["bold"]; worked_cell.number_format = "0.00"
        r += 1
    r += 2
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=last_col)
    cert = ws.cell(row=r, column=2, value="CLIENT: I CERTIFY THAT THE HOURS WORKED ON THIS TIME SLIP ARE CORRECT.")
    cert.font = S["bold"]
    cert.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[r].height = 24
    r += 2
    ws.cell(row=r, column=2, value="Employee Signature:").font = S["bold"]
    _sig = ws.cell(row=r, column=3, value=instr)
    _sig.font = S["cursive"]
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    _sig.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 26
    ws.cell(row=r, column=5, value="Date:").font                = S["bold"]
    ws.cell(row=r, column=6, value=today_str).font               = S["regular"]
    r += 2
    ws.cell(row=r, column=2, value="Manager Signature:").font   = S["bold"]
    ws.cell(row=r, column=5, value="Date:").font                = S["bold"]
    # ── COLUMN WIDTHS ───────────────────────────────────────────────────
    # 🖨️ Each column is sized for its JOB, not for the longest string that
    # happens to sit in it. Two rules drive everything:
    #   • A cell whose right-hand neighbour is OCCUPIED cannot overflow, so
    #     its column must be wide enough on its own (this is column B, which
    #     holds footer labels sitting beside values in C).
    #   • A cell whose neighbours are EMPTY overflows harmlessly, so it must
    #     NOT drive width (this is the long "Sick day(s):" list in F).
    # Anything that still doesn't fit is wrapped rather than widened.
    # Names can be long and hyphenated; let them wrap rather than clip.
    ws.merge_cells(start_row=3, start_column=4, end_row=3, end_column=6)
    ws.merge_cells(start_row=4, start_column=4, end_row=4, end_column=6)
    for _hr in (3, 4):
        ws.cell(row=_hr, column=4).alignment = Alignment(
            horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[_hr].height = 26
    ws.column_dimensions['A'].width = 2.5       # spacer
    ws.column_dimensions['C'].width = 12        # dates: "2026-07-20"
    ws.column_dimensions['D'].width = 11        # times (wrapped below)
    ws.column_dimensions['E'].width = 11
    ws.column_dimensions['F'].width = 14        # "Hours Worked"
    # Grant columns: header width + padding. Values are only ever "12.34".
    for _i, _h in enumerate(grant_headers):
        ws.column_dimensions[get_column_letter(7 + _i)].width = max(len(_h) + 2, 6)
    # Column B carries every footer label and CANNOT overflow into C, so it
    # is sized to its longest real label. Merged banner rows are excluded.
    _b_len = 0
    for _rr in range(6, r + 1):
        _v = ws.cell(row=_rr, column=2).value
        if not _v or str(_v).startswith("="):
            continue
        _s = str(_v)
        if ("CLIENT: I CERTIFY" in _s or "WARNING:" in _s or "ALREADY INCLUDED" in _s):
            continue
        _b_len = max(_b_len, len(_s))
    ws.column_dimensions['B'].width = min(max(_b_len + 1, 12), 30)
    # Multi-entry days produce "09:00 AM / 01:00 PM" — wrap instead of widen.
    for _rr in range(10, last_data_row + 1):
        for _cc in (4, 5):
            _c = ws.cell(row=_rr, column=_cc)
            if _c.value:
                _c.alignment = Alignment(horizontal="center", wrap_text=True)
    if has_sick:
        ws.column_dimensions[get_column_letter(sick_col)].width = 10
        # "CARP 2.00 / TRICAP 2.00" wraps to two lines rather than widening.
        ws.column_dimensions[get_column_letter(sick_grant_col)].width = 14
        for _rr in range(9, subtotal_row + 1):
            _c = ws.cell(row=_rr, column=sick_grant_col)
            if _c.value:
                _c.alignment = Alignment(horizontal="center", wrap_text=True)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
@st.cache_data(ttl=60)
def build_additional_bytes(instr, p_start, p_end, period_data_json):
    """Cached additional hours report generation."""
    period_data = pd.read_json(io.StringIO(period_data_json), orient="records")
    wb = Workbook()
    ws = wb.active
    ws.title = "Report Form"
    ws.sheet_view.showGridLines  = True
    ws.print_options.gridLines   = True
    ws.page_setup.orientation    = 'landscape'
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth  = 1
    ws.page_setup.fitToHeight = 1
    S = _make_styles()
    ws["A1"] = f"Additional Hours Report {fiscal_year_label(p_end)} - Due {p_start.strftime('%m/%d/%y')} - {p_end.strftime('%m/%d/%Y')}"
    ws["A1"].font = S["bold"]
    ws["A2"] = "Agency Name";               ws["A2"].font = S["bold"]
    ws["C2"] = "ADDITIONAL HOURS REPORT";   ws["C2"].font = S["bold"]
    for col_idx, h in enumerate(["Date","Staff Name","Category","Description","Time in minutes"], 1):
        c = ws.cell(row=3, column=col_idx, value=h)
        c.font = S["bold"]
        c.alignment = Alignment(horizontal="left")
    curr_row   = 4
    total_mins = 0
    for _, log in period_data.iterrows():
        # 🛠️ safe_minutes tolerates blank/NaN/text cells that previously
        # crashed report generation via int() or corrupted the total.
        mins = safe_minutes(log.get('Minutes', 0))
        ws.cell(row=curr_row, column=1, value=str(log.get('Date',''))).font         = S["regular"]
        ws.cell(row=curr_row, column=2, value=instr).font                             = S["regular"]
        ws.cell(row=curr_row, column=3, value=str(log.get('Category',''))).font    = S["regular"]
        ws.cell(row=curr_row, column=4, value=str(log.get('Description',''))).font = S["regular"]
        ws.cell(row=curr_row, column=5, value=mins).font                            = S["regular"]
        total_mins += mins
        curr_row   += 1
    ws.cell(row=curr_row, column=4, value="Total").font    = S["bold"]
    # 🛠️ Live Excel formula so the total always matches the listed rows
    total_cell = ws.cell(row=curr_row, column=5,
                         value=f"=SUM(E4:E{max(4, curr_row - 1)})" if curr_row > 4 else 0)
    total_cell.font = S["bold"]
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 3, 12)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
# =============================================================================
# SECTION 8: LOGIN / REGISTRATION PORTAL
# =============================================================================
existing_data    = fetch_timesheets()
account_registry = fetch_accounts()
if "user" in st.query_params and "logged_in" not in st.session_state:
    # ── SECURE AUTO-LOGIN: only honor the URL if its signature verifies ──
    _qp_user = st.query_params.get("user", "")
    _qp_exp  = st.query_params.get("exp",  "")
    _qp_role = st.query_params.get("role", "user")
    _qp_sig  = st.query_params.get("auth", "")
    if verify_login_token(_qp_user, _qp_exp, _qp_role, _qp_sig):
        st.session_state["logged_in"]        = True
        st.session_state["instructor_name"] = _qp_user
        st.session_state["is_admin"]        = (_qp_role == "admin")
    else:
        # Forged, tampered, or expired link — clear it and show the login page.
        st.query_params.clear()
if not st.session_state.get("logged_in"):
    render_woc_header()
    st.markdown("<h3 style='color: #7B2CBF; margin-bottom: 10px;'>🔐 Instructor Access Hub</h3>",
                unsafe_allow_html=True)
    portal_tab = st.radio(
        "Choose Action:",
        ["Sign In", "Create Custom Account / PIN", "Forgot PIN / Reset Option"],
        horizontal=True, label_visibility="collapsed"
    )
    col_portal, _ = st.columns([1.5, 2])
    with col_portal:
        # ── SIGN IN ──────────────────────────────────────────────────────────
        if portal_tab == "Sign In":
            with st.form("signin_panel"):
                login_name = st.text_input("Instructor Name:", placeholder="First & Last Name")
                login_pin  = st.text_input("Enter Personal PIN:", type="password",
                                             placeholder="Type your PIN")
                submit_login = st.form_submit_button("🔓 Log In")
                if submit_login:
                    cleaned_name  = login_name.strip()
                    matched_users = account_registry[
                        account_registry["Instructor Name"]
                            .astype(str).str.strip().str.lower() == cleaned_name.lower()
                    ]
                    if not matched_users.empty:
                        # 🛠️ SMART PIN CHECK: Safely handles stripped zeros from Google Sheets
                        # Resolved by newest Timestamp — re-registering is the
                        # PIN-reset path, so only the newest row is current.
                        _acct = latest_account_row(matched_users)
                        raw_correct_pin = str(_acct["PIN"]).strip()

                        # Clean up pandas float conversion if it happened
                        if raw_correct_pin.endswith('.0'):
                            raw_correct_pin = raw_correct_pin[:-2]

                        entered_pin = login_pin.strip()
                        is_match = False

                        # 1. First check exact string match
                        if entered_pin == raw_correct_pin:
                            is_match = True

                        # 2. Second check mathematical match (allows "0528" to match "528")
                        if not is_match:
                            try:
                                if int(entered_pin) == int(float(raw_correct_pin)):
                                    is_match = True
                            except ValueError:
                                pass

                        # 3. Third check string zero-strip match (fallback)
                        if not is_match:
                            if entered_pin.lstrip('0') == raw_correct_pin.lstrip('0') and len(entered_pin.lstrip('0')) > 0:
                                is_match = True
                        if is_match:
                            st.session_state["logged_in"]        = True
                            st.session_state["instructor_name"] = cleaned_name
                            st.session_state["is_admin"]        = False
                            set_login_query_params(cleaned_name, is_admin=False)
                            st.rerun()
                        else:
                            st.error("Authentication Error: Invalid PIN for this profile.")
                    else:
                        master_pw = st.secrets.get("admin", {}).get("master_password", "")
                        if master_pw and login_pin.strip() == master_pw:
                            st.session_state["logged_in"]        = True
                            st.session_state["instructor_name"] = cleaned_name
                            st.session_state["is_admin"]        = True
                            set_login_query_params(cleaned_name, is_admin=True)
                            st.rerun()
                        else:
                            st.error(f"Profile Not Found: '{cleaned_name}' is not registered yet.")
        # ── REGISTRATION ────────────────────────────────────────────────
        elif portal_tab == "Create Custom Account / PIN":
            st.info("💡 Setting up your profile connects your name to a custom passcode.")
            with st.form("registration_panel"):
                reg_name  = st.text_input("Full Instructor Name:", placeholder="First and Last Name")
                reg_email = st.text_input("Email Address:",         placeholder="username@domain.com")
                reg_pin   = st.text_input("Create 4-to-6 Digit PIN:", type="password",
                                          placeholder="Choose your passcode")
                submit_reg = st.form_submit_button("📝 Register Account")
                if submit_reg:
                    if not reg_name.strip() or not reg_email.strip() or not reg_pin.strip():
                        st.error("Validation Error: All fields are required.")
                    else:
                        acc_data = {
                            "entry.576544689":  reg_name.strip(),
                            "entry.836662014":  reg_email.strip(),
                            "entry.2099667226": reg_pin.strip()
                        }
                        with st.spinner("Creating your secure profile..."):
                            try:
                                res = requests.post(REGISTRATION_FORM_URL, data=acc_data, timeout=10)
                                if res.ok:
                                    # 🛠️ CACHE CLEAR: Forces the app to download the new PIN instantly
                                    fetch_accounts.clear()
                                    st.success("Account created! Switch to 'Sign In' to enter.")
                                else:
                                    st.error(f"Database Error (Code {res.status_code}).")
                            except Exception as e:
                                st.error(f"Network Connection Failed: {e}")
        # ── PIN RECOVERY ──────────────────────────────────────────────────────
        elif portal_tab == "Forgot PIN / Reset Option":
            with st.form("recovery_panel"):
                recover_email   = st.text_input("Registered Email:", placeholder="username@domain.com")
                submit_recovery = st.form_submit_button("🔍 Retrieve Access Passcode")
                if submit_recovery:
                    matched_emails = account_registry[
                        account_registry["Email Address"].astype(str).str.strip().str.lower()
                        == recover_email.strip().lower()
                    ]
                    if not matched_emails.empty:
                        # Newest registration wins — otherwise recovery can
                        # email a PIN that no longer works.
                        user_account = latest_account_row(matched_emails)
                        found_name   = user_account["Instructor Name"]

                        # Clean up PIN formatting for the email
                        found_pin = str(user_account["PIN"]).strip()
                        if found_pin.endswith('.0'):
                            found_pin = found_pin[:-2]

                        with st.spinner("Dispatching secure recovery instructions..."):
                            status, _ = send_pin_email(recover_email.strip(), found_name, found_pin)

                        if status:
                            st.success(f"📬 Recovery instructions sent to {recover_email.strip()}.")
                        else:
                            st.error("⚠️ The automated email system is currently offline. Please contact the Payroll Administrator directly to recover your PIN.")
                    else:
                        st.error("That email is not in our registry.")
    st.stop()
# =============================================================================
# SECTION 9: TIMEZONE-AWARE TODAY  (America/Detroit = Saginaw, MI)
# =============================================================================
TODAY = datetime.datetime.now(zoneinfo.ZoneInfo("America/Detroit")).date()
# =============================================================================
# SECTION 10: AUTHENTICATED SESSION HEADER
# =============================================================================
render_woc_header()
instructor_input = st.session_state["instructor_name"]
is_admin         = st.session_state.get("is_admin", False)
# Trigger Success Toast after a page refresh
if "toast_message" in st.session_state:
    st.toast(st.session_state["toast_message"], icon="🎉")
    del st.session_state["toast_message"]
col_user1, col_user2 = st.columns([3, 1])
with col_user1:
    admin_badge = '<span class="admin-badge">ADMIN</span>' if is_admin else ""
    st.markdown(f"#### Welcome back, **{instructor_input}**! 👋 {admin_badge}", unsafe_allow_html=True)
with col_user2:
    if st.button("🚪 Log Out / Clear Session", use_container_width=True):
        # Cancel this browser's stay-logged-in link BEFORE clearing it, so a
        # copied or bookmarked copy of the URL stops working too.
        revoke_login_token(st.query_params.get("auth", ""), st.query_params.get("exp", ""))
        st.session_state.clear()
        st.query_params.clear()
        st.rerun()
# =============================================================================
# SECTION 10.5: ONE-TIME "EDIT YOUR TIME CARD" WALKTHROUGH
# =============================================================================
# Pops up ONCE per staff member, the first time they log in after this update.
# They can walk through it (4 short steps) or skip it; either way it is noted
# in the Sheet (see split_notice_rows) and never opens by itself again. The
# "❓ How to edit my time card" button above the edit section replays it any
# time. Admin (master-password) sessions don't get it.
TOUR_STEPS = [
    ("✨ New: you can fix your own time card",
     """<p class="tour-lead">Logged the wrong time or the wrong activity? You can now
     <strong>edit or delete your own entries</strong> right here in the app — no more
     waiting on a correction request for a simple fix.</p>
     <div class="tour-card">⏱️ <strong>Take the 1-minute walkthrough.</strong><br>
     It shows you exactly where to tap, so you're ready the next time something
     needs fixing.</div>"""),
    ("Step 1 of 3 — Find the edit section",
     """<p>Scroll down past your <strong>Review Period History</strong> table. Right under
     it is a new section:</p>
     <div class="tour-mock"><div class="tour-mock-h">✏️ Edit or Delete an Entry</div>
     <div class="tour-mock-row">›&nbsp; Logged something wrong? Fix your own entry here.</div></div>
     <p>Tap that bar to open it. It shows up once you have at least one entry in the
     pay period you're viewing.</p>"""),
    ("Step 2 of 3 — Pick the entry and fix it",
     """<p><strong>1.</strong> Choose the entry under <em>Which entry?</em><br>
     <strong>2.</strong> Leave <em>Edit this entry</em> selected.<br>
     <strong>3.</strong> Change the date, Time In, Time Out, Activity or Grant.<br>
     <strong>4.</strong> Tap <span class="tour-btn">💾 Save Changes</span></p>
     <div class="tour-card">Your hours and totals update right away. The app still blocks
     duplicate and overlapping times, just like when you log a new entry.</div>"""),
    ("Step 3 of 3 — Deleting, and locked entries",
     f"""<p><strong>To remove an entry:</strong> pick it, choose <em>Delete this entry</em>,
     tick <em>Yes, delete this entry</em>, then tap
     <span class="tour-btn tour-btn-plain">🗑️ Delete Entry</span></p>
     <div class="tour-card">🔒 <strong>Entries lock {EDIT_GRACE_DAYS} days after their pay
     period ends.</strong> After that, use <em>📨 Request a Correction</em> just below and
     the payroll admin will make the change.</div>
     <p class="tour-foot">Need this again? Tap <strong>❓ How to edit my time card</strong>
     above the edit section any time.</p>"""),
]
TOUR_CSS = """<style>
.tour-lead { font-size: 16px; line-height: 1.5; }
.tour-card { background: #F3E8FF; border-left: 4px solid #7B2CBF; border-radius: 6px;
             padding: 10px 14px; margin: 10px 0; font-size: 14.5px; line-height: 1.45; color: #2b1a3d; }
.tour-mock { border: 1px solid #ddd; border-radius: 10px; padding: 10px 12px; margin: 10px 0; background: #fff; color: #222; }
.tour-mock-h { font-weight: 700; font-size: 16px; margin-bottom: 8px; }
.tour-mock-row { border: 1px solid #ddd; border-radius: 8px; padding: 8px 10px; font-size: 13.5px; }
.tour-btn { display: inline-block; background: #C8102E; color: #fff; border-radius: 6px;
            padding: 1px 9px; font-size: 13.5px; font-weight: 600; white-space: nowrap; }
.tour-btn-plain { background: #fff; color: #222; border: 1px solid #ccc; }
.tour-dots { text-align: center; letter-spacing: 6px; color: #C9A7EB; font-size: 13px; margin: 2px 0 6px 0; }
.tour-dots b { color: #7B2CBF; }
.tour-foot { font-size: 13.5px; color: #666; }
</style>"""
def _tour_already_recorded():
    return (instructor_input.strip().lower(), TOUR_ID) in fetch_tour_viewers()
def _tour_close(outcome):
    """Close the walkthrough and remember it so it never auto-opens again."""
    st.session_state["tour_done"] = True
    st.session_state["tour_open"] = False
    st.session_state["tour_step"] = 0
    if not _tour_already_recorded():
        ok, _ = post_log_row(TODAY, instructor_input, "12:00 AM", "12:00 AM",
                             "(app notice)", "WOC", "Other",
                             f"[[SEEN {TOUR_ID}]] {outcome}", 0, 0)
        if ok:
            clear_timesheet_cache()
    if outcome == "skipped":
        st.session_state["toast_message"] = (
            "No problem! Tap “❓ How to edit my time card” above the edit "
            "section whenever you want the walkthrough.")
    st.rerun()
def _tour_body():
    last = len(TOUR_STEPS) - 1
    step = min(max(int(st.session_state.get("tour_step", 0)), 0), last)
    title, body = TOUR_STEPS[step]
    dots = "".join("<b>●</b>" if i == step else "○" for i in range(len(TOUR_STEPS)))
    st.markdown(f'{TOUR_CSS}<div class="tour-dots">{dots}</div>', unsafe_allow_html=True)
    st.markdown(f"#### {title}")
    st.markdown(body, unsafe_allow_html=True)
    left, right = st.columns(2)
    if step == 0:
        if left.button("Skip for now", key="tour_skip", use_container_width=True):
            _tour_close("skipped")
        if right.button("Show me how →", key="tour_start", type="primary",
                        use_container_width=True):
            st.session_state["tour_step"] = 1
            st.rerun(scope="fragment") if _TOUR_IS_DIALOG else st.rerun()
    else:
        if left.button("← Back", key=f"tour_back_{step}", use_container_width=True):
            st.session_state["tour_step"] = step - 1
            st.rerun(scope="fragment") if _TOUR_IS_DIALOG else st.rerun()
        if step < last:
            if right.button("Next →", key=f"tour_next_{step}", type="primary",
                            use_container_width=True):
                st.session_state["tour_step"] = step + 1
                st.rerun(scope="fragment") if _TOUR_IS_DIALOG else st.rerun()
        else:
            if right.button("✅ Got it", key="tour_finish", type="primary",
                            use_container_width=True):
                _tour_close("finished")
# Older Streamlit versions have no pop-up dialog; there the walkthrough shows
# as a box at the top of the page instead.
_dialog_api      = getattr(st, "dialog", None) or getattr(st, "experimental_dialog", None)
_TOUR_IS_DIALOG  = _dialog_api is not None
if _TOUR_IS_DIALOG:
    @_dialog_api("Editing your time card")
    def show_edit_tour():
        _tour_body()
else:
    def show_edit_tour():
        with st.container(border=True):
            _tour_body()
if not is_admin:
    if "tour_open" not in st.session_state:
        # First page load of this login: open it only if they've never seen it.
        st.session_state["tour_open"] = not _tour_already_recorded()
        st.session_state["tour_step"] = 0
    if st.session_state["tour_open"] and not st.session_state.get("tour_done"):
        if _TOUR_IS_DIALOG:
            # Closing the pop-up with the ✕ sends nothing back to the app, so
            # lower the flag now: it then stays closed for the rest of this
            # visit instead of re-opening on every click. (It was neither
            # finished nor skipped, so it is offered once more at next login.)
            st.session_state["tour_open"] = False
        show_edit_tour()
# =============================================================================
# SECTION 11: PAY PERIOD NAVIGATION
# =============================================================================
if "period_offset" not in st.session_state:
    st.session_state.period_offset = 0
ANCHOR_DATE        = datetime.date(2026, 5, 24)
days_since_anchor = (TODAY - ANCHOR_DATE).days
completed_periods = days_since_anchor // 14
active_period_index = completed_periods + st.session_state.period_offset
auto_period_start   = ANCHOR_DATE + datetime.timedelta(days=active_period_index * 14)
auto_period_end     = auto_period_start + datetime.timedelta(days=13)
st.subheader("🗓️ Pay Period Review Settings")
col_nav1, col_nav2, col_nav3 = st.columns([1, 2, 1])
with col_nav1:
    if st.button("⬅️ Previous", use_container_width=True, key="nav_prev"):
        st.session_state.period_offset -= 1
        st.rerun()
with col_nav2:
    col_date, col_reset = st.columns([2, 1])
    with col_date:
        st.markdown(
            f"<h4 style='text-align:center;margin-top:5px;color:#7B2CBF;'>"
            f"{auto_period_start.strftime('%b %d')} — {auto_period_end.strftime('%b %d, %Y')}"
            f"</h4>", unsafe_allow_html=True
        )
    with col_reset:
        if st.session_state.period_offset != 0:
            if st.button("🔄 Current", use_container_width=True, help="Jump back to the active pay period"):
                st.session_state.period_offset = 0
                st.rerun()
with col_nav3:
    if st.button("Next ➡️", use_container_width=True, key="nav_next"):
        st.session_state.period_offset += 1
        st.rerun()
col_p1, col_p2 = st.columns(2)
with col_p1:
    pay_period_start = st.date_input("Start Date (editable override)", value=auto_period_start)
with col_p2:
    pay_period_end   = st.date_input("End Date (editable override)",    value=auto_period_end)
if pay_period_start != auto_period_start or pay_period_end != auto_period_end:
    st.info("ℹ️ Manual date override active. Use nav buttons to return to automatic mode.")
st.markdown("---")
# =============================================================================
# SECTION 12: FILTER DATA
# =============================================================================
total_database_records = 0
current_period_df      = pd.DataFrame()
running_hours          = 0.0
running_minutes        = 0
all_instructors_df     = pd.DataFrame()
last_time_in_str       = None   # user's most recently logged Time In (for smart defaults)
last_time_out_str      = None   # user's most recently logged Time Out
if not existing_data.empty and "Instructor Name" in existing_data.columns:
    all_instructors_df = existing_data.copy()
    if "Date" in all_instructors_df.columns:
        all_instructors_df["ParsedDate"] = pd.to_datetime(all_instructors_df["Date"], errors='coerce').dt.date
        all_instructors_df = all_instructors_df.dropna(subset=["ParsedDate"])
    if instructor_input.strip():
        user_filtered_df = all_instructors_df[
            all_instructors_df["Instructor Name"].astype(str).str.strip().str.lower() == instructor_input.strip().lower()
        ].copy()
        if not user_filtered_df.empty:
            # ── SMART TIME DEFAULTS: remember the user's most recent entry ──
            # Sorted by the Sheet's Timestamp when parseable; otherwise sheet
            # order (newest rows last) is already a good proxy for recency.
            _recent = user_filtered_df.copy()
            if "Timestamp" in _recent.columns:
                _recent["_ts"] = pd.to_datetime(_recent["Timestamp"], errors="coerce")
                _recent = _recent.sort_values("_ts", na_position="first")
            _last_row = _recent.iloc[-1]
            last_time_in_str  = str(_last_row.get("Time In", "")).strip()
            last_time_out_str = str(_last_row.get("Time Out", "")).strip()
            current_period_df = user_filtered_df[
                (user_filtered_df["ParsedDate"] >= pay_period_start) &
                (user_filtered_df["ParsedDate"] <= pay_period_end)
            ].sort_values(by="ParsedDate", ascending=True)
            total_database_records = len(user_filtered_df)
            # 🛠️ pd.to_numeric replaces astype(float)/astype(int), which crashed
            # the whole page whenever the Sheet contained a blank or text cell.
            if 'Hours' in current_period_df.columns:
                running_hours = round(float(pd.to_numeric(current_period_df['Hours'], errors='coerce').fillna(0).sum()), 2)
            if 'Minutes' in current_period_df.columns:
                running_minutes = int(pd.to_numeric(current_period_df['Minutes'], errors='coerce').fillna(0).sum())
# =============================================================================
# SECTION 13: PERSISTENT HOURS BAR
# =============================================================================
hhmm = hours_to_hhmm(running_hours)
period_label = f"{pay_period_start.strftime('%b %d')} – {pay_period_end.strftime('%b %d, %Y')}"
st.markdown(f"""
<div class="hours-bar">
    <div class="metric">
        <div class="val">{running_hours:.2f}</div>
        <div class="lbl">Hours This Period</div>
    </div>
    <div class="divider"></div>
    <div class="metric">
        <div class="val">{hhmm}</div>
        <div class="lbl">HH:MM Format</div>
    </div>
    <div class="divider"></div>
    <div class="metric">
        <div class="val">{running_minutes}</div>
        <div class="lbl">Total Minutes</div>
    </div>
    <div class="divider"></div>
    <div class="metric">
        <div class="val">{len(current_period_df)}</div>
        <div class="lbl">Entries Logged</div>
    </div>
    <div class="period-label">📅 {period_label}</div>
</div>
""", unsafe_allow_html=True)
# =============================================================================
# SECTION 14: ACTIVITY STRUCTURE — Activity + Grant/Program two-step picker
# =============================================================================
# Each activity lists the grant/program choices staff can bill it to.
# Single-choice activities auto-lock the second dropdown, so nothing can be
# miscoded. The saved Activity string stays "Activity - Grant" for multi-grant
# activities and just the activity name for single-grant ones, keeping old
# sheet history consistent.
ACTIVITY_STRUCTURE = {
    "Botvin Life Skills Training":            ["NOFA"],
    "Botvin/Tricap":                          ["Tri-Cap"],
    "Carp / MHEF":                            ["CARP"],
    "Events":                                 ["NOFA", "WOC", "Tri-Cap", "CARP", "MDHHS", "BWell"],
    "Office Admin":                           ["NOFA", "CARP", "MDHHS", "BWell"],
    "PFL (Training/Data Entry)":              ["NOFA"],
    "PFL Instructor Training (Tri-Cap)":      ["Tri-Cap"],
    "Prevention Team Meeting":                ["NOFA"],
    "Sick":                                   ["NOFA", "CARP", "MDHHS", "BWell"],
    "Training":                               ["NOFA", "Botvin", "PFL", "CARP", "MDHHS", "BWell"],
    "WOC Facility Maintenance":               ["WOC", "MDHHS", "BWell"],
    "WOC IT Support":                         ["WOC", "MDHHS", "BWell"],
}
# ── SCHOOL SITES ────────────────────────────────────────────────────────────
# Each school the program serves gets its own activity, named
# "<Program> (<School>)", so the school shows on the history table, both Excel
# reports and the Sheet without adding a new Form question or column.
#
# TO ADD A SCHOOL: add one line below — school name, program, grant. The
# grant must be a choice that GRANT_TO_CODE knows (NOFA, Tri-Cap, CARP,
# MDHHS, BWell, WOC). The activity appears in every dropdown automatically and
# the grant is locked, so staff can't bill it to the wrong code.
#
# ⚠️ Don't rename a school once people have logged time to it: old entries
# keep the old name, and the edit screen will ask them to re-pick the activity.
# To retire a school, delete its line — past entries still count normally.
SCHOOL_PROGRAMS = [
    # (school,              program,  grant)
    ("Bridgeport HS",        "Botvin", "NOFA"),
    ("Saginaw Middle",       "Botvin", "NOFA"),
    ("Saginaw United HS",    "PFL",    "NOFA"),   # PFL = Prime For Life
]
for _school, _program, _grant in SCHOOL_PROGRAMS:
    ACTIVITY_STRUCTURE[f"{_program} ({_school})"] = [_grant]
# Maps every possible grant/program choice to its official funding code
GRANT_TO_CODE = {
    "NOFA":        "NOFA",
    "HF or CARP":  "CARP",   # legacy alias — kept so older saved values still map correctly
    "CARP":        "CARP",
    "MDHHS":       "MDHHS",
    "BWell":       "BWELL",
    "BeWell":      "BWELL",  # legacy alias — BeWell was renamed BWell
    "Botvin":      "NOFA",   # Training - Botvin bills to NOFA
    "PFL":         "NOFA",   # Training - PFL bills to NOFA
    "Tri-Cap":     "TRICAP",
    "WOC":         "WOC",
}
def build_entry_fields(activity, grant):
    """Reject stale selections instead of charging a different grant."""
    grants = ACTIVITY_STRUCTURE.get(activity, ())
    if grant not in grants or grant not in GRANT_TO_CODE:
        st.error("That activity or grant is no longer available. Please select again.")
        st.stop()
    if len(grants) == 1:
        activity_label = activity                             # e.g. "Prevention Team Meeting"
    else:
        activity_label = f"{activity} - {grant}"       # e.g. "Sick - MDHHS", "Training - Botvin"
    code = GRANT_TO_CODE[grant]
    return {
        "activity":    activity_label,
        "code":        code,
        "category":    "Other",
        "description": activity_label,
    }
def generate_time_slots():
    slots = []
    for period in ["AM", "PM"]:
        for hour in range(1, 13):
            for minute in ["00", "15", "30", "45"]:
                slots.append(f"{hour:02d}:{minute} {period}")
    return slots
time_dropdown_options = generate_time_slots()
# =============================================================================
# SECTION 15: DAILY LOG ENTRY FORM
# =============================================================================
# NOTE: This no longer uses st.form. Dependent dropdowns (Grant options change
# based on Activity) don't rerender inside a form, so the widgets live directly
# on the page. Streamlit reruns on each selection, keeping the pair in sync.
st.subheader("⏳ Log Daily Activity")
entry_col1, entry_col2, entry_col3 = st.columns(3)
with entry_col1:
    default_date = TODAY if auto_period_start <= TODAY <= auto_period_end else auto_period_start
    entry_date   = st.date_input(
        "Date Worked", value=default_date,
        min_value=pay_period_start - datetime.timedelta(days=365),
        max_value=pay_period_end   + datetime.timedelta(days=365),
        key="entry_date"
    )
with entry_col2:
    # ── SMART DEFAULTS: preselect the user's last-used times ──
    # Falls back to the original defaults (09:45 AM / 11:30 AM) for new
    # users or if a stored time doesn't match a 15-minute dropdown slot.
    def _slot_index(slot_str, fallback):
        try:
            return time_dropdown_options.index(slot_str)
        except (ValueError, TypeError):
            return fallback
    default_in_idx  = _slot_index(last_time_in_str,  67) if last_time_in_str  else 67
    default_out_idx = _slot_index(last_time_out_str, 74) if last_time_out_str else 74
    time_in_str  = st.selectbox("Time In",  options=time_dropdown_options,
                                index=default_in_idx, key="entry_time_in",
                                help="Defaults to the times from your most recent entry.")
with entry_col3:
    time_out_str = st.selectbox("Time Out", options=time_dropdown_options,
                                index=default_out_idx, key="entry_time_out",
                                help="Defaults to the times from your most recent entry.")
entry_col4, entry_col5 = st.columns(2)
with entry_col4:
    activity_selected = st.selectbox(
        "Activity", sorted(ACTIVITY_STRUCTURE.keys()), key="entry_activity"
    )
with entry_col5:
    grant_options  = ACTIVITY_STRUCTURE[activity_selected]
    grant_selected = st.selectbox(
        "Grant / Program", grant_options, key="entry_grant",
        disabled=(len(grant_options) == 1),
        help="Which grant this time bills to. Locked when the activity only has one funding source."
    )
add_btn = st.button("➕ Save Entry to Log", type="primary")
if add_btn:
    start_time_dt = datetime.datetime.strptime(f"{entry_date} {time_in_str}",  "%Y-%m-%d %I:%M %p")
    end_time_dt   = datetime.datetime.strptime(f"{entry_date} {time_out_str}", "%Y-%m-%d %I:%M %p")
    if end_time_dt <= start_time_dt:
        st.error("Validation Error: 'Time Out' must occur after 'Time In'.")
    else:
        is_dup = check_duplicate(entry_date, time_in_str, time_out_str, instructor_input, all_instructors_df)
        overlaps = [] if is_dup else check_overlap(
            entry_date, start_time_dt, end_time_dt, instructor_input, all_instructors_df
        )
        if is_dup:
            st.markdown(
                '<div class="dup-warning">⚠️ <strong>Duplicate Detected:</strong> An entry with '
                'the same date, time in, and time out already exists in your log. '
                'Submission blocked to prevent double-counting.</div>',
                unsafe_allow_html=True
            )
        elif overlaps:
            st.markdown(
                '<div class="dup-warning">⚠️ <strong>Time Overlap Detected:</strong> This entry '
                f'({time_in_str} – {time_out_str}) overlaps time you already logged on '
                f'{entry_date.strftime("%m/%d/%Y")}: <strong>{" • ".join(overlaps)}</strong>. '
                'Submission blocked to prevent double-counting. Adjust the times so they '
                'don\'t overlap — back-to-back entries (one ending exactly when the next '
                'begins) are fine.</div>',
                unsafe_allow_html=True
            )
        else:
            duration_minutes = int((end_time_dt - start_time_dt).total_seconds() / 60)
            duration_hours   = round(duration_minutes / 60, 2)
            entry_fields     = build_entry_fields(activity_selected, grant_selected)
            with st.spinner("Checking the latest entries and saving..."):
                ok, error = post_log_row(
                    entry_date, instructor_input, time_in_str, time_out_str,
                    entry_fields["activity"], entry_fields["code"],
                    entry_fields["category"], entry_fields["description"],
                    duration_minutes, duration_hours)
                if ok:
                    st.session_state["toast_message"] = f"Entry saved! {entry_fields['activity']} — {hours_to_hhmm(duration_hours)} logged."
                    time.sleep(1)
                    st.rerun()
                else:
                    st.error(error)
# =============================================================================
# SECTION 16: HISTORY REVIEW & COLOR-CODED TABLE
# =============================================================================
st.markdown("---")
st.subheader("📊 Review Period History")
if total_database_records > 0:
    if not current_period_df.empty:
        st.success(f"🔍 Found {len(current_period_df)} entries for this pay period.")
        col_history_table, col_history_stats = st.columns([3, 1])
        with col_history_table:
            rows_html = ""
            for _, row in current_period_df.iterrows():
                code     = str(row.get('Code', '')).strip()
                hrs_raw  = safe_hours(row.get('Hours', 0))
                hrs_disp = f"{hrs_raw:.2f} ({hours_to_hhmm(hrs_raw)})"
                badge    = code_badge(code)
                rows_html += f"""
                <tr>
                    <td style="padding:6px 10px;border-bottom:1px solid #f0f0f0;">{row.get('Date','')}</td>
                    <td style="padding:6px 10px;border-bottom:1px solid #f0f0f0;">{row.get('Time In','')}</td>
                    <td style="padding:6px 10px;border-bottom:1px solid #f0f0f0;">{row.get('Time Out','')}</td>
                    <td class="act" style="padding:6px 10px;border-bottom:1px solid #f0f0f0;max-width:200px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">{row.get('Activity','')}</td>
                    <td style="padding:6px 10px;border-bottom:1px solid #f0f0f0;text-align:center;">{badge}</td>
                    <td style="padding:6px 10px;border-bottom:1px solid #f0f0f0;text-align:right;font-weight:600;">{hrs_disp}</td>
                </tr>"""
            table_html = f"""
            <div style="overflow-x:auto;">
            <table class="woc-table" style="width:100%;border-collapse:collapse;font-size:14px;font-family:'Calibri',sans-serif;">
                <thead>
                    <tr style="background:#7B2CBF;color:white;">
                        <th style="padding:8px 10px;text-align:left;">Date</th>
                        <th style="padding:8px 10px;text-align:left;">Time In</th>
                        <th style="padding:8px 10px;text-align:left;">Time Out</th>
                        <th style="padding:8px 10px;text-align:left;">Activity</th>
                        <th style="padding:8px 10px;text-align:center;">Code</th>
                        <th style="padding:8px 10px;text-align:right;">Hours</th>
                    </tr>
                </thead>
                <tbody>{rows_html}</tbody>
            </table>
            </div>"""
            st.markdown(table_html, unsafe_allow_html=True)
        with col_history_stats:
            st.metric("Total Hours",    f"{running_hours:.2f} hrs")
            st.metric("HH:MM Format",  hours_to_hhmm(running_hours))
            st.metric("Total Minutes", f"{running_minutes} mins")
            st.metric("Entries",        len(current_period_df))
            if "Code" in current_period_df.columns and "Hours" in current_period_df.columns:
                st.markdown("**Hours by Code:**")
                code_summary = (current_period_df.groupby("Code")["Hours"]
                                .apply(lambda x: pd.to_numeric(x, errors='coerce').fillna(0).sum())
                                .reset_index())
                for _, cs_row in code_summary.iterrows():
                    c   = str(cs_row["Code"])
                    h   = round(float(cs_row["Hours"]), 2)
                    bdg = code_badge(c)
                    st.markdown(f'{bdg} &nbsp; <strong>{h:.2f} hrs</strong> ({hours_to_hhmm(h)})', unsafe_allow_html=True)
        # =============================================================================
        # SECTION 16.5: ENTRY CORRECTION REQUESTS
        # =============================================================================
        # Entries are written to the Google Sheet via a Google Form, which the
        # app cannot edit or delete directly. This workflow lets staff flag a
        # mistake themselves: they pick the entry, describe the fix, and the
        # payroll admin gets an email with everything needed to locate and
        # correct the exact row in the Sheet. The app picks up the change
        # automatically within 60 seconds of the Sheet being edited.
        # =============================================================================
        # SECTION 16.4: SELF-SERVICE EDIT / DELETE
        # =============================================================================
        # Staff fix their own entries here while the pay period is still open
        # (see EDIT_GRACE_DAYS). Nothing in the Sheet is overwritten: an edit
        # appends a replacement row and a delete appends a zero-hour row — see
        # apply_edit_log() for how those are read back. Locked entries fall
        # through to the correction request below.
        st.markdown("### ✏️ Edit or Delete an Entry")
        if not is_admin and st.button("❓ How to edit my time card", key="tour_replay"):
            st.session_state["tour_done"] = False
            st.session_state["tour_step"] = 1     # replay starts at the first how-to step
            st.session_state["tour_open"] = True
            st.rerun()
        with st.expander("Logged something wrong? Fix your own entry here."):
            ed_df = current_period_df.reset_index(drop=True)
            if "Timestamp" not in ed_df.columns:
                st.info("Editing is unavailable because the Sheet has no Timestamp "
                        "column. Use the correction request below instead.")
            else:
                ed_labels = [
                    f"{row.get('Date','')}  |  {row.get('Time In','')} – {row.get('Time Out','')}  |  "
                    f"{row.get('Activity','')}  |  {safe_hours(row.get('Hours',0)):.2f} hrs"
                    for _, row in ed_df.iterrows()
                ]
                ed_idx = st.selectbox(
                    "Which entry?", options=range(len(ed_labels)),
                    format_func=lambda i: ed_labels[i], key="edit_entry_idx"
                )
                ed_row   = ed_df.iloc[ed_idx]
                ed_ts    = str(ed_row.get("Timestamp", "")).strip()
                ed_date0 = ed_row["ParsedDate"]
                ed_in0   = str(ed_row.get("Time In", "")).strip()
                ed_out0  = str(ed_row.get("Time Out", "")).strip()
                ed_act0  = str(ed_row.get("Activity", "")).strip()
                if not ed_ts or ed_ts.lower() == "nan":
                    st.info("This entry has no Sheet timestamp, so it can't be edited "
                            "here. Use the correction request below instead.")
                elif str(ed_row.get("Code", "")).strip().upper() in RETIRED_CODES:
                    st.info("This grant is no longer active. Please request a correction below.")
                elif not entry_is_editable(ed_date0, TODAY, ANCHOR_DATE):
                    st.info("🔒 This entry's pay period has closed, so it is locked. "
                            "Use the correction request below and the payroll admin "
                            "will apply the change.")
                else:
                    # Keys carry the entry's ID so the fields re-fill when a
                    # different entry is picked.
                    _k = hashlib.sha256(ed_ts.encode()).hexdigest()[:8]
                    ed_mode = st.radio(
                        "What do you want to do?",
                        ["Edit this entry", "Delete this entry"],
                        horizontal=True, key=f"edit_mode_{_k}"
                    )
                    if ed_mode == "Edit this entry":
                        _base, _grant0 = split_activity_label(ed_act0, ACTIVITY_STRUCTURE)
                        _acts = sorted(ACTIVITY_STRUCTURE.keys())
                        if _base is None or _grant0 is None:
                            st.warning(f"The saved activity “{ed_act0}” isn't in the current "
                                       "activity list. Re-pick the Activity and Grant below.")
                        if ed_in0 not in time_dropdown_options or ed_out0 not in time_dropdown_options:
                            st.warning(f"The saved times ({ed_in0} – {ed_out0}) aren't on the "
                                       "15-minute list. Re-pick Time In and Time Out below.")
                        ec1, ec2, ec3 = st.columns(3)
                        with ec1:
                            new_date = st.date_input("Date Worked", value=ed_date0,
                                                     key=f"edit_date_{_k}")
                        with ec2:
                            new_in = st.selectbox("Time In", time_dropdown_options,
                                                  index=_slot_index(ed_in0, 67),
                                                  key=f"edit_in_{_k}")
                        with ec3:
                            new_out = st.selectbox("Time Out", time_dropdown_options,
                                                   index=_slot_index(ed_out0, 74),
                                                   key=f"edit_out_{_k}")
                        ec4, ec5 = st.columns(2)
                        with ec4:
                            new_act = st.selectbox(
                                "Activity", _acts,
                                index=_acts.index(_base) if _base in _acts else 0,
                                key=f"edit_act_{_k}")
                        with ec5:
                            _g_opts = ACTIVITY_STRUCTURE[new_act]
                            _g_idx  = (_g_opts.index(_grant0)
                                       if (new_act == _base and _grant0 in _g_opts) else 0)
                            new_grant = st.selectbox(
                                "Grant / Program", _g_opts, index=_g_idx,
                                key=f"edit_grant_{_k}_{new_act}",
                                disabled=(len(_g_opts) == 1))
                        if st.button("💾 Save Changes", type="primary", key=f"edit_save_{_k}"):
                            _s = datetime.datetime.strptime(f"{new_date} {new_in}",  "%Y-%m-%d %I:%M %p")
                            _e = datetime.datetime.strptime(f"{new_date} {new_out}", "%Y-%m-%d %I:%M %p")
                            _fields = build_entry_fields(new_act, new_grant)
                            _unchanged = (new_date == ed_date0 and new_in == ed_in0
                                          and new_out == ed_out0
                                          and _fields["activity"] == ed_act0)
                            # Compare against everything EXCEPT the entry being
                            # edited, or it would always collide with itself.
                            _others = all_instructors_df[
                                all_instructors_df["Timestamp"].astype(str).str.strip() != ed_ts
                            ]
                            if _e <= _s:
                                st.error("Validation Error: 'Time Out' must occur after 'Time In'.")
                            elif not entry_is_editable(new_date, TODAY, ANCHOR_DATE):
                                st.error("That date falls in a pay period that has already "
                                         "closed. Pick a date in an open period.")
                            elif _unchanged:
                                st.info("Nothing was changed, so nothing was saved.")
                            elif check_duplicate(new_date, new_in, new_out, instructor_input, _others):
                                st.markdown(
                                    '<div class="dup-warning">⚠️ <strong>Duplicate Detected:</strong> '
                                    'Another entry already has this date, time in and time out. '
                                    'Change blocked to prevent double-counting.</div>',
                                    unsafe_allow_html=True)
                            else:
                                _ov = check_overlap(new_date, _s, _e, instructor_input, _others)
                                if _ov:
                                    st.markdown(
                                        '<div class="dup-warning">⚠️ <strong>Time Overlap Detected:</strong> '
                                        f'{new_in} – {new_out} overlaps time you already logged on '
                                        f'{new_date.strftime("%m/%d/%Y")}: <strong>{" • ".join(_ov)}</strong>. '
                                        'Change blocked to prevent double-counting.</div>',
                                        unsafe_allow_html=True)
                                else:
                                    _mins = int((_e - _s).total_seconds() / 60)
                                    _hrs  = round(_mins / 60, 2)
                                    with st.spinner("Saving your change..."):
                                        _ok, _err = post_log_row(
                                            new_date, instructor_input, new_in, new_out,
                                            _fields["activity"], _fields["code"],
                                            _fields["category"],
                                            f'{_fields["description"]} '
                                            f'{make_edit_marker("REPLACES", ed_ts)}',
                                            _mins, _hrs)
                                    if _ok:
                                        st.session_state["toast_message"] = (
                                            f"Entry updated! {_fields['activity']} — "
                                            f"{hours_to_hhmm(_hrs)} on {new_date.strftime('%m/%d')}.")
                                        clear_timesheet_cache()
                                        time.sleep(1)
                                        st.rerun()
                                    else:
                                        st.error(f"The change could not be saved ({_err}). "
                                                 "Your original entry is unchanged.")
                    else:
                        st.warning("This removes the entry from your time card and totals. "
                                   "The original stays in the admin's audit history.")
                        _sure = st.checkbox("Yes, delete this entry", key=f"edit_del_ok_{_k}")
                        if st.button("🗑️ Delete Entry", disabled=not _sure, key=f"edit_del_{_k}"):
                            with st.spinner("Deleting the entry..."):
                                _ok, _err = post_log_row(
                                    ed_date0, instructor_input, ed_in0, ed_out0,
                                    ed_act0, str(ed_row.get("Code", "")).strip(),
                                    "Other", make_edit_marker("DELETES", ed_ts), 0, 0)
                            if _ok:
                                st.session_state["toast_message"] = (
                                    f"Entry deleted: {ed_act0} on {ed_date0.strftime('%m/%d')}.")
                                clear_timesheet_cache()
                                time.sleep(1)
                                st.rerun()
                            else:
                                st.error(f"The entry could not be deleted ({_err}). "
                                         "Nothing was changed.")
        st.markdown("### 📨 Request a Correction")
        with st.expander("Entry locked, or need the admin's help? Request a correction or removal here."):
            corr_df = current_period_df.reset_index(drop=True)
            entry_labels = [
                f"{row.get('Date','')}  |  {row.get('Time In','')} – {row.get('Time Out','')}  |  "
                f"{row.get('Activity','')}  |  {safe_hours(row.get('Hours',0)):.2f} hrs"
                for _, row in corr_df.iterrows()
            ]
            sel_idx = st.selectbox(
                "Which entry needs fixing?",
                options=range(len(entry_labels)),
                format_func=lambda i: entry_labels[i],
                key="corr_entry_idx"
            )
            sel_row = corr_df.iloc[sel_idx]
            corr_type = st.radio(
                "What needs to happen?",
                ["Change this entry", "Delete this entry entirely"],
                horizontal=True, key="corr_type"
            )
            corr_details = st.text_area(
                "Describe the correction",
                placeholder=("e.g. Time Out should be 03:30 PM, not 05:30 PM — I "
                           "accidentally logged 2 extra hours."),
                key="corr_details",
                help="Be specific: which field is wrong and what it should say instead."
            )
            already_sent_key = f"corr_sent_{sel_idx}_{sel_row.get('Timestamp','')}"
            if st.session_state.get(already_sent_key):
                st.info("✅ A correction request for this entry was already sent this session. "
                        "The entry will remain visible until the admin updates the Google Sheet.")
            elif st.button("📨 Send Correction Request", key="corr_send"):
                if corr_type == "Change this entry" and not corr_details.strip():
                    st.error("Please describe what should change so the admin can apply the fix.")
                else:
                    entry_block = (
                        f"  Instructor       : {instructor_input}\n"
                        f"  Date             : {sel_row.get('Date','')}\n"
                        f"  Time In          : {sel_row.get('Time In','')}\n"
                        f"  Time Out         : {sel_row.get('Time Out','')}\n"
                        f"  Activity         : {sel_row.get('Activity','')}\n"
                        f"  Code             : {sel_row.get('Code','')}\n"
                        f"  Minutes          : {sel_row.get('Minutes','')}\n"
                        f"  Hours            : {sel_row.get('Hours','')}\n"
                        f"  Sheet Timestamp : {sel_row.get('Timestamp','(not available)')}\n"
                    )
                    with st.spinner("Sending your correction request to the payroll admin..."):
                        ok, err = send_correction_email(
                            instructor_input, entry_block, corr_type, corr_details
                        )
                        # Also record it in the tracked queue (when configured)
                        # so the admin panel can show it and notify on
                        # completion. Failure here must NOT block the email.
                        if corrections_log_enabled():
                            _req_id = make_request_id(
                                instructor_input, sel_row.get('Timestamp', '')
                            )
                            _log_ok, _log_err = post_correction_row(
                                request_id=_req_id,
                                status="open",
                                name=instructor_input,
                                email=lookup_instructor_email(
                                    instructor_input, account_registry
                                ),
                                entry_block=entry_block,
                                req_type=corr_type,
                                details=corr_details.strip() or "(delete request)",
                                actioned_by="",
                            )
                            if _log_ok:
                                fetch_corrections.clear()
                            else:
                                st.caption(f"⚠️ Request logged by email only "
                                           f"(queue write failed: {_log_err})")
                    if ok:
                        st.session_state[already_sent_key] = True
                        st.success(
                            "📬 Correction request sent! The entry stays visible (and still "
                            "counts in your totals) until the admin updates the record — "
                            "usually within one business day. Re-download your Excel files "
                            "after the fix is applied."
                        )
                    else:
                        # SMTP offline or not configured — give the user a copyable
                        # request so the workflow still functions without email.
                        st.warning(
                            "⚠️ The automated email system is currently offline, so the "
                            "request couldn't be sent. Copy the summary below and send it "
                            "to the Payroll Administrator directly:"
                        )
                        st.code(
                            f"CORRECTION REQUEST — {corr_type}\n"
                            f"{entry_block}"
                            f"Requested change: {corr_details.strip() or '(delete this entry)'}",
                            language=None
                        )
        # =============================================================================
        # SECTION 17: PRE-DOWNLOAD VALIDATION CHECK & EXCEL DOWNLOADS
        # =============================================================================
        st.markdown("### 📥 Download Excel Files")
        # ── ON-SCREEN VALIDATION CHECK ──────────────────────────────────────
        # Verifies BEFORE download that every hour in the period is coded to a
        # grant column that exists on the Excel timesheet. If any hours would
        # be missing from the grant columns, the user sees exactly which codes
        # are responsible instead of discovering a mystery mismatch in Excel.
        #
        # 🩹 It also reports sick / paid leave up front, so staff know what the
        # President will see in the Sick memo column before they download.
        if export_ready(current_period_df):
            if "Code" in current_period_df.columns and "Hours" in current_period_df.columns:
                _hours_num  = pd.to_numeric(current_period_df["Hours"], errors="coerce").fillna(0.0)
                _codes_up   = current_period_df["Code"].astype(str).str.strip().str.upper()
                report_codes = report_grants(current_period_df)[1].keys()
                mapped_total   = round(float(_hours_num[_codes_up.isin(report_codes)].sum()), 2)
                overall_total  = round(float(_hours_num.sum()), 2)
                check_diff     = round(overall_total - mapped_total, 2)
                # 🩹 SICK TIME NOTE — same detection the Excel builder uses, so the
                # number on screen always matches the number in the file.
                _sick_mask = current_period_df.apply(is_sick_entry, axis=1)
                sick_hours = round(float(_hours_num[_sick_mask].sum()), 2)
                if sick_hours > 0.009:
                    sick_note = (
                        f" Includes {sick_hours:.2f} hrs sick / paid leave "
                        f"({hours_to_hhmm(sick_hours)}), which stays billed to its grant column "
                        f"and is also broken out in the **Sick** memo column on the timesheet."
                    )
                else:
                    sick_note = ""
                if abs(check_diff) >= 0.01:
                    bad_codes = sorted(set(_codes_up[~_codes_up.isin(report_codes)].tolist()))
                    st.error(
                        f"⚠️ **Validation Check Failed:** {check_diff:.2f} hrs this period are logged "
                        f"under unrecognized grant code(s) — {', '.join(bad_codes) if bad_codes else 'unknown'} — "
                        f"and will NOT appear in any grant column on the Excel timesheet. "
                        f"The file will include a warning row and its built-in Balance Check will flag the gap. "
                        f"Fix these entries in the Google Sheet to fully balance.{sick_note}"
                    )
                else:
                    st.success(
                        f"✅ **Validation Check Passed:** Grant column totals ({mapped_total:.2f} hrs) "
                        f"match the period total ({overall_total:.2f} hrs / {hours_to_hhmm(overall_total)}). "
                        f"The Excel file also contains a live Column Subtotals row and Balance Check cell."
                        f"{sick_note}"
                    )
            col_dl1, col_dl2 = st.columns(2)
            safe_name = instructor_input.replace(" ", "_")
            # Serialise period data for cache key (orient="records" handles dataframe rows cleanly)
            period_json = current_period_df.to_json(orient="records", date_format="iso")
            today_str   = TODAY.strftime("%m/%d/%Y")
            with col_dl1:
                ts_bytes = build_timesheet_bytes(instructor_input, pay_period_start, pay_period_end, period_json, today_str)
                st.download_button(
                    label="📥 Download Timesheet (.xlsx)",
                    data=ts_bytes,
                    file_name=f"{safe_name}_Official_Timesheet_{pay_period_start}_to_{pay_period_end}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            with col_dl2:
                add_bytes = build_additional_bytes(instructor_input, pay_period_start, pay_period_end, period_json)
                st.download_button(
                    label="📥 Download Additional Hours Report (.xlsx)",
                    data=add_bytes,
                    file_name=f"{safe_name}_Additional_Hours_{pay_period_start}_to_{pay_period_end}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
    else:
        st.warning(
            f"ℹ️ **{total_database_records} total entries** found for your profile, but "
            f"**0 entries** fall between {pay_period_start.strftime('%m/%d/%Y')} – "
            f"{pay_period_end.strftime('%m/%d/%Y')}."
        )
        st.info("💡 Adjust the Start/End Date inputs above to reveal your logged entries.")
# =============================================================================
# SECTION 18: ADMIN PANEL  (only visible when logged in with master password)
# =============================================================================
if is_admin and not all_instructors_df.empty:
    st.markdown("---")
    st.markdown("## 🛡️ Admin Dashboard")
    st.caption("Visible only to admin accounts.")
    # =========================================================================
    # SECTION 18.1: CORRECTION REQUEST QUEUE
    # =========================================================================
    # Replaces "email the instructor by hand after every fix". Requests arrive
    # with a status of open; resolving one emails the instructor and appends a
    # resolved row to the log.
    #
    # ⚠️ ORDER MATTERS: the email is sent FIRST, and the log row is written
    # only if it succeeded. The reverse order can mark a request resolved while
    # the instructor never hears anything — a silent failure. This way a failed
    # email leaves the request open and safely retryable; the worst case is a
    # duplicate email, which is harmless.
    if corrections_log_enabled():
        corr_log   = fetch_corrections()
        corr_state = latest_correction_state(corr_log)
        if corr_state.empty:
            open_reqs = resolved_reqs = corr_state
        else:
            _status   = corr_state["Status"].astype(str).str.strip().str.lower()
            open_reqs = corr_state[_status != "resolved"]
            resolved_reqs = corr_state[_status == "resolved"]
        st.markdown(f"### 📬 Correction Requests — {len(open_reqs)} open")
        if open_reqs.empty:
            st.success("✅ No open correction requests.")
        for _, req in open_reqs.iterrows():
            req_id = str(req.get("Request ID", "")).strip()
            who    = str(req.get("Instructor Name", "")).strip()
            email  = str(req.get("Instructor Email", "")).strip() or \
                     lookup_instructor_email(who, account_registry)
            with st.expander(f"🟠 {who} — {req.get('Request Type','')}  ·  {req_id}"):
                st.code(str(req.get("Entry Summary", "")), language=None)
                st.markdown(f"**In their words:** {req.get('Details','')}")
                if email:
                    st.caption(f"📧 Will notify: {email}")
                else:
                    st.warning("⚠️ No email address on file — this instructor "
                               "cannot be notified automatically. Check the "
                               "Accounts tab for a registration typo.")
                note = st.text_area(
                    "What you changed (this text goes in the email)",
                    value=str(req.get("Details", "")).strip(),
                    key=f"corr_note_{req_id}",
                    help="Be specific. A vague note just gets you a reply "
                         "asking what changed."
                )
                if st.button("✅ Mark corrected & notify",
                             key=f"corr_resolve_{req_id}"):
                    if not note.strip():
                        st.error("Add a note describing the fix before notifying.")
                    elif not email:
                        st.error("No email address on file — cannot notify.")
                    else:
                        with st.spinner(f"Emailing {who}..."):
                            mail_ok, mail_err = send_correction_complete_email(
                                email, who, str(req.get("Entry Summary", "")),
                                note, req_id
                            )
                        if not mail_ok:
                            st.error(f"❌ Email failed — request left OPEN so you "
                                     f"can retry. ({mail_err})")
                        else:
                            log_ok, log_err = post_correction_row(
                                request_id=req_id,
                                status="resolved",
                                name=who,
                                email=email,
                                entry_block=str(req.get("Entry Summary", "")),
                                req_type=str(req.get("Request Type", "")),
                                details=note.strip(),
                                actioned_by=instructor_input,
                            )
                            if log_ok:
                                fetch_corrections.clear()
                                st.success(f"📬 {who} notified and request closed.")
                                st.rerun()
                            else:
                                st.warning(
                                    f"📧 Email sent, but the queue record didn't "
                                    f"save ({log_err}). This request will still "
                                    f"show as open — resolving it again will "
                                    f"send a duplicate email."
                                )
        if not resolved_reqs.empty:
            with st.expander(f"✅ Resolved ({len(resolved_reqs)})"):
                _done = resolved_reqs[["Request ID", "Instructor Name",
                                       "Request Type", "Details",
                                       "Actioned By", "Timestamp"]].copy()
                st.dataframe(_done.sort_values("Timestamp", ascending=False),
                           use_container_width=True, hide_index=True)
        st.markdown("---")
    # =========================================================================
    # SECTION 18.2: ENTRY EDIT HISTORY (audit trail for self-service edits)
    # =========================================================================
    # Every entry a staff member edited or deleted this period, exactly as it
    # was ORIGINALLY logged. The current version is in the tables below.
    _hist = fetch_edit_history()
    if not _hist.empty and "Date" in _hist.columns:
        _hist = _hist.copy()
        _hist["ParsedDate"] = pd.to_datetime(_hist["Date"], errors="coerce").dt.date
        _hist = _hist[(_hist["ParsedDate"] >= pay_period_start) &
                      (_hist["ParsedDate"] <= pay_period_end)]
        if not _hist.empty:
            with st.expander(f"🧾 Entry Edit History — {len(_hist)} original "
                             f"entr{'y' if len(_hist) == 1 else 'ies'} changed this period"):
                st.caption("Original values before the staff member edited or deleted them.")
                _hcols = [c for c in ["Instructor Name", "Date", "Time In", "Time Out",
                                      "Activity", "Code", "Hours"] if c in _hist.columns]
                _show = _hist[_hcols].copy()
                _show["Action"]     = _hist["_action"]
                _show["Changed On"] = _hist["_changed_on"]
                st.dataframe(_show, use_container_width=True, hide_index=True)
    period_all = all_instructors_df[
        (all_instructors_df["ParsedDate"] >= pay_period_start) &
        (all_instructors_df["ParsedDate"] <= pay_period_end)
    ].copy()
    show_integrity(period_all, all_instructors_df, pay_period_start, pay_period_end)
    if not period_all.empty and "Instructor Name" in period_all.columns:
        st.markdown("### 👥 Team Hours — Current Period")
        registered_names = {
            str(n).strip()
            for n in (account_registry["Instructor Name"].tolist()
                     if not account_registry.empty else [])
            if str(n).strip() and str(n).strip().lower() != "nan"
        }
        summary = (
            period_all.groupby("Instructor Name")
            .agg(
                Hours=("Hours", lambda x: pd.to_numeric(x, errors='coerce').fillna(0).sum()),
                Entries=("Hours", "count")
            )
            .reset_index()
            .sort_values("Hours", ascending=False)
        )
        summary["HH:MM"]      = summary["Hours"].apply(hours_to_hhmm)
        summary["Hours"]      = summary["Hours"].apply(lambda x: f"{x:.2f}")
        # ✅ = this name has a registered account; — = hours were logged under a
        # name that is NOT in the Accounts tab (usually a typo at login).
        summary["Registered"] = summary["Instructor Name"].apply(lambda n: "✅" if n in registered_names else "—")
        logged_names    = {
            str(n).strip()
            for n in period_all["Instructor Name"].tolist()
            if str(n).strip() and str(n).strip().lower() != "nan"
        }
        missing_names   = registered_names - logged_names
        if missing_names:
            st.warning(
                f"⚠️ **{len(missing_names)} instructor(s) have not logged any time this period:** "
                + ", ".join(sorted(missing_names))
            )
        st.dataframe(summary, use_container_width=True, hide_index=True)
        st.markdown("### 📊 Team Hours by Code — Current Period")
        if "Code" in period_all.columns:
            code_totals = (
                period_all.groupby("Code")["Hours"]
                .apply(lambda x: pd.to_numeric(x, errors='coerce').fillna(0).sum())
                .reset_index()
                .sort_values("Hours", ascending=False)
            )
            cols_admin = st.columns(len(code_totals))
            for i, (_, cr) in enumerate(code_totals.iterrows()):
                c    = str(cr["Code"])
                h    = round(float(cr["Hours"]), 2)
                bdg  = code_badge(c)
                with cols_admin[i]:
                    st.markdown(
                        f'<div style="text-align:center;padding:12px;background:#f8f5ff;'
                        f'border-radius:10px;">{bdg}<br>'
                        f'<span style="font-size:22px;font-weight:800;">{h:.2f}</span><br>'
                        f'<span style="font-size:12px;color:#64748b;">hrs ({hours_to_hhmm(h)})</span>'
                        f'</div>',
                        unsafe_allow_html=True
                    )
        # 🩹 TEAM SICK / PAID LEAVE SNAPSHOT — mirrors the Sick memo column so
        # the admin sees the same breakout the President gets on the timesheet.
        _team_sick_mask = period_all.apply(is_sick_entry, axis=1)
        _team_sick_df   = period_all[_team_sick_mask]
        if not _team_sick_df.empty:
            _team_sick_hours = round(float(
                pd.to_numeric(_team_sick_df["Hours"], errors="coerce").fillna(0).sum()), 2)
            if _team_sick_hours > 0.009:
                _by_person = (
                    _team_sick_df.groupby("Instructor Name")["Hours"]
                    .apply(lambda x: round(float(pd.to_numeric(x, errors="coerce").fillna(0).sum()), 2))
                    .sort_values(ascending=False)
                )
                st.info(
                    f"🩹 **Sick / Paid Leave this period: {_team_sick_hours:.2f} hrs** "
                    f"({hours_to_hhmm(_team_sick_hours)}) — "
                    + ", ".join(f"{n} {h:.2f}" for n, h in _by_person.items())
                    + ". These hours remain billed to their grant codes and appear in the "
                      "Sick memo column on each timesheet."
                )
        # ── PER-INSTRUCTOR DETAIL DRILL-DOWN ──
        # Pick one person and see every day, activity, code, and time they
        # logged this period — the same detail an instructor sees for
        # themselves, but for any team member.
        st.markdown("### 🔎 Individual Instructor Detail")
        instructor_choices = sorted(
            {str(n).strip() for n in period_all["Instructor Name"].tolist()
             if str(n).strip() and str(n).strip().lower() != "nan"}
        )
        if instructor_choices:
            picked = st.selectbox(
                "Select an instructor to see their day-by-day detail:",
                options=instructor_choices,
                key="admin_detail_pick"
            )
            person_df = period_all[
                period_all["Instructor Name"].astype(str).str.strip() == picked
            ].copy()
            if "ParsedDate" in person_df.columns:
                person_df = person_df.sort_values("ParsedDate")
            elif "Date" in person_df.columns:
                person_df = person_df.sort_values("Date")
            p_hours   = round(float(pd.to_numeric(person_df.get("Hours", 0), errors="coerce").fillna(0).sum()), 2)
            p_minutes = int(pd.to_numeric(person_df.get("Minutes", 0), errors="coerce").fillna(0).sum())
            p_entries = len(person_df)
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Total Hours",   f"{p_hours:.2f}")
            m2.metric("HH:MM",         hours_to_hhmm(p_hours))
            m3.metric("Total Minutes", f"{p_minutes}")
            m4.metric("Entries",       p_entries)
            # Day-by-day detail table
            detail_cols = [c for c in ['Date','Time In','Time Out','Activity','Code','Hours','Minutes']
                           if c in person_df.columns]
            st.dataframe(
                person_df[detail_cols],
                use_container_width=True, hide_index=True
            )
            # Per-grant breakdown for the selected person
            if "Code" in person_df.columns and "Hours" in person_df.columns:
                st.markdown(f"**{picked} — hours by grant code:**")
                pcode = (person_df.groupby("Code")["Hours"]
                         .apply(lambda x: round(float(pd.to_numeric(x, errors="coerce").fillna(0).sum()), 2))
                         .reset_index()
                         .sort_values("Hours", ascending=False))
                for _, prow in pcode.iterrows():
                    cc = str(prow["Code"]); hh = float(prow["Hours"])
                    st.markdown(
                        f'{code_badge(cc)} &nbsp; <strong>{hh:.2f} hrs</strong> ({hours_to_hhmm(hh)})',
                        unsafe_allow_html=True
                    )
            # Let admin download this one person's timesheet + additional report
            if export_ready(person_df):
                _pj = person_df.to_json(orient="records", date_format="iso")
                _safe = picked.replace(" ", "_")
                dcol1, dcol2 = st.columns(2)
                with dcol1:
                    st.download_button(
                        "📥 Download This Instructor's Timesheet (.xlsx)",
                        data=build_timesheet_bytes(picked, pay_period_start, pay_period_end,
                                                   _pj, TODAY.strftime("%m/%d/%Y")),
                        file_name=f"{_safe}_Official_Timesheet_{pay_period_start}_to_{pay_period_end}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="admin_dl_ts"
                    )
                with dcol2:
                    st.download_button(
                        "📥 Download Additional Hours Report (.xlsx)",
                        data=build_additional_bytes(picked, pay_period_start, pay_period_end, _pj),
                        file_name=f"{_safe}_Additional_Hours_{pay_period_start}_to_{pay_period_end}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="admin_dl_add"
                    )
        with st.expander("📋 View Full Team Log for This Period"):
            cols_to_show = [c for c in ['Date','Instructor Name','Activity','Code','Hours','Minutes'] if c in period_all.columns]
            st.dataframe(period_all[cols_to_show].sort_values(["Instructor Name","Date"]), use_container_width=True, hide_index=True)

    else:
        st.info("ℹ️ No hours have been logged by any team members for this pay period yet.")
