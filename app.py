import calendar
import datetime
import json
import math
import re
import sqlite3
from collections import Counter
from contextlib import closing, contextmanager
from io import BytesIO
from pathlib import Path

from openpyxl.chart import LineChart, Reference

import numpy as np
import pandas as pd
import streamlit as st

# =========================================================
# CORE CALCULATION FUNCTIONS
# =========================================================
INTERVAL_SECONDS = 1800  # 30-minute intervals
INTERVALS = [f"{h:02d}:{m:02d}" for h in range(24) for m in (0, 30)]
DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
WEEKDAY_FULL = {i: d for i, d in enumerate(DAYS)}
WEEKDAY_ABBR = {0: "Mo", 1: "Tu", 2: "We", 3: "Th", 4: "Fr", 5: "Sa", 6: "Su"}

DAY_TRANSLATION = {
    'monday': 'Monday', 'montag': 'Monday', 'mon': 'Monday', 'mo': 'Monday', '1': 'Monday', '1.0': 'Monday',
    'tuesday': 'Tuesday', 'dienstag': 'Tuesday', 'tu': 'Tuesday', 'tue': 'Tuesday', 'di': 'Tuesday', '2': 'Tuesday', '2.0': 'Tuesday',
    'wednesday': 'Wednesday', 'mittwoch': 'Wednesday', 'we': 'Wednesday', 'wed': 'Wednesday', 'mi': 'Wednesday', '3': 'Wednesday', '3.0': 'Wednesday',
    'thursday': 'Thursday', 'donnerstag': 'Thursday', 'th': 'Thursday', 'thu': 'Thursday', 'do': 'Thursday', '4': 'Thursday', '4.0': 'Thursday',
    'friday': 'Friday', 'freitag': 'Friday', 'fri': 'Friday', 'fr': 'Friday', '5': 'Friday', '5.0': 'Friday',
    'saturday': 'Saturday', 'samstag': 'Saturday', 'sat': 'Saturday', 'sa': 'Saturday', '6': 'Saturday', '6.0': 'Saturday',
    'sunday': 'Sunday', 'sonntag': 'Sunday', 'su': 'Sunday', 'sun': 'Sunday', 'so': 'Sunday', '7': 'Sunday', '7.0': 'Sunday', '0': 'Sunday', '0.0': 'Sunday',
}

DEFAULT_PROFILE = {
    "Monday": 40.0, "Tuesday": 40.0, "Wednesday": 40.0, "Thursday": 40.0,
    "Friday": 40.0, "Saturday": 20.0, "Sunday": 15.0,
}


def normalize_day(val):
    """Map a weekday text/number (EN/DE) to a full English weekday name."""
    if pd.isna(val):
        return None
    return DAY_TRANSLATION.get(str(val).strip().lower().rstrip('.'))


def time_to_bucket(t_val):
    """Convert many time formats to a 30-minute bucket label like '08:30'."""
    try:
        if t_val is None or (not isinstance(t_val, str) and pd.isna(t_val)):
            return None
        if hasattr(t_val, 'hour') and hasattr(t_val, 'minute'):
            total = t_val.hour * 60 + t_val.minute
        elif isinstance(t_val, (int, float, np.integer, np.floating)):
            f = float(t_val)
            if 0 <= f < 1:  # Excel stores times as a fraction of a day
                total = int(round(f * 24 * 60))
            elif f == int(f) and 1 <= f <= 24:  # plain hour number
                total = int(f) * 60
            else:
                return None
        else:
            m = re.search(r'(\d{1,2}):(\d{2})', str(t_val))
            if not m:
                return None
            hour, minute = int(m.group(1)), int(m.group(2))
            if hour > 23 or minute > 59:
                return None
            total = hour * 60 + minute
        bucket = (total // 30) * 30
        label = f"{bucket // 60:02d}:{bucket % 60:02d}"
        return label if 0 <= total < 1440 and label in INTERVALS else None
    except Exception:
        return None


def find_column(columns_lower, keys, exclude=()):
    for name, orig in columns_lower.items():
        if orig in exclude:
            continue
        if any(k in name for k in keys):
            return orig
    return None


def read_table(uploaded_file):
    if uploaded_file.name.lower().endswith(".csv"):
        return pd.read_csv(uploaded_file, sep=None, engine="python")  # auto-detects ; or ,
    return pd.read_excel(uploaded_file)


def read_history_table(uploaded_file):
    """Find a detailed history table without importing pivot totals twice."""
    if uploaded_file.name.lower().endswith(".csv"):
        result = read_table(uploaded_file)
        result.attrs["source_sheet"] = "CSV"
        result.attrs["header_row"] = 1
        return result
    book = pd.ExcelFile(uploaded_file)
    candidates = []
    for sheet in book.sheet_names:
        preview = pd.read_excel(book, sheet_name=sheet, header=None, nrows=25)
        for row_idx, row in preview.iterrows():
            labels = [str(v).strip().lower() for v in row if pd.notna(v)]
            has_time = any(any(k in v for k in ["intervall", "interval", "zeit", "time", "start"]) for v in labels)
            has_volume = any(any(k in v for k in ["entered", "offered", "contacts", "calls", "volume", "anrufe", "eingang"]) for v in labels)
            has_day = any(v in ["day", "date", "datum", "weekday", "wochentag", "day of week"]
                          or "date" in v or "datum" in v for v in labels)
            if has_time and has_volume and has_day:
                candidates.append((sheet, int(row_idx)))
                break
    if len(candidates) != 1:
        raise ValueError(
            "Expected one detailed history table with time, date/weekday and offered calls; "
            f"found {len(candidates)}. Sheets: {', '.join(book.sheet_names)}. "
            "For multiple history tables, upload the required table as a separate file.")
    sheet, header = candidates[0]
    result = pd.read_excel(book, sheet_name=sheet, header=header)
    result.columns = [str(c).strip() for c in result.columns]
    result = result.dropna(how="all")
    result.attrs["source_sheet"] = sheet
    result.attrs["header_row"] = header + 1
    return result

