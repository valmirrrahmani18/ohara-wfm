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


def build_weekday_curves(df_hist, aggregation="Mean", weeks_in_file=1, drop_zero_days=True):
    """
    Turn raw history into ONE typical day per weekday (calls per 30-min interval).

    - If the file has a date column: sum all rows per (date, interval), then take the
      MEAN (or MEDIAN) across all dates of the same weekday.
    - If it only has a weekday column: sum per (weekday, interval) and divide by
      'weeks_in_file' (the number of weeks the file covers).
    """
    cols = {str(c).strip().lower(): c for c in df_hist.columns}
    date_col = find_column(cols, ['datum', 'date'])
    # NICE exports may label the actual date "Day" and weekday text "Day Of Week".
    if date_col is None and "day" in cols:
        candidate = cols["day"]
        values = df_hist[candidate].dropna()
        if pd.api.types.is_datetime64_any_dtype(values) or (
            len(values) and values.map(lambda v: isinstance(v, (datetime.date, datetime.datetime))
                or bool(re.match(r"^(?:\d{4}-\d{2}-\d{2}|\d{1,2}[./]\d{1,2}[./]\d{4})", str(v).strip()))).all()
        ):
            date_col = candidate
    time_col = find_column(cols, ['intervall', 'interval', 'zeit', 'time', 'start'],
                           exclude=[date_col] if date_col is not None else [])
    if time_col is None and date_col is not None:
        time_col = date_col  # a single datetime column
    used = [c for c in (date_col, time_col) if c is not None]
    day_col = None
    if date_col is None:
        day_col = find_column(cols, ['wochentag', 'weekday', 'day', 'tag'], exclude=used)
    vq_col = (find_column(cols, ['vq entered', 'entered'], exclude=used)
              or find_column(cols, ['vq', 'offered', 'contacts', 'calls', 'volume', 'anrufe', 'eingang'], exclude=used))

    if time_col is None or vq_col is None or (date_col is None and day_col is None):
        raise ValueError(
            "Could not match the needed columns (interval/time, date or weekday, VQ entered). "
            f"Columns found: {list(df_hist.columns)}"
        )

    df = df_hist.copy()
    diag = {
        "date_col": date_col, "time_col": time_col, "day_col": day_col, "vq_col": vq_col,
        "rows_total": len(df),
        "source_sheet": df_hist.attrs.get("source_sheet", "Table"),
        "header_row": df_hist.attrs.get("header_row", 1),
    }

    df["_bucket"] = df[time_col].apply(time_to_bucket)
    df["_vq"] = pd.to_numeric(df[vq_col], errors="coerce")
    diag["rows_bad_time"] = int(df["_bucket"].isna().sum())
    diag["rows_bad_vq"] = int(df["_vq"].isna().sum())
    if diag["rows_bad_vq"] or (df["_vq"] < 0).any() or not np.isfinite(df["_vq"]).all():
        raise ValueError("Call volumes must be numeric and non-negative. Check decimal/thousands separators and empty cells.")
    if diag["rows_bad_time"]:
        raise ValueError(f"{diag['rows_bad_time']} rows have invalid times. Use valid times in the 24-hour day.")

    if date_col is not None:
        df["_date"] = df[date_col].apply(
            lambda v: pd.to_datetime(v, errors="coerce", dayfirst=False)
            if re.match(r"^\d{4}-\d{2}-\d{2}", str(v))
            else pd.to_datetime(v, errors="coerce", dayfirst=True)
        ).dt.normalize()
        diag["rows_bad_day"] = int(df["_date"].isna().sum())
        if diag["rows_bad_day"]:
            raise ValueError("History contains invalid dates. Use unambiguous YYYY-MM-DD dates.")
        df = df.dropna(subset=["_bucket", "_date"])
        diag["rows_used"] = len(df)

        pivot = (df.groupby(["_date", "_bucket"])["_vq"].sum()
                 .unstack(fill_value=0)
                 .reindex(columns=INTERVALS, fill_value=0))
        diag["dates_in_file"] = len(pivot)
        if drop_zero_days:
            before = len(pivot)
            pivot = pivot[pivot.sum(axis=1) > 0]
            diag["zero_days_dropped"] = before - len(pivot)
        weekday_series = pd.Series(pivot.index.dayofweek, index=pivot.index).map(WEEKDAY_FULL)

        curves, n_dates = {}, {}
        for day in DAYS:
            sub = pivot[weekday_series == day]
            n_dates[day] = len(sub)
            if len(sub):
                agg = sub.median() if aggregation == "Median" else sub.mean()
                curves[day] = {i: float(agg[i]) for i in INTERVALS}
            else:
                curves[day] = {i: 0.0 for i in INTERVALS}
        diag["dates_per_weekday"] = n_dates
    else:
        df["_day"] = df[day_col].apply(normalize_day)
        diag["rows_bad_day"] = int(df["_day"].isna().sum())
        if diag["rows_bad_day"]:
            raise ValueError("History contains unrecognised weekdays. Use Monday–Sunday or Montag–Sonntag.")
        df = df.dropna(subset=["_bucket", "_day"])
        diag["rows_used"] = len(df)
        weeks = max(float(weeks_in_file), 1.0)
        grouped = df.groupby(["_day", "_bucket"])["_vq"].sum() / weeks
        curves, n_dates = {}, {}
        for day in DAYS:
            if day in grouped.index.get_level_values(0):
                g = grouped.loc[day].to_dict()
                curves[day] = {i: float(g.get(i, 0.0)) for i in INTERVALS}
                n_dates[day] = int(weeks)
            else:
                curves[day] = {i: 0.0 for i in INTERVALS}
                n_dates[day] = 0
        diag["dates_per_weekday"] = n_dates

    diag["source_calls"] = float(df["_vq"].sum())
    diag["missing_weekdays"] = [d for d in DAYS if diag["dates_per_weekday"].get(d, 0) == 0]
    return curves, diag


def forecast_to_contacts(amount, unit, aht_seconds):
    """Convert contact handling workload to contacts; no staffing shrinkage here."""
    if not math.isfinite(amount) or amount < 0:
        raise ValueError("Forecast must be finite and non-negative.")
    if not math.isfinite(aht_seconds) or aht_seconds <= 0:
        raise ValueError("AHT must be positive and expressed in seconds.")
    if unit == "Contacts":
        return float(amount)
    if unit == "Workload Minutes":
        return amount * 60 / aht_seconds
    if unit == "Workload Hours":
        return amount * 3600 / aht_seconds
    raise ValueError(f"Unknown forecast unit: {unit}")


def build_forecast_export(forecast, dates, call_type, aht):
    """Export all half-hour interval starts for exactly the table dates."""
    rows = []
    for dt in dates:
        if dt not in forecast:
            raise ValueError(f"Missing forecast date: {dt}")
        for halfhour in range(48):
            hour, minute = divmod(halfhour * 30, 60)
            bucket = f"{hour:02d}:{minute:02d}"
            rows.append({
                "CT #": call_type,
                "Date": f"{dt.month}/{dt.day}/{dt.year}",
                "Interval": datetime.time(hour, minute).strftime("%I:%M %p").lstrip("0"),
                "Contacts Received": round(forecast[dt].get(bucket, 0.0), 6),
                "AHT": int(aht),
            })
    return pd.DataFrame(rows)


def erlang_c(n, a):
    """Probability that a call has to wait (Erlang C). n = agents, a = traffic in Erlangs."""
    if n <= a:
        return 1.0
    b = 1.0
    for i in range(1, n + 1):  # numerically stable Erlang B recursion
        b = a * b / (i + a * b)
    return n * b / (n - a * (1 - b))


def service_level(n, a, aht, target_sec):
    if n <= a:
        return 0.0
    return 1 - erlang_c(n, a) * math.exp(-(n - a) * target_sec / aht)


def agents_required(calls, aht, target_sl, target_sec, max_occ):
    """Minimum agents on queue to hit the SL target and stay below max occupancy."""
    if not (math.isfinite(calls) and math.isfinite(aht)) or calls < 0 or aht <= 0:
        raise ValueError("Calls must be finite and non-negative; AHT must be positive.")
    if not (0 < target_sl < 1 and target_sec >= 0 and 0 < max_occ <= 1):
        raise ValueError("SL must be below 100%, answer time non-negative, occupancy in (0, 100%].")
    if calls == 0:
        return 0
    if calls == 0:
        return 0
    if calls == 0:
        return 0
    a = calls * aht / INTERVAL_SECONDS
    n = max(1, int(math.floor(a)) + 1)
    while n < 10000:
        if service_level(n, a, aht, target_sec) >= target_sl and (a / n) <= max_occ:
            return n
        n += 1
    raise ValueError("Staffing search limit reached. Check input units and volume.")


# =========================================================
# UI
# =========================================================
SETTINGS_FIELDS = {
    "Accounts": ["Account"],
    "Contact types": ["Account", "CT ID", "CT name", "Operating country", "Works on public holidays"],
    "Queue skills": ["Account", "CT ID", "Queue / skill"],
    "Opening times": ["Account", "Queue / skill", "Weekday", "Opens", "Closes"],
    "Management": ["Name", "Surname", "Email", "Workday ID"],
}
SETTINGS_PATH = Path(__file__).resolve().with_name("ohara_settings.sqlite3")
TOPICS = ("Forecast Achievement", "Forecast Distribution", "Plan Overview")


@contextmanager
def settings_connection():
    with closing(sqlite3.connect(SETTINGS_PATH)) as db, db:
        db.execute("CREATE TABLE IF NOT EXISTS settings (id INTEGER PRIMARY KEY, data TEXT NOT NULL)")
        yield db


def stored_settings(record):
    data = json.loads(record[0]) if record else {}
    defaults = {table: [] for table in (*SETTINGS_FIELDS, "Employees", "Holidays")}
    return {**defaults, **data}


def read_settings():
    with settings_connection() as db:
        record = db.execute("SELECT data FROM settings WHERE id = 1").fetchone()
    return stored_settings(record)


def save_settings(settings, original):
    with settings_connection() as db:
        db.execute("BEGIN IMMEDIATE")
        record = db.execute("SELECT data FROM settings WHERE id = 1").fetchone()
        current = stored_settings(record)
        if current != original:
            raise ValueError("Settings changed in another session. Reload the page before editing again.")
        db.execute("INSERT OR REPLACE INTO settings VALUES (1, ?)", (json.dumps(settings),))


def validated_settings(edited):
    settings = {}
    for table, frame in edited.items():
        rows = [{key: str(value).strip() for key, value in row.items()}
                for row in frame.fillna("").to_dict("records")]
        settings[table] = [row for row in rows if any(row.values())]
        for row in settings[table]:
            required = ("Account", "CT ID", "CT name") if table == "Contact types" else row
            if not all(row[field] for field in required):
                raise ValueError(f"{table} has an incomplete row.")
            if "CT ID" in row and not re.fullmatch(r"[0-9]+", row["CT ID"]):
                raise ValueError("CT ID must contain digits only.")
            if "CT ID" in row:
                row["CT ID"] = str(int(row["CT ID"]))
                if row["CT ID"] == "0":
                    raise ValueError("CT ID must be positive.")

    keys = {
        "Accounts": ("Account",),
        "Contact types": ("Account", "CT ID"),
        "Queue skills": ("Account", "CT ID", "Queue / skill"),
        "Opening times": ("Account", "Queue / skill", "Weekday", "Opens", "Closes"),
        "Management": ("Workday ID",),
    }
    for table, fields in keys.items():
        values = [tuple(row[field] for field in fields) for row in settings[table]]
        if len(set(values)) != len(values):
            raise ValueError(f"{table} contains duplicate entries.")

    accounts = {row["Account"] for row in settings["Accounts"]}
    contact_types = {(row["Account"], row["CT ID"]) for row in settings["Contact types"]}
    queues = {(row["Account"], row["Queue / skill"]) for row in settings["Queue skills"]}
    for row in settings["Contact types"]:
        if row["Account"] not in accounts:
            raise ValueError("Each contact type must reference a saved account.")
    for row in settings["Queue skills"]:
        if (row["Account"], row["CT ID"]) not in contact_types:
            raise ValueError("Each queue skill must reference a contact type on the same account.")
    for row in settings["Opening times"]:
        if (row["Account"], row["Queue / skill"]) not in queues:
            raise ValueError("Each opening window must reference a queue on the same account.")
        if (row["Weekday"] not in DAYS
                or not re.fullmatch(r"(?:[01][0-9]|2[0-3]):(?:00|30)", row["Opens"])
                or not re.fullmatch(r"(?:[01][0-9]|2[0-3]):(?:00|30)|24:00", row["Closes"])
                or row["Opens"] >= row["Closes"]):
            raise ValueError("Opening windows need a weekday and increasing half-hour times in HH:MM. Split overnight windows at midnight.")
    for row in settings["Management"]:
        if not re.fullmatch(r"[0-9]+", row["Workday ID"]):
            raise ValueError("Workday ID must contain digits only.")
        if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", row["Email"]):
            raise ValueError("Enter a valid email address for each person.")
    country_names = {"kosovo": "Kosovo"}
    for row in settings["Contact types"]:
        country = row.get("Operating country", "")
        if country:
            row["Operating country"] = country_names.setdefault(country.casefold(), country)
        if row.get("Works on public holidays", "") not in ("", "Yes", "No", "Unspecified"):
            raise ValueError("Choose Yes, No or Unspecified for public holiday operations.")
    return settings


# Unified editor; retain normalized storage for existing modules.
CT_COLUMNS = SETTINGS_FIELDS["Contact types"][:3] + ["Queue / skill", "Operating days & hours"] + SETTINGS_FIELDS["Contact types"][3:]


def combined_ct_rows(settings):
    result = []
    for ct in settings["Contact types"]:
        queues = [q["Queue / skill"] for q in settings["Queue skills"] if (q["Account"], q["CT ID"]) == (ct["Account"], ct["CT ID"])]
        windows = [w for w in settings["Opening times"] if w["Account"] == ct["Account"] and w["Queue / skill"] in queues]
        summary = "; ".join(dict.fromkeys(f"{w['Weekday'][:3]} {w['Opens']}–{w['Closes']}" for w in windows))
        result.append({**ct, "Queue / skill": " | ".join(queues), "Operating days & hours": summary or "Not configured"})
    return result


def expand_ct_editor(edited, baseline):
    frame = edited.pop("Combined CT")
    records = {name: [] for name in ("Contact types", "Queue skills", "Opening times")}
    accounts = {str(v).strip().casefold(): str(v).strip() for v in edited["Accounts"]["Account"].dropna() if str(v).strip()}
    seen = set()
    for i, raw in enumerate(frame.fillna("").to_dict("records"), 1):
        row = {k: str(v).strip() for k, v in raw.items() if k != "Operating days & hours"}
        if not any(row.values()):
            continue
        row["Account"] = accounts.get(row["Account"].casefold(), row["Account"])
        if row["Account"] not in accounts.values():
            raise ValueError(f"CT row {i}: account is not in Accounts.")
        if not re.fullmatch(r"[0-9]+", row["CT ID"]) or int(row["CT ID"]) == 0 or not row["CT name"]:
            raise ValueError(f"CT row {i}: enter a positive numeric CT ID and CT name.")
        row["CT ID"] = str(int(row["CT ID"]))
        key = (row["Account"], row["CT ID"])
        if key in seen:
            raise ValueError(f"CT row {i}: duplicate CT. Use one row per CT.")
        seen.add(key)
        records["Contact types"].append({k: row[k] for k in SETTINGS_FIELDS["Contact types"]})
        for queue in dict.fromkeys(q.strip() for q in row["Queue / skill"].split("|") if q.strip()):
            records["Queue skills"].append({"Account": key[0], "CT ID": key[1], "Queue / skill": queue})
    queues = {(q["Account"], q["Queue / skill"]) for q in records["Queue skills"]}
    records["Opening times"] = [w for w in baseline["Opening times"] if (w["Account"], w["Queue / skill"]) in queues]
    for name, rows in records.items():
        edited[name] = pd.DataFrame(rows, columns=SETTINGS_FIELDS[name], dtype="string")
    return edited


def render_hours(settings, revision):
    st.subheader("Configure operating days & hours")
    cts = [ct for ct in settings["Contact types"] if any(q["Account"] == ct["Account"] and q["CT ID"] == ct["CT ID"] for q in settings["Queue skills"])]
    if not cts:
        st.info("Save a CT with a queue / skill first.")
        return
    ct = st.selectbox("Contact type to configure", cts, format_func=lambda c: f"{c['Account']} — {c['CT name']} ({c['CT ID']})", key=f"hours_ct_{revision}")
    account = ct["Account"]
    queues = {q["Queue / skill"] for q in settings["Queue skills"] if q["Account"] == account and q["CT ID"] == ct["CT ID"]}
    shared = [q for q in settings["Queue skills"] if q["Account"] == account and q["Queue / skill"] in queues and q["CT ID"] != ct["CT ID"]]
    if shared:
        st.warning("These queues are shared with other CTs. Saving hours also changes their queue hours.")
    old = [w for w in settings["Opening times"] if w["Account"] == account and w["Queue / skill"] in queues]
    key = f"hours_{revision}_{account}_{ct['CT ID']}"
    preset = st.selectbox("Operating days preset", ["Custom / saved", "Monday–Friday", "Saturday–Sunday", "All week", "24/7"], key=key+"preset")
    active = {"Monday–Friday": DAYS[:5], "Saturday–Sunday": DAYS[5:], "All week": DAYS, "24/7": DAYS}.get(preset, [w["Weekday"] for w in old])
    days = st.multiselect("Operating days", DAYS, default=list(dict.fromkeys(active)), key=key+preset+"days")
    rows = []
    for day in days:
        windows = [w for w in old if w["Weekday"] == day]
        pairs = list(dict.fromkeys((w["Opens"], w["Closes"]) for w in windows))
        if len(pairs) > 1:
            st.warning(f"{day}: existing multiple windows will be replaced by one window when saved.")
        start, end = ("00:00", "24:00") if preset == "24/7" else (pairs[0] if pairs else ("08:00", "18:00"))
        rows.append({"Day": day, "Opens": start, "Closes": end})
    with st.form(key+preset+str(days)):
        copy = st.checkbox("Copy first selected day's hours to all selected days")
        hours = st.data_editor(pd.DataFrame(rows, columns=["Day", "Opens", "Closes"]), disabled=["Day"], hide_index=True, column_config={"Opens": st.column_config.SelectboxColumn(options=list(INTERVALS)), "Closes": st.column_config.SelectboxColumn(options=list(INTERVALS)[1:]+["24:00"])})
        if st.form_submit_button("Save operating hours"):
            try:
                new = hours.to_dict("records")
                if copy and new:
                    for row in new:
                        row.update(Opens=new[0]["Opens"], Closes=new[0]["Closes"])
                if any(not r["Opens"] or not r["Closes"] or r["Opens"] >= r["Closes"] for r in new):
                    raise ValueError("Closing time must be after opening time.")
                updated = {**settings, "Opening times": [w for w in settings["Opening times"] if w not in old] + [{"Account": account, "Queue / skill": q, "Weekday": r["Day"], "Opens": r["Opens"], "Closes": r["Closes"]} for q in sorted(queues) for r in new]}
                save_settings(updated, settings)
                st.session_state["settings_baseline"] = updated
                st.session_state["settings_editor"] = revision + 1
                st.session_state["settings_saved"] = True
                st.rerun()
            except (ValueError, sqlite3.Error) as error:
                st.error(str(error))


def render_settings(settings):
    st.title("Settings")
    baseline = st.session_state.setdefault("settings_baseline", settings)
    if baseline != settings:
        st.warning("Settings changed in another session.")
        if st.button("Reload settings"):
            st.session_state.pop("settings_baseline", None)
            st.session_state["settings_editor"] = st.session_state.get("settings_editor", 0) + 1
            st.rerun()
    if st.session_state.pop("settings_saved", False):
        st.success("Settings saved.")
    revision = st.session_state.get("settings_editor", 0)
    settings_tab, imports_tab = st.tabs(["Configuration", "Imports"])
    with settings_tab, st.form(f"settings_{revision}"):
        sections = st.tabs(["Database", "Management"])
        edited = {}
        for table, columns in (("Accounts", SETTINGS_FIELDS["Accounts"]), ("Combined CT", CT_COLUMNS), ("Management", SETTINGS_FIELDS["Management"])):
            with sections[1 if table == "Management" else 0]:
                st.subheader("Contact types, queues / skills and opening times" if table == "Combined CT" else table)
                config = {}
                rows = baseline.get(table, [])
                if table == "Combined CT":
                    rows = combined_ct_rows(baseline)
                    st.caption("Enter the account and CT, then queue / skill and operating hours. Use one row per CT. Save settings, then configure operating days and hours below. Separate multiple queues with |. Accounts can be added above and saved together.")
                    config = {
                        "Weekday": st.column_config.SelectboxColumn(options=DAYS),
                        "Opens": st.column_config.SelectboxColumn(options=list(INTERVALS)),
                        "Closes": st.column_config.SelectboxColumn(options=list(INTERVALS)[1:] + ["24:00"]),
                        "Works on public holidays": st.column_config.SelectboxColumn(options=["Yes", "No", "Unspecified"]),
                    }
                frame = pd.DataFrame(rows, columns=columns, dtype="string")
                edited[table] = st.data_editor(frame, num_rows="dynamic", key=f"{table}_{revision}",
                                               hide_index=True, use_container_width=True, column_config=config, disabled=["Operating days & hours"] if table == "Combined CT" else False)
        if st.form_submit_button("Save settings", type="primary", disabled=baseline != settings):
            try:
                updated = {**baseline, **validated_settings(expand_ct_editor(edited, baseline))}
                save_settings(updated, baseline)
                st.session_state["settings_baseline"] = updated
                st.session_state["settings_editor"] = revision + 1
                st.session_state["settings_saved"] = True
                st.rerun()
            except (ValueError, sqlite3.Error) as error:
                st.error(str(error))

    with settings_tab:
        if baseline == settings:
            render_hours(settings, revision)
    with imports_tab:
        render_reference_imports(settings)


def opening_intervals(settings, account, ct_id):
    queues = {row["Queue / skill"] for row in settings["Queue skills"]
              if row["Account"] == account and row["CT ID"] == ct_id}
    windows = [row for row in settings["Opening times"]
               if row["Account"] == account and row["Queue / skill"] in queues]
    if not queues or queues - {row["Queue / skill"] for row in windows}:
        raise ValueError("Add at least one opening window for each queue assigned to this CT in Settings.")
    return {day: {interval for row in windows if row["Weekday"] == day
                  for interval in INTERVALS if row["Opens"] <= interval < row["Closes"]}
            for day in DAYS}


def forecast_filename(workday_id, account):
    account_name = "Swissccom" if account.casefold() == "swisscom" else re.sub(r"[^\w-]+", "_", account)
    return f"FC_NICE04A_{workday_id}_{account_name}.csv"


PLAN_METRICS = ("Required hours", "Planned hours", "Required contacts", "Planned contacts", "AHT (seconds)")
PLAN_TOTALS = PLAN_METRICS[:4]
EMPLOYEE_FIELDS = ("Employee", "Hours per day", "Rotation", "Availability")


def open_source(upload, key):
    upload.seek(0)
    if upload.name.lower().endswith(".csv"):
        frame = read_table(upload)
    else:
        with pd.ExcelFile(upload) as book:
            sheet = st.selectbox("Worksheet", book.sheet_names, key=f"{key}_sheet")
            frame = pd.read_excel(book, sheet_name=sheet)
    frame.columns = frame.columns.map(lambda value: str(value).strip())
    return frame


def map_source(frame, fields, key):
    columns = list(frame.columns)
    normalize = lambda label: re.sub(r"[^a-z0-9]", "", label.casefold())
    for field, aliases in fields.items():
        options = {normalize(label) for label in (field, *aliases)}
        default = next((i for i, col in enumerate(columns) if normalize(col) in options), None)
        yield field, st.selectbox(field, columns, index=default, key=f"{key}_{field}")


def parsed_dates(series, day_first):
    def parse(value):
        if isinstance(value, (int, float, np.number)) and not pd.isna(value):
            return pd.NaT
        iso = bool(re.match(r"^\d{4}-\d{2}-\d{2}", str(value)))
        return pd.to_datetime(value, errors="coerce", dayfirst=day_first and not iso)
    return series.map(parse).dt.normalize()


def interval_label(value):
    if pd.isna(value):
        return None
    if isinstance(value, (int, float, np.number)) and 0 <= value < 1:
        seconds = round(float(value) * 86400)
        return f"{seconds // 3600:02d}:{seconds // 60 % 60:02d}" if seconds < 86400 and seconds % 60 == 0 else None
    if hasattr(value, "hour"):
        return f"{value.hour:02d}:{value.minute:02d}" if value.second == 0 else None
    match = re.match(r"^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?(?=\s*[-–]|$)", str(value).strip(), re.I)
    if not match:
        return None
    hour, minute, second, period = match.groups()
    hour, minute = int(hour), int(minute)
    if minute > 59 or second not in (None, "00") or (period and not 1 <= hour <= 12) or hour > 23:
        return None
    if period:
        hour = hour % 12 + (12 if period.upper() == "PM" else 0)
    return f"{hour:02d}:{minute:02d}"


def write_import(settings, table, new_rows, matches):
    updated = {**settings, table: [row for row in settings[table] if not matches(row)] + new_rows}
    save_settings(updated, settings)
    st.session_state["settings_baseline"] = updated
    st.session_state["import_saved"] = True
    st.rerun()


def render_reference_imports(settings):
    if st.session_state.pop("import_saved", False):
        st.success("Import saved.")
    accounts = sorted(row["Account"] for row in settings["Accounts"])
    if accounts:
        st.subheader("Employee lists")
        account = st.selectbox("Employee account", accounts)
        existing = [row for row in settings["Employees"] if row["Account"] == account]
        st.caption(f"{len(existing)} employees saved. Importing replaces this account’s list.")
        employees = st.file_uploader("Employee list", type=["csv", "xlsx"])
        if employees:
            try:
                frame = open_source(employees, "employees")
                columns = dict(map_source(frame, {
                    "Employee": ("Name", "Employee Name", "Full name", "Agent"),
                    "Hours per day": ("Daily hours", "Contract hours per day"),
                    "Rotation": ("Shift rotation",),
                    "Availability": ("Available hours",),
                }, "employee_columns"))
                if st.button("Save employee list", disabled=not all(columns[field] for field in EMPLOYEE_FIELDS[:2])):
                    hours = pd.to_numeric(frame[columns["Hours per day"]], errors="coerce")
                    names = frame[columns["Employee"]].fillna("").astype(str).str.strip()
                    if frame.empty or (names == "").any() or not hours.between(0, 24, inclusive="right").all():
                        raise ValueError("Provide an employee name and daily hours greater than 0 and up to 24 on every row.")
                    rows = [{"Account": account, "Employee": names.iloc[i], "Hours per day": float(hours.iloc[i]),
                             **{field: str(frame[columns[field]].fillna("").iloc[i]) if columns[field] else ""
                                for field in EMPLOYEE_FIELDS[2:]}} for i in range(len(frame))]
                    write_import(settings, "Employees", rows, lambda row: row["Account"] == account)
            except (ValueError, ImportError, sqlite3.Error) as error:
                st.error(str(error))

    st.subheader("Annual holiday calendars")
    countries = sorted({"Kosovo"} | {row["Operating country"] for row in settings["Contact types"]
                                     if row.get("Operating country")}, key=str.casefold)
    country = st.selectbox("Holiday country", countries)
    year = int(st.number_input("Calendar year", 2000, 2100, datetime.date.today().year))
    matches = lambda row: row["Country"].casefold() == country.casefold() and row["Date"].startswith(f"{year}-")
    existing = [row for row in settings["Holidays"] if matches(row)]
    st.caption(f"{len(existing)} holidays saved. Importing replaces this country and year.")
    holidays = st.file_uploader("Public holidays", type=["csv", "xlsx"])
    if holidays:
        try:
            frame = open_source(holidays, "holidays")
            columns = dict(map_source(frame, {"Date": ("Holiday date",), "Holiday": ("Name", "Holiday name")}, "holiday_columns"))
            date_order = st.selectbox("Holiday date order", ("Day first", "Month first"))
            if st.button("Save holiday calendar", disabled=not all(columns.values())):
                dates = parsed_dates(frame[columns["Date"]], date_order == "Day first")
                names = frame[columns["Holiday"]].fillna("").astype(str).str.strip()
                if frame.empty or not dates.dt.year.eq(year).all() or (names == "").any():
                    raise ValueError("Every holiday needs a name and a valid date in the selected year.")
                rows = pd.DataFrame({"Country": country, "Date": dates.dt.strftime("%Y-%m-%d"), "Holiday": names})
                write_import(settings, "Holidays", rows.drop_duplicates().to_dict("records"), matches)
        except (ValueError, ImportError, sqlite3.Error) as error:
            st.error(str(error))


def read_plan_rows(frame, columns, month, day_first, ct_id):
    if columns.get("CT ID"):
        values = frame[columns["CT ID"]].astype(str).str.strip().str.replace(r"^0+(?=\d)", "", regex=True)
        values = values.str.replace(r"\.0+$", "", regex=True)
        frame = frame.loc[values.eq(ct_id)]
        if frame.empty:
            raise ValueError(f"The file contains no rows for CT {ct_id}.")
    dates = parsed_dates(frame[columns["Date"]], day_first)
    if dates.isna().any():
        raise ValueError("Date column contains unreadable dates.")
    in_month = dates.dt.to_period("M").eq(month)
    frame = frame.loc[in_month]
    intervals = frame[columns["Interval"]].map(interval_label)
    if intervals.isna().any():
        raise ValueError("Use interval start times such as 08:00, 08:15 or 8:00 AM.")
    result = pd.DataFrame({"Date": dates.loc[in_month], "Interval": intervals})
    for metric in PLAN_METRICS:
        if not columns.get(metric):
            continue
        values = frame[columns[metric]].replace(r"^\s*$", np.nan, regex=True)
        if metric.endswith("hours") and pd.api.types.is_timedelta64_dtype(values):
            numeric = values.dt.total_seconds() / 3600
        else:
            numeric = pd.to_numeric(values, errors="coerce")
        if (values.notna() & numeric.isna()).any() or (numeric.dropna() < 0).any() or not np.isfinite(numeric.dropna()).all():
            raise ValueError(f"{metric} must contain nonnegative numbers or blanks.")
        result[metric] = numeric
    metrics = [metric for metric in PLAN_METRICS if metric in result]
    return result.dropna(subset=metrics, how="all")


def plan_summary(rows, by=None):
    values = rows[list(PLAN_TOTALS)].copy()
    has_contacts = rows["Planned contacts"].gt(0)
    unknown_weight = rows["Planned contacts"].isna() & rows["AHT (seconds)"].notna()
    values["_weighted"] = rows["AHT (seconds)"].mul(rows["Planned contacts"]).where(has_contacts, 0)
    values["_aht_incomplete"] = (has_contacts & rows["AHT (seconds)"].isna()) | unknown_weight
    if by:
        totals = values.groupby(rows[by]).sum(min_count=1)
    else:
        totals = values.sum(min_count=1).to_frame().T
    totals["AHT (seconds)"] = totals["_weighted"].div(totals["Planned contacts"].where(totals["Planned contacts"].gt(0)))
    totals.loc[totals["_aht_incomplete"].gt(0), "AHT (seconds)"] = np.nan
    totals["Hours gap"] = totals["Planned hours"] - totals["Required hours"]
    totals["Contacts gap"] = totals["Planned contacts"] - totals["Required contacts"]
    return totals.drop(columns=["_weighted", "_aht_incomplete"])


def write_plan_workbook(details, daily, totals, day_rows, employees, holidays, metadata):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl", date_format="YYYY-MM-DD", datetime_format="YYYY-MM-DD") as writer:
        tables = {"Summary": totals, "Daily": daily, "Intervals": details, "Selected day": day_rows,
                  "Employees": employees, "Holidays": holidays, "Report details": metadata}
        for sheet, frame in tables.items():
            frame.to_excel(writer, sheet_name=sheet, index=False)
            ws = writer.sheets[sheet]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for column in ws.columns:
                ws.column_dimensions[column[0].column_letter].width = min(42, max(14, len(str(column[0].value)) + 3))
                for cell in column:
                    if cell.data_type in ("f", "e") and isinstance(cell.value, str):
                        cell.data_type = "s"
        for sheet in ("Daily", "Selected day"):
            ws = writer.sheets[sheet]
            if ws.max_row < 2:
                continue
            headers = {cell.value: cell.column for cell in ws[1]}
            chart_metrics = (("Hours", PLAN_TOTALS[:2]), ("Contacts", PLAN_TOTALS[2:]), ("AHT", ("AHT (seconds)",)))
            for offset, (title, metrics) in enumerate(chart_metrics):
                chart = LineChart()
                chart.title = f"{sheet} {title}"
                chart.display_blanks = "gap"
                for metric in metrics:
                    chart.add_data(Reference(ws, min_col=headers[metric], min_row=1, max_row=ws.max_row), titles_from_data=True)
                chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=ws.max_row))
                ws.add_chart(chart, f"L{2 + offset * 16}")
    return output.getvalue()


def render_plan(settings, account, ct, workday_id):
    controls = st.columns(2)
    today = datetime.date.today()
    year = controls[0].number_input("Year", 2000, 2100, today.year, key="plan_year")
    month_number = controls[1].selectbox("Month", range(1, 13), index=today.month - 1,
                                         format_func=lambda number: calendar.month_name[number], key="plan_month")
    month = pd.Period(year=int(year), month=month_number, freq="M")
    dates = pd.date_range(month.start_time, month.end_time.normalize())
    country = ct.get("Operating country", "")
    holiday_policy = ct.get("Works on public holidays", "") or "Unspecified"
    holiday_countries = {name.casefold() for name in ("Kosovo", country) if name}
    annual = [row for row in settings["Holidays"] if row["Country"].casefold() in holiday_countries
              and row["Date"].startswith(str(year))]
    holidays = pd.DataFrame([row for row in annual if row["Date"].startswith(str(month))],
                            columns=["Date", "Country", "Holiday"]).sort_values(["Date", "Country"])
    holidays["CT works on public holidays"] = holiday_policy
    employees = pd.DataFrame([row for row in settings["Employees"] if row["Account"] == account],
                             columns=["Account", *EMPLOYEE_FIELDS])
    st.caption(f"Operating country · {country or 'Unspecified'} | CT works on public holidays · {holiday_policy}")
    report_tab, people_tab, holiday_tab = st.tabs(["Coverage", "Employees", "Public holidays"])
    with people_tab:
        if employees.empty:
            st.info("Import this account’s employee list in Settings → Imports.")
        else:
            counts = employees.groupby("Hours per day").size().rename("Employees").reset_index()
            st.dataframe(counts, hide_index=True)
            st.dataframe(employees, hide_index=True)
    with holiday_tab:
        missing = holiday_countries - {row["Country"].casefold() for row in annual}
        if not country:
            st.info("Set the operating country for this CT in Settings.")
        if missing:
            st.warning(f"Import the {year} holiday calendar for {', '.join(sorted(missing))}.")
        if len(holidays):
            st.dataframe(holidays, hide_index=True)
        elif not missing and country:
            st.info("The imported calendars have no holidays in this month.")

    with report_tab:
        uploaded = st.file_uploader("NICE interval files for this account and CT", type=["csv", "xlsx"],
                                    accept_multiple_files=True, key=f"plan_files_{(account, ct['CT ID'])!r}")
        if not uploaded:
            return
        st.caption("Map each file to its source columns. Files without a CT ID column should contain only the selected CT.")
        parts = []
        for index, upload in enumerate(uploaded):
            key = f"plan_{account}_{ct['CT ID']}_{index}_{upload.name}"
            with st.expander(upload.name):
                try:
                    frame = open_source(upload, key)
                    fields = {"Date": ("Day", "Calendar date"), "Interval": ("Time", "Start time", "Interval start"),
                              "CT ID": ("CT #", "Call Type ID", "Contact Type ID"),
                              "Required hours": ("Requirements in Hours", "Requirement Hours"),
                              "Planned hours": ("Planed in Hours", "Planned in Hours", "Scheduled hours"),
                              "Required contacts": ("Requirements in Contacts", "Requirement Contacts"),
                              "Planned contacts": ("Planed in Contacts", "Planned in Contacts", "Scheduled contacts"),
                              "AHT (seconds)": ("AHT", "Average Handle Time")}
                    columns = dict(map_source(frame, fields, key))
                    date_order = st.selectbox("Date order", ("Day first", "Month first"), key=f"{key}_order")
                    chosen = [value for value in columns.values() if value is not None]
                    if not columns["Date"] or not columns["Interval"] or not any(columns[m] for m in PLAN_METRICS):
                        st.info("Select Date, Interval and at least one metric.")
                        return
                    if len(set(chosen)) != len(chosen):
                        raise ValueError("Map each source column only once.")
                    parts.append(read_plan_rows(frame, columns, month, date_order == "Day first", ct["CT ID"]))
                except (ValueError, ImportError) as error:
                    st.error(str(error))
                    return
        combined = pd.concat(parts, ignore_index=True).reindex(columns=["Date", "Interval", *PLAN_METRICS])
        if combined.empty:
            st.info("No mapped values were found for the selected month.")
            return
        counts = combined.groupby(["Date", "Interval"])[list(PLAN_METRICS)].count()
        if counts.gt(1).any().any():
            st.error("A metric appears more than once for the same date and interval. Check for overlapping files or filter the source to one row per CT and interval.")
            return
        rows = combined.groupby(["Date", "Interval"], as_index=False)[list(PLAN_METRICS)].first()
        rows["Hours gap"] = rows["Planned hours"] - rows["Required hours"]
        rows["Contacts gap"] = rows["Planned contacts"] - rows["Required contacts"]
        totals = plan_summary(rows)
        daily = plan_summary(rows, "Date").reindex(dates).rename_axis("Date").reset_index()
        holiday_by_date = {date: " | ".join(f"{item['Country']}: {item['Holiday']}" for item in group.to_dict("records"))
                           for date, group in holidays.groupby("Date")}
        daily["Public holidays"] = daily["Date"].dt.strftime("%Y-%m-%d").map(holiday_by_date).fillna("")
        daily["CT works on public holidays"] = daily["Public holidays"].map(lambda value: holiday_policy if value else "")
        daily["Imported intervals"] = daily["Date"].map(rows.groupby("Date").size()).fillna(0).astype(int)
        st.subheader("Monthly totals")
        st.caption("Totals use imported values. AHT is weighted by planned contacts. Blank cells indicate unavailable values.")
        st.dataframe(totals, hide_index=True)
        st.subheader("Daily coverage")
        st.dataframe(daily, hide_index=True)
        st.line_chart(daily, x="Date", y=list(PLAN_TOTALS[:2]), x_label="Date", y_label="Hours")
        st.line_chart(daily, x="Date", y=list(PLAN_TOTALS[2:]), x_label="Date", y_label="Contacts")
        if daily["AHT (seconds)"].notna().any():
            st.line_chart(daily, x="Date", y="AHT (seconds)", y_label="AHT (seconds)")
        with st.expander("All imported intervals for the month"):
            st.dataframe(rows, hide_index=True)
        days = sorted(rows["Date"].unique())
        selected = st.selectbox("Interval chart date", days, format_func=lambda value: pd.Timestamp(value).strftime("%d.%m.%Y"))
        day_rows = rows.loc[rows["Date"].eq(selected)].drop(columns="Date")
        st.dataframe(day_rows, hide_index=True)
        st.line_chart(day_rows, x="Interval", y=list(PLAN_TOTALS[:2]), y_label="Hours")
        st.line_chart(day_rows, x="Interval", y=list(PLAN_TOTALS[2:]), y_label="Contacts")
        if day_rows["AHT (seconds)"].notna().any():
            st.line_chart(day_rows, x="Interval", y="AHT (seconds)", y_label="AHT (seconds)")
        metadata = pd.DataFrame({"Field": ["Account", "CT ID", "CT name", "Month", "Operating country",
                                           "Works on public holidays", "Holiday calendars missing", "Interval chart date", "Workday ID",
                                           "AHT aggregation", "Totals"],
                                 "Value": [account, ct["CT ID"], ct["CT name"], str(month), country or "Unspecified",
                                           holiday_policy, ", ".join(sorted(missing)), str(pd.Timestamp(selected).date()), workday_id,
                                           "Weighted by planned contacts", "Imported values only. Blanks indicate unavailable values."]})
        safe_account = re.sub(r"[^\w-]+", "_", account)
        st.download_button("Download Plan Overview Excel",
                           data=write_plan_workbook(rows, daily, totals, day_rows, employees, holidays, metadata),
                           file_name=f"Plan_Overview_{workday_id}_{safe_account}_CT{ct['CT ID']}_{month}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


st.set_page_config(page_title="Ohara WFM", layout="wide")
try:
    settings = read_settings()
except sqlite3.Error as error:
    st.error(f"Could not open the settings database. {error}")
    st.stop()

if st.sidebar.button("Settings"):
    st.session_state["page"] = "Settings"
if st.sidebar.button("Home"):
    st.session_state["page"] = "Home"

page = st.session_state.get("page", "Home")
if page == "Settings":
    render_settings(settings)
    st.stop()

people = {row["Workday ID"]: row for row in settings["Management"]}
if page == "Home":
    st.title("Welcome to Ohara’s World")
    if not people:
        st.info("Add your team under Settings → Management to get started.")
        st.stop()

    names = {key: f"{person['Name']} {person['Surname']}" for key, person in people.items()}
    counts = Counter(names.values())
    name_labels = {key: name if counts[name] == 1 else f"{name} ({people[key]['Email']})"
                   for key, name in names.items()}
    if len(set(name_labels.values())) != len(name_labels):
        name_labels = {key: f"{label} ({key})" for key, label in name_labels.items()}
    person_id = st.selectbox("Your name", sorted(people, key=name_labels.get),
                             format_func=name_labels.get, index=None,
                             key="home_person", placeholder="Select your name")
    topic = st.radio("What are you working on?", TOPICS, index=None)
    if st.button("Open workspace", type="primary", disabled=not (person_id and topic)):
        st.session_state["selected_person"] = person_id
        st.session_state["page"] = topic
        st.rerun()
    st.stop()

person_id = st.session_state.get("selected_person")
if person_id not in people:
    st.session_state["page"] = "Home"
    st.rerun()

person = people[person_id]
st.sidebar.caption(f"{person['Name']} {person['Surname']}")
st.title(page)

if page == "Forecast Achievement":
    st.info("The report and export will be added once the source and expected output formats are available.")

if page == "Forecast Achievement":
    for uploaded in st.file_uploader("Source files", type=["csv", "xlsx"],
                                    accept_multiple_files=True, key=page):
        with st.expander(uploaded.name):
            try:
                st.dataframe(read_table(uploaded).head(25), use_container_width=True)
            except Exception as error:
                st.error(f"Could not read the file. {error}")
    st.stop()

accounts = sorted(row["Account"] for row in settings["Accounts"])
if not accounts:
    st.info("Add an account under Settings → Database.")
    st.stop()
account = st.selectbox("Account", accounts)
contact_types = {row["CT ID"]: row["CT name"] for row in settings["Contact types"]
                 if row["Account"] == account}
if not contact_types:
    st.info("Add a contact type for this account under Settings → Database.")
    st.stop()
ct_id = st.selectbox("Contact type", list(contact_types),
                     format_func=lambda key: f"{contact_types[key]} ({key})", key=f"ct_{account}")
if page == "Plan Overview":
    ct = next(row for row in settings["Contact types"] if row["Account"] == account and row["CT ID"] == ct_id)
    render_plan(settings, account, ct, person_id)
    st.stop()
try:
    open_intervals = opening_intervals(settings, account, ct_id)
except ValueError as error:
    st.info(str(error))
    st.stop()

# ---------------------------------------------------------
# SIDEBAR
# ---------------------------------------------------------
st.sidebar.header("📅 Planning Period")
month_names = ["January", "February", "March", "April", "May", "June",
               "July", "August", "September", "October", "November", "December"]
selected_month_name = st.sidebar.selectbox("Select Planning Month", month_names, index=11)
month_num = month_names.index(selected_month_name) + 1
year = int(st.sidebar.number_input("Year", min_value=2024, max_value=2035, value=2026, step=1))

st.sidebar.header("⚙️ Account Parameters")
aht = st.sidebar.number_input("Average Handle Time (Seconds)", min_value=1, value=600, step=10)
target_sl = st.sidebar.slider("Target Service Level (%)", 50, 99, 80)
target_time = st.sidebar.number_input("Target Answer Time (Seconds)", min_value=0, value=20)
max_occ_pct = st.sidebar.slider("Max Occupancy (%)", 50, 100, 85)
ioo = st.sidebar.number_input("In-Office Overhead (%)", min_value=0.0, max_value=99.0, value=14.33)
ooo = st.sidebar.number_input("Out-of-Office Overhead (%)", min_value=0.0, max_value=99.0, value=16.0)
shrinkage_basis = st.sidebar.selectbox(
    "Shrinkage basis", ["Same base: add IOO + OOO", "Sequential: IOO after OOO"],
    help="Use addition only if both percentages refer to the same contracted-hours base. Sequential means IOO is a share of attendance hours.")
total_shrinkage = (ioo + ooo if shrinkage_basis.startswith("Same")
                   else 100 * (1 - (1 - ioo / 100) * (1 - ooo / 100)))
if total_shrinkage >= 100:
    st.error("Combined shrinkage must be below 100%.")
    st.stop()
weekly_contract_hours = st.sidebar.number_input("Contract hours per FTE per week", min_value=0.5, value=40.0, step=0.5)

st.sidebar.header("📈 Forecast Settings")
forecast_unit = st.sidebar.selectbox(
    "Monthly forecast unit", ["Contacts", "Workload Minutes", "Workload Hours"],
    help="Minutes and hours mean contact handling workload, before occupancy and shrinkage.")
monthly_forecast_input = st.sidebar.number_input(
    f"Forecast for selected month — {forecast_unit} (0 = use history)",
    min_value=0.0, value=0.0, step=100.0 if forecast_unit != "Workload Hours" else 10.0,
    key=f"monthly_forecast_{forecast_unit}",
    help="The selected month's total is distributed using historical weekday weights and interval shares.")
monthly_target = forecast_to_contacts(monthly_forecast_input, forecast_unit, aht)
if monthly_forecast_input > 0:
    st.sidebar.caption(f"Equivalent: {monthly_target:,.2f} contacts | "
                       f"{monthly_target * aht / 60:,.2f} workload minutes | "
                       f"{monthly_target * aht / 3600:,.2f} workload hours")
aggregation = st.sidebar.selectbox("History aggregation per weekday", ["Mean", "Median"],
                                   help="Median is more robust against outlier days (outages, campaigns).")
drop_zero_days = st.sidebar.checkbox("Ignore dates with 0 calls in history", value=True)
weeks_in_file = st.sidebar.number_input(
    "Weeks covered by file (only if file has NO date column)", min_value=1, value=1, step=1)

st.sidebar.header("🔄 Rotation Cycle")
rotation_weeks = st.sidebar.slider("Rotation Cycle Length (Weeks)", 2, 10, 10)

st.sidebar.header("📁 Data Sources")
verteilung_file = st.sidebar.file_uploader("Historical contacts for the selected CT (.xlsx/.csv)",
                                           type=["xlsx", "csv"], key=f"history_{(account, ct_id)!r}")
verfuegbarkeit_file = st.sidebar.file_uploader("Upload Verfügbarkeitsliste (.xlsx/.csv)",
                                               type=["xlsx", "csv"], key="verfuegbarkeit")

st.markdown("---")

# ---------------------------------------------------------
# CALENDAR (1st of month to the final Sunday)
# ---------------------------------------------------------
days_in_month = calendar.monthrange(year, month_num)[1]
start_date = datetime.date(year, month_num, 1)
end_of_month_date = datetime.date(year, month_num, days_in_month)
end_date = end_of_month_date + datetime.timedelta(days=(6 - end_of_month_date.weekday()) % 7)

date_list = []
curr = start_date
while curr <= end_date:
    date_list.append(curr)
    curr += datetime.timedelta(days=1)
in_month_dates = [d for d in date_list if d.month == month_num]

# ---------------------------------------------------------
# HISTORY -> TYPICAL DAY PER WEEKDAY
# ---------------------------------------------------------
daily_curves = {day: {i: DEFAULT_PROFILE[day] for i in INTERVALS} for day in DAYS}
diag = None
file_parsed = False

if verteilung_file is not None:
    try:
        df_hist = read_history_table(verteilung_file)
        daily_curves, diag = build_weekday_curves(df_hist, aggregation, weeks_in_file, drop_zero_days)
        file_parsed = True
        st.sidebar.success("✅ History loaded and averaged per weekday.")
    except Exception as e:
        st.sidebar.error(f"❌ Error reading file: {e}")
        st.stop()

if file_parsed:
    missing_open_days = [day for day in diag["missing_weekdays"] if open_intervals[day]]
    if missing_open_days:
        st.error("History is missing for configured open weekdays: " + ", ".join(missing_open_days))
        st.stop()
    excluded_calls = sum(volume for day, curve in daily_curves.items()
                         for interval, volume in curve.items() if interval not in open_intervals[day])
    if excluded_calls:
        st.warning("The historical profile has contacts outside the configured hours. Those intervals are excluded before scaling.")
for day in DAYS:
    daily_curves[day] = {interval: daily_curves[day].get(interval, 0.0) if interval in open_intervals[day] else 0.0
                        for interval in INTERVALS}
if not file_parsed:
    st.warning("DEMO DATA — upload history before using results for planning.")
    st.sidebar.info("No valid history loaded – using default demo profile.")

# ---------------------------------------------------------
# FORECAST: scale history to the monthly target (if given)
# ---------------------------------------------------------
history_month_calls = sum(sum(daily_curves[WEEKDAY_FULL[d.weekday()]].values()) for d in in_month_dates)
if history_month_calls <= 0:
    st.error("No positive historical volume is available for this month. Check the history and selected period.")
    st.stop()
scale = (monthly_target / history_month_calls) if (monthly_target > 0 and history_month_calls > 0) else 1.0

forecast = {}  # date -> {interval: calls}
for dt in date_list:
    base = daily_curves[WEEKDAY_FULL[dt.weekday()]]
    forecast[dt] = {i: base.get(i, 0.0) * scale for i in INTERVALS}

# ---------------------------------------------------------
# MATRICES
# ---------------------------------------------------------
dict_mins = {i: {} for i in INTERVALS}
dict_calls = {i: {} for i in INTERVALS}
dict_net = {i: {} for i in INTERVALS}
dict_gross = {i: {} for i in INTERVALS}

for dt in date_list:
    col_tuple = (f"{dt.day:02d}", WEEKDAY_ABBR[dt.weekday()])
    for interval in INTERVALS:
        calls = forecast[dt][interval]
        net = agents_required(calls, aht, target_sl / 100, target_time, max_occ_pct / 100)
        gross = math.ceil(net / (1 - total_shrinkage / 100)) if net > 0 else 0
        dict_mins[interval][col_tuple] = round(calls * aht / 60, 1)
        dict_calls[interval][col_tuple] = round(calls, 1)
        dict_net[interval][col_tuple] = net
        dict_gross[interval][col_tuple] = gross

df_matrix_mins = pd.DataFrame(dict_mins).T
df_matrix_calls = pd.DataFrame(dict_calls).T
df_matrix_net = pd.DataFrame(dict_net).T
df_matrix_gross = pd.DataFrame(dict_gross).T
columns_multiindex = pd.MultiIndex.from_tuples(df_matrix_mins.columns, names=["Date", "Day"])
for _df in (df_matrix_mins, df_matrix_calls, df_matrix_net, df_matrix_gross):
    _df.columns = columns_multiindex

# ---------------------------------------------------------
# EXECUTIVE METRICS (only days that belong to the selected month)
# ---------------------------------------------------------
total_monthly_calls = sum(sum(forecast[d].values()) for d in in_month_dates)
workload_hours = total_monthly_calls * aht / 3600
fte_hours_month = weekly_contract_hours * days_in_month / 7
required_fte_workload = workload_hours / (1 - total_shrinkage / 100) / fte_hours_month

in_month_cols = [(f"{d.day:02d}", WEEKDAY_ABBR[d.weekday()]) for d in in_month_dates]
gross_agent_halfhours = df_matrix_gross[in_month_cols].to_numpy().sum()
required_fte_erlang = (gross_agent_halfhours * 0.5) / fte_hours_month

st.subheader(f"📊 Executive Overview — {selected_month_name} {year}")
c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Total Monthly Calls", f"{int(round(total_monthly_calls)):,}")
c2.metric("FTE (workload only)", f"{required_fte_workload:.2f}")
c3.metric("FTE (Erlang C, SL-based)", f"{required_fte_erlang:.2f}",
          help="Interval-by-interval staffing that actually meets the service level target. "
               "This is an interval staffing-hours estimate, not a feasible roster. Shift patterns, breaks, skills and leave can increase the roster requirement.")
c4.metric("Target SL", f"{target_sl}% in {target_time}s")
c5.metric("Total Shrinkage", f"{round(total_shrinkage, 2)}%")
st.caption(f"Monthly handling workload: {workload_hours * 60:,.2f} minutes / {workload_hours:,.2f} hours. "
           "AHT includes handling time per contact; occupancy and shrinkage affect required staffing, not forecast volume.")
if monthly_forecast_input > 0:
    actual_in_unit = (total_monthly_calls if forecast_unit == "Contacts" else
                      workload_hours * 60 if forecast_unit == "Workload Minutes" else workload_hours)
    st.caption(f"Forecast reconciliation: entered {monthly_forecast_input:,.2f} {forecast_unit.lower()} | "
               f"distributed {actual_in_unit:,.2f} | difference {actual_in_unit - monthly_forecast_input:,.6f}. "
               "Only dates in the selected month are counted.")

with st.expander("🔎 Data check — what did the app read from your file?", expanded=(diag is not None)):
    if diag is None:
        st.write("No file loaded. Demo profile is used.")
    else:
        st.write(f"**Source:** `{diag['source_sheet']}`, header row {diag['header_row']} | "
                 f"**Offered calls read:** {diag['source_calls']:,.0f}")
        st.caption("15-minute rows are summed into 30-minute buckets before averaging dates of the same weekday. Dates entirely absent from the file are not assumed to be zero-call days.")
        st.write(f"**Columns used** → time: `{diag['time_col']}` | "
                 f"date: `{diag['date_col']}` | weekday: `{diag['day_col']}` | VQ: `{diag['vq_col']}`")
        st.write(f"Rows in file: **{diag['rows_total']:,}** | rows used: **{diag['rows_used']:,}** | "
                 f"bad time: {diag['rows_bad_time']:,} | bad date/weekday: {diag['rows_bad_day']:,} | "
                 f"non-numeric VQ: {diag['rows_bad_vq']:,}")
        if diag.get("dates_in_file") is not None:
            st.write(f"Distinct dates in history: **{diag['dates_in_file']}** "
                     f"(zero-call days dropped: {diag.get('zero_days_dropped', 0)})")
        else:
            st.warning("File has no date column → totals were divided by 'Weeks covered by file' in the sidebar. "
                       "Make sure that number is correct.")
        if diag["missing_weekdays"]:
            st.warning(f"No history for: {', '.join(diag['missing_weekdays'])}")
        summary = pd.DataFrame({
            "Dates/weeks used": [diag["dates_per_weekday"][d] for d in DAYS],
            "Avg calls per day": [round(sum(daily_curves[d].values()), 1) for d in DAYS],
        }, index=DAYS)
        st.dataframe(summary, use_container_width=True)
    if monthly_target > 0:
        st.info(f"Monthly forecast {monthly_forecast_input:,.2f} {forecast_unit.lower()} "
                f"= {monthly_target:,.2f} contacts vs. history-based {history_month_calls:,.2f} contacts "
                f"→ scale factor {scale:.3f}")

st.markdown("---")

# ---------------------------------------------------------
# TABS
# ---------------------------------------------------------
tab1, tab2, tab3, tab4 = st.tabs([
    "🧮 Monthly Distribution Matrix",
    "📈 Staffing Requirements",
    "📋 Agent File Preview",
    "🔄 Rotation Example"
])

with tab1:
    st.header(f"🧮 Monthly Calendar Matrix — {selected_month_name} {year}")
    st.write("Vertical: 30-minute intervals (00:00 – 24:00) | Row 1: Calendar Date | Row 2: Weekday Abbreviation "
             "| Days after month end are only shown to complete the last week.")

    metric_choice = st.radio(
        "Select Display Metric:",
        ["Workload Minutes (Min)", "Workload Hours (h)", "Call Volume (Calls)", "Net Required FTE", "Gross Required FTE (with Shrinkage)"],
        horizontal=True
    )

    if metric_choice == "Workload Minutes (Min)":
        show = df_matrix_mins.copy()
        show.loc["Total"] = show.sum()
        st.dataframe(show, use_container_width=True)
    elif metric_choice == "Workload Hours (h)":
        # Use unrounded forecasts rather than the rounded minutes display.
        show = pd.DataFrame({
            (f"{d.day:02d}", WEEKDAY_ABBR[d.weekday()]):
                {i: forecast[d][i] * aht / 3600 for i in INTERVALS}
            for d in date_list
        })
        show.columns = columns_multiindex
        show.loc["Total"] = show.sum()
        st.dataframe(show, use_container_width=True)
    elif metric_choice == "Call Volume (Calls)":
        show = df_matrix_calls.copy()
        show.loc["Total"] = show.sum()
        st.dataframe(show, use_container_width=True)
    elif metric_choice == "Net Required FTE":
        st.dataframe(df_matrix_net, use_container_width=True)
    else:
        st.dataframe(df_matrix_gross, use_container_width=True)

    st.markdown("---")
    st.subheader("📥 Forecast CSV Export")
    st.caption("Forecast contacts and AHT only; this does not export agent schedules or days off. Confirm the format with your NICE import configuration.")
    st.caption(f"Exports {date_list[0]:%d.%m.%Y}–{date_list[-1]:%d.%m.%Y}, with 48 rows per day.")
    if file_parsed:
        export_filename = forecast_filename(person_id, account)
        st.caption(export_filename)
        df_export = build_forecast_export(forecast, date_list, int(ct_id), aht)
        st.download_button(
            label="Download NICE forecast CSV",
            data=df_export.to_csv(index=False).encode("utf-8"),
            file_name=export_filename,
            mime="text/csv",
        )
    else:
        st.info("Upload historical contacts to enable the export.")

with tab2:
    st.header(f"📈 Daily Interval Workload Chart — {selected_month_name} {year}")
    selected_chart_idx = st.slider("Select Day to Plot:", 1, len(date_list), 1)
    dt_chart = date_list[selected_chart_idx - 1]
    col_tuple_chart = (f"{dt_chart.day:02d}", WEEKDAY_ABBR[dt_chart.weekday()])
    st.caption(f"{dt_chart.strftime('%A, %d.%m.%Y')} — "
               f"{int(round(sum(forecast[dt_chart].values()))):,} calls forecast")
    df_chart_plot = pd.DataFrame({
        "Gross Required FTE": df_matrix_gross[col_tuple_chart],
        "Net On-Queue FTE Target": df_matrix_net[col_tuple_chart]
    }, index=INTERVALS)
    st.line_chart(df_chart_plot)
    st.caption("Required staffing only. Scheduled staffing and actual available capacity are not yet loaded.")

with tab3:
    st.header("📋 Agent File Preview")
    st.info("This version previews the file only. Agent constraints are not yet applied to staffing or rotations.")
    if verfuegbarkeit_file is not None:
        try:
            df_agents = read_table(verfuegbarkeit_file)
            st.success("Loaded Verfügbarkeitsliste!")
            st.dataframe(df_agents, use_container_width=True)
        except Exception as e:
            st.error(f"Error parsing file: {e}")
    else:
        st.info("💡 Upload `Verfügbarkeitsliste.xlsx` in the sidebar to auto-populate exact agent names.")

with tab4:
    st.header(f"🔄 Rotation Example ({rotation_weeks}-Week Cycle)")
    st.warning("Illustration only: not calculated from agent availability, skills, contracts or demand. Do not use as an approved schedule.")
    st.markdown("""
**Color-Coded Shift Legend:**
* 🔵 **Morning:** `07:00 - 15:30` | 🟢 **Day:** `08:30 - 17:00` | 🟠 **Evening:** `12:00 - 20:30` | 🟣 **Late Evening:** `13:30 - 22:00` | 🔷 **EoB Closing:** `14:00 - 22:00`
""")
    selected_week = st.selectbox("Select Week to View Daily Coverage (Mon - Sun):",
                                 [f"Week {w}" for w in range(1, rotation_weeks + 1)])
    week_idx = int(selected_week.split(" ")[1])

    pt_half1_shift = "08:00 - 13:00 (Start 08:00)" if week_idx % 2 != 0 else "17:00 - 22:00 (EoB Close)"
    pt_half2_shift = "17:00 - 22:00 (EoB Close)" if week_idx % 2 != 0 else "08:00 - 13:00 (Start 08:00)"

    rotation_schedule = {
        "Cohort Group": [
            "ChildU1 / ChildU2 (Restricted)",
            "Minors (U18_PT_5 & U18_PT_4)",
            "Part-Time Group 1 (50% Split)",
            "Part-Time Group 2 (50% Split)",
            "Flexible Full-Time Group A",
            "Flexible Full-Time Group B"
        ]
    }

    for day in DAYS:
        if day in ["Saturday", "Sunday"]:
            rotation_schedule[day] = [
                "OFF", "OFF",
                "08:00 - 13:00" if week_idx % 2 != 0 else "OFF",
                "OFF" if week_idx % 2 != 0 else "08:00 - 13:00",
                "08:30 - 17:00" if week_idx % 2 == 0 else "OFF",
                "OFF" if week_idx % 2 == 0 else "13:30 - 22:00"
            ]
        else:
            rotation_schedule[day] = [
                "🟢 Day (08:30-17:00)",
                "🔵 Morning (<5h, off <20:00)",
                pt_half1_shift,
                pt_half2_shift,
                "🔵 Morning (07:00-15:30)" if week_idx % 3 == 1 else ("🟢 Day (08:30-17:00)" if week_idx % 3 == 2 else "🟣 Late (13:30-22:00)"),
                "🟣 Late (13:30-22:00)" if week_idx % 3 == 1 else ("🔵 Morning (07:00-15:30)" if week_idx % 3 == 2 else "🟢 Day (08:30-17:00)")
            ]

    df_week_view = pd.DataFrame(rotation_schedule)
    st.dataframe(df_week_view, use_container_width=True)
