"""
MTN Nigeria Dashboard Engine
============================
Reads the raw CSV exports and produces a single computed JSON payload
that the HTML dashboard (dashboard.html) renders.

Usage:
    python engine.py "<data_folder>" "<output_folder>"

If no arguments given, defaults to the current folder for both.
"""
import sys, os, json, calendar, re, difflib, datetime as dt
import pandas as pd
import numpy as np
import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

pd.options.mode.chained_assignment = None

# ---------------------------------------------------------------------------
# Generic helpers
# ---------------------------------------------------------------------------

def to_num(series):
    """Force a column to numeric, stripping commas/quotes/spaces, coercing text to 0."""
    return pd.to_numeric(
        series.astype(str).str.replace(",", "", regex=False).str.strip(),
        errors="coerce"
    ).fillna(0)


def parse_dates(series):
    """Parse dates that may arrive as M/D/YYYY, YYYY-MM-DD, or D-Mon-YY."""
    s = series.astype(str).str.strip()
    out = pd.to_datetime(s, errors="coerce", format="mixed", dayfirst=False)
    # retry anything that failed with dayfirst
    bad = out.isna()
    if bad.any():
        out2 = pd.to_datetime(s[bad], errors="coerce", dayfirst=True)
        out.loc[bad] = out2
    return out


def mon_yy(d):
    return d.strftime("%b'%y")


def fy_label(d):
    # Comviva FY: Apr(Y) - Mar(Y+1) => FY'(Y+1 last2digits)
    yy = d.year + 1 if d.month >= 4 else d.year
    return f"FY'{str(yy)[2:]}"


def ddmy(d):
    # d-m-yy e.g. 3-6-25
    return f"{d.day}-{d.month}-{str(d.year)[2:]}"


def month_key(d):
    return (d.year, d.month)


def days_in_month(year, month):
    return calendar.monthrange(year, month)[1]


def safe_div(a, b):
    return round(a / b, 4) if b else 0


MONTH_CAP = 24          # max months ever surfaced to the UI month-filter
RECENT_MONTHS_DAILY = 3  # daily/date-wise columns cover this many trailing calendar months


def cap_months(months_sorted, cap=MONTH_CAP):
    return months_sorted[-cap:] if len(months_sorted) > cap else months_sorted


def _row_zero_over_labels(row, labels, key="month_vals"):
    """True if every value for `row[key]` at the given labels is numeric and
    they sum to 0 (i.e. no activity at all in that window). Rows containing
    a non-numeric value (e.g. a pre-formatted percentage string) are never
    considered zero here, since "average is 0" isn't meaningful for those."""
    vals = row.get(key, {})
    got = [vals.get(lbl, 0) for lbl in labels]
    if not got:
        return False
    if any(not isinstance(v, (int, float)) for v in got):
        return False
    return sum(got) == 0


def drop_zero_recent_rows(rows, recent_labels, key="month_vals", protect_keys=None):
    """Remove rows whose values over the most-recent `recent_labels` (last 3
    calendar months, by convention) are all zero - i.e. no activity in the
    recent window. `protect_keys(row) -> bool` can mark rows (e.g. grand
    totals) that must never be dropped even if zero."""
    if not recent_labels:
        return rows
    protect_keys = protect_keys or (lambda r: False)
    return [r for r in rows if protect_keys(r) or not _row_zero_over_labels(r, recent_labels, key)]


def month_start_back(year, month, back):
    """Return (year, month) of `back` calendar months before (year, month)."""
    total = year * 12 + (month - 1) - back
    y, m = divmod(total, 12)
    return y, m + 1


def recent_window_dates(date_series, n_months=RECENT_MONTHS_DAILY, max_date=None):
    """All distinct normalized dates in `date_series` falling within the last
    n_months calendar months (inclusive of the month containing max_date)."""
    date_series = date_series.dropna()
    if date_series.empty:
        return []
    if max_date is None:
        max_date = date_series.max()
    y, m = month_start_back(max_date.year, max_date.month, n_months - 1)
    start = pd.Timestamp(year=y, month=m, day=1)
    mask = date_series >= start
    return sorted(date_series[mask].dt.normalize().unique())


# ---------------------------------------------------------------------------
# Loaders
# ---------------------------------------------------------------------------

def require_columns(df, required, filename):
    """Fail fast with a clear, actionable message if a CSV is missing an
    expected column - instead of a cryptic pandas KeyError deep in a stack
    trace. Common causes: the file was re-saved from Excel (which can rename/
    reorder/BOM-prefix columns), a column was renamed, or the wrong file was
    dropped into the folder."""
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise SystemExit(
            f"\n[DATA ERROR] '{filename}' is missing expected column(s): {missing}\n"
            f"  Columns found in the file: {list(df.columns)}\n"
            f"  Please check the column headers in '{filename}' match exactly "
            f"(check spelling, capitalization, and watch out for extra spaces).\n"
        )


# ---------------------------------------------------------------------------
# Service Name filter support
# ---------------------------------------------------------------------------
# Every transaction-level CSV now carries a "servicename" column. Each
# dashboard gets its own "Service Name" dropdown (default "All") that swaps
# between fully server-side recomputed views - not a client-side filter -
# so every number, including growth/vs-prior columns, is correct for
# whichever service is selected. build_service_views() is the one place that
# knows how to do this: it re-runs a dashboard's normal build_xxx() function
# once per distinct service name (plus once, unfiltered, for "All").
SERVICE_COL = "servicename"

# The Analytics Dashboard (build_analytics() below) is scoped to exactly
# these two service names - added 2026-10-01, user request: "in all the
# Analytics Dashboard charts, please keep the servicename filter conditions
# as well ... keep the filter of Callertunez and Lyrics only, remove
# others". Previously the dashboard's Service Name dropdown was populated
# from the UNFILTERED union of hist/rbt/doi_interface's own servicename
# columns, which also carry "CallerFeel" and "LyricHuawei" (real service
# names, but under RBT_Base.csv's own "CallerFeel"/"Lyric" Subscription
# Types, which have zero rows at this dashboard's actual service_id=
# [17065,14]/"RBT-Tone"+"TONE DWNLDS" scope) - selecting either of those two
# from the dropdown emptied every chart on the page. Module-level so both
# build_analytics() and its call site in main() (which builds the dropdown
# list) share one definition.
ANALYTICS_SERVICE_NAMES = ["Callertunez", "Lyrics"]


def _service_names(*dfs):
    """Union of distinct, non-blank service names present across the given
    dataframe(s) (only those that actually carry the servicename column)."""
    names = set()
    for df in dfs:
        if df is not None and SERVICE_COL in df.columns:
            vals = df[SERVICE_COL].dropna().astype(str).str.strip()
            names |= set(v for v in vals.unique() if v and v.lower() != "nan")
    return sorted(names)


def _filter_service(df, name):
    """Return `df` filtered to rows whose servicename matches `name`, or
    `df` unchanged if name is None/"All" or the column isn't present."""
    if df is None or name in (None, "All") or SERVICE_COL not in df.columns:
        return df
    return df[df[SERVICE_COL].astype(str).str.strip() == name]


def alias_identical_views(bundle):
    """If a per-service view is byte-identical to the "All" view (e.g. only one service name
    exists in the source), replace it with the string "=All" so the data is embedded once.
    buildServiceFilter() in the template resolves such aliases (2026-12-02, file-size cut)."""
    views = bundle.get("views", {})
    base = views.get("All")
    if base is None:
        return bundle
    base_s = json.dumps(base, default=str, sort_keys=True)
    for k in list(views.keys()):
        if k != "All" and isinstance(views[k], dict) and json.dumps(views[k], default=str, sort_keys=True) == base_s:
            views[k] = "=All"
    return bundle


def build_service_views(build_fn, dfs, extra_args=()):
    """Runs build_fn once for the combined data ("All") and once per distinct
    Service Name found across `dfs` (each filtered to just that service).
    dfs: the dataframe(s) build_fn expects as its leading positional args, in
    order. extra_args: any trailing non-dataframe args (lookup dicts etc.),
    passed through unfiltered. Returns {"service_names":[...], "views":{name:
    build_fn's normal return value, or None if that service's data made
    build_fn raise}} - the client swaps between these views, so it never has
    to re-aggregate anything itself."""
    names = _service_names(*dfs)

    def run(filtered_dfs):
        return build_fn(*filtered_dfs, *extra_args)

    views = {"All": run(list(dfs))}
    for name in names:
        try:
            views[name] = run([_filter_service(df, name) for df in dfs])
        except Exception as e:
            print(f"  WARNING: could not build a '{name}' view for {build_fn.__name__}: {e}")
            views[name] = None
    return dict(service_names=names, views=views)


def load_all(folder):
    def p(name):
        return os.path.join(folder, name)

    hist = pd.read_csv(p("Hist_Data_MTN_NG.csv"), encoding="utf-8-sig")
    hist.columns = [c.strip().lstrip("\ufeff") for c in hist.columns]
    require_columns(hist, ["count", "Transaction_Date", "operation", "charging_amount", "service_id"], "Hist_Data_MTN_NG.csv")
    hist["count"] = to_num(hist["count"])
    hist["charging_amount"] = to_num(hist["charging_amount"])
    calculated_rev = hist["count"] * hist["charging_amount"]
    if "Rev" in hist.columns:
        # Rev is normally a genuine numeric column, but some rows carry a
        # non-numeric marker (e.g. "A", "S") or are blank instead of a value.
        # For exactly those rows, fall back to Rev = charging_amount * count;
        # every row that already has a real number keeps that number as-is.
        rev_numeric = pd.to_numeric(
            hist["Rev"].astype(str).str.replace(",", "", regex=False).str.strip(),
            errors="coerce"
        )
        n_bad = int(rev_numeric.isna().sum())
        if n_bad:
            print(f"  Rev column: {n_bad} row(s) had a non-numeric/blank value - "
                  f"recomputed as charging_amount * count for those rows.")
        hist["Rev"] = rev_numeric.fillna(calculated_rev)
    else:
        hist["Rev"] = calculated_rev
    hist["Transaction_Date"] = parse_dates(hist["Transaction_Date"])
    hist = hist.dropna(subset=["Transaction_Date"])
    hist["service_id"] = to_num(hist["service_id"]).astype(int)
    hist["operation"] = hist["operation"].astype(str).str.strip()

    # These operations are not revenue events by definition (consent/status/
    # deactivation markers, not a charge) - Rev must always read 0 for them,
    # overriding any source value (numeric or not) and skipping the
    # charging_amount * count fallback used for other operations above.
    ZERO_REV_OPS = {"ACI", "GCI", "SCI", "UCI", "PCI", "PD", "RD", "YD", "GD"}
    zero_rev_mask = hist["operation"].isin(ZERO_REV_OPS)
    n_zeroed = int(zero_rev_mask.sum())
    if n_zeroed:
        print(f"  Rev column: {n_zeroed} row(s) with operation in {sorted(ZERO_REV_OPS)} "
              f"forced to Rev=0 (not revenue events).")
    hist.loc[zero_rev_mask, "Rev"] = 0

    hist["PAYMENT_MODE"] = hist["PAYMENT_MODE"].astype(str).str.strip().replace({"nan": ""})
    hist["PAYMENT_MODE"] = hist["PAYMENT_MODE"].str.upper().replace({"AIRTIME": "Airtime", "REFILL": "REFILL"})

    op_map = pd.read_csv(p("Operation.csv"), encoding="utf-8-sig")
    op_map.columns = [c.strip().lstrip("\ufeff") for c in op_map.columns]
    require_columns(op_map, ["operation", "Op Type"], "Operation.csv")

    svc_map = pd.read_csv(p("Service_ID_Mapping.csv"), encoding="utf-8-sig")
    svc_map.columns = [c.strip().lstrip("\ufeff") for c in svc_map.columns]
    require_columns(svc_map, ["service_id", "Base Type"], "Service_ID_Mapping.csv")
    svc_lookup = dict(zip(svc_map["service_id"], svc_map["Base Type"]))

    hist["Base Type"] = hist["service_id"].map(svc_lookup)
    hist["Op Type"] = hist["operation"].map(dict(zip(op_map["operation"], op_map["Op Type"])))

    # Service_ID_Mapping.csv is now the authoritative source for servicename -
    # it may have been remapped independently of whatever value already sat in
    # Hist_Data_MTN_NG.csv's own servicename column, so override per service_id
    # (falling back to the raw column for any service_id not present in the
    # mapping table).
    if "servicename" in svc_map.columns:
        name_lookup = dict(zip(svc_map["service_id"], svc_map["servicename"]))
        mapped_name = hist["service_id"].map(name_lookup)
        if "servicename" in hist.columns:
            hist["servicename"] = mapped_name.fillna(hist["servicename"])
        else:
            hist["servicename"] = mapped_name

    # service_id 17081 (Callerfeel) and 17082 (legacy Lyrics SUBS feed) are
    # excluded entirely per business instruction - ignore these rows across
    # every dashboard.
    hist = hist[~hist["service_id"].isin([17081, 17082])].copy()

    budget = pd.read_csv(p("Budget.csv"), encoding="utf-8-sig")
    budget.columns = [c.strip().lstrip("\ufeff") for c in budget.columns]
    has_svc_col = "servicename" in budget.columns
    base_cols = ["Year", "Month", "Budget"] if "Budget" in budget.columns else list(budget.columns[:3])
    budget = budget[base_cols + (["servicename"] if has_svc_col else [])]
    budget.columns = ["Year", "Month", "Budget"] + (["servicename"] if has_svc_col else [])
    budget["Budget"] = to_num(budget["Budget"])
    if "servicename" not in budget.columns:
        budget["servicename"] = None

    # Comviva_AOP.csv (added 2026-09-15, follow-up request): same Year/Month/
    # Budget/servicename shape as Budget.csv, source for the Yearly Dashboard's
    # ComvivaFY-only "ComvivaAOP" row (see build_monthly_and_yearly). Loaded
    # the same way Budget.csv is, but tolerant of the file being absent (an
    # empty, correctly-shaped frame is used instead) since it's a newer,
    # user-maintained file that didn't exist before this feature.
    aop_path = p("Comviva_AOP.csv")
    if os.path.exists(aop_path):
        comviva_aop = pd.read_csv(aop_path, encoding="utf-8-sig")
        comviva_aop.columns = [c.strip().lstrip("\ufeff") for c in comviva_aop.columns]
        has_svc_col2 = "servicename" in comviva_aop.columns
        base_cols2 = ["Year", "Month", "Budget"] if "Budget" in comviva_aop.columns else list(comviva_aop.columns[:3])
        comviva_aop = comviva_aop[base_cols2 + (["servicename"] if has_svc_col2 else [])]
        comviva_aop.columns = ["Year", "Month", "Budget"] + (["servicename"] if has_svc_col2 else [])
        comviva_aop["Budget"] = to_num(comviva_aop["Budget"])
        if "servicename" not in comviva_aop.columns:
            comviva_aop["servicename"] = None
    else:
        comviva_aop = pd.DataFrame(columns=["Year", "Month", "Budget", "servicename"])

    # Comviva_AOP_NG.csv (added 2026-09-29, MTN-Nigeria "FOR: COMVIVA" AOP
    # rows follow-up): a DIFFERENT file from Comviva_AOP.csv above - NG-
    # specific, Year/Month/AOP/servicename/USD Conversion/Rev Share/Tax1/Tax2
    # shape. Only the "AOP" column is used (per the user's own answer: raw
    # AOP sum in USD, no currency/tax conversion applied) - values arrive
    # like "$132,024 " so the leading "$" is stripped before the usual
    # to_num() comma/whitespace cleanup. Tolerant of the file being absent,
    # same convention as comviva_aop above.
    mtn_aop_path = p("Comviva_AOP_NG.csv")
    # Column names below match Comviva_AOP_NG.csv's own header exactly
    # (Year,Month,AOP,servicename,INR,USD_Conversion,RevShare,Tax1,Tax2,
    # Invoiced) - note USD_Conversion/RevShare are single words with an
    # underscore/no space, not "USD Conversion"/"Rev Share" (confirmed
    # 2026-09-29 against the live file on disk, which the user had already
    # edited to this exact header ahead of the "Comviva Revenue" row
    # request). "INR" (added 2026-09-30, follow-up request: updated Comviva
    # Revenue formula "((OPCO ACHIEVEMENT*INR*USD_Conversion)/Tax1*Tax2)
    # *RevShare") is a plain decimal factor (e.g. 0.069), no currency/percent
    # formatting to strip.
    _MTN_AOP_COLS = ["Year", "Month", "AOP", "servicename", "INR", "USD_Conversion", "RevShare", "Tax1", "Tax2", "Invoiced"]
    if os.path.exists(mtn_aop_path):
        mtn_aop = pd.read_csv(mtn_aop_path, encoding="utf-8-sig")
        mtn_aop.columns = [c.strip().lstrip("\ufeff") for c in mtn_aop.columns]
        # Added 2026-09-29 (follow-up, "Comviva Revenue" row): this file's
        # schema is fixed/NG-specific (unlike Budget.csv's generic Year/
        # Month/Budget/servicename shape reused across UG/NG), so its column
        # names are read directly rather than positionally - any column
        # missing from the file on disk is filled with None so downstream
        # code never KeyErrors, it just computes 0 for that factor. The file
        # also has HWLyrics/HWCallerfeel/Lyrics/Callerfeel/CRBT columns not
        # listed here - not used by anything yet, left unread.
        for c in _MTN_AOP_COLS:
            if c not in mtn_aop.columns:
                mtn_aop[c] = None
        mtn_aop = mtn_aop[_MTN_AOP_COLS]
        mtn_aop["AOP"] = to_num(mtn_aop["AOP"].astype(str).str.replace("$", "", regex=False))
        # USD_Conversion/Tax1/Tax2 arrive as plain (comma-formatted) numbers;
        # RevShare arrives as a percentage string ("19%") - stripped and
        # divided by 100 so the "Comviva Revenue" formula's "*RevShare" step
        # multiplies by the fraction (0.19), not the literal "19".
        mtn_aop["INR"] = to_num(mtn_aop["INR"])
        mtn_aop["USD_Conversion"] = to_num(mtn_aop["USD_Conversion"])
        mtn_aop["Tax1"] = to_num(mtn_aop["Tax1"])
        mtn_aop["Tax2"] = to_num(mtn_aop["Tax2"])
        mtn_aop["RevShare"] = to_num(mtn_aop["RevShare"].astype(str).str.replace("%", "", regex=False)) / 100.0
        # Invoiced (added 2026-09-29, follow-up request: "pick 'Invoiced'
        # value from Comviva_AOP_NG.csv if the value is there and if the
        # field is NULL or Blank then pick the same from Formula") -
        # deliberately NOT run through to_num(), which fillna(0)s everything
        # - a blank cell here must stay indistinguishable-from-missing
        # (NaN), not collapse to a real 0, so build_mtn_nigeria's own
        # invoiced_lookup below can tell "no invoiced figure yet" apart from
        # "invoiced figure is genuinely zero".
        mtn_aop["Invoiced"] = pd.to_numeric(
            mtn_aop["Invoiced"].astype(str).str.replace("$", "", regex=False).str.replace(",", "", regex=False).str.strip(),
            errors="coerce"
        )
    else:
        mtn_aop = pd.DataFrame(columns=_MTN_AOP_COLS)

    # Callerfeel_Hist_Data_Report.csv (added 2026-09-16, CALLERFEEL Monthly
    # Summary follow-up): same column shape as Hist_Data_MTN_NG.csv, cleaned
    # up with the identical steps used for `hist` above, then joined to Base
    # Type/Op Type via the SAME svc_map/op_map already loaded above - a new
    # service_id=12 / "CallerFeel BOX" / "Callerfeel" row was added to
    # Service_ID_Mapping.csv for this feature (its own service_id wasn't
    # mapped there before), so no separate mapping file or hardcoded join is
    # needed here. Tolerant of the file being absent (empty frame) so the
    # pipeline doesn't hard-fail if it's ever missing.
    cf_path = p("Callerfeel_Hist_Data_Report.csv")
    cf_cols = ["count", "Transaction_Date", "operation", "bearer_id", "charging_amount",
               "service_id", "plan_id", "Rev", "PAYMENT_MODE", "auto_renew", "servicename",
               "Base Type", "Op Type"]
    if os.path.exists(cf_path):
        hist_cf = pd.read_csv(cf_path, encoding="utf-8-sig")
        hist_cf.columns = [c.strip().lstrip("﻿") for c in hist_cf.columns]
        require_columns(hist_cf, ["count", "Transaction_Date", "operation", "charging_amount", "service_id"], "Callerfeel_Hist_Data_Report.csv")
        hist_cf["count"] = to_num(hist_cf["count"])
        hist_cf["charging_amount"] = to_num(hist_cf["charging_amount"])
        calc_rev_cf = hist_cf["count"] * hist_cf["charging_amount"]
        if "Rev" in hist_cf.columns:
            rev_numeric_cf = pd.to_numeric(
                hist_cf["Rev"].astype(str).str.replace(",", "", regex=False).str.strip(),
                errors="coerce"
            )
            hist_cf["Rev"] = rev_numeric_cf.fillna(calc_rev_cf)
        else:
            hist_cf["Rev"] = calc_rev_cf
        hist_cf["Transaction_Date"] = parse_dates(hist_cf["Transaction_Date"])
        hist_cf = hist_cf.dropna(subset=["Transaction_Date"])
        hist_cf["service_id"] = to_num(hist_cf["service_id"]).astype(int)
        hist_cf["operation"] = hist_cf["operation"].astype(str).str.strip()
        zero_rev_mask_cf = hist_cf["operation"].isin(ZERO_REV_OPS)
        hist_cf.loc[zero_rev_mask_cf, "Rev"] = 0
        if "PAYMENT_MODE" in hist_cf.columns:
            hist_cf["PAYMENT_MODE"] = hist_cf["PAYMENT_MODE"].astype(str).str.strip().replace({"nan": ""})
            hist_cf["PAYMENT_MODE"] = hist_cf["PAYMENT_MODE"].str.upper().replace({"AIRTIME": "Airtime", "REFILL": "REFILL"})
        else:
            hist_cf["PAYMENT_MODE"] = ""
        hist_cf["Base Type"] = hist_cf["service_id"].map(svc_lookup)
        hist_cf["Op Type"] = hist_cf["operation"].map(dict(zip(op_map["operation"], op_map["Op Type"])))
    else:
        hist_cf = pd.DataFrame(columns=cf_cols)

    rbt = pd.read_csv(p("RBT_Base.csv"), encoding="utf-8-sig")
    rbt.columns = [c.strip().lstrip("\ufeff") for c in rbt.columns]
    require_columns(rbt, ["Report Date", "Subscription Type", "User Status", "Base Count", "autorenewflag"], "RBT_Base.csv")
    rbt["Report Date"] = parse_dates(rbt["Report Date"])
    rbt = rbt.dropna(subset=["Report Date"])
    rbt["Base Count"] = to_num(rbt["Base Count"])
    rbt["Price Point"] = to_num(rbt["Price Point"])

    # Callerfeel_Reports_Base.csv (added 2026-09-16, CALLERFEEL Base Dashboard
    # follow-up): same column shape as RBT_Base.csv (Report Date/Subscription
    # Type/User Status/Base Count/autorenewflag/...), but Callerfeel's own
    # Subscription Type values are "Subs Base"/"Box Base" rather than RBT_
    # Base.csv's "RBT-Base"/"RBT-Tone" - see build_callerfeel_base() for the
    # row mapping. Tolerant of the file being absent (empty frame), same
    # convention as hist_cf above.
    cf_base_path = p("Callerfeel_Reports_Base.csv")
    if os.path.exists(cf_base_path):
        cf_base = pd.read_csv(cf_base_path, encoding="utf-8-sig")
        cf_base.columns = [c.strip().lstrip("\ufeff") for c in cf_base.columns]
        require_columns(cf_base, ["Report Date", "Subscription Type", "User Status", "Base Count"], "Callerfeel_Reports_Base.csv")
        cf_base["Report Date"] = parse_dates(cf_base["Report Date"])
        cf_base = cf_base.dropna(subset=["Report Date"])
        cf_base["Base Count"] = to_num(cf_base["Base Count"])
        if "autorenewflag" not in cf_base.columns:
            cf_base["autorenewflag"] = None
    else:
        cf_base = pd.DataFrame(columns=["Report Date", "Circle", "Subscription Type", "User Status",
                                         "Interface", "Activation Pack", "Price Point", "Base Count",
                                         "autorenewflag", "servicename"])

    ivr = pd.read_csv(p("IVR_Callers.csv"), encoding="utf-8-sig")
    ivr.columns = [c.strip().lstrip("\ufeff") for c in ivr.columns]
    require_columns(ivr, ["DATE", "SUCCESS"], "IVR_Callers.csv")
    ivr["DATE"] = parse_dates(ivr["DATE"])
    ivr = ivr.dropna(subset=["DATE"])
    for c in ["TOTAL", "SUCCESS", "MEDIA_FETCH_ERROR", "TONE_FETCH_ERROR", "PORT_CREATION_ERROR",
              "SIP_ANSWER_TIMEOUT", "MAX_PORTS_EXCEEDED", "OTHER", "SUCCESS_PERCENT"]:
        if c in ivr.columns:
            ivr[c] = to_num(ivr[c])

    # IVR language profile (added 2026-10-24, IVR Dashboard LANG_NAME rows):
    # sum(MSISDN_COUNT) by LANG_NAME per REPORTING_DATE. Optional file - the
    # IVR Dashboard simply omits the language rows when it is missing/empty.
    ivr_lang_path = p("IVR_Lang_Profile_Report.csv")
    if os.path.exists(ivr_lang_path):
        ivr_lang = pd.read_csv(ivr_lang_path, encoding="utf-8-sig")
        ivr_lang.columns = [c.strip().lstrip("\ufeff") for c in ivr_lang.columns]
        require_columns(ivr_lang, ["MSISDN_COUNT", "LANG_NAME", "REPORTING_DATE"], "IVR_Lang_Profile_Report.csv")
        ivr_lang["REPORTING_DATE"] = parse_dates(ivr_lang["REPORTING_DATE"])
        ivr_lang = ivr_lang.dropna(subset=["REPORTING_DATE"])
        ivr_lang["MSISDN_COUNT"] = to_num(ivr_lang["MSISDN_COUNT"])
        # Case variants of one language ("english" / "English") are merged into a
        # single row (user request 2026-10-31) - names are shown capitalised.
        ivr_lang["LANG_NAME"] = ivr_lang["LANG_NAME"].astype(str).str.strip().str.title()
        if "servicename" not in ivr_lang.columns:
            ivr_lang["servicename"] = "Callertunez"
    else:
        ivr_lang = pd.DataFrame(columns=["MSISDN_COUNT", "LANG_ID", "LANG_NAME", "LAST_CATEGORY_SELECTED",
                                          "REPORTING_DATE", "servicename"])

    # TONE_PLAYING / OBD / VIRAL SMS dashboards (added 2026-09-17) - three
    # small, mostly-independent daily-history CSVs, each carrying its own
    # servicename column already (currently all "Callertunez" only, but the
    # Service Name filter is wired the normal way regardless - see
    # build_kpi_daily_dashboard() and its call sites in main()). Tolerant of
    # any one file being absent (empty frame with the columns build_kpi_
    # daily_dashboard expects), same convention as cf_base above, since these
    # are periodically-refreshed exports like everything else here.
    tone_player_path = p("TonePlayerCalls.csv")
    if os.path.exists(tone_player_path):
        tone_player = pd.read_csv(tone_player_path, encoding="utf-8-sig")
        tone_player.columns = [c.strip().lstrip("\ufeff") for c in tone_player.columns]
        require_columns(tone_player, ["DATE", "TOTAL", "SUCCESS"], "TonePlayerCalls.csv")
        tone_player["DATE"] = parse_dates(tone_player["DATE"])
        tone_player = tone_player.dropna(subset=["DATE"])
        for c in ["TOTAL", "SUCCESS"]:
            tone_player[c] = to_num(tone_player[c])
    else:
        tone_player = pd.DataFrame(columns=["DATE", "TOTAL", "SUCCESS", "servicename"])

    obd_path = p("OBD_Report.csv")
    if os.path.exists(obd_path):
        obd = pd.read_csv(obd_path, encoding="utf-8-sig")
        obd.columns = [c.strip().lstrip("\ufeff") for c in obd.columns]
        require_columns(obd, ["REPORT_DATE", "TOTAL_CALLS", "SUCCESSFULL_CALLS", "FAILED_CALLS",
                               "AVG_CALL_HOLD_DURATION"], "OBD_Report.csv")
        obd["REPORT_DATE"] = parse_dates(obd["REPORT_DATE"])
        obd = obd.dropna(subset=["REPORT_DATE"])
        for c in ["TOTAL_CALLS", "SUCCESSFULL_CALLS", "FAILED_CALLS", "AVG_CALL_HOLD_DURATION"]:
            obd[c] = to_num(obd[c])
    else:
        obd = pd.DataFrame(columns=["REPORT_DATE", "TOTAL_CALLS", "SUCCESSFULL_CALLS", "FAILED_CALLS",
                                     "AVG_CALL_HOLD_DURATION", "servicename"])

    viral_sms_path = p("Viral_SMS.csv")
    if os.path.exists(viral_sms_path):
        viral_sms = pd.read_csv(viral_sms_path, encoding="utf-8-sig")
        viral_sms.columns = [c.strip().lstrip("\ufeff") for c in viral_sms.columns]
        require_columns(viral_sms, ["Report_Date", "Total_Requests_Received", "Valid_Requests_Received",
                                     "Request_Accepted"], "Viral_SMS.csv")
        viral_sms["Report_Date"] = parse_dates(viral_sms["Report_Date"])
        viral_sms = viral_sms.dropna(subset=["Report_Date"])
        for c in ["Total_Requests_Received", "Valid_Requests_Received", "Request_Accepted"]:
            viral_sms[c] = to_num(viral_sms[c])
    else:
        viral_sms = pd.DataFrame(columns=["Report_Date", "Total_Requests_Received", "Valid_Requests_Received",
                                           "Request_Accepted", "servicename"])

    # Callerfeel_MSAP_Report.csv (added 2026-09-18, CALLERFEEL "MSAP Report"
    # dashboard) - a daily transaction-level export (DATE/TRANSACTION/COUNT/
    # REVENUE, single servicename="Callerfeel", so no Service Name filter is
    # wired for this one) feeding build_msap_report()'s Op Type x Transaction
    # rows. Tolerant of the file being absent, same convention as
    # tone_player/obd/viral_sms above.
    msap_path = p("Callerfeel_MSAP_Report.csv")
    if os.path.exists(msap_path):
        msap = pd.read_csv(msap_path, encoding="utf-8-sig")
        msap.columns = [c.strip().lstrip("﻿") for c in msap.columns]
        require_columns(msap, ["DATE", "TRANSACTION", "COUNT", "REVENUE"], "Callerfeel_MSAP_Report.csv")
        msap["DATE"] = parse_dates(msap["DATE"])
        msap = msap.dropna(subset=["DATE"])
        msap["TRANSACTION"] = msap["TRANSACTION"].astype(str).str.strip()
        for c in ["COUNT", "REVENUE"]:
            msap[c] = to_num(msap[c])
        # "PRICE POINT" isn't in the required-columns list above (older
        # exports of this file may lack it), but when present it's coerced
        # to numeric here too - added 2026-09-27 for build_msap_pricepoint()
        # below, which groups/sorts on it the same way build_price_point()
        # already does for hist_crbt's charging_amount.
        if "PRICE POINT" in msap.columns:
            msap["PRICE POINT"] = to_num(msap["PRICE POINT"])
    else:
        msap = pd.DataFrame(columns=["DATE", "SERVICE PARTNER", "SERVICE ID", "PRICE POINT", "PRODUCT ID",
                                      "PRODUCT NAME", "TRANSACTION", "COUNT", "REVENUE", "servicename"])

    # NEXT_RENEWAL.csv (added 2026-09-18, RBT_Base Dashboard "Next Renewal
    # Base" / "Trgt Base per day" / "Renewal %" rows) - a rolling report
    # series keyed on renewal_date, same end-of-month-snapshot convention as
    # RBT_Base.csv's Report Date. renewal_date has been confirmed to mix ISO
    # ("2026-09-18") and US-slash ("9/5/2026") formats within the same
    # column, so it MUST go through parse_dates() (format="mixed" + dayfirst
    # retry) rather than a naive pd.to_datetime() call. Tolerant of the file
    # being absent, same convention as tone_player/obd/viral_sms above.
    next_renewal_path = p("NEXT_RENEWAL.csv")
    if os.path.exists(next_renewal_path):
        next_renewal = pd.read_csv(next_renewal_path, encoding="utf-8-sig")
        next_renewal.columns = [c.strip().lstrip("﻿") for c in next_renewal.columns]
        require_columns(next_renewal, ["renewal_date", "count", "auto_renew"], "NEXT_RENEWAL.csv")
        next_renewal["renewal_date"] = parse_dates(next_renewal["renewal_date"])
        next_renewal = next_renewal.dropna(subset=["renewal_date"])
        next_renewal["count"] = to_num(next_renewal["count"])
    else:
        next_renewal = pd.DataFrame(columns=["count", "renewal_date", "cust_status", "charging_amount",
                                              "plan_id", "req_next_plan_id", "auto_renew", "servicename"])

    # AgeOnService_Report.csv (added 2026-09-21, Age_On_Service Dashboard) -
    # an end-of-day base-count snapshot by AOS (Age On Service) slab and
    # cust_status, keyed on reporting_date. reporting_date has been seen in
    # plain M/D/YYYY form ("9/20/2026") so far; routed through parse_dates()
    # anyway (format="mixed" + dayfirst retry) for the same robustness every
    # other date column in this file gets, in case a mixed format ever shows
    # up here too. Tolerant of the file being absent, same convention as
    # next_renewal/msap above.
    age_on_service_path = p("AgeOnService_Report.csv")
    if os.path.exists(age_on_service_path):
        age_on_service = pd.read_csv(age_on_service_path, encoding="utf-8-sig")
        age_on_service.columns = [c.strip().lstrip("﻿") for c in age_on_service.columns]
        require_columns(age_on_service, ["reporting_date", "AOS", "cust_status", "Base_Count"], "AgeOnService_Report.csv")
        age_on_service["reporting_date"] = parse_dates(age_on_service["reporting_date"])
        age_on_service = age_on_service.dropna(subset=["reporting_date"])
        age_on_service["AOS"] = age_on_service["AOS"].astype(str).str.strip()
        age_on_service["cust_status"] = age_on_service["cust_status"].astype(str).str.strip()
        age_on_service["Base_Count"] = to_num(age_on_service["Base_Count"])
    else:
        age_on_service = pd.DataFrame(columns=["reporting_date", "AOS", "cust_status", "Base_Count", "servicename"])

    # AgeOnService_Plan_Report.csv (added 2026-10-09): same AOS slabs, but
    # each source row first matched to PlanId.csv (req_next_plan_id ->
    # PlanID_Name) by Data_Merge - (reporting_date, AOS, cust_status,
    # PlanID_Name, Base_Count, servicename). Feeds the plan-wise
    # Age_On_Service dashboard. Tolerant of the file being absent.
    aos_plan_path = p("AgeOnService_Plan_Report.csv")
    if os.path.exists(aos_plan_path):
        age_on_service_plan = pd.read_csv(aos_plan_path, encoding="utf-8-sig")
        age_on_service_plan.columns = [c.strip().lstrip("\ufeff") for c in age_on_service_plan.columns]
        require_columns(age_on_service_plan, ["reporting_date", "AOS", "cust_status", "PlanID_Name", "Base_Count"], "AgeOnService_Plan_Report.csv")
        age_on_service_plan["reporting_date"] = parse_dates(age_on_service_plan["reporting_date"])
        age_on_service_plan = age_on_service_plan.dropna(subset=["reporting_date"])
        for _c in ("AOS", "cust_status", "PlanID_Name"):
            age_on_service_plan[_c] = age_on_service_plan[_c].astype(str).str.strip()
        age_on_service_plan["Base_Count"] = to_num(age_on_service_plan["Base_Count"])
    else:
        age_on_service_plan = pd.DataFrame(columns=["reporting_date", "AOS", "cust_status", "PlanID_Name", "Base_Count", "servicename"])

    in_hits = pd.read_csv(p("IN_Hits.csv"), encoding="utf-8-sig")
    in_hits.columns = [c.strip().lstrip("\ufeff") for c in in_hits.columns]
    require_columns(in_hits, ["Transaction_Date", "Server", "IN_CODE", "Counts", "Total_Outgoing_Request"], "IN_Hits.csv")
    in_hits["Transaction_Date"] = parse_dates(in_hits["Transaction_Date"])
    in_hits = in_hits.dropna(subset=["Transaction_Date"])
    in_hits["Counts"] = to_num(in_hits["Counts"])
    in_hits["Total_Outgoing_Request"] = to_num(in_hits["Total_Outgoing_Request"])
    in_hits["IN_CODE"] = to_num(in_hits["IN_CODE"]).astype(int)

    in_err_map = pd.read_csv(p("IN_Error_Mapping.csv"), encoding="utf-8-sig")
    in_err_map.columns = [c.strip().lstrip("\ufeff") for c in in_err_map.columns]
    in_err_lookup = dict(zip(to_num(in_err_map["IN_CODE"]).astype(int), in_err_map["IN_Code_Description"]))

    in_hourly = pd.read_csv(p("IN_REPORT_Hourly.csv"), encoding="utf-8-sig")
    in_hourly.columns = [c.strip().lstrip("\ufeff") for c in in_hourly.columns]
    # The raw export sometimes carries the literal SQL column name "count(1)"
    # instead of "count" - normalize it so the rest of the pipeline can just
    # use "count".
    if "count" not in in_hourly.columns and "count(1)" in in_hourly.columns:
        in_hourly = in_hourly.rename(columns={"count(1)": "count"})
    require_columns(in_hourly, ["count", "Date1", "date2"], "IN_REPORT_Hourly.csv")
    in_hourly["count"] = to_num(in_hourly["count"])
    in_hourly["Date1"] = parse_dates(in_hourly["Date1"])
    in_hourly = in_hourly.dropna(subset=["Date1"])
    in_hourly["date2"] = to_num(in_hourly["date2"]).astype(int)

    doi_wise = pd.read_csv(p("DOI_Wise_Report.csv"), encoding="utf-8-sig")
    doi_wise.columns = [c.strip().lstrip("\ufeff") for c in doi_wise.columns]
    require_columns(doi_wise, ["Request Date", "DOI Requests"], "DOI_Wise_Report.csv")
    doi_wise["Request Date"] = parse_dates(doi_wise["Request Date"])
    doi_wise = doi_wise.dropna(subset=["Request Date"])
    for c in ["DOI Requests", "Accept", "Reject", "No Reply", "DOI Accept Rate",
              "Consent Disable Channel Request", "Subscriptions", "Renewals"]:
        if c in doi_wise.columns:
            doi_wise[c] = to_num(doi_wise[c])

    doi_interface = pd.read_csv(p("DOI_InterFace.csv"), encoding="utf-8-sig")
    doi_interface.columns = [c.strip().lstrip("\ufeff") for c in doi_interface.columns]
    require_columns(doi_interface, ["Request Date", "Bearer Id", "DOI Requests"], "DOI_InterFace.csv")
    doi_interface["Request Date"] = parse_dates(doi_interface["Request Date"])
    doi_interface = doi_interface.dropna(subset=["Request Date"])
    doi_interface["Bearer Id"] = doi_interface["Bearer Id"].astype(str).str.strip()
    doi_interface.loc[doi_interface["Bearer Id"].str.lower().isin(["nan", ""]), "Bearer Id"] = None
    for c in ["DOI Requests", "Accept", "Reject", "No Reply", "DOI Accept Rate",
              "Consent Disable Channel Request", "Subscriptions"]:
        if c in doi_interface.columns:
            doi_interface[c] = to_num(doi_interface[c])

    return dict(hist=hist, op_map=op_map, svc_map=svc_map, budget=budget, comviva_aop=comviva_aop,
                mtn_aop=mtn_aop,
                hist_cf=hist_cf, cf_base=cf_base,
                rbt=rbt, ivr=ivr, ivr_lang=ivr_lang, in_hits=in_hits, in_err_lookup=in_err_lookup, in_hourly=in_hourly,
                doi_wise=doi_wise, doi_interface=doi_interface,
                tone_player=tone_player, obd=obd, viral_sms=viral_sms,
                next_renewal=next_renewal, msap=msap, age_on_service=age_on_service,
                age_on_service_plan=age_on_service_plan)


# ---------------------------------------------------------------------------
# Op-type filters used across KPI rows (per business spec / remarks column)
# ---------------------------------------------------------------------------
OPS = {
    "new_activation": ["SN", "SR", "PN"],
    "renewal_active": ["YR"],
    "renewal_grace": ["GR"],
    "renewal_suspend": ["RR"],
    "renewals_all": ["YR", "GR", "RR"],
    "vol_churn": ["ACI", "GCI", "SCI", "UCI"],
    "active_to_grace": ["YG"],
    "grace_to_suspend": ["GS"],
    "active_to_suspend": ["YS"],
    "yc": ["YC"],
    "invol_churn": ["RD", "YD", "GD"],
    "low_bal_nonretriable": ["SNP"],
    "low_bal_retriable": ["SP"],
    "no_operation": ["NO"],
    "parking_invol_churn": ["PD"],
    "parking_vol_churn": ["PCI"],
    "customer_consent": [],  # no matching operation code in source -> always 0
    "revenue_ops": ["SN", "SR", "PN", "YR", "GR", "RR"],
    "renewal_attempts": ["YR", "GR", "RR", "YG", "GS", "YS"],
}


# ---------------------------------------------------------------------------
# Monthly Summary + Yearly KPI builder (shared row definitions)
# ---------------------------------------------------------------------------

RECENT_MONTHS_WINDOW = 6  # default number of trailing months shown on trend dashboards

OPS_REMARK_TEXT = {
    "new_activation": "SN,SR,PN",
    "renewal_active": "YR",
    "renewal_grace": "GR",
    "renewal_suspend": "RR",
    "renewals_all": "YR,GR,RR",
    "vol_churn": "ACI,GCI,SCI,UCI",
    "active_to_grace": "YG",
    "grace_to_suspend": "GS",
    "active_to_suspend": "YS",
    "yc": "YC",
    "invol_churn": "RD,YD,GD",
    "low_bal_nonretriable": "SNP",
    "low_bal_retriable": "SP",
    "no_operation": "NO",
    "parking_invol_churn": "PD",
    "parking_vol_churn": "PCI",
    "customer_consent": "n/a",
    "revenue_ops": "SN,SR,PN,YR,GR,RR",
    "renewal_attempts": "YR,GR,RR,YG,GS,YS",
}


# ---------------------------------------------------------------------------
# Churn Dashboard (added 2026-09-23)
# ---------------------------------------------------------------------------

# Deliberately NOT reusing OPS["vol_churn"]/OPS["invol_churn"] above: the
# request specified "operation=ACI,GCI,SCI" for Vol Churn (3 codes, omitting
# the "UCI" that OPS["vol_churn"] also carries) and "operation=RD,YD,GD" for
# InVol Churn (identical to OPS["invol_churn"]). Kept as its own small dict so
# this dashboard matches the request's literal list even though, as of this
# writing, UCI has zero rows anywhere in Hist_Data_MTN_NG.csv - so today the
# two definitions are numerically identical, but would diverge if UCI-coded
# rows ever appear.
CHURN_OPS = {
    "vol": ["ACI", "GCI", "SCI"],
    "invol": ["RD", "YD", "GD"],
}
# Canonical display order for the auto_renew breakdown rows under each churn
# type - same "known values first, any unseen value appended after (sorted)"
# convention as Age_On_Service's AOS_SLAB_ORDER. Hist_Data_MTN_NG.csv's
# auto_renew column currently has 5 distinct values (Y, N, P, E, F).
AUTO_RENEW_ORDER = ["Y", "N", "P", "E", "F"]


def _churn_extra_row_specs(hist_crbt):
    """Builds the dynamic extra_row_specs list for build_churn_dashboard()
    below: one bold total row per churn type (Vol Churn / InVol Churn) plus
    one child row per auto_renew value actually present (within the
    CRBT+LYRICS-scoped hist_crbt) for that churn type, in AUTO_RENEW_ORDER.
    Computed once against the full (pre-service-filter) hist_crbt, so the
    same fixed set of rows is used for every Service Name view - a service
    that happens to have no rows for one of those auto_renew values just
    renders 0 for that row (same behavior build_kpi_daily_dashboard's
    extra_row_specs already has for a missing/empty filtered subset)."""
    specs = []
    if hist_crbt is None or hist_crbt.empty:
        return specs
    for group_label, ops_key in (("Vol Churn", "vol"), ("InVol Churn", "invol")):
        ops = CHURN_OPS[ops_key]
        specs.append(dict(label=group_label, col="count", agg="sum", date_col="Transaction_Date",
                           filt=(lambda d, _ops=ops: d[d["operation"].isin(_ops)]), bold=True))
        present = set(hist_crbt.loc[hist_crbt["operation"].isin(ops), "auto_renew"].dropna().unique().tolist())
        ordered = [v for v in AUTO_RENEW_ORDER if v in present] + sorted(v for v in present if v not in AUTO_RENEW_ORDER)
        for val in ordered:
            specs.append(dict(label=f"AutoRenew_{val}", col="count", agg="sum", date_col="Transaction_Date",
                               filt=(lambda d, _ops=ops, _val=val: d[(d["operation"].isin(_ops)) & (d["auto_renew"] == _val)])))
    return specs


def build_churn_dashboard(df, extra_df, extra_row_specs):
    """Churn Dashboard (added 2026-09-23), from Hist_Data_MTN_NG.csv (via
    hist_crbt, already restricted to Callertunez+Lyrics service_ids
    [17064, 17065, 13, 14] - same CRBT+LYRICS scoping every other
    Hist_Data_MTN_NG.csv-based dashboard in this nav group uses; no explicit
    servicename filter needed, same reasoning build_rbt_base's "Renewal
    Count" row already documents).

    Same "Month Average + Day-wise" table shape as TONE_PLAYING/OBD/VIRAL
    SMS/MSAP Report (this request's own wording, "Month average and Date
    will be there", matches that established convention verbatim) - built
    via the shared build_kpi_daily_dashboard() engine (row_specs=[], all
    rows supplied as extra_row_specs - see _churn_extra_row_specs() above),
    with the two churn-type total rows bold-flagged afterward rather than by
    modifying build_kpi_daily_dashboard's own contract (keeps this new
    dashboard's risk isolated from the three already-verified dashboards
    that share that function; `boldTest: r=>!!r.bold` also had to be added
    to renderKpiDailyPanel() on the front end, since none of those three
    existing dashboards' rows ever set `bold` before now, so it was never
    wired up there).
    """
    result = build_kpi_daily_dashboard(df, extra_df, "Transaction_Date", [], extra_row_specs=extra_row_specs)
    bold_labels = {s["label"] for s in extra_row_specs if s.get("bold")}
    for row in result.get("rows", []):
        if row.get("label") in bold_labels:
            row["bold"] = True
    return result


def make_remark(r):
    if r["ops"] == "BUDGET":
        return "From Budget.csv, mapped by month"
    if r["ops"] == "CALC":
        return {
            "budget_ach_pct": "Rev Ach (Projected) / Budget",
            "rev_refill": "PAYMENT_MODE=REFILL, Operation=YR,GR,RR & sum(Rev)",
            "download_rev_per_success": "Song Download Revenue / Song Download Count",
            "renewal_rev_per_success": "Song Renewal Revenue / Song Renewal Count",
            "renewal_success_pct": "Song Renewals (count) / Total Renewal Attempts",
            "comviva_aop": "From Comviva_AOP.csv, mapped by month (ComvivaFY only)",
            "comviva_aop_pct": "ComvivaRev_$ / ComvivaAOP - formula pending, placeholder until user provides it",
            "comviva_rev_usd": "Revenue converted to USD - pending exchange-rate source from user, placeholder for now",
        }.get(r["agg"], "")
    ops_txt = OPS_REMARK_TEXT.get(r["ops"], "")
    fn = "sum(count)" if r["agg"] == "count" else "sum(Rev)"
    return f"Operation={ops_txt} & {fn}" if ops_txt and ops_txt != "n/a" else "No matching operation in source data"


def kpi_rows_definition():
    """List of KPI rows: (base_type filter or None, values label, op_type label, ops key or 'BUDGET'/'CALC', agg)"""
    rows = []
    rows.append(dict(base="", values="", optype="Total Revenue", ops="revenue_ops", agg="rev", base_filter=None, bold=True, section="summary"))
    rows.append(dict(base="TONE DWNLDS", values="Revenue", optype="Budget (In Mn Naira)", ops="BUDGET", agg="budget", section="summary"))
    rows.append(dict(base="TONE DWNLDS", values="Revenue", optype="Rev Ach (In Mn Naira)", ops="revenue_ops", agg="rev_mtd_mn", base_filter="TONE DWNLDS", section="summary"))
    rows.append(dict(base="TONE DWNLDS", values="Revenue", optype="Rev Ach (Projected)", ops="revenue_ops", agg="rev_proj_mn", base_filter="TONE DWNLDS", section="summary"))
    rows.append(dict(base="TONE DWNLDS", values="%age Ach.", optype="Proj Ach %", ops="CALC", agg="budget_ach_pct", section="summary"))
    # Added 2026-09-15 (follow-up), user request: "Add three more rows in
    # ComvivaFY... i.e. ComvivaAOP and ComvivaAOP% and ComvivaRev_$... to be
    # put on below to row Budget Ach % (Proj/Budget)". These three rows are
    # marked only_view="ComvivaFY" so they appear ONLY in the Yearly
    # Dashboard's ComvivaFY sub-tab - not in OpcoYear, not in Monthly Summary
    # (see the only_view handling in build_monthly_and_yearly). ComvivaAOP
    # sums the new Comviva_AOP.csv file per financial year, same aggregation
    # as the existing "budget" spec. ComvivaAOP% and ComvivaRev_$ are
    # deliberate placeholders (always render as "-") - per the user's own
    # answer, they will add an exchange-rate/INR/USD column layout to
    # Comviva_AOP.csv and give the exact formulas later; see the project doc's
    # "Comviva AOP rows" section for the full AskUserQuestion exchange.
    rows.append(dict(base="TONE DWNLDS", values="Revenue", optype="ComvivaAOP", ops="CALC", agg="comviva_aop", section="summary", only_view="ComvivaFY"))
    rows.append(dict(base="TONE DWNLDS", values="%age Ach.", optype="ComvivaAOP%", ops="CALC", agg="comviva_aop_pct", section="summary", only_view="ComvivaFY"))
    rows.append(dict(base="TONE DWNLDS", values="Revenue", optype="ComvivaRev_$", ops="CALC", agg="comviva_rev_usd", section="summary", only_view="ComvivaFY"))
    rows.append(dict(base="TONE DWNLDS", values="Revenue", optype="Song downloads", ops="new_activation", agg="rev", base_filter="TONE DWNLDS"))
    rows.append(dict(base="TONE DWNLDS", values="Revenue", optype="Song Renewals", ops="renewals_all", agg="rev", base_filter="TONE DWNLDS"))
    rows.append(dict(base="TONE DWNLDS", values="Count", optype="Song downloads", ops="new_activation", agg="count", base_filter="TONE DWNLDS"))
    rows.append(dict(base="TONE DWNLDS", values="Count", optype="Song Renewals", ops="renewals_all", agg="count", base_filter="TONE DWNLDS"))
    # Added 2026-09-15, user request: Base Type=TONE DWNLDS (i.e. Callertunez +
    # Lyrics per Service_ID_Mapping.csv), Values=Revenue, Operation=SN,SR,PN,YR,GR,RR
    # sum(Rev). That exact 6-code set is already OPS["revenue_ops"] (= Song
    # downloads' "new_activation" [SN,SR,PN] + Song Renewals' "renewals_all"
    # [YR,GR,RR] combined) - i.e. this row is Song downloads + Song Renewals
    # revenue combined into one line, so it reuses the existing "revenue_ops"
    # key rather than introducing a new OPS group. Month columns show the
    # monthly daily-average (default for a non-"Total Revenue" count/rev row)
    # and it also gets recent-3-month date-wise columns - both automatic for
    # every row in this list, same as every sibling row above.
    rows.append(dict(base="TONE DWNLDS", values="Revenue", optype="Total Song Revenue", ops="revenue_ops", agg="rev", base_filter="TONE DWNLDS"))
    rows.append(dict(base="SUBS CRBT", values="Count", optype="Customer consent Received", ops="customer_consent", agg="count", base_filter="SUBS"))
    rows.append(dict(base="SUBS CRBT", values="Count", optype="New Activation", ops="new_activation", agg="count", base_filter="SUBS"))
    rows.append(dict(base="SUBS CRBT", values="Count", optype="Vol churn", ops="vol_churn", agg="count", base_filter="SUBS"))
    tone_count_ops = [
        ("Active to Grace", "active_to_grace"), ("Grace to Suspend", "grace_to_suspend"),
        ("Active to Supend", "active_to_suspend"), ("YC", "yc"), ("Invol Churn", "invol_churn"),
        ("Low Bal Fail - Non Retriable", "low_bal_nonretriable"), ("Low Bal Fail - Retriable", "low_bal_retriable"),
        ("New Activation", "new_activation"), ("No Operation", "no_operation"),
        ("Parking Invol Churn", "parking_invol_churn"), ("Parking Vol churn", "parking_vol_churn"),
        ("Renewal-Active", "renewal_active"), ("Renewal-Grace", "renewal_grace"),
        ("Renewal-Suspend", "renewal_suspend"), ("Vol churn", "vol_churn"),
    ]
    for label, opkey in tone_count_ops:
        rows.append(dict(base="TONE DWNLDS", values="Count", optype=label, ops=opkey, agg="count", base_filter="TONE DWNLDS"))
    tone_rev_ops = [
        ("New Activation", "new_activation"), ("Renewal-Active", "renewal_active"),
        ("Renewal-Grace", "renewal_grace"), ("Renewal-Suspend", "renewal_suspend"),
    ]
    for label, opkey in tone_rev_ops:
        rows.append(dict(base="TONE DWNLDS", values="Revenue", optype=label, ops=opkey, agg="rev", base_filter="TONE DWNLDS"))
    rows.append(dict(base="TONE DWNLDS", values="Revenue", optype="REFILL", ops="renewals_all", agg="rev_refill", base_filter="TONE DWNLDS"))
    rows.append(dict(base="TONE DWNLDS", values="Revenue", optype="Download Revenue/Success", ops="CALC", agg="download_rev_per_success"))
    rows.append(dict(base="TONE DWNLDS", values="Revenue", optype="Renewal Revenue/Success", ops="CALC", agg="renewal_rev_per_success"))
    rows.append(dict(base="TONE DWNLDS", values="Count", optype="Total Renewal Attempts", ops="renewal_attempts", agg="count", base_filter="TONE DWNLDS"))
    rows.append(dict(base="TONE DWNLDS", values="%age", optype="Renewal success %", ops="CALC", agg="renewal_success_pct"))
    return rows


def kpi_rows_definition_callerfeel():
    """KPI rows for the CALLERFEEL Monthly Summary dashboard (added
    2026-09-16, follow-up request: "create Monthly Summary dashboard similar
    to available in CRBT+LYRICS Dashboard... main data to be pick from
    Callerfeel_Hist_Data_Report.csv"). Mirrors kpi_rows_definition() above,
    but:
      - every row's base_filter is "CallerFeel BOX" - the Base Type a new
        Service_ID_Mapping.csv row (service_id=12, Base Type="CallerFeel BOX",
        servicename="Callerfeel") now maps Callerfeel_Hist_Data_Report.csv's
        single service_id to, per the user's explicit AskUserQuestion answer
        (their exact words: "Add Service_id=12 with name CallerFeel BOX,
        Callerfeel").
      - the two rows that depend on Budget.csv ("Budget (In Mn Naira)",
        "Budget Ach % (Proj/Budget)") are left out entirely, per the user's
        explicit "Skip Budget/Budget Ach % rows for now" answer - Budget.csv
        has no Callerfeel rows yet. "Rev Ach (In Mn Naira)"/"Rev Ach
        (Projected)" stay in, since neither depends on Budget.csv (both are
        actual/projected revenue only).
      - the ComvivaAOP/ComvivaAOP%/ComvivaRev_$ rows are Yearly-Dashboard-only
        (only_view="ComvivaFY") and specific to the MTN NG Comviva_AOP.csv
        follow-up - not relevant here, left out.
      - the "SUBS CRBT"-labeled trio (Customer consent Received, New
        Activation, Vol churn) is left out: those exist for Callertunez/
        Lyrics because Service_ID_Mapping.csv splits them into a separate
        SUBS-base service_id from the TONE DWNLDS download service_id. With
        only ONE service_id (12) for all of Callerfeel, that split doesn't
        exist - keeping both the SUBS-style trio AND their TONE-style
        duplicates below (New Activation/Vol churn already appear again in
        the tone_count_ops loop) would just show the identical numbers twice
        under two different Base Type labels, so only the single
        tone_count_ops-style version of each is kept.
    """
    rows = []
    BF = "CallerFeel BOX"
    rows.append(dict(base="", values="", optype="Total Revenue", ops="revenue_ops", agg="rev", base_filter=None, bold=True, section="summary"))
    rows.append(dict(base=BF, values="Revenue", optype="Rev Ach (In Mn Naira)", ops="revenue_ops", agg="rev_mtd_mn", base_filter=BF, section="summary"))
    rows.append(dict(base=BF, values="Revenue", optype="Rev Ach (Projected)", ops="revenue_ops", agg="rev_proj_mn", base_filter=BF, section="summary"))
    rows.append(dict(base=BF, values="Revenue", optype="Song downloads", ops="new_activation", agg="rev", base_filter=BF))
    rows.append(dict(base=BF, values="Revenue", optype="Song Renewals", ops="renewals_all", agg="rev", base_filter=BF))
    rows.append(dict(base=BF, values="Count", optype="Song downloads", ops="new_activation", agg="count", base_filter=BF))
    rows.append(dict(base=BF, values="Count", optype="Song Renewals", ops="renewals_all", agg="count", base_filter=BF))
    rows.append(dict(base=BF, values="Revenue", optype="Total Song Revenue", ops="revenue_ops", agg="rev", base_filter=BF))
    tone_count_ops = [
        ("Active to Grace", "active_to_grace"), ("Grace to Suspend", "grace_to_suspend"),
        ("Active to Supend", "active_to_suspend"), ("YC", "yc"), ("Invol Churn", "invol_churn"),
        ("Low Bal Fail - Non Retriable", "low_bal_nonretriable"), ("Low Bal Fail - Retriable", "low_bal_retriable"),
        ("New Activation", "new_activation"), ("No Operation", "no_operation"),
        ("Parking Invol Churn", "parking_invol_churn"), ("Parking Vol churn", "parking_vol_churn"),
        ("Renewal-Active", "renewal_active"), ("Renewal-Grace", "renewal_grace"),
        ("Renewal-Suspend", "renewal_suspend"), ("Vol churn", "vol_churn"),
    ]
    for label, opkey in tone_count_ops:
        rows.append(dict(base=BF, values="Count", optype=label, ops=opkey, agg="count", base_filter=BF))
    tone_rev_ops = [
        ("New Activation", "new_activation"), ("Renewal-Active", "renewal_active"),
        ("Renewal-Grace", "renewal_grace"), ("Renewal-Suspend", "renewal_suspend"),
    ]
    for label, opkey in tone_rev_ops:
        rows.append(dict(base=BF, values="Revenue", optype=label, ops=opkey, agg="rev", base_filter=BF))
    rows.append(dict(base=BF, values="Revenue", optype="REFILL", ops="renewals_all", agg="rev_refill", base_filter=BF))
    rows.append(dict(base=BF, values="Revenue", optype="Download Revenue/Success", ops="CALC", agg="download_rev_per_success"))
    rows.append(dict(base=BF, values="Revenue", optype="Renewal Revenue/Success", ops="CALC", agg="renewal_rev_per_success"))
    rows.append(dict(base=BF, values="Count", optype="Total Renewal Attempts", ops="renewal_attempts", agg="count", base_filter=BF))
    rows.append(dict(base=BF, values="%age", optype="Renewal success %", ops="CALC", agg="renewal_success_pct"))
    return rows


def month_totals(hist, base_filter, ops_key, agg_type):
    """Return dict {(year,month): value} of monthly totals for count/rev aggregations."""
    df = hist
    if base_filter:
        df = df[df["Base Type"] == base_filter]
    ops = OPS.get(ops_key, [])
    if ops_key == "customer_consent" or not ops:
        return {}
    df = df[df["operation"].isin(ops)]
    if df.empty:
        return {}
    grp = df.groupby([df["Transaction_Date"].dt.year, df["Transaction_Date"].dt.month])
    if agg_type in ("count",):
        s = grp["count"].sum()
    else:
        s = grp["Rev"].sum()
    return {k: v for k, v in s.items()}


def daily_totals(hist, base_filter, ops_key, agg_type, dates):
    df = hist
    if base_filter:
        df = df[df["Base Type"] == base_filter]
    ops = OPS.get(ops_key, [])
    if ops_key == "customer_consent" or not ops:
        return {d: 0 for d in dates}
    df = df[df["operation"].isin(ops)]
    df = df[df["Transaction_Date"].isin(dates)]
    if agg_type == "count":
        s = df.groupby("Transaction_Date")["count"].sum()
    else:
        s = df.groupby("Transaction_Date")["Rev"].sum()
    return {d: float(s.get(d, 0)) for d in dates}


def build_monthly_and_yearly(hist, budget, comviva_aop=None, rbt=None):
    """Builds both the Monthly Summary dashboard and the Yearly dashboard (OpcoYear + ComvivaFY)."""
    if budget is not None and not budget.empty:
        budget_lookup = budget.groupby(budget["Month"].astype(str).str.strip())["Budget"].sum().to_dict()
    else:
        budget_lookup = {}
    # Comviva_AOP.csv lookup (added 2026-09-15, follow-up) - same aggregation
    # as budget_lookup above, feeding the ComvivaFY-only "ComvivaAOP" row.
    if comviva_aop is not None and not comviva_aop.empty:
        aop_lookup = comviva_aop.groupby(comviva_aop["Month"].astype(str).str.strip())["Budget"].sum().to_dict()
    else:
        aop_lookup = {}
    # TONE BASE row (Yearly Dashboard only - added 2026-09-28, user request:
    # "in Yearly Dashboard, please add row name TONE BASE below to Budget
    # Ach % (Proj/Budget) row and pick the month end data from RBT_Base.csv
    # and Subscription Type=TONE DWNLDS and sum(Base Count) and for year
    # year end data as per OpcoYear and ComvivaFY"). `rbt` is RBT_Base.csv,
    # already filtered to this view's Service Name by build_service_views
    # (main() restricts its own servicename values to the same set `hist`
    # already contributes, so this never widens the Service Name dropdown -
    # see main()'s rbt_for_yearly comment) - the same mechanism budget/
    # comviva_aop use, so TONE BASE varies by the Service Name filter
    # exactly like every other row in this table. TONE BASE is a
    # stock/snapshot metric (subscriber base count as of a report date),
    # not a flow like Revenue/Count, so - matching RBT_Base Dashboard's own
    # "end-of-month snapshot" convention for count-type rows (see
    # build_rbt_base's month_sum() helper one-for-one) - its monthly figure
    # is the base as of the LAST available Report Date within that month,
    # not a sum/average across the month. Built here (once, shared by both
    # the OpcoYear and ComvivaFY calls to build_year_table below) rather
    # than inside build_year_table itself, since the raw month-end figures
    # don't depend on which year-grouping scheme is being displayed, only
    # which months roll into which year column does - same reasoning as
    # month_detail_by_key further down.
    tone_base_month_end = {}
    if rbt is not None and not rbt.empty and "Subscription Type" in rbt.columns and "Report Date" in rbt.columns:
        tb = rbt[rbt["Subscription Type"].astype(str).str.strip() == "TONE DWNLDS"]
        if not tb.empty:
            daily = tb.groupby(tb["Report Date"].dt.normalize())["Base Count"].sum()
            best = {}
            for dd, val in daily.items():
                key = (dd.year, dd.month)
                if key not in best or dd > best[key][0]:
                    best[key] = (dd, val)
            tone_base_month_end = {k: v[1] for k, v in best.items()}
    hist_crbt = hist[hist["service_id"].isin([17064, 17065, 13, 14])]
    if hist_crbt.empty:
        hist_crbt = hist

    max_date = hist_crbt["Transaction_Date"].max()
    all_months = sorted(set(zip(hist_crbt["Transaction_Date"].dt.year, hist_crbt["Transaction_Date"].dt.month)))
    last_month_key = (max_date.year, max_date.month)

    # last 4 available distinct dates in the latest month (used for "days elapsed" in projections)
    latest_month_dates = sorted(hist_crbt.loc[
        (hist_crbt["Transaction_Date"].dt.year == max_date.year) &
        (hist_crbt["Transaction_Date"].dt.month == max_date.month), "Transaction_Date"
    ].dt.normalize().unique())

    # date-wise columns shown in the UI: all days across the last RECENT_MONTHS_DAILY months
    recent_daily_dates = recent_window_dates(hist_crbt["Transaction_Date"], RECENT_MONTHS_DAILY, max_date)
    last4_dates = recent_daily_dates  # kept name for minimal diff below

    # ACTUAL number of distinct data-days present per month (not the calendar length of the
    # month) - this is what a "daily average" must divide by, otherwise the current/in-progress
    # month (e.g. only 20 of 31 days loaded so far) is understated by dividing by the full 31.
    actual_days_per_month = {
        k: v for k, v in hist_crbt.groupby(
            [hist_crbt["Transaction_Date"].dt.year, hist_crbt["Transaction_Date"].dt.month]
        )["Transaction_Date"].apply(lambda s: s.dt.normalize().nunique()).items()
    }

    rows_def = kpi_rows_definition()

    # pre-compute month totals & daily totals for every row that needs raw data
    computed = []
    for r in rows_def:
        row_out = dict(base=r["base"], values=r["values"], optype=r["optype"], remark=make_remark(r),
                        section=r.get("section", "daily_avg"))
        row_out["_only_view"] = r.get("only_view")
        if r["agg"] in ("count", "rev"):
            mt = month_totals(hist_crbt, r.get("base_filter"), r["ops"], r["agg"])
            dt_ = daily_totals(hist_crbt, r.get("base_filter"), r["ops"], r["agg"], last4_dates)
            row_out["_month_totals"] = mt
            row_out["_daily"] = dt_
            row_out["_kind"] = r["agg"]
        else:
            row_out["_special"] = r["agg"]
            row_out["_kind"] = "special"
        computed.append(row_out)

    # helper to get monthly-average-per-day value for a "normal" row
    def month_value(row, ykey, mkey, keep_total_rows):
        mt = row.get("_month_totals", {})
        total = mt.get((ykey, mkey), 0)
        if row["optype"] in keep_total_rows:
            return total
        dim = actual_days_per_month.get((ykey, mkey)) or days_in_month(ykey, mkey)
        return safe_div(total, dim)

    keep_total_rows = {"Total Revenue"}  # only Total Revenue keeps as monthly total (not daily avg) among "normal" rows


    # ---------------- MONTHLY SUMMARY ----------------
    months_sorted = cap_months(all_months)  # last 24 months surfaced to the UI month-filter
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months_sorted]

    monthly_table = []
    special_cache = {}

    def get_row_val(optype_key, ykey, mkey):
        return special_cache.get((optype_key, ykey, mkey), 0)

    for row in computed:
        if row.get("_only_view"):
            # A row restricted to a single Yearly sub-tab (e.g. ComvivaFY's
            # "ComvivaAOP"/"ComvivaAOP%"/"ComvivaRev_$", added 2026-09-15) never
            # appears in Monthly Summary at all.
            continue
        entry = dict(base=row["base"], values=row["values"], optype=row["optype"], remark=row.get("remark", ""),
                     section=row.get("section", "daily_avg"))
        month_vals = {}
        if row["_kind"] in ("count", "rev"):
            for (y, m) in months_sorted:
                month_vals[f"{calendar.month_abbr[m]}'{str(y)[2:]}"] = month_value(row, y, m, keep_total_rows)
            entry["daily"] = {ddmy(d): round(float(row["_daily"].get(d, 0)), 2) for d in last4_dates}
        entry["_row_ref"] = row
        entry["month_vals"] = month_vals
        monthly_table.append(entry)

    # Now compute special rows requiring cross-row math (budget, rev ach, projected, ratios)
    def find(optype):
        for e in monthly_table:
            if e["optype"] == optype:
                return e
        return None

    song_dl_rev = find("Song downloads")  # revenue row appears before count row w/ same optype name -> disambiguate by values field
    # disambiguate helper
    def find_by(values, optype):
        for e in monthly_table:
            if e["values"] == values and e["optype"] == optype:
                return e
        return None

    dl_rev_row = find_by("Revenue", "Song downloads")
    ren_rev_row = find_by("Revenue", "Song Renewals")
    dl_cnt_row = find_by("Count", "Song downloads")
    ren_cnt_row = find_by("Count", "Song Renewals")
    total_ren_attempts_row = find_by("Count", "Total Renewal Attempts")
    total_rev_row = find_by("", "Total Revenue")

    for e in monthly_table:
        r = e["_row_ref"]
        if r["_kind"] != "special":
            continue
        spec = r["_special"]
        e["daily"] = {}
        # NOTE: iterates the FULL (uncapped) all_months range, not the capped
        # months_sorted/month_cols shown by default in the Monthly Summary UI -
        # this lets the Yearly dashboard's month-wise drill-down (added
        # iteration 26) read full-history month values straight off these same
        # entries via month_detail_by_key below, without recomputing the
        # special-row formulas a second time. Harmless for Monthly Summary
        # itself, since its rendering only ever looks up the month_cols keys
        # it explicitly asks for.
        for (y, m) in all_months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            if spec == "budget":
                e["month_vals"][key] = budget_lookup.get(key, budget_lookup.get(key.replace("'", "'"), 0))
            elif spec == "rev_mtd_mn":
                total = total_rev_row["_row_ref"]["_month_totals"].get((y, m), 0) if total_rev_row else 0
                e["month_vals"][key] = round(total / 1_000_000, 2)
            elif spec == "rev_proj_mn":
                total = total_rev_row["_row_ref"]["_month_totals"].get((y, m), 0) if total_rev_row else 0
                is_current = (y, m) == last_month_key
                if is_current:
                    days_elapsed = len(latest_month_dates)
                    dim = days_in_month(y, m)
                    proj = safe_div(total, days_elapsed) * dim if days_elapsed else 0
                else:
                    proj = total
                e["month_vals"][key] = round(proj / 1_000_000, 2)
            elif spec == "budget_ach_pct":
                bud = find_by("Revenue", "Budget (In Mn Naira)")
                proj = find_by("Revenue", "Rev Ach (Projected)")
                b = bud["month_vals"].get(key, 0) if bud else 0
                p = proj["month_vals"].get(key, 0) if proj else 0
                e["month_vals"][key] = f"{round(safe_div(p, b) * 100, 0):.0f}%" if b else "0%"
            elif spec == "rev_refill":
                df = hist_crbt[(hist_crbt["Base Type"] == "TONE DWNLDS") &
                               (hist_crbt["operation"].isin(OPS["renewals_all"])) &
                               (hist_crbt["PAYMENT_MODE"] == "REFILL") &
                               (hist_crbt["Transaction_Date"].dt.year == y) &
                               (hist_crbt["Transaction_Date"].dt.month == m)]
                e["month_vals"][key] = round(df["Rev"].sum() / 1_000_000, 2)
            elif spec == "download_rev_per_success":
                rev = dl_rev_row["month_vals"].get(key, 0) if dl_rev_row else 0
                cnt = dl_cnt_row["month_vals"].get(key, 0) if dl_cnt_row else 0
                e["month_vals"][key] = round(safe_div(rev, cnt), 2)
            elif spec == "renewal_rev_per_success":
                rev = ren_rev_row["month_vals"].get(key, 0) if ren_rev_row else 0
                cnt = ren_cnt_row["month_vals"].get(key, 0) if ren_cnt_row else 0
                e["month_vals"][key] = round(safe_div(rev, cnt), 2)
            elif spec == "renewal_success_pct":
                cnt = ren_cnt_row["month_vals"].get(key, 0) if ren_cnt_row else 0
                att = total_ren_attempts_row["month_vals"].get(key, 0) if total_ren_attempts_row else 0
                e["month_vals"][key] = f"{round(safe_div(cnt, att) * 100, 1)}%" if att else "0%"
        # Date-wise values for the two Revenue/Success rows (added 2026-10-23, user
        # request: "add these values in dates also"): the day's Song Download /
        # Song Renewal Revenue divided by that day's Count, same ratio as the month columns.
        if spec in ("download_rev_per_success", "renewal_rev_per_success"):
            _rv, _ct = ((dl_rev_row, dl_cnt_row) if spec == "download_rev_per_success"
                        else (ren_rev_row, ren_cnt_row))
            if _rv and _ct:
                e["daily"] = {dk: round(safe_div(_rv["daily"].get(dk, 0), _ct["daily"].get(dk, 0)), 2)
                              for dk in _rv["daily"]}

    # growth column: latest month vs previous month
    if len(months_sorted) >= 2:
        cur_y, cur_m = months_sorted[-1]
        prev_y, prev_m = months_sorted[-2]
        cur_label = f"{calendar.month_abbr[cur_m]}'{str(cur_y)[2:]}"
        prev_label = f"{calendar.month_abbr[prev_m]}'{str(prev_y)[2:]}"
    else:
        cur_label = prev_label = month_cols[-1] if month_cols else ""
    growth_col_name = f"{cur_label} vs {prev_label}"

    for e in monthly_table:
        cur = e["month_vals"].get(cur_label, 0)
        prev = e["month_vals"].get(prev_label, 0)
        if isinstance(cur, str) or isinstance(prev, str):
            e["growth"] = "-"
            continue
        e["growth"] = f"{round(safe_div(cur - prev, prev) * 100, 1)}%" if prev else "0%"

    recent3_month_labels = month_cols[-3:]
    monthly_remove_keys = {
        (e["values"], e["optype"]) for e in monthly_table
        if _row_zero_over_labels(e, recent3_month_labels)
    }

    monthly_summary = dict(
        month_cols=month_cols,
        growth_col=growth_col_name,
        daily_cols=[ddmy(d) for d in last4_dates],
        rows=[{k: v for k, v in e.items() if k != "_row_ref"} for e in monthly_table
              if (e["values"], e["optype"]) not in monthly_remove_keys],
        as_of=max_date.strftime("%d-%b-%Y"),
    )

    # Full-range (uncapped) month-level detail per row, keyed by (values, optype) -
    # used only by the Yearly dashboard's month-wise "+"/"-" drill-down (added
    # iteration 26). Built once here and reused by both build_year_table() calls
    # below (OpcoYear / ComvivaFY) since the month-by-month figures don't depend
    # on which year-grouping scheme is being displayed, only which months roll
    # into which year column does.
    #
    # For a "count"/"rev" row, the Yearly dashboard's own year_vals are a straight
    # SUM of the raw monthly totals (see build_year_table below) - NOT the
    # "daily average per month" convention Monthly Summary uses for these same
    # rows (month_value() above divides by days-in-month for everything except
    # "Total Revenue"). So the month-wise breakdown must also be raw monthly
    # totals here, sourced directly from _month_totals, or the expanded months
    # wouldn't sum back to the year total shown when collapsed.
    #
    # For a "special" row (budget, projections, ratios, etc.), the year-level
    # formula in build_year_table already mirrors the Monthly Summary special-row
    # formulas above one-for-one, and those already use raw monthly totals too
    # (e.g. rev_mtd_mn/rev_proj_mn read total_rev_row's _month_totals directly,
    # not a daily average) - so for these rows the Monthly Summary entry's own
    # month_vals (now full-range per the all_months change just above) can be
    # reused as-is rather than recomputing the same formula twice.
    # Keyed by (base, values, optype) - NOT just (values, optype), since two KPI
    # rows can share the same values/optype text with a different base (e.g.
    # "Count"/"New Activation" exists once under SUBS CRBT and once under TONE
    # DWNLDS, likewise "Count"/"Vol churn") - (values, optype) alone collided and
    # silently overwrote one row's month detail with the other's during testing.
    month_detail_by_key = {}
    for row in computed:
        rk = (row["base"], row["values"], row["optype"])
        if row["_kind"] in ("count", "rev"):
            dd = {}
            for (y, m), v in row.get("_month_totals", {}).items():
                label = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
                dd[label] = round(v, 2) if row["values"] != "Count" else int(v)
            month_detail_by_key[rk] = dd
        else:
            src = find_by(row["values"], row["optype"])
            month_detail_by_key[rk] = dict(src["month_vals"]) if src else {}

    # ---------------- YEARLY DASHBOARD ----------------
    def build_year_table(year_key_fn, year_label_fn, view_name=None):
        years = sorted(set(year_key_fn(d) for d in hist_crbt["Transaction_Date"]))
        year_month_map = {}
        for (y, m) in all_months:
            ylabel = year_label_fn(year_key_fn(dt.date(y, m, 1)))
            mlabel = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            year_month_map.setdefault(ylabel, []).append(mlabel)
        yr_rows = []
        for row in computed:
            only_view = row.get("_only_view")
            if only_view and only_view != view_name:
                # e.g. ComvivaFY-only rows (ComvivaAOP/ComvivaAOP%/ComvivaRev_$,
                # added 2026-09-15) are skipped entirely when building OpcoYear.
                continue
            entry = dict(base=row["base"], values=row["values"], optype=row["optype"], remark=row.get("remark", ""))
            yvals = {}
            if row["_kind"] in ("count", "rev"):
                mt = row["_month_totals"]
                for yk in years:
                    total = 0
                    for (y, m), v in mt.items():
                        if year_key_fn(dt.date(y, m, 1)) == yk:
                            total += v
                    yvals[year_label_fn(yk)] = round(total, 2) if row["values"] != "Count" else int(total)
            entry["year_vals"] = yvals
            entry["month_detail"] = month_detail_by_key.get((row["base"], row["values"], row["optype"]), {})
            entry["_row_ref"] = row
            yr_rows.append(entry)

        def yfind(values, optype):
            for e in yr_rows:
                if e["values"] == values and e["optype"] == optype:
                    return e
            return None

        y_dl_rev, y_ren_rev = yfind("Revenue", "Song downloads"), yfind("Revenue", "Song Renewals")
        y_dl_cnt, y_ren_cnt = yfind("Count", "Song downloads"), yfind("Count", "Song Renewals")
        y_total_rev = yfind("", "Total Revenue")
        y_ren_att = yfind("Count", "Total Renewal Attempts")

        for e in yr_rows:
            r = e["_row_ref"]
            if r["_kind"] != "special":
                continue
            spec = r["_special"]
            e["year_vals"] = {}
            for yk in years:
                ylabel = year_label_fn(yk)
                if spec == "budget":
                    tot = 0
                    for mlabel, val in budget_lookup.items():
                        try:
                            mm = dt.datetime.strptime(mlabel, "%b'%y")
                        except Exception:
                            continue
                        if year_key_fn(mm.date()) == yk:
                            tot += val
                    e["year_vals"][ylabel] = tot
                elif spec == "rev_mtd_mn":
                    tot = y_total_rev["year_vals"].get(ylabel, 0) if y_total_rev else 0
                    e["year_vals"][ylabel] = round(tot / 1_000_000, 2)
                elif spec == "rev_proj_mn":
                    tot = y_total_rev["year_vals"].get(ylabel, 0) if y_total_rev else 0
                    e["year_vals"][ylabel] = round(tot / 1_000_000, 2)
                elif spec == "budget_ach_pct":
                    bud = yfind("Revenue", "Budget (In Mn Naira)")
                    proj = yfind("Revenue", "Rev Ach (Projected)")
                    b = bud["year_vals"].get(ylabel, 0) if bud else 0
                    p = proj["year_vals"].get(ylabel, 0) if proj else 0
                    e["year_vals"][ylabel] = f"{round(safe_div(p, b) * 100, 0):.0f}%" if b else "0%"
                elif spec == "rev_refill":
                    e["year_vals"][ylabel] = 0
                elif spec == "download_rev_per_success":
                    rev = y_dl_rev["year_vals"].get(ylabel, 0) if y_dl_rev else 0
                    cnt = y_dl_cnt["year_vals"].get(ylabel, 0) if y_dl_cnt else 0
                    e["year_vals"][ylabel] = round(safe_div(rev, cnt), 2)
                elif spec == "renewal_rev_per_success":
                    rev = y_ren_rev["year_vals"].get(ylabel, 0) if y_ren_rev else 0
                    cnt = y_ren_cnt["year_vals"].get(ylabel, 0) if y_ren_cnt else 0
                    e["year_vals"][ylabel] = round(safe_div(rev, cnt), 2)
                elif spec == "renewal_success_pct":
                    cnt = y_ren_cnt["year_vals"].get(ylabel, 0) if y_ren_cnt else 0
                    att = y_ren_att["year_vals"].get(ylabel, 0) if y_ren_att else 0
                    e["year_vals"][ylabel] = f"{round(safe_div(cnt, att) * 100, 1)}%" if att else "0%"
                elif spec == "comviva_aop":
                    # ComvivaFY-only row (added 2026-09-15): sum Comviva_AOP.csv's
                    # Budget column across the months that roll into this FY,
                    # same aggregation pattern as the "budget" spec above, just
                    # against aop_lookup instead of budget_lookup.
                    tot = 0
                    for mlabel, val in aop_lookup.items():
                        try:
                            mm = dt.datetime.strptime(mlabel, "%b'%y")
                        except Exception:
                            continue
                        if year_key_fn(mm.date()) == yk:
                            tot += val
                    e["year_vals"][ylabel] = tot
                elif spec in ("comviva_aop_pct", "comviva_rev_usd"):
                    # Deliberate placeholders (added 2026-09-15) - the user will
                    # supply the exchange-rate mechanics (a new rate column in
                    # Comviva_AOP.csv) and the exact ComvivaAOP% formula in a
                    # follow-up request; until then these always render "-".
                    e["year_vals"][ylabel] = "-"
        # TONE BASE row (added 2026-09-28) - see tone_base_month_end's
        # computation above for the full rationale. Since tone_base_month_end's
        # (y, m) keys are walked here in chronological order, each year/FY's
        # bucket simply gets overwritten as we go, so whatever value survives
        # at the end of the loop is automatically that year's LAST available
        # month-end snapshot - no separate max-finding step needed. Inserted
        # directly after "Budget Ach % (Proj/Budget)" (which, on ComvivaFY,
        # already sits directly above ComvivaAOP/ComvivaAOP%/ComvivaRev_$) so
        # it satisfies "below to Budget Ach % (Proj/Budget) row" on both
        # sub-views without disturbing the Comviva rows' own relative order.
        if tone_base_month_end:
            tone_base_year_vals = {}
            tone_base_month_detail = {}
            for (y, m) in sorted(tone_base_month_end.keys()):
                ylabel = year_label_fn(year_key_fn(dt.date(y, m, 1)))
                mlabel = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
                val = int(tone_base_month_end[(y, m)])
                tone_base_year_vals[ylabel] = val
                tone_base_month_detail[mlabel] = val
            tone_base_row = dict(base="TONE DWNLDS", values="Count", optype="TONE BASE",
                                  remark="RBT_Base.csv, Subscription Type=TONE DWNLDS, end-of-month Base Count "
                                         "(year/FY value = last available month-end snapshot in that year, not a sum)",
                                  year_vals=tone_base_year_vals, month_detail=tone_base_month_detail)
            insert_at = next((i + 1 for i, e in enumerate(yr_rows) if e["optype"] == "Proj Ach %"), len(yr_rows))
            yr_rows.insert(insert_at, tone_base_row)

        year_labels = [year_label_fn(yk) for yk in years]
        return dict(year_cols=year_labels, year_month_map=year_month_map,
                    rows=[{k: v for k, v in e.items() if k != "_row_ref"} for e in yr_rows
                          if (e["values"], e["optype"]) not in monthly_remove_keys])

    opco_year = build_year_table(lambda d: d.year, lambda yk: f"Year{yk}", view_name="OpcoYear")
    comviva_fy = build_year_table(lambda d: d.year + 1 if d.month >= 4 else d.year, lambda yk: f"FY'{str(yk)[2:]}", view_name="ComvivaFY")

    yearly = dict(OpcoYear=opco_year, ComvivaFY=comviva_fy)
    return monthly_summary, yearly


def build_callerfeel_monthly(hist_cf):
    """Builds the CALLERFEEL Monthly Summary dashboard (added 2026-09-16),
    from Callerfeel_Hist_Data_Report.csv. Deliberately a separate, standalone
    function rather than a parameterized reuse of build_monthly_and_yearly()
    above: that function is tightly coupled to Callertunez/Lyrics-specific
    concepts (a hardcoded service_id whitelist, Budget.csv/Comviva_AOP.csv
    lookups, a hardcoded "TONE DWNLDS" REFILL filter, and Yearly-dashboard
    building this feature doesn't need) - copying just the Monthly-Summary-
    only logic here keeps this feature's risk fully isolated from the
    existing, already-verified Callertunez/Lyrics dashboard. Same Months
    filter / Budget vs Achievement / Daily Average table shape, computed with
    the same month_totals/daily_totals/drop_zero_recent_rows helpers used
    everywhere else in this file - just against kpi_rows_definition_
    callerfeel()'s trimmed row list and this file's own hist frame. No
    Service Name filter is built for this dashboard: Callerfeel_Hist_Data_
    Report.csv carries only one servicename ("Callerfeel"), so there is
    nothing to split an All/X/Y dropdown across, unlike the Callertunez/
    Lyrics dashboards.
    """
    BF = "CallerFeel BOX"
    if hist_cf is None or hist_cf.empty:
        return dict(month_cols=[], growth_col="", daily_cols=[], rows=[], as_of="")

    max_date = hist_cf["Transaction_Date"].max()
    all_months = sorted(set(zip(hist_cf["Transaction_Date"].dt.year, hist_cf["Transaction_Date"].dt.month)))
    last_month_key = (max_date.year, max_date.month)
    latest_month_dates = sorted(hist_cf.loc[
        (hist_cf["Transaction_Date"].dt.year == max_date.year) &
        (hist_cf["Transaction_Date"].dt.month == max_date.month), "Transaction_Date"
    ].dt.normalize().unique())
    recent_daily_dates = recent_window_dates(hist_cf["Transaction_Date"], RECENT_MONTHS_DAILY, max_date)
    last4_dates = recent_daily_dates
    actual_days_per_month = {
        k: v for k, v in hist_cf.groupby(
            [hist_cf["Transaction_Date"].dt.year, hist_cf["Transaction_Date"].dt.month]
        )["Transaction_Date"].apply(lambda s: s.dt.normalize().nunique()).items()
    }

    rows_def = kpi_rows_definition_callerfeel()
    computed = []
    for r in rows_def:
        row_out = dict(base=r["base"], values=r["values"], optype=r["optype"], remark=make_remark(r),
                        section=r.get("section", "daily_avg"))
        if r["agg"] in ("count", "rev"):
            mt = month_totals(hist_cf, r.get("base_filter"), r["ops"], r["agg"])
            dt_ = daily_totals(hist_cf, r.get("base_filter"), r["ops"], r["agg"], last4_dates)
            row_out["_month_totals"] = mt
            row_out["_daily"] = dt_
            row_out["_kind"] = r["agg"]
        else:
            row_out["_special"] = r["agg"]
            row_out["_kind"] = "special"
        computed.append(row_out)

    def month_value(row, ykey, mkey, keep_total_rows):
        mt = row.get("_month_totals", {})
        total = mt.get((ykey, mkey), 0)
        if row["optype"] in keep_total_rows:
            return total
        dim = actual_days_per_month.get((ykey, mkey)) or days_in_month(ykey, mkey)
        return safe_div(total, dim)

    keep_total_rows = {"Total Revenue"}

    months_sorted = cap_months(all_months)
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months_sorted]

    monthly_table = []
    for row in computed:
        entry = dict(base=row["base"], values=row["values"], optype=row["optype"], remark=row.get("remark", ""),
                     section=row.get("section", "daily_avg"))
        month_vals = {}
        if row["_kind"] in ("count", "rev"):
            for (y, m) in months_sorted:
                month_vals[f"{calendar.month_abbr[m]}'{str(y)[2:]}"] = month_value(row, y, m, keep_total_rows)
            entry["daily"] = {ddmy(d): round(float(row["_daily"].get(d, 0)), 2) for d in last4_dates}
        entry["_row_ref"] = row
        entry["month_vals"] = month_vals
        monthly_table.append(entry)

    def find_by(values, optype):
        for e in monthly_table:
            if e["values"] == values and e["optype"] == optype:
                return e
        return None

    dl_rev_row = find_by("Revenue", "Song downloads")
    ren_rev_row = find_by("Revenue", "Song Renewals")
    dl_cnt_row = find_by("Count", "Song downloads")
    ren_cnt_row = find_by("Count", "Song Renewals")
    total_ren_attempts_row = find_by("Count", "Total Renewal Attempts")
    total_rev_row = find_by("", "Total Revenue")

    for e in monthly_table:
        r = e["_row_ref"]
        if r["_kind"] != "special":
            continue
        spec = r["_special"]
        e["daily"] = {}
        for (y, m) in all_months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            if spec == "rev_mtd_mn":
                total = total_rev_row["_row_ref"]["_month_totals"].get((y, m), 0) if total_rev_row else 0
                e["month_vals"][key] = round(total / 1_000_000, 2)
            elif spec == "rev_proj_mn":
                total = total_rev_row["_row_ref"]["_month_totals"].get((y, m), 0) if total_rev_row else 0
                is_current = (y, m) == last_month_key
                if is_current:
                    days_elapsed = len(latest_month_dates)
                    dim = days_in_month(y, m)
                    proj = safe_div(total, days_elapsed) * dim if days_elapsed else 0
                else:
                    proj = total
                e["month_vals"][key] = round(proj / 1_000_000, 2)
            elif spec == "rev_refill":
                df = hist_cf[(hist_cf["Base Type"] == BF) &
                             (hist_cf["operation"].isin(OPS["renewals_all"])) &
                             (hist_cf["PAYMENT_MODE"] == "REFILL") &
                             (hist_cf["Transaction_Date"].dt.year == y) &
                             (hist_cf["Transaction_Date"].dt.month == m)]
                e["month_vals"][key] = round(df["Rev"].sum() / 1_000_000, 2)
            elif spec == "download_rev_per_success":
                rev = dl_rev_row["month_vals"].get(key, 0) if dl_rev_row else 0
                cnt = dl_cnt_row["month_vals"].get(key, 0) if dl_cnt_row else 0
                e["month_vals"][key] = round(safe_div(rev, cnt), 2)
            elif spec == "renewal_rev_per_success":
                rev = ren_rev_row["month_vals"].get(key, 0) if ren_rev_row else 0
                cnt = ren_cnt_row["month_vals"].get(key, 0) if ren_cnt_row else 0
                e["month_vals"][key] = round(safe_div(rev, cnt), 2)
            elif spec == "renewal_success_pct":
                cnt = ren_cnt_row["month_vals"].get(key, 0) if ren_cnt_row else 0
                att = total_ren_attempts_row["month_vals"].get(key, 0) if total_ren_attempts_row else 0
                e["month_vals"][key] = f"{round(safe_div(cnt, att) * 100, 1)}%" if att else "0%"
        # Date-wise values for the two Revenue/Success rows (added 2026-10-23, user
        # request: "add these values in dates also"): the day's Song Download /
        # Song Renewal Revenue divided by that day's Count, same ratio as the month columns.
        if spec in ("download_rev_per_success", "renewal_rev_per_success"):
            _rv, _ct = ((dl_rev_row, dl_cnt_row) if spec == "download_rev_per_success"
                        else (ren_rev_row, ren_cnt_row))
            if _rv and _ct:
                e["daily"] = {dk: round(safe_div(_rv["daily"].get(dk, 0), _ct["daily"].get(dk, 0)), 2)
                              for dk in _rv["daily"]}

    if len(months_sorted) >= 2:
        cur_y, cur_m = months_sorted[-1]
        prev_y, prev_m = months_sorted[-2]
        cur_label = f"{calendar.month_abbr[cur_m]}'{str(cur_y)[2:]}"
        prev_label = f"{calendar.month_abbr[prev_m]}'{str(prev_y)[2:]}"
    else:
        cur_label = prev_label = month_cols[-1] if month_cols else ""
    growth_col_name = f"{cur_label} vs {prev_label}"

    for e in monthly_table:
        cur = e["month_vals"].get(cur_label, 0)
        prev = e["month_vals"].get(prev_label, 0)
        if isinstance(cur, str) or isinstance(prev, str):
            e["growth"] = "-"
            continue
        e["growth"] = f"{round(safe_div(cur - prev, prev) * 100, 1)}%" if prev else "0%"

    recent3_month_labels = month_cols[-3:]
    monthly_remove_keys = {
        (e["values"], e["optype"]) for e in monthly_table
        if _row_zero_over_labels(e, recent3_month_labels)
    }

    return dict(
        month_cols=month_cols,
        growth_col=growth_col_name,
        daily_cols=[ddmy(d) for d in last4_dates],
        rows=[{k: v for k, v in e.items() if k != "_row_ref"} for e in monthly_table
              if (e["values"], e["optype"]) not in monthly_remove_keys],
        as_of=max_date.strftime("%d-%b-%Y"),
    )


def build_rbt_base(rbt, hist_crbt, next_renewal=None):
    max_date = rbt["Report Date"].max()
    months = cap_months(sorted(set(zip(rbt["Report Date"].dt.year, rbt["Report Date"].dt.month))))
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]
    last4 = recent_window_dates(rbt["Report Date"], RECENT_MONTHS_DAILY, max_date)

    def month_sum(df):
        """RBT_Base is a stock/snapshot metric (base as of a report date), not a flow.
        The monthly figure is therefore the base as of the LAST available report date
        in that month (end-of-month snapshot), not a sum/average across the month."""
        daily = df.groupby(df["Report Date"].dt.normalize())["Base Count"].sum()
        out = {}
        for (y, m) in months:
            month_dates = [dd for dd in daily.index if dd.year == y and dd.month == m]
            if month_dates:
                out[(y, m)] = daily.loc[max(month_dates)]
        return out

    def daily_sum(df):
        g = df.groupby(df["Report Date"].dt.normalize())["Base Count"].sum()
        return {d: float(g.get(d, 0)) for d in last4}

    rows_spec = [
        dict(base="SUBS CRBT", optype="Subscription", filt=lambda d: d[d["Subscription Type"] == "RBT-Base"],
             remark="RBT_Base.csv, Subscription Type=RBT-Base, end-of-month Base Count"),
        dict(base="TONE DWNLDS", optype="Tone Base", filt=lambda d: d[d["Subscription Type"].isin(["RBT-Tone", "TONE DWNLDS"])],
             remark="Sum of Active Tone + Grace Tone + Suspend Tone (RBT-Tone + Lyrics' TONE DWNLDS rows)"),
        dict(base="TONE DWNLDS", optype="Active Tone", filt=lambda d: d[(d["Subscription Type"].isin(["RBT-Tone", "TONE DWNLDS"])) & (d["User Status"] == "Active")],
             remark="RBT_Base.csv, Subscription Type=RBT-Tone or TONE DWNLDS, User Status=Active"),
        dict(base="TONE DWNLDS", optype="Grace tone", filt=lambda d: d[(d["Subscription Type"].isin(["RBT-Tone", "TONE DWNLDS"])) & (d["User Status"] == "Grace")],
             remark="RBT_Base.csv, Subscription Type=RBT-Tone or TONE DWNLDS, User Status=Grace"),
        dict(base="TONE DWNLDS", optype="Suspend Tone", filt=lambda d: d[(d["Subscription Type"].isin(["RBT-Tone", "TONE DWNLDS"])) & (d["User Status"] == "Suspended")],
             remark="RBT_Base.csv, Subscription Type=RBT-Tone or TONE DWNLDS, User Status=Suspended"),
    ]

    out_rows = []
    tone_base_month, tone_base_daily = None, None
    grace_tone_month, grace_tone_daily = None, None
    suspend_tone_month, suspend_tone_daily = None, None
    for spec in rows_spec:
        df = spec["filt"](rbt)
        mt, dl = month_sum(df), daily_sum(df)
        row = dict(base=spec["base"], optype=spec["optype"], month_vals={}, daily={}, remark=spec["remark"])
        for (y, m) in months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            row["month_vals"][key] = int(mt.get((y, m), 0))
        row["daily"] = {ddmy(d): int(dl.get(d, 0)) for d in last4}
        out_rows.append(row)
        if spec["optype"] == "Tone Base":
            tone_base_month, tone_base_daily = mt, dl
        elif spec["optype"] == "Grace tone":
            grace_tone_month, grace_tone_daily = mt, dl
        elif spec["optype"] == "Suspend Tone":
            suspend_tone_month, suspend_tone_daily = mt, dl

    # AutoRenew N base (uses the Tone base value only, per updated spec)
    df_arn = rbt[(rbt["Subscription Type"].isin(["RBT-Tone", "TONE DWNLDS"])) & (rbt["autorenewflag"] == "N")]
    mt, dl = month_sum(df_arn), daily_sum(df_arn)
    row = dict(base="TONE DWNLDS", optype="AutoRenew N base", month_vals={}, daily={},
               remark="RBT_Base.csv, Subscription Type=RBT-Tone, autorenewflag=N, end-of-month Base Count")
    for (y, m) in months:
        key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
        row["month_vals"][key] = int(mt.get((y, m), 0))
    row["daily"] = {ddmy(d): int(dl.get(d, 0)) for d in last4}
    out_rows.append(row)
    autorenew_n_month, autorenew_n_daily = mt, dl

    # ARPU = sum(rev) where operation in revenue_ops (TONE DWNLDS) / Tone Base count
    arpu_row = dict(base="TONE DWNLDS", optype="ARPU", month_vals={}, daily={},
                     remark="Sum(Rev) where Operation=SN,SR,PN,YR,GR,RR / Tone Base")
    tone_rev = hist_crbt[(hist_crbt["Base Type"] == "TONE DWNLDS") & (hist_crbt["operation"].isin(OPS["revenue_ops"]))]
    rev_month = tone_rev.groupby([tone_rev["Transaction_Date"].dt.year, tone_rev["Transaction_Date"].dt.month])["Rev"].sum()
    for (y, m) in months:
        key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
        rev = rev_month.get((y, m), 0)
        base_cnt = tone_base_month.get((y, m), 0) if tone_base_month else 0
        arpu_row["month_vals"][key] = round(safe_div(rev, base_cnt), 0)
    out_rows.append(arpu_row)

    # Generic end-of-month-snapshot helpers (added 2026-09-18, same convention
    # as month_sum/daily_sum above, but parameterized by date/value column so
    # they can be reused against next_renewal (renewal_date/count) and
    # hist_crbt (Transaction_Date/count) instead of only rbt's Report
    # Date/Base Count.
    def month_last(df, date_col, val_col):
        daily = df.groupby(df[date_col].dt.normalize())[val_col].sum()
        out = {}
        for (y, m) in months:
            month_dates = [dd for dd in daily.index if dd.year == y and dd.month == m]
            if month_dates:
                out[(y, m)] = daily.loc[max(month_dates)]
        return out

    def daily_vals(df, date_col, val_col):
        g = df.groupby(df[date_col].dt.normalize())[val_col].sum()
        return {d: float(g.get(d, 0)) for d in last4}

    # Next Renewal Base (added 2026-09-18): NEXT_RENEWAL.csv, auto_renew=Y,
    # sum(count), end-of-month snapshot = last available renewal_date's value
    # within the month (same "pick the last day data" convention as the rest
    # of this dashboard), per user request.
    if next_renewal is not None and not next_renewal.empty and "renewal_date" in next_renewal.columns:
        nr_y = next_renewal[next_renewal["auto_renew"] == "Y"]
        nrb_month = month_last(nr_y, "renewal_date", "count")
        nrb_daily = daily_vals(nr_y, "renewal_date", "count")
    else:
        nrb_month, nrb_daily = {}, {}
    nrb_row = dict(base="TONE DWNLDS", optype="Next Renewal Base", month_vals={}, daily={},
                   remark="NEXT_RENEWAL.csv, auto_renew=Y, sum(count), end-of-month snapshot (last available date in month)")
    for (y, m) in months:
        key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
        nrb_row["month_vals"][key] = int(nrb_month.get((y, m), 0))
    nrb_row["daily"] = {ddmy(d): int(nrb_daily.get(d, 0)) for d in last4}
    out_rows.append(nrb_row)

    # Trgt Base per day = Next Renewal Base + Grace tone + Suspend Tone
    trgt_row = dict(base="TONE DWNLDS", optype="Trgt Base per day", month_vals={}, daily={},
                     remark="Next Renewal Base + Grace tone + Suspend Tone")
    for (y, m) in months:
        key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
        nrb_v = nrb_month.get((y, m), 0)
        gt_v = grace_tone_month.get((y, m), 0) if grace_tone_month else 0
        st_v = suspend_tone_month.get((y, m), 0) if suspend_tone_month else 0
        trgt_row["month_vals"][key] = int(nrb_v + gt_v + st_v)
    for d in last4:
        nrb_v = nrb_daily.get(d, 0)
        gt_v = grace_tone_daily.get(d, 0) if grace_tone_daily else 0
        st_v = suspend_tone_daily.get(d, 0) if suspend_tone_daily else 0
        trgt_row["daily"][ddmy(d)] = int(nrb_v + gt_v + st_v)
    out_rows.append(trgt_row)

    # Renewal Count: Hist_Data_MTN_NG.csv via hist_crbt (already restricted to
    # Callertunez+Lyrics service_ids), Operation=YR,GR,RR (OPS["renewals_all"]),
    # month column = sum(count) on the last available transaction date in that
    # month (per user's "in month please pick the last date data" instruction),
    # not a month-long sum.
    ren_df = hist_crbt[hist_crbt["operation"].isin(OPS["renewals_all"])]
    ren_month = month_last(ren_df, "Transaction_Date", "count")
    ren_daily = daily_vals(ren_df, "Transaction_Date", "count")
    ren_row = dict(base="TONE DWNLDS", optype="Renewal Count", month_vals={}, daily={},
                   remark="Hist_Data_MTN_NG.csv, Operation=YR,GR,RR, Servicename=Callertunez/Lyrics, "
                          "sum(count) on the last available transaction date in the month")
    for (y, m) in months:
        key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
        ren_row["month_vals"][key] = int(ren_month.get((y, m), 0))
    ren_row["daily"] = {ddmy(d): int(ren_daily.get(d, 0)) for d in last4}
    out_rows.append(ren_row)

    # Renewal % = Renewal Count / Trgt Base per day
    renpct_row = dict(base="TONE DWNLDS", optype="Renewal %", month_vals={}, daily={},
                       remark="Renewal Count / Trgt Base per day")
    for (y, m) in months:
        key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
        rc = ren_row["month_vals"].get(key, 0)
        tb = trgt_row["month_vals"].get(key, 0)
        renpct_row["month_vals"][key] = f"{round(safe_div(rc, tb) * 100, 1)}%" if tb else "0%"
    for d in last4:
        dk = ddmy(d)
        rc = ren_row["daily"].get(dk, 0)
        tb = trgt_row["daily"].get(dk, 0)
        renpct_row["daily"][dk] = f"{round(safe_div(rc, tb) * 100, 1)}%" if tb else "0%"
    out_rows.append(renpct_row)

    # Auto Renew N Base % = AutoRenew N base / Tone Base
    arnpct_row = dict(base="TONE DWNLDS", optype="Auto Renew N Base %", month_vals={}, daily={},
                       remark="AutoRenew N base / Tone Base")
    for (y, m) in months:
        key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
        an = autorenew_n_month.get((y, m), 0) if autorenew_n_month else 0
        tb2 = tone_base_month.get((y, m), 0) if tone_base_month else 0
        arnpct_row["month_vals"][key] = f"{round(safe_div(an, tb2) * 100, 1)}%" if tb2 else "0%"
    for d in last4:
        dk = ddmy(d)
        an = autorenew_n_daily.get(d, 0) if autorenew_n_daily else 0
        tb2 = tone_base_daily.get(d, 0) if tone_base_daily else 0
        arnpct_row["daily"][dk] = f"{round(safe_div(an, tb2) * 100, 1)}%" if tb2 else "0%"
    out_rows.append(arnpct_row)

    if len(months) >= 2:
        cur = f"{calendar.month_abbr[months[-1][1]]}'{str(months[-1][0])[2:]}"
        prev = f"{calendar.month_abbr[months[-2][1]]}'{str(months[-2][0])[2:]}"
    else:
        cur = prev = month_cols[-1] if month_cols else ""
    for row in out_rows:
        c, p = row["month_vals"].get(cur, 0), row["month_vals"].get(prev, 0)
        if isinstance(c, str) or isinstance(p, str):
            row["growth"] = "-"
            continue
        row["growth"] = f"{round(safe_div(c - p, p) * 100, 1)}%" if p else "0%"

    out_rows = drop_zero_recent_rows(out_rows, month_cols[-3:])
    return dict(month_cols=month_cols, growth_col=f"{cur} vs {prev}",
                daily_cols=[ddmy(d) for d in last4], rows=out_rows,
                as_of=max_date.strftime("%d-%b-%Y"))


def build_callerfeel_base(cf_base, hist_cf, msap_rev=None):
    """CALLERFEEL Base Dashboard (added 2026-09-16), from Callerfeel_Reports_
    Base.csv. Mirrors build_rbt_base() above - same end-of-month-snapshot
    convention for the base counts, same AutoRenew N base / ARPU row shape -
    but Callerfeel_Reports_Base.csv uses its own Subscription Type values
    ("Subs Base" / "Box Base") instead of RBT_Base.csv's ("RBT-Base" /
    "RBT-Tone"). Per the user's own mapping answer: "Subs Base" -> one row
    (Subscription), "Box Base" -> the Active/Grace/Suspended breakdown +
    ARPU, exactly like RBT_Base's SUBS CRBT / TONE DWNLDS split.

    autorenewflag is currently entirely empty in Callerfeel_Reports_Base.csv
    (unlike RBT_Base.csv), so the "AutoRenew N base" row below computes to 0
    for every month and is dropped by the drop_zero_recent_rows() call at
    the end - the same "don't show rows whose last-3-month average is zero"
    convention used everywhere else in this file, applied here per the
    user's own explicit answer rather than a special case.
    """
    BF = "CallerFeel BOX"
    if cf_base is None or cf_base.empty:
        return dict(month_cols=[], growth_col="", daily_cols=[], rows=[], as_of="")

    max_date = cf_base["Report Date"].max()
    months = cap_months(sorted(set(zip(cf_base["Report Date"].dt.year, cf_base["Report Date"].dt.month))))
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]
    last4 = recent_window_dates(cf_base["Report Date"], RECENT_MONTHS_DAILY, max_date)

    def month_sum(df):
        """End-of-month snapshot, same convention as build_rbt_base()."""
        daily = df.groupby(df["Report Date"].dt.normalize())["Base Count"].sum()
        out = {}
        for (y, m) in months:
            month_dates = [dd for dd in daily.index if dd.year == y and dd.month == m]
            if month_dates:
                out[(y, m)] = daily.loc[max(month_dates)]
        return out

    def daily_sum(df):
        g = df.groupby(df["Report Date"].dt.normalize())["Base Count"].sum()
        return {d: float(g.get(d, 0)) for d in last4}

    rows_spec = [
        dict(base="Subs Base", optype="Subscription", filt=lambda d: d[d["Subscription Type"] == "Subs Base"],
             remark="Callerfeel_Reports_Base.csv, Subscription Type=Subs Base, end-of-month Base Count"),
        dict(base="Box Base", optype="Box Base", filt=lambda d: d[d["Subscription Type"] == "Box Base"],
             remark="Sum of Active + Grace + Suspended Box Base"),
        dict(base="Box Base", optype="Active Box", filt=lambda d: d[(d["Subscription Type"] == "Box Base") & (d["User Status"] == "Active")],
             remark="Callerfeel_Reports_Base.csv, Subscription Type=Box Base, User Status=Active"),
        dict(base="Box Base", optype="Grace Box", filt=lambda d: d[(d["Subscription Type"] == "Box Base") & (d["User Status"] == "Grace")],
             remark="Callerfeel_Reports_Base.csv, Subscription Type=Box Base, User Status=Grace"),
        dict(base="Box Base", optype="Suspend Box", filt=lambda d: d[(d["Subscription Type"] == "Box Base") & (d["User Status"] == "Suspended")],
             remark="Callerfeel_Reports_Base.csv, Subscription Type=Box Base, User Status=Suspended"),
    ]

    out_rows = []
    box_base_month, box_base_daily = None, None
    active_box_month = {}
    for spec in rows_spec:
        df = spec["filt"](cf_base)
        mt, dl = month_sum(df), daily_sum(df)
        row = dict(base=spec["base"], optype=spec["optype"], month_vals={}, daily={}, remark=spec["remark"])
        for (y, m) in months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            row["month_vals"][key] = int(mt.get((y, m), 0))
        row["daily"] = {ddmy(d): int(dl.get(d, 0)) for d in last4}
        out_rows.append(row)
        if spec["optype"] == "Box Base":
            box_base_month, box_base_daily = mt, dl
        if spec["optype"] == "Active Box":
            active_box_month = mt

    # AutoRenew N base (mirrors build_rbt_base(); autorenewflag has no data
    # yet in this file, so this row computes to all zeros and is dropped by
    # drop_zero_recent_rows() below - per the user's own answer)
    df_arn = cf_base[(cf_base["Subscription Type"] == "Box Base") & (cf_base["autorenewflag"] == "N")]
    mt, dl = month_sum(df_arn), daily_sum(df_arn)
    row = dict(base="Box Base", optype="AutoRenew N base", month_vals={}, daily={},
               remark="Callerfeel_Reports_Base.csv, Subscription Type=Box Base, autorenewflag=N, end-of-month Base Count")
    for (y, m) in months:
        key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
        row["month_vals"][key] = int(mt.get((y, m), 0))
    row["daily"] = {ddmy(d): int(dl.get(d, 0)) for d in last4}
    out_rows.append(row)

    # ARPU = sum(Rev) where operation in revenue_ops, Base Type=CallerFeel BOX
    # (Callerfeel_Hist_Data_Report.csv, already mapped in load_all()) / Box Base count
    # REVISED 2026-10-15 (user): ARPU = "TOTAL REVENUE (Mn Naira)" from the
    # MSAP Report (current month PROJECTED to a full month, same row the
    # CALLERFEEL Analytics dashboard shows) / Active Box (end-of-month
    # snapshot, the Active Box row above). Falls back to the older
    # hist_cf-revenue / Box Base formula only if no MSAP revenue is passed in.
    arpu_row = dict(base="Box Base", optype="ARPU", month_vals={}, daily={},
                     remark=("TOTAL REVENUE (Mn Naira) from MSAP Report (current month projected) / Active Box"
                             if msap_rev else
                             "Sum(Rev) where Operation=SN,SR,PN,YR,GR,RR (Callerfeel_Hist_Data_Report.csv) / Box Base"))
    rev_month = {}
    if not msap_rev and hist_cf is not None and not hist_cf.empty:
        box_rev = hist_cf[(hist_cf["Base Type"] == BF) & (hist_cf["operation"].isin(OPS["revenue_ops"]))]
        rev_month = box_rev.groupby([box_rev["Transaction_Date"].dt.year, box_rev["Transaction_Date"].dt.month])["Rev"].sum()
    for (y, m) in months:
        key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
        if msap_rev:
            rev = float(msap_rev.get(key, 0) or 0) * 1e6
            base_cnt = active_box_month.get((y, m), 0) if active_box_month else 0
        else:
            rev = rev_month.get((y, m), 0)
            base_cnt = box_base_month.get((y, m), 0) if box_base_month else 0
        arpu_row["month_vals"][key] = round(safe_div(rev, base_cnt), 0)
    out_rows.append(arpu_row)

    if len(months) >= 2:
        cur = f"{calendar.month_abbr[months[-1][1]]}'{str(months[-1][0])[2:]}"
        prev = f"{calendar.month_abbr[months[-2][1]]}'{str(months[-2][0])[2:]}"
    else:
        cur = prev = month_cols[-1] if month_cols else ""
    for row in out_rows:
        c, p = row["month_vals"].get(cur, 0), row["month_vals"].get(prev, 0)
        row["growth"] = f"{round(safe_div(c - p, p) * 100, 1)}%" if p else "0%"

    out_rows = drop_zero_recent_rows(out_rows, month_cols[-3:])
    return dict(month_cols=month_cols, growth_col=f"{cur} vs {prev}",
                daily_cols=[ddmy(d) for d in last4], rows=out_rows,
                as_of=max_date.strftime("%d-%b-%Y"))


def build_ivr(ivr, hist_crbt, ivr_lang=None):
    if ivr.empty:
        return dict(month_cols=[], growth_col="", daily_cols=[], rows=[], as_of="")
    max_date = ivr["DATE"].max()
    months = cap_months(sorted(set(zip(ivr["DATE"].dt.year, ivr["DATE"].dt.month))))
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]
    last4 = recent_window_dates(ivr["DATE"], RECENT_MONTHS_DAILY, max_date)

    succ_month = ivr.groupby([ivr["DATE"].dt.year, ivr["DATE"].dt.month])["SUCCESS"].sum()
    succ_daily = ivr.groupby(ivr["DATE"].dt.normalize())["SUCCESS"].sum()
    calls_days_per_month = {
        k: v for k, v in ivr.groupby(
            [ivr["DATE"].dt.year, ivr["DATE"].dt.month]
        )["DATE"].apply(lambda s: s.dt.normalize().nunique()).items()
    }

    ivr_bearer = hist_crbt[(hist_crbt["service_id"].isin([17065, 14])) & (hist_crbt["bearer_id"].astype(str).str.upper() == "IVR") &
                            (hist_crbt["operation"].isin(OPS["new_activation"]))]
    ivrsucc_month = ivr_bearer.groupby([ivr_bearer["Transaction_Date"].dt.year, ivr_bearer["Transaction_Date"].dt.month])["count"].sum()
    ivrsucc_daily = ivr_bearer.groupby(ivr_bearer["Transaction_Date"].dt.normalize())["count"].sum()
    succ_days_per_month = {
        k: v for k, v in ivr_bearer.groupby(
            [ivr_bearer["Transaction_Date"].dt.year, ivr_bearer["Transaction_Date"].dt.month]
        )["Transaction_Date"].apply(lambda s: s.dt.normalize().nunique()).items()
    }

    row_calls = dict(type="IVR", values="Count", subtype="IVR_Calls", month_vals={}, daily={},
                      remark="IVR_Callers.csv, SUCCESS column, monthly average per day")
    row_succ = dict(type="IVR", values="Count", subtype="IVR_Success", month_vals={}, daily={},
                     remark="Hist_Data_MTN_NG.csv, service_id=17065, bearer_id=IVR, Operation=SN,SR,PN, monthly average per day")
    row_conv = dict(type="IVR", values="%age", subtype="Conversion %", month_vals={}, daily={},
                     remark="Avg IVR_Success / Avg IVR_Calls")

    for (y, m) in months:
        key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
        c_total = succ_month.get((y, m), 0)
        s_total = ivrsucc_month.get((y, m), 0)
        c_dim = calls_days_per_month.get((y, m)) or days_in_month(y, m)
        s_dim = succ_days_per_month.get((y, m)) or days_in_month(y, m)
        c_avg = round(safe_div(c_total, c_dim), 2)
        s_avg = round(safe_div(s_total, s_dim), 2)
        row_calls["month_vals"][key] = c_avg
        row_succ["month_vals"][key] = s_avg
        row_conv["month_vals"][key] = f"{round(safe_div(s_avg, c_avg) * 100, 1)}%" if c_avg else "0%"

    for d in last4:
        row_calls["daily"][ddmy(d)] = int(succ_daily.get(d, 0))
        row_succ["daily"][ddmy(d)] = int(ivrsucc_daily.get(d, 0))
        c, s = succ_daily.get(d, 0), ivrsucc_daily.get(d, 0)
        row_conv["daily"][ddmy(d)] = f"{round(safe_div(s, c) * 100, 1)}%" if c else "0%"

    if len(months) >= 2:
        cur = f"{calendar.month_abbr[months[-1][1]]}'{str(months[-1][0])[2:]}"
        prev = f"{calendar.month_abbr[months[-2][1]]}'{str(months[-2][0])[2:]}"
    else:
        cur = prev = month_cols[-1] if month_cols else ""
    for row in (row_calls, row_succ):
        c, p = row["month_vals"].get(cur, 0), row["month_vals"].get(prev, 0)
        row["growth"] = f"{round(safe_div(c - p, p) * 100, 1)}%" if p else "0%"
    row_conv["growth"] = "-"

    ivr_rows = drop_zero_recent_rows([row_calls, row_succ, row_conv], month_cols[-3:])

    # Language rows (added 2026-10-24, user request): one blank row below
    # "Conversion %", then Type=IVR / Values=Count / Type=<LANG_NAME> with
    # sum(MSISDN_COUNT) from IVR_Lang_Profile_Report.csv. Month columns show
    # the month's last available day (not an average); date columns are the
    # day's raw sum.
    if ivr_lang is not None and not ivr_lang.empty:
        lg = ivr_lang.dropna(subset=["REPORTING_DATE"])
        lang_daily = lg.groupby(["LANG_NAME", lg["REPORTING_DATE"].dt.normalize()])["MSISDN_COUNT"].sum()
        # Month columns = the LAST AVAILABLE day of that month (user request
        # 2026-10-24: "last available data of the month instead of average"),
        # i.e. the month's latest REPORTING_DATE present in the file.
        lang_last_day = {
            k: v for k, v in lg.groupby(
                [lg["REPORTING_DATE"].dt.year, lg["REPORTING_DATE"].dt.month]
            )["REPORTING_DATE"].max().dt.normalize().items()
        }
        lang_rows = []
        for lang, _tot in lg.groupby("LANG_NAME")["MSISDN_COUNT"].sum().sort_values(ascending=False).items():
            row = dict(type="IVR", values="Count", subtype=lang, month_vals={}, daily={},
                       remark="IVR_Lang_Profile_Report.csv, sum(MSISDN_COUNT) by LANG_NAME, month column = last available date of the month")
            for (y, m) in months:
                key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
                ld = lang_last_day.get((y, m))
                row["month_vals"][key] = int(lang_daily.get((lang, ld), 0)) if ld is not None else 0
            for d_ in last4:
                row["daily"][ddmy(d_)] = int(lang_daily.get((lang, d_), 0))
            c_, p_ = row["month_vals"].get(cur, 0), row["month_vals"].get(prev, 0)
            row["growth"] = f"{round(safe_div(c_ - p_, p_) * 100, 1)}%" if p_ else "-"
            lang_rows.append(row)
        if lang_rows:
            ivr_rows = ivr_rows + [dict(type="", values="", subtype="", month_vals={}, daily={}, growth="", blank=True)] + lang_rows
    return dict(month_cols=month_cols, growth_col=f"{cur} vs {prev}", daily_cols=[ddmy(d) for d in last4],
                rows=ivr_rows, as_of=max_date.strftime("%d-%b-%Y"))


# Row specs for the three small KPI-dashboards below (TONE_PLAYING/OBD/VIRAL
# SMS, added 2026-09-17) - each entry is {label, col, agg}. agg="sum" means
# the Month columns show the same "monthly average per day" figure build_ivr
# uses (sum of the column across the month's days ÷ the number of days that
# actually have data that month); agg="avg" means the source column is
# already a per-day average value (e.g. OBD's AVG_CALL_HOLD_DURATION), so the
# Month columns show the mean of that column's own daily values instead of
# summing them first. Day-wise columns always show that single day's raw
# value either way.
TONE_PLAYING_ROWS = [
    dict(label="Total Hits", col="TOTAL", agg="sum"),
    dict(label="Tone Playing", col="SUCCESS", agg="sum"),
]
# Star2Copy Conv. (added 2026-09-18): NOT sourced from TonePlayerCalls.csv
# like the two rows above - this one comes from Hist_Data_MTN_NG.csv (via
# hist_crbt, already restricted to Callertunez+Lyrics service_ids), filtered
# to Operation=SN,SR,PN (OPS["new_activation"]), bearer_id="Star To Copy",
# and, added 2026-09-18 (follow-up), service_id=17065,14 - the same TONE
# DWNLDS-only scoping build_ivr()'s own hist_crbt-derived "IVR_Success" row
# already uses for its bearer_id=IVR filter (narrowing hist_crbt's four
# Callertunez+Lyrics service_ids down to just the two TONE DWNLDS ones,
# 17065=Callertunez/14=Lyrics, excluding the two SUBS CRBT ids 17064/13).
# Same "monthly average per day" convention as every other row here (see
# build_kpi_daily_dashboard's extra_row_specs handling below), just computed
# against its own source dataframe/date column (Transaction_Date) instead of
# TonePlayerCalls.csv's DATE column - mirrors how build_ivr() already adds a
# hist_crbt-derived "IVR_Success" row (bearer_id=IVR) alongside IVR_Callers.csv's
# own "IVR_Calls" row.
TONE_PLAYING_EXTRA_ROWS = [
    dict(label="Star2Copy Conv.", col="count", agg="sum", date_col="Transaction_Date",
         filt=lambda d: d[(d["operation"].isin(OPS["new_activation"])) &
                           (d["bearer_id"].astype(str).str.strip().str.upper() == "STAR TO COPY") &
                           (d["service_id"].isin([17065, 14]))]),
]
# Cross-row ratio rows (added 2026-09-18): "Tone Playing %" = Tone Playing ÷
# Total Hits, "Copy%" = Star2Copy Conv. ÷ Tone Playing. See ratio_specs in
# build_kpi_daily_dashboard's docstring above.
TONE_PLAYING_RATIO_ROWS = [
    dict(label="Tone Playing %", num="Tone Playing", den="Total Hits"),
    # bold=True added 2026-09-25, user request: "Copy% (bold this row also)".
    # decimals=2 added 2026-09-25 (same day, follow-up): "keep the Copy% in
    # two decimels" - every other ratio row here stays at the default 1
    # decimal place.
    dict(label="Copy%", num="Star2Copy Conv.", den="Tone Playing", bold=True, decimals=2),
]
OBD_ROWS = [
    dict(label="Total Calls", col="TOTAL_CALLS", agg="sum"),
    dict(label="Picked Call", col="SUCCESSFULL_CALLS", agg="sum"),
    dict(label="Failed Calls", col="FAILED_CALLS", agg="sum"),
    dict(label="AVG_HOLD_DURATION", col="AVG_CALL_HOLD_DURATION", agg="avg", decimals=2),
]
# OBD Conv. (added 2026-09-18): NOT sourced from OBD_Report.csv like the four
# rows above - this one comes from Hist_Data_MTN_NG.csv (via hist_crbt,
# already restricted to Callertunez+Lyrics service_ids, matching the user's
# "servicename=Callertunez and Lyrics"), filtered to Operation=SN,SR,PN
# (OPS["new_activation"]) and bearer_id="OUTBOUND IVR". Same "monthly average
# per day" convention as every other row here, via build_kpi_daily_dashboard's
# extra_row_specs mechanism (added 2026-09-18 for TONE_PLAYING's analogous
# "Star2Copy Conv." row).
# service_id=17065,14 filter added 2026-09-25, user request: "please keep the
# conversions of operation=SN,SR,PN and service_id=17065 & 14 and
# bearer_id=OUTBOUND IVR" - narrows hist_crbt's four Callertunez+Lyrics
# service_ids down to just the two TONE DWNLDS ones, same scoping
# TONE_PLAYING_EXTRA_ROWS's "Star2Copy Conv." row and build_ivr()'s
# hist_crbt-derived "IVR_Success" row already use.
OBD_EXTRA_ROWS = [
    dict(label="OBD Conv.", col="count", agg="sum", date_col="Transaction_Date",
         filt=lambda d: d[(d["operation"].isin(OPS["new_activation"])) &
                           (d["bearer_id"].astype(str).str.strip().str.upper() == "OUTBOUND IVR") &
                           (d["service_id"].isin([17065, 14]))]),
]
# Cross-row ratio rows (added 2026-09-18): "Pick %" = Picked Call ÷ Total
# Calls, "Conv%" = OBD Conv. ÷ Picked Call. See ratio_specs in
# build_kpi_daily_dashboard's docstring.
OBD_RATIO_ROWS = [
    dict(label="Pick %", num="Picked Call", den="Total Calls"),
    dict(label="Conv%", num="OBD Conv.", den="Picked Call"),
]
VIRAL_SMS_ROWS = [
    dict(label="Total_Request_Received", col="Total_Requests_Received", agg="sum"),
    dict(label="Valid_Viral_SMS", col="Valid_Requests_Received", agg="sum"),
    dict(label="First Request", col="Request_Accepted", agg="sum"),
]


def build_kpi_daily_dashboard(df, extra_df, date_col, row_specs, extra_row_specs=None, ratio_specs=None):
    """Generic 'Monthly Average + Day-wise' dashboard builder shared by the
    TONE_PLAYING / OBD / VIRAL SMS dashboards (added 2026-09-17) - same table
    shape as build_ivr() above (Month columns = daily average, a growth
    column comparing the latest two months, plus raw Day-wise columns for
    the trailing RECENT_MONTHS_DAILY calendar months), just generalized to an
    arbitrary list of KPI rows against one already-per-service-filtered
    dataframe (the Service Name split itself happens the normal way, one
    level up, via build_service_views() at the call site in main()).
    row_specs: see TONE_PLAYING_ROWS/OBD_ROWS/VIRAL_SMS_ROWS above.

    extra_df/extra_row_specs (added 2026-09-18, for TONE_PLAYING's "Star2Copy
    Conv." row): an optional SECOND already-per-service-filtered dataframe
    (e.g. hist_crbt) plus a list of row specs ({label, col, agg, date_col,
    filt}) computed against it instead of `df`/`date_col` - for a row whose
    source file/date column differs from the dashboard's primary CSV. Both
    are None for OBD/VIRAL SMS, which have no such row. Rows built this way
    still share the primary df's `months`/`last_dates` (so every row in the
    table lines up under the same Month/Day-wise columns), but use their OWN
    per-month days-with-data denominator for the "average per day" figure -
    same convention build_ivr() already uses for its hist_crbt-derived
    IVR_Success row alongside IVR_Callers.csv's own IVR_Calls row.

    ratio_specs (added 2026-09-18, for TONE_PLAYING's "Tone Playing %"/
    "Copy%" rows): an optional list of {label, num, den} dicts, each a plain
    ratio of two ALREADY-BUILT rows above, looked up by their `label` (works
    regardless of whether the row came from row_specs or extra_row_specs).
    Computed per month/day column as num÷den, pre-formatted as a percentage
    string (e.g. "82.3%") - same convention as RBT_Base's "Renewal %"/"Auto
    Renew N Base %". Since these hold strings, the growth-column loop below
    guards with an isinstance(..., str) check (as build_rbt_base's does) and
    renders "-" for them instead of a numeric growth calculation.
    """
    if df is None or df.empty or date_col not in df.columns:
        return dict(month_cols=[], growth_col="", daily_cols=[], rows=[], as_of="")

    dates = df[date_col].dropna()
    if dates.empty:
        return dict(month_cols=[], growth_col="", daily_cols=[], rows=[], as_of="")

    max_date = dates.max()
    months = cap_months(sorted(set(zip(dates.dt.year, dates.dt.month))))
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]
    last_dates = recent_window_dates(dates, RECENT_MONTHS_DAILY, max_date)

    days_per_month = {
        k: v for k, v in df.groupby(
            [df[date_col].dt.year, df[date_col].dt.month]
        )[date_col].apply(lambda s: s.dt.normalize().nunique()).items()
    }

    rows_out = []
    for spec in row_specs:
        col, agg = spec["col"], spec.get("agg", "sum")
        decimals = spec.get("decimals")
        if col not in df.columns:
            continue
        if agg == "avg":
            daily_series = df.groupby(df[date_col].dt.normalize())[col].mean()
            month_totals = df.groupby([df[date_col].dt.year, df[date_col].dt.month])[col].mean()
        else:
            daily_series = df.groupby(df[date_col].dt.normalize())[col].sum()
            month_totals = df.groupby([df[date_col].dt.year, df[date_col].dt.month])[col].sum()

        def fmt_val(v):
            if decimals is not None:
                return round(float(v), decimals)
            return round(float(v), 2)

        row = dict(label=spec["label"], month_vals={}, daily={})
        for (y, m) in months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            total = month_totals.get((y, m), 0)
            if agg == "avg":
                row["month_vals"][key] = fmt_val(total)
            else:
                dim = days_per_month.get((y, m)) or days_in_month(y, m)
                row["month_vals"][key] = fmt_val(safe_div(total, dim))
        for d in last_dates:
            row["daily"][ddmy(d)] = fmt_val(daily_series.get(d, 0))
        rows_out.append(row)

    # Rows sourced from a different dataframe/date column than the primary
    # one above (added 2026-09-18) - see extra_df/extra_row_specs docstring.
    if extra_df is not None and extra_row_specs:
        for espec in extra_row_specs:
            edate_col = espec.get("date_col", date_col)
            ecol, eagg = espec["col"], espec.get("agg", "sum")
            edecimals = espec.get("decimals")
            edf = espec["filt"](extra_df) if espec.get("filt") else extra_df

            def efmt(v, _decimals=edecimals):
                if _decimals is not None:
                    return round(float(v), _decimals)
                return round(float(v), 2)

            row = dict(label=espec["label"], month_vals={}, daily={})
            if edf is None or edf.empty or edate_col not in edf.columns or ecol not in edf.columns:
                for (y, m) in months:
                    row["month_vals"][f"{calendar.month_abbr[m]}'{str(y)[2:]}"] = 0
                for d in last_dates:
                    row["daily"][ddmy(d)] = 0
                rows_out.append(row)
                continue

            if eagg == "avg":
                edaily_series = edf.groupby(edf[edate_col].dt.normalize())[ecol].mean()
                emonth_totals = edf.groupby([edf[edate_col].dt.year, edf[edate_col].dt.month])[ecol].mean()
            else:
                edaily_series = edf.groupby(edf[edate_col].dt.normalize())[ecol].sum()
                emonth_totals = edf.groupby([edf[edate_col].dt.year, edf[edate_col].dt.month])[ecol].sum()
            edays_per_month = {
                k: v for k, v in edf.groupby(
                    [edf[edate_col].dt.year, edf[edate_col].dt.month]
                )[edate_col].apply(lambda s: s.dt.normalize().nunique()).items()
            }
            for (y, m) in months:
                key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
                total = emonth_totals.get((y, m), 0)
                if eagg == "avg":
                    row["month_vals"][key] = efmt(total)
                else:
                    edim = edays_per_month.get((y, m)) or days_in_month(y, m)
                    row["month_vals"][key] = efmt(safe_div(total, edim))
            for d in last_dates:
                row["daily"][ddmy(d)] = efmt(edaily_series.get(d, 0))
            rows_out.append(row)

    # Cross-row ratio rows (added 2026-09-18) - see ratio_specs docstring.
    # Looked up by label against every row built so far, so order in
    # row_specs/extra_row_specs doesn't matter as long as the named rows
    # exist above this point.
    if ratio_specs:
        by_label = {r["label"]: r for r in rows_out}
        for rspec in ratio_specs:
            num_row = by_label.get(rspec["num"])
            den_row = by_label.get(rspec["den"])
            # Optional per-row decimal precision (added 2026-09-25, user
            # request: "keep the Copy% in two decimels") - defaults to 1,
            # the precision every ratio_specs row already used, so every
            # existing entry (Tone Playing %, Pick %, Conv%) is unaffected
            # unless it explicitly opts into a different value.
            rdecimals = rspec.get("decimals", 1)
            row = dict(label=rspec["label"], month_vals={}, daily={})
            for (y, m) in months:
                key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
                n = num_row["month_vals"].get(key, 0) if num_row else 0
                dv = den_row["month_vals"].get(key, 0) if den_row else 0
                row["month_vals"][key] = f"{round(safe_div(n, dv) * 100, rdecimals):.{rdecimals}f}%" if dv else f"{0:.{rdecimals}f}%"
            for d in last_dates:
                dk = ddmy(d)
                n = num_row["daily"].get(dk, 0) if num_row else 0
                dv = den_row["daily"].get(dk, 0) if den_row else 0
                row["daily"][dk] = f"{round(safe_div(n, dv) * 100, rdecimals):.{rdecimals}f}%" if dv else f"{0:.{rdecimals}f}%"
            # Optional bold flag (added 2026-09-25, user request for
            # TONE_PLAYING's "Copy%" row) - purely additive, defaults to
            # unset/False for every existing ratio_specs entry that doesn't
            # pass it.
            if rspec.get("bold"):
                row["bold"] = True
            rows_out.append(row)

    if len(months) >= 2:
        cur = f"{calendar.month_abbr[months[-1][1]]}'{str(months[-1][0])[2:]}"
        prev = f"{calendar.month_abbr[months[-2][1]]}'{str(months[-2][0])[2:]}"
    else:
        cur = prev = month_cols[-1] if month_cols else ""
    for row in rows_out:
        c, p = row["month_vals"].get(cur, 0), row["month_vals"].get(prev, 0)
        if isinstance(c, str) or isinstance(p, str):
            row["growth"] = "-"
            continue
        row["growth"] = f"{round(safe_div(c - p, p) * 100, 1)}%" if p else "0%"

    rows_out = drop_zero_recent_rows(rows_out, month_cols[-3:])
    return dict(month_cols=month_cols, growth_col=f"{cur} vs {prev}", daily_cols=[ddmy(d) for d in last_dates],
                rows=rows_out, as_of=max_date.strftime("%d-%b-%Y"))


def build_msap_report(df):
    """CALLERFEEL 'MSAP Report' Dashboard (added 2026-09-18), from
    Callerfeel_MSAP_Report.csv. Same 'Monthly Average + Day-wise' convention
    as build_kpi_daily_dashboard() above (sum per month / days-with-data
    that month for the Month columns; raw daily sums for the trailing
    Day-wise columns) - the user's own request said "Month average and Date
    columns", matching the TONE_PLAYING/OBD dashboards' convention rather
    than RBT_Base/CALLERFEEL Base's end-of-month-snapshot one.

    Unlike build_kpi_daily_dashboard() this uses a TWO-column label shape
    (Op Type / Transaction, mirroring build_rbt_base()/build_callerfeel_
    base()'s base/optype shape) because "Subscription Renewal"/"Suspend
    Renewal"/"Grace Renewal" each need to appear once under SUCCESS
    (sum(Count)) and once under REVENUE (sum(Rev)) - a single flat label
    would collide. Every date in Callerfeel_MSAP_Report.csv carries all 4
    TRANSACTION values (confirmed - no day is missing any of them), so a
    single days-per-month denominator computed against the whole dataframe
    is used for every row's monthly average, same as build_kpi_daily_
    dashboard()'s primary row_specs.

    Row labels are the descriptive names the user asked for rather than
    literal TRANSACTION values, except where the two already coincide
    (Subscription Renewal / Suspend Renewal / Grace Renewal). Per the
    user's own numbered list, item 5 read "Under REVENUE ... as Subs
    Revenue which is sum(Count)" - almost certainly a copy-paste of item
    4's wording (which already covers "Subs Revenue" = sum(Rev) for New
    Subscription). Read here as "Subs Success" (sum(Count) for New
    Subscription, grouped under SUCCESS) mirroring item 4's revenue
    counterpart, since a second "Subs Revenue" row computing sum(Count)
    under REVENUE would duplicate item 4's label with a contradictory
    value - flagged to the user as an assumption.

    Follow-up (added 2026-09-18, same day): three cross-row "Trans ARPU"
    rows (Total/Subs/Renewal, each Revenue / Success, bold) plus a required
    reorder - Total Revenue/Total Success/Total Trans ARPU, then Subs
    Revenue/Subs Success/Subs Trans ARPU, then Total Renewal Revenue/Total
    Renewal Success/Renewal Trans ARPU, sit at the TOP of the table in that
    exact sequence; the six individual Subscription Renewal/Suspend Renewal/
    Grace Renewal breakdown rows (SUCCESS then REVENUE) follow after,
    keeping their original relative order - read as a reorder request, not
    a request to drop those six rows, since the user never said to remove
    them. Each ARPU row is a plain ratio (not a percentage), looked up
    against its own already-built numerator/denominator row rather than
    recomputed from source data, via a small `ratio_row()` helper local to
    this function (this dashboard's row shape - optype+label, not
    build_kpi_daily_dashboard's flat label - meant its own `ratio_specs`
    mechanism wasn't reusable as-is for a two-column table). optype="ARPU"
    for these three rows, mirroring how build_rbt_base()'s own ARPU/Renewal
    %/Auto Renew N Base % rows keep the group field (`base`) as the
    dashboard's normal group value and put the descriptive name in the
    other label column. `bold=True` is set directly on these three rows'
    dicts; the front end's `boldTest: r=>!!r.bold` convention (same one
    used by RBT_Base/CALLERFEEL Base's ARPU rows) renders them in bold.
    Since ARPU is a plain ratio, not a %-formatted string, growth is a
    normal numeric percentage for every row here, same as before this
    follow-up - no isinstance(str) guard needed.

    Per-row background coloring (added 2026-09-18, same follow-up): each of
    the 15 rows gets its own distinct pastel color via a new set of
    `msap-1`..`msap-15` CSS classes wired through `HIGHLIGHT_ROWS`/
    `getHighlightClass()` in dashboard_template.html (generalized to match
    on whatever fields a HIGHLIGHT_ROWS entry specifies - previously
    hardcoded to base/values/optype - so it can match this dashboard's
    optype/label pairs too). Purely a front-end concern; nothing here
    encodes color.
    """
    date_col = "DATE"
    if df is None or df.empty or date_col not in df.columns:
        return dict(month_cols=[], growth_col="", daily_cols=[], rows=[], as_of="")

    dates = df[date_col].dropna()
    if dates.empty:
        return dict(month_cols=[], growth_col="", daily_cols=[], rows=[], as_of="")

    max_date = dates.max()
    months = cap_months(sorted(set(zip(dates.dt.year, dates.dt.month))))
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]
    last_dates = recent_window_dates(dates, RECENT_MONTHS_DAILY, max_date)

    days_per_month = {
        k: v for k, v in df.groupby(
            [df[date_col].dt.year, df[date_col].dt.month]
        )[date_col].apply(lambda s: s.dt.normalize().nunique()).items()
    }

    def build_row(optype, label, col, filt):
        if col not in df.columns:
            return dict(optype=optype, label=label, month_vals={k: 0 for k in month_cols},
                        daily={ddmy(d): 0 for d in last_dates})
        sub = filt(df)
        daily_series = sub.groupby(sub[date_col].dt.normalize())[col].sum()
        month_totals = sub.groupby([sub[date_col].dt.year, sub[date_col].dt.month])[col].sum()
        row = dict(optype=optype, label=label, month_vals={}, daily={})
        for (y, m) in months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            total = month_totals.get((y, m), 0)
            dim = days_per_month.get((y, m)) or days_in_month(y, m)
            row["month_vals"][key] = round(safe_div(total, dim), 2)
        for d in last_dates:
            row["daily"][ddmy(d)] = round(float(daily_series.get(d, 0)), 2)
        return row

    def ratio_row(label, num_row, den_row):
        row = dict(optype="ARPU", label=label, month_vals={}, daily={}, bold=True)
        for key in month_cols:
            n = num_row["month_vals"].get(key, 0)
            dv = den_row["month_vals"].get(key, 0)
            row["month_vals"][key] = round(safe_div(n, dv), 2)
        for d in last_dates:
            dk = ddmy(d)
            n = num_row["daily"].get(dk, 0)
            dv = den_row["daily"].get(dk, 0)
            row["daily"][dk] = round(safe_div(n, dv), 2)
        return row

    def build_month_total_row(optype, label, col):
        """Full MONTH TOTAL (not the daily average build_row() computes),
        scaled to Mn, with the current/in-progress month shown as a
        projected full-month figure (run-rate extrapolated from days
        elapsed) rather than its achieved-to-date total - added 2026-09-28
        per explicit request: "TOTAL REVENUE ... Month will be in Mn and
        projected for the month and achieved for the month". Reuses the
        same days_elapsed_in_month()/project_current() helpers every other
        "current month" metric in this codebase already uses (e.g. Monthly
        Summary's "Rev Ach (Projected)" row) - for a fully-closed month
        elapsed==days_in_month, so project_current() is a no-op and the
        achieved total passes through unchanged; only the last (current)
        month, when still partial, gets projected. Day-wise (date) columns
        still show the raw daily REVENUE sum (also scaled to Mn) - the
        projection only applies to the whole-month total."""
        row = dict(optype=optype, label=label, month_vals={}, daily={}, bold=True)
        if col not in df.columns:
            row["month_vals"] = {k: 0 for k in month_cols}
            row["daily"] = {ddmy(d): 0 for d in last_dates}
            return row
        daily_series = df.groupby(df[date_col].dt.normalize())[col].sum()
        month_totals = df.groupby([df[date_col].dt.year, df[date_col].dt.month])[col].sum()
        cur_ym = months[-1] if months else None
        for (y, m) in months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            total = month_totals.get((y, m), 0)
            if (y, m) == cur_ym:
                elapsed = days_elapsed_in_month(df, date_col, y, m)
                total = project_current(total, elapsed, days_in_month(y, m))
            row["month_vals"][key] = round(safe_div(total, 1_000_000), 2)
        for d in last_dates:
            row["daily"][ddmy(d)] = round(safe_div(float(daily_series.get(d, 0)), 1_000_000), 2)
        return row

    total_revenue_mn = build_month_total_row("REVENUE", "TOTAL REVENUE (Mn Naira)", "REVENUE")

    RENEWAL_TXNS = ["Subscription Renewal", "Suspend Renewal", "Grace Renewal"]

    total_revenue = build_row("REVENUE", "Total Revenue", "REVENUE", lambda d: d)
    total_success = build_row("SUCCESS", "Total Success", "COUNT", lambda d: d)
    total_arpu = ratio_row("Total Trans ARPU", total_revenue, total_success)

    subs_revenue = build_row("REVENUE", "Subs Revenue", "REVENUE",
                              lambda d: d[d["TRANSACTION"] == "New Subscription"])
    subs_success = build_row("SUCCESS", "Subs Success", "COUNT",
                              lambda d: d[d["TRANSACTION"] == "New Subscription"])
    subs_arpu = ratio_row("Subs Trans ARPU", subs_revenue, subs_success)

    total_renewal_revenue = build_row("REVENUE", "Total Renewal Revenue", "REVENUE",
                                       lambda d: d[d["TRANSACTION"].isin(RENEWAL_TXNS)])
    total_renewal_success = build_row("SUCCESS", "Total Renewal Success", "COUNT",
                                       lambda d: d[d["TRANSACTION"].isin(RENEWAL_TXNS)])
    renewal_arpu = ratio_row("Renewal Trans ARPU", total_renewal_revenue, total_renewal_success)

    success_sub_renewal = build_row("SUCCESS", "Subscription Renewal", "COUNT",
                                     lambda d: d[d["TRANSACTION"] == "Subscription Renewal"])
    success_suspend_renewal = build_row("SUCCESS", "Suspend Renewal", "COUNT",
                                         lambda d: d[d["TRANSACTION"] == "Suspend Renewal"])
    success_grace_renewal = build_row("SUCCESS", "Grace Renewal", "COUNT",
                                       lambda d: d[d["TRANSACTION"] == "Grace Renewal"])
    revenue_sub_renewal = build_row("REVENUE", "Subscription Renewal", "REVENUE",
                                     lambda d: d[d["TRANSACTION"] == "Subscription Renewal"])
    revenue_suspend_renewal = build_row("REVENUE", "Suspend Renewal", "REVENUE",
                                         lambda d: d[d["TRANSACTION"] == "Suspend Renewal"])
    revenue_grace_renewal = build_row("REVENUE", "Grace Renewal", "REVENUE",
                                       lambda d: d[d["TRANSACTION"] == "Grace Renewal"])

    rows_out = [
        total_revenue_mn,
        total_revenue, total_success, total_arpu,
        subs_revenue, subs_success, subs_arpu,
        total_renewal_revenue, total_renewal_success, renewal_arpu,
        success_sub_renewal, success_suspend_renewal, success_grace_renewal,
        revenue_sub_renewal, revenue_suspend_renewal, revenue_grace_renewal,
    ]

    if len(months) >= 2:
        cur = f"{calendar.month_abbr[months[-1][1]]}'{str(months[-1][0])[2:]}"
        prev = f"{calendar.month_abbr[months[-2][1]]}'{str(months[-2][0])[2:]}"
    else:
        cur = prev = month_cols[-1] if month_cols else ""
    for row in rows_out:
        c, p = row["month_vals"].get(cur, 0), row["month_vals"].get(prev, 0)
        row["growth"] = f"{round(safe_div(c - p, p) * 100, 1)}%" if p else "0%"

    protect = lambda r: bool(r.get("bold"))
    rows_out = drop_zero_recent_rows(rows_out, month_cols[-3:], protect_keys=protect)
    return dict(month_cols=month_cols, growth_col=f"{cur} vs {prev}", daily_cols=[ddmy(d) for d in last_dates],
                rows=rows_out, as_of=max_date.strftime("%d-%b-%Y"))


def build_msap_box(df):
    """CALLERFEEL 'MSAP BOX' Dashboard (added 2026-09-18), from the same
    Callerfeel_MSAP_Report.csv as MSAP Report. Mirrors build_callerfeel_
    interface()'s "Total + per-category Count/Revenue block" shape (Total
    row + category rows sorted descending by recent-3-month activity,
    zero-activity rows hidden, "Monthly Average + Day-wise" convention) but
    the category dimension is PRODUCT NAME (the MSAP Box catalog - 50
    distinct values, e.g. "CallerFeel Monthly", "CallerFeel Awoof Weekly")
    instead of bearer_id (Interface), and the Type toolbar filter is
    TRANSACTION collapsed into two groups per the user's own explicit
    mapping: "New Subs" = TRANSACTION="New Subscription", "Renewal" =
    TRANSACTION in {Grace Renewal, Subscription Renewal, Suspend Renewal}.
    Together the two groups cover every row in the file (TRANSACTION has
    exactly these 4 values, no other/blank), so "both types selected" (the
    default) is equivalent to the file's own combined totals - same
    property Zero Fallback+Paid Download has in the Interface Dashboards,
    reusing the identical combined-vs-narrowed `rows`/`rows_combined` split.

    No AutoRenew rows or %age rows here (not requested); the single days-
    per-month denominator is computed once against the whole (Type-)filtered
    dataframe, same convention as every other row-average dashboard in this
    codebase.
    """
    empty = dict(month_cols=[], growth_col="", daily_cols=[], rows=[], rows_combined=[], as_of="")
    if df is None or df.empty:
        return empty

    date_col = "DATE"
    d = df.dropna(subset=[date_col]).copy() if date_col in df.columns else df.iloc[0:0].copy()
    if d.empty or "PRODUCT NAME" not in d.columns or "TRANSACTION" not in d.columns:
        return empty

    max_date = d[date_col].max()
    all_months = sorted(set(zip(d[date_col].dt.year, d[date_col].dt.month)))
    months = cap_months(all_months)
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]

    daily_dates = recent_window_dates(d[date_col], RECENT_MONTHS_DAILY, max_date)
    date_cols = [ddmy(dd) for dd in daily_dates]

    actual_days_per_month = {
        k: v for k, v in d.groupby(
            [d[date_col].dt.year, d[date_col].dt.month]
        )[date_col].apply(lambda s: s.dt.normalize().nunique()).items()
    }

    recent3_months = all_months[-3:] if len(all_months) > 3 else all_months

    if len(months) >= 2:
        cur_y, cur_m = months[-1]
        prev_y, prev_m = months[-2]
        cur_label = f"{calendar.month_abbr[cur_m]}'{str(cur_y)[2:]}"
        prev_label = f"{calendar.month_abbr[prev_m]}'{str(prev_y)[2:]}"
    else:
        cur_label = prev_label = month_cols[-1] if month_cols else ""
    growth_col_name = f"{cur_label} vs {prev_label}"

    RENEWAL_TXNS = ["Subscription Renewal", "Suspend Renewal", "Grace Renewal"]
    d["_txn_type"] = np.where(
        d["TRANSACTION"] == "New Subscription", "New Subs",
        np.where(d["TRANSACTION"].isin(RENEWAL_TXNS), "Renewal", None)
    )

    def make_row(product, kind, type_label, month_grp, daily_grp, round_digits):
        row = dict(product=product, values=kind, type=type_label, month_vals={}, daily={})
        for (y, m) in months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            dim = actual_days_per_month.get((y, m)) or days_in_month(y, m)
            total = month_grp.get((product, y, m), 0) if product is not None else month_grp.get((y, m), 0)
            row["month_vals"][key] = round(safe_div(total, dim), round_digits)
        for dd in daily_dates:
            v = daily_grp.get((product, dd), 0) if product is not None else daily_grp.get(dd, 0)
            row["daily"][ddmy(dd)] = int(v) if kind == "Count" else round(float(v), 2)
        c = row["month_vals"].get(cur_label, 0)
        p = row["month_vals"].get(prev_label, 0)
        row["growth"] = f"{round(safe_div(c - p, p) * 100, 1)}%" if p else ("0%" if c == 0 else "100%")
        return row

    def build_blocks_for_type(sub_df, type_label):
        products = sorted(sub_df["PRODUCT NAME"].dropna().unique())

        month_cnt_grp = sub_df.groupby(["PRODUCT NAME", sub_df[date_col].dt.year, sub_df[date_col].dt.month])["COUNT"].sum()
        month_rev_grp = sub_df.groupby(["PRODUCT NAME", sub_df[date_col].dt.year, sub_df[date_col].dt.month])["REVENUE"].sum()
        daily_cnt_grp = sub_df.groupby(["PRODUCT NAME", sub_df[date_col].dt.normalize()])["COUNT"].sum()
        daily_rev_grp = sub_df.groupby(["PRODUCT NAME", sub_df[date_col].dt.normalize()])["REVENUE"].sum()

        total_month_cnt = sub_df.groupby([sub_df[date_col].dt.year, sub_df[date_col].dt.month])["COUNT"].sum()
        total_month_rev = sub_df.groupby([sub_df[date_col].dt.year, sub_df[date_col].dt.month])["REVENUE"].sum()
        total_daily_cnt = sub_df.groupby(sub_df[date_col].dt.normalize())["COUNT"].sum()
        total_daily_rev = sub_df.groupby(sub_df[date_col].dt.normalize())["REVENUE"].sum()

        cnt_entries = []
        for product in products:
            recent3_total = sum(month_cnt_grp.get((product, y, m), 0) for (y, m) in recent3_months)
            if recent3_total == 0:
                continue
            cnt_entries.append((recent3_total, make_row(product, "Count", type_label, month_cnt_grp, daily_cnt_grp, 2)))
        cnt_entries.sort(key=lambda r: -r[0])
        total_count_row = make_row(None, "Count", type_label, total_month_cnt, total_daily_cnt, 2)
        total_count_row["product"] = "Total Count"
        total_count_row["bold"] = True
        count_block = [total_count_row] + [r for _, r in cnt_entries]

        rev_entries = []
        for product in products:
            recent3_total = sum(month_rev_grp.get((product, y, m), 0) for (y, m) in recent3_months)
            if recent3_total == 0:
                continue
            rev_entries.append((recent3_total, make_row(product, "Revenue", type_label, month_rev_grp, daily_rev_grp, 2)))
        rev_entries.sort(key=lambda r: -r[0])
        total_rev_row = make_row(None, "Revenue", type_label, total_month_rev, total_daily_rev, 2)
        total_rev_row["product"] = "Total Revenue"
        total_rev_row["bold"] = True
        rev_block = [total_rev_row] + [r for _, r in rev_entries]

        return count_block, rev_block

    combined_count_block, combined_rev_block = build_blocks_for_type(d, None)
    newsubs_count_block, newsubs_rev_block = build_blocks_for_type(d[d["_txn_type"] == "New Subs"], "New Subs")
    renewal_count_block, renewal_rev_block = build_blocks_for_type(d[d["_txn_type"] == "Renewal"], "Renewal")

    out_rows = newsubs_count_block + renewal_count_block + newsubs_rev_block + renewal_rev_block
    combined_rows = combined_count_block + combined_rev_block

    return dict(month_cols=month_cols, growth_col=growth_col_name, daily_cols=date_cols,
                rows=out_rows, rows_combined=combined_rows,
                as_of=max_date.strftime("%d-%b-%Y"))


# CALLERFEEL "MSAP PricePoint" sub-dashboard (added 2026-09-27), from the same
# Callerfeel_MSAP_Report.csv as MSAP Report/MSAP BOX above. Mirrors the main
# dashboard's build_price_point() row shape (two label columns + Month
# average/Date convention + 3-months zero-row-drop) but pivots on this
# file's own TRANSACTION/"PRICE POINT" columns instead of hist_crbt's
# operation/charging_amount. User request verbatim: 'add Sub dashboard name
# "MSAP PricePoint" from file Callerfeel_MSAP_Report.csv and create Column
# name "TTYPE" where "New Subs comes from New Subscription" and "Renewal
# comes from total of Grace Renewal, Suspend Renewal, Subscription Renewal",
# next column is "PRICE POINT" and values will be sum(COUNT). keep the
# month average condition and date as it is with 3 months condition.'
# The New Subs/Renewal TTYPE mapping is numerically identical to build_
# msap_box()'s own "_txn_type" grouping just above - same RENEWAL_TXNS list,
# same two labels - kept as its own local list here rather than sharing a
# module-level constant, to match how build_price_point/build_msap_report
# each keep their own renewal-txn list local rather than a shared global.
def build_msap_pricepoint(df):
    empty = dict(month_cols=[], growth_col="", date_cols=[], rows=[], as_of="")
    date_col = "DATE"
    if df is None or df.empty or date_col not in df.columns or "PRICE POINT" not in df.columns:
        return empty

    RENEWAL_TXNS = ["Subscription Renewal", "Suspend Renewal", "Grace Renewal"]
    d = df.dropna(subset=[date_col]).copy()
    d["TTYPE"] = np.where(
        d["TRANSACTION"] == "New Subscription", "New Subs",
        np.where(d["TRANSACTION"].isin(RENEWAL_TXNS), "Renewal", None))
    d = d.dropna(subset=["TTYPE", "PRICE POINT"])
    if d.empty:
        return empty

    max_date = d[date_col].max()
    months = cap_months(sorted(set(zip(d[date_col].dt.year, d[date_col].dt.month))))
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]
    last_dates = recent_window_dates(d[date_col], RECENT_MONTHS_DAILY, max_date)

    # actual data-days present per month, so an in-progress month isn't
    # averaged down by dividing by the full calendar month length - same
    # convention as build_price_point()/build_msap_report() above.
    days_per_month = {
        k: v for k, v in d.groupby(
            [d[date_col].dt.year, d[date_col].dt.month]
        )[date_col].apply(lambda s: s.dt.normalize().nunique()).items()
    }

    price_points = sorted(d["PRICE POINT"].dropna().unique())
    month_grp = d.groupby(["TTYPE", "PRICE POINT", d[date_col].dt.year, d[date_col].dt.month])["COUNT"].sum()
    daily_grp = d.groupby(["TTYPE", "PRICE POINT", d[date_col].dt.normalize()])["COUNT"].sum()

    rows = []
    for ttype in ["New Subs", "Renewal"]:
        for pp in price_points:
            row = dict(ttype=ttype, price_point=int(pp), month_vals={}, daily={})
            for (y, m) in months:
                key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
                total = month_grp.get((ttype, pp, y, m), 0)
                dim = days_per_month.get((y, m)) or days_in_month(y, m)
                row["month_vals"][key] = round(safe_div(total, dim), 1)
            for dte in last_dates:
                row["daily"][ddmy(dte)] = int(daily_grp.get((ttype, pp, dte), 0))
            rows.append(row)

    if len(months) >= 2:
        cur = f"{calendar.month_abbr[months[-1][1]]}'{str(months[-1][0])[2:]}"
        prev = f"{calendar.month_abbr[months[-2][1]]}'{str(months[-2][0])[2:]}"
    else:
        cur = prev = month_cols[-1] if month_cols else ""
    for row in rows:
        c, p = row["month_vals"].get(cur, 0), row["month_vals"].get(prev, 0)
        row["growth"] = f"{round(safe_div(c - p, p) * 100, 1)}%" if p else "0%"

    rows = drop_zero_recent_rows(rows, month_cols[-3:])
    return dict(month_cols=month_cols, growth_col=f"{cur} vs {prev}", date_cols=[ddmy(dte) for dte in last_dates],
                rows=rows, as_of=max_date.strftime("%d-%b-%Y") if pd.notna(max_date) else "")


# CALLERFEEL "Analytics Dashboard" (added 2026-10-08). User request: add an
# Analytics Dashboard under CALLERFEEL, sourced from the MSAP Report
# (Callerfeel_MSAP_Report.csv) for revenue/ARPU/price-point views and from the
# Base Dashboard source (Callerfeel_Reports_Base.csv) for the Box base views:
#   - Key insights, last 3 months: CALLERFEEL REVENUE (Mn Naira) (= MSAP
#     Report's "TOTAL REVENUE (Mn Naira)" row, current month projected),
#     Box Subs Trans ARPU, Box Renewal Trans ARPU, Active/Grace/Suspend Box.
#   - MSAP Report charts: last-30-days stacked tower (Box Subs Rev / Box
#     Renewal Rev, %age split, total on top, plus 3-month and 7-day average
#     towers), a monthly stacked chart (last 12 months, month check-boxes,
#     current month projected) and a Box Subs/Renewal Trans ARPU line chart.
#   - Base charts: Callerfeel Base Trend (stacked Active/Grace/Suspend, Mn)
#     and Callerfeel Base Breakup (3 towers, latest snapshot, Mn).
#   - MSAP PricePoint: two price-wise pies (New Subs = "Box Subs", Renewal =
#     "Box Renewal"), current month only.
# New Subs = TRANSACTION "New Subscription"; Renewal = Subscription Renewal +
# Suspend Renewal + Grace Renewal - the same two groups MSAP Report/MSAP BOX/
# MSAP PricePoint already use, so every figure here reconciles with them.
def build_callerfeel_analytics(msap, cf_base):
    TREND_MONTHS_CAP = 24      # months offered by the monthly chart's check-boxes
    DAILY_WINDOW_DAYS = 30
    date_col = "DATE"
    if msap is None or msap.empty or date_col not in msap.columns:
        return None
    RENEWAL_TXNS = ["Subscription Renewal", "Suspend Renewal", "Grace Renewal"]
    df = msap.dropna(subset=[date_col]).copy()
    df["_grp"] = np.where(df["TRANSACTION"] == "New Subscription", "subs",
                          np.where(df["TRANSACTION"].isin(RENEWAL_TXNS), "renewal", None))
    df = df.dropna(subset=["_grp"])
    if df.empty:
        return None
    df["_day"] = df[date_col].dt.normalize()
    max_date = df["_day"].max()
    all_months = sorted(set(zip(df[date_col].dt.year, df[date_col].dt.month)))
    cur_ym = all_months[-1]
    cur_elapsed = days_elapsed_in_month(df, date_col, *cur_ym)
    cur_dim = days_in_month(*cur_ym)
    is_partial_current = cur_elapsed < cur_dim

    def mlabel(y, m):
        return f"{calendar.month_abbr[m]}'{str(y)[2:]}"

    month_grp = df.groupby([df[date_col].dt.year, df[date_col].dt.month, "_grp"])[["REVENUE", "COUNT"]].sum()

    def mval(y, m, grp, col):
        try:
            return float(month_grp.loc[(y, m, grp), col])
        except KeyError:
            return 0.0

    def proj(y, m, v):
        if (y, m) == cur_ym and is_partial_current:
            return project_current(v, cur_elapsed, cur_dim)
        return v

    first_day = df.groupby([df[date_col].dt.year, df[date_col].dt.month])["_day"].min()

    def data_from(y, m):
        fd = first_day.get((y, m))
        return f"{fd.day}-{calendar.month_abbr[m]}" if fd is not None and fd.day > 1 else ""

    # ---- Base (Box Base) end-of-month snapshots, same convention as
    # build_callerfeel_base(): the month's latest report date wins ----
    base_by_month, base_latest, base_as_of = {}, None, ""
    if cf_base is not None and not cf_base.empty and "Report Date" in cf_base.columns:
        bb = cf_base[cf_base["Subscription Type"] == "Box Base"].dropna(subset=["Report Date"]).copy()
        if not bb.empty:
            bb["_day"] = bb["Report Date"].dt.normalize()
            daily = bb.groupby(["_day", "User Status"])["Base Count"].sum().unstack(fill_value=0)
            for col in ("Active", "Grace", "Suspended"):
                if col not in daily.columns:
                    daily[col] = 0
            for (y, m) in sorted(set(zip(daily.index.year, daily.index.month)))[-TREND_MONTHS_CAP:]:
                md = [dd for dd in daily.index if dd.year == y and dd.month == m]
                snap_day = max(md)
                r = daily.loc[snap_day]
                base_by_month[(y, m)] = dict(label=mlabel(y, m), date=snap_day.strftime("%d-%b-%Y"),
                                             active=float(r["Active"]), grace=float(r["Grace"]),
                                             suspend=float(r["Suspended"]))
            last_day = daily.index.max()
            r = daily.loc[last_day]
            base_as_of = last_day.strftime("%d-%b-%Y")
            base_latest = dict(label=base_as_of, active=float(r["Active"]), grace=float(r["Grace"]),
                               suspend=float(r["Suspended"]))

    # ---- Key insights: last 3 months ----
    # MTD / LMTD (2026-10-21, user request: same condition as the CRBT+Lyrics
    # cards): revenue (subs + renewal) through day-of-month N = days elapsed
    # of the current month, for every card. A month whose MSAP data starts
    # after the 1st (data_from) has no comparable period -> None ("—").
    def _cf_mtd(y, m):
        if (y, m) != cur_ym and data_from(y, m):
            return None
        sub = df[(df[date_col].dt.year == y) & (df[date_col].dt.month == m)
                 & (df[date_col].dt.day <= int(cur_elapsed))]
        return float(sub["REVENUE"].sum())
    _cf_prev_ym = (cur_ym[0], cur_ym[1] - 1) if cur_ym[1] > 1 else (cur_ym[0] - 1, 12)
    _cf_cur_mtd, _cf_prev_mtd = _cf_mtd(*cur_ym), _cf_mtd(*_cf_prev_ym)
    _cf_mtd_growth = (round((_cf_cur_mtd - _cf_prev_mtd) / _cf_prev_mtd * 100, 1)
                      if _cf_cur_mtd is not None and _cf_prev_mtd else None)

    kpi_rows = []
    for (y, m) in all_months[-3:]:
        s_rev, s_cnt = mval(y, m, "subs", "REVENUE"), mval(y, m, "subs", "COUNT")
        _mt = _cf_mtd(y, m)
        r_rev, r_cnt = mval(y, m, "renewal", "REVENUE"), mval(y, m, "renewal", "COUNT")
        b = base_by_month.get((y, m))
        kpi_rows.append(dict(
            label=mlabel(y, m), is_current=(y, m) == cur_ym and is_partial_current,
            data_from=data_from(y, m),
            revenue_mn=round(proj(y, m, s_rev + r_rev) / 1e6, 2),
            # Box Base ARPU (added 2026-10-15, user request: "calculate this
            # ARPU from projected revenue"): month revenue - PROJECTED to a
            # full month for the current partial month, same figure as
            # revenue_mn - divided by the month's total Box Base
            # (Active + Grace + Suspend, same end-of-month snapshot as
            # active_box/grace_box/suspend_box). None when no base snapshot.
            # REVISED same day per user: ARPU = TOTAL REVENUE (Mn Naira, MSAP
            # report, projected for the current month) / ACTIVE Box only.
            base_arpu=(round(safe_div(proj(y, m, s_rev + r_rev), b["active"]), 0)
                       if b and b["active"] > 0 else None),
            subs_arpu=round(safe_div(s_rev, s_cnt), 2),
            renewal_arpu=round(safe_div(r_rev, r_cnt), 2),
            active_box=int(b["active"]) if b else None,
            grace_box=int(b["grace"]) if b else None,
            suspend_box=int(b["suspend"]) if b else None,
            box_base=int(b["active"] + b["grace"] + b["suspend"]) if b else None,
            mtd_rev_mn=(round(_mt / 1e6, 2) if _mt is not None else None),
            mtd_days=int(cur_elapsed), mtd_month_abbr=calendar.month_abbr[m],
            mtd_growth_pct=(_cf_mtd_growth if (y, m) == cur_ym else None),
        ))

    # ---- Day-wise tower chart: last 30 days + 3-month and 7-day averages ----
    day_grp = df.groupby(["_day", "_grp"])["REVENUE"].sum().unstack(fill_value=0)
    for col in ("subs", "renewal"):
        if col not in day_grp.columns:
            day_grp[col] = 0
    win_start = max_date - pd.Timedelta(days=DAILY_WINDOW_DAYS - 1)

    # Layout (user request 2026-10-08, "similar to" the Interface New
    # Activation & Renewal chart): first the daily-average tower of each of
    # the last 3 calendar months (kind="month_avg"), then the last-7-days
    # average tower (kind="week_avg"), then one tower per day for the last 30
    # days (kind="day"). Averages = sum / days-with-data in that window.
    def avg_entry(label, sub_df, kind, note=""):
        n = len(sub_df)
        if not n:
            return None
        return dict(label=label, note=note, kind=kind, is_avg=True,
                    subs=round(float(sub_df["subs"].sum()) / n / 1e6, 4),
                    renewal=round(float(sub_df["renewal"].sum()) / n / 1e6, 4), weekday=-1)

    def period(sub_df):
        a, b = sub_df.index.min(), sub_df.index.max()
        return f"{a.day:02d} {calendar.month_abbr[a.month]}-{b.day:02d} {calendar.month_abbr[b.month]}"

    daily_trend = []
    for (y, m) in all_months[-3:]:
        sdf = day_grp[(day_grp.index.year == y) & (day_grp.index.month == m)]
        # label is the bare month name (user request 2026-10-08: "keep month
        # name only like Aug'26, Sep'26") - no "Avg" suffix, no sub-note.
        e = avg_entry(mlabel(y, m), sdf, "month_avg", "")
        if e:
            daily_trend.append(e)
    d7 = day_grp[day_grp.index >= max_date - pd.Timedelta(days=6)]
    e = avg_entry("Last 7 Days", d7, "week_avg", period(d7) if len(d7) else "")
    if e:
        daily_trend.append(e)
    for dte, r in day_grp[day_grp.index >= win_start].sort_index().iterrows():
        daily_trend.append(dict(label=ddmy(dte), note="", kind="day", is_avg=False,
                                subs=round(float(r["subs"]) / 1e6, 4),
                                renewal=round(float(r["renewal"]) / 1e6, 4),
                                weekday=int(dte.weekday())))

    # ---- Monthly chart (all months offered; UI pre-selects the latest 12) ----
    trend_months = all_months[-TREND_MONTHS_CAP:]
    monthly, arpu_trend = [], []
    for (y, m) in trend_months:
        s_rev, s_cnt = mval(y, m, "subs", "REVENUE"), mval(y, m, "subs", "COUNT")
        r_rev, r_cnt = mval(y, m, "renewal", "REVENUE"), mval(y, m, "renewal", "COUNT")
        is_cur = (y, m) == cur_ym and is_partial_current
        monthly.append(dict(label=mlabel(y, m), is_current=is_cur, data_from=data_from(y, m),
                            subs=round(proj(y, m, s_rev) / 1e6, 4),
                            renewal=round(proj(y, m, r_rev) / 1e6, 4)))
        arpu_trend.append(dict(label=mlabel(y, m), is_current=is_cur, data_from=data_from(y, m),
                               subs=round(safe_div(s_rev, s_cnt), 2),
                               renewal=round(safe_div(r_rev, r_cnt), 2)))

    # ---- Base charts ----
    base_trend = [dict(label=v["label"], date=v["date"], active=round(v["active"] / 1e6, 4),
                       grace=round(v["grace"] / 1e6, 4), suspend=round(v["suspend"] / 1e6, 4))
                  for k, v in sorted(base_by_month.items())]
    # last 12 calendar months ending at the current month (added 2026-10-14);
    # only months that actually have Box Base data are kept
    base_12m = []
    for i in range(11, -1, -1):
        yy, mm = cur_ym[0], cur_ym[1] - i
        while mm < 1:
            mm += 12
            yy -= 1
        b = base_by_month.get((yy, mm))
        if not b:
            continue          # no Box Base data that month -> no slot (user request 2026-10-14)
        base_12m.append(dict(label=mlabel(yy, mm), date=(b["date"] if b else ""),
                             active=(round(b["active"] / 1e6, 4) if b else None),
                             grace=(round(b["grace"] / 1e6, 4) if b else None),
                             suspend=(round(b["suspend"] / 1e6, 4) if b else None)))
    base_breakup = None
    if base_latest:
        base_breakup = dict(label=base_latest["label"], active=round(base_latest["active"] / 1e6, 4),
                            grace=round(base_latest["grace"] / 1e6, 4),
                            suspend=round(base_latest["suspend"] / 1e6, 4))

    # ---- Price-wise pies (current month, count-wise) ----
    cur_df = df[(df[date_col].dt.year == cur_ym[0]) & (df[date_col].dt.month == cur_ym[1])]

    def price_mix(grp):
        sub = cur_df[cur_df["_grp"] == grp].dropna(subset=["PRICE POINT"])
        total = sub["COUNT"].sum()
        if total == 0:
            return []
        g = sub.groupby("PRICE POINT")["COUNT"].sum().sort_values(ascending=False)
        out = []
        for idx, v in g.head(6).items():
            pp = int(idx)
            out.append(dict(label="0 Naira (Free)" if pp == 0 else f"{pp} Naira", value=int(v),
                            pct=float(round(v / total * 100, 1))))
        rest = g.iloc[6:].sum()
        if rest > 0:
            out.append(dict(label="Others", value=int(rest), pct=float(round(rest / total * 100, 1))))
        return out

    # previous full month's count-wise price mix ({label: pct}), used only by the
    # Analytics PowerPoint's "price point mix grew / fell vs previous month"
    # comments (added 2026-10-14)
    def price_pct_map(grp):
        if len(all_months) < 2:
            return {}
        py, pm = all_months[-2]
        pdf = df[(df[date_col].dt.year == py) & (df[date_col].dt.month == pm) & (df["_grp"] == grp)]
        pdf = pdf.dropna(subset=["PRICE POINT"])
        tot = pdf["COUNT"].sum()
        if tot == 0:
            return {}
        g = pdf.groupby("PRICE POINT")["COUNT"].sum()
        return {("0 Naira (Free)" if int(i) == 0 else f"{int(i)} Naira"): float(round(v / tot * 100, 1))
                for i, v in g.items()}

    # ---- Highlights / Lowlights (added 2026-10-08): current month (projected
    # to a full month while in progress) vs the previous month, same approach
    # as the CRBT+LYRICS Analytics Dashboard's movers - candidates are ranked
    # by relative (%) change, "good" direction up for revenue/count/ARPU/Active
    # Box and down for Grace/Suspend Box; Total Revenue + Total Trans ARPU are
    # always surfaced first when they moved in that direction. Skipped when the
    # previous month is itself a part-month (data starting mid-month), since
    # that comparison would be meaningless.
    movers, mv_cur_label, mv_prev_label = [], mlabel(*cur_ym), ""
    if len(all_months) >= 2:
        prev_ym = all_months[-2]
        mv_prev_label = mlabel(*prev_ym)
        if not data_from(*prev_ym):
            def add_mover(label, cur_v, prev_v, fmt, baseline=0):
                cur_v, prev_v = float(cur_v), float(prev_v)
                delta = cur_v - prev_v
                if delta == 0:
                    return
                if baseline and max(abs(cur_v), abs(prev_v)) < baseline:
                    return
                pct = safe_div(delta, prev_v) * 100 if prev_v else (100.0 if cur_v else 0.0)
                movers.append(dict(label=label, delta=delta, pct=float(round(pct, 1)),
                                   cur=cur_v, prev=prev_v, fmt=fmt))

            def month_rows(ym):
                return df[(df[date_col].dt.year == ym[0]) & (df[date_col].dt.month == ym[1])]

            c_rows, p_rows = month_rows(cur_ym), month_rows(prev_ym)
            cp = lambda v: proj(cur_ym[0], cur_ym[1], v)

            c_rev = {g: cp(mval(*cur_ym, g, "REVENUE")) for g in ("subs", "renewal")}
            p_rev = {g: mval(*prev_ym, g, "REVENUE") for g in ("subs", "renewal")}
            c_cnt = {g: cp(mval(*cur_ym, g, "COUNT")) for g in ("subs", "renewal")}
            p_cnt = {g: mval(*prev_ym, g, "COUNT") for g in ("subs", "renewal")}
            add_mover("CALLERFEEL Revenue", sum(c_rev.values()), sum(p_rev.values()), "mn", 1_000_000)
            add_mover("Box Subs Revenue", c_rev["subs"], p_rev["subs"], "mn", 1_000_000)
            add_mover("Box Renewal Revenue", c_rev["renewal"], p_rev["renewal"], "mn", 1_000_000)
            add_mover("Box Subs Count", c_cnt["subs"], p_cnt["subs"], "count", 1000)
            add_mover("Box Renewal Count", c_cnt["renewal"], p_cnt["renewal"], "count", 1000)
            add_mover("Total Trans ARPU", safe_div(sum(c_rev.values()), sum(c_cnt.values())),
                      safe_div(sum(p_rev.values()), sum(p_cnt.values())), "arpu", 10)
            add_mover("Box Subs Trans ARPU", safe_div(c_rev["subs"], c_cnt["subs"]),
                      safe_div(p_rev["subs"], p_cnt["subs"]), "arpu", 10)
            add_mover("Box Renewal Trans ARPU", safe_div(c_rev["renewal"], c_cnt["renewal"]),
                      safe_div(p_rev["renewal"], p_cnt["renewal"]), "arpu", 10)

            # renewal split by TRANSACTION
            c_tx = c_rows.groupby("TRANSACTION")["REVENUE"].sum()
            p_tx = p_rows.groupby("TRANSACTION")["REVENUE"].sum()
            for tx in RENEWAL_TXNS:
                add_mover(f"{tx} Revenue", cp(float(c_tx.get(tx, 0))), float(p_tx.get(tx, 0)), "mn", 1_000_000)

            # price-point level revenue movers, Box Subs / Box Renewal
            for grp, name in (("subs", "Box Subs"), ("renewal", "Box Renewal")):
                cpp = c_rows[c_rows["_grp"] == grp].groupby("PRICE POINT")["REVENUE"].sum()
                ppp = p_rows[p_rows["_grp"] == grp].groupby("PRICE POINT")["REVENUE"].sum()
                for pp in set(cpp.index) | set(ppp.index):
                    if pd.isna(pp):
                        continue
                    add_mover(f"{name} @ {int(pp)} Naira", cp(float(cpp.get(pp, 0))), float(ppp.get(pp, 0)),
                              "mn", 2_000_000)

            # product (box) level revenue movers
            if "PRODUCT NAME" in df.columns:
                cpr = c_rows.groupby("PRODUCT NAME")["REVENUE"].sum()
                ppr = p_rows.groupby("PRODUCT NAME")["REVENUE"].sum()
                for pr in set(cpr.index) | set(ppr.index):
                    add_mover(f"Product: {pr}", cp(float(cpr.get(pr, 0))), float(ppr.get(pr, 0)), "mn", 2_000_000)

            # Box base (latest snapshot vs previous month-end): Active up is good, Grace/Suspend up is bad
            bc, bp = base_by_month.get(cur_ym), base_by_month.get(prev_ym)
            if bc and bp:
                add_mover("Active Box Base", bc["active"], bp["active"], "count", 1000)
                add_mover("Grace Box Base", bc["grace"], bp["grace"], "count_bad", 1000)
                add_mover("Suspend Box Base", bc["suspend"], bp["suspend"], "count_bad", 1000)

    # ---- MTD vs LMTD (added 2026-10-14 for the Analytics PowerPoint export):
    # revenue of the current month's days 1..N (N = latest data day) against
    # the SAME day range of the previous calendar month ----
    mtd = None
    if len(all_months) >= 2 and (all_months[-2][0], all_months[-2][1]) == (
            (cur_ym[0], cur_ym[1] - 1) if cur_ym[1] > 1 else (cur_ym[0] - 1, 12)):
        pym = all_months[-2]
        n_day = int(max_date.day)

        def mtd_sum(ym):
            sub = df[(df[date_col].dt.year == ym[0]) & (df[date_col].dt.month == ym[1])
                     & (df[date_col].dt.day <= n_day)]
            r = {g: float(sub[sub["_grp"] == g]["REVENUE"].sum()) for g in ("subs", "renewal")}
            c = {g: float(sub[sub["_grp"] == g]["COUNT"].sum()) for g in ("subs", "renewal")}
            return r, c
        c_r, c_c = mtd_sum(cur_ym)
        p_r, p_c = mtd_sum(pym)
        mtd = dict(day=n_day, cur_label=mlabel(*cur_ym), prev_label=mlabel(*pym),
                   cur_total=round((c_r["subs"] + c_r["renewal"]) / 1e6, 4),
                   prev_total=round((p_r["subs"] + p_r["renewal"]) / 1e6, 4),
                   cur_subs=round(c_r["subs"] / 1e6, 4), prev_subs=round(p_r["subs"] / 1e6, 4),
                   cur_renewal=round(c_r["renewal"] / 1e6, 4), prev_renewal=round(p_r["renewal"] / 1e6, 4))

    def mv_good(m):
        return (m["delta"] < 0) if m["fmt"] == "count_bad" else (m["delta"] > 0)

    PINNED = ("CALLERFEEL Revenue", "Total Trans ARPU")

    def mv_list(good):
        pool = [m for m in movers if mv_good(m) == good]
        pinned = [m for m in pool if m["label"] in PINNED]
        rest = sorted([m for m in pool if m["label"] not in PINNED], key=lambda x: -abs(x["pct"]))
        return (pinned + rest)[:4]

    movers_out = dict(cur_label=mv_cur_label, prev_label=mv_prev_label,
                      highlights=mv_list(True), lowlights=mv_list(False))

    return dict(
        as_of=max_date.strftime("%d-%b-%Y"), base_as_of=base_as_of,
        movers=movers_out, mtd=mtd, current_label=mlabel(*cur_ym), is_partial_current=bool(is_partial_current),
        days_elapsed=int(cur_elapsed), days_in_month=int(cur_dim),
        first_data_date=df["_day"].min().strftime("%d-%b-%Y"),
        kpi_rows=kpi_rows, daily_trend=daily_trend, monthly=monthly, arpu_trend=arpu_trend,
        base_trend=base_trend, base_12m=base_12m, base_breakup=base_breakup,
        price_subs=price_mix("subs"), price_renewal=price_mix("renewal"),
        price_subs_prev=price_pct_map("subs"), price_renewal_prev=price_pct_map("renewal"),
        prev_label=(mlabel(*all_months[-2]) if len(all_months) >= 2 else ""),
    )


def callerfeel_interface_mix(ci, top_n=6, max_months=12):
    """Interface-wise Count / Revenue month series for the CALLERFEEL Analytics
    Dashboard (added 2026-10-08), taken straight from the CALLERFEEL Interface
    Dashboard's own combined (all Types) rows so the charts match that
    dashboard's Monthly Average columns exactly: per-interface daily average of
    New Activation (SN,SR,PN) Count / Revenue for service_id=12. Last
    `max_months` months, top `top_n` interfaces (by total over the window) plus
    "Others"."""
    if not ci or not ci.get("rows_combined") or not ci.get("month_cols"):
        return None
    months = ci["month_cols"][-max_months:]
    out = dict(months=months)
    for key, vlabel, total_label in (("count", "Count", "Total Count"), ("revenue", "Revenue", "Total Revenue")):
        rows = [r for r in ci["rows_combined"] if r.get("values") == vlabel and r.get("bearer_id") != total_label]
        if not rows:
            out[key] = dict(keys=[], rows=[])
            continue
        tot = lambda r: sum(float(r["month_vals"].get(m, 0) or 0) for m in months)
        rows = sorted(rows, key=lambda r: -tot(r))
        top, rest = rows[:top_n], rows[top_n:]
        keys = [r["bearer_id"] for r in top] + (["Others"] if rest else [])
        data = []
        for m in months:
            rec = {"label": m}
            for r in top:
                rec[r["bearer_id"]] = float(r["month_vals"].get(m, 0) or 0)
            if rest:
                rec["Others"] = float(sum(float(r["month_vals"].get(m, 0) or 0) for r in rest))
            data.append(rec)
        out[key] = dict(keys=keys, rows=data)
    out["as_of"] = ci.get("as_of", "")
    return out


# Canonical AOS (Age On Service) slab order, oldest-to-newest bucket - a plain
# alphabetical sort would put "180+days" before "31-45days" as strings, so the
# order is spelled out explicitly. Any AOS value seen in the data but not
# listed here (a future new slab) is appended afterwards, sorted, rather than
# silently dropped.
AOS_SLAB_ORDER = ["0-30days", "31-45days", "46-60days", "61-90days",
                   "91-120days", "121-180days", "180+days"]


def build_age_on_service(df):
    """Age_On_Service Dashboard (added 2026-09-21), from AgeOnService_Report.csv
    (reporting_date, AOS, cust_status, Base_Count, servicename). Base_Count is
    an end-of-day snapshot, not a flow, so - per the user's own "in month
    please keep the end of month stats only and date wise stats will remain
    there" - the Month columns use the LAST available reporting_date's value
    within that month (the same `month_sum`/end-of-month-snapshot convention
    build_rbt_base()/build_callerfeel_base() already use for their own Base
    Count rows), while the Date-wise columns show each individual day's raw
    value untouched.

    The user also asked for a Cust_status filter (values seen in the file so
    far: A/G/S - no established letter-code-to-full-name mapping exists
    anywhere else in this codebase for this field, so the literal codes are
    used as-is, both as the row/filter data and as the filter's own labels).
    Unlike every other toolbar filter in this codebase (which only show/hide
    or re-split already-computed rows), narrowing Cust_status here must still
    let "TOTAL BASE COUNT" and the seven AOS %age rows below it recompute
    correctly against whichever combination of statuses is selected - so
    those derived rows can't be precomputed once and cached. Instead, this
    function ships one full end-of-month-snapshot/daily row set PER
    cust_status value (`by_status`), and the front end (renderAgeOnService())
    sums together whichever statuses are currently checked, then derives the
    Total/percentage rows from that combined sum - the one dashboard in this
    codebase where a toolbar filter needs genuine client-side re-aggregation
    (closest existing precedent: build_in_hourly()'s Result/Subs Charge
    filters, though those re-aggregate raw records rather than summing
    several precomputed per-status row sets).

    Service Name filtering (the user's other requested filter) is NOT handled
    here - it happens the normal way, one level up, via build_service_views()
    at the call site in main(), exactly like every other dashboard.
    """
    empty = dict(month_cols=[], growth_col="", daily_cols=[], aos_order=[], statuses=[], by_status={}, as_of="")
    date_col = "reporting_date"
    if df is None or df.empty or date_col not in df.columns:
        return empty

    d = df.dropna(subset=[date_col]).copy()
    if d.empty or "AOS" not in d.columns or "cust_status" not in d.columns or "Base_Count" not in d.columns:
        return empty

    max_date = d[date_col].max()
    months = cap_months(sorted(set(zip(d[date_col].dt.year, d[date_col].dt.month))))
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]
    last_dates = recent_window_dates(d[date_col], RECENT_MONTHS_DAILY, max_date)
    date_cols = [ddmy(dd) for dd in last_dates]

    if len(months) >= 2:
        cur_y, cur_m = months[-1]
        prev_y, prev_m = months[-2]
        cur_label = f"{calendar.month_abbr[cur_m]}'{str(cur_y)[2:]}"
        prev_label = f"{calendar.month_abbr[prev_m]}'{str(prev_y)[2:]}"
    else:
        cur_label = prev_label = month_cols[-1] if month_cols else ""
    growth_col_name = f"{cur_label} vs {prev_label}"

    present_aos = [a for a in AOS_SLAB_ORDER if a in set(d["AOS"])]
    extra_aos = sorted(set(d["AOS"]) - set(AOS_SLAB_ORDER))
    aos_list = present_aos + extra_aos

    statuses = sorted(d["cust_status"].dropna().unique())

    def month_last(daily_series, y, m):
        month_dates = [dd for dd in daily_series.index if dd.year == y and dd.month == m]
        return float(daily_series.loc[max(month_dates)]) if month_dates else 0.0

    by_status = {}
    for status in statuses:
        sub = d[d["cust_status"] == status]
        rows = []
        for aos in aos_list:
            aos_df = sub[sub["AOS"] == aos]
            daily = aos_df.groupby(aos_df[date_col].dt.normalize())["Base_Count"].sum()
            row = dict(aos=aos, month_vals={}, daily={})
            for (y, m) in months:
                key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
                row["month_vals"][key] = month_last(daily, y, m)
            for dd in last_dates:
                row["daily"][ddmy(dd)] = float(daily.get(dd, 0))
            rows.append(row)
        by_status[status] = rows

    return dict(month_cols=month_cols, growth_col=growth_col_name, daily_cols=date_cols,
                aos_order=aos_list, statuses=statuses, by_status=by_status,
                as_of=max_date.strftime("%d-%b-%Y") if pd.notna(max_date) else "")


def build_age_on_service_plan(df):
    """Age_On_Service Dashboard, plan-wise format (changed 2026-10-09), from
    AgeOnService_Plan_Report.csv (reporting_date, AOS, cust_status, PlanID_Name,
    Base_Count, servicename). The AOS slab conditions are unchanged (computed
    in Data_Merge's compute_aos_slab); what changed is the report layout: a
    pivot of AOS slab (rows) x PlanID_Name (columns), for exactly two months -

      * the CURRENT month: the LAST available reporting_date in the latest
        month present in the data, and
      * the PREVIOUS month: the LAST available reporting_date of the calendar
        month immediately before it (blank if the data has none - e.g. the
        plan split only exists from the day this report format started).

    Base_Count is an end-of-day snapshot, so a month's value is that one
    date's value (never summed across dates).

    Like the earlier layout, a Cust Status filter must let the Total and %age
    blocks recompute for any combination of checked statuses, so one full
    {month: {aos: {plan: count}}} block is shipped PER cust_status
    (`by_status`) and the front end sums the checked statuses together.
    Service Name filtering happens one level up via build_service_views()."""
    empty = dict(cur_label="", prev_label="", cur_date="", prev_date="", plans=[],
                 aos_order=[], statuses=[], by_status={}, as_of="")
    date_col = "reporting_date"
    if df is None or df.empty or date_col not in df.columns:
        return empty
    d = df.dropna(subset=[date_col]).copy()
    needed = {"AOS", "cust_status", "PlanID_Name", "Base_Count"}
    if d.empty or not needed.issubset(d.columns):
        return empty

    d["_day"] = d[date_col].dt.normalize()
    max_date = d["_day"].max()
    cur_y, cur_m = max_date.year, max_date.month
    prev_y, prev_m = (cur_y, cur_m - 1) if cur_m > 1 else (cur_y - 1, 12)
    cur_label = f"{calendar.month_abbr[cur_m]}'{str(cur_y)[2:]}"
    prev_label = f"{calendar.month_abbr[prev_m]}'{str(prev_y)[2:]}"

    cur_date = max_date
    prev_days = d.loc[(d["_day"].dt.year == prev_y) & (d["_day"].dt.month == prev_m), "_day"]
    prev_date = prev_days.max() if not prev_days.empty else None

    snap = d[d["_day"] == cur_date]
    snap_prev = d[d["_day"] == prev_date] if prev_date is not None else d.iloc[0:0]
    used = pd.concat([snap, snap_prev])

    plans = sorted(used["PlanID_Name"].dropna().unique())
    present_aos = [a for a in AOS_SLAB_ORDER if a in set(used["AOS"])]
    aos_list = present_aos + sorted(set(used["AOS"]) - set(AOS_SLAB_ORDER))
    statuses = sorted(used["cust_status"].dropna().unique())

    def block(sub):
        g = sub.groupby(["AOS", "PlanID_Name"])["Base_Count"].sum()
        out = {}
        for aos in aos_list:
            out[aos] = {pl: float(g.get((aos, pl), 0)) for pl in plans}
        return out

    by_status = {}
    for status in statuses:
        by_status[status] = dict(
            cur=block(snap[snap["cust_status"] == status]),
            prev=block(snap_prev[snap_prev["cust_status"] == status]) if prev_date is not None else None,
        )

    return dict(cur_label=cur_label, prev_label=prev_label,
                cur_date=cur_date.strftime("%d-%b-%Y"),
                prev_date=prev_date.strftime("%d-%b-%Y") if prev_date is not None else "",
                plans=plans, aos_order=aos_list, statuses=statuses, by_status=by_status,
                as_of=max_date.strftime("%d-%b-%Y"))


def build_in_dashboard(in_hits, in_err_lookup):
    max_date = in_hits["Transaction_Date"].max()
    # IN ERROR tab: pivot IN_CODE x date (or month) with description
    err_pivot = in_hits.groupby(["IN_CODE", in_hits["Transaction_Date"].dt.normalize()])["Counts"].sum().reset_index()
    dates = recent_window_dates(in_hits["Transaction_Date"], RECENT_MONTHS_DAILY, max_date)
    date_cols = [ddmy(d) for d in dates]
    codes = sorted(in_hits["IN_CODE"].unique())
    err_rows = []
    for code in codes:
        row = dict(IN_CODE=int(code), Description=in_err_lookup.get(int(code), "Unknown"), vals={})
        sub = err_pivot[err_pivot["IN_CODE"] == code]
        lookup = dict(zip(sub["Transaction_Date"], sub["Counts"]))
        for d in dates:
            row["vals"][ddmy(d)] = int(lookup.get(d, 0))
        err_rows.append(row)

    # Success % row (added 2026-09-15, follow-up): SUCCESS Charging (the
    # IN_CODE whose IN_Error_Mapping.csv description is "SUCCESS Charging",
    # e.g. 2001 - looked up by description text rather than a hardcoded code
    # so this stays correct if the mapping file's code ever changes) as a %
    # of the total Counts across every IN_CODE, for each date column. Sits on
    # top of the per-code rows.
    success_codes = [c for c, desc in in_err_lookup.items() if str(desc).strip().lower() == "success charging"]
    total_by_date = err_pivot.groupby("Transaction_Date")["Counts"].sum()
    success_by_date = err_pivot[err_pivot["IN_CODE"].isin(success_codes)].groupby("Transaction_Date")["Counts"].sum()
    success_pct_row = dict(IN_CODE=None, Description="Success %", vals={}, bold=True)
    for d in dates:
        tot = total_by_date.get(d, 0)
        suc = success_by_date.get(d, 0)
        success_pct_row["vals"][ddmy(d)] = f"{round(safe_div(suc, tot) * 100, 1)}%" if tot else "-"
    err_rows.insert(0, success_pct_row)

    # Total Hits row (added 2026-10-23, user request): sum(Counts) across every
    # IN_CODE, per date - the denominator of Success %. Sits at the very top.
    total_hits_row = dict(IN_CODE=None, Description="Total Hits", vals={}, bold=True)
    for d in dates:
        total_hits_row["vals"][ddmy(d)] = int(total_by_date.get(d, 0))
    err_rows.insert(0, total_hits_row)

    # APP dashboard: rows = Server, cols = months + growth + last N dates, values = sum(Total_Outgoing_Request)
    months = cap_months(sorted(set(zip(in_hits["Transaction_Date"].dt.year, in_hits["Transaction_Date"].dt.month))))
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]
    servers = sorted(in_hits["Server"].unique())
    app_rows = []
    month_sum = in_hits.groupby(["Server", in_hits["Transaction_Date"].dt.year, in_hits["Transaction_Date"].dt.month])["Total_Outgoing_Request"].sum()
    daily_sum = in_hits.groupby(["Server", in_hits["Transaction_Date"].dt.normalize()])["Total_Outgoing_Request"].sum()
    for srv in servers:
        row = dict(server=srv, month_vals={}, daily={})
        for (y, m) in months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            row["month_vals"][key] = float(month_sum.get((srv, y, m), 0))
        for d in dates:
            row["daily"][ddmy(d)] = float(daily_sum.get((srv, d), 0))
        app_rows.append(row)

    # grand total row
    gt = dict(server="Grand Total", month_vals={}, daily={})
    for key in month_cols:
        gt["month_vals"][key] = sum(r["month_vals"].get(key, 0) for r in app_rows)
    for dcol in date_cols:
        gt["daily"][dcol] = sum(r["daily"].get(dcol, 0) for r in app_rows)
    app_rows.append(gt)

    if len(months) >= 2:
        cur = f"{calendar.month_abbr[months[-1][1]]}'{str(months[-1][0])[2:]}"
        prev = f"{calendar.month_abbr[months[-2][1]]}'{str(months[-2][0])[2:]}"
    else:
        cur = prev = month_cols[-1] if month_cols else ""
    for row in app_rows:
        c, p = row["month_vals"].get(cur, 0), row["month_vals"].get(prev, 0)
        row["growth"] = f"{round(safe_div(c - p, p) * 100, 1)}%" if p else "0%"

    err_rows = drop_zero_recent_rows(err_rows, date_cols, key="vals")
    app_rows = drop_zero_recent_rows(app_rows, month_cols[-3:], protect_keys=lambda r: r.get("server") == "Grand Total")
    return dict(
        in_error=dict(date_cols=date_cols, rows=err_rows, as_of=max_date.strftime("%d-%b-%Y")),
        app_dashboard=dict(month_cols=month_cols, growth_col=f"{cur} vs {prev}", date_cols=date_cols,
                            rows=app_rows, as_of=max_date.strftime("%d-%b-%Y")),
    )


DAY_CAP = 10  # IN_Hourly keeps this many trailing calendar days (2026-12-02: 8 -> 10, per user; older days go to Dashboard_History_Backup.xlsx)


def build_in_hourly(in_hourly):
    """IN_Hourly - Date x Hour summary from IN_REPORT_Hourly.csv.
    Rows: Hour (date2, 00:00-23:00). Columns: up to the last 30 distinct
    dates present in the file (Date1). Values: sum(count) for that
    Date+Hour. Ships as granular (hour, date, result, subs_charge) records
    rather than a single pre-summed table, so the dashboard's Result and
    Subs Charge checkbox filters can re-aggregate (and recompute the
    growth-vs-prior-7-days column) client-side without a re-run of this
    script."""
    if in_hourly.empty:
        return dict(date_cols=[], results=[], charges=[], records=[], as_of="")

    max_date = in_hourly["Date1"].max()
    all_dates = sorted(in_hourly["Date1"].dt.normalize().unique())
    dates = all_dates[-DAY_CAP:] if len(all_dates) > DAY_CAP else all_dates
    date_set = set(dates)
    date_label = {d: ddmy(d) for d in dates}

    df = in_hourly[in_hourly["Date1"].dt.normalize().isin(date_set)].copy()
    df["_date_norm"] = df["Date1"].dt.normalize()
    grp = df.groupby(["date2", "_date_norm", "result", "subs_charge"])["count"].sum().reset_index()

    # compact array form [hour, date, result, charge, count] (2026-12-02, file-size cut);
    # the dashboard turns each back into an object when it renders.
    records = [
        [int(r["date2"]), date_label[r["_date_norm"]],
         str(r["result"]), int(r["subs_charge"]), int(r["count"])]
        for _, r in grp.iterrows()
    ]
    results = sorted(df["result"].astype(str).unique().tolist())
    charges = sorted(int(x) for x in df["subs_charge"].unique().tolist())
    date_cols = [date_label[d] for d in dates]

    return dict(date_cols=date_cols, results=results, charges=charges, records=records,
                as_of=max_date.strftime("%d-%b-%Y") if pd.notna(max_date) else "")


def build_payment_method(hist_crbt):
    """Payment Method Dashboard. Two blocks (2026-11-17, user request: "add rows
    for revenue where use sum(Rev). add those existing available rows"):
    Values=Count (sum(count), the original rows) followed by Values=Revenue
    (sum(Rev), the same rows: one per payment mode + REFILL %age)."""
    df = hist_crbt[hist_crbt["operation"].isin(["SN", "SR", "YR", "PN", "GR", "RR"])]
    df = df[df["PAYMENT_MODE"].notna() & (df["PAYMENT_MODE"] != "") & (df["PAYMENT_MODE"] != "nan")]
    max_date = df["Transaction_Date"].max()
    months = cap_months(sorted(set(zip(df["Transaction_Date"].dt.year, df["Transaction_Date"].dt.month))))
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]
    daily_dates = recent_window_dates(df["Transaction_Date"], RECENT_MONTHS_DAILY, max_date)
    date_cols = [ddmy(d) for d in daily_dates]
    modes = sorted(df["PAYMENT_MODE"].unique())

    # actual data-days present per month (not the calendar length) - so the
    # current in-progress month's "monthly average" isn't understated by
    # dividing a partial total by the full days-in-month, matching the same
    # convention used by Monthly Summary / Price Point / Interface Dashboard.
    actual_days_per_month = {
        k: v for k, v in df.groupby(
            [df["Transaction_Date"].dt.year, df["Transaction_Date"].dt.month]
        )["Transaction_Date"].apply(lambda s: s.dt.normalize().nunique()).items()
    }

    if len(months) >= 2:
        cur = f"{calendar.month_abbr[months[-1][1]]}'{str(months[-1][0])[2:]}"
        prev = f"{calendar.month_abbr[months[-2][1]]}'{str(months[-2][0])[2:]}"
    else:
        cur = prev = month_cols[-1] if month_cols else ""

    # REFILL %age: REFILL / (Airtime + REFILL). "Airtime" combines both casings
    # that appear in the raw PAYMENT_MODE data ("Airtime" and "AIRTIME" - confirmed
    # with the user this is one payment mode). Computed from the raw totals, not
    # the rounded per-mode rows, so the ratio is exact.
    AIRTIME_MODES = ("Airtime", "AIRTIME")

    def build_block(value_col, kind):
        grp = df.groupby(["PAYMENT_MODE", df["Transaction_Date"].dt.year, df["Transaction_Date"].dt.month])[value_col].sum()
        daily_grp = df.groupby(["PAYMENT_MODE", df["Transaction_Date"].dt.normalize()])[value_col].sum()
        rows = []
        for mode in modes:
            row = dict(payment_mode=mode, values=kind, month_vals={}, daily={})
            for (y, m) in months:
                key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
                dim = actual_days_per_month.get((y, m)) or days_in_month(y, m)
                row["month_vals"][key] = round(safe_div(grp.get((mode, y, m), 0), dim), 2)
            for d in daily_dates:
                v = daily_grp.get((mode, d), 0)
                row["daily"][ddmy(d)] = int(v) if kind == "Count" else round(float(v), 2)
            rows.append(row)
        for row in rows:
            c, p = row["month_vals"].get(cur, 0), row["month_vals"].get(prev, 0)
            row["growth"] = f"{round(safe_div(c - p, p) * 100, 1)}%" if p else "0%"
        rows = drop_zero_recent_rows(rows, month_cols[-3:])

        refill_pct_row = dict(payment_mode="REFILL %age", values=kind, month_vals={}, daily={}, bold=True, growth="-")
        for (y, m) in months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            refill_total = grp.get(("REFILL", y, m), 0)
            denom = sum(grp.get((am, y, m), 0) for am in AIRTIME_MODES) + refill_total
            refill_pct_row["month_vals"][key] = f"{round(safe_div(refill_total, denom) * 100, 1)}%" if denom else "-"
        for d in daily_dates:
            refill_total = daily_grp.get(("REFILL", d), 0)
            denom = sum(daily_grp.get((am, d), 0) for am in AIRTIME_MODES) + refill_total
            refill_pct_row["daily"][ddmy(d)] = f"{round(safe_div(refill_total, denom) * 100, 1)}%" if denom else "-"
        rows.append(refill_pct_row)
        return rows

    rows = build_block("count", "Count") + build_block("Rev", "Revenue")

    return dict(month_cols=month_cols, growth_col=f"{cur} vs {prev}", date_cols=date_cols, rows=rows,
                as_of=max_date.strftime("%d-%b-%Y") if pd.notna(max_date) else "")


def build_price_point(hist_crbt):
    df = hist_crbt[hist_crbt["service_id"].isin([17065, 14])].copy()
    df["Group"] = None
    df.loc[df["operation"].isin(OPS["new_activation"]), "Group"] = "Activation"
    df.loc[df["operation"].isin(OPS["renewals_all"]), "Group"] = "Renewals"
    df = df.dropna(subset=["Group"])
    max_date = df["Transaction_Date"].max()

    months = cap_months(sorted(set(zip(df["Transaction_Date"].dt.year, df["Transaction_Date"].dt.month))))
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]
    daily_dates = recent_window_dates(df["Transaction_Date"], RECENT_MONTHS_DAILY, max_date)
    date_cols = [ddmy(d) for d in daily_dates]

    # actual data-days present per month, so an in-progress month isn't averaged
    # down by dividing by the full calendar month length
    actual_days_per_month = {
        k: v for k, v in df.groupby(
            [df["Transaction_Date"].dt.year, df["Transaction_Date"].dt.month]
        )["Transaction_Date"].apply(lambda s: s.dt.normalize().nunique()).items()
    }

    price_points = sorted(df["charging_amount"].unique())
    month_grp = df.groupby(["Group", "charging_amount", df["Transaction_Date"].dt.year, df["Transaction_Date"].dt.month])["count"].sum()
    daily_grp = df.groupby(["Group", "charging_amount", df["Transaction_Date"].dt.normalize()])["count"].sum()

    rows = []
    for group in ["Activation", "Renewals"]:
        for pp in price_points:
            row = dict(group=group, price_point=int(pp), month_vals={}, daily={})
            has_data = False
            for (y, m) in months:
                key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
                total = month_grp.get((group, pp, y, m), 0)
                dim = actual_days_per_month.get((y, m)) or days_in_month(y, m)
                avg = safe_div(total, dim)
                row["month_vals"][key] = round(avg, 1)
                if total:
                    has_data = True
            for d in daily_dates:
                v = int(daily_grp.get((group, pp, d), 0))
                row["daily"][ddmy(d)] = v
                if v:
                    has_data = True
            rows.append(row)

    if len(months) >= 2:
        cur = f"{calendar.month_abbr[months[-1][1]]}'{str(months[-1][0])[2:]}"
        prev = f"{calendar.month_abbr[months[-2][1]]}'{str(months[-2][0])[2:]}"
    else:
        cur = prev = month_cols[-1] if month_cols else ""
    for row in rows:
        c, p = row["month_vals"].get(cur, 0), row["month_vals"].get(prev, 0)
        row["growth"] = f"{round(safe_div(c - p, p) * 100, 1)}%" if p else "0%"

    rows = drop_zero_recent_rows(rows, month_cols[-3:])

    # Per-Interface (bearer_id) breakdown for the Interface filter (2026-12-02): the dashboard
    # re-aggregates these client-side when one or more interfaces are ticked. Compact form:
    # iface = dict(names=[interfaces by volume], dim=[days per month, aligned to month_cols],
    #   data=[[group_idx(0=Activation,1=Renewals), price_point, iface_idx, [month TOTALS aligned to
    #   month_cols], [daily counts aligned to date_cols]], ...]) - only combos with any non-zero value.
    ifc = df["bearer_id"].astype(str).str.strip()
    ifc = ifc.where(~ifc.str.lower().isin(["", "nan", "none"]), "(Blank)")
    df = df.assign(_iface=ifc)
    iface_names = df.groupby("_iface")["count"].sum().sort_values(ascending=False).index.tolist()
    iface_idx = {n: i for i, n in enumerate(iface_names)}
    month_idx = {ym: i for i, ym in enumerate(months)}
    date_idx = {d: i for i, d in enumerate(daily_dates)}
    grp_idx = {"Activation": 0, "Renewals": 1}
    acc = {}
    m_if = df.groupby(["Group", "charging_amount", "_iface", df["Transaction_Date"].dt.year, df["Transaction_Date"].dt.month])["count"].sum()
    for (g, pp, itf, y, m), v in m_if.items():
        i = month_idx.get((y, m))
        if i is None or not v:
            continue
        ent = acc.setdefault((g, int(pp), itf), ([0] * len(months), [0] * len(daily_dates)))
        ent[0][i] += int(v)
    d_if = df[df["Transaction_Date"].dt.normalize().isin(date_idx)].groupby(
        ["Group", "charging_amount", "_iface", df["Transaction_Date"].dt.normalize()])["count"].sum()
    for (g, pp, itf, dd), v in d_if.items():
        if not v:
            continue
        ent = acc.setdefault((g, int(pp), itf), ([0] * len(months), [0] * len(daily_dates)))
        ent[1][date_idx[dd]] += int(v)
    iface_data = [[grp_idx[g], pp, iface_idx[itf], mv, dv] for (g, pp, itf), (mv, dv) in sorted(acc.items(), key=lambda kv: (grp_idx[kv[0][0]], kv[0][1], iface_idx[kv[0][2]]))]
    iface = dict(names=iface_names,
                 dim=[int(actual_days_per_month.get((y, m)) or days_in_month(y, m)) for (y, m) in months],
                 data=iface_data)
    return dict(month_cols=month_cols, growth_col=f"{cur} vs {prev}", date_cols=date_cols, rows=rows, iface=iface,
                as_of=max_date.strftime("%d-%b-%Y") if pd.notna(max_date) else "")


# Columns Song_Download.csv is read for. "Content Name" and the 3 breakdown
# dimensions are blank-normalized to "(Blank)" below rather than dropped, so
# a record missing e.g. Singer still shows up (labeled "(Blank)") rather than
# silently disappearing from the ranking.
SONG_DOWNLOAD_BLANK_COLS = ["Content Name", "Singer", "Content Sub Genre", "Content Partner"]
# Vcode isn't put through the "(Blank)" masking above (it's only stripped),
# so its own blank/NaN-as-string forms are listed here for the Top-20
# blank-exclusion filter in build_song_download.
SONG_DOWNLOAD_BLANK_VALUES = ["", "nan", "None"]
# Corrected 2026-09-10: the user's original ask (30-day window, sum(Total
# Transactions) as an overall Count, four independent top-20-per-dimension
# breakdowns, a servicename filter) was explicitly replaced by this one -
# "ignore previous command for song dashboard, use below one instead."
# On 2026-09-10 (later the same day) the user confirmed the Request Type
# filter + sum(Total Transactions) parts were correctly carried forward, but
# flagged that the last-30-days window from the original ask had been
# dropped and asked for it to be applied - so it's back, layered on top of
# the four-independent-Top-20-panels design (the 30-day window is applied
# BEFORE ranking/truncating to Top 20, not as a separate view).
SONG_DOWNLOAD_REQUEST_TYPES = ["Lyrics Content Change", "Song Change"]
SONG_DOWNLOAD_WINDOW_DAYS = 30
# Added 2026-09-10 (same day again): a 5th panel, labelled "BUNDLE" in the UI,
# ranking Content Name by sum(Total Transactions) restricted to Type="Album"
# (on top of the same Request Type + last-30-days filters as the other 4
# panels) - plus a Service Name filter across the whole dashboard, reusing
# the same build_service_views/buildServiceFilter machinery every other
# dashboard uses (this had been dropped from Song Download since v2's "full
# replacement" and is now back, per explicit user request).
SONG_DOWNLOAD_BUNDLE_TYPE = "Album"


def load_song_download(folder):
    """Song_Download.csv - merged Callertunez + Lyrics RBT download report
    (see Data_Merge_notes.md). The file also carries columns the dashboard
    doesn't need (Circle, Interface, Price, CP User, Tone Code, Total
    Revenue, ...) and can be large, so only the columns actually used are
    read. Returns None if the file isn't present in the data folder - the
    dashboard then reports "no data" instead of failing the whole run."""
    path = os.path.join(folder, "Song_Download.csv")
    if not os.path.exists(path):
        return None
    usecols = ["Report Date", "servicename", "Total Transactions", "Request Type",
               "Vcode", "Content Name", "Singer", "Content Sub Genre", "Content Partner", "Type",
               "Interface"]
    df = pd.read_csv(path, usecols=usecols, encoding="utf-8-sig", low_memory=False)
    df.columns = [c.strip().lstrip("﻿") for c in df.columns]
    require_columns(df, usecols, "Song_Download.csv")
    df["Report Date"] = parse_dates(df["Report Date"])
    df = df.dropna(subset=["Report Date"])
    df["Total Transactions"] = to_num(df["Total Transactions"])
    df["servicename"] = df["servicename"].astype(str).str.strip()
    df["Request Type"] = df["Request Type"].astype(str).str.strip()
    df["Vcode"] = df["Vcode"].astype(str).str.strip()
    df["Type"] = df["Type"].astype(str).str.strip()
    for col in SONG_DOWNLOAD_BLANK_COLS:
        vals = df[col].astype(str).str.strip()
        df[col] = vals.mask(vals.isin(["", "nan", "None"]), "(Blank)")
    # Interface (added 2026-10-19 for the "Last 30 days Trend" table): trimmed,
    # blanks -> "(Blank)", and spelling variants that differ only by case
    # (e.g. "SYSTEM" / "System") merged onto the most frequent spelling.
    itf = df["Interface"].astype(str).str.strip()
    itf = itf.mask(itf.isin(["", "nan", "None"]), "(Blank)")
    canon = {}
    for name, _n in itf.value_counts().items():
        canon.setdefault(name.lower(), name)
    df["Interface"] = itf.str.lower().map(canon)
    return df


SONG_DOWNLOAD_TOPN = 20


def _song_download_empty_sections():
    return [
        dict(key="vcode_content", title="VCODE | Content Name", rows=[]),
        dict(key="singer", title="Singer", rows=[]),
        dict(key="content_sub_genre", title="Content Sub Genre", rows=[]),
        dict(key="content_partner", title="Content Partner", rows=[]),
        dict(key="bundle", title="Content Name", rows=[]),
    ]


def build_song_download(df):
    """FIVE INDEPENDENT Top-20 breakdowns (each its own
    sum(Total Transactions), ranked and truncated separately) - VCODE |
    Content Name (Vcode + Content Name combined into one label), Singer,
    Content Sub Genre, Content Partner, and BUNDLE (Content Name, restricted
    further to Type="Album") - restricted to rows whose Request Type is
    "Lyrics Content Change" or "Song Change" AND whose Report Date falls in
    the last 30 days (inclusive, anchored to the max date present in the
    file - not wall-clock "today", same convention as the rest of the
    codebase's "recent" windows). The BUNDLE panel additionally requires
    Type="Album" on top of those same two filters.

    Corrected a second time on 2026-09-10: the first correction combined
    all of these into one Top-10-records-per-Vcode card; the user then
    asked for four separate per-dimension card sections instead, each its
    own Top 20 (not tied to a single Vcode's specific Singer/Sub Genre/
    Partner combination). The last-30-days window was re-added later the
    same day per the user's follow-up confirmation request, and the BUNDLE
    (Type=Album) panel plus the Service Name filter were added after that,
    same day.

    Also on 2026-09-10 (yet later the same day): a row whose ranking column
    is blank no longer occupies a Top-20 slot in any panel - it's dropped
    before grouping/ranking instead of showing up as a "(Blank)" row. For
    VCODE | Content Name this means a row is dropped if EITHER Vcode or
    Content Name is blank, since the panel's label combines both."""
    if df is None or df.empty:
        return dict(as_of="", sections=_song_download_empty_sections())

    max_date = df["Report Date"].max()
    as_of = max_date.strftime("%d-%b-%Y") if pd.notna(max_date) else ""

    if pd.isna(max_date):
        return dict(as_of=as_of, sections=_song_download_empty_sections())
    window_start = max_date - pd.Timedelta(days=SONG_DOWNLOAD_WINDOW_DAYS - 1)
    windowed = df[df["Report Date"] >= window_start]

    sub = windowed[windowed["Request Type"].isin(SONG_DOWNLOAD_REQUEST_TYPES)]
    if sub.empty:
        return dict(as_of=as_of, sections=_song_download_empty_sections())

    # 2026-09-10 (later same day again): blank ranking-column values must not
    # occupy a Top-20 slot in any panel (previously a blank was masked to the
    # literal label "(Blank)" and could still rank/show as its own row). Now
    # rows whose ranking column is blank are dropped BEFORE grouping/ranking,
    # for every panel - so a Top 20 only ever shows real, non-blank values.
    # VCODE | Content Name combines two columns into one label, so a row is
    # excluded if EITHER Vcode or Content Name is blank.
    vcode_ok = (~sub["Vcode"].isin(SONG_DOWNLOAD_BLANK_VALUES)) & (sub["Content Name"] != "(Blank)")
    vcode_grp = (sub[vcode_ok].groupby(["Vcode", "Content Name"])["Total Transactions"].sum()
                    .sort_values(ascending=False).head(SONG_DOWNLOAD_TOPN))
    vcode_rows = [dict(label=f"{vcode} | {content_name}", count=int(count))
                  for (vcode, content_name), count in vcode_grp.items()]

    def dim_top20(col):
        filtered = sub[sub[col] != "(Blank)"]
        grp = filtered.groupby(col)["Total Transactions"].sum().sort_values(ascending=False).head(SONG_DOWNLOAD_TOPN)
        return [dict(label=str(label), count=int(count)) for label, count in grp.items()]

    bundle_sub = sub[(sub["Type"] == SONG_DOWNLOAD_BUNDLE_TYPE) & (sub["Content Name"] != "(Blank)")]
    bundle_grp = (bundle_sub.groupby("Content Name")["Total Transactions"].sum()
                  .sort_values(ascending=False).head(SONG_DOWNLOAD_TOPN))
    bundle_rows = [dict(label=str(label), count=int(count)) for label, count in bundle_grp.items()]

    sections = [
        dict(key="vcode_content", title="VCODE | Content Name", rows=vcode_rows),
        dict(key="singer", title="Singer", rows=dim_top20("Singer")),
        dict(key="content_sub_genre", title="Content Sub Genre", rows=dim_top20("Content Sub Genre")),
        dict(key="content_partner", title="Content Partner", rows=dim_top20("Content Partner")),
        dict(key="bundle", title="Content Name", rows=bundle_rows),
    ]
    return dict(as_of=as_of, sections=sections, trend=_song_download_trend(sub, window_start, max_date))


def _song_download_trend(sub, window_start, max_date):
    """"Last 30 days Trend" table (added 2026-10-19): Content Sub Genre rows x
    one column per day of the 30-day window, sum(Total Transactions), with an
    Interface filter on the client ("All" plus each interface present). Uses
    the same rows as the Top-20 panels (30-day window + Request Type filter,
    already applied to `sub`); a blank Content Sub Genre is excluded, same as
    the panel. Every calendar day in the window is a column (0 when no data)."""
    days = pd.date_range(window_start.normalize(), max_date.normalize(), freq="D")
    base = sub[sub["Content Sub Genre"] != "(Blank)"]
    if base.empty:
        return None
    base = base.assign(_d=base["Report Date"].dt.normalize())

    def rows_for(frame):
        piv = (frame.groupby(["Content Sub Genre", "_d"])["Total Transactions"].sum()
                    .unstack("_d").reindex(columns=days).fillna(0))
        piv["_t"] = piv.sum(axis=1)
        piv = piv.sort_values("_t", ascending=False)
        return [dict(label=str(idx), total=int(r["_t"]), vals=[int(round(r[d])) for d in days])
                for idx, r in piv.iterrows() if r["_t"] != 0]

    interfaces = (base.groupby("Interface")["Total Transactions"].sum()
                      .sort_values(ascending=False))
    data = {"All": rows_for(base)}
    for itf in interfaces.index:
        data[str(itf)] = rows_for(base[base["Interface"] == itf])
    return dict(dates=[d.strftime("%Y-%m-%d") for d in days],
                date_labels=[d.strftime("%d-%b") for d in days],
                interfaces=["All"] + [str(i) for i in interfaces.index if data.get(str(i))],
                data=data)


# ---------------------------------------------------------------------------
# Main driver
# ---------------------------------------------------------------------------

def days_elapsed_in_month(df, date_col, y, m):
    """Actual number of distinct data-days present for (y, m) in df[date_col]."""
    sub = df[(df[date_col].dt.year == y) & (df[date_col].dt.month == m)]
    return sub[date_col].dt.normalize().nunique()


def project_current(total_actual, days_elapsed, dim):
    if days_elapsed <= 0:
        return total_actual
    return safe_div(total_actual, days_elapsed) * dim


def build_interface_dashboard(hist):
    """Interface Dashboard - service_id=17065 (TONE DWNLDS), Operation=SN,SR,PN
    (New Activation) only. Same Monthly-Average style as Monthly Summary
    (daily average per month, using ACTUAL data-days present, not calendar
    days - so the current in-progress month isn't understated).
    Laid out as two blocks: a Total + per-interface Count block (sorted
    descending), followed by a Total + per-interface Revenue block (sorted
    descending). Interfaces with zero activity in the recent 3 months are
    hidden from both blocks.

    Added 2026-09-15, user request: an additional Excel-style "Type" column
    filter splitting every row into "Zero Fallback" (charging_amount == 0)
    vs "Paid Download" (charging_amount > 0), same pattern as Monthly
    Summary's Base Type/Values/Op Type checkbox filters. service_id,
    operation, and the count/Rev computation are unchanged - each type
    bucket runs through the exact same Total+per-interface logic as before,
    just on a charging_amount-filtered subset, so every row now also carries
    a `type` field the UI can filter on.
    """
    df = hist[(hist["service_id"].isin([17065, 14])) & (hist["operation"].isin(OPS["new_activation"]))].copy()
    if df.empty:
        return dict(month_cols=[], growth_col="", daily_cols=[], rows=[], as_of="")

    max_date = df["Transaction_Date"].max()
    all_months = sorted(set(zip(df["Transaction_Date"].dt.year, df["Transaction_Date"].dt.month)))
    months = cap_months(all_months)
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]

    daily_dates = recent_window_dates(df["Transaction_Date"], RECENT_MONTHS_DAILY, max_date)
    date_cols = [ddmy(d) for d in daily_dates]

    # Older date-wise history (added 2026-10-17, user request: "keep the
    # records of all the date wise but only show latest 3 months date wise
    # data and when i select any previous month, it should show date wise
    # data of those month as well"). `daily`/`daily_cols` stay the rolling
    # recent-RECENT_MONTHS_DAILY window (always shown); every older date that
    # falls inside the month_cols window is kept in `daily_hist` /
    # `daily_cols_hist` (+ the month each date belongs to in
    # `daily_months_hist`) so the UI can reveal a previous month's dates when
    # that month is ticked in the Months filter.
    _recent_set = set(daily_dates)
    _win_start = pd.Timestamp(year=months[0][0], month=months[0][1], day=1)
    hist_dates = [d for d in sorted(df["Transaction_Date"].dt.normalize().unique())
                  if d not in _recent_set and pd.Timestamp(d) >= _win_start]
    hist_cols = [ddmy(d) for d in hist_dates]
    hist_months = [f"{calendar.month_abbr[pd.Timestamp(d).month]}'{str(pd.Timestamp(d).year)[2:]}" for d in hist_dates]

    # actual data-days present per month (for the daily-average divisor) -
    # computed once from the FULL (both-type) df, and reused for both charge
    # type buckets below, so the current/partial month's divisor reflects
    # overall reporting completeness rather than each bucket's own
    # (potentially sparser) day coverage - avoids the two type rows for the
    # same interface/month using different, hard-to-explain divisors.
    actual_days_per_month = {
        k: v for k, v in df.groupby(
            [df["Transaction_Date"].dt.year, df["Transaction_Date"].dt.month]
        )["Transaction_Date"].apply(lambda s: s.dt.normalize().nunique()).items()
    }

    # recent-3-calendar-months window, used only to decide which interfaces to show
    recent3_months = all_months[-3:] if len(all_months) > 3 else all_months

    if len(months) >= 2:
        cur_y, cur_m = months[-1]
        prev_y, prev_m = months[-2]
        cur_label = f"{calendar.month_abbr[cur_m]}'{str(cur_y)[2:]}"
        prev_label = f"{calendar.month_abbr[prev_m]}'{str(prev_y)[2:]}"
    else:
        cur_label = prev_label = month_cols[-1] if month_cols else ""
    growth_col_name = f"{cur_label} vs {prev_label}"

    df["_charge_type"] = np.where(df["charging_amount"] > 0, "Paid Download", "Zero Fallback")

    def make_row(bearer, kind, type_label, month_grp, daily_grp, round_digits):
        row = dict(bearer_id=bearer, values=kind, type=type_label, month_vals={}, daily={})
        for (y, m) in months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            dim = actual_days_per_month.get((y, m)) or days_in_month(y, m)
            total = month_grp.get((bearer, y, m), 0) if bearer is not None else month_grp.get((y, m), 0)
            row["month_vals"][key] = round(safe_div(total, dim), round_digits)
        for d in daily_dates:
            v = daily_grp.get((bearer, d), 0) if bearer is not None else daily_grp.get(d, 0)
            row["daily"][ddmy(d)] = int(v) if kind == "Count" else round(float(v), 2)
        row["daily_hist"] = {}
        for d in hist_dates:
            v = daily_grp.get((bearer, d), 0) if bearer is not None else daily_grp.get(d, 0)
            row["daily_hist"][ddmy(d)] = int(v) if kind == "Count" else round(float(v), 2)
        c = row["month_vals"].get(cur_label, 0)
        p = row["month_vals"].get(prev_label, 0)
        row["growth"] = f"{round(safe_div(c - p, p) * 100, 1)}%" if p else ("0%" if c == 0 else "100%")
        return row

    def pct_str(n, d):
        """n/d as a percentage string (e.g. "42.3%"), or "-" when d is 0.
        Shared by the AutoRenew_N/AutoRenew_Y rows below and by the Free
        Fallback/Paid Download %age rows further down (make_pct_row)."""
        return f"{round(safe_div(n, d) * 100, 1)}%" if d else "-"

    def build_blocks_for_type(sub_df, type_label):
        """Runs the exact same Total+per-interface Count/Revenue logic as
        before, on a charging_amount-filtered subset, tagging every row
        with `type=type_label`. Also computes two derived "AutoRenew_N"/
        "AutoRenew_Y" percentage rows (added 2026-09-15, follow-up 5) - each
        = sum(count where auto_renew=N/Y) in this SAME sub_df, as a % of
        this same bucket's own Total Count - so whichever Total Count row
        ends up displayed (combined, or one narrowed charge-type bucket),
        the AutoRenew percentages directly above it describe that exact
        same subset, not some other bucket's totals."""
        bearers = sorted(sub_df["bearer_id"].dropna().unique())

        month_cnt_grp = sub_df.groupby(["bearer_id", sub_df["Transaction_Date"].dt.year, sub_df["Transaction_Date"].dt.month])["count"].sum()
        month_rev_grp = sub_df.groupby(["bearer_id", sub_df["Transaction_Date"].dt.year, sub_df["Transaction_Date"].dt.month])["Rev"].sum()
        daily_cnt_grp = sub_df.groupby(["bearer_id", sub_df["Transaction_Date"].dt.normalize()])["count"].sum()
        daily_rev_grp = sub_df.groupby(["bearer_id", sub_df["Transaction_Date"].dt.normalize()])["Rev"].sum()

        total_month_cnt = sub_df.groupby([sub_df["Transaction_Date"].dt.year, sub_df["Transaction_Date"].dt.month])["count"].sum()
        total_month_rev = sub_df.groupby([sub_df["Transaction_Date"].dt.year, sub_df["Transaction_Date"].dt.month])["Rev"].sum()
        total_daily_cnt = sub_df.groupby(sub_df["Transaction_Date"].dt.normalize())["count"].sum()
        total_daily_rev = sub_df.groupby(sub_df["Transaction_Date"].dt.normalize())["Rev"].sum()

        cnt_entries = []
        for bearer in bearers:
            recent3_total = sum(month_cnt_grp.get((bearer, y, m), 0) for (y, m) in recent3_months)
            if recent3_total == 0:
                continue
            cnt_entries.append((recent3_total, make_row(bearer, "Count", type_label, month_cnt_grp, daily_cnt_grp, 2)))
        cnt_entries.sort(key=lambda r: -r[0])
        total_count_row = make_row(None, "Count", type_label, total_month_cnt, total_daily_cnt, 2)
        total_count_row["bearer_id"] = "Total Count"
        total_count_row["bold"] = True
        count_block = [total_count_row] + [r for _, r in cnt_entries]

        autorenew_rows = []
        for ar_val, ar_label in (("N", "AutoRenew_N"), ("Y", "AutoRenew_Y")):
            ar_df = sub_df[sub_df["auto_renew"] == ar_val]
            ar_month_cnt = ar_df.groupby([ar_df["Transaction_Date"].dt.year, ar_df["Transaction_Date"].dt.month])["count"].sum()
            ar_daily_cnt = ar_df.groupby(ar_df["Transaction_Date"].dt.normalize())["count"].sum()
            ar_total_row = make_row(None, "Count", type_label, ar_month_cnt, ar_daily_cnt, 2)
            ar_pct_row = dict(bearer_id=ar_label, values="% age", type=type_label, bold=True, growth="-")
            ar_pct_row["month_vals"] = {k: pct_str(ar_total_row["month_vals"].get(k, 0), total_count_row["month_vals"].get(k, 0)) for k in total_count_row["month_vals"]}
            ar_pct_row["daily"] = {k: pct_str(ar_total_row["daily"].get(k, 0), total_count_row["daily"].get(k, 0)) for k in total_count_row["daily"]}
            ar_pct_row["daily_hist"] = {k: pct_str(ar_total_row["daily_hist"].get(k, 0), total_count_row["daily_hist"].get(k, 0)) for k in total_count_row["daily_hist"]}
            autorenew_rows.append(ar_pct_row)

        rev_entries = []
        for bearer in bearers:
            recent3_total = sum(month_rev_grp.get((bearer, y, m), 0) for (y, m) in recent3_months)
            if recent3_total == 0:
                continue
            rev_entries.append((recent3_total, make_row(bearer, "Revenue", type_label, month_rev_grp, daily_rev_grp, 2)))
        rev_entries.sort(key=lambda r: -r[0])
        total_rev_row = make_row(None, "Revenue", type_label, total_month_rev, total_daily_rev, 2)
        total_rev_row["bearer_id"] = "Total Revenue"
        total_rev_row["bold"] = True
        rev_block = [total_rev_row] + [r for _, r in rev_entries]
        # ARPU rows (added 2026-10-22, user request: "add ARPU stats Interface
        # wise ... Revenue/Count ... absolute with one decimal"): Total ARPU +
        # one row per interface, in the same order as the Revenue block.
        # ARPU = Revenue / Count over the same period (month total, or the day),
        # taken from the raw sums - not from the rounded daily averages.
        def arpu_of(rev_g, cnt_g, bearer, key):
            r = rev_g.get((bearer, key), 0) if bearer is not None else rev_g.get(key, 0)
            c = cnt_g.get((bearer, key), 0) if bearer is not None else cnt_g.get(key, 0)
            return round(safe_div(float(r), float(c)), 1) if c else 0

        def make_arpu_row(bearer, label):
            row = dict(bearer_id=label, values="ARPU", type=type_label, month_vals={}, daily={})
            for (y, m) in months:
                key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
                r = month_rev_grp.get((bearer, y, m), 0) if bearer is not None else total_month_rev.get((y, m), 0)
                c = month_cnt_grp.get((bearer, y, m), 0) if bearer is not None else total_month_cnt.get((y, m), 0)
                row["month_vals"][key] = round(safe_div(float(r), float(c)), 1) if c else 0
            for d in daily_dates:
                row["daily"][ddmy(d)] = arpu_of(daily_rev_grp if bearer is not None else total_daily_rev,
                                                daily_cnt_grp if bearer is not None else total_daily_cnt, bearer, d)
            row["daily_hist"] = {ddmy(d): arpu_of(daily_rev_grp if bearer is not None else total_daily_rev,
                                                  daily_cnt_grp if bearer is not None else total_daily_cnt, bearer, d)
                                 for d in hist_dates}
            c_ = row["month_vals"].get(cur_label, 0)
            p_ = row["month_vals"].get(prev_label, 0)
            row["growth"] = f"{round(safe_div(c_ - p_, p_) * 100, 1)}%" if p_ else ("0%" if c_ == 0 else "100%")
            return row
        total_arpu_row = make_arpu_row(None, "Total ARPU")
        total_arpu_row["bold"] = True
        rev_block = rev_block + [total_arpu_row] + [make_arpu_row(r["bearer_id"], r["bearer_id"]) for _, r in rev_entries]

        return count_block, rev_block, autorenew_rows

    # Combined (both-type) blocks - this is exactly the original, pre-Type-filter
    # computation (type_label=None), used as the display default: with both
    # Zero Fallback and Paid Download selected in the toolbar filter, the user
    # wants to see the same undivided totals the dashboard always showed,
    # not two rows per interface added together. Only narrowing the toolbar
    # filter to a strict subset of types switches the table over to the
    # type-tagged, split rows below.
    combined_count_block, combined_rev_block, combined_autorenew_rows = build_blocks_for_type(df, None)
    zero_count_block, zero_rev_block, zero_autorenew_rows = build_blocks_for_type(df[df["_charge_type"] == "Zero Fallback"], "Zero Fallback")
    paid_count_block, paid_rev_block, paid_autorenew_rows = build_blocks_for_type(df[df["_charge_type"] == "Paid Download"], "Paid Download")

    def make_pct_row(label, num_row, denom_row):
        """Derived summary row = num_row / denom_row * 100, per month/day
        column, formatted as a percentage string (e.g. "42.3%"). The
        frontend's fmt() passes strings through unchanged, so no special
        formatting handling is needed on the JS side. num_row/denom_row are
        each a "Total Count" row (index 0 of a count_block) - num_row from a
        single charge-type bucket, denom_row from the combined (both-type)
        bucket."""
        row = dict(bearer_id=label, values="% age", type=None, bold=True, growth="-")
        row["month_vals"] = {k: pct_str(num_row["month_vals"].get(k, 0), denom_row["month_vals"].get(k, 0)) for k in num_row["month_vals"]}
        row["daily"] = {k: pct_str(num_row["daily"].get(k, 0), denom_row["daily"].get(k, 0)) for k in num_row["daily"]}
        row["daily_hist"] = {k: pct_str(num_row["daily_hist"].get(k, 0), denom_row["daily_hist"].get(k, 0)) for k in num_row["daily_hist"]}
        return row

    # Added 2026-09-15 (same day, follow-up 4): two derived rows - "Free
    # Fallback %age" = Zero Fallback Total Count / combined Total Count, and
    # "Paid Download %age" = Paid Download Total Count / combined Total Count
    # - meant to sit directly above the "Total Count" row. They only make
    # sense once the Type filter has actually been narrowed to a single type
    # (there is nothing to express a percentage-of-total for in the default,
    # combined view), so the frontend only prepends them in that narrowed
    # case; see rowsToShow() in dashboard_template.html. Both rows always
    # appear together regardless of which single type is currently selected,
    # since each needs BOTH types' totals to compute its own ratio.
    pct_rows = [
        make_pct_row("Free Fallback %age", zero_count_block[0], combined_count_block[0]),
        make_pct_row("Paid Download %age", paid_count_block[0], combined_count_block[0]),
    ]

    # Added 2026-09-15 (same day, follow-up 5): "AutoRenew_N"/"AutoRenew_Y"
    # percentage rows (auto_renew=N / auto_renew=Y, each as a % of that same
    # bucket's own Total Count - see build_blocks_for_type above), shown
    # unconditionally directly above the Total Count row, in EVERY view -
    # unlike the Free Fallback/Paid Download %age rows above, these are not
    # gated on the Type filter being narrowed. `autorenew_rows_combined`
    # pairs with `rows_combined` (default view); `autorenew_rows_by_type`
    # (keyed "Zero Fallback"/"Paid Download") pairs with whichever single
    # type is currently selected in the narrowed view.
    autorenew_rows_by_type = {"Zero Fallback": zero_autorenew_rows, "Paid Download": paid_autorenew_rows}

    out_rows = zero_count_block + paid_count_block + zero_rev_block + paid_rev_block
    combined_rows = combined_count_block + combined_rev_block

    return dict(month_cols=month_cols, growth_col=growth_col_name, daily_cols=date_cols,
                daily_cols_hist=hist_cols, daily_months_hist=hist_months,
                rows=out_rows, rows_combined=combined_rows, pct_rows=pct_rows,
                autorenew_rows_combined=combined_autorenew_rows, autorenew_rows_by_type=autorenew_rows_by_type,
                as_of=max_date.strftime("%d-%b-%Y"))


def build_callerfeel_interface(hist_cf):
    """CALLERFEEL Interface Dashboard (added 2026-09-16), from Callerfeel_
    Hist_Data_Report.csv. Mirrors build_interface_dashboard() above (same
    Total + per-interface Count/Revenue blocks, sorted descending, hidden
    when zero in the recent 3 months; same Zero Fallback/Paid Download
    charge-type toolbar filter, with the same Free Fallback %age/Paid
    Download %age derived rows) but scoped to service_id=12 (Callerfeel -
    per the user's own instruction, "for interface, pick the callerfeel
    service_id only"; a defensive filter, since this source file already
    only ever carries service_id=12 rows) and Operation=SN,SR,PN (New
    Activation), matching the existing Interface Dashboard's own scope.

    Deliberately does NOT compute the AutoRenew_N/AutoRenew_Y rows the
    original has: Callerfeel_Hist_Data_Report.csv's auto_renew column is
    currently entirely empty, so per the user's own answer those rows are
    left out altogether here (not just hidden-when-zero, since they'd never
    even reach a real Total Count to divide by) rather than adding dead
    computation for a column with no data yet.
    """
    if hist_cf is None or hist_cf.empty:
        return dict(month_cols=[], growth_col="", daily_cols=[], rows=[], as_of="")

    df = hist_cf[(hist_cf["service_id"] == 12) & (hist_cf["operation"].isin(OPS["new_activation"]))].copy()
    if df.empty:
        return dict(month_cols=[], growth_col="", daily_cols=[], rows=[], as_of="")

    max_date = df["Transaction_Date"].max()
    all_months = sorted(set(zip(df["Transaction_Date"].dt.year, df["Transaction_Date"].dt.month)))
    months = cap_months(all_months)
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]

    daily_dates = recent_window_dates(df["Transaction_Date"], RECENT_MONTHS_DAILY, max_date)
    date_cols = [ddmy(d) for d in daily_dates]

    actual_days_per_month = {
        k: v for k, v in df.groupby(
            [df["Transaction_Date"].dt.year, df["Transaction_Date"].dt.month]
        )["Transaction_Date"].apply(lambda s: s.dt.normalize().nunique()).items()
    }

    recent3_months = all_months[-3:] if len(all_months) > 3 else all_months

    if len(months) >= 2:
        cur_y, cur_m = months[-1]
        prev_y, prev_m = months[-2]
        cur_label = f"{calendar.month_abbr[cur_m]}'{str(cur_y)[2:]}"
        prev_label = f"{calendar.month_abbr[prev_m]}'{str(prev_y)[2:]}"
    else:
        cur_label = prev_label = month_cols[-1] if month_cols else ""
    growth_col_name = f"{cur_label} vs {prev_label}"

    df["_charge_type"] = np.where(df["charging_amount"] > 0, "Paid Download", "Zero Fallback")

    def make_row(bearer, kind, type_label, month_grp, daily_grp, round_digits):
        row = dict(bearer_id=bearer, values=kind, type=type_label, month_vals={}, daily={})
        for (y, m) in months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            dim = actual_days_per_month.get((y, m)) or days_in_month(y, m)
            total = month_grp.get((bearer, y, m), 0) if bearer is not None else month_grp.get((y, m), 0)
            row["month_vals"][key] = round(safe_div(total, dim), round_digits)
        for d in daily_dates:
            v = daily_grp.get((bearer, d), 0) if bearer is not None else daily_grp.get(d, 0)
            row["daily"][ddmy(d)] = int(v) if kind == "Count" else round(float(v), 2)
        c = row["month_vals"].get(cur_label, 0)
        p = row["month_vals"].get(prev_label, 0)
        row["growth"] = f"{round(safe_div(c - p, p) * 100, 1)}%" if p else ("0%" if c == 0 else "100%")
        return row

    def pct_str(n, d):
        return f"{round(safe_div(n, d) * 100, 1)}%" if d else "-"

    def build_blocks_for_type(sub_df, type_label):
        """Same Total+per-interface Count/Revenue logic as
        build_interface_dashboard()'s helper of the same name, minus the
        AutoRenew_N/AutoRenew_Y computation (see docstring above)."""
        bearers = sorted(sub_df["bearer_id"].dropna().unique())

        month_cnt_grp = sub_df.groupby(["bearer_id", sub_df["Transaction_Date"].dt.year, sub_df["Transaction_Date"].dt.month])["count"].sum()
        month_rev_grp = sub_df.groupby(["bearer_id", sub_df["Transaction_Date"].dt.year, sub_df["Transaction_Date"].dt.month])["Rev"].sum()
        daily_cnt_grp = sub_df.groupby(["bearer_id", sub_df["Transaction_Date"].dt.normalize()])["count"].sum()
        daily_rev_grp = sub_df.groupby(["bearer_id", sub_df["Transaction_Date"].dt.normalize()])["Rev"].sum()

        total_month_cnt = sub_df.groupby([sub_df["Transaction_Date"].dt.year, sub_df["Transaction_Date"].dt.month])["count"].sum()
        total_month_rev = sub_df.groupby([sub_df["Transaction_Date"].dt.year, sub_df["Transaction_Date"].dt.month])["Rev"].sum()
        total_daily_cnt = sub_df.groupby(sub_df["Transaction_Date"].dt.normalize())["count"].sum()
        total_daily_rev = sub_df.groupby(sub_df["Transaction_Date"].dt.normalize())["Rev"].sum()

        cnt_entries = []
        for bearer in bearers:
            recent3_total = sum(month_cnt_grp.get((bearer, y, m), 0) for (y, m) in recent3_months)
            if recent3_total == 0:
                continue
            cnt_entries.append((recent3_total, make_row(bearer, "Count", type_label, month_cnt_grp, daily_cnt_grp, 2)))
        cnt_entries.sort(key=lambda r: -r[0])
        total_count_row = make_row(None, "Count", type_label, total_month_cnt, total_daily_cnt, 2)
        total_count_row["bearer_id"] = "Total Count"
        total_count_row["bold"] = True
        count_block = [total_count_row] + [r for _, r in cnt_entries]

        rev_entries = []
        for bearer in bearers:
            recent3_total = sum(month_rev_grp.get((bearer, y, m), 0) for (y, m) in recent3_months)
            if recent3_total == 0:
                continue
            rev_entries.append((recent3_total, make_row(bearer, "Revenue", type_label, month_rev_grp, daily_rev_grp, 2)))
        rev_entries.sort(key=lambda r: -r[0])
        total_rev_row = make_row(None, "Revenue", type_label, total_month_rev, total_daily_rev, 2)
        total_rev_row["bearer_id"] = "Total Revenue"
        total_rev_row["bold"] = True
        rev_block = [total_rev_row] + [r for _, r in rev_entries]
        # ARPU rows (added 2026-10-22, user request: "add ARPU stats Interface
        # wise ... Revenue/Count ... absolute with one decimal"): Total ARPU +
        # one row per interface, in the same order as the Revenue block.
        # ARPU = Revenue / Count over the same period (month total, or the day),
        # taken from the raw sums - not from the rounded daily averages.
        def arpu_of(rev_g, cnt_g, bearer, key):
            r = rev_g.get((bearer, key), 0) if bearer is not None else rev_g.get(key, 0)
            c = cnt_g.get((bearer, key), 0) if bearer is not None else cnt_g.get(key, 0)
            return round(safe_div(float(r), float(c)), 1) if c else 0

        def make_arpu_row(bearer, label):
            row = dict(bearer_id=label, values="ARPU", type=type_label, month_vals={}, daily={})
            for (y, m) in months:
                key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
                r = month_rev_grp.get((bearer, y, m), 0) if bearer is not None else total_month_rev.get((y, m), 0)
                c = month_cnt_grp.get((bearer, y, m), 0) if bearer is not None else total_month_cnt.get((y, m), 0)
                row["month_vals"][key] = round(safe_div(float(r), float(c)), 1) if c else 0
            for d in daily_dates:
                row["daily"][ddmy(d)] = arpu_of(daily_rev_grp if bearer is not None else total_daily_rev,
                                                daily_cnt_grp if bearer is not None else total_daily_cnt, bearer, d)
            c_ = row["month_vals"].get(cur_label, 0)
            p_ = row["month_vals"].get(prev_label, 0)
            row["growth"] = f"{round(safe_div(c_ - p_, p_) * 100, 1)}%" if p_ else ("0%" if c_ == 0 else "100%")
            return row
        total_arpu_row = make_arpu_row(None, "Total ARPU")
        total_arpu_row["bold"] = True
        rev_block = rev_block + [total_arpu_row] + [make_arpu_row(r["bearer_id"], r["bearer_id"]) for _, r in rev_entries]

        return count_block, rev_block

    combined_count_block, combined_rev_block = build_blocks_for_type(df, None)
    zero_count_block, zero_rev_block = build_blocks_for_type(df[df["_charge_type"] == "Zero Fallback"], "Zero Fallback")
    paid_count_block, paid_rev_block = build_blocks_for_type(df[df["_charge_type"] == "Paid Download"], "Paid Download")

    def make_pct_row(label, num_row, denom_row):
        row = dict(bearer_id=label, values="% age", type=None, bold=True, growth="-")
        row["month_vals"] = {k: pct_str(num_row["month_vals"].get(k, 0), denom_row["month_vals"].get(k, 0)) for k in num_row["month_vals"]}
        row["daily"] = {k: pct_str(num_row["daily"].get(k, 0), denom_row["daily"].get(k, 0)) for k in num_row["daily"]}
        return row

    pct_rows = [
        make_pct_row("Free Fallback %age", zero_count_block[0], combined_count_block[0]),
        make_pct_row("Paid Download %age", paid_count_block[0], combined_count_block[0]),
    ]

    out_rows = zero_count_block + paid_count_block + zero_rev_block + paid_rev_block
    combined_rows = combined_count_block + combined_rev_block

    return dict(month_cols=month_cols, growth_col=growth_col_name, daily_cols=date_cols,
                rows=out_rows, rows_combined=combined_rows, pct_rows=pct_rows,
                as_of=max_date.strftime("%d-%b-%Y"))


# ---------------------------------------------------------------------------
# DOI Summary dashboard (DOI Total + DOI Interface)
# ---------------------------------------------------------------------------

DOI_TOTAL_METRICS = [
    ("DOI Requests", "count"),
    ("Accept", "count"),
    ("Reject", "count"),
    ("No Reply", "count"),
    ("DOI Accept Rate", "rate"),
    ("Consent Disable Channel Request", "count"),
    ("Subscriptions", "count"),
    ("Renewals", "count"),
]

# DOI Interface keeps only this many trailing DATE columns in the dashboard (2026-12-02, per user request,
# to cut file size); everything older goes to Dashboard_History_Backup.xlsx. Month averages are unaffected.
DOI_DAILY_DAYS = 10

DOI_INTERFACE_METRICS = [
    ("DOI Requests", "count"),
    ("Accept", "count"),
    ("Reject", "count"),
    ("No Reply", "count"),
    ("DOI Accept Rate", "rate"),
    ("Consent Disable Channel Request", "count"),
    ("Subscriptions", "count"),
]


def build_doi_total(doi_wise):
    df = doi_wise.copy()
    if df.empty:
        return dict(month_cols=[], growth_col="", date_cols=[], rows=[], as_of="")

    max_date = df["Request Date"].max()
    months = cap_months(sorted(set(zip(df["Request Date"].dt.year, df["Request Date"].dt.month))))
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]
    daily_dates = recent_window_dates(df["Request Date"], RECENT_MONTHS_DAILY, max_date)
    date_cols = [ddmy(d) for d in daily_dates]

    actual_days_per_month = {
        k: v for k, v in df.groupby(
            [df["Request Date"].dt.year, df["Request Date"].dt.month]
        )["Request Date"].apply(lambda s: s.dt.normalize().nunique()).items()
    }

    metric_cols = [m for m, _ in DOI_TOTAL_METRICS if m in df.columns]
    month_sum = {c: dict(df.groupby([df["Request Date"].dt.year, df["Request Date"].dt.month])[c].sum().items())
                 for c in metric_cols}
    daily_sum = {c: df.groupby(df["Request Date"].dt.normalize())[c].sum() for c in metric_cols}

    if len(months) >= 2:
        cur_y, cur_m = months[-1]
        prev_y, prev_m = months[-2]
        cur = f"{calendar.month_abbr[cur_m]}'{str(cur_y)[2:]}"
        prev = f"{calendar.month_abbr[prev_m]}'{str(prev_y)[2:]}"
    else:
        cur = prev = month_cols[-1] if month_cols else ""

    rows = []
    for metric, kind in DOI_TOTAL_METRICS:
        if metric not in df.columns:
            continue
        row = dict(metric=metric, month_vals={}, daily={})
        for (y, m) in months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            if kind == "rate":
                acc = month_sum.get("Accept", {}).get((y, m), 0)
                req = month_sum.get("DOI Requests", {}).get((y, m), 0)
                row["month_vals"][key] = f"{round(safe_div(acc, req) * 100, 1)}%" if req else "0%"
            else:
                dim = actual_days_per_month.get((y, m)) or days_in_month(y, m)
                total = month_sum[metric].get((y, m), 0)
                row["month_vals"][key] = round(safe_div(total, dim), 2)
        for d in daily_dates:
            v = float(daily_sum[metric].get(d, 0))
            row["daily"][ddmy(d)] = f"{round(v, 1)}%" if kind == "rate" else round(v, 2)
        c_, p_ = row["month_vals"].get(cur, 0), row["month_vals"].get(prev, 0)
        if isinstance(c_, str) or isinstance(p_, str):
            row["growth"] = "-"
        else:
            row["growth"] = f"{round(safe_div(c_ - p_, p_) * 100, 1)}%" if p_ else "0%"
        rows.append(row)

    return dict(month_cols=month_cols, growth_col=f"{cur} vs {prev}", date_cols=date_cols, rows=rows,
                as_of=max_date.strftime("%d-%b-%Y") if pd.notna(max_date) else "")


def build_doi_interface(doi_interface, daily_days=DOI_DAILY_DAYS, full_history=False):
    df = doi_interface.copy()
    if df.empty:
        return dict(month_cols=[], growth_col="", daily_cols=[], rows=[], as_of="")

    max_date = df["Request Date"].max()
    months = cap_months(sorted(set(zip(df["Request Date"].dt.year, df["Request Date"].dt.month))))
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]
    if full_history:
        daily_dates = sorted(df["Request Date"].dt.normalize().unique())
    else:
        daily_dates = recent_window_dates(df["Request Date"], RECENT_MONTHS_DAILY, max_date)
        if daily_days:
            daily_dates = daily_dates[-daily_days:]
    date_cols = [ddmy(d) for d in daily_dates]

    actual_days_per_month = {
        k: v for k, v in df.groupby(
            [df["Request Date"].dt.year, df["Request Date"].dt.month]
        )["Request Date"].apply(lambda s: s.dt.normalize().nunique()).items()
    }

    bdf = df[df["Bearer Id"].notna()].copy()
    metric_cols = [m for m, _ in DOI_INTERFACE_METRICS if m in df.columns]

    total_month = {c: dict(df.groupby([df["Request Date"].dt.year, df["Request Date"].dt.month])[c].sum().items())
                   for c in metric_cols}
    total_daily = {c: df.groupby(df["Request Date"].dt.normalize())[c].sum() for c in metric_cols}
    bearer_month = {c: dict(bdf.groupby(["Bearer Id", bdf["Request Date"].dt.year, bdf["Request Date"].dt.month])[c].sum().items())
                    for c in metric_cols}
    bearer_daily = {c: bdf.groupby(["Bearer Id", bdf["Request Date"].dt.normalize()])[c].sum() for c in metric_cols}

    if len(months) >= 2:
        cur_y, cur_m = months[-1]
        prev_y, prev_m = months[-2]
        cur = f"{calendar.month_abbr[cur_m]}'{str(cur_y)[2:]}"
        prev = f"{calendar.month_abbr[prev_m]}'{str(prev_y)[2:]}"
    else:
        cur = prev = month_cols[-1] if month_cols else ""

    recent3_months = months[-3:] if len(months) > 3 else months
    req_by_bearer = bearer_month.get("DOI Requests", {})
    bearer_recent3 = {}
    for b in sorted(bdf["Bearer Id"].dropna().unique()):
        tot = sum(req_by_bearer.get((b, y, m), 0) for (y, m) in recent3_months)
        if tot > 0:
            bearer_recent3[b] = tot
    bearers_sorted = sorted(bearer_recent3, key=lambda b: -bearer_recent3[b])

    def make_count_row(bearer, label, metric, bold=False):
        row = dict(bearer_id=label, values=metric, month_vals={}, daily={})
        if bold:
            row["bold"] = True
        for (y, m) in months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            dim = actual_days_per_month.get((y, m)) or days_in_month(y, m)
            total = total_month[metric].get((y, m), 0) if bearer is None else bearer_month[metric].get((bearer, y, m), 0)
            row["month_vals"][key] = round(safe_div(total, dim), 2)
        for d in daily_dates:
            v = total_daily[metric].get(d, 0) if bearer is None else bearer_daily[metric].get((bearer, d), 0)
            row["daily"][ddmy(d)] = round(float(v), 2)
        c_, p_ = row["month_vals"].get(cur, 0), row["month_vals"].get(prev, 0)
        row["growth"] = f"{round(safe_div(c_ - p_, p_) * 100, 1)}%" if p_ else ("0%" if c_ == 0 else "100%")
        return row

    def make_rate_row(bearer, label, bold=False):
        row = dict(bearer_id=label, values="DOI Accept Rate", month_vals={}, daily={})
        if bold:
            row["bold"] = True
        for (y, m) in months:
            key = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            if bearer is None:
                acc = total_month.get("Accept", {}).get((y, m), 0)
                req = total_month.get("DOI Requests", {}).get((y, m), 0)
            else:
                acc = bearer_month.get("Accept", {}).get((bearer, y, m), 0)
                req = bearer_month.get("DOI Requests", {}).get((bearer, y, m), 0)
            row["month_vals"][key] = f"{round(safe_div(acc, req) * 100, 1)}%" if req else "0%"
        for d in daily_dates:
            if bearer is None:
                acc = float(total_daily.get("Accept", {}).get(d, 0))
                req = float(total_daily.get("DOI Requests", {}).get(d, 0))
            else:
                acc = float(bearer_daily.get("Accept", {}).get((bearer, d), 0))
                req = float(bearer_daily.get("DOI Requests", {}).get((bearer, d), 0))
            row["daily"][ddmy(d)] = f"{round(safe_div(acc, req) * 100, 1)}%" if req else "0%"
        row["growth"] = "-"
        return row

    out_rows = []
    for metric, kind in DOI_INTERFACE_METRICS:
        if metric not in df.columns:
            continue
        if kind == "rate":
            out_rows.append(make_rate_row(None, "Total", bold=True))
            for b in bearers_sorted:
                out_rows.append(make_rate_row(b, b))
        else:
            out_rows.append(make_count_row(None, "Total", metric, bold=True))
            for b in bearers_sorted:
                out_rows.append(make_count_row(b, b, metric))

    return dict(month_cols=month_cols, growth_col=f"{cur} vs {prev}", daily_cols=date_cols, rows=out_rows,
                as_of=max_date.strftime("%d-%b-%Y") if pd.notna(max_date) else "")


def build_doi_last_date_snapshot(doi_interface_dash):
    """Per-interface DOI Requests + DOI Accept Rate for the single most recent
    date present in DOI_InterFace.csv - feeds the extra 'DOI Interface - Last
    Date Snapshot' chart on the Analytics Dashboard. Built from the already-
    computed DOI Interface rows (not the raw CSV) so it always matches what
    the DOI Interface tab shows for that date; interfaces are sorted
    descending by DOI Requests."""
    date_cols = doi_interface_dash.get("daily_cols") or []
    if not date_cols:
        return dict(date_label="", bearers=[], requests=[], accept_rate=[])
    last_date_key = date_cols[-1]
    display_date = doi_interface_dash.get("as_of") or last_date_key

    rate_by_bearer = {
        r["bearer_id"]: r["daily"].get(last_date_key, "0%")
        for r in doi_interface_dash["rows"] if r["values"] == "DOI Accept Rate"
    }

    entries = []
    for r in doi_interface_dash["rows"]:
        if r["values"] != "DOI Requests" or r["bearer_id"] == "Total":
            continue
        req_val = r["daily"].get(last_date_key, 0)
        rate_str = rate_by_bearer.get(r["bearer_id"], "0%")
        try:
            rate_val = float(str(rate_str).replace("%", ""))
        except ValueError:
            rate_val = 0.0
        entries.append((r["bearer_id"], req_val, rate_val))

    entries.sort(key=lambda e: -e[1])
    return dict(
        date_label=display_date,
        bearers=[e[0] for e in entries],
        requests=[e[1] for e in entries],
        accept_rate=[e[2] for e in entries],
    )


# Interface Conversion %age chart (added 2026-09-25, Analytics Dashboard).
# Pulls three already-built dashboards' own conversion-%age rows rather than
# recomputing anything from raw data - this guarantees the numbers here
# always agree with what's shown on the IVR/OBD/TONE_PLAYING dashboards
# themselves, and there's no new business logic to get wrong. Per user
# clarification: IVR's "Conversion %" and OBD's "Conv%" both measure
# "conversions ÷ successful/picked calls" (not OBD's separate "Pick %",
# which is the call answer rate) - the same shape as TONE_PLAYING's "Copy%"
# (Star2Copy Conv. ÷ Tone Playing) - labeled "S2C" here per the user's own
# naming preference, not "Tone Playing" (which is the denominator, not the
# feature being measured).
INTERFACE_CONV_SOURCES = [
    dict(key="ivr", source_label="IVR", label_key="subtype", label_value="Conversion %"),
    dict(key="obd", source_label="OBD", label_key="label", label_value="Conv%"),
    dict(key="tone_playing", source_label="S2C", label_key="label", label_value="Copy%"),
]


def _pct_to_float(v):
    """Parse a stored percentage cell (e.g. "82.3%", or already a bare
    number) back to a float, for chart plotting. Returns None for anything
    unparseable (missing row/date, "-", etc.)."""
    if v is None:
        return None
    if isinstance(v, str):
        v = v.rstrip("%").strip()
        if v in ("", "-"):
            return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _parse_month_label(label):
    """Reverse a month_cols label (e.g. "Sep'26") back to (year, month) -
    needed to scope `row["daily"]` (keyed by calendar day) down to just the
    days belonging to one specific month_cols entry, for any month in the
    last-3-months window, not just the current one."""
    try:
        abbr, yy = label.split("'")
        month = list(calendar.month_abbr).index(abbr)
        if month == 0:
            return None
        return (2000 + int(yy), month)
    except (ValueError, IndexError, AttributeError):
        return None


def _interface_conv_month_detail(row, year, month):
    """Within `row["daily"]` (a rolling RECENT_MONTHS_DAILY-calendar-month
    window, keyed by ddmy() strings like "22-9-26"), scoped to one specific
    (year, month): find the single day with the highest %age value
    (best_day), and the single latest calendar day that has a value at all
    (last_date) - for a fully-elapsed past month this is normally the
    month's last day; for the in-progress current month it's the most
    recent day with data (the "as of" day)."""
    daily = (row or {}).get("daily") or {}
    best = None
    last = None
    last_day_num = -1
    for k, v in daily.items():
        try:
            day_s, month_s, yy_s = k.split("-")
            day, mo, yr = int(day_s), int(month_s), 2000 + int(yy_s)
        except (ValueError, AttributeError):
            continue
        if yr != year or mo != month:
            continue
        pv = _pct_to_float(v)
        if pv is None:
            continue
        if best is None or pv > best["value"]:
            best = dict(date=k, value=pv)
        if day > last_day_num:
            last_day_num = day
            last = dict(date=k, value=pv)
    return best, last


def _interface_conv_extract(view, label_key, label_value):
    """Pull one source's per-month detail (value + best day + most-recent
    day, for each of the last up-to-3 calendar months) out of an
    already-built IVR/OBD/TONE_PLAYING dashboard view (either a plain
    per-Service-Name view dict, or None if that dashboard has no data at
    all). `current`/`best_day`/`last_date` are kept as plain top-level
    fields too (aliases of the current month's own `by_month` entry) for
    backward compatibility with the chart's original current-month-only
    display."""
    if not view or not view.get("rows") or not view.get("month_cols"):
        return None
    row = next((r for r in view["rows"] if r.get(label_key) == label_value), None)
    if row is None:
        return None
    month_cols = view["month_cols"]
    last3_months = month_cols[-3:]
    last3 = [dict(month=m, value=_pct_to_float(row["month_vals"].get(m))) for m in last3_months]

    by_month = []
    for m in last3_months:
        ym = _parse_month_label(m)
        best_day, last_date = (None, None) if ym is None else _interface_conv_month_detail(row, ym[0], ym[1])
        by_month.append(dict(month=m, value=_pct_to_float(row["month_vals"].get(m)),
                              best_day=best_day, last_date=last_date))

    cur_entry = by_month[-1] if by_month else dict(month=None, value=None, best_day=None, last_date=None)
    current = dict(month=cur_entry["month"], value=cur_entry["value"])
    return dict(current=current, last3=last3, by_month=by_month,
                best_day=cur_entry["best_day"], last_date=cur_entry["last_date"])


def build_interface_conv(views_by_key):
    """Assemble the Interface Conversion %age chart's payload from the three
    source dashboards' already-built per-Service-Name views (views_by_key:
    {"ivr":..., "obd":..., "tone_playing":...}, each possibly None)."""
    sources = []
    for spec in INTERFACE_CONV_SOURCES:
        extracted = _interface_conv_extract(views_by_key.get(spec["key"]), spec["label_key"], spec["label_value"])
        sources.append(dict(label=spec["source_label"], **(extracted or dict(current=None, last3=[], by_month=[], best_day=None, last_date=None))))
    return dict(sources=sources)


def build_analytics(hist, rbt, budget=None):
    """Analytics Dashboard - service_id=17065 (TONE DWNLDS) only.
    Recent-3-month summary cards + highlights/lowlights (month-over-month),
    but the charts (Revenue/Volume trend, RBT base, Interface mix, Churn,
    ARPU, Transactional ARPU) are plotted over a 12-month trend window so
    real trends are visible. Price-wise mix pies reflect the CURRENT month
    only. The latest (current, in-progress) month's flow metrics are shown
    on a full-month PROJECTED basis so it's comparable to prior, fully
    elapsed months; base/snapshot metrics use the latest available snapshot.
    """
    TREND_MONTHS_WINDOW = 12
    DAILY_TREND_WINDOW_DAYS = 30

    # Explicit servicename filter (added 2026-10-01, user request: "in all
    # the Analytics Dashboard charts, please keep the servicename filter
    # conditions as well - i saw many chart got missed - and keep the filter
    # of Callertunez and Lyrics only, remove others"). This whole dashboard
    # is scoped to exactly ANALYTICS_SERVICE_NAMES (module-level, above), ON
    # TOP OF (not instead of) the service_id=[17065,14] scoping below.
    # Previously that scope was only enforced indirectly ("by construction"
    # - today's source files happen to carry no other servicename at this
    # service_id/Subscription Type), with no explicit filter anywhere except
    # the Revenue-trend-by-service chart's own split further down. Applying
    # it once here, to the one `df` every chart in this function derives
    # from (and to `rbt_tone` below, the separate source behind the RBT
    # Base/ARPU chart), makes every chart in this dashboard robust to a
    # future data refresh introducing a third service name under the same
    # service_id, instead of relying on today's data happening to match.
    df = hist[(hist["service_id"].isin([17065, 14])) & (hist["servicename"].isin(ANALYTICS_SERVICE_NAMES))].copy()
    if df.empty:
        return None
    max_date = df["Transaction_Date"].max()
    all_months_full = sorted(set(zip(df["Transaction_Date"].dt.year, df["Transaction_Date"].dt.month)))
    months = all_months_full[-3:] if len(all_months_full) > 3 else all_months_full
    trend_months = all_months_full[-TREND_MONTHS_WINDOW:] if len(all_months_full) > TREND_MONTHS_WINDOW else all_months_full
    month_labels = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]
    cur_ym = months[-1] if months else None
    cur_days_elapsed = days_elapsed_in_month(df, "Transaction_Date", *cur_ym) if cur_ym else 0
    cur_dim = days_in_month(*cur_ym) if cur_ym else 30
    is_partial_current = cur_ym is not None and cur_days_elapsed < cur_dim

    def month_df(y, m):
        return df[(df["Transaction_Date"].dt.year == y) & (df["Transaction_Date"].dt.month == m)]

    def sum_where(mdf, ops_key, col="Rev"):
        ops = OPS.get(ops_key, [])
        if not ops:
            return 0.0
        return float(mdf[mdf["operation"].isin(ops)][col].sum())

    def projected(y, m, value):
        if (y, m) == cur_ym and is_partial_current:
            return project_current(value, cur_days_elapsed, cur_dim)
        return value

    def compute_rows(month_list):
        """Per-month raw + projected metrics for the given list of (y, m)."""
        out = []
        for (y, m) in month_list:
            mdf = month_df(y, m)
            raw = dict(
                total_rev=sum_where(mdf, "revenue_ops", "Rev"),
                total_cnt=sum_where(mdf, "revenue_ops", "count"),
                dl_rev=sum_where(mdf, "new_activation", "Rev"),
                dl_cnt=sum_where(mdf, "new_activation", "count"),
                ren_rev=sum_where(mdf, "renewals_all", "Rev"),
                ren_cnt=sum_where(mdf, "renewals_all", "count"),
                vol_churn_cnt=sum_where(mdf, "vol_churn", "count"),
                invol_churn_cnt=sum_where(mdf, "invol_churn", "count"),
            )
            is_cur = (y, m) == cur_ym and is_partial_current
            proj = {k: (project_current(v, cur_days_elapsed, cur_dim) if is_cur else v) for k, v in raw.items()}
            out.append(dict(y=y, m=m, label=f"{calendar.month_abbr[m]}'{str(y)[2:]}", raw=raw, proj=proj, is_current=is_cur))
        return out

    # ---- recent-3-month rows: feed the KPI cards + highlights/lowlights ----
    rows = compute_rows(months)

    # ---- 12-month trend rows: feed all the charts ----
    trend_data_rows = compute_rows(trend_months)

    # ---- Budget vs Achievement (added 2026-09-27), month-wise across the
    # CURRENT running financial year (April-March, matching the
    # "ComvivaFY" convention already used elsewhere in this codebase - see
    # build_monthly_and_yearly's Yearly Dashboard ComvivaFY tab: FY label =
    # year+1 if month>=4 else year, so Apr'26-Mar'27 = FY'27). Same three
    # metrics as the Monthly Summary / Yearly Dashboard's own "Budget vs
    # Achievement" rows for this same TONE DWNLDS scope (Budget (In Mn
    # Naira) / Rev Ach (Projected) / Budget Ach % (Proj/Budget)): Budget
    # looked up from Budget.csv by month label (already in Mn Naira, no
    # further scaling - matches build_monthly_and_yearly's own budget_lookup
    # exactly, servicename-agnostic since Budget.csv isn't split by service
    # today); Revenue from this function's own already-scoped df, via the
    # same compute_rows() helper every other chart on this page uses, so
    # the current in-progress month is projected to a full month like
    # everywhere else. FY months beyond the data's current month (no
    # actuals yet) simply come back 0 from compute_rows, same as an empty
    # month anywhere else in this file.
    if budget is not None and not budget.empty:
        budget_lookup = budget.groupby(budget["Month"].astype(str).str.strip())["Budget"].sum().to_dict()
    else:
        budget_lookup = {}
    budget_ach_rows = []
    budget_ach_fy_label = ""
    if cur_ym:
        fy_start_year = cur_ym[0] if cur_ym[1] >= 4 else cur_ym[0] - 1
        budget_ach_fy_label = f"FY'{str(fy_start_year + 1)[2:]}"
        fy_month_keys_full = [(fy_start_year, mm) for mm in range(4, 13)] + [(fy_start_year + 1, mm) for mm in range(1, 4)]
        # Only through the current (in-progress) month - added 2026-09-27,
        # follow-up: future FY months with no actuals yet were cluttering
        # the chart with empty/zero bars, so the window now stops at cur_ym
        # instead of running the full Apr-Mar span.
        fy_month_keys = [ym for ym in fy_month_keys_full if ym <= cur_ym]
        # 2026-10-20 follow-up: the chart now shows the LAST 12 MONTHS (same
        # window as the Revenue trend charts), not just the current FY, so it
        # also carries the previous FY's months (Budget.csv has them).
        fy_month_keys = list(trend_months)
        for r in compute_rows(fy_month_keys):
            bud = round(float(budget_lookup.get(r["label"], 0) or 0), 2)
            rev_proj = round(r["proj"]["total_rev"] / 1_000_000, 2)
            pct = round(safe_div(rev_proj, bud) * 100, 1) if bud else None
            budget_ach_rows.append(dict(label=r["label"], budget=bud, rev_ach_proj=rev_proj, budget_ach_pct=pct))

    # ---- RBT base (Subscription Type = RBT-Tone) end-of-month snapshots ----
    rbt_tone = rbt[rbt["Subscription Type"].isin(["RBT-Tone", "TONE DWNLDS"]) & rbt["servicename"].isin(ANALYTICS_SERVICE_NAMES)]
    def eom_status_count(y, m, status):
        sub = rbt_tone[(rbt_tone["Report Date"].dt.year == y) & (rbt_tone["Report Date"].dt.month == m) &
                       (rbt_tone["User Status"] == status)]
        if sub.empty:
            return 0
        last_date = sub["Report Date"].max()
        return int(sub[sub["Report Date"] == last_date]["Base Count"].sum())

    base_rows = []
    for (y, m) in trend_months:
        base_rows.append(dict(
            label=f"{calendar.month_abbr[m]}'{str(y)[2:]}",
            active=eom_status_count(y, m, "Active"),
            grace=eom_status_count(y, m, "Grace"),
            suspend=eom_status_count(y, m, "Suspended"),
        ))

    # ARPU = Total Revenue (projected for current) / Active Tone base (latest EOM) - 12-month trend
    arpu_rows = []
    for r, br in zip(trend_data_rows, base_rows):
        arpu_rows.append(dict(label=r["label"], value=round(safe_div(r["proj"]["total_rev"], br["active"]), 1) if br["active"] else 0))

    # Transactional ARPU trend - 12 months
    txn_arpu_rows = []
    for r in trend_data_rows:
        txn_arpu_rows.append(dict(
            label=r["label"],
            download=round(safe_div(r["proj"]["dl_rev"], r["proj"]["dl_cnt"]), 2),
            renewal=round(safe_div(r["proj"]["ren_rev"], r["proj"]["ren_cnt"]), 2),
        ))

    # Churn breakup stacked - 12 months
    churn_rows = [dict(label=r["label"], vol=int(r["proj"]["vol_churn_cnt"]), invol=int(r["proj"]["invol_churn_cnt"])) for r in trend_data_rows]

    # Churn breakup, further split by auto_renew (Y/N), separately for Vol
    # Churn and InVol Churn (added 2026-09-27, user request: "create current
    # to last 12 months churn breakup of Auto_renew=N,Y ... stacked chart of
    # each month having percentage of auto_renew fields value"). Reuses this
    # same function's own service_id=17065,14 scope (the `df` this whole
    # function is already filtered to) and the same OPS["vol_churn"]/
    # ["invol_churn"] operation-code lists as the combined Churn Breakup
    # (Vol vs InVol) chart above - just one further split by auto_renew
    # within each churn type. Segment counts are the plain monthly raw sums
    # (not projected for the in-progress current month like vol_churn_cnt/
    # invol_churn_cnt above) since only each segment's PERCENTAGE SHARE of
    # that month is used (drawn as the stacked bar's on-chart value label) -
    # projecting both the Y and N segments by the same partial-month factor
    # would leave that ratio unchanged anyway.
    def churn_autorenew_rows(ops_key):
        out = []
        for (y, m) in trend_months:
            mdf = month_df(y, m)
            sub = mdf[mdf["operation"].isin(OPS[ops_key])]
            y_cnt = float(sub.loc[sub["auto_renew"] == "Y", "count"].sum())
            n_cnt = float(sub.loc[sub["auto_renew"] == "N", "count"].sum())
            out.append(dict(label=f"{calendar.month_abbr[m]}'{str(y)[2:]}", y=y_cnt, n=n_cnt))
        return out

    vol_churn_autorenew = churn_autorenew_rows("vol_churn")
    invol_churn_autorenew = churn_autorenew_rows("invol_churn")

    # New Activations - Breakup by AutoRenew Y/N (added 2026-10-01, user
    # request: "add one chart name New Activations-Breakup Auto_Renew Y/N,
    # pick the operation=SN,PN,SR and service_id=17065,14 and sum(count).
    # Create Stacked Column Chart where tower to be split according to the
    # values in auto_renew column. put these numbers in %age and Y axis
    # should be in Absolute numbers"). Same stacked-%-label pattern as
    # churn_autorenew_rows above - scoped to OPS["new_activation"]
    # (SN,SR,PN) within this function's own service_id=[17065,14] df
    # (already enforced by month_df()), 12-month trend, sum(count) split by
    # auto_renew Y/N.
    new_act_autorenew = []
    for (y, m) in trend_months:
        mdf = month_df(y, m)
        sub = mdf[mdf["operation"].isin(OPS["new_activation"])]
        y_cnt = float(sub.loc[sub["auto_renew"] == "Y", "count"].sum())
        n_cnt = float(sub.loc[sub["auto_renew"] == "N", "count"].sum())
        new_act_autorenew.append(dict(label=f"{calendar.month_abbr[m]}'{str(y)[2:]}", y=y_cnt, n=n_cnt))


    # Revenue & volume trend - 12 months
    trend_rows = [dict(label=r["label"], revenue=round(r["proj"]["total_rev"], 0), count=int(r["proj"]["total_cnt"])) for r in trend_data_rows]

    # Revenue & volume trend, SPLIT BY SERVICE NAME (added 2026-09-27, follow-up
    # request: "split the towers in Stacked Chart which will show Callertunez
    # and Lyrics Revenue"). Same scope/projection as trend_rows above (Total
    # Revenue = "revenue_ops" operation set, current in-progress month
    # projected the same way) - just partitioned by df's own servicename
    # column instead of summed across it, so the two stacked segments always
    # add up EXACTLY to trend_rows' own "revenue" total for that month.
    # project_current() is a simple linear (days_in_month/days_elapsed)
    # scale-up, so projecting each service's own raw slice independently and
    # summing gives the identical result to projecting the combined raw
    # total - verified equal to trend_rows[i]["revenue"] after build.
    # Anything outside these two names is now impossible to encounter here -
    # df itself (built above) is already filtered to exactly
    # ANALYTICS_SERVICE_NAMES, so the "Others" fallback bucket this chart
    # used to carry as a defensive catch-all has been removed (2026-10-01,
    # user request: "keep the filter of Callertunez and Lyrics only, remove
    # others") - every row in mdf is guaranteed to be one of these two names.
    trend_by_service_rows = []
    for (y, m) in trend_months:
        mdf = month_df(y, m)
        is_cur = (y, m) == cur_ym and is_partial_current
        entry = dict(label=f"{calendar.month_abbr[m]}'{str(y)[2:]}")
        for svc in ANALYTICS_SERVICE_NAMES:
            svc_raw = sum_where(mdf[mdf["servicename"] == svc], "revenue_ops", "Rev")
            svc_val = project_current(svc_raw, cur_days_elapsed, cur_dim) if is_cur else svc_raw
            entry[svc] = round(svc_val, 0)
        trend_by_service_rows.append(entry)

    # Revenue & volume trend - DAY WISE (added 2026-09-14, requested to sit above
    # the month-wise version of the same chart). Last DAILY_TREND_WINDOW_DAYS
    # calendar days anchored to this view's own max_date (the "recent window
    # anchored to data, not wall-clock today" convention used elsewhere in this
    # codebase - e.g. Song Download's 30-day window) - every day in the window is
    # included even if a day has zero activity, so the day-of-week coloring stays
    # contiguous. Each day's figures are its own raw actual (no current-month-style
    # projection at daily grain - unlike the month-wise trend, a single day is
    # either fully in the file or not in it yet, there's no "partial day" concept
    # analogous to "partial month"). `weekday` is Python's Monday=0..Sunday=6,
    # read directly by the front end's WEEKDAY_COLORS/WEEKDAY_NAMES arrays so a
    # given weekday always renders the same color across every render/service view.
    daily_trend_dates = pd.date_range(end=max_date.normalize(), periods=DAILY_TREND_WINDOW_DAYS, freq="D")
    daily_trend_rows = []
    for d in daily_trend_dates:
        ddf = df[df["Transaction_Date"].dt.normalize() == d]
        daily_trend_rows.append(dict(
            label=ddmy(d),
            date=d.strftime("%Y-%m-%d"),
            weekday=int(d.weekday()),
            revenue=round(sum_where(ddf, "revenue_ops", "Rev"), 0),
            count=int(sum_where(ddf, "revenue_ops", "count")),
        ))

    # Daily New Activations - Breakup by AutoRenew Y/N (added 2026-10-01,
    # user request: "add one chart name Daily New Activations-Breakup
    # Auto_Renew Y/N, pick operation=SN,PN,SR and service_id=17065,14 and
    # sum(count) ... present the date wise chart of last 30 days"). Same
    # day-wise window as daily_trend_rows above (last DAILY_TREND_WINDOW_DAYS
    # calendar days anchored to this view's own max_date), reusing the same
    # daily_trend_dates - just filtered to OPS["new_activation"] (SN,SR,PN)
    # within this function's own service_id=[17065,14] df and split by
    # auto_renew Y/N, mirroring new_act_autorenew's month-wise logic above at
    # daily grain.
    new_act_autorenew_daily = []
    for d in daily_trend_dates:
        ddf = df[df["Transaction_Date"].dt.normalize() == d]
        sub = ddf[ddf["operation"].isin(OPS["new_activation"])]
        y_cnt = float(sub.loc[sub["auto_renew"] == "Y", "count"].sum())
        n_cnt = float(sub.loc[sub["auto_renew"] == "N", "count"].sum())
        new_act_autorenew_daily.append(dict(label=ddmy(d), date=d.strftime("%Y-%m-%d"), y=y_cnt, n=n_cnt))

    # ---- Interface-wise (bearer_id) daily average, top N + Others - 12 months ----
    # Scope: New Activation only (Operation=SN,SR,PN), sum(count)
    df_biz = df[df["operation"].isin(OPS["new_activation"])]
    top_interfaces = df_biz["bearer_id"].value_counts().head(6).index.tolist()
    interface_rows = []
    # 2026-10-20: names of the interfaces that make up "Others" in each bar
    # (top 4 by that bar's own metric), listed above the tower on the client.
    def _others_top(frame, col, n=4):
        o = frame[~frame["bearer_id"].isin(top_interfaces)]
        g = o.groupby("bearer_id")[col].sum().sort_values(ascending=False)
        return [str(k) for k, v in g.head(n).items() if v > 0]
    interface_others_cnt = []
    interface_others_rev = []
    for (y, m) in trend_months:
        mdf = month_df(y, m)
        mdf = mdf[mdf["operation"].isin(OPS["new_activation"])]
        dim_for_avg = cur_days_elapsed if (y, m) == cur_ym and is_partial_current else days_in_month(y, m)
        entry = dict(label=f"{calendar.month_abbr[m]}'{str(y)[2:]}")
        interface_others_cnt.append(_others_top(mdf, "count"))
        interface_others_rev.append(_others_top(mdf, "Rev"))
        other_total = 0
        for itf in top_interfaces:
            cnt = mdf[mdf["bearer_id"] == itf]["count"].sum()
            entry[itf] = round(safe_div(cnt, dim_for_avg), 1)
        other_cnt = mdf[~mdf["bearer_id"].isin(top_interfaces)]["count"].sum()
        entry["Others"] = round(safe_div(other_cnt, dim_for_avg), 1)
        interface_rows.append(entry)

    # ---- Trailing-7-day "This Week Avg" bar (added 2026-09-27): appended as
    # one extra category after the monthly bars on BOTH Interface-wise Daily
    # Average charts (count + revenue), on the main Analytics Dashboard AND
    # reused as-is by the PPT export. Literal trailing 7 calendar days ending
    # on this view's own max_date (inclusive) - NOT a calendar week
    # (Mon-Sun/Sun-Sat) - per explicit user instruction ("Trailing 7 days"),
    # and divided by a fixed 7 (no partial-week concept requested). Same
    # scope as the monthly bars: New Activation only, top 6 interfaces by
    # row-count + Others. Computed once here and reused below for the
    # revenue variant.
    week_start = max_date.normalize() - pd.Timedelta(days=6)
    week_biz = df_biz[(df_biz["Transaction_Date"].dt.normalize() >= week_start) &
                       (df_biz["Transaction_Date"].dt.normalize() <= max_date.normalize())]
    # Label shows the actual averaging window (user request 2026-10-05:
    # "replace This Week Avg with the period like Avg 28 Sep-05Oct ... will
    # change every day when new date comes") - derived from week_start /
    # max_date, so it rolls forward automatically with each data refresh.
    week_label = f"{week_start.day:02d} {calendar.month_abbr[week_start.month]}-{max_date.day:02d} {calendar.month_abbr[max_date.month]}"
    week_entry_cnt = dict(label=week_label)
    for itf in top_interfaces:
        cnt = week_biz[week_biz["bearer_id"] == itf]["count"].sum()
        week_entry_cnt[itf] = round(safe_div(cnt, 7), 1)
    other_week_cnt = week_biz[~week_biz["bearer_id"].isin(top_interfaces)]["count"].sum()
    week_entry_cnt["Others"] = round(safe_div(other_week_cnt, 7), 1)
    interface_rows.append(week_entry_cnt)
    interface_others_cnt.append(_others_top(week_biz, "count"))
    interface_others_rev.append(_others_top(week_biz, "Rev"))

    # ---- Interface-wise (bearer_id) Revenue daily average, same top N +
    # Others - 12 months (added 2026-09-27; corrected same day per user
    # feedback: "same condition ... i want sum(Rev)" - this must mirror the
    # Interface-wise Daily Average chart above EXACTLY, values-in-Mn Y axis
    # and all, just with sum(Rev) in place of sum(count) as the underlying
    # metric - not a 0-100% stacked chart. The on-chart % labels are a
    # derived client-side overlay here too (same interfaceStackPct-style
    # computation the count chart already uses), not a stored percentage.)
    interface_rev_rows = []
    for (y, m) in trend_months:
        mdf = month_df(y, m)
        mdf = mdf[mdf["operation"].isin(OPS["new_activation"])]
        dim_for_avg = cur_days_elapsed if (y, m) == cur_ym and is_partial_current else days_in_month(y, m)
        entry = dict(label=f"{calendar.month_abbr[m]}'{str(y)[2:]}")
        for itf in top_interfaces:
            rev = mdf[mdf["bearer_id"] == itf]["Rev"].sum()
            entry[itf] = round(safe_div(rev, dim_for_avg), 1)
        other_rev = mdf[~mdf["bearer_id"].isin(top_interfaces)]["Rev"].sum()
        entry["Others"] = round(safe_div(other_rev, dim_for_avg), 1)
        interface_rev_rows.append(entry)

    # ---- "This Week Avg" trailing-7-day bar, revenue variant (see the
    # count-chart block above for the full rationale). Reuses the same
    # week_biz window computed above.
    week_entry_rev = dict(label=week_label)
    for itf in top_interfaces:
        rev = week_biz[week_biz["bearer_id"] == itf]["Rev"].sum()
        week_entry_rev[itf] = round(safe_div(rev, 7), 1)
    other_week_rev = week_biz[~week_biz["bearer_id"].isin(top_interfaces)]["Rev"].sum()
    week_entry_rev["Others"] = round(safe_div(other_week_rev, 7), 1)
    interface_rev_rows.append(week_entry_rev)

    # ---- Interface-Transactional ARPU (added 2026-09-25): CURRENT MONTH ONLY,
    # one value per bearer_id, value = sum(Rev) / sum(count). No current-month
    # projection here (unlike the flow metrics above) - projecting both
    # numerator and denominator by the same run-rate factor cancels out and
    # would return the identical ratio, so the raw month-to-date actual is
    # used directly. Two variants computed - "Total ARPU" (every row in
    # scope) and "Paid ARPU" (charging_amount>0 only, same "Paid Download"
    # convention build_interface_dashboard's Type filter already uses) - the
    # front end toggles between them without a rebuild.
    #
    # Operation scope, follow-up (2026-09-25): New Activation + Renewals
    # (SN,SR,PN,YR,GR,RR = OPS["new_activation"] + OPS["renewals_all"]) - was
    # New Activation only (SN,SR,PN) in the original build. Uses its OWN
    # dataframe (df_biz_arpu), deliberately separate from df_biz (still
    # New-Activation-only, used by the unrelated Interface-wise Daily Average
    # chart above) - widening the shared df_biz would have also changed that
    # other chart's display, which wasn't asked for.
    #
    # Top 10 + Others (added 2026-09-25, follow-up): deliberately its OWN
    # top-N list, separate from top_interfaces (top 6) above - the user asked
    # specifically for this chart to show the top 10, and widening the
    # shared top_interfaces would have also changed the unrelated
    # Interface-wise Daily Average chart's own display, which wasn't asked
    # for.
    # Follow-up (2026-09-25): "Top 10 should be according to the volume" -
    # ranked by sum(count) (actual transaction volume), NOT row-count
    # (.value_counts(), what top_interfaces above uses) - a bearer_id can
    # have few rows but each row cover a large aggregated count, so row-count
    # and volume rankings can disagree. Flagged, not fixed: top_interfaces
    # (used by the separate Interface-wise Daily Average chart above) still
    # ranks by row-count - left as-is since only this chart's ranking was
    # asked to change.
    ARPU_OPS = OPS["new_activation"] + OPS["renewals_all"]
    interface_arpu_month_label = month_labels[-1] if month_labels else ""
    df_biz_arpu = df[df["operation"].isin(ARPU_OPS)]
    df_arpu_cur = month_df(*cur_ym)[month_df(*cur_ym)["operation"].isin(ARPU_OPS)] if cur_ym else df.iloc[0:0]
    arpu_top_interfaces = df_biz_arpu.groupby("bearer_id")["count"].sum().sort_values(ascending=False).head(10).index.tolist()

    def interface_arpu_rows(sub):
        out = []
        for itf in arpu_top_interfaces:
            idf = sub[sub["bearer_id"] == itf]
            out.append(dict(label=itf, value=round(safe_div(idf["Rev"].sum(), idf["count"].sum()), 2)))
        odf = sub[~sub["bearer_id"].isin(arpu_top_interfaces)]
        out.append(dict(label="Others", value=round(safe_div(odf["Rev"].sum(), odf["count"].sum()), 2)))
        return out

    interface_arpu_total = interface_arpu_rows(df_arpu_cur)
    interface_arpu_paid = interface_arpu_rows(df_arpu_cur[df_arpu_cur["charging_amount"] > 0])

    # Follow-up (2026-09-25): "highlight the Value in different shade" if a
    # tower's ARPU declined vs the previous month - so the previous month's
    # ARPU is computed too, for the exact SAME arpu_top_interfaces identities
    # (not a re-ranked top 10 for that month), so "declining" always compares
    # the same named interface across the two months.
    prev_ym = trend_months[-2] if len(trend_months) >= 2 else None
    interface_arpu_prev_month_label = f"{calendar.month_abbr[prev_ym[1]]}'{str(prev_ym[0])[2:]}" if prev_ym else ""
    if prev_ym:
        df_arpu_prev = month_df(*prev_ym)[month_df(*prev_ym)["operation"].isin(ARPU_OPS)]
    else:
        df_arpu_prev = df.iloc[0:0]
    interface_arpu_total_prev = interface_arpu_rows(df_arpu_prev)
    interface_arpu_paid_prev = interface_arpu_rows(df_arpu_prev[df_arpu_prev["charging_amount"] > 0])

    # ---- Price-point mix (CURRENT month only), New Activation vs Renewal ----
    df_cur_month = month_df(*cur_ym) if cur_ym else df.iloc[0:0]
    df_cur = df_cur_month[df_cur_month["operation"].isin(OPS["new_activation"] + OPS["renewals_all"])]
    def price_mix(ops_key):
        sub = df_cur[df_cur["operation"].isin(OPS[ops_key])]
        total = sub["count"].sum()
        if total == 0:
            return []
        g = sub.groupby("charging_amount")["count"].sum().sort_values(ascending=False)
        top = g.head(6)
        out = [dict(label=str(int(idx)), value=int(v), pct=round(v / total * 100, 1)) for idx, v in top.items()]
        rest = g.iloc[6:].sum()
        if rest > 0:
            out.append(dict(label="Others", value=int(rest), pct=round(rest / total * 100, 1)))
        return out

    price_activation = price_mix("new_activation")
    price_renewal = price_mix("renewals_all")

    # ---- Highlights / Lowlights: rank movers of current(proj) vs previous(actual) ----
    movers = []
    if len(rows) >= 2:
        cur, prev = rows[-1], rows[-2]

        def add_mover(label, cur_v, prev_v, fmt="num", unit="", min_baseline=0):
            delta = cur_v - prev_v
            pct = safe_div(delta, prev_v) * 100 if prev_v else (100 if cur_v else 0)
            if delta == 0:
                return
            # Skip noisy/trivial movers where neither side clears a meaningful
            # baseline (e.g. an interface with 2 vs 20 transactions/day would
            # otherwise show as a "900%" swing and drown out real movers).
            if min_baseline and max(abs(cur_v), abs(prev_v)) < min_baseline:
                return
            movers.append(dict(label=label, delta=delta, pct=round(pct, 1), cur=cur_v, prev=prev_v, fmt=fmt, unit=unit))

        add_mover("Total Revenue", cur["proj"]["total_rev"], prev["proj"]["total_rev"], "money", min_baseline=100000)
        add_mover("Song Download Revenue", cur["proj"]["dl_rev"], prev["proj"]["dl_rev"], "money", min_baseline=100000)
        add_mover("Song Renewal Revenue", cur["proj"]["ren_rev"], prev["proj"]["ren_rev"], "money", min_baseline=100000)
        add_mover("Song Download Count", cur["proj"]["dl_cnt"], prev["proj"]["dl_cnt"], "count", min_baseline=100)
        add_mover("Song Renewal Count", cur["proj"]["ren_cnt"], prev["proj"]["ren_cnt"], "count", min_baseline=100)
        add_mover("Voluntary Churn", cur["proj"]["vol_churn_cnt"], prev["proj"]["vol_churn_cnt"], "count_bad", min_baseline=50)
        add_mover("Involuntary Churn", cur["proj"]["invol_churn_cnt"], prev["proj"]["invol_churn_cnt"], "count_bad", min_baseline=50)
        cur_arpu = arpu_rows[-1]["value"] if arpu_rows else 0
        prev_arpu = arpu_rows[-2]["value"] if len(arpu_rows) >= 2 else 0
        add_mover("ARPU", cur_arpu, prev_arpu, "money", min_baseline=10)

        # price-point level movers (revenue impact) for New Activation & Renewal
        for ops_key, label_prefix in [("new_activation", "Downloads"), ("renewals_all", "Renewals")]:
            cur_mdf = month_df(*cur_ym)[month_df(*cur_ym)["operation"].isin(OPS[ops_key])]
            prev_ym = (prev["y"], prev["m"])
            prev_mdf = month_df(*prev_ym)[month_df(*prev_ym)["operation"].isin(OPS[ops_key])]
            cur_by_pp = cur_mdf.groupby("charging_amount")["Rev"].sum()
            prev_by_pp = prev_mdf.groupby("charging_amount")["Rev"].sum()
            all_pp = set(cur_by_pp.index) | set(prev_by_pp.index)
            for pp in all_pp:
                cv = float(cur_by_pp.get(pp, 0))
                pv = float(prev_by_pp.get(pp, 0))
                cv_p = project_current(cv, cur_days_elapsed, cur_dim) if is_partial_current else cv
                add_mover(f"{label_prefix} @ {int(pp)} Naira", cv_p, pv, "money", min_baseline=50000)

        # interface (bearer_id) movers - New Activation daily average, per interface
        if len(interface_rows) >= 2:
            cur_itf, prev_itf = interface_rows[-1], interface_rows[-2]
            for itf in top_interfaces:
                add_mover(f"Interface: {itf}", cur_itf.get(itf, 0), prev_itf.get(itf, 0), "count", min_baseline=20)

        # RBT base movers (end-of-month snapshot) - Active up is good, Grace/Suspend up is bad
        if len(base_rows) >= 2:
            cur_base, prev_base = base_rows[-1], base_rows[-2]
            add_mover("RBT Active Base", cur_base["active"], prev_base["active"], "count", min_baseline=1000)
            add_mover("RBT Grace Base", cur_base["grace"], prev_base["grace"], "count_bad", min_baseline=1000)
            add_mover("RBT Suspend Base", cur_base["suspend"], prev_base["suspend"], "count_bad", min_baseline=1000)

    # positive delta = highlight (good), negative = lowlight (bad) - except *_bad metrics are inverted
    def is_good(mv):
        up = mv["delta"] > 0
        if mv["fmt"] == "count_bad":
            return not up
        return up

    highlights = sorted([mv for mv in movers if is_good(mv)], key=lambda x: -abs(x["pct"]))[:4]
    lowlights = sorted([mv for mv in movers if not is_good(mv)], key=lambda x: -abs(x["pct"]))[:4]

    # Always surface the two headline metrics (if they moved in that direction),
    # then fill remaining slots by relative (%) impact so interface/pricing/
    # churn/base movers get a fair chance to show up alongside revenue/ARPU.
    PINNED = ("Total Revenue", "ARPU")

    def build_list(good):
        pool = [mv for mv in movers if is_good(mv) == good]
        pinned = [mv for mv in pool if mv["label"] in PINNED]
        rest = sorted([mv for mv in pool if mv["label"] not in PINNED], key=lambda x: -abs(x["pct"]))
        return (pinned + rest)[:4]

    highlights = build_list(True)
    lowlights = build_list(False)

    # ---- PPT-export summary metrics (added 2026-09-27): precomputed here,
    # once, for the "Download PPT" feature on the Analytics Dashboard so the
    # front-end slide builder never has to re-derive a formula independently
    # from the charts. Nothing here changes any existing chart/card.
    def growth_pct(cur, prev):
        return round(safe_div(cur - prev, prev) * 100, 1) if prev else None

    def dim_for(y, m):
        return cur_days_elapsed if (y, m) == cur_ym and is_partial_current else days_in_month(y, m)

    # MTD vs LMTD (item 3: Total Revenue growth; plus the two companion
    # tiles visible in the Slide 1 mockup but not individually itemized -
    # Download/Renewal Revenue growth, same formula, scoped to
    # OPS["new_activation"]/OPS["renewals_all"] respectively). MTD/LMTD are
    # ACTUAL (non-projected) revenue for the same day-count window in the
    # current vs immediately preceding calendar month - formula
    # (MTD-LMTD)/LMTD*100, confirmed against the reference mockup's own
    # worked example (Aug'26 R270M -> Sep'26 R578M = ~114%).
    mtd_lmtd = {}
    if cur_ym:
        py, pm = (cur_ym[0], cur_ym[1] - 1) if cur_ym[1] > 1 else (cur_ym[0] - 1, 12)
        prev_ym_mtd = (py, pm)
        mtd_days = dim_for(*cur_ym)

        def revenue_through_day(y, m, n_days, ops_key):
            mdf = month_df(y, m)
            cutoff = pd.Timestamp(year=y, month=m, day=1) + pd.Timedelta(days=n_days - 1)
            return sum_where(mdf[mdf["Transaction_Date"].dt.normalize() <= cutoff], ops_key, "Rev")

        total_mtd = revenue_through_day(*cur_ym, mtd_days, "revenue_ops")
        total_lmtd = revenue_through_day(*prev_ym_mtd, mtd_days, "revenue_ops")
        dl_mtd = revenue_through_day(*cur_ym, mtd_days, "new_activation")
        dl_lmtd = revenue_through_day(*prev_ym_mtd, mtd_days, "new_activation")
        ren_mtd = revenue_through_day(*cur_ym, mtd_days, "renewals_all")
        ren_lmtd = revenue_through_day(*prev_ym_mtd, mtd_days, "renewals_all")
        mtd_lmtd = dict(
            days=int(mtd_days), cur_label=month_labels[-1] if month_labels else "",
            total_mtd=round(total_mtd, 0), total_lmtd=round(total_lmtd, 0), total_growth_pct=growth_pct(total_mtd, total_lmtd),
            dl_mtd=round(dl_mtd, 0), dl_lmtd=round(dl_lmtd, 0), dl_growth_pct=growth_pct(dl_mtd, dl_lmtd),
            ren_mtd=round(ren_mtd, 0), ren_lmtd=round(ren_lmtd, 0), ren_growth_pct=growth_pct(ren_mtd, ren_lmtd),
        )

    # Slide 2 (item 8): latest-EOM Active / Grace+Suspended base, growth %
    # vs the previous month's closing number, and absolute counts in
    # millions - all derived from base_rows' last two entries (already
    # computed above).
    base_summary = {}
    if len(base_rows) >= 2:
        last_b, prev_b = base_rows[-1], base_rows[-2]
        active_latest, active_prev = last_b["active"], prev_b["active"]
        gs_latest, gs_prev = last_b["grace"] + last_b["suspend"], prev_b["grace"] + prev_b["suspend"]
        total_latest, total_prev = active_latest + gs_latest, active_prev + gs_prev
        base_summary = dict(
            label=last_b["label"],
            total_latest=total_latest, total_prev=total_prev, total_growth_pct=growth_pct(total_latest, total_prev),
            active_latest=active_latest, active_prev=active_prev, active_growth_pct=growth_pct(active_latest, active_prev),
            active_millions=round(active_latest / 1_000_000, 2),
            active_pct_of_total=round(safe_div(active_latest, total_latest) * 100, 1) if total_latest else 0,
            grace_susp_latest=gs_latest, grace_susp_prev=gs_prev, grace_susp_growth_pct=growth_pct(gs_latest, gs_prev),
            grace_susp_millions=round(gs_latest / 1_000_000, 2),
            grace_susp_pct_of_total=round(safe_div(gs_latest, total_latest) * 100, 1) if total_latest else 0,
        )

    # Slide 3 (item 13): New Download Count/Revenue growth - this month's
    # total-across-all-interfaces daily average vs previous month's same
    # daily average, scoped to OPS["new_activation"] (SN,SR,PN) over this
    # function's own service_id=[17065,14] scope - i.e. dl_cnt/dl_rev from
    # compute_rows(trend_months)'s last two entries, day-averaged the same
    # way the Interface-wise Daily Average charts already are.
    new_download_summary = {}
    if len(trend_data_rows) >= 2:
        last_r, prev_r = trend_data_rows[-1], trend_data_rows[-2]
        last_dim, prev_dim = dim_for(last_r["y"], last_r["m"]), dim_for(prev_r["y"], prev_r["m"])
        cnt_avg_last = safe_div(last_r["raw"]["dl_cnt"], last_dim)
        cnt_avg_prev = safe_div(prev_r["raw"]["dl_cnt"], prev_dim)
        rev_avg_last = safe_div(last_r["raw"]["dl_rev"], last_dim)
        rev_avg_prev = safe_div(prev_r["raw"]["dl_rev"], prev_dim)
        new_download_summary = dict(
            label=last_r["label"], prev_label=prev_r["label"],
            count_avg_latest=round(cnt_avg_last, 1), count_avg_prev=round(cnt_avg_prev, 1),
            count_growth_pct=growth_pct(cnt_avg_last, cnt_avg_prev),
            revenue_avg_latest=round(rev_avg_last, 1), revenue_avg_prev=round(rev_avg_prev, 1),
            revenue_growth_pct=growth_pct(rev_avg_last, rev_avg_prev),
        )

    ppt_summary = dict(mtd_lmtd=mtd_lmtd, base_summary=base_summary, new_download_summary=new_download_summary)

    _kpi_budget_pct = {r["label"]: r["budget_ach_pct"] for r in budget_ach_rows if r.get("budget")}
    # KPI-card additions (2026-10-21): revenue through the SAME day-of-month as the
    # current month's data (MTD for the current month, LMTD-equivalent for the earlier
    # cards - actuals, not projected) + the current month's growth vs the previous
    # month's same-period revenue.
    _kpi_mtd = {}
    _kpi_mtd_growth = {}
    _kpi_mtd_days = 0
    if cur_ym and rows:
        _kpi_mtd_days = int(dim_for(*cur_ym))
        for _r in rows:
            _mdf = month_df(_r["y"], _r["m"])
            _cut = pd.Timestamp(year=_r["y"], month=_r["m"], day=1) + pd.Timedelta(days=_kpi_mtd_days - 1)
            _kpi_mtd[_r["label"]] = float(sum_where(_mdf[_mdf["Transaction_Date"].dt.normalize() <= _cut], "revenue_ops", "Rev"))
        if len(rows) >= 2:
            _kpi_mtd_growth[rows[-1]["label"]] = growth_pct(_kpi_mtd.get(rows[-1]["label"], 0), _kpi_mtd.get(rows[-2]["label"], 0))
    _kpi_base = {b["label"]: dict(active=int(b["active"]), grace_susp=int(b["grace"]) + int(b["suspend"])) for b in base_rows}
    return dict(
        as_of=max_date.strftime("%d-%b-%Y"),
        is_partial_current=bool(is_partial_current),
        current_label=month_labels[-1] if month_labels else "",
        days_elapsed=int(cur_days_elapsed), days_in_month=int(cur_dim),
        month_labels=month_labels,
        kpi_rows=rows and [dict(label=r["label"], is_current=r["is_current"],
                                  total_rev=round(r["proj"]["total_rev"], 0), total_cnt=int(r["proj"]["total_cnt"]),
                                  dl_rev=round(r["proj"]["dl_rev"], 0), dl_cnt=int(r["proj"]["dl_cnt"]),
                                  ren_rev=round(r["proj"]["ren_rev"], 0), ren_cnt=int(r["proj"]["ren_cnt"]),
                                  # Added 2026-10-06 (user: add Budget Ach % / RBT Active Base /
                                  # RBT Grace+Suspend to the KPI cards) - same figures the Budget
                                  # chart and Base Trend charts on this page already use, looked
                                  # up by month label; None when that month has no entry.
                                  budget_ach_pct=_kpi_budget_pct.get(r["label"]),
                                  rbt_active=_kpi_base.get(r["label"], {}).get("active"),
                                  rbt_grace_susp=_kpi_base.get(r["label"], {}).get("grace_susp"),
                                  # Transactional ARPU = sum(Rev) / sum(count) within each group
                                  # (Download: SN,SR,PN - Renewal: YR,GR,RR); ratio, so the
                                  # current-month projection cancels out.
                                  dl_arpu=round(safe_div(r["proj"]["dl_rev"], r["proj"]["dl_cnt"]), 2) if r["proj"]["dl_cnt"] else None,
                                  ren_arpu=round(safe_div(r["proj"]["ren_rev"], r["proj"]["ren_cnt"]), 2) if r["proj"]["ren_cnt"] else None,
                                  mtd_rev=round(_kpi_mtd.get(r["label"], 0), 0), mtd_days=_kpi_mtd_days,
                                  mtd_month_abbr=calendar.month_abbr[r["m"]],
                                  mtd_growth_pct=_kpi_mtd_growth.get(r["label"]))
                            for r in rows],
        highlights=highlights, lowlights=lowlights,
        trend=trend_rows, trend_by_service=trend_by_service_rows, daily_trend=daily_trend_rows, base_breakup=base_rows, arpu_trend=arpu_rows, txn_arpu_trend=txn_arpu_rows,
        churn_breakup=churn_rows,
        vol_churn_autorenew=vol_churn_autorenew, invol_churn_autorenew=invol_churn_autorenew,
        new_act_autorenew=new_act_autorenew,
        new_act_autorenew_daily=new_act_autorenew_daily,
        interface_mix=interface_rows, interface_keys=top_interfaces + ["Others"],
        interface_rev_mix=interface_rev_rows,
        interface_others_cnt=interface_others_cnt, interface_others_rev=interface_others_rev,
        interface_arpu_total=interface_arpu_total, interface_arpu_paid=interface_arpu_paid,
        interface_arpu_total_prev=interface_arpu_total_prev, interface_arpu_paid_prev=interface_arpu_paid_prev,
        interface_arpu_month_label=interface_arpu_month_label, interface_arpu_prev_month_label=interface_arpu_prev_month_label,
        price_activation=price_activation, price_renewal=price_renewal,
        budget_ach=budget_ach_rows, budget_ach_fy_label=budget_ach_fy_label,
        ppt_summary=ppt_summary,
    )


SNAPSHOT_FILE = "MTNNG_Snapshot_Format.xlsx"
# Snapshot Dashboard switch (2026-10-30, user request: "hide this Snapshot Dashboard ...
# skip the commands associated with this dashboard, so all other dashboard commands run
# fast. Don't delete the commands, only skip"). While False, build_snapshot() is NOT run:
# none of MTNNG_Snapshot_Format.xlsx's command cells are evaluated and the dashboard's
# menu entry is hidden. The workbook and all of the command/formula code stay untouched.
# Re-enable with SNAPSHOT_ENABLED = True here, or by setting the environment variable
# MTN_SNAPSHOT=1 before running the engine (also un-comment the nav entry in
# dashboard_template.html and set the landing showPanel back to 'snapshot' if wanted).
SNAPSHOT_ENABLED = os.environ.get("MTN_SNAPSHOT", "0") == "1"

# --- Snapshot "command cell" support -----------------------------------
# Some Snapshot workbook cells don't hold a number or an Excel formula - they
# hold a plain-English instruction typed by the user, e.g.:
#   Pick D-1 sum(Base Count) from RBT_Base.csv where "Subscription
#   Type=TONE DWNLDS & servicename=Callertunez & User Status=Active"
# _parse_snapshot_command() below understands that phrasing (and the two
# other period phrasings already in use - "same date ... previous month"
# and "previous month exit") and pulls the real number straight from the
# named CSV in the data folder. Excel formulas that reference these command
# cells (e.g. "Tone Base" = SUM(C6:C8)) are evaluated the same way a
# spreadsheet would, so the whole grid stays internally consistent even
# though it's Python computing it, not Excel. Adding support for a new
# source file later is just one more entry in SNAPSHOT_CSV_DATE_COL below.

SNAPSHOT_CSV_DATE_COL = {
    "RBT_Base.csv": "Report Date",
    "Hist_Data_MTN_NG.csv": "Transaction_Date",
    "IVR_Callers.csv": "DATE",
    "OBD_Report.csv": "REPORT_DATE",
    "SMS_Campaign_Report.csv": "CAMPAIGN DATE",
    # Added iteration 21: two new small, occasionally-refreshed snapshot files
    # (currently one row per service, not a rolling daily history) referenced
    # for the first time by rows 3 (Unique Subscribers) and 4 (Unique Rev.
    # Generating Cust.).
    "UniqueUsers_RBTbase.csv": "reporting_date",
    "Revenue_Generating_Unique_users.csv": "reporting_date",
    # Added iteration 25: rows 109-112 (Albums Count/Revenue, Tone Count/Revenue)
    # reference this file for the first time - it's already used elsewhere in
    # the pipeline (build_song_download()) for the separate Song Download
    # dashboard, so this is just registering its date column for the Snapshot
    # dashboard's own command-cell interpreter.
    "Song_Download.csv": "Report Date",
    # Added iteration 27 (2026-09-16): rows 6/7/8's newly-commanded "Callerfeel"
    # column (E/I/M/U6-8) reference this file for the first time - it's the
    # same file the CALLERFEEL Base Dashboard reads (build_callerfeel_base()),
    # sharing RBT_Base.csv's exact column shape including this same date
    # column name.
    "Callerfeel_Reports_Base.csv": "Report Date",
    # Added 2026-09-28: rows 15/16 (Renewals Due, Renewals Success) got new
    # "Callerfeel" column commands referencing this file for the first time -
    # it's the same file CALLERFEEL Monthly Summary/Interface Dashboard read
    # (hist_cf), sharing Hist_Data_MTN_NG.csv's exact column shape including
    # this same date column name. Without this entry, the filename-detection
    # regex in _parse_snapshot_command found no registered source file in the
    # cell text at all, so the command silently fell through unparsed and the
    # raw command STRING itself was left sitting in the cell's resolved value
    # instead of a number.
    "Callerfeel_Hist_Data_Report.csv": "Transaction_Date",
    # Added 2026-09-28: rows 6/7/8's "Gross Adds"/"Subscription Revenue"/
    # "Renewal Revenue" got new "Callerfeel" column commands referencing
    # this file for the first time - it's the same file build_msap_report()
    # (CALLERFEEL MSAP Report dashboard) already reads and cleans (msap, in
    # main()'s preloaded dict below), so the Snapshot dashboard reuses that
    # same cleaned dataframe rather than a second raw CSV read. Without this
    # entry the filename-detection regex found no registered source file in
    # the cell text, so the command fell through unparsed and the raw
    # command STRING was left sitting in the cell's resolved value instead
    # of a number (same failure mode as every other file registered above).
    "Callerfeel_MSAP_Report.csv": "DATE",
    # Added 2026-10-05: rows 49 (S2C Tone Plays) and 52 (USSD PUSH Blast)
    # got Callertunez/Lyrics commands referencing these two files for the
    # first time. Neither is read by any other dashboard. TonePlayerCalls.csv's
    # DATE is M/D/YYYY (pd.to_datetime's default month-first parse is correct);
    # USSD_PUSH_Campiagn.csv (sic - the user's filename spelling) uses ISO dates.
    "TonePlayerCalls.csv": "DATE",
    "USSD_PUSH_Campiagn.csv": "report_date",
}

_snapshot_csv_cache = {}


def _load_snapshot_csv(fname, data_folder, preloaded=None):
    """`preloaded`, when given, is a {filename: dataframe} map of files the
    rest of the pipeline has ALREADY loaded and cleaned (e.g. Hist_Data_MTN_NG.csv
    -> the same `hist` dataframe build_monthly_and_yearly/build_rbt_base/etc.
    use, with its Rev column already fixed up and Base Type/servicename
    already mapped) - preferred over a second, uncleaned read of the raw CSV
    so a command cell's numbers agree with the rest of the dashboard. Falls
    back to reading the CSV fresh for any file nothing else has loaded yet."""
    if preloaded and fname in preloaded and preloaded[fname] is not None:
        return preloaded[fname]
    if fname in _snapshot_csv_cache:
        return _snapshot_csv_cache[fname]
    path = os.path.join(data_folder, fname)
    df = None
    if os.path.exists(path):
        try:
            df = pd.read_csv(path, encoding="utf-8-sig")
            df.columns = [c.strip().lstrip("﻿") for c in df.columns]
            date_col = SNAPSHOT_CSV_DATE_COL.get(fname)
            if date_col and date_col in df.columns:
                df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
        except Exception as e:
            print(f"  WARNING: Snapshot command couldn't read {fname}: {e}")
            df = None
    _snapshot_csv_cache[fname] = df
    return df


def _snapshot_prev_month(today):
    y, m = today.year, today.month
    return (y - 1, 12) if m == 1 else (y, m - 1)


def _snapshot_match_one(v, distinct):
    """Case-insensitive exact match of `v` against `distinct` (a list of
    strings), falling back to a fuzzy match (handles small typos like
    'Suepended' for 'Suspended'). Returns the matching distinct value, or
    None if nothing is close enough."""
    match = next((d for d in distinct if d.strip().lower() == v.strip().lower()), None)
    if match is None:
        close = difflib.get_close_matches(v.strip().lower(), [d.lower() for d in distinct], n=1, cutoff=0.6)
        if close:
            match = next(d for d in distinct if d.lower() == close[0])
    return match


def _parse_snapshot_command(text, data_folder, today, fallback_agg_col=None, preloaded=None):
    """Interpret one natural-language 'command' cell and return the computed
    number, or None if `text` isn't a recognized command (caller then falls
    back to treating it as a plain label/value). `fallback_agg_col`, when
    given, is used when THIS cell's own text doesn't spell out sum(<col>) -
    e.g. "Always pick the previous month exit data from RBT_Base.csv
    where ..." never repeats "sum(Base Count)", so the caller passes the
    aggregation column another cell in the same row already established,
    rather than silently falling back to a plain row count."""
    if not isinstance(text, str):
        return None
    # A trailing "... . Keep the value 0 if there is no Value of X=Y" is a
    # plain-English note describing what ALREADY happens when a filter
    # matches no rows (the aggregation naturally sums to 0) - strip it before
    # parsing so its own embedded "key=value" text doesn't get misread as
    # part of the where-clause below.
    text = re.split(r"\.\s*keep the value\b", text, flags=re.I)[0]
    fname = next((f for f in SNAPSHOT_CSV_DATE_COL if f.lower() in text.lower()), None)
    if fname is None:
        return None

    # Row 9 ("Default Tone Base", added 2026-09-11 / iteration 24): the cell
    # doesn't ask for a single sum(...) at all - it asks for the DIFFERENCE
    # between two `base_type` categories in the same file, e.g. "this result
    # will come by subtracting Tone Base from Subs Base (the value is
    # unique_base), servicename=Callertunez and pick the data of D-1". This
    # is a brand-new command shape (every other command cell so far resolves
    # to ONE filtered sum), so it's handled as its own case, short-circuiting
    # the rest of this function: strip the "subtracting A from B (the value
    # is COL)" phrase out of the text (so the recursive calls below don't
    # re-match this same branch and recurse forever), then recursively
    # resolve TWO synthetic commands - one for base_type=B (the minuend, e.g.
    # "Subs Base"), one for base_type=A (the subtrahend, e.g. "Tone Base") -
    # each keeping the REST of the original cell's text (so its period
    # phrasing - D-1, LMTD "last date data", "previous month exit", etc. -
    # and its other filters, e.g. servicename=Callertunez, still apply
    # unchanged to both sides via the normal code path below) plus an
    # explicit "sum(<col>)" and "base_type=<value>" appended. The two
    # resolved sums are then subtracted.
    m_sub = re.search(
        r"subtract\w*\s+(.+?)\s+from\s+(.+?)\s*\(the value is\s+([A-Za-z0-9_ ]+?)\)",
        text, re.I,
    )
    if m_sub:
        subtrahend_label, minuend_label, sub_agg_col = (
            m_sub.group(1).strip(), m_sub.group(2).strip(), m_sub.group(3).strip()
        )
        text_wo = text[: m_sub.start()] + text[m_sub.end():]
        # "sum(<col>)" is appended BEFORE "and base_type=<value>" (with
        # base_type last) so the where-clause merge-walk below sees
        # "base_type=<value>" as its own filter with nothing trailing it -
        # if base_type came first, a following "sum(...)" (no "=" of its
        # own) would get glued onto base_type's value as one ungreedy
        # string instead of matching cleanly.
        minuend_val = _parse_snapshot_command(
            text_wo + f" sum({sub_agg_col}) and base_type={minuend_label}",
            data_folder, today, preloaded=preloaded,
        )
        subtrahend_val = _parse_snapshot_command(
            text_wo + f" sum({sub_agg_col}) and base_type={subtrahend_label}",
            data_folder, today, preloaded=preloaded,
        )
        if minuend_val is None or subtrahend_val is None:
            return None
        return round(minuend_val - subtrahend_val, 4)

    low = text.lower()
    # Normalize known synonyms of "previous month" so every check below that
    # looks for the literal substring "previous month" keeps matching even
    # when the wording is stretched apart or hyphenated - added 2026-09-11
    # when rows 6/7/8's LMTD cells were reworded to "the previous calendar
    # month" / "that previous-month date" (same meaning as plain "previous
    # month", just phrased differently so the literal substring no longer
    # appeared and every period-phrase branch below would otherwise have
    # missed it, falling through to "no date filter" - i.e. summing the
    # WHOLE file instead of a single previous-month date).
    low = low.replace("previous calendar month", "previous month").replace("previous-month", "previous month")
    # Added iteration 27 (2026-09-16): rows 6/7/8's newly-added Callerfeel LMTD
    # cells use the bare abbreviation "LMTD" instead of ever spelling out "last
    # month till date" (unlike every prior LMTD-phrased cell in the workbook).
    # Expanding it here, before the period-phrase branches below, means those
    # branches' existing "last month"+"till date" checks pick it up without
    # any changes of their own - same meaning as always, just abbreviated.
    low = re.sub(r"\blmtd\b", "last month till date", low)
    is_projection = False

    # Period phrasing varies (the user has reworded this more than once) -
    # keyed off "previous month"+"exit" vs "previous month" alone (whatever
    # else surrounds it: "same date ...", "pick day from latest date ...",
    # etc.) rather than one exact fixed sentence, so a reworded cell that
    # keeps the same MEANING keeps working without a code change.
    if ("previous month" in low and "exit" in low) or (
        "previous month" in low and "last date" in low and "till date" not in low
    ):
        # The second OR-arm is new in iteration 27: the Callerfeel "Last
        # Month Closed" cells (U6/U7/U8) say "Pick Last date of previous
        # month where sum(...)..." instead of the established "...previous
        # month EXIT data..." phrasing (S6/T6, same row) - same meaning (the
        # last date actually present in that month, for a stock/balance-type
        # row), just worded differently. Guarding on "till date" being ABSENT
        # keeps this from ever colliding with the LMTD "last date" branch
        # below (M6/M7/M8, which - after the "lmtd" expansion above - always
        # has "till date" in the text too).
        date_mode = ("month_last_available", _snapshot_prev_month(today))
    elif (("previous month" in low or "last month" in low) and ("closing" in low or "close" in low)) or re.search(
        r"\btotal of (the )?previous month\b", low
    ):
        # Added 2026-10-05: rows 49/52's "Last Month Closed" cells say "Pick
        # Total of previous month i.e. sum(...)" - a FLOW total over the whole
        # previous calendar month, same meaning as the "closing" wording here,
        # so it resolves through the same full-month range (without this it
        # would fall to the plain "previous month" branch below, a single
        # same-day-of-month lookup).
        # "Add the closing for the previous month. I need sum(Rev) where..."
        # (added for rows 13/14/16's "Last Month Closed" period cells) - unlike
        # the "previous month exit" balance-snapshot pattern above (used for
        # stock/inventory-type rows like Active Tone Base, where only the last
        # day's count matters), a flow/total metric like Revenue or a Count
        # "closing" the previous month means the FULL month's total, so this
        # resolves to the whole previous calendar month as a range (1st
        # through its last day), reusing the same "month_range" filtering
        # branch below rather than a single exact date.
        pm_y, pm_m = _snapshot_prev_month(today)
        last_day_pm = calendar.monthrange(pm_y, pm_m)[1]
        date_mode = ("month_range", (dt.date(pm_y, pm_m, 1), dt.date(pm_y, pm_m, last_day_pm)))
    elif ("last month" in low or "previous month" in low) and "till date" in low and "last date" in low:
        # "Provide the LMTD Last month till date (last date data) and
        # Provide the result as sum(Base Count) where..." (K6, reworded
        # 2026-09-11, one iteration after the "previous calendar month"
        # rewording above) - this LOOKS like the plain LMTD-range phrasing
        # right below, but the "(last date data)" aside changes the meaning
        # for a STOCK/balance metric like Base Count: instead of SUMMING
        # every day's balance across the whole LMTD window (which would be
        # nonsensical for a balance - double/triple counting the same
        # subscribers on different days), it wants the single snapshot AT
        # THE LAST DATE THAT ACTUALLY HAS DATA within that window. This is
        # deliberately more forgiving than the plain single-exact-date
        # "previous month" branch below (used for this same row's sibling
        # cells, e.g. L6, still unchanged) when RBT_Base.csv's date coverage
        # has gaps - see iteration 15/22's notes on the sparse-August-data
        # flicker this was almost certainly written to work around. Checked
        # BEFORE the plain "till date"+"last/previous month" branch (which
        # sums the whole range) since this cell's text is a strict superset
        # of that one's trigger words plus "last date".
        pm_y, pm_m = _snapshot_prev_month(today)
        last_day_pm = calendar.monthrange(pm_y, pm_m)[1]
        end_day = min((today - dt.timedelta(days=1)).day, last_day_pm)
        date_mode = ("month_range_latest", (dt.date(pm_y, pm_m, 1), dt.date(pm_y, pm_m, end_day)))
    elif ("last month" in low or "previous month" in low) and "till date" in low:
        # "LMTD Last month till date report is sum(Rev) similar to 1-7 date,
        # currently i.e MTD 1-7 Sep and similary LMTD will be 1-7Aug" - the
        # LMTD counterpart of the MTD range below: same day-count range (1st
        # through D-1's day-of-month) but in the PREVIOUS month instead of
        # the current one, clipped to that month's last day if it's shorter.
        # Checked before the plain "previous month" (single-date) and plain
        # "till date" (current-month range) branches below since this cell
        # can contain either word ("last month" or "previous month") together
        # with "till date".
        pm_y, pm_m = _snapshot_prev_month(today)
        last_day_pm = calendar.monthrange(pm_y, pm_m)[1]
        end_day = min((today - dt.timedelta(days=1)).day, last_day_pm)
        date_mode = ("month_range", (dt.date(pm_y, pm_m, 1), dt.date(pm_y, pm_m, end_day)))
    elif "previous month" in low:
        pm_y, pm_m = _snapshot_prev_month(today)
        last_day = calendar.monthrange(pm_y, pm_m)[1]
        target_date = dt.date(pm_y, pm_m, min(today.day, last_day))
        date_mode = ("exact", target_date)
    elif "till date" in low:
        # "Pick month till date report is sum(Rev) from 1st to latest date,
        # currently i.e 1-7 Sep and so on" - an MTD range, not a single-date
        # lookup: every date from the 1st of the CURRENT month through D-1
        # (the "latest date" the example refers to), inclusive. If today is
        # itself the 1st, this range is empty (start > end) - correct, since
        # there's no prior day this month yet.
        month_start = dt.date(today.year, today.month, 1)
        date_mode = ("month_range", (month_start, today - dt.timedelta(days=1)))
    elif "d-1" in low or "yesterday" in low:
        date_mode = ("exact", today - dt.timedelta(days=1))
    elif "latest date" in low or "last date" in low:
        # "pick the latest date data only. sum(Unique_MSISDN) where ..."
        # (added iteration 21, for rows 3/4's MTD cells on
        # UniqueUsers_RBTbase.csv / Revenue_Generating_Unique_users.csv) -
        # these are small, occasionally-refreshed snapshot files (currently
        # just one row per service) rather than a rolling daily history, so
        # unlike a "D-1" cell (which targets exactly today-1 and would
        # return 0 if the file hasn't been refreshed that recently), "latest
        # date data only" deliberately means "whichever date is actually the
        # most recent in the (filtered) data" - resolved below, after the
        # where-clause filters are applied, so each service's own latest
        # date is used rather than a single global cutoff. Checked after the
        # "previous month"/"till date"/"d-1" branches so a cell combining
        # "latest date" wording with one of those (e.g. rows 3/4's own LMTD
        # cells, "Pick day from latest date like today is... previous
        # month...") still resolves via the more specific branch instead.
        # **"last date" (no "-est") added iteration 30**: rows 3/4's
        # Yesterday cells were reworded from "pick the D-1 sum(...)" to
        # "pick the Last Date data where sum(...)" - same "whichever date is
        # actually most recent in the filtered data" meaning as "latest
        # date" above, just without the "-est". Kept as a separate OR-arm on
        # this same condition/branch (not a new branch) since the intended
        # resolution is identical - deliberately checked here, after every
        # "previous month"/"till date"/"d-1" branch above, for the same
        # reason "latest date" is.
        date_mode = ("latest_available", None)
    elif "project" in low:
        # "Add the projections for the Current month. I need sum(Rev)
        # where..." (added for rows 13/14/16's "Projected" period cells) - a
        # full-month RUN-RATE projection extrapolated from the actual data
        # available so far this month: sum the same MTD range used for the
        # "till date" cells (1st of the month through D-1), then scale it up
        # by (days in this month / days of data counted so far). This is the
        # standard run-rate forecast and the only projection method implied
        # by the command text (no separate budget/target figure is
        # referenced anywhere in this row), applied uniformly whether the
        # cell aggregates via sum(...) or falls back to a row count.
        month_start = dt.date(today.year, today.month, 1)
        mtd_end = today - dt.timedelta(days=1)
        date_mode = ("month_range", (month_start, mtd_end))
        is_projection = True
    else:
        date_mode = None  # unrecognized period phrasing -> no date filter applied

    m_agg = re.search(r"sum\(([^)]+)\)", text, re.I)
    agg_col = m_agg.group(1).strip() if m_agg else fallback_agg_col

    # The where-clause is usually quoted ( where "A=x & B=y" ) but doesn't
    # have to be ( where A=x and B=y, with no quotes at all) - try quoted
    # first, then fall back to "everything after the last 'where'". Some
    # cells drop the word "where" entirely (e.g. "IVR_Callers.csv: Pick D-1
    # data sum(SUCCESS), servicename=callertunez") - in that case fall back
    # to scanning the WHOLE cell for key=value pairs; things that aren't
    # filters (the CSV filename, "sum(...)", "Pick D-1", etc.) never contain
    # "=" so they're naturally skipped by the comma/and-aware merge below.
    m_where = re.search(r'where\s*"([^"]*)"', text, re.I)
    where_text = m_where.group(1) if m_where else None
    if where_text is None:
        # "everything after the last 'where'" - genuinely the LAST one, not
        # just the first (regex fix, iteration 30): re.search's leftmost-
        # match behavior means a plain `where\s+(.*)$` finds the FIRST
        # "where" and then greedily swallows the rest of the string anyway,
        # so a cell with an EARLIER, incidental "where" before the real
        # where-clause (e.g. "pick the Last Date data where sum(unique_base)
        # where servicename=Lyrics...") had that whole "sum(unique_base)
        # where servicename" glued together as one garbled filter KEY - which
        # then matched no real dataframe column and was silently dropped,
        # so the servicename filter never applied at all. Every prior cell
        # only ever had one "where" in its whole text, so first-vs-last was
        # never a distinction until this new phrasing - explicitly finding
        # the LAST "where" occurrence (not relying on regex greediness) is
        # what the surrounding comment always claimed this did.
        where_positions = [m.end() for m in re.finditer(r"where", text, re.I)]
        if where_positions:
            where_text = text[where_positions[-1]:].strip().rstrip('."\'')
        else:
            where_text = text

    # Clauses are normally separated by "&"/"and" ("A=x & B=y", "A=x and
    # B=y"), but a bare comma is sometimes used as a clause separator too
    # ("bearer_id=USSD, operation=SN,SR,PN and service_id=..."), while that
    # SAME comma character is also how one key's own OR-list is written
    # ("operation=YR,GR,RR"). Splitting on &/and/comma indiscriminately and
    # then walking the pieces - starting a new filter whenever a piece
    # contains "=", otherwise appending it to the current filter's value list
    # - handles both uses of comma correctly without needing to special-case
    # either pattern.
    filters = []
    if where_text:
        cur_key, cur_vals = None, []
        for part in re.split(r"&|\band\b|,", where_text, flags=re.I):
            part = part.strip()
            if not part:
                continue
            if "=" in part:
                if cur_key is not None:
                    filters.append((cur_key, ",".join(cur_vals)))
                k, v = part.split("=", 1)
                cur_key, cur_vals = k.strip(), [v.strip()]
            elif cur_key is not None:
                cur_vals.append(part)
        if cur_key is not None:
            filters.append((cur_key, ",".join(cur_vals)))

    df = _load_snapshot_csv(fname, data_folder, preloaded)
    if df is None or df.empty:
        return 0

    sub = df
    for k, v in filters:
        col = next((c for c in sub.columns if c.strip().lower() == k.lower()), None)
        if col is None:
            continue
        distinct = sub[col].dropna().astype(str).unique().tolist()
        if "," in v:
            # "operation=YR,GR,RR" -> an OR-list, not one exact value
            wanted = [_snapshot_match_one(part, distinct) for part in v.split(",")]
            wanted = [w.lower() for w in wanted if w]
            sub = sub[sub[col].astype(str).str.strip().str.lower().isin(wanted)] if wanted else sub.iloc[0:0]
        else:
            match = _snapshot_match_one(v, distinct)
            sub = sub[sub[col].astype(str).str.strip().str.lower() == match.strip().lower()] if match else sub.iloc[0:0]

    date_col = SNAPSHOT_CSV_DATE_COL.get(fname)
    if date_mode and date_col and date_col in sub.columns:
        if date_mode[0] == "exact":
            sub = sub[sub[date_col].dt.date == date_mode[1]]
        elif date_mode[0] == "month_range":
            start_d, end_d = date_mode[1]
            sub = sub[(sub[date_col].dt.date >= start_d) & (sub[date_col].dt.date <= end_d)]
        elif date_mode[0] == "month_range_latest":
            # Bounded "latest available" - like "latest_available" below, but
            # restricted to a date range first (1st of previous month through
            # the LMTD day-of-month cutoff) instead of searching the whole
            # file, so a stock/balance metric gets the single most-recent
            # snapshot WITHIN that window rather than one from outside it
            # (e.g. today's own data) or a nonsensical sum across the window.
            start_d, end_d = date_mode[1]
            range_sub = sub[(sub[date_col].dt.date >= start_d) & (sub[date_col].dt.date <= end_d)]
            if not range_sub.empty:
                sub = range_sub[range_sub[date_col] == range_sub[date_col].max()]
            else:
                sub = range_sub
        elif date_mode[0] == "latest_available":
            valid_dates = sub[date_col].dropna()
            if not valid_dates.empty:
                sub = sub[sub[date_col] == valid_dates.max()]
        else:
            pm_y, pm_m = date_mode[1]
            month_sub = sub[(sub[date_col].dt.year == pm_y) & (sub[date_col].dt.month == pm_m)]
            if not month_sub.empty:
                sub = month_sub[month_sub[date_col] == month_sub[date_col].max()]
            else:
                sub = month_sub

    if agg_col:
        col = next((c for c in sub.columns if c.strip().lower() == agg_col.strip().lower()), None)
        raw = 0.0 if col is None else float(pd.to_numeric(sub[col], errors="coerce").sum())
    else:
        raw = float(len(sub))

    if is_projection:
        # Scale the MTD-to-date actual up to a full-month run rate: days in
        # this calendar month / days of data counted so far (D-1's
        # day-of-month). If today is the 1st (no prior day this month yet,
        # mtd_end falls in the previous month), there's nothing to run a rate
        # off of - report 0 rather than a divide-by-zero or a nonsensical
        # scale of the previous month's tail.
        days_in_month = calendar.monthrange(today.year, today.month)[1]
        days_elapsed = (today - dt.timedelta(days=1)).day if today.day > 1 else 0
        if days_elapsed <= 0:
            return 0
        raw = raw * (days_in_month / days_elapsed)

    return round(raw, 4) if agg_col else int(round(raw))


_SNAPSHOT_CELL_RE = re.compile(r"\$?([A-Z]{1,2})\$?(\d{1,4})")


def _eval_snapshot_formula(formula, resolve_fn):
    """Evaluate a simple Excel formula (SUM of a range or cell list, plus
    +-*/ between cell refs and numbers) using resolve_fn(col_letter, row) to
    look up each referenced cell's already-resolved value."""
    expr = formula[1:]

    def _expand_sum(m):
        inner = m.group(1)
        if ":" in inner:
            a, b = inner.split(":")
            ma, mb = _SNAPSHOT_CELL_RE.match(a.strip()), _SNAPSHOT_CELL_RE.match(b.strip())
            if not (ma and mb):
                return "0"
            col = ma.group(1)
            r0, r1 = int(ma.group(2)), int(mb.group(2))
            refs = [f"{col}{r}" for r in range(min(r0, r1), max(r0, r1) + 1)]
        else:
            refs = [p.strip() for p in inner.split(",")]
        total = 0.0
        for ref in refs:
            mm = _SNAPSHOT_CELL_RE.match(ref)
            if not mm:
                continue
            v = resolve_fn(mm.group(1), int(mm.group(2)))
            if isinstance(v, (int, float)):
                total += v
        return repr(total)

    expr = re.sub(r"SUM\(([^()]+)\)", _expand_sum, expr, flags=re.I)

    def _sub_ref(m):
        v = resolve_fn(m.group(1), int(m.group(2)))
        return repr(v) if isinstance(v, (int, float)) else "0"

    expr = _SNAPSHOT_CELL_RE.sub(_sub_ref, expr)
    # Excel's "^" means exponentiation ("=100*10^6" -> 100 million), but a raw
    # Python eval() treats "^" as bitwise XOR (100*10^6 -> 1006, not 1e8) -
    # translate before evaluating. Added 2026-09-28: the workbook's new "Opco
    # Base" row (=100*10^6) was the first formula in this file to ever use "^",
    # and was silently misevaluating as 1006 instead of 100,000,000.
    expr = expr.replace("^", "**")
    try:
        return round(float(eval(expr, {"__builtins__": {}}, {})), 4)
    except ZeroDivisionError:
        return "#DIV/0!"
    except Exception:
        return None


def _make_snapshot_resolver(ws_f, ws_v, data_folder, today, preloaded=None):
    cache = {}
    row_agg_cache = {}

    def row_default_agg_col(row):
        """The sum(<col>) another command cell in this same row already
        specifies, if any - used as a fallback for sibling command cells
        that name the same source/filters but skip repeating sum(...)."""
        if row not in row_agg_cache:
            found = None
            for c in range(1, ws_f.max_column + 1):
                raw = ws_f.cell(row=row, column=c).value
                if isinstance(raw, str):
                    m = re.search(r"sum\(([^)]+)\)", raw, re.I)
                    if m:
                        found = m.group(1).strip()
                        break
            row_agg_cache[row] = found
        return row_agg_cache[row]

    def resolve(col_letter, row):
        key = (col_letter, row)
        if key in cache:
            return cache[key]
        cache[key] = 0  # placeholder guards against a formula that cycles back to itself
        c = column_index_from_string(col_letter)
        raw = ws_f.cell(row=row, column=c).value
        if isinstance(raw, str) and raw.startswith("="):
            result = _eval_snapshot_formula(raw, resolve)
        elif isinstance(raw, str):
            cmd_val = _parse_snapshot_command(raw, data_folder, today,
                                               fallback_agg_col=row_default_agg_col(row),
                                               preloaded=preloaded)
            result = cmd_val if cmd_val is not None else ws_v.cell(row=row, column=c).value
        else:
            result = raw
        cache[key] = result
        return result

    resolve.cache = cache
    return resolve


def build_snapshot(path, data_folder=None, preloaded=None):
    """Parses the Snapshot workbook's 'Summary' sheet - a wide KPI matrix with
    5 time-period column groups (Yesterday / MTD / LMTD / Projected / Last
    Month Closed), each split into 4 service sub-columns (Callertunez /
    Lyrics RBT / Callerfeel / Overall), read off the workbook's own merged
    header cells (row 1) and sub-header labels (row 2) so this keeps working
    even if the period/service columns are reordered or renamed later.

    Each cell is resolved with _make_snapshot_resolver(): a plain number
    passes through unchanged; an Excel formula (SUM of a range/list, or
    +-*/ between cells) is evaluated the same way Excel would, using other
    resolved cells; and a natural-language "command" cell (see
    _parse_snapshot_command) is answered by querying the named CSV in
    data_folder directly - so real numbers show up as soon as the user types
    a recognized instruction into a cell, with no re-save-from-Excel step
    needed. Anything else (plain text, an unrecognized command phrasing)
    falls back to Excel's own cached value for that cell. Blank spacer rows
    (no label AND no UoM) are dropped; every other row's order, label, UoM
    and bold styling mirror the workbook exactly.

    Returns None if the workbook isn't present yet, or doesn't have the
    expected 'Summary' sheet - callers should treat that as "no Snapshot data
    yet" rather than a fatal error.
    """
    if not path or not os.path.exists(path):
        return None
    try:
        wb_f = openpyxl.load_workbook(path, data_only=False)
        wb_v = openpyxl.load_workbook(path, data_only=True)
    except Exception as e:
        print(f"  WARNING: could not open Snapshot workbook ({path}): {e}")
        return None
    if "Summary" not in wb_f.sheetnames:
        print(f"  WARNING: Snapshot workbook ({path}) has no 'Summary' sheet")
        return None
    ws_f, ws_v = wb_f["Summary"], wb_v["Summary"]
    data_folder = data_folder or os.path.dirname(path) or "."
    today = dt.datetime.now().date()
    resolve = _make_snapshot_resolver(ws_f, ws_v, data_folder, today, preloaded=preloaded)

    # Period group column ranges, from row 1's merged cells (e.g. C1:F1 = "Yesterday")
    periods = []
    for rng in ws_f.merged_cells.ranges:
        if rng.min_row == 1:
            label = ws_f.cell(row=1, column=rng.min_col).value
            if label:
                periods.append((str(label).strip(), rng.min_col, rng.max_col))
    periods.sort(key=lambda t: t[1])
    if not periods:
        print(f"  WARNING: Snapshot workbook ({path}) has no period header groups in row 1")
        return None

    services_row = [ws_f.cell(row=2, column=c).value for c in range(1, ws_f.max_column + 1)]

    period_cols = []
    for pname, c0, c1 in periods:
        svc_cols = [dict(service=str(services_row[c - 1]).strip() if services_row[c - 1] else "", col=c)
                    for c in range(c0, c1 + 1)]
        period_cols.append(dict(period=pname, services=svc_cols))

    def _num(x):
        return x if isinstance(x, (int, float)) and not isinstance(x, bool) else 0

    growth_periods = [p for p in periods if "growth" in p[0].lower()]
    plain_periods = [p for p in periods if p not in growth_periods]

    rows = []
    for r in range(3, ws_f.max_row + 1):
        label = ws_f.cell(row=r, column=1).value
        uom = ws_f.cell(row=r, column=2).value
        if label is None and uom is None:
            continue  # blank spacer row in the source sheet
        bold = bool(ws_f.cell(row=r, column=1).font.bold)
        vals = {}

        def _process_period(pname, c0, c1, is_growth):
            period_vals = {}
            for c in range(c0, c1 + 1):
                svc = services_row[c - 1]
                col_letter = get_column_letter(c)
                v = resolve(col_letter, r)
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    v = round(v, 4)
                period_vals[svc] = v
            # "Overall" has no command/formula of its own in the workbook
            # (that column is always blank/0 there) - the dashboard instead
            # derives it as Callertunez + Lyrics RBT + Callerfeel for this
            # same period/row, per explicit user request. A non-numeric
            # component (None, "#DIV/0!", blank) counts as 0 so one
            # missing/error service doesn't blank out the whole roll-up.
            # NOT applied to a "growth"-type period (e.g. "MTD Vs LMTD
            # Growth"): those columns hold RATIOS (=G3/O3-1), and summing 3
            # percentages isn't a meaningful "overall" - the workbook's own
            # ratio formula is used instead (by now reading the corrected,
            # poked Overall figures of the plain periods it references,
            # since plain periods are all processed - and poked - first).
            component_svcs = [s for s in period_vals
                               if str(s).strip().lower() in ("callertunez", "lyrics rbt", "callerfeel")]
            overall_svc = next((s for s in period_vals if str(s).strip().lower() == "overall"), None)
            if component_svcs and overall_svc is not None and not is_growth:
                period_vals[overall_svc] = round(sum(_num(period_vals[s]) for s in component_svcs), 4)
                overall_col = next(c for c in range(c0, c1 + 1) if services_row[c - 1] == overall_svc)
                resolve.cache[(get_column_letter(overall_col), r)] = period_vals[overall_svc]
            for svc, v in period_vals.items():
                vals[f"{pname}|{svc}"] = v

        for pname, c0, c1 in plain_periods:
            _process_period(pname, c0, c1, False)
        for pname, c0, c1 in growth_periods:
            _process_period(pname, c0, c1, True)

        rows.append(dict(label=str(label).strip() if label else "",
                          uom=str(uom).strip() if uom else "",
                          bold=bold, vals=vals))

    return dict(periods=period_cols, rows=rows,
                as_of=dt.datetime.now().strftime("%d-%b-%Y"))


def build_mtn_nigeria(budget, mtn_aop=None, achievement_lookups=None):
    """MTN-Nigeria main dashboard (added 2026-09-29; extended 2026-09-29 with
    a "FOR" grouping column) - a single "Opco Budget" table, sourced from
    Budget.csv (OPCO rows) and, as of this extension, Comviva_AOP_NG.csv
    (COMVIVA rows). A brand-new third main dashboard, alongside the existing
    "CRBT + LYRICS" and "CALLERFEEL" nav groups - per the user's own answer
    when this was scoped, it sits as a single flat top-level dashboard
    (not an expandable group) since it's currently just this one table.

    Row layout, per the user's follow-up request (verbatim): add a "FOR"
    column whose value is either OPCO or COMVIVA.
      - FOR=OPCO: "Callertunez Budget" / "Lyrics Budget" / "Callerfeel Budget"
        (each sum(Budget) where servicename=<that opco>, from Budget.csv -
        renamed from "<Opco> Opco Budget" per the user's rename request)
        plus a bold "MTN NIGERIA BUDGET" total row (sum of the three).
      - FOR=COMVIVA: "Callertunez AOP" / "Lyrics AOP" / "Callerfeel AOP"
        (each sum(AOP) where servicename=<that opco>, from the NEW
        Comviva_AOP_NG.csv - a different file from the older Comviva_AOP.csv
        used elsewhere for the existing Yearly Dashboard's ComvivaFY-only
        row) plus a bold "MTN NIGERIA AOP" total row (sum of the three) -
        per the user's own answer, AOP is shown as a RAW USD sum, no
        currency/tax conversion (Comviva_AOP_NG.csv's USD Conversion/Rev
        Share/Tax1/Tax2 columns are not read here).

      - Budget.csv currently only has Callertunez rows, and Comviva_AOP_NG.csv
        only has Callertunez rows too - Lyrics/Callerfeel resolve to 0 for
        both OPCO and COMVIVA until the user adds those rows to the
        respective CSVs; nothing here needs to change when they do - both
        lookups below are already servicename-filtered generically, not
        hardcoded to just one opco's rows.
      - Month columns show the SAME source-CSV figure for every month, past
        or current, with no run-rate/projection arithmetic applied. Unlike
        an actuals row (which accumulates day-by-day and needs a current-
        month run-rate extrapolation, e.g. build_msap_report's "TOTAL
        REVENUE" row), a Budget/AOP figure is already a fixed, forward-
        looking plan number for the whole month - so "current month
        projection" is satisfied simply by showing that same already-full
        number, exactly mirroring how the existing "Budget (In Mn Naira)"
        row in kpi_rows_definition()/build_monthly_and_yearly's own
        budget_lookup already works (no special-casing there either).
      - Date-wise columns have no real per-day source (neither CSV has a
        date column at all) - each day shows a flat daily average (that
        day's calendar month's figure / days in that month), repeated
        across every day in the window - same "Monthly Average + Day-wise"
        convention every other table in this dashboard uses, over the
        trailing RECENT_MONTHS_DAILY calendar months ending TODAY (there's
        no natural transaction date to anchor on here, unlike every other
        dashboard's own source file, so today's real calendar date stands
        in for "max_date").

    Budget values are already expressed in Mn Naira in Budget.csv itself
    (e.g. 817, "1,142") - same convention as the existing Budget row - so no
    /1e6 scaling is applied, just a straight sum + round to 1 decimal place.
    AOP values are raw USD from Comviva_AOP_NG.csv's "AOP" column (e.g.
    "$132,024 " -> 132024.0), same 1-decimal rounding, no scaling either -
    per the user's own formatting request ("Numbers will be in Million and
    one decimal place") applied identically to both groups via fmtMtnBudget
    on the JS side.
    """
    today = dt.datetime.now().date()
    month_abbr_lookup = {abbr: i for i, abbr in enumerate(calendar.month_abbr) if abbr}

    def ym_of(year, month_label):
        abbr = str(month_label).strip()[:3]
        m = month_abbr_lookup.get(abbr)
        return (int(year), m) if m else None

    def ym_pairs_from(df):
        s = set()
        if df is not None and not df.empty:
            for _, r in df.iterrows():
                ym = ym_of(r["Year"], r["Month"])
                if ym:
                    s.add(ym)
        return s

    if budget is None or budget.empty:
        return dict(month_cols=[], growth_col=None, daily_cols=[], rows=[], as_of=today.strftime("%d-%b-%Y"))

    # Budget.csv (and, since this extension, Comviva_AOP_NG.csv) are
    # forward-looking planning files - they already carry figures for months
    # well past today (e.g. Oct'26-Dec'26 while today is still Sep'26).
    # Unlike every other dashboard's month_cols (which naturally ends at
    # "now" because that's the latest data any transactional CSV can have),
    # leaving future months in here would make buildMonthFilter's "recent 3"
    # DEFAULT view show upcoming plan months instead of the current/trailing
    # ones the user actually asked for ("Total for past months and for
    # current month projection") - so future (year, month) pairs are dropped
    # before capping. Full history (including future months, if the user
    # wants to check a plan figure ahead of time) is still one click away
    # via the Months filter's "Select all". The month set is the UNION of
    # both source files (not Budget.csv alone) so an AOP-only month within
    # the current/trailing window is never silently dropped from the table.
    pairs = ym_pairs_from(budget) | ym_pairs_from(mtn_aop)
    current_ym = (today.year, today.month)
    pairs = {ym for ym in pairs if ym <= current_ym}
    months = cap_months(sorted(pairs))
    month_cols = [f"{calendar.month_abbr[m]}'{str(y)[2:]}" for (y, m) in months]

    y0, m0 = month_start_back(today.year, today.month, RECENT_MONTHS_DAILY - 1)
    last_dates = list(pd.date_range(start=dt.date(y0, m0, 1), end=today, freq="D"))
    daily_cols = [ddmy(d) for d in last_dates]

    # OPCO_SCALE (added 2026-09-29; settled on this final split same day
    # per "keep Opco numbers in Millions and Comviva numbers in Absolute") -
    # FOR=OPCO rows (Budget/MTN NIGERIA BUDGET/ACHIEVEMENT) stay in Mn Naira,
    # same as Budget.csv's own native units - no scaling applied to them.
    # FOR=COMVIVA rows are absolute: the AOP rows already are (a raw USD sum,
    # never in millions), and "Comviva Revenue"'s formula multiplies
    # ACHIEVEMENT's Mn value by OPCO_SCALE at the point of calculation only
    # (see comviva_revenue_val's call sites below) - so its own OUTPUT is
    # absolute USD even though the ACHIEVEMENT row it reads from displays in
    # Mn. Nothing in this dashboard's own row dicts is scaled in place
    # anymore; OPCO_SCALE is applied inline, just where COMVIVA needs it.
    OPCO_SCALE = 1_000_000.0

    def budget_lookup_for(svc):
        sub = budget[budget["servicename"].astype(str).str.strip().str.lower() == svc.strip().lower()]
        if sub.empty:
            return {}
        return sub.groupby(sub["Month"].astype(str).str.strip())["Budget"].sum().to_dict()

    def aop_lookup_for(svc):
        if mtn_aop is None or mtn_aop.empty:
            return {}
        sub = mtn_aop[mtn_aop["servicename"].astype(str).str.strip().str.lower() == svc.strip().lower()]
        if sub.empty:
            return {}
        return sub.groupby(sub["Month"].astype(str).str.strip())["AOP"].sum().to_dict()

    def metric_row(label, for_grp, svc, lookup_fn):
        lookup = lookup_fn(svc)
        row = dict(label=label, for_grp=for_grp, month_vals={}, daily={})
        for key in month_cols:
            row["month_vals"][key] = round(float(lookup.get(key, 0) or 0), 1)
        for dte in last_dates:
            key = f"{calendar.month_abbr[dte.month]}'{str(dte.year)[2:]}"
            dim = days_in_month(dte.year, dte.month)
            row["daily"][ddmy(dte)] = round(safe_div(float(lookup.get(key, 0) or 0), dim), 1)
        return row

    services = [("Callertunez Budget", "Callertunez"),
                ("Lyrics Budget", "Lyrics"),
                ("Callerfeel Budget", "Callerfeel")]
    opco_rows = [metric_row(label, "OPCO", svc, budget_lookup_for) for label, svc in services]

    aop_services = [("Callertunez AOP", "Callertunez"),
                    ("Lyrics AOP", "Lyrics"),
                    ("Callerfeel AOP", "Callerfeel")]
    aop_rows = [metric_row(label, "COMVIVA", svc, aop_lookup_for) for label, svc in aop_services]

    budget_total = dict(label="MTN NIGERIA BUDGET", for_grp="OPCO", month_vals={}, daily={}, bold=True)
    for key in month_cols:
        budget_total["month_vals"][key] = round(sum(r["month_vals"].get(key, 0) for r in opco_rows), 1)
    for dk in daily_cols:
        budget_total["daily"][dk] = round(sum(r["daily"].get(dk, 0) for r in opco_rows), 1)

    aop_total = dict(label="MTN NIGERIA AOP", for_grp="COMVIVA", month_vals={}, daily={}, bold=True)
    for key in month_cols:
        aop_total["month_vals"][key] = round(sum(r["month_vals"].get(key, 0) for r in aop_rows), 1)
    for dk in daily_cols:
        aop_total["daily"][dk] = round(sum(r["daily"].get(dk, 0) for r in aop_rows), 1)

    # ACHIEVEMENT row (added 2026-09-29, follow-up request): FOR=OPCO, sits
    # directly below MTN NIGERIA BUDGET. Sum of 3 cross-dashboard figures
    # passed in via achievement_lookups (each already a {month_label: value}
    # dict, in Mn Naira, built in main() from the ALREADY-COMPUTED Monthly
    # Summary/MSAP Report rows - see main()'s own comment for exactly which
    # rows and why). Month columns show that same sum as-is (both source
    # rows are already actual-to-date + projected-for-current-month figures,
    # nothing further to project here); date-wise columns use the same flat
    # daily-average convention (that month's combined figure / days in
    # month) as every other row in this table, since neither source row has
    # real day-level granularity of its own in this context.
    def achievement_row(label, for_grp, lookups):
        combined = {}
        for lk in lookups:
            for k, v in (lk or {}).items():
                combined[k] = combined.get(k, 0) + (v or 0)
        row = dict(label=label, for_grp=for_grp, month_vals={}, daily={})
        for key in month_cols:
            row["month_vals"][key] = round(float(combined.get(key, 0) or 0), 1)
        for dte in last_dates:
            key = f"{calendar.month_abbr[dte.month]}'{str(dte.year)[2:]}"
            dim = days_in_month(dte.year, dte.month)
            row["daily"][ddmy(dte)] = round(safe_div(float(combined.get(key, 0) or 0), dim), 1)
        return row

    al = achievement_lookups or {}
    achievement = achievement_row("ACHIEVEMENT", "OPCO",
                                   [al.get("Callertunez", {}), al.get("Lyrics", {}), al.get("Callerfeel", {})])

    # Comviva Revenue row (added 2026-09-29, follow-up request; formula
    # UPDATED 2026-09-30, follow-up request) - sits under COMVIVA, formula:
    # ((OPCO ACHIEVEMENT * INR * USD_Conversion) / Tax1 * Tax2) * RevShare,
    # with INR/USD_Conversion/Tax1/Tax2/RevShare read from Comviva_AOP_NG.csv
    # per month (the same file the AOP rows above read; RevShare already
    # converted from "19%" text to the 0.19 fraction at load time - see
    # load_all()). The file currently only has Callertunez rows, so there's
    # exactly one factor set per month right now; if Lyrics/Callerfeel rows
    # are added for the same month later with different factors, their mean
    # is used per month (a defensible default until the user says otherwise
    # - the formula as given only has room for ONE conversion/tax/revshare
    # set per month, applied against the whole combined ACHIEVEMENT figure,
    # not a per-opco breakdown).
    if mtn_aop is not None and not mtn_aop.empty:
        _factor_cols = ["INR", "USD_Conversion", "Tax1", "Tax2", "RevShare"]
        factor_lookup = mtn_aop.groupby(mtn_aop["Month"].astype(str).str.strip())[_factor_cols].mean().to_dict(orient="index")
    else:
        factor_lookup = {}

    def comviva_revenue_val(ach_val, key):
        f = factor_lookup.get(key, {})
        inr = f.get("INR", 0) or 0
        usd_conv = f.get("USD_Conversion", 0) or 0
        tax1 = f.get("Tax1", 0) or 0
        tax2 = f.get("Tax2", 0) or 0
        revshare = f.get("RevShare", 0) or 0
        return safe_div(ach_val * inr * usd_conv, tax1) * tax2 * revshare

    # Invoiced override (added 2026-09-29, follow-up request): Comviva_AOP_NG
    # .csv's "Invoiced" column, when populated for a given month, is used
    # AS-IS for Comviva Revenue instead of the formula above; only when that
    # cell is null/blank does the formula run. mtn_aop["Invoiced"] was loaded
    # with NaN preserved for blank cells (not to_num()'s usual fillna(0)) so
    # "no invoiced figure yet" is never confused with "invoiced figure is
    # genuinely zero". Currently one Callertunez row per month, so a plain
    # per-month lookup is unambiguous; if multiple servicename rows for the
    # same month ever carry an Invoiced figure, their sum is used (matching
    # how every other per-month lookup in this function already aggregates
    # across servicename rows for the same month).
    if mtn_aop is not None and not mtn_aop.empty and "Invoiced" in mtn_aop.columns:
        invoiced_lookup = {
            month_label: float(sub["Invoiced"].dropna().sum())
            for month_label, sub in mtn_aop.groupby(mtn_aop["Month"].astype(str).str.strip())
            if sub["Invoiced"].notna().any()
        }
    else:
        invoiced_lookup = {}

    # Comviva Revenue is Absolute USD regardless of whether it came from an
    # Invoiced figure or the formula, and regardless of the fact that
    # ACHIEVEMENT itself displays in Mn Naira (per the user's own "keep Opco
    # numbers in Millions and Comviva numbers in Absolute" request) - so the
    # formula path multiplies ACHIEVEMENT's Mn value by OPCO_SCALE here,
    # purely for this calculation, without mutating the displayed
    # `achievement` row.
    comviva_revenue = dict(label="Comviva Revenue", for_grp="COMVIVA", month_vals={}, daily={}, invoiced_keys=[])
    _invoiced_keys = set()
    for key in month_cols:
        if key in invoiced_lookup:
            comviva_revenue["month_vals"][key] = round(invoiced_lookup[key], 1)
            _invoiced_keys.add(key)
        else:
            ach_val = (achievement["month_vals"].get(key, 0) or 0) * OPCO_SCALE
            comviva_revenue["month_vals"][key] = round(comviva_revenue_val(ach_val, key), 1)
    for dte in last_dates:
        key = f"{calendar.month_abbr[dte.month]}'{str(dte.year)[2:]}"
        dim = days_in_month(dte.year, dte.month)
        dkey = ddmy(dte)
        if key in invoiced_lookup:
            comviva_revenue["daily"][dkey] = round(safe_div(invoiced_lookup[key], dim), 1)
            _invoiced_keys.add(dkey)
        else:
            ach_val = (achievement["month_vals"].get(key, 0) or 0) * OPCO_SCALE
            comviva_revenue["daily"][dkey] = round(safe_div(comviva_revenue_val(ach_val, key), dim), 1)
    comviva_revenue["invoiced_keys"] = sorted(_invoiced_keys)

    # AOP Ach % (added 2026-09-30, follow-up request: "in all 3 add one more
    # row i.e. AOP Ach % ... = Comviva Revenue/MTN NIGERIA AOP under COMVIVA")
    # - sits under COMVIVA, below Comviva Revenue. Stored as a pre-formatted
    # "NN%" string per-cell (same convention already used elsewhere in this
    # file for percentage rows, e.g. budget_ach_pct above) so fmtMtnBudget's
    # existing `typeof v === 'string' ? v : ...` passthrough renders it with
    # no further frontend changes needed. `pct_str` is defined once here and
    # reused unchanged by year_table()/quarter_table() below (both are
    # nested functions in this same scope, called after this point, so the
    # closure sees it).
    def pct_str(num, den):
        return f"{round(safe_div(num, den) * 100, 0):.0f}%" if den else "0%"

    aop_ach_pct = dict(label="AOP Ach %", for_grp="COMVIVA", month_vals={}, daily={})
    for key in month_cols:
        aop_ach_pct["month_vals"][key] = pct_str(comviva_revenue["month_vals"].get(key, 0), aop_total["month_vals"].get(key, 0))
    for dte in last_dates:
        dkey = ddmy(dte)
        aop_ach_pct["daily"][dkey] = pct_str(comviva_revenue["daily"].get(dkey, 0), aop_total["daily"].get(dkey, 0))

    rows = opco_rows + [budget_total, achievement] + aop_rows + [aop_total, comviva_revenue, aop_ach_pct]

    # Yearly view (added 2026-09-29, follow-up request; extended same day
    # with the FOR/OPCO-COMVIVA split): OpcoYear (plain calendar year) +
    # ComvivaFY (Apr-Mar fiscal year, labelled FY'YY) sub-tabs with an
    # expandable year-column drill-down to months - the exact same
    # OpcoYear/ComvivaFY split and +/- year-column mechanism as the existing
    # Yearly Dashboard (see build_year_table()/build_monthly_and_yearly()
    # above and renderYearly() in dashboard_template.html), just rebuilt
    # here for this dashboard's own rows rather than reusing that function
    # directly - this dashboard's rows are a flat label (no base/values/
    # optype triple) and its sources are Budget.csv/Comviva_AOP_NG.csv
    # (already Year/Month, not a per-transaction date), so the grouping
    # logic is simpler than build_year_table's.
    #
    # Unlike month_cols above (deliberately capped to <= the current month so
    # the Months filter's default view doesn't show future planning months),
    # the yearly rollup uses the FULL uncapped month range across BOTH source
    # files - a "Year2026"/"FY'26" total is inherently a whole-year concept,
    # and both CSVs already have real figures for the rest of their own
    # current year (e.g. Budget.csv's Oct'26-Dec'26, Comviva_AOP_NG.csv's
    # Jan'27-Mar'27) - same as build_year_table's own "NOTE: iterates the
    # FULL (uncapped) all_months range" comment. Using the union (not just
    # Budget.csv's own range) means a year that only Comviva_AOP_NG.csv has
    # data for (e.g. FY'27, Jan-Mar'27) still gets its own year column
    # instead of being silently dropped.
    all_pairs = sorted(ym_pairs_from(budget) | ym_pairs_from(mtn_aop))

    # ACHIEVEMENT/Comviva Revenue full-history lookups (added 2026-09-29,
    # follow-up request: "please use the same rows, formula in yearly
    # dashboard as well") - achievement_lookups' 3 dicts (Callertunez/Lyrics
    # Rev Ach (Projected), Callerfeel TOTAL REVENUE (Mn Naira)) already carry
    # the FULL month history, not just the capped month_cols range (both
    # source dashboards compute those specific rows over their own full
    # all_months/months range - see main()'s own comment on why reusing them
    # is safe) - so these two helpers just replay the exact same per-month
    # math the capped `achievement`/`comviva_revenue` rows above use,
    # evaluated over every (y, m) in all_pairs instead of just month_cols,
    # for the year_table() rollup below. Rounding order (round the raw Mn
    # sum, then scale it to absolute only for the Comviva Revenue formula
    # path) mirrors achievement_row()/comviva_revenue_val()'s own capped
    # calculation exactly, so any month present in both the capped monthly
    # table and this full-history one reads byte-identical.
    def achievement_month_detail():
        """Mn Naira (matches the displayed ACHIEVEMENT row's own units, per
        the user's "keep Opco numbers in Millions" request) - NOT scaled to
        absolute here; comviva_revenue_month_detail() below applies
        OPCO_SCALE itself, only for its own formula-path calculation."""
        out = {}
        for (y, m) in all_pairs:
            mlabel = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            total = sum((lk.get(mlabel, 0) or 0) for lk in
                        (al.get("Callertunez", {}), al.get("Lyrics", {}), al.get("Callerfeel", {})))
            out[mlabel] = round(total, 1)
        return out

    achievement_full = achievement_month_detail()

    def comviva_revenue_month_detail():
        """Full-history {month_label: value} for Comviva Revenue, Invoiced-
        first same as the capped monthly row above - returns (values, set of
        month labels sourced from Invoiced rather than the formula)."""
        out = {}
        invoiced_months = set()
        for mlabel, ach_mn in achievement_full.items():
            if mlabel in invoiced_lookup:
                out[mlabel] = round(invoiced_lookup[mlabel], 1)
                invoiced_months.add(mlabel)
            else:
                out[mlabel] = round(comviva_revenue_val(ach_mn * OPCO_SCALE, mlabel), 1)
        return out, invoiced_months

    comviva_revenue_full, comviva_revenue_invoiced_months = comviva_revenue_month_detail()

    def year_table(year_key_fn, year_label_fn):
        year_month_map = {}
        for (y, m) in all_pairs:
            ylabel = year_label_fn(year_key_fn(dt.date(y, m, 1)))
            mlabel = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            year_month_map.setdefault(ylabel, []).append(mlabel)
        year_cols = list(year_month_map.keys())  # all_pairs is already chronological, so insertion order = year order

        def row_for(label, for_grp, svc, lookup_fn):
            lookup = lookup_fn(svc)
            year_vals = {yl: 0 for yl in year_cols}
            month_detail = {}
            for (y, m) in all_pairs:
                mlabel = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
                ylabel = year_label_fn(year_key_fn(dt.date(y, m, 1)))
                val = round(float(lookup.get(mlabel, 0) or 0), 1)
                month_detail[mlabel] = val
                year_vals[ylabel] = round(year_vals[ylabel] + val, 1)
            return dict(label=label, for_grp=for_grp, year_vals=year_vals, month_detail=month_detail)

        yr_opco_rows = [row_for(label, "OPCO", svc, budget_lookup_for) for label, svc in services]
        yr_aop_rows = [row_for(label, "COMVIVA", svc, aop_lookup_for) for label, svc in aop_services]

        yr_budget_total = dict(label="MTN NIGERIA BUDGET", for_grp="OPCO", bold=True, year_vals={}, month_detail={})
        for yl in year_cols:
            yr_budget_total["year_vals"][yl] = round(sum(r["year_vals"].get(yl, 0) for r in yr_opco_rows), 1)
        all_mlabels = {ml for mls in year_month_map.values() for ml in mls}
        for ml in all_mlabels:
            yr_budget_total["month_detail"][ml] = round(sum(r["month_detail"].get(ml, 0) for r in yr_opco_rows), 1)

        yr_aop_total = dict(label="MTN NIGERIA AOP", for_grp="COMVIVA", bold=True, year_vals={}, month_detail={})
        for yl in year_cols:
            yr_aop_total["year_vals"][yl] = round(sum(r["year_vals"].get(yl, 0) for r in yr_aop_rows), 1)
        for ml in all_mlabels:
            yr_aop_total["month_detail"][ml] = round(sum(r["month_detail"].get(ml, 0) for r in yr_aop_rows), 1)

        # ACHIEVEMENT (FOR=OPCO, below MTN NIGERIA BUDGET) and Comviva
        # Revenue (FOR=COMVIVA, below MTN NIGERIA AOP) - same two rows, same
        # formulas as the capped monthly table above, just rolled up into
        # this view's own year_cols/year_month_map via achievement_full/
        # comviva_revenue_full (already computed over the FULL all_pairs
        # range, shared unchanged between the OpcoYear and ComvivaFY calls).
        yr_achievement = dict(label="ACHIEVEMENT", for_grp="OPCO", year_vals={yl: 0 for yl in year_cols}, month_detail={})
        for (y, m) in all_pairs:
            mlabel = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            ylabel = year_label_fn(year_key_fn(dt.date(y, m, 1)))
            val = achievement_full.get(mlabel, 0)
            yr_achievement["month_detail"][mlabel] = val
            yr_achievement["year_vals"][ylabel] = round(yr_achievement["year_vals"][ylabel] + val, 1)

        # Invoiced highlighting (added 2026-09-29): a month cell is marked
        # invoiced when comviva_revenue_month_detail() sourced it from
        # Comviva_AOP_NG.csv's "Invoiced" column rather than the formula. A
        # collapsed YEAR cell is marked invoiced only when EVERY month
        # rolling into it was invoiced-sourced - a year that mixes real
        # Invoiced figures with formula-computed ones has no single honest
        # answer for its own total, so that ambiguity is left to the
        # expanded month-wise drill-down (whose own cells are always
        # individually marked correctly) rather than guessed at collapsed.
        yr_comviva_revenue = dict(label="Comviva Revenue", for_grp="COMVIVA", year_vals={yl: 0 for yl in year_cols}, month_detail={})
        _yr_cr_invoiced = set(m for m in comviva_revenue_invoiced_months)
        _year_month_counts = {yl: 0 for yl in year_cols}
        _year_invoiced_counts = {yl: 0 for yl in year_cols}
        for (y, m) in all_pairs:
            mlabel = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            ylabel = year_label_fn(year_key_fn(dt.date(y, m, 1)))
            val = comviva_revenue_full.get(mlabel, 0)
            yr_comviva_revenue["month_detail"][mlabel] = val
            yr_comviva_revenue["year_vals"][ylabel] = round(yr_comviva_revenue["year_vals"][ylabel] + val, 1)
            _year_month_counts[ylabel] += 1
            if mlabel in comviva_revenue_invoiced_months:
                _year_invoiced_counts[ylabel] += 1
        for yl in year_cols:
            if _year_month_counts[yl] and _year_invoiced_counts[yl] == _year_month_counts[yl]:
                _yr_cr_invoiced.add(yl)
        yr_comviva_revenue["invoiced_keys"] = sorted(_yr_cr_invoiced)

        # AOP Ach % (added 2026-09-30, follow-up request) - same
        # Comviva Revenue / MTN NIGERIA AOP ratio as the monthly table
        # above, rolled up to this view's own year_vals/month_detail shape.
        yr_aop_ach_pct = dict(label="AOP Ach %", for_grp="COMVIVA", year_vals={}, month_detail={})
        for yl in year_cols:
            yr_aop_ach_pct["year_vals"][yl] = pct_str(yr_comviva_revenue["year_vals"].get(yl, 0), yr_aop_total["year_vals"].get(yl, 0))
        for ml in all_mlabels:
            yr_aop_ach_pct["month_detail"][ml] = pct_str(yr_comviva_revenue["month_detail"].get(ml, 0), yr_aop_total["month_detail"].get(ml, 0))

        return dict(year_cols=year_cols, year_month_map=year_month_map,
                    rows=yr_opco_rows + [yr_budget_total, yr_achievement] + yr_aop_rows + [yr_aop_total, yr_comviva_revenue, yr_aop_ach_pct])

    opco_year = year_table(lambda d: d.year, lambda yk: f"Year{yk}")
    comviva_fy = year_table(lambda d: d.year + 1 if d.month >= 4 else d.year, lambda yk: f"FY'{str(yk)[2:]}")

    # Quarterly Dashboard (added 2026-09-30, follow-up request: "add one more
    # dashboard which is Quarterly ... which can only have Comviva rows and
    # Year header options will be there") - COMVIVA-only (Callertunez/Lyrics/
    # Callerfeel AOP + MTN NIGERIA AOP + Comviva Revenue; deliberately no
    # OPCO Budget/ACHIEVEMENT rows), rolled up to fiscal quarters per the
    # user's own definition (Q1=Apr-Jun, Q2=Jul-Sep, Q3=Oct-Dec, Q4=Jan-Mar)
    # under the SAME Apr-start fiscal year already used by ComvivaFY above
    # (year_key_fn/year_label_fn reused unchanged) - so a quarter's "Year"
    # header is the same FY'YY label ComvivaFY already shows. Reuses the
    # exact same +/- Year-header expand/collapse mechanism as OpcoYear/
    # ComvivaFY (year_month_map -> the frontend's yearMonths prop is generic
    # over how many sub-columns sit under each year, 12 months or 4
    # quarters), just handing it quarter labels instead of month labels.
    _quarter_of_month = {4: 1, 5: 1, 6: 1, 7: 2, 8: 2, 9: 2,
                          10: 3, 11: 3, 12: 3, 1: 4, 2: 4, 3: 4}

    def quarter_table(year_key_fn, year_label_fn):
        def qlabel_of(y, m):
            ylabel = year_label_fn(year_key_fn(dt.date(y, m, 1)))
            return f"Q{_quarter_of_month[m]} {ylabel}", ylabel

        year_quarter_map = {}
        for (y, m) in all_pairs:
            qlabel, ylabel = qlabel_of(y, m)
            lst = year_quarter_map.setdefault(ylabel, [])
            if qlabel not in lst:
                lst.append(qlabel)
        year_cols = list(year_quarter_map.keys())

        def row_for(label, for_grp, svc, lookup_fn):
            lookup = lookup_fn(svc)
            year_vals = {yl: 0 for yl in year_cols}
            quarter_detail = {}
            for (y, m) in all_pairs:
                mlabel = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
                qlabel, ylabel = qlabel_of(y, m)
                val = round(float(lookup.get(mlabel, 0) or 0), 1)
                year_vals[ylabel] = round(year_vals[ylabel] + val, 1)
                quarter_detail[qlabel] = round(quarter_detail.get(qlabel, 0) + val, 1)
            return dict(label=label, for_grp=for_grp, year_vals=year_vals, month_detail=quarter_detail)

        q_aop_rows = [row_for(label, "COMVIVA", svc, aop_lookup_for) for label, svc in aop_services]

        q_aop_total = dict(label="MTN NIGERIA AOP", for_grp="COMVIVA", bold=True,
                            year_vals={yl: 0 for yl in year_cols}, month_detail={})
        for yl in year_cols:
            q_aop_total["year_vals"][yl] = round(sum(r["year_vals"].get(yl, 0) for r in q_aop_rows), 1)
        all_qlabels = {ql for qls in year_quarter_map.values() for ql in qls}
        for ql in all_qlabels:
            q_aop_total["month_detail"][ql] = round(sum(r["month_detail"].get(ql, 0) for r in q_aop_rows), 1)

        # Comviva Revenue, same Invoiced-first full-history values as
        # OpcoYear/ComvivaFY's own yr_comviva_revenue above, just rolled up
        # to quarters instead of months - and the SAME "only mark a
        # collapsed cell as invoiced if every month rolling into it was
        # invoiced-sourced" rule, applied at both the quarter level and the
        # year level (a quarter can be fully invoiced while its year isn't,
        # if a sibling quarter in that same year still has a formula-derived
        # month).
        q_comviva_revenue = dict(label="Comviva Revenue", for_grp="COMVIVA",
                                  year_vals={yl: 0 for yl in year_cols}, month_detail={})
        _q_invoiced = set()
        _quarter_month_counts, _quarter_invoiced_counts = {}, {}
        _year_month_counts = {yl: 0 for yl in year_cols}
        _year_invoiced_counts = {yl: 0 for yl in year_cols}
        for (y, m) in all_pairs:
            mlabel = f"{calendar.month_abbr[m]}'{str(y)[2:]}"
            qlabel, ylabel = qlabel_of(y, m)
            val = comviva_revenue_full.get(mlabel, 0)
            q_comviva_revenue["year_vals"][ylabel] = round(q_comviva_revenue["year_vals"][ylabel] + val, 1)
            q_comviva_revenue["month_detail"][qlabel] = round(q_comviva_revenue["month_detail"].get(qlabel, 0) + val, 1)
            _quarter_month_counts[qlabel] = _quarter_month_counts.get(qlabel, 0) + 1
            _year_month_counts[ylabel] += 1
            if mlabel in comviva_revenue_invoiced_months:
                _quarter_invoiced_counts[qlabel] = _quarter_invoiced_counts.get(qlabel, 0) + 1
                _year_invoiced_counts[ylabel] += 1
        for ql, cnt in _quarter_month_counts.items():
            if cnt and _quarter_invoiced_counts.get(ql, 0) == cnt:
                _q_invoiced.add(ql)
        for yl in year_cols:
            if _year_month_counts[yl] and _year_invoiced_counts[yl] == _year_month_counts[yl]:
                _q_invoiced.add(yl)
        q_comviva_revenue["invoiced_keys"] = sorted(_q_invoiced)

        # AOP Ach % (added 2026-09-30, follow-up request) - same
        # Comviva Revenue / MTN NIGERIA AOP ratio, rolled up to quarters.
        q_aop_ach_pct = dict(label="AOP Ach %", for_grp="COMVIVA", year_vals={}, month_detail={})
        for yl in year_cols:
            q_aop_ach_pct["year_vals"][yl] = pct_str(q_comviva_revenue["year_vals"].get(yl, 0), q_aop_total["year_vals"].get(yl, 0))
        for ql in all_qlabels:
            q_aop_ach_pct["month_detail"][ql] = pct_str(q_comviva_revenue["month_detail"].get(ql, 0), q_aop_total["month_detail"].get(ql, 0))

        return dict(year_cols=year_cols, year_month_map=year_quarter_map,
                    rows=q_aop_rows + [q_aop_total, q_comviva_revenue, q_aop_ach_pct])

    quarterly = quarter_table(lambda d: d.year + 1 if d.month >= 4 else d.year, lambda yk: f"FY'{str(yk)[2:]}")

    return dict(month_cols=month_cols, growth_col=None, daily_cols=daily_cols,
                rows=rows, as_of=today.strftime("%d-%b-%Y"),
                yearly=dict(OpcoYear=opco_year, ComvivaFY=comviva_fy, Quarterly=quarterly))

def load_initiatives(folder):
    """Initiative_Timeline.xlsx (added 2026-10-18): one row per launched
    initiative - Launch Date, Initiative name, Impacted Interface, servicename
    (Callertunez / Lyrics / Callerfeel), Month (e.g. "Jul'25"). Passed through
    to the front end as DATA.initiatives (date as YYYY-MM-DD) so the
    Analytics charts can list initiatives per day (hover) / per month (above
    the towers), filtered by Service Name. Missing file -> empty list."""
    path = os.path.join(folder, "Initiative_Timeline.xlsx")
    cache_path = os.path.join(folder, "Initiative_Timeline_cache.json")
    if not os.path.exists(path):
        print("  Initiatives: Initiative_Timeline.xlsx not found - no initiative overlays.")
        return []
    out = []
    try:
        # Read a temp COPY of the workbook (a few retries): if Excel/OneDrive has
        # the original open or locked while the dashboards run, the copy is
        # usually still readable. (2026-11-05: a run came out with 0 initiatives.)
        import shutil, tempfile, time as _time
        wb, last_err = None, None
        for attempt in range(3):
            try:
                tmp_xlsx = os.path.join(tempfile.gettempdir(), "Initiative_Timeline_copy.xlsx")
                shutil.copyfile(path, tmp_xlsx)
                wb = openpyxl.load_workbook(tmp_xlsx, data_only=True)
                break
            except Exception as e_:
                last_err = e_
                _time.sleep(1.5)
        if wb is None:
            raise last_err
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return []
        hdr = [str(h).strip().lower() if h is not None else "" for h in rows[0]]
        def col(*names):
            for n in names:
                if n in hdr:
                    return hdr.index(n)
            return None
        c_date, c_name = col("launch date"), col("initiative name", "initiative")
        c_if, c_svc, c_mon = col("impacted interface", "interface"), col("servicename", "service name"), col("month")
        for r in rows[1:]:
            if c_date is None or c_name is None or r[c_date] is None or r[c_name] is None:
                continue
            d = r[c_date]
            if isinstance(d, str):
                d = pd.to_datetime(d, errors="coerce", dayfirst=True)
            if d is None or pd.isna(d):
                continue
            d = pd.Timestamp(d)
            month = str(r[c_mon]).strip() if c_mon is not None and r[c_mon] else f"{calendar.month_abbr[d.month]}'{str(d.year)[2:]}"
            out.append(dict(date=d.strftime("%Y-%m-%d"), name=str(r[c_name]).strip(),
                            interface=(str(r[c_if]).strip() if c_if is not None and r[c_if] else ""),
                            service=(str(r[c_svc]).strip() if c_svc is not None and r[c_svc] else ""),
                            month=month))
    except Exception as e:
        print(f"  WARNING: could not read Initiative_Timeline.xlsx ({e}) - is it open/locked in Excel?")
        # fall back to the last successfully-read copy so the charts keep their initiatives
        try:
            with open(cache_path, encoding="utf-8") as f_:
                cached = json.load(f_)
            print(f"  Initiatives: using the last good copy ({len(cached)} initiatives) from Initiative_Timeline_cache.json")
            return cached
        except Exception:
            return []
    out.sort(key=lambda x: (x["date"], x["name"]))
    print(f"  Initiatives: loaded {len(out)} from Initiative_Timeline.xlsx")
    if out:
        try:
            with open(cache_path, "w", encoding="utf-8") as f_:
                json.dump(out, f_)
        except Exception:
            pass
    return out


def write_history_backup(d, out_folder):
    """Dashboard_History_Backup.xlsx (2026-12-02): the older data that was trimmed out of the dashboard.
    DOI_Interface: every date older than the last DOI_DAILY_DAYS days (whole CSV history, All services).
    IN_Hourly: every date older than the last DAY_CAP days. Never allowed to break the main run."""
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "DOI_Interface"
        full = build_doi_interface(d["doi_interface"], full_history=True)
        cols = full.get("daily_cols") or []
        older = cols[:-DOI_DAILY_DAYS] if len(cols) > DOI_DAILY_DAYS else []
        ws.append(["Interface", "Metric"] + older)
        for r in full.get("rows", []):
            ws.append([r.get("bearer_id"), r.get("values")] + [r["daily"].get(c) for c in older])
        ws.freeze_panes = "C2"
        ws.cell(row=len(full.get("rows", [])) + 3, column=1,
                value=f"Dates older than the last {DOI_DAILY_DAYS} days (dashboard keeps only the latest {DOI_DAILY_DAYS}). All services combined.")

        ws2 = wb.create_sheet("IN_Hourly")
        ih = d["in_hourly"]
        ws2.append(["Date", "Hour", "Result", "Subs Charge", "Count"])
        if not ih.empty:
            dates = sorted(ih["Date1"].dt.normalize().unique())
            old_dates = set(dates[:-DAY_CAP]) if len(dates) > DAY_CAP else set()
            if old_dates:
                sub = ih[ih["Date1"].dt.normalize().isin(old_dates)].copy()
                sub["_d"] = sub["Date1"].dt.normalize()
                g = sub.groupby(["_d", "date2", "result", "subs_charge"])["count"].sum().reset_index()
                for _, r in g.iterrows():
                    ws2.append([ddmy(r["_d"]), int(r["date2"]), str(r["result"]), int(r["subs_charge"]), int(r["count"])])
            else:
                ws2.append([f"No data older than the last {DAY_CAP} days exists in IN_REPORT_Hourly.csv"])
        path = os.path.join(out_folder, "Dashboard_History_Backup.xlsx")
        wb.save(path)
        print(f"Wrote {path} (DOI_Interface: {len(older)} older date(s); IN_Hourly sheet)")
    except Exception as e:
        print(f"  WARNING: could not write Dashboard_History_Backup.xlsx: {e}")


def main():
    data_folder = sys.argv[1] if len(sys.argv) > 1 else "."
    out_folder = sys.argv[2] if len(sys.argv) > 2 else data_folder

    print(f"Reading source CSVs from: {data_folder}")
    d = load_all(data_folder)
    hist = d["hist"]

    if not SNAPSHOT_ENABLED:
        print("Snapshot dashboard: SKIPPED (SNAPSHOT_ENABLED = False) - MTNNG_Snapshot_Format.xlsx commands not run.")
        snapshot = None
    else:
      print("Building Snapshot dashboard (from MTNNG_Snapshot_Format.xlsx, if present)...")
    # Command cells referencing Hist_Data_MTN_NG.csv reuse the SAME cleaned
    # `hist` dataframe every other dashboard uses (Rev already fixed up,
    # Base Type/servicename already mapped, 17081/17082 already dropped) -
    # not a second, uncleaned read of the raw CSV - so their numbers agree
    # with the rest of the dashboard. RBT_Base.csv commands still read the
    # CSV fresh (already validated against it directly).
      snapshot = build_snapshot(os.path.join(data_folder, SNAPSHOT_FILE), data_folder,
                                preloaded={"Hist_Data_MTN_NG.csv": hist,
                                           "Callerfeel_Reports_Base.csv": d["cf_base"],
                                           # Added 2026-09-28 alongside the new
                                           # SNAPSHOT_CSV_DATE_COL entry above -
                                           # reuse the same cleaned hist_cf
                                           # dataframe CALLERFEEL Monthly
                                           # Summary/Interface Dashboard already
                                           # use, not a second uncleaned read.
                                           "Callerfeel_Hist_Data_Report.csv": d["hist_cf"],
                                           # Added 2026-09-28 alongside the new
                                           # SNAPSHOT_CSV_DATE_COL entry above -
                                           # reuse the same cleaned msap
                                           # dataframe the CALLERFEEL MSAP
                                           # Report/Box/PricePoint dashboards
                                           # already use, not a second raw
                                           # CSV read.
                                           "Callerfeel_MSAP_Report.csv": d["msap"]})
    hist_crbt = hist[hist["service_id"].isin([17064, 17065, 13, 14])]
    if hist_crbt.empty:
        hist_crbt = hist

    print("Building Monthly Summary + Yearly dashboards (per Service Name)...")
    # rbt_for_yearly feeds the Yearly Dashboard's new TONE BASE row (added
    # 2026-09-28) - restricted to just the Service Name values `hist` itself
    # already contributes (Callertunez/Lyrics) so passing it into
    # build_service_views below can't widen this dashboard's own Service Name
    # dropdown with RBT_Base.csv-only names (CallerFeel/LyricHuawei) that
    # don't belong to this CRBT+LYRICS dashboard family - those already have
    # their own separate CALLERFEEL dashboards.
    rbt_for_yearly = d["rbt"]
    if rbt_for_yearly is not None and SERVICE_COL in rbt_for_yearly.columns:
        _yearly_svc_names = set(_service_names(hist))
        rbt_for_yearly = rbt_for_yearly[rbt_for_yearly[SERVICE_COL].astype(str).str.strip().isin(_yearly_svc_names)]
    msy = build_service_views(build_monthly_and_yearly, [hist, d["budget"], d["comviva_aop"], rbt_for_yearly])
    monthly_summary = dict(service_names=msy["service_names"],
                            views={k: (v[0] if v else None) for k, v in msy["views"].items()})
    yearly = dict(service_names=msy["service_names"],
                  views={k: (v[1] if v else None) for k, v in msy["views"].items()})

    print("Building RBT_Base dashboard (per Service Name)...")
    rbt_base = build_service_views(build_rbt_base, [d["rbt"], hist_crbt, d["next_renewal"]])

    print("Building Age_On_Service dashboard (per Service Name)...")
    age_on_service = build_service_views(build_age_on_service_plan, [d["age_on_service_plan"]])

    print("Building Churn dashboard (per Service Name)...")
    churn_extra_specs = _churn_extra_row_specs(hist_crbt)
    churn_dashboard = build_service_views(build_churn_dashboard, [hist_crbt, hist_crbt],
                                           extra_args=(churn_extra_specs,))

    print("Building IVR dashboard (per Service Name)...")
    ivr_dash = build_service_views(build_ivr, [d["ivr"], hist_crbt, d["ivr_lang"]])

    print("Building TONE_PLAYING dashboard (per Service Name)...")
    tone_playing = build_service_views(build_kpi_daily_dashboard, [d["tone_player"], hist_crbt],
                                        extra_args=("DATE", TONE_PLAYING_ROWS, TONE_PLAYING_EXTRA_ROWS,
                                                    TONE_PLAYING_RATIO_ROWS))

    print("Building OBD dashboard (per Service Name)...")
    obd_dash = build_service_views(build_kpi_daily_dashboard, [d["obd"], hist_crbt],
                                    extra_args=("REPORT_DATE", OBD_ROWS, OBD_EXTRA_ROWS, OBD_RATIO_ROWS))

    print("Building VIRAL SMS dashboard (per Service Name)...")
    viral_sms_dash = build_service_views(build_kpi_daily_dashboard, [d["viral_sms"], None],
                                          extra_args=("Report_Date", VIRAL_SMS_ROWS))

    print("Building CALLERFEEL MSAP Report dashboard...")
    msap_report = build_msap_report(d["msap"])

    print("Building CALLERFEEL MSAP BOX dashboard...")
    msap_box = build_msap_box(d["msap"])

    print("Building CALLERFEEL MSAP PricePoint dashboard...")
    msap_pricepoint = build_msap_pricepoint(d["msap"])
    callerfeel_analytics = build_callerfeel_analytics(d["msap"], d["cf_base"])

    print("Building IN dashboard (IN Error + App, per Service Name)...")
    in_svc = build_service_views(build_in_dashboard, [d["in_hits"]], extra_args=(d["in_err_lookup"],))
    in_error = dict(service_names=in_svc["service_names"],
                    views={k: (v["in_error"] if v else None) for k, v in in_svc["views"].items()})

    print("Building IN_Hourly dashboard (per Service Name)...")
    in_hourly_dash = alias_identical_views(build_service_views(build_in_hourly, [d["in_hourly"]]))

    print("Building Payment Method dashboard (per Service Name)...")
    payment = build_service_views(build_payment_method, [hist_crbt])

    print("Building Price Point dashboard (per Service Name)...")
    price_point = build_service_views(build_price_point, [hist_crbt])

    print("Building Interface Dashboard (per Service Name)...")
    interface_dashboard = build_service_views(build_interface_dashboard, [hist])

    print("Building DOI Summary dashboard (DOI Total + DOI Interface, per Service Name)...")
    doi_total = build_service_views(build_doi_total, [d["doi_wise"]])
    doi_interface = build_service_views(build_doi_interface, [d["doi_interface"]])

    print("Building Song Download dashboard (5x Top 20 - Lyrics Content Change / Song Change, per Service Name)...")
    song_download_df = load_song_download(data_folder)
    song_download = build_service_views(build_song_download, [song_download_df])

    print("Building CALLERFEEL Monthly Summary dashboard (from Callerfeel_Hist_Data_Report.csv)...")
    callerfeel_monthly = build_callerfeel_monthly(d["hist_cf"])

    print("Building CALLERFEEL Base Dashboard (from Callerfeel_Reports_Base.csv)...")
    _msap_total_rev = next((r.get("month_vals", {}) for r in (msap_report.get("rows", []) or [])
                            if r.get("optype") == "REVENUE" and r.get("label") == "TOTAL REVENUE (Mn Naira)"), {})
    callerfeel_base = build_callerfeel_base(d["cf_base"], d["hist_cf"], msap_rev=_msap_total_rev)

    print("Building CALLERFEEL Interface Dashboard (from Callerfeel_Hist_Data_Report.csv, service_id=12 only)...")
    callerfeel_interface = build_callerfeel_interface(d["hist_cf"])
    if callerfeel_analytics is not None:
        callerfeel_analytics["interface_mix"] = callerfeel_interface_mix(callerfeel_interface)

    print("Building MTN-Nigeria dashboard (Opco Budget + AOP, FOR: OPCO/COMVIVA)...")
    # ACHIEVEMENT row (added 2026-09-29, follow-up request): sum of 3 already-
    # computed cross-dashboard figures - Callertunez's and Lyrics' own
    # "Rev Ach (Projected)" row from the Monthly Summary dashboard (msy,
    # built above) plus Callerfeel's "TOTAL REVENUE (Mn Naira)" row from the
    # MSAP Report dashboard (msap_report, built above) - per the user's own
    # answer, "servicename=callertunez" in their 3rd bullet was a copy-paste
    # slip from bullet 1 (MSAP Report has no per-service filter at all - it's
    # Callerfeel-only data) and really meant Callerfeel, completing the same
    # Callertunez+Lyrics+Callerfeel set as MTN NIGERIA BUDGET above; and
    # MSAP Report has no row literally named "Rev Ach (Projected)" - its
    # "TOTAL REVENUE (Mn Naira)" row is the matching concept (actual-to-date,
    # projected for the current in-progress month), per their 2nd answer.
    # Reusing these ALREADY-BUILT rows (rather than recomputing the
    # projection formulas a second time here) guarantees ACHIEVEMENT always
    # agrees exactly with what Monthly Summary/MSAP Report show elsewhere.
    def _row_month_vals(rows, match_fn):
        for r in rows or []:
            if match_fn(r):
                return r.get("month_vals", {})
        return {}

    _callertunez_view = msy["views"].get("Callertunez")
    _lyrics_view = msy["views"].get("Lyrics")
    achievement_lookups = dict(
        Callertunez=_row_month_vals(_callertunez_view[0]["rows"], lambda r: r.get("values") == "Revenue" and r.get("optype") == "Rev Ach (Projected)") if _callertunez_view else {},
        Lyrics=_row_month_vals(_lyrics_view[0]["rows"], lambda r: r.get("values") == "Revenue" and r.get("optype") == "Rev Ach (Projected)") if _lyrics_view else {},
        Callerfeel=_row_month_vals(msap_report.get("rows", []), lambda r: r.get("optype") == "REVENUE" and r.get("label") == "TOTAL REVENUE (Mn Naira)"),
    )
    mtn_nigeria = build_mtn_nigeria(d["budget"], d["mtn_aop"], achievement_lookups)

    # Analytics Dashboard: ONE common Service Name filter drives every chart
    # on the page, including the DOI Interface "Last Date Snapshot" chart -
    # so that chart's own DOI Interface build is re-run per service here too
    # (in addition to, and independently from, the DOI Summary dashboard's
    # own per-service views above) and folded into the same view object.
    print("Building Analytics Dashboard (per Service Name, incl. DOI Interface snapshot)...")
    analytics_names = [n for n in ANALYTICS_SERVICE_NAMES if n in _service_names(hist, d["rbt"], d["doi_interface"])]

    def build_analytics_view(name):
        h = _filter_service(hist, name)
        r = _filter_service(d["rbt"], name)
        di = _filter_service(d["doi_interface"], name)
        a = build_analytics(h, r, d["budget"])
        if a is not None:
            doi_iface_view = build_doi_interface(di)
            a = {**a, "doi_snapshot": build_doi_last_date_snapshot(doi_iface_view)}
            # Interface Conversion %age chart (added 2026-09-25) - reuses the
            # ALREADY-BUILT IVR/OBD/TONE_PLAYING dashboards' own
            # per-Service-Name views (built earlier above in main()), so the
            # Service Name filter here is exactly the same filter those three
            # dashboards already apply, and the numbers always agree.
            a["interface_conv"] = build_interface_conv({
                "ivr": ivr_dash["views"].get(name),
                "obd": obd_dash["views"].get(name),
                "tone_playing": tone_playing["views"].get(name),
            })
        return a

    analytics_views = {"All": build_analytics_view("All")}
    for name in analytics_names:
        try:
            analytics_views[name] = build_analytics_view(name)
        except Exception as e:
            print(f"  WARNING: could not build a '{name}' Analytics view: {e}")
            analytics_views[name] = None
    analytics = dict(service_names=analytics_names, views=analytics_views)

    payload = dict(
        generated_at=dt.datetime.now().strftime("%d-%b-%Y %H:%M"),
        snapshot=snapshot,
        monthly_summary=monthly_summary,
        yearly=yearly,
        rbt_base=rbt_base,
        ivr=ivr_dash,
        tone_playing=tone_playing,
        obd=obd_dash,
        viral_sms=viral_sms_dash,
        in_error=in_error,
        in_hourly=in_hourly_dash,
        payment_method=payment,
        price_point=price_point,
        analytics=analytics,
        interface_dashboard=interface_dashboard,
        doi_total=doi_total,
        doi_interface=doi_interface,
        song_download=song_download,
        callerfeel_monthly=callerfeel_monthly,
        callerfeel_base=callerfeel_base,
        callerfeel_interface=callerfeel_interface,
        msap_report=msap_report,
        msap_box=msap_box,
        msap_pricepoint=msap_pricepoint,
        callerfeel_analytics=callerfeel_analytics,
        initiatives=load_initiatives(data_folder),
        age_on_service=age_on_service,
        churn_dashboard=churn_dashboard,
        mtn_nigeria=mtn_nigeria,
    )

    os.makedirs(out_folder, exist_ok=True)
    json_path = os.path.join(out_folder, "dashboard_data.json")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, default=str)
    print(f"Wrote {json_path}")

    # Read the HTML template (shipped alongside this script) and inject data
    script_dir = os.path.dirname(os.path.abspath(__file__))
    template_path = os.path.join(script_dir, "dashboard_template.html")
    with open(template_path, "r", encoding="utf-8") as f:
        template = f.read()

    xlsx_lib_path = os.path.join(script_dir, "xlsx.full.min.js")
    with open(xlsx_lib_path, "r", encoding="utf-8") as f:
        xlsx_lib = f.read()
    template = template.replace("__XLSX_LIB__", xlsx_lib, 1)

    chartjs_path = os.path.join(script_dir, "chart.umd.min.js")
    with open(chartjs_path, "r", encoding="utf-8") as f:
        chartjs_lib = f.read()
    template = template.replace("__CHARTJS_LIB__", chartjs_lib, 1)

    # PptxGenJS (added 2026-09-27 for the Analytics Dashboard "Download PPT"
    # feature) - the browser "bundle" build, which already has JSZip
    # concatenated in ahead of it, so this one file is fully offline-capable
    # with zero further dependencies, inlined the exact same way XLSX/
    # Chart.js already are above.
    pptxgen_path = os.path.join(script_dir, "pptxgen.bundle.js")
    with open(pptxgen_path, "r", encoding="utf-8") as f:
        pptxgen_lib = f.read()
    template = template.replace("__PPTXGENJS_LIB__", pptxgen_lib, 1)

    html_out = template.replace("__DASHBOARD_DATA__", json.dumps(payload, default=str))
    html_path = os.path.join(out_folder, "MTN_NG_Dashboard.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html_out)
    print(f"Wrote {html_path}")
    write_history_backup(d, out_folder)

    # --- Client edition (added 2026-10-20) ---------------------------------
    # "MTN Dashboard CRBT+Lyrics and Callerfeel.html": a replica of the full
    # dashboard for sending to the client, WITHOUT the internal dashboards -
    # CRBT + LYRICS: Snapshot, Yearly > ComvivaFY, Age_On_Service, VIRAL SMS,
    # IN Dashboard (IN Error / App / IN_Hourly); CALLERFEEL: Monthly Summary;
    # and the whole MTN-NIGERIA group. Beyond hiding them from the menu, their
    # data is also left OUT of the embedded JSON, so it can't be read from the
    # page source either.
    try:
        build_client_edition(template, payload, out_folder)
    except Exception as e:
        print(f"  WARNING: client edition not written: {e}")
    print("Done.")


CLIENT_EDITION_NAME = "MTN Dashboard CRBT+Lyrics and Callerfeel"
CLIENT_NAV_JS = """const NAV = [
  {id:'crbt_lyrics', label:'CRBT + LYRICS', children:[
      {id:'monthly',   label:'Monthly Summary'},
      {id:'analytics', label:'Analytics Dashboard'},
      {id:'yearly',    label:'Yearly Dashboard', subs:[
          {id:'yearly-opco',   label:'OpcoYear'}]},
      {id:'rbt',       label:'RBT_Base Dashboard'},
      {id:'churn_dashboard', label:'Churn Dashboard'},
      {id:'ivr',       label:'IVR Dashboard'},
      {id:'tone_playing', label:'TONE_PLAYING Dashboard'},
      {id:'obd',       label:'OBD Dashboard'},
      {id:'payment',   label:'Payment Method'},
      {id:'priceppoint', label:'Price Point'},
      {id:'interface', label:'Interface Dashboard'},
      {id:'doi',       label:'DOI Summary', subs:[
          {id:'doi-total',     label:'DOI Total'},
          {id:'doi-interface', label:'DOI Interface'}]},
      {id:'song_download', label:'Song Download'},
  ]},
  {id:'callerfeel', label:'CALLERFEEL', children:[
      {id:'callerfeel-analytics', label:'Analytics Dashboard'},
      {id:'callerfeel-base', label:'Base Dashboard'},
      {id:'callerfeel-interface', label:'Interface Dashboard'},
      {id:'msap_report', label:'MSAP Report'},
      {id:'msap_box', label:'MSAP BOX'},
      {id:'msap_pricepoint', label:'MSAP PricePoint'},
  ]},
];"""
CLIENT_LANDING_JS = 'showPanel(\'analytics\');\n// expand the parent group so the active Analytics Dashboard is visible in the nav\n(function(){const b=document.querySelector(\'#navlist .sub button[data-id="analytics"]\');let u=b?b.closest(\'.sub\'):null;while(u){u.classList.add(\'open\');u=u.parentElement?u.parentElement.closest(\'.sub\'):null;}})();'
CLIENT_DROP_KEYS = ["snapshot", "age_on_service", "viral_sms", "in_error", "app_dashboard",
                    "in_hourly", "callerfeel_monthly", "mtn_nigeria"]


def build_client_edition(template, payload, out_folder):
    import re as _re, copy as _copy
    start = template.index("const NAV = [")
    end = template.index("\n];\n", start) + len("\n];")
    html_tpl = template[:start] + CLIENT_NAV_JS + template[end:]
    html_tpl = html_tpl.replace("<title>MTN Nigeria \u2014 Automation Dashboards</title>",
                                f"<title>{CLIENT_EDITION_NAME}</title>", 1)
    # Client edition opens straight on the CRBT+Lyrics Analytics Dashboard
    # (the internal "snapshot" landing panel is not part of this edition).
    assert html_tpl.count("\nshowPanel('monthly');") == 1
    html_tpl = html_tpl.replace("\nshowPanel('monthly');", "\n"+CLIENT_LANDING_JS, 1)
    client = {k: v for k, v in payload.items() if k not in CLIENT_DROP_KEYS}
    yearly = _copy.deepcopy(client.get("yearly"))
    if isinstance(yearly, dict):
        for v in (yearly.get("views") or {}).values():
            if isinstance(v, dict):
                v.pop("ComvivaFY", None)
        client["yearly"] = yearly
    html_out = html_tpl.replace("__DASHBOARD_DATA__", json.dumps(client, default=str))
    path = os.path.join(out_folder, CLIENT_EDITION_NAME + ".html")
    with open(path, "w", encoding="utf-8") as f:
        f.write(html_out)
    print(f"Wrote {path}")


if __name__ == "__main__":
    main()
