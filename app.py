"""Zepto Ads, Sales & Inventory — Complete Analysis (v2).

Replaces the 630-line "Zepto Weekly Monthly overview" app. Differences that
matter for data correctness:

- No hardcoded or invented numbers anywhere. Every figure comes from an
  uploaded file; empty states name the file type that is missing.
- MoM / WoW tables are COMPUTED from the uploaded data, never typed.
- ROAS / CPC / CPM / CTR / ACOS / CVR are always recomputed from summed
  totals, never averaged from the file's per-row rounded columns (Roas, Cpc,
  Cpm, Ctr) and never from the unexplained Zepto "Robas" column.
- Reads EVERY sheet of a multi-sheet workbook and classifies each sheet
  separately by its columns (Pivot / V sheets match no level and are skipped).
- Month comes from the file's own Duration / Date column first; a filename
  is never trusted for the period. Files with no date at all are labelled
  "Period total" and the user can assign a month to them in the sidebar.
- SP vs SB comes from the uploader the file came through. The one exception
  is the multi-sheet performance report, which carries both: its rows are
  split by CampaignType (PCA = Sponsored Brands, everything else = Sponsored
  Products) and by the SB_ campaign-name prefix on Product / Keyword rows.
- If standalone files and the performance report cover the same month, the
  standalone files win for that month (they are the later pull) and the
  overlap is reported in Data Checks instead of double-counting.
- DRR (estimated) = units sold in the sales window / days in that window.
  A trailing partial day (units < 20% of the median daily units) is flagged
  and excluded from the DRR denominator. DOH (estimated) = inventory units
  on hand / DRR. There is no SINV metric: no supplied file has an SINV
  column, so nothing is invented for it.

Run:  streamlit run app.py
"""

import calendar
import io
import re

import numpy as np
import pandas as pd
import streamlit as st

APP_TITLE = "Zepto Ads, Sales & Inventory Analysis"
METRIC_COLS = [
    "Impressions", "Clicks", "Spend", "Orders",
    "Revenue", "Atc", "Same_skus", "Other_skus",
]
MONTH_ABBR = {
    1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "May", 6: "Jun",
    7: "Jul", 8: "Aug", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dec",
}
MONTH_NUM = {v.lower(): k for k, v in MONTH_ABBR.items()}

DUR_RE = re.compile(r"(?i)(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\s*'?(\d{2,4})")
DAYS_RE = re.compile(r"\(\s*1\s*(?:to|-)\s*(\d{1,2})\s*\)")


# --------------------------------------------------------------------------
# Period helpers
# --------------------------------------------------------------------------
def month_label(year, month):
    return f"{MONTH_ABBR[int(month)]}'{str(int(year))[2:]}"


def normalise_duration(label):
    """'Dec'26( 1 to 8 )' -> {year, month, label, days_covered, raw}.

    Returns None when the label carries no month. days_covered is only set
    when the label itself states a day range, e.g. "( 1 to 8 )".
    """
    if label is None or (isinstance(label, float) and pd.isna(label)):
        return None
    s = str(label).strip()
    m = DUR_RE.search(s)
    if not m:
        return None
    mon = MONTH_NUM[m.group(1).lower()]
    y = int(m.group(2))
    y = 2000 + y if y < 100 else y
    d = DAYS_RE.search(s)
    return {
        "year": y,
        "month": mon,
        "label": month_label(y, mon),
        "days_covered": int(d.group(1)) if d else None,
        "raw": s,
    }


def parse_date_value(v):
    """Parse a sales-file Date (DD-MM-YYYY, ISO, datetime, Excel serial)."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return pd.NaT
    if isinstance(v, pd.Timestamp):
        return v
    try:
        return pd.to_datetime(v, dayfirst=True, errors="coerce")
    except Exception:
        return pd.NaT


# --------------------------------------------------------------------------
# Universal file reading (xlsx / xls / csv, with engine fallbacks)
# --------------------------------------------------------------------------
def read_excel_sheets(name, data):
    """Return [(sheet_name, DataFrame), ...] for an Excel upload."""
    ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    bio = io.BytesIO(data)
    if ext == "xls":
        engines = ("xlrd", "calamine")
    else:
        engines = ("openpyxl", "calamine")
    last_err = None
    for eng in engines:
        try:
            bio.seek(0)
            xls = pd.ExcelFile(bio, engine=eng)
            out = []
            for s in xls.sheet_names:
                try:
                    out.append((s, pd.read_excel(xls, sheet_name=s)))
                except Exception:
                    continue
            return out
        except Exception as e:  # noqa: BLE001 - try next engine
            last_err = e
    raise ValueError(f"Could not read {name}: {last_err}")


def read_csv_df(name, data):
    for enc in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            return pd.read_csv(io.BytesIO(data), encoding=enc)
        except Exception:
            continue
    return pd.DataFrame()


def read_uploaded(name, data):
    """Return [(sheet_name, DataFrame)] for any supported upload."""
    ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    if ext == "csv":
        return [("csv", read_csv_df(name, data))]
    return read_excel_sheets(name, data)


def clean_frame(df):
    """Strip column names, drop empty Unnamed columns and empty rows."""
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    drop = [
        c for c in df.columns
        if c.startswith("Unnamed:") and df[c].isna().all()
    ]
    if drop:
        df = df.drop(columns=drop)
    df = df.dropna(how="all")
    return df


def coerce_num(series):
    return pd.to_numeric(series, errors="coerce").fillna(0)


# --------------------------------------------------------------------------
# Classification
# --------------------------------------------------------------------------
def classify_ads_level(df):
    """Campaign / Product / Category / Keyword / City from columns, or None.

    Pivot and V sheets have no Spend/Revenue + entity-column structure, so
    they return None and are skipped.
    """
    cols = set(df.columns)
    if not {"Spend", "Revenue"}.issubset(cols):
        return None
    if (
        "CampaignName" in cols
        and "CampaignType" in cols
        and "ProductID" not in cols
        and "KeywordName" not in cols
    ):
        return "campaign"
    if (
        "Category" in cols
        and "Campaign_name" in cols
        and "ProductID" not in cols
        and "KeywordName" not in cols
        and "CityName" not in cols
    ):
        # Category x Campaign files (e.g. SP Category, SB Category): they
        # carry Category + Campaign_name but no ProductID / KeywordName /
        # CityName, so no earlier branch claims them.
        return "category"
    if "ProductID" in cols or ("ProductName" in cols and "Campaign_name" in cols):
        return "product"
    if "KeywordName" in cols:
        return "keyword"
    if "CityName" in cols:
        return "city"
    return None


def is_sales_file(df):
    cols = set(df.columns)
    return (
        {"Gross Merchandise Value", "Sales (Qty) - Units"}.issubset(cols)
        or ({"SKU Number", "Date"}.issubset(cols) and "Gross Merchandise Value" in cols)
    )


def is_inventory_file(df):
    cols = set(df.columns)
    return (
        {"Units", "SKU Code", "City"}.issubset(cols)
        and "Spend" not in cols
        and "Gross Merchandise Value" not in cols
    )


def derive_ad_type(frame, ad_type_default):
    """SP / SB per row.

    CampaignType PCA = Sponsored Brands, anything else = Sponsored Products
    (Zepto's own type values). On Product / Keyword rows the SB_ campaign
    prefix marks Sponsored Brands. Otherwise the uploader decides.
    """
    n = len(frame)
    out = np.array([ad_type_default] * n, dtype=object)
    if "CampaignType" in frame.columns:
        out = np.where(
            frame["CampaignType"].astype(str).str.strip() == "PCA", "SB", "SP"
        )
    col = None
    for c in ("Campaign_name", "CampaignName"):
        if c in frame.columns:
            col = c
            break
    if col is not None:
        names = frame[col].astype(str)
        sb_mask = names.str.startswith("SB_")
        sp_mask = names.str.startswith(("SPM", "SP_"))
        out = np.where(sb_mask, "SB", np.where(sp_mask, "SP", out))
    return out


# --------------------------------------------------------------------------
# Standardisation — ads
# --------------------------------------------------------------------------
ADS_OUT_COLS = [
    "AdType", "Level", "Entity", "CampaignName", "CampaignType", "Status",
    "ProductID", "ProductName", "Category", "KeywordName",
    "KeywordMatchType", "City", "Year", "Month", "MonthKey", "MonthLabel",
    "DaysCovered", "PeriodKind", "PeriodLabel", "Impressions", "Clicks",
    "Spend", "Orders", "Revenue", "Atc", "Same_skus", "Other_skus",
    "SourceFile", "Sheet", "SourceKind",
]


def standardise_ads(df, level, ad_type_default, source, sheet, source_kind):
    """Normalise one ads sheet to the canonical ads frame.

    Per-row rounded file columns (Roas, Cpc, Cpm, Ctr) and the unexplained
    Robas column are dropped here on purpose: every ratio is recomputed
    from summed totals later. BrandID / Campaign_id are dropped from the
    analysis copy (they stay in the raw download).
    """
    df = clean_frame(df)
    out = pd.DataFrame(index=df.index)
    out["AdType"] = derive_ad_type(df, ad_type_default)
    out["Level"] = level
    out["SourceFile"] = source
    out["Sheet"] = sheet
    out["SourceKind"] = source_kind

    def pick(*names):
        for nm in names:
            if nm in df.columns:
                return df[nm].fillna("")
        return pd.Series([""] * len(df), index=df.index)

    out["CampaignName"] = pick("CampaignName", "Campaign_name")
    out["CampaignType"] = pick("CampaignType")
    out["Status"] = pick("Status")
    out["ProductID"] = pick("ProductID").astype(str).replace("nan", "")
    out["ProductName"] = pick("ProductName")
    out["Category"] = pick("Category")
    out["KeywordName"] = pick("KeywordName")
    out["KeywordMatchType"] = pick("KeywordMatchType")
    out["City"] = pick("CityName")
    # Text columns must never carry NaN: a NaN in a string column breaks
    # st.dataframe's Arrow serialisation ("Expected bytes, got a float").
    for c in ("CampaignName", "CampaignType", "Status", "ProductName",
              "Category", "KeywordName", "KeywordMatchType", "City"):
        out[c] = out[c].fillna("").astype(str)

    entity_col = {
        "campaign": "CampaignName",
        "product": "ProductName",
        "category": "Category",
        "keyword": "KeywordName",
        "city": "City",
    }[level]
    out["Entity"] = out[entity_col].astype(str)

    for c in METRIC_COLS:
        out[c] = coerce_num(df[c]) if c in df.columns else 0

    # --- period ------------------------------------------------------------
    out["Year"] = pd.NA
    out["Month"] = pd.NA
    out["MonthKey"] = pd.NA
    out["MonthLabel"] = "Period total"
    out["DaysCovered"] = pd.NA
    out["PeriodKind"] = "none"
    out["PeriodLabel"] = "Period total (no date in file)"
    dur_col = next((c for c in df.columns if c.lower() == "duration"), None)
    if dur_col is not None:
        parsed = df[dur_col].map(normalise_duration)
        has = parsed.notna()
        out.loc[has, "Year"] = [p["year"] for p in parsed[has]]
        out.loc[has, "Month"] = [p["month"] for p in parsed[has]]
        out.loc[has, "DaysCovered"] = [p["days_covered"] for p in parsed[has]]
        out.loc[has, "PeriodKind"] = "duration"
        out.loc[has, "PeriodLabel"] = [
            f"{p['label']} — from Duration column"
            + (f" (days 1-{p['days_covered']})" if p["days_covered"] else "")
            for p in parsed[has]
        ]
    elif "Date" in df.columns:
        dates = df["Date"].map(parse_date_value)
        has = dates.notna()
        out.loc[has, "Year"] = dates[has].dt.year
        out.loc[has, "Month"] = dates[has].dt.month
        out.loc[has, "PeriodKind"] = "date"
        out.loc[has, "PeriodLabel"] = "Daily dates in file"
    dated = out["Year"].notna()
    out.loc[dated, "MonthLabel"] = [
        month_label(y, m) for y, m in zip(out.loc[dated, "Year"], out.loc[dated, "Month"])
    ]
    out.loc[dated, "MonthKey"] = (
        out.loc[dated, "Year"].astype(int) * 100 + out.loc[dated, "Month"].astype(int)
    )
    # Float with NaN (never pd.NA) so `== month_key` masks never error.
    out["MonthKey"] = pd.to_numeric(out["MonthKey"], errors="coerce")
    return out[ADS_OUT_COLS]


# --------------------------------------------------------------------------
# Standardisation — overall sales and inventory
# --------------------------------------------------------------------------
def standardise_sales(df, source):
    df = clean_frame(df)
    out = pd.DataFrame(index=df.index)
    out["Date"] = df["Date"].map(parse_date_value) if "Date" in df.columns else pd.NaT
    out["SKU_Number"] = df["SKU Number"].astype(str).replace("nan", "") if "SKU Number" in df.columns else ""
    out["SKU_Name"] = df["SKU Name"].fillna("") if "SKU Name" in df.columns else ""
    out["EAN"] = df["EAN"].astype(str).replace("nan", "") if "EAN" in df.columns else ""
    out["SKU_Category"] = df["SKU Category"].fillna("") if "SKU Category" in df.columns else ""
    out["SKU_Sub_Category"] = (
        df["SKU Sub Category"].fillna("") if "SKU Sub Category" in df.columns else ""
    )
    out["Brand"] = df["Brand Name"].fillna("") if "Brand Name" in df.columns else ""
    out["City"] = df["City"].fillna("") if "City" in df.columns else ""
    out["Units"] = coerce_num(df["Sales (Qty) - Units"]) if "Sales (Qty) - Units" in df.columns else 0
    out["MRP"] = coerce_num(df["MRP"]) if "MRP" in df.columns else 0
    out["GMV"] = (
        coerce_num(df["Gross Merchandise Value"])
        if "Gross Merchandise Value" in df.columns
        else 0
    )
    out["Year"] = out["Date"].dt.year
    out["Month"] = out["Date"].dt.month
    out["MonthKey"] = pd.to_numeric(out["Year"] * 100 + out["Month"], errors="coerce")
    out["MonthLabel"] = [
        month_label(y, m) if pd.notna(y) else "Period total"
        for y, m in zip(out["Year"], out["Month"])
    ]
    out["SourceFile"] = source
    return out


def standardise_inventory(df, source):
    df = clean_frame(df)
    out = pd.DataFrame(index=df.index)
    out["City"] = df["City"].fillna("") if "City" in df.columns else ""
    out["SKU_Code"] = df["SKU Code"].astype(str).replace("nan", "") if "SKU Code" in df.columns else ""
    out["SKU_Name"] = df["SKU Name"].fillna("") if "SKU Name" in df.columns else ""
    out["EAN"] = df["EAN"].astype(str).replace("nan", "") if "EAN" in df.columns else ""
    out["SKU_Category"] = df["SKU Category"].fillna("") if "SKU Category" in df.columns else ""
    out["SKU_Sub_Category"] = (
        df["SKU Sub Category"].fillna("") if "SKU Sub Category" in df.columns else ""
    )
    out["Brand"] = df["Brand Name"].fillna("") if "Brand Name" in df.columns else ""
    out["Units"] = coerce_num(df["Units"]) if "Units" in df.columns else 0
    out["SourceFile"] = source
    return out


# --------------------------------------------------------------------------
# Metric computation — always from summed totals
# --------------------------------------------------------------------------
def add_metrics(df):
    """Add CPC/CPM/CTR/ROAS/ACOS/CVR/Halo%/AOV to an already-summed frame."""
    df = df.copy()
    imp = df["Impressions"].replace(0, np.nan)
    clk = df["Clicks"].replace(0, np.nan)
    spend = df["Spend"]
    rev = df["Revenue"].replace(0, np.nan)
    df["CPC"] = (spend / clk).fillna(0)
    df["CPM"] = (spend / imp * 1000).fillna(0)
    df["CTR"] = (df["Clicks"] / imp * 100).fillna(0)
    df["ROAS"] = (df["Revenue"] / spend.replace(0, np.nan)).fillna(0)
    df["ACOS"] = (spend / rev * 100).fillna(0)
    df["CVR"] = (df["Orders"] / clk * 100).fillna(0)
    halo_den = (df["Same_skus"] + df["Other_skus"]).replace(0, np.nan)
    df["Halo%"] = (df["Other_skus"] / halo_den * 100).fillna(0)
    df["AOV"] = (df["Revenue"] / df["Orders"].replace(0, np.nan)).fillna(0)
    return df


def aggregate_ads(df, group_cols):
    """Sum ads metrics by group_cols, then recompute every ratio."""
    if df.empty:
        return pd.DataFrame()
    grouped = df.groupby(group_cols, dropna=False)[METRIC_COLS].sum().reset_index()
    return add_metrics(grouped)


LEVEL_PRIORITY = {"campaign": 0, "product": 1, "category": 2, "keyword": 3, "city": 4}


def headline_ads(ads):
    """One level per (Ad Type, Month): Campaign wins, then Product, then
    Category, then Keyword, then City. Without this, headline totals double-count when
    several report levels are loaded for the same month."""
    if ads.empty:
        return ads
    ads = ads.copy()
    ads["_pri"] = ads["Level"].map(LEVEL_PRIORITY).fillna(9)
    bucket = ads["MonthKey"].fillna(-1)
    best = ads.groupby([ads["AdType"], bucket])["_pri"].transform("min")
    return ads[ads["_pri"] == best].drop(columns=["_pri"])


def category_level_ads(ads):
    """Rows that feed the Category tab: Product rows carry a Category, and
    Category-level rows do too. Within one (Ad Type, Month) bucket the
    Product rows win, so uploading both a Product file and a Category file
    for the same month never double-counts; a month with only Category
    rows uses those. Period totals (no MonthKey) share one bucket."""
    if ads is None or ads.empty:
        return pd.DataFrame()
    sub = ads[
        ads["Level"].isin(["product", "category"]) & (ads["Category"] != "")
    ]
    if sub.empty:
        return sub
    sub = sub.copy()
    sub["_cat_pri"] = sub["Level"].map({"product": 0, "category": 1})
    bucket = sub["MonthKey"].fillna(-1)
    best = sub.groupby([sub["AdType"], bucket])["_cat_pri"].transform("min")
    return sub[sub["_cat_pri"] == best].drop(columns=["_cat_pri"])


def totals_dict(df):
    """One-row totals dict for a (possibly empty) ads frame."""
    if df is None or df.empty:
        return {c: 0 for c in METRIC_COLS}
    return {c: float(df[c].sum()) for c in METRIC_COLS}


# --------------------------------------------------------------------------
# Overlap handling: standalone files win over the performance report
# --------------------------------------------------------------------------
def dedupe_ads(ads):
    """Drop performance-report rows for (AdType, Year, Month) combos that
    standalone files also cover. Returns (deduped, overlap_log_rows)."""
    if ads.empty or "SourceKind" not in ads.columns:
        return ads, []
    dated = ads[ads["MonthKey"].notna()].copy()
    log = []
    drop_idx = []
    for (ad, mk), grp in dated.groupby(["AdType", "MonthKey"]):
        kinds = set(grp["SourceKind"])
        if {"standalone", "report"}.issubset(kinds):
            rep = grp[grp["SourceKind"] == "report"]
            drop_idx.extend(rep.index.tolist())
            log.append({
                "Ad Type": ad,
                "Month": rep["MonthLabel"].iloc[0],
                "Standalone rows kept": int((grp["SourceKind"] == "standalone").sum()),
                "Report rows dropped": int(len(rep)),
                "Report spend dropped (₹)": float(rep["Spend"].sum()),
                "Report revenue dropped (₹)": float(rep["Revenue"].sum()),
                "Reason": "Standalone files are the later pull for this month",
            })
    if drop_idx:
        ads = ads.drop(index=drop_idx)
    return ads, log


# --------------------------------------------------------------------------
# Monthly summary (computed, with MoM % change)
# --------------------------------------------------------------------------
def monthly_summary(ads, sales):
    """One row per (Ad Type, Year, Month) with MoM change vs previous month.

    TACOS / TROAS join the sales GMV of the same calendar month.
    Only the headline level per (Ad Type, Month) is summed — see
    headline_ads — so months with several loaded levels are not
    double-counted.
    """
    if ads.empty:
        return pd.DataFrame()
    ads = headline_ads(ads)
    dated = ads[ads["MonthKey"].notna()].copy()
    if dated.empty:
        return pd.DataFrame()
    m = aggregate_ads(dated, ["AdType", "Year", "Month", "MonthKey", "MonthLabel"])
    if sales is not None and not sales.empty:
        gmv = (
            sales[sales["MonthKey"].notna()]
            .groupby(["Year", "Month", "MonthKey"])
            .agg(Overall_GMV=("GMV", "sum"), Overall_Units=("Units", "sum"))
            .reset_index()
        )
        m = m.merge(gmv, on=["Year", "Month", "MonthKey"], how="left")
    else:
        m["Overall_GMV"] = np.nan
        m["Overall_Units"] = np.nan
    m["TACOS"] = (m["Spend"] / m["Overall_GMV"] * 100).fillna(0)
    m["TROAS"] = (m["Overall_GMV"] / m["Spend"].replace(0, np.nan)).fillna(0)
    m = m.sort_values(["AdType", "MonthKey"])
    for col, new in [
        ("Spend", "Spend MoM %"), ("Revenue", "Revenue MoM %"),
        ("Orders", "Orders MoM %"), ("ROAS", "ROAS MoM %"),
    ]:
        m[new] = m.groupby("AdType")[col].pct_change() * 100
    return m


# --------------------------------------------------------------------------
# Comparison targets — one shared helper for every comparison display
# --------------------------------------------------------------------------
TARGET_TYPES = [
    "This month (MTD)",
    "Previous month",
    "Last 30 days",
    "Selective days vs previous month",
]
MONTHLY_AD_NOTE = "Full-month totals — ad data is monthly, not daily"


def prev_month_key(mk):
    y, m = int(mk) // 100, int(mk) % 100
    m -= 1
    if m == 0:
        m, y = 12, y - 1
    return y * 100 + m


def _months_in_range(start, end):
    """MonthKeys (YYYYMM) touched by a date range, inclusive."""
    out = []
    y, m = start.year, start.month
    while (y, m) <= (end.year, end.month):
        out.append(y * 100 + m)
        m += 1
        if m == 13:
            m, y = 1, y + 1
    return out


def _side_ads(ads_h, month_keys, exact):
    """Headline ad totals for a set of months. Returns
    (totals_dict_with_metrics or None, note, month labels with data,
    month keys with data)."""
    keys = [int(k) for k in month_keys if k is not None]
    if not keys or ads_h is None or ads_h.empty:
        return None, "No ad data", [], []
    sub = ads_h[ads_h["MonthKey"].isin(keys)]
    if sub.empty:
        labs = ", ".join(month_label(k // 100, k % 100) for k in keys)
        return None, f"No ad data for {labs}", [], []
    have = sorted({int(k) for k in sub["MonthKey"].dropna().unique()})
    missing = [k for k in keys if k not in have]
    m = add_metrics(pd.DataFrame([totals_dict(sub)])).iloc[0].to_dict()
    note = "Exact month totals" if exact else MONTHLY_AD_NOTE
    if missing:
        note += " (" + ", ".join(
            month_label(k // 100, k % 100) for k in missing) + " has no data)"
    return m, note, [month_label(k // 100, k % 100) for k in have], have


def _side_sales_month(sales, mk):
    if sales is None or sales.empty:
        return None, None, "No sales file uploaded"
    sub = sales[sales["MonthKey"] == mk]
    if sub.empty:
        return None, None, f"No sales data for {month_label(mk // 100, mk % 100)}"
    return float(sub["GMV"].sum()), float(sub["Units"].sum()), "Exact month totals"


def _side_sales_range(sales, start, end):
    if sales is None or sales.empty:
        return None, None, "No sales file uploaded"
    if "Date" not in sales.columns:
        return None, None, "Sales file has no Date column"
    d = pd.to_datetime(sales["Date"], errors="coerce")
    sub = sales[(d >= pd.Timestamp(start)) & (d <= pd.Timestamp(end))]
    if sub.empty:
        return None, None, (
            f"No sales data {pd.Timestamp(start).date()} "
            f"to {pd.Timestamp(end).date()}"
        )
    return float(sub["GMV"].sum()), float(sub["Units"].sum()), "Exact daily totals"


def _side_sales_days(sales, year, month, s, e):
    if sales is None or sales.empty:
        return None, None, "No sales file uploaded"
    if "Date" not in sales.columns:
        return None, None, "Sales file has no Date column"
    d = pd.to_datetime(sales["Date"], errors="coerce")
    sub = sales[(d.dt.year == year) & (d.dt.month == month)
                & (d.dt.day >= s) & (d.dt.day <= e)]
    if sub.empty:
        return None, None, f"No sales data {month_label(year, month)} days {s}–{e}"
    return float(sub["GMV"].sum()), float(sub["Units"].sum()), "Exact daily totals"


def _tacos_for(ads_totals, gmv, exact, ads_note, sales_note):
    """TACOS / TROAS only on an exact matched month both sides cover.
    Returns (tacos, troas, note)."""
    if not exact:
        return None, None, "Ad data is monthly — TACOS needs an exact matched month"
    if ads_totals is None:
        return None, None, ads_note
    if gmv is None or gmv == 0:
        return None, None, sales_note
    spend = ads_totals["Spend"]
    if spend == 0:
        return None, None, "No ad spend in this window"
    return spend / gmv * 100, gmv / spend, ""


def _make_side(label, ads_totals, ads_note, ads_months, ads_keys,
               gmv, units, sales_note, tacos, tacos_note, troas):
    return {
        "label": label, "ads": ads_totals, "ads_note": ads_note,
        "ads_months": ads_months, "ads_keys": ads_keys,
        "sales_gmv": gmv, "sales_units": units, "sales_note": sales_note,
        "tacos": tacos, "tacos_note": tacos_note, "troas": troas,
    }


def _empty_side(note):
    return _make_side("—", None, note, [], [], None, None, note, None, note, None)


def _month_side(ads_h, sales, mk, label):
    ads_t, ads_note, ads_months, ads_keys = _side_ads(ads_h, [mk], exact=True)
    gmv, units, sales_note = _side_sales_month(sales, mk)
    tacos, troas, tacos_note = _tacos_for(ads_t, gmv, True, ads_note, sales_note)
    return _make_side(label, ads_t, ads_note, ads_months, ads_keys,
                      gmv, units, sales_note, tacos, tacos_note, troas)


def _range_side(ads_h, sales, start, end, label):
    keys = _months_in_range(start, end)
    ads_t, ads_note, ads_months, ads_keys = _side_ads(ads_h, keys, exact=False)
    gmv, units, sales_note = _side_sales_range(sales, start, end)
    tacos, troas, tacos_note = _tacos_for(ads_t, gmv, False, ads_note, sales_note)
    return _make_side(label, ads_t, ads_note, ads_months, ads_keys,
                      gmv, units, sales_note, tacos, tacos_note, troas)


def comparison_window(target, base_key, sel_start, sel_end, ads_h, sales):
    """One shared helper for every comparison display. Returns the current
    window and the comparison window with labels, totals and granularity
    notes. Ads are monthly (Duration) or period totals — daily ad values are
    never invented; sales are daily where dates exist."""
    s = max(1, min(31, int(sel_start or 1)))
    e = max(1, min(31, int(sel_end or s)))
    if s > e:
        s, e = e, s
    if base_key is None:
        empty = _empty_side("No data uploaded")
        return {"target": target, "base_key": None, "base_label": "—",
                "prev_key": None, "prev_label": "—",
                "sel_start": s, "sel_end": e,
                "current": empty, "compare": empty}
    base_key = int(base_key)
    base_label = month_label(base_key // 100, base_key % 100)
    prev_key = prev_month_key(base_key)
    prev_label = month_label(prev_key // 100, prev_key % 100)
    prev2_key = prev_month_key(prev_key)
    prev2_label = month_label(prev2_key // 100, prev2_key % 100)

    if target == "Previous month":
        cur = _month_side(ads_h, sales, prev_key, f"{prev_label} (previous month)")
        cmp_side = _month_side(ads_h, sales, prev2_key, prev2_label)
    elif target == "Last 30 days":
        if (sales is not None and not sales.empty
                and sales["Date"].notna().any()):
            end = pd.to_datetime(sales["Date"].max())
        else:
            last = calendar.monthrange(base_key // 100, base_key % 100)[1]
            end = pd.Timestamp(base_key // 100, base_key % 100, last)
        start = end - pd.Timedelta(days=29)
        cur = _range_side(ads_h, sales, start, end,
                          f"{start.date()} to {end.date()} (30 days)")
        c_end = start - pd.Timedelta(days=1)
        c_start = c_end - pd.Timedelta(days=29)
        cmp_side = _range_side(ads_h, sales, c_start, c_end,
                               f"{c_start.date()} to {c_end.date()} (30 days)")
    elif target == "Selective days vs previous month":
        y, m = base_key // 100, base_key % 100
        py, pm = prev_key // 100, prev_key % 100
        ads_t, ads_note, ads_months, ads_keys = _side_ads(
            ads_h, [base_key], exact=False)
        gmv, units, sales_note = _side_sales_days(sales, y, m, s, e)
        tacos, troas, tacos_note = _tacos_for(ads_t, gmv, False, ads_note, sales_note)
        cur = _make_side(f"{base_label} days {s}–{e}", ads_t, ads_note,
                         ads_months, ads_keys, gmv, units, sales_note,
                         tacos, tacos_note, troas)
        ads_t2, ads_note2, ads_months2, ads_keys2 = _side_ads(
            ads_h, [prev_key], exact=False)
        gmv2, units2, sales_note2 = _side_sales_days(sales, py, pm, s, e)
        tacos2, troas2, tacos_note2 = _tacos_for(
            ads_t2, gmv2, False, ads_note2, sales_note2)
        cmp_side = _make_side(f"{prev_label} days {s}–{e}", ads_t2, ads_note2,
                              ads_months2, ads_keys2, gmv2, units2, sales_note2,
                              tacos2, tacos_note2, troas2)
    else:  # "This month (MTD)"
        cur = _month_side(ads_h, sales, base_key, f"{base_label} (MTD)")
        cmp_side = _month_side(ads_h, sales, prev_key, prev_label)
    return {"target": target, "base_key": base_key, "base_label": base_label,
            "prev_key": prev_key, "prev_label": prev_label,
            "sel_start": s, "sel_end": e, "current": cur, "compare": cmp_side}


def fmt_delta(cur, cmp_v, fmt):
    """'+₹993 (+1.1%)' or None when either side is missing."""
    if cur is None or cmp_v is None:
        return None
    d = cur - cmp_v
    sign = "+" if d >= 0 else "-"
    abs_txt = sign + fmt(abs(d))
    if cmp_v == 0:
        return abs_txt
    pct = d / abs(cmp_v) * 100
    return f"{abs_txt} ({sign}{abs(pct):.1f}%)"


def comparison_table(cmp):
    """One row per metric: current window vs comparison window with absolute
    and % change. Missing sides show a dash with the reason in Note."""
    cur, c = cmp["current"], cmp["compare"]

    def aval(side, key):
        return side["ads"][key] if side["ads"] else None

    specs = [
        ("Spend", inr, aval(cur, "Spend"), aval(c, "Spend"),
         cur["ads_note"], c["ads_note"]),
        ("Revenue", inr, aval(cur, "Revenue"), aval(c, "Revenue"),
         cur["ads_note"], c["ads_note"]),
        ("Orders", lambda x: f"{x:,.0f}", aval(cur, "Orders"), aval(c, "Orders"),
         cur["ads_note"], c["ads_note"]),
        ("Ad ROAS", lambda x: f"{x:.2f}x", aval(cur, "ROAS"), aval(c, "ROAS"),
         cur["ads_note"], c["ads_note"]),
        ("CPC", lambda x: f"₹{x:.2f}", aval(cur, "CPC"), aval(c, "CPC"),
         cur["ads_note"], c["ads_note"]),
        ("Overall GMV", inr, cur["sales_gmv"], c["sales_gmv"],
         cur["sales_note"], c["sales_note"]),
        ("TACOS", lambda x: f"{x:.2f}%", cur["tacos"], c["tacos"],
         cur["tacos_note"], c["tacos_note"]),
        ("TROAS", lambda x: f"{x:.2f}x", cur["troas"], c["troas"],
         cur["tacos_note"], c["tacos_note"]),
    ]
    rows = []
    for metric, fmt, cv, pv, cnote, pnote in specs:
        d = fmt_delta(cv, pv, fmt)
        if d is None:
            abs_part, pct_part = "—", "—"
        elif " (" in d and d.endswith(")"):
            abs_part, pct_part = d[:-1].split(" (", 1)
        else:
            abs_part, pct_part = d, "—"
        note = ""
        if cv is None:
            note = cnote
        elif pv is None:
            note = pnote
        rows.append({
            "Metric": metric,
            f"Current — {cur['label']}": fmt(cv) if cv is not None else "—",
            f"Comparison — {c['label']}": fmt(pv) if pv is not None else "—",
            "Change": abs_part,
            "Change %": pct_part,
            "Note": note,
        })
    return pd.DataFrame(rows)


# --------------------------------------------------------------------------
# Inventory overview: DRR (estimated) and DOH (estimated)
# --------------------------------------------------------------------------
def sales_window(sales):
    """Full sales window, flagging a trailing partial day.

    A trailing day is partial when its units are under 20% of the median
    daily units of the other days. Returns (daily_df, full_days_df,
    window_label, partial_label_or_None).
    """
    daily = (
        sales.dropna(subset=["Date"])
        .groupby("Date")
        .agg(Units=("Units", "sum"), GMV=("GMV", "sum"))
        .reset_index()
        .sort_values("Date")
    )
    partial = None
    full = daily
    if len(daily) >= 3:
        last = daily.iloc[-1]
        med = daily.iloc[:-1]["Units"].median()
        if med > 0 and last["Units"] < 0.2 * med:
            partial = (
                f"{last['Date'].date()}: {int(last['Units'])} units, "
                f"₹{last['GMV']:,.0f} — partial day, excluded from DRR"
            )
            full = daily.iloc[:-1]
    if full.empty:
        label = "No full sales days"
    else:
        d0, d1 = full["Date"].iloc[0], full["Date"].iloc[-1]
        label = f"{d0.date()} to {d1.date()} ({len(full)} days)"
    return daily, full, label, partial


def inv_overview(sales, inv):
    """Per-SKU inventory vs sales: DRR (est.) = units / days, DOH (est.) =
    inventory units / DRR. No SINV: no file carries an SINV column."""
    if inv is None or inv.empty:
        return pd.DataFrame(), "", None, pd.DataFrame()
    daily, full, window_label, partial = sales_window(sales)
    n_days = len(full)
    per_sku_sold = pd.DataFrame()
    if not full.empty and not sales.empty:
        win = sales[sales["Date"].isin(full["Date"])]
        per_sku_sold = (
            win.groupby(["SKU_Number", "SKU_Name", "SKU_Sub_Category"])
            .agg(Units_Sold=("Units", "sum"), GMV=("GMV", "sum"))
            .reset_index()
        )
    per_sku_inv = (
        inv.groupby(["SKU_Code", "SKU_Name", "SKU_Sub_Category"])
        .agg(Inv_Units=("Units", "sum"), Cities=("City", "nunique"))
        .reset_index()
    )
    top_cities = (
        inv.groupby(["SKU_Code", "City"])["Units"].sum().reset_index()
        .sort_values(["SKU_Code", "Units"], ascending=[True, False])
    )
    top_city_str = {}
    for code, grp in top_cities.groupby("SKU_Code"):
        top3 = grp.head(3)
        top_city_str[code] = "; ".join(
            f"{r.City} ({int(r.Units)})" for r in top3.itertuples()
        )
    out = per_sku_inv.merge(
        per_sku_sold, left_on="SKU_Code", right_on="SKU_Number", how="left"
    )
    out["Units_Sold"] = out["Units_Sold"].fillna(0)
    out["GMV"] = out["GMV"].fillna(0)
    out["DRR (est.)"] = (out["Units_Sold"] / n_days) if n_days else 0
    out["DOH (est.)"] = np.where(
        out["DRR (est.)"] > 0, out["Inv_Units"] / out["DRR (est.)"], np.nan
    )

    def status(row):
        if row["Inv_Units"] <= 0:
            return "Out of stock"
        if pd.isna(row["DOH (est.)"]):
            return "No sales in window"
        if row["DOH (est.)"] < 15:
            return "Low (<15 days)"
        if row["DOH (est.)"] > 90:
            return "Overstocked (>90 days)"
        return "OK"

    out["Status"] = out.apply(status, axis=1)
    out["Top Cities (units)"] = out["SKU_Code"].map(top_city_str).fillna("")
    out = out.rename(columns={
        "SKU_Name_x": "SKU Name", "SKU_Sub_Category_x": "Category",
        "Inv_Units": "Inventory Units", "Cities": "Cities Stocked",
        "Units_Sold": "Units Sold (window)", "GMV": "GMV (window)",
    })
    cols = [
        "SKU Name", "Category", "Inventory Units", "Cities Stocked",
        "Top Cities (units)", "Units Sold (window)", "GMV (window)",
        "DRR (est.)", "DOH (est.)", "Status",
    ]
    city_detail = (
        inv.groupby(["SKU_Name", "SKU_Sub_Category", "City"])["Units"]
        .sum().reset_index()
        .rename(columns={"SKU_Name": "SKU Name", "SKU_Sub_Category": "Category",
                         "Units": "Inventory Units"})
        .sort_values(["SKU Name", "Inventory Units"], ascending=[True, False])
    )
    return out[cols].sort_values("Inventory Units", ascending=False), window_label, partial, city_detail


# --------------------------------------------------------------------------
# Daily series
# --------------------------------------------------------------------------
def daily_sales_series(sales):
    daily, full, window_label, partial = sales_window(sales)
    if daily.empty:
        return pd.DataFrame()
    daily = daily.copy()
    daily["DRR (units/day)"] = daily["Units"]
    daily["Date"] = pd.to_datetime(daily["Date"]).dt.date
    return daily.rename(columns={"Units": "Units Sold", "GMV": "Overall GMV (₹)"})


# --------------------------------------------------------------------------
# Daily tracker
# --------------------------------------------------------------------------
PARTIAL_FLAG = "Partial day — excluded from DRR"


CASA_TRACKER_COLS = ["Date", "Spend", "Ad Orders", "Ad Sales", "ACOS", "ROAS",
                     "Qty Sold", "OV Sales", "T-ACOS", "AOV", "Flag"]

DASH = "—"


def _tracker_summary(daily, full, window_label, partial):
    """MTD summary shared by the Daily Tracker table and the Growth tab:
    totals, full days, averages (partial day excluded), best/worst day."""
    full_u = full["Units"]
    full_g = full["GMV"]
    best = full.loc[full_u.idxmax()] if not full.empty else None
    worst = full.loc[full_u.idxmin()] if not full.empty else None
    partial_date = None
    if len(full) < len(daily):
        partial_date = pd.to_datetime(daily["Date"].iloc[-1]).date()
    return {
        "window_label": window_label,
        "total_units": float(daily["Units"].sum()),
        "total_gmv": float(daily["GMV"].sum()),
        "full_days": int(len(full)),
        "avg_daily_units": float(full_u.mean()) if len(full) else 0.0,
        "avg_daily_gmv": float(full_g.mean()) if len(full) else 0.0,
        "best_day": best["Date"].date() if best is not None else None,
        "best_day_units": float(best["Units"]) if best is not None else None,
        "worst_full_day": worst["Date"].date() if worst is not None else None,
        "worst_full_day_units": float(worst["Units"]) if worst is not None else None,
        "partial_date": partial_date,
        "partial_note": partial,
    }


def _daily_ad_by_date(ads):
    """Daily ad totals keyed by date, from ad rows that carry daily dates
    only (PeriodKind == "date"). Zepto ad files are monthly (Duration) or
    period totals, so this is normally empty — the tracker then shows "—"
    for the ad columns instead of inventing daily values."""
    if ads is None or ads.empty or "Date" not in ads.columns:
        return {}
    d = ads[ads["PeriodKind"] == "date"]
    if d.empty:
        return {}
    g = d.groupby("Date").agg(
        Spend=("Spend", "sum"), Orders=("Orders", "sum"), Revenue=("Revenue", "sum")
    )
    return {
        pd.to_datetime(k).date(): (float(r["Spend"]), float(r["Orders"]), float(r["Revenue"]))
        for k, r in g.iterrows()
    }


def daily_tracker_table(sales, ads=None):
    """Casa daily-tracker format: Date, Spend, Ad Orders, Ad Sales, ACOS,
    ROAS, Qty Sold, OV Sales, T-ACOS, AOV, Flag — one row per day in the
    sales window plus a TOTAL row. Qty Sold is daily units, OV Sales is
    daily GMV, AOV is OV Sales / Qty Sold. Spend / Ad Orders / Ad Sales
    come ONLY from daily ad rows; with monthly or period-total ad files
    they show "—" — monthly ad spend is never spread across days and
    daily ad values are never invented. ACOS, ROAS and T-ACOS are computed
    only where a daily Spend exists, else "—". Returns (table, summary)."""
    if sales is None or sales.empty or "Date" not in sales.columns:
        return pd.DataFrame(), {}
    daily, full, window_label, partial = sales_window(sales)
    if daily.empty:
        return pd.DataFrame(), {}
    summary = _tracker_summary(daily, full, window_label, partial)
    ad_by_date = _daily_ad_by_date(ads)

    def _ratios(spend, orders, revenue, gmv):
        acos = round(spend / revenue * 100, 2) if revenue else DASH
        roas = round(revenue / spend, 2) if spend else DASH
        tacos = round(spend / gmv * 100, 2) if gmv else DASH
        return acos, roas, tacos

    rows = []
    tot_spend = tot_orders = tot_revenue = 0.0
    has_daily_ads = False
    for r in daily.itertuples():
        day = pd.to_datetime(r.Date).date()
        ad = ad_by_date.get(day)
        if ad is not None:
            spend, orders, revenue = ad
            tot_spend += spend
            tot_orders += orders
            tot_revenue += revenue
            has_daily_ads = True
            acos, roas, tacos = _ratios(spend, orders, revenue, r.GMV)
        else:
            spend = orders = revenue = acos = roas = tacos = DASH
        rows.append({
            "Date": day.isoformat(),
            "Spend": spend,
            "Ad Orders": orders,
            "Ad Sales": revenue,
            "ACOS": acos,
            "ROAS": roas,
            "Qty Sold": int(r.Units),
            "OV Sales": float(r.GMV),
            "T-ACOS": tacos,
            "AOV": round(float(r.GMV) / r.Units, 2) if r.Units else DASH,
            "Flag": PARTIAL_FLAG if day == summary["partial_date"] else "",
        })
    if has_daily_ads:
        t_acos, t_roas, t_tacos = _ratios(
            tot_spend, tot_orders, tot_revenue, summary["total_gmv"])
        tot = {"Spend": tot_spend, "Ad Orders": tot_orders, "Ad Sales": tot_revenue,
               "ACOS": t_acos, "ROAS": t_roas, "T-ACOS": t_tacos}
    else:
        tot = {"Spend": DASH, "Ad Orders": DASH, "Ad Sales": DASH,
               "ACOS": DASH, "ROAS": DASH, "T-ACOS": DASH}
    rows.append({
        "Date": "TOTAL",
        **tot,
        "Qty Sold": int(summary["total_units"]),
        "OV Sales": float(summary["total_gmv"]),
        "AOV": round(summary["total_gmv"] / summary["total_units"], 2)
               if summary["total_units"] else DASH,
        "Flag": "",
    })
    return pd.DataFrame(rows, columns=CASA_TRACKER_COLS), summary


def daily_growth_summary(sales):
    """Best / worst day-over-day growth days (full days only — the partial
    day's ~-99% would swamp the ranking) and a 7-day vs previous-7-day
    comparison, computed from the daily sales series itself. The 7v7 needs
    14 full days; with fewer, it reports 'not enough days' instead of a
    misleading partial comparison."""
    if sales is None or sales.empty or "Date" not in sales.columns:
        return {}
    daily, full, window_label, partial = sales_window(sales)
    if daily.empty or full.empty:
        return {}
    out = {"summary": _tracker_summary(daily, full, window_label, partial)}
    full = full.copy()
    full["Units DoD %"] = full["Units"].pct_change() * 100
    full["GMV DoD %"] = full["GMV"].pct_change() * 100
    for col, key in [("Units DoD %", "units"), ("GMV DoD %", "gmv")]:
        s = full[col].dropna()
        if s.empty:
            out[f"best_{key}"] = None
            out[f"worst_{key}"] = None
        else:
            bi, wi = s.idxmax(), s.idxmin()
            out[f"best_{key}"] = (full.loc[bi, "Date"].date(), float(s.loc[bi]))
            out[f"worst_{key}"] = (full.loc[wi, "Date"].date(), float(s.loc[wi]))
    if len(full) >= 14:
        last7 = full.iloc[-7:]
        prev7 = full.iloc[-14:-7]
        out["seven_vs_seven"] = {
            "last7_units": float(last7["Units"].sum()),
            "prev7_units": float(prev7["Units"].sum()),
            "last7_gmv": float(last7["GMV"].sum()),
            "prev7_gmv": float(prev7["GMV"].sum()),
            "label": (f"{last7['Date'].iloc[0].date()} to {last7['Date'].iloc[-1].date()} vs "
                      f"{prev7['Date'].iloc[0].date()} to {prev7['Date'].iloc[-1].date()}"),
        }
    else:
        out["seven_vs_seven"] = None
        out["seven_vs_seven_note"] = (
            f"Not enough days — {len(full)} full days in the window, "
            "a 7-day vs previous-7-day comparison needs 14."
        )
    return out


# --------------------------------------------------------------------------
# Growth
# --------------------------------------------------------------------------
GROWTH_METRICS = ["Spend", "Revenue", "Orders", "Ad ROAS", "Overall GMV", "TACOS"]


def growth_overall_table(cmp):
    """Overall growth: current (base month) vs previous month, one row per
    metric, from the same comparison_window() the sidebar uses."""
    ct = comparison_table(cmp)
    return ct[ct["Metric"].isin(GROWTH_METRICS)].reset_index(drop=True)


def _growth_change(cur, prev, fmt):
    """(change_str, pct_str) for a growth row — '—' when a side is missing."""
    d = fmt_delta(cur, prev, fmt)
    if d is None:
        return "—", "—"
    if " (" in d and d.endswith(")"):
        return d[:-1].split(" (", 1)
    return d, "—"


def category_growth_table(ads, sales, base_key):
    """Per-category Spend / Revenue / Overall GMV, base month vs previous
    month, with absolute and % change. Categories come from Product rows
    or Category-level rows joined to the sales file's SKU Sub Category, as
    the Category tab does. Missing sides show a dash with the reason."""
    if base_key is None:
        return pd.DataFrame()
    base_key = int(base_key)
    prev_key = prev_month_key(base_key)
    base_label = month_label(base_key // 100, base_key % 100)
    prev_label = month_label(prev_key // 100, prev_key % 100)
    cat_ads = pd.DataFrame()
    if ads is not None and not ads.empty:
        pa = category_level_ads(ads)
        if not pa.empty:
            cat_ads = aggregate_ads(pa, ["MonthKey", "Category"])
    cat_sales = pd.DataFrame()
    if sales is not None and not sales.empty:
        cs = sales[sales["SKU_Sub_Category"] != ""]
        if not cs.empty:
            cat_sales = (
                cs.groupby(["MonthKey", "SKU_Sub_Category"])
                .agg(Overall_GMV=("GMV", "sum"))
                .reset_index()
                .rename(columns={"SKU_Sub_Category": "Category"})
            )
    cats = set()
    if not cat_ads.empty and "Category" in cat_ads.columns:
        cats |= set(cat_ads["Category"])
    if not cat_sales.empty and "Category" in cat_sales.columns:
        cats |= set(cat_sales["Category"])

    def _val(df, mk, cat, col):
        if df.empty:
            return None
        sub = df[(df["MonthKey"] == mk) & (df["Category"] == cat)]
        return float(sub.iloc[0][col]) if not sub.empty else None

    rows = []
    for cat in sorted(cats):
        row = {"Category": cat}
        for label, col, src in [("Spend", "Spend", cat_ads),
                                ("Revenue", "Revenue", cat_ads),
                                ("Overall GMV", "Overall_GMV", cat_sales)]:
            cur = _val(src, base_key, cat, col)
            prev = _val(src, prev_key, cat, col)
            chg, pct = _growth_change(cur, prev, inr)
            row[f"{label} ({base_label})"] = inr(cur) if cur is not None else "—"
            row[f"{label} ({prev_label})"] = inr(prev) if prev is not None else "—"
            row[f"{label} Δ"] = chg
            row[f"{label} Δ %"] = pct
        rows.append(row)
    return pd.DataFrame(rows)


def product_growth_tables(ads, base_key):
    """Top 5 growers and top 5 decliners by Revenue change vs previous
    month, from Product-level ad rows. Products with rows in only one month
    have no change to rank and are left out. Returns
    (growers_df, decliners_df, note)."""
    if ads is None or ads.empty or base_key is None:
        return pd.DataFrame(), pd.DataFrame(), "No product-level ad data"
    base_key = int(base_key)
    prev_key = prev_month_key(base_key)
    base_label = month_label(base_key // 100, base_key % 100)
    prev_label = month_label(prev_key // 100, prev_key % 100)
    pa = ads[ads["Level"] == "product"]
    if pa.empty:
        return pd.DataFrame(), pd.DataFrame(), "No product-level ad rows"
    agg = aggregate_ads(pa, ["MonthKey", "ProductID", "ProductName"])
    cur = agg[agg["MonthKey"] == base_key].set_index(["ProductID", "ProductName"])
    prev = agg[agg["MonthKey"] == prev_key].set_index(["ProductID", "ProductName"])
    only_one = sorted(set(cur.index) ^ set(prev.index))
    both = cur.join(prev, suffixes=("_cur", "_prev"), how="inner")
    if both.empty:
        return pd.DataFrame(), pd.DataFrame(), "No product has rows in both months"

    def _frame(sub):
        rows = []
        for (pid, name), r in sub.iterrows():
            chg, pct = _growth_change(r["Revenue_cur"], r["Revenue_prev"], inr)
            rows.append({
                "Product": name,
                f"Revenue ({base_label})": inr(r["Revenue_cur"]),
                f"Revenue ({prev_label})": inr(r["Revenue_prev"]),
                "Revenue Δ": chg,
                "Revenue Δ %": pct,
                f"Spend ({base_label})": inr(r["Spend_cur"]),
                f"Spend ({prev_label})": inr(r["Spend_prev"]),
            })
        return pd.DataFrame(rows)

    both = both.assign(Revenue_Change=both["Revenue_cur"] - both["Revenue_prev"])
    growers = _frame(both[both["Revenue_Change"] > 0].sort_values("Revenue_Change", ascending=False).head(5))
    decliners = _frame(both[both["Revenue_Change"] < 0].sort_values("Revenue_Change").head(5))
    note = ""
    if only_one:
        names = [n for _, n in only_one]
        note = ("No change to rank for products with rows in only one month: "
                + ", ".join(names))
    return growers, decliners, note


# --------------------------------------------------------------------------
# Data checks
# --------------------------------------------------------------------------
def reconcile_levels(ads, month_key):
    """Campaign vs Product vs Category vs Keyword vs City totals for one month."""
    sub = ads[ads["MonthKey"] == month_key] if month_key is not None else ads
    rows = []
    for ad in sorted(sub["AdType"].unique()):
        a = sub[sub["AdType"] == ad]
        base = None
        for level in ("campaign", "product", "category", "keyword", "city"):
            t = totals_dict(a[a["Level"] == level])
            if level == "campaign":
                base = t
            diff_spend = t["Spend"] - base["Spend"] if base else 0
            diff_rev = t["Revenue"] - base["Revenue"] if base else 0
            rows.append({
                "Ad Type": ad,
                "Level": level.capitalize(),
                "Rows": int((a["Level"] == level).sum()),
                "Spend (₹)": t["Spend"],
                "Revenue (₹)": t["Revenue"],
                "Orders": t["Orders"],
                "Spend diff vs Campaign (₹)": diff_spend if level != "campaign" else 0,
                "Revenue diff vs Campaign (₹)": diff_rev if level != "campaign" else 0,
                "Note": {
                    "campaign": "Authoritative for headlines",
                    "product": "Should match Campaign; gaps = restated / missing rows",
                    "category": "Category x Campaign — should match Campaign; gaps = restated / missing rows",
                    "keyword": "Subset by design — keyword rows never cover all spend",
                    "city": "Short / unreliable some months — never the totals source",
                }[level],
            })
    return pd.DataFrame(rows)


def restatement_check(sp_product, dump_product, month_key, month_label_):
    """Standalone SP Product file vs performance-report Product Dump for one
    month, matched on (Campaign_name, ProductID)."""
    if sp_product is None or sp_product.empty or dump_product is None or dump_product.empty:
        return None
    sp = sp_product[sp_product["MonthKey"] == month_key]
    dp = dump_product[dump_product["MonthKey"] == month_key]
    if sp.empty or dp.empty:
        return None
    key = ["CampaignName", "ProductID"]
    m = sp.merge(dp, on=key, suffixes=("_file", "_dump"))
    sp_keys = set(map(tuple, sp[key].values))
    dp_keys = set(map(tuple, dp[key].values))
    file_only = sp[[tuple(r) not in dp_keys for r in sp[key].values]]
    dump_only = dp[[tuple(r) not in sp_keys for r in dp[key].values]]
    return {
        "month": month_label_,
        "matched_keys": int(len(m)),
        "file_spend": float(m["Spend_file"].sum()),
        "dump_spend": float(m["Spend_dump"].sum()),
        "file_revenue": float(m["Revenue_file"].sum()),
        "dump_revenue": float(m["Revenue_dump"].sum()),
        "file_orders": float(m["Orders_file"].sum()),
        "dump_orders": float(m["Orders_dump"].sum()),
        "file_only_keys": int(len(file_only)),
        "file_only_spend": float(file_only["Spend"].sum()),
        "dump_only_keys": int(len(dump_only)),
        "dump_only_spend": float(dump_only["Spend"].sum()),
    }


# --------------------------------------------------------------------------
# UI
# --------------------------------------------------------------------------
CSS = """
<style>
.metric-card {
    background: linear-gradient(135deg, #f8fafc 0%, #eef2f7 100%);
    border: 1px solid #cbd5e1;
    border-radius: 8px;
    padding: 10px 12px;
    box-shadow: 0 1px 2px 0 rgba(0, 0, 0, 0.02);
    text-align: left;
    margin-bottom: 8px;
    height: 72px;
    display: flex;
    flex-direction: column;
    justify-content: center;
}
.metric-title {
    color: #475569;
    font-size: 10px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.05em;
    margin-bottom: 2px;
    white-space: nowrap;
}
.metric-value {
    color: #0f172a;
    font-size: 15px;
    font-weight: 700;
    line-height: 1.1;
    white-space: nowrap;
}
.metric-sub {
    color: #64748b;
    font-size: 10px;
    font-weight: 600;
    line-height: 1.25;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
}
.metric-card.tall {
    height: 92px;
}
.stButton button, .stDownloadButton button {
    background-color: #1e3a5f !important;
    color: #ffffff !important;
    border: 1px solid #1e3a5f !important;
}
.stButton button span, .stDownloadButton button span,
.stButton button p, .stDownloadButton button p {
    color: #ffffff !important;
}
div[data-testid="stPills"] button[aria-pressed="true"] {
    background-color: #1e3a5f !important;
    color: #ffffff !important;
    border-color: #1e3a5f !important;
}
div[data-testid="stPills"] button[aria-pressed="true"] span,
div[data-testid="stPills"] button[aria-pressed="true"] p,
div[data-testid="stPills"] button[aria-pressed="true"] div {
    color: #ffffff !important;
}
div[data-testid="stFileUploader"] section {
    padding: 4px 8px;
    min-height: 0;
}
</style>
"""


def inr(x):
    try:
        return f"₹{float(x):,.0f}"
    except Exception:
        return "₹0"


def kpi_cards(metrics):
    """metrics: list of (title, value) — 4 per row."""
    for start in range(0, len(metrics), 4):
        row = metrics[start:start + 4]
        cols = st.columns(4)
        for col, (title, val) in zip(cols, row):
            with col:
                st.markdown(
                    f'<div class="metric-card">'
                    f'<div class="metric-title">{title}</div>'
                    f'<div class="metric-value">{val}</div></div>',
                    unsafe_allow_html=True,
                )


def comparison_kpi_cards(cards):
    """cards: list of dicts {title, current, vs_label, vs_value, delta, note}.
    4 per row; the small line shows the comparison value and the delta."""
    for start in range(0, len(cards), 4):
        row = cards[start:start + 4]
        cols = st.columns(4)
        for col, c in zip(cols, row):
            line = f"vs {c['vs_label']}: {c['vs_value']}"
            if c.get("delta"):
                line += f" · {c['delta']}"
            if c.get("note"):
                line += f" — {c['note']}"
            with col:
                st.markdown(
                    f'<div class="metric-card tall">'
                    f'<div class="metric-title">{c["title"]}</div>'
                    f'<div class="metric-value">{c["current"]}</div>'
                    f'<div class="metric-sub">{line}</div></div>',
                    unsafe_allow_html=True,
                )


def build_comparison_cards(cmp):
    """Eight KPI cards for a comparison window: current value, comparison
    value, delta. A missing side shows a dash with the reason, never a zero
    presented as real."""
    cur, c = cmp["current"], cmp["compare"]

    def aval(side, key):
        return side["ads"][key] if side["ads"] else None

    def card(title, fmt, cur_v, cmp_v, cur_note, cmp_note):
        note = cur_note if cur_v is None else (cmp_note if cmp_v is None else None)
        return {
            "title": title,
            "current": fmt(cur_v) if cur_v is not None else "—",
            "vs_label": c["label"],
            "vs_value": fmt(cmp_v) if cmp_v is not None else "—",
            "delta": fmt_delta(cur_v, cmp_v, fmt),
            "note": note,
        }

    return [
        card("Spend", inr, aval(cur, "Spend"), aval(c, "Spend"),
             cur["ads_note"], c["ads_note"]),
        card("Revenue", inr, aval(cur, "Revenue"), aval(c, "Revenue"),
             cur["ads_note"], c["ads_note"]),
        card("Orders", lambda x: f"{x:,.0f}", aval(cur, "Orders"), aval(c, "Orders"),
             cur["ads_note"], c["ads_note"]),
        card("Ad ROAS", lambda x: f"{x:.2f}x", aval(cur, "ROAS"), aval(c, "ROAS"),
             cur["ads_note"], c["ads_note"]),
        card("Overall GMV", inr, cur["sales_gmv"], c["sales_gmv"],
             cur["sales_note"], c["sales_note"]),
        card("TACOS", lambda x: f"{x:.2f}%", cur["tacos"], c["tacos"],
             cur["tacos_note"], c["tacos_note"]),
        card("TROAS", lambda x: f"{x:.2f}x", cur["troas"], c["troas"],
             cur["tacos_note"], c["tacos_note"]),
        card("CPC", lambda x: f"₹{x:.2f}", aval(cur, "CPC"), aval(c, "CPC"),
             cur["ads_note"], c["ads_note"]),
    ]


def month_options(df):
    """Chronologically sorted [(MonthKey, MonthLabel)] present in a frame."""
    if df is None or df.empty or "MonthKey" not in df.columns:
        return []
    sub = df[df["MonthKey"].notna()].drop_duplicates(["MonthKey", "MonthLabel"])
    sub = sub.sort_values("MonthKey")
    return [(int(r.MonthKey), r.MonthLabel) for r in sub.itertuples()]


def month_filter(df, key, label="Month"):
    """Dropdown filter; returns (filtered_df, selected_label)."""
    opts = month_options(df)
    if not opts:
        return df, "Period total"
    labels = ["All months"] + [lab for _, lab in opts]
    sel = st.selectbox(label, labels, key=key)
    if sel == "All months":
        return df, sel
    mk = {lab: k for k, lab in opts}[sel]
    return df[df["MonthKey"] == mk], sel


def entity_table(df, entity_cols, key_prefix, search_label="Search"):
    """Month filter + search + sortable table + CSV download for an entity."""
    if df is None or df.empty:
        st.info("No rows for this view yet — upload the matching file type.")
        return
    fdf, _ = month_filter(df, f"{key_prefix}_month")
    q = st.text_input(search_label, key=f"{key_prefix}_search")
    if q:
        mask = fdf[entity_cols[0]].astype(str).str.contains(q, case=False, na=False)
        for c in entity_cols[1:]:
            if c in fdf.columns:
                mask = mask | fdf[c].astype(str).str.contains(q, case=False, na=False)
        fdf = fdf[mask]
    st.dataframe(fdf, width="stretch", hide_index=True)
    st.caption(f"{len(fdf):,} rows shown. Tables scroll horizontally when wide.")
    st.download_button(
        "Download this table (CSV)",
        data=fdf.to_csv(index=False).encode("utf-8"),
        file_name=f"zepto_{key_prefix}.csv",
        mime="text/csv",
        key=f"{key_prefix}_csv",
    )


def show_daily_ads_block(ads, sales):
    """Daily ad metrics where daily ad dates exist, else the monthly /
    period summary — never invented daily values. (The canonical ads frame
    carries no Date column, so the daily branch only runs if one is ever
    added; until then the summary is shown. Without the column guard this
    block would crash with a KeyError the first time daily ad dates appear.)"""
    st.subheader("Ad metrics — daily or summary?")
    ad_daily = pd.DataFrame()
    if ads is not None and not ads.empty:
        ad_daily = ads[ads["PeriodKind"] == "date"]
    if not ad_daily.empty and "Date" in ad_daily.columns:
        ad_d = (
            ad_daily.groupby("Date")
            .agg(Spend=("Spend", "sum"), Revenue=("Revenue", "sum"),
                 Orders=("Orders", "sum"))
            .reset_index()
        )
        st.line_chart(ad_d.set_index("Date")[["Spend", "Revenue"]])
        st.dataframe(ad_d, width="stretch", hide_index=True)
    else:
        st.info(
            "No uploaded ads file carries daily dates, so ad metrics "
            "are shown as a monthly / period summary instead of a "
            "daily series — nothing is invented at daily grain."
        )
        summ = monthly_summary(ads, sales)
        if not summ.empty:
            st.dataframe(
                summ[["AdType", "MonthLabel", "Spend", "Revenue",
                      "Orders", "ROAS"]],
                width="stretch", hide_index=True,
            )


def load_uploads(sp_files, sb_files, sales_files, inv_files):
    """Parse every upload. Returns dict of frames + a source log."""
    ads_frames, sales_frames, inv_frames = [], [], []
    sources = []  # (file, kind, sheets/rows note)

    def ingest(files, ad_type, kind):
        for f in files:
            try:
                sheets = read_uploaded(f.name, f.getvalue())
            except Exception as e:
                st.sidebar.error(f"Could not read {f.name}: {e}")
                continue
            is_report = len(sheets) > 1
            for sheet_name, raw in sheets:
                if raw is None or raw.empty:
                    continue
                df = clean_frame(raw)
                if df.empty:
                    continue
                level = classify_ads_level(df)
                if level is None:
                    cols = ", ".join(str(c) for c in df.columns)
                    if len(cols) > 500:
                        cols = cols[:500] + " …"
                    sources.append((f.name, kind, f"Sheet '{sheet_name}': skipped (no ads level) — columns: {cols}"))
                    continue
                ads_frames.append(standardise_ads(
                    df, level, ad_type, f.name, sheet_name,
                    "report" if is_report else "standalone",
                ))
                sources.append((f.name, kind, f"Sheet '{sheet_name}': {level} ({len(df)} rows)"))

    ingest(sp_files, "SP", "SP Ads")
    ingest(sb_files, "SB", "SB Ads")

    for f in sales_files:
        try:
            sheets = read_uploaded(f.name, f.getvalue())
        except Exception as e:
            st.sidebar.error(f"Could not read {f.name}: {e}")
            continue
        for sheet_name, raw in sheets:
            if raw is None or raw.empty:
                continue
            df = clean_frame(raw)
            if is_sales_file(df):
                sales_frames.append(standardise_sales(df, f.name))
                sources.append((f.name, "Overall Sales", f"{len(df)} rows"))
            else:
                sources.append((f.name, "Overall Sales", "Skipped — not a sales file (no GMV / Units columns)"))

    for f in inv_files:
        try:
            sheets = read_uploaded(f.name, f.getvalue())
        except Exception as e:
            st.sidebar.error(f"Could not read {f.name}: {e}")
            continue
        for sheet_name, raw in sheets:
            if raw is None or raw.empty:
                continue
            df = clean_frame(raw)
            if is_inventory_file(df):
                inv_frames.append(standardise_inventory(df, f.name))
                sources.append((f.name, "Inventory", f"{len(df)} rows"))
            else:
                sources.append((f.name, "Inventory", "Skipped — not an inventory file (no Units / SKU Code / City)"))

    ads = pd.concat(ads_frames, ignore_index=True) if ads_frames else pd.DataFrame()
    sales = pd.concat(sales_frames, ignore_index=True) if sales_frames else pd.DataFrame()
    inv = pd.concat(inv_frames, ignore_index=True) if inv_frames else pd.DataFrame()
    return ads, sales, inv, sources


NAV_OPTIONS = [
    "📊 Overview", "📅 Monthly Analysis", "🎯 Campaign", "📦 Product",
    "🏷️ Category", "🔍 Keyword", "🏙️ City", "📦 Inv Overview",
    "📈 Daily DRR Trend", "🗓️ Daily Tracker", "📈 Growth", "✅ Data Checks",
]


def main():
    st.set_page_config(page_title=APP_TITLE, page_icon="📊", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    st.title("📊 Zepto Ads, Sales & Inventory Analysis")
    st.markdown(
        "Sponsored Products + Sponsored Brands, overall sales, TACOS, "
        "inventory DRR / DOH. Every number is computed from your uploads — "
        "nothing is typed, averaged from row ratios, or invented."
    )

    if "uploader_epoch" not in st.session_state:
        st.session_state.uploader_epoch = 0
    ep = st.session_state.uploader_epoch

    # ---- Sidebar: 4 compact bulk uploaders -------------------------------
    st.sidebar.header("📁 Upload Files")
    st.sidebar.caption("Bulk upload — xlsx, xls and csv. SP and SB stay separate.")
    sp_files = st.sidebar.file_uploader(
        "SP Ads files", type=["xlsx", "xls", "csv"], accept_multiple_files=True,
        key=f"sp_{ep}",
        help="Sponsored Products reports (Campaign / Product / Category / Keyword / City). Multi-sheet performance reports go here too — PCA rows are split out as Sponsored Brands.",
    )
    sb_files = st.sidebar.file_uploader(
        "SB Ads files", type=["xlsx", "xls", "csv"], accept_multiple_files=True,
        key=f"sb_{ep}",
        help="Sponsored Brands reports (Campaign / Product / Category / Keyword / City).",
    )
    sales_files = st.sidebar.file_uploader(
        "Overall Sales files", type=["xlsx", "xls", "csv"], accept_multiple_files=True,
        key=f"sales_{ep}",
        help="Overall sales / GMV files with Date, SKU and City.",
    )
    inv_files = st.sidebar.file_uploader(
        "Inventory files", type=["xlsx", "xls", "csv"], accept_multiple_files=True,
        key=f"inv_{ep}",
        help="Inventory snapshot: City x SKU with Units on hand.",
    )
    for label, files in [
        ("SP", sp_files), ("SB", sb_files),
        ("Sales", sales_files), ("Inventory", inv_files),
    ]:
        if files:
            st.sidebar.caption(f"{label}: {len(files)} file(s) — " + ", ".join(f.name for f in files))
    if st.sidebar.button("Clear all uploads"):
        st.session_state.uploader_epoch += 1
        st.rerun()

    if not (sp_files or sb_files or sales_files or inv_files):
        st.info(
            "👈 Upload files in the sidebar to load the dashboard. "
            "SP Ads first, then SB Ads, Overall Sales and Inventory — "
            "each tab tells you which file it needs."
        )
        return

    ads, sales, inv, sources = load_uploads(sp_files, sb_files, sales_files, inv_files)
    raw_ads = ads.copy()  # pre-dedupe, for Data Checks

    # ---- Period assignment for files with no date ------------------------
    dated_labels = sorted({lab for _, lab in month_options(ads) + month_options(sales)})
    period_total_sources = []
    if not ads.empty:
        period_total_sources = sorted(
            ads[ads["PeriodKind"] == "none"]["SourceFile"].unique()
        )
    assignments = {}
    if period_total_sources:
        st.sidebar.subheader("🗓️ Period for dateless files")
        st.sidebar.caption(
            "These files carry no Date / Duration column, so their month is "
            "unknown. Assign one, or leave as Period total."
        )
        for src in period_total_sources:
            opts = ["Period total (no month)"] + dated_labels
            default = 0
            if len(dated_labels) == 1:
                default = 1
            sel = st.sidebar.selectbox(
                f"{src}", opts, index=default, key=f"period_{src}"
            )
            assignments[src] = sel
        for src, sel in assignments.items():
            if sel != "Period total (no month)":
                mk = None
                for cand in month_options(ads) + month_options(sales):
                    if cand[1] == sel:
                        mk = cand[0]
                        break
                if mk is not None:
                    mask = (ads["SourceFile"] == src) & (ads["PeriodKind"] == "none")
                    ads.loc[mask, "Year"] = mk // 100
                    ads.loc[mask, "Month"] = mk % 100
                    ads.loc[mask, "MonthKey"] = mk
                    ads.loc[mask, "MonthLabel"] = sel
                    ads.loc[mask, "PeriodKind"] = "assigned"
                    ads.loc[mask, "PeriodLabel"] = f"{sel} — assigned by user (no date in file)"

    ads, overlap_log = dedupe_ads(ads)

    # ---- Shared aggregates (headline level only — no double-counting) ----
    ads_h = headline_ads(ads)

    # ---- Sidebar: Comparison — base month + target type ------------------
    cmp = None
    cmp_months = sorted({k: lab for k, lab in month_options(ads_h) + month_options(sales)}.items())
    if cmp_months:
        st.sidebar.subheader("⚖️ Comparison")
        base_label_sel = st.sidebar.selectbox(
            "Base month", [lab for _, lab in cmp_months],
            index=len(cmp_months) - 1, key="cmp_base",
            help="Every comparison is re-based on this month.",
        )
        base_key = {lab: k for k, lab in cmp_months}[base_label_sel]
        target = st.sidebar.radio(
            "Compare against", TARGET_TYPES, key="cmp_target",
            help="This month = the base month (MTD). Previous month = the "
                 "calendar month before the base month. Last 30 days = the 30 "
                 "days ending on the latest sales date. Selective days compares "
                 "the same days of the base and previous months.",
        )
        sel_start, sel_end = 1, 8
        if target == "Selective days vs previous month":
            sel_start = st.sidebar.number_input("Start day", 1, 31, 1, key="cmp_start")
            sel_end = st.sidebar.number_input("End day", 1, 31, 8, key="cmp_end")
        cmp = comparison_window(target, base_key, sel_start, sel_end, ads_h, sales)

    def r0(df, col):
        return float(df.iloc[0][col]) if df is not None and not df.empty else 0.0

    period_text = "Period total"
    if not ads.empty and ads["MonthKey"].notna().any():
        labs = sorted({lab for _, lab in month_options(ads)})
        period_text = ", ".join(labs)
    elif not sales.empty and sales["MonthKey"].notna().any():
        period_text = ", ".join(sorted({lab for _, lab in month_options(sales)}))

    # ---- Pill navigation (main area, under the title) --------------------
    # st.pills sits in the middle of the page so sections are one click
    # away without scrolling back to the top. Jump buttons set nav_request
    # (a plain session-state key); it is consumed here, before the pills
    # widget is created, so the requested section opens on the next run.
    if "nav" not in st.session_state:
        st.session_state.nav = NAV_OPTIONS[0]
    if st.session_state.get("nav_request"):
        st.session_state.nav = st.session_state.nav_request
        st.session_state.nav_request = None
    nav = st.pills(
        "Navigate", NAV_OPTIONS, key="nav",
        required=True, label_visibility="collapsed",
    )
    if not nav:
        nav = NAV_OPTIONS[0]

    # ============================ OVERVIEW ================================
    if nav == "📊 Overview":
        st.header("Overview")
        st.caption(
            f"Period covered: {period_text}. "
            f"Files: {', '.join(sorted({s[0] for s in sources})) if sources else 'none'}."
        )
        jc1, jc2, jc3 = st.columns(3)
        with jc1:
            if st.button("Open Daily Tracker", key="jump_daily"):
                st.session_state.nav_request = "🗓️ Daily Tracker"
        with jc2:
            if st.button("Open Growth", key="jump_growth"):
                st.session_state.nav_request = "📈 Growth"
        with jc3:
            if st.button("Open Data Checks", key="jump_checks"):
                st.session_state.nav_request = "✅ Data Checks"
        if ads_h.empty:
            st.info("Upload SP or SB Ads files to see ad performance.")
        else:
            # KPIs follow the sidebar Comparison controls (base month +
            # target type). Each card shows the current window, the
            # comparison window and the delta — never a zero for a missing side.
            if cmp is None:
                st.info(
                    "No dated data to compare yet — assign a month to a "
                    "dateless file in the sidebar."
                )
            else:
                comparison_kpi_cards(build_comparison_cards(cmp))
                cur, c = cmp["current"], cmp["compare"]
                st.caption(
                    f"Current window: {cur['label']}. Comparison window: "
                    f"{c['label']}. Ads: {cur['ads_note']}. Sales: "
                    f"{cur['sales_note']}. TACOS / TROAS only on an exact "
                    "matched month — ad data is monthly, so Last 30 days and "
                    "Selective days show full-month ad totals, never daily "
                    "values. Ad ROAS = revenue / spend and CPC = spend / "
                    "clicks, recomputed from summed totals."
                )
            win_ads = pd.DataFrame()
            if cmp is not None and cmp["current"]["ads_keys"]:
                win_ads = ads_h[ads_h["MonthKey"].isin(cmp["current"]["ads_keys"])]
            by_type = aggregate_ads(win_ads, ["AdType", "MonthLabel"]) if not win_ads.empty else pd.DataFrame()
            if not by_type.empty:
                st.subheader("Spend & revenue by ad type and month")
                cols = ["AdType", "MonthLabel", "Impressions", "Clicks", "CPC", "CPM",
                        "Spend", "Orders", "Revenue", "ROAS", "ACOS", "CTR", "CVR",
                        "Atc", "Same_skus", "Other_skus", "Halo%"]
                st.dataframe(by_type[cols], width="stretch", hide_index=True)
                st.caption("SP and SB are never mixed into one headline without the Ad Type label.")

    # ======================== MONTHLY ANALYSIS ============================
    elif nav == "📅 Monthly Analysis":
        st.header("Monthly Analysis")
        mom = monthly_summary(ads, sales)
        if mom.empty:
            st.info(
                "No dated ad rows yet. Upload a file with a Duration or Date "
                "column (e.g. the multi-sheet performance report) or assign a "
                "month to a dateless file in the sidebar."
            )
        else:
            st.subheader("Month-on-month (computed from your files)")
            show_cols = [
                "AdType", "MonthLabel", "Impressions", "Clicks", "CPC", "CPM",
                "Spend", "Orders", "Revenue", "ROAS", "ACOS", "Overall_GMV",
                "TACOS", "TROAS", "Spend MoM %", "Revenue MoM %",
                "Orders MoM %", "ROAS MoM %",
            ]
            st.dataframe(
                mom[show_cols].rename(columns={"Overall_GMV": "Overall Sales (₹)"}),
                width="stretch", hide_index=True,
            )
            st.caption(
                "MoM % is change vs the previous month for the same ad type. "
                "Months with no rows are gaps — Sep'26 and Oct'26, for example, "
                "have no rows in the Marvel Tea performance report and are not shown."
            )
            if cmp is not None:
                st.subheader(
                    f"Comparison — {cmp['current']['label']} vs {cmp['compare']['label']}"
                )
                st.dataframe(comparison_table(cmp), width="stretch", hide_index=True)
                st.caption(
                    "Ad totals are exact months for This month / Previous month. "
                    "For Last 30 days and Selective days, ad totals are the "
                    "full months overlapping the window — ad data is monthly, "
                    "never daily. TACOS / TROAS appear only on an exact matched month."
                )
            st.subheader("Trend charts — choose months")
            years = sorted(mom["Year"].unique())
            base_year = cmp["base_key"] // 100 if cmp and cmp["base_key"] else years[-1]
            year_idx = years.index(base_year) if base_year in years else len(years) - 1
            year = st.selectbox("Calendar year", years, index=year_idx, key="mom_year")
            my = mom[mom["Year"] == year].copy()
            month_opts = [lab for _, lab in month_options(my)]
            base_lab = cmp["base_label"] if cmp else None
            default_months = [base_lab] if base_lab in month_opts else month_opts
            chosen = st.multiselect(
                "Months to plot", month_opts, default=default_months, key="mom_months"
            )
            plot = my[my["MonthLabel"].isin(chosen)].sort_values("MonthKey")
            if plot.empty:
                st.info("Select at least one month to plot.")
            else:
                for ad in sorted(plot["AdType"].unique()):
                    p = plot[plot["AdType"] == ad].set_index("MonthLabel")
                    st.markdown(f"**{ad} — Spend, Revenue, Overall Sales (₹)**")
                    st.line_chart(p[["Spend", "Revenue", "Overall_GMV"]].fillna(0))
                    st.markdown(f"**{ad} — ROAS (x), TACOS (%), CPC (₹)**")
                    st.line_chart(p[["ROAS", "TACOS", "CPC"]].fillna(0))
                    st.markdown(f"**{ad} — Orders**")
                    st.line_chart(p[["Orders"]])

    # ============================ CAMPAIGN ================================
    elif nav == "🎯 Campaign":
        st.header("Campaign")
        if ads.empty:
            st.info("Upload SP or SB Ads files to see campaigns.")
        else:
            camp = aggregate_ads(
                ads[ads["Level"] == "campaign"],
                ["AdType", "MonthLabel", "MonthKey", "CampaignName",
                 "CampaignType", "Status"],
            )
            st.caption("Campaign is the authoritative level for headline totals.")
            entity_table(
                camp,
                ["CampaignName", "CampaignType"],
                "campaign", search_label="Search campaign",
            )

    # ============================= PRODUCT =================================
    elif nav == "📦 Product":
        st.header("Product")
        if ads.empty:
            st.info("Upload SP Ads files (Product level) to see products.")
        else:
            prod = aggregate_ads(
                ads[ads["Level"] == "product"],
                ["AdType", "MonthLabel", "MonthKey", "ProductID",
                 "ProductName", "Category"],
            )
            st.caption(
                "Product rows join to overall sales and inventory on ProductID "
                "= SKU Number = SKU Code."
            )
            entity_table(
                prod, ["ProductName", "ProductID", "Category"],
                "product", search_label="Search product",
            )

    # ============================= CATEGORY ================================
    elif nav == "🏷️ Category":
        st.header("Category")
        if ads.empty and sales.empty:
            st.info("Upload SP Ads files (Product or Category level) and Overall Sales files.")
        else:
            cat_ads = pd.DataFrame()
            if not ads.empty:
                pa = category_level_ads(ads)
                if not pa.empty:
                    cat_ads = aggregate_ads(
                        pa, ["AdType", "MonthLabel", "MonthKey", "Category"]
                    )
            cat_sales = pd.DataFrame()
            if not sales.empty:
                cs = sales[sales["SKU_Sub_Category"] != ""]
                if not cs.empty:
                    cat_sales = (
                        cs.groupby(["SKU_Sub_Category", "MonthLabel", "MonthKey"])
                        .agg(Overall_GMV=("GMV", "sum"),
                             Overall_Units=("Units", "sum"))
                        .reset_index()
                        .rename(columns={"SKU_Sub_Category": "Category"})
                    )
            if cat_ads.empty and cat_sales.empty:
                st.info("No category data — upload a Product file with a Category column or a Category-level file.")
            else:
                if not cat_ads.empty and not cat_sales.empty:
                    cat = cat_ads.merge(
                        cat_sales, on=["Category", "MonthLabel", "MonthKey"],
                        how="outer",
                    )
                elif not cat_ads.empty:
                    cat = cat_ads
                else:
                    cat = cat_sales
                for c in METRIC_COLS + ["Overall_GMV", "Overall_Units"]:
                    if c not in cat.columns:
                        cat[c] = 0
                cat = add_metrics(cat.fillna({c: 0 for c in METRIC_COLS}))
                cat["TACOS"] = (cat["Spend"] / cat["Overall_GMV"].replace(0, np.nan) * 100).fillna(0)
                cat["TROAS"] = (cat["Overall_GMV"] / cat["Spend"].replace(0, np.nan)).fillna(0)
                st.caption(
                    "Category comes from the Product file's Category column "
                    "or from a Category-level file; overall GMV per category "
                    "comes from the sales file's SKU Sub Category. The two "
                    "agree for Marvel Tea."
                )
                entity_table(
                    cat, ["Category"], "category", search_label="Search category",
                )

    # ============================= KEYWORD =================================
    elif nav == "🔍 Keyword":
        st.header("Keyword")
        if ads.empty:
            st.info("Upload SP or SB Ads files (Keyword level) to see keywords.")
        else:
            kw = aggregate_ads(
                ads[ads["Level"] == "keyword"],
                ["AdType", "MonthLabel", "MonthKey", "KeywordName",
                 "KeywordMatchType", "CampaignName"],
            )
            st.caption("Keyword is a subset — it never covers all ad spend.")
            entity_table(
                kw, ["KeywordName", "CampaignName"],
                "keyword", search_label="Search keyword",
            )

    # =============================== CITY ==================================
    elif nav == "🏙️ City":
        st.header("City")
        if ads.empty:
            st.info("Upload SP Ads files (City level) to see cities.")
        else:
            ct = aggregate_ads(
                ads[ads["Level"] == "city"],
                ["AdType", "MonthLabel", "MonthKey", "City"],
            )
            st.caption(
                "City totals can be short or unreliable in some months — never "
                "the source for headline totals."
            )
            entity_table(ct, ["City"], "city", search_label="Search city")

    # =========================== INV OVERVIEW ==============================
    elif nav == "📦 Inv Overview":
        st.header("Inv Overview")
        if inv.empty:
            st.info("Upload an Inventory file (City x SKU, Units on hand).")
        elif sales.empty:
            st.info(
                "Upload an Overall Sales file too — DRR is estimated from units "
                "sold in the sales window."
            )
        else:
            inv_tbl, window_label, partial, city_detail = inv_overview(sales, inv)
            st.caption(
                f"Sales window for DRR: {window_label}. Inventory is a snapshot "
                "with no date in the file, so DOH is estimated against that "
                "snapshot. DRR (est.) = units sold in window / days in window; "
                "DOH (est.) = inventory units / DRR."
            )
            if partial:
                st.warning(f"Partial trailing day excluded from DRR: {partial}")
            if inv_tbl.empty:
                st.info("No SKUs matched between inventory and sales.")
            else:
                st.dataframe(inv_tbl, width="stretch", hide_index=True)
                st.caption(
                    "Status: Out of stock (0 units) · Low (<15 days of cover) · "
                    "OK (15–90 days) · Overstocked (>90 days)."
                )
                st.download_button(
                    "Download Inv Overview (CSV)",
                    data=inv_tbl.to_csv(index=False).encode("utf-8"),
                    file_name="zepto_inv_overview.csv",
                    mime="text/csv",
                    key="inv_csv",
                )
            with st.expander("Inventory by city (SKU x City)"):
                st.dataframe(city_detail, width="stretch", hide_index=True)

    # ========================= DAILY DRR TREND =============================
    elif nav == "📈 Daily DRR Trend":
        st.header("Daily DRR Trend")
        if sales.empty:
            st.info("Upload an Overall Sales file with a Date column for daily trends.")
        else:
            daily = daily_sales_series(sales)
            dmin, dmax = daily["Date"].min(), daily["Date"].max()
            start, end = st.date_input(
                "Date range", value=(dmin, dmax),
                min_value=dmin, max_value=dmax, key="daily_range",
            )
            sel = daily[(daily["Date"] >= start) & (daily["Date"] <= end)]
            st.subheader("Daily units sold (= daily DRR, units/day)")
            st.line_chart(sel.set_index("Date")[["Units Sold"]])
            st.subheader("Daily overall GMV (₹)")
            st.line_chart(sel.set_index("Date")[["Overall GMV (₹)"]])
            st.dataframe(sel, width="stretch", hide_index=True)
            st.download_button(
                "Download daily trend (CSV)",
                data=sel.to_csv(index=False).encode("utf-8"),
                file_name="zepto_daily_drr_trend.csv",
                mime="text/csv",
                key="daily_csv",
            )
            show_daily_ads_block(ads, sales)

    # ========================== DAILY TRACKER ==============================
    elif nav == "🗓️ Daily Tracker":
        st.header("Daily Tracker")
        if sales.empty:
            st.info("Upload an Overall Sales file with a Date column for daily tracking.")
        else:
            dt, dsum = daily_tracker_table(sales, ads)
            st.subheader("MTD summary")
            kpi_cards([
                ("Total Units", f"{dsum['total_units']:,.0f}"),
                ("Total GMV", inr(dsum["total_gmv"])),
                ("Full Days", f"{dsum['full_days']}"),
                ("Avg Daily Units", f"{dsum['avg_daily_units']:,.1f}"),
            ])
            kpi_cards([
                ("Avg Daily GMV", inr(dsum["avg_daily_gmv"])),
                ("Best Day", f"{dsum['best_day']} ({dsum['best_day_units']:,.0f} units)" if dsum["best_day"] else "—"),
                ("Worst Full Day", f"{dsum['worst_full_day']} ({dsum['worst_full_day_units']:,.0f} units)" if dsum["worst_full_day"] else "—"),
            ])
            st.subheader("One row per day")
            st.dataframe(dt, width="stretch", hide_index=True)
            cap = f"Sales window: {dsum['window_label']}."
            if dsum.get("partial_date"):
                cap += (f" The partial day ({dsum['partial_date']}) is flagged "
                        "above and excluded from the averages and the DRR "
                        "denominator.")
            cap += (" Ad columns (Spend, Ad Orders, Ad Sales, ACOS, ROAS, "
                    "T-ACOS) come only from daily ad rows; Zepto ad files "
                    "are monthly or period totals, so they show '—' here — "
                    "monthly ad spend is never spread across days.")
            st.caption(cap)
            if dsum.get("partial_note"):
                st.warning(f"Partial trailing day excluded from DRR: {dsum['partial_note']}")
            st.download_button(
                "Download daily tracker (CSV)",
                data=dt.to_csv(index=False).encode("utf-8"),
                file_name="zepto_daily_tracker.csv",
                mime="text/csv",
                key="daily_tracker_csv",
            )
            show_daily_ads_block(ads, sales)

    # ============================== GROWTH =================================
    elif nav == "📈 Growth":
        st.header("Growth")
        if cmp is None:
            st.info(
                "No dated data to compare yet — assign a month to a "
                "dateless file in the sidebar."
            )
        else:
            base_key = cmp["base_key"]
            mtd_g = comparison_window("This month (MTD)", base_key, 1, 8, ads_h, sales)
            st.subheader(f"Overall growth — {mtd_g['current']['label']} vs {mtd_g['compare']['label']}")
            gt = growth_overall_table(mtd_g)
            st.dataframe(gt, width="stretch", hide_index=True)
            st.caption(
                "Current = the sidebar base month (MTD); comparison = the "
                "previous month. A dash means that side has no data — never "
                "a zero presented as real."
            )
            st.download_button(
                "Download overall growth (CSV)",
                data=gt.to_csv(index=False).encode("utf-8"),
                file_name="zepto_growth_overall.csv",
                mime="text/csv",
                key="growth_overall_csv",
            )
            g30 = comparison_window("Last 30 days", base_key, 1, 8, ads_h, sales)
            st.subheader(f"Last 30 days vs previous 30 days — {g30['current']['label']} vs {g30['compare']['label']}")
            gt30 = growth_overall_table(g30)
            st.dataframe(gt30, width="stretch", hide_index=True)
            st.caption(
                f"Ad side: {g30['current']['ads_note']}. TACOS / TROAS "
                "appear only on an exact matched month, so they are dashes "
                "here — ad data is monthly, never daily."
            )
            st.download_button(
                "Download 30-day growth (CSV)",
                data=gt30.to_csv(index=False).encode("utf-8"),
                file_name="zepto_growth_last30days.csv",
                mime="text/csv",
                key="growth_30d_csv",
            )
            st.subheader("Daily growth")
            if sales.empty:
                st.info("Upload an Overall Sales file with a Date column for daily growth.")
            else:
                dg = daily_growth_summary(sales)
                if dg:
                    rows = []
                    for label, key in [("Best day-over-day units growth", "best_units"),
                                       ("Worst day-over-day units growth", "worst_units"),
                                       ("Best day-over-day GMV growth", "best_gmv"),
                                       ("Worst day-over-day GMV growth", "worst_gmv")]:
                        v = dg.get(key)
                        rows.append({
                            "Measure": label,
                            "Date": str(v[0]) if v else "—",
                            "Day-over-day %": f"{v[1]:+.1f}%" if v else "—",
                        })
                    st.dataframe(pd.DataFrame(rows), width="stretch", hide_index=True)
                    st.caption("Full days only — the partial day's ~-99% is not a real growth signal.")
                    if dg.get("seven_vs_seven"):
                        s7 = dg["seven_vs_seven"]
                        u_chg = ((s7["last7_units"] - s7["prev7_units"]) / s7["prev7_units"] * 100
                                 if s7["prev7_units"] else None)
                        g_chg = ((s7["last7_gmv"] - s7["prev7_gmv"]) / s7["prev7_gmv"] * 100
                                 if s7["prev7_gmv"] else None)
                        st.dataframe(pd.DataFrame([{
                            "Window": s7["label"],
                            "Units (last 7 days)": f"{s7['last7_units']:,.0f}",
                            "Units (previous 7 days)": f"{s7['prev7_units']:,.0f}",
                            "Units change %": f"{u_chg:+.1f}%" if u_chg is not None else "—",
                            "GMV (last 7 days)": inr(s7["last7_gmv"]),
                            "GMV (previous 7 days)": inr(s7["prev7_gmv"]),
                            "GMV change %": f"{g_chg:+.1f}%" if g_chg is not None else "—",
                        }]), width="stretch", hide_index=True)
                    else:
                        st.info(dg.get("seven_vs_seven_note", "Not enough days for a 7-day vs previous-7-day comparison."))
            st.subheader("Per-category growth")
            cat_g = category_growth_table(ads, sales, base_key)
            if cat_g.empty:
                st.info("No category data for these months.")
            else:
                st.dataframe(cat_g, width="stretch", hide_index=True)
                st.caption(
                    "Categories from the Product file's Category column joined "
                    "to the sales file's SKU Sub Category. A dash means that "
                    "category has no data in that month."
                )
                st.download_button(
                    "Download category growth (CSV)",
                    data=cat_g.to_csv(index=False).encode("utf-8"),
                    file_name="zepto_growth_category.csv",
                    mime="text/csv",
                    key="growth_category_csv",
                )
            st.subheader("Per-product growth — top 5 growers and decliners by Revenue")
            growers, decliners, gnote = product_growth_tables(ads, base_key)
            if growers.empty and decliners.empty:
                st.info(gnote or "No product has rows in both months.")
            else:
                if not growers.empty:
                    st.markdown("**Top growers (Revenue change vs previous month)**")
                    st.dataframe(growers, width="stretch", hide_index=True)
                if not decliners.empty:
                    st.markdown("**Top decliners (Revenue change vs previous month)**")
                    st.dataframe(decliners, width="stretch", hide_index=True)
                if gnote:
                    st.caption(gnote)
                parts = []
                if not growers.empty:
                    parts.append(growers.assign(Direction="Grower"))
                if not decliners.empty:
                    parts.append(decliners.assign(Direction="Decliner"))
                if parts:
                    st.download_button(
                        "Download product growth (CSV)",
                        data=pd.concat(parts, ignore_index=True).to_csv(index=False).encode("utf-8"),
                        file_name="zepto_growth_product.csv",
                        mime="text/csv",
                        key="growth_product_csv",
                    )

    # =========================== DATA CHECKS ===============================
    elif nav == "✅ Data Checks":
        st.header("Data Checks")
        st.subheader("Files loaded")
        if sources:
            st.dataframe(
                pd.DataFrame(sources, columns=["File", "Uploader", "What was read"]),
                width="stretch", hide_index=True,
            )
        skipped = [s for s in sources if "skipped" in s[2].lower()]
        if skipped:
            st.subheader("Files not recognised")
            st.dataframe(
                pd.DataFrame(skipped, columns=["File", "Uploader", "What was read"]),
                width="stretch", hide_index=True,
            )
            st.caption(
                "These sheets matched no report level, so they change no "
                "number. Check the columns shown — a renamed or missing "
                "header is the usual cause."
            )
        st.caption(
            "Ad-type rule: CampaignType PCA = Sponsored Brands, all other "
            "campaign types = Sponsored Products; on Product / Keyword rows "
            "the SB_ campaign prefix marks Sponsored Brands. Otherwise the "
            "uploader (SP Ads vs SB Ads) decides."
        )
        if overlap_log:
            st.subheader("Overlap handling — standalone files vs performance report")
            st.dataframe(pd.DataFrame(overlap_log), width="stretch", hide_index=True)
            st.caption(
                "For months covered by both, standalone rows are kept and "
                "report rows are dropped, so December is not double-counted."
            )
        if not ads.empty:
            st.subheader("Reconciliation — Campaign vs Product vs Category vs Keyword vs City")
            st.caption(
                "Compared WITHIN each source, so the report's own levels are "
                "checked against each other and standalone files are not mixed "
                "into the report's levels."
            )
            opts = month_options(ads)
            if opts:
                sel_lab = st.selectbox(
                    "Month", [lab for _, lab in opts],
                    index=len(opts) - 1, key="check_month",
                )
                mk = {lab: k for k, lab in opts}[sel_lab]
                rec_frames = []
                for kind in sorted(raw_ads["SourceKind"].unique()):
                    r = reconcile_levels(raw_ads[raw_ads["SourceKind"] == kind], mk)
                    if not r.empty:
                        r.insert(0, "Source", kind)
                        rec_frames.append(r)
                if rec_frames:
                    st.dataframe(
                        pd.concat(rec_frames, ignore_index=True),
                        width="stretch", hide_index=True,
                    )
                else:
                    st.info("No rows for this month in any source.")
                st.caption(
                    "Campaign is authoritative. Keyword is a subset by design. "
                    "City can be short or unreliable — it never outranks "
                    "Campaign or Product."
                )
            st.subheader("Restatement check — standalone SP Product file vs report Product Dump")
            sp_prod = raw_ads[
                (raw_ads["SourceKind"] == "standalone")
                & (raw_ads["Level"] == "product") & (raw_ads["AdType"] == "SP")
            ]
            dp_prod = raw_ads[
                (raw_ads["SourceKind"] == "report")
                & (raw_ads["Level"] == "product") & (raw_ads["AdType"] == "SP")
            ]
            sp_months = set(sp_prod["MonthKey"].dropna().unique())
            dp_months = set(dp_prod["MonthKey"].dropna().unique())
            common = sorted(sp_months & dp_months)
            if common:
                rows = []
                for mk in common:
                    r = restatement_check(sp_prod, dp_prod, mk, month_label(mk // 100, mk % 100))
                    if r:
                        rows.append({
                            "Month": r["month"],
                            "Matched keys": r["matched_keys"],
                            "File spend (₹)": r["file_spend"],
                            "Dump spend (₹)": r["dump_spend"],
                            "Spend diff (₹)": r["file_spend"] - r["dump_spend"],
                            "File revenue (₹)": r["file_revenue"],
                            "Dump revenue (₹)": r["dump_revenue"],
                            "Revenue diff (₹)": r["file_revenue"] - r["dump_revenue"],
                            "File orders": r["file_orders"],
                            "Dump orders": r["dump_orders"],
                            "File-only keys": r["file_only_keys"],
                            "File-only spend (₹)": r["file_only_spend"],
                            "Dump-only keys": r["dump_only_keys"],
                            "Dump-only spend (₹)": r["dump_only_spend"],
                        })
                st.dataframe(pd.DataFrame(rows), width="stretch", hide_index=True)
                st.caption(
                    "A later standalone pull restates values: matched keys differ "
                    "and each source has keys the other lacks. The app shows the "
                    "gap — it never forces the files to match."
                )
            else:
                st.info("No month is covered by both a standalone SP Product file and the report.")
            st.subheader("SB check — standalone SB files vs report PCA rows")
            sb_prod = raw_ads[
                (raw_ads["SourceKind"] == "standalone") & (raw_ads["AdType"] == "SB")
            ]
            pca = raw_ads[
                (raw_ads["SourceKind"] == "report")
                & (raw_ads["Level"] == "campaign")
                & (raw_ads["CampaignType"] == "PCA")
            ]
            sb_months = set(sb_prod["MonthKey"].dropna().unique())
            pca_months = set(pca["MonthKey"].dropna().unique())
            common_sb = sorted(sb_months & pca_months)
            if common_sb:
                rows = []
                for mk in common_sb:
                    s, p = sb_prod[sb_prod["MonthKey"] == mk], pca[pca["MonthKey"] == mk]
                    rows.append({
                        "Month": month_label(mk // 100, mk % 100),
                        "SB file spend (₹)": float(s["Spend"].sum()),
                        "PCA rows spend (₹)": float(p["Spend"].sum()),
                        "Spend diff (₹)": float(s["Spend"].sum() - p["Spend"].sum()),
                        "SB file revenue (₹)": float(s["Revenue"].sum()),
                        "PCA rows revenue (₹)": float(p["Revenue"].sum()),
                        "SB file orders": float(s["Orders"].sum()),
                        "PCA rows orders": float(p["Orders"].sum()),
                    })
                st.dataframe(pd.DataFrame(rows), width="stretch", hide_index=True)
            else:
                st.info("No month is covered by both standalone SB files and report PCA rows.")
        if not inv.empty and not sales.empty:
            st.subheader("Inventory vs sales — SKU coverage")
            inv_skus = set(inv["SKU_Code"].unique())
            sales_skus = set(sales["SKU_Number"].unique())
            st.write(
                f"SKUs in inventory: {len(inv_skus)} · SKUs in sales: {len(sales_skus)} · "
                f"Matched: {len(inv_skus & sales_skus)} · "
                f"Inventory-only: {len(inv_skus - sales_skus)} · "
                f"Sales-only: {len(sales_skus - inv_skus)}"
            )
            if inv_skus - sales_skus:
                st.warning(f"Inventory-only SKUs (no sales rows): {sorted(inv_skus - sales_skus)}")
            if sales_skus - inv_skus:
                st.warning(f"Sales-only SKUs (no inventory rows): {sorted(sales_skus - inv_skus)}")
        if not ads.empty and not sales.empty:
            st.subheader("Ads vs overall sales — window match")
            ad_months = sorted({lab for _, lab in month_options(ads)})
            sales_months = sorted({lab for _, lab in month_options(sales)})
            common_keys = (
                set(ads_h["MonthKey"].dropna().unique())
                & set(sales["MonthKey"].dropna().unique())
            )
            if common_keys:
                c_ads = ads_h[ads_h["MonthKey"].isin(common_keys)]
                c_sales = sales[sales["MonthKey"].isin(common_keys)]
                c_spend = float(c_ads["Spend"].sum())
                c_gmv = float(c_sales["GMV"].sum())
                common_labels = sorted(
                    lab for k, lab in month_options(ads_h) if k in common_keys
                )
                st.write(
                    f"Ad months: {', '.join(ad_months) or 'none dated'} · "
                    f"Sales months: {', '.join(sales_months) or 'none dated'} · "
                    f"Common months: {', '.join(common_labels)} · "
                    f"Combined TACOS on common months: "
                    f"{c_spend / c_gmv * 100:.2f}% "
                    f"(ad spend {inr(c_spend)} / GMV {inr(c_gmv)})"
                )
            else:
                st.write(
                    f"Ad months: {', '.join(ad_months) or 'none dated'} · "
                    f"Sales months: {', '.join(sales_months) or 'none dated'} · "
                    "No month is covered by both — TACOS cannot be computed "
                    "on a matched window."
                )

    # ============================ EXPORT ALL ===============================
    st.markdown("---")
    st.subheader("Export all tabs (Excel workbook)")
    st.download_button(
        "📥 Download all tabs (.xlsx)",
        data=build_workbook(ads, sales, inv),
        file_name="Zepto_Complete_Analysis_All_Tabs.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_all",
    )
    st.caption(
        "One workbook with Overview, Monthly MoM, Campaign, Product, Category, "
        "Keyword, City, Inv Overview, Daily Trend, Daily Tracker, Growth and "
        "Data Checks. Month column included wherever a month exists."
    )


def build_workbook(ads, sales, inv):
    """Styled Excel workbook of every tab (numeric values, soft styling)."""
    import io as _io
    import xlsxwriter  # noqa: F401  (pandas needs the engine registered)

    sheets = {}
    if not ads.empty:
        h = headline_ads(ads)
        sheets["Overview"] = aggregate_ads(h, ["AdType", "MonthLabel"])
        sheets["Monthly_MoM"] = monthly_summary(ads, sales)
        sheets["Campaign"] = aggregate_ads(
            ads[ads["Level"] == "campaign"],
            ["AdType", "MonthLabel", "CampaignName", "CampaignType", "Status"],
        )
        sheets["Product"] = aggregate_ads(
            ads[ads["Level"] == "product"],
            ["AdType", "MonthLabel", "ProductID", "ProductName", "Category"],
        )
        sheets["Keyword"] = aggregate_ads(
            ads[ads["Level"] == "keyword"],
            ["AdType", "MonthLabel", "KeywordName", "KeywordMatchType", "CampaignName"],
        )
        sheets["City"] = aggregate_ads(
            ads[ads["Level"] == "city"], ["AdType", "MonthLabel", "City"]
        )
        pa = category_level_ads(ads)
        if not pa.empty:
            sheets["Category"] = aggregate_ads(
                pa, ["AdType", "MonthLabel", "Category"]
            )
        rec_frames = []
        for mk in sorted(ads["MonthKey"].dropna().unique()):
            rec_frames.append(reconcile_levels(ads, mk))
        if rec_frames:
            sheets["Data_Checks"] = pd.concat(rec_frames, ignore_index=True)
    if not inv.empty and not sales.empty:
        inv_tbl, _, _, city_detail = inv_overview(sales, inv)
        if not inv_tbl.empty:
            sheets["Inv_Overview"] = inv_tbl
        if not city_detail.empty:
            sheets["Inv_by_City"] = city_detail
    if not sales.empty:
        sheets["Daily_Trend"] = daily_sales_series(sales)
        dt, _ = daily_tracker_table(sales, ads)
        if not dt.empty:
            sheets["Daily_Tracker"] = dt
    if not ads.empty:
        base_keys = [k for k, _ in month_options(h) + month_options(sales)]
        if base_keys:
            bk = max(base_keys)
            sheets["Growth"] = growth_overall_table(
                comparison_window("This month (MTD)", bk, 1, 8, h, sales)
            )

    output = _io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        wb = writer.book
        header_fmt = wb.add_format({
            "bg_color": "#E0F2FE", "font_color": "#0F172A", "bold": True,
            "border": 1, "align": "center", "valign": "vcenter",
        })
        left_fmt = wb.add_format({"border": 1, "align": "left", "valign": "vcenter"})
        center_fmt = wb.add_format({"border": 1, "align": "center", "valign": "vcenter"})
        money_fmt = wb.add_format({
            "border": 1, "align": "center", "valign": "vcenter",
            "num_format": "₹#,##0",
        })
        int_fmt = wb.add_format({
            "border": 1, "align": "center", "valign": "vcenter", "num_format": "#,##0",
        })
        float_fmt = wb.add_format({
            "border": 1, "align": "center", "valign": "vcenter", "num_format": "0.00",
        })
        for name, df in sheets.items():
            if df is None or df.empty:
                continue
            df.to_excel(writer, sheet_name=name[:31], index=False)
            ws = writer.sheets[name[:31]]
            for j, col in enumerate(df.columns):
                ws.write(0, j, col, header_fmt)
                width = min(max(len(str(col)) + 2, 12), 42)
                ws.set_column(j, j, width)
            for i in range(len(df)):
                for j, col in enumerate(df.columns):
                    val = df.iat[i, j]
                    if pd.isna(val):
                        ws.write(i + 1, j, "", center_fmt)
                        continue
                    if j == 0 or isinstance(val, str):
                        ws.write(i + 1, j, val, left_fmt)
                    elif col in ("Spend", "Revenue", "CPC", "CPM", "Overall_GMV",
                                 "Overall Sales (₹)", "GMV (window)", "Overall GMV (₹)",
                                 "MTD GMV", "Ad Sales", "OV Sales"):
                        ws.write_number(i + 1, j, float(val), money_fmt)
                    elif col in ("Impressions", "Clicks", "Orders", "Atc",
                                 "Same_skus", "Other_skus", "Units Sold (window)",
                                 "Inventory Units", "Units Sold", "Rows",
                                 "Matched keys", "File-only keys", "Dump-only keys",
                                 "MTD Units", "Ad Orders", "Qty Sold"):
                        ws.write_number(i + 1, j, float(val), int_fmt)
                    elif isinstance(val, (int, float, np.integer, np.floating)):
                        ws.write_number(i + 1, j, float(val), float_fmt)
                    else:
                        ws.write(i + 1, j, val, center_fmt)
    return output.getvalue()


if __name__ == "__main__":
    main()
"""Zepto Ads, Sales & Inventory — Complete Analysis (v2).

Replaces the 630-line "Zepto Weekly Monthly overview" app. Differences that
matter for data correctness:

- No hardcoded or invented numbers anywhere. Every figure comes from an
  uploaded file; empty states name the file type that is missing.
- MoM / WoW tables are COMPUTED from the uploaded data, never typed.
- ROAS / CPC / CPM / CTR / ACOS / CVR are always recomputed from summed
  totals, never averaged from the file's per-row rounded columns (Roas, Cpc,
  Cpm, Ctr) and never from the unexplained Zepto "Robas" column.
- Reads EVERY sheet of a multi-sheet workbook and classifies each sheet
  separately by its columns (Pivot / V sheets match no level and are skipped).
- Month comes from the file's own Duration / Date column first; a filename
  is never trusted for the period. Files with no date at all are labelled
  "Period total" and the user can assign a month to them in the sidebar.
- SP vs SB comes from the uploader the file came through. The one exception
  is the multi-sheet performance report, which carries both: its rows are
  split by CampaignType (PCA = Sponsored Brands, everything else = Sponsored
  Products) and by the SB_ campaign-name prefix on Product / Keyword rows.
- If standalone files and the performance report cover the same month, the
  standalone files win for that month (they are the later pull) and the
  overlap is reported in Data Checks instead of double-counting.
- DRR (estimated) = units sold in the sales window / days in that window.
  A trailing partial day (units < 20% of the median daily units) is flagged
  and excluded from the DRR denominator. DOH (estimated) = inventory units
  on hand / DRR. There is no SINV metric: no supplied file has an SINV
  column, so nothing is invented for it.

Run:  streamlit run app.py
"""

import calendar
import io
import re

import numpy as np
import pandas as pd
import streamlit as st

APP_TITLE = "Zepto Ads, Sales & Inventory Analysis"
METRIC_COLS = [
    "Impressions", "Clicks", "Spend", "Orders",
    "Revenue", "Atc", "Same_skus", "Other_skus",
]
MONTH_ABBR = {
    1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "May", 6: "Jun",
    7: "Jul", 8: "Aug", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dec",
}
MONTH_NUM = {v.lower(): k for k, v in MONTH_ABBR.items()}

DUR_RE = re.compile(r"(?i)(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\s*'?(\d{2,4})")
DAYS_RE = re.compile(r"\(\s*1\s*(?:to|-)\s*(\d{1,2})\s*\)")


# --------------------------------------------------------------------------
# Period helpers
# --------------------------------------------------------------------------
def month_label(year, month):
    return f"{MONTH_ABBR[int(month)]}'{str(int(year))[2:]}"


def normalise_duration(label):
    """'Dec'26( 1 to 8 )' -> {year, month, label, days_covered, raw}.

    Returns None when the label carries no month. days_covered is only set
    when the label itself states a day range, e.g. "( 1 to 8 )".
    """
    if label is None or (isinstance(label, float) and pd.isna(label)):
        return None
    s = str(label).strip()
    m = DUR_RE.search(s)
    if not m:
        return None
    mon = MONTH_NUM[m.group(1).lower()]
    y = int(m.group(2))
    y = 2000 + y if y < 100 else y
    d = DAYS_RE.search(s)
    return {
        "year": y,
        "month": mon,
        "label": month_label(y, mon),
        "days_covered": int(d.group(1)) if d else None,
        "raw": s,
    }


def parse_date_value(v):
    """Parse a sales-file Date (DD-MM-YYYY, ISO, datetime, Excel serial)."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return pd.NaT
    if isinstance(v, pd.Timestamp):
        return v
    try:
        return pd.to_datetime(v, dayfirst=True, errors="coerce")
    except Exception:
        return pd.NaT


# --------------------------------------------------------------------------
# Universal file reading (xlsx / xls / csv, with engine fallbacks)
# --------------------------------------------------------------------------
def read_excel_sheets(name, data):
    """Return [(sheet_name, DataFrame), ...] for an Excel upload."""
    ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    bio = io.BytesIO(data)
    if ext == "xls":
        engines = ("xlrd", "calamine")
    else:
        engines = ("openpyxl", "calamine")
    last_err = None
    for eng in engines:
        try:
            bio.seek(0)
            xls = pd.ExcelFile(bio, engine=eng)
            out = []
            for s in xls.sheet_names:
                try:
                    out.append((s, pd.read_excel(xls, sheet_name=s)))
                except Exception:
                    continue
            return out
        except Exception as e:  # noqa: BLE001 - try next engine
            last_err = e
    raise ValueError(f"Could not read {name}: {last_err}")


def read_csv_df(name, data):
    for enc in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            return pd.read_csv(io.BytesIO(data), encoding=enc)
        except Exception:
            continue
    return pd.DataFrame()


def read_uploaded(name, data):
    """Return [(sheet_name, DataFrame)] for any supported upload."""
    ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    if ext == "csv":
        return [("csv", read_csv_df(name, data))]
    return read_excel_sheets(name, data)


def clean_frame(df):
    """Strip column names, drop empty Unnamed columns and empty rows."""
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    drop = [
        c for c in df.columns
        if c.startswith("Unnamed:") and df[c].isna().all()
    ]
    if drop:
        df = df.drop(columns=drop)
    df = df.dropna(how="all")
    return df


def coerce_num(series):
    return pd.to_numeric(series, errors="coerce").fillna(0)


# --------------------------------------------------------------------------
# Classification
# --------------------------------------------------------------------------
def classify_ads_level(df):
    """Campaign / Product / Keyword / City from columns, or None.

    Pivot and V sheets have no Spend/Revenue + entity-column structure, so
    they return None and are skipped.
    """
    cols = set(df.columns)
    if not {"Spend", "Revenue"}.issubset(cols):
        return None
    if (
        "CampaignName" in cols
        and "CampaignType" in cols
        and "ProductID" not in cols
        and "KeywordName" not in cols
    ):
        return "campaign"
    if "ProductID" in cols or ("ProductName" in cols and "Campaign_name" in cols):
        return "product"
    if "KeywordName" in cols:
        return "keyword"
    if "CityName" in cols:
        return "city"
    return None


def is_sales_file(df):
    cols = set(df.columns)
    return (
        {"Gross Merchandise Value", "Sales (Qty) - Units"}.issubset(cols)
        or ({"SKU Number", "Date"}.issubset(cols) and "Gross Merchandise Value" in cols)
    )


def is_inventory_file(df):
    cols = set(df.columns)
    return (
        {"Units", "SKU Code", "City"}.issubset(cols)
        and "Spend" not in cols
        and "Gross Merchandise Value" not in cols
    )


def derive_ad_type(frame, ad_type_default):
    """SP / SB per row.

    CampaignType PCA = Sponsored Brands, anything else = Sponsored Products
    (Zepto's own type values). On Product / Keyword rows the SB_ campaign
    prefix marks Sponsored Brands. Otherwise the uploader decides.
    """
    n = len(frame)
    out = np.array([ad_type_default] * n, dtype=object)
    if "CampaignType" in frame.columns:
        out = np.where(
            frame["CampaignType"].astype(str).str.strip() == "PCA", "SB", "SP"
        )
    col = None
    for c in ("Campaign_name", "CampaignName"):
        if c in frame.columns:
            col = c
            break
    if col is not None:
        names = frame[col].astype(str)
        sb_mask = names.str.startswith("SB_")
        sp_mask = names.str.startswith(("SPM", "SP_"))
        out = np.where(sb_mask, "SB", np.where(sp_mask, "SP", out))
    return out


# --------------------------------------------------------------------------
# Standardisation — ads
# --------------------------------------------------------------------------
ADS_OUT_COLS = [
    "AdType", "Level", "Entity", "CampaignName", "CampaignType", "Status",
    "ProductID", "ProductName", "Category", "KeywordName",
    "KeywordMatchType", "City", "Year", "Month", "MonthKey", "MonthLabel",
    "DaysCovered", "PeriodKind", "PeriodLabel", "Impressions", "Clicks",
    "Spend", "Orders", "Revenue", "Atc", "Same_skus", "Other_skus",
    "SourceFile", "Sheet", "SourceKind",
]


def standardise_ads(df, level, ad_type_default, source, sheet, source_kind):
    """Normalise one ads sheet to the canonical ads frame.

    Per-row rounded file columns (Roas, Cpc, Cpm, Ctr) and the unexplained
    Robas column are dropped here on purpose: every ratio is recomputed
    from summed totals later. BrandID / Campaign_id are dropped from the
    analysis copy (they stay in the raw download).
    """
    df = clean_frame(df)
    out = pd.DataFrame(index=df.index)
    out["AdType"] = derive_ad_type(df, ad_type_default)
    out["Level"] = level
    out["SourceFile"] = source
    out["Sheet"] = sheet
    out["SourceKind"] = source_kind

    def pick(*names):
        for nm in names:
            if nm in df.columns:
                return df[nm].fillna("")
        return pd.Series([""] * len(df), index=df.index)

    out["CampaignName"] = pick("CampaignName", "Campaign_name")
    out["CampaignType"] = pick("CampaignType")
    out["Status"] = pick("Status")
    out["ProductID"] = pick("ProductID").astype(str).replace("nan", "")
    out["ProductName"] = pick("ProductName")
    out["Category"] = pick("Category")
    out["KeywordName"] = pick("KeywordName")
    out["KeywordMatchType"] = pick("KeywordMatchType")
    out["City"] = pick("CityName")
    # Text columns must never carry NaN: a NaN in a string column breaks
    # st.dataframe's Arrow serialisation ("Expected bytes, got a float").
    for c in ("CampaignName", "CampaignType", "Status", "ProductName",
              "Category", "KeywordName", "KeywordMatchType", "City"):
        out[c] = out[c].fillna("").astype(str)

    entity_col = {
        "campaign": "CampaignName",
        "product": "ProductName",
        "keyword": "KeywordName",
        "city": "City",
    }[level]
    out["Entity"] = out[entity_col].astype(str)

    for c in METRIC_COLS:
        out[c] = coerce_num(df[c]) if c in df.columns else 0

    # --- period ------------------------------------------------------------
    out["Year"] = pd.NA
    out["Month"] = pd.NA
    out["MonthKey"] = pd.NA
    out["MonthLabel"] = "Period total"
    out["DaysCovered"] = pd.NA
    out["PeriodKind"] = "none"
    out["PeriodLabel"] = "Period total (no date in file)"
    dur_col = next((c for c in df.columns if c.lower() == "duration"), None)
    if dur_col is not None:
        parsed = df[dur_col].map(normalise_duration)
        has = parsed.notna()
        out.loc[has, "Year"] = [p["year"] for p in parsed[has]]
        out.loc[has, "Month"] = [p["month"] for p in parsed[has]]
        out.loc[has, "DaysCovered"] = [p["days_covered"] for p in parsed[has]]
        out.loc[has, "PeriodKind"] = "duration"
        out.loc[has, "PeriodLabel"] = [
            f"{p['label']} — from Duration column"
            + (f" (days 1-{p['days_covered']})" if p["days_covered"] else "")
            for p in parsed[has]
        ]
    elif "Date" in df.columns:
        dates = df["Date"].map(parse_date_value)
        has = dates.notna()
        out.loc[has, "Year"] = dates[has].dt.year
        out.loc[has, "Month"] = dates[has].dt.month
        out.loc[has, "PeriodKind"] = "date"
        out.loc[has, "PeriodLabel"] = "Daily dates in file"
    dated = out["Year"].notna()
    out.loc[dated, "MonthLabel"] = [
        month_label(y, m) for y, m in zip(out.loc[dated, "Year"], out.loc[dated, "Month"])
    ]
    out.loc[dated, "MonthKey"] = (
        out.loc[dated, "Year"].astype(int) * 100 + out.loc[dated, "Month"].astype(int)
    )
    # Float with NaN (never pd.NA) so `== month_key` masks never error.
    out["MonthKey"] = pd.to_numeric(out["MonthKey"], errors="coerce")
    return out[ADS_OUT_COLS]


# --------------------------------------------------------------------------
# Standardisation — overall sales and inventory
# --------------------------------------------------------------------------
def standardise_sales(df, source):
    df = clean_frame(df)
    out = pd.DataFrame(index=df.index)
    out["Date"] = df["Date"].map(parse_date_value) if "Date" in df.columns else pd.NaT
    out["SKU_Number"] = df["SKU Number"].astype(str).replace("nan", "") if "SKU Number" in df.columns else ""
    out["SKU_Name"] = df["SKU Name"].fillna("") if "SKU Name" in df.columns else ""
    out["EAN"] = df["EAN"].astype(str).replace("nan", "") if "EAN" in df.columns else ""
    out["SKU_Category"] = df["SKU Category"].fillna("") if "SKU Category" in df.columns else ""
    out["SKU_Sub_Category"] = (
        df["SKU Sub Category"].fillna("") if "SKU Sub Category" in df.columns else ""
    )
    out["Brand"] = df["Brand Name"].fillna("") if "Brand Name" in df.columns else ""
    out["City"] = df["City"].fillna("") if "City" in df.columns else ""
    out["Units"] = coerce_num(df["Sales (Qty) - Units"]) if "Sales (Qty) - Units" in df.columns else 0
    out["MRP"] = coerce_num(df["MRP"]) if "MRP" in df.columns else 0
    out["GMV"] = (
        coerce_num(df["Gross Merchandise Value"])
        if "Gross Merchandise Value" in df.columns
        else 0
    )
    out["Year"] = out["Date"].dt.year
    out["Month"] = out["Date"].dt.month
    out["MonthKey"] = pd.to_numeric(out["Year"] * 100 + out["Month"], errors="coerce")
    out["MonthLabel"] = [
        month_label(y, m) if pd.notna(y) else "Period total"
        for y, m in zip(out["Year"], out["Month"])
    ]
    out["SourceFile"] = source
    return out


def standardise_inventory(df, source):
    df = clean_frame(df)
    out = pd.DataFrame(index=df.index)
    out["City"] = df["City"].fillna("") if "City" in df.columns else ""
    out["SKU_Code"] = df["SKU Code"].astype(str).replace("nan", "") if "SKU Code" in df.columns else ""
    out["SKU_Name"] = df["SKU Name"].fillna("") if "SKU Name" in df.columns else ""
    out["EAN"] = df["EAN"].astype(str).replace("nan", "") if "EAN" in df.columns else ""
    out["SKU_Category"] = df["SKU Category"].fillna("") if "SKU Category" in df.columns else ""
    out["SKU_Sub_Category"] = (
        df["SKU Sub Category"].fillna("") if "SKU Sub Category" in df.columns else ""
    )
    out["Brand"] = df["Brand Name"].fillna("") if "Brand Name" in df.columns else ""
    out["Units"] = coerce_num(df["Units"]) if "Units" in df.columns else 0
    out["SourceFile"] = source
    return out


# --------------------------------------------------------------------------
# Metric computation — always from summed totals
# --------------------------------------------------------------------------
def add_metrics(df):
    """Add CPC/CPM/CTR/ROAS/ACOS/CVR/Halo%/AOV to an already-summed frame."""
    df = df.copy()
    imp = df["Impressions"].replace(0, np.nan)
    clk = df["Clicks"].replace(0, np.nan)
    spend = df["Spend"]
    rev = df["Revenue"].replace(0, np.nan)
    df["CPC"] = (spend / clk).fillna(0)
    df["CPM"] = (spend / imp * 1000).fillna(0)
    df["CTR"] = (df["Clicks"] / imp * 100).fillna(0)
    df["ROAS"] = (df["Revenue"] / spend.replace(0, np.nan)).fillna(0)
    df["ACOS"] = (spend / rev * 100).fillna(0)
    df["CVR"] = (df["Orders"] / clk * 100).fillna(0)
    halo_den = (df["Same_skus"] + df["Other_skus"]).replace(0, np.nan)
    df["Halo%"] = (df["Other_skus"] / halo_den * 100).fillna(0)
    df["AOV"] = (df["Revenue"] / df["Orders"].replace(0, np.nan)).fillna(0)
    return df


def aggregate_ads(df, group_cols):
    """Sum ads metrics by group_cols, then recompute every ratio."""
    if df.empty:
        return pd.DataFrame()
    grouped = df.groupby(group_cols, dropna=False)[METRIC_COLS].sum().reset_index()
    return add_metrics(grouped)


LEVEL_PRIORITY = {"campaign": 0, "product": 1, "keyword": 2, "city": 3}


def headline_ads(ads):
    """One level per (Ad Type, Month): Campaign wins, then Product, then
    Keyword, then City. Without this, headline totals double-count when
    several report levels are loaded for the same month."""
    if ads.empty:
        return ads
    ads = ads.copy()
    ads["_pri"] = ads["Level"].map(LEVEL_PRIORITY).fillna(9)
    bucket = ads["MonthKey"].fillna(-1)
    best = ads.groupby([ads["AdType"], bucket])["_pri"].transform("min")
    return ads[ads["_pri"] == best].drop(columns=["_pri"])


def totals_dict(df):
    """One-row totals dict for a (possibly empty) ads frame."""
    if df is None or df.empty:
        return {c: 0 for c in METRIC_COLS}
    return {c: float(df[c].sum()) for c in METRIC_COLS}


# --------------------------------------------------------------------------
# Overlap handling: standalone files win over the performance report
# --------------------------------------------------------------------------
def dedupe_ads(ads):
    """Drop performance-report rows for (AdType, Year, Month) combos that
    standalone files also cover. Returns (deduped, overlap_log_rows)."""
    if ads.empty or "SourceKind" not in ads.columns:
        return ads, []
    dated = ads[ads["MonthKey"].notna()].copy()
    log = []
    drop_idx = []
    for (ad, mk), grp in dated.groupby(["AdType", "MonthKey"]):
        kinds = set(grp["SourceKind"])
        if {"standalone", "report"}.issubset(kinds):
            rep = grp[grp["SourceKind"] == "report"]
            drop_idx.extend(rep.index.tolist())
            log.append({
                "Ad Type": ad,
                "Month": rep["MonthLabel"].iloc[0],
                "Standalone rows kept": int((grp["SourceKind"] == "standalone").sum()),
                "Report rows dropped": int(len(rep)),
                "Report spend dropped (₹)": float(rep["Spend"].sum()),
                "Report revenue dropped (₹)": float(rep["Revenue"].sum()),
                "Reason": "Standalone files are the later pull for this month",
            })
    if drop_idx:
        ads = ads.drop(index=drop_idx)
    return ads, log


# --------------------------------------------------------------------------
# Monthly summary (computed, with MoM % change)
# --------------------------------------------------------------------------
def monthly_summary(ads, sales):
    """One row per (Ad Type, Year, Month) with MoM change vs previous month.

    TACOS / TROAS join the sales GMV of the same calendar month.
    Only the headline level per (Ad Type, Month) is summed — see
    headline_ads — so months with several loaded levels are not
    double-counted.
    """
    if ads.empty:
        return pd.DataFrame()
    ads = headline_ads(ads)
    dated = ads[ads["MonthKey"].notna()].copy()
    if dated.empty:
        return pd.DataFrame()
    m = aggregate_ads(dated, ["AdType", "Year", "Month", "MonthKey", "MonthLabel"])
    if sales is not None and not sales.empty:
        gmv = (
            sales[sales["MonthKey"].notna()]
            .groupby(["Year", "Month", "MonthKey"])
            .agg(Overall_GMV=("GMV", "sum"), Overall_Units=("Units", "sum"))
            .reset_index()
        )
        m = m.merge(gmv, on=["Year", "Month", "MonthKey"], how="left")
    else:
        m["Overall_GMV"] = np.nan
        m["Overall_Units"] = np.nan
    m["TACOS"] = (m["Spend"] / m["Overall_GMV"] * 100).fillna(0)
    m["TROAS"] = (m["Overall_GMV"] / m["Spend"].replace(0, np.nan)).fillna(0)
    m = m.sort_values(["AdType", "MonthKey"])
    for col, new in [
        ("Spend", "Spend MoM %"), ("Revenue", "Revenue MoM %"),
        ("Orders", "Orders MoM %"), ("ROAS", "ROAS MoM %"),
    ]:
        m[new] = m.groupby("AdType")[col].pct_change() * 100
    return m


# --------------------------------------------------------------------------
# Comparison targets — one shared helper for every comparison display
# --------------------------------------------------------------------------
TARGET_TYPES = [
    "This month (MTD)",
    "Previous month",
    "Last 30 days",
    "Selective days vs previous month",
]
MONTHLY_AD_NOTE = "Full-month totals — ad data is monthly, not daily"


def prev_month_key(mk):
    y, m = int(mk) // 100, int(mk) % 100
    m -= 1
    if m == 0:
        m, y = 12, y - 1
    return y * 100 + m


def _months_in_range(start, end):
    """MonthKeys (YYYYMM) touched by a date range, inclusive."""
    out = []
    y, m = start.year, start.month
    while (y, m) <= (end.year, end.month):
        out.append(y * 100 + m)
        m += 1
        if m == 13:
            m, y = 1, y + 1
    return out


def _side_ads(ads_h, month_keys, exact):
    """Headline ad totals for a set of months. Returns
    (totals_dict_with_metrics or None, note, month labels with data,
    month keys with data)."""
    keys = [int(k) for k in month_keys if k is not None]
    if not keys or ads_h is None or ads_h.empty:
        return None, "No ad data", [], []
    sub = ads_h[ads_h["MonthKey"].isin(keys)]
    if sub.empty:
        labs = ", ".join(month_label(k // 100, k % 100) for k in keys)
        return None, f"No ad data for {labs}", [], []
    have = sorted({int(k) for k in sub["MonthKey"].dropna().unique()})
    missing = [k for k in keys if k not in have]
    m = add_metrics(pd.DataFrame([totals_dict(sub)])).iloc[0].to_dict()
    note = "Exact month totals" if exact else MONTHLY_AD_NOTE
    if missing:
        note += " (" + ", ".join(
            month_label(k // 100, k % 100) for k in missing) + " has no data)"
    return m, note, [month_label(k // 100, k % 100) for k in have], have


def _side_sales_month(sales, mk):
    if sales is None or sales.empty:
        return None, None, "No sales file uploaded"
    sub = sales[sales["MonthKey"] == mk]
    if sub.empty:
        return None, None, f"No sales data for {month_label(mk // 100, mk % 100)}"
    return float(sub["GMV"].sum()), float(sub["Units"].sum()), "Exact month totals"


def _side_sales_range(sales, start, end):
    if sales is None or sales.empty:
        return None, None, "No sales file uploaded"
    if "Date" not in sales.columns:
        return None, None, "Sales file has no Date column"
    d = pd.to_datetime(sales["Date"], errors="coerce")
    sub = sales[(d >= pd.Timestamp(start)) & (d <= pd.Timestamp(end))]
    if sub.empty:
        return None, None, (
            f"No sales data {pd.Timestamp(start).date()} "
            f"to {pd.Timestamp(end).date()}"
        )
    return float(sub["GMV"].sum()), float(sub["Units"].sum()), "Exact daily totals"


def _side_sales_days(sales, year, month, s, e):
    if sales is None or sales.empty:
        return None, None, "No sales file uploaded"
    if "Date" not in sales.columns:
        return None, None, "Sales file has no Date column"
    d = pd.to_datetime(sales["Date"], errors="coerce")
    sub = sales[(d.dt.year == year) & (d.dt.month == month)
                & (d.dt.day >= s) & (d.dt.day <= e)]
    if sub.empty:
        return None, None, f"No sales data {month_label(year, month)} days {s}–{e}"
    return float(sub["GMV"].sum()), float(sub["Units"].sum()), "Exact daily totals"


def _tacos_for(ads_totals, gmv, exact, ads_note, sales_note):
    """TACOS / TROAS only on an exact matched month both sides cover.
    Returns (tacos, troas, note)."""
    if not exact:
        return None, None, "Ad data is monthly — TACOS needs an exact matched month"
    if ads_totals is None:
        return None, None, ads_note
    if gmv is None or gmv == 0:
        return None, None, sales_note
    spend = ads_totals["Spend"]
    if spend == 0:
        return None, None, "No ad spend in this window"
    return spend / gmv * 100, gmv / spend, ""


def _make_side(label, ads_totals, ads_note, ads_months, ads_keys,
               gmv, units, sales_note, tacos, tacos_note, troas):
    return {
        "label": label, "ads": ads_totals, "ads_note": ads_note,
        "ads_months": ads_months, "ads_keys": ads_keys,
        "sales_gmv": gmv, "sales_units": units, "sales_note": sales_note,
        "tacos": tacos, "tacos_note": tacos_note, "troas": troas,
    }


def _empty_side(note):
    return _make_side("—", None, note, [], [], None, None, note, None, note, None)


def _month_side(ads_h, sales, mk, label):
    ads_t, ads_note, ads_months, ads_keys = _side_ads(ads_h, [mk], exact=True)
    gmv, units, sales_note = _side_sales_month(sales, mk)
    tacos, troas, tacos_note = _tacos_for(ads_t, gmv, True, ads_note, sales_note)
    return _make_side(label, ads_t, ads_note, ads_months, ads_keys,
                      gmv, units, sales_note, tacos, tacos_note, troas)


def _range_side(ads_h, sales, start, end, label):
    keys = _months_in_range(start, end)
    ads_t, ads_note, ads_months, ads_keys = _side_ads(ads_h, keys, exact=False)
    gmv, units, sales_note = _side_sales_range(sales, start, end)
    tacos, troas, tacos_note = _tacos_for(ads_t, gmv, False, ads_note, sales_note)
    return _make_side(label, ads_t, ads_note, ads_months, ads_keys,
                      gmv, units, sales_note, tacos, tacos_note, troas)


def comparison_window(target, base_key, sel_start, sel_end, ads_h, sales):
    """One shared helper for every comparison display. Returns the current
    window and the comparison window with labels, totals and granularity
    notes. Ads are monthly (Duration) or period totals — daily ad values are
    never invented; sales are daily where dates exist."""
    s = max(1, min(31, int(sel_start or 1)))
    e = max(1, min(31, int(sel_end or s)))
    if s > e:
        s, e = e, s
    if base_key is None:
        empty = _empty_side("No data uploaded")
        return {"target": target, "base_key": None, "base_label": "—",
                "prev_key": None, "prev_label": "—",
                "sel_start": s, "sel_end": e,
                "current": empty, "compare": empty}
    base_key = int(base_key)
    base_label = month_label(base_key // 100, base_key % 100)
    prev_key = prev_month_key(base_key)
    prev_label = month_label(prev_key // 100, prev_key % 100)
    prev2_key = prev_month_key(prev_key)
    prev2_label = month_label(prev2_key // 100, prev2_key % 100)

    if target == "Previous month":
        cur = _month_side(ads_h, sales, prev_key, f"{prev_label} (previous month)")
        cmp_side = _month_side(ads_h, sales, prev2_key, prev2_label)
    elif target == "Last 30 days":
        if (sales is not None and not sales.empty
                and sales["Date"].notna().any()):
            end = pd.to_datetime(sales["Date"].max())
        else:
            last = calendar.monthrange(base_key // 100, base_key % 100)[1]
            end = pd.Timestamp(base_key // 100, base_key % 100, last)
        start = end - pd.Timedelta(days=29)
        cur = _range_side(ads_h, sales, start, end,
                          f"{start.date()} to {end.date()} (30 days)")
        c_end = start - pd.Timedelta(days=1)
        c_start = c_end - pd.Timedelta(days=29)
        cmp_side = _range_side(ads_h, sales, c_start, c_end,
                               f"{c_start.date()} to {c_end.date()} (30 days)")
    elif target == "Selective days vs previous month":
        y, m = base_key // 100, base_key % 100
        py, pm = prev_key // 100, prev_key % 100
        ads_t, ads_note, ads_months, ads_keys = _side_ads(
            ads_h, [base_key], exact=False)
        gmv, units, sales_note = _side_sales_days(sales, y, m, s, e)
        tacos, troas, tacos_note = _tacos_for(ads_t, gmv, False, ads_note, sales_note)
        cur = _make_side(f"{base_label} days {s}–{e}", ads_t, ads_note,
                         ads_months, ads_keys, gmv, units, sales_note,
                         tacos, tacos_note, troas)
        ads_t2, ads_note2, ads_months2, ads_keys2 = _side_ads(
            ads_h, [prev_key], exact=False)
        gmv2, units2, sales_note2 = _side_sales_days(sales, py, pm, s, e)
        tacos2, troas2, tacos_note2 = _tacos_for(
            ads_t2, gmv2, False, ads_note2, sales_note2)
        cmp_side = _make_side(f"{prev_label} days {s}–{e}", ads_t2, ads_note2,
                              ads_months2, ads_keys2, gmv2, units2, sales_note2,
                              tacos2, tacos_note2, troas2)
    else:  # "This month (MTD)"
        cur = _month_side(ads_h, sales, base_key, f"{base_label} (MTD)")
        cmp_side = _month_side(ads_h, sales, prev_key, prev_label)
    return {"target": target, "base_key": base_key, "base_label": base_label,
            "prev_key": prev_key, "prev_label": prev_label,
            "sel_start": s, "sel_end": e, "current": cur, "compare": cmp_side}


def fmt_delta(cur, cmp_v, fmt):
    """'+₹993 (+1.1%)' or None when either side is missing."""
    if cur is None or cmp_v is None:
        return None
    d = cur - cmp_v
    sign = "+" if d >= 0 else "-"
    abs_txt = sign + fmt(abs(d))
    if cmp_v == 0:
        return abs_txt
    pct = d / abs(cmp_v) * 100
    return f"{abs_txt} ({sign}{abs(pct):.1f}%)"


def comparison_table(cmp):
    """One row per metric: current window vs comparison window with absolute
    and % change. Missing sides show a dash with the reason in Note."""
    cur, c = cmp["current"], cmp["compare"]

    def aval(side, key):
        return side["ads"][key] if side["ads"] else None

    specs = [
        ("Spend", inr, aval(cur, "Spend"), aval(c, "Spend"),
         cur["ads_note"], c["ads_note"]),
        ("Revenue", inr, aval(cur, "Revenue"), aval(c, "Revenue"),
         cur["ads_note"], c["ads_note"]),
        ("Orders", lambda x: f"{x:,.0f}", aval(cur, "Orders"), aval(c, "Orders"),
         cur["ads_note"], c["ads_note"]),
        ("Ad ROAS", lambda x: f"{x:.2f}x", aval(cur, "ROAS"), aval(c, "ROAS"),
         cur["ads_note"], c["ads_note"]),
        ("CPC", lambda x: f"₹{x:.2f}", aval(cur, "CPC"), aval(c, "CPC"),
         cur["ads_note"], c["ads_note"]),
        ("Overall GMV", inr, cur["sales_gmv"], c["sales_gmv"],
         cur["sales_note"], c["sales_note"]),
        ("TACOS", lambda x: f"{x:.2f}%", cur["tacos"], c["tacos"],
         cur["tacos_note"], c["tacos_note"]),
        ("TROAS", lambda x: f"{x:.2f}x", cur["troas"], c["troas"],
         cur["tacos_note"], c["tacos_note"]),
    ]
    rows = []
    for metric, fmt, cv, pv, cnote, pnote in specs:
        d = fmt_delta(cv, pv, fmt)
        if d is None:
            abs_part, pct_part = "—", "—"
        elif " (" in d and d.endswith(")"):
            abs_part, pct_part = d[:-1].split(" (", 1)
        else:
            abs_part, pct_part = d, "—"
        note = ""
        if cv is None:
            note = cnote
        elif pv is None:
            note = pnote
        rows.append({
            "Metric": metric,
            f"Current — {cur['label']}": fmt(cv) if cv is not None else "—",
            f"Comparison — {c['label']}": fmt(pv) if pv is not None else "—",
            "Change": abs_part,
            "Change %": pct_part,
            "Note": note,
        })
    return pd.DataFrame(rows)


# --------------------------------------------------------------------------
# Inventory overview: DRR (estimated) and DOH (estimated)
# --------------------------------------------------------------------------
def sales_window(sales):
    """Full sales window, flagging a trailing partial day.

    A trailing day is partial when its units are under 20% of the median
    daily units of the other days. Returns (daily_df, full_days_df,
    window_label, partial_label_or_None).
    """
    daily = (
        sales.dropna(subset=["Date"])
        .groupby("Date")
        .agg(Units=("Units", "sum"), GMV=("GMV", "sum"))
        .reset_index()
        .sort_values("Date")
    )
    partial = None
    full = daily
    if len(daily) >= 3:
        last = daily.iloc[-1]
        med = daily.iloc[:-1]["Units"].median()
        if med > 0 and last["Units"] < 0.2 * med:
            partial = (
                f"{last['Date'].date()}: {int(last['Units'])} units, "
                f"₹{last['GMV']:,.0f} — partial day, excluded from DRR"
            )
            full = daily.iloc[:-1]
    if full.empty:
        label = "No full sales days"
    else:
        d0, d1 = full["Date"].iloc[0], full["Date"].iloc[-1]
        label = f"{d0.date()} to {d1.date()} ({len(full)} days)"
    return daily, full, label, partial


def inv_overview(sales, inv):
    """Per-SKU inventory vs sales: DRR (est.) = units / days, DOH (est.) =
    inventory units / DRR. No SINV: no file carries an SINV column."""
    if inv is None or inv.empty:
        return pd.DataFrame(), "", None, pd.DataFrame()
    daily, full, window_label, partial = sales_window(sales)
    n_days = len(full)
    per_sku_sold = pd.DataFrame()
    if not full.empty and not sales.empty:
        win = sales[sales["Date"].isin(full["Date"])]
        per_sku_sold = (
            win.groupby(["SKU_Number", "SKU_Name", "SKU_Sub_Category"])
            .agg(Units_Sold=("Units", "sum"), GMV=("GMV", "sum"))
            .reset_index()
        )
    per_sku_inv = (
        inv.groupby(["SKU_Code", "SKU_Name", "SKU_Sub_Category"])
        .agg(Inv_Units=("Units", "sum"), Cities=("City", "nunique"))
        .reset_index()
    )
    top_cities = (
        inv.groupby(["SKU_Code", "City"])["Units"].sum().reset_index()
        .sort_values(["SKU_Code", "Units"], ascending=[True, False])
    )
    top_city_str = {}
    for code, grp in top_cities.groupby("SKU_Code"):
        top3 = grp.head(3)
        top_city_str[code] = "; ".join(
            f"{r.City} ({int(r.Units)})" for r in top3.itertuples()
        )
    out = per_sku_inv.merge(
        per_sku_sold, left_on="SKU_Code", right_on="SKU_Number", how="left"
    )
    out["Units_Sold"] = out["Units_Sold"].fillna(0)
    out["GMV"] = out["GMV"].fillna(0)
    out["DRR (est.)"] = (out["Units_Sold"] / n_days) if n_days else 0
    out["DOH (est.)"] = np.where(
        out["DRR (est.)"] > 0, out["Inv_Units"] / out["DRR (est.)"], np.nan
    )

    def status(row):
        if row["Inv_Units"] <= 0:
            return "Out of stock"
        if pd.isna(row["DOH (est.)"]):
            return "No sales in window"
        if row["DOH (est.)"] < 15:
            return "Low (<15 days)"
        if row["DOH (est.)"] > 90:
            return "Overstocked (>90 days)"
        return "OK"

    out["Status"] = out.apply(status, axis=1)
    out["Top Cities (units)"] = out["SKU_Code"].map(top_city_str).fillna("")
    out = out.rename(columns={
        "SKU_Name_x": "SKU Name", "SKU_Sub_Category_x": "Category",
        "Inv_Units": "Inventory Units", "Cities": "Cities Stocked",
        "Units_Sold": "Units Sold (window)", "GMV": "GMV (window)",
    })
    cols = [
        "SKU Name", "Category", "Inventory Units", "Cities Stocked",
        "Top Cities (units)", "Units Sold (window)", "GMV (window)",
        "DRR (est.)", "DOH (est.)", "Status",
    ]
    city_detail = (
        inv.groupby(["SKU_Name", "SKU_Sub_Category", "City"])["Units"]
        .sum().reset_index()
        .rename(columns={"SKU_Name": "SKU Name", "SKU_Sub_Category": "Category",
                         "Units": "Inventory Units"})
        .sort_values(["SKU Name", "Inventory Units"], ascending=[True, False])
    )
    return out[cols].sort_values("Inventory Units", ascending=False), window_label, partial, city_detail


# --------------------------------------------------------------------------
# Daily series
# --------------------------------------------------------------------------
def daily_sales_series(sales):
    daily, full, window_label, partial = sales_window(sales)
    if daily.empty:
        return pd.DataFrame()
    daily = daily.copy()
    daily["DRR (units/day)"] = daily["Units"]
    daily["Date"] = pd.to_datetime(daily["Date"]).dt.date
    return daily.rename(columns={"Units": "Units Sold", "GMV": "Overall GMV (₹)"})


# --------------------------------------------------------------------------
# Data checks
# --------------------------------------------------------------------------
def reconcile_levels(ads, month_key):
    """Campaign vs Product vs Keyword vs City totals for one month."""
    sub = ads[ads["MonthKey"] == month_key] if month_key is not None else ads
    rows = []
    for ad in sorted(sub["AdType"].unique()):
        a = sub[sub["AdType"] == ad]
        base = None
        for level in ("campaign", "product", "keyword", "city"):
            t = totals_dict(a[a["Level"] == level])
            if level == "campaign":
                base = t
            diff_spend = t["Spend"] - base["Spend"] if base else 0
            diff_rev = t["Revenue"] - base["Revenue"] if base else 0
            rows.append({
                "Ad Type": ad,
                "Level": level.capitalize(),
                "Rows": int((a["Level"] == level).sum()),
                "Spend (₹)": t["Spend"],
                "Revenue (₹)": t["Revenue"],
                "Orders": t["Orders"],
                "Spend diff vs Campaign (₹)": diff_spend if level != "campaign" else 0,
                "Revenue diff vs Campaign (₹)": diff_rev if level != "campaign" else 0,
                "Note": {
                    "campaign": "Authoritative for headlines",
                    "product": "Should match Campaign; gaps = restated / missing rows",
                    "keyword": "Subset by design — keyword rows never cover all spend",
                    "city": "Short / unreliable some months — never the totals source",
                }[level],
            })
    return pd.DataFrame(rows)


def restatement_check(sp_product, dump_product, month_key, month_label_):
    """Standalone SP Product file vs performance-report Product Dump for one
    month, matched on (Campaign_name, ProductID)."""
    if sp_product is None or sp_product.empty or dump_product is None or dump_product.empty:
        return None
    sp = sp_product[sp_product["MonthKey"] == month_key]
    dp = dump_product[dump_product["MonthKey"] == month_key]
    if sp.empty or dp.empty:
        return None
    key = ["CampaignName", "ProductID"]
    m = sp.merge(dp, on=key, suffixes=("_file", "_dump"))
    sp_keys = set(map(tuple, sp[key].values))
    dp_keys = set(map(tuple, dp[key].values))
    file_only = sp[[tuple(r) not in dp_keys for r in sp[key].values]]
    dump_only = dp[[tuple(r) not in sp_keys for r in dp[key].values]]
    return {
        "month": month_label_,
        "matched_keys": int(len(m)),
        "file_spend": float(m["Spend_file"].sum()),
        "dump_spend": float(m["Spend_dump"].sum()),
        "file_revenue": float(m["Revenue_file"].sum()),
        "dump_revenue": float(m["Revenue_dump"].sum()),
        "file_orders": float(m["Orders_file"].sum()),
        "dump_orders": float(m["Orders_dump"].sum()),
        "file_only_keys": int(len(file_only)),
        "file_only_spend": float(file_only["Spend"].sum()),
        "dump_only_keys": int(len(dump_only)),
        "dump_only_spend": float(dump_only["Spend"].sum()),
    }


# --------------------------------------------------------------------------
# UI
# --------------------------------------------------------------------------
CSS = """
<style>
.metric-card {
    background: linear-gradient(135deg, #f8fafc 0%, #eef2f7 100%);
    border: 1px solid #cbd5e1;
    border-radius: 8px;
    padding: 10px 12px;
    box-shadow: 0 1px 2px 0 rgba(0, 0, 0, 0.02);
    text-align: left;
    margin-bottom: 8px;
    height: 72px;
    display: flex;
    flex-direction: column;
    justify-content: center;
}
.metric-title {
    color: #475569;
    font-size: 10px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.05em;
    margin-bottom: 2px;
    white-space: nowrap;
}
.metric-value {
    color: #0f172a;
    font-size: 15px;
    font-weight: 700;
    line-height: 1.1;
    white-space: nowrap;
}
.metric-sub {
    color: #64748b;
    font-size: 10px;
    font-weight: 600;
    line-height: 1.25;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
}
.metric-card.tall {
    height: 92px;
}
.stButton button, .stDownloadButton button {
    background-color: #1e3a5f !important;
    color: #ffffff !important;
    border: 1px solid #1e3a5f !important;
}
.stButton button span, .stDownloadButton button span,
.stButton button p, .stDownloadButton button p {
    color: #ffffff !important;
}
.stTabs [data-baseweb="tab"][aria-selected="true"] {
    background-color: #1e3a5f !important;
    color: #ffffff !important;
    border-radius: 6px 6px 0 0;
}
.stTabs [data-baseweb="tab"][aria-selected="true"] span,
.stTabs [data-baseweb="tab"][aria-selected="true"] p,
.stTabs [data-baseweb="tab"][aria-selected="true"] div {
    color: #ffffff !important;
}
div[data-testid="stFileUploader"] section {
    padding: 4px 8px;
    min-height: 0;
}
</style>
"""


def inr(x):
    try:
        return f"₹{float(x):,.0f}"
    except Exception:
        return "₹0"


def kpi_cards(metrics):
    """metrics: list of (title, value) — 4 per row."""
    for start in range(0, len(metrics), 4):
        row = metrics[start:start + 4]
        cols = st.columns(4)
        for col, (title, val) in zip(cols, row):
            with col:
                st.markdown(
                    f'<div class="metric-card">'
                    f'<div class="metric-title">{title}</div>'
                    f'<div class="metric-value">{val}</div></div>',
                    unsafe_allow_html=True,
                )


def comparison_kpi_cards(cards):
    """cards: list of dicts {title, current, vs_label, vs_value, delta, note}.
    4 per row; the small line shows the comparison value and the delta."""
    for start in range(0, len(cards), 4):
        row = cards[start:start + 4]
        cols = st.columns(4)
        for col, c in zip(cols, row):
            line = f"vs {c['vs_label']}: {c['vs_value']}"
            if c.get("delta"):
                line += f" · {c['delta']}"
            if c.get("note"):
                line += f" — {c['note']}"
            with col:
                st.markdown(
                    f'<div class="metric-card tall">'
                    f'<div class="metric-title">{c["title"]}</div>'
                    f'<div class="metric-value">{c["current"]}</div>'
                    f'<div class="metric-sub">{line}</div></div>',
                    unsafe_allow_html=True,
                )


def build_comparison_cards(cmp):
    """Eight KPI cards for a comparison window: current value, comparison
    value, delta. A missing side shows a dash with the reason, never a zero
    presented as real."""
    cur, c = cmp["current"], cmp["compare"]

    def aval(side, key):
        return side["ads"][key] if side["ads"] else None

    def card(title, fmt, cur_v, cmp_v, cur_note, cmp_note):
        note = cur_note if cur_v is None else (cmp_note if cmp_v is None else None)
        return {
            "title": title,
            "current": fmt(cur_v) if cur_v is not None else "—",
            "vs_label": c["label"],
            "vs_value": fmt(cmp_v) if cmp_v is not None else "—",
            "delta": fmt_delta(cur_v, cmp_v, fmt),
            "note": note,
        }

    return [
        card("Spend", inr, aval(cur, "Spend"), aval(c, "Spend"),
             cur["ads_note"], c["ads_note"]),
        card("Revenue", inr, aval(cur, "Revenue"), aval(c, "Revenue"),
             cur["ads_note"], c["ads_note"]),
        card("Orders", lambda x: f"{x:,.0f}", aval(cur, "Orders"), aval(c, "Orders"),
             cur["ads_note"], c["ads_note"]),
        card("Ad ROAS", lambda x: f"{x:.2f}x", aval(cur, "ROAS"), aval(c, "ROAS"),
             cur["ads_note"], c["ads_note"]),
        card("Overall GMV", inr, cur["sales_gmv"], c["sales_gmv"],
             cur["sales_note"], c["sales_note"]),
        card("TACOS", lambda x: f"{x:.2f}%", cur["tacos"], c["tacos"],
             cur["tacos_note"], c["tacos_note"]),
        card("TROAS", lambda x: f"{x:.2f}x", cur["troas"], c["troas"],
             cur["tacos_note"], c["tacos_note"]),
        card("CPC", lambda x: f"₹{x:.2f}", aval(cur, "CPC"), aval(c, "CPC"),
             cur["ads_note"], c["ads_note"]),
    ]


def month_options(df):
    """Chronologically sorted [(MonthKey, MonthLabel)] present in a frame."""
    if df is None or df.empty or "MonthKey" not in df.columns:
        return []
    sub = df[df["MonthKey"].notna()].drop_duplicates(["MonthKey", "MonthLabel"])
    sub = sub.sort_values("MonthKey")
    return [(int(r.MonthKey), r.MonthLabel) for r in sub.itertuples()]


def month_filter(df, key, label="Month"):
    """Dropdown filter; returns (filtered_df, selected_label)."""
    opts = month_options(df)
    if not opts:
        return df, "Period total"
    labels = ["All months"] + [lab for _, lab in opts]
    sel = st.selectbox(label, labels, key=key)
    if sel == "All months":
        return df, sel
    mk = {lab: k for k, lab in opts}[sel]
    return df[df["MonthKey"] == mk], sel


def entity_table(df, entity_cols, key_prefix, search_label="Search"):
    """Month filter + search + sortable table + CSV download for an entity."""
    if df is None or df.empty:
        st.info("No rows for this view yet — upload the matching file type.")
        return
    fdf, _ = month_filter(df, f"{key_prefix}_month")
    q = st.text_input(search_label, key=f"{key_prefix}_search")
    if q:
        mask = fdf[entity_cols[0]].astype(str).str.contains(q, case=False, na=False)
        for c in entity_cols[1:]:
            if c in fdf.columns:
                mask = mask | fdf[c].astype(str).str.contains(q, case=False, na=False)
        fdf = fdf[mask]
    st.dataframe(fdf, width="stretch", hide_index=True)
    st.caption(f"{len(fdf):,} rows shown. Tables scroll horizontally when wide.")
    st.download_button(
        "Download this table (CSV)",
        data=fdf.to_csv(index=False).encode("utf-8"),
        file_name=f"zepto_{key_prefix}.csv",
        mime="text/csv",
        key=f"{key_prefix}_csv",
    )


def load_uploads(sp_files, sb_files, sales_files, inv_files):
    """Parse every upload. Returns dict of frames + a source log."""
    ads_frames, sales_frames, inv_frames = [], [], []
    sources = []  # (file, kind, sheets/rows note)

    def ingest(files, ad_type, kind):
        for f in files:
            try:
                sheets = read_uploaded(f.name, f.getvalue())
            except Exception as e:
                st.sidebar.error(f"Could not read {f.name}: {e}")
                continue
            is_report = len(sheets) > 1
            for sheet_name, raw in sheets:
                if raw is None or raw.empty:
                    continue
                df = clean_frame(raw)
                if df.empty:
                    continue
                level = classify_ads_level(df)
                if level is None:
                    sources.append((f.name, kind, f"Sheet '{sheet_name}': skipped (no ads level)"))
                    continue
                ads_frames.append(standardise_ads(
                    df, level, ad_type, f.name, sheet_name,
                    "report" if is_report else "standalone",
                ))
                sources.append((f.name, kind, f"Sheet '{sheet_name}': {level} ({len(df)} rows)"))

    ingest(sp_files, "SP", "SP Ads")
    ingest(sb_files, "SB", "SB Ads")

    for f in sales_files:
        try:
            sheets = read_uploaded(f.name, f.getvalue())
        except Exception as e:
            st.sidebar.error(f"Could not read {f.name}: {e}")
            continue
        for sheet_name, raw in sheets:
            if raw is None or raw.empty:
                continue
            df = clean_frame(raw)
            if is_sales_file(df):
                sales_frames.append(standardise_sales(df, f.name))
                sources.append((f.name, "Overall Sales", f"{len(df)} rows"))
            else:
                sources.append((f.name, "Overall Sales", "Skipped — not a sales file (no GMV / Units columns)"))

    for f in inv_files:
        try:
            sheets = read_uploaded(f.name, f.getvalue())
        except Exception as e:
            st.sidebar.error(f"Could not read {f.name}: {e}")
            continue
        for sheet_name, raw in sheets:
            if raw is None or raw.empty:
                continue
            df = clean_frame(raw)
            if is_inventory_file(df):
                inv_frames.append(standardise_inventory(df, f.name))
                sources.append((f.name, "Inventory", f"{len(df)} rows"))
            else:
                sources.append((f.name, "Inventory", "Skipped — not an inventory file (no Units / SKU Code / City)"))

    ads = pd.concat(ads_frames, ignore_index=True) if ads_frames else pd.DataFrame()
    sales = pd.concat(sales_frames, ignore_index=True) if sales_frames else pd.DataFrame()
    inv = pd.concat(inv_frames, ignore_index=True) if inv_frames else pd.DataFrame()
    return ads, sales, inv, sources


def main():
    st.set_page_config(page_title=APP_TITLE, page_icon="📊", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    st.title("📊 Zepto Ads, Sales & Inventory Analysis")
    st.markdown(
        "Sponsored Products + Sponsored Brands, overall sales, TACOS, "
        "inventory DRR / DOH. Every number is computed from your uploads — "
        "nothing is typed, averaged from row ratios, or invented."
    )

    if "uploader_epoch" not in st.session_state:
        st.session_state.uploader_epoch = 0
    ep = st.session_state.uploader_epoch

    # ---- Sidebar: 4 compact bulk uploaders -------------------------------
    st.sidebar.header("📁 Upload Files")
    st.sidebar.caption("Bulk upload — xlsx, xls and csv. SP and SB stay separate.")
    sp_files = st.sidebar.file_uploader(
        "SP Ads files", type=["xlsx", "xls", "csv"], accept_multiple_files=True,
        key=f"sp_{ep}",
        help="Sponsored Products reports (Campaign / Product / Category / Keyword / City). Multi-sheet performance reports go here too — PCA rows are split out as Sponsored Brands.",
    )
    sb_files = st.sidebar.file_uploader(
        "SB Ads files", type=["xlsx", "xls", "csv"], accept_multiple_files=True,
        key=f"sb_{ep}",
        help="Sponsored Brands reports (Campaign / Product / Keyword).",
    )
    sales_files = st.sidebar.file_uploader(
        "Overall Sales files", type=["xlsx", "xls", "csv"], accept_multiple_files=True,
        key=f"sales_{ep}",
        help="Overall sales / GMV files with Date, SKU and City.",
    )
    inv_files = st.sidebar.file_uploader(
        "Inventory files", type=["xlsx", "xls", "csv"], accept_multiple_files=True,
        key=f"inv_{ep}",
        help="Inventory snapshot: City x SKU with Units on hand.",
    )
    for label, files in [
        ("SP", sp_files), ("SB", sb_files),
        ("Sales", sales_files), ("Inventory", inv_files),
    ]:
        if files:
            st.sidebar.caption(f"{label}: {len(files)} file(s) — " + ", ".join(f.name for f in files))
    if st.sidebar.button("Clear all uploads"):
        st.session_state.uploader_epoch += 1
        st.rerun()

    if not (sp_files or sb_files or sales_files or inv_files):
        st.info(
            "👈 Upload files in the sidebar to load the dashboard. "
            "SP Ads first, then SB Ads, Overall Sales and Inventory — "
            "each tab tells you which file it needs."
        )
        return

    ads, sales, inv, sources = load_uploads(sp_files, sb_files, sales_files, inv_files)
    raw_ads = ads.copy()  # pre-dedupe, for Data Checks

    # ---- Period assignment for files with no date ------------------------
    dated_labels = sorted({lab for _, lab in month_options(ads) + month_options(sales)})
    period_total_sources = []
    if not ads.empty:
        period_total_sources = sorted(
            ads[ads["PeriodKind"] == "none"]["SourceFile"].unique()
        )
    assignments = {}
    if period_total_sources:
        st.sidebar.subheader("🗓️ Period for dateless files")
        st.sidebar.caption(
            "These files carry no Date / Duration column, so their month is "
            "unknown. Assign one, or leave as Period total."
        )
        for src in period_total_sources:
            opts = ["Period total (no month)"] + dated_labels
            default = 0
            if len(dated_labels) == 1:
                default = 1
            sel = st.sidebar.selectbox(
                f"{src}", opts, index=default, key=f"period_{src}"
            )
            assignments[src] = sel
        for src, sel in assignments.items():
            if sel != "Period total (no month)":
                mk = None
                for cand in month_options(ads) + month_options(sales):
                    if cand[1] == sel:
                        mk = cand[0]
                        break
                if mk is not None:
                    mask = (ads["SourceFile"] == src) & (ads["PeriodKind"] == "none")
                    ads.loc[mask, "Year"] = mk // 100
                    ads.loc[mask, "Month"] = mk % 100
                    ads.loc[mask, "MonthKey"] = mk
                    ads.loc[mask, "MonthLabel"] = sel
                    ads.loc[mask, "PeriodKind"] = "assigned"
                    ads.loc[mask, "PeriodLabel"] = f"{sel} — assigned by user (no date in file)"

    ads, overlap_log = dedupe_ads(ads)

    # ---- Shared aggregates (headline level only — no double-counting) ----
    ads_h = headline_ads(ads)

    # ---- Sidebar: Comparison — base month + target type ------------------
    cmp = None
    cmp_months = sorted({k: lab for k, lab in month_options(ads_h) + month_options(sales)}.items())
    if cmp_months:
        st.sidebar.subheader("⚖️ Comparison")
        base_label_sel = st.sidebar.selectbox(
            "Base month", [lab for _, lab in cmp_months],
            index=len(cmp_months) - 1, key="cmp_base",
            help="Every comparison is re-based on this month.",
        )
        base_key = {lab: k for k, lab in cmp_months}[base_label_sel]
        target = st.sidebar.radio(
            "Compare against", TARGET_TYPES, key="cmp_target",
            help="This month = the base month (MTD). Previous month = the "
                 "calendar month before the base month. Last 30 days = the 30 "
                 "days ending on the latest sales date. Selective days compares "
                 "the same days of the base and previous months.",
        )
        sel_start, sel_end = 1, 8
        if target == "Selective days vs previous month":
            sel_start = st.sidebar.number_input("Start day", 1, 31, 1, key="cmp_start")
            sel_end = st.sidebar.number_input("End day", 1, 31, 8, key="cmp_end")
        cmp = comparison_window(target, base_key, sel_start, sel_end, ads_h, sales)

    def r0(df, col):
        return float(df.iloc[0][col]) if df is not None and not df.empty else 0.0

    period_text = "Period total"
    if not ads.empty and ads["MonthKey"].notna().any():
        labs = sorted({lab for _, lab in month_options(ads)})
        period_text = ", ".join(labs)
    elif not sales.empty and sales["MonthKey"].notna().any():
        period_text = ", ".join(sorted({lab for _, lab in month_options(sales)}))

    tabs = st.tabs([
        "📊 Overview", "📅 Monthly Analysis", "🎯 Campaign", "📦 Product",
        "🏷️ Category", "🔍 Keyword", "🏙️ City", "📦 Inv Overview",
        "📈 Daily DRR Trend", "✅ Data Checks",
    ])

    # ============================ OVERVIEW ================================
    with tabs[0]:
        st.header("Overview")
        st.caption(
            f"Period covered: {period_text}. "
            f"Files: {', '.join(sorted({s[0] for s in sources})) if sources else 'none'}."
        )
        if ads_h.empty:
            st.info("Upload SP or SB Ads files to see ad performance.")
        else:
            # KPIs follow the sidebar Comparison controls (base month +
            # target type). Each card shows the current window, the
            # comparison window and the delta — never a zero for a missing side.
            if cmp is None:
                st.info(
                    "No dated data to compare yet — assign a month to a "
                    "dateless file in the sidebar."
                )
            else:
                comparison_kpi_cards(build_comparison_cards(cmp))
                cur, c = cmp["current"], cmp["compare"]
                st.caption(
                    f"Current window: {cur['label']}. Comparison window: "
                    f"{c['label']}. Ads: {cur['ads_note']}. Sales: "
                    f"{cur['sales_note']}. TACOS / TROAS only on an exact "
                    "matched month — ad data is monthly, so Last 30 days and "
                    "Selective days show full-month ad totals, never daily "
                    "values. Ad ROAS = revenue / spend and CPC = spend / "
                    "clicks, recomputed from summed totals."
                )
            win_ads = pd.DataFrame()
            if cmp is not None and cmp["current"]["ads_keys"]:
                win_ads = ads_h[ads_h["MonthKey"].isin(cmp["current"]["ads_keys"])]
            by_type = aggregate_ads(win_ads, ["AdType", "MonthLabel"]) if not win_ads.empty else pd.DataFrame()
            if not by_type.empty:
                st.subheader("Spend & revenue by ad type and month")
                cols = ["AdType", "MonthLabel", "Impressions", "Clicks", "CPC", "CPM",
                        "Spend", "Orders", "Revenue", "ROAS", "ACOS", "CTR", "CVR",
                        "Atc", "Same_skus", "Other_skus", "Halo%"]
                st.dataframe(by_type[cols], width="stretch", hide_index=True)
                st.caption("SP and SB are never mixed into one headline without the Ad Type label.")

    # ======================== MONTHLY ANALYSIS ============================
    with tabs[1]:
        st.header("Monthly Analysis")
        mom = monthly_summary(ads, sales)
        if mom.empty:
            st.info(
                "No dated ad rows yet. Upload a file with a Duration or Date "
                "column (e.g. the multi-sheet performance report) or assign a "
                "month to a dateless file in the sidebar."
            )
        else:
            st.subheader("Month-on-month (computed from your files)")
            show_cols = [
                "AdType", "MonthLabel", "Impressions", "Clicks", "CPC", "CPM",
                "Spend", "Orders", "Revenue", "ROAS", "ACOS", "Overall_GMV",
                "TACOS", "TROAS", "Spend MoM %", "Revenue MoM %",
                "Orders MoM %", "ROAS MoM %",
            ]
            st.dataframe(
                mom[show_cols].rename(columns={"Overall_GMV": "Overall Sales (₹)"}),
                width="stretch", hide_index=True,
            )
            st.caption(
                "MoM % is change vs the previous month for the same ad type. "
                "Months with no rows are gaps — Sep'26 and Oct'26, for example, "
                "have no rows in the Marvel Tea performance report and are not shown."
            )
            if cmp is not None:
                st.subheader(
                    f"Comparison — {cmp['current']['label']} vs {cmp['compare']['label']}"
                )
                st.dataframe(comparison_table(cmp), width="stretch", hide_index=True)
                st.caption(
                    "Ad totals are exact months for This month / Previous month. "
                    "For Last 30 days and Selective days, ad totals are the "
                    "full months overlapping the window — ad data is monthly, "
                    "never daily. TACOS / TROAS appear only on an exact matched month."
                )
            st.subheader("Trend charts — choose months")
            years = sorted(mom["Year"].unique())
            base_year = cmp["base_key"] // 100 if cmp and cmp["base_key"] else years[-1]
            year_idx = years.index(base_year) if base_year in years else len(years) - 1
            year = st.selectbox("Calendar year", years, index=year_idx, key="mom_year")
            my = mom[mom["Year"] == year].copy()
            month_opts = [lab for _, lab in month_options(my)]
            base_lab = cmp["base_label"] if cmp else None
            default_months = [base_lab] if base_lab in month_opts else month_opts
            chosen = st.multiselect(
                "Months to plot", month_opts, default=default_months, key="mom_months"
            )
            plot = my[my["MonthLabel"].isin(chosen)].sort_values("MonthKey")
            if plot.empty:
                st.info("Select at least one month to plot.")
            else:
                for ad in sorted(plot["AdType"].unique()):
                    p = plot[plot["AdType"] == ad].set_index("MonthLabel")
                    st.markdown(f"**{ad} — Spend, Revenue, Overall Sales (₹)**")
                    st.line_chart(p[["Spend", "Revenue", "Overall_GMV"]].fillna(0))
                    st.markdown(f"**{ad} — ROAS (x), TACOS (%), CPC (₹)**")
                    st.line_chart(p[["ROAS", "TACOS", "CPC"]].fillna(0))
                    st.markdown(f"**{ad} — Orders**")
                    st.line_chart(p[["Orders"]])

    # ============================ CAMPAIGN ================================
    with tabs[2]:
        st.header("Campaign")
        if ads.empty:
            st.info("Upload SP or SB Ads files to see campaigns.")
        else:
            camp = aggregate_ads(
                ads[ads["Level"] == "campaign"],
                ["AdType", "MonthLabel", "MonthKey", "CampaignName",
                 "CampaignType", "Status"],
            )
            st.caption("Campaign is the authoritative level for headline totals.")
            entity_table(
                camp,
                ["CampaignName", "CampaignType"],
                "campaign", search_label="Search campaign",
            )

    # ============================= PRODUCT =================================
    with tabs[3]:
        st.header("Product")
        if ads.empty:
            st.info("Upload SP Ads files (Product level) to see products.")
        else:
            prod = aggregate_ads(
                ads[ads["Level"] == "product"],
                ["AdType", "MonthLabel", "MonthKey", "ProductID",
                 "ProductName", "Category"],
            )
            st.caption(
                "Product rows join to overall sales and inventory on ProductID "
                "= SKU Number = SKU Code."
            )
            entity_table(
                prod, ["ProductName", "ProductID", "Category"],
                "product", search_label="Search product",
            )

    # ============================= CATEGORY ================================
    with tabs[4]:
        st.header("Category")
        if ads.empty and sales.empty:
            st.info("Upload SP Ads files (Product level) and Overall Sales files.")
        else:
            cat_ads = pd.DataFrame()
            if not ads.empty:
                pa = ads[(ads["Level"] == "product") & (ads["Category"] != "")]
                if not pa.empty:
                    cat_ads = aggregate_ads(
                        pa, ["AdType", "MonthLabel", "MonthKey", "Category"]
                    )
            cat_sales = pd.DataFrame()
            if not sales.empty:
                cs = sales[sales["SKU_Sub_Category"] != ""]
                if not cs.empty:
                    cat_sales = (
                        cs.groupby(["SKU_Sub_Category", "MonthLabel", "MonthKey"])
                        .agg(Overall_GMV=("GMV", "sum"),
                             Overall_Units=("Units", "sum"))
                        .reset_index()
                        .rename(columns={"SKU_Sub_Category": "Category"})
                    )
            if cat_ads.empty and cat_sales.empty:
                st.info("No category data — product files need a Category column.")
            else:
                if not cat_ads.empty and not cat_sales.empty:
                    cat = cat_ads.merge(
                        cat_sales, on=["Category", "MonthLabel", "MonthKey"],
                        how="outer",
                    )
                elif not cat_ads.empty:
                    cat = cat_ads
                else:
                    cat = cat_sales
                for c in METRIC_COLS + ["Overall_GMV", "Overall_Units"]:
                    if c not in cat.columns:
                        cat[c] = 0
                cat = add_metrics(cat.fillna({c: 0 for c in METRIC_COLS}))
                cat["TACOS"] = (cat["Spend"] / cat["Overall_GMV"].replace(0, np.nan) * 100).fillna(0)
                cat["TROAS"] = (cat["Overall_GMV"] / cat["Spend"].replace(0, np.nan)).fillna(0)
                st.caption(
                    "Category comes from the Product file's Category column; "
                    "overall GMV per category comes from the sales file's "
                    "SKU Sub Category. The two agree for Marvel Tea."
                )
                entity_table(
                    cat, ["Category"], "category", search_label="Search category",
                )

    # ============================= KEYWORD =================================
    with tabs[5]:
        st.header("Keyword")
        if ads.empty:
            st.info("Upload SP or SB Ads files (Keyword level) to see keywords.")
        else:
            kw = aggregate_ads(
                ads[ads["Level"] == "keyword"],
                ["AdType", "MonthLabel", "MonthKey", "KeywordName",
                 "KeywordMatchType", "CampaignName"],
            )
            st.caption("Keyword is a subset — it never covers all ad spend.")
            entity_table(
                kw, ["KeywordName", "CampaignName"],
                "keyword", search_label="Search keyword",
            )

    # =============================== CITY ==================================
    with tabs[6]:
        st.header("City")
        if ads.empty:
            st.info("Upload SP Ads files (City level) to see cities.")
        else:
            ct = aggregate_ads(
                ads[ads["Level"] == "city"],
                ["AdType", "MonthLabel", "MonthKey", "City"],
            )
            st.caption(
                "City totals can be short or unreliable in some months — never "
                "the source for headline totals."
            )
            entity_table(ct, ["City"], "city", search_label="Search city")

    # =========================== INV OVERVIEW ==============================
    with tabs[7]:
        st.header("Inv Overview")
        if inv.empty:
            st.info("Upload an Inventory file (City x SKU, Units on hand).")
        elif sales.empty:
            st.info(
                "Upload an Overall Sales file too — DRR is estimated from units "
                "sold in the sales window."
            )
        else:
            inv_tbl, window_label, partial, city_detail = inv_overview(sales, inv)
            st.caption(
                f"Sales window for DRR: {window_label}. Inventory is a snapshot "
                "with no date in the file, so DOH is estimated against that "
                "snapshot. DRR (est.) = units sold in window / days in window; "
                "DOH (est.) = inventory units / DRR."
            )
            if partial:
                st.warning(f"Partial trailing day excluded from DRR: {partial}")
            if inv_tbl.empty:
                st.info("No SKUs matched between inventory and sales.")
            else:
                st.dataframe(inv_tbl, width="stretch", hide_index=True)
                st.caption(
                    "Status: Out of stock (0 units) · Low (<15 days of cover) · "
                    "OK (15–90 days) · Overstocked (>90 days)."
                )
                st.download_button(
                    "Download Inv Overview (CSV)",
                    data=inv_tbl.to_csv(index=False).encode("utf-8"),
                    file_name="zepto_inv_overview.csv",
                    mime="text/csv",
                    key="inv_csv",
                )
            with st.expander("Inventory by city (SKU x City)"):
                st.dataframe(city_detail, width="stretch", hide_index=True)

    # ========================= DAILY DRR TREND =============================
    with tabs[8]:
        st.header("Daily DRR Trend")
        if sales.empty:
            st.info("Upload an Overall Sales file with a Date column for daily trends.")
        else:
            daily = daily_sales_series(sales)
            dmin, dmax = daily["Date"].min(), daily["Date"].max()
            start, end = st.date_input(
                "Date range", value=(dmin, dmax),
                min_value=dmin, max_value=dmax, key="daily_range",
            )
            sel = daily[(daily["Date"] >= start) & (daily["Date"] <= end)]
            st.subheader("Daily units sold (= daily DRR, units/day)")
            st.line_chart(sel.set_index("Date")[["Units Sold"]])
            st.subheader("Daily overall GMV (₹)")
            st.line_chart(sel.set_index("Date")[["Overall GMV (₹)"]])
            st.dataframe(sel, width="stretch", hide_index=True)
            st.download_button(
                "Download daily trend (CSV)",
                data=sel.to_csv(index=False).encode("utf-8"),
                file_name="zepto_daily_drr_trend.csv",
                mime="text/csv",
                key="daily_csv",
            )
            st.subheader("Ad metrics — daily or summary?")
            ad_daily = ads[ads["PeriodKind"] == "date"] if not ads.empty else pd.DataFrame()
            if not ad_daily.empty:
                ad_d = (
                    ad_daily.groupby("Date")
                    .agg(Spend=("Spend", "sum"), Revenue=("Revenue", "sum"),
                         Orders=("Orders", "sum"))
                    .reset_index()
                )
                st.line_chart(ad_d.set_index("Date")[["Spend", "Revenue"]])
                st.dataframe(ad_d, width="stretch", hide_index=True)
            else:
                st.info(
                    "No uploaded ads file carries daily dates, so ad metrics "
                    "are shown as a monthly / period summary instead of a "
                    "daily series — nothing is invented at daily grain."
                )
                summ = monthly_summary(ads, sales)
                if not summ.empty:
                    st.dataframe(
                        summ[["AdType", "MonthLabel", "Spend", "Revenue",
                              "Orders", "ROAS"]],
                        width="stretch", hide_index=True,
                    )

    # =========================== DATA CHECKS ===============================
    with tabs[9]:
        st.header("Data Checks")
        st.subheader("Files loaded")
        if sources:
            st.dataframe(
                pd.DataFrame(sources, columns=["File", "Uploader", "What was read"]),
                width="stretch", hide_index=True,
            )
        st.caption(
            "Ad-type rule: CampaignType PCA = Sponsored Brands, all other "
            "campaign types = Sponsored Products; on Product / Keyword rows "
            "the SB_ campaign prefix marks Sponsored Brands. Otherwise the "
            "uploader (SP Ads vs SB Ads) decides."
        )
        if overlap_log:
            st.subheader("Overlap handling — standalone files vs performance report")
            st.dataframe(pd.DataFrame(overlap_log), width="stretch", hide_index=True)
            st.caption(
                "For months covered by both, standalone rows are kept and "
                "report rows are dropped, so December is not double-counted."
            )
        if not ads.empty:
            st.subheader("Reconciliation — Campaign vs Product vs Keyword vs City")
            st.caption(
                "Compared WITHIN each source, so the report's own levels are "
                "checked against each other and standalone files are not mixed "
                "into the report's levels."
            )
            opts = month_options(ads)
            if opts:
                sel_lab = st.selectbox(
                    "Month", [lab for _, lab in opts],
                    index=len(opts) - 1, key="check_month",
                )
                mk = {lab: k for k, lab in opts}[sel_lab]
                rec_frames = []
                for kind in sorted(raw_ads["SourceKind"].unique()):
                    r = reconcile_levels(raw_ads[raw_ads["SourceKind"] == kind], mk)
                    if not r.empty:
                        r.insert(0, "Source", kind)
                        rec_frames.append(r)
                if rec_frames:
                    st.dataframe(
                        pd.concat(rec_frames, ignore_index=True),
                        width="stretch", hide_index=True,
                    )
                else:
                    st.info("No rows for this month in any source.")
                st.caption(
                    "Campaign is authoritative. Keyword is a subset by design. "
                    "City can be short or unreliable — it never outranks "
                    "Campaign or Product."
                )
            st.subheader("Restatement check — standalone SP Product file vs report Product Dump")
            sp_prod = raw_ads[
                (raw_ads["SourceKind"] == "standalone")
                & (raw_ads["Level"] == "product") & (raw_ads["AdType"] == "SP")
            ]
            dp_prod = raw_ads[
                (raw_ads["SourceKind"] == "report")
                & (raw_ads["Level"] == "product") & (raw_ads["AdType"] == "SP")
            ]
            sp_months = set(sp_prod["MonthKey"].dropna().unique())
            dp_months = set(dp_prod["MonthKey"].dropna().unique())
            common = sorted(sp_months & dp_months)
            if common:
                rows = []
                for mk in common:
                    r = restatement_check(sp_prod, dp_prod, mk, month_label(mk // 100, mk % 100))
                    if r:
                        rows.append({
                            "Month": r["month"],
                            "Matched keys": r["matched_keys"],
                            "File spend (₹)": r["file_spend"],
                            "Dump spend (₹)": r["dump_spend"],
                            "Spend diff (₹)": r["file_spend"] - r["dump_spend"],
                            "File revenue (₹)": r["file_revenue"],
                            "Dump revenue (₹)": r["dump_revenue"],
                            "Revenue diff (₹)": r["file_revenue"] - r["dump_revenue"],
                            "File orders": r["file_orders"],
                            "Dump orders": r["dump_orders"],
                            "File-only keys": r["file_only_keys"],
                            "File-only spend (₹)": r["file_only_spend"],
                            "Dump-only keys": r["dump_only_keys"],
                            "Dump-only spend (₹)": r["dump_only_spend"],
                        })
                st.dataframe(pd.DataFrame(rows), width="stretch", hide_index=True)
                st.caption(
                    "A later standalone pull restates values: matched keys differ "
                    "and each source has keys the other lacks. The app shows the "
                    "gap — it never forces the files to match."
                )
            else:
                st.info("No month is covered by both a standalone SP Product file and the report.")
            st.subheader("SB check — standalone SB files vs report PCA rows")
            sb_prod = raw_ads[
                (raw_ads["SourceKind"] == "standalone") & (raw_ads["AdType"] == "SB")
            ]
            pca = raw_ads[
                (raw_ads["SourceKind"] == "report")
                & (raw_ads["Level"] == "campaign")
                & (raw_ads["CampaignType"] == "PCA")
            ]
            sb_months = set(sb_prod["MonthKey"].dropna().unique())
            pca_months = set(pca["MonthKey"].dropna().unique())
            common_sb = sorted(sb_months & pca_months)
            if common_sb:
                rows = []
                for mk in common_sb:
                    s, p = sb_prod[sb_prod["MonthKey"] == mk], pca[pca["MonthKey"] == mk]
                    rows.append({
                        "Month": month_label(mk // 100, mk % 100),
                        "SB file spend (₹)": float(s["Spend"].sum()),
                        "PCA rows spend (₹)": float(p["Spend"].sum()),
                        "Spend diff (₹)": float(s["Spend"].sum() - p["Spend"].sum()),
                        "SB file revenue (₹)": float(s["Revenue"].sum()),
                        "PCA rows revenue (₹)": float(p["Revenue"].sum()),
                        "SB file orders": float(s["Orders"].sum()),
                        "PCA rows orders": float(p["Orders"].sum()),
                    })
                st.dataframe(pd.DataFrame(rows), width="stretch", hide_index=True)
            else:
                st.info("No month is covered by both standalone SB files and report PCA rows.")
        if not inv.empty and not sales.empty:
            st.subheader("Inventory vs sales — SKU coverage")
            inv_skus = set(inv["SKU_Code"].unique())
            sales_skus = set(sales["SKU_Number"].unique())
            st.write(
                f"SKUs in inventory: {len(inv_skus)} · SKUs in sales: {len(sales_skus)} · "
                f"Matched: {len(inv_skus & sales_skus)} · "
                f"Inventory-only: {len(inv_skus - sales_skus)} · "
                f"Sales-only: {len(sales_skus - inv_skus)}"
            )
            if inv_skus - sales_skus:
                st.warning(f"Inventory-only SKUs (no sales rows): {sorted(inv_skus - sales_skus)}")
            if sales_skus - inv_skus:
                st.warning(f"Sales-only SKUs (no inventory rows): {sorted(sales_skus - inv_skus)}")
        if not ads.empty and not sales.empty:
            st.subheader("Ads vs overall sales — window match")
            ad_months = sorted({lab for _, lab in month_options(ads)})
            sales_months = sorted({lab for _, lab in month_options(sales)})
            common_keys = (
                set(ads_h["MonthKey"].dropna().unique())
                & set(sales["MonthKey"].dropna().unique())
            )
            if common_keys:
                c_ads = ads_h[ads_h["MonthKey"].isin(common_keys)]
                c_sales = sales[sales["MonthKey"].isin(common_keys)]
                c_spend = float(c_ads["Spend"].sum())
                c_gmv = float(c_sales["GMV"].sum())
                common_labels = sorted(
                    lab for k, lab in month_options(ads_h) if k in common_keys
                )
                st.write(
                    f"Ad months: {', '.join(ad_months) or 'none dated'} · "
                    f"Sales months: {', '.join(sales_months) or 'none dated'} · "
                    f"Common months: {', '.join(common_labels)} · "
                    f"Combined TACOS on common months: "
                    f"{c_spend / c_gmv * 100:.2f}% "
                    f"(ad spend {inr(c_spend)} / GMV {inr(c_gmv)})"
                )
            else:
                st.write(
                    f"Ad months: {', '.join(ad_months) or 'none dated'} · "
                    f"Sales months: {', '.join(sales_months) or 'none dated'} · "
                    "No month is covered by both — TACOS cannot be computed "
                    "on a matched window."
                )

    # ============================ EXPORT ALL ===============================
    st.markdown("---")
    st.subheader("Export all tabs (Excel workbook)")
    st.download_button(
        "📥 Download all tabs (.xlsx)",
        data=build_workbook(ads, sales, inv),
        file_name="Zepto_Complete_Analysis_All_Tabs.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_all",
    )
    st.caption(
        "One workbook with Overview, Monthly MoM, Campaign, Product, Category, "
        "Keyword, City, Inv Overview, Daily Trend and Data Checks. Month column "
        "included wherever a month exists."
    )


def build_workbook(ads, sales, inv):
    """Styled Excel workbook of every tab (numeric values, soft styling)."""
    import io as _io
    import xlsxwriter  # noqa: F401  (pandas needs the engine registered)

    sheets = {}
    if not ads.empty:
        h = headline_ads(ads)
        sheets["Overview"] = aggregate_ads(h, ["AdType", "MonthLabel"])
        sheets["Monthly_MoM"] = monthly_summary(ads, sales)
        sheets["Campaign"] = aggregate_ads(
            ads[ads["Level"] == "campaign"],
            ["AdType", "MonthLabel", "CampaignName", "CampaignType", "Status"],
        )
        sheets["Product"] = aggregate_ads(
            ads[ads["Level"] == "product"],
            ["AdType", "MonthLabel", "ProductID", "ProductName", "Category"],
        )
        sheets["Keyword"] = aggregate_ads(
            ads[ads["Level"] == "keyword"],
            ["AdType", "MonthLabel", "KeywordName", "KeywordMatchType", "CampaignName"],
        )
        sheets["City"] = aggregate_ads(
            ads[ads["Level"] == "city"], ["AdType", "MonthLabel", "City"]
        )
        pa = ads[(ads["Level"] == "product") & (ads["Category"] != "")]
        if not pa.empty:
            sheets["Category"] = aggregate_ads(
                pa, ["AdType", "MonthLabel", "Category"]
            )
        rec_frames = []
        for mk in sorted(ads["MonthKey"].dropna().unique()):
            rec_frames.append(reconcile_levels(ads, mk))
        if rec_frames:
            sheets["Data_Checks"] = pd.concat(rec_frames, ignore_index=True)
    if not inv.empty and not sales.empty:
        inv_tbl, _, _, city_detail = inv_overview(sales, inv)
        if not inv_tbl.empty:
            sheets["Inv_Overview"] = inv_tbl
        if not city_detail.empty:
            sheets["Inv_by_City"] = city_detail
    if not sales.empty:
        sheets["Daily_Trend"] = daily_sales_series(sales)

    output = _io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        wb = writer.book
        header_fmt = wb.add_format({
            "bg_color": "#E0F2FE", "font_color": "#0F172A", "bold": True,
            "border": 1, "align": "center", "valign": "vcenter",
        })
        left_fmt = wb.add_format({"border": 1, "align": "left", "valign": "vcenter"})
        center_fmt = wb.add_format({"border": 1, "align": "center", "valign": "vcenter"})
        money_fmt = wb.add_format({
            "border": 1, "align": "center", "valign": "vcenter",
            "num_format": "₹#,##0",
        })
        int_fmt = wb.add_format({
            "border": 1, "align": "center", "valign": "vcenter", "num_format": "#,##0",
        })
        float_fmt = wb.add_format({
            "border": 1, "align": "center", "valign": "vcenter", "num_format": "0.00",
        })
        for name, df in sheets.items():
            if df is None or df.empty:
                continue
            df.to_excel(writer, sheet_name=name[:31], index=False)
            ws = writer.sheets[name[:31]]
            for j, col in enumerate(df.columns):
                ws.write(0, j, col, header_fmt)
                width = min(max(len(str(col)) + 2, 12), 42)
                ws.set_column(j, j, width)
            for i in range(len(df)):
                for j, col in enumerate(df.columns):
                    val = df.iat[i, j]
                    if pd.isna(val):
                        ws.write(i + 1, j, "", center_fmt)
                        continue
                    if j == 0 or isinstance(val, str):
                        ws.write(i + 1, j, val, left_fmt)
                    elif col in ("Spend", "Revenue", "CPC", "CPM", "Overall_GMV",
                                 "Overall Sales (₹)", "GMV (window)", "Overall GMV (₹)"):
                        ws.write_number(i + 1, j, float(val), money_fmt)
                    elif col in ("Impressions", "Clicks", "Orders", "Atc",
                                 "Same_skus", "Other_skus", "Units Sold (window)",
                                 "Inventory Units", "Units Sold", "Rows",
                                 "Matched keys", "File-only keys", "Dump-only keys"):
                        ws.write_number(i + 1, j, float(val), int_fmt)
                    elif isinstance(val, (int, float, np.integer, np.floating)):
                        ws.write_number(i + 1, j, float(val), float_fmt)
                    else:
                        ws.write(i + 1, j, val, center_fmt)
    return output.getvalue()


if __name__ == "__main__":
    main()
