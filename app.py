"""Zepto Ads, Sales & Inventory — Complete Analysis (v2).

Run:  streamlit run app.py
"""

import calendar
import io
import json
import re

import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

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


def period_total_summary(ads, sales):
    """One row per Ad Type for ad files with no date at all.

    Used when monthly_summary is empty: the ad files carry no
    Duration/Date column, so there is no month to group by. Overall GMV
    is the whole sales window (all months summed) when a sales file is
    loaded, so TACOS / TROAS are window figures, not monthly ones — the
    label says so. Never invents a month.
    """
    if ads is None or ads.empty:
        return pd.DataFrame()
    h = headline_ads(ads)
    undated = h[h["MonthKey"].isna()]
    if undated.empty:
        return pd.DataFrame()
    m = aggregate_ads(undated, ["AdType"])
    m["MonthLabel"] = "Period total"
    if sales is not None and not sales.empty:
        gmv = float(sales["GMV"].sum())
        units = float(sales["Units"].sum())
    else:
        gmv, units = np.nan, np.nan
    m["Overall_GMV"] = gmv
    m["Overall_Units"] = units
    m["TACOS"] = (m["Spend"] / m["Overall_GMV"] * 100).fillna(0)
    m["TROAS"] = (m["Overall_GMV"] / m["Spend"].replace(0, np.nan)).fillna(0)
    return m.sort_values("AdType")


def align_period_ads(ads, sales, enabled=True):
    """Match dateless ad rows to the single sales month, if there is one.

    Ad files with no Date/Duration column leave every month-based tab
    empty (Monthly Analysis, the Category GMV join, the Inv ad columns).
    When the sales file spans exactly one month, those rows belong to
    that month. Returns (ads, matched_label_or_None). Rows already dated
    or assigned by the user are untouched; with no sales file, several
    sales months, or enabled=False, nothing changes.
    """
    if not enabled or ads is None or ads.empty:
        return ads, None
    months = month_options(sales) if sales is not None else []
    if len(months) != 1:
        return ads, None
    mask = ads["PeriodKind"] == "none"
    if not mask.any():
        return ads, None
    mk, label = months[0]
    ads = ads.copy()
    ads.loc[mask, "Year"] = mk // 100
    ads.loc[mask, "Month"] = mk % 100
    ads.loc[mask, "MonthKey"] = mk
    ads.loc[mask, "MonthLabel"] = label
    ads.loc[mask, "PeriodKind"] = "aligned-auto"
    ads.loc[mask, "PeriodLabel"] = (
        f"{label} — matched automatically "
        "(ad file has no date; only month in the sales file)"
    )
    return ads, label


def merge_category_ads_sales(cat_ads, cat_sales):
    """Join ad and sales category frames, returning (merged, fallback_used).

    The normal join is on Category + MonthLabel + MonthKey. When the two
    sides share no month label — ad files are period totals while sales
    is monthly — that join would double every category (one ad-only row
    and one sales-only row, TACOS broken on both). In that case join on
    Category alone with GMV summed over the whole sales window.
    """
    if cat_ads.empty and cat_sales.empty:
        return pd.DataFrame(), False
    if cat_ads.empty:
        return cat_sales, False
    if cat_sales.empty:
        return cat_ads, False
    shared = set(cat_ads["MonthLabel"]) & set(cat_sales["MonthLabel"])
    if shared:
        return cat_ads.merge(
            cat_sales, on=["Category", "MonthLabel", "MonthKey"], how="outer"
        ), False
    sales_by_cat = (
        cat_sales.groupby("Category")
        .agg(Overall_GMV=("Overall_GMV", "sum"),
             Overall_Units=("Overall_Units", "sum"))
        .reset_index()
    )
    cat = cat_ads.merge(sales_by_cat, on="Category", how="outer")
    cat["MonthLabel"] = cat["MonthLabel"].fillna("Period total")
    return cat, True


def sales_by_city(sales):
    """Overall sales by city: City, Units_Sold, GMV, best first."""
    if sales is None or sales.empty:
        return pd.DataFrame()
    return (
        sales.groupby("City")
        .agg(Units_Sold=("Units", "sum"), GMV=("GMV", "sum"))
        .reset_index()
        .sort_values("GMV", ascending=False)
    )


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
    if sales is None or sales.empty or "Date" not in sales.columns:
        return pd.DataFrame(), pd.DataFrame(), "No sales data", None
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


def inv_overview(sales, inv, month_key=None):
    """Per-SKU inventory vs sales: DRR (est.) = units / days, DOH (est.) =
    inventory units / DRR. No SINV: no file carries an SINV column.
    month_key restricts the sales window to one month (None = all months)."""
    if inv is None or inv.empty:
        return pd.DataFrame(), "", None, pd.DataFrame()
    if month_key is not None and sales is not None and not sales.empty:
        sales = sales[sales["MonthKey"] == int(month_key)]
    daily, full, window_label, partial = sales_window(sales)
    n_days = len(full)
    per_sku_sold = pd.DataFrame(
        columns=["SKU_Number", "SKU_Name", "SKU_Sub_Category", "Units_Sold", "GMV"]
    )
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


def sales_window_for_month(sales, month_key):
    """(daily, full, window_label, partial) for one sales month.

    Filters the standardised sales frame to MonthKey == month_key, then
    reuses sales_window() so the trailing partial day is flagged and
    excluded exactly as in the full window. A month with no dated sales
    rows gives empty frames and a "No sales data for this month" label.
    """
    if sales is None or sales.empty or month_key is None:
        return pd.DataFrame(), pd.DataFrame(), "No sales data for this month", None
    sub = sales[sales["MonthKey"] == int(month_key)]
    if sub.empty:
        return pd.DataFrame(), pd.DataFrame(), "No sales data for this month", None
    return sales_window(sub)


def _inv_window(sales, month_key):
    """(full-days sales rows, n_days, window_label, partial) for one month."""
    _, full, window_label, partial = sales_window_for_month(sales, month_key)
    if full.empty:
        return pd.DataFrame(), 0, window_label, partial
    win = sales[
        (sales["MonthKey"] == int(month_key))
        & (sales["Date"].isin(full["Date"]))
    ]
    return win, len(full), window_label, partial


def _drr_doh_remark(units_sold, inv_units, n_days):
    """(DRR, DOH, Remark) for one units-sold / inventory pair.

    DRR = units_sold / n_days (0 when there are no full days). DOH =
    inv_units / DRR, NaN when DRR is 0. Remark follows the Inv Overview
    status rules: Out of stock (0 inventory), No sales in window (no DRR),
    Low (<15 days), Overstocked (>90 days), else OK.
    """
    drr = float(units_sold) / n_days if n_days else 0.0
    if inv_units <= 0:
        return drr, np.nan, "Out of stock"
    if drr <= 0:
        return drr, np.nan, "No sales in window"
    doh = inv_units / drr
    if doh < 15:
        return drr, doh, "Low (<15 days)"
    if doh > 90:
        return drr, doh, "Overstocked (>90 days)"
    return drr, doh, "OK"


def _add_drr_doh(out, n_days, first_col):
    """Attach DRR (est.), DOH (est.) and Remark to a merged sold/stock
    frame with [first_col, Units_Sold, Inv_Units] columns. DOH is "—"
    when DRR is 0. Returns the display frame, sorted by Inventory Units
    descending."""
    out = out.copy()
    out["Units_Sold"] = out["Units_Sold"].fillna(0).astype(int)
    out["Inv_Units"] = out["Inv_Units"].fillna(0).astype(int)
    drrs, dohs, remarks = [], [], []
    for r in out.itertuples():
        drr, doh, remark = _drr_doh_remark(float(r.Units_Sold), float(r.Inv_Units), n_days)
        drrs.append(round(drr, 2))
        dohs.append(round(doh, 1) if pd.notna(doh) else DASH)
        remarks.append(remark)
    out["DRR (est.)"] = drrs
    out["DOH (est.)"] = dohs
    out["Remark"] = remarks
    return out[
        [first_col, "Units_Sold", "Inv_Units", "DRR (est.)", "DOH (est.)", "Remark"]
    ].rename(columns={"Units_Sold": "Units Sold", "Inv_Units": "Inventory Units"})


def region_inv_table(sales, inv, month_key, product_names=None):
    """One row per Region (City) for the selected month: Units Sold
    (window), Inventory Units, DRR (est.), DOH (est.), Remark.

    Sales come from the month's full days only (partial day excluded);
    inventory is the undated snapshot. product_names (None/empty = all)
    filters both sides to those products. Returns
    (table, window_label, partial, n_days). The table is sorted by
    Inventory Units descending and is shown with st.dataframe so a column
    header click sorts it largest to smallest and back.
    """
    win, n_days, window_label, partial = _inv_window(sales, month_key)
    if inv is None or inv.empty:
        return pd.DataFrame(), window_label, partial, n_days
    inv_f = inv if not product_names else inv[inv["SKU_Name"].isin(product_names)]
    stock = inv_f.groupby("City", as_index=False).agg(Inv_Units=("Units", "sum"))
    if not win.empty:
        w = win if not product_names else win[win["SKU_Name"].isin(product_names)]
        sold = w.groupby("City", as_index=False).agg(Units_Sold=("Units", "sum"))
    else:
        sold = pd.DataFrame(columns=["City", "Units_Sold"])
    out = stock.merge(sold, on="City", how="outer")
    tbl = _add_drr_doh(out, n_days, "City").rename(columns={"City": "Region"})
    tbl = tbl.rename(columns={"Units Sold": "Units Sold (window)"})
    return (
        tbl.sort_values("Inventory Units", ascending=False).reset_index(drop=True),
        window_label, partial, n_days,
    )


def region_product_table(sales, inv, month_key, region, product_names=None):
    """Product-wise rows for one Region (City): Product, Units Sold,
    Inventory Units, DRR (est.), DOH (est.), Remark. Same month window
    as region_inv_table()."""
    win, n_days, _, _ = _inv_window(sales, month_key)
    if inv is None or inv.empty:
        return pd.DataFrame()
    inv_f = inv[inv["City"] == region]
    if product_names:
        inv_f = inv_f[inv_f["SKU_Name"].isin(product_names)]
    stock = inv_f.groupby("SKU_Name", as_index=False).agg(Inv_Units=("Units", "sum"))
    if not win.empty:
        w = win[win["City"] == region]
        if product_names:
            w = w[w["SKU_Name"].isin(product_names)]
        sold = w.groupby("SKU_Name", as_index=False).agg(Units_Sold=("Units", "sum"))
    else:
        sold = pd.DataFrame(columns=["SKU_Name", "Units_Sold"])
    out = stock.merge(sold, on="SKU_Name", how="outer")
    tbl = _add_drr_doh(out, n_days, "SKU_Name").rename(columns={"SKU_Name": "Product"})
    return tbl.sort_values("Inventory Units", ascending=False).reset_index(drop=True)


def product_region_table(sales, inv, month_key, product_name):
    """Region-wise rows for one product (by SKU name): Region, Units Sold,
    Inventory Units, DRR (est.), DOH (est.), Remark. Same month window
    as region_inv_table()."""
    win, n_days, _, _ = _inv_window(sales, month_key)
    if inv is None or inv.empty:
        return pd.DataFrame()
    inv_f = inv[inv["SKU_Name"] == product_name]
    stock = inv_f.groupby("City", as_index=False).agg(Inv_Units=("Units", "sum"))
    if not win.empty:
        w = win[win["SKU_Name"] == product_name]
        sold = w.groupby("City", as_index=False).agg(Units_Sold=("Units", "sum"))
    else:
        sold = pd.DataFrame(columns=["City", "Units_Sold"])
    out = stock.merge(sold, on="City", how="outer")
    tbl = _add_drr_doh(out, n_days, "City").rename(columns={"City": "Region"})
    return tbl.sort_values("Inventory Units", ascending=False).reset_index(drop=True)


def product_inv_summary(ads, sales, inv, month_key, product_names=None):
    """One row per product for the selected month: ad metrics from
    product-level ads (ProductID = SKU Number), overall GMV/units from
    the month's full-days sales, inventory from the snapshot, DRR (est.),
    DOH (est.), Remark.

    Ad rows with no month (unassigned period totals) are excluded — they
    carry no MonthKey. Overall orders cannot be derived (the sales file
    has no Order Id), so Ad Orders and Units Sold are shown instead and
    no overall-orders number is invented. Products with ads but no sales
    show overall 0 with a note; products with sales but no ads show ad
    metrics as "—". Returns (table, caption) — the caption says whether
    any unassigned ad rows were left out and that overall orders cannot
    be derived.
    """
    win, n_days, _, _ = _inv_window(sales, month_key)
    products = {}  # sku code -> {"name": ..., "category": ...}
    if inv is not None and not inv.empty:
        for r in inv.drop_duplicates("SKU_Code").itertuples():
            products[r.SKU_Code] = {"name": r.SKU_Name, "category": r.SKU_Sub_Category}
    if sales is not None and not sales.empty:
        for r in sales.drop_duplicates("SKU_Number").itertuples():
            products.setdefault(
                r.SKU_Number, {"name": r.SKU_Name, "category": r.SKU_Sub_Category}
            )
    unassigned_ads = 0
    if ads is not None and not ads.empty:
        pa = ads[ads["Level"] == "product"]
        unassigned_ads = int(pa["MonthKey"].isna().sum())
        if month_key is not None:
            pa = pa[pa["MonthKey"] == int(month_key)]
            for r in pa.drop_duplicates("ProductID").itertuples():
                products.setdefault(
                    r.ProductID, {"name": r.ProductName, "category": r.Category}
                )
    if product_names:
        products = {k: v for k, v in products.items() if v["name"] in product_names}
    if not win.empty:
        sagg = (
            win.groupby("SKU_Number")
            .agg(Units_Sold=("Units", "sum"), GMV=("GMV", "sum"))
            .reset_index()
        )
    else:
        sagg = pd.DataFrame(columns=["SKU_Number", "Units_Sold", "GMV"])
    if ads is not None and not ads.empty and month_key is not None:
        pa = ads[
            (ads["Level"] == "product") & (ads["MonthKey"] == int(month_key))
        ]
        aagg = aggregate_ads(pa, ["ProductID", "ProductName"]) if not pa.empty else pd.DataFrame()
    else:
        aagg = pd.DataFrame()
    if inv is not None and not inv.empty:
        iagg = inv.groupby("SKU_Code").agg(Inv_Units=("Units", "sum")).reset_index()
    else:
        iagg = pd.DataFrame(columns=["SKU_Code", "Inv_Units"])
    rows = []
    for code, meta in products.items():
        srow = sagg[sagg["SKU_Number"] == code]
        units = float(srow["Units_Sold"].iloc[0]) if not srow.empty else 0.0
        gmv = float(srow["GMV"].iloc[0]) if not srow.empty else 0.0
        arow = aagg[aagg["ProductID"] == code] if not aagg.empty else pd.DataFrame()
        has_ads = not arow.empty
        if has_ads:
            a = arow.iloc[0]
            spend = float(a["Spend"])
            ad_sales = float(a["Revenue"])
            roas = round(float(a["ROAS"]), 2)
            cpc = round(float(a["CPC"]), 2)
            clicks = int(a["Clicks"])
            acos = round(float(a["ACOS"]), 2)
            ad_orders = int(a["Orders"])
        else:
            spend = ad_sales = None
            roas = cpc = clicks = acos = ad_orders = DASH
        tacos = round(spend / gmv * 100, 2) if spend is not None and gmv > 0 else DASH
        irow = iagg[iagg["SKU_Code"] == code]
        inv_units = float(irow["Inv_Units"].iloc[0]) if not irow.empty else 0.0
        drr, doh, remark = _drr_doh_remark(units, inv_units, n_days)
        note = "No overall sales rows in this month" if has_ads and gmv == 0 else ""
        rows.append({
            "Product": meta["name"],
            "Category": meta["category"],
            "Spend": round(spend, 2) if spend is not None else DASH,
            "Ad Sales": round(ad_sales, 2) if ad_sales is not None else DASH,
            "ROAS": roas,
            "CPC": cpc,
            "Clicks": clicks,
            "ACOS": acos,
            "Ad Orders": ad_orders,
            "Total Sales": round(gmv, 2),
            "Units Sold": int(units),
            "TACOS": tacos,
            "Inventory Units": int(inv_units),
            "DRR (est.)": round(drr, 2),
            "DOH (est.)": round(doh, 1) if pd.notna(doh) else DASH,
            "Remark": remark,
            "Note": note,
        })
    cols = [
        "Product", "Category", "Spend", "Ad Sales", "ROAS", "CPC", "Clicks",
        "ACOS", "Ad Orders", "Total Sales", "Units Sold", "TACOS",
        "Inventory Units", "DRR (est.)", "DOH (est.)", "Remark", "Note",
    ]
    tbl = pd.DataFrame(rows, columns=cols)
    if not tbl.empty:
        tbl = tbl.sort_values("Total Sales", ascending=False).reset_index(drop=True)
    caption = (
        "Total Sales is overall GMV from the sales file for this month's full "
        "days. Overall orders cannot be derived — the sales file has no Order "
        "Id — so Ad Orders and Units Sold are shown instead; no overall-orders "
        "number is invented."
    )
    if unassigned_ads:
        caption = (
            f"Ad rows with no month assigned (period totals) are excluded from "
            f"this month's summary ({unassigned_ads} product-level row(s)). "
            + caption
        )
    return tbl, caption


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
# Voice assistant — rule-based Q&A context (no API key, no LLM)
# --------------------------------------------------------------------------
QA_SUGGESTED = [
    "Which month had the best ROAS, and why?",
    "Which campaign spent the most this month?",
    "Which product has the best DRR?",
    "Which products have less than 30 days of cover?",
    "Which region has the lowest DOH?",
    "Do weekends sell more than weekdays?",
    "What is our overall ROAS?",
    "Which keywords spent money but got zero orders?",
]


def _qa_short_name(name):
    """Short display name: base before "|" + pack size as 250g / 1Kg.

    "Marvel Premium Tea | ... Chai Patti 250.0 GRAM" -> "Premium Tea 250g".
    The full SKU name stays in "name"; "short" is only for matching and
    display in voice answers.
    """
    s = str(name or "")
    base = s.split("|")[0].strip()
    base = re.sub(r"(?i)^marvel\s+", "", base).strip()
    base = re.sub(r"(?i)^tea\s+", "", base).strip()
    if "combo" in s.lower() and "combo" not in base.lower():
        base = base + " Combo"
    m = re.search(r"(?i)(\d+(?:\.\d+)?)\s*(gram|kilogram)\b", s)
    if m:
        val = float(m.group(1))
        val = int(val) if val == int(val) else val
        unit = "g" if m.group(2).lower().startswith("gram") else "Kg"
        # Strip the pack from the base first: "Organic Green Tea 100.0 GRAM"
        # must become "Organic Green Tea 100g", not "... 100.0 GRAM 100g".
        base = re.sub(r"(?i)\s*\d+(?:\.\d+)?\s*(gram|kilogram)\b", "", base).strip()
        return f"{base} {val}{unit}".strip()
    return base


def _qa_num(x):
    """float or None (NaN-safe) for a JSON context value."""
    try:
        v = float(x)
    except (TypeError, ValueError):
        return None
    if pd.isna(v):
        return None
    return round(v, 2)


def _qa_int(x):
    """int or 0 (NaN-safe) for a JSON context value."""
    try:
        v = float(x)
    except (TypeError, ValueError):
        return 0
    if pd.isna(v):
        return 0
    return int(v)


def _qa_safe(x, default=0):
    """float or default for merged/grouped values that may be NaN."""
    try:
        v = float(x)
    except (TypeError, ValueError):
        return default
    if pd.isna(v):
        return default
    return v


def _qa_totals(df):
    """Summed ad metrics + ratios recomputed from totals (never file ratios)."""
    t = totals_dict(df)
    if df is None or df.empty:
        row = {c: 0 for c in METRIC_COLS}
    else:
        row = add_metrics(pd.DataFrame([t])).iloc[0].to_dict()
    return {
        "spend": _qa_num(row.get("Spend")),
        "revenue": _qa_num(row.get("Revenue")),
        "orders": _qa_int(row.get("Orders")),
        "impressions": _qa_int(row.get("Impressions")),
        "clicks": _qa_int(row.get("Clicks")),
        "atc": _qa_int(row.get("Atc")),
        "same_skus": _qa_int(row.get("Same_skus")),
        "other_skus": _qa_int(row.get("Other_skus")),
        "halo_pct": _qa_num(row.get("Halo%")),
        "roas": _qa_num(row.get("ROAS")),
        "acos": _qa_num(row.get("ACOS")),
        "cpc": _qa_num(row.get("CPC")),
        "cpm": _qa_num(row.get("CPM")),
        "ctr": _qa_num(row.get("CTR")),
        "cvr": _qa_num(row.get("CVR")),
        "aov": _qa_num(row.get("AOV")),
    }


def _qa_growth_rows(ads, level, group_cols, name_col, latest_key, prev_key,
                   short_map=None, short_key=None):
    """Revenue change, latest month vs previous month, per entity.

    Only entities with rows in both months have a change to rank.
    Returns [{name, cur, prev, delta, delta_pct}] sorted by delta desc.
    When a short_map is given (product level: ProductID -> short name from
    the sales SKU names), rows also carry "short" for voice answers.
    """
    if ads is None or ads.empty or latest_key is None or prev_key is None:
        return []
    if level == "category":
        sub = category_level_ads(ads)
    else:
        sub = ads[ads["Level"] == level]
    if sub.empty:
        return []
    agg = aggregate_ads(sub, ["MonthKey"] + group_cols)
    cur = agg[agg["MonthKey"] == int(latest_key)]
    prev = agg[agg["MonthKey"] == int(prev_key)]
    if cur.empty or prev.empty:
        return []
    m = cur.merge(prev, on=group_cols, suffixes=("_cur", "_prev"))
    rows = []
    for r in m.itertuples():
        cur_r = _qa_num(getattr(r, "Revenue_cur", None))
        prev_r = _qa_num(getattr(r, "Revenue_prev", None))
        if cur_r is None or prev_r is None:
            continue
        delta = round(cur_r - prev_r, 2)
        pct = round(delta / prev_r * 100, 1) if prev_r else None
        rows.append({
            "name": str(getattr(r, name_col)),
            "short": (short_map.get(str(getattr(r, short_key)), "")
                      or _qa_short_name(getattr(r, name_col)))
                     if short_map is not None and short_key is not None
                     else None,
            "cur": cur_r, "prev": prev_r, "delta": delta, "delta_pct": pct,
        })
    rows.sort(key=lambda x: x["delta"], reverse=True)
    return rows[:30]


def build_qa_context(ads, sales, inv, ads_h, sources=None, overlap_log=None):
    """JSON-safe context for the rule-based voice assistant.

    Everything the JS intents need, computed from the uploaded frames:
    overall totals, months, campaigns, products, categories, keywords,
    cities, daily/weekly/weekday sales, inventory DRR/DOH, regions and
    data checks. Empty inputs give empty structures, never an exception.
    All ratios are recomputed from summed totals; nothing is taken from
    the files' per-row ratio columns.
    """
    ctx = {
        "has_ads": bool(ads is not None and not ads.empty),
        "has_sales": bool(sales is not None and not sales.empty),
        "has_inv": bool(inv is not None and not inv.empty),
        "daily_ad_note": (
            "Your ad files are monthly (Duration) or period totals, so "
            "daily or weekly ad values would have to be invented — the "
            "app never invents them. Upload an ad file with daily dates "
            "to answer daily or weekly ad questions."
        ),
        "overall": _qa_totals(ads_h if ads_h is not None else pd.DataFrame()),
        "months": [], "months_note": "",
        "campaigns": [], "campaigns_month": [],
        "products": [], "products_month": [],
        "categories": [], "categories_month": [],
        "keywords": [], "keywords_month": [],
        "match_types": {}, "match_types_month": {},
        "zero_sale": {"keywords": {"spend": 0, "rows": 0, "top": []},
                      "products": {"spend": 0, "rows": 0, "top": []},
                      "campaigns": {"spend": 0, "rows": 0, "top": []}},
        "cities": [], "cities_month": [],
        "daily": [], "weeks": [], "weekdays": [],
        "weekend_vs_weekday": {"weekend": {}, "weekday": {}},
        "avg_daily": {}, "seven_vs_seven": None, "seven_note": "",
        "last30": {}, "prev30": {},
        "inventory_products": [], "inventory_top_city": [],
        "regions": [], "regions_30d": [], "inv_pc": [],
        "overall_cover_days": None,
        "stockouts": {"cities_zero_inv_with_sales": [], "products_zero_inv": [],
                      "cities_no_sales_with_inv": []},
        "growth": {"campaigns": [], "products": [], "categories": []},
        "checks": {"levels": [], "unrecognised": [], "overlap": []},
        "gaps": [], "ad_months_without_sales": [],
        "latest_month": None, "prev_month": None,
        "period": "No data uploaded", "as_of": None,
        "suggested": list(QA_SUGGESTED),
    }
    if ads is None:
        ads = pd.DataFrame()
    if ads_h is None:
        ads_h = pd.DataFrame()
    if sales is None:
        sales = pd.DataFrame()
    if inv is None:
        inv = pd.DataFrame()

    # ---- months ------------------------------------------------------------
    ad_keys = sorted(
        int(k) for k in ads_h["MonthKey"].dropna().unique()
    ) if not ads_h.empty and "MonthKey" in ads_h.columns else []
    sales_keys = sorted(
        int(k) for k in sales["MonthKey"].dropna().unique()
    ) if not sales.empty and "MonthKey" in sales.columns else []
    latest_key = ad_keys[-1] if ad_keys else None
    prev_key = prev_month_key(latest_key) if latest_key is not None else None
    latest_sales_key = sales_keys[-1] if sales_keys else None
    if latest_key is not None:
        ctx["latest_month"] = {"key": latest_key,
                               "label": month_label(latest_key // 100, latest_key % 100)}
    if prev_key is not None and prev_key in ad_keys:
        ctx["prev_month"] = {"key": prev_key,
                             "label": month_label(prev_key // 100, prev_key % 100)}
    elif prev_key is not None:
        ctx["prev_month"] = {"key": prev_key,
                             "label": month_label(prev_key // 100, prev_key % 100)}
    if ad_keys:
        ctx["period"] = ", ".join(
            month_label(k // 100, k % 100) for k in ad_keys)
    elif sales_keys:
        ctx["period"] = ", ".join(
            month_label(k // 100, k % 100) for k in sales_keys)
    elif not ads.empty or not sales.empty:
        ctx["period"] = "Period total"

    if not ads_h.empty and ad_keys:
        g = aggregate_ads(
            ads_h[ads_h["MonthKey"].notna()], ["MonthKey", "MonthLabel"])
        gmv_map = {}
        if not sales.empty:
            gs = (sales[sales["MonthKey"].notna()]
                  .groupby("MonthKey")
                  .agg(gmv=("GMV", "sum"), units=("Units", "sum")))
            gmv_map = {int(k): (_qa_num(v["gmv"]), _qa_num(v["units"]))
                       for k, v in gs.iterrows()}
        prev_m = None
        for r in g.sort_values("MonthKey").to_dict("records"):
            mk = int(r["MonthKey"])
            spend = _qa_num(r.get("Spend"))
            rev = _qa_num(r.get("Revenue"))
            gmv, units = gmv_map.get(mk, (None, None))
            m = {
                "key": mk, "label": str(r["MonthLabel"]),
                "spend": spend, "revenue": rev,
                "orders": _qa_int(r.get("Orders")),
                "impressions": _qa_int(r.get("Impressions")),
                "clicks": _qa_int(r.get("Clicks")),
                "roas": _qa_num(r.get("ROAS")), "acos": _qa_num(r.get("ACOS")),
                "cpc": _qa_num(r.get("CPC")), "cpm": _qa_num(r.get("CPM")),
                "ctr": _qa_num(r.get("CTR")),
                "gmv": gmv, "units": units,
                "tacos": round(spend / gmv * 100, 2) if spend and gmv else None,
                "troas": round(gmv / spend, 2) if spend and gmv else None,
                "spend_mom": None, "revenue_mom": None,
                "orders_mom": None, "roas_mom": None,
            }
            if prev_m is not None:
                for col, key in [("spend", "spend_mom"), ("revenue", "revenue_mom"),
                                 ("orders", "orders_mom"), ("roas", "roas_mom")]:
                    pv = prev_m.get(col)
                    cv = m.get(col)
                    if pv and cv is not None:
                        m[key] = round((cv - pv) / abs(pv) * 100, 1)
            ctx["months"].append(m)
            prev_m = m
    elif not ads.empty:
        ctx["months_note"] = (
            "No dated ad rows — assign a month to the dateless files in "
            "the sidebar to compare months."
        )
    # Overall GMV / units / TACOS / TROAS on the headline totals.
    if not sales.empty:
        gmv = _qa_num(sales["GMV"].sum())
        units = _qa_num(sales["Units"].sum())
        ctx["overall"]["gmv"] = gmv
        ctx["overall"]["units"] = units
        spend = ctx["overall"].get("spend")
        if spend and gmv:
            ctx["overall"]["tacos"] = round(spend / gmv * 100, 2)
            ctx["overall"]["troas"] = round(gmv / spend, 2)
        else:
            ctx["overall"]["tacos"] = None
            ctx["overall"]["troas"] = None
    else:
        ctx["overall"]["gmv"] = None
        ctx["overall"]["units"] = None
        ctx["overall"]["tacos"] = None
        ctx["overall"]["troas"] = None

    # ---- entity tables (all-time + latest/previous month) ------------------
    month_keys = [k for k in (latest_key, prev_key) if k is not None]

    def _camp_rows(df):
        rows = []
        for r in df.to_dict("records"):
            rows.append({
                "name": str(r.get("CampaignName", "")),
                "ad_type": str(r.get("AdType", "")),
                "status": str(r.get("Status", "")),
                "type": str(r.get("CampaignType", "")),
                "spend": _qa_num(r.get("Spend")),
                "revenue": _qa_num(r.get("Revenue")),
                "orders": _qa_int(r.get("Orders")),
                "roas": _qa_num(r.get("ROAS")),
                "acos": _qa_num(r.get("ACOS")),
                "cpc": _qa_num(r.get("CPC")),
                "cpm": _qa_num(r.get("CPM")),
                "ctr": _qa_num(r.get("CTR")),
                "impressions": _qa_int(r.get("Impressions")),
                "clicks": _qa_int(r.get("Clicks")),
                "atc": _qa_int(r.get("Atc")),
                "same": _qa_int(r.get("Same_skus")),
                "other": _qa_int(r.get("Other_skus")),
                "halo": _qa_num(r.get("Halo%")),
                "month_key": _qa_int(r.get("MonthKey")) or None,
                "month_label": str(r.get("MonthLabel", "")),
            })
        return rows

    if not ads.empty and "Level" in ads.columns:
        # Campaigns come from the winning level per (Ad Type, Month)
        # (headline_ads), so a Product-only upload still yields campaign
        # rows and a Campaign + Product upload never double-counts.
        camp = headline_ads(ads)
        if not camp.empty:
            agg = aggregate_ads(
                camp, ["AdType", "CampaignName", "CampaignType", "Status"])
            ctx["campaigns"] = _camp_rows(agg)
            agg_m = aggregate_ads(
                camp, ["MonthKey", "MonthLabel", "AdType", "CampaignName",
                       "CampaignType", "Status"])
            ctx["campaigns_month"] = _camp_rows(
                agg_m[agg_m["MonthKey"].isin(month_keys)]) if month_keys else []
            camp0 = agg[agg["Orders"] == 0]
            ctx["zero_sale"]["campaigns"] = {
                "spend": _qa_num(camp0["Spend"].sum()),
                "rows": int(len(camp0)),
                "top": [{"name": str(r.get("CampaignName", "")),
                         "spend": _qa_num(r.get("Spend"))}
                        for r in camp0.sort_values("Spend", ascending=False)
                        .head(5).to_dict("records")],
            }
        prod = ads[ads["Level"] == "product"]
        if not prod.empty:
            agg = aggregate_ads(
                prod, ["ProductID", "ProductName", "Category"])
            sales_by_sku = pd.DataFrame()
            sales_short = {}
            if not sales.empty:
                sales_by_sku = (sales.groupby("SKU_Number")
                                .agg(gmv=("GMV", "sum"), units=("Units", "sum"))
                                .reset_index())
                for _, sr in sales.drop_duplicates("SKU_Number").iterrows():
                    sales_short[str(sr["SKU_Number"])] = _qa_short_name(
                        sr.get("SKU_Name", ""))
            rows = []
            for r in agg.to_dict("records"):
                pid = str(r.get("ProductID", ""))
                srow = (sales_by_sku[sales_by_sku["SKU_Number"] == pid]
                        if not sales_by_sku.empty else pd.DataFrame())
                gmv = _qa_num(srow.iloc[0]["gmv"]) if not srow.empty else None
                units = _qa_num(srow.iloc[0]["units"]) if not srow.empty else None
                spend = _qa_num(r.get("Spend"))
                rows.append({
                    "name": str(r.get("ProductName", "")),
                    # Prefer the sales SKU name's short form: the ad name
                    # often has no pack size ("Premium Tea" for both the
                    # 250g and the 1Kg SKU), while the sales name does.
                    "short": sales_short.get(pid) or _qa_short_name(
                        r.get("ProductName", "")),
                    "id": pid,
                    "category": str(r.get("Category", "")),
                    "spend": spend, "revenue": _qa_num(r.get("Revenue")),
                    "orders": _qa_int(r.get("Orders")),
                    "roas": _qa_num(r.get("ROAS")),
                    "acos": _qa_num(r.get("ACOS")),
                    "cpc": _qa_num(r.get("CPC")),
                    "cpm": _qa_num(r.get("CPM")),
                    "ctr": _qa_num(r.get("CTR")),
                    "impressions": _qa_int(r.get("Impressions")),
                    "clicks": _qa_int(r.get("Clicks")),
                    "atc": _qa_int(r.get("Atc")),
                    "same": _qa_int(r.get("Same_skus")),
                    "other": _qa_int(r.get("Other_skus")),
                    "halo": _qa_num(r.get("Halo%")),
                    "gmv": gmv, "units": units,
                    "tacos": round(spend / gmv * 100, 2) if spend and gmv else None,
                })
            ctx["products"] = rows
            if month_keys:
                agg_m = aggregate_ads(
                    prod, ["MonthKey", "MonthLabel", "ProductID",
                           "ProductName", "Category"])
                mrows = []
                for r in agg_m[agg_m["MonthKey"].isin(month_keys)].to_dict("records"):
                    spend = _qa_num(r.get("Spend"))
                    mrows.append({
                        "name": str(r.get("ProductName", "")),
                        "short": sales_short.get(str(r.get("ProductID", ""))) or _qa_short_name(r.get("ProductName", "")),
                        "id": str(r.get("ProductID", "")),
                        "category": str(r.get("Category", "")),
                        "spend": spend, "revenue": _qa_num(r.get("Revenue")),
                        "orders": _qa_int(r.get("Orders")),
                        "roas": _qa_num(r.get("ROAS")),
                        "acos": _qa_num(r.get("ACOS")),
                        "cpc": _qa_num(r.get("CPC")),
                        "month_key": int(r["MonthKey"]),
                        "month_label": str(r.get("MonthLabel", "")),
                    })
                ctx["products_month"] = mrows
            prod0 = prod[prod["Orders"] == 0]
            ctx["zero_sale"]["products"] = {
                "spend": _qa_num(prod0["Spend"].sum()),
                "rows": int(len(prod0)),
                "top": [{"name": str(r.get("ProductName", "")),
                         "short": sales_short.get(str(r.get("ProductID", ""))) or _qa_short_name(r.get("ProductName", "")),
                         "spend": _qa_num(r.get("Spend"))}
                        for r in prod0.sort_values("Spend", ascending=False)
                        .head(5).to_dict("records")],
            }
        kw = ads[ads["Level"] == "keyword"]
        if not kw.empty:
            agg = aggregate_ads(
                kw, ["KeywordName", "KeywordMatchType", "CampaignName"])
            agg = agg.sort_values("Spend", ascending=False)
            rows = [{
                "kw": str(r.get("KeywordName", "")),
                "match": str(r.get("KeywordMatchType", "")),
                "campaign": str(r.get("CampaignName", "")),
                "spend": _qa_num(r.get("Spend")),
                "revenue": _qa_num(r.get("Revenue")),
                "orders": _qa_int(r.get("Orders")),
                "roas": _qa_num(r.get("ROAS")),
                "cpc": _qa_num(r.get("CPC")),
                "ctr": _qa_num(r.get("CTR")),
                "impressions": _qa_int(r.get("Impressions")),
                "clicks": _qa_int(r.get("Clicks")),
            } for r in agg.head(100).to_dict("records")]
            ctx["keywords"] = rows
            if month_keys:
                agg_m = aggregate_ads(
                    kw, ["MonthKey", "MonthLabel", "KeywordName",
                         "KeywordMatchType", "CampaignName"])
                agg_m = agg_m[agg_m["MonthKey"].isin(month_keys)]
                agg_m = agg_m.sort_values("Spend", ascending=False)
                mrows = [{
                    "kw": str(r.get("KeywordName", "")),
                    "match": str(r.get("KeywordMatchType", "")),
                    "campaign": str(r.get("CampaignName", "")),
                    "spend": _qa_num(r.get("Spend")),
                    "revenue": _qa_num(r.get("Revenue")),
                    "orders": _qa_int(r.get("Orders")),
                    "roas": _qa_num(r.get("ROAS")),
                    "cpc": _qa_num(r.get("CPC")),
                    "month_key": int(r["MonthKey"]),
                    "month_label": str(r.get("MonthLabel", "")),
                } for r in agg_m.head(100).to_dict("records")]
                ctx["keywords_month"] = mrows
            mt = aggregate_ads(kw, ["KeywordMatchType"])
            ctx["match_types"] = {}
            for r in mt.to_dict("records"):
                ctx["match_types"][str(r.get("KeywordMatchType", ""))] = _qa_totals(
                    pd.DataFrame([{c: r.get(c, 0) for c in METRIC_COLS}]))
            if month_keys and latest_key is not None:
                mt = aggregate_ads(
                    kw[kw["MonthKey"] == int(latest_key)], ["KeywordMatchType"])
                ctx["match_types_month"] = {}
                for r in mt.to_dict("records"):
                    ctx["match_types_month"][str(r.get("KeywordMatchType", ""))] = _qa_totals(
                        pd.DataFrame([{c: r.get(c, 0) for c in METRIC_COLS}]))
            kw0 = kw[kw["Orders"] == 0]
            ctx["zero_sale"]["keywords"] = {
                "spend": _qa_num(kw0["Spend"].sum()),
                "rows": int(len(kw0)),
                "top": [{"name": str(r.get("KeywordName", "")),
                         "match": str(r.get("KeywordMatchType", "")),
                         "spend": _qa_num(r.get("Spend"))}
                        for r in kw0.sort_values("Spend", ascending=False)
                        .head(5).to_dict("records")],
            }
        # ---- categories ----------------------------------------------------
        cat_ads = category_level_ads(ads)
        if not cat_ads.empty:
            agg = aggregate_ads(cat_ads, ["Category"])
            cat_sales = pd.DataFrame()
            if not sales.empty:
                cs = sales[sales["SKU_Sub_Category"] != ""]
                if not cs.empty:
                    cat_sales = (cs.groupby("SKU_Sub_Category")
                                 .agg(gmv=("GMV", "sum"), units=("Units", "sum"))
                                 .reset_index())
            rows = []
            for r in agg.to_dict("records"):
                cat = str(r.get("Category", ""))
                srow = (cat_sales[cat_sales["SKU_Sub_Category"] == cat]
                        if not cat_sales.empty else pd.DataFrame())
                gmv = _qa_num(srow.iloc[0]["gmv"]) if not srow.empty else None
                units = _qa_num(srow.iloc[0]["units"]) if not srow.empty else None
                spend = _qa_num(r.get("Spend"))
                n_prod = len({p["name"] for p in ctx["products"]
                              if p.get("category") == cat}) if ctx["products"] else 0
                rows.append({
                    "name": cat, "spend": spend,
                    "revenue": _qa_num(r.get("Revenue")),
                    "orders": _qa_int(r.get("Orders")),
                    "roas": _qa_num(r.get("ROAS")),
                    "acos": _qa_num(r.get("ACOS")),
                    "cpc": _qa_num(r.get("CPC")),
                    "gmv": gmv, "units": units,
                    "tacos": round(spend / gmv * 100, 2) if spend and gmv else None,
                    "troas": round(gmv / spend, 2) if spend and gmv else None,
                    "products": n_prod,
                })
            ctx["categories"] = rows
            if month_keys:
                agg_m = aggregate_ads(cat_ads, ["MonthKey", "MonthLabel", "Category"])
                cat_gmv_m = {}
                if not sales.empty:
                    cs = sales[sales["SKU_Sub_Category"] != ""]
                    if not cs.empty:
                        cg = cs.groupby(["MonthKey", "SKU_Sub_Category"])["GMV"].sum()
                        cat_gmv_m = {(int(k[0]), str(k[1])): _qa_num(v)
                                     for k, v in cg.items()}
                mrows = []
                for r in agg_m[agg_m["MonthKey"].isin(month_keys)].to_dict("records"):
                    spend = _qa_num(r.get("Spend"))
                    gmv = cat_gmv_m.get(
                        (int(r["MonthKey"]), str(r.get("Category", ""))))
                    mrows.append({
                        "name": str(r.get("Category", "")),
                        "spend": spend,
                        "revenue": _qa_num(r.get("Revenue")),
                        "orders": _qa_int(r.get("Orders")),
                        "roas": _qa_num(r.get("ROAS")),
                        "acos": _qa_num(r.get("ACOS")),
                        "gmv": gmv,
                        "tacos": round(spend / gmv * 100, 2) if spend and gmv else None,
                        "troas": round(gmv / spend, 2) if spend and gmv else None,
                        "month_key": int(r["MonthKey"]),
                        "month_label": str(r.get("MonthLabel", "")),
                    })
                ctx["categories_month"] = mrows
        # ---- cities ---------------------------------------------------------
        city = ads[ads["Level"] == "city"]
        sales_by_city = pd.DataFrame()
        if not sales.empty:
            sales_by_city = (sales.groupby("City")
                             .agg(gmv=("GMV", "sum"), units=("Units", "sum"))
                             .reset_index())
        city_rows = {}
        if not city.empty:
            agg = aggregate_ads(city, ["City"])
            for r in agg.to_dict("records"):
                c = str(r.get("City", ""))
                city_rows[c] = {
                    "city": c, "spend": _qa_num(r.get("Spend")),
                    "revenue": _qa_num(r.get("Revenue")),
                    "orders": _qa_int(r.get("Orders")),
                    "roas": _qa_num(r.get("ROAS")),
                    "acos": _qa_num(r.get("ACOS")),
                    "gmv": None, "units": None, "aov": None,
                }
        if not sales_by_city.empty:
            for r in sales_by_city.to_dict("records"):
                c = str(r.get("City", ""))
                gmv = _qa_num(r.get("gmv"))
                units = _qa_num(r.get("units"))
                row = city_rows.get(c, {"city": c, "spend": None, "revenue": None,
                                        "orders": None, "roas": None, "acos": None})
                row["gmv"] = gmv
                row["units"] = units
                row["aov"] = round(gmv / units, 2) if gmv and units else None
                city_rows[c] = row
        ctx["cities"] = sorted(city_rows.values(),
                               key=lambda x: x.get("gmv") or 0, reverse=True)
        if month_keys and not city.empty:
            agg_m = aggregate_ads(city, ["MonthKey", "MonthLabel", "City"])
            ctx["cities_month"] = [{
                "city": str(r.get("City", "")),
                "spend": _qa_num(r.get("Spend")),
                "revenue": _qa_num(r.get("Revenue")),
                "orders": _qa_int(r.get("Orders")),
                "roas": _qa_num(r.get("ROAS")),
                "month_key": int(r["MonthKey"]),
                "month_label": str(r.get("MonthLabel", "")),
            } for r in agg_m[agg_m["MonthKey"].isin(month_keys)].to_dict("records")]

    # ---- daily / weekly / weekday sales ------------------------------------
    if not sales.empty and "Date" in sales.columns:
        d = (sales.dropna(subset=["Date"])
             .groupby("Date")
             .agg(units=("Units", "sum"), gmv=("GMV", "sum"))
             .reset_index().sort_values("Date"))
        if not d.empty:
            ctx["as_of"] = str(pd.to_datetime(d["Date"].iloc[-1]).date())
            daily = []
            for r in d.tail(400).to_dict("records"):
                dt = pd.to_datetime(r["Date"])
                units = _qa_num(r.get("units"))
                gmv = _qa_num(r.get("gmv"))
                daily.append({
                    "date": str(dt.date()),
                    "units": units, "gmv": gmv,
                    "aov": round(gmv / units, 2) if gmv and units else None,
                    "wd": dt.strftime("%a"),
                })
            ctx["daily"] = daily
            # Flag the trailing partial day (if any): weekly, weekday,
            # weekend and day-over-day answers use full days only, so a
            # partial day can never be the "biggest drop" or skew a weekday.
            _, full_s, _, _ = sales_window(sales)
            full_dates = set(
                full_s["Date"].dt.date.astype(str)) if not full_s.empty else set()
            for x in daily:
                x["full"] = x["date"] in full_dates
            full_daily = [x for x in daily if x["full"]]
            d_full = d[d["Date"].dt.date.astype(str).isin(full_dates)]
            d2 = d_full.copy()
            d2["week"] = (d2["Date"].dt.day - 1) // 7 + 1
            weeks = []
            for (y, m, w), grp in d2.groupby([d2["Date"].dt.year,
                                              d2["Date"].dt.month, "week"]):
                units = _qa_num(grp["units"].sum())
                gmv = _qa_num(grp["gmv"].sum())
                d0, d1 = grp["Date"].min(), grp["Date"].max()
                weeks.append({
                    "label": f"{month_label(y, m)} Week {int(w)} "
                             f"({d0.day}–{d1.day} {MONTH_ABBR[int(m)]})",
                    "month": month_label(y, m),
                    "units": units, "gmv": gmv,
                    "aov": round(gmv / units, 2) if gmv and units else None,
                })
            ctx["weeks"] = weeks
            wd_order = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
            wd_rows = []
            for wd in wd_order:
                sub = [x for x in full_daily if x["wd"] == wd]
                if not sub:
                    continue
                units = sum(x["units"] or 0 for x in sub)
                gmv = sum(x["gmv"] or 0 for x in sub)
                wd_rows.append({
                    "wd": wd, "units": _qa_num(units), "gmv": _qa_num(gmv),
                    "aov": round(gmv / units, 2) if units else None,
                    "days": len(sub),
                })
            ctx["weekdays"] = wd_rows
            we = [x for x in full_daily if x["wd"] in ("Sat", "Sun")]
            wk = [x for x in full_daily if x["wd"] not in ("Sat", "Sun")]
            for key, sub in [("weekend", we), ("weekday", wk)]:
                units = sum(x["units"] or 0 for x in sub)
                gmv = sum(x["gmv"] or 0 for x in sub)
                ctx["weekend_vs_weekday"][key] = {
                    "units": _qa_num(units), "gmv": _qa_num(gmv),
                    "aov": round(gmv / units, 2) if units else None,
                    "days": len(sub),
                }
            # Averages over the latest month's full days.
            if latest_sales_key is not None:
                _, full_m, label_m, _ = sales_window_for_month(sales, latest_sales_key)
            else:
                _, full_m, label_m, _ = sales_window(sales)
            if not full_m.empty:
                ctx["avg_daily"] = {
                    "units": round(float(full_m["Units"].mean()), 1),
                    "gmv": round(float(full_m["GMV"].mean()), 0),
                    "days": int(len(full_m)), "label": label_m,
                }
            dg = daily_growth_summary(sales)
            if dg.get("seven_vs_seven"):
                s7 = dg["seven_vs_seven"]
                ctx["seven_vs_seven"] = {
                    "label": s7["label"],
                    "last7_units": _qa_num(s7["last7_units"]),
                    "prev7_units": _qa_num(s7["prev7_units"]),
                    "last7_gmv": _qa_num(s7["last7_gmv"]),
                    "prev7_gmv": _qa_num(s7["prev7_gmv"]),
                }
            else:
                ctx["seven_note"] = dg.get("seven_vs_seven_note", "")
            # Last 30 days vs previous 30 days (sales, exact daily totals).
            end = pd.to_datetime(d["Date"].max())
            last = d[d["Date"] > end - pd.Timedelta(days=30)]
            prev = d[(d["Date"] <= end - pd.Timedelta(days=30))
                     & (d["Date"] > end - pd.Timedelta(days=60))]
            ctx["last30"] = {
                "label": f"{(end - pd.Timedelta(days=29)).date()} to {end.date()}",
                "units": _qa_num(last["units"].sum()),
                "gmv": _qa_num(last["gmv"].sum()),
            }
            if not prev.empty:
                ctx["prev30"] = {
                    "label": f"{(end - pd.Timedelta(days=59)).date()} to "
                             f"{(end - pd.Timedelta(days=30)).date()}",
                    "units": _qa_num(prev["units"].sum()),
                    "gmv": _qa_num(prev["gmv"].sum()),
                }

    # ---- inventory -----------------------------------------------------------
    if not inv.empty and not sales.empty:
        inv_tbl, _, _, _ = inv_overview(sales, inv, month_key=latest_sales_key)
        if not inv_tbl.empty:
            rows = []
            for r in inv_tbl.to_dict("records"):
                rows.append({
                    "name": str(r.get("SKU Name", "")),
                    "short": _qa_short_name(r.get("SKU Name", "")),
                    "category": str(r.get("Category", "")),
                    "inv_units": _qa_int(r.get("Inventory Units")),
                    "units_sold": _qa_int(r.get("Units Sold (window)")),
                    "gmv": _qa_num(r.get("GMV (window)")),
                    "drr": _qa_num(r.get("DRR (est.)")),
                    "doh": _qa_num(r.get("DOH (est.)")),
                    "remark": str(r.get("Status", "")),
                })
            ctx["inventory_products"] = rows
            if latest_sales_key is not None:
                _, full_w, _, _ = sales_window_for_month(sales, latest_sales_key)
            else:
                _, full_w, _, _ = sales_window(sales)
            n_days = len(full_w)
            total_sold = sum(r["units_sold"] for r in rows)
            total_inv = sum(r["inv_units"] for r in rows)
            if n_days and total_sold:
                ctx["overall_cover_days"] = round(
                    total_inv / (total_sold / n_days), 1)
            top = (inv.groupby(["SKU_Name", "City"])["Units"].sum()
                   .reset_index().sort_values("Units", ascending=False))
            seen = set()
            for r in top.to_dict("records"):
                name = str(r.get("SKU_Name", ""))
                if name in seen:
                    continue
                seen.add(name)
                ctx["inventory_top_city"].append({
                    "product": name, "short": _qa_short_name(name),
                    "city": str(r.get("City", "")),
                    "units": _qa_int(r.get("Units")),
                })
        # Regions: full-days sales window (latest month, else all) + snapshot.
        if latest_sales_key is not None:
            win, n_days, _, _ = _inv_window(sales, latest_sales_key)
        else:
            _, full_all, _, _ = sales_window(sales)
            win = (sales[sales["Date"].isin(full_all["Date"])]
                   if not full_all.empty else pd.DataFrame())
            n_days = len(full_all)

        def _region_rows(win_sales, days):
            out_rows = []
            stock = inv.groupby("City", as_index=False).agg(
                inv_units=("Units", "sum"))
            if win_sales is not None and not win_sales.empty:
                sold = win_sales.groupby("City", as_index=False).agg(
                    units_sold=("Units", "sum"), gmv=("GMV", "sum"))
            else:
                sold = pd.DataFrame(columns=["City", "units_sold", "gmv"])
            merged = stock.merge(sold, on="City", how="outer")
            for r in merged.to_dict("records"):
                us = _qa_int(_qa_safe(r.get("units_sold")))
                iu = _qa_int(_qa_safe(r.get("inv_units")))
                gmv = _qa_num(r.get("gmv"))
                drr, doh, remark = _drr_doh_remark(us, iu, days)
                out_rows.append({
                    "region": str(r.get("City", "")),
                    "units_sold": us, "gmv": gmv, "inv_units": iu,
                    "drr": round(drr, 2),
                    "doh": round(doh, 1) if pd.notna(doh) else None,
                    "remark": remark,
                })
            out_rows.sort(key=lambda x: x["inv_units"], reverse=True)
            return out_rows

        ctx["regions"] = _region_rows(win, n_days)
        # Last 30 days of the sales window (full days only).
        if not sales.empty and "Date" in sales.columns:
            _, full_all2, _, _ = sales_window(sales)
            if not full_all2.empty:
                cutoff = full_all2["Date"].max() - pd.Timedelta(days=29)
                full30 = full_all2[full_all2["Date"] >= cutoff]
                win30 = sales[sales["Date"].isin(full30["Date"])]
                ctx["regions_30d"] = _region_rows(win30, len(full30))
        # Product x city (compact keys) for run-out and risk questions.
        stock_pc = inv.groupby(["SKU_Name", "City"], as_index=False).agg(
            inv_units=("Units", "sum"))
        if win is not None and not win.empty:
            sold_pc = win.groupby(["SKU_Name", "City"], as_index=False).agg(
                units_sold=("Units", "sum"))
        else:
            sold_pc = pd.DataFrame(columns=["SKU_Name", "City", "units_sold"])
        merged_pc = stock_pc.merge(sold_pc, on=["SKU_Name", "City"], how="outer")
        pc_rows = []
        for r in merged_pc.to_dict("records"):
            us = _qa_int(_qa_safe(r.get("units_sold")))
            iu = _qa_int(_qa_safe(r.get("inv_units")))
            if iu <= 0 and us <= 0:
                continue
            drr, doh, remark = _drr_doh_remark(us, iu, n_days)
            pc_rows.append({
                "p": str(r.get("SKU_Name", "")),
                "ps": _qa_short_name(r.get("SKU_Name", "")),
                "r": str(r.get("City", "")),
                "s": us, "i": iu, "d": round(drr, 2),
                "h": round(doh, 1) if pd.notna(doh) else None, "k": remark,
            })
        ctx["inv_pc"] = pc_rows[:1000]
        # Stock-out evidence.
        win_cities = set(win["City"].unique()) if win is not None and not win.empty else set()
        inv_by_city = inv.groupby("City")["Units"].sum()
        ctx["stockouts"]["cities_zero_inv_with_sales"] = sorted(
            c for c in win_cities if _qa_safe(inv_by_city.get(c, 0)) <= 0)
        inv_by_prod = inv.groupby("SKU_Name")["Units"].sum()
        ctx["stockouts"]["products_zero_inv"] = sorted(
            str(p) for p, u in inv_by_prod.items() if u <= 0)
        ctx["stockouts"]["cities_no_sales_with_inv"] = sorted(
            str(c) for c, u in inv_by_city.items()
            if u > 0 and c not in win_cities)

    # ---- growth / drivers ----------------------------------------------------
    if latest_key is not None and prev_key is not None:
        prod_short = {}
        if not sales.empty:
            for _, sr in sales.drop_duplicates("SKU_Number").iterrows():
                prod_short[str(sr["SKU_Number"])] = _qa_short_name(
                    sr.get("SKU_Name", ""))
        ctx["growth"]["campaigns"] = _qa_growth_rows(
            ads, "campaign", ["CampaignName"], "CampaignName",
            latest_key, prev_key)
        ctx["growth"]["products"] = _qa_growth_rows(
            ads, "product", ["ProductID", "ProductName"], "ProductName",
            latest_key, prev_key, short_map=prod_short, short_key="ProductID")
        ctx["growth"]["categories"] = _qa_growth_rows(
            ads, "category", ["Category"], "Category",
            latest_key, prev_key)

    # ---- data checks -----------------------------------------------------------
    if not ads.empty and "AdType" in ads.columns:
        for ad in sorted(ads["AdType"].unique()):
            for level in ("campaign", "product", "category", "keyword", "city"):
                sub = ads[(ads["AdType"] == ad) & (ads["Level"] == level)]
                t = totals_dict(sub)
                ctx["checks"]["levels"].append({
                    "ad_type": str(ad), "level": level,
                    "rows": int(len(sub)),
                    "spend": _qa_num(t["Spend"]),
                    "revenue": _qa_num(t["Revenue"]),
                    "orders": _qa_int(t["Orders"]),
                })
    if sources:
        ctx["checks"]["unrecognised"] = sorted({
            str(s[0]) for s in sources if "skipped" in str(s[2]).lower()})
    if overlap_log:
        for o in overlap_log:
            ctx["checks"]["overlap"].append({
                "ad_type": o.get("Ad Type"),
                "month": o.get("Month"),
                "rows_dropped": _qa_int(o.get("Report rows dropped")),
                "spend_dropped": _qa_num(o.get("Report spend dropped (₹)")),
                "revenue_dropped": _qa_num(o.get("Report revenue dropped (₹)")),
            })
    # Months with no data between the first and last dated month.
    all_keys = sorted(set(ad_keys) | set(sales_keys))
    if len(all_keys) >= 2:
        cur = pd.Timestamp(all_keys[0] // 100, all_keys[0] % 100, 1)
        end = pd.Timestamp(all_keys[-1] // 100, all_keys[-1] % 100, 1)
        keyset = set(all_keys)
        while cur <= end:
            k = cur.year * 100 + cur.month
            if k not in keyset:
                ctx["gaps"].append(month_label(cur.year, cur.month))
            cur += pd.offsets.MonthBegin(1)
    ctx["ad_months_without_sales"] = [
        month_label(k // 100, k % 100)
        for k in ad_keys if k not in set(sales_keys)]
    return ctx


QA_JS = r"""
// ---------- formatting ----------
function inr(n){ if(n===null||n===undefined||isNaN(n)) return '—'; return '₹' + Math.round(n).toLocaleString('en-IN'); }
function num(n){ if(n===null||n===undefined||isNaN(n)) return '—'; return Math.round(n).toLocaleString('en-IN'); }
function f2(n){ if(n===null||n===undefined||isNaN(n)) return '—'; return Number(n).toFixed(2); }
function pc(n){ if(n===null||n===undefined||isNaN(n)) return '—'; return Number(n).toFixed(2) + '%'; }
function rx(n){ if(n===null||n===undefined||isNaN(n)) return '—'; return Number(n).toFixed(2) + 'x'; }
function dp(p){ if(p===null||p===undefined||isNaN(p)) return '—'; return (p>=0?'+':'−') + Math.abs(p).toFixed(1) + '%'; }
function esc(s){ return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
function pctChg(cur, prev){ if(cur===null||prev===null||!prev) return null; return (cur-prev)/Math.abs(prev)*100; }
function valOf(r, m){
  var v = r[m];
  if(v !== null && v !== undefined) return v;
  if(m === 'aov' && r.revenue && r.orders) return r.revenue / r.orders;
  if(m === 'tacos' && r.spend && r.gmv) return r.spend / r.gmv * 100;
  if(m === 'troas' && r.spend && r.gmv) return r.gmv / r.spend;
  return null;
}
function bestBy(rows, key, dir){
  var best = null;
  rows.forEach(function(r){ var v = valOf(r, key); if(v===null||v===undefined||isNaN(v)) return;
    if(!best || (dir==='max' ? v>valOf(best,key) : v<valOf(best,key))) best = r; });
  return best;
}
function topBy(rows, key, dir, n){
  return rows.filter(function(r){ var v = valOf(r,key); return v!==null&&v!==undefined&&!isNaN(v); })
    .sort(function(a,b){ var d = valOf(b,key)-valOf(a,key); return dir==='max'?d:-d; }).slice(0, n||3);
}
function metricLabel(m){
  return {spend:'spend', revenue:'revenue', orders:'orders', roas:'ROAS', acos:'ACOS', cpc:'CPC', cpm:'CPM', ctr:'CTR', cvr:'conversion rate', halo:'halo share', atc:'add-to-carts', aov:'AOV', gmv:'GMV', units:'units', impressions:'impressions', clicks:'clicks', drr:'DRR', doh:'DOH', tacos:'TACOS', troas:'TROAS'}[m] || m;
}
function metricVal(m, v){
  if(v===null||v===undefined) return '—';
  if(m==='spend'||m==='revenue'||m==='gmv') return inr(v);
  if(m==='roas'||m==='troas') return rx(v);
  if(m==='acos'||m==='ctr'||m==='cvr'||m==='halo'||m==='tacos') return pc(v);
  if(m==='cpc'||m==='cpm'||m==='aov') return inr(v);
  if(m==='drr'||m==='doh') return f2(v);
  return num(v);
}
var METRIC_WORDS = [
  ['tacos', /\btacos\b/], ['troas', /\btroas\b/], ['roas', /\broas\b/],
  ['acos', /\bacos\b/], ['cpc', /\bcpc\b/], ['cpm', /\bcpm\b/],
  ['ctr', /\bctr\b/], ['cvr', /conversion/], ['halo', /halo/],
  ['atc', /add[- ]to[- ]cart|\batc\b/], ['aov', /\baov\b|average order/],
  ['gmv', /\bgmv\b|overall sales|overall gmv/],
  ['units', /\bunits\b/], ['revenue', /revenue|earned|earning/],
  ['orders', /\border/], ['spend', /spend|spent|cost/],
  ['impressions', /impression/], ['clicks', /\bclick/],
  ['drr', /\bdrr\b/], ['doh', /\bdoh\b|days of cover|\bcover\b/]
];
function detectMetric(q){
  for(var i=0;i<METRIC_WORDS.length;i++){ if(METRIC_WORDS[i][1].test(q)) return METRIC_WORDS[i][0]; }
  return null;
}
function dirFor(q, metric){
  if(/lowest|smallest|least|cheapest/.test(q)) return 'min';
  if(/highest|biggest|largest|most|top|maximum/.test(q)) return 'max';
  if(/worst/.test(q)) return (metric==='acos'||metric==='cpc'||metric==='cpm'||metric==='tacos') ? 'max' : 'min';
  if(/best/.test(q)) return (metric==='acos'||metric==='cpc'||metric==='cpm'||metric==='tacos') ? 'min' : 'max';
  return 'max';
}
function latestMonthRows(rows){
  if(!CTX.latest_month || !rows) return [];
  return rows.filter(function(r){ return r.month_key === CTX.latest_month.key; });
}
function scopeRows(allRows, monthRows, q){
  if(/overall|all time|all-time|all data/.test(q)) return {rows: allRows, scope: 'across all loaded data'};
  var lm = latestMonthRows(monthRows);
  if(lm.length) return {rows: lm, scope: 'in ' + CTX.latest_month.label};
  return {rows: allRows, scope: 'across all loaded data'};
}
function nameOf(r){ return r.short || r.ps || r.name || r.kw || r.city || r.region || r.p || '—'; }
function entityLine(r, metric){
  var s = '<b>' + esc(nameOf(r)) + '</b> — ' + metricLabel(metric) + ' ' + metricVal(metric, valOf(r, metric));
  if(r.spend !== null && r.spend !== undefined && metric !== 'spend') s += ', spend ' + inr(r.spend);
  if(r.revenue !== null && r.revenue !== undefined && metric !== 'revenue') s += ', revenue ' + inr(r.revenue);
  if(r.roas !== null && r.roas !== undefined && metric !== 'roas') s += ', ROAS ' + rx(r.roas);
  return s;
}
function entityBest(entity, allRows, monthRows, q){
  var metric = detectMetric(q) || 'spend';
  var dir = dirFor(q, metric);
  var sc = scopeRows(allRows, monthRows, q);
  var best = bestBy(sc.rows, metric, dir);
  var used = metric;
  if(!best && metric !== 'revenue'){ best = bestBy(sc.rows, 'revenue', dir); if(best) used = 'revenue'; }
  if(!best && metric !== 'spend'){ best = bestBy(sc.rows, 'spend', dir); if(best) used = 'spend'; }
  // No ad metric at all (e.g. cities with only sales): fall back to GMV/units,
  // and say so in the answer instead of showing a blank metric.
  if(!best && metric === 'spend'){
    best = bestBy(sc.rows, 'gmv', dir);
    if(best) used = 'gmv';
    else { best = bestBy(sc.rows, 'units', dir); if(best) used = 'units'; }
  }
  if(!best) return 'No ' + entity + ' data with a ' + metricLabel(metric) + ' value in the loaded files.';
  var top = topBy(sc.rows, used, dir, 3);
  var sup = dir === 'max' ? 'Highest' : 'Lowest';
  var out = sup + ' ' + metricLabel(used) + ' ' + entity + ' ' + sc.scope + ': ' + entityLine(best, used) + '.';
  if(top.length > 1){
    out += '<br>Top ' + top.length + ':<br>' + top.map(function(r, i){ return (i+1) + '. ' + entityLine(r, used); }).join('<br>');
  }
  return out;
}
var MON_WORDS = {1:['jan','january'],2:['feb','february'],3:['mar','march'],4:['apr','april'],5:['may'],6:['jun','june'],7:['jul','july'],8:['aug','august'],9:['sep','sept','september'],10:['oct','october'],11:['nov','november'],12:['dec','december']};
function monthsMentioned(q){
  var out = [];
  (CTX.months || []).forEach(function(m){
    var words = MON_WORDS[m.key % 100] || [];
    if(words.some(function(w){ return new RegExp('\\b' + w + '\\b').test(q); })) out.push(m);
  });
  return out;
}
function findNamed(list, key, q){
  var best = null;
  (list || []).forEach(function(item){
    var name = String(item[key] || '').toLowerCase();
    if(name && q.indexOf(name) !== -1){ if(!best || name.length > String(best[key]).length) best = item; }
  });
  return best;
}
function findProduct(q){
  // Matches the full SKU name or the short name ("Premium Tea 250g"),
  // so a spoken short name finds the product. Inventory rows only, so
  // the match always carries DRR/DOH for run-out and region answers.
  var best = null, bestLen = 0;
  (CTX.inventory_products || []).forEach(function(p){
    [p.name, p.short].forEach(function(n){
      var name = String(n || '').toLowerCase();
      if(name && q.indexOf(name) !== -1 && name.length > bestLen){ best = p; bestLen = name.length; }
    });
  });
  return best;
}
function mentionsEntity(q){
  // True when the question names a product, campaign, category, city
  // or keyword — so a bare "what is our ROAS?" is not mistaken for
  // "what is the ROAS of <named thing>".
  if(findProduct(q)) return true;
  var lists = [[CTX.campaigns, 'name'], [CTX.categories, 'name'], [CTX.cities, 'city']];
  for(var i = 0; i < lists.length; i++){
    if(findNamed(lists[i][0], lists[i][1], q)) return true;
  }
  var kws = CTX.keywords || [];
  for(var j = 0; j < kws.length; j++){
    var kw = String(kws[j].kw || '').toLowerCase();
    if(kw && q.indexOf(kw) !== -1) return true;
  }
  return false;
}
function monthWordsIn(q){
  // Month numbers mentioned by name, whether or not they are in the data.
  var out = [];
  Object.keys(MON_WORDS).forEach(function(k){
    MON_WORDS[k].forEach(function(w){
      if(new RegExp('\\b' + w + '\\b').test(q) && out.indexOf(parseInt(k, 10)) === -1) out.push(parseInt(k, 10));
    });
  });
  return out;
}
var MONTH_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
function monthCompare(a, b){
  var rows = [
    ['Spend', inr(a.spend), inr(b.spend), dp(pctChg(a.spend, b.spend))],
    ['Revenue', inr(a.revenue), inr(b.revenue), dp(pctChg(a.revenue, b.revenue))],
    ['Orders', num(a.orders), num(b.orders), dp(pctChg(a.orders, b.orders))],
    ['Ad ROAS', rx(a.roas), rx(b.roas), dp(pctChg(a.roas, b.roas))],
    ['Overall GMV', inr(a.gmv), inr(b.gmv), dp(pctChg(a.gmv, b.gmv))],
    ['TACOS', pc(a.tacos), pc(b.tacos), dp(pctChg(a.tacos, b.tacos))]
  ];
  return '<b>' + esc(a.label) + ' vs ' + esc(b.label) + '</b><br>' +
    rows.map(function(r){ return r[0] + ': ' + r[1] + ' vs ' + r[2] + ' (' + r[3] + ')'; }).join('<br>');
}
function whyMonth(m){
  var idx = CTX.months.indexOf(m);
  var prev = idx > 0 ? CTX.months[idx - 1] : null;
  if(!prev) return 'Only one month of ad data is loaded, so there is no previous month to compare with.';
  var sChg = pctChg(m.spend, prev.spend), rChg = pctChg(m.revenue, prev.revenue);
  var s = 'Versus ' + esc(prev.label) + ': spend ' + (sChg >= 0 ? 'rose ' : 'fell ') + Math.abs(sChg).toFixed(1) + '% (' + inr(prev.spend) + ' → ' + inr(m.spend) + ') and revenue ' + (rChg >= 0 ? 'rose ' : 'fell ') + Math.abs(rChg).toFixed(1) + '% (' + inr(prev.revenue) + ' → ' + inr(m.revenue) + '). ';
  s += (rChg < 0 && sChg >= 0) ? 'So the ROAS fall is a revenue fall, not a spend rise. ' : (rChg >= 0 && sChg > rChg) ? 'So the ROAS fall is spend rising faster than revenue. ' : '';
  if(CTX.latest_month && m.key === CTX.latest_month.key && CTX.growth && CTX.growth.products && CTX.growth.products.length){
    var gp = CTX.growth.products;
    var up = gp.slice(0, 2), down = gp.slice(-2).reverse();
    s += 'Biggest revenue movers by product: ' + up.map(function(g){ return esc(nameOf(g)) + ' ' + dp(g.delta_pct) + ' (' + inr(g.cur) + ')'; }).join('; ') + '. Biggest drags: ' + down.map(function(g){ return esc(nameOf(g)) + ' ' + dp(g.delta_pct) + ' (' + inr(g.cur) + ')'; }).join('; ') + '.';
  }
  return s;
}
function needsDailyAds(q){
  var gran = /\bday\b|\bdaily\b|\bweek\b|\bweekly\b|\bdate\b/.test(q);
  var adMetric = /ad spend|\broas\b|\bacos\b|\btacos\b|ad orders|\bcpc\b|\bcpm\b|\bctr\b/.test(q);
  return gran && adMetric;
}
function fallbackAnswer(){
  return 'I can answer from your uploaded files — try one of these:<br>• Overall totals: “What is our overall ROAS?”<br>• Months: “Which month had the best ROAS, and why?”<br>• Campaigns, products, categories, keywords, cities: “Which campaign spent the most this month?”<br>• Days and weeks (sales): “Which day of the week in December had the best sales?”<br>• Inventory: “Which products have less than 30 days of cover?”<br>• Regions: “Which region has the lowest DOH?”<br>• Growth: “How did this month compare with last month?”<br>Daily and weekly <i>ad</i> values need an ad file with daily dates — your ad files are monthly, so I never invent them.';
}

function answer(q0){
  var q = (q0 || '').toLowerCase().trim();
  if(!q) return fallbackAnswer();
  var ov = CTX.overall || {};
  var hasAds = CTX.has_ads, hasSales = CTX.has_sales, hasInv = CTX.has_inv;
  if(!hasAds && !hasSales && !hasInv) return 'No files are uploaded yet — upload SP/SB ads, overall sales or inventory in the sidebar first, then ask away.';

  // ---- daily / weekly AD values: never invent ----
  if(needsDailyAds(q)) return CTX.daily_ad_note;

  // ---- overall totals ----
  // Bare metric questions ("What is our TACOS?") count as overall too,
  // unless they name an entity or a month/week/day.
  if((/overall|total ad spend|total spend/.test(q) || /^(what is|what's|show|tell me|give me)\b.*\b(tacos|troas|roas|acos|cpc|cpm|ctr|spend|revenue|orders|gmv)\b/.test(q)) && !/month|week|day|product|campaign|keyword|category|city|region/.test(q) && !mentionsEntity(q)){
    if(/roas/.test(q)) return 'Overall ROAS is <b>' + rx(ov.roas) + '</b> (revenue ' + inr(ov.revenue) + ' on spend ' + inr(ov.spend) + ', ' + num(ov.orders) + ' orders).';
    if(/\bacos\b/.test(q)) return 'Overall ACOS is <b>' + pc(ov.acos) + '</b> (spend ' + inr(ov.spend) + ' on revenue ' + inr(ov.revenue) + ').';
    if(/\btacos\b/.test(q)) return 'Overall TACOS is <b>' + pc(ov.tacos) + '</b> (ad spend ' + inr(ov.spend) + ' on overall GMV ' + inr(ov.gmv) + ').';
    if(/\btroas\b/.test(q)) return 'Overall TROAS is <b>' + rx(ov.troas) + '</b> (overall GMV ' + inr(ov.gmv) + ' on ad spend ' + inr(ov.spend) + ').';
    if(/\bcpc\b/.test(q)) return 'Average CPC is <b>' + inr(ov.cpc) + '</b> (spend ' + inr(ov.spend) + ' on ' + num(ov.clicks) + ' clicks).';
    if(/\bcpm\b/.test(q)) return 'Average CPM is <b>' + inr(ov.cpm) + '</b> (spend ' + inr(ov.spend) + ' on ' + num(ov.impressions) + ' impressions).';
    if(/\bctr\b/.test(q)) return 'Average CTR is <b>' + pc(ov.ctr) + '</b> (' + num(ov.clicks) + ' clicks on ' + num(ov.impressions) + ' impressions).';
    if(/spend/.test(q)) return 'Total ad spend is <b>' + inr(ov.spend) + '</b> (revenue ' + inr(ov.revenue) + ', ROAS ' + rx(ov.roas) + ', ' + num(ov.orders) + ' orders).';
    if(/revenue/.test(q)) return 'Total ad revenue is <b>' + inr(ov.revenue) + '</b> on spend ' + inr(ov.spend) + ' (ROAS ' + rx(ov.roas) + ').';
    if(/gmv|overall sales/.test(q)) return 'Overall GMV is <b>' + inr(ov.gmv) + '</b> on ' + num(ov.units) + ' units sold.';
    if(/orders/.test(q)) return 'Total ad orders: <b>' + num(ov.orders) + '</b> (revenue ' + inr(ov.revenue) + ', ROAS ' + rx(ov.roas) + ').';
    return 'Overall: spend <b>' + inr(ov.spend) + '</b>, revenue <b>' + inr(ov.revenue) + '</b>, orders <b>' + num(ov.orders) + '</b>, ROAS <b>' + rx(ov.roas) + '</b>, ACOS <b>' + pc(ov.acos) + '</b>, TACOS <b>' + pc(ov.tacos) + '</b>, TROAS <b>' + rx(ov.troas) + '</b>, CPC <b>' + inr(ov.cpc) + '</b>, overall GMV <b>' + inr(ov.gmv) + '</b>.';
  }

  // ---- why / diagnostic ----
  if(/^why\b|what drove|what changed|dragging|demand problem or a stock problem|lost sales because of stock/.test(q)){
    if(/tacos so high for|tacos.*high.*for/.test(q) || (/tacos/.test(q) && /for /.test(q))){
      var cat = findNamed(CTX.categories, 'name', q);
      if(cat){
        var prods = (CTX.products || []).filter(function(p){ return p.category === cat.name; })
          .sort(function(a,b){ return (valOf(b,'tacos')||0) - (valOf(a,'tacos')||0); }).slice(0, 3);
        var s = '<b>' + esc(cat.name) + '</b> TACOS is <b>' + pc(cat.tacos) + '</b> — ad spend ' + inr(cat.spend) + ' on overall GMV ' + inr(cat.gmv) + '.';
        if(prods.length) s += '<br>Products driving it: ' + prods.map(function(p){ return esc(nameOf(p)) + ' TACOS ' + pc(valOf(p,'tacos')) + ' (spend ' + inr(p.spend) + ', GMV ' + inr(p.gmv) + ')'; }).join('<br>');
        return s;
      }
    }
    if(/campaign/.test(q) && /roas/.test(q)){
      var camp = findNamed(CTX.campaigns, 'name', q);
      if(camp){
        var rows = (CTX.campaigns_month || []).filter(function(r){ return r.name === camp.name; });
        var lm = CTX.latest_month, pm = CTX.prev_month;
        var cur = rows.filter(function(r){ return lm && r.month_key === lm.key; })[0];
        var prv = rows.filter(function(r){ return pm && r.month_key === pm.key; })[0];
        if(cur && prv){
          return '<b>' + esc(camp.name) + '</b> ROAS moved ' + rx(prv.roas) + ' (' + esc(pm.label) + ') → ' + rx(cur.roas) + ' (' + esc(lm.label) + '). Spend ' + inr(prv.spend) + ' → ' + inr(cur.spend) + ' (' + dp(pctChg(cur.spend, prv.spend)) + '), revenue ' + inr(prv.revenue) + ' → ' + inr(cur.revenue) + ' (' + dp(pctChg(cur.revenue, prv.revenue)) + ').';
        }
        return 'I have ' + esc(camp.name) + ' in only one month, so there is no month-on-month ROAS change to decompose. Its ROAS is ' + rx(camp.roas) + ' on spend ' + inr(camp.spend) + '.';
      }
    }
    if(/demand problem or a stock problem/.test(q)){
      var so = CTX.stockouts || {};
      return 'Both show up in the data. Stock problem: <b>' + (so.cities_zero_inv_with_sales || []).length + ' cities</b> sold units but hold zero inventory' + ((so.cities_zero_inv_with_sales || []).length ? ' — ' + (so.cities_zero_inv_with_sales || []).slice(0, 8).map(esc).join(', ') : '') + '. Demand problem: <b>' + (so.cities_no_sales_with_inv || []).length + ' cities</b> hold inventory but recorded no sales in the window. Check the Inv Overview tab for the full lists.';
    }
    if(/lost sales because of stock/.test(q)){
      var cities = (CTX.stockouts || {}).cities_zero_inv_with_sales || [];
      if(!cities.length) return 'No city in the loaded window sold units while holding zero inventory — nothing points to stock-outs losing sales.';
      return 'Cities that sold while holding zero inventory (sales at risk from stock-outs): <b>' + cities.map(esc).join(', ') + '</b>.';
    }
    if(/products.*dragging.*roas|dragging.*roas.*down/.test(q)){
      var drag = (CTX.products || []).filter(function(p){ return p.roas !== null && ov.roas !== null && p.roas < ov.roas && p.spend; })
        .sort(function(a,b){ return b.spend - a.spend; }).slice(0, 5);
      if(!drag.length) return 'No product sits below the overall ROAS of ' + rx(ov.roas) + ' — nothing is dragging it down.';
      return 'Products below the overall ROAS of ' + rx(ov.roas) + ', biggest spend first:<br>' + drag.map(function(p){ return '<b>' + esc(nameOf(p)) + '</b> — ROAS ' + rx(p.roas) + ', spend ' + inr(p.spend) + ', revenue ' + inr(p.revenue); }).join('<br>');
    }
    if(/categor.*dragging.*tacos|dragging.*tacos.*up/.test(q)){
      var dragC = (CTX.categories || []).filter(function(c){ return c.tacos !== null && ov.tacos !== null && c.tacos > ov.tacos && c.spend; })
        .sort(function(a,b){ return b.spend - a.spend; }).slice(0, 5);
      if(!dragC.length) return 'No category sits above the overall TACOS of ' + pc(ov.tacos) + '.';
      return 'Categories above the overall TACOS of ' + pc(ov.tacos) + ', biggest spend first:<br>' + dragC.map(function(c){ return '<b>' + esc(c.name) + '</b> — TACOS ' + pc(c.tacos) + ', spend ' + inr(c.spend) + ', GMV ' + inr(c.gmv); }).join('<br>');
    }
    if(/roas (fall|drop|fell|declin)/.test(q) || /revenue (drop|fell|declin)/.test(q) || /spend rose|revenue fell/.test(q)){
      var lm2 = CTX.latest_month, pm2 = CTX.prev_month;
      var curM = lm2 ? (CTX.months || []).filter(function(m){ return m.key === lm2.key; })[0] : null;
      var prvM = pm2 ? (CTX.months || []).filter(function(m){ return m.key === pm2.key; })[0] : null;
      if(curM && prvM){
        var sChg = pctChg(curM.spend, prvM.spend), rChg = pctChg(curM.revenue, prvM.revenue);
        var out = 'Between ' + esc(prvM.label) + ' and ' + esc(curM.label) + ': spend ' + (sChg >= 0 ? 'rose ' : 'fell ') + Math.abs(sChg).toFixed(1) + '% (' + inr(prvM.spend) + ' → ' + inr(curM.spend) + '), revenue ' + (rChg >= 0 ? 'rose ' : 'fell ') + Math.abs(rChg).toFixed(1) + '% (' + inr(prvM.revenue) + ' → ' + inr(curM.revenue) + '). ';
        out += (rChg < 0 && sChg >= 0) ? 'The ROAS fall is a revenue fall, not a spend rise. ' : (sChg > 0 && rChg >= 0 && sChg > rChg) ? 'Spend rose faster than revenue, which pulled ROAS down. ' : '';
        if(CTX.growth && CTX.growth.products && CTX.growth.products.length){
          var gp2 = CTX.growth.products;
          out += 'Biggest revenue drags by product: ' + gp2.slice(-3).reverse().map(function(g){ return esc(nameOf(g)) + ' ' + dp(g.delta_pct); }).join(', ') + '.';
        }
        return out;
      }
      return 'I need two dated months to decompose a ROAS or revenue fall — only one month is loaded.';
    }
    if(/what changed/.test(q)){
      var mm = monthsMentioned(q);
      if(mm.length >= 2) return monthCompare(mm[0], mm[1]) + '<br>' + whyMonth(mm[0]);
      var lmc = CTX.latest_month, pmc = CTX.prev_month;
      var cm = lmc ? (CTX.months || []).filter(function(m){ return m.key === lmc.key; })[0] : null;
      var pr = pmc ? (CTX.months || []).filter(function(m){ return m.key === pmc.key; })[0] : null;
      if(cm && pr) return monthCompare(cm, pr) + '<br>' + whyMonth(cm);
      return 'I need two dated months to say what changed — only one month is loaded.';
    }
    return fallbackAnswer();
  }

  // ---- month comparison (two named months, or this vs last) ----
  var named = monthsMentioned(q);
  var mw = monthWordsIn(q);
  if(mw.length >= 2 && /compare|versus|\bvs\b|difference|change/.test(q)){
    if(named.length < 2){
      var loaded = named.length ? named.map(function(m){ return m.label; }).join(', ') : 'no dated month';
      var missing = mw.filter(function(n){ return !named.some(function(m){ return m.key % 100 === n; }); })
        .map(function(n){ return MONTH_SHORT[n - 1]; }).join(', ');
      return 'Only ' + esc(loaded) + ' is loaded — ' + esc(missing) + ' has no data, so I cannot compare them. Upload the missing month’s files to compare.';
    }
    return monthCompare(named[0], named[1]);
  }
  if(/how did this month compare|compare.*last month|versus last month|vs last month|this month.*last month/.test(q)){
    var lm3 = CTX.latest_month, pm3 = CTX.prev_month;
    var cm3 = lm3 ? (CTX.months || []).filter(function(m){ return m.key === lm3.key; })[0] : null;
    var pr3 = pm3 ? (CTX.months || []).filter(function(m){ return m.key === pm3.key; })[0] : null;
    if(cm3 && pr3) return monthCompare(cm3, pr3) + '<br>' + whyMonth(cm3);
    return 'I need two dated months for a comparison — only one month is loaded.';
  }
  if(/did spend go up or down|did revenue go up or down|did roas improve or decline/.test(q)){
    var lm4 = CTX.latest_month, pm4 = CTX.prev_month;
    var cm4 = lm4 ? (CTX.months || []).filter(function(m){ return m.key === lm4.key; })[0] : null;
    var pr4 = pm4 ? (CTX.months || []).filter(function(m){ return m.key === pm4.key; })[0] : null;
    if(cm4 && pr4){
      if(/spend/.test(q)) return 'Spend ' + (cm4.spend >= pr4.spend ? 'went up ' : 'went down ') + dp(pctChg(cm4.spend, pr4.spend)) + ' versus last month (' + inr(pr4.spend) + ' → ' + inr(cm4.spend) + ').';
      if(/revenue/.test(q)) return 'Revenue ' + (cm4.revenue >= pr4.revenue ? 'went up ' : 'went down ') + dp(pctChg(cm4.revenue, pr4.revenue)) + ' versus last month (' + inr(pr4.revenue) + ' → ' + inr(cm4.revenue) + ').';
      return 'ROAS ' + (cm4.roas >= pr4.roas ? 'improved ' : 'declined ') + dp(pctChg(cm4.roas, pr4.roas)) + ' versus last month (' + rx(pr4.roas) + ' → ' + rx(cm4.roas) + '). ' + whyMonth(cm4);
    }
    return 'I need two dated months to answer that — only one month is loaded.';
  }

  // ---- one named month's totals ("How many orders did we get in December?") ----
  var named1 = monthsMentioned(q);
  if(named1.length === 1 && /orders|spend|revenue|gmv|roas|tacos|troas|sales/.test(q) && !/compare|versus|\bvs\b|difference|change|best|worst|highest|lowest/.test(q)){
    var mm = named1[0];
    return '<b>' + esc(mm.label) + '</b>: spend ' + inr(mm.spend) + ', revenue ' + inr(mm.revenue) + ', orders ' + num(mm.orders) + ', ROAS ' + rx(mm.roas) + ', overall GMV ' + inr(mm.gmv) + ', TACOS ' + pc(mm.tacos) + '.';
  }

  // ---- months: best / worst / MoM / trends ----
  if(/month/.test(q)){
    var months = CTX.months || [];
    if(!months.length) return CTX.months_note || 'No dated ad data — assign a month to the dateless files in the sidebar to compare months.';
    if(/biggest.*revenue (drop|fall|decline)|biggest.*drop/.test(q)){
      var drops = months.slice(1).map(function(m){ return {m: m, chg: pctChg(m.revenue, months[months.indexOf(m) - 1].revenue)}; })
        .filter(function(x){ return x.chg !== null; }).sort(function(a,b){ return a.chg - b.chg; });
      if(!drops.length) return 'Only one month is loaded — there is no month-on-month change to rank.';
      var worst = drops[0];
      return 'Biggest month-on-month revenue drop: <b>' + esc(worst.m.label) + '</b>, revenue ' + dp(worst.chg) + ' versus the previous month. ' + whyMonth(worst.m);
    }
    if(/biggest.*revenue (growth|rise|increase)/.test(q)){
      var grows = months.slice(1).map(function(m){ return {m: m, chg: pctChg(m.revenue, months[months.indexOf(m) - 1].revenue)}; })
        .filter(function(x){ return x.chg !== null; }).sort(function(a,b){ return b.chg - a.chg; });
      if(!grows.length) return 'Only one month is loaded — there is no month-on-month change to rank.';
      var best = grows[0];
      return 'Biggest month-on-month revenue growth: <b>' + esc(best.m.label) + '</b>, revenue ' + dp(best.chg) + ' versus the previous month. ' + whyMonth(best.m);
    }
    if(/is roas improving|is roas.*declining|roas.*over time/.test(q)){
      var first = months[0], last = months[months.length - 1];
      var trend = last.roas >= first.roas ? 'improving' : 'declining';
      return 'ROAS is ' + trend + ' over time: ' + rx(first.roas) + ' in ' + esc(first.label) + ' → ' + rx(last.roas) + ' in ' + esc(last.label) + ' (' + dp(pctChg(last.roas, first.roas)) + '). ' + months.map(function(m){ return esc(m.label) + ' ' + rx(m.roas); }).join(', ') + '.';
    }
    if(/is tacos rising|is tacos.*falling|tacos.*over time/.test(q)){
      var f2m = months[0], l2m = months[months.length - 1];
      var trend2 = (l2m.tacos || 0) >= (f2m.tacos || 0) ? 'rising' : 'falling';
      return 'TACOS is ' + trend2 + ' over time: ' + pc(f2m.tacos) + ' in ' + esc(f2m.label) + ' → ' + pc(l2m.tacos) + ' in ' + esc(l2m.label) + '.';
    }
    if(/how did (spend|revenue|roas) change/.test(q)){
      var met = /spend/.test(q) ? 'spend' : (/revenue/.test(q) ? 'revenue' : 'roas');
      var key = met === 'spend' ? 'spend_mom' : (met === 'revenue' ? 'revenue_mom' : 'roas_mom');
      var lines = months.slice(1).map(function(m){ return esc(m.label) + ': ' + metricVal(met, m[met]) + ' (' + dp(m[key]) + ' vs previous month)'; });
      if(!lines.length) return 'Only one month is loaded — there is no month-on-month change yet.';
      return 'Month-on-month ' + metricLabel(met) + ':<br>' + lines.join('<br>');
    }
    var mMetric = detectMetric(q) || 'roas';
    var mDir = dirFor(q, mMetric);
    var mBest = bestBy(months, mMetric, mDir);
    if(!mBest) return 'No month in the loaded data has a ' + metricLabel(mMetric) + ' value.';
    var sup = mDir === 'max' ? 'Highest' : 'Lowest';
    var out = sup + ' ' + metricLabel(mMetric) + ' month: <b>' + esc(mBest.label) + '</b> — ' + metricLabel(mMetric) + ' ' + metricVal(mMetric, valOf(mBest, mMetric)) + ', spend ' + inr(mBest.spend) + ', revenue ' + inr(mBest.revenue) + ', orders ' + num(mBest.orders) + '.';
    if(/why/.test(q)) out += '<br>' + whyMonth(mBest);
    return out;
  }

  // ---- weeks (sales) ----
  if(/week/.test(q) && !/day of the week|weekday|weekend/.test(q) && /sales|gmv|units|aov|performance|growth|did well|did best|best|worst|top/.test(q)){
    var weeks = CTX.weeks || [];
    if(!weeks.length) return 'No daily sales data is loaded, so I cannot split sales into weeks. Upload an overall sales file with a Date column.';
    var wm = q.match(/week\s*(\d)/g);
    if(wm && wm.length >= 2 && /compare/.test(q)){
      var n1 = parseInt(wm[0].replace(/\D/g, ''), 10), n2 = parseInt(wm[1].replace(/\D/g, ''), 10);
      var lmW = CTX.latest_month ? CTX.latest_month.label : '';
      var w1 = weeks.filter(function(w){ return w.month === lmW && w.label.indexOf('Week ' + n1 + ' ') !== -1; })[0];
      var w2 = weeks.filter(function(w){ return w.month === lmW && w.label.indexOf('Week ' + n2 + ' ') !== -1; })[0];
      if(w1 && w2) return '<b>' + esc(w1.label) + '</b>: ' + num(w1.units) + ' units, GMV ' + inr(w1.gmv) + ', AOV ' + inr(w1.aov) + '.<br><b>' + esc(w2.label) + '</b>: ' + num(w2.units) + ' units, GMV ' + inr(w2.gmv) + ', AOV ' + inr(w2.aov) + '.<br>Units ' + dp(pctChg(w2.units, w1.units)) + ', GMV ' + dp(pctChg(w2.gmv, w1.gmv)) + ' from week ' + n1 + ' to week ' + n2 + '.';
    }
    var wMetric = /gmv/.test(q) ? 'gmv' : (/aov/.test(q) ? 'aov' : 'units');
    var wDir = /lowest|worst/.test(q) ? 'min' : 'max';
    var wBest = bestBy(weeks, wMetric, wDir);
    if(!wBest) return 'No weekly sales data in the loaded files.';
    var wSup = wDir === 'max' ? 'Highest' : 'Lowest';
    var wOut = wSup + ' ' + metricLabel(wMetric) + ' week: <b>' + esc(wBest.label) + '</b> — ' + num(wBest.units) + ' units, GMV ' + inr(wBest.gmv) + ', AOV ' + inr(wBest.aov) + '.';
    if(/why/.test(q)){
      var wi = weeks.indexOf(wBest);
      if(wi > 0){ var pw = weeks[wi - 1]; wOut += '<br>Versus the previous week (' + esc(pw.label) + '): units ' + dp(pctChg(wBest.units, pw.units)) + ', GMV ' + dp(pctChg(wBest.gmv, pw.gmv)) + '.'; }
    }
    return wOut;
  }

  // ---- days / weekday (sales) ----
  if(/day of the week|weekday|monday|tuesday|wednesday|thursday|friday|saturday|sunday/.test(q) || /weekend/.test(q)){
    if(/weekend/.test(q)){
      var we = (CTX.weekend_vs_weekday || {}).weekend || {};
      var wk = (CTX.weekend_vs_weekday || {}).weekday || {};
      if(!we.days && !wk.days) return 'No daily sales data is loaded, so I cannot split weekends from weekdays.';
      var more = (we.gmv || 0) > (wk.gmv || 0) ? 'Weekends sell more in total' : 'Weekdays sell more in total';
      return more + ' — weekends: GMV ' + inr(we.gmv) + ' over ' + num(we.days) + ' days (' + num(we.units) + ' units, AOV ' + inr(we.aov) + '); weekdays: GMV ' + inr(wk.gmv) + ' over ' + num(wk.days) + ' days (' + num(wk.units) + ' units, AOV ' + inr(wk.aov) + '). Per day, weekends average GMV ' + inr(we.days ? we.gmv / we.days : null) + ' vs weekdays ' + inr(wk.days ? wk.gmv / wk.days : null) + '.';
    }
    var wds = CTX.weekdays || [];
    if(!wds.length) return 'No daily sales data is loaded, so I cannot split sales by day of the week.';
    var wdMetric = /aov/.test(q) ? 'aov' : (/gmv/.test(q) ? 'gmv' : 'units');
    var wdDir = /worst|lowest/.test(q) ? 'min' : 'max';
    var wdBest = bestBy(wds, wdMetric, wdDir);
    var wdSup = wdDir === 'max' ? 'Best' : 'Worst';
    return wdSup + ' day of the week by ' + metricLabel(wdMetric) + ': <b>' + esc(wdBest.wd) + '</b> — ' + num(wdBest.units) + ' units, GMV ' + inr(wdBest.gmv) + ', AOV ' + inr(wdBest.aov) + ' over ' + num(wdBest.days) + ' day(s). ' + wds.map(function(w){ return w.wd + ' ' + inr(w.gmv); }).join(', ') + '.';
  }
  if(/average daily/.test(q)){
    var ad = CTX.avg_daily || {};
    if(!ad.days) return 'No daily sales data is loaded, so I cannot average daily sales.';
    if(/gmv/.test(q)) return 'Average daily GMV is <b>' + inr(ad.gmv) + '</b> over ' + num(ad.days) + ' full days (' + esc(ad.label || '') + ').';
    return 'Average daily sales are <b>' + num(ad.units) + ' units</b> and GMV <b>' + inr(ad.gmv) + '</b> over ' + num(ad.days) + ' full days (' + esc(ad.label || '') + ').';
  }
  if(/\bdate\b|\bbest day\b|\bworst day\b|day-over-day/.test(q)){
    // Full days only — a partial trailing day must never be the "biggest drop".
    var daily = (CTX.daily || []).filter(function(d){ return d.full !== false; });
    if(!daily.length) daily = CTX.daily || [];
    if(!daily.length) return 'No daily sales data is loaded. Upload an overall sales file with a Date column.';
    if(/day-over-day|biggest.*growth|biggest.*drop/.test(q)){
      var chgs = [];
      for(var i = 1; i < daily.length; i++){
        var c = pctChg(daily[i].units, daily[i - 1].units);
        if(c !== null) chgs.push({date: daily[i].date, chg: c, units: daily[i].units, prev: daily[i - 1].units});
      }
      if(!chgs.length) return 'Only one day of sales is loaded — there is no day-over-day change to rank.';
      var bg = chgs.slice().sort(function(a,b){ return b.chg - a.chg; })[0];
      var bd = chgs.slice().sort(function(a,b){ return a.chg - b.chg; })[0];
      return 'Biggest day-over-day growth: <b>' + esc(bg.date) + '</b> ' + dp(bg.chg) + ' (' + num(bg.prev) + ' → ' + num(bg.units) + ' units). Biggest drop: <b>' + esc(bd.date) + '</b> ' + dp(bd.chg) + ' (' + num(bd.prev) + ' → ' + num(bd.units) + ' units).';
    }
    var dMetric = /gmv/.test(q) ? 'gmv' : (/aov/.test(q) ? 'aov' : 'units');
    var dDir = /lowest|worst/.test(q) ? 'min' : 'max';
    var dBest = bestBy(daily, dMetric, dDir);
    var dSup = dDir === 'max' ? 'Best' : 'Worst';
    var dOut = dSup + ' day by ' + metricLabel(dMetric) + ': <b>' + esc(dBest.date) + ' (' + esc(dBest.wd) + ')</b> — ' + num(dBest.units) + ' units, GMV ' + inr(dBest.gmv) + ', AOV ' + inr(dBest.aov) + '.';
    if(/best day/.test(q) && dDir === 'max'){
      var di = daily.indexOf(dBest);
      if(di > 0) dOut += ' The previous day sold ' + num(daily[di - 1].units) + ' units, so it was up ' + dp(pctChg(dBest.units, daily[di - 1].units)) + ' day over day.';
    }
    return dOut;
  }

  // ---- EXACT vs PHRASE ----
  if(/exact|phrase/.test(q)){
    var mt = CTX.match_types || {};
    var ex = mt.EXACT, ph = mt.PHRASE;
    if(/which exact keyword|which phrase keyword/.test(q)){
      var want = /exact/.test(q) ? 'EXACT' : 'PHRASE';
      var pool = (CTX.keywords || []).filter(function(k){ return k.match === want; });
      if(!pool.length) return 'No ' + want + ' keywords in the loaded files.';
      var kb = bestBy(pool, 'roas', 'max') || bestBy(pool, 'revenue', 'max');
      return 'Best ' + want + ' keyword: <b>' + esc(kb.kw) + '</b> — ROAS ' + rx(kb.roas) + ', spend ' + inr(kb.spend) + ', revenue ' + inr(kb.revenue) + ', orders ' + num(kb.orders) + '.';
    }
    if(ex && ph){
      var better = (ex.roas || 0) >= (ph.roas || 0) ? 'EXACT' : 'PHRASE';
      return '<b>' + better + ' performs better.</b> EXACT: ROAS ' + rx(ex.roas) + ', spend ' + inr(ex.spend) + ', revenue ' + inr(ex.revenue) + ', orders ' + num(ex.orders) + ', CPC ' + inr(ex.cpc) + '. PHRASE: ROAS ' + rx(ph.roas) + ', spend ' + inr(ph.spend) + ', revenue ' + inr(ph.revenue) + ', orders ' + num(ph.orders) + ', CPC ' + inr(ph.cpc) + '.';
    }
    return 'Only one match type is present in the loaded keyword files, so there is nothing to compare.';
  }

  // ---- zero-sale / wasting spend ----
  if(/zero|wast/.test(q)){
    var zs = CTX.zero_sale || {};
    if(/keyword/.test(q)){
      var zk = zs.keywords || {};
      var out = 'Zero-order keywords wasted <b>' + inr(zk.spend) + '</b> across ' + num(zk.rows) + ' keyword rows.';
      if(zk.top && zk.top.length) out += '<br>Biggest wasters: ' + zk.top.map(function(t){ return '<b>' + esc(t.name) + '</b> (' + esc(t.match || '') + ') ' + inr(t.spend); }).join('<br>');
      out += '<br>Note: the keyword file is a subset — it never covers all ad spend.';
      return out;
    }
    if(/product/.test(q)){
      var zp = zs.products || {};
      var outp = 'Zero-order products wasted <b>' + inr(zp.spend) + '</b> across ' + num(zp.rows) + ' product rows.';
      if(zp.top && zp.top.length) outp += '<br>Biggest wasters: ' + zp.top.map(function(t){ return '<b>' + esc(t.short || t.name) + '</b> ' + inr(t.spend); }).join('<br>');
      return outp;
    }
    if(/campaign/.test(q)){
      var zc = zs.campaigns || {};
      var outc = 'Zero-order campaigns wasted <b>' + inr(zc.spend) + '</b> across ' + num(zc.rows) + ' campaign rows.';
      if(zc.top && zc.top.length) outc += '<br>Biggest wasters: ' + zc.top.map(function(t){ return '<b>' + esc(t.name) + '</b> ' + inr(t.spend); }).join('<br>');
      return outc;
    }
    var zk2 = (zs.keywords || {}).spend || 0, zp2 = (zs.products || {}).spend || 0;
    return 'Wasted spend on zero-order rows: keywords <b>' + inr(zk2) + '</b>, products <b>' + inr(zp2) + '</b>. The biggest wasters are the zero-order keywords — ask “Which keywords spent money but got zero orders?” for the list.';
  }
  if(/below the target roas|below target/.test(q)){
    var low = (CTX.campaigns || []).filter(function(c){ return c.spend; }).sort(function(a,b){ return (a.roas || 0) - (b.roas || 0); }).slice(0, 5);
    if(!low.length) return 'No campaign data is loaded.';
    return 'The app has no target ROAS set, so here are the lowest-ROAS campaigns by spend:<br>' + low.map(function(c){ return '<b>' + esc(c.name) + '</b> — ROAS ' + rx(c.roas) + ', spend ' + inr(c.spend) + ', revenue ' + inr(c.revenue); }).join('<br>');
  }

  // ---- growth: grew / declined vs last month ----
  if(/grew|declined|growth|versus last month|vs last month|last 30 days|7-day|7 day/.test(q)){
    if(/last 30 days/.test(q)){
      var l30 = CTX.last30 || {}, p30 = CTX.prev30 || {};
      if(!l30.units && !l30.gmv) return 'No daily sales data is loaded, so I cannot compare 30-day windows.';
      var s = 'Last 30 days (' + esc(l30.label || '') + '): <b>' + num(l30.units) + ' units</b>, GMV <b>' + inr(l30.gmv) + '</b>.';
      if(p30.units || p30.gmv) s += '<br>Previous 30 days (' + esc(p30.label || '') + '): ' + num(p30.units) + ' units, GMV ' + inr(p30.gmv) + '. Units ' + dp(pctChg(l30.units, p30.units)) + ', GMV ' + dp(pctChg(l30.gmv, p30.gmv)) + '.';
      s += '<br>Ad side: ad data is monthly, so the ad totals for these windows are full-month totals, never daily values.';
      return s;
    }
    if(/7-day|7 day/.test(q)){
      var s7 = CTX.seven_vs_seven;
      if(!s7) return CTX.seven_note || 'Not enough days for a 7-day vs previous-7-day comparison (needs 14 full days).';
      return '7 days vs previous 7 days (' + esc(s7.label) + '): units ' + num(s7.last7_units) + ' vs ' + num(s7.prev7_units) + ' (' + dp(pctChg(s7.last7_units, s7.prev7_units)) + '), GMV ' + inr(s7.last7_gmv) + ' vs ' + inr(s7.prev7_gmv) + ' (' + dp(pctChg(s7.last7_gmv, s7.prev7_gmv)) + ').';
    }
    var gEnt = /campaign/.test(q) ? 'campaigns' : (/categor/.test(q) ? 'categories' : 'products');
    var gRows = (CTX.growth || {})[gEnt] || [];
    if(!gRows.length) return 'No ' + gEnt.slice(0, -1) + ' has rows in both the latest and previous month, so there is no growth to rank. Upload dated files for two months.';
    if(/declined|decline/.test(q)){
      var worst = gRows[gRows.length - 1];
      return 'Biggest decliner by revenue vs last month: <b>' + esc(nameOf(worst)) + '</b> — revenue ' + inr(worst.prev) + ' → ' + inr(worst.cur) + ' (' + dp(worst.delta_pct) + ').';
    }
    var best = gRows[0];
    return 'Biggest grower by revenue vs last month: <b>' + esc(nameOf(best)) + '</b> — revenue ' + inr(best.prev) + ' → ' + inr(best.cur) + ' (' + dp(best.delta_pct) + ').';
  }

  // ---- inventory ----
  // "region" questions go to the region section below, not here.
  if(/drr|doh|cover|out of stock|overstock|run out|restock|excess|fastest|slowest|inventory/.test(q) && !/region/.test(q)){
    var invp = CTX.inventory_products || [];
    if(!invp.length) return 'No inventory data is loaded. Upload an inventory file and an overall sales file (DRR is estimated from units sold).';
    if(/when will (.+) run out in (.+)/.test(q) || (/run out/.test(q) && / in /.test(q))){
      var prod = findProduct(q);
      var reg = findNamed(CTX.regions, 'region', q);
      if(prod && reg){
        var pair = (CTX.inv_pc || []).filter(function(x){ return x.p === prod.name && x.r === reg.region; })[0];
        if(!pair) return 'No inventory rows for ' + esc(prod.short || prod.name) + ' in ' + esc(reg.region) + '.';
        if(pair.i <= 0) return '<b>' + esc(prod.short || prod.name) + '</b> in <b>' + esc(reg.region) + '</b> is already out of stock (0 units on hand).';
        if(!pair.h) return '<b>' + esc(prod.short || prod.name) + '</b> in <b>' + esc(reg.region) + '</b> has ' + num(pair.i) + ' units but no sales in the window, so there is no run rate to project from.';
        var d = CTX.as_of ? new Date(CTX.as_of + 'T00:00:00') : new Date();
        d.setDate(d.getDate() + Math.round(pair.h));
        return '<b>' + esc(prod.short || prod.name) + '</b> in <b>' + esc(reg.region) + '</b> has ' + num(pair.i) + ' units at DRR ' + f2(pair.d) + '/day — about <b>' + f2(pair.h) + ' days of cover</b>, so it runs out around <b>' + d.toLocaleDateString('en-IN', {day: 'numeric', month: 'short', year: 'numeric'}) + '</b> at the current run rate (as of ' + esc(CTX.as_of || '') + ').';
      }
    }
    if(/which product will run out first|run out first/.test(q)){
      var oos = invp.filter(function(p){ return p.remark === 'Out of stock'; });
      if(oos.length) return 'Already out of stock: <b>' + oos.map(function(p){ return esc(p.short || p.name); }).join(', ') + '</b>.';
      var first = bestBy(invp, 'doh', 'min');
      return 'First to run out: <b>' + esc(first.short || first.name) + '</b> — ' + f2(first.doh) + ' days of cover (' + num(first.inv_units) + ' units at DRR ' + f2(first.drr) + '/day).';
    }
    if(/less than 30 days|under 30 days|< 30/.test(q) || /less than 15 days/.test(q) || /less than 7 days/.test(q)){
      var lim = /15 days/.test(q) ? 15 : (/7 days/.test(q) ? 7 : 30);
      var under = invp.filter(function(p){ return p.doh !== null && p.doh < lim; }).sort(function(a,b){ return (a.doh || 0) - (b.doh || 0); });
      if(!under.length) return 'No product has less than ' + lim + ' days of cover.';
      return 'Products with less than ' + lim + ' days of cover:<br>' + under.map(function(p){ return '<b>' + esc(p.short || p.name) + '</b> — ' + f2(p.doh) + ' days (' + num(p.inv_units) + ' units, DRR ' + f2(p.drr) + '/day)'; }).join('<br>');
    }
    if(/out of stock/.test(q)){
      var oos2 = invp.filter(function(p){ return p.remark === 'Out of stock'; });
      if(oos2.length) return 'Out of stock: <b>' + oos2.map(function(p){ return esc(p.short || p.name); }).join(', ') + '</b>.';
      var risk = invp.filter(function(p){ return p.doh !== null && p.doh < 30; }).sort(function(a,b){ return (a.doh || 0) - (b.doh || 0); });
      if(risk.length) return 'No product is fully out of stock, but these are at risk (under 30 days of cover):<br>' + risk.map(function(p){ return '<b>' + esc(p.short || p.name) + '</b> — ' + f2(p.doh) + ' days (' + num(p.inv_units) + ' units)'; }).join('<br>');
      return 'No product is out of stock in the loaded inventory.';
    }
    if(/overstock/.test(q)){
      var over = invp.filter(function(p){ return p.remark === 'Overstocked (>90 days)'; }).sort(function(a,b){ return b.inv_units - a.inv_units; });
      if(!over.length) return 'No product is overstocked (more than 90 days of cover).';
      return 'Overstocked (more than 90 days of cover):<br>' + over.map(function(p){ return '<b>' + esc(p.short || p.name) + '</b> — ' + f2(p.doh) + ' days, ' + num(p.inv_units) + ' units'; }).join('<br>');
    }
    if(/urgent restock|need.*restock/.test(q)){
      var urg = invp.filter(function(p){ return p.remark === 'Out of stock' || p.remark === 'Low (<15 days)'; })
        .sort(function(a,b){ return (a.doh === null ? -1 : a.doh) - (b.doh === null ? -1 : b.doh); });
      if(!urg.length) return 'Nothing needs urgent restocking — every product has 15 or more days of cover.';
      return 'Urgent restocking needed:<br>' + urg.map(function(p){ return '<b>' + esc(p.short || p.name) + '</b> — ' + (p.remark === 'Out of stock' ? 'out of stock' : f2(p.doh) + ' days of cover') + ' (' + num(p.inv_units) + ' units)'; }).join('<br>');
    }
    if(/excess|should be moved|move.*stock/.test(q) && !/region/.test(q)){
      var exc = invp.filter(function(p){ return p.remark === 'Overstocked (>90 days)'; }).sort(function(a,b){ return b.inv_units - a.inv_units; });
      if(!exc.length) return 'No product has excess stock above 90 days of cover.';
      return 'Excess stock to move (over 90 days of cover):<br>' + exc.map(function(p){ return '<b>' + esc(p.short || p.name) + '</b> — ' + num(p.inv_units) + ' units, ' + f2(p.doh) + ' days'; }).join('<br>');
    }
    if(/overall.*cover|how many days of cover/.test(q)){
      return 'Overall cover is <b>' + f2(CTX.overall_cover_days) + ' days</b> across all products in the loaded window.';
    }
    if(/most inventory|highest inventory/.test(q)){
      var mi = bestBy(invp, 'inv_units', 'max');
      return 'Most inventory units: <b>' + esc(mi.short || mi.name) + '</b> — ' + num(mi.inv_units) + ' units (' + f2(mi.doh) + ' days of cover).';
    }
    if(/least inventory/.test(q)){
      var li = bestBy(invp, 'inv_units', 'min');
      return 'Least inventory units: <b>' + esc(li.short || li.name) + '</b> — ' + num(li.inv_units) + ' units (' + f2(li.doh) + ' days of cover).';
    }
    if(/fastest|selling the fastest/.test(q)){
      var fs = bestBy(invp, 'drr', 'max');
      return 'Fastest selling: <b>' + esc(fs.short || fs.name) + '</b> — DRR ' + f2(fs.drr) + ' units/day (' + num(fs.units_sold) + ' units in the window).';
    }
    if(/slowest|selling the slowest/.test(q)){
      var sl = invp.filter(function(p){ return p.drr > 0; });
      var slb = bestBy(sl, 'drr', 'min');
      return 'Slowest selling (with sales): <b>' + esc(slb.short || slb.name) + '</b> — DRR ' + f2(slb.drr) + ' units/day.';
    }
    if(/no sales in the window/.test(q)){
      var ns = invp.filter(function(p){ return p.remark === 'No sales in window'; });
      if(!ns.length) return 'Every product in inventory sold in the window.';
      return 'Products with no sales in the window: <b>' + ns.map(function(p){ return esc(p.short || p.name); }).join(', ') + '</b>.';
    }
    if(/highest inventory in a single city|single city/.test(q)){
      var top = (CTX.inventory_top_city || [])[0];
      if(!top) return 'No inventory data is loaded.';
      var all = (CTX.inventory_top_city || []).slice(0, 3);
      return 'Highest inventory in a single city:<br>' + all.map(function(t){ return '<b>' + esc(t.short || t.product) + '</b> in ' + esc(t.city) + ' — ' + num(t.units) + ' units'; }).join('<br>');
    }
    // A named product's own DRR/DOH beats the "highest DRR" ranking.
    var namedProd = findProduct(q);
    if(namedProd && /drr|doh|cover/.test(q) && !/run out|less than|under |out of stock|overstock|restock|most|least|fastest|slowest/.test(q)){
      return '<b>' + esc(namedProd.short || namedProd.name) + '</b> — DRR <b>' + f2(namedProd.drr) + '</b> units/day, DOH <b>' + f2(namedProd.doh) + '</b> days (' + num(namedProd.inv_units) + ' units in stock, ' + num(namedProd.units_sold) + ' units sold in the window).';
    }
    var iMetric = detectMetric(q);
    if(iMetric === 'drr' || iMetric === 'doh'){
      var dir = dirFor(q, iMetric);
      var b = bestBy(invp, iMetric, dir);
      if(!b) return 'No product has a ' + metricLabel(iMetric) + ' value in the loaded data.';
      var sup = (iMetric === 'drr' ? (dir === 'max' ? 'Highest' : 'Lowest') : (dir === 'max' ? 'Most' : 'Least'));
      return sup + ' ' + metricLabel(iMetric) + ': <b>' + esc(b.short || b.name) + '</b> — ' + metricLabel(iMetric) + ' ' + f2(valOf(b, iMetric)) + ' (' + num(b.inv_units) + ' units, DRR ' + f2(b.drr) + '/day, DOH ' + f2(b.doh) + ' days).';
    }
    return fallbackAnswer();
  }

  // ---- regions ----
  if(/region/.test(q)){
    var regs = (CTX.regions_30d && CTX.regions_30d.length ? CTX.regions_30d : CTX.regions) || [];
    if(!regs.length) return 'No region data is loaded. Upload inventory and overall sales files.';
    if(/summary/.test(q)){
      var totU = regs.reduce(function(a,r){ return a + (r.units_sold || 0); }, 0);
      var totI = regs.reduce(function(a,r){ return a + (r.inv_units || 0); }, 0);
      var topR = topBy(regs, 'units_sold', 'max', 5);
      var lowD = bestBy(regs, 'doh', 'min');
      var under = regs.filter(function(r){ return r.remark === 'Low (<15 days)' || r.remark === 'Out of stock'; }).length;
      var over = regs.filter(function(r){ return r.remark === 'Overstocked (>90 days)'; }).length;
      return 'Region-wise summary (last 30 days of sales, inventory snapshot): <b>' + num(totU) + ' units sold</b>, <b>' + num(totI) + ' units in stock</b> across ' + num(regs.length) + ' regions. Top regions by units sold:<br>' + topR.map(function(r){ return '<b>' + esc(r.region) + '</b> — ' + num(r.units_sold) + ' units, ' + num(r.inv_units) + ' in stock, DRR ' + f2(r.drr) + ', DOH ' + f2(r.doh) + ' (' + esc(r.remark) + ')'; }).join('<br>') + '<br>Lowest DOH: <b>' + esc(lowD.region) + '</b> (' + f2(lowD.doh) + ' days). ' + under + ' region(s) under 15 days of cover, ' + over + ' overstocked.';
    }
    if(/lowest doh|lowest.*cover/.test(q)){
      var ld = bestBy(regs, 'doh', 'min');
      return 'Lowest DOH region: <b>' + esc(ld.region) + '</b> — ' + f2(ld.doh) + ' days (' + num(ld.inv_units) + ' units, DRR ' + f2(ld.drr) + '/day, ' + num(ld.units_sold) + ' units sold).';
    }
    if(/most inventory/.test(q)){
      var mi2 = bestBy(regs, 'inv_units', 'max');
      return 'Most inventory: <b>' + esc(mi2.region) + '</b> — ' + num(mi2.inv_units) + ' units (' + f2(mi2.doh) + ' days of cover).';
    }
    if(/highest drr/.test(q)){
      var hd = bestBy(regs, 'drr', 'max');
      return 'Highest DRR region: <b>' + esc(hd.region) + '</b> — DRR ' + f2(hd.drr) + ' units/day (' + num(hd.units_sold) + ' units sold, ' + num(hd.inv_units) + ' in stock).';
    }
    if(/overstocked/.test(q)){
      var ov2 = regs.filter(function(r){ return r.remark === 'Overstocked (>90 days)'; }).sort(function(a,b){ return b.inv_units - a.inv_units; }).slice(0, 8);
      if(!ov2.length) return 'No region is overstocked (more than 90 days of cover).';
      return 'Overstocked regions:<br>' + ov2.map(function(r){ return '<b>' + esc(r.region) + '</b> — ' + num(r.inv_units) + ' units, ' + f2(r.doh) + ' days'; }).join('<br>');
    }
    if(/understocked|under stocked/.test(q)){
      var un = regs.filter(function(r){ return r.remark === 'Low (<15 days)' || r.remark === 'Out of stock'; }).sort(function(a,b){ return (a.doh === null ? -1 : a.doh) - (b.doh === null ? -1 : b.doh); }).slice(0, 8);
      if(!un.length) return 'No region is understocked — every region has 15 or more days of cover.';
      return 'Understocked regions:<br>' + un.map(function(r){ return '<b>' + esc(r.region) + '</b> — ' + (r.remark === 'Out of stock' ? 'out of stock' : f2(r.doh) + ' days') + ' (' + num(r.inv_units) + ' units)'; }).join('<br>');
    }
    if(/stock-out risk|highest risk|at risk/.test(q)){
      var pcRows = CTX.inv_pc || [];
      var oosP = pcRows.filter(function(x){ return x.i <= 0 && x.s > 0; }).sort(function(a,b){ return b.s - a.s; });
      if(oosP.length){
        var t = oosP[0];
        return 'Highest stock-out risk: <b>' + esc(t.ps || t.p) + '</b> in <b>' + esc(t.r) + '</b> — sold ' + num(t.s) + ' units in the window but holds 0 units.';
      }
      var lowP = pcRows.filter(function(x){ return x.h !== null; }).sort(function(a,b){ return a.h - b.h; })[0];
      if(!lowP) return 'No product-region pair has a measurable stock-out risk in the loaded data.';
      return 'Highest stock-out risk: <b>' + esc(lowP.ps || lowP.p) + '</b> in <b>' + esc(lowP.r) + '</b> — ' + f2(lowP.h) + ' days of cover (' + num(lowP.i) + ' units at DRR ' + f2(lowP.d) + '/day).';
    }
    if(/surplus/.test(q)){
      var sur = regs.map(function(r){ return {r: r, s: (r.inv_units || 0) - 30 * (r.drr || 0)}; })
        .filter(function(x){ return x.s > 0; }).sort(function(a,b){ return b.s - a.s; }).slice(0, 5);
      if(!sur.length) return 'No region holds surplus stock above 30 days of cover.';
      return 'Most surplus stock (units above 30 days of cover):<br>' + sur.map(function(x){ return '<b>' + esc(x.r.region) + '</b> — about ' + num(x.s) + ' surplus units (' + num(x.r.inv_units) + ' in stock, DRR ' + f2(x.r.drr) + '/day)'; }).join('<br>');
    }
    if(/move.*from|how much stock should move/.test(q)){
      var donor = findNamed(regs, 'region', q);
      var rec = null;
      regs.forEach(function(r){ if(q.indexOf(r.region.toLowerCase()) !== -1 && r !== donor) rec = r; });
      var fromM = q.match(/from\s+([a-z ]+?)\s+to\s+([a-z ]+)/);
      if(fromM){
        var dn = regs.filter(function(r){ return r.region.toLowerCase() === fromM[1].trim(); })[0];
        var rc = regs.filter(function(r){ return r.region.toLowerCase() === fromM[2].trim(); })[0];
        if(dn) donor = dn; if(rc) rec = rc;
      }
      if(donor && rec){
        var need = Math.max(0, Math.round(10 * (rec.drr || 0) - (rec.inv_units || 0)));
        var spare = Math.max(0, Math.round((donor.inv_units || 0) - 14 * (donor.drr || 0)));
        var move = Math.min(need, spare);
        return 'To bring <b>' + esc(rec.region) + '</b> to 10 days of cover it needs <b>' + num(need) + ' more units</b> (has ' + num(rec.inv_units) + ', DRR ' + f2(rec.drr) + '/day). <b>' + esc(donor.region) + '</b> holds ' + num(donor.inv_units) + ' units (DRR ' + f2(donor.drr) + '/day) and can spare about <b>' + num(spare) + ' units</b> while keeping 14 days of cover. So move <b>' + num(move) + ' units</b> from ' + esc(donor.region) + ' to ' + esc(rec.region) + '. (10-day and 14-day targets are planning assumptions — change them if your target differs.)';
      }
      var needy = regs.filter(function(r){ return r.remark === 'Low (<15 days)' || r.remark === 'Out of stock'; }).sort(function(a,b){ return (a.doh === null ? -1 : a.doh) - (b.doh === null ? -1 : b.doh); }).slice(0, 5);
      if(!needy.length) return 'No region needs stock moved in — every region has 15 or more days of cover.';
      return 'Regions needing stock moved in:<br>' + needy.map(function(r){ return '<b>' + esc(r.region) + '</b> — ' + (r.remark === 'Out of stock' ? 'out of stock' : f2(r.doh) + ' days') + ', needs about ' + num(Math.max(0, Math.round(10 * (r.drr || 0) - (r.inv_units || 0)))) + ' units to reach 10 days of cover'; }).join('<br>');
    }
    if(/sales but zero inventory|sales.*no inventory/.test(q)){
      var z = (CTX.stockouts || {}).cities_zero_inv_with_sales || [];
      if(!z.length) return 'No region sold while holding zero inventory.';
      return 'Regions with sales but zero inventory: <b>' + z.map(esc).join(', ') + '</b>.';
    }
    if(/inventory but no sales|no sales.*inventory/.test(q)){
      var n2 = (CTX.stockouts || {}).cities_no_sales_with_inv || [];
      if(!n2.length) return 'Every region holding inventory also recorded sales.';
      return 'Regions with inventory but no sales: <b>' + n2.map(esc).join(', ') + '</b>.';
    }
    if(/drr and doh for|doh for/.test(q)){
      var pr = findProduct(q);
      if(pr){
        var pairs = (CTX.inv_pc || []).filter(function(x){ return x.p === pr.name; })
          .sort(function(a,b){ return (a.h === null ? 9999 : a.h) - (b.h === null ? 9999 : b.h); });
        if(!pairs.length) return 'No region rows for ' + esc(pr.short || pr.name) + '.';
        return 'Region-wise DRR and DOH for <b>' + esc(pr.short || pr.name) + '</b> (lowest cover first):<br>' + pairs.slice(0, 10).map(function(x){ return esc(x.r) + ' — DRR ' + f2(x.d) + '/day, DOH ' + (x.h === null ? '—' : f2(x.h) + ' days') + ' (' + num(x.i) + ' units)'; }).join('<br>');
      }
    }
    if(/sold the most units|most units/.test(q)){
      var mu = bestBy(regs, 'units_sold', 'max');
      return 'Most units sold in the last 30 days: <b>' + esc(mu.region) + '</b> — ' + num(mu.units_sold) + ' units (' + num(mu.inv_units) + ' in stock, DOH ' + f2(mu.doh) + ' days).';
    }
    if(/run out first|will run out/.test(q)){
      var ro = regs.filter(function(r){ return r.remark === 'Out of stock'; });
      if(ro.length) return 'Already out of stock: <b>' + ro.map(function(r){ return esc(r.region); }).join(', ') + '</b>.';
      var rf = bestBy(regs, 'doh', 'min');
      return 'First region to run out: <b>' + esc(rf.region) + '</b> — ' + f2(rf.doh) + ' days of cover (' + num(rf.inv_units) + ' units at DRR ' + f2(rf.drr) + '/day).';
    }
    return fallbackAnswer();
  }

  // ---- entity: keyword / campaign / product / category / city ----
  if(/keyword/.test(q)){
    if(/harvest/.test(q)){
      var harv = (CTX.keywords || []).filter(function(k){ return k.orders > 0 && k.roas !== null && CTX.overall.roas !== null && k.roas > CTX.overall.roas; })
        .sort(function(a,b){ return b.roas - a.roas; }).slice(0, 5);
      if(!harv.length) return 'No keyword beats the overall ROAS of ' + rx(CTX.overall.roas) + ' with orders — nothing to harvest.';
      return 'Harvest candidates (ROAS above the overall ' + rx(CTX.overall.roas) + ', with orders):<br>' + harv.map(function(k){ return '<b>' + esc(k.kw) + '</b> (' + esc(k.match) + ') — ROAS ' + rx(k.roas) + ', spend ' + inr(k.spend) + ', revenue ' + inr(k.revenue); }).join('<br>');
    }
    if(/cut/.test(q)){
      var cut = (CTX.keywords || []).filter(function(k){ return k.orders === 0; }).sort(function(a,b){ return b.spend - a.spend; }).slice(0, 5);
      if(!cut.length) return 'No keyword spent money without orders.';
      return 'Cut candidates (spent, zero orders):<br>' + cut.map(function(k){ return '<b>' + esc(k.kw) + '</b> (' + esc(k.match) + ') — ' + inr(k.spend) + ' wasted'; }).join('<br>');
    }
    if(/zero orders|zero-order/.test(q)){
      var zk3 = (CTX.zero_sale || {}).keywords || {};
      var outz = 'Zero-order keywords wasted <b>' + inr(zk3.spend) + '</b> across ' + num(zk3.rows) + ' keyword rows.';
      if(zk3.top && zk3.top.length) outz += '<br>Biggest wasters: ' + zk3.top.map(function(t){ return '<b>' + esc(t.name) + '</b> (' + esc(t.match || '') + ') ' + inr(t.spend); }).join('<br>');
      return outz;
    }
    return entityBest('keyword', CTX.keywords || [], CTX.keywords_month || [], q);
  }
  if(/campaign/.test(q)){
    if(/active right now|currently active/.test(q)){
      var act = (CTX.campaigns || []).filter(function(c){ return String(c.status).toUpperCase() === 'ACTIVE'; });
      if(!act.length) return 'No campaign is marked ACTIVE in the loaded files.';
      return 'Active campaigns (' + num(act.length) + '): <b>' + act.slice(0, 10).map(function(c){ return esc(c.name); }).join(', ') + '</b>' + (act.length > 10 ? ' and ' + (act.length - 10) + ' more.' : '.');
    }
    if(/paused right now|currently paused/.test(q)){
      var pau = (CTX.campaigns || []).filter(function(c){ return String(c.status).toUpperCase() === 'PAUSED'; });
      if(!pau.length) return 'No campaign is marked PAUSED in the loaded files.';
      return 'Paused campaigns (' + num(pau.length) + '): <b>' + pau.slice(0, 10).map(function(c){ return esc(c.name); }).join(', ') + '</b>' + (pau.length > 10 ? ' and ' + (pau.length - 10) + ' more.' : '.');
    }
    if(/spent the most but earned the least|most.*least/.test(q)){
      var eff = (CTX.campaigns || []).filter(function(c){ return c.spend > 0 && c.revenue !== null; })
        .sort(function(a,b){ return (b.spend / Math.max(b.revenue, 1)) - (a.spend / Math.max(a.revenue, 1)); })[0];
      var topS = (CTX.campaigns || []).slice().sort(function(a,b){ return b.spend - a.spend; })[0];
      if(!eff) return 'No campaign data is loaded.';
      return 'Most spend per rupee earned: <b>' + esc(eff.name) + '</b> — spend ' + inr(eff.spend) + ', revenue ' + inr(eff.revenue) + ', ROAS ' + rx(eff.roas) + '. The biggest spender overall is <b>' + esc(topS.name) + '</b> (' + inr(topS.spend) + ', revenue ' + inr(topS.revenue) + ').';
    }
    return entityBest('campaign', CTX.campaigns || [], CTX.campaigns_month || [], q);
  }
  if(/product/.test(q)){
    if(/cut spend|cut.*spend/.test(q)){
      var cutP = (CTX.products || []).filter(function(p){ return p.spend > 0; }).sort(function(a,b){ return (a.roas || 0) - (b.roas || 0); }).slice(0, 3);
      if(!cutP.length) return 'No product data is loaded.';
      return 'Cut-spend candidates (lowest ROAS with spend):<br>' + cutP.map(function(p){ return '<b>' + esc(nameOf(p)) + '</b> — ROAS ' + rx(p.roas) + ', spend ' + inr(p.spend) + ', TACOS ' + pc(valOf(p, 'tacos')); }).join('<br>');
    }
    if(/more budget|deserves more/.test(q)){
      var more = (CTX.products || []).filter(function(p){ return p.spend > 0; }).sort(function(a,b){ return (b.roas || 0) - (a.roas || 0); }).slice(0, 3);
      if(!more.length) return 'No product data is loaded.';
      return 'More-budget candidates (highest ROAS with spend):<br>' + more.map(function(p){ return '<b>' + esc(nameOf(p)) + '</b> — ROAS ' + rx(p.roas) + ', spend ' + inr(p.spend) + ', revenue ' + inr(p.revenue); }).join('<br>');
    }
    if(/most efficient|efficient/.test(q)){
      var effP = (CTX.products || []).filter(function(p){ return p.spend > 0; }).sort(function(a,b){ return (b.roas || 0) - (a.roas || 0); })[0];
      if(!effP) return 'No product data is loaded.';
      return 'Most efficient product: <b>' + esc(nameOf(effP)) + '</b> — ROAS ' + rx(effP.roas) + ', ACOS ' + pc(effP.acos) + ', spend ' + inr(effP.spend) + ', revenue ' + inr(effP.revenue) + '.';
    }
    if(/ad spend but (zero|no).*sales|zero sales/.test(q)){
      var zp2 = (CTX.products || []).filter(function(p){ return p.spend > 0 && (!p.gmv || p.gmv === 0); });
      if(!zp2.length) return 'Every product with ad spend also has overall sales rows.';
      return 'Products with ad spend but no overall sales rows: <b>' + zp2.map(function(p){ return esc(nameOf(p)) + ' (spend ' + inr(p.spend) + ')'; }).join(', ') + '</b>.';
    }
    return entityBest('product', CTX.products || [], CTX.products_month || [], q);
  }
  if(/categor/.test(q)){
    if(/most products/.test(q)){
      var mp = bestBy(CTX.categories || [], 'products', 'max');
      if(!mp) return 'No category data is loaded.';
      return 'Most products: <b>' + esc(mp.name) + '</b> — ' + num(mp.products) + ' product(s).';
    }
    if(/focus on|focus.*next month/.test(q)){
      var fc = (CTX.categories || []).slice().sort(function(a,b){ return (b.roas || 0) - (a.roas || 0); })[0];
      if(!fc) return 'No category data is loaded.';
      return 'By the numbers, focus on <b>' + esc(fc.name) + '</b>: ROAS ' + rx(fc.roas) + ', TACOS ' + pc(fc.tacos) + ', revenue ' + inr(fc.revenue) + ' on spend ' + inr(fc.spend) + ', overall GMV ' + inr(fc.gmv) + '.';
    }
    return entityBest('category', CTX.categories || [], CTX.categories_month || [], q);
  }
  if(/city|cities/.test(q)){
    if(/top 5 cities|top five cities/.test(q)){
      var top5 = (CTX.cities || []).slice(0, 5);
      if(!top5.length) return 'No city data is loaded.';
      return 'Top 5 cities by GMV:<br>' + top5.map(function(c, i){ return (i + 1) + '. <b>' + esc(c.city) + '</b> — GMV ' + inr(c.gmv) + ', ' + num(c.units) + ' units, AOV ' + inr(c.aov); }).join('<br>');
    }
    if(/sales but no ad spend/.test(q)){
      var nsa = (CTX.cities || []).filter(function(c){ return c.gmv > 0 && (!c.spend || c.spend === 0); }).slice(0, 10);
      if(!nsa.length) return 'Every city with sales also has ad spend in the loaded files.';
      return 'Cities with sales but no ad spend: <b>' + nsa.map(function(c){ return esc(c.city) + ' (GMV ' + inr(c.gmv) + ')'; }).join(', ') + '</b>.';
    }
    return entityBest('city', CTX.cities || [], CTX.cities_month || [], q);
  }

  // ---- spend efficiency ----
  if(/wast|efficiency|budget/.test(q)){
    var zk4 = ((CTX.zero_sale || {}).keywords || {}).spend || 0;
    var zp4 = ((CTX.zero_sale || {}).products || {}).spend || 0;
    return 'Wasted spend: zero-order keywords <b>' + inr(zk4) + '</b>, zero-order products <b>' + inr(zp4) + '</b>. The lowest-ROAS campaigns are also worth a look — ask “Which campaign had the lowest ROAS this month?”';
  }

  // ---- data checks ----
  if(/match|reconcile|subset|recognis|overlap|dropped|no data|months with|data (issue|issues|check|quality|problem|gap)/.test(q)){
    if(/data (issue|issues|check|quality|problem|gap)/.test(q)){
      var lv = (CTX.checks || {}).levels || [];
      var un = (CTX.checks || {}).unrecognised || [];
      var ovv = (CTX.checks || {}).overlap || [];
      var gaps = CTX.gaps || [];
      var aw = CTX.ad_months_without_sales || [];
      var parts = [];
      if(lv.length){
        var byType = {};
        lv.forEach(function(l){ (byType[l.ad_type] = byType[l.ad_type] || []).push(l); });
        Object.keys(byType).forEach(function(ad){
          var nz = byType[ad].filter(function(l){ return (l.spend || 0) > 0 || (l.revenue || 0) > 0; });
          if(nz.length) parts.push('<b>' + esc(ad) + '</b> levels: ' + nz.map(function(l){ return l.level + ' ' + inr(l.spend); }).join(', '));
        });
      }
      parts.push(un.length ? 'Unrecognised files: ' + un.map(esc).join(', ') : 'Every uploaded file was recognised.');
      parts.push(ovv.length ? 'Overlap: ' + ovv.length + ' month(s) where a standalone file replaced report rows.' : 'No standalone/report overlap.');
      parts.push(gaps.length ? 'Months with no data: ' + gaps.map(esc).join(', ') : 'No gaps between dated months.');
      parts.push(aw.length ? 'Ad months without sales: ' + aw.map(esc).join(', ') + ' — TACOS cannot be computed for those months.' : 'Every ad month has sales data.');
      return 'Data checks:<br>' + parts.join('<br>');
    }
    if(/keyword.*subset|subset/.test(q)){
      var kwSpend = (CTX.checks.levels || []).filter(function(l){ return l.level === 'keyword'; })
        .reduce(function(a,l){ return a + (l.spend || 0); }, 0);
      var headSpend = (ov.spend || 0);
      var pct = headSpend ? Math.round(kwSpend / headSpend * 100) : 0;
      return 'Yes — keyword rows are a subset by design: keyword spend ' + inr(kwSpend) + ' of headline spend ' + inr(headSpend) + ' (' + pct + '%).';
    }
    if(/not recognis|not recognised/.test(q)){
      var un = (CTX.checks || {}).unrecognised || [];
      if(!un.length) return 'Every uploaded file was recognised — nothing was skipped.';
      return 'Files not recognised: <b>' + un.map(esc).join(', ') + '</b>. They change no number; check the Data Checks tab for their columns.';
    }
    if(/overlap|dropped/.test(q)){
      var ov2 = (CTX.checks || {}).overlap || [];
      if(!ov2.length) return 'No standalone file overlapped with the performance report in the loaded data.';
      return 'Overlap (standalone files win over the report):<br>' + ov2.map(function(o){ return '<b>' + esc(o.ad_type || '') + ' ' + esc(o.month || '') + '</b> — ' + num(o.rows_dropped) + ' report rows dropped, spend ' + inr(o.spend_dropped) + ', revenue ' + inr(o.revenue_dropped); }).join('<br>');
    }
    if(/months with no data|which months.*no data/.test(q)){
      var gaps = CTX.gaps || [];
      if(!gaps.length) return 'Every month between the first and last dated month has data.';
      return 'Months with no data: <b>' + gaps.map(esc).join(', ') + '</b>.';
    }
    if(/ad data but no sales/.test(q)){
      var aw = CTX.ad_months_without_sales || [];
      if(!aw.length) return 'Every month with ad data also has sales data.';
      return 'Months with ad data but no sales data: <b>' + aw.map(esc).join(', ') + '</b> — TACOS cannot be computed for those months.';
    }
    if(/match|reconcile|short versus|short vs/.test(q)){
      var levels = (CTX.checks || {}).levels || [];
      if(!levels.length) return 'No ad data is loaded to reconcile.';
      var out = 'Level totals (all loaded data):<br>';
      var byType = {};
      levels.forEach(function(l){ (byType[l.ad_type] = byType[l.ad_type] || []).push(l); });
      Object.keys(byType).forEach(function(ad){
        var rows = byType[ad];
        var nz = rows.filter(function(l){ return (l.spend || 0) > 0 || (l.revenue || 0) > 0; });
        if(!nz.length) return;
        var camp = rows.filter(function(l){ return l.level === 'campaign'; })[0];
        out += '<b>' + esc(ad) + '</b>: ' + nz.map(function(l){ return l.level + ' ' + inr(l.spend) + ' / ' + inr(l.revenue); }).join(' · ') + '.';
        if(camp){
          nz.forEach(function(l){
            if(l.level !== 'campaign' && l.spend !== null){
              var d = Math.round((l.spend || 0) - (camp.spend || 0));
              if(d !== 0) out += ' ' + l.level + ' is ' + inr(Math.abs(d)) + (d < 0 ? ' short' : ' above') + ' vs Campaign.';
            }
          });
        }
        out += '<br>';
      });
      return out;
    }
    return fallbackAnswer();
  }

  return fallbackAnswer();
}

// ---------- wiring ----------
(function(){
  var input = document.getElementById('qa-input');
  var answerEl = document.getElementById('qa-answer');
  var statusEl = document.getElementById('qa-mic-status');
  var micBtn = document.getElementById('qa-mic');
  var histEl = document.getElementById('qa-history');
  var hist = [];
  function stripHtml(s){ var d = document.createElement('div'); d.innerHTML = s; return d.textContent || ''; }
  function renderHistory(){
    if(!hist.length){ histEl.innerHTML = ''; return; }
    histEl.innerHTML = '<b>Recent questions</b><br>' + hist.map(function(h){
      var plain = stripHtml(h.a);
      if(plain.length > 160) plain = plain.slice(0, 160) + '…';
      return '• <b>' + esc(h.q) + '</b><br><span style="color:#6B7280;">' + esc(plain) + '</span>';
    }).join('<br>');
  }
  function speak(text){
    if(!SPEAK || !('speechSynthesis' in window)) return;
    try{
      window.speechSynthesis.cancel();
      var plain = stripHtml(text).replace(/₹/g, 'rupees ').replace(/[•·—–]/g, ' ').replace(/\s+/g, ' ').trim();
      if(plain.length > 600) plain = plain.slice(0, 600) + '…';
      var u = new SpeechSynthesisUtterance(plain);
      u.lang = 'en-IN';
      window.speechSynthesis.speak(u);
    }catch(e){}
  }
  function ask(q){
    q = (q || '').trim();
    if(!q) return;
    var a = answer(q);
    answerEl.innerHTML = a;
    hist.unshift({q: q, a: a});
    hist = hist.slice(0, 5);
    renderHistory();
    speak(a);
  }
  var chipsEl = document.getElementById('qa-chips');
  (CTX.suggested || []).forEach(function(s){
    var b = document.createElement('button');
    b.className = 'qa-chip'; b.textContent = s;
    b.onclick = function(){ input.value = s; ask(s); };
    chipsEl.appendChild(b);
  });
  document.getElementById('qa-ask').onclick = function(){ ask(input.value); };
  input.addEventListener('keydown', function(e){ if(e.key === 'Enter'){ ask(input.value); } });
  var SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if(SR){
    var rec = new SR();
    rec.lang = 'en-IN'; rec.interimResults = false; rec.maxAlternatives = 1;
    micBtn.onclick = function(){
      try{ statusEl.textContent = 'Listening… speak now.'; micBtn.classList.add('listening'); rec.start(); }
      catch(e){ statusEl.textContent = 'Mic is busy — please try again in a moment.'; }
    };
    rec.onresult = function(e){
      var q = e.results[0][0].transcript;
      input.value = q; ask(q);
    };
    rec.onerror = function(e){ statusEl.textContent = 'Could not hear that — please try again or type your question.'; micBtn.classList.remove('listening'); };
    rec.onend = function(){ statusEl.textContent = 'Tap the mic and ask, or type below.'; micBtn.classList.remove('listening'); };
  }else{
    micBtn.style.display = 'none';
    statusEl.textContent = 'Voice input is not supported in this browser — type your question below.';
  }
})();
"""

QA_HTML = """<div id="qa-root" style="font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;color:#1E1B4B;max-width:900px;">
<style>
#qa-root .qa-mic{width:64px;height:64px;border-radius:50%;border:none;background:#4338CA;color:#fff;font-size:28px;cursor:pointer;box-shadow:0 2px 8px rgba(67,56,202,.35);}
#qa-root .qa-mic.listening{background:#D97706;}
#qa-root .qa-input{flex:1;min-width:220px;padding:10px 12px;border:1px solid #C7D2FE;border-radius:8px;font-size:15px;}
#qa-root .qa-ask{padding:10px 18px;border:none;border-radius:8px;background:#4338CA;color:#fff;font-size:15px;font-weight:600;cursor:pointer;}
#qa-root .qa-chip{margin:4px 6px 0 0;padding:6px 12px;border:1px solid #C7D2FE;border-radius:16px;background:#fff;color:#4338CA;font-size:13px;cursor:pointer;}
#qa-root .qa-answer{margin-top:14px;padding:14px 16px;background:#fff;border:1px solid #E0E7FF;border-radius:8px;font-size:15px;line-height:1.55;min-height:60px;}
#qa-root .qa-hist{margin-top:14px;font-size:13px;color:#4B5563;}
#qa-root .qa-hist b{color:#312E81;}
</style>
<div style="display:flex;align-items:center;gap:12px;">
<button id="qa-mic" class="qa-mic" title="Tap and speak your question">🎙️</button>
<span id="qa-mic-status" style="font-size:13px;color:#6B7280;">Tap the mic and ask, or type below.</span>
</div>
<div style="display:flex;gap:8px;margin-top:12px;">
<input id="qa-input" class="qa-input" type="text" placeholder="Ask about campaigns, months, products, inventory…" autocomplete="off">
<button id="qa-ask" class="qa-ask">Ask</button>
</div>
<div id="qa-chips" style="margin-top:6px;"></div>
<div id="qa-answer" class="qa-answer">Ask me anything about the uploaded data — for example, “Which month had the best ROAS, and why?”</div>
<div id="qa-history" class="qa-hist"></div>
<script>
const CTX = __QA_JSON__;
const SPEAK = __SPEAK__;
__QA_JS__
</script>
</div>"""


def voice_assistant_html(ctx, speak=True):
    """Component HTML for the voice assistant.

    The JSON context is embedded with "<" escaped so a "</script>"
    sequence can never break out of the component. All answering is
    rule-based JavaScript over that JSON — no API key, no network calls,
    nothing is sent anywhere.
    """
    qa_json = json.dumps(ctx, ensure_ascii=False).replace("<", "\\u003c")
    html = QA_HTML.replace("__QA_JSON__", qa_json)
    html = html.replace("__QA_JS__", QA_JS)
    html = html.replace("__SPEAK__", "true" if speak else "false")
    return html


# The answering engine without the section wiring: helpers + answer().
# The floating widget reuses this engine with its own wiring (fl-* ids),
# so a question gets the same answer in both places.
QA_ENGINE = QA_JS.split("// ---------- wiring ----------", 1)[0]

FLOAT_HTML = r"""<div id="fl-root" style="font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;color:#1E1B4B;">
<style>
#fl-root .fl-fab{position:fixed;right:4px;bottom:4px;width:60px;height:60px;border-radius:50%;border:none;background:#4338CA;color:#fff;font-size:28px;cursor:pointer;box-shadow:0 4px 14px rgba(67,56,202,.45);display:flex;align-items:center;justify-content:center;z-index:5;}
#fl-root .fl-panel{position:fixed;right:4px;bottom:72px;left:4px;top:8px;background:#fff;border:1px solid #E0E7FF;border-radius:12px;box-shadow:0 8px 28px rgba(30,27,75,.25);padding:12px 14px;overflow-y:auto;display:none;}
#fl-root .fl-head{display:flex;align-items:center;justify-content:space-between;}
#fl-root .fl-head b{color:#312E81;font-size:15px;}
#fl-root .fl-close{border:none;background:none;font-size:18px;cursor:pointer;color:#6B7280;padding:2px 6px;}
#fl-root .fl-tgl{margin:6px 6px 0 0;padding:5px 10px;border:1px solid #C7D2FE;border-radius:14px;background:#fff;color:#4338CA;font-size:12px;cursor:pointer;}
#fl-root .fl-tgl.on{background:#4338CA;color:#fff;border-color:#4338CA;}
#fl-root .fl-mic{width:44px;height:44px;border-radius:50%;border:none;background:#4338CA;color:#fff;font-size:20px;cursor:pointer;flex:none;}
#fl-root .fl-mic.listening{background:#D97706;}
#fl-root .fl-input{flex:1;min-width:120px;padding:9px 10px;border:1px solid #C7D2FE;border-radius:8px;font-size:14px;}
#fl-root .fl-ask{padding:9px 14px;border:none;border-radius:8px;background:#4338CA;color:#fff;font-size:14px;font-weight:600;cursor:pointer;}
#fl-root .fl-chip{margin:4px 4px 0 0;padding:5px 10px;border:1px solid #C7D2FE;border-radius:14px;background:#fff;color:#4338CA;font-size:12px;cursor:pointer;}
#fl-root .fl-answer{margin-top:10px;padding:10px 12px;background:#F7F7FC;border:1px solid #E0E7FF;border-radius:8px;font-size:14px;line-height:1.5;min-height:52px;}
#fl-root .fl-hist{margin-top:10px;font-size:12px;color:#4B5563;}
#fl-root .fl-hist b{color:#312E81;}
</style>
<button id="fl-fab" class="fl-fab" title="Ask about your data">💬</button>
<div id="fl-panel" class="fl-panel">
<div class="fl-head"><b>💬 Ask your data</b><button id="fl-close" class="fl-close" title="Close">✕</button></div>
<div><button id="fl-voice" class="fl-tgl on">🔊 Voice: On</button><button id="fl-hover" class="fl-tgl on">👆 Hover read: On</button></div>
<div style="display:flex;align-items:center;gap:8px;margin-top:10px;">
<button id="fl-mic" class="fl-mic" title="Tap and speak your question">🎙️</button>
<span id="fl-mic-status" style="font-size:12px;color:#6B7280;">Tap the mic and ask, or type below.</span>
</div>
<div style="display:flex;gap:6px;margin-top:10px;">
<input id="fl-input" class="fl-input" type="text" placeholder="Ask about campaigns, months, products, inventory…" autocomplete="off">
<button id="fl-ask" class="fl-ask">Ask</button>
</div>
<div id="fl-chips" style="margin-top:4px;"></div>
<div id="fl-answer" class="fl-answer">Ask me anything about the uploaded data — for example, “Which month had the best ROAS, and why?”</div>
<div id="fl-history" class="fl-hist"></div>
</div>
<script>
const CTX = __QA_JSON__;
__QA_ENGINE__
(function(){
  // ---- pin this iframe as a floating box (bottom-right) -----------------
  var PWIN = null;
  try { PWIN = window.parent; } catch(e) {}
  var savedState = {};
  try { savedState = (PWIN && PWIN.__zeptoFloatState) || {}; } catch(e) {}
  var voiceOn = savedState.voice !== false;   // default: voice on
  var hoverOn = savedState.hover !== false;   // default: hover read on
  var isOpen = savedState.open === true;      // default: closed
  function saveState(){
    try { if(PWIN) PWIN.__zeptoFloatState = {voice: voiceOn, hover: hoverOn, open: isOpen}; } catch(e) {}
  }
  var fr = null;
  try { fr = window.frameElement; } catch(e) {}
  function frameSize(open){
    if(!fr) return;
    var vw = 400;
    try { vw = Math.min(400, PWIN.innerWidth - 24); } catch(e) {}
    if(!vw || vw < 300) vw = 300;
    fr.style.position = 'fixed';
    fr.style.right = '16px';
    fr.style.bottom = '16px';
    fr.style.left = 'auto';
    fr.style.top = 'auto';
    fr.style.zIndex = '9999';
    fr.style.border = 'none';
    fr.style.background = 'transparent';
    fr.style.boxShadow = 'none';
    fr.style.margin = '0';
    fr.style.padding = '0';
    if(open){ fr.style.width = vw + 'px'; fr.style.height = '560px'; }
    else { fr.style.width = '68px'; fr.style.height = '68px'; }
    try {
      var par = fr.parentElement;
      if(par){ par.style.height = '0px'; par.style.overflow = 'visible'; par.style.margin = '0'; par.style.padding = '0'; }
    } catch(e) {}
  }

  // ---- elements ----------------------------------------------------------
  var fab = document.getElementById('fl-fab');
  var panel = document.getElementById('fl-panel');
  var input = document.getElementById('fl-input');
  var answerEl = document.getElementById('fl-answer');
  var statusEl = document.getElementById('fl-mic-status');
  var micBtn = document.getElementById('fl-mic');
  var histEl = document.getElementById('fl-history');
  var voiceBtn = document.getElementById('fl-voice');
  var hoverBtn = document.getElementById('fl-hover');
  var hist = [];

  function stripHtml(s){ var d = document.createElement('div'); d.innerHTML = s; return d.textContent || ''; }
  function speak(text, isHover){
    if(!voiceOn || !('speechSynthesis' in window)) return;
    try{
      if(isHover && window.speechSynthesis.speaking) return;  // an answer is being read — do not interrupt it
      window.speechSynthesis.cancel();
      var plain = stripHtml(text).replace(/₹/g, 'rupees ').replace(/[•·—–]/g, ' ').replace(/\s+/g, ' ').trim();
      var lim = isHover ? 200 : 600;
      if(plain.length > lim) plain = plain.slice(0, lim) + '…';
      if(!plain) return;
      var u = new SpeechSynthesisUtterance(plain);
      u.lang = 'en-IN';
      window.speechSynthesis.speak(u);
    }catch(e){}
  }
  function renderHistory(){
    if(!hist.length){ histEl.innerHTML = ''; return; }
    histEl.innerHTML = '<b>Recent questions</b><br>' + hist.map(function(h){
      var plain = stripHtml(h.a);
      if(plain.length > 140) plain = plain.slice(0, 140) + '…';
      return '• <b>' + esc(h.q) + '</b><br><span style="color:#6B7280;">' + esc(plain) + '</span>';
    }).join('<br>');
  }
  function ask(q){
    q = (q || '').trim();
    if(!q) return;
    var a = answer(q);
    answerEl.innerHTML = a;
    hist.unshift({q: q, a: a});
    hist = hist.slice(0, 3);
    renderHistory();
    speak(a, false);
  }

  // ---- open / close + toggles -------------------------------------------
  function paintToggles(){
    voiceBtn.textContent = voiceOn ? '🔊 Voice: On' : '🔇 Voice: Off';
    voiceBtn.className = 'fl-tgl' + (voiceOn ? ' on' : '');
    hoverBtn.textContent = hoverOn ? '👆 Hover read: On' : '👆 Hover read: Off';
    hoverBtn.className = 'fl-tgl' + (hoverOn ? ' on' : '');
    micBtn.style.display = voiceOn ? '' : 'none';
    statusEl.textContent = voiceOn ? 'Tap the mic and ask, or type below.' : 'Voice is off — type your question below.';
  }
  function setOpen(open){
    isOpen = open;
    panel.style.display = open ? 'block' : 'none';
    frameSize(open);
    saveState();
    if(open) input.focus();
  }
  fab.onclick = function(){ setOpen(!isOpen); };
  document.getElementById('fl-close').onclick = function(){ setOpen(false); };
  voiceBtn.onclick = function(){
    voiceOn = !voiceOn;
    if(!voiceOn){ try { window.speechSynthesis.cancel(); } catch(e) {} }
    paintToggles();
    saveState();
  };
  hoverBtn.onclick = function(){ hoverOn = !hoverOn; paintToggles(); saveState(); };

  // ---- hover read-out (parent page: metric cards, table cells, headings) -
  var hoverTimer = null, lastHoverSpoken = '';
  function hoverTextFor(el){
    var node = el;
    for(var i = 0; i < 7 && node; i++){
      if(node.nodeType === 1 && node.matches){
        if(node.matches('[data-testid="stMetric"]')){
          var t = (node.innerText || '').replace(/\s+/g, ' ').trim();
          if(t && t.length > 2 && t.length < 300) return t;
          return null;
        }
        if(node.matches('td, th')){
          var c = (node.innerText || '').replace(/\s+/g, ' ').trim();
          if(c && c.length > 0 && c.length < 120) return c;
          return null;
        }
        if(node.matches('h1, h2, h3')){
          var h = (node.innerText || '').replace(/\s+/g, ' ').trim();
          if(h && h.length > 2 && h.length < 120) return h;
          return null;
        }
      }
      node = node.parentElement;
    }
    return null;
  }
  function clearHoverTimer(){ if(hoverTimer){ clearTimeout(hoverTimer); hoverTimer = null; } }
  function attachHover(){
    var doc = null;
    try { doc = PWIN.document; } catch(e) { return; }
    if(!doc || !doc.addEventListener) return;
    function onOver(e){
      if(!voiceOn || !hoverOn) return;
      var txt = hoverTextFor(e.target);
      clearHoverTimer();
      if(!txt){ lastHoverSpoken = ''; return; }
      if(txt === lastHoverSpoken) return;
      hoverTimer = setTimeout(function(){
        lastHoverSpoken = txt;
        speak(txt, true);
      }, 700);
    }
    function onOut(){ clearHoverTimer(); }
    try {
      if(PWIN.__zeptoFloatHoverOver) doc.removeEventListener('mouseover', PWIN.__zeptoFloatHoverOver);
      if(PWIN.__zeptoFloatHoverOut) doc.removeEventListener('mouseout', PWIN.__zeptoFloatHoverOut);
    } catch(e) {}
    try {
      PWIN.__zeptoFloatHoverOver = onOver;
      PWIN.__zeptoFloatHoverOut = onOut;
      doc.addEventListener('mouseover', onOver);
      doc.addEventListener('mouseout', onOut);
    } catch(e) {}
  }

  // ---- chips, ask, mic ---------------------------------------------------
  var chipsEl = document.getElementById('fl-chips');
  (CTX.suggested || []).slice(0, 4).forEach(function(s){
    var b = document.createElement('button');
    b.className = 'fl-chip'; b.textContent = s;
    b.onclick = function(){ input.value = s; ask(s); };
    chipsEl.appendChild(b);
  });
  document.getElementById('fl-ask').onclick = function(){ ask(input.value); };
  input.addEventListener('keydown', function(e){ if(e.key === 'Enter'){ ask(input.value); } });
  var SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if(SR){
    var rec = new SR();
    rec.lang = 'en-IN'; rec.interimResults = false; rec.maxAlternatives = 1;
    micBtn.onclick = function(){
      try{ statusEl.textContent = 'Listening… speak now.'; micBtn.classList.add('listening'); rec.start(); }
      catch(e){ statusEl.textContent = 'Mic is busy — please try again in a moment.'; }
    };
    rec.onresult = function(e){
      var q = e.results[0][0].transcript;
      input.value = q; ask(q);
    };
    rec.onerror = function(e){ statusEl.textContent = 'Could not hear that — please try again or type your question.'; micBtn.classList.remove('listening'); };
    rec.onend = function(){ statusEl.textContent = voiceOn ? 'Tap the mic and ask, or type below.' : 'Voice is off — type your question below.'; micBtn.classList.remove('listening'); };
  }else{
    micBtn.style.display = 'none';
    statusEl.textContent = 'Voice input is not supported in this browser — type your question below.';
  }

  // ---- restore state ------------------------------------------------------
  paintToggles();
  attachHover();
  frameSize(isOpen);
  if(isOpen) panel.style.display = 'block';
})();

</script>
</div>"""


def floating_assistant_html(ctx):
    """Component HTML for the floating assistant (bottom-right).

    A small 💬 button pinned to the bottom-right corner; tapping it opens
    a dialogue box with the same rule-based answers as the Voice Assistant
    section (same context, same engine). Typed questions are narrated
    aloud when Voice is on. Hover read-out speaks the metric card, table
    cell or heading under the mouse after a short dwell, when both Voice
    and Hover read are on. Open/closed and toggle state survive Streamlit
    reruns via a small state object on the parent window. No API key, no
    network calls, nothing is sent anywhere.
    """
    qa_json = json.dumps(ctx, ensure_ascii=False).replace("<", "\\u003c")
    html = FLOAT_HTML.replace("__QA_JSON__", qa_json)
    html = html.replace("__QA_ENGINE__", QA_ENGINE)
    return html


# --------------------------------------------------------------------------
# UI
# --------------------------------------------------------------------------
CSS = """
<style>
.stApp {
    background-color: #F7F7FC;
}
h1, h2 {
    color: #312E81 !important;
}
.metric-card {
    background: #ffffff;
    border: 1px solid #E0E7FF;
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
    color: #4338CA;
    font-size: 10px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.05em;
    margin-bottom: 2px;
    white-space: nowrap;
}
.metric-value {
    color: #1E1B4B;
    font-size: 15px;
    font-weight: 700;
    line-height: 1.1;
    white-space: nowrap;
}
.metric-sub {
    color: #6B7280;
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
.stButton button {
    background-color: #4338CA !important;
    color: #ffffff !important;
    border: 1px solid #4338CA !important;
}
.stButton button span,
.stButton button p {
    color: #ffffff !important;
}
.stDownloadButton button {
    background-color: #D97706 !important;
    color: #ffffff !important;
    border: 1px solid #D97706 !important;
}
.stDownloadButton button span,
.stDownloadButton button p {
    color: #ffffff !important;
}
div[data-testid="stPills"] {
    flex-wrap: wrap;
    gap: 6px;
}
div[data-testid="stPills"] button[aria-pressed="false"] {
    background-color: #ffffff !important;
    color: #4338CA !important;
    border: 1px solid #C7D2FE !important;
}
div[data-testid="stPills"] button[aria-pressed="false"] span,
div[data-testid="stPills"] button[aria-pressed="false"] p,
div[data-testid="stPills"] button[aria-pressed="false"] div {
    color: #4338CA !important;
}
div[data-testid="stPills"] button[aria-pressed="true"] {
    background-color: #4338CA !important;
    color: #ffffff !important;
    border-color: #4338CA !important;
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
        else:
            pt = period_total_summary(ads, sales)
            if not pt.empty:
                st.dataframe(
                    pt[["AdType", "MonthLabel", "Spend", "Revenue",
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
    "🎙️ Voice Assistant",
]


def main():
    st.set_page_config(page_title=APP_TITLE, page_icon="📊", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    st.title("📊 Zepto Ads, Sales & Inventory Analysis")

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
        # Floating assistant stays available even before upload; it answers
        # from an empty context (tells the user to upload files first).
        components.html(
            floating_assistant_html(build_qa_context(
                pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame())),
            height=80, scrolling=False,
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
        # Auto-match what is still dateless (see align_period_ads): ad
        # files with no Date/Duration column leave every month-based tab
        # empty. Picking a month above overrides this for that file;
        # switching it off keeps them as Period total.
        sales_months_auto = month_options(sales)
        if period_total_sources and len(sales_months_auto) == 1:
            sm_label = sales_months_auto[0][1]
            auto_match = st.sidebar.checkbox(
                f"Auto-match dateless files to {sm_label}",
                value=True, key="auto_match_period",
                help="Ad files with no Date/Duration column are matched to "
                     "the only month in the sales file, so Monthly Analysis, "
                     "Category and Inv show their numbers. Pick a month above "
                     "to override it for a file.",
            )
            ads, matched_label = align_period_ads(ads, sales, enabled=auto_match)
            if matched_label:
                st.sidebar.caption(
                    f"Dateless files matched to {matched_label} (only month "
                    "in the sales file)."
                )

    ads, overlap_log = dedupe_ads(ads)

    # ---- Shared aggregates (headline level only — no double-counting) ----
    ads_h = headline_ads(ads)

    # ---- Q&A context (Voice Assistant section + floating assistant) ------
    qa_ctx = build_qa_context(
        ads, sales, inv, ads_h, sources=sources, overlap_log=overlap_log)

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
    # away without scrolling back to the top.
    if "nav" not in st.session_state:
        st.session_state.nav = NAV_OPTIONS[0]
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
            pt = period_total_summary(ads, sales)
            if pt.empty:
                st.info(
                    "No ad rows yet. Upload an SP or SB Ads file to see monthly totals."
                )
            else:
                st.subheader("Period total — ad files carry no dates")
                show_cols = [
                    "AdType", "MonthLabel", "Impressions", "Clicks", "CPC", "CPM",
                    "Spend", "Orders", "Revenue", "ROAS", "ACOS", "Overall_GMV",
                    "TACOS", "TROAS",
                ]
                st.dataframe(
                    pt[show_cols].rename(columns={"Overall_GMV": "Overall Sales (₹)"}),
                    width="stretch", hide_index=True,
                )
                st.caption(
                    "Ad files have no Duration/Date column, so there is no month "
                    "to split by — these are whole-file totals. Overall Sales is "
                    "the full sales window, so TACOS / TROAS are window figures, "
                    "not monthly ones. Assign a month to a dateless file in the "
                    "sidebar for month-wise views."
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
                "= SKU Number = SKU Code. The ProductID itself is not shown — "
                "it is a long code, not something to read."
            )
            entity_table(
                prod.drop(columns=["ProductID"], errors="ignore"),
                ["ProductName", "Category"],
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
                cat, cat_fallback = merge_category_ads_sales(cat_ads, cat_sales)
                if cat_fallback:
                    st.caption(
                        "Ad files carry no dates, so category GMV is the "
                        "whole sales window, not one month — the join is on "
                        "Category alone."
                    )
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
        if ads.empty and sales.empty:
            st.info("Upload SP Ads files (City level) or an Overall Sales file to see cities.")
        else:
            ct = pd.DataFrame()
            if not ads.empty:
                ct = aggregate_ads(
                    ads[ads["Level"] == "city"],
                    ["AdType", "MonthLabel", "MonthKey", "City"],
                )
            if not ct.empty:
                st.caption(
                    "City totals can be short or unreliable in some months — never "
                    "the source for headline totals."
                )
                entity_table(ct, ["City"], "city", search_label="Search city")
            elif not sales.empty:
                st.caption(
                    "No city-level ad file uploaded — showing overall sales by "
                    "city from the sales file instead."
                )
                city_sales = sales_by_city(sales)
                st.dataframe(city_sales, width="stretch", hide_index=True)
                st.caption(f"{len(city_sales):,} cities. Tables scroll horizontally when wide.")
                st.download_button(
                    "Download this table (CSV)",
                    data=city_sales.to_csv(index=False).encode("utf-8"),
                    file_name="zepto_city_sales.csv",
                    mime="text/csv",
                    key="city_sales_csv",
                )
            else:
                st.info("Upload SP Ads files (City level) to see cities.")

    # =========================== INV OVERVIEW ==============================
    elif nav == "📦 Inv Overview":
        st.header("Inv Overview")
        if inv.empty:
            st.info("Upload an Inventory file (City x SKU, Units on hand).")
        elif sales.empty:
            st.info(
                "Upload an Overall Sales file too — DRR is estimated from units "
                "sold in the sales window. Inventory on hand is shown below."
            )
            inv_tbl, _, _, city_detail = inv_overview(sales, inv)
            if inv_tbl.empty:
                st.info("No SKUs in the inventory file.")
            else:
                st.dataframe(inv_tbl, width="stretch", hide_index=True)
                st.caption(
                    "DRR / DOH need a sales file — upload Overall Sales to see them."
                )
                st.download_button(
                    "Download Inv Overview (CSV)",
                    data=inv_tbl.to_csv(index=False).encode("utf-8"),
                    file_name="zepto_inv_overview.csv",
                    mime="text/csv",
                    key="inv_csv_nosales",
                )
            with st.expander("Inventory by city (SKU x City)"):
                st.dataframe(city_detail, width="stretch", hide_index=True)
        else:
            # Month selector — only when the sales data spans more than one
            # month. The month applies to the sales side only: inventory is
            # an undated snapshot.
            sales_months = month_options(sales)
            if len(sales_months) > 1:
                inv_month_label = st.selectbox(
                    "Month", [lab for _, lab in sales_months],
                    index=len(sales_months) - 1, key="inv_month",
                )
                inv_month_key = {lab: k for k, lab in sales_months}[inv_month_label]
            else:
                inv_month_key = sales_months[0][0] if sales_months else None
                inv_month_label = sales_months[0][1] if sales_months else "—"
            # Product multiselect — filters every Inv view below. Ad-only
            # products (ads but no inventory/sales rows) are listed too, so
            # the product-wise summary can show them with overall 0.
            inv_names = set(inv["SKU_Name"].dropna().unique()) | set(
                sales["SKU_Name"].dropna().unique()
            )
            if not ads.empty and inv_month_key is not None:
                pa_m = ads[
                    (ads["Level"] == "product")
                    & (ads["MonthKey"] == inv_month_key)
                ]
                # Only ad-only products add a new option: an ad ProductName
                # is the base name without the pack size, so a name for a
                # SKU already in inventory/sales would be a dead duplicate.
                known_codes = set(inv["SKU_Code"].dropna().unique()) | set(
                    sales["SKU_Number"].dropna().unique()
                )
                ad_only = pa_m[~pa_m["ProductID"].isin(known_codes)]
                inv_names |= set(ad_only["ProductName"].dropna().unique())
            inv_names = sorted(n for n in inv_names if n)
            sel_products = st.multiselect(
                "Products", inv_names, default=inv_names, key="inv_products",
                help="Show only these products in every table below. "
                "Clearing the selection shows all products.",
            )
            sel_set = set(sel_products) if sel_products else set(inv_names)
            _, _, window_label_m, partial_m = sales_window_for_month(sales, inv_month_key)
            st.caption(
                f"Month: {inv_month_label}. Sales window for DRR: {window_label_m}. "
                "Inventory is an undated snapshot, so the month applies to the "
                "sales side only. DRR (est.) = units sold in the window / days "
                "in the window; DOH (est.) = inventory units / DRR."
            )
            if partial_m:
                st.warning(f"Partial trailing day excluded from DRR: {partial_m}")

            # ---- Region-wise summary --------------------------------------
            st.subheader("Region-wise inventory (DRR / DOH)")
            region_tbl, _, _, _ = region_inv_table(sales, inv, inv_month_key, sel_set)
            if region_tbl.empty:
                st.info("No regions for the selected products.")
            else:
                st.dataframe(region_tbl, width="stretch", hide_index=True)
                st.caption("Click a column header to sort largest to smallest, and again to reverse it.")

            # ---- Region -> Products ---------------------------------------
            st.subheader("Region → Products")
            for region in region_tbl["Region"]:
                rp = region_product_table(sales, inv, inv_month_key, region, sel_set)
                with st.expander(f"{region} — {len(rp)} product(s)"):
                    if rp.empty:
                        st.info("No products for this region.")
                    else:
                        st.dataframe(rp, width="stretch", hide_index=True)

            # ---- Product -> Regions ---------------------------------------
            st.subheader("Product → Regions")
            if "inv_open_product" not in st.session_state:
                st.session_state.inv_open_product = None
            open_prod = st.session_state.inv_open_product
            if open_prod not in sel_set:
                open_prod = None
                st.session_state.inv_open_product = None
            prod_list = sorted(sel_set)
            cols = st.columns(3)
            for i, name in enumerate(prod_list):
                with cols[i % 3]:
                    if st.button(name, key=f"inv_prod_{i}", use_container_width=True):
                        st.session_state.inv_open_product = (
                            None if open_prod == name else name
                        )
            open_prod = st.session_state.inv_open_product
            if open_prod:
                pr = product_region_table(sales, inv, inv_month_key, open_prod)
                st.markdown(f"**Regions for {open_prod}**")
                if pr.empty:
                    st.info("No regions for this product.")
                else:
                    st.dataframe(pr, width="stretch", hide_index=True)

            # ---- Product-wise summary -------------------------------------
            st.subheader("Product-wise summary")
            prod_sum, prod_note = product_inv_summary(
                ads, sales, inv, inv_month_key, sel_set
            )
            if prod_sum.empty:
                st.info("No products for the selected month and filters.")
            else:
                st.dataframe(prod_sum, width="stretch", hide_index=True)
                st.caption(prod_note)
                st.download_button(
                    "Download product-wise summary (CSV)",
                    data=prod_sum.to_csv(index=False).encode("utf-8"),
                    file_name="zepto_inv_product_summary.csv",
                    mime="text/csv",
                    key="inv_prod_summary_csv",
                )

            # ---- Per-SKU overview (existing) ------------------------------
            st.subheader("Per-SKU inventory overview")
            inv_tbl, _, _, city_detail = inv_overview(
                sales, inv, month_key=inv_month_key
            )
            if not inv_tbl.empty and sel_set:
                inv_tbl = inv_tbl[inv_tbl["SKU Name"].isin(sel_set)]
            if not city_detail.empty and sel_set:
                city_detail = city_detail[city_detail["SKU Name"].isin(sel_set)]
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

    # ======================== VOICE ASSISTANT ==============================
    elif nav == "🎙️ Voice Assistant":
        st.header("Voice Assistant")
        st.caption(
            "Ask about your uploaded data in plain words — by voice or by "
            "typing. Answers are computed from your files by rules, not by "
            "an AI model, so there is no API key and nothing is sent anywhere."
        )
        voice_on = st.toggle("Voice assistant", value=True, key="voice_toggle")
        speak_on = st.toggle("Speak answers aloud", value=True, key="voice_speak_toggle")
        if not voice_on:
            st.info("Voice assistant is off. Switch it on above to ask questions.")
        else:
            st.caption(
                "Voice input works in Chrome and Edge. In other browsers, "
                "type your question. No API key is needed — answers are "
                "computed from your uploaded files."
            )
            components.html(
                voice_assistant_html(qa_ctx, speak_on),
                height=860, scrolling=True,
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

    # ---- Floating assistant (bottom-right, on every section) -----------
    components.html(floating_assistant_html(qa_ctx), height=80, scrolling=False)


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
        ).drop(columns=["ProductID"], errors="ignore")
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
            "bg_color": "#E0E7FF", "font_color": "#0F172A", "bold": True,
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

Run:  streamlit run app.py
"""

import calendar
import io
import json
import re

import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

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


def inv_overview(sales, inv, month_key=None):
    """Per-SKU inventory vs sales: DRR (est.) = units / days, DOH (est.) =
    inventory units / DRR. No SINV: no file carries an SINV column.
    month_key restricts the sales window to one month (None = all months)."""
    if inv is None or inv.empty:
        return pd.DataFrame(), "", None, pd.DataFrame()
    if month_key is not None and sales is not None and not sales.empty:
        sales = sales[sales["MonthKey"] == int(month_key)]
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


def sales_window_for_month(sales, month_key):
    """(daily, full, window_label, partial) for one sales month.

    Filters the standardised sales frame to MonthKey == month_key, then
    reuses sales_window() so the trailing partial day is flagged and
    excluded exactly as in the full window. A month with no dated sales
    rows gives empty frames and a "No sales data for this month" label.
    """
    if sales is None or sales.empty or month_key is None:
        return pd.DataFrame(), pd.DataFrame(), "No sales data for this month", None
    sub = sales[sales["MonthKey"] == int(month_key)]
    if sub.empty:
        return pd.DataFrame(), pd.DataFrame(), "No sales data for this month", None
    return sales_window(sub)


def _inv_window(sales, month_key):
    """(full-days sales rows, n_days, window_label, partial) for one month."""
    _, full, window_label, partial = sales_window_for_month(sales, month_key)
    if full.empty:
        return pd.DataFrame(), 0, window_label, partial
    win = sales[
        (sales["MonthKey"] == int(month_key))
        & (sales["Date"].isin(full["Date"]))
    ]
    return win, len(full), window_label, partial


def _drr_doh_remark(units_sold, inv_units, n_days):
    """(DRR, DOH, Remark) for one units-sold / inventory pair.

    DRR = units_sold / n_days (0 when there are no full days). DOH =
    inv_units / DRR, NaN when DRR is 0. Remark follows the Inv Overview
    status rules: Out of stock (0 inventory), No sales in window (no DRR),
    Low (<15 days), Overstocked (>90 days), else OK.
    """
    drr = float(units_sold) / n_days if n_days else 0.0
    if inv_units <= 0:
        return drr, np.nan, "Out of stock"
    if drr <= 0:
        return drr, np.nan, "No sales in window"
    doh = inv_units / drr
    if doh < 15:
        return drr, doh, "Low (<15 days)"
    if doh > 90:
        return drr, doh, "Overstocked (>90 days)"
    return drr, doh, "OK"


def _add_drr_doh(out, n_days, first_col):
    """Attach DRR (est.), DOH (est.) and Remark to a merged sold/stock
    frame with [first_col, Units_Sold, Inv_Units] columns. DOH is "—"
    when DRR is 0. Returns the display frame, sorted by Inventory Units
    descending."""
    out = out.copy()
    out["Units_Sold"] = out["Units_Sold"].fillna(0).astype(int)
    out["Inv_Units"] = out["Inv_Units"].fillna(0).astype(int)
    drrs, dohs, remarks = [], [], []
    for r in out.itertuples():
        drr, doh, remark = _drr_doh_remark(float(r.Units_Sold), float(r.Inv_Units), n_days)
        drrs.append(round(drr, 2))
        dohs.append(round(doh, 1) if pd.notna(doh) else DASH)
        remarks.append(remark)
    out["DRR (est.)"] = drrs
    out["DOH (est.)"] = dohs
    out["Remark"] = remarks
    return out[
        [first_col, "Units_Sold", "Inv_Units", "DRR (est.)", "DOH (est.)", "Remark"]
    ].rename(columns={"Units_Sold": "Units Sold", "Inv_Units": "Inventory Units"})


def region_inv_table(sales, inv, month_key, product_names=None):
    """One row per Region (City) for the selected month: Units Sold
    (window), Inventory Units, DRR (est.), DOH (est.), Remark.

    Sales come from the month's full days only (partial day excluded);
    inventory is the undated snapshot. product_names (None/empty = all)
    filters both sides to those products. Returns
    (table, window_label, partial, n_days). The table is sorted by
    Inventory Units descending and is shown with st.dataframe so a column
    header click sorts it largest to smallest and back.
    """
    win, n_days, window_label, partial = _inv_window(sales, month_key)
    if inv is None or inv.empty:
        return pd.DataFrame(), window_label, partial, n_days
    inv_f = inv if not product_names else inv[inv["SKU_Name"].isin(product_names)]
    stock = inv_f.groupby("City", as_index=False).agg(Inv_Units=("Units", "sum"))
    if not win.empty:
        w = win if not product_names else win[win["SKU_Name"].isin(product_names)]
        sold = w.groupby("City", as_index=False).agg(Units_Sold=("Units", "sum"))
    else:
        sold = pd.DataFrame(columns=["City", "Units_Sold"])
    out = stock.merge(sold, on="City", how="outer")
    tbl = _add_drr_doh(out, n_days, "City").rename(columns={"City": "Region"})
    tbl = tbl.rename(columns={"Units Sold": "Units Sold (window)"})
    return (
        tbl.sort_values("Inventory Units", ascending=False).reset_index(drop=True),
        window_label, partial, n_days,
    )


def region_product_table(sales, inv, month_key, region, product_names=None):
    """Product-wise rows for one Region (City): Product, Units Sold,
    Inventory Units, DRR (est.), DOH (est.), Remark. Same month window
    as region_inv_table()."""
    win, n_days, _, _ = _inv_window(sales, month_key)
    if inv is None or inv.empty:
        return pd.DataFrame()
    inv_f = inv[inv["City"] == region]
    if product_names:
        inv_f = inv_f[inv_f["SKU_Name"].isin(product_names)]
    stock = inv_f.groupby("SKU_Name", as_index=False).agg(Inv_Units=("Units", "sum"))
    if not win.empty:
        w = win[win["City"] == region]
        if product_names:
            w = w[w["SKU_Name"].isin(product_names)]
        sold = w.groupby("SKU_Name", as_index=False).agg(Units_Sold=("Units", "sum"))
    else:
        sold = pd.DataFrame(columns=["SKU_Name", "Units_Sold"])
    out = stock.merge(sold, on="SKU_Name", how="outer")
    tbl = _add_drr_doh(out, n_days, "SKU_Name").rename(columns={"SKU_Name": "Product"})
    return tbl.sort_values("Inventory Units", ascending=False).reset_index(drop=True)


def product_region_table(sales, inv, month_key, product_name):
    """Region-wise rows for one product (by SKU name): Region, Units Sold,
    Inventory Units, DRR (est.), DOH (est.), Remark. Same month window
    as region_inv_table()."""
    win, n_days, _, _ = _inv_window(sales, month_key)
    if inv is None or inv.empty:
        return pd.DataFrame()
    inv_f = inv[inv["SKU_Name"] == product_name]
    stock = inv_f.groupby("City", as_index=False).agg(Inv_Units=("Units", "sum"))
    if not win.empty:
        w = win[win["SKU_Name"] == product_name]
        sold = w.groupby("City", as_index=False).agg(Units_Sold=("Units", "sum"))
    else:
        sold = pd.DataFrame(columns=["City", "Units_Sold"])
    out = stock.merge(sold, on="City", how="outer")
    tbl = _add_drr_doh(out, n_days, "City").rename(columns={"City": "Region"})
    return tbl.sort_values("Inventory Units", ascending=False).reset_index(drop=True)


def product_inv_summary(ads, sales, inv, month_key, product_names=None):
    """One row per product for the selected month: ad metrics from
    product-level ads (ProductID = SKU Number), overall GMV/units from
    the month's full-days sales, inventory from the snapshot, DRR (est.),
    DOH (est.), Remark.

    Ad rows with no month (unassigned period totals) are excluded — they
    carry no MonthKey. Overall orders cannot be derived (the sales file
    has no Order Id), so Ad Orders and Units Sold are shown instead and
    no overall-orders number is invented. Products with ads but no sales
    show overall 0 with a note; products with sales but no ads show ad
    metrics as "—". Returns (table, caption) — the caption says whether
    any unassigned ad rows were left out and that overall orders cannot
    be derived.
    """
    win, n_days, _, _ = _inv_window(sales, month_key)
    products = {}  # sku code -> {"name": ..., "category": ...}
    if inv is not None and not inv.empty:
        for r in inv.drop_duplicates("SKU_Code").itertuples():
            products[r.SKU_Code] = {"name": r.SKU_Name, "category": r.SKU_Sub_Category}
    if sales is not None and not sales.empty:
        for r in sales.drop_duplicates("SKU_Number").itertuples():
            products.setdefault(
                r.SKU_Number, {"name": r.SKU_Name, "category": r.SKU_Sub_Category}
            )
    unassigned_ads = 0
    if ads is not None and not ads.empty:
        pa = ads[ads["Level"] == "product"]
        unassigned_ads = int(pa["MonthKey"].isna().sum())
        if month_key is not None:
            pa = pa[pa["MonthKey"] == int(month_key)]
            for r in pa.drop_duplicates("ProductID").itertuples():
                products.setdefault(
                    r.ProductID, {"name": r.ProductName, "category": r.Category}
                )
    if product_names:
        products = {k: v for k, v in products.items() if v["name"] in product_names}
    if not win.empty:
        sagg = (
            win.groupby("SKU_Number")
            .agg(Units_Sold=("Units", "sum"), GMV=("GMV", "sum"))
            .reset_index()
        )
    else:
        sagg = pd.DataFrame(columns=["SKU_Number", "Units_Sold", "GMV"])
    if ads is not None and not ads.empty and month_key is not None:
        pa = ads[
            (ads["Level"] == "product") & (ads["MonthKey"] == int(month_key))
        ]
        aagg = aggregate_ads(pa, ["ProductID", "ProductName"]) if not pa.empty else pd.DataFrame()
    else:
        aagg = pd.DataFrame()
    if inv is not None and not inv.empty:
        iagg = inv.groupby("SKU_Code").agg(Inv_Units=("Units", "sum")).reset_index()
    else:
        iagg = pd.DataFrame(columns=["SKU_Code", "Inv_Units"])
    rows = []
    for code, meta in products.items():
        srow = sagg[sagg["SKU_Number"] == code]
        units = float(srow["Units_Sold"].iloc[0]) if not srow.empty else 0.0
        gmv = float(srow["GMV"].iloc[0]) if not srow.empty else 0.0
        arow = aagg[aagg["ProductID"] == code] if not aagg.empty else pd.DataFrame()
        has_ads = not arow.empty
        if has_ads:
            a = arow.iloc[0]
            spend = float(a["Spend"])
            ad_sales = float(a["Revenue"])
            roas = round(float(a["ROAS"]), 2)
            cpc = round(float(a["CPC"]), 2)
            clicks = int(a["Clicks"])
            acos = round(float(a["ACOS"]), 2)
            ad_orders = int(a["Orders"])
        else:
            spend = ad_sales = None
            roas = cpc = clicks = acos = ad_orders = DASH
        tacos = round(spend / gmv * 100, 2) if spend is not None and gmv > 0 else DASH
        irow = iagg[iagg["SKU_Code"] == code]
        inv_units = float(irow["Inv_Units"].iloc[0]) if not irow.empty else 0.0
        drr, doh, remark = _drr_doh_remark(units, inv_units, n_days)
        note = "No overall sales rows in this month" if has_ads and gmv == 0 else ""
        rows.append({
            "Product": meta["name"],
            "Category": meta["category"],
            "Spend": round(spend, 2) if spend is not None else DASH,
            "Ad Sales": round(ad_sales, 2) if ad_sales is not None else DASH,
            "ROAS": roas,
            "CPC": cpc,
            "Clicks": clicks,
            "ACOS": acos,
            "Ad Orders": ad_orders,
            "Total Sales": round(gmv, 2),
            "Units Sold": int(units),
            "TACOS": tacos,
            "Inventory Units": int(inv_units),
            "DRR (est.)": round(drr, 2),
            "DOH (est.)": round(doh, 1) if pd.notna(doh) else DASH,
            "Remark": remark,
            "Note": note,
        })
    cols = [
        "Product", "Category", "Spend", "Ad Sales", "ROAS", "CPC", "Clicks",
        "ACOS", "Ad Orders", "Total Sales", "Units Sold", "TACOS",
        "Inventory Units", "DRR (est.)", "DOH (est.)", "Remark", "Note",
    ]
    tbl = pd.DataFrame(rows, columns=cols)
    if not tbl.empty:
        tbl = tbl.sort_values("Total Sales", ascending=False).reset_index(drop=True)
    caption = (
        "Total Sales is overall GMV from the sales file for this month's full "
        "days. Overall orders cannot be derived — the sales file has no Order "
        "Id — so Ad Orders and Units Sold are shown instead; no overall-orders "
        "number is invented."
    )
    if unassigned_ads:
        caption = (
            f"Ad rows with no month assigned (period totals) are excluded from "
            f"this month's summary ({unassigned_ads} product-level row(s)). "
            + caption
        )
    return tbl, caption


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
# Voice assistant — rule-based Q&A context (no API key, no LLM)
# --------------------------------------------------------------------------
QA_SUGGESTED = [
    "Which month had the best ROAS, and why?",
    "Which campaign spent the most this month?",
    "Which product has the best DRR?",
    "Which products have less than 30 days of cover?",
    "Which region has the lowest DOH?",
    "Do weekends sell more than weekdays?",
    "What is our overall ROAS?",
    "Which keywords spent money but got zero orders?",
]


def _qa_short_name(name):
    """Short display name: base before "|" + pack size as 250g / 1Kg.

    "Marvel Premium Tea | ... Chai Patti 250.0 GRAM" -> "Premium Tea 250g".
    The full SKU name stays in "name"; "short" is only for matching and
    display in voice answers.
    """
    s = str(name or "")
    base = s.split("|")[0].strip()
    base = re.sub(r"(?i)^marvel\s+", "", base).strip()
    base = re.sub(r"(?i)^tea\s+", "", base).strip()
    if "combo" in s.lower() and "combo" not in base.lower():
        base = base + " Combo"
    m = re.search(r"(?i)(\d+(?:\.\d+)?)\s*(gram|kilogram)\b", s)
    if m:
        val = float(m.group(1))
        val = int(val) if val == int(val) else val
        unit = "g" if m.group(2).lower().startswith("gram") else "Kg"
        # Strip the pack from the base first: "Organic Green Tea 100.0 GRAM"
        # must become "Organic Green Tea 100g", not "... 100.0 GRAM 100g".
        base = re.sub(r"(?i)\s*\d+(?:\.\d+)?\s*(gram|kilogram)\b", "", base).strip()
        return f"{base} {val}{unit}".strip()
    return base


def _qa_num(x):
    """float or None (NaN-safe) for a JSON context value."""
    try:
        v = float(x)
    except (TypeError, ValueError):
        return None
    if pd.isna(v):
        return None
    return round(v, 2)


def _qa_int(x):
    """int or 0 (NaN-safe) for a JSON context value."""
    try:
        v = float(x)
    except (TypeError, ValueError):
        return 0
    if pd.isna(v):
        return 0
    return int(v)


def _qa_safe(x, default=0):
    """float or default for merged/grouped values that may be NaN."""
    try:
        v = float(x)
    except (TypeError, ValueError):
        return default
    if pd.isna(v):
        return default
    return v


def _qa_totals(df):
    """Summed ad metrics + ratios recomputed from totals (never file ratios)."""
    t = totals_dict(df)
    if df is None or df.empty:
        row = {c: 0 for c in METRIC_COLS}
    else:
        row = add_metrics(pd.DataFrame([t])).iloc[0].to_dict()
    return {
        "spend": _qa_num(row.get("Spend")),
        "revenue": _qa_num(row.get("Revenue")),
        "orders": _qa_int(row.get("Orders")),
        "impressions": _qa_int(row.get("Impressions")),
        "clicks": _qa_int(row.get("Clicks")),
        "atc": _qa_int(row.get("Atc")),
        "same_skus": _qa_int(row.get("Same_skus")),
        "other_skus": _qa_int(row.get("Other_skus")),
        "halo_pct": _qa_num(row.get("Halo%")),
        "roas": _qa_num(row.get("ROAS")),
        "acos": _qa_num(row.get("ACOS")),
        "cpc": _qa_num(row.get("CPC")),
        "cpm": _qa_num(row.get("CPM")),
        "ctr": _qa_num(row.get("CTR")),
        "cvr": _qa_num(row.get("CVR")),
        "aov": _qa_num(row.get("AOV")),
    }


def _qa_growth_rows(ads, level, group_cols, name_col, latest_key, prev_key,
                   short_map=None, short_key=None):
    """Revenue change, latest month vs previous month, per entity.

    Only entities with rows in both months have a change to rank.
    Returns [{name, cur, prev, delta, delta_pct}] sorted by delta desc.
    When a short_map is given (product level: ProductID -> short name from
    the sales SKU names), rows also carry "short" for voice answers.
    """
    if ads is None or ads.empty or latest_key is None or prev_key is None:
        return []
    if level == "category":
        sub = category_level_ads(ads)
    else:
        sub = ads[ads["Level"] == level]
    if sub.empty:
        return []
    agg = aggregate_ads(sub, ["MonthKey"] + group_cols)
    cur = agg[agg["MonthKey"] == int(latest_key)]
    prev = agg[agg["MonthKey"] == int(prev_key)]
    if cur.empty or prev.empty:
        return []
    m = cur.merge(prev, on=group_cols, suffixes=("_cur", "_prev"))
    rows = []
    for r in m.itertuples():
        cur_r = _qa_num(getattr(r, "Revenue_cur", None))
        prev_r = _qa_num(getattr(r, "Revenue_prev", None))
        if cur_r is None or prev_r is None:
            continue
        delta = round(cur_r - prev_r, 2)
        pct = round(delta / prev_r * 100, 1) if prev_r else None
        rows.append({
            "name": str(getattr(r, name_col)),
            "short": (short_map.get(str(getattr(r, short_key)), "")
                      or _qa_short_name(getattr(r, name_col)))
                     if short_map is not None and short_key is not None
                     else None,
            "cur": cur_r, "prev": prev_r, "delta": delta, "delta_pct": pct,
        })
    rows.sort(key=lambda x: x["delta"], reverse=True)
    return rows[:30]


def build_qa_context(ads, sales, inv, ads_h, sources=None, overlap_log=None):
    """JSON-safe context for the rule-based voice assistant.

    Everything the JS intents need, computed from the uploaded frames:
    overall totals, months, campaigns, products, categories, keywords,
    cities, daily/weekly/weekday sales, inventory DRR/DOH, regions and
    data checks. Empty inputs give empty structures, never an exception.
    All ratios are recomputed from summed totals; nothing is taken from
    the files' per-row ratio columns.
    """
    ctx = {
        "has_ads": bool(ads is not None and not ads.empty),
        "has_sales": bool(sales is not None and not sales.empty),
        "has_inv": bool(inv is not None and not inv.empty),
        "daily_ad_note": (
            "Your ad files are monthly (Duration) or period totals, so "
            "daily or weekly ad values would have to be invented — the "
            "app never invents them. Upload an ad file with daily dates "
            "to answer daily or weekly ad questions."
        ),
        "overall": _qa_totals(ads_h if ads_h is not None else pd.DataFrame()),
        "months": [], "months_note": "",
        "campaigns": [], "campaigns_month": [],
        "products": [], "products_month": [],
        "categories": [], "categories_month": [],
        "keywords": [], "keywords_month": [],
        "match_types": {}, "match_types_month": {},
        "zero_sale": {"keywords": {"spend": 0, "rows": 0, "top": []},
                      "products": {"spend": 0, "rows": 0, "top": []},
                      "campaigns": {"spend": 0, "rows": 0, "top": []}},
        "cities": [], "cities_month": [],
        "daily": [], "weeks": [], "weekdays": [],
        "weekend_vs_weekday": {"weekend": {}, "weekday": {}},
        "avg_daily": {}, "seven_vs_seven": None, "seven_note": "",
        "last30": {}, "prev30": {},
        "inventory_products": [], "inventory_top_city": [],
        "regions": [], "regions_30d": [], "inv_pc": [],
        "overall_cover_days": None,
        "stockouts": {"cities_zero_inv_with_sales": [], "products_zero_inv": [],
                      "cities_no_sales_with_inv": []},
        "growth": {"campaigns": [], "products": [], "categories": []},
        "checks": {"levels": [], "unrecognised": [], "overlap": []},
        "gaps": [], "ad_months_without_sales": [],
        "latest_month": None, "prev_month": None,
        "period": "No data uploaded", "as_of": None,
        "suggested": list(QA_SUGGESTED),
    }
    if ads is None:
        ads = pd.DataFrame()
    if ads_h is None:
        ads_h = pd.DataFrame()
    if sales is None:
        sales = pd.DataFrame()
    if inv is None:
        inv = pd.DataFrame()

    # ---- months ------------------------------------------------------------
    ad_keys = sorted(
        int(k) for k in ads_h["MonthKey"].dropna().unique()
    ) if not ads_h.empty and "MonthKey" in ads_h.columns else []
    sales_keys = sorted(
        int(k) for k in sales["MonthKey"].dropna().unique()
    ) if not sales.empty and "MonthKey" in sales.columns else []
    latest_key = ad_keys[-1] if ad_keys else None
    prev_key = prev_month_key(latest_key) if latest_key is not None else None
    latest_sales_key = sales_keys[-1] if sales_keys else None
    if latest_key is not None:
        ctx["latest_month"] = {"key": latest_key,
                               "label": month_label(latest_key // 100, latest_key % 100)}
    if prev_key is not None and prev_key in ad_keys:
        ctx["prev_month"] = {"key": prev_key,
                             "label": month_label(prev_key // 100, prev_key % 100)}
    elif prev_key is not None:
        ctx["prev_month"] = {"key": prev_key,
                             "label": month_label(prev_key // 100, prev_key % 100)}
    if ad_keys:
        ctx["period"] = ", ".join(
            month_label(k // 100, k % 100) for k in ad_keys)
    elif sales_keys:
        ctx["period"] = ", ".join(
            month_label(k // 100, k % 100) for k in sales_keys)
    elif not ads.empty or not sales.empty:
        ctx["period"] = "Period total"

    if not ads_h.empty and ad_keys:
        g = aggregate_ads(
            ads_h[ads_h["MonthKey"].notna()], ["MonthKey", "MonthLabel"])
        gmv_map = {}
        if not sales.empty:
            gs = (sales[sales["MonthKey"].notna()]
                  .groupby("MonthKey")
                  .agg(gmv=("GMV", "sum"), units=("Units", "sum")))
            gmv_map = {int(k): (_qa_num(v["gmv"]), _qa_num(v["units"]))
                       for k, v in gs.iterrows()}
        prev_m = None
        for r in g.sort_values("MonthKey").to_dict("records"):
            mk = int(r["MonthKey"])
            spend = _qa_num(r.get("Spend"))
            rev = _qa_num(r.get("Revenue"))
            gmv, units = gmv_map.get(mk, (None, None))
            m = {
                "key": mk, "label": str(r["MonthLabel"]),
                "spend": spend, "revenue": rev,
                "orders": _qa_int(r.get("Orders")),
                "impressions": _qa_int(r.get("Impressions")),
                "clicks": _qa_int(r.get("Clicks")),
                "roas": _qa_num(r.get("ROAS")), "acos": _qa_num(r.get("ACOS")),
                "cpc": _qa_num(r.get("CPC")), "cpm": _qa_num(r.get("CPM")),
                "ctr": _qa_num(r.get("CTR")),
                "gmv": gmv, "units": units,
                "tacos": round(spend / gmv * 100, 2) if spend and gmv else None,
                "troas": round(gmv / spend, 2) if spend and gmv else None,
                "spend_mom": None, "revenue_mom": None,
                "orders_mom": None, "roas_mom": None,
            }
            if prev_m is not None:
                for col, key in [("spend", "spend_mom"), ("revenue", "revenue_mom"),
                                 ("orders", "orders_mom"), ("roas", "roas_mom")]:
                    pv = prev_m.get(col)
                    cv = m.get(col)
                    if pv and cv is not None:
                        m[key] = round((cv - pv) / abs(pv) * 100, 1)
            ctx["months"].append(m)
            prev_m = m
    elif not ads.empty:
        ctx["months_note"] = (
            "No dated ad rows — assign a month to the dateless files in "
            "the sidebar to compare months."
        )
    # Overall GMV / units / TACOS / TROAS on the headline totals.
    if not sales.empty:
        gmv = _qa_num(sales["GMV"].sum())
        units = _qa_num(sales["Units"].sum())
        ctx["overall"]["gmv"] = gmv
        ctx["overall"]["units"] = units
        spend = ctx["overall"].get("spend")
        if spend and gmv:
            ctx["overall"]["tacos"] = round(spend / gmv * 100, 2)
            ctx["overall"]["troas"] = round(gmv / spend, 2)
        else:
            ctx["overall"]["tacos"] = None
            ctx["overall"]["troas"] = None
    else:
        ctx["overall"]["gmv"] = None
        ctx["overall"]["units"] = None
        ctx["overall"]["tacos"] = None
        ctx["overall"]["troas"] = None

    # ---- entity tables (all-time + latest/previous month) ------------------
    month_keys = [k for k in (latest_key, prev_key) if k is not None]

    def _camp_rows(df):
        rows = []
        for r in df.to_dict("records"):
            rows.append({
                "name": str(r.get("CampaignName", "")),
                "ad_type": str(r.get("AdType", "")),
                "status": str(r.get("Status", "")),
                "type": str(r.get("CampaignType", "")),
                "spend": _qa_num(r.get("Spend")),
                "revenue": _qa_num(r.get("Revenue")),
                "orders": _qa_int(r.get("Orders")),
                "roas": _qa_num(r.get("ROAS")),
                "acos": _qa_num(r.get("ACOS")),
                "cpc": _qa_num(r.get("CPC")),
                "cpm": _qa_num(r.get("CPM")),
                "ctr": _qa_num(r.get("CTR")),
                "impressions": _qa_int(r.get("Impressions")),
                "clicks": _qa_int(r.get("Clicks")),
                "atc": _qa_int(r.get("Atc")),
                "same": _qa_int(r.get("Same_skus")),
                "other": _qa_int(r.get("Other_skus")),
                "halo": _qa_num(r.get("Halo%")),
                "month_key": _qa_int(r.get("MonthKey")) or None,
                "month_label": str(r.get("MonthLabel", "")),
            })
        return rows

    if not ads.empty and "Level" in ads.columns:
        # Campaigns come from the winning level per (Ad Type, Month)
        # (headline_ads), so a Product-only upload still yields campaign
        # rows and a Campaign + Product upload never double-counts.
        camp = headline_ads(ads)
        if not camp.empty:
            agg = aggregate_ads(
                camp, ["AdType", "CampaignName", "CampaignType", "Status"])
            ctx["campaigns"] = _camp_rows(agg)
            agg_m = aggregate_ads(
                camp, ["MonthKey", "MonthLabel", "AdType", "CampaignName",
                       "CampaignType", "Status"])
            ctx["campaigns_month"] = _camp_rows(
                agg_m[agg_m["MonthKey"].isin(month_keys)]) if month_keys else []
            camp0 = agg[agg["Orders"] == 0]
            ctx["zero_sale"]["campaigns"] = {
                "spend": _qa_num(camp0["Spend"].sum()),
                "rows": int(len(camp0)),
                "top": [{"name": str(r.get("CampaignName", "")),
                         "spend": _qa_num(r.get("Spend"))}
                        for r in camp0.sort_values("Spend", ascending=False)
                        .head(5).to_dict("records")],
            }
        prod = ads[ads["Level"] == "product"]
        if not prod.empty:
            agg = aggregate_ads(
                prod, ["ProductID", "ProductName", "Category"])
            sales_by_sku = pd.DataFrame()
            sales_short = {}
            if not sales.empty:
                sales_by_sku = (sales.groupby("SKU_Number")
                                .agg(gmv=("GMV", "sum"), units=("Units", "sum"))
                                .reset_index())
                for _, sr in sales.drop_duplicates("SKU_Number").iterrows():
                    sales_short[str(sr["SKU_Number"])] = _qa_short_name(
                        sr.get("SKU_Name", ""))
            rows = []
            for r in agg.to_dict("records"):
                pid = str(r.get("ProductID", ""))
                srow = (sales_by_sku[sales_by_sku["SKU_Number"] == pid]
                        if not sales_by_sku.empty else pd.DataFrame())
                gmv = _qa_num(srow.iloc[0]["gmv"]) if not srow.empty else None
                units = _qa_num(srow.iloc[0]["units"]) if not srow.empty else None
                spend = _qa_num(r.get("Spend"))
                rows.append({
                    "name": str(r.get("ProductName", "")),
                    # Prefer the sales SKU name's short form: the ad name
                    # often has no pack size ("Premium Tea" for both the
                    # 250g and the 1Kg SKU), while the sales name does.
                    "short": sales_short.get(pid) or _qa_short_name(
                        r.get("ProductName", "")),
                    "id": pid,
                    "category": str(r.get("Category", "")),
                    "spend": spend, "revenue": _qa_num(r.get("Revenue")),
                    "orders": _qa_int(r.get("Orders")),
                    "roas": _qa_num(r.get("ROAS")),
                    "acos": _qa_num(r.get("ACOS")),
                    "cpc": _qa_num(r.get("CPC")),
                    "cpm": _qa_num(r.get("CPM")),
                    "ctr": _qa_num(r.get("CTR")),
                    "impressions": _qa_int(r.get("Impressions")),
                    "clicks": _qa_int(r.get("Clicks")),
                    "atc": _qa_int(r.get("Atc")),
                    "same": _qa_int(r.get("Same_skus")),
                    "other": _qa_int(r.get("Other_skus")),
                    "halo": _qa_num(r.get("Halo%")),
                    "gmv": gmv, "units": units,
                    "tacos": round(spend / gmv * 100, 2) if spend and gmv else None,
                })
            ctx["products"] = rows
            if month_keys:
                agg_m = aggregate_ads(
                    prod, ["MonthKey", "MonthLabel", "ProductID",
                           "ProductName", "Category"])
                mrows = []
                for r in agg_m[agg_m["MonthKey"].isin(month_keys)].to_dict("records"):
                    spend = _qa_num(r.get("Spend"))
                    mrows.append({
                        "name": str(r.get("ProductName", "")),
                        "short": sales_short.get(str(r.get("ProductID", ""))) or _qa_short_name(r.get("ProductName", "")),
                        "id": str(r.get("ProductID", "")),
                        "category": str(r.get("Category", "")),
                        "spend": spend, "revenue": _qa_num(r.get("Revenue")),
                        "orders": _qa_int(r.get("Orders")),
                        "roas": _qa_num(r.get("ROAS")),
                        "acos": _qa_num(r.get("ACOS")),
                        "cpc": _qa_num(r.get("CPC")),
                        "month_key": int(r["MonthKey"]),
                        "month_label": str(r.get("MonthLabel", "")),
                    })
                ctx["products_month"] = mrows
            prod0 = prod[prod["Orders"] == 0]
            ctx["zero_sale"]["products"] = {
                "spend": _qa_num(prod0["Spend"].sum()),
                "rows": int(len(prod0)),
                "top": [{"name": str(r.get("ProductName", "")),
                         "short": sales_short.get(str(r.get("ProductID", ""))) or _qa_short_name(r.get("ProductName", "")),
                         "spend": _qa_num(r.get("Spend"))}
                        for r in prod0.sort_values("Spend", ascending=False)
                        .head(5).to_dict("records")],
            }
        kw = ads[ads["Level"] == "keyword"]
        if not kw.empty:
            agg = aggregate_ads(
                kw, ["KeywordName", "KeywordMatchType", "CampaignName"])
            agg = agg.sort_values("Spend", ascending=False)
            rows = [{
                "kw": str(r.get("KeywordName", "")),
                "match": str(r.get("KeywordMatchType", "")),
                "campaign": str(r.get("CampaignName", "")),
                "spend": _qa_num(r.get("Spend")),
                "revenue": _qa_num(r.get("Revenue")),
                "orders": _qa_int(r.get("Orders")),
                "roas": _qa_num(r.get("ROAS")),
                "cpc": _qa_num(r.get("CPC")),
                "ctr": _qa_num(r.get("CTR")),
                "impressions": _qa_int(r.get("Impressions")),
                "clicks": _qa_int(r.get("Clicks")),
            } for r in agg.head(100).to_dict("records")]
            ctx["keywords"] = rows
            if month_keys:
                agg_m = aggregate_ads(
                    kw, ["MonthKey", "MonthLabel", "KeywordName",
                         "KeywordMatchType", "CampaignName"])
                agg_m = agg_m[agg_m["MonthKey"].isin(month_keys)]
                agg_m = agg_m.sort_values("Spend", ascending=False)
                mrows = [{
                    "kw": str(r.get("KeywordName", "")),
                    "match": str(r.get("KeywordMatchType", "")),
                    "campaign": str(r.get("CampaignName", "")),
                    "spend": _qa_num(r.get("Spend")),
                    "revenue": _qa_num(r.get("Revenue")),
                    "orders": _qa_int(r.get("Orders")),
                    "roas": _qa_num(r.get("ROAS")),
                    "cpc": _qa_num(r.get("CPC")),
                    "month_key": int(r["MonthKey"]),
                    "month_label": str(r.get("MonthLabel", "")),
                } for r in agg_m.head(100).to_dict("records")]
                ctx["keywords_month"] = mrows
            mt = aggregate_ads(kw, ["KeywordMatchType"])
            ctx["match_types"] = {}
            for r in mt.to_dict("records"):
                ctx["match_types"][str(r.get("KeywordMatchType", ""))] = _qa_totals(
                    pd.DataFrame([{c: r.get(c, 0) for c in METRIC_COLS}]))
            if month_keys and latest_key is not None:
                mt = aggregate_ads(
                    kw[kw["MonthKey"] == int(latest_key)], ["KeywordMatchType"])
                ctx["match_types_month"] = {}
                for r in mt.to_dict("records"):
                    ctx["match_types_month"][str(r.get("KeywordMatchType", ""))] = _qa_totals(
                        pd.DataFrame([{c: r.get(c, 0) for c in METRIC_COLS}]))
            kw0 = kw[kw["Orders"] == 0]
            ctx["zero_sale"]["keywords"] = {
                "spend": _qa_num(kw0["Spend"].sum()),
                "rows": int(len(kw0)),
                "top": [{"name": str(r.get("KeywordName", "")),
                         "match": str(r.get("KeywordMatchType", "")),
                         "spend": _qa_num(r.get("Spend"))}
                        for r in kw0.sort_values("Spend", ascending=False)
                        .head(5).to_dict("records")],
            }
        # ---- categories ----------------------------------------------------
        cat_ads = category_level_ads(ads)
        if not cat_ads.empty:
            agg = aggregate_ads(cat_ads, ["Category"])
            cat_sales = pd.DataFrame()
            if not sales.empty:
                cs = sales[sales["SKU_Sub_Category"] != ""]
                if not cs.empty:
                    cat_sales = (cs.groupby("SKU_Sub_Category")
                                 .agg(gmv=("GMV", "sum"), units=("Units", "sum"))
                                 .reset_index())
            rows = []
            for r in agg.to_dict("records"):
                cat = str(r.get("Category", ""))
                srow = (cat_sales[cat_sales["SKU_Sub_Category"] == cat]
                        if not cat_sales.empty else pd.DataFrame())
                gmv = _qa_num(srow.iloc[0]["gmv"]) if not srow.empty else None
                units = _qa_num(srow.iloc[0]["units"]) if not srow.empty else None
                spend = _qa_num(r.get("Spend"))
                n_prod = len({p["name"] for p in ctx["products"]
                              if p.get("category") == cat}) if ctx["products"] else 0
                rows.append({
                    "name": cat, "spend": spend,
                    "revenue": _qa_num(r.get("Revenue")),
                    "orders": _qa_int(r.get("Orders")),
                    "roas": _qa_num(r.get("ROAS")),
                    "acos": _qa_num(r.get("ACOS")),
                    "cpc": _qa_num(r.get("CPC")),
                    "gmv": gmv, "units": units,
                    "tacos": round(spend / gmv * 100, 2) if spend and gmv else None,
                    "troas": round(gmv / spend, 2) if spend and gmv else None,
                    "products": n_prod,
                })
            ctx["categories"] = rows
            if month_keys:
                agg_m = aggregate_ads(cat_ads, ["MonthKey", "MonthLabel", "Category"])
                cat_gmv_m = {}
                if not sales.empty:
                    cs = sales[sales["SKU_Sub_Category"] != ""]
                    if not cs.empty:
                        cg = cs.groupby(["MonthKey", "SKU_Sub_Category"])["GMV"].sum()
                        cat_gmv_m = {(int(k[0]), str(k[1])): _qa_num(v)
                                     for k, v in cg.items()}
                mrows = []
                for r in agg_m[agg_m["MonthKey"].isin(month_keys)].to_dict("records"):
                    spend = _qa_num(r.get("Spend"))
                    gmv = cat_gmv_m.get(
                        (int(r["MonthKey"]), str(r.get("Category", ""))))
                    mrows.append({
                        "name": str(r.get("Category", "")),
                        "spend": spend,
                        "revenue": _qa_num(r.get("Revenue")),
                        "orders": _qa_int(r.get("Orders")),
                        "roas": _qa_num(r.get("ROAS")),
                        "acos": _qa_num(r.get("ACOS")),
                        "gmv": gmv,
                        "tacos": round(spend / gmv * 100, 2) if spend and gmv else None,
                        "troas": round(gmv / spend, 2) if spend and gmv else None,
                        "month_key": int(r["MonthKey"]),
                        "month_label": str(r.get("MonthLabel", "")),
                    })
                ctx["categories_month"] = mrows
        # ---- cities ---------------------------------------------------------
        city = ads[ads["Level"] == "city"]
        sales_by_city = pd.DataFrame()
        if not sales.empty:
            sales_by_city = (sales.groupby("City")
                             .agg(gmv=("GMV", "sum"), units=("Units", "sum"))
                             .reset_index())
        city_rows = {}
        if not city.empty:
            agg = aggregate_ads(city, ["City"])
            for r in agg.to_dict("records"):
                c = str(r.get("City", ""))
                city_rows[c] = {
                    "city": c, "spend": _qa_num(r.get("Spend")),
                    "revenue": _qa_num(r.get("Revenue")),
                    "orders": _qa_int(r.get("Orders")),
                    "roas": _qa_num(r.get("ROAS")),
                    "acos": _qa_num(r.get("ACOS")),
                    "gmv": None, "units": None, "aov": None,
                }
        if not sales_by_city.empty:
            for r in sales_by_city.to_dict("records"):
                c = str(r.get("City", ""))
                gmv = _qa_num(r.get("gmv"))
                units = _qa_num(r.get("units"))
                row = city_rows.get(c, {"city": c, "spend": None, "revenue": None,
                                        "orders": None, "roas": None, "acos": None})
                row["gmv"] = gmv
                row["units"] = units
                row["aov"] = round(gmv / units, 2) if gmv and units else None
                city_rows[c] = row
        ctx["cities"] = sorted(city_rows.values(),
                               key=lambda x: x.get("gmv") or 0, reverse=True)
        if month_keys and not city.empty:
            agg_m = aggregate_ads(city, ["MonthKey", "MonthLabel", "City"])
            ctx["cities_month"] = [{
                "city": str(r.get("City", "")),
                "spend": _qa_num(r.get("Spend")),
                "revenue": _qa_num(r.get("Revenue")),
                "orders": _qa_int(r.get("Orders")),
                "roas": _qa_num(r.get("ROAS")),
                "month_key": int(r["MonthKey"]),
                "month_label": str(r.get("MonthLabel", "")),
            } for r in agg_m[agg_m["MonthKey"].isin(month_keys)].to_dict("records")]

    # ---- daily / weekly / weekday sales ------------------------------------
    if not sales.empty and "Date" in sales.columns:
        d = (sales.dropna(subset=["Date"])
             .groupby("Date")
             .agg(units=("Units", "sum"), gmv=("GMV", "sum"))
             .reset_index().sort_values("Date"))
        if not d.empty:
            ctx["as_of"] = str(pd.to_datetime(d["Date"].iloc[-1]).date())
            daily = []
            for r in d.tail(400).to_dict("records"):
                dt = pd.to_datetime(r["Date"])
                units = _qa_num(r.get("units"))
                gmv = _qa_num(r.get("gmv"))
                daily.append({
                    "date": str(dt.date()),
                    "units": units, "gmv": gmv,
                    "aov": round(gmv / units, 2) if gmv and units else None,
                    "wd": dt.strftime("%a"),
                })
            ctx["daily"] = daily
            # Flag the trailing partial day (if any): weekly, weekday,
            # weekend and day-over-day answers use full days only, so a
            # partial day can never be the "biggest drop" or skew a weekday.
            _, full_s, _, _ = sales_window(sales)
            full_dates = set(
                full_s["Date"].dt.date.astype(str)) if not full_s.empty else set()
            for x in daily:
                x["full"] = x["date"] in full_dates
            full_daily = [x for x in daily if x["full"]]
            d_full = d[d["Date"].dt.date.astype(str).isin(full_dates)]
            d2 = d_full.copy()
            d2["week"] = (d2["Date"].dt.day - 1) // 7 + 1
            weeks = []
            for (y, m, w), grp in d2.groupby([d2["Date"].dt.year,
                                              d2["Date"].dt.month, "week"]):
                units = _qa_num(grp["units"].sum())
                gmv = _qa_num(grp["gmv"].sum())
                d0, d1 = grp["Date"].min(), grp["Date"].max()
                weeks.append({
                    "label": f"{month_label(y, m)} Week {int(w)} "
                             f"({d0.day}–{d1.day} {MONTH_ABBR[int(m)]})",
                    "month": month_label(y, m),
                    "units": units, "gmv": gmv,
                    "aov": round(gmv / units, 2) if gmv and units else None,
                })
            ctx["weeks"] = weeks
            wd_order = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
            wd_rows = []
            for wd in wd_order:
                sub = [x for x in full_daily if x["wd"] == wd]
                if not sub:
                    continue
                units = sum(x["units"] or 0 for x in sub)
                gmv = sum(x["gmv"] or 0 for x in sub)
                wd_rows.append({
                    "wd": wd, "units": _qa_num(units), "gmv": _qa_num(gmv),
                    "aov": round(gmv / units, 2) if units else None,
                    "days": len(sub),
                })
            ctx["weekdays"] = wd_rows
            we = [x for x in full_daily if x["wd"] in ("Sat", "Sun")]
            wk = [x for x in full_daily if x["wd"] not in ("Sat", "Sun")]
            for key, sub in [("weekend", we), ("weekday", wk)]:
                units = sum(x["units"] or 0 for x in sub)
                gmv = sum(x["gmv"] or 0 for x in sub)
                ctx["weekend_vs_weekday"][key] = {
                    "units": _qa_num(units), "gmv": _qa_num(gmv),
                    "aov": round(gmv / units, 2) if units else None,
                    "days": len(sub),
                }
            # Averages over the latest month's full days.
            if latest_sales_key is not None:
                _, full_m, label_m, _ = sales_window_for_month(sales, latest_sales_key)
            else:
                _, full_m, label_m, _ = sales_window(sales)
            if not full_m.empty:
                ctx["avg_daily"] = {
                    "units": round(float(full_m["Units"].mean()), 1),
                    "gmv": round(float(full_m["GMV"].mean()), 0),
                    "days": int(len(full_m)), "label": label_m,
                }
            dg = daily_growth_summary(sales)
            if dg.get("seven_vs_seven"):
                s7 = dg["seven_vs_seven"]
                ctx["seven_vs_seven"] = {
                    "label": s7["label"],
                    "last7_units": _qa_num(s7["last7_units"]),
                    "prev7_units": _qa_num(s7["prev7_units"]),
                    "last7_gmv": _qa_num(s7["last7_gmv"]),
                    "prev7_gmv": _qa_num(s7["prev7_gmv"]),
                }
            else:
                ctx["seven_note"] = dg.get("seven_vs_seven_note", "")
            # Last 30 days vs previous 30 days (sales, exact daily totals).
            end = pd.to_datetime(d["Date"].max())
            last = d[d["Date"] > end - pd.Timedelta(days=30)]
            prev = d[(d["Date"] <= end - pd.Timedelta(days=30))
                     & (d["Date"] > end - pd.Timedelta(days=60))]
            ctx["last30"] = {
                "label": f"{(end - pd.Timedelta(days=29)).date()} to {end.date()}",
                "units": _qa_num(last["units"].sum()),
                "gmv": _qa_num(last["gmv"].sum()),
            }
            if not prev.empty:
                ctx["prev30"] = {
                    "label": f"{(end - pd.Timedelta(days=59)).date()} to "
                             f"{(end - pd.Timedelta(days=30)).date()}",
                    "units": _qa_num(prev["units"].sum()),
                    "gmv": _qa_num(prev["gmv"].sum()),
                }

    # ---- inventory -----------------------------------------------------------
    if not inv.empty and not sales.empty:
        inv_tbl, _, _, _ = inv_overview(sales, inv, month_key=latest_sales_key)
        if not inv_tbl.empty:
            rows = []
            for r in inv_tbl.to_dict("records"):
                rows.append({
                    "name": str(r.get("SKU Name", "")),
                    "short": _qa_short_name(r.get("SKU Name", "")),
                    "category": str(r.get("Category", "")),
                    "inv_units": _qa_int(r.get("Inventory Units")),
                    "units_sold": _qa_int(r.get("Units Sold (window)")),
                    "gmv": _qa_num(r.get("GMV (window)")),
                    "drr": _qa_num(r.get("DRR (est.)")),
                    "doh": _qa_num(r.get("DOH (est.)")),
                    "remark": str(r.get("Status", "")),
                })
            ctx["inventory_products"] = rows
            if latest_sales_key is not None:
                _, full_w, _, _ = sales_window_for_month(sales, latest_sales_key)
            else:
                _, full_w, _, _ = sales_window(sales)
            n_days = len(full_w)
            total_sold = sum(r["units_sold"] for r in rows)
            total_inv = sum(r["inv_units"] for r in rows)
            if n_days and total_sold:
                ctx["overall_cover_days"] = round(
                    total_inv / (total_sold / n_days), 1)
            top = (inv.groupby(["SKU_Name", "City"])["Units"].sum()
                   .reset_index().sort_values("Units", ascending=False))
            seen = set()
            for r in top.to_dict("records"):
                name = str(r.get("SKU_Name", ""))
                if name in seen:
                    continue
                seen.add(name)
                ctx["inventory_top_city"].append({
                    "product": name, "short": _qa_short_name(name),
                    "city": str(r.get("City", "")),
                    "units": _qa_int(r.get("Units")),
                })
        # Regions: full-days sales window (latest month, else all) + snapshot.
        if latest_sales_key is not None:
            win, n_days, _, _ = _inv_window(sales, latest_sales_key)
        else:
            _, full_all, _, _ = sales_window(sales)
            win = (sales[sales["Date"].isin(full_all["Date"])]
                   if not full_all.empty else pd.DataFrame())
            n_days = len(full_all)

        def _region_rows(win_sales, days):
            out_rows = []
            stock = inv.groupby("City", as_index=False).agg(
                inv_units=("Units", "sum"))
            if win_sales is not None and not win_sales.empty:
                sold = win_sales.groupby("City", as_index=False).agg(
                    units_sold=("Units", "sum"), gmv=("GMV", "sum"))
            else:
                sold = pd.DataFrame(columns=["City", "units_sold", "gmv"])
            merged = stock.merge(sold, on="City", how="outer")
            for r in merged.to_dict("records"):
                us = _qa_int(_qa_safe(r.get("units_sold")))
                iu = _qa_int(_qa_safe(r.get("inv_units")))
                gmv = _qa_num(r.get("gmv"))
                drr, doh, remark = _drr_doh_remark(us, iu, days)
                out_rows.append({
                    "region": str(r.get("City", "")),
                    "units_sold": us, "gmv": gmv, "inv_units": iu,
                    "drr": round(drr, 2),
                    "doh": round(doh, 1) if pd.notna(doh) else None,
                    "remark": remark,
                })
            out_rows.sort(key=lambda x: x["inv_units"], reverse=True)
            return out_rows

        ctx["regions"] = _region_rows(win, n_days)
        # Last 30 days of the sales window (full days only).
        if not sales.empty and "Date" in sales.columns:
            _, full_all2, _, _ = sales_window(sales)
            if not full_all2.empty:
                cutoff = full_all2["Date"].max() - pd.Timedelta(days=29)
                full30 = full_all2[full_all2["Date"] >= cutoff]
                win30 = sales[sales["Date"].isin(full30["Date"])]
                ctx["regions_30d"] = _region_rows(win30, len(full30))
        # Product x city (compact keys) for run-out and risk questions.
        stock_pc = inv.groupby(["SKU_Name", "City"], as_index=False).agg(
            inv_units=("Units", "sum"))
        if win is not None and not win.empty:
            sold_pc = win.groupby(["SKU_Name", "City"], as_index=False).agg(
                units_sold=("Units", "sum"))
        else:
            sold_pc = pd.DataFrame(columns=["SKU_Name", "City", "units_sold"])
        merged_pc = stock_pc.merge(sold_pc, on=["SKU_Name", "City"], how="outer")
        pc_rows = []
        for r in merged_pc.to_dict("records"):
            us = _qa_int(_qa_safe(r.get("units_sold")))
            iu = _qa_int(_qa_safe(r.get("inv_units")))
            if iu <= 0 and us <= 0:
                continue
            drr, doh, remark = _drr_doh_remark(us, iu, n_days)
            pc_rows.append({
                "p": str(r.get("SKU_Name", "")),
                "ps": _qa_short_name(r.get("SKU_Name", "")),
                "r": str(r.get("City", "")),
                "s": us, "i": iu, "d": round(drr, 2),
                "h": round(doh, 1) if pd.notna(doh) else None, "k": remark,
            })
        ctx["inv_pc"] = pc_rows[:1000]
        # Stock-out evidence.
        win_cities = set(win["City"].unique()) if win is not None and not win.empty else set()
        inv_by_city = inv.groupby("City")["Units"].sum()
        ctx["stockouts"]["cities_zero_inv_with_sales"] = sorted(
            c for c in win_cities if _qa_safe(inv_by_city.get(c, 0)) <= 0)
        inv_by_prod = inv.groupby("SKU_Name")["Units"].sum()
        ctx["stockouts"]["products_zero_inv"] = sorted(
            str(p) for p, u in inv_by_prod.items() if u <= 0)
        ctx["stockouts"]["cities_no_sales_with_inv"] = sorted(
            str(c) for c, u in inv_by_city.items()
            if u > 0 and c not in win_cities)

    # ---- growth / drivers ----------------------------------------------------
    if latest_key is not None and prev_key is not None:
        prod_short = {}
        if not sales.empty:
            for _, sr in sales.drop_duplicates("SKU_Number").iterrows():
                prod_short[str(sr["SKU_Number"])] = _qa_short_name(
                    sr.get("SKU_Name", ""))
        ctx["growth"]["campaigns"] = _qa_growth_rows(
            ads, "campaign", ["CampaignName"], "CampaignName",
            latest_key, prev_key)
        ctx["growth"]["products"] = _qa_growth_rows(
            ads, "product", ["ProductID", "ProductName"], "ProductName",
            latest_key, prev_key, short_map=prod_short, short_key="ProductID")
        ctx["growth"]["categories"] = _qa_growth_rows(
            ads, "category", ["Category"], "Category",
            latest_key, prev_key)

    # ---- data checks -----------------------------------------------------------
    if not ads.empty and "AdType" in ads.columns:
        for ad in sorted(ads["AdType"].unique()):
            for level in ("campaign", "product", "category", "keyword", "city"):
                sub = ads[(ads["AdType"] == ad) & (ads["Level"] == level)]
                t = totals_dict(sub)
                ctx["checks"]["levels"].append({
                    "ad_type": str(ad), "level": level,
                    "rows": int(len(sub)),
                    "spend": _qa_num(t["Spend"]),
                    "revenue": _qa_num(t["Revenue"]),
                    "orders": _qa_int(t["Orders"]),
                })
    if sources:
        ctx["checks"]["unrecognised"] = sorted({
            str(s[0]) for s in sources if "skipped" in str(s[2]).lower()})
    if overlap_log:
        for o in overlap_log:
            ctx["checks"]["overlap"].append({
                "ad_type": o.get("Ad Type"),
                "month": o.get("Month"),
                "rows_dropped": _qa_int(o.get("Report rows dropped")),
                "spend_dropped": _qa_num(o.get("Report spend dropped (₹)")),
                "revenue_dropped": _qa_num(o.get("Report revenue dropped (₹)")),
            })
    # Months with no data between the first and last dated month.
    all_keys = sorted(set(ad_keys) | set(sales_keys))
    if len(all_keys) >= 2:
        cur = pd.Timestamp(all_keys[0] // 100, all_keys[0] % 100, 1)
        end = pd.Timestamp(all_keys[-1] // 100, all_keys[-1] % 100, 1)
        keyset = set(all_keys)
        while cur <= end:
            k = cur.year * 100 + cur.month
            if k not in keyset:
                ctx["gaps"].append(month_label(cur.year, cur.month))
            cur += pd.offsets.MonthBegin(1)
    ctx["ad_months_without_sales"] = [
        month_label(k // 100, k % 100)
        for k in ad_keys if k not in set(sales_keys)]
    return ctx


QA_JS = r"""
// ---------- formatting ----------
function inr(n){ if(n===null||n===undefined||isNaN(n)) return '—'; return '₹' + Math.round(n).toLocaleString('en-IN'); }
function num(n){ if(n===null||n===undefined||isNaN(n)) return '—'; return Math.round(n).toLocaleString('en-IN'); }
function f2(n){ if(n===null||n===undefined||isNaN(n)) return '—'; return Number(n).toFixed(2); }
function pc(n){ if(n===null||n===undefined||isNaN(n)) return '—'; return Number(n).toFixed(2) + '%'; }
function rx(n){ if(n===null||n===undefined||isNaN(n)) return '—'; return Number(n).toFixed(2) + 'x'; }
function dp(p){ if(p===null||p===undefined||isNaN(p)) return '—'; return (p>=0?'+':'−') + Math.abs(p).toFixed(1) + '%'; }
function esc(s){ return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
function pctChg(cur, prev){ if(cur===null||prev===null||!prev) return null; return (cur-prev)/Math.abs(prev)*100; }
function valOf(r, m){
  var v = r[m];
  if(v !== null && v !== undefined) return v;
  if(m === 'aov' && r.revenue && r.orders) return r.revenue / r.orders;
  if(m === 'tacos' && r.spend && r.gmv) return r.spend / r.gmv * 100;
  if(m === 'troas' && r.spend && r.gmv) return r.gmv / r.spend;
  return null;
}
function bestBy(rows, key, dir){
  var best = null;
  rows.forEach(function(r){ var v = valOf(r, key); if(v===null||v===undefined||isNaN(v)) return;
    if(!best || (dir==='max' ? v>valOf(best,key) : v<valOf(best,key))) best = r; });
  return best;
}
function topBy(rows, key, dir, n){
  return rows.filter(function(r){ var v = valOf(r,key); return v!==null&&v!==undefined&&!isNaN(v); })
    .sort(function(a,b){ var d = valOf(b,key)-valOf(a,key); return dir==='max'?d:-d; }).slice(0, n||3);
}
function metricLabel(m){
  return {spend:'spend', revenue:'revenue', orders:'orders', roas:'ROAS', acos:'ACOS', cpc:'CPC', cpm:'CPM', ctr:'CTR', cvr:'conversion rate', halo:'halo share', atc:'add-to-carts', aov:'AOV', gmv:'GMV', units:'units', impressions:'impressions', clicks:'clicks', drr:'DRR', doh:'DOH', tacos:'TACOS', troas:'TROAS'}[m] || m;
}
function metricVal(m, v){
  if(v===null||v===undefined) return '—';
  if(m==='spend'||m==='revenue'||m==='gmv') return inr(v);
  if(m==='roas'||m==='troas') return rx(v);
  if(m==='acos'||m==='ctr'||m==='cvr'||m==='halo'||m==='tacos') return pc(v);
  if(m==='cpc'||m==='cpm'||m==='aov') return inr(v);
  if(m==='drr'||m==='doh') return f2(v);
  return num(v);
}
var METRIC_WORDS = [
  ['tacos', /\btacos\b/], ['troas', /\btroas\b/], ['roas', /\broas\b/],
  ['acos', /\bacos\b/], ['cpc', /\bcpc\b/], ['cpm', /\bcpm\b/],
  ['ctr', /\bctr\b/], ['cvr', /conversion/], ['halo', /halo/],
  ['atc', /add[- ]to[- ]cart|\batc\b/], ['aov', /\baov\b|average order/],
  ['gmv', /\bgmv\b|overall sales|overall gmv/],
  ['units', /\bunits\b/], ['revenue', /revenue|earned|earning/],
  ['orders', /\border/], ['spend', /spend|spent|cost/],
  ['impressions', /impression/], ['clicks', /\bclick/],
  ['drr', /\bdrr\b/], ['doh', /\bdoh\b|days of cover|\bcover\b/]
];
function detectMetric(q){
  for(var i=0;i<METRIC_WORDS.length;i++){ if(METRIC_WORDS[i][1].test(q)) return METRIC_WORDS[i][0]; }
  return null;
}
function dirFor(q, metric){
  if(/lowest|smallest|least|cheapest/.test(q)) return 'min';
  if(/highest|biggest|largest|most|top|maximum/.test(q)) return 'max';
  if(/worst/.test(q)) return (metric==='acos'||metric==='cpc'||metric==='cpm'||metric==='tacos') ? 'max' : 'min';
  if(/best/.test(q)) return (metric==='acos'||metric==='cpc'||metric==='cpm'||metric==='tacos') ? 'min' : 'max';
  return 'max';
}
function latestMonthRows(rows){
  if(!CTX.latest_month || !rows) return [];
  return rows.filter(function(r){ return r.month_key === CTX.latest_month.key; });
}
function scopeRows(allRows, monthRows, q){
  if(/overall|all time|all-time|all data/.test(q)) return {rows: allRows, scope: 'across all loaded data'};
  var lm = latestMonthRows(monthRows);
  if(lm.length) return {rows: lm, scope: 'in ' + CTX.latest_month.label};
  return {rows: allRows, scope: 'across all loaded data'};
}
function nameOf(r){ return r.short || r.ps || r.name || r.kw || r.city || r.region || r.p || '—'; }
function entityLine(r, metric){
  var s = '<b>' + esc(nameOf(r)) + '</b> — ' + metricLabel(metric) + ' ' + metricVal(metric, valOf(r, metric));
  if(r.spend !== null && r.spend !== undefined && metric !== 'spend') s += ', spend ' + inr(r.spend);
  if(r.revenue !== null && r.revenue !== undefined && metric !== 'revenue') s += ', revenue ' + inr(r.revenue);
  if(r.roas !== null && r.roas !== undefined && metric !== 'roas') s += ', ROAS ' + rx(r.roas);
  return s;
}
function entityBest(entity, allRows, monthRows, q){
  var metric = detectMetric(q) || 'spend';
  var dir = dirFor(q, metric);
  var sc = scopeRows(allRows, monthRows, q);
  var best = bestBy(sc.rows, metric, dir);
  var used = metric;
  if(!best && metric !== 'revenue'){ best = bestBy(sc.rows, 'revenue', dir); if(best) used = 'revenue'; }
  if(!best && metric !== 'spend'){ best = bestBy(sc.rows, 'spend', dir); if(best) used = 'spend'; }
  // No ad metric at all (e.g. cities with only sales): fall back to GMV/units,
  // and say so in the answer instead of showing a blank metric.
  if(!best && metric === 'spend'){
    best = bestBy(sc.rows, 'gmv', dir);
    if(best) used = 'gmv';
    else { best = bestBy(sc.rows, 'units', dir); if(best) used = 'units'; }
  }
  if(!best) return 'No ' + entity + ' data with a ' + metricLabel(metric) + ' value in the loaded files.';
  var top = topBy(sc.rows, used, dir, 3);
  var sup = dir === 'max' ? 'Highest' : 'Lowest';
  var out = sup + ' ' + metricLabel(used) + ' ' + entity + ' ' + sc.scope + ': ' + entityLine(best, used) + '.';
  if(top.length > 1){
    out += '<br>Top ' + top.length + ':<br>' + top.map(function(r, i){ return (i+1) + '. ' + entityLine(r, used); }).join('<br>');
  }
  return out;
}
var MON_WORDS = {1:['jan','january'],2:['feb','february'],3:['mar','march'],4:['apr','april'],5:['may'],6:['jun','june'],7:['jul','july'],8:['aug','august'],9:['sep','sept','september'],10:['oct','october'],11:['nov','november'],12:['dec','december']};
function monthsMentioned(q){
  var out = [];
  (CTX.months || []).forEach(function(m){
    var words = MON_WORDS[m.key % 100] || [];
    if(words.some(function(w){ return new RegExp('\\b' + w + '\\b').test(q); })) out.push(m);
  });
  return out;
}
function findNamed(list, key, q){
  var best = null;
  (list || []).forEach(function(item){
    var name = String(item[key] || '').toLowerCase();
    if(name && q.indexOf(name) !== -1){ if(!best || name.length > String(best[key]).length) best = item; }
  });
  return best;
}
function findProduct(q){
  // Matches the full SKU name or the short name ("Premium Tea 250g"),
  // so a spoken short name finds the product. Inventory rows only, so
  // the match always carries DRR/DOH for run-out and region answers.
  var best = null, bestLen = 0;
  (CTX.inventory_products || []).forEach(function(p){
    [p.name, p.short].forEach(function(n){
      var name = String(n || '').toLowerCase();
      if(name && q.indexOf(name) !== -1 && name.length > bestLen){ best = p; bestLen = name.length; }
    });
  });
  return best;
}
function mentionsEntity(q){
  // True when the question names a product, campaign, category, city
  // or keyword — so a bare "what is our ROAS?" is not mistaken for
  // "what is the ROAS of <named thing>".
  if(findProduct(q)) return true;
  var lists = [[CTX.campaigns, 'name'], [CTX.categories, 'name'], [CTX.cities, 'city']];
  for(var i = 0; i < lists.length; i++){
    if(findNamed(lists[i][0], lists[i][1], q)) return true;
  }
  var kws = CTX.keywords || [];
  for(var j = 0; j < kws.length; j++){
    var kw = String(kws[j].kw || '').toLowerCase();
    if(kw && q.indexOf(kw) !== -1) return true;
  }
  return false;
}
function monthWordsIn(q){
  // Month numbers mentioned by name, whether or not they are in the data.
  var out = [];
  Object.keys(MON_WORDS).forEach(function(k){
    MON_WORDS[k].forEach(function(w){
      if(new RegExp('\\b' + w + '\\b').test(q) && out.indexOf(parseInt(k, 10)) === -1) out.push(parseInt(k, 10));
    });
  });
  return out;
}
var MONTH_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
function monthCompare(a, b){
  var rows = [
    ['Spend', inr(a.spend), inr(b.spend), dp(pctChg(a.spend, b.spend))],
    ['Revenue', inr(a.revenue), inr(b.revenue), dp(pctChg(a.revenue, b.revenue))],
    ['Orders', num(a.orders), num(b.orders), dp(pctChg(a.orders, b.orders))],
    ['Ad ROAS', rx(a.roas), rx(b.roas), dp(pctChg(a.roas, b.roas))],
    ['Overall GMV', inr(a.gmv), inr(b.gmv), dp(pctChg(a.gmv, b.gmv))],
    ['TACOS', pc(a.tacos), pc(b.tacos), dp(pctChg(a.tacos, b.tacos))]
  ];
  return '<b>' + esc(a.label) + ' vs ' + esc(b.label) + '</b><br>' +
    rows.map(function(r){ return r[0] + ': ' + r[1] + ' vs ' + r[2] + ' (' + r[3] + ')'; }).join('<br>');
}
function whyMonth(m){
  var idx = CTX.months.indexOf(m);
  var prev = idx > 0 ? CTX.months[idx - 1] : null;
  if(!prev) return 'Only one month of ad data is loaded, so there is no previous month to compare with.';
  var sChg = pctChg(m.spend, prev.spend), rChg = pctChg(m.revenue, prev.revenue);
  var s = 'Versus ' + esc(prev.label) + ': spend ' + (sChg >= 0 ? 'rose ' : 'fell ') + Math.abs(sChg).toFixed(1) + '% (' + inr(prev.spend) + ' → ' + inr(m.spend) + ') and revenue ' + (rChg >= 0 ? 'rose ' : 'fell ') + Math.abs(rChg).toFixed(1) + '% (' + inr(prev.revenue) + ' → ' + inr(m.revenue) + '). ';
  s += (rChg < 0 && sChg >= 0) ? 'So the ROAS fall is a revenue fall, not a spend rise. ' : (rChg >= 0 && sChg > rChg) ? 'So the ROAS fall is spend rising faster than revenue. ' : '';
  if(CTX.latest_month && m.key === CTX.latest_month.key && CTX.growth && CTX.growth.products && CTX.growth.products.length){
    var gp = CTX.growth.products;
    var up = gp.slice(0, 2), down = gp.slice(-2).reverse();
    s += 'Biggest revenue movers by product: ' + up.map(function(g){ return esc(nameOf(g)) + ' ' + dp(g.delta_pct) + ' (' + inr(g.cur) + ')'; }).join('; ') + '. Biggest drags: ' + down.map(function(g){ return esc(nameOf(g)) + ' ' + dp(g.delta_pct) + ' (' + inr(g.cur) + ')'; }).join('; ') + '.';
  }
  return s;
}
function needsDailyAds(q){
  var gran = /\bday\b|\bdaily\b|\bweek\b|\bweekly\b|\bdate\b/.test(q);
  var adMetric = /ad spend|\broas\b|\bacos\b|\btacos\b|ad orders|\bcpc\b|\bcpm\b|\bctr\b/.test(q);
  return gran && adMetric;
}
function fallbackAnswer(){
  return 'I can answer from your uploaded files — try one of these:<br>• Overall totals: “What is our overall ROAS?”<br>• Months: “Which month had the best ROAS, and why?”<br>• Campaigns, products, categories, keywords, cities: “Which campaign spent the most this month?”<br>• Days and weeks (sales): “Which day of the week in December had the best sales?”<br>• Inventory: “Which products have less than 30 days of cover?”<br>• Regions: “Which region has the lowest DOH?”<br>• Growth: “How did this month compare with last month?”<br>Daily and weekly <i>ad</i> values need an ad file with daily dates — your ad files are monthly, so I never invent them.';
}

function answer(q0){
  var q = (q0 || '').toLowerCase().trim();
  if(!q) return fallbackAnswer();
  var ov = CTX.overall || {};
  var hasAds = CTX.has_ads, hasSales = CTX.has_sales, hasInv = CTX.has_inv;
  if(!hasAds && !hasSales && !hasInv) return 'No files are uploaded yet — upload SP/SB ads, overall sales or inventory in the sidebar first, then ask away.';

  // ---- daily / weekly AD values: never invent ----
  if(needsDailyAds(q)) return CTX.daily_ad_note;

  // ---- overall totals ----
  // Bare metric questions ("What is our TACOS?") count as overall too,
  // unless they name an entity or a month/week/day.
  if((/overall|total ad spend|total spend/.test(q) || /^(what is|what's|show|tell me|give me)\b.*\b(tacos|troas|roas|acos|cpc|cpm|ctr|spend|revenue|orders|gmv)\b/.test(q)) && !/month|week|day|product|campaign|keyword|category|city|region/.test(q) && !mentionsEntity(q)){
    if(/roas/.test(q)) return 'Overall ROAS is <b>' + rx(ov.roas) + '</b> (revenue ' + inr(ov.revenue) + ' on spend ' + inr(ov.spend) + ', ' + num(ov.orders) + ' orders).';
    if(/\bacos\b/.test(q)) return 'Overall ACOS is <b>' + pc(ov.acos) + '</b> (spend ' + inr(ov.spend) + ' on revenue ' + inr(ov.revenue) + ').';
    if(/\btacos\b/.test(q)) return 'Overall TACOS is <b>' + pc(ov.tacos) + '</b> (ad spend ' + inr(ov.spend) + ' on overall GMV ' + inr(ov.gmv) + ').';
    if(/\btroas\b/.test(q)) return 'Overall TROAS is <b>' + rx(ov.troas) + '</b> (overall GMV ' + inr(ov.gmv) + ' on ad spend ' + inr(ov.spend) + ').';
    if(/\bcpc\b/.test(q)) return 'Average CPC is <b>' + inr(ov.cpc) + '</b> (spend ' + inr(ov.spend) + ' on ' + num(ov.clicks) + ' clicks).';
    if(/\bcpm\b/.test(q)) return 'Average CPM is <b>' + inr(ov.cpm) + '</b> (spend ' + inr(ov.spend) + ' on ' + num(ov.impressions) + ' impressions).';
    if(/\bctr\b/.test(q)) return 'Average CTR is <b>' + pc(ov.ctr) + '</b> (' + num(ov.clicks) + ' clicks on ' + num(ov.impressions) + ' impressions).';
    if(/spend/.test(q)) return 'Total ad spend is <b>' + inr(ov.spend) + '</b> (revenue ' + inr(ov.revenue) + ', ROAS ' + rx(ov.roas) + ', ' + num(ov.orders) + ' orders).';
    if(/revenue/.test(q)) return 'Total ad revenue is <b>' + inr(ov.revenue) + '</b> on spend ' + inr(ov.spend) + ' (ROAS ' + rx(ov.roas) + ').';
    if(/gmv|overall sales/.test(q)) return 'Overall GMV is <b>' + inr(ov.gmv) + '</b> on ' + num(ov.units) + ' units sold.';
    if(/orders/.test(q)) return 'Total ad orders: <b>' + num(ov.orders) + '</b> (revenue ' + inr(ov.revenue) + ', ROAS ' + rx(ov.roas) + ').';
    return 'Overall: spend <b>' + inr(ov.spend) + '</b>, revenue <b>' + inr(ov.revenue) + '</b>, orders <b>' + num(ov.orders) + '</b>, ROAS <b>' + rx(ov.roas) + '</b>, ACOS <b>' + pc(ov.acos) + '</b>, TACOS <b>' + pc(ov.tacos) + '</b>, TROAS <b>' + rx(ov.troas) + '</b>, CPC <b>' + inr(ov.cpc) + '</b>, overall GMV <b>' + inr(ov.gmv) + '</b>.';
  }

  // ---- why / diagnostic ----
  if(/^why\b|what drove|what changed|dragging|demand problem or a stock problem|lost sales because of stock/.test(q)){
    if(/tacos so high for|tacos.*high.*for/.test(q) || (/tacos/.test(q) && /for /.test(q))){
      var cat = findNamed(CTX.categories, 'name', q);
      if(cat){
        var prods = (CTX.products || []).filter(function(p){ return p.category === cat.name; })
          .sort(function(a,b){ return (valOf(b,'tacos')||0) - (valOf(a,'tacos')||0); }).slice(0, 3);
        var s = '<b>' + esc(cat.name) + '</b> TACOS is <b>' + pc(cat.tacos) + '</b> — ad spend ' + inr(cat.spend) + ' on overall GMV ' + inr(cat.gmv) + '.';
        if(prods.length) s += '<br>Products driving it: ' + prods.map(function(p){ return esc(nameOf(p)) + ' TACOS ' + pc(valOf(p,'tacos')) + ' (spend ' + inr(p.spend) + ', GMV ' + inr(p.gmv) + ')'; }).join('<br>');
        return s;
      }
    }
    if(/campaign/.test(q) && /roas/.test(q)){
      var camp = findNamed(CTX.campaigns, 'name', q);
      if(camp){
        var rows = (CTX.campaigns_month || []).filter(function(r){ return r.name === camp.name; });
        var lm = CTX.latest_month, pm = CTX.prev_month;
        var cur = rows.filter(function(r){ return lm && r.month_key === lm.key; })[0];
        var prv = rows.filter(function(r){ return pm && r.month_key === pm.key; })[0];
        if(cur && prv){
          return '<b>' + esc(camp.name) + '</b> ROAS moved ' + rx(prv.roas) + ' (' + esc(pm.label) + ') → ' + rx(cur.roas) + ' (' + esc(lm.label) + '). Spend ' + inr(prv.spend) + ' → ' + inr(cur.spend) + ' (' + dp(pctChg(cur.spend, prv.spend)) + '), revenue ' + inr(prv.revenue) + ' → ' + inr(cur.revenue) + ' (' + dp(pctChg(cur.revenue, prv.revenue)) + ').';
        }
        return 'I have ' + esc(camp.name) + ' in only one month, so there is no month-on-month ROAS change to decompose. Its ROAS is ' + rx(camp.roas) + ' on spend ' + inr(camp.spend) + '.';
      }
    }
    if(/demand problem or a stock problem/.test(q)){
      var so = CTX.stockouts || {};
      return 'Both show up in the data. Stock problem: <b>' + (so.cities_zero_inv_with_sales || []).length + ' cities</b> sold units but hold zero inventory' + ((so.cities_zero_inv_with_sales || []).length ? ' — ' + (so.cities_zero_inv_with_sales || []).slice(0, 8).map(esc).join(', ') : '') + '. Demand problem: <b>' + (so.cities_no_sales_with_inv || []).length + ' cities</b> hold inventory but recorded no sales in the window. Check the Inv Overview tab for the full lists.';
    }
    if(/lost sales because of stock/.test(q)){
      var cities = (CTX.stockouts || {}).cities_zero_inv_with_sales || [];
      if(!cities.length) return 'No city in the loaded window sold units while holding zero inventory — nothing points to stock-outs losing sales.';
      return 'Cities that sold while holding zero inventory (sales at risk from stock-outs): <b>' + cities.map(esc).join(', ') + '</b>.';
    }
    if(/products.*dragging.*roas|dragging.*roas.*down/.test(q)){
      var drag = (CTX.products || []).filter(function(p){ return p.roas !== null && ov.roas !== null && p.roas < ov.roas && p.spend; })
        .sort(function(a,b){ return b.spend - a.spend; }).slice(0, 5);
      if(!drag.length) return 'No product sits below the overall ROAS of ' + rx(ov.roas) + ' — nothing is dragging it down.';
      return 'Products below the overall ROAS of ' + rx(ov.roas) + ', biggest spend first:<br>' + drag.map(function(p){ return '<b>' + esc(nameOf(p)) + '</b> — ROAS ' + rx(p.roas) + ', spend ' + inr(p.spend) + ', revenue ' + inr(p.revenue); }).join('<br>');
    }
    if(/categor.*dragging.*tacos|dragging.*tacos.*up/.test(q)){
      var dragC = (CTX.categories || []).filter(function(c){ return c.tacos !== null && ov.tacos !== null && c.tacos > ov.tacos && c.spend; })
        .sort(function(a,b){ return b.spend - a.spend; }).slice(0, 5);
      if(!dragC.length) return 'No category sits above the overall TACOS of ' + pc(ov.tacos) + '.';
      return 'Categories above the overall TACOS of ' + pc(ov.tacos) + ', biggest spend first:<br>' + dragC.map(function(c){ return '<b>' + esc(c.name) + '</b> — TACOS ' + pc(c.tacos) + ', spend ' + inr(c.spend) + ', GMV ' + inr(c.gmv); }).join('<br>');
    }
    if(/roas (fall|drop|fell|declin)/.test(q) || /revenue (drop|fell|declin)/.test(q) || /spend rose|revenue fell/.test(q)){
      var lm2 = CTX.latest_month, pm2 = CTX.prev_month;
      var curM = lm2 ? (CTX.months || []).filter(function(m){ return m.key === lm2.key; })[0] : null;
      var prvM = pm2 ? (CTX.months || []).filter(function(m){ return m.key === pm2.key; })[0] : null;
      if(curM && prvM){
        var sChg = pctChg(curM.spend, prvM.spend), rChg = pctChg(curM.revenue, prvM.revenue);
        var out = 'Between ' + esc(prvM.label) + ' and ' + esc(curM.label) + ': spend ' + (sChg >= 0 ? 'rose ' : 'fell ') + Math.abs(sChg).toFixed(1) + '% (' + inr(prvM.spend) + ' → ' + inr(curM.spend) + '), revenue ' + (rChg >= 0 ? 'rose ' : 'fell ') + Math.abs(rChg).toFixed(1) + '% (' + inr(prvM.revenue) + ' → ' + inr(curM.revenue) + '). ';
        out += (rChg < 0 && sChg >= 0) ? 'The ROAS fall is a revenue fall, not a spend rise. ' : (sChg > 0 && rChg >= 0 && sChg > rChg) ? 'Spend rose faster than revenue, which pulled ROAS down. ' : '';
        if(CTX.growth && CTX.growth.products && CTX.growth.products.length){
          var gp2 = CTX.growth.products;
          out += 'Biggest revenue drags by product: ' + gp2.slice(-3).reverse().map(function(g){ return esc(nameOf(g)) + ' ' + dp(g.delta_pct); }).join(', ') + '.';
        }
        return out;
      }
      return 'I need two dated months to decompose a ROAS or revenue fall — only one month is loaded.';
    }
    if(/what changed/.test(q)){
      var mm = monthsMentioned(q);
      if(mm.length >= 2) return monthCompare(mm[0], mm[1]) + '<br>' + whyMonth(mm[0]);
      var lmc = CTX.latest_month, pmc = CTX.prev_month;
      var cm = lmc ? (CTX.months || []).filter(function(m){ return m.key === lmc.key; })[0] : null;
      var pr = pmc ? (CTX.months || []).filter(function(m){ return m.key === pmc.key; })[0] : null;
      if(cm && pr) return monthCompare(cm, pr) + '<br>' + whyMonth(cm);
      return 'I need two dated months to say what changed — only one month is loaded.';
    }
    return fallbackAnswer();
  }

  // ---- month comparison (two named months, or this vs last) ----
  var named = monthsMentioned(q);
  var mw = monthWordsIn(q);
  if(mw.length >= 2 && /compare|versus|\bvs\b|difference|change/.test(q)){
    if(named.length < 2){
      var loaded = named.length ? named.map(function(m){ return m.label; }).join(', ') : 'no dated month';
      var missing = mw.filter(function(n){ return !named.some(function(m){ return m.key % 100 === n; }); })
        .map(function(n){ return MONTH_SHORT[n - 1]; }).join(', ');
      return 'Only ' + esc(loaded) + ' is loaded — ' + esc(missing) + ' has no data, so I cannot compare them. Upload the missing month’s files to compare.';
    }
    return monthCompare(named[0], named[1]);
  }
  if(/how did this month compare|compare.*last month|versus last month|vs last month|this month.*last month/.test(q)){
    var lm3 = CTX.latest_month, pm3 = CTX.prev_month;
    var cm3 = lm3 ? (CTX.months || []).filter(function(m){ return m.key === lm3.key; })[0] : null;
    var pr3 = pm3 ? (CTX.months || []).filter(function(m){ return m.key === pm3.key; })[0] : null;
    if(cm3 && pr3) return monthCompare(cm3, pr3) + '<br>' + whyMonth(cm3);
    return 'I need two dated months for a comparison — only one month is loaded.';
  }
  if(/did spend go up or down|did revenue go up or down|did roas improve or decline/.test(q)){
    var lm4 = CTX.latest_month, pm4 = CTX.prev_month;
    var cm4 = lm4 ? (CTX.months || []).filter(function(m){ return m.key === lm4.key; })[0] : null;
    var pr4 = pm4 ? (CTX.months || []).filter(function(m){ return m.key === pm4.key; })[0] : null;
    if(cm4 && pr4){
      if(/spend/.test(q)) return 'Spend ' + (cm4.spend >= pr4.spend ? 'went up ' : 'went down ') + dp(pctChg(cm4.spend, pr4.spend)) + ' versus last month (' + inr(pr4.spend) + ' → ' + inr(cm4.spend) + ').';
      if(/revenue/.test(q)) return 'Revenue ' + (cm4.revenue >= pr4.revenue ? 'went up ' : 'went down ') + dp(pctChg(cm4.revenue, pr4.revenue)) + ' versus last month (' + inr(pr4.revenue) + ' → ' + inr(cm4.revenue) + ').';
      return 'ROAS ' + (cm4.roas >= pr4.roas ? 'improved ' : 'declined ') + dp(pctChg(cm4.roas, pr4.roas)) + ' versus last month (' + rx(pr4.roas) + ' → ' + rx(cm4.roas) + '). ' + whyMonth(cm4);
    }
    return 'I need two dated months to answer that — only one month is loaded.';
  }

  // ---- one named month's totals ("How many orders did we get in December?") ----
  var named1 = monthsMentioned(q);
  if(named1.length === 1 && /orders|spend|revenue|gmv|roas|tacos|troas|sales/.test(q) && !/compare|versus|\bvs\b|difference|change|best|worst|highest|lowest/.test(q)){
    var mm = named1[0];
    return '<b>' + esc(mm.label) + '</b>: spend ' + inr(mm.spend) + ', revenue ' + inr(mm.revenue) + ', orders ' + num(mm.orders) + ', ROAS ' + rx(mm.roas) + ', overall GMV ' + inr(mm.gmv) + ', TACOS ' + pc(mm.tacos) + '.';
  }

  // ---- months: best / worst / MoM / trends ----
  if(/month/.test(q)){
    var months = CTX.months || [];
    if(!months.length) return CTX.months_note || 'No dated ad data — assign a month to the dateless files in the sidebar to compare months.';
    if(/biggest.*revenue (drop|fall|decline)|biggest.*drop/.test(q)){
      var drops = months.slice(1).map(function(m){ return {m: m, chg: pctChg(m.revenue, months[months.indexOf(m) - 1].revenue)}; })
        .filter(function(x){ return x.chg !== null; }).sort(function(a,b){ return a.chg - b.chg; });
      if(!drops.length) return 'Only one month is loaded — there is no month-on-month change to rank.';
      var worst = drops[0];
      return 'Biggest month-on-month revenue drop: <b>' + esc(worst.m.label) + '</b>, revenue ' + dp(worst.chg) + ' versus the previous month. ' + whyMonth(worst.m);
    }
    if(/biggest.*revenue (growth|rise|increase)/.test(q)){
      var grows = months.slice(1).map(function(m){ return {m: m, chg: pctChg(m.revenue, months[months.indexOf(m) - 1].revenue)}; })
        .filter(function(x){ return x.chg !== null; }).sort(function(a,b){ return b.chg - a.chg; });
      if(!grows.length) return 'Only one month is loaded — there is no month-on-month change to rank.';
      var best = grows[0];
      return 'Biggest month-on-month revenue growth: <b>' + esc(best.m.label) + '</b>, revenue ' + dp(best.chg) + ' versus the previous month. ' + whyMonth(best.m);
    }
    if(/is roas improving|is roas.*declining|roas.*over time/.test(q)){
      var first = months[0], last = months[months.length - 1];
      var trend = last.roas >= first.roas ? 'improving' : 'declining';
      return 'ROAS is ' + trend + ' over time: ' + rx(first.roas) + ' in ' + esc(first.label) + ' → ' + rx(last.roas) + ' in ' + esc(last.label) + ' (' + dp(pctChg(last.roas, first.roas)) + '). ' + months.map(function(m){ return esc(m.label) + ' ' + rx(m.roas); }).join(', ') + '.';
    }
    if(/is tacos rising|is tacos.*falling|tacos.*over time/.test(q)){
      var f2m = months[0], l2m = months[months.length - 1];
      var trend2 = (l2m.tacos || 0) >= (f2m.tacos || 0) ? 'rising' : 'falling';
      return 'TACOS is ' + trend2 + ' over time: ' + pc(f2m.tacos) + ' in ' + esc(f2m.label) + ' → ' + pc(l2m.tacos) + ' in ' + esc(l2m.label) + '.';
    }
    if(/how did (spend|revenue|roas) change/.test(q)){
      var met = /spend/.test(q) ? 'spend' : (/revenue/.test(q) ? 'revenue' : 'roas');
      var key = met === 'spend' ? 'spend_mom' : (met === 'revenue' ? 'revenue_mom' : 'roas_mom');
      var lines = months.slice(1).map(function(m){ return esc(m.label) + ': ' + metricVal(met, m[met]) + ' (' + dp(m[key]) + ' vs previous month)'; });
      if(!lines.length) return 'Only one month is loaded — there is no month-on-month change yet.';
      return 'Month-on-month ' + metricLabel(met) + ':<br>' + lines.join('<br>');
    }
    var mMetric = detectMetric(q) || 'roas';
    var mDir = dirFor(q, mMetric);
    var mBest = bestBy(months, mMetric, mDir);
    if(!mBest) return 'No month in the loaded data has a ' + metricLabel(mMetric) + ' value.';
    var sup = mDir === 'max' ? 'Highest' : 'Lowest';
    var out = sup + ' ' + metricLabel(mMetric) + ' month: <b>' + esc(mBest.label) + '</b> — ' + metricLabel(mMetric) + ' ' + metricVal(mMetric, valOf(mBest, mMetric)) + ', spend ' + inr(mBest.spend) + ', revenue ' + inr(mBest.revenue) + ', orders ' + num(mBest.orders) + '.';
    if(/why/.test(q)) out += '<br>' + whyMonth(mBest);
    return out;
  }

  // ---- weeks (sales) ----
  if(/week/.test(q) && !/day of the week|weekday|weekend/.test(q) && /sales|gmv|units|aov|performance|growth|did well|did best|best|worst|top/.test(q)){
    var weeks = CTX.weeks || [];
    if(!weeks.length) return 'No daily sales data is loaded, so I cannot split sales into weeks. Upload an overall sales file with a Date column.';
    var wm = q.match(/week\s*(\d)/g);
    if(wm && wm.length >= 2 && /compare/.test(q)){
      var n1 = parseInt(wm[0].replace(/\D/g, ''), 10), n2 = parseInt(wm[1].replace(/\D/g, ''), 10);
      var lmW = CTX.latest_month ? CTX.latest_month.label : '';
      var w1 = weeks.filter(function(w){ return w.month === lmW && w.label.indexOf('Week ' + n1 + ' ') !== -1; })[0];
      var w2 = weeks.filter(function(w){ return w.month === lmW && w.label.indexOf('Week ' + n2 + ' ') !== -1; })[0];
      if(w1 && w2) return '<b>' + esc(w1.label) + '</b>: ' + num(w1.units) + ' units, GMV ' + inr(w1.gmv) + ', AOV ' + inr(w1.aov) + '.<br><b>' + esc(w2.label) + '</b>: ' + num(w2.units) + ' units, GMV ' + inr(w2.gmv) + ', AOV ' + inr(w2.aov) + '.<br>Units ' + dp(pctChg(w2.units, w1.units)) + ', GMV ' + dp(pctChg(w2.gmv, w1.gmv)) + ' from week ' + n1 + ' to week ' + n2 + '.';
    }
    var wMetric = /gmv/.test(q) ? 'gmv' : (/aov/.test(q) ? 'aov' : 'units');
    var wDir = /lowest|worst/.test(q) ? 'min' : 'max';
    var wBest = bestBy(weeks, wMetric, wDir);
    if(!wBest) return 'No weekly sales data in the loaded files.';
    var wSup = wDir === 'max' ? 'Highest' : 'Lowest';
    var wOut = wSup + ' ' + metricLabel(wMetric) + ' week: <b>' + esc(wBest.label) + '</b> — ' + num(wBest.units) + ' units, GMV ' + inr(wBest.gmv) + ', AOV ' + inr(wBest.aov) + '.';
    if(/why/.test(q)){
      var wi = weeks.indexOf(wBest);
      if(wi > 0){ var pw = weeks[wi - 1]; wOut += '<br>Versus the previous week (' + esc(pw.label) + '): units ' + dp(pctChg(wBest.units, pw.units)) + ', GMV ' + dp(pctChg(wBest.gmv, pw.gmv)) + '.'; }
    }
    return wOut;
  }

  // ---- days / weekday (sales) ----
  if(/day of the week|weekday|monday|tuesday|wednesday|thursday|friday|saturday|sunday/.test(q) || /weekend/.test(q)){
    if(/weekend/.test(q)){
      var we = (CTX.weekend_vs_weekday || {}).weekend || {};
      var wk = (CTX.weekend_vs_weekday || {}).weekday || {};
      if(!we.days && !wk.days) return 'No daily sales data is loaded, so I cannot split weekends from weekdays.';
      var more = (we.gmv || 0) > (wk.gmv || 0) ? 'Weekends sell more in total' : 'Weekdays sell more in total';
      return more + ' — weekends: GMV ' + inr(we.gmv) + ' over ' + num(we.days) + ' days (' + num(we.units) + ' units, AOV ' + inr(we.aov) + '); weekdays: GMV ' + inr(wk.gmv) + ' over ' + num(wk.days) + ' days (' + num(wk.units) + ' units, AOV ' + inr(wk.aov) + '). Per day, weekends average GMV ' + inr(we.days ? we.gmv / we.days : null) + ' vs weekdays ' + inr(wk.days ? wk.gmv / wk.days : null) + '.';
    }
    var wds = CTX.weekdays || [];
    if(!wds.length) return 'No daily sales data is loaded, so I cannot split sales by day of the week.';
    var wdMetric = /aov/.test(q) ? 'aov' : (/gmv/.test(q) ? 'gmv' : 'units');
    var wdDir = /worst|lowest/.test(q) ? 'min' : 'max';
    var wdBest = bestBy(wds, wdMetric, wdDir);
    var wdSup = wdDir === 'max' ? 'Best' : 'Worst';
    return wdSup + ' day of the week by ' + metricLabel(wdMetric) + ': <b>' + esc(wdBest.wd) + '</b> — ' + num(wdBest.units) + ' units, GMV ' + inr(wdBest.gmv) + ', AOV ' + inr(wdBest.aov) + ' over ' + num(wdBest.days) + ' day(s). ' + wds.map(function(w){ return w.wd + ' ' + inr(w.gmv); }).join(', ') + '.';
  }
  if(/average daily/.test(q)){
    var ad = CTX.avg_daily || {};
    if(!ad.days) return 'No daily sales data is loaded, so I cannot average daily sales.';
    if(/gmv/.test(q)) return 'Average daily GMV is <b>' + inr(ad.gmv) + '</b> over ' + num(ad.days) + ' full days (' + esc(ad.label || '') + ').';
    return 'Average daily sales are <b>' + num(ad.units) + ' units</b> and GMV <b>' + inr(ad.gmv) + '</b> over ' + num(ad.days) + ' full days (' + esc(ad.label || '') + ').';
  }
  if(/\bdate\b|\bbest day\b|\bworst day\b|day-over-day/.test(q)){
    // Full days only — a partial trailing day must never be the "biggest drop".
    var daily = (CTX.daily || []).filter(function(d){ return d.full !== false; });
    if(!daily.length) daily = CTX.daily || [];
    if(!daily.length) return 'No daily sales data is loaded. Upload an overall sales file with a Date column.';
    if(/day-over-day|biggest.*growth|biggest.*drop/.test(q)){
      var chgs = [];
      for(var i = 1; i < daily.length; i++){
        var c = pctChg(daily[i].units, daily[i - 1].units);
        if(c !== null) chgs.push({date: daily[i].date, chg: c, units: daily[i].units, prev: daily[i - 1].units});
      }
      if(!chgs.length) return 'Only one day of sales is loaded — there is no day-over-day change to rank.';
      var bg = chgs.slice().sort(function(a,b){ return b.chg - a.chg; })[0];
      var bd = chgs.slice().sort(function(a,b){ return a.chg - b.chg; })[0];
      return 'Biggest day-over-day growth: <b>' + esc(bg.date) + '</b> ' + dp(bg.chg) + ' (' + num(bg.prev) + ' → ' + num(bg.units) + ' units). Biggest drop: <b>' + esc(bd.date) + '</b> ' + dp(bd.chg) + ' (' + num(bd.prev) + ' → ' + num(bd.units) + ' units).';
    }
    var dMetric = /gmv/.test(q) ? 'gmv' : (/aov/.test(q) ? 'aov' : 'units');
    var dDir = /lowest|worst/.test(q) ? 'min' : 'max';
    var dBest = bestBy(daily, dMetric, dDir);
    var dSup = dDir === 'max' ? 'Best' : 'Worst';
    var dOut = dSup + ' day by ' + metricLabel(dMetric) + ': <b>' + esc(dBest.date) + ' (' + esc(dBest.wd) + ')</b> — ' + num(dBest.units) + ' units, GMV ' + inr(dBest.gmv) + ', AOV ' + inr(dBest.aov) + '.';
    if(/best day/.test(q) && dDir === 'max'){
      var di = daily.indexOf(dBest);
      if(di > 0) dOut += ' The previous day sold ' + num(daily[di - 1].units) + ' units, so it was up ' + dp(pctChg(dBest.units, daily[di - 1].units)) + ' day over day.';
    }
    return dOut;
  }

  // ---- EXACT vs PHRASE ----
  if(/exact|phrase/.test(q)){
    var mt = CTX.match_types || {};
    var ex = mt.EXACT, ph = mt.PHRASE;
    if(/which exact keyword|which phrase keyword/.test(q)){
      var want = /exact/.test(q) ? 'EXACT' : 'PHRASE';
      var pool = (CTX.keywords || []).filter(function(k){ return k.match === want; });
      if(!pool.length) return 'No ' + want + ' keywords in the loaded files.';
      var kb = bestBy(pool, 'roas', 'max') || bestBy(pool, 'revenue', 'max');
      return 'Best ' + want + ' keyword: <b>' + esc(kb.kw) + '</b> — ROAS ' + rx(kb.roas) + ', spend ' + inr(kb.spend) + ', revenue ' + inr(kb.revenue) + ', orders ' + num(kb.orders) + '.';
    }
    if(ex && ph){
      var better = (ex.roas || 0) >= (ph.roas || 0) ? 'EXACT' : 'PHRASE';
      return '<b>' + better + ' performs better.</b> EXACT: ROAS ' + rx(ex.roas) + ', spend ' + inr(ex.spend) + ', revenue ' + inr(ex.revenue) + ', orders ' + num(ex.orders) + ', CPC ' + inr(ex.cpc) + '. PHRASE: ROAS ' + rx(ph.roas) + ', spend ' + inr(ph.spend) + ', revenue ' + inr(ph.revenue) + ', orders ' + num(ph.orders) + ', CPC ' + inr(ph.cpc) + '.';
    }
    return 'Only one match type is present in the loaded keyword files, so there is nothing to compare.';
  }

  // ---- zero-sale / wasting spend ----
  if(/zero|wast/.test(q)){
    var zs = CTX.zero_sale || {};
    if(/keyword/.test(q)){
      var zk = zs.keywords || {};
      var out = 'Zero-order keywords wasted <b>' + inr(zk.spend) + '</b> across ' + num(zk.rows) + ' keyword rows.';
      if(zk.top && zk.top.length) out += '<br>Biggest wasters: ' + zk.top.map(function(t){ return '<b>' + esc(t.name) + '</b> (' + esc(t.match || '') + ') ' + inr(t.spend); }).join('<br>');
      out += '<br>Note: the keyword file is a subset — it never covers all ad spend.';
      return out;
    }
    if(/product/.test(q)){
      var zp = zs.products || {};
      var outp = 'Zero-order products wasted <b>' + inr(zp.spend) + '</b> across ' + num(zp.rows) + ' product rows.';
      if(zp.top && zp.top.length) outp += '<br>Biggest wasters: ' + zp.top.map(function(t){ return '<b>' + esc(t.short || t.name) + '</b> ' + inr(t.spend); }).join('<br>');
      return outp;
    }
    if(/campaign/.test(q)){
      var zc = zs.campaigns || {};
      var outc = 'Zero-order campaigns wasted <b>' + inr(zc.spend) + '</b> across ' + num(zc.rows) + ' campaign rows.';
      if(zc.top && zc.top.length) outc += '<br>Biggest wasters: ' + zc.top.map(function(t){ return '<b>' + esc(t.name) + '</b> ' + inr(t.spend); }).join('<br>');
      return outc;
    }
    var zk2 = (zs.keywords || {}).spend || 0, zp2 = (zs.products || {}).spend || 0;
    return 'Wasted spend on zero-order rows: keywords <b>' + inr(zk2) + '</b>, products <b>' + inr(zp2) + '</b>. The biggest wasters are the zero-order keywords — ask “Which keywords spent money but got zero orders?” for the list.';
  }
  if(/below the target roas|below target/.test(q)){
    var low = (CTX.campaigns || []).filter(function(c){ return c.spend; }).sort(function(a,b){ return (a.roas || 0) - (b.roas || 0); }).slice(0, 5);
    if(!low.length) return 'No campaign data is loaded.';
    return 'The app has no target ROAS set, so here are the lowest-ROAS campaigns by spend:<br>' + low.map(function(c){ return '<b>' + esc(c.name) + '</b> — ROAS ' + rx(c.roas) + ', spend ' + inr(c.spend) + ', revenue ' + inr(c.revenue); }).join('<br>');
  }

  // ---- growth: grew / declined vs last month ----
  if(/grew|declined|growth|versus last month|vs last month|last 30 days|7-day|7 day/.test(q)){
    if(/last 30 days/.test(q)){
      var l30 = CTX.last30 || {}, p30 = CTX.prev30 || {};
      if(!l30.units && !l30.gmv) return 'No daily sales data is loaded, so I cannot compare 30-day windows.';
      var s = 'Last 30 days (' + esc(l30.label || '') + '): <b>' + num(l30.units) + ' units</b>, GMV <b>' + inr(l30.gmv) + '</b>.';
      if(p30.units || p30.gmv) s += '<br>Previous 30 days (' + esc(p30.label || '') + '): ' + num(p30.units) + ' units, GMV ' + inr(p30.gmv) + '. Units ' + dp(pctChg(l30.units, p30.units)) + ', GMV ' + dp(pctChg(l30.gmv, p30.gmv)) + '.';
      s += '<br>Ad side: ad data is monthly, so the ad totals for these windows are full-month totals, never daily values.';
      return s;
    }
    if(/7-day|7 day/.test(q)){
      var s7 = CTX.seven_vs_seven;
      if(!s7) return CTX.seven_note || 'Not enough days for a 7-day vs previous-7-day comparison (needs 14 full days).';
      return '7 days vs previous 7 days (' + esc(s7.label) + '): units ' + num(s7.last7_units) + ' vs ' + num(s7.prev7_units) + ' (' + dp(pctChg(s7.last7_units, s7.prev7_units)) + '), GMV ' + inr(s7.last7_gmv) + ' vs ' + inr(s7.prev7_gmv) + ' (' + dp(pctChg(s7.last7_gmv, s7.prev7_gmv)) + ').';
    }
    var gEnt = /campaign/.test(q) ? 'campaigns' : (/categor/.test(q) ? 'categories' : 'products');
    var gRows = (CTX.growth || {})[gEnt] || [];
    if(!gRows.length) return 'No ' + gEnt.slice(0, -1) + ' has rows in both the latest and previous month, so there is no growth to rank. Upload dated files for two months.';
    if(/declined|decline/.test(q)){
      var worst = gRows[gRows.length - 1];
      return 'Biggest decliner by revenue vs last month: <b>' + esc(nameOf(worst)) + '</b> — revenue ' + inr(worst.prev) + ' → ' + inr(worst.cur) + ' (' + dp(worst.delta_pct) + ').';
    }
    var best = gRows[0];
    return 'Biggest grower by revenue vs last month: <b>' + esc(nameOf(best)) + '</b> — revenue ' + inr(best.prev) + ' → ' + inr(best.cur) + ' (' + dp(best.delta_pct) + ').';
  }

  // ---- inventory ----
  // "region" questions go to the region section below, not here.
  if(/drr|doh|cover|out of stock|overstock|run out|restock|excess|fastest|slowest|inventory/.test(q) && !/region/.test(q)){
    var invp = CTX.inventory_products || [];
    if(!invp.length) return 'No inventory data is loaded. Upload an inventory file and an overall sales file (DRR is estimated from units sold).';
    if(/when will (.+) run out in (.+)/.test(q) || (/run out/.test(q) && / in /.test(q))){
      var prod = findProduct(q);
      var reg = findNamed(CTX.regions, 'region', q);
      if(prod && reg){
        var pair = (CTX.inv_pc || []).filter(function(x){ return x.p === prod.name && x.r === reg.region; })[0];
        if(!pair) return 'No inventory rows for ' + esc(prod.short || prod.name) + ' in ' + esc(reg.region) + '.';
        if(pair.i <= 0) return '<b>' + esc(prod.short || prod.name) + '</b> in <b>' + esc(reg.region) + '</b> is already out of stock (0 units on hand).';
        if(!pair.h) return '<b>' + esc(prod.short || prod.name) + '</b> in <b>' + esc(reg.region) + '</b> has ' + num(pair.i) + ' units but no sales in the window, so there is no run rate to project from.';
        var d = CTX.as_of ? new Date(CTX.as_of + 'T00:00:00') : new Date();
        d.setDate(d.getDate() + Math.round(pair.h));
        return '<b>' + esc(prod.short || prod.name) + '</b> in <b>' + esc(reg.region) + '</b> has ' + num(pair.i) + ' units at DRR ' + f2(pair.d) + '/day — about <b>' + f2(pair.h) + ' days of cover</b>, so it runs out around <b>' + d.toLocaleDateString('en-IN', {day: 'numeric', month: 'short', year: 'numeric'}) + '</b> at the current run rate (as of ' + esc(CTX.as_of || '') + ').';
      }
    }
    if(/which product will run out first|run out first/.test(q)){
      var oos = invp.filter(function(p){ return p.remark === 'Out of stock'; });
      if(oos.length) return 'Already out of stock: <b>' + oos.map(function(p){ return esc(p.short || p.name); }).join(', ') + '</b>.';
      var first = bestBy(invp, 'doh', 'min');
      return 'First to run out: <b>' + esc(first.short || first.name) + '</b> — ' + f2(first.doh) + ' days of cover (' + num(first.inv_units) + ' units at DRR ' + f2(first.drr) + '/day).';
    }
    if(/less than 30 days|under 30 days|< 30/.test(q) || /less than 15 days/.test(q) || /less than 7 days/.test(q)){
      var lim = /15 days/.test(q) ? 15 : (/7 days/.test(q) ? 7 : 30);
      var under = invp.filter(function(p){ return p.doh !== null && p.doh < lim; }).sort(function(a,b){ return (a.doh || 0) - (b.doh || 0); });
      if(!under.length) return 'No product has less than ' + lim + ' days of cover.';
      return 'Products with less than ' + lim + ' days of cover:<br>' + under.map(function(p){ return '<b>' + esc(p.short || p.name) + '</b> — ' + f2(p.doh) + ' days (' + num(p.inv_units) + ' units, DRR ' + f2(p.drr) + '/day)'; }).join('<br>');
    }
    if(/out of stock/.test(q)){
      var oos2 = invp.filter(function(p){ return p.remark === 'Out of stock'; });
      if(oos2.length) return 'Out of stock: <b>' + oos2.map(function(p){ return esc(p.short || p.name); }).join(', ') + '</b>.';
      var risk = invp.filter(function(p){ return p.doh !== null && p.doh < 30; }).sort(function(a,b){ return (a.doh || 0) - (b.doh || 0); });
      if(risk.length) return 'No product is fully out of stock, but these are at risk (under 30 days of cover):<br>' + risk.map(function(p){ return '<b>' + esc(p.short || p.name) + '</b> — ' + f2(p.doh) + ' days (' + num(p.inv_units) + ' units)'; }).join('<br>');
      return 'No product is out of stock in the loaded inventory.';
    }
    if(/overstock/.test(q)){
      var over = invp.filter(function(p){ return p.remark === 'Overstocked (>90 days)'; }).sort(function(a,b){ return b.inv_units - a.inv_units; });
      if(!over.length) return 'No product is overstocked (more than 90 days of cover).';
      return 'Overstocked (more than 90 days of cover):<br>' + over.map(function(p){ return '<b>' + esc(p.short || p.name) + '</b> — ' + f2(p.doh) + ' days, ' + num(p.inv_units) + ' units'; }).join('<br>');
    }
    if(/urgent restock|need.*restock/.test(q)){
      var urg = invp.filter(function(p){ return p.remark === 'Out of stock' || p.remark === 'Low (<15 days)'; })
        .sort(function(a,b){ return (a.doh === null ? -1 : a.doh) - (b.doh === null ? -1 : b.doh); });
      if(!urg.length) return 'Nothing needs urgent restocking — every product has 15 or more days of cover.';
      return 'Urgent restocking needed:<br>' + urg.map(function(p){ return '<b>' + esc(p.short || p.name) + '</b> — ' + (p.remark === 'Out of stock' ? 'out of stock' : f2(p.doh) + ' days of cover') + ' (' + num(p.inv_units) + ' units)'; }).join('<br>');
    }
    if(/excess|should be moved|move.*stock/.test(q) && !/region/.test(q)){
      var exc = invp.filter(function(p){ return p.remark === 'Overstocked (>90 days)'; }).sort(function(a,b){ return b.inv_units - a.inv_units; });
      if(!exc.length) return 'No product has excess stock above 90 days of cover.';
      return 'Excess stock to move (over 90 days of cover):<br>' + exc.map(function(p){ return '<b>' + esc(p.short || p.name) + '</b> — ' + num(p.inv_units) + ' units, ' + f2(p.doh) + ' days'; }).join('<br>');
    }
    if(/overall.*cover|how many days of cover/.test(q)){
      return 'Overall cover is <b>' + f2(CTX.overall_cover_days) + ' days</b> across all products in the loaded window.';
    }
    if(/most inventory|highest inventory/.test(q)){
      var mi = bestBy(invp, 'inv_units', 'max');
      return 'Most inventory units: <b>' + esc(mi.short || mi.name) + '</b> — ' + num(mi.inv_units) + ' units (' + f2(mi.doh) + ' days of cover).';
    }
    if(/least inventory/.test(q)){
      var li = bestBy(invp, 'inv_units', 'min');
      return 'Least inventory units: <b>' + esc(li.short || li.name) + '</b> — ' + num(li.inv_units) + ' units (' + f2(li.doh) + ' days of cover).';
    }
    if(/fastest|selling the fastest/.test(q)){
      var fs = bestBy(invp, 'drr', 'max');
      return 'Fastest selling: <b>' + esc(fs.short || fs.name) + '</b> — DRR ' + f2(fs.drr) + ' units/day (' + num(fs.units_sold) + ' units in the window).';
    }
    if(/slowest|selling the slowest/.test(q)){
      var sl = invp.filter(function(p){ return p.drr > 0; });
      var slb = bestBy(sl, 'drr', 'min');
      return 'Slowest selling (with sales): <b>' + esc(slb.short || slb.name) + '</b> — DRR ' + f2(slb.drr) + ' units/day.';
    }
    if(/no sales in the window/.test(q)){
      var ns = invp.filter(function(p){ return p.remark === 'No sales in window'; });
      if(!ns.length) return 'Every product in inventory sold in the window.';
      return 'Products with no sales in the window: <b>' + ns.map(function(p){ return esc(p.short || p.name); }).join(', ') + '</b>.';
    }
    if(/highest inventory in a single city|single city/.test(q)){
      var top = (CTX.inventory_top_city || [])[0];
      if(!top) return 'No inventory data is loaded.';
      var all = (CTX.inventory_top_city || []).slice(0, 3);
      return 'Highest inventory in a single city:<br>' + all.map(function(t){ return '<b>' + esc(t.short || t.product) + '</b> in ' + esc(t.city) + ' — ' + num(t.units) + ' units'; }).join('<br>');
    }
    // A named product's own DRR/DOH beats the "highest DRR" ranking.
    var namedProd = findProduct(q);
    if(namedProd && /drr|doh|cover/.test(q) && !/run out|less than|under |out of stock|overstock|restock|most|least|fastest|slowest/.test(q)){
      return '<b>' + esc(namedProd.short || namedProd.name) + '</b> — DRR <b>' + f2(namedProd.drr) + '</b> units/day, DOH <b>' + f2(namedProd.doh) + '</b> days (' + num(namedProd.inv_units) + ' units in stock, ' + num(namedProd.units_sold) + ' units sold in the window).';
    }
    var iMetric = detectMetric(q);
    if(iMetric === 'drr' || iMetric === 'doh'){
      var dir = dirFor(q, iMetric);
      var b = bestBy(invp, iMetric, dir);
      if(!b) return 'No product has a ' + metricLabel(iMetric) + ' value in the loaded data.';
      var sup = (iMetric === 'drr' ? (dir === 'max' ? 'Highest' : 'Lowest') : (dir === 'max' ? 'Most' : 'Least'));
      return sup + ' ' + metricLabel(iMetric) + ': <b>' + esc(b.short || b.name) + '</b> — ' + metricLabel(iMetric) + ' ' + f2(valOf(b, iMetric)) + ' (' + num(b.inv_units) + ' units, DRR ' + f2(b.drr) + '/day, DOH ' + f2(b.doh) + ' days).';
    }
    return fallbackAnswer();
  }

  // ---- regions ----
  if(/region/.test(q)){
    var regs = (CTX.regions_30d && CTX.regions_30d.length ? CTX.regions_30d : CTX.regions) || [];
    if(!regs.length) return 'No region data is loaded. Upload inventory and overall sales files.';
    if(/summary/.test(q)){
      var totU = regs.reduce(function(a,r){ return a + (r.units_sold || 0); }, 0);
      var totI = regs.reduce(function(a,r){ return a + (r.inv_units || 0); }, 0);
      var topR = topBy(regs, 'units_sold', 'max', 5);
      var lowD = bestBy(regs, 'doh', 'min');
      var under = regs.filter(function(r){ return r.remark === 'Low (<15 days)' || r.remark === 'Out of stock'; }).length;
      var over = regs.filter(function(r){ return r.remark === 'Overstocked (>90 days)'; }).length;
      return 'Region-wise summary (last 30 days of sales, inventory snapshot): <b>' + num(totU) + ' units sold</b>, <b>' + num(totI) + ' units in stock</b> across ' + num(regs.length) + ' regions. Top regions by units sold:<br>' + topR.map(function(r){ return '<b>' + esc(r.region) + '</b> — ' + num(r.units_sold) + ' units, ' + num(r.inv_units) + ' in stock, DRR ' + f2(r.drr) + ', DOH ' + f2(r.doh) + ' (' + esc(r.remark) + ')'; }).join('<br>') + '<br>Lowest DOH: <b>' + esc(lowD.region) + '</b> (' + f2(lowD.doh) + ' days). ' + under + ' region(s) under 15 days of cover, ' + over + ' overstocked.';
    }
    if(/lowest doh|lowest.*cover/.test(q)){
      var ld = bestBy(regs, 'doh', 'min');
      return 'Lowest DOH region: <b>' + esc(ld.region) + '</b> — ' + f2(ld.doh) + ' days (' + num(ld.inv_units) + ' units, DRR ' + f2(ld.drr) + '/day, ' + num(ld.units_sold) + ' units sold).';
    }
    if(/most inventory/.test(q)){
      var mi2 = bestBy(regs, 'inv_units', 'max');
      return 'Most inventory: <b>' + esc(mi2.region) + '</b> — ' + num(mi2.inv_units) + ' units (' + f2(mi2.doh) + ' days of cover).';
    }
    if(/highest drr/.test(q)){
      var hd = bestBy(regs, 'drr', 'max');
      return 'Highest DRR region: <b>' + esc(hd.region) + '</b> — DRR ' + f2(hd.drr) + ' units/day (' + num(hd.units_sold) + ' units sold, ' + num(hd.inv_units) + ' in stock).';
    }
    if(/overstocked/.test(q)){
      var ov2 = regs.filter(function(r){ return r.remark === 'Overstocked (>90 days)'; }).sort(function(a,b){ return b.inv_units - a.inv_units; }).slice(0, 8);
      if(!ov2.length) return 'No region is overstocked (more than 90 days of cover).';
      return 'Overstocked regions:<br>' + ov2.map(function(r){ return '<b>' + esc(r.region) + '</b> — ' + num(r.inv_units) + ' units, ' + f2(r.doh) + ' days'; }).join('<br>');
    }
    if(/understocked|under stocked/.test(q)){
      var un = regs.filter(function(r){ return r.remark === 'Low (<15 days)' || r.remark === 'Out of stock'; }).sort(function(a,b){ return (a.doh === null ? -1 : a.doh) - (b.doh === null ? -1 : b.doh); }).slice(0, 8);
      if(!un.length) return 'No region is understocked — every region has 15 or more days of cover.';
      return 'Understocked regions:<br>' + un.map(function(r){ return '<b>' + esc(r.region) + '</b> — ' + (r.remark === 'Out of stock' ? 'out of stock' : f2(r.doh) + ' days') + ' (' + num(r.inv_units) + ' units)'; }).join('<br>');
    }
    if(/stock-out risk|highest risk|at risk/.test(q)){
      var pcRows = CTX.inv_pc || [];
      var oosP = pcRows.filter(function(x){ return x.i <= 0 && x.s > 0; }).sort(function(a,b){ return b.s - a.s; });
      if(oosP.length){
        var t = oosP[0];
        return 'Highest stock-out risk: <b>' + esc(t.ps || t.p) + '</b> in <b>' + esc(t.r) + '</b> — sold ' + num(t.s) + ' units in the window but holds 0 units.';
      }
      var lowP = pcRows.filter(function(x){ return x.h !== null; }).sort(function(a,b){ return a.h - b.h; })[0];
      if(!lowP) return 'No product-region pair has a measurable stock-out risk in the loaded data.';
      return 'Highest stock-out risk: <b>' + esc(lowP.ps || lowP.p) + '</b> in <b>' + esc(lowP.r) + '</b> — ' + f2(lowP.h) + ' days of cover (' + num(lowP.i) + ' units at DRR ' + f2(lowP.d) + '/day).';
    }
    if(/surplus/.test(q)){
      var sur = regs.map(function(r){ return {r: r, s: (r.inv_units || 0) - 30 * (r.drr || 0)}; })
        .filter(function(x){ return x.s > 0; }).sort(function(a,b){ return b.s - a.s; }).slice(0, 5);
      if(!sur.length) return 'No region holds surplus stock above 30 days of cover.';
      return 'Most surplus stock (units above 30 days of cover):<br>' + sur.map(function(x){ return '<b>' + esc(x.r.region) + '</b> — about ' + num(x.s) + ' surplus units (' + num(x.r.inv_units) + ' in stock, DRR ' + f2(x.r.drr) + '/day)'; }).join('<br>');
    }
    if(/move.*from|how much stock should move/.test(q)){
      var donor = findNamed(regs, 'region', q);
      var rec = null;
      regs.forEach(function(r){ if(q.indexOf(r.region.toLowerCase()) !== -1 && r !== donor) rec = r; });
      var fromM = q.match(/from\s+([a-z ]+?)\s+to\s+([a-z ]+)/);
      if(fromM){
        var dn = regs.filter(function(r){ return r.region.toLowerCase() === fromM[1].trim(); })[0];
        var rc = regs.filter(function(r){ return r.region.toLowerCase() === fromM[2].trim(); })[0];
        if(dn) donor = dn; if(rc) rec = rc;
      }
      if(donor && rec){
        var need = Math.max(0, Math.round(10 * (rec.drr || 0) - (rec.inv_units || 0)));
        var spare = Math.max(0, Math.round((donor.inv_units || 0) - 14 * (donor.drr || 0)));
        var move = Math.min(need, spare);
        return 'To bring <b>' + esc(rec.region) + '</b> to 10 days of cover it needs <b>' + num(need) + ' more units</b> (has ' + num(rec.inv_units) + ', DRR ' + f2(rec.drr) + '/day). <b>' + esc(donor.region) + '</b> holds ' + num(donor.inv_units) + ' units (DRR ' + f2(donor.drr) + '/day) and can spare about <b>' + num(spare) + ' units</b> while keeping 14 days of cover. So move <b>' + num(move) + ' units</b> from ' + esc(donor.region) + ' to ' + esc(rec.region) + '. (10-day and 14-day targets are planning assumptions — change them if your target differs.)';
      }
      var needy = regs.filter(function(r){ return r.remark === 'Low (<15 days)' || r.remark === 'Out of stock'; }).sort(function(a,b){ return (a.doh === null ? -1 : a.doh) - (b.doh === null ? -1 : b.doh); }).slice(0, 5);
      if(!needy.length) return 'No region needs stock moved in — every region has 15 or more days of cover.';
      return 'Regions needing stock moved in:<br>' + needy.map(function(r){ return '<b>' + esc(r.region) + '</b> — ' + (r.remark === 'Out of stock' ? 'out of stock' : f2(r.doh) + ' days') + ', needs about ' + num(Math.max(0, Math.round(10 * (r.drr || 0) - (r.inv_units || 0)))) + ' units to reach 10 days of cover'; }).join('<br>');
    }
    if(/sales but zero inventory|sales.*no inventory/.test(q)){
      var z = (CTX.stockouts || {}).cities_zero_inv_with_sales || [];
      if(!z.length) return 'No region sold while holding zero inventory.';
      return 'Regions with sales but zero inventory: <b>' + z.map(esc).join(', ') + '</b>.';
    }
    if(/inventory but no sales|no sales.*inventory/.test(q)){
      var n2 = (CTX.stockouts || {}).cities_no_sales_with_inv || [];
      if(!n2.length) return 'Every region holding inventory also recorded sales.';
      return 'Regions with inventory but no sales: <b>' + n2.map(esc).join(', ') + '</b>.';
    }
    if(/drr and doh for|doh for/.test(q)){
      var pr = findProduct(q);
      if(pr){
        var pairs = (CTX.inv_pc || []).filter(function(x){ return x.p === pr.name; })
          .sort(function(a,b){ return (a.h === null ? 9999 : a.h) - (b.h === null ? 9999 : b.h); });
        if(!pairs.length) return 'No region rows for ' + esc(pr.short || pr.name) + '.';
        return 'Region-wise DRR and DOH for <b>' + esc(pr.short || pr.name) + '</b> (lowest cover first):<br>' + pairs.slice(0, 10).map(function(x){ return esc(x.r) + ' — DRR ' + f2(x.d) + '/day, DOH ' + (x.h === null ? '—' : f2(x.h) + ' days') + ' (' + num(x.i) + ' units)'; }).join('<br>');
      }
    }
    if(/sold the most units|most units/.test(q)){
      var mu = bestBy(regs, 'units_sold', 'max');
      return 'Most units sold in the last 30 days: <b>' + esc(mu.region) + '</b> — ' + num(mu.units_sold) + ' units (' + num(mu.inv_units) + ' in stock, DOH ' + f2(mu.doh) + ' days).';
    }
    if(/run out first|will run out/.test(q)){
      var ro = regs.filter(function(r){ return r.remark === 'Out of stock'; });
      if(ro.length) return 'Already out of stock: <b>' + ro.map(function(r){ return esc(r.region); }).join(', ') + '</b>.';
      var rf = bestBy(regs, 'doh', 'min');
      return 'First region to run out: <b>' + esc(rf.region) + '</b> — ' + f2(rf.doh) + ' days of cover (' + num(rf.inv_units) + ' units at DRR ' + f2(rf.drr) + '/day).';
    }
    return fallbackAnswer();
  }

  // ---- entity: keyword / campaign / product / category / city ----
  if(/keyword/.test(q)){
    if(/harvest/.test(q)){
      var harv = (CTX.keywords || []).filter(function(k){ return k.orders > 0 && k.roas !== null && CTX.overall.roas !== null && k.roas > CTX.overall.roas; })
        .sort(function(a,b){ return b.roas - a.roas; }).slice(0, 5);
      if(!harv.length) return 'No keyword beats the overall ROAS of ' + rx(CTX.overall.roas) + ' with orders — nothing to harvest.';
      return 'Harvest candidates (ROAS above the overall ' + rx(CTX.overall.roas) + ', with orders):<br>' + harv.map(function(k){ return '<b>' + esc(k.kw) + '</b> (' + esc(k.match) + ') — ROAS ' + rx(k.roas) + ', spend ' + inr(k.spend) + ', revenue ' + inr(k.revenue); }).join('<br>');
    }
    if(/cut/.test(q)){
      var cut = (CTX.keywords || []).filter(function(k){ return k.orders === 0; }).sort(function(a,b){ return b.spend - a.spend; }).slice(0, 5);
      if(!cut.length) return 'No keyword spent money without orders.';
      return 'Cut candidates (spent, zero orders):<br>' + cut.map(function(k){ return '<b>' + esc(k.kw) + '</b> (' + esc(k.match) + ') — ' + inr(k.spend) + ' wasted'; }).join('<br>');
    }
    if(/zero orders|zero-order/.test(q)){
      var zk3 = (CTX.zero_sale || {}).keywords || {};
      var outz = 'Zero-order keywords wasted <b>' + inr(zk3.spend) + '</b> across ' + num(zk3.rows) + ' keyword rows.';
      if(zk3.top && zk3.top.length) outz += '<br>Biggest wasters: ' + zk3.top.map(function(t){ return '<b>' + esc(t.name) + '</b> (' + esc(t.match || '') + ') ' + inr(t.spend); }).join('<br>');
      return outz;
    }
    return entityBest('keyword', CTX.keywords || [], CTX.keywords_month || [], q);
  }
  if(/campaign/.test(q)){
    if(/active right now|currently active/.test(q)){
      var act = (CTX.campaigns || []).filter(function(c){ return String(c.status).toUpperCase() === 'ACTIVE'; });
      if(!act.length) return 'No campaign is marked ACTIVE in the loaded files.';
      return 'Active campaigns (' + num(act.length) + '): <b>' + act.slice(0, 10).map(function(c){ return esc(c.name); }).join(', ') + '</b>' + (act.length > 10 ? ' and ' + (act.length - 10) + ' more.' : '.');
    }
    if(/paused right now|currently paused/.test(q)){
      var pau = (CTX.campaigns || []).filter(function(c){ return String(c.status).toUpperCase() === 'PAUSED'; });
      if(!pau.length) return 'No campaign is marked PAUSED in the loaded files.';
      return 'Paused campaigns (' + num(pau.length) + '): <b>' + pau.slice(0, 10).map(function(c){ return esc(c.name); }).join(', ') + '</b>' + (pau.length > 10 ? ' and ' + (pau.length - 10) + ' more.' : '.');
    }
    if(/spent the most but earned the least|most.*least/.test(q)){
      var eff = (CTX.campaigns || []).filter(function(c){ return c.spend > 0 && c.revenue !== null; })
        .sort(function(a,b){ return (b.spend / Math.max(b.revenue, 1)) - (a.spend / Math.max(a.revenue, 1)); })[0];
      var topS = (CTX.campaigns || []).slice().sort(function(a,b){ return b.spend - a.spend; })[0];
      if(!eff) return 'No campaign data is loaded.';
      return 'Most spend per rupee earned: <b>' + esc(eff.name) + '</b> — spend ' + inr(eff.spend) + ', revenue ' + inr(eff.revenue) + ', ROAS ' + rx(eff.roas) + '. The biggest spender overall is <b>' + esc(topS.name) + '</b> (' + inr(topS.spend) + ', revenue ' + inr(topS.revenue) + ').';
    }
    return entityBest('campaign', CTX.campaigns || [], CTX.campaigns_month || [], q);
  }
  if(/product/.test(q)){
    if(/cut spend|cut.*spend/.test(q)){
      var cutP = (CTX.products || []).filter(function(p){ return p.spend > 0; }).sort(function(a,b){ return (a.roas || 0) - (b.roas || 0); }).slice(0, 3);
      if(!cutP.length) return 'No product data is loaded.';
      return 'Cut-spend candidates (lowest ROAS with spend):<br>' + cutP.map(function(p){ return '<b>' + esc(nameOf(p)) + '</b> — ROAS ' + rx(p.roas) + ', spend ' + inr(p.spend) + ', TACOS ' + pc(valOf(p, 'tacos')); }).join('<br>');
    }
    if(/more budget|deserves more/.test(q)){
      var more = (CTX.products || []).filter(function(p){ return p.spend > 0; }).sort(function(a,b){ return (b.roas || 0) - (a.roas || 0); }).slice(0, 3);
      if(!more.length) return 'No product data is loaded.';
      return 'More-budget candidates (highest ROAS with spend):<br>' + more.map(function(p){ return '<b>' + esc(nameOf(p)) + '</b> — ROAS ' + rx(p.roas) + ', spend ' + inr(p.spend) + ', revenue ' + inr(p.revenue); }).join('<br>');
    }
    if(/most efficient|efficient/.test(q)){
      var effP = (CTX.products || []).filter(function(p){ return p.spend > 0; }).sort(function(a,b){ return (b.roas || 0) - (a.roas || 0); })[0];
      if(!effP) return 'No product data is loaded.';
      return 'Most efficient product: <b>' + esc(nameOf(effP)) + '</b> — ROAS ' + rx(effP.roas) + ', ACOS ' + pc(effP.acos) + ', spend ' + inr(effP.spend) + ', revenue ' + inr(effP.revenue) + '.';
    }
    if(/ad spend but (zero|no).*sales|zero sales/.test(q)){
      var zp2 = (CTX.products || []).filter(function(p){ return p.spend > 0 && (!p.gmv || p.gmv === 0); });
      if(!zp2.length) return 'Every product with ad spend also has overall sales rows.';
      return 'Products with ad spend but no overall sales rows: <b>' + zp2.map(function(p){ return esc(nameOf(p)) + ' (spend ' + inr(p.spend) + ')'; }).join(', ') + '</b>.';
    }
    return entityBest('product', CTX.products || [], CTX.products_month || [], q);
  }
  if(/categor/.test(q)){
    if(/most products/.test(q)){
      var mp = bestBy(CTX.categories || [], 'products', 'max');
      if(!mp) return 'No category data is loaded.';
      return 'Most products: <b>' + esc(mp.name) + '</b> — ' + num(mp.products) + ' product(s).';
    }
    if(/focus on|focus.*next month/.test(q)){
      var fc = (CTX.categories || []).slice().sort(function(a,b){ return (b.roas || 0) - (a.roas || 0); })[0];
      if(!fc) return 'No category data is loaded.';
      return 'By the numbers, focus on <b>' + esc(fc.name) + '</b>: ROAS ' + rx(fc.roas) + ', TACOS ' + pc(fc.tacos) + ', revenue ' + inr(fc.revenue) + ' on spend ' + inr(fc.spend) + ', overall GMV ' + inr(fc.gmv) + '.';
    }
    return entityBest('category', CTX.categories || [], CTX.categories_month || [], q);
  }
  if(/city|cities/.test(q)){
    if(/top 5 cities|top five cities/.test(q)){
      var top5 = (CTX.cities || []).slice(0, 5);
      if(!top5.length) return 'No city data is loaded.';
      return 'Top 5 cities by GMV:<br>' + top5.map(function(c, i){ return (i + 1) + '. <b>' + esc(c.city) + '</b> — GMV ' + inr(c.gmv) + ', ' + num(c.units) + ' units, AOV ' + inr(c.aov); }).join('<br>');
    }
    if(/sales but no ad spend/.test(q)){
      var nsa = (CTX.cities || []).filter(function(c){ return c.gmv > 0 && (!c.spend || c.spend === 0); }).slice(0, 10);
      if(!nsa.length) return 'Every city with sales also has ad spend in the loaded files.';
      return 'Cities with sales but no ad spend: <b>' + nsa.map(function(c){ return esc(c.city) + ' (GMV ' + inr(c.gmv) + ')'; }).join(', ') + '</b>.';
    }
    return entityBest('city', CTX.cities || [], CTX.cities_month || [], q);
  }

  // ---- spend efficiency ----
  if(/wast|efficiency|budget/.test(q)){
    var zk4 = ((CTX.zero_sale || {}).keywords || {}).spend || 0;
    var zp4 = ((CTX.zero_sale || {}).products || {}).spend || 0;
    return 'Wasted spend: zero-order keywords <b>' + inr(zk4) + '</b>, zero-order products <b>' + inr(zp4) + '</b>. The lowest-ROAS campaigns are also worth a look — ask “Which campaign had the lowest ROAS this month?”';
  }

  // ---- data checks ----
  if(/match|reconcile|subset|recognis|overlap|dropped|no data|months with|data (issue|issues|check|quality|problem|gap)/.test(q)){
    if(/data (issue|issues|check|quality|problem|gap)/.test(q)){
      var lv = (CTX.checks || {}).levels || [];
      var un = (CTX.checks || {}).unrecognised || [];
      var ovv = (CTX.checks || {}).overlap || [];
      var gaps = CTX.gaps || [];
      var aw = CTX.ad_months_without_sales || [];
      var parts = [];
      if(lv.length){
        var byType = {};
        lv.forEach(function(l){ (byType[l.ad_type] = byType[l.ad_type] || []).push(l); });
        Object.keys(byType).forEach(function(ad){
          var nz = byType[ad].filter(function(l){ return (l.spend || 0) > 0 || (l.revenue || 0) > 0; });
          if(nz.length) parts.push('<b>' + esc(ad) + '</b> levels: ' + nz.map(function(l){ return l.level + ' ' + inr(l.spend); }).join(', '));
        });
      }
      parts.push(un.length ? 'Unrecognised files: ' + un.map(esc).join(', ') : 'Every uploaded file was recognised.');
      parts.push(ovv.length ? 'Overlap: ' + ovv.length + ' month(s) where a standalone file replaced report rows.' : 'No standalone/report overlap.');
      parts.push(gaps.length ? 'Months with no data: ' + gaps.map(esc).join(', ') : 'No gaps between dated months.');
      parts.push(aw.length ? 'Ad months without sales: ' + aw.map(esc).join(', ') + ' — TACOS cannot be computed for those months.' : 'Every ad month has sales data.');
      return 'Data checks:<br>' + parts.join('<br>');
    }
    if(/keyword.*subset|subset/.test(q)){
      var kwSpend = (CTX.checks.levels || []).filter(function(l){ return l.level === 'keyword'; })
        .reduce(function(a,l){ return a + (l.spend || 0); }, 0);
      var headSpend = (ov.spend || 0);
      var pct = headSpend ? Math.round(kwSpend / headSpend * 100) : 0;
      return 'Yes — keyword rows are a subset by design: keyword spend ' + inr(kwSpend) + ' of headline spend ' + inr(headSpend) + ' (' + pct + '%).';
    }
    if(/not recognis|not recognised/.test(q)){
      var un = (CTX.checks || {}).unrecognised || [];
      if(!un.length) return 'Every uploaded file was recognised — nothing was skipped.';
      return 'Files not recognised: <b>' + un.map(esc).join(', ') + '</b>. They change no number; check the Data Checks tab for their columns.';
    }
    if(/overlap|dropped/.test(q)){
      var ov2 = (CTX.checks || {}).overlap || [];
      if(!ov2.length) return 'No standalone file overlapped with the performance report in the loaded data.';
      return 'Overlap (standalone files win over the report):<br>' + ov2.map(function(o){ return '<b>' + esc(o.ad_type || '') + ' ' + esc(o.month || '') + '</b> — ' + num(o.rows_dropped) + ' report rows dropped, spend ' + inr(o.spend_dropped) + ', revenue ' + inr(o.revenue_dropped); }).join('<br>');
    }
    if(/months with no data|which months.*no data/.test(q)){
      var gaps = CTX.gaps || [];
      if(!gaps.length) return 'Every month between the first and last dated month has data.';
      return 'Months with no data: <b>' + gaps.map(esc).join(', ') + '</b>.';
    }
    if(/ad data but no sales/.test(q)){
      var aw = CTX.ad_months_without_sales || [];
      if(!aw.length) return 'Every month with ad data also has sales data.';
      return 'Months with ad data but no sales data: <b>' + aw.map(esc).join(', ') + '</b> — TACOS cannot be computed for those months.';
    }
    if(/match|reconcile|short versus|short vs/.test(q)){
      var levels = (CTX.checks || {}).levels || [];
      if(!levels.length) return 'No ad data is loaded to reconcile.';
      var out = 'Level totals (all loaded data):<br>';
      var byType = {};
      levels.forEach(function(l){ (byType[l.ad_type] = byType[l.ad_type] || []).push(l); });
      Object.keys(byType).forEach(function(ad){
        var rows = byType[ad];
        var nz = rows.filter(function(l){ return (l.spend || 0) > 0 || (l.revenue || 0) > 0; });
        if(!nz.length) return;
        var camp = rows.filter(function(l){ return l.level === 'campaign'; })[0];
        out += '<b>' + esc(ad) + '</b>: ' + nz.map(function(l){ return l.level + ' ' + inr(l.spend) + ' / ' + inr(l.revenue); }).join(' · ') + '.';
        if(camp){
          nz.forEach(function(l){
            if(l.level !== 'campaign' && l.spend !== null){
              var d = Math.round((l.spend || 0) - (camp.spend || 0));
              if(d !== 0) out += ' ' + l.level + ' is ' + inr(Math.abs(d)) + (d < 0 ? ' short' : ' above') + ' vs Campaign.';
            }
          });
        }
        out += '<br>';
      });
      return out;
    }
    return fallbackAnswer();
  }

  return fallbackAnswer();
}

// ---------- wiring ----------
(function(){
  var input = document.getElementById('qa-input');
  var answerEl = document.getElementById('qa-answer');
  var statusEl = document.getElementById('qa-mic-status');
  var micBtn = document.getElementById('qa-mic');
  var histEl = document.getElementById('qa-history');
  var hist = [];
  function stripHtml(s){ var d = document.createElement('div'); d.innerHTML = s; return d.textContent || ''; }
  function renderHistory(){
    if(!hist.length){ histEl.innerHTML = ''; return; }
    histEl.innerHTML = '<b>Recent questions</b><br>' + hist.map(function(h){
      var plain = stripHtml(h.a);
      if(plain.length > 160) plain = plain.slice(0, 160) + '…';
      return '• <b>' + esc(h.q) + '</b><br><span style="color:#6B7280;">' + esc(plain) + '</span>';
    }).join('<br>');
  }
  function speak(text){
    if(!SPEAK || !('speechSynthesis' in window)) return;
    try{
      window.speechSynthesis.cancel();
      var plain = stripHtml(text).replace(/₹/g, 'rupees ').replace(/[•·—–]/g, ' ').replace(/\s+/g, ' ').trim();
      if(plain.length > 600) plain = plain.slice(0, 600) + '…';
      var u = new SpeechSynthesisUtterance(plain);
      u.lang = 'en-IN';
      window.speechSynthesis.speak(u);
    }catch(e){}
  }
  function ask(q){
    q = (q || '').trim();
    if(!q) return;
    var a = answer(q);
    answerEl.innerHTML = a;
    hist.unshift({q: q, a: a});
    hist = hist.slice(0, 5);
    renderHistory();
    speak(a);
  }
  var chipsEl = document.getElementById('qa-chips');
  (CTX.suggested || []).forEach(function(s){
    var b = document.createElement('button');
    b.className = 'qa-chip'; b.textContent = s;
    b.onclick = function(){ input.value = s; ask(s); };
    chipsEl.appendChild(b);
  });
  document.getElementById('qa-ask').onclick = function(){ ask(input.value); };
  input.addEventListener('keydown', function(e){ if(e.key === 'Enter'){ ask(input.value); } });
  var SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if(SR){
    var rec = new SR();
    rec.lang = 'en-IN'; rec.interimResults = false; rec.maxAlternatives = 1;
    micBtn.onclick = function(){
      try{ statusEl.textContent = 'Listening… speak now.'; micBtn.classList.add('listening'); rec.start(); }
      catch(e){ statusEl.textContent = 'Mic is busy — please try again in a moment.'; }
    };
    rec.onresult = function(e){
      var q = e.results[0][0].transcript;
      input.value = q; ask(q);
    };
    rec.onerror = function(e){ statusEl.textContent = 'Could not hear that — please try again or type your question.'; micBtn.classList.remove('listening'); };
    rec.onend = function(){ statusEl.textContent = 'Tap the mic and ask, or type below.'; micBtn.classList.remove('listening'); };
  }else{
    micBtn.style.display = 'none';
    statusEl.textContent = 'Voice input is not supported in this browser — type your question below.';
  }
})();
"""

QA_HTML = """<div id="qa-root" style="font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif;color:#1E1B4B;max-width:900px;">
<style>
#qa-root .qa-mic{width:64px;height:64px;border-radius:50%;border:none;background:#4338CA;color:#fff;font-size:28px;cursor:pointer;box-shadow:0 2px 8px rgba(67,56,202,.35);}
#qa-root .qa-mic.listening{background:#D97706;}
#qa-root .qa-input{flex:1;min-width:220px;padding:10px 12px;border:1px solid #C7D2FE;border-radius:8px;font-size:15px;}
#qa-root .qa-ask{padding:10px 18px;border:none;border-radius:8px;background:#4338CA;color:#fff;font-size:15px;font-weight:600;cursor:pointer;}
#qa-root .qa-chip{margin:4px 6px 0 0;padding:6px 12px;border:1px solid #C7D2FE;border-radius:16px;background:#fff;color:#4338CA;font-size:13px;cursor:pointer;}
#qa-root .qa-answer{margin-top:14px;padding:14px 16px;background:#fff;border:1px solid #E0E7FF;border-radius:8px;font-size:15px;line-height:1.55;min-height:60px;}
#qa-root .qa-hist{margin-top:14px;font-size:13px;color:#4B5563;}
#qa-root .qa-hist b{color:#312E81;}
</style>
<div style="display:flex;align-items:center;gap:12px;">
<button id="qa-mic" class="qa-mic" title="Tap and speak your question">🎙️</button>
<span id="qa-mic-status" style="font-size:13px;color:#6B7280;">Tap the mic and ask, or type below.</span>
</div>
<div style="display:flex;gap:8px;margin-top:12px;">
<input id="qa-input" class="qa-input" type="text" placeholder="Ask about campaigns, months, products, inventory…" autocomplete="off">
<button id="qa-ask" class="qa-ask">Ask</button>
</div>
<div id="qa-chips" style="margin-top:6px;"></div>
<div id="qa-answer" class="qa-answer">Ask me anything about the uploaded data — for example, “Which month had the best ROAS, and why?”</div>
<div id="qa-history" class="qa-hist"></div>
<script>
const CTX = __QA_JSON__;
const SPEAK = __SPEAK__;
__QA_JS__
</script>
</div>"""


def voice_assistant_html(ctx, speak=True):
    """Component HTML for the voice assistant.

    The JSON context is embedded with "<" escaped so a "</script>"
    sequence can never break out of the component. All answering is
    rule-based JavaScript over that JSON — no API key, no network calls,
    nothing is sent anywhere.
    """
    qa_json = json.dumps(ctx, ensure_ascii=False).replace("<", "\\u003c")
    html = QA_HTML.replace("__QA_JSON__", qa_json)
    html = html.replace("__QA_JS__", QA_JS)
    html = html.replace("__SPEAK__", "true" if speak else "false")
    return html


# --------------------------------------------------------------------------
# UI
# --------------------------------------------------------------------------
CSS = """
<style>
.stApp {
    background-color: #F7F7FC;
}
h1, h2 {
    color: #312E81 !important;
}
.metric-card {
    background: #ffffff;
    border: 1px solid #E0E7FF;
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
    color: #4338CA;
    font-size: 10px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.05em;
    margin-bottom: 2px;
    white-space: nowrap;
}
.metric-value {
    color: #1E1B4B;
    font-size: 15px;
    font-weight: 700;
    line-height: 1.1;
    white-space: nowrap;
}
.metric-sub {
    color: #6B7280;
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
.stButton button {
    background-color: #4338CA !important;
    color: #ffffff !important;
    border: 1px solid #4338CA !important;
}
.stButton button span,
.stButton button p {
    color: #ffffff !important;
}
.stDownloadButton button {
    background-color: #D97706 !important;
    color: #ffffff !important;
    border: 1px solid #D97706 !important;
}
.stDownloadButton button span,
.stDownloadButton button p {
    color: #ffffff !important;
}
div[data-testid="stPills"] {
    flex-wrap: wrap;
    gap: 6px;
}
div[data-testid="stPills"] button[aria-pressed="false"] {
    background-color: #ffffff !important;
    color: #4338CA !important;
    border: 1px solid #C7D2FE !important;
}
div[data-testid="stPills"] button[aria-pressed="false"] span,
div[data-testid="stPills"] button[aria-pressed="false"] p,
div[data-testid="stPills"] button[aria-pressed="false"] div {
    color: #4338CA !important;
}
div[data-testid="stPills"] button[aria-pressed="true"] {
    background-color: #4338CA !important;
    color: #ffffff !important;
    border-color: #4338CA !important;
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
    "🎙️ Voice Assistant",
]


def main():
    st.set_page_config(page_title=APP_TITLE, page_icon="📊", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    st.title("📊 Zepto Ads, Sales & Inventory Analysis")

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
    # away without scrolling back to the top.
    if "nav" not in st.session_state:
        st.session_state.nav = NAV_OPTIONS[0]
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
            # Month selector — only when the sales data spans more than one
            # month. The month applies to the sales side only: inventory is
            # an undated snapshot.
            sales_months = month_options(sales)
            if len(sales_months) > 1:
                inv_month_label = st.selectbox(
                    "Month", [lab for _, lab in sales_months],
                    index=len(sales_months) - 1, key="inv_month",
                )
                inv_month_key = {lab: k for k, lab in sales_months}[inv_month_label]
            else:
                inv_month_key = sales_months[0][0] if sales_months else None
                inv_month_label = sales_months[0][1] if sales_months else "—"
            # Product multiselect — filters every Inv view below. Ad-only
            # products (ads but no inventory/sales rows) are listed too, so
            # the product-wise summary can show them with overall 0.
            inv_names = set(inv["SKU_Name"].dropna().unique()) | set(
                sales["SKU_Name"].dropna().unique()
            )
            if not ads.empty and inv_month_key is not None:
                pa_m = ads[
                    (ads["Level"] == "product")
                    & (ads["MonthKey"] == inv_month_key)
                ]
                # Only ad-only products add a new option: an ad ProductName
                # is the base name without the pack size, so a name for a
                # SKU already in inventory/sales would be a dead duplicate.
                known_codes = set(inv["SKU_Code"].dropna().unique()) | set(
                    sales["SKU_Number"].dropna().unique()
                )
                ad_only = pa_m[~pa_m["ProductID"].isin(known_codes)]
                inv_names |= set(ad_only["ProductName"].dropna().unique())
            inv_names = sorted(n for n in inv_names if n)
            sel_products = st.multiselect(
                "Products", inv_names, default=inv_names, key="inv_products",
                help="Show only these products in every table below. "
                "Clearing the selection shows all products.",
            )
            sel_set = set(sel_products) if sel_products else set(inv_names)
            _, _, window_label_m, partial_m = sales_window_for_month(sales, inv_month_key)
            st.caption(
                f"Month: {inv_month_label}. Sales window for DRR: {window_label_m}. "
                "Inventory is an undated snapshot, so the month applies to the "
                "sales side only. DRR (est.) = units sold in the window / days "
                "in the window; DOH (est.) = inventory units / DRR."
            )
            if partial_m:
                st.warning(f"Partial trailing day excluded from DRR: {partial_m}")

            # ---- Region-wise summary --------------------------------------
            st.subheader("Region-wise inventory (DRR / DOH)")
            region_tbl, _, _, _ = region_inv_table(sales, inv, inv_month_key, sel_set)
            if region_tbl.empty:
                st.info("No regions for the selected products.")
            else:
                st.dataframe(region_tbl, width="stretch", hide_index=True)
                st.caption("Click a column header to sort largest to smallest, and again to reverse it.")

            # ---- Region -> Products ---------------------------------------
            st.subheader("Region → Products")
            for region in region_tbl["Region"]:
                rp = region_product_table(sales, inv, inv_month_key, region, sel_set)
                with st.expander(f"{region} — {len(rp)} product(s)"):
                    if rp.empty:
                        st.info("No products for this region.")
                    else:
                        st.dataframe(rp, width="stretch", hide_index=True)

            # ---- Product -> Regions ---------------------------------------
            st.subheader("Product → Regions")
            if "inv_open_product" not in st.session_state:
                st.session_state.inv_open_product = None
            open_prod = st.session_state.inv_open_product
            if open_prod not in sel_set:
                open_prod = None
                st.session_state.inv_open_product = None
            prod_list = sorted(sel_set)
            cols = st.columns(3)
            for i, name in enumerate(prod_list):
                with cols[i % 3]:
                    if st.button(name, key=f"inv_prod_{i}", use_container_width=True):
                        st.session_state.inv_open_product = (
                            None if open_prod == name else name
                        )
            open_prod = st.session_state.inv_open_product
            if open_prod:
                pr = product_region_table(sales, inv, inv_month_key, open_prod)
                st.markdown(f"**Regions for {open_prod}**")
                if pr.empty:
                    st.info("No regions for this product.")
                else:
                    st.dataframe(pr, width="stretch", hide_index=True)

            # ---- Product-wise summary -------------------------------------
            st.subheader("Product-wise summary")
            prod_sum, prod_note = product_inv_summary(
                ads, sales, inv, inv_month_key, sel_set
            )
            if prod_sum.empty:
                st.info("No products for the selected month and filters.")
            else:
                st.dataframe(prod_sum, width="stretch", hide_index=True)
                st.caption(prod_note)
                st.download_button(
                    "Download product-wise summary (CSV)",
                    data=prod_sum.to_csv(index=False).encode("utf-8"),
                    file_name="zepto_inv_product_summary.csv",
                    mime="text/csv",
                    key="inv_prod_summary_csv",
                )

            # ---- Per-SKU overview (existing) ------------------------------
            st.subheader("Per-SKU inventory overview")
            inv_tbl, _, _, city_detail = inv_overview(
                sales, inv, month_key=inv_month_key
            )
            if not inv_tbl.empty and sel_set:
                inv_tbl = inv_tbl[inv_tbl["SKU Name"].isin(sel_set)]
            if not city_detail.empty and sel_set:
                city_detail = city_detail[city_detail["SKU Name"].isin(sel_set)]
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

    # ======================== VOICE ASSISTANT ==============================
    elif nav == "🎙️ Voice Assistant":
        st.header("Voice Assistant")
        st.caption(
            "Ask about your uploaded data in plain words — by voice or by "
            "typing. Answers are computed from your files by rules, not by "
            "an AI model, so there is no API key and nothing is sent anywhere."
        )
        voice_on = st.toggle("Voice assistant", value=True, key="voice_toggle")
        speak_on = st.toggle("Speak answers aloud", value=True, key="voice_speak_toggle")
        if not voice_on:
            st.info("Voice assistant is off. Switch it on above to ask questions.")
        else:
            st.caption(
                "Voice input works in Chrome and Edge. In other browsers, "
                "type your question. No API key is needed — answers are "
                "computed from your uploaded files."
            )
            qa_ctx = build_qa_context(
                ads, sales, inv, ads_h, sources=sources, overlap_log=overlap_log)
            components.html(
                voice_assistant_html(qa_ctx, speak_on),
                height=860, scrolling=True,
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
            "bg_color": "#E0E7FF", "font_color": "#0F172A", "bold": True,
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
