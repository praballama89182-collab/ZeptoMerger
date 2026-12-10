"""Zepto Ads, Sales & Inventory — Complete Analysis (v2).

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
