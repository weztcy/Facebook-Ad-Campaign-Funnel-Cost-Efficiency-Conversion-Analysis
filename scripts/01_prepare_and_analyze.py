"""
Stage 2-7 Data Profiling, Cleaning, Transformation, EDA, and Statistical Analysis
Project: Facebook Ad Campaign Funnel, Cost Efficiency & Conversion Analysis
Input:  dataset/data.csv (raw, preserved intact)
Output: dataset/data_cleaned.csv, dataset/data_transformed.csv, reports/analysis_metrics.json
"""

import json
from pathlib import Path
import numpy as np
import pandas as pd
from scipy import stats

ROOT = Path(__file__).resolve().parent.parent
RAW_PATH = ROOT / "dataset" / "data.csv"
CLEAN_PATH = ROOT / "dataset" / "data_cleaned.csv"
TRANS_PATH = ROOT / "dataset" / "data_transformed.csv"
METRICS_PATH = ROOT / "script" / "analysis_metrics.json"


def profile_raw(df_raw: pd.DataFrame) -> dict:
    """Profile raw dataset prior to schema realignment."""
    shifted_mask = df_raw["total_conversion"].isna()
    return {
        "rows": int(len(df_raw)),
        "cols": int(df_raw.shape[1]),
        "columns": list(df_raw.columns),
        "duplicate_rows": int(df_raw.duplicated().sum()),
        "duplicate_ad_id": int(df_raw["ad_id"].duplicated().sum()),
        "normal_rows": int((~shifted_mask).sum()),
        "shifted_rows": int(shifted_mask.sum()),
        "shifted_pct": round(float(shifted_mask.mean() * 100), 2),
        "raw_nulls": {k: int(v) for k, v in df_raw.isna().sum().items()},
        "raw_campaign_id_counts": {str(k): int(v) for k, v in df_raw["campaign_id"].value_counts().items()},
        "reporting_start_eq_end": bool((df_raw["reporting_start"] == df_raw["reporting_end"]).all()),
        "unique_dates": sorted(df_raw["reporting_start"].unique().tolist()),
    }


def clean_dataset(df_raw: pd.DataFrame) -> pd.DataFrame:
    """Realign the 382 column-shifted rows while preserving all 1,143 rows and raw values."""
    df = df_raw.copy()
    shifted_mask = df["total_conversion"].isna()

    normal = df.loc[~shifted_mask].copy()
    normal["is_schema_shifted"] = 0
    normal["campaign_id"] = normal["campaign_id"].astype(str).str.strip()
    normal["fb_campaign_id"] = normal["fb_campaign_id"].astype(str).str.strip()

    shifted = df.loc[shifted_mask].copy()
    realigned = pd.DataFrame({
        "ad_id": shifted["ad_id"].astype(int),
        "reporting_start": shifted["reporting_start"],
        "reporting_end": shifted["reporting_end"],
        "campaign_id": "Unrecorded (Shifted)",
        "fb_campaign_id": "Unrecorded",
        "age": shifted["campaign_id"].astype(str).str.strip(),
        "gender": shifted["fb_campaign_id"].astype(str).str.strip(),
        "interest1": pd.to_numeric(shifted["age"], errors="raise").astype(int),
        "interest2": pd.to_numeric(shifted["gender"], errors="raise").astype(int),
        "interest3": shifted["interest1"].astype(int),
        "impressions": shifted["interest2"].astype(float),
        "clicks": shifted["interest3"].astype(int),
        "spent": shifted["impressions"].astype(float),
        "total_conversion": shifted["clicks"].astype(float),
        "approved_conversion": shifted["spent"].astype(float),
        "is_schema_shifted": 1,
    })

    cleaned = pd.concat([normal, realigned], ignore_index=True)

    # Standardize types and ISO dates
    cleaned["reporting_start"] = pd.to_datetime(cleaned["reporting_start"], format="%d/%m/%Y").dt.strftime("%Y-%m-%d")
    cleaned["reporting_end"] = pd.to_datetime(cleaned["reporting_end"], format="%d/%m/%Y").dt.strftime("%Y-%m-%d")
    for col in ["ad_id", "interest1", "interest2", "interest3", "impressions", "clicks", "total_conversion", "approved_conversion", "is_schema_shifted"]:
        cleaned[col] = cleaned[col].astype("int64")
    cleaned["spent"] = cleaned["spent"].round(6)

    # Reorder columns cleanly
    cols = [
        "ad_id", "reporting_start", "reporting_end", "campaign_id", "fb_campaign_id",
        "is_schema_shifted", "age", "gender", "interest1", "interest2", "interest3",
        "impressions", "clicks", "spent", "total_conversion", "approved_conversion"
    ]
    cleaned = cleaned[cols].sort_values("ad_id").reset_index(drop=True)
    return cleaned


def transform_dataset(df_clean: pd.DataFrame) -> pd.DataFrame:
    """Create derived KPIs, funnel flags, and analytical segments."""
    df = df_clean.copy()
    dt = pd.to_datetime(df["reporting_start"])
    df["reporting_day_name"] = dt.dt.day_name()
    df["reporting_week"] = "2017-W" + dt.dt.isocalendar().week.astype(str)

    df["campaign_label"] = df["campaign_id"].map({
        "916": "Campaign 916",
        "936": "Campaign 936",
        "1178": "Campaign 1178",
        "Unrecorded (Shifted)": "Unrecorded (Shifted)"
    })
    df["campaign_status"] = np.where(df["is_schema_shifted"] == 1, "Unrecorded Campaign (Shifted Rows)", "Tagged Campaign")

    # Interest bucket (based on observed bimodal distribution: <=66 vs >=100)
    df["interest_tier"] = np.where(df["interest1"] >= 100, "Extended (100-114)", "Core (2-66)")

    # Row-level KPIs (safe zero handling -> NaN where denominator is 0)
    df["ctr"] = np.where(df["impressions"] > 0, df["clicks"] / df["impressions"], np.nan)
    df["cpc"] = np.where(df["clicks"] > 0, df["spent"] / df["clicks"], np.nan)
    df["cpm"] = np.where(df["impressions"] > 0, (df["spent"] / df["impressions"]) * 1000.0, np.nan)
    df["click_to_conv_rate"] = np.where(df["clicks"] > 0, df["total_conversion"] / df["clicks"], np.nan)
    df["approval_rate"] = np.where(df["total_conversion"] > 0, df["approved_conversion"] / df["total_conversion"], np.nan)
    df["cpa_total"] = np.where(df["total_conversion"] > 0, df["spent"] / df["total_conversion"], np.nan)
    df["cpa_approved"] = np.where(df["approved_conversion"] > 0, df["spent"] / df["approved_conversion"], np.nan)

    # Spend & conversion activity flags
    df["has_clicks"] = (df["clicks"] > 0).astype(int)
    df["has_spend"] = (df["spent"] > 0).astype(int)
    df["has_total_conv"] = (df["total_conversion"] > 0).astype(int)
    df["has_approved_conv"] = (df["approved_conversion"] > 0).astype(int)
    df["spend_tier"] = pd.cut(
        df["spent"],
        bins=[-0.001, 0.0, 10.0, 50.0, 1000.0],
        labels=["Zero Spend ($0)", "Low ($0.01-$10)", "Medium ($10.01-$50)", "High (>$50)"]
    ).astype(str)

    return df


def agg_metrics(g: pd.DataFrame) -> pd.Series:
    """Aggregate additive metrics and compute weighted ratio KPIs."""
    imp = g["impressions"].sum()
    clk = g["clicks"].sum()
    sp = g["spent"].sum()
    tc = g["total_conversion"].sum()
    ac = g["approved_conversion"].sum()
    return pd.Series({
        "ads": int(len(g)),
        "impressions": int(imp),
        "clicks": int(clk),
        "spent": round(float(sp), 2),
        "total_conversion": int(tc),
        "approved_conversion": int(ac),
        "ctr_pct": round(float(clk / imp * 100), 4) if imp > 0 else 0.0,
        "cpc": round(float(sp / clk), 4) if clk > 0 else 0.0,
        "cpm": round(float(sp / imp * 1000), 4) if imp > 0 else 0.0,
        "click_to_conv_pct": round(float(tc / clk * 100), 2) if clk > 0 else 0.0,
        "approval_rate_pct": round(float(ac / tc * 100), 2) if tc > 0 else 0.0,
        "cpa_total": round(float(sp / tc), 2) if tc > 0 else 0.0,
        "cpa_approved": round(float(sp / ac), 2) if ac > 0 else 0.0,
        "imp_per_approved": round(float(imp / ac), 1) if ac > 0 else 0.0,
    })


def iqr_outliers(s: pd.Series) -> dict:
    q1 = float(s.quantile(0.25))
    q3 = float(s.quantile(0.75))
    iqr = q3 - q1
    upper = q3 + 1.5 * iqr
    lower = q1 - 1.5 * iqr
    cnt = int(((s > upper) | (s < lower)).sum())
    return {
        "q1": round(q1, 4), "median": round(float(s.median()), 4), "q3": round(q3, 4),
        "iqr": round(iqr, 4), "upper_fence": round(upper, 4), "outlier_count": cnt,
        "outlier_pct": round(cnt / len(s) * 100, 2),
        "min": round(float(s.min()), 4), "max": round(float(s.max()), 4),
        "mean": round(float(s.mean()), 4), "std": round(float(s.std()), 4),
        "skew": round(float(s.skew()), 4),
    }


def main():
    df_raw = pd.read_csv(RAW_PATH)
    raw_prof = profile_raw(df_raw)

    df_clean = clean_dataset(df_raw)
    df_clean.to_csv(CLEAN_PATH, index=False)

    df_trans = transform_dataset(df_clean)
    df_trans.to_csv(TRANS_PATH, index=False)

    # Overall and subset summaries
    overall_all = agg_metrics(df_trans).to_dict()
    overall_tagged = agg_metrics(df_trans[df_trans["is_schema_shifted"] == 0]).to_dict()
    overall_shifted = agg_metrics(df_trans[df_trans["is_schema_shifted"] == 1]).to_dict()

    # Check invariants on cleaned data
    validations = {
        "clean_rows": int(len(df_clean)),
        "clean_nulls": {k: int(v) for k, v in df_clean.isna().sum().items()},
        "impressions_ge_clicks": bool((df_clean["impressions"] >= df_clean["clicks"]).all()),
        "total_conv_ge_approved_conv": bool((df_clean["total_conversion"] >= df_clean["approved_conversion"]).all()),
        "zero_click_rows": int((df_clean["clicks"] == 0).sum()),
        "zero_spend_rows": int((df_clean["spent"] == 0).sum()),
        "zero_click_with_spend": int(((df_clean["clicks"] == 0) & (df_clean["spent"] > 0)).sum()),
        "zero_click_with_conv": int(((df_clean["clicks"] == 0) & (df_clean["total_conversion"] > 0)).sum()),
        "zero_spend_with_approved": int(((df_clean["spent"] == 0) & (df_clean["approved_conversion"] > 0)).sum()),
        "zero_total_conv_rows": int((df_clean["total_conversion"] == 0).sum()),
        "zero_approved_conv_rows": int((df_clean["approved_conversion"] == 0).sum()),
    }

    # Univariate distributions
    univariate = {
        col: iqr_outliers(df_trans[col])
        for col in ["impressions", "clicks", "spent", "total_conversion", "approved_conversion", "interest1", "interest2", "interest3"]
    }

    # Group aggregations
    by_campaign = df_trans.groupby("campaign_id", observed=True).apply(agg_metrics, include_groups=False).reset_index().to_dict("records")
    by_age = df_trans.groupby("age", observed=True).apply(agg_metrics, include_groups=False).reset_index().to_dict("records")
    by_gender = df_trans.groupby("gender", observed=True).apply(agg_metrics, include_groups=False).reset_index().to_dict("records")
    by_age_gender = df_trans.groupby(["age", "gender"], observed=True).apply(agg_metrics, include_groups=False).reset_index().to_dict("records")
    by_date = df_trans.groupby("reporting_start", observed=True).apply(agg_metrics, include_groups=False).reset_index().sort_values("reporting_start").to_dict("records")
    by_interest_tier = df_trans.groupby("interest_tier", observed=True).apply(agg_metrics, include_groups=False).reset_index().to_dict("records")
    by_spend_tier = df_trans.groupby("spend_tier", observed=True).apply(agg_metrics, include_groups=False).reset_index().to_dict("records")
    by_interest1_top10 = (
        df_trans.groupby("interest1", observed=True)
        .apply(agg_metrics, include_groups=False)
        .reset_index()
        .sort_values("spent", ascending=False)
        .head(15)
        .to_dict("records")
    )

    # Correlations (Spearman & Pearson on numeric metrics)
    corr_cols = ["impressions", "clicks", "spent", "total_conversion", "approved_conversion"]
    pearson = df_trans[corr_cols].corr(method="pearson").round(4).to_dict()
    spearman = df_trans[corr_cols].corr(method="spearman").round(4).to_dict()

    # Non-parametric statistical tests (since distributions are heavily right-skewed)
    # 1. Gender difference in CPA (among approved > 0) and CTR (impressions > 0)
    m_ctr = df_trans.loc[(df_trans["gender"] == "M") & (df_trans["impressions"] > 0), "ctr"].dropna()
    f_ctr = df_trans.loc[(df_trans["gender"] == "F") & (df_trans["impressions"] > 0), "ctr"].dropna()
    u_ctr = stats.mannwhitneyu(m_ctr, f_ctr, alternative="two-sided")

    m_cpa = df_trans.loc[(df_trans["gender"] == "M") & (df_trans["approved_conversion"] > 0), "cpa_approved"].dropna()
    f_cpa = df_trans.loc[(df_trans["gender"] == "F") & (df_trans["approved_conversion"] > 0), "cpa_approved"].dropna()
    u_cpa = stats.mannwhitneyu(m_cpa, f_cpa, alternative="two-sided")

    # 2. Age groups Kruskal-Wallis on CTR and approved_conversion
    age_groups = ["30-34", "35-39", "40-44", "45-49"]
    kw_ctr = stats.kruskal(*[df_trans.loc[df_trans["age"] == a, "ctr"].dropna() for a in age_groups])
    kw_app = stats.kruskal(*[df_trans.loc[df_trans["age"] == a, "approved_conversion"] for a in age_groups])

    # 3. Campaign Kruskal-Wallis on CTR, CPC (clicks > 0), approved_conversion
    camps = ["916", "936", "1178", "Unrecorded (Shifted)"]
    kw_camp_ctr = stats.kruskal(*[df_trans.loc[df_trans["campaign_id"] == c, "ctr"].dropna() for c in camps])
    kw_camp_app = stats.kruskal(*[df_trans.loc[df_trans["campaign_id"] == c, "approved_conversion"] for c in camps])

    stat_tests = {
        "mannwhitney_gender_ctr": {"U": round(float(u_ctr.statistic), 2), "p": float(u_ctr.pvalue), "m_median_pct": round(float(m_ctr.median()*100), 4), "f_median_pct": round(float(f_ctr.median()*100), 4)},
        "mannwhitney_gender_cpa_approved": {"U": round(float(u_cpa.statistic), 2), "p": float(u_cpa.pvalue), "m_median": round(float(m_cpa.median()), 2), "f_median": round(float(f_cpa.median()), 2)},
        "kruskal_age_ctr": {"H": round(float(kw_ctr.statistic), 4), "p": float(kw_ctr.pvalue)},
        "kruskal_age_approved_conv": {"H": round(float(kw_app.statistic), 4), "p": float(kw_app.pvalue)},
        "kruskal_campaign_ctr": {"H": round(float(kw_camp_ctr.statistic), 4), "p": float(kw_camp_ctr.pvalue)},
        "kruskal_campaign_approved_conv": {"H": round(float(kw_camp_app.statistic), 4), "p": float(kw_camp_app.pvalue)},
    }

    # Concentration / Pareto on spend and approved conversions
    df_sorted_sp = df_trans.sort_values("spent", ascending=False).reset_index(drop=True)
    top10pct_n = int(np.ceil(len(df_sorted_sp) * 0.10))
    top20pct_n = int(np.ceil(len(df_sorted_sp) * 0.20))
    pareto = {
        "top10pct_ads_count": top10pct_n,
        "top10pct_spend_share_pct": round(float(df_sorted_sp.head(top10pct_n)["spent"].sum() / df_trans["spent"].sum() * 100), 2),
        "top10pct_approved_share_pct": round(float(df_sorted_sp.head(top10pct_n)["approved_conversion"].sum() / df_trans["approved_conversion"].sum() * 100), 2),
        "top20pct_ads_count": top20pct_n,
        "top20pct_spend_share_pct": round(float(df_sorted_sp.head(top20pct_n)["spent"].sum() / df_trans["spent"].sum() * 100), 2),
        "top20pct_approved_share_pct": round(float(df_sorted_sp.head(top20pct_n)["approved_conversion"].sum() / df_trans["approved_conversion"].sum() * 100), 2),
        "zero_approved_ads_spend": round(float(df_trans.loc[df_trans["approved_conversion"] == 0, "spent"].sum()), 2),
        "zero_approved_ads_spend_pct": round(float(df_trans.loc[df_trans["approved_conversion"] == 0, "spent"].sum() / df_trans["spent"].sum() * 100), 2),
        "zero_approved_ads_count": int((df_trans["approved_conversion"] == 0).sum()),
    }

    # Top & bottom ads by approved_conversion and wasted spend
    top_ads = df_trans.sort_values(["approved_conversion", "spent"], ascending=[False, True]).head(5)[
        ["ad_id", "reporting_start", "campaign_id", "age", "gender", "interest1", "impressions", "clicks", "spent", "total_conversion", "approved_conversion"]
    ].to_dict("records")
    wasted_ads = df_trans[df_trans["approved_conversion"] == 0].sort_values("spent", ascending=False).head(5)[
        ["ad_id", "reporting_start", "campaign_id", "age", "gender", "interest1", "impressions", "clicks", "spent", "total_conversion", "approved_conversion"]
    ].to_dict("records")

    results = {
        "raw_profile": raw_prof,
        "validations": validations,
        "overall_all": overall_all,
        "overall_tagged": overall_tagged,
        "overall_shifted": overall_shifted,
        "univariate": univariate,
        "by_campaign": by_campaign,
        "by_age": by_age,
        "by_gender": by_gender,
        "by_age_gender": by_age_gender,
        "by_date": by_date,
        "by_interest_tier": by_interest_tier,
        "by_spend_tier": by_spend_tier,
        "by_interest1_top15": by_interest1_top10,
        "pearson": pearson,
        "spearman": spearman,
        "stat_tests": stat_tests,
        "pareto": pareto,
        "top_ads": top_ads,
        "wasted_ads": wasted_ads,
    }

    METRICS_PATH.write_text(json.dumps(results, indent=2), encoding="utf-8")
    print(json.dumps(results, indent=2))


if __name__ == "__main__":
    main()
