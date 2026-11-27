# Facebook Ad Campaign Funnel, Cost Efficiency & Conversion Analysis

![Project Banner](screenshots/banner.webp)

![Project Type](https://img.shields.io/badge/Project_Type-Hybrid_Analytics-blue)
![Primary Language](https://img.shields.io/badge/Primary_Language-Python_%7C_Excel_Formulas-blue)
![Analytics Tools](https://img.shields.io/badge/Analytics_Tools-Microsoft_Excel_%7C_Canva-orange)
![Data Processing](https://img.shields.io/badge/Data_Processing-Pandas_%7C_NumPy_%7C_PivotTables-informational)
![Visualization Tools](https://img.shields.io/badge/Visualization_Tools-Excel_Charts_%7C_Canva-purple)
![Dashboard Platform](https://img.shields.io/badge/Dashboard_Platform-Microsoft_Excel-green)
![Dataset Format](https://img.shields.io/badge/Dataset_Format-CSV_%2F_XLSX-green)
![Project Status](https://img.shields.io/badge/Project_Status-Completed-success)
![Project Year](https://img.shields.io/badge/Project_Year-2026-blue)
![License](https://img.shields.io/badge/License-MIT-yellow)

## Project Overview

This project delivers an end-to-end funnel, cost efficiency, and conversion quality audit of **1,143 Facebook Ad records** over a 14-day campaign window (`17–30 August 2017`), combining Python statistical verification with an automated, dark-mode interactive Microsoft Excel dashboard. The analysis recovers a critical two-column CSV schema shift affecting **382 high-spend records** (`$39,084.99`, or `66.58%` of total ad spend), evaluates full-funnel conversion drop-offs from impressions to approved conversions, exposes a statistically significant CTR-versus-CPA demographic paradox, and produces an actionable budget reallocation plan supported by a 15-slide executive presentation.

## Business Understanding

Paid social advertising performance is frequently misjudged when teams optimize for upstream traffic metrics such as Click-Through Rate (`CTR`) and Cost per Click (`CPC`) instead of downstream validated outcomes (`Approved Conversion` and effective `CPA Approved`). In this campaign dataset, heavy spend disparities across campaigns, demographic cohorts, spend tiers, and interest codes—compounded by an undocumented CSV export schema shift—created substantial risk of misreporting and budget waste.

- **Business Problem:** High click volume did not translate proportionally into approved conversions, while `33.42%` of raw CSV rows (`382` records) suffered a two-column left shift that omitted `campaign_id` and `fb_campaign_id`, threatening to distort overall spend and conversion reporting.
- **Objective 1 — Full-Funnel Evaluation:** Quantify stage-by-stage volume and conversion efficiency across `Impressions → Clicks → Total Conversion → Approved Conversion` using weighted aggregate ratios.
- **Objective 2 — Cost Efficiency Benchmarking:** Measure `CTR`, `CPC`, `CPM`, `Click-to-Conversion Rate`, `Approval Rate`, `CPA Total`, and `CPA Approved` across campaign groups (`916`, `936`, `1178`, and `Unrecorded (Shifted)`).
- **Objective 3 — Audience & Spend Tier Diagnostics:** Evaluate `age × gender` segments, `spend_tier` brackets, and `interest1` targeting codes to isolate diminishing returns and high-spend, zero-approved waste.
- **Objective 4 — Executive Decision Enablement:** Deliver a single-page interactive Excel dashboard (`tbl_ads`, 7 PivotTables, 4 synchronized Slicers) and a 15-slide Canva executive presentation.

## Dataset & Data Sources

All analytical stages trace back to a single ad-level CSV export covering 14 consecutive days (`17–30 August 2017`) where each row represents one unique `ad_id` (`reporting_start == reporting_end` for 100% of records). The raw file is preserved untouched, while schema-realigned and feature-engineered datasets power the Python statistical pipeline and Excel workbook.

| Dataset | Source | Period | Rows | Columns | Format |
| :--- | :--- | :--- | ---: | ---: | :--- |
| [data.csv](dataset/data.csv) | Raw Facebook Ads campaign export | 2017-08-17 to 2017-08-30 | 1,143 | 15 | CSV |
| [data_cleaned.csv](dataset/data_cleaned.csv) | Realigned & ISO-standardized via Python | 2017-08-17 to 2017-08-30 | 1,143 | 16 | CSV |
| [data_transformed.csv](dataset/data_transformed.csv) | Enriched analytical table with KPIs & tiers | 2017-08-17 to 2017-08-30 | 1,143 | 33 | CSV |
| [Facebook_Ad_Campaign_Funnel_Dashboard.xlsx](dashboard/excel/Facebook_Ad_Campaign_Funnel_Dashboard.xlsx) | Automated Excel COM workbook (`tbl_ads`, `Model_Pivot`, `Dashboard`) | 2017-08-17 to 2017-08-30 | 1,143 | 29 | XLSX |

## Tech Stack

| Category | Technology | Purpose |
| :--- | :--- | :--- |
| Programming & ETL | Python (`pandas`, `numpy`) | Raw data profiling, two-column schema realignment, date standardization, and feature engineering |
| Statistical Testing | SciPy (`scipy.stats`) | Non-parametric hypothesis testing (`Mann-Whitney U`, `Kruskal-Wallis H`) and correlation analysis (`Pearson`, `Spearman`) |
| BI & Dashboarding | Microsoft Excel (COM Automation) | Native Excel Table (`tbl_ads`), 7 PivotTables with Calculated Fields, 4 Slicers, combo charts, and conditional formatting |
| Build Automation | PowerShell & Windows WinRT PDF | End-to-end workbook generation (`02_build_excel_dashboard.ps1`) and `2800 × 1980` px A3 landscape PNG rendering |
| Executive Storytelling | Canva | 15-slide dark-mode executive presentation exported to `.pptx`, `.pdf`, and `.webp` |

## Analytical Workflow

The project follows the standardized 10-stage Data Analytics lifecycle. Each stage is documented in its dedicated Markdown report under `reports/` and cross-verified against [analysis_metrics.json](script/analysis_metrics.json).

| No. | Workflow | Status | Documentation |
| :-: | :--- | :--- | :--- |
| 1 | Business Understanding | Mandatory — Completed | [01. Business Understanding.md](reports/01.%20Business%20Understanding.md) |
| 2 | Data Understanding & Inspection | Mandatory — Completed | [02. Data Understanding.md](reports/02.%20Data%20Understanding.md) |
| 3 | Data Profiling & Quality Assessment | Mandatory — Completed | [03. Data Profiling & Quality Assessment.md](reports/03.%20Data%20Profiling%20%26%20Quality%20Assessment.md) |
| 4 | Data Cleaning | Conditional — Completed | [04. Data Cleaning.md](reports/04.%20Data%20Cleaning.md) |
| 5 | Data Transformation & Preparation | Conditional — Completed | [05. Data Transformation.md](reports/05.%20Data%20Transformation.md) |
| 6 | Exploratory Data Analysis (EDA) | Mandatory — Completed | [06. Exploratory Data Analysis (EDA).md](reports/06.%20Exploratory%20Data%20Analysis%20%28EDA%29.md) |
| 7 | Statistical Analysis | Conditional — Completed | [07. Data Analysis.md](reports/07.%20Data%20Analysis.md) |
| 8 | Data Visualization | Mandatory — Completed | [08. Data Visualization.md](reports/08.%20Data%20Visualization.md) |
| 9 | Insight Generation & Interpretation | Mandatory — Completed | [09. Business Insights & Recommendations.md](reports/09.%20Business%20Insights%20%26%20Recommendations.md) |
| 10 | Reporting & Business Recommendation | Mandatory — Completed | [10. Data Analysis Presentation.md](reports/10.%20Data%20Analysis%20Presentation.md) |

## Data Cleaning

Structural profiling revealed that rows `762–1,143` (`382` records, `ad_id 1121594–1314415`) lacked `campaign_id` and `fb_campaign_id` in the raw CSV export, shifting all subsequent 10 fields two columns to the left and leaving `total_conversion` and `approved_conversion` as `NaN`. Rather than dropping these records—which held `$39,084.99` (`66.58%`) of total ad spend and `494` (`45.78%`) of approved conversions—[01_prepare_and_analyze.py](script/01_prepare_and_analyze.py) realigned every shifted field and preserved raw values with zero record loss.

| Quality Dimension | Before Cleaning (`data.csv`) | After Cleaning (`data_cleaned.csv`) | Action Taken |
| :--- | ---: | ---: | :--- |
| Total Records / Columns | 1,143 rows / 15 cols | 1,143 rows / 16 cols | Preserved all records; added `is_schema_shifted` flag (`0`/`1`) |
| Nulls in Conversion Columns | 382 (`33.42%`) | 0 (`0.00%`) | Realigned 2-column left shift across all 382 affected rows |
| `age` & `gender` Domain Validity | Contaminated (`44` & `63` unique values) | 100% valid (`4` age bands, `2` genders) | Mapped shifted values back to `age`, `gender`, and `interest1–3` |
| Recorded Spend / Approved Conv | `$19,620.24` / `585` | `$58,705.23` / `1,079` | Restored `$39,084.99` spend and `494` approved conversions |
| Duplicate `ad_id` & Funnel Logic | 0 duplicates | 100% valid (`imp >= clicks`, `tc >= ac`) | Automated invariant assertions verified in Python |

1. Detect shifted rows dynamically via `total_conversion.isna()` (`382` records matching `ad_id >= 1121594`).
2. Reconstruct all 10 shifted columns (`age` through `approved_conversion`) and assign explicit labels `campaign_id = "Unrecorded (Shifted)"` and `fb_campaign_id = "Unrecorded"` without guessing missing IDs.
3. Standardize `reporting_start` and `reporting_end` from `DD/MM/YYYY` to ISO `YYYY-MM-DD`, enforce integer types on count fields, round `spent` to 6 decimals, and retain all statistical IQR outliers and zero-click conversions (`207` rows) as valid ad-attribution observations.

## Data Transformation & Preparation

To support dynamic aggregation without ratio-averaging distortion, [01_prepare_and_analyze.py](script/01_prepare_and_analyze.py) and [02_build_excel_dashboard.ps1](script/02_build_excel_dashboard.ps1) construct analytical segmentation attributes, native Excel formulas (`W:AC` in `tbl_ads`), and 7 PivotTable Calculated Fields on a shared `PivotCache` in `Model_Pivot`.

| Transformation Artifact | Scope / Logic | Analytical Purpose |
| :--- | :--- | :--- |
| `campaign_label` & `campaign_status` | Maps `916`, `936`, `1178`, and `Unrecorded (Shifted)`; flags tagged vs. shifted rows | Enables side-by-side campaign and data-lineage filtering via Slicers |
| `spend_tier` | Bins `spent` into `Zero Spend ($0)`, `Low ($0.01-$10)`, `Medium ($10.01-$50)`, `High (>$50)` | Evaluates budget concentration and diminishing returns across spend scales |
| `interest_tier` | Splits bimodal `interest1` into `Core (2-66)` (`1,048` ads) vs. `Extended (100-114)` (`95` ads) | Isolates behavioral differences between core and extended interest cohorts |
| `reporting_day_name` & `reporting_week` | Extracts day name and ISO week (`2017-W33` to `2017-W35`) | Supports temporal aggregation across the 14-day campaign window |
| 7 Excel Calculated Fields | `SUM(numerator) / SUM(denominator)` for `CTR`, `CPC`, `CPM`, `ClickToConv`, `ApprovalRate`, `CPATotal`, `CPAApproved` | Ensures weighted aggregate KPIs update accurately under any Slicer filter |

1. Derive calendar attributes (`reporting_day_name`, `reporting_week`), campaign labels, and tier buckets (`spend_tier`, `interest_tier`).
2. Populate row-level zero-safe Excel formulas (`=IF(denom>0, ..., 0)`) in `Data_Transformed` (`tbl_ads`, 29 columns in workbook).
3. Build 7 synchronized PivotTables (`pt_kpi`, `pt_daily`, `pt_campaign`, `pt_segment`, `pt_interest`, `pt_spend_tier`, `pt_seg_chart`) on `Model_Pivot` driven by weighted Calculated Fields.

## Statistical Analysis

Because all funnel metrics exhibit strong right-skewness (skewness `2.71–5.10`), non-parametric rank-based tests (**Mann-Whitney U** and **Kruskal-Wallis H**) alongside **Pearson ($r$)** and **Spearman ($\rho$)** correlations were executed in `scipy.stats` to validate demographic and campaign differences.

| Test / Metric | Variables & Groups | Statistic | $p$-value / Value | Statistical Interpretation |
| :--- | :--- | :---: | :---: | :--- |
| **Mann-Whitney U** | `CTR`: Male (`0.0136%` med) vs. Female (`0.0207%` med) | $U = 104,512.5$ | $p = 5.85 \times 10^{-26}$ | Highly significant: female audiences click at higher rates |
| **Mann-Whitney U** | `CPA Approved` (`appr > 0`): Male (`$17.55` med) vs. Female (`$31.77` med) | $U = 35,442.5$ | $p = 0.00063$ | Highly significant: male audiences convert at substantially lower CPA |
| **Kruskal-Wallis H** | `CTR` across 4 age groups (`30-34` to `45-49`) | $H = 185.98$ | $p = 4.51 \times 10^{-40}$ | Highly significant: CTR increases monotonically with age |
| **Kruskal-Wallis H** | `Approved Conv` across 4 age groups | $H = 3.64$ | $p = 0.303$ | Not significant on raw per-ad count; cost disparity emerges in spend-normalized CPA |
| **Kruskal-Wallis H** | `Approved Conv` across 4 campaign groups | $H = 116.21$ | $p = 5.06 \times 10^{-25}$ | Highly significant variation in approved conversions across campaigns |
| **Spearman Rank ($\rho$)** | `clicks` vs. `spent` / `spent` vs. `approved_conversion` | $\rho = 0.9980$ / $0.4080$ | — | Near-deterministic CPC billing (`0.9980`), but weak monotonic conversion scaling (`0.4080`) |

```python
# Excerpt from script/01_prepare_and_analyze.py
m_ctr = df_trans.loc[(df_trans["gender"] == "M") & (df_trans["impressions"] > 0), "ctr"].dropna()
f_ctr = df_trans.loc[(df_trans["gender"] == "F") & (df_trans["impressions"] > 0), "ctr"].dropna()
u_ctr = stats.mannwhitneyu(m_ctr, f_ctr, alternative="two-sided")

m_cpa = df_trans.loc[(df_trans["gender"] == "M") & (df_trans["approved_conversion"] > 0), "cpa_approved"].dropna()
f_cpa = df_trans.loc[(df_trans["gender"] == "F") & (df_trans["approved_conversion"] > 0), "cpa_approved"].dropna()
u_cpa = stats.mannwhitneyu(m_cpa, f_cpa, alternative="two-sided")
```

## Data Dictionary

Key fields from [data_cleaned.csv](dataset/data_cleaned.csv) and [data_transformed.csv](dataset/data_transformed.csv) used in the analytical model and Excel dashboard:

| Field | Data Type | Description |
| :--- | :--- | :--- |
| `ad_id` | Integer (`int64`) | Unique advertisement identifier (`1,143` unique ads) |
| `reporting_start` / `reporting_end` | Date (`YYYY-MM-DD`) | Single-day reporting window (`2017-08-17` to `2017-08-30`) |
| `campaign_id` | String | Advertiser campaign ID (`916`, `936`, `1178`, or `Unrecorded (Shifted)`) |
| `fb_campaign_id` | String | Facebook internal campaign/ad-set identifier (`488` IDs + `Unrecorded`) |
| `is_schema_shifted` | Integer (`0`/`1`) | Audit flag marking the `382` records recovered from two-column CSV shift |
| `age` | String | Target demographic age bracket (`30-34`, `35-39`, `40-44`, `45-49`) |
| `gender` | String | Target audience gender (`M` = Male, `F` = Female) |
| `interest1`, `interest2`, `interest3` | Integer (`int64`) | Primary, secondary, and tertiary audience interest targeting codes |
| `impressions` | Integer (`int64`) | Total ad impressions served (`213,434,828` aggregate) |
| `clicks` | Integer (`int64`) | Total ad clicks recorded (`38,165` aggregate) |
| `spent` | Float (`float64`) | Ad spend in USD (`$58,705.23` aggregate) |
| `total_conversion` | Integer (`int64`) | Initial conversion events after viewing or clicking (`3,264` aggregate) |
| `approved_conversion` | Integer (`int64`) | Validated final conversions (`1,079` aggregate) |
| `spend_tier` | String | Per-ad spend classification (`Zero Spend ($0)`, `Low ($0.01-$10)`, `Medium ($10.01-$50)`, `High (>$50)`) |
| `interest_tier` | String | Bimodal `interest1` grouping: `Core (2-66)` vs. `Extended (100-114)` |
| `cpa_approved` | Float (`USD`) | Effective cost per approved conversion (`spent / approved_conversion`) |

## Dashboard

The interactive executive dashboard provides marketing leadership and performance media buyers with single-screen visibility into full-funnel conversion efficiency, campaign and demographic disparities, spend-tier diminishing returns, and zero-approved budget waste. Built programmatically in **Microsoft Excel** via COM automation ([02_build_excel_dashboard.ps1](script/02_build_excel_dashboard.ps1)), the workbook binds all visual components to a shared PivotCache over Excel Table `tbl_ads`.

![Facebook Ad Campaign Funnel Interactive Excel Dashboard](dashboard/exports/dashboard_excel_full-page.png)

Rendered at `2800 × 1980` px in an A3 landscape dark-mode layout (`#0B1120` canvas), the full-page dashboard follows a top-down analytical hierarchy: four global Slicers sit directly beneath the metadata header, followed by six dynamic KPI summary cards, five dual-axis combo charts (daily trend, campaign efficiency, age × gender paradox, top-10 `interest1` spend vs. CPA, and spend-tier diminishing returns), an `Age × Gender` matrix table enhanced with Teal Data Bars and a 3-Color CPA scale, and bottom panels summarizing evidence-based insights, prioritized actions, and KPI definitions.

**Key Performance Indicators (KPIs):**
- **Total Ad Spend:** `$58,705.23` across `1,143` ads (`66.6%` concentrated in `Unrecorded (Shifted)` records).
- **Total Impressions & CPM:** `213,434,828` impressions delivered at an average CPM of `$0.28` (`$0.2750`).
- **Total Clicks, CTR & CPC:** `38,165` clicks yielding a weighted `0.018%` (`0.0179%`) CTR and `$1.54` (`$1.5382`) CPC.
- **Total Conversions & Click-to-Conv:** `3,264` initial conversions representing an `8.55%` (`8.6%`) click-to-conversion rate (`CPA Total: $17.99`).
- **Approved Conversions & Approval Rate:** `1,079` validated conversions achieving a `33.06%` (`33.1%`) approval rate.
- **Effective CPA Approved:** `$54.41` weighted acquisition cost per approved conversion (`197,808` impressions per approved conversion).

**Interactive Features & Slicers:**
- **Campaign Slicer (`campaign_label`):** Filter dynamically across `Campaign 916`, `Campaign 936`, `Campaign 1178`, and `Unrecorded (Shifted)`.
- **Age Group Slicer (`age`):** Isolate performance for `30-34`, `35-39`, `40-44`, and `45-49` cohorts.
- **Gender Slicer (`gender`):** Compare `M` and `F` segments across every chart and KPI card simultaneously.
- **Spend Tier Slicer (`spend_tier`):** Segment ads by `Zero Spend ($0)`, `Low ($0.01-$10)`, `Medium ($10.01-$50)`, and `High (>$50)`.
- **Cross-Pivot Synchronization & Conditional Formatting:** All four Slicers control all 7 PivotTables in `Model_Pivot`, while the `Age × Gender` matrix applies `SUMIFS` formulas with dynamic Data Bars on `Appr` and a green-yellow-red color scale on `CPA Appr`.

**Deliverable & Access Links:**
- **Dashboard Source Workbook:** [Facebook_Ad_Campaign_Funnel_Dashboard.xlsx](dashboard/excel/Facebook_Ad_Campaign_Funnel_Dashboard.xlsx)
- **Full-Page Dashboard Export:** [dashboard_excel_full-page.png](dashboard/exports/dashboard_excel_full-page.png)
- **Dashboard Automation Script:** [02_build_excel_dashboard.ps1](script/02_build_excel_dashboard.ps1)

## Data Visualizations

Analytical findings and strategic recommendations are structured into a 15-slide dark-mode executive visual narrative (`Slide 01` through `Slide 15`) designed in Canva to guide stakeholders from problem framing and schema recovery through statistical segmentation and prioritized action planning:

### Slide 01 — Cover Slide: Executive Performance Review

![Slide 01 — Cover Slide: Executive Performance Review](screenshots/Slide%2001.webp)

The opening cover slide establishes the executive review identity for **Facebook Ad Campaign Funnel, Cost Efficiency & Conversion Analysis**, specifying the 14-day observation window (`17–30 August 2017`) and analyst attribution. Its clean dark-navy and emerald visual system introduces the dual focus on conversion funnel diagnostics and acquisition cost efficiency.

### Slide 02 — Executive Summary

![Slide 02 — Executive Summary](screenshots/Slide%2002.webp)

The executive summary distills headline funnel KPIs—`213.43M` impressions across `1,143` ads, `1,079` approved conversions (`33.06%` approval rate), `$54.41` CPA Approved on `$58,705.23` spend, and `$14,754` in zero-approved waste (`25.1%` of budget)—into four top-level metric cards. Three diagnostic callouts immediately surface the core project findings: the `382`-row schema shift absorbing `66.6%` of spend, the CTR-versus-CPA paradox, and `559` non-converting ads draining a quarter of total budget.

### Slide 03 — Business Context & Problem Statement

![Slide 03 — Business Context & Problem Statement](screenshots/Slide%2003.webp)

This process-flow visual contrasts upstream traffic efficiency (`CTR / CPC`) against the downstream quality gap (`Approval Rate: 33.06%`) and ultimate business outcome (`CPA Approved`), illustrating why cheap clicks fail to guarantee acquisition efficiency. Below the funnel bridge, two risk cards highlight the `33.4%` schema-shifted reporting blind spot and the need for conversion-quality-based budget reallocation.

### Slide 04 — Business Objectives & Analytical Questions

![Slide 04 — Business Objectives & Analytical Questions](screenshots/Slide%2004.webp)

Five structured question cards frame the analytical investigation for media buyers and leadership: end-to-end funnel health, inter-campaign efficiency, demographic (`age × gender`) value, diminishing returns across spend tiers, and scalable `interest1` targeting codes. Each question directly maps to a dedicated PivotTable view and chart in the Excel dashboard.

### Slide 05 — Dataset Overview & Scope

![Slide 05 — Dataset Overview & Scope](screenshots/Slide%2005.webp)

Four scope cards summarize the analytical grain and coverage: `1,143` unique `ad_id` records across `14` consecutive days (`17–30 August 2017`), `4 × 2` demographic segments, and `64` unique `interest1` codes. A dedicated limitation banner clarifies that no order revenue or AOV data is present—precluding `ROAS` calculation—and that observed relationships represent descriptive associations rather than causal proof.

### Slide 06 — Data Quality & Preparation

![Slide 06 — Data Quality & Preparation](screenshots/Slide%2006.webp)

This data-lineage diagram traces the automated recovery pipeline (`Raw CSV: 1,143 rows → Detect: 382 shifted → Recover: +2 column shift`), showing how structural realignment prevented the loss of `$39,084.99` in ad spend and `494` approved conversions. Supporting audit cards verify `0` duplicate `ad_id` entries and isolate `76` approved conversions occurring on `0`-click rows due to view-through or delayed attribution.

### Slide 07 — Analytical Methodology & Approach

![Slide 07 — Analytical Methodology & Approach](screenshots/Slide%2007.webp)

A 10-step workflow grid outlines the progression from raw ingestion and schema auditing (`Steps 1–4`) through KPI derivation, PivotTable modeling, Slicer integration, and visualization (`Steps 5–8`) to non-parametric statistical testing and strategic recommendations (`Steps 9–10`). The footer confirms the hybrid toolchain linking Microsoft Excel (`tbl_ads`, 7 PivotTables, 4 Slicers, Conditional Formatting) with `Mann-Whitney U` and `Kruskal-Wallis H` verification.

### Slide 08 — Overall Performance Overview

![Slide 08 — Overall Performance Overview](screenshots/Slide%2008.webp)

The macro funnel visualization quantifies progressive volume attrition from `213,434,828` impressions to `38,165` clicks (`CTR 0.018%`, `CPC $1.54`), `3,264` total conversions (`Click-to-Conv 8.55%`), and `1,079` approved conversions (`Approval 33.06%`, `CPA $54.41`). Framing this drop-off in unit terms reveals that every `100,000` impressions yield roughly `18` clicks and only `0.5` approved conversions, pinpointing post-click conversion as the primary bottleneck.

### Slide 09 — Key Findings I: Campaign Group Efficiency

![Slide 09 — Key Findings I: Campaign Group Efficiency](screenshots/Slide%2009.webp)

The campaign spend bar chart paired with KPI callout cards contrasts tagged campaigns against the unrecorded shifted cohort: `Campaign 916` (`$6.24` CPA Approved) and `Campaign 936` (`$15.81`) deliver strong acquisition efficiency, and `Campaign 1178` scales to `378` approved conversions at `$43.85` CPA. Conversely, the `Unrecorded (Shifted)` block consumes `66.58%` (`$39,084.99`) of total budget while suffering a `6.11%` click-to-conversion rate and the worst `CPA Approved` (`$79.12`).

### Slide 10 — Key Findings II: Demographic Paradox (Age × Gender)

![Slide 10 — Key Findings II: Demographic Paradox (Age × Gender)](screenshots/Slide%2010.webp)

This `4 × 2` heatmap matrix maps `CPA Approved` across all eight `Age × Gender` cohorts, contrasting the top-performing `30–34 Male` segment (`$25.55` CPA, `18.52%` click-to-conversion, `299` approved) against the costliest `45–49 Female` segment (`$119.94` CPA, `4.23%` click-to-conversion). Despite recording the highest `CTR` (`0.0246%`), `45–49 Female` is `4.69×` more expensive per approved conversion than `30–34 Male`, proving that high click engagement masks severe downstream drop-off.

### Slide 11 — Key Findings III: Spend Tiers, Interest Disparity & Waste

![Slide 11 — Key Findings III: Spend Tiers, Interest Disparity & Waste](screenshots/Slide%2011.webp)

Dual bar comparisons illustrate severe diminishing returns as per-ad spend scales—`CPA Approved` jumps nearly ninefold from `Low ($0.01–$10)` at `$8.62` and `Medium ($10.01–$50)` at `$39.36` to `High (>$50)` at `$74.92`—alongside sharp targeting divergence between `Interest 29` (`$38.22` CPA) and `Interest 27` (`$95.85` CPA) at comparable `~$5,000` spend levels. A bottom alert banner highlights `559` ads (`48.9%` of total ads) generating zero approved conversions while burning `$14,754.42` (`25.1%` of total spend).

### Slide 12 — Business Insights & Strategic Implications

![Slide 12 — Business Insights & Strategic Implications](screenshots/Slide%2012.webp)

A side-by-side strategic shift diagram urges marketing teams to retire upstream traffic optimization (`CTR ↑`, `CPC ↓`, cheap clicks) in favor of downstream value optimization (`CPA Approved ↓`, `Approval Rate ↑`, business outcomes). The supporting takeaway underscores that without schema-shift governance, media-buying decisions can appear analytically precise while steering budget in the wrong direction.

### Slide 13 — Business Recommendations & Prioritized Action Plan

![Slide 13 — Business Recommendations & Prioritized Action Plan](screenshots/Slide%2013.webp)

Five color-coded action cards organize execution into immediate `P1` safeguards and medium-term `P2` optimizations: enforcing a `$50` stop-loss rule on zero-approved ads (`$14,754` reallocation pool), validating CSV export schemas prior to ingestion, shifting `20–30%` of budget toward `30–34` cohorts and `Campaign 936/1178`, switching to conversion bidding with landing-page audits for `Interest 27`, and integrating revenue data for `ROAS` tracking.

### Slide 14 — Conclusion & Next Steps

![Slide 14 — Conclusion & Next Steps](screenshots/Slide%2014.webp)

Three numbered strategic pillars—`01 Cut Waste` (eliminate the `25.1%` non-converting spend), `02 Shift Focus` (scale low-CPA demographic and campaign winners), and `03 Trust Data` (enforce schema governance and revenue tracking)—synthesize the investigation into a concise executive close. The slide reinforces that sustainable funnel performance starts with outcome-aligned KPIs and verified data pipelines.

### Slide 15 — Appendix: KPI Definitions & Statistical Notes

![Slide 15 — Appendix: KPI Definitions & Statistical Notes](screenshots/Slide%2015.webp)

The technical appendix documents exact mathematical definitions for `CTR`, `CPC`, `CPM`, `CPA`, `Conversion Rate`, `Approval Rate`, and `Schema Shift`, ensuring alignment across analysts and stakeholders. Right-hand reference panels summarize the `Mann-Whitney U` and `Kruskal-Wallis H` verification methodology (`p < 0.001` demographic significance with non-causal caveats) and flag the top-5 highest-spend zero-approved ads for immediate audit.

## Key Findings & Insights

- **Critical Schema Shift Concealed 66.58% of Ad Spend:** `382` raw CSV rows (`33.42%`) were shifted two columns left due to missing `campaign_id` and `fb_campaign_id` fields, masking `$39,084.99` in spend and `494` approved conversions (`45.78%` of total outcomes).
- **Post-Click Conversion Is the Primary Funnel Bottleneck:** Out of `213,434,828` impressions, `38,165` clicks (`CTR 0.0179%`) yielded `3,264` initial conversions (`8.55%` click-to-conversion) and `1,079` approved conversions (`33.06%` approval rate), resulting in `$54.41` aggregate `CPA Approved`.
- **Statistically Significant CTR-vs.-CPA Demographic Paradox:** Older cohorts and female audiences clicked significantly more often (`Mann-Whitney U` gender CTR $p = 5.85 \times 10^{-26}$; `Kruskal-Wallis H` age CTR $p = 4.51 \times 10^{-40}$), yet converted worse downstream (`CPA Approved`: `45-49 F` at `$119.94` vs. `30-34 M` at `$25.55`, a `4.69×` cost gap).
- **Sharp Diminishing Returns in High-Spend Ads:** Ads spending `>$50` (`320` ads) consumed `85.00%` (`$49,899.35`) of total budget while delivering `61.72%` of approved conversions at `$74.92` CPA—`8.69×` costlier than `Low ($0.01-$10)` ads (`$8.62` CPA).
- **Quarter of Budget Wasted on Zero-Approved Ads:** `559` ads (`48.91%` of all ads) generated `0` approved conversions while consuming `$14,754.42` (`25.13%` of total spend), led by `ad_id 1122265` (`$541.70`, `367` clicks, `0` approved).
- **Targeting Efficiency Divergence at Equal Spend:** At comparable `~$5,000` spend levels, `interest1 = 29` produced `132` approved conversions (`43.14%` approval, `$38.22` CPA) versus `interest1 = 27` with only `54` approved conversions (`22.50%` approval, `$95.85` CPA).

| Finding | Evidence / Metric | Interpretation |
| :--- | :--- | :--- |
| Schema-shifted campaign block underperforms | `$39,084.99` spend (`66.58%`), `6.11%` C2C, `$79.12` CPA vs. `$33.54` tagged | Unattributed high-budget block drives aggregate CPA inflation |
| `30-34 Male` outperforms `45-49 Female` | `$25.55` CPA (`299` approved) vs. `$119.94` CPA (`112` approved) | Upstream CTR (`0.0246%` for `45-49 F`) misleads click-based bidding |
| Spend concentration & Pareto skew | Top `10%` ads (`115`) take `53.08%` spend for `38.18%` approved | Heavy budget concentration experiences audience saturation |
| Zero-approved ad waste | `559` ads (`48.91%`), `$14,754.42` spend (`25.13%`), `0` approved | Immediate stop-loss candidate pool without historical outcome loss |
| View-through / delayed attribution | `207` rows (`0` clicks, `$0` spend) record `212` total & `76` approved conv | Attribution lag requires weighted aggregate ratios over row means |

## Reporting & Business Recommendations

Aggregate campaign performance shows strong downstream optimization headroom: eliminating non-converting spend and shifting optimization from click volume (`CTR` / `CPC`) toward validated outcomes (`CPA Approved` and `Approval Rate`) can materially lower acquisition cost, subject to audience saturation limits and future revenue/AOV verification.

1. **[P1 — Immediate] Enforce Automated Stop-Loss Rules on Zero-Approved Ads:** Pause or review ads exceeding `$50` spend (~1× current aggregate `CPA Approved`) with `0` approved conversions, starting with the top-5 waste ads (`ad_id 1122265, 1122304, 1122112, 1122209, 1314389`), targeting a reduction in `Zero-Approved Spend Share` from `25.13%` to `<12%`.
2. **[P1 — Immediate] Repair Facebook Ads CSV Ingestion & Schema Validation:** Add pre-ingestion schema assertions (`15` columns, `0` shifted rows, valid `campaign_id` and `fb_campaign_id` types) so `66.6%` of campaign spend never enters reporting unattributed.
3. **[P1 — Short-Term] Reallocate 20–30% of Budget to High-Efficiency Cohorts:** Gradually shift spend from `45-49 F` (`$119.94` CPA) and inefficient `Unrecorded (Shifted)` high-spend ads into `30-34 M/F`, `35-39 M`, and `Campaign 936 / 1178`, monitoring weekly CPA saturation toward a `<$42` aggregate target.
4. **[P2 — Medium-Term] Switch to Conversion Bidding & Audit `Interest 27`:** Replace link-click optimization with conversion-event bidding on `40-44` and `45-49` segments, and audit ad creative-to-landing-page alignment for `interest1 = 27` (`22.50%` approval) while scaling `interest1 = 29, 15, 20`.
5. **[P2 — Medium-Term] Integrate Order Value & Revenue Tracking:** Capture transaction revenue and Average Order Value (`AOV`) per `ad_id` so future optimization balances `CPA Approved` against true `ROAS` and net profitability across age cohorts.

## Analysis Presentation

The executive presentation synthesizes the entire 10-stage analytical audit, statistical validation, Excel dashboard architecture, and prioritized roadmap into a cohesive **15-slide dark-mode deck** (`1920 × 1080` px) created in Canva and exported in both PowerPoint and PDF deliverables.

- **Deck Coverage:** Executive Summary, Business Problem & 5 Analytical Questions, Dataset Scope & Limitations, 382-Row Schema Recovery, 10-Step Methodology, Macro Funnel Cascade, Campaign & Demographic Paradox Findings, Spend Tier & Interest Diagnostics, Metric Shift Implications, P1/P2 Action Plan, and Technical Statistical Appendix.
- **PowerPoint Presentation:** [Facebook Ad Campaign Funnel, Cost Efficiency & Conversion Analysis.pptx](Facebook%20Ad%20Campaign%20Funnel%2C%20Cost%20Efficiency%20%26%20Conversion%20Analysis.pptx)
- **PDF Presentation:** [Facebook Ad Campaign Funnel, Cost Efficiency & Conversion Analysis.pdf](Facebook%20Ad%20Campaign%20Funnel%2C%20Cost%20Efficiency%20%26%20Conversion%20Analysis.pdf)
- **Canva Interactive Links:** [View Presentation](https://www.canva.com/d/BKyMHOCzmXRNAc-) | [Edit Design in Canva](https://www.canva.com/d/xos_pnjjGTZuYSo)

## Reproducibility & Execution

Both the Python data-preparation/statistical pipeline and the PowerShell Excel COM dashboard builder can be reproduced locally from the repository root on Windows with Python and Microsoft Excel installed.

1. **Clone the repository and navigate to the project root:**
   ```bash
   git clone https://github.com/weztcy/Facebook-Ad-Campaign-Funnel-Cost-Efficiency-Conversion-Analysis.git
   cd "Facebook-Ad-Campaign-Funnel-Cost-Efficiency-Conversion-Analysis"
   ```
2. **Install Python analytical dependencies (`pandas`, `numpy`, `scipy`):**
   ```bash
   pip install pandas numpy scipy
   ```
3. **Run the Python profiling, cleaning, transformation, and statistical testing script:**
   ```bash
   python script/01_prepare_and_analyze.py
   ```
   This regenerates `dataset/data_cleaned.csv`, `dataset/data_transformed.csv`, and `script/analysis_metrics.json` while leaving `dataset/data.csv` untouched.
4. **Rebuild the Excel workbook and high-resolution dashboard PNG (Windows + Microsoft Excel required):**
   ```powershell
   powershell -ExecutionPolicy Bypass -File script/02_build_excel_dashboard.ps1
   ```
5. **Inspect the interactive deliverables:** Open [Facebook_Ad_Campaign_Funnel_Dashboard.xlsx](dashboard/excel/Facebook_Ad_Campaign_Funnel_Dashboard.xlsx) in Microsoft Excel to test the four synchronized Slicers on the `Dashboard` sheet, or review the 10-stage documentation in [reports/](reports/).

## Contributing

Contributions that enhance data validation checks, extend statistical attribution modeling, or improve dashboard accessibility are welcome. Please follow the standard workflow below:

1. Fork the repository.
2. Create a feature branch for your proposed change.
3. Implement your updates while keeping raw dataset files unmodified.
4. Validate Python outputs (`script/01_prepare_and_analyze.py`) and Excel recalculation consistency.
5. Commit and push your branch with clear commit messages.
6. Open a pull request detailing the motivation, changes, and verification results.

## License

This project is licensed under the MIT License.
See the [LICENSE](LICENSE) file for details.

## Author & Contact

**Yohanes Dimas Pratama**

- GitHub: [github.com/weztcy](https://github.com/weztcy)
- Portfolio: [yohanesdimas.com](https://yohanesdimas.com)
- LinkedIn: [linkedin.com/in/yohanes-dimas](https://www.linkedin.com/in/yohanes-dimas)
