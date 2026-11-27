# Portfolio Project Data — Facebook Ad Campaign Funnel, Cost Efficiency & Conversion Analysis

- **Category:** `data-analysis` (`Data Analytics`)
- **Accent Color:** `emerald`
- **Target Assets Folder:** `public/images/projects/facebook_ad_campaign_funnel/`
- **Required Local Images:** `banner.webp`, `slide01.webp` .. `slide15.webp`

## TypeScript Data (`ProjectCaseStudy`)

```typescript
{
  "id": "facebook-ad-campaign-funnel-cost-efficiency-conversion-analysis",
  "code": "PRO-64 // DA-03",
  "title": "Facebook Ad Campaign Funnel, Cost Efficiency & Conversion Analysis",
  "category": "data-analysis",
  "categoryLabel": "Data Analytics",
  "year": "2026",
  "status": "Completed",
  "accentColor": "emerald",
  "repoUrl": "https://github.com/weztcy/Facebook-Ad-Campaign-Funnel-Cost-Efficiency-Conversion-Analysis",
  "license": "MIT License",
  "banner": "/images/projects/facebook_ad_campaign_funnel/banner.webp",
  "summary": "End-to-end Facebook Ads funnel audit recovering 382 shifted rows, exposing a 4.69x demographic CPA paradox, and targeting 25.1% wasted ad spend.",
  "projectDescription": "Audits 1,143 Facebook Ads records across a 14-day conversion funnel, recovering a 382-row CSV schema shift holding 66.58% of spend, validating demographic CPA disparities via non-parametric tests, and delivering an interactive Excel dashboard plus 15-slide deck.",
  "architectureSummary": "Raw CSV -> Python Schema Realignment & SciPy Audit -> Excel Table & PivotCache -> Interactive Slicer Dashboard -> 15-Slide Executive Deck",
  "techStack": [
    "Python",
    "Pandas",
    "NumPy",
    "SciPy",
    "Microsoft Excel",
    "PowerShell",
    "Canva"
  ],
  "telemetryMatrix": {
    "projectType": "Hybrid Data Analytics & BI",
    "targetPlatform": "Microsoft Excel & Python",
    "primaryDomain": "Digital Marketing & Ad Funnel",
    "architecturePipeline": "CSV -> Python ETL -> Excel Pivot",
    "testingAndAudit": "Verified",
    "projectStatus": "Completed",
    "projectYear": "2026"
  },
  "dataAnalyticsProjectInfo": {
    "projectType": "Funnel Audit & Excel BI Dashboard",
    "developmentStatus": "Completed",
    "analysisYear": "2026",
    "dataDomain": "Digital Advertising & Conversion Analytics",
    "projectCategory": "Data Analytics"
  },
  "dataAnalyticsBusinessContext": "Optimizing paid social campaigns solely for CTR and CPC masks severe downstream acquisition waste. Across 1,143 Facebook ads, high-click cohorts failed to convert efficiently, while a 382-row CSV schema shift omitted campaign IDs on 66.58% of total spend, creating urgent reporting blind spots.",
  "dataAnalyticsAnalyticalObjectives": [
    {
      "title": "Full-Funnel Drop-Off Quantification",
      "description": "Measure stage-by-stage volume and weighted conversion ratios from impressions through clicks and initial conversions to approved outcomes.",
      "targetMetric": "Click-to-Conv & Approval Rate"
    },
    {
      "title": "Campaign & Schema-Block Benchmarking",
      "description": "Compare acquisition efficiency across tagged campaigns 916, 936, and 1178 versus the recovered 382-row unrecorded shifted block.",
      "targetMetric": "CPA Approved (< $45)"
    },
    {
      "title": "Demographic & Interest Efficiency Audit",
      "description": "Evaluate age x gender cohorts and interest1 codes to determine whether high-CTR segments deliver proportional approved conversions.",
      "targetMetric": "CPA Approved & Approval Rate"
    },
    {
      "title": "Spend Scaling & Waste Isolation",
      "description": "Detect diminishing returns across ad spend tiers and quantify total budget consumed by zero-approved advertisements.",
      "targetMetric": "Zero-Approved Spend Share (< 12%)"
    }
  ],
  "dataAnalyticsDatasetOverview": {
    "dataSource": "Facebook Ads Campaign Export (dataset/data.csv & data_transformed.csv)",
    "dataPeriod": "August 17, 2017 - August 30, 2017 (14 Days)",
    "recordsCount": "1,143 Records",
    "variablesCount": "15 Raw / 33 Transformed",
    "description": "Ad-level daily performance dataset tracking unique ad IDs, campaign identifiers, age and gender demographics, three interest targeting codes, impressions, clicks, USD ad spend, total conversions, and approved conversions."
  },
  "dataAnalyticsDataPreparation": [
    {
      "step": "01",
      "title": "Two-Column Schema Shift Recovery",
      "description": "Detected 382 rows (33.42%) shifted two columns left due to missing campaign_id and fb_campaign_id, realigning all 10 shifted fields and restoring $39,084.99 spend and 494 approved conversions.",
      "badge": "Schema Repair"
    },
    {
      "step": "02",
      "title": "ISO Date & Numeric Type Standardization",
      "description": "Converted DD/MM/YYYY reporting dates to ISO YYYY-MM-DD, enforced 64-bit integers on count columns, added is_schema_shifted audit flags, and validated 100% funnel hierarchy invariants.",
      "badge": "Standardization"
    },
    {
      "step": "03",
      "title": "Feature Engineering & Spend Tiering",
      "description": "Derived spend_tier (Zero, Low, Medium, High), bimodal interest_tier (Core 2-66 vs. Extended 100-114), campaign labels, ISO weeks, and zero-safe row-level funnel ratios.",
      "badge": "Feature Engineering"
    },
    {
      "step": "04",
      "title": "PivotCache & Weighted Calculated Fields",
      "description": "Constructed 7 Excel PivotTables on a shared PivotCache with 7 weighted Calculated Fields (SUM numerator / SUM denominator) to prevent ratio-averaging bias across Slicer filters.",
      "badge": "BI Modeling"
    }
  ],
  "analyticalMethodology": {
    "summary": "Because all funnel metrics exhibit heavy right-skewness (2.71-5.10), this study pairs weighted aggregate ratio modeling in Excel PivotTables with non-parametric Mann-Whitney U, Kruskal-Wallis H, Pearson, Spearman, and Pareto concentration analyses in Python.",
    "methods": [
      {
        "name": "Weighted Funnel Ratio Aggregation",
        "description": "Computed aggregate CTR, CPC, CPM, Click-to-Conversion Rate, Approval Rate, and CPA Approved via PivotTable Calculated Fields rather than unweighted row averages.",
        "badge": "Funnel Modeling"
      },
      {
        "name": "Mann-Whitney U & Kruskal-Wallis H Tests",
        "description": "Verified statistical significance of CTR and CPA differences across gender (p < 0.001), age groups (p < 0.001 for CTR), and campaign groups (p < 0.001).",
        "badge": "Non-Parametric Testing"
      },
      {
        "name": "Pareto Concentration & Waste Audit",
        "description": "Ranked all 1,143 ads by spend to quantify top-decile budget concentration (53.08% spend) and isolate 559 ads yielding zero approved conversions.",
        "badge": "Pareto Analysis"
      },
      {
        "name": "Multi-Dimensional Segmentation Matrix",
        "description": "Cross-tabulated age x gender cohorts, four spend tiers, and top-10 interest1 codes using synchronized Excel Slicers and conditional formatting.",
        "badge": "Segmentation"
      }
    ]
  },
  "analysisWorkflow": {
    "summary": "Executed a reproducible 10-stage workflow from raw CSV schema auditing and Python statistical verification to COM-automated Excel dashboarding and executive presentation delivery.",
    "steps": [
      {
        "stepNumber": "01",
        "phase": "Business Framing",
        "title": "Business Understanding",
        "description": "Defined funnel KPIs, scope boundaries (no Revenue/ROAS), and six business questions targeting conversion drop-offs and cost efficiency."
      },
      {
        "stepNumber": "02",
        "phase": "Data Inspection",
        "title": "Data Understanding & Profiling",
        "description": "Audited 1,143 ad records, confirming 0 duplicate ad IDs, 14-day coverage, heavy right-skewness, and 382 schema-shifted rows."
      },
      {
        "stepNumber": "03",
        "phase": "Data Cleaning",
        "title": "Schema Realignment & Validation",
        "description": "Restored $39,084.99 spend and 494 approved conversions across shifted records while preserving 207 zero-click attribution rows."
      },
      {
        "stepNumber": "04",
        "phase": "Preparation",
        "title": "Feature Engineering & Pivot Modeling",
        "description": "Generated 33 transformed columns, Excel Table tbl_ads, and 7 PivotTables with weighted Calculated Fields."
      },
      {
        "stepNumber": "05",
        "phase": "Quantitative Analysis",
        "title": "EDA & Non-Parametric Hypothesis Testing",
        "description": "Ran Spearman/Pearson correlations, Pareto waste audits, and Mann-Whitney U / Kruskal-Wallis H significance tests."
      },
      {
        "stepNumber": "06",
        "phase": "BI & Storytelling",
        "title": "Dark-Mode Excel Dashboard & 15-Slide Deck",
        "description": "Built a 1-page interactive Excel dashboard with 4 Slicers and delivered a 15-slide Canva presentation exported to PPTX and PDF."
      }
    ]
  },
  "dataAnalyticsPresentationSlides": [
    {
      "slideNumber": 1,
      "title": "Cover Slide: Executive Performance Review",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide01.webp"
    },
    {
      "slideNumber": 2,
      "title": "Executive Summary & Headline KPIs",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide02.webp"
    },
    {
      "slideNumber": 3,
      "title": "Business Context & Problem Statement",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide03.webp"
    },
    {
      "slideNumber": 4,
      "title": "Business Objectives & Five Analytical Questions",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide04.webp"
    },
    {
      "slideNumber": 5,
      "title": "Dataset Overview, Scope & Analytical Limitations",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide05.webp"
    },
    {
      "slideNumber": 6,
      "title": "Data Quality & 382-Row Schema Shift Recovery",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide06.webp"
    },
    {
      "slideNumber": 7,
      "title": "10-Stage Analytical Methodology & Toolchain",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide07.webp"
    },
    {
      "slideNumber": 8,
      "title": "Overall Conversion Funnel Performance Overview",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide08.webp"
    },
    {
      "slideNumber": 9,
      "title": "Campaign Group Spend vs. CPA Approved Efficiency",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide09.webp"
    },
    {
      "slideNumber": 10,
      "title": "Demographic Paradox: CTR vs. CPA Approved Matrix",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide10.webp"
    },
    {
      "slideNumber": 11,
      "title": "Spend Tier Diminishing Returns, Interest Disparity & Waste",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide11.webp"
    },
    {
      "slideNumber": 12,
      "title": "Strategic Metric Shift: Traffic vs. Business Outcomes",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide12.webp"
    },
    {
      "slideNumber": 13,
      "title": "Prioritized Recommendations & Action Plan",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide13.webp"
    },
    {
      "slideNumber": 14,
      "title": "Conclusion & Three Strategic Pillars",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide14.webp"
    },
    {
      "slideNumber": 15,
      "title": "Appendix: KPI Definitions & Statistical Notes",
      "imageUrl": "/images/projects/facebook_ad_campaign_funnel/slide15.webp"
    }
  ],
  "dataAnalyticsKeyFindings": [
    {
      "metricValue": "66.58%",
      "metricLabel": "Shifted Budget Share",
      "title": "Unrecorded Shifted Block Drives Highest CPA",
      "description": "The 382 schema-shifted rows absorbed $39,084.99 of total spend with a 6.11% click-to-conversion rate and $79.12 CPA Approved, compared to $33.54 across tagged campaigns.",
      "impactTag": "Data Governance"
    },
    {
      "metricValue": "$119.94",
      "metricLabel": "45-49 Female CPA",
      "title": "4.69x Demographic CTR-vs.-CPA Paradox",
      "description": "Female 45-49 ads achieved the highest CTR (0.0246%) but the worst CPA Approved ($119.94), costing 4.69x more per approved conversion than Male 30-34 ads ($25.55 CPA, 299 approved).",
      "impactTag": "Audience Efficiency"
    },
    {
      "metricValue": "25.13%",
      "metricLabel": "Zero-Approved Spend",
      "title": "559 Ads Generate Zero Approved Conversions",
      "description": "Nearly half of all ads (48.91%) produced zero approved conversions while consuming $14,754.42, creating an immediate stop-loss and budget reallocation opportunity.",
      "impactTag": "Budget Waste"
    },
    {
      "metricValue": "$74.92",
      "metricLabel": "High-Spend Tier CPA",
      "title": "Severe Diminishing Returns Above $50 Spend",
      "description": "Ads spending over $50 absorbed 85.00% ($49,899.35) of total budget for 61.72% of approved outcomes at $74.92 CPA, 8.69x higher than Low-tier ($0.01-$10) ads at $8.62 CPA.",
      "impactTag": "Spend Scaling"
    },
    {
      "metricValue": "8.55%",
      "metricLabel": "Click-to-Conversion",
      "title": "Post-Click Funnel Drop-Off Dominates Cost",
      "description": "Across 213.43M impressions and 38,165 clicks ($1.54 CPC), only 3,264 initial conversions (8.55%) and 1,079 approved outcomes (33.06% approval) materialized, yielding $54.41 overall CPA.",
      "impactTag": "Funnel Bottleneck"
    },
    {
      "metricValue": "$38.22",
      "metricLabel": "Interest 29 CPA",
      "title": "2.51x Efficiency Gap Across Top Interest Codes",
      "description": "At roughly $5,000 spend each, interest1 = 29 delivered 132 approved conversions (43.14% approval, $38.22 CPA) versus interest1 = 27 with 54 approved (22.50% approval, $95.85 CPA).",
      "impactTag": "Targeting Optimization"
    }
  ],
  "recommendationsAndConclusion": {
    "recommendations": [
      {
        "title": "Enforce Stop-Loss Rule on Zero-Approved Ads",
        "action": "Automatically flag and pause ads exceeding $50 spend with zero approved conversions—starting with top waste ads like ad_id 1122265 ($541.70)—to recover up to $14,754.42 in wasted spend.",
        "priority": "HIGH"
      },
      {
        "title": "Repair CSV Export Schema Validation Pipeline",
        "action": "Mandate pre-ingestion schema checks enforcing 15 aligned columns and non-null campaign_id values so high-budget campaigns never lose attribution metadata.",
        "priority": "HIGH"
      },
      {
        "title": "Reallocate 20-30% Budget to High-Efficiency Segments",
        "action": "Shift spend progressively from 45-49 Female ($119.94 CPA) and unattributed high-spend ads into 30-34 Male/Female, 35-39 Male, and Campaign 936/1178 while monitoring weekly saturation.",
        "priority": "HIGH"
      },
      {
        "title": "Switch Bidding to Conversions & Audit Interest 27",
        "action": "Replace link-click optimization with conversion-event bidding on older cohorts and audit landing-page qualification alignment for interest1 = 27 while scaling interest1 = 29, 15, and 20.",
        "priority": "MEDIUM"
      },
      {
        "title": "Integrate Order Revenue & AOV Telemetry",
        "action": "Capture transaction value per ad_id in downstream reporting to enable true ROAS and net-margin evaluation across demographic segments before permanent cohort exclusions.",
        "priority": "STRATEGIC"
      }
    ],
    "conclusion": "Recovering the 382-row schema shift exposed that 66.58% of spend drove the highest CPA ($79.12), while click-led optimization trapped budget in low-converting older cohorts. Cutting $14,754 in zero-approved waste and reallocating toward 30-34 cohorts and Interest 29 can materially reduce CPA Approved."
  },
  "dataAnalyticsSupportingFiles": [
    {
      "name": "Facebook_Ad_Campaign_Funnel_Dashboard.xlsx",
      "format": "XLSX"
    },
    {
      "name": "dashboard_excel_full-page.png",
      "format": "PNG"
    },
    {
      "name": "Facebook Ad Campaign Funnel, Cost Efficiency & Conversion Analysis.pptx",
      "format": "PPTX"
    },
    {
      "name": "Facebook Ad Campaign Funnel, Cost Efficiency & Conversion Analysis.pdf",
      "format": "PDF"
    },
    {
      "name": "01_prepare_and_analyze.py",
      "format": "PY"
    },
    {
      "name": "02_build_excel_dashboard.ps1",
      "format": "PS1"
    },
    {
      "name": "analysis_metrics.json",
      "format": "JSON"
    },
    {
      "name": "data_cleaned.csv",
      "format": "CSV"
    },
    {
      "name": "data_transformed.csv",
      "format": "CSV"
    }
  ]
}
```
