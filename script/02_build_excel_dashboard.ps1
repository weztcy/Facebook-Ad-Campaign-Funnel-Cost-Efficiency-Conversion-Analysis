$ErrorActionPreference = "Stop"

$Root = (Get-Location).Path
$CsvPath = Join-Path $Root "dataset\data_transformed.csv"
$XlsxPath = Join-Path $Root "dashboard\Facebook_Ad_Campaign_Funnel_Dashboard.xlsx"
$PdfPath = Join-Path $env:TEMP "fb_ad_dashboard_preview.pdf"
$PngPath = Join-Path $Root "dashboard\dashboard_facebook_ad_campaign_funnel.png"

if (Test-Path $XlsxPath) { Remove-Item $XlsxPath -Force }
if (Test-Path $PdfPath) { Remove-Item $PdfPath -Force }

# Helper: RGB to Excel BGR integer
function Rgb([int]$r, [int]$g, [int]$b) {
    return $r + ($g * 256) + ($b * 65536)
}

# Dark-mode palette
$BgCanvas   = Rgb 11 17 32     # #0B1120
$BgCard     = Rgb 17 24 39     # #111827
$BgCardAlt  = Rgb 30 41 59     # #1E293B
$BorderCol  = Rgb 51 65 85     # #334155
$AccentCyan = Rgb 56 189 248   # #38BDF8
$AccentTeal = Rgb 20 184 166   # #14B8A6
$AccentAmb  = Rgb 245 158 11   # #F59E0B
$AccentRose = Rgb 244 63 94    # #F43F5E
$AccentInd  = Rgb 129 140 248  # #818CF8
$TextMain   = Rgb 248 250 252  # #F8FAFC
$TextMuted  = Rgb 148 163 184  # #94A3B8
$TextDim    = Rgb 100 116 139  # #64748B

Write-Output "Reading transformed CSV..."
$rows = Import-Csv $CsvPath
$rowCount = $rows.Count
Write-Output "Loaded $rowCount rows."

$excel = $null
$wb = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false

    $wb = $excel.Workbooks.Add()
    # Ensure 3 sheets: Dashboard, Model_Pivot, Data_Transformed
    while ($wb.Sheets.Count -lt 3) { $wb.Sheets.Add() | Out-Null }
    $wsDash  = $wb.Sheets.Item(1); $wsDash.Name  = "Dashboard"
    $wsModel = $wb.Sheets.Item(2); $wsModel.Name = "Model_Pivot"
    $wsData  = $wb.Sheets.Item(3); $wsData.Name  = "Data_Transformed"

    # =========================================================================
    # 1. POPULATE Data_Transformed WITH NATIVE EXCEL TABLE & FORMULAS
    # =========================================================================
    Write-Output "Populating Data_Transformed..."
    $headers = @(
        "ad_id","reporting_start","reporting_end","campaign_id","fb_campaign_id",
        "is_schema_shifted","age","gender","interest1","interest2","interest3",
        "impressions","clicks","spent","total_conversion","approved_conversion",
        "reporting_day_name","reporting_week","campaign_label","campaign_status",
        "interest_tier","spend_tier",
        "ctr","cpc","cpm","click_to_conv_rate","approval_rate","cpa_total","cpa_approved"
    )
    $colCount = $headers.Count
    $dataArr = New-Object 'object[,]' ($rowCount + 1), $colCount
    for ($c = 0; $c -lt $colCount; $c++) { $dataArr[0, $c] = $headers[$c] }

    for ($i = 0; $i -lt $rowCount; $i++) {
        $r = $rows[$i]
        $ri = $i + 1
        $exRow = $i + 2
        $dataArr[$ri, 0]  = [int64]$r.ad_id
        $dataArr[$ri, 1]  = $r.reporting_start
        $dataArr[$ri, 2]  = $r.reporting_end
        $dataArr[$ri, 3]  = [string]$r.campaign_id
        $dataArr[$ri, 4]  = [string]$r.fb_campaign_id
        $dataArr[$ri, 5]  = [int]$r.is_schema_shifted
        $dataArr[$ri, 6]  = [string]$r.age
        $dataArr[$ri, 7]  = [string]$r.gender
        $dataArr[$ri, 8]  = [int]$r.interest1
        $dataArr[$ri, 9]  = [int]$r.interest2
        $dataArr[$ri, 10] = [int]$r.interest3
        $dataArr[$ri, 11] = [double]$r.impressions
        $dataArr[$ri, 12] = [double]$r.clicks
        $dataArr[$ri, 13] = [double]$r.spent
        $dataArr[$ri, 14] = [double]$r.total_conversion
        $dataArr[$ri, 15] = [double]$r.approved_conversion
        $dataArr[$ri, 16] = [string]$r.reporting_day_name
        $dataArr[$ri, 17] = [string]$r.reporting_week
        $dataArr[$ri, 18] = [string]$r.campaign_label
        $dataArr[$ri, 19] = [string]$r.campaign_status
        $dataArr[$ri, 20] = [string]$r.interest_tier
        $dataArr[$ri, 21] = [string]$r.spend_tier
        # Native Excel formulas for row-level KPIs (columns W..AC -> 22..28)
        $dataArr[$ri, 22] = "=IF(L$exRow>0,M$exRow/L$exRow,0)"
        $dataArr[$ri, 23] = "=IF(M$exRow>0,N$exRow/M$exRow,0)"
        $dataArr[$ri, 24] = "=IF(L$exRow>0,(N$exRow/L$exRow)*1000,0)"
        $dataArr[$ri, 25] = "=IF(M$exRow>0,O$exRow/M$exRow,0)"
        $dataArr[$ri, 26] = "=IF(O$exRow>0,P$exRow/O$exRow,0)"
        $dataArr[$ri, 27] = "=IF(O$exRow>0,N$exRow/O$exRow,0)"
        $dataArr[$ri, 28] = "=IF(P$exRow>0,N$exRow/P$exRow,0)"
    }

    $lastDataRow = $rowCount + 1
    $dataRange = $wsData.Range($wsData.Cells.Item(1, 1), $wsData.Cells.Item($lastDataRow, $colCount))
    $dataRange.Value2 = $dataArr

    # Create Excel Table tbl_ads
    $tblAds = $wsData.ListObjects.Add(1, $dataRange, $null, 1) # xlSrcRange=1, xlYes=1
    $tblAds.Name = "tbl_ads"
    $tblAds.TableStyle = "TableStyleMedium15"

    # Format numeric columns on Data_Transformed
    $wsData.Range("L2:M$lastDataRow").NumberFormat = "#,##0"
    $wsData.Range("N2:N$lastDataRow").NumberFormat = "$#,##0.00"
    $wsData.Range("O2:P$lastDataRow").NumberFormat = "#,##0"
    $wsData.Range("W2:W$lastDataRow").NumberFormat = "0.000%"
    $wsData.Range("X2:Y$lastDataRow").NumberFormat = "$#,##0.00"
    $wsData.Range("Z2:AA$lastDataRow").NumberFormat = "0.0%"
    $wsData.Range("AB2:AC$lastDataRow").NumberFormat = "$#,##0.00"
    $wsData.Columns.AutoFit() | Out-Null

    # =========================================================================
    # 2. BUILD PIVOTTABLES & CALCULATED SUMMARY TABLES ON Model_Pivot
    # =========================================================================
    Write-Output "Building PivotTables on Model_Pivot..."
    $pcache = $wb.PivotCaches().Create(1, "tbl_ads") # xlDatabase = 1

    # Helper to add sum data fields
    function Add-BaseFields($pt) {
        $fImp = $pt.AddDataField($pt.PivotFields("impressions"), "Total Impressions", -4157) # xlSum
        $fImp.NumberFormat = "#,##0"
        $fClk = $pt.AddDataField($pt.PivotFields("clicks"), "Total Clicks", -4157)
        $fClk.NumberFormat = "#,##0"
        $fSp  = $pt.AddDataField($pt.PivotFields("spent"), "Total Spend ($)", -4157)
        $fSp.NumberFormat = "$#,##0.00"
        $fTc  = $pt.AddDataField($pt.PivotFields("total_conversion"), "Total Conv", -4157)
        $fTc.NumberFormat = "#,##0"
        $fAc  = $pt.AddDataField($pt.PivotFields("approved_conversion"), "Approved Conv", -4157)
        $fAc.NumberFormat = "#,##0"
    }

    # PT1: KPI Master Summary (by campaign_status, used for dynamic KPI cards) -> A3
    $ptKpi = $pcache.CreatePivotTable($wsModel.Range("A3"), "pt_kpi")
    $ptKpi.PivotFields("campaign_status").Orientation = 1 # xlRowField
    Add-BaseFields $ptKpi
    $ptKpi.CalculatedFields().Add("CTR_Calc", "=IF(impressions>0,clicks/impressions,0)") | Out-Null
    $ptKpi.CalculatedFields().Add("CPC_Calc", "=IF(clicks>0,spent/clicks,0)") | Out-Null
    $ptKpi.CalculatedFields().Add("CPM_Calc", "=IF(impressions>0,(spent/impressions)*1000,0)") | Out-Null
    $ptKpi.CalculatedFields().Add("ClickToConv_Calc", "=IF(clicks>0,total_conversion/clicks,0)") | Out-Null
    $ptKpi.CalculatedFields().Add("ApprovalRate_Calc", "=IF(total_conversion>0,approved_conversion/total_conversion,0)") | Out-Null
    $ptKpi.CalculatedFields().Add("CPATotal_Calc", "=IF(total_conversion>0,spent/total_conversion,0)") | Out-Null
    $ptKpi.CalculatedFields().Add("CPAApproved_Calc", "=IF(approved_conversion>0,spent/approved_conversion,0)") | Out-Null
    $ptKpi.AddDataField($ptKpi.PivotFields("CTR_Calc"), "CTR (%)", -4157).NumberFormat = "0.000%"
    $ptKpi.AddDataField($ptKpi.PivotFields("CPC_Calc"), "CPC ($)", -4157).NumberFormat = "$#,##0.00"
    $ptKpi.AddDataField($ptKpi.PivotFields("CPM_Calc"), "CPM ($)", -4157).NumberFormat = "$#,##0.00"
    $ptKpi.AddDataField($ptKpi.PivotFields("ClickToConv_Calc"), "Click-to-Conv (%)", -4157).NumberFormat = "0.0%"
    $ptKpi.AddDataField($ptKpi.PivotFields("ApprovalRate_Calc"), "Approval Rate (%)", -4157).NumberFormat = "0.0%"
    $ptKpi.AddDataField($ptKpi.PivotFields("CPATotal_Calc"), "CPA Total ($)", -4157).NumberFormat = "$#,##0.00"
    $ptKpi.AddDataField($ptKpi.PivotFields("CPAApproved_Calc"), "CPA Approved ($)", -4157).NumberFormat = "$#,##0.00"
    $ptKpi.DataPivotField.Orientation = 2 # xlColumnField

    # PT2: Daily Trend (for Chart 1) -> A12
    $ptDaily = $pcache.CreatePivotTable($wsModel.Range("A12"), "pt_daily")
    $ptDaily.PivotFields("reporting_start").Orientation = 1
    $ptDaily.AddDataField($ptDaily.PivotFields("spent"), "Total Spend ($)", -4157).NumberFormat = "$#,##0"
    $ptDaily.AddDataField($ptDaily.PivotFields("approved_conversion"), "Approved Conv", -4157).NumberFormat = "#,##0"
    $ptDaily.DataPivotField.Orientation = 2

    # PT3: Campaign Comparison (for Chart 2) -> A32
    $ptCamp = $pcache.CreatePivotTable($wsModel.Range("A32"), "pt_campaign")
    $ptCamp.PivotFields("campaign_label").Orientation = 1
    $ptCamp.AddDataField($ptCamp.PivotFields("spent"), "Total Spend ($)", -4157).NumberFormat = "$#,##0"
    $ptCamp.AddDataField($ptCamp.PivotFields("CPAApproved_Calc"), "CPA Approved ($)", -4157).NumberFormat = "$#,##0.00"
    $ptCamp.DataPivotField.Orientation = 2

    # PT4: Age x Gender Segment (for Segment summary) -> A44
    $ptSeg = $pcache.CreatePivotTable($wsModel.Range("A44"), "pt_segment")
    $ptSeg.PivotFields("age").Orientation = 1
    $ptSeg.PivotFields("gender").Orientation = 1
    $ptSeg.RowAxisLayout(1) # xlTabularRow
    $ptSeg.RepeatAllLabels(2) # xlRepeatLabels
    $ptSeg.PivotFields("age").Subtotals = @($false,$false,$false,$false,$false,$false,$false,$false,$false,$false,$false,$false)
    $ptSeg.AddDataField($ptSeg.PivotFields("spent"), "Total Spend ($)", -4157).NumberFormat = "$#,##0"
    $ptSeg.AddDataField($ptSeg.PivotFields("total_conversion"), "Total Conv", -4157).NumberFormat = "#,##0"
    $ptSeg.AddDataField($ptSeg.PivotFields("approved_conversion"), "Approved Conv", -4157).NumberFormat = "#,##0"
    $ptSeg.AddDataField($ptSeg.PivotFields("CTR_Calc"), "CTR (%)", -4157).NumberFormat = "0.000%"
    $ptSeg.AddDataField($ptSeg.PivotFields("ClickToConv_Calc"), "Click-to-Conv (%)", -4157).NumberFormat = "0.0%"
    $ptSeg.AddDataField($ptSeg.PivotFields("ApprovalRate_Calc"), "Approval Rate (%)", -4157).NumberFormat = "0.0%"
    $ptSeg.AddDataField($ptSeg.PivotFields("CPAApproved_Calc"), "CPA Approved ($)", -4157).NumberFormat = "$#,##0.00"
    $ptSeg.DataPivotField.Orientation = 2

    # PT5: Top 10 Interest1 (for Chart 4) -> A62
    $ptInt = $pcache.CreatePivotTable($wsModel.Range("A62"), "pt_interest")
    $fInt = $ptInt.PivotFields("interest1")
    $fInt.Orientation = 1
    $dfIntSp = $ptInt.AddDataField($ptInt.PivotFields("spent"), "Total Spend ($)", -4157)
    $dfIntSp.NumberFormat = "$#,##0"
    $ptInt.AddDataField($ptInt.PivotFields("CPAApproved_Calc"), "CPA Approved ($)", -4157).NumberFormat = "$#,##0.00"
    $ptInt.DataPivotField.Orientation = 2
    $fInt.AutoSort(2, "Total Spend ($)")
    $fInt.PivotFilters.Add2(1, $dfIntSp, 10) | Out-Null # xlTopCount = 1, Top 10

    # PT6: Spend Tier (for Chart 5) -> A80
    $ptTier = $pcache.CreatePivotTable($wsModel.Range("A80"), "pt_spend_tier")
    $ptTier.PivotFields("spend_tier").Orientation = 1
    $ptTier.AddDataField($ptTier.PivotFields("approved_conversion"), "Approved Conv", -4157).NumberFormat = "#,##0"
    $ptTier.AddDataField($ptTier.PivotFields("CPAApproved_Calc"), "CPA Approved ($)", -4157).NumberFormat = "$#,##0.00"
    $ptTier.DataPivotField.Orientation = 2

    # PT7: Age x Gender Chart (for Chart 3) -> A92
    $ptSegChart = $pcache.CreatePivotTable($wsModel.Range("A92"), "pt_seg_chart")
    $ptSegChart.PivotFields("age").Orientation = 1
    $ptSegChart.PivotFields("gender").Orientation = 1
    $ptSegChart.AddDataField($ptSegChart.PivotFields("ClickToConv_Calc"), "Click-to-Conv (%)", -4157).NumberFormat = "0.0%"
    $ptSegChart.AddDataField($ptSegChart.PivotFields("CPAApproved_Calc"), "CPA Approved ($)", -4157).NumberFormat = "$#,##0.0"
    $ptSegChart.DataPivotField.Orientation = 2

    $wb.RefreshAll()

    # Check exact Grand Total row of pt_kpi so KPI cards link dynamically!
    $kpiRowRange = $ptKpi.TableRange1
    $kpiGrandRow = $kpiRowRange.Row + $kpiRowRange.Rows.Count - 1
    Write-Output "pt_kpi Grand Total row: $kpiGrandRow"
    for ($colIdx = 1; $colIdx -le $kpiRowRange.Columns.Count; $colIdx++) {
        $hdrTxt = $wsModel.Cells.Item($kpiRowRange.Row + 1, $colIdx).Text
        $valTxt = $wsModel.Cells.Item($kpiGrandRow, $colIdx).Text
        Write-Output "  pt_kpi col $colIdx : $hdrTxt = $valTxt"
    }

    # =========================================================================
    # 3. STYLE Dashboard WORKSHEET (DARK MODE, ONE-PAGE CANVAS B2:Y76)
    # =========================================================================
    Write-Output "Styling Dashboard canvas..."
    $wsDash.Activate()
    $excel.ActiveWindow.DisplayGridlines = $false
    $excel.ActiveWindow.DisplayHeadings = $true

    # Set column widths: A & Z padding, B:Y uniform modular width
    $wsDash.Columns.Item("A").ColumnWidth = 2.0
    $wsDash.Range("B:Y").ColumnWidth = 8.8
    $wsDash.Columns.Item("Z").ColumnWidth = 2.0

    # Paint full canvas background (#0B1120)
    $canvas = $wsDash.Range("A1:Z72")
    $canvas.Interior.Color = $BgCanvas
    $canvas.Font.Name = "Segoe UI"
    $canvas.Font.Color = $TextMain

    # Row heights
    $wsDash.Rows.Item(1).RowHeight = 8
    $wsDash.Rows.Item(2).RowHeight = 28
    $wsDash.Rows.Item(3).RowHeight = 18
    $wsDash.Rows.Item(4).RowHeight = 16
    $wsDash.Rows.Item(5).RowHeight = 8
    $wsDash.Rows.Item("6:9").RowHeight = 25
    $wsDash.Rows.Item(10).RowHeight = 8
    $wsDash.Rows.Item(11).RowHeight = 16
    $wsDash.Rows.Item(12).RowHeight = 28
    $wsDash.Rows.Item(13).RowHeight = 16
    $wsDash.Rows.Item(14).RowHeight = 8
    $wsDash.Rows.Item(15).RowHeight = 8
    $wsDash.Rows.Item("16:30").RowHeight = 16
    $wsDash.Rows.Item(31).RowHeight = 8
    $wsDash.Rows.Item("32:46").RowHeight = 16
    $wsDash.Rows.Item(47).RowHeight = 8
    $wsDash.Rows.Item(48).RowHeight = 20
    $wsDash.Rows.Item(49).RowHeight = 18
    $wsDash.Rows.Item("50:57").RowHeight = 17
    $wsDash.Rows.Item(58).RowHeight = 19
    $wsDash.Rows.Item(59).RowHeight = 8
    $wsDash.Rows.Item(60).RowHeight = 22
    $wsDash.Rows.Item("61:65").RowHeight = 32
    $wsDash.Rows.Item(66).RowHeight = 8
    $wsDash.Rows.Item(67).RowHeight = 17
    $wsDash.Rows.Item(68).RowHeight = 17
    $wsDash.Rows.Item(69).RowHeight = 17
    $wsDash.Rows.Item(70).RowHeight = 8

    # Header Banner (B2:Y4)
    $hdr = $wsDash.Range("B2:R4")
    $hdr.Interior.Color = $BgCard
    $wsDash.Range("B2:R2").Merge()
    $wsDash.Range("B2").Value2 = "Facebook Ad Campaign Funnel, Cost Efficiency & Conversion Analysis"
    $wsDash.Range("B2").Font.Size = 17
    $wsDash.Range("B2").Font.Bold = $true
    $wsDash.Range("B2").Font.Color = $TextMain
    $wsDash.Range("B2").VerticalAlignment = -4108 # xlCenter
    $wsDash.Range("B2").IndentLevel = 1

    $wsDash.Range("B3:R3").Merge()
    $wsDash.Range("B3").Value2 = "Analisis Funnel Konversi (Impressions -> Clicks -> Total Conv -> Approved Conv), Efisiensi Biaya & Segmentasi Audiens"
    $wsDash.Range("B3").Font.Size = 10
    $wsDash.Range("B3").Font.Color = $TextMuted
    $wsDash.Range("B3").IndentLevel = 1

    $wsDash.Range("B4:R4").Merge()
    $wsDash.Range("B4").Value2 = "Sumber: dataset/data_cleaned.csv (1.143 Iklan; 382 baris schema-shifted dipulihkan)  |  Periode: 17-30 Agu 2017  |  Mata Uang: USD ($)"
    $wsDash.Range("B4").Font.Size = 8.5
    $wsDash.Range("B4").Font.Color = $TextDim
    $wsDash.Range("B4").IndentLevel = 1

    # Header Scope Badge (S2:Y4)
    $badge = $wsDash.Range("S2:Y4")
    $badge.Interior.Color = $BgCardAlt
    $wsDash.Range("S2:Y2").Merge()
    $wsDash.Range("S2").Value2 = "CAKUPAN ANALISIS & STATUS DATA"
    $wsDash.Range("S2").Font.Size = 8.5
    $wsDash.Range("S2").Font.Bold = $true
    $wsDash.Range("S2").Font.Color = $AccentCyan
    $wsDash.Range("S2").HorizontalAlignment = -4108
    $wsDash.Range("S2").VerticalAlignment = -4108

    $wsDash.Range("S3:Y3").Merge()
    $wsDash.Range("S3").Formula = "=`"14 Hari  |  `" & COUNT(Data_Transformed!A2:A$lastDataRow) & `" Iklan  |  4 Grup Kampanye`""
    $wsDash.Range("S3").Font.Size = 9.5
    $wsDash.Range("S3").Font.Bold = $true
    $wsDash.Range("S3").Font.Color = $TextMain
    $wsDash.Range("S3").HorizontalAlignment = -4108

    $wsDash.Range("S4:Y4").Merge()
    $wsDash.Range("S4").Value2 = "Diperbarui: 26 Nov 2026  |  Mode: Interactive Slicers"
    $wsDash.Range("S4").Font.Size = 8.5
    $wsDash.Range("S4").Font.Color = $TextMuted
    $wsDash.Range("S4").HorizontalAlignment = -4108

    # Accent underline under header
    $wsDash.Range("B4:Y4").Borders.Item(9).LineStyle = 1 # xlEdgeBottom
    $wsDash.Range("B4:Y4").Borders.Item(9).Weight = 2    # xlThin
    $wsDash.Range("B4:Y4").Borders.Item(9).Color = $AccentCyan

    # =========================================================================
    # 4. ADD 6 DYNAMIC KPI CARDS (B11:Y13) LINKED TO pt_kpi GRAND TOTAL
    # =========================================================================
    # pt_kpi columns: A=status, B=Impressions, C=Clicks, D=Spent, E=Total Conv, F=Approved Conv, G=CTR, H=CPC, I=CPM, J=ClickToConv, K=ApprovalRate, L=CPA Total, M=CPA Approved
    $kpis = @(
        @{ Cols="B:E"; Label="TOTAL AD SPEND";         Val="=Model_Pivot!D$kpiGrandRow"; Fmt="$#,##0";    Sub=('="Budget baris shifted: " & TEXT(SUMIF(Data_Transformed!F2:F' + $lastDataRow + ',1,Data_Transformed!N2:N' + $lastDataRow + ')/SUM(Data_Transformed!N2:N' + $lastDataRow + '),"0.0%")'); Color=$AccentCyan },
        @{ Cols="F:I"; Label="TOTAL IMPRESSIONS";      Val="=Model_Pivot!B$kpiGrandRow"; Fmt="#,##0";     Sub=('="CPM Rata-rata: $" & TEXT(Model_Pivot!I' + $kpiGrandRow + ',"0.00")'); Color=$AccentInd },
        @{ Cols="J:M"; Label="TOTAL CLICKS & CTR";     Val="=Model_Pivot!C$kpiGrandRow"; Fmt="#,##0";     Sub=('="CTR: " & TEXT(Model_Pivot!G' + $kpiGrandRow + ',"0.000%") & " | CPC: $" & TEXT(Model_Pivot!H' + $kpiGrandRow + ',"0.00")'); Color=$AccentTeal },
        @{ Cols="N:Q"; Label="TOTAL CONVERSIONS";      Val="=Model_Pivot!E$kpiGrandRow"; Fmt="#,##0";     Sub=('="Click-to-Conv: " & TEXT(Model_Pivot!J' + $kpiGrandRow + ',"0.0%")'); Color=$AccentAmb },
        @{ Cols="R:U"; Label="APPROVED CONVERSIONS";   Val="=Model_Pivot!F$kpiGrandRow"; Fmt="#,##0";     Sub=('="Approval Rate: " & TEXT(Model_Pivot!K' + $kpiGrandRow + ',"0.0%")'); Color=$AccentTeal },
        @{ Cols="V:Y"; Label="CPA APPROVED (EFEKTIF)"; Val="=Model_Pivot!M$kpiGrandRow"; Fmt="$#,##0.00"; Sub=('="CPA Total: $" & TEXT(Model_Pivot!L' + $kpiGrandRow + ',"0.00")'); Color=$AccentRose }
    )

    foreach ($k in $kpis) {
        $c1, $c2 = $k.Cols.Split(":")
        $cardRange = $wsDash.Range("${c1}11:${c2}13")
        $cardRange.Interior.Color = $BgCard
        $cardRange.Borders.Item(7).LineStyle = 1; $cardRange.Borders.Item(7).Color = $BorderCol
        $cardRange.Borders.Item(10).LineStyle = 1; $cardRange.Borders.Item(10).Color = $BorderCol
        $cardRange.Borders.Item(9).LineStyle = 1; $cardRange.Borders.Item(9).Color = $BorderCol
        # Colored top accent bar
        $topBar = $wsDash.Range("${c1}11:${c2}11")
        $topBar.Merge()
        $topBar.Borders.Item(8).LineStyle = 1
        $topBar.Borders.Item(8).Weight = -4138 # xlMedium
        $topBar.Borders.Item(8).Color = $k.Color
        $topBar.Value2 = $k.Label
        $topBar.Font.Size = 8
        $topBar.Font.Bold = $true
        $topBar.Font.Color = $TextMuted
        $topBar.HorizontalAlignment = -4108
        $topBar.VerticalAlignment = -4108

        $valCell = $wsDash.Range("${c1}12:${c2}12")
        $valCell.Merge()
        $valCell.Formula = $k.Val
        $valCell.NumberFormat = $k.Fmt
        $valCell.Font.Size = 18
        $valCell.Font.Bold = $true
        $valCell.Font.Color = $TextMain
        $valCell.HorizontalAlignment = -4108
        $valCell.VerticalAlignment = -4108

        $subCell = $wsDash.Range("${c1}13:${c2}13")
        $subCell.Merge()
        $subCell.Formula = $k.Sub
        $subCell.Font.Size = 8
        $subCell.Font.Color = $k.Color
        $subCell.HorizontalAlignment = -4108
        $subCell.VerticalAlignment = -4108
    }

    # =========================================================================
    # 5. ADD INTERACTIVE SLICERS (B6:Y9) CONNECTED TO ALL PIVOTTABLES
    # =========================================================================
    Write-Output "Adding Slicers..."
    $scCamp = $wb.SlicerCaches.Add2($ptKpi, "campaign_label")
    $scAge  = $wb.SlicerCaches.Add2($ptKpi, "age")
    $scGen  = $wb.SlicerCaches.Add2($ptKpi, "gender")
    $scTier = $wb.SlicerCaches.Add2($ptKpi, "spend_tier")

    $allPts = @($ptDaily, $ptCamp, $ptSeg, $ptInt, $ptTier, $ptSegChart)
    foreach ($sc in @($scCamp, $scAge, $scGen, $scTier)) {
        foreach ($pt in $allPts) { $sc.PivotTables.AddPivotTable($pt) }
    }

    # Create custom dark-mode Slicer style matching #0B1120 / #111827 / #38BDF8
    $slicerStyleName = "DashboardSlicerDark"
    $customSlicerStyle = $wb.TableStyles.Item("SlicerStyleDark5").Duplicate($slicerStyleName)
    $customSlicerStyle.ShowAsAvailableSlicerStyle = $true

    function Set-SlicerElem($ts, [int]$elemType, $fillRgb, $fontRgb, [bool]$bold, $borderRgb) {
        $el = $ts.TableStyleElements.Item($elemType)
        $el.Clear()
        $el.Interior.Color = $fillRgb
        $el.Font.Name = "Segoe UI"
        $el.Font.Size = 8.5
        $el.Font.Bold = $bold
        $el.Font.Color = $fontRgb
        if ($null -ne $borderRgb) {
            foreach ($b in @(7, 8, 9, 10)) {
                $el.Borders.Item($b).LineStyle = 1
                $el.Borders.Item($b).Weight = 2
                $el.Borders.Item($b).Color = $borderRgb
            }
        }
    }

    # 0=WholeTable, 1=HeaderRow, 28=UnselectedWithData, 29=UnselectedNoData, 30=SelectedWithData, 31=SelectedNoData, 32=HoverUnselWithData, 33=HoverSelWithData, 34=HoverUnselNoData, 35=HoverSelNoData
    Set-SlicerElem $customSlicerStyle 0  $BgCard          $TextMain  $false $BorderCol
    Set-SlicerElem $customSlicerStyle 1  $BgCardAlt       $AccentCyan $true $BorderCol
    $customSlicerStyle.TableStyleElements.Item(1).Font.Size = 9.5
    $customSlicerStyle.TableStyleElements.Item(1).Borders.Item(9).Color = $AccentCyan
    Set-SlicerElem $customSlicerStyle 28 (Rgb 15 23 42)   $TextMuted $false $BorderCol
    Set-SlicerElem $customSlicerStyle 29 $BgCanvas        $TextDim   $false (Rgb 30 41 59)
    Set-SlicerElem $customSlicerStyle 30 (Rgb 20 58 95)   $TextMain  $true  $AccentCyan
    Set-SlicerElem $customSlicerStyle 31 (Rgb 22 31 48)   $TextDim   $false $BorderCol
    Set-SlicerElem $customSlicerStyle 32 $BgCardAlt       $TextMain  $false $AccentCyan
    Set-SlicerElem $customSlicerStyle 33 (Rgb 14 116 144) $TextMain  $true  $AccentCyan
    Set-SlicerElem $customSlicerStyle 34 $BgCardAlt       $TextMuted $false $BorderCol
    Set-SlicerElem $customSlicerStyle 35 $BgCardAlt       $TextMuted $false $BorderCol

    function Place-Slicer($sc, $name, $caption, $rangeAddr, $cols) {
        $r = $wsDash.Range($rangeAddr)
        $sl = $sc.Slicers.Add($wsDash, [System.Type]::Missing, $name, $caption, $r.Top, $r.Left, $r.Width - 4, $r.Height)
        $sl.NumberOfColumns = $cols
        $sl.Style = $slicerStyleName
        $sl.RowHeight = 20
        return $sl
    }

    $sl1 = Place-Slicer $scCamp "Slicer_Campaign" "Kampanye (Campaign)" "B6:G9" 2
    $sl2 = Place-Slicer $scAge  "Slicer_Age"      "Kelompok Usia (Age)" "H6:M9" 2
    $sl3 = Place-Slicer $scGen  "Slicer_Gender"   "Gender"              "N6:R9" 2
    $sl4 = Place-Slicer $scTier "Slicer_SpendTier" "Tier Spend Iklan"   "S6:Y9" 2

    # =========================================================================
    # 6. ADD 5 NATIVE DARK-MODE CHARTS ON Dashboard
    # =========================================================================
    Write-Output "Building Charts..."
    function Style-DarkChart($chartObj, $titleText) {
        $ch = $chartObj.Chart
        $ch.HasTitle = $true
        $ch.ChartTitle.Text = $titleText
        $ch.ChartTitle.Font.Name = "Segoe UI"
        $ch.ChartTitle.Font.Size = 11
        $ch.ChartTitle.Font.Bold = $true
        $ch.ChartTitle.Font.Color = $TextMain

        $ch.ChartArea.Format.Fill.Visible = -1
        $ch.ChartArea.Format.Fill.ForeColor.RGB = $BgCard
        $ch.ChartArea.Format.Line.Visible = -1
        $ch.ChartArea.Format.Line.ForeColor.RGB = $BorderCol

        $ch.PlotArea.Format.Fill.Visible = -1
        $ch.PlotArea.Format.Fill.ForeColor.RGB = $BgCard

        try {
            $ch.HasLegend = $true
            $ch.Legend.Position = -4160 # xlTop
            $ch.Legend.Font.Name = "Segoe UI"
            $ch.Legend.Font.Size = 8.5
            $ch.Legend.Font.Color = $TextMuted
        } catch {}

        # Style axes
        foreach ($axType in @(1, 2)) {
            foreach ($axGroup in @(1, 2)) {
                try {
                    if ($ch.HasAxis($axType, $axGroup)) {
                        $ax = $ch.Axes($axType, $axGroup)
                        $ax.TickLabels.Font.Name = "Segoe UI"
                        $ax.TickLabels.Font.Size = 8
                        $ax.TickLabels.Font.Color = $TextMuted
                        $ax.Format.Line.ForeColor.RGB = $BorderCol
                        if ($axType -eq 2) {
                            $ax.HasMajorGridlines = $true
                            $ax.MajorGridlines.Format.Line.ForeColor.RGB = Rgb 30 41 59
                        }
                    }
                } catch {}
            }
        }
        # Hide PivotChart field buttons for clean visual presentation
        try { $ch.ShowAllFieldButtons = $false } catch {}
    }

    function Add-PivotChartAt($pt, $rangeAddr, $chartType, $titleText) {
        $r = $wsDash.Range($rangeAddr)
        $co = $wsDash.ChartObjects().Add($r.Left, $r.Top, $r.Width, $r.Height)
        $co.Chart.SetSourceData($pt.TableRange1)
        $co.Chart.ChartType = $chartType
        Style-DarkChart $co $titleText
        return $co
    }

    # Chart 1: Daily Trend (Spend vs Approved Conv) -> B16:M30
    $co1 = Add-PivotChartAt $ptDaily "B16:M30" 51 "Tren Harian: Total Spend ($) vs. Approved Conversions (17-30 Agu 2017)"
    $s1 = $co1.Chart.SeriesCollection(1)
    $s1.ChartType = 51 # xlColumnClustered
    $s1.Format.Fill.ForeColor.RGB = $AccentCyan
    if ($co1.Chart.SeriesCollection().Count -ge 2) {
        $s2 = $co1.Chart.SeriesCollection(2)
        $s2.AxisGroup = 2 # Secondary axis
        $s2.ChartType = 4 # xlLine
        $s2.Format.Line.ForeColor.RGB = $AccentAmb
        $s2.Format.Line.Weight = 2.5
    }
    Style-DarkChart $co1 "Tren Harian: Total Spend ($) vs. Approved Conversions (17-30 Agu 2017)"

    # Chart 2: Campaign Comparison (Spend vs CPA Approved) -> N16:Y30
    $co2 = Add-PivotChartAt $ptCamp "N16:Y30" 51 "Perbandingan Kampanye: Total Spend ($) vs. CPA Approved ($)"
    $co2.Chart.SeriesCollection(1).Format.Fill.ForeColor.RGB = $AccentCyan
    if ($co2.Chart.SeriesCollection().Count -ge 2) {
        $s2_2 = $co2.Chart.SeriesCollection(2)
        $s2_2.AxisGroup = 2
        $s2_2.ChartType = 65 # xlLineMarkers
        $s2_2.Format.Line.ForeColor.RGB = $AccentRose
        $s2_2.Format.Line.Weight = 2.5
    }
    Style-DarkChart $co2 "Perbandingan Kampanye: Total Spend ($) vs. CPA Approved ($)"

    # Chart 3: Age x Gender Paradox (Click-to-Conv % vs CPA Approved $) -> B32:M46
    $co3 = Add-PivotChartAt $ptSegChart "B32:M46" 51 "Paradoks Usia & Gender: Click-to-Conv (%) vs. CPA Approved ($)"
    $co3.Chart.SeriesCollection(1).Format.Fill.ForeColor.RGB = $AccentTeal
    if ($co3.Chart.SeriesCollection().Count -ge 2) {
        $s3_2 = $co3.Chart.SeriesCollection(2)
        $s3_2.AxisGroup = 2
        $s3_2.ChartType = 65 # xlLineMarkers
        $s3_2.Format.Line.ForeColor.RGB = $AccentRose
        $s3_2.Format.Line.Weight = 2.5
    }
    Style-DarkChart $co3 "Paradoks Usia & Gender: Click-to-Conv (%) vs. CPA Approved ($)"

    # Chart 4: Top 10 Interest1 -> N32:Y46
    $co4 = Add-PivotChartAt $ptInt "N32:Y46" 51 "Top 10 Interest1: Total Spend ($) vs. CPA Approved ($)"
    $co4.Chart.SeriesCollection(1).Format.Fill.ForeColor.RGB = $AccentInd
    if ($co4.Chart.SeriesCollection().Count -ge 2) {
        $s4_2 = $co4.Chart.SeriesCollection(2)
        $s4_2.AxisGroup = 2
        $s4_2.ChartType = 65
        $s4_2.Format.Line.ForeColor.RGB = $AccentAmb
        $s4_2.Format.Line.Weight = 2.5
    }
    Style-DarkChart $co4 "Top 10 Interest1: Total Spend ($) vs. CPA Approved ($)"

    # Chart 5: Spend Tier Efficiency (Approved Conv vs CPA Approved) -> B48:K58
    $co5 = Add-PivotChartAt $ptTier "B48:K58" 51 "Efisiensi Spend Tier: Approved Conv vs. CPA Approved ($)"
    $co5.Chart.SeriesCollection(1).Format.Fill.ForeColor.RGB = $AccentTeal
    if ($co5.Chart.SeriesCollection().Count -ge 2) {
        $s5_2 = $co5.Chart.SeriesCollection(2)
        $s5_2.AxisGroup = 2
        $s5_2.ChartType = 65
        $s5_2.Format.Line.ForeColor.RGB = $AccentRose
        $s5_2.Format.Line.Weight = 2.5
    }
    Style-DarkChart $co5 "Efisiensi Spend Tier: Approved Conv vs. CPA Approved ($)"

    # =========================================================================
    # 7. SEGMENT MATRIX TABLE WITH FORMULAS & CONDITIONAL FORMATTING (L48:Y58)
    # =========================================================================
    Write-Output "Building Segment Performance Table with Conditional Formatting..."
    $tblPanel = $wsDash.Range("L48:Y58")
    $tblPanel.Interior.Color = $BgCard
    $tblPanel.Borders.Item(7).LineStyle = 1; $tblPanel.Borders.Item(7).Color = $BorderCol
    $tblPanel.Borders.Item(10).LineStyle = 1; $tblPanel.Borders.Item(10).Color = $BorderCol
    $tblPanel.Borders.Item(8).LineStyle = 1; $tblPanel.Borders.Item(8).Color = $BorderCol
    $tblPanel.Borders.Item(9).LineStyle = 1; $tblPanel.Borders.Item(9).Color = $BorderCol

    $wsDash.Range("L48:Y48").Merge()
    $wsDash.Range("L48").Value2 = "MATRIKS PERFORMA FUNNEL: USIA x GENDER (DINAMIS DARI DATA)"
    $wsDash.Range("L48").Font.Size = 10
    $wsDash.Range("L48").Font.Bold = $true
    $wsDash.Range("L48").Font.Color = $AccentCyan
    $wsDash.Range("L48").IndentLevel = 1
    $wsDash.Range("L48").VerticalAlignment = -4108

    # Column spans inside L..Y (14 cols):
    # L:M (Age), N (Gender), O:P (Spend), Q:R (Clicks), S:T (CTR%), U:V (Click2Conv%), W (Approved), X:Y (CPA Approved)
    $segHdrs = @(
        @{ R="L49:M49"; T="Usia" },
        @{ R="N49:N49"; T="Gen" },
        @{ R="O49:P49"; T="Spend ($)" },
        @{ R="Q49:R49"; T="Clicks" },
        @{ R="S49:T49"; T="CTR (%)" },
        @{ R="U49:V49"; T="Clk->Conv" },
        @{ R="W49:W49"; T="Appr" },
        @{ R="X49:Y49"; T="CPA Appr" }
    )
    foreach ($sh in $segHdrs) {
        $rg = $wsDash.Range($sh.R)
        if ($rg.Cells.Count -gt 1) { $rg.Merge() }
        $rg.Value2 = $sh.T
        $rg.Interior.Color = $BgCardAlt
        $rg.Font.Size = 8.5
        $rg.Font.Bold = $true
        $rg.Font.Color = $TextMuted
        $rg.HorizontalAlignment = -4108
        $rg.VerticalAlignment = -4108
    }

    $segPairs = @(
        @("30-34","M"), @("30-34","F"),
        @("35-39","M"), @("35-39","F"),
        @("40-44","M"), @("40-44","F"),
        @("45-49","M"), @("45-49","F")
    )

    for ($idx = 0; $idx -lt $segPairs.Count; $idx++) {
        $rw = 50 + $idx
        $ag = $segPairs[$idx][0]
        $gn = $segPairs[$idx][1]
        $bgRow = if ($idx % 2 -eq 0) { $BgCard } else { Rgb 22 31 48 }
        $wsDash.Range("L${rw}:Y${rw}").Interior.Color = $bgRow
        $wsDash.Range("L${rw}:Y${rw}").Font.Size = 8.5
        $wsDash.Range("L${rw}:Y${rw}").Font.Color = $TextMain
        $wsDash.Range("L${rw}:Y${rw}").VerticalAlignment = -4108

        $wsDash.Range("L${rw}:M${rw}").Merge(); $wsDash.Range("L${rw}").Value2 = $ag; $wsDash.Range("L${rw}").HorizontalAlignment = -4108
        $wsDash.Range("N${rw}").Value2 = $gn; $wsDash.Range("N${rw}").HorizontalAlignment = -4108

        $wsDash.Range("O${rw}:P${rw}").Merge()
        $wsDash.Range("O${rw}").Formula = "=SUMIFS(Data_Transformed!N2:N$lastDataRow,Data_Transformed!G2:G$lastDataRow,L${rw},Data_Transformed!H2:H$lastDataRow,N${rw})"
        $wsDash.Range("O${rw}").NumberFormat = "$#,##0"

        $wsDash.Range("Q${rw}:R${rw}").Merge()
        $wsDash.Range("Q${rw}").Formula = "=SUMIFS(Data_Transformed!M2:M$lastDataRow,Data_Transformed!G2:G$lastDataRow,L${rw},Data_Transformed!H2:H$lastDataRow,N${rw})"
        $wsDash.Range("Q${rw}").NumberFormat = "#,##0"

        $wsDash.Range("S${rw}:T${rw}").Merge()
        $wsDash.Range("S${rw}").Formula = "=Q${rw}/SUMIFS(Data_Transformed!L2:L$lastDataRow,Data_Transformed!G2:G$lastDataRow,L${rw},Data_Transformed!H2:H$lastDataRow,N${rw})"
        $wsDash.Range("S${rw}").NumberFormat = "0.000%"

        $wsDash.Range("U${rw}:V${rw}").Merge()
        $wsDash.Range("U${rw}").Formula = "=SUMIFS(Data_Transformed!O2:O$lastDataRow,Data_Transformed!G2:G$lastDataRow,L${rw},Data_Transformed!H2:H$lastDataRow,N${rw})/Q${rw}"
        $wsDash.Range("U${rw}").NumberFormat = "0.0%"

        $wsDash.Range("W${rw}").Formula = "=SUMIFS(Data_Transformed!P2:P$lastDataRow,Data_Transformed!G2:G$lastDataRow,L${rw},Data_Transformed!H2:H$lastDataRow,N${rw})"
        $wsDash.Range("W${rw}").NumberFormat = "#,##0"

        $wsDash.Range("X${rw}:Y${rw}").Merge()
        $wsDash.Range("X${rw}").Formula = "=O${rw}/W${rw}"
        $wsDash.Range("X${rw}").NumberFormat = "$#,##0.00"
    }

    # Total row (Row 58)
    $wsDash.Range("L58:Y58").Interior.Color = $BgCardAlt
    $wsDash.Range("L58:Y58").Font.Size = 8.5
    $wsDash.Range("L58:Y58").Font.Bold = $true
    $wsDash.Range("L58:Y58").VerticalAlignment = -4108
    $wsDash.Range("L58:N58").Merge(); $wsDash.Range("L58").Value2 = "TOTAL / RATA-RATA"; $wsDash.Range("L58").HorizontalAlignment = -4108
    $wsDash.Range("O58:P58").Merge(); $wsDash.Range("O58").Formula = "=SUM(O50:O57)"; $wsDash.Range("O58").NumberFormat = "$#,##0"
    $wsDash.Range("Q58:R58").Merge(); $wsDash.Range("Q58").Formula = "=SUM(Q50:Q57)"; $wsDash.Range("Q58").NumberFormat = "#,##0"
    $wsDash.Range("S58:T58").Merge(); $wsDash.Range("S58").Formula = "=Q58/SUM(Data_Transformed!L2:L$lastDataRow)"; $wsDash.Range("S58").NumberFormat = "0.000%"
    $wsDash.Range("U58:V58").Merge(); $wsDash.Range("U58").Formula = "=SUM(Data_Transformed!O2:O$lastDataRow)/Q58"; $wsDash.Range("U58").NumberFormat = "0.0%"
    $wsDash.Range("W58").Formula = "=SUM(W50:W57)"; $wsDash.Range("W58").NumberFormat = "#,##0"
    $wsDash.Range("X58:Y58").Merge(); $wsDash.Range("X58").Formula = "=O58/W58"; $wsDash.Range("X58").NumberFormat = "$#,##0.00"

    # Conditional Formatting: Data bars on Approved Conv (W50:W57) & Color Scale (Green->Yellow->Red) on CPA Approved (X50:X57)
    $db = $wsDash.Range("W50:W57").FormatConditions.AddDatabar()
    $db.BarColor.Color = $AccentTeal
    $cs = $wsDash.Range("X50:X57").FormatConditions.AddColorScale(3)
    $cs.ColorScaleCriteria.Item(1).FormatColor.Color = Rgb 16 185 129
    $cs.ColorScaleCriteria.Item(2).FormatColor.Color = Rgb 245 158 11
    $cs.ColorScaleCriteria.Item(3).FormatColor.Color = Rgb 244 63 94

    # =========================================================================
    # 8. BUSINESS INSIGHTS & RECOMMENDATIONS PANELS (B60:Y65) + FOOTER (B67:Y69)
    # =========================================================================
    Write-Output "Adding Insights, Recommendations, and Footer..."
    # Left Panel: Insights (B60:M65)
    $insPanel = $wsDash.Range("B60:M65")
    $insPanel.Interior.Color = $BgCard
    $insPanel.Borders.Item(7).LineStyle = 1; $insPanel.Borders.Item(7).Color = $BorderCol
    $insPanel.Borders.Item(10).LineStyle = 1; $insPanel.Borders.Item(10).Color = $BorderCol
    $insPanel.Borders.Item(8).LineStyle = 1; $insPanel.Borders.Item(8).Color = $AccentCyan
    $insPanel.Borders.Item(9).LineStyle = 1; $insPanel.Borders.Item(9).Color = $BorderCol

    $wsDash.Range("B60:M60").Merge()
    $wsDash.Range("B60").Value2 = "TEMUAN KUNCI & INSIGHTS BISNIS (EVIDENCE-BASED)"
    $wsDash.Range("B60").Font.Size = 10; $wsDash.Range("B60").Font.Bold = $true; $wsDash.Range("B60").Font.Color = $AccentCyan; $wsDash.Range("B60").IndentLevel = 1; $wsDash.Range("B60").VerticalAlignment = -4108

    $insightsList = @(
        "1. Pemulihan 382 Baris Shifted (33,4%): Baris tanpa campaign_id menyerap `$39.085 (66,6% budget) dg CPA Approved terburuk (`$79,12 vs `$33,54 kampanye berlabel).",
        "2. Paradoks CTR vs Konversi: Usia 45-49 & Wanita unggul CTR (0,0246%), namun Click-to-Conv jatuh ke 4,23% shg CPA Approved mencapai `$119,94 (4,7x lebih mahal dr Pria 30-34: `$25,55).",
        "3. Pemborosan Budget 25,1%: Sebanyak 559 dr 1.143 iklan (48,9%) menghasilkan 0 approved conversion dengan total belanja `$14.754,42.",
        "4. Diminishing Returns Spend Tier: Tier Low (`$0,01-`$10) mencatat CPA `$8,62, sedangkan High (> `$50) membengkak ke `$74,92 (menyerap 85% budget, hanya 61,7% approved).",
        "5. Disparitas Interest Targeting: Interest 29 mencatat approval rate 43,14% (CPA `$38,22), jauh mengungguli Interest 27 pada spend serupa (approval 22,50%, CPA `$95,85)."
    )
    for ($i = 0; $i -lt $insightsList.Count; $i++) {
        $rw = 61 + $i
        $rg = $wsDash.Range("B${rw}:M${rw}")
        $rg.Merge()
        $rg.Value2 = $insightsList[$i]
        $rg.WrapText = $true
        $rg.Font.Size = 8.5
        $rg.Font.Color = $TextMain
        $rg.IndentLevel = 1
        $rg.VerticalAlignment = -4108
    }

    # Right Panel: Recommendations (N60:Y65)
    $recPanel = $wsDash.Range("N60:Y65")
    $recPanel.Interior.Color = $BgCard
    $recPanel.Borders.Item(7).LineStyle = 1; $recPanel.Borders.Item(7).Color = $BorderCol
    $recPanel.Borders.Item(10).LineStyle = 1; $recPanel.Borders.Item(10).Color = $BorderCol
    $recPanel.Borders.Item(8).LineStyle = 1; $recPanel.Borders.Item(8).Color = $AccentTeal
    $recPanel.Borders.Item(9).LineStyle = 1; $recPanel.Borders.Item(9).Color = $BorderCol

    $wsDash.Range("N60:Y60").Merge()
    $wsDash.Range("N60").Value2 = "REKOMENDASI AKSI & PRIORITAS STRATEGIS"
    $wsDash.Range("N60").Font.Size = 10; $wsDash.Range("N60").Font.Bold = $true; $wsDash.Range("N60").Font.Color = $AccentTeal; $wsDash.Range("N60").IndentLevel = 1; $wsDash.Range("N60").VerticalAlignment = -4108

    $recsList = @(
        "[P1] Hentikan/Batasi Iklan Tanpa Konversi: Terapkan stop-loss rule pd iklan dg Spend > `$50 & 0 Approved Conv (potensi realokasi `$14.754 / 25,1% budget).",
        "[P1] Realokasi Budget ke Segmen High-Efficiency: Prioritaskan segmen 30-34 (khususnya Pria, CPA `$25,55) & Kampanye 916/936/1178 dg target CPA di bwh `$45.",
        "[P2] Optimasi Bidding ke Conversion, Bukan Clicks: Kurangi bobot segmen 45-49 Wanita (`$119,94/appr) yang hanya unggul CTR namun lemah di hilir funnel.",
        "[P2] Skalakan Interest Pemenang: Tingkatkan eksposur Interest 29, 15, & 20; audit ulang landing page/kualifikasi lead untuk Interest 27 & 25 (approval <25%).",
        "[P1] Perbaiki Pipeline Ekspor Facebook Ads: Validasi skema CSV agar campaign_id & fb_campaign_id tidak hilang/bergeser sebelum pelaporan."
    )
    for ($i = 0; $i -lt $recsList.Count; $i++) {
        $rw = 61 + $i
        $rg = $wsDash.Range("N${rw}:Y${rw}")
        $rg.Merge()
        $rg.Value2 = $recsList[$i]
        $rg.WrapText = $true
        $rg.Font.Size = 8.5
        $rg.Font.Color = $TextMain
        $rg.IndentLevel = 1
        $rg.VerticalAlignment = -4108
    }

    # Footer Notes (B67:Y69)
    $ftr = $wsDash.Range("B67:Y69")
    $ftr.Interior.Color = $BgCardAlt
    $wsDash.Range("B67:Y67").Merge()
    $wsDash.Range("B67").Value2 = "DEFINISI KPI & RUMUS:  CTR = Clicks / Impressions  |  CPC = Spent / Clicks  |  CPM = (Spent / Impressions) x 1.000  |  Click-to-Conv = Total Conv / Clicks  |  Approval Rate = Approved / Total Conv  |  CPA Approved = Spent / Approved Conv"
    $wsDash.Range("B67").Font.Size = 8; $wsDash.Range("B67").Font.Color = $TextMuted; $wsDash.Range("B67").IndentLevel = 1

    $wsDash.Range("B68:Y68").Merge()
    $wsDash.Range("B68").Value2 = "CATATAN KUALITAS DATA:  (1) 382 baris mengalami pergeseran kolom di data mentah (campaign_id kosong) dan telah direkonstruksi pada data_cleaned.csv dengan label 'Unrecorded (Shifted)'.  (2) 207 baris mencatat 0 Clicks & `$0 Spend namun 76 Approved Conv (atribusi view-through/delay)."
    $wsDash.Range("B68").Font.Size = 8; $wsDash.Range("B68").Font.Color = $TextMuted; $wsDash.Range("B68").IndentLevel = 1

    $wsDash.Range("B69:Y69").Merge()
    $wsDash.Range("B69").Value2 = "BATASAN ANALISIS:  Tidak tersedia data Revenue/Nilai Order sehingga ROAS tidak dapat dihitung; hubungan antar metrik bersifat asosiasi deskriptif, bukan bukti kausalitas.  |  Disusun oleh: Yohanes Dimas Pratama"
    $wsDash.Range("B69").Font.Size = 8; $wsDash.Range("B69").Font.Color = $TextDim; $wsDash.Range("B69").IndentLevel = 1

    # =========================================================================
    # 9. PAGE SETUP FOR 1-PAGE HIGH-RES EXPORT (PRINT AREA A1:Z70)
    # =========================================================================
    Write-Output "Configuring Page Setup and saving workbook..."
    $ps = $wsDash.PageSetup
    $ps.PrintArea = "`$A`$1:`$Z`$70"
    $ps.Orientation = 2 # xlLandscape
    $ps.PaperSize = 8   # xlPaperA3
    $ps.CenterHorizontally = $true
    $ps.CenterVertically = $true
    $ps.Zoom = $false
    $ps.FitToPagesWide = 1
    $ps.FitToPagesTall = 1
    $ps.LeftMargin = $excel.InchesToPoints(0.1)
    $ps.RightMargin = $excel.InchesToPoints(0.1)
    $ps.TopMargin = $excel.InchesToPoints(0.1)
    $ps.BottomMargin = $excel.InchesToPoints(0.1)
    $ps.HeaderMargin = 0
    $ps.FooterMargin = 0

    $wb.RefreshAll()
    $excel.CalculateFull()
    $wb.SaveAs($XlsxPath, 51) # xlOpenXMLWorkbook (.xlsx)
    Write-Output "Saved Excel workbook: $XlsxPath"

    # Export complete dashboard print area to PDF via Excel native ExportAsFixedFormat
    $wsDash.ExportAsFixedFormat(0, $PdfPath, 0, $true, $false) # xlTypePDF=0, xlQualityStandard=0
    Write-Output "Exported PDF: $PdfPath"

    # Render PDF Page 1 to crisp high-resolution PNG via Windows WinRT PDF renderer
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    Add-Type -AssemblyName System.Drawing
    $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType=WindowsRuntime]
    $null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
    $null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType=WindowsRuntime]

    $asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.IsGenericMethod })[0]
    $asTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and -not $_.IsGenericMethod })[0]

    $fileOp = [Windows.Storage.StorageFile]::GetFileFromPathAsync($PdfPath)
    $fileTask = $asTaskGeneric.MakeGenericMethod([Windows.Storage.StorageFile]).Invoke($null, @($fileOp))
    $fileTask.Wait(-1) | Out-Null

    $docOp = [Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($fileTask.Result)
    $docTask = $asTaskGeneric.MakeGenericMethod([Windows.Data.Pdf.PdfDocument]).Invoke($null, @($docOp))
    $docTask.Wait(-1) | Out-Null

    $pdfPage = $docTask.Result.GetPage(0)
    $memStream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
    $renderOpts = New-Object Windows.Data.Pdf.PdfPageRenderOptions
    $renderOpts.DestinationWidth = 2800
    $renderOp = $pdfPage.RenderToStreamAsync($memStream, $renderOpts)
    $renderTask = $asTaskAction.Invoke($null, @($renderOp))
    $renderTask.Wait(-1) | Out-Null

    $memStream.Seek(0)
    $netStream = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($memStream)
    $bmp = [System.Drawing.Bitmap]::FromStream($netStream)
    $bmp.Save($PngPath, [System.Drawing.Imaging.ImageFormat]::Png)
    Write-Output ("Saved High-Res PNG: " + $PngPath + " (" + $bmp.Width + "x" + $bmp.Height + ")")
    $bmp.Dispose()
    $netStream.Dispose()
    $memStream.Dispose()
    $pdfPage.Dispose()

    if (Test-Path $PdfPath) { Remove-Item $PdfPath -Force }
}
finally {
    if ($wb -ne $null) { $wb.Close($false); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($wb) | Out-Null }
    if ($excel -ne $null) { $excel.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
