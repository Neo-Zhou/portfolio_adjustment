param(
    [string]$InputDir = ".tmp\xinqitian",
    [string]$OutputDir = "outputs\xinqitian_20260820",
    [string]$OutputName = "鑫期添策略收益_后赋权.xlsx"
)

$ErrorActionPreference = "Stop"
$culture = [System.Globalization.CultureInfo]::InvariantCulture

function To-OADate([string]$value) {
    return [datetime]::ParseExact($value, "yyyy-MM-dd", $culture).ToOADate()
}

function To-DoubleOrNull($value) {
    if ($null -eq $value -or [string]::IsNullOrWhiteSpace([string]$value)) { return $null }
    return [double]::Parse([string]$value, $culture)
}

function Col-Letter([int]$column) {
    $name = ""
    while ($column -gt 0) {
        $column--
        $name = [char](65 + ($column % 26)) + $name
        $column = [math]::Floor($column / 26)
    }
    return $name
}

function Set-Header($range) {
    $range.Interior.Color = 0x5B2F13
    $range.Font.Color = 0xFFFFFF
    $range.Font.Bold = $true
    $range.HorizontalAlignment = -4108
    $range.VerticalAlignment = -4108
    $range.Borders.Item(9).LineStyle = 1
    $range.Borders.Item(9).Color = 0xA6A6A6
}

function Set-Title($sheet, [string]$rangeAddress, [string]$title) {
    $range = $sheet.Range($rangeAddress)
    $range.Merge()
    $range.Value2 = $title
    $range.Interior.Color = 0x5B2F13
    $range.Font.Color = 0xFFFFFF
    $range.Font.Bold = $true
    $range.Font.Size = 16
    $range.HorizontalAlignment = -4131
    $range.VerticalAlignment = -4108
    $range.RowHeight = 28
}

function Freeze-At($excel, $sheet, [string]$cell) {
    $sheet.Activate()
    $excel.ActiveWindow.FreezePanes = $false
    $sheet.Range($cell).Select()
    $excel.ActiveWindow.FreezePanes = $true
}

function Export-RangePng($sheet, [string]$address, [string]$path) {
    $range = $sheet.Range($address)
    $range.CopyPicture(1, 2)
    $width = [math]::Min([math]::Max($range.Width, 500), 1800)
    $height = [math]::Min([math]::Max($range.Height, 300), 1400)
    $chartObject = $sheet.ChartObjects().Add(0, 0, $width, $height)
    $chartObject.Chart.Paste() | Out-Null
    $chartObject.Chart.Export($path, "PNG") | Out-Null
    $chartObject.Delete()
}

$market = Import-Csv (Join-Path $InputDir "daily_market.csv")
$weights = Import-Csv (Join-Path $InputDir "weights_wide.csv")
$holdings = Import-Csv (Join-Path $InputDir "holding_records.csv")
$preChecks = Import-Csv (Join-Path $InputDir "pre_weight_checks.csv")
$summary = Get-Content -Raw -Encoding UTF8 (Join-Path $InputDir "summary.json") | ConvertFrom-Json
$tickers = @($summary.tickers)
$rowCount = $market.Count
$lastDataRow = $rowCount + 2
$holdingLastRow = $holdings.Count + 2
$weightLastRow = $weights.Count + 2

$outputPath = Join-Path $OutputDir $OutputName
$previewDir = Join-Path $OutputDir "previews"
New-Item -ItemType Directory -Force -Path $OutputDir, $previewDir | Out-Null
$outputPath = (Resolve-Path $OutputDir).Path + "\" + $OutputName
$previewDir = (Resolve-Path $previewDir).Path

$excel = $null
$workbook = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    $excel.Calculation = -4105
    $workbook = $excel.Workbooks.Add()

    while ($workbook.Worksheets.Count -lt 8) { $null = $workbook.Worksheets.Add() }
    $sheetNames = @("摘要", "策略收益", "持仓计算", "日度指数", "目标权重", "持仓记录", "校验", "数据说明")
    for ($i = 1; $i -le 8; $i++) { $workbook.Worksheets.Item($i).Name = $sheetNames[($i - 1)] }
    while ($workbook.Worksheets.Count -gt 8) { $workbook.Worksheets.Item($workbook.Worksheets.Count).Delete() }

    foreach ($sheet in $workbook.Worksheets) {
        $sheet.Cells.Font.Name = "Microsoft YaHei"
        $sheet.Cells.Font.Size = 10
        $sheet.Activate()
        $excel.ActiveWindow.DisplayGridlines = $false
    }

    $desc = $workbook.Worksheets.Item("数据说明")
    Set-Title $desc "A1:F1" "鑫期添策略收益｜口径与数据来源"
    $descRows = @(
        [pscustomobject]@{ Label = "项目"; Value = "说明 / 参数" },
        [pscustomobject]@{ Label = "策略名称"; Value = "鑫期添" },
        [pscustomobject]@{ Label = "成立日"; Value = (To-OADate $summary.start_date) },
        [pscustomobject]@{ Label = "数据截止日"; Value = (To-OADate $summary.end_date) },
        [pscustomobject]@{ Label = "成立日净值"; Value = 1.0 },
        [pscustomobject]@{ Label = "年投顾费率"; Value = [double]$summary.annual_advisory_fee },
        [pscustomobject]@{ Label = "赋权方式"; Value = "后赋权：调仓日先按调仓前持仓完成当日估值，收盘后按调仓后权重重置；新权重自下一自然日收益生效" },
        [pscustomobject]@{ Label = "持有方式"; Value = "调仓区间内固定份额持有，权重随基金净值漂移，不做日频再平衡" },
        [pscustomobject]@{ Label = "计费方式"; Value = "按自然日计提，日费率 = 年费率 / 365；成立当日不计费" },
        [pscustomobject]@{ Label = "估值频率"; Value = "自然日；非货币基金无披露日沿用最近复权净值，货币基金按万份收益累计" }
    )
    for ($i = 0; $i -lt $descRows.Count; $i++) {
        $desc.Cells(3 + $i, 1).Value = $descRows[$i].Label
        $descValue = $descRows[$i].Value
        if ($descValue -is [double] -or $descValue -is [int]) {
            $desc.Cells(3 + $i, 2).Value = [double]$descValue
        } else {
            $desc.Cells(3 + $i, 2).Value = [string]$descValue
        }
    }
    Set-Header $desc.Range("A3:B3")
    $desc.Range("A4:A12").Font.Bold = $true
    $desc.Range("B5:B6").NumberFormat = "yyyy-mm-dd"
    $desc.Range("B7").NumberFormat = "0.0000"
    $desc.Range("B8").NumberFormat = "0.00%"
    $desc.Range("B8").Font.Color = 0xFF0000
    $desc.Range("B8").Interior.Color = 0xCCFFFF
    $desc.Range("B8").AddComment("可编辑假设：年投顾费率。当前按持仓材料说明取 0.3%。") | Out-Null
    $sourceRows = @(
        [pscustomobject]@{ A = "数据项"; B = "接口 / 文件"; C = "用途"; D = "来源" },
        [pscustomobject]@{ A = "非货币基金复权净值"; B = "FundNavGet / ADJUST_NAV"; C = "分红与拆分后收益"; D = "https://api.wmcloud.com/data/v1/api/fund/getFundNav.csv" },
        [pscustomobject]@{ A = "货币基金万份收益"; B = "FundDivmGet / dailyProfit"; C = "货币基金每日收益累计"; D = "https://api.wmcloud.com/data/v1/api/fund/getFundDivm.csv" },
        [pscustomobject]@{ A = "调仓材料"; B = "files/file_his_comb/鑫期添.xlsx"; C = "建仓、调仓与目标权重"; D = "本项目持仓材料" }
    )
    for ($i = 0; $i -lt $sourceRows.Count; $i++) {
        $desc.Cells(14 + $i, 1).Value = $sourceRows[$i].A
        $desc.Cells(14 + $i, 2).Value = $sourceRows[$i].B
        $desc.Cells(14 + $i, 3).Value = $sourceRows[$i].C
        $desc.Cells(14 + $i, 4).Value = $sourceRows[$i].D
    }
    Set-Header $desc.Range("A14:D14")
    $desc.Range("D15:D16").Font.Color = 0x808000
    $legendRows = @(
        [pscustomobject]@{ A = "颜色图例"; B = "含义"; C = "示例"; D = "备注" },
        [pscustomobject]@{ A = "蓝色字体"; B = "可编辑假设"; C = "年投顾费率"; D = "修改后工作簿公式自动更新" },
        [pscustomobject]@{ A = "绿色字体"; B = "跨工作表引用"; C = "摘要和策略收益"; D = "引用其他工作表的公式" },
        [pscustomobject]@{ A = "黑色字体"; B = "工作表内公式 / 原始数据"; C = "净值累计、目标权重"; D = "" },
        [pscustomobject]@{ A = "红/绿色状态"; B = "校验异常 / 通过"; C = "CHECK / OK"; D = "校验页汇总" }
    )
    for ($i = 0; $i -lt $legendRows.Count; $i++) {
        $desc.Cells(19 + $i, 1).Value = $legendRows[$i].A
        $desc.Cells(19 + $i, 2).Value = $legendRows[$i].B
        $desc.Cells(19 + $i, 3).Value = $legendRows[$i].C
        $desc.Cells(19 + $i, 4).Value = $legendRows[$i].D
    }
    Set-Header $desc.Range("A19:D19")
    $desc.Columns("A").ColumnWidth = 24
    $desc.Columns("B").ColumnWidth = 64
    $desc.Columns("C").ColumnWidth = 28
    $desc.Columns("D").ColumnWidth = 62
    $desc.Range("A3:D23").WrapText = $true
    $desc.Rows("8:12").RowHeight = 36
    $desc.Rows("15:17").RowHeight = 32

    $weightSheet = $workbook.Worksheets.Item("目标权重")
    Set-Title $weightSheet ("A1:" + (Col-Letter (1 + $tickers.Count)) + "1") "调仓后目标权重（输入材料）"
    $weightSheet.Range("A2").Resize(1, 1 + $tickers.Count).NumberFormat = "@"
    $weightSheet.Cells(2,1).Value = "生效日期"
    for ($j = 0; $j -lt $tickers.Count; $j++) { $weightSheet.Cells(2,$j + 2).Value = [string]$tickers[$j] }
    Set-Header $weightSheet.Range("A2").Resize(1, 1 + $tickers.Count)
    $weightData = [object[,]]::new($weights.Count, 1 + $tickers.Count)
    for ($i = 0; $i -lt $weights.Count; $i++) {
        $weightData[$i,0] = To-OADate $weights[$i].date
        for ($j = 0; $j -lt $tickers.Count; $j++) { $weightData[$i,($j + 1)] = To-DoubleOrNull $weights[$i].($tickers[$j]) }
    }
    $weightSheet.Range("A3").Resize($weights.Count, 1 + $tickers.Count).Value2 = $weightData
    $weightSheet.Range("A3:A$weightLastRow").NumberFormat = "yyyy-mm-dd"
    $weightSheet.Range("B3:" + (Col-Letter (1 + $tickers.Count)) + $weightLastRow).NumberFormat = "0.0000%"
    $weightSheet.Range("A2:" + (Col-Letter (1 + $tickers.Count)) + $weightLastRow).AutoFilter() | Out-Null
    $weightSheet.Columns("A").ColumnWidth = 13
    $weightSheet.Range("B:" + (Col-Letter (1 + $tickers.Count))).ColumnWidth = 11

    $holdingSheet = $workbook.Worksheets.Item("持仓记录")
    Set-Title $holdingSheet "A1:I1" "鑫期添建仓与调仓记录（原始材料整理）"
    $holdingHeaders = @("生效日期", "资产大类", "二级市场", "产品代码", "产品名称", "调整类型", "初始配比", "调仓前配比", "调仓后配比")
    $holdingHeaderData = [object[,]]::new(1, $holdingHeaders.Count)
    for ($j = 0; $j -lt $holdingHeaders.Count; $j++) { $holdingHeaderData[0,$j] = $holdingHeaders[$j] }
    $holdingSheet.Range("A2:I2").Value2 = $holdingHeaderData
    Set-Header $holdingSheet.Range("A2:I2")
    $holdingData = [object[,]]::new($holdings.Count, 9)
    for ($i = 0; $i -lt $holdings.Count; $i++) {
        $h = $holdings[$i]
        $holdingData[$i,0] = To-OADate $h.生效日期
        $holdingData[$i,1] = $h.资产大类
        $holdingData[$i,2] = $h.二级市场
        $holdingData[$i,3] = "'" + $h.产品代码
        $holdingData[$i,4] = $h.产品名称
        $holdingData[$i,5] = $h.调整类型
        $holdingData[$i,6] = To-DoubleOrNull $h.初始配比
        $holdingData[$i,7] = To-DoubleOrNull $h.调仓前配比
        $holdingData[$i,8] = To-DoubleOrNull $h.调仓后配比
    }
    $holdingSheet.Range("A3:I$holdingLastRow").Value2 = $holdingData
    $holdingSheet.Range("A3:A$holdingLastRow").NumberFormat = "yyyy-mm-dd"
    $holdingSheet.Range("G3:I$holdingLastRow").NumberFormat = "0.0000%"
    $holdingSheet.Range("A2:I$holdingLastRow").AutoFilter() | Out-Null
    $holdingSheet.Columns("A").ColumnWidth = 13
    $holdingSheet.Columns("B:C").ColumnWidth = 13
    $holdingSheet.Columns("D").ColumnWidth = 11
    $holdingSheet.Columns("E").ColumnWidth = 42
    $holdingSheet.Columns("F").ColumnWidth = 11
    $holdingSheet.Columns("G:I").ColumnWidth = 13

    $indexSheet = $workbook.Worksheets.Item("日度指数")
    $indexLastCol = 1 + 2 * $tickers.Count
    Set-Title $indexSheet ("A1:" + (Col-Letter $indexLastCol) + "1") "优矿基金数据与估值指数（自然日对齐）"
    $indexHeaders = [object[,]]::new(1, $indexLastCol)
    $indexHeaders[0,0] = "日期"
    for ($j = 0; $j -lt $tickers.Count; $j++) {
        $ticker = $tickers[$j]
        $indexHeaders[0,(1 + 2*$j)] = if ($ticker -eq "000905") { "$ticker 万份收益" } else { "$ticker 原始复权净值" }
        $indexHeaders[0,(2 + 2*$j)] = "$ticker 计价指数"
    }
    $indexSheet.Range("A2").Resize(1, $indexLastCol).Value2 = $indexHeaders
    Set-Header $indexSheet.Range("A2").Resize(1, $indexLastCol)
    $dateRawData = [object[,]]::new($rowCount, 1 + $tickers.Count)
    for ($i = 0; $i -lt $rowCount; $i++) {
        $dateRawData[$i,0] = To-OADate $market[$i].date
        for ($j = 0; $j -lt $tickers.Count; $j++) { $dateRawData[$i,($j + 1)] = To-DoubleOrNull $market[$i].("raw_" + $tickers[$j]) }
    }
    $dateArray = [object[,]]::new($rowCount, 1)
    for ($i = 0; $i -lt $rowCount; $i++) { $dateArray[$i,0] = $dateRawData[$i,0] }
    $indexSheet.Range("A3:A$lastDataRow").Value2 = $dateArray
    for ($j = 0; $j -lt $tickers.Count; $j++) {
        $rawCol = 2 + 2*$j
        $idxCol = $rawCol + 1
        $rawArray = [object[,]]::new($rowCount,1)
        for ($i = 0; $i -lt $rowCount; $i++) { $rawArray[$i,0] = $dateRawData[$i,($j + 1)] }
        $indexSheet.Cells(3,$rawCol).Resize($rowCount,1).Value2 = $rawArray
        $rawLetter = Col-Letter $rawCol
        $idxLetter = Col-Letter $idxCol
        if ($tickers[$j] -eq "000905") {
            $indexSheet.Cells(3,$idxCol).Formula = "=1"
            $indexSheet.Cells(4,$idxCol).Formula = ('={0}3*(1+IF({1}4="",0,{1}4)/10000)' -f $idxLetter, $rawLetter)
        } else {
            $indexSheet.Cells(3,$idxCol).Formula = ('=IF({0}3="",1,{0}3)' -f $rawLetter)
            $indexSheet.Cells(4,$idxCol).Formula = ('=IF({0}4="",{1}3,{0}4)' -f $rawLetter, $idxLetter)
        }
        $indexSheet.Range($idxLetter + "4:" + $idxLetter + $lastDataRow).FillDown() | Out-Null
        $indexSheet.Range($rawLetter + "3:" + $idxLetter + $lastDataRow).NumberFormat = "0.000000"
        $indexSheet.Range($idxLetter + "3:" + $idxLetter + $lastDataRow).Font.Color = 0x000000
    }
    $indexSheet.Range("A3:A$lastDataRow").NumberFormat = "yyyy-mm-dd"
    $indexSheet.Range("A2:" + (Col-Letter $indexLastCol) + $lastDataRow).AutoFilter() | Out-Null
    $indexSheet.Range("A2:" + (Col-Letter $indexLastCol) + "2").WrapText = $true
    $indexSheet.Rows("2:2").RowHeight = 36
    $indexSheet.Columns("A").ColumnWidth = 13
    $indexSheet.Range("B:" + (Col-Letter $indexLastCol)).ColumnWidth = 18

    $calcSheet = $workbook.Worksheets.Item("持仓计算")
    $grossTotalCol = 3 + 2*$tickers.Count
    $feeCol = $grossTotalCol + 1
    $navCol = $grossTotalCol + 2
    Set-Title $calcSheet ("A1:" + (Col-Letter $navCol) + "1") "后赋权持仓滚动计算（公式）"
    $calcHeaders = [object[,]]::new(1, $navCol)
    $calcHeaders[0,0] = "日期"
    $calcHeaders[0,1] = "是否调仓"
    for ($j = 0; $j -lt $tickers.Count; $j++) {
        $calcHeaders[0,(2 + 2*$j)] = $tickers[$j] + " 调仓前资产"
        $calcHeaders[0,(3 + 2*$j)] = $tickers[$j] + " 收盘后资产"
    }
    $calcHeaders[0,($grossTotalCol - 1)] = "费前总资产"
    $calcHeaders[0,($feeCol - 1)] = "当日投顾费"
    $calcHeaders[0,($navCol - 1)] = "费后净值"
    $calcSheet.Range("A2").Resize(1, $navCol).Value2 = $calcHeaders
    Set-Header $calcSheet.Range("A2").Resize(1, $navCol)
    $calcSheet.Range("A3").Formula = "='日度指数'!A3"
    $calcSheet.Range("A4").Formula = "='日度指数'!A4"
    $calcSheet.Range("A4:A$lastDataRow").FillDown() | Out-Null
    $calcSheet.Range("B3").Formula = "=COUNTIF('目标权重'!`$A`$3:`$A`$$weightLastRow,A3)>0"
    $calcSheet.Range("B4").Formula = "=COUNTIF('目标权重'!`$A`$3:`$A`$$weightLastRow,A4)>0"
    $calcSheet.Range("B4:B$lastDataRow").FillDown() | Out-Null
    for ($j = 0; $j -lt $tickers.Count; $j++) {
        $grossCol = 3 + 2*$j
        $endCol = $grossCol + 1
        $grossLetter = Col-Letter $grossCol
        $endLetter = Col-Letter $endCol
        $idxLetter = Col-Letter (3 + 2*$j)
        $weightLetter = Col-Letter (2 + $j)
        $calcSheet.Cells(3,$grossCol).Formula = "=SUMIFS('目标权重'!`$$weightLetter`$3:`$$weightLetter`$$weightLastRow,'目标权重'!`$A`$3:`$A`$$weightLastRow,`$A3)"
        $calcSheet.Cells(3,$endCol).Formula = "=$grossLetter" + "3"
        $calcSheet.Cells(4,$grossCol).Formula = "=$endLetter" + "3*'日度指数'!$idxLetter" + "4/'日度指数'!$idxLetter" + "3"
        $calcSheet.Cells(4,$endCol).Formula = "=IF(`$B4,`$" + (Col-Letter $navCol) + "4*SUMIFS('目标权重'!`$$weightLetter`$3:`$$weightLetter`$$weightLastRow,'目标权重'!`$A`$3:`$A`$$weightLastRow,`$A4),$grossLetter" + "4*`$" + (Col-Letter $navCol) + "4/`$" + (Col-Letter $grossTotalCol) + "4)"
        $calcSheet.Range($grossLetter + "4:" + $grossLetter + $lastDataRow).FillDown() | Out-Null
        $calcSheet.Range($endLetter + "4:" + $endLetter + $lastDataRow).FillDown() | Out-Null
    }
    $grossTotalLetter = Col-Letter $grossTotalCol
    $feeLetter = Col-Letter $feeCol
    $navLetter = Col-Letter $navCol
    $grossCellsRow3 = (($tickers | ForEach-Object -Begin { $j = 0 } -Process { $cell = (Col-Letter (3 + 2*$j)) + "3"; $j++; $cell }) -join ",")
    $grossCellsRow4 = (($tickers | ForEach-Object -Begin { $j = 0 } -Process { $cell = (Col-Letter (3 + 2*$j)) + "4"; $j++; $cell }) -join ",")
    $calcSheet.Cells(3,$grossTotalCol).Formula = "=SUM($grossCellsRow3)"
    $calcSheet.Cells(3,$feeCol).Formula = "=0"
    $calcSheet.Cells(3,$navCol).Formula = "=$grossTotalLetter" + "3"
    $calcSheet.Cells(4,$grossTotalCol).Formula = "=SUM($grossCellsRow4)"
    $calcSheet.Cells(4,$feeCol).Formula = "=$grossTotalLetter" + "4*'数据说明'!`$B`$8/365"
    $calcSheet.Cells(4,$navCol).Formula = "=$grossTotalLetter" + "4-$feeLetter" + "4"
    $calcSheet.Range($grossTotalLetter + "4:" + $grossTotalLetter + $lastDataRow).FillDown() | Out-Null
    $calcSheet.Range($feeLetter + "4:" + $feeLetter + $lastDataRow).FillDown() | Out-Null
    $calcSheet.Range($navLetter + "4:" + $navLetter + $lastDataRow).FillDown() | Out-Null
    $calcSheet.Range("A3:A$lastDataRow").NumberFormat = "yyyy-mm-dd"
    $calcSheet.Range("C3:" + $navLetter + $lastDataRow).NumberFormat = "0.00000000"
    $calcSheet.Range("A3:" + $navLetter + $lastDataRow).Font.Color = 0x008000
    $calcSheet.Range($grossTotalLetter + "3:" + $navLetter + $lastDataRow).Font.Color = 0x000000
    $calcSheet.Range("A2:" + $navLetter + "2").WrapText = $true
    $calcSheet.Rows("2:2").RowHeight = 36
    $calcSheet.Columns("A").ColumnWidth = 13
    $calcSheet.Columns("B").ColumnWidth = 11
    $calcSheet.Range("C:" + $navLetter).ColumnWidth = 18

    $resultSheet = $workbook.Worksheets.Item("策略收益")
    Set-Title $resultSheet "A1:K1" "鑫期添策略收益（日度，成立日 = 1）"
    $resultSheet.Range("A2:K2").Value2 = @(@("日期", "费前日收益", "投顾费（净值）", "费后日收益", "策略净值", "累计收益", "历史峰值", "回撤", "是否调仓", "无投顾费净值", "费用拖累"))
    Set-Header $resultSheet.Range("A2:K2")
    $resultSheet.Range("A3").Formula = "='持仓计算'!A3"
    $resultSheet.Range("B3:D3").Value2 = @(@(0,0,0))
    $resultSheet.Range("E3").Formula = "='持仓计算'!$navLetter" + "3"
    $resultSheet.Range("F3").Formula = "=E3-1"
    $resultSheet.Range("G3").Formula = "=E3"
    $resultSheet.Range("H3").Formula = "=E3/G3-1"
    $resultSheet.Range("I3").Formula = "='持仓计算'!B3"
    $resultSheet.Range("J3").Formula = "=1"
    $resultSheet.Range("K3").Formula = "=J3-E3"
    $resultSheet.Range("A4").Formula = "='持仓计算'!A4"
    $resultSheet.Range("B4").Formula = "='持仓计算'!$grossTotalLetter" + "4/'持仓计算'!$navLetter" + "3-1"
    $resultSheet.Range("C4").Formula = "='持仓计算'!$feeLetter" + "4"
    $resultSheet.Range("D4").Formula = "='持仓计算'!$navLetter" + "4/'持仓计算'!$navLetter" + "3-1"
    $resultSheet.Range("E4").Formula = "='持仓计算'!$navLetter" + "4"
    $resultSheet.Range("F4").Formula = "=E4-1"
    $resultSheet.Range("G4").Formula = "=MAX(G3,E4)"
    $resultSheet.Range("H4").Formula = "=E4/G4-1"
    $resultSheet.Range("I4").Formula = "='持仓计算'!B4"
    $resultSheet.Range("J4").Formula = "=J3*(1+B4)"
    $resultSheet.Range("K4").Formula = "=J4-E4"
    $resultSheet.Range("A4:K$lastDataRow").FillDown() | Out-Null
    $resultSheet.Range("A3:A$lastDataRow").NumberFormat = "yyyy-mm-dd"
    $resultSheet.Range("B3:B$lastDataRow").NumberFormat = "0.0000%"
    $resultSheet.Range("C3:C$lastDataRow").NumberFormat = "0.00000000"
    $resultSheet.Range("D3:D$lastDataRow").NumberFormat = "0.0000%"
    $resultSheet.Range("E3:E$lastDataRow").NumberFormat = "0.000000"
    $resultSheet.Range("F3:F$lastDataRow").NumberFormat = "0.00%"
    $resultSheet.Range("G3:G$lastDataRow").NumberFormat = "0.000000"
    $resultSheet.Range("H3:H$lastDataRow").NumberFormat = "0.00%"
    $resultSheet.Range("J3:K$lastDataRow").NumberFormat = "0.000000"
    $resultSheet.Range("A3:E$lastDataRow").Font.Color = 0x008000
    $resultSheet.Range("F3:H$lastDataRow").Font.Color = 0x000000
    $resultSheet.Range("I3:I$lastDataRow").Font.Color = 0x008000
    $resultSheet.Range("J3:K$lastDataRow").Font.Color = 0x000000
    $resultSheet.Range("H3:H$lastDataRow").FormatConditions.Add(1, 6, "=0") | Out-Null
    $resultSheet.Range("H3:H$lastDataRow").FormatConditions.Item(1).Interior.Color = 0xE6E6FF
    $resultSheet.Range("A2:K$lastDataRow").AutoFilter() | Out-Null
    $resultSheet.Columns("A").ColumnWidth = 13
    $resultSheet.Columns("B:D").ColumnWidth = 13
    $resultSheet.Columns("E:G").ColumnWidth = 14
    $resultSheet.Columns("H:K").ColumnWidth = 13

    $checkSheet = $workbook.Worksheets.Item("校验")
    Set-Title $checkSheet "A1:G1" "模型校验"
    $checkSheet.Range("A3:G3").Value2 = @(@("检查项", "实际值", "预期值", "差异", "容差", "状态", "说明"))
    Set-Header $checkSheet.Range("A3:G3")
    $checkRows = 5 + $weights.Count
    $checkSheet.Range("A4:G4").Value2 = @(@("独立复算末日净值", $null, [double]$summary.latest_nav, $null, 0.00000001, $null, "Excel 公式结果与独立 Python 标准库复算对比"))
    $checkSheet.Range("B4").Formula = "='策略收益'!E$lastDataRow"
    $checkSheet.Range("D4").Formula = "=B4-C4"
    $checkSheet.Range("F4").Formula = '=IF(ABS(D4)<=E4,"OK","CHECK")'
    for ($i = 0; $i -lt $weights.Count; $i++) {
        $r = 5 + $i
        $wr = 3 + $i
        $checkSheet.Cells($r,1).Value2 = "目标权重合计 " + $weights[$i].date
        $checkSheet.Cells($r,2).Formula = ('=SUM(''目标权重''!B{0}:Q{0})' -f $wr)
        $checkSheet.Cells($r,3).Value2 = 1.0
        $checkSheet.Cells($r,4).Formula = "=B$r-C$r"
        $checkSheet.Cells($r,5).Value2 = 0.00000001
        $checkSheet.Cells($r,6).Formula = ('=IF(ABS(D{0})<=E{0},"OK","CHECK")' -f $r)
        $checkSheet.Cells($r,7).Value2 = "调仓后权重应为 100%"
    }
    $modelStatusRow = 6 + $weights.Count
    $checkSheet.Cells($modelStatusRow,1).Value2 = "模型总状态"
    $checkSheet.Cells($modelStatusRow,6).Formula = ('=IF(COUNTIF(F4:F{0},"CHECK")=0,"OK","CHECK")' -f (5 + $weights.Count - 1))
    $preStart = $modelStatusRow + 3
    $checkSheet.Range("A$preStart:G$preStart").Value2 = @(@("调仓日", "产品代码", "模型调仓前权重", "材料调仓前权重", "差异", "状态", "说明"))
    Set-Header $checkSheet.Range("A$preStart:G$preStart")
    $dateRowMap = @{}
    for ($i = 0; $i -lt $market.Count; $i++) { $dateRowMap[$market[$i].date] = 3 + $i }
    for ($i = 0; $i -lt $preChecks.Count; $i++) {
        $r = $preStart + 1 + $i
        $tickerIndex = [array]::IndexOf($tickers, $preChecks[$i].ticker)
        $calcRow = $dateRowMap[$preChecks[$i].date]
        $grossPositionLetter = Col-Letter (3 + 2*$tickerIndex)
        $checkSheet.Cells($r,1).Value2 = To-OADate $preChecks[$i].date
        $checkSheet.Cells($r,2).Value2 = "'" + $preChecks[$i].ticker
        $checkSheet.Cells($r,3).Formula = "='持仓计算'!$grossPositionLetter$calcRow/'持仓计算'!`$$grossTotalLetter`$$calcRow"
        $checkSheet.Cells($r,4).Formula = "=SUMIFS('持仓记录'!`$H`$3:`$H`$$holdingLastRow,'持仓记录'!`$A`$3:`$A`$$holdingLastRow,`$A$r,'持仓记录'!`$D`$3:`$D`$$holdingLastRow,`$B$r)"
        $checkSheet.Cells($r,5).Formula = "=C$r-D$r"
        $checkSheet.Cells($r,6).Formula = ('=IF(ABS(E{0})<=0.00005,"OK","CHECK")' -f $r)
        $checkSheet.Cells($r,7).Value2 = "后赋权时点一致性；容差 0.005 个百分点"
    }
    $preLast = $preStart + $preChecks.Count
    $checkSheet.Range("B4:E" + ($modelStatusRow - 1)).NumberFormat = "0.00000000"
    $checkSheet.Range("A" + ($preStart + 1) + ":A$preLast").NumberFormat = "yyyy-mm-dd"
    $checkSheet.Range("C" + ($preStart + 1) + ":E$preLast").NumberFormat = "0.0000%"
    $checkSheet.Range("F4:F$preLast").FormatConditions.Add(1, 3, '="OK"') | Out-Null
    $checkSheet.Range("F4:F$preLast").FormatConditions.Item(1).Interior.Color = 0xC6EFCE
    $checkSheet.Range("F4:F$preLast").FormatConditions.Add(1, 3, '="CHECK"') | Out-Null
    $checkSheet.Range("F4:F$preLast").FormatConditions.Item(2).Interior.Color = 0xC7CEFF
    $checkSheet.Columns("A").ColumnWidth = 26
    $checkSheet.Columns("B").ColumnWidth = 13
    $checkSheet.Columns("C:E").ColumnWidth = 18
    $checkSheet.Columns("F").ColumnWidth = 12
    $checkSheet.Columns("G").ColumnWidth = 44

    $summarySheet = $workbook.Worksheets.Item("摘要")
    Set-Title $summarySheet "A1:L1" "鑫期添策略收益｜后赋权复算"
    $summarySheet.Range("A3:L3").Merge()
    $summarySheet.Range("A3").Value2 = "成立日净值 1｜数据截至 " + $summary.end_date + "｜年投顾费 0.30% 按自然日计提"
    $summarySheet.Range("A3").Font.Color = 0x666666
    $summarySheet.Range("A5:L5").Value2 = @(@("成立日", $null, "数据截止", $null, "最新净值", $null, "累计收益", $null, "年化收益", $null, "最大回撤", $null))
    $summarySheet.Range("A5:L5").Interior.Color = 0xE8DDD3
    $summarySheet.Range("A5:L5").Font.Bold = $true
    $summarySheet.Range("A5:L5").WrapText = $true
    $summarySheet.Rows("5:5").RowHeight = 30
    $summarySheet.Range("A6").Formula = "='策略收益'!A3"
    $summarySheet.Range("C6").Formula = "='策略收益'!A$lastDataRow"
    $summarySheet.Range("E6").Formula = "='策略收益'!E$lastDataRow"
    $summarySheet.Range("G6").Formula = "='策略收益'!F$lastDataRow"
    $summarySheet.Range("I6").Formula = "=E6^(365/(C6-A6))-1"
    $summarySheet.Range("K6").Formula = "=MIN('策略收益'!H3:H$lastDataRow)"
    foreach ($cell in @("A6","C6","E6","G6","I6","K6")) { $summarySheet.Range($cell).Resize(1,2).Merge() }
    $summarySheet.Range("A6:L6").Font.Size = 15
    $summarySheet.Range("A6:L6").Font.Bold = $true
    $summarySheet.Range("A6:L6").HorizontalAlignment = -4108
    $summarySheet.Range("A6:D6").NumberFormat = "yyyy-mm-dd"
    $summarySheet.Range("E6:F6").NumberFormat = "0.000000"
    $summarySheet.Range("G6:L6").NumberFormat = "0.00%"
    $summarySheet.Range("A6:L6").Font.Color = 0x008000
    $summarySheet.Range("A8:L8").Value2 = @(@("无费净值", $null, "无费累计收益", $null, "费用拖累", $null, "年化波动率", $null, "累计投顾费（净值）", $null, "调仓次数", $null))
    $summarySheet.Range("A8:L8").Interior.Color = 0xF2F2F2
    $summarySheet.Range("A8:L8").Font.Bold = $true
    $summarySheet.Range("A8:L8").WrapText = $true
    $summarySheet.Rows("8:8").RowHeight = 30
    $summarySheet.Range("A9").Formula = "='策略收益'!J$lastDataRow"
    $summarySheet.Range("C9").Formula = "=A9-1"
    $summarySheet.Range("E9").Formula = "='策略收益'!K$lastDataRow"
    $summarySheet.Range("G9").Formula = "=STDEV.P('策略收益'!D4:D$lastDataRow)*SQRT(365)"
    $summarySheet.Range("I9").Formula = "=SUM('策略收益'!C3:C$lastDataRow)"
    $summarySheet.Range("K9").Value2 = $weights.Count - 1
    foreach ($cell in @("A9","C9","E9","G9","I9","K9")) { $summarySheet.Range($cell).Resize(1,2).Merge() }
    $summarySheet.Range("A9:L9").Font.Size = 13
    $summarySheet.Range("A9:L9").Font.Bold = $true
    $summarySheet.Range("A9:L9").HorizontalAlignment = -4108
    $summarySheet.Range("A9:L9").VerticalAlignment = -4108
    $summarySheet.Rows("9:9").RowHeight = 24
    $summarySheet.Range("A9:B9").NumberFormat = "0.000000"
    $summarySheet.Range("C9:H9").NumberFormat = "0.00%"
    $summarySheet.Range("I9:J9").NumberFormat = "0.000000"
    $summarySheet.Range("A9:J9").Font.Color = 0x008000
    $summarySheet.Range("A13:L13").Merge()
    $summarySheet.Range("A13").Value2 = "策略净值走势"
    $summarySheet.Range("A13").Interior.Color = 0x5B2F13
    $summarySheet.Range("A13").Font.Color = 0xFFFFFF
    $summarySheet.Range("A13").Font.Bold = $true
    $chartObj = $summarySheet.ChartObjects().Add($summarySheet.Range("A15").Left, $summarySheet.Range("A15").Top, 910, 310)
    $chart = $chartObj.Chart
    $chart.ChartType = 4
    $chart.HasTitle = $true
    $chart.ChartTitle.Text = "费后净值与无费净值"
    $series1 = $chart.SeriesCollection().NewSeries()
    $series1.Name = "='策略收益'!`$E`$2"
    $series1.XValues = "='策略收益'!`$A`$3:`$A`$$lastDataRow"
    $series1.Values = "='策略收益'!`$E`$3:`$E`$$lastDataRow"
    $series1.Format.Line.ForeColor.RGB = 0x5B2F13
    $series1.Format.Line.Weight = 2.25
    $series2 = $chart.SeriesCollection().NewSeries()
    $series2.Name = "='策略收益'!`$J`$2"
    $series2.XValues = "='策略收益'!`$A`$3:`$A`$$lastDataRow"
    $series2.Values = "='策略收益'!`$J`$3:`$J`$$lastDataRow"
    $series2.Format.Line.ForeColor.RGB = 0xB4A582
    $series2.Format.Line.Weight = 1.5
    $chart.HasLegend = $true
    $chart.Legend.Position = -4107
    $chart.Axes(2).TickLabels.NumberFormat = "0.000"
    $chart.Axes(1).TickLabels.NumberFormat = "yyyy-mm"
    $summarySheet.Range("A37:L37").Merge()
    $summarySheet.Range("A37").Value2 = "结论：调仓前权重与持仓材料最大偏差 " + ([math]::Round([double]$summary.max_abs_pre_weight_difference*100, 6)).ToString($culture) + " 个百分点；模型状态见 [校验] 页。"
    $summarySheet.Range("A37").Interior.Color = 0xE2F0D9
    $summarySheet.Range("A37").Font.Bold = $true
    $summarySheet.Range("A39:L42").Merge()
    $summarySheet.Range("A39").Value2 = "计算口径：成立日 2024-08-13 净值设为 1；调仓区间内按固定份额持有；调仓日先计入旧持仓收益，再按调仓后权重重置（后赋权）；年投顾费 0.3% 按自然日 /365 计提。非货币基金使用优矿复权净值，货币基金使用万份收益复利累计。"
    $summarySheet.Range("A39").WrapText = $true
    $summarySheet.Range("A39").VerticalAlignment = -4160
    $summarySheet.Rows("39:42").RowHeight = 20
    $summarySheet.Columns("A:L").ColumnWidth = 8.5

    Freeze-At $excel $resultSheet "A3"
    Freeze-At $excel $calcSheet "C3"
    Freeze-At $excel $indexSheet "B3"
    Freeze-At $excel $weightSheet "B3"
    Freeze-At $excel $holdingSheet "A3"
    Freeze-At $excel $checkSheet "A4"

    $excel.CalculateFullRebuild()
    $workbook.SaveAs($outputPath, 51)
    $excel.CalculateFullRebuild()
    $workbook.Save()

    $formulaErrors = @()
    foreach ($sheet in $workbook.Worksheets) {
        $used = $sheet.UsedRange
        foreach ($token in @("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!")) {
            $found = $used.Find($token, $null, -4163, 2, 1, 1, $false)
            if ($null -ne $found) { $formulaErrors += ($sheet.Name + "!" + $found.Address() + "=" + $token) }
        }
    }

    $checkStatus = [string]$checkSheet.Cells($modelStatusRow,6).Text
    $lastNav = [double]$resultSheet.Cells($lastDataRow,5).Value2
    $expectedNav = [double]$summary.latest_nav
    $qa = [ordered]@{
        output = $outputPath
        last_row = $lastDataRow
        last_nav = $lastNav
        independent_nav = $expectedNav
        nav_difference = $lastNav - $expectedNav
        model_status = $checkStatus
        formula_errors = $formulaErrors
    }
    $qa | ConvertTo-Json -Depth 5 | Set-Content -Encoding utf8 (Join-Path $OutputDir "qa.json")

    Export-RangePng $summarySheet "A1:L42" (Join-Path $previewDir "01_摘要.png")
    $chart.Export((Join-Path $previewDir "01_摘要_图表.png"), "PNG") | Out-Null
    Export-RangePng $resultSheet "A1:K28" (Join-Path $previewDir "02_策略收益.png")
    Export-RangePng $calcSheet ("A1:" + (Col-Letter $navCol) + "14") (Join-Path $previewDir "03_持仓计算.png")
    Export-RangePng $indexSheet ("A1:" + (Col-Letter $indexLastCol) + "14") (Join-Path $previewDir "04_日度指数.png")
    Export-RangePng $weightSheet ("A1:" + (Col-Letter (1 + $tickers.Count)) + "$weightLastRow") (Join-Path $previewDir "05_目标权重.png")
    Export-RangePng $holdingSheet "A1:I28" (Join-Path $previewDir "06_持仓记录.png")
    Export-RangePng $checkSheet "A1:G28" (Join-Path $previewDir "07_校验.png")
    Export-RangePng $desc "A1:D23" (Join-Path $previewDir "08_数据说明.png")

    Write-Output ($qa | ConvertTo-Json -Depth 5)
}
finally {
    if ($null -ne $workbook) { $workbook.Close($true) }
    if ($null -ne $excel) { $excel.Quit() }
    [gc]::Collect()
    [gc]::WaitForPendingFinalizers()
}
