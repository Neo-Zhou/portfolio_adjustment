param([string]$Path = "outputs\xinqitian_20260820\鑫期添策略收益_后赋权.xlsx")
$ErrorActionPreference = "Stop"
$excel = $null
$workbook = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Open((Resolve-Path $Path).Path, $null, $true)
    foreach ($spec in @(
        @{ Sheet = "目标权重"; Range = "A2:D5" },
        @{ Sheet = "日度指数"; Range = "A2:G6" },
        @{ Sheet = "持仓计算"; Range = "A2:H6" },
        @{ Sheet = "持仓计算"; Range = "AI2:AK6" },
        @{ Sheet = "策略收益"; Range = "A2:K6" },
        @{ Sheet = "策略收益"; Range = "A736:K739" },
        @{ Sheet = "摘要"; Range = "A5:L9" },
        @{ Sheet = "数据说明"; Range = "A3:B10" },
        @{ Sheet = "校验"; Range = "A3:G12" }
    )) {
        $sheet = $workbook.Worksheets.Item($spec.Sheet)
        $range = $sheet.Range($spec.Range)
        Write-Output ("--- " + $spec.Sheet + "!" + $spec.Range + " ---")
        for ($r = 1; $r -le $range.Rows.Count; $r++) {
            $parts = @()
            for ($c = 1; $c -le $range.Columns.Count; $c++) {
                $cell = $range.Cells($r,$c)
                $parts += ($cell.Address($false,$false) + " [" + [string]$cell.Formula + "] => [" + [string]$cell.Text + "]")
            }
            Write-Output ($parts -join " | ")
        }
    }
}
finally {
    if ($null -ne $workbook) { $workbook.Close($false) }
    if ($null -ne $excel) { $excel.Quit() }
    [gc]::Collect(); [gc]::WaitForPendingFinalizers()
}
