# ============================================================
# 暗区突围直播数据看板 - 一键更新脚本
# 用法: 右键 -> "使用 PowerShell 运行" 或在终端执行:
#        powershell -ExecutionPolicy Bypass -File update_dashboard.ps1
#
# 每周更新数据后运行此脚本即可生成最新看板。
# ============================================================

$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$DataSourceDir = Join-Path $ScriptDir "数据源"

$anchorExcel = Join-Path $DataSourceDir "【抖音】直播数据整理 (1).xlsx"
$platformExcel = Join-Path $DataSourceDir "【直播大盘数据】总表（ai训练版）.xlsx"
$jsonOut = Join-Path $ScriptDir "excel_data.json"
$builderPy = Join-Path $ScriptDir "build_dashboard.py"

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  暗区突围直播数据看板 - 更新工具" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

Write-Host "[1/4] 检查数据源..." -ForegroundColor Yellow
if (-not (Test-Path $anchorExcel)) {
    Write-Host "  错误: 找不到主播数据文件" -ForegroundColor Red
    Write-Host "  $anchorExcel" -ForegroundColor Red
    exit 1
}
if (-not (Test-Path $platformExcel)) {
    Write-Host "  错误: 找不到大盘数据文件" -ForegroundColor Red
    Write-Host "  $platformExcel" -ForegroundColor Red
    exit 1
}
if (-not (Test-Path $builderPy)) {
    Write-Host "  错误: 找不到 build_dashboard.py" -ForegroundColor Red
    Write-Host "  $builderPy" -ForegroundColor Red
    exit 1
}
Write-Host "  OK - 数据源和构建脚本就绪" -ForegroundColor Green

Write-Host "[2/4] 从 Excel 导出数据 (COM)..." -ForegroundColor Yellow

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$sheetsAnchor = @('主播名单','5月ACU','5月贡献看播','5月开播时长','5月日PCU','4月ACU','4月贡献看播','4月开播时长','4月日PCU')
$sheetsPlatform = @('抖音大盘情况','游戏活跃')

$allData = @{}

function Export-Sheets($wb, $sheetNames, $colFilter) {
    foreach ($sheetName in $sheetNames) {
        Write-Host "  读取: $sheetName" -ForegroundColor Gray
        try {
            $ws = $wb.Worksheets.Item($sheetName)
            $usedRange = $ws.UsedRange
            $rows = $usedRange.Rows.Count
            $cols = $usedRange.Columns.Count
            $data = @()
            # Determine which columns to export
            if ($colFilter -and $colFilter.ContainsKey($sheetName)) {
                $exportCols = $colFilter[$sheetName]
            } else {
                $exportCols = @(1..$cols)
            }
            for ($r = 1; $r -le $rows; $r++) {
                $rowData = @()
                foreach ($c in $exportCols) {
                    if ($c -le $cols) {
                        $rowData += $ws.Cells.Item($r, $c).Text
                    } else {
                        $rowData += ''
                    }
                }
                $data += ($rowData -join "`t")
            }
            # Store with mapped name if provided
            $storeName = $sheetName
            $allData[$storeName] = @{ rows = $rows; cols = $exportCols.Count; data = $data }
        }
        catch {
            Write-Host "  警告: 工作表 '$sheetName' 读取失败: $_" -ForegroundColor DarkYellow
        }
    }
}

# Export from anchor Excel
$wb1 = $excel.Workbooks.Open($anchorExcel)
Export-Sheets $wb1 $sheetsAnchor
$wb1.Close($false)

# Export from platform Excel (抖音大盘情况 only needs cols 1(date) and 7(大盘主播贡献看播人数))
$colFilter = @{'抖音大盘情况' = @(1, 7)}
$wb2 = $excel.Workbooks.Open($platformExcel)
Export-Sheets $wb2 $sheetsPlatform $colFilter
$wb2.Close($false)

$excel.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
Remove-Variable excel -ErrorAction SilentlyContinue

$sheetCount = $allData.Keys.Count
Write-Host "  已导出 $sheetCount 个工作表" -ForegroundColor Green

Write-Host "[3/4] 写入 JSON..." -ForegroundColor Yellow
$jsonStr = $allData | ConvertTo-Json -Depth 3 -Compress
$utf8Bom = New-Object System.Text.UTF8Encoding $true
[System.IO.File]::WriteAllText($jsonOut, $jsonStr, $utf8Bom)
Write-Host "  已保存: $jsonOut" -ForegroundColor Green
Write-Host "  大小: $('{0:N0}' -f (Get-Item $jsonOut).Length) 字节" -ForegroundColor Gray

Write-Host "[4/4] 生成 HTML 看板..." -ForegroundColor Yellow
$result = & python $builderPy 2>&1
if ($LASTEXITCODE -ne 0) {
    Write-Host "  错误: Python 脚本执行失败" -ForegroundColor Red
    Write-Host $result
    exit 1
}
Write-Host $result
Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  完成! 看板文件:" -ForegroundColor Green
Write-Host "  $ScriptDir\暗区突围直播数据看板.html" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Cyan

$htmlPath = Join-Path $ScriptDir "暗区突围直播数据看板.html"
if (Test-Path $htmlPath) {
    Invoke-Item $htmlPath
}
