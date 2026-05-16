$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$root = Split-Path -Parent (Split-Path -Parent $scriptDir)
$src = Join-Path $root "材料\06_广立微_财务与盈利预测更新_20260507\02_对应底稿\广立微_对应底稿_经营跟踪_20251028.xlsx"
$outDir = Join-Path $root "底稿修改\广立微_财务与盈利预测更新_20260507"
$out = Join-Path $outDir "广立微_财务与盈利预测_2026Q1更新底稿.xlsx"

New-Item -ItemType Directory -Force -Path $outDir | Out-Null
if (Test-Path -LiteralPath $out) {
    Set-ItemProperty -LiteralPath $out -Name IsReadOnly -Value $false
}
Copy-Item -LiteralPath $src -Destination $out -Force
Set-ItemProperty -LiteralPath $out -Name IsReadOnly -Value $false

function Sheet {
    param($Workbook, [string]$Name)
    return $Workbook.Worksheets.Item($Name)
}

function PutValue {
    param($Worksheet, [string]$Address, $Value)
    if ($Value -is [int] -or $Value -is [long] -or $Value -is [double] -or $Value -is [decimal]) {
        $Worksheet.Range($Address).Formula = [System.Convert]::ToString($Value, [System.Globalization.CultureInfo]::InvariantCulture)
    } else {
        $Worksheet.Range($Address).Value2 = $Value
    }
}

function PutFormula {
    param($Worksheet, [string]$Address, [string]$Formula)
    $Worksheet.Range($Address).Formula = $Formula
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $wb = $excel.Workbooks.Open($out, 0, $false)

    $ws = Sheet $wb "营收&成本"
    PutValue $ws "I1" "2025"
    PutValue $ws "I2" 27810.22
    PutFormula $ws "I3" "=I2/H2-1"
    PutValue $ws "I4" 45331.92
    PutFormula $ws "I5" "=I4/H4-1"
    PutValue $ws "I6" 355.59
    PutFormula $ws "I7" "=I8/H8-1"
    PutValue $ws "I8" 73497.73
    PutValue $ws "H15" "2025"
    PutValue $ws "H16" 0.3784
    PutValue $ws "H17" 0.6168
    PutValue $ws "H18" 0.0048
    PutValue $ws "H30" "2025"
    PutValue $ws "H31" 0.577756755
    PutValue $ws "H32" 0.699504173
    PutValue $ws "H33" 0.504180630
    PutValue $ws "F45" "2025"
    PutValue $ws "F46" 228.29
    PutFormula $ws "F47" "=F46/E46-1"
    PutValue $ws "F48" 35.73
    PutFormula $ws "F49" "=F48/E48-1"
    PutValue $ws "F50" 46.33
    PutFormula $ws "F51" "=F50/E50-1"

    $ws = Sheet $wb "费用拆分"
    PutValue $ws "F1" "2025"
    PutFormula $ws "F2" "=F13+F25+F39+F47"
    PutFormula $ws "F3" "=F2/E2-1"
    PutValue $ws "F4" 73497.73
    PutValue $ws "F6" "2025"
    PutValue $ws "F7" 22985.83
    PutValue $ws "F8" 530.92
    PutValue $ws "F9" 3003.01
    PutValue $ws "F10" 1503.17
    PutValue $ws "F11" 1750.29
    PutValue $ws "F12" 504.00
    PutValue $ws "F13" 30277.22
    PutFormula $ws "F14" "=F13/F4"
    PutValue $ws "F16" "2025"
    PutValue $ws "F17" 2344.46
    PutValue $ws "F18" 361.33
    $ws.Range("F19").ClearContents()
    PutValue $ws "F20" 535.97
    PutValue $ws "F21" 212.69
    PutValue $ws "F22" 336.00
    PutValue $ws "F23" 785.69
    PutValue $ws "F24" 701.35
    PutValue $ws "F25" 5277.49
    PutFormula $ws "F26" "=F25/F4"
    PutValue $ws "F28" "2025"
    PutValue $ws "F29" 3335.12
    PutValue $ws "F30" 16.40
    PutValue $ws "F31" 283.72
    PutValue $ws "F32" 151.75
    PutValue $ws "F33" 992.30
    PutValue $ws "F34" 212.03
    PutValue $ws "F35" 704.38
    PutValue $ws "F36" 84.00
    PutValue $ws "F37" 405.52
    PutValue $ws "F38" 199.43
    PutValue $ws "F39" 6384.66
    PutFormula $ws "F40" "=F39/F4"
    PutValue $ws "F42" "2025"
    PutValue $ws "F43" 165.69
    PutValue $ws "F44" 1958.79
    PutValue $ws "F45" 9.29
    PutValue $ws "F46" -110.13
    PutValue $ws "F47" -1893.95
    PutFormula $ws "F48" "=F47/F4"

    $ws = Sheet $wb "公司人员拆分"
    PutValue $ws "G1" "2025"
    PutValue $ws "G2" 39
    PutValue $ws "G3" 42
    PutValue $ws "G4" 672
    PutValue $ws "G5" 10
    PutValue $ws "G6" 63
    $ws.Range("G7").ClearContents()
    PutFormula $ws "G8" "=G9/F9-1"
    PutValue $ws "G9" 826

    foreach ($sheet in @($wb.Worksheets)) {
        if ($sheet.Name -eq "更新说明_2026Q1") {
            $sheet.Delete()
            break
        }
    }
    $note = $wb.Worksheets.Add()
    $note.Name = "更新说明_2026Q1"
    $rows = @(
        @("项目","计算/更新口径","来源出处","缺口/说明"),
        @("主营业务拆分","收入=按产品收入；YoY=本年收入/上年收入-1；占比=分产品收入/营业收入；毛利=收入-成本；毛利率=毛利/收入。PPT第26、29页更新至2025。","同花顺iFinD《广立微_301095SZ_主营构成_按产品分类.xlsx》；广立微2025年年报《四、主营业务分析-分产品》。","2026Q1未披露按产品收入、成本、毛利率，未强行更新至Q1。"),
        @("营业成本构成","材料成本、人工成本、差旅及其他成本按年报营业成本构成表取数；YoY=本年/上年-1。","广立微2025年年报《四、主营业务分析-营业成本构成/主营业务成本构成》。","2026Q1未披露成本性质拆分。"),
        @("人员构成","总人数=生产+销售+技术+财务+行政；总人数YoY=本年总人数/上年总人数-1。","广立微2025年年报《十、公司员工情况-专业构成》。","2026Q1未披露员工专业构成。"),
        @("费用拆分","研发/销售/管理费用明细按年报附注项目取数；费用率=费用合计/营业收入。","广立微2025年年报附注44管理费用、45销售费用、46研发费用；2026Q1报告仅用于总费用复核。","2026Q1未披露费用项目明细。"),
        @("归母净利润与现金流","年度数据取利润表/现金流量表；2026Q1取单季度披露值。净利润YoY=本期/上年同期-1；现金流为经营活动产生的现金流量净额。","同花顺iFinD利润表/现金流量表；广立微2026年第一季度报告。","2026Q1为单季度口径，与年度数据并列展示需提示季节性。"),
        @("盈利预测/估值","2025E替换为2025实际；2026E-2027E预测和目标价沿用原PPT。","原PPT预测口径；2025年报实际值。","缺新版预测模型、可比公司当前市值/一致预期/PS截图，未重算目标价。")
    )
    for ($r=0; $r -lt $rows.Count; $r++) {
        for ($c=0; $c -lt $rows[$r].Count; $c++) {
            $note.Cells.Item($r+1, $c+1).Value2 = $rows[$r][$c]
        }
    }
    $note.Columns.Item(1).ColumnWidth = 18
    $note.Columns.Item(2).ColumnWidth = 54
    $note.Columns.Item(3).ColumnWidth = 54
    $note.Columns.Item(4).ColumnWidth = 42
    $note.Rows.Item(1).Font.Bold = $true
    $note.Range("A:D").WrapText = $true

    $excel.Calculate()
    $wb.Save()
    $wb.Close($true)
}
finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}

Write-Output $out







