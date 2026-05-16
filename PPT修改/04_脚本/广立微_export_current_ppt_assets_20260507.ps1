$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$root = Split-Path -Parent (Split-Path -Parent $scriptDir)
$ppt = Join-Path $root "PPT修改\03_当前PPT成品\广立微_财务与盈利预测更新_20260507\广立微_财务与盈利预测_2026Q1更新.pptx"
$out = Join-Path $root "底稿修改\广立微_财务与盈利预测更新_20260507\独立底稿素材"

New-Item -ItemType Directory -Force -Path $out | Out-Null

$app = New-Object -ComObject PowerPoint.Application
$app.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue
$pres = $app.Presentations.Open($ppt, [Microsoft.Office.Core.MsoTriState]::msoFalse, [Microsoft.Office.Core.MsoTriState]::msoFalse, [Microsoft.Office.Core.MsoTriState]::msoFalse)

try {
    foreach ($s in 26..30) {
        $pres.Slides.Item($s).Export((Join-Path $out ("slide_{0}.png" -f $s)), "PNG", 1920, 1080)
    }

    $items = @(
        @{ Slide = 26; Shape = "Chart 3";  File = "P26_主营业务拆分.png" },
        @{ Slide = 26; Shape = "Chart 7";  File = "P26_主营业务占比.png" },
        @{ Slide = 26; Shape = "Chart 12"; File = "P26_毛利率拆分.png" },
        @{ Slide = 26; Shape = "Chart 13"; File = "P26_营业成本拆分.png" },
        @{ Slide = 27; Shape = "Chart 7";  File = "P27_公司人员组成.png" },
        @{ Slide = 27; Shape = "Chart 9";  File = "P27_研发费用拆分.png" },
        @{ Slide = 27; Shape = "Chart 10"; File = "P27_销售费用拆分.png" },
        @{ Slide = 27; Shape = "Chart 11"; File = "P27_管理费用拆分.png" },
        @{ Slide = 28; Shape = "Chart 2";  File = "P28_归母净利润.png" },
        @{ Slide = 28; Shape = "Chart 7";  File = "P28_经营性现金流.png" },
        @{ Slide = 29; Shape = "Table 4";  File = "P29_营收拆分表.png" },
        @{ Slide = 30; Shape = "Table 3";  File = "P30_估值表.png" }
    )

    foreach ($item in $items) {
        $shape = $pres.Slides.Item($item.Slide).Shapes.Item($item.Shape)
        $shape.Export((Join-Path $out $item.File), 2)
    }
}
finally {
    $pres.Close()
    $app.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
}

Write-Output $out

