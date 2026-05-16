$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$root = Split-Path -Parent (Split-Path -Parent $scriptDir)
$inputPpt = Join-Path $root "材料\06_广立微_财务与盈利预测更新_20260507\01_待更新PPT\广立微_待更新PPT_广发计算机_2605.pptx"
$outDir = Join-Path $root "PPT修改\03_当前PPT成品\广立微_财务与盈利预测更新_20260507"
$outputPpt = Join-Path $outDir "广立微_财务与盈利预测_2026Q1更新.pptx"

New-Item -ItemType Directory -Force -Path $outDir | Out-Null
Copy-Item -LiteralPath $inputPpt -Destination $outputPpt -Force
Set-ItemProperty -LiteralPath $outputPpt -Name IsReadOnly -Value $false

function Set-Series {
    param(
        [Parameter(Mandatory=$true)] $Chart,
        [Parameter(Mandatory=$true)] [int] $Index,
        [object[]] $Categories,
        [object[]] $Values
    )
    $series = $Chart.SeriesCollection($Index)
    $series.XValues = $Categories
    $series.Values = $Values
}

function Set-TableCell {
    param(
        [Parameter(Mandatory=$true)] $Table,
        [Parameter(Mandatory=$true)] [int] $Row,
        [Parameter(Mandatory=$true)] [int] $Col,
        [Parameter(Mandatory=$true)] [string] $Text
    )
    $Table.Cell($Row, $Col).Shape.TextFrame.TextRange.Text = $Text
}

function Find-ShapeByName {
    param(
        [Parameter(Mandatory=$true)] $Slide,
        [Parameter(Mandatory=$true)] [string] $Name
    )
    foreach ($shape in $Slide.Shapes) {
        if ($shape.Name -eq $Name) { return $shape }
    }
    throw "Shape not found: $Name"
}

$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue
$pres = $ppt.Presentations.Open($outputPpt, [Microsoft.Office.Core.MsoTriState]::msoFalse, [Microsoft.Office.Core.MsoTriState]::msoFalse, [Microsoft.Office.Core.MsoTriState]::msoFalse)

try {
    # Slide 26: product revenue, mix, gross margin, and operating cost breakdown.
    $s26 = $pres.Slides.Item(26)
    $catRevenue = @("2018","2019","2020","2021","2022","2023","2024","2025")
    $catMix = @("2019","2020","2021","2022","2023","2024","2025")
    $catCost = @("2021","2022","2023","2024","2025")

    $chart = (Find-ShapeByName $s26 "Chart 3").Chart
    Set-Series $chart 1 $catRevenue @([double]2298.32,[double]5604.70,[double]9076.96,[double]9738.30,[double]11182.58,[double]9323.04,[double]15879.97,[double]27810.22)
    Set-Series $chart 2 $catRevenue @($null,[double]1.4386073305719,[double]0.619526468856495,[double]0.0728591951490367,[double]0.148309253155068,[double]-0.16628899592044,[double]0.703303857969074,[double]0.7513)
    Set-Series $chart 3 $catRevenue @([double]561.00,[double]768.36,[double]3075.86,[double]10059.48,[double]24371.29,[double]38403.34,[double]38644.57,[double]45331.92)
    Set-Series $chart 4 $catRevenue @($null,[double]0.369625668449198,[double]3.00314956530793,[double]2.27046094425624,[double]1.42271866935468,[double]0.575761480003726,[double]0.00628148489167878,[double]0.1730)
    Set-Series $chart 5 $catRevenue @([double]257.01,[double]241.20,[double]236.02,[double]14.86,[double]6.12,[double]35.20,[double]162.14,[double]355.59)
    Set-Series $chart 6 $catRevenue @($null,[double]1.12248061020495,[double]0.873024560236455,[double]0.59923285795926,[double]0.794812806370075,[double]0.343127302096345,[double]0.144993109524434,[double]0.3440)
    $chart.Axes(2).MaximumScale = 80000
    $chart.Axes(2).MajorUnit = 10000

    $chart = (Find-ShapeByName $s26 "Chart 7").Chart
    Set-Series $chart 1 $catMix @([double]0.8474,[double]0.7327,[double]0.4915,[double]0.3145,[double]0.1952,[double]0.2904,[double]0.3784)
    Set-Series $chart 2 $catMix @([double]0.1162,[double]0.2483,[double]0.5077,[double]0.6854,[double]0.8041,[double]0.7066,[double]0.6168)
    Set-Series $chart 3 $catMix @([double]0.0365,[double]0.0191,[double]0.0008,[double]0.0002,[double]0.0007,[double]0.0030,[double]0.0048)
    $chart.Axes(2).TickLabels.NumberFormat = "0%"

    $chart = (Find-ShapeByName $s26 "Chart 12").Chart
    Set-Series $chart 1 $catMix @([double]0.92021525,[double]0.852503876,[double]0.764707513,[double]0.677747681,[double]0.603006008,[double]0.618955484,[double]0.577756755)
    Set-Series $chart 2 $catMix @([double]0.966502889,[double]0.962054904,[double]0.988727997,[double]0.983210428,[double]0.948678240,[double]0.859581177,[double]0.699504173)
    Set-Series $chart 3 $catMix @([double]0.660400053,[double]0.533969843,[double]0.547770863,[double]0.537566764,[double]0.518883355,[double]0.520680777,[double]0.504180630)
    $chart.Axes(2).TickLabels.NumberFormat = "0%"

    $chart = (Find-ShapeByName $s26 "Chart 13").Chart
    Set-Series $chart 1 $catCost @([double]40.69,[double]106.66,[double]173.10,[double]177.11,[double]228.29)
    Set-Series $chart 2 $catCost @([double]3.55,[double]4.76,[double]9.19,[double]24.43,[double]35.73)
    Set-Series $chart 3 $catCost @([double]2.38,[double]3.17,[double]8.13,[double]6.84,[double]46.33)
    $chart.Axes(2).MaximumScale = 300
    $chart.Axes(2).MajorUnit = 50

    # Slide 27: headcount and expense breakdowns.
    $s27 = $pres.Slides.Item(27)
    $catPeople = @("2020","2021","2022","2023","2024","2025")
    $catExpense = @("2021","2022","2023","2024","2025")

    $chart = (Find-ShapeByName $s27 "Chart 7").Chart
    Set-Series $chart 1 $catPeople @($null,$null,[double]25,[double]26,[double]34,[double]39)
    Set-Series $chart 2 $catPeople @([double]7,[double]8,[double]12,[double]13,[double]24,[double]42)
    Set-Series $chart 3 $catPeople @([double]87,[double]139,[double]248,[double]416,[double]522,[double]672)
    Set-Series $chart 4 $catPeople @($null,$null,[double]6,[double]8,[double]9,[double]10)
    Set-Series $chart 5 $catPeople @($null,$null,[double]27,[double]37,[double]46,[double]63)
    Set-Series $chart 6 $catPeople @([double]18,[double]22,$null,$null,$null,$null)
    Set-Series $chart 7 $catPeople @($null,[double]0.508928571428571,[double]0.881656804733728,[double]0.572327044025157,[double]0.2700,[double]0.3008)
    $chart.Axes(2).MaximumScale = 900
    $chart.Axes(2).MajorUnit = 100

    $chart = (Find-ShapeByName $s27 "Chart 9").Chart
    Set-Series $chart 1 $catExpense @([double]4163.48,[double]8471.14,[double]14996.23,[double]20024.48,[double]22985.83)
    Set-Series $chart 2 $catExpense @([double]183.31,[double]482.78,[double]753.24,[double]641.02,[double]530.92)
    Set-Series $chart 3 $catExpense @([double]555.07,[double]1471.77,[double]1503.14,[double]2524.50,[double]3003.01)
    Set-Series $chart 4 $catExpense @($null,[double]464.48,[double]1161.74,[double]1368.25,[double]1503.17)
    Set-Series $chart 5 $catExpense @([double]718.11,[double]548.47,[double]1118.93,[double]1540.46,[double]1750.29)
    Set-Series $chart 6 $catExpense @([double]928.75,[double]915.29,[double]1184.57,[double]1557.76,[double]504.00)
    Set-Series $chart 7 $catExpense @([double]0.330532427783476,[double]0.347410487857417,[double]0.43377647891883,[double]0.505726074429825,[double]0.4119)
    $chart.Axes(2).MaximumScale = 35000
    $chart.Axes(2).MajorUnit = 5000

    $chart = (Find-ShapeByName $s27 "Chart 10").Chart
    Set-Series $chart 1 $catExpense @([double]689.44,[double]1338.41,[double]1658.05,[double]1719.20,[double]2344.46)
    Set-Series $chart 2 $catExpense @([double]53.28,[double]137.63,[double]209.56,[double]242.14,[double]361.33)
    Set-Series $chart 3 $catExpense @([double]6.46,$null,$null,$null,$null)
    Set-Series $chart 4 $catExpense @([double]150.20,[double]195.61,[double]558.17,[double]654.58,[double]535.97)
    Set-Series $chart 5 $catExpense @([double]228.81,[double]226.61,[double]322.95,[double]157.79,[double]212.69)
    Set-Series $chart 6 $catExpense @([double]574.73,[double]578.75,[double]616.13,[double]633.13,[double]336.00)
    Set-Series $chart 7 $catExpense @([double]36.91,[double]159.09,[double]239.88,[double]359.80,[double]785.69)
    Set-Series $chart 8 $catExpense @([double]197.61,[double]328.80,[double]271.67,[double]817.44,[double]701.35)
    Set-Series $chart 9 $catExpense @([double]0.0977880787214627,[double]0.0833771560051496,[double]0.0811620972338017,[double]0.0838246168902555,[double]0.0718)
    $chart.Axes(2).MaximumScale = 6000
    $chart.Axes(2).MajorUnit = 1000

    $chart = (Find-ShapeByName $s27 "Chart 11").Chart
    Set-Series $chart 1 $catExpense @([double]1175.26,[double]1618.75,[double]2130.54,[double]2463.78,[double]3335.12)
    Set-Series $chart 2 $catExpense @($null,[double]54.34,[double]64.20,[double]60.34,[double]16.40)
    Set-Series $chart 3 $catExpense @([double]203.31,[double]118.16,[double]134.33,[double]200.80,[double]283.72)
    Set-Series $chart 4 $catExpense @([double]30.55,[double]38.04,[double]82.94,[double]76.48,[double]151.75)
    Set-Series $chart 5 $catExpense @([double]37.28,$null,[double]300.13,[double]301.65,[double]992.30)
    Set-Series $chart 6 $catExpense @([double]57.24,[double]129.41,[double]237.14,[double]196.17,[double]212.03)
    Set-Series $chart 7 $catExpense @([double]50.58,[double]87.16,[double]330.48,[double]283.67,[double]704.38)
    Set-Series $chart 8 $catExpense @([double]148.27,[double]147.59,[double]231.22,[double]321.41,[double]84.00)
    Set-Series $chart 9 $catExpense @([double]79.49,[double]152.17,[double]230.98,[double]261.36,[double]405.52)
    Set-Series $chart 10 $catExpense @([double]26.98,[double]61.97,$null,$null,[double]199.43)
    Set-Series $chart 11 $catExpense @([double]0.0913033295916142,[double]0.0730335056431415,[double]0.0802494389842212,[double]0.0778617389097308,[double]0.0869)
    $chart.Axes(2).MaximumScale = 7000
    $chart.Axes(2).MajorUnit = 1000

    # Slide 28: net profit and operating cash flow. Add 2025 and 2026Q1, because total financials are disclosed in Q1 report.
    $s28 = $pres.Slides.Item(28)
    $catProfit = @("2018","2019","2020","2021","2022","2023","2024","2025","2026Q1")
    $chart = (Find-ShapeByName $s28 "Chart 2").Chart
    Set-Series $chart 1 $catProfit @([double]-9.9702,[double]19.3309,[double]49.8745,[double]63.7472,[double]122.3749,[double]128.8032,[double]80.2685,[double]88.6880,[double]-10.7167)
    Set-Series $chart 2 $catProfit @($null,[double]2.93886782612184,[double]1.58004024644481,[double]0.278152161926435,[double]0.919690590331811,[double]0.0525295628433609,[double]-0.376812843159176,[double]0.1049,[double]0.2186)
    $chart.Axes(2).MinimumScale = -20
    $chart.Axes(2).MaximumScale = 140
    $chart.Axes(2).MajorUnit = 20

    $chart = (Find-ShapeByName $s28 "Chart 7").Chart
    Set-Series $chart 1 $catProfit @([double]31.4842,[double]8.3380,[double]24.8375,[double]8.3347,[double]199.0187,[double]-212.2391,[double]46.9014,[double]-121.7814,[double]100.4042)
    Set-Series $chart 2 $catProfit @([double]-9.9702,[double]19.3309,[double]49.8745,[double]63.7472,[double]122.3749,[double]128.8032,[double]80.2685,[double]88.6880,[double]-10.7167)
    $chart.Axes(2).MinimumScale = -250
    $chart.Axes(2).MaximumScale = 250
    $chart.Axes(2).MajorUnit = 50

    $body28 = "公司收入规模持续扩大，研发投入仍压制短期利润弹性。2019-2025年，归母净利润由1,933万元增至8,868.80万元，CAGR约28.9%；2026Q1归母净利润-1,071.67万元，较上年同期亏损收窄21.86%。经营性现金流短期波动，2025年经营性现金流净额-1.22亿元，主要受材料采购、职工薪酬及其他经营支付增加影响；2026Q1经营性现金流净额1.00亿元，同比增加524.03%，主要系销售回款较多。"
    (Find-ShapeByName $s28 "Rectangle 9").TextFrame.TextRange.Text = $body28

    # Slide 29: replace 2025E with 2025 actuals; leave 2026E-2027E forecast values where no newer model was provided.
    $s29 = $pres.Slides.Item(29)
    $table29 = (Find-ShapeByName $s29 "Table 4").Table
    Set-TableCell $table29 1 5 "2025"
    Set-TableCell $table29 3 5 "735"
    Set-TableCell $table29 4 5 "34%"
    Set-TableCell $table29 5 5 "425"
    Set-TableCell $table29 6 5 "58%"
    Set-TableCell $table29 8 5 "453"
    Set-TableCell $table29 9 5 "17%"
    Set-TableCell $table29 10 5 "229"
    Set-TableCell $table29 11 5 "50%"
    Set-TableCell $table29 13 5 "278"
    Set-TableCell $table29 14 5 "75%"
    Set-TableCell $table29 15 5 "195"
    Set-TableCell $table29 16 5 "70%"
    Set-TableCell $table29 18 5 "3.56"
    Set-TableCell $table29 19 5 "119%"
    Set-TableCell $table29 20 5 "1.55"
    Set-TableCell $table29 21 5 "44%"
    Set-TableCell $table29 9 6 "31%"
    Set-TableCell $table29 19 6 "3%"

    $body29 = "营收端：①软件：2025年软件开发及授权收入同比增长75.13%，占收入比重提升至37.84%，周期性相对更低，良率项目跟着先进制程走，中标率高；DFT项目下游需求好（车规、SOC等大规模芯片），格局好；硅光业务既有存量业务的增量，也有新产品的拓展；数据分析软件推进中，格局逐步优化；DFT、DFM的点工具正在研发中。②硬件端，2025年测试设备及配件收入同比增长17.30%，空间跟随国内晶圆厂扩产与先进工艺节点对过程监控需求提升所驱动，公司产品较好，替代趋势明确，在手订单充足。短期看新品拓展（WLR、晶圆级老化测试设备、硅光等），中长期看关键零部件自主生产带来的毛利率提升以及海外市场拓展。毛利端：①软件：DFT以开发项目为主，毛利率相对更低，以及亿瑞芯有部分工作通过外协采购服务开展，导致服务成本增长较大，拉低了整体毛利率。②硬件：受到设备单价年降的影响，近年来毛利率有所下滑；后续展望关键零部件替代，有望回升。"
    (Find-ShapeByName $s29 "Rectangle 16").TextFrame.TextRange.Text = $body29

    # Slide 30: update 2025 actuals in wording; keep later estimates/target price as original-model placeholders.
    $s30 = $pres.Slides.Item(30)
    $body30 = "公司处于高速发展期，研发投入较大，短期内盈利能力波动明显，采用PS估值，可比公司包括华大九天、概伦电子，以及处于CP测试机领域的长川科技和华峰测控。2025年，公司实现营收7.35亿元，同比+34.40%，归母净利润0.89亿元，同比+10.49%。沿用原预测口径，预计2026-2027年实现营收9.58/12.23亿元，归母净利润1.6/2.3亿元；给予公司2026年20x PS，目标价95.64元/股。"
    (Find-ShapeByName $s30 "Rectangle 16").TextFrame.TextRange.Text = $body30

    $pres.SaveAs($outputPpt)
}
finally {
    $pres.Close()
    $ppt.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
}

Write-Output $outputPpt
