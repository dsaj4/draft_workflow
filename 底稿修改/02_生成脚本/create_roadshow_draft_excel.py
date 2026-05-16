from pathlib import Path

from PIL import Image
import xlsxwriter


PROJECT_ROOT = Path(__file__).resolve().parents[2]
OUTPUT = PROJECT_ROOT / "底稿修改/01_当前底稿/概伦电子路演底稿.xlsx"
SOURCE_IMAGE_DIR = PROJECT_ROOT / "底稿修改/03_来源截图整理/来源截图整理"
UPDATED_SLIDE_DIR = PROJECT_ROOT / "PPT修改/01_增量更新方案_优先/01_1.3财务分析_2026Q1增量更新方案/截图对照/render_updated"
P47_UPDATED_SLIDE = PROJECT_ROOT / "PPT修改/01_增量更新方案_优先/02_P47客户拓展_2025年报增量更新方案/截图/slide47_updated.png"


def main():
    workbook = xlsxwriter.Workbook(str(OUTPUT))
    workbook.set_properties(
        {
            "title": "概伦电子路演底稿 1.3 财务分析 2026Q1",
            "subject": "1.3 财务分析更新底稿",
            "author": "Codex",
        }
    )

    formats = make_formats(workbook)
    data = build_data()

    make_index_sheet(workbook, formats)
    make_p19_sheet(workbook, formats, data)
    make_p20_sheet(workbook, formats, data)
    make_p21_sheet(workbook, formats, data)
    make_p22_sheet(workbook, formats, data)
    make_p47_sheet(workbook, formats, data)
    make_screenshot_sheet(workbook, formats)

    workbook.close()
    print(OUTPUT.resolve())


def make_formats(workbook):
    return {
        "title": workbook.add_format(
            {
                "bold": True,
                "font_size": 14,
                "font_name": "Arial",
                "align": "center",
                "valign": "vcenter",
                "bg_color": "#D9EAF7",
                "border": 1,
            }
        ),
        "header": workbook.add_format(
            {
                "bold": True,
                "font_name": "Arial",
                "align": "center",
                "valign": "vcenter",
                "bg_color": "#EDEDED",
                "border": 1,
            }
        ),
        "subheader": workbook.add_format(
            {
                "bold": True,
                "font_name": "Arial",
                "align": "left",
                "valign": "vcenter",
                "bg_color": "#F2F2F2",
                "border": 1,
            }
        ),
        "text": workbook.add_format(
            {
                "font_name": "Arial",
                "font_size": 10,
                "valign": "top",
                "text_wrap": True,
                "border": 1,
            }
        ),
        "note": workbook.add_format(
            {
                "font_name": "Arial",
                "font_size": 10,
                "valign": "top",
                "text_wrap": True,
                "bg_color": "#FFF2CC",
                "border": 1,
            }
        ),
        "placeholder": workbook.add_format(
            {
                "font_name": "Arial",
                "font_size": 11,
                "valign": "vcenter",
                "align": "center",
                "text_wrap": True,
                "bg_color": "#F7F7F7",
                "border": 2,
            }
        ),
        "yellow": workbook.add_format({"bg_color": "#FFFF00"}),
        "num": workbook.add_format({"font_name": "Arial", "num_format": "0.00", "border": 1}),
        "pct": workbook.add_format({"font_name": "Arial", "num_format": "0.0%", "border": 1}),
        "source": workbook.add_format(
            {
                "font_name": "Arial",
                "font_size": 9,
                "valign": "top",
                "text_wrap": True,
                "bg_color": "#E2F0D9",
                "border": 1,
            }
        ),
        "blank": workbook.add_format({"border": 1}),
        "index_title": workbook.add_format(
            {"bold": True, "font_size": 16, "font_name": "Arial", "align": "left"}
        ),
    }


def build_data():
    return {
        "p19_revenue": [
            ["期间", "营业总收入(百万元)", "营业总收入YoY"],
            ["2020", 137.48, 1.0993],
            ["2021", 193.87, 0.4102],
            ["2022", 278.55, 0.4368],
            ["2023", 328.90, 0.1808],
            ["2024", 419.08, 0.2742],
            ["2025", 484.00, 0.1551],
            ["2026Q1", 100.65, 0.1009],
        ],
        "p19_profit": [
            ["期间", "归母净利润(百万元)", "扣非归母净利润(百万元)"],
            ["2020", 29.01, 21.2359],
            ["2021", 28.60, 23.1862],
            ["2022", 44.89, 32.0755],
            ["2023", -56.32, -66.6556],
            ["2024", -95.97, -89.4867],
            ["2025", 34.00, -60.00],
            ["2026Q1", -12.29, -17.35],
        ],
        "p20_biz": [
            ["期间", "EDA工具授权收入(百万元)", "技术开发解决方案(百万元)", "半导体特性测试仪器(百万元)", "EDA YoY", "技术开发YoY", "测试仪器YoY"],
            ["2018", 43.34, 7.14, 0.69, None, None, None],
            ["2019", 55.46, 3.36, 5.89, 0.2796492847, -0.5294117647, 7.5362318841],
            ["2020", 94.84, 17.72, 24.43, 0.7100613054, 4.2738095238, 3.1477079796],
            ["2021", 140.00, 6.45, 45.71, 0.4761703922, -0.6360045147, 0.8710601719],
            ["2022", 182.54, 32.90, 61.59, 0.3038571429, 4.1007751938, 0.3474075695],
            ["2023", 202.50, 42.82, 82.39, 0.1093458968, 0.3015197568, 0.3377171619],
            ["2024", 257.22, 42.49, 117.42, 0.2702222222, -0.0077066791, 0.4251729579],
            ["2025", 313.94, 85.39, 77.01, 0.2205, 1.0097, -0.3441],
            ["2026Q1", 72.32, 16.99, 11.22, 0.0426, 0.2346, 0.3911],
        ],
        "p20_region": [
            ["期间", "境内营业收入(百万元)", "境外营业收入(百万元)", "境内YoY", "境外YoY"],
            ["2020", 64.03, 72.95, 2.4780010864, 0.5755939525],
            ["2021", 91.52, 100.64, 0.4293300016, 0.3795750514],
            ["2022", 154.46, 122.58, 0.6877185315, 0.2180047695],
            ["2023", 210.85, 116.86, 0.3650783374, -0.0466634035],
            ["2024", 304.19, 112.94, 0.4426843728, -0.0335444121],
            ["2026Q1", 80.95, 19.58, 0.1643, -0.0963],
        ],
        "p21_margin": [
            ["期间", "毛利率", "净利率"],
            ["2020", 0.8954, 0.2028658714],
            ["2021", 0.9196, 0.1436013824],
            ["2022", 0.8637, 0.1559863579],
            ["2023", 0.8251, -0.1786257221],
            ["2024", 0.8617, -0.2286436957],
            ["2025", 0.8689, 0.0700],
            ["2026Q1", 0.8621, -0.1239],
        ],
        "p21_seg_margin": [
            ["期间", "EDA工具授权", "技术开发解决方案毛利率", "半导体特性测试仪器毛利率"],
            ["2020", 1.0000, 0.554231648, 0.751861158],
            ["2021", 1.0000, 0.377673150, 0.768631063],
            ["2022", 0.9980, 0.448127184, 0.692293446],
            ["2023", 1.0000, 0.330316217, 0.662319674],
            ["2024", 1.0000, 0.493817203, 0.701208357],
            ["2025", 1.0000, 0.5751, 0.7155],
        ],
        "p22_rate": [
            ["期间", "研发费用率", "销售费用率", "管理费用率"],
            ["2020", 0.3891, 0.1976, 0.1989],
            ["2021", 0.4099, 0.2389, 0.2238],
            ["2022", 0.5021, 0.2236, 0.1852],
            ["2023", 0.7108, 0.2586, 0.1872],
            ["2024", 0.6479, 0.2275, 0.1504],
            ["2025", 0.6364, 0.1860, 0.1281],
            ["2026Q1", 0.6850, 0.2150, 0.1336],
        ],
        "p22_rd": [
            ["期间", "研发费用(百万元)", "研发费用YoY"],
            ["2020", 53.50, None],
            ["2021", 79.46, 0.4852336449],
            ["2022", 139.85, 0.7600050340],
            ["2023", 233.76, 0.6715051841],
            ["2024", 271.51, 0.1614904175],
            ["2025", 308.00, 0.1324],
            ["2026Q1", 68.94, -0.0060],
        ],
        "p47_customers": [
            ["期间", "客户数量(户)", "客户数量YoY"],
            ["2020", 94, None],
            ["2021", 112, 0.2444],
            ["2022", 126, 0.1250],
            ["2023", 149, 0.1825],
            ["2024", 157, 0.0536912752],
            ["2025", 165, 0.0509554140],
        ],
        "p47_avg_revenue": [
            ["期间", "单一客户平均收入(万元)", "单一客户收入YoY"],
            ["2020", 152.204382152045, None],
            ["2021", 171.58, 0.1273],
            ["2022", 219.87, 0.2815],
            ["2023", 219.94, 0.0003183699],
            ["2024", 265.69, 0.2080112758],
            ["2025", 288.69, 0.0866],
        ],
    }


def setup_sheet(ws, fmts, slide_label, source_text):
    ws.hide_gridlines(0)
    ws.set_zoom(90)
    ws.freeze_panes(2, 0)
    ws.set_column("A:H", 11)
    ws.set_column("I:I", 4)
    ws.set_column("J:Q", 12)
    ws.set_column("R:R", 4)
    ws.set_column("S:AD", 12)
    ws.set_column("AE:AE", 4)
    ws.set_column("AF:AS", 13)
    for row in range(110):
        ws.write_blank(row, 8, None, fmts["yellow"])
        ws.write_blank(row, 17, None, fmts["yellow"])
        ws.write_blank(row, 30, None, fmts["yellow"])
    ws.merge_range("A1:H1", f"{slide_label} 更新后截图", fmts["header"])
    ws.merge_range("J1:Q1", f"{slide_label} 修正后图表", fmts["header"])
    ws.merge_range("S1:AD1", f"{slide_label} 数据与来源", fmts["header"])
    ws.merge_range("AF1:AS1", f"{slide_label} 来源截图", fmts["header"])
    ws.write("A42", "黄色分割线说明：左侧为更新后截图，中间为修正后可编辑图表，右侧为数据表、出处和来源截图。", fmts["note"])


def source_image(*parts):
    return SOURCE_IMAGE_DIR.joinpath(*parts)


def insert_image_only(ws, cell, image_path, fmts, max_width=620, max_height=350):
    image_path = Path(image_path)
    if not image_path.exists():
        ws.write(cell, f"未找到截图：{image_path}", fmts["note"])
        return
    with Image.open(image_path) as img:
        width, height = img.size
    scale = min(max_width / width, max_height / height, 1.0)
    ws.insert_image(
        cell,
        str(image_path),
        {"x_scale": scale, "y_scale": scale, "x_offset": 3, "y_offset": 3},
    )


def insert_updated_slide(ws, slide_filename, fmts):
    insert_image_only(ws, "A3", UPDATED_SLIDE_DIR / slide_filename, fmts)


def insert_fit_image(ws, cell, image_path, label, fmts, max_width=590, max_height=310):
    image_path = Path(image_path)
    ws.write(cell, label, fmts["subheader"])
    col = "".join(ch for ch in cell if ch.isalpha())
    row = int("".join(ch for ch in cell if ch.isdigit())) + 1
    image_cell = f"{col}{row}"
    if not image_path.exists():
        ws.write(image_cell, f"未找到来源截图：{image_path}", fmts["note"])
        return
    with Image.open(image_path) as img:
        width, height = img.size
    scale = min(max_width / width, max_height / height, 1.0)
    ws.insert_image(
        image_cell,
        str(image_path),
        {"x_scale": scale, "y_scale": scale, "x_offset": 2, "y_offset": 2},
    )


def write_table(ws, fmts, start_row, start_col, data, percent_cols=None, title=None):
    if title:
        ws.merge_range(start_row, start_col, start_row, start_col + len(data[0]) - 1, title, fmts["subheader"])
        start_row += 1
    percent_cols = set(percent_cols or [])
    for r, row in enumerate(data):
        for c, value in enumerate(row):
            if r == 0:
                fmt = fmts["header"]
            elif c in percent_cols:
                fmt = fmts["pct"]
            elif isinstance(value, (int, float)):
                fmt = fmts["num"]
            else:
                fmt = fmts["text"]
            if value is None:
                ws.write_blank(start_row + r, start_col + c, None, fmts["blank"])
            else:
                ws.write(start_row + r, start_col + c, value, fmt)
    return start_row, start_row + len(data) - 1


def add_combo_chart(workbook, ws, sheet_name, table_top, table_bottom, table_left, chart_cell, title, bar_series, line_series, y_axis_name="百万元", y2_axis_name="同比"):
    chart_col = workbook.add_chart({"type": "column"})
    colors = ["#4472C4", "#ED7D31", "#A5A5A5", "#70AD47"]
    cats = [sheet_name, table_top + 1, table_left, table_bottom, table_left]
    for idx, col_idx in enumerate(bar_series):
        chart_col.add_series(
            {
                "name": [sheet_name, table_top, table_left + col_idx],
                "categories": cats,
                "values": [sheet_name, table_top + 1, table_left + col_idx, table_bottom, table_left + col_idx],
                "fill": {"color": colors[idx % len(colors)]},
                "border": {"color": colors[idx % len(colors)]},
            }
        )
    if line_series:
        chart_line = workbook.add_chart({"type": "line"})
        line_colors = ["#C00000", "#5B9BD5", "#FFC000", "#70AD47"]
        for idx, col_idx in enumerate(line_series):
            chart_line.add_series(
                {
                    "name": [sheet_name, table_top, table_left + col_idx],
                    "categories": cats,
                    "values": [sheet_name, table_top + 1, table_left + col_idx, table_bottom, table_left + col_idx],
                    "y2_axis": True,
                    "line": {"color": line_colors[idx % len(line_colors)], "width": 2.0},
                    "marker": {
                        "type": "circle",
                        "size": 4,
                        "border": {"color": line_colors[idx % len(line_colors)]},
                        "fill": {"color": line_colors[idx % len(line_colors)]},
                    },
                }
            )
        chart_col.combine(chart_line)
        chart_col.set_y2_axis({"name": y2_axis_name, "num_format": "0%"})
    chart_col.set_title({"name": title})
    chart_col.set_y_axis({"name": y_axis_name, "major_gridlines": {"visible": True}})
    chart_col.set_legend({"position": "bottom"})
    chart_col.set_size({"width": 560, "height": 300})
    chart_col.set_plotarea({"border": {"none": True}})
    ws.insert_chart(chart_cell, chart_col, {"x_offset": 5, "y_offset": 5})


def add_line_chart(workbook, ws, sheet_name, table_top, table_bottom, table_left, chart_cell, title, series_cols, percent=True):
    chart = workbook.add_chart({"type": "line"})
    colors = ["#4472C4", "#C00000", "#FFC000", "#70AD47"]
    cats = [sheet_name, table_top + 1, table_left, table_bottom, table_left]
    for idx, col_idx in enumerate(series_cols):
        chart.add_series(
            {
                "name": [sheet_name, table_top, table_left + col_idx],
                "categories": cats,
                "values": [sheet_name, table_top + 1, table_left + col_idx, table_bottom, table_left + col_idx],
                "line": {"color": colors[idx % len(colors)], "width": 2.25},
                "marker": {
                    "type": "circle",
                    "size": 4,
                    "border": {"color": colors[idx % len(colors)]},
                    "fill": {"color": colors[idx % len(colors)]},
                },
            }
        )
    chart.set_title({"name": title})
    chart.set_y_axis({"num_format": "0%" if percent else "0.00", "major_gridlines": {"visible": True}})
    chart.set_legend({"position": "bottom"})
    chart.set_size({"width": 560, "height": 300})
    chart.set_plotarea({"border": {"none": True}})
    ws.insert_chart(chart_cell, chart, {"x_offset": 5, "y_offset": 5})


def make_index_sheet(workbook, fmts):
    ws = workbook.add_worksheet("目录")
    ws.set_zoom(90)
    ws.set_column("A:A", 26)
    ws.set_column("B:B", 76)
    ws.write("A1", "概伦电子路演底稿", fmts["index_title"])
    ws.write("A3", "工作表", fmts["header"])
    ws.write("B3", "内容", fmts["header"])
    rows = [
        ("P19_营收利润", "第19页：营收及增速、利润端；左侧更新后截图，中间修正后图表，右侧数据来源。"),
        ("P20_业务地区", "第20页：分业务营收、分地区营收；补齐至2026Q1。"),
        ("P21_毛利净利", "第21页：毛利率/净利率补至2026Q1，分业务毛利率补至2025年报。"),
        ("P22_费用研发", "第22页：费用率、研发费用及增速补至2026Q1。"),
        ("P47_客户拓展", "第47页：客户数量及增长率、单客平均收入及增长率；按2025年报更新。"),
        ("更新后截图参考", "交付文件夹中更新后第19-22页及第47页渲染图，仅供核对。"),
    ]
    for r, (name, desc) in enumerate(rows, start=3):
        ws.write(r, 0, name, fmts["text"])
        ws.write(r, 1, desc, fmts["text"])
    ws.write("A10", "说明", fmts["subheader"])
    ws.merge_range(
        "A11:B14",
        "本工作簿按参考截图设置黄色分割列：左侧为更新后PPT截图，中间为修正后可编辑图表，右侧为图表数据、来源出处和来源截图。",
        fmts["note"],
    )


def make_p19_sheet(workbook, fmts, data):
    ws = workbook.add_worksheet("P19_营收利润")
    setup_sheet(ws, fmts, "P19", "原始截图占位：原 PPT 第19页，旧图表为“公司营收及增速/利润端”，原始数据截至2025Q1-Q3。\n\n更新来源：利润表-普通报表.xlsx、财务摘要(单季度).xlsx、2026年第一季度报告.pdf；更新版PPT chart1/chart2。")
    insert_updated_slide(ws, "slide19.png", fmts)
    top, bottom = write_table(ws, fmts, 2, 18, data["p19_revenue"], percent_cols=[2], title="公司营收及增速")
    add_combo_chart(workbook, ws, "P19_营收利润", top, bottom, 18, "J3", "图：公司营收及增速", [1], [2])
    top2, bottom2 = write_table(ws, fmts, 18, 18, data["p19_profit"], title="公司利润端")
    add_combo_chart(workbook, ws, "P19_营收利润", top2, bottom2, 18, "J23", "图：公司利润端", [1, 2], [])
    ws.merge_range(
        "S35:AD42",
        "来源：\n1）概伦电子(688206.SH)-利润表-普通报表.xlsx，利润表 D8:J8、D33:J35。\n2）概伦电子(688206.SH)-财务摘要(单季度)-普通报表.xlsx，财务摘要(单季度) B7:B19。\n3）2026-04-30：概伦电子：2026年第一季度报告.pdf，第1-2页主要会计数据。",
        fmts["source"],
    )
    insert_fit_image(
        ws,
        "AF3",
        source_image("金融终端", "来源截图_财务摘要_单季度_iFinD_2026Q1.png"),
        "金融终端：财务摘要（单季度）",
        fmts,
    )
    insert_fit_image(
        ws,
        "AF25",
        source_image("金融终端", "来源截图_利润表_普通报表_iFinD_2025年报_2026Q1.png"),
        "金融终端：利润表（普通报表）",
        fmts,
    )
    insert_fit_image(
        ws,
        "AF47",
        source_image("季度报告", "来源截图_2026Q1报告_主要会计数据_p1.png"),
        "季报：2026Q1主要会计数据（第1页）",
        fmts,
    )
    insert_fit_image(
        ws,
        "AF69",
        source_image("季度报告", "来源截图_2026Q1报告_主要会计数据_p2.png"),
        "季报：2026Q1主要会计数据（第2页）",
        fmts,
    )


def make_p20_sheet(workbook, fmts, data):
    ws = workbook.add_worksheet("P20_业务地区")
    setup_sheet(ws, fmts, "P20", "原始截图占位：原 PPT 第20页，旧图表为“分业务营收/分地区营收”。\n\n更新来源：主营构成(按产品分类).xlsx；2025年第一季度报告.pdf第6页；2026年第一季度报告.pdf第6页；更新版PPT chart3/chart4。")
    insert_updated_slide(ws, "slide20.png", fmts)
    top, bottom = write_table(ws, fmts, 2, 18, data["p20_biz"], percent_cols=[4, 5, 6], title="公司分业务营收")
    add_combo_chart(workbook, ws, "P20_业务地区", top, bottom, 18, "J3", "图：公司分业务营收", [1, 2, 3], [4, 5, 6])
    top2, bottom2 = write_table(ws, fmts, 18, 18, data["p20_region"], percent_cols=[3, 4], title="公司分地区营收")
    add_combo_chart(workbook, ws, "P20_业务地区", top2, bottom2, 18, "J23", "图：公司分地区营收", [1, 2], [3, 4])
    ws.merge_range(
        "S34:AD45",
        "来源：\n1）概伦电子(688206.SH)-主营构成(按产品分类).xlsx，按产品分类 B6:H12。\n2）2025-04-29：概伦电子：2025年第一季度报告.pdf，第6页经营业绩情况。\n3）2026-04-30：概伦电子：2026年第一季度报告.pdf，第6页经营业绩情况。\n注：分地区年度数据仍沿用原底稿至2024年；2026Q1使用一季报主营业务收入地区拆分。",
        fmts["source"],
    )
    insert_fit_image(
        ws,
        "AF3",
        source_image("金融终端", "来源截图_主营构成_按产品分类_iFinD_2025年报.png"),
        "金融终端：主营构成（按产品分类）",
        fmts,
    )
    insert_fit_image(
        ws,
        "AF25",
        source_image("季度报告", "来源截图_2026Q1报告_经营业绩分产品分地区_p6.png"),
        "季报：2026Q1经营业绩分产品/地区（第6页）",
        fmts,
    )
    insert_fit_image(
        ws,
        "AF47",
        source_image("季度报告", "来源截图_2025Q1报告_经营业绩分产品分地区_p6.png"),
        "季报：2025Q1经营业绩分产品/地区（第6页）",
        fmts,
    )


def make_p21_sheet(workbook, fmts, data):
    ws = workbook.add_worksheet("P21_毛利净利")
    setup_sheet(ws, fmts, "P21", "原始截图占位：原 PPT 第21页，旧图表为“毛利率及净利率/分业务毛利率”。\n\n更新来源：利润表-普通报表.xlsx、财务摘要(单季度).xlsx、主营构成(按产品分类).xlsx；更新版PPT chart5/chart6。")
    insert_updated_slide(ws, "slide21.png", fmts)
    top, bottom = write_table(ws, fmts, 2, 18, data["p21_margin"], percent_cols=[1, 2], title="公司毛利率及净利率")
    add_line_chart(workbook, ws, "P21_毛利净利", top, bottom, 18, "J3", "图：公司毛利率及净利率", [1, 2])
    top2, bottom2 = write_table(ws, fmts, 18, 18, data["p21_seg_margin"], percent_cols=[1, 2, 3], title="公司分业务毛利率")
    add_line_chart(workbook, ws, "P21_毛利净利", top2, bottom2, 18, "J23", "图：公司分业务毛利率", [1, 2, 3])
    ws.merge_range(
        "S31:AD44",
        "来源：\n1）概伦电子(688206.SH)-利润表-普通报表.xlsx，利润表 D8:J11、D31:J31。\n2）概伦电子(688206.SH)-财务摘要(单季度)-普通报表.xlsx，财务摘要(单季度) B32:B33。\n3）概伦电子(688206.SH)-主营构成(按产品分类).xlsx，按产品分类 B28:H33。\n注：主营构成表中2025年EDA工具授权成本/毛利率为“--”，为保持原PPT口径暂按100%展示。",
        fmts["source"],
    )
    insert_fit_image(
        ws,
        "AF3",
        source_image("金融终端", "来源截图_财务摘要_单季度_iFinD_2026Q1.png"),
        "金融终端：财务摘要（单季度）",
        fmts,
    )
    insert_fit_image(
        ws,
        "AF25",
        source_image("金融终端", "来源截图_主营构成_按产品分类_iFinD_2025年报.png"),
        "金融终端：主营构成（毛利率口径）",
        fmts,
    )


def make_p22_sheet(workbook, fmts, data):
    ws = workbook.add_worksheet("P22_费用研发")
    setup_sheet(ws, fmts, "P22", "原始截图占位：原 PPT 第22页，旧图表为“费用率/研发费用及增速”。\n\n更新来源：利润表-普通报表.xlsx、利润表(单季度).xlsx、2026年第一季度报告.pdf第11页合并利润表；更新版PPT chart7/chart8。")
    insert_updated_slide(ws, "slide22.png", fmts)
    top, bottom = write_table(ws, fmts, 2, 18, data["p22_rate"], percent_cols=[1, 2, 3], title="公司研发/销售/管理费用率")
    add_line_chart(workbook, ws, "P22_费用研发", top, bottom, 18, "J3", "图：公司研发/销售/管理费用率", [1, 2, 3])
    top2, bottom2 = write_table(ws, fmts, 18, 18, data["p22_rd"], percent_cols=[2], title="公司研发费用及增速")
    add_combo_chart(workbook, ws, "P22_费用研发", top2, bottom2, 18, "J23", "图：公司研发费用及增速", [1], [2])
    ws.merge_range(
        "S31:AD43",
        "来源：\n1）概伦电子(688206.SH)-利润表-普通报表.xlsx，利润表 D8:J15。\n2）概伦电子(688206.SH)-利润表(单季度)-普通报表.xlsx，利润表(单季度) B7:B14。\n3）2026-04-30：概伦电子：2026年第一季度报告.pdf，第11页合并利润表：2026Q1研发费用68,942,087.44元，2025Q1研发费用69,354,841.80元，YoY=-0.60%。",
        fmts["source"],
    )
    insert_fit_image(
        ws,
        "AF3",
        source_image("金融终端", "来源截图_利润表_单季度_iFinD_2026Q1.png"),
        "金融终端：利润表（单季度）",
        fmts,
    )
    insert_fit_image(
        ws,
        "AF25",
        source_image("季度报告", "来源截图_2026Q1报告_合并利润表研发费用_p11.png"),
        "季报：2026Q1合并利润表研发费用（第11页）",
        fmts,
    )
    insert_fit_image(
        ws,
        "AF47",
        source_image("金融终端", "来源截图_利润表_普通报表_iFinD_2025年报_2026Q1.png"),
        "金融终端：利润表（普通报表）",
        fmts,
    )


def make_p47_sheet(workbook, fmts, data):
    ws = workbook.add_worksheet("P47_客户拓展")
    setup_sheet(
        ws,
        fmts,
        "P47",
        "原始截图占位：原 PPT 第47页，旧图表为“公司客户数量及增长率/公司单客平均收入及增长率”。\n\n更新来源：2025年年度报告第24页、第45页；更新版PPT第47页截图。",
    )
    insert_image_only(ws, "A3", P47_UPDATED_SLIDE, fmts)

    top, bottom = write_table(
        ws,
        fmts,
        2,
        18,
        data["p47_customers"],
        percent_cols=[2],
        title="公司客户数量及增长率",
    )
    add_combo_chart(
        workbook,
        ws,
        "P47_客户拓展",
        top,
        bottom,
        18,
        "J3",
        "图：公司客户数量及增长率",
        [1],
        [2],
        y_axis_name="户",
        y2_axis_name="同比",
    )

    top2, bottom2 = write_table(
        ws,
        fmts,
        18,
        18,
        data["p47_avg_revenue"],
        percent_cols=[2],
        title="公司单客平均收入及增长率",
    )
    add_combo_chart(
        workbook,
        ws,
        "P47_客户拓展",
        top2,
        bottom2,
        18,
        "J23",
        "图：公司单客平均收入及增长率",
        [1],
        [2],
        y_axis_name="万元",
        y2_axis_name="同比",
    )
    ws.merge_range(
        "S35:AD45",
        "来源：\n1）2026-04-15：概伦电子：2025年年度报告.pdf，第24页：报告期内发生交易客户总数达到165户，单客户平均收入贡献达到288.69万元。\n2）2026-04-15：概伦电子：2025年年度报告.pdf，第45页：单个客户平均贡献收入达到288.69万元，同比增长8.66%。\n3）2020-2024年客户数量、单客平均收入及历史YoY沿用原PPT图表缓存数据/公司年报口径；2025年客户数量YoY=165/157-1=5.10%。",
        fmts["source"],
    )
    insert_fit_image(
        ws,
        "AF3",
        source_image("年度报告", "来源截图_2025年报_客户拓展单客价值_p24.png"),
        "年报：客户拓展与单客价值（第24页）",
        fmts,
    )
    insert_fit_image(
        ws,
        "AF25",
        source_image("年度报告", "来源截图_2025年报_收入成本分析单客收入_p45.png"),
        "年报：收入成本分析/单客平均收入（第45页）",
        fmts,
    )


def make_screenshot_sheet(workbook, fmts):
    ws = workbook.add_worksheet("更新后截图参考")
    ws.set_zoom(75)
    ws.set_column("A:A", 4)
    ws.set_column("B:K", 14)
    ws.set_column("M:V", 14)
    ws.write("B1", "更新后第19-22页及第47页截图参考", fmts["header"])
    image_dir = Path("交付_1.3财务分析_2026Q1更新方案_20260506/截图对照/render_updated")
    placements = [
        ("B3", image_dir / "slide19.png", "P19"),
        ("M3", image_dir / "slide20.png", "P20"),
        ("B28", image_dir / "slide21.png", "P21"),
        ("M28", image_dir / "slide22.png", "P22"),
        ("B53", P47_UPDATED_SLIDE, "P47"),
    ]
    for cell, img_path, label in placements:
        ws.write(cell, label, fmts["subheader"])
        col = "".join(ch for ch in cell if ch.isalpha())
        row = int("".join(ch for ch in cell if ch.isdigit())) + 1
        img_cell = f"{col}{row}"
        if img_path.exists():
            ws.insert_image(img_cell, str(img_path), {"x_scale": 0.46, "y_scale": 0.46, "x_offset": 2, "y_offset": 2})
        else:
            ws.write(img_cell, f"未找到截图：{img_path}", fmts["note"])


if __name__ == "__main__":
    main()
