# -*- coding: utf-8 -*-
from pathlib import Path

from PIL import Image
import xlsxwriter

ROOT = Path(__file__).resolve().parents[2]
ASSET_DIR = ROOT / "底稿修改" / "广立微_财务与盈利预测更新_20260507" / "独立底稿素材"
SRC_IMG_DIR = ROOT / "材料" / "06_广立微_财务与盈利预测更新_20260507" / "05_金融终端截图"
OUT = ROOT / "底稿修改" / "01_当前底稿" / "广立微_财务与盈利预测独立底稿_20260507.xlsx"


def img(path: str) -> Path:
    return ASSET_DIR / path


def src_img(path: str) -> Path:
    return SRC_IMG_DIR / path


def insert_fit(ws, cell, path, max_w, max_h):
    path = Path(path)
    if not path.exists():
        return
    with Image.open(path) as im:
        w, h = im.size
    scale = min(max_w / w, max_h / h)
    ws.insert_image(cell, str(path), {"x_scale": scale, "y_scale": scale, "object_position": 1})


def setup_sheet(ws, page_no, title, formats):
    ws.hide_gridlines(0)
    ws.set_zoom(80)
    ws.freeze_panes(2, 0)
    for row in range(0, 112):
        ws.set_row(row, 18)
        ws.write_blank(row, 8, None, formats["yellow"])
        ws.write_blank(row, 18, None, formats["yellow"])
    ws.set_column(0, 7, 9)
    ws.set_column(8, 8, 3)
    ws.set_column(9, 17, 9)
    ws.set_column(18, 18, 3)
    ws.set_column(19, 30, 10)
    ws.set_column(31, 44, 10)
    ws.merge_range("A1:H1", f"P{page_no} 更新后截图", formats["section"])
    ws.merge_range("J1:R1", f"P{page_no} 修正后图表", formats["section"])
    ws.merge_range("T1:AE1", f"P{page_no} 数据与来源", formats["section"])
    ws.merge_range("AF1:AS1", f"P{page_no} 来源截图", formats["section"])
    ws.write("T2", title, formats["note_title"])
    insert_fit(ws, "A3", img(f"slide_{page_no}.png"), 520, 292)


def write_table(ws, start_row, start_col, headers, rows, formats, section_title=None):
    r = start_row
    if section_title:
        ws.merge_range(r, start_col, r, start_col + len(headers) - 1, section_title, formats["subsection"])
        r += 1
    for c, h in enumerate(headers):
        ws.write(r, start_col + c, h, formats["table_header"])
    for row in rows:
        r += 1
        for c, val in enumerate(row):
            fmt = formats["num"] if isinstance(val, (int, float)) else formats["cell"]
            if isinstance(val, str) and val.endswith("%"):
                fmt = formats["cell_center"]
            ws.write(r, start_col + c, val, fmt)
    return r + 2


def write_source(ws, start_row, text, formats):
    ws.merge_range(start_row, 19, start_row + 5, 30, text, formats["source"])


def main():
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb = xlsxwriter.Workbook(str(OUT))
    wb.set_properties({
        "title": "广立微财务与盈利预测独立底稿",
        "subject": "仅包含当前已修改PPT第26-30页",
        "author": "Codex",
    })

    formats = {
        "section": wb.add_format({"bold": True, "align": "center", "valign": "vcenter", "font_size": 12, "bg_color": "#F2F2F2", "border": 1}),
        "yellow": wb.add_format({"bg_color": "#FFF200"}),
        "table_header": wb.add_format({"bold": True, "align": "center", "valign": "vcenter", "font_color": "white", "bg_color": "#5B9BD5", "border": 1}),
        "subsection": wb.add_format({"bold": True, "align": "left", "valign": "vcenter", "bg_color": "#DDEBF7", "border": 1}),
        "cell": wb.add_format({"align": "center", "valign": "vcenter", "border": 1}),
        "cell_center": wb.add_format({"align": "center", "valign": "vcenter", "border": 1}),
        "num": wb.add_format({"align": "center", "valign": "vcenter", "border": 1, "num_format": "0.00"}),
        "source": wb.add_format({"align": "left", "valign": "top", "border": 1, "text_wrap": True}),
        "note_title": wb.add_format({"bold": True, "font_size": 11, "font_color": "#1F4E79"}),
        "caption": wb.add_format({"bold": True, "align": "left", "valign": "vcenter"}),
        "big_title": wb.add_format({"bold": True, "font_size": 14, "font_color": "#1F4E79"}),
    }

    # P26
    ws = wb.add_worksheet("P26_业务拆分")
    setup_sheet(ws, 26, "测试机驱动营收高增，毛利率受营收结构影响走低", formats)
    insert_fit(ws, "J3", img("P26_主营业务拆分.png"), 270, 150)
    insert_fit(ws, "N3", img("P26_主营业务占比.png"), 270, 150)
    insert_fit(ws, "J22", img("P26_毛利率拆分.png"), 270, 150)
    insert_fit(ws, "N22", img("P26_营业成本拆分.png"), 270, 150)
    r = 3
    r = write_table(ws, r, 19, ["单位：百万元", "2021", "2022", "2023", "2024", "2025"], [
        ["软件开发及授权", 97.38, 111.83, 93.23, 158.80, 278.10],
        ["测试设备及配件", 100.59, 243.71, 384.03, 386.45, 453.32],
        ["测试服务及其他", 0.15, 0.06, 0.35, 1.62, 3.56],
        ["营业收入", 198.13, 355.60, 477.62, 546.87, 734.98],
    ], formats, "主营业务收入拆分")
    r = write_table(ws, r, 19, ["单位：%", "2021", "2022", "2023", "2024", "2025"], [
        ["综合毛利率", "76.5%", "67.8%", "60.3%", "61.9%", "57.8%"],
        ["软件开发及授权", "98.9%", "98.3%", "94.9%", "86.0%", "70.0%"],
        ["测试设备及配件", "54.8%", "53.8%", "51.9%", "52.1%", "50.4%"],
    ], formats, "毛利率拆分")
    r = write_table(ws, r, 19, ["单位：百万元", "2021", "2022", "2023", "2024", "2025"], [
        ["材料成本", 40.69, 106.66, 173.10, 177.11, 228.29],
        ["人工成本", 3.55, 4.76, 9.19, 24.43, 35.73],
        ["差旅及其他成本", 2.38, 3.17, 8.13, 6.84, 46.33],
    ], formats, "营业成本构成")
    write_source(ws, r, "来源：\n1）同花顺iFinD《广立微_301095SZ_主营构成_按产品分类.xlsx》；\n2）广立微2025年年度报告“四、主营业务分析-分产品/营业成本构成”；\n3）2026Q1未披露分产品及成本性质拆分，未强行更新。", formats)
    ws.write("AF3", "金融终端：主营构成（按产品分类）", formats["caption"])
    insert_fit(ws, "AF4", src_img("广立微_金融终端截图_主营构成_按产品分类_2019-2025年报.png"), 760, 260)

    # P27
    ws = wb.add_worksheet("P27_费用人员")
    setup_sheet(ws, 27, "研发投入占比较高，销售/管理费用率保持平稳", formats)
    for cell, name in [("J3", "P27_公司人员组成.png"), ("N3", "P27_研发费用拆分.png"), ("J22", "P27_销售费用拆分.png"), ("N22", "P27_管理费用拆分.png")]:
        insert_fit(ws, cell, img(name), 270, 150)
    r = 3
    r = write_table(ws, r, 19, ["单位：人", "2020", "2021", "2022", "2023", "2024", "2025"], [
        ["生产人员", "", "", 25, 26, 34, 39],
        ["销售人员", 7, 8, 12, 13, 24, 42],
        ["技术人员", 87, 139, 248, 416, 522, 672],
        ["财务人员", "", "", 6, 8, 9, 10],
        ["行政人员", "", "", 27, 37, 46, 63],
        ["合计", 112, 169, 318, 500, 635, 826],
    ], formats, "公司人员构成")
    r = write_table(ws, r, 19, ["单位：万元", "2021", "2022", "2023", "2024", "2025"], [
        ["研发费用", 6548.72, 12353.91, 20717.85, 27656.48, 30277.22],
        ["研发费用率", "33.1%", "34.7%", "43.4%", "50.6%", "41.2%"],
        ["销售费用", 1937.44, 2964.89, 3876.43, 4584.09, 5277.49],
        ["销售费用率", "9.8%", "8.3%", "8.1%", "8.4%", "7.2%"],
        ["管理费用", 1808.96, 2597.07, 3832.84, 4258.00, 6384.66],
        ["管理费用率", "9.1%", "7.3%", "8.0%", "7.8%", "8.7%"],
    ], formats, "费用总额与费用率")
    write_source(ws, r, "来源：\n1）广立微2025年年度报告“十、公司员工情况-专业构成”；\n2）广立微2025年年度报告附注44管理费用、45销售费用、46研发费用；\n3）2026Q1仅披露费用总额，未披露项目明细，费用拆分更新至2025。", formats)
    ws.write("AF3", "金融终端：利润表（年度/单季度）", formats["caption"])
    insert_fit(ws, "AF4", src_img("广立微_金融终端截图_利润表_年度_2019-2026Q1.png"), 760, 230)
    insert_fit(ws, "AF22", src_img("广立微_金融终端截图_利润表_单季度_2020Q4-2026Q1.png"), 760, 230)

    # P28
    ws = wb.add_worksheet("P28_利润现金流")
    setup_sheet(ws, 28, "归母净利受研发投入压制，增速放缓", formats)
    insert_fit(ws, "J3", img("P28_归母净利润.png"), 420, 220)
    insert_fit(ws, "J27", img("P28_经营性现金流.png"), 420, 220)
    r = 3
    r = write_table(ws, r, 19, ["单位：百万元", "2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026Q1"], [
        ["归母净利润", 19.33, 49.87, 63.75, 122.37, 128.80, 80.27, 88.69, -10.72],
        ["经营现金流净额", 8.34, 24.84, 8.33, 199.02, -212.24, 46.90, -121.78, 100.40],
    ], formats, "利润与经营性现金流")
    write_source(ws, r, "来源：\n1）同花顺iFinD《利润表_普通报表.xlsx》《现金流量表_普通报表.xlsx》；\n2）广立微2025年年度报告；\n3）广立微2026年第一季度报告，营业收入10,535.73万元、归母净利润-1,071.67万元、经营性现金流净额10,040.42万元。\n说明：2026Q1为单季度口径。", formats)
    ws.write("AF3", "金融终端：利润表/现金流量表/单季度摘要", formats["caption"])
    insert_fit(ws, "AF4", src_img("广立微_金融终端截图_现金流量表_年度_2019-2026Q1.png"), 760, 230)
    insert_fit(ws, "AF22", src_img("广立微_金融终端截图_财务摘要_单季度_2020Q4-2026Q1.png"), 760, 230)

    # P29
    ws = wb.add_worksheet("P29_营收拆分")
    setup_sheet(ws, 29, "营收拆分", formats)
    insert_fit(ws, "J3", img("P29_营收拆分表.png"), 560, 330)
    r = 3
    r = write_table(ws, r, 19, ["单位：百万元", "2022A", "2023A", "2024A", "2025", "2026E", "2027E"], [
        ["收入", 356, 478, 547, 735, 958, 1223],
        ["YoY", "79%", "34%", "14%", "34%", "30%", "28%"],
        ["毛利", 241, 288, 338, 425, 598, 788],
        ["毛利率", "68%", "60%", "62%", "58%", "62%", "64%"],
        ["测试机及配件收入", 244, 384, 386, 453, 593, 711],
        ["软件开发及授权收入", 112, 93, 159, 278, 361, 506],
        ["测试服务及其他收入", 0.06, 0.35, 1.62, 3.56, 3.65, 5.47],
    ], formats, "公司营收拆分")
    write_source(ws, r, "来源：\n1）2022-2025实际值来自同花顺iFinD主营构成及广立微2025年年度报告；\n2）2026E-2027E沿用原PPT预测口径；\n3）2025E已替换为2025实际值，未重算后续预测。", formats)
    ws.write("AF3", "金融终端：主营构成（按产品分类）", formats["caption"])
    insert_fit(ws, "AF4", src_img("广立微_金融终端截图_主营构成_按产品分类_2019-2025年报.png"), 760, 260)

    # P30
    ws = wb.add_worksheet("P30_估值分析")
    setup_sheet(ws, 30, "估值分析", formats)
    insert_fit(ws, "J3", img("P30_估值表.png"), 560, 250)
    r = 3
    r = write_table(ws, r, 19, ["业务", "公司", "代码", "市值", "2024收入", "2025E收入", "2026E收入", "2026E PS"], [
        ["软件业务", "华大九天", "301269.SZ", 558, 12, 15, 20, 28],
        ["软件业务", "概伦电子", "688206.SH", 162, 4, 5, 6, 25],
        ["测试机业务", "长川科技", "300604.SZ", 527, 36, 51, 69, 8],
        ["测试机业务", "华峰测控", "688200.SH", 271, 9, 13, 16, 17],
    ], formats, "可比公司估值表")
    write_source(ws, r, "来源：\n1）2025实际营收7.35亿元、归母净利润0.89亿元来自广立微2025年年度报告和iFinD利润表；\n2）2026E-2027E预测、可比公司估值及目标价沿用原PPT；\n3）缺新版预测模型、当前市值及一致预期，未重算目标价。", formats)
    ws.write("AF3", "金融终端：利润表（年度）/ 原PPT估值口径", formats["caption"])
    insert_fit(ws, "AF4", src_img("广立微_金融终端截图_利润表_年度_2019-2026Q1.png"), 760, 230)
    insert_fit(ws, "AF24", img("slide_30.png"), 760, 260)

    # Reference sheet.
    ws = wb.add_worksheet("更新后截图参考")
    ws.set_zoom(80)
    ws.set_column(0, 13, 12)
    ws.write("B1", "广立微当前修改PPT第26-30页截图参考", formats["big_title"])
    positions = [("B3", 26), ("H3", 27), ("B24", 28), ("H24", 29), ("B45", 30)]
    for cell, page_no in positions:
        ws.write(cell, f"P{page_no}", formats["caption"])
        row = int("".join(ch for ch in cell if ch.isdigit()))
        col = "".join(ch for ch in cell if ch.isalpha())
        insert_fit(ws, f"{col}{row+1}", img(f"slide_{page_no}.png"), 460, 260)

    wb.close()
    print(OUT)


if __name__ == "__main__":
    main()
