from copy import deepcopy
from pathlib import Path
import io
import re
import zipfile

from lxml import etree
from openpyxl import load_workbook


SOURCE_NAME = "【广发计算机】概伦电子202601.pptx"
OUTPUT_NAME = "【广发计算机】概伦电子202601_1.3财务分析_2026Q1更新.pptx"


def find_workspace_root():
    here = Path(__file__).resolve().parent
    candidates = [here, Path.cwd(), *here.parents, *Path.cwd().parents]
    seen = set()
    for candidate in candidates:
        if candidate in seen:
            continue
        seen.add(candidate)
        if (candidate / SOURCE_NAME).exists():
            return candidate
    raise FileNotFoundError(f"Cannot find {SOURCE_NAME} near {here} or {Path.cwd()}")


ROOT = find_workspace_root()
SOURCE = ROOT / SOURCE_NAME
OUTPUT = ROOT / OUTPUT_NAME

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def qn(prefix, tag):
    return f"{{{NS[prefix]}}}{tag}"


def set_text_node(node, text):
    node.text = text
    node.set(XML_SPACE, "preserve")


def make_run(text, rpr):
    run = etree.Element(qn("a", "r"))
    if rpr is not None:
        run.append(deepcopy(rpr))
    t = etree.SubElement(run, qn("a", "t"))
    set_text_node(t, text)
    return run


def replace_shape_paragraphs(slide_xml, shape_id, paragraphs):
    """Replace text in one shape while preserving paragraph and run styling.

    paragraphs is a list of lists: [[(text, style_index), ...], ...].
    style_index 0 uses the first existing run style; style_index 1 uses the
    second run style when available.
    """
    shape = slide_xml.xpath(
        f'.//p:sp[p:nvSpPr/p:cNvPr[@id="{shape_id}"]]', namespaces=NS
    )[0]
    tx_body = shape.find(qn("p", "txBody"))
    template_p = tx_body.find(qn("a", "p"))
    runs = template_p.findall(qn("a", "r"))
    run_styles = [deepcopy(r.find(qn("a", "rPr"))) for r in runs]
    if not run_styles:
        run_styles = [None]
    while len(run_styles) < 2:
        run_styles.append(run_styles[0])

    for child in list(tx_body):
        if child.tag == qn("a", "p"):
            tx_body.remove(child)

    for para_segments in paragraphs:
        p = deepcopy(template_p)
        for child in list(p):
            if child.tag in {qn("a", "r"), qn("a", "br"), qn("a", "fld")}:
                p.remove(child)
        end_para = p.find(qn("a", "endParaRPr"))
        insert_at = list(p).index(end_para) if end_para is not None else len(p)
        for text, style_index in para_segments:
            if not text:
                continue
            p.insert(insert_at, make_run(text, run_styles[style_index]))
            insert_at += 1
        tx_body.append(p)


def replace_shape_text(slide_xml, shape_id, text):
    replace_shape_paragraphs(slide_xml, shape_id, [[(text, 0)]])


def update_series_name(ser, name):
    tx = ser.find(qn("c", "tx"))
    if tx is None:
        tx = etree.SubElement(ser, qn("c", "tx"))

    v_nodes = tx.xpath(".//c:v", namespaces=NS)
    if v_nodes:
        v_nodes[0].text = name

    cache = tx.find(f".//{qn('c', 'strCache')}")
    if cache is not None:
        set_cache_points(cache, [name], string=True)


def set_cache_points(cache, values, string=False):
    for pt in list(cache.findall(qn("c", "pt"))):
        cache.remove(pt)

    pt_count = cache.find(qn("c", "ptCount"))
    if pt_count is None:
        pt_count = etree.Element(qn("c", "ptCount"))
        insert_at = 1 if cache.find(qn("c", "formatCode")) is not None else 0
        cache.insert(insert_at, pt_count)

    non_blank = [(idx, val) for idx, val in enumerate(values) if val is not None]
    pt_count.set("val", str(len(values) if string else len(non_blank)))

    for idx, val in non_blank:
        pt = etree.Element(qn("c", "pt"))
        pt.set("idx", str(idx))
        v = etree.SubElement(pt, qn("c", "v"))
        v.text = str(val)
        cache.append(pt)


def update_ref_formula(ref, formula):
    if formula is None or ref is None:
        return
    f = ref.find(qn("c", "f"))
    if f is None:
        f = etree.Element(qn("c", "f"))
        ref.insert(0, f)
    f.text = formula


def update_cat(ser, labels, formula):
    cat = ser.find(qn("c", "cat"))
    if cat is None:
        return
    str_ref = cat.find(qn("c", "strRef"))
    num_ref = cat.find(qn("c", "numRef"))
    ref = str_ref if str_ref is not None else num_ref
    update_ref_formula(ref, formula)

    cache = cat.find(f".//{qn('c', 'strCache')}")
    if cache is None:
        cache = cat.find(f".//{qn('c', 'numCache')}")
    if cache is not None:
        set_cache_points(cache, labels, string=True)


def update_val(ser, values, formula):
    val = ser.find(qn("c", "val"))
    if val is None:
        val = ser.find(qn("c", "yVal"))
    if val is None:
        return
    num_ref = val.find(qn("c", "numRef"))
    update_ref_formula(num_ref, formula)
    cache = val.find(f".//{qn('c', 'numCache')}")
    if cache is not None:
        set_cache_points(cache, values, string=False)


def update_chart(xml_bytes, labels, series_specs):
    chart = etree.fromstring(xml_bytes)
    series = chart.xpath(".//c:ser", namespaces=NS)
    if len(series) < len(series_specs):
        raise ValueError(f"chart has {len(series)} series, need {len(series_specs)}")

    for ser, spec in zip(series, series_specs):
        if spec.get("name"):
            update_series_name(ser, spec["name"])
        update_cat(ser, labels, spec.get("cat_formula"))
        update_val(ser, spec["values"], spec.get("val_formula"))

    return etree.tostring(chart, xml_declaration=True, encoding="UTF-8", standalone=True)


def row_range(sheet, col, start, count):
    end = start + count - 1
    return f"{sheet}!${col}${start}:${col}${end}"


def update_slide_xml(xml_bytes, slide_no):
    slide = etree.fromstring(xml_bytes)
    new_title = "1.3 财务分析：营收稳步增长，盈利能力持续修复"
    replace_shape_text(slide, "3", new_title)

    body = {
        19: [[
            ("营收保持增长，2025 年利润端实现扭亏，2026Q1 短期承压。", 0),
            ("公司积极拓展新用户并继续深耕现有客户，挖掘新需求，提升单客收入。2020-2025 年，公司营收由 1.37 亿元增至 4.84 亿元，CAGR 达 28.71%；2025 年营收 4.84 亿元，同比 +15.51%，归母净利润 0.34 亿元，实现扭亏，扣非归母净利润 -0.60 亿元。2026Q1，公司营收 1.01 亿元，同比 +10.09%；归母净利润 -1229 万元，扣非归母净利润 -1735 万元，短期利润端受研发投入和季度收入节奏影响承压。", 1),
        ]],
        20: [
            [
                ("公司收入规模延续增长，EDA 软件授权业务仍为主要收入来源。", 0),
                ("2026Q1，公司营收 1.01 亿元，同比 +10.09%；主营业务收入 1.01 亿元，同比 +10.24%。EDA 软件授权 / 测试系统 / 技术开发收入为 7232 / 1122 / 1699 万元，同比 +4.3% / +39.1% / +23.5%。", 1),
            ],
            [
                ("境内收入保持增长，境外收入短期承压。", 0),
                ("2026Q1，公司境内 / 境外主营业务收入分别为 8095 万元 / 1958 万元，同比 +16.4% / -9.6%。", 1),
            ],
        ],
        21: [[
            ("毛利率维持高位，2025 年净利率转正，2026Q1 受费用投入影响回落。", 0),
            ("2020-2025 年，公司毛利率基本维持在 80% 以上，体现出较强的产品定价能力与技术壁垒；2025 年公司毛利率约 86.9%，净利率约 7.0%。2026Q1，公司毛利率为 86.21%，仍维持较高水平；净利率为 -12.39%，短期利润率受研发投入和季度收入节奏影响承压。分业务看，2025 年技术开发解决方案 / 半导体器件特性测试系统业务毛利率分别为 57.51% / 71.55%，较 2024 年分别提升 8.13 / 1.43 pcts。", 1),
        ]],
        22: [[
            ("研发投入维持高位，2025 年费用率继续优化，2026Q1 阶段性回升。", 0),
            ("公司前期持续加大研发投入，2020-2023 年研发费用率由 38.9% 提升至 71.1%。2025 年，公司研发 / 销售 / 管理费用率分别约为 63.6% / 18.6% / 12.8%，较 2024 年分别下降约 1.2 / 4.2 / 2.2 pcts。2026Q1，公司研发 / 销售 / 管理费用率分别为 68.5% / 21.5% / 13.4%，受单季度收入节奏和研发投入维持较高水平影响阶段性回升；研发费用为 6894 万元，同比 -0.6%。", 1),
        ]],
    }
    replace_shape_paragraphs(slide, "11", body[slide_no])

    captions = {
        19: {"2": "图：公司营收及增速", "4": "图：公司利润端"},
        20: {"2": "图：公司分业务营收", "4": "图：公司分地区营收"},
        21: {"2": "图：公司毛利率及净利率", "4": "图：公司分业务毛利率"},
        22: {"2": "图：公司研发/销售/管理费用率", "4": "图：公司研发费用及增速"},
    }
    for shape_id, text in captions[slide_no].items():
        replace_shape_text(slide, shape_id, text)

    return etree.tostring(slide, xml_declaration=True, encoding="UTF-8", standalone=True)


def update_embedded_workbook(xlsx_bytes):
    wb = load_workbook(io.BytesIO(xlsx_bytes))
    ws = wb["公司毛利率及净利率"]
    rows = [
        ("2020", 1, 0.554231648, 0.751861158),
        ("2021", 1, 0.377673150, 0.768631063),
        ("2022", 0.998, 0.448127184, 0.692293446),
        ("2023", 1, 0.330316217, 0.662319674),
        ("2024", 1, 0.493817203, 0.701208357),
        ("2025", 1, 0.5751, 0.7155),
    ]
    for offset, row in enumerate(rows, start=16):
        for col, value in enumerate(row, start=1):
            ws.cell(offset, col).value = value
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_chart_updates():
    cats_annual_q1 = ["2020", "2021", "2022", "2023", "2024", "2025", "2026Q1"]

    chart1 = update_chart(
        original["ppt/charts/chart1.xml"],
        cats_annual_q1,
        [
            {
                "name": "营业总收入",
                "values": [137.48, 193.87, 278.55, 328.90, 419.08, 484.00, 100.65],
                "cat_formula": row_range("营收及利润", "A", 4, 7),
                "val_formula": row_range("营收及利润", "B", 4, 7),
            },
            {
                "name": "营业总收入YOY",
                "values": [1.0993, 0.4102, 0.4368, 0.1808, 0.2742, 0.1551, 0.1009],
                "cat_formula": row_range("营收及利润", "A", 4, 7),
                "val_formula": row_range("营收及利润", "C", 4, 7),
            },
        ],
    )

    chart2 = update_chart(
        original["ppt/charts/chart2.xml"],
        cats_annual_q1,
        [
            {
                "name": "归母净利润",
                "values": [29.01, 28.60, 44.89, -56.32, -95.97, 34.00, -12.29],
                "cat_formula": row_range("营收及利润", "Q", 31, 7),
                "val_formula": row_range("营收及利润", "R", 31, 7),
            },
            {
                "name": "扣非归母净利润",
                "values": [21.2359, 23.1862, 32.0755, -66.6556, -89.4867, -60.00, -17.35],
                "cat_formula": row_range("营收及利润", "Q", 31, 7),
                "val_formula": row_range("营收及利润", "S", 31, 7),
            },
        ],
    )

    cats_biz = ["2018", "2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026Q1"]
    chart3 = update_chart(
        original["ppt/charts/chart3.xml"],
        cats_biz,
        [
            {
                "name": "EDA工具授权收入",
                "values": [43.34, 55.46, 94.84, 140.00, 182.54, 202.50, 257.22, 313.94, 72.32],
                "cat_formula": row_range("分业务分地区营收", "A", 72, 9),
                "val_formula": row_range("分业务分地区营收", "B", 72, 9),
            },
            {
                "name": "技术开发解决方案",
                "values": [7.14, 3.36, 17.72, 6.45, 32.90, 42.82, 42.49, 85.39, 16.99],
                "cat_formula": row_range("分业务分地区营收", "A", 72, 9),
                "val_formula": row_range("分业务分地区营收", "C", 72, 9),
            },
            {
                "name": "半导体特性测试仪器",
                "values": [0.69, 5.89, 24.43, 45.71, 61.59, 82.39, 117.42, 77.01, 11.22],
                "cat_formula": row_range("分业务分地区营收", "A", 72, 9),
                "val_formula": row_range("分业务分地区营收", "D", 72, 9),
            },
            {
                "name": "EDA工具授权收入YoY",
                "values": [None, 0.2796492847, 0.7100613054, 0.4761703922, 0.3038571429, 0.1093458968, 0.2702222222, 0.2205, 0.0426],
                "cat_formula": row_range("分业务分地区营收", "A", 72, 9),
                "val_formula": row_range("分业务分地区营收", "E", 72, 9),
            },
            {
                "name": "技术开发解决方案YoY",
                "values": [None, -0.5294117647, 4.2738095238, -0.6360045147, 4.1007751938, 0.3015197568, -0.0077066791, 1.0097, 0.2346],
                "cat_formula": row_range("分业务分地区营收", "A", 72, 9),
                "val_formula": row_range("分业务分地区营收", "F", 72, 9),
            },
            {
                "name": "半导体特性测试仪器YoY",
                "values": [None, 7.5362318841, 3.1477079796, 0.8710601719, 0.3474075695, 0.3377171619, 0.4251729579, -0.3441, 0.3911],
                "cat_formula": row_range("分业务分地区营收", "A", 72, 9),
                "val_formula": row_range("分业务分地区营收", "G", 72, 9),
            },
        ],
    )

    cats_region = ["2020", "2021", "2022", "2023", "2024", "2026Q1"]
    chart4 = update_chart(
        original["ppt/charts/chart4.xml"],
        cats_region,
        [
            {
                "name": "境内营业收入",
                "values": [64.03, 91.52, 154.46, 210.85, 304.19, 80.95],
                "cat_formula": row_range("分业务分地区营收", "A", 20, 6),
                "val_formula": row_range("分业务分地区营收", "B", 20, 6),
            },
            {
                "name": "境外营业收入",
                "values": [72.95, 100.64, 122.58, 116.86, 112.94, 19.58],
                "cat_formula": row_range("分业务分地区营收", "A", 20, 6),
                "val_formula": row_range("分业务分地区营收", "C", 20, 6),
            },
            {
                "name": "境内营业收入YOY",
                "values": [2.4780010864, 0.4293300016, 0.6877185315, 0.3650783374, 0.4426843728, 0.1643],
                "cat_formula": row_range("分业务分地区营收", "A", 20, 6),
                "val_formula": row_range("分业务分地区营收", "D", 20, 6),
            },
            {
                "name": "境外营业收入YoY",
                "values": [0.5755939525, 0.3795750514, 0.2180047695, -0.0466634035, -0.0335444121, -0.0963],
                "cat_formula": row_range("分业务分地区营收", "A", 20, 6),
                "val_formula": row_range("分业务分地区营收", "E", 20, 6),
            },
        ],
    )

    chart5 = update_chart(
        original["ppt/charts/chart5.xml"],
        cats_annual_q1,
        [
            {
                "name": "毛利率",
                "values": [0.8954, 0.9196, 0.8637, 0.8251, 0.8617, 0.8689, 0.8621],
                "cat_formula": row_range("公司毛利率及净利率", "A", 4, 7),
                "val_formula": row_range("公司毛利率及净利率", "D", 4, 7),
            },
            {
                "name": "净利率",
                "values": [0.2028658714, 0.1436013824, 0.1559863579, -0.1786257221, -0.2286436957, 0.0700, -0.1239],
                "cat_formula": row_range("公司毛利率及净利率", "A", 4, 7),
                "val_formula": row_range("公司毛利率及净利率", "E", 4, 7),
            },
        ],
    )

    cats_margin = ["2020", "2021", "2022", "2023", "2024", "2025"]
    chart6 = update_chart(
        original["ppt/charts/chart6.xml"],
        cats_margin,
        [
            {
                "name": "EDA工具授权",
                "values": [1, 1, 0.998, 1, 1, 1],
                "cat_formula": row_range("公司毛利率及净利率", "A", 16, 6),
                "val_formula": row_range("公司毛利率及净利率", "B", 16, 6),
            },
            {
                "name": "技术开发解决方案毛利率",
                "values": [0.554231648, 0.377673150, 0.448127184, 0.330316217, 0.493817203, 0.5751],
                "cat_formula": row_range("公司毛利率及净利率", "A", 16, 6),
                "val_formula": row_range("公司毛利率及净利率", "C", 16, 6),
            },
            {
                "name": "半导体特性测试仪器毛利率",
                "values": [0.751861158, 0.768631063, 0.692293446, 0.662319674, 0.701208357, 0.7155],
                "cat_formula": row_range("公司毛利率及净利率", "A", 16, 6),
                "val_formula": row_range("公司毛利率及净利率", "D", 16, 6),
            },
        ],
    )

    chart7 = update_chart(
        original["ppt/charts/chart7.xml"],
        cats_annual_q1,
        [
            {
                "name": "研发费用率",
                "values": [0.3891, 0.4099, 0.5021, 0.7108, 0.6479, 0.6364, 0.6850],
                "cat_formula": row_range("费用率与人员组成", "A", 5, 7),
                "val_formula": row_range("费用率与人员组成", "B", 5, 7),
            },
            {
                "name": "销售费用率",
                "values": [0.1976, 0.2389, 0.2236, 0.2586, 0.2275, 0.1860, 0.2150],
                "cat_formula": row_range("费用率与人员组成", "A", 5, 7),
                "val_formula": row_range("费用率与人员组成", "C", 5, 7),
            },
            {
                "name": "管理费用率",
                "values": [0.1989, 0.2238, 0.1852, 0.1872, 0.1504, 0.1281, 0.1336],
                "cat_formula": row_range("费用率与人员组成", "A", 5, 7),
                "val_formula": row_range("费用率与人员组成", "D", 5, 7),
            },
        ],
    )

    chart8 = update_chart(
        original["ppt/charts/chart8.xml"],
        cats_annual_q1,
        [
            {
                "name": "研发费用",
                "values": [53.50, 79.46, 139.85, 233.76, 271.51, 308.00, 68.94],
                "cat_formula": row_range("费用率与人员组成", "A", 55, 7),
                "val_formula": row_range("费用率与人员组成", "B", 55, 7),
            },
            {
                "name": "研发费用YoY",
                "values": [None, 0.4852336449, 0.7600050340, 0.6715051841, 0.1614904175, 0.1324, -0.0060],
                "cat_formula": row_range("费用率与人员组成", "A", 55, 7),
                "val_formula": row_range("费用率与人员组成", "C", 55, 7),
            },
        ],
    )

    return {
        "ppt/charts/chart1.xml": chart1,
        "ppt/charts/chart2.xml": chart2,
        "ppt/charts/chart3.xml": chart3,
        "ppt/charts/chart4.xml": chart4,
        "ppt/charts/chart5.xml": chart5,
        "ppt/charts/chart6.xml": chart6,
        "ppt/charts/chart7.xml": chart7,
        "ppt/charts/chart8.xml": chart8,
    }


if __name__ == "__main__":
    if not SOURCE.exists():
        raise FileNotFoundError(SOURCE)

    with zipfile.ZipFile(SOURCE, "r") as zin:
        original = {info.filename: zin.read(info.filename) for info in zin.infolist()}
        infos = zin.infolist()

    modified = build_chart_updates()
    for slide_no in range(19, 23):
        name = f"ppt/slides/slide{slide_no}.xml"
        modified[name] = update_slide_xml(original[name], slide_no)

    embedded = "ppt/embeddings/Microsoft_Excel____.xlsx"
    modified[embedded] = update_embedded_workbook(original[embedded])

    with zipfile.ZipFile(OUTPUT, "w") as zout:
        for info in infos:
            data = modified.get(info.filename, original[info.filename])
            zout.writestr(info, data)

    print(OUTPUT)
