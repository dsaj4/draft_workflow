from copy import deepcopy
from pathlib import Path
import shutil
import subprocess
import zipfile

from lxml import etree
from PIL import Image


PROJECT_ROOT = Path(__file__).resolve().parents[2]
INPUT_PPT = PROJECT_ROOT / "PPT修改/03_当前PPT成品/【广发计算机】概伦电子202601_1.3财务分析_2026Q1更新.pptx"
DELIVERY_DIR = PROJECT_ROOT / "PPT修改/01_增量更新方案_优先/02_P47客户拓展_2025年报增量更新方案"
OUTPUT_PPT = DELIVERY_DIR / "【广发计算机】概伦电子202601_1.3财务分析_P47客户拓展_2025年报更新.pptx"
CURRENT_PPT_COPY = PROJECT_ROOT / "PPT修改/03_当前PPT成品/【广发计算机】概伦电子202601_1.3财务分析_P47客户拓展_2025年报更新.pptx"
ANNUAL_REPORT = PROJECT_ROOT / "材料/03_定期报告/2026-04-15：概伦电子：2025年年度报告.pdf"
SOURCE_DIR = PROJECT_ROOT / "底稿修改/03_来源截图整理/来源截图整理/年度报告"
TMP_DIR = PROJECT_ROOT / "PPT修改/_work/p47_customer"

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}


CUSTOMER_CATEGORIES = ["2020", "2021", "2022", "2023", "2024", "2025"]
CUSTOMER_COUNT = [94, 112, 126, 149, 157, 165]
CUSTOMER_COUNT_YOY = [None, 0.2444, 0.125, 0.1825, 0.0536912751677852, 0.0509554140127388]
AVG_REVENUE = [152.204382152045, 171.58, 219.87, 219.94, 265.69, 288.69]
AVG_REVENUE_YOY = [None, 0.1273, 0.2815, 0.000318369945877078, 0.208011275802492, 0.0866]


UPDATED_BODY_RUNS = [
    ("客户持续拓展，付费能力同步提升。", "bold"),
    (
        "公司通过优化服务模式、强化产品价值输出，在客户拓展与单客价值提升上实现双重突破。"
        "2025年，公司发生交易的客户总数达到 165 户，单客户平均收入贡献达到 288.69 万元，"
        "同比增长 8.66%，彰显公司产品与服务的核心竞争力及市场认可度。",
        "normal",
    ),
]


def qn(prefix, tag):
    return f"{{{NS[prefix]}}}{tag}"


def ensure_dirs():
    DELIVERY_DIR.mkdir(parents=True, exist_ok=True)
    SOURCE_DIR.mkdir(parents=True, exist_ok=True)
    TMP_DIR.mkdir(parents=True, exist_ok=True)


def update_slide_text(slide_xml):
    root = etree.fromstring(slide_xml)
    target = None
    for sp in root.xpath(".//p:sp", namespaces=NS):
        text = "".join(sp.xpath(".//a:t/text()", namespaces=NS))
        if "客户持续拓展" in text and "2024" in text:
            target = sp
            break
    if target is None:
        raise RuntimeError("未找到第47页正文文本框。")

    paragraph = target.xpath(".//a:p", namespaces=NS)[0]
    runs = paragraph.xpath("./a:r", namespaces=NS)
    bold_rpr = deepcopy(runs[0].find(qn("a", "rPr"))) if runs else None
    normal_rpr = deepcopy(runs[1].find(qn("a", "rPr"))) if len(runs) > 1 else deepcopy(bold_rpr)

    for child in list(paragraph):
        if child.tag != qn("a", "pPr"):
            paragraph.remove(child)

    for text, style in UPDATED_BODY_RUNS:
        run = etree.SubElement(paragraph, qn("a", "r"))
        template = bold_rpr if style == "bold" else normal_rpr
        if template is not None:
            run.append(deepcopy(template))
        t = etree.SubElement(run, qn("a", "t"))
        t.text = text

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def set_formula(ref_node, formula):
    f_node = ref_node.find("c:f", namespaces=NS)
    if f_node is None:
        f_node = etree.SubElement(ref_node, qn("c", "f"))
    f_node.text = formula


def rebuild_cache(cache_node, values):
    pt_count = cache_node.find("c:ptCount", namespaces=NS)
    if pt_count is None:
        pt_count = etree.Element(qn("c", "ptCount"))
        insert_at = 1 if cache_node.find("c:formatCode", namespaces=NS) is not None else 0
        cache_node.insert(insert_at, pt_count)
    pt_count.set("val", str(len(values)))

    for pt in list(cache_node.findall("c:pt", namespaces=NS)):
        cache_node.remove(pt)

    for idx, value in enumerate(values):
        if value is None:
            continue
        pt = etree.SubElement(cache_node, qn("c", "pt"))
        pt.set("idx", str(idx))
        v = etree.SubElement(pt, qn("c", "v"))
        v.text = str(value)


def update_ser_cache(ser, categories, values, cat_formula, val_formula):
    cat_ref = ser.find("c:cat/c:numRef", namespaces=NS)
    if cat_ref is None:
        raise RuntimeError("图表序列缺少分类轴引用。")
    set_formula(cat_ref, cat_formula)
    cat_cache = cat_ref.find("c:numCache", namespaces=NS)
    rebuild_cache(cat_cache, categories)

    val_ref = ser.find("c:val/c:numRef", namespaces=NS)
    if val_ref is None:
        raise RuntimeError("图表序列缺少数值轴引用。")
    set_formula(val_ref, val_formula)
    val_cache = val_ref.find("c:numCache", namespaces=NS)
    rebuild_cache(val_cache, values)


def update_chart(chart_xml, cat_formula, val_formulas, series_values):
    root = etree.fromstring(chart_xml)
    series = root.xpath(".//c:ser", namespaces=NS)
    if len(series) < 2:
        raise RuntimeError("图表序列数量不足。")
    for ser, values, val_formula in zip(series[:2], series_values, val_formulas):
        update_ser_cache(ser, CUSTOMER_CATEGORIES, values, cat_formula, val_formula)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def update_pptx():
    if not INPUT_PPT.exists():
        raise FileNotFoundError(INPUT_PPT)
    replacements = {}
    with zipfile.ZipFile(INPUT_PPT, "r") as zin:
        replacements["ppt/slides/slide47.xml"] = update_slide_text(zin.read("ppt/slides/slide47.xml"))
        replacements["ppt/charts/chart19.xml"] = update_chart(
            zin.read("ppt/charts/chart19.xml"),
            "Sheet2!$A$12:$A$17",
            ["Sheet2!$B$12:$B$17", "Sheet2!$C$12:$C$17"],
            [CUSTOMER_COUNT, CUSTOMER_COUNT_YOY],
        )
        replacements["ppt/charts/chart20.xml"] = update_chart(
            zin.read("ppt/charts/chart20.xml"),
            "Sheet2!$A$19:$A$24",
            ["Sheet2!$B$19:$B$24", "Sheet2!$C$19:$C$24"],
            [AVG_REVENUE, AVG_REVENUE_YOY],
        )

        tmp_ppt = OUTPUT_PPT.with_suffix(".tmp.pptx")
        with zipfile.ZipFile(tmp_ppt, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = replacements.get(item.filename)
                if data is None:
                    data = zin.read(item.filename)
                zout.writestr(item, data)
    tmp_ppt.replace(OUTPUT_PPT)
    return OUTPUT_PPT


def find_pdftoppm():
    exe = shutil.which("pdftoppm")
    if not exe:
        raise RuntimeError("pdftoppm not found.")
    return exe


def render_page(pdftoppm, page):
    ascii_pdf = TMP_DIR / "annual_2025.pdf"
    shutil.copy2(ANNUAL_REPORT, ascii_pdf)
    prefix = TMP_DIR / f"annual_2025_p{page}"
    for old in TMP_DIR.glob(f"{prefix.name}-*.png"):
        old.unlink()
    subprocess.run(
        [pdftoppm, "-f", str(page), "-l", str(page), "-png", "-r", "180", str(ascii_pdf), str(prefix)],
        cwd=PROJECT_ROOT,
        check=True,
    )
    rendered = sorted(TMP_DIR.glob(f"{prefix.name}-*.png"))
    if not rendered:
        raise RuntimeError(f"未能渲染年报第{page}页。")
    return rendered[0]


def crop_ratio(image_path, output_path, ratios):
    image = Image.open(image_path).convert("RGB")
    w, h = image.size
    left, top, right, bottom = ratios
    crop = image.crop((int(w * left), int(h * top), int(w * right), int(h * bottom)))
    crop.save(output_path, optimize=True)


def prepare_report_screenshots():
    pdftoppm = find_pdftoppm()
    outputs = [
        (
            24,
            SOURCE_DIR / "来源截图_2025年报_客户拓展单客价值_p24.png",
            (0.08, 0.43, 0.92, 0.94),
        ),
        (
            45,
            SOURCE_DIR / "来源截图_2025年报_收入成本分析单客收入_p45.png",
            (0.08, 0.06, 0.92, 0.34),
        ),
    ]
    for page, output, ratios in outputs:
        rendered = render_page(pdftoppm, page)
        crop_ratio(rendered, output, ratios)
    return [path for _, path, _ in outputs]


def main():
    ensure_dirs()
    ppt = update_pptx()
    shutil.copy2(ppt, CURRENT_PPT_COPY)
    screenshots = prepare_report_screenshots()
    print(f"PPT: {ppt}")
    print(f"当前成品副本: {CURRENT_PPT_COPY}")
    print("来源截图:")
    for path in screenshots:
        print(f"- {path}")


if __name__ == "__main__":
    main()
