from pathlib import Path
import shutil
import subprocess

from PIL import Image


PROJECT_ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = PROJECT_ROOT / "06_截图预览/03_来源截图整理/来源截图整理"
TERMINAL_DIR = OUT_DIR / "金融终端"
REPORT_DIR = OUT_DIR / "季度报告"
TMP_DIR = PROJECT_ROOT / "06_截图预览/_work/pdf_source_screenshots"
RAW_TERMINAL_DIR = PROJECT_ROOT / "01_材料/05_原始金融终端截图"


TERMINAL_SCREENSHOTS = {
    "3a195d59-7ee9-41da-89f9-3246a685fbd1.png": "来源截图_财务摘要_单季度_iFinD_2026Q1.png",
    "8940e6d7-2c13-476e-97af-a4951f81bba2.png": "来源截图_利润表_单季度_iFinD_2026Q1.png",
    "b7f39d3f-5f56-43af-a001-3fe8446de2b2.png": "来源截图_利润表_普通报表_iFinD_2025年报_2026Q1.png",
    "8922a030-4a34-4ded-9f27-baed9a703d62.png": "来源截图_主营构成_按产品分类_iFinD_2025年报.png",
}


PDF_SOURCES = {
    "2026q1": PROJECT_ROOT / "01_材料/03_定期报告/2026-04-30：概伦电子：2026年第一季度报告.pdf",
    "2025q1": PROJECT_ROOT / "01_材料/03_定期报告/2025-04-29：概伦电子：2025年第一季度报告.pdf",
}


REPORT_CROPS = [
    (
        "2026q1",
        1,
        "来源截图_2026Q1报告_主要会计数据_p1.png",
        (0.10, 0.50, 0.90, 0.94),
    ),
    (
        "2026q1",
        2,
        "来源截图_2026Q1报告_主要会计数据_p2.png",
        (0.10, 0.05, 0.90, 0.50),
    ),
    (
        "2026q1",
        6,
        "来源截图_2026Q1报告_经营业绩分产品分地区_p6.png",
        (0.09, 0.08, 0.91, 0.48),
    ),
    (
        "2026q1",
        11,
        "来源截图_2026Q1报告_合并利润表研发费用_p11.png",
        (0.09, 0.35, 0.91, 0.92),
    ),
    (
        "2025q1",
        6,
        "来源截图_2025Q1报告_经营业绩分产品分地区_p6.png",
        (0.09, 0.08, 0.91, 0.51),
    ),
]


def ensure_dirs():
    TERMINAL_DIR.mkdir(parents=True, exist_ok=True)
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    TMP_DIR.mkdir(parents=True, exist_ok=True)


def copy_terminal_screenshots():
    copied = []
    for source_name, output_name in TERMINAL_SCREENSHOTS.items():
        source = RAW_TERMINAL_DIR / source_name
        dest = TERMINAL_DIR / output_name
        if not source.exists():
            raise FileNotFoundError(f"Missing terminal screenshot: {source}")
        shutil.copy2(source, dest)
        copied.append(dest)
    return copied


def find_pdftoppm():
    exe = shutil.which("pdftoppm")
    if not exe:
        raise RuntimeError("pdftoppm not found. Install Poppler or MiKTeX Poppler tools first.")
    return exe


def render_pdf_page(pdftoppm, pdf_path, page):
    ascii_pdf = TMP_DIR / f"{pdf_path.stem.encode('utf-8').hex()[:12]}.pdf"
    shutil.copy2(pdf_path, ascii_pdf)
    prefix = TMP_DIR / f"{ascii_pdf.stem}_p{page}"
    for old in TMP_DIR.glob(f"{prefix.name}-*.png"):
        old.unlink()
    subprocess.run(
        [
            pdftoppm,
            "-f",
            str(page),
            "-l",
            str(page),
            "-png",
            "-r",
            "180",
            str(ascii_pdf),
            str(prefix),
        ],
        cwd=PROJECT_ROOT,
        check=True,
    )
    rendered = sorted(TMP_DIR.glob(f"{prefix.name}-*.png"))
    if not rendered:
        raise RuntimeError(f"No rendered image for page {page}: {pdf_path}")
    return rendered[0]


def crop_ratio(image_path, output_path, ratios):
    image = Image.open(image_path).convert("RGB")
    width, height = image.size
    left, top, right, bottom = ratios
    box = (
        int(width * left),
        int(height * top),
        int(width * right),
        int(height * bottom),
    )
    crop = image.crop(box)
    crop.save(output_path, optimize=True)
    return output_path


def crop_report_screenshots():
    pdftoppm = find_pdftoppm()
    created = []
    for source_key, page, output_name, ratios in REPORT_CROPS:
        pdf_path = PDF_SOURCES[source_key]
        if not pdf_path.exists():
            raise FileNotFoundError(f"Missing PDF source: {pdf_path}")
        rendered = render_pdf_page(pdftoppm, pdf_path, page)
        output_path = REPORT_DIR / output_name
        crop_ratio(rendered, output_path, ratios)
        created.append(output_path)
    return created


def main():
    ensure_dirs()
    terminal = copy_terminal_screenshots()
    reports = crop_report_screenshots()
    print("金融终端截图：")
    for path in terminal:
        print(f"- {path}")
    print("季度报告截图：")
    for path in reports:
        print(f"- {path}")


if __name__ == "__main__":
    main()
