const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const {
  addBaseSlide,
  addBodyParagraphs,
  addPanelTitle,
  PANELS,
  FONT,
} = require("./gf-style");
const {
  addBarLineChart,
  addLineChart,
} = require("./chart-primitives");
const data = require("./data-2026q1");
const {
  warnIfSlideHasOverlaps,
  warnIfSlideElementsOutOfBounds,
} = require("../helpers/layout");

function addCharts(slide, slideSpec) {
  const layout = PANELS[slideSpec.layout];
  const titleBoxes = [layout.leftTitle, layout.rightTitle];
  const chartBoxes = [layout.leftChart, layout.rightChart];

  slideSpec.charts.forEach((chart, idx) => {
    addPanelTitle(slide, titleBoxes[idx], chart.title);
    if (chart.type === "line") {
      addLineChart(slide, chartBoxes[idx], chart.spec);
    } else {
      addBarLineChart(slide, chartBoxes[idx], chart.spec);
    }
  });
}

async function build() {
  const pptx = new pptxgen();
  pptx.defineLayout({ name: "GF_WIDE", width: 13.333, height: 7.5 });
  pptx.layout = "GF_WIDE";
  pptx.author = "GF chart template rebuild";
  pptx.subject = "GF Securities chart template rebuild test";
  pptx.title = "GF chart template rebuild test";
  pptx.company = "GF Securities";
  pptx.lang = "zh-CN";
  pptx.theme = {
    headFontFace: FONT.cn,
    bodyFontFace: FONT.fallback,
    lang: "zh-CN",
  };
  pptx.margin = 0;

  data.slides.forEach((slideSpec) => {
    const slide = pptx.addSlide();
    addBaseSlide(slide, data.title);
    addBodyParagraphs(slide, slideSpec.body);
    addCharts(slide, slideSpec);

    if (process.env.CHECK_LAYOUT === "1") {
      warnIfSlideHasOverlaps(slide, pptx, {
        ignoreLines: true,
        minOverlapArea: 0.02,
      });
      warnIfSlideElementsOutOfBounds(slide, pptx);
    }
  });

  const outDir = path.join(__dirname, "..", "outputs");
  fs.mkdirSync(outDir, { recursive: true });
  const outPath = path.join(outDir, "gf_template_rebuild_test.pptx");
  await pptx.writeFile({ fileName: outPath });
  console.log(outPath);
}

build().catch((err) => {
  console.error(err);
  process.exit(1);
});
