const path = require("path");

const COLORS = {
  titleBlue: "004589",
  gfRed: "D71718",
  gfBlue: "196BA5",
  gfYellow: "E4C864",
  gfGray: "B6B6B6",
  gfLightBlue: "7699C8",
  gfPaleBlue: "B9CDE5",
  gfOlive: "948A22",
  axis: "7A7A7A",
  text: "111111",
  lightText: "666666",
  titleBar: "F2F2F2",
  white: "FFFFFF",
  black: "000000",
};

const FONT = {
  cn: "方正兰亭中黑",
  fallback: "Microsoft YaHei",
  title: 24,
  body: 12,
  chartTitle: 14,
  axis: 7,
  legend: 7,
  unit: 7,
  source: 9,
};

const SLIDE = {
  width: 13.333,
  height: 7.5,
  title: { x: 0.43, y: 0.385, w: 11.08, h: 0.5 },
  logo: { x: 10.82, y: 0.16, w: 1.86, h: 0.65 },
  redRail: { x: -0.04, y: 0.48, w: 0.11, h: 0.58 },
  source: { x: 0.52, y: 7.12, w: 8.7, h: 0.2 },
};

const PANELS = {
  upper: {
    leftTitle: { x: 0.732, y: 2.122, w: 5.55, h: 0.331 },
    rightTitle: { x: 6.947, y: 2.122, w: 5.68, h: 0.331 },
    leftChart: { x: 0.70, y: 2.54, w: 5.62, h: 3.94 },
    rightChart: { x: 6.92, y: 2.54, w: 5.68, h: 3.94 },
  },
  lower: {
    leftTitle: { x: 0.732, y: 2.584, w: 5.55, h: 0.331 },
    rightTitle: { x: 6.947, y: 2.584, w: 5.68, h: 0.331 },
    leftChart: { x: 0.70, y: 2.97, w: 5.62, h: 3.55 },
    rightChart: { x: 6.92, y: 2.97, w: 5.68, h: 3.55 },
  },
};

const ASSETS = {
  logo: path.join(__dirname, "..", "assets", "gf_logo_crop.png"),
};

function addBaseSlide(slide, title) {
  slide.background = { color: COLORS.white };
  slide.addShape("roundRect", {
    ...SLIDE.redRail,
    fill: { color: COLORS.gfRed },
    line: { color: COLORS.gfRed, transparency: 100 },
  });
  slide.addText(title, {
    ...SLIDE.title,
    margin: 0,
    fontFace: FONT.cn,
    fontSize: FONT.title,
    bold: true,
    color: COLORS.titleBlue,
    breakLine: false,
  });
  slide.addImage({ path: ASSETS.logo, ...SLIDE.logo });
  slide.addText("数据来源：iFind，广发证券发展研究中心", {
    ...SLIDE.source,
    margin: 0,
    fontFace: FONT.fallback,
    fontSize: FONT.source,
    color: COLORS.black,
  });
}

function addBodyParagraphs(slide, paragraphs, opts = {}) {
  const x = 0.45;
  let y = 1.0;
  const lineGap = opts.lineGap || 0.43;
  paragraphs.forEach((para) => {
    slide.addText("➢", {
      x,
      y: y + 0.02,
      w: 0.16,
      h: 0.16,
      margin: 0,
      fontFace: FONT.fallback,
      fontSize: 10,
      color: COLORS.black,
    });
    slide.addText([
      { text: para.lead, options: { bold: true } },
      { text: para.text, options: { bold: false } },
    ], {
      x: x + 0.28,
      y,
      w: 11.9,
      h: para.h || 0.35,
      margin: 0,
      fontFace: FONT.fallback,
      fontSize: FONT.body,
      color: COLORS.text,
      breakLine: false,
      paraSpaceAfterPt: 0,
    });
    y += para.h || lineGap;
  });
}

function addPanelTitle(slide, box, title) {
  slide.addShape("rect", {
    ...box,
    fill: { color: COLORS.titleBar },
    line: { transparency: 100 },
  });
  slide.addText(title, {
    ...box,
    margin: 0,
    fontFace: FONT.cn,
    fontSize: FONT.chartTitle,
    bold: true,
    color: COLORS.black,
    align: "center",
    valign: "mid",
  });
}

module.exports = {
  COLORS,
  FONT,
  SLIDE,
  PANELS,
  addBaseSlide,
  addBodyParagraphs,
  addPanelTitle,
};
