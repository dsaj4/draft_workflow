const { COLORS, FONT } = require("./gf-style");

function fmt(value, kind) {
  if (value === null || value === undefined || Number.isNaN(value)) return "";
  if (kind === "percent0") return `${Math.round(value * 100)}%`;
  if (kind === "percent1") return `${(value * 100).toFixed(0)}%`;
  return `${Math.round(value)}`;
}

function yPos(value, scale, plot) {
  const clamped = Math.max(scale.min, Math.min(scale.max, value));
  const ratio = (clamped - scale.min) / (scale.max - scale.min);
  return plot.y + plot.h - ratio * plot.h;
}

function xCenter(index, count, plot) {
  if (count <= 1) return plot.x + plot.w / 2;
  return plot.x + (index + 0.5) * (plot.w / count);
}

function plotBox(frame, opts = {}) {
  return {
    x: frame.x + (opts.leftPad || 0.38),
    y: frame.y + (opts.topPad || 0.32),
    w: frame.w - (opts.leftPad || 0.38) - (opts.rightPad || 0.42),
    h: frame.h - (opts.topPad || 0.32) - (opts.bottomPad || 0.74),
  };
}

function addThinRect(slide, x, y, w, h, color) {
  slide.addShape("rect", {
    x,
    y,
    w,
    h,
    fill: { color },
    line: { transparency: 100 },
  });
}

function addSegment(slide, x1, y1, x2, y2, color, thickness = 0.018) {
  const dx = x2 - x1;
  const dy = y2 - y1;
  const length = Math.sqrt(dx * dx + dy * dy);
  if (!length) return;
  const angle = Math.atan2(dy, dx) * 180 / Math.PI;
  slide.addShape("rect", {
    x: (x1 + x2) / 2 - length / 2,
    y: (y1 + y2) / 2 - thickness / 2,
    w: length,
    h: thickness,
    rotate: angle,
    fill: { color },
    line: { transparency: 100 },
  });
}

function addAxis(slide, frame, plot, yScale, y2Scale, opts = {}) {
  const axisWidth = 0.65;
  slide.addText(opts.unit || "", {
    x: frame.x + 0.05,
    y: frame.y + 0.05,
    w: 1.0,
    h: 0.13,
    margin: 0,
    fontFace: FONT.fallback,
    fontSize: FONT.unit,
    color: COLORS.lightText,
  });

  addThinRect(slide, plot.x, plot.y, 0.008, plot.h, COLORS.axis);
  const baseY = yScale.min < 0 && yScale.max > 0 ? yPos(0, yScale, plot) : plot.y + plot.h;
  addThinRect(slide, plot.x, baseY, plot.w, 0.008, COLORS.axis);

  (yScale.ticks || []).forEach((tick) => {
    const y = yPos(tick, yScale, plot);
    slide.addText(fmt(tick, yScale.format), {
      x: plot.x - axisWidth,
      y: y - 0.06,
      w: axisWidth - 0.05,
      h: 0.12,
      margin: 0,
      fontFace: FONT.fallback,
      fontSize: FONT.axis,
      color: COLORS.lightText,
      align: "right",
    });
  });

  if (y2Scale) {
    addThinRect(slide, plot.x + plot.w, plot.y, 0.008, plot.h, COLORS.axis);
    (y2Scale.ticks || []).forEach((tick) => {
      const y = yPos(tick, y2Scale, plot);
      slide.addText(fmt(tick, y2Scale.format), {
        x: plot.x + plot.w + 0.05,
        y: y - 0.06,
        w: 0.45,
        h: 0.12,
        margin: 0,
        fontFace: FONT.fallback,
        fontSize: FONT.axis,
        color: COLORS.lightText,
      });
    });
  }
}

function addCategories(slide, categories, plot, opts = {}) {
  const fs = opts.fontSize || (categories.length > 7 ? 5.5 : 6.5);
  categories.forEach((label, idx) => {
    const x = xCenter(idx, categories.length, plot);
    slide.addText(label, {
      x: x - 0.28,
      y: plot.y + plot.h + 0.08,
      w: 0.56,
      h: 0.22,
      margin: 0,
      fontFace: FONT.fallback,
      fontSize: fs,
      color: COLORS.lightText,
      align: "center",
      breakLine: false,
    });
  });
}

function addLegend(slide, items, frame, opts = {}) {
  const y = frame.y + frame.h - 0.32;
  let x = frame.x + (opts.xOffset || 1.25);
  const maxX = frame.x + frame.w - 0.2;
  let row = 0;
  items.forEach((item) => {
    const labelW = Math.max(0.64, item.name.length * 0.078);
    if (x + labelW + 0.28 > maxX) {
      row += 1;
      x = frame.x + (opts.xOffset || 1.25);
    }
    const yy = y + row * 0.18;
    if (item.kind === "line") {
      addThinRect(slide, x, yy + 0.07, 0.22, 0.018, item.color);
    } else {
      slide.addShape("rect", {
        x,
        y: yy + 0.035,
        w: 0.12,
        h: 0.08,
        fill: { color: item.color },
        line: { transparency: 100 },
      });
    }
    slide.addText(item.name, {
      x: x + 0.16,
      y: yy,
      w: labelW,
      h: 0.15,
      margin: 0,
      fontFace: FONT.fallback,
      fontSize: FONT.legend,
      color: COLORS.lightText,
      breakLine: false,
    });
    x += labelW + 0.34;
  });
}

function addLine(slide, points, color, opts = {}) {
  for (let i = 0; i < points.length - 1; i += 1) {
    if (!points[i] || !points[i + 1]) continue;
    addSegment(
      slide,
      points[i].x,
      points[i].y,
      points[i + 1].x,
      points[i + 1].y,
      color,
      opts.thickness || 0.018
    );
  }
  if (opts.markers) {
    points.forEach((point) => {
      if (!point) return;
      slide.addShape("ellipse", {
        x: point.x - 0.025,
        y: point.y - 0.025,
        w: 0.05,
        h: 0.05,
        fill: { color },
        line: { color },
      });
    });
  }
}

function addBarLineChart(slide, frame, spec) {
  const plot = plotBox(frame, spec.plot || {});
  const y2 = spec.y2 || null;
  addAxis(slide, frame, plot, spec.y, y2, { unit: spec.unit });

  const categories = spec.categories;
  const groupW = plot.w / categories.length;
  const barSeries = spec.barSeries || [];
  const mode = spec.mode || "clustered";
  const zeroY = yPos(0, spec.y, plot);

  categories.forEach((_, i) => {
    if (mode === "stacked") {
      const barW = Math.min(0.22, groupW * 0.34);
      let posBase = 0;
      let negBase = 0;
      barSeries.forEach((series) => {
        const value = series.values[i];
        if (value === null || value === undefined) return;
        const start = value >= 0 ? posBase : negBase;
        const end = start + value;
        const y0 = yPos(start, spec.y, plot);
        const y1 = yPos(end, spec.y, plot);
        slide.addShape("rect", {
          x: xCenter(i, categories.length, plot) - barW / 2,
          y: Math.min(y0, y1),
          w: barW,
          h: Math.max(0.015, Math.abs(y1 - y0)),
          fill: { color: series.color },
          line: { transparency: 100 },
        });
        if (value >= 0) posBase = end;
        else negBase = end;
      });
    } else {
      const barW = Math.min(0.18, groupW * 0.56 / Math.max(1, barSeries.length));
      const startX = xCenter(i, categories.length, plot) - (barW * barSeries.length) / 2;
      barSeries.forEach((series, si) => {
        const value = series.values[i];
        if (value === null || value === undefined) return;
        const y = yPos(value, spec.y, plot);
        slide.addShape("rect", {
          x: startX + si * barW,
          y: Math.min(y, zeroY),
          w: barW * 0.86,
          h: Math.max(0.015, Math.abs(zeroY - y)),
          fill: { color: series.color },
          line: { transparency: 100 },
        });
      });
    }
  });

  (spec.lineSeries || []).forEach((series) => {
    const scale = series.axis === "right" && y2 ? y2 : spec.y;
    const points = series.values.map((value, i) => (
      value === null || value === undefined ? null : {
        x: xCenter(i, categories.length, plot),
        y: yPos(value, scale, plot),
      }
    ));
    addLine(slide, points, series.color, { width: series.width || 1.6, markers: series.markers });
  });

  addCategories(slide, categories, plot, spec.category || {});
  const legendItems = [
    ...barSeries.map((s) => ({ name: s.name, color: s.color, kind: "bar" })),
    ...(spec.lineSeries || []).map((s) => ({ name: s.name, color: s.color, kind: "line" })),
  ];
  addLegend(slide, legendItems, frame, spec.legend || {});
}

function addLineChart(slide, frame, spec) {
  const plot = plotBox(frame, spec.plot || {});
  addAxis(slide, frame, plot, spec.y, spec.y2 || null, { unit: spec.unit });
  (spec.lineSeries || []).forEach((series) => {
    const scale = series.axis === "right" && spec.y2 ? spec.y2 : spec.y;
    const points = series.values.map((value, i) => (
      value === null || value === undefined ? null : {
        x: xCenter(i, spec.categories.length, plot),
        y: yPos(value, scale, plot),
      }
    ));
    addLine(slide, points, series.color, { width: series.width || 1.7, markers: series.markers !== false });
  });
  addCategories(slide, spec.categories, plot, spec.category || {});
  addLegend(slide, (spec.lineSeries || []).map((s) => ({ name: s.name, color: s.color, kind: "line" })), frame, spec.legend || {});
}

module.exports = {
  addBarLineChart,
  addLineChart,
};
