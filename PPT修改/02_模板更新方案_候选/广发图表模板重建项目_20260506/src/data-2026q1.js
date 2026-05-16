const { COLORS } = require("./gf-style");

const annualQ1 = ["2020", "2021", "2022", "2023", "2024", "2025", "2026Q1"];

module.exports = {
  title: "1.3 财务分析：营收稳步增长，盈利能力持续修复",
  slides: [
    {
      layout: "upper",
      body: [
        {
          lead: "营收保持增长，2025 年利润端实现扭亏，2026Q1 短期承压。",
          text: "公司积极拓展新用户并继续深耕现有客户，挖掘新需求，提升单客收入。2020-2025 年，公司营收由 1.37 亿元增至 4.84 亿元，CAGR 达 28.71%；2026Q1，公司营收 1.01 亿元，同比 +10.09%。",
          h: 0.72,
        },
      ],
      charts: [
        {
          title: "图：公司营收及增速",
          type: "barLine",
          spec: {
            unit: "单位：百万元",
            categories: annualQ1,
            y: { min: 0, max: 600, ticks: [0, 100, 200, 300, 400, 500, 600] },
            y2: { min: 0, max: 1.2, ticks: [0, 0.2, 0.4, 0.6, 0.8, 1.0, 1.2], format: "percent0" },
            barSeries: [
              { name: "营业总收入", color: COLORS.gfBlue, values: [137.48, 193.87, 278.55, 328.90, 419.08, 484.00, 100.65] },
            ],
            lineSeries: [
              { name: "营业总收入YOY", color: COLORS.gfYellow, axis: "right", values: [1.0993, 0.4102, 0.4368, 0.1808, 0.2742, 0.1551, 0.1009] },
            ],
          },
        },
        {
          title: "图：公司利润端",
          type: "barLine",
          spec: {
            unit: "单位：百万元",
            categories: annualQ1,
            y: { min: -120, max: 60, ticks: [-120, -90, -60, -30, 0, 30, 60] },
            barSeries: [
              { name: "归母净利润", color: COLORS.gfBlue, values: [29.01, 28.60, 44.89, -56.32, -95.97, 34.00, -12.29] },
              { name: "扣非归母净利润", color: COLORS.gfYellow, values: [21.24, 23.19, 32.08, -66.66, -89.49, -60.00, -17.35] },
            ],
          },
        },
      ],
    },
    {
      layout: "lower",
      body: [
        {
          lead: "公司收入规模延续增长，EDA 软件授权业务仍为主要收入来源。",
          text: "2026Q1，公司营收 1.01 亿元，同比 +10.09%；EDA 软件授权 / 测试系统 / 技术开发收入为 7232 / 1122 / 1699 万元。",
          h: 0.43,
        },
        {
          lead: "境内收入保持增长，境外收入短期承压。",
          text: "2026Q1，公司境内 / 境外主营业务收入分别为 8095 万元 / 1958 万元，同比 +16.4% / -9.6%。",
          h: 0.43,
        },
      ],
      charts: [
        {
          title: "图：公司分业务营收",
          type: "barLine",
          spec: {
            unit: "单位：百万元",
            mode: "stacked",
            categories: ["2018", "2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026Q1"],
            y: { min: 0, max: 600, ticks: [0, 100, 200, 300, 400, 500, 600] },
            y2: { min: -1, max: 5, ticks: [-1, 0, 1, 2, 3, 4, 5], format: "percent0" },
            barSeries: [
              { name: "EDA工具授权收入", color: COLORS.gfBlue, values: [43.34, 55.46, 94.84, 140.00, 182.54, 202.50, 257.22, 313.94, 72.32] },
              { name: "技术开发解决方案", color: COLORS.gfYellow, values: [7.14, 3.36, 17.72, 6.45, 32.90, 42.82, 42.49, 85.39, 16.99] },
              { name: "半导体特性测试仪器", color: COLORS.gfGray, values: [0.69, 5.89, 24.43, 45.71, 61.59, 82.39, 117.42, 77.01, 11.22] },
            ],
            lineSeries: [
              { name: "EDA工具授权收入YoY", color: COLORS.gfLightBlue, axis: "right", values: [null, 0.2796, 0.7101, 0.4762, 0.3039, 0.1093, 0.2702, 0.2205, 0.0426] },
              { name: "技术开发解决方案YoY", color: COLORS.gfPaleBlue, axis: "right", values: [null, -0.5294, 4.2738, -0.6360, 4.1008, 0.3015, -0.0077, 1.0097, 0.2346] },
              { name: "半导体特性测试仪器YoY", color: COLORS.gfOlive, axis: "right", values: [null, 7.5362, 3.1477, 0.8711, 0.3474, 0.3377, 0.4252, -0.3441, 0.3911] },
            ],
            legend: { xOffset: 0.45 },
          },
        },
        {
          title: "图：公司分地区营收",
          type: "barLine",
          spec: {
            unit: "单位：百万元",
            mode: "stacked",
            categories: ["2020", "2021", "2022", "2023", "2024", "2026Q1"],
            y: { min: 0, max: 450, ticks: [0, 100, 200, 300, 400] },
            y2: { min: -0.5, max: 3.0, ticks: [-0.5, 0, 0.5, 1, 1.5, 2, 2.5, 3], format: "percent0" },
            barSeries: [
              { name: "境内营业收入", color: COLORS.gfBlue, values: [64.03, 91.52, 154.46, 210.85, 304.19, 80.95] },
              { name: "境外营业收入", color: COLORS.gfYellow, values: [72.95, 100.64, 122.58, 116.86, 112.94, 19.58] },
            ],
            lineSeries: [
              { name: "境内营业收入YOY", color: COLORS.gfGray, axis: "right", values: [2.4780, 0.4293, 0.6877, 0.3651, 0.4427, 0.1643] },
              { name: "境外营业收入YoY", color: COLORS.gfLightBlue, axis: "right", values: [0.5756, 0.3796, 0.2180, -0.0467, -0.0335, -0.0963] },
            ],
          },
        },
      ],
    },
    {
      layout: "lower",
      body: [
        {
          lead: "毛利率维持高位，2025 年净利率转正，2026Q1 受费用投入影响回落。",
          text: "2025 年公司毛利率约 86.9%，净利率约 7.0%；2026Q1 毛利率为 86.21%，净利率为 -12.39%。",
          h: 0.55,
        },
      ],
      charts: [
        {
          title: "图：公司毛利率及净利率",
          type: "line",
          spec: {
            categories: annualQ1,
            y: { min: -0.4, max: 1.0, ticks: [-0.4, -0.2, 0, 0.2, 0.4, 0.6, 0.8, 1.0], format: "percent0" },
            lineSeries: [
              { name: "毛利率", color: COLORS.gfBlue, values: [0.8954, 0.9196, 0.8637, 0.8251, 0.8617, 0.8689, 0.8621] },
              { name: "净利率", color: COLORS.gfYellow, values: [0.2029, 0.1436, 0.1560, -0.1786, -0.2286, 0.0700, -0.1239] },
            ],
          },
        },
        {
          title: "图：公司分业务毛利率",
          type: "line",
          spec: {
            categories: ["2020", "2021", "2022", "2023", "2024", "2025"],
            y: { min: 0, max: 1.2, ticks: [0, 0.2, 0.4, 0.6, 0.8, 1.0, 1.2], format: "percent0" },
            lineSeries: [
              { name: "EDA工具授权", color: COLORS.gfBlue, values: [1, 1, 0.998, 1, 1, 1] },
              { name: "技术开发解决方案毛利率", color: COLORS.gfYellow, values: [0.5542, 0.3777, 0.4481, 0.3303, 0.4938, 0.5751] },
              { name: "半导体特性测试仪器毛利率", color: COLORS.gfGray, values: [0.7519, 0.7686, 0.6923, 0.6623, 0.7012, 0.7155] },
            ],
          },
        },
      ],
    },
    {
      layout: "lower",
      body: [
        {
          lead: "研发投入维持高位，2025 年费用率继续优化，2026Q1 阶段性回升。",
          text: "2026Q1，公司研发 / 销售 / 管理费用率分别为 68.5% / 21.5% / 13.4%；研发费用为 6894 万元，同比 -0.6%。",
          h: 0.55,
        },
      ],
      charts: [
        {
          title: "图：公司研发/销售/管理费用率",
          type: "line",
          spec: {
            categories: annualQ1,
            y: { min: 0, max: 0.8, ticks: [0, 0.2, 0.4, 0.6, 0.8], format: "percent0" },
            lineSeries: [
              { name: "研发费用率", color: COLORS.gfBlue, values: [0.3891, 0.4099, 0.5021, 0.7108, 0.6479, 0.6364, 0.6850] },
              { name: "销售费用率", color: COLORS.gfYellow, values: [0.1976, 0.2389, 0.2236, 0.2586, 0.2275, 0.1860, 0.2150] },
              { name: "管理费用率", color: COLORS.gfGray, values: [0.1989, 0.2238, 0.1852, 0.1872, 0.1504, 0.1281, 0.1336] },
            ],
          },
        },
        {
          title: "图：公司研发费用及增速",
          type: "barLine",
          spec: {
            unit: "单位：百万元",
            categories: annualQ1,
            y: { min: 0, max: 350, ticks: [0, 50, 100, 150, 200, 250, 300, 350] },
            y2: { min: 0, max: 0.9, ticks: [0, 0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9], format: "percent0" },
            barSeries: [
              { name: "研发费用", color: COLORS.gfBlue, values: [53.50, 79.46, 139.85, 233.76, 271.51, 308.00, 68.94] },
            ],
            lineSeries: [
              { name: "研发费用YoY", color: COLORS.gfYellow, axis: "right", values: [null, 0.4852, 0.7600, 0.6715, 0.1615, 0.1324, -0.0060] },
            ],
          },
        },
      ],
    },
  ],
};
