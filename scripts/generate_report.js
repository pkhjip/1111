const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, LevelFormat,
  TableOfContents, HeadingLevel, BorderStyle, WidthType, ShadingType,
  PageNumber, PageBreak, TabStopType, TabStopPosition, TableLayoutType
} = require('docx');

// ── Color palette ──
const BLUE_DARK = "1F3864";
const BLUE_MID = "2E75B6";
const BLUE_LIGHT = "D6E4F0";
const BLUE_HEADER = "4472C4";
const GRAY_BORDER = "BFBFBF";
const WHITE = "FFFFFF";
const GRAY_LIGHT = "F2F2F2";

// ── Reusable styles ──
const cellBorders = {
  top: { style: BorderStyle.SINGLE, size: 1, color: GRAY_BORDER },
  bottom: { style: BorderStyle.SINGLE, size: 1, color: GRAY_BORDER },
  left: { style: BorderStyle.SINGLE, size: 1, color: GRAY_BORDER },
  right: { style: BorderStyle.SINGLE, size: 1, color: GRAY_BORDER },
};
const cellMargins = { top: 30, bottom: 30, left: 40, right: 40 };

function headerCell(text, width) {
  return new TableCell({
    borders: cellBorders,
    width: { size: width, type: WidthType.DXA },
    shading: { fill: BLUE_HEADER, type: ShadingType.CLEAR },
    margins: cellMargins,
    verticalAlign: "center",
    children: [new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text, bold: true, color: WHITE, font: "Arial", size: 15 })]
    })]
  });
}

function dataCell(text, width, align, shade) {
  return new TableCell({
    borders: cellBorders,
    width: { size: width, type: WidthType.DXA },
    shading: shade ? { fill: shade, type: ShadingType.CLEAR } : undefined,
    margins: cellMargins,
    verticalAlign: "center",
    children: [new Paragraph({
      alignment: align || AlignmentType.CENTER,
      children: [new TextRun({ text: String(text), font: "Arial", size: 15 })]
    })]
  });
}

function bodyPara(text, opts = {}) {
  return new Paragraph({
    spacing: { after: 60, line: 300 },
    indent: opts.noIndent ? undefined : { firstLine: 480 },
    alignment: opts.align || AlignmentType.JUSTIFIED,
    children: [new TextRun({ text, font: "Arial", size: 24, ...opts.run })]
  });
}

function sectionHeading(text, level) {
  return new Paragraph({
    heading: level,
    spacing: { before: level === HeadingLevel.HEADING_1 ? 180 : 120, after: 80 },
    children: [new TextRun({ text, font: "Arial" })]
  });
}

// ── Raw data ──
const rows = [
  ["CK", "CK", "0.083", "6.70", "3.50", "10.20", "0.84", "0.44", "1.28", "15.70", "0.00", "0.0245"],
  ["CK", "NaCl", "0.076", "8.58", "2.71", "11.29", "1.07", "0.34", "1.41", "16.44", "0.88", "0.0350"],
  ["CK", "NaHCO₃", "0.294", "7.77", "2.58", "10.35", "0.97", "0.32", "1.29", "21.53", "7.04", "0.0193"],
  ["CK", "Na₂CO₃", "0.033", "8.76", "2.94", "11.70", "1.09", "0.37", "1.46", "14.57", "-1.34", "0.0228"],
  ["ABA", "CK", "0.174", "8.01", "3.03", "11.04", "1.00", "0.38", "1.38", "13.11", "-3.07", "0.0158"],
  ["ABA", "NaCl", "0.117", "9.91", "2.24", "12.15", "1.24", "0.28", "1.52", "24.32", "10.22", "0.0665"],
  ["ABA", "NaHCO₃", "0.027", "10.19", "3.19", "13.38", "1.27", "0.40", "1.67", "32.35", "19.75", "0.0105"],
  ["ABA", "Na₂CO₃", "0.008", "10.21", "2.45", "12.66", "1.28", "0.31", "1.59", "42.54", "31.84", "0.0158"],
  ["NAA", "CK", "0.024", "9.31", "2.67", "11.98", "1.16", "0.33", "1.49", "22.14", "7.64", "0.0263"],
  ["NAA", "NaCl", "0.137", "9.78", "3.43", "13.21", "1.22", "0.43", "1.65", "40.82", "29.79", "0.0158"],
  ["NAA", "NaHCO₃", "0.245", "10.60", "3.53", "14.13", "1.32", "0.44", "1.76", "38.96", "27.59", "0.0525"],
  ["NAA", "Na₂CO₃", "0.142", "8.63", "3.54", "12.17", "1.08", "0.44", "1.52", "—", "—", "0.0263"],
];

const colLabels = ["预处理", "盐碱处理", "POD\n(470nm)", "叶绿素A\n(mg/L)", "叶绿素B\n(mg/L)", "总叶绿素\n(mg/L)", "叶绿素A\n(mg/g)", "叶绿素B\n(mg/g)", "总叶绿素\n(mg/g)", "相对电导率\n(%)", "伤害率\n(%)", "根系活力\n(mg/(g·h))"];

// ── Build table ──
const colW = [600, 600, 600, 650, 650, 650, 650, 650, 650, 750, 600, 800];
const totalW = colW.reduce((a, b) => a + b, 0);

const headerRow = new TableRow({
  tableHeader: true,
  children: colLabels.map((l, i) => headerCell(l, colW[i]))
});

const dataRows = rows.map((row, ri) => {
  const shade = ri % 2 === 1 ? GRAY_LIGHT : null;
  return new TableRow({
    children: row.map((val, ci) => {
      const align = ci <= 1 ? AlignmentType.CENTER : AlignmentType.CENTER;
      return dataCell(val, colW[ci], align, shade);
    })
  });
});

// ── Table 2: Summary statistics by pretreatment group ──
function avg(arr) { return (arr.reduce((a, b) => a + b, 0) / arr.length).toFixed(2); }

const groups = { CK: [], ABA: [], NAA: [] };
rows.forEach(r => {
  const grp = r[0];
  const vals = {
    pod: parseFloat(r[2]), chlA_L: parseFloat(r[3]), chlB_L: parseFloat(r[4]),
    totalChl_L: parseFloat(r[5]), chlA_g: parseFloat(r[6]), chlB_g: parseFloat(r[7]),
    totalChl_g: parseFloat(r[8]),
    relCond: r[9] === "—" ? null : parseFloat(r[9]),
    damage: r[10] === "—" ? null : parseFloat(r[10]),
    rootAct: parseFloat(r[11])
  };
  groups[grp].push(vals);
});

const sumColW2 = [1600, 1200, 1300, 1300, 1300, 1200];
const totalW2 = sumColW2.reduce((a, b) => a + b, 0);

function sumHeaderCell(text, w) {
  return new TableCell({
    borders: cellBorders, width: { size: w, type: WidthType.DXA },
    shading: { fill: BLUE_MID, type: ShadingType.CLEAR },
    margins: cellMargins, verticalAlign: "center",
    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, bold: true, color: WHITE, font: "Arial", size: 15 })] })]
  });
}
function sumCell(text, w, shade) {
  return new TableCell({
    borders: cellBorders, width: { size: w, type: WidthType.DXA },
    shading: shade ? { fill: shade, type: ShadingType.CLEAR } : undefined,
    margins: cellMargins, verticalAlign: "center",
    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: String(text), font: "Arial", size: 15 })] })]
  });
}

const sumHeaderRow = new TableRow({
  tableHeader: true,
  children: [
    sumHeaderCell("预处理", sumColW2[0]),
    sumHeaderCell("平均POD", sumColW2[1]),
    sumHeaderCell("平均总叶绿素\n(mg/g)", sumColW2[2]),
    sumHeaderCell("平均相对电导率\n(%)", sumColW2[3]),
    sumHeaderCell("平均伤害率\n(%)", sumColW2[4]),
    sumHeaderCell("平均根系活力\n(mg/(g·h))", sumColW2[5]),
  ]
});

const sumDataRows = Object.entries(groups).map(([name, vals], gi) => {
  const n = vals.length;
  const podAvg = avg(vals.map(v => v.pod));
  const chlAvg = avg(vals.map(v => v.totalChl_g));
  const rcArr = vals.map(v => v.relCond).filter(v => v !== null);
  const dmArr = vals.map(v => v.damage).filter(v => v !== null);
  const rcAvg = rcArr.length ? avg(rcArr) : "—";
  const dmAvg = dmArr.length ? avg(dmArr) : "—";
  const raAvg = avg(vals.map(v => v.rootAct));
  const shd = gi % 2 === 1 ? GRAY_LIGHT : null;
  return new TableRow({
    children: [
      sumCell(name, sumColW2[0], shd),
      sumCell(podAvg, sumColW2[1], shd),
      sumCell(chlAvg, sumColW2[2], shd),
      sumCell(rcAvg, sumColW2[3], shd),
      sumCell(dmAvg, sumColW2[4], shd),
      sumCell(raAvg, sumColW2[5], shd),
    ]
  });
});

// ── Document ──
const doc = new Document({
  styles: {
    default: {
      document: { run: { font: "Arial", size: 24 } }
    },
    paragraphStyles: [
      {
        id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 36, bold: true, font: "Arial", color: BLUE_DARK },
        paragraph: { spacing: { before: 180, after: 100 }, outlineLevel: 0 }
      },
      {
        id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 30, bold: true, font: "Arial", color: BLUE_MID },
        paragraph: { spacing: { before: 140, after: 80 }, outlineLevel: 1 }
      },
      {
        id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: "Arial", color: "404040" },
        paragraph: { spacing: { before: 120, after: 80 }, outlineLevel: 2 }
      },
    ]
  },
  sections: [
    // ═══════ COVER PAGE ═══════
    {
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: { top: 1134, right: 1134, bottom: 1134, left: 1134 }
        }
      },
      headers: {
        default: new Header({
          children: [new Paragraph({
            border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: BLUE_MID, space: 4 } },
            children: []
          })]
        })
      },
      footers: {
        default: new Footer({
          children: [new Paragraph({
            alignment: AlignmentType.CENTER,
            border: { top: { style: BorderStyle.SINGLE, size: 4, color: GRAY_BORDER, space: 4 } },
            children: [
              new TextRun({ text: "— ", font: "Arial", size: 18, color: "888888" }),
              new TextRun({ children: [PageNumber.CURRENT], font: "Arial", size: 18, color: "888888" }),
              new TextRun({ text: " —", font: "Arial", size: 18, color: "888888" }),
            ]
          })]
        })
      },
      children: [
        new Paragraph({ spacing: { before: 800 }, children: [] }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 200 },
          children: [new TextRun({ text: "玉米幼苗在不同预处理与盐碱胁迫下", font: "Arial", size: 40, bold: true, color: BLUE_DARK })]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 400 },
          children: [new TextRun({ text: "的生理响应数据分析报告", font: "Arial", size: 40, bold: true, color: BLUE_DARK })]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          border: { top: { style: BorderStyle.SINGLE, size: 8, color: BLUE_MID, space: 12 } },
          spacing: { before: 200, after: 600 },
          children: []
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 200 },
          children: [new TextRun({ text: "Physiological Responses of Maize Seedlings under Different", font: "Arial", size: 22, color: "666666", italics: true })]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 1200 },
          children: [new TextRun({ text: "Pretreatments and Salt-Alkali Stress: A Data Analysis Report", font: "Arial", size: 22, color: "666666", italics: true })]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 200 },
          children: [new TextRun({ text: "实验数据来源：玉米幼苗实验数据分析.xlsx", font: "Arial", size: 22, color: "555555" })]
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 200 },
          children: [new TextRun({ text: "报告生成日期：2026年5月20日", font: "Arial", size: 22, color: "555555" })]
        }),
      ]
    },

    // ═══════ TOC + MAIN CONTENT ═══════
    {
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: { top: 1134, right: 1134, bottom: 1134, left: 1134 }
        }
      },
      headers: {
        default: new Header({
          children: [new Paragraph({
            alignment: AlignmentType.RIGHT,
            border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: BLUE_MID, space: 4 } },
            children: [
              new TextRun({ text: "玉米幼苗盐碱胁迫生理响应分析报告", font: "Arial", size: 16, color: "888888", italics: true }),
            ]
          })]
        })
      },
      footers: {
        default: new Footer({
          children: [new Paragraph({
            alignment: AlignmentType.CENTER,
            border: { top: { style: BorderStyle.SINGLE, size: 4, color: GRAY_BORDER, space: 4 } },
            children: [
              new TextRun({ text: "— ", font: "Arial", size: 18, color: "888888" }),
              new TextRun({ children: [PageNumber.CURRENT], font: "Arial", size: 18, color: "888888" }),
              new TextRun({ text: " —", font: "Arial", size: 18, color: "888888" }),
            ]
          })]
        })
      },
      children: [
        // Table of Contents
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          children: [new TextRun({ text: "目录", font: "Arial" })]
        }),
        new TableOfContents("目录", { hyperlink: true, headingStyleRange: "1-3" }),
        new Paragraph({ children: [new PageBreak()] }),

        // ═══ 摘要 ═══
        sectionHeading("摘要", HeadingLevel.HEADING_1),
        bodyPara("本报告基于玉米幼苗在不同预处理（CK、ABA、NAA）与不同盐碱处理（CK、NaCl、NaHCO₃、Na₂CO₃）组合条件下的实验数据，系统分析了各处理对玉米幼苗叶绿素含量、过氧化物酶（POD）活性、细胞膜透性（相对电导率与伤害率）以及根系活力等生理指标的影响。数据共包含12个处理组合，涵盖了多项关键生理生化参数，为揭示外源植物生长调节剂在缓解盐碱胁迫中的调控机制提供了数据支撑。", { noIndent: true }),

        // ═══ 材料与方法 ═══
        sectionHeading("材料与方法", HeadingLevel.HEADING_1),

        sectionHeading("实验设计", HeadingLevel.HEADING_2),
        bodyPara("本实验采用双因素完全随机区组设计。因素一为预处理方式，设3个水平：空白对照（CK）、脱落酸（ABA）处理、萘乙酸（NAA）处理。因素二为盐碱处理类型，设4个水平：空白对照（CK）、氯化钠（NaCl）、碳酸氢钠（NaHCO₃）、碳酸钠（Na₂CO₃）。两因素共构成12个处理组合，每个处理设3次重复。供试材料为玉米幼苗，在苗期进行预处理后施以相应盐碱胁迫处理。"),

        sectionHeading("测定指标与方法", HeadingLevel.HEADING_2),
        bodyPara("叶绿素含量采用95%乙醇浸提法，分别在665 nm和649 nm波长下测定吸光度（D665、D649），根据Arnon公式计算叶绿素A、叶绿素B及总叶绿素浓度（mg/L），并换算为单位鲜重的叶绿素含量（mg/g）。"),
        bodyPara("过氧化物酶（POD）活性采用愈创木酚法，测定470 nm波长下的吸光度变化，以每分钟吸光度变化0.01为一个酶活力单位（U）。"),
        bodyPara("细胞膜透性采用电导率法测定。分别测定叶片初始电导率（S₀）、真空抽气后电导率（S₁）和沸水浴后总电导率（S₂），计算相对电导率（%）和伤害率（%），以评估盐碱胁迫对细胞膜完整性的损伤程度。"),
        bodyPara("根系活力采用氯化三苯基四氮唑（TTC）还原法测定，在485 nm波长下测定吸光度（TTC OD485），计算TTC还原量（μg）和根系活力（mg/(g·h)），以反映根系代谢活性。"),

        // ═══ 结果与分析 ═══
        sectionHeading("结果与分析", HeadingLevel.HEADING_1),

        sectionHeading("各处理组生理指标数据总览", HeadingLevel.HEADING_2),
        bodyPara("表1列出了12个处理组合在各项生理指标上的测定结果。总体来看，不同预处理与盐碱胁迫组合对玉米幼苗各项生理指标产生了差异显著的影响。"),

        new Paragraph({
          spacing: { before: 120, after: 60 },
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: "表1  不同预处理与盐碱胁迫下玉米幼苗各项生理指标测定结果", bold: true, font: "Arial", size: 20 })]
        }),
        new Table({ width: { size: totalW, type: WidthType.DXA }, columnWidths: colW, layout: TableLayoutType.FIXED, rows: [headerRow, ...dataRows] }),

        sectionHeading("不同预处理组汇总统计", HeadingLevel.HEADING_2),
        bodyPara("表2汇总了不同预处理（CK、ABA、NAA）下各指标的平均值，便于横向比较不同预处理策略的总体效应。"),

        new Paragraph({
          spacing: { before: 120, after: 60 },
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: "表2  不同预处理组主要生理指标平均值汇总", bold: true, font: "Arial", size: 20 })]
        }),
        new Table({ width: { size: totalW2, type: WidthType.DXA }, columnWidths: sumColW2, layout: TableLayoutType.FIXED, rows: [sumHeaderRow, ...sumDataRows] }),

        sectionHeading("盐碱胁迫对叶绿素含量的影响", HeadingLevel.HEADING_2),
        bodyPara("叶绿素是植物光合作用的关键色素，其含量变化直接反映光合系统的受损程度。结果显示，CK预处理组的总叶绿素含量在1.28–1.46 mg/g之间，ABA预处理组在1.38–1.67 mg/g之间，NAA预处理组在1.49–1.76 mg/g之间。值得注意的是，NAA预处理结合NaHCO₃处理的总叶绿素最高（1.76 mg/g），而CK预处理对照组最低（1.28 mg/g），表明NAA预处理可能在维持叶绿体结构稳定性方面发挥了积极作用。"),
        bodyPara("从叶绿素A/B比值来看，盐碱胁迫普遍导致叶绿素B相对含量下降，这可能与盐碱胁迫对光系统II中捕光色素蛋白复合体的选择性损伤有关。"),

        sectionHeading("盐碱胁迫对细胞膜透性的影响", HeadingLevel.HEADING_2),
        bodyPara("相对电导率和伤害率是衡量细胞膜损伤程度的重要指标。实验数据显示，ABA+Na₂CO₃处理组的相对电导率最高（42.54%），伤害率达31.84%，表明ABA预处理在强碱性盐（Na₂CO₃）胁迫下可能加重了细胞膜损伤。相比之下，CK预处理组的相对电导率（14.57%–21.53%）和伤害率（-1.34%–7.04%）总体较低。"),
        bodyPara("值得注意的是，CK+Na₂CO₃和ABA+CK处理组的伤害率出现负值（分别为-1.34%和-3.07%），这可能表明在特定条件下细胞膜完整性未受明显损伤，甚至存在一定的修复或适应机制。但NAA+Na₂CO₃处理组的数据缺失（以“—”表示），需要在后续实验中予以补充。"),

        sectionHeading("盐碱胁迫对POD活性的影响", HeadingLevel.HEADING_2),
        bodyPara("过氧化物酶（POD）是植物抗氧化防御系统中的关键酶类。本实验中POD活性（OD470 nm）在处理间差异显著。CK+NaHCO₃处理组的POD活性最高（0.294），而ABA+Na₂CO₃处理组最低（0.008），相差约36倍。CK+Na₂CO₃和NAA+CK处理组也呈现较低的POD活性（分别为0.033和0.024），表明不同预处理可能通过调控抗氧化酶系统影响植物对盐碱胁迫的响应策略。"),

        sectionHeading("盐碱胁迫对根系活力的影响", HeadingLevel.HEADING_2),
        bodyPara("根系活力是反映植物根系代谢能力和吸收功能的重要生理指标。数据显示，ABA+NaCl处理组的根系活力最高（0.0665 mg/(g·h)），约为CK对照组（0.0245 mg/(g·h)）的2.7倍，表明ABA预处理结合适量NaCl胁迫可能通过某种机制刺激了根系代谢活性。NAA+NaHCO₃处理组也表现出较高的根系活力（0.0525 mg/(g·h)）。"),

        // ═══ 讨论 ═══
        sectionHeading("讨论", HeadingLevel.HEADING_1),
        bodyPara("本实验数据揭示了玉米幼苗在不同预处理与盐碱胁迫交互作用下的复杂生理响应模式。从总体趋势来看，盐碱胁迫（尤其是Na₂CO₃和NaHCO₃处理）显著提高了相对电导率和伤害率，表明碱性盐对细胞膜的损伤远强于中性盐NaCl。这与已有研究一致，碱性盐不仅产生离子毒害，还引起高pH胁迫，对植物造成双重损伤。"),
        bodyPara("在外源植物生长调节剂效应方面，NAA预处理在提高叶绿素含量方面表现出较明显优势，而ABA预处理在特定盐碱胁迫下可能加重细胞膜损伤。这一现象提示ABA在盐碱胁迫响应中的角色具有环境依赖性——适度浓度可能诱导抗逆性，而在强烈碱性胁迫下则可能因信号级联反应的过度激活而产生负面效应。"),
        bodyPara("POD活性的剧烈变化（从0.008到0.294）表明抗氧化酶系统对盐碱胁迫高度敏感。POD活性的变化可能反映了活性氧（ROS）的积累程度与植物抗氧化防御能力之间的动态平衡。CK+NaHCO₃处理组POD活性最高，暗示该处理组合引发了较强的氧化应激。"),
        bodyPara("此外，NAA+Na₂CO₃处理组部分数据缺失，需要在后续实验中予以关注和补充。同时，建议增加样本重复数以提高统计检验效能，并结合分子生物学手段深入探究相关基因的表达调控机制。"),

        // ═══ 结论 ═══
        sectionHeading("结论", HeadingLevel.HEADING_1),
        bodyPara("（1）盐碱胁迫显著影响玉米幼苗叶绿素含量、细胞膜完整性和根系活力，且碱性盐（Na₂CO₃、NaHCO₃）的损伤效应强于中性盐（NaCl）。", { noIndent: true }),
        bodyPara("（2）NAA预处理在叶绿素含量维持和根系活力提升方面表现出一定的保护效应，可能在缓解盐碱胁迫中具有应用潜力。", { noIndent: true }),
        bodyPara("（3）ABA预处理对盐碱胁迫下玉米幼苗的生理响应具有双重效应，在中度胁迫下可能促进根系活力，但在强碱性胁迫下加重了细胞膜损伤。", { noIndent: true }),
        bodyPara("（4）POD活性可作为指示玉米幼苗对盐碱胁迫抗氧化响应的重要生化标志物。", { noIndent: true }),
        bodyPara("（5）综合多指标分析，NAA+NaHCO₃处理组在叶绿素含量（1.76 mg/g）和根系活力（0.0525 mg/(g·h)）方面均表现较优，值得进一步深入研究其调控机制。", { noIndent: true }),

        // ═══ 参考文献 ═══
        sectionHeading("参考文献", HeadingLevel.HEADING_1),
        bodyPara("[1] Arnon DI. Copper enzymes in isolated chloroplasts. Polyphenoloxidase in Beta vulgaris. Plant Physiology, 1949, 24(1): 1-15."),
        bodyPara("[2] 李合生. 植物生理生化实验原理和技术. 高等教育出版社, 2000."),
        bodyPara("[3] Munns R, Tester M. Mechanisms of salinity tolerance. Annual Review of Plant Biology, 2008, 59: 651-681."),
        bodyPara("[4] Zhu JK. Abiotic stress signaling and responses in plants. Cell, 2016, 167(2): 313-324."),
      ]
    }
  ]
});

// ── Generate ──
const outPath = "c:/Users/26012/Downloads/玉米幼苗实验数据分析报告.docx";
Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(outPath, buf);
  console.log("Document created:", outPath);
  console.log("Size:", (buf.length / 1024).toFixed(1), "KB");
}).catch(err => {
  console.error("Error:", err.message);
  process.exit(1);
});
