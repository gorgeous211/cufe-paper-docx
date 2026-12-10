/**
 * 课程论文 Word (.docx) 自动化编译入口脚本（基于 docx-js）
 *
 * 用法:
 *   node src/build_docx.mjs --smoke-test
 *   node src/build_docx.mjs --input paper/draft.md --output paper/final_paper.docx
 */

import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";
import * as yaml from "js-yaml";
import {
  AlignmentType,
  BorderStyle,
  Document,
  ImageRun,
  LineRuleType,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TabStopType,
  TextRun,
  VerticalAlign,
  WidthType,
} from "docx";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const ROOT_DIR = path.resolve(__dirname, "..");
const DEFAULT_COVER_YAML = path.join(ROOT_DIR, "docs", "cover_info.yaml");
const DEFAULT_LOGO_PATH = path.join(ROOT_DIR, "docs", "cufe_logo.png");

// A4 尺寸与《统计研究》版心宽度 (DXA: 1440 = 1 inch)
const PAGE_WIDTH_DXA = 11906;
const PAGE_HEIGHT_DXA = 16838;
const BODY_MARGIN = { top: 1134, right: 1797, bottom: 1134, left: 1797, header: 851, footer: 992 };
const BODY_CONTENT_WIDTH_DXA = PAGE_WIDTH_DXA - BODY_MARGIN.left - BODY_MARGIN.right; // 8312 DXA
const COVER_MARGIN = { top: 1440, right: 1800, bottom: 1440, left: 1800, header: 851, footer: 992 };

// 字号 (half-points: 1pt = 2)
const SZ = {
  ER_HAO: 44,    // 二号 22pt
  SAN_HAO: 32,   // 三号 16pt
  SI_HAO: 28,    // 四号 14pt
  XIAO_SI: 24,   // 小四 12pt
  WU_HAO: 21,    // 五号 10.5pt
  XIAO_WU: 18,   // 小五 9pt
  LIU_HAO: 15,   // 六号 7.5pt
};

function makeFont(eastAsiaFont, latinFont = "Times New Roman") {
  return {
    ascii: latinFont,
    hAnsi: latinFont,
    eastAsia: eastAsiaFont,
    cs: latinFont,
  };
}

function readPngDimensions(buffer) {
  // PNG IHDR starts at byte 16 (width: uint32 BE, height: uint32 BE)
  if (buffer.length < 24 || buffer.toString("ascii", 1, 4) !== "PNG") {
    throw new Error("仅支持 PNG 格式图像文件");
  }
  return {
    width: buffer.readUInt32BE(16),
    height: buffer.readUInt32BE(20),
  };
}

function parseInlineRuns(text, baseStyle) {
  const runs = [];
  const tokenRegex = /(\*\*\*[^*]+\*\*\*|\*\*[^*]+\*\*|\*[^*]+\*)/g;
  let lastIdx = 0;
  let match;
  while ((match = tokenRegex.exec(text)) !== null) {
    if (match.index > lastIdx) {
      runs.push(
        new TextRun({
          text: text.slice(lastIdx, match.index),
          ...baseStyle,
        })
      );
    }
    const token = match[0];
    if (token.startsWith("***")) {
      runs.push(
        new TextRun({
          text: token.slice(3, -3),
          ...baseStyle,
          bold: true,
          italics: true,
        })
      );
    } else if (token.startsWith("**")) {
      runs.push(
        new TextRun({
          text: token.slice(2, -2),
          ...baseStyle,
          bold: true,
        })
      );
    } else {
      runs.push(
        new TextRun({
          text: token.slice(1, -1),
          ...baseStyle,
          italics: true,
        })
      );
    }
    lastIdx = tokenRegex.lastIndex;
  }
  if (lastIdx < text.length) {
    runs.push(
      new TextRun({
        text: text.slice(lastIdx),
        ...baseStyle,
      })
    );
  }
  return runs.length > 0 ? runs : [new TextRun({ text: "", ...baseStyle })];
}

function buildCoverChildren(coverInfo, logoPath) {
  const children = [];
  const removeAttachment = coverInfo.remove_attachment_header !== false;

  if (!removeAttachment) {
    children.push(
      new Paragraph({
        spacing: { line: 480, lineRule: LineRuleType.AUTO },
        children: [
          new TextRun({
            text: "附件:1.《中央财经大学课程论文考核封面》",
            font: makeFont("宋体", "宋体"),
            size: SZ.WU_HAO,
          }),
        ],
      })
    );
  }

  // 校徽上方留白
  children.push(
    new Paragraph({
      spacing: { line: 480, lineRule: LineRuleType.AUTO },
      children: [],
    })
  );

  // 校徽图片：原模板 EMU (4577275 x 1271588) -> 96 DPI 像素 (481 x 133)
  const logoBuffer = fs.readFileSync(logoPath);
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { line: 480, lineRule: LineRuleType.AUTO, after: 240 },
      children: [
        new ImageRun({
          type: "png",
          data: logoBuffer,
          transformation: { width: 481, height: 133 },
        }),
      ],
    })
  );

  const noBorder = {
    top: { style: BorderStyle.NONE, size: 0, color: "auto" },
    bottom: { style: BorderStyle.NONE, size: 0, color: "auto" },
    left: { style: BorderStyle.NONE, size: 0, color: "auto" },
    right: { style: BorderStyle.NONE, size: 0, color: "auto" },
  };
  const bottomLineBorder = {
    top: { style: BorderStyle.NONE, size: 0, color: "auto" },
    bottom: { style: BorderStyle.SINGLE, size: 6, color: "000000" },
    left: { style: BorderStyle.NONE, size: 0, color: "auto" },
    right: { style: BorderStyle.NONE, size: 0, color: "auto" },
  };

  const LABEL_W = 1650;
  const VALUE_W = 4400;
  const TOTAL_W = LABEL_W + VALUE_W; // 6050 DXA，居中于版心

  const makeCoverGroup = (rows) =>
    new Table({
      alignment: AlignmentType.CENTER,
      width: { size: TOTAL_W, type: WidthType.DXA },
      columnWidths: [LABEL_W, VALUE_W],
      borders: {
        top: { style: BorderStyle.NONE, size: 0, color: "auto" },
        bottom: { style: BorderStyle.NONE, size: 0, color: "auto" },
        left: { style: BorderStyle.NONE, size: 0, color: "auto" },
        right: { style: BorderStyle.NONE, size: 0, color: "auto" },
        insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "auto" },
        insideVertical: { style: BorderStyle.NONE, size: 0, color: "auto" },
      },
      rows: rows.map(
        ([label, val]) =>
          new TableRow({
            children: [
              new TableCell({
                width: { size: LABEL_W, type: WidthType.DXA },
                borders: noBorder,
                verticalAlign: VerticalAlign.BOTTOM,
                children: [
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    spacing: { line: 480, lineRule: LineRuleType.AUTO, before: 40, after: 40 },
                    children: [
                      new TextRun({
                        text: label,
                        font: makeFont("楷体", "楷体"),
                        size: SZ.SI_HAO,
                        color: "000000",
                      }),
                    ],
                  }),
                ],
              }),
              new TableCell({
                width: { size: VALUE_W, type: WidthType.DXA },
                borders: bottomLineBorder,
                verticalAlign: VerticalAlign.BOTTOM,
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { line: 480, lineRule: LineRuleType.AUTO, before: 40, after: 40 },
                    children: [
                      new TextRun({
                        text: val ? String(val) : "",
                        font: makeFont("楷体", "Times New Roman"),
                        size: SZ.SI_HAO,
                        color: "000000",
                      }),
                    ],
                  }),
                ],
              }),
            ],
          })
      ),
    });

  const spacerPara = () =>
    new Paragraph({
      spacing: { line: 480, lineRule: LineRuleType.AUTO },
      children: [],
    });

  // 1. 课程信息
  children.push(
    makeCoverGroup([
      ["学年学期：", coverInfo["学年学期"] || ""],
      ["课程名称：", coverInfo["课程名称"] || ""],
      ["课程代码：", coverInfo["课程代码"] || ""],
      ["任课教师：", coverInfo["任课教师"] || ""],
    ])
  );
  children.push(spacerPara());

  // 2. 学生信息
  children.push(
    makeCoverGroup([
      ["姓    名：", coverInfo["姓名"] || ""],
      ["学    号：", coverInfo["学号"] || ""],
      ["班    级：", coverInfo["班级"] || ""],
    ])
  );
  children.push(spacerPara());

  // 3. 评分区域（总分、评分人永久留空，仅保留模板下划线）
  children.push(
    makeCoverGroup([
      ["总    分：", ""],
      ["评 分 人：", ""],
    ])
  );

  return children;
}

function makeBodyParagraph(text, options = {}) {
  const indent = options.indentFirstLine !== undefined ? options.indentFirstLine : 420;
  const font = options.font || makeFont("宋体", "Times New Roman");
  const size = options.size || SZ.WU_HAO;
  return new Paragraph({
    alignment: options.alignment || AlignmentType.BOTH,
    indent: { firstLine: indent },
    spacing: {
      line: options.line || 360,
      lineRule: options.lineRule || LineRuleType.EXACT,
      before: options.before || 0,
      after: options.after || 0,
    },
    keepNext: Boolean(options.keepNext),
    children: parseInlineRuns(text, { font, size, color: "000000" }),
  });
}

function makeEquationBlock(formulaText, eqNumber) {
  const colWidths = [900, BODY_CONTENT_WIDTH_DXA - 1800, 900]; // 900 + 6512 + 900 = 8312
  const noBorder = {
    top: { style: BorderStyle.NONE, size: 0, color: "auto" },
    bottom: { style: BorderStyle.NONE, size: 0, color: "auto" },
    left: { style: BorderStyle.NONE, size: 0, color: "auto" },
    right: { style: BorderStyle.NONE, size: 0, color: "auto" },
  };
  return new Table({
    width: { size: BODY_CONTENT_WIDTH_DXA, type: WidthType.DXA },
    columnWidths: colWidths,
    borders: {
      ...noBorder,
      insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "auto" },
      insideVertical: { style: BorderStyle.NONE, size: 0, color: "auto" },
    },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: colWidths[0], type: WidthType.DXA },
            borders: noBorder,
            children: [new Paragraph({ children: [] })],
          }),
          new TableCell({
            width: { size: colWidths[1], type: WidthType.DXA },
            borders: noBorder,
            verticalAlign: VerticalAlign.CENTER,
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { before: 80, after: 80, line: 360, lineRule: LineRuleType.EXACT },
                children: parseInlineRuns(formulaText, {
                  font: makeFont("宋体", "Times New Roman"),
                  size: SZ.WU_HAO,
                  color: "000000",
                }),
              }),
            ],
          }),
          new TableCell({
            width: { size: colWidths[2], type: WidthType.DXA },
            borders: noBorder,
            verticalAlign: VerticalAlign.CENTER,
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                spacing: { before: 80, after: 80, line: 360, lineRule: LineRuleType.EXACT },
                children: [
                  new TextRun({
                    text: `(${eqNumber})`,
                    font: makeFont("宋体", "Times New Roman"),
                    size: SZ.WU_HAO,
                    color: "000000",
                  }),
                ],
              }),
            ],
          }),
        ],
      }),
    ],
  });
}

function makeThreeLineTable({ tableLabel, title, unit, headers, rows, note }) {
  const elements = [];
  const colCount = headers.length;
  const baseColW = Math.floor(BODY_CONTENT_WIDTH_DXA / colCount);
  const colWidths = headers.map((_, idx) =>
    idx === colCount - 1
      ? BODY_CONTENT_WIDTH_DXA - baseColW * (colCount - 1)
      : baseColW
  );

  // 表标题行：表序左空两格，表题居中，单位右上角右空两格（无“单位”二字）
  const captionFont = makeFont("黑体", "Times New Roman");
  elements.push(
    new Paragraph({
      tabStops: [
        { type: TabStopType.CENTER, position: Math.round(BODY_CONTENT_WIDTH_DXA / 2) },
        { type: TabStopType.RIGHT, position: BODY_CONTENT_WIDTH_DXA - 360 },
      ],
      spacing: { before: 160, after: 60, line: 280, lineRule: LineRuleType.EXACT },
      keepNext: true,
      children: [
        new TextRun({ text: `　　${tableLabel}`, font: captionFont, size: SZ.XIAO_WU, bold: true }),
        new TextRun({ text: `\t${title}`, font: captionFont, size: SZ.XIAO_WU, bold: true }),
        new TextRun({ text: unit ? `\t${unit}` : "", font: captionFont, size: SZ.XIAO_WU }),
      ],
    })
  );

  const thickTop = { style: BorderStyle.SINGLE, size: 12, color: "000000" };
  const thinLine = { style: BorderStyle.SINGLE, size: 4, color: "000000" };
  const noLine = { style: BorderStyle.NONE, size: 0, color: "auto" };

  const allTableRows = [];
  // 表头行
  allTableRows.push(
    new TableRow({
      tableHeader: true,
      children: headers.map((h, cIdx) => {
        return new TableCell({
          width: { size: colWidths[cIdx], type: WidthType.DXA },
          shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
          verticalAlign: VerticalAlign.CENTER,
          borders: {
            top: thickTop,
            bottom: thinLine,
            left: cIdx === 0 ? noLine : thinLine,
            right: cIdx === colCount - 1 ? noLine : thinLine,
          },
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 40, after: 40, line: 260, lineRule: LineRuleType.EXACT },
              children: [
                new TextRun({
                  text: h,
                  font: makeFont("宋体", "Times New Roman"),
                  size: SZ.XIAO_WU,
                  color: "000000",
                }),
              ],
            }),
          ],
        });
      }),
    })
  );

  // 数据行
  rows.forEach((row, rIdx) => {
    const isLast = rIdx === rows.length - 1;
    allTableRows.push(
      new TableRow({
        children: row.map((cellVal, cIdx) => {
          const isNumeric = /^-?\d+(?:\.\d+)?%?$/.test(String(cellVal).trim());
          return new TableCell({
            width: { size: colWidths[cIdx], type: WidthType.DXA },
            shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
            verticalAlign: VerticalAlign.CENTER,
            borders: {
              top: noLine,
              bottom: isLast ? thickTop : noLine,
              left: cIdx === 0 ? noLine : thinLine,
              right: cIdx === colCount - 1 ? noLine : thinLine,
            },
            children: [
              new Paragraph({
                alignment: isNumeric ? AlignmentType.RIGHT : AlignmentType.LEFT,
                spacing: { before: 30, after: 30, line: 260, lineRule: LineRuleType.EXACT },
                children: [
                  new TextRun({
                    text: String(cellVal),
                    font: makeFont("宋体", "Times New Roman"),
                    size: SZ.XIAO_WU,
                    color: "000000",
                  }),
                ],
              }),
            ],
          });
        }),
      })
    );
  });

  elements.push(
    new Table({
      width: { size: BODY_CONTENT_WIDTH_DXA, type: WidthType.DXA },
      columnWidths: colWidths,
      rows: allTableRows,
    })
  );

  if (note) {
    elements.push(
      new Paragraph({
        spacing: { before: 60, after: 140, line: 240, lineRule: LineRuleType.EXACT },
        children: [
          new TextRun({
            text: note,
            font: makeFont("宋体", "Times New Roman"),
            size: SZ.LIU_HAO,
            color: "000000",
          }),
        ],
      })
    );
  }
  return elements;
}

function makeFigureBlock(imgRelPath, captionText, widthCm = 12.0) {
  const fullPath = path.isAbsolute(imgRelPath)
    ? imgRelPath
    : path.join(ROOT_DIR, imgRelPath);
  const buf = fs.readFileSync(fullPath);
  const { width: pxW, height: pxH } = readPngDimensions(buf);
  const targetWidthPx = Math.round((widthCm / 2.54) * 96);
  const targetHeightPx = Math.round((pxH / pxW) * targetWidthPx);

  const elements = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 140, after: 60 },
      keepNext: true,
      children: [
        new ImageRun({
          type: "png",
          data: buf,
          transformation: { width: targetWidthPx, height: targetHeightPx },
        }),
      ],
    }),
  ];
  if (captionText) {
    elements.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 140, line: 260, lineRule: LineRuleType.EXACT },
        children: [
          new TextRun({
            text: captionText,
            font: makeFont("黑体", "Times New Roman"),
            size: SZ.XIAO_WU,
            color: "000000",
          }),
        ],
      })
    );
  }
  return elements;
}

function makeReferenceParagraph(refLine) {
  const isEnglish = /^[A-Za-z\[]/.test(refLine.replace(/^\[\d+\]\s*/, ""));
  return new Paragraph({
    indent: { left: 300, hanging: 300 },
    spacing: { before: 30, after: 30, line: 260, lineRule: LineRuleType.EXACT },
    children: [
      new TextRun({
        text: refLine,
        font: isEnglish ? makeFont("Times New Roman", "Times New Roman") : makeFont("仿宋", "Times New Roman"),
        size: SZ.LIU_HAO,
        color: "000000",
      }),
    ],
  });
}

function buildSmokeBodyChildren() {
  const children = [];

  // 中文题名（二号宋体居中，副标题破折号）
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 120, after: 120, line: 520, lineRule: LineRuleType.AUTO },
      children: [
        new TextRun({
          text: "《统计研究》体例课程论文自动化排版测试样张——通用模板示例",
          font: makeFont("宋体", "Times New Roman"),
          size: SZ.ER_HAO,
          bold: true,
        }),
      ],
    })
  );

  // 中文内容提要（300~500字，五号仿宋，严禁 ①②③）
  children.push(
    makeBodyParagraph(
      "**内容提要：**本文用于验证《统计研究》课程论文通用工程模板的自动排版与样式一致性。在模板设计中，围绕实证研究的标准化流程，整合了样本清洗、统计建模、规范制图、自动质检与文档编译五个核心环节。测试结果显示，本编译脚本能够准确还原二号宋体中文题名、五号仿宋内容提要与关键词、四号仿宋居中一级标题、小四号黑体二级标题、右对齐编号公式、三线表题与右上角计量单位以及中前英后六号参考文献格式。基于上述工程配置，作者可将全部精力聚焦于数据实证与学术分析，由自动化工具链保障版式与数据引用零差错。受限于单次样张规模，实际正文中的复杂矩阵推导与多组实证表格将在正式撰写阶段结合真实计算结果进一步展开。",
      { font: makeFont("仿宋", "Times New Roman"), indentFirstLine: 420, after: 60 }
    )
  );
  children.push(
    makeBodyParagraph("**关键词：**课程论文模板；自动化排版；三线表；实证规范", {
      font: makeFont("仿宋", "Times New Roman"),
      indentFirstLine: 420,
      after: 180,
    })
  );

  // 英文题名（二号 Times New Roman 居中，副标题冒号后首字母大写）
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 120, after: 120, line: 520, lineRule: LineRuleType.AUTO },
      children: [
        new TextRun({
          text: "Automated Typesetting Test Sample for Course Papers: A Reusable Workflow Template",
          font: makeFont("Times New Roman", "Times New Roman"),
          size: SZ.ER_HAO,
          bold: true,
        }),
      ],
    })
  );

  // 英文摘要（五号 Times New Roman，无 JEL 分类号）
  children.push(
    makeBodyParagraph(
      "**Abstract:** This document serves as a smoke-test sample for the reusable course paper workflow template following the formatting guidelines of Statistical Research. It verifies cover page rendering, bilingual titles and abstracts, multi-level headings, numbered equations, three-line tables, and bibliography formatting.",
      { font: makeFont("Times New Roman", "Times New Roman"), indentFirstLine: 420, after: 60 }
    )
  );
  children.push(
    makeBodyParagraph(
      "**Key words:** Course Paper Template; Automated Typesetting; Three-Line Table; Empirical Workflow",
      { font: makeFont("Times New Roman", "Times New Roman"), indentFirstLine: 420, after: 240 }
    )
  );

  // 一级标题（四号仿宋居中）
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 200, after: 120, line: 360, lineRule: LineRuleType.EXACT },
      keepNext: true,
      children: [
        new TextRun({
          text: "一、引言与版式测试说明",
          font: makeFont("仿宋", "Times New Roman"),
          size: SZ.SI_HAO,
        }),
      ],
    })
  );

  // 二级标题（小四黑体前空两格独占一行）
  children.push(
    new Paragraph({
      indent: { firstLine: 480 },
      spacing: { before: 120, after: 60, line: 360, lineRule: LineRuleType.EXACT },
      keepNext: true,
      children: [
        new TextRun({
          text: "（一）核心元素渲染验证",
          font: makeFont("黑体", "Times New Roman"),
          size: SZ.XIAO_SI,
        }),
      ],
    })
  );

  // 三级标题（五号宋体前空两格后加句号）
  children.push(
    makeBodyParagraph("1. 公式与三线表测试。", { indentFirstLine: 420, keepNext: true })
  );

  // 四级标题（五号宋体与正文连排）
  children.push(
    makeBodyParagraph(
      "（1）示例表达式与数据表。依据马彪等（2021）与Zhang等（2008）的实证规范，设观测样本的标准化矩阵为 ***Z***，样本均值向量如式（1）所示："
    )
  );

  // 公式块（右对齐编号）
  children.push(makeEquationBlock("***μ*** = (1 / *n*) ***Z***ᵀ **1**", 1));

  // 其中顶格
  children.push(
    makeBodyParagraph("其中，***μ*** 为样本均值向量，*n* 为有效样本量，***Z*** 为标准化后的数据矩阵。", {
      indentFirstLine: 0,
      before: 40,
      after: 100,
    })
  );

  // 示例三线表
  children.push(
    ...makeThreeLineTable({
      tableLabel: "表1",
      title: "2020—2024年模板测试示例数据汇总（冒烟测试）",
      unit: "（%）",
      headers: ["分组类别", "指标均值", "标准差", "最小值", "最大值"],
      rows: [
        ["样本组A", "6.12", "1.35", "2.42", "9.84"],
        ["样本组B", "4.85", "1.18", "1.96", "7.61"],
        ["样本组C", "3.14", "0.97", "0.51", "5.38"],
      ],
      note: "注：本表仅用于工程模板冒烟测试，非实证结果。",
    })
  );

  // 示例插图
  const smokeImg = path.join(ROOT_DIR, "outputs", "figures", "_smoke_test.png");
  if (fs.existsSync(smokeImg)) {
    children.push(...makeFigureBlock(smokeImg, "图1  《统计研究》绘图规范冒烟测试示例图", 12.0));
  }

  // 参考文献（中前英后，六号仿宋/TNR）
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 200, after: 100, line: 360, lineRule: LineRuleType.EXACT },
      keepNext: true,
      children: [
        new TextRun({
          text: "参考文献",
          font: makeFont("仿宋", "Times New Roman"),
          size: SZ.SI_HAO,
        }),
      ],
    })
  );
  children.push(
    makeReferenceParagraph("马彪，彭超，薛岩，等．农产品电商会影响我国家庭农场的收入吗?[J]．统计研究，2021，38(9):101-113．")
  );
  children.push(
    makeReferenceParagraph("Zhang J, Han J, Liu P W, et al. Trends in the Gender Earnings Differential in Urban China, 1988—2004[J]. ILR Review, 2008, 61(2):224-243.")
  );

  return children;
}

function parseTableCaptionLine(line) {
  const cleaned = line.replace(/^\*\*|\*\*$/g, "").trim();
  const m = cleaned.match(/^(表\s*\d+)\s+(.+?)(?:\s+([（(][^（）()]{1,20}[)）]))?$/);
  if (!m) return null;
  return {
    tableLabel: m[1].replace(/\s+/g, ""),
    title: m[2].trim(),
    unit: m[3] ? m[3].trim() : "",
  };
}

function compileMarkdownDraft(draftPath) {
  const raw = fs.readFileSync(draftPath, "utf-8");
  const lines = raw.split(/\r?\n/);
  const children = [];
  let inRefSection = false;
  let eqCounter = 0;
  let pendingTableMeta = null;

  let i = 0;
  while (i < lines.length) {
    const line = lines[i].trim();
    if (!line) {
      i++;
      continue;
    }

    // 表题行前置检测（如：表1  样本描述性统计  （%））
    const captionMeta = parseTableCaptionLine(line);
    if (captionMeta) {
      let nextIdx = i + 1;
      while (nextIdx < lines.length && !lines[nextIdx].trim()) {
        nextIdx++;
      }
      if (
        nextIdx + 1 < lines.length &&
        lines[nextIdx].trim().startsWith("|") &&
        lines[nextIdx + 1].trim().startsWith("|")
      ) {
        pendingTableMeta = captionMeta;
        i = nextIdx;
        continue;
      }
    }

    // Markdown 图片: ![caption](path)
    const imgMatch = line.match(/^!\[([^\]]*)\]\(([^)]+)\)$/);
    if (imgMatch) {
      children.push(...makeFigureBlock(imgMatch[2].trim(), imgMatch[1].trim(), 12.0));
      i++;
      continue;
    }

    // 公式块: $$ formula $$ 或 $$ formula \tag{1} $$
    if (line.startsWith("$$") && line.endsWith("$$")) {
      eqCounter++;
      let eqBody = line.slice(2, -2).trim();
      const tagMatch = eqBody.match(/\\tag\{(\d+)\}/);
      const eqNo = tagMatch ? tagMatch[1] : String(eqCounter);
      eqBody = eqBody.replace(/\\tag\{\d+\}/, "").trim();
      children.push(makeEquationBlock(eqBody, eqNo));
      i++;
      continue;
    }

    // 标题解析
    if (line.startsWith("# ")) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 120, after: 120, line: 520, lineRule: LineRuleType.AUTO },
          children: [
            new TextRun({
              text: line.slice(2).trim(),
              font: makeFont("宋体", "Times New Roman"),
              size: SZ.ER_HAO,
              bold: true,
            }),
          ],
        })
      );
      i++;
      continue;
    }

    if (line.startsWith("## ")) {
      const heading = line.slice(3).trim();
      if (heading === "参考文献") {
        inRefSection = true;
      }
      if (/^[A-Za-z0-9]/.test(heading)) {
        children.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 120, after: 120, line: 520, lineRule: LineRuleType.AUTO },
            children: [
              new TextRun({
                text: heading,
                font: makeFont("Times New Roman", "Times New Roman"),
                size: SZ.ER_HAO,
                bold: true,
              }),
            ],
          })
        );
      } else {
        children.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 200, after: 120, line: 360, lineRule: LineRuleType.EXACT },
            keepNext: true,
            children: [
              new TextRun({
                text: heading,
                font: makeFont("仿宋", "Times New Roman"),
                size: SZ.SI_HAO,
              }),
            ],
          })
        );
      }
      i++;
      continue;
    }

    if (line.startsWith("### ")) {
      children.push(
        new Paragraph({
          indent: { firstLine: 480 },
          spacing: { before: 120, after: 60, line: 360, lineRule: LineRuleType.EXACT },
          keepNext: true,
          children: [
            new TextRun({
              text: line.slice(4).trim(),
              font: makeFont("黑体", "Times New Roman"),
              size: SZ.XIAO_SI,
            }),
          ],
        })
      );
      i++;
      continue;
    }

    if (line.startsWith("#### ")) {
      children.push(makeBodyParagraph(line.slice(5).trim(), { indentFirstLine: 420, keepNext: true }));
      i++;
      continue;
    }

    // Markdown 三线表检测（可选前导表题行）
    if (line.startsWith("|") && i + 1 < lines.length && lines[i + 1].trim().startsWith("|")) {
      const headers = line.split("|").slice(1, -1).map((s) => s.trim());
      i += 2; // 跳过分隔行
      const rows = [];
      while (i < lines.length && lines[i].trim().startsWith("|")) {
        rows.push(lines[i].trim().split("|").slice(1, -1).map((s) => s.trim()));
        i++;
      }
      let note = "";
      if (i < lines.length && /^(?:注|资料来源)[：:]/.test(lines[i].trim())) {
        note = lines[i].trim();
        i++;
      }
      const tableMeta = pendingTableMeta || { tableLabel: "表", title: "", unit: "" };
      pendingTableMeta = null;
      children.push(
        ...makeThreeLineTable({
          tableLabel: tableMeta.tableLabel,
          title: tableMeta.title,
          unit: tableMeta.unit,
          headers,
          rows,
          note,
        })
      );
      continue;
    }

    if (inRefSection) {
      children.push(makeReferenceParagraph(line));
      i++;
      continue;
    }

    if (line.startsWith("其中，")) {
      children.push(makeBodyParagraph(line, { indentFirstLine: 0 }));
      i++;
      continue;
    }

    if (/^(?:\*\*)?(?:内容提要|关键词)/.test(line)) {
      children.push(
        makeBodyParagraph(line, { font: makeFont("仿宋", "Times New Roman"), indentFirstLine: 420 })
      );
      i++;
      continue;
    }

    if (/^(?:\*\*)?(?:Abstract|Key words)/.test(line)) {
      children.push(
        makeBodyParagraph(line, { font: makeFont("Times New Roman", "Times New Roman"), indentFirstLine: 420 })
      );
      i++;
      continue;
    }

    children.push(makeBodyParagraph(line));
    i++;
  }

  return children;
}

async function main() {
  const args = process.argv.slice(2);
  const isSmokeTest = args.includes("--smoke-test");

  const getArgVal = (flag, fallback) => {
    const idx = args.indexOf(flag);
    return idx !== -1 && idx + 1 < args.length ? args[idx + 1] : fallback;
  };

  const coverYamlPath = getArgVal("--cover", DEFAULT_COVER_YAML);
  const inputPath = getArgVal("--input", path.join(ROOT_DIR, "paper", "draft.md"));
  const outputPath = isSmokeTest
    ? path.join(ROOT_DIR, "paper", "_smoke_test.docx")
    : getArgVal("--output", path.join(ROOT_DIR, "paper", "final_paper.docx"));

  const coverInfo = yaml.load(fs.readFileSync(coverYamlPath, "utf-8")) || {};
  const coverChildren = buildCoverChildren(coverInfo, DEFAULT_LOGO_PATH);
  const bodyChildren = isSmokeTest
    ? buildSmokeBodyChildren()
    : compileMarkdownDraft(inputPath);

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: { width: PAGE_WIDTH_DXA, height: PAGE_HEIGHT_DXA },
            margin: COVER_MARGIN,
          },
        },
        children: coverChildren,
      },
      {
        properties: {
          page: {
            size: { width: PAGE_WIDTH_DXA, height: PAGE_HEIGHT_DXA },
            margin: BODY_MARGIN,
          },
        },
        children: bodyChildren,
      },
    ],
  });

  const buffer = await Packer.toBuffer(doc);
  fs.mkdirSync(path.dirname(outputPath), { recursive: true });
  fs.writeFileSync(outputPath, buffer);
  console.log(`Generated DOCX: ${outputPath}`);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
