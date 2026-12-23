/**
 * 课程论文 Word (.docx) 自动化编译入口脚本（基于 docx-js）
 *
 * 用法:
 *   node src/build_docx.mjs --smoke-test
 *   node src/build_docx.mjs --input paper/draft.md --output paper/final_paper.docx
 *   可选参数:
 *     --no-toc       不生成目录页（默认在英文摘要后生成目录页）
 *     --cover <path> 指定封面信息 YAML（默认 docs/cover_info.yaml）
 *   说明: 每次编译都会在正文前自动生成封面页（封面为模板固定输出，不提供开关）。
 */

import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";
import * as yaml from "js-yaml";
import {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  HeadingLevel,
  ImageRun,
  LineRuleType,
  NumberFormat,
  Packer,
  PageBreak,
  PageNumber,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableOfContents,
  TableRow,
  TabStopType,
  TextRun,
  VerticalAlign,
  WidthType,
} from "docx";
import { Math as DocxMath, latexToMath } from "docx/math";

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
  const width = buffer.readUInt32BE(16);
  const height = buffer.readUInt32BE(20);
  let dpiX = 300;
  let dpiY = 300;

  // Scan PNG chunks for pHYs (pixels per unit, unit === 1 means meter)
  let offset = 8;
  while (offset + 12 <= buffer.length) {
    const chunkLen = buffer.readUInt32BE(offset);
    const chunkType = buffer.toString("ascii", offset + 4, offset + 8);
    if (chunkType === "pHYs" && chunkLen === 9 && offset + 17 <= buffer.length) {
      const ppuX = buffer.readUInt32BE(offset + 8);
      const ppuY = buffer.readUInt32BE(offset + 12);
      const unit = buffer.readUInt8(offset + 16);
      if (unit === 1 && ppuX > 0 && ppuY > 0) {
        dpiX = ppuX * 0.0254;
        dpiY = ppuY * 0.0254;
      }
      break;
    }
    if (chunkType === "IEND") break;
    offset += 12 + chunkLen;
  }

  return { width, height, dpiX, dpiY };
}

// 将 LaTeX 公式转换为 Word 原生公式（OMML）。解析失败时回退为普通文本，避免中断构建。
function makeMathOrText(latex, baseStyle) {
  try {
    return new DocxMath({ children: latexToMath(latex) });
  } catch (err) {
    console.warn(`公式解析失败，已回退为文本：${latex}`);
    return new TextRun({ text: latex, ...baseStyle });
  }
}

function parseInlineRuns(text, baseStyle) {
  const runs = [];
  const mathSplitRegex = /(\$[^$\n]+\$)/g;
  const segments = text.split(mathSplitRegex);
  for (const seg of segments) {
    if (!seg) continue;
    if (seg.startsWith("$") && seg.endsWith("$") && seg.length > 2) {
      runs.push(makeMathOrText(seg.slice(1, -1), baseStyle));
      continue;
    }
    const tokenRegex = /(\*\*\*[^*]+\*\*\*|\*\*[^*]+\*\*|\*[^*]+\*)/g;
    let lastIdx = 0;
    let match;
    while ((match = tokenRegex.exec(seg)) !== null) {
      if (match.index > lastIdx) {
        runs.push(
          new TextRun({
            text: seg.slice(lastIdx, match.index),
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
    if (lastIdx < seg.length) {
      runs.push(
        new TextRun({
          text: seg.slice(lastIdx),
          ...baseStyle,
        })
      );
    }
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

  const LABEL_W = 1650;
  const VALUE_W = 4400;
  const TOTAL_W = LABEL_W + VALUE_W; // 6050 DXA，居中于版心

  // 封面填写区下划线：与 docs/cover_template.docx 一致，使用 31 个下划线字符，
  // 而不是单元格底边框——文字下划线始终贴合字段文字基线，避免出现下划线下沉错位。
  // 字段留空时输出整段下划线；已填写时在文字后补足下划线，保持各字段等宽。
  const makeCoverFill = (val) => {
    const str = val === undefined || val === null ? "" : String(val).trim();
    if (!str) return "_".repeat(31);
    const units = Array.from(str).reduce(
      (n, ch) => n + (/[\u3000-\u9fff\uff00-\uffef]/.test(ch) ? 2 : 1),
      0
    );
    return str + "_".repeat(Math.max(3, 31 - units));
  };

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
                margins: { top: 0, bottom: 0, left: 0, right: 0 },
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
                borders: noBorder,
                margins: { top: 0, bottom: 0, left: 0, right: 0 },
                verticalAlign: VerticalAlign.BOTTOM,
                children: [
                  new Paragraph({
                    alignment: AlignmentType.LEFT,
                    spacing: { line: 480, lineRule: LineRuleType.AUTO, before: 40, after: 40 },
                    children: [
                      new TextRun({
                        text: makeCoverFill(val),
                        font: makeFont("楷体", "楷体"),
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

const GREEK_LATEX_MAP = {
  "\\alpha": "α",
  "\\beta": "β",
  "\\gamma": "γ",
  "\\delta": "δ",
  "\\varepsilon": "ε",
  "\\epsilon": "ε",
  "\\theta": "θ",
  "\\varphi": "φ",
  "\\phi": "φ",
  "\\mu": "μ",
  "\\lambda": "λ",
  "\\Lambda": "Λ",
  "\\chi": "χ",
  "\\rho": "ρ",
  "\\sigma": "σ",
  "\\Sigma": "Σ",
};

function replaceLatexMacros(str) {
  let out = str
    .replace(/\\left\s*([\[({|])/g, "$1")
    .replace(/\\right\s*([\])}|])/g, "$1")
    .replace(/\\ln\b/g, "ln")
    .replace(/\\times\b/g, "×")
    .replace(/\\cdot\b/g, "·")
    .replace(/\\frac\{([^{}]+)\}\{([^{}]+)\}/g, "$1 / ($2)")
    .replace(/\s-\s/g, " − ");
  for (const [macro, ch] of Object.entries(GREEK_LATEX_MAP)) {
    out = out.replace(new RegExp(macro.replace("\\", "\\\\") + "(?![A-Za-z])", "g"), ch);
  }
  return out;
}

function parseLatexEquationRuns(formulaText, baseStyle) {
  if (!/[\\_{}^]/.test(formulaText)) {
    return parseInlineRuns(formulaText, baseStyle);
  }
  const s = replaceLatexMacros(formulaText);
  const runs = [];
  let i = 0;

  const readGroup = () => {
    if (s[i] !== "{") {
      const ch = s[i] || "";
      i++;
      return ch;
    }
    i++; // skip '{'
    let depth = 1;
    let buf = "";
    while (i < s.length && depth > 0) {
      if (s[i] === "{") depth++;
      else if (s[i] === "}") {
        depth--;
        if (depth === 0) {
          i++;
          break;
        }
      }
      buf += s[i];
      i++;
    }
    return buf;
  };

  while (i < s.length) {
    if (s.startsWith("\\boldsymbol", i)) {
      i += 11;
      const inner = readGroup().trim();
      runs.push(new TextRun({ text: inner, ...baseStyle, bold: true, italics: true }));
    } else if (s.startsWith("\\mathbf", i)) {
      i += 7;
      const inner = readGroup().trim();
      runs.push(new TextRun({ text: inner, ...baseStyle, bold: true, italics: false }));
    } else if (s.startsWith("\\mathit", i)) {
      i += 7;
      const inner = readGroup().trim();
      runs.push(new TextRun({ text: inner, ...baseStyle, italics: true }));
    } else if (s.startsWith("\\text", i) || s.startsWith("\\mathsf", i)) {
      i += s.startsWith("\\mathsf", i) ? 7 : 5;
      const inner = readGroup();
      runs.push(new TextRun({ text: inner, ...baseStyle, italics: false }));
    } else if (s[i] === "_" || s[i] === "^") {
      const isSub = s[i] === "_";
      i++;
      let inner = readGroup().trim();
      let isUpright = false;
      if (inner.startsWith("\\text") || inner.startsWith("\\mathsf")) {
        inner = inner.replace(/^\\(?:text|mathsf)\{([^{}]+)\}$/, "$1");
        isUpright = true;
      }
      const hasLetters = /[A-Za-zα-ωΑ-Ω]/.test(inner);
      runs.push(
        new TextRun({
          text: inner,
          ...baseStyle,
          subScript: isSub,
          superScript: !isSub,
          italics: !isUpright && hasLetters,
        })
      );
    } else if (s[i] === "l" && s[i + 1] === "n" && (i + 2 >= s.length || !/[A-Za-z]/.test(s[i + 2]))) {
      runs.push(new TextRun({ text: "ln", ...baseStyle, italics: false }));
      i += 2;
    } else if (/[A-Za-zα-ω]/.test(s[i])) {
      runs.push(new TextRun({ text: s[i], ...baseStyle, italics: true }));
      i++;
    } else {
      let j = i + 1;
      while (j < s.length && !/[\\_{}^A-Za-zα-ω]/.test(s[j])) j++;
      runs.push(new TextRun({ text: s.slice(i, j), ...baseStyle, italics: false }));
      i = j;
    }
  }
  return runs.length > 0 ? runs : [new TextRun({ text: "", ...baseStyle })];
}

function makeEquationBlock(latex, eqNumber) {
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
                spacing: { before: 80, after: 80, line: 360, lineRule: LineRuleType.AUTO },
                children: [makeMathOrText(latex, {
                  font: makeFont("宋体", "Times New Roman"),
                  size: SZ.WU_HAO,
                  color: "000000",
                })],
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
                spacing: { before: 80, after: 80, line: 360, lineRule: LineRuleType.AUTO },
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

  // 表标题行：表序左空两格（段落缩进，不插入全角空格字符），表题居中，单位右上角右空两格（无“单位”二字）
  const captionFont = makeFont("黑体", "Times New Roman");
  elements.push(
    new Paragraph({
      indent: { left: 360 },
      tabStops: [
        { type: TabStopType.CENTER, position: Math.round(BODY_CONTENT_WIDTH_DXA / 2) },
        { type: TabStopType.RIGHT, position: BODY_CONTENT_WIDTH_DXA - 360 },
      ],
      spacing: { before: 160, after: 60, line: 280, lineRule: LineRuleType.EXACT },
      keepNext: true,
      children: [
        new TextRun({ text: tableLabel, font: captionFont, size: SZ.XIAO_WU, bold: true }),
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

function makeFigureBlock(imgRelPath, captionText, maxWidthCm = 14.0) {
  const fullPath = path.isAbsolute(imgRelPath)
    ? imgRelPath
    : path.join(ROOT_DIR, imgRelPath);
  const buf = fs.readFileSync(fullPath);
  const { width: pxW, height: pxH, dpiX, dpiY } = readPngDimensions(buf);
  const naturalWidthCm = (pxW / dpiX) * 2.54;
  const naturalHeightCm = (pxH / dpiY) * 2.54;
  const scale = naturalWidthCm > maxWidthCm ? maxWidthCm / naturalWidthCm : 1.0;
  const targetWidthPx = Math.round(((naturalWidthCm * scale) / 2.54) * 96);
  const targetHeightPx = Math.round(((naturalHeightCm * scale) / 2.54) * 96);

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

function makeReferenceParagraph(refLine, refIndex) {
  const stripped = refLine.replace(/^(?:\[\d+\]|\d+[.．、])\s*/, "").trim();
  const numberedLine = refIndex ? `[${refIndex}] ${stripped}` : refLine;
  const isEnglish = /^[A-Za-z]/.test(stripped);
  return new Paragraph({
    indent: { left: 300, hanging: 300 },
    spacing: { before: 30, after: 30, line: 260, lineRule: LineRuleType.EXACT },
    children: [
      new TextRun({
        text: numberedLine,
        font: isEnglish ? makeFont("Times New Roman", "Times New Roman") : makeFont("仿宋", "Times New Roman"),
        size: SZ.LIU_HAO,
        color: "000000",
      }),
    ],
  });
}

function makeTitleParagraph(text, isEnglish = false) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 120, after: 120, line: 240, lineRule: LineRuleType.AUTO },
    children: [
      new TextRun({
        text,
        font: isEnglish
          ? makeFont("Times New Roman", "Times New Roman")
          : makeFont("宋体", "Times New Roman"),
        size: SZ.ER_HAO,
        bold: true,
        color: "000000",
      }),
    ],
  });
}

function makeHeading1Paragraph(text, options = {}) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 120, line: 360, lineRule: LineRuleType.EXACT },
    keepNext: true,
    pageBreakBefore: Boolean(options.pageBreakBefore),
    children: [
      new TextRun({
        text,
        font: makeFont("仿宋", "Times New Roman"),
        size: SZ.SI_HAO,
        bold: false,
        color: "000000",
      }),
    ],
  });
}

function makeHeading2Paragraph(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    indent: { firstLine: 480 },
    spacing: { before: 120, after: 60, line: 360, lineRule: LineRuleType.EXACT },
    keepNext: true,
    children: [
      new TextRun({
        text,
        font: makeFont("黑体", "Times New Roman"),
        size: SZ.XIAO_SI,
        bold: false,
        color: "000000",
      }),
    ],
  });
}

function buildTocChildren() {
  return [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 120, after: 240, line: 360, lineRule: LineRuleType.EXACT },
      keepNext: true,
      children: [
        new TextRun({
          text: "目    录",
          font: makeFont("仿宋", "Times New Roman"),
          size: SZ.SAN_HAO,
          bold: true,
          color: "000000",
        }),
      ],
    }),
    new TableOfContents("目录", {
      hyperlink: true,
      headingStyleRange: "1-2",
    }),
  ];
}

function buildBodyFooter() {
  return {
    default: new Footer({
      children: [
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({
              children: [PageNumber.CURRENT],
              font: makeFont("宋体", "Times New Roman"),
              size: SZ.XIAO_WU,
              color: "000000",
            }),
          ],
        }),
      ],
    }),
  };
}

function buildSmokeBodyChildren(includeToc = true) {
  const frontChildren = [];
  const bodyChildren = [];

  // 中文题名（二号宋体居中，单倍行距，副标题破折号）
  frontChildren.push(
    makeTitleParagraph("《统计研究》体例课程论文自动化排版测试样张——通用模板示例", false)
  );

  // 中文内容提要（300~500字，五号仿宋，严禁 ①②③）
  frontChildren.push(
    makeBodyParagraph(
      "**内容提要：**本文用于验证《统计研究》课程论文通用工程模板的自动排版与样式一致性。在模板设计中，围绕实证研究的标准化流程，整合了样本清洗、统计建模、规范制图、自动质检与文档编译五个核心环节。测试结果显示，本编译脚本能够准确还原二号宋体单倍行距中文题名、五号仿宋内容提要与关键词、四号仿宋居中一级标题、小四号黑体二级标题、右对齐编号公式、三线表题与右上角计量单位以及独立成页并带编号的参考文献格式。基于上述工程配置，作者可将全部精力聚焦于数据实证与学术分析，由自动化工具链保障版式与数据引用零差错。受限于单次样张规模，实际正文中的复杂矩阵推导与多组实证表格将在正式撰写阶段结合真实计算结果进一步展开。",
      { font: makeFont("仿宋", "Times New Roman"), indentFirstLine: 420 }
    )
  );
  frontChildren.push(
    makeBodyParagraph("**关键词：**课程论文模板；自动化排版；三线表；实证规范", {
      font: makeFont("仿宋", "Times New Roman"),
      indentFirstLine: 420,
    })
  );

  // 中文摘要单独一页
  frontChildren.push(new Paragraph({ children: [new PageBreak()] }));

  // 英文题名（二号 Times New Roman 居中，单倍行距，副标题冒号后首字母大写）
  frontChildren.push(
    makeTitleParagraph(
      "Automated Typesetting Test Sample for Course Papers: A Reusable Workflow Template",
      true
    )
  );

  // 英文摘要（五号 Times New Roman，无 JEL 分类号）
  frontChildren.push(
    makeBodyParagraph(
      "**Abstract:** This document serves as a smoke-test sample for the reusable course paper workflow template following the formatting guidelines of Statistical Research. It verifies bilingual titles and abstracts on separate pages, table of contents, multi-level headings, numbered equations, three-line tables, and numbered bibliography formatting.",
      { font: makeFont("Times New Roman", "Times New Roman"), indentFirstLine: 420 }
    )
  );
  frontChildren.push(
    makeBodyParagraph(
      "**Key words:** Course Paper Template; Automated Typesetting; Three-Line Table; Empirical Workflow",
      { font: makeFont("Times New Roman", "Times New Roman"), indentFirstLine: 420 }
    )
  );

  if (includeToc) {
    frontChildren.push(new Paragraph({ children: [new PageBreak()] }));
    frontChildren.push(...buildTocChildren());
  }

  // 一级标题（四号仿宋居中）
  bodyChildren.push(makeHeading1Paragraph("一、引言与版式测试说明"));

  // 二级标题（小四黑体前空两格独占一行）
  bodyChildren.push(makeHeading2Paragraph("（一）核心元素渲染验证"));

  // 三级标题（五号宋体前空两格后加句号）
  bodyChildren.push(
    makeBodyParagraph("1. 公式与三线表测试。", { indentFirstLine: 420, keepNext: true })
  );

  // 四级标题（五号宋体与正文连排）
  bodyChildren.push(
    makeBodyParagraph(
      "（1）示例表达式与数据表。依据马彪等（2021）与Zhang等（2008）的实证规范，设观测样本的标准化矩阵为 ***Z***，样本均值向量如式（1）所示："
    )
  );

  // 公式块（右对齐编号）
  bodyChildren.push(
    makeEquationBlock("\\boldsymbol{\\mu} = \\frac{1}{n}\\boldsymbol{Z}^{\\mathsf{T}}\\mathbf{1}", 1)
  );

  // 其中顶格
  bodyChildren.push(
    makeBodyParagraph("其中，***μ*** 为样本均值向量，*n* 为有效样本量，***Z*** 为标准化后的数据矩阵。", {
      indentFirstLine: 0,
      before: 40,
      after: 100,
    })
  );

  // 示例三线表
  bodyChildren.push(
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
    bodyChildren.push(...makeFigureBlock(smokeImg, "图1  《统计研究》绘图规范冒烟测试示例图"));
  }

  // 参考文献（单独一页，带 [1] 编号，中前英后，六号仿宋/TNR）
  bodyChildren.push(makeHeading1Paragraph("参考文献", { pageBreakBefore: true }));
  bodyChildren.push(
    makeReferenceParagraph(
      "[1] 马彪，彭超，薛岩，等．农产品电商会影响我国家庭农场的收入吗?[J]．统计研究，2021，38(9):101-113．",
      1
    )
  );
  bodyChildren.push(
    makeReferenceParagraph(
      "[2] Zhang J, Han J, Liu P W, et al. Trends in the Gender Earnings Differential in Urban China, 1988—2004[J]. ILR Review, 2008, 61(2):224-243.",
      2
    )
  );

  return { frontChildren, bodyChildren };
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

function compileMarkdownDraft(draftPath, includeToc = true) {
  const raw = fs.readFileSync(draftPath, "utf-8");
  const lines = raw.split(/\r?\n/);
  const frontChildren = [];
  const bodyChildren = [];
  let inFrontMatter = true;
  let inRefSection = false;
  let eqCounter = 0;
  let refCounter = 0;
  let pendingTableMeta = null;

  const targetChildren = () => (inFrontMatter ? frontChildren : bodyChildren);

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
      targetChildren().push(...makeFigureBlock(imgMatch[2].trim(), imgMatch[1].trim()));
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
      targetChildren().push(makeEquationBlock(eqBody, eqNo));
      i++;
      continue;
    }

    // 标题解析
    if (line.startsWith("# ")) {
      frontChildren.push(makeTitleParagraph(line.slice(2).trim(), false));
      i++;
      continue;
    }

    if (line.startsWith("## ")) {
      const heading = line.slice(3).trim();
      if (/^[A-Za-z0-9]/.test(heading)) {
        // 英文题名前先分页，保证中文摘要单独一页
        if (frontChildren.length > 0) {
          frontChildren.push(new Paragraph({ children: [new PageBreak()] }));
        }
        frontChildren.push(makeTitleParagraph(heading, true));
      } else {
        inFrontMatter = false;
        const isRefs = heading === "参考文献";
        if (isRefs) {
          inRefSection = true;
        }
        bodyChildren.push(makeHeading1Paragraph(heading, { pageBreakBefore: isRefs }));
      }
      i++;
      continue;
    }

    if (line.startsWith("### ")) {
      inFrontMatter = false;
      bodyChildren.push(makeHeading2Paragraph(line.slice(4).trim()));
      i++;
      continue;
    }

    if (line.startsWith("#### ")) {
      inFrontMatter = false;
      bodyChildren.push(makeBodyParagraph(line.slice(5).trim(), { indentFirstLine: 420, keepNext: true }));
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
      targetChildren().push(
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
      refCounter++;
      bodyChildren.push(makeReferenceParagraph(line, refCounter));
      i++;
      continue;
    }

    if (line.startsWith("其中，")) {
      targetChildren().push(makeBodyParagraph(line, { indentFirstLine: 0 }));
      i++;
      continue;
    }

    if (/^(?:\*\*)?(?:内容提要|关键词)/.test(line)) {
      frontChildren.push(
        makeBodyParagraph(line, { font: makeFont("仿宋", "Times New Roman"), indentFirstLine: 420 })
      );
      i++;
      continue;
    }

    if (/^(?:\*\*)?(?:Abstract|Key words)/.test(line)) {
      frontChildren.push(
        makeBodyParagraph(line, { font: makeFont("Times New Roman", "Times New Roman"), indentFirstLine: 420 })
      );
      i++;
      continue;
    }

    targetChildren().push(makeBodyParagraph(line));
    i++;
  }

  if (includeToc && frontChildren.length > 0) {
    // 英文摘要后分页接目录页；目录页所在节结束后将通过下一节自动分节换页进入正文
    frontChildren.push(new Paragraph({ children: [new PageBreak()] }));
    frontChildren.push(...buildTocChildren());
  }

  return { frontChildren, bodyChildren };
}

async function main() {
  const args = process.argv.slice(2);
  const isSmokeTest = args.includes("--smoke-test");
  const includeToc = !args.includes("--no-toc");

  const getArgVal = (flag, fallback) => {
    const idx = args.indexOf(flag);
    return idx !== -1 && idx + 1 < args.length ? args[idx + 1] : fallback;
  };

  const coverYamlPath = getArgVal("--cover", DEFAULT_COVER_YAML);
  const inputPath = getArgVal("--input", path.join(ROOT_DIR, "paper", "draft.md"));
  const outputPath = isSmokeTest
    ? getArgVal("--output", path.join(ROOT_DIR, "paper", "_smoke_test.docx"))
    : getArgVal("--output", path.join(ROOT_DIR, "paper", "final_paper.docx"));

  const { frontChildren, bodyChildren } = isSmokeTest
    ? buildSmokeBodyChildren(includeToc)
    : compileMarkdownDraft(inputPath, includeToc);

  const sections = [];

  // 封面为模板固定输出：每次编译都自动在正文前生成封面页
  const coverInfo = yaml.load(fs.readFileSync(coverYamlPath, "utf-8")) || {};
  const coverChildren = buildCoverChildren(coverInfo, DEFAULT_LOGO_PATH);
  sections.push({
    properties: {
      page: {
        size: { width: PAGE_WIDTH_DXA, height: PAGE_HEIGHT_DXA },
        margin: COVER_MARGIN,
      },
    },
    children: coverChildren,
  });

  if (frontChildren.length > 0) {
    sections.push({
      properties: {
        page: {
          size: { width: PAGE_WIDTH_DXA, height: PAGE_HEIGHT_DXA },
          margin: BODY_MARGIN,
        },
      },
      children: frontChildren,
    });
  }

  sections.push({
    properties: {
      page: {
        size: { width: PAGE_WIDTH_DXA, height: PAGE_HEIGHT_DXA },
        margin: BODY_MARGIN,
        pageNumbers: {
          start: 1,
          formatType: NumberFormat.DECIMAL,
        },
      },
    },
    footers: buildBodyFooter(),
    children: bodyChildren,
  });

  const doc = new Document({
    features: {
      updateFields: true,
    },
    styles: {
      default: {
        heading1: {
          run: {
            font: makeFont("仿宋", "Times New Roman"),
            size: SZ.SI_HAO,
            bold: false,
            color: "000000",
          },
          paragraph: {
            alignment: AlignmentType.CENTER,
            spacing: { before: 200, after: 120, line: 360, lineRule: LineRuleType.EXACT },
            keepNext: true,
          },
        },
        heading2: {
          run: {
            font: makeFont("黑体", "Times New Roman"),
            size: SZ.XIAO_SI,
            bold: false,
            color: "000000",
          },
          paragraph: {
            indent: { firstLine: 480 },
            spacing: { before: 120, after: 60, line: 360, lineRule: LineRuleType.EXACT },
            keepNext: true,
          },
        },
      },
      paragraphStyles: [
        {
          id: "TOC1",
          name: "toc 1",
          basedOn: "Normal",
          next: "Normal",
          quickFormat: true,
          run: {
            font: makeFont("仿宋", "Times New Roman"),
            size: SZ.XIAO_SI,
            bold: true,
            color: "000000",
          },
          paragraph: {
            spacing: { before: 80, after: 40, line: 360, lineRule: LineRuleType.EXACT },
          },
        },
        {
          id: "TOC2",
          name: "toc 2",
          basedOn: "Normal",
          next: "Normal",
          quickFormat: true,
          run: {
            font: makeFont("宋体", "Times New Roman"),
            size: SZ.XIAO_SI,
            bold: false,
            color: "000000",
          },
          paragraph: {
            indent: { left: 420 },
            spacing: { before: 20, after: 20, line: 320, lineRule: LineRuleType.EXACT },
          },
        },
      ],
    },
    sections,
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
