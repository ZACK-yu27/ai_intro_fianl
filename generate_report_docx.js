const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, PageNumber, PageBreak,
  AlignmentType, HeadingLevel, WidthType, BorderStyle, ShadingType,
} = require("docx");
const fs = require("fs");

// Config
const P = { primary: "101820", body: "000000", secondary: "506070", surface: "F2F4F6" };
const F_BODY = { ascii: "Times New Roman", eastAsia: "SimSun" };
const F_HEAD = { ascii: "Times New Roman", eastAsia: "SimHei" };
const SIZE = { body: 24, h1: 32, h2: 28, h3: 24, title: 44, coverMeta: 24 };
const LINE = 312;
const INDENT = 480;

// Helpers
function makePara(text, { size = SIZE.body, bold = false, color = P.body, font = F_BODY, align = AlignmentType.JUSTIFIED, indent = INDENT, spacing = LINE, after = 80 } = {}) {
  return new Paragraph({
    alignment: align,
    indent: indent ? { firstLine: indent } : undefined,
    spacing: { line: spacing, after },
    children: [new TextRun({ text, size, bold, color, font })],
  });
}

// Read and parse report
const raw = fs.readFileSync("D:/Dev/projects/ai_intro_final/_work/report_draft.md", "utf-8");
const lines = raw.split("\n");
const bodyChildren = [];

let inTable = false, tableRows = [], tableHeader = [];
let inCode = false;

function flushTable() {
  if (tableRows.length === 0) return;
  const allRows = [tableHeader, ...tableRows];
  const nCols = tableHeader.length;
  const colW = Math.floor(100 / nCols);
  const NB = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  const TB = (c) => ({ style: BorderStyle.SINGLE, size: 1, color: c });

  const rows = allRows.map((row, ri) => new TableRow({
    tableHeader: ri === 0, cantSplit: true,
    children: row.map(cell => new TableCell({
      width: { size: colW, type: WidthType.PERCENTAGE },
      shading: ri === 0 ? { type: ShadingType.CLEAR, fill: P.surface } : undefined,
      margins: { top: 50, bottom: 50, left: 80, right: 80 },
      children: [new Paragraph({
        children: [new TextRun({ text: cell.replace(/\*\*/g, ""), size: 20,
          bold: ri === 0, color: ri === 0 ? P.primary : P.body, font: F_BODY })],
      })],
    })),
  }));

  bodyChildren.push(new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: { top: TB("D0D0D0"), bottom: TB("D0D0D0"), left: TB("D0D0D0"), right: TB("D0D0D0"),
      insideHorizontal: TB("D0D0D0"), insideVertical: TB("D0D0D0") },
    rows,
  }));
  bodyChildren.push(new Paragraph({ spacing: { after: 120 }, children: [new TextRun({ text: "", size: SIZE.body })] }));
  tableRows = []; tableHeader = [];
}

for (const line of lines) {
  const s = line.trim();

  // Skip cover content (already in cover page)
  if (s.startsWith("# 合同条款审查AI助手实践报告") || s.startsWith("**姓名**") || s.startsWith("**学号**") || s.startsWith("**专业**") || s.startsWith("**AI 工具**")) continue;
  if (s === "---" || s.startsWith("*本报告中")) continue;

  // Empty line - flush table if in one
  if (s === "") {
    if (inTable && tableRows.length > 0) { flushTable(); inTable = false; }
    bodyChildren.push(new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "", size: SIZE.body })] }));
    continue;
  }

  // Table rows
  if (s.startsWith("|")) {
    if (!inTable) inTable = true;
    const cells = s.split("|").filter(c => c.trim() !== "").map(c => c.trim());
    if (cells.every(c => /^[-:]+$/.test(c))) continue; // separator row
    if (tableHeader.length === 0) tableHeader = cells;
    else tableRows.push(cells);
    continue;
  } else if (inTable) {
    flushTable();
    inTable = false;
  }

  // Headings
  if (s.startsWith("## 8.")) {
    bodyChildren.push(makePara(s.replace("## ", ""), { size: SIZE.h1, bold: true, color: P.primary, font: F_HEAD, indent: 0, after: 160 }));
  } else if (s.startsWith("### 8.")) {
    bodyChildren.push(makePara(s.replace("### ", ""), { size: SIZE.h2, bold: true, color: P.primary, font: F_HEAD, indent: 0, after: 120 }));
  } else if (s.startsWith("## ")) {
    bodyChildren.push(makePara(s.replace("## ", ""), { size: SIZE.h1, bold: true, color: P.primary, font: F_HEAD, indent: 0, after: 160 }));
  } else if (s.startsWith("### ")) {
    bodyChildren.push(makePara(s.replace("### ", ""), { size: SIZE.h2, bold: true, color: P.primary, font: F_HEAD, indent: 0, after: 120 }));
  } else if (s.startsWith("#### ")) {
    bodyChildren.push(makePara(s.replace("#### ", ""), { size: SIZE.h3, bold: true, color: P.primary, font: F_HEAD, indent: 0 }));
  }
  // Bold inline markers
  else if (s.startsWith("**") && s.endsWith("**")) {
    bodyChildren.push(makePara(s.replace(/\*\*/g, ""), { bold: true, indent: 0 }));
  }
  // Bullet / numbered list
  else if (/^[\d一二三四五六七八九十]+[\.\、]/.test(s) && s.length < 40) {
    bodyChildren.push(makePara(s, { bold: true, indent: 0, after: 60 }));
  }
  // Regular text
  else {
    const clean = s.replace(/\*\*(.+?)\*\*/g, "$1").replace(/\*(.+?)\*/g, "$1");
    bodyChildren.push(makePara(clean));
  }
}

// Flush any remaining table
if (inTable) flushTable();

// Build cover
const coverChildren = [
  new Paragraph({ spacing: { before: 2400 }, children: [new TextRun({ text: "", size: SIZE.body })] }),
  makePara("合同条款审查AI助手\n实践报告", { size: SIZE.title, bold: true, color: P.primary, font: F_HEAD, align: AlignmentType.CENTER, indent: 0, spacing: Math.ceil(22 * 23), after: 400 }),
  makePara("曾可涵  |  24314008", { size: SIZE.coverMeta, color: P.secondary, align: AlignmentType.CENTER, indent: 0 }),
  new Paragraph({ spacing: { before: 200 }, children: [new TextRun({ text: "", size: SIZE.body })] }),
  makePara("经济学 · 本科一年级", { size: SIZE.coverMeta, color: P.secondary, align: AlignmentType.CENTER, indent: 0 }),
  new Paragraph({ spacing: { before: 120 }, children: [new TextRun({ text: "", size: SIZE.body })] }),
  makePara("AI 工具：Kimi Agent（K2.6）", { size: SIZE.coverMeta, color: P.secondary, align: AlignmentType.CENTER, indent: 0 }),
  new Paragraph({ spacing: { before: 120 }, children: [new TextRun({ text: "", size: SIZE.body })] }),
  makePara("2026 年 7 月", { size: SIZE.coverMeta, color: P.secondary, align: AlignmentType.CENTER, indent: 0 }),
];

// Build document
const headerPara = new Paragraph({
  alignment: AlignmentType.CENTER,
  children: [new TextRun({ text: "合同条款审查AI助手实践报告", size: 18, color: P.secondary, font: F_HEAD })],
});
const footerPara = new Paragraph({
  alignment: AlignmentType.CENTER,
  children: [new TextRun({ children: [PageNumber.CURRENT], size: 18, color: P.secondary })],
});

const doc = new Document({
  styles: {
    default: {
      document: {
        run: { font: F_BODY, size: SIZE.body, color: P.body },
        paragraph: { spacing: { line: LINE } },
      },
    },
  },
  sections: [
    { properties: { page: { margin: { top: 0, bottom: 0, left: 0, right: 0 } } }, children: coverChildren },
    {
      properties: { page: { margin: { top: 1440, bottom: 1440, left: 1701, right: 1417 } } },
      headers: { default: new Header({ children: [headerPara] }) },
      footers: { default: new Footer({ children: [footerPara] }) },
      children: bodyChildren,
    },
  ],
});

const outPath = "D:/Dev/projects/ai_intro_final/曾可涵_24314008_合同审查AI助手/04_期末报告/合同条款审查AI助手_实践报告.docx";
Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(outPath, buf);
  console.log("DOCX saved:", outPath);
  console.log("Sections:", doc.sections.length);
}).catch(err => { console.error(err); process.exit(1); });
