const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  PageBreak, Header, Footer, PageNumber, NumberFormat,
  AlignmentType, HeadingLevel, WidthType, BorderStyle, ShadingType,
} = require("docx");
const fs = require("fs");

// --- Config ---
const FONT_BODY_CN = "SimSun";
const FONT_BODY_EN = "Times New Roman";
const FONT_HEADING_CN = "SimHei";
const FONT_HEADING_EN = "Times New Roman";
const SIZE_BODY = 24;       // Xiao Si 12pt
const SIZE_HEADING = 24;    // Xiao Si 12pt
const SIZE_TITLE = 44;      // Er Hao 22pt
const COLOR_BLACK = "000000";
const LINE_SPACING = 360;   // 1.5x for contracts
const INDENT_FIRST = 480;   // 2-char

// --- Read sanitized text ---
const rawText = fs.readFileSync("D:/Dev/projects/ai_intro_final/_work/sanitized_contract_text.md", "utf-8");

// --- Parse into sections ---
function parseContract(text) {
  const lines = text.split("\n");
  // Remove "# Page N" markers and standalone page numbers
  const clean = [];
  for (const line of lines) {
    const s = line.trim();
    if (/^# Page \d+$/.test(s)) continue;
    if (/^\d{1,2}$/.test(s)) continue;
    clean.push(s);
  }

  // Identify sections
  const mainBody = [];
  const schedule1 = [];
  const schedule2 = [];
  let current = mainBody;
  let inSchedule = false;

  for (const line of clean) {
    if (line === "Schedule 1") {
      current = schedule1;
      inSchedule = true;
      schedule1.push("SCHEDULE 1");
      continue;
    }
    if (line === "Schedule 2") {
      current = schedule2;
      inSchedule = true;
      schedule2.push("SCHEDULE 2");
      continue;
    }
    if (line === "Professional Ethics Requirements" && inSchedule && current === schedule1) {
      schedule1.push(line);
      continue;
    }
    if (line === "Processing of Personal Information" && inSchedule && current === schedule2) {
      schedule2.push(line);
      continue;
    }
    current.push(line);
  }

  return { mainBody, schedule1, schedule2 };
}

const { mainBody, schedule1, schedule2 } = parseContract(rawText);

// --- Helpers ---
function safeText(value, placeholder) {
  if (value === undefined || value === null || value === "" || String(value) === "NaN" || String(value) === "undefined") {
    return placeholder || "\u3010Please fill in\u3011";
  }
  return String(value);
}

function bodyPara(text, opts = {}) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    indent: { firstLine: INDENT_FIRST },
    spacing: { line: LINE_SPACING, after: 60 },
    children: [new TextRun({
      text,
      size: SIZE_BODY,
      color: COLOR_BLACK,
      font: { ascii: FONT_BODY_EN, eastAsia: FONT_BODY_CN },
      ...opts,
    })],
  });
}

function headingPara(text) {
  return new Paragraph({
    alignment: AlignmentType.LEFT,
    spacing: { before: 200, after: 80, line: LINE_SPACING },
    children: [new TextRun({
      text,
      size: SIZE_HEADING,
      bold: true,
      color: COLOR_BLACK,
      font: { ascii: FONT_HEADING_EN, eastAsia: FONT_HEADING_CN },
    })],
  });
}

function emptyLine() {
  return new Paragraph({
    spacing: { line: LINE_SPACING },
    children: [new TextRun({ text: "", size: SIZE_BODY })],
  });
}

function rightAligned(text, bold = false) {
  return new Paragraph({
    alignment: AlignmentType.RIGHT,
    spacing: { line: LINE_SPACING },
    children: [new TextRun({
      text,
      size: SIZE_BODY,
      bold,
      color: COLOR_BLACK,
      font: { ascii: FONT_BODY_EN, eastAsia: FONT_BODY_CN },
    })],
  });
}

function leftPara(text, opts = {}) {
  return new Paragraph({
    alignment: AlignmentType.LEFT,
    spacing: { line: LINE_SPACING, after: 60 },
    children: [new TextRun({
      text,
      size: SIZE_BODY,
      color: COLOR_BLACK,
      font: { ascii: FONT_BODY_EN, eastAsia: FONT_BODY_CN },
      ...opts,
    })],
  });
}

function centerBold(text, size = SIZE_TITLE) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { line: Math.ceil(22 * 23), lineRule: "atLeast" },  // Rule 8: prevent clipping
    children: [new TextRun({
      text,
      size,
      bold: true,
      color: COLOR_BLACK,
      font: { ascii: FONT_HEADING_EN, eastAsia: FONT_HEADING_CN },
    })],
  });
}

// --- Build document body children ---
const children = [];

// Title
children.push(centerBold("INTERNSHIP OFFER LETTER", 44));
children.push(emptyLine());
children.push(leftPara("Private & Confidential"));
children.push(emptyLine());

// --- Process main body lines ---
// The main body starts with the letter content
// We need to handle the letter header, body clauses, and signature

function processMainBody(lines) {
  const result = [];
  let inSignature = false;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (line === "") {
      result.push(emptyLine());
      continue;
    }

    // Detect signature area
    if (line.startsWith("Yours sincerely") || line === "Yours sincerely") {
      inSignature = true;
    }

    // Detect the "Accepted by" signature block
    if (line.startsWith("Accepted by:")) {
      result.push(emptyLine());
      result.push(headingPara("SIGNATURE"));
      result.push(leftPara(line));
      continue;
    }

    // Detect signature name line
    if (line === "Chinese Name English Name") {
      result.push(leftPara(line));
      continue;
    }

    // ID, contact, email lines
    if (line.startsWith("ID#:") || line.startsWith("Contact number:") || line.startsWith("Email address:")) {
      result.push(leftPara(line));
      continue;
    }

    // Encl. line
    if (line.startsWith("Encl.")) {
      result.push(emptyLine());
      result.push(leftPara(line));
      continue;
    }

    // Signature block
    if (inSignature) {
      if (line === "Curtis Ng" || line === "Senior Partner, Southern Region") {
        result.push(rightAligned(line, line === "Curtis Ng"));
        continue;
      }
      if (line.startsWith("I understand and accept")) {
        result.push(emptyLine());
        result.push(bodyPara(line));
        continue;
      }
    }

    // Clause headings (number + period)
    if (/^\d+\.\s/.test(line)) {
      result.push(headingPara(line));
      continue;
    }

    // Letter sub-clauses a), b), c), etc.
    if (/^[a-z]\)\s/.test(line)) {
      result.push(bodyPara(line));
      continue;
    }

    // Letter header lines (date, ref, dear)
    if (line === "Present" || line.startsWith("Ref:") || line.startsWith("24 June") || line.startsWith("Dear ")) {
      result.push(leftPara(line));
      continue;
    }

    // The initial confidential + name block
    if (line === "Private & Confidential") {
      continue; // already added above
    }

    // Addressee name (standalone)
    if (line === "[实习生姓名]") {
      result.push(leftPara(line));
      continue;
    }

    // Regular body text
    result.push(bodyPara(line));
  }

  return result;
}

// Process main body
const mainChildren = processMainBody(mainBody);
children.push(...mainChildren);

// --- Schedule 1 ---
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(centerBold("SCHEDULE 1", 36));
children.push(emptyLine());
children.push(headingPara("Professional Ethics Requirements"));
children.push(emptyLine());

for (const line of schedule1) {
  if (line === "SCHEDULE 1" || line === "Professional Ethics Requirements") continue;
  if (line === "") {
    children.push(emptyLine());
    continue;
  }
  if (/^\d+\.\s/.test(line) || /^[a-z]\)\s/.test(line)) {
    children.push(headingPara(line));
    continue;
  }
  // Sub-items for schedule lists
  if (line.startsWith("- ")) {
    children.push(bodyPara(line));
    continue;
  }
  children.push(bodyPara(line));
}

// --- Schedule 2 ---
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(centerBold("SCHEDULE 2", 36));
children.push(emptyLine());
children.push(headingPara("Processing of Personal Information"));
children.push(emptyLine());

for (const line of schedule2) {
  if (line === "SCHEDULE 2" || line === "Processing of Personal Information") continue;
  if (line === "") {
    children.push(emptyLine());
    continue;
  }
  // Numbered items like "1) Name,"
  if (/^\d+\)\s/.test(line)) {
    children.push(bodyPara(line));
    continue;
  }
  if (/^[a-z]\)\s/.test(line)) {
    children.push(headingPara(line));
    continue;
  }
  children.push(bodyPara(line));
}

// --- Build Document ---
const doc = new Document({
  styles: {
    default: {
      document: {
        run: {
          font: { ascii: FONT_BODY_EN, eastAsia: FONT_BODY_CN },
          size: SIZE_BODY,
          color: COLOR_BLACK,
        },
        paragraph: {
          spacing: { line: LINE_SPACING },
        },
      },
    },
  },
  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 },
        margin: { top: 1440, bottom: 1440, left: 1701, right: 1417 },
      },
    },
    footers: {
      default: new Footer({
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({ children: [PageNumber.CURRENT], size: 18, color: "888888" }),
            ],
          }),
        ],
      }),
    },
    children,
  }],
});

// --- Output ---
const outPath = "D:/Dev/projects/ai_intro_final/曾可涵_24314008_合同审查AI助手/01_合同文本/原始合同或协议_已脱敏.docx";
Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(outPath, buf);
  console.log("DOCX saved to:", outPath);
  console.log("Sections: mainBody", mainBody.length, "lines, schedule1:", schedule1.length, "schedule2:", schedule2.length);
}).catch(err => {
  console.error("Error:", err);
  process.exit(1);
});
