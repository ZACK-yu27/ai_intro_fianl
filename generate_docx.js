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
const SIZE_HEADING = 24;
const SIZE_TITLE = 44;      // Er Hao 22pt
const COLOR_BLACK = "000000";
const LINE_SPACING = 360;   // 1.5x for contracts
const INDENT_FIRST = 480;

// --- Read sanitized text ---
const raw = fs.readFileSync("D:/Dev/projects/ai_intro_final/_work/sanitized_contract_text.md", "utf-8");

// --- Step 1: Clean raw lines ---
const rawLines = raw.split("\n");
const clean = [];
for (const line of rawLines) {
  const s = line.trim();
  if (/^# Page \d+$/.test(s)) continue;  // page markers
  if (/^\d{1,2}$/.test(s)) continue;      // standalone page numbers
  clean.push(s);
}

// --- Step 2: Merge broken paragraphs ---
// A "new paragraph" starts when:
// - Clause heading: /^\d+\.\s/
// - Sub-clause: /^[a-z]\)\s/
// - Schedule header
// - Blank line (explicit paragraph break)
// - Letter header lines: "Present", "Ref:", date, "Dear", "Private & Confidential"
// - Name line (with or without desensitization marker)
// - Closing/signature: "Yours sincerely", "Curtis Ng", "Senior Partner", etc.
// - "Accepted by:", "I understand", "Encl.", signature fields
// - Sub-items starting with "- "
// - Numbered list items: /^\d+\)\s/

function isNewBlock(line) {
  if (line === "") return true;
  if (/^\d+\.\s/.test(line)) return true;
  if (/^[a-z]\)\s/.test(line)) return true;
  if (/^(SCHEDULE [12]|Schedule [12])$/.test(line)) return true;
  if (/^(Professional Ethics Requirements|Processing of Personal Information)$/.test(line)) return true;
  if (line === "[实习生姓名]" || line === "Present" || line.startsWith("Ref:")) return true;
  if (/^\d{1,2}\s\w+ \d{4}$/.test(line)) return true;  // date like "24 June 2026"
  if (line.startsWith("Dear ")) return true;
  if (line === "Private & Confidential") return true;
  if (line === "Yours sincerely" || line === "Curtis Ng" || line === "Senior Partner, Southern Region") return true;
  if (line.startsWith("I understand and accept")) return true;
  if (line.startsWith("Accepted by:")) return true;
  if (line === "Chinese Name English Name") return true;
  if (line.startsWith("ID#:") || line.startsWith("Contact number:") || line.startsWith("Email address:")) return true;
  if (line.startsWith("Encl.")) return true;
  if (line.startsWith("Schedule 1:") || line.startsWith("Schedule 2:")) return true;
  if (line.startsWith("- ")) return true;
  if (/^\d+\)\s/.test(line)) return true;
  return false;
}

// Merge consecutive non-block lines into paragraphs
const paragraphs = [];
let buf = [];
for (const line of clean) {
  if (line === "") {
    if (buf.length > 0) {
      paragraphs.push(buf.join(" "));
      buf = [];
    }
    paragraphs.push("");  // blank line as separator
  } else if (isNewBlock(line)) {
    if (buf.length > 0) {
      paragraphs.push(buf.join(" "));
      buf = [];
    }
    paragraphs.push(line);
  } else {
    buf.push(line);
  }
}
if (buf.length > 0) paragraphs.push(buf.join(" "));

// --- Step 3: Split into sections ---
let mainParas = [];
let sched1Paras = [];
let sched2Paras = [];
let current = "main";

for (const p of paragraphs) {
  if (p === "SCHEDULE 1" || p === "Schedule 1") { current = "s1"; continue; }
  if (p === "SCHEDULE 2" || p === "Schedule 2") { current = "s2"; continue; }
  if (current === "main") mainParas.push(p);
  else if (current === "s1") sched1Paras.push(p);
  else sched2Paras.push(p);
}

// --- Builders ---
function body(text) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    indent: { firstLine: INDENT_FIRST },
    spacing: { line: LINE_SPACING, after: 80 },
    children: [new TextRun({ text, size: SIZE_BODY, color: COLOR_BLACK,
      font: { ascii: FONT_BODY_EN, eastAsia: FONT_BODY_CN } })],
  });
}

function heading(text) {
  return new Paragraph({
    spacing: { before: 180, after: 80, line: LINE_SPACING },
    children: [new TextRun({ text, size: SIZE_HEADING, bold: true, color: COLOR_BLACK,
      font: { ascii: FONT_HEADING_EN, eastAsia: FONT_HEADING_CN } })],
  });
}

function left(text, opts = {}) {
  return new Paragraph({
    alignment: AlignmentType.LEFT,
    spacing: { line: LINE_SPACING, after: opts.after !== undefined ? opts.after : 60 },
    children: [new TextRun({ text, size: SIZE_BODY, color: COLOR_BLACK,
      font: { ascii: FONT_BODY_EN, eastAsia: FONT_BODY_CN }, ...opts })],
  });
}

function right(text) {
  return new Paragraph({
    alignment: AlignmentType.RIGHT,
    spacing: { line: LINE_SPACING },
    children: [new TextRun({ text, size: SIZE_BODY, color: COLOR_BLACK,
      font: { ascii: FONT_BODY_EN, eastAsia: FONT_BODY_CN } })],
  });
}

function center(text, size = SIZE_TITLE) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { line: Math.ceil(22 * 23), lineRule: "atLeast" },
    children: [new TextRun({ text, size, bold: true, color: COLOR_BLACK,
      font: { ascii: FONT_HEADING_EN, eastAsia: FONT_HEADING_CN } })],
  });
}

function blank() {
  return new Paragraph({
    spacing: { line: LINE_SPACING },
    children: [new TextRun({ text: "", size: SIZE_BODY })],
  });
}

function scheduleTitle(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 120, line: Math.ceil(18 * 23), lineRule: "atLeast" },
    children: [new TextRun({ text, size: 36, bold: true, color: COLOR_BLACK,
      font: { ascii: FONT_HEADING_EN, eastAsia: FONT_HEADING_CN } })],
  });
}

// --- Build document ---
const docChildren = [];

// Title
docChildren.push(center("INTERNSHIP OFFER LETTER", 44));
docChildren.push(blank());

// --- Process main paragraphs ---
for (const p of mainParas) {
  if (p === "") { docChildren.push(blank()); continue; }

  // Letter header / special lines
  if (p === "[实习生姓名]") { docChildren.push(left(p)); continue; }
  if (p === "Private & Confidential") { docChildren.push(left(p)); continue; }
  if (p === "Present") { docChildren.push(left(p)); continue; }
  if (p.startsWith("Ref:")) { docChildren.push(left(p)); continue; }
  if (p.startsWith("Dear ")) { docChildren.push(left(p)); continue; }
  if (/^\d{1,2}\s\w+\s\d{4}$/.test(p)) { docChildren.push(left(p)); continue; }

  // Signature lines
  if (p === "Yours sincerely") { docChildren.push(blank()); docChildren.push(right(p)); continue; }
  if (p === "Curtis Ng") { docChildren.push(right(p)); continue; }
  if (p === "Senior Partner, Southern Region") { docChildren.push(right(p)); continue; }
  if (p.startsWith("I understand and accept")) { docChildren.push(blank()); docChildren.push(body(p)); continue; }

  // Signature block fields
  if (p.startsWith("Accepted by:")) { docChildren.push(blank()); docChildren.push(left(p)); continue; }
  if (p === "Chinese Name English Name") { docChildren.push(left(p)); continue; }
  if (p.startsWith("ID#:") || p.startsWith("Contact number:") || p.startsWith("Email address:")) {
    docChildren.push(left(p)); continue;
  }

  // Encl.
  if (p.startsWith("Encl.")) { docChildren.push(blank()); docChildren.push(left(p, { italics: true })); continue; }

  // Encl. schedule listing
  if (p.startsWith("Schedule 1:") || p.startsWith("Schedule 2:")) {
    docChildren.push(left(p, { italics: true })); continue;
  }

  // Clause headings
  if (/^\d+\.\s/.test(p)) { docChildren.push(heading(p)); continue; }

  // Sub-clauses a), b), etc.
  if (/^[a-z]\)\s/.test(p)) { docChildren.push(body(p)); continue; }

  // Default: body paragraph
  docChildren.push(body(p));
}

// --- Schedule 1 ---
docChildren.push(new Paragraph({ children: [new PageBreak()] }));
docChildren.push(scheduleTitle("SCHEDULE 1"));
docChildren.push(blank());

for (const p of sched1Paras) {
  if (p === "") { docChildren.push(blank()); continue; }
  if (p === "Professional Ethics Requirements") {
    docChildren.push(heading(p));
    docChildren.push(blank());
    continue;
  }
  if (/^\d+\.\s/.test(p)) { docChildren.push(heading(p)); continue; }
  if (/^[a-z]\)\s/.test(p)) { docChildren.push(body(p)); continue; }
  if (p.startsWith("- ")) { docChildren.push(body(p)); continue; }

  // "Your internship is subject to..." - first paragraph after heading
  docChildren.push(body(p));
}

// --- Schedule 2 ---
docChildren.push(new Paragraph({ children: [new PageBreak()] }));
docChildren.push(scheduleTitle("SCHEDULE 2"));
docChildren.push(blank());

for (const p of sched2Paras) {
  if (p === "") { docChildren.push(blank()); continue; }
  if (p === "Processing of Personal Information") {
    docChildren.push(heading(p));
    docChildren.push(blank());
    continue;
  }
  if (/^[a-z]\)\s/.test(p)) { docChildren.push(body(p)); continue; }
  if (/^\d+\)\s/.test(p)) { docChildren.push(body(p)); continue; }
  docChildren.push(body(p));
}

// --- Assemble Document ---
const doc = new Document({
  styles: {
    default: {
      document: {
        run: {
          font: { ascii: FONT_BODY_EN, eastAsia: FONT_BODY_CN },
          size: SIZE_BODY,
          color: COLOR_BLACK,
        },
        paragraph: { spacing: { line: LINE_SPACING } },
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
            children: [new TextRun({ children: [PageNumber.CURRENT], size: 18, color: "888888" })],
          }),
        ],
      }),
    },
    children: docChildren,
  }],
});

// --- Output ---
const outPath = "D:/Dev/projects/ai_intro_final/曾可涵_24314008_合同审查AI助手/01_合同文本/原始合同或协议_已脱敏.docx";
Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(outPath, buf);
  console.log("DOCX saved:", outPath);
}).catch(err => { console.error(err); process.exit(1); });
