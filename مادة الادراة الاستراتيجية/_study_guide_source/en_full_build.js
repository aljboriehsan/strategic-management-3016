// Builds «Strategic Management - Complete Course Notes (English).docx» — full English notes for Ch 1–4.
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType,
  ShadingType, AlignmentType, BorderStyle, HeadingLevel, Footer, PageNumber,
  VerticalAlign, PageBreak,
} = require("docx");

const OUT = process.argv[2];
const FONT = { ascii: "Arial", hAnsi: "Arial", cs: "Arial", eastAsia: "Arial" };
const PAGE_W = 11906, MARGIN = 1080, W = PAGE_W - 2 * MARGIN; // 9746
const BODY = 21; // 10.5pt

const C = {
  ch1: "1F5FA8", ch2: "0B7A75", ch3: "A21C6B", ch4: "C25E00",
  navy: "1F4E79", ans: "1E7B34", exp: "C96A00", skel: "6A3FA0", warn: "B3261E",
  focus: "8A6D00", grey: "5B6770", light: "F7F9FB", border: "B8C2CC",
};
const LIGHT = { ch1: "E8F0FA", ch2: "E3F3F2", ch3: "F7E6EF", ch4: "FCEFE3" };

// ---------- inline text ----------
const AR = /[؀-ۿ]/;
const LATIN = /([A-Za-z][A-Za-z0-9'’\/\-–+%.,()=→ ?:;“”"!ï]*[A-Za-z0-9)%?”]|[A-Za-z])/g;

function parse(text) {
  // **bold**  {{keyword}}
  const out = [];
  for (const part of text.split(/(\*\*[^*]+\*\*|\{\{[^}]+\}\}|\[\[T:[a-z]+\]\])/)) {
    if (!part) continue;
    if (part.startsWith("[[T:")) out.push({ tag: part.slice(4, -2) });
    else if (part.startsWith("**")) out.push({ t: part.slice(2, -2), bold: true });
    else if (part.startsWith("{{")) out.push({ t: part.slice(2, -2), bold: true, hl: true });
    else out.push({ t: part });
  }
  return out;
}

function runs(text, o = {}) {
  const size = o.size || BODY;
  const res = [];
  for (const seg of parse(text)) {
    if (seg.tag) {
      const [label, fill] = TAGS[seg.tag];
      res.push(new TextRun({ font: FONT, size: Math.min(size, 18), bold: true, color: "FFFFFF", text: "\u00A0" + label + "\u00A0",
        shading: { type: ShadingType.CLEAR, color: "auto", fill }, rightToLeft: AR.test(label) }));
      continue;
    }
    const base = { font: FONT, size, bold: o.bold || seg.bold, color: o.color,
      highlight: seg.hl ? "yellow" : undefined, italics: o.italics };
    if (!o.rtl) { res.push(new TextRun({ ...base, text: seg.t })); continue; }
    let last = 0;
    for (const m of seg.t.matchAll(LATIN)) {
      if (m.index > last) res.push(new TextRun({ ...base, text: seg.t.slice(last, m.index), rightToLeft: true }));
      res.push(new TextRun({ ...base, text: m[0] }));
      last = m.index + m[0].length;
    }
    if (last < seg.t.length) res.push(new TextRun({ ...base, text: seg.t.slice(last), rightToLeft: true }));
  }
  return res;
}

const sp = (after = 70, before = 0) => ({ before, after, line: 276 });

function ar(text, o = {}) {
  return new Paragraph({
    bidirectional: true,
    alignment: o.center ? AlignmentType.CENTER : o.justify ? AlignmentType.BOTH : undefined,
    spacing: sp(o.after ?? 70, o.before ?? 0),
    keepNext: o.keepNext,
    children: runs(text, { ...o, rtl: true }),
  });
}
function en(text, o = {}) {
  return new Paragraph({
    alignment: o.center ? AlignmentType.CENTER : o.left ? AlignmentType.LEFT : AlignmentType.BOTH,
    spacing: sp(o.after ?? 70, o.before ?? 0),
    keepNext: o.keepNext,
    children: runs(text, o),
  });
}
const auto = (t, o = {}) => (AR.test(t) ? ar(t, o) : en(t, { left: true, ...o }));
const bullet = (t, o = {}) => auto("• " + t, o);

// ---------- headings ----------
function h1(text, color) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1, bidirectional: true, keepNext: true,
    shading: { type: ShadingType.CLEAR, color: "auto", fill: color },
    spacing: { before: 0, after: 140 },
    children: runs(text, { rtl: true, size: 30, bold: true, color: "FFFFFF" }),
  });
}
function h2(text, color) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2, bidirectional: true, keepNext: true,
    spacing: { before: 200, after: 90 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color, space: 2 } },
    children: runs(text, { rtl: true, size: 25, bold: true, color }),
  });
}
const pageBreak = () => new Paragraph({ children: [new PageBreak()] });

// ---------- tables ----------
const line = (color, size = 6) => ({ style: BorderStyle.SINGLE, size, color });
const allBorders = (color, size) => ({ top: line(color, size), bottom: line(color, size), left: line(color, size), right: line(color, size) });
const NONE = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: NONE, bottom: NONE, left: NONE, right: NONE };
const cellMargins = { top: 60, bottom: 60, left: 110, right: 110 };

function cell(content, width, o = {}) {
  const paras = (Array.isArray(content) ? content : [content]).map((c) =>
    typeof c === "string" ? auto(c, { size: o.size, bold: o.bold, color: o.color, center: o.center, after: 30 }) : c);
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    shading: o.fill ? { type: ShadingType.CLEAR, color: "auto", fill: o.fill } : undefined,
    borders: o.borders || allBorders(C.border, 4),
    margins: cellMargins,
    verticalAlign: o.valign || VerticalAlign.CENTER,
    columnSpan: o.span,
    children: paras,
  });
}

// rows: array of arrays of (string | {c, fill, bold, color, center}); first row = header
function table(rows, widths, o = {}) {
  const hdr = o.header || C.navy;
  return new Table({
    width: { size: W, type: WidthType.DXA },
    columnWidths: widths,
    visuallyRightToLeft: o.ltr ? false : true,
    rows: rows.map((r, i) => new TableRow({
      cantSplit: true,
      tableHeader: i === 0 && !o.noHeader,
      children: r.map((x, j) => {
        const spec = (typeof x === "string" || Array.isArray(x)) ? { c: x } : x;
        if (i === 0 && !o.noHeader) return cell(spec.c, widths[j], { fill: hdr, bold: true, color: "FFFFFF", size: 19 });
        return cell(spec.c, widths[j], { fill: spec.fill || (o.zebra && i % 2 === 0 ? "F4F6F8" : undefined),
          bold: spec.bold, color: spec.color, center: spec.center, size: spec.size || o.size || 19 });
      }),
    })),
  });
}

// Coloured box: header strip + body
function box(color, title, children, o = {}) {
  return new Table({
    width: { size: W, type: WidthType.DXA },
    columnWidths: [W],
    visuallyRightToLeft: true,
    rows: [
      new TableRow({ cantSplit: true, children: [cell(ar(title, { bold: true, color: "FFFFFF", size: 20, after: 0, keepNext: true }), W, { fill: color, borders: allBorders(color, 6) })] }),
      new TableRow({ cantSplit: !o.split, children: [new TableCell({
        width: { size: W, type: WidthType.DXA },
        shading: { type: ShadingType.CLEAR, color: "auto", fill: o.fill || C.light },
        borders: allBorders(color, 6), margins: { top: 90, bottom: 60, left: 140, right: 140 },
        children,
      })] }),
    ],
  });
}
const gap = (after = 100) => new Paragraph({ spacing: { before: 0, after }, children: [] });

// ---------- diagrams ----------
function flowCh1() {
  const steps = ["Strategic Goal", "Measure Current Situation", "Collect Data and Analyze", "Reports",
    "Decision Support", "Top Management Chooses best Strategy", "Choose and Apply"];
  const bw = 1100, aw = (W - 7 * bw) / 6; // 341
  const widths = []; const cells = [];
  steps.forEach((s, i) => {
    widths.push(bw);
    cells.push(cell([en(String(i + 1), { center: true, size: 17, bold: true, color: C.ch1, after: 0 }),
      en(s, { center: true, size: 16, bold: true, after: 0 })], bw, { fill: LIGHT.ch1, borders: allBorders(C.ch1, 8) }));
    if (i < 6) { widths.push(aw); cells.push(cell(en("→", { center: true, size: 24, bold: true, color: C.ch1, after: 0 }), aw, { borders: noBorders })); }
  });
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: widths, rows: [new TableRow({ cantSplit: true, children: cells })] });
}

function govCh2() {
  const s = 3000, m = W - 2 * s;
  const B = (t, sub) => cell([en(t, { center: true, bold: true, size: 20, after: 0 }), en(sub, { center: true, size: 16, color: "333333", after: 0 })], m, { fill: LIGHT.ch2, borders: allBorders(C.ch2, 10) });
  const E = (t, w, center) => cell(t ? en(t, { center: true, size: 18, bold: true, color: C.ch2, after: 0 }) : en("", { after: 0 }), w, { borders: noBorders });
  const row = (a) => new TableRow({ cantSplit: true, children: a });
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [s, m, s],
    rows: [
      row([E("", s), B("Shareholders", "own the company"), E("", s)]),
      row([E("↑ Answerable", s), E("", m), E("Elect ↓", s)]),
      row([E("", s), B("Board of Directors", "approves · monitors · evaluates"), E("", s)]),
      row([E("↑ Reports", s), E("", m), E("Appoint and Monitor ↓", s)]),
      row([E("", s), B("Management (CEO)", "runs the company"), E("", s)]),
      row([E("", s), E("↓ Conducts Business", m), E("", s)]),
    ],
  });
}

function porterCh4() {
  const s = 3000, m = W - 2 * s;
  const mk = (a) => new TableRow({ cantSplit: true, children: a });
  const cc = (t, fill, color, bc) => cell(en(t, { center: true, bold: true, size: 19, color: color || "1A1A1A", after: 0 }), m, { fill, borders: allBorders(bc || C.ch4, 8) });
  const cs_ = (t, fill, color, bc) => cell(en(t, { center: true, bold: true, size: 19, color: color || "1A1A1A", after: 0 }), s, { fill, borders: allBorders(bc || C.ch4, 8) });
  const es = () => cell(en("", { after: 0 }), s, { borders: noBorders });
  const em = () => cell(en("", { after: 0 }), m, { borders: noBorders });
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [s, m, s],
    rows: [
      mk([es(), cc("Threat of new entrants", LIGHT.ch4), es()]),
      mk([es(), em(), es()]),
      mk([cs_("Buyer power", LIGHT.ch4), cc("Rivalry among existing firms", C.ch4, "FFFFFF"), cs_("Supplier power", LIGHT.ch4)]),
      mk([es(), em(), es()]),
      mk([es(), cc("Threat of substitutes", LIGHT.ch4), cs_("Other stakeholders (6th force)", "FFF4CC", "1A1A1A", C.focus)]),
    ],
  });
}

// =====================================================================


// ======================= English-only (LTR) helpers =======================
const { ImageRun } = require("docx");
const path = require("path");
const FIG = path.join(__dirname, "figures");
const TAGS = {
  vhigh: ["VERY HIGH PRIORITY", "B3261E"],
  high: ["HIGH PRIORITY", "D9480F"],
  imp: ["IMPORTANT", "8A6D00"],
  und: ["UNDERSTAND", "1F5FA8"],
  low: ["LOW PRIORITY", "5B6770"],
  excl: ["EXCLUDED FROM EXAM", "333333"],
  extra: ["EXTRA EXAMPLE", "6A3FA0"],
  hw: ["IN AN ASSIGNMENT", "1E7B34"],
  rev: ["IN A REVISION", "0B7A75"],
};
const P = (t, o = {}) => en(t, { after: 90, ...o });
const L = (t, o = {}) => en(t, { left: true, after: 50, ...o });
function B(t, o = {}) {
  return new Paragraph({ indent: { left: 400, hanging: 220 }, spacing: { before: 0, after: o.after ?? 40, line: 276 },
    children: runs("•  " + t, { size: o.size }) });
}
function N(n, t, o = {}) {
  return new Paragraph({ indent: { left: 440, hanging: 300 }, spacing: { before: 0, after: o.after ?? 40, line: 276 },
    children: runs(`${n}.  ` + t, { size: o.size }) });
}
function H1(text, color) {
  return new Paragraph({ heading: HeadingLevel.HEADING_1, keepNext: true, pageBreakBefore: true,
    shading: { type: ShadingType.CLEAR, color: "auto", fill: color }, spacing: { before: 0, after: 160 },
    children: runs(text, { size: 32, bold: true, color: "FFFFFF" }) });
}
function H2(text, color) {
  return new Paragraph({ heading: HeadingLevel.HEADING_2, keepNext: true, spacing: { before: 240, after: 100 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color, space: 2 } },
    children: runs(text, { size: 26, bold: true, color }) });
}
function H3(text, color) {
  return new Paragraph({ heading: HeadingLevel.HEADING_3, keepNext: true, spacing: { before: 180, after: 70 },
    children: runs(text, { size: 23, bold: true, color }) });
}
function BOX(color, title, children, o = {}) {
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W],
    rows: [
      new TableRow({ cantSplit: true, children: [cell(en(title, { bold: true, color: "FFFFFF", size: 20, after: 0, left: true, keepNext: true }), W, { fill: color, borders: allBorders(color, 6) })] }),
      new TableRow({ cantSplit: !o.split, children: [new TableCell({
        width: { size: W, type: WidthType.DXA },
        shading: { type: ShadingType.CLEAR, color: "auto", fill: o.fill || C.light },
        borders: allBorders(color, 6), margins: { top: 90, bottom: 60, left: 140, right: 140 },
        children,
      })] }),
    ],
  });
}
const SLIDE = (lines, color) => [BOX(color, "Slide text", (Array.isArray(lines) ? lines : [lines]).map((l, i, a) =>
  en(l, { italics: true, color: "1F3A5F", left: true, after: i === a.length - 1 ? 0 : 50 })), { fill: "FFFFFF" }), gap(80)];
const ANS = (title, paras) => [BOX(C.ans, title, paras.map((p, i) => en(p, { after: i === paras.length - 1 ? 0 : 90 })), { split: true }), gap(40)];
const TIP = (lines) => BOX(C.warn, "Exam tip", lines.map((l, i) => B(l, { after: i === lines.length - 1 ? 0 : 30 })));
const KEY = (lines, title = "Answer plan (memory key)") => BOX(C.skel, title, lines.map((l, i) => L(l, { after: i === lines.length - 1 ? 0 : 30 })));
const TEST = (lines) => BOX(C.grey, "Self-test: answer without looking", lines.map((l, i) => N(i + 1, l, { after: i === lines.length - 1 ? 0 : 30 })), { fill: "FFFFFF" });
const T = (rows, widths, o = {}) => table(rows, widths, { ltr: true, size: 19, ...o });
const Q = (t) => en(t, { bold: true, color: C.navy, left: true, after: 60, keepNext: true });
function IMG(file, width, caption) {
  const buf = fs.readFileSync(path.join(FIG, file));
  const w = buf.readUInt32BE(16), h = buf.readUInt32BE(20);
  const out = [new Paragraph({ alignment: AlignmentType.CENTER, keepNext: !!caption, spacing: { before: 60, after: 40 },
    children: [new ImageRun({ type: "png", data: buf, transformation: { width, height: Math.round(width * h / w) } })] })];
  if (caption) out.push(en(caption, { center: true, italics: true, size: 18, color: C.grey, after: 120 }));
  return out;
}

const body = [];
const add = (...x) => body.push(...x.flat());

// ======================= COVER =======================
add(
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 900, after: 120 }, children: runs("Strategic Management and Decision Making", { size: 46, bold: true, color: C.navy }) }),
  en("Course 7043016 — Complete Course Notes", { center: true, size: 30, bold: true, color: C.ch2, after: 80 }),
  en("Chapters 1–4 · every slide explained · all assignments and revisions with model answers · figures · practice questions · glossary", { center: true, size: 21, color: C.grey, after: 400 }),
  T([
    ["Chapter", "Title", "Slides"],
    [{ c: "Chapter 1", bold: true, color: C.ch1 }, "Foundations of Strategic Planning and Strategic Management", { c: "11", center: true }],
    [{ c: "Chapter 2", bold: true, color: C.ch2 }, "Corporate Governance", { c: "18", center: true }],
    [{ c: "Chapter 3", bold: true, color: C.ch3 }, "Social Responsibility and Ethics in Strategic Management", { c: "14", center: true }],
    [{ c: "Chapter 4", bold: true, color: C.ch4 }, "Scanning the Environment", { c: "15", center: true }],
  ], [1700, W - 2700, 1000], { header: C.navy }),
  gap(260),
  BOX(C.navy, "How to read this file", [
    B("Each chapter goes **slide by slide**: first the **slide text** (as it appears on the slide), then a simple **explanation**, examples and exam tips."),
    B("After the slides, each chapter has a **chapter summary**, a full **“Explain the chapter” model answer**, key terms and a self-test."),
    B("Parts 5–8 give **every assignment, revision and Edugate question** with a model answer. Parts 9–11 give practice questions, a glossary and memory keys."),
    B("Words in {{yellow}} are key terms to use in exam answers. Labels show priority:", { after: 60 }),
    L("[[T:vhigh]]  [[T:high]]  [[T:imp]]  [[T:und]]  [[T:low]]  [[T:excl]]", { after: 30 }),
    L("[[T:hw]]  [[T:rev]]  [[T:extra]] (example added to help understanding; it is not on the slides)", { after: 0 }),
  ]),
);

// ======================= CONTENTS =======================
add(H1("Contents", C.navy));
add(T([
  ["Part", "Content"],
  [{ c: "0", center: true }, "Course map and expected exam structure"],
  [{ c: "1", center: true }, "Chapter 1 — Foundations of Strategic Planning and Strategic Management (slides 1–11)"],
  [{ c: "2", center: true }, "Chapter 2 — Corporate Governance (slides 1–18 + Corporate Structure figure)"],
  [{ c: "3", center: true }, "Chapter 3 — Social Responsibility and Ethics in Strategic Management (slides 1–14)"],
  [{ c: "4", center: true }, "Chapter 4 — Scanning the Environment (slides 1–15)"],
  [{ c: "5", center: true }, "Assignments 1–5 with model answers"],
  [{ c: "6", center: true }, "Revision 1 (Chapters 1–2): questions 1–11 with model answers"],
  [{ c: "7", center: true }, "Revision 2 (Chapters 3–4): questions 1–12 with model answers"],
  [{ c: "8", center: true }, "Edugate Pre-Question and Post-Question (True / False)"],
  [{ c: "9", center: true }, "Practice: 24 multiple-choice and 12 true/false questions with answer keys"],
  [{ c: "10", center: true }, "Glossary of key terms (A–Z)"],
  [{ c: "11", center: true }, "Memory keys and final checklist"],
], [900, W - 900], { header: C.navy, zebra: true }));

// ======================= PART 0 =======================
add(H1("Part 0 — Course Map and Expected Exam Structure", C.navy));
add(H2("How the four chapters connect", C.navy));
add(T([
  ["Chapter", "The question it answers", "Main idea"],
  [{ c: "1", center: true, bold: true, color: C.ch1 }, "How does an organization choose its strategy?", "Strategy, strategic management, its stages and benefits, history, decision support, digital tools, the 7-step decision figure."],
  [{ c: "2", center: true, bold: true, color: C.ch2 }, "Who decides and who monitors?", "Corporate governance: shareholders, board of directors, top management, and the relationships between them."],
  [{ c: "3", center: true, bold: true, color: C.ch3 }, "Is profit enough?", "Social responsibility (Friedman vs. Carroll), sustainability, stakeholders, ethics, moral relativism, Kohlberg, ethical approaches."],
  [{ c: "4", center: true, bold: true, color: C.ch4 }, "How does the organization study its environment?", "Environmental scanning, STEEP, climate risks, task environment, Porter's forces, strategic types, forecasting."],
], [1000, 3000, W - 4000], { header: C.navy, zebra: true }));
add(gap(60));
add(P("In one sentence: an organization **scans its environment** (Chapter 4), **chooses a strategy** through strategic management (Chapter 1), under the **control of a good governance structure** (Chapter 2), and makes sure the strategy is **socially responsible and ethical** (Chapter 3)."));
add(H2("Expected exam structure", C.navy));
add(T([
  ["Part", "Expected content", "How to prepare"],
  [{ c: "Multiple choice", bold: true }, "One multiple-choice question covering the four chapters.", "Definitions, lists and their order; Part 9 of this file."],
  [{ c: "Chapters 1 and 2", bold: true }, "“Explain the chapter” style questions. All the content of these two chapters is important.", "The full chapter essays, both figures, Revision 1 (Part 6)."],
  [{ c: "Chapters 3 and 4", bold: true }, "Two questions (10 marks) from the Revision 2 questions. Revision 2, Question 2 (Friedman) is excluded.", "All Revision 2 answers (Part 7), especially Question 8 (STEEP + Porter)."],
], [2000, 3900, W - 5900], { header: C.navy, zebra: true }));
add(gap(60));
add(TIP([
  "Exam answers are in English. Use the key terms of the slides, in simple and clear sentences.",
  "For “explain” questions: start with a definition, then the list or stages, then a short example or conclusion.",
  "For list questions: keep the order of the slides (for example Carroll: Economic → Legal → Ethical → Discretionary).",
]));

// ======================= CHAPTER 1 =======================
const c1 = C.ch1;
add(H1("Part 1 — Chapter 1: Foundations of Strategic Planning and Strategic Management", c1));
add(L("[[T:vhigh]] Everything in this chapter is important. Expect a question that asks you to explain the whole chapter."));
add(BOX(c1, "Chapter 1 in one paragraph", [P("Organizations face many pressures, so they need a roadmap, which is **strategy**. Chapter 1 explains what strategy is, what **strategic management** is, its three stages and four benefits, how it developed in four phases, and how **decision support** and **digital technologies** help managers choose. It ends with a **7-step figure** that shows how an organization reaches a strategic decision.", { after: 0 })], { fill: LIGHT.ch1 }));

add(H2("Slide 1 — Title", c1));
add(SLIDE(["Chapter 1", "Foundations of Strategic Planning and Strategic Management"], c1));

add(H2("Slides 2–3 — Central Idea [[T:high]]", c1));
add(SLIDE([
  "Today, most organizations try to survive, remain competitive, and respond effectively to various internal and external pressures such as globalization, digital transformation, competitions, entering global market, etc…",
  "Most of organizations understood the importance of having a work plan or roadmap (Strategy) in order to achieve their goals.",
  "In order to know exactly the best strategy that they need most of organizations started to: “scan their internal and external environment → define their mission → formulate strategy → use digital data and decision support tools to compare strategies → choose their strategic decision → implement and evaluate”.",
], c1));
add(H3("Explanation", c1));
add(P("Organizations today have three big aims: to {{survive}}, to stay {{competitive}}, and to respond well to {{internal and external pressures}}. The slide gives four examples of these pressures: {{globalization}} (the world becomes one big market), {{digital transformation}} (business moves to digital tools), {{competition}}, and {{entering global markets}}."));
add(P("Because of these pressures, organizations need a {{work plan}} or {{roadmap}}. This roadmap is called {{strategy}}. To find the best strategy, organizations follow six steps:"));
add(T([
  ["#", "Step", "Meaning"],
  [{ c: "1", center: true }, { c: "Scan the internal and external environment", bold: true }, "Study the organization itself (strengths, weaknesses) and the outside world (opportunities, threats)."],
  [{ c: "2", center: true }, { c: "Define the mission", bold: true }, "Say clearly why the organization exists and what it does."],
  [{ c: "3", center: true }, { c: "Formulate strategy", bold: true }, "Prepare possible strategies."],
  [{ c: "4", center: true }, { c: "Use digital data and decision support tools", bold: true }, "Compare the possible strategies with data and tools."],
  [{ c: "5", center: true }, { c: "Choose the strategic decision", bold: true }, "Select the best strategy."],
  [{ c: "6", center: true }, { c: "Implement and evaluate", bold: true }, "Put the strategy into action and check the results."],
], [500, 3600, W - 4100], { header: c1, zebra: true }));

add(H2("Slide 4 — 1.1 What is strategy? [[T:vhigh]] [[T:hw]] [[T:rev]]", c1));
add(SLIDE([
  "The long-term direction or a roadmap to move from current situation to future desired situation through achieving its goals and having more competitive advantages.",
  "In simple terms, strategy answers three questions:",
  "Where are we now? — The organization's current position.",
  "Where do we want to go? — The desired future position.",
  "How will we get there? — The actions and choices needed to reach that position.",
], c1));
add(H3("Explanation", c1));
add(P("{{Strategy}} is the {{long-term direction}} of the organization. It is like a map: it starts at the {{current situation}} and ends at the {{future desired situation}}. The organization moves along this map by achieving its goals and by building {{competitive advantages}} (things that make it better than its competitors)."));
add(T([
  ["Question", "What it means", "Example"],
  [{ c: "Where are we now?", bold: true }, "The current position", "We have 10% of the market."],
  [{ c: "Where do we want to go?", bold: true }, "The desired future position", "We want 30% of the market in five years."],
  [{ c: "How will we get there?", bold: true }, "The actions and choices", "New products, lower costs, online sales."],
], [2600, 3000, W - 5600], { header: c1, zebra: true }));
add(L("[[T:extra]] The examples in the table are added for understanding.", { size: 18 }));

add(H2("Slide 5 — 1.2 What is strategic management? [[T:vhigh]] [[T:hw]] [[T:rev]]", c1));
add(SLIDE([
  "The continuous process of analyzing, formulating, implementing, and evaluating strategies to achieve organizational goals.",
  "Stages of Strategic Management: Strategy formulation. Strategy implementation. Evaluation and control.",
], c1));
add(H3("Explanation", c1));
add(P("{{Strategic management}} is a {{continuous process}}. It never stops, because the environment keeps changing. It has four activities: {{analyzing}}, {{formulating}}, {{implementing}} and {{evaluating}} strategies. Its aim is to achieve the goals of the organization."));
add(T([
  ["Stage", "What happens"],
  [{ c: "1. Strategy formulation", bold: true }, "The organization studies its environment, sets its mission and objectives, and chooses a strategy."],
  [{ c: "2. Strategy implementation", bold: true }, "The organization puts the strategy into action: people, money, structure and programs."],
  [{ c: "3. Evaluation and control", bold: true }, "The organization measures the results, compares them with the goals, and corrects any problems."],
], [3000, W - 3000], { header: c1, zebra: true }));
add(gap(40));
add(P("**Strategy vs. strategic management:** strategy is the **plan**; strategic management is the **process** that makes the plan, applies it and controls it."));

add(H2("Slide 6 — 1.3 Why do organizations need strategic management? [[T:high]] [[T:rev]]", c1));
add(SLIDE(["Strategic management helps organizations: Establish clear long-term objectives. Identify opportunities and threats. Understand their strengths and weaknesses. Respond to environmental changes."], c1));
add(T([
  ["Benefit", "Simple meaning"],
  [{ c: "1. Establish clear long-term objectives", bold: true }, "Everyone knows the goals for the next years."],
  [{ c: "2. Identify opportunities and threats", bold: true }, "See chances and dangers in the outside environment."],
  [{ c: "3. Understand strengths and weaknesses", bold: true }, "Know what the organization does well and badly inside."],
  [{ c: "4. Respond to environmental changes", bold: true }, "Adapt quickly when the market, technology or law changes."],
], [3800, W - 3800], { header: c1, zebra: true }));
add(gap(40));
add(L("[[T:extra]] Benefits 2 and 3 together are the four parts of a **SWOT** analysis: Strengths, Weaknesses (inside), Opportunities, Threats (outside).", { size: 19 }));

add(H2("Slide 7 — The strategic-management model (figure) [[T:und]]", c1));
add(...IMG("ch1_sm_model.png", 560, "Figure 1.1 — Comprehensive strategic-management model (slide 7). The chapter numbers inside the boxes belong to the original textbook, not to this course."));
add(P("This figure shows the whole strategic-management process as one connected model:"));
add(N(1, "**Business vision and mission** — the starting point: what the organization wants to be and why it exists."));
add(N(2, "**The external assessment** (opportunities and threats) and **the internal assessment** (strengths and weaknesses) — the environmental scan."));
add(N(3, "**Strategies in action** and **strategy analysis and choice** — preparing and choosing strategies (formulation)."));
add(N(4, "**Implementing strategies**: management and marketing issues, then finance and accounting issues (implementation)."));
add(N(5, "**Strategy evaluation and governance** — checking results and controlling the process (evaluation and control)."));
add(N(6, "A **feedback loop** connects the end back to the start, because strategic management is continuous."));
add(N(7, "A bar above everything: **business ethics, environmental sustainability and social responsibility** — they affect every step (see Chapter 3)."));

add(H2("Slide 8 — 1.5 The historical evolution of strategic management [[T:imp]]", c1));
add(SLIDE([
  "Phase 1: Basic financial planning. Organizations focus primarily on annual budgets, expenditure, and financial control.",
  "Phase 2: Forecast-based planning. Organizations use forecasts to estimate future sales, demand, revenue, and costs.",
  "Phase 3: Externally oriented strategic planning. Organizations examine competitors, markets, customers, and external changes when developing plans.",
  "Phase 4: Strategic management. Organizations integrate environmental analysis, strategic choices, implementation, performance evaluation, and continuous adaptation.",
], c1));
add(T([
  ["Phase", "Focus", "Looks at"],
  [{ c: "1. Basic financial planning", bold: true }, "Annual budgets, expenditure, financial control", "Money only — one year"],
  [{ c: "2. Forecast-based planning", bold: true }, "Forecasts of sales, demand, revenue, costs", "The future (numbers)"],
  [{ c: "3. Externally oriented strategic planning", bold: true }, "Competitors, markets, customers, external changes", "The outside world"],
  [{ c: "4. Strategic management", bold: true }, "Analysis + choice + implementation + evaluation + adaptation", "Everything, continuously"],
], [3300, 3800, W - 7100], { header: c1, zebra: true }));
add(gap(40));
add(P("Each phase is **wider** than the one before it: from money, to forecasts, to the external environment, to one complete and continuous process."));

add(H2("Slide 9 — 1.6 What is decision support? [[T:high]] [[T:hw]]", c1));
add(SLIDE(["Decision support is defined as using information, analytical methods, models, and technology to help managers evaluate alternatives and make informed decisions.", "The system informs the decision; management remains responsible for the final choice."], c1));
add(P("{{Decision support}} uses four things — {{information}}, {{analytical methods}}, {{models}} and {{technology}} — to help managers {{evaluate alternatives}} and make {{informed decisions}} (decisions based on facts). The most important rule: {{the system informs the decision; management remains responsible for the final choice}}. A computer can suggest; a person decides."));

add(H2("Slide 10 — 1.7 How strategic management connects to digital technologies [[T:high]] [[T:rev]]", c1));
add(SLIDE([
  "Business Intelligence (BI): transforms data into meaningful reports and dashboards.",
  "Big Data Analytics: identifies patterns and relationships in large datasets.",
  "Artificial Intelligence (AI): supports prediction, classification, and the analysis of complex problems.",
  "Decision-Support Systems: helps managers compare alternatives and evaluate scenarios.",
  "Digital platforms: create new ways to reach customers, deliver value, and compete.",
], c1));
add(T([
  ["Technology", "What it does", "Example"],
  [{ c: "Business Intelligence (BI)", bold: true }, "Turns data into reports and dashboards", "A sales dashboard for managers"],
  [{ c: "Big Data Analytics", bold: true }, "Finds patterns in very large data", "Customer buying patterns"],
  [{ c: "Artificial Intelligence (AI)", bold: true }, "Prediction, classification, complex problems", "Predicting next month's demand"],
  [{ c: "Decision-Support Systems", bold: true }, "Compare alternatives and scenarios", "Comparing three expansion plans"],
  [{ c: "Digital platforms", bold: true }, "New ways to reach customers and compete", "An online store or mobile app"],
], [2900, 3500, W - 6400], { header: c1, zebra: true }));
add(L("[[T:extra]] The examples column is added for understanding.", { size: 18 }));

add(H2("Slide 11 — The strategic decision figure (7 steps) [[T:vhigh]] [[T:hw]]", c1));
add(P("This last figure is the most important part of Chapter 1. It was Assignment 4, Figure 1. Learn to draw it and to explain each step."));
add(...IMG("a4_fig1_decision_flow.png", 190, "Figure 1.2 — From strategic goal to action (slide 11; Assignment 4, Figure 1)"));
add(T([
  ["#", "Step", "Explanation"],
  [{ c: "1", center: true }, { c: "Strategic Goal", bold: true }, "Set the long-term goal, e.g. 30% of the market share."],
  [{ c: "2", center: true }, { c: "Measure Current Situation", bold: true }, "Find where we are now and how far we are from the goal."],
  [{ c: "3", center: true }, { c: "Collect Data and Analyze", bold: true }, "Collect data on sales, costs, competitors and customers, then analyze it."],
  [{ c: "4", center: true }, { c: "Reports", bold: true }, "Show the results in clear reports that managers can read easily."],
  [{ c: "5", center: true }, { c: "Decision Support", bold: true }, "Decision support systems use the reports to build scenarios and options."],
  [{ c: "6", center: true }, { c: "Top Management Choose best Strategy", bold: true }, "Top management compares the options and chooses the best one for its vision."],
  [{ c: "7", center: true }, { c: "Choose and Apply", bold: true }, "Put the chosen option into action, follow it up and check the results."],
], [500, 3300, W - 3800], { header: c1, zebra: true }));

add(H2("Chapter 1 — Full model answer: “Explain Chapter 1” [[T:vhigh]]", c1));
add(Q("Explain the foundations of strategic planning and strategic management."));
add(ANS("Model answer (six paragraphs)", [
  "Today, most organizations try to {{survive}}, stay {{competitive}}, and respond to internal and external pressures such as {{globalization}}, {{digital transformation}}, competition and entering global markets. For this reason, they understand that they need a work plan or a {{roadmap}} to achieve their goals. This roadmap is called strategy. To find the best strategy, organizations scan their internal and external environment, define their mission, formulate the strategy, use digital data and decision support tools to compare strategies, choose their strategic decision, and then implement and evaluate it.",
  "{{Strategy}} is the {{long-term direction}} or roadmap of an organization. It moves the organization from its {{current situation}} to the {{future situation}} that it wants, by achieving its goals and getting a {{competitive advantage}}. In simple words, strategy answers three questions: Where are we now? Where do we want to go? How will we get there?",
  "{{Strategic management}} is the {{continuous process}} of analyzing, formulating, implementing and evaluating strategies to achieve the goals of the organization. It has three stages: {{strategy formulation}}, {{strategy implementation}}, and {{evaluation and control}}. Organizations need strategic management because it helps them to establish {{clear long-term objectives}}, to identify {{opportunities and threats}}, to understand their {{strengths and weaknesses}}, and to {{respond to environmental changes}}.",
  "Strategic management developed in four phases. In the first phase, {{basic financial planning}}, organizations focused on annual budgets and financial control. In the second phase, {{forecast-based planning}}, they used forecasts of sales, demand, revenue and costs. In the third phase, {{externally oriented strategic planning}}, they studied competitors, markets and customers. In the fourth phase, {{strategic management}}, they joined environmental analysis, strategic choice, implementation, evaluation and continuous adaptation.",
  "Modern strategic management uses {{decision support}}, which means using information, analytical methods, models and technology to help managers evaluate alternatives. It also uses digital technologies: {{Business Intelligence}} turns data into reports and dashboards, {{Big Data Analytics}} finds patterns in large data, {{Artificial Intelligence}} supports prediction and classification, {{decision support systems}} compare alternatives and scenarios, and {{digital platforms}} create new ways to reach customers. The system informs the decision, but {{management remains responsible for the final choice}}.",
  "The last figure of the chapter shows the whole process. The organization sets a {{strategic goal}}, {{measures its current situation}}, {{collects and analyzes data}}, and writes the results in {{reports}}. Then {{decision support}} tools build scenarios, {{top management chooses the best strategy}}, and finally the organization {{chooses and applies}} it and checks the results. In conclusion, strategic management helps the organization to reach its goals in a planned and continuous way.",
]));
add(gap(60));
add(KEY(["1. Central idea: pressures → need a roadmap (6-step sequence).", "2. Strategy: long-term direction + 3 questions.", "3. Strategic management: continuous process + 3 stages + 4 benefits.", "4. Historical evolution: 4 phases.", "5. Decision support + 5 digital technologies + management decides.", "6. The 7-step figure + conclusion."]));
add(H2("Chapter 1 — Key terms", c1));
add(T([
  ["Term", "Definition"],
  ["Strategy", "The long-term direction or roadmap from the current situation to the desired future situation."],
  ["Strategic management", "The continuous process of analyzing, formulating, implementing and evaluating strategies."],
  ["Competitive advantage", "Something that makes an organization better than its competitors."],
  ["Strategy formulation", "Studying the environment and choosing a strategy."],
  ["Strategy implementation", "Putting the chosen strategy into action."],
  ["Evaluation and control", "Measuring results and correcting problems."],
  ["Decision support", "Using information, methods, models and technology to help managers evaluate alternatives."],
  ["Business Intelligence (BI)", "Turns data into meaningful reports and dashboards."],
  ["Big Data Analytics", "Finds patterns and relationships in large datasets."],
  ["Artificial Intelligence (AI)", "Supports prediction, classification and analysis of complex problems."],
  ["Digital platforms", "New ways to reach customers, deliver value and compete."],
], [2900, W - 2900], { header: c1, zebra: true }));
add(gap(60));
add(TEST(["What three questions does strategy answer?", "Define strategic management and list its three stages in order.", "List the four benefits of strategic management.", "Name the four phases of the historical evolution.", "Define decision support. Who makes the final choice?", "Name the five digital technologies and what each one does.", "Draw the 7-step figure and explain each step in one sentence."]));

// ======================= CHAPTER 2 =======================
const c2 = C.ch2;
add(H1("Part 2 — Chapter 2: Corporate Governance", c2));
add(L("[[T:vhigh]] Everything in this chapter is important. Expect a question that asks you to explain the whole chapter."));
add(BOX(c2, "Chapter 2 in one paragraph", [P("Chapter 1 explains **how** a strategy is chosen; Chapter 2 explains **who decides and who monitors**. **Corporate governance** is the relationship among the **shareholders** (owners), the **board of directors** (approves and monitors) and **top management** (runs the company and prepares the plan). The chapter explains the board's responsibilities, roles, members and election, and top management's responsibilities and planning styles.", { after: 0 })], { fill: LIGHT.ch2 }));

add(H2("Slide 1 — Title", c2));
add(SLIDE(["STRATEGIC MANAGEMENT & BUSINESS POLICY — Corporate Governance — Chapter 2"], c2));

add(H2("Slide 2 — Corporate governance: introduction [[T:vhigh]]", c2));
add(SLIDE(["Corporate governance establishes how decisions are made and monitored, while strategic management determines which direction the organization should take and how to achieve its goals."], c2));
add(P("Two ideas work together. {{Corporate governance}} answers: **how are decisions made, and who monitors them?** {{Strategic management}} answers: **which direction should we take, and how do we reach our goals?** Governance is the system of control; strategic management is the plan and its process."));

add(H2("Slides 3–5 — The three corporate parties [[T:vhigh]] [[T:hw]]", c2));
add(SLIDE([
  "1- The investor/shareholder participates in the profits of the enterprise without taking responsibility for the operations.",
  "2- Management runs the company without being responsible for personally providing the funds. E.g.: CEO.",
  "3- The board of directors, therefore, has an obligation to approve all decisions that might affect the long-run performance of the corporation. Set of internal and external directors.",
], c2));
add(T([
  ["Party", "What it does", "What it does NOT do"],
  [{ c: "Shareholders (investors)", bold: true }, "Own the company and share its profits.", "Do not run the daily operations."],
  [{ c: "Management (e.g., CEO)", bold: true }, "Runs the company every day.", "Does not provide the money from its own pocket."],
  [{ c: "Board of directors", bold: true }, "Must approve every decision that can affect long-run performance; has inside and outside directors.", "Does not run the daily work."],
], [2600, 4000, W - 6600], { header: c2, zebra: true }));
add(gap(40));
add(P("Why does the board exist? Because the **owners do not manage**, and the **managers do not own**. So a group is needed **between** them to protect the owners and to guide and control the managers. That group is the board (“therefore” on slide 5)."));

add(H2("Corporate Structure figure [[T:vhigh]] [[T:hw]]", c2));
add(P("This figure was Assignment 4, Figure 2. It shows how power moves between the three parties. Learn the four arrows."));
add(...IMG("a4_fig2_corporate_structure.png", 380, "Figure 2.1 — Corporate Structure (Assignment 4, Figure 2)"));
add(T([
  ["Arrow", "Direction", "Meaning"],
  [{ c: "Elect", bold: true }, "Shareholders → Board (down)", "Shareholders vote to choose the board members."],
  [{ c: "Answerable", bold: true }, "Board → Shareholders (up)", "The board is accountable to the shareholders."],
  [{ c: "Appoint and Monitor", bold: true }, "Board → Management (down)", "The board chooses top managers and watches their work."],
  [{ c: "Reports", bold: true }, "Management → Board (up)", "Management sends reports on results to the board."],
  [{ c: "Conducts Business", bold: true }, "Management → (down)", "Management runs the daily business of the company."],
], [2400, 3200, W - 5600], { header: c2, zebra: true }));

add(H2("Slide 6 — Corporate: three parts [[T:high]]", c2));
add(SLIDE(["Corporate: social interaction consists of 3 parts: capital, expertise (managers), and employees, to achieve the corporation's main goals.", "The term corporate governance refers to the relationship among these three groups in determining the direction and performance of the corporation."], c2));
add(P("A corporation is a {{social interaction}} of three parts: {{capital}} (the money of the shareholders), {{expertise}} (the managers) and {{employees}}. Corporate governance is the **relationship among these groups** in deciding the {{direction and performance}} of the corporation."));

add(H2("Slide 7 — Responsibilities of the board (general) [[T:vhigh]] [[T:rev]]", c2));
add(SLIDE(["The following are five board of directors' responsibilities, listed in order of importance: 1. Corporate leadership. 2. Approving and controlling the implementation of the strategic plan. 3. Predicting risks. 4. Sustainability."], c2));
add(T([
  ["#", "Responsibility", "Meaning"],
  [{ c: "1", center: true }, { c: "Corporate leadership", bold: true }, "Lead the corporation and set its general direction."],
  [{ c: "2", center: true }, { c: "Approving and controlling the implementation of the strategic plan", bold: true }, "Approve the plan, then control how it is implemented."],
  [{ c: "3", center: true }, { c: "Predicting risks", bold: true }, "Expect possible risks and prepare for them."],
  [{ c: "4", center: true }, { c: "Sustainability", bold: true }, "Make sure the company continues and succeeds in the long run."],
], [500, 4300, W - 4800], { header: c2, zebra: true }));
add(gap(40));
add(TIP(["The slide says “five” but lists **four** responsibilities. Write the four, in this order (memory key **L–A–R–S**)."]));

add(H2("Slides 8–10 — Roles of the board in strategic management (specific) [[T:vhigh]] [[T:rev]]", c2));
add(SLIDE([
  "1- Monitor: After the approval of the strategic plan, they start to monitor the implementation of the strategic plan.",
  "2- Evaluate: Review the decisions and actions and agree or disagree with them. Give them advice to enhance their decisions and tasks.",
  "3- Start and define: The management (e.g., CEO) can define a corporation's mission and specify strategic plans for the board of directors.",
], c2));
add(T([
  ["Role", "What the board does"],
  [{ c: "1. Monitor", bold: true }, "After approving the plan, it follows the implementation."],
  [{ c: "2. Evaluate", bold: true }, "Reviews management's decisions and actions; agrees or disagrees; gives advice to improve them."],
  [{ c: "3. Start and define", bold: true }, "Management (e.g., the CEO) defines the mission and specifies strategic plans for the board, which then reviews them."],
], [2600, W - 2600], { header: c2, zebra: true }));
add(gap(40));
add(P("**Responsibilities vs. roles:** the four responsibilities (L–A–R–S) are **general** — the whole job of the board. The three roles (M–E–S) are **specific** — the board's part in strategic management."));

add(H2("Slide 11 — Board of directors composition [[T:high]] [[T:rev]]", c2));
add(SLIDE(["The boards of most publicly owned corporations are composed of both inside and outside directors.", "Inside directors (sometimes called management directors) are typically officers or executives employed by the corporation.", "Outside directors (sometimes called non-management directors) may be executives of other firms but are not employees of the board's corporation."], c2));
add(T([
  ["Type", "Other name", "Who they are", "Value"],
  [{ c: "Inside directors", bold: true }, "Management directors", "Officers or executives employed by the corporation", "Know the company from inside"],
  [{ c: "Outside directors", bold: true }, "Non-management directors", "May be executives of other firms; not employees of this corporation", "Give an independent, objective view"],
], [1900, 2100, 3300, W - 7300], { header: c2, zebra: true }));
add(L("[[T:extra]] The “Value” column is added for understanding.", { size: 18 }));

add(H2("Slide 12 — Interlocking directorates [[T:high]] [[T:rev]]", c2));
add(SLIDE(["A direct interlocking directorate occurs when: two firms share a director; when an executive of one firm sits on the board of a second firm.", "An indirect interlock occurs when two corporations have interlocking directors (connected through a third firm).", "Interlocking directorates are useful for: gaining both inside information about an uncertain environment; objective expertise about potential strategies and tactics."], c2));
add(T([
  ["Type", "When it happens"],
  [{ c: "Direct interlocking directorate", bold: true }, "Two firms share the same director, OR an executive of one firm sits on the board of a second firm."],
  [{ c: "Indirect interlock", bold: true }, "Two corporations are connected because their directors also sit on the board of a third firm."],
], [3200, W - 3200], { header: c2, zebra: true }));
add(gap(40));
add(P("**Two benefits:** (1) {{inside information}} about an {{uncertain environment}}; (2) {{objective expertise}} about possible {{strategies and tactics}}."));

add(H2("Slide 13 — Nomination and election of board members [[T:imp]] [[T:hw]]", c2));
add(SLIDE(["Traditionally, the CEO of a corporation decided whom to invite to board membership and merely asked the shareholders for approval in the annual proxy statement. All nominees were usually elected."], c2));
add(P("In the **traditional** way, the CEO chose the candidates, and shareholders only approved them in the {{annual proxy statement}}; almost all nominees were elected. The risk: a board chosen by the CEO may not be **independent** and may not monitor the CEO well. This idea is central in Assignment 3 (Nuqul Group), where the shareholders accepted only some of the CEO's candidates and added their own representatives."));

add(H2("Slide 14 — The role of top management [[T:high]] [[T:rev]]", c2));
add(SLIDE(["The top management function is usually conducted by the CEO of the corporation in coordination with the COO (Chief Operating Officer) or president, executive vice president, and vice presidents of divisions and functional areas."], c2));
add(P("{{Top management}} = the {{CEO}} working with the {{COO}} (Chief Operating Officer) or president, the {{executive vice president}}, and the {{vice presidents}} of divisions and functional areas (for example marketing, finance, operations)."));

add(H2("Slides 15–16 — Responsibilities of top management [[T:vhigh]] [[T:rev]]", c2));
add(SLIDE([
  "The CEO, with the support of the rest of the top management team, must successfully handle two primary responsibilities that are crucial to the effective strategic management of the corporation: (1) provide executive leadership and a strategic vision and (2) manage the strategic planning process.",
  "Executive leadership is the directing of activities toward the accomplishment of corporate objectives.",
  "Strategic vision is a description of what the company is capable of becoming. It is often communicated in the company's mission and vision statements.",
  "Successful CEOs are noted for having a clear strategic vision, a strong passion for their company, and an ability to communicate with others.",
], c2));
add(T([
  ["Responsibility", "Meaning"],
  [{ c: "1. Provide executive leadership and a strategic vision", bold: true }, ["**Executive leadership:** directing activities toward the corporate objectives.", "**Strategic vision:** a description of what the company can become; shared in the mission and vision statements."]],
  [{ c: "2. Manage the strategic planning process", bold: true }, "Organize how the strategic plan is prepared (see slides 17–18)."],
], [3600, W - 3600], { header: c2, zebra: true }));
add(gap(40));
add(P("**A successful CEO** has three qualities: a {{clear strategic vision}}, a {{strong passion}} for the company, and the {{ability to communicate}} with others."));

add(H2("Slides 17–18 — Managing the strategic planning process [[T:vhigh]] [[T:rev]]", c2));
add(SLIDE([
  "As corporations adopt more of the characteristics of the learning organization, strategic planning initiatives can come from any part of an organization.",
  "Research suggests that bottom-up strategic planning may be most appropriate in multidivisional corporations operating in relatively stable environments but that top-down strategic planning may be most appropriate for firms operating in turbulent environments.",
  "Many large organizations have a strategic planning staff charged with supporting both top management and the business units in the strategic planning process. The staff's major responsibilities are to: 1. Identify and analyze companywide strategic issues, and suggest corporate strategic alternatives to top management. 2. Work as facilitators with business units to guide them through the strategic planning process.",
], c2));
add(T([
  ["", "Top-down planning", "Bottom-up planning"],
  [{ c: "Starts from", bold: true }, "Top management, then goes down to the units", "The business units, then goes up to top management"],
  [{ c: "Best for", bold: true }, "Firms in {{turbulent environments}} (fast change)", "{{Multidivisional corporations}} in {{relatively stable environments}}"],
], [1800, (W - 1800) / 2, (W - 1800) / 2], { header: c2 }));
add(gap(40));
add(P("In a {{learning organization}}, planning ideas can come from **any part** of the organization. The {{strategic planning staff}} has two duties: (1) identify and analyze **companywide strategic issues** and suggest **strategic alternatives** to top management; (2) work as **facilitators** with the business units to guide them through the planning process."));

add(H2("Chapter 2 — Full model answer: “Explain Chapter 2” [[T:vhigh]]", c2));
add(Q("Explain corporate governance and the roles of its main parties."));
add(ANS("Model answer (six paragraphs)", [
  "{{Corporate governance}} establishes how decisions are made and monitored, while strategic management decides the direction of the organization and how it achieves its goals. A corporation has three parts: {{capital}}, {{expertise}} (the managers) and {{employees}}. Corporate governance is the relationship among the main groups in determining the {{direction and performance}} of the corporation.",
  "There are three corporate parties. {{Shareholders}} share the profits of the company, but they are not responsible for the operations. {{Management}}, for example the CEO, runs the company, but it does not personally provide the funds. The {{board of directors}} has an obligation to {{approve all decisions}} that might affect the {{long-run performance}} of the corporation. The shareholders {{elect}} the board, and the board is {{answerable}} to them. The board {{appoints and monitors}} management, and management sends {{reports}} to the board and {{conducts the business}}.",
  "The board has four general responsibilities, in order of importance: {{corporate leadership}}, {{approving and controlling the implementation of the strategic plan}}, {{predicting risks}}, and {{sustainability}}. In strategic management, it has three specific roles. It {{monitors}} the implementation of the plan after approval. It {{evaluates}} the decisions of management, agrees or disagrees with them, and gives advice. In the third role, {{start and define}}, management such as the CEO defines the mission and specifies the strategic plans for the board.",
  "Most boards have {{inside directors}}, who are officers or executives of the corporation, and {{outside directors}}, who are not employees of the corporation. A {{direct interlocking directorate}} happens when two firms share a director, and an {{indirect interlock}} happens through a third firm. Interlocks give {{inside information}} about an uncertain environment and {{objective expertise}} about strategies. Traditionally, the CEO chose the board candidates and the shareholders only approved them.",
  "{{Top management}} is the CEO with the COO or president and the vice presidents. It has two primary responsibilities. The first is to provide {{executive leadership and a strategic vision}}. Executive leadership is directing activities toward corporate objectives, and strategic vision describes what the company can become. The second is to {{manage the strategic planning process}}. {{Top-down}} planning fits firms in {{turbulent environments}}, and {{bottom-up}} planning fits multidivisional corporations in {{stable environments}}. A {{strategic planning staff}} analyzes strategic issues, suggests alternatives to top management, and guides the business units.",
  "In conclusion, good corporate governance means that each party does its job. Shareholders own and elect, the board approves, monitors and evaluates, and management plans, runs the company and reports. When they work together, the corporation moves in the right direction and achieves long-term success.",
]));
add(gap(60));
add(KEY(["1. Definition + capital, expertise, employees.", "2. Three parties + the arrows of the Corporate Structure figure.", "3. Board: L–A–R–S responsibilities + M–E–S roles.", "4. Inside / outside directors + interlocking + nomination.", "5. Top management: 2 responsibilities + top-down / bottom-up + planning staff.", "6. Conclusion: who does what."]));
add(H2("Chapter 2 — Key terms", c2));
add(T([
  ["Term", "Definition"],
  ["Corporate governance", "How decisions are made and monitored; the relationship among the main groups in deciding the direction and performance of the corporation."],
  ["Shareholders", "Owners who share the profits but do not run the operations."],
  ["Board of directors", "Inside and outside directors who must approve all decisions that affect long-run performance."],
  ["Inside directors", "Management directors: officers or executives employed by the corporation."],
  ["Outside directors", "Non-management directors: not employees of the corporation."],
  ["Interlocking directorates", "Board connections between firms: direct (shared director) or indirect (through a third firm)."],
  ["Top management", "The CEO with the COO/president, executive VP and vice presidents."],
  ["Executive leadership", "Directing activities toward corporate objectives."],
  ["Strategic vision", "A description of what the company is capable of becoming."],
  ["Top-down planning", "Planning from top management down; best in turbulent environments."],
  ["Bottom-up planning", "Planning from the business units up; best for multidivisional firms in stable environments."],
  ["Strategic planning staff", "A team that analyzes strategic issues, suggests alternatives and guides business units."],
], [2900, W - 2900], { header: c2, zebra: true }));
add(gap(60));
add(TEST(["What is the difference between corporate governance and strategic management?", "Name the three parties and what each one does.", "Draw the Corporate Structure figure with all its arrows.", "List the four general responsibilities of the board in order, and the three roles.", "Inside vs. outside directors; direct vs. indirect interlock and their two benefits.", "What are the two primary responsibilities of top management?", "When is top-down planning best? When is bottom-up best?"]));

// ======================= CHAPTER 3 =======================
const c3 = C.ch3;
add(H1("Part 3 — Chapter 3: Social Responsibility and Ethics in Strategic Management", c3));
add(L("[[T:vhigh]] Questions on this chapter come from Revision 2 (Questions 1, 3, 4, 5, 6 and 11). Question 2 (Friedman) is excluded."));
add(BOX(c3, "Chapter 3 in one paragraph", [P("Is profit enough? No. **Social responsibility** means a company has duties beyond profit. The chapter compares **Friedman** (profit only) with **Carroll** (four responsibilities), explains **sustainability** and **stakeholder analysis**, then moves to **ethics**: reasons for unethical behavior, **moral relativism**, **Kohlberg's** levels, the **code of ethics**, and three **approaches to ethical decisions**.", { after: 0 })], { fill: LIGHT.ch3 }));

add(H2("Slide 1 — Title", c3));
add(SLIDE(["CHAPTER 03 — Social Responsibility and Ethics in Strategic Management — STRATEGIC MANAGEMENT & BUSINESS POLICY"], c3));

add(H2("Slide 2 — Social responsibility and its connection to strategic management [[T:vhigh]] [[T:rev]]", c3));
add(SLIDE(["Social Responsibility: A company has responsibilities beyond making profits. It should consider the impact of its decisions and activities on society, employees, customers, the environment, and other stakeholders.", "Connection to Strategic Management: Strategic decisions should not only focus on achieving company goals and profits, but also consider their impact on society and stakeholders."], c3));
add(P("{{Social responsibility}} = the company has duties {{beyond making profits}}. It must think about the {{impact}} of what it does on {{society}}, {{employees}}, {{customers}}, the {{environment}} and other {{stakeholders}}."));
add(P("**Connection to strategic management:** a strategic decision is not only about goals and profit. Managers must also ask: **how will this decision affect society and stakeholders?** So social responsibility becomes part of formulating, implementing and evaluating strategy."));
add(L("[[T:extra]] Example: a factory plans to move production to a cheaper place. Profit may rise, but the decision also affects workers who lose jobs and the local community.", { size: 19 }));

add(H2("Slide 3 — Friedman's traditional view [[T:excl]]", c3));
add(SLIDE(["Primary goal of business: The primary goal of business is profit maximization.", "Free-market economy: Supports a laissez-faire economy with minimum government regulation.", "Social responsibility: Argues against the concept of social responsibility."], c3));
add(P("Friedman's three points: (1) the main goal of business is {{profit maximization}}; (2) he supports a {{laissez-faire}} (free-market) economy with {{minimum government regulation}}; (3) he {{argues against social responsibility}}. The direct question on Friedman is excluded from the exam, but you need this view to compare it with Carroll."));

add(H2("Slide 4 — Carroll's four responsibilities of business [[T:vhigh]] [[T:rev]]", c3));
add(SLIDE(["Economic responsibility: Produce valuable goods and services to repay creditors and shareholders.", "Legal responsibility: Obey government laws.", "Ethical responsibility: Follow society's generally accepted beliefs about behavior.", "Discretionary responsibility: Assume purely voluntary obligations."], c3));
add(T([
  ["#", "Responsibility", "Meaning", "Example"],
  [{ c: "1", center: true }, { c: "Economic", bold: true }, "Produce valuable goods and services to repay creditors and shareholders", "Make good products and earn profit"],
  [{ c: "2", center: true }, { c: "Legal", bold: true }, "Obey government laws", "Pay taxes; follow labor law"],
  [{ c: "3", center: true }, { c: "Ethical", bold: true }, "Follow society's generally accepted beliefs about behavior", "Honest advertising"],
  [{ c: "4", center: true }, { c: "Discretionary", bold: true }, "Assume purely voluntary obligations", "Supporting a local school"],
], [500, 1800, 4100, W - 6400], { header: c3, zebra: true }));
add(gap(40));
add(P("The order is fixed: **Economic → Legal → Ethical → Discretionary** (memory key **E–L–E–D**). For Carroll, profit is **one of four** responsibilities; for Friedman, it is the **only** one."));
add(L("[[T:extra]] The examples column is added for understanding.", { size: 18 }));

add(H2("Slide 5 — Sustainability: more than environmental [[T:imp]] [[T:hw]]", c3));
add(SLIDE(["Sustainability goes beyond environmental concerns and involves various issues, concerns, and trade-offs.", "Issues — matters that sustainability involves. Concerns — areas that need attention. Trade-offs — balancing different interests by accepting a cost or giving up a benefit.", "These issues and trade-offs lead us to examine corporate stakeholders."], c3));
add(P("{{Sustainability}} is wider than protecting nature. It includes {{issues}} (topics), {{concerns}} (areas that need attention) and {{trade-offs}} (accepting a cost or giving up a benefit to balance different interests). Because different groups have different interests, sustainability leads us to study the {{stakeholders}}."));

add(H2("Slides 6–7 — Stakeholder analysis [[T:vhigh]] [[T:rev]]", c3));
add(SLIDE(["Stakeholder Analysis (3-Step Process): 01 Primary Stakeholders — identify groups that have a direct connection with the corporation. 02 Secondary Stakeholders — identify groups with an indirect stake who are affected by corporate activities. 03 Estimate Impact — estimate the effect on each stakeholder group from any strategic decision.", "Inviting Stakeholder Input: once impacts are identified, managers decide whether input should be invited into discussing strategic alternatives (management decision point).", "Inevitability of Dissatisfaction: given wide-ranging concerns, one or more groups will probably be dissatisfied — even if management tries to be socially responsible. Different groups may have different expectations."], c3));
add(T([
  ["Step", "What managers do", "Example groups"],
  [{ c: "1. Primary stakeholders", bold: true }, "Identify groups with a **direct** connection to the corporation", "Shareholders, employees, customers, suppliers"],
  [{ c: "2. Secondary stakeholders", bold: true }, "Identify groups with an **indirect** stake that are affected by the corporation", "Government, local community, media"],
  [{ c: "3. Estimate impact", bold: true }, "Estimate the effect of each strategic decision on each group", "—"],
], [2600, 3900, W - 6500], { header: c3, zebra: true }));
add(gap(40));
add(P("After the three steps, managers decide whether to {{invite stakeholder input}} into the discussion of strategic alternatives. Because groups have different expectations, {{one or more groups will probably be dissatisfied}}, even when management tries to be socially responsible."));
add(L("[[T:extra]] The example groups are added for understanding.", { size: 18 }));

add(H2("Slides 8–9 — Reasons for unethical behavior [[T:imp]] [[T:hw]]", c3));
add(SLIDE(["No Worldwide Standard: no global conduct standard exists. Cultural norms and values vary between countries, regions, and ethnic groups.", "Differences in Values: value gaps between business people and key stakeholders make it difficult for groups to understand each other's actions.", "Short-Term Financial Pressures: Short-term profits focus — the financial community heavily emphasizes quarterly profits performance. Pressure to “manage” profits — pushes executives into manipulating quarterly results to meet expectations. Market failure signals — failing targets signals trouble, causing stock prices to drop and alarming shareholders."], c3));
add(T([
  ["Reason", "Explanation"],
  [{ c: "1. No worldwide standard", bold: true }, "There is no global standard of conduct; norms and values differ between countries, regions and ethnic groups."],
  [{ c: "2. Differences in values", bold: true }, "Business people and stakeholders have different values, so they misunderstand each other's actions."],
  [{ c: "3. Short-term financial pressures", bold: true }, "Focus on quarterly profits → pressure to “manage” (manipulate) results → missing targets makes share prices fall and worries shareholders."],
], [3000, W - 3000], { header: c3, zebra: true }));

add(H2("Slide 10 — Moral relativism [[T:vhigh]] [[T:rev]]", c3));
add(SLIDE(["Definition: Morality depends on personal, social, or cultural standards, and there is no fixed way to decide which decision is better.", "1 Role Relativism: social roles have specific obligations and responsibilities.", "2 Social Group Relativism: morality depends on following the norms of a social group. A decision is acceptable if it is common practice (“everyone is doing it”).", "3 Cultural Relativism: morality depends on a particular culture or society. People should understand other cultures without judging their practices.", "4 Naïve Relativism: moral decisions are personal, and each person has the right to interpret situations and act according to their own moral values."], c3));
add(T([
  ["Type", "Meaning", "Key phrase"],
  [{ c: "1. Role relativism", bold: true }, "Each social role has its own obligations and responsibilities.", "“My job requires it.”"],
  [{ c: "2. Social group relativism", bold: true }, "Follow the norms of the group; acceptable if it is common practice.", "“Everyone is doing it.”"],
  [{ c: "3. Cultural relativism", bold: true }, "Morality depends on the culture; understand other cultures without judging.", "“It is normal in their culture.”"],
  [{ c: "4. Naïve relativism", bold: true }, "Moral decisions are personal; each person follows their own values.", "“It is my personal choice.”"],
], [2600, 4400, W - 7000], { header: c3, zebra: true }));
add(L("[[T:extra]] The key phrases (except “everyone is doing it”) are added for understanding.", { size: 18 }));

add(H2("Slide 11 — Kohlberg's levels of moral development [[T:vhigh]] [[T:rev]]", c3));
add(SLIDE(["Some business people may act unethically because they lack a well-developed sense of ethics.", "1 Preconventional Level: people focus on personal interests, rewards, and avoiding punishment.", "2 Conventional Level: people follow society's laws, rules, and norms.", "3 Principled Level: people follow their internal moral values and principles to decide right and wrong."], c3));
add(T([
  ["Level", "What guides the person"],
  [{ c: "1. Preconventional", bold: true }, "Personal interests, rewards, avoiding punishment"],
  [{ c: "2. Conventional", bold: true }, "Society's laws, rules and norms"],
  [{ c: "3. Principled", bold: true }, "Internal moral values and principles"],
], [3000, W - 3000], { header: c3, zebra: true }));

add(H2("Slide 12 — Encouraging ethical behavior: code of ethics [[T:imp]]", c3));
add(SLIDE(["Developing codes of ethics and providing guidelines for ethical behavior.", "Code of Ethics: a code of ethics defines expected employee behavior and promotes ethical behavior, especially at Kohlberg's conventional level."], c3));
add(P("Companies encourage ethics by writing a {{code of ethics}} and giving {{guidelines}}. The code tells employees **what behavior is expected**. It works best for people at Kohlberg's {{conventional level}}, because these people follow written rules."));

add(H2("Slides 13–14 — Ethics, morality and three approaches [[T:vhigh]] [[T:rev]]", c3));
add(SLIDE(["Ethics: accepted standards of behavior in a profession or occupation.", "Morality: personal behavior principles based on religious or philosophical beliefs.", "Three basic approaches: 1 Benefits Approach — choosing the action that produces the greatest good for the greatest number of people. 2 Individual Rights Approach — respecting the basic rights, freedom, privacy, and dignity of every individual. 3 Justice Approach — making decisions based on fairness, equality, and equal treatment.", "Three questions: 1 Utility — does it maximize satisfaction for all stakeholders? 2 Rights — does it respect the rights of the individuals involved? 3 Justice — is it consistent with the principles of justice?"], c3));
add(T([
  ["", "Ethics", "Morality"],
  [{ c: "Definition", bold: true }, "Accepted standards of behavior in a profession or occupation", "Personal behavior principles based on religious or philosophical beliefs"],
  [{ c: "Level", bold: true }, "Professional / group", "Personal"],
], [1800, (W - 1800) / 2, (W - 1800) / 2], { header: c3 }));
add(gap(60));
add(T([
  ["Approach", "Meaning", "Test question"],
  [{ c: "1. Benefits (utility)", bold: true }, "The greatest good for the greatest number of people", "Utility: does it maximize satisfaction for all stakeholders?"],
  [{ c: "2. Individual rights", bold: true }, "Respect the rights, freedom, privacy and dignity of every person", "Rights: does it respect the rights of the individuals involved?"],
  [{ c: "3. Justice", bold: true }, "Fairness, equality, equal treatment", "Justice: is it consistent with the principles of justice?"],
], [2400, 3600, W - 6000], { header: c3, zebra: true }));

add(H2("Chapter 3 — Full model answer: “Explain Chapter 3”", c3));
add(ANS("Model answer", [
  "This chapter shows that {{profit alone is not enough}}. {{Social responsibility}} means that a company has {{responsibilities beyond making profits}}, and it should consider the impact of its decisions on society, employees, customers, the environment and {{stakeholders}}. It is connected to strategic management because strategic decisions should also consider their {{impact on society}}. {{Friedman}} believes that the goal of business is only {{profit maximization}}, but {{Carroll}} believes that a company has four responsibilities: {{economic}}, {{legal}}, {{ethical}} and {{discretionary}}.",
  "{{Sustainability}} goes beyond the environment and includes issues, concerns and trade-offs. To understand the impact of its decisions, the company does a {{stakeholder analysis}}: it identifies the {{primary stakeholders}}, then the {{secondary stakeholders}}, and then it {{estimates the impact}} of each decision on each group. Managers may invite stakeholder input, but some groups will probably stay {{dissatisfied}}.",
  "{{Ethics}} are the accepted standards of behavior in a profession, while {{morality}} is personal principles based on religious or philosophical beliefs. Unethical behavior can happen because there is {{no worldwide standard}}, because of {{differences in values}}, and because of {{short-term financial pressures}}. {{Moral relativism}} means that morality depends on personal, social or cultural standards; its four types are {{role}}, {{social group}}, {{cultural}} and {{naïve}} relativism.",
  "{{Kohlberg}} describes three levels of moral development: {{preconventional}}, {{conventional}} and {{principled}}. A {{code of ethics}} promotes ethical behavior, especially at the conventional level. Finally, ethical decisions can follow three approaches: {{benefits}}, {{individual rights}} and {{justice}}, tested by the questions of utility, rights and justice. In conclusion, a successful company does not look only at profit; it respects its stakeholders and makes ethical strategic decisions.",
]));
add(H2("Chapter 3 — Key terms", c3));
add(T([
  ["Term", "Definition"],
  ["Social responsibility", "Responsibilities beyond making profits; considering the impact on society and stakeholders."],
  ["Profit maximization", "Friedman's view: the primary goal of business."],
  ["Carroll's responsibilities", "Economic, legal, ethical, discretionary."],
  ["Sustainability", "Goes beyond the environment: issues, concerns, trade-offs."],
  ["Primary stakeholders", "Groups with a direct connection to the corporation."],
  ["Secondary stakeholders", "Groups with an indirect stake that are affected by the corporation."],
  ["Ethics", "Accepted standards of behavior in a profession or occupation."],
  ["Morality", "Personal behavior principles based on religious or philosophical beliefs."],
  ["Moral relativism", "Morality depends on personal, social or cultural standards."],
  ["Code of ethics", "Defines expected employee behavior; helps most at the conventional level."],
], [2900, W - 2900], { header: c3, zebra: true }));
add(gap(60));
add(TEST(["Define social responsibility and explain its link to strategic management.", "List Carroll's four responsibilities in order with their meaning.", "What are the three steps of stakeholder analysis? What happens after them?", "Define moral relativism and its four types.", "Ethics vs. morality; the three approaches and three questions.", "Kohlberg's three levels; which level does a code of ethics help most?"]));

// ======================= CHAPTER 4 =======================
const c4 = C.ch4;
add(H1("Part 4 — Chapter 4: Scanning the Environment", c4));
add(L("[[T:vhigh]] Questions on this chapter come from Revision 2 (Questions 7–10 and 12). The most important slides are 3, 5, 7 and 12."));
add(BOX(c4, "Chapter 4 in one paragraph", [P("Chapter 1 says organizations **scan their environment** before choosing a strategy; Chapter 4 explains **how**. The organization monitors the **societal environment** (STEEP) and the natural environment (climate risks), analyzes the **task environment** through **industry analysis** (Porter's forces), groups firms into **strategic types**, gathers **competitive intelligence**, and uses **forecasting** to explore possible futures — all to **avoid strategic surprise**.", { after: 0 })], { fill: LIGHT.ch4 }));

add(H2("Slide 1 — Title", c4));
add(SLIDE(["Scanning the Environment: how organizations detect change, understand competition, and prepare for the future. Environmental scanning • Industry analysis • Forecasting. Based on Wheelen & Hunger, Strategic Management & Business Policy."], c4));
add(P("The chapter has three big topics: {{environmental scanning}}, {{industry analysis}} and {{forecasting}}."));

add(H2("Slide 2 — What is environmental scanning? [[T:vhigh]] [[T:rev]]", c4));
add(SLIDE(["Environmental scanning is the monitoring, evaluation, and dissemination of information from the external and internal environments to key people in the corporation.", "Purpose: avoid strategic surprise. Long-term value: support the corporation's long-term health.", "Scanning helps decision-makers recognize changes before they become threats."], c4));
add(P("Environmental scanning has three actions: {{monitoring}} (watching), {{evaluation}} (judging what is important) and {{dissemination}} (sharing) of information from the {{external and internal environments}} to {{key people}}. Its purpose is to {{avoid strategic surprise}} and to support the corporation's {{long-term health}}. It helps managers {{recognize changes before they become threats}}."));

add(H2("Slide 3 — External environment: STEEP [[T:vhigh]] [[T:rev]]", c4));
add(SLIDE(["Five broad forces shape the societal and natural environment.", "S Sociocultural — values, customs, and social behavior. T Technological — inventions and problem-solving innovation. E Economic — exchange of money, energy, materials, and information. E Ecological — natural resources, climate, and ecosystems. P Political–legal — power, laws, regulations, and protection."], c4));
add(T([
  ["Letter", "Force", "Meaning (slide)", "Example"],
  [{ c: "S", bold: true, center: true, color: c4 }, { c: "Sociocultural", bold: true }, "Values, customs, social behavior", "Healthy-living trend"],
  [{ c: "T", bold: true, center: true, color: c4 }, { c: "Technological", bold: true }, "Inventions, problem-solving innovation", "AI, e-commerce"],
  [{ c: "E", bold: true, center: true, color: c4 }, { c: "Economic", bold: true }, "Exchange of money, energy, materials, information", "Inflation, interest rates"],
  [{ c: "E", bold: true, center: true, color: c4 }, { c: "Ecological", bold: true }, "Natural resources, climate, ecosystems", "Water shortage, climate change"],
  [{ c: "P", bold: true, center: true, color: c4 }, { c: "Political–legal", bold: true }, "Power, laws, regulations, protection", "New tax or labor law"],
], [800, 2000, 3800, W - 6600], { header: c4, zebra: true }));
add(L("[[T:extra]] The examples column is added for understanding.", { size: 18 }));

add(H2("Slide 4 — Natural environment and sustainability [[T:imp]]", c4));
add(SLIDE(["Natural environment: physical resources, wildlife, and climate are part of the environment in which every firm operates.", "Sustainability: long-term survival depends not only on economic and social systems, but also on the natural ecosystem supporting the firm.", "Environmental conditions influence costs, operations, and long-term business viability."], c4));
add(P("The {{natural environment}} (resources, wildlife, climate) surrounds every firm. {{Sustainability}} here means that long-term survival needs a healthy {{natural ecosystem}}, not only healthy economic and social systems. Environmental conditions affect {{costs}}, {{operations}} and {{long-term business viability}}."));

add(H2("Slide 5 — Climate change: six business risks [[T:vhigh]] [[T:rev]]", c4));
add(SLIDE(["01 Regulatory — new environmental rules and compliance costs. 02 Supply chain — disruption to sourcing and delivery. 03 Product & technology — pressure to adapt products and processes. 04 Litigation — legal claims and liability. 05 Reputational — stakeholder perceptions and trust. 06 Physical — damage from extreme weather and climate."], c4));
add(T([
  ["#", "Risk", "Meaning"],
  [{ c: "1", center: true }, { c: "Regulatory", bold: true }, "New environmental rules and compliance costs"],
  [{ c: "2", center: true }, { c: "Supply chain", bold: true }, "Disruption to sourcing and delivery"],
  [{ c: "3", center: true }, { c: "Product and technology", bold: true }, "Pressure to adapt products and processes"],
  [{ c: "4", center: true }, { c: "Litigation", bold: true }, "Legal claims and liability"],
  [{ c: "5", center: true }, { c: "Reputational", bold: true }, "Stakeholder perceptions and trust"],
  [{ c: "6", center: true }, { c: "Physical", bold: true }, "Damage from extreme weather and climate"],
], [500, 3000, W - 3500], { header: c4, zebra: true }));

add(H2("Slide 6 — Task environment and issues priority matrix [[T:high]]", c4));
add(SLIDE(["Task environment: groups that directly affect the corporation and are affected by it. Firms examine these groups through industry analysis and internal reports.", "Issues priority matrix: 1 Identify likely trends in natural, societal, and task environments. 2 Estimate the probability of each trend (low, medium, high). 3 Assess the potential impact on the corporation (low to high).", "The goal is to focus attention on high-impact external strategic factors."], c4));
add(P("The {{task environment}} = groups that **directly affect** the corporation and **are affected** by it (for example customers, suppliers, competitors). Firms study it through {{industry analysis}} and {{internal reports}}."));
add(P("The {{issues priority matrix}} has three steps: (1) identify likely {{trends}}; (2) estimate the {{probability}} of each trend (low, medium, high); (3) assess its {{impact}} on the corporation (low to high). The goal: focus on the {{high-impact external strategic factors}}."));

add(H2("Slide 7 — Industry analysis: Porter's competitive forces [[T:vhigh]] [[T:rev]]", c4));
add(SLIDE(["Porter's framework examines the pressures that determine competition in an industry.", "Threat of new entrants · Buyer power · Rivalry among existing firms · Supplier power · Threat of substitutes · Other stakeholders.", "The chapter adds other stakeholders as a sixth force."], c4));
add(porterCh4(), gap(80));
add(P("In the **center** is {{rivalry among existing firms}}. Around it are the {{threat of new entrants}}, the {{threat of substitutes}}, {{buyer power}} and {{supplier power}}. Porter's original model has **five** forces; the chapter adds {{other stakeholders}} as a **sixth force**."));
add(L("[[T:extra]] Examples of other stakeholders: governments, unions, local communities, creditors.", { size: 19 }));

add(H2("Slides 8–9 — The forces in detail [[T:high]]", c4));
add(SLIDE(["Threat of new entrants: entry barriers include economies of scale, product differentiation, capital requirements, switching costs, distribution access, size-independent cost disadvantages, and government policy.", "Rivalry among existing firms: rivalry is influenced by the number of competitors, industry growth, product characteristics, fixed costs, capacity, exit barriers, and diversity of rivals.", "Substitutes: different-looking products or services may satisfy the same customer need. Their availability limits industry attractiveness.", "Buyer power: buyers are stronger when they purchase large volumes, face low switching costs, have many supplier options, or can produce inputs themselves.", "Supplier power: suppliers are stronger when few dominate, inputs are unique, switching is costly, substitutes are scarce, or suppliers can integrate forward."], c4));
add(T([
  ["Force", "Key points"],
  [{ c: "Threat of new entrants", bold: true }, ["Low when **entry barriers** are high. The seven barriers:", "economies of scale · product differentiation · capital requirements · switching costs · access to distribution channels · cost disadvantages independent of size · government policy"]],
  [{ c: "Rivalry among existing firms", bold: true }, "Depends on: number of competitors · industry growth · product characteristics · fixed costs · capacity · exit barriers · diversity of rivals"],
  [{ c: "Threat of substitutes", bold: true }, "Different products that satisfy the **same need** (e.g., tea vs. coffee); they limit industry attractiveness."],
  [{ c: "Buyer power (strong when…)", bold: true }, "buyers purchase large volumes · face low switching costs · have many supplier options · can produce the inputs themselves"],
  [{ c: "Supplier power (strong when…)", bold: true }, "few suppliers dominate · inputs are unique · switching is costly · substitutes are scarce · suppliers can integrate forward"],
], [2800, W - 2800], { header: c4, zebra: true }));
add(L("[[T:extra]] The tea vs. coffee example is added for understanding.", { size: 18 }));

add(H2("Slide 10 — Industry evolution and international scope [[T:low]]", c4));
add(SLIDE(["Industry evolution: Fragmented — many small competitors, none with a large share. Consolidated — a few large firms dominate and seek differentiation. Industry life-cycle changes help explain shifts in competitive forces.", "International industries: Multidomestic — strategies differ by country. Regional — activities coordinated across regions. Global — worldwide operations with limited local adaptation.", "Industry scope depends on global coordination pressure versus local responsiveness."], c4));
add(T([
  ["Concept", "Meaning"],
  [{ c: "Fragmented industry", bold: true }, "Many small competitors; none has a large share."],
  [{ c: "Consolidated industry", bold: true }, "A few large firms dominate and seek differentiation."],
  [{ c: "Multidomestic", bold: true }, "Strategies differ by country."],
  [{ c: "Regional", bold: true }, "Activities coordinated across regions."],
  [{ c: "Global", bold: true }, "Worldwide operations with limited local adaptation."],
], [2800, W - 2800], { header: c4, zebra: true }));
add(gap(40));
add(P("Changes in the {{industry life cycle}} explain why the competitive forces change. The international scope of an industry depends on {{global coordination pressure}} versus {{local responsiveness}}."));

add(H2("Slide 11 — International risk and strategic groups [[T:low]]", c4));
add(SLIDE(["International risk assessment: countries differ in economic, technological, political–legal, and sociocultural conditions. Companies assess investment risk through information networks, systems, or consultants.", "Strategic groups: a strategic group contains firms that pursue similar strategies using similar resources. Comparing these groups helps explain competition within an industry.", "Multinational corporations manage significant assets and activities across multiple countries."], c4));
add(P("**International risk assessment:** countries differ in their economic, technological, political–legal and sociocultural conditions, so companies assess {{investment risk}} using information networks, systems or consultants. **Strategic group:** firms that follow {{similar strategies}} with {{similar resources}}; comparing groups explains competition inside an industry. {{Multinational corporations}} manage large assets and activities in many countries."));

add(H2("Slide 12 — Four strategic types [[T:vhigh]] [[T:rev]]", c4));
add(SLIDE(["Defenders: narrow product lines; emphasize efficiency in existing operations.", "Prospectors: broad product lines; emphasize innovation and market opportunities.", "Analyzers: operate in both stable and changing product-market areas.", "Reactors: lack a consistent relationship among strategy, structure, and culture."], c4));
add(T([
  ["Type", "Product lines", "Focus"],
  [{ c: "Defenders", bold: true }, "Narrow", "Efficiency in existing operations"],
  [{ c: "Prospectors", bold: true }, "Broad", "Innovation and market opportunities"],
  [{ c: "Analyzers", bold: true }, "Both", "Stable AND changing product-market areas"],
  [{ c: "Reactors", bold: true }, "No clear pattern", "No consistent link among strategy, structure and culture — they only react"],
], [2200, 2000, W - 4200], { header: c4, zebra: true }));

add(H2("Slide 13 — Hypercompetition and key success factors [[T:low]]", c4));
add(SLIDE(["Hypercompetition: as industries become more complex, dynamic, and global, advantages are less durable. Firms need current knowledge and willingness to replace an existing advantage with a better one.", "Key success factors: variables that significantly affect competitive position in an industry. An industry matrix summarizes these factors and helps compare firms. Success factors vary by industry."], c4));
add(P("{{Hypercompetition}}: in complex, dynamic and global industries, competitive advantages do not last long, so firms must keep their knowledge current and be ready to **replace an advantage with a better one**. {{Key success factors}}: the variables that strongly affect a firm's competitive position; an {{industry matrix}} summarizes them and compares firms. They differ from industry to industry."));

add(H2("Slide 14 — Competitive intelligence and forecasting [[T:imp]]", c4));
add(SLIDE(["Competitive intelligence: a formal program for gathering information about competitors. It examines their goals, customer value, and target customers. The Internet and external information sources support monitoring.", "Forecasting: scanning reveals current conditions and trends; forecasting explores possible futures. Results depend on assumptions, and faulty assumptions are a major source of error."], c4));
add(P("{{Competitive intelligence}} is a **formal program** to collect information about competitors: their {{goals}}, the {{value they give customers}} and their {{target customers}}, using the Internet and external sources. {{Forecasting}} looks at **possible futures**, while scanning looks at the **present**. Forecasts depend on {{assumptions}}; wrong assumptions are a major source of error."));

add(H2("Slide 15 — Forecasting techniques and industry scenarios [[T:high]]", c4));
add(SLIDE(["Useful techniques: Brainstorming · Expert opinion · Statistical modeling · Prediction markets · Trend extrapolation · Scenario writing.", "Industry scenario process: 1 Examine natural and societal shifts. 2 Identify uncertainties in the six forces. 3 Form plausible assumptions and consistent scenarios. 4 Analyze industry conditions and competitive advantage. 5 Predict rivals' responses and select key scenarios for strategy.", "Forecasting describes what could happen, not what certainly will happen."], c4));
add(T([
  ["Technique", "Simple meaning"],
  [{ c: "Brainstorming", bold: true }, "A group produces many ideas about the future without judging them at first."],
  [{ c: "Expert opinion", bold: true }, "Ask specialists in the field to estimate future developments."],
  [{ c: "Statistical modeling", bold: true }, "Use statistics and past data to predict."],
  [{ c: "Prediction markets", bold: true }, "People “bet” on future events; prices show the expected result."],
  [{ c: "Trend extrapolation", bold: true }, "Extend a current trend into the future."],
  [{ c: "Scenario writing", bold: true }, "Write several possible stories of the future."],
], [2800, W - 2800], { header: c4, zebra: true }));
add(L("[[T:extra]] The slide lists only the names; the meanings are added for understanding.", { size: 18 }));
add(gap(40));
add(P("**Industry scenario process:** (1) examine natural and societal shifts; (2) identify uncertainties in the six forces; (3) form plausible assumptions and consistent scenarios; (4) analyze industry conditions and competitive advantage; (5) predict rivals' responses and select key scenarios for strategy. **Rule:** forecasting describes {{what could happen}}, not what certainly will happen."));

add(H2("Chapter 4 — Full model answer: “Explain Chapter 4”", c4));
add(ANS("Model answer", [
  "{{Environmental scanning}} is the {{monitoring, evaluation, and dissemination of information}} from the external and internal environments to {{key people}} in the corporation. Its purpose is to {{avoid strategic surprise}} and to support the {{long-term health}} of the company. The external environment has two types: the {{societal environment}} and the {{task environment}}.",
  "The societal environment is studied with {{STEEP}}: {{sociocultural}}, {{technological}}, {{economic}}, {{ecological}} and {{political-legal}} forces. The natural environment matters too: {{climate change}} creates six risks — {{regulatory}}, {{supply chain}}, {{product and technology}}, {{litigation}}, {{reputational}} and {{physical}}.",
  "The task environment includes the groups that directly affect the corporation and are affected by it. It is studied through {{industry analysis}} with {{Porter's framework}}: {{rivalry among existing firms}} in the center, the {{threat of new entrants}}, the {{threat of substitutes}}, {{buyer power}} and {{supplier power}}, plus {{other stakeholders}} as a sixth force. An {{issues priority matrix}} helps managers focus on high-probability, high-impact trends.",
  "Firms can be grouped into four {{strategic types}}: {{defenders}}, {{prospectors}}, {{analyzers}} and {{reactors}}. Companies also use {{competitive intelligence}} to study competitors and {{forecasting}} to explore possible futures, with techniques such as {{brainstorming}}, {{expert opinion}} and {{scenario writing}}. In conclusion, scanning helps managers see changes early and choose the right strategy.",
]));
add(H2("Chapter 4 — Key terms", c4));
add(T([
  ["Term", "Definition"],
  ["Environmental scanning", "Monitoring, evaluation and dissemination of information to key people."],
  ["Societal environment", "Broad forces that affect all firms (STEEP)."],
  ["Task environment", "Groups that directly affect the corporation and are affected by it."],
  ["Issues priority matrix", "Trends × probability × impact, to focus on high-impact factors."],
  ["Porter's framework", "The forces that determine competition in an industry (+ other stakeholders)."],
  ["Entry barriers", "Obstacles that make it hard for new firms to enter an industry."],
  ["Strategic group", "Firms with similar strategies and similar resources."],
  ["Hypercompetition", "Advantages do not last; firms must keep replacing them."],
  ["Key success factors", "Variables that strongly affect competitive position."],
  ["Competitive intelligence", "A formal program to gather information about competitors."],
  ["Forecasting", "Exploring possible futures; depends on assumptions."],
], [2900, W - 2900], { header: c4, zebra: true }));
add(gap(60));
add(TEST(["Define environmental scanning and its purpose.", "Name the five STEEP forces with their meanings.", "List the six climate-change business risks.", "Draw Porter's framework with the sixth force; when are buyers and suppliers strong?", "Give three entry barriers.", "Explain the four strategic types.", "Name the six forecasting techniques and the five steps of the scenario process."]));

// ======================= PART 5: ASSIGNMENTS =======================
const SOLVED = JSON.parse(fs.readFileSync(path.join(__dirname, "solved_answers.json"), "utf8"));
const S = (file, from, to) => SOLVED[file].slice(from, to + 1);
const nv = C.navy;
add(H1("Part 5 — Assignments 1–5 with Model Answers", nv));
add(P("These are the five assignments of the course with the submitted model answers. Exam questions are often written from the assignments, so learn the ideas and the key terms of each answer."));
add(T([
  ["Assignment", "Chapter", "Topic"],
  [{ c: "1", center: true }, { c: "1", center: true }, "Define strategy and strategic management; explain the “pitfalls” statement"],
  [{ c: "2", center: true }, { c: "1 + 2", center: true }, "How an organization chooses its strategic plan, and the role of the board"],
  [{ c: "3", center: true }, { c: "2", center: true }, "Case study: Nuqul Group (board formation and plan approval)"],
  [{ c: "4", center: true }, { c: "1 + 2", center: true }, "Explain two figures: the 7-step decision figure and the Corporate Structure"],
  [{ c: "5", center: true }, { c: "3", center: true }, "Why a strategic plan should include social responsibility, stakeholders and ethics"],
], [1400, 1200, W - 2600], { header: nv, zebra: true }));

add(H2("Assignment 1 (Chapter 1) [[T:hw]]", C.ch1));
add(Q("Q1. Define strategy and strategic management. [[T:vhigh]]"));
add(ANS("Model answer", S("Assignment1_ Ehsan ahmed.docx", 4, 4)));
add(gap(60));
add(Q("Q2. Explain the following statement: “Most organizations that adopt a new strategic plan encounter pitfalls due to various internal and external factors.” [[T:imp]]"));
add(ANS("Model answer", S("Assignment1_ Ehsan ahmed.docx", 8, 8)));
add(L("[[T:extra]] The examples of internal and external factors are not on the slides.", { size: 18 }));

add(H2("Assignment 2 (Chapters 1 and 2) [[T:hw]]", C.ch2));
add(Q("Q1. How does an organization choose the most appropriate strategic plan to achieve its objectives, and what role does the board of directors play in reviewing and approving the plan? (At least one full page; explain the relationships and responsibilities of all relevant parties.) [[T:high]]"));
add(ANS("Model answer (six paragraphs)", S("Assignment2_ Ehsan ahmed.docx", 6, 11)));
add(gap(60));
add(KEY(["1. Steps: goal → measure → scan → data → reports → decision support → top management chooses.", "2. Parties: shareholders elect → board appoints and monitors → management reports.", "3. Top management: 2 responsibilities + planning staff + top-down / bottom-up.", "4. Board: approve → evaluate (agree, disagree, advise) → risks and sustainability → monitor.", "5. After approval: reports → update → continuous process.", "6. Conclusion: who does what."]));

add(H2("Assignment 3 (Chapter 2) — Case: Nuqul Group [[T:hw]]", C.ch2));
add(BOX(C.ch2, "Case study: Strengthening Strategic Leadership at Nuqul Group", S("Assignment3_ Ehsan ahmed.docx", 4, 8).map((p, i, a) => en(p, { after: i === a.length - 1 ? 0 : 80, size: 20 })), { fill: "FFFFFF", split: true }));
add(gap(80));
add(Q("Q1. Analyze the case from a corporate governance perspective. Discuss the roles and responsibilities of the CEO, shareholders, and Board of Directors in proposing, selecting, and approving Board members. Explain why shareholders accepted some of the CEO's recommendations while introducing additional representatives, and discuss the importance of shareholder representation and the relationship between the CEO and the Board of Directors. [[T:imp]]"));
add(ANS("Model answer", S("Assignment3_ Ehsan ahmed.docx", 11, 14)));
add(gap(60));
add(Q("Q2. Evaluate the Board of Directors' decision to approve the CEO's strategic plan. [[T:imp]]"));
add(ANS("Model answer", S("Assignment3_ Ehsan ahmed.docx", 17, 20)));
add(gap(60));
add(KEY(["Q1: CEO proposes → shareholders decide (board is answerable to them) → not all accepted, to keep the board independent → representation protects owners; CEO–board = guidance, control and cooperation.", "Q2 (Evaluate) = O–R–W–C: Opinion → Reasons (two conditions; JD 100,000 limit = predicting risks) → Weak point (slow funding) → Conclusion (balanced)."]));

add(H2("Assignment 4 (Chapters 1 and 2) — Explain the figures [[T:vhigh]] [[T:hw]]", C.ch1));
add(Q("Figure 1. Explain the following figure."));
add(...IMG("a4_fig1_decision_flow.png", 160, "Assignment 4, Figure 1"));
add(ANS("Model answer", S("Assignment4_ Ehsan ahmed.docx", 4, 4)));
add(gap(80));
add(Q("Figure 2. Explain the following figure."));
add(...IMG("a4_fig2_corporate_structure.png", 340, "Assignment 4, Figure 2"));
add(ANS("Model answer", S("Assignment4_ Ehsan ahmed.docx", 6, 6)));
add(L("Tip: also mention that the Board is **answerable** to the shareholders and that management **conducts business** — both arrows are in the figure.", { size: 19 }));

add(H2("Assignment 5 (Chapter 3) [[T:hw]]", C.ch3));
add(Q("Q1. Why is it important for organizations to adopt a strategic plan that emphasizes social responsibility, considers the interests and satisfaction of all stakeholders, and promotes ethical decision-making in order to contribute to an organization's long-term success and sustainability? (At least one full page.) [[T:high]]"));
add(ANS("Model answer (six paragraphs)", S("Assignment5_ Ehsan ahmed.docx", 5, 10)));
add(gap(60));
add(KEY(["1. Meaning: plan = roadmap; social responsibility goes beyond profits.", "2. Friedman (profit only) vs. Carroll (economic, legal, ethical, discretionary).", "3. Stakeholders: primary + secondary; what each group gives and expects.", "4. Stakeholder analysis: 3 steps + invite input + some groups dissatisfied.", "5. Ethics: 3 reasons for unethical behavior → code of ethics → utility, rights, justice.", "6. Sustainability (issues, concerns, trade-offs) → trust, sustainability, performance."]));

// ======================= PART 6: REVISION 1 =======================
add(H1("Part 6 — Revision 1 (Chapters 1 and 2): Model Answers", nv));
add(P("[[T:rev]] Eleven review questions: 1–5 on Chapter 1, 6–11 on Chapter 2."));
const R1 = SOLVED["Revision CH1, CH2_ Ehsan ahmed.docx"];
for (let k = 0; k < 11; k++) {
  const qi = 2 + k * 3;
  add(Q(R1[qi].replace(/\?$/, "") + (k === 4 ? " [[T:vhigh]]" : " [[T:high]]")));
  add(ANS("Model answer", [R1[qi + 2]]));
  add(gap(60));
}

// ======================= PART 7: REVISION 2 =======================
add(H1("Part 7 — Revision 2 (Chapters 3 and 4): Model Answers", nv));
add(P("[[T:rev]] Twelve review questions. Questions 1–6 and 11 are on Chapter 3; questions 7–10 on Chapter 4; question 12 joins Chapters 2, 3 and 4. Question 2 is excluded from the exam."));
add(Q("Q1. What is social responsibility, and how is it connected to strategic management? [[T:vhigh]]"));
add(ANS("Model answer", [
  "{{Social responsibility}} means that a company has {{responsibilities beyond making profits}}. It should consider the {{impact of its decisions and activities}} on society, employees, customers, the environment, and other stakeholders.",
  "Social responsibility is connected to strategic management because {{strategic decisions}} should not only focus on achieving company goals and profits. They should also consider their {{impact on society and stakeholders}}. So, when managers formulate, implement and evaluate a strategy, they should think about all the groups that the strategy will affect. This helps the company to build trust and to succeed in the long run.",
]));
add(gap(60));
add(Q("Q2. What are the business responsibilities based on Friedman's traditional view? [[T:excl]]"));
add(ANS("Short answer (for understanding only)", ["According to Friedman, the primary goal of business is {{profit maximization}}. He supports a free-market ({{laissez-faire}}) economy with minimum government regulation, and he argues against the concept of social responsibility."]));
add(gap(60));
add(Q("Q3. What are the business responsibilities based on Carroll's view? [[T:vhigh]]"));
add(ANS("Model answer", ["Carroll explains that business management has {{four responsibilities}}. The first is the {{economic responsibility}}: to produce valuable goods and services so that the company can repay its creditors and shareholders. The second is the {{legal responsibility}}: to obey government laws. The third is the {{ethical responsibility}}: to follow society's generally accepted beliefs about behavior. The fourth is the {{discretionary responsibility}}: to assume purely voluntary obligations, for example helping the community. This view is wider than the traditional view, because profit is only one of the four responsibilities."]));
add(gap(60));
add(Q("Q4. What are the steps of the stakeholder analysis process? [[T:vhigh]]"));
add(ANS("Model answer", [
  "Stakeholder analysis has three steps. First, managers {{identify the primary stakeholders}}, which are the groups that have a {{direct connection}} with the corporation, such as shareholders, employees, customers and suppliers. Second, they {{identify the secondary stakeholders}}, which are the groups with an {{indirect stake}} that are still affected by the activities of the corporation, such as the government, the local community and the media. Third, they {{estimate the effect}} of any strategic decision on each stakeholder group.",
  "After these steps, managers decide whether they should {{invite stakeholder input}} into discussing the strategic alternatives. Because the groups have different expectations, {{one or more groups will probably be dissatisfied}}, even when management tries to be socially responsible.",
]));
add(gap(60));
add(Q("Q5. What is moral relativism, and what are its main types? [[T:vhigh]]"));
add(ANS("Model answer", ["{{Moral relativism}} means that morality depends on {{personal, social, or cultural standards}}, and there is {{no fixed way}} to decide which decision is better. It has four main types. {{Role relativism}} means that social roles have specific obligations and responsibilities. {{Social group relativism}} means that morality depends on following the norms of a social group, so a decision is acceptable if it is common practice: “everyone is doing it.” {{Cultural relativism}} means that morality depends on a particular culture or society, so people should understand other cultures without judging their practices. {{Naïve relativism}} means that moral decisions are personal, and each person has the right to interpret situations and act according to their own moral values."]));
add(gap(60));
add(Q("Q6. What is ethics, and what are the three basic approaches to ethical decision making? [[T:vhigh]]"));
add(ANS("Model answer", [
  "{{Ethics}} are the {{accepted standards of behavior}} in a profession or occupation. They are different from {{morality}}, which is personal behavior principles based on religious or philosophical beliefs.",
  "There are three basic approaches to ethical decision making. The {{benefits approach}} chooses the action that produces the {{greatest good for the greatest number of people}}. The {{individual rights approach}} respects the {{basic rights, freedom, privacy, and dignity}} of every individual. The {{justice approach}} makes decisions based on {{fairness, equality, and equal treatment}}. Managers can test a decision with three questions: {{Utility}}, {{Rights}} and {{Justice}}.",
]));
add(gap(60));
add(Q("Q7. What is environmental scanning? [[T:vhigh]]"));
add(ANS("Model answer", ["{{Environmental scanning}} is the {{monitoring, evaluation, and dissemination of information}} from the {{external and internal environments}} to {{key people}} in the corporation. Its purpose is to help the company {{avoid strategic surprise}} and to support its {{long-term health}}. Scanning helps decision makers to recognize changes {{before they become threats}}. It includes the societal environment (STEEP), the natural environment, and the task environment, which the company studies through industry analysis."]));
add(gap(60));
add(Q("Q8. What are the two types of external environment: the societal environment (STEEP analysis) and the task environment (Porter's framework)? [[T:vhigh]]"));
add(ANS("Model answer (six paragraphs)", [
  "The external environment of a company has two types: the {{societal environment}} and the {{task environment}}. The societal environment includes broad forces that affect all companies. The task environment includes the groups that {{directly affect the corporation and are affected by it}}.",
  "The societal environment is studied with {{STEEP analysis}}, which includes five broad forces. {{Sociocultural}} forces are values, customs, and social behavior. {{Technological}} forces are inventions and problem-solving innovation. {{Economic}} forces are the exchange of money, energy, materials, and information. {{Ecological}} forces are natural resources, climate, and ecosystems. {{Political-legal}} forces are power, laws, regulations, and protection.",
  "The task environment is studied through {{industry analysis}}, using {{Porter's framework}}. This framework examines the pressures that determine {{competition in an industry}}. In the center is {{rivalry among existing firms}}, which depends on the number of competitors, industry growth, product characteristics, fixed costs, capacity, exit barriers, and the diversity of rivals.",
  "The {{threat of new entrants}} is low when {{entry barriers}} are high, such as economies of scale, product differentiation, capital requirements, switching costs, distribution access, and government policy. The {{threat of substitutes}} comes from different products that satisfy the same customer need, and they limit industry attractiveness.",
  "{{Buyer power}} is strong when buyers purchase large volumes, face low switching costs, have many supplier options, or can produce inputs themselves. {{Supplier power}} is strong when few suppliers dominate, inputs are unique, switching is costly, substitutes are scarce, or suppliers can integrate forward. The chapter adds {{other stakeholders}} as a {{sixth force}}.",
  "In conclusion, the company scans the societal environment to find general opportunities and threats, and it analyzes the task environment to understand competition and how attractive the industry is. Together, they help managers avoid strategic surprise.",
]));
add(gap(60));
add(Q("Q9. Based on climate change, what are the six business risks? [[T:vhigh]]"));
add(ANS("Model answer", ["Climate change creates six business risks. The first is {{regulatory risk}}: new environmental rules and compliance costs. The second is {{supply chain risk}}: disruption to sourcing and delivery. The third is {{product and technology risk}}: pressure to adapt products and processes. The fourth is {{litigation risk}}: legal claims and liability. The fifth is {{reputational risk}}: changes in stakeholder perceptions and trust. The sixth is {{physical risk}}: damage from extreme weather and climate. For this reason, companies should include the natural environment in their environmental scanning."]));
add(gap(60));
add(Q("Q10. What are the four strategic types? [[T:vhigh]]"));
add(ANS("Model answer", ["Companies can follow four strategic types. {{Defenders}} have {{narrow product lines}} and emphasize {{efficiency}} in their existing operations. {{Prospectors}} have {{broad product lines}} and emphasize {{innovation and market opportunities}}. {{Analyzers}} operate in both {{stable and changing}} product-market areas. {{Reactors}} lack a {{consistent relationship among strategy, structure, and culture}}, so they only react to changes in the environment."]));
add(gap(60));
add(Q("Q11. What are Kohlberg's levels of moral development? [[T:vhigh]]"));
add(ANS("Model answer", ["Some business people may act unethically because they {{lack a well-developed sense of ethics}}. Kohlberg describes three levels of moral development. At the {{preconventional level}}, people focus on personal interests, rewards, and avoiding punishment. At the {{conventional level}}, people follow society's laws, rules, and norms. At the {{principled level}}, people follow their {{internal moral values and principles}} to decide what is right and wrong. A {{code of ethics}} helps to promote ethical behavior, especially at the conventional level."]));
add(gap(60));
add(Q("Q12. How should a board of directors use external environmental scanning to develop a strategic plan that fulfills the company's social responsibility? [[T:vhigh]]"));
add(ANS("Model answer (six paragraphs)", [
  "The {{board of directors}} has an obligation to approve all decisions that might affect the {{long-run performance}} of the corporation. Its responsibilities are {{corporate leadership}}, {{approving and controlling the strategic plan}}, {{predicting risks}}, and {{sustainability}}. To do these responsibilities well, the board needs good information about the outside world, and this information comes from {{environmental scanning}}.",
  "Environmental scanning is the {{monitoring, evaluation, and dissemination of information}} to key people in the corporation. The board should ask management to scan the environment and to send clear reports, so that the board can {{avoid strategic surprise}} and see changes before they become threats.",
  "First, the board should look at the {{societal environment}} through {{STEEP}}. Sociocultural forces show the values and expectations of society. Ecological forces show natural resources and climate. The board should also study the {{six climate risks}}: regulatory, supply chain, product and technology, litigation, reputational, and physical. These risks are directly connected to social responsibility and {{sustainability}}.",
  "Second, the board should look at the {{task environment}} through {{Porter's framework}}, including {{other stakeholders}} as the sixth force. Here the board uses {{stakeholder analysis}}: it identifies the {{primary stakeholders}}, identifies the {{secondary stakeholders}}, and {{estimates the impact}} of each strategic decision on each group. It can also use an {{issues priority matrix}} to focus on the issues with the highest probability and impact.",
  "Third, the board should make sure that the strategic plan covers {{Carroll's four responsibilities}}: economic, legal, ethical, and discretionary. It should test the important decisions with the three ethical approaches: {{utility}}, {{rights}}, and {{justice}}, and it should support a {{code of ethics}} for the employees.",
  "Finally, the board should {{evaluate}} the plan, approve it, and then {{monitor}} its implementation. Because the environment changes, scanning must be {{continuous}}, and the plan should be updated when new risks or stakeholder concerns appear. In this way, the board builds a strategic plan that achieves profits and also fulfills the company's social responsibility.",
]));
add(gap(60));
add(KEY(["1. Board responsibilities (L–A–R–S) → needs information.", "2. Environmental scanning: definition + avoid strategic surprise.", "3. Societal environment: STEEP + six climate risks → sustainability.", "4. Task environment: Porter + other stakeholders → stakeholder analysis + priority matrix.", "5. Plan content: Carroll (E–L–E–D) + utility, rights, justice + code of ethics.", "6. Approve → monitor → continuous scanning → conclusion."]));

// ======================= PART 8: EDUGATE =======================
add(H1("Part 8 — Edugate Pre-Question and Post-Question (True / False)", nv));
add(T([
  ["Question", "Statement", "Answer", "Why"],
  [{ c: "Pre-Question", bold: true }, "An organization's strategic plan should focus only on maximizing profits and satisfying shareholders, without considering social responsibility, other stakeholders' interests, or ethical considerations.", { c: "False", bold: true, center: true, color: C.warn }, "This is Friedman's view. Chapter 3 says a company has responsibilities beyond profits. The trap word is “only”."],
  [{ c: "Post-Question", bold: true }, "Adopting a strategic plan that incorporates social responsibility, considers the interests of all stakeholders, and emphasizes ethical decision-making helps organizations build trust, achieve long-term sustainability, and improve overall performance.", { c: "True", bold: true, center: true, color: C.ans }, "It joins social responsibility, stakeholders and ethics, and their results: trust, sustainability and performance."],
], [1600, 4300, 1000, W - 6900], { header: nv }));
add(gap(60));
add(TIP(["A possible trap: “According to Friedman, the primary goal of business is profit maximization.” → **True**, because it describes Friedman's view, not what a company should do.", "Look for absolute words such as “only”, “always”, “never” — they often make a statement false."]));

// ======================= PART 9: PRACTICE =======================
add(H1("Part 9 — Practice Questions", nv));
add(H2("A. Multiple choice (24 questions)", nv));
const MCQ = [
  ["Strategy answers three questions. Which one is NOT one of them?", ["Where are we now?", "Where do we want to go?", "Who are our competitors?", "How will we get there?"], "c", 1],
  ["Strategic management is best described as:", ["A one-time annual budget", "A continuous process of analyzing, formulating, implementing, and evaluating strategies", "A forecast of sales only", "A system that makes the final decision"], "b", 1],
  ["Which is the correct order of the stages of strategic management?", ["Implementation → Formulation → Evaluation", "Formulation → Evaluation → Implementation", "Formulation → Implementation → Evaluation and control", "Evaluation → Formulation → Implementation"], "c", 1],
  ["In decision support, who is responsible for the final choice?", ["The system", "Management", "The shareholders", "The data analysts"], "b", 1],
  ["Which digital technology transforms data into meaningful reports and dashboards?", ["Business Intelligence (BI)", "Artificial Intelligence (AI)", "Digital platforms", "Big Data Analytics"], "a", 1],
  ["The phase that focuses on annual budgets and financial control is:", ["Forecast-based planning", "Basic financial planning", "Externally oriented strategic planning", "Strategic management"], "b", 1],
  ["Which party runs the company without personally providing the funds?", ["Shareholders", "Board of directors", "Management (e.g., CEO)", "Outside directors"], "c", 2],
  ["In the corporate structure, shareholders ______ the board of directors.", ["report to", "elect", "are appointed by", "are monitored by"], "b", 2],
  ["Which is NOT one of the general responsibilities of the board?", ["Corporate leadership", "Predicting risks", "Sustainability", "Running daily operations"], "d", 2],
  ["Outside directors are:", ["Executives employed by the corporation", "Not employees of the board's corporation", "Always the CEO and COO", "Elected by management"], "b", 2],
  ["Top-down strategic planning is most appropriate for firms in:", ["Stable environments", "Turbulent environments", "Multidivisional corporations only", "Small family firms only"], "b", 2],
  ["A direct interlocking directorate occurs when:", ["Two firms share a director", "Two firms have directors on a third firm's board", "A firm has no outside directors", "Shareholders choose all directors"], "a", 2],
  ["Which is the correct order of Carroll's responsibilities?", ["Legal, Economic, Ethical, Discretionary", "Economic, Legal, Ethical, Discretionary", "Ethical, Legal, Economic, Discretionary", "Discretionary, Ethical, Legal, Economic"], "b", 3],
  ["The first step of stakeholder analysis is to:", ["Estimate the impact", "Identify secondary stakeholders", "Identify primary stakeholders", "Invite all stakeholders"], "c", 3],
  ["“Everyone is doing it” describes:", ["Role relativism", "Social group relativism", "Cultural relativism", "Naïve relativism"], "b", 3],
  ["At which Kohlberg level do people follow society's laws, rules, and norms?", ["Preconventional", "Conventional", "Principled", "Discretionary"], "b", 3],
  ["The approach that chooses the greatest good for the greatest number of people is the:", ["Justice approach", "Individual rights approach", "Benefits approach", "Legal approach"], "c", 3],
  ["The main purpose of environmental scanning is to:", ["Increase prices", "Avoid strategic surprise", "Replace the board", "Reduce the number of employees"], "b", 4],
  ["In STEEP, “values, customs, and social behavior” belong to the ______ force.", ["Technological", "Economic", "Sociocultural", "Political-legal"], "c", 4],
  ["Which is NOT one of the six climate change business risks?", ["Regulatory", "Litigation", "Reputational", "Marketing"], "d", 4],
  ["Buyers are stronger when they:", ["Purchase small volumes", "Face high switching costs", "Purchase large volumes", "Have few supplier options"], "c", 4],
  ["The chapter adds which sixth force to Porter's framework?", ["Government policy only", "Other stakeholders", "Technology", "Climate change"], "b", 4],
  ["Companies with broad product lines that emphasize innovation are:", ["Defenders", "Prospectors", "Analyzers", "Reactors"], "b", 4],
  ["Forecasting describes:", ["What certainly will happen", "What could happen", "Only past events", "Only competitors' plans"], "b", 4],
];
const letters = ["a", "b", "c", "d"];
MCQ.forEach(([q, opts], i) => {
  add(en(`${i + 1}. ${q}`, { left: true, bold: true, after: 20, before: 60, keepNext: true }));
  add(new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W / 2, W / 2],
    rows: [0, 2].map((k) => new TableRow({ cantSplit: true, children: [k, k + 1].map((j) =>
      cell(en(`${letters[j]}) ${opts[j]}`, { left: true, size: 19, after: 0 }), W / 2, { borders: noBorders })) })),
  }));
});
add(H2("B. True or False (12 statements)", nv));
const TF = [
  ["Strategy is a short-term plan for the next month.", "F", "Strategy is the long-term direction."],
  ["Strategic management is a continuous process.", "T", "Slide 1.2."],
  ["Decision support systems make the final strategic decision.", "F", "Management remains responsible for the final choice."],
  ["Shareholders run the daily operations of the company.", "F", "Management runs the company."],
  ["The board of directors is answerable to the shareholders.", "T", "Corporate Structure figure."],
  ["Bottom-up planning is best for firms in turbulent environments.", "F", "Top-down fits turbulent environments."],
  ["According to Friedman, the primary goal of business is profit maximization.", "T", "It describes Friedman's view."],
  ["A code of ethics helps most at Kohlberg's conventional level.", "T", "Slide 12, Chapter 3."],
  ["Sustainability is only about protecting the environment.", "F", "It also includes issues, concerns and trade-offs."],
  ["Suppliers are stronger when inputs are unique.", "T", "Slide 9, Chapter 4."],
  ["Reactors have a consistent relationship among strategy, structure and culture.", "F", "They lack it."],
  ["Forecasting describes what will certainly happen.", "F", "It describes what could happen."],
];
TF.forEach(([s], i) => add(L(`${i + 1}. ${s}   ( T / F )`, { after: 40 })));
add(H2("Answer keys", nv));
const keyRows = [["#", "Answer", "Ch.", "#", "Answer", "Ch."]];
for (let i = 0; i < 12; i++) {
  const a = MCQ[i], b = MCQ[i + 12];
  keyRows.push([{ c: String(i + 1), center: true }, { c: a[2], center: true, bold: true }, { c: String(a[3]), center: true },
    { c: String(i + 13), center: true }, { c: b[2], center: true, bold: true }, { c: String(b[3]), center: true }]);
}
add(L("**Multiple choice**", { after: 40 }));
add(T(keyRows, [700, 1300, W / 2 - 2000, 700, 1300, W / 2 - 2000], { header: nv, zebra: true }));
add(gap(80));
add(L("**True or False**", { after: 40 }));
add(T([["#", "Answer", "Reason"], ...TF.map(([, a, r], i) => [{ c: String(i + 1), center: true }, { c: a === "T" ? "True" : "False", bold: true, center: true, color: a === "T" ? C.ans : C.warn }, r])],
  [700, 1300, W - 2000], { header: nv, zebra: true }));

// ======================= PART 10: GLOSSARY =======================
add(H1("Part 10 — Glossary of Key Terms (A–Z)", nv));
const GL = [
  ["Analyzers", 4, "Firms that operate in both stable and changing product-market areas."],
  ["Answerable", 2, "The board is accountable to the shareholders who elect it."],
  ["Benefits approach", 3, "Choose the action with the greatest good for the greatest number of people."],
  ["Big Data Analytics", 1, "Finds patterns and relationships in large datasets."],
  ["Board of directors", 2, "Inside and outside directors who must approve decisions affecting long-run performance."],
  ["Bottom-up planning", 2, "Planning that starts in business units; best for multidivisional firms in stable environments."],
  ["Brainstorming", 4, "A forecasting technique: a group produces many ideas about the future."],
  ["Business Intelligence (BI)", 1, "Transforms data into meaningful reports and dashboards."],
  ["Buyer power", 4, "Strong when buyers purchase large volumes, face low switching costs, have many options or can make inputs."],
  ["Carroll's four responsibilities", 3, "Economic, legal, ethical and discretionary."],
  ["CEO", 2, "Chief Executive Officer; leads top management and runs the company."],
  ["Climate-change business risks", 4, "Regulatory, supply chain, product and technology, litigation, reputational, physical."],
  ["Code of ethics", 3, "Defines expected employee behavior; promotes ethics, especially at the conventional level."],
  ["Competitive advantage", 1, "What makes an organization better than its competitors."],
  ["Competitive intelligence", 4, "A formal program to gather information about competitors."],
  ["Consolidated industry", 4, "A few large firms dominate and seek differentiation."],
  ["Conventional level", 3, "Kohlberg: people follow society's laws, rules and norms."],
  ["Corporate governance", 2, "How decisions are made and monitored; the relationship among the main corporate groups."],
  ["Cultural relativism", 3, "Morality depends on culture; understand other cultures without judging."],
  ["Decision support", 1, "Information, methods, models and technology that help managers evaluate alternatives."],
  ["Defenders", 4, "Narrow product lines; emphasize efficiency in existing operations."],
  ["Digital platforms", 1, "New ways to reach customers, deliver value and compete."],
  ["Discretionary responsibility", 3, "Purely voluntary obligations (Carroll)."],
  ["Economic responsibility", 3, "Produce valuable goods and services to repay creditors and shareholders (Carroll)."],
  ["Entry barriers", 4, "Obstacles to new entrants, e.g. economies of scale, capital requirements, government policy."],
  ["Environmental scanning", 4, "Monitoring, evaluation and dissemination of information to key people."],
  ["Ethical responsibility", 3, "Follow society's generally accepted beliefs about behavior (Carroll)."],
  ["Ethics", 3, "Accepted standards of behavior in a profession or occupation."],
  ["Evaluation and control", 1, "Third stage of strategic management: measure results and correct problems."],
  ["Executive leadership", 2, "Directing activities toward the accomplishment of corporate objectives."],
  ["Expert opinion", 4, "A forecasting technique based on specialists' estimates."],
  ["Forecasting", 4, "Exploring possible futures; depends on assumptions."],
  ["Fragmented industry", 4, "Many small competitors, none with a large share."],
  ["Friedman's view", 3, "The primary goal of business is profit maximization; against social responsibility."],
  ["Hypercompetition", 4, "Advantages are less durable; firms must replace them with better ones."],
  ["Individual rights approach", 3, "Respect the rights, freedom, privacy and dignity of every individual."],
  ["Inside directors", 2, "Management directors: officers or executives employed by the corporation."],
  ["Interlocking directorates", 2, "Direct (shared director) or indirect (through a third firm) board connections."],
  ["Issues priority matrix", 4, "Identify trends, estimate their probability, assess their impact."],
  ["Justice approach", 3, "Decisions based on fairness, equality and equal treatment."],
  ["Key success factors", 4, "Variables that significantly affect competitive position in an industry."],
  ["Legal responsibility", 3, "Obey government laws (Carroll)."],
  ["Moral relativism", 3, "Morality depends on personal, social or cultural standards; four types."],
  ["Morality", 3, "Personal behavior principles based on religious or philosophical beliefs."],
  ["Naïve relativism", 3, "Moral decisions are personal; each person follows their own values."],
  ["Outside directors", 2, "Non-management directors; not employees of the corporation."],
  ["Porter's framework", 4, "Rivalry, new entrants, substitutes, buyer power, supplier power (+ other stakeholders)."],
  ["Preconventional level", 3, "Kohlberg: personal interests, rewards, avoiding punishment."],
  ["Primary stakeholders", 3, "Groups with a direct connection to the corporation."],
  ["Principled level", 3, "Kohlberg: internal moral values and principles."],
  ["Prospectors", 4, "Broad product lines; emphasize innovation and market opportunities."],
  ["Reactors", 4, "Lack a consistent relationship among strategy, structure and culture."],
  ["Role relativism", 3, "Social roles have specific obligations and responsibilities."],
  ["Secondary stakeholders", 3, "Groups with an indirect stake that are affected by the corporation."],
  ["Shareholders", 2, "Owners who share profits without responsibility for operations."],
  ["Social group relativism", 3, "Follow the group's norms; “everyone is doing it”."],
  ["Social responsibility", 3, "Responsibilities beyond making profits."],
  ["Societal environment", 4, "Broad forces affecting all firms: STEEP."],
  ["STEEP", 4, "Sociocultural, Technological, Economic, Ecological, Political–legal."],
  ["Strategic group", 4, "Firms pursuing similar strategies with similar resources."],
  ["Strategic management", 1, "Continuous process of analyzing, formulating, implementing and evaluating strategies."],
  ["Strategic planning staff", 2, "Analyzes strategic issues, suggests alternatives, guides business units."],
  ["Strategic types", 4, "Defenders, prospectors, analyzers, reactors."],
  ["Strategic vision", 2, "A description of what the company is capable of becoming."],
  ["Strategy", 1, "The long-term direction or roadmap from the current to the desired future situation."],
  ["Supplier power", 4, "Strong when few suppliers dominate, inputs are unique, switching is costly, etc."],
  ["Sustainability", 3, "Goes beyond the environment: issues, concerns and trade-offs."],
  ["Task environment", 4, "Groups that directly affect the corporation and are affected by it."],
  ["Threat of substitutes", 4, "Different products that satisfy the same customer need."],
  ["Top management", 2, "CEO with COO/president, executive VP and vice presidents."],
  ["Top-down planning", 2, "Planning from top management down; best in turbulent environments."],
];
add(T([["Term", "Ch.", "Definition"], ...GL.map(([t, c, d]) => [{ c: t, bold: true }, { c: String(c), center: true }, d])], [2800, 600, W - 3400], { header: nv, zebra: true }));

// ======================= PART 11: MEMORY KEYS =======================
add(H1("Part 11 — Memory Keys and Final Checklist", nv));
add(T([
  ["Topic", "Memory key", "Ch."],
  ["Stages of strategic management", "F – I – E: Formulation → Implementation → Evaluation and control", { c: "1", center: true }],
  ["The 7-step figure", "Goal → Measure → Collect → Reports → Decision Support → Top Management → Apply", { c: "1", center: true }],
  ["Benefits of strategic management", "Objectives · Opportunities and threats · Strengths and weaknesses · Respond to change", { c: "1", center: true }],
  ["Historical evolution", "Financial → Forecast-based → Externally oriented → Strategic management", { c: "1", center: true }],
  ["Digital technologies", "BI · Big Data · AI · DSS · Digital platforms", { c: "1", center: true }],
  ["Corporate Structure arrows", "Down: Elect, Appoint and Monitor, Conducts business · Up: Answerable, Reports", { c: "2", center: true }],
  ["Board responsibilities", "L – A – R – S: Leadership, Approving, Risks, Sustainability", { c: "2", center: true }],
  ["Board roles", "M – E – S: Monitor, Evaluate, Start and define", { c: "2", center: true }],
  ["Planning style", "Top-down = turbulent · Bottom-up = stable (multidivisional)", { c: "2", center: true }],
  ["Carroll", "E – L – E – D: Economic → Legal → Ethical → Discretionary", { c: "3", center: true }],
  ["Stakeholder analysis", "Primary → Secondary → Estimate impact → (invite input) → some dissatisfied", { c: "3", center: true }],
  ["Moral relativism", "Role · Social group · Cultural · Naïve", { c: "3", center: true }],
  ["Kohlberg", "Preconventional → Conventional → Principled", { c: "3", center: true }],
  ["Ethical approaches", "Benefits · Individual rights · Justice = Utility · Rights · Justice", { c: "3", center: true }],
  ["Societal environment", "S – T – E – E – P", { c: "4", center: true }],
  ["Climate risks", "Regulatory · Supply chain · Product and technology · Litigation · Reputational · Physical", { c: "4", center: true }],
  ["Porter's forces", "Rivalry + New entrants + Substitutes + Buyers + Suppliers + Other stakeholders", { c: "4", center: true }],
  ["Strategic types", "D – P – A – R: Defenders, Prospectors, Analyzers, Reactors", { c: "4", center: true }],
  ["Forecasting techniques", "Brainstorming · Expert opinion · Statistical modeling · Prediction markets · Trend extrapolation · Scenario writing", { c: "4", center: true }],
  ["Assignment 3 Q2 (evaluate)", "O – R – W – C: Opinion → Reasons → Weak point → Conclusion", { c: "2", center: true }],
], [2700, W - 2700 - 700, 700], { header: nv, zebra: true }));
add(gap(120));
add(BOX(C.focus, "Final checklist", [
  L("☐ Write the “Explain Chapter 1” answer from memory and draw the 7-step figure."),
  L("☐ Write the “Explain Chapter 2” answer from memory and draw the Corporate Structure figure with all arrows."),
  L("☐ Answer Revision 1, questions 1–11."),
  L("☐ Answer Revision 2, questions 1, 3, 4, 5, 6 and 11 (Chapter 3)."),
  L("☐ Answer Revision 2, questions 7–10 (Chapter 4), especially question 8."),
  L("☐ Answer Revision 2, question 12 (integrative)."),
  L("☐ Solve the practice questions without looking at the keys.", { after: 0 }),
]));

// =====================================================================
const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: BODY } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 32, bold: true }, paragraph: { spacing: { before: 0, after: 160 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 26, bold: true }, paragraph: { spacing: { before: 240, after: 100 }, keepNext: true, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 23, bold: true }, paragraph: { spacing: { before: 180, after: 70 }, keepNext: true, outlineLevel: 2 } },
    ],
  },
  sections: [{
    properties: { page: { size: { width: PAGE_W, height: 16838 }, margin: { top: MARGIN, bottom: MARGIN, left: MARGIN, right: MARGIN } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [
      new TextRun({ font: FONT, size: 16, color: "8A949E", text: "Strategic Management and Decision Making — Complete Course Notes · page " }),
      new TextRun({ font: FONT, size: 16, color: "8A949E", children: [PageNumber.CURRENT] }),
    ] })] }) },
    children: body,
  }],
});
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(OUT, b); console.log("written", OUT); });
