// Builds «الملف التمهيدي للمادة.docx» — short overview guide (Ch 1–4).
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
const LATIN = /([A-Za-z][A-Za-z0-9'’\/\-–+%.,()=→ ]*[A-Za-z0-9)%]|[A-Za-z])/g;

function parse(text) {
  // **bold**  {{keyword}}
  const out = [];
  for (const part of text.split(/(\*\*[^*]+\*\*|\{\{[^}]+\}\})/)) {
    if (!part) continue;
    if (part.startsWith("**")) out.push({ t: part.slice(2, -2), bold: true });
    else if (part.startsWith("{{")) out.push({ t: part.slice(2, -2), bold: true, hl: true });
    else out.push({ t: part });
  }
  return out;
}

function runs(text, o = {}) {
  const size = o.size || BODY;
  const res = [];
  for (const seg of parse(text)) {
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

// blank lines for tomorrow's notes
function notesBox(chTitle) {
  const lines = [1, 2, 3].map(() => new Paragraph({
    spacing: { before: 170, after: 0 },
    border: { bottom: { style: BorderStyle.DOTTED, size: 6, color: "9AA5B1", space: 1 } }, children: [],
  }));
  return box(C.grey, `✎ ملاحظات محاضرة الغد — ${chTitle}`, lines, { fill: "FFFFFF" });
}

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
const body = [];
const add = (...x) => body.push(...x);

// ---------- cover ----------
add(
  new Paragraph({ bidirectional: true, alignment: AlignmentType.CENTER, spacing: { before: 200, after: 60 }, children: runs("الملف التمهيدي للمادة", { rtl: true, size: 48, bold: true, color: C.navy }) }),
  en("Strategic Management and Decision Making (7043016)", { center: true, size: 26, bold: true, color: C.ch2, after: 40 }),
  ar("مدخل خفيف لكل تشابتر · الواجبات التي ركّز عليها الدكتور · المهم من الملاحظات", { center: true, size: 20, color: C.grey, after: 160 }),
  table([
    ["", ""],
    [{ c: "المدرّس", bold: true, fill: "EEF2F6" }, "د. أحمد الهناندة"],
    [{ c: "يغطي", bold: true, fill: "EEF2F6" }, "Chapter 1 · Chapter 2 · Chapter 3 · Chapter 4"],
    [{ c: "نوع الملف", bold: true, fill: "EEF2F6" }, "نسخة مبدئية لأخذ فكرة عن المادة، قبل ملاحظات محاضرة السبت 5/12/2026"],
    [{ c: "آخر تحديث", bold: true, fill: "EEF2F6" }, "4/12/2026"],
  ].slice(1), [2400, W - 2400], { noHeader: true }),
  gap(140),
  box(C.warn, "قبل البدء", [
    bullet("هذا الملف للفكرة العامة فقط. الحلول الكاملة لكل الواجبات موجودة في «ملف الواجبات الشامل».", { after: 30 }),
    bullet("الدكتور يكتب أسئلة الامتحان غالباً **من الواجبات**، والامتحان **بالإنجليزية**.", { after: 30 }),
    bullet("علامة ⭐ = ركّز عليه الدكتور حسب ملاحظات الزملاء. بعد محاضرة الغد تُحدَّث النجوم ويُضاف الجديد.", { after: 30 }),
    bullet("المصطلح المظلل مثل {{Strategy}} يُحفظ بالإنجليزية كما هو.", { after: 30 }),
    bullet("الميدترم تقريباً يوم **12 ديسمبر** (الأسبوع 9). العلامات: Midterm 30 · Homework 30 · Final 40.", { after: 0 }),
  ]),
  gap(120),
  h2("المادة في صفحة واحدة", C.navy),
  table([
    ["التشابتر", "الفكرة في سؤال", "⭐ تركيز الدكتور", "الواجبات عليه"],
    [{ c: "Ch 1 · Foundations of Strategic Planning and Strategic Management", bold: true, color: C.ch1 }, "كيف تصل المنظمة إلى استراتيجيتها؟", "آخر رسمة: خطوات القرار السبع", "A1 · A2 (part 1) · A4 (figure 1) · R1–R5"],
    [{ c: "Ch 2 · Corporate Governance", bold: true, color: C.ch2 }, "من يقرر، ومن يراقب؟", "رسمة Corporate Structure", "A2 (part 2) · A3 · A4 (figure 2) · R6–R11"],
    [{ c: "Ch 3 · Social Responsibility and Ethics", bold: true, color: C.ch3 }, "لماذا لا يكفي الربح وحده؟", "لا توجد ملاحظات بعد", "A5 · Pre/Post-Question"],
    [{ c: "Ch 4 · Scanning the Environment", bold: true, color: C.ch4 }, "ماذا يحدث حول الشركة، وكيف تستعد للمستقبل؟", "سلايدات 3، 5، 7، 12 + Brainstorming و Expert opinion", "لا يوجد واجب بعد"],
  ], [2900, 2300, 2346, 2200], { zebra: true }),
  gap(100),
  box(C.ch2, "الخيط الذي يربط التشابترات الأربعة", [
    ar("**Ch 1** يقول: قبل اختيار الاستراتيجية افحص البيئة واجمع البيانات ثم قرّر. ← **Ch 4** يشرح **كيف** تُفحص البيئة الخارجية (STEEP، قوى Porter، التنبؤ).", { after: 50 }),
    ar("**Ch 2** يحدد **من** يقترح الخطة (الإدارة) ومن يوافق ويراقب (المجلس). ← **Ch 3** يذكّر أن الخطة يجب أن تراعي **المجتمع وأصحاب المصلحة والأخلاق**، لا الربح فقط.", { after: 0 }),
  ]),
);

// ======================= CHAPTER 1 =======================
add(pageBreak(), h1("Chapter 1 — Foundations of Strategic Planning and Strategic Management", C.ch1));
add(box(C.ch1, "مدخل سريع", [
  ar("**الفكرة المركزية (Central Idea):** المنظمات اليوم تحاول أن {{survive}} وتبقى {{competitive}} أمام ضغوط داخلية وخارجية مثل {{globalization}} و{{digital transformation}} والمنافسة. لذلك تحتاج خارطة طريق، وهي الـ {{Strategy}}.", { justify: true }),
  ar("**الطريق كما في السلايد:**", { after: 20 }),
  en("scan the environment → define mission → formulate strategy → use data and decision support → choose → implement and evaluate", { left: true, size: 19, color: C.ch1, bold: true, after: 0 }),
], { fill: LIGHT.ch1 }));
add(gap(90));
add(table([
  ["المفهوم", "المعنى باختصار", "سلايد"],
  [{ c: "Strategy", bold: true }, ["خارطة طريق طويلة المدى من الوضع الحالي إلى الوضع المطلوب، بتحقيق الأهداف وكسب ميزة تنافسية {{competitive advantage}}. تجيب عن 3 أسئلة:", "Where are we now? · Where do we want to go? · How will we get there?"], { c: "1.1", center: true }],
  [{ c: "Strategic Management", bold: true }, ["عملية مستمرة {{continuous process}} من 4 أفعال، ولها 3 مراحل:", "analyzing · formulating · implementing · evaluating", "Formulation → Implementation → Evaluation and control"], { c: "1.2", center: true }],
  [{ c: "لماذا نحتاجها؟", bold: true }, ["4 فوائد:", "clear long-term objectives · opportunities and threats · strengths and weaknesses · respond to environmental changes"], { c: "1.3", center: true }],
  [{ c: "Historical evolution", bold: true }, ["4 مراحل:", "Basic financial planning → Forecast-based planning → Externally oriented strategic planning → Strategic management"], { c: "1.5", center: true }],
  [{ c: "Decision support", bold: true }, "استخدام المعلومات والنماذج والتقنية لمساعدة المدراء على تقييم البدائل. القاعدة: **النظام يدعم، والإدارة مسؤولة عن القرار النهائي**.", { c: "1.6", center: true }],
  [{ c: "Digital technologies", bold: true }, "BI = تقارير ولوحات · Big Data = أنماط في بيانات ضخمة · AI = تنبؤ وتصنيف · DSS = مقارنة بدائل وسيناريوهات · Digital platforms = طرق جديدة للوصول إلى العملاء.", { c: "1.7", center: true }],
], [2200, W - 2200 - 800, 800], { header: C.ch1, zebra: true }));

add(h2("⭐ تركيز الدكتور: آخر رسمة في التشابتر = Assignment 4، الشكل الأول", C.ch1));
add(ar("حسب ملاحظات الزملاء: الدكتور ركّز على **آخر رسمة**، وهي نفسها السؤال الأول في Assignment 4. المطلوب حفظ المربعات السبعة بالترتيب وشرح كل واحد بجملة.", { justify: true }));
add(flowCh1(), gap(90));
add(box(C.ans, "الحل المُرسل — Assignment 4, Figure 1", [
  en("The organization sets the {{long-term goal}} that it wants to reach, for example getting 30% of the market share in its field. Then it {{measures its current situation}} and how far it is from the goal. After that, it {{collects data}} such as sales, costs, competitors and customers, and it {{analyzes}} this data. The results of this analysis are written in {{reports}} that are clear and easy for managers to read. Managers use {{decision support systems}}, which use these reports to build {{scenarios}} and give different options. {{Top management}} compares these options and chooses the best one, based on its vision and direction. Finally, the chosen option is {{put into action}}, followed up, and the results are checked.", { after: 0 }),
]));
add(gap(90));
add(box(C.warn, "تنبيه امتحان", [
  bullet("في شرح أي رسمة: المرور على **كل مربع بالترتيب** دون إسقاط خطوة. المثال الرقمي (30% market share) يقوّي الجواب.", { after: 30 }),
  bullet("ربط مفيد: الأسئلة الثلاثة للـ Strategy تقابل مربعات الرسمة:", { after: 20 }),
  en("Where are we now? = Measure Current Situation · Where do we want to go? = Strategic Goal · How will we get there? = Choose and Apply", { left: true, size: 19, after: 0 }),
]));

add(h2("باقي أسئلة Chapter 1 في الواجبات والمراجعة", C.ch1));
add(table([
  ["السؤال", "مفتاح الجواب"],
  ["A1-Q1 · R1 · R2: Define strategy and strategic management", ["roadmap + 3 questions", "continuous process + F–I–E"]],
  ["A1-Q2: pitfalls (internal and external factors)", ["معنى العبارة ← عوامل داخلية ← عوامل خارجية ← الحل:", "scan the environment + evaluation and control"]],
  ["A2 (part 1) · R5: How does an organization arrive at its plan?", "نفس الرسمة: السبع خطوات"],
  ["R3: Why do organizations need SM?", "survive + competitive + الفوائد الأربع"],
  ["R4: SM and digital technologies", "الأدوات الخمس، ولكل أداة وظيفة"],
], [4300, W - 4300], { header: C.ch1, zebra: true }));
add(gap(90));
add(box(C.skel, "مفاتيح الحفظ — Chapter 1", [
  en("F – I – E = Formulation → Implementation → Evaluation and control", { left: true, bold: true, after: 30 }),
  en("Goal → Measure → Collect → Reports → Decision Support → Top Management → Apply", { left: true, bold: true, after: 0 }),
]));
add(gap(90), notesBox("Chapter 1"));

// ======================= CHAPTER 2 =======================
add(pageBreak(), h1("Chapter 2 — Corporate Governance", C.ch2));
add(box(C.ch2, "مدخل سريع", [
  ar("{{Corporate governance}} تحدد **كيف تُتخذ القرارات وكيف تُراقب**، أما الإدارة الاستراتيجية فتحدد **الاتجاه** وكيف نصل إلى الأهداف. الحوكمة هي العلاقة بين ثلاثة أطراف في تحديد اتجاه الشركة وأدائها:", { justify: true }),
  bullet("{{Shareholders}}: يملكون ويشاركون في الأرباح، ولا يتحملون مسؤولية التشغيل.", { after: 30 }),
  bullet("{{Management}} (مثل الـ CEO): تدير الشركة، ولا تقدّم المال من جيبها.", { after: 30 }),
  bullet("{{Board of Directors}}: ملزم بالموافقة على كل قرار يؤثر على {{long-run performance}}. فيه أعضاء من الداخل والخارج.", { after: 0 }),
], { fill: LIGHT.ch2 }));
add(gap(90));
add(table([
  ["المفهوم", "المعنى باختصار"],
  [{ c: "Responsibilities of the Board (General)", bold: true }, "L–A–R–S: Corporate leadership · Approving and controlling the implementation of the strategic plan · Predicting risks · Sustainability."],
  [{ c: "Role of the Board in SM (Specific)", bold: true }, "M–E–S: **Monitor** تنفيذ الخطة بعد الموافقة · **Evaluate** يراجع ويوافق أو يرفض وينصح · **Start and define** الـ mission والخطط مع الإدارة."],
  [{ c: "Inside / Outside directors", bold: true }, ["Inside (management directors): موظفون تنفيذيون في الشركة.", "Outside (non-management): ليسوا موظفين فيها، وقد يكونون مدراء في شركات أخرى."]],
  [{ c: "Interlocking directorates", bold: true }, ["Direct: شركتان تتشاركان عضواً، أو تنفيذي من شركة يجلس في مجلس شركة ثانية. Indirect: عبر شركة ثالثة. الفائدتان:", "inside information + objective expertise"]],
  [{ c: "Nomination and election", bold: true }, "تقليدياً الـ CEO يختار المرشحين والمساهمون يوافقون فقط."],
  [{ c: "Top management", bold: true }, ["الـ CEO مع الـ COO ونواب الرئيس. لها مسؤوليتان، ويساعدها strategic planning staff:", "executive leadership and strategic vision · managing the strategic planning process"]],
  [{ c: "Top-down / Bottom-up", bold: true }, "Top-down للبيئة المضطربة {{turbulent}} · Bottom-up للشركات متعددة الأقسام في بيئة مستقرة {{stable}}."],
], [2700, W - 2700], { header: C.ch2, zebra: true }));

add(h2("⭐ تركيز الدكتور: رسمة Corporate Structure = Assignment 4، الشكل الثاني", C.ch2));
add(ar("حسب ملاحظات الزملاء: الدكتور ركّز على **الرسمة**، وجاءت في Assignment 4. المطلوب رسمها من الذاكرة مع **الأسهم الأربعة**.", { justify: true }));
add(govCh2(), gap(90));
add(box(C.ans, "الحل المُرسل — Assignment 4, Figure 2 (مع التحسين المقترح)", [
  en("The figure shows how power is divided in organizations and how it moves. {{Shareholders}} are the people who own shares in the company. They {{elect}} the {{Board of Directors}}. The Board chooses the president or the general manager of the company and {{appoints}} the senior staff. The Board also {{watches the work}} of the managers. {{Management}} runs the daily work of the company, gives instructions to the employees, and sends {{reports}} to the Board. The Board is {{answerable}} to the shareholders, and management {{conducts the business}}.", { after: 0 }),
]));
add(gap(90));
add(box(C.warn, "تنبيه امتحان", [
  bullet("الجملة الأخيرة (answerable و conducts the business) **لم تكن في النسخة المُرسلة**، وهي تكمل السهم الناقص Answerable. تُكتب في الامتحان.", { after: 30 }),
  bullet("مفتاح الأسهم: للأسفل **Elect** ثم **Appoint and Monitor** · للأعلى **Reports** ثم **Answerable**.", { after: 30 }),
  bullet("سلايد المسؤوليات يقول «five responsibilities» لكنه يعدّد **أربعاً** فقط. الجواب حسب القائمة: أربع.", { after: 0 }),
]));

add(h2("باقي أسئلة Chapter 2 في الواجبات والمراجعة", C.ch2));
add(table([
  ["السؤال", "مفتاح الجواب"],
  ["A2 (الشق 2): دور المجلس في مراجعة الخطة والموافقة عليها", "الأطراف الثلاثة ← مسؤوليتا الإدارة العليا ← المجلس: approve ← evaluate ← risks and sustainability ← monitor"],
  ["A3-Q1 (حالة Nuqul): أدوار الـ CEO والمساهمين والمجلس في اختيار الأعضاء", "الـ CEO يقترح · المساهمون يقررون (المجلس answerable لهم) · لم يقبلوا الكل حفاظاً على استقلالية المجلس"],
  ["A3-Q2: Evaluate قرار المجلس بالموافقة المشروطة", ["O–R–W–C: Opinion → Reasons → Weak point → Conclusion", "الأسباب: الشرطان، وسقف المبلغ يمثل predicting risks"]],
  ["R6 · R7 · R8", ["تعريف المجلس وأهميته · نوعا الأعضاء + M–E–S", "المسؤوليات L–A–R–S"]],
  ["R9 · R10 · R11", ["Interlocking: direct / indirect + فائدتان", "مسؤوليتا Top Management · Top-down مقابل Bottom-up"]],
], [4300, W - 4300], { header: C.ch2, zebra: true }));
add(gap(90), notesBox("Chapter 2"));

// ======================= CHAPTER 3 =======================
add(pageBreak(), h1("Chapter 3 — Social Responsibility and Ethics in Strategic Management", C.ch3));
add(box(C.ch3, "مدخل سريع", [
  ar("{{Social responsibility}}: للشركة مسؤوليات **أبعد من الربح**، فعليها أن تراعي أثر قراراتها على المجتمع والموظفين والعملاء والبيئة وأصحاب المصلحة. القرار الاستراتيجي لا يركّز على الأهداف والأرباح فقط.", { justify: true, after: 0 }),
], { fill: LIGHT.ch3 }));
add(gap(90));
add(table([
  ["المفهوم", "المعنى باختصار"],
  [{ c: "Friedman (الرأي التقليدي)", bold: true }, "هدف الشركة الأساسي {{profit maximization}} فقط، مع أقل تدخل حكومي (laissez-faire). يرفض فكرة المسؤولية الاجتماعية."],
  [{ c: "Carroll: 4 responsibilities", bold: true }, "E–L–E–D بالترتيب: **Economic** سلع وخدمات ذات قيمة لسداد الدائنين والمساهمين · **Legal** طاعة القوانين · **Ethical** ما يقبله المجتمع · **Discretionary** التزامات تطوعية."],
  [{ c: "Sustainability", bold: true }, "أوسع من البيئة: issues و concerns و {{trade-offs}} (قبول تكلفة أو التخلي عن فائدة لموازنة المصالح)."],
  [{ c: "Stakeholder analysis", bold: true }, ["3 خطوات: Primary (علاقة مباشرة) ← Secondary (غير مباشرة) ← Estimate the impact.", "بعدها: هل ندعوهم للنقاش؟ ومجموعة ما ستبقى غير راضية حتماً."]],
  [{ c: "Reasons for unethical behavior", bold: true }, "لا معيار عالمي {{no worldwide standard}} · اختلاف القيم · ضغط الأرباح الفصلية قصيرة المدى {{short-term profits}}."],
  [{ c: "Moral relativism", bold: true }, "4 أنواع: Role · Social Group («everyone is doing it») · Cultural · Naïve."],
  [{ c: "Kohlberg's levels", bold: true }, "Preconventional (المصلحة الشخصية والعقاب) ← Conventional (القوانين والأعراف) ← Principled (القيم الداخلية)."],
  [{ c: "Encouraging ethics", bold: true }, ["{{Code of ethics}} يحدد السلوك المتوقع من الموظفين. ثلاثة مداخل وثلاثة أسئلة:", "Benefits · Individual Rights · Justice", "U–R–J: Utility · Rights · Justice"]],
], [2700, W - 2700], { header: C.ch3, zebra: true }));

add(h2("الواجب على Chapter 3: Assignment 5", C.ch3));
add(ar("لا توجد ملاحظات من الدكتور على هذا التشابتر بعد. الواجب الوحيد عليه سؤال مقالي (صفحة كاملة): **لماذا** يجب أن تتبنى المنظمة خطة تركّز على المسؤولية الاجتماعية وأصحاب المصلحة والقرار الأخلاقي لتحقق النجاح والاستدامة؟", { justify: true }));
add(box(C.skel, "هيكل الجواب للحفظ — Assignment 5 (ست فقرات)", [
  en("1. Meaning: the plan is a roadmap + social responsibility goes beyond profits.", { left: true, after: 20 }),
  en("2. Friedman (profit only) vs. Carroll (economic, legal, ethical, discretionary).", { left: true, after: 20 }),
  en("3. Stakeholders: primary (direct) + secondary (indirect) + what each group gives and expects.", { left: true, after: 20 }),
  en("4. Stakeholder analysis: 3 steps + invite input + some groups stay dissatisfied.", { left: true, after: 20 }),
  en("5. Ethics: 3 reasons for unethical behavior → code of ethics → utility, rights, justice.", { left: true, after: 20 }),
  en("6. Sustainability (issues, concerns, trade-offs) → trust, sustainability, performance.", { left: true, after: 40 }),
  ar("مفتاح الحفظ: معنى ← رأيان ← أطراف ← تحليل ← أخلاق ← استدامة.", { bold: true, after: 0 }),
]));
add(gap(90));
add(table([
  ["سؤال Edugate", "الجواب", "السبب"],
  ["Pre-Question: the plan should focus **only** on maximizing profits and satisfying shareholders…", { c: "False", bold: true, center: true, color: C.warn }, "هذا رأي Friedman، والتشابتر يقول المسؤولية أبعد من الربح. كلمة only هي الفخ."],
  ["Post-Question: a plan with social responsibility, all stakeholders and ethics builds trust, sustainability and performance.", { c: "True", bold: true, center: true, color: C.ans }, "تجمع الأفكار الثلاث ونتيجتها."],
], [4200, 1000, W - 5200], { header: C.ch3 }));
add(gap(90));
add(box(C.warn, "تنبيه امتحان", [
  bullet("فخ محتمل: لو جاءت العبارة التالية فالجواب **True**، لأنها تسأل عن رأي Friedman نفسه:", { after: 20 }),
  en("“According to Friedman, the primary goal of business is profit maximization.” → True", { left: true, size: 19, after: 40 }),
  bullet("Moral relativism و Kohlberg في السلايدات ولم يُسألا في أي واجب بعد.", { after: 0 }),
]));
add(gap(90), notesBox("Chapter 3"));

// ======================= CHAPTER 4 =======================
add(pageBreak(), h1("Chapter 4 — Scanning the Environment", C.ch4));
add(box(C.ch4, "مدخل سريع", [
  ar("كيف تكتشف الشركة **التغيّر** حولها، وتفهم **المنافسة**، وتستعد **للمستقبل**. ثلاثة محاور:", { justify: true, after: 20 }),
  en("{{Environmental scanning}} · {{Industry analysis}} · {{Forecasting}}", { left: true, after: 70 }),
  ar("**التعريف (سلايد 2):**", { after: 20 }),
  en("Environmental scanning is the monitoring, evaluation, and {{dissemination of information}} from the external and internal environments to key people in the corporation.", { after: 50 }),
  ar("**الهدف:** {{Avoid strategic surprise}}، ودعم صحة الشركة على المدى الطويل.", { after: 0 }),
], { fill: LIGHT.ch4 }));
add(gap(60));
add(ar("⭐ **حسب ملاحظات الزملاء:** السلايدات **3 و5 و7 و12** كلها مهمة، وفي سلايد 15 المهم **Brainstorming** و**Expert opinion**. لا يوجد واجب على هذا التشابتر بعد، لذلك الأجوبة النموذجية أدناه **من تحضيري** بإنجليزية بسيطة، وليست من واجب.", { justify: true, color: C.warn }));

add(h2("⭐ سلايد 3 — External Environment: STEEP", C.ch4));
add(table([
  ["الحرف", "القوة", "المعنى (من السلايد)"],
  [{ c: "S", bold: true, center: true, color: C.ch4 }, { c: "Sociocultural", bold: true }, "Values, customs, and social behavior — القيم والعادات وسلوك المجتمع"],
  [{ c: "T", bold: true, center: true, color: C.ch4 }, { c: "Technological", bold: true }, "Inventions and problem-solving innovation — الاختراعات والابتكار"],
  [{ c: "E", bold: true, center: true, color: C.ch4 }, { c: "Economic", bold: true }, "Exchange of money, energy, materials, and information — تبادل المال والطاقة والمواد والمعلومات"],
  [{ c: "E", bold: true, center: true, color: C.ch4 }, { c: "Ecological", bold: true }, "Natural resources, climate, and ecosystems — الموارد الطبيعية والمناخ"],
  [{ c: "P", bold: true, center: true, color: C.ch4 }, { c: "Political-legal", bold: true }, "Power, laws, regulations, and protection — السلطة والقوانين والأنظمة"],
], [900, 2100, W - 3000], { header: C.ch4, zebra: true }));
add(gap(80));
add(box(C.ans, "جواب نموذجي مقترح — Explain the STEEP forces of the external environment", [
  en("The external environment has five broad forces, called {{STEEP}}. {{Sociocultural}} forces are the values, customs and social behavior of people. {{Technological}} forces are new inventions and innovation that solve problems. {{Economic}} forces are the exchange of money, energy, materials and information. {{Ecological}} forces are natural resources, climate and ecosystems. {{Political-legal}} forces are power, laws, regulations and protection. The organization scans these forces to find opportunities and threats early and to {{avoid strategic surprise}}.", { after: 0 }),
]));
add(gap(60));
add(ar("**سلايد 4 (مرتبط):** {{Sustainability}} — بقاء الشركة على المدى الطويل لا يعتمد على الاقتصاد والمجتمع فقط، **بل أيضاً** على النظام البيئي الطبيعي الذي يدعمها. (نفس فكرة الاستدامة في Ch 2 و Ch 3.)", { justify: true }));

add(h2("⭐ سلايد 5 — Climate Change: Six Business Risks", C.ch4));
add(table([
  ["#", "الخطر", "المعنى"],
  [{ c: "1", center: true }, { c: "Regulatory", bold: true }, "New environmental rules and compliance costs — قوانين بيئية جديدة وتكاليف الالتزام"],
  [{ c: "2", center: true }, { c: "Supply chain", bold: true }, "Disruption to sourcing and delivery — تعطّل التوريد والتوصيل"],
  [{ c: "3", center: true }, { c: "Product and technology", bold: true }, "Pressure to adapt products and processes — ضغط لتعديل المنتجات وطرق الإنتاج"],
  [{ c: "4", center: true }, { c: "Litigation", bold: true }, "Legal claims and liability — دعاوى قانونية ومسؤولية"],
  [{ c: "5", center: true }, { c: "Reputational", bold: true }, "Stakeholder perceptions and trust — نظرة أصحاب المصلحة وثقتهم"],
  [{ c: "6", center: true }, { c: "Physical", bold: true }, "Damage from extreme weather and climate — أضرار الطقس المتطرف"],
], [600, 2400, W - 3000], { header: C.ch4, zebra: true }));
add(gap(60));
add(ar("**مفتاح الحفظ:** قانون جديد ← توريد متعطّل ← منتج يتغيّر ← محكمة ← سمعة ← عاصفة", { color: C.skel, after: 20 }));

add(h2("⭐ سلايد 7 — Industry Analysis: Porter's Competitive Forces", C.ch4));
add(ar("إطار Porter يفحص الضغوط التي تحدد مستوى المنافسة في الصناعة. في الوسط المنافسة بين الشركات الموجودة، وحولها باقي القوى:", { justify: true }));
add(porterCh4(), gap(80));
add(table([
  ["القوة", "تكون قوية / مرتفعة عندما… (سلايدات 8–9)"],
  [{ c: "Threat of new entrants", bold: true }, ["يقلّ التهديد كلما ارتفعت حواجز الدخول {{entry barriers}}:", "economies of scale · product differentiation · capital requirements · switching costs · distribution access · cost disadvantages · government policy"]],
  [{ c: "Rivalry", bold: true }, ["تتأثر بـ: عدد المنافسين · نمو الصناعة · خصائص المنتج · تنوّع المنافسين، وأيضاً:", "fixed costs · capacity · exit barriers"]],
  [{ c: "Substitutes", bold: true }, "منتجات مختلفة الشكل تلبّي **نفس الحاجة**، ووجودها يقلل جاذبية الصناعة."],
  [{ c: "Buyer power", bold: true }, "يشترون كميات كبيرة · switching costs منخفضة · بدائل موردين كثيرة · يستطيعون إنتاج المدخلات بأنفسهم."],
  [{ c: "Supplier power", bold: true }, "عدد قليل يسيطر · مدخلات فريدة · التحويل مكلف · بدائل قليلة · يستطيعون forward integration."],
], [2400, W - 2400], { header: C.ch4, zebra: true }));
add(gap(80));
add(box(C.ans, "جواب نموذجي مقترح — Explain Porter's competitive forces", [
  en("Porter's framework explains the pressures that decide the level of competition in an industry. In the center is {{rivalry among existing firms}}. The {{threat of new entrants}} is low when entry barriers are high, for example economies of scale, capital requirements and government policy. The {{threat of substitutes}} comes from different products that satisfy the same customer need. {{Buyer power}} is high when buyers purchase large volumes or face low switching costs. {{Supplier power}} is high when a few suppliers dominate or their inputs are unique. The chapter adds {{other stakeholders}} as a {{sixth force}}. A company studies these forces to understand how attractive the industry is.", { after: 0 }),
]));
add(gap(80));
add(box(C.warn, "تنبيه امتحان", [
  bullet("نموذج Porter الأصلي فيه **5 قوى**، لكن هذا التشابتر يضيف **Other stakeholders** كقوة **سادسة**، وسلايد 15 يقول «the six forces». لو سُئل حسب السلايد: **ست قوى**.", { after: 0 }),
]));

add(h2("⭐ سلايد 12 — Four Strategic Types", C.ch4));
add(table([
  ["النوع", "من السلايد", "للفهم بالعربي"],
  [{ c: "Defenders", bold: true }, "Narrow product lines; emphasize efficiency in existing operations.", "يدافع عن الموجود: منتجات قليلة وكفاءة عالية."],
  [{ c: "Prospectors", bold: true }, "Broad product lines; emphasize innovation and market opportunities.", "ينقّب عن الجديد: منتجات كثيرة وابتكار."],
  [{ c: "Analyzers", bold: true }, "Operate in both stable and changing product-market areas.", "يجمع الاثنين: جزء مستقر وجزء متغيّر."],
  [{ c: "Reactors", bold: true }, "Lack a consistent relationship among strategy, structure, and culture.", "يرد فقط بلا خطة منسجمة: النوع الضعيف."],
], [1800, 4200, W - 6000], { header: C.ch4, zebra: true }));
add(gap(80));
add(box(C.ans, "جواب نموذجي مقترح — Explain the four strategic types", [
  en("Companies in the same industry can follow four strategic types. {{Defenders}} have narrow product lines and focus on {{efficiency}} in their existing operations. {{Prospectors}} have broad product lines and focus on {{innovation}} and new market opportunities. {{Analyzers}} work in both stable and changing product-market areas, so they mix the two styles. {{Reactors}} do not have a {{consistent relationship}} among strategy, structure and culture, so they only react to changes.", { after: 0 }),
]));

add(h2("⭐ سلايد 15 — Forecasting: Brainstorming and Expert Opinion", C.ch4));
add(table([
  ["الأسلوب", "المعنى"],
  [{ c: "Brainstorming ⭐", bold: true }, "العصف الذهني: مجموعة تطرح أكبر عدد من الأفكار عن المستقبل دون انتقادها في البداية."],
  [{ c: "Expert opinion ⭐", bold: true }, "رأي الخبراء: الاعتماد على تقديرات أشخاص لهم خبرة في المجال لتوقّع ما قد يحدث."],
  [{ c: "الباقي", bold: true }, "Statistical modeling · Prediction markets · Trend extrapolation · Scenario writing."],
], [2400, W - 2400], { header: C.ch4 }));
add(gap(60));
add(ar("**جمل من السلايدات تصلح لأسئلة True/False:**", { after: 20 }));
add(en("• Forecasting describes what **could** happen, not what **certainly will** happen.", { left: true, after: 20 }));
add(en("• Results depend on assumptions; faulty **assumptions** are a major source of error.", { left: true, after: 20 }));
add(en("• Scanning reveals current conditions and trends; forecasting explores possible futures.", { left: true, after: 70 }));
add(ar("**ملاحظة:** شرح Brainstorming و Expert opinion بالعربي أعلاه من عندي؛ السلايد يذكر الأسماء فقط. شرح الدكتور غداً هو المرجع.", { color: C.grey, size: 19 }));

add(h2("باقي التشابتر في سطور (أقل أهمية)", C.ch4));
add(table([
  ["الموضوع", "الفكرة"],
  [{ c: "Task environment + Issues priority matrix (6)", bold: true }, "مجموعات تؤثر وتتأثر بالشركة مباشرة. المصفوفة: حدّد الاتجاهات ← قدّر احتمالها (low–high) ← قدّر أثرها على الشركة."],
  [{ c: "Industry evolution (10)", bold: true }, "Fragmented: منافسون صغار كثيرون · Consolidated: شركات كبيرة قليلة تسيطر."],
  [{ c: "International industries (10)", bold: true }, "Multidomestic: استراتيجية لكل دولة · Regional · Global: عمليات عالمية بتكييف محلي قليل."],
  [{ c: "Strategic groups (11)", bold: true }, "شركات تتبع استراتيجيات متشابهة بموارد متشابهة."],
  [{ c: "Hypercompetition + KSF (13)", bold: true }, "الميزة التنافسية لم تعد تدوم طويلاً · Key success factors: متغيرات تؤثر بقوة على الموقع التنافسي."],
  [{ c: "Competitive intelligence (14)", bold: true }, "برنامج رسمي لجمع المعلومات عن المنافسين: أهدافهم وقيمتهم للعملاء وعملاؤهم المستهدفون."],
], [3300, W - 3300], { header: C.ch4, zebra: true }));
add(gap(90), notesBox("Chapter 4"));

// ======================= FINAL PAGE =======================
add(pageBreak(), h1("مفاتيح الحفظ وأسئلة لمحاضرة الغد", C.navy));
add(table([
  ["الموضوع", "المفتاح", "Ch"],
  ["مراحل Strategic Management", "F – I – E: Formulation → Implementation → Evaluation and control", { c: "1", center: true }],
  ["⭐ خطوات القرار (آخر رسمة)", "Goal → Measure → Collect → Reports → Decision Support → Top Management → Apply", { c: "1", center: true }],
  ["⭐ أسهم Corporate Structure", "Down: Elect, Appoint and Monitor · Up: Reports, Answerable", { c: "2", center: true }],
  ["مسؤوليات المجلس", "L – A – R – S: Leadership, Approving, Risks, Sustainability", { c: "2", center: true }],
  ["أدوار المجلس", "M – E – S: Monitor, Evaluate, Start and define", { c: "2", center: true }],
  ["التخطيط والبيئة", "Top-down = turbulent · Bottom-up = stable", { c: "2", center: true }],
  ["جواب أي سؤال Evaluate", "O – R – W – C: Opinion, Reasons, Weak point, Conclusion", { c: "2", center: true }],
  ["مسؤوليات Carroll", "E – L – E – D: Economic → Legal → Ethical → Discretionary", { c: "3", center: true }],
  ["أسئلة القرار الأخلاقي", "U – R – J: Utility, Rights, Justice", { c: "3", center: true }],
  ["⭐ البيئة الخارجية", "S – T – E – E – P: Sociocultural, Technological, Economic, Ecological, Political-legal", { c: "4", center: true }],
  ["⭐ مخاطر المناخ الست", "Regulatory · Supply chain · Product and technology · Litigation · Reputational · Physical", { c: "4", center: true }],
  ["⭐ قوى Porter", "Rivalry + New entrants + Substitutes + Buyers + Suppliers + Other stakeholders (6th)", { c: "4", center: true }],
  ["⭐ الأنواع الاستراتيجية", "D – P – A – R: Defenders, Prospectors, Analyzers, Reactors", { c: "4", center: true }],
], [2700, W - 2700 - 600, 600], { header: C.navy, zebra: true }));
add(gap(120));
add(box(C.focus, "أسئلة تُطرح على الدكتور غداً (لتثبيت المهم)", [
  bullet("هل الميدترم يشمل Chapter 4، أم يتوقف عند Chapter 3؟", { after: 30 }),
  bullet("قوى Porter في الامتحان: خمس أم ست (مع Other stakeholders)؟", { after: 30 }),
  bullet("هل أسئلة الامتحان من الواجبات فقط، أم فيها أسئلة True/False من السلايدات مثل Edugate؟", { after: 30 }),
  bullet("هل ملف Revision 1 (أسئلة Ch 1 و Ch 2) هو نموذج لأسئلة الميدترم؟", { after: 0 }),
]));
add(gap(120));
add(box(C.grey, "بعد المحاضرة", [
  ar("تُرسل ملاحظات الغد (صور أو كلام)، فيُحدَّث هذا الملف: تُضاف النجوم الجديدة، ويُحذف ما قال الدكتور إنه غير مطلوب، ثم نبدأ الدراسة المركّزة للميدترم.", { justify: true, after: 0 }),
], { fill: "FFFFFF" }));

// =====================================================================
const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: BODY } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 30, bold: true }, paragraph: { spacing: { before: 0, after: 140 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 25, bold: true }, paragraph: { spacing: { before: 200, after: 90 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  sections: [{
    properties: { page: { size: { width: PAGE_W, height: 16838 }, margin: { top: MARGIN, bottom: MARGIN, left: MARGIN, right: MARGIN } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [
      new TextRun({ font: FONT, size: 16, color: "8A949E", text: "Strategic Management — الملف التمهيدي · " }),
      new TextRun({ font: FONT, size: 16, color: "8A949E", children: [PageNumber.CURRENT] }),
    ] })] }) },
    children: body,
  }],
});
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(OUT, b); console.log("written", OUT); });
