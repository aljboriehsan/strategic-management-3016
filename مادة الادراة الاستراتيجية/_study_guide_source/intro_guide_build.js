// Builds «الملف التمهيدي للمادة.docx» — short formal overview (Ch 1–4).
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
  new Paragraph({ bidirectional: true, alignment: AlignmentType.CENTER, spacing: { before: 200, after: 60 }, children: runs("الملخص التمهيدي لمقرر الإدارة الاستراتيجية", { rtl: true, size: 44, bold: true, color: C.navy }) }),
  en("Strategic Management and Decision Making (7043016)", { center: true, size: 26, bold: true, color: C.ch2, after: 40 }),
  ar("مدخل إلى الفصول الأربعة الأولى · الواجبات الرئيسية · أبرز المفاهيم", { center: true, size: 20, color: C.grey, after: 160 }),
  box(C.navy, "حول هذا الملخص", [
    bullet("يقدّم هذا الملخص نظرة عامة على الفصول من الأول إلى الرابع، ويركّز على المفاهيم الرئيسية والواجبات المرتبطة بها.", { after: 30 }),
    bullet("الإجابات النموذجية مكتوبة باللغة الإنجليزية، لأن الامتحان يُعقد بها.", { after: 30 }),
    bullet("يشير الرمز ⭐ إلى موضوع محوري في الفصل.", { after: 30 }),
    bullet("تُحفظ المصطلحات المظللة، مثل {{Strategy}}، بصيغتها الإنجليزية.", { after: 0 }),
  ]),
  gap(120),
  h2("المقرر في صفحة واحدة", C.navy),
  table([
    ["الفصل", "السؤال المحوري", "⭐ الموضوع المحوري", "الواجبات المرتبطة"],
    [{ c: "Ch 1 · Foundations of Strategic Planning and Strategic Management", bold: true, color: C.ch1 }, "كيف تصل المنظمة إلى استراتيجيتها؟", "مخطط خطوات اتخاذ القرار الاستراتيجي", "A1 · A2 (part 1) · A4 (figure 1) · R1–R5"],
    [{ c: "Ch 2 · Corporate Governance", bold: true, color: C.ch2 }, "من يتخذ القرار، ومن يراقب تنفيذه؟", "مخطط الهيكل المؤسسي Corporate Structure", "A2 (part 2) · A3 · A4 (figure 2) · R6–R11"],
    [{ c: "Ch 3 · Social Responsibility and Ethics", bold: true, color: C.ch3 }, "لماذا لا يكفي الربح وحده؟", "المسؤولية الاجتماعية ومسؤوليات Carroll", "A5 · Pre/Post-Question"],
    [{ c: "Ch 4 · Scanning the Environment", bold: true, color: C.ch4 }, "كيف ترصد المنظمة بيئتها وتستعد للمستقبل؟", "STEEP · مخاطر المناخ · قوى Porter · الأنواع الاستراتيجية", "—"],
  ], [2900, 2300, 2346, 2200], { zebra: true }),
  gap(100),
  box(C.ch2, "العلاقة بين الفصول", [
    ar("يبيّن **الفصل الأول** أن اختيار الاستراتيجية يسبقه فحص البيئة وجمع البيانات، ويشرح **الفصل الرابع** أدوات فحص البيئة الخارجية، مثل STEEP وقوى Porter والتنبؤ.", { justify: true, after: 50 }),
    ar("يحدد **الفصل الثاني** الجهة التي تقترح الخطة (الإدارة) والجهة التي تعتمدها وتراقب تنفيذها (مجلس الإدارة)، ويؤكد **الفصل الثالث** ضرورة مراعاة المجتمع وأصحاب المصلحة والأخلاقيات إلى جانب الربح.", { justify: true, after: 0 }),
  ]),
);

// ======================= CHAPTER 1 =======================
add(pageBreak(), h1("الفصل الأول — Foundations of Strategic Planning and Strategic Management", C.ch1));
add(box(C.ch1, "مدخل", [
  ar("**الفكرة المركزية (Central Idea):** تسعى المنظمات اليوم إلى البقاء {{survive}} والمحافظة على قدرتها التنافسية {{competitive}} في مواجهة ضغوط داخلية وخارجية، مثل {{globalization}} و{{digital transformation}} والمنافسة؛ ومن هنا تبرز الحاجة إلى خارطة طريق واضحة، وهي الاستراتيجية {{Strategy}}.", { justify: true }),
  ar("**مراحل الوصول إلى الاستراتيجية كما وردت في الفصل:**", { after: 20 }),
  en("scan the environment → define mission → formulate strategy → use data and decision support → choose → implement and evaluate", { left: true, size: 19, color: C.ch1, bold: true, after: 0 }),
], { fill: LIGHT.ch1 }));
add(gap(90));
add(table([
  ["المفهوم", "التعريف المختصر", "القسم"],
  [{ c: "Strategy", bold: true }, ["خارطة طريق طويلة المدى تنقل المنظمة من وضعها الحالي إلى الوضع المنشود، عبر تحقيق أهدافها واكتساب ميزة تنافسية {{competitive advantage}}. وتجيب عن ثلاثة أسئلة:", "Where are we now? · Where do we want to go? · How will we get there?"], { c: "1.1", center: true }],
  [{ c: "Strategic Management", bold: true }, ["عملية مستمرة {{continuous process}} تتكون من أربعة أنشطة، وتمر بثلاث مراحل:", "analyzing · formulating · implementing · evaluating", "Formulation → Implementation → Evaluation and control"], { c: "1.2", center: true }],
  [{ c: "أهمية الإدارة الاستراتيجية", bold: true }, ["تحقق أربع فوائد:", "clear long-term objectives · opportunities and threats · strengths and weaknesses · respond to environmental changes"], { c: "1.3", center: true }],
  [{ c: "Historical evolution", bold: true }, ["أربع مراحل تاريخية:", "Basic financial planning → Forecast-based planning → Externally oriented strategic planning → Strategic management"], { c: "1.5", center: true }],
  [{ c: "Decision support", bold: true }, "توظيف المعلومات والأساليب التحليلية والنماذج والتقنية لمساعدة المديرين على تقييم البدائل، ويبقى **القرار النهائي مسؤولية الإدارة لا النظام**.", { c: "1.6", center: true }],
  [{ c: "Digital technologies", bold: true }, "BI = تقارير ولوحات متابعة · Big Data = أنماط في البيانات الضخمة · AI = التنبؤ والتصنيف · DSS = مقارنة البدائل والسيناريوهات · Digital platforms = قنوات جديدة للوصول إلى العملاء", { c: "1.7", center: true }],
], [2200, W - 2200 - 800, 800], { header: C.ch1, zebra: true }));

add(h2("⭐ مخطط خطوات اتخاذ القرار الاستراتيجي (Assignment 4 — Figure 1)", C.ch1));
add(ar("يلخّص المخطط الأخير في الفصل مراحل الوصول إلى القرار الاستراتيجي في سبع خطوات متتابعة، وقد ورد في السؤال الأول من Assignment 4.", { justify: true }));
add(flowCh1(), gap(90));
add(box(C.ans, "إجابة نموذجية — Assignment 4, Figure 1", [
  en("The organization sets the {{long-term goal}} that it wants to reach, for example getting 30% of the market share in its field. Then it {{measures its current situation}} and how far it is from the goal. After that, it {{collects data}} such as sales, costs, competitors and customers, and it {{analyzes}} this data. The results of this analysis are written in {{reports}} that are clear and easy for managers to read. Managers use {{decision support systems}}, which use these reports to build {{scenarios}} and give different options. {{Top management}} compares these options and chooses the best one, based on its vision and direction. Finally, the chosen option is {{put into action}}, followed up, and the results are checked.", { after: 0 }),
]));
add(gap(90));
add(box(C.warn, "ملاحظات مهمة", [
  bullet("يُشرح المخطط بالمرور على خطواته السبع **بالترتيب** دون إغفال أي خطوة، ويعزّز المثال الرقمي (30% market share) الإجابة.", { after: 30 }),
  bullet("ترتبط الأسئلة الثلاثة التي تجيب عنها الاستراتيجية بخطوات المخطط:", { after: 20 }),
  en("Where are we now? = Measure Current Situation · Where do we want to go? = Strategic Goal · How will we get there? = Choose and Apply", { left: true, size: 19, after: 0 }),
]));

add(h2("أسئلة الفصل الأول في الواجبات والمراجعة", C.ch1));
add(table([
  ["السؤال", "عناصر الإجابة"],
  ["A1-Q1 · R1 · R2: Define strategy and strategic management", ["roadmap + 3 questions", "continuous process + F–I–E"]],
  ["A1-Q2: pitfalls (internal and external factors)", ["معنى العبارة ← العوامل الداخلية ← العوامل الخارجية ← المعالجة:", "scan the environment + evaluation and control"]],
  ["A2 (part 1) · R5: How does an organization arrive at its plan?", "خطوات المخطط السبع"],
  ["R3: Why do organizations need SM?", "survive + competitive + الفوائد الأربع"],
  ["R4: SM and digital technologies", "الأدوات الرقمية الخمس ووظيفة كل منها"],
], [4300, W - 4300], { header: C.ch1, zebra: true }));
add(gap(90));
add(box(C.skel, "نقاط المراجعة — الفصل الأول", [
  en("F – I – E = Formulation → Implementation → Evaluation and control", { left: true, bold: true, after: 30 }),
  en("Goal → Measure → Collect → Reports → Decision Support → Top Management → Apply", { left: true, bold: true, after: 0 }),
]));

// ======================= CHAPTER 2 =======================
add(pageBreak(), h1("الفصل الثاني — Corporate Governance", C.ch2));
add(box(C.ch2, "مدخل", [
  ar("تحدد الحوكمة {{Corporate governance}} **آلية اتخاذ القرارات ومراقبتها**، في حين تحدد الإدارة الاستراتيجية **اتجاه المنظمة** وسبل تحقيق أهدافها. وتقوم الحوكمة على العلاقة بين ثلاثة أطراف في تحديد اتجاه الشركة وأدائها:", { justify: true }),
  bullet("{{Shareholders}}: يشاركون في الأرباح دون أن يتحملوا مسؤولية التشغيل.", { after: 30 }),
  bullet("{{Management}} (مثل CEO): تتولى إدارة الشركة دون أن تكون مسؤولة عن توفير التمويل.", { after: 30 }),
  bullet("{{Board of Directors}}: يلتزم باعتماد جميع القرارات التي تؤثر في {{long-run performance}}، ويضم أعضاء من داخل الشركة وخارجها.", { after: 0 }),
], { fill: LIGHT.ch2 }));
add(gap(90));
add(table([
  ["المفهوم", "التعريف المختصر"],
  [{ c: "Responsibilities of the Board (General)", bold: true }, "L–A–R–S: Corporate leadership · Approving and controlling the implementation of the strategic plan · Predicting risks · Sustainability"],
  [{ c: "Role of the Board in SM (Specific)", bold: true }, "M–E–S: **Monitor** متابعة تنفيذ الخطة بعد اعتمادها · **Evaluate** مراجعة القرارات وقبولها أو رفضها وتقديم المشورة · **Start and define** تحديد الرسالة (mission) والخطط بالتنسيق مع الإدارة."],
  [{ c: "Inside / Outside directors", bold: true }, ["Inside (management directors): موظفون تنفيذيون في الشركة.", "Outside (non-management): ليسوا من موظفي الشركة، وقد يكونون مديرين في شركات أخرى."]],
  [{ c: "Interlocking directorates", bold: true }, ["Direct: اشتراك شركتين في عضو واحد، أو عضوية مسؤول تنفيذي من شركة في مجلس شركة أخرى. Indirect: ارتباط عبر شركة ثالثة. وتتمثل فائدتاه في:", "inside information + objective expertise"]],
  [{ c: "Nomination and election", bold: true }, "جرت العادة أن يختار CEO المرشحين، ويقتصر دور المساهمين على الموافقة."],
  [{ c: "Top management", bold: true }, ["يتولاها CEO بالتنسيق مع COO ونواب الرئيس، ولها مسؤوليتان رئيسيتان، ويدعمها strategic planning staff:", "executive leadership and strategic vision · managing the strategic planning process"]],
  [{ c: "Top-down / Bottom-up", bold: true }, "Top-down أنسب للبيئات المضطربة {{turbulent}} · Bottom-up أنسب للشركات متعددة الأقسام في البيئات المستقرة {{stable}}."],
], [2700, W - 2700], { header: C.ch2, zebra: true }));

add(h2("⭐ مخطط الهيكل المؤسسي (Assignment 4 — Figure 2)", C.ch2));
add(ar("يوضّح المخطط توزيع السلطة بين الأطراف الثلاثة واتجاه العلاقات بينها، وقد ورد في السؤال الثاني من Assignment 4.", { justify: true }));
add(govCh2(), gap(90));
add(box(C.ans, "إجابة نموذجية — Assignment 4, Figure 2", [
  en("The figure shows how power is divided in organizations and how it moves. {{Shareholders}} are the people who own shares in the company. They {{elect}} the {{Board of Directors}}. The Board chooses the president or the general manager of the company and {{appoints}} the senior staff. The Board also {{watches the work}} of the managers. {{Management}} runs the daily work of the company, gives instructions to the employees, and sends {{reports}} to the Board. The Board is {{answerable}} to the shareholders, and management {{conducts the business}}.", { after: 0 }),
]));
add(gap(90));
add(box(C.warn, "ملاحظات مهمة", [
  bullet("تشمل الإجابة الأسهم الأربعة في المخطط: باتجاه الأسفل **Elect** ثم **Appoint and Monitor**، وباتجاه الأعلى **Reports** ثم **Answerable**.", { after: 30 }),
  bullet("تذكر صفحة مسؤوليات المجلس عبارة «five responsibilities»، غير أنها تعدّد **أربع** مسؤوليات فقط، وتُبنى الإجابة على المسؤوليات الأربع المذكورة.", { after: 0 }),
]));

add(h2("أسئلة الفصل الثاني في الواجبات والمراجعة", C.ch2));
add(table([
  ["السؤال", "عناصر الإجابة"],
  ["A2 (part 2): دور مجلس الإدارة في مراجعة الخطة واعتمادها", "الأطراف الثلاثة ← مسؤوليتا الإدارة العليا ← دور المجلس: approve ← evaluate ← risks and sustainability ← monitor"],
  ["A3-Q1 (حالة Nuqul Group): أدوار CEO والمساهمين والمجلس في اختيار الأعضاء", "يقترح CEO المرشحين · يتخذ المساهمون القرار النهائي لأن المجلس answerable لهم · عدم قبول جميع الترشيحات يحفظ استقلالية المجلس"],
  ["A3-Q2: تقييم قرار المجلس بالموافقة المشروطة", ["O–R–W–C: Opinion → Reasons → Weak point → Conclusion", "المبررات: الشرطان المفروضان، وسقف التمويل تطبيقاً لـ predicting risks"]],
  ["R6 · R7 · R8", ["تعريف المجلس وأهميته · نوعا الأعضاء + M–E–S", "المسؤوليات L–A–R–S"]],
  ["R9 · R10 · R11", ["Interlocking: direct / indirect وفائدتاه", "مسؤوليتا Top Management · Top-down مقابل Bottom-up"]],
], [4300, W - 4300], { header: C.ch2, zebra: true }));

// ======================= CHAPTER 3 =======================
add(pageBreak(), h1("الفصل الثالث — Social Responsibility and Ethics in Strategic Management", C.ch3));
add(box(C.ch3, "مدخل", [
  ar("تعني المسؤولية الاجتماعية {{Social responsibility}} أن مسؤوليات الشركة **تتجاوز تحقيق الربح**، فعليها مراعاة أثر قراراتها وأنشطتها في المجتمع والموظفين والعملاء والبيئة وسائر أصحاب المصلحة؛ ولذلك لا تقتصر القرارات الاستراتيجية على تحقيق الأهداف والأرباح.", { justify: true, after: 0 }),
], { fill: LIGHT.ch3 }));
add(gap(90));
add(table([
  ["المفهوم", "التعريف المختصر"],
  [{ c: "Friedman (الرأي التقليدي)", bold: true }, "الهدف الأساسي للشركة هو {{profit maximization}}، مع أدنى قدر من التدخل الحكومي (laissez-faire)، ويرفض مفهوم المسؤولية الاجتماعية."],
  [{ c: "Carroll: 4 responsibilities", bold: true }, "E–L–E–D بالترتيب: **Economic** إنتاج سلع وخدمات ذات قيمة لسداد حقوق الدائنين والمساهمين · **Legal** الالتزام بالقوانين · **Ethical** الالتزام بما يقبله المجتمع من سلوك · **Discretionary** التزامات طوعية بحتة."],
  [{ c: "Sustainability", bold: true }, "مفهوم أوسع من حماية البيئة، يشمل issues و concerns و {{trade-offs}}، أي الموازنة بين المصالح بقبول تكلفة أو التخلي عن منفعة."],
  [{ c: "Stakeholder analysis", bold: true }, ["ثلاث خطوات: Primary (علاقة مباشرة) ← Secondary (علاقة غير مباشرة) ← Estimate the impact.", "ثم تقرر الإدارة دعوتهم إلى مناقشة البدائل، مع الإقرار بأن بعض المجموعات ستبقى غير راضية."]],
  [{ c: "Reasons for unethical behavior", bold: true }, "غياب معيار عالمي {{no worldwide standard}} · اختلاف القيم · ضغط الأرباح الفصلية قصيرة الأجل {{short-term profits}}."],
  [{ c: "Moral relativism", bold: true }, "أربعة أنواع: Role · Social Group («everyone is doing it») · Cultural · Naïve."],
  [{ c: "Kohlberg's levels", bold: true }, "Preconventional (المصلحة الشخصية وتجنّب العقاب) ← Conventional (القوانين والأعراف) ← Principled (المبادئ والقيم الذاتية)."],
  [{ c: "Encouraging ethics", bold: true }, ["يحدد {{Code of ethics}} السلوك المتوقع من الموظفين، وتُتخذ القرارات الأخلاقية وفق ثلاثة مداخل وثلاثة أسئلة:", "Benefits · Individual Rights · Justice", "U–R–J: Utility · Rights · Justice"]],
], [2700, W - 2700], { header: C.ch3, zebra: true }));

add(h2("الواجب المرتبط بالفصل الثالث: Assignment 5", C.ch3));
add(ar("سؤال مقالي (صفحة كاملة على الأقل) عن أهمية تبنّي خطة استراتيجية تركّز على المسؤولية الاجتماعية ومصالح أصحاب المصلحة والقرار الأخلاقي، لتحقيق النجاح والاستدامة على المدى الطويل.", { justify: true }));
add(box(C.skel, "هيكل الإجابة — Assignment 5 (ست فقرات)", [
  en("1. Meaning: the plan is a roadmap + social responsibility goes beyond profits.", { left: true, after: 20 }),
  en("2. Friedman (profit only) vs. Carroll (economic, legal, ethical, discretionary).", { left: true, after: 20 }),
  en("3. Stakeholders: primary (direct) + secondary (indirect) + what each group gives and expects.", { left: true, after: 20 }),
  en("4. Stakeholder analysis: 3 steps + invite input + some groups stay dissatisfied.", { left: true, after: 20 }),
  en("5. Ethics: 3 reasons for unethical behavior → code of ethics → utility, rights, justice.", { left: true, after: 20 }),
  en("6. Sustainability (issues, concerns, trade-offs) → trust, sustainability, performance.", { left: true, after: 40 }),
  ar("تسلسل الفقرات: المعنى ← الرأيان ← الأطراف ← التحليل ← الأخلاقيات ← الاستدامة.", { bold: true, after: 0 }),
]));
add(gap(90));
add(table([
  ["سؤال التقييم (Edugate)", "الإجابة", "التعليل"],
  ["Pre-Question: the plan should focus **only** on maximizing profits and satisfying shareholders…", { c: "False", bold: true, center: true, color: C.warn }, "تمثل العبارة رأي Friedman، بينما يؤكد الفصل أن مسؤولية الشركة تتجاوز الربح، وكلمة only هي موضع الخطأ."],
  ["Post-Question: a plan with social responsibility, all stakeholders and ethics builds trust, sustainability and performance.", { c: "True", bold: true, center: true, color: C.ans }, "تجمع العبارة المحاور الثلاثة ونتائجها."],
], [4200, 1000, W - 5200], { header: C.ch3 }));
add(gap(90));
add(box(C.warn, "ملاحظات مهمة", [
  bullet("إذا نُسبت العبارة صراحةً إلى Friedman فهي **صحيحة**، لأنها تصف رأيه:", { after: 20 }),
  en("“According to Friedman, the primary goal of business is profit maximization.” → True", { left: true, size: 19, after: 40 }),
  bullet("لم يرد موضوعا Moral relativism و Kohlberg في أي واجب حتى الآن.", { after: 0 }),
]));

// ======================= CHAPTER 4 =======================
add(pageBreak(), h1("الفصل الرابع — Scanning the Environment", C.ch4));
add(box(C.ch4, "مدخل", [
  ar("يتناول الفصل كيفية رصد المنظمة للتغيرات في بيئتها، وفهم المنافسة، والاستعداد للمستقبل، من خلال ثلاثة محاور:", { justify: true, after: 20 }),
  en("{{Environmental scanning}} · {{Industry analysis}} · {{Forecasting}}", { left: true, after: 70 }),
  ar("**التعريف (صفحة 2):**", { after: 20 }),
  en("Environmental scanning is the monitoring, evaluation, and {{dissemination of information}} from the external and internal environments to key people in the corporation.", { after: 50 }),
  ar("**الهدف:** {{Avoid strategic surprise}}، ودعم استمرارية الشركة على المدى الطويل.", { after: 0 }),
], { fill: LIGHT.ch4 }));

add(h2("⭐ البيئة الخارجية: STEEP (صفحة 3)", C.ch4));
add(table([
  ["الحرف", "القوة", "المعنى"],
  [{ c: "S", bold: true, center: true, color: C.ch4 }, { c: "Sociocultural", bold: true }, "Values, customs, and social behavior — القيم والعادات والسلوك الاجتماعي"],
  [{ c: "T", bold: true, center: true, color: C.ch4 }, { c: "Technological", bold: true }, "Inventions and problem-solving innovation — الاختراعات والابتكار"],
  [{ c: "E", bold: true, center: true, color: C.ch4 }, { c: "Economic", bold: true }, "Exchange of money, energy, materials, and information — تبادل المال والطاقة والمواد والمعلومات"],
  [{ c: "E", bold: true, center: true, color: C.ch4 }, { c: "Ecological", bold: true }, "Natural resources, climate, and ecosystems — الموارد الطبيعية والمناخ والنظم البيئية"],
  [{ c: "P", bold: true, center: true, color: C.ch4 }, { c: "Political-legal", bold: true }, "Power, laws, regulations, and protection — السلطة والقوانين والأنظمة"],
], [900, 2100, W - 3000], { header: C.ch4, zebra: true }));
add(gap(80));
add(box(C.ans, "إجابة نموذجية — Explain the STEEP forces of the external environment", [
  en("The external environment has five broad forces, called {{STEEP}}. {{Sociocultural}} forces are the values, customs and social behavior of people. {{Technological}} forces are new inventions and innovation that solve problems. {{Economic}} forces are the exchange of money, energy, materials and information. {{Ecological}} forces are natural resources, climate and ecosystems. {{Political-legal}} forces are power, laws, regulations and protection. The organization scans these forces to find opportunities and threats early and to {{avoid strategic surprise}}.", { after: 0 }),
]));
add(gap(60));
add(ar("**الاستدامة (صفحة 4):** {{Sustainability}} — لا يعتمد بقاء الشركة على المدى الطويل على النظامين الاقتصادي والاجتماعي فحسب، بل على النظام البيئي الطبيعي الذي يدعمها أيضاً، وهو امتداد لمفهوم الاستدامة في الفصلين الثاني والثالث.", { justify: true }));

add(h2("⭐ مخاطر تغيّر المناخ الست (صفحة 5)", C.ch4));
add(table([
  ["#", "الخطر", "المعنى"],
  [{ c: "1", center: true }, { c: "Regulatory", bold: true }, "New environmental rules and compliance costs — أنظمة بيئية جديدة وتكاليف الامتثال"],
  [{ c: "2", center: true }, { c: "Supply chain", bold: true }, "Disruption to sourcing and delivery — تعطّل التوريد والتسليم"],
  [{ c: "3", center: true }, { c: "Product and technology", bold: true }, "Pressure to adapt products and processes — الضغط لتكييف المنتجات والعمليات"],
  [{ c: "4", center: true }, { c: "Litigation", bold: true }, "Legal claims and liability — الدعاوى القانونية والمسؤولية"],
  [{ c: "5", center: true }, { c: "Reputational", bold: true }, "Stakeholder perceptions and trust — تصورات أصحاب المصلحة وثقتهم"],
  [{ c: "6", center: true }, { c: "Physical", bold: true }, "Damage from extreme weather and climate — أضرار الظواهر الجوية المتطرفة"],
], [600, 2400, W - 3000], { header: C.ch4, zebra: true }));

add(h2("⭐ تحليل الصناعة: قوى Porter التنافسية (صفحة 7)", C.ch4));
add(ar("يدرس إطار Porter الضغوط التي تحدد مستوى المنافسة في الصناعة، وتتوسطها المنافسة بين الشركات القائمة:", { justify: true }));
add(porterCh4(), gap(80));
add(table([
  ["القوة", "العوامل المؤثرة (صفحتا 8–9)"],
  [{ c: "Threat of new entrants", bold: true }, ["ينخفض التهديد كلما ارتفعت حواجز الدخول {{entry barriers}}:", "economies of scale · product differentiation · capital requirements · switching costs · distribution access · cost disadvantages · government policy"]],
  [{ c: "Rivalry", bold: true }, ["تتأثر بعدد المنافسين ونمو الصناعة وخصائص المنتج وتنوّع المنافسين، إضافة إلى:", "fixed costs · capacity · exit barriers"]],
  [{ c: "Substitutes", bold: true }, "منتجات أو خدمات مختلفة تلبّي **الحاجة نفسها** لدى العميل، ويحدّ توافرها من جاذبية الصناعة."],
  [{ c: "Buyer power", bold: true }, "تزداد عند الشراء بكميات كبيرة، وانخفاض switching costs، وتعدد الموردين، أو قدرة المشترين على إنتاج المدخلات بأنفسهم."],
  [{ c: "Supplier power", bold: true }, "تزداد عند سيطرة عدد قليل من الموردين، أو تفرّد المدخلات، أو ارتفاع تكلفة التحويل، أو قلة البدائل، أو القدرة على forward integration."],
], [2400, W - 2400], { header: C.ch4, zebra: true }));
add(gap(80));
add(box(C.ans, "إجابة نموذجية — Explain Porter's competitive forces", [
  en("Porter's framework explains the pressures that decide the level of competition in an industry. In the center is {{rivalry among existing firms}}. The {{threat of new entrants}} is low when entry barriers are high, for example economies of scale, capital requirements and government policy. The {{threat of substitutes}} comes from different products that satisfy the same customer need. {{Buyer power}} is high when buyers purchase large volumes or face low switching costs. {{Supplier power}} is high when a few suppliers dominate or their inputs are unique. The chapter adds {{other stakeholders}} as a {{sixth force}}. A company studies these forces to understand how attractive the industry is.", { after: 0 }),
]));
add(gap(80));
add(box(C.warn, "ملاحظات مهمة", [
  bullet("يتضمن نموذج Porter الأصلي **خمس قوى**، ويضيف هذا الفصل Other stakeholders قوةً **سادسة**، وتشير صفحة 15 إلى «the six forces».", { after: 0 }),
]));

add(h2("⭐ الأنواع الاستراتيجية الأربعة (صفحة 12)", C.ch4));
add(table([
  ["النوع", "التعريف", "التوضيح"],
  [{ c: "Defenders", bold: true }, "Narrow product lines; emphasize efficiency in existing operations.", "يحافظ على أسواقه الحالية بخطوط منتجات محدودة وكفاءة عالية."],
  [{ c: "Prospectors", bold: true }, "Broad product lines; emphasize innovation and market opportunities.", "يبحث عن الفرص الجديدة بخطوط منتجات واسعة وابتكار مستمر."],
  [{ c: "Analyzers", bold: true }, "Operate in both stable and changing product-market areas.", "يجمع بين النمطين في مجالات مستقرة وأخرى متغيرة."],
  [{ c: "Reactors", bold: true }, "Lack a consistent relationship among strategy, structure, and culture.", "يفتقر إلى الانسجام بين الاستراتيجية والهيكل والثقافة، فيكتفي بردّ الفعل."],
], [1800, 4200, W - 6000], { header: C.ch4, zebra: true }));
add(gap(80));
add(box(C.ans, "إجابة نموذجية — Explain the four strategic types", [
  en("Companies in the same industry can follow four strategic types. {{Defenders}} have narrow product lines and focus on {{efficiency}} in their existing operations. {{Prospectors}} have broad product lines and focus on {{innovation}} and new market opportunities. {{Analyzers}} work in both stable and changing product-market areas, so they mix the two styles. {{Reactors}} do not have a {{consistent relationship}} among strategy, structure and culture, so they only react to changes.", { after: 0 }),
]));

add(h2("⭐ أساليب التنبؤ (صفحة 15)", C.ch4));
add(table([
  ["الأسلوب", "المعنى"],
  [{ c: "Brainstorming ⭐", bold: true }, "العصف الذهني: توليد أكبر عدد من الأفكار حول المستقبل ضمن مجموعة، دون تقييمها في المرحلة الأولى."],
  [{ c: "Expert opinion ⭐", bold: true }, "رأي الخبراء: الاستناد إلى تقديرات المختصين في المجال لاستشراف التطورات المحتملة."],
  [{ c: "أساليب أخرى", bold: true }, "Statistical modeling · Prediction markets · Trend extrapolation · Scenario writing"],
], [2400, W - 2400], { header: C.ch4 }));
add(gap(60));
add(ar("**عبارات رئيسية من الفصل:**", { after: 20 }));
add(en("• Forecasting describes what **could** happen, not what **certainly will** happen.", { left: true, after: 20 }));
add(en("• Results depend on assumptions; faulty **assumptions** are a major source of error.", { left: true, after: 20 }));
add(en("• Scanning reveals current conditions and trends; forecasting explores possible futures.", { left: true, after: 70 }));

add(h2("موضوعات أخرى في الفصل", C.ch4));
add(table([
  ["الموضوع", "الفكرة"],
  [{ c: "Task environment + Issues priority matrix (6)", bold: true }, "مجموعات تؤثر في الشركة وتتأثر بها مباشرة. وتقوم المصفوفة على: تحديد الاتجاهات ← تقدير احتمال حدوثها ← تقدير أثرها في الشركة."],
  [{ c: "Industry evolution (10)", bold: true }, "Fragmented: منافسون صغار كثيرون · Consolidated: عدد محدود من الشركات الكبيرة المسيطرة."],
  [{ c: "International industries (10)", bold: true }, "Multidomestic: استراتيجية مستقلة لكل دولة · Regional · Global: عمليات عالمية بتكييف محلي محدود."],
  [{ c: "Strategic groups (11)", bold: true }, "شركات تتبع استراتيجيات متشابهة وتستخدم موارد متشابهة."],
  [{ c: "Hypercompetition + KSF (13)", bold: true }, "الميزة التنافسية أقل ديمومة · Key success factors: متغيرات تؤثر بدرجة كبيرة في الموقع التنافسي."],
  [{ c: "Competitive intelligence (14)", bold: true }, "برنامج منظم لجمع المعلومات عن المنافسين: أهدافهم، والقيمة التي يقدمونها، وعملاؤهم المستهدفون."],
], [3300, W - 3300], { header: C.ch4, zebra: true }));

// ======================= FINAL PAGE =======================
add(pageBreak(), h1("ملخص المراجعة", C.navy));
add(table([
  ["الموضوع", "عناصر الحفظ", "الفصل"],
  ["مراحل Strategic Management", "F – I – E: Formulation → Implementation → Evaluation and control", { c: "1", center: true }],
  ["⭐ خطوات اتخاذ القرار الاستراتيجي", "Goal → Measure → Collect → Reports → Decision Support → Top Management → Apply", { c: "1", center: true }],
  ["⭐ العلاقات في Corporate Structure", "Down: Elect, Appoint and Monitor · Up: Reports, Answerable", { c: "2", center: true }],
  ["مسؤوليات المجلس", "L – A – R – S: Leadership, Approving, Risks, Sustainability", { c: "2", center: true }],
  ["أدوار المجلس", "M – E – S: Monitor, Evaluate, Start and define", { c: "2", center: true }],
  ["التخطيط والبيئة", "Top-down = turbulent · Bottom-up = stable", { c: "2", center: true }],
  ["بنية إجابة أسئلة Evaluate", "O – R – W – C: Opinion, Reasons, Weak point, Conclusion", { c: "2", center: true }],
  ["مسؤوليات Carroll", "E – L – E – D: Economic → Legal → Ethical → Discretionary", { c: "3", center: true }],
  ["أسئلة القرار الأخلاقي", "U – R – J: Utility, Rights, Justice", { c: "3", center: true }],
  ["⭐ البيئة الخارجية", "S – T – E – E – P: Sociocultural, Technological, Economic, Ecological, Political-legal", { c: "4", center: true }],
  ["⭐ مخاطر تغيّر المناخ", "Regulatory · Supply chain · Product and technology · Litigation · Reputational · Physical", { c: "4", center: true }],
  ["⭐ قوى Porter", "Rivalry + New entrants + Substitutes + Buyers + Suppliers + Other stakeholders (6th)", { c: "4", center: true }],
  ["⭐ الأنواع الاستراتيجية", "D – P – A – R: Defenders, Prospectors, Analyzers, Reactors", { c: "4", center: true }],
], [2700, W - 2700 - 850, 850], { header: C.navy, zebra: true }));
add(gap(120));
add(box(C.focus, "أسئلة للمراجعة الذاتية", [
  bullet("ما الخطوات السبع للوصول إلى القرار الاستراتيجي بالترتيب؟", { after: 30 }),
  bullet("ما العلاقات الأربع بين Shareholders و Board of Directors و Management؟", { after: 30 }),
  bullet("ما مسؤوليات Carroll الأربع، وبمَ يختلف رأيه عن رأي Friedman؟", { after: 30 }),
  bullet("ما القوى الخمس في تحليل STEEP، وما المخاطر الست لتغيّر المناخ؟", { after: 30 }),
  bullet("ما قوى Porter، وما القوة السادسة التي يضيفها الفصل الرابع؟", { after: 30 }),
  bullet("ما الفرق بين Defenders و Prospectors و Analyzers و Reactors؟", { after: 0 }),
]));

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
      new TextRun({ font: FONT, size: 16, color: "8A949E", text: "Strategic Management — الملخص التمهيدي · " }),
      new TextRun({ font: FONT, size: 16, color: "8A949E", children: [PageNumber.CURRENT] }),
    ] })] }) },
    children: body,
  }],
});
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(OUT, b); console.log("written", OUT); });
