// Builds «المصطلحات الأساسية - الفصول 1-4.docx» — key terms per chapter with Arabic translation.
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
        shading: { type: ShadingType.CLEAR, color: "auto", fill }, rightToLeft: true }));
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

// ---------- tags ----------
const TAGS = {
  vhigh: ["احتمالية عالية جداً", "B3261E"],
  high: ["احتمالية عالية", "D9480F"],
  imp: ["مهم", "8A6D00"],
  und: ["للفهم", "1F5FA8"],
  low: ["احتمالية منخفضة", "5B6770"],
  excl: ["مستبعد من الامتحان", "333333"],
  extra: ["إضافة توضيحية", "6A3FA0"],
  hw: ["ورد في واجب", "1E7B34"],
  rev: ["ورد في المراجعة", "0B7A75"],
};
function h3(text, color) {
  const rtl = AR.test(text.replace(/\[\[T:[a-z]+\]\]/g, ""));
  return new Paragraph({
    heading: HeadingLevel.HEADING_3, bidirectional: rtl, keepNext: true,
    alignment: rtl ? undefined : AlignmentType.LEFT,
    spacing: { before: 160, after: 60 },
    children: runs(text, { rtl, size: 22, bold: true, color }),
  });
}
const enq = (t, o = {}) => en(t, { color: "1F3A5F", italics: true, ...o }); // English text quoted from the slides
const qline = (t) => en(t, { bold: true, color: C.navy, left: true, after: 40, keepNext: true }); // exam question in English

// model answer box
const answer = (title, paras) => box(C.ans, title, paras.map((p, i) => en(p, { after: i === paras.length - 1 ? 0 : 80 })));
// Arabic explanation box
const explain = (title, lines) => box(C.exp, title, lines.map((l, i) => bullet(l, { after: i === lines.length - 1 ? 0 : 30, justify: true })));
const skeleton = (title, lines, key) => box(C.skel, title, [
  ...lines.map((l) => en(l, { left: true, after: 20 })),
  ...(key ? [ar(key, { bold: true, before: 30, after: 0 })] : []),
]);
const warnBox = (lines) => box(C.warn, "ملاحظات مهمة", lines.map((l, i) => bullet(l, { after: i === lines.length - 1 ? 0 : 30, justify: true })));
const selfTest = (lines) => box(C.grey, "اختبار ذاتي", lines.map((l, i) => auto("☐ " + l, { after: i === lines.length - 1 ? 0 : 30 })), { fill: "FFFFFF" });

// =====================================================================

// ---------- keywords per chapter ----------
const K = [
  { color: C.ch1, title: "الفصل الأول — Foundations of Strategic Planning and Strategic Management", items: [
    ["Internal and external pressures", "الضغوط الداخلية والخارجية"],
    ["Globalization", "العولمة"],
    ["Digital transformation", "التحول الرقمي"],
    ["Roadmap", "خارطة الطريق"],
    ["Survive / stay competitive", "البقاء / المحافظة على القدرة التنافسية"],
    ["Strategy", "الاستراتيجية"],
    ["Long-term direction", "الاتجاه طويل المدى"],
    ["Current situation → future situation", "الوضع الحالي ← الوضع المستقبلي"],
    ["Competitive advantage", "الميزة التنافسية"],
    ["Strategic management", "الإدارة الاستراتيجية"],
    ["Continuous process", "عملية مستمرة"],
    ["Strategy formulation", "صياغة الاستراتيجية"],
    ["Strategy implementation", "تنفيذ الاستراتيجية"],
    ["Evaluation and control", "التقييم والرقابة"],
    ["Clear long-term objectives", "أهداف واضحة طويلة المدى"],
    ["Opportunities and threats", "الفرص والتهديدات"],
    ["Strengths and weaknesses", "نقاط القوة والضعف"],
    ["Respond to environmental changes", "الاستجابة لتغيرات البيئة"],
    ["Basic financial planning", "التخطيط المالي الأساسي"],
    ["Forecast-based planning", "التخطيط القائم على التنبؤ"],
    ["Externally oriented strategic planning", "التخطيط الاستراتيجي الموجّه نحو البيئة الخارجية"],
    ["Decision support", "دعم القرار"],
    ["Business Intelligence (BI)", "ذكاء الأعمال"],
    ["Big Data Analytics", "تحليل البيانات الضخمة"],
    ["Artificial Intelligence (AI)", "الذكاء الاصطناعي"],
    ["Decision support systems", "أنظمة دعم القرار"],
    ["Digital platforms", "المنصات الرقمية"],
    ["Management remains responsible for the final choice", "الإدارة تبقى مسؤولة عن الاختيار النهائي"],
    ["Strategic goal", "الهدف الاستراتيجي"],
    ["Measure current situation", "قياس الوضع الحالي"],
    ["Collect data and analyze", "جمع البيانات وتحليلها"],
    ["Reports", "التقارير"],
    ["Top management chooses the best strategy", "الإدارة العليا تختار أفضل استراتيجية"],
    ["Choose and apply", "الاختيار والتطبيق"],
  ] },
  { color: C.ch2, title: "الفصل الثاني — Corporate Governance", items: [
    ["Corporate governance", "الحوكمة"],
    ["How decisions are made and monitored", "كيف تُتخذ القرارات وكيف تُراقب"],
    ["Direction and performance", "اتجاه الشركة وأداؤها"],
    ["Capital · Expertise · Employees", "رأس المال · الخبرة · الموظفون"],
    ["Shareholders", "المساهمون"],
    ["Board of directors", "مجلس الإدارة"],
    ["Top management / CEO", "الإدارة العليا / الرئيس التنفيذي"],
    ["Approve all decisions", "اعتماد جميع القرارات"],
    ["Long-run performance", "الأداء طويل المدى"],
    ["Elect", "ينتخب"],
    ["Answerable", "مسؤول أمام / يُحاسَب من"],
    ["Appoint and monitor", "يعيّن ويراقب"],
    ["Reports", "يرفع التقارير"],
    ["Conducts business", "يمارس العمل اليومي"],
    ["Corporate leadership", "قيادة الشركة"],
    ["Approving and controlling the strategic plan", "اعتماد الخطة الاستراتيجية والرقابة على تنفيذها"],
    ["Predicting risks", "توقّع المخاطر"],
    ["Sustainability", "الاستدامة"],
    ["Monitor", "المتابعة"],
    ["Evaluate", "التقييم"],
    ["Start and define", "البدء والتحديد"],
    ["Inside directors (management directors)", "الأعضاء الداخليون"],
    ["Outside directors (non-management directors)", "الأعضاء الخارجيون"],
    ["Interlocking directorates (direct / indirect)", "تداخل عضوية المجالس (مباشر / غير مباشر)"],
    ["Inside information", "معلومات داخلية"],
    ["Objective expertise", "خبرة موضوعية"],
    ["Executive leadership", "القيادة التنفيذية"],
    ["Strategic vision", "الرؤية الاستراتيجية"],
    ["Manage the strategic planning process", "إدارة عملية التخطيط الاستراتيجي"],
    ["Strategic planning staff", "فريق التخطيط الاستراتيجي"],
    ["Top-down planning", "التخطيط من الأعلى إلى الأسفل"],
    ["Bottom-up planning", "التخطيط من الأسفل إلى الأعلى"],
    ["Turbulent environments", "بيئات مضطربة"],
    ["Stable environments", "بيئات مستقرة"],
  ] },
  { color: C.ch3, title: "الفصل الثالث — Social Responsibility and Ethics in Strategic Management", items: [
    ["Social responsibility", "المسؤولية الاجتماعية"],
    ["Responsibilities beyond making profits", "مسؤوليات تتجاوز تحقيق الأرباح"],
    ["Impact on society and stakeholders", "الأثر في المجتمع وأصحاب المصلحة"],
    ["Profit maximization (Friedman)", "تعظيم الربح"],
    ["Economic responsibility", "المسؤولية الاقتصادية"],
    ["Legal responsibility", "المسؤولية القانونية"],
    ["Ethical responsibility", "المسؤولية الأخلاقية"],
    ["Discretionary responsibility", "المسؤولية التطوعية"],
    ["Sustainability: issues, concerns, trade-offs", "الاستدامة: قضايا، اهتمامات، مفاضلات"],
    ["Stakeholder analysis", "تحليل أصحاب المصلحة"],
    ["Primary stakeholders", "أصحاب المصلحة المباشرون"],
    ["Secondary stakeholders", "أصحاب المصلحة غير المباشرين"],
    ["Estimate the impact", "تقدير الأثر"],
    ["Invite stakeholder input", "دعوة أصحاب المصلحة إلى المشاركة"],
    ["Dissatisfied", "غير راضين"],
    ["Ethics", "الأخلاقيات"],
    ["Accepted standards of behavior", "معايير السلوك المقبولة"],
    ["Morality", "الأخلاق الشخصية"],
    ["No worldwide standard", "غياب معيار عالمي"],
    ["Differences in values", "اختلاف القيم"],
    ["Short-term financial pressures", "الضغوط المالية قصيرة المدى"],
    ["Moral relativism", "النسبية الأخلاقية"],
    ["Role relativism", "نسبية الدور"],
    ["Social group relativism", "نسبية الجماعة"],
    ["Cultural relativism", "النسبية الثقافية"],
    ["Naïve relativism", "النسبية الساذجة"],
    ["Levels of moral development (Kohlberg)", "مستويات النمو الأخلاقي"],
    ["Preconventional level", "المستوى ما قبل التقليدي"],
    ["Conventional level", "المستوى التقليدي"],
    ["Principled level", "المستوى المبدئي"],
    ["Code of ethics", "ميثاق الأخلاقيات"],
    ["Benefits approach (utility)", "مدخل المنفعة"],
    ["Individual rights approach", "مدخل الحقوق الفردية"],
    ["Justice approach", "مدخل العدالة"],
  ] },
  { color: C.ch4, title: "الفصل الرابع — Scanning the Environment", items: [
    ["Environmental scanning", "فحص البيئة"],
    ["Monitoring, evaluation, and dissemination of information", "مراقبة المعلومات وتقييمها ونشرها"],
    ["Key people", "الأشخاص الرئيسيون"],
    ["Avoid strategic surprise", "تجنّب المفاجأة الاستراتيجية"],
    ["Long-term health", "صحة الشركة على المدى الطويل"],
    ["Societal environment", "البيئة المجتمعية"],
    ["STEEP analysis", "تحليل STEEP"],
    ["Sociocultural", "اجتماعية ثقافية"],
    ["Technological", "تكنولوجية"],
    ["Economic", "اقتصادية"],
    ["Ecological", "بيئية"],
    ["Political-legal", "سياسية قانونية"],
    ["Natural environment", "البيئة الطبيعية"],
    ["Climate change", "تغيّر المناخ"],
    ["Regulatory risk", "المخاطر التنظيمية"],
    ["Supply chain risk", "مخاطر سلسلة التوريد"],
    ["Product and technology risk", "مخاطر المنتج والتقنية"],
    ["Litigation risk", "مخاطر الدعاوى القضائية"],
    ["Reputational risk", "مخاطر السمعة"],
    ["Physical risk", "المخاطر المادية"],
    ["Task environment", "بيئة المهمة"],
    ["Industry analysis", "تحليل الصناعة"],
    ["Issues priority matrix", "مصفوفة أولوية القضايا"],
    ["Porter's framework", "إطار Porter"],
    ["Rivalry among existing firms", "المنافسة بين الشركات القائمة"],
    ["Threat of new entrants", "تهديد الداخلين الجدد"],
    ["Entry barriers", "حواجز الدخول"],
    ["Threat of substitutes", "تهديد البدائل"],
    ["Buyer power", "قوة المشترين"],
    ["Supplier power", "قوة الموردين"],
    ["Other stakeholders (sixth force)", "أصحاب المصلحة الآخرون (القوة السادسة)"],
    ["Strategic types", "الأنواع الاستراتيجية"],
    ["Defenders", "المدافعون"],
    ["Prospectors", "المستكشفون"],
    ["Analyzers", "المحللون"],
    ["Reactors", "المستجيبون"],
    ["Forecasting", "التنبؤ"],
    ["Brainstorming", "العصف الذهني"],
    ["Expert opinion", "رأي الخبراء"],
    ["Scenario writing", "كتابة السيناريوهات"],
  ] },
];

const body = [];
const add = (...x) => body.push(...x);
add(
  new Paragraph({ bidirectional: true, alignment: AlignmentType.CENTER, spacing: { before: 0, after: 60 }, children: runs("المصطلحات الأساسية — الفصول من الأول إلى الرابع", { rtl: true, size: 34, bold: true, color: C.navy }) }),
  en("Strategic Management and Decision Making (7043016) — Key Terms", { center: true, size: 22, bold: true, color: C.ch2, after: 160 }),
);
K.forEach((k, i) => {
  if (i > 0) add(gap(200));
  add(h1(k.title, k.color));
  add(table([
    ["#", "Keyword", "الترجمة"],
    ...k.items.map(([e, a], j) => [{ c: String(j + 1), center: true, color: C.grey }, { c: e, bold: true }, a]),
  ], [600, 4900, W - 5500], { header: k.color, zebra: true, ltr: true, size: 19 }));
});

const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: BODY } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 30, bold: true }, paragraph: { spacing: { before: 0, after: 140 }, keepNext: true, outlineLevel: 0 } },
    ],
  },
  sections: [{
    properties: { page: { size: { width: PAGE_W, height: 16838 }, margin: { top: MARGIN, bottom: MARGIN, left: MARGIN, right: MARGIN } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [
      new TextRun({ font: FONT, size: 16, color: "8A949E", text: "Strategic Management — المصطلحات الأساسية · " }),
      new TextRun({ font: FONT, size: 16, color: "8A949E", children: [PageNumber.CURRENT] }),
    ] })] }) },
    children: body,
  }],
});
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(OUT, b); console.log("written", OUT); });
