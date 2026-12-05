// Builds «الدليل الشامل للمقرر - الفصول 1-4.docx» — comprehensive self-study guide (Ch 1–4).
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
const body = [];
const add = (...x) => body.push(...x);

// ======================= COVER =======================
add(
  new Paragraph({ bidirectional: true, alignment: AlignmentType.CENTER, spacing: { before: 600, after: 80 }, children: runs("الدليل الشامل لمقرر الإدارة الاستراتيجية", { rtl: true, size: 48, bold: true, color: C.navy }) }),
  en("Strategic Management and Decision Making (7043016)", { center: true, size: 28, bold: true, color: C.ch2, after: 60 }),
  ar("الفصول من الأول إلى الرابع · شرح متدرج · إجابات نموذجية · تصنيف الموضوعات حسب الأهمية", { center: true, size: 21, color: C.grey, after: 300 }),
  table([
    ["الفصل", "العنوان"],
    [{ c: "الفصل الأول", bold: true, color: C.ch1 }, "Foundations of Strategic Planning and Strategic Management"],
    [{ c: "الفصل الثاني", bold: true, color: C.ch2 }, "Corporate Governance"],
    [{ c: "الفصل الثالث", bold: true, color: C.ch3 }, "Social Responsibility and Ethics in Strategic Management"],
    [{ c: "الفصل الرابع", bold: true, color: C.ch4 }, "Scanning the Environment"],
  ], [2400, W - 2400], { header: C.navy }),
  gap(200),
  h2("دليل الرموز", C.navy),
  table([
    ["الرمز", "دلالته"],
    ["[[T:vhigh]]", "سؤال أو موضوع يُرجَّح وروده في الامتحان بدرجة كبيرة؛ يُحفظ جوابه كاملاً."],
    ["[[T:high]]", "موضوع رئيسي يُرجَّح أن يُسأل عنه أو أن يدخل في إجابة سؤال شامل."],
    ["[[T:imp]]", "موضوع مهم لفهم الفصل وبناء الإجابات."],
    ["[[T:und]]", "موضوع داعم للفهم؛ تكفي معرفة فكرته العامة."],
    ["[[T:low]]", "موضوع تقلّ احتمالية السؤال عنه مباشرة."],
    ["[[T:excl]]", "موضوع استُبعد من الامتحان؛ يُقرأ للفهم فقط."],
    ["[[T:hw]] [[T:rev]]", "السؤال ورد في أحد الواجبات أو في أسئلة المراجعة."],
    ["[[T:extra]]", "مثال أو توضيح من خارج صفحات الفصل، أُضيف لتسهيل الفهم."],
    ["{{مصطلح}}", "مصطلح يُحفظ بصيغته الإنجليزية كما ورد."],
  ], [2600, W - 2600], { header: C.navy, zebra: true }),
);

// ======================= PART 0: EXAM + PLAN =======================
add(pageBreak(), h1("هيكل الامتحان وخطة الدراسة", C.navy));
add(h2("هيكل الامتحان المتوقع", C.navy));
add(table([
  ["الجزء", "المحتوى المتوقع", "طريقة الاستعداد"],
  [{ c: "سؤال اختيار من متعدد", bold: true }, "Multiple choice من الفصول الأربعة.", "مراجعة التعريفات والقوائم، وحل أسئلة الاختيار في القسم السادس."],
  [{ c: "الفصلان الأول والثاني", bold: true, color: C.ch1 }, "أسئلة شرح شاملة للفصل؛ جميع محتوى الفصلين مهم.", "حفظ الإجابة الشاملة لكل فصل، والمخططين، وأسئلة Revision 1."],
  [{ c: "الفصلان الثالث والرابع", bold: true, color: C.ch3 }, "سؤالان (10 درجات) من أسئلة Revision 2، باستثناء السؤال الثاني (Friedman).", "حفظ إجابات أسئلة Revision 2 الأحد عشر، مع التركيز على السؤال الثامن."],
], [2300, 3700, W - 6000], { header: C.navy, zebra: true }));
add(gap(80));
add(box(C.warn, "قاعدة الدراسة", [
  ar("في **الفصلين الأول والثاني** يُدرس كل شيء؛ فالسؤال قد يطلب شرح الفصل كاملاً. أما في **الفصلين الثالث والرابع** فالتركيز على أسئلة **Revision 2** وصفحات الفصل الرابع 3 و5 و7 و12.", { justify: true, after: 0 }),
]));
add(h2("ترتيب الدراسة المقترح", C.navy));
add(table([
  ["المرحلة", "المحتوى", "الهدف"],
  [{ c: "1", center: true }, "الفصل الأول + إجابته الشاملة + R1–R5", "كتابة شرح الفصل الأول ورسم المخطط من الذاكرة"],
  [{ c: "2", center: true }, "الفصل الثاني + إجابته الشاملة + R6–R11", "كتابة شرح الحوكمة ورسم الهيكل المؤسسي بأسهمه الأربعة"],
  [{ c: "3", center: true }, "الفصل الثالث + أسئلة Revision 2 رقم 1، 3، 4، 5، 6، 11", "كتابة كل إجابة في خمس دقائق تقريباً"],
  [{ c: "4", center: true }, "الفصل الرابع + أسئلة Revision 2 رقم 7، 8، 9، 10، 12", "إتقان السؤال الثامن (STEEP و Porter)"],
  [{ c: "5", center: true }, "أسئلة الاختيار من متعدد + الاختبارات الذاتية", "اكتشاف نقاط الضعف"],
  [{ c: "6", center: true }, "ملخص المراجعة النهائي", "مراجعة سريعة قبل الامتحان"],
], [1000, 4900, W - 5900], { header: C.navy, zebra: true }));
add(gap(80));
add(box(C.skel, "طريقة استخدام كل قسم", [
  bullet("**المستوى الأول — الصورة الكبيرة:** فكرة الفصل في فقرة واحدة.", { after: 30 }),
  bullet("**المستوى الثاني — المفاهيم خطوة بخطوة:** كل مفهوم بالعربية، ثم نصه الإنجليزي كما ورد في الفصل.", { after: 30 }),
  bullet("**المستوى الثالث — الأسئلة والإجابات النموذجية:** الإجابات بإنجليزية بسيطة، وهي ما يُكتب في الامتحان.", { after: 30 }),
  bullet("**الاختبار الذاتي:** تُغطّى الإجابة، ويُكتب الجواب من الذاكرة، ثم يُقارن بالإجابة النموذجية.", { after: 0 }),
]));

// ======================= CHAPTER 1 =======================
add(pageBreak(), h1("الفصل الأول — Foundations of Strategic Planning and Strategic Management", C.ch1));
add(ar("[[T:vhigh]] جميع محتوى هذا الفصل مهم، ويُتوقع سؤال يطلب شرحه شرحاً شاملاً.", { color: C.ch1, bold: true }));
add(h2("المستوى الأول: الصورة الكبيرة", C.ch1));
add(box(C.ch1, "الفصل في فقرة", [
  ar("تواجه المنظمات ضغوطاً داخلية وخارجية، مثل {{globalization}} و{{digital transformation}} والمنافسة ودخول الأسواق العالمية؛ ولكي تبقى وتنافس تحتاج إلى خارطة طريق، وهي **الاستراتيجية**. ويشرح الفصل ما الاستراتيجية، وما الإدارة الاستراتيجية التي تصنعها وتنفذها وتقيّمها، ولماذا تحتاجها المنظمات، وكيف تطورت تاريخياً، ثم كيف تساعد أدوات **دعم القرار** والتقنيات الرقمية الإدارة على اختيار الاستراتيجية الأفضل، وينتهي بمخطط يلخّص خطوات الوصول إلى القرار.", { justify: true, after: 0 }),
], { fill: LIGHT.ch1 }));

add(h2("المستوى الثاني: المفاهيم خطوة بخطوة", C.ch1));
add(h3("1. الفكرة المركزية (Central Idea) [[T:high]]", C.ch1));
add(ar("تحاول المنظمات اليوم **البقاء** والمحافظة على **قدرتها التنافسية** والاستجابة للضغوط الداخلية والخارجية، وقد أدركت أهمية وجود خطة عمل أو خارطة طريق لتحقيق أهدافها. ولمعرفة الاستراتيجية الأنسب تتبع المنظمات التسلسل الآتي:", { justify: true }));
add(enq("scan their internal and external environment → define their mission → formulate strategy → use digital data and decision support tools to compare strategies → choose their strategic decision → implement and evaluate", { left: true }));

add(h3("2. الاستراتيجية — Strategy (1.1) [[T:vhigh]] [[T:hw]]", C.ch1));
add(ar("الاستراتيجية هي **الاتجاه طويل المدى** للمنظمة، أو خارطة الطريق التي تنقلها من وضعها الحالي إلى الوضع الذي تريده في المستقبل، من خلال تحقيق أهدافها وامتلاك ميزة تنافسية. وتجيب عن ثلاثة أسئلة:", { justify: true }));
add(table([
  ["السؤال", "معناه"],
  ["Where are we now?", "الوضع الحالي للمنظمة — The organization's current position"],
  ["Where do we want to go?", "الوضع المستقبلي المنشود — The desired future position"],
  ["How will we get there?", "الأفعال والخيارات اللازمة للوصول — The actions and choices needed"],
], [3200, W - 3200], { header: C.ch1 }));
add(gap(40));
add(enq("Strategy: the long-term direction or a roadmap to move from the current situation to the future desired situation through achieving its goals and having more competitive advantages."));

add(h3("3. الإدارة الاستراتيجية — Strategic Management (1.2) [[T:vhigh]] [[T:hw]]", C.ch1));
add(ar("هي **عملية مستمرة** تتضمن أربعة أنشطة: التحليل، والصياغة، والتنفيذ، والتقييم، بهدف تحقيق أهداف المنظمة. وتمر بثلاث مراحل:", { justify: true }));
add(table([
  ["المرحلة", "معناها"],
  [{ c: "Strategy formulation", bold: true }, "صياغة الاستراتيجية: دراسة البيئة واختيار الاستراتيجية."],
  [{ c: "Strategy implementation", bold: true }, "تنفيذ الاستراتيجية: وضعها موضع التطبيق."],
  [{ c: "Evaluation and control", bold: true }, "التقييم والرقابة: قياس النتائج وتصحيح الانحرافات."],
], [3200, W - 3200], { header: C.ch1 }));
add(gap(40));
add(enq("Strategic management: the continuous process of analyzing, formulating, implementing, and evaluating strategies to achieve organizational goals."));
add(ar("**الفرق بين المفهومين:** الاستراتيجية هي **الخطة** نفسها، والإدارة الاستراتيجية هي **العملية** التي تصنع الخطة وتنفذها وتراقبها.", { justify: true, color: C.warn }));

add(h3("4. أهمية الإدارة الاستراتيجية (1.3) [[T:high]] [[T:rev]]", C.ch1));
add(ar("تساعد الإدارة الاستراتيجية المنظمات على أربعة أمور:", {}));
add(table([
  ["الفائدة", "معناها"],
  ["Establish clear long-term objectives", "وضع أهداف واضحة طويلة المدى"],
  ["Identify opportunities and threats", "تحديد الفرص والتهديدات في البيئة الخارجية"],
  ["Understand their strengths and weaknesses", "فهم نقاط القوة والضعف الداخلية"],
  ["Respond to environmental changes", "الاستجابة لتغيرات البيئة"],
], [4200, W - 4200], { header: C.ch1, zebra: true }));
add(gap(40));
add(ar("[[T:extra]] الفائدتان الثانية والثالثة معاً هما عناصر تحليل **SWOT**: Strengths و Weaknesses داخلياً، و Opportunities و Threats خارجياً.", { justify: true, size: 19 }));

add(h3("5. التطور التاريخي للإدارة الاستراتيجية (1.5) [[T:imp]]", C.ch1));
add(table([
  ["المرحلة", "ما تركّز عليه المنظمات"],
  [{ c: "Phase 1: Basic financial planning", bold: true }, "الموازنات السنوية والإنفاق والرقابة المالية."],
  [{ c: "Phase 2: Forecast-based planning", bold: true }, "التنبؤ بالمبيعات والطلب والإيرادات والتكاليف المستقبلية."],
  [{ c: "Phase 3: Externally oriented strategic planning", bold: true }, "دراسة المنافسين والأسواق والعملاء والتغيرات الخارجية عند وضع الخطط."],
  [{ c: "Phase 4: Strategic management", bold: true }, "دمج تحليل البيئة والاختيار الاستراتيجي والتنفيذ وتقييم الأداء والتكيّف المستمر."],
], [3900, W - 3900], { header: C.ch1, zebra: true }));
add(gap(40));
add(ar("**ملاحظة للفهم:** كل مرحلة توسّع نظرة المنظمة: من المال فقط، إلى التنبؤ، إلى البيئة الخارجية، ثم إلى عملية متكاملة ومستمرة.", { justify: true, size: 19 }));

add(h3("6. دعم القرار — Decision Support (1.6) [[T:high]] [[T:hw]]", C.ch1));
add(ar("دعم القرار هو استخدام **المعلومات والأساليب التحليلية والنماذج والتقنية** لمساعدة المديرين على تقييم البدائل واتخاذ قرارات مبنية على معرفة. والقاعدة الأساسية: **النظام يُعلِم القرار، والإدارة تبقى مسؤولة عن الاختيار النهائي**.", { justify: true }));
add(enq("Decision support is using information, analytical methods, models, and technology to help managers evaluate alternatives and make informed decisions. The system informs the decision; management remains responsible for the final choice."));

add(h3("7. الإدارة الاستراتيجية والتقنيات الرقمية (1.7) [[T:high]] [[T:rev]]", C.ch1));
add(table([
  ["التقنية", "وظيفتها كما وردت في الفصل"],
  [{ c: "Business Intelligence (BI)", bold: true }, "transforms data into meaningful reports and dashboards — تحويل البيانات إلى تقارير ولوحات متابعة"],
  [{ c: "Big Data Analytics", bold: true }, "identifies patterns and relationships in large datasets — اكتشاف الأنماط والعلاقات في البيانات الضخمة"],
  [{ c: "Artificial Intelligence (AI)", bold: true }, "supports prediction, classification, and the analysis of complex problems — التنبؤ والتصنيف وتحليل المشكلات المعقدة"],
  [{ c: "Decision-Support Systems", bold: true }, "help managers compare alternatives and evaluate scenarios — مقارنة البدائل وتقييم السيناريوهات"],
  [{ c: "Digital platforms", bold: true }, "create new ways to reach customers, deliver value, and compete — قنوات جديدة للوصول إلى العملاء والمنافسة"],
], [3000, W - 3000], { header: C.ch1, zebra: true }));

add(pageBreak());
add(h3("8. ⭐ مخطط خطوات اتخاذ القرار الاستراتيجي [[T:vhigh]] [[T:hw]]", C.ch1));
add(ar("المخطط الأخير في الفصل يلخّص كل ما سبق في سبع خطوات متتابعة، ويُطلب عادةً رسمه وشرح كل خطوة فيه بالترتيب.", { justify: true }));
add(flowCh1(), gap(80));
add(table([
  ["#", "الخطوة", "شرحها"],
  [{ c: "1", center: true }, { c: "Strategic Goal", bold: true }, "تحديد الهدف طويل المدى، مثل الحصول على 30% من الحصة السوقية."],
  [{ c: "2", center: true }, { c: "Measure Current Situation", bold: true }, "قياس الوضع الحالي ومعرفة المسافة عن الهدف."],
  [{ c: "3", center: true }, { c: "Collect Data and Analyze", bold: true }, "جمع بيانات المبيعات والتكاليف والمنافسين والعملاء وتحليلها."],
  [{ c: "4", center: true }, { c: "Reports", bold: true }, "عرض نتائج التحليل في تقارير واضحة للمديرين."],
  [{ c: "5", center: true }, { c: "Decision Support", bold: true }, "أنظمة دعم القرار تبني سيناريوهات وبدائل من التقارير."],
  [{ c: "6", center: true }, { c: "Top Management Chooses", bold: true }, "الإدارة العليا تقارن البدائل وتختار الأفضل وفق رؤيتها."],
  [{ c: "7", center: true }, { c: "Choose and Apply", bold: true }, "تنفيذ البديل المختار ومتابعته وفحص نتائجه."],
], [600, 3000, W - 3600], { header: C.ch1, zebra: true }));

add(h2("المستوى الثالث: الأسئلة والإجابات النموذجية", C.ch1));
add(h3("السؤال الشامل: Explain Chapter 1 [[T:vhigh]]", C.ch1));
add(qline("Explain the foundations of strategic planning and strategic management."));
add(answer("إجابة نموذجية — Chapter 1 (ست فقرات)", [
  "Today, most organizations try to {{survive}}, stay {{competitive}}, and respond to internal and external pressures such as {{globalization}}, {{digital transformation}}, competition and entering global markets. For this reason, they understand that they need a work plan or a {{roadmap}} to achieve their goals. This roadmap is called strategy. To find the best strategy, organizations scan their internal and external environment, define their mission, formulate the strategy, use digital data and decision support tools to compare strategies, choose their strategic decision, and then implement and evaluate it.",
  "{{Strategy}} is the {{long-term direction}} or roadmap of an organization. It moves the organization from its {{current situation}} to the {{future situation}} that it wants, by achieving its goals and getting a {{competitive advantage}}. In simple words, strategy answers three questions: Where are we now? Where do we want to go? How will we get there?",
  "{{Strategic management}} is the {{continuous process}} of analyzing, formulating, implementing and evaluating strategies to achieve the goals of the organization. It has three stages: {{strategy formulation}}, {{strategy implementation}}, and {{evaluation and control}}. Organizations need strategic management because it helps them to establish {{clear long-term objectives}}, to identify {{opportunities and threats}}, to understand their {{strengths and weaknesses}}, and to {{respond to environmental changes}}.",
  "Strategic management developed in four phases. In the first phase, {{basic financial planning}}, organizations focused on annual budgets and financial control. In the second phase, {{forecast-based planning}}, they used forecasts of sales, demand, revenue and costs. In the third phase, {{externally oriented strategic planning}}, they studied competitors, markets and customers. In the fourth phase, {{strategic management}}, they joined environmental analysis, strategic choice, implementation, evaluation and continuous adaptation.",
  "Modern strategic management uses {{decision support}}, which means using information, analytical methods, models and technology to help managers evaluate alternatives. It also uses digital technologies: {{Business Intelligence}} turns data into reports and dashboards, {{Big Data Analytics}} finds patterns in large data, {{Artificial Intelligence}} supports prediction and classification, {{decision support systems}} compare alternatives and scenarios, and {{digital platforms}} create new ways to reach customers. The system informs the decision, but {{management remains responsible for the final choice}}.",
  "The last figure of the chapter shows the whole process. The organization sets a {{strategic goal}}, {{measures its current situation}}, {{collects and analyzes data}}, and writes the results in {{reports}}. Then {{decision support}} tools build scenarios, {{top management chooses the best strategy}}, and finally the organization {{chooses and applies}} it and checks the results. In conclusion, strategic management helps the organization to reach its goals in a planned and continuous way.",
]));
add(gap(60));
add(skeleton("هيكل الإجابة للحفظ", [
  "1. Central idea: pressures → need a roadmap.",
  "2. Strategy: roadmap + current → future + 3 questions.",
  "3. Strategic management: continuous process + 3 stages + 4 benefits.",
  "4. Historical evolution: 4 phases.",
  "5. Decision support + 5 digital technologies + management decides.",
  "6. The figure: 7 steps + conclusion.",
], "تسلسل الفقرات: الفكرة المركزية ← الاستراتيجية ← الإدارة الاستراتيجية ← التطور ← دعم القرار ← المخطط."));

add(h3("Assignment 4 — Figure 1: شرح المخطط [[T:vhigh]] [[T:hw]]", C.ch1));
add(qline("Explain the following figure (Strategic Goal → … → Choose and Apply)."));
add(answer("إجابة نموذجية", [
  "The organization sets the {{long-term goal}} that it wants to reach, for example getting 30% of the market share in its field. Then it {{measures its current situation}} and how far it is from the goal. After that, it {{collects data}} such as sales, costs, competitors and customers, and it {{analyzes}} this data. The results of this analysis are written in {{reports}} that are clear and easy for managers to read. Managers use {{decision support systems}}, which use these reports to build {{scenarios}} and give different options. {{Top management}} compares these options and chooses the best one, based on its vision and direction. Finally, the chosen option is {{put into action}}, followed up, and the results are checked.",
]));

add(h3("R1. Define the concept of Strategy and explain its main purpose [[T:high]] [[T:rev]]", C.ch1));
add(answer("إجابة نموذجية", ["{{Strategy}} is the {{long-term direction or roadmap}} of an organization. It shows how the organization moves from its current situation to the future situation that it wants. Its {{main purpose}} is to help the organization achieve its goals and get a {{competitive advantage}}. Strategy answers three questions: Where are we now? Where do we want to go? How will we get there?"]));
add(h3("R2. Define Strategic Management and identify its three main stages [[T:high]] [[T:rev]]", C.ch1));
add(answer("إجابة نموذجية", ["{{Strategic management}} is the {{continuous process}} of analyzing, formulating, implementing, and evaluating strategies to achieve the goals of the organization. It has three main stages. The first stage is {{strategy formulation}}, where the organization studies its environment and chooses its strategy. The second stage is {{strategy implementation}}, where the strategy is put into action. The third stage is {{evaluation and control}}, where the organization checks the results and corrects the problems."]));
add(h3("R3. Why do organizations need Strategic Management? [[T:high]] [[T:rev]]", C.ch1));
add(answer("إجابة نموذجية", ["Organizations need strategic management because they want to {{survive}}, stay {{competitive}}, and respond to internal and external pressures such as globalization, digital transformation and competition. Strategic management gives them four key benefits. It helps them to establish {{clear long-term objectives}}, to identify {{opportunities and threats}}, to understand their {{strengths and weaknesses}}, and to {{respond to environmental changes}}."]));
add(h3("R4. How does Strategic Management connect to digital technologies? [[T:high]] [[T:rev]]", C.ch1));
add(answer("إجابة نموذجية", ["Modern strategic management uses digital technologies to make better decisions. {{Business Intelligence (BI)}} changes data into clear reports and dashboards. {{Big Data Analytics}} finds patterns and relationships in large amounts of data. {{Artificial Intelligence (AI)}} supports prediction, classification and the analysis of complex problems. {{Decision Support Systems}} help managers to compare alternatives and evaluate scenarios. {{Digital platforms}} create new ways to reach customers, deliver value and compete. These tools inform the decision, but management is still responsible for the final choice."]));
add(h3("R5. Explain how an organization develops and arrives at a strategic plan [[T:vhigh]] [[T:rev]]", C.ch1));
add(answer("إجابة نموذجية", ["The organization follows clear steps. First, it sets a {{strategic goal}}. Second, it {{measures its current situation}}. Third, it {{scans its internal and external environment}} and defines its {{mission}}. Then it {{collects data and analyzes}} it, and the results are written in {{reports}}. After that, managers use {{decision support}} tools to compare the possible strategies. {{Top management chooses}} the best strategy. Finally, the organization {{implements}} the strategy and {{evaluates}} the results."]));
add(h3("A1-Q2. Explain: “Most organizations that adopt a new strategic plan encounter pitfalls due to various internal and external factors.” [[T:imp]] [[T:hw]]", C.ch1));
add(answer("إجابة نموذجية", ["This statement means that a new strategic plan does not always work as the organization expects. {{Pitfalls}} are problems or mistakes that can slow the plan or make it fail. Some of these problems come from inside the organization, and they are called {{internal factors}}. For example, the organization may not have enough money or skilled employees, the employees may not accept the change, or the communication between managers and employees may be weak. Other problems come from outside the organization, and they are called {{external factors}}. For example, strong competitors, changes in what customers need, new technology and {{digital transformation}}, {{globalization}}, and changes in the economy or the law. The organization cannot control the external factors, but it can prepare for them. For this reason, the organization should {{scan its internal and external environment}} before it chooses a strategy, to know its {{strengths, weaknesses, opportunities, and threats}}. It should also {{evaluate and control}} the plan during implementation, so it can find problems early and fix them."]));
add(ar("[[T:extra]] أمثلة العوامل الداخلية والخارجية في هذه الإجابة من خارج صفحات الفصل.", { size: 19 }));
add(gap(60));
add(selfTest([
  "الأسئلة الثلاثة التي تجيب عنها الاستراتيجية.",
  "تعريف Strategic Management ومراحله الثلاث بالترتيب.",
  "الفوائد الأربع للإدارة الاستراتيجية.",
  "المراحل الأربع للتطور التاريخي.",
  "تعريف Decision support، ومن المسؤول عن القرار النهائي.",
  "التقنيات الرقمية الخمس ووظيفة كل منها.",
  "رسم المخطط السبعي من الذاكرة وشرح كل خطوة بجملة.",
]));

// ======================= CHAPTER 2 =======================
add(pageBreak(), h1("الفصل الثاني — Corporate Governance", C.ch2));
add(ar("[[T:vhigh]] جميع محتوى هذا الفصل مهم، ويُتوقع سؤال يطلب شرحه شرحاً شاملاً.", { color: C.ch2, bold: true }));
add(h2("المستوى الأول: الصورة الكبيرة", C.ch2));
add(box(C.ch2, "الفصل في فقرة", [
  ar("إذا كان الفصل الأول يجيب عن سؤال «كيف تُختار الاستراتيجية؟»، فإن هذا الفصل يجيب عن سؤال «**من** يقرر، و**من** يراقب؟». فالحوكمة هي العلاقة بين **المساهمين** الذين يملكون، و**مجلس الإدارة** الذي يعتمد القرارات ويراقب، و**الإدارة العليا** التي تدير الشركة وتعدّ الخطة الاستراتيجية وتنفذها. ويشرح الفصل مسؤوليات المجلس وأدواره وتكوينه وطريقة اختيار أعضائه، ثم مسؤوليات الإدارة العليا وطريقة إدارة عملية التخطيط.", { justify: true, after: 0 }),
], { fill: LIGHT.ch2 }));

add(h2("المستوى الثاني: المفاهيم خطوة بخطوة", C.ch2));
add(h3("1. الحوكمة — Corporate Governance [[T:vhigh]]", C.ch2));
add(ar("تحدد الحوكمة **كيف تُتخذ القرارات وكيف تُراقب**، بينما تحدد الإدارة الاستراتيجية **الاتجاه** الذي تسلكه المنظمة وكيف تحقق أهدافها. والشركة تفاعل اجتماعي من ثلاثة أجزاء: رأس المال (capital)، والخبرة (expertise — المديرون)، والموظفون (employees). ومصطلح الحوكمة يشير إلى العلاقة بين هذه المجموعات في تحديد اتجاه الشركة وأدائها.", { justify: true }));
add(enq("Corporate governance establishes how decisions are made and monitored, while strategic management determines which direction the organization should take and how to achieve its goals."));
add(enq("The term corporate governance refers to the relationship among these three groups in determining the direction and performance of the corporation."));

add(h3("2. أطراف الشركة الثلاثة — Corporate Parties [[T:vhigh]] [[T:hw]]", C.ch2));
add(table([
  ["الطرف", "دوره", "النص كما ورد"],
  [{ c: "Shareholders", bold: true }, "يملكون ويشاركون في الأرباح، ولا يتحملون مسؤولية التشغيل.", "participates in the profits of the enterprise without taking responsibility for the operations"],
  [{ c: "Management (e.g., CEO)", bold: true }, "تدير الشركة، ولا تتحمل مسؤولية توفير التمويل من مالها الخاص.", "runs the company without being responsible for personally providing the funds"],
  [{ c: "Board of Directors", bold: true }, "يلتزم باعتماد كل قرار يؤثر في الأداء طويل المدى، ويضم أعضاء داخليين وخارجيين.", "has an obligation to approve all decisions that might affect the long-run performance of the corporation"],
], [2300, 3500, W - 5800], { header: C.ch2, zebra: true }));

add(h3("3. ⭐ مخطط الهيكل المؤسسي — Corporate Structure [[T:vhigh]] [[T:hw]]", C.ch2));
add(ar("يوضح المخطط اتجاه السلطة بين الأطراف الثلاثة، ويُطلب رسمه مع **الأسهم الأربعة**:", { justify: true }));
add(govCh2(), gap(80));
add(table([
  ["السهم", "الاتجاه", "المعنى"],
  [{ c: "Elect", bold: true }, "من المساهمين إلى المجلس ↓", "المساهمون ينتخبون أعضاء مجلس الإدارة."],
  [{ c: "Answerable", bold: true }, "من المجلس إلى المساهمين ↑", "المجلس مسؤول أمام المساهمين ويُحاسَب منهم."],
  [{ c: "Appoint and Monitor", bold: true }, "من المجلس إلى الإدارة ↓", "المجلس يعيّن الإدارة العليا ويراقب عملها."],
  [{ c: "Reports", bold: true }, "من الإدارة إلى المجلس ↑", "الإدارة ترفع التقارير إلى المجلس."],
  [{ c: "Conducts Business", bold: true }, "من الإدارة ↓", "الإدارة تمارس العمل اليومي للشركة."],
], [2300, 2800, W - 5100], { header: C.ch2, zebra: true }));

add(h3("4. مسؤوليات مجلس الإدارة العامة (L–A–R–S) [[T:vhigh]] [[T:rev]]", C.ch2));
add(table([
  ["#", "المسؤولية", "معناها"],
  [{ c: "1", center: true }, { c: "Corporate leadership", bold: true }, "قيادة الشركة وتحديد اتجاهها العام."],
  [{ c: "2", center: true }, { c: "Approving and controlling the implementation of the strategic plan", bold: true }, "اعتماد الخطة الاستراتيجية والرقابة على تنفيذها."],
  [{ c: "3", center: true }, { c: "Predicting risks", bold: true }, "توقّع المخاطر والاستعداد لها."],
  [{ c: "4", center: true }, { c: "Sustainability", bold: true }, "ضمان استمرار الشركة ونجاحها على المدى الطويل."],
], [600, 4200, W - 4800], { header: C.ch2, zebra: true }));
add(gap(40));
add(ar("**تنبيه:** تذكر صفحة المسؤوليات عبارة «five responsibilities… in order of importance» لكنها تعدّد **أربعاً** فقط، وهي مرتبة حسب الأهمية. والإجابة تُبنى على الأربع.", { justify: true, color: C.warn, size: 19 }));

add(h3("5. أدوار المجلس في الإدارة الاستراتيجية (M–E–S) [[T:vhigh]] [[T:rev]]", C.ch2));
add(table([
  ["الدور", "معناه"],
  [{ c: "1. Monitor", bold: true }, "بعد اعتماد الخطة الاستراتيجية يبدأ المجلس بمتابعة تنفيذها."],
  [{ c: "2. Evaluate", bold: true }, "مراجعة قرارات الإدارة وأفعالها، والموافقة عليها أو رفضها، وتقديم المشورة لتحسينها."],
  [{ c: "3. Start and define", bold: true }, "الإدارة (مثل CEO) تحدد رسالة الشركة (mission) وتعدّ الخطط الاستراتيجية وتعرضها على المجلس."],
], [2400, W - 2400], { header: C.ch2, zebra: true }));
add(gap(40));
add(ar("**الفرق بين المسؤوليات والأدوار:** المسؤوليات (L–A–R–S) **عامة** لعمل المجلس كله، والأدوار (M–E–S) **خاصة** بعلاقته بالإدارة الاستراتيجية.", { justify: true, size: 19 }));

add(h3("6. تكوين المجلس — Inside and Outside Directors [[T:high]] [[T:rev]]", C.ch2));
add(table([
  ["النوع", "الاسم الآخر", "من هم؟"],
  [{ c: "Inside directors", bold: true }, "management directors", "مسؤولون أو تنفيذيون يعملون في الشركة نفسها."],
  [{ c: "Outside directors", bold: true }, "non-management directors", "قد يكونون تنفيذيين في شركات أخرى، لكنهم ليسوا موظفين في الشركة."],
], [2300, 2600, W - 4900], { header: C.ch2 }));

add(h3("7. تداخل عضوية المجالس — Interlocking Directorates [[T:high]] [[T:rev]]", C.ch2));
add(table([
  ["النوع", "متى يحدث؟"],
  [{ c: "Direct interlocking directorate", bold: true }, ["شركتان تتشاركان عضواً واحداً، أو يجلس تنفيذي من شركة في مجلس شركة ثانية.", "Two firms share a director, or an executive of one firm sits on the board of a second firm."]],
  [{ c: "Indirect interlock", bold: true }, "شركتان يرتبط أعضاء مجلسيهما من خلال شركة ثالثة."],
], [3000, W - 3000], { header: C.ch2 }));
add(gap(40));
add(ar("**فائدتاه:** الحصول على **معلومات داخلية** عن بيئة غير مؤكدة (inside information about an uncertain environment)، و**خبرة موضوعية** حول الاستراتيجيات والتكتيكات المحتملة (objective expertise about potential strategies and tactics).", { justify: true }));

add(h3("8. ترشيح أعضاء المجلس وانتخابهم [[T:imp]] [[T:hw]]", C.ch2));
add(ar("**الطريقة التقليدية:** كان CEO يقرر من يُدعى لعضوية المجلس، ثم يطلب موافقة المساهمين في الاجتماع السنوي (annual proxy statement)، وكان جميع المرشحين يُنتخبون عادةً.", { justify: true }));
add(ar("[[T:extra]] لهذا السبب يُفضَّل أن يشارك المساهمون في اختيار الأعضاء، حتى يبقى المجلس **مستقلاً** وقادراً على مراقبة CEO، كما في حالة Nuqul Group في Assignment 3.", { justify: true, size: 19 }));

add(h3("9. الإدارة العليا ومسؤولياتها — Top Management [[T:vhigh]] [[T:rev]]", C.ch2));
add(ar("يتولى وظيفة الإدارة العليا عادةً **CEO** بالتنسيق مع **COO** أو الرئيس، والنائب التنفيذي للرئيس، ونواب الرئيس للأقسام والمجالات الوظيفية. وعليها **مسؤوليتان رئيسيتان**:", { justify: true }));
add(table([
  ["المسؤولية", "معناها"],
  [{ c: "1. Executive leadership and strategic vision", bold: true }, ["**Executive leadership:** توجيه الأنشطة نحو تحقيق أهداف الشركة.", "**Strategic vision:** وصف لما تستطيع الشركة أن تصبح عليه، ويُعلن غالباً في بياني الرسالة والرؤية."]],
  [{ c: "2. Managing the strategic planning process", bold: true }, "إدارة عملية التخطيط الاستراتيجي، ويمكن أن تأتي مبادرات التخطيط من أي جزء في المنظمة."],
], [3400, W - 3400], { header: C.ch2 }));
add(gap(40));
add(ar("**صفات CEO الناجح** كما وردت: رؤية استراتيجية واضحة، وشغف قوي بالشركة، وقدرة على التواصل مع الآخرين.", { justify: true }));

add(h3("10. Top-down مقابل Bottom-up، وفريق التخطيط الاستراتيجي [[T:vhigh]] [[T:rev]]", C.ch2));
add(table([
  ["", "Top-down", "Bottom-up"],
  [{ c: "من أين تبدأ؟", bold: true }, "من الإدارة العليا ثم تنزل إلى وحدات العمل", "من وحدات العمل ثم تصعد إلى الإدارة العليا"],
  [{ c: "متى تناسب؟", bold: true }, "الشركات في بيئات مضطربة {{turbulent environments}}", "الشركات متعددة الأقسام في بيئات مستقرة نسبياً {{stable environments}}"],
], [2000, (W - 2000) / 2, (W - 2000) / 2], { header: C.ch2 }));
add(gap(40));
add(ar("[[T:extra]] اتجاه البداية في كل نوع شرح توضيحي؛ الفصل يذكر متى يناسب كل نوع فقط.", { size: 19 }));
add(ar("**Strategic planning staff:** فريق في المنظمات الكبيرة يدعم الإدارة العليا ووحدات العمل، ومهمتاه: (1) تحديد القضايا الاستراتيجية على مستوى الشركة وتحليلها واقتراح البدائل على الإدارة العليا، (2) العمل ميسّراً مع وحدات العمل لإرشادها خلال عملية التخطيط.", { justify: true }));

add(h2("المستوى الثالث: الأسئلة والإجابات النموذجية", C.ch2));
add(h3("السؤال الشامل: Explain Chapter 2 (Corporate Governance) [[T:vhigh]]", C.ch2));
add(qline("Explain corporate governance and the roles of its main parties."));
add(answer("إجابة نموذجية — Chapter 2 (ست فقرات)", [
  "{{Corporate governance}} establishes how decisions are made and monitored, while strategic management decides the direction of the organization and how it achieves its goals. A corporation has three parts: {{capital}}, {{expertise}} (the managers) and {{employees}}. Corporate governance is the relationship among the main groups in determining the {{direction and performance}} of the corporation.",
  "There are three corporate parties. {{Shareholders}} share the profits of the company, but they are not responsible for the operations. {{Management}}, for example the CEO, runs the company, but it does not personally provide the funds. The {{board of directors}} has an obligation to {{approve all decisions}} that might affect the {{long-run performance}} of the corporation. The shareholders {{elect}} the board, and the board is {{answerable}} to them. The board {{appoints and monitors}} management, and management sends {{reports}} to the board and {{conducts the business}}.",
  "The board has four general responsibilities, in order of importance: {{corporate leadership}}, {{approving and controlling the implementation of the strategic plan}}, {{predicting risks}}, and {{sustainability}}. In strategic management, it has three specific roles. It {{monitors}} the implementation of the plan after approval. It {{evaluates}} the decisions of management, agrees or disagrees with them, and gives advice. In the third role, {{start and define}}, management such as the CEO defines the mission and specifies the strategic plans for the board.",
  "Most boards have {{inside directors}}, who are officers or executives of the corporation, and {{outside directors}}, who are not employees of the corporation. A {{direct interlocking directorate}} happens when two firms share a director, and an {{indirect interlock}} happens through a third firm. Interlocks give {{inside information}} about an uncertain environment and {{objective expertise}} about strategies. Traditionally, the CEO chose the board candidates and the shareholders only approved them.",
  "{{Top management}} is the CEO with the COO or president and the vice presidents. It has two primary responsibilities. The first is to provide {{executive leadership and a strategic vision}}. Executive leadership is directing activities toward corporate objectives, and strategic vision describes what the company can become. The second is to {{manage the strategic planning process}}. {{Top-down}} planning fits firms in {{turbulent environments}}, and {{bottom-up}} planning fits multidivisional corporations in {{stable environments}}. A {{strategic planning staff}} analyzes strategic issues, suggests alternatives to top management, and guides the business units.",
  "In conclusion, good corporate governance means that each party does its job. Shareholders own and elect, the board approves, monitors and evaluates, and management plans, runs the company and reports. When they work together, the corporation moves in the right direction and achieves long-term success.",
]));
add(gap(60));
add(skeleton("هيكل الإجابة للحفظ", [
  "1. Definition + capital, expertise, employees.",
  "2. Three parties + the four arrows of the figure.",
  "3. Board: L–A–R–S responsibilities + M–E–S roles.",
  "4. Inside / outside directors + interlocking + nomination.",
  "5. Top management: 2 responsibilities + top-down / bottom-up + planning staff.",
  "6. Conclusion: who does what.",
], "تسلسل الفقرات: التعريف ← الأطراف والمخطط ← المجلس ← التكوين ← الإدارة العليا ← الخلاصة."));

add(h3("Assignment 4 — Figure 2: شرح الهيكل المؤسسي [[T:vhigh]] [[T:hw]]", C.ch2));
add(qline("Explain the following figure (Corporate Structure)."));
add(answer("إجابة نموذجية", ["The figure shows how power is divided in organizations and how it moves. {{Shareholders}} are the people who own shares in the company. They {{elect}} the {{Board of Directors}}, and the Board is {{answerable}} to them. The Board chooses the president or the general manager of the company and {{appoints}} the senior staff. The Board also {{monitors}} the work of the managers. {{Management}} runs the daily work of the company, gives instructions to the employees, {{conducts the business}}, and sends {{reports}} to the Board."]));

add(h3("R6. Define the Board of Directors and explain its importance in corporate governance [[T:high]] [[T:rev]]", C.ch2));
add(answer("إجابة نموذجية", ["The {{board of directors}} is a group of {{inside and outside directors}} who are {{elected by the shareholders}}. It has an obligation to approve all the decisions that can affect the {{long-run performance}} of the corporation. It is important in corporate governance because it is the {{link between the shareholders and management}}. It protects the interests of the shareholders, appoints and monitors top management, and makes sure that the company moves in the right direction."]));
add(h3("R7. Discuss the parts and the main roles of the Board of Directors in strategic management [[T:high]] [[T:rev]]", C.ch2));
add(answer("إجابة نموذجية", ["A corporation has three parts, which are {{capital}} (the shareholders), {{expertise}} (the managers) and {{employees}}, and the board works between them. The board itself has two types of members. {{Inside directors}}, also called management directors, are officers or executives who work in the corporation. {{Outside directors}}, also called non-management directors, may be executives of other firms, but they are not employees of the corporation. The board has three main roles in strategic management. The first role is to {{monitor}}: after the strategic plan is approved, the board follows its implementation. The second role is to {{evaluate}}: the board reviews the decisions and actions of management, agrees or disagrees with them, and gives advice to improve them. The third role is to {{start and define}}: management, for example the CEO, defines the mission of the corporation and specifies the strategic plans for the board."]));
add(h3("R8. Explain the four major responsibilities of the Board of Directors [[T:high]] [[T:rev]]", C.ch2));
add(answer("إجابة نموذجية", ["The board of directors has four major responsibilities. The first one is {{corporate leadership}}, which means that the board leads the corporation and sets its general direction. The second one is {{approving the strategic plan and controlling its implementation}}. The third one is {{predicting risks}}, which means that the board thinks about the risks that the company may face and prepares for them. The fourth one is {{sustainability}}, which means that the board makes sure that the company can continue and succeed in the long run."]));
add(h3("R9. Define Interlocking Directorates, distinguish Direct and Indirect, and explain their benefits [[T:high]] [[T:rev]]", C.ch2));
add(answer("إجابة نموذجية", ["{{Interlocking directorates}} are connections between the boards of different corporations. A {{direct}} interlocking directorate happens when two firms share a director, or when an executive of one firm sits on the board of a second firm. An {{indirect}} interlock happens when two corporations have directors who also sit on the board of a third firm. Interlocking directorates have two main benefits. They give the organization {{inside information}} about an uncertain environment, and they give it {{objective expertise}} about possible strategies and tactics."]));
add(h3("R10. Explain how Top Management manages the Strategic Planning Process and its two primary responsibilities [[T:high]] [[T:rev]]", C.ch2));
add(answer("إجابة نموذجية", ["{{Top management}} is the CEO, who works with the COO or president, the executive vice president and the vice presidents. It has two primary responsibilities. The first one is to provide {{executive leadership and a strategic vision}}. Executive leadership means directing the activities toward the objectives of the corporation, and strategic vision is a description of what the company can become. The second one is to {{manage the strategic planning process}}. Planning ideas can come from any part of the organization. In many large organizations, a {{strategic planning staff}} supports top management and the business units. This staff identifies and analyzes the strategic issues of the company, suggests strategic alternatives to top management, and guides the business units through the strategic planning process."]));
add(h3("R11. Differentiate between Top-Down and Bottom-Up Strategic Planning [[T:high]] [[T:rev]]", C.ch2));
add(answer("إجابة نموذجية", ["In {{top-down}} strategic planning, the strategy starts from top management and then goes down to the business units. It is most appropriate for firms that work in {{turbulent environments}}, where things change fast. In {{bottom-up}} strategic planning, the ideas start from the business units and go up to top management. It is most appropriate for {{multidivisional corporations}} that work in relatively {{stable environments}}."]));

add(h3("Assignment 2 و Assignment 3: هياكل الإجابة [[T:imp]] [[T:hw]]", C.ch2));
add(skeleton("Assignment 2 — How does an organization choose its plan, and what is the role of the board?", [
  "1. Steps (7): goal → measure → scan → data → reports → decision support → top management chooses.",
  "2. Parties (3): shareholders elect → board appoints and monitors → management reports.",
  "3. Top management: 2 responsibilities + planning staff + top-down / bottom-up.",
  "4. Board: approve → evaluate (agree, disagree, advise) → risks and sustainability → monitor.",
  "5. After approval: reports → update → continuous process.",
  "6. Conclusion: who does what.",
]));
add(gap(60));
add(skeleton("Assignment 3 — Nuqul Group case", [
  "Q1: CEO proposes candidates → shareholders decide (the board is answerable to them) → not all accepted to keep the board independent → representation + guidance and control.",
  "Q2 (Evaluate): O – R – W – C = Opinion → Reasons (two conditions; JD 100,000 limit = predicting risks) → Weak point → Conclusion.",
]));
add(gap(60));
add(selfTest([
  "تعريف Corporate Governance والفرق بينها وبين Strategic Management.",
  "الأطراف الثلاثة ودور كل طرف.",
  "رسم Corporate Structure مع الأسهم الأربعة.",
  "مسؤوليات المجلس الأربع بالترتيب، وأدواره الثلاثة.",
  "الفرق بين inside و outside directors، وبين direct و indirect interlock.",
  "مسؤوليتا الإدارة العليا، وتعريف executive leadership و strategic vision.",
  "متى يناسب top-down، ومتى يناسب bottom-up.",
]));

// ======================= CHAPTER 3 =======================
add(pageBreak(), h1("الفصل الثالث — Social Responsibility and Ethics in Strategic Management", C.ch3));
add(ar("[[T:vhigh]] يُتوقع سؤال من أسئلة **Revision 2** على هذا الفصل؛ لذلك تُحفظ إجابات الأسئلة 1 و3 و4 و5 و6 و11.", { color: C.ch3, bold: true }));
add(h2("المستوى الأول: الصورة الكبيرة", C.ch3));
add(box(C.ch3, "الفصل في فقرة", [
  ar("يجيب الفصل عن سؤال: **لماذا لا يكفي الربح وحده؟** فيبدأ بمفهوم المسؤولية الاجتماعية، ويقارن بين رأي **Friedman** التقليدي الذي يحصر هدف الشركة في الربح، ورأي **Carroll** الذي يرى للشركة أربع مسؤوليات. ثم ينتقل إلى **الاستدامة** و**تحليل أصحاب المصلحة**، ثم إلى **الأخلاقيات**: أسباب السلوك غير الأخلاقي، والنسبية الأخلاقية، ومستويات Kohlberg للنمو الأخلاقي، وطرق تشجيع السلوك الأخلاقي ومداخل اتخاذ القرار الأخلاقي.", { justify: true, after: 0 }),
], { fill: LIGHT.ch3 }));

add(h2("المستوى الثاني: المفاهيم خطوة بخطوة", C.ch3));
add(h3("1. المسؤولية الاجتماعية وعلاقتها بالإدارة الاستراتيجية (صفحة 2) [[T:vhigh]]", C.ch3));
add(ar("للشركة مسؤوليات **تتجاوز تحقيق الربح**؛ فعليها أن تراعي أثر قراراتها وأنشطتها في المجتمع والموظفين والعملاء والبيئة وأصحاب المصلحة. وترتبط بالإدارة الاستراتيجية لأن القرارات الاستراتيجية لا ينبغي أن تركّز على أهداف الشركة وأرباحها فقط، بل على أثرها في المجتمع وأصحاب المصلحة أيضاً.", { justify: true }));
add(enq("A company has responsibilities beyond making profits. It should consider the impact of its decisions and activities on society, employees, customers, the environment, and other stakeholders."));

add(h3("2. رأي Friedman التقليدي (صفحة 3) [[T:excl]]", C.ch3));
add(ar("الهدف الأساسي للشركة هو **تعظيم الربح** (profit maximization)، ويؤيد اقتصاد السوق الحر (laissez-faire) بأدنى قدر من التنظيم الحكومي، ويعارض مفهوم المسؤولية الاجتماعية. **السؤال المباشر عنه مستبعد من الامتحان**، لكن فهمه ضروري للمقارنة مع Carroll.", { justify: true }));

add(h3("3. مسؤوليات Carroll الأربع (صفحة 4) [[T:vhigh]] [[T:rev]]", C.ch3));
add(table([
  ["#", "المسؤولية", "معناها", "النص كما ورد"],
  [{ c: "1", center: true }, { c: "Economic", bold: true }, "إنتاج سلع وخدمات ذات قيمة لسداد حقوق الدائنين والمساهمين", "Produce valuable goods and services to repay creditors and shareholders"],
  [{ c: "2", center: true }, { c: "Legal", bold: true }, "الالتزام بالقوانين الحكومية", "Obey government laws"],
  [{ c: "3", center: true }, { c: "Ethical", bold: true }, "اتباع ما يقبله المجتمع من معتقدات حول السلوك", "Follow society's generally accepted beliefs about behavior"],
  [{ c: "4", center: true }, { c: "Discretionary", bold: true }, "تحمّل التزامات طوعية بحتة", "Assume purely voluntary obligations"],
], [600, 1800, 3500, W - 5900], { header: C.ch3, zebra: true }));
add(gap(40));
add(ar("**الترتيب ثابت:** E–L–E–D = Economic → Legal → Ethical → Discretionary", { bold: true, color: C.skel }));

add(h3("4. الاستدامة — Sustainability (صفحة 5) [[T:imp]] [[T:hw]]", C.ch3));
add(ar("الاستدامة **أوسع من الاهتمام بالبيئة**، فهي تشمل قضايا (issues) ومجالات اهتمام (concerns) ومفاضلات (trade-offs)، والمفاضلة تعني الموازنة بين المصالح المختلفة بقبول تكلفة أو التخلي عن منفعة. وهذه القضايا تقود إلى دراسة أصحاب المصلحة.", { justify: true }));

add(h3("5. تحليل أصحاب المصلحة (صفحتا 6–7) [[T:vhigh]] [[T:rev]]", C.ch3));
add(table([
  ["الخطوة", "المطلوب"],
  [{ c: "1. Primary stakeholders", bold: true }, "تحديد المجموعات ذات العلاقة **المباشرة** بالشركة."],
  [{ c: "2. Secondary stakeholders", bold: true }, "تحديد المجموعات ذات المصلحة **غير المباشرة** التي تتأثر بأنشطة الشركة."],
  [{ c: "3. Estimate impact", bold: true }, "تقدير أثر أي قرار استراتيجي في كل مجموعة."],
], [3000, W - 3000], { header: C.ch3, zebra: true }));
add(gap(40));
add(ar("**بعد الخطوات الثلاث:** تقرر الإدارة هل تدعو أصحاب المصلحة إلى مناقشة البدائل الاستراتيجية (Inviting stakeholder input). ومع تنوّع اهتماماتهم، **ستبقى مجموعة أو أكثر غير راضية** حتى لو حاولت الإدارة أن تكون مسؤولة اجتماعياً، لأن توقعات المجموعات مختلفة.", { justify: true }));
add(ar("[[T:extra]] أمثلة: المباشرون = المساهمون والموظفون والعملاء والموردون؛ غير المباشرين = الحكومة والمجتمع المحلي ووسائل الإعلام.", { size: 19 }));

add(h3("6. أسباب السلوك غير الأخلاقي (صفحتا 8–9) [[T:imp]] [[T:hw]]", C.ch3));
add(table([
  ["السبب", "معناه"],
  [{ c: "No worldwide standard", bold: true }, "لا يوجد معيار عالمي للسلوك؛ فالأعراف والقيم تختلف بين الدول والمناطق والجماعات."],
  [{ c: "Differences in values", bold: true }, "فجوة القيم بين رجال الأعمال وأصحاب المصلحة تصعّب فهم كل طرف لأفعال الآخر."],
  [{ c: "Short-term financial pressures", bold: true }, "تركيز المجتمع المالي على الأرباح الفصلية يدفع التنفيذيين إلى التلاعب بالنتائج الفصلية، لأن الإخفاق في الأهداف يخفض سعر السهم ويقلق المساهمين."],
], [3000, W - 3000], { header: C.ch3, zebra: true }));

add(h3("7. النسبية الأخلاقية — Moral Relativism (صفحة 10) [[T:vhigh]] [[T:rev]]", C.ch3));
add(ar("**التعريف:** الأخلاق تعتمد على معايير شخصية أو اجتماعية أو ثقافية، ولا توجد طريقة ثابتة لتحديد القرار الأفضل.", { justify: true }));
add(table([
  ["النوع", "معناه"],
  [{ c: "1. Role relativism", bold: true }, "لكل دور اجتماعي التزامات ومسؤوليات خاصة به."],
  [{ c: "2. Social group relativism", bold: true }, "الأخلاق تعني اتباع أعراف الجماعة؛ والقرار مقبول إذا كان ممارسة شائعة («everyone is doing it»)."],
  [{ c: "3. Cultural relativism", bold: true }, "الأخلاق تعتمد على ثقافة مجتمع معين؛ ويجب فهم الثقافات الأخرى دون الحكم على ممارساتها."],
  [{ c: "4. Naïve relativism", bold: true }, "القرارات الأخلاقية شخصية، ولكل فرد الحق في تفسير المواقف والتصرف وفق قيمه."],
], [3000, W - 3000], { header: C.ch3, zebra: true }));

add(h3("8. مستويات Kohlberg للنمو الأخلاقي (صفحة 11) [[T:vhigh]] [[T:rev]]", C.ch3));
add(ar("قد يتصرف بعض رجال الأعمال بطريقة غير أخلاقية لأنهم يفتقرون إلى حس أخلاقي متطور. ويحدد Kohlberg ثلاثة مستويات:", { justify: true }));
add(table([
  ["المستوى", "ما يحرّك الشخص"],
  [{ c: "1. Preconventional level", bold: true }, "المصلحة الشخصية، والمكافآت، وتجنّب العقاب."],
  [{ c: "2. Conventional level", bold: true }, "اتباع قوانين المجتمع وقواعده وأعرافه."],
  [{ c: "3. Principled level", bold: true }, "القيم والمبادئ الأخلاقية الداخلية للتمييز بين الصواب والخطأ."],
], [3000, W - 3000], { header: C.ch3, zebra: true }));

add(h3("9. تشجيع السلوك الأخلاقي — Code of Ethics (صفحة 12) [[T:imp]]", C.ch3));
add(ar("يُشجَّع السلوك الأخلاقي بوضع **ميثاق أخلاقيات** (Code of ethics) وتقديم إرشادات للسلوك الأخلاقي. والميثاق يحدد السلوك المتوقع من الموظفين، ويعزز السلوك الأخلاقي **خاصة لدى أصحاب المستوى التقليدي (Conventional) عند Kohlberg**.", { justify: true }));

add(h3("10. الأخلاقيات ومداخل القرار الأخلاقي (صفحتا 13–14) [[T:vhigh]] [[T:rev]]", C.ch3));
add(table([
  ["المصطلح", "تعريفه"],
  [{ c: "Ethics", bold: true }, ["معايير السلوك المقبولة في مهنة أو وظيفة.", "Accepted standards of behavior in a profession or occupation."]],
  [{ c: "Morality", bold: true }, ["مبادئ السلوك الشخصي القائمة على معتقدات دينية أو فلسفية.", "Personal behavior principles based on religious or philosophical beliefs."]],
], [2400, W - 2400], { header: C.ch3 }));
add(gap(60));
add(table([
  ["المدخل", "معناه", "سؤال الاختبار"],
  [{ c: "1. Benefits approach", bold: true }, "اختيار الفعل الذي يحقق أكبر خير لأكبر عدد من الناس.", "Utility: Does it maximize satisfaction for all stakeholders?"],
  [{ c: "2. Individual rights approach", bold: true }, "احترام الحقوق الأساسية والحرية والخصوصية والكرامة لكل فرد.", "Rights: Does it respect the rights of the individuals involved?"],
  [{ c: "3. Justice approach", bold: true }, "اتخاذ القرار على أساس الإنصاف والمساواة والمعاملة المتساوية.", "Justice: Is it consistent with the principles of justice?"],
], [2600, 3400, W - 6000], { header: C.ch3, zebra: true }));

add(h2("المستوى الثالث: أسئلة Revision 2 على الفصل الثالث", C.ch3));
add(h3("Q1. What is social responsibility, and how is it connected to strategic management? [[T:vhigh]] [[T:rev]]", C.ch3));
add(answer("إجابة نموذجية", [
  "{{Social responsibility}} means that a company has {{responsibilities beyond making profits}}. It should consider the {{impact of its decisions and activities}} on society, employees, customers, the environment, and other stakeholders.",
  "Social responsibility is connected to strategic management because {{strategic decisions}} should not only focus on achieving company goals and profits. They should also consider their {{impact on society and stakeholders}}. So, when managers formulate, implement and evaluate a strategy, they should think about all the groups that the strategy will affect. This helps the company to build trust and to succeed in the long run.",
]));
add(h3("Q2. What are the business responsibilities based on Friedman's traditional view? [[T:excl]]", C.ch3));
add(ar("هذا السؤال **مستبعد من الامتحان**. الإجابة المختصرة للفهم فقط:", { color: C.grey }));
add(en("According to Friedman, the primary goal of business is {{profit maximization}}. He supports a free-market ({{laissez-faire}}) economy with minimum government regulation, and he argues against the concept of social responsibility.", { color: "555555" }));
add(h3("Q3. What are the business responsibilities based on Carroll's view? [[T:vhigh]] [[T:rev]]", C.ch3));
add(answer("إجابة نموذجية", [
  "Carroll explains that business management has {{four responsibilities}}. The first is the {{economic responsibility}}: to produce valuable goods and services so that the company can repay its creditors and shareholders. The second is the {{legal responsibility}}: to obey government laws. The third is the {{ethical responsibility}}: to follow society's generally accepted beliefs about behavior. The fourth is the {{discretionary responsibility}}: to assume purely voluntary obligations, for example helping the community. This view is wider than the traditional view, because profit is only one of the four responsibilities.",
]));
add(ar("[[T:extra]] مثال «helping the community» والجملة الأخيرة عن المقارنة من خارج الصفحة.", { size: 19 }));
add(h3("Q4. What are the steps of the stakeholder analysis process? [[T:vhigh]] [[T:rev]]", C.ch3));
add(answer("إجابة نموذجية", [
  "Stakeholder analysis has three steps. First, managers {{identify the primary stakeholders}}, which are the groups that have a {{direct connection}} with the corporation, such as shareholders, employees, customers and suppliers. Second, they {{identify the secondary stakeholders}}, which are the groups with an {{indirect stake}} that are still affected by the activities of the corporation, such as the government, the local community and the media. Third, they {{estimate the effect}} of any strategic decision on each stakeholder group.",
  "After these steps, managers decide whether they should {{invite stakeholder input}} into discussing the strategic alternatives. Because the groups have different expectations, {{one or more groups will probably be dissatisfied}}, even when management tries to be socially responsible.",
]));
add(h3("Q5. What is moral relativism, and what are its main types? [[T:vhigh]] [[T:rev]]", C.ch3));
add(answer("إجابة نموذجية", [
  "{{Moral relativism}} means that morality depends on {{personal, social, or cultural standards}}, and there is {{no fixed way}} to decide which decision is better. It has four main types. {{Role relativism}} means that social roles have specific obligations and responsibilities. {{Social group relativism}} means that morality depends on following the norms of a social group, so a decision is acceptable if it is common practice: “everyone is doing it.” {{Cultural relativism}} means that morality depends on a particular culture or society, so people should understand other cultures without judging their practices. {{Naïve relativism}} means that moral decisions are personal, and each person has the right to interpret situations and act according to their own moral values.",
]));
add(h3("Q6. What is ethics, and what are the three basic approaches to ethical decision making? [[T:vhigh]] [[T:rev]]", C.ch3));
add(answer("إجابة نموذجية", [
  "{{Ethics}} are the {{accepted standards of behavior}} in a profession or occupation. They are different from {{morality}}, which is personal behavior principles based on religious or philosophical beliefs.",
  "There are three basic approaches to ethical decision making. The {{benefits approach}} chooses the action that produces the {{greatest good for the greatest number of people}}. The {{individual rights approach}} respects the {{basic rights, freedom, privacy, and dignity}} of every individual. The {{justice approach}} makes decisions based on {{fairness, equality, and equal treatment}}. Managers can test a decision with three questions: {{Utility}}, {{Rights}} and {{Justice}}.",
]));
add(h3("Q11. What are Kohlberg's levels of moral development? [[T:vhigh]] [[T:rev]]", C.ch3));
add(answer("إجابة نموذجية", [
  "Some business people may act unethically because they {{lack a well-developed sense of ethics}}. Kohlberg describes three levels of moral development. At the {{preconventional level}}, people focus on personal interests, rewards, and avoiding punishment. At the {{conventional level}}, people follow society's laws, rules, and norms. At the {{principled level}}, people follow their {{internal moral values and principles}} to decide what is right and wrong. A {{code of ethics}} helps to promote ethical behavior, especially at the conventional level.",
]));

add(h3("Assignment 5 وأسئلة Edugate [[T:imp]] [[T:hw]]", C.ch3));
add(skeleton("Assignment 5 — هيكل الإجابة (ست فقرات)", [
  "1. Meaning: the plan is a roadmap + social responsibility goes beyond profits.",
  "2. Friedman (profit only) vs. Carroll (economic, legal, ethical, discretionary).",
  "3. Stakeholders: primary (direct) + secondary (indirect) + what each group gives and expects.",
  "4. Stakeholder analysis: 3 steps + invite input + some groups stay dissatisfied.",
  "5. Ethics: 3 reasons for unethical behavior → code of ethics → utility, rights, justice.",
  "6. Sustainability (issues, concerns, trade-offs) → trust, sustainability, performance.",
]));
add(gap(60));
add(table([
  ["العبارة", "الإجابة", "التعليل"],
  ["The plan should focus **only** on maximizing profits and satisfying shareholders.", { c: "False", bold: true, center: true, color: C.warn }, "تمثل رأي Friedman، والفصل يؤكد أن المسؤولية تتجاوز الربح؛ وكلمة only موضع الخطأ."],
  ["A plan with social responsibility, all stakeholders and ethics builds trust, sustainability and performance.", { c: "True", bold: true, center: true, color: C.ans }, "تجمع المحاور الثلاثة ونتائجها."],
  ["According to Friedman, the primary goal of business is profit maximization.", { c: "True", bold: true, center: true, color: C.ans }, "تصف رأي Friedman نفسه، ولا تقول إن هذا ما يجب فعله."],
], [4300, 1000, W - 5300], { header: C.ch3 }));
add(gap(60));
add(selfTest([
  "تعريف Social responsibility وعلاقتها بالقرار الاستراتيجي.",
  "مسؤوليات Carroll الأربع بالترتيب مع معنى كل منها.",
  "خطوات تحليل أصحاب المصلحة الثلاث، وما يحدث بعدها.",
  "تعريف Moral relativism وأنواعها الأربعة.",
  "الفرق بين Ethics و Morality، والمداخل الثلاثة للقرار الأخلاقي.",
  "مستويات Kohlberg الثلاثة، وأي مستوى يخدمه Code of ethics أكثر.",
]));

// ======================= CHAPTER 4 =======================
add(pageBreak(), h1("الفصل الرابع — Scanning the Environment", C.ch4));
add(ar("[[T:vhigh]] يُتوقع سؤال من أسئلة **Revision 2** على هذا الفصل؛ وأهم صفحاته 3 و5 و7 و12، وأهم أسئلته السؤال الثامن.", { color: C.ch4, bold: true }));
add(h2("المستوى الأول: الصورة الكبيرة", C.ch4));
add(box(C.ch4, "الفصل في فقرة", [
  ar("ذكر الفصل الأول أن المنظمة **تفحص بيئتها** قبل اختيار الاستراتيجية، وهذا الفصل يشرح **كيف** يتم ذلك. فالمنظمة تراقب **البيئة المجتمعية العامة** بقواها الخمس (STEEP)، ومنها البيئة الطبيعية ومخاطر تغيّر المناخ، ثم تحلل **بيئة المهمة** المباشرة عبر **تحليل الصناعة** وفق إطار Porter، وتصنّف الشركات حسب أنواعها الاستراتيجية، ثم تستشرف المستقبل باستخدام **أساليب التنبؤ** والسيناريوهات. والهدف من ذلك كله: **تجنّب المفاجأة الاستراتيجية**.", { justify: true, after: 0 }),
], { fill: LIGHT.ch4 }));

add(h2("المستوى الثاني: المفاهيم خطوة بخطوة", C.ch4));
add(h3("1. فحص البيئة — Environmental Scanning (صفحة 2) [[T:vhigh]] [[T:rev]]", C.ch4));
add(ar("فحص البيئة هو **مراقبة** المعلومات من البيئتين الخارجية والداخلية، و**تقييمها**، و**نشرها** للأشخاص الرئيسيين في الشركة. **هدفه:** تجنّب المفاجأة الاستراتيجية، ودعم صحة الشركة على المدى الطويل؛ فهو يساعد متخذي القرار على **اكتشاف التغيرات قبل أن تصبح تهديدات**.", { justify: true }));
add(enq("Environmental scanning is the monitoring, evaluation, and dissemination of information from the external and internal environments to key people in the corporation."));

add(h3("2. ⭐ البيئة المجتمعية: STEEP (صفحة 3) [[T:vhigh]] [[T:rev]]", C.ch4));
add(ar("خمس قوى عامة تشكّل البيئة المجتمعية والطبيعية التي تعمل فيها كل الشركات:", { justify: true }));
add(table([
  ["الحرف", "القوة", "معناها", "النص كما ورد"],
  [{ c: "S", bold: true, center: true, color: C.ch4 }, { c: "Sociocultural", bold: true }, "القيم والعادات والسلوك الاجتماعي", "Values, customs, and social behavior"],
  [{ c: "T", bold: true, center: true, color: C.ch4 }, { c: "Technological", bold: true }, "الاختراعات والابتكار لحل المشكلات", "Inventions and problem-solving innovation"],
  [{ c: "E", bold: true, center: true, color: C.ch4 }, { c: "Economic", bold: true }, "تبادل المال والطاقة والمواد والمعلومات", "Exchange of money, energy, materials, and information"],
  [{ c: "E", bold: true, center: true, color: C.ch4 }, { c: "Ecological", bold: true }, "الموارد الطبيعية والمناخ والنظم البيئية", "Natural resources, climate, and ecosystems"],
  [{ c: "P", bold: true, center: true, color: C.ch4 }, { c: "Political-legal", bold: true }, "السلطة والقوانين والأنظمة والحماية", "Power, laws, regulations, and protection"],
], [800, 1900, 3400, W - 6100], { header: C.ch4, zebra: true }));
add(gap(40));
add(ar("[[T:extra]] أمثلة للفهم: S = تغيّر عادات الاستهلاك · T = التحول الرقمي · E = التضخم وأسعار الطاقة · E = التغير المناخي ونقص المياه · P = قوانين الضرائب والعمل.", { size: 19 }));

add(h3("3. البيئة الطبيعية والاستدامة (صفحة 4) [[T:imp]]", C.ch4));
add(ar("الموارد المادية والحياة البرية والمناخ جزء من البيئة التي تعمل فيها كل شركة. والبقاء على المدى الطويل **لا يعتمد على النظامين الاقتصادي والاجتماعي فقط، بل على النظام البيئي الطبيعي** الذي يدعم الشركة أيضاً؛ فالظروف البيئية تؤثر في التكاليف والعمليات واستمرارية الأعمال.", { justify: true }));

add(h3("4. ⭐ مخاطر تغيّر المناخ الست (صفحة 5) [[T:vhigh]] [[T:rev]]", C.ch4));
add(table([
  ["#", "الخطر", "معناه", "النص كما ورد"],
  [{ c: "1", center: true }, { c: "Regulatory", bold: true }, "أنظمة بيئية جديدة وتكاليف الامتثال لها", "New environmental rules and compliance costs"],
  [{ c: "2", center: true }, { c: "Supply chain", bold: true }, "تعطّل التوريد والتسليم", "Disruption to sourcing and delivery"],
  [{ c: "3", center: true }, { c: "Product and technology", bold: true }, "الضغط لتكييف المنتجات والعمليات", "Pressure to adapt products and processes"],
  [{ c: "4", center: true }, { c: "Litigation", bold: true }, "الدعاوى القانونية والمسؤولية", "Legal claims and liability"],
  [{ c: "5", center: true }, { c: "Reputational", bold: true }, "تصورات أصحاب المصلحة وثقتهم", "Stakeholder perceptions and trust"],
  [{ c: "6", center: true }, { c: "Physical", bold: true }, "أضرار الطقس والمناخ المتطرف", "Damage from extreme weather and climate"],
], [600, 2300, 3300, W - 6200], { header: C.ch4, zebra: true }));

add(h3("5. بيئة المهمة ومصفوفة أولوية القضايا (صفحة 6) [[T:high]]", C.ch4));
add(ar("**بيئة المهمة (Task environment):** المجموعات التي **تؤثر في الشركة مباشرة وتتأثر بها**، وتدرسها الشركة من خلال **تحليل الصناعة** والتقارير الداخلية.", { justify: true }));
add(ar("**مصفوفة أولوية القضايا (Issues priority matrix):** ثلاث خطوات: (1) تحديد الاتجاهات المحتملة في البيئات الطبيعية والمجتمعية وبيئة المهمة، (2) تقدير احتمال حدوث كل اتجاه (منخفض، متوسط، مرتفع)، (3) تقدير أثره المحتمل في الشركة (من منخفض إلى مرتفع). **الهدف:** تركيز الانتباه على العوامل الاستراتيجية الخارجية **عالية الأثر**.", { justify: true }));

add(h3("6. ⭐ تحليل الصناعة: قوى Porter التنافسية (صفحة 7) [[T:vhigh]] [[T:rev]]", C.ch4));
add(ar("يدرس إطار Porter الضغوط التي تحدد مستوى المنافسة في الصناعة. وفي المركز **المنافسة بين الشركات القائمة**، وحولها بقية القوى، ويضيف الفصل **أصحاب المصلحة الآخرين** قوةً سادسة:", { justify: true }));
add(porterCh4(), gap(80));
add(table([
  ["القوة", "متى تكون قوية؟ (صفحتا 8–9)"],
  [{ c: "Threat of new entrants", bold: true }, ["يقلّ التهديد كلما ارتفعت **حواجز الدخول** (entry barriers):", "economies of scale · product differentiation · capital requirements · switching costs · access to distribution channels · cost disadvantages independent of size · government policy"]],
  [{ c: "Rivalry among existing firms", bold: true }, ["تتأثر بعدد المنافسين، ونمو الصناعة، وخصائص المنتج، وتنوع المنافسين، إضافة إلى:", "fixed costs · capacity · exit barriers"]],
  [{ c: "Threat of substitutes", bold: true }, "منتجات أو خدمات مختلفة الشكل تلبّي **الحاجة نفسها**، ويحدّ توافرها من جاذبية الصناعة."],
  [{ c: "Buyer power", bold: true }, "يقوى المشترون عندما يشترون كميات كبيرة، أو تنخفض تكلفة التحويل لديهم، أو تتعدد خيارات الموردين أمامهم، أو يستطيعون إنتاج المدخلات بأنفسهم."],
  [{ c: "Supplier power", bold: true }, "يقوى الموردون عندما يسيطر عدد قليل منهم، أو تكون المدخلات فريدة، أو يكون التحويل مكلفاً، أو تقلّ البدائل، أو يستطيعون التكامل الأمامي (integrate forward)."],
  [{ c: "Other stakeholders", bold: true }, "القوة السادسة التي يضيفها الفصل."],
], [2600, W - 2600], { header: C.ch4, zebra: true }));
add(gap(40));
add(ar("**تنبيه:** نموذج Porter الأصلي **خمس قوى**، والفصل يضيف Other stakeholders لتصبح **ست قوى**، وتشير صفحة 15 إلى «the six forces».", { justify: true, color: C.warn, size: 19 }));
add(ar("[[T:extra]] أمثلة على Other stakeholders: الحكومات، والنقابات، والمجتمعات المحلية، والدائنون.", { size: 19 }));

add(h3("7. تطور الصناعة والنطاق الدولي (صفحة 10) [[T:low]]", C.ch4));
add(table([
  ["المفهوم", "معناه"],
  [{ c: "Fragmented industry", bold: true }, "منافسون صغار كثيرون، لا يملك أي منهم حصة كبيرة."],
  [{ c: "Consolidated industry", bold: true }, "عدد قليل من الشركات الكبيرة يسيطر ويسعى إلى التمايز."],
  [{ c: "Multidomestic", bold: true }, "الاستراتيجيات تختلف من دولة إلى أخرى."],
  [{ c: "Regional", bold: true }, "تنسيق الأنشطة على مستوى المناطق."],
  [{ c: "Global", bold: true }, "عمليات عالمية مع تكييف محلي محدود."],
], [2800, W - 2800], { header: C.ch4, zebra: true }));
add(gap(40));
add(ar("تغيّرات دورة حياة الصناعة تفسّر تغيّر القوى التنافسية، ونطاق الصناعة يعتمد على ضغط التنسيق العالمي مقابل الاستجابة المحلية.", { justify: true, size: 19 }));

add(h3("8. تقييم المخاطر الدولية والمجموعات الاستراتيجية (صفحة 11) [[T:low]]", C.ch4));
add(ar("**International risk assessment:** تختلف الدول في ظروفها الاقتصادية والتكنولوجية والسياسية-القانونية والاجتماعية-الثقافية، وتقيّم الشركات مخاطر الاستثمار عبر شبكات المعلومات أو الأنظمة أو المستشارين.", { justify: true }));
add(ar("**Strategic group:** مجموعة شركات تتبع **استراتيجيات متشابهة** باستخدام **موارد متشابهة**، ومقارنة المجموعات تساعد على فهم المنافسة داخل الصناعة.", { justify: true }));

add(h3("9. ⭐ الأنواع الاستراتيجية الأربعة (صفحة 12) [[T:vhigh]] [[T:rev]]", C.ch4));
add(table([
  ["النوع", "التعريف كما ورد", "التوضيح"],
  [{ c: "Defenders", bold: true }, "Narrow product lines; emphasize efficiency in existing operations.", "خطوط منتجات محدودة، وتركيز على الكفاءة في العمليات الحالية."],
  [{ c: "Prospectors", bold: true }, "Broad product lines; emphasize innovation and market opportunities.", "خطوط منتجات واسعة، وتركيز على الابتكار وفرص السوق."],
  [{ c: "Analyzers", bold: true }, "Operate in both stable and changing product-market areas.", "تعمل في مجالات مستقرة وأخرى متغيرة في الوقت نفسه."],
  [{ c: "Reactors", bold: true }, "Lack a consistent relationship among strategy, structure, and culture.", "تفتقر إلى الانسجام بين الاستراتيجية والهيكل والثقافة، فتكتفي بردّ الفعل."],
], [1800, 4100, W - 5900], { header: C.ch4, zebra: true }));

add(h3("10. المنافسة الفائقة وعوامل النجاح الرئيسية (صفحة 13) [[T:low]]", C.ch4));
add(ar("**Hypercompetition:** كلما أصبحت الصناعات أكثر تعقيداً وديناميكية وعالمية، قلّت ديمومة المزايا التنافسية؛ فتحتاج الشركات إلى معرفة حديثة واستعداد لاستبدال ميزتها الحالية بميزة أفضل.", { justify: true }));
add(ar("**Key success factors:** متغيرات تؤثر بدرجة كبيرة في الموقع التنافسي داخل الصناعة، وتلخّصها **Industry matrix** لمقارنة الشركات؛ وتختلف هذه العوامل من صناعة إلى أخرى.", { justify: true }));

add(h3("11. الاستخبارات التنافسية والتنبؤ (صفحة 14) [[T:imp]]", C.ch4));
add(ar("**Competitive intelligence:** برنامج رسمي لجمع المعلومات عن المنافسين: أهدافهم، والقيمة التي يقدمونها للعملاء، وعملاؤهم المستهدفون، وتدعمه شبكة الإنترنت ومصادر المعلومات الخارجية.", { justify: true }));
add(ar("**Forecasting:** الفحص يكشف الظروف والاتجاهات الحالية، والتنبؤ يستكشف المستقبلات المحتملة. والنتائج تعتمد على الافتراضات، و**الافتراضات الخاطئة مصدر رئيسي للخطأ**.", { justify: true }));

add(h3("12. ⭐ أساليب التنبؤ والسيناريوهات (صفحة 15) [[T:high]]", C.ch4));
add(table([
  ["الأسلوب", "معناه"],
  [{ c: "Brainstorming ⭐", bold: true }, "العصف الذهني: توليد أكبر عدد من الأفكار حول المستقبل ضمن مجموعة، دون تقييمها في المرحلة الأولى."],
  [{ c: "Expert opinion ⭐", bold: true }, "رأي الخبراء: الاستناد إلى تقديرات المختصين في المجال لاستشراف التطورات المحتملة."],
  [{ c: "Statistical modeling", bold: true }, "النمذجة الإحصائية."],
  [{ c: "Prediction markets", bold: true }, "أسواق التنبؤ."],
  [{ c: "Trend extrapolation", bold: true }, "مدّ الاتجاهات الحالية إلى المستقبل."],
  [{ c: "Scenario writing", bold: true }, "كتابة السيناريوهات."],
], [2800, W - 2800], { header: C.ch4, zebra: true }));
add(gap(40));
add(ar("[[T:extra]] شرح الأساليب بالعربية توضيحي؛ الصفحة تذكر أسماءها فقط.", { size: 19 }));
add(ar("**خطوات سيناريو الصناعة (Industry scenario process):**", { after: 20 }));
add(en("1. Examine natural and societal shifts. 2. Identify uncertainties in the six forces. 3. Form plausible assumptions and consistent scenarios. 4. Analyze industry conditions and competitive advantage. 5. Predict rivals' responses and select key scenarios for strategy.", { left: true }));
add(ar("**قاعدة:** التنبؤ يصف ما **قد** يحدث، لا ما **سيحدث بالتأكيد** (Forecasting describes what could happen, not what certainly will happen).", { justify: true, color: C.warn }));

add(h2("المستوى الثالث: أسئلة Revision 2 على الفصل الرابع", C.ch4));
add(h3("Q7. What is environmental scanning? [[T:vhigh]] [[T:rev]]", C.ch4));
add(answer("إجابة نموذجية", [
  "{{Environmental scanning}} is the {{monitoring, evaluation, and dissemination of information}} from the {{external and internal environments}} to {{key people}} in the corporation. Its purpose is to help the company {{avoid strategic surprise}} and to support its {{long-term health}}. Scanning helps decision makers to recognize changes {{before they become threats}}. It includes the societal environment (STEEP), the natural environment, and the task environment, which the company studies through industry analysis.",
]));
add(h3("Q8. ⭐ What are the two types of external environment: the societal environment (STEEP) and the task environment (Porter)? [[T:vhigh]] [[T:rev]]", C.ch4));
add(ar("**أهم سؤال في الفصل الرابع**؛ يجمع صفحتي 3 و7، ويُكتب في نحو ست فقرات قصيرة.", { color: C.warn, bold: true }));
add(answer("إجابة نموذجية", [
  "The external environment of a company has two types: the {{societal environment}} and the {{task environment}}. The societal environment includes broad forces that affect all companies. The task environment includes the groups that {{directly affect the corporation and are affected by it}}.",
  "The societal environment is studied with {{STEEP analysis}}, which includes five broad forces. {{Sociocultural}} forces are values, customs, and social behavior. {{Technological}} forces are inventions and problem-solving innovation. {{Economic}} forces are the exchange of money, energy, materials, and information. {{Ecological}} forces are natural resources, climate, and ecosystems. {{Political-legal}} forces are power, laws, regulations, and protection.",
  "The task environment is studied through {{industry analysis}}, using {{Porter's framework}}. This framework examines the pressures that determine {{competition in an industry}}. In the center is {{rivalry among existing firms}}, which depends on the number of competitors, industry growth, product characteristics, fixed costs, capacity, exit barriers, and the diversity of rivals.",
  "The {{threat of new entrants}} is low when {{entry barriers}} are high, such as economies of scale, product differentiation, capital requirements, switching costs, distribution access, and government policy. The {{threat of substitutes}} comes from different products that satisfy the same customer need, and they limit industry attractiveness.",
  "{{Buyer power}} is strong when buyers purchase large volumes, face low switching costs, have many supplier options, or can produce inputs themselves. {{Supplier power}} is strong when few suppliers dominate, inputs are unique, switching is costly, substitutes are scarce, or suppliers can integrate forward. The chapter adds {{other stakeholders}} as a {{sixth force}}.",
  "In conclusion, the company scans the societal environment to find general opportunities and threats, and it analyzes the task environment to understand competition and how attractive the industry is. Together, they help managers avoid strategic surprise.",
]));
add(skeleton("هيكل الإجابة للحفظ", [
  "1. Two types: societal (broad forces) + task (direct groups).",
  "2. STEEP: 5 forces + meaning of each.",
  "3. Porter: industry analysis + rivalry in the center.",
  "4. New entrants (entry barriers) + substitutes.",
  "5. Buyer power + supplier power + other stakeholders (6th force).",
  "6. Conclusion: societal = general picture; task = competition.",
], "تسلسل الفقرات: النوعان ← STEEP ← Porter والمنافسة ← الداخلون والبدائل ← المشترون والموردون ← الخلاصة."));
add(h3("Q9. Based on climate change, what are the six business risks? [[T:vhigh]] [[T:rev]]", C.ch4));
add(answer("إجابة نموذجية", [
  "Climate change creates six business risks. The first is {{regulatory risk}}: new environmental rules and compliance costs. The second is {{supply chain risk}}: disruption to sourcing and delivery. The third is {{product and technology risk}}: pressure to adapt products and processes. The fourth is {{litigation risk}}: legal claims and liability. The fifth is {{reputational risk}}: changes in stakeholder perceptions and trust. The sixth is {{physical risk}}: damage from extreme weather and climate. For this reason, companies should include the natural environment in their environmental scanning.",
]));
add(h3("Q10. What are the four strategic types? [[T:vhigh]] [[T:rev]]", C.ch4));
add(answer("إجابة نموذجية", [
  "Companies can follow four strategic types. {{Defenders}} have {{narrow product lines}} and emphasize {{efficiency}} in their existing operations. {{Prospectors}} have {{broad product lines}} and emphasize {{innovation and market opportunities}}. {{Analyzers}} operate in both {{stable and changing}} product-market areas. {{Reactors}} lack a {{consistent relationship among strategy, structure, and culture}}, so they only react to changes in the environment.",
]));
add(gap(60));
add(selfTest([
  "تعريف Environmental scanning والهدف منه.",
  "قوى STEEP الخمس مع معنى كل قوة.",
  "مخاطر تغيّر المناخ الست بالترتيب.",
  "قوى Porter الست، ومتى يقوى المشترون والموردون.",
  "ثلاثة أمثلة على entry barriers.",
  "الأنواع الاستراتيجية الأربعة والفرق بينها.",
  "معنى Brainstorming و Expert opinion.",
]));

// ======================= INTEGRATIVE =======================
add(pageBreak(), h1("السؤال التكاملي — Q12 (الفصول 2 و3 و4)", C.navy));
add(ar("[[T:vhigh]] [[T:rev]] يجمع هذا السؤال **دور المجلس** (الفصل الثاني) و**المسؤولية الاجتماعية** (الفصل الثالث) و**فحص البيئة** (الفصل الرابع)، ويُعدّ من أقوى الأسئلة المرشحة لأنه يختبر الربط بين الفصول.", { justify: true }));
add(qline("Q12. How should a board of directors use external environmental scanning to develop a strategic plan that fulfills the company's social responsibility?"));
add(answer("إجابة نموذجية (ست فقرات)", [
  "The {{board of directors}} has an obligation to approve all decisions that might affect the {{long-run performance}} of the corporation. Its responsibilities are {{corporate leadership}}, {{approving and controlling the strategic plan}}, {{predicting risks}}, and {{sustainability}}. To do these responsibilities well, the board needs good information about the outside world, and this information comes from {{environmental scanning}}.",
  "Environmental scanning is the {{monitoring, evaluation, and dissemination of information}} to key people in the corporation. The board should ask management to scan the environment and to send clear reports, so that the board can {{avoid strategic surprise}} and see changes before they become threats.",
  "First, the board should look at the {{societal environment}} through {{STEEP}}. Sociocultural forces show the values and expectations of society. Ecological forces show natural resources and climate. The board should also study the {{six climate risks}}: regulatory, supply chain, product and technology, litigation, reputational, and physical. These risks are directly connected to social responsibility and {{sustainability}}.",
  "Second, the board should look at the {{task environment}} through {{Porter's framework}}, including {{other stakeholders}} as the sixth force. Here the board uses {{stakeholder analysis}}: it identifies the {{primary stakeholders}}, identifies the {{secondary stakeholders}}, and {{estimates the impact}} of each strategic decision on each group. It can also use an {{issues priority matrix}} to focus on the issues with the highest probability and impact.",
  "Third, the board should make sure that the strategic plan covers {{Carroll's four responsibilities}}: economic, legal, ethical, and discretionary. It should test the important decisions with the three ethical approaches: {{utility}}, {{rights}}, and {{justice}}, and it should support a {{code of ethics}} for the employees.",
  "Finally, the board should {{evaluate}} the plan, approve it, and then {{monitor}} its implementation. Because the environment changes, scanning must be {{continuous}}, and the plan should be updated when new risks or stakeholder concerns appear. In this way, the board builds a strategic plan that achieves profits and also fulfills the company's social responsibility.",
]));
add(skeleton("هيكل الإجابة للحفظ", [
  "1. Board responsibilities (L–A–R–S) → needs information.",
  "2. Environmental scanning: definition + avoid strategic surprise.",
  "3. Societal environment: STEEP + six climate risks → sustainability.",
  "4. Task environment: Porter + other stakeholders → stakeholder analysis (3 steps) + priority matrix.",
  "5. Plan content: Carroll (E–L–E–D) + utility, rights, justice + code of ethics.",
  "6. Approve → monitor → continuous scanning → conclusion.",
], "تسلسل الفقرات: مسؤوليات المجلس ← الفحص ← STEEP والمناخ ← Porter وأصحاب المصلحة ← Carroll والأخلاق ← الاعتماد والمتابعة."));

// ======================= MCQ =======================
add(pageBreak(), h1("أسئلة الاختيار من متعدد (Multiple Choice)", C.navy));
add(ar("[[T:high]] أسئلة تدريبية تغطي الفصول الأربعة، وتُحلّ قبل الاطلاع على مفتاح الإجابات في آخر القسم.", { justify: true }));
const MCQ = [
  ["Strategy answers three questions. Which one is NOT one of them?", ["Where are we now?", "Where do we want to go?", "Who are our competitors?", "How will we get there?"], "c", 1],
  ["Strategic management is best described as:", ["A one-time annual budget", "A continuous process of analyzing, formulating, implementing, and evaluating strategies", "A forecast of sales only", "A system that makes the final decision"], "b", 1],
  ["Which is the correct order of the stages of strategic management?", ["Implementation → Formulation → Evaluation", "Formulation → Evaluation → Implementation", "Formulation → Implementation → Evaluation and control", "Evaluation → Formulation → Implementation"], "c", 1],
  ["In decision support, who is responsible for the final choice?", ["The system", "Management", "The shareholders", "The data analysts"], "b", 1],
  ["Which digital technology transforms data into meaningful reports and dashboards?", ["Business Intelligence (BI)", "Artificial Intelligence (AI)", "Digital platforms", "Big Data Analytics"], "a", 1],
  ["In the historical evolution, the phase that focuses on annual budgets and financial control is:", ["Forecast-based planning", "Basic financial planning", "Externally oriented strategic planning", "Strategic management"], "b", 1],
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
  add(en(`${i + 1}. ${q}`, { left: true, bold: true, after: 20, before: 60 }));
  add(new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W / 2, W / 2],
    rows: [0, 2].map((k) => new TableRow({ cantSplit: true, children: [k, k + 1].map((j) =>
      cell(en(`${letters[j]}) ${opts[j]}`, { left: true, size: 19, after: 0 }), W / 2, { borders: noBorders })) })),
  }));
});
add(h2("مفتاح الإجابات", C.navy));
const keyRows = [["#", "الإجابة", "الفصل", "#", "الإجابة", "الفصل"]];
const half = Math.ceil(MCQ.length / 2);
for (let i = 0; i < half; i++) {
  const a = MCQ[i], b = MCQ[i + half];
  keyRows.push([{ c: String(i + 1), center: true }, { c: a[2], center: true, bold: true }, { c: String(a[3]), center: true },
    b ? { c: String(i + 1 + half), center: true } : "", b ? { c: b[2], center: true, bold: true } : "", b ? { c: String(b[3]), center: true } : ""]);
}
add(table(keyRows, [800, 1300, W / 2 - 2100, 800, 1300, W / 2 - 2100], { header: C.navy, zebra: true, ltr: true }));

// ======================= FINAL SUMMARY =======================
add(pageBreak(), h1("ملخص المراجعة النهائي", C.navy));
add(table([
  ["الموضوع", "عناصر الحفظ", "الفصل"],
  ["مراحل Strategic Management", "F – I – E: Formulation → Implementation → Evaluation and control", { c: "1", center: true }],
  ["⭐ خطوات اتخاذ القرار الاستراتيجي", "Goal → Measure → Collect → Reports → Decision Support → Top Management → Apply", { c: "1", center: true }],
  ["فوائد الإدارة الاستراتيجية", "Objectives · Opportunities and threats · Strengths and weaknesses · Respond to change", { c: "1", center: true }],
  ["التطور التاريخي", "Financial planning → Forecast-based → Externally oriented → Strategic management", { c: "1", center: true }],
  ["⭐ العلاقات في Corporate Structure", "Down: Elect, Appoint and Monitor · Up: Reports, Answerable", { c: "2", center: true }],
  ["مسؤوليات المجلس", "L – A – R – S: Leadership, Approving, Risks, Sustainability", { c: "2", center: true }],
  ["أدوار المجلس", "M – E – S: Monitor, Evaluate, Start and define", { c: "2", center: true }],
  ["التخطيط والبيئة", "Top-down = turbulent · Bottom-up = stable", { c: "2", center: true }],
  ["مسؤوليات Carroll", "E – L – E – D: Economic → Legal → Ethical → Discretionary", { c: "3", center: true }],
  ["تحليل أصحاب المصلحة", "Primary → Secondary → Estimate impact → (invite input) → some dissatisfied", { c: "3", center: true }],
  ["Moral relativism", "Role · Social group · Cultural · Naïve", { c: "3", center: true }],
  ["مستويات Kohlberg", "Preconventional → Conventional → Principled", { c: "3", center: true }],
  ["مداخل القرار الأخلاقي", "Benefits · Individual rights · Justice = Utility · Rights · Justice", { c: "3", center: true }],
  ["⭐ البيئة المجتمعية", "S – T – E – E – P: Sociocultural, Technological, Economic, Ecological, Political-legal", { c: "4", center: true }],
  ["⭐ مخاطر تغيّر المناخ", "Regulatory · Supply chain · Product and technology · Litigation · Reputational · Physical", { c: "4", center: true }],
  ["⭐ قوى Porter", "Rivalry + New entrants + Substitutes + Buyers + Suppliers + Other stakeholders (6th)", { c: "4", center: true }],
  ["⭐ الأنواع الاستراتيجية", "D – P – A – R: Defenders, Prospectors, Analyzers, Reactors", { c: "4", center: true }],
  ["أساليب التنبؤ", "Brainstorming · Expert opinion · Statistical modeling · Prediction markets · Trend extrapolation · Scenario writing", { c: "4", center: true }],
], [2700, W - 2700 - 850, 850], { header: C.navy, zebra: true }));
add(gap(120));
add(box(C.focus, "قائمة التحقق قبل الامتحان", [
  auto("☐ كتابة الإجابة الشاملة للفصل الأول من الذاكرة، مع رسم المخطط السبعي.", { after: 30 }),
  auto("☐ كتابة الإجابة الشاملة للفصل الثاني من الذاكرة، مع رسم Corporate Structure بأسهمه الأربعة.", { after: 30 }),
  auto("☐ إجابات Revision 1 (R1–R11).", { after: 30 }),
  auto("☐ إجابات Revision 2: الأسئلة 1، 3، 4، 5، 6، 11 (الفصل الثالث).", { after: 30 }),
  auto("☐ إجابات Revision 2: الأسئلة 7، 8، 9، 10 (الفصل الرابع)، مع إتقان السؤال الثامن.", { after: 30 }),
  auto("☐ السؤال التكاملي Q12.", { after: 30 }),
  auto("☐ حل أسئلة الاختيار من متعدد دون النظر إلى المفتاح.", { after: 0 }),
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
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 22, bold: true }, paragraph: { spacing: { before: 160, after: 60 }, keepNext: true, outlineLevel: 2 } },
    ],
  },
  sections: [{
    properties: { page: { size: { width: PAGE_W, height: 16838 }, margin: { top: MARGIN, bottom: MARGIN, left: MARGIN, right: MARGIN } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [
      new TextRun({ font: FONT, size: 16, color: "8A949E", text: "Strategic Management — الدليل الشامل · " }),
      new TextRun({ font: FONT, size: 16, color: "8A949E", children: [PageNumber.CURRENT] }),
    ] })] }) },
    children: body,
  }],
});
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(OUT, b); console.log("written", OUT); });
