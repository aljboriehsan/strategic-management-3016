// Builds «فقرات الحفظ - الفصول 1-4.docx» — one Arabic paragraph + English translation per chapter, for memorising.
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

// ---------- memorisation paragraphs ----------
const P = [
  {
    color: C.ch1, light: LIGHT.ch1,
    title: "الفصل الأول — Foundations of Strategic Planning and Strategic Management",
    ar: "تواجه المنظمات اليوم **ضغوطاً داخلية وخارجية**، مثل العولمة والتحول الرقمي والمنافسة ودخول الأسواق العالمية؛ لذلك تحتاج إلى **خارطة طريق** تساعدها على البقاء والمنافسة وتحقيق أهدافها، وهذه الخارطة هي **الاستراتيجية**. والاستراتيجية هي **الاتجاه طويل المدى** الذي ينقل المنظمة من وضعها الحالي إلى الوضع الذي تريده في المستقبل، من خلال تحقيق أهدافها وامتلاك **ميزة تنافسية**، وهي تجيب عن ثلاثة أسئلة: أين نحن الآن؟ وإلى أين نريد أن نصل؟ وكيف سنصل؟ أما **الإدارة الاستراتيجية** فهي **عملية مستمرة** لتحليل الاستراتيجيات وصياغتها وتنفيذها وتقييمها، وتمر بثلاث مراحل: **الصياغة**، ثم **التنفيذ**، ثم **التقييم والرقابة**. وتساعد المنظمات على وضع أهداف واضحة طويلة المدى، وتحديد الفرص والتهديدات، وفهم نقاط القوة والضعف، والاستجابة لتغيرات البيئة. وقد تطورت الإدارة الاستراتيجية عبر **أربع مراحل**: التخطيط المالي الأساسي، ثم التخطيط القائم على التنبؤ، ثم التخطيط الاستراتيجي الموجه نحو البيئة الخارجية، ثم الإدارة الاستراتيجية. وتعتمد اليوم على **دعم القرار** والتقنيات الرقمية، مثل ذكاء الأعمال والبيانات الضخمة والذكاء الاصطناعي وأنظمة دعم القرار والمنصات الرقمية، لكن **الإدارة تبقى مسؤولة عن القرار النهائي**. وتتلخص خطوات الوصول إلى القرار في: تحديد الهدف الاستراتيجي، وقياس الوضع الحالي، وجمع البيانات وتحليلها، وإعداد التقارير، واستخدام دعم القرار، واختيار الإدارة العليا لأفضل استراتيجية، ثم التطبيق والمتابعة.",
    en: "Today, organizations face {{internal and external pressures}}, such as {{globalization}}, {{digital transformation}}, competition and entering global markets. So they need a {{roadmap}} that helps them to {{survive}}, compete and achieve their goals, and this roadmap is {{strategy}}. Strategy is the {{long-term direction}} that moves the organization from its {{current situation}} to the {{future situation}} that it wants, by achieving its goals and getting a {{competitive advantage}}. It answers three questions: Where are we now? Where do we want to go? How will we get there? {{Strategic management}} is a {{continuous process}} of analyzing, formulating, implementing and evaluating strategies. It has three stages: {{formulation}}, then {{implementation}}, then {{evaluation and control}}. It helps organizations to set {{clear long-term objectives}}, to identify {{opportunities and threats}}, to understand their {{strengths and weaknesses}}, and to {{respond to environmental changes}}. Strategic management developed in {{four phases}}: {{basic financial planning}}, then {{forecast-based planning}}, then {{externally oriented strategic planning}}, and then {{strategic management}}. Today, it uses {{decision support}} and digital technologies, such as {{Business Intelligence}}, {{Big Data}}, {{Artificial Intelligence}}, {{decision support systems}} and {{digital platforms}}, but {{management remains responsible for the final decision}}. The steps to reach the decision are: set the {{strategic goal}}, {{measure the current situation}}, {{collect and analyze data}}, write {{reports}}, use {{decision support}}, let {{top management choose the best strategy}}, and then {{apply}} it and follow it up.",
  },
  {
    color: C.ch2, light: LIGHT.ch2,
    title: "الفصل الثاني — Corporate Governance",
    ar: "إذا كان الفصل الأول يشرح كيف تُختار الاستراتيجية، فإن هذا الفصل يشرح **من يتخذ القرار ومن يراقبه**. فـ**الحوكمة** تحدد كيف تُتخذ القرارات وكيف تُراقب، وهي العلاقة بين ثلاثة أطراف في تحديد **اتجاه الشركة وأدائها**. الطرف الأول هم **المساهمون**، وهم يملكون الشركة ويشاركون في أرباحها دون أن يتحملوا مسؤولية التشغيل. والطرف الثاني هو **مجلس الإدارة**، وهو ملزم باعتماد كل قرار يؤثر في الأداء طويل المدى. والطرف الثالث هو **الإدارة العليا** بقيادة الرئيس التنفيذي، وهي تدير الشركة دون أن تموّلها من مالها الخاص. فالمساهمون **ينتخبون** المجلس، والمجلس **مسؤول أمامهم**، والمجلس **يعيّن الإدارة ويراقبها**، والإدارة **ترفع إليه التقارير** وتمارس العمل اليومي. وللمجلس **أربع مسؤوليات**: القيادة، واعتماد الخطة الاستراتيجية والرقابة على تنفيذها، وتوقّع المخاطر، والاستدامة. وله **ثلاثة أدوار**: المتابعة، والتقييم، والبدء والتحديد. ويتكون المجلس من **أعضاء داخليين** يعملون في الشركة، و**أعضاء خارجيين** لا يعملون فيها، وقد ترتبط المجالس بعضو مشترك بشكل مباشر أو غير مباشر، وهذا يوفر معلومات داخلية وخبرة موضوعية. أما الإدارة العليا فلها **مسؤوليتان**: تقديم القيادة التنفيذية والرؤية الاستراتيجية، وإدارة عملية التخطيط الاستراتيجي. ويناسب **التخطيط من الأعلى إلى الأسفل** البيئات المضطربة، بينما يناسب **التخطيط من الأسفل إلى الأعلى** البيئات المستقرة.",
    en: "Chapter 1 explains how a strategy is chosen, and this chapter explains {{who makes the decision and who monitors it}}. {{Corporate governance}} establishes {{how decisions are made and monitored}}. It is the relationship among three parties in determining the {{direction and performance}} of the corporation. The first party is the {{shareholders}}. They own the company and share its profits, but they are not responsible for the operations. The second party is the {{board of directors}}. It must {{approve all decisions}} that might affect the {{long-run performance}}. The third party is {{top management}}, led by the {{CEO}}. It runs the company, but it does not provide the funds from its own money. The shareholders {{elect}} the board, and the board is {{answerable}} to them. The board {{appoints and monitors}} management, and management sends {{reports}} to the board and {{conducts the business}}. The board has {{four responsibilities}}: {{corporate leadership}}, {{approving and controlling the strategic plan}}, {{predicting risks}}, and {{sustainability}}. It has {{three roles}}: {{monitor}}, {{evaluate}}, and {{start and define}}. The board has {{inside directors}}, who work in the company, and {{outside directors}}, who do not work in it. Boards can share a director {{directly or indirectly}}, and this gives {{inside information}} and {{objective expertise}}. Top management has {{two responsibilities}}: to provide {{executive leadership and a strategic vision}}, and to {{manage the strategic planning process}}. {{Top-down}} planning fits {{turbulent environments}}, while {{bottom-up}} planning fits {{stable environments}}.",
  },
  {
    color: C.ch3, light: LIGHT.ch3,
    title: "الفصل الثالث — Social Responsibility and Ethics in Strategic Management",
    ar: "يوضح هذا الفصل أن **الربح وحده لا يكفي**؛ فـ**المسؤولية الاجتماعية** تعني أن للشركة مسؤوليات تتجاوز تحقيق الأرباح، وأن عليها مراعاة **أثر قراراتها** في المجتمع والموظفين والعملاء والبيئة وأصحاب المصلحة. وترتبط بالإدارة الاستراتيجية لأن القرار الاستراتيجي يجب ألا يركز على الأهداف والأرباح فقط، بل على **أثره في المجتمع** أيضاً. ويرى **Friedman** أن هدف الشركة هو تعظيم الربح فقط، بينما يرى **Carroll** أن للشركة **أربع مسؤوليات**: اقتصادية، وقانونية، وأخلاقية، وتطوعية. ولكي تفهم الشركة أثر قراراتها تقوم بـ**تحليل أصحاب المصلحة** في ثلاث خطوات: تحديد أصحاب المصلحة المباشرين، ثم غير المباشرين، ثم تقدير أثر القرار في كل مجموعة، مع العلم أن بعض المجموعات ستبقى غير راضية. ثم ينتقل الفصل إلى **الأخلاقيات**، وهي معايير السلوك المقبولة في المهنة، وتختلف عن **الأخلاق الشخصية** القائمة على المعتقدات الدينية أو الفلسفية. وقد يحدث السلوك غير الأخلاقي بسبب غياب معيار عالمي، واختلاف القيم، والضغوط المالية قصيرة المدى. وتعني **النسبية الأخلاقية** أن الأخلاق تعتمد على معايير شخصية أو اجتماعية أو ثقافية، ولها أربعة أنواع: نسبية الدور، ونسبية الجماعة، والنسبية الثقافية، والنسبية الساذجة. ويحدد **Kohlberg** ثلاثة مستويات للنمو الأخلاقي: ما قبل التقليدي، والتقليدي، والمبدئي. وتُتخذ القرارات الأخلاقية وفق **ثلاثة مداخل**: المنفعة، والحقوق الفردية، والعدالة، ويساعد **ميثاق الأخلاقيات** على تشجيع السلوك الأخلاقي.",
    en: "This chapter shows that {{profit alone is not enough}}. {{Social responsibility}} means that a company has {{responsibilities beyond making profits}}, and it should consider the {{impact of its decisions}} on society, employees, customers, the environment and {{stakeholders}}. It is connected to strategic management because a {{strategic decision}} should not focus only on goals and profits, but also on its {{impact on society}}. {{Friedman}} believes that the goal of business is only {{profit maximization}}, but {{Carroll}} believes that a company has {{four responsibilities}}: {{economic}}, {{legal}}, {{ethical}}, and {{discretionary}}. To understand the impact of its decisions, the company does a {{stakeholder analysis}} in three steps: it identifies the {{primary stakeholders}}, then the {{secondary stakeholders}}, and then it {{estimates the impact}} of the decision on each group. Some groups will probably stay {{dissatisfied}}. Then the chapter moves to {{ethics}}, which are the {{accepted standards of behavior}} in a profession. Ethics are different from {{morality}}, which is personal principles based on religious or philosophical beliefs. Unethical behavior can happen because there is {{no worldwide standard}}, because of {{differences in values}}, and because of {{short-term financial pressures}}. {{Moral relativism}} means that morality depends on {{personal, social, or cultural standards}}. It has four types: {{role}}, {{social group}}, {{cultural}}, and {{naïve}} relativism. {{Kohlberg}} describes three levels of moral development: {{preconventional}}, {{conventional}}, and {{principled}}. Ethical decisions follow {{three approaches}}: {{benefits}}, {{individual rights}}, and {{justice}}, and a {{code of ethics}} helps to promote ethical behavior.",
  },
  {
    color: C.ch4, light: LIGHT.ch4,
    title: "الفصل الرابع — Scanning the Environment",
    ar: "ذكر الفصل الأول أن المنظمة تفحص بيئتها قبل اختيار الاستراتيجية، وهذا الفصل يشرح كيف يتم ذلك. فـ**فحص البيئة** هو **مراقبة المعلومات** من البيئتين الخارجية والداخلية **وتقييمها ونشرها** للأشخاص الرئيسيين في الشركة، وهدفه **تجنّب المفاجأة الاستراتيجية** وضمان صحة الشركة على المدى الطويل. وللبيئة الخارجية نوعان: الأول هو **البيئة المجتمعية**، وتُدرس بتحليل **STEEP** الذي يضم خمس قوى: الاجتماعية الثقافية، والتكنولوجية، والاقتصادية، والبيئية، والسياسية القانونية. ومن البيئة الطبيعية تنشأ **ست مخاطر** بسبب تغيّر المناخ: المخاطر التنظيمية، ومخاطر سلسلة التوريد، ومخاطر المنتج والتقنية، ومخاطر الدعاوى القضائية، ومخاطر السمعة، والمخاطر المادية. والنوع الثاني هو **بيئة المهمة**، وهي المجموعات التي تؤثر في الشركة مباشرة وتتأثر بها، وتُدرس بتحليل الصناعة وفق **إطار Porter**؛ وفيه **المنافسة بين الشركات القائمة** في المركز، وحولها تهديد الداخلين الجدد، وتهديد البدائل، وقوة المشترين، وقوة الموردين، ويضيف الفصل **أصحاب المصلحة الآخرين** قوةً سادسة. كما يصنّف الفصل الشركات إلى **أربعة أنواع استراتيجية**: المدافعون الذين يركزون على الكفاءة، والمستكشفون الذين يركزون على الابتكار، والمحللون الذين يعملون في مجالات مستقرة ومتغيرة معاً، والمستجيبون الذين يكتفون بردّ الفعل. وأخيراً تستخدم الشركات **التنبؤ** لاستكشاف المستقبل بأساليب مثل العصف الذهني ورأي الخبراء والسيناريوهات، والتنبؤ يصف **ما قد يحدث، لا ما سيحدث بالتأكيد**.",
    en: "Chapter 1 says that an organization {{scans its environment}} before it chooses a strategy, and this chapter explains how. {{Environmental scanning}} is the {{monitoring, evaluation, and dissemination of information}} from the external and internal environments to {{key people}} in the company. Its goal is to {{avoid strategic surprise}} and to keep the company healthy in the {{long term}}. The external environment has two types. The first is the {{societal environment}}, which is studied with {{STEEP analysis}}. It has five forces: {{sociocultural}}, {{technological}}, {{economic}}, {{ecological}}, and {{political-legal}}. From the natural environment, {{climate change}} creates {{six risks}}: {{regulatory}}, {{supply chain}}, {{product and technology}}, {{litigation}}, {{reputational}}, and {{physical}} risks. The second type is the {{task environment}}, which is the groups that {{directly affect the company and are affected by it}}. It is studied with industry analysis using {{Porter's framework}}. In the center is {{rivalry among existing firms}}, and around it are the {{threat of new entrants}}, the {{threat of substitutes}}, {{buyer power}}, and {{supplier power}}. The chapter adds {{other stakeholders}} as a {{sixth force}}. The chapter also puts companies into {{four strategic types}}: {{defenders}}, who focus on efficiency, {{prospectors}}, who focus on innovation, {{analyzers}}, who work in both stable and changing areas, and {{reactors}}, who only react. Finally, companies use {{forecasting}} to explore the future, with techniques like {{brainstorming}}, {{expert opinion}}, and {{scenarios}}. Forecasting describes {{what could happen}}, not what will certainly happen.",
  },
];

const body = [];
const add = (...x) => body.push(...x);
const words = (t) => t.replace(/\*\*|\{\{|\}\}/g, "").split(/\s+/).filter(Boolean).length;

add(
  new Paragraph({ bidirectional: true, alignment: AlignmentType.CENTER, spacing: { before: 0, after: 60 }, children: runs("فقرات الحفظ — الفصول من الأول إلى الرابع", { rtl: true, size: 36, bold: true, color: C.navy }) }),
  en("Strategic Management and Decision Making (7043016)", { center: true, size: 24, bold: true, color: C.ch2, after: 120 }),
  box(C.navy, "طريقة الاستخدام", [
    bullet("لكل فصل فقرة عربية تشرحه في نحو 200 كلمة، تليها ترجمتها الإنجليزية بلغة بسيطة.", { after: 30 }),
    bullet("تُقرأ الفقرة العربية لفهم تسلسل الأفكار، ثم تُحفظ الفقرة الإنجليزية جملةً جملة.", { after: 30 }),
    bullet("الكلمات **المظللة** في الفقرة الإنجليزية هي المصطلحات التي يجب أن تظهر في الإجابة.", { after: 30 }),
    bullet("للتأكد من الحفظ: تُكتب الفقرة الإنجليزية من الذاكرة، ثم تُقارن بالأصل.", { after: 0 }),
  ], { fill: "F2F6FA" }),
);

P.forEach((p, i) => {
  if (i > 0) add(pageBreak());
  else add(gap(160));
  add(h1(p.title, p.color));
  add(h2("الشرح بالعربية", p.color));
  add(new Paragraph({ bidirectional: true, alignment: AlignmentType.BOTH, spacing: { before: 0, after: 120, line: 320 }, children: runs(p.ar, { rtl: true, size: 23 }) }));
  add(new Paragraph({ keepNext: true, spacing: { before: 120, after: 90 }, border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: p.color, space: 2 } },
    children: runs("English Translation", { size: 25, bold: true, color: p.color }) }));
  add(new Paragraph({ alignment: AlignmentType.BOTH, spacing: { before: 0, after: 0, line: 320 }, children: runs(p.en, { size: 23 }) }));
});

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
      new TextRun({ font: FONT, size: 16, color: "8A949E", text: "Strategic Management — فقرات الحفظ · " }),
      new TextRun({ font: FONT, size: 16, color: "8A949E", children: [PageNumber.CURRENT] }),
    ] })] }) },
    children: body,
  }],
});
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(OUT, b); console.log("written", OUT); P.forEach((p) => console.log(words(p.ar), words(p.en))); });
