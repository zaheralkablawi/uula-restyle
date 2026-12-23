// UULA Restyle — ready templates for the study guide. Each template is a small spec:
// rows of cells stacked top-down (optionally inside a full-width container).
const URT = (() => {
'use strict';
const { PT, ROW, M, C } = UR;
// SG 4.4 p.22: a «row» of the guide is one line of its Grid page (85040 EMU) — the gaps of the templates count in those
// (Zaher 2026-12-21: «التأكيد على هذه التعليمات كلها»; they counted in ROW = 2 of them before, so every gap was double)
const G = SG.spacing.row;
const U = UR.util;
const T = (t, o) => [t, o || {}];

// paragraph helpers in the UULA style
const P = {
  body: t => U.pX(t, {}),
  bold: t => U.pX(t, { b: 1 }),
  topic: t => U.pX(t, { sz: 1650, b: 1 }),
  qhead: t => U.pX(t, { b: 1, c: C.qhead }),
  q: t => U.pX(t, { q: 1, marL: 182880, indent: -182880 }),
  a: t => U.pX(t, { c: C.answer, marL: 182880 }),
  dot: t => U.pX(t, { dot: 1, marL: 182880, indent: -182880 }),
  src: t => U.pX(t, { b: 1, algn: 'l' }),
  ctr: t => U.pX(t, { b: 1, algn: 'ctr', c: C.formula }),
  runs: (runs, o) => U.pX(runs, o || {})
};

// ---------- the list shown in the pane ----------
// group: section title in the pane; id; name; spec(W)
const LIST = [
  { g: 'عناوين', id: 'header', name: 'عنوان الدرس', en: 'Lesson title' },
  { g: 'عناوين', id: 'topic', name: 'عنوان موضوع', en: 'Topic heading', full: 'عنوان موضوع' },
  { g: 'نصوص', id: 'body', name: 'فقرة شرح', en: 'Paragraph' },
  { g: 'نصوص', id: 'bullets', name: 'نقاط مرقّمة', en: 'Bullet list' },
  { g: 'نصوص', id: 'cols', name: 'نقاط بأعمدة', en: 'Bullet columns', full: 'نقاط قصيرة بأعمدة' },
  { g: 'نصوص', id: 'pill', name: 'كبسولة تعريف', en: 'Term pill', full: 'كبسولة تعريف' },
  { g: 'أسئلة', id: 'qhead', name: 'عنوان الأسئلة', en: 'Questions heading' },
  { g: 'أسئلة', id: 'question', name: 'سؤال', en: 'Question' },
  { g: 'أسئلة', id: 'exHead', name: 'عنوان مثال', en: 'Example heading', full: 'عنوان مثال' },
  { g: 'أسئلة', id: 'cols2', name: 'عمودان بفاصل', en: 'Two columns', full: 'مثال وحاول أن تحل بعمودين بينهما خط' },
  { g: 'أسئلة', id: 'qa', name: 'سؤال وحله', en: 'Question + solution' },
  { g: 'أسئلة', id: 'answer', name: 'حل السؤال', en: 'Solution' },
  { g: 'أسئلة', id: 'qqr', name: 'سؤال مع QR', en: 'Question + QR' },
  { g: 'أسئلة', id: 'mcq', name: 'اختيار متعدد', en: 'Choices', full: 'اختيار من متعدد' },
  { g: 'أسئلة', id: 'mcqV', name: 'خيارات عمودية', en: 'Options in a column' },
  { g: 'أسئلة', id: 'problem', name: 'مسألة', en: 'Problem', full: 'مسألة: معطيات وقانون وحل' },
  { g: 'أسئلة', id: 'other', name: 'صيغة أخرى', en: 'Other form', full: 'السؤال بصيغة أخرى' },
  { g: 'إطارات', id: 'note', name: 'ملاحظة', en: 'Note', full: 'ملاحظة مهمة' },
  { g: 'إطارات', id: 'quote', name: 'نص مقتطف', en: 'Quote' },
  { g: 'إطارات', id: 'def', name: 'تعريف', en: 'Definition' },
  { g: 'إطارات', id: 'formula', name: 'قوانين', en: 'Formulas', full: 'معادلات وقوانين' },
  { g: 'إطارات', id: 'activity', name: 'نشاط', en: 'Activity' },
  { g: 'إطارات', id: 'mars', name: 'من المريخ', en: 'From Mars', full: 'أسئلة من المريخ' },
  { g: 'إطارات', id: 'cancelled', name: 'محتوى معلّق', en: 'Suspended' },
  { g: 'جداول', id: 'table', name: 'جدول برأس', en: 'Table with header' },
  { g: 'جداول', id: 'tableMain', name: 'رأس وعمود رئيسي', en: 'Header + main column', full: 'جدول بعمود رئيسي' },
  { g: 'جداول', id: 'tableTop', name: 'رأس علوي', en: 'Top header', full: 'جدول برأس علوي وعمود رئيسي' },
  { g: 'جداول', id: 'tablePlain', name: 'جدول بلا رأس', en: 'No header' },
  { g: 'جداول', id: 'varsTable', name: 'جدول المتغيرات', en: 'Variables table' },
  { g: 'جداول', id: 'solTable', name: 'جدول الحل', en: 'Answer table', full: 'جدول حل التمارين الموضوعية' },
  { g: 'جداول', id: 'grid', name: 'شبكة بيانية', en: 'Graph grid', full: 'شبكة بيانية فارغة' },
  { g: 'نهاية الدرس', id: 'practice', name: 'تدرب وتفوق', en: 'Practice & excel' },
  { g: 'عربي', id: 'letter', name: 'نموذج رسالة', en: 'Letter page' },
  { g: 'اختبارات', id: 'examQR', name: 'QR الاختبار', en: 'Exam QR' },
  { g: 'نهاية الدرس', id: 'qrPic', name: 'صورة QR', en: 'QR picture' }
];

// ---------- specs ----------
// cell: { t:'text', xml, x?, w? (EMU, default content width) } | { t:'pic', key, w, h, x? } | { t:'pill', term }
//       | { t:'table', rows, o } ; row: { cells, gap (lines before), side (cells share the top) }
function spec(id, W) {
  const CW = W - 2 * M, R = W - M;
  const txt = (xml, o) => Object.assign({ t: 'text', xml }, o || {});
  switch (id) {
    case 'header': return { fixed: true, rows: [
      { cells: [txt(U.pX('الوحدة 1 / اسم الوحدة', { b: 1, c: C.chapter }))], y: 22.6 * PT },
      { cells: [txt(U.pX('(1 – 1) اسم الدرس', { sz: 2200, b: 1, c: C.lesson }))], y: 42.7 * PT }
    ], gap: 0 };
    // «قائمة المحتوى» (SG 4.4 p.16–19, «عام» page): the guide's own boxes (src/toc.js), 3 rows of the guide between boxes
    case 'tocHead': { const h = UTOC.tocHead[0]; return { fixed: true, gap: 0, rows: [{ y: h.y, cells: [{ t: 'raw', xml: h.xml, x: h.x, w: h.w, h: h.h, role: 'head' }] }] }; }
    case 'tocOne': case 'tocUnit': case 'tocAns': case 'tocAnsShort': case 'tocSub': {
      const num = String(OPT.tocNum || 1).padStart(2, '0');
      return { gap: 3, rows: [{ side: true, cells: UTOC[id].map(c => ({ t: 'raw', role: c.role, x: c.x, w: c.w, h: c.h, dy: c.dy,
        xml: c.role === 'num' ? c.xml.replace(/<a:t>\d+<\/a:t>/, '<a:t>' + num + '</a:t>') : c.xml })) }] };
    }
    case 'topic': return { gap: 3, rows: [{ cells: [txt(P.topic('عنوان الموضوع'))] }] };
    case 'body': return { gap: 1, rows: [{ cells: [txt(P.body('اكتب الفقرة هنا. النص بحجم 11 والكلمات المهمة يمكن جعلها غامقة.'))] }] };
    case 'bullets': return { gap: 1, rows: [{ cells: [txt(P.dot('النقطة الأولى') + P.dot('النقطة الثانية') + P.dot('النقطة الثالثة'))] }] };
    case 'cols': {
      const w = 134 * PT;
      return { gap: 1, rows: [{ side: true, cells: [0, 1, 2].map(k => txt(P.dot(['النقطة الأولى', 'النقطة الثانية', 'النقطة الثالثة'][k]), { x: R - (k + 1) * w, w })) }] };
    }
    // a selected «term: definition» box is rebuilt in its place (OPT.pill = { term, def }, Design test 2026-12-22)
    case 'pill': return { gap: 1, rows: [{ side: true, cells: [{ t: 'pill', term: OPT.pill ? OPT.pill.term : 'المصطلح' }, txt(P.body(OPT.pill ? OPT.pill.def : 'اكتب التعريف هنا بجانب الكبسولة.'), { pillText: true })] }] };
    case 'qhead': return { gap: 3, rows: [{ cells: [txt(U.pX('أجب عن الأسئلة التالية:', { b: 1, c: '000000' }))] }] };   // black: the questions are complete without it (team rule 2026-12-24)
    case 'question': return { gap: 3, rows: [{ cells: [txt(P.q('اكتب نص السؤال هنا؟'))] }] };
    case 'qa': return { gap: 3, rows: [{ cells: [txt(P.q('اكتب نص السؤال هنا؟'))] }, { gap: 0, cells: [txt(P.a('اكتب الإجابة هنا.'))] }] };
    case 'answer': return { gap: 0, rows: [{ cells: [txt(P.a('اكتب الإجابة هنا.'))] }] };
    // a subject button pressed with nothing selected (Zaher 2026-12-21): a body text box with its sample text, under the
    // last object; the button's own conversion then styles it (USUB.sample)
    case 'subjSample': return { gap: OPT.sampleGap || 1, rows: [{ cells: [txt((OPT.sample || ['اكتب النص هنا']).map(t => P.body(t)).join(''))] }] };
    case 'qqr': return { gap: 3, rows: [{ side: true, cells: [
      { t: 'pic', key: 'qr', w: 40.4 * PT, h: 46.7 * PT, x: M, name: 'QR' },
      txt(P.q('اكتب نص السؤال هنا؟') + P.a('اكتب الإجابة هنا.'), { x: 86.5 * PT, w: CW - 50.5 * PT })
    ] }] };
    case 'mcq': {
      const w = CW / 4, L = ['ⓐ', 'ⓑ', 'ⓒ', 'ⓓ'];
      // the options only (the question has its own button), under the last object;
      // right-to-left: ⓐ on the right … ⓓ on the left; left-to-right (English): ⓐ on the left … ⓓ on the right
      const ltr = OPT.dirNow === 'ltr';
      return { gap: 0, rows: [
        { side: true, cells: L.map((l, k) => txt(P.runs([T(l + ' '), T(ltr ? 'Option' : 'خيار')], { marL: 182880, ar: !ltr }), { x: ltr ? M + k * w : R - (k + 1) * w, w })) }
      ] };
    }
    // the options one under the other: ⓐ on the first line … ⓓ on the fourth, each line its own text box
    case 'mcqV': {
      const L = ['ⓐ', 'ⓑ', 'ⓒ', 'ⓓ'], ltr = OPT.dirNow === 'ltr';
      // each box as wide as its text and a little more, growing as the answer is typed (no wrapping)
      const bw = 72 * PT;
      return { gap: 0, snap: true, rows: L.map((l, k) => ({ gap: 0, cells: [txt(P.runs([T(l + ' '), T(ltr ? 'Option' : 'خيار')], { marL: 182880, ar: !ltr }), { x: ltr ? M : R - bw, w: bw, nowrap: true })] })) };
    }
    // the booklet's example heading (MA12S2, 2026-12): red bold «مثال 1 & حاول أن تحل 1 ، أوجد:», the width of the content
    // (no QR picture: Zaher 2026-12-21 «احذف الكيو ار»)
    case 'exHead': return { gap: 3, rows: [{ cells: [txt(U.pX('مثال 1 & حاول أن تحل 1 ، أوجد:', { b: 1, c: C.qhead }))] }] };
    // two columns as the booklet: the example on the right, «حاول أن تحل» on the left, a thin blue line (SG.columnLine, 1F71DE 0.5pt, p.67)
    // in the middle of the page between them, from the top of the questions to the bottom of the solutions
    case 'cols2': {
      const cw = W / 2 - 12 * PT - M;
      const q = (head, t) => U.pX([T(head, { b: 1, c: C.q }), T(t)], { q: 1, marL: 182880, indent: -182880 });
      return { gap: 1, divider: true, rows: [
        { side: true, cells: [txt(q('مثال 1 : ', 'اكتب المثال هنا'), { x: W / 2 + 12 * PT, w: cw }), txt(q('حاول أن تحل 1 : ', 'اكتب السؤال هنا'), { x: M, w: cw })] },
        { gap: 0, side: true, cells: [txt(P.a('اكتب الحل هنا.'), { x: W / 2 + 12 * PT, w: cw }), txt(P.a('اكتب الحل هنا.'), { x: M, w: cw })] }
      ] };
    }
    case 'problem': return { gap: 3, rows: [
      { cells: [txt(P.q('اكتب نص المسألة هنا؟'))] },
      { gap: 0, cells: [txt(P.runs([T('المعطيات: '), T('اكتب المعطيات هنا', { c: C.givens })], { marL: 182880 }))] },
      { gap: 0, cells: [txt(P.runs([T('القانون: '), T('اكتب القانون هنا', { c: C.formula, b: 1 })], { marL: 182880 }))] },
      { gap: 0, cells: [txt(P.a('الحل: اكتب خطوات الحل هنا.'))] }
    ] };
    // SG 4.4 p.42: a small box as wide as its text, at the right margin, the star inside it on the right
    case 'other': {
      const O = SG.otherForm, of = U.otherFormX(O.one + ' اكتب الصيغة الأخرى هنا', R, 0, CW);
      return { gap: 1, otherForm: { right: R, h: of.h }, rows: [{ side: true, cells: [
        { t: 'raw', xml: of.box, x: R - of.w, w: of.w, h: of.h, role: 'otherForm' },
        { t: 'pic', key: 'star', w: O.star.w, h: O.star.h, x: of.starX, dy: (of.h - O.star.h) / 2, name: 'Other Form Icon' }
      ] }] };
    }
    case 'note': return { gap: 1, box: { fill: 'FBEBD3', icon: 'bulb', name: 'Note' }, rows: [
      { cells: [txt(P.bold(OPT.noteHead || 'ملاحظة مهمه'), { w: CW - 15 * PT })] },
      // SG 4.4 p.58: the text one guide row under the heading, and from the margin (its right edge under the bulb's)
      { gap: SG.box.textGap, cells: [txt(P.body('اكتب نص الملاحظة هنا.'), { w: CW })] }
    ] };
    case 'quote': return { gap: 1, box: { fill: 'E1EFD8', icon: 'book', line: '2AB672', name: 'Quote' }, rows: [
      { cells: [txt(P.body('اكتب النص المقتطف هنا (آية، حديث، بيت شعر، اقتباس من كتاب).') + P.body('السطر الثاني من النص.') + P.body('السطر الثالث من النص.'), { w: CW - 15 * PT })] },
      { gap: 0, cells: [txt(P.src('المصدر'), { w: CW - 15 * PT })] }
    ] };
    // a definition: the same green box, book and line as a quote; the term in bold, then its meaning
    case 'def': return { gap: 1, box: { fill: 'E1EFD8', icon: 'book', name: 'Definition' },   // two lines: no green line (p.57)
 rows: [
      { cells: [txt(P.bold('المصطلح'), { w: CW - 15 * PT })] },
      { gap: 0, cells: [txt(P.body('اكتب نص التعريف هنا.'), { w: CW - 15 * PT })] }
    ] };
    case 'formula': return { gap: 1, box: { fill: 'D3E4F5', name: 'Formula' }, rows: [
      { side: true, cells: [{ t: 'pill', term: 'اسم القانون' }, txt(P.body(''), { pillText: true })] },
      { gap: 1, cells: [txt(U.pX('a² + b² = c²', { b: 1, algn: 'ctr', ar: false }))] }
    ] };
    case 'activity': return { gap: 1, box: { fill: 'F1F1F1', icon: 'palette', name: 'Activity' }, rows: [
      { cells: [txt(P.bold('نشاط'), { w: CW - 15 * PT })] },
      { gap: SG.box.textGap, cells: [txt(P.body('اكتب نص النشاط هنا.'), { w: CW })] }   // p.59, like the note
    ] };
    case 'mars': return { gap: 1, box: { fill: 'F1F1F1', icon: 'alien', name: 'Challenge' }, rows: [
      { cells: [txt(U.pX('أسئلة من المريخ:', { b: 1, c: SG.box.mars.head }), { w: CW - 15 * PT })] },
      { gap: SG.box.textGap, cells: [txt(P.q('اكتب سؤال التحدي هنا؟'), { w: CW })] }   // p.60, like the note
    ] };
    // SG 4.4 p.141: on its own (nothing selected) the full width of the page, about 74pt high, «مــــعـــلـــق» and the icon in its middle
    case 'cancelled': {
      const h = Math.round(5.5 * ROW), c = U.cancelledX(0, 0, W, h);
      return { gap: 1, rows: [{ side: true, cells: [
        { t: 'raw', xml: c.box, x: 0, w: W, h, role: 'cancelled' },
        { t: 'pic', key: 'warn', w: c.icon.w, h: c.icon.h, x: c.icon.x, dy: c.icon.y, name: 'Cancelled Icon' }
      ] }] };
    }
    // SG 4.4 p.88: the approved QR box of the printed exams (src/examqr.js, the guide's own shapes), under the last object
    case 'examQR': return { gap: 3, rows: [{ side: true, cells: UEXQ.map(c => c.role === 'qr'
      ? { t: 'pic', key: 'qr', x: c.x, w: c.w, h: c.h, dy: c.dy, name: 'Exam QR' }
      : { t: 'raw', role: c.role, x: c.x, w: c.w, h: c.h, dy: c.dy, xml: c.xml }) }] };
    // SG 4.4 p.145: the empty letter page (Arabic), at the guide's own places
    case 'letter': {
      const Lt = SG.letter, rows = [];
      const ln = (x, y, w) => '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="1" name="UULA Letter Line"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm flipH="1"><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="' + Lt.writing.w6350 + '"><a:solidFill><a:srgbClr val="' + Lt.writing.color + '"/></a:solidFill></a:ln></p:spPr></p:cxnSp>';
      rows.push({ y: Lt.box.y, cells: [{ t: 'raw', role: 'letterBox', x: 0, w: W, h: Lt.box.h,
        xml: U.boxX('Letter', Lt.box.y, Lt.box.h, Lt.box.fill, W).replace(/<p:cNvPr id="\d+"/, '<p:cNvPr id="1"') }] });
      for (const [t, y, a] of Lt.lines0.concat([Lt.closing, Lt.sender])) rows.push({ y, cells: [txt(U.pX(t, { algn: a }), { x: Lt.x, w: Lt.w })] });
      for (let y = Lt.writing.y0; y <= Lt.writing.last + 2; y += Lt.writing.step) rows.push({ y, cells: [{ t: 'raw', role: 'line', x: Lt.writing.x, w: Lt.writing.w, h: 0, xml: ln(Lt.writing.x, y, Lt.writing.w) }] });
      rows.push({ y: Lt.shortLine.y, cells: [{ t: 'raw', role: 'line', x: Lt.shortLine.x, w: Lt.shortLine.w, h: 0, xml: ln(Lt.shortLine.x, Lt.shortLine.y, Lt.shortLine.w) }] });
      return { fixed: true, gap: 0, rows };
    }
    case 'table': return { gap: 1, rows: [{ cells: [{ t: 'table', rows: [['العنوان', 'العنوان', 'العنوان'], ['', '', ''], ['', '', ''], ['', '', '']], o: {} }] }] };
    // p.117 (Physics): the variables of the laws; the header row of the guide's example (p.72)
    case 'varsTable': return { gap: 1, rows: [{ cells: [{ t: 'table', rows: [['الوحدة الدولية', 'الاسم', 'الرمز'], ['', '', ''], ['', '', ''], ['', '', '']] }] }] };
    case 'tablePlain': return { gap: 1, rows: [{ cells: [{ t: 'table', rows: [['', '', ''], ['', '', ''], ['', '', ''], ['', '', '']], o: { plain: true } }] }] };
    // SG 4.4 p.72: a top header above the main row and the main column (A5AFBF over CAD0D8, DAE0E9)
    case 'tableTop': return { gap: 1, rows: [{ cells: [{ t: 'table', rows: [['العنوان', 'العنوان', 'العمود الرئيسي'], ['', '', 'البند'], ['', '', 'البند'], ['', '', 'البند']], o: { mainCol: true, top: 'الرأس العلوي' } }] }] };
    case 'tableMain': return { gap: 1, rows: [{ cells: [{ t: 'table', rows: [['العنوان', 'العنوان', 'العمود الرئيسي'], ['', '', 'البند'], ['', '', 'البند'], ['', '', 'البند']], o: { mainCol: true } }] }] };
    case 'solTable': {
      const n = 10;
      const head = Array.from({ length: n }, (_, k) => String(n - k)); head.push('السؤال');
      // as the booklets (2026-12): «السؤال» / «الإجابة» on the right (DAE0E9), the answers plain blue letters
      const ans = Array.from({ length: n }, () => 'a'); ans.push('الإجابة');
      return { gap: 1, rows: [{ cells: [{ t: 'table', rows: [head, ans], o: { sol: true, name: 'UULA Solution Table', widths: [...Array(n).fill(0.74 / n), 0.26] } }] }] };
    }
    // a QR picture alone (Zaher 2026-12-20), the page's small QR: 1.42 × 1.65 cm on the left margin (as «QR برابط»)
    case 'qrPic': return { gap: SG.qr.padRows, rows: [{ cells: [{ t: 'pic', key: 'qr', w: SG.qr.w, h: SG.qr.h, x: OPT.ltr ? W - M - SG.qr.w : M, name: 'QR' }] }] };
    // the UULA empty graph grid (SG 4.4 p.69–70): boxes of two rows, lines BFBFBF 0.5pt
    case 'grid': return { gap: 1, rows: [{ cells: [{ t: 'grid', cols: 9, rows: 8 }] }] };
    // SG 4.4 p.56–60 and p.148: the box 68pt, the trophy (cropped as in the guide) rising above it on the right, the title
    // and the line right-aligned beside it, the QR on the left margin in the middle of the box. At the top of a page the
    // box reaches the page edge and a striped line runs under it (build / place).
    case 'practice': {
      const P4 = SG.practice, E = OPT.fr
        ? Object.assign({}, P4.en, { title: Object.assign({}, P4.en.title, P4.fr.title), sub: Object.assign({}, P4.en.sub, P4.fr.sub) }) : P4.en;
      if (OPT.ltr) return { gap: 2, box: { grad: true, practice: true, name: 'Practice', h: P4.h, exact: true }, rows: [
        { cells: [
          { t: 'pic', key: 'trophy', w: P4.trophy.w, h: P4.trophy.h, x: E.trophy.x, dy: E.trophy.dy, crop: P4.trophy.crop, name: 'Trophy' },
          txt(U.pX(E.title.text, { sz: P4.title.sz, b: 1, c: P4.title.color, algn: 'l', ar: false }), { x: E.title.x, w: E.title.w, dy: E.title.dy }),
          txt(U.pX(E.sub.text, { sz: E.sub.sz || P4.sub.sz, c: P4.sub.color, algn: 'l', ar: false }), { x: E.sub.x, w: E.sub.w, dy: E.sub.dy }),
          { t: 'pic', key: 'qr', w: P4.qr.w, h: P4.qr.h, x: Math.round(E.qr.right * W / 6858000 - P4.qr.w), dy: Math.round((P4.h - P4.qr.h) / 2), name: 'QR' }
        ] }
      ] };
      return { gap: 2, box: { grad: true, practice: true, name: 'Practice', h: P4.h, exact: true }, rows: [
        { cells: [
          { t: 'pic', key: 'trophy', w: P4.trophy.w, h: P4.trophy.h, x: P4.trophy.x, dy: P4.trophy.dy, crop: P4.trophy.crop, name: 'Trophy' },
          txt(U.pX(P4.title.text, { sz: P4.title.sz, b: 1, c: P4.title.color }), { x: P4.title.right - P4.title.w, w: P4.title.w, dy: P4.title.dy }),
          txt(U.pX(P4.sub.text, { sz: P4.sub.sz, c: P4.sub.color }), { x: P4.sub.right - P4.sub.w, w: P4.sub.w, dy: P4.sub.dy }),
          { t: 'pic', key: 'qr', w: P4.qr.w, h: P4.qr.h, x: P4.qr.x, dy: Math.round((P4.h - P4.qr.h) / 2), name: 'QR' }
        ] }
      ] };
    }
  }
  return null;
}

// ---------- build XML ----------
// returns { xml, shapes: [{ role, cell, row }], spec }; shapes are in the order they are appended
function build(id, W, top, rels) {
  const s = spec(id, W); if (!s) return null;
  const CW = W - 2 * M;
  const shapes = []; let xml = '';
  const add = (x, meta) => { xml += x; shapes.push(meta); };
  if (s.box) {
    const b = s.box;
    if (b.grad) add(U.gradBoxX(b.name, top, b.h || 68 * PT, W), { role: 'box' });
    else if (b.frame) add('<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="UULA Cancelled Container"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="' + Math.round(top) + '"/><a:ext cx="' + W + '" cy="' + ROW * 4 + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="FFC000"/></a:solidFill></a:ln></p:spPr><p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="ar-KW" dirty="0"/></a:p></p:txBody></p:sp>', { role: 'box' });
    else if (b.small) add('<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="UULA Other Form Container"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + M + '" y="' + Math.round(top) + '"/><a:ext cx="' + CW + '" cy="' + ROW * 2 + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FBEBD3"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="ar-KW" dirty="0"/></a:p></p:txBody></p:sp>', { role: 'box' });
    else add(U.boxX(b.name, top, ROW * 4, b.fill, W), { role: 'box' });
    if (b.icon) {
      const bulb = b.icon === 'bulb';
      add(U.picX('UULA ' + b.name + ' Icon', rels.image(b.icon), 0, 0, U.iconW(b.icon), U.iconH(b.icon)), { role: 'icon' });
    }
    if (b.line) add(U.lineX(0, 0, ROW, b.line), { role: 'line' });
    if (b.practice && practiceAtTop(top)) add(U.practiceSepX(0, W), { role: 'sep' });
  }
  if (s.divider) add(dividerX(0, 0, ROW), { role: 'divider' });
  s.rows.forEach((r, ri) => r.cells.forEach((c, ci) => {
    const meta = { role: 'cell', row: ri, cell: ci, t: c.t };
    if (c.t === 'text') {
      let x = U.txX('UULA ' + id, c.x != null ? c.x : M, 0, c.w != null ? c.w : CW, ROW, c.xml);
      if (c.nowrap) x = /wrap="[a-z]+"/.test(x) ? x.replace(/wrap="[a-z]+"/, 'wrap="none"') : x.replace('<a:bodyPr', '<a:bodyPr wrap="none"');   // grows with its text
      add(x, meta);
    }
    else if (c.t === 'pic') add(U.picX('UULA ' + (c.name || c.key), rels.image(c.key), c.x != null ? c.x : M, 0, c.w, c.h, { crop: c.crop }), meta);
    else if (c.t === 'pill') add(U.pillX(c.term, 0, 0, U.pillW(c.term)), meta);
    else if (c.t === 'raw') add(c.xml.replace(/<p:cNvPr id="\d+"/, '<p:cNvPr id="' + nid() + '"'), Object.assign(meta, { sub: c.role }));
    else if (c.t === 'table') add(U.tableX(c.rows, W, c.o), meta);
    else if (c.t === 'grid') add(gridX(c.cols, c.rows), meta);
  }));
  return { xml, shapes, spec: s };
}
// one shape drawing all the lines: cols × rows square cells, every line ends on the outer frame (no loose ends)
function gridX(cols, rows) {
  const S = SG.graphGrid.cell, w = cols * S, h = rows * S;   // SG 4.4 p.69: boxes of exactly two rows
  let path = '';
  for (let k = 0; k <= cols; k++) { const x = Math.round(k * S); path += '<a:moveTo><a:pt x="' + x + '" y="0"/></a:moveTo><a:lnTo><a:pt x="' + x + '" y="' + h + '"/></a:lnTo>'; }
  for (let k = 0; k <= rows; k++) { const y = Math.round(k * S); path += '<a:moveTo><a:pt x="0" y="' + y + '"/></a:moveTo><a:lnTo><a:pt x="' + w + '" y="' + y + '"/></a:lnTo>'; }
  return '<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="UULA Graph Grid"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm>'
    + '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="' + w + '" h="' + h + '" fill="none">' + path + '</a:path></a:pathLst></a:custGeom>'
    + '<a:noFill/><a:ln w="' + SG.graphGrid.w + '"><a:solidFill><a:srgbClr val="' + SG.graphGrid.color + '"/></a:solidFill></a:ln></p:spPr></p:sp>';
}
// the thin blue column line of the booklets (SG 4.4 p.67: 1F71DE 0.5pt), written as a colour so every file shows it the same
function dividerX(x, y, h) {
  return '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="' + nid() + '" name="UULA Column Divider"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(x) + '" y="' + Math.round(y) + '"/><a:ext cx="0" cy="' + Math.round(h) + '"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="' + SG.columnLine.w + '"><a:solidFill><a:srgbClr val="' + SG.columnLine.color + '"/></a:solidFill></a:ln></p:spPr></p:cxnSp>';
}
// «تدرب وتفوق» placed at the top of an empty page (the first line or above)
const practiceAtTop = top => top <= UR.Y0 + ROW / 2;
let NID = 5000;
function nid() { return String(NID++); }

// positions for the template shapes, given their heights (EMU; text heights from PowerPoint or estimates)
// returns array (same order as shapes) of { x, y, w, h } (missing fields = keep)
function place(id, W, top, built, heights) {
  const s = built.spec, CW = W - 2 * M, out = built.shapes.map(() => ({}));
  const hOf = (k, def) => heights && heights[k] != null ? heights[k] : def;
  const box = s.box;
  const boxK = built.shapes.findIndex(x => x.role === 'box');
  const pTop = box && box.practice && practiceAtTop(top);         // «تدرب وتفوق» at the top of a page: from the page edge
  if (pTop) top = 0;
  let y = top + (box && !box.small && !box.exact ? G * SG.spacing.containerTop : 0) + (pTop ? SG.practice.hTop - SG.practice.h : 0);
  if (s.snap) y = U.snapUp(y);
  if (box && box.small) y = top + 4 * PT;
  const x1 = box && box.icon && !box.small ? W - M - 15 * PT : W - M;
  let bottom = y;
  s.rows.forEach((r, ri) => {
    if (s.fixed) y = r.y;
    else if (ri > 0) { y = bottom + (r.gap != null ? r.gap : 1) * G; if (s.snap) y = U.snapUp(y); }   // on the page grid, as the UULA spacing rules
    let rb = y;
    let pillW = 0;
    r.cells.forEach((c, ci) => {
      const k = built.shapes.findIndex(x => x.role === 'cell' && x.row === ri && x.cell === ci);
      const yy = y + (c.dy || 0);
      if (c.t === 'pill') {
        // p.32: the page's short terms share one width (OPT.pillW: the widest pill already on the slide)
        pillW = U.pillW(c.term);
        if (OPT.pillW && pillW <= (x1 - M) * SG.pill.longFrac) pillW = Math.max(pillW, Math.min(OPT.pillW, (x1 - M) * SG.pill.longFrac));
        out[k] = { x: x1 - pillW, y: yy, w: pillW, h: SG.pill.h };
        rb = Math.max(rb, yy + SG.pill.h);
      } else if (c.t === 'text') {
        let x = c.x != null ? c.x : M, w = c.w != null ? c.w : (x1 - M);
        if (c.pillText) { w = Math.max(40 * PT, x1 - pillW - SG.pill.gap - x); }
        const h = hOf(k, ROW);
        // beside the pill: one line in the middle of its height, more lines on its top (p.32)
        out[k] = { x, y: yy + (c.pillText && h <= 1.3 * ROW ? (SG.pill.h - h) / 2 : 0), w };
        rb = Math.max(rb, yy + h);
      } else if (c.t === 'raw') {
        out[k] = { x: c.x, y: yy, w: c.w, h: c.h };
        rb = Math.max(rb, yy + c.h);
      } else if (c.t === 'pic') {
        out[k] = { x: c.x != null ? c.x : M, y: yy, w: c.w, h: c.h };
        rb = Math.max(rb, yy + c.h);
      } else if (c.t === 'grid') {
        const gw = c.cols * SG.graphGrid.cell, gh = c.rows * SG.graphGrid.cell;
        out[k] = { x: Math.round((W - gw) / 2), y: yy, w: gw, h: gh };
        rb = Math.max(rb, yy + gh);
      } else if (c.t === 'table') {
        out[k] = { x: M, y: yy };
        rb = Math.max(rb, yy + c.rows.length * 255600);
      }
    });
    bottom = rb;
  });
  const dk = built.shapes.findIndex(x => x.role === 'divider');
  if (dk >= 0) out[dk] = { x: Math.round(W / 2), y: top, w: 0, h: Math.max(ROW, bottom + 4 * ROW - top) };
  if (box) {
    const bk = boxK;
    let h = box.small ? (bottom - top + 4 * PT) : (bottom + G * SG.spacing.containerBottom - top);
    if (box.h) h = box.exact ? box.h : Math.max(box.h, h);
    if (pTop) h = SG.practice.hTop;
    const sk = built.shapes.findIndex(x => x.role === 'sep');
    if (sk >= 0) out[sk] = { x: 0, y: top + h - SG.practice.sep.h - 2603, w: W, h: SG.practice.sep.h };   // as p.56: its bottom 2603 EMU above the box's
    out[bk] = box.small ? { x: M, y: top, w: CW, h } : { x: 0, y: top, w: W, h };
    const ik = built.shapes.findIndex(x => x.role === 'icon');
    if (ik >= 0 && box.small) out[ik] = { x: W - M - 18 * PT, y: top + 2 * PT };
    else if (ik >= 0) {
      // SG 4.4 p.58–60: the icon's right edge on the margin (the bulb, the palette and Einstein alike), the heading just left of it
      const iL = U.iconL(box.icon, W), gp = U.headGap(box.icon);
      out[ik] = { x: iL, y: top + G - 2 * PT };
      built.shapes.forEach((sh, k) => {
        if (sh.role === 'cell' && sh.row === 0 && sh.t === 'text' && out[k].w != null && out[k].x + out[k].w > iL - gp) out[k].w = Math.max(40 * PT, iL - gp - out[k].x);
      });
    }
    const lk = built.shapes.findIndex(x => x.role === 'line');
    if (lk >= 0) {
      // p.57: from under the first text's top to just above the bottom of the main text (the longest), not the source
      const tx = built.shapes.map((sh, k) => sh.role === 'cell' && sh.t === 'text' && out[k] ? out[k] : null).filter(Boolean);
      const y0 = tx.length ? Math.min(...tx.map(o => o.y)) : top + G, main = tx.reduce((a, o) => (!a || (o.h || 0) > (a.h || 0) ? o : a), null);
      const yE = main && main.h ? main.y + main.h - SG.box.line.endUp : bottom;
      out[lk] = { x: U.iconL(box.icon, W) + SG.box.line.dx, y: y0 + SG.box.line.top, w: 0, h: Math.max(ROW, yE - (y0 + SG.box.line.top)) };
    }
    bottom = top + h;
  }
  return { pos: out, bottom };
}

// where a template goes: under the lowest content of the slide (or at the top of an empty slide)
function freeTop(pkg, gapRows, fixed) {
  const doc = UR.parseXml(pkg.files.slide);
  const W = pkg.slideW, H = pkg.slideH;
  let low = null, hasHeader = false, lowName = '';
  for (const el of U.topItems(doc)) {
    const c = U.core(el), n = U.cnvOf(c), name = n ? n.getAttribute('name') || '' : '';
    if (/^UULA (Footer|Watermark)|^CustomPageNumber_/.test(name)) continue;
    const ph = c.firstElementChild && U.desc(c.firstElementChild, 'p', 'ph')[0];
    if (ph && ['sldNum', 'ftr', 'dt'].includes(ph.getAttribute('type'))) continue;
    const g = U.geomOf(el, pkg); if (!g) continue;
    if (g.x + g.w <= 0 || g.x >= W || g.y >= H - UR.FOOT * 0.6) continue;        // outside the slide / in the footer
    if (g.w > W * 0.85 && g.h > H * 0.6) continue;                               // background picture
    if (g.y < 75 * PT && g.y + g.h < 75 * PT) hasHeader = true;
    if (low == null || g.y + g.h > low) lowName = name;
    low = low == null ? g.y + g.h : Math.max(low, g.y + g.h);
  }
  if (fixed) return { top: 0, empty: low == null };
  if (low == null) return { top: Math.round(22.6 * PT), empty: true };
  // SG 4.4 p.22: three rows after the lesson name and around a subtitle, never fewer
  if (/^UULA (header|topic|lesson)|UULA:(lesson|topic)/.test(lowName)) gapRows = Math.max(gapRows, SG.spacing.aroundSubtitle);
  // on the guide's grid lines (the 50% rule of p.22: a text less than half a row past a line ends on it)
  const end = UR.Y0 + Math.max(0, Math.ceil((low - UR.Y0 - 0.3 * PT) / G - SG.spacing.overflowRow)) * G;
  return { top: Math.round(end + gapRows * G), empty: false };
}

// put a template on a slide package; returns the new slide XML + what is needed to refine it later
// settings from the pane: the direction of multiple-choice options ('auto' | 'rtl' | 'ltr')
const OPT = { mcqDir: 'rtl', dirNow: 'rtl', sample: null, sampleGap: 1 };
function setOpt(o) { Object.assign(OPT, o); }
const getOpt = () => OPT;
// «auto»: the question above (the lowest text on the slide) decides: Arabic → right-to-left, otherwise left-to-right
function dirFor(pkg) {
  if (OPT.mcqDir === 'rtl' || OPT.mcqDir === 'ltr') return OPT.mcqDir;
  const doc = UR.parseXml(pkg.files.slide);
  let low = null;
  for (const el of U.topItems(doc)) {
    const c = U.core(el), n = U.cnvOf(c), name = n ? n.getAttribute('name') || '' : '';
    if (/^UULA (Footer|Watermark)|^CustomPageNumber_/.test(name)) continue;
    const t = U.desc(c, 'a', 't').map(x => x.textContent).join('').trim(); if (!t) continue;
    const g = U.geomOf(el, pkg); if (!g || g.y >= pkg.slideH - UR.FOOT * 0.6) continue;
    if (!low || g.y + g.h > low.b) low = { b: g.y + g.h, t };
  }
  return low && !/[\u0600-\u06FF]/.test(low.t) ? 'ltr' : 'rtl';
}
function apply(pkg, id) {
  // the next unit number of «قائمة المحتوى»: one more than the highest on this slide
  if (id === 'pill' || id === 'laws') OPT.pillW = Math.max(0, ...[...pkg.files.slide.matchAll(/name="UULA Definition Pill"[\s\S]*?<a:ext cx="(\d+)"/g)].map(m => +m[1]));
  if (/^toc/.test(id)) OPT.tocNum = 1 + Math.max(0, ...[...pkg.files.slide.matchAll(/name="UULA TOC Num[^"]*"[\s\S]*?<a:t>(\d+)<\/a:t>/g)].map(m => +m[1]));
  if (id === 'mcq' || id === 'mcqV') OPT.dirNow = dirFor(pkg);
  // a table beside a selected picture or grouped shape (Zaher 2026-12-21: «أي جدول… يُدرج بجانب الصورة»): built in
  // the room's width (OPT.box from UR.picRoom), its top on the picture's top, then moved across into the room
  const box = OPT.box || null, SW = box ? box.w + 2 * M : pkg.slideW, dx = box ? box.x - M : 0;
  const s = spec(id, SW); if (!s) throw new Error('template?');
  const doc = UR.parseXml(pkg.files.slide);
  const mx = U.maxId(doc);
  U.setNext(mx + 1); NID = mx + 600;
  const ft = box ? { top: box.top } : freeTop(pkg, s.gap != null ? s.gap : 1, s.fixed);
  const rels = U.makeRels(pkg);
  const built = build(id, SW, ft.top, rels);
  const wrap0 = UR.parseXml('<w xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' + built.xml + '</w>').documentElement;
  // estimated text heights (PowerPoint gives the real ones after insertion)
  const est = [...wrap0.children].map((el, k) => {
    const m = built.shapes[k]; if (!m || m.t !== 'text') return null;
    const x = U.xfrmOf(U.core(el)); const w = x ? +U.kid(x, 'ext', 'a').getAttribute('cx') : SW - 2 * M;
    return U.estimateText(U.core(el), w);
  });
  const pl = place(id, SW, ft.top, built, est);
  if (dx) pl.pos.forEach(p => { if (p && p.x != null) p.x += dx; });
  pl.pos.forEach((p, k) => { if (est[k] != null && p && p.h == null) p.h = est[k]; });
  const wrap = UR.parseXml('<w xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' + built.xml + '</w>').documentElement;
  const tree = U.spTreeOf(doc);
  const els = [...wrap.children].map(n => doc.importNode(n, true));
  els.forEach((el, k) => {
    tree.appendChild(el);
    const p = pl.pos[k] || {};
    const c = U.core(el);
    const x = U.xfrmOf(c); if (!x) return;
    const off = U.kid(x, 'off', 'a'), ext = U.kid(x, 'ext', 'a');
    if (p.x != null) off.setAttribute('x', Math.round(p.x)); else if (dx) off.setAttribute('x', Math.round(+off.getAttribute('x') + dx));
    if (p.y != null) off.setAttribute('y', Math.round(p.y));
    if (p.w != null) ext.setAttribute('cx', Math.round(p.w)); if (p.h != null) ext.setAttribute('cy', Math.round(p.h));
  });
  const total = U.topItems(doc).length;
  UR.markNames(doc);
  return { xml: UR.serialize(doc), rels, built, top: ft.top, W: SW, dx, first: total - els.length, count: els.length, bottom: pl.bottom, fits: pl.bottom <= pkg.slideH - UR.FOOT };
}

// ---------- a column line between the selected objects (the booklet's two columns, or the work beside its substitution) ----------
// a line goes in the middle of every empty strip between the selected objects (2, 3 or 4 columns), from the top of the highest to the
// bottom of the lowest; a selected column line is replaced (pressing again puts it right)
function divider(pkg) {
  const doc = UR.parseXml(pkg.files.slide);
  U.setNext(U.maxId(doc) + 1); NID = U.maxId(doc) + 600;
  const sel = U.topItems(doc).filter(el => { const n = U.cnvOf(U.core(el)); return n && / #ursel$/.test(n.getAttribute('name') || ''); });
  // a selected column line (ours, or a vertical line drawn by hand) is replaced
  const old = sel.filter(el => { const g = U.geomOf(el, pkg); return /^UULA Column Divider/.test(U.cnvOf(U.core(el)).getAttribute('name')) || (U.desc(U.core(el), 'a', 'prstGeom').some(x => x.getAttribute('prst') === 'line') && g && g.w < PT && g.h > 0); });
  const gs = sel.filter(el => !old.includes(el)).map(el => U.geomOf(el, pkg)).filter(g => g && g.w > 0);
  if (gs.length < 2) return { count: 0, why: 'few' };
  const iv = gs.map(g => [g.x, g.x + g.w]).sort((a, b) => a[0] - b[0]);
  const runs = [iv[0].slice()];
  for (const [a, b] of iv.slice(1)) { const r = runs[runs.length - 1]; if (a <= r[1]) r[1] = Math.max(r[1], b); else runs.push([a, b]); }
  // SG 4.4 p.66–67 (Math grid: 2, 3 or 4 columns): a line in every empty strip between the columns
  const gaps = [];
  for (let k = 1; k < runs.length; k++) { const w = runs[k][0] - runs[k - 1][1]; if (w >= 4 * PT) gaps.push({ w, x: (runs[k][0] + runs[k - 1][1]) / 2 }); }
  if (!gaps.length) return { count: 0, why: 'gap' };
  // two columns of the page: the line in the middle of the page (as the booklet), when the middle is in the empty strip
  const mid = pkg.slideW / 2;
  if (gaps.length === 1 && Math.abs(gaps[0].x - mid) < gaps[0].w / 2 - 2 * PT) gaps[0].x = mid;
  const y0 = Math.min(...gs.map(g => g.y)), y1 = Math.max(...gs.map(g => g.y + g.h));
  for (const el of old) el.parentNode.removeChild(el);
  const tree = U.spTreeOf(doc);
  for (const g of gaps) tree.appendChild(doc.importNode(UR.parseXml('<w xmlns:a="' + UR.NS.a + '" xmlns:p="' + UR.NS.p + '">' + dividerX(g.x, y0, y1 - y0) + '</w>').documentElement.firstElementChild, true));
  for (const n of U.desc(doc, 'p', 'cNvPr')) { const v = n.getAttribute('name') || ''; if (/ #ursel$/.test(v)) n.setAttribute('name', v.replace(/ #ursel$/, '')); }
  return { xml: UR.serialize(doc), count: gaps.length, replaced: old.length > 0 };
}

// ---------- «ملاحظة: التمرين الموضوعي 10 معلق» above the answer table (the booklet, MA12S2 2026-12) ----------
// red bold 11, the content width, right-aligned, 73573 above the table; the suspended numbers are the ones missing from
// the table's question row (1 … the largest); a note already there gets the new text; what is above it is never covered:
// the table and everything under it move down when there is no room
const SUSP_GAP = 73573, SUSP_H = 169277;
const toNum = t => { const d = String(t).replace(/[٠-٩]/g, c => '٠١٢٣٤٥٦٧٨٩'.indexOf(c)).replace(/\s+/g, ''); return /^\d{1,3}$/.test(d) ? +d : null; };
function suspNote(pkg) {
  const doc = UR.parseXml(pkg.files.slide);
  U.setNext(U.maxId(doc) + 1); NID = U.maxId(doc) + 600;
  const items = U.topItems(doc).map(el => ({ el, c: U.core(el), g: U.geomOf(el, pkg) })).filter(o => o.g);
  const tblTxt = o => U.desc(o.c, 'a', 'tr').map(tr => U.kids(tr, 'tc', 'a').map(tc => U.desc(tc, 'a', 't').map(t => t.textContent).join('').trim()));
  const sol = items.filter(o => U.desc(o.c, 'a', 'tbl').length).map(o => ({ o, rows: tblTxt(o) }))
    .filter(t => t.rows.length >= 2 && t.rows.some(r => r.some(x => /السؤال/.test(x))) && t.rows.some(r => r.some(x => /الإجابة/.test(x))))
    .sort((a, b) => b.o.g.y - a.o.g.y)[0];
  if (!sol) return { count: 0, why: 'sol' };
  const qRow = sol.rows.find(r => r.some(x => /السؤال/.test(x))) || sol.rows[0];
  const nums = qRow.map(toNum).filter(n => n != null);
  const mx = nums.length ? Math.max(...nums) : 0, have = new Set(nums), miss = [];
  for (let k = 1; k <= mx; k++) if (!have.has(k)) miss.push(k);
  // the suspended questions on the slide itself («10. معلق»: its number written, or the red automatic number of its cell)
  for (const p of U.desc(doc, 'a', 'p')) {
    const t = U.desc(p, 'a', 't').map(x => x.textContent).join('');
    const m = /^[\s\u200f\u200e]*(?:([0-9٠-٩]{1,3})\s*[.\-)–]\s*)?معل[\u0651]?ق\s*[.:]?\s*$/.exec(t); if (!m) continue;
    const an = U.desc(p, 'a', 'buAutoNum')[0];
    const k = m[1] ? toNum(m[1]) : an ? (+an.getAttribute('startAt') || 1) : null;
    if (k != null && !have.has(k) && !miss.includes(k)) miss.push(k);
  }
  miss.sort((a, b) => a - b);
  const list = miss.length ? miss.join(' ، ') : 'n';
  const text = miss.length > 1 ? 'ملاحظة: التمارين الموضوعية ' + list + ' معلقة' : 'ملاحظة: التمرين الموضوعي ' + list + ' معلق';
  const isNote = o => { const n = U.cnvOf(o.c); const t = U.desc(o.c, 'a', 't').map(x => x.textContent).join('').trim(); return (n && /^(ملاحظة المعلق|UULA Suspended Note)/.test(n.getAttribute('name') || '')) || /^ملاحظة\s*:\s*التمارين? الموضوعي/.test(t); };
  for (const o of items.filter(isNote)) o.el.parentNode.removeChild(o.el);
  const T0 = sol.o.g.y;
  let y = T0 - SUSP_GAP - SUSP_H;
  // something above in the way (not the note, not the table, not the footer): make room under it
  const W = pkg.slideW;
  const block = items.filter(o => !isNote(o) && o !== sol.o && o.g.y < T0 - 1 && o.g.y + o.g.h > y && o.g.x < W && o.g.x + o.g.w > 0 && o.g.h < pkg.slideH * 0.6);
  let dy = 0;
  if (block.length) { const b = Math.max(...block.map(o => o.g.y + o.g.h)); dy = Math.max(0, b + 85039 - y); }
  if (dy > 0) {
    y += dy;
    for (const o of items) if (!isNote(o) && o.g.y >= T0 - 1 && o.g.y < pkg.slideH - UR.FOOT * 0.6) { const x = U.xfrmOf(o.c); if (!x) continue; const off = U.kid(x, 'off', 'a'); off.setAttribute('y', Math.round(+off.getAttribute('y') + dy)); }
  }
  const M2 = M, CW = W - 2 * M;
  const xml = '<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="ملاحظة المعلق"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + M2 + '" y="' + Math.round(y) + '"/><a:ext cx="' + CW + '" cy="' + SUSP_H + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
    + '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="1" anchor="t" anchorCtr="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/>' + U.pX(text, { b: 1, c: C.qhead }) + '</p:txBody></p:sp>';
  U.spTreeOf(doc).appendChild(doc.importNode(UR.parseXml('<w xmlns:a="' + UR.NS.a + '" xmlns:p="' + UR.NS.p + '">' + xml + '</w>').documentElement.firstElementChild, true));
  return { xml: UR.serialize(doc), count: 1, miss, moved: dy > 0, over: dy > 0 && sol.o.g.y + dy + sol.o.g.h > pkg.slideH - UR.FOOT };
}

const GROUP_EN = { 'عناوين': 'Headings', 'نصوص': 'Text', 'أسئلة': 'Questions', 'إطارات': 'Frames', 'جداول': 'Tables', 'نهاية الدرس': 'Lesson end' };
return { LIST, GROUP_EN, spec, build, place, freeTop, apply, setOpt, getOpt, divider, suspNote };
})();
if (typeof module !== 'undefined') module.exports = URT;
