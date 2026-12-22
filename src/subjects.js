// Subjects (SG Design Template 4.4, p.96–137 «Subjects Exceptions»).
// One tool with a subject switch (Zaher's choice, 2026-12-21): «عام» shows the general cards only, and every other
// subject adds its own card with the buttons of its exceptions. The rules and values live in SG.subjects (sg44.js);
// this module holds the list of subjects, their buttons, and the text operations those buttons run.
//
// Every operation changes the selected objects in their place (nothing moves): colour, bold, italic, font, size,
// baseline, alignment, line spacing, digits, spaces. «only: 'latin'» touches only the Latin letters, digits and
// symbols inside the text (a formula or a value inside an Arabic sentence) and leaves the Arabic words as they are.
const USUB = (() => {
  'use strict';
  const S = SG.subjects, NS = UR.NS, U = UR.util;
  const { topItems, core, cnvOf, desc, kid } = U;

  // ---------- the subjects ----------
  // ico: the subject's icon in the menu and on the switch (16×16 SVG, drawn in the subject's colour, Zaher 2026-12-21)
  // short: the card's title (the long name is in the menu); col: the colour of the card's strip (4.4 gives subjects no colours)
  const LIST = [
    // «عام» (Zaher 2026-12-21): not a subject — the booklet's general pages (the table of contents, SG 4.4 p.16–19); first in the menu (Zaher 21:10: «خلي عام في رأس القائمة»)
    { id: 'general', ico: '<path d="M5.5 4h8M5.5 8h8M5.5 12h8"/><circle cx="2.8" cy="4" r=".9" fill="currentColor"/><circle cx="2.8" cy="8" r=".9" fill="currentColor"/><circle cx="2.8" cy="12" r=".9" fill="currentColor"/>', pages: '16–19', ar: 'عام', en: 'General', col: '595959', general: true, page: true, hr: true },
    // «الاختبارات» (Zaher 2026-12-21: «صفحة الاختبارات في القائمة»): not a subject — SG 4.4 p.83–94, the exams, the
    // printed and the review exams, and the Zubda booklet; a page of its own like «عام», the line under it
    { id: 'math', ico: '<path d="M4.5 2v5M2 4.5h5M9.5 4.5h5M2.5 10.5l4 4M6.5 10.5l-4 4M9.5 12.5h5"/><circle cx="12" cy="10.3" r=".7" fill="currentColor"/><circle cx="12" cy="14.7" r=".7" fill="currentColor"/>', pages: '122–129', ar: 'الرياضيات', en: 'Math', col: '1F71DE' },
    { id: 'physics', ico: '<ellipse cx="8" cy="8" rx="6.5" ry="2.6"/><ellipse cx="8" cy="8" rx="6.5" ry="2.6" transform="rotate(60 8 8)"/><ellipse cx="8" cy="8" rx="6.5" ry="2.6" transform="rotate(120 8 8)"/><circle cx="8" cy="8" r="1" fill="currentColor"/>', pages: '117–120', ar: 'الفيزياء', en: 'Physics', col: '7030A0' },
    { id: 'chemistry', ico: '<path d="M6 1.8h4M6.6 1.8v4.4L2.6 13a1.2 1.2 0 001 1.8h8.8a1.2 1.2 0 001-1.8L9.4 6.2V1.8M4.4 10h7.2"/>', pages: '114–115', ar: 'الكيمياء', en: 'Chemistry', col: '00B050' },
    { id: 'science', ico: '<path d="M3 13C3 7 7 3 13.5 2.5 13.5 9 10 13 4.5 13zM3 13l6-6"/>', pages: '131–135', ar: 'العلوم', en: 'Science', col: '2AB672' },
    { id: 'arabic', ico: '<text x="8" y="12.2" text-anchor="middle" font-size="12" font-weight="700" fill="currentColor" stroke="none" font-family="Arial">ض</text>', pages: '98–103', ar: 'اللغة العربية', short: 'العربي', en: 'Arabic', col: 'C45A11' },
    { id: 'islamic', ico: '<path d="M10.5 2.3A6 6 0 1013.7 11 5 5 0 0110.5 2.3z"/><path d="M12.3 4.2l.5 1.2 1.3.1-1 .8.3 1.3-1.1-.7-1.1.7.3-1.3-1-.8 1.3-.1z" fill="currentColor" stroke-width=".6"/>', pages: '108–112', ar: 'التربية الإسلامية', short: 'الإسلامية', en: 'Islamic', col: '2AB672' },
    { id: 'english', ico: '<text x="8" y="12" text-anchor="middle" font-size="10" font-weight="700" fill="currentColor" stroke="none" font-family="Arial">Aa</text>', pages: '105–106', ar: 'اللغة الإنجليزية', short: 'الإنجليزي', en: 'English', col: 'FF0000', ltr: true },
    // p.62, p.151–152: French booklets are laid out from the left as English (QR on the right margin, «Pratiquer & Exceller»)
    { id: 'french', ico: '<text x="8" y="12" text-anchor="middle" font-size="10" font-weight="700" fill="currentColor" stroke="none" font-family="Arial">Fr</text>', pages: '62, 151–152', ar: 'اللغة الفرنسية', short: 'الفرنسي', en: 'French', col: '1F4E9E', ltr: true },
    // p.26: verses and hadiths come above all in Islamic, Quran, Arabic and Social studies booklets; the guide has no
    // other rule of their own (no exceptions pages), so their pages are the shared tools + the verse and hadith tools
    { id: 'quran', ico: '<path d="M8 4.5C6.3 3.3 4 3 2 3.6v7c2-.6 4.3-.3 6 .9 1.7-1.2 4-1.5 6-.9v-7c-2-.6-4.3-.3-6 .9zM8 4.5v7M4 15l8-4M12 15l-8-4"/>', pages: '26', ar: 'القرآن الكريم', short: 'القرآن', en: 'Quran', col: '2AB672' },
    { id: 'social', ico: '<circle cx="8" cy="8" r="6.3"/><path d="M1.7 8h12.6M8 1.7c-3.2 3.5-3.2 9.1 0 12.6M8 1.7c3.2 3.5 3.2 9.1 0 12.6"/>', pages: '26', ar: 'الاجتماعيات', en: 'Social studies', col: 'C45A11' },
    { id: 'ksa', ico: '<path d="M3.5 1.8h6.5l2.5 2.5v9.9h-9z"/><path d="M5.5 9l1.8 1.8 3.4-3.8"/>', pages: '138–139', short: 'KSA', ar: 'التحصيلي والقدرات (KSA)', short: 'KSA', en: 'KSA', col: '006C35', hr: true },
    // Zaher 2026-12-21: «الاختبارات» last in the menu, under a line
    { id: 'exams', ico: '<rect x="2.5" y="1.8" width="11" height="12.4" rx="1.5"/><path d="M5 5.5h6M5 8.5h6M5 11.5h3.5"/>', pages: '83–94', ar: 'الاختبارات', en: 'Exams', col: '595959', page: true },
  ];

  // ---------- the buttons of each subject ----------
  // Each goes inside the card of the guide's section it belongs to (Zaher 2026-12-21: the shared tools stay in the
  // guide's order on every page, and a subject's tools appear in their section, not in a card of their own):
  // sec 'text' = «النص» (p.22–32), 'tables' = «الجداول» (p.72–80), else «الأسئلة» (p.33–48), as a row labelled with the subject (or the row's label).
  // op: the text style (see SG.subjects); pin: 'answer' = hidden with the solutions;
  // ref: an existing button of the general cards; tip: [Arabic, English], one line, with its page in 4.4
  const st = (o, extra) => Object.assign({}, o, extra || {});
  const ITEMS = {
    // rows: [label, items]; dir/letters: the direction and letters switches of the objective tables
    math: { rows: [
      { label: 'أمثلة', le: 'Examples', items: [
        { id: 'exHead', ref: 'exHead' },   // p.129: «مثال & حاول أن تحل» heading of several questions: red bold (+ QR)
        { id: 'mExample', ar: 'مثال في السؤال', en: 'Example in question', sign: 'م', op: S.math.example,
          tip: ['● «مثال/حاول أن تحل/تحقق من فهمك» لسؤال واحد ← أسود عريض (مع Q) · ص129', '● «Example/Try/Check» of one question → black bold (with Q) · p.129'] }] },
      { label: 'أرقام', le: 'Digits', sec: 'text', items: [
        { id: 'mDigitsAr', ar: 'أرقام عربية', en: 'Arabic digits', sign: '٣', op: { digits: 'ar' },
          tip: ['● ← الأرقام ١٢٣ (نص ومعادلات) · الرياضيات 6–9 والإحصاء 11–12 · ص122', '● → digits ١٢٣ (text and equations) · Math 6–9, Statistics 11–12 · p.122'] },
        { id: 'mDigitsEn', ar: 'أرقام إنجليزية', en: 'English digits', sign: '3', op: { digits: 'en' },
          tip: ['● ← الأرقام 123 (نص ومعادلات) · الرياضيات 10–12 · ص122', '● → digits 123 (text and equations) · Math 10–12 · p.122'] }] },
      // p.124–125 and p.67: the objective tables «ظلل…» are the Math design (Zaher 2026-12-21: «كما في الدليل»)
      { label: 'موضوعي', le: 'Objective', sec: 'tables', dir: true, letters: true, items: [
        { id: 'tfTable', ref: 'tfTable' }, { id: 'mcqTable', ref: 'mcqTable' }, { id: 'solTable', ref: 'solTable' }] }
    ] },
    physics: [
      // p.117: under the laws, a table of the variables: symbol, name, SI unit
      { id: 'pVars', ar: 'جدول المتغيرات', en: 'Variables table', sign: '▦', sec: 'tables', tpl: 'varsTable', tip: ['○ ＋ جدول تحت القوانين: الرمز، الاسم، الوحدة الدولية · ص117', '○ ＋ a table under the laws: symbol, name, SI unit · p.117'] },
      { id: 'pGivens', ar: 'المعطيات', en: 'Givens', sign: 'م', op: S.physics.givens, tip: ['● ← أخضر · ص117', '● → green · p.117'] },
      { id: 'pLaw', ar: 'القانون', en: 'Law', sign: 'ق', op: S.physics.law, tip: ['● ← بنفسجي · ص117', '● → purple · p.117'] },
      { id: 'pSubst', ar: 'التعويض', en: 'Substitution', sign: 'ت', op: S.physics.subst, tip: ['● التعويض والناتج ← أزرق (حل) · ص117', '● substitution and result → blue (solution) · p.117'] },
      { id: 'pValues', ar: 'قيم بالعريض', en: 'Bold values', sign: 'x', op: S.physics.values, tip: ['● ← الأرقام والقيم والرموز في نص السؤال عريضة · ص118', '● → numbers, values, symbols in the question bold · p.118'] },
      { id: 'pUpright', ar: 'معادلات غير مائلة', en: 'Upright equations', sign: 'x', op: S.physics.upright, tip: ['● ← أرقام وحروف ورموز المعادلات غير مائلة · ص118', '● → the numbers, letters and symbols of the equations upright · p.118'] },
    ],
    chemistry: [
      { id: 'cFormula', ar: 'صيغة كيميائية', en: 'Chemical formula', sign: 'H₂', sec: 'text', op: S.chemistry.formula,
        tip: ['● ← الصيغ والإنجليزي Times New Roman مع H₂O و1s² · ص114–115', '● → formulas and English in Times New Roman, with H₂O and 1s² · p.114–115'] },
      { id: 'cBold', ar: 'صيغ بالعريض', en: 'Bold formulas', sign: 'H', op: S.chemistry.inQuestion, tip: ['● ← الصيغ والأرقام في نص السؤال عريضة · ص114', '● → formulas and numbers in the question bold · p.114'] },
      { id: 'cSpace', ar: 'مسافة حول الصيغ', en: 'Space around', sign: '␣', sec: 'text', op: { space: true }, tip: ['● ← مسافة واحدة قبل الصيغة وبعدها في النص العربي · ص115', '● → one space before and after a formula in Arabic text · p.115'] }
    ],
    science: [
      { id: 'sHead', ar: 'استكشف / الملاحظة', en: 'Explore / note', sign: 'س', sec: 'text', op: S.science.head, tip: ['● «استكشف» ← أسود عريض بـQ · «الملاحظة» «الاستنتاج» ← أسود عريض، وQ فقط إذا كان تحتها جدول · ص131–133', '● «Explore» → black bold with Q · «Observation» «Conclusion» → black bold, Q only with a table right under · p.131–133'] },
      { id: 'sGivens', ar: 'معطيات بالعريض', en: 'Bold givens', sign: 'x', op: S.science.givens, tip: ['● ← المعطيات والقيم في نص السؤال عريضة · ص135', '● → givens and values in the question bold · p.135'] }
    ],
    arabic: [
      { id: 'aNote', ar: 'ملاحظة عربية', en: 'Arabic note', sign: '💡', sec: 'text', noteHeads: S.arabic.noteHeads, tip: ['○ ＋ خانة الملاحظة بعنوانها: فائدة نحوية، الاستنتاج، دلالة التعبير… · ص99', '○ ＋ the note box with its heading: grammar tip, conclusion… · p.99'] },
      { id: 'aLetter', ar: 'نموذج رسالة', en: 'Letter page', sign: '✉', sec: 'text', tpl: 'letter', tip: ['○ ＋ صفحة رسالة فارغة: الخانة، البسملة والتاريخ والتحية، سطور الكتابة، المرسل · ص145', '○ ＋ an empty letter page: the box, opening lines, writing lines, sender · p.145'] },
      { id: 'aHarakat', ar: 'نص مشكول', en: 'Diacritics', sign: 'َ', sec: 'text', op: S.arabic.harakat, tip: ['● نص مشكول في الخانة الخضراء أو الإجابة ← تباعد 1.5 (السؤال يبقى 1) · ص98', '● text with diacritics in the green box or answer → spacing 1.5 (questions stay 1) · p.98'] }
    ],
    islamic: [
      // p.42, p.108: «إجابة أساسية» and «شرح ودليل» are in the questions card of every subject (ANSWERS)
    ],
    // p.138–139: the multiple choice of each lesson numbered from 1, letters أ ب ج د in circles; the answers at the end
    ksa: { rows: [
      { label: 'موضوعي', le: 'Objective', sec: 'tables', dir: true, letters: true, items: [{ id: 'mcqTable', ref: 'mcqTable' }] },
      { label: 'اختياري', le: 'Choices', sec: 'questions', items: [
        { id: 'kChoices', ar: 'خيارات بدوائر', en: 'Circled choices', sign: 'أ', choices: 'row', bullet: 'circle',
          tip: ['● الخيارات ← صف على خطوط الدليل، وحرف كل خيار أ ب ج د في دائرة عند بدايته · ○ ＋ أربعة خيارات · ص138', '● options → a row on the guide lines, each with its letter in a circle · ○ ＋ four options · p.138'] }] },
      { label: 'الأجوبة', le: 'Answers', sec: 'tables', items: [
        { id: 'kAnswers', ar: 'جدول الأجوبة', en: 'Answers table', sign: '▦', ksaAnswers: true,
          tip: ['● «الوحدة…» «الدرس…» وحروف الأجوبة ← جدول الأجوبة · ○ ← جدول فارغ لدرس · ص139', '● «unit…» «lesson…» and the answer letters → the answers table · ○ → an empty lesson table · p.139'] }] }
    ] },
    english: [
      { id: 'eQuestion', ar: 'ترجمة سؤال', en: 'Question translation', sign: 'س', op: S.english.trQuestion, tip: ['● ← أسود من اليمين (ترجمة عنوان: «عنوان الأسئلة») · ص105', '● → black, right-aligned (a heading: «Questions heading») · p.105'] },
      { id: 'eAnswer', ar: 'ترجمة إجابة', en: 'Answer translation', sign: 'ج', op: S.english.trAnswer, pin: 'answer', tip: ['● ← أزرق مائل من اليمين · ص105', '● → blue italic, right-aligned · p.105'] },
      { id: 'eChoice', ar: 'ترجمة خيارات', en: 'Choice translation', sign: 'خ', op: S.english.trChoice, tip: ['● ← أسود مائل من اليمين، والخيار الصحيح أيضًا · ص105', '● → black italic, right-aligned, the correct one too · p.105'] },
      { id: 'eLine', ar: 'خط فاصل', en: 'Divider line', sign: '—', sec: 'text', line: S.english.writingLine, tip: ['● ← خط أزرق تحت المحدد بسطر · ○ ← تحت آخر عنصر · بين مخطط الأفكار والموضوع · ص106', '● → blue line a row under it · ○ → under the last object · between outline and essay · p.106'] }
    ]
  };

  // buttons of the guide's own sections (Basic Text p.25–27, Arabic poetry), shown in those cards of the subjects they serve
  const SECTION = [
    { id: 'iBrackets', ar: 'أقواس الآية', en: 'Verse brackets', sign: '﴿﴾', op: { brackets: true },
      tip: ['● ← ﴿ الآية ﴾ بخط AGA Arabesque، و۝ ← فاصل الآيات · ص26–28', '● → ﴿ verse ﴾ in AGA Arabesque, ۝ → the verse separator · p.26–28'] },
    { id: 'iHonor', ar: 'رموز إسلامية', en: 'Honorifics', sign: 'ﷺ', op: { honorifics: true }, symbols: true,
      tip: ['● «صلى الله عليه وسلم» «رضي الله عنه» «عزّ وجلّ» ← رمزها بخط AGA Arabesque · ص28', '● «ﷺ» «رضي الله عنه» «عزّ وجلّ» → their AGA Arabesque symbol · p.28'] },
    { id: 'aHalves', ar: 'شطرا البيت', en: 'Verse halves', sign: '⫼', poem: true, tip: ['● الأبيات ← الشطران في عمودين متساويين حول منتصف الصفحة، وبينهما Tab واحد · ص50', '● verses → the two halves in two equal columns about the centre, one tab between · p.50'] },
    { id: 'aVerse', ar: 'بيت شعر', en: 'Verse', sign: 'ب', op: S.arabic.verse, tip: ['● ← البيت أسود عريض · ثم جدول المفردات وتحته الشرح بسطر · ص103', '● → the verse black bold · then the words table, the explanation a row under it · p.103'] },
    { id: 'aRuqaa', ar: 'خط رقعة', en: 'Ruqaa', sign: 'ر', op: SG.ruqaa, tip: ['● ← Aref Ruqaa 16 · ص29', '● → Aref Ruqaa 16 · p.29'] },
    { id: 'aNaskh', ar: 'خط نسخ', en: 'Naskh', sign: 'ن', op: SG.naskh, tip: ['● ← Traditional Arabic 16 · ص30', '● → Traditional Arabic 16 · p.30'] },
    { id: 'iQuran', ar: 'آية', en: 'Verse', sign: '﴿', op: Object.assign({ verse: true }, SG.quran, { lnSpc: undefined }), tip: ['● ← خط المصحف 13 · في الخانة الخضراء: تباعد 1.5 لسطرين فأكثر وبجانب الكتاب · خارجها التباعد كما هو · ص25', '● → Mushaf font 13 · in the green box: spacing 1.5 for 2+ lines, by the book · outside: spacing kept · p.25'] },
    { id: 'iMarks', ar: 'علامات « »', en: 'Marks « »', sign: '«', op: { marks: true }, tip: ['● ← علامتا الحديث « » بخط Times New Roman · ص26', '● → the hadith marks « » in Times New Roman · p.26'] }
  ];

  // any button by its id: the subject cards, the sections and the «موضوعي» row
  function item(id) {
    const all = [].concat(SECTION, GENERAL, [BLANK, ...ANSWERS, UNUSED, TQUESTION, TBESIDE, TSIZE, ...TROWS, TWIDTH, TROWH, WORDS], PICS, DOCS);
    for (const v of Object.values(ITEMS)) (Array.isArray(v) ? [v] : v.rows.map(r => r.items)).forEach(a => all.push(...a));
    return all.find(it => it.id === id) || null;
  }

  // ---------- text ----------
  // Latin letters, digits, Greek and the symbols of a formula; a run of them may hold spaces and operators inside
  const LAT_CH = 'A-Za-z0-9\\u0370-\\u03FF\\u2070-\\u209F\\u00B0\\u00B5\\u2032\\u2033';
  const LAT = new RegExp('[' + LAT_CH + '](?:[' + LAT_CH + '.,+\\-\\u2212=\\u00D7\\u00F7\\u2192\\u21CC()\\[\\]{}%/^ ]*[' + LAT_CH + ')\\]}%])?', 'g');
  const AR_LETTER = /[\u0621-\u064A\u066E-\u06D3\u06FA-\u06FF]/;
  const HARAKAT = /[\u064B-\u0652\u0670]/;
  const AR_DIG = '٠١٢٣٤٥٦٧٨٩';
  const toAr = t => t.replace(/[0-9]/g, d => AR_DIG[+d]);
  const toEn = t => t.replace(/[٠-٩]/g, d => String(AR_DIG.indexOf(d))).replace(/[۰-۹]/g, d => String(d.charCodeAt(0) - 0x06F0));

  const A = NS.a;
  const mk = (doc, tag) => doc.createElementNS(A, 'a:' + tag);
  const kidsA = (el, tag) => [...el.children].filter(x => x.namespaceURI === A && x.localName === tag);
  // the order of the children of a:rPr (ECMA-376 CT_TextCharacterProperties)
  const RPR_ORDER = ['ln', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'effectLst', 'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'];
  function putChild(pr, el) {
    const k = RPR_ORDER.indexOf(el.localName);
    const after = [...pr.children].find(x => RPR_ORDER.indexOf(x.localName) > k);
    pr.insertBefore(el, after || null);
  }
  function setFont(pr, face) {
    for (const tag of ['latin', 'cs']) {
      let f = kidsA(pr, tag)[0];
      if (!f) { f = mk(pr.ownerDocument, tag); putChild(pr, f); }
      f.setAttribute('typeface', face);
    }
  }
  function setColor(pr, col) {
    [...pr.children].filter(x => /^(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)$/.test(x.localName)).forEach(x => pr.removeChild(x));
    const f = mk(pr.ownerDocument, 'solidFill'), c = mk(pr.ownerDocument, 'srgbClr');
    c.setAttribute('val', col); f.appendChild(c); putChild(pr, f);
  }
  // one run's properties take the style (only what the style names changes)
  function styleRPr(pr, o) {
    if (o.color) setColor(pr, o.color);
    if (o.b != null) pr.setAttribute('b', o.b ? '1' : '0');
    if (o.i != null) pr.setAttribute('i', o.i ? '1' : '0');
    if (o.sz) pr.setAttribute('sz', String(o.sz));
    if (o.font) setFont(pr, o.font);
    if (o.sym) setSym(pr, o.sym);
    if (o.u) pr.setAttribute('u', o.u);
    if (o.baseline != null) { if (o.baseline) pr.setAttribute('baseline', String(o.baseline)); else pr.removeAttribute('baseline'); }
  }
  function rPrOf(r) {
    let pr = kidsA(r, 'rPr')[0];
    if (!pr) { pr = mk(r.ownerDocument, 'rPr'); r.insertBefore(pr, r.firstChild); }
    return pr;
  }
  // a symbol of AGA Arabesque: the character goes through <a:sym> (the latin and cs fonts stay)
  function setSym(pr, face) {
    let f = kidsA(pr, 'sym')[0];
    if (!f) { f = mk(pr.ownerDocument, 'sym'); putChild(pr, f); }
    f.setAttribute('typeface', face); f.setAttribute('pitchFamily', '2'); f.setAttribute('charset', '2');
  }
  // p.26: ﴿ … ﴾ around the verse of a paragraph, as AGA Arabesque symbols at the size of the verse; brackets already
  // written (﴿ ﴾, or the symbols themselves) are replaced, and the end-of-verse mark ۝ becomes the separator (p.28)
  function bracketVerse(p) {
    const AG = SG.arabesque, rs = runsOf(p).filter(r => kidsA(r, 't')[0]);
    if (!rs.length) return 0;
    const strip = new RegExp('[\uFD3E\uFD3F' + AG.open + AG.close + ']', 'g');
    for (const r of rs) {
      const t = kidsA(r, 't')[0], v = t.textContent.replace(strip, '');
      if (v !== t.textContent) t.textContent = v;
      if (t.textContent.includes('\u06DD')) {
        splitRun(r, t.textContent.split(/(\u06DD)/).filter(Boolean).map(x => x === '\u06DD' ? { text: AG.sep, style: { sym: AG.font } } : { text: x, style: null }));
      }
    }
    const live = runsOf(p).filter(r => (kidsA(r, 't')[0] || {}).textContent);
    if (!live.length) return 0;
    const first = live[0], last = live[live.length - 1];
    const t0 = kidsA(first, 't')[0]; t0.textContent = t0.textContent.replace(/^\s+/, '');
    const t1 = kidsA(last, 't')[0]; t1.textContent = t1.textContent.replace(/\s+$/, '');
    const add = (r, ch, before) => {
      const n = r.cloneNode(true); kidsA(n, 't')[0].textContent = ch; setSym(rPrOf(n), AG.font);
      r.parentNode.insertBefore(n, before ? r : r.nextSibling);
    };
    add(first, AG.open + ' ', true); add(last, ' ' + AG.close, false);
    return 1;
  }
  // p.28: «صلى الله عليه وسلم» «رضي الله عنه» «عزّ وجلّ» (typed with or without harakat, or as ﷺ ﷻ) → the AGA
  // Arabesque symbol. Matched on the whole paragraph: PowerPoint often cuts a phrase into several runs
  const MARKS = '[\u064B-\u065F\u0670\u0640]*';
  const phraseRe = w => [...w].map(c => c === ' ' ? '\\s*' : (c === 'ى' || c === 'ي' ? '[ىي]' : c) + MARKS).join('');
  const HONOR = () => new RegExp(SG.arabesque.honorifics.map(h => '(' + h.say.map(phraseRe).join('|') + ')').join('|'), 'g');
  // lo, hi: only the phrases inside these character positions of the paragraph (a selected part of the text)
  function honorPara(p, lo, hi) {
    let count = 0; lo = lo == null ? 0 : lo; hi = hi == null ? Infinity : hi;
    for (let guard = 0; guard < 200; guard++) {
      const rs = runsOf(p).filter(r => kidsA(r, 't')[0]);
      const texts = rs.map(r => kidsA(r, 't')[0].textContent), full = texts.join('');
      const re = HONOR(); let m;
      while ((m = re.exec(full)) && !(m.index >= lo && m.index + m[0].length <= hi)) {}
      if (!m) break;
      hi -= m[0].length - 1;
      const k = m.slice(1).findIndex(x => x != null), from = m.index, to = m.index + m[0].length;
      // the runs it covers: the first keeps its look and becomes the symbol, the text around stays in its runs
      let at = 0, first = null;
      rs.forEach((r, i) => {
        const s0 = at, s1 = at + texts[i].length; at = s1;
        if (s1 <= from || s0 >= to) return;
        const t = kidsA(r, 't')[0], before = texts[i].slice(0, Math.max(0, from - s0)), after = texts[i].slice(Math.min(texts[i].length, to - s0));
        if (before) { const n = r.cloneNode(true); kidsA(n, 't')[0].textContent = before; r.parentNode.insertBefore(n, r); }
        if (after) { const n = r.cloneNode(true); kidsA(n, 't')[0].textContent = after; r.parentNode.insertBefore(n, r.nextSibling); }
        if (!first) { first = r; t.textContent = SG.arabesque.honorifics[k].ch; setSym(rPrOf(r), SG.arabesque.font); }
        else r.parentNode.removeChild(r);
      });
      count++;
    }
    return count;
  }
  // a run cut into pieces: [{ text, style|null }] → runs in its place (pieces with no style keep the run's own look)
  function splitRun(r, pieces) {
    const t = kidsA(r, 't')[0]; if (!t) return;
    if (pieces.length === 1) { if (pieces[0].style) styleRPr(rPrOf(r), pieces[0].style); return; }
    for (const p of pieces) {
      if (!p.text) continue;
      const n = r.cloneNode(true);
      kidsA(n, 't')[0].textContent = p.text;
      if (p.style) styleRPr(rPrOf(n), p.style);
      r.parentNode.insertBefore(n, r);
    }
    r.parentNode.removeChild(r);
  }
  // the Latin parts of a text, and in chemistry their subscripts and superscripts:
  // 1s², 2p⁶, 2px² (the electrons of a sub-level) and H₂O, CH₂O, (OH)₂, ₁H, ₁₁Na (an atom's count and its atomic number)
  // the elements by atomic number: a number before a symbol is its atomic number (₁₁Na, ₁H) only when it is that element's
  const ELEMENTS = ('H He Li Be B C N O F Ne Na Mg Al Si P S Cl Ar K Ca Sc Ti V Cr Mn Fe Co Ni Cu Zn Ga Ge As Se Br Kr Rb Sr Y Zr Nb Mo Tc Ru Rh Pd Ag Cd In Sn Sb Te I Xe ' +
    'Cs Ba La Ce Pr Nd Pm Sm Eu Gd Tb Dy Ho Er Tm Yb Lu Hf Ta W Re Os Ir Pt Au Hg Tl Pb Bi Po At Rn Fr Ra Ac Th Pa U Np Pu Am Cm Bk Cf Es Fm Md No Lr Rf Db Sg Bh Hs Mt Ds Rg Cn Nh Fl Mc Lv Ts Og').split(' ');
  function chemPieces(seg, base) {
    const out = [];
    const re = /(\d[spdf][xyz]?)(\d+)|([A-Z][a-z]?|\))(\d+)|(\d+)(?=[A-Z])/g;
    let at = 0, m;
    while ((m = re.exec(seg))) {
      if (m[1]) { out.push({ text: seg.slice(at, m.index) + m[1], style: base }, { text: m[2], style: Object.assign({}, base, { baseline: S.chemistry.sup }) }); }
      else if (m[3]) { out.push({ text: seg.slice(at, m.index) + m[3], style: base }, { text: m[4], style: Object.assign({}, base, { baseline: S.chemistry.sub }) }); }
      else if (+m[5] === ELEMENTS.indexOf(seg.slice(re.lastIndex).match(/^[A-Z][a-z]?/)[0]) + 1) { out.push({ text: seg.slice(at, m.index), style: base }, { text: m[5], style: Object.assign({}, base, { baseline: S.chemistry.sub }) }); }
      // a number before a symbol that is not its atomic number is a coefficient (2H₂O, 2Na): it stays on the line (Mac test 2026-12-22)
      else { re.lastIndex = m.index + m[5].length; continue; }
      at = re.lastIndex;
    }
    out.push({ text: seg.slice(at), style: base });
    return out.filter(p => p.text);
  }
  function latinPieces(text, style, chem) {
    const out = []; let at = 0, m;
    LAT.lastIndex = 0;
    while ((m = LAT.exec(text))) {
      if (m.index > at) out.push({ text: text.slice(at, m.index), style: null });
      if (chem) out.push(...chemPieces(m[0], style)); else out.push({ text: m[0], style });
      at = LAT.lastIndex;
    }
    if (at < text.length) out.push({ text: text.slice(at), style: null });
    return out;
  }
  // the text bodies of an object: a text box, the shapes of a group, the cells of a table
  const bodies = el => desc(el, 'p', 'txBody').concat(desc(el, 'a', 'txBody'));
  const paras = el => bodies(el).flatMap(b => kidsA(b, 'p'));
  const runsOf = p => kidsA(p, 'r');

  // one space between Arabic words and a formula / value: «عدد3» → «عدد 3», «H2Oفي» → «H2O في»
  function spaceAround(p) {
    const ts = runsOf(p).map(r => kidsA(r, 't')[0]).filter(Boolean);
    const LATC = new RegExp('[' + LAT_CH + ')\\]]'), LATO = new RegExp('[' + LAT_CH + '(\\[]');
    const arThenLat = new RegExp('(' + AR_LETTER.source + ')(' + LATO.source + ')', 'g');
    const latThenAr = new RegExp('(' + LATC.source + ')(' + AR_LETTER.source + ')', 'g');
    let n = 0;
    ts.forEach((t, k) => {
      const v = t.textContent.replace(arThenLat, '$1 $2').replace(latThenAr, '$1 $2');
      if (v !== t.textContent) { t.textContent = v; n++; }
      // across two runs
      const next = ts[k + 1];
      if (next && next.textContent && t.textContent) {
        const a = t.textContent.slice(-1), b = next.textContent[0];
        if ((AR_LETTER.test(a) && LATO.test(b)) || (LATC.test(a) && AR_LETTER.test(b))) { next.textContent = ' ' + next.textContent; n++; }
      }
    });
    return n;
  }

  // ---------- the operation on the selected objects (marked « #ursel» by the pane) ----------
  // returns { xml, count } or throws 'nosel'
  // a paragraph that is a question: a red Q bullet of its own, or the Q of its box's list style when it does not switch it off
  function isQuestionPara(el, p) {
    const pPr = kidsA(p, 'pPr')[0];
    const own = pPr && kidsA(pPr, 'buChar')[0];
    if (own) return own.getAttribute('char') === 'Q';
    if (pPr && kidsA(pPr, 'buNone').length) return false;
    const lvl1 = desc(el, 'a', 'lvl1pPr')[0], q = lvl1 && kidsA(lvl1, 'buChar')[0];
    return !!q && q.getAttribute('char') === 'Q';
  }
  // p.108–110 (Presentation20, Islamic): the explanation / evidence under an answer
  //  · its text starts where the answer's text starts, not at the Q: the box's right edge moves in by the question's
  //    bullet indent («يجب إزاحة نص الشرح أو الدليل الشرعي قليلًا إلى اليسار، بحيث يبدأ بمحاذاة بداية نص الإجابة»)
  //  · under a true/false or a multiple-choice question it stays in the no-answers copy («أسئلة الاختياري وأسئلة الصح
  //    والخطأ: يُحتفظ بالشروحات الإضافية والأدلة الشرعية»): it is not hidden with the solutions
  function evidenceFix(pkg, doc, sel) {
    const geo = el => U.geomOf(el, pkg);
    const all = topItems(doc).filter(e => !sel.includes(e) && desc(e, 'a', 't').some(t => t.textContent.trim()));
    const text = e => desc(e, 'a', 't').map(t => t.textContent).join('');
    const blue = e => desc(e, 'a', 'srgbClr').some(c => /^1F71D[CDE]$/i.test(c.getAttribute('val') || ''));
    for (const el of sel) {
      const g = geo(el); if (!g) continue;
      // the question: the nearest box above that is not an answer (blue) nor another evidence
      const above = all.map(e => ({ e, h: geo(e) })).filter(o => o.h && o.h.y + o.h.h <= g.y + 42520 && o.h.x < g.x + g.w && o.h.x + o.h.w > g.x
        && !blue(o.e) && !/^UULA:answer /.test((cnvOf(core(o.e)) || { getAttribute: () => '' }).getAttribute('name') || '')
        && !desc(o.e, 'a', 'rPr').some(r => r.getAttribute('i') === '1')).sort((a, b) => (b.h.y + b.h.h) - (a.h.y + a.h.h));
      const q = above[0]; if (!q) continue;
      const qt = text(q.e);
      if (/صح\s*(أم|أو|او)\s*خطأ/.test(qt) || /\(\s{2,}\)|\(\s*\t/.test(qt) || all.some(e => blue(e) && /^\s*(صح|خطأ|خطا)\s*$/.test(text(e)) && (h => h && h.y < q.h.y + q.h.h && h.y + h.h > q.h.y)(geo(e)))) {
        const n = cnvOf(core(el)); n.setAttribute('name', (n.getAttribute('name') || '').replace(/^UULA:answer /, ''));
      }
      const qp = paras(q.e).find(p => isQuestionPara(q.e, p));
      if (qp) {
        const pPr = kidsA(qp, 'pPr')[0], lvl1 = desc(q.e, 'a', 'lvl1pPr')[0];
        const marL = Math.abs(+((pPr && pPr.getAttribute('marL')) || (lvl1 && lvl1.getAttribute('marL')) || 180975));
        const right = q.h.x + q.h.w - marL;
        if (right - g.x > 914400) {
          const x = desc(core(el), 'a', 'xfrm')[0], ext = x && kidsA(x, 'ext')[0];
          if (ext) ext.setAttribute('cx', String(Math.round(right - g.x)));
        }
      }
    }
  }
  function apply(pkg, op, pin) {
    const doc = UR.parseXml(pkg.files.slide);
    const sel = topItems(doc).filter(el => { const n = cnvOf(core(el)); return n && / #ursel$/.test(n.getAttribute('name') || ''); });
    if (!sel.length) throw new Error('nosel');
    let count = 0;
    for (const el of sel) {
      // p.37: «الخيار الصحيح» on an O box with no text (a picture's choice): its bullet becomes the blue filled dot
      if (op === SG.choices.correct && !paras(el).some(p => desc(p, 'a', 't').some(x => x.textContent.trim()))) {
        const P = SG.choices.picCorrect;
        for (const p of paras(el)) {
          const pPr = kidsA(p, 'pPr')[0]; if (!pPr || !kidsA(pPr, 'buChar').length) continue;
          kidsA(pPr, 'buClrTx').concat(kidsA(pPr, 'buClr')).forEach(x => pPr.removeChild(x));
          pPr.insertBefore(U.frag(doc, '<a:buClr><a:srgbClr val="' + P.color + '"/></a:buClr>'), kidsA(pPr, 'buSzPct')[0] || kidsA(pPr, 'buFont')[0]);
          kidsA(pPr, 'buFont')[0].setAttribute('typeface', P.font);
          kidsA(pPr, 'buChar')[0].setAttribute('char', P.char);
          count++;
        }
        continue;
      }
      // «علامات « »» on a box whose hadith has no quotes yet: « at its start, » at its end (Zaher 2026-12-21)
      if (op.marks) {
        const ps = paras(el).filter(p => runsOf(p).some(r => ((kidsA(r, 't')[0] || {}).textContent || '').trim()));
        const all = ps.map(p => runsOf(p).map(r => (kidsA(r, 't')[0] || {}).textContent || '').join('')).join('');
        if (ps.length && !/[«»\u201C\u201D"]/.test(all)) {
          const rs0 = runsOf(ps[0]).filter(r => kidsA(r, 't')[0]), rs1 = runsOf(ps[ps.length - 1]).filter(r => kidsA(r, 't')[0]);
          const t0 = kidsA(rs0[0], 't')[0], t1 = kidsA(rs1[rs1.length - 1], 't')[0];
          t0.textContent = '«' + t0.textContent.replace(/^\s+/, ''); t1.textContent = t1.textContent.replace(/\s+$/, '') + '»';
        }
      }
      for (const p of paras(el)) {
        // the paragraph: alignment, direction, line spacing
        // p.98 (Presentation18): «أمّا نصوص الأسئلة، فيجب الإبقاء على تباعد الأسطر فيها بقيمة 1، حتى في حال احتوائها على
        // حركات التشكيل»: a question paragraph (its own Q bullet, or the box's Q not switched off) keeps its spacing
        if (op.skipQuestion && isQuestionPara(el, p)) continue;
        if (op.algn || op.rtl != null || op.lnSpc) {
          let pPr = kidsA(p, 'pPr')[0];
          if (!pPr) { pPr = mk(doc, 'pPr'); p.insertBefore(pPr, p.firstChild); }
          if (op.algn) pPr.setAttribute('algn', op.algn);
          if (op.rtl != null) pPr.setAttribute('rtl', op.rtl ? '1' : '0');
          if (op.lnSpc) {
            kidsA(pPr, 'lnSpc').forEach(x => pPr.removeChild(x));
            const ls = mk(doc, 'lnSpc'), pc = mk(doc, 'spcPct'); pc.setAttribute('val', String(op.lnSpc)); ls.appendChild(pc);
            pPr.insertBefore(ls, pPr.firstChild);
          }
          count++;
        }
        if (op.space) count += spaceAround(p) || 0;
        if (op.brackets) { count += bracketVerse(p); continue; }
        if (op.honorifics) { count += honorPara(p); continue; }
        // the hadith quotes typed as " " or “ ” become « » (p.26): opening first, in the order of the text
        if (op.marks) {
          let open = true;
          for (const r of runsOf(p)) {
            const t = kidsA(r, 't')[0]; if (!t) continue;
            const v = t.textContent.replace(/[\u201C\u201D"]/g, c => { const o = c === '\u201C' || (c === '"' && open); open = !o; return o ? '«' : '»'; });
            if (v !== t.textContent) t.textContent = v;
          }
        }
        // the answer blank: are there brackets in the paragraph? (and how deep the run is in them)
        const brackets = op.blank && /\([\t \u00A0.\u2026_]*\)/.test(runsOf(p).map(r => (kidsA(r, 't')[0] || {}).textContent || '').join(''));
        let depth = 0;
        for (const r of runsOf(p)) {
          const t = kidsA(r, 't')[0]; if (!t) continue;
          let text = t.textContent;
          if (op.digits) { const v = op.digits === 'ar' ? toAr(text) : toEn(text); if (v !== text) { t.textContent = v; count++; } continue; }
          if (op.checks && /[\u221A\u2713\u2714\u2717\u2718\u00D7\u2715]/.test(text)) {
            // p.38: √ ✓ ✔ → the guide's ✓ (Wingdings U+F0FC), ✗ ✘ × ✕ → X; both bold blue, never underlined
            const C = SG.answerLine.check, st = { color: SG.color.answer, b: true, u: 'none' };
            splitRun(r, text.split(/([\u221A\u2713\u2714\u2717\u2718\u00D7\u2715])/).filter(x => x).map(x => /^[\u221A\u2713\u2714]$/.test(x) ? { text: C.char, style: Object.assign({ sym: C.font }, st) } : /^[\u2717\u2718\u00D7\u2715]$/.test(x) ? { text: 'X', style: st } : { text: x, style: null }));
            count++; continue;
          }
          if (op.blank && new RegExp('[' + SG.answerLine.wrongChecks + ']').test(text)) {
            // p.38: √ and ✓ become the guide's mark (Wingdings U+F0FC), not underlined
            const one = new RegExp('^[' + SG.answerLine.wrongChecks + ']$'), C = SG.answerLine.check;
            splitRun(r, text.split(new RegExp('([' + SG.answerLine.wrongChecks + '])')).filter(x => x).map(x => one.test(x) ? { text: C.char, style: { sym: C.font } } : { text: x, style: null }));
            count++; continue;
          }
          if (op.blank) {
            // a blank written with dots «.........» or «……» (or underscores): as many spaces, then underlined like any
            // blank (Design test 2026-12-22: the dots were left as they were)
            const undotted = text.replace(/[.\u2026_]{3,}|\u2026+/g, m => '\u00A0'.repeat(Math.max(3, [...m].reduce((a, c) => a + (c === '\u2026' ? 3 : 1), 0))));
            if (undotted !== text) { t.textContent = undotted; text = undotted; }
            // p.37–38: the blank where the answer goes is underlined: between the brackets when the question has
            // them («صح وخطأ»، «اكتب المصطلح»), else the blank itself (tabs or long spaces, «أكمل»)
            const isBlank = x => /^[\t \u00A0]+$/.test(x) && (/\t/.test(x) || x.length >= 3);
            const parts = text.split(/([()]|(?:\t|[ \u00A0]{3,})[\t \u00A0]*)/).filter(x => x !== '');
            const out = parts.map(x => {
              if (x === '(') depth++; else if (x === ')') depth = Math.max(0, depth - 1);
              const on = isBlank(x) && (!brackets || depth > 0);
              return { text: x, style: on ? { u: 'sng', color: SG.answerLine.color } : null };
            });
            if (!out.some(x => x.style)) continue;
            // the pieces with the same look go back together
            const merged = [];
            for (const x of out) { const l = merged[merged.length - 1]; if (l && !!l.style === !!x.style) l.text += x.text; else merged.push(Object.assign({}, x)); }
            splitRun(r, merged); count++; continue;
          }
          if (op.marks) {
            const re = new RegExp('[' + SG.hadithMarks.chars + ']', 'g'); if (!re.test(text)) continue;
            const out = []; let at = 0, m; re.lastIndex = 0;
            while ((m = re.exec(text))) { if (m.index > at) out.push({ text: text.slice(at, m.index), style: null }); out.push({ text: m[0], style: { font: SG.hadithMarks.font } }); at = re.lastIndex; }
            if (at < text.length) out.push({ text: text.slice(at), style: null });
            splitRun(r, out); count++; continue;
          }
          const style = { color: op.color, b: op.b, i: op.i, sz: op.sz, font: op.font };
          if (!['color', 'b', 'i', 'sz', 'font'].some(k => op[k] != null)) continue;
          if (op.only === 'latin') {
            const pieces = latinPieces(text, style, !!op.chem);
            if (pieces.some(x => x.style)) { splitRun(r, pieces); count++; }
          } else { styleRPr(rPrOf(r), style); count++; }
        }
        // the equations: digits follow the choice too (their style stays the equation's own)
        if (op.digits) for (const mt of desc(p, 'm', 't')) { const v = op.digits === 'ar' ? toAr(mt.textContent) : toEn(mt.textContent); if (v !== mt.textContent) { mt.textContent = v; count++; } }
      }
      // a role the spacing reads (not hidden with the solutions): «UULA:topic», «UULA:examq»
      if (op.tag && !pin) {
        const n = cnvOf(core(el));
        const base = (n.getAttribute('name') || '').replace(/ #ursel$/, '').replace(/^UULA:[a-z]+\s*/, '');
        n.setAttribute('name', 'UULA:' + op.tag + ' ' + base + ' #ursel'); count++;
      }
      // hidden with the solutions: the name keeps the choice (as «حل السؤال» does)
      if (pin) {
        const n = cnvOf(core(el));
        const base = (n.getAttribute('name') || '').replace(/ #ursel$/, '').replace(/^UULA:[a-z]+\s*/, '');
        n.setAttribute('name', 'UULA:' + pin + ' ' + base + ' #ursel');
      }
    }
    // p.129: «لا تُغني هذه العبارات عن استخدام رمز السؤال Q»: the first paragraph of each selected box takes the red Q
    // p.131–133 (Science, op.q 'sci'): «استكشف» always takes Q; «الملاحظة» / «الاستنتاج» only when a table comes right
    // under it (with questions or a red subtitle under it, the Q goes on each question instead); «نشاط:» never
    const all = op.q === 'sci' ? topItems(doc).map(el => ({ el, c: core(el), g: U.geomOf(el, pkg) })).filter(t => t.g) : null;
    const sciQ = el => {
      const p = paras(el).find(x => desc(x, 'a', 't').some(t => t.textContent.trim()));
      const t = p ? desc(p, 'a', 't').map(x => x.textContent).join('').trim() : '';
      if (/^استكشف/.test(t)) return true;
      if (!/^(الملاحظة|الملاحظات|الاستنتاج)/.test(t)) return false;
      const me = all.find(x => x.el === el); if (!me) return false;
      const under = all.filter(x => x.el !== el && x.g.y >= me.g.y + me.g.h - 2 * 12700).sort((a, b) => a.g.y - b.g.y)[0];
      return !!(under && under.c.localName === 'graphicFrame' && desc(under.c, 'a', 'tbl').length && under.g.y - (me.g.y + me.g.h) < 4 * UR.ROW);
    };
    if (op.q) for (const el of sel) {
      if (op.q === 'sci' && !sciQ(el)) continue;
      const p = paras(el).find(x => desc(x, 'a', 't').some(t => t.textContent.trim())); if (!p) continue;
      let pPr = kidsA(p, 'pPr')[0];
      if (!pPr) { pPr = mk(doc, 'pPr'); p.insertBefore(pPr, p.firstChild); }
      if (kidsA(pPr, 'buChar').some(b => b.getAttribute('char') === 'Q')) continue;
      [...pPr.children].filter(x => /^bu/.test(x.localName)).forEach(x => pPr.removeChild(x));
      pPr.setAttribute('marL', '180975'); pPr.setAttribute('indent', '-180975');
      const after = [...pPr.children].find(x => ['tabLst', 'defRPr', 'extLst'].includes(x.localName)) || null;
      for (const x of ['<a:buClr><a:srgbClr val="FF0000"/></a:buClr>', '<a:buSzPct val="100000"/>', '<a:buFont typeface="UULA Sans Black" panose="00000300000000000000" pitchFamily="2" charset="-78"/>', '<a:buChar char="Q"/>'])
        pPr.insertBefore(U.frag(doc, x), after);
      count++;
    }
    // p.118: «غير مائلة Not Italic»: every math run of the selected boxes takes the plain style (m:sty p)
    if (op.upright) for (const el of sel) for (const r of desc(el, 'm', 'r')) {
      const M = NS.m; let rp = [...r.children].find(x => x.localName === 'rPr' && x.namespaceURI === M);
      if (!rp) { rp = doc.createElementNS(M, 'm:rPr'); r.insertBefore(rp, r.firstChild); }
      [...rp.children].filter(x => x.localName === 'sty' || x.localName === 'scr').forEach(x => rp.removeChild(x));
      const st = doc.createElementNS(M, 'm:sty'); st.setAttributeNS(M, 'm:val', 'p'); rp.appendChild(st); count++;
      // PowerPoint keeps a typed letter as its italic math character (𝑥 U+1D465) and the run as i="1": both go plain, or
      // the letter stays slanted whatever the style says (Design test 2026-12-22)
      for (const ar of [...r.children].filter(x => x.localName === 'rPr' && x.namespaceURI === NS.a)) ar.setAttribute('i', '0');
      for (const t of [...r.children].filter(x => x.localName === 't')) t.textContent = [...t.textContent].map(ch => {
        const c = ch.codePointAt(0);
        if (c === 0x210E) return 'h';
        if (c >= 0x1D434 && c <= 0x1D44D) return String.fromCharCode(65 + c - 0x1D434);
        if (c >= 0x1D44E && c <= 0x1D467) return String.fromCharCode(97 + c - 0x1D44E);
        return ch;
      }).join('');
    }
    if (op.verse) count += verseBox(pkg, doc, sel);
    if (op.evidenceOf) evidenceFix(pkg, doc, sel);
    // p.39: the answer box lies in front of its question (Bring to Front): a box with blue text over a selected question
    if (op.blank) {
      const geo = el => U.geomOf(el, pkg), tree = U.spTreeOf(doc);
      const blue = el => { const rs = desc(el, 'a', 'r'); const b = rs.filter(r => desc(r, 'a', 'srgbClr').some(c => /^1F71D[CDE]$/i.test(c.getAttribute('val') || ''))); return rs.length && b.length * 2 >= rs.length; };
      for (const el of topItems(doc).filter(e => blue(e) && !sel.includes(e))) {
        const g = geo(el); if (!g) continue;
        if (sel.some(q => { const h = geo(q); return h && g.x < h.x + h.w && g.x + g.w > h.x && g.y < h.y + h.h && g.y + g.h > h.y; })) tree.appendChild(el);
      }
    }
    return { xml: UR.serialize(doc), count };
  }
  // SG 4.4 p.25 (خط المصحف): a verse inside the green box («نص مقتطف»): line spacing 1.5 when it runs over two lines or
  // more (one line may stay at 1), its box on the top edge of the green box and its text right by the green book.
  // Outside the green box the spacing of the text it is in stays as it is (never raised to 1.5).
  function verseBox(pkg, doc, sel) {
    const Q = SG.quran, all = topItems(doc).map(el => ({ el, c: core(el), g: U.geomOf(el, pkg) })).filter(t => t.g);
    const green = all.filter(t => t.c.localName === 'sp' && desc(t.c, 'a', 'srgbClr').slice(0, 2).some(x => /^(E1EFD8|E2F0D9)$/i.test(x.getAttribute('val'))) && t.g.w > pkg.slideW * 0.5 && !desc(t.c, 'a', 't').some(x => x.textContent.trim()));
    let n = 0;
    for (const el of sel) {
      const g = U.geomOf(el, pkg); if (!g) continue;
      const cy = g.y + g.h / 2, cx = g.x + g.w / 2;
      const box = green.find(t => t.el !== el && cy > t.g.y && cy < t.g.y + t.g.h && cx > t.g.x && cx < t.g.x + t.g.w);
      if (!box) continue;
      // two lines or more: more than one paragraph with text, or a box taller than one line of 13pt
      const ps = paras(el).filter(p => desc(p, 'a', 't').some(x => x.textContent.trim()));
      const multi = ps.length > 1 || g.h > Q.sz / 100 * UR.PT * 1.2 * 1.6;
      for (const p of paras(el)) {
        let pPr = kidsA(p, 'pPr')[0];
        if (!pPr) { pPr = mk(doc, 'pPr'); p.insertBefore(pPr, p.firstChild); }
        kidsA(pPr, 'lnSpc').forEach(x => pPr.removeChild(x));
        const ls = mk(doc, 'lnSpc'), pc = mk(doc, 'spcPct'); pc.setAttribute('val', String(multi ? Q.lnSpcBox : Q.lnSpc)); ls.appendChild(pc);
        pPr.insertBefore(ls, pPr.firstChild);
      }
      if (multi) {
        // p.25 (outside the slide): the text box on the top edge of the green box, its text starting by the book
        const off = kid(U.xfrmOf(core(el)), 'off', 'a'), ext = kid(U.xfrmOf(core(el)), 'ext', 'a');
        off.setAttribute('y', String(Math.round(box.g.y)));
        const icon = all.find(t => t.c.localName === 'pic' && t.g.w < 30 * UR.PT && t.g.y >= box.g.y - UR.PT && t.g.y < box.g.y + box.g.h / 2 && t.g.x > g.x);
        if (icon) { const right = icon.g.x - Q.iconGap; if (right > g.x + 40 * UR.PT) ext.setAttribute('cx', String(Math.round(right - g.x))); }
      }
      n++;
    }
    return n;
  }

  // the line between the essay outline and the essay (English, p.106): one row under the selection,
  // or under the last object of the page; from margin to margin
  function addLine(pkg, line) {
    const doc = UR.parseXml(pkg.files.slide);
    const W = pkg.slideW, H = pkg.slideH, ROW = UR.ROW, M = UR.M;
    const items = topItems(doc).map(el => ({ el, n: cnvOf(core(el)), g: U.geomOf(el, pkg) })).filter(t => t.g && t.n);
    const content = items.filter(t => !/^UULA (Footer|Watermark)|^CustomPageNumber_/.test(t.n.getAttribute('name') || '') && t.g.y < H - SG.grid.footer);
    const sel = content.filter(t => / #ursel$/.test(t.n.getAttribute('name') || ''));
    const from = sel.length ? sel : content;
    const bottom = from.length ? Math.max(...from.map(t => t.g.y + t.g.h)) : UR.Y0;
    const y = Math.round(UR.snapUp(bottom) + ROW);
    const id = U.maxId(doc) + 1;
    const xml = '<p:cxnSp xmlns:p="' + NS.p + '" xmlns:a="' + NS.a + '"><p:nvCxnSpPr><p:cNvPr id="' + id + '" name="UULA Writing Divider"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>'
      + '<p:spPr><a:xfrm><a:off x="' + Math.round(M) + '" y="' + y + '"/><a:ext cx="' + Math.round(W - 2 * M) + '" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
      + '<a:ln w="' + line.w + '"><a:solidFill><a:srgbClr val="' + line.color + '"/></a:solidFill></a:ln></p:spPr></p:cxnSp>';
    const el = U.frag(doc, xml);
    U.spTreeOf(doc).appendChild(el);
    return { xml: UR.serialize(doc), y };
  }

  // ---------- multiple choice with the O bullet (p.33–36, every subject) ----------
  // The selected options (one box each, or one box with one option per paragraph) become one box per option,
  // in a row (equal slots of the content block, from the reading side) or in a column (the whole block, one under
  // the other), from the top of the first option. A letter or number written before an option goes.
  const LABEL = /^\s*(?:[ⓐ-ⓩⒶ-Ⓩ]|[(]?[a-hA-Hأبجدهـوز][).\-]|[(]?\d{1,2}[).\-])\s*/;
  function options(pkg, layout, bullet) {
    if (layout === 'pics') return picOptions(pkg);
    const doc = UR.parseXml(pkg.files.slide);
    const C = SG.choices, W = pkg.slideW, M = UR.M, ROW = UR.ROW;
    const top = topItems(doc).map(el => ({ el, c: core(el), n: cnvOf(core(el)), g: U.geomOf(el, pkg) }));
    const sel = top.filter(t => t.n && / #ursel$/.test(t.n.getAttribute('name') || '') && t.g && paras(t.el).some(p => desc(p, 'a', 't').concat(desc(p, 'm', 't')).some(x => x.textContent.trim())));
    if (!sel.length) throw new Error('nosel');
    const textOfP = p => desc(p, 'a', 't').concat(desc(p, 'm', 't')).map(x => x.textContent).join('').trim();
    const rtl = sel.some(t => AR_LETTER.test(paras(t.el).map(textOfP).join('')));
    // reading order: lines top to bottom, and in a line from the reading side
    sel.sort((a, b) => Math.abs(a.g.y - b.g.y) > ROW / 2 ? a.g.y - b.g.y : rtl ? b.g.x - a.g.x : a.g.x - b.g.x);
    const y0 = Math.min(...sel.map(t => t.g.y));
    // one element per option: a box with several options is cut into copies, each keeping one paragraph
    let id = U.maxId(doc);
    const opts = [];
    for (const t of sel) {
      const ps = paras(t.el), withText = ps.map((p, k) => textOfP(p) ? k : -1).filter(k => k >= 0);
      const first = kidsA(desc(t.el, 'p', 'txBody')[0] || t.el, 'p');
      if (withText.length <= 1 || !first.length) { opts.push(t.el); continue; }
      const nPerBody = first.length;
      for (const k of withText.filter(k => k < nPerBody)) {
        const el = t.el.cloneNode(true);
        for (const body of bodies(el)) kidsA(body, 'p').forEach((p, j) => { if (j !== k) body.removeChild(p); });
        id++; desc(el, 'p', 'cNvPr').forEach(n => n.setAttribute('id', String(id)));
        t.el.parentNode.insertBefore(el, t.el);
        opts.push(el);
      }
      t.el.parentNode.removeChild(t.el);
    }
    const n = opts.length;
    const block = W - 2 * M;
    let slotW = layout === 'row' ? block / n : block;
    // p.35–36: a row of 2, 3 or 4 answers sits on the guide lines of the «Multiple Choice» slides (from under the
    // question's text, the last one to the margin); other counts: equal slots of the content block
    const k0 = W / 6858000, use = layout === 'row' && C.use[n];
    const slot = k => {
      if (!use) return { x: rtl ? M + block - (k + 1) * slotW : M + k * slotW, w: slotW };
      const r = C.guides[use[k]] * k0, l = k + 1 < n ? C.guides[use[k + 1]] * k0 : M;
      return { x: rtl ? l : W - r, w: r - l };
    };
    let y = y0;
    opts.forEach((el, k) => {
      // the paragraph: hanging O bullet in the text's colour, from the reading side, line spacing 1
      for (const p of paras(el)) {
        kidsA(p, 'pPr').forEach(x => p.removeChild(x));
        const pPr = mk(doc, 'pPr');
        pPr.setAttribute('marL', String(C.marL)); pPr.setAttribute('indent', String(C.indent));
        pPr.setAttribute('algn', rtl ? 'r' : 'l'); pPr.setAttribute('rtl', rtl ? '1' : '0');
        pPr.appendChild(U.frag(doc, '<a:lnSpc><a:spcPct val="100000"/></a:lnSpc>'));
        pPr.appendChild(U.frag(doc, '<a:spcBef><a:spcPts val="0"/></a:spcBef>'));
        pPr.appendChild(U.frag(doc, '<a:spcAft><a:spcPts val="0"/></a:spcAft>'));
        pPr.appendChild(mk(doc, 'buClrTx'));
        pPr.appendChild(U.frag(doc, '<a:buSzPct val="100000"/>'));
        // the square ▪ of the booklet's points (Wingdings §, p.22), or the O of the options (p.33)
        const B = bullet === 'dot' ? { font: 'Wingdings" pitchFamily="2" charset="2', char: '§' } : C.bullet;
        if (bullet === 'circle') { pPr.setAttribute('marL', '0'); pPr.setAttribute('indent', '0'); pPr.appendChild(mk(doc, 'buNone')); }   // the letter is in its own circle (p.138)
        else {
          pPr.appendChild(U.frag(doc, '<a:buFont typeface="' + B.font + '"/>'));
          pPr.appendChild(U.frag(doc, '<a:buChar char="' + B.char + '"/>'));
        }
        p.insertBefore(pPr, p.firstChild);
        const t0 = desc(p, 'a', 't').find(x => x.textContent.trim());
        if (t0 && LABEL.test(t0.textContent)) t0.textContent = t0.textContent.replace(LABEL, '');
      }
      // the box: no insets, grows with its text
      for (const body of desc(el, 'p', 'txBody')) {
        const bp = kidsA(body, 'bodyPr')[0]; if (!bp) continue;
        ['lIns', 'tIns', 'rIns', 'bIns'].forEach(a => bp.setAttribute(a, '0'));
        bp.setAttribute('wrap', 'square'); bp.setAttribute('rtlCol', '0');
        [...bp.children].filter(x => /Autofit$|AutoFit$/.test(x.localName)).forEach(x => bp.removeChild(x));
        bp.appendChild(mk(doc, 'spAutoFit'));
      }
      const sl = layout === 'row' ? slot(k) : { x: M, w: block };
      let x = sl.x;
      slotW = sl.w;
      // p.138 (KSA): the circle at the slot's reading side, the text after it
      const K = SG.ksa.circle, circ = bullet === 'circle';
      if (circ) { slotW -= K.d + K.gap; if (!rtl) x += K.d + K.gap; }
      const c = core(el);
      const h = Math.max(C.lineH, Math.round(U.estimateText(c, slotW)));
      for (const xf of desc(el, 'a', 'xfrm').filter(xf => !/chOff/.test([...xf.children].map(z => z.localName).join()))) {
        const off = kidsA(xf, 'off')[0], ext = kidsA(xf, 'ext')[0]; if (!off || !ext) continue;
        off.setAttribute('x', String(Math.round(x))); off.setAttribute('y', String(Math.round(layout === 'row' ? y0 : y)));
        ext.setAttribute('cx', String(Math.round(slotW))); ext.setAttribute('cy', String(h));
      }
      if (circ) {
        const cy = Math.round((layout === 'row' ? y0 : y) + K.dy), cx = Math.round(rtl ? x + slotW + K.gap : sl.x);
        const letter = (rtl ? SG.ksa.letters : 'abcd')[k] || String(k + 1);
        id++;
        el.parentNode.insertBefore(U.frag(doc, '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="UULA Choice Circle ' + (k + 1) + ' #ursel"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
          + '<p:spPr><a:xfrm><a:off x="' + cx + '" y="' + cy + '"/><a:ext cx="' + K.d + '" cy="' + K.d + '"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:noFill/>'
          + '<a:ln w="' + K.w + '"><a:solidFill><a:srgbClr val="' + K.line + '"/></a:solidFill></a:ln></p:spPr>'
          + '<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="' + K.bIns + '" rtlCol="1" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"><a:lnSpc><a:spcPts val="' + K.lnSpc + '"/></a:lnSpc><a:spcBef><a:spcPts val="' + K.spcBef + '"/></a:spcBef></a:pPr>'
          + '<a:r><a:rPr lang="ar-KW" sz="' + K.sz + '" dirty="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="UULA Sans"/><a:cs typeface="UULA Sans"/></a:rPr><a:t>' + letter + '</a:t></a:r></a:p></p:txBody></p:sp>'), el.nextSibling);
      }
      if (layout !== 'row') y += Math.ceil(h / ROW - 0.25) * ROW;
      desc(el, 'p', 'cNvPr').forEach(nv => nv.setAttribute('name', 'UULA Choice ' + (k + 1) + ' #ursel'));
    });
    return { xml: UR.serialize(doc), count: n };
  }

  // ---------- a follow-up question inside an answer (p.44, every subject) ----------
  // The first paragraph is the main answer (bold blue, blue ▪); each next one a follow-up: red Q, its words up to
  // «:» (or «؟») bold red, the rest its answer in regular blue. The box is a solution (hidden with the solutions).
  function followUp(pkg) {
    const doc = UR.parseXml(pkg.files.slide), F = SG.followUp;
    const sel = topItems(doc).filter(el => { const n = cnvOf(core(el)); return n && / #ursel$/.test(n.getAttribute('name') || ''); });
    if (!sel.length) throw new Error('nosel');
    let count = 0;
    const txt = r => (kidsA(r, 't')[0] || {}).textContent || '';
    for (const el of sel) {
      const ps = paras(el).filter(p => runsOf(p).some(r => txt(r).trim()));
      if (!ps.length) continue;
      ps.forEach((p, k) => {
        let pPr = kidsA(p, 'pPr')[0];
        if (!pPr) { pPr = mk(doc, 'pPr'); p.insertBefore(pPr, p.firstChild); }
        [...pPr.children].filter(x => /^bu/.test(x.localName)).forEach(x => pPr.removeChild(x));
        pPr.setAttribute('marL', String(F.marL)); pPr.setAttribute('indent', String(F.indent));
        const B = k === 0 ? F.dot : F.q, col = k === 0 ? F.blue : F.red;
        const tail = kidsA(pPr, 'tabLst')[0] || kidsA(pPr, 'defRPr')[0] || null;
        [U.frag(doc, '<a:buClr><a:srgbClr val="' + col + '"/></a:buClr>'), U.frag(doc, '<a:buSzPct val="100000"/>'),
          U.frag(doc, '<a:buFont typeface="' + B.font + '"' + (k === 0 ? ' pitchFamily="2" charset="2"' : '') + '/>'), U.frag(doc, '<a:buChar char="' + B.char + '"/>')]
          .forEach(x => pPr.insertBefore(x, tail));
        if (k === 0) { for (const r of runsOf(p)) styleRPr(rPrOf(r), { color: F.blue, b: true }); return; }
        // the follow-up's words, up to the first «:» or «؟»: bold red; after it: regular blue
        let head = true;
        for (const r of runsOf(p)) {
          const t = txt(r);
          if (!head) { styleRPr(rPrOf(r), { color: F.blue, b: false }); continue; }
          const m = t.match(/[:：؟?]/);
          if (!m) { styleRPr(rPrOf(r), { color: F.red, b: true }); continue; }
          head = false;
          const cut = m.index + 1;
          splitRun(r, [{ text: t.slice(0, cut), style: { color: F.red, b: true } }, { text: t.slice(cut), style: { color: F.blue, b: false } }].filter(x => x.text));
        }
      });
      const n = cnvOf(core(el));
      const base = (n.getAttribute('name') || '').replace(/ #ursel$/, '').replace(/^UULA:[a-z]+\s*/, '');
      n.setAttribute('name', 'UULA:answer ' + base + ' #ursel');
      count++;
    }
    return { xml: UR.serialize(doc), count };
  }

  // ---------- the two halves of a verse in two columns (p.50, Arabic) ----------
  // Each paragraph «first half <tabs / 3+ spaces / …> second half»: one tab between them, a tab stop where the second
  // column starts, and the box on the template's columns (from the right column's edge to the left one's).
  function poemCols(pkg) {
    const doc = UR.parseXml(pkg.files.slide), P = SG.poetry, k0 = pkg.slideW / 6858000;
    const sel = topItems(doc).filter(el => { const n = cnvOf(core(el)); return n && / #ursel$/.test(n.getAttribute('name') || ''); });
    if (!sel.length) throw new Error('nosel');
    const SEP = /[\t]+[\t \u00A0]*|[ \u00A0]{3,}[\t \u00A0]*|\s*(?:\.{3,}|…)\s*/;
    let count = 0;
    for (const el of sel) {
      let any = false;
      // each half on its own line (Design test 2026-12-22: «لا يوجد ما يعتبر شطري البيت»): with no separator in any
      // line and an even number of lines, every two lines are one verse, joined by a tab
      const lines = paras(el).filter(p => runsOf(p).some(r => (kidsA(r, 't')[0] || {}).textContent));
      const textP = p => runsOf(p).map(r => (kidsA(r, 't')[0] || {}).textContent || '').join('');
      if (lines.length >= 2 && lines.length % 2 === 0 && !lines.some(p => SEP.test(textP(p).trim()))) {
        for (let k = 0; k < lines.length; k += 2) {
          const a = lines[k], b = lines[k + 1], last = runsOf(a).filter(r => kidsA(r, 't')[0]).pop();
          kidsA(last, 't')[0].textContent = kidsA(last, 't')[0].textContent.replace(/\s+$/, '') + '\t';
          const end = kidsA(a, 'endParaRPr')[0] || null;
          for (const r of [...b.children].filter(x => x.localName === 'r' || x.localName === 'br' || x.localName === 'fld')) a.insertBefore(r, end);
          b.parentNode.removeChild(b);
        }
      }
      for (const p of paras(el)) {
        const rs = runsOf(p).filter(r => kidsA(r, 't')[0]);
        let cut = false;
        for (const r of rs) {
          const t = kidsA(r, 't')[0];
          if (cut) { if (/^[\t \u00A0]*$/.test(t.textContent)) { t.textContent = ''; continue; } t.textContent = t.textContent.replace(/^[\t \u00A0]+/, ''); break; }
          const m = t.textContent.match(SEP);
          if (!m || !t.textContent.slice(0, m.index).trim() && r === rs[0]) continue;
          t.textContent = t.textContent.slice(0, m.index).replace(/\s+$/, '') + '\t' + t.textContent.slice(m.index + m[0].length);
          cut = true;
          if (t.textContent.endsWith('\t')) continue; else break;
        }
        if (!cut) continue;
        let pPr = kidsA(p, 'pPr')[0];
        if (!pPr) { pPr = mk(doc, 'pPr'); p.insertBefore(pPr, p.firstChild); }
        // hanging indent at the second column: a long second half wraps under itself, not under the first half
        // (Design re-test 2026-12-22)
        const col2 = Math.round((P.right - P.half2) * k0);
        pPr.setAttribute('marL', String(col2)); pPr.setAttribute('indent', String(-col2)); pPr.setAttribute('algn', 'r'); pPr.setAttribute('rtl', '1');
        kidsA(pPr, 'tabLst').forEach(x => pPr.removeChild(x));
        // algn="r": in an RTL paragraph PowerPoint for Mac starts the second half AT the stop (with "l" it ended there, so
        // normal-length halves stuck together; Design test 2026-12-22, tried on Mac)
        const tl = U.frag(doc, '<a:tabLst><a:tab pos="' + col2 + '" algn="r"/></a:tabLst>');
        const after = [...pPr.children].find(x => x.localName === 'defRPr' || x.localName === 'extLst') || null;
        pPr.insertBefore(tl, after);
        any = true;
      }
      if (!any) continue;
      count++;
      for (const xf of desc(el, 'a', 'xfrm').slice(0, 1)) {
        const off = kidsA(xf, 'off')[0], ext = kidsA(xf, 'ext')[0];
        off.setAttribute('x', String(Math.round(P.left * k0))); ext.setAttribute('cx', String(Math.round((P.right - P.left) * k0)));
      }
    }
    return { xml: UR.serialize(doc), count };
  }

  // ---------- choices that are pictures (p.37, every subject) ----------
  // Two or more pictures side by side: an empty box with the O bullet centred under each, one row under the lowest
  // one. One picture (several graphs in one image): four O boxes evenly under it. The correct one is marked after
  // with «الخيار الصحيح» (a blue filled dot, SG.choices.picCorrect).
  function picOptions(pkg) {
    const doc = UR.parseXml(pkg.files.slide);
    const C = SG.choices, G = SG.spacing.row;
    const sel = topItems(doc).map(el => ({ el, c: core(el), n: cnvOf(core(el)), g: U.geomOf(el, pkg) }))
      .filter(t => t.n && t.g && / #ursel$/.test(t.n.getAttribute('name') || '') && (t.c.localName === 'pic' || t.c.localName === 'grpSp' || t.c.localName === 'graphicFrame'));
    if (!sel.length) throw new Error('nosel');
    const bottom = Math.max(...sel.map(t => t.g.y + t.g.h)), y = Math.round(bottom + G);
    // the centres, from the right (Arabic) — the bullets are only marks, so the reading side does not change them
    let cx;
    if (sel.length === 1) { const g = sel[0].g; cx = [0, 1, 2, 3].map(k => g.x + g.w * (2 * k + 1) / 8); }
    else cx = sel.map(t => t.g.x + t.g.w / 2);
    cx.sort((a, b) => b - a);
    const bw = 469992, tree = U.spTreeOf(doc);
    let id = U.maxId(doc);
    cx.forEach((c, k) => {
      id++;
      const xml = '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="UULA Choice ' + (k + 1) + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(c - bw / 2) + '" y="' + y + '"/><a:ext cx="' + bw + '" cy="' + C.lineH + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
        + '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:pPr marL="' + C.marL + '" indent="' + C.indent + '" algn="ctr" rtl="1"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft><a:buClrTx/><a:buSzPct val="100000"/><a:buFont typeface="' + C.bullet.font + '"/><a:buChar char="' + C.bullet.char + '"/></a:pPr>'
        + '<a:r><a:rPr lang="ar-SA" sz="1100" dirty="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="UULA Sans"/><a:cs typeface="UULA Sans"/></a:rPr><a:t> </a:t></a:r></a:p></p:txBody></p:sp>';
      tree.appendChild(U.frag(doc, xml));
    });
    return { xml: UR.serialize(doc), count: cx.length };
  }

  // the line under the answer (p.37–38, every subject): in the selected question, the blank (tabs or long spaces,
  // in brackets or after the sentence) is underlined; the answer box stays on top of it
  // p.42 (every subject) and p.108 (Islamic): a main answer bold blue, its explanation or evidence black italic under
  // it, from the start of the answer's text; p.38: ✓ and X only, never √, and no line under them
  const ANSWERS = [
    { id: 'iAnswer', ar: 'إجابة أساسية', en: 'Main answer', sign: 'ج', op: S.islamic.mainAnswer, pin: 'answer', tip: ['● ← الإجابة الأساسية أزرق عريض · ص42، ص108', '● → the main answer bold blue · p.42, p.108'] },
    { id: 'iEvidence', ar: 'شرح ودليل', en: 'Evidence', sign: 'د', op: S.islamic.evidence, pin: 'answer', tip: ['● ← الشرح أو الدليل أسود مائل تحت الإجابة، من بداية نصها · ص42، ص108–110', '● → the explanation black italic under the answer, from its text\'s start · p.42, p.108–110'] },
    { id: 'qMarks', ar: 'صح ✓ وخطأ X', en: 'Marks ✓ X', sign: '✓', op: { checks: true }, symbols: 'marks',
      tip: ['● √ ✔ ✗ × ← رمز الدليل ✓ و X أزرق عريض · ○ أو مؤشر ← قائمة ✓ / X · ص38', '● √ ✔ ✗ × → the guide\'s ✓ and X, bold blue · ○ or a caret → the ✓ / X list · p.38'] }
  ];
  const BLANK = { id: 'qBlank', ar: 'خط الإجابة', en: 'Answer line', sign: '_', op: { blank: true },
    tip: ['● السؤال ← خط تحت فراغ الإجابة (المسافات بين القوسين أو بعد الجملة) · ص37–38', '● the question → a line under the answer blank (in the brackets or after the sentence) · p.37–38'] };

  // ---------- pictures (p.52–54) ----------
  // 'border': the selected pictures get the 0.5 pt D9D9D9 border, none when inside a container (a filled box
  // around them); 'bottom': two or more selected pictures side by side are aligned on the lowest bottom edge
  function pics(pkg, mode, dims) {
    const doc = UR.parseXml(pkg.files.slide), A = NS.a;
    const all = topItems(doc).map(el => ({ el, c: core(el), n: cnvOf(core(el)), g: U.geomOf(el, pkg) })).filter(t => t.g && t.n);
    const sel = all.filter(t => / #ursel$/.test(t.n.getAttribute('name') || '') && t.c.localName === 'pic');
    if (!sel.length) throw new Error('nosel');
    let count = 0;
    if (mode === 'ratio') {
      // p.52: a picture never stretched: its height back to its own proportions (the crop counted), the width and
      // the top kept
      for (const t of sel) {
        const blip = desc(t.c, 'a', 'blip')[0], id = blip && (blip.getAttributeNS(NS.r, 'embed') || blip.getAttribute('r:embed'));
        const d = id && dims && dims[id]; if (!d) continue;
        const sr = desc(t.c, 'a', 'srcRect')[0], v = k => sr ? (+sr.getAttribute(k) || 0) / 100000 : 0;
        const pw = d.w * (1 - v('l') - v('r')), ph = d.h * (1 - v('t') - v('b')); if (!(pw > 0 && ph > 0)) continue;
        const h = Math.round(t.g.w * ph / pw);
        if (Math.abs(h - t.g.h) <= 2 * 12700 * 0.05) continue;
        const ext = kid(U.xfrmOf(t.c), 'ext', 'a'); if (ext) { ext.setAttribute('cy', String(h)); count++; }
      }
      return { xml: UR.serialize(doc), count };
    }
    if (mode === 'border') {
      const boxes = all.filter(t => t.c.localName === 'sp' && (sp => sp && kid(sp, 'solidFill', 'a'))(kid(t.c, 'spPr', 'p')));
      for (const t of sel) {
        const cx = t.g.x + t.g.w / 2, cy = t.g.y + t.g.h / 2;
        const inBox = boxes.some(b => b.g.w > t.g.w && cx > b.g.x && cx < b.g.x + b.g.w && cy > b.g.y && cy < b.g.y + b.g.h);
        const spPr = kid(t.c, 'spPr', 'p'); if (!spPr) continue;
        [...spPr.children].filter(x => x.namespaceURI === A && x.localName === 'ln').forEach(x => spPr.removeChild(x));
        const ln = mk(doc, 'ln');
        if (inBox) ln.appendChild(mk(doc, 'noFill'));
        else {
          ln.setAttribute('w', String(SG.image.border.w));
          const f = mk(doc, 'solidFill'), c = mk(doc, 'srgbClr'); c.setAttribute('val', SG.image.border.color); f.appendChild(c); ln.appendChild(f);
        }
        // a:ln comes after the geometry and the fill, before the effects
        const after = [...spPr.children].find(x => ['effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'].includes(x.localName));
        spPr.insertBefore(ln, after || null); count++;
      }
    } else {
      if (sel.length < 2) throw new Error('two');
      const bottom = Math.max(...sel.map(t => t.g.y + t.g.h));
      for (const t of sel) {
        const off = kid(U.xfrmOf(t.c), 'off', 'a'); const y = Math.round(bottom - t.g.h);
        if (+off.getAttribute('y') !== y) { off.setAttribute('y', String(y)); count++; }
      }
    }
    return { xml: UR.serialize(doc), count };
  }
  // p.77: the empty cells at the left or right end of the last row of the selected tables (the unused cells in a
  // bottom corner) get the diagonal pattern; the other cells are left as they are
  // cells: the cells the user selected ({ frame: graphicFrame id, r, c }), else the empty ends of the last row
  // of the selected tables
  // p.77: unused cells side by side are merged into one («تُدمج لتظهر كمساحة واحدة»): in each row, a run of patterned
  // cells becomes one cell (the first gets the whole gridSpan, the others hMerge). Cells merged down (vMerge) stay.
  function mergeUnused(tbl) {
    const isUn = tc => { const pr = [...tc.children].find(x => x.localName === 'tcPr'); return !!(pr && [...pr.children].some(x => x.localName === 'pattFill' && x.getAttribute('prst') === SG.unusedCell.prst)); };
    let merged = 0;
    for (const tr of [...tbl.children].filter(x => x.localName === 'tr')) {
      const tcs = [...tr.children].filter(x => x.localName === 'tc');
      // lead cells (not hMerge) with the cells they already cover
      const leads = [];
      for (const tc of tcs) { if (tc.getAttribute('hMerge') && leads.length) leads[leads.length - 1].cover.push(tc); else leads.push({ tc, cover: [] }); }
      let k = 0;
      while (k < leads.length) {
        let j = k;
        while (j < leads.length && isUn(leads[j].tc) && !leads[j].tc.getAttribute('vMerge') && !leads[j].tc.getAttribute('rowSpan')) j++;
        if (j - k >= 2) {
          const run = leads.slice(k, j), first = run[0].tc;
          const span = run.reduce((n, l) => n + 1 + l.cover.length, 0);
          first.setAttribute('gridSpan', String(span));
          for (const l of run.slice(1)) { l.tc.removeAttribute('gridSpan'); l.tc.setAttribute('hMerge', '1'); }
          merged += run.length - 1;
        }
        k = Math.max(j, k + 1);
      }
    }
    return merged;
  }
  function unusedCells(pkg, cells) {
    const doc = UR.parseXml(pkg.files.slide), A = NS.a, U2 = SG.unusedCell;
    const pattern = tc => {
      let pr = [...tc.children].find(x => x.localName === 'tcPr');
      if (!pr) { pr = doc.createElementNS(A, 'a:tcPr'); tc.appendChild(pr); }
      [...pr.children].filter(x => ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'].includes(x.localName)).forEach(x => pr.removeChild(x));
      const f = U.frag(doc, '<a:pattFill prst="' + U2.prst + '"><a:fgClr><a:srgbClr val="' + U2.fg + '"/></a:fgClr><a:bgClr><a:srgbClr val="' + U2.bg + '"/></a:bgClr></a:pattFill>');
      const after = [...pr.children].find(x => ['headers', 'extLst'].includes(x.localName));
      pr.insertBefore(f, after || null);
    };
    if (cells && cells.length) {
      let n = 0;
      for (const el of topItems(doc)) {
        const id = (cnvOf(core(el)) || { getAttribute: () => '' }).getAttribute('id');
        for (const tbl of desc(el, 'a', 'tbl')) [...tbl.children].filter(x => x.localName === 'tr').forEach((tr, r) =>
          [...tr.children].filter(x => x.localName === 'tc').forEach((tc, c) => { if (cells.some(q => q.frame === id && q.r === r && q.c === c)) { pattern(tc); n++; } }));
        if (U2.merge) for (const tbl of desc(el, 'a', 'tbl')) mergeUnused(tbl);
      }
      return { xml: UR.serialize(doc), count: n };
    }
    const sel = topItems(doc).filter(el => { const n = cnvOf(core(el)); return n && / #ursel$/.test(n.getAttribute('name') || ''); });
    const tbls = sel.flatMap(el => desc(el, 'a', 'tbl'));
    if (!tbls.length) throw new Error('notable');
    let count = 0;
    const txt = tc => desc(tc, 'a', 't').map(t => t.textContent).join('').trim();
    for (const tbl of tbls) {
      const rows = [...tbl.children].filter(x => x.localName === 'tr'); if (rows.length < 2) continue;
      const cells = [...rows[rows.length - 1].children].filter(x => x.localName === 'tc' && !x.getAttribute('hMerge'));
      if (!cells.some(tc => txt(tc))) continue;           // a row with nothing written is not «unused cells»
      const ends = [];
      for (let k = 0; k < cells.length && !txt(cells[k]); k++) ends.push(cells[k]);
      for (let k = cells.length - 1; k >= 0 && !txt(cells[k]); k--) if (!ends.includes(cells[k])) ends.push(cells[k]);
      for (const tc of ends) { pattern(tc); count++; }
      if (U2.merge) mergeUnused(tbl);
    }
    return { xml: UR.serialize(doc), count };
  }
  // ---------- p.80 rule 11: a question with tables ----------
  // The question (the top selected text box) and its tables (the selected ones, or else the tables right under it, up
  // to the next object that is not a table). Two tables or more: the question's text red bold without the Q, and one
  // row between the tables; one table: the Q symbol, and never red bold.
  function tableQuestion(pkg) {
    const doc = UR.parseXml(pkg.files.slide), G = SG.spacing.row;
    const items = topItems(doc).map(el => ({ el, c: core(el), n: cnvOf(core(el)), g: U.geomOf(el, pkg) })).filter(t => t.n && t.g);
    const isSel = t => / #ursel$/.test(t.n.getAttribute('name') || '');
    const isTbl = t => desc(t.el, 'a', 'tbl').length > 0;
    const hasText = t => t.c.localName === 'sp' && desc(t.c, 'a', 't').some(x => x.textContent.trim());
    const q = items.filter(t => isSel(t) && hasText(t)).sort((a, b) => a.g.y - b.g.y)[0];
    if (!q) throw new Error('nosel');
    let tbls = items.filter(t => isSel(t) && isTbl(t));
    if (!tbls.length) {
      const below = items.filter(t => t !== q && t.g.y >= q.g.y + q.g.h - 2 * 12700).sort((a, b) => a.g.y - b.g.y);
      for (const t of below) { if (isTbl(t)) tbls.push(t); else if (!/^UULA (Footer|Watermark)|^CustomPageNumber_/.test(t.n.getAttribute('name') || '')) break; }
    }
    if (!tbls.length) throw new Error('notable');
    tbls.sort((a, b) => a.g.y - b.g.y);
    const many = tbls.length >= 2;
    const p = paras(q.el).find(x => desc(x, 'a', 't').some(t => t.textContent.trim()));
    let pPr = kidsA(p, 'pPr')[0];
    if (!pPr) { pPr = mk(doc, 'pPr'); p.insertBefore(pPr, p.firstChild); }
    [...pPr.children].filter(x => /^bu/.test(x.localName)).forEach(x => pPr.removeChild(x));
    const after = [...pPr.children].find(x => ['tabLst', 'defRPr', 'extLst'].includes(x.localName)) || null;
    if (many) {
      pPr.setAttribute('marL', '0'); pPr.setAttribute('indent', '0');
      pPr.insertBefore(mk(doc, 'buNone'), after);
    } else {
      pPr.setAttribute('marL', '180975'); pPr.setAttribute('indent', '-180975');
      for (const x of ['<a:buClr><a:srgbClr val="' + SG.color.question + '"/></a:buClr>', '<a:buSzPct val="100000"/>', '<a:buFont typeface="UULA Sans Black" panose="00000300000000000000" pitchFamily="2" charset="-78"/>', '<a:buChar char="Q"/>'])
        pPr.insertBefore(U.frag(doc, x), after);
    }
    // the words: red bold with many tables; with one, a red bold text goes back to black regular
    for (const r of runsOf(p)) {
      let pr = kidsA(r, 'rPr')[0]; if (!pr) { pr = mk(doc, 'rPr'); r.insertBefore(pr, r.firstChild); }
      const fill = desc(pr, 'a', 'srgbClr')[0], red = fill && /^(FF0000|C00000)$/i.test(fill.getAttribute('val') || '');
      if (many) styleRPr(pr, { color: SG.color.question, b: true });
      else if (red || pr.getAttribute('b') === '1') styleRPr(pr, { color: '000000', b: false });
    }
    // one row between the tables of the question; what is under the last table moves with it
    let moved = 0;
    if (many) {
      const last0 = tbls[tbls.length - 1].g.y + tbls[tbls.length - 1].g.h;
      let y = tbls[0].g.y + tbls[0].g.h;
      for (const t of tbls.slice(1)) {
        const ny = Math.round(y + SG.spacing.sameQuestionTables * G);
        // already one row apart (the guide itself has 79672): left where it is
        if (Math.abs(ny - t.g.y) <= G / 4) { y = t.g.y + t.g.h; continue; }
        for (const gf of (t.el.localName === 'graphicFrame' ? [t.el] : []).concat(desc(t.el, 'p', 'graphicFrame'))) { const off = U.kid(U.xfrmOf(gf), 'off', 'a'); if (off) off.setAttribute('y', String(ny)); }
        moved++; t.g.y = ny; y = ny + t.g.h;
      }
      const d = Math.round(y - last0);
      if (d) for (const t of items) if (!tbls.includes(t) && t !== q && t.g.y >= last0 - 2 * 12700 && !/^UULA (Footer|Watermark)|^CustomPageNumber_/.test(t.n.getAttribute('name') || '')) {
        const off = U.kid(U.xfrmOf(t.c), 'off', 'a'); if (off) off.setAttribute('y', String(Math.round(t.g.y + d)));
      }
    }
    return { xml: UR.serialize(doc), count: 1, many, tables: tbls.length, moved };
  }
  // ---------- «جدول بجانب صورة» (p.73, p.76): a table narrower than the content only when something sits beside it,
  // and then it fills the room up to it. A selected picture: a new table beside it (no header, 4 × 3), its top on the
  // picture's top; a selected table too: that table moves beside the picture and takes the room (columns in ratio)
  function tableBeside(pkg) {
    const doc = UR.parseXml(pkg.files.slide), W = pkg.slideW, M = UR.M;
    const items = topItems(doc).map(el => ({ el, c: core(el), n: cnvOf(core(el)), g: U.geomOf(el, pkg) })).filter(t => t.n && t.g);
    const isSel = t => / #ursel$/.test(t.n.getAttribute('name') || '');
    const isTbl = t => desc(t.el, 'a', 'tbl').length > 0;
    const isPic = t => UR.picLike(t.el, t.c);
    const pics = items.filter(t => isSel(t) && isPic(t));
    if (!pics.length) throw new Error('nopic');
    const tbl = items.filter(t => isSel(t) && isTbl(t))[0];
    const top = Math.min(...pics.map(o => o.g.y));
    // the side with more room
    const pl = Math.min(...pics.map(o => o.g.x)), pr = Math.max(...pics.map(o => o.g.x + o.g.w));
    const onRight = (W - pr) >= pl;
    const g = onRight ? { x: W - M - 2, w: 1 } : { x: M + 1, w: 1 };
    const room = U.besideRoom(g, pics, W);
    if (!room) throw new Error('noroom');
    if (tbl) {
      const gf = tbl.el.localName === 'graphicFrame' ? tbl.el : desc(tbl.el, 'p', 'graphicFrame')[0];
      const xf = U.xfrmOf(gf), off = kid(xf, 'off', 'a'), ext = kid(xf, 'ext', 'a');
      const grid = desc(gf, 'a', 'gridCol'), tot = grid.reduce((a, c) => a + (+c.getAttribute('w') || 0), 0) || 1;
      let acc = 0;
      grid.forEach((c, k) => { const w = k === grid.length - 1 ? room.w - acc : Math.round((+c.getAttribute('w') || 0) * room.w / tot); acc += w; c.setAttribute('w', String(w)); });
      off.setAttribute('x', String(room.x)); off.setAttribute('y', String(Math.round(top))); ext.setAttribute('cx', String(room.w));
      return { xml: UR.serialize(doc), count: 1, moved: 1 };
    }
    U.setNext(U.maxId(doc) + 1);
    const rows = [['', '', ''], ['', '', ''], ['', '', ''], ['', '', '']];
    const x = U.tableX(rows, room.w + 2 * M, { plain: true, name: 'UULA Table' })
      .replace(/<a:off x="\d+" y="[^"]*"\/>/, '<a:off x="' + room.x + '" y="' + Math.round(top) + '"/>');
    U.spTreeOf(doc).appendChild(U.frag(doc, x));
    return { xml: UR.serialize(doc), count: 1, moved: 1 };
  }
  // ---------- a button pressed with nothing selected: it inserts (Zaher 2026-12-21) ----------
  // «كالعادة له وظيفتان: التحويل إذا كان نص أو مربع محددًا، والإدراج إذا لم يكن شيء محددًا». The sample text of a new
  // box under the last object; the button's own conversion then styles it. null = the button needs a selection.
  const SAMPLE = {
    mExample: ['مثال: اكتب المثال هنا'], pGivens: ['المعطيات: اكتب المعطيات هنا'], pLaw: ['القانون'], pSubst: ['التعويض'],
    pValues: ['v = 20 m/s'], cFormula: ['H2O'], cBold: ['H2O'], sGivens: ['x = 5 cm'], sHead: ['استكشف'],
    aHarakat: ['اكتب النص المشكول هنا'], iAnswer: ['اكتب الإجابة الأساسية هنا'], iEvidence: ['اكتب الشرح والدليل هنا'],
    eQuestion: ['Write the translation here'], eAnswer: ['Write the translation here'], eChoice: ['Write the translation here'],
    iBrackets: ['اكتب نص الآية هنا'], iQuran: ['اكتب نص الآية هنا'], aVerse: ['اكتب بيت الشعر هنا'], aHalves: ['الشطر الأول من البيت\t\tالشطر الثاني من البيت'],
    iMarks: ['"اكتب نص الحديث هنا"'],
    // p.33–34: a row holds two or three options (half or a third of the block); a column any number
    bCols: ['هذا مثال على نقطة قصيرة', 'هذا مثال على نقطة قصيرة', 'هذا مثال على نقطة قصيرة'],
    oRow: ['الخيار الأول', 'الخيار الثاني', 'الخيار الثالث'], oCol: ['الخيار الأول', 'الخيار الثاني', 'الخيار الثالث', 'الخيار الرابع'], qParts: ['الذي لا ينتمي هو:', 'السبب:'], dPrint: ['اسم المادة - النموذج الأول'], dDestroy: ['بط الاختبارات'], kChoices: ['الخيار الأول', 'الخيار الثاني', 'الخيار الثالث', 'الخيار الرابع'], qFollow: ['الإجابة الأساسية', 'فسر: إجابة السؤال التابع'], qBlank: ['اكتب السؤال هنا\t\t(\t\t\t)'],
    aWords: ['المفردة: معناها\tالمفردة: معناها', 'المفردة: معناها\tالمفردة: معناها'],
    dModel: ['نموذج 1'], dQuestion: ['السؤال الأول']
  };
  const NO_SAMPLE = ['qMarks', 'tBeside', 'tSize', 'tRow0', 'tRow1', 'tRow2', 'tWidth', 'tRowH', 'oPics', 'cSpace', 'mDigitsAr', 'mDigitsEn', 'oCorrect', 'iHonor'];
  function sample(it) {
    if (!it || NO_SAMPLE.includes(it.id)) return null;
    if (SAMPLE[it.id]) return SAMPLE[it.id];
    const o = it.op;
    return o && !o.only && !o.digits && !o.space && ['color', 'b', 'i', 'font', 'sz', 'lnSpc'].some(k => o[k] != null) ? ['اكتب النص هنا'] : null;
  }
  // «رموز إسلامية» with nothing selected or a text cursor: a list of the AGA Arabesque symbols, the chosen one goes in
  // (p.26–28). pieces: { text, sym } runs
  function symbols(kind) {
    if (kind === 'marks') {
      const C = SG.answerLine.check, st = { color: SG.color.answer, b: true };
      return [{ ar: 'صح ✓', en: 'Right ✓', pieces: [{ text: C.char, symFont: C.font, style: st }] }, { ar: 'خطأ X', en: 'Wrong X', pieces: [{ text: 'X', style: st }] }];
    }
    const AG = SG.arabesque, H = AG.honorifics;
    return [
      { ar: 'صلى الله عليه وسلم ﷺ', en: 'Peace be upon him ﷺ', pieces: [{ text: H[0].ch, sym: true }] },
      { ar: 'رضي الله عنه / عنها', en: 'May Allah be pleased with him', pieces: [{ text: H[1].ch, sym: true }] },
      { ar: 'عزّ وجلّ ﷻ', en: 'Exalted ﷻ', pieces: [{ text: H[2].ch, sym: true }] },
      { ar: 'أقواس الآية ﴿ ﴾', en: 'Verse brackets ﴿ ﴾', pieces: [{ text: AG.open, sym: true }, { text: '  ' }, { text: AG.close, sym: true }] },
      { ar: 'فاصل الآيات ۝', en: 'Verse separator ۝', pieces: [{ text: AG.sep, sym: true }] }
    ];
  }
  // the pieces into the selected box: at a character position (the text cursor: paragraphs count one character
  // between them, as PowerPoint counts), or 'all' = in place of its whole text. The new runs take the look of the
  // run they go into
  function insertAt(pkg, at, pieces) {
    if (typeof at === 'number' && at < 0) at = Infinity;   // the end of the box
    const doc = UR.parseXml(pkg.files.slide);
    const el = topItems(doc).find(e => { const n = cnvOf(core(e)); return n && / #ursel$/.test(n.getAttribute('name') || ''); });
    const tx = el && [...core(el).children].find(c => c.localName === 'txBody'); if (!tx) throw new Error('nosel');
    const paras = kidsA(tx, 'p'); if (!paras.length) throw new Error('nosel');
    const mkRun = (tpl, text, sym) => {
      const r = tpl ? tpl.cloneNode(true) : mk(doc, 'r');
      [...r.children].filter(x => x.localName !== 'rPr').forEach(x => r.removeChild(x));
      const t = mk(doc, 't'); t.textContent = text; r.appendChild(t);
      if (sym === true) setSym(rPrOf(r), SG.arabesque.font); else if (sym) setFont(rPrOf(r), sym);
      return r;
    };
    // a run made from the paragraph's end look, for an empty paragraph
    const fromEnd = p => { const e = kidsA(p, 'endParaRPr')[0], r = mk(doc, 'r'); if (e) { const pr = mk(doc, 'rPr'); [...e.attributes].forEach(a => pr.setAttribute(a.name, a.value)); [...e.children].forEach(c => pr.appendChild(c.cloneNode(true))); r.appendChild(pr); } r.appendChild(mk(doc, 't')); return r; };
    let para = paras[0], tpl = null, ref = null, split = 0;
    if (at === 'all') {
      paras.slice(1).forEach(p => tx.removeChild(p));
      const rs = [...para.children].filter(c => ['r', 'br', 'fld'].includes(c.localName));
      tpl = rs.find(c => c.localName === 'r') || null;
      if (tpl) tpl = tpl.cloneNode(true);
      rs.forEach(c => para.removeChild(c));
      ref = kidsA(para, 'endParaRPr')[0] || null;
      if (!tpl) tpl = fromEnd(para);
    } else {
      let pos = 0, found = false;
      for (let pi = 0; pi < paras.length && !found; pi++) {
        const p = paras[pi], kids = [...p.children].filter(c => ['r', 'br', 'fld'].includes(c.localName));
        for (const c of kids) {
          const len = c.localName === 'br' ? 1 : desc(c, 'a', 't').map(t => t.textContent).join('').length;
          if (c.localName === 'r' && at >= pos && at <= pos + len) {
            para = p; tpl = c; split = at - pos; found = true; break;
          }
          pos += len;
          if (at <= pos && c.localName !== 'r') { para = p; ref = c.nextSibling; tpl = kids.find(k => k.localName === 'r') || fromEnd(p); split = -1; found = true; break; }
        }
        if (!found && (at <= pos || pi === paras.length - 1)) { para = p; ref = kidsA(p, 'endParaRPr')[0] || null; tpl = kids.filter(k => k.localName === 'r').pop() || fromEnd(p); split = -1; found = true; }
        pos += 1;   // the paragraph mark
      }
      if (split >= 0) {
        // cut the run at the cursor: the pieces go between its two halves
        const t = kidsA(tpl, 't')[0], text = t ? t.textContent : '';
        if (split > 0 && split < text.length) { const a = tpl.cloneNode(true); kidsA(a, 't')[0].textContent = text.slice(0, split); para.insertBefore(a, tpl); t.textContent = text.slice(split); ref = tpl; }
        else ref = split === 0 ? tpl : tpl.nextSibling;
      }
    }
    for (const pc of pieces) { const rn = mkRun(tpl, pc.text, pc.sym || pc.font); if (pc.symFont) setSym(rPrOf(rn), pc.symFont); if (pc.style) styleRPr(rPrOf(rn), pc.style); para.insertBefore(rn, ref); }
    return { xml: UR.serialize(doc), count: 1 };
  }
  // «رموز إسلامية» on a selected part of the text: only the phrases inside it become symbols
  function honorRange(pkg, start, length) {
    const doc = UR.parseXml(pkg.files.slide);
    const el = topItems(doc).find(e => { const n = cnvOf(core(e)); return n && / #ursel$/.test(n.getAttribute('name') || ''); });
    const tx = el && [...core(el).children].find(c => c.localName === 'txBody'); if (!tx) throw new Error('nosel');
    let pos = 0, count = 0;
    for (const p of kidsA(tx, 'p')) {
      const len = [...p.children].filter(c => ['r', 'br', 'fld'].includes(c.localName)).reduce((n, c) => n + (c.localName === 'br' ? 1 : desc(c, 'a', 't').map(t => t.textContent).join('').length), 0);
      if (pos + len >= start && pos <= start + length) count += honorPara(p, Math.max(0, start - pos), start + length - pos);
      pos += len + 1;
    }
    return { xml: UR.serialize(doc), count };
  }
  // a part of the text of the selected box (from the text selection: start, length) between the verse brackets
  // ﴿ … ﴾ (AGA Arabesque, as «أقواس الآية» does to a paragraph) or the hadith marks « … » (Times New Roman)
  function wrapRange(pkg, start, length, kind) {
    const AG = SG.arabesque;
    const [a, b] = kind === 'verse'
      ? [[{ text: AG.open + ' ', sym: true }], [{ text: ' ' + AG.close, sym: true }]]
      : [[{ text: '«', font: SG.hadithMarks.font }], [{ text: '»', font: SG.hadithMarks.font }]];
    const end = insertAt(pkg, start + length, b);
    return insertAt(Object.assign({}, pkg, { files: Object.assign({}, pkg.files, { slide: end.xml }) }), start, a);
  }
  // p.103: «word: meaning» entries (one a paragraph, or several in a paragraph apart by tabs or long spaces) of the
  // selected boxes → the words table in the place of the first box; what is under it moves by the change of height
  function wordsTable(pkg) {
    const doc = UR.parseXml(pkg.files.slide), WT = SG.wordsTable, C = SG.color, P = NS.p;
    const items = topItems(doc).map(el => ({ el, c: core(el), n: cnvOf(core(el)), g: U.geomOf(el, pkg) })).filter(t => t.g && t.n);
    // text boxes, or a table already on the slide (Design test 2026-12-22: a selected table was refused)
    const sel = items.filter(t => / #ursel$/.test(t.n.getAttribute('name') || '') && (t.c.localName === 'sp' || (t.c.localName === 'graphicFrame' && desc(t.c, 'a', 'tbl').length)));
    if (!sel.length) throw new Error('nosel');
    sel.sort((a, b) => a.g.y - b.g.y);
    const entries = [];
    // «المفردة: معناها», and also «المفردة - معناها» (– — too)
    const pair = part => /^\s*([^:：]+?)\s*(?:[:：]|[ \u00A0][-\u2013\u2014][ \u00A0])\s*(.+?)\s*$/.exec(part);
    const textOf = x => desc(x, 'a', 't').map(y => y.textContent).join('');
    for (const t of sel) {
      if (t.c.localName === 'graphicFrame') {
        // a table: a cell «word: meaning», or the cells of a row two by two (word, meaning) in reading order;
        // a heading row («المفردة | المعنى») is left out
        const tbl = desc(t.c, 'a', 'tbl')[0], rtl = (kidsA(tbl, 'tblPr')[0] || { getAttribute: () => null }).getAttribute('rtl') === '1';
        for (const tr of desc(tbl, 'a', 'tr')) {
          let cells = kidsA(tr, 'tc').filter(tc => tc.getAttribute('hMerge') !== '1' && tc.getAttribute('vMerge') !== '1').map(tc => textOf(tc).trim()).filter(x => x);
          if (!rtl && cells.some(x => /[\u0600-\u06FF]/.test(x))) cells.reverse();   // cells are written from the left
          if (cells.some(x => /^(المفردة|المفردات|الكلمة|المعنى|معناها)$/.test(x))) continue;
          const one = cells.map(pair);
          if (one.every(Boolean)) { one.forEach(m => entries.push({ w: m[1], m: m[2] })); continue; }
          for (let k = 0; k + 1 < cells.length; k += 2) entries.push({ w: cells[k], m: cells[k + 1] });
        }
        continue;
      }
      for (const p of desc(t.c, 'a', 'p')) {
        for (const part of textOf(p).split(/\t+|[ \u00A0]{3,}/)) {
          const m = pair(part);
          if (m) entries.push({ w: m[1], m: m[2] });
        }
      }
    }
    if (!entries.length) return { xml: pkg.files.slide, count: 0 };
    const top = sel[0].g, bottom = Math.max(...sel.map(t => t.g.y + t.g.h));
    const M = UR.M, CW = pkg.slideW - 2 * M, half = Math.round(CW / WT.perRow);
    const esc = x => x.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    const font = '<a:latin typeface="UULA Sans"/><a:cs typeface="UULA Sans"/>';
    const run = (t, b) => '<a:r><a:rPr lang="ar-KW" sz="' + WT.sz + '"' + (b ? ' b="1"' : ' b="0"') + ' dirty="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>' + font + '</a:rPr><a:t>' + esc(t) + '</a:t></a:r>';
    const ln = (n, on) => '<a:' + n + ' w="6350">' + (on ? '<a:solidFill><a:srgbClr val="' + C.tableBorder + '"/></a:solidFill>' : '<a:noFill/>') + '</a:' + n + '>';
    const rows = [];
    for (let k = 0; k < entries.length; k += WT.perRow) rows.push(entries.slice(k, k + WT.perRow));
    // the cells are written from the left (no rtl on the table), so the first word of a row is the last cell
    const trs = rows.map((r, ri) => {
      const fill = ri % 2 ? 'FFFFFF' : C.tableAlt;
      const cells = [];
      for (let c = 0; c < WT.perRow; c++) {
        const e = r[c];
        const body = e ? run(e.w + ': ', true) + run(e.m, false) : '';
        cells.unshift('<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="r" rtl="1"/>' + body + '<a:endParaRPr lang="ar-KW" sz="' + WT.sz + '" dirty="0"/></a:p></a:txBody>'
          + '<a:tcPr marT="0" marB="0" anchor="ctr">' + ln('lnL', c === WT.perRow - 1) + ln('lnR', c === 0) + ln('lnT', true) + ln('lnB', true)
          + '<a:solidFill><a:srgbClr val="' + fill + '"/></a:solidFill></a:tcPr></a:tc>');
      }
      return '<a:tr h="' + WT.rowH + '">' + cells.join('') + '</a:tr>';
    }).join('');
    const H = rows.length * WT.rowH, id = U.maxId(doc) + 1;
    const gf = '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="' + id + '" name="UULA Words Table #ursel"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
      + '<p:xfrm><a:off x="' + Math.round(M) + '" y="' + Math.round(top.y) + '"/><a:ext cx="' + Math.round(CW) + '" cy="' + H + '"/></p:xfrm>'
      + '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>'
      + Array(WT.perRow).fill('<a:gridCol w="' + half + '"/>').join('') + '</a:tblGrid>' + trs + '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
    const tree = U.spTreeOf(doc), at = sel[0].el;
    tree.insertBefore(U.frag(doc, gf), at);
    for (const t of sel) t.el.parentNode.removeChild(t.el);
    // what was under the boxes keeps its distance to the table's bottom
    const dy = Math.round(top.y + H - bottom);
    if (dy) for (const t of items) {
      if (sel.includes(t) || t.g.y < bottom - 1) continue;
      if (/^UULA (Footer|Watermark)|^CustomPageNumber_/.test(t.n.getAttribute('name') || '') || t.g.y >= pkg.slideH - SG.grid.footer) continue;
      const off = kid(U.xfrmOf(t.c), 'off', 'a'); if (off) off.setAttribute('y', String(Math.round(+off.getAttribute('y') + dy)));
    }
    return { xml: UR.serialize(doc), count: entries.length };
  }
  // p.83–94: the exams
  const DOCS = [
    { id: 'dModel', ar: 'عنوان النموذج', en: 'Model title', sign: '١', op: Object.assign({ tag: 'topic' }, SG.exam.model),
      tip: ['● «نموذج 1» ← أسود عريض 16.5 بتنسيق العنوان الفرعي (3 أسطر قبله وبعده) · ص85', '● «Model 1» → black bold 16.5 as a topic name (3 rows around) · p.85'] },
    { id: 'dQuestion', ar: 'السؤال الأول…', en: 'Main question', sign: 'س', op: Object.assign({ tag: 'examq' }, SG.exam.question),
      tip: ['● «السؤال الأول» ← سطر مستقل أسود عريض، و3 أسطر بعده عند ↕ · ص86', '● «First question» → its own line, black bold, 3 rows after it with ↕ · p.86'] },
    { id: 'dPrint', ar: 'عنوان نموذج للطباعة', en: 'Printed model title', sign: '١', op: Object.assign({ tag: 'topic' }, SG.exam.printTitle), exam: 'print',
      tip: ['● «اسم المادة - النموذج الأول» ← أزرق 22 · ○ ＋ عنوان جديد · ص88', '● «Subject - Model 1» → blue 22 · ○ ＋ a new title · p.88'] },
    { id: 'dDestroy', ar: 'عنوان بط الاختبارات', en: 'Exam review title', sign: 'ب', op: Object.assign({ tag: 'topic' }, SG.exam.destroyTitle), exam: 'destroy',
      tip: ['● ← بتنسيق العنوان الفرعي (أسود عريض 16.5) · ○ ＋ «بط الاختبارات» · ص91', '● → as a topic name (black bold 16.5) · ○ ＋ «بط الاختبارات» · p.91'] },
    { id: 'dZubda', ar: 'تنظيف الزبدة', en: 'Zubda clean-up', sign: '✂', zubda: true, exam: 'zubda',
      tip: ['○ الشريحة ← يُحذف «تدرب وتفوق» مع QR الكويز الذي عليه، وتبقى QR الفيديو وخانة «QR الاختبار» · مذكرة الزبدة', '○ the slide → the «Practice» box goes with its quiz QR; the video QRs and the «Exam QR» box stay · Zubda booklet'] }
  ];
  // the Zubda booklet: the «تدرب وتفوق» box and everything on it (cup, title, line, quiz QR) go from the slide; the
  // video QRs elsewhere stay. Returns how many objects went.
  function zubda(pkg) {
    const doc = UR.parseXml(pkg.files.slide);
    const items = topItems(doc).map(el => ({ el, c: core(el), n: cnvOf(core(el)), g: U.geomOf(el, pkg) })).filter(t => t.n && t.g);
    const name = t => t.n.getAttribute('name') || '';
    const txt = t => desc(t.c, 'a', 't').map(x => x.textContent).join('');
    const boxes = items.filter(t => /Practice/i.test(name(t)) && !/Separator/.test(name(t)) && t.g.w > pkg.slideW * 0.8
      || (t.c.localName === 'sp' && t.g.w > pkg.slideW * 0.8 && t.g.h < pkg.slideH * 0.2 && items.some(o => o !== t && /تـ*د*ر*ب\s*و\s*تـ*ف/.test(txt(o).replace(/ـ/g, '')) && o.g.y >= t.g.y - 2 && o.g.y < t.g.y + t.g.h)));
    const gone = new Set();
    for (const b of boxes) {
      gone.add(b);
      for (const o of items) if (o !== b && o.g.y < b.g.y + b.g.h && o.g.y + o.g.h > b.g.y && (o.g.y >= b.g.y - 400000) && o.g.h < b.g.h * 2) gone.add(o);
    }
    for (const t of items) if (/Practice Separator/.test(name(t))) gone.add(t);
    for (const t of gone) if (t.el.parentNode) t.el.parentNode.removeChild(t.el);
    return { xml: UR.serialize(doc), count: gone.size };
  }
  // p.139: the answers table of one lesson. From the selected boxes: a line with «الوحدة» → the unit row, a line with
  // «الدرس» → the lesson row, then the letters أ ب ج د in order (with or without their numbers); nothing selected →
  // an empty table of 12 answers. It goes one row under the last object (three rows when it opens a unit)
  function ksaAnswers(pkg) {
    const doc = UR.parseXml(pkg.files.slide), K = SG.ksa.answers, C = SG.color, ROW = UR.ROW, M = UR.M;
    const items = topItems(doc).map(el => ({ el, c: core(el), n: cnvOf(core(el)), g: U.geomOf(el, pkg) })).filter(t => t.g && t.n);
    // the selected boxes, or a selected table (its cells read row by row: Design test 2026-12-22, it was left as it was)
    const sel = items.filter(t => / #ursel$/.test(t.n.getAttribute('name') || '') && (t.c.localName === 'sp' || desc(t.c, 'a', 'tbl').length)).sort((a, b) => a.g.y - b.g.y);
    // every «الدرس …» starts its own group, numbered from 1 (p.139; a second lesson was lost and the د of «الدرس» became
    // an answer: Design test 2026-12-22). A letter counts only as a word of its own (أ / ب) or after a number (1 أ, 1- ب)
    let unit = '';
    const groups = [];
    const lineOf = p => desc(p, 'a', 't').map(x => x.textContent).join('').trim();
    for (const t of sel) for (const p of desc(t.c, 'a', 'p')) {
      const line = lineOf(p); if (!line) continue;
      if (/الوحدة/.test(line) && !unit && !groups.length) { unit = line; continue; }
      if (/الدرس/.test(line)) { groups.push({ lesson: line, letters: [] }); continue; }
      if (!groups.length) groups.push({ lesson: '', letters: [] });
      const g = groups[groups.length - 1];
      for (const w of line.replace(/[0-9٠-٩]+\s*[-.)]?/g, ' ').split(/[\s,،.)(\-–:]+/)) if (w && w.length === 1 && SG.ksa.letters.includes(w)) g.letters.push(w);
    }
    const found = groups.filter(g => g.letters.length);
    const empty = !sel.length || !found.length;
    let parts = found;
    if (empty) { parts = [{ lesson: (groups[0] && groups[0].lesson) || 'اسم الدرس', letters: Array(12).fill('') }]; if (!sel.length) unit = unit || 'اسم الوحدة'; }
    parts.forEach(g => { if (!g.lesson) g.lesson = 'اسم الدرس'; });
    const n = parts.reduce((a, g) => a + g.letters.length, 0), CW = pkg.slideW - 2 * M, colW = Math.min(K.colW, Math.round(CW / (2 * K.cols)));   // p.139: 990000 a column
    const esc = x => x.replace(/&/g, '&amp;').replace(/</g, '&lt;');
    const font = '<a:latin typeface="UULA Sans"/><a:cs typeface="UULA Sans"/>';
    const lnAll = ['lnL', 'lnR', 'lnT', 'lnB'].map(x => '<a:' + x + ' w="6350"><a:solidFill><a:srgbClr val="' + C.tableBorder + '"/></a:solidFill></a:' + x + '>').join('');
    const cell = (text, fill, o) => '<a:tc' + (o.span ? ' gridSpan="' + o.span + '"' : '') + (o.hm ? ' hMerge="1"' : '') + '><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="ctr" rtl="1"/>'
      + (text ? '<a:r><a:rPr lang="ar-SA" sz="1100" b="' + (o.b ? 1 : 0) + '" dirty="0"><a:solidFill><a:srgbClr val="' + (o.color || '000000') + '"/></a:solidFill>' + font + '</a:rPr><a:t>' + esc(text) + '</a:t></a:r>' : '')
      + '<a:endParaRPr lang="ar-SA" sz="1100" dirty="0"/></a:p></a:txBody><a:tcPr marT="0" marB="0" anchor="ctr">' + lnAll
      + (o.unused ? '<a:pattFill prst="' + SG.unusedCell.prst + '"><a:fgClr><a:srgbClr val="' + SG.unusedCell.fg + '"/></a:fgClr><a:bgClr><a:srgbClr val="' + SG.unusedCell.bg + '"/></a:bgClr></a:pattFill>'
        : '<a:solidFill><a:srgbClr val="' + fill + '"/></a:solidFill>') + '</a:tcPr></a:tc>';
    const head = (text, fill, b) => '<a:tr h="' + K.rowH + '">' + cell(text, fill, { span: 2 * K.cols, b }) + Array(2 * K.cols - 1).fill(cell('', fill, { hm: true })).join('') + '</a:tr>';
    let trs = unit ? head(unit, K.unit, false) : '', rowsAll = unit ? 1 : 0;
    for (const g of parts) {
      trs += head(g.lesson, K.lesson, true); rowsAll++;
      const m = g.letters.length, rows = Math.ceil(m / K.cols);
      // numbers run down the columns, the first column at the right; the cells are written from the left
      for (let r = 0; r < rows; r++) {
        const fill = r % 2 ? C.tableAlt : 'FFFFFF', cells = [];
        for (let c = 0; c < K.cols; c++) {
          const k = c * rows + r, has = k < m;
          // p.139: the cells after the last answer are unused cells (the diagonal pattern), not empty ones
          const un = !has && !empty;
          cells.unshift(cell(has ? g.letters[k] : '', fill, { color: K.letter, unused: un }));
          cells.splice(1, 0, cell(has ? String(k + 1) : '', has ? K.num : fill, { b: true, unused: un }));
        }
        trs += '<a:tr h="' + K.rowH + '">' + cells.join('') + '</a:tr>'; rowsAll++;
      }
    }
    // under the last object (the selected boxes go: they become the table)
    for (const t of sel) t.el.parentNode.removeChild(t.el);
    const rest = items.filter(t => !sel.includes(t) && !/^UULA (Footer|Watermark)|^CustomPageNumber_/.test(t.n.getAttribute('name') || '') && t.g.y < pkg.slideH - SG.grid.footer);
    const bottom = rest.length ? Math.max(...rest.map(t => t.g.y + t.g.h)) : null;
    const y = bottom == null ? (sel.length ? sel[0].g.y : UR.Y0) : UR.snapUp(bottom) + (unit ? K.gapUnit : K.gapLesson) * ROW;
    const H = rowsAll * K.rowH, id = U.maxId(doc) + 1;
    const gf = '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="' + id + '" name="UULA KSA Answers #ursel"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
      + '<p:xfrm><a:off x="' + Math.round(M) + '" y="' + Math.round(y) + '"/><a:ext cx="' + (colW * 2 * K.cols) + '" cy="' + H + '"/></p:xfrm>'
      + '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>'
      + Array(2 * K.cols).fill('<a:gridCol w="' + colW + '"/>').join('') + '</a:tblGrid>' + trs + '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
    U.spTreeOf(doc).appendChild(U.frag(doc, gf));
    return { xml: UR.serialize(doc), count: n, empty, over: y + H > pkg.slideH - SG.grid.footer };
  }
  const WORDS = { id: 'aWords', ar: 'جدول المفردات', en: 'Words table', sign: '▤', words: true,
    tip: ['● «المفردة: معناها» ← جدول تحت البيت: مفردتان في الصف، المفردة عريضة، رمادي وأبيض بالتناوب · ص103', '● «word: meaning» → the table under the verse: two a row, the word bold, grey and white rows · p.103'] };
  // p.80 rule 11 (back 2026-12-21 22:40, with a plainer tip: Zaher did not get the first one)
  const TQUESTION = { id: 'tQuestion', ar: 'سؤال بجداول', en: 'Table question', sign: 'Q', tableQ: true,
    tip: ['● نص سؤال تحته جداول ← جدول واحد: Q بجانب السؤال · جدولان فأكثر: السؤال أحمر عريض بلا Q وسطر بين الجداول · ص80', '● a question with tables under it → one table: Q · two or more: red bold, no Q, one row between them · p.80'] };
  const TBESIDE = { id: 'tBeside', ar: 'جدول بجانب صورة', en: 'Table by picture', sign: '▥', tableBeside: true,
    tip: ['● صورة ← ＋ جدول بجانبها يملأ المكان حتى الصورة · ● صورة وجدول ← الجدول بجانبها · ص73، ص76', '● a picture → ＋ a table beside it, filling the room up to it · ● picture + table → the table beside it · p.73, p.76'] };
  // p.73–75 (Zaher 2026-12-21: «مقاسات محددة لازم ألتزم فيها»): the guide's sizes back on a table edited by hand
  const TSIZE = { id: 'tSize', ar: 'ضبط المقاسات', en: 'Guide sizes', sign: '⇔', tableSizes: true,
    tip: ['● جدول ← عرض 16.51 سم (14.75 بجانب QR، وحتى الصورة بجانبها) وصفوف 0.71/1.20/1.65 · ○ كل جداول الشريحة · ص73–75', '● a table → 16.51 cm wide (14.75 by a QR, up to a picture beside it), rows 0.71/1.20/1.65 · ○ every table of the slide · p.73–75'] };
  const TROWS = ['0.71', '1.20', '1.65'].map((v, k) => ({ id: 'tRow' + k, ar: 'صف ' + v, en: 'Row ' + v, sign: v, rowH: k,
    tip: ['● خلايا أو مؤشر في خلية ← صفوفها بارتفاع ' + v + ' سم (' + ['سطر', 'سطران', 'ثلاثة أسطر'][k] + ') · ● جدول ← كل صفوفه · ص73', '● cells or a caret in a cell → their rows ' + v + ' cm (' + (k + 1) + ' line' + (k ? 's' : '') + ') · ● a table → all its rows · p.73'] }));
  // Zaher 2026-12-21: «زرين فقط، واحد أفقي وواحد رأسي… على الخلية إذا كنت محدد خلية، أو على الجدول كاملًا»
  // (replace «جدول بجانب صورة», «ضبط المقاسات» and the three row buttons; their code is kept)
  const ROW_MENU = [{ ar: '0.71 سم · سطر', en: '0.71 cm · 1 line', v: 0 }, { ar: '1.20 سم · سطران', en: '1.20 cm · 2 lines', v: 1 }, { ar: '1.65 سم · ثلاثة أسطر', en: '1.65 cm · 3 lines', v: 2 }, { ar: 'تلقائي · كل صف حسب أسطره', en: 'Auto · each row by its lines', v: 'auto' }];
  const WIDTH_MENU = [{ ar: '16.51 سم · كامل العرض', en: '16.51 cm · full width', v: 'full' }, { ar: '14.75 سم · بجانب QR', en: '14.75 cm · beside a QR', v: 'qr' }, { ar: 'حتى الصورة · الصورة على الهامش', en: 'Up to the picture · picture on the margin', v: 'pic' }];
  const TROWH = { id: 'tRowH', ar: 'ارتفاع الصف', en: 'Row height', sign: '↕', menu: ROW_MENU,
    tip: ['● خلية ← صفها · ● جدول ← كل صفوفه: 0.71 / 1.20 / 1.65 سم / تلقائي حسب الأسطر · ص73', '● a cell → its row · ● a table → all its rows: 0.71 / 1.20 / 1.65 cm / auto by lines · p.73'] };
  const TWIDTH = { id: 'tWidth', ar: 'عرض الجدول', en: 'Table width', sign: '↔', menu: WIDTH_MENU,
    tip: ['● جدول أو خلية فيه: 16.51 / 14.75 بجانب QR / حتى الصورة (● الجدول والصورة) · ص73–76', '● a table or a cell of it: 16.51 / 14.75 by a QR / up to the picture (● table + picture) · p.73–76'] };
  const UNUSED = { id: 'tUnused', ar: 'خلايا غير مستخدمة', en: 'Unused cells', sign: '▨', table: 'unused',
    tip: ['● جدول ← الخلايا الفارغة في طرفي آخر صف بنقش مائل · ص77', '● a table → the empty cells at the ends of its last row get the diagonal pattern · p.77'] };
  const PICS = [
    { id: 'picBorder', ar: 'إطار الصورة', en: 'Picture border', sign: '▢', pics: 'border',
      tip: ['● الصور ← إطار رمادي D9D9D9 بسماكة 0.5pt، وبلا إطار داخل الخانات · ص52–53', '● pictures → a 0.5 pt D9D9D9 border, none inside a container · p.52–53'] },
    { id: 'picRatio', ar: 'إلغاء التمدد', en: 'Fix stretch', sign: '⤢', pics: 'ratio',
      tip: ['● صورة ممطوطة ← ارتفاعها بنسبة أبعادها الأصلية، والعرض كما هو · ص52', '● a stretched picture → its height back to its own proportions, the width kept · p.52'] },
    { id: 'picBottom', ar: 'محاذاة من الأسفل', en: 'Align bottom', sign: '⊥', pics: 'bottom',
      tip: ['● صورتان أو أكثر متجاورة ← على نفس الحافة السفلية · ص54', '● two or more pictures side by side → the same bottom edge · p.54'] }
  ];

  // the general buttons of the «موضوعي» row (every subject)
  const GENERAL = [
    { id: 'oRow', ar: 'خيارات أفقية', en: 'Options in a row', sign: 'O', choices: 'row', tip: ['● الخيارات ← صف بنقاط O: نصف الكتلة لخيارين، ثلث لثلاثة · ص33–35', '● options → a row with O bullets: half the block for 2, a third for 3 · p.33–35'] },
    { id: 'oCol', ar: 'خيارات عمودية', en: 'Options in a column', sign: 'O', choices: 'column', tip: ['● الخيارات ← تحت بعضها بنقاط O · ص34', '● options → one under the other with O bullets · p.34'] },
    // p.22 «معالجة المحتوى ذات نقط متعددة»: short points in a row (equal slots of the block), long ones one per line («نقاط مرقّمة»)
    { id: 'bCols', ar: 'نقاط بأعمدة', en: 'Bullet columns', sign: '▪▪', choices: 'row', bullet: 'dot', tip: ['● نقاط قصيرة ← صف واحد بخانات متساوية ▪ · ○ ＋ ثلاث نقاط · ص22', '● short points → one row of equal slots ▪ · ○ ＋ three points · p.22'] },
    { id: 'oPics', ar: 'خيارات صور', en: 'Picture options', sign: 'O', choices: 'pics', tip: ['● الصور ← O تحت كل صورة (صورة واحدة ← 4) · ثم «الخيار الصحيح» ← نقطة زرقاء · ص37', '● pictures → an O under each (one picture → 4) · then «Correct option» → a blue dot · p.37'] },
    { id: 'oCorrect', ar: 'الخيار الصحيح', en: 'Correct option', sign: 'O', op: SG.choices.correct, tip: ['● ← أزرق عريض، والـO معه · خيار صورة ← نقطة زرقاء · ص35، ص37', '● → blue bold, its O too · a picture\'s O → a blue dot · p.35, p.37'] },
    { id: 'qFollow', ar: 'سؤال تابع', en: 'Follow-up', sign: 'Q', followUp: true, tip: ['● الإجابة ← الأولى أزرق عريض ▪، وبعدها Q أحمر عريض حتى «:» وإجابته أزرق عادي · ص44', '● the answer → first bold blue ▪, then a red bold Q up to «:», its answer regular blue · p.44'] },
    // p.33: the parts of one question (not questions of their own) — black ▪ under the Q's text
    { id: 'qParts', ar: 'أجزاء السؤال', en: 'Question parts', sign: '▪', choices: 'column', bullet: 'dot', tip: ['● أجزاء مترابطة من سؤال واحد ← نقاط سوداء ▪ تحت Q · ○ ＋ جزآن · ص33', '● linked parts of one question → black ▪ under the Q · ○ ＋ two parts · p.33'] }
  ];

  // a style that only colours, bolds, slants or changes the font can go on the text range selected inside a box
  const rangeOk = op => op && !op.tag && !op.only && !op.digits && !op.marks && !op.space && !op.lnSpc && !op.algn && op.rtl == null && ['color', 'b', 'i', 'font', 'sz'].some(k => op[k] != null);


  return { ROW_MENU, WIDTH_MENU, LIST, ITEMS, GENERAL, SECTION, PICS, DOCS, item, sample, symbols, insertAt, wrapRange, honorRange, hasHonorific: t => HONOR().test(t || ''), pics, unusedCells, tableQuestion, tableBeside, wordsTable, ksaAnswers, zubda, apply, addLine, options, picOptions, followUp, poemCols, rangeOk, HARAKAT, latinPieces, toAr, toEn };
})();
if (typeof module !== 'undefined') module.exports = USUB;
