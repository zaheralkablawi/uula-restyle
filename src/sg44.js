// SG Design Template 4.4: UULA's approved booklet design (the reference for this tool from 2026-12-21).
// Every value here is copied from the file itself (its slide XML), with the page of the guide it comes from.
// The engine, the templates, the objective tables and the panel read their design from here only,
// so a change in the design guide is a change in this file.
//
// Units: EMU (914400 per inch, 12700 per pt, 360000 per cm) unless the name says pt; colours are RGB hex.
const SG = (() => {
  const PT = 12700, CM = 360000;
  return {
    version: '4.4',
    // p.8–12 «Basic Text & Spacing»: the page grid and the text styles
    grid: { row: 13.39 * PT, margin: 36 * PT, footer: 54 * PT },
    font: { main: 'UULA Sans', body: 1100, lesson: 2200, topic: 1650 },
    // p.8, p.20, p.36: the palette
    color: {
      lesson: '1F71DE',      // lesson name (topic name) and the definition pill: one blue
      pill: '1F71DE',
      answer: '1F71DE',      // answers: blue, regular
      question: 'FF0000',    // Q and the red bold group heading
      givens: '00B050', formula: 'FE00FE', otherForm: 'C45A11',
      tableMainRow: 'CAD0D8', tableMainCol: 'DAE0E9', tableAlt: 'F1F1F1', tableBorder: 'D9D9D9'
    },
    // p.56–60 «Sections & Backgrounds»: the containers
    box: {
      // p.58–60: under the heading of a note, an activity or «من المريخ» the text starts one guide row lower, its right edge on the margin (under the icon's)
      textGap: 1,
      // the icons and the green line as the guide's XML draws them (p.57 book, p.58 bulb, p.59 palette): how far the icon's
      // right edge goes past the right margin, the room between the icon and its heading, the line from the book's left
      // edge (its middle), from 249659 under the first text's top to 51106 above the bottom of the main text
      icon: { over: { book: 33340 }, headGap: { book: 45254, bulb: 67018, palette: 27630, alien: 67018, einstein: 67018 } },
      line: { dx: 88398, top: 249659, endUp: 51106 },
      // «أسئلة من المريخ»: its heading in the grey of the unit title (A6A6A6, engine C.chapter), Zaher 2026-12-22
      mars: { head: 'A6A6A6' },
      note: { fill: 'FBEBD3' },
      quote: { fill: 'E1EFD8', line: '2AB672', lineW: 28575, lineCap: 'rnd', lineMinLines: 3 },   // the green line only from 3 lines
      formula: { fill: 'D3E4F5' },
      activity: { fill: 'F1F1F1' }
    },
    // p.42 «بصيغة أخرى»: a small box as wide as its text, the star inside it on the right
    otherForm: {
      fill: 'FBEBD3', color: 'C45A11', sz: 900,
      h1: 0.49 * CM, h2: 0.71 * CM,                // one line / two lines
      padL: 3 * PT, padR: 17 * PT,                // text inset; the star sits in the right pad
      star: { w: 13.5 * PT, h: 13.3 * PT, inset: 1.3 * PT },
      one: 'ممكن أن يأتي السؤال بصيغة أخرى:', many: 'ممكن أن يأتي السؤال بصيغ أخرى:',
      boldMaxWords: 2                             // the text after the heading is bold only when it is 2 words or less
    },
    // p.141–143 «Cancelled Content»
    cancelled: {
      fill: 'FFFFFF', alpha: 85000,               // white, 15% transparent
      line: 'FFC000', lineW: 19050,               // 1.5pt
      adj: 2257, text: '  مــــعـــلـــق', sz: 1600, textColor: 'FFD42A',
      icon: { w: 22.8 * PT, h: 20.9 * PT, dx: 29.8 * PT, dy: -12.8 * PT },   // right of the word, from the box's centre
      padRows: 0,                                 // exactly as tall as the content (p.141 drawing; Zaher's team 2026-12-23)
      nearRows: 4,                                // a container ending ≤ 4 guide rows above (or starting under): 1 row from it (p.142)
      // p.143: when everything on the page is cancelled the box covers the whole page (from its top edge down to
      // 9222377 of a 9601200 page, above the page number), even if the content fills only half of it
      fullPage: { top: 0, gapBottom: 9601200 - 9222377 }
    },
    // p.62–64 and p.148 «تدرب وتفوق»
    // p.58: the yellow «Important note» box takes other headings too
    noteHeads: ['ملاحظة مهمة', 'تنبيه', 'تذكّر', 'ملاحظات', 'إضاءة', 'استنتاج'],
    practice: {
      h: 864108, hTop: 1160182,                   // the box; at the top of a page it reaches the page edge
      sep: { h: 80367, patt: 'wdUpDiag' },        // the striped line under it, only at the top of a page
      trophy: { x: 5677052, dy: -274556, w: 568077, h: 1041092, crop: { l: 21432, r: 24003 } },
      title: { text: 'تـــــدرب وتــــفـــوق', sz: 1400, color: '6666FF', right: 5497387, dy: 204781, w: 1501649 },
      sub: { text: 'جاوب على أهم أسئلة الدرس واثبت لنا قوتك في هذا الدرس!', sz: 1100, color: '180230', right: 5503922, dy: 483722, w: 3448300 },
      qr: { x: 457200, w: 512825, h: 598296 },     // on the blue margin line, in the middle of the box
      // p.152 (English and French booklets): the mirror image, the cup at the left, the words after it from the
      // left, the QR on the right margin line
      en: {
        trophy: { x: 679604, dy: -287053 },
        title: { text: 'Practice & Succeed', x: 1458409, w: 1862303, dy: 204784 },
        sub: { text: 'Answer the lesson’s most important questions and prove to us your strength!', x: 1458409, w: 4137184, dy: 483726, sz: 950 },   // 9.5 pt (p.152; the Arabic line is 11)
        qr: { right: 6410337 }
      },
      // p.62: the French one, the same places with its own words
      fr: {
        title: { text: 'Pratiquer & Exceller', x: 1466068 },
        sub: { text: 'Répondez aux questions les plus importantes et prouvez-nous votre force !', x: 1466068 }
      }
    },
    // p.147–152 «QR Guide»: a video or quiz QR is 1.42 × 1.65 cm, one row at least above and under it (not three), its
    // top on the top of its text box; at the left margin, and at the right margin in English and French (p.151)
    qr: { w: 512064, h: 594360, padRows: 1 },
    // p.72–80 «Tables»
    table: {
      width: 16.51 * CM, widthBesideQR: 14.75 * CM,
      // p.73, p.76: narrower only when something sits beside it, and then it fills the room up to it (no empty space).
      // The gap to the picture as on p.74 (QR 457204 + 511341 → table 1095634): 127089
      gapBeside: 127089, minBeside: 0.3,          // less than 30% of the content width left: the table goes under the picture
      rowH: [0.71 * CM, 1.20 * CM, 1.65 * CM],     // 1, 2, 3 lines
      marT: 0, marB: 0,                           // left/right: PowerPoint's default
      border: 6350,
      answer: { color: '1F71DE', bold: false },   // answers in a table: blue, never bold (p.80)
      // p.72–73 (Zaher's Presentation15, the guide's own tables): the main row CAD0D8 bold, the main column DAE0E9 bold
      // on the side the table is read from, the cell where they meet is main-row; the rows under the main row white,
      // F1F1F1, white …; without a main row the first row is F1F1F1 (p.78). The top header: one merged row above the
      // main row, A5AFBF bold, its bottom line bg1 75% (BFBFBF) where every other line is D9D9D9
      topHeader: { color: 'A5AFBF', line: 'BFBFBF' },
      // p.78: every cell centred vertically; centred horizontally, bullets on their side; single spacing, 0 before/after
      lnSpc: 100000, spcBef: 0, spcAft: 0,
      // p.73: the table starts and ends on a gridline: rows of two lines or more may grow or shrink, one-line rows never
      snapToGrid: true
    },
    // p.69–70 «جدول رسم المخططات»: the guide's graph grid image: square boxes of exactly two rows (2 × 85040),
    // lines bg1 75% (BFBFBF), about 0.5pt (2 px on a 63 px box in the image)
    graphGrid: { cell: 2 * 85040, color: 'BFBFBF', w: 6350 },
    // p.154–166 «Without Answers»: the student's writing lines
    // p.154–166 (Presentation28): from the left margin 5743575 long; beside a QR from 1095634, 5112000 (14.2 cm) long;
    // in English from 665638 (ending on the right margin), beside a QR at the right margin 5112000 from there
    // p.67: the line between columns, 1F71DE 0.5 pt (Zaher 2026-12-21 «اعتمد الملف»; it was theme accent1 4472C4)
    columnLine: { color: '1F71DE', w: 6350 },
    lines: { color: 'BFBFBF', w: 6350, wFull: 5743575, xBesideQR: 1095634, wBesideQR: 5112000, en: { x: 665638 }, wWhole: 5938121 },   // p.156 «Whole lines»: margin to margin   // bg1 75% = BFBFBF; from the left margin
    // The spacing between objects (p.22, p.31, p.40–41, p.47, p.54, p.56, p.80, p.86, p.103, p.108, p.126, p.139, p.143, p.148).
    // A «row» of the guide is ONE line of the «Grid» page of the template: its lines are 85040 EMU (6.695pt) apart,
    // from 286727 (22.58pt). So one 11pt text line is two rows, «1 row» between objects is 6.695pt and «3 rows» 20.08pt
    // (measured in the guide and in MA12S2_138: lesson → text 3 rows, question → answer 1, box → box 1, a box's content
    // 1 row under its top and 2 over its bottom). Before 2026-12-21 the tool took a row as 13.39pt: every gap was double.
    spacing: {
      row: 85040,                                 // one row of the guide (= G in the engine)
      related: 1, unrelated: 3,                   // p.22: 1 row between related objects, 3 between unrelated ones
      afterLesson: 3, aroundSubtitle: 3,          // p.22, p.31: compulsory, never less
      afterExamQuestion: 3,                       // p.86: «السؤال الأول» of an exam, then three rows
      afterQuestionHead: 1,                       // p.22: «مثال 5», «تحقق من فهمك 5»… → its own question: related, 1 row
      oneLineQuestions: 1,                        // p.40: one-line questions back to back: 1 row, not 3
      aroundQR: 1, aroundPicture: 1,              // p.148, p.54: one row is enough by a picture or a QR, related or not
      containerTop: 1, containerBottom: 2, betweenContainers: 1,   // p.56 (and p.143 for «معلّق»)
      sameQuestionTables: 1,                      // p.80: the tables of one question, one row apart
      betweenVerses: 3,                           // p.103: from the end of a verse's explanation to the next verse
      mathQuestions: [5, 6],                      // p.126: Math may leave 5–6 rows (or the teacher's room) between questions
      overflowRow: 0.5                            // p.22: text more than half a row past a line takes that row
    },
    // the vertical guide lines of the «Grid» page (EMU from the left edge): the margins and the indents on each side,
    // mirrored (36 ↔ 504pt, 51.2 ↔ 488.8, 76.2 ↔ 463.8, 86 ↔ 454.2). 86pt is the content edge beside a QR (p.47),
    // 488.8 the content edge beside a container's icon and the 2nd blue line under a Q question (p.42)
    guides: { right: [6400800, 6207759, 5890099, 5767788], left: [457200, 650240, 968228, 1091960] },
    // p.33–36 «Multiple Choice Questions» (every subject): the options in a row or in a column, each with the
    // bullet O (Avenir Next Arabic, the text's colour); the correct one blue bold, so its O is blue too
    // p.32 «Definitions»: the blue box 0.71 cm high (255600), 959944 wide for a short term (one width for every short
    // term of a page), 100800 between it and the definition (the guide's «spacing tool»), text 11 bold white, its line
    // 1F71DE. One line of definition: in the middle of the box's height; more lines: on its top. A term longer than a
    // third of the line: the definition goes under it, one row below (85039). English: the box on the left.
    // Only for definitions in the lesson's explanation, never in the questions.
    // p.31 «Lesson name»: 3 rows after it always; no picture beside it but a QR (Arabic: if the teacher asks); a new
    // lesson may start mid-page (same unit) but not in the last 20–30% of the page; a new unit on a new page
    lesson: { lowStart: 0.7 },
    pill: { h: 255600, w: 959944, gap: 100800, longFrac: 1 / 3, underGap: 85039, color: '1F71DE', sz: 1100 },
    choices: {
      bullet: { font: 'Avenir Next Arabic', char: 'O' },
      marL: 182880, indent: -182880,             // 0.2 inch hanging bullet
      lineH: 169277,                             // one line of 11pt, no insets
      correct: { color: '1F71DE', b: true },
      // p.35: «half of the content block for 2 answers, 1/3 for 3»; more than 3: by the content
      slots: { 2: 2, 3: 3, 4: 4 },
      // p.35–36: the choices start under the question's text (182880 in from the Q), on the guide lines of the
      // «Multiple Choice» slides: right edges (RTL) 6208717, 4776180, 3186117, 1680560, the last one ending on the
      // margin. 2 answers: lines 1 and 3; 3 answers: lines 1, 2, 3; 4: all four. LTR (English) is the mirror image.
      guides: [6208717, 4776180, 3186117, 1680560],
      use: { 2: [0, 2], 3: [0, 1, 2], 4: [0, 1, 2, 3] },
      // p.37: choices that are pictures: an O under each picture, the correct one a blue filled dot (Wingdings 2 U+F098)
      picCorrect: { font: 'Wingdings 2', char: '\uF098', color: '1F71DE' }
    },
    // p.33: parts of one question (not questions on their own): black ▪ (Wingdings §), hanging 182880, under the Q's text
    // p.38–39 «Answer lines»: the blank is underlined (between the brackets in «صح وخطأ»/«اكتب المصطلح», right after
    // the sentence in «أكمل»), the line grey (bg1 65% = A6A6A6 in the guide's XML), no line under ✓ / X. The right and
    // wrong marks are only Wingdings U+F0FC (✓) and X, never √. The answer box lies in front of its question.
    answerLine: { color: 'A6A6A6', check: { font: 'Wingdings', char: '\uF0FC' }, wrongChecks: '\u221A\u2713' },
    // p.44: a follow-up question inside an answer: the main answer bold blue with a blue ▪, the follow-up a red Q with
    // its words up to «:» bold red, and its answer regular blue
    followUp: { blue: '1F71DE', red: 'FF0000', dot: { font: 'Wingdings', char: '§' }, q: { font: 'UULA Sans Black', char: 'Q' }, marL: 182880, indent: -182880 },
    // p.50 «Arabic poetry»: the two halves of a verse in two columns at the same distance from the page's centre:
    // the first (right) between 5572504 and 4044950, the second (left) between 2822954 and 1267204 (the guide's
    // template lines); one tab between the halves, each verse ending on the same line
    poetry: { right: 5572504, half2: 2822954, left: 1267204 },
    related: { font: 'Wingdings', char: '§', marL: 182880, indent: -182880 },
    // p.25–28 «Basic Text»: Quran, hadith and the Arabic hand-writing fonts (every subject)
    // p.25: the Mushaf font, 13, for a verse in the green box (and «قال تعالى», the surah's name there too), or standing alone in a
    // table or a question. In the green box: line spacing 1.5 from two lines (lnSpcBox), 1 accepted on one line; the box on the
    // green box's top edge, its text by the book (iconGap: 45254 EMU between them in the guide). Outside: spacing kept.
    quran: { font: 'KFGQPC HAFS Uthmanic Script', sz: 1300, lnSpc: 100000, lnSpcBox: 150000, iconGap: 45254 },
    hadithMarks: { chars: '«»', font: 'Times New Roman' },                      // the quote marks of a hadith (p.26, p.108)
    // p.52–54 Images: a picture outside a container has a thin grey border, inside one none; pictures side by side
    // are aligned on their bottom edge (Align Bottom), whatever their heights
    // p.138–139 KSA (التحصيلي والقدرات): the answers tables at the end of the booklet, one per lesson; six columns of
    // 990000 (number DAE0E9 bold, its letter blue plain), the first rows the unit (A5AFBF, only in its first table)
    // and the lesson (CAD0D8 bold); one row between the tables of a unit, three before a new unit
    ksa: {
      answers: { cols: 3, colW: 990000, rowH: 255600, unit: 'A5AFBF', lesson: 'CAD0D8', num: 'DAE0E9', letter: '1F71DE', alt: 'F1F1F1', gapLesson: 1, gapUnit: 3 },
      letters: 'أبجد',
      // p.138: the options of a multiple choice question in boxes on the guide lines, each with its letter in a circle
      // at its reading side (172800, line 0.5 pt tx1 95%, the letter 11 black), 51549 from the text, 6109 under its top
      circle: { d: 172800, gap: 51549, dy: 6109, w: 6350, line: '0D0D0D', sz: 1100, bIns: 36000, lnSpc: 2200, spcBef: 600 }
    },
    // p.145 «Letter example»: the empty letter page of the Arabic booklets. A FBEBD3 box over the page under the
    // heading (792044 … 9048467), the lines of the letter in 11 black, the writing lines BFBFBF 0.5 pt (bg1 75%) from
    // the margin, 5743575 long, two guide rows apart, and a short line (2815389) before the closing
    letter: {
      box: { y: 792044, h: 8256423, fill: 'FBEBD3' },
      x: 503711, w: 5832850,
      lines0: [ // [text, y, align] (the guide's own sample text)
        ['بسم الله الرحمن الرحيم', 879753, 'ctr'],
        ['الكويت ، الخميس 3/ أكتوبر / 2019 م', 1204872, 'r'],
        ['أستاذي ومعلمي العزيز / ______________', 1519105, 'r'],
        ['(السلام عليكم ورحمة الله وبركاته .......... تحية طيبة وبعد )', 1833338, 'r'],
        ['أبعث إليكم بهذه الرسالة تعبيراً وتقديراً', 2169343, 'r']
      ],
      writing: { x: 457200, w: 5743575, y0: 2609347, last: 7898139, step: 2 * 85040, color: 'BFBFBF', w6350: 6350 },
      closing: ['وفي نهاية رسالتي أتمنى', 8196728, 'r'],
      shortLine: { x: 481264, y: 8332040, w: 2815389 },
      sender: ['المرسل: _________________', 8636542, 'l']
    },
    // p.83–94 «Design Guidelines by Document Type»: the exams (short and final)
    exam: {
      model: { color: '000000', b: true, sz: 1650 },   // p.85: «نموذج 1» at the top, as a topic name, black bold 16.5, numbers not words
      question: { color: '000000', b: true },          // p.86: «السؤال الأول» on its own line, black bold, three rows after
      // p.88: printed exams: «اسم المادة - النموذج الأول / الثاني» blue 22; the approved QR box at the end (src/examqr.js);
      // the date under the pages stays (updated to this school year)
      printTitle: { color: '1F71DE', b: true, sz: 2200 },
      // p.91: «بط الاختبارات» as a topic name (black bold 16.5) at the start; the date under the pages goes
      destroyTitle: { color: '000000', b: true, sz: 1650 },
      // the Zubda booklets (Zaher's image, 2026-12-21): no «تدرب وتفوق» box and no quiz QR; the video QRs stay
      questionRe: '^\\s*السؤال\\s+(الأول|الثاني|الثالث|الرابع|الخامس|السادس|السابع|الثامن|التاسع|العاشر)'
    },
    // p.103 (Arabic): the meanings of the words of a verse, in a table right under it: full content width, rows of
    // 255600 alternating F1F1F1 / white, two words a row, the word bold then «:» and its meaning plain, from the right
    wordsTable: { rowH: 255600, perRow: 2, sz: 1100, gapAbove: 66180 },
    // p.77: the unused cells in a bottom corner of a table: a diagonal pattern (bg1 85% on white); unused cells side by
    // side are merged into one («تُدمج لتظهر كمساحة واحدة»)
    unusedCell: { prst: 'wdUpDiag', fg: 'D9D9D9', bg: 'FFFFFF', merge: true },
    image: { border: { color: 'D9D9D9', w: 6350 } },
    // p.26–28: the Quran brackets, the verse separator and the Islamic honorifics are AGA Arabesque symbols
    // (Insert → Symbol); in the XML they are private-use characters with <a:sym typeface="AGA Arabesque"/>
    arabesque: {
      font: 'AGA Arabesque',
      open: '\uF029', close: '\uF028', sep: '\uF025',   // ﴿ … ﴾ around a verse (13 pt, as the verse), the separator between verses
      // the phrase as people type it: harakat, tatweel and the spaces (و سلم / وسلم) do not matter, ى = ي;
      // or the Unicode ligature
      honorifics: [                                       // 12 pt in the text of the explanation (p.28)
        { say: ['صلى الله عليه و سلم', 'ﷺ'], ch: '\uF072' },
        { say: ['رضي الله عنها', 'رضي الله عنه'], ch: '\uF074' },
        { say: ['عز و جل', 'ﷻ'], ch: '\uF055' }
      ]
    },
    ruqaa: { font: 'Aref Ruqaa', sz: 1600 }, naskh: { font: 'Traditional Arabic', sz: 1600 },   // p.29–30: size 16 (Zaher: Arabic, Islamic, Quran)
    // p.96–137 «Subjects Exceptions»: what each subject does differently from the general rules.
    // Text styles: color, b (bold), i (italic), font, sz, algn, rtl, lnSpc; «only: 'latin'» = only the Latin letters,
    // digits and symbols of the text (a formula inside an Arabic sentence).
    subjects: {
      math: {
        pages: '122–129',
        // p.122: the language of the numbers and symbols, by grade
        numerals: [{ lang: 'ar', ar: 'الرياضيات – الصفوف 6، 7، 8، 9' }, { lang: 'ar', ar: 'الإحصاء – الصفان 11، 12' }, { lang: 'en', ar: 'الرياضيات – الصفوف 10، 11، 12' }],
        questionGapRows: [5, 6],                  // p.122: an exception to the 3 rows between questions (or as the teacher sets)
        example: { color: '000000', b: true, q: true }     // p.129 (Presentation22): the box gets its Q too: «مثال / حاول أن تحل / تحقق من فهمك» tied to one question: black bold, with Q
      },
      physics: {
        pages: '117–120',
        givens: { color: '00B050' }, law: { color: 'FE00FE' }, subst: { color: '1F71DE' },   // p.117: givens · the law used · substitution and result
        values: { b: true, only: 'latin' },      // p.118: numbers, values and symbols in the question text are bold
        // p.118 (Presentation21) rule 4: numbers, letters and symbols written with Equation are not italic
        upright: { upright: true },
        // p.119: in the no-answers copy a problem's solution goes away whole, with no writing lines (the written answers get lines)
        problemsNoLines: true
      },
      chemistry: {
        pages: '114–115',
        formula: { font: 'Times New Roman', only: 'latin', chem: true },   // p.114: formulas, symbols and English words: Times New Roman
        sub: -25000, sup: 30000,                               // p.115: H₂O, ₁H (subscript) and 1s² (superscript) as in the guide's XML
        inQuestion: { b: true, only: 'latin' },                // p.114: formulas in the question text: bold
        spaceAround: true                                      // p.115: one space before and after a formula in Arabic text
      },
      science: {
        pages: '131–135',
        head: { color: '000000', b: true, q: 'sci' },   // p.131–133: «استكشف», «الملاحظة», «الاستنتاج»: black bold; Q by the rules (Presentation23)
        givens: { b: true, only: 'latin' }        // p.135: the givens in the question text are bold
      },
      arabic: {
        pages: '98–103',
        harakat: { lnSpc: 150000, skipQuestion: true },
        // p.99 (Presentation18): «دلالة التعبير، الاستنتاج، الكلمة الدالة على الجمال، فائدة نحوية، الشرح والبيان، إضاءة»
        // go in the yellow note box, the phrase as its heading (black bold 11) and the explanation under it
        noteHeads: ['دلالة التعبير:', 'الاستنتاج:', 'الكلمة الدالة على الجمال:', 'فائدة نحوية:', 'الشرح والبيان:', 'إضاءة:'],               // p.98: text with diacritics in the green box and in answers; questions stay 1
        noteTitles: ['دلالة التعبير', 'الاستنتاج', 'الكلمة الدالة على الجمال', 'فائدة نحوية', 'الشرح والبيان', 'إضاءة'],   // p.99: in the yellow note
        verse: { color: '000000', b: true },      // p.103: the verse: black bold, numbered; its explanation one row under the words table
        verseGapRows: 3                           // p.103: three rows between the end of an explanation and the next verse
      },
      islamic: {
        pages: '108–112',
        evidence: { color: '000000', i: true, evidenceOf: true },   // evidenceOf: its indent and its no-answers rule (p.109–110)   // p.108: extra explanation and evidence: black italic, under the answer, one row apart
        mainAnswer: { color: '1F71DE', b: true }, // p.108: the main answer: blue bold
        evidenceGapRows: 1
      },
      english: {
        pages: '105–106',
        // p.105: the Arabic translation, aligned right, in UULA Sans (Presentation19: «وبخط UULA Sans»)
        trHead: { font: 'UULA Sans', color: 'FF0000', b: true, algn: 'r', rtl: true },      // headings and questions: dark red (as the heading) or plain black
        trQuestion: { font: 'UULA Sans', color: '000000', algn: 'r', rtl: true },
        trAnswer: { font: 'UULA Sans', color: '1F71DE', i: true, algn: 'r', rtl: true },    // written answers: blue italic
        trChoice: { font: 'UULA Sans', color: '000000', i: true, algn: 'r', rtl: true },    // multiple-choice options (the correct one too): black italic
        writingLine: { color: '1F71DE', w: 6350 }                        // p.106: the line between the essay outline and the essay
      }
    }
  };
})();
