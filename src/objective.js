// UULA Restyle — objective questions in a table (the booklet design of 2026-12):
//   «صح وخطأ»: a table of three columns — the two answer letters on the left, the numbered statement on the right;
//              rows alternate F1F1F1 / FFFFFF, borders D9D9D9 0.5pt.
//   «اختيار من متعدد»: a table of two rows — the numbered question across the whole width (CAD0D8), the choices
//              under it in equal cells (FFFFFF).
// Two looks, by the options direction:
//   ltr (math booklets): letters a / b, choices ⓐ ⓑ ⓒ ⓓ from the left as bullets of their cells;
//   rtl (Arabic booklets): letters أ / ب, choices from the right, each letter in a drawn circle (أ ب ج د).
// Nothing selected → a new table under the last object; a selection → its question / statements move into the table.
const UOBJ = (() => {
'use strict';
const { PT, ROW, M, NS } = UR;
const U = UR.util;
const { kid, kids, desc } = U;
const AR = /[؀-ۿݐ-ݿﭐ-﷿ﹰ-﻿]/;
// the question row of every choice table (and a suspended question): its own shade, apart from the choices (Zaher 2026-12-10)
const QHEAD = SG.color.tableMainRow;   // the question row: CAD0D8 as every main row in SG 4.4 (Zaher 2026-12-21; was CBD0D7, before that F1F1F1)
const LAT = ['a', 'b', 'c', 'd', 'e', 'f'], ARL = ['أ', 'ب', 'ج', 'د', 'هـ', 'و'], CIRL = ['ⓐ', 'ⓑ', 'ⓒ', 'ⓓ', 'ⓔ', 'ⓕ'];
const ROWH = 255600, CHOICE_H = 255600, PAD = 36000, CIRC_D = 129600;
const LETTER_W = 0.1026;
const PEND_RE = /^\s*معل[ّ]?ق\s*[.:]?\s*$/;                 // each answer-letter column of «صح وخطأ» (609475 of 5940001 in the booklet)
const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const BORD = ['lnL', 'lnR', 'lnT', 'lnB'].map(k => '<a:' + k + ' w="6350"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:' + k + '>').join('');
const SPC = '<a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft>';
const FONT = '<a:latin typeface="UULA Sans"/><a:cs typeface="UULA Sans"/>';
const rPr = (ar, c) => '<a:rPr lang="' + (ar ? 'ar-KW' : 'en-US') + '" sz="1100" b="0" dirty="0"><a:solidFill><a:srgbClr val="' + (c || '000000') + '"/></a:solidFill>' + FONT + '</a:rPr>';
const endX = ar => '<a:endParaRPr lang="' + (ar ? 'ar-KW' : 'en-US') + '" sz="1100" dirty="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>' + FONT + '</a:endParaRPr>';
const runX = (t, ar) => '<a:r>' + rPr(ar) + '<a:t>' + esc(t) + '</a:t></a:r>';
let NID = 7000;
const nid = () => String(NID++);

// ---------- paragraph properties ----------
// the question number: red «n.» before the text, as the booklet (each cell its own list, so the number is written in startAt)
const numPPr = (n, ar) => '<a:pPr marL="183600" indent="-183600" algn="' + (ar ? 'r' : 'l') + '" rtl="' + (ar ? 1 : 0) + '">' + SPC
  + '<a:buClr><a:srgbClr val="FF0000"/></a:buClr><a:buSzPct val="100000"/><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"' + (n > 1 ? ' startAt="' + n + '"' : '') + '/></a:pPr>';
const contPPr = ar => '<a:pPr marL="183600" indent="0" algn="' + (ar ? 'r' : 'l') + '" rtl="' + (ar ? 1 : 0) + '">' + SPC + '<a:buNone/></a:pPr>';
// a choice: ⓐ as the bullet of its cell (ltr), or room on the right for the drawn circle (rtl)
// (the paragraph reads from the side of the layout: right-to-left or left-to-right)
const choicePPr = (k, rtl, ar) => ar
  ? '<a:pPr marL="180000" indent="0" algn="' + (rtl ? 'r' : 'l') + '" rtl="' + (rtl ? 1 : 0) + '">' + SPC + '<a:buNone/></a:pPr>'
  : '<a:pPr marL="171450" marR="0" indent="-171450" algn="' + (rtl ? 'r' : 'l') + '" rtl="' + (rtl ? 1 : 0) + '">' + SPC + '<a:buClrTx/><a:buSzTx/><a:buFont typeface="MS Gothic" panose="020B0609070205080204" pitchFamily="49" charset="-128"/><a:buChar char="' + (CIRL[k] || String.fromCharCode(0x24D0 + k)) + '"/></a:pPr>';
const ctrP = (t, ar) => '<a:p><a:pPr marL="0" indent="0" algn="ctr" rtl="' + (ar ? 1 : 0) + '">' + SPC + '<a:buNone/></a:pPr>' + runX(t, ar) + endX(ar) + '</a:p>';

function tcX(paras, fill, o) {
  o = o || {};
  return '<a:tc' + (o.span ? ' gridSpan="' + o.span + '"' : '') + (o.rowSpan ? ' rowSpan="' + o.rowSpan + '"' : '') + (o.hMerge ? ' hMerge="1"' : '') + (o.vMerge ? ' vMerge="1"' : '') + '><a:txBody><a:bodyPr/><a:lstStyle/>' + paras + '</a:txBody>'
    + '<a:tcPr ' + (o.dm ? '' : 'marL="72000" marR="72000" ') + 'marT="0" marB="0" anchor="ctr">' + BORD + (o.fillX || '<a:solidFill><a:srgbClr val="' + fill + '"/></a:solidFill>') + '</a:tcPr></a:tc>';
}
function frameX(name, x, y, ws, trs, h, rtlTbl) {
  const cw = ws.reduce((a, b) => a + b, 0);
  return '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="' + nid() + '" name="' + esc(name) + '"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
    + '<p:xfrm><a:off x="' + Math.round(x) + '" y="' + Math.round(y) + '"/><a:ext cx="' + cw + '" cy="' + Math.round(h) + '"/></p:xfrm>'
    + '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr' + (rtlTbl ? ' rtl="1"' : '') + ' bandRow="1"/><a:tblGrid>'
    + ws.map(w => '<a:gridCol w="' + w + '"/>').join('') + '</a:tblGrid>' + trs + '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
}
function circleX(letter, x, y) {
  return '<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="UULA Choice Circle"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(x) + '" y="' + Math.round(y) + '"/><a:ext cx="' + CIRC_D + '" cy="' + CIRC_D + '"/></a:xfrm>'
    + '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="6350"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr>'
    + '<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="1" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="ctr" rtl="1"><a:buNone/></a:pPr>'
    + '<a:r><a:rPr lang="ar-KW" sz="800" b="0" dirty="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>' + FONT + '</a:rPr><a:t>' + letter + '</a:t></a:r></a:p></p:txBody></p:sp>';
}
// widths that add up exactly to the content width
function widths(CW, fr) { const ws = fr.map(f => Math.round(f * CW)); ws[ws.length - 1] = CW - ws.slice(0, -1).reduce((a, b) => a + b, 0); return ws; }

// height of a cell's text (an estimate; PowerPoint grows the row if it needs more)
function textH(paras, w) {
  const d = UR.parseXml('<p:sp ' + XMLNS() + '><p:txBody><a:bodyPr tIns="0" bIns="0"/>' + paras + '</p:txBody></p:sp>');
  return U.estimateText(d.documentElement, w);
}
const XMLNS = () => 'xmlns:a="' + NS.a + '" xmlns:p="' + NS.p + '" xmlns:r="' + NS.r + '" xmlns:m="' + NS.m + '" xmlns:a14="' + NS.a14 + '" xmlns:mc="' + NS.mc + '"';

// ---------- the two tables ----------
// st: { rows: [{ paras (with number), pics: [{w,h}] }], rtl, n0 } → { xml, h, rowsH, picAt: [{row, x, y}] }
function tfTable(W, y, st) {
  // right-to-left: the letters on the left, the statement on the right; left-to-right: the statement on the left, the letters on the right
  const X = st.x0 != null ? st.x0 : M, CW = st.cw || W - 2 * M, ws = widths(CW, st.rtl ? [LETTER_W, LETTER_W, 1 - 2 * LETTER_W] : [1 - 2 * LETTER_W, LETTER_W, LETTER_W]);
  const L = st.rtl ? (st.ar ? ['ب', 'أ'] : ['a', 'b']) : (st.ar ? ['أ', 'ب'] : ['a', 'b']);
  const sw = st.rtl ? ws[2] : ws[0], sx = st.rtl ? X + ws[0] + ws[1] : X;
  let trs = '', h = 0; const rowsH = [], picAt = [];
  st.rows.forEach((r, ri) => {
    const fill = ri % 2 ? 'FFFFFF' : 'F1F1F1';
    const picW = r.pics.reduce((s, p) => s + p.w + PAD, 0);
    const rh = Math.max(ROWH, textH(r.paras, sw - 144000 - picW), ...r.pics.map(p => p.h + 2 * PAD));
    // the pictures of a statement: in its cell, on the side away from the text
    let px = st.rtl ? sx + PAD : sx + sw - PAD;
    // a statement that is only a picture: right after the red number, at the start of the cell
    if (r.picOnly) px = st.rtl ? sx + sw - 420000 - picW + PAD : sx + 420000 + picW;
    for (const p of r.pics) { if (!st.rtl) px -= p.w; picAt.push({ x: px, y: y + h + (rh - p.h) / 2, p }); if (st.rtl) px += p.w + PAD; else px -= PAD; }
    // a suspended statement («n. معلق»): no letters — one cell across the whole row (Zaher 2026-12-10)
    if (r.pend) {
      const emp = tcX('<a:p>' + endX(st.rtl) + '</a:p>', fill, { hMerge: 1 });
      trs += '<a:tr h="' + Math.round(rh) + '">' + tcX(r.paras, fill, { span: 3 }) + emp + emp + '</a:tr>';
      rowsH.push(rh); h += rh; return;
    }
    const letters = tcX(ctrP(L[0], st.ar), fill) + tcX(ctrP(L[1], st.ar), fill);
    trs += '<a:tr h="' + Math.round(rh) + '">' + (st.rtl ? letters + tcX(r.paras, fill) : tcX(r.paras, fill) + letters) + '</a:tr>';
    rowsH.push(rh); h += rh;
  });
  return { xml: frameX('UULA True False Table', X, y, ws, trs, h, false), h, rowsH, picAt, circles: [] };
}
// st: { stem (paras with number), choices: [paras], stemPics, choicePics, rtl }
// st.grid (optional): the choice rows as they lie on the slide, each a list of cells from left to right { paras, k (letter) };
// without it the choices make one row, from the right (rtl) or from the left (ltr)
function mcqTable(W, y, st) {
  // every row of choices in the order of its letters, from the right (rtl) or from the left (ltr) (Zaher 2026-12-13)
  if (st.grid) st.grid = st.grid.map(r => { const cs = r.filter(Boolean).sort((a, b) => st.rtl ? b.k - a.k : a.k - b.k); let j = 0; return r.map(c => c ? cs[j++] : null); });
  // st.x0 / st.cw: a narrower table beside a picture (the picture stays where it is)
  const X = st.x0 != null ? st.x0 : M, CW = st.cw || W - 2 * M;
  let grid = st.grid;
  if (!grid) {
    const n = Math.max(2, st.choices.length);
    grid = [Array.from({ length: n }, (_, i) => { const k = st.rtl ? n - 1 - i : i; const ch = st.choices[k]; return { k, paras: ch ? ch.paras : null, rtl: ch ? ch.rtl : st.rtl, pic: st.choicePics[k] || null }; })];
  }
  const n = Math.max(...grid.map(r => r.length));
  const ws = widths(CW, Array(n).fill(1 / n)), cw = ws[0];
  const picW = st.stemPics.reduce((s, p) => s + p.w + PAD, 0);
  const h0 = Math.max(ROWH, textH(st.stem, CW - 182880 - picW), ...st.stemPics.map(p => p.h + 2 * PAD));
  const hs = grid.map(r => Math.max(CHOICE_H, ...r.map(c => c && c.paras ? textH(c.paras, cw - 182880 - (st.ar ? 180000 : 171450)) : 0), ...r.map(c => c && c.pic ? c.pic.h + 2 * PAD : 0)));
  const picAt = [], circles = [];
  let px = st.rtl ? X + PAD : X + CW - PAD;
  // the question is only a picture: it sits right after the red number, at the start of the row
  if (st.picOnly) px = st.rtl ? X + CW - 420000 - picW + PAD : X + 420000 + picW;
  for (const p of st.stemPics) { if (!st.rtl) px -= p.w; picAt.push({ x: px, y: y + (h0 - p.h) / 2, p }); if (st.rtl) px += p.w + PAD; else px -= PAD; }
  const cellX = i => X + ws.slice(0, i).reduce((a, b) => a + b, 0);
  const total = h0 + hs.reduce((a, b) => a + b, 0);
  let ry = y + h0, trs = '';
  const merged = Array.from({ length: n - 1 }, () => tcX('<a:p>' + endX(st.rtl) + '</a:p>', QHEAD, { hMerge: 1, dm: 1 })).join('');
  trs += '<a:tr h="' + Math.round(h0) + '">' + tcX(st.stem, QHEAD, { span: n, dm: 1 }) + merged + '</a:tr>';
  // the cells are written left to right (no right-to-left table: every reader shows it the same way)
  grid.forEach((row, ri) => {
    const h = hs[ri];
    // the choice rows alternate white / F1F1F1 under the question row (as the booklet's 2×2 questions)
    const fill = ri % 2 ? 'F1F1F1' : 'FFFFFF';
    let tr = '<a:tr h="' + Math.round(h) + '">';
    for (let i = 0; i < n; i++) {
      const c = row[i], cx = cellX(i), w = ws[i];
      if (!c) { tr += tcX('<a:p>' + endX(st.rtl) + '</a:p>', fill, { dm: 1 }); continue; }
      // each choice reads from its own side: Arabic from the right, an equation or English from the left (as the booklets)
      // Arabic letters (drawn circles): every letter at the start of the chosen direction, whatever the answer is (Zaher 2026-12-13)
      const cr = st.ar ? st.rtl : c.rtl != null ? c.rtl : st.rtl;
      tr += tcX(c.paras || ('<a:p>' + choicePPr(c.k, cr, st.ar) + endX(cr) + '</a:p>'), fill, { dm: 1 });
      // a picture answer starts beside its letter, as a text answer does
      if (c.pic) picAt.push({ x: cr ? cx + w - 252000 - 36000 - c.pic.w : cx + 252000 + 36000, y: ry + (h - c.pic.h) / 2, p: c.pic });
      // Arabic letters: each in a drawn circle at the start of its cell (the right side, or the left side in left-to-right);
      // fromBottom: where its middle is, measured from the bottom of the table (the question row may grow in PowerPoint)
      if (st.ar) circles.push({ letter: ARL[c.k] || ARL[0], x: cr ? cx + w - 72000 - CIRC_D : cx + 72000, y: ry + (h - CIRC_D) / 2, fromBottom: (y + total) - (ry + h / 2) });
    }
    trs += tr + '</a:tr>'; ry += h;
  });
  return { xml: frameX('UULA Choice Table', X, y, ws, trs, total, false), h: total, rowsH: [h0, ...hs], picAt, circles };
}

// a suspended question («n. معلق», no choices): a table of one gray row, as the booklet
function pendTable(W, y, paras) {
  const CW = W - 2 * M;
  const trs = '<a:tr h="' + ROWH + '">' + tcX(paras, QHEAD, { dm: 1 }) + '</a:tr>';
  return { xml: frameX('UULA Pending Question', M, y, [CW], trs, ROWH, false), h: ROWH, rowsH: [ROWH], picAt: [], circles: [] };
}

// a matching table «اختر من القائمة (2) ما يناسب كل تمرين في القائمة (1)», as the booklet (MA12S2 2026-12):
// header row CAD0D8 bold «(2)» (narrow, 24%) and «(1)»; the exercises of list (1) numbered in red, one per row
// (white / F1F1F1 / white …); the answers of list (2) in one merged cell beside them, one under another
const MATCH_W = 0.2415, MATCH_HEAD = 339291;
function matchTable(W, y, st) {
  const X = st.x0 != null ? st.x0 : M, CW = st.cw || W - 2 * M, ws = widths(CW, st.rtl ? [MATCH_W, 1 - MATCH_W] : [1 - MATCH_W, MATCH_W]);
  const head = [tcX(ctrP('(2)', true).replace('<a:rPr lang="ar-KW" sz="1100" b="0"', '<a:rPr lang="ar-KW" sz="1100" b="1"'), 'CAD0D8'), tcX(ctrP('(1)', true).replace('<a:rPr lang="ar-KW" sz="1100" b="0"', '<a:rPr lang="ar-KW" sz="1100" b="1"'), 'CAD0D8')];
  let trs = '<a:tr h="' + MATCH_HEAD + '">' + (st.rtl ? head.join('') : head.reverse().join('')) + '</a:tr>';
  const n = st.items.length;
  const optP = st.optParas ? st.optParas.join('') : st.opts.map((t, k) => '<a:p><a:pPr marL="0" indent="0" algn="ctr" rtl="' + (st.rtl ? 1 : 0) + '">' + SPC + '<a:buNone/></a:pPr>' + runX((st.ar ? ARL[k] + ') ' : CIRL[k] + ' ') + t, st.rtl) + endX(st.rtl) + '</a:p>').join('');
  const rowsH = [MATCH_HEAD]; let h = MATCH_HEAD;
  st.items.forEach((paras, k) => {
    const fill = k % 2 ? 'F1F1F1' : 'FFFFFF';
    const rh = Math.max(MATCH_HEAD, textH(paras, (st.rtl ? ws[1] : ws[0]) - 144000 - 183600));
    const opt = k === 0 ? tcX(optP, 'FFFFFF', { rowSpan: n }) : tcX('<a:p>' + endX(st.rtl) + '</a:p>', 'FFFFFF', { vMerge: 1 });
    const item = tcX(paras, fill);
    trs += '<a:tr h="' + Math.round(rh) + '">' + (st.rtl ? opt + item : item + opt) + '</a:tr>';
    rowsH.push(rh); h += rh;
  });
  return { xml: frameX('UULA Matching Table', X, y, ws, trs, h, false), h, rowsH, picAt: [], circles: [] };
}

// ---------- which look: Latin letters (ltr) or Arabic letters (rtl) ----------
// the options-direction switch decides; «auto»: the answer letters already on the slide (cells / circles «a» «b» against
// «أ» «ب»), otherwise the text itself: math booklets are full of Latin letters (x, y, f …), Arabic booklets have almost none
function styleOf(xml, dirOpt) {
  if (dirOpt === 'rtl' || dirOpt === 'ltr') return dirOpt;
  const body = xml.replace(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g, '');
  const t = [...body.matchAll(/<(?:a|m):t>([^<]*)<\/(?:a|m):t>/g)].map(m => m[1]);
  const one = t.map(s => s.trim());
  const lat = one.filter(s => /^[a-dA-D]$/.test(s)).length, ar = one.filter(s => /^(أ|ب|ج|د|جـ)$/.test(s)).length;
  if (lat + ar >= 2) return ar > lat ? 'rtl' : 'ltr';
  const all = t.join('');
  const nl = (all.match(/[A-Za-z]|[\u{1D400}-\u{1D7FF}]/gu) || []).length, na = (all.match(/[\u0600-\u06FF]/g) || []).length;
  return na && nl < na * 0.1 ? 'rtl' : 'ltr';
}
// the layout (right-to-left / left-to-right) and the letters (أ ب ج د / a b c d) are chosen apart:
// dir 'auto' → right-to-left when the text is Arabic; letters 'auto' → as the booklet (styleOf)
function lookOf(xml, o) {
  const body = xml.replace(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g, '');
  const rtl = o.dir === 'rtl' ? true : o.dir === 'ltr' ? false : /[\u0600-\u06FF]/.test([...body.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map(m => m[1]).join('')) || !/<a:t>/.test(body);
  const ar = o.letters === 'ar' ? true : o.letters === 'lat' ? false : styleOf(xml, 'auto') === 'rtl';
  return { rtl, ar };
}
// the last question number on a slide (numbered cells / paragraphs of the objective questions); 0 = none
function lastNum(xml) {
  const doc = UR.parseXml(xml);
  let mx = 0;
  for (const txb of [...desc(doc, 'a', 'txBody'), ...desc(doc, 'p', 'txBody')]) {
    let k = 0;
    for (const p of kids(txb, 'p', 'a')) {
      const pPr = kid(p, 'pPr', 'a'), an = pPr && kid(pPr, 'buAutoNum', 'a');
      if (!an || !/arabicPeriod|arabicParenR/.test(an.getAttribute('type') || '')) continue;
      if (!paraTxt(p).trim() && !desc(p, 'm', 'oMath').length) continue;
      mx = Math.max(mx, (+an.getAttribute('startAt') || 1) + k); k++;
    }
  }
  return mx;
}
const paraTxt = p => [...desc(p, 'a', 't'), ...desc(p, 'm', 't')].map(t => t.textContent).join('');

// ---------- the red instruction line above a new table (as the booklet: bold red 11, the letters in red circles) ----------
// measured from the booklet: the line's box spans the content width, right-aligned; the circles (214593) sit at fixed
// distances from its right edge (the words are always the same); the table starts 247914 under the line's top
const INSTR_H = 169277, INSTR_GAP = 247914, INSTR_D = 214593, INSTR_UP = 34094;
const INSTR_TF = ['ظلل        إذا كانت العبارة صحيحة و', '        إذا كانت العبارة خاطئة'], INSTR_MCQ = 'ظلل رمز الدائرة الدال على الإجابة الصحيحة :';
const INSTR_MATCH = 'اختر من القائمة (2) ما يناسب كل تمرين في القائمة (1)';
const redR = (t, lang) => '<a:r><a:rPr lang="' + (lang || 'ar-EG') + '" sz="1100" b="1" dirty="0"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>' + FONT + '</a:rPr><a:t xml:space="preserve">' + esc(t) + '</a:t></a:r>';
// Zaher 2026-12-22: the two letters are written in the line's own text, each in its circle (ⓐ ⓑ), not drawn circles
// over it; Arabic letters have no circled character, so the letter takes the combining circle U+20DD
function instrTF(ar) {
  const c = l => ar ? l + '\u20DD' : l;
  return redR('ظلل ') + redR(ar ? c('أ') : 'ⓐ', ar ? 'ar-KW' : 'en-US') + redR(' إذا كانت العبارة صحيحة و ') + redR(ar ? c('ب') : 'ⓑ', ar ? 'ar-KW' : 'en-US') + redR(' إذا كانت العبارة خاطئة');
}
function instrX(kind, W, y, ar) {
  const CW = W - 2 * M;
  let x = '<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="UULA Objective Instruction"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + M + '" y="' + Math.round(y) + '"/><a:ext cx="' + CW + '" cy="' + INSTR_H + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
    + '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:pPr marR="0" algn="r" rtl="1">' + SPC + '<a:buNone/></a:pPr>'
    + (kind === 'tf' ? (ar ? redR(INSTR_TF[0]) + redR(INSTR_TF[1]) : instrTF(false)) : redR(kind === 'match' ? INSTR_MATCH : INSTR_MCQ))
    + '<a:endParaRPr lang="ar-KW" sz="1100" b="1" dirty="0"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>' + FONT + '</a:endParaRPr></a:p></p:txBody></p:sp>';
  // Arabic letters: no font has a circled أ/ب, and U+20DD broke on Mac PowerPoint (2026-12-22), so the drawn circles stay;
  // Latin letters are written ⓐ ⓑ in the line's own text (Zaher 2026-12-22)
  if (kind === 'tf' && ar) [[488823, ar ? 'أ' : 'a'], [2215388, ar ? 'ب' : 'b']].forEach(([off, l]) => {
    x += '<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="UULA Instruction Circle"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + (M + CW - off) + '" y="' + Math.round(y - INSTR_UP) + '"/><a:ext cx="' + INSTR_D + '" cy="' + INSTR_D + '"/></a:xfrm>'
      + '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></p:spPr>'
      + '<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="ctr"><a:buNone/></a:pPr>' + redR(l, ar ? 'ar-KW' : 'en-US') + '</a:p></p:txBody></p:sp>';
  });
  return x;
}

// a true/false line written by the 2026-12-22 build with combining circles (أ⃝ ب⃝, broken on Mac PowerPoint): back to
// the booklet's spaced text and two drawn circles at their places from the line's right edge; null when there is none
function fixInstr(xml) {
  let n = 0;
  const out = xml.replace(/<p:sp>(?:(?!<\/p:sp>)[\s\S])*?\u20DD[\s\S]*?<\/p:sp>/g, sp => {
    if (!/ظلل/.test(sp)) return sp;
    const off = /<a:off x="(-?\d+)" y="(-?\d+)"\/>/.exec(sp), ext = /<a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(sp);
    if (!off || !ext) return sp;
    const right = +off[1] + +ext[1], y = +off[2];
    n++;
    const fixed = sp.replace(/(<\/a:pPr>)[\s\S]*?(<a:endParaRPr)/, (m, a, b) => a + redR(INSTR_TF[0]) + redR(INSTR_TF[1]) + b);
    return fixed + [[488823, 'أ'], [2215388, 'ب']].map(([d, l]) => '<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="UULA Instruction Circle"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + (right - d) + '" y="' + Math.round(y - INSTR_UP) + '"/><a:ext cx="' + INSTR_D + '" cy="' + INSTR_D + '"/></a:xfrm>'
      + '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></p:spPr>'
      + '<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="ctr"><a:buNone/></a:pPr>' + redR(l, 'ar-KW') + '</a:p></p:txBody></p:sp>').join('');
  });
  return n ? out : null;
}

// ---------- new tables (nothing selected) ----------
// placeholders as the booklet; numbers continue the slide's (or the previous slide's) last number
function insert(pkg, kind, o) {
  if (!o.box) { const fx = fixInstr(pkg.files.slide); if (fx) pkg = Object.assign({}, pkg, { files: Object.assign({}, pkg.files, { slide: fx }) }); }
  // o.box (Zaher 2026-12-21: «أحدد الصورة وأدرج الجدول»): beside a selected picture or grouped shape: the table is
  // drawn for the room's width, then moved there, its top on the picture's top (SG 4.4 p.73, p.76)
  if (o.box) {
    const b = o.box, d0 = UR.parseXml(pkg.files.slide);
    // the selected pictures out while the table is made (nothing pushes them), back in after it
    const picEls = U.topItems(d0).filter(el => / #ursel$/.test((U.cnvOf(U.core(el)) || { getAttribute: () => '' }).getAttribute('name') || ''));
    picEls.forEach(el => el.parentNode.removeChild(el));
    // what the slide had before: everything else is new and moves into the room (by id: the selected picture may have had
    // the highest id, so the new ids could start lower; the red line stayed at the margin, Design test 2026-12-22)
    const before = new Set(U.topItems(d0).map(el => (U.cnvOf(U.core(el)) || { getAttribute: () => '' }).getAttribute('id')));
    const sub = Object.assign({}, pkg, { files: Object.assign({}, pkg.files, { slide: UR.serialize(d0) }), slideW: b.w + 2 * UR.M, boxTop: b.top });
    const r = insert(sub, kind, Object.assign({}, o, { box: null }));
    const doc2 = UR.parseXml(r.xml), dx = Math.round(b.x - UR.M);
    const tree2 = U.spTreeOf(doc2);
    for (const el of picEls) {
      const c = doc2.importNode(el, true), n = U.cnvOf(U.core(c));
      if (n) n.setAttribute('name', (n.getAttribute('name') || '').replace(/ #ursel$/, ''));
      tree2.appendChild(c);
    }
    for (const el of U.topItems(doc2)) {
      const n = U.cnvOf(U.core(el)); if (!n || before.has(n.getAttribute('id')) || / #ursel$/.test(n.getAttribute('name') || '') || picEls.some(p => (U.cnvOf(U.core(p)) || { getAttribute: () => '' }).getAttribute('id') === n.getAttribute('id'))) continue;
      for (const xf of [U.xfrmOf(U.core(el))].filter(Boolean)) { const off = U.kid(xf, 'off', 'a'); if (off) off.setAttribute('x', String(+off.getAttribute('x') + dx)); }
    }
    return Object.assign(r, { xml: UR.serialize(doc2) });
  }
  const W = pkg.slideW, doc = UR.parseXml(pkg.files.slide);
  NID = U.maxId(doc) + 700;
  const { rtl, ar } = lookOf(pkg.files.slide + (o.prevXml || ''), o);
  let n0 = lastNum(pkg.files.slide) || o.prevNum || 0;
  const ft = pkg.boxTop != null ? { top: pkg.boxTop, empty: true } : URT.freeTop(pkg, 1, false);
  const top0 = ft.empty ? ft.top : U.snapUp(ft.top);
  // the instruction line once per slide (not when the slide already has one)
  const allT = [...pkg.files.slide.matchAll(/<a:t[^>]*>([^<]*)<\/a:t>/g)].map(m => m[1]).join('');
  const hasInstr = kind === 'match' ? /اختر من القائمة/.test(allT) : /ظلل/.test(allT);
  const head = o.instr === false || hasInstr ? '' : instrX(kind, W, top0 + INSTR_UP, ar);
  const top = head ? top0 + INSTR_UP + INSTR_GAP : top0;
  let t;
  if (kind === 'match') {
    t = matchTable(W, top, { rtl, ar, items: [0, 1, 2].map(k => '<a:p>' + numPPr(n0 + k + 1, rtl) + runX(rtl ? 'اكتب التمرين هنا' : 'Exercise', rtl) + endX(rtl) + '</a:p>'),
      opts: [0, 1, 2, 3].map(() => rtl ? 'خيار' : 'Option') });
  } else if (kind === 'tf') {
    t = tfTable(W, top, { rtl, ar, rows: [0, 1, 2].map(k => ({ pics: [], paras: '<a:p>' + numPPr(n0 + k + 1, rtl) + runX(rtl ? 'اكتب العبارة هنا.' : 'Statement', rtl) + endX(rtl) + '</a:p>' })) });
  } else {
    const ph = rtl ? 'خيار' : 'Option';
    t = mcqTable(W, top, { rtl, ar, stemPics: [], choicePics: [],
      stem: '<a:p>' + numPPr(n0 + 1, rtl) + runX(rtl ? 'اكتب نص السؤال هنا؟' : 'Question', rtl) + endX(rtl) + '</a:p>',
      choices: [0, 1, 2, 3].map(k => ({ rtl, paras: '<a:p>' + choicePPr(k, rtl, ar) + runX(ph, rtl) + endX(rtl) + '</a:p>' })) });
  }
  return finish(pkg, doc, t, [], { top, rtl, ar, head });
}

// ---------- the selection into a table ----------
// a leading number written as text («6.» «6 -» «(6)» «٦-»); a leading answer letter («ⓐ» «a)» «(أ)» «ب-» …)
const NUM_RE = /^[\s‏‎]*(?:\(?([0-9٠-٩]{1,3})\s*[\.\-\)–]|\(([0-9٠-٩]{1,3})\))[\s‏‎]*/;
const LET_RE = /^[\s‏‎]*(?:[ⓐ-ⓩ]|\(?(?:[a-fA-F]|أ|ب|جـ|ج|د|هـ)\s*[\)\-–\.]|\((?:[a-fA-F]|أ|ب|جـ|ج|د|هـ)\))[\s‏‎]*/;
const digits = s => +String(s).replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d));
// cut a pattern from the start of the paragraph's first text run(s); returns the match or null
function cutLead(p, re) {
  const ts = desc(p, 'a', 't').filter(t => !inMath(t));
  if (!ts.length) return null;
  let full = '', k = 0;
  for (const t of ts) full += t.textContent;
  const m = re.exec(full); if (!m || !m[0]) return null;
  let left = m[0].length;
  for (const t of ts) { if (!left) break; const s = t.textContent, c = Math.min(left, s.length); t.textContent = s.slice(c); left -= c; k++; }
  return m;
}
function inMath(el) { for (let e = el.parentNode; e; e = e.parentNode) if (e.namespaceURI === NS.m || (e.localName === 'm' && e.namespaceURI === NS.a14)) return true; return false; }
const normL = s => (s || '').normalize('NFKC').replace(/[\u0640\u200c\u200d]/g, '');
const isLetterOnly = s0 => { const s = normL(s0); return /^[\s‏‎]*(?:[ⓐ-ⓩ]|\(?(?:[a-fA-F]|أ|ب|جـ|ج|د|هـ)\)?)[\s‏‎\.\-\)]*$/.test(s); };
// a paragraph's own number (its auto number or a number written before it), or 0
function numOf(p, idx) {
  const pPr = kid(p, 'pPr', 'a');
  let an = pPr && kid(pPr, 'buAutoNum', 'a');
  // or the number of the box's list style (Zaher's boxes keep «8.» there: lstStyle lvl1pPr buAutoNum startAt=8), unless
  // the paragraph turns bullets off
  if (!an && !(pPr && (kid(pPr, 'buNone', 'a') || kid(pPr, 'buChar', 'a') || kid(pPr, 'buBlip', 'a')))) {
    const tb = p.parentNode, ls = tb && kid(tb, 'lstStyle', 'a');
    const lp = ls && kid(ls, 'lvl' + ((pPr && +pPr.getAttribute('lvl') || 0) + 1) + 'pPr', 'a');
    an = lp && kid(lp, 'buAutoNum', 'a');
  }
  if (an && /arabic/.test(an.getAttribute('type') || '')) return (+an.getAttribute('startAt') || 1) + idx;
  return 0;
}
const ser = n => new XMLSerializer().serializeToString(n);
// each run keeps the size it shows on the slide (Zaher 2026-12-10: sizes must not change, equations above all): a run
// without its own size takes the box's (its list style, else the size most of its runs have), and a shrunk box
// (normAutofit fontScale) gives its shown size — written on the copy c of paragraph p, equations included
function keepSz(c, p) {
  const tb = p.parentNode; if (!tb) return c;
  const bp = kid(tb, 'bodyPr', 'a'), na = bp && kid(bp, 'normAutofit', 'a');
  const scale = na && na.getAttribute('fontScale') ? (+na.getAttribute('fontScale')) / 100000 : 1;
  const pPr = kid(p, 'pPr', 'a'), lvl = (pPr && +pPr.getAttribute('lvl') || 0) + 1;
  const ls = kid(tb, 'lstStyle', 'a'), lp = ls && kid(ls, 'lvl' + lvl + 'pPr', 'a'), dr = lp && kid(lp, 'defRPr', 'a');
  let base = dr && +dr.getAttribute('sz') || 0;
  if (!base) { const cnt = {}; desc(tb, 'a', 'rPr').forEach(r => { const z = r.getAttribute('sz'); if (z) cnt[z] = (cnt[z] || 0) + 1; });
    const best = Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a])[0]; base = best ? +best : 1100; }
  for (const r of [...desc(c, 'a', 'rPr'), ...desc(c, 'a', 'endParaRPr')]) {
    const z = (+r.getAttribute('sz') || base) * scale;
    r.setAttribute('sz', String(Math.max(100, Math.round(z / 50) * 50)));
  }
  return c;
}
// the paragraph with new properties (runs, equations and all kept); the text itself turns black UULA Sans, its size kept
function reP(p, pPrXml) {
  const c = p.cloneNode(true);
  const old = kid(c, 'pPr', 'a'); if (old) c.removeChild(old);
  const np = UR.parseXml('<w ' + XMLNS() + '>' + pPrXml + '</w>').documentElement.firstElementChild;
  c.insertBefore(c.ownerDocument.importNode(np, true), c.firstChild);
  const mkEl = x => c.ownerDocument.importNode(UR.parseXml('<w ' + XMLNS() + '>' + x + '</w>').documentElement.firstElementChild, true);
  for (const r of [...desc(c, 'a', 'rPr'), ...desc(c, 'a', 'endParaRPr')]) {
    if (inMath(r)) continue;
    if (!r.getAttribute('sz')) r.setAttribute('sz', '1100'); r.removeAttribute('b'); r.removeAttribute('i');
    for (const f of [...r.children]) if (/^(solidFill|gradFill|noFill|pattFill|highlight)$/.test(f.localName)) r.removeChild(f);
    r.appendChild(mkEl('<a:solidFill><a:srgbClr val="000000"/></a:solidFill>'));
    if (!kid(r, 'latin', 'a')) r.appendChild(mkEl('<a:latin typeface="UULA Sans"/>'));
    if (!kid(r, 'cs', 'a')) r.appendChild(mkEl('<a:cs typeface="UULA Sans"/>'));
    sortRPr(r);
  }
  return ser(c);
}
const RPR_ORDER = ['ln', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'effectLst', 'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'];
function sortRPr(r) { const ch = [...r.children].sort((a, b) => RPR_ORDER.indexOf(a.localName) - RPR_ORDER.indexOf(b.localName)); ch.forEach(x => r.appendChild(x)); }

// a picture statement: { t, w, h } for the table. A group of the Q icon and one picture: the picture comes out of the group
// (in slide coordinates) and the group goes, since the table brings its own red number
function liftPic(p) {
  if (p.c.localName !== 'grpSp') return { t: p, w: p.g.w, h: p.g.h };
  const xf = U.xfrmOf(p.c), off = kid(xf, 'off', 'a'), ext = kid(xf, 'ext', 'a'), co = kid(xf, 'chOff', 'a'), ce = kid(xf, 'chExt', 'a');
  const n = (e, a) => +(e && e.getAttribute(a)) || 0;
  const sx = n(ce, 'cx') ? n(ext, 'cx') / n(ce, 'cx') : 1, sy = n(ce, 'cy') ? n(ext, 'cy') / n(ce, 'cy') : 1;
  const parts = [...p.c.children].filter(k => ['pic', 'sp', 'grpSp', 'graphicFrame', 'AlternateContent'].includes(k.localName)).map(k => ({ k, g: U.geomOf(k, { layouts: [] }) })).filter(x => x.g);
  const big = parts.filter(x => !(x.g.w * sx < 30 * 12700 && x.g.h * sy < 30 * 12700) && !/^\s*Q\s*$/.test(U.desc(U.core(x.k), 'a', 't').map(t => t.textContent).join('')));
  if (big.length !== 1) return { t: p, w: p.g.w, h: p.g.h };
  const k = big[0].k, g = big[0].g;
  const ag = { x: n(off, 'x') + (g.x - n(co, 'x')) * sx, y: n(off, 'y') + (g.y - n(co, 'y')) * sy, w: g.w * sx, h: g.h * sy };
  for (const c of k.localName === 'AlternateContent' ? [...kids(k, 'Choice', 'mc'), ...kids(k, 'Fallback', 'mc')].map(c => c.firstElementChild).filter(Boolean) : [k]) {
    const x = U.xfrmOf(c); if (!x) continue;
    const o2 = kid(x, 'off', 'a'), e2 = kid(x, 'ext', 'a');
    o2.setAttribute('x', Math.round(ag.x)); o2.setAttribute('y', Math.round(ag.y)); e2.setAttribute('cx', Math.round(ag.w)); e2.setAttribute('cy', Math.round(ag.h));
  }
  p.el.parentNode.insertBefore(k, p.el); p.el.parentNode.removeChild(p.el);
  return { t: { el: k, c: U.core(k), g: ag }, w: ag.w, h: ag.h };
}
// kind: 'tf' | 'mcq'; o: { dir, prevNum }
function convert(pkg, kind, o) {
  const W = pkg.slideW, doc = UR.parseXml(pkg.files.slide);
  NID = U.maxId(doc) + 700;
  const items = U.topItems(doc).map(el => {
    const c = U.core(el), n = U.cnvOf(c), name = n ? n.getAttribute('name') || '' : '';
    let tb = c.localName === 'sp' ? kid(c, 'txBody', 'p') : null;
    // a group holding one text box (a question with its Q icon, Zaher 2026-12-13): its text is the group's text
    if (c.localName === 'grpSp') {
      const tbs = desc(c, 'p', 'txBody').filter(x => paraTxtAll(x).trim());
      // the Q icon may be a small red circle with «Q» in it: not the question's text
      const big = tbs.filter(x => { const sp = x.parentNode, g = U.geomOf(sp, pkg); return !(g && g.w < 30 * 12700 && g.h < 30 * 12700) && !/^\s*Q\s*$/.test(paraTxtAll(x)); });
      // only the Q icon has text (a question that is a picture, Zaher 2026-12-13): no text, the group is a picture
      if (big.length === 1) tb = big[0]; else if (tbs.length === 1 && !/^\s*Q\s*$/.test(paraTxtAll(tbs[0]))) tb = tbs[0];
    }
    const geo = (kid(c, 'spPr', 'p') && desc(kid(c, 'spPr', 'p'), 'a', 'prstGeom')[0]) || null;
    return { el, c, name, tb, g: U.geomOf(el, pkg) || { x: 0, y: 0, w: 0, h: 0 }, prst: geo ? geo.getAttribute('prst') : '', text: tb ? paraTxtAll(tb) : '' };
  });
  const sel = items.filter(t => / #ursel$/.test(t.name));
  if (!sel.length) return { count: 0 };
  if (kind === 'match' && !sel.some(t => t.c.localName === 'graphicFrame' && desc(t.c, 'a', 'tbl').length)) return { count: 0, why: 'insert' };
  if (sel.some(t => t.c.localName === 'graphicFrame' && desc(t.c, 'a', 'tbl').length)) {
    // an old table selected: «جدول اختيارات» restyles it into the choice-table design, its text, number and the order of
    // its choices kept (Zaher 2026-12-10: tables are treated like text boxes)
    // (2026-12-11, Zaher: «حدد جدولًا أو أكثر واضغط الأيقونة ← التصميم الجديد») the same for «صح وخطأ» and «جدول توصيل»
    if (kind === 'tf') return restyleTF(pkg, doc, items, sel, o);
    if (kind === 'match') return restyleMatch(pkg, doc, items, sel, o);
    return restyleTables(pkg, doc, items, sel, o);
  }
  // the layout follows the selected text itself when the switch is «auto»
  const selXml = sel.map(t => UR.serialize(t.el)).join('');
  const rtl = lookOf(selXml.replace(/<a:t>\s*Q\s*<\/a:t>/g, ''), { dir: o.dir }).rtl, ar = lookOf(pkg.files.slide, { letters: o.letters }).ar;
  // drawn letter circles and boxes holding only a letter: dropped (the table brings its own letters)
  const drop = sel.filter(t => (t.tb && isLetterOnly(t.text)) || (t.c.localName === 'sp' && t.g.w < 40 * 12700 && t.g.h < 40 * 12700 && normL(t.text).trim().length <= 2 && normL(t.text).trim().length > 0 && t.prst !== 'rect'));
  const texts = sel.filter(t => !drop.includes(t) && t.tb && t.text.trim());
  const pics = sel.filter(t => !drop.includes(t) && !texts.includes(t) && !(t.tb && !t.text.trim() && t.c.localName === 'sp' && !kid(t.c, 'blipFill', 'p')));
  const empties = sel.filter(t => !drop.includes(t) && !texts.includes(t) && !pics.includes(t));
  // «صح وخطأ»: a selected picture (or a group of the Q icon and a picture) on a line of its own is a statement too (Zaher 2026-12-13)
  const vOv = (a, b) => Math.min(a.g.y + a.g.h, b.g.y + b.g.h) - Math.max(a.g.y, b.g.y) > Math.min(a.g.h, b.g.h) * 0.3;
  const picStm = kind === 'tf' ? pics.filter(p => !texts.some(t => vOv(p, t))) : [];
  // «جدول اختيارات» with no text at all (Zaher 2026-12-13): the question a picture (or a group of the Q icon and a picture),
  // the answers pictures with no letters → the question picture after the red number, the answers in one row in the order
  // of the direction, each with its letter
  if (kind !== 'tf' && !texts.length && pics.length >= 3) {
    const hasQ = p => p.c.localName === 'grpSp' && U.desc(p.c, 'a', 't').some(t => /^\s*Q\s*$/.test(t.textContent));
    const q = pics.find(hasQ) || [...pics].sort((a, b) => a.g.y - b.g.y)[0];
    const ans = pics.filter(p => p !== q).sort((a, b) => rtl ? (b.g.x + b.g.w / 2) - (a.g.x + a.g.w / 2) : (a.g.x + a.g.w / 2) - (b.g.x + b.g.w / 2));
    const n1 = (lastNumBefore(doc, sel) || o.prevNum || 0) + 1, top0 = Math.round(Math.min(...sel.map(t => t.g.y)));
    const qp = liftPic(q), cps = ans.map(p => liftPic(p));
    const stem = '<a:p>' + numPPr(n1, rtl) + runX('\u00a0', rtl) + endX(rtl) + '</a:p>';
    const t1 = mcqTable(W, top0, { rtl, ar, stem, choices: cps.map(() => ({ rtl, paras: null })), stemPics: [qp], choicePics: cps, picOnly: true });
    for (const t of [...drop, ...empties]) if (t.el.parentNode) t.el.parentNode.removeChild(t.el);
    for (const pa of t1.picAt) setXY(pa.p.t.el, pa.x, pa.y);
    t1.count = 1;
    return Object.assign(finish(pkg, doc, t1, [qp, ...cps].map(p => p.t.el), { top: top0, rtl, ar }), { count: 1, kind });
  }
  if (!texts.length && !picStm.length) return { count: 0, why: 'text' };
  // reading order: boxes overlapping in height are one line; lines top-down; in a line from the right (Arabic) or the left
  const lines = [];
  for (const t of [...texts].sort((a, b) => (a.g.y + a.g.h / 2) - (b.g.y + b.g.h / 2))) {
    const ln = lines.find(l => l.some(q => Math.min(q.g.y + q.g.h, t.g.y + t.g.h) - Math.max(q.g.y, t.g.y) > Math.min(q.g.h, t.g.h) * 0.3));
    if (ln) ln.push(t); else lines.push([t]);
  }
  const order = lines.flatMap(l => l.sort((a, b) => rtl || AR.test(l.map(x => x.text).join('')) && !/^[\s]*[ⓐ-ⓩa-dA-D]/.test(l[0].text) ? b.g.x - a.g.x : a.g.x - b.g.x));
  // paragraphs (from the equation copy when a box has one: its mc:Choice)
  const units = [];
  order.forEach(t => {
    const ps = kids(t.tb, 'p', 'a'); let k = 0;
    ps.forEach(p => { if (!paraTxt(p).trim() && !desc(p, 'm', 'oMath').length) return; units.push({ t, p: keepSz(p.cloneNode(true), p), n: numOf(p, k), math: desc(p, 'a14', 'm').length > 0 }); k++; });
  });
  let n0 = lastNumBefore(doc, sel) || o.prevNum || 0;
  const minY = Math.min(...sel.map(t => t.g.y)), top = Math.round(minY);
  const picOf = t => ({ t, w: t.g.w, h: t.g.h });
  let tbl, taken = [];
  // where a table goes when pictures stay where they are: beside them (the side = the page half each picture is on, since a
  // text box may span the whole width; 85039 between), from the text's top; no room beside them → under them
  // (a picture wholly under the text is not beside it: it is left alone, like anything under the table)
  const sidePlace = (ps0, us, top0) => {
    const tB = us.length ? Math.max(...us.map(u => u.t.g.y + u.t.g.h)) : 0;
    const ps = ps0.filter(p => p.g.y < tB - ROWH / 2);
    if (!ps.length) return { x0: null, cw: 0, y: top0, under: false, bottom: 0, side: [] };
    const CW0 = W - 2 * M, mid = M + CW0 / 2;
    const left = ps.filter(p => p.g.x + p.g.w / 2 < mid), right = ps.filter(p => !left.includes(p));
    const a0 = left.length ? Math.max(...left.map(p => p.g.x + p.g.w)) + QGAP : M, a1 = right.length ? Math.min(...right.map(p => p.g.x)) - QGAP : M + CW0;
    const bottom = Math.max(...ps.map(p => p.g.y + p.g.h));
    if (a1 - a0 > CW0 * 0.3) return { x0: Math.round(a0), cw: Math.round(a1 - a0), y: Math.max(top0, Math.min(...us.map(u => u.t.g.y))), under: false, bottom, side: ps };
    return { x0: null, cw: 0, y: bottom + QGAP, under: true, bottom: 0, side: ps };
  };
  if (kind === 'tf') {
    // the statements top-down: the paragraphs of the text boxes, and the pictures on lines of their own (the Q icon goes)
    const src = units.map((u, i) => ({ y: u.t.g.y, i, u }));
    picStm.forEach((p, i) => src.push({ y: p.g.y, i: units.length + i, pic: liftPic(p) }));
    src.sort((a, b) => a.y - b.y || a.i - b.i);
    const rows = [];
    for (const e of src) {
      const prev = rows.length ? rows[rows.length - 1].num + 1 : n0 + 1;
      if (e.pic) { rows.push({ num: prev, pend: false, paras: '<a:p>' + numPPr(prev, rtl) + runX('\u00a0', rtl) + endX(rtl) + '</a:p>', pics: [e.pic], picOnly: true, math: false }); continue; }
      const u = e.u, m = cutLead(u.p, NUM_RE);
      const num = u.n || (m ? digits(m[1] || m[2]) : 0) || prev;
      rows.push({ num, u, pend: PEND_RE.test(paraTxt(u.p)), paras: reP(u.p, numPPr(num, rtl)), pics: [], math: u.math });
    }
    // pictures never move nor change (Zaher 2026-12-10): they stay where they are, the table beside them (or under them)
    const sp = sidePlace(pics.filter(p => !picStm.includes(p)), units, top);
    taken = sp.side.concat(rows.filter(r => r.picOnly).map(r => r.pics[0].t));
    tbl = tfTable(W, sp.y, { rtl, ar, rows, x0: sp.x0, cw: sp.cw });
    tbl.math = rows.some(r => r.math);
    tbl.count = rows.length;

  } else {
  // one choice question (its units, pictures and dropped letter marks) → { tbl, taken }
  const one = (units, pics, drop, top, n0) => {
    const minY = top; let tbl, taken;
      // the question: the paragraphs before the first choice; the choices: paragraphs that start with a letter, or
      // (no letters) every paragraph after the first box's
      // the question as a picture (an equation picture, Zaher 2026-12-13): a picture above all the text → the question row
      const tTop = Math.min(...units.map(u => u.t.g.y));
      // only when the text is all choices (letters written or drawn beside it, or short answers), never a question's text
      const topU = units.filter(u => u.t.g.y < tTop + ROWH / 2);
      const choicesOnly = LET_RE.test(paraTxt(units[0].p)) || drop.some(m => topU.some(u => Math.min(m.g.y + m.g.h, u.t.g.y + u.t.g.h) - Math.max(m.g.y, u.t.g.y) > 0)) || units.every(u => paraTxt(u.p).trim().length <= 25);
      const qPics = choicesOnly ? pics.filter(p => p.g.y + p.g.h <= tTop + ROWH / 2) : [];
      let first = qPics.length ? 0 : units.findIndex(u => LET_RE.test(paraTxt(u.p)));
      if (first < 0) { const b0 = units[0].t; first = units.findIndex(u => u.t !== b0); if (first < 0) first = units.length > 1 ? 1 : units.length; }
      if (first === 0 && !qPics.length) first = units.length > 1 && !LET_RE.test(paraTxt(units[0].p)) ? 1 : 0;
      const stemU = units.slice(0, first), choiceU = units.slice(first);
      const stemAr = rtl;
      let num = 0;
      const stem = stemU.map((u, k) => {
        if (k === 0) { const m = cutLead(u.p, NUM_RE); num = u.n || (m ? digits(m[1] || m[2]) : 0) || n0 + 1; return reP(u.p, numPPr(num, stemAr)); }
        return reP(u.p, contPPr(stemAr));
      }).join('') || '<a:p>' + numPPr(n0 + 1, rtl) + runX('\u00a0', rtl) + endX(rtl) + '</a:p>';
      // the letter of each choice: written before it, or a drawn circle / letter box beside it on the same line, or its place in the order
      const letterIdx = s0 => { const m = /^[\s\u200f\u200e(]*([ⓐ-ⓩ]|[a-fA-F]|أ|ب|جـ|ج|د|هـ)/.exec(normL(s0)); if (!m) return -1; const c = m[1];
        if (/[ⓐ-ⓩ]/.test(c)) return c.charCodeAt(0) - 0x24D0; if (/[a-fA-F]/.test(c)) return c.toLowerCase().charCodeAt(0) - 97; return { 'أ': 0, 'ب': 1, 'ج': 2, 'جـ': 2, 'د': 3, 'هـ': 4 }[c]; };
      const marks = drop.map(t => ({ g: t.g, k: letterIdx(t.text) })).filter(m => m.k >= 0);
      // the letter of each choice: written before it; otherwise the drawn circle / letter box on its line nearest to the
      // start of the choice (the left for an equation or Latin text, the right for Arabic text alone), each mark used once
      // (Zaher 2026-12-10: a circle between two choices went to the wrong one, and a letter was lost)
      const cks = choiceU.map(u => LET_RE.test(paraTxt(u.p)) ? letterIdx(paraTxt(u.p)) : -1);
      const pairs = [];
      choiceU.forEach((u, k) => {
        if (cks[k] >= 0) return;
        const g = u.t.g, tx = paraTxt(u.p);
        const arOnly = AR.test(tx) && !/[A-Za-z]|[\u{1D400}-\u{1D7FF}]/u.test(tx) && !desc(u.p, 'm', 'oMath').length;
        const edge = arOnly ? g.x + g.w : g.x, other = arOnly ? g.x : g.x + g.w;
        marks.forEach((m, j) => {
          if (Math.min(m.g.y + m.g.h, g.y + g.h) - Math.max(m.g.y, g.y) <= Math.min(m.g.h, g.h) * 0.3) return;
          // the start side of the choice first; the other side counts too, a little farther (a number beside its circle on the
          // right in an Arabic booklet, Zaher 2026-12-13)
          const cx = m.g.x + m.g.w / 2;
          pairs.push({ k, j, d: Math.min(Math.abs(cx - edge), Math.abs(cx - other) * 1.5) });
        });
      });
      // a picture on the line of the choices (an equation picture between the letter circles, Zaher 2026-12-13) is a choice
      // too: it goes into its cell with its letter (the pictures beside the question still never move)
      const vOver = (a, b) => Math.min(a.g.y + a.g.h, b.g.y + b.g.h) - Math.max(a.g.y, b.g.y) > Math.min(a.g.h, b.g.h) * 0.3;
      const stemB0 = stemU.length ? Math.max(...stemU.map(u => u.t.g.y + u.t.g.h)) : minY;
      const cBoxes = [...new Set(choiceU.map(u => u.t))];
      const pch = choiceU.length ? pics.filter(p => p.g.y + p.g.h / 2 > stemB0 && p.g.h < 80 * 12700 && (cBoxes.some(b => vOver(p, b)) || marks.some(m => vOver(p, m)))) : [];
      const pks = pch.map(() => -1);
      pch.forEach((p, k) => marks.forEach((m, j) => { if (!vOver(m, p)) return; const cx = m.g.x + m.g.w / 2;
        pairs.push({ pk: k, j, d: Math.min(Math.abs(cx - p.g.x), Math.abs(cx - p.g.x - p.g.w)) }); }));
      const usedM = new Set(), usedL = new Set(cks.filter(k => k >= 0));
      for (const pr of pairs.sort((a, b) => a.d - b.d)) {
        if (usedM.has(pr.j) || usedL.has(marks[pr.j].k)) continue;
        if (pr.pk != null) { if (pks[pr.pk] >= 0) continue; pks[pr.pk] = marks[pr.j].k; }
        else { if (cks[pr.k] >= 0) continue; cks[pr.k] = marks[pr.j].k; }
        usedM.add(pr.j); usedL.add(marks[pr.j].k);
      }
      const used = new Set([...cks, ...pks].filter(k => k >= 0));
      let nextK = 0; const ck = cks.map(k => { if (k >= 0) return k; while (used.has(nextK)) nextK++; used.add(nextK); return nextK; });
      const pk = pks.map(k => { if (k >= 0) return k; while (used.has(nextK)) nextK++; used.add(nextK); return nextK; });
      const choices = choiceU.map((u, k) => { cutLead(u.p, LET_RE); const cr = ar ? rtl : paraTxt(u.p).trim() ? AR.test(paraTxt(u.p)) : rtl; return { rtl: cr, paras: reP(u.p, choicePPr(ck[k], cr, ar)) }; });
      // choices in several lines of boxes (2 × 2 …): the table keeps them exactly as they lie on the slide
      let grid = null;
      const boxes = [...new Set(choiceU.map(u => u.t))];
      if (boxes.length === choiceU.length && boxes.length >= 3) {
        const ls = [];
        for (const t of [...boxes].sort((a, b) => (a.g.y + a.g.h / 2) - (b.g.y + b.g.h / 2))) {
          const ln = ls.find(l => l.some(q => Math.min(q.g.y + q.g.h, t.g.y + t.g.h) - Math.max(q.g.y, t.g.y) > Math.min(q.g.h, t.g.h) * 0.3));
          if (ln) ln.push(t); else ls.push([t]);
        }
        if (ls.length >= 2 && ls.some(l => l.length >= 2)) {
          const at = t => choiceU.findIndex(u => u.t === t);
          grid = ls.map(l => l.sort((a, b) => a.g.x - b.g.x).map(t => ({ k: ck[at(t)], paras: choices[at(t)].paras, rtl: choices[at(t)].rtl })));
          // a shorter line: its cells under the columns they are nearest to
          const C = Math.max(...grid.map(r => r.length)), wide = ls.find(l => l.length === C);
          grid = grid.map((r, ri) => {
            if (r.length === C) return r;
            const out = Array(C).fill(null);
            ls[ri].forEach((t, j) => { let best = 0, bd = Infinity; wide.forEach((q, c) => { const d = Math.abs((q.g.x + q.g.w / 2) - (t.g.x + t.g.w / 2)); if (d < bd && !out[c]) { bd = d; best = c; } }); out[best] = r[j]; });
            return out;
          });
        }
      }
      // choices one under another (one box of lines, or boxes each on its own line): one choice per row, as on the slide
      // (Zaher 2026-12-10: the rows alternate gray question, white, gray, white …)
      if (!grid && choiceU.length >= 2) {
        const sorted = [...boxes].sort((a, b) => a.g.y - b.g.y);
        const stacked = boxes.length === 1 || (boxes.length === choiceU.length && sorted.every((t, i) => !i || t.g.y >= sorted[i - 1].g.y + sorted[i - 1].g.h * 0.7));
        if (stacked) grid = choiceU.map((u, i) => i).sort((i, j) => boxes.length === 1 ? i - j : choiceU[i].t.g.y - choiceU[j].t.g.y)
          .map(i => [{ k: ck[i], paras: choices[i].paras, rtl: choices[i].rtl }]);
      }
      if (pch.length) {
        const all = [...cBoxes.map(t => { const i = choiceU.findIndex(u => u.t === t); return { g: t.g, cell: { k: ck[i], paras: choiceU.filter(u => u.t === t).length > 1 ? null : choices[i].paras, rtl: choices[i].rtl } }; }),
          ...pch.map((p, i) => ({ g: p.g, cell: { k: pk[i], paras: null, rtl, pic: picOf(p) } }))];
        const ls = [];
        for (const it of all.sort((a, b) => (a.g.y + a.g.h / 2) - (b.g.y + b.g.h / 2))) { const ln = ls.find(l => l.some(q => vOver(q, it))); if (ln) ln.push(it); else ls.push([it]); }
        const C = Math.max(...ls.map(l => l.length));
        grid = ls.map(l => { const r = l.sort((a, b) => a.g.x - b.g.x).map(x => x.cell); while (r.length < C) r.push(null); return r; });
        pics = pics.filter(p => !pch.includes(p));
      }
      // pictures: under the question's text, side by side, with no written choices → the choices; otherwise beside the question
      const stemBottom = stemU.length ? Math.max(...stemU.map(u => u.t.g.y + u.t.g.h)) : minY;
      const low = pics.filter(p => p.g.y + p.g.h / 2 > stemBottom);
      // pictures never move nor change (Zaher 2026-12-10): with written choices, every selected picture stays where it is,
      // and the table takes the room beside it (the side = the page half the picture is on, since a text box may span the
      // whole width); no room beside it → the table under the pictures
      const side = choiceU.length ? pics.filter(p => !qPics.includes(p)) : [];
      const sp = sidePlace(side, units, top), x0 = sp.x0, cwS = sp.cw;
    pics = pics.filter(p => !side.includes(p));
    let choicePics = [], stemPics = pics.map(picOf);
      if (!choiceU.length && low.length >= 2) {
        const lp = [...low].sort((a, b) => rtl ? b.g.x - a.g.x : a.g.x - b.g.x);
        choicePics = lp.map(picOf); stemPics = pics.filter(p => !low.includes(p)).map(picOf);
        while (choices.length < lp.length) choices.push({ rtl, paras: '<a:p>' + choicePPr(choices.length, rtl, ar) + endX(rtl) + '</a:p>' });
      }
      taken = pics.concat(sp.side, pch);
      const byK = []; choices.forEach((c, i) => { byK[ck[i] != null ? ck[i] : i] = c; });
      for (let k = 0; k < byK.length; k++) if (!byK[k]) byK[k] = { rtl, paras: '<a:p>' + choicePPr(k, rtl, ar) + endX(rtl) + '</a:p>' };
      // beside a picture: the table at the question's own top (not the picture's)
    const yT = sp.y;
    tbl = mcqTable(W, yT, { rtl, ar, stem, choices: byK, stemPics, choicePics, grid, x0, cw: cwS, picOnly: !stemU.length && stemPics.length > 0 });
    tbl.y0 = yT;
    tbl.sideBottom = sp.bottom;
      tbl.math = units.some(u => u.math);
    tbl.count = 1;
    return { tbl, taken };
  };    // several questions selected together: each numbered question (after the choices of the one before) its own table,
    // the tables one under another, half a line apart (as the booklet: 85039) — Zaher 2026-12-10
    const qn = u => u.n || (() => { const m = NUM_RE.exec(paraTxt(u.p)); return m ? digits(m[1] || m[2]) : 0; })();
    const starts = [0];
    for (let i = 1; i < units.length; i++) {
      const u = units[i], pv = units[i - 1];
      if (LET_RE.test(paraTxt(u.p))) continue;
      // an unnumbered question (a sentence ending with «؟») after the choices of the one before starts its own table
      // (Design test 2026-12-22: two questions in two boxes became one table)
      if (!qn(u)) { if (/[?؟]\s*$/.test(paraTxt(u.p).trim()) && i - starts[starts.length - 1] >= 2) starts.push(i); continue; }
      if (pv.t === u.t && !LET_RE.test(paraTxt(pv.p))) continue;     // a line of the same question box
      const q0 = qn(units[starts[starts.length - 1]]);
      if (q0 && qn(u) !== q0 + 1) continue;
      starts.push(i);
    }
    const groups = starts.map((s0, k) => units.slice(s0, k + 1 < starts.length ? starts[k + 1] : units.length));
    // a question that is only «معلق», or a question whose text ends with «(معلق)» (Design test 2026-12-22): one row
    const isPend = g => g.length === 1 && (PEND_RE.test(paraTxt(g[0].p).replace(NUM_RE, '')) || /[(（]\s*معل[ّ]?ق\s*[)）]\s*$/.test(paraTxt(g[0].p).trim()));
    const pend = (g, y, n) => { const u = g[0]; const m = cutLead(u.p, NUM_RE); const num = u.n || (m ? digits(m[1] || m[2]) : 0) || n + 1;
      return { tbl: pendTable(W, y, reP(u.p, numPPr(num, true))), taken: [] }; };
    if (groups.length === 1 && isPend(groups[0])) {
      const r = pend(groups[0], top, n0);
      for (const t of [...drop, ...texts, ...empties]) t.el.parentNode.removeChild(t.el);
      return Object.assign(finish(pkg, doc, r.tbl, [], { top, rtl, ar }), { count: 1, kind });
    }
    if (groups.length > 1 && groups.every(g => g.length >= 2 || isPend(g))) {
      const tops = groups.map(g => Math.min(...g.map(u => u.t.g.y)));
      const inG = (t, k) => { const cy = t.g.y + t.g.h / 2; return (k === 0 || cy >= tops[k]) && (k === groups.length - 1 || cy < tops[k + 1]); };
      const parts = []; let y = top, n = n0;
      groups.forEach((g, k) => {
        const r = isPend(g) ? pend(g, y, n) : one(g, pics.filter(t => inG(t, k)), drop.filter(t => inG(t, k)), y, n);
        r.tbl.math = g.some(u => u.math);
        parts.push(r); n = qn(g[0]) || n + 1; y = Math.max((r.tbl.y0 != null ? r.tbl.y0 : y) + r.tbl.h, r.tbl.sideBottom || 0) + QGAP;
      });
      const gone = [...drop, ...texts, ...empties];
      for (const t of gone) t.el.parentNode.removeChild(t.el);
      for (const r of parts) for (const pa of r.tbl.picAt) setXY(pa.p.t.el, pa.x, pa.y);
      return Object.assign(finishMany(pkg, doc, parts.map(r => ({ t: r.tbl, keep: r.taken.map(p => p.el) })), { top, rtl, ar }), { count: parts.length, kind });
    }
    const r1 = one(units, pics, drop, top, n0); tbl = r1.tbl; taken = r1.taken;
  }
  // the old objects go; the pictures move into their cells
  const gone = [...drop, ...texts, ...empties];
  for (const t of gone) t.el.parentNode.removeChild(t.el);
  for (const pa of tbl.picAt) setXY(pa.p.t.el, pa.x, pa.y);
  return Object.assign(finish(pkg, doc, tbl, taken.map(p => p.el), { top, rtl, ar }), { count: tbl.count, kind });
}
const paraTxtAll = tb => kids(tb, 'p', 'a').map(paraTxt).join('\n');
function setXY(el, x, y) {
  const cores = el.localName === 'AlternateContent' ? [...kids(el, 'Choice', 'mc'), ...kids(el, 'Fallback', 'mc')].map(c => c.firstElementChild).filter(Boolean) : [el];
  for (const c of cores) { const xf = U.xfrmOf(c); if (!xf) continue; const off = kid(xf, 'off', 'a'); off.setAttribute('x', Math.round(x)); off.setAttribute('y', Math.round(y)); }
}
// the last number above the selection on this slide
function lastNumBefore(doc, sel) {
  const tmp = doc.cloneNode(true);
  const top = Math.min(...sel.map(t => t.g.y));
  for (const el of U.topItems(tmp)) {
    const c = U.core(el), n = U.cnvOf(c), g = U.geomOf(el, { layouts: [] });
    if ((n && / #ursel$/.test(n.getAttribute('name') || '')) || (g && g.y >= top)) el.parentNode.removeChild(el);
  }
  return lastNum(UR.serialize(tmp));
}

// the table (with its plain-text copy when it holds equations) and the circles go on the slide
// the selected tables, each rebuilt as a choice table in the same place and width: row 1 = the question, every other row
// a row of choices, its cells in the same order left to right; the letter of a choice is its ⓐ… bullet or the letter
// written before it, else its place in the reading order
function restyleTables(pkg, doc, items, sel, o) {
  const W = pkg.slideW;
  const tbls = sel.filter(t => t.c.localName === 'graphicFrame' && desc(t.c, 'a', 'tbl').length).sort((a, b) => a.g.y - b.g.y);
  const ar = lookOf(pkg.files.slide, { letters: o.letters }).ar;
  let n0 = lastNumBefore(doc, tbls) || o.prevNum || 0;
  const list = [];
  for (const t of tbls) {
    const tbl = desc(t.c, 'a', 'tbl')[0], rows = kids(tbl, 'tr', 'a');
    const cellsOf = tr => kids(tr, 'tc', 'a').filter(tc => !tc.getAttribute('hMerge') && !tc.getAttribute('vMerge'));
    const parasOf = tc => desc(tc, 'a', 'p').filter(p => paraTxt(p).trim() || desc(p, 'm', 'oMath').length);
    const txt = U.desc(tbl, 'a', 't').map(x => x.textContent).join(' ');
    // a table with no Arabic words (numbers only, the question a picture): the direction of the slide
    const rtl = lookOf(AR.test(txt) ? UR.serialize(t.el) : pkg.files.slide, { dir: o.dir }).rtl;
    // the question: every paragraph of the first row
    const sp = rows.length ? cellsOf(rows[0]).flatMap(parasOf) : [];
    let num = 0;
    const stemAr = rtl;
    const stem = sp.map((p0, k) => { const p = keepSz(p0.cloneNode(true), p0);
      if (k === 0) { const m = cutLead(p, NUM_RE); num = numOf(p0, 0) || (m ? digits(m[1] || m[2]) : 0) || n0 + 1; return reP(p, numPPr(num, stemAr)); }
      return reP(p, contPPr(stemAr)); }).join('') || '<a:p>' + numPPr((num = n0 + 1), stemAr) + runX('\u00a0', stemAr) + endX(stemAr) + '</a:p>';
    n0 = num;
    // the choices, row by row, left to right as they are
    const crow = rows.slice(1).map(tr => cellsOf(tr).map(tc => ({ ps: parasOf(tc), p0: desc(tc, 'a', 'p')[0] })));
    // pictures (and groups) lying over the table stay with their cells (Zaher 2026-12-13: a picture answer, or the question
    // as a group, was lost or fell under the table when the layout changed): the question row → its pictures, a choice cell → its picture
    const gcs0 = kids(kid(tbl, 'tblGrid', 'a'), 'gridCol', 'a').map(g => +g.getAttribute('w') || 0), gs0 = gcs0.reduce((a, b) => a + b, 0) || 1;
    const rhs = rows.map(tr => +tr.getAttribute('h') || 0), rs0 = rhs.reduce((a, b) => a + b, 0) || 1;
    const over = items.filter(it => it !== t && !sel.some(q => q === it && q.c.localName === 'graphicFrame') && (it.c.localName === 'pic' || it.c.localName === 'grpSp' || (it.c.localName === 'graphicFrame' && !desc(it.c, 'a', 'tbl').length))
      && it.g.x + it.g.w / 2 >= t.g.x && it.g.x + it.g.w / 2 <= t.g.x + t.g.w && it.g.y + it.g.h / 2 >= t.g.y && it.g.y + it.g.h / 2 <= t.g.y + t.g.h);
    const qPicsT = [], keepEls = [];
    for (const it of over) {
      const cx = it.g.x + it.g.w / 2 - t.g.x, cy = it.g.y + it.g.h / 2 - t.g.y;
      let ri = 0, acc = 0; for (let j = 0; j < rhs.length; j++) { acc += rhs[j] / rs0 * t.g.h; if (cy < acc) { ri = j; break; } ri = j; }
      let ci = 0; acc = 0; for (let j = 0; j < gcs0.length; j++) { acc += gcs0[j] / gs0 * t.g.w; if (cx < acc) { ci = j; break; } ci = j; }
      const pic = { t: it, w: it.g.w, h: it.g.h };
      if (ri === 0) qPicsT.push(pic);
      else { const r = crow[ri - 1]; const cell = r && r[Math.min(ci, r.length - 1)]; if (!cell || cell.pic) continue; cell.pic = pic; }
      keepEls.push(it.el);
    }
    const flat = []; crow.forEach((r, ri) => { const order = rtl ? r.map((c, i) => i).reverse() : r.map((c, i) => i); order.forEach(i => { if (r[i].ps.length || r[i].pic) flat.push(r[i]); }); });
    flat.forEach((c, i) => {
      const p0 = c.ps[0] || c.p0, bc = p0 && desc(p0, 'a', 'buChar')[0], ch = bc ? bc.getAttribute('char') : '';
      if (!p0) { c.k = -1; return; }
      const lm = /^[\s\u200f\u200e(]*([ⓐ-ⓩ]|[a-fA-F]|أ|ب|جـ|ج|د|هـ)[\s\)\-–\.]/.exec(paraTxt(p0) + ' ');
      c.k = /[ⓐ-ⓩ]/.test(ch) ? ch.charCodeAt(0) - 0x24D0 : -1;
      if (c.k < 0 && lm && LET_RE.test(paraTxt(p0))) { const L = lm[1]; c.k = /[ⓐ-ⓩ]/.test(L) ? L.charCodeAt(0) - 0x24D0 : LAT.indexOf(L.toLowerCase()) >= 0 ? LAT.indexOf(L.toLowerCase()) : ARL.indexOf(L === 'جـ' ? 'ج' : L); }
    });
    // drawn letter circles on the old table (أ ب ج د): each gives the letter of the cell it sits in (bands top-down = rows)
    const gcs = kids(kid(tbl, 'tblGrid', 'a'), 'gridCol', 'a').map(g => +g.getAttribute('w') || 0), gsum = gcs.reduce((a, b) => a + b, 0) || 1;
    const circ = items.filter(it => { const cn = U.cnvOf(U.core(it.el)); return cn && /^UULA Choice Circle/.test(cn.getAttribute('name') || '') && it.g.x >= t.g.x - CIRC_D && it.g.x <= t.g.x + t.g.w && it.g.y >= t.g.y && it.g.y <= t.g.y + t.g.h + CIRC_D; })
      .map(it => ({ g: it.g, k: ARL.indexOf(U.desc(U.core(it.el), 'a', 't').map(x => x.textContent).join('').trim()) })).filter(x => x.k >= 0).sort((a, b) => a.g.y - b.g.y);
    const bands = []; for (const ci of circ) { const bb = bands.find(x => Math.abs(x[0].g.y - ci.g.y) < CIRC_D); if (bb) bb.push(ci); else bands.push([ci]); }
    bands.forEach((bb, bi) => { const r = crow[bi]; if (!r) return; for (const ci of bb) {
      let acc = t.g.x, col = 0; const cx = ci.g.x + CIRC_D / 2;
      for (let j = 0; j < gcs.length; j++) { const w = gcs[j] / gsum * t.g.w; if (cx < acc + w) { col = j; break; } acc += w; col = j; }
      const cell = r[Math.min(col, r.length - 1)]; if (cell && cell.k == null || cell && cell.k < 0) cell.k = ci.k; } });
    const used = new Set(flat.map(c => c.k).filter(k => k >= 0));
    let nx = 0; flat.forEach(c => { if (c.k < 0) { while (used.has(nx)) nx++; c.k = nx; used.add(nx); } });
    const grid = crow.map(r => r.map(c => {
      if (!c.ps.length && c.pic) return { k: c.k, paras: null, rtl, pic: c.pic };
      if (!c.ps.length) return null;
      const first = keepSz(c.ps[0].cloneNode(true), c.ps[0]); cutLead(first, LET_RE);
      const tx = paraTxt(first), cr = ar ? rtl : tx.trim() ? AR.test(tx) : rtl;
      const paras = reP(first, choicePPr(c.k, cr, ar)) + c.ps.slice(1).map(p0 => reP(keepSz(p0.cloneNode(true), p0), contPPr(cr))).join('');
      return { k: c.k, paras, rtl: cr, pic: null };
    })).filter(r => r.some(Boolean));
    // a table already in the new design, pressed again (Zaher 2026-12-13): one choice per row ↔ all choices in one row
    const tnm = (U.cnvOf(t.c) || { getAttribute: () => '' }).getAttribute('name') || '';
    if (/^UULA Choice Table/.test(tnm) && grid.length) {
      const cells = grid.flat().filter(Boolean).sort((a, b) => a.k - b.k);
      // the cycle: one per row → all in one row → two per row (2×2) → one per row
      const rowLR = r => rtl ? r.slice().reverse() : r;
      if (grid.length > 1 && grid.every(r => r.filter(Boolean).length === 1)) grid.splice(0, grid.length, rowLR(cells));
      else if (grid.length === 1 && cells.length > 2) { const pairs = []; for (let i = 0; i < cells.length; i += 2) pairs.push(rowLR(cells.slice(i, i + 2))); grid.splice(0, 1, ...pairs); }
      else if (cells.length > 1) grid.splice(0, grid.length, ...cells.map(c => [c]));
    }
    const st = { rtl, ar, stem, choices: [], stemPics: qPicsT, choicePics: [], x0: t.g.x, cw: t.g.w, grid: grid.length ? grid : null, picOnly: !sp.length && qPicsT.length > 0 };
    if (!st.grid) st.choices = [];
    const built = grid.length ? mcqTable(W, t.g.y, st) : pendTable(W, t.g.y, stem);
    for (const pa of built.picAt || []) setXY(pa.p.t.el, pa.x, pa.y);
    built.math = /<a14:m\b/.test(built.xml);
    // the old table goes, and so do its drawn letter circles (the new table brings its own)
    for (const it of items) { const cn = U.cnvOf(U.core(it.el)); const nm = cn ? cn.getAttribute('name') || '' : '';
      if (/^UULA Choice Circle/.test(nm) && it.g.x >= t.g.x - CIRC_D && it.g.x <= t.g.x + t.g.w && it.g.y >= t.g.y - CIRC_D && it.g.y <= t.g.y + t.g.h + CIRC_D && it.el.parentNode) it.el.parentNode.removeChild(it.el); }
    t.el.parentNode.removeChild(t.el);
    list.push({ t: built, keep: keepEls });
  }
  if (!list.length) return { count: 0, why: 'table' };
  const r = finishMany(pkg, doc, list, { top: tbls[0].g.y, rtl: lookOf(pkg.files.slide, { dir: o.dir }).rtl, ar });
  return Object.assign(r, { count: list.length, restyled: true, kind: 'mcq' });
}
// ---------- old tables into the new designs (Zaher 2026-12-11) ----------
const cellsOf = tr => kids(tr, 'tc', 'a').filter(tc => !tc.getAttribute('hMerge') && !tc.getAttribute('vMerge'));
const parasOf = tc => desc(tc, 'a', 'p').filter(p => paraTxt(p).trim() || desc(p, 'm', 'oMath').length);
const cellTxt = tc => desc(tc, 'a', 'p').map(paraTxt).join(' ').replace(/[\s‏‎]+/g, ' ').trim();
// a cell that is only an answer mark of «صح وخطأ» (or empty): a b / أ ب / ⓐ ⓑ / صح خطأ / ✓ ✗ …
const MARK_RE = /^[\s()]*(?:[ⓐⓑ]|[abAB]|أ|ب|صح|صحيحة|خطأ|خاطئة|✓|✔|✗|✘|×|T|F)?[\s().]*$/;
const HEAD_RE = /^(?:العبارة|العبارات|الرقم|م|رقم|صح|خطأ|السؤال|Statement|No\.?)$/;
// a written number at the start of the first paragraph is cut; else the number of its list (or the box's list)
function numbered(ps, n0, ar, extra) {
  let num = 0;
  const out = ps.map((p0, k) => { const p = keepSz(p0.cloneNode(true), p0);
    if (k === 0) { const m = cutLead(p, NUM_RE); num = numOf(p0, 0) || (m ? digits(m[1] || m[2]) : 0) || extra || n0 + 1; return { xml: reP(p, numPPr(num, ar)), pend: PEND_RE.test(paraTxt(p)) }; }
    return { xml: reP(p, contPPr(ar)), pend: false }; });
  return { num, xml: out.map(x => x.xml).join(''), pend: out.length === 1 && out[0].pend };
}
// «صح وخطأ»: every row with a statement becomes a row of the new table (number kept), the letters written anew
function restyleTF(pkg, doc, items, sel, o) {
  const W = pkg.slideW;
  const tbls = sel.filter(t => t.c.localName === 'graphicFrame' && desc(t.c, 'a', 'tbl').length).sort((a, b) => a.g.y - b.g.y);
  const ar = lookOf(pkg.files.slide, { letters: o.letters }).ar;
  let n0 = lastNumBefore(doc, tbls) || o.prevNum || 0;
  const list = [];
  for (const t of tbls) {
    const tbl = desc(t.c, 'a', 'tbl')[0];
    const rtl = lookOf(UR.serialize(t.el), { dir: o.dir }).rtl;
    const rows = [];
    for (const tr of kids(tbl, 'tr', 'a')) {
      const cs = cellsOf(tr);
      if (cs.every(tc => HEAD_RE.test(cellTxt(tc)) || !cellTxt(tc))) continue;              // a header row
      const numCell = cs.find(tc => /^[0-9٠-٩]{1,3}[.\-)]?$/.test(cellTxt(tc)));
      const body = cs.filter(tc => tc !== numCell && cellTxt(tc) && !MARK_RE.test(cellTxt(tc)));
      if (!body.length) continue;
      // the statement: the cell with the most text (its other text cells follow it as more lines)
      body.sort((a, b) => cellTxt(b).length - cellTxt(a).length);
      const ps = body.flatMap(parasOf);
      const r = numbered(ps, n0, rtl, numCell ? digits(cellTxt(numCell).replace(/\D/g, '') || '0') : 0);
      n0 = r.num; rows.push({ paras: r.xml, pend: r.pend, pics: [] });
    }
    if (!rows.length) continue;
    const built = tfTable(W, t.g.y, { rtl, ar, rows, x0: t.g.x, cw: t.g.w });
    built.math = /<a14:m\b/.test(built.xml);
    t.el.parentNode.removeChild(t.el);
    list.push({ t: built, keep: [] });
  }
  if (!list.length) return { count: 0, why: 'table' };
  const r = finishMany(pkg, doc, list, { top: tbls[0].g.y, rtl: lookOf(pkg.files.slide, { dir: o.dir }).rtl, ar });
  return Object.assign(r, { count: list.length, restyled: true, kind: 'tf' });
}
// «جدول توصيل»: the column of list (1) (header «(1)», else the wider column) gives the numbered exercises, the other
// column every answer of list (2), one under another, lettered anew
function restyleMatch(pkg, doc, items, sel, o) {
  const W = pkg.slideW;
  const tbls = sel.filter(t => t.c.localName === 'graphicFrame' && desc(t.c, 'a', 'tbl').length).sort((a, b) => a.g.y - b.g.y);
  const ar = lookOf(pkg.files.slide, { letters: o.letters }).ar;
  let n0 = lastNumBefore(doc, tbls) || o.prevNum || 0;
  const list = [];
  for (const t of tbls) {
    const tbl = desc(t.c, 'a', 'tbl')[0], trs = kids(tbl, 'tr', 'a');
    const rtl = lookOf(UR.serialize(t.el), { dir: o.dir }).rtl;
    const gcs = kids(kid(tbl, 'tblGrid', 'a'), 'gridCol', 'a').map(g => +g.getAttribute('w') || 0);
    if (gcs.length < 2) continue;
    // cells by grid column (merged cells counted where they start)
    const colOf = tr => { const out = []; let ci = 0; for (const tc of kids(tr, 'tc', 'a')) { out.push({ tc, ci, merged: !!(tc.getAttribute('hMerge') || tc.getAttribute('vMerge')) }); ci += +(tc.getAttribute('gridSpan') || 1); } return out; };
    const head = trs.length ? colOf(trs[0]) : [];
    let c1 = head.findIndex(x => /\(?\s*[1١]\s*\)?/.test(cellTxt(x.tc)) && cellTxt(x.tc).length <= 8);
    let c2 = head.findIndex(x => /\(?\s*[2٢]\s*\)?/.test(cellTxt(x.tc)) && cellTxt(x.tc).length <= 8);
    const hasHead = c1 >= 0 && c2 >= 0;
    if (!hasHead) { c1 = gcs.indexOf(Math.max(...gcs)); c2 = c1 === 0 ? 1 : 0; } else { c1 = head[c1].ci; c2 = head[c2].ci; }
    const itemsX = [], optPs = [];
    for (const tr of trs.slice(hasHead ? 1 : 0)) for (const x of colOf(tr)) {
      if (x.merged) continue;
      if (x.ci === c1) { const ps = parasOf(x.tc); if (ps.length) { const r = numbered(ps, n0, rtl); n0 = r.num; itemsX.push(r.xml); } }
      else if (x.ci === c2) optPs.push(...parasOf(x.tc));
    }
    // answers written as separate boxes over the old column (as in the booklet's own matching table): taken, top-down;
    // letter circles over the table (old answer marks) go: the answers belong in the answer table
    const gsum = gcs.reduce((a, b) => a + b, 0) || 1, cx0 = t.g.x + gcs.slice(0, c2).reduce((a, b) => a + b, 0) / gsum * t.g.w, cx1 = cx0 + gcs[c2] / gsum * t.g.w;
    const over = items.filter(it => it !== t && it.el.parentNode && it.g.y >= t.g.y - PT && it.g.y + it.g.h <= t.g.y + t.g.h + PT && it.g.x >= t.g.x - PT && it.g.x + it.g.w <= t.g.x + t.g.w + PT);
    if (!optPs.length) {
      const boxes = over.filter(it => it.tb && it.text.trim() && it.prst !== 'ellipse' && it.g.x + it.g.w / 2 >= cx0 && it.g.x + it.g.w / 2 <= cx1).sort((a, b) => a.g.y - b.g.y);
      for (const b of boxes) { optPs.push(...kids(b.tb, 'p', 'a').filter(p => paraTxt(p).trim() || desc(p, 'm', 'oMath').length)); }
      for (const b of boxes) b.el.parentNode.removeChild(b.el);
    }
    for (const it of over) if (it.prst === 'ellipse' && isLetterOnly(it.text || '') && it.el.parentNode) it.el.parentNode.removeChild(it.el);
    if (!optPs.length) continue;
    const optParas = optPs.map((p0, k) => { const p = keepSz(p0.cloneNode(true), p0); cutLead(p, LET_RE);
      const tx = paraTxt(p), cr = tx.trim() ? AR.test(tx) : rtl;
      return reP(p, '<a:pPr marL="0" indent="0" algn="ctr" rtl="' + (cr ? 1 : 0) + '">' + SPC + '<a:buNone/></a:pPr>').replace('</a:pPr>', '</a:pPr>' + runX(ar ? (ARL[k] || ARL[0]) + ') ' : (CIRL[k] || String.fromCharCode(0x24D0 + k)) + ' ', cr)); });
    if (!itemsX.length) continue;
    const built = matchTable(W, t.g.y, { rtl, ar, items: itemsX, optParas, x0: t.g.x, cw: t.g.w });
    built.math = /<a14:m\b/.test(built.xml);
    t.el.parentNode.removeChild(t.el);
    list.push({ t: built, keep: [] });
  }
  if (!list.length) return { count: 0, why: 'table' };
  const r = finishMany(pkg, doc, list, { top: tbls[0].g.y, rtl: lookOf(pkg.files.slide, { dir: o.dir }).rtl, ar });
  return Object.assign(r, { count: list.length, restyled: true, kind: 'match' });
}

function finish(pkg, doc, t, keep, o) { return finishMany(pkg, doc, [{ t, keep }], o); }
const QGAP = 85039;                       // between two question tables (the booklet)
function finishMany(pkg, doc, list, o) {
  const tree = U.spTreeOf(doc);
  const add = x => { const el = doc.importNode(UR.parseXml('<w ' + XMLNS() + '>' + x + '</w>').documentElement.firstElementChild, true); tree.appendChild(el); return el; };
  const hEls = [];
  if (o.head) { const w = UR.parseXml('<w ' + XMLNS() + '>' + o.head + '</w>').documentElement; for (const c of [...w.children]) { const el = doc.importNode(c, true); tree.appendChild(el); hEls.push(el); } }
  const made = list.map(({ t, keep }) => {
  let xml = t.xml;
  if (t.math) {
    // PowerPoint shows the equations from mc:Choice; older readers get the same table with the equations as plain text
    const fb = UR.parseXml('<w ' + XMLNS() + '>' + t.xml + '</w>').documentElement;
    for (const m of desc(fb, 'a14', 'm')) {
      const r = UR.parseXml('<w ' + XMLNS() + '>' + runX(desc(m, 'm', 't').map(x => x.textContent).join(''), false) + '</w>').documentElement.firstElementChild;
      m.parentNode.replaceChild(fb.ownerDocument.importNode(r, true), m);
    }
    const fx = ser(fb.firstElementChild).replace(/ id="(\d+)"/, () => ' id="' + nid() + '"');
    xml = '<mc:AlternateContent xmlns:mc="' + NS.mc + '" xmlns:a14="' + NS.a14 + '"><mc:Choice Requires="a14">' + t.xml + '</mc:Choice><mc:Fallback>' + fx + '</mc:Fallback></mc:AlternateContent>';
  }
  const tEl = add(xml);
  const cEls = t.circles.map(c => add(circleX(c.letter, c.x, c.y)));
  // the pictures above the table (drawn after it)
  for (const el of keep) tree.appendChild(el);
  return { t, tEl, cEls, keep };
  });
  // the selection marks go (a picture left in place must not count as selected next time)
  for (const n of desc(doc, 'p', 'cNvPr')) { const v = n.getAttribute('name') || ''; if (/ #ursel$/.test(v)) n.setAttribute('name', v.replace(/ #ursel$/, '')); }
  const all = U.topItems(doc);
  const idx = el => all.indexOf(el);
  UR.markNames(doc);
  const parts = made.map(m => ({ table: idx(m.tEl), circles: m.cEls.map(idx), circlesFB: m.t.circles.map(c => c.fromBottom), pics: m.keep.map(idx), h: m.t.h }));
  const h = made.reduce((a, m) => a + m.t.h, 0) + QGAP * (made.length - 1);
  return Object.assign({ xml: UR.serialize(doc), parts, head: hEls.map(idx), rowsH: made[0].t.rowsH, h, top: o.top, rtl: o.rtl, ar: o.ar, gap: QGAP,
    fits: o.top + h <= pkg.slideH - UR.FOOT }, parts[0], { h });
}

// ---------- flip an objective table: right-to-left ⇄ left-to-right ----------
// the tables marked " #ursel" (selected), or the table holding the cursor mark MARKC (a row of it, when the mark is in a
// choice row or the question row of a choice table); dir: 'rtl' | 'ltr'. The cursor mark is removed everywhere.
const MARKC = '⁣';
function flip(pkg, dir, opt) {
  opt = opt || {};
  // the selected text (read only, never written: writing into the selection emptied cells on real PowerPoint) tells which
  // row to flip: the one row whose text holds it
  const selT = String(opt.selText || '').replace(/[\s\u200e\u200f\u2063]+/g, ' ').trim();
  const rowTxt = tr => U.desc(tr, 'a', 't').map(t => t.textContent).join(' ').replace(/[\s\u200e\u200f\u2063]+/g, ' ');
  const selRow = tbl => { if (!selT || !tbl) return -1; const rs = kids(tbl, 'tr', 'a'); const hit = rs.map((tr, i) => rowTxt(tr).includes(selT) ? i : -1).filter(i => i >= 0); return hit.length === 1 ? hit[0] : -1; };
  const doc = UR.parseXml(pkg.files.slide), rtl = dir === 'rtl';
  const items = U.topItems(doc);
  let done = 0, rowOnly = false, tblKind = '';
  const tSel = items.filter(el => { const c = U.core(el), n = U.cnvOf(c); return c.localName === 'graphicFrame' && desc(c, 'a', 'tbl').length && n && / #ursel$/.test(n.getAttribute('name') || ''); });
  const hasMark = el => U.desc(el, 'a', 't').some(t => t.textContent.includes(MARKC)) || (selT && desc(U.core(el), 'a', 'tbl').some(t => selRow(t) >= 0));
  const tMark = items.filter(el => U.core(el).localName === 'graphicFrame' && hasMark(el));
  const targets = [...new Set([...tMark, ...tSel])];
  for (const el of targets) {
    const cores = el.localName === 'AlternateContent' ? [...kids(el, 'Choice', 'mc'), ...kids(el, 'Fallback', 'mc')].map(c => c.firstElementChild).filter(Boolean) : [el];
    const g = U.geomOf(el, pkg); if (!g) continue;
    // which row holds the cursor (from the equation copy, the one PowerPoint shows)
    const tbl0 = desc(cores[0], 'a', 'tbl')[0];
    const rows0 = kids(tbl0, 'tr', 'a');
    let markRow = rows0.findIndex(tr => U.desc(tr, 'a', 't').some(t => t.textContent.includes(MARKC)));
    const sRow = selRow(tbl0); if (markRow < 0 && sRow >= 0) markRow = sRow;
    const isChoice = rows0.length >= 2 && !!kids(rows0[0], 'tc', 'a')[0] && !!kids(rows0[0], 'tc', 'a')[0].getAttribute('gridSpan');
    const isTF = !isChoice && kids(kid(tbl0, 'tblGrid', 'a'), 'gridCol', 'a').length === 3;
    if (!isChoice && !isTF) continue;
    tblKind = isChoice ? 'mcq' : 'tf';
    const only = isChoice && markRow >= 0 && (sRow >= 0 || !tSel.includes(el)) ? markRow : -1;
    if (only >= 0) rowOnly = true;
    // the drawn letter circles over the choice rows, in bands (one band per choice row, top-down)
    const nCol = kids(kid(tbl0, 'tblGrid', 'a'), 'gridCol', 'a').length, cw = g.w / nCol;
    const circles = !isChoice ? [] : items.filter(o => { const cn = U.cnvOf(U.core(o)); return cn && /^UULA Choice Circle/.test(cn.getAttribute('name') || ''); })
      .map(o => ({ o, g: U.geomOf(o, pkg), k: ARL.indexOf(U.desc(U.core(o), 'a', 't').map(t => t.textContent).join('').trim()) }))
      .filter(x => x.g && x.g.x >= g.x - CIRC_D && x.g.x <= g.x + g.w && x.g.y >= g.y && x.g.y <= g.y + g.h + CIRC_D);
    const bands = [];
    for (const ci of circles.sort((a, b) => a.g.y - b.g.y)) { const bb = bands.find(x => Math.abs(x[0].g.y - ci.g.y) < CIRC_D); if (bb) bb.push(ci); else bands.push([ci]); }
    bands.forEach(bb => bb.forEach(ci => { ci.i = Math.min(nCol - 1, Math.max(0, Math.floor((ci.g.x + CIRC_D / 2 - g.x) / cw))); }));
    // is a choice row read from the right now? its letters: ⓐ… bullets of the cells, or its circles; else its paragraphs
    const rowRtl = (tcs, band) => {
      const k = tcs.map(tc => { const bc = desc(tc, 'a', 'buChar')[0]; const ch = bc ? bc.getAttribute('char') : ''; return /[ⓐ-ⓩ]/.test(ch) ? ch.charCodeAt(0) - 0x24D0 : -1; });
      if (band) band.forEach(ci => { if (ci.k >= 0) k[ci.i] = ci.k; });
      const known = k.map((v, i) => [i, v]).filter(x => x[1] >= 0);
      if (known.length >= 2) return known[0][1] > known[known.length - 1][1];
      return cellDir(tcs);
    };
    const flipped = {};
    for (const [ci0, c] of cores.entries()) {
      const tbl = desc(c, 'a', 'tbl')[0], rows = kids(tbl, 'tr', 'a');
      for (const t of U.desc(tbl, 'a', 't')) if (t.textContent.includes(MARKC)) t.textContent = t.textContent.split(MARKC).join('');
      // each paragraph reads from the side of its own text (Arabic from the right, an equation or Latin text from the left),
      // as when converting: flipping changes the order of the cells, never an Arabic question into left-to-right
      let forceDir = false;
      const setDir = tc => { for (const p of desc(tc, 'a', 'p')) { const pp = kid(p, 'pPr', 'a'); if (!pp) continue;
        const own = desc(p, 'a', 't').filter(t => !inMath(t)).map(t => t.textContent).join('');
        const r = forceDir || !own.trim() ? rtl : AR.test(own);
        if (pp.getAttribute('algn') !== 'ctr') pp.setAttribute('algn', r ? 'r' : 'l'); pp.setAttribute('rtl', r ? '1' : '0'); } };
      if (isTF) {
        // letters on the left (rtl) or on the right (ltr); statement on the other side
        const grid = kid(tbl, 'tblGrid', 'a'), gc = kids(grid, 'gridCol', 'a');
        const txt = x => U.desc(x, 'a', 't').map(t => t.textContent).join('').trim();
        const isLet = tc => /^(a|b|أ|ب)$/.test(txt(tc));
        const mergedTc = tc => tc.getAttribute('gridSpan') || tc.getAttribute('hMerge');
        const r0 = rows.find(tr => kids(tr, 'tc', 'a').some(isLet)) || rows[0];
        const firstIsStmt = !isLet(kids(r0, 'tc', 'a')[0]);
        if (firstIsStmt !== !rtl) [...gc].reverse().forEach(x => grid.appendChild(x));
        for (const tr of rows) {
          const tcs = kids(tr, 'tc', 'a');
          // a suspended row: its two merged letter cells keep their order (the spanning cell first)
          if (tcs.some(mergedTc)) {
            const mg = tcs.filter(mergedTc), st2 = tcs.find(x => !mergedTc(x));
            // one cell across the row: only its text changes side
            if (!st2) { const sp = tcs.find(x => x.getAttribute('gridSpan')); if (sp) setDir(sp); continue; }
            (rtl ? [...mg, st2] : [st2, ...mg]).filter(Boolean).forEach(x => tr.appendChild(x));
            if (st2) setDir(st2);
            continue;
          }
          const st = tcs.find(x => !isLet(x)), ls = tcs.filter(isLet);
          const first = ls.find(x => /^(a|أ)$/.test(txt(x))), second = ls.find(x => x !== first);
          // a then b in the reading order: rtl → b | a | statement (Arabic) or a | b | statement (Latin, as the booklet); ltr → statement | a | b
          const ar = /أ|ب/.test(ls.map(txt).join(''));
          const order = rtl ? (ar ? [second, first, st] : [first, second, st]) : [st, first, second];
          order.filter(Boolean).forEach(x => tr.appendChild(x));
          if (st) setDir(st);
        }
      } else {
        rows.forEach((tr, ri) => {
          if (only >= 0 && ri !== only) return;
          const tcs = kids(tr, 'tc', 'a');
          if (ri === 0) { setDir(tcs[0]); return; }
          // the choices: from the right (rtl) or from the left (ltr), each paragraph from that side
          const rev = ci0 === 0 ? (flipped[ri] = rowRtl(tcs, bands[ri - 1]) !== rtl) : flipped[ri];
          if (rev) tcs.slice().reverse().forEach(x => tr.appendChild(x));
          // Arabic letters (drawn circles): every answer from the chosen side, beside its letter (Zaher 2026-12-13)
          forceDir = circles.length > 0; tcs.forEach(setDir); forceDir = false;
        });
      }
    }
    // pictures lying on the table (a figure beside the question or the statement): mirrored to the other side of the table
    const rows0H = rows0.map(tr => +tr.getAttribute('h') || 0), rsum = rows0H.reduce((a, b) => a + b, 0) || 1;
    const rowAt = cy => { let acc = g.y; for (let j = 0; j < rows0H.length; j++) { acc += rows0H[j] / rsum * g.h; if (cy < acc) return j; } return rows0H.length - 1; };
    const stemTxt = rows0.length ? U.desc(rows0[0], 'a', 't').filter(t => !inMath(t)).map(t => t.textContent).join('').replace(MARKC, '').trim() + (desc(rows0[0], 'm', 'oMath').length ? 'm' : '') : '';
    {
      for (const o of items) {
        if (o === el || targets.includes(o)) continue;
        const oc = U.core(o), cn = U.cnvOf(oc), nm = cn ? cn.getAttribute('name') || '' : '';
        if (/^UULA Choice Circle/.test(nm) || !['pic', 'grpSp', 'sp'].includes(oc.localName) || (oc.localName === 'sp' && !kid(oc, 'blipFill', 'p') && desc(oc, 'a', 't').length)) continue;
        const og = U.geomOf(o, pkg); if (!og) continue;
        const cx = og.x + og.w / 2, cy = og.y + og.h / 2;
        if (cx < g.x || cx > g.x + g.w || cy < g.y || cy > g.y + g.h) continue;
        if (only === 0 && cy > g.y + rows0H[0] * 1.5) continue;
        // a choice table: a picture in a choice row moves with its cell, to the start of the cell beside its letter
        // (Zaher 2026-12-13: two answer pictures fell into one cell)
        const ri = isChoice ? rowAt(cy) : 0;
        if (only >= 0 && ri !== only) continue;
        if (isChoice && ri > 0) {
          if (!flipped[ri]) continue;
          const i = Math.min(nCol - 1, Math.max(0, Math.floor((cx - g.x) / cw))), j = nCol - 1 - i, x0 = g.x + j * cw;
          const lead = 252000 + 36000;
          setXY(o, Math.round(rtl ? x0 + cw - lead - og.w : x0 + lead), og.y);
          continue;
        }
        // a true/false statement that is only a picture: at the start of its cell, after the red number (Zaher 2026-12-13)
        const tfPicOnly = isTF && rows0[rowAt(cy)] && !U.desc(rows0[rowAt(cy)], 'a', 't').map(t => t.textContent).join('').replace(/[\sأبab\u2063]/g, '');
        // the question only a picture: at the start of the row, after the red number
        if ((isChoice && !stemTxt) || tfPicOnly) { const want0 = rtl ? cx > g.x + g.w / 2 : cx < g.x + g.w / 2; if (!want0) setXY(o, g.x + g.w - (og.x - g.x) - og.w, og.y); continue; }
        const want = rtl ? cx < g.x + g.w / 2 : cx > g.x + g.w / 2;      // already on the side away from the text
        if (!want) setXY(o, g.x + g.w - (og.x - g.x) - og.w, og.y);
      }
    }
    // the circles follow their cells, to the start of each cell
    bands.forEach((bb, bi) => {
      const ri = bi + 1;
      if (only >= 0 && ri !== only) return;
      for (const ci of bb) {
        const j = flipped[ri] ? nCol - 1 - ci.i : ci.i, cx = g.x + j * cw;
        setXY(ci.o, rtl ? cx + cw - 72000 - CIRC_D : cx + 72000, ci.g.y);
      }
    });
    // the ROOT CAUSE of the empty tables (Zaher's file, 2026-12-10): PowerPoint saves a row id <a:extLst> after the cells of
    // each row; moving the cells put it before them, and PowerPoint then drops every cell of the row. It must stay last
    for (const c of cores) for (const tr of desc(c, 'a', 'tr')) for (const x of kids(tr, 'extLst', 'a')) tr.appendChild(x);
    for (const c of cores) for (const tg of desc(c, 'a', 'tblGrid')) for (const x of kids(tg, 'extLst', 'a')) tg.appendChild(x);
    done++;
  }
  // a cursor mark left in any other object
  for (const n of desc(doc, 'p', 'cNvPr')) { const v = n.getAttribute('name') || ''; if (/ #ursel$/.test(v)) n.setAttribute('name', v.replace(/ #ursel$/, '')); }
  for (const t of U.desc(doc, 'a', 't')) if (t.textContent.includes(MARKC)) t.textContent = t.textContent.split(MARKC).join('');
  UR.markNames(doc);
  const tIdx = targets.map(el => U.topItems(doc).indexOf(el));
  return { xml: UR.serialize(doc), count: done, rowOnly, kind: tblKind, tables: tIdx };
}
// the side a choice row reads from now: the first cell's paragraph direction
function cellDir(tcs) {
  const pp = tcs.map(tc => desc(tc, 'a', 'pPr')[0]).find(Boolean);
  return pp ? pp.getAttribute('rtl') === '1' : false;
}

return { insert, convert, flip, fixInstr, MARKC, lastNum, styleOf, CIRC_D, CHOICE_H };
})();
if (typeof module !== 'undefined') module.exports = UOBJ;
