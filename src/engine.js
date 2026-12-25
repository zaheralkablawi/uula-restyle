// UULA Restyle — XML engine: turns one slide (a single-slide package from slide.exportAsBase64)
// into the UULA study-guide style, and builds the ready templates. No Office.js here.
const UR = (() => {
'use strict';
const NS = {
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  m: 'http://schemas.openxmlformats.org/officeDocument/2006/math',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  a14: 'http://schemas.microsoft.com/office/drawing/2010/main',
  rel: 'http://schemas.openxmlformats.org/package/2006/relationships',
  ct: 'http://schemas.openxmlformats.org/package/2006/content-types'
};
const PT = 12700;
// the page grid of the UULA layout ("Math Grid"): horizontal lines every 6.695pt from y=22.58 to 725.66,
// and the vertical guides below. Two grid steps = one line of 11pt text.
const G = Math.round(6.695 * PT);
const Y0 = Math.round(22.58 * PT);
const ROW = 2 * G;
const XGUIDES = [36, 51.2, 76.24, 85.98, 258.4, 270, 280.4, 397.92, 454.16, 463.79, 488.8, 504].map(v => Math.round(v * PT));
const snapUp = y => Y0 + Math.max(0, Math.ceil((y - Y0 - 0.3 * PT) / G)) * G;
const snapNear = y => Y0 + Math.max(0, Math.round((y - Y0) / G)) * G;
const snapX = (x, tol) => { let best = x, d = (tol == null ? 12 : tol) * PT; for (const g of XGUIDES) if (Math.abs(g - x) < d) { d = Math.abs(g - x); best = g; } return best; };
const M = 36 * PT;                          // side margins
const FOOT = 54 * PT;                       // space kept for the footer
const REL_IMG = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const REL_LINK = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';

// ---------- the UULA design system ----------
const C = {
  chapter: 'A6A6A6', lesson: '1F71DE', topic: '000000', body: '000000', qhead: 'FF0000', q: 'FF0000',
  answer: '1F71DE', answerOk: '2070DF', givens: '00B050', formula: 'FE00FE', otherform: 'C45A11',
  pill: '1F71DE', grid: 'D9D9D9', head: 'CAD0D8', mainCol: 'DAE0E9', alt: 'F1F1F1'
};
const STY = {
  chapter: { sz: 1100, b: 1, c: C.chapter },
  lesson: { sz: 2200, b: 1, c: C.lesson },
  topic: { sz: 1650, b: 1, c: C.topic },
  body: { sz: 1100, c: C.body, keepB: 1 },
  choice: { sz: 1100, c: '000000', keepB: 1, ind: 1 },
  boxtitle: { sz: 1100, b: 1, c: '000000' },
  qhead: { sz: 1100, b: 1, c: C.qhead },
  qheadBlack: { sz: 1100, b: 1, c: '000000' },
  question: { sz: 1100, c: '000000', q: 1 },                 // the skill: question text is not bold
  answer: { sz: 1100, c: C.answer, ind: 1 },                 // the skill: answers are not bold
  source: { sz: 1100, b: 1, c: '000000' },
  label: { sz: 1100, c: '000000', keepB: 1 },         // small labels beside pictures / inside groups
  qcont: { sz: 1100, c: '000000' }                    // the lines that continue a question (not bold, like the question)
};
// containers: fill, icon, icon tint (for the vertical line)
const BOX = {
  note: { fill: 'FBEBD3', icon: 'bulb', name: 'Note' },
  quote: { fill: 'E1EFD8', icon: 'book', line: '2AB672', name: 'Quote' },
  def: { fill: 'E1EFD8', icon: 'book', line: '2AB672', name: 'Definition' },
  formula: { fill: 'D3E4F5', icon: null, name: 'Formula' },
  other: { fill: 'FBEBD3', icon: 'star', name: 'Other Form' },
  activity: { fill: 'F1F1F1', icon: 'palette', name: 'Activity' },
  mars: { fill: 'F1F1F1', icon: 'alien', name: 'Challenge' },   // the 👽 of the guide's «أسئلة من المريخ» page (p.60, Zaher 2026-12-22); 🎯 is the practice quiz QR box
  practice: { fill: 'F1F1F1', icon: null, name: 'Practice' }
};
const TEXT_ROLES = ['chapter', 'lesson', 'topic', 'body', 'bullets', 'qhead', 'question', 'answer', 'choice'];
const BOX_ROLES = ['note', 'quote', 'def', 'formula', 'other', 'activity', 'mars'];
const PIN = /^UULA:([a-z]+)\s*/;
const PALETTE = ['000000', 'FFFFFF', 'A6A6A6', '1F71DD', '1F71DE', '1F71DC', '2070DF', 'FF0000', '00B050', 'FE00FE', 'C45A11', 'FFC000'];
const CIRC = /[①-⓿❶-➓㉑-㉟㊱-㊿]/;
const CIRC_SPLIT = /([①-⓿❶-➓㉑-㉟㊱-㊿]+)/;
const AR = /[؀-ۿݐ-ݿﭐ-﷿ﹰ-﻿]/;

// ---------- DOM helpers ----------
const kids = (el, ln, ns) => el ? [...el.children].filter(c => c.localName === ln && (!ns || c.namespaceURI === NS[ns])) : [];
const kid = (el, ln, ns) => kids(el, ln, ns)[0] || null;
const desc = (el, ns, ln) => el ? [...el.getElementsByTagNameNS(NS[ns], ln)] : [];
const mk = (doc, ns, ln) => doc.createElementNS(NS[ns], ns + ':' + ln);
const parseXml = s => new DOMParser().parseFromString(s, 'application/xml');
// (data-ur-sol marks an answer cell while converting; it is not OOXML, so it never leaves the engine)
const serialize = d => new XMLSerializer().serializeToString(d).replace(/ data-ur-sol="1"/g, "");
const XMLNS = 'xmlns:a="' + NS.a + '" xmlns:p="' + NS.p + '" xmlns:r="' + NS.r + '" xmlns:m="' + NS.m + '"';
function frag(doc, xml) {
  const w = parseXml('<w ' + XMLNS + '>' + xml + '</w>');
  return doc.importNode(w.documentElement.firstElementChild, true);
}
function placeChild(parent, el, order) {
  const idx = order.indexOf(el.localName);
  for (const c of [...parent.children]) {
    if (c === el) continue;
    if (order.indexOf(c.localName) > idx) { parent.insertBefore(el, c); return el; }
  }
  parent.appendChild(el); return el;
}
const removeKids = (el, names) => { if (el) for (const c of [...el.children]) if (names.includes(c.localName)) el.removeChild(c); };
const hasAncestor = (el, test) => { for (let e = el.parentNode; e && e.nodeType === 1; e = e.parentNode) if (test(e)) return true; return false; };
const inMath = el => hasAncestor(el, e => e.namespaceURI === NS.m);
const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

const FILLS = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];
const RPR_ORDER = ['ln', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'effectLst', 'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'];
const PPR_ORDER = ['lnSpc', 'spcBef', 'spcAft', 'buClrTx', 'buClr', 'buSzTx', 'buSzPct', 'buSzPts', 'buFontTx', 'buFont', 'buNone', 'buAutoNum', 'buChar', 'buBlip', 'tabLst', 'defRPr', 'extLst'];
const SPPR_ORDER = ['xfrm', 'custGeom', 'prstGeom', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'];
const TCPR_ORDER = ['lnL', 'lnR', 'lnT', 'lnB', 'lnTlToBr', 'lnBlToTr', 'cell3D', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'headers', 'extLst'];
const BODYPR_ORDER = ['prstTxWarp', 'noAutofit', 'normAutofit', 'spAutoFit', 'scene3d', 'sp3d', 'flatTx', 'extLst'];

// ---------- colors ----------
const PRST = { black: '000000', white: 'FFFFFF', red: 'FF0000', blue: '0000FF', darkBlue: '00008B', navy: '000080', gray: '808080', grey: '808080', yellow: 'FFFF00', green: '008000' };
const rgb = h => [0, 2, 4].map(i => parseInt(h.substr(i, 2), 16));
const isRed = ([r, g, b]) => r > 170 && g < 110 && b < 110;
const isBlue = ([r, g, b]) => b > 140 && r < 120 && b - r > 60;
const isGreen = ([r, g, b]) => g > 120 && r < 110 && b < 120 && g - r > 50;
const isMagenta = ([r, g, b]) => r > 170 && b > 170 && g < 90;
const isOrange = ([r, g, b]) => r > 170 && g > 60 && g < 150 && b < 60;
const lum = h => { const [r, g, b] = rgb(h); return 0.299 * r + 0.587 * g + 0.114 * b; };

function readTheme(files) {
  const scheme = {};
  if (!files.theme) return scheme;
  const cs = desc(parseXml(files.theme), 'a', 'clrScheme')[0];
  if (!cs) return scheme;
  for (const c of cs.children) {
    const s = kid(c, 'srgbClr'), y = kid(c, 'sysClr');
    scheme[c.localName] = s ? s.getAttribute('val').toUpperCase() : y ? (y.getAttribute('lastClr') || '000000').toUpperCase() : null;
  }
  scheme.tx1 = scheme.dk1; scheme.bg1 = scheme.lt1; scheme.tx2 = scheme.dk2; scheme.bg2 = scheme.lt2;
  return scheme;
}
function colorOf(container, ctx) {
  if (!container) return null;
  for (const c of container.children) {
    const v = c.getAttribute('val');
    let hex = null;
    if (c.localName === 'srgbClr') hex = (v || '').toUpperCase();
    else if (c.localName === 'schemeClr') hex = ctx.scheme[v] || null;
    else if (c.localName === 'prstClr') hex = PRST[v] || null;
    else if (c.localName === 'sysClr') hex = (c.getAttribute('lastClr') || (v === 'windowText' ? '000000' : 'FFFFFF')).toUpperCase();
    else continue;
    // lumMod / lumOff tints (bg1 lumMod 85% = light gray …)
    const lm = kid(c, 'lumMod'), lo = kid(c, 'lumOff');
    if (hex && (lm || lo)) {
      const f = lm ? +lm.getAttribute('val') / 1e5 : 1, o = lo ? +lo.getAttribute('val') / 1e5 : 0;
      hex = rgb(hex).map(x => Math.max(0, Math.min(255, Math.round(x * f + 255 * o))).toString(16).padStart(2, '0')).join('').toUpperCase();
    }
    return hex;
  }
  return null;
}
function solid(doc, hex) { const f = mk(doc, 'a', 'solidFill'), s = mk(doc, 'a', 'srgbClr'); s.setAttribute('val', hex); f.appendChild(s); return f; }
function setSolid(parent, hex, order) { removeKids(parent, FILLS); return placeChild(parent, solid(parent.ownerDocument, hex), order); }

// ---------- package ----------
async function openPackage(b64) {
  const zip = await JSZip.loadAsync(b64, { base64: true });
  const names = Object.keys(zip.files);
  const slidePath = names.find(n => /^ppt\/slides\/slide\d+\.xml$/.test(n));
  const relsPath = slidePath.replace('slides/', 'slides/_rels/') + '.rels';
  const files = { slide: await zip.file(slidePath).async('string') };
  // the review marks drawn on the slide («Show marks») are never part of the work: they go before anything reads the slide
  if (/name="UULA Mark/.test(files.slide)) {
    const d = parseXml(files.slide);
    for (const n of [...desc(d, 'p', 'cNvPr')].filter(n => /^UULA Mark/.test(n.getAttribute('name') || ''))) { const sp = n.parentNode && n.parentNode.parentNode; if (sp && sp.parentNode) sp.parentNode.removeChild(sp); }
    files.slide = serialize(d);
  }
  files.rels = zip.file(relsPath) ? await zip.file(relsPath).async('string')
    : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + NS.rel + '"/>';
  let slideW = 6858000, slideH = 9899650;
  const pres = zip.file('ppt/presentation.xml');
  if (pres) {
    const sz = desc(parseXml(await pres.async('string')), 'p', 'sldSz')[0];
    if (sz) { slideW = +sz.getAttribute('cx'); slideH = +sz.getAttribute('cy'); }
  }
  const th = names.find(n => /^ppt\/theme\/theme\d+\.xml$/.test(n));
  if (th) files.theme = await zip.file(th).async('string');
  const layouts = [];
  try {
    const rels = parseXml(files.rels);
    const lr = desc(rels, 'rel', 'Relationship').find(r => /slideLayout$/.test(r.getAttribute('Type')));
    if (lr) {
      const lp = 'ppt/slideLayouts/' + lr.getAttribute('Target').split('/').pop();
      layouts.push(await zip.file(lp).async('string'));
      const lrels = parseXml(await zip.file(lp.replace('slideLayouts/', 'slideLayouts/_rels/') + '.rels').async('string'));
      const mr = desc(lrels, 'rel', 'Relationship').find(r => /slideMaster$/.test(r.getAttribute('Type')));
      if (mr) layouts.push(await zip.file('ppt/slideMasters/' + mr.getAttribute('Target').split('/').pop()).async('string'));
    }
  } catch (e) { /* no layout info */ }
  // a slide whose layout/master already carries the UULA footer keeps it from there
  const uulaMaster = layouts.some(x => /U U L A \. C O M|UULA Footer/.test(x));
  return { zip, slidePath, relsPath, files, slideW, slideH, layouts: layouts.map(parseXml), uulaMaster };
}
// the pixel size of every picture of the slide, by its relationship id (PNG, JPEG, GIF; others are left out)
async function picDims(pkg) {
  const out = {};
  try {
    const rels = parseXml(pkg.files.rels);
    for (const r of desc(rels, 'rel', 'Relationship')) {
      if (!/image$/.test(r.getAttribute('Type') || '')) continue;
      const path = 'ppt/' + (r.getAttribute('Target') || '').replace(/^\.\.\//, '').replace(/^\/ppt\//, '');
      const f = pkg.zip.file(path); if (!f) continue;
      const b = await f.async('uint8array');
      const u16 = i => (b[i] << 8) | b[i + 1], u32 = i => ((b[i] << 24) >>> 0) + (b[i + 1] << 16) + (b[i + 2] << 8) + b[i + 3];
      let d = null;
      if (b[0] === 0x89 && b[1] === 0x50) d = { w: u32(16), h: u32(20) };
      else if (b[0] === 0x47 && b[1] === 0x49) d = { w: b[6] | (b[7] << 8), h: b[8] | (b[9] << 8) };
      else if (b[0] === 0xFF && b[1] === 0xD8) {
        let i = 2;
        while (i + 9 < b.length) {
          if (b[i] !== 0xFF) { i++; continue; }
          const m = b[i + 1], len = u16(i + 2);
          if (m >= 0xC0 && m <= 0xCF && m !== 0xC4 && m !== 0xC8 && m !== 0xCC) { d = { w: u16(i + 7), h: u16(i + 5) }; break; }
          i += 2 + len;
        }
      }
      if (d && d.w > 0 && d.h > 0) out[r.getAttribute('Id')] = d;
    }
  } catch (e) { /* no sizes */ }
  return out;
}
// the tool's own pictures whose file was swapped for another picture of the deck (a QR or a box icon showing an image
// of text, Zaher 2026-12-22): told by the shape of the picture (a QR is about square, an equation image long), they get
// the tool's picture back. PowerPoint re-saves pictures, so the bytes can't be compared, only their proportions.
const OWN_PICS = [[/^UULA (Exam )?QR\b/, ['qr']], [/^UULA Trophy/, ['trophy']], [/^UULA Note Icon/, ['bulb']], [/^UULA Activity Icon/, ['palette']],
  [/^UULA Challenge Icon/, ['alien', 'einstein']], [/^UULA (Quote|Definition) Icon/, ['book']], [/^UULA Other Form Icon/, ['star']], [/^UULA Cancelled Icon/, ['warn']]];
const assetRatio = key => { try { const b = atob(UR_ASSETS[key].slice(0, 44)); const u32 = i => ((b.charCodeAt(i) << 24) >>> 0) + (b.charCodeAt(i + 1) << 16) + (b.charCodeAt(i + 2) << 8) + b.charCodeAt(i + 3); return u32(16) / u32(20); } catch (e) { return null; } };
async function fixSwappedPics(pkg) {
  if (!OWN_PICS.some(([re]) => new RegExp('name="' + re.source.slice(1)).test(pkg.files.slide))) return { count: 0 };
  const dims = await picDims(pkg), doc = parseXml(pkg.files.slide), rels = makeRels(pkg);
  let count = 0;
  for (const pic of desc(doc, 'p', 'pic')) {
    const nv = desc(pic, 'p', 'cNvPr')[0], name = nv ? nv.getAttribute('name') || '' : '';
    const own = OWN_PICS.find(([re]) => re.test(name)); if (!own) continue;
    const blip = desc(pic, 'a', 'blip')[0]; if (!blip) continue;
    const d = dims[blip.getAttributeNS(NS.r, 'embed') || blip.getAttribute('r:embed')]; if (!d) continue;
    const r = d.w / d.h;
    if (own[1].some(k => { const a = assetRatio(k); return a && Math.abs(Math.log(r / a)) < Math.log(1.6); })) continue;
    blip.setAttributeNS(NS.r, 'r:embed', rels.image(own[1][0]));
    for (const e of [...blip.children]) blip.removeChild(e);   // an SVG twin (extLst) would still show the wrong picture
    count++;
  }
  return count ? { count, xml: serialize(doc), rels } : { count: 0 };
}
// media + relationships added while building a slide
function makeRels(pkg) {
  const doc = parseXml(pkg.files.rels);
  const root = doc.documentElement;
  let n = 1;
  const used = new Set(desc(doc, 'rel', 'Relationship').map(r => r.getAttribute('Id')));
  const media = {};
  return {
    doc,
    image(key, data) {
      if (media[key]) return media[key];
      let id; do { id = 'rIdUR' + (n++); } while (used.has(id)); used.add(id);
      const file = 'ur_' + key + (/\.[a-z0-9]+$/i.test(key) ? '' : '.png');
      pkg.zip.file('ppt/media/' + file, data || UR_ASSETS[key], { base64: true });
      const r = doc.createElementNS(NS.rel, 'Relationship');
      r.setAttribute('Id', id); r.setAttribute('Type', REL_IMG); r.setAttribute('Target', '../media/' + file);
      root.appendChild(r);
      return (media[key] = id);
    },
    link(url) {
      let id; do { id = 'rIdURl' + (n++); } while (used.has(id)); used.add(id);
      const r = doc.createElementNS(NS.rel, 'Relationship');
      r.setAttribute('Id', id); r.setAttribute('Type', REL_LINK); r.setAttribute('Target', url); r.setAttribute('TargetMode', 'External');
      root.appendChild(r);
      return id;
    }
  };
}
// strings go into the zip as UTF-8 bytes: JSZip's own encoder can split an emoji / math letter (surrogate pair)
// that falls on one of its chunk borders, which PowerPoint then refuses
const utf8 = s => new TextEncoder().encode(s);
// every picture of the rebuilt slide gets a file name of its own before the slide goes back into the deck. An exported
// slide names its pictures image1.png, image2.png… again, and in a big deck that already holds files of the same names
// PowerPoint (Mac) showed another picture of the deck in their place: a QR or the book icon of a green box became an
// image of text (Zaher 2026-12-22). The names only change: the files and every link to them stay the same.
async function uniqueMedia(pkg) {
  const stamp = Date.now().toString(36) + Math.floor(Math.random() * 1296).toString(36), map = {};
  pkg.zip.forEach(n => { const m = /^ppt\/media\/([^/]+)$/.exec(n); if (m) map[m[1]] = 'u' + stamp + '_' + m[1].replace(/^u[0-9a-z]+_/, ''); });
  const names = Object.keys(map);
  if (!names.length) return;
  for (const old of names) { const f = pkg.zip.file('ppt/media/' + old); const data = await f.async('uint8array'); pkg.zip.remove('ppt/media/' + old); pkg.zip.file('ppt/media/' + map[old], data); }
  const relFiles = []; pkg.zip.forEach(n => { if (/\.rels$/.test(n)) relFiles.push(n); });
  for (const n of relFiles) {
    let x = await pkg.zip.file(n).async('string'), y = x;
    y = y.replace(/Target="([^"]*?)media\/([^"/]+)"/g, (all, pre, f) => map[f] ? 'Target="' + pre + 'media/' + map[f] + '"' : all);
    if (y !== x) pkg.zip.file(n, utf8(y));
  }
}
// An object with equations is saved twice in the slide's XML (mc:AlternateContent): the mc:Choice copy with the
// equations (OMML), which PowerPoint shows, and an mc:Fallback copy without them (Zaher 2026-12-23: «حلها من جذورها،
// للمعادلات»). The tool reads and changes the Choice copy (core()); before the slide is built, the Fallback copy gets the
// same place, size, name and, for a table, the same column widths and row heights, so the two never disagree.
function syncAlt(xml) {
  if (xml.indexOf('AlternateContent') < 0) return xml;
  const doc = parseXml(xml);
  const all = [...doc.getElementsByTagName('*')].filter(e => e.localName === 'AlternateContent');
  if (!all.length) return xml;
  const copyAttrs = (from, to) => { if (!from || !to) return; for (const a of [...from.attributes]) to.setAttribute(a.name, a.value); };
  for (const ac of all) {
    const ch = kid(ac, 'Choice', 'mc'), c = ch && ch.firstElementChild; if (!c) continue;
    const xf = xfrmOf(c), nv = cnvOf(c), tbl = desc(c, 'a', 'tbl')[0];
    for (const fb of kids(ac, 'Fallback', 'mc')) {
      const f = fb.firstElementChild; if (!f) continue;
      const fx = xfrmOf(f);
      if (xf && fx) {
        for (const a of ['rot', 'flipH', 'flipV']) { if (xf.hasAttribute(a)) fx.setAttribute(a, xf.getAttribute(a)); else fx.removeAttribute(a); }
        for (const k of ['off', 'ext', 'chOff', 'chExt']) {
          const a = [...xf.children].find(e => e.localName === k), b = [...fx.children].find(e => e.localName === k);
          if (a && b) copyAttrs(a, b);
        }
      }
      const fn = cnvOf(f); if (nv && fn) fn.setAttribute('name', nv.getAttribute('name') || '');
      const ft = desc(f, 'a', 'tbl')[0];
      if (tbl && ft) {
        const g1 = kids(kid(tbl, 'tblGrid', 'a'), 'gridCol', 'a'), g2 = kids(kid(ft, 'tblGrid', 'a'), 'gridCol', 'a');
        if (g1.length === g2.length) g2.forEach((g, k) => g.setAttribute('w', g1[k].getAttribute('w')));
        const r1 = kids(tbl, 'tr', 'a'), r2 = kids(ft, 'tr', 'a');
        if (r1.length === r2.length) r2.forEach((r, k) => r.setAttribute('h', r1[k].getAttribute('h')));
      }
    }
  }
  return serialize(doc);
}
async function buildPackage(pkg, slideXml, rels) {
  pkg.zip.file(pkg.slidePath, utf8(syncAlt(slideXml)));
  if (rels) pkg.zip.file(pkg.relsPath, utf8(serialize(rels.doc)));
  await uniqueMedia(pkg);
  let ct = await pkg.zip.file('[Content_Types].xml').async('string');
  const TYPES = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', tif: 'image/tiff', tiff: 'image/tiff', emf: 'image/x-emf', wmf: 'image/x-wmf', svg: 'image/svg+xml', wdp: 'image/vnd.ms-photo' };
  const exts = new Set(['png']);
  pkg.zip.forEach(n => { const m = /^ppt\/media\/.+\.([a-z0-9]+)$/i.exec(n); if (m) exts.add(m[1].toLowerCase()); });
  let changed = false;
  for (const e of exts) if (TYPES[e] && !new RegExp('Extension="' + e + '"', 'i').test(ct)) { ct = ct.replace(/<Default /, '<Default Extension="' + e + '" ContentType="' + TYPES[e] + '"/><Default '); changed = true; }
  if (changed) pkg.zip.file('[Content_Types].xml', utf8(ct));
  return pkg.zip.generateAsync({ type: 'base64', compression: 'DEFLATE' });
}

// ---------- the correct choice, filled ----------
// the circled letter of the correct choice (ⓐ…ⓩ) turns white on a blue highlight in the text itself, so it stays exactly
// where it was and reads even in black-and-white print; its run is tagged (bmk="UULA:fill") so that «Hide solutions»
// gives the plain black ⓐ back. Targets: the objects named with " #urfill" (just marked), or — all = true — every choice
// marked correct before, or whose circled letter is blue. A box with several circled letters fills the blue one only.
const FILLED = c => { const p = c.codePointAt(0); return p >= 0x24D0 && p <= 0x24E9 ? String.fromCodePoint(0x1F150 + p - 0x24D0) : c; };
// the correct letter: white on a blue highlight, in the text itself (the run is tagged for «Hide solutions»)
function highlightLetter(doc, pr) {
  pr.setAttribute('bmk', 'UULA:fill:hl');
  removeKids(pr, FILLS); placeChild(pr, solid(doc, 'FFFFFF'), RPR_ORDER);
  removeKids(pr, ['highlight']); placeChild(pr, frag(doc, '<a:highlight><a:srgbClr val="1F71DE"/></a:highlight>'), RPR_ORDER);
}
const FILLED_BACK = c => { const p = c.codePointAt(0); return p >= 0x1F150 && p <= 0x1F169 ? String.fromCodePoint(0x24D0 + p - 0x1F150) : c; };
function fillCorrect(pkg, all) {
  const doc = parseXml(pkg.files.slide);
  const ctx = { scheme: readTheme(pkg.files), bodySz: 1100 };
  let n = 0, skipped = 0, dots = 0;
  // the drawn circles of the first try go (their letters come back from white)
  for (const el of topItems(doc)) { const nv = cnvOf(core(el)); if (nv && /UULA CorrectDot/.test(nv.getAttribute('name') || '') && !/^UULA Sol(Hidden|View)/.test(nv.getAttribute('name') || '')) { el.parentNode.removeChild(el); dots++; } }
  for (const el of topItems(doc)) {
    const c = core(el), nv = cnvOf(c); if (!nv || c.localName !== 'sp' || !kid(c, 'txBody', 'p')) continue;
    const name = nv.getAttribute('name') || '';
    if (/^UULA Sol(Hidden|View)/.test(name)) continue;
    const tagged = / #urfill$/.test(name);
    if (tagged) for (const x of allCores(el)) { const v = cnvOf(x); if (v) v.setAttribute('name', (v.getAttribute('name') || '').replace(/ #urfill$/, '')); }
    if (!all && !tagged) continue;
    const pinned = /^UULA:correct/.test(name);
    // letters filled by the first version (same size as ⓐ): they get the bigger size now
    let grown = false;
    for (const r of desc(c, 'a', 'r')) {
      const pr = kid(r, 'rPr', 'a'), bm = pr && /^UULA:fill(?::(\d+))?$/.exec(pr.getAttribute('bmk') || '');
      if (!bm) continue;
      if (bm[1]) pr.setAttribute('sz', bm[1]);
      for (const t of desc(r, 'a', 't')) t.textContent = [...t.textContent].map(FILLED_BACK).join('');
      highlightLetter(doc, pr); grown = true;
    }
    if (grown) { n++; continue; }
    // already done: nothing more
    if (desc(c, 'a', 'rPr').some(pr => pr.getAttribute('bmk') === 'UULA:fill:hl')) continue;
    const runs = desc(c, 'a', 'r').filter(r => /[ⓐ-ⓩ]/.test(desc(r, 'a', 't').map(t => t.textContent).join('')));
    if (!runs.length) continue;
    const colour = r => { const pr = kid(r, 'rPr', 'a'); return pr ? colorOf(kid(pr, 'solidFill', 'a'), ctx) : null; };
    const white = runs.filter(r => { const k = colour(r); return k && lum(k) > 240; });
    const blue = runs.filter(r => { const k = colour(r); return k && isBlue(rgb(k)); });
    let pick = white.length ? white : blue.length ? blue : (pinned || tagged) && runs.length === 1 ? runs : [];
    // one letter per box: the blue / white one; a single-letter run list with several letters in one run is ambiguous
    pick = pick.filter(r => [...desc(r, 'a', 't').map(t => t.textContent).join('')].filter(ch => /[ⓐ-ⓩ]/.test(ch)).length === 1);
    if (!pick.length) { if (pinned || tagged) skipped++; continue; }
    for (const r0 of pick.slice(0, 1)) {
      // the letter gets a run of its own (the text before / after it keeps its run), so only the letter changes size
      const t0 = kid(r0, 't', 'a'), txt = t0 ? t0.textContent : '';
      const chars = [...txt], at = chars.findIndex(ch => /[\u24D0-\u24E9]/.test(ch));
      if (at < 0) continue;
      const piece = str => { const x = r0.cloneNode(true); kid(x, 't', 'a').textContent = str; return x; };
      const before = chars.slice(0, at).join(''), after = chars.slice(at + 1).join('');
      if (before) r0.parentNode.insertBefore(piece(before), r0);
      if (after) r0.parentNode.insertBefore(piece(after), r0.nextSibling);
      t0.textContent = chars[at];
      const pr = kid(r0, 'rPr', 'a') || r0.insertBefore(mk(doc, 'a', 'rPr'), r0.firstChild);
      highlightLetter(doc, pr);
    }
    if (!pinned) for (const x of allCores(el)) { const v = cnvOf(x); if (v) v.setAttribute('name', 'UULA:correct ' + (v.getAttribute('name') || '').replace(/^UULA:[a-z]+\s*/, '')); }
    n++;
  }
  return { xml: serialize(doc), count: n, skipped, dots };
}

// ---------- QR picture + its link ----------
// a QR picture with its address written beside it: the picture becomes the small QR of the page (1.42 × 1.65 cm, 1.27 cm
// from the left edge, its top edge where it was), it opens the address when clicked, and the written address goes.
// With a selection (#ursel) only the selected pictures / addresses count; the missing half is the nearest one.
const URL_RE = /(https?:\/\/[^\s<>"]+|www\.[^\s<>"]+)/i;
const CM = 360000;
// the height for a QR (all in EMU): y0 where nothing hard (a figure, a table, a short text) is under it, else the nearest
// free one: level with a text, a row over or under something hard, or the last one above the footer (a page with none keeps y0)
function qrFreeY(y0, h, hard, texts, H) {
  const top = 22.58 * PT, end = H - 54 * PT - h, hits = y => hard.some(g => g.y < y + h - PT && g.y + g.h > y + PT);
  if (!hits(y0) && (y0 <= end + PT || y0 >= end + h)) return y0;
  const ys = [...texts, ...hard.flatMap(g => [g.y - h - G, g.y + g.h + G]), end]
    .filter(y => y >= top - PT && y <= end + PT && !hits(y)).sort((a, b) => Math.abs(a - y0) - Math.abs(b - y0));
  return ys.length ? Math.round(ys[0]) : y0;
}
function qrLink(pkg, opts) {
  opts = opts || {};
  const doc = parseXml(pkg.files.slide);
  const rels = makeRels(pkg);
  const items = topItems(doc).map(el => {
    const c = core(el), n = cnvOf(c);
    const g = geomOf(el, pkg) || { x: 0, y: 0, w: 0, h: 0 };
    const txt = c.localName === 'sp' && kid(c, 'txBody', 'p') ? textOf(c).trim() : '';
    return { el, c, n, name: n ? n.getAttribute('name') || '' : '', g, pic: c.localName === 'pic', txt };
  });
  const isSel = t => / #ursel$/.test(t.name);
  const anySel = items.some(isSel);
  const pics = items.filter(t => t.pic && t.g.w > 0 && t.g.h / t.g.w > 0.7 && t.g.h / t.g.w < 1.5);
  const urls = items.filter(t => t.txt && URL_RE.test(t.txt));
  const dist = (a, b) => Math.hypot(a.g.x + a.g.w / 2 - b.g.x - b.g.w / 2, a.g.y + a.g.h / 2 - b.g.y - b.g.h / 2);
  const pairs = [], usedP = new Set(), usedU = new Set();
  const selU = urls.filter(isSel), selP = pics.filter(isSel);
  // addresses first (each picks the nearest picture), then selected pictures without an address pick the nearest one
  const uList = anySel ? (selU.length ? selU : []) : urls;
  for (const u of uList) {
    const pool = (anySel && selP.length ? selP : pics).filter(p => !usedP.has(p));
    if (!pool.length) break;
    const p = pool.sort((a, b) => dist(a, u) - dist(b, u))[0];
    usedP.add(p); usedU.add(u); pairs.push({ p, u });
  }
  if (anySel) for (const p of selP) {
    if (usedP.has(p)) continue;
    const pool = urls.filter(u => !usedU.has(u)); if (!pool.length) break;
    const u = pool.sort((a, b) => dist(p, a) - dist(p, b))[0];
    usedP.add(p); usedU.add(u); pairs.push({ p, u });
  }
  // where the QR stands: its own height on the page, unless a picture, a table or a short text at the margin (an answer, a
  // choice) is there: a wide text gets narrower beside a QR, these cannot. Then the nearest free height (Science 9: 20 of
  // its 132 QR pictures came down on a figure or a table, 2026-12-24)
  const qW = 1.42 * CM, qH = 1.65 * CM, qX = opts.ltr ? pkg.slideW - 1.27 * CM - qW : 1.27 * CM, H = pkg.slideH || 9899650, placed = [];
  const away = t => t.g.x + t.g.w <= 0 || t.g.x >= pkg.slideW;
  const hard = items.filter(t => !usedP.has(t) && !usedU.has(t) && !away(t) && t.g.w > 0 && t.g.h > 0 && t.g.w < 0.95 * pkg.slideW
    && Math.min(t.g.x + t.g.w, qX + qW) - Math.max(t.g.x, qX) > PT && (t.c.localName !== 'sp' ? t.g.w > 20 * PT : t.g.w < 0.45 * pkg.slideW));
  const freeY = y0 => qrFreeY(y0, qH, [...hard.map(t => t.g), ...placed], items.filter(t => t.txt && !away(t) && t.g.w > 0.45 * pkg.slideW).map(t => t.g.y), H);
  pairs.forEach(({ p, u }, k) => {
    const url0 = URL_RE.exec(u.txt)[1].replace(/[.,;:)\]]+$/, '');
    const url = /^https?:/i.test(url0) ? url0 : 'https://' + url0;
    // the size of the page's QR, 1.27 cm from the left edge
    const x = kid(kid(p.c, 'spPr', 'p'), 'xfrm', 'a');
    if (x) {
      const off = kid(x, 'off', 'a'), ext = kid(x, 'ext', 'a');
      // the horizontal place is fixed; the top edge stays where it was (only the bottom edge moves with the new size)
      // p.151: at the right margin in the English and French booklets
      off.setAttribute('x', String(Math.round(opts.ltr ? pkg.slideW - 1.27 * CM - 1.42 * CM : 1.27 * CM)));
      ext.setAttribute('cx', String(Math.round(qW))); ext.setAttribute('cy', String(Math.round(qH)));
      const y = freeY(p.g.y); if (y !== p.g.y) off.setAttribute('y', String(y));
      placed.push({ y, h: qH });
    }
    // the click: an external link on the picture itself
    for (const h of [...kids(p.n, 'hlinkClick', 'a')]) p.n.removeChild(h);
    const h = doc.createElementNS(NS.a, 'a:hlinkClick');
    h.setAttributeNS(NS.r, 'r:id', rels.link(url));
    p.n.insertBefore(h, p.n.firstChild);
    p.n.setAttribute('descr', url);
    // the written address goes (a box that holds more than the address keeps the rest of its text)
    const rest = u.txt.replace(URL_RE, '').trim();
    if (!rest) u.el.parentNode.removeChild(u.el);
    else for (const t of desc(u.c, 'a', 't')) t.textContent = t.textContent.replace(URL_RE, '');
  });
  return { xml: serialize(doc), rels, count: pairs.length, pics: pics.length, urls: urls.length };
}

// ---------- shapes ----------
const SHAPE_TAGS = ['sp', 'pic', 'cxnSp', 'graphicFrame', 'grpSp', 'AlternateContent', 'contentPart'];
const spTreeOf = doc => desc(doc, 'p', 'spTree')[0];
const topItems = doc => [...spTreeOf(doc).children].filter(c => SHAPE_TAGS.includes(c.localName));
function core(el) {
  if (el.localName !== 'AlternateContent') return el;
  const ch = kid(el, 'Choice', 'mc') || kid(el, 'Fallback', 'mc');
  return ch ? ch.firstElementChild : el;
}
const allCores = el => el.localName === 'AlternateContent' ? [...kids(el, 'Choice', 'mc'), ...kids(el, 'Fallback', 'mc')].map(x => x.firstElementChild).filter(Boolean) : [el];
function xfrmOf(c) {
  if (!c) return null;
  if (c.localName === 'graphicFrame') return kid(c, 'xfrm', 'p');
  if (c.localName === 'grpSp') return kid(kid(c, 'grpSpPr', 'p'), 'xfrm', 'a');
  return kid(kid(c, 'spPr', 'p'), 'xfrm', 'a');
}
function phOf(c) {
  const nv = c && c.firstElementChild;
  return nv ? desc(nv, 'p', 'ph')[0] || null : null;
}
function geomFromXfrm(x) {
  if (!x) return null;
  const off = kid(x, 'off', 'a'), ext = kid(x, 'ext', 'a');
  if (!off || !ext) return null;
  return { x: +off.getAttribute('x'), y: +off.getAttribute('y'), w: +ext.getAttribute('cx'), h: +ext.getAttribute('cy') };
}
function geomOf(el, pkg) {
  const c = core(el);
  const g = geomFromXfrm(xfrmOf(c));
  if (g) return g;
  const ph = phOf(c);
  if (ph) {
    const type = ph.getAttribute('type') || 'body', idx = ph.getAttribute('idx');
    for (const L of pkg.layouts) for (const sp of desc(L, 'p', 'sp')) {
      const lph = phOf(sp); if (!lph) continue;
      const lt = lph.getAttribute('type') || 'body';
      if ((idx != null && lph.getAttribute('idx') === idx) || lt === type) {
        const lg = geomFromXfrm(xfrmOf(sp)); if (lg) return lg;
      }
    }
  }
  return null;
}
// write a position; for groups the children follow (chOff/chExt are left alone, so the group scales)
function setGeom(el, g) {
  for (const c of allCores(el)) {
    const doc = c.ownerDocument;
    let x = xfrmOf(c);
    if (!x) {
      if (c.localName === 'graphicFrame') { x = mk(doc, 'p', 'xfrm'); c.insertBefore(x, kid(c, 'graphic', 'a')); }
      else {
        const sp = kid(c, c.localName === 'grpSp' ? 'grpSpPr' : 'spPr', 'p'); if (!sp) continue;
        x = mk(doc, 'a', 'xfrm'); sp.insertBefore(x, sp.firstChild);
      }
      x.appendChild(mk(doc, 'a', 'off')); x.appendChild(mk(doc, 'a', 'ext'));
    }
    const off = kid(x, 'off', 'a'), ext = kid(x, 'ext', 'a');
    const n = v => { v = Math.round(+v); return isFinite(v) ? v : 0; };
    if (g.x != null) off.setAttribute('x', n(g.x));
    if (g.y != null) off.setAttribute('y', n(g.y));
    if (g.w != null) ext.setAttribute('cx', Math.max(0, n(g.w)));
    if (g.h != null) ext.setAttribute('cy', Math.max(0, n(g.h)));
    if (c.localName === 'grpSp' && g.keepChildren) {
      const co = kid(x, 'chOff', 'a'), ce = kid(x, 'chExt', 'a');
      if (co && ce) { /* children keep their own coordinates, the group frame maps them */ }
    }
  }
}
const textOf = el => desc(el, 'a', 't').map(t => t.textContent).join('') + desc(el, 'm', 't').map(t => t.textContent).join('');
const paraText = p => [...p.getElementsByTagNameNS(NS.a, 't'), ...p.getElementsByTagNameNS(NS.m, 't')].map(t => t.textContent).join('');
const isLineGeom = c => {
  if (c.localName === 'cxnSp') return true;
  const pg = desc(kid(c, 'spPr', 'p'), 'a', 'prstGeom')[0];
  return !!pg && /^(line|straightConnector1|bentConnector\d|curvedConnector\d)$/.test(pg.getAttribute('prst'));
};
function fillColorOf(c, ctx) {
  const spPr = kid(c, 'spPr', 'p');
  const sf = kid(spPr, 'solidFill', 'a');
  if (sf) return colorOf(sf, ctx);
  const gf = kid(spPr, 'gradFill', 'a');
  if (gf) { const gs = desc(gf, 'a', 'gs')[0]; return gs ? colorOf(gs, ctx) : null; }
  if (kid(spPr, 'noFill', 'a') || kid(spPr, 'blipFill', 'a')) return null;
  const ref = desc(kid(c, 'style', 'p'), 'a', 'fillRef')[0];
  return ref && +ref.getAttribute('idx') > 0 ? colorOf(ref, ctx) : null;
}
function cnvOf(c) { const nv = c && c.firstElementChild; return nv ? kid(nv, 'cNvPr', 'p') : null; }
function maxId(doc) { let m = 1; for (const n of desc(doc, 'p', 'cNvPr')) m = Math.max(m, +n.getAttribute('id') || 0); return m; }

// ---------- text helpers ----------
// size (hundredths of pt) of the first run in a paragraph, falling back to the body size
function runSz(p) {
  for (const r of desc(p, 'a', 'rPr')) if (r.getAttribute('sz')) return +r.getAttribute('sz');
  const e = kid(p, 'endParaRPr', 'a'); if (e && e.getAttribute('sz')) return +e.getAttribute('sz');
  return 0;
}
function runBold(p) {
  const rs = desc(p, 'a', 'r').filter(r => (kid(r, 't', 'a') || {}).textContent && kid(r, 't', 'a').textContent.trim());
  if (!rs.length) return false;
  return rs.every(r => { const pr = kid(r, 'rPr', 'a'); return pr && /^(1|true)$/.test(pr.getAttribute('b') || ''); });
}
function runColor(p, ctx) {
  for (const r of desc(p, 'a', 'r')) {
    const t = kid(r, 't', 'a'); if (!t || !t.textContent.trim()) continue;
    const pr = kid(r, 'rPr', 'a'); const sf = pr && kid(pr, 'solidFill', 'a');
    return sf ? colorOf(sf, ctx) : null;
  }
  for (const r of desc(p, 'm', 'r')) { const pr = desc(r, 'a', 'rPr')[0]; const sf = pr && kid(pr, 'solidFill', 'a'); if (sf) return colorOf(sf, ctx); }
  return null;
}
const hasBullet = p => { const pPr = kid(p, 'pPr', 'a'); return !!pPr && !!(kid(pPr, 'buChar', 'a') || kid(pPr, 'buAutoNum', 'a')); };
const bulletChar = p => { const pPr = kid(p, 'pPr', 'a'); const b = pPr && kid(pPr, 'buChar', 'a'); return b ? b.getAttribute('char') : null; };

// question / answer / heading patterns (Arabic + English)
const Q_START = /^\s*(س\s*[0-9٠-٩]+|سؤال|السؤال|علل|عل+ل|اذكر|اُذكر|عرّف|عرف|قارن|وضّح|وضح|اشرح|بيّن|بين\s|ما\s|ماذا|متى|لماذا|كيف|هل\s|أوجد|اوجد|احسب|بسّط|بسط|حل\s|حلّ|أثبت|اثبت|ارسم|أكمل|اكمل|اختر|ضع\s|صحح|Q\s*[0-9]|Find|Solve|Prove|Simplify|Evaluate|What|Why|How|Explain|Define)/i;
const Q_NUM = /^\s*([0-9٠-٩]{1,2}\s*[-.)]|[(]\s*[0-9٠-٩]{1,2}\s*[)])\s*\S/;
const Q_PREFIX = /^\s*(س\s*[0-9٠-٩]*\s*[:/\-).]|السؤال\s*\S*\s*:|سؤال\s*[0-9٠-٩]*\s*:|[0-9٠-٩]{1,2}\s*[-.)]|[(]\s*[0-9٠-٩]{1,2}\s*[)]|Q\s*[0-9]*\s*[:.)])\s*/i;
const A_START = /^\s*(ج\s*[0-9٠-٩]*\s*[:/\-]|الجواب|الإجابة|الاجابة|الحل\s*:|الحل$|Answer|Solution)/i;
// design team rule (Zaher 2026-12-24): a heading the questions still make sense without is BLACK bold
// («أجب عن الأسئلة التالية», «السؤال الأول», «من كراسة التمارين»); one they need («أكمل العبارات التالية», «تحقق من فهمك 5») stays red bold
const QHEAD_BLACK = /^\s*(أجب|اجب|السؤال\s+(ال)?[\u0600-\u06FF]+\s*[:：]?\s*$|من\s+كراسة\s+التمارين|تمارين\s*[:：]?\s*$|Answer\s+the\s+following)/i;
// the headings that take 3 rows under them, not 1: the black ones of the rule above, and «تمارين:» («من كراسة التمارين» in
// short; MA9S2 has 3 rows under each, ↕ closed them to 1, 2026-12-24)
const QHEAD_FAR = /^\s*(ال)?تمارين(\s|[:：]|$)/;
// a question that says itself what to do («علل لما يلي: …», «صح أم خطأ: …»): it stands on its own, unlike the statements in a
// row under one heading, so it takes 3 rows even when it and the one above it are one line each (Science 9, 2026-12-24)
const Q_OWN = /^\s*(علل|عل+ل|صح\s+[أا]م\s+خط[أا]|[أا]كمل|[أا]ختر|[أا]كتب|[أا]ذكر|[أا]درس|[أا]شرح|قارن|عدد\s|حدد|فسر|ماذا\s+يحدث|[أا]ي\s+مما|في\s+الجدول)/;
const QHEAD = /^\s*(أجب|اجب|مثال|أمثلة|حاول أن تحل|حاول ان تحل|تدريب|تمرين|تمارين|التمارين|أسئلة|اسئلة|تحقق من فهمك|Example|Exercise|Try)/i;
const PILL = /^\s*((?:تعريف|نظرية|خاصية|قاعدة|مسلّمة|مسلمة|نتيجة|Definition|Theorem|Property|Rule)\s*[0-9٠-٩]*\s*[:：])\s*/i;
const CHOICE = /^\s*([\u24B6-\u24E9]|[(]?[a-dA-Dأبجد]\s*[)]\s)/;
const KW = {
  note: /ملاحظة|ملاحظه|تنبيه|هام\b|مهم\b|انتبه|تذكّر|تذكر|Note|Important|Remember/i,
  quote: /قال تعالى|قال رسول الله|ﷺ|﴿|﴾|«|»|من كتاب|قال الشاعر/,
  def: /^\s*(تعريف|المفهوم|مفهوم|Definition)/i,
  formula: /قانون|معادلة|نظرية|القاعدة|الصيغة|Formula|Theorem/i,
  activity: /^\s*(نشاط|Activity)/i,
  mars: /إثراء|اثراء|تحدي|تحدٍّ|فكّر|فكر\b|سؤال ذكاء|من المريخ|Challenge/i,
  practice: /تـ*د*ر*ب\s*و\s*تـ*ف*و*ق|تدرب وتفوق|Practice\s*&\s*Succeed/i
};

// ---------- analysis ----------
// returns the items of the slide with a role each
function analyze(doc, pkg, ctx) {
  const W = pkg.slideW, H = pkg.slideH;
  const items = topItems(doc).map((el, i) => {
    const c = core(el);
    const it = { i, el, c, g: geomOf(el, pkg), tag: c.localName, kind: 'other', drop: null, role: null, text: '' };
    const cnv = cnvOf(c);
    it.name = cnv ? cnv.getAttribute('name') || '' : '';
    it.id = cnv ? cnv.getAttribute('id') : null;
    if (!it.g) { it.g = { x: 0, y: 0, w: 0, h: 0 }; it.nogeom = true; }
    const ph = phOf(c); it.ph = ph ? ph.getAttribute('type') || 'body' : null;
    it.text = textOf(c).trim();
    if (it.tag === 'pic') it.kind = 'pic';
    else if (it.tag === 'graphicFrame') it.kind = desc(c, 'a', 'tbl').length ? 'table' : 'object';
    else if (it.tag === 'grpSp') it.kind = 'group';
    else if (it.tag === 'contentPart') it.kind = 'ink';
    else if (isLineGeom(c)) it.kind = 'line';
    else if (it.tag === 'sp') it.kind = it.text ? 'text' : 'shape';
    if (it.tag === 'sp') it.fill = fillColorOf(c, ctx);
    it.off = it.g.x + it.g.w <= 0 || it.g.x >= W || it.g.y >= H || it.g.y + it.g.h <= 0;
    return it;
  });
  for (const it of items) classify(it, items, pkg, ctx);
  findContainers(items, pkg);
  return items;
}
function classify(it, items, pkg, ctx) {
  const W = pkg.slideW, H = pkg.slideH, g = it.g;
  if (it.off) { it.drop = it.kind === 'pic' ? 'offpic' : (it.kind === 'text' && /^(https?:|www\.)/i.test(it.text.replace(/\s+/g, '')) ? 'link' : 'off'); return; }
  if (/^UULA (Footer|Watermark)|^CustomPageNumber_/.test(it.name)) { it.drop = 'footer'; return; }
  const pin = PIN.exec(it.name);
  if (pin) { if (TEXT_ROLES.includes(pin[1])) it.pinText = pin[1]; else if (BOX_ROLES.includes(pin[1])) it.pinBox = pin[1]; else it.pinObj = pin[1]; if (it.kind === 'text') return; }
  if (['sldNum', 'ftr', 'dt'].includes(it.ph)) { it.drop = 'footer'; return; }
  if (it.kind === 'text' && /^UULA Other Form(\s|$)/.test(it.name)) { it.kind = 'chip'; return; }   // SG 4.4 «بصيغة أخرى»: already styled
  if (it.kind === 'text') {
    const t = it.text.replace(/\s+/g, ' ');
    if (/^[0-9٠-٩]{1,4}$/.test(t) && g.w < W * 0.25 && g.y > H * 0.85) { it.drop = 'pagenum'; return; }
    if (/^(صفحة|الصفحة|ص|Page|P\.)\s*[0-9٠-٩]{1,4}$/i.test(t) && g.y > H * 0.85) { it.drop = 'pagenum'; return; }
    if (g.y > H * 0.9 && (/U\s*U\s*L\s*A\s*\.\s*C\s*O\s*M/i.test(t) || /جـ*م*ـ*ي*ـ*ع.*محفوظة|حقوق/.test(t) || /^20\d\d\s*[—–-]\s*20\d\d$/.test(t))) { it.drop = 'footer'; return; }
  }
  if (it.kind === 'pic') {
    // a picture covering most of the slide is a background
    if (g.w > W * 0.85 && g.h > H * 0.6) { it.drop = 'keepbg'; return; }   // a background picture stays as it is
    // footer logo
    if (g.y > H * 0.92 && g.w < 60 * PT && g.h < 60 * PT) { it.drop = 'footer'; return; }
    const small = Math.max(g.w, g.h) < 100 * PT, linked = !!desc(it.c, 'a', 'hlinkClick').length;
    const r = g.h ? g.w / g.h : 0;
    if (small && (linked || (r > 0.75 && r < 1.3 && Math.max(g.w, g.h) < 70 * PT && g.x < W * 0.3))) { it.kind = 'qr'; return; }
    if (Math.max(g.w, g.h) < 22 * PT) { it.kind = 'icon'; return; }
    return;
  }
  if (it.kind === 'shape') {
    // a filled shape without text: card (container) candidate or decoration
    const edge = g.y <= 2 * PT || g.y + g.h >= H - 2 * PT;
    if (edge && g.w > W * 0.8 && g.h < H * 0.12) { it.drop = 'decor'; return; }     // header / footer strip
    if (it.fill && g.w > W * 0.3 && g.h > 18 * PT) { it.kind = 'card'; return; }
    if (g.w > W * 0.9 && g.h < 12 * PT) { it.drop = 'decor'; return; }       // colored strip
    if (!it.fill && !desc(it.c, 'a', 'ln').length) { it.drop = 'decor'; return; }
    return;
  }
  if (it.kind === 'line') {
    if (g.w > W * 0.85 && g.y < H * 0.2) { it.drop = 'decor'; return; }      // old header rule
    return;
  }
  if (it.kind === 'text') {
    // a big filled text shape works as a container holding its own text
    if (it.fill && lum(it.fill) < 250 && g.w > W * 0.45) { it.boxText = true; }
    else if (it.fill && g.w < W * 0.3) { it.kind = 'chip'; return; }      // small colored label (س / ج bubbles …)
  }
}
// cards hold the items whose centre lies inside them
function findContainers(items, pkg) {
  const cards = items.filter(t => !t.drop && (t.kind === 'card' || t.boxText));
  for (const t of items) {
    if (t.drop || t.kind === 'card' || t.boxText) continue;
    const cx = t.g.x + t.g.w / 2, cy = t.g.y + t.g.h / 2;
    let best = null;
    for (const k of cards) {
      const g = k.g;
      if (cx >= g.x && cx <= g.x + g.w && cy >= g.y && cy <= g.y + g.h && (!best || g.w * g.h < best.g.w * best.g.h)) best = k;
    }
    if (best) t.box = best;
  }
  // a card holding nothing is decoration
  for (const k of cards) if (k.kind === 'card' && !items.some(t => t.box === k)) k.drop = 'decor';
}
// container type from the text it holds and its original color
function boxType(k, members) {
  const nm = /^UULA (.+) Container/.exec(k.name || '');
  if (nm) { const key = Object.keys(BOX).find(b => BOX[b].name === nm[1]); if (key) return key; }
  const txt = [k.boxText ? k.text : '', ...members.filter(t => t.kind === 'text').map(t => t.text)].join(' ').replace(/\u0640/g, '');
  const first = txt.trim();
  if (KW.practice.test(first)) return 'practice';
  if (KW.activity.test(first)) return 'activity';
  if (KW.mars.test(first.slice(0, 60))) return 'mars';
  if (KW.note.test(first.slice(0, 40))) return 'note';
  if (KW.quote.test(first)) return 'quote';
  if (KW.def.test(first)) return 'def';
  const f = k.fill ? k.fill.toUpperCase() : '';
  if (f === 'FBEBD3') return 'note';
  if (f === 'E2F0D9' || f === 'E1EFD8') return 'def';
  if (f === 'F1F1F1') return 'activity';
  return 'formula';
}

// ---------- paragraph roles ----------
function paraRoles(it, ctx, pkg) {
  const ps = kids(kid(it.c, 'txBody', 'p'), 'p', 'a');
  const W = pkg.slideW, H = pkg.slideH;
  const out = [];
  let lastQ = -1;
  for (let k = 0; k < ps.length; k++) {
    const p = ps[k], t = paraText(p).replace(/\u0640/g, '').trim();
    let role = 'body';
    const col = runColor(p, ctx), crgb = col && /^[0-9A-F]{6}$/.test(col) ? rgb(col) : null;
    const sz = runSz(p), bold = runBold(p), bu = bulletChar(p);
    const body = ctx.bodySz || 1100;
    const big = sz && sz >= body * 1.2, nPar = ps.filter(x => paraText(x).trim()).length;
    if (!t) role = out.length ? out[out.length - 1].role : 'body';
    else if (it.ph === 'title' || it.ph === 'ctrTitle') role = 'lesson';
    else if (A_START.test(t)) role = 'answer';
    else if (CHOICE.test(t) || (CIRC.test(t.charAt(0)) && /[Ⓐ-ⓩ]/.test(t))) role = 'choice';
    else if (bu === 'Q' || bu === 'س') role = 'question';
    else if (QHEAD.test(t) && (t.length < 140)) role = 'qhead';
    else if (crgb && isRed(crgb) && bold && t.length < 160 && !/[؟?]\s*$/.test(t)) role = 'qhead';
    else if (crgb && isBlue(crgb) && lastQ >= 0) role = 'answer';
    else if (Q_START.test(t) || Q_NUM.test(t) || /[؟?]\s*$/.test(t)) role = 'question';
    else if (crgb && isBlue(crgb) && (!sz || sz <= body * 1.15)) role = 'answer';
    else if (((bold && (!sz || sz >= body)) || big) && t.length < 70 && nPar <= 2 && !hasBullet(p) && !/[.:،,]\s*$/.test(t)) role = it.box ? 'boxtitle' : 'topic';
    if (role === 'question') lastQ = k;
    out.push({ p, role, text: t, bullet: hasBullet(p) && bu !== 'Q' && bu !== 'س', col: col });
  }
  // a lone short first line ending with ':' followed by questions introduces them
  for (let k = 0; k < out.length - 1; k++) if (out[k].role === 'question' && /[:：]\s*$/.test(out[k].text) && out[k + 1].role === 'question') out[k].role = 'qhead';
  return out;
}
// chapter + lesson at the top of the slide
function headerRoles(items, pkg) {
  const H = pkg.slideH;
  const texts = items.filter(t => !t.drop && t.kind === 'text' && !t.box && t.g.y < H * 0.16);
  if (!texts.length) return;
  const sz = t => Math.max(...kids(kid(t.c, 'txBody', 'p'), 'p', 'a').map(runSz), 0);
  const title = texts.find(t => t.ph === 'title' || t.ph === 'ctrTitle')
    || texts.filter(t => sz(t) >= 1600 && t.text.length < 120).sort((a, b) => sz(b) - sz(a) || a.g.y - b.g.y)[0];
  if (title) {
    title.role = 'lesson';
    const above = texts.filter(t => t !== title && t.g.y + t.g.h <= title.g.y + title.g.h * 0.5 && t.text.length < 80);
    if (above.length) above.sort((a, b) => a.g.y - b.g.y)[0].role = 'chapter';
  } else {
    const ch = texts.find(t => /الوحدة|الفصل|Unit|Chapter/.test(t.text) && t.text.length < 80 && sz(t) <= 1200);
    if (ch) ch.role = 'chapter';
  }
}

// ---------- styling ----------
function snapColor(hex, role) {
  // keep meaningful colors, snapped to the palette; everything else takes the role color
  if (!hex || !/^[0-9A-F]{6}$/.test(hex)) return null;
  const c = rgb(hex);
  if (isMagenta(c)) return C.formula;
  if (isGreen(c)) return C.givens;
  if (isOrange(c) && role !== 'qhead') return C.otherform;
  if (isRed(c) && role === 'answer') return C.answer;              // a solution is always blue (old red answers too)
  if (isRed(c) && (role === 'body' || role === 'label')) return 'FF0000';
  if (isBlue(c) && (role === 'body' || role === 'question' || role === 'label' || role === 'choice' || role === 'qcont')) return C.answer;
  return null;
}
function styleRPr(rPr, st, role, keepCol, math) {
  const doc = rPr.ownerDocument;
  rPr.setAttribute('sz', String(st.sz));
  if (st.b) rPr.setAttribute('b', '1');
  else if (!st.keepB) rPr.removeAttribute('b');
  ['i', 'u', 'strike', 'cap', 'spc', 'kern', 'baseline'].forEach(a => { if (a !== 'baseline' && a !== 'i') rPr.removeAttribute(a); });
  if (!math) rPr.removeAttribute('i');
  const old = kid(rPr, 'solidFill', 'a');
  const oldHex = old ? colorOf(old, { scheme: {} }) : null;
  removeKids(rPr, ['ln', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'effectLst', 'effectDag', 'highlight']);
  const keep = keepCol ? snapColor(keepCol, role) || snapColor(oldHex, role) : null;
  let col = keep || st.c;
  // the correct choice of a multiple-choice question: bold 2070DF (the skill); an answer marked inside a question: 1F71DE, not bold
  const mark = rPr.getAttribute('bmk') || '';
  if (mark === 'UULA:correct' || (role === 'choice' && col === C.answer)) { col = C.answerOk; rPr.setAttribute('b', '1'); }
  else if (mark === 'UULA:answer') { col = C.answer; rPr.removeAttribute('b'); }
  placeChild(rPr, solid(doc, col), RPR_ORDER);
  if (!math) {
    removeKids(rPr, ['latin', 'ea', 'cs']);
    for (const t of ['latin', 'cs']) { const e = mk(doc, 'a', t); e.setAttribute('typeface', 'UULA Sans'); placeChild(rPr, e, RPR_ORDER); }
  }
}
// circled numbers / letters are always black (split runs when needed)
function blackCircles(root) {
  const doc = root.ownerDocument;
  const setBlack = r => {
    let rPr = [...r.children].find(n => n.localName === 'rPr');
    if (!rPr) { rPr = mk(doc, 'a', 'rPr'); rPr.setAttribute('lang', 'ar-KW'); r.insertBefore(rPr, r.firstChild); }
    removeKids(rPr, FILLS);
    placeChild(rPr, solid(doc, '000000'), RPR_ORDER);
  };
  for (const r of [...desc(root, 'a', 'r'), ...desc(root, 'm', 'r')]) {
    const t = [...r.children].find(x => x.localName === 't'); if (!t || !CIRC.test(t.textContent)) continue;
    if (hasAncestor(r, e => e.localName === 'tc' && e.getAttribute('data-ur-sol') === '1')) continue;
    const parts = t.textContent.split(CIRC_SPLIT).filter(s => s.length);
    if (parts.length === 1) { setBlack(r); continue; }
    for (const s of parts) {
      const c = r.cloneNode(true); const ct = [...c.children].find(x => x.localName === 't'); ct.textContent = s;
      if (/^\s|\s$/.test(s)) ct.setAttribute('xml:space', 'preserve');
      if (CIRC.test(s)) setBlack(c);
      r.parentNode.insertBefore(c, r);
    }
    r.parentNode.removeChild(r);
  }
}
function setPPr(p, opt) {
  const doc = p.ownerDocument;
  let pPr = kid(p, 'pPr', 'a');
  if (!pPr) { pPr = mk(doc, 'a', 'pPr'); p.insertBefore(pPr, p.firstChild); }
  const tabs = kid(pPr, 'tabLst', 'a');
  while (pPr.firstChild) pPr.removeChild(pPr.firstChild);
  ['lvl', 'marR', 'defTabSz', 'eaLnBrk', 'fontAlgn', 'latinLnBrk', 'hangingPunct'].forEach(a => pPr.removeAttribute(a));
  pPr.setAttribute('algn', opt.algn); pPr.setAttribute('rtl', opt.rtl ? '1' : '0');
  pPr.setAttribute('marL', String(opt.marL || 0)); pPr.setAttribute('indent', String(opt.indent || 0));
  const add = x => { const w = parseXml('<w ' + XMLNS + '>' + x + '</w>').documentElement; for (const n of [...w.children]) pPr.appendChild(doc.importNode(n, true)); };
  add('<a:lnSpc><a:spcPct val="100000"/></a:lnSpc>');
  add('<a:spcBef><a:spcPts val="0"/></a:spcBef>');
  add('<a:spcAft><a:spcPts val="0"/></a:spcAft>');
  if (opt.bullet === 'Q') add('<a:buClr><a:srgbClr val="FF0000"/></a:buClr><a:buSzPct val="100000"/><a:buFont typeface="UULA Sans Black" panose="00000300000000000000" pitchFamily="2" charset="-78"/><a:buChar char="Q"/>');
  else if (opt.bullet === '§') add('<a:buFont typeface="Wingdings" pitchFamily="2" charset="2"/><a:buChar char="§"/>');
  else if (opt.bullet && opt.bullet.auto) { const b = frag(doc, '<a:buAutoNum type="' + opt.bullet.auto + '"/>'); if (opt.bullet.start) b.setAttribute('startAt', opt.bullet.start); add('<a:buFontTx/>'); pPr.appendChild(b); }
  else add('<a:buNone/>');
  if (tabs) pPr.appendChild(tabs);
  return pPr;
}
// normalise the text body of a shape (insets 0, autofit, top anchor)
function setBody(c, opt) {
  const doc = c.ownerDocument;
  const tb = kid(c, 'txBody', 'p'); if (!tb) return;
  const bp = kid(tb, 'bodyPr', 'a');
  const ins = opt.ins || [0, 0, 0, 0];
  ['lIns', 'tIns', 'rIns', 'bIns'].forEach((a, k) => bp.setAttribute(a, String(ins[k])));
  bp.setAttribute('wrap', opt.wrap || 'square'); bp.setAttribute('rtlCol', '0');
  bp.setAttribute('anchor', opt.anchor || 't');
  ['vert', 'numCol', 'spcCol', 'rot', 'upright'].forEach(a => bp.removeAttribute(a));
  removeKids(bp, ['prstTxWarp', 'noAutofit', 'normAutofit', 'spAutoFit']);
  placeChild(bp, mk(doc, 'a', opt.autofit === false ? 'noAutofit' : 'spAutoFit'), BODYPR_ORDER);
  const ls = kid(tb, 'lstStyle', 'a'); if (ls) while (ls.firstChild) ls.removeChild(ls.firstChild);
}
function plainShape(c, keepFill) {
  const doc = c.ownerDocument;
  const spPr = kid(c, 'spPr', 'p'); if (!spPr) return;
  removeKids(spPr, ['effectLst', 'effectDag', 'scene3d', 'sp3d']);
  if (!keepFill) {
    removeKids(spPr, [...FILLS, 'ln']);
    placeChild(spPr, mk(doc, 'a', 'noFill'), SPPR_ORDER);
    placeChild(spPr, frag(doc, '<a:ln><a:noFill/></a:ln>'), SPPR_ORDER);
  }
  const x = xfrmOf(c); if (x) { x.removeAttribute('rot'); x.removeAttribute('flipH'); x.removeAttribute('flipV'); }
  const st = kid(c, 'style', 'p'); if (st) c.removeChild(st);
}
// style every paragraph of a text item; returns the roles found (for spacing)
function styleText(it, ctx, pkg, forcedRole) {
  const c = it.c;
  let roles = forcedRole ? kids(kid(c, 'txBody', 'p'), 'p', 'a').map(p => ({ p, role: forcedRole === 'bullets' ? 'body' : forcedRole, text: paraText(p).trim(), bullet: forcedRole === 'bullets' ? !!paraText(p).trim() : hasBullet(p), col: runColor(p, ctx) })) : paraRoles(it, ctx, pkg);
  // a box marked "question" keeps its answer lines as answers
  if (forcedRole === 'question') {
    const auto = paraRoles(it, ctx, pkg);
    let seenQ = false;
    roles.forEach((r, k) => {
      if (!r.text && !desc(r.p, 'm', 'oMath').length) return;
      if (seenQ && auto[k] && ['answer', 'choice'].includes(auto[k].role)) r.role = auto[k].role;
      // the lines that continue a question (an equation, the rest of the sentence) sit under it without a new Q
      else if (seenQ && !(auto[k] && auto[k].role === 'question') && !Q_START.test(r.text) && !Q_NUM.test(r.text)) r.role = 'qcont';
      if (r.role === 'question') seenQ = true;
    });
  }
  const arAll = AR.test(it.text);
  let stripped = false;
  for (const pr of roles) {
    const st = (pr.role === 'qhead' && QHEAD_BLACK.test(pr.text || '')) ? STY.qheadBlack : (STY[pr.role] || STY.body);
    let ar = pr.text ? AR.test(pr.text) : arAll;
    if (pr.role === 'choice' && ctx.choiceDir) { ar = ctx.choiceDir === 'rtl'; choiceLetterDir(pr.p, ar); }
    // an equation line inside an Arabic box stays on the right with the text around it
    if (!ar && arAll && !(pr.role === 'choice' && ctx.choiceDir) && pr.role !== 'question' && desc(pr.p, 'm', 'oMath').length && !desc(pr.p, 'a', 't').some(x => /[A-Za-z]{3,}/.test(x.textContent))) ar = true;
    let bullet = null, marL = 0, indent = 0;
    if (st.q) {
      bullet = 'Q'; marL = 182880; indent = -182880;
      const t0 = desc(pr.p, 'a', 't')[0];
      if (t0 && Q_PREFIX.test(t0.textContent)) { t0.textContent = t0.textContent.replace(Q_PREFIX, ''); stripped = true; }
      // a question that is only math (no Arabic left): Q stays on the right, the math keeps its left-to-right order
      if (!AR.test(paraText(pr.p)) && arAll) {
        ar = true;
        const ts = desc(pr.p, 'a', 't').filter(x => !inMath(x));
        if (ts.length && !/^\u202A/.test(ts[0].textContent)) { ts[0].textContent = '\u202A' + ts[0].textContent; ts[ts.length - 1].textContent += '\u202C'; }
      }
    } else if (pr.role === 'answer' || pr.role === 'choice' || pr.role === 'qcont') { marL = 182880; }
    else if (pr.bullet && (pr.role === 'body')) {
      const auto = desc(kid(pr.p, 'pPr', 'a'), 'a', 'buAutoNum')[0];
      bullet = auto ? { auto: auto.getAttribute('type'), start: auto.getAttribute('startAt') } : '§';
      marL = 182880; indent = -182880;
    }
    setPPr(pr.p, { algn: (pr.role === 'pill' ? 'ctr' : ar ? 'r' : 'l'), rtl: ar, marL, indent, bullet });
    const keepCol = ['body', 'answer', 'question', 'label', 'choice', 'qcont'].includes(pr.role);
    for (const r of desc(pr.p, 'a', 'r')) { let rPr = kid(r, 'rPr', 'a'); if (!rPr) { rPr = mk(r.ownerDocument, 'a', 'rPr'); rPr.setAttribute('lang', ar ? 'ar-KW' : 'en-US'); r.insertBefore(rPr, r.firstChild); } styleRPr(rPr, st, pr.role, keepCol ? (rPr.querySelector && kid(rPr, 'solidFill', 'a') ? colorOf(kid(rPr, 'solidFill', 'a'), ctx) : null) : null, false); }
    for (const r of desc(pr.p, 'a', 'fld')) { let rPr = kid(r, 'rPr', 'a'); if (rPr) styleRPr(rPr, st, pr.role, null, false); }
    for (const rPr of desc(pr.p, 'a', 'rPr').filter(x => inMath(x))) styleRPr(rPr, st, pr.role, keepCol ? colorOf(kid(rPr, 'solidFill', 'a'), ctx) : null, true);
    const e = kid(pr.p, 'endParaRPr', 'a'); if (e) styleRPr(e, st, pr.role, null, false);
    if (pr.role === 'qhead' && st !== STY.qheadBlack) labelOnly(pr.p);
  }
  return { roles: roles.map(r => r.role), stripped };
}

// "تحقق من فهمك 2: أوجد …": only the label up to ':' is red and bold, the instruction after it is black
function labelOnly(p) {
  const runs = desc(p, 'a', 'r');
  const full = runs.map(r => (kid(r, 't', 'a') || { textContent: '' }).textContent).join('');
  const ci = full.search(/[:：]/);
  if (ci <= 0 || ci > 40 || full.length - ci < 12) return;
  const cut = ci + 1;
  const plain = r => { const pr = kid(r, 'rPr', 'a'); if (!pr) return; pr.setAttribute('b', '0'); removeKids(pr, FILLS); placeChild(pr, solid(pr.ownerDocument, '000000'), RPR_ORDER); };
  let acc = 0;
  for (const r of runs) {
    const t = kid(r, 't', 'a'); if (!t) continue;
    const len = t.textContent.length;
    if (acc >= cut) plain(r);
    else if (acc + len > cut) {
      const c = r.cloneNode(true), ct = kid(c, 't', 'a');
      ct.textContent = t.textContent.slice(cut - acc); ct.setAttribute('xml:space', 'preserve');
      t.textContent = t.textContent.slice(0, cut - acc);
      r.parentNode.insertBefore(c, r.nextSibling); plain(c);
    }
    acc += len;
  }
}
// ---------- tables ----------
// a table row's height from its lines (SG 4.4 p.73): 0.71 / 1.20 / 1.65 cm for 1 / 2 / 3 lines
function tableRowH(tr, colW) {
  let lines = 1;
  kids(tr, 'tc', 'a').forEach((tc, ci) => {
    const span = +(tc.getAttribute('gridSpan') || 1);
    const w = colW.slice(ci, ci + span).reduce((a, b) => a + b, 0) || colW[ci] || 0;
    let n = 0;
    for (const p of desc(tc, 'a', 'p')) {
      // an equation is taller than a line (Zaher 2026-12-23: rows of equations set lower than their content): a matrix
      // by its rows, a fraction, a sum or a limit by two lines
      const t = paraText(p), sz = (runSz(p) || 1100) / 100;
      let tall = 1;
      for (const m of desc(p, 'm', 'm')) tall = Math.max(tall, desc(m, 'm', 'mr').length);
      if (['f', 'nary', 'limLow', 'limUpp'].some(k => desc(p, 'm', k).length)) tall = Math.max(tall, 2);
      n += (w ? Math.max(1, Math.ceil(t.length * sz * 0.5 * PT / Math.max(PT * 20, w - 2 * 91440))) : 1) + (tall - 1);
    }
    lines = Math.max(lines, n);
  });
  const H = SG.table.rowH;
  return Math.round(lines <= 3 ? H[lines - 1] : H[2] + (lines - 3) * (H[2] - H[1]));
}
// SG 4.4 p.73: the row heights of a table (0.71 / 1.20 / 1.65 cm for 1 / 2 / 3 lines), the rows of two lines or more
// taking the difference to the nearest gridline so the table ends on one
function tableRowsH(rows, colW) {
  const hs = rows.map(tr => tableRowH(tr, colW));
  if (SG.table.snapToGrid) {
    const one = SG.table.rowH[0], multi = hs.map((h, k) => h > one ? k : -1).filter(k => k >= 0);
    if (multi.length) {
      const tot = hs.reduce((a, b) => a + b, 0);
      let d = Math.round(tot / G) * G - tot;
      for (let j = multi.length - 1; j >= 0 && d; j--) { const k = multi[j], nh = Math.max(one + 1, hs[k] + d); d -= nh - hs[k]; hs[k] = nh; }
    }
  }
  return hs;
}
function tableSizes(pkg) { return tableFit(pkg, { width: 'auto', rows: 'auto' }); }
function rowHeights(pkg, k, cells) { const r = tableFit(pkg, { rows: k, cells }); return Object.assign(r, { count: r.rows }); }
function tableWidth(pkg, mode, cells, o) { return tableFit(pkg, Object.assign({ width: mode, cells }, o || {})); }
// The sizes of the guide on tables (SG 4.4 p.73–76; Zaher 2026-12-21: two buttons, «ارتفاع الصف» and «عرض الجدول», on
// a cell (its row; for the width its table) or on whole tables):
//   width: 'auto' (by what is beside it), 'full' 16.51 cm, 'qr' 14.75 cm away from the QR, 'pic' up to the picture or
//   grouped shape beside it; null keeps the width
//   rows: 'auto' by their lines, 0 / 1 / 2 = 0.71 / 1.20 / 1.65 cm (the rows of the cells, else every row); null keeps them
// Pictures or grouped shapes lying in a cell (their centre inside the table, «الصورة داخل الجدول») keep a row at least
// their height and a row of the guide, and are centred in their cell again. What is under a table keeps its distance.
function tableFit(pkg, o) {
  const doc = parseXml(pkg.files.slide), W = pkg.slideW;
  const items = topItems(doc).map(el => { const c = core(el), n = cnvOf(c); return { el, c, n, name: n ? n.getAttribute('name') || '' : '', g: geomOf(el, pkg), tbl: desc(el, 'a', 'tbl')[0] || null }; }).filter(t => t.n && t.g);
  // the footer: by name or by its place BEFORE anything moves (a table pushed down near the bottom is not a footer)
  // what is parked off the page is not beside anything: a figure left of the page made the table run over the margin (unit 6 p.38, 2026-12-25)
  const fixed0 = new Map(items.map(t => [t, /^UULA (Footer|Watermark)|^CustomPageNumber_/.test(t.name) || t.g.y >= pkg.slideH - SG.grid.footer || !t.tbl && (t.g.x + t.g.w <= 0 || t.g.x >= W)]));
  const fixed = t => fixed0.get(t);
  const sel = items.filter(t => / #ursel$/.test(t.name));
  const idOf = t => t.n.getAttribute('id');
  // a table with equations is in mc:AlternateContent (its Fallback copy without them): every copy moves and resizes
  const offsOf = b => allCores(b.el).map(c => kid(xfrmOf(c), 'off', 'a')).filter(Boolean);
  const cellRows = {};   // table id → the rows of its selected cells
  if (o.cells && o.cells.length) for (const c of o.cells) (cellRows[String(c.frame)] = cellRows[String(c.frame)] || new Set()).add(c.r);
  let tbls = items.filter(t => t.tbl && t.c.localName === 'graphicFrame' && (cellRows[idOf(t)] || sel.includes(t)));
  if (!tbls.length && !sel.length && o.width === 'auto' && o.rows === 'auto') tbls = items.filter(t => t.tbl && t.c.localName === 'graphicFrame');
  // ↔ (Zaher 2026-12-22): every table with a picture, a grouped shape or a QR beside it (and nothing else beside it)
  // takes the guide's width for that place — up to the picture with the gap of p.74, or 14.75 cm away from the QR
  if (o.besidePics) {
    const nextTo = (x, t) => x !== t && !fixed(x) && x.g.w > 0 && x.g.h > 0 && x.c.localName !== 'cxnSp'
      && Math.min(x.g.y + x.g.h, t.g.y + t.g.h) - Math.max(x.g.y, t.g.y) > Math.min(x.g.h, t.g.h) * 0.3
      && (x.g.x + x.g.w <= t.g.x + 2 * PT || x.g.x >= t.g.x + t.g.w - 2 * PT);
    tbls = items.filter(t => t.tbl && t.c.localName === 'graphicFrame' && (!o.only || o.only.includes(idOf(t))) && !fixed(t)).filter(t => {
      const b = items.filter(x => nextTo(x, t));
      return b.length && b.every(x => picLike(x.el, x.c) && !x.tbl);
    });
    if (!tbls.length) return { xml: pkg.files.slide, count: 0, rows: 0, changed: 0 };
  }
  if (!tbls.length) throw new Error('notable');
  const isPic = x => picLike(x.el, x.c);
  const isQR = x => isPic(x) && (/QR/i.test(x.name) || (x.g.w < 2 * CM && Math.abs(x.g.w / x.g.h - 0.86) < 0.2));
  let count = 0, rowsN = 0, changed = 0, grownN = 0;
  const besideOf = t => items.filter(x => x !== t && !fixed(x) && x.g.w > 0 && x.g.h > 0 && x.c.localName !== 'cxnSp'
    && Math.min(x.g.y + x.g.h, t.g.y + t.g.h) - Math.max(x.g.y, t.g.y) > Math.min(x.g.h, t.g.h) * 0.3
    && (x.g.x + x.g.w <= t.g.x + 2 * PT || x.g.x >= t.g.x + t.g.w - 2 * PT));
  // ↔: tables with the same edges, each beside a figure of its own (the choice questions of one page), keep one width: the room
  // of the widest figure. Each had gone up to its own figure, and their edges came out uneven (unit 6 p.18, 31, 38, 2026-12-25)
  const common = new Map(), prac = new Set();
  if (o.besidePics) {
    // «تدرب وتفوق» never moves by ↔ (Zaher 2026-12-13): a table that got taller above it pushed it down (unit 6 p.31, 2026-12-25)
    const within = (b, p) => { const cx = b.g.x + b.g.w / 2, cy = b.g.y + b.g.h / 2; return cx >= p.g.x && cx <= p.g.x + p.g.w && cy >= p.g.y && cy <= p.g.y + p.g.h; };
    for (const p of items) {
      if (p.tbl || p.g.w < 0.85 * W || p.g.h >= 160 * PT) continue;
      const on = items.filter(b => b !== p && within(b, p));
      if (/Practice/i.test(p.name) || on.some(b => /تـ*د+ـ*ر+ـ*ب/.test(textOf(b.c)))) { prac.add(p); on.forEach(b => prac.add(b)); }
    }
    // (the tool's own question tables only: the sign tables of a function study have arrows drawn over their cells)
    const rooms = tbls.filter(t => /^UULA (Choice|True)/i.test(t.name)).map(t => { const b = besideOf(t); return b.length && b.every(isPic) && !b.every(isQR) ? { t, r: besideRoom(t.g, b, W) } : null; }).filter(q => q && q.r);
    for (const q of rooms) {
      const same = rooms.filter(z => Math.abs(z.t.g.x - q.t.g.x) <= 2 * PT && Math.abs(z.t.g.x + z.t.g.w - q.t.g.x - q.t.g.w) <= 2 * PT);
      const x = Math.max(...same.map(z => z.r.x)), w = Math.min(...same.map(z => z.r.x + z.r.w)) - x;
      if (same.length > 1 && w > 0.4 * W) common.set(q.t, { x, w });
    }
  }
  for (const t of tbls.sort((a, b) => a.g.y - b.g.y)) {
    const beside = besideOf(t);
    let x = t.g.x, w = t.g.w;
    const qrs = beside.filter(isQR), pics = beside.filter(b => isPic(b) && !isQR(b));
    const besideQR = () => { const qL = qrs.length ? qrs.every(q => q.g.x + q.g.w / 2 < W / 2) : !o.ltr; w = SG.table.widthBesideQR; x = qL ? W - M - w : M; };
    if (o.width === 'auto') {
      if (!beside.length) { x = M; w = W - 2 * M; }
      else if (beside.every(isQR)) besideQR();
      else if (beside.every(isPic)) { const r = common.get(t) || besideRoom(t.g, beside, W); if (r) { x = r.x; w = r.w; } }
    } else if (o.width === 'full') { x = M; w = W - 2 * M; }
    else if (o.width === 'qr') besideQR();
    else if (o.width === 'pic') {
      // a table and a picture (or a grouped shape) ready on the slide (Zaher 2026-12-21: «العملية تنسيق»): the picture
      // keeps its size and its side and goes to that side's margin, its top on the table's top (p.80: the content
      // beside a table starts with it); the table takes the rest with the gap of p.74 (127089) between them
      const chosen = sel.filter(b => b !== t && isPic(b) && !b.tbl);
      const ps = chosen.length ? chosen : pics.length ? pics : beside.filter(isPic);
      if (!ps.length) throw new Error('nopic');
      const cx = t.g.x + t.g.w / 2, L0 = ps.filter(b => b.g.x + b.g.w / 2 < cx), R0 = ps.filter(b => b.g.x + b.g.w / 2 >= cx);
      const top0 = Math.min(...ps.map(b => b.g.y));
      const moveBy = (b, ddx, ddy) => { const offs = offsOf(b); if (!offs.length) return; b.g.x += ddx; b.g.y += ddy; offs.forEach(off => { off.setAttribute('x', String(Math.round(b.g.x))); off.setAttribute('y', String(Math.round(b.g.y))); }); b.moved = true; };
      if (L0.length) { const d0 = M - Math.min(...L0.map(b => b.g.x)); L0.forEach(b => moveBy(b, d0, t.g.y - top0)); }
      if (R0.length) { const d0 = W - M - Math.max(...R0.map(b => b.g.x + b.g.w)); R0.forEach(b => moveBy(b, d0, t.g.y - top0)); }
      const r = besideRoom(t.g, ps, W); if (!r) throw new Error('noroom');
      x = r.x; w = r.w;
    }
    const tbl = t.tbl, grid = kids(kid(tbl, 'tblGrid', 'a'), 'gridCol', 'a');
    const tot = grid.reduce((a, c) => a + (+c.getAttribute('w') || 0), 0) || 1;
    const rows = kids(tbl, 'tr', 'a');
    const rtlT = (kid(tbl, 'tblPr', 'a') || { getAttribute: () => '' }).getAttribute('rtl') === '1';
    const cellOf = (cw, rh, x0, y0, W0, px, py) => {
      let c = -1, r = -1, a = 0;
      for (let k = 0; k < cw.length; k++) { const l = rtlT ? x0 + W0 - a - cw[k] : x0 + a; if (px >= l && px <= l + cw[k]) c = k; a += cw[k]; }
      a = y0; for (let k = 0; k < rh.length; k++) { if (py >= a && py <= a + rh[k]) r = k; a += rh[k]; }
      return { r, c };
    };
    const oldCw = grid.map(c => (+c.getAttribute('w') || 0) * t.g.w / tot), oldRh0 = rows.map(tr => +tr.getAttribute('h') || 0);
    const oldSum = oldRh0.reduce((a, b) => a + b, 0) || 1, oldRh = oldRh0.map(h => h * t.g.h / oldSum);
    const inside = items.filter(b => b !== t && !b.tbl && !fixed(b) && isPic(b) && !b.moved
      && b.g.x + b.g.w / 2 > t.g.x && b.g.x + b.g.w / 2 < t.g.x + t.g.w && b.g.y + b.g.h / 2 > t.g.y && b.g.y + b.g.h / 2 < t.g.y + t.g.h)
      .map(b => Object.assign(b, { cell: cellOf(oldCw, oldRh, t.g.x, t.g.y, t.g.w, b.g.x + b.g.w / 2, b.g.y + b.g.h / 2) })).filter(b => b.cell.r >= 0 && b.cell.c >= 0);
    if (o.width) {
      let acc = 0;
      grid.forEach((c, k) => { const v = k === grid.length - 1 ? Math.round(w) - acc : Math.round((+c.getAttribute('w') || 0) * w / tot); acc += v; c.setAttribute('w', String(v)); });
    }
    // the rows: their heights, the cells' top and bottom margins 0 and single spacing (p.75, p.78: else PowerPoint
    // refuses 0.71 cm and the text is not in the middle)
    const which = o.rows == null ? new Set() : cellRows[idOf(t)] && (typeof o.rows === 'number' || o.cells) ? cellRows[idOf(t)] : new Set(rows.map((r, k) => k));
    for (const k of which) for (const tc of kids(rows[k], 'tc', 'a')) {
      let pr = kid(tc, 'tcPr', 'a'); if (!pr) { pr = mk(doc, 'a', 'tcPr'); tc.appendChild(pr); }
      pr.setAttribute('marT', '0'); pr.setAttribute('marB', '0');
      for (const pp of desc(tc, 'a', 'p')) {
        let pPr = kid(pp, 'pPr', 'a'); if (!pPr) { pPr = mk(doc, 'a', 'pPr'); pp.insertBefore(pPr, pp.firstChild); }
        removeKids(pPr, ['lnSpc', 'spcBef', 'spcAft']);
        const first = pPr.firstChild;   // lnSpc, spcBef, spcAft come first in a:pPr
        for (const xx of ['<a:lnSpc><a:spcPct val="' + SG.table.lnSpc + '"/></a:lnSpc>', '<a:spcBef><a:spcPts val="0"/></a:spcBef>', '<a:spcAft><a:spcPts val="0"/></a:spcAft>']) pPr.insertBefore(frag(doc, xx), first);
      }
    }
    rowsN += which.size;
    // «تلقائي» (Zaher 2026-12-21 22:32): each row of the chosen ones by its own lines (p.73); the others keep theirs
    const autoH = o.rows === 'auto' ? tableRowsH(rows, grid.map(c => +c.getAttribute('w') || 0)) : null;
    const hs = oldRh0.map((h, k) => autoH && which.has(k) ? autoH[k] : h);
    // a chosen height lower than the row's content (Zaher 2026-12-23, «حلك مناسب ومنطقي»): that row takes the next
    // height of the guide (0.71 → 1.20 → 1.65), above 1.65 its content's height; the other rows keep the chosen one.
    // No text or equation shrinks
    let grown = 0;
    if (typeof o.rows === 'number') {
      const need0 = tableRowsH(rows, grid.map(c => +c.getAttribute('w') || 0)), RH = SG.table.rowH;
      for (const k of which) {
        const want = Math.round(RH[o.rows]), nd = need0[k] || 0;
        hs[k] = nd <= want + 1 ? want : Math.round(RH.find((h, i) => i > o.rows && h + 1 >= nd) || nd);
        if (hs[k] > want) grown++;
      }
    }
    for (const b of inside) { const need = Math.ceil((b.g.h + G) / G) * G; if (hs[b.cell.r] < need) hs[b.cell.r] = need; }
    rows.forEach((tr, k) => tr.setAttribute('h', String(hs[k])));
    const newCw = grid.map(c => +c.getAttribute('w') || 0);
    for (const b of inside) {
      let a = 0; for (let k = 0; k < b.cell.c; k++) a += newCw[k];
      const cl = rtlT ? x + w - a - newCw[b.cell.c] : x + a;
      let yy = t.g.y; for (let k = 0; k < b.cell.r; k++) yy += hs[k];
      const offs = offsOf(b);
      if (offs.length) { b.g.x = Math.round(cl + (newCw[b.cell.c] - b.g.w) / 2); b.g.y = Math.round(yy + (hs[b.cell.r] - b.g.h) / 2); offs.forEach(off => { off.setAttribute('x', String(b.g.x)); off.setAttribute('y', String(b.g.y)); }); }
      b.moved = true;
    }
    // what is under the table follows its real bottom: PowerPoint grows a row whose text does not fit, so a row set
    // lower than its text is still as tall as the text (Design test 2026-12-22: 0.71 on a 5-line cell pulled the text
    // under it up, over the table)
    const need = tableRowsH(rows, newCw), Hreal = hs.reduce((a, h, k) => a + Math.max(h, need[k] || 0), 0);
    // and when a row is lower than its text the measure is only an estimate: then nothing under the table goes up
    const grows = hs.some((h, k) => (need[k] || 0) > h);
    const H = hs.reduce((a, b) => a + b, 0), bottom0 = t.g.y + t.g.h, d0 = Math.round(t.g.y + Hreal - bottom0), d = grows ? Math.max(0, d0) : d0;
    if (Math.abs(x - t.g.x) > 0.1 * PT || Math.abs(w - t.g.w) > 0.1 * PT || Math.abs(H - t.g.h) > 0.1 * PT) changed++;
    setGeom(t.el, { x, w, h: H });
    // the Fallback copy of a table with equations: the same column widths, row heights and cell margins
    for (const t2 of desc(t.el, 'a', 'tbl')) if (t2 !== tbl) {
      kids(kid(t2, 'tblGrid', 'a'), 'gridCol', 'a').forEach((c, k) => { if (grid[k]) c.setAttribute('w', grid[k].getAttribute('w')); });
      kids(t2, 'tr', 'a').forEach((tr, k) => { if (rows[k]) tr.setAttribute('h', rows[k].getAttribute('h'));
        if (which.has(k)) for (const tc of kids(tr, 'tc', 'a')) { let pr = kid(tc, 'tcPr', 'a'); if (!pr) { pr = mk(doc, 'a', 'tcPr'); tc.appendChild(pr); } pr.setAttribute('marT', '0'); pr.setAttribute('marB', '0'); } });
    }
    if (d) for (const b of items) {
      if (b === t || b.moved || fixed(b) || prac.has(b) || b.g.y < bottom0 - 2 * PT) continue;
      const offs = offsOf(b); if (offs.length) { b.g.y += d; offs.forEach(off => off.setAttribute('y', String(Math.round(b.g.y)))); }
    }
    t.g = Object.assign({}, t.g, { x, w, h: H }); count++; grownN += grown;
  }
  return { xml: serialize(doc), count, rows: rowsN, changed, grown: grownN, all: !sel.length && !(o.cells && o.cells.length) };
}
function tableCellBlue(tc, ctx) {
  const fills = desc(tc, 'a', 'rPr').map(r => colorOf(kid(r, 'solidFill', 'a'), ctx)).filter(Boolean);
  return fills.length > 0 && fills.every(h => isBlue(rgb(h)));
}
function styleTable(it, ctx, W) {
  const doc = it.c.ownerDocument;
  const tbl = desc(it.c, 'a', 'tbl')[0]; if (!tbl) return;
  const tblPr = kid(tbl, 'tblPr', 'a');
  if (tblPr) { removeKids(tblPr, ['tableStyleId', ...FILLS, 'effectLst']); ['bandRow', 'bandCol', 'lastRow', 'lastCol'].forEach(a => tblPr.removeAttribute(a)); }
  const rows = kids(tbl, 'tr', 'a');
  const grid = kids(kid(tbl, 'tblGrid', 'a'), 'gridCol', 'a');
  const cellText = tc => textOf(tc).trim();
  // the answer table at the end of the objective exercises: a cell reading exactly "الحل"
  const sol = rows.some(r => kids(r, 'tc', 'a').some(tc => /^(الحل|الإجابة|الاجابة)$/.test(cellText(tc)))) && !/شرط الحل/.test(textOf(tbl));
  // chosen by hand (Format → Tables): with a main column (labels column DAE0E9) / without a header row
  const opt = it.tableOpt || {};
  const firstColHead = !!opt.mainCol && !sol;
  const nCol = grid.length;
  // SG 4.4 p.72: the top header is one merged row above the main row (A5AFBF bold). It is the first row when that row is
  // a single cell across the table with text and more rows follow; «رأس علوي» adds one when the table has none
  const spanAll = tr => { const c = kids(tr, 'tc', 'a'); return c.length && +(c[0].getAttribute('gridSpan') || 1) >= nCol; };
  let topRow = !sol && rows.length > 2 && spanAll(rows[0]) && !!cellText(kids(rows[0], 'tc', 'a')[0]);
  if (opt.top && !sol && !topRow && nCol > 0) {
    const tr = frag(doc, '<a:tr h="' + SG.table.rowH[0] + '"><a:tc gridSpan="' + nCol + '"><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ar-SA" sz="1100" b="1"/><a:t>الرأس العلوي</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>'
      + Array.from({ length: nCol - 1 }, () => '<a:tc hMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ar-SA" sz="1100"/></a:p></a:txBody><a:tcPr/></a:tc>').join('') + '</a:tr>');
    tbl.insertBefore(tr, rows[0]); rows.unshift(tr); topRow = true;
  }
  const h0 = topRow ? 1 : 0;                 // the main row's index
  // a header row has short labels; a table of statements (true / false, sentences) has none
  const headRow = opt.head === false ? false : opt.head === true ? rows.length > h0 + 1
    : rows.length > h0 + 1 && kids(rows[h0], 'tc', 'a').every(tc => cellText(tc).length <= 25 && !/[.؟?]\s*$/.test(cellText(tc)));
  // SG 4.4 p.72–73: the main column is the one the table is read from: the right one in Arabic (the last cell of a
  // left-to-right table, the first of an rtl="1" one), the left one in English
  const tblRtl = !!tblPr && tblPr.getAttribute('rtl') === '1';
  const mainIdx = AR.test(textOf(tbl)) !== tblRtl ? nCol - 1 : 0;
  // SG 4.4 p.73: a row is 0.71 cm for one line, 1.20 for two, 1.65 for three (more: 0.45 cm a line)
  const colW = grid.map(g => +g.getAttribute('w') || 0);
  const hs = tableRowsH(rows, colW);   // p.73, ending on a gridline
  rows.forEach((tr, ri) => {
    tr.setAttribute('h', String(hs[ri]));
    kids(tr, 'tc', 'a').forEach((tc, ci) => {
      const txt = cellText(tc);
      const top = topRow && ri === 0;
      const head = !top && headRow && ri === h0;
      // SG 4.4 p.78: without a main row the first row is light gray, then white and gray in turn
      let fill = top ? SG.table.topHeader.color : head ? C.head : ((ri - h0) % 2 ? 'FFFFFF' : C.alt), bold = top || head;
      // SG 4.4 p.80: an answer in a table is blue and never bold (a blue cell before restyling is an answer)
      if (!head && txt && tableCellBlue(tc, ctx)) tc.setAttribute('data-ur-sol', '1');
      if (sol) {
        const ansRow = ri > 0;
        const solCol = kids(tr, 'tc', 'a').findIndex(x => /^(الحل|الإجابة|الاجابة|السؤال)$/.test(cellText(x)));
        // as the booklets (2026-12): the numbers row F1F1F1 (not bold), the labels column DAE0E9 bold, the answers plain blue letters
        fill = ri === 0 ? C.alt : 'FFFFFF'; bold = false;
        if (ci === solCol || /^(الحل|الإجابة|الاجابة|السؤال)$/.test(txt)) { fill = C.mainCol; bold = true; }
        else if (ansRow && txt) {
          const t = desc(tc, 'a', 't')[0];
          const cp = txt.codePointAt(0);
          if (t && [...txt].length === 1 && ((cp >= 0x24D0 && cp <= 0x24E9) || (cp >= 0x1F150 && cp <= 0x1F169))) {
            for (const x of desc(tc, 'a', 't')) x.textContent = '';
            t.textContent = String.fromCharCode(97 + (cp >= 0x1F150 ? cp - 0x1F150 : cp - 0x24D0));
          }
          tc.setAttribute('data-ur-sol', '1');
        }
      } else if (firstColHead && ci === mainIdx && ri > h0 && !top) { fill = C.mainCol; bold = true; }
      let tcPr = kid(tc, 'tcPr', 'a');
      // SG 4.4 p.75: top and bottom margins 0, «يُترك الهامشان الأيمن والأيسر دون تعديل»
      const keepLR = tcPr ? ['marL', 'marR'].filter(a => tcPr.hasAttribute(a)).map(a => ' ' + a + '="' + tcPr.getAttribute(a) + '"').join('') : '';
      // an unused cell (p.77) keeps its pattern
      const patt = tcPr && kid(tcPr, 'pattFill', 'a');
      if (tcPr) tc.removeChild(tcPr);
      const line = n => '<a:' + n + ' w="6350"><a:solidFill><a:srgbClr val="' + (top && n === 'lnB' ? SG.table.topHeader.line : C.grid) + '"/></a:solidFill></a:' + n + '>';
      tcPr = frag(doc, '<a:tcPr' + keepLR + ' marT="0" marB="0" anchor="ctr">' + ['lnL', 'lnR', 'lnT', 'lnB'].map(line).join('')
        + (patt && !txt ? '<a:pattFill prst="' + SG.unusedCell.prst + '"><a:fgClr><a:srgbClr val="' + SG.unusedCell.fg + '"/></a:fgClr><a:bgClr><a:srgbClr val="' + SG.unusedCell.bg + '"/></a:bgClr></a:pattFill>' : '<a:solidFill><a:srgbClr val="' + fill + '"/></a:solidFill>') + '</a:tcPr>');
      // the cell above the top header's line draws it too (PowerPoint shows the lower cell's top line)
      if (topRow && ri === 1) { const t = kid(tcPr, 'lnT', 'a'); if (t) t.parentNode.replaceChild(frag(doc, '<a:lnT w="6350"><a:solidFill><a:srgbClr val="' + SG.table.topHeader.line + '"/></a:solidFill></a:lnT>'), t); }
      // before a cell's extLst, if PowerPoint saved one (schema order: txBody, tcPr, extLst)
      { const ex = kid(tc, 'extLst', 'a'); if (ex) tc.insertBefore(tcPr, ex); else tc.appendChild(tcPr); }
      const solCell = tc.getAttribute('data-ur-sol') === '1';
      for (const p of desc(tc, 'a', 'p')) {
        const ar = AR.test(paraText(p)) || (!paraText(p).trim() && mainIdx === nCol - 1);
        // SG 4.4 p.78: centred, «باستثناء النصوص التي تحتوي على نقاط Bullets، إذ يجب محاذاتها دائمًا إلى اليمين»
        const pPr0 = kid(p, 'pPr', 'a');
        const bu = pPr0 ? [...pPr0.children].filter(x => ['buClr', 'buSzPct', 'buFont', 'buFontTx', 'buChar', 'buAutoNum'].includes(x.localName)) : [];
        const bullet = bu.some(x => x.localName === 'buChar' || x.localName === 'buAutoNum');
        const mar = bullet ? { marL: +(pPr0.getAttribute('marL') || 171450), indent: +(pPr0.getAttribute('indent') || -171450) } : {};
        const pPr = setPPr(p, Object.assign({ algn: bullet ? (ar ? 'r' : 'l') : 'ctr', rtl: ar }, mar));
        if (bullet) { const bn = kid(pPr, 'buNone', 'a'); if (bn) pPr.removeChild(bn); const tabs = kid(pPr, 'tabLst', 'a'); bu.forEach(x => pPr.insertBefore(x, tabs || null)); }
        const st = { sz: 1100, b: bold ? 1 : 0, c: solCell ? C.answer : '000000' };
        for (const r of desc(p, 'a', 'r')) { let rPr = kid(r, 'rPr', 'a'); if (!rPr) { rPr = mk(doc, 'a', 'rPr'); r.insertBefore(rPr, r.firstChild); } styleRPr(rPr, st, 'cell', null, false); if (solCell) rPr.removeAttribute('b'); }
        for (const rPr of desc(p, 'a', 'rPr').filter(inMath)) styleRPr(rPr, st, 'cell', null, true);
        const e = kid(p, 'endParaRPr', 'a'); if (e) styleRPr(e, st, 'cell', null, false);
      }
    });
  });
  it.tableRows = rows.length; it.sol = sol; it.tableH = hs.reduce((a, b) => a + b, 0);
  if (!it.fullW && !it.tableW) return;       // something sits beside the table: keep its size
  // width = content width (16.51 cm, p.73), or 14.75 cm beside a QR (p.74), keeping the column ratios
  const CW = it.tableW || W - 2 * M;
  const tot = grid.reduce((s, g) => s + (+g.getAttribute('w') || 0), 0) || 1;
  let acc = 0;
  grid.forEach((g, k) => { const w = k === grid.length - 1 ? CW - acc : Math.round((+g.getAttribute('w') || 0) * CW / tot); acc += w; g.setAttribute('w', String(w)); });
  it.tableRows = rows.length; it.sol = sol;
}

// container icons: their own proportions (the pictures are cropped to the drawing), about 14×16pt as in the skill
// the box icons as SG 4.4 draws them (Zaher's legend file, 2026-12-21), in pt
const ICON_WH = {"star": [13.5, 13.3], "bulb": [11.1, 15.4], "book": [14.1, 15.9], "target": [15.8, 19.8], "palette": [13.52, 12.12], "einstein": [14.6, 14.5], "alien": [12.8, 14.5]};
const iconW = k => (ICON_WH[k] || [14.1, 15.9])[0] * PT, iconH = k => (ICON_WH[k] || [14.1, 15.9])[1] * PT;
// SG 4.4 p.57–59: a frame's icon on the right margin (the book 33340 EMU past it), and the green line in the book's middle
const iconL = (k, W) => W - M + ((SG.box.icon.over || {})[k] || 0) - iconW(k);
const headGap = k => (SG.box.icon.headGap || {})[k] || 2 * PT;
// ---------- pictures ----------
function stylePic(it, inBox) {
  const doc = it.c.ownerDocument;
  for (const c of allCores(it.el)) {
    const spPr = kid(c, 'spPr', 'p'); if (!spPr) continue;
    removeKids(spPr, ['ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d']);
    if (!inBox && it.kind === 'pic') placeChild(spPr, frag(doc, '<a:ln w="6350"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln>'), SPPR_ORDER);
    const st = kid(c, 'style', 'p'); if (st) c.removeChild(st);
    const bf = kid(c, 'blipFill', 'p'), blip = bf && kid(bf, 'blip', 'a');
    if (blip) removeKids(blip, ['alphaModFix', 'duotone', 'grayscl', 'lum', 'biLevel', 'clrChange', 'tint']);
  }
}
// fonts inside groups / small labels: UULA Sans, sizes kept
function fontOnly(root) {
  for (const rPr of [...desc(root, 'a', 'rPr'), ...desc(root, 'a', 'endParaRPr'), ...desc(root, 'a', 'defRPr')]) {
    if (inMath(rPr)) continue;
    const doc = rPr.ownerDocument;
    removeKids(rPr, ['latin', 'ea', 'cs']);
    for (const t of ['latin', 'cs']) { const e = mk(doc, 'a', t); e.setAttribute('typeface', 'UULA Sans'); placeChild(rPr, e, RPR_ORDER); }
  }
}

// ---------- XML builders (also used by the templates) ----------
let NEXT = 1000;
const nid = () => String(NEXT++);
const rPrX = (o) => '<a:rPr lang="' + (o.ar === false ? 'en-US' : 'ar-KW') + '" sz="' + (o.sz || 1100) + '"' + (o.b ? ' b="1"' : ' b="0"') + ' dirty="0"><a:solidFill><a:srgbClr val="' + (o.c || '000000') + '"/></a:solidFill><a:latin typeface="' + (o.font || 'UULA Sans') + '"/><a:cs typeface="' + (o.font || 'UULA Sans') + '"/></a:rPr>';
function pX(text, o) {
  o = o || {};
  const ar = o.ar !== false;
  let ppr = '<a:pPr marL="' + (o.marL || 0) + '" indent="' + (o.indent || 0) + '" algn="' + (o.algn || (ar ? 'r' : 'l')) + '" rtl="' + (ar ? 1 : 0) + '"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft>';
  if (o.q) ppr += '<a:buClr><a:srgbClr val="FF0000"/></a:buClr><a:buSzPct val="100000"/><a:buFont typeface="UULA Sans Black" panose="00000300000000000000" pitchFamily="2" charset="-78"/><a:buChar char="Q"/>';
  else if (o.dot) ppr += '<a:buFont typeface="Wingdings" pitchFamily="2" charset="2"/><a:buChar char="§"/>';
  else ppr += '<a:buNone/>';
  ppr += '</a:pPr>';
  const runs = (Array.isArray(text) ? text : [[text, {}]]).map(([t, ro]) => '<a:r>' + rPrX(Object.assign({}, o, ro)) + '<a:t>' + esc(t) + '</a:t></a:r>').join('');
  return '<a:p>' + ppr + runs + '<a:endParaRPr lang="ar-KW" sz="' + (o.sz || 1100) + '" dirty="0"><a:solidFill><a:srgbClr val="' + (o.c || '000000') + '"/></a:solidFill><a:latin typeface="UULA Sans"/><a:cs typeface="UULA Sans"/></a:endParaRPr></a:p>';
}
function txX(name, x, y, w, h, paras, o) {
  o = o || {};
  const ins = o.ins || [0, 0, 0, 0];
  return '<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="' + esc(name) + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(x) + '" y="' + Math.round(y) + '"/><a:ext cx="' + Math.round(w) + '" cy="' + Math.round(h) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>'
    + '<p:txBody><a:bodyPr wrap="' + (o.wrap || 'square') + '" lIns="' + ins[0] + '" tIns="' + ins[1] + '" rIns="' + ins[2] + '" bIns="' + ins[3] + '" rtlCol="0" anchor="' + (o.anchor || 't') + '">' + (o.noFit ? '<a:noAutofit/>' : '<a:spAutoFit/>') + '</a:bodyPr><a:lstStyle/>' + paras + '</p:txBody></p:sp>';
}
function boxX(name, y, h, fill, W) {
  return '<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="UULA ' + esc(name) + ' Container"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="' + Math.round(y) + '"/><a:ext cx="' + W + '" cy="' + Math.round(h) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="' + fill + '"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="ar-KW" dirty="0"/></a:p></p:txBody></p:sp>';
}
// «تدرب وتفوق»'s box (SG 4.4 p.56, p.148): the round gradient from the page colour (bg1 95%) to EBE6FE
function gradBoxX(name, y, h, W) {
  return '<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="UULA ' + esc(name) + ' Container"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="' + Math.round(y) + '"/><a:ext cx="' + W + '" cy="' + Math.round(h) + '"/></a:xfrm>'
    + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:gradFill><a:gsLst><a:gs pos="100000"><a:srgbClr val="EBE6FE"/></a:gs><a:gs pos="0"><a:schemeClr val="bg1"><a:lumMod val="95000"/></a:schemeClr></a:gs></a:gsLst>'
    + '<a:path path="circle"><a:fillToRect t="100000" r="100000"/></a:path></a:gradFill><a:ln w="9525"><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="ar-KW" dirty="0"/></a:p></p:txBody></p:sp>';
}
// the striped line under «تدرب وتفوق» at the top of a page (SG 4.4 p.56)
function practiceSepX(y, W) {
  return '<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="UULA Practice Separator"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="' + Math.round(y) + '"/><a:ext cx="' + W + '" cy="' + SG.practice.sep.h + '"/></a:xfrm>'
    + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:pattFill prst="' + SG.practice.sep.patt + '"><a:fgClr><a:schemeClr val="bg1"/></a:fgClr><a:bgClr><a:schemeClr val="bg1"><a:lumMod val="75000"/></a:schemeClr></a:bgClr></a:pattFill><a:ln><a:noFill/></a:ln></p:spPr>'
    + '<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="ar-KW" dirty="0"/></a:p></p:txBody></p:sp>';
}
function picX(name, rId, x, y, w, h, o) {
  o = o || {};
  return '<p:pic><p:nvPicPr><p:cNvPr id="' + nid() + '" name="' + esc(name) + '"' + (o.descr ? ' descr="' + esc(o.descr) + '"' : '') + '>' + (o.link ? '<a:hlinkClick r:id="' + o.link + '"/>' : '') + '</p:cNvPr><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill' + (o.crop ? ' rotWithShape="1"' : '') + '><a:blip r:embed="' + rId + '"/>' + (o.crop ? '<a:srcRect l="' + (o.crop.l || 0) + '" r="' + (o.crop.r || 0) + '"/><a:stretch/>' : '<a:stretch><a:fillRect/></a:stretch>') + '</p:blipFill><p:spPr><a:xfrm><a:off x="' + Math.round(x) + '" y="' + Math.round(y) + '"/><a:ext cx="' + Math.round(w) + '" cy="' + Math.round(h) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' + (o.border ? '<a:ln w="6350"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln>' : '') + '</p:spPr></p:pic>';
}
function pillX(term, x, y, w) {
  return '<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="UULA Definition Pill"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(x) + '" y="' + Math.round(y) + '"/><a:ext cx="' + Math.round(w) + '" cy="' + SG.pill.h + '"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 50000"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="' + SG.pill.color + '"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="' + SG.pill.color + '"/></a:solidFill></a:ln></p:spPr><p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/>'
    + pX(term, { algn: 'ctr', b: 1, c: 'FFFFFF' }) + '</p:txBody></p:sp>';
}
// p.32: 959944 for a short term, else as wide as the term; a Latin term (English) puts the box on the left
const pillW = term => Math.max(SG.pill.w, (term.length * 6 + 24) * PT);
const pillLtr = term => /[A-Za-z]/.test(term) && !/[\u0600-\u06FF]/.test(term);
// «بصيغة أخرى» (SG 4.4 p.42): one rounded box holding the text, as wide as its text, its right edge at `right`;
// the star inside it on the right. The heading «ممكن أن يأتي السؤال بصيغة أخرى:» is regular, the other wording
// after it bold only when it is two words or less. Returns { box, star, w, h, lines }.
const OF_HEAD = /^\s*ممكن\s+أن\s+يأتي\s+السؤال\s+(?:ب|في\s+)?صي?غ(?:ة|ـة)?\s*أخرى\s*[:：]?\s*/;
function otherFormParts(text) {
  const O = SG.otherForm;
  const t = String(text || '').replace(/\s+/g, ' ').trim();
  const m = OF_HEAD.exec(t);
  const rest = m ? t.slice(m[0].length).trim() : t;
  const head = m && /صيغ\s*أخرى|بصيغ\s/.test(m[0]) && !/صيغة/.test(m[0]) ? O.many : O.one;
  return { head, rest, bold: rest && rest.split(/\s+/).length <= O.boldMaxWords };
}
// «المحتوى المعلّق» (SG 4.4 p.141–143): white 15% see-through, FFC000 1.5pt, «مــــعـــلـــق» in its middle with the
// warning icon on its right. Returns { box, icon: { x, y, w, h } } for a box at (x, y) of size w × h.
function cancelledX(x, y, w, h) {
  const K = SG.cancelled;
  const box = '<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="UULA Cancelled Container"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(x) + '" y="' + Math.round(y) + '"/><a:ext cx="' + Math.round(w) + '" cy="' + Math.round(h) + '"/></a:xfrm>'
    + '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ' + K.adj + '"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="' + K.fill + '"><a:alpha val="' + K.alpha + '"/></a:srgbClr></a:solidFill>'
    + '<a:ln w="' + K.lineW + '"><a:solidFill><a:srgbClr val="' + K.line + '"/></a:solidFill></a:ln></p:spPr>'
    + '<p:txBody><a:bodyPr wrap="square" tIns="0" bIns="0" rtlCol="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/>' + pX(K.text, { algn: 'ctr', sz: K.sz, b: 1, c: K.textColor }) + '</p:txBody></p:sp>';
  return { box, icon: cancelledIcon(x, y, w, h) };
}
// the icon's place: on the right of the word, in the middle of the box (measured on p.141)
function cancelledIcon(x, y, w, h) {
  const I = SG.cancelled.icon;
  return { x: x + w / 2 + I.dx, y: y + h / 2 + I.dy, w: I.w, h: I.h };
}
// the right edge of an «other form» box under a text: where a Q question's text starts, else the right margin
function otherFormRight(above, W) {
  const p = desc(above.c, 'a', 'p')[0], pPr = p && kid(p, 'pPr', 'a');
  const q = pPr && desc(pPr, 'a', 'buChar').some(b => b.getAttribute('char') === 'Q');
  if (!q) return W - M;
  const marL = Math.max(0, +(pPr.getAttribute('marL') || 0));
  return Math.min(W - M, above.g.x + above.g.w - marL);
}
function otherFormX(text, right, y, maxW) {
  const O = SG.otherForm, p = otherFormParts(text);
  const sz = O.sz / 100;
  const natural = (p.head.length + 1 + p.rest.length) * sz * 0.5 * PT + O.padL + O.padR;   // the pane measures the real width
  const lines = natural > maxW ? 2 : 1;
  const w = Math.round(Math.min(maxW, natural)), h = lines === 1 ? O.h1 : O.h2;
  const runs = [[p.head + ' ', {}]]; if (p.rest) runs.push([p.rest, { b: p.bold ? 1 : 0 }]);
  const para = pX(runs, { sz: O.sz, c: O.color });
  const box = '<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="UULA Other Form"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(right - w) + '" y="' + Math.round(y) + '"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm>'
    + '<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="' + O.fill + '"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>'
    + '<p:txBody><a:bodyPr wrap="square" lIns="' + Math.round(O.padL) + '" tIns="0" rIns="' + Math.round(O.padR) + '" bIns="0" rtlCol="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/>' + para + '</p:txBody></p:sp>';
  return { box, w, h, lines, starX: right - O.star.inset - O.star.w, starY: y + (h - O.star.h) / 2 };
}
function lineX(x, y, h, color) {
  return '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="' + nid() + '" name="UULA Container Line"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(x) + '" y="' + Math.round(y) + '"/><a:ext cx="0" cy="' + Math.round(h) + '"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="' + color + '"/></a:solidFill><a:round/></a:ln></p:spPr></p:cxnSp>';
}
// SG 4.4 p.73, p.76: the room a table has beside pictures: from the margin (or the picture on that side) to the picture,
// one gap (p.74) away; null when less than SG.table.minBeside of the content width is left
function besideRoom(g, pics, W) {
  const gap = SG.table.gapBeside, cx = g.x + g.w / 2;
  const left = pics.filter(o => o.g.x + o.g.w / 2 < cx), right = pics.filter(o => o.g.x + o.g.w / 2 >= cx);
  const x0 = left.length ? Math.max(...left.map(o => o.g.x + o.g.w)) + gap : M;
  const x1 = right.length ? Math.min(...right.map(o => o.g.x)) - gap : W - M;
  return x1 - x0 >= SG.table.minBeside * (W - 2 * M) ? { x: Math.round(x0), w: Math.round(x1 - x0) } : null;
}
// the selection is only pictures or grouped / drawn shapes (no text, no table): the room beside them for a table
// (Zaher 2026-12-21: «تجميع أشكال هندسية… يتم التعامل مع الشكل المجمع كأنه صورة»); null when the selection is
// something else, { none: true } when no room is left
const picLike = (el, c) => !desc(el, 'a', 'tbl').length && (c.localName === 'pic' || el.localName === 'grpSp' || c.localName === 'cxnSp' || (c.localName === 'sp' && !textOf(c).trim()));
// one selected text box (named « #ursel»), taken out of the slide: its text (a line per paragraph) and its place.
// A button that rebuilds a text into its own layout (the definition pill: «term: definition») uses it.
function takeText(pkg) {
  const doc = parseXml(pkg.files.slide);
  const sel = topItems(doc).filter(el => / #ursel$/.test((cnvOf(core(el)) || { getAttribute: () => '' }).getAttribute('name') || ''));
  if (sel.length !== 1 || core(sel[0]).localName !== 'sp' || !kid(core(sel[0]), 'txBody', 'p')) return null;
  const el = sel[0], g = geomOf(el, pkg);
  const text = desc(core(el), 'a', 'p').map(p => desc(p, 'a', 't').map(t => t.textContent).join('')).join('\n').trim();
  el.parentNode.removeChild(el);
  return { xml: serialize(doc), text, g };
}
function picRoom(pkg) {
  const doc = parseXml(pkg.files.slide), W = pkg.slideW;
  const sel = topItems(doc).map(el => ({ el, c: core(el), n: cnvOf(core(el)), g: geomOf(el, pkg) })).filter(t => t.n && t.g && / #ursel$/.test(t.n.getAttribute('name') || ''));
  if (!sel.length || !sel.every(t => picLike(t.el, t.c))) return null;
  const pl = Math.min(...sel.map(o => o.g.x)), pr = Math.max(...sel.map(o => o.g.x + o.g.w));
  const g = (W - pr) >= pl ? { x: W - M - 2, w: 1 } : { x: M + 1, w: 1 };
  const room = besideRoom(g, sel, W);
  return room ? Object.assign(room, { top: Math.round(Math.min(...sel.map(o => o.g.y))) }) : { none: true };
}
function tableX(rows, W, o) {
  o = o || {};
  const CW = W - 2 * M, n = rows[0].length;
  const ws = o.widths ? o.widths.map(f => Math.round(f * CW)) : Array.from({ length: n }, () => Math.floor(CW / n));
  ws[n - 1] = CW - ws.slice(0, n - 1).reduce((a, b) => a + b, 0);
  const cell = (t, fill, b, c) => '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>' + pX(t, { algn: 'ctr', b, c: c || '000000', ar: AR.test(t) || !t }) + '</a:txBody><a:tcPr ' + 'marT="0" marB="0" anchor="ctr">'
    + ['lnL', 'lnR', 'lnT', 'lnB'].map(k => '<a:' + k + ' w="6350"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:' + k + '>').join('')
    + '<a:solidFill><a:srgbClr val="' + fill + '"/></a:solidFill></a:tcPr></a:tc>';
  // SG 4.4 p.72: a top header: one merged row above the main row, A5AFBF bold, its bottom line BFBFBF
  const TH = SG.table.topHeader, lnTH = k => '<a:' + k + ' w="6350"><a:solidFill><a:srgbClr val="' + (k === 'lnB' ? TH.line : 'D9D9D9') + '"/></a:solidFill></a:' + k + '>';
  const top = o.top ? '<a:tr h="255600"><a:tc gridSpan="' + n + '"><a:txBody><a:bodyPr/><a:lstStyle/>' + pX(o.top, { algn: 'ctr', b: 1, c: '000000', ar: AR.test(o.top) }) + '</a:txBody><a:tcPr marT="0" marB="0" anchor="ctr">'
    + ['lnL', 'lnR', 'lnT', 'lnB'].map(lnTH).join('') + '<a:solidFill><a:srgbClr val="' + TH.color + '"/></a:solidFill></a:tcPr></a:tc>'
    + Array.from({ length: n - 1 }, () => '<a:tc hMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ar-SA" sz="1100"/></a:p></a:txBody><a:tcPr/></a:tc>').join('') + '</a:tr>' : '';
  const trs = top + rows.map((r, ri) => '<a:tr h="255600">' + r.map((t, ci) => {
    if (o.sol) return ci === n - 1 ? cell(t, C.mainCol, 1) : cell(t, ri === 0 ? C.alt : 'FFFFFF', 0, ri === 0 ? '000000' : C.answer);
    // no header row (SG 4.4 p.72–80): the first row F1F1F1, then alternating
    if (o.plain) return cell(t, ri % 2 ? 'FFFFFF' : C.alt, 0);
    if (ri === 0) return cell(t, C.head, 1);
    if (o.mainCol && ci === n - 1) return cell(t, C.mainCol, 1);
    return cell(t, ri % 2 ? 'FFFFFF' : C.alt, 0);
  }).join('') + '</a:tr>').join('');
  return '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="' + nid() + '" name="' + (o.name || 'UULA Table') + '"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="' + M + '" y="' + Math.round(o.y || 0) + '"/><a:ext cx="' + CW + '" cy="' + (rows.length + (o.top ? 1 : 0)) * 255600 + '"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid>'
    + ws.map(w => '<a:gridCol w="' + w + '"/>').join('') + '</a:tblGrid>' + trs + '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
}
// the footer (only when the slide's master is not a UULA master)
function yearText(now) {
  const d = now || new Date();
  const Y = d.getMonth() >= 7 ? d.getFullYear() : d.getFullYear() - 1;
  return (Y + 1) + ' — ' + Y;
}
function footerX(W, H, rels, opt) {
  const fy = H - 499863, gray = 'A6A6A6';
  let x = '';
  if (opt.watermark) {
    // two-part UULA watermark as in the reference layout (light gray)
    x += picX('UULA Watermark Logo', rels.image('wm1'), 1110043 + 807934, 2690083, 3012000, 2635000);
    x += picX('UULA Watermark Text', rels.image('wm2'), 1110043, 2690083 + 3485000, 4637914, 840000);
  }
  x += picX('UULA Footer Logo', rels.image('logo'), 416175, fy, 358657, 358657);
  x += txX('UULA Footer Site', 883108, fy + 50820, 1100000, 230832, '<a:p><a:pPr algn="l" rtl="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="900" b="0"><a:solidFill><a:srgbClr val="' + gray + '"/></a:solidFill><a:latin typeface="Nasalization Rg"/><a:cs typeface="UULA Sans"/></a:rPr><a:t>U U L A . C O M</a:t></a:r></a:p>', { wrap: 'none', anchor: 'ctr', noFit: true });
  x += txX('UULA Footer Rights', 885489, fy + 196471, 900000, 169277, '<a:p><a:pPr algn="l" rtl="0"><a:buNone/></a:pPr><a:r><a:rPr lang="ar-KW" sz="500" b="1"><a:solidFill><a:srgbClr val="' + gray + '"/></a:solidFill><a:latin typeface="Avenir Next Arabic"/><a:cs typeface="Avenir Next Arabic"/></a:rPr><a:t>© جـــــمـــيـــع الـــحـــقـــوق مـــحـفـــوظـــة</a:t></a:r></a:p>', { wrap: 'none', anchor: 'ctr', noFit: true });
  x += txX('UULA Footer Year', W - 460381 - 900000, fy + 94811, 900000, 261610, '<a:p><a:pPr algn="r" rtl="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="1100"><a:solidFill><a:srgbClr val="' + gray + '"/></a:solidFill><a:latin typeface="UULA Sans Medium"/><a:cs typeface="UULA Sans Medium"/></a:rPr><a:t>' + yearText(opt.now) + '</a:t></a:r></a:p>', { wrap: 'none', anchor: 'ctr', noFit: true });
  return x;
}
function pageNumX(W, H, n) {
  return txX('CustomPageNumber_' + n, Math.round(W / 2 - 25 * PT), H - Math.round(34.5 * PT), 50 * PT, Math.round(20.6 * PT),
    '<a:p><a:pPr algn="ctr" rtl="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="1100" dirty="0"><a:solidFill><a:srgbClr val="A6A6A6"/></a:solidFill><a:latin typeface="UULA Sans"/><a:cs typeface="UULA Sans"/></a:rPr><a:t>' + n + '</a:t></a:r></a:p>', { anchor: 'ctr', noFit: true });
}

// ---------- text height estimate (refined later with the real heights) ----------
function estimateText(c, widthEmu) {
  const tb = kid(c, 'txBody', 'p'); if (!tb) return ROW;
  const bp = kid(tb, 'bodyPr', 'a');
  const ins = bp ? (+(bp.getAttribute('tIns') || 45720) + +(bp.getAttribute('bIns') || 45720)) : 0;
  let h = 0;
  for (const p of kids(tb, 'p', 'a')) {
    const sz = (runSz(p) || 1100) / 100;
    const pPr = kid(p, 'pPr', 'a');
    const marL = pPr ? Math.max(0, +(pPr.getAttribute('marL') || 0)) : 0;
    const t = paraText(p);
    const mathCount = desc(p, 'm', 'oMath').length + desc(p, 'm', 'f').length * 2;
    const avail = Math.max(PT * 20, widthEmu - marL) / PT;
    const lines = Math.max(1, Math.ceil(t.length * sz * 0.5 / avail));
    h += lines * sz * 1.21 * PT + (mathCount ? Math.min(mathCount, 3) * 4 * PT : 0);
  }
  return Math.max(ROW, Math.round(h + ins));
}

// ---------- restyle ----------
// opts: { pageNum, watermark, now, newIds }
function restyle(pkg, opts) {
  opts = opts || {};
  const W = pkg.slideW, H = pkg.slideH, CW = W - 2 * M;
  const doc = parseXml(pkg.files.slide);
  const ctx = { scheme: readTheme(pkg.files) };
  const rels = makeRels(pkg);
  NEXT = maxId(doc) + 1;
  const report = { boxes: 0, tables: 0, qr: 0, links: [], linkFail: [], dropped: 0, questions: 0 };
  const items = analyze(doc, pkg, ctx);
  // the usual body size on this slide (topics are bigger than it)
  const szCount = {};
  for (const t of items) if (t.kind === 'text' && !t.drop) for (const p of desc(t.c, 'a', 'p')) { const z = runSz(p) || 1800; szCount[z] = (szCount[z] || 0) + paraText(p).length; }
  ctx.bodySz = +Object.entries(szCount).sort((a, b) => b[1] - a[1]).map(e => e[0])[0] || 1100;
  headerRoles(items, pkg);
  for (const t of items) if (t.pinText) t.role = t.pinText === 'bullets' ? 'body' : t.pinText;
  const spTree = spTreeOf(doc);

  // 1) replace an old QR with a new one parked outside the slide (+ its link box)
  const newQr = items.filter(t => t.drop === 'offpic');
  const linkBox = items.find(t => t.drop === 'link');
  if (newQr.length) {
    const nq = newQr[0];
    const old = items.filter(t => t.kind === 'qr').sort((a, b) => Math.abs(a.g.y - nq.g.y) - Math.abs(b.g.y - nq.g.y))[0];
    if (linkBox) {
      const url = linkBox.text.replace(/\s+/g, '');
      try {
        const id = rels.link(/^www\./i.test(url) ? 'https://' + url : url);
        const cnv = cnvOf(nq.c); for (const h of kids(cnv, 'hlinkClick', 'a')) cnv.removeChild(h);
        const h = frag(doc, '<a:hlinkClick r:id="' + id + '"/>'); cnv.insertBefore(h, cnv.firstChild);
        report.links.push(url);
      } catch (e) { report.linkFail.push(url); }
    }
    const ratio = nq.g.w ? nq.g.h / nq.g.w : 1;
    const w = old ? old.g.w : 513080;
    nq.g = { x: old ? old.g.x : M, y: old ? old.g.y : nq.g.y, w, h: Math.round(w * ratio) };
    const xf = xfrmOf(nq.c); if (xf) { xf.removeAttribute('rot'); xf.removeAttribute('flipH'); xf.removeAttribute('flipV'); }
    setGeom(nq.el, nq.g);
    nq.drop = null; nq.kind = 'qr'; nq.off = false; nq.box = old ? old.box : null;
    if (old) { spTree.insertBefore(nq.el, old.el); old.drop = 'replaced'; nq.i = old.i; }
    report.qr++;
  }

  // 2) remove decoration, old footers and page numbers (links outside the slide stay)
  for (const t of items) {
    if (!t.drop || t.drop === 'link' || t.drop === 'off' || t.drop === 'offpic' || t.drop === 'keepbg') continue;
    if (t.el.parentNode) t.el.parentNode.removeChild(t.el);
    if (t.drop === 'decor' || t.drop === 'replaced') report.dropped++;
  }
  const live = items.filter(t => !t.drop);

  // a table becomes full width only when nothing sits beside it
  for (const t of live.filter(x => x.kind === 'table')) {
    const g = t.g;
    t.fullW = !live.some(o => o !== t && !o.drop && o.kind !== 'card' && !o.boxText && o.box === t.box && o.kind !== 'line'
      && Math.min(o.g.y + o.g.h, g.y + g.h) - Math.max(o.g.y, g.y) > Math.min(o.g.h, g.h) * 0.3
      && (o.g.x + o.g.w <= g.x + 2 * PT || o.g.x >= g.x + g.w - 2 * PT));
  }
  // 3) style each item
  for (const t of live) {
    if (t.kind === 'text' || (t.kind === 'chip')) {
      if (t.kind === 'chip') { fontOnly(t.c); continue; }
      const forced = t.pinText || (t.pinBox ? 'body' : null) || (t.role === 'lesson' || t.role === 'chapter' ? t.role : null);
      const r = styleText(t, ctx, pkg, forced);
      t.roles = r.roles;
      if (forced) t.role = forced === 'bullets' ? 'body' : forced;
      if (!forced) {
        const rs = r.roles.filter((x, k) => t.paraTexts ? t.paraTexts[k] : true);
        const firstR = rs[0] || 'body';
        t.role = rs.every(x => x === firstR) ? firstR : (firstR === 'qhead' && rs.includes('question') ? 'qhead' : firstR);
      }
      report.questions += r.roles.filter(x => x === 'question').length;
      setBody(t.c, { ins: t.boxText ? [M, ROW, M, 2 * ROW] : null });
      plainShape(t.c, !!t.boxText);
    } else if (t.kind === 'table') { styleTable(t, ctx, W); report.tables++; }
    else if (t.kind === 'pic' || t.kind === 'qr' || t.kind === 'icon') stylePic(t, !!t.box || t.kind !== 'pic');
    else if (t.kind === 'group') { fontOnly(t.c); for (const p of desc(t.c, 'p', 'pic')) { const spPr = kid(p, 'spPr', 'p'); removeKids(spPr, ['effectLst']); } }
    else if (t.kind === 'shape' || t.kind === 'line') { const spPr = kid(t.c, 'spPr', 'p'); removeKids(spPr, ['effectLst', 'effectDag', 'scene3d', 'sp3d']); }
  }
  // old box icons (book / bulb …) inside cards are replaced by ours
  for (const t of live) if (t.box && (t.kind === 'icon' || (t.kind === 'line' && t.g.w < 3 * PT && t.g.x > W * 0.8))) { t.el.parentNode && t.el.parentNode.removeChild(t.el); t.drop = 'icon'; }
  blackCircles(spTree);

  // 4) definition pills: "تعريف: …" → pill + text
  const extra = [];
  for (const t of live.filter(x => !x.drop && x.kind === 'text' && x.role === 'body' && !x.boxText)) {
    const ps = kids(kid(t.c, 'txBody', 'p'), 'p', 'a').filter(p => paraText(p).trim());
    if (!ps.length) continue;
    const t0 = desc(ps[0], 'a', 't')[0]; if (!t0) continue;
    const m = paraText(ps[0]).match(PILL);
    if (!m || !t0.textContent.startsWith(m[0].slice(0, Math.min(m[0].length, t0.textContent.length))) || t0.textContent.length < m[0].trim().length) continue;
    const term = m[1].trim();
    t0.textContent = t0.textContent.slice(Math.min(t0.textContent.length, m[0].length)).replace(/^\s+/, '');
    t.pill = { term, w: pillW(term) };
  }
  // p.32: the short terms of a page share one width (the widest of them); a long term keeps its own
  { const shortP = live.filter(x => x.pill && x.pill.w <= (W - 2 * M) * SG.pill.longFrac);
    const pw = Math.max(0, ...shortP.map(x => x.pill.w)); shortP.forEach(x => { x.pill.w = pw; }); }

  // 5) containers (a free text starting with ملاحظة / نشاط / قال تعالى … gets its own container)
  for (const t of live.filter(x => !x.drop && x.kind === 'text' && !x.box && !x.boxText && !['lesson', 'chapter'].includes(x.role))) {
    const s0 = t.text.trim().slice(0, 50);
    let type = t.pinBox || null;
    if (type) { /* pinned by the user */ }
    else if (KW.activity.test(s0)) type = 'activity';
    else if (/^\s*(ملاحظة|ملاحظه|تنبيه|انتبه|تذكّر|تذكر|هام|مهم|Note|Important|Remember)/i.test(s0)) type = 'note';
    else if (/^\s*(إثراء|اثراء|تحدي|فكّر|سؤال ذكاء|أسئلة من المريخ)/.test(s0)) type = 'mars';
    else if (/^\s*(قال تعالى|قال رسول الله|قال الشاعر|﴿)/.test(s0)) type = 'quote';
    if (!type) continue;
    const el = frag(doc, boxX(BOX[type].name, t.g.y, t.g.h, BOX[type].fill, W));
    spTree.insertBefore(el, kid(spTree, 'grpSpPr', 'p').nextSibling);
    const v = { kind: 'card', virtual: true, el, c: el, g: { x: 0, y: t.g.y, w: W, h: t.g.h }, fill: BOX[type].fill, text: '', forced: type };
    t.box = v; live.push(v);
  }
  const cards = live.filter(t => !t.drop && (t.kind === 'card' || t.boxText));
  for (const k of cards) {
    const members = live.filter(t => t.box === k && !t.drop);
    k.type = k.forced || boxType(k, members);
    const B = BOX[k.type];
    report.boxes++;
    if (k.kind === 'card') {
      // the card itself becomes the container: full width, square corners, our fill, at the back
      const c = k.c;
      const spPr = kid(c, 'spPr', 'p');
      const geo = kid(spPr, 'prstGeom', 'a') || kid(spPr, 'custGeom', 'a');
      if (geo) spPr.removeChild(geo);
      placeChild(spPr, frag(doc, '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'), SPPR_ORDER);
      removeKids(spPr, [...FILLS, 'ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d']);
      if (k.type === 'practice') placeChild(spPr, frag(doc, '<a:gradFill flip="none" rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="F2F2F2"/></a:gs><a:gs pos="100000"><a:srgbClr val="EBE6FE"/></a:gs></a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path><a:tileRect/></a:gradFill>'), SPPR_ORDER);
      else placeChild(spPr, solid(doc, B.fill), SPPR_ORDER);
      placeChild(spPr, frag(doc, '<a:ln><a:noFill/></a:ln>'), SPPR_ORDER);
      const st = kid(c, 'style', 'p'); if (st) c.removeChild(st);
      const cnv = cnvOf(c); if (cnv) cnv.setAttribute('name', 'UULA ' + B.name + ' Container');
      spTree.insertBefore(k.el, kid(spTree, 'grpSpPr', 'p').nextSibling);
    } else {
      const spPr = kid(k.c, 'spPr', 'p');
      const geo = kid(spPr, 'prstGeom', 'a') || kid(spPr, 'custGeom', 'a');
      if (geo) spPr.removeChild(geo);
      placeChild(spPr, frag(doc, '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'), SPPR_ORDER);
      removeKids(spPr, [...FILLS, 'ln', 'effectLst']);
      placeChild(spPr, solid(doc, B.fill), SPPR_ORDER);
      placeChild(spPr, frag(doc, '<a:ln><a:noFill/></a:ln>'), SPPR_ORDER);
      spTree.insertBefore(k.el, kid(spTree, 'grpSpPr', 'p').nextSibling);
    }
    if (B.icon) {
      const ic = frag(doc, picX('UULA ' + B.name + ' Icon', rels.image(B.icon), 0, 0, iconW(B.icon), iconH(B.icon)));
      spTree.appendChild(ic);
      k.iconEl = ic;
      if (B.line) { const ln = frag(doc, lineX(0, 0, ROW, B.line)); spTree.appendChild(ln); k.lineEl = ln; }
    }
  }

  // 6) pills become shapes now (they need ids after the containers)
  for (const t of live.filter(x => x.pill)) {
    const el = frag(doc, pillX(t.pill.term, 0, 0, t.pill.w));
    t.el.parentNode.insertBefore(el, t.el.nextSibling);
    t.pill.el = el;
  }

  // 7) the background, watermark and footer come from the slide layout: left alone here
  const root = doc.documentElement;
  if (opts.pageNum != null) spTree.appendChild(frag(doc, pageNumX(W, H, opts.pageNum)));
  // animations point at shapes that may be gone
  for (const tm of kids(root, 'timing', 'p')) root.removeChild(tm);

  // 8) layout plan (text boxes count by the height of their text, not of an oversized box)
  for (const t of live) if (!t.drop && t.kind === 'text' && !t.boxText && !t.nogeom) t.g = Object.assign({}, t.g, { h: Math.min(t.g.h, estimateText(t.c, t.g.w)) });
  const plan = buildPlan(doc, live.filter(t => !t.drop), cards, pkg);
  applyLayout(doc, plan, layout(plan, null, pkg), pkg);
  markNames(doc);
  report.items = live.length;
  return { xml: serialize(doc), rels, plan, report, doc };
}

// ---------- layout ----------
// The plan lists blocks from top to bottom. A block is a container (with rows inside) or a row.
// A row holds items side by side; inside a row, items that overlap horizontally form a column stacked top-down.
function buildPlan(doc, live, cards, pkg) {
  const W = pkg.slideW, H = pkg.slideH, CW = W - 2 * M;
  const order = topItems(doc);
  const idxOf = el => order.indexOf(el);
  const flow = live.filter(t => !(t.kind === 'card' || t.boxText) && !t.box && !t.drop);
  const header = flow.filter(t => t.role === 'chapter' || t.role === 'lesson');
  const free = flow.filter(t => !header.includes(t));
  const units = [];
  for (const k of cards) {
    const members = live.filter(t => t.box === k && !t.drop);
    units.push({ box: k, y: k.g.y, members });
  }
  for (const t of free) units.push({ item: t, y: t.g.y });
  units.sort((a, b) => a.y - b.y);
  // rows: free items that overlap vertically (a container is always its own block)
  const blocks = [];
  let cur = null;
  const ov = (a, b) => Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
  for (const u of units) {
    if (u.box) { cur = null; blocks.push({ type: 'box', box: u.box, rows: makeRows(u.members, u.box) }); continue; }
    const g = u.item.g;
    if (cur && ov(cur.span, g) > Math.min(g.h, cur.span.h) * 0.3 && u.item.kind !== 'line') {
      cur.items.push(u.item);
      const y0 = Math.min(cur.span.y, g.y), y1 = Math.max(cur.span.y + cur.span.h, g.y + g.h); cur.span = { y: y0, h: y1 - y0 };
    } else if (u.item.kind === 'line' && cur && g.y < cur.span.y + cur.span.h) {
      cur.items.push(u.item);
    } else { cur = { type: 'row', items: [u.item], span: { y: g.y, h: g.h } }; blocks.push(cur); }
  }
  for (const b of blocks) if (b.type === 'row') b.cols = makeCols(b.items);
  // a question with one figure (graph / picture) and its texts / tables: the figure on the left,
  // the question and everything belonging to it stacked on the right — whatever the current positions are
  const isFig = t => (t.kind === 'pic' || t.kind === 'group') && t.g.w > CW * 0.25 && t.g.h > 60 * PT;
  const merged = [];
  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i];
    if (b.type === 'row') {
      const figs = b.items.filter(isFig), others = b.items.filter(t => !isFig(t));
      if (figs.length === 1 && others.length && others.every(t => t.kind === 'text' || t.kind === 'table') && others.some(t => t.role === 'question')) {
        const stack = [...others];
        while (i + 1 < blocks.length && blocks[i + 1].type === 'row' && blocks[i + 1].items.every(t => t.kind === 'table' || (t.kind === 'text' && ['answer', 'choice'].includes(t.role)))) { stack.push(...blocks[i + 1].items); i++; }
        // order: the question, short lines (the equation), tables, then longer texts
        const rank = t => t.role === 'question' ? 0 : t.kind === 'table' ? 2 : (kids(kid(t.c, 'txBody', 'p'), 'p', 'a').filter(p => paraText(p).trim()).length <= 1 ? 1 : 3);
        stack.sort((a, c) => rank(a) - rank(c) || a.g.y - c.g.y || (c.g.x + c.g.w) - (a.g.x + a.g.w));
        const qi = stack.findIndex(t => t.role === 'question'); if (qi > 0) stack.unshift(stack.splice(qi, 1)[0]);
        const fig = figs[0];
        const figW = Math.min(fig.g.w, Math.round(CW * 0.5));
        const colW = CW - figW - 18 * PT;
        // tables take the width of the right column
        for (const t of stack.filter(x => x.kind === 'table')) {
          const tbl = desc(t.c, 'a', 'tbl')[0]; if (!tbl) continue;
          const grid = kids(kid(tbl, 'tblGrid', 'a'), 'gridCol', 'a');
          const tot = grid.reduce((a, g) => a + (+g.getAttribute('w') || 0), 0) || 1;
          let acc = 0;
          grid.forEach((g, k) => { const w = k === grid.length - 1 ? colW - acc : Math.round((+g.getAttribute('w') || 0) * colW / tot); acc += w; g.setAttribute('w', String(w)); });
          t.g = Object.assign({}, t.g, { w: colW });
        }
        merged.push({ type: 'row', items: [fig, ...stack], cols: [[fig], stack], unit: { figW } });
        continue;
      }
    }
    merged.push(b);
  }
  blocks.length = 0; blocks.push(...merged);
  const mapItem = t => ({
    idx: idxOf(t.el), kind: t.kind, role: t.role || null, roles: t.roles || null,
    g0: t.g, text: t.text ? t.text.slice(0, 40) : '', est: 0, inBox: !!t.box, fullW: !!t.fullW,
    pill: t.pill ? { idx: idxOf(t.pill.el), w: t.pill.w } : null,
    paras: t.kind === 'text' ? kids(kid(t.c, 'txBody', 'p'), 'p', 'a').map(p => { const pPr = kid(p, 'pPr', 'a'); return [paraText(p).length, (runSz(p) || 1100) / 100, pPr ? Math.max(0, +(pPr.getAttribute('marL') || 0)) : 0, desc(p, 'm', 'oMath').length + desc(p, 'm', 'f').length * 2]; }) : null
  });
  const plan = {
    W, H, header: header.sort((a, b) => a.g.y - b.g.y).map(mapItem),
    blocks: blocks.map(b => b.type === 'box'
      ? { type: 'box', idx: idxOf(b.box.el), boxType: b.box.type, textBox: !!b.box.boxText, icon: b.box.iconEl ? idxOf(b.box.iconEl) : -1, iconW: b.box.iconEl ? ((geomOf(b.box.iconEl) || {}).w || 0) : 0, line: b.box.lineEl ? idxOf(b.box.lineEl) : -1,
        hasQr: b.rows.some(r => r.items.some(t => t.kind === 'qr')),
        rows: b.rows.map(r => ({ cols: makeCols(r.items).map(c => c.map(mapItem)) })) }
      : { type: 'row', cols: b.cols.map(c => c.map(mapItem)), unit: b.unit || null })
  };
  // estimated heights (for text) so the first layout is close
  const els = order;
  const each = f => { plan.header.forEach(f); plan.blocks.forEach(b => (b.type === 'box' ? b.rows : [b]).forEach(r => r.cols.forEach(c => c.forEach(f)))); };
  each(it => {
    const el = els[it.idx]; const c = el && core(el);
    it.est = it.kind === 'text' ? 0 : it.g0.h;
    it._c = c;
  });
  return plan;
}
function makeRows(items) {
  const rows = [];
  const s = [...items].sort((a, b) => a.g.y - b.g.y);
  let cur = null;
  for (const t of s) {
    const g = t.g;
    if (cur && Math.min(cur.y1, g.y + g.h) - Math.max(cur.y0, g.y) > Math.min(g.h, cur.y1 - cur.y0) * 0.3) { cur.items.push(t); cur.y0 = Math.min(cur.y0, g.y); cur.y1 = Math.max(cur.y1, g.y + g.h); }
    else { cur = { items: [t], y0: g.y, y1: g.y + g.h }; rows.push(cur); }
  }
  return rows;
}
function makeCols(items) {
  // columns: items overlapping horizontally (transitively); ordered right-to-left
  const cols = [];
  for (const t of [...items].sort((a, b) => a.g.y - b.g.y)) {
    const hit = cols.find(c => c.some(u => Math.min(u.g.x + u.g.w, t.g.x + t.g.w) - Math.max(u.g.x, t.g.x) > Math.min(u.g.w, t.g.w) * 0.25));
    if (hit) hit.push(t); else cols.push([t]);
  }
  return cols.sort((a, b) => Math.max(...b.map(t => t.g.x + t.g.w)) - Math.max(...a.map(t => t.g.x + t.g.w)));
}
// gap (in rows) before an item, from the roles
function gapBefore(prev, it) {
  if (!prev) return 1;
  const pr = prev.role, r = it.role;
  if ((r === 'answer' || r === 'choice') && (pr === 'question' || pr === 'answer' || pr === 'choice')) return 0;
  if (r === 'question' && (pr === 'answer' || pr === 'choice' || pr === 'question')) return 1;
  // the skill: 3 lines between unrelated parts — a new topic, or a question (group) after an explanation
  if (r === 'topic' && pr !== 'lesson' && pr !== 'chapter') return 3;
  if ((r === 'question' || r === 'qhead') && (pr === 'body' || pr === 'bullets' || pr === 'source')) return 3;
  return 1;
}
// heights: map idx -> real height (EMU) from PowerPoint; null = estimate
// returns positions for every idx + container rects + overflow info
function layout(plan, heights, pkg) {
  const a = layoutPass(plan, heights, 'rule');
  if (a.overflow < 0) return a;
  const b = layoutPass(plan, heights, 'tight');
  return b.bottom < a.bottom ? b : a;
}
// mode 'rule': the gaps of the design system (1 line, 3 lines, 0 between a question and its answer)
// mode 'tight': the original gaps rounded to the grid, never more than the rule (to save a page)
function layoutPass(plan, heights, mode) {
  const W = plan.W, H = plan.H, CW = W - 2 * M, LIMIT = H - FOOT;
  const pos = {};
  const hOf = (it, w) => (heights && heights[it.idx] != null) ? heights[it.idx] : it.kind === 'text' ? estParas(it.paras, w || CW) : it.g0.h;
  const ch = plan.header.find(i => i.role === 'chapter'), le = plan.header.find(i => i.role === 'lesson');
  let afterHeader = null;
  if (ch) { pos[ch.idx] = { x: M, y: Y0, w: CW }; afterHeader = Y0 + hOf(ch); }
  if (le) { const ly = ch ? Y0 + 3 * G : Y0; pos[le.idx] = { x: M, y: Math.round(ly), w: CW }; afterHeader = ly + hOf(le); }
  for (const h of plan.header) if (h !== ch && h !== le) { const yy = afterHeader || 22.6 * PT; pos[h.idx] = { x: M, y: Math.round(yy), w: CW }; afterHeader = yy + hOf(h); }
  const snap = d => Math.max(0, Math.round(d / ROW));
  const gapRows = (prev, it, origGap) => {
    const rule = gapBefore(prev, it);
    if (mode !== 'tight' || origGap == null) return rule;
    return Math.min(rule, snap(origGap));
  };
  const allOf = cols => cols.flat();
  const top0 = items => Math.min(...items.map(i => i.g0.y));
  const bot0 = items => Math.max(...items.map(i => i.g0.y + i.g0.h));
  const firstOf = items => [...items].sort((a, b) => a.g0.y - b.g0.y || (b.g0.x + b.g0.w) - (a.g0.x + a.g0.w))[0];
  const lastOf = items => [...items].sort((a, b) => (b.g0.y + b.g0.h) - (a.g0.y + a.g0.h))[0];
  const TEXTY = ['question', 'answer', 'body', 'topic', 'qhead', 'choice', 'source'];
  // place one row (columns side by side) with its top at `top` inside [x0, x1]; returns the bottom
  function placeRow(cols, top, x0, x1) {
    const items = allOf(cols);
    const rt = top0(items);
    const minX = Math.min(...items.map(i => i.g0.x)), maxX = Math.max(...items.map(i => i.g0.x + i.g0.w));
    const span = Math.max(1, maxX - minX);
    const k = Math.min(1, (x1 - x0) / span);
    const inside = minX >= x0 - 2 * PT && maxX <= x1 + 2 * PT;
    const single = items.length === 1 || cols.length === 1;
    let rb = top;
    const hasQr = items.some(i => i.kind === 'qr');
    const placed = [];
    for (const it of [...items].sort((a, b) => a.g0.y - b.g0.y)) {
      let x, w;
      const wide = (it.kind === 'table' && it.fullW) || (it.kind === 'text' && (it.g0.w > W * 0.45 || (single && TEXTY.includes(it.role))));
      if (wide && cols.length === 1) { x = x0; w = x1 - x0; }
      else if (inside) { x = Math.max(x0, it.g0.x); w = Math.min(it.g0.w, x1 - x); }
      else { w = Math.round(it.g0.w * k); x = Math.round(x1 - (maxX - it.g0.x - it.g0.w) * k - w); x = Math.max(x0, Math.min(x, x1 - w)); }
      if (it.kind === 'table' && it.fullW) { x = x0; w = x1 - x0; }
      if (it.kind === 'table' && !it.fullW) { w = it.g0.w; x = Math.max(x0, Math.min(inside ? it.g0.x : x, x1 - w)); }
      if (it.kind === 'qr') { x = x0; w = it.g0.w; }
      // edges on the page guides
      if (!wide && it.kind === 'text') { const l = snapX(x), r = snapX(x + w); if (r - l > 20 * PT) { x = l; w = r - l; } }
      else if (!wide && it.kind !== 'qr' && it.kind !== 'line') { const l = snapX(x); if (l + w <= x1 + 2 * PT) x = l; }
      let y = snapUp(top + (it.g0.y - rt));
      // keep clear of what was above it (and overlaps it horizontally): text may have grown
      for (const q of placed) {
        const above = q.it.g0.y + q.it.g0.h <= it.g0.y + 3 * PT;
        const hov = Math.min(q.it.g0.x + q.it.g0.w, it.g0.x + it.g0.w) - Math.max(q.it.g0.x, it.g0.x);
        if (!above || hov <= Math.min(q.it.g0.w, it.g0.w) * 0.1) continue;
        const og = it.g0.y - (q.it.g0.y + q.it.g0.h);
        const need = (q.it.role === 'question' && (it.role === 'answer' || it.role === 'choice')) ? 0 : Math.max(0, Math.min(og, ROW));
        y = Math.max(y, snapUp(q.bottom) + (need > 0 ? ROW : 0));
      }
      let bottomNow;
      if (it.pill) {
        // p.32: beside the box 100800 away (one line in the middle of its height, more on its top), or under it
        // when the term is longer than a third of the line; the box on the right (on the left for English)
        const P = SG.pill, pw = it.pill.w, long = pw > (x1 - x0) * P.longFrac, ltr = pillLtr(it.pill.term);
        pos[it.pill.idx] = { x: ltr ? x : x + w - pw, y: Math.round(y), w: pw, h: P.h };
        if (long) pos[it.idx] = { x, y: Math.round(y + P.h + P.underGap), w };
        else {
          const tw = Math.max(40 * PT, w - pw - P.gap), th = hOf(it, tw);
          pos[it.idx] = { x: ltr ? x + pw + P.gap : x, y: Math.round(th <= 1.3 * ROW ? y + (P.h - th) / 2 : y), w: tw };
        }
        bottomNow = y + Math.max(P.h, (long ? P.h + P.underGap : 0) + hOf(it, pos[it.idx].w));
      } else {
        const p = { x: Math.round(x), y: Math.round(y), w: Math.round(w) };
        if (['pic', 'group', 'qr', 'icon', 'object', 'chip', 'shape', 'ink'].includes(it.kind)) p.h = Math.round(it.g0.h * (w / (it.g0.w || w)));
        if (it.kind === 'line') { p.w = Math.round(it.g0.w * (inside ? 1 : k)); p.h = it.g0.h; }
        pos[it.idx] = p;
        bottomNow = y + (it.kind === 'text' ? hOf(it, p.w) : it.kind === 'table' ? hOf(it) : (p.h != null ? p.h : hOf(it)));
      }
      placed.push({ it, bottom: bottomNow, h: bottomNow - y });
      rb = Math.max(rb, bottomNow);
    }
    if (hasQr) shiftForQr(cols, pos, x1);
    // nothing may overlap now that did not overlap before: move the lower one down
    const R = q => { const p = pos[q.it.idx]; const pp = q.it.pill ? pos[q.it.pill.idx] : null;
      const x = pp ? Math.min(p.x, pp.x) : p.x, r = pp ? Math.max(p.x + p.w, pp.x + pp.w) : p.x + p.w;
      const y = pp ? Math.min(p.y, pp.y) : p.y; return { x, y, w: r - x, h: q.h }; };
    const hit = (a, b, tol) => a.x < b.x + b.w - tol && b.x < a.x + a.w - tol && a.y < b.y + b.h - tol && b.y < a.y + a.h - tol;
    for (let pass = 0; pass < 4; pass++) {
      let moved = false;
      for (let i = 1; i < placed.length; i++) for (let j = 0; j < i; j++) {
        const a = placed[j], b = placed[i];
        if (a.it.kind === 'line' || b.it.kind === 'line') continue;
        const na = R(a), nb = R(b);
        if (!hit(na, nb, PT) || hit(a.it.g0, b.it.g0, PT)) continue;
        const dy = snapUp(na.y + na.h) + ((a.it.role === 'question' && (b.it.role === 'answer' || b.it.role === 'choice')) ? 0 : ROW) - nb.y;
        if (dy <= 0) continue;
        pos[b.it.idx].y = Math.round(pos[b.it.idx].y + dy);
        if (b.it.pill) pos[b.it.pill.idx].y = Math.round(pos[b.it.pill.idx].y + dy);
        b.bottom += dy; moved = true;
      }
      if (!moved) break;
    }
    for (const q of placed) rb = Math.max(rb, q.bottom);
    return rb;
  }
  // figure on the left, the question and its parts stacked on the right
  function placeUnit(b, top) {
    const fig = b.cols[0][0], stack = b.cols[1];
    const figW = b.unit.figW, figH = Math.round(fig.g0.h * figW / (fig.g0.w || figW));
    pos[fig.idx] = { x: M, y: Math.round(top), w: figW, h: figH };
    const cx = snapX(M + figW + 18 * PT, 20), cw = W - M - cx;
    let sy = top, prev = null;
    for (const it of stack) {
      if (prev) sy = snapUp(sy) + (prev.role === 'question' && (it.role === 'answer' || it.role === 'choice') ? 0 : ROW);
      pos[it.idx] = { x: Math.round(cx), y: Math.round(sy), w: Math.round(cw) };
      sy += it.kind === 'text' ? hOf(it, cw) : hOf(it);
      prev = it;
    }
    return Math.max(top + figH, sy);
  }
  let y = afterHeader != null ? afterHeader : 0, first = true, prevItems = null, prevBox = false, bottom = afterHeader || 0;
  const rowsInfo = [];
  plan.blocks.forEach((b, bi) => {
    if (b.type === 'box') {
      const members = b.rows.flatMap(r => allOf(r.cols));
      let cTop;
      if (first) cTop = afterHeader != null ? snapUp(afterHeader) + ROW : 0;
      else cTop = snapUp(y) + ROW;
      let iy = cTop + (first && afterHeader == null ? 2 * ROW : ROW);
      const x1 = W - M - (b.icon >= 0 ? 15 * PT : 0);
      let prevR = null;
      for (const r of b.rows) {
        const its = allOf(r.cols);
        if (prevR) { const pi = allOf(prevR.cols); iy = snapUp(iy) + gapRows(lastOf(pi), firstOf(its), top0(its) - bot0(pi)) * ROW; }
        iy = placeRow(r.cols, iy, M, x1);
        prevR = r;
      }
      if (!b.rows.length) iy = cTop + ROW;
      const cBot = snapUp(iy) + (mode === 'tight' ? 1 : 2) * ROW;   // the skill: 1 line above the first item, 2 lines under the last (1 only to save a page)
      pos[b.idx] = { x: 0, y: Math.round(cTop), w: W, h: Math.round(cBot - cTop), box: true };
      if (b.icon >= 0) pos[b.icon] = { x: b.iconW ? W - M - b.iconW : W - 47 * PT, y: Math.round(cTop + ROW - 2 * PT), keep: true };   // SG 4.4 p.58–60: the icon's right edge on the margin
      if (b.line >= 0) {
        const lines = (iy - cTop - ROW) / ROW;
        pos[b.line] = lines > 2.2 ? { x: W - 40 * PT, y: Math.round(cTop + ROW + 17 * PT), w: 0, h: Math.round(Math.max(ROW, iy - (cTop + ROW + 17 * PT))) } : { hide: true };
      }
      rowsInfo.push({ bi, top: cTop, bottom: cBot, role: 'box' });
      y = cBot; first = false; prevItems = members; prevBox = true; bottom = Math.max(bottom, y);
      return;
    }
    const its = allOf(b.cols), f = firstOf(its);
    let top;
    if (first) top = afterHeader != null ? snapUp(afterHeader) + ROW : Y0;
    else if (prevBox) top = snapUp(y) + (f && ['topic', 'question', 'qhead'].includes(f.role) && mode !== 'tight' ? 3 : 1) * ROW;
    else top = snapUp(y) + gapRows(lastOf(prevItems), f, top0(its) - bot0(prevItems)) * ROW;
    const rb = b.unit ? placeUnit(b, top) : placeRow(b.cols, top, M, W - M);
    rowsInfo.push({ bi, top, bottom: rb, role: b.unit ? 'question' : f && f.role });
    y = rb; first = false; prevItems = its; prevBox = false; bottom = Math.max(bottom, y);
  });
  let overflow = -1;
  for (const r of rowsInfo) if (r.bottom > LIMIT + PT) { overflow = r.bi; break; }
  return { pos, bottom, overflow, rowsInfo, limit: LIMIT, mode };
}
// text height from paragraph info at a given width
function estParas(paras, w) {
  if (!paras || !paras.length) return ROW;
  let h = 0;
  for (const [n, sz, marL, math] of paras) {
    const avail = Math.max(20 * PT, w - marL) / PT;
    const lines = Math.max(1, Math.ceil(n * sz * 0.47 / avail));
    h += lines * sz * 1.21 * PT + Math.min(math, 3) * 3 * PT;
  }
  return Math.max(ROW, Math.round(h));
}
// a QR at x=36: the other items of the row start at 86.5pt
function shiftForQr(cols, pos, x1) {
  const flat = cols.flat();
  const q = flat.find(i => i.kind === 'qr'); if (!q) return;
  const qx = M, qy = pos[q.idx].y;
  pos[q.idx] = Object.assign(pos[q.idx], { x: qx, w: q.g0.w, h: q.g0.h });
  for (const it of flat) {
    if (it === q || it.kind !== 'text') continue;
    const p = pos[it.idx]; if (!p) continue;
    const vo = Math.min(p.y + (it.g0.h || ROW), pos[q.idx].y + q.g0.h) - Math.max(p.y, pos[q.idx].y);
    if (vo <= 0) continue;
    const minX = Math.round(86.5 * PT);
    if (p.x < minX) { const right = p.x + p.w; p.x = minX; p.w = Math.max(30 * PT, Math.min(right, x1) - minX); }
    if (it.pill) { const pp = pos[it.pill.idx]; if (pp && pp.x < minX) pp.x = minX; }
  }
  // the QR lines up with the top of the row
  const tops = flat.filter(i => i !== q && pos[i.idx]).map(i => pos[i.idx].y);
  if (tops.length) pos[q.idx].y = Math.min(qy, ...tops);
}
function applyLayout(doc, plan, lay) {
  const order = topItems(doc);
  for (const [idx, p] of Object.entries(lay.pos)) {
    const el = order[+idx]; if (!el) continue;
    if (p.hide) { setGeom(el, { h: 0 }); continue; }   // removed by the app (indexes must not shift here)
    const g = {};
    if (p.x != null) g.x = p.x; if (p.y != null) g.y = p.y;
    if (p.w != null && !p.keep) g.w = p.w;
    if (p.h != null && !p.keep) g.h = p.h;
    const c = core(el);
    if (c.localName === 'sp' && desc(c, 'a', 'spAutoFit').length && p.h == null) {
      // text: keep a sensible height so PowerPoint draws it before autofit runs
      g.h = Math.max(ROW, estimateText(c, g.w || ROW));
    }
    if (c.localName === 'graphicFrame') { const tbl = desc(c, 'a', 'tbl')[0]; if (tbl) g.h = kids(tbl, 'tr', 'a').length * 255600; g.w = g.w; }
    setGeom(el, g);
  }
}
// every top-level shape gets " #ur<n>" at the end of its name: the app finds shapes by it, then removes it
const MARK = / #ur\d+$/;
function markNames(doc) {
  topItems(doc).forEach((el, i) => {
    for (const c of allCores(el)) { const n = cnvOf(c); if (n) n.setAttribute('name', (n.getAttribute('name') || '').replace(MARK, '') + ' #ur' + i); }
  });
}
// ---------- one object at a time ----------
// the user picks what a selected object is; its name keeps the choice ("UULA:answer …") so a later
// full conversion respects it. Selected shapes carry " #ursel" at the end of their name.
function applyRole(pkg, role, opt) {
  const W = pkg.slideW, H = pkg.slideH, CW = W - 2 * M;
  const doc = parseXml(pkg.files.slide);
  const ctx = { scheme: readTheme(pkg.files), bodySz: 1100 };
  opt = opt || {};
  const rels = makeRels(pkg);
  NEXT = maxId(doc) + 1;
  const spTree = spTreeOf(doc);
  const items = topItems(doc).map((el, i) => {
    const c = core(el), n = cnvOf(c);
    return { i, el, c, name: n ? n.getAttribute('name') || '' : '', g: geomOf(el, pkg) || { x: 0, y: 0, w: 0, h: 0 }, kind: c.localName === 'pic' ? 'pic' : c.localName === 'graphicFrame' ? (desc(c, 'a', 'tbl').length ? 'table' : 'object') : c.localName === 'sp' && kid(c, 'txBody', 'p') ? 'text' : c.localName, text: textOf(c).trim() };
  });
  const sel = items.filter(t => / #ursel$/.test(t.name));
  if (!sel.length) throw new Error('nosel');
  const out = [];
  const rename = (t, r) => { for (const c of allCores(t.el)) { const n = cnvOf(c); if (n) n.setAttribute('name', 'UULA:' + r + ' ' + (n.getAttribute('name') || '').replace(/ #ursel$/, '').replace(PIN, '')); } };
  let shift = 0;
  for (const t of sel.sort((a, b) => a.g.y - b.g.y)) {
    t.g = Object.assign({}, t.g, { y: t.g.y + shift });
    if (t.kind === 'table') {
      // SG 4.4 p.73–76: full content width unless something sits beside it; beside a QR only, 14.75 cm from the right
      // margin («مع مراعاة عدم تداخله مع الرمز»); beside a text or a picture the table keeps its width
      const beside = items.filter(o => o !== t && o.kind !== 'line' && o.g.w > 0 && o.g.h > 0
        && Math.min(o.g.y + o.g.h, t.g.y + t.g.h) - Math.max(o.g.y, t.g.y) > Math.min(o.g.h, t.g.h) * 0.3
        && (o.g.x + o.g.w <= t.g.x + 2 * PT || o.g.x >= t.g.x + t.g.w - 2 * PT));
      const isQR = o => (o.kind === 'pic' || o.kind === 'grpSp') && (/QR/i.test(o.name) || (o.g.w < 2 * CM && Math.abs(o.g.w / o.g.h - 0.86) < 0.2 && o.g.x < M + CM));
      t.fullW = !beside.length;
      t.tableW = beside.length && beside.every(isQR) ? SG.table.widthBesideQR : 0;
      // beside pictures (p.73, p.76): the table fills the room from the margin up to them, one gap of p.74 away
      const bp = beside.filter(o => o.kind === 'pic' || o.kind === 'grpSp');
      if (!t.tableW && bp.length && bp.length === beside.length) {
        const fit = besideRoom(t.g, bp, W);
        if (fit) { t.tableW = fit.w; t.tableX = fit.x; }
      }
      t.tableOpt = role === 'tableMain' ? { head: true, mainCol: true } : role === 'tablePlain' ? { head: false } : role === 'table' ? { head: true } : role === 'tableTop' ? { head: true, top: true } : {};
      styleTable(t, ctx, W);
      if (t.fullW) setGeom(t.el, { x: M, w: W - 2 * M, h: t.tableH });
      else if (t.tableW) setGeom(t.el, { x: t.tableX != null ? t.tableX : W - M - t.tableW, w: t.tableW, h: t.tableH });
      else setGeom(t.el, { h: t.tableH });
      rename(t, 'table'); out.push({ idx: t.i, kind: 'table' }); continue;
    }
    if (/^table/.test(role)) continue;                                        // a table style chosen for something that is not a table
    if (role === 'given') { rename(t, role); continue; }                       // a mark only: never hidden as a solution, no styling, no moving
    if (role === 'correct') {
      // the correct choice: its text bold 2070DF (the skill), the box stays where it is
      for (const c of allCores(t.el)) for (const pr of [...desc(c, 'a', 'rPr'), ...desc(c, 'a', 'endParaRPr')]) {
        removeKids(pr, ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill']);
        placeChild(pr, solid(doc, C.answerOk), RPR_ORDER); pr.setAttribute('b', '1');
      }
      rename(t, role); continue;
    }
    if (t.kind === 'pic' || t.kind === 'grpSp') { stylePic(t, false); rename(t, role === 'answer' ? 'answer' : 'pic'); out.push({ idx: t.i, kind: 'pic' }); continue; }
    if (t.kind !== 'text') { rename(t, role); continue; }
    if (role === 'other') {
      // SG 4.4 p.42: under a question (Q) the box starts where the question's text starts; otherwise at the right margin
      const above = items.filter(o => !sel.includes(o) && o.kind === 'text' && o.text && o.g.y + o.g.h <= t.g.y + 2 * PT && o.g.y + o.g.h >= t.g.y - 3 * ROW)
        .sort((a, b) => (b.g.y + b.g.h) - (a.g.y + a.g.h))[0];
      const right = above ? otherFormRight(above, W) : W - M;
      const of = otherFormX(t.text, right, t.g.y, right - M);
      const box = frag(doc, of.box);
      t.el.parentNode.replaceChild(box, t.el); t.el = box; t.c = core(box);   // named «UULA Other Form»: a full restyle keeps it as it is
      const star = frag(doc, picX('UULA Other Form Icon', rels.image('star'), of.starX, of.starY, SG.otherForm.star.w, SG.otherForm.star.h));
      spTree.insertBefore(star, box.nextSibling);
      out.push({ idx: t.i, kind: 'text', role: 'other', iconEl: star, otherForm: { right, h: of.h } });
      continue;
    }
    const isBox = BOX_ROLES.includes(role);
    // multiple-choice options: right-to-left (ⓐ on the right) or left-to-right (ⓐ on the left, as in English).
    // «auto»: Arabic options, or an Arabic question above them → right-to-left; otherwise left-to-right
    if (role === 'choice') {
      let dir = opt.dir || 'auto';
      if (dir === 'auto') {
        if (AR.test(t.text || '')) dir = 'rtl';
        else {
          const above = items.filter(o => o !== t && o.kind === 'text' && o.g.y + o.g.h <= t.g.y + 2 * PT && (o.text || '').trim()).sort((a, b) => (b.g.y + b.g.h) - (a.g.y + a.g.h))[0];
          dir = above ? (AR.test(above.text) ? 'rtl' : 'ltr') : 'rtl';
        }
      }
      ctx.choiceDir = dir;
    }
    styleText(t, ctx, pkg, isBox ? 'body' : role);
    ctx.choiceDir = null;
    setBody(t.c, {});
    plainShape(t.c, false);
    rename(t, role);
    const rec = { idx: t.i, kind: 'text', role };
    if (role === 'chapter') setGeom(t.el, { x: M, y: 22.6 * PT, w: CW });
    else if (role === 'lesson') setGeom(t.el, { x: M, y: 42.7 * PT, w: CW });
    else if (isBox) {
      const B = BOX[role];
      const iconGap = B.icon ? 15 * PT : 0;
      // something beside the text (a graph …): the container covers only the text's side
      const beside = items.some(o => o !== t && o.g.w && !/^UULA (Footer|Watermark)|^CustomPageNumber_/.test(o.name)
        && Math.min(o.g.y + o.g.h, t.g.y + t.g.h) - Math.max(o.g.y, t.g.y) > 4 * PT && (o.g.x + o.g.w <= t.g.x + 2 * PT || o.g.x >= t.g.x + t.g.w - 2 * PT));
      const narrow = role === 'other' || beside;
      const tx = narrow ? t.g.x : M, tw = role === 'other' ? t.g.w - 24 * PT : narrow ? Math.min(t.g.w, W - M - iconGap - t.g.x) : CW - iconGap;
      const est = estimateText(t.c, tw);
      const top = role === 'other' ? t.g.y - 4 * PT : t.g.y - ROW;
      const boxH = role === 'other' ? est + 8 * PT : est + 3 * ROW;
      setGeom(t.el, { x: tx, y: t.g.y, w: tw, h: est });
      const bx = role === 'other' ? t.g.x - 6 * PT : beside ? t.g.x - 10 * PT : 0, bw = role === 'other' ? t.g.w : beside ? W - (t.g.x - 10 * PT) : W;
      const box = frag(doc, boxX(B.name, top, boxH, B.fill, W));
      setGeom(box, { x: bx, w: bw });
      spTree.insertBefore(box, t.el);
      rec.box = true; rec.boxType = role; rec.top = top; rec.x = tx; rec.w = tw; rec.boxX = bx; rec.boxW = bw;
      if (B.icon) {
        const bulb = B.icon === 'bulb';
        const ic = frag(doc, picX('UULA ' + B.name + ' Icon', rels.image(B.icon), role === 'other' ? bx + bw - 18 * PT : Math.max(tx + tw + 2 * PT, iconL(B.icon, W)), role === 'other' ? top + 2 * PT : top + ROW - 2 * PT, iconW(B.icon), iconH(B.icon)));
        spTree.insertBefore(ic, t.el.nextSibling); rec.iconEl = ic;
      }
      // p.57: the green line only from three lines of text (up to two: no line)
      if (B.line && est >= SG.box.quote.lineMinLines * 169277 * 0.85) { const ln = frag(doc, lineX(iconL(B.icon, W) + SG.box.line.dx, t.g.y + SG.box.line.top, Math.max(ROW, est - SG.box.line.top - SG.box.line.endUp), B.line)); spTree.insertBefore(ln, t.el.nextSibling); rec.lineEl = ln; }
      rec.boxEl = box;
      // the pane puts the object on the grid and moves what is under it (with the real heights)
    }
    out.push(rec);
  }
  blackCircles(spTree);
  markNames(doc);
  const order = topItems(doc);
  for (const r of out) { r.idx = order.indexOf(sel.find(t => t.i === r.idx).el); if (r.boxEl) { r.box = order.indexOf(r.boxEl); delete r.boxEl; } if (r.iconEl) { r.icon = order.indexOf(r.iconEl); delete r.iconEl; } if (r.lineEl) { r.line = order.indexOf(r.lineEl); delete r.lineEl; } }
  // the marks were set before the final order was known: set them again
  markNames(doc);
  return { xml: serialize(doc), rels, targets: out, W, H };
}
// rects: [{ key, x, y, w, h, fixed }] (fixed = footer, page number …); group: keys of the object (+ its container)
// returns { key: { x?, y?, w? } }: the object sits two grid steps under what is above it, on the page guides,
// and everything under it keeps two grid steps from it
function reflow(rects, group, opts) {
  opts = opts || {};
  const inG = r => group.includes(r.key);
  const G0 = rects.filter(inG); if (!G0.length) return {};
  const gx = Math.min(...G0.map(r => r.x)), gy = Math.min(...G0.map(r => r.y));
  const gr = Math.max(...G0.map(r => r.x + r.w)), gb = Math.max(...G0.map(r => r.y + r.h));
  const free = rects.filter(r => !inG(r) && !r.fixed);
  const hov = r => Math.min(r.x + r.w, gr) - Math.max(r.x, gx) > 2 * PT;
  const above = free.filter(r => r.y + r.h <= gy + 2 * PT && hov(r));
  const newTop = above.length ? snapUp(Math.max(...above.map(r => r.y + r.h))) + ROW : snapUp(gy);
  // keepY: the object stays where it is (several boxes marked together keep their places and their order)
  const dy = opts.keepY ? 0 : newTop - gy;
  const out = {};
  for (const r of G0) out[r.key] = { y: r.y + dy };
  // the text itself on the guides
  if (opts.textKey != null && !opts.keepX) {
    const t = rects.find(r => r.key === opts.textKey);
    if (t) {
      let l = snapX(t.x); const rr = snapX(t.x + t.w);
      // a QR / picture on its left in the same band: the text starts at the next guide after it
      const ty = t.y + dy;
      for (const o of free) {
        const vo = Math.min(o.y + o.h, ty + t.h) - Math.max(o.y, ty);
        if (vo > 2 * PT && o.x < l && o.x + o.w > l - 2 * PT && o.x + o.w < rr - 40 * PT) { const g = XGUIDES.find(v => v >= o.x + o.w + 8 * PT); if (g) l = Math.max(l, g); }
      }
      if (rr - l > 20 * PT) Object.assign(out[t.key], { x: l, w: rr - l });
    }
  }
  // what comes after the object (under it, not beside it) keeps two grid steps from it
  const below = free.filter(r => r.y > gy + 2 * PT && (hov(r) || r.y >= gb - 2 * PT));
  if (below.length && !(opts.keepY && !opts.push)) {
    const first = Math.min(...below.map(r => r.y));
    let d2 = snapUp(gb + dy) + ROW - first;
    // keepY: what is under it moves only down, and only to make room (a frame drawn around the text)
    // noUp: a title that goes to its fixed place never pulls what is under it up (Design test 2026-12-22: an unselected
    // table under the lesson title went up with it)
    if ((opts.keepY || opts.noUp) && d2 < 0) d2 = 0;
    if (d2) for (const r of below) out[r.key] = Object.assign(out[r.key] || {}, { y: r.y + d2 });
  }
  return out;
}
// ---------- vertical spacing only ("تنسيق المسافات") ----------
// rects: [{ key, x, y, w, h, fixed, box }] in EMU. Nothing moves sideways: each object keeps its x,
// rows of objects side by side keep their arrangement, and between rows there are two grid steps
// (objects that were touching stay touching). Containers keep one line above and two below their content.
// for "distribute": which top-level objects start a question (the Q bullet, a "UULA:question" name, or question words)
function questionFlags(pkg) {
  const doc = parseXml(pkg.files.slide);
  return topItems(doc).map(el => {
    const c = core(el), n = cnvOf(c), name = n ? n.getAttribute('name') || '' : '';
    if (/^UULA:question/.test(name)) return true;
    if (desc(c, 'a', 'buChar').some(b => b.getAttribute('char') === 'Q')) return true;
    const p = desc(c, 'a', 'p')[0];
    const tx = p ? desc(p, 'a', 't').map(x => x.textContent).join('') : '';
    return !!tx && Q_START.test(tx) && /[؟?:]\s*$|المطلوب/.test(tx);
  });
}
// for ↕ (SG 4.4 p.22: 1 row between related objects, 3 between unrelated ones): what each top-level object of the slide
// is, in the order of the slide's shapes — { name, q: it starts a question (Q bullet, «UULA:question»/«UULA:qhead», a red
// bold headline, question words ending in ? or :), verse: a line of poetry (two halves apart by tabs, p.103) }
// the lines of a text as they are written, to measure how far they reach across their box (a one-line question in a box
// as wide as the page does not reach the QR at its other end): { side: 'r' | 'l' | 'c' (an equation in the middle of the box), lines: [{ mar, runs: [{ t, sz, b }] }] },
// null when the side is not written in the slide itself; lines: null when a size is not
function inkLines(c, ls) {
  const lines = [], sides = new Set(); let known = true, eq = false;
  for (const p of desc(c, 'a', 'p')) {
    if (![...desc(p, 'a', 't'), ...desc(p, 'm', 't')].some(t => t.textContent.trim())) continue;
    const pPr = kid(p, 'pPr', 'a'), lp = ls && desc(ls, 'a', 'lvl' + ((+((pPr && pPr.getAttribute('lvl')) || 0)) + 1) + 'pPr')[0];
    const at = k => (pPr && pPr.getAttribute(k)) || (lp && lp.getAttribute(k)) || '';
    const algn = at('algn'), dr = lp && kid(lp, 'defRPr', 'a');
    // an equation on a line of its own stands where the equation says (m:jc), whatever the paragraph's side (unit 5 p.11)
    // or in the middle when it does not say
    const own = ![...p.childNodes].some(k => k.localName === 'r') && desc(p, 'm', 'oMathPara')[0], jc = own && desc(own, 'm', 'jc')[0];
    if (own) { sides.add({ left: 'l', right: 'r' }[jc && jc.getAttribute('m:val')] || 'c'); eq = eq || algn === 'r'; }
    else sides.add(algn === 'r' || (algn === 'just' && at('rtl') === '1') ? 'r' : (algn === 'l' && at('rtl') !== '1') ? 'l' : '');
    let line = { mar: Math.max(0, +at('marL') || 0, +at('marR') || 0), runs: [] };
    lines.push(line);
    for (const e of p.getElementsByTagName('*')) {
      if (e.localName === 'br') { line = { mar: line.mar, runs: [] }; lines.push(line); continue; }
      if (e.localName !== 't' || !e.textContent) continue;
      const rp = kid(e.parentNode, 'rPr', 'a'), sz = +((rp && rp.getAttribute('sz')) || (dr && dr.getAttribute('sz')) || 0);
      if (!sz) known = false;
      line.runs.push({ t: e.textContent, sz: sz / 100, b: !!rp && rp.getAttribute('b') === '1' });
    }
  }
  const side = [...sides][0];
  return sides.size === 1 && side ? { side, eq, lines: known ? lines : null } : null;
}
// the lines of a text, as PowerPoint draws them across, equations too: of a fraction only its wider half counts, of
// a column of a matrix only its widest cell; the brackets an equation keeps outside its text are added, and what is
// written small above or below counts small. → [{ mar, runs: [{ t, sz, b, m }] }], null when a size is not written
function wideLines(c, ls) {
  const lines = [], len = e => [...desc(e, 'm', 't')].reduce((n, t) => n + [...t.textContent].length, 0);
  const widest = l => l.reduce((a, b) => len(b) > len(a) ? b : a, l[0]);
  const kidsM = (e, n) => [...e.childNodes].filter(k => k.nodeType === 1 && k.localName === n);
  for (const p of desc(c, 'a', 'p')) {
    const pPr = kid(p, 'pPr', 'a'), lp = ls && desc(ls, 'a', 'lvl' + ((+((pPr && pPr.getAttribute('lvl')) || 0)) + 1) + 'pPr')[0], dr = lp && kid(lp, 'defRPr', 'a');
    const at = k => (pPr && pPr.getAttribute(k)) || (lp && lp.getAttribute(k)) || '';
    const mar = Math.max(0, +at('marL') || 0, +at('marR') || 0);
    let line = { mar, runs: [] }, known = true; lines.push(line);
    const walk = (e, k) => {
      const n = e.localName, math = /math$/.test(e.namespaceURI || '');
      if (n === 'pPr' || n === 'endParaRPr') return;
      if (n === 'br') { line = { mar, runs: [] }; lines.push(line); return; }
      if (n === 't') {
        const rp = kid(e.parentNode, 'rPr', 'a'), sz = +((rp && rp.getAttribute('sz')) || (dr && dr.getAttribute('sz')) || 0);
        if (!sz) known = false;
        if (e.textContent) line.runs.push({ t: math ? e.textContent.normalize('NFKD') : e.textContent, sz: sz / 100 * k, b: !!rp && rp.getAttribute('b') === '1', m: math });
        return;
      }
      const last = () => (line.runs[line.runs.length - 1] || {}).sz || 11;
      if (math && n === 'f') { const h = [...kidsM(e, 'num'), ...kidsM(e, 'den')]; if (h.length) walk(widest(h), k); return; }
      if (math && n === 'm') {
        const rows = kidsM(e, 'mr').map(r => kidsM(r, 'e'));
        for (let i = 0; i < Math.max(0, ...rows.map(r => r.length)); i++) { if (i) line.runs.push({ t: 'mm', sz: last(), m: true }); walk(widest(rows.map(r => r[i]).filter(Boolean)), k); }
        return;
      }
      if (math && n === 'eqArr') { const es = kidsM(e, 'e'); if (es.length) walk(widest(es), k); return; }
      if (math && n === 'd') line.runs.push({ t: '()', sz: last(), m: true });
      for (const q of e.childNodes) if (q.nodeType === 1) walk(q, math && /^(sub|sup|deg|lim)$/.test(n) ? k * 0.7 : k);
    };
    for (const q of p.childNodes) if (q.nodeType === 1) walk(q, 1);
    if (!known) return null;
  }
  return lines;
}
// what is written in the equations of Arabic Math: they are pictures, but each keeps its source in a tag of its own
// (UULA_AEQ, cut into UULA_AEQ_2, _3… when long: JSON, percent-encoded, `c` = the text). → { relationship id: text }
async function mathSources(pkg) {
  const out = {};
  if (!/name="UULA Math/.test(pkg.files.slide)) return out;
  try {
    for (const r of desc(parseXml(pkg.files.rels), 'rel', 'Relationship')) {
      if (!/\/tags$/.test(r.getAttribute('Type') || '')) continue;
      const f = pkg.zip.file('ppt/tags/' + (r.getAttribute('Target') || '').split('/').pop()); if (!f) continue;
      const tg = {}; for (const t of desc(parseXml(await f.async('string')), 'p', 'tag')) tg[t.getAttribute('name')] = t.getAttribute('val') || '';
      if (!tg.UULA_AEQ) continue;
      let v = tg.UULA_AEQ; for (let k = 2; tg['UULA_AEQ_' + k] != null; k++) v += tg['UULA_AEQ_' + k];
      try { const c = JSON.parse(decodeURIComponent(v)).c; if (typeof c === 'string') out[r.getAttribute('Id')] = c; } catch (e) {}
    }
  } catch (e) {}
  return out;
}
// src (mathSources): an equation picture that starts with Q is a question like any other (3 rows above it, the Math room
// kept: MA9S2 p.74 and p.80, 2026-12-24); one with nothing written in it is a leftover nobody sees (blank)
function spaceFlags(pkg, src) {
  const doc = parseXml(pkg.files.slide);
  return topItems(doc).map(el => {
    const c = core(el), n = cnvOf(c), name = n ? n.getAttribute('name') || '' : '';
    // a paragraph that is only an equation (m:t, no a:t) counts too: a math question often starts with Q and a formula
    const ps = desc(c, 'a', 'p').filter(p => desc(p, 'a', 't').some(t => t.textContent.trim()) || desc(p, 'm', 't').some(t => t.textContent.trim()));
    const p = ps[0], tx = p ? desc(p, 'a', 't').map(x => x.textContent).join('') : '';
    const rs = p ? desc(p, 'a', 'r').filter(r => (kid(r, 't', 'a') || {}).textContent && kid(r, 't', 'a').textContent.trim()) : [];
    // bold and colour as PowerPoint draws them: the run's own, else the box's list style for that level (a heading
    // whose red bold sits in lstStyle, as in Zaher's booklets, was taken for plain text: no 3 rows before it and the
    // Math room above it was lost, 2026-12-23)
    const rp = rs[0] && kid(rs[0], 'rPr', 'a'), pPr = p && kid(p, 'pPr', 'a');
    const lvl = (+((pPr && pPr.getAttribute('lvl')) || 0)) + 1, ls = desc(c, 'a', 'lstStyle')[0];
    const dr = ls && desc(ls, 'a', 'lvl' + lvl + 'pPr').map(x => kid(x, 'defRPr', 'a')).find(Boolean);
    const fillOf = e => { const f = e && kid(e, 'solidFill', 'a'); return f && kid(f, 'srgbClr', 'a'); };
    const bold = rp && rp.hasAttribute('b') ? rp.getAttribute('b') === '1' : !!(dr && dr.getAttribute('b') === '1');
    const clr = fillOf(rp) || (rp && desc(rp, 'a', 'srgbClr')[0]) || fillOf(dr);
    const tg = src && /^UULA Math/.test(name) && desc(c, 'p', 'tags')[0], aeq = tg ? src[tg.getAttribute('r:id')] : undefined;
    const redHead = !!(rs[0] && bold && clr && /^(FF0000|C00000)$/i.test(clr.getAttribute('val')));
    // the bullet may also come from the box's list style (the question boxes of Zaher's Arabic maths booklets: Q in
    // lstStyle, nothing on the paragraph), unless the paragraph has its own bullet or none
    const lp = ls && desc(ls, 'a', 'lvl' + lvl + 'pPr')[0], bu = k => (pPr && ['buNone', 'buChar', 'buAutoNum', 'buBlip'].some(b => kid(pPr, b, 'a')) ? kid(pPr, k, 'a') : lp && kid(lp, k, 'a')) || null;
    const bq = p && bu('buChar');
    const q = /^UULA:(question|qhead|examq)/.test(name) || !!(bq && bq.getAttribute('char') === 'Q') || (p && desc(p, 'a', 'buChar').some(b => b.getAttribute('char') === 'Q'))
      || redHead || (!!tx && Q_START.test(tx) && /[؟?:]\s*$|المطلوب/.test(tx))
      || /^\s*Q(\s|$)/.test(aeq || '')
      || (bold && ps.length === 1 && !!tx && tx.trim().length <= 45 && (QHEAD.test(tx) || QHEAD_BLACK.test(tx)));   // a black bold heading (team rule 2026-12-24)
    const verse = ps.length > 0 && ps.length <= 2 && ps.every(pp => /\S\s*\t+\s*\S/.test(desc(pp, 'a', 't').map(x => x.textContent).join('')) && /[\u0600-\u06FF]/.test(desc(pp, 'a', 't').map(x => x.textContent).join('')));
    // a heading on its own («مثال 5», «تحقق من فهمك 5», «حاول أن تحل», «عنوان الأسئلة»): the question under it is
    // related to it (1 row), not a new question (3 rows): only «مثال» got 1 row, as its question fitted on one line
    // (p.40); «تحقق من فهمك» with a longer question took 3, or kept the Math room (2026-12-23)
    const head = !!q && ps.length === 1 && tx.trim().length <= 45 && (redHead || /^UULA:qhead/.test(name) || QHEAD.test(tx) || QHEAD_BLACK.test(tx));
    const ans = /^UULA:? ?answer/.test(name);
    // a numbered exercise («9.» in red, an auto-number): only its solution room above is protected (rowGap)
    const au = pPr && desc(pPr, 'a', 'buAutoNum')[0], bw = au && kid(pPr, 'buClr', 'a'), bc = bw && kid(bw, 'srgbClr', 'a');
    const num = !!(bc && /^(FF0000|C00000)$/i.test(bc.getAttribute('val'))) && !ans;
    return { name, num, blank: aeq != null && !aeq.trim(), ink: inkLines(c, ls), wide: wideLines(c, ls), q: !!q && !ans, verse, head: head && !ans && (QHEAD_BLACK.test(tx) || QHEAD_FAR.test(tx) ? 'far' : true), math: desc(c, 'm', 'oMath').length > 0, own: ans || /^UULA:? ?problem/.test(name), ans, begins: !!q && !ans && (redHead ? /[:：]\s*$/.test(tx) ? 'head' : 'red' : Q_OWN.test(tx)),
      topic: !q && !ans && !!bold && ps.length === 1 && tx.trim().length <= 60 && !(clr && !/^(000000|0D0D0D|262626)$/i.test(clr.getAttribute('val'))) && !(bq && bq.getAttribute('char') !== ' ') };
  });
}

// ceil: the bottom of something fixed at the top of the page («تدرب وتفوق» opening a page, a header): the content starts
// one line under it, never on it (it was moved up onto the banner, then counted as part of it, 2026-12-15)
// SG 4.4 p.22: where a text ends. Text more than half a row past a grid line takes that row; less, and the text counts
// as ending on the line (a Quran verse or a tall formula a little past it)
const endRow = y => Y0 + Math.max(0, Math.ceil((y - Y0 - 0.3 * PT) / G - SG.spacing.overflowRow)) * G;
// the empty rows (of the guide: G each) between two rows of objects. rects may carry gapBefore / gapAfter (compulsory:
// lesson name, subtitle, exam question), q (starts a question), verse, pic, box. opt.math: Math may keep 5–6 rows (p.126)
const gapPin = name => { const m = / #gap(\d+)\b/.exec(name || ''); return m ? +m[1] : 0; };
function rowGap(prev, r, opt, was) {
  const S = SG.spacing;
  // a gap the designer set by hand with «المسافة فوق المحدد» (the « #gapN» tag in the shape's name, Zaher 2026-12-23):
  // it wins over every rule, so ↕ keeps it
  const pin = Math.max(0, ...r.items.map(u => u.pin || 0));
  if (pin) return pin;
  const forced = Math.max(0, ...prev.items.map(u => u.gapAfter || 0), ...r.items.map(u => u.gapBefore || 0));
  const has = (row, f) => row.items.some(u => u[f]), all = (row, f) => row.items.every(u => u[f]);
  const oneLine = row => row.y1 - row.y0 <= 1.3 * ROW;
  let rule = S.related;
  // outside Math the room the page has tells a new question from the next statement of the same one (not in «إعادة ضبط»)
  const page = opt && !opt.math && !opt.strict, opens = !(opt && opt.math) && r.items.some(u => u.begins);
  if (has(prev, 'box') && has(r, 'box')) rule = S.betweenContainers;                 // p.56: boxes side by side in the flow
  else if (prev.items.every(u => u.head === 'far')) rule = S.unrelated;              // a black heading («تمارين:»): 3 rows, never more
  else if (all(prev, 'pic') && !has(prev, 'eqp') || all(r, 'pic') && !has(r, 'eqp')) rule = S.aroundPicture;                // p.54: one row by a picture
  else if (has(r, 'q')) {
    // p.22: a heading and its own question (outside Math also a red heading longer than 45 letters that ends in «:»: «اكتب كلمة
    // صحيحة أمام العبارة الصحيحة وكلمة خطأ أمام…:» took 3 rows under it on two lines, Science 9, 2026-12-24)
    const headed = u => u.head || u.begins === 'head' && !(opt && opt.math);
    if (prev.items.every(headed) && !r.items.some(headed)) rule = S.afterQuestionHead;
    // p.40: one-line questions in a row: the statements under one heading. Not a red heading, nor (outside Math) a question
    // with its own instruction, nor one the page already sets apart by 3 rows: those open a new question (Science 9: ↕ closed
    // 150 such gaps from 3 rows to 1, 2026-12-24)
    else if (has(prev, 'q') && oneLine(prev) && oneLine(r) && !opens && !(page && was >= S.unrelated)) rule = S.oneLineQuestions;
    // the same statements when one of them runs on two lines, or has its answer line under it: 1 row where the page has it
    else if (page && !opens && was <= 2 && !has(prev, 'topic') && !has(prev, 'box') && !has(prev, 'gapAfter')) rule = S.oneLineQuestions;
    // Math keeps a bigger room before a question (p.126: the solution room under the question above) — not under a
    // frame (a theorem, a note): there the guide has 3 rows (MA12S2_138: 15 frames → «مثال», all 3.0 rows, 2026-12-23)
    // nor under a heading (a lesson name, a subtitle): 3 rows, never more (Zaher 2026-12-24: «3 أسطر لأنه عنوان»)
    else rule = opt && opt.math && !has(prev, 'box') && !has(prev, 'gapAfter') ? Math.max(S.unrelated, was || 0) : S.unrelated;    // p.22 (p.126 for Math)
  } else if (has(r, 'num') && opt && opt.math && !has(prev, 'box') && !has(prev, 'gapAfter') && (was || 0) > S.unrelated) rule = Math.max(S.related, Math.min(was, opt.numRoom || Infinity));   // the solution room above a numbered Math exercise stays (p.126); numRoom: less of it, when the page is full
  else if (page && has(r, 'topic') && was >= S.unrelated) rule = S.unrelated;       // a small black heading («الرحم:») opens a new topic
  else if (has(r, 'verse') && !has(prev, 'verse')) rule = S.betweenVerses;         // p.103
  // a page too full for the guide's rooms (opt.tight): no gap gets wider than the page has it, so the page is still set
  return opt && opt.tight ? Math.min(Math.max(forced, rule), Math.max(S.related, was || 0)) : Math.max(forced, rule);
}
// a picture-like object (pl: a picture or a grouped shape) beside a text, an equation or a table — no horizontal
// overlap, some vertical overlap — and the object it moves with: the one beside it whose top is nearest to its top
// the place of a text box beside a QR it runs over: { x, w } — the edge at the QR goes to the guide after it (85.98, so the
// text is 14.75 cm wide, SG p.147), its other edge stays; null = it does not run over it, its text is written from the
// QR's own side, or too little of it would be left
function besideQr(q, t) {
  if (!t.tx || !t.side || t.box) return null;
  const left = q.x < 100 * PT, gap = 9.7 * PT;
  // an equation written from the QR's own side in a right-to-left paragraph (t.eq) goes beside it too, when it surely fits
  if (t.side !== (left ? 'r' : 'l') && !t.eq || Math.min(q.x + q.w, t.x + t.w) - Math.max(q.x, t.x) <= PT) return null;
  let x = t.x, w;
  if (left) { x = q.x + q.w + gap; if (Math.abs(x - 85.98 * PT) < 4 * PT) x = 85.98 * PT; w = t.x + t.w - x; } else w = q.x - gap - t.x;
  if (w < t.w * 0.5 || t.side === 'c' && qrClear(q, t)) return null;
  // a text clear of the QR is narrowed only when it surely fits: its measured width can be a tenth short (the fonts of
  // the pane are not always those of the page), and a broken equation falls on what is under it (unit 5 p.7, 2026-12-25)
  const more = k => t.nl ? linesIn(t.nl, w * k) - linesIn(t.nl, t.w) : 0;
  return more(0.9) > 0 && (qrClear(q, t) || t.eq && t.side !== (left ? 'r' : 'l')) ? null : { x, w, more: Math.max(0, more(0.97)) };
}
// nl: how wide each written line of the text is (EMU). A line broken by a narrower box is not pushed down by
// PowerPoint (it keeps the box's old height), and an equation is broken in its middle: such a text whose lines end before
// the QR stays as it is («B = […]» fell on the parts under it, unit 5 p.7 and p.11; a lesson name went onto a second line,
// p.21, 2026-12-25)
const linesIn = (nl, w) => nl.reduce((n, v) => n + Math.max(1, Math.ceil(v / w)), 0);
function qrClear(q, t) {
  if (!t.nl || !t.side) return false;
  const m = Math.max(...t.nl), n = m * 0.97, l = t.side === 'r' ? t.x + t.w - n : t.side === 'c' ? t.x + (t.w - n) / 2 : t.x, r = l + n;
  return m <= t.w * 1.03 && (l >= q.x + q.w || r <= q.x);
}
// an object drawn on a picture, a group or a figure of Arabic Math (the points and numbers on a grid, an angle's label):
// at least 80% of it inside the figure's frame, and much smaller. It is part of the figure and moves with it (MA9S2
// p.30, 31, 49, 75: the points left their graph, 2026-12-24)
function rides(o, p, PT = 12700) {
  if (o === p || !(p.pl || p.eqp) || p.qr || o.qr || o.box || o.fixed || p.fixed || o.q || o.num || o.own || o.pin) return false;
  const ow = Math.max(o.w, PT), oh = Math.max(o.h, PT);
  if (ow * oh > 0.35 * p.w * p.h || p.h < 40 * PT || p.w < 40 * PT) return false;
  const ix = Math.min(o.x + ow, p.x + p.w) - Math.max(o.x, p.x), iy = Math.min(o.y + oh, p.y + p.h) - Math.max(o.y, p.y);
  return ix > 0 && iy > 0 && ix * iy >= 0.8 * ow * oh;
}
// ↕ moved the texts and a QR with the one beside it: it must not land on a table, a figure or a short text at the margin
// (Science 9 p.63, 65, 102, 2026-12-24). rects: as they stand after the press, was: before it (what a QR already lay on is the page's own
// design: maths booklets keep one over the edge of a figure) → { key: y } of the QRs to move
function clearQrs(rects, was, W, H) {
  const old = new Map(was.map(r => [r.key, r])), over = (a, b) => Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
  const out = {}, qrs = rects.filter(r => r.qr && !r.fixed).sort((a, b) => a.y - b.y), done = [];
  for (const q of qrs) {
    const side = r => Math.min(r.x + r.w, q.x + q.w) - Math.max(r.x, q.x) > PT;
    // (a text whose lines end before the QR is not on it: MA12S1 p.31, 2026-12-25)
    const hard = rects.filter(r => !r.qr && !r.fixed && !r.box && !r.pill && side(r) && !(r.tx && qrClear(q, r)) && r.h > 3 * PT && r.w < 0.95 * W && (r.tx ? r.w < 0.45 * W : r.w > 20 * PT));
    const q0 = old.get(q.key), low = q.y + q.h > H - 53 * PT;
    if (!low && !hard.some(r => over(q, r) > PT && !(over(q0, old.get(r.key)) > PT && side(old.get(r.key))))) { done.push({ y: q.y, h: q.h }); continue; }
    const y = qrFreeY(q.y, q.h, [...hard, ...done], rects.filter(r => r.tx && !r.fixed && r.w >= 0.45 * W).map(r => r.y), H);
    if (Math.abs(y - q.y) > 0.2 * PT) out[q.key] = y;
    done.push({ y, h: q.h });
  }
  return out;
}
// an answer written on the blank or between the brackets of a one-line question, in a box of its own a few points above
// or under that line: it belongs on the line. On its own height it took a row of its own, or was rounded to the next line
// of the guide (Science 9 p.27 and p.127, 2026-12-24). rects in EMU, h1 = the text's own height → Map(rect → its new y)
function onLine(rects) {
  const out = new Map(), hh = r => r.h1 || r.h, line = r => r.tx && !r.fixed && !r.box && hh(r) > 5 * PT && hh(r) <= 1.7 * ROW;
  const plain = r => !(r.q || r.num || r.head || r.begins || r.topic || r.own || r.pin || r.verse || r.pill);
  const lines = rects.filter(line);
  for (const u of lines) {
    if (!plain(u)) continue;
    const hosts = lines.filter(o => o !== u && u.w <= 0.35 * o.w && u.x >= o.x - 2 * PT && u.x + u.w <= o.x + o.w + 2 * PT)
      .map(o => { const mid = o.y + (hh(o) - hh(u)) / 2; return { o, y: Math.abs(hh(o) - hh(u)) <= 2 * PT || Math.abs(o.y - u.y) < Math.abs(mid - u.y) ? o.y : mid }; }).sort((a, b) => Math.abs(a.y - u.y) - Math.abs(b.y - u.y));
    const h = hosts[0]; if (!h) continue;
    const d = Math.abs(h.y - u.y);
    if (d <= 1.5 * PT || d > 1.05 * G) continue;
    // its place on the line is taken by another box
    if (rects.some(r => r !== u && r !== h.o && !r.fixed && !r.box && Math.min(r.x + r.w, u.x + u.w) - Math.max(r.x, u.x) > PT && r.w < 0.95 * h.o.w && Math.min(r.y + r.h, h.y + hh(u)) - Math.max(r.y, h.y) > 0.3 * hh(u))) continue;
    out.set(u, Math.round(h.y));
  }
  return out;
}
function sideAnchors(units) {
  const side = new Map();
  for (const u of units) {
    if (!u.pl) continue;
    let best = null;
    for (const v of units) {
      if (v === u || v.pl) continue;
      const vx = u.mf && v.iw ? v.ix : v.x, vw = u.mf && v.iw ? v.iw : v.w;   // a figure of Arabic Math often stands on a full-width text box: what counts is where its text is
      const oy = Math.min(u.y + u.h, v.y + v.h) - Math.max(u.y, v.y), ox = Math.min(u.x + u.w, vx + vw) - Math.max(u.x, vx);
      // frames may cross a little sideways (up to 40% of the narrower one); crossing sideways AND only at an edge up or
      // down is one above the other, not beside it
      if (oy <= 0 || !u.qr && ox > PT && (ox > 0.4 * Math.min(u.w, vw) || oy < 0.3 * Math.min(u.h, v.h))) continue;
      if (!best || Math.abs(v.y - u.y) < Math.abs(best.y - u.y)) best = v;
    }
    if (best) side.set(u, best);
  }
  return side;
}
function spacing(rects, W, H, toTop, ceil, opt) {
  const lev = opt && (opt.math || opt.maths) ? new Map() : onLine(rects);
  if (lev.size) rects = rects.map(r => lev.has(r) ? Object.assign({}, r, { y: lev.get(r) }) : r);
  // a long vertical line (the line between two columns) runs beside many rows: it is not laid out as a row (it joined
  // the rows above with the ones under it, and a second ↕ moved them again, 2026-12-15). It follows the objects
  // beside it instead: its top moves as the highest of them, its bottom as the lowest.
  const tallL = r => !r.fixed && r.w < 3 * PT && r.h > H * 0.4;
  const lines = rects.filter(tallL);
  const riders = new Map();
  for (const o of rects) { if (tallL(o)) continue; let h = null; for (const p of rects) if (rides(o, p) && (!h || p.w * p.h > h.w * h.h)) h = p; if (h) riders.set(o, h); }
  // a group that frames a whole column of text (four lines or more written over it) is not a drawing with its labels
  // (MA12S1 p.58: the column stayed behind while the columns beside it moved)
  for (const h of new Set(riders.values())) if (h.pl) { const on = [...riders].filter(([o, p]) => p === h && o.tx && o.w > 0.4 * h.w); if (on.length > 3) for (const [o, p] of [...riders]) if (p === h) riders.delete(o); }
  const free = rects.filter(r => !r.fixed && !tallL(r) && !riders.has(r));
  const inside = (o, b) => { const cx = o.x + o.w / 2, cy = o.y + o.h / 2; return cx >= b.x && cx <= b.x + b.w && cy >= b.y && cy <= b.y + b.h; };
  const boxes = free.filter(b => b.box && free.some(o => o !== b && !o.box && inside(o, b)));
  const parent = new Map();
  for (const o of free) {
    if (boxes.includes(o)) continue;
    let best = null;
    for (const b of boxes) if (inside(o, b) && (!best || b.w * b.h < best.w * best.h)) best = b;
    if (best) parent.set(o, best);
  }
  for (const b of boxes) { let best = null; for (const c of boxes) if (c !== b && inside(b, c) && c.w * c.h > b.w * b.h && (!best || c.w * c.h < best.w * best.h)) best = c; if (best) parent.set(b, best); }
  const out = {};
  // a question or a solution of the tool ends on a grid line after ↕ (snapTextBoxes, Zaher 2026-12-24): what is under it
  // is laid from that line, so the box has the room to grow to it in the same press
  const full = u => u.own ? Math.max(u.h, Math.ceil(u.h / G - 0.05) * G) : u.h;
  const kidsOf = p => free.filter(o => parent.get(o) === p);
  // lay a set of units from `start`; returns the bottom
  function level(units0, start, keepFirst) {
    // a picture or a grouped shape BESIDE a text, an equation or a table (no horizontal overlap) is not a row of its
    // own: it moves with the object beside it whose top is nearest to its top. Its frame is often taller than the
    // drawing and overlaps the next one, so it joined the tables beside it into one row and their gaps stayed
    // unequal (Zaher 2026-12-23). It pushes the next row down only if it did not already reach it before.
    const side = sideAnchors(units0);
    const units = units0.filter(u => !side.has(u));
    const s = [...units].sort((a, b) => a.y - b.y);
    // two text boxes stacked on each other by mistake (the lower one starts under the upper one's top and runs past its
    // bottom, over the same text): they are two rows, laid apart by the guide's gap (Zaher 2026-12-24: «يحرك المربعات
    // المتداخلة»). A number or a Q on the same line (tops level), a text on a picture, shape or frame stay as they are.
    // a box lying inside another one (answers written on purpose in the room left inside a tall question) is not a
    // clash: only the lower box running past the upper one's bottom is (Mac mini test, 2026-12-24)
    // the pieces of one line, each in a box wider than its text («lim f(x)» then «= 2 − 1»): each starts and ends further
    // along than the other, and their middles are level. Not a clash: they were laid on two lines (Mac test, MA12S1
    // p.10 and p.58, 2026-12-24)
    const sameLine = (a, b) => { const [l, r] = a.x <= b.x ? [a, b] : [b, a];
      return r.x - l.x > 15 * PT && r.x + r.w - l.x - l.w > 15 * PT && l.x + l.w - r.x < Math.min(a.w, b.w) * 0.8
        && Math.abs(a.y + a.h / 2 - b.y - b.h / 2) <= 0.7 * G; };
    const clash = (a, b) => { if (!a.tx || !b.tx || sameLine(a, b)) return false; const [up, lo] = a.y <= b.y ? [a, b] : [b, a];
      return Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > Math.min(a.w, b.w) * 0.3
        && lo.y - up.y > 0.5 * ROW && lo.y + (lo.h1 || lo.h) > up.y + up.h + (lo.h1 ? 4.5 : 3) * PT && up.y + up.h - lo.y > PT; };
    const rows = [];
    for (const u of s) {
      const r = rows[rows.length - 1];
      // a flat object (a horizontal arrow or line, height 0) inside the row's height belongs to the row: alone it made a
      // row of its own, and the next row was laid under it instead of under the whole row above (2026-12-15)
      const within = r && u.y >= r.y0 - 0.5 * PT && u.y + u.h <= r.y1 + 0.5 * PT;
      if (r && !r.items.some(t => clash(t, u)) && (within || Math.min(r.y1, u.y + u.h) - Math.max(r.y0, u.y) > Math.min(u.h, r.y1 - r.y0) * 0.3)) { r.items.push(u); r.y1 = Math.max(r.y1, u.y + u.h); }
      else rows.push({ items: [u], y0: u.y, y1: u.y + u.h });
      // set apart by a clash: what stands level with u (its letter ⓐ, the choices beside it) goes down with it. It had
      // joined the row above because the text over it ran down into its height (Mac test, MA12S1, 2026-12-24)
      const nr = rows[rows.length - 1];
      if (r && nr !== r) {
        const near = t => Math.abs(t.y - u.y) <= 0.5 * ROW && t.y - r.y0 > 0.5 * ROW && t.y + t.h - r.y0 > 0 && !clash(t, u);
        const lev = r.items.filter(t => near(t) && !r.items.some(o => !near(o) && o.tx && t.tx && sameLine(o, t)));   // not a piece of the line above
        if (lev.length && r.items.some(t => clash(t, u))) {
          r.items = r.items.filter(t => !lev.includes(t)); nr.items.unshift(...lev);
          nr.y0 = Math.min(...nr.items.map(t => t.y)); nr.y1 = Math.max(...nr.items.map(t => t.y + t.h)); r.y1 = Math.max(...r.items.map(t => t.y + t.h));
        }
      }
    }
    let textEnd = start, prev = null;
    // the objects beside a row (a figure, a QR) push the rows under them only where they share a column with them;
    // old = their bottom before the press, so the room Math keeps («was») is measured from the same edge it is laid from
    const past = [], sidesOf = r => [...side].filter(([, a]) => r.items.includes(a)).map(([u]) => u).sort((a, b) => a.y - b.y);
    const cols = (a, b) => Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > PT;
    // it was clear of p before: a frame it already reached into does not push it (often taller than its drawing); under a
    // QR there is always a row
    // beside a QR a text box is made narrower and stands beside it (besideQr, Zaher 2026-12-24: «تصغير مربع النص من جهة
    // اليسار»), so the QR does not push it down. Any other text counts as wide as its lines are written (ix, iw)
    const inkOf = t => t.iw ? { x: t.ix, w: t.iw } : t;
    // a lesson name or a subtitle opens a new part of the page: it clears every figure above it, not only one in its own columns
    // (its box was narrow, and it stood level with the foot of the figure above, unit 6 p.33, 2026-12-25)
    const part = t => t.tx && !t.box && (t.gapBefore || t.gapAfter);
    const under = (p, t) => !(p.u.qr && (besideQr(p.u, t) || qrClear(p.u, t))) && (cols(p.u, p.u.qr ? inkOf(t) : t) || !p.u.qr && part(t)) && t.y >= (p.u.qr ? p.old - p.u.h / 2 : p.old - G);
    const endOf = r => r.items.some(t => t.h0) ? Math.max(...r.items.map(t => t.y + (t.h0 || t.h))) : r.y1;
    rows.forEach((r, k) => {
      let top;
      const over = past.filter(p => r.items.some(t => under(p, t)));
      // what has to clear the figure is the object under it, not the whole row (a note under a cone pushed the solution
      // beside the cone down with it, MA9S2 p.122, 2026-12-24)
      const off = p => p.u.qr ? 0 : Math.min(...r.items.filter(t => under(p, t)).map(t => t.y - r.y0));
      const bottom = Math.max(textEnd, ...over.map(p => p.now - off(p))), old = prev ? Math.max(prev.y1, ...over.map(p => p.old - off(p))) : 0;
      const own = prev && r.items.some(u => u.own) && prev.items.some(u => u.own);
      if (k === 0) top = keepFirst ? r.y0 : start;
      // the lesson name under the unit name — only when it still lands near the top, so a second ↕ finds the same case
      // (not what is under «تمارين:»: it got 1 row at the top of a page, MA9S2 p.113, 2026-12-24)
      else if (start === Y0 && k === 1 && !rows[0].items.some(u => u.head === 'far') && !(opt && !opt.math && r.items.some(u => u.q)) && rows[0].y0 < 40 * PT && r.y0 < 60 * PT && Math.max(Y0 + 3 * G, snapUp(bottom) + G) < 60 * PT) top = Math.max(Y0 + 3 * G, snapUp(bottom) + G);
      // rows that touch (≤ 3pt apart) keep exactly their gap: snapping them opened up to half a line between them,
      // so a second ↕ saw them apart and added a line (2026-12-15)
      // SG 4.4 p.22: one row between objects; three (compulsory) after the lesson name and around a subtitle
      // (opt.strict, «إعادة ضبط المسافات»: they get the guide's gap too)
      // (measured from the height the text box had: one whose text was found taller than its box is not touching what
      // is under it, it runs over it, and it was left over it, MA9S2 p.113, 2026-12-24)
      else if (!(opt && opt.strict) && r.y0 - endOf(prev) <= 3 * PT && !own && !r.items.some(u => prev.items.some(t => clash(t, u)))) top = bottom + (r.y0 - endOf(prev));
      else { const was = Math.max(0, Math.round((r.y0 - endRow(old)) / G)); top = endRow(bottom) + G * rowGap(prev, r, opt, was); }
      // a figure beside this row stays clear of the figure above it in the same column when it was clear before
      if (k > 0) for (const u of sidesOf(r)) if (!u.qr) for (const p of past) {
        const gap = u.y - p.old;
        // a table and the figure level with it stay level: a QR above the figure pushes both (unit 6 p.31, 2026-12-25)
        const tq = p.u.qr && r.items.some(t => t.okind === 'tbl' && side.get(u) === t && Math.abs(t.y - u.y) <= G) && cols(p.u, u) && u.y >= p.old - PT;
        if (p.u.qr ? !tq : !under(p, u)) continue;
        const need = tq ? endRow(p.now) + G - (u.y - r.y0) : p.now + Math.min(G, Math.max(0, gap)) - (u.y - r.y0);
        if (top < need - 0.5 * PT) top = Y0 + Math.ceil((need - Y0) / G - 0.05) * G;
      }
      let rb = top;
      for (const u of r.items) {
        // the pieces of one line written a little off each other get one top: rounded each to its own line of the guide,
        // they came a whole row apart
        const m = u.tx && r.items.find(o => o !== u && o.tx && o.y < u.y && u.y - o.y <= 0.7 * G && Math.abs(o.h - u.h) <= 0.5 * G && sameLine(o, u));
        const ny = top + ((m || u).y - r.y0);
        out[u.key] = Object.assign(out[u.key] || {}, { y: Math.round(ny) });
        let ub = ny + full(u);
        if (boxes.includes(u)) {
          const ks = kidsOf(u);
          if (ks.length) {
            // a frame stretched up to the top edge of the page: its content still starts where a frame on the
            // first grid line would have it
            // p.56: one row between the top of the box and its first object, two between its last object and its bottom
            const inner = level(ks, (ny <= 2 * PT ? Y0 : snapUp(ny)) + G * SG.spacing.containerTop, false);
            const nh = endRow(inner) + G * SG.spacing.containerBottom - ny;
            out[u.key].h = Math.round(nh); ub = ny + nh;
          }
        }
        rb = Math.max(rb, ub);
      }
      // p.54: two or more pictures side by side line up on their bottom edges
      const pics = r.items.filter(u => u.pic && !u.eqp && !boxes.includes(u));   // not equations of Arabic Math: a line of a question went down to the bottom of another one (MA9S2 p.104, 2026-12-24)
      if (pics.length > 1 && pics.every((a, i) => pics.every((b, j) => i === j || Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) <= PT))) {
        const pb = Math.max(...pics.map(u => out[u.key].y + u.h));
        for (const u of pics) out[u.key].y = Math.round(pb - u.h);
      }
      // p.31: a definition beside its pill — one line: in the middle of the pill's height; more lines: on the pill's top
      for (const pill of r.items.filter(u => u.pill)) {
        const py = out[pill.key].y;
        for (const u of r.items) {
          if (u === pill || u.pill || u.pic || u.box || u.x + u.w > pill.x + PT && u.x < pill.x + pill.w - PT) continue;
          out[u.key].y = Math.round(u.h <= 1.3 * ROW ? py + (pill.h - u.h) / 2 : py);
        }
      }
      for (const u of r.items) rb = Math.max(rb, out[u.key].y + (out[u.key].h != null ? out[u.key].h : full(u)));
      for (const u of sidesOf(r)) {
        const a = side.get(u);
        let ny = out[a.key].y + (u.y - a.y);
        // a QR starts with the text beside it (SG p.147: its top on the top of its text): it had kept its old place, up to
        // half a row off it (MA9S2, 2026-12-24). One further than three rows away stands beside a part of a long text
        // (in a small container, not onto a figure under it that it was put higher to clear: unit 6 p.33, 2026-12-25)
        const on = (y, f) => Math.min(y + u.h, f.y + f.h) - Math.max(y, f.y);
        const lift = Math.round((u.y - a.y) / G) * G, box = parent.get(u);
        const crowd = u.qr && u.y < a.y && box && box.h < 200 * PT && out[a.key].y + lift >= Y0 - PT && units0.some(f => f.pl && !f.qr && cols(f, u) && on(a.y, f) > PT && on(a.y, f) > on(u.y, f) + 2 * PT);
        if (u.qr && Math.abs(u.y - a.y) <= 3.2 * G) {
          ny = out[a.key].y + (crowd ? lift : 0);
          for (const p of past) if (cols(p.u, u) && u.y >= p.old - PT) ny = Math.max(ny, endRow(p.now) + G);
        } else if (!u.qr) {
          // never over the page's top, the row above in its own columns, nor a QR above it
          if (k === 0) ny = Math.max(ny, start);
          // (a text above it only in the empty part of its box, the figure beside its words: not over it, MA9S2 p.80 and p.133)
          else if (prev.items.some(t => cols(t, u) && (u.y >= prev.y1 - PT || cols(inkOf(t), u)))) ny = Math.max(ny, endRow(textEnd) + G);
          else ny = Math.max(ny, start);
          // two figures beside one text, one above the other: the lower one stays clear of the upper one
          for (const p of past) if (!p.u.qr && under(p, u)) ny = Math.max(ny, p.now + Math.min(G, Math.max(0, u.y - p.old)));
          for (const p of past) if (p.u.qr && cols(p.u, u) && u.y >= p.old - PT) ny = Math.max(ny, endRow(p.now) + G);
        }
        out[u.key] = Object.assign(out[u.key] || {}, { y: Math.round(ny) });
        past.push({ u, now: ny + u.h, old: u.oldB != null ? u.oldB : u.y + u.h });   // oldB: its bottom before it was put under the lesson name
      }
      textEnd = Math.max(textEnd, rb); prev = r;
    });
    return Math.max(textEnd, ...past.map(p => p.now));
  }
  const top = free.filter(o => !parent.has(o));
  if (!top.length) return out;
  const first = Math.min(...top.map(o => o.y));
  // a container touching the top of the page stays there; otherwise the content starts on a grid line
  // the whole slide: the first object goes up to the top of the page (a frame touching the top edge stays there)
  let start = first <= 2 * PT ? first : toTop ? Y0 : Math.max(Y0, snapNear(first));
  if (ceil && first > 2 * PT) start = Math.max(start, snapUp(ceil) + ROW);
  level(top, start, first <= 2 * PT);
  for (const l of lines) {
    const by = free.filter(o => Math.min(o.y + o.h, l.y + l.h) - Math.max(o.y, l.y) > 0);
    if (!by.length) continue;
    const ny = o => out[o.key] && out[o.key].y != null ? out[o.key].y : o.y;
    const nh = o => out[o.key] && out[o.key].h != null ? out[o.key].h : o.h;
    // each end moves with the edge (top or bottom of an object) nearest to it, so a line that ended on a heading still
    // ends on it
    // (only an end that touches an edge — within half a line — moves; an end at the page edge or far from everything stays)
    const endAt = e => { if (e <= 2 * PT) return e; let best = null, bd = G, bt = 0;
      for (const o of free) { const dt = Math.abs(o.y - e), db = Math.abs(o.y + o.h - e);
        if (dt <= bd) { bd = dt; best = o; bt = ny(o) - o.y; } if (db <= bd) { bd = db; best = o; bt = ny(o) + nh(o) - o.y - o.h; } }
      return best ? e + bt : e; };
    const t = endAt(l.y); let b = endAt(l.y + l.h);
    // it never runs into what was under it
    for (const o of free) if (o.y >= l.y + l.h - PT && l.x > o.x && l.x < o.x + o.w) b = Math.min(b, Math.max(t + G, ny(o) - G));
    if (Math.abs(t - l.y) > 0.5 * PT || Math.abs(b - t - l.h) > 0.5 * PT) out[l.key] = { y: Math.round(t), h: Math.round(Math.max(PT, b - t)) };
  }
  for (const [o, h] of riders) { let p = h; while (riders.has(p)) p = riders.get(p); if (out[p.key] && out[p.key].y != null) out[o.key] = { y: Math.round(o.y + out[p.key].y - p.y) }; }
  return out;
}
// ---------- horizontal alignment only ----------
// mode: 'auto' (an object on the right half goes to the right margin, on the left half to the left margin),
// 'right' or 'left' (all to that side). Objects side by side move as one group, so they never overlap.
// Inside a container with an icon, the right margin is the 488.8 guide.
function align(rects0, W, mode, only) {
  // a full-width frame (note, formulas…) that was pushed sideways goes back to its place (the full page width,
  // from the left edge), and everything inside it moves with it, so the frame and its content stay together
  const pre = {};
  const rects = rects0.map(r => Object.assign({}, r));
  const insideR0 = (o, b) => { const cx = o.x + o.w / 2, cy = o.y + o.h / 2; return cx >= b.x && cx <= b.x + b.w && cy >= b.y && cy <= b.y + b.h; };
  for (const b of rects0) {
    if (!b.box || b.fixed || b.w < W * 0.85 || (only && only.length && !only.includes(b.key))) continue;
    const dx = -b.x;
    if (Math.abs(dx) <= 0.3 * PT && Math.abs(b.w - W) <= 0.3 * PT) continue;
    const rb = rects.find(r => r.key === b.key); rb.x = 0; rb.w = W;
    pre[b.key] = { x: 0, w: Math.round(W) };
    if (Math.abs(dx) > 0.3 * PT) for (const o of rects0) {
      if (o === b || o.fixed || (o.box && o.w >= W * 0.85) || !insideR0(o, b)) continue;
      const ro = rects.find(r => r.key === o.key); ro.x = o.x + dx;
      pre[o.key] = { x: Math.round(ro.x) };
    }
  }
  const res = align0(rects, W, mode, only);
  for (const [k, m] of Object.entries(pre)) res[k] = Object.assign({}, m, res[k] || {});
  return res;
}
function align0(rects, W, mode, only) {
  const insideR = (o, b) => { const cx = o.x + o.w / 2, cy = o.y + o.h / 2; return cx >= b.x && cx <= b.x + b.w && cy >= b.y && cy <= b.y + b.h; };
  const boxes = rects.filter(r => r.box && r.w > W * 0.9);
  const L = M, R0 = W - M;
  const rightOf = o => {
    const b = boxes.find(bx => insideR(o, bx));
    if (!b) return R0;
    const icon = rects.some(r => r !== o && r.w < 20 * PT && r.h < 20 * PT && r.x > W - 60 * PT && insideR(r, b));
    return icon ? Math.round(488.8 * PT) : R0;
  };
  // QR codes (small squares at the left margin) stay where they are
  const isQr = r => r.w < 60 * PT && r.h < 60 * PT && r.x < 80 * PT && r.kind !== 'line';
  let items = rects.filter(r => !r.fixed && !(r.box && r.w > W * 0.9) && r.kind !== 'line' && !isQr(r) && !(r.w < 20 * PT && r.h < 20 * PT));
  // a QR in the same band: the left margin is the guide after it (85.98)
  const qrs = rects.filter(r => !r.fixed && isQr(r));
  const leftOf = o => qrs.some(q => Math.min(q.y + q.h, o.y + o.h) - Math.max(q.y, o.y) > 2 * PT) ? Math.round(85.98 * PT) : L;
  if (only && only.length) items = items.filter(r => only.includes(r.key));
  const out = {};
  const cur = new Map(rects.map(r => [r.key, { x: r.x, y: r.y, w: r.w, h: r.h }]));
  const hits = (k, x, skip) => { const a = cur.get(k); for (const [kk, b] of cur) { if (kk === k || skip && skip.has(kk)) continue; const o = rects.find(r => r.key === kk); if (o.fixed || (o.box && o.w > W * 0.9) || (o.kind === 'line' && o.h < 60 * PT) || insideR(rects.find(r => r.key === k), o) && o.box) continue;
      if (x < b.x + b.w - PT && b.x < x + a.w - PT && a.y < b.y + b.h - PT && b.y < a.y + a.h - PT) return true; } return false; };
  // what it already lies on does not hold a QR back (a full-width text box, its words clear of the QR: it stayed 1.4pt off
  // the margin, MA9S2, 2026-12-24)
  const lies = k => { const a = cur.get(k), s = new Set(); for (const [kk, b] of cur) if (kk !== k && a.x < b.x + b.w - PT && b.x < a.x + a.w - PT && a.y < b.y + b.h - PT && b.y < a.y + a.h - PT) s.add(kk); return s; };
  const place = (o, x) => {
    const RR = rightOf(o), LL = leftOf(o);
    // wider than the room between the margins: it stays (it was pushed off the page edge, 2026-12-15)
    if (o.w > RR - LL + 0.5 * PT) return;
    if (o.w > RR - LL) x = o.w > RR - L ? RR - o.w : Math.max(L, RR - o.w); else x = Math.max(LL, Math.min(x, RR - o.w));
    if (Math.abs(x - o.x) <= 0.2 * PT) return;
    if (hits(o.key, x)) return;
    out[o.key] = { x: Math.round(x) }; cur.get(o.key).x = x;
  };
  if (mode === 'auto') {
    // SG 4.4: the content stands on the guide lines of the «Grid» page — each object's edge on the side it is closer to
    // (right for Arabic when equal) goes to the nearest guide line on that side: the margin, or one of the indents
    // (a sub-question, an explanation under its answer, «بصيغة أخرى» under a Q question, p.40–42 and p.108). An edge past
    // the margin comes back to it; an edge far from every line (a column in the middle) stays. Before 2026-12-21 every
    // object went to the margin, and the indents of the guide were lost.
    const GR = SG.guides.right.map(v => v * W / 6858000), GL = SG.guides.left.map(v => v * W / 6858000), TOL = 10 * PT;
    const near = (v, list) => list.reduce((b, g) => Math.abs(g - v) < Math.abs(b - v) ? g : b, list[0]);
    // QR codes: their left edge on the left margin (p.148)
    for (const q of qrs) if (q.pic && (!only || !only.length || only.includes(q.key)) && Math.abs(q.x - L) > 0.2 * PT && !hits(q.key, L, lies(q.key))) { out[q.key] = { x: Math.round(L) }; cur.get(q.key).x = L; }
    // a few passes: an object blocked by one that moves later gets its place in the next pass, so a second press moves nothing (2026-12-15)
    for (let pass = 0; pass < 4; pass++) {
      const n0 = Object.keys(out).length;
      for (const o of items) {
        if (out[o.key]) continue;
        const RR = rightOf(o), LL = leftOf(o), dl = o.x - LL, dr = RR - (o.x + o.w);
        if (dr <= dl) {
          const e = o.x + o.w, gs = GR.filter(g => g <= RR + 0.5 * PT);
          const t = e > RR ? RR : near(e, gs.length ? gs : [RR]);
          if (e > RR || Math.abs(t - e) <= TOL) place(o, t - o.w);
        } else {
          const gs = GL.filter(g => g >= LL - 0.5 * PT);
          const t = o.x < LL ? LL : near(o.x, gs.length ? gs : [LL]);
          if (o.x < LL || Math.abs(t - o.x) <= TOL) place(o, t);
        }
      }
      if (Object.keys(out).length === n0) break;
    }
    return out;
  }
  // right / left: objects side by side move as one group
  const rows = [];
  for (const u of [...items].sort((a, b) => a.y - b.y)) {
    const r = rows.find(rw => rw.items.some(o => Math.min(o.y + o.h, u.y + u.h) - Math.max(o.y, u.y) > Math.min(o.h, u.h) * 0.3));
    if (r) r.items.push(u); else rows.push({ items: [u] });
  }
  for (const r of rows) {
    const s = r.items.sort((a, b) => mode === 'right' ? (b.x + b.w) - (a.x + a.w) : a.x - b.x);
    const RR = Math.min(...s.map(rightOf));
    const LL = Math.max(...s.map(leftOf));
    const d = mode === 'right' ? RR - Math.max(...s.map(o => o.x + o.w)) : LL - Math.min(...s.map(o => o.x));
    // the new places of the row; the row moves only if nothing in it lands on another object, nothing goes past the
    // page edge, and its objects keep clear of each other (rows that overlapped pictures or columns, 2026-12-15)
    const nx = new Map();
    for (const o of s) {
      let x = o.x + d;
      const lo = leftOf(o);
      if (o.w > RR - lo + 0.5 * PT) x = o.x; else x = Math.max(lo, Math.min(x, RR - o.w));
      nx.set(o.key, x);
    }
    const rowKeys = new Set(s.map(o => o.key));
    const clash = s.some(o => { const x = nx.get(o.key);
      if (x < -0.5 * PT || x + o.w > W + 0.5 * PT) return true;
      if (Math.abs(x - o.x) > 0.2 * PT && hits(o.key, x, rowKeys)) return true;
      return s.some(p => p !== o && !(Math.min(o.x + o.w, p.x + p.w) - Math.max(o.x, p.x) > PT) && x < nx.get(p.key) + p.w && nx.get(p.key) < x + o.w && o.y < p.y + p.h - PT && p.y < o.y + o.h - PT); });
    if (clash) continue;
    for (const o of s) { const x = nx.get(o.key); if (Math.abs(x - o.x) > 0.2 * PT) { out[o.key] = { x: Math.round(x) }; cur.get(o.key).x = x; } }
  }
  return out;
}
// ---------- a container around the selected objects ----------
// the selected objects (" #ursel" at the end of their name) get the container behind them: full width, one line
// above and two below the content, the icon on the right and the content kept clear of it. Their text keeps its roles.
const WRAP = { note: 'note', quote: 'quote', formula: 'formula', activity: 'activity', mars: 'mars', other: 'other', cancelled: 'cancelled' };   // «Practice» is the end of the lesson: always its own box under the last object
// the selected pictures (graphs …) give their place to the UULA empty grid, cut to each picture's size
// (SG 4.4 p.69–70: boxes of two rows, lines BFBFBF 0.5pt, running off the edges, the cut centred on the picture)
function gridCutX(id, name, g) {
  const w = Math.max(1, Math.round(g.w)), h = Math.max(1, Math.round(g.h)), step = SG.graphGrid.cell;   // SG 4.4 p.69: boxes of two rows
  const ox = (w / 2) % step, oy = (h / 2) % step;
  let path = '';
  for (let x = ox; x <= w + 1; x += step) { const v = Math.min(w, Math.round(x)); path += '<a:moveTo><a:pt x="' + v + '" y="0"/></a:moveTo><a:lnTo><a:pt x="' + v + '" y="' + h + '"/></a:lnTo>'; }
  for (let y = oy; y <= h + 1; y += step) { const v = Math.min(h, Math.round(y)); path += '<a:moveTo><a:pt x="0" y="' + v + '"/></a:moveTo><a:lnTo><a:pt x="' + w + '" y="' + v + '"/></a:lnTo>'; }
  return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="' + name + '"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(g.x) + '" y="' + Math.round(g.y) + '"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm>'
    + '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="' + w + '" h="' + h + '" fill="none">' + path + '</a:path></a:pathLst></a:custGeom>'
    + '<a:noFill/><a:ln w="' + SG.graphGrid.w + '"><a:solidFill><a:srgbClr val="' + SG.graphGrid.color + '"/></a:solidFill></a:ln></p:spPr></p:sp>';
}
function gridOver(pkg) {
  const doc = parseXml(pkg.files.slide);
  NEXT = maxId(doc) + 1;
  const all = topItems(doc).map(el => { const c = core(el), n = cnvOf(c); return { el, c, name: n ? n.getAttribute('name') || '' : '', g: geomOf(el, pkg) }; });
  const sel = all.filter(t => / #ursel$/.test(t.name));
  for (const t of sel) for (const c of allCores(t.el)) { const n = cnvOf(c); if (n) n.setAttribute('name', (n.getAttribute('name') || '').replace(/ #ursel$/, '')); }
  // a picture, a group (a graph drawn from shapes) or a chart; not a text box or a table
  const pics = sel.filter(t => t.g && t.g.w > 0 && t.g.h > 0 && (t.c.localName === 'pic' || t.el.localName === 'grpSp' || (t.c.localName === 'graphicFrame' && !desc(t.c, 'a', 'tbl').length)));
  // the picture stays, parked aside as the hidden original; the grid is its view (as a hidden graph solution)
  for (const t of pics) {
    const base = (cnvOf(t.c) && cnvOf(t.c).getAttribute('name') || 'Graph').replace(/^UULA:[a-z]+\s*/, '') || 'Graph';
    const sp = frag(doc, gridCutX(NEXT++, 'UULA SolView UULA:graph ' + base + ' #ursel', t.g));
    t.el.parentNode.insertBefore(sp, t.el.nextSibling);
    for (const c of allCores(t.el)) { const n = cnvOf(c); if (n) n.setAttribute('name', 'UULA SolHidden UULA:graph ' + (n.getAttribute('name') || '').replace(/^UULA:[a-z]+\s*/, '')); }
    setGeom(t.el, { x: t.g.x + PARK * pkg.slideW });
  }
  return { xml: serialize(doc), count: pics.length, sel: sel.length };
}
// the letter of an option (ⓐ … or a) …) counts as left-to-right text: in a right-to-left line followed by English it would
// stay on the left. An invisible right-to-left mark (U+200F) after the letter puts it on the right; left-to-right drops it.
function choiceLetterDir(p, rtl) {
  const t = desc(p, 'a', 't').find(x => x.textContent.trim());
  if (!t) return;
  const m = t.textContent.match(/^(\s*(?:[ⓐ-ⓩⒶ-Ⓩ]|\(?[A-Da-d][).]))[‎‏]?/);
  if (!m) return;
  // right-to-left: U+200F keeps the letter on the right; left-to-right: U+200E keeps it on the left, even before Arabic
  t.textContent = m[1] + (rtl ? '‏' : '‎') + t.textContent.slice(m[0].length);
}
// several selected text boxes become multiple-choice options: in one row (each a quarter … of the width) or one under
// the other on the page grid. The order: their letters if they have them, otherwise reading order. Each gets its letter
// (ⓐ ⓑ …) and the choice style; the direction: as chosen, or «auto» (Arabic text or an Arabic question above → right-to-left)
function arrangeChoices(pkg, layout, dirOpt) {
  const W = pkg.slideW, CW = W - 2 * M;
  const doc = parseXml(pkg.files.slide);
  const ctx = { scheme: readTheme(pkg.files), bodySz: 1100 };
  const items = topItems(doc).map((el, i) => { const c = core(el), n = cnvOf(c); return { i, el, c, n, name: n ? n.getAttribute('name') || '' : '', g: geomOf(el, pkg) || { x: 0, y: 0, w: 0, h: 0 }, kind: c.localName === 'sp' && kid(c, 'txBody', 'p') ? 'text' : c.localName, text: textOf(c).trim() }; });
  const sel = items.filter(t => / #ursel$/.test(t.name) && t.kind === 'text');
  if (sel.length < 2) return { count: 0 };
  const L = 'ⓐⓑⓒⓓⓔⓕⓖⓗ';
  const letterOf = t => { const m = t.text.match(/^\s*([ⓐ-ⓩ])/); return m ? L.indexOf(m[1]) : -1; };
  let dir = dirOpt || 'auto';
  if (dir === 'auto') {
    if (sel.some(t => AR.test(t.text.replace(/[ⓐ-ⓩ]/g, '')))) dir = 'rtl';
    else {
      const top = Math.min(...sel.map(t => t.g.y));
      const above = items.filter(o => !sel.includes(o) && o.kind === 'text' && o.text && o.g.y + o.g.h <= top + 2 * PT).sort((a, b) => (b.g.y + b.g.h) - (a.g.y + a.g.h))[0];
      dir = above ? (AR.test(above.text) ? 'rtl' : 'ltr') : 'rtl';
    }
  }
  const rtl = dir === 'rtl';
  // the order
  const known = sel.every(t => letterOf(t) >= 0);
  // reading order: boxes that overlap in height are one line (a taller fraction starts a little higher than the
  // options beside it), lines from top to bottom, and in a line from right to left (rtl) or left to right (ltr)
  let order;
  if (known) order = [...sel].sort((a, b) => letterOf(a) - letterOf(b));
  else {
    const lines = [];
    for (const t of [...sel].sort((a, b) => (a.g.y + a.g.h / 2) - (b.g.y + b.g.h / 2))) {
      const ln = lines.find(l => l.some(o => Math.min(o.g.y + o.g.h, t.g.y + t.g.h) - Math.max(o.g.y, t.g.y) > Math.min(o.g.h, t.g.h) * 0.3));
      if (ln) ln.push(t); else lines.push([t]);
    }
    order = lines.flatMap(l => l.sort((a, b) => rtl ? b.g.x - a.g.x : a.g.x - b.g.x));
  }
  // each gets its letter and the choice look
  order.forEach((t, k) => {
    // the letter: in front of the first text; a box with only an equation gets a small run before the equation
    // (outside it: the equation itself is not touched), in the equation shape and in its plain-text copy alike
    for (const c of allCores(t.el)) {
      const ps = kids(kid(c, 'txBody', 'p'), 'p', 'a');
      const p0 = ps.find(p => textOf(p).trim()) || ps[0];
      if (!p0) continue;
      const first = [...p0.children].find(x => x.localName !== 'pPr');
      const tt = first && first.localName === 'r' ? kid(first, 't', 'a') : null;
      if (tt) { tt.textContent = L[k] + ' ' + tt.textContent.replace(/^\s*[ⓐ-ⓩ]‏?\s*/, ''); continue; }
      const r = frag(doc, '<a:r><a:rPr lang="en-US" sz="1100" dirty="0"/><a:t>' + L[k] + ' </a:t></a:r>');
      p0.insertBefore(r, first || null);
    }
    t.text = textOf(t.c).trim();
    ctx.choiceDir = dir;
    styleText(t, ctx, pkg, 'choice');
    plainShape(t.c); setBody(t.c, {});
    for (const c of allCores(t.el)) if (c !== t.c) for (const p of kids(kid(c, 'txBody', 'p'), 'p', 'a')) {
      let pPr = kid(p, 'pPr', 'a'); if (!pPr) { pPr = mk(doc, 'a', 'pPr'); p.insertBefore(pPr, p.firstChild); }
      pPr.setAttribute('algn', dir === 'rtl' ? 'r' : 'l'); pPr.setAttribute('rtl', dir === 'rtl' ? '1' : '0'); choiceLetterDir(p, dir === 'rtl');
    }
  });
  ctx.choiceDir = null;
  const y0 = snapUp(Math.min(...sel.map(t => t.g.y)));
  if (layout === 'row') {
    const w = Math.round(CW / order.length);
    order.forEach((t, k) => setGeom(t.el, { x: rtl ? M + CW - (k + 1) * w : M + k * w, y: y0, w, h: ROW }));
  } else {
    // all the boxes the same width: the widest text and a little more; on the right edge (rtl) or the left edge (ltr)
    const fit = t => { const full = estimateText(t.c, CW); let lo = 20 * PT, hi = CW; for (let n = 0; n < 14; n++) { const mid = (lo + hi) / 2; if (estimateText(t.c, mid) <= full + PT) hi = mid; else lo = mid; } return hi; };
    const w = Math.min(CW, Math.round(Math.max(...order.map(fit)) + 8 * PT));
    order.forEach((t, k) => {
      for (const c of allCores(t.el)) { const bp = kid(kid(c, 'txBody', 'p'), 'bodyPr', 'a'); if (bp) bp.setAttribute('wrap', 'square'); }
      setGeom(t.el, { x: rtl ? M + CW - w : M, y: y0 + k * ROW, w, h: ROW });
    });
  }
  return { xml: serialize(doc), count: order.length, dir };
}
// the selected multiple-choice options turned to the other direction: every paragraph right-to-left (algn r) or
// left-to-right (algn l), and options standing side by side swap places so ⓐ is on the right (rtl) or the left (ltr)
function flipChoices(pkg, dir) {
  const doc = parseXml(pkg.files.slide);
  const items = topItems(doc).map(el => { const c = core(el), n = cnvOf(c); return { el, c, n, name: n ? n.getAttribute('name') || '' : '', g: geomOf(el, pkg), text: textOf(c).trim() }; });
  const sel = items.filter(t => / #ursel$/.test(t.name));
  // the selected ones keep their mark: the pane selects them again afterwards (to turn them again at once)
  const texts = sel.filter(t => t.c.localName === 'sp' && kid(t.c, 'txBody', 'p'));
  const rtl = dir === 'rtl';
  for (const t of texts) for (const c of allCores(t.el)) for (const p of kids(kid(c, 'txBody', 'p'), 'p', 'a')) {
    let pPr = kid(p, 'pPr', 'a'); if (!pPr) { pPr = mk(doc, 'a', 'pPr'); p.insertBefore(pPr, p.firstChild); }
    pPr.setAttribute('algn', rtl ? 'r' : 'l'); pPr.setAttribute('rtl', rtl ? '1' : '0');
    choiceLetterDir(p, rtl);
  }
  // side by side (the same line): the places are kept, the order of the options turns
  const letter = t => { const m = t.text.match(/[ⓐ-ⓩⒶ-Ⓩ]|^\(?([A-Da-dأبجد])[).]/); if (!m) return null; const ch = m[1] || m[0]; return 'ⓐⓑⓒⓓⒶⒷⒸⒹabcdABCDأبجد'.indexOf(ch) % 4; };
  const rows = [];
  for (const t of texts.filter(t => t.g)) { const r = rows.find(r => Math.abs(r[0].g.y - t.g.y) < 4 * PT); if (r) r.push(t); else rows.push([t]); }
  let moved = 0;
  for (const r of rows.filter(r => r.length > 1)) {
    const slots = r.map(t => t.g.x).sort((a, b) => a - b);
    const known = r.every(t => letter(t) != null);
    const order = known ? [...r].sort((a, b) => letter(a) - letter(b)) : [...r].sort((a, b) => b.g.x - a.g.x);
    (rtl ? [...slots].reverse() : slots).forEach((x, k) => { const t = order[k]; if (t.g.x !== x) { setGeom(t.el, { x }); moved++; } });
  }
  return { xml: serialize(doc), count: texts.length, moved };
}
function wrapBox(pkg, type) {
  const W = pkg.slideW, H = pkg.slideH;
  const doc = parseXml(pkg.files.slide);
  const rels = makeRels(pkg);
  NEXT = maxId(doc) + 1;
  const spTree = spTreeOf(doc);
  const all = topItems(doc).map((el, i) => { const c = core(el), n = cnvOf(c); return { i, el, c, name: n ? n.getAttribute('name') || '' : '', g: geomOf(el, pkg) || { x: 0, y: 0, w: 0, h: 0 } }; });
  let sel = all.filter(t => / #ursel$/.test(t.name));
  if (!sel.length) throw new Error('nosel');
  for (const t of sel) for (const c of allCores(t.el)) { const n = cnvOf(c); if (n) n.setAttribute('name', (n.getAttribute('name') || '').replace(/ #ursel$/, '')); }
  // the old frames of what is selected go: a frame (with its icon and line) whose content is all in the selection
  const deco = t => /^UULA .*(Container|Icon|Container Line)( #ur\d+)?( #ursel)?$/.test(t.name);
  const inside = (a, b) => { const cx = a.g.x + a.g.w / 2, cy = a.g.y + a.g.h / 2; return cx >= b.g.x && cx <= b.g.x + b.g.w && cy >= b.g.y && cy <= b.g.y + b.g.h; };
  const content = sel.filter(t => !deco(t));
  if (content.length) {
    const gone = new Set(sel.filter(deco));
    for (const card of all.filter(t => / Container( #ur\d+)?$/.test(t.name.replace(/ #ursel$/, '')))) {
      const held = all.filter(o => o !== card && !deco(o) && inside(o, card));
      if (held.length && held.every(o => content.includes(o))) {
        gone.add(card);
        for (const d of all) if (d !== card && deco(d) && !/ Container( #ur\d+)?$/.test(d.name) && inside(d, card)) gone.add(d);
      }
    }
    for (const t of gone) if (t.el.parentNode) t.el.parentNode.removeChild(t.el);
    sel = content;
  }
  // «بصيغة أخرى» around texts (SG 4.4 p.42): their words become one small box of its own, as wide as its text
  if (type === 'other' && sel.every(t => t.c.localName === 'sp' && kid(t.c, 'txBody', 'p'))) {
    sel.sort((a, b) => a.g.y - b.g.y || b.g.x - a.g.x);
    const y = sel[0].g.y, text = sel.map(t => textOf(t.c).trim()).filter(Boolean).join(' ');
    const above = all.filter(o => !sel.includes(o) && o.c.localName === 'sp' && textOf(o.c).trim() && o.g.y + o.g.h <= y + 2 * PT && o.g.y + o.g.h >= y - 3 * ROW)
      .sort((a, b) => (b.g.y + b.g.h) - (a.g.y + a.g.h))[0];
    const right = above ? otherFormRight(above, W) : W - M;
    const of = otherFormX(text, right, y, right - M);
    const box = frag(doc, of.box), star = frag(doc, picX('UULA Other Form Icon', rels.image('star'), of.starX, of.starY, SG.otherForm.star.w, SG.otherForm.star.h));
    spTree.insertBefore(box, sel[0].el); spTree.insertBefore(star, box.nextSibling);
    for (const t of sel) if (t.el.parentNode) t.el.parentNode.removeChild(t.el);
    for (const d of all) if (/^UULA Other Form Icon/.test(d.name) && d.el.parentNode && sel.some(t => inside(d, t))) d.el.parentNode.removeChild(d.el);
    markNames(doc);
    const order = topItems(doc);
    return { xml: serialize(doc), rels, W, H, small: true, minH: 0, otherForm: { right, h: of.h }, sel: [order.indexOf(box)], box: null, icon: order.indexOf(star), line: null };
  }
  const B = type === 'cancelled' ? { name: 'Cancelled', frame: 'FFC000' } : type === 'practice' ? { name: 'Practice', grad: true } : BOX[type];
  let x0 = Math.min(...sel.map(t => t.g.x)), x1 = Math.max(...sel.map(t => t.g.x + t.g.w));
  const y0 = Math.min(...sel.map(t => t.g.y)), y1 = Math.max(...sel.map(t => t.g.y + t.g.h));
  const small = type === 'other';
  if (type === 'cancelled') return cancelledOver(doc, rels, all, sel, y0, y1, W, H);
  // something beside the selection (a graph …): the container covers only the selection's side
  const others = all.filter(t => !sel.includes(t) && t.g.w && !/^UULA (Footer|Watermark)|^CustomPageNumber_/.test(t.name) && !(t.g.w > W * 0.85 && t.g.h > H * 0.6));
  const besideL = others.some(o => Math.min(o.g.y + o.g.h, y1) - Math.max(o.g.y, y0) > 4 * PT && o.g.x + o.g.w <= x0 + 2 * PT);
  const besideR = others.some(o => Math.min(o.g.y + o.g.h, y1) - Math.max(o.g.y, y0) > 4 * PT && o.g.x >= x1 - 2 * PT);
  // content clear of the icon and inside the page margins
  const right = B.icon && !small && !besideR ? Math.round(488.8 * PT) : besideR ? x1 : W - M;
  for (const t of sel) {
    let x = t.g.x, w = t.g.w;
    if (x + w > right) { if (w > right - M) { w = right - M; x = M; } else x = right - w; }
    if (x < M && !small && !besideL) { x = M; if (x + w > right) w = right - M; }
    if (x !== t.g.x || w !== t.g.w) { setGeom(t.el, { x, w: w !== t.g.w ? w : null }); t.g = Object.assign({}, t.g, { x, w }); }
    if (t.c.localName === 'pic') stylePic({ el: t.el, c: t.c, kind: 'pic' }, true);    // no frame inside a container
  }
  const top = small ? y0 - 4 * PT : y0 - ROW, h = small ? (y1 - y0) + 8 * PT : (y1 - y0) + 3 * ROW;
  let box;
  if (B.grad) box = frag(doc, gradBoxX(B.name, top, Math.max(h, 68 * PT), W));
  else if (B.frame) box = frag(doc, '<p:sp><p:nvSpPr><p:cNvPr id="' + nid() + '" name="UULA Cancelled Container"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="' + Math.round(top) + '"/><a:ext cx="' + W + '" cy="' + Math.round(h) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="FFC000"/></a:solidFill></a:ln></p:spPr><p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="ar-KW" dirty="0"/></a:p></p:txBody></p:sp>');
  else box = frag(doc, boxX(B.name, top, h, B.fill, W));
  if (small) setGeom(box, { x: x0 - 6 * PT, w: (x1 - x0) + 30 * PT });
  else if (besideL || besideR) {
    const bx = besideL ? x0 - 10 * PT : 0, br = besideR ? x1 + 10 * PT : W;
    setGeom(box, { x: bx, w: br - bx });
  }
  const first = sel.reduce((a, b) => (a.i < b.i ? a : b));
  spTree.insertBefore(box, first.el);
  let icon = null, line = null;
  if (B.icon) {
    const bulb = B.icon === 'bulb';
    icon = frag(doc, picX('UULA ' + B.name + ' Icon', rels.image(B.icon), small ? x1 + 6 * PT : besideR ? x1 - 16 * PT : iconL(B.icon, W), small ? top + 2 * PT : top + ROW - 2 * PT, iconW(B.icon), iconH(B.icon)));
    spTree.appendChild(icon);
  }
  // the green line at the frame's right side: beside something on the right, inside the narrowed frame (Design test
  // 2026-12-22: it stayed at the page's side, far from the frame, and pushed what was beside the frame down)
  if (B.line && (y1 - y0) >= SG.box.quote.lineMinLines * 169277 * 0.85) { line = frag(doc, lineX(besideR ? x1 + 4 * PT : iconL(B.icon, W) + SG.box.line.dx, y0 + SG.box.line.top, Math.max(ROW, (y1 - y0) - SG.box.line.top - SG.box.line.endUp), B.line)); spTree.appendChild(line); }
  markNames(doc);
  const order = topItems(doc);
  return { xml: serialize(doc), rels, W, H, small, minH: B.grad ? 68 * PT : 0,
    sel: sel.map(t => order.indexOf(t.el)), box: order.indexOf(box), icon: icon ? order.indexOf(icon) : null, line: line ? order.indexOf(line) : null };
}
// «معلّق» over the selection (SG 4.4 p.141–143, measured on the guide's drawings; Zaher's team 2026-12-23): the full
// width of the page, on top of the content (which shows faded under it), exactly as tall as the content: from the top
// of the question to the end of its answer, no empty row above or below (p.141). A container just above (the usual 3
// rows over the question) → the box starts one guide row under it (p.142: frame end 57.57 rows, box 58.52, question
// 60.47); the same under it. Content that starts the page → from the page edge (p.142). The content does not move.
function cancelledBounds(all, sel, y0, y1) {
  const pad = SG.cancelled.padRows * G, near = SG.cancelled.nearRows * G;
  let top = y0 - pad, bottom = y1 + pad;
  const boxes = all.filter(t => !sel.includes(t) && / Container( #ur\d+)?$/.test(t.name) && !/^UULA Cancelled/.test(t.name) && t.g && t.g.w);
  for (const b of boxes) {
    const bb = b.g.y + b.g.h;
    if (bb <= y0 + 2 * PT && bb >= y0 - near) top = Math.min(top, bb + G);              // a container just above
    if (b.g.y >= y1 - 2 * PT && b.g.y <= y1 + near) bottom = Math.max(bottom, b.g.y - G); // a container just under
  }
  if (y0 <= Y0 + G && !boxes.some(b => b.g.y + b.g.h <= y0 + 2 * PT)) top = 0;          // the page starts with it
  return { top, bottom: Math.max(bottom, top + G) };
}
function cancelledOver(doc, rels, all, sel, y0, y1, W, H) {
  const spTree = spTreeOf(doc);
  let { top, bottom } = cancelledBounds(all, sel, y0, y1);
  // p.143: everything on the page is cancelled (nothing but the footer, the page number or the background is left)
  const F = SG.cancelled.fullPage;
  const rest = all.filter(t => !sel.includes(t) && t.g && t.g.w && !/^UULA (Footer|Watermark)|^CustomPageNumber_|^UULA Cancelled/.test(t.name || '') && !(t.g.w > W * 0.85 && t.g.h > H * 0.6) && t.g.y < H - SG.grid.footer);
  if (sel.length && !rest.length) { top = F.top; bottom = H - Math.round(F.gapBottom * H / 9601200); }
  const c = cancelledX(0, top, W, bottom - top);
  const box = frag(doc, c.box), icon = frag(doc, picX('UULA Cancelled Icon', rels.image('warn'), c.icon.x, c.icon.y, c.icon.w, c.icon.h));
  spTree.appendChild(box); spTree.appendChild(icon);
  markNames(doc);
  const order = topItems(doc);
  return { xml: serialize(doc), rels, W, H, small: false, minH: 0, cancelled: { top0: top === 0, padTop: y0 - top, padBot: bottom - y1, full: !rest.length ? bottom : null },
    sel: sel.map(t => order.indexOf(t.el)), box: order.indexOf(box), icon: order.indexOf(icon), line: null };
}
// ---------- hide / show the solutions ----------
// Hidden originals keep everything: each object holding a solution gets hidden="1" and the name prefix
// "UULA SolHidden "; when only part of it is a solution, a student copy ("UULA SolView …") is put after it:
// answers made invisible (space kept), blue chosen answers back to black, filled circles emptied,
// a solution graph replaced by the same picture with the drawing removed (empty grid, made by the pane).
const DRAW = /ارسم|ارسمي|مثّل|مثل\s|مثلي|مث[ّ]?ل بياني|التمثيل البياني|بيان الدالة|منحنى الدالة/;
const NEG = c => { const p = c.codePointAt(0);
  if (p >= 0x2776 && p <= 0x277F) return String.fromCodePoint(0x2460 + p - 0x2776);
  if (p >= 0x24EB && p <= 0x24F4) return String.fromCodePoint(0x246A + p - 0x24EB);
  if (p >= 0x1F150 && p <= 0x1F169) return String.fromCodePoint(0x24B6 + p - 0x1F150);
  return c; };
const hasSolutions = xml => /name="UULA SolHidden /.test(xml);
// what would be hidden on this slide; pics that need an empty-grid image are listed with their media path
// blue text inside a table is a solution, in any cell (header and labels too): only the black text stays
function tableBlueRuns(tbl) {
  const out = [];
  for (const tc of desc(tbl, 'a', 'tc')) {
    for (const r of desc(tc, 'a', 'rPr')) {
      const c = desc(r, 'a', 'srgbClr')[0], v = c ? (c.getAttribute('val') || '') : '';
      if (/^[0-9A-F]{6}$/i.test(v) && isBlue(rgb(v.toUpperCase()))) out.push(r);
    }
  }
  return out;
}

// small circles filled in blue (a chosen answer: ⓐ ⓑ … coloured in), on their own, with their letter, or inside a group
function blueDots(el, ctx) {
  const out = [];
  for (const sp of [el, ...el.getElementsByTagName('*')].filter(n => n.localName === 'sp')) {
    const pg = desc(sp, 'a', 'prstGeom')[0];
    if (!pg || !/ellipse|flowChartConnector/.test(pg.getAttribute('prst') || '')) continue;
    const spPr = kid(sp, 'spPr', 'p'), ext = spPr && desc(spPr, 'a', 'ext')[0];
    if (!ext || +ext.getAttribute('cx') > 40 * PT || +ext.getAttribute('cy') > 40 * PT) continue;
    const c = colorOf(kid(spPr, 'solidFill', 'a'), ctx);
    if (c && isBlue(rgb(c))) out.push(sp);
  }
  return out;
}

function findSolutions(pkg) {
  const W = pkg.slideW, H = pkg.slideH;
  const doc = parseXml(pkg.files.slide);
  const ctx = { scheme: readTheme(pkg.files), bodySz: 1100 };
  const items = analyze(doc, pkg, ctx);
  headerRoles(items, pkg);
  const rels = parseXml(pkg.files.rels);
  const relT = id => { const r = desc(rels, 'rel', 'Relationship').find(x => x.getAttribute('Id') === id); return r ? r.getAttribute('Target') : null; };
  const texts = items.filter(t => t.kind === 'text' && !t.drop);
  const found = [];
  for (const t of items) {
    if (t.drop || /^UULA (SolHidden|SolView)/.test(t.name)) continue;
    const pin = PIN.exec(t.name);
    if (pin && pin[1] === 'given') continue;                                   // part of the question: never touched
    if (pin && pin[1] === 'correct') { found.push({ i: t.i, how: 'copy', correct: true }); continue; }
    // marked by hand as a graph solution: on hiding, the empty graph grid of the same size takes its place
    if (pin && pin[1] === 'graph') { found.push({ i: t.i, how: 'grid', pinned: true, w: t.g.w / PT, h: t.g.h / PT }); continue; }
    // marked as a solution: hidden whole (a drawing of a triangle … gets no grid)
    if (pin && pin[1] === 'answer') {
      found.push({ i: t.i, how: 'hide' }); continue;
    }
    if (blueDots(t.el, ctx).length) { found.push({ i: t.i, how: 'copy', dots: true }); continue; }
    if (t.kind === 'text') {
      if (['lesson', 'chapter'].includes(t.role) || t.fill) continue;
      const roles = paraRoles(t, ctx, pkg).filter(r => r.text);
      if (!roles.length) continue;
      const choiceLike = r => r.role === 'choice' || /[①-⓿❶-➓]/.test(bulletChar(r.p) || '') || (t.g.w < W * 0.45 && r.text.length < 60);
      const ans = roles.filter(r => r.role === 'answer');
      const blueChoice = roles.filter(r => r.role !== 'answer' && choiceLike(r) && desc(r.p, 'a', 'rPr').some(pr => { const c = colorOf(kid(pr, 'solidFill', 'a'), ctx); return c && isBlue(rgb(c)); }));
      const neg = /[❶-❿⓫-⓴]|\uD83C[\uDD50-\uDD69]/.test(t.text);
      // answers written inside the question's line (marked from Word: bmk="UULA:answer" / "UULA:correct")
      if (desc(t.c, 'a', 'rPr').some(pr => /^UULA:(answer|correct)$/.test(pr.getAttribute('bmk') || ''))) { found.push({ i: t.i, how: 'copy' }); continue; }
      // a box written all in blue (text and equations) is a solution, wherever it stands
      const runs = [...desc(t.c, 'a', 'r'), ...desc(t.c, 'm', 'r')].filter(r => /\S/.test(desc(r, 'a', 't').concat(desc(r, 'm', 't')).map(x => x.textContent).join('')));
      const blueRun = r => { const pr = kid(r, 'rPr', 'a'); const c = pr && colorOf(kid(pr, 'solidFill', 'a'), ctx); return !!c && isBlue(rgb(c)); };
      const realChoice = roles.some(r => r.role === 'choice' || /[①-⓿❶-➓]/.test(bulletChar(r.p) || '')) || (roles.length === 1 && roles[0].text.length < 25);
      if (runs.length && runs.every(blueRun) && !realChoice) { found.push({ i: t.i, how: 'hide' }); continue; }
      if (ans.length === roles.length && !blueChoice.length) found.push({ i: t.i, how: 'hide' });
      else if (ans.length || blueChoice.length || neg) found.push({ i: t.i, how: 'copy' });
      continue;
    }
    if (t.kind === 'table') {
      if (desc(t.c, 'a', 'tc').some(tc => /^(الحل|الإجابة|الاجابة)$/.test(textOf(tc).trim()))
        || desc(t.c, 'a', 'rPr').some(pr => /^UULA:(answer|correct)$/.test(pr.getAttribute('bmk') || ''))
        || tableBlueRuns(t.c).length) found.push({ i: t.i, how: 'copy' });
      continue;
    }
    if (t.kind === 'shape' && /ellipse|flowChartConnector/.test((desc(t.c, 'a', 'prstGeom')[0] || { getAttribute: () => '' }).getAttribute('prst')) && t.g.w < 34 * PT && t.g.h < 34 * PT && t.fill && lum(t.fill) < 250) { found.push({ i: t.i, how: 'copy' }); continue; }
    if (t.kind === 'pic' && t.g.w > 80 * PT && t.g.h > 70 * PT) {
      // a graph that answers a "draw" question: the nearest questions above it or beside it
      const near = texts.filter(x => x.g.y < t.g.y + t.g.h && x.g.y > t.g.y - 260 * PT).sort((a, b) => Math.abs(a.g.y - t.g.y) - Math.abs(b.g.y - t.g.y)).slice(0, 6);
      const qs = near.filter(x => DRAW.test(x.text));
      const above = texts.filter(x => x.g.y + x.g.h <= t.g.y + 4 * PT && DRAW.test(x.text) && QHEAD.test(x.text.replace(/ـ/g, '')));
      // the question shows the drawing ("المرسوم", "المجاور", "في الشكل") → the graph belongs to the question
      const given = near.some(x => /المرسوم|المرسومة|المجاور|الشكل التالي|في الشكل|من الشكل|الرسم المجاور|التمثيل المجاور/.test(x.text));
      // answers written beside the graph (blue text in the same band) → the graph is part of the solution
      const besideAns = texts.some(x => Math.min(x.g.y + x.g.h, t.g.y + t.g.h) - Math.max(x.g.y, t.g.y) > 10 * PT
        && (x.g.x >= t.g.x + t.g.w - 4 * PT || x.g.x + x.g.w <= t.g.x + 4 * PT)
        && paraRoles(x, ctx, pkg).some(r => r.text && r.role === 'answer'));
      if (!given && (qs.length || above.length || besideAns)) {
        const blip = desc(t.c, 'a', 'blip')[0], rid = blip && blip.getAttributeNS(NS.r, 'embed');
        const target = rid && relT(rid);
        // graphs are marked by hand («حل بياني»): an unmarked picture is never swapped for a grid
        void target;
      }
    }
  }
  // a letter written in white over a filled circle (the circle is a separate shape): it turns black with it
  for (const f of found.slice()) {
    const sh = items.find(x => x.i === f.i);
    if (!sh || sh.kind !== 'shape') continue;
    for (const t of texts) {
      if (found.some(x => x.i === t.i)) continue;
      const cx = t.g.x + t.g.w / 2, cy = t.g.y + t.g.h / 2;
      if (cx < sh.g.x || cx > sh.g.x + sh.g.w || cy < sh.g.y || cy > sh.g.y + sh.g.h) continue;
      const light = desc(t.c, 'a', 'rPr').some(pr => { const c = colorOf(kid(pr, 'solidFill', 'a'), ctx); return c && lum(c) > 230; });
      if (light) found.push({ i: t.i, how: 'copy', correct: true });
    }
  }
  // several objects marked «حل بياني» together (one tag " #g-…" at the end of their names): one grid over all of them
  const byTag = {};
  for (const f of found) {
    if (f.how !== 'grid' || !f.pinned) continue;
    const t = items.find(x => x.i === f.i), m = t && / #g-(\w+)$/.exec(t.name);
    if (m) (byTag[m[1]] = byTag[m[1]] || []).push({ f, t });
  }
  for (const list of Object.values(byTag)) {
    if (list.length < 2) continue;
    const x0 = Math.min(...list.map(a => a.t.g.x)), y0 = Math.min(...list.map(a => a.t.g.y));
    const x1 = Math.max(...list.map(a => a.t.g.x + a.t.g.w)), y1 = Math.max(...list.map(a => a.t.g.y + a.t.g.h));
    const head = list[0].f;
    head.box = { x: x0, y: y0, w: x1 - x0, h: y1 - y0 }; head.w = (x1 - x0) / PT; head.h = (y1 - y0) / PT;
    for (const a of list.slice(1)) { a.f.how = 'hide'; a.f.pinned = true; }
  }
  return found;
}
// empty writing lines in the place of a hidden solution box (one group, removed again by showSolutions)
// g: the box; ys (optional): the y of each line, else one under every text line of the box
let LINES_LTR = false, LINES_WHOLE = false;   // LINES_WHOLE: p.156 whole lines, margin to margin   // the booklet is English (the subject switch): lines from 665638 to the right margin
function writingLines(doc, g, ys) {
  // SG 4.4 p.154–166: from the left margin to 452.2pt across at most (where a Q text starts), BFBFBF 0.5pt
  const top = Math.round(g.y);
  if (!ys) { const n = Math.max(1, Math.round((g.h - 7.2 * PT) / ROW)); ys = []; for (let k = 1; k <= n; k++) ys.push(top + Math.round(3.6 * PT) + k * ROW); }
  if (!ys.length) return null;
  // p.155: beside a QR box the lines are 14.2 cm long, so they end before the QR
  const besideQR = topItems(doc).some(el => {
    const c = core(el), n = cnvOf(c); if (!n || c.localName !== 'pic' || !/QR/i.test(n.getAttribute('name') || '')) return false;
    const q = geomFromXfrm(xfrmOf(c)); return q && q.y < ys[ys.length - 1] && q.y + q.h > ys[0];
  });
  const L = SG.lines;
  let x, w;
  if (LINES_WHOLE && !besideQR) { x = M; w = L.wWhole; }                                      // whole lines (p.156)
  else if (LINES_LTR) { x = L.en.x; w = besideQR ? L.wBesideQR : L.wFull; }                       // English (p.160)
  else if (besideQR) { x = L.xBesideQR; w = L.wBesideQR; }                                   // after the QR (p.155)
  else { x = Math.round(Math.max(M, g.x)); w = Math.round(Math.max(ROW, Math.min(g.x + g.w, M + L.wFull) - x)); }
  const y0 = ys[0], hh = Math.max(1, ys[ys.length - 1] - y0);
  let lines = '';
  ys.forEach((y, k) => {
    lines += '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="' + (NEXT++) + '" name="UULA SolLine ' + (k + 1) + '"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>'
      + '<p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
      + '<a:ln w="' + SG.lines.w + '"><a:solidFill><a:srgbClr val="' + SG.lines.color + '"/></a:solidFill></a:ln></p:spPr></p:cxnSp>';
  });
  return frag(doc, '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="' + (NEXT++) + '" name="UULA SolView Lines"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    + '<p:grpSpPr><a:xfrm><a:off x="' + x + '" y="' + y0 + '"/><a:ext cx="' + w + '" cy="' + hh + '"/><a:chOff x="' + x + '" y="' + y0 + '"/><a:chExt cx="' + w + '" cy="' + hh + '"/></a:xfrm></p:grpSpPr>'
    + lines + '</p:grpSp>');
}
let MEASURE = null;
function paraLines(p, boxW) {
  const sz = (runSz(p) || 1100) / 100;                      // pt
  const room = Math.max(20, boxW / PT - 14.4);
  // the paragraph's lines: a line break (Shift+Enter) starts a new one, long text wraps
  const segs = [''];
  for (const c of p.children) {
    if (c.localName === 'br') segs.push('');
    else if (c.localName !== 'pPr' && c.localName !== 'endParaRPr') segs[segs.length - 1] += [...c.getElementsByTagNameNS(NS.a, 't'), ...c.getElementsByTagNameNS(NS.m, 't')].map(t => t.textContent).join('');
  }
  let n = 0;
  for (const txt of segs) {
    let wd = txt.trim().length * sz * 0.5;
    try {
      if (!MEASURE) MEASURE = document.createElement('canvas').getContext('2d');
      MEASURE.font = sz + 'px "UULA Sans", Arial, sans-serif'; wd = MEASURE.measureText(txt.trim()).width;
    } catch (e) {}
    n += Math.max(1, Math.ceil(wd / room));
  }
  return Math.max(1, n);
}
function hideSolutions(pkg, grids, opts) {
  grids = grids || {}; opts = opts || {};
  LINES_LTR = !!opts.ltr; LINES_WHOLE = !!opts.whole;
  const W = pkg.slideW;
  const doc = parseXml(pkg.files.slide);
  const ctx = { scheme: readTheme(pkg.files), bodySz: 1100 };
  const items = analyze(doc, pkg, ctx);
  const rels = makeRels(pkg);
  NEXT = maxId(doc) + 1;
  const list = findSolutions(pkg);
  let n = 0;
  for (const f of list) {
    const t = items.find(x => x.i === f.i); if (!t) continue;
    if (f.how === 'grid' && !grids[f.i]) { if (!f.pinned) continue; f.how = 'hide'; }   // no grid picture: hide it (marked) or leave it
    n++;
    let view = f.how === 'hide' ? null : t.el.cloneNode(true);
    // a graph that is not a picture (drawn shapes, a chart): its view is a new picture of the grid at its place and size
    if (f.how === 'grid' && (t.kind !== 'pic' || f.box)) {
      const id = rels.image('grid' + f.i + '_' + Date.now().toString(36), grids[f.i]);
      const g = f.box || t.g;
      view = frag(doc, picX(t.name.replace(/^UULA:[a-z]+\s*/, '').replace(/ #g-\w+$/, '') || 'Graph', id, g.x, g.y, g.w, g.h));
      f.drawnView = true;
    }
    for (const c of allCores(t.el)) { const nv = cnvOf(c); if (nv) { nv.setAttribute('hidden', '1'); nv.setAttribute('name', 'UULA SolHidden ' + (nv.getAttribute('name') || '')); } }
    // the original also waits off the slide (PowerPoint does not always keep "hidden" on shapes with equations)
    setGeom(t.el, { x: t.g.x + PARK * W });
    // p.119 (Physics): a problem's solution (equations, the givens / law / substitution colours) goes without lines;
    // the written answers get their lines
    const problem = opts.problemsNoLines && (desc(t.c, 'm', 'oMath').length > 0
      || desc(t.c, 'a', 'srgbClr').some(c => /^(FE00FE|00B050)$/i.test(c.getAttribute('val') || '')));
    if (!view && opts.lines && t.kind === 'text' && !problem) {
      // one line under every text line: counted from the text itself (the box can be shorter than its text)
      const ps = kids(kid(t.c, 'txBody', 'p'), 'p', 'a');
      let n = 0; for (const p of ps) n += paraLines(p, t.g.w);
      while (ps.length && n > 1 && !paraText(ps[ps.length - 1]).trim()) { n--; ps.pop(); }   // empty paragraphs at the end
      n = Math.max(n, Math.round((t.g.h - 7.2 * PT) / ROW), 1);
      const top = Math.round(t.g.y) + Math.round(3.6 * PT), ys = [];
      for (let k = 1; k <= n; k++) ys.push(top + k * ROW);
      const lg = writingLines(doc, t.g, ys); if (lg) t.el.parentNode.insertBefore(lg, t.el.nextSibling);
    }
    if (!view) continue;
    for (const c of allCores(view)) { const nv = cnvOf(c); if (nv) { nv.setAttribute('id', String(NEXT++)); nv.setAttribute('name', 'UULA SolView ' + (nv.getAttribute('name') || '')); nv.removeAttribute('hidden'); } }
    const vt = { c: core(view), el: view, text: t.text, g: t.g, box: null, ph: null };
    // a correct choice grouped with its filled circle: the student's copy is the box alone (out of the group), its
    // letter black again; «Show solutions» brings the group back as it was
    if (f.correct && vt.c.localName === 'grpSp' && desc(vt.c, 'p', 'cNvPr').some(n => /UULA CorrectDot/.test(n.getAttribute('name') || ''))) {
      const box = [...vt.c.children].map(core).find(c => c.localName === 'sp' && kid(c, 'txBody', 'p') && !/UULA CorrectDot/.test((cnvOf(c) || { getAttribute: () => '' }).getAttribute('name') || ''));
      if (box) {
        const one = box.cloneNode(true);
        // the box's place on the page (its group may scale / move its children)
        const gx = kid(kid(vt.c, 'grpSpPr', 'p'), 'xfrm', 'a'), bx = kid(kid(one, 'spPr', 'p'), 'xfrm', 'a');
        if (gx && bx) {
          const n = (el, a) => +(el && el.getAttribute(a) || 0);
          const off = kid(gx, 'off', 'a'), ext = kid(gx, 'ext', 'a'), cho = kid(gx, 'chOff', 'a'), che = kid(gx, 'chExt', 'a');
          const sx = n(che, 'cx') ? n(ext, 'cx') / n(che, 'cx') : 1, sy = n(che, 'cy') ? n(ext, 'cy') / n(che, 'cy') : 1;
          const bo = kid(bx, 'off', 'a'), be = kid(bx, 'ext', 'a');
          bo.setAttribute('x', String(Math.round(n(off, 'x') + (n(bo, 'x') - n(cho, 'x')) * sx))); bo.setAttribute('y', String(Math.round(n(off, 'y') + (n(bo, 'y') - n(cho, 'y')) * sy)));
          be.setAttribute('cx', String(Math.round(n(be, 'cx') * sx))); be.setAttribute('cy', String(Math.round(n(be, 'cy') * sy)));
        }
        const nv = cnvOf(one); if (nv) { nv.setAttribute('id', String(NEXT++)); nv.setAttribute('name', 'UULA SolView ' + (nv.getAttribute('name') || '')); }
        for (const pr of desc(one, 'a', 'rPr')) { removeKids(pr, FILLS); removeKids(pr, ['highlight']); placeChild(pr, solid(doc, '000000'), RPR_ORDER); pr.setAttribute('b', '0'); if (/^UULA:fill/.test(pr.getAttribute('bmk') || '')) pr.removeAttribute('bmk'); }
        for (const tn of desc(one, 'a', 't')) tn.textContent = [...tn.textContent].map(FILLED_BACK).join('');
        t.el.parentNode.insertBefore(one, t.el.nextSibling);
        continue;
      }
    }
    if (f.dots) {
      // the coloured-in circles lose their colour (the circle, its outline and its letter stay)
      for (const sp of blueDots(view, ctx)) { const spPr = kid(sp, 'spPr', 'p'); removeKids(spPr, FILLS); placeChild(spPr, mk(doc, 'a', 'noFill'), SPPR_ORDER); for (const pr of desc(sp, 'a', 'rPr')) { removeKids(pr, FILLS); placeChild(pr, solid(doc, '000000'), RPR_ORDER); } }
      t.el.parentNode.insertBefore(view, t.el.nextSibling);
      continue;
    }
    if (f.how === 'grid' && !f.drawnView) {
      const id = rels.image('grid' + f.i + '_' + Date.now().toString(36), grids[f.i]);
      for (const b of desc(view, 'a', 'blip')) { b.setAttributeNS(NS.r, 'r:embed', id); for (const e of [...b.children]) b.removeChild(e); }
      // the empty grid is drawn at the picture's own size: no crop of the old picture on it
      for (const s of desc(view, 'a', 'srcRect')) s.parentNode.removeChild(s);
    } else if (t.kind === 'text') {
      const roles = paraRoles(vt, ctx, pkg);
      const W45 = W * 0.45;
      for (const r of roles) {
        if (!r.text) continue;
        if (f.correct) { for (const pr of desc(r.p, 'a', 'rPr')) { removeKids(pr, FILLS); placeChild(pr, solid(doc, '000000'), RPR_ORDER); pr.setAttribute('b', '0'); } continue; }
        const choiceLike = r.role === 'choice' || /[①-⓿❶-➓]/.test(bulletChar(r.p) || '') || (t.g.w < W45 && r.text.length < 60);
        if (r.role === 'answer') {
          // invisible, the space stays for the student
          for (const pr of [...desc(r.p, 'a', 'rPr'), ...desc(r.p, 'a', 'endParaRPr')]) { removeKids(pr, FILLS); placeChild(pr, frag(doc, '<a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:solidFill>'), RPR_ORDER); }
          const pPr = kid(r.p, 'pPr', 'a'); if (pPr && kid(pPr, 'buChar', 'a')) { removeKids(pPr, ['buClr']); placeChild(pPr, frag(doc, '<a:buClr><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:buClr>'), PPR_ORDER); }
        } else if (choiceLike) {
          for (const pr of desc(r.p, 'a', 'rPr')) { const c = colorOf(kid(pr, 'solidFill', 'a'), ctx); if (c && isBlue(rgb(c))) { removeKids(pr, FILLS); placeChild(pr, solid(doc, '000000'), RPR_ORDER); pr.setAttribute('b', '0'); } }
        }
      }
      // a blank to fill: the answer words disappear (their space stays); a marked correct choice turns black
      for (const pr of desc(view, 'a', 'rPr')) {
        const m = /^UULA:(answer|correct)$/.exec(pr.getAttribute('bmk') || ''); if (!m) continue;
        removeKids(pr, FILLS);
        if (m[1] === 'answer') placeChild(pr, frag(doc, '<a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:solidFill>'), RPR_ORDER);
        else { placeChild(pr, solid(doc, '000000'), RPR_ORDER); pr.setAttribute('b', '0'); }
      }
      // a correct choice filled by the tool (🅐…): back to the plain circled letter of the other options (ⓐ…)
      for (const r of desc(view, 'a', 'r')) {
        const pr = kid(r, 'rPr', 'a'); const bm = pr && /^UULA:fill(?::(\d+|hl))?$/.exec(pr.getAttribute('bmk') || ''); if (!bm) continue;
        pr.removeAttribute('bmk'); if (bm[1] && bm[1] !== 'hl') pr.setAttribute('sz', bm[1]); removeKids(pr, ['highlight']); removeKids(pr, FILLS); placeChild(pr, solid(doc, '000000'), RPR_ORDER); pr.setAttribute('b', '0');
        for (const tn of desc(r, 'a', 't')) tn.textContent = [...tn.textContent].map(FILLED_BACK).join('');
      }
      for (const tn of [...desc(view, 'a', 't'), ...desc(view, 'm', 't')]) tn.textContent = [...tn.textContent].map(NEG).join('');
      // a grey line under every line that disappeared (whole answer paragraphs)
      if (opts.lines && !f.correct) {
        let at = 0; const ys = [], top = Math.round(t.g.y) + Math.round(3.6 * PT);
        for (const r of roles) {
          const nl = paraLines(r.p, t.g.w);
          if (r.text && r.role === 'answer') for (let k = 1; k <= nl; k++) ys.push(top + (at + k) * ROW);
          at += nl;
        }
        const lg = ys.length && writingLines(doc, t.g, ys);
        if (lg) t.el.parentNode.insertBefore(lg, t.el.nextSibling);
      }
    } else if (t.kind === 'table') {
      for (const tr of desc(view, 'a', 'tr')) {
        const tcs = kids(tr, 'tc', 'a');
        if (!tcs.some(tc => /^(الحل|الإجابة|الاجابة)$/.test(textOf(tc).trim()))) continue;
        for (const tc of tcs) { if (/^(الحل|الإجابة|الاجابة)$/.test(textOf(tc).trim())) continue; for (const pr of [...desc(tc, 'a', 'rPr'), ...desc(tc, 'a', 'endParaRPr')]) { removeKids(pr, FILLS); placeChild(pr, frag(doc, '<a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:solidFill>'), RPR_ORDER); } }
      }
      // blue text in the cells is the filled-in answer: it disappears (black text and the header stay)
      for (const pr of tableBlueRuns(view)) { removeKids(pr, FILLS); placeChild(pr, frag(doc, '<a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:solidFill>'), RPR_ORDER); }
      // answers marked inside cells (from Word): blank to fill / the correct choice turns black
      for (const pr of desc(view, 'a', 'rPr')) {
        const m = /^UULA:(answer|correct)$/.exec(pr.getAttribute('bmk') || ''); if (!m) continue;
        removeKids(pr, FILLS);
        if (m[1] === 'answer') placeChild(pr, frag(doc, '<a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:solidFill>'), RPR_ORDER);
        else { placeChild(pr, solid(doc, '000000'), RPR_ORDER); pr.setAttribute('b', '0'); }
      }
    } else if (t.kind === 'shape' || (f.correct && t.kind !== 'text')) {
      const spPr = kid(vt.c, 'spPr', 'p'); removeKids(spPr, FILLS); placeChild(spPr, mk(doc, 'a', 'noFill'), SPPR_ORDER);
      for (const pr of desc(view, 'a', 'rPr')) { removeKids(pr, FILLS); placeChild(pr, solid(doc, '000000'), RPR_ORDER); }
      const st = kid(vt.c, 'style', 'p'); if (st) { const fr = desc(st, 'a', 'fillRef')[0]; if (fr) fr.setAttribute('idx', '0'); }
    }
    t.el.parentNode.insertBefore(view, t.el.nextSibling);
  }
  return { xml: serialize(doc), rels, count: n };
}
const PARK = 3;   // hidden originals stand this many slide widths to the right
function showSolutions(pkg) {
  const doc = parseXml(pkg.files.slide);
  let n = 0;
  for (const el of topItems(doc)) {
    const nv = cnvOf(core(el)); if (!nv) continue;
    const name = nv.getAttribute('name') || '';
    if (/^UULA SolView /.test(name)) { el.parentNode.removeChild(el); continue; }
    if (/^UULA SolHidden /.test(name)) {
      n++;
      const g = geomOf(el, pkg);
      if (g && g.x >= (PARK - 0.5) * pkg.slideW) setGeom(el, { x: g.x - PARK * pkg.slideW });
      for (const c of allCores(el)) { const v = cnvOf(c); if (v) { v.removeAttribute('hidden'); v.setAttribute('name', (v.getAttribute('name') || '').replace(/^UULA SolHidden /, '')); } }
    }
  }
  return { xml: serialize(doc), count: n };
}
// ---------- splitting ----------
// two slides from one: blocks [0, k) stay (with the header), blocks [k, …) move to a new slide.
// returns [{ xml, plan }, { xml, plan }] with item indexes renumbered for each part
function splitParts(xml, plan, k, opts) {
  opts = opts || {};
  const idsOf = b => b.type === 'box'
    ? [b.idx, b.icon, b.line, ...b.rows.flatMap(r => r.cols.flat().flatMap(i => [i.idx, i.pill ? i.pill.idx : -1]))]
    : b.cols.flat().flatMap(i => [i.idx, i.pill ? i.pill.idx : -1]);
  const head = plan.header.map(h => h.idx);
  const planned = new Set([...head, ...plan.blocks.flatMap(idsOf)].filter(i => i >= 0));
  const part = (blocks, withHead, pageNum, first) => {
    const doc = parseXml(xml);
    const order = topItems(doc);
    const keep = new Set([...(withHead ? head : []), ...blocks.flatMap(idsOf)].filter(i => i >= 0));
    const removed = new Set();
    order.forEach((el, i) => {
      const c = core(el), n = cnvOf(c), name = n ? n.getAttribute('name') || '' : '';
      let drop = planned.has(i) && !keep.has(i);
      if (/^CustomPageNumber_/.test(name)) drop = true;
      // items parked outside the slide (links) stay with the first part only
      if (!planned.has(i) && !first && !/^UULA (Footer|Watermark)/.test(name)) {
        const g = geomFromXfrm(xfrmOf(c));
        if (g && (g.x + g.w <= 0 || g.x >= plan.W)) drop = true;
      }
      if (drop) { el.parentNode.removeChild(el); removed.add(i); }
    });
    if (pageNum != null) spTreeOf(doc).appendChild(frag(doc, pageNumX(plan.W, plan.H, pageNum)));
    const map = {}; let n = 0;
    order.forEach((el, i) => { if (!removed.has(i)) map[i] = n++; });
    const re = i => i >= 0 && map[i] != null ? map[i] : -1;
    const ri = it => Object.assign({}, it, { idx: re(it.idx), pill: it.pill ? Object.assign({}, it.pill, { idx: re(it.pill.idx) }) : null });
    const p = {
      W: plan.W, H: plan.H,
      header: withHead ? plan.header.map(ri) : [],
      blocks: blocks.map(b => b.type === 'box'
        ? Object.assign({}, b, { idx: re(b.idx), icon: re(b.icon), line: re(b.line), rows: b.rows.map(r => ({ cols: r.cols.map(c => c.map(ri)) })) })
        : Object.assign({}, b, { cols: b.cols.map(c => c.map(ri)) }))
    };
    markNames(doc);
    return { xml: serialize(doc), plan: p };
  };
  return [part(plan.blocks.slice(0, k), true, opts.pageA, true), part(plan.blocks.slice(k), false, opts.pageB, false)];
}
// ---------- where a split may happen ----------
// returns the block index where the second slide should start (or -1)
function splitPoint(plan, lay) {
  const bi = lay.overflow;
  if (bi <= 0) return bi === 0 ? -1 : -1;
  let k = bi;
  const roleOf = b => b.type === 'box' ? 'box' : (b.cols.flat().sort((x, y) => x.g0.y - y.g0.y)[0] || {}).role;
  // never separate an answer from its question: move back while the block starts with an answer
  while (k > 1 && roleOf(plan.blocks[k]) === 'answer') k--;
  // a new topic should not start in the last quarter of the page
  const prevTop = lay.rowsInfo.find(r => r.bi === k - 1);
  if (k > 1 && ['topic', 'qhead'].includes(roleOf(plan.blocks[k - 1])) && prevTop && prevTop.top > plan.H * 0.75) k--;
  return k;
}

return {
  questionFlags, spaceFlags, mathSources, sideAnchors, besideQr, rides, clearQrs, onLine,
  NS, PT, ROW, M, FOOT, C, STY, BOX, openPackage, buildPackage, parseXml, serialize, restyle, layout, applyLayout, splitParts, splitPoint, markNames, MARK, applyRole, wrapBox, gridOver, flipChoices, arrangeChoices, qrLink, fillCorrect, WRAP, reflow, spacing, align, findSolutions, hideSolutions, showSolutions, hasSolutions, TEXT_ROLES, BOX_ROLES, G, Y0, snapUp, snapX,
  // used by the templates module
  syncAlt, tableSizes, rowHeights, tableWidth, tableFit, picRoom, picLike, picDims, takeText,
  fixSwappedPics, gapPin, util: { besideRoom, pX, txX, boxX, gradBoxX, practiceSepX, picX, pillX, pillW, lineX, tableX, otherFormX, otherFormRight, cancelledX, cancelledIcon, cancelledBounds, makeRels, frag, topItems, core, cnvOf, maxId, spTreeOf, kid, kids, desc, xfrmOf, geomOf, setNext: n => { NEXT = n; }, snapUp, iconL, headGap, yearText, pageNumX, estimateText, iconW, iconH }
};
})();
if (typeof module !== 'undefined') module.exports = UR;
