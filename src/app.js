(() => {
'use strict';
const $ = id => document.getElementById(id);
const VER = '2.0', BUILD = '__BUILD__';   // BUILD: filled by build.py (date and time of the build, Kuwait)
const PT = UR.PT;
const save = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} };
const load = (k, d) => { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } };
let lang = load('ur-lang', 'ar');
const L = (ar, en) => lang === 'en' ? en : ar;
// the tool works on the current slide only (all slides at once was slow and risky)
let scope = 'cur';
let busy = false, supported = false;
// the subject of the booklet (SG 4.4 p.96–137): one of USUB.LIST, kept in the file; its page shows the guide's sections
let subject = 'math';

// ---------- status / results ----------
const status = $('status'), res = $('res');
const say = (m, cls) => { status.textContent = m || ''; status.className = 'status' + (cls ? ' ' + cls : ''); if (m && /^(حدّد|حدد|لا يوجد في المحدد|First select|Select |Nothing in the selection)/.test(m)) toast(m); };
// a message that asks to select something first: red, at the top of the pane, for a few seconds (Zaher 2026-12-21:
// «رسالة واضحة بلون مميز»; the status line is under the cards and was not seen)
let toastTimer = 0;
function toast(m) {
  let t = document.getElementById('toast');
  if (!t) { t = document.createElement('div'); t.id = 'toast'; t.className = 'toast'; t.setAttribute('role', 'alert'); t.addEventListener('click', () => { t.hidden = true; }); document.body.appendChild(t); }
  t.textContent = m.replace(/\s*[.!]+\s*$/, '') + ' !'; t.hidden = false;
  // under whatever is fixed at the top of the pane (the Toolkit adds its own bar there)
  let top = 6;
  for (const el of document.body.querySelectorAll('*')) {
    if (el === t || t.contains(el)) continue;
    const cs = getComputedStyle(el); if (cs.position !== 'fixed' && cs.position !== 'sticky') continue;
    const r = el.getBoundingClientRect(); if (r.height && r.top <= 2 && r.height < 160 && r.width > innerWidth / 2) top = Math.max(top, Math.round(r.bottom) + 4);
  }
  t.style.top = top + 'px';
  clearTimeout(toastTimer); toastTimer = setTimeout(() => { t.hidden = true; }, 4000);
}
const tsay = m => say(m);
const prog = f => { $('prog').hidden = f == null; if (f != null) $('prog').firstElementChild.style.width = Math.round(f * 100) + '%'; };
function line(cls, html) { const d = document.createElement('div'); d.className = 'ln ' + cls; d.innerHTML = html; res.appendChild(d); return d; }
const slideLinks = (ids, num) => ids.map(id => '<a data-id="' + id + '">' + num(id) + '</a>').join('، ');
res.addEventListener('click', e => {
  const a = e.target.closest('a[data-id]'); if (!a) return;
  PowerPoint.run(async ctx => { ctx.presentation.setSelectedSlides([a.dataset.id]); await ctx.sync(); }).catch(() => {});
});
const errText = e => { const loc = e && e.debugInfo && e.debugInfo.errorLocation; return (e && (e.code || e.message) || String(e)) + (loc ? ' (' + loc + ')' : ''); };
const cnt = n => lang === 'en' ? (n === 1 ? '1 slide' : n + ' slides') : n === 1 ? 'شريحة واحدة' : n === 2 ? 'شريحتان' : n <= 10 ? n + ' شرائح' : n + ' شريحة';
const esc = s => String(s).replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));

// ---------- Office helpers ----------
const run = f => PowerPoint.run(f);
async function targetIds() {
  return run(async ctx => {
    const col = scope === 'cur' ? ctx.presentation.getSelectedSlides() : ctx.presentation.slides;
    col.load('items/id'); await ctx.sync();
    const ids = col.items.map(s => s.id);
    return scope === 'cur' ? ids.slice(0, 1) : ids;
  });
}
// every selected slide (the solutions work on all of them at once)
async function selIds() { return run(async ctx => { const s = ctx.presentation.getSelectedSlides(); s.load('items/id'); await ctx.sync(); return s.items.map(x => x.id); }); }
async function allIds() { return run(async ctx => { const s = ctx.presentation.slides; s.load('items/id'); await ctx.sync(); return s.items.map(x => x.id); }); }
async function currentId() { return run(async ctx => { const s = ctx.presentation.getSelectedSlides(); s.load('items/id'); await ctx.sync(); return s.items.length ? s.items[0].id : null; }); }
async function exportSlide(id) { return run(async ctx => { const r = ctx.presentation.slides.getItem(id).exportAsBase64(); await ctx.sync(); return r.value; }); }
async function deleteSlide(id) { return run(async ctx => { ctx.presentation.slides.getItem(id).delete(); await ctx.sync(); }); }
async function insertAfter(b64, afterId) {
  const before = await allIds();
  const tryIns = async target => run(async ctx => {
    ctx.presentation.insertSlidesFromBase64(b64, { formatting: 'UseDestinationTheme', targetSlideId: target });
    await ctx.sync();
  });
  try { await tryIns(afterId); }
  catch (e) { await tryIns(String(afterId).split('#')[0] + '#'); }
  const ids = await allIds();
  const fresh = ids.find(i => !before.includes(i));
  return fresh || ids[ids.indexOf(afterId) + 1];
}
// the shapes of a slide by their " #ur<n>" mark
async function shapesByMark(ctx, slideId) {
  const shapes = ctx.presentation.slides.getItem(slideId).shapes;
  shapes.load('items/id,items/name,items/type'); await ctx.sync();
  const map = {};
  for (const s of shapes.items) { const m = / #ur(\d+)$/.exec(s.name || ''); if (m) map[+m[1]] = s; }
  return { map, shapes };
}
// the text items of a plan (with the width they get from a first layout)
function textItems(plan) {
  const out = [];
  const add = it => { if (it.kind === 'text') out.push(it); };
  plan.header.forEach(add);
  plan.blocks.forEach(b => (b.type === 'box' ? b.rows : [b]).forEach(r => r.cols.forEach(c => c.forEach(add))));
  return out;
}
// real text heights from PowerPoint, then the final positions
async function refine(slideId, plan) {
  return run(async ctx => {
    const { map } = await shapesByMark(ctx, slideId);
    const first = UR.layout(plan, null);
    const texts = textItems(plan).filter(it => map[it.idx]);
    for (const it of texts) {
      const s = map[it.idx], p = first.pos[it.idx];
      if (p && p.w) { s.width = p.w / PT; }
      try { s.textFrame.wordWrap = true; s.textFrame.autoSizeSetting = 'AutoSizeShapeToFitText'; } catch (e) {}
    }
    await ctx.sync();
    const tables = [];
    plan.blocks.forEach(b => (b.type === 'box' ? b.rows : [b]).forEach(r => r.cols.forEach(c => c.forEach(it => { if (it.kind === 'table' && map[it.idx]) tables.push(it); }))));
    [...texts, ...tables].forEach(it => map[it.idx].load('height'));
    await ctx.sync();
    const heights = {};
    for (const it of [...texts, ...tables]) heights[it.idx] = Math.round(map[it.idx].height * PT);
    const lay = UR.layout(plan, heights);
    for (const [k, p] of Object.entries(lay.pos)) {
      const s = map[+k]; if (!s) continue;
      if (p.hide) { s.delete(); continue; }
      if (p.x != null) s.left = p.x / PT;
      if (p.y != null) s.top = p.y / PT;
      if (!p.keep) {
        if (p.w != null && p.w > 0) s.width = p.w / PT;
        if (p.h != null && p.h > 0) s.height = p.h / PT;
      }
    }
    await ctx.sync();
    return lay;
  });
}
// remove the " #ur<n>" marks
async function unmark(slideId) {
  await run(async ctx => {
    const shapes = ctx.presentation.slides.getItem(slideId).shapes;
    shapes.load('items/name'); await ctx.sync();
    for (const s of shapes.items) if (/ #ur\d+$/.test(s.name || '')) s.name = s.name.replace(/ #ur\d+$/, '');
    await ctx.sync();
  }).catch(() => {});
  await frameTop(slideId);
}
// a big star, arrow, heart… drawn over a page is a mark of the author's, not a container: ↔ ↕ ▲ ▼ leave it where it is and
// the content is laid out as if it were not there (a star over question ③ was taken for a box and stretched to the page's
// width, unit 6 p.9, 2026-12-25). Known by its default name in PowerPoint; a container is a rectangle
const drawn = (s, W) => s.type === 'GeometricShape' && s.width > W * 0.5 && /^(?!UULA)(.*\b(star|explosion|arrow|heart|sun|moon|cloud|lightning|smiley|triangle|diamond|oval|callout|speech|thought)|.*(نجم|سهم|قلب|شمس|قمر|سحاب|مثلث|معين|بيضاوي))/i.test(s.name || '');
// a frame (note, formulas, definition…) that is the first thing on the page, near the top: its top edge goes up to the
// top edge of the slide (its bottom and everything inside it stay where they are)
// «تدرب وتفوق» (Zaher 2026-12-12): the box and everything on it (trophy, title, line, QR) is one block that the spacing
// buttons move whole and never resize or rearrange. The box: a wide shape named …Practice… or holding a text «تدرب».
// items: loaded shapes (name,type,left,top,width,height); returns the set of their indexes in such blocks
async function practiceKeys(ctx, items, W) {
  const out = new Set();
  const wide = items.map((s, k) => k).filter(k => { const s = items[k]; return s.width >= W * 0.85 && s.height < 160 && s.type !== 'Table'; });
  if (!wide.length) return out;
  const tr = items.map(s => { if (s.type === 'Image' || s.type === 'Table' || s.type === 'Group') return null; try { const r = s.textFrame.textRange; r.load('text'); return r; } catch (e) { return null; } });
  await ctx.sync().catch(() => {});
  const txt = k => { try { return tr[k] ? tr[k].text || '' : ''; } catch (e) { return ''; } };
  const inside = (o, b) => { const cx = o.left + o.width / 2, cy = o.top + o.height / 2; return cx >= b.left && cx <= b.left + b.width && cy >= b.top && cy <= b.top + b.height; };
  for (const b of wide) {
    const B = items[b];
    // the thin full-width bar at its bottom is part of it too (it was left out, and ↕ moved it off the banner, 2026-12-15)
    const kids = items.map((o, k) => k).filter(k => k !== b && inside(items[k], B) && (items[k].width < B.width * 0.95 || items[k].height < B.height * 0.3));
    if (!/Practice/i.test(B.name || '') && !kids.some(k => /تـ*د+ـ*ر+ـ*ب/.test(txt(k)))) continue;
    out.add(b); kids.forEach(k => out.add(k));
  }
  return out;
}
async function frameTop(slideId) {
  const { W, H } = await getSize().catch(() => ({ W: 0, H: 0 }));
  if (!W) return;
  return run(async ctx => {
    const sh = ctx.presentation.slides.getItem(slideId).shapes;
    sh.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height'); await ctx.sync();
    const fixed = x => /^UULA (Footer|Watermark)|^CustomPageNumber_/.test(x.name || '') || x.top >= H - 54 || x.left + x.width <= 0 || x.left >= W || (x.width > W * 0.85 && x.height > H * 0.9);
    const prac = await practiceKeys(ctx, sh.items, W);
    const cand = sh.items.filter(x => x.type === 'GeometricShape' && x.width >= W * 0.85 && x.top > 0.3 && x.top <= 80 && !fixed(x) && !prac.has(sh.items.indexOf(x)) && !/Line$/.test(x.name || ''));
    if (!cand.length) return;
    const fills = cand.map(x => { try { x.fill.load('type'); return x.fill; } catch (e) { return null; } });
    await ctx.sync();
    cand.forEach((b, k) => {
      let solid = false; try { solid = fills[k] && (fills[k].type === 'Solid' || fills[k].type === 'Gradient'); } catch (e) {}
      if (!solid && !/Container$/.test(b.name || '')) return;
      // nothing above it (its own content sits inside it, below its top)
      const above = sh.items.some(o => o !== b && !fixed(o) && o.top + o.height <= b.top + 1 && o.height > 1);
      if (above) return;
      const bottom = b.top + b.height, up = b.top; b.top = 0; b.height = bottom;
      // «معلّق»: its word is in its middle, so its icon goes up by half
      if (/Cancelled Container/.test(b.name || '')) for (const ic of sh.items.filter(o => /^UULA Cancelled Icon/.test(o.name || '') && o.top >= up - 1 && o.top <= bottom)) ic.top = ic.top - up / 2;
    });
    await ctx.sync();
  }).catch(() => {});
}

// ---------- convert ----------
// The converted slide replaces the original in place (same number of slides).
// A slide longer than the page is NOT split on its own: the pane asks first.
const MAX_PARTS = 6;
const pendingSplit = new Map();      // slide id -> { pkg, rels, xml, plan }
async function convertOne(id, opts, rep) {
  const b64 = await exportSlide(id);
  const pkg = await UR.openPackage(b64);
  let r;
  try { r = UR.restyle(pkg, { watermark: opts.watermark }); }
  catch (e) { throw new Error(L('تحليل الشريحة: ', 'Reading the slide: ') + errText(e)); }
  let newId;
  try { newId = await insertAfter(await UR.buildPackage(pkg, r.xml, r.rels), id); }
  catch (e) { throw new Error(L('إدراج الشريحة: ', 'Inserting the slide: ') + errText(e)); }
  const lay = await refine(newId, r.plan);
  await unmark(newId);
  await deleteSlide(id);
  if (lay.overflow >= 0 && UR.splitPoint(r.plan, lay) > 0) { pendingSplit.set(newId, { pkg, rels: r.rels, xml: r.xml, plan: r.plan }); rep.full.push(newId); }
  else if (lay.overflow >= 0) rep.tooLong.push(newId);
  rep.boxes += r.report.boxes; rep.tables += r.report.tables;
  r.report.links.forEach(u => rep.links.push(u)); r.report.linkFail.forEach(u => rep.linkFail.push(u));
  if (r.report.qr) rep.qr += r.report.qr;
  return newId;
}
// split a long slide into as many slides as needed (only after the user agrees)
async function splitSlide(id) {
  const st = pendingSplit.get(id); if (!st) return [id];
  const queue = [{ xml: st.xml, plan: st.plan }];
  let prev = id, made = [], parts = 0;
  while (queue.length) {
    const part = queue.shift();
    const newId = await insertAfter(await UR.buildPackage(st.pkg, part.xml, st.rels), prev);
    const lay = await refine(newId, part.plan);
    if (lay.overflow >= 0 && parts < MAX_PARTS) {
      const k = UR.splitPoint(part.plan, lay);
      if (k > 0) { await deleteSlide(newId); const [A, B] = UR.splitParts(part.xml, part.plan, k); queue.unshift(A, B); parts++; continue; }
    }
    await unmark(newId);
    made.push(newId); prev = newId;
  }
  await deleteSlide(id);
  pendingSplit.delete(id);
  return made;
}
async function askSplit(ids) {
  if (busy) return;
  busy = true; lock();
  try {
    let added = 0;
    for (let k = 0; k < ids.length; k++) {
      say(L('تقسيم الشريحة ', 'Splitting slide ') + (k + 1) + L(' من ', ' of ') + ids.length + '…');
      const made = await splitSlide(ids[k]); added += made.length - 1;
    }
    if ($('numChk').checked) await renumber();
    const box = res.querySelector('.splitask'); if (box) box.remove();
    say(added ? L('تم التقسيم، وأُضيفت ', 'Split; added ') + cnt(added) + '.' : L('تم.', 'Done.'));
  } catch (e) { say(L('تعذّر التقسيم: ', 'Could not split: ') + errText(e)); }
  finally { busy = false; lock(); }
}
async function doConvert() {
  const ids = await targetIds();
  if (!ids.length) { say(L('حدّد شريحة أولًا.', 'Select a slide first.')); return; }
  pendingSplit.clear();
  const rep = { done: [], full: [], tooLong: [], errs: [], boxes: 0, tables: 0, links: [], linkFail: [], qr: 0 };
  const opts = {};
  for (let k = 0; k < ids.length; k++) {
    prog(k / ids.length); say(L('تحويل الشريحة ', 'Restyling slide ') + (k + 1) + L(' من ', ' of ') + ids.length + '…');
    try { const nid = await convertOne(ids[k], opts, rep); rep.done.push(nid); if (scope === 'cur') await run(async ctx => { ctx.presentation.setSelectedSlides([nid]); await ctx.sync(); }).catch(() => {}); }
    catch (e) { rep.errs.push(errText(e)); }
  }
  prog(null);
  if ($('numChk').checked && rep.done.length) { say(L('ترقيم الصفحات…', 'Numbering pages…')); try { await renumber(); } catch (e) { rep.errs.push(L('الترقيم: ', 'Numbering: ') + errText(e)); } }
  const all = await allIds(), num = i => all.indexOf(i) + 1;
  res.innerHTML = '';
  if (rep.done.length) line('ok', L('✓ تم تحويل ', '✓ Restyled ') + cnt(rep.done.length) + ': ' + slideLinks(rep.done, num));
  if (rep.full.length) {
    const d = line('warn splitask', L('• أطول من الصفحة: ', '• Longer than the page: ') + slideLinks(rep.full, num)
      + '<br><span style="display:flex;gap:6px;margin-top:4px"><button type="button" class="mini" data-split="yes">' + L('قسّمها إلى شرائح جديدة', 'Split into new slides') + '</button><button type="button" class="mini" data-split="no">' + L('لا، اتركها', 'No, leave it') + '</button></span>');
    d.style.display = 'block';
    const list = rep.full.slice();
    d.querySelector('[data-split="yes"]').addEventListener('click', () => askSplit(list));
    d.querySelector('[data-split="no"]').addEventListener('click', () => { d.remove(); list.forEach(i => pendingSplit.delete(i)); });
  }
  if (rep.tooLong.length) line('err', L('• أطول من الصفحة ولا يمكن تقسيمها، راجعها: ', '• Too long and cannot be split, check: ') + slideLinks(rep.tooLong, num));
  if (rep.qr) line('ok', L('• استُبدل QR جديد: ', '• New QR placed: ') + rep.qr + (rep.links.length ? L(' (رُبط الرابط)', ' (link added)') : ''));
  rep.linkFail.forEach(u => line('warn', L('• أضف هذا الرابط للـQR يدويًا: ', '• Add this link to the QR yourself: ') + '<span dir="ltr">' + esc(u) + '</span>'));
  rep.errs.forEach(m => line('err', '✗ ' + esc(m)));
  if (rep.done.length) line('', '<span class="note">' + L('يلزم تثبيت خط UULA Sans على الجهاز.', 'The UULA Sans font must be installed.') + '</span>');
  say(rep.done.length ? L('تم التحويل.', 'Restyled.') : L('لم يتم تحويل أي شريحة.', 'No slide was restyled.'));
}

// ---------- page numbers ----------
function docSettings() { try { return Office.context.document.settings; } catch (e) { return null; } }
// a switch of the objective tables (direction, letters) stays as long as the file is open (Zaher 2026-12-13): in the file's
// settings, and on this device for this file (reopening the pane, or settings that could not be saved)
const optKey = k => 'ur-opt:' + k + ':' + (() => { try { return Office.context.document.url || ''; } catch (e) { return ''; } })();
function keepOpt(k, v) {
  try { localStorage.setItem(optKey(k), v); } catch (e) {}
  const st = docSettings(); if (st) try { st.set(k, v); st.saveAsync(() => {}); } catch (e) {}
}
function readOpt(k) {
  const st = docSettings(); let v = null;
  try { v = st && st.get(k); } catch (e) {}
  if (!v) try { v = localStorage.getItem(optKey(k)); } catch (e) {}
  return v;
}
// «Hide solutions» stays on for the slides it ran on (kept in the file), even where nothing was marked yet:
// whatever is marked there later is hidden at once. «Show solutions» turns it off for those slides.
function hideModeGet() { const st = docSettings(); try { const v = st && st.get('urHideMode'); return Array.isArray(v) ? v : []; } catch (e) { return []; } }
function hideModeSet(list) { const st = docSettings(); if (!st) return; try { st.set('urHideMode', [...new Set(list)].slice(-500)); st.saveAsync(() => {}); } catch (e) {} }
function numStart() { return Math.max(1, parseInt($('numStart').value, 10) || 1); }
let slideSize = null;
async function getSize() {
  if (slideSize) return slideSize;
  try { const id = (await allIds())[0]; const pkg = await UR.openPackage(await exportSlide(id)); slideSize = { W: pkg.slideW / PT, H: pkg.slideH / PT }; }
  catch (e) { slideSize = { W: 540, H: 779.5 }; }
  return slideSize;
}
async function renumber() {
  const start = numStart();
  const { W, H } = await getSize();
  await run(async ctx => {
    const slides = ctx.presentation.slides; slides.load('items/id'); await ctx.sync();
    const cols = slides.items.map(s => { const sh = s.shapes; sh.load('items/name,items/id'); return sh; });
    await ctx.sync();
    slides.items.forEach((s, i) => {
      const n = i + 1 - start + 1;
      const boxes = cols[i].items.filter(x => /^CustomPageNumber_/.test(x.name || ''));
      if (n < 1) { boxes.forEach(b => b.delete()); return; }
      if (boxes.length) {
        boxes.slice(1).forEach(b => b.delete());
        const b = boxes[0]; b.name = 'CustomPageNumber_' + n; b.textFrame.textRange.text = String(n);
      } else {
        const tb = s.shapes.addTextBox(String(n), { left: W / 2 - 25, top: H - 34.5, width: 50, height: 20.6 });
        tb.name = 'CustomPageNumber_' + n;
        const tf = tb.textFrame; tf.leftMargin = 0; tf.rightMargin = 0; tf.topMargin = 0; tf.bottomMargin = 0;
        tf.verticalAlignment = 'Middle'; tf.autoSizeSetting = 'AutoSizeNone';
        const f = tf.textRange.font; f.name = 'UULA Sans'; f.size = 11; f.color = '#A6A6A6';
        tf.textRange.paragraphFormat.horizontalAlignment = 'Center';
      }
    });
    await ctx.sync();
  });
}
// delete the page numbers that are on the slides now: the tool's own, PowerPoint's slide-number boxes,
// and small boxes at the bottom of the page holding only a number
async function deleteNumbers() {
  const { H } = await getSize();
  let n = 0;
  await run(async ctx => {
    const slides = ctx.presentation.slides; slides.load('items/id'); await ctx.sync();
    const cols = slides.items.map(s => { const sh = s.shapes; sh.load('items/name,items/type,items/top,items/height,items/width'); return sh; });
    await ctx.sync();
    const ask = [];
    cols.forEach(c => c.items.forEach(x => {
      const nm = x.name || '';
      if (/^CustomPageNumber_/.test(nm) || /^(Slide Number|رقم الشريحة)/i.test(nm)) { x.delete(); n++; return; }
      if (x.top >= H - 60 && x.width < 120 && x.height < 50 && /TextBox|Placeholder|GeometricShape/i.test(x.type || '')) { const tr = x.textFrame.textRange; tr.load('text'); ask.push([x, tr]); }
    }));
    await ctx.sync().catch(() => {});
    for (const [x, tr] of ask) { let t = ''; try { t = tr.text || ''; } catch (e) { continue; } if (/^\s*[0-9٠-٩]{1,4}\s*$/.test(t)) { x.delete(); n++; } }
    await ctx.sync();
  });
  return n;
}
$('numDel').addEventListener('click', async () => {
  if (busy || !supported) return;
  busy = true; lock(); res.innerHTML = '';
  try {
    say(L('حذف أرقام الصفحات…', 'Deleting page numbers…'));
    const n = await deleteNumbers();
    // numbering is turned off, so the next conversion does not put the numbers back
    $('numChk').checked = false; saveNum();
    say(n ? L('حُذف ', 'Deleted ') + n + L(' رقم صفحة، وأُوقف الترقيم التلقائي.', ' page numbers; automatic numbering is off.') : L('لا توجد أرقام صفحات.', 'No page numbers found.'));
  } catch (e) { say(L('تعذّر الحذف: ', 'Could not delete: ') + errText(e)); }
  finally { busy = false; lock(); }
});
$('numHere').addEventListener('click', async () => {
  if (!supported) return;
  try { const id = await currentId(); const all = await allIds(); const i = all.indexOf(id); if (i >= 0) { $('numStart').value = i + 1; saveNum(); } } catch (e) {}
});
function saveNum() { const s = docSettings(); if (s) { s.set('urNumStart', numStart()); s.set('urNum', $('numChk').checked); s.saveAsync(); } }
$('numStart').addEventListener('change', saveNum);
$('numChk').addEventListener('change', saveNum);
$('numAll').addEventListener('click', async () => {
  if (busy || !supported) return;
  busy = true; lock();
  try { say(L('ترقيم الصفحات…', 'Numbering pages…')); await renumber(); say(L('تم تحديث أرقام الصفحات.', 'Page numbers updated.')); }
  catch (e) { say(L('تعذّر الترقيم: ', 'Could not number pages: ') + errText(e)); }
  finally { busy = false; lock(); }
});

// ---------- templates ----------
const SW = { header: '1F71DE', topic: '000000', body: 'FFFFFF', bullets: 'FFFFFF', cols: 'FFFFFF', pill: '1F71DE', qhead: 'FF0000', question: 'FF0000', qa: '1F71DE', answer: '1F71DE', qqr: 'FF0000', mcq: 'FF0000', problem: '00B050', other: 'FBEBD3',
  note: 'FBEBD3', quote: 'E1EFD8', formula: 'D3E4F5', activity: 'F1F1F1', mars: 'F1F1F1', cancelled: 'FFC000', table: 'CAD0D8', tableMain: 'DAE0E9', solTable: 'DAE0E9', grid: 'D3D8E0', practice: 'EBE6FE' };
// frame buttons wear the frame's own colours, as it looks in the booklet
const TINT = { note: ['FBEBD3', 'E9C79A'], quote: ['E1EFD8', '2AB672'], def: ['E1EFD8', '2AB672'], formula: ['D3E4F5', '9DC3E6'], other: ['FBEBD3', 'E9C79A'],
  activity: ['F1F1F1', 'C9CDD2'], mars: ['F1F1F1', 'C9CDD2'], cancelled: ['FFFFFF', 'FFC000'], practice: ['F2F2F2', 'C9BFF5'] };
function tint(b, id) {
  const t = TINT[id]; if (!t) return;
  b.style.background = id === 'practice' ? 'radial-gradient(circle, #F2F2F2, #EBE6FE)' : '#' + t[0];
  b.style.borderColor = '#' + t[1];
}
// a small sign on every button, like the booklet's own: the red Q of a question, the bulb of a note …
function iconHtml(id, col) {
  const img = k => typeof UR_ASSETS !== 'undefined' && UR_ASSETS[k] ? '<i class="ic"><img alt="" src="data:image/png;base64,' + UR_ASSETS[k] + '"></i>' : null;
  const g = (t, c, extra) => '<i class="ic" style="color:#' + c + (extra || '') + '">' + t + '</i>';
  const box = (fill, line, t) => '<i class="ic"><b style="width:13px;height:11px;background:#' + fill + ';border:1px solid #' + line + ';font-size:8px;line-height:10px;color:#555">' + (t || '') + '</b></i>';
  const tbl = (head, col1) => '<i class="ic"><svg viewBox="0 0 14 12" width="14" height="12"><rect x=".5" y=".5" width="13" height="11" fill="#fff" stroke="#9aa3ad"/>' + (head ? '<rect x=".5" y=".5" width="13" height="3.5" fill="#' + head + '"/>' : '') + (col1 ? '<rect x="9.5" y="4" width="4" height="7.5" fill="#' + col1 + '"/>' : '') + '<path d="M.5 4h13M.5 7.7h13M5 .5v11M9.5 .5v11" stroke="#9aa3ad" stroke-width=".6"/></svg></i>';
  switch (id) {
    case 'tocHead': return g('Aa', '1F71DE', ';font-size:11px');
    case 'tocOne': case 'tocAnsShort': return '<i class="ic"><svg viewBox="0 0 16 10" width="16" height="10"><rect x=".5" y="1.5" width="15" height="7" rx="1.6" fill="#F2F2F2" stroke="#BFBFBF" stroke-width=".7"/><path d="M3 5h1.5M7 5h5" stroke="#595959" stroke-width="1.1" stroke-linecap="round"/><path d="M13.6 5h.6" stroke="#A6A6A6" stroke-width="1.6" stroke-linecap="round"/></svg></i>';
    case 'tocUnit': case 'tocSub': case 'tocAns': return '<i class="ic"><svg viewBox="0 0 16 13" width="16" height="13"><rect x=".5" y=".5" width="15" height="12" rx="2" fill="#F2F2F2" stroke="#BFBFBF" stroke-width=".7"/><path d="M7 3.5h5M7 6.5h5M7 9.5h5M3 3.5h1.5M3 6.5h1.5M3 9.5h1.5" stroke="#595959" stroke-width="1" stroke-linecap="round"/></svg></i>';
    case 'chapter': return g('Aa', 'A6A6A6', ';font-size:9px');
    case 'lesson': case 'header': return g('Aa', '1F71DE', ';font-size:12px');
    case 'topic': return g('Aa', '000000', ';font-size:11px');
    case 'body': return g('≡', '8C8C8C', ';font-size:14px');
    case 'bullets': return g('•≡', '595959', ';font-size:11px');
    case 'cols': return g('••', '595959', ';font-size:11px;letter-spacing:2px');
    case 'pill': return '<i class="ic"><b style="width:14px;height:8px;border-radius:5px;background:#1F71DE"></b></i>';
    case 'qhead': return g('Q≡', 'FF0000', ';font-size:10px');
    case 'question': case 'qqr': return g('Q', 'FF0000', ';font-size:13px');
    case 'qa': return g('Q<span style="color:#1F71DE">✓</span>', 'FF0000', ';font-size:11px');
    case 'mcqV': return '<i class="ic"><svg viewBox="0 0 14 14" width="14" height="14" fill="none" stroke="#FF0000" stroke-width="1.1"><circle cx="11" cy="2.5" r="1.8"/><circle cx="11" cy="7" r="1.8"/><circle cx="11" cy="11.5" r="1.8"/><path d="M1.5 2.5h6M1.5 7h6M1.5 11.5h6" stroke="#595959"/></svg></i>';
    case 'mcq': case 'choice': return g('ⓐ', id === 'mcq' ? 'FF0000' : '595959', ';font-size:13px;font-weight:400');
    case 'answer': return g('✓', '1F71DE', ';font-size:13px');
    case 'correct': return '<i class="ic"><svg viewBox="0 0 14 14" width="15" height="15"><circle cx="7" cy="7" r="6.6" fill="#2070DF"/><text x="7" y="10" text-anchor="middle" font-family="-apple-system,Helvetica,Arial,sans-serif" font-size="10.5" font-weight="400" fill="#fff">a</text></svg></i>';
    case 'figure': return '<i class="ic"><svg viewBox="0 0 14 12" width="14" height="12"><rect x=".5" y=".5" width="13" height="11" rx="1.5" fill="#fff" stroke="#00B050"/><circle cx="4.5" cy="4" r="1.4" fill="#00B050"/><path d="M1 11l4-4 3 3 2-2 3 3" fill="none" stroke="#00B050"/></svg></i>';
    case 'given': return '<i class="ic"><b style="width:12px;height:10px;border:1.5px dashed #808080"></b></i>';
    case 'problem': return g('Q', 'FF0000', ';font-size:13px');
    case 'note': return img('bulb') || box('FBEBD3', 'E69138');
    case 'quote': case 'def': return img('book') || box('E1EFD8', '2AB672');
    case 'other': return img('star') || box('FBEBD3', 'C45A11');
    case 'activity': return img('palette') || box('F1F1F1', 'A6A6A6');
    case 'mars': return img('alien') || box('F1F1F1', '595959');
    case 'formula': return '<i class="ic"><svg viewBox="0 0 14 14" width="15" height="15"><rect x=".3" y=".3" width="13.4" height="13.4" rx="3" fill="#2E75B6"/><path d="M10 3.4H4.2l3.2 3.6-3.2 3.6H10" fill="none" stroke="#fff" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg></i>';
    case 'practice': return img('trophy') || box('EBE6FE', '7030A0');
    case 'cancelled': return '<i class="ic"><svg viewBox="0 0 16 14" width="16" height="14"><path d="M8 1.2L15 13H1z" fill="#FFC000" stroke="#E0A800" stroke-width=".8" stroke-linejoin="round"/><path d="M8 5.2v3.9" stroke="#1a1a1a" stroke-width="1.6" stroke-linecap="round"/><circle cx="8" cy="11.1" r=".95" fill="#1a1a1a"/></svg></i>';
    case 'exHead': return '<i class="ic"><svg viewBox="0 0 16 14" width="16" height="14"><path d="M15 3.5H1M10 7H1" stroke="#FF0000" stroke-width="1.4" stroke-linecap="round"/></svg></i>';
    case 'cols2': return '<i class="ic"><svg viewBox="0 0 14 12" width="14" height="12"><path d="M7 .5v11" stroke="#1F71DE" stroke-width="1.1"/><path d="M13 2h-4.5M13 5h-4.5M13 8h-3M5 2H1M5 5H1M5 8H2.5" stroke="#8C8C8C" stroke-width=".9"/><circle cx="13" cy="2" r=".9" fill="#FF0000"/><circle cx="5.5" cy="2" r=".9" fill="#FF0000"/></svg></i>';
    case 'suspNote': return '<i class="ic"><svg viewBox="0 0 14 12" width="14" height="12"><path d="M13 2H3" stroke="#FF0000" stroke-width="1.4" stroke-linecap="round"/><rect x=".5" y="5" width="13" height="6.5" fill="#fff" stroke="#9aa3ad"/><rect x="10" y="5" width="3.5" height="6.5" fill="#DAE0E9"/><path d="M.5 8.2h13" stroke="#9aa3ad" stroke-width=".6"/></svg></i>';
    case 'match': return '<i class="ic"><svg viewBox="0 0 14 12" width="14" height="12"><rect x=".5" y=".5" width="13" height="11" fill="#fff" stroke="#9aa3ad"/><rect x=".5" y=".5" width="13" height="3" fill="#CAD0D8"/><rect x="4" y="6.1" width="9.5" height="2.6" fill="#F1F1F1"/><path d="M4 .5v11M4 6.1h9.5M4 8.7h9.5" stroke="#9aa3ad" stroke-width=".6"/><path d="M12.5 4.8h-3M12.5 7.4h-3M12.5 10.1h-3" stroke="#FF0000" stroke-width=".8"/></svg></i>';
    case 'table': return tbl('CAD0D8');
    case 'tableMain': return tbl('CAD0D8', 'DAE0E9');
    case 'tableTop': return '<i class="ic"><svg viewBox="0 0 14 12" width="14" height="12"><rect x=".5" y=".5" width="13" height="11" fill="#fff" stroke="#9aa3ad"/><rect x=".5" y=".5" width="13" height="2.7" fill="#A5AFBF"/><rect x=".5" y="3.2" width="13" height="2.7" fill="#CAD0D8"/><rect x="10" y="5.9" width="3.5" height="5.6" fill="#DAE0E9"/><path d="M.5 3.2h13" stroke="#7f8896" stroke-width=".7"/><path d="M.5 5.9h13M.5 8.7h13M4 3.2v8.3M7 3.2v8.3M10 3.2v8.3" stroke="#9aa3ad" stroke-width=".5"/></svg></i>';
    case 'tablePlain': return tbl(null);
    case 'solTable': return tbl('F1F1F1', 'DAE0E9');
    case 'tfTable': return '<i class="ic"><svg viewBox="0 0 14 12" width="14" height="12"><rect x=".5" y=".5" width="13" height="11" fill="#fff" stroke="#9aa3ad"/><rect x=".5" y=".5" width="13" height="3.7" fill="#F1F1F1"/><rect x=".5" y="7.8" width="13" height="3.7" fill="#F1F1F1"/><path d="M.5 4.2h13M.5 7.8h13M3 .5v11M5.5 .5v11" stroke="#9aa3ad" stroke-width=".6"/><path d="M12.4 2.3h-5M12.4 6h-5M12.4 9.7h-5" stroke="#FF0000" stroke-width=".9"/></svg></i>';
    case 'mcqTable': return '<i class="ic"><svg viewBox="0 0 14 12" width="14" height="12"><rect x=".5" y=".5" width="13" height="11" fill="#fff" stroke="#9aa3ad"/><rect x=".5" y=".5" width="13" height="5.5" fill="#CAD0D8"/><path d="M.5 6h13M3.75 6v5.5M7 6v5.5M10.25 6v5.5" stroke="#9aa3ad" stroke-width=".6"/><path d="M12.4 3.2h-9" stroke="#FF0000" stroke-width=".9"/><circle cx="12" cy="8.8" r="1" fill="none" stroke="#595959" stroke-width=".6"/><circle cx="8.7" cy="8.8" r="1" fill="none" stroke="#595959" stroke-width=".6"/><circle cx="5.5" cy="8.8" r="1" fill="none" stroke="#595959" stroke-width=".6"/><circle cx="2.2" cy="8.8" r="1" fill="none" stroke="#595959" stroke-width=".6"/></svg></i>';
    case 'ab': return '';   // the name itself is the sign: «ⓐ ⓑ»
    case 'qrPic': return '<i class="ic"><svg viewBox="0 0 14 14" width="14" height="14"><rect x=".5" y=".5" width="13" height="13" rx="2.5" fill="#1F71DE"/><rect x="2.5" y="2.5" width="9" height="9" rx="1" fill="#fff"/><path d="M3.5 3.5h2.5v2.5h-2.5zM8 3.5h2.5v2.5H8zM3.5 8h2.5v2.5h-2.5zM8 8h1v1H8zM9.5 9.5h1v1h-1z" fill="#222"/></svg></i>';
    case 'qrlink': return '<i class="ic"><svg viewBox="0 0 14 14" width="14" height="14"><rect x=".5" y=".5" width="13" height="13" rx="2.5" fill="#1F71DE"/><rect x="2.5" y="2.5" width="9" height="7.5" rx="1" fill="#fff"/><path d="M3.5 3.5h2v2h-2zM8.5 3.5h2v2h-2zM3.5 7h2v2h-2zM7 6.8h1v1h-1zM9 8h1.5v1H9z" fill="#222"/><path d="M3 11.6h8" stroke="#fff" stroke-width=".9"/></svg></i>';
    case 'graph': return '<i class="ic"><svg viewBox="0 0 14 12" width="14" height="12"><path d="M1 0v12M4.5 0v12M8 0v12M11.5 0v12M0 1.5h14M0 5h14M0 8.5h14M0 11.5h14" stroke="#c5ccd6" stroke-width=".6"/><path d="M1 10.5C4 10 5 2 8 2s3.5 5 5 6" fill="none" stroke="#1F71DE" stroke-width="1.4" stroke-linecap="round"/></svg></i>';
    case 'grid': return '<i class="ic"><svg viewBox="0 0 14 12" width="14" height="12"><path d="M1 0v12M4.5 0v12M8 0v12M11.5 0v12M0 1.5h14M0 5h14M0 8.5h14M0 11.5h14" stroke="#9aa3ad" stroke-width=".7"/><path d="M8 0v12M0 5h14" stroke="#333" stroke-width=".9"/></svg></i>';
  }
  return '<i style="background:#' + (col || 'FFFFFF') + '"></i>';
}
// one card per group: a coloured strip and the title; every group always open
const GROUP_COL = { 'عناوين': '1F71DE', 'نصوص': '8C8C8C', 'أسئلة': 'FF0000', 'الحلول': '1F71DE', 'إطارات': 'E69138', 'إطارات حول المحدد': 'E69138', 'جداول': '44546A', 'تنسيق جدول محدد': '44546A', 'نهاية الدرس': '7030A0', 'أخرى': '00B050', 'شعر': 'C45A11', 'صور': '8C8C8C', 'ملفات': '000000', 'رموز': '00B050', 'معلق': 'FFC000', 'QR': '44546A' };
function groupCard(where, key, title, col) {
  const d = document.createElement('div'); d.className = 'tgroup';
  d.innerHTML = '<div class="gt"><span class="bar" style="background:#' + (col || GROUP_COL[key] || '9aa3ad') + '"></span><span>' + title + '</span></div>';
  const grid = document.createElement('div'); grid.className = 'tgrid'; d.appendChild(grid);
  return { d, grid };
}
try { localStorage.removeItem('ur-closed'); } catch (e) {}
function buildTemplateList() {
  const host = $('tpls'); host.innerHTML = '';
  const groups = [];
  for (const t of URT.LIST) { let g = groups.find(x => x.name === t.g); if (!g) groups.push(g = { name: t.g, items: [] }); g.items.push(t); }
  for (const g of groups) {
    const { d, grid } = groupCard('ins', g.name, L(g.name, URT.GROUP_EN[g.name] || g.name));
    for (const t of g.items) {
      const b = document.createElement('button'); b.type = 'button'; b.className = 'tbtn'; b.dataset.id = t.id;
      b.title = L(t.full || t.name, t.en); b.innerHTML = iconHtml(t.id, SW[t.id]) + '<span>' + L(t.name, t.en) + '</span>'; tint(b, t.id);
      grid.appendChild(b);
    }
    d.appendChild(grid); host.appendChild(d);
  }
}

// the graph grid chosen while pictures are selected: the grid takes each picture's place and size
// the empty grid drawn over one object (thin filled rectangles grouped), the object parked aside as its hidden original:
// the pair behaves like a solution («إظهار الحلول» → the object, «إخفاء الحلول» → the grid)
async function gridOverShape(ctx, sh, p, W, made) {
  const base = (p.name || '').replace(/ #ursel$/, '').replace(/^UULA Sol(Hidden|View) /, '').replace(/^UULA:[a-z]+\s*/, '') || 'Graph';
  const GG = SG.graphGrid, x0 = p.left, y0 = p.top, w = p.width, h = p.height, step = GG.cell / 12700, T = GG.w / 12700;   // SG 4.4 p.69: boxes of two rows
  const lines = [];
  // each line a very thin filled rectangle (a zero-wide line is tilted by PowerPoint for Mac)
  const add = (l, t, ww, hh) => { const ln = sh.addGeometricShape('Rectangle', { left: l, top: t, width: ww, height: hh }); ln.fill.setSolidColor('#' + GG.color); ln.lineFormat.visible = false; ln.name = 'UULA Graph Grid Line'; lines.push(ln); made.push(ln); };
  // whole square cells, centred on the object, every line ending on the outer frame
  const f = gridFit(w, h, step), gx = x0 + f.ox, gy = y0 + f.oy;
  for (let k = 0; k <= f.nx; k++) add(gx + Math.min(Math.max(k * f.s - T / 2, 0), f.gw - T), gy, T, f.gh);
  for (let k = 0; k <= f.ny; k++) add(gx, gy + Math.min(Math.max(k * f.s - T / 2, 0), f.gh - T), f.gw, T);
  lines.forEach(l => l.load('id')); await ctx.sync();
  const g = sh.addGroup(lines.map(l => l.id)); g.name = 'UULA SolView UULA:graph ' + base; g.load('id');
  await ctx.sync();
  p.name = 'UULA SolHidden UULA:graph ' + base; p.left = x0 + 3 * W;
  await ctx.sync();
  return g;
}
async function gridSelected(id) {
  const n = await run(async ctx => {
    const shapes = ctx.presentation.getSelectedShapes(); shapes.load('items/name,items/type'); await ctx.sync();
    const pics = shapes.items.filter(s => !['TextBox', 'GeometricShape', 'Table', 'Line'].includes(s.type));
    if (!pics.length) return 0;
    pics.forEach(s => { s.name = (s.name || '').replace(/ #ursel$/, '') + ' #ursel'; });
    await ctx.sync();
    return pics.length;
  }).catch(() => 0);
  if (!n) return 0;
  // in place: the grid drawn from lines and grouped; the picture is kept, linked to the grid as a hidden solution
  // («إظهار الحلول» brings the picture back, «إخفاء الحلول» shows the grid again)
  const W = (await getSize()).W;
  const quick = await run(async ctx => {
    const sh = ctx.presentation.slides.getItem(id).shapes;
    sh.load('items/id,items/name,items/left,items/top,items/width,items/height'); await ctx.sync();
    const pics = sh.items.filter(s => / #ursel$/.test(s.name || ''));
    const made = [];
    try {
      const sel = [];
      for (const p of pics) { const g = await gridOverShape(ctx, sh, p, W, made); sel.push(g); }
      try { ctx.presentation.slides.getItem(id).setSelectedShapes(sel.map(g => g.id)); await ctx.sync(); } catch (e) {}
      return pics.length;
    } catch (e) {
      made.forEach(l => { try { l.delete(); } catch (x) {} }); await ctx.sync().catch(() => {});
      return null;
    }
  }).catch(() => null);
  if (quick) return quick;
  const pkg = await UR.openPackage(await exportSlide(id));
  const r = UR.gridOver(pkg);
  if (!r.count) { await clearSel(id); return 0; }
  const newId = await insertAfter(await UR.buildPackage(pkg, r.xml, null), id);
  await deleteSlide(id);
  await run(async ctx => {
    ctx.presentation.setSelectedSlides([newId]); await ctx.sync();
    const sh = ctx.presentation.slides.getItem(newId).shapes; sh.load('items/id,items/name'); await ctx.sync();
    const sel = sh.items.filter(s => / #ursel$/.test(s.name || ''));
    sel.forEach(s => { s.name = s.name.replace(/ #ursel$/, ''); });
    await ctx.sync();
    try { ctx.presentation.slides.getItem(newId).setSelectedShapes(sel.map(s => s.id)); await ctx.sync(); } catch (e) {}
  }).catch(() => {});
  return r.count;
}
// «بصيغة أخرى» (SG 4.4 p.42): the real width of its text from PowerPoint, the box as wide as the text (two lines when
// wider than the room), its right edge kept, the star centred inside it on the right
async function fitOtherForm(ctx, box, star, of) {
  const O = SG.otherForm, maxW = (of.right - UR.M) / PT;
  try {
    box.textFrame.wordWrap = false; box.textFrame.autoSizeSetting = 'AutoSizeShapeToFitText';
    await ctx.sync(); box.load('width'); await ctx.sync();
    const two = box.width > maxW + 0.5;
    box.textFrame.autoSizeSetting = 'AutoSizeNone'; box.textFrame.wordWrap = true;
    box.width = Math.min(box.width, maxW); box.height = (two ? O.h2 : O.h1) / PT;
    box.left = of.right / PT - box.width;
    await ctx.sync();
  } catch (e) {}
  box.load('top,height'); await ctx.sync();
  if (star) { star.left = (of.right - O.star.inset - O.star.w) / PT; star.top = box.top + (box.height - O.star.h / PT) / 2; await ctx.sync(); }
}
// a container chosen while objects are selected: it goes around them (without the template's own text)
async function wrapSelected(id, tid) {
  const n = await run(async ctx => {
    const shapes = ctx.presentation.getSelectedShapes(); shapes.load('items/name'); await ctx.sync();
    if (!shapes.items.length) return 0;
    shapes.items.forEach(s => { s.name = (s.name || '').replace(/ #ursel$/, '') + ' #ursel'; });
    await ctx.sync();
    return shapes.items.length;
  }).catch(() => 0);
  if (!n) return false;
  const pkg = await UR.openPackage(await exportSlide(id));
  let r;
  try { r = UR.wrapBox(pkg, UR.WRAP[tid] || tid); }
  catch (e) { await clearSel(id); throw e; }
  const newId = await insertAfter(await UR.buildPackage(pkg, r.xml, r.rels), id);
  await deleteSlide(id);
  await run(async ctx => {
    const sh = ctx.presentation.slides.getItem(newId).shapes;
    sh.load('items/name,items/left,items/top,items/width,items/height'); await ctx.sync();
    const byIdx = {}; sh.items.forEach((s, k) => { const m = / #ur(\d+)$/.exec(s.name || ''); if (m) byIdx[+m[1]] = k; });
    const sel = r.sel.map(i => byIdx[i]).filter(k => k != null);
    if (r.otherForm && sel.length) { await fitOtherForm(ctx, sh.items[sel[0]], r.icon != null && byIdx[r.icon] != null ? sh.items[byIdx[r.icon]] : null, r.otherForm); sh.items.forEach(x => x.load('left,top,width,height')); await ctx.sync(); }
    // real sizes: the container fits around what it holds
    const y0 = Math.min(...sel.map(k => sh.items[k].top)), y1 = Math.max(...sel.map(k => sh.items[k].top + sh.items[k].height));
    const G = 13.39;
    const bk = byIdx[r.box];
    if (r.cancelled && bk != null) {
      // SG 4.4 p.141–143: on top of the content with its real size, no row above or below (or from the page edge); nothing moves
      const b = sh.items[bk], c = r.cancelled;
      const top = c.top0 ? 0 : y0 - c.padTop / PT, bottom = c.full != null ? c.full / PT : y1 + c.padBot / PT;
      b.top = top; b.height = Math.max(G, bottom - top);
      if (r.icon != null && byIdx[r.icon] != null) { const ic = UR.util.cancelledIcon(0, top * PT, r.W, (bottom - top) * PT), s = sh.items[byIdx[r.icon]]; s.left = ic.x / PT; s.top = ic.y / PT; }
      await ctx.sync();
      ctx.presentation.setSelectedSlides([newId]); await ctx.sync();
      return;
    }
    if (bk != null) { const b = sh.items[bk]; b.top = r.small ? y0 - 4 : y0 - G; b.height = Math.max(r.minH / PT, r.small ? (y1 - y0) + 8 : (y1 - y0) + 3 * G); }
    if (r.icon != null && byIdx[r.icon] != null && !r.small) sh.items[byIdx[r.icon]].top = y0 - G + G - 2;
    if (r.line != null && byIdx[r.line] != null) { const l = sh.items[byIdx[r.line]]; l.top = y0 + 17; l.height = Math.max(G, (y1 - y0) - 17); }
    await ctx.sync();
    sh.items.forEach(s => s.load('left,top,width,height')); await ctx.sync();
    // on the page grid, and what is under it moves with two grid steps
    const H = r.H / PT;
    const rects = sh.items.map((s, k) => ({ key: k, x: s.left * PT, y: s.top * PT, w: s.width * PT, h: s.height * PT,
      fixed: /^UULA (Footer|Watermark)|^CustomPageNumber_/.test((s.name || '').replace(/ #ur\d+$/, '')) || s.top > H - 54 || s.left + s.width <= 0 || s.left >= r.W / PT }));
    const group = [...sel, bk, r.icon != null ? byIdx[r.icon] : null, r.line != null ? byIdx[r.line] : null].filter(k => k != null);
    const mv = UR.reflow(rects, group, { keepX: true, keepY: true, push: true });   // in its place; only what is under it moves down, to make room
    for (const [k, m] of Object.entries(mv)) if (m.y != null) sh.items[+k].top = m.y / PT;
    await ctx.sync();
    ctx.presentation.setSelectedSlides([newId]); await ctx.sync();
  });
  await unmark(newId);
  return true;
}
// the templates that are a table: with a picture or a grouped shape selected alone they go beside it (Zaher
// 2026-12-21: «أي زر جدول… مع صورة محددة يُدرج الجدول بجانبها، مهما كان الجدول ومهما كانت الصورة»)
const TABLE_TPLS = ['table', 'tableMain', 'tableTop', 'tablePlain', 'solTable', 'varsTable'];
async function insertTemplate(tid, beside) {
  if (busy || !supported) return;
  busy = true; lock(); tsay('');
  await snapOp([await currentId().catch(() => null)].filter(Boolean));
  try {
    const id = await currentId();
    if (!id) { tsay(L('حدّد شريحة أولًا.', 'Select a slide first.')); return; }
    let room = null;
    if (beside) {
      await clearSel(id);
      const marked = await run(async ctx => {
        const shapes = ctx.presentation.getSelectedShapes(); shapes.load('items/name'); await ctx.sync();
        shapes.items.forEach(x => { x.name = (x.name || '').replace(/ #ursel$/, '') + ' #ursel'; });
        await ctx.sync(); return shapes.items.length > 0;
      }).catch(() => false);
      room = marked ? UR.picRoom(await UR.openPackage(await exportSlide(id))) : null;
      if (!room || room.none) await clearSel(id);
      if (!room) return false;   // not pictures only: the button's usual way
      if (room.none) { say(L('لا يبقى بجانب الصورة مكان يكفي جدولًا !', 'No room for a table beside the picture!')); return; }
    }
    // «معلّق» over the selection (SG 4.4), built in the slide's XML with its warning icon (suspendSelected is the old way)
    if (tid === 'cancelled' && await wrapSelected(id, tid)) { tsay(L('وُضع «معلّق» فوق العناصر المحددة.', '«Cancelled» was put over the selected objects.')); return; }
    if (tid === 'grid') { const n = await gridSelected(id); if (n) { tsay(n > 1 ? L('وُضعت الشبكة البيانية مكان ' + n + ' صور، كلٌّ بمقاسها.', 'The graph grid replaced ' + n + ' pictures, each at its size.') : L('وُضعت الشبكة البيانية مكان الصورة وبمقاسها.', 'The graph grid replaced the picture, at its size.')); return; } }
    if (UR.WRAP[tid] && await wrapSelected(id, tid)) { tsay(L('وُضعت الحاوية حول العناصر المحددة.', 'The container was put around the selected objects.')); return; }
    const kp = URT.getOpt && URT.getOpt().keepPkg;
    const pkg = kp || await UR.openPackage(await exportSlide(id));
    if (!kp) URT.setOpt({ ltr: subjLtr(), fr: subject === 'french', box: room }); else URT.setOpt({ ltr: subjLtr(), fr: subject === 'french' });   // p.151–152: the QR and «Practice & Succeed» mirrored in English
    if (room) pkg.files.slide = pkg.files.slide.replace(/ #ursel"/g, '"');   // the pictures stay as they are
    let r;
    try { r = URT.apply(pkg, tid); } finally { URT.setOpt({ box: null }); }
    if (room) r.xml = r.xml.replace(/ #ursel"/g, '"');
    const newId = await insertAfter(await UR.buildPackage(pkg, r.xml, r.rels), id);
    await deleteSlide(id);
    // real text heights, then place the template again
    await run(async ctx => {
      const { map } = await shapesByMark(ctx, newId);
      const idx = Array.from({ length: r.count }, (_, k) => r.first + k);
      const texts = idx.filter((i, k) => r.built.shapes[k].t === 'text' && map[i]);
      // (vertical options keep «no wrapping»: each box grows with its own answer)
      texts.forEach(i => { try { map[i].textFrame.autoSizeSetting = 'AutoSizeShapeToFitText'; if (tid !== 'mcqV') map[i].textFrame.wordWrap = true; } catch (e) {} });
      await ctx.sync();
      texts.forEach(i => map[i].load('height'));
      await ctx.sync();
      const heights = r.built.shapes.map((m, k) => { const s = map[r.first + k]; return m.t === 'text' && s ? Math.round(s.height * PT) : null; });
      const pl = URT.place(tid, r.W || pkg.slideW, r.top, r.built, heights);
      if (r.dx) pl.pos.forEach(p => { if (p && p.x != null) p.x += r.dx; });
      pl.pos.forEach((p, k) => {
        const s = map[r.first + k]; if (!s || !p) return;
        if (p.x != null) s.left = p.x / PT; if (p.y != null) s.top = p.y / PT;
        if (p.w != null && p.w > 0) s.width = p.w / PT;
        if (p.h != null && p.h > 0 && r.built.shapes[k].t !== 'text') s.height = p.h / PT;
      });
      await ctx.sync();
      const of = r.built.spec.otherForm;
      if (of) {
        const bk = r.built.shapes.findIndex(m => m.sub === 'otherForm'), ik = r.built.shapes.findIndex(m => m.t === 'pic');
        if (bk >= 0 && map[r.first + bk]) await fitOtherForm(ctx, map[r.first + bk], ik >= 0 ? map[r.first + ik] : null, of);
      }
      // a template that has its own place at the top of the page (the lesson title): what is already on the slide
      // moves down as one piece, under the title with one page-grid line between them — nothing is restyled
      if (URT.spec(tid, pkg.slideW).fixed) {
        const mine = new Set(Object.keys(map).filter(i => +i >= r.first && +i < r.first + r.count).map(i => map[i].id));
        const sh = ctx.presentation.slides.getItem(newId).shapes;
        sh.load('items/id,items/name,items/left,items/top,items/width,items/height'); await ctx.sync();
        const W = pkg.slideW / PT, H = pkg.slideH / PT;
        const rest = sh.items.filter(x => !mine.has(x.id) && !/^UULA (Footer|Watermark)|^CustomPageNumber_/.test((x.name || '').replace(/ #ur\d+$/, '')) && !(x.width > W * 0.85 && x.height > H * 0.6) && x.top < H - 54);
        const onPage = rest.filter(x => x.left < W && x.left + x.width > 0);
        if (onPage.length) {
          // as ↕ leaves it (SG p.22: three guide rows after the lesson name, from the row its text ends on)
          const G = UR.G / PT, Y0 = 22.58, endRow = y => Y0 + Math.max(0, Math.ceil((y - Y0 - 0.3) / G - SG.spacing.overflowRow)) * G;
          const want = endRow(pl.bottom / PT) + ((tid === 'lesson' || tid === 'header') ? SG.spacing.afterLesson : 1) * G;
          const dy = want - Math.min(...onPage.map(x => x.top));
          if (dy > 0.3) { rest.forEach(x => { x.top = x.top + dy; }); r.pushed = true; r.pushOver = Math.max(...onPage.map(x => x.top + x.height)) > H - 54 + 1; await ctx.sync(); }
        }
      }
      // added under the last object: PowerPoint's real heights (a text box grown with its text) can reach lower than the
      // slide's XML says, so the new objects go down until one guide row is free above them (Design test 2026-12-22:
      // «تدرب وتفوق» lay 0.4 cm over the last text box)
      else if (!room && !URT.getOpt().pill) {
        const mine = new Set(Object.keys(map).filter(i => +i >= r.first && +i < r.first + r.count).map(i => map[i].id));
        const sh = ctx.presentation.slides.getItem(newId).shapes;
        sh.load('items/id,items/name,items/left,items/top,items/width,items/height'); await ctx.sync();
        const W = pkg.slideW / PT, H = pkg.slideH / PT;
        const own = sh.items.filter(x => mine.has(x.id)), rest = sh.items.filter(x => !mine.has(x.id) && !/^UULA (Footer|Watermark)|^CustomPageNumber_/.test((x.name || '').replace(/ #ur\d+$/, '')) && !(x.width > W * 0.85 && x.height > H * 0.6) && x.top < H - 54);
        if (own.length && rest.length) {
          const t0 = Math.min(...own.map(x => x.top)), above = rest.filter(x => x.top < t0 - 2);
          const low = above.length ? Math.max(...above.map(x => x.top + x.height)) : -1, want = low + UR.G / PT;
          if (low > 0 && want - t0 > 1) { own.forEach(x => { x.top = x.top + (want - t0); }); pl.bottom += (want - t0) * PT; await ctx.sync(); }
          // then ↕'s own rules between the new objects and the row just above them (Zaher 2026-12-22: an inserted
          // question or frame moved when ↕ was pressed after it): the same functions, so a ↕ afterwards moves nothing
          if (above.length) {
            const lowest = above.reduce((a, b) => (b.top + b.height > a.top + a.height ? b : a));
            const row = above.filter(x => x.top < lowest.top + lowest.height - 0.5 && x.top + x.height > lowest.top + 0.5 && !(x.width < 3 && x.height > H * 0.4) && !/^UULA Column Divider/.test(x.name || ''));
            r.settle = { own: own.map(x => x.id), row: row.map(x => x.id) };
          }
        } else if (own.length) r.settle = { own: own.map(x => x.id), row: [] };
      }
      r.fitsReal = pl.bottom <= pkg.slideH - UR.FOOT;
      ctx.presentation.setSelectedSlides([newId]); await ctx.sync();
      try { ctx.presentation.slides.getItem(newId).setSelectedShapes([]); await ctx.sync(); } catch (e) {}
    });
    await unmark(newId);
    if (r.settle) await settleNew(newId, r.settle).catch(() => {});
    const nm = tplName(tid); if (room) { tsay(L('أُضيف «' + nm[0] + '» بجانب الصورة، يملأ المكان حتى الصورة.', '«' + nm[1] + '» was added beside the picture, filling the room up to it.')); return; }
    if (URT.getOpt().pill) tsay(L('حُوِّل المربع إلى «' + nm[0] + '» في مكانه.', 'The box became a «' + nm[1] + '» in its place.')); else
    tsay(r.fitsReal === false ? L('تمت إضافة «' + nm[0] + '»، لكنه تجاوز أسفل الصفحة.', '«' + nm[1] + '» was added, but it goes past the bottom of the page.') : r.pushed ? (r.pushOver ? L('تمت إضافة «' + nm[0] + '» أعلى الصفحة ونزل المحتوى تحته، لكن المحتوى تجاوز أسفل الصفحة.', '«' + nm[1] + '» was added at the top and the content moved down, but it now goes past the bottom of the page.') : L('تمت إضافة «' + nm[0] + '» أعلى الصفحة، ونزل المحتوى تحته.', '«' + nm[1] + '» was added at the top; the content moved down under it.')) : URT.spec(tid, 6858000).fixed ? L('تمت إضافة «' + nm[0] + '» أعلى الصفحة.', '«' + nm[1] + '» was added at the top.') : L('تمت إضافة «' + nm[0] + '» في الأسفل.', '«' + nm[1] + '» was added at the bottom.'));
  } catch (e) { tsay(L('تعذّرت الإضافة: ', 'Could not insert: ') + errText(e)); }
  finally { busy = false; lock(); }
}

// an inserted template is laid out by ↕ itself (its boxes as boxLayout sets them, the gap above it as spaceSlide
// gives it), only between the new objects and the row above them: nothing else on the slide moves
async function settleNew(id, s) {
  const bx = await boxLayout(id, s.own).catch(() => null);
  const ids = [...s.row, ...s.own];
  if (ids.length > 1) { const r = await spaceSlide(id, ids, bx && bx.boxes); if (r.status !== 'big' && bx && bx.boxes.length) await boxLayout(id, s.own).catch(() => null); }
  await run(async ctx => { try { ctx.presentation.slides.getItem(id).setSelectedShapes([]); await ctx.sync(); } catch (e) {} });
}

// ---------- one object at a time ----------
const ROLES = [
  { g: 'عناوين', ge: 'Headings', items: [['chapter', 'عنوان الوحدة', 'A6A6A6'], ['lesson', 'عنوان الدرس', '1F71DE'], ['topic', 'عنوان موضوع', '000000']] },
  { g: 'نصوص', ge: 'Text', items: [['body', 'فقرة شرح', 'FFFFFF'], ['bullets', 'نقاط مرقّمة', 'FFFFFF']] },
  { g: 'أسئلة', ge: 'Questions', items: [['qhead', 'عنوان الأسئلة', 'FF0000'], ['question', 'نص السؤال', 'FF0000'], ['choice', 'خيارات السؤال', 'FFFFFF']] },
  { g: 'الحلول', ge: 'Solutions', items: [['answer', 'حل السؤال', '1F71DE'], ['correct', 'الخيار الصحيح', '2070DF']] },
  { g: 'إطارات حول المحدد', ge: 'Frames around the selection', items: [['note', 'ملاحظة', 'FBEBD3'], ['quote', 'نص مقتطف', 'E1EFD8'], ['def', 'تعريف', 'E1EFD8'], ['formula', 'قوانين', 'D3E4F5'], ['other', 'صيغة أخرى', 'FBEBD3'], ['activity', 'نشاط', 'F1F1F1'], ['mars', 'من المريخ', 'F1F1F1'], ['cancelled', 'معلّق', 'FFFFFF']] },
  { g: 'تنسيق جدول محدد', ge: 'Selected table', items: [['table', 'جدول برأس', 'CAD0D8'], ['tableMain', 'رأس وعمود رئيسي', 'DAE0E9'], ['tableTop', 'رأس علوي', 'A5AFBF'], ['tablePlain', 'جدول بلا رأس', 'F1F1F1']] }
];
// the same buttons beside «Hide solutions» only mark: the colour stays as it is (colours are set in «Format»)
const SOL_TIP = {
  answer: ['● ← حل يُخفى مع «إخفاء الحلول» · الجدول يصير أزرق', '● → a solution hidden by «Hide solutions» · a table turns blue'],
  correct: ['● حدّد الخيار الصحيح ← حرفه في دائرة مملوءة', '● Select the correct choice → its letter in a filled circle'],
  given: ['● ← جزء من السؤال: يبقى ظاهرًا', '● → part of the question: stays visible'],
  graph: ['● ← حل بياني: شبكة فارغة مكانه عند الإخفاء', '● → graph solution: an empty grid in its place when hidden']
};
// what each button does (shown when the pointer rests on it)
const ROLE_TIP = {
  chapter: ['اسم الوحدة أعلى الصفحة (رمادي صغير)', 'Unit name at the top (small gray)'],
  lesson: ['اسم الدرس أعلى الصفحة (أزرق كبير)', 'Lesson name at the top (large blue)'],
  topic: ['عنوان موضوع داخل الدرس (أسود عريض)', 'A topic heading inside the lesson (bold black)'],
  body: ['فقرة شرح عادية بخط المذكرة', 'A normal paragraph in the booklet font'],
  bullets: ['قائمة نقاط، كل سطر نقطة', 'A bullet list, one point per line'],
  qhead: ['عنوان الأسئلة: أحمر عريض، وأسود عريض إذا اكتمل السؤال بدونه (أجب عن…، السؤال الأول)', 'Questions heading: bold red; bold black when the questions are complete without it'],
  question: ['نص السؤال مع علامة السؤال الحمراء', 'Question text with the red question mark'],
  choice: ['يحوّل المحدد إلى خيارات سؤال اختيار من متعدد (ⓐ ⓑ ⓒ ⓓ)', 'Turns the selection into the options of a multiple-choice question (ⓐ ⓑ ⓒ ⓓ)'],
  answer: ['يعلّم المحدد كحل ويلوّن نصه بالأزرق، فيُخفى عند «إخفاء الحلول». لا يتحرك شيء في الشريحة.', 'Marks the selection as a solution and colours its text blue, so «Hide solutions» hides it. Nothing on the slide moves.'],
  correct: ['حرف الخيار الصحيح يصير أبيض على تظليل أزرق في مكانه (واضح حتى في الطباعة بالأبيض والأسود)، ويعود حرفًا عاديًا عند «إخفاء الحلول». مع تحديد مربع: هذا المربع فقط. بدون تحديد: كل الخيارات المميزة سابقًا كصحيحة (أو حرفها أزرق) في الشرائح المحددة دفعة واحدة.', 'The correct choice\'s letter turns white on a blue highlight in place (clear even in black-and-white print) and turns back to a plain letter when solutions are hidden. With a box selected: that box only. Nothing selected: every choice marked correct before (or with a blue letter) on the selected slides, at once.'],
  given: ['شكل أو نص من السؤال نفسه: يبقى ظاهرًا عند «إخفاء الحلول» حتى لو كان أزرق', 'A shape or text that belongs to the question: it stays when solutions are hidden, even if blue'],
  note: ['إطار ملاحظة حول ما حددته (مربع أو أكثر)', 'A note frame around the selection'],
  quote: ['إطار نص مقتطف حول ما حددته', 'A quote frame around the selection'],
  def: ['إطار تعريف حول ما حددته', 'A definition frame around the selection'],
  formula: ['إطار قوانين حول ما حددته', 'A formulas frame around the selection'],
  other: ['إطار صغير «صيغة أخرى» حول ما حددته', 'A small «other form» frame around the selection'],
  activity: ['إطار نشاط حول ما حددته', 'An activity frame around the selection'],
  mars: ['إطار «من المريخ» حول ما حددته', 'A «from Mars» frame around the selection'],
  cancelled: ['إطار «معلّق» حول ما حددته: إطار أصفر، والمحتوى تحته باهت، وفي وسطه «مـعـلـق» مع مثلث التحذير.', 'A «suspended» frame around the selection: yellow frame, the content faded under it, «suspended» with the warning triangle in the middle.'],
  table: ['حدّد جدولًا: صف رأس رمادي وصفوف متبادلة', 'Select a table: gray header row, alternating rows'],
  tableMain: ['حدّد جدولًا: صف رأس وعمود أول رئيسي', 'Select a table: header row and a main first column'],
  tablePlain: ['حدّد جدولًا: بلا صف رأس، صفوف متبادلة', 'Select a table: no header row, alternating rows']
};
const FRAME_ROLES = ['note', 'quote', 'def', 'formula', 'other', 'activity', 'mars'];
const ROLE_EN = { chapter: 'Unit title', lesson: 'Lesson title', topic: 'Topic heading', body: 'Paragraph', bullets: 'Bullet list', qhead: 'Questions heading', question: 'Question text', answer: 'Solution', choice: 'Choices',
  correct: 'Correct choice', given: 'Part of question', graph: 'Graph solution', note: 'Note', quote: 'Quote', def: 'Definition', formula: 'Formulas', other: 'Other form', activity: 'Activity', mars: 'From Mars', cancelled: 'Suspended', table: 'With header', tableMain: 'Header + main column', tablePlain: 'No header' };
function mergedBtn(it) {
  const b = document.createElement('button'); b.type = 'button'; b.className = 'tbtn'; b.dataset.item = it.id;
  if (it.role) b.dataset.role = it.role; if (it.tpl) b.dataset.id = it.tpl;
  b.title = mergedTip(it); b.innerHTML = iconHtml(it.tpl === 'header' ? 'lesson' : it.id, it.col) + '<span>' + L(it.ar, it.en) + '</span>';
  tint(b, it.id);
  // a role without a template (or «QR برابط») only converts the selection; the rest also insert with nothing selected
  return btnKind(b, !((it.role && !it.tpl) || it.id === 'qrlink'));
}
// the kind of a button, seen at a glance (Zaher 2026-12-21): insert or convert = solid border and a small ＋ in its
// corner; convert only (needs a selection) = dotted border and a small ⇄. The tip starts with the kind too
function btnKind(b, insert) {
  b.classList.add(insert ? 'kIns' : 'kConv');
  b.title = (insert ? L('إدراج أو تحويل', 'Insert or convert') : L('تحويل فقط', 'Convert only')) + ' · ' + b.title;
  return b;
}
// direction of multiple-choice options: auto / right-to-left / left-to-right (kept in the file)
let mcqDir = 'rtl';   // no «automatic» any more (Zaher 2026-12-15): right-to-left or left-to-right only
function dirSeg() {
  // one button that turns on each press: right-to-left ⇄ left-to-right (Zaher 2026-12-15: one button, no automatic)
  const d = document.createElement('button'); d.type = 'button'; d.className = 'cyc dirseg';
  d.addEventListener('click', async e => {
    e.stopPropagation();
    const v = DIR_ORDER[(DIR_ORDER.indexOf(mcqDir) + 1) % DIR_ORDER.length];
    setMcqDir(v, true);
    // an objective table selected (or the cursor in one of its rows): it turns to this direction now
    flipTablePress(v);
  });
  paintCyc(d, mcqDir, DIR_IC, DIR_TIP); return d;
}
const DIR_ORDER = ['rtl', 'ltr'];
const AUTO_IC = '<svg viewBox="0 0 16 16" width="15" height="15" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M8 2.5l1.3 3.2 3.2 1.3-3.2 1.3L8 11.5 6.7 8.3 3.5 7l3.2-1.3z"/></svg>';
const DIR_IC = { auto: AUTO_IC,
  rtl: '<svg viewBox="0 0 18 14" width="17" height="13" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><circle cx="14" cy="7" r="3"/><path d="M9 7H2M4.5 4.5L2 7l2.5 2.5"/></svg>',
  ltr: '<svg viewBox="0 0 18 14" width="17" height="13" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><circle cx="4" cy="7" r="3"/><path d="M9 7h7M13.5 4.5L16 7l-2.5 2.5"/></svg>' };
const DIR_TIP = { rtl: ['○← من اليمين · اضغط ← من اليسار', '○← From the right · press → from the left'], ltr: ['→○ من اليسار · اضغط ← من اليمين', '→○ From the left · press → from the right'] };
// paint a cycling button with its current state: its sign and its tip
function paintCyc(b, v, ic, tip) {
  b.dataset.v = v; b.innerHTML = ic[v]; b.title = L(tip[v][0], tip[v][1]);
}
// flip an objective table: the whole table when it is selected, only the row of the cursor when typing in a choice row
// the number of letters in all the table cells of a slide, as PowerPoint shows them; null if the API cannot read them
async function liveTblText(id) {
  return run(async ctx => {
    const sh = ctx.presentation.slides.getItem(id).shapes; sh.load('items/type'); await ctx.sync();
    const cells = [];
    for (const x of sh.items.filter(x => x.type === 'Table')) {
      const t = x.getTable(); t.load('rowCount,columnCount'); await ctx.sync();
      for (let r = 0; r < t.rowCount; r++) for (let c = 0; c < t.columnCount; c++) { const cl = t.getCellOrNullObject(r, c); cl.load('text'); cells.push(cl); }
    }
    await ctx.sync();
    return cells.reduce((n, cl) => n + (cl.isNullObject ? 0 : String(cl.text || '').replace(/[\s\u200e\u200f\u2063]/g, '').length), 0);
  }).catch(() => null);
}
async function flipTablePress(dir) {
  if (busy || !supported || isWord) return;
  busy = true; lock();
  let slideId = null;
  try {
    const st = await run(async ctx => {
      const slides = ctx.presentation.getSelectedSlides(); slides.load('items/id');
      const shapes = ctx.presentation.getSelectedShapes(); shapes.load('items/name,items/type'); await ctx.sync();
      if (!slides.items.length) return null;
      const tables = shapes.items.filter(x => x.type === 'Table');
      // the row to flip: the text selected in it, only READ (never write into the selection: on real PowerPoint that
      // emptied every cell, equations included — Zaher 2026-12-10). A bare cursor or the whole table → the whole table
      let selText = '';
      if (!shapes.items.length || tables.length) {
        try { const tr = ctx.presentation.getSelectedTextRange(); tr.load('text'); await ctx.sync(); if (tr && !tr.isNullObject) selText = tr.text || ''; } catch (e) {}
      }
      if (!tables.length && !selText.trim()) return null;
      tables.forEach(x => { x.name = (x.name || '').replace(/ #ursel$/, '') + ' #ursel'; });
      await ctx.sync();
      return { id: slides.items[0].id, selText };
    }).catch(() => null);
    if (!st) return;
    slideId = st.id;
    await snapOp([slideId]);
    const pkg = await UR.openPackage(await exportSlide(slideId));
    const r = UOBJ.flip(pkg, dir, { selText: st.selText });
    if (!r.count) { await clearSel(slideId); slideId = null; return; }
    // a guard: flipping only moves cells, so the slide keeps all its text; if any is lost, nothing changes
    const txtLen = x => (x.match(/<(?:a|m):t(?:\s[^>]*)?>[^<]*</g) || []).join('').replace(/<[^>]*>|[\s\u200e\u200f\u2063<]/g, '').length;
    if (txtLen(r.xml) < txtLen(pkg.files.slide)) { await clearSel(slideId); slideId = null; say(L('لم يُقلب الجدول: كان سيضيع بعض النص!', 'Not flipped: some text would be lost!')); return; }
    // the live text of the slide's tables, read in PowerPoint itself (null where it cannot be read)
    const before = await liveTblText(slideId);
    const newId = await insertAfter(await UR.buildPackage(pkg, r.xml, null), slideId);
    // a second guard, in PowerPoint: the new slide must show all the text of the old one, else it goes and the old stays
    const after = await liveTblText(newId);
    if (before != null && after != null && after < before) {
      await deleteSlide(newId).catch(() => {}); await clearSel(slideId);
      await run(async ctx => { ctx.presentation.setSelectedSlides([slideId]); await ctx.sync(); }).catch(() => {});
      slideId = null;
      say(L('لم يُقلب الجدول: كان سيضيع بعض النص! ', 'Not flipped: some text would be lost! ') + '(' + before + ' → ' + after + ', xml ' + txtLen(pkg.files.slide) + ')');
      return;
    }
    await deleteSlide(slideId); slideId = null;
    await run(async ctx => {
      ctx.presentation.setSelectedSlides([newId]); await ctx.sync();
      const sh = ctx.presentation.slides.getItem(newId).shapes; sh.load('items/id,items/name'); await ctx.sync();
      const ids = sh.items.filter(x => r.tables.some(i => new RegExp(' #ur' + i + '$').test(x.name || ''))).map(x => x.id);
      sh.items.forEach(x => { if (/ #ursel$/.test(x.name || '')) x.name = x.name.replace(/ #ursel$/, ''); }); await ctx.sync();
      try { ctx.presentation.slides.getItem(newId).setSelectedShapes(ids); await ctx.sync(); } catch (e) {}
    }).catch(() => {});
    await unmark(newId);
    say((r.rowOnly ? L('قُلب اتجاه الصف', 'The row was flipped') : L('قُلب اتجاه الجدول', 'The table was flipped')) + (dir === 'rtl' ? L(' إلى: من اليمين لليسار.', ' to right-to-left.') : L(' إلى: من اليسار لليمين.', ' to left-to-right.')));
  } catch (e) { if (slideId) await clearSel(slideId); say(L('تعذّر قلب الاتجاه: ', 'Could not flip: ') + errText(e)); }
  finally { busy = false; lock(); }
}
// the letters of the objective tables: auto (as the booklet) / Arabic أ ب ج د / Latin a b c d — apart from the direction
let objLet = 'ar';    // no «automatic» any more (Zaher 2026-12-15): أ or a only
function letSeg() {
  // one button that turns on each press: أ ⇄ a (Zaher 2026-12-15: no automatic)
  const d = document.createElement('button'); d.type = 'button'; d.className = 'cyc dirseg letseg';
  d.addEventListener('click', e => { e.stopPropagation(); setObjLet(LET_ORDER[(LET_ORDER.indexOf(objLet) + 1) % LET_ORDER.length], true); });
  paintCyc(d, objLet, LET_IC, LET_TIP); return d;
}
const LET_ORDER = ['ar', 'lat'];
const LET_IC = { auto: AUTO_IC, ar: '<b style="font-size:13px;font-weight:600">أ</b>', lat: '<b style="font-size:13px;font-weight:600">a</b>' };
const LET_TIP = { ar: ['أ ب ج د · اضغط ← a b c d', 'أ ب ج د · press → a b c d'], lat: ['a b c d · اضغط ← أ ب ج د', 'a b c d · press → أ ب ج د'] };
function setObjLet(v, store) {
  if (!LET_ORDER.includes(v)) v = 'ar';   // an old saved «auto» → أ
  objLet = v;
  document.querySelectorAll('.letseg').forEach(b => paintCyc(b, v, LET_IC, LET_TIP));
  if (store) keepOpt('urObjLet', v);
}
// «ⓐ ⓑ»: the answer circles as text — two text boxes «ⓐ» and «ⓑ», as far apart as four spaces. Nothing selected: inserted under the
// last object; drawn shapes selected: replaced by it in their place (one box per line of shapes)
const AB_TEXT = 'ⓐ    ⓑ';
async function abPress() {
  if (busy || !supported) return;
  busy = true; lock();
  const id = await currentId().catch(() => null);
  await snapOp(id ? [id] : []);
  try {
    if (!id) { say(L('حدّد شريحة أولًا.', 'Select a slide first.')); return; }
    const top = await (async () => { const pkg = await UR.openPackage(await exportSlide(id)); return URT.freeTop(pkg, 1).top / PT; })().catch(() => 60);
    const n = await run(async ctx => {
      const ss = ctx.presentation.getSelectedShapes(); ss.load('items/id,items/left,items/top,items/width,items/height'); await ctx.sync();
      const sh = ctx.presentation.slides.getItem(id).shapes;
      // the places: shapes that overlap in height make a line; in a line, shapes close to each other make one place
      // (two pairs side by side → two places); each place gets its own box where the shapes were
      const lines = [];
      for (const s of [...ss.items].sort((a, b) => a.top - b.top)) {
        const ln = lines.find(l => l.some(o => Math.min(o.top + o.height, s.top + s.height) - Math.max(o.top, s.top) > Math.min(o.height, s.height) * 0.3));
        if (ln) ln.push(s); else lines.push([s]);
      }
      const spots = [];
      for (const ln of lines) {
        ln.sort((a, b) => a.left - b.left);
        let cur = null;
        for (const s of ln) {
          const near = cur && s.left - cur.r < Math.max(24, 1.5 * Math.max(...cur.shapes.map(o => o.width), s.width)) && cur.shapes.length < 2;
          if (near) { cur.l = Math.min(cur.l, s.left); cur.r = Math.max(cur.r, s.left + s.width); cur.t = Math.min(cur.t, s.top); cur.b = Math.max(cur.b, s.top + s.height); cur.shapes.push(s); }
          else { cur = { l: s.left, r: s.left + s.width, t: s.top, b: s.top + s.height, shapes: [s] }; spots.push(cur); }
        }
      }
      if (!spots.length) spots.push({ l: 36, r: 110, t: top, b: top + 20, shapes: [] });
      const made = [];
      // two text boxes, «ⓐ» and «ⓑ», with the same gap as «ⓐ    ⓑ» (four spaces) in one box: the gap is measured once
      // from a hidden sample (the whole pair, minus the two letters alone)
      const style = t => {
        try {
          const tf = t.textFrame; tf.wordWrap = false; tf.autoSizeSetting = 'AutoSizeShapeToFitText';
          tf.leftMargin = 0; tf.rightMargin = 0; tf.topMargin = 0; tf.bottomMargin = 0; tf.verticalAlignment = 'Middle';
          tf.textRange.font.size = 12; tf.textRange.font.color = '#000000'; tf.textRange.paragraphFormat.horizontalAlignment = 'Left';
        } catch (e) {}
        return t;
      };
      const probe = [AB_TEXT, 'ⓐ', 'ⓑ'].map(x => style(sh.addTextBox(x, { left: -400, top: -400, width: 80, height: 20 })));
      await ctx.sync();
      probe.forEach(t => t.load('width')); await ctx.sync();
      let gap = probe[0].width - probe[1].width - probe[2].width;
      if (!(gap > 2 && gap < 60)) gap = 13;
      probe.forEach(t => t.delete());
      for (const p of spots) {
        const h = 20, y = (p.t + p.b) / 2 - h / 2;
        const a = style(sh.addTextBox('ⓐ', { left: p.l, top: y, width: 14, height: h })); a.name = 'UULA ab a';
        await ctx.sync(); a.load('left,width'); await ctx.sync();
        const b = style(sh.addTextBox('ⓑ', { left: a.left + a.width + gap, top: y, width: 14, height: h })); b.name = 'UULA ab b';
        made.push(a, b);
      }
      await ctx.sync();
      spots.forEach(p => p.shapes.forEach(s => s.delete()));
      made.forEach(t => t.load('id')); await ctx.sync();
      try { ctx.presentation.slides.getItem(id).setSelectedShapes(made.map(t => t.id)); await ctx.sync(); } catch (e) {}
      return { boxes: made.length / 2, replaced: spots.reduce((k, p) => k + p.shapes.length, 0) };
    });
    say(n.replaced ? L('استُبدلت الأشكال المحددة بمربعي «ⓐ» و«ⓑ»' + (n.boxes > 1 ? ' (' + n.boxes + ' أزواج)' : '') + '.', 'The selected shapes were replaced by the «ⓐ» and «ⓑ» boxes' + (n.boxes > 1 ? ' (' + n.boxes + ' pairs)' : '') + '.') : L('تمت إضافة مربعي «ⓐ» و«ⓑ» في الأسفل.', 'The «ⓐ» and «ⓑ» boxes were added at the bottom.'));
  } catch (e) { say(L('تعذّر: ', 'Could not: ') + errText(e)); }
  finally { busy = false; lock(); }
}
// «QR برابط»: the QR picture becomes the page's small QR and opens the address written beside it; the address goes
async function qrPress() {
  if (busy || !supported) return;
  busy = true; lock(); res.innerHTML = '';
  const ids = await selIds().catch(() => []);
  await snapOp(ids);
  try {
    if (!ids.length) { say(L('حدّد شريحة أولًا.', 'Select a slide first.')); return; }
    // one slide: the selected picture / address count; several slides: every address with its nearest picture
    if (ids.length === 1) await run(async ctx => {
      const ss = ctx.presentation.getSelectedShapes(); ss.load('items/name'); await ctx.sync();
      ss.items.forEach(x => { x.name = (x.name || '').replace(/ #ursel$/, '') + ' #ursel'; }); await ctx.sync();
    }).catch(() => {});
    let pics = 0, slides = 0, noUrl = 0, noPic = 0;
    const keep = [];
    for (let k = 0; k < ids.length; k++) {
      const id = ids[k];
      prog(k / ids.length); if (ids.length > 1) say(L('QR برابط ', 'Linked QR ') + (k + 1) + L(' من ', ' of ') + ids.length + '…');
      try {
        const pkg = await UR.openPackage(await exportSlide(id));
        const r = UR.qrLink(pkg, { ltr: subjLtr() });
        if (!r.count) { await clearSel(id); if (!r.urls) noUrl++; else noPic++; keep.push(id); continue; }
        const newId = await insertAfter(await UR.buildPackage(pkg, r.xml, r.rels), id);
        await deleteSlide(id);
        await clearSel(newId); await unmark(newId);
        keep.push(newId); pics += r.count; slides++;
      } catch (e) { keep.push(id); line('err', '✗ ' + esc(errText(e))); }
    }
    prog(null);
    await run(async ctx => { ctx.presentation.setSelectedSlides(keep); await ctx.sync(); }).catch(() => {});
    if (!pics) {
      say(noPic ? L('لم أجد صورة QR بجانب الرابط.', 'No QR picture beside the address.') : L('لم أجد رابطًا مكتوبًا ' + (ids.length > 1 ? 'في الشرائح المحددة' : 'في الشريحة') + ' (يبدأ بـ https:// أو www).', 'No written address on the ' + (ids.length > 1 ? 'selected slides' : 'slide') + ' (starting with https:// or www).'));
      return;
    }
    if (ids.length > 1 && slides < ids.length) line('', L('• شرائح بلا رابط مكتوب أو بلا صورة QR بقيت كما هي: ', '• Slides with no written address or QR picture stayed as they were: ') + (ids.length - slides) + '.');
    say(ids.length > 1 ? L('رُبطت ' + pics + ' صور QR بروابطها في ', pics + ' QR pictures were linked in ') + (lang !== 'en' && slides === 2 ? 'شريحتين' : cnt(slides)) + L('، وحُذفت الروابط المكتوبة.', '; the written addresses were removed.')
      : pics > 1 ? L('رُبطت ' + pics + ' صور QR بروابطها وحُذفت الروابط المكتوبة.', pics + ' QR pictures were linked and the written addresses removed.')
      : L('صُغّرت صورة الـQR ونُقلت إلى الهامش الأيسر وحافتها العلوية في مكانها، وصارت تفتح الرابط عند الضغط عليها، وحُذف الرابط المكتوب.', 'The QR picture was resized onto the left margin, its top edge kept; a click on it opens the address, and the written address was removed.'));
  } catch (e) { prog(null); say(L('تعذّر: ', 'Could not: ') + errText(e)); }
  finally { busy = false; lock(); }
}
// objective questions in a table (UOBJ): nothing selected → a new table under the last object; a selection → its
// statements (true / false) or its question and options (choices) move into the table, in their place
async function lastNumPrev(id) {
  try {
    const prev = await run(async ctx => { const sl = ctx.presentation.slides; sl.load('items/id'); await ctx.sync(); const k = sl.items.findIndex(x => x.id === id); return k > 0 ? sl.items[k - 1].id : null; });
    if (!prev) return { n: 0, xml: '' };
    const pk = await UR.openPackage(await exportSlide(prev));
    return { n: UOBJ.lastNum(pk.files.slide), xml: pk.files.slide };
  } catch (e) { return { n: 0, xml: '' }; }
}
// a selection, one change made in place on the slide (or the slide rebuilt when that fails); fn(pkg) → { xml, count }
async function slideEdit(fn, mark) {
  let slideId = await currentId();
  if (!slideId) { say(L('حدّد شريحة أولًا.', 'Select a slide first.')); return null; }
  await snapOp([slideId]);
  if (mark) {
    await clearSel(slideId);
    await run(async ctx => { const sh = ctx.presentation.getSelectedShapes(); sh.load('items/name'); await ctx.sync(); sh.items.forEach(x => { x.name = (x.name || '').replace(/ #ursel$/, '') + ' #ursel'; }); await ctx.sync(); }).catch(() => {});
  }
  const pkg = await UR.openPackage(await exportSlide(slideId));
  const r = fn(pkg);
  if (!r.count) { if (mark) await clearSel(slideId); return r; }
  let newId = slideId;
  if (!(await UQ.apply(slideId, pkg.files.slide, r.xml, exportSlide).catch(() => false))) {
    newId = await insertAfter(await UR.buildPackage(pkg, r.xml, null), slideId);
    await deleteSlide(slideId);
  }
  await run(async ctx => { ctx.presentation.setSelectedSlides([newId]); await ctx.sync(); }).catch(() => {});
  return r;
}
// «عمودان بفاصل» with objects selected: the booklet's blue column line in the widest empty strip between them
async function dividerPress() {
  if (busy || !supported) return;
  busy = true; lock();
  try {
    const r = await slideEdit(pkg => URT.divider(pkg), true); if (!r) return;
    if (!r.count) { say(r.why === 'gap' ? L('لا يوجد فراغ بين العناصر المحددة لوضع الخط !', 'There is no gap between the selected objects for the line !') : L('حدّد عنصرين أو أكثر (عمودين) أولًا !', 'Select two or more objects (two columns) first !')); return; }
    say(r.count > 1 ? L('وُضعت ' + r.count + ' خطوط فاصلة زرقاء بين الأعمدة المحددة.', r.count + ' blue column lines were put between the selected columns.') : r.replaced ? L('نُقل الخط الفاصل إلى وسط الفراغ بين المحدد.', 'The column line moved to the middle of the gap.') : L('وُضع خط فاصل أزرق بين العناصر المحددة.', 'A blue column line was put between the selected objects.'));
  } catch (e) { say(L('تعذّر: ', 'Could not: ') + errText(e)); }
  finally { busy = false; lock(); }
}
// «ملاحظة: التمرين الموضوعي n معلق» above the answer table of the slide
async function suspNotePress() {
  if (busy || !supported) return;
  busy = true; lock();
  try {
    const r = await slideEdit(pkg => URT.suspNote(pkg), false); if (!r) return;
    if (!r.count) { say(L('لا يوجد جدول حل في هذه الشريحة: أضف «جدول الحل» أولًا !', 'No answer table on this slide: add the «Answer table» first !')); return; }
    say((r.miss.length ? L('أُضيفت الملاحظة: ' + r.miss.join(' ، ') + (r.miss.length > 1 ? ' معلقة' : ' معلق'), 'Note added: ' + r.miss.join(', ') + ' suspended')
      : L('أُضيفت الملاحظة، لكن جدول الحل بلا أرقام ناقصة: اكتب الرقم مكان n', 'Note added, but the answer table has no missing numbers: type the number for n'))
      + (r.over ? L('، وجدول الحل تجاوز أسفل الصفحة.', ', and the answer table goes past the bottom.') : '.'));
  } catch (e) { say(L('تعذّر: ', 'Could not: ') + errText(e)); }
  finally { busy = false; lock(); }
}
async function objPress(kind) {
  if (busy || !supported) return;
  busy = true; lock();
  const nm = kind === 'tf' ? L('جدول صح وخطأ', 'true/false table') : kind === 'match' ? L('جدول توصيل', 'matching table') : L('جدول اختيارات', 'choice table');
  let slideId = null, marked = false;
  try {
    slideId = await currentId();
    if (!slideId) { say(L('حدّد شريحة أولًا.', 'Select a slide first.')); return; }
    await snapOp([slideId]);
    if (selNow) {
      await clearSel(slideId);              // old selection marks (from an earlier version) must not count as selected
      marked = await run(async ctx => {
        const shapes = ctx.presentation.getSelectedShapes(); shapes.load('items/name'); await ctx.sync();
        shapes.items.forEach(x => { x.name = (x.name || '').replace(/ #ursel$/, '') + ' #ursel'; });
        await ctx.sync(); return shapes.items.length > 0;
      }).catch(() => false);
    }
    const pkg = await UR.openPackage(await exportSlide(slideId));
    // KSA (SG 4.4 p.138): the questions of each lesson are numbered from 1, so a slide that opens a lesson starts again
    const lessonHere = subject === 'ksa' && /name="UULA:lesson|name="UULA header|sz="2200"/.test(pkg.files.slide);
    const needPrev = !lessonHere && !UOBJ.lastNum(pkg.files.slide);
    const pv = needPrev ? await lastNumPrev(slideId) : { n: 0, xml: '' };
    let r;
    // a picture or a grouped shape selected alone (Zaher 2026-12-21): a new table beside it, as wide as the room
    const room = marked ? UR.picRoom(pkg) : null;
    if (room && room.none) { await clearSel(slideId); slideId = null; say(L('لا يبقى بجانب الصورة مكان يكفي جدولًا !', 'No room for a table beside the picture!')); return; }
    if (room) { r = UOBJ.insert(pkg, kind, { dir: mcqDir, letters: objLet, prevNum: pv.n, prevXml: pv.xml, box: room }); marked = false; }
    else if (marked) {
      r = UOBJ.convert(pkg, kind, { dir: mcqDir, letters: objLet, prevNum: pv.n, prevXml: pv.xml });
      if (!r.count && r.why === 'insert') { await clearSel(slideId); marked = false; r = UOBJ.insert(await UR.openPackage(await exportSlide(slideId)), kind, { dir: mcqDir, letters: objLet, prevNum: pv.n, prevXml: pv.xml }); }
      if (marked && !r.count) {
        await clearSel(slideId); slideId = null;
        say(r.why === 'table' ? L('لم أجد في الجدول المحدد ما يناسب ' + nm + ' !', 'Nothing in the selected table fits a ' + nm + ' !')
          : L('حدّد ' + (kind === 'tf' ? 'العبارات' : 'السؤال وخياراته') + ' أولًا', 'Select the ' + (kind === 'tf' ? 'statements' : 'question and its options') + ' first') + ' !');
        return;
      }
    } else r = UOBJ.insert(pkg, kind, { dir: mcqDir, letters: objLet, prevNum: pv.n, prevXml: pv.xml });
    const newId = await insertAfter(await UR.buildPackage(pkg, r.xml, null), slideId);
    await deleteSlide(slideId); slideId = null;
    let over = false, settle = null;
    await run(async ctx => {
      const sh = ctx.presentation.slides.getItem(newId).shapes;
      sh.load('items/id,items/name,items/left,items/top,items/width,items/height'); await ctx.sync();
      const byIdx = {}; sh.items.forEach((s, k) => { const m = / #ur(\d+)$/.exec(s.name || ''); if (m) byIdx[+m[1]] = k; });
      const parts = (r.parts || [r]).map(q => ({ q, tk: byIdx[q.table] })).filter(x => x.tk != null);
      if (!parts.length) return;
      const tk = parts[0].tk, t = sh.items[tk];
      // several question tables: one under another, half a line apart, by their real heights (PowerPoint grows a row that
      // needs more room); each table's pictures go with it; the circles stay in the middle of their options row
      const d = UOBJ.CIRC_D / PT;
      let y = null;
      for (const { q, tk: k } of parts) {
        const tb = sh.items[k];
        // only pushed down when it would overlap the one above; a picture beside a table never moves (Zaher), only the
        // pictures inside its cells go with it
        if (y != null && tb.top < y - 0.1) { const dy = y - tb.top; tb.top = y; q.pics.forEach(i => { const j = byIdx[i]; if (j == null) return; const pc = sh.items[j]; if (pc.left >= tb.left - 1 && pc.left + pc.width <= tb.left + tb.width + 1) pc.top += dy; }); }
        q.circles.forEach((i, j) => { const c = byIdx[i]; if (c != null) sh.items[c].top = tb.top + tb.height - (q.circlesFB[j] || 0) / PT - d / 2; });
        // the next table under this one, or under its picture when the picture beside it reaches lower
        const bottoms = [tb.top + tb.height, ...q.pics.map(i => byIdx[i]).filter(j => j != null).map(j => sh.items[j].top + sh.items[j].height)];
        y = Math.max(...bottoms) + (r.gap || 0) / PT;
      }
      await ctx.sync();
      // what is under it moves down to make room (the table itself stays in its place)
      const H = pkg.slideH / PT, W = pkg.slideW / PT;
      const rects = sh.items.map((s, k) => ({ key: k, x: s.left * PT, y: s.top * PT, w: s.width * PT, h: s.height * PT,
        fixed: /^UULA (Footer|Watermark)|^CustomPageNumber_/.test((s.name || '').replace(/ #ur\d+$/, '')) || s.top > H - 54 || s.left + s.width <= 0 || s.left >= W }));
      const group = [...parts.flatMap(({ q, tk: k }) => [k, ...q.circles.map(i => byIdx[i]), ...q.pics.map(i => byIdx[i])]), ...(r.head || []).map(i => byIdx[i])].filter(k => k != null);
      const mv = UR.reflow(rects, group, { keepX: true, keepY: true, push: true });
      for (const [k, m] of Object.entries(mv)) if (m.y != null) sh.items[+k].top = m.y / PT;
      await ctx.sync();
      const lt = sh.items[parts[parts.length - 1].tk]; over = lt.top + lt.height > H - 54 + 1;
      // a new table (nothing selected): laid out by ↕'s own rules against the row above it (Zaher 2026-12-22)
      if (!marked && !room && !r.restyled) {
        const own = group.map(k => sh.items[k]), t0 = Math.min(...own.map(s => s.top));
        const above = sh.items.filter(s => !group.includes(sh.items.indexOf(s)) && !rects[sh.items.indexOf(s)].fixed && s.top + s.height <= t0 + 1 && !(s.width > W * 0.85 && s.height > H * 0.6));
        let row = [];
        if (above.length) { const lo = above.reduce((a, b) => (b.top + b.height > a.top + a.height ? b : a)); row = above.filter(x => x.top < lo.top + lo.height - 0.5 && x.top + x.height > lo.top + 0.5 && !(x.width < 3 && x.height > H * 0.4) && !/^UULA Column Divider/.test(x.name || '')); }
        settle = { own: own.map(s => s.id), row: row.map(s => s.id) };
      }
      ctx.presentation.setSelectedSlides([newId]); await ctx.sync();
      try { ctx.presentation.slides.getItem(newId).setSelectedShapes(parts.map(x => sh.items[x.tk].id)); await ctx.sync(); } catch (e) {}
    });
    await unmark(newId);
    if (settle) await settleNew(newId, settle).catch(() => {});
    const look = (r.ar ? L(' (حروف أ ب', ' (letters أ ب') : L(' (حروف a b', ' (letters a b')) + (r.rtl ? L('، من اليمين)', ', from the right)') : L('، من اليسار)', ', from the left)'));
    const many = (r.parts || []).length > 1;
    if (r.restyled) { say(L('صُمِّم ' + (many ? r.parts.length + ' جداول' : 'الجدول') + ' بتصميم ' + nm, (many ? r.parts.length + ' tables were' : 'The table was') + ' restyled as a ' + nm) + look + '.'); return; }
    say((marked ? (many ? L('حُوِّل المحدد إلى ' + r.parts.length + ' جداول اختيارات', 'The selection became ' + r.parts.length + ' choice tables') : L('حُوِّل المحدد إلى ' + nm, 'The selection became a ' + nm)) : room ? L('أُضيف ' + nm + ' بجانب الصورة', 'A ' + nm + ' was added beside the picture') : L('تمت إضافة ' + nm + ' في الأسفل', 'A ' + nm + ' was added at the bottom')) + look
      + (over ? L('، لكنه تجاوز أسفل الصفحة.', ', but it goes past the bottom of the page.') : '.'));
  } catch (e) { if (slideId && marked) await clearSel(slideId); say(L('تعذّر: ', 'Could not: ') + errText(e)); }
  finally { busy = false; lock(); }
}
// how many text boxes are selected now (for the options buttons)
async function selCount() {
  // an equation box can be reported as another type: every selected object counts except pictures, tables, lines and groups
  return run(async ctx => { const s = ctx.presentation.getSelectedShapes(); s.load('items/type'); await ctx.sync(); return s.items.filter(x => !['Image', 'Table', 'Line', 'Group', 'Chart', 'SmartArt', 'Media'].includes(x.type)).length; }).catch(() => 0);
}
// several selected text boxes become options: in one row, or one under the other; they stay selected afterwards
async function arrangeSelected(layout) {
  if (busy || !supported) return;
  busy = true; lock();
  await snapOp([await currentId().catch(() => null)].filter(Boolean));
  let slideId = null;
  try {
    slideId = await run(async ctx => {
      const slides = ctx.presentation.getSelectedSlides(); slides.load('items/id');
      const shapes = ctx.presentation.getSelectedShapes(); shapes.load('items/name'); await ctx.sync();
      if (!slides.items.length || !shapes.items.length) return null;
      shapes.items.forEach(x => { x.name = (x.name || '').replace(/ #ursel$/, '') + ' #ursel'; });
      await ctx.sync(); return slides.items[0].id;
    });
    if (!slideId) return;
    const pkg = await UR.openPackage(await exportSlide(slideId));
    const r = UR.arrangeChoices(pkg, layout, mcqDir);
    if (!r.count) { await clearSel(slideId); say(L('حدّد مربعَي نص أو أكثر.', 'Select two or more text boxes.')); return; }
    let newId = slideId;
    if (!(await UQ.apply(slideId, pkg.files.slide, r.xml, exportSlide).catch(() => false))) {
      newId = await insertAfter(await UR.buildPackage(pkg, r.xml, null), slideId);
      await deleteSlide(slideId);
    }
    await run(async ctx => {
      ctx.presentation.setSelectedSlides([newId]); await ctx.sync();
      const sh = ctx.presentation.slides.getItem(newId).shapes; sh.load('items/id,items/name'); await ctx.sync();
      const sel = sh.items.filter(x => / #ursel$/.test(x.name || ''));
      // one under the other: by their real heights, each starting on the page grid right after the one above
      // (the UULA rule for options that follow each other: no empty line between them)
      if (layout !== 'row' && sel.length > 1) {
        // each box as wide as its text and a little more (no wrapping; it grows when more is typed), on the right
        // edge of the page in right-to-left, on the left edge in left-to-right
        // the real widths of the texts (no wrapping), then all the boxes as wide as the widest and a little more
        sel.forEach(x => { try { const tf = x.textFrame; tf.wordWrap = false; tf.autoSizeSetting = 'AutoSizeShapeToFitText'; } catch (e) {} });
        await ctx.sync();
        sel.forEach(x => x.load('left,top,width,height')); await ctx.sync();
        const { W: SW } = await getSize(), Mx = 36;
        const bw = Math.min(SW - 2 * Mx, Math.max(...sel.map(x => x.width)) + 8);
        sel.forEach(x => { try { x.textFrame.wordWrap = true; } catch (e) {} x.width = bw; x.left = r.dir === 'rtl' ? SW - Mx - bw : Mx; });
        await ctx.sync();
        sel.forEach(x => x.load('top,height')); await ctx.sync();
        const Y0 = 22.58, G = 6.695, snap = y => Y0 + Math.max(0, Math.ceil((y - Y0 - 0.3) / G)) * G;
        const list = [...sel].sort((a, b) => a.top - b.top);
        let y = list[0].top;
        for (const x of list) { x.top = y; y = snap(y + x.height); }
        await ctx.sync();
      }
      sel.forEach(x => { x.name = x.name.replace(/ #ursel$/, ''); }); await ctx.sync();
      try { ctx.presentation.slides.getItem(newId).setSelectedShapes(sel.map(x => x.id)); await ctx.sync(); } catch (e) {}
    }).catch(() => {});
    slideId = null;
    say((layout === 'row' ? L('رُتّبت ' + r.count + ' خيارات أفقيًا', r.count + ' options arranged in a row') : L('رُتّبت ' + r.count + ' خيارات عموديًا', r.count + ' options arranged in a column'))
      + (r.dir === 'rtl' ? L('، من اليمين لليسار.', ', right-to-left.') : L('، من اليسار لليمين.', ', left-to-right.')));
  } catch (e) { if (slideId) await clearSel(slideId); say(L('تعذّر ترتيب الخيارات: ', 'Could not arrange the options: ') + errText(e)); }
  finally { busy = false; lock(); }
}
async function flipSelected(dir) {
  if (busy || !supported) return;
  busy = true; lock();
  await snapOp([await currentId().catch(() => null)].filter(Boolean));
  let slideId = null;
  try {
    slideId = await run(async ctx => {
      const slides = ctx.presentation.getSelectedSlides(); slides.load('items/id');
      const shapes = ctx.presentation.getSelectedShapes(); shapes.load('items/name'); await ctx.sync();
      if (!slides.items.length || !shapes.items.length) return null;
      shapes.items.forEach(x => { x.name = (x.name || '').replace(/ #ursel$/, '') + ' #ursel'; });
      await ctx.sync(); return slides.items[0].id;
    });
    if (!slideId) return;
    const pkg = await UR.openPackage(await exportSlide(slideId));
    const r = UR.flipChoices(pkg, dir);
    let newId = slideId;
    if (!(await UQ.apply(slideId, pkg.files.slide, r.xml, exportSlide).catch(() => false))) {
      newId = await insertAfter(await UR.buildPackage(pkg, r.xml, null), slideId);
      await deleteSlide(slideId);
    }
    // the same options stay selected, so the other direction can be pressed again right away
    await run(async ctx => {
      ctx.presentation.setSelectedSlides([newId]); await ctx.sync();
      const sh = ctx.presentation.slides.getItem(newId).shapes; sh.load('items/id,items/name'); await ctx.sync();
      const sel = sh.items.filter(x => / #ursel$/.test(x.name || ''));
      sel.forEach(x => { x.name = x.name.replace(/ #ursel$/, ''); }); await ctx.sync();
      try { ctx.presentation.slides.getItem(newId).setSelectedShapes(sel.map(x => x.id)); await ctx.sync(); } catch (e) {}
    }).catch(() => {});
    slideId = null;
    say(dir === 'rtl' ? L('حُوِّلت الخيارات المحددة إلى الاتجاه من اليمين لليسار.', 'The selected options now run right-to-left.') : L('حُوِّلت الخيارات المحددة إلى الاتجاه من اليسار لليمين.', 'The selected options now run left-to-right.'));
  } catch (e) { if (slideId) await clearSel(slideId); say(L('تعذّر تحويل الاتجاه: ', 'Could not change the direction: ') + errText(e)); }
  finally { busy = false; lock(); }
}
function setMcqDir(v, store) {
  if (!DIR_ORDER.includes(v)) v = 'rtl';  // an old saved «auto» → right-to-left
  mcqDir = v; URT.setOpt({ mcqDir: v });
  // only the direction button (the letters button shares the class dirseg: pressing a direction cleared the letters, Zaher 2026-12-13)
  document.querySelectorAll('.dirseg:not(.letseg)').forEach(b => paintCyc(b, v, DIR_IC, DIR_TIP));
  if (store) keepOpt('urMcqDir', v);
}
// English and French booklets are laid out from the left (p.151–152)
const subjLtr = () => !!(USUB.LIST.find(x => x.id === subject) || {}).ltr;
function buildRoleList() {
  const host = $('roles');
  { const park = document.querySelector('[data-pane="ins"]'); for (const k of ['solBox', 'numBox', 'docxBox']) { const nb = $(k); if (nb && park && nb.parentNode !== park) park.appendChild(nb); } }
  host.innerHTML = '';
  { const x = USUB.LIST.find(y => y.id === subject); $('subjLbl').textContent = x ? L(x.short || x.ar, x.en) : subjName(subject); }   // the short name on the switch (the top row must not overflow)
  { const x = USUB.LIST.find(y => y.id === subject); const ic = $('subjBtn').querySelector('svg'); if (x && ic) ic.outerHTML = subjSvg(x, 14); }
  // «عام» shows only its own cards (the general pages of the booklet), the subjects never show them
  const fits = x => !x.only || x.only.includes(subject);
  // «عام» and «الاختبارات» are pages, not subjects: only their own cards (only: [page])
  const page = (USUB.LIST.find(x => x.id === subject) || {}).page;
  const cardFits = g => page ? !!(g.only && g.only.includes(subject)) : !(g.only && g.only.some(o => (USUB.LIST.find(x => x.id === o) || {}).page)) && fits(g);
  const btn = it => it.s ? subjBtn(USUB.item(it.s)) : it.ref ? (ITEM[it.ref] ? mergedBtn(ITEM[it.ref]) : null) : it.sign ? subjBtn(it) : mergedBtn(it);
  const fill = (tg, r) => {
    // the direction and letters buttons first, at the right (Zaher 2026-12-15), then the buttons, all in one row
    if (r.dir) tg.appendChild(dirSeg());
    if (r.letters) tg.appendChild(letSeg());
    r.items.map(btn).filter(Boolean).forEach(b => tg.appendChild(b));
    const cols = [...tg.children].map(c => c.classList.contains('cyc') ? '28px' : 'minmax(0,1fr)');
    if (cols.length > 4 || cols.includes('28px')) tg.style.gridTemplateColumns = cols.join(' ');
  };
  for (const g of MERGED) {
    if (!cardFits(g)) continue;
    const { d, grid } = groupCard('obj', g.g, L(g.title[0], g.title[1]));
    d.querySelector('.gt').title = L(g.full[0], g.full[1]);
    const own = g.sec ? subjRows(g.sec) : [];
    // a card of buttons: the subject's plain buttons of this section after the shared ones, its rows with switches
    // (the objective tables, Zaher 2026-12-21: in the Tables card) under them, each with its label
    const sub = g.items ? own.filter(r => r.dir || r.letters || (r.label && !Array.isArray(USUB.ITEMS[subject]) && g.sec === 'tables')) : [];
    if (g.items) {
      fill(grid, { items: g.items.filter(fits).concat(own.filter(r => !sub.includes(r)).flatMap(r => r.items)) });
      grid.style.gridTemplateColumns = '';
      if (sub.length) {
        // the rows go straight into the card's grid: each label under the card's title (Zaher 2026-12-21: «اسحب موضوعي
        // لليمين»), its buttons in the content column
        d.appendChild(grid);
        const rows = document.createElement('div'); rows.style.display = 'contents';
        for (const r of sub) {
          const row = document.createElement('div'); row.className = 'subrow';
          const lab = document.createElement('span'); lab.className = 'sublab'; lab.textContent = L(r.label, r.le);
          const tg = document.createElement('div'); tg.className = 'tgrid'; fill(tg, r);
          row.appendChild(lab); row.appendChild(tg); rows.appendChild(row);
        }
        d.appendChild(rows); host.appendChild(d); continue;
      }
    } else {
      grid.className = 'subrows';
      for (const r of g.rows.map(r => Object.assign({}, r, { items: r.items.filter(fits) })).concat(own)) {
        if (!r.items.length) continue;
        const row = document.createElement('div'); row.className = 'subrow';
        const lab = document.createElement('span'); lab.className = 'sublab'; lab.textContent = r.label ? L(r.label, r.le) : '';
        const tg = document.createElement('div'); tg.className = 'tgrid';
        fill(tg, r);
        row.appendChild(lab); row.appendChild(tg); grid.appendChild(row);
      }
    }
    d.appendChild(grid); host.appendChild(d);
  }
  // Zaher 2026-12-22: «إدراج ملف وورد» is a card of the «عام» page (it was in ☰ since 12-15); PowerPoint only
  if (subject === 'general' && $('docxBox') && !isWord) {
    const { d } = groupCard('obj', 'docx', L('ملف وورد', 'Word file'), '2B579A');
    d.querySelector('.gt').title = L('ملف وورد مميَّز ← كل جزء في مربع بستايل علا', 'Tagged Word file → each part in its own UULA-style box');
    d.appendChild($('docxBox')); host.appendChild(d);
  }
  // Zaher 2026-12-21: the page numbers are a card of the «عام» page (the «أدوات» tab is gone)
  if (subject === 'general' && $('numBox')) {
    const { d } = groupCard('obj', 'nums', L('أرقام الصفحات', 'Page numbers'), '1F71DE');
    d.appendChild($('numBox')); host.appendChild(d);
  }
  // SG 4.4 p.154–166 «بدون إجابة» (Zaher 2026-12-21 22:40: «أي شيء طلبت حذفه وهو موجود في ملف اليوم أضفه»): hide /
  // show the solutions, the solution space (no lines / writing lines / whole lines) and the marks, on every subject
  // page and «الاختبارات», before «تدرب وتفوق»
  if (subject !== 'general' && $('solBox')) {
    const { d } = groupCard('obj', 'noans', L('بدون إجابة', 'Without answers'), '808080');
    d.querySelector('.gt').title = L('المذكرات بدون إجابة / Without Answers · ص154–166 (والمسائل ص119)', 'Without answers · p.154–166 (problems p.119)');
    d.appendChild($('solBox'));
    const last = [...host.children].pop();
    if (last && subject !== 'exams') host.insertBefore(d, last); else host.appendChild(d);
  }
  selPaint();
}
// ---------- Format & Insert in one list ----------
// a box selected → it becomes the type pressed (role); nothing selected → a new one is added at the bottom (template)
// SG 4.4 order (Zaher 2026-12-21: «اجعل تقسيمات الأداة بنفس تقسيمات الملف تماما، وبنفس الترتيب»): no general page;
// the subject switch opens the subject's page, and its cards are the guide's sections in the guide's order, each
// showing only what applies to the subject (only: [...]). { s: id } = a button of the subjects module (USUB).
// The subject's own exceptions (p.98–139) go inside the section they belong to (sec in USUB.ITEMS, subjRows).
const SCI = ['math', 'physics', 'chemistry', 'science', 'ksa'];
// p.26: the subjects whose booklets carry verses and hadiths
const VERSES = ['islamic', 'quran', 'arabic', 'social'];
// p.26: the verse and hadith marks are in every subject (Zaher approved 2026-12-21; NO_MATH kept for reference)
const NO_MATH = ['science', 'arabic', 'islamic', 'quran', 'social', 'ksa'];
const RUQAA = ['arabic', 'islamic', 'quran'];   // Ruqaa / Naskh (SG p.29–30; Zaher 2026-12-21: Arabic, Islamic, Quran)
const MERGED = [
  // p.22–32 Basic Text & Spacing
  { g: 'نصوص', ge: 'Text', sec: 'text', title: ['النص', 'Text'], full: ['Basic Text & Spacing · ص22–32', 'Basic Text & Spacing · p.22–32'], items: [
    { id: 'lesson', ar: 'عنوان الدرس', en: 'Lesson title', col: '1F71DE', role: 'lesson', tpl: 'header' },
    { id: 'topic', ar: 'عنوان موضوع', en: 'Topic heading', col: '000000', role: 'topic', tpl: 'topic' },
    { id: 'body', ar: 'فقرة شرح', en: 'Paragraph', col: 'FFFFFF', role: 'body', tpl: 'body' },
    { id: 'bullets', ar: 'نقاط مرقّمة', en: 'Bullet list', col: 'FFFFFF', role: 'bullets', tpl: 'bullets' },
    { s: 'bCols' },                                                                               // p.22: short points in a row (insert or convert)
    { id: 'pill', ar: 'كبسولة تعريف', en: 'Term pill', col: '1F71DE', tpl: 'pill' },
    { s: 'iQuran' }, { s: 'iMarks' }, { s: 'iBrackets' }, { s: 'iHonor', only: VERSES },                                   // p.25–26: every booklet with a verse or a hadith
    { s: 'aRuqaa', only: RUQAA }, { s: 'aNaskh', only: RUQAA }] },   // p.29–30
  // p.33–45 Question & Answer (in Basic Text & Spacing), p.47–48 Questions and Formulas
  { g: 'أسئلة', ge: 'Questions', sec: 'questions', title: ['الأسئلة', 'Questions'], full: ['Question & Answer · ص33–45 · Questions and Formulas · ص47–48', 'Question & Answer · p.33–45 · Questions and Formulas · p.47–48'], rows: [
    { label: 'مقالي', le: 'Essay', items: [
      { id: 'qhead', ar: 'عنوان الأسئلة', en: 'Questions heading', col: 'FF0000', role: 'qhead', tpl: 'qhead' },
      { id: 'question', ar: 'سؤال', en: 'Question', col: 'FF0000', role: 'question', tpl: 'question' },
      { id: 'problem', ar: 'مسألة', en: 'Problem', col: '00B050', tpl: 'problem' },
      { id: 'answer', ar: 'حل السؤال', en: 'Solution', col: '1F71DE', role: 'answer', tpl: 'answer' },
      { id: 'other', ar: 'صيغة أخرى', en: 'Other form', role: 'other', tpl: 'other' }] },          // p.42
    // p.33, p.37–38, p.44: the parts of a question and its answer
    { label: 'أجزاء', le: 'Parts', items: [{ s: 'qParts' }, { s: 'qFollow' }] },
    // p.38, p.42, p.108: the answer row in every subject
    { label: 'الإجابة', le: 'Answer', items: [{ s: 'qBlank' }, { s: 'qMarks' }, { s: 'iAnswer' }, { s: 'iEvidence' }] },
    // p.47 (Questions and Formulas): the colours of an equation in every scientific subject (Physics has them in its row)
    { label: 'المعادلات', le: 'Equations', items: [{ s: 'pGivens', only: ['math', 'chemistry', 'science', 'ksa'] }, { s: 'pLaw', only: ['math', 'chemistry', 'science', 'ksa'] }, { s: 'pSubst', only: ['math', 'chemistry', 'science', 'ksa'] }] },
    // p.33–36: multiple choice with the O bullet (the objective tables «ظلل…» are a Math / KSA row, subjRows)
    { label: 'موضوعي', le: 'Objective', items: USUB.GENERAL.filter(x => !['bCols', 'qParts', 'qFollow'].includes(x.id)).map(x => ({ s: x.id })) }] },
  // p.50 Arabic poetry
  { g: 'شعر', ge: 'Poetry', title: ['الشعر', 'Poetry'], full: ['تنسيق أبيات الشعر العربي · ص50', 'Arabic poetry · p.50'], only: ['arabic'], items: [{ s: 'aVerse' }, { s: 'aHalves' }, { s: 'aWords' }] },
  // p.52–54 Images
  { g: 'صور', ge: 'Images', title: ['الصور', 'Images'], full: ['الصور · ص52–54', 'Images · p.52–54'], items: USUB.PICS.map(x => ({ s: x.id })).concat([
    { id: 'qrPic', ar: 'صورة QR', en: 'QR picture', col: '1F71DE', tpl: 'qrPic' }]) },   // also here (Zaher 2026-12-21)
  // p.56–60 Sections & Backgrounds
  { g: 'إطارات', ge: 'Frames', title: ['الإطارات', 'Frames'], full: ['Sections & Backgrounds · ص56–60 · المعلّق ص141–143', 'Sections & Backgrounds · p.56–60 · Cancelled p.141–143'], items: [
    { id: 'note', ar: 'ملاحظة', en: 'Note', role: 'note', tpl: 'note' },
    { id: 'quote', ar: 'نص مقتطف', en: 'Quote', role: 'quote', tpl: 'quote' },
    { id: 'def', ar: 'تعريف', en: 'Definition', role: 'def', tpl: 'def' },
    { id: 'formula', ar: 'قوانين', en: 'Formulas', role: 'formula', tpl: 'formula' },
    { id: 'activity', ar: 'نشاط', en: 'Activity', role: 'activity', tpl: 'activity' },
    { id: 'mars', ar: 'من المريخ', en: 'From Mars', role: 'mars', tpl: 'mars' },
    { id: 'cancelled', ar: 'معلّق', en: 'Suspended', role: 'cancelled', tpl: 'cancelled' }] },   // p.141–143, in the frames card (Zaher 2026-12-21: «اضف هذه الى الاطارات»)
  // p.66–70 Math & Arabic Symbols: the math grids (blue 0.5pt line between the columns) and the graph grid
  { g: 'رموز', ge: 'Symbols', title: ['الرموز', 'Symbols'], full: ['Math & Arabic Symbols · ص66–70', 'Math & Arabic Symbols · p.66–70'], only: SCI, items: [
    { id: 'cols2', ar: 'أعمدة بفاصل', en: 'Columns + line', col: '1F71DE', tpl: 'cols2', only: ['math'] },
    { id: 'grid', ar: 'شبكة بيانية', en: 'Graph grid', col: 'D3D8E0', tpl: 'grid' }] },
  // p.72–80 Tables
  { g: 'جداول', ge: 'Tables', sec: 'tables', title: ['الجداول', 'Tables'], full: ['Tables · ص72–80', 'Tables · p.72–80'], items: [
    { id: 'table', ar: 'جدول برأس', en: 'Table with header', col: 'CAD0D8', role: 'table', tpl: 'table' },
    { id: 'tableMain', ar: 'رأس وعمود رئيسي', en: 'Header + main column', col: 'DAE0E9', role: 'tableMain', tpl: 'tableMain' },
    { id: 'tableTop', ar: 'رأس علوي', en: 'Top header', col: 'A5AFBF', role: 'tableTop', tpl: 'tableTop' },
    { id: 'tablePlain', ar: 'جدول بلا رأس', en: 'No header', col: 'F1F1F1', role: 'tablePlain', tpl: 'tablePlain' },
    { s: 'tUnused' }, { s: 'tWidth' }, { s: 'tRowH' }, { s: 'tQuestion' }] },                                                    // p.77, p.80
  // p.83–94 Design Guidelines by Document Type: the exams
  // «الاختبارات» page (Zaher 2026-12-21): p.83–94 Design Guidelines by Document Type, a card per kind of file
  { g: 'اختبارات', ge: 'Exams', title: ['القصيرة والنهائية', 'Short & final exams'], full: ['تصميم الاختبارات القصيرة والنهائية · ص85–86', 'Short and final exams · p.85–86'], only: ['exams'], items: [{ s: 'dModel' }, { s: 'dQuestion' }] },
  { g: 'اختبارات', ge: 'Exams', title: ['اختبارات للطباعة', 'Printed exams'], full: ['Printed Exams – اختبارات للطباعة · ص88–89', 'Printed exams · p.88–89'], only: ['exams'], items: [
    { s: 'dPrint' }, { id: 'examQR', ar: 'QR الاختبار', en: 'Exam QR', col: 'FFC000', tpl: 'examQR' }] },
  { g: 'اختبارات', ge: 'Exams', title: ['بط الاختبارات', 'Exam review'], full: ['Destroy Exams – بط الاختبارات · ص91', 'Destroy exams · p.91'], only: ['exams'], items: [{ s: 'dDestroy' }] },
  { g: 'اختبارات', ge: 'Exams', title: ['مذكرة الزبدة', 'Zubda booklet'], full: ['تعليمات تصميم مذكرة الزبدة', 'Zubda booklet rules'], only: ['exams'], items: [{ s: 'dZubda' }] },
  // «عام» (Zaher 2026-12-21): SG 4.4 p.16–19 Table of Contents — the guide's own boxes (src/toc.js, «انسخ المربعات من هذا القسم»),
  // 3 rows of the guide between boxes; the unit number goes on by itself
  { g: 'فهرس', ge: 'Contents', title: ['قائمة المحتوى', 'Table of Contents'], full: ['Table of Contents · ص16–19', 'Table of Contents · p.16–19'], only: ['general'], items: [
    { id: 'tocHead', ar: 'العنوان', en: 'Heading', col: '1F71DE', tpl: 'tocHead' },
    { id: 'tocOne', ar: 'وحدة بدرس واحد', en: 'One-lesson unit', col: 'A6A6A6', tpl: 'tocOne' },
    { id: 'tocUnit', ar: 'وحدة ودروس', en: 'Unit + lessons', col: 'A6A6A6', tpl: 'tocUnit' },
    { id: 'tocSub', ar: 'عناوين فرعية', en: 'Sub-headings', col: 'A6A6A6', tpl: 'tocSub' },
    { id: 'tocAns', ar: 'الأجوبة', en: 'Answers', col: 'A6A6A6', tpl: 'tocAns' },
    { id: 'tocAnsShort', ar: 'الأجوبة مختصر', en: 'Answers (short)', col: 'A6A6A6', tpl: 'tocAnsShort' }] },
  // p.147–152 QR Guide
  { g: 'QR', ge: 'QR', title: ['QR', 'QR'], full: ['تعليمات الكيو آر / QR Guide · ص147–152', 'QR Guide · p.147–152'], items: [
    { id: 'qrPic', ar: 'صورة QR', en: 'QR picture', col: '1F71DE', tpl: 'qrPic' },
    { id: 'qrlink', ar: 'QR برابط', en: 'Linked QR', col: '1F71DE' },
    // p.147–152 «When Question goes with QR» (back by Zaher's 22:40 rule: it is in the guide)
    { id: 'qqr', ar: 'سؤال مع QR', en: 'Question + QR', col: 'FF0000', tpl: 'qqr' }] },
  // p.62–64 تدرب و تفوق: always the last card (Zaher 2026-12-21: «دائمًا أسفل القائمة»), outside the guide's order
  { g: 'نهاية الدرس', ge: 'Practice', title: ['تدرب وتفوق', 'Practice'], full: ['تدرب و تفوق · ص62–64', 'Practice & excel · p.62–64'], items: [
    { id: 'practice', ar: 'تدرب وتفوق', en: 'Practice & excel', col: 'EBE6FE', tpl: 'practice' }] }
];
// buttons that are not on a section card but in a subject's rows (Math, p.124–129)
const CARD_EXTRA = [
  { id: 'tfTable', ar: 'صح وخطأ', en: 'True / false', col: 'FF0000' },
  { id: 'mcqTable', ar: 'جدول اختيارات', en: 'Choice table', col: 'FF0000' },
  { id: 'solTable', ar: 'جدول الحل', en: 'Answer table', col: 'DAE0E9', tpl: 'solTable' },
  { id: 'exHead', ar: 'عنوان مثال', en: 'Example heading', col: 'FF0000', tpl: 'exHead' }
];
const ALL_ITEMS = MERGED.flatMap(g => g.items || g.rows.flatMap(r => r.items)).filter(x => x.id);
const ITEM = Object.fromEntries(ALL_ITEMS.concat(CARD_EXTRA).map(x => [x.id, x]));
function tplName(tid) { const it = ALL_ITEMS.concat(CARD_EXTRA).find(x => x.tpl === tid) || Object.values(USUB.ITEMS).flatMap(v => Array.isArray(v) ? v : (v.rows || []).flatMap(r => r.items || [])).find(x => x && x.tpl === tid) || URT.LIST.find(x => x.id === tid); return it ? [it.ar || it.name, it.en] : ['قالب', 'block']; }
// the tip of a button: one short line (● = something selected, ○ = nothing selected)
const SHORT_TIP = {
  qrlink: ['QR ← 1.42×1.65 سم عند الهامش الأيسر + رابط بالضغط · يُحذف النص', 'QR → 1.42×1.65 cm at the left margin + click link · text removed'],
  tfTable: ['● عبارات أو جدول قديم ← جدول صح وخطأ مرقّم · ○ ← جدول جديد', '● statements or old table → numbered true/false table · ○ → new table'],
  mcqTable: ['● سؤال أو جدول ← جدول لكل سؤال · ● جدولنا مرة أخرى ← أفقي ← 2×2 ← عمودي · ○ ← جدول جديد', '● questions or tables → a table each · ● our table again → row → 2×2 → column · ○ → new table'],
  ab: ['○ ← مربعا ⓐ ⓑ · ● دوائر مرسومة ← تُستبدل في مكانها', '○ → ⓐ ⓑ boxes · ● drawn circles → replaced in place'],
  mcq: ['● مربعات ← خيارات في صف (حسب الاتجاه) · ○ ← قالب جديد', '● boxes → options in a row (by direction) · ○ → new block'],
  mcqV: ['● مربعات ← خيارات عمودية (حسب الاتجاه) · ○ ← قالب جديد', '● boxes → options in a column (by direction) · ○ → new block'],
  correct: SOL_TIP.correct, answer: SOL_TIP.answer, given: SOL_TIP.given, graph: SOL_TIP.graph,
  grid: ['● صور ← شبكة بمقاسها · ○ ← شبكة جديدة', '● pictures → grid at their size · ○ → new grid'],
  cancelled: ['● ← إطار معلّق فوقه · ○ ← إطار بعرض الصفحة', '● → suspended frame over it · ○ → page-wide frame'],
  exHead: ['＋ «مثال 1 & حاول أن تحل 1 ، أوجد:» أحمر عريض', '＋ red bold «Example 1 & Try 1, find:»'],
  tocHead: ['＋ «قائمة المحتوى» أعلى الصفحة كالدليل', '＋ «Table of contents» at the top of the page, as the guide'],
  tocOne: ['＋ مربع سطر واحد: الوحدة والدرس بنفس الاسم، الرقم يكمل وحده', '＋ one-line box: unit and lesson of the same name; the number goes on by itself'],
  tocUnit: ['＋ مربع وحدة ودروسها وأرقام صفحاتها، الرقم يكمل وحده', '＋ a unit box with its lessons and pages; the number goes on by itself'],
  tocSub: ['＋ عناوين فرعية تحت الدرس (فقط بطلب المعلم، ص18)', '＋ sub-headings under a lesson (only when the teacher asks, p.18)'],
  tocAns: ['＋ مربع «الأجوبة» (ملفات KSA، عند الطلب فقط)', '＋ the «Answers» box (KSA files, on request only)'],
  tocAnsShort: ['＋ «الأجوبة» مختصر لتوفير مساحة', '＋ short «Answers» box, to save room'],
  cols2: ['● أعمدة (2، 3، 4) ← خط أزرق 0.5pt في كل فراغ بينها · ○ ← مثال | حاول أن تحل · ص66–67', '● columns (2, 3, 4) → a blue 0.5 pt line in every gap · ○ → example | try · p.66–67'],
  suspNote: ['＋ «ملاحظة: التمرين الموضوعي n معلق» فوق جدول الحل (الأرقام الناقصة منه)', '＋ «Note: exercise n suspended» above the answer table (its missing numbers)'],
  match: ['● جدول قديم ← تصميم التوصيل · ○ ＋ «اختر من القائمة (2)…» + جدول (1) | (2)', '● old table → matching design · ○ ＋ «Choose from list (2)…» + (1) | (2) table'],
  solTable: ['● جدول حل قديم ← التصميم الجديد · ○ ＋ جدول الحل', '● old answer table → new design · ○ ＋ answer table'],
  practice: ['＋ «تدرب وتفوق» بعد آخر عنصر', '＋ «Practice & excel» after the last object'],
  examQR: ['＋ خانة QR المعتمدة لاختبارات الطباعة في آخر الملف (تحت آخر عنصر) · ص88', '＋ the approved QR box of printed exams, at the end of the file · p.88'],
  qrPic: ['＋ صورة QR 1.42×1.65 سم عند الهامش الأيسر (الأيمن في الإنجليزي) تحت آخر عنصر · ص147–151', '＋ QR picture 1.42×1.65 cm at the left margin (right in English) under the last object · p.147–151']
};
function mergedTip(it) {
  const t = SHORT_TIP[it.id];
  if (t) return L(t[0], t[1]);
  if (it.role && it.tpl) return L('● ← يتحوّل إلى «' + it.ar + '» · ○ ← يُضاف جديد', '● → turned into «' + it.en + '» · ○ → a new one is added');
  if (it.role) return L('● حدّد ثم اضغط ← «' + it.ar + '»', '● Select, then press → «' + it.en + '»');
  return L('＋ «' + it.ar + '» تحت آخر عنصر', '＋ «' + it.en + '» under the last object');
}
// what is selected now, shown above the list: the next press converts it, or adds a new one
let selNow = 0;
function selPaint() {
  const h = $('selHint'); if (!h) return;
  h.dataset.on = selNow ? '1' : '';
  h.innerHTML = selNow
    ? '<b>●</b> ' + L('محدد ' + (selNow > 1 ? selNow + ' عناصر' : 'عنصر') + ' — الضغط سيحوّله', (selNow > 1 ? selNow + ' objects' : 'One object') + ' selected — pressing converts it')
    : '<b>○</b> ' + L('لا شيء محدد — الضغط سيضيف جديدًا في الأسفل', 'Nothing selected — pressing adds a new one at the bottom');
}
async function selCheck() {
  if (!supported || isWord) return;
  let n = await run(async ctx => { const s = ctx.presentation.getSelectedShapes(); s.load('items/name'); await ctx.sync(); return s.items.filter(x => !/^UULA (Footer|Watermark)/.test(x.name || '')).length; }).catch(() => 0);
  // typing in a box: no shape is reported as selected on real PowerPoint, but the text cursor is (2026-12-21)
  const typing = n ? false : await run(async ctx => { const r = ctx.presentation.getSelectedTextRange(); r.load('start'); await ctx.sync(); return true; }).catch(() => false);
  selNow = n; selPaint();
  // Zaher 2026-12-21: the convert-only buttons (⇄, dashed) look dimmed while nothing is selected and light up on a
  // selection. They stay clickable (PowerPoint for Mac does not always report the selection): pressed dimmed, the red message
  document.body.classList.toggle('nosel', !n && !typing);
}
async function mergedPress(id) {
  const it = ITEM[id]; if (!it || busy || !supported) return;
  await selCheck();
  if (id === 'ab') return abPress();
  if (id === 'qrlink') return qrPress();
  if (id === 'tfTable' || id === 'mcqTable') return objPress(id === 'tfTable' ? 'tf' : 'mcq');
  if (id === 'match') return objPress('match');
  if (selNow && it.tpl && TABLE_TPLS.includes(it.tpl) && (await insertTemplate(it.tpl, true)) !== false) return;
  if (id === 'solTable' && selNow) {      // an old answer table selected → the new answer-table design
    // Design test 2026-12-22: a text box selected said «converted», changed nothing and kept its #ursel mark
    if (!(await selTypes()).includes('Table')) return say(L('حدّد جدول الحل القديم أولًا، أو أزل التحديد لإدراج جدول جديد !', 'First select the old answer table, or clear the selection to insert a new one !'), 'err');
    return pinRole('table', false, 'solTable');
  }
  if (id === 'suspNote') return suspNotePress();
  if (id === 'cols2' && selNow > 1) return dividerPress();
  if ((id === 'mcq' || id === 'mcqV') && (await selCount()) > 1) return arrangeSelected(id === 'mcq' ? 'row' : 'column');
  if (id === 'mcqV' && selNow === 1) return pinRole('choice');
  // p.58: the yellow note with nothing selected: its heading from the guide's list first
  if (id === 'note' && !selNow && document.body.classList.contains('nosel')) {
    const h = await pickSymbol(document.querySelector('[data-item="note"]'), SG.noteHeads.map(t => ({ ar: t, en: t, head: t })));
    if (!h) return;
    URT.setOpt({ noteHead: h.head });
    try { await insertTemplate('note'); } finally { URT.setOpt({ noteHead: null }); }
    return;
  }
  if (id === 'cancelled') return insertTemplate('cancelled');   // over the selection, or on its own (SG 4.4)
  // insert or convert (Design test 2026-12-22: these three only inserted, with a box selected): «مسألة» = a question
  // (the Q bullet, p.33), «عنوان مثال» = the red bold heading of the questions, «كبسولة تعريف» = «term: definition»
  if (selNow && id === 'problem') return pinRole('question');
  if (selNow && id === 'exHead') return pinRole('qhead');
  if (selNow && id === 'pill') return pillConvert();
  if (it.tpl === 'grid' || it.tpl === 'practice' || it.tpl === 'qrPic' || !it.role) {
    if (it.tpl) return insertTemplate(it.tpl);
  }
  if (id === 'correct' && !selNow) return needCorrect();
  if (selNow && it.role) return pinRole(it.role);
  if (it.tpl) return insertTemplate(it.tpl);
  needSel(it);
}
// «كبسولة تعريف» on a selected box «المصطلح: التعريف» (p.31–32): the box becomes the pill and its definition, in its place
async function pillConvert() {
  if (busy || !supported) return;
  const id = await currentId().catch(() => null); if (!id) return;
  await clearSel(id);
  await run(async ctx => {
    const ss = ctx.presentation.getSelectedShapes(); ss.load('items/name'); await ctx.sync();
    ss.items.forEach(x => { x.name = (x.name || '').replace(/ #ursel$/, '') + ' #ursel'; }); await ctx.sync();
  }).catch(() => {});
  const pkg = await UR.openPackage(await exportSlide(id));
  const t = UR.takeText(pkg);
  const m = t && t.text.replace(/\n/g, ' ').match(/^\s*([^:：]{1,60})\s*[:：]\s*([\s\S]+)$/);
  if (!m) { await clearSel(id); say(L('اكتب في المربع: المصطلح ثم «:» ثم التعريف !', 'Type in the box: the term, then «:», then the definition!')); return; }
  pkg.files.slide = t.xml;
  await clearSel(id);   // the marks go before the undo snapshot is taken
  const W = pkg.slideW - 2 * UR.M;
  URT.setOpt({ pill: { term: m[1].trim(), def: m[2].trim() }, box: { x: UR.M, w: W, top: t.g.y }, keepPkg: pkg });
  try { await insertTemplate('pill'); } finally { URT.setOpt({ pill: null, box: null, keepPkg: null }); }
}
// a button that needs a selection, pressed with nothing selected: the line above the list says so, clearly, for a moment
let needTimer = 0;
function needSel(it) {
  const msg = L('حدّد أولًا الكائن الذي تريد تحويله إلى «' + it.ar + '»', 'First select the object to turn into «' + it.en + '»');
  say(msg + ' !');
  const h = $('selHint'); if (!h) return;
  h.dataset.on = 'need'; h.innerHTML = msg + ' <b>!</b>';
  clearTimeout(needTimer); needTimer = setTimeout(selPaint, 3500);
}
// Zaher 2026-12-21: a button pressed with nothing selected inserts, and what it inserted is NOT left selected
// (he inserts several things one after another, and selects by hand only)
async function deselectAll() {
  await run(async ctx => {
    const s = ctx.presentation.getSelectedSlides(); s.load('items/id'); await ctx.sync();
    if (!s.items.length) return;
    ctx.presentation.setSelectedSlides([s.items[0].id]); await ctx.sync();
    try { ctx.presentation.slides.getItem(s.items[0].id).setSelectedShapes([]); await ctx.sync(); } catch (e) {}
  }).catch(() => {});
}
async function pressFree(fn) {
  if (busy || !supported) return;
  await selCheck();
  const none = document.body.classList.contains('nosel');
  try { await fn(); } finally { if (none) await deselectAll(); }
}
$('roles').addEventListener('click', e => { const b = e.target.closest('.tbtn'); if (!b) return; pressFree(() => b.dataset.sitem ? subjPress(b.dataset.sitem, b) : mergedPress(b.dataset.item)); });
// the same solution buttons beside «Hide solutions»
function buildSolRoles() {
  const host = $('solRoles'); if (!host) return; host.innerHTML = '';
  for (const [id, nameAr, col] of [['answer', 'حل السؤال', '1F71DE'], ['graph', 'حل بياني', 'A0A8B4'], ['given', 'جزء من السؤال', 'A6A6A6']]) {
    const name = L(nameAr, ROLE_EN[id]);
    const b = document.createElement('button'); b.type = 'button'; b.className = 'tbtn'; b.dataset.role = id;
    b.title = L(SOL_TIP[id][0], SOL_TIP[id][1]); b.innerHTML = iconHtml(id, col) + '<span>' + name + '</span>'; tint(b, id); btnKind(b, false);
    host.appendChild(b);
  }
}
async function undoRedo(dir) {
  if (busy || !supported || !(dir < 0 ? undoStack : redoStack).length) return;
  busy = true; lock();
  try {
    const n = await stepMark(dir);
    say(n ? (dir < 0 ? L('تم التراجع عن آخر تمييز.', 'The last mark was undone.') : L('تمت إعادة التمييز.', 'The mark was done again.')) : L('لم أجد العنصر.', 'The object was not found.'));
  } catch (e) { say(L('تعذّر: ', 'Could not: ') + errText(e)); }
  finally { busy = false; lock(); }
}
$('opUndo').addEventListener('click', undoOp);
$('opRedo').addEventListener('click', redoOp);
$('undoBtn').addEventListener('click', () => undoRedo(-1));
$('redoBtn').addEventListener('click', () => undoRedo(1));
$('solRoles').addEventListener('click', e => { const b = e.target.closest('.tbtn'); if (b) pinRole(b.dataset.role, true); });
const rsay = m => say(m);
async function clearSel(slideId) {
  await run(async ctx => {
    const sh = ctx.presentation.slides.getItem(slideId).shapes; sh.load('items/name'); await ctx.sync();
    sh.items.forEach(s => { if (/ #ursel$/.test(s.name || '')) s.name = s.name.replace(/ #ursel$/, ''); });
    await ctx.sync();
  }).catch(() => {});
}
// solution marks change only the selected objects, in place: no slide is rebuilt, nothing moves
const QUIET = { answer: '1F71DE', correct: '2070DF', given: null, graph: null };
// ---------- quick undo: the whole last operation at once ----------
// before every operation of the tool the slides it may change are copied (by their place in the deck);
// «تراجع» puts those copies back in their places, so one press undoes the whole operation (not step by step)
const opStack = [], opRedo = [];
async function snapOp(ids) {
  if (!ids || !ids.length || !supported || isWord || ids.length > 40) return;   // a very long deck: no copy (too heavy)
  try {
    const pos = await run(async ctx => { const sl = ctx.presentation.slides; sl.load('items/id'); await ctx.sync(); return ids.map(id => sl.items.findIndex(x => x.id === id)); });
    const copies = [];
    for (let k = 0; k < ids.length; k++) if (pos[k] >= 0) copies.push({ pos: pos[k], b64: await exportSlide(ids[k]) });
    if (!copies.length) return;
    opStack.push(copies); if (opStack.length > 10) opStack.shift();
    opRedo.length = 0;   // a new operation: nothing to redo
    opPaint();
  } catch (e) {}
}
function opPaint() { const b = $('opUndo'), r = $('opRedo'); if (b) b.disabled = busy || !supported || !opStack.length; if (r) r.disabled = busy || !supported || !opRedo.length; }
// puts copies back in their places; returns copies of what was there (for the other direction)
async function swapCopies(copies) {
  const was = []; let back = null;
  for (const c of copies) {
    const id = await run(async ctx => { const sl = ctx.presentation.slides; sl.load('items/id'); await ctx.sync(); return sl.items[c.pos] ? sl.items[c.pos].id : null; });
    if (!id) continue;
    try { was.push({ pos: c.pos, b64: await exportSlide(id) }); } catch (e) {}
    back = await insertAfter(c.b64, id);
    await deleteSlide(id);
  }
  if (back) await run(async ctx => { ctx.presentation.setSelectedSlides([back]); await ctx.sync(); }).catch(() => {});
  solSlideId = null; await solLabel().catch(() => {});
  return was;
}
// are the slides of this copy the same as they are now (only their slide XML is compared)?
async function sameAsNow(copies) {
  try {
    for (const c of copies) {
      const id = await run(async ctx => { const sl = ctx.presentation.slides; sl.load('items/id'); await ctx.sync(); return sl.items[c.pos] ? sl.items[c.pos].id : null; });
      if (!id) return false;
      const [a, b] = await Promise.all([UR.openPackage(c.b64), UR.openPackage(await exportSlide(id))]);
      if (a.files.slide !== b.files.slide) return false;
    }
    return true;
  } catch (e) { return false; }
}
async function undoOp() { await stepOp(-1); }
async function redoOp() { await stepOp(1); }
async function stepOp(dir) {
  const from = dir < 0 ? opStack : opRedo, to = dir < 0 ? opRedo : opStack;
  if (busy || !supported || !from.length) return;
  busy = true; lock();
  res.innerHTML = '';   // the result lines of the operation being undone/redone (Design test 2026-12-22: «✓ تم تحويل…» stayed)
  try {
    let e = from.pop();
    // a press that changed nothing still left a copy: skip those, so one ↶ always undoes something visible
    // (Design test 2026-12-22: a second «تنظيف الزبدة» with no effect needed an extra ↶)
    while (e && !e.added && from.length && await sameAsNow(e)) e = from.pop();
    if (e && e.added) {
      // the slides of a Word file: undo deletes them (the empty slide they replaced comes back); there is no redo
      if (e.restore) { const back = await insertAfter(e.restore, e.added[0]).catch(() => null); if (back) await run(async ctx => { ctx.presentation.setSelectedSlides([back]); await ctx.sync(); }).catch(() => {}); }
      for (const id of e.added) await deleteSlide(id).catch(() => {});
      say(L('حُذفت شرائح ملف الوورد التي أُدرجت.', 'The slides of the Word file were removed.'));
      return;
    }
    const was = await swapCopies(e);
    if (was.length) { to.push(was); if (to.length > 10) to.shift(); }
    say(dir < 0 ? L('رجعت الشريحة كما كانت قبل آخر عملية.', 'The slide is back as it was before the last operation.')
      : L('أُعيدت آخر عملية.', 'The last operation was done again.'));
  } catch (e) { say((dir < 0 ? L('تعذّر التراجع: ', 'Could not undo: ') : L('تعذّرت الإعادة: ', 'Could not redo: ')) + errText(e)); }
  finally { busy = false; lock(); }
}
// «Undo» / «Redo» of the marks given with the solution buttons (name, text colour, place), in place
const undoStack = [], redoStack = [];
// the text colour of every cell of a table (null where PowerPoint can't tell, or the API is missing)
async function tableCells(ctx, shape) {
  try {
    const t = shape.getTable(); t.load('rowCount,columnCount'); await ctx.sync();
    const cells = [];
    for (let r = 0; r < t.rowCount; r++) for (let c = 0; c < t.columnCount; c++) {
      const cell = t.getCellOrNullObject(r, c); cell.load('isNullObject'); cell.font.load('color'); cells.push({ r, c, cell });
    }
    await ctx.sync();
    return cells.filter(x => !x.cell.isNullObject);
  } catch (e) { return null; }
}
async function tableColours(ctx, shape) {
  const cells = await tableCells(ctx, shape);
  return cells ? cells.map(x => ({ r: x.r, c: x.c, color: x.cell.font.color || null })) : null;
}
async function paintTable(ctx, shape, colour) {
  const cells = await tableCells(ctx, shape); if (!cells) return false;
  cells.forEach(x => { try { x.cell.font.color = colour; } catch (e) {} });
  await ctx.sync(); return true;
}
function undoPaint() {
  const u = $('undoBtn'), r = $('redoBtn');
  if (u) u.disabled = busy || !supported || !undoStack.length;
  if (r) r.disabled = busy || !supported || !redoStack.length;
}
// how the objects are now, to go back to it from the other side
async function snapState(ctx, slide, ids) {
  const sh = ctx.presentation.slides.getItem(slide).shapes; sh.load('items/id,items/name,items/left,items/type'); await ctx.sync();
  const list = ids.map(id => sh.items.find(x => x.id === id)).filter(Boolean);
  const fonts = list.map(x => { if (!['TextBox', 'GeometricShape'].includes(x.type)) return null; try { const f = x.textFrame.textRange.font; f.load('color,bold'); return f; } catch (e) { return null; } });
  await ctx.sync();
  const cells = []; for (const x of list) cells.push(x.type === 'Table' ? await tableColours(ctx, x) : null);
  return { slide, items: list.map((x, k) => ({ id: x.id, name: x.name, left: x.left, color: fonts[k] ? fonts[k].color : null, bold: fonts[k] ? fonts[k].bold : null, cells: cells[k] })) };
}
async function stepMark(dir) {
  const from = dir < 0 ? undoStack : redoStack, to = dir < 0 ? redoStack : undoStack;
  const u = from.pop(); undoPaint(); if (!u) return 0;
  const n = await run(async ctx => {
    // a correct choice grouped with its circle: the group is opened first (undo), and made again after (redo)
    if (u.group) { const sh0 = ctx.presentation.slides.getItem(u.slide).shapes; sh0.load('items/id'); await ctx.sync(); const g = sh0.items.find(x => x.id === u.group); if (g) { try { g.group.ungroup(); await ctx.sync(); } catch (e) {} } }
    const snap = await snapState(ctx, u.slide, u.items.map(i => i.id));
    const sh = ctx.presentation.slides.getItem(u.slide).shapes; sh.load('items/id'); await ctx.sync();
    let n = 0;
    if (u.group) snap.regroup = true;
    // the filled circles of a correct choice: undo takes them away, redo draws them again
    if (u.added) { for (const a of u.added) { const c = sh.items.find(x => x.id === a.id); if (c) c.delete(); } snap.redraw = u.added.map(a => a.d); }
    to.push(snap);
    if (u.redraw) { const made = u.redraw.map(d => ({ c: makeDot(ctx, sh, d), d })); made.forEach(x => x.c.load('id')); await ctx.sync(); snap.added = made.map(x => ({ id: x.c.id, d: x.d })); }
    for (const it of u.items) {
      const s = sh.items.find(x => x.id === it.id); if (!s) continue;
      s.name = it.name; s.left = it.left; n++;
      if (it.color || it.bold != null) { try { const f = s.textFrame.textRange.font; if (it.color) f.color = it.color; if (it.bold != null) f.bold = it.bold; } catch (e) {} }
      if (it.cells) { try { const t = s.getTable(); for (const c of it.cells) if (c.color) t.getCellOrNullObject(c.r, c.c).font.color = c.color; } catch (e) {} }
    }
    await ctx.sync();
    if (u.regroup && snap.added && snap.added.length && u.items.length === 1) {
      const gid = await groupDot(ctx, sh, u.items[0].id, snap.added[0].id);
      if (gid) { snap.group = gid; snap.items = snap.items; }
    }
    return n;
  });
  undoPaint(); return n;
}
// the correct choice, readable in black and white too: its circled letter (ⓐ…ⓩ) gets a filled blue circle over it with
// the plain letter in white (the circled letter under it turns white). On «Hide solutions» the circle goes (it is a
// solution) and the letter comes back black, like the other options.
const DOT_FILL = '#1F71DE';
// the box and its circle as one group (so they move together); «Show / Hide solutions» handle the group as one choice
async function groupDot(ctx, shapes, boxId, dotId) {
  try {
    const g = shapes.addGroup([boxId, dotId]); g.name = 'UULA:correct UULA CorrectGroup'; g.load('id'); await ctx.sync();
    return g.id;
  } catch (e) { return null; }
}
function makeDot(ctx, shapes, d) {
  const c = shapes.addGeometricShape(((PowerPoint.GeometricShapeType || {}).ellipse) || 'Ellipse', { left: d.left, top: d.top, width: d.size, height: d.size });
  c.name = 'UULA:answer UULA CorrectDot';
  try { c.fill.setSolidColor(DOT_FILL); } catch (e) {}
  try { c.lineFormat.visible = false; } catch (e) {}
  try {
    const tf = c.textFrame; tf.wordWrap = false; tf.autoSizeSetting = 'AutoSizeNone';
    tf.leftMargin = 0; tf.rightMargin = 0; tf.topMargin = 0; tf.bottomMargin = 0; tf.verticalAlignment = 'Middle';
    tf.textRange.text = d.letter;
    const f = tf.textRange.font; f.color = '#FFFFFF'; f.size = d.font; f.bold = true; if (d.name) f.name = d.name;
    tf.textRange.paragraphFormat.horizontalAlignment = 'Center';
  } catch (e) {}
  return c;
}
// the place of the letter is measured, not guessed: a hidden sample box with the same letters, font and size is written
// off the slide and PowerPoint's own width of it gives where the letter ends (from the start side of the line).
// Returns null when the letter can't be placed for sure (then the caller highlights the letter in the text instead).
let dotMeasure = '';
async function dotCorrect(ctx, shapes, s, slideId) {
  dotMeasure = '';
  if (!['TextBox', 'GeometricShape'].includes(s.type)) return null;
  const tf = s.textFrame, tr = tf.textRange;
  tr.load('text'); try { tf.load('leftMargin,rightMargin,topMargin,bottomMargin,verticalAlignment'); } catch (e) {} try { tr.paragraphFormat.load('horizontalAlignment'); } catch (e) {}
  s.load('left,top,width,height'); await ctx.sync();
  const text = tr.text || '';
  const first = text.split(/[\r\n\v]/)[0];
  // the circled letters of the first line; several → the blue one
  const at = []; for (let i = 0; i < first.length; i++) if (/[ⓐ-ⓩ]/.test(first[i])) at.push(i);
  if (!at.length) { dotMeasure = 'no letter: ' + JSON.stringify(first.slice(0, 12)); return null; }
  let idx = at[0];
  if (at.length > 1) {
    const subs = at.map(i => { const x = tr.getSubstring(i, 1); try { x.font.load('color'); } catch (e) {} return x; });
    await ctx.sync();
    const blue = c => { const h = /^#?([0-9a-f]{6})$/i.exec(c || ''); if (!h) return false; const v = parseInt(h[1], 16), r = v >> 16, b = v & 255; return b > 150 && r < 120 && b - r > 60; };
    const k = subs.findIndex(x => { try { return blue(x.font.color); } catch (e) { return false; } });
    if (k < 0) { dotMeasure = 'no blue letter'; return null; }
    idx = at[k];
  }
  const sub = tr.getSubstring(idx, 1); try { sub.font.load('size,name'); } catch (e) {} await ctx.sync();
  const fs = sub.font.size || 12, fname = sub.font.name || null;
  // the two samples: the line up to the letter (included), and the letter alone
  const sample = str => {
    const t = shapes.addTextBox(str, { left: -3000, top: -3000, width: 10, height: 10 });
    try { const f = t.textFrame; f.wordWrap = false; f.autoSizeSetting = 'AutoSizeShapeToFitText'; f.leftMargin = 0; f.rightMargin = 0; f.topMargin = 0; f.bottomMargin = 0; const ft = f.textRange.font; ft.size = fs; if (fname) ft.name = fname; } catch (e) {}
    return t;
  };
  // PowerPoint keeps a sample box at a minimum size and adds room around it: every sample is made long (ten more
  // letters after it) and the sizes are taken by difference — ten letters vs eleven (one letter), two lines vs three
  const L1 = first[idx], TEN = L1.repeat(10);
  const pre = sample(first.slice(0, idx + 1) + TEN), ten = sample(TEN), eleven = sample(TEN + L1), r2 = sample(TEN + '\n' + TEN), r3 = sample(TEN + '\n' + TEN + '\n' + TEN);
  await ctx.sync();
  [pre, ten, eleven, r2, r3].forEach(x => x.load('width,height')); await ctx.sync();
  const g = eleven.width - ten.width, lh = r3.height - r2.height;
  const wPre = pre.width - ten.width;                  // the line up to the letter (included)
  [pre, ten, eleven, r2, r3].forEach(x => x.delete()); await ctx.sync();
  // the sizes did not follow the text: not sure → the other way
  dotMeasure = 'g=' + g.toFixed(1) + ' lh=' + lh.toFixed(1) + ' pre=' + wPre.toFixed(1) + ' fs=' + fs;
  // (the circled letter's advance is wide in the Mac fonts — about 1.65 × the size — so only absurd values are refused)
  if (!(g > fs * 0.4 && g < fs * 3 && lh > fs * 0.6 && lh < fs * 4 && wPre >= g - 0.5)) return null;
  const gw = g, pad = 0;
  // the start side of the line: right for Arabic text (or a right-to-left mark), left otherwise
  const rtl = /^[\s]*‏/.test(first) || (/[؀-ۿ]/.test(text) && !/^[\s]*‎/.test(first));
  const al = tr.paragraphFormat.horizontalAlignment;
  const lm = tf.leftMargin || 0, rm = tf.rightMargin || 0, tm = tf.topMargin || 0, bm = tf.bottomMargin || 0;
  // the paragraph's own margins (marL / indent) and alignment, and the box insets, read from the slide itself
  let geo = null;
  try {
    const nm0 = s.name; s.name = nm0 + ' #urdot'; await ctx.sync();
    const ex = ctx.presentation.slides.getItem(slideId).exportAsBase64(); await ctx.sync();
    s.name = nm0; await ctx.sync();
    const pkg = await UR.openPackage(ex.value), doc = UR.parseXml(pkg.files.slide), A = UR.NS.a, P = UR.NS.p;
    const nv = [...doc.getElementsByTagNameNS(P, 'cNvPr')].find(n => / #urdot$/.test(n.getAttribute('name') || ''));
    const sp = nv && nv.parentNode && nv.parentNode.parentNode;
    if (sp) {
      const bp = sp.getElementsByTagNameNS(A, 'bodyPr')[0], p0 = sp.getElementsByTagNameNS(A, 'p')[0], pr = p0 && [...p0.children].find(c => c.localName === 'pPr');
      const at = (el, a, d) => el && el.hasAttribute(a) ? +el.getAttribute(a) : d;
      geo = { lIns: at(bp, 'lIns', 91440) / 12700, rIns: at(bp, 'rIns', 91440) / 12700, tIns: at(bp, 'tIns', 45720) / 12700, bIns: at(bp, 'bIns', 45720) / 12700,
        marL: at(pr, 'marL', 0) / 12700, indent: at(pr, 'indent', 0) / 12700, algn: pr && pr.getAttribute('algn') || null, rtl: pr && pr.getAttribute('rtl') === '1' };
    }
  } catch (e) { geo = null; }
  const RTL = geo ? (geo.rtl || (geo.algn === 'r' && rtl)) : rtl;
  const L0 = geo ? geo.lIns : lm, R0 = geo ? geo.rIns : rm, T0 = geo ? geo.tIns : tm, B0 = geo ? geo.bIns : bm;
  // the line starts after the paragraph margin and the first-line indent (on the right for right-to-left)
  const inStart = geo ? geo.marL + geo.indent : 0;
  const atStart = geo ? (RTL ? geo.algn !== 'l' && geo.algn !== 'ctr' : geo.algn !== 'r' && geo.algn !== 'ctr') : al !== 'Center';
  let cx;
  // the circle of the glyph sits at the start of its advance (the rest of the advance is room after it):
  // its centre is half a font size after the text before it
  const off = (wPre - gw) + fs * 0.55;
  if (atStart) cx = RTL ? s.left + s.width - R0 - inStart - off : s.left + L0 + inStart + off;
  else {
    const all = sample(first + TEN), t2 = sample(TEN); await ctx.sync(); all.load('width'); t2.load('width'); await ctx.sync(); const wl = all.width - t2.width; all.delete(); t2.delete(); await ctx.sync();
    const inner0 = s.left + L0 + (RTL ? 0 : inStart), inner1 = s.left + s.width - R0 - (RTL ? inStart : 0);
    const lineL = (geo ? geo.algn === 'ctr' : al === 'Center') ? (inner0 + inner1) / 2 - wl / 2 : RTL ? inner0 : inner1 - wl;
    cx = RTL ? lineL + wl - off : lineL + off;
  }
  const lines0 = text.split(/[\r\n\v]/).length;
  // one line in its box: the line is the box minus its insets (exact); otherwise the measured line height
  const lineH = lines0 === 1 && s.height - T0 - B0 > fs * 0.6 ? Math.min(lh, s.height - T0 - B0) : lh;
  const va0 = tf.verticalAlignment;
  const top0 = va0 === 'Middle' && lines0 === 1 ? s.top + (s.height - lineH) / 2 : va0 === 'Bottom' && lines0 === 1 ? s.top + s.height - B0 - lineH : s.top + T0;
  const cyM = top0 + lineH * 0.5;
  const cy = cyM;
  // the circle drawn in the glyph is about the size of the font (its advance has room on both sides)
  const dia = Math.round(fs * 1.02 * 10) / 10;
  // already done (pressed twice): one circle is enough
  const all = shapes; all.load('items/name,items/left,items/top,items/width,items/height'); await ctx.sync();
  if (all.items.some(x => /UULA CorrectDot/.test(x.name || '') && Math.abs(x.left + x.width / 2 - cx) < dia / 2 && Math.abs(x.top + x.height / 2 - cy) < dia / 2)) return { id: null };
  sub.font.color = '#FFFFFF';
  const d = { left: Math.round((cx - dia / 2) * 10) / 10, top: Math.round((cy - dia / 2) * 10) / 10, size: dia, font: Math.round(fs * 0.95 * 2) / 2, letter: String.fromCharCode(first.charCodeAt(idx) - 0x24D0 + 97), name: null };
  const c = makeDot(ctx, shapes, d);
  c.load('id'); await ctx.sync();
  return { id: c.id, d };
}
let fillAfter = false;
async function quietMark(role, keepColour) {
  fillAfter = false;
  const id = await currentId();
  const hiddenNow = (role === 'answer' || role === 'graph') && await slideSolHidden(id);
  const W = hiddenNow ? (await getSize()).W : 0;
  return run(async ctx => {
    const shapes = ctx.presentation.getSelectedShapes(); shapes.load('items/name,items/type,items/left,items/top,items/width,items/height'); await ctx.sync();
    const sel = shapes.items;
    if (!sel.length) return 0;
    // what they were, for «Undo»
    const fonts = sel.map(x => { if (!['TextBox', 'GeometricShape'].includes(x.type)) return null; try { const f = x.textFrame.textRange.font; f.load('color,bold'); return f; } catch (e) { return null; } });
    sel.forEach(x => x.load('id')); await ctx.sync();
    // a table marked as (part of) a solution: its text turns solution blue at once
    const blueTable = role === 'answer';
    const cells = []; for (const x of sel) cells.push(blueTable && x.type === 'Table' ? await tableColours(ctx, x) : null);
    undoStack.push({ slide: id, items: sel.map((x, k) => ({ id: x.id, name: x.name, left: x.left, color: fonts[k] ? fonts[k].color : null, bold: fonts[k] ? fonts[k].bold : null, cells: cells[k] })) });
    if (undoStack.length > 30) undoStack.shift();
    redoStack.length = 0;
    undoPaint();
    let all = null;
    if (hiddenNow) { all = ctx.presentation.slides.getItem(id).shapes; all.load('items/name,items/left'); await ctx.sync(); }
    const base = n => (n || '').replace(/ #ursel$/, '').replace(/ #g-\w+$/, '').replace(/^UULA Sol(Hidden|View) /, '').replace(/^UULA:[a-z]+\s*/, '');
    // several objects marked «حل بياني» together: one tag, so they get one grid over all of them
    const gTag = role === 'graph' && sel.length > 1 ? ' #g-' + Date.now().toString(36).slice(-5) : '';
    const gAll = [];
    for (const s of sel) {
      if (hiddenNow && /^UULA SolView /.test(s.name || '')) {
        // the student's copy of a question still showing part of a solution: the copy goes, its original (kept aside) is now a solution
        const b = base(s.name), orig = all.items.find(x => /^UULA SolHidden /.test(x.name || '') && base(x.name) === b);
        if (orig) orig.name = 'UULA SolHidden UULA:answer ' + b;
        s.delete(); continue;
      }
      s.name = 'UULA:' + role + ' ' + base(s.name) + gTag;
      if (blueTable && s.type === 'Table') await paintTable(ctx, s, '#' + (QUIET.answer || '1F71DE'));
      if (QUIET[role] && !keepColour && ['TextBox', 'GeometricShape'].includes(s.type)) {
        try { const f = s.textFrame.textRange.font; f.color = '#' + QUIET[role]; if (role === 'correct') f.bold = true; } catch (e) {}
      }
      // the correct choice: its circled letter is filled in the text itself right after (see fillSlide)
      if (role === 'correct' && ['TextBox', 'GeometricShape'].includes(s.type)) {
        await ctx.sync();
        const dot = await dotCorrect(ctx, ctx.presentation.slides.getItem(id).shapes, s, id).catch(e => { dotMeasure = (dotMeasure ? dotMeasure + ' ' : '') + 'err: ' + errText(e); return null; });
        if (dot && dot.id) {
          const u = undoStack[undoStack.length - 1];
          (u.added = u.added || []).push(dot);
          if (sel.length === 1) { const gid = await groupDot(ctx, ctx.presentation.slides.getItem(id).shapes, s.id, dot.id); if (gid) u.group = gid; }
        }
        // the place could not be measured: the letter is highlighted in the text instead (see fillSlide)
        if (!dot) { s.name = s.name + ' #urfill'; fillAfter = true; }
      }
      // the solutions of this slide are hidden now: this one goes aside too, and «Show solutions» brings it back
      // (a graph leaves the empty grid in its place)
      if (hiddenNow && role === 'graph' && gTag) { gAll.push(s); continue; }
      if (hiddenNow && role === 'graph') { await ctx.sync(); await gridOverShape(ctx, ctx.presentation.slides.getItem(id).shapes, s, W, []); continue; }
      if (hiddenNow) { s.name = 'UULA SolHidden ' + s.name; s.left = s.left + 3 * W; }
    }
    if (gAll.length) {
      // one grid over all of them, then each goes aside
      gAll.forEach(x => x.load('left,top,width,height,name')); await ctx.sync();
      const x0 = Math.min(...gAll.map(x => x.left)), y0 = Math.min(...gAll.map(x => x.top));
      const x1 = Math.max(...gAll.map(x => x.left + x.width)), y1 = Math.max(...gAll.map(x => x.top + x.height));
      await gridOverShape(ctx, ctx.presentation.slides.getItem(id).shapes, { name: gAll[0].name, left: x0, top: y0, width: x1 - x0, height: y1 - y0 }, W, []);
      gAll.forEach(x => { x.name = 'UULA SolHidden ' + x.name; x.left = x.left + 3 * W; });
    }
    await ctx.sync();
    return hiddenNow ? -sel.length : sel.length;
  });
}
// «Suspended»: a yellow frame over the selection, the content faded under it, and «مـعـلـق» with the warning
// triangle in the middle — drawn in place and grouped (the content itself stays as it is, under it)
function suspendSay(r) {
  if (!r.n) return L('تعذّر رسم إطار «معلّق».', 'Could not draw the «suspended» frame.');
  return (r.n < 0 ? L('تمت إضافة «معلّق» في الأسفل.', '«Suspended» was added at the bottom.') : L('وُضع إطار «معلّق» حول المحدد.', 'The «suspended» frame was put around the selection.')) + (r.failed && r.failed.length ? L(' لم يقبل الباوربوينت: ', ' PowerPoint refused: ') + r.failed.join('، ') : '');
}
async function suspendSelected() {
  return run(async ctx => {
    const slides = ctx.presentation.getSelectedSlides(); slides.load('items/id');
    const shapes = ctx.presentation.getSelectedShapes(); shapes.load('items/left,items/top,items/width,items/height');
    await ctx.sync();
    if (!slides.items.length) return { n: 0 };
    const sid = slides.items[0].id;
    const sh = ctx.presentation.slides.getItem(sid).shapes;
    let X, Y, Wd, Ht, n = shapes.items.length;
    if (n) {
      const x0 = Math.min(...shapes.items.map(s => s.left)), y0 = Math.min(...shapes.items.map(s => s.top));
      const x1 = Math.max(...shapes.items.map(s => s.left + s.width)), y1 = Math.max(...shapes.items.map(s => s.top + s.height));
      const pad = 6; X = x0 - pad; Y = y0 - pad; Wd = x1 - x0 + 2 * pad; Ht = y1 - y0 + 2 * pad;
    } else {
      // nothing selected: the same box on its own, under the last object, as big as the booklet's «suspended» box
      // (the full width of the page, about 74pt high)
      const pkg = await UR.openPackage(await exportSlide(sid));
      const ft = URT.freeTop(pkg, 1);
      X = 0; Wd = pkg.slideW / PT; Y = ft.top / PT; Ht = 5.5 * UR.ROW / PT; n = -1;
    }
    const failed = [];
    // each step on its own: one refusal does not stop the rest
    const step = async (what, fn) => { try { fn(); await ctx.sync(); return true; } catch (e) { failed.push(what); return false; } };
    let box = null;
    if (!(await step('frame', () => { box = sh.addGeometricShape('RoundRectangle', { left: X, top: Y, width: Wd, height: Ht }); })))
      await step('frame2', () => { box = sh.addGeometricShape('Rectangle', { left: X, top: Y, width: Wd, height: Ht }); });
    if (!box) return { n: 0, failed };
    await step('name', () => { box.name = 'UULA Suspended'; });
    // white, 40% see-through: the content shows faded under it; the yellow line is solid
    await step('fill', () => { box.fill.setSolidColor('#FFFFFF'); });
    await step('see-through', () => { box.fill.transparency = 0.4; });
    await step('line', () => { box.lineFormat.visible = true; box.lineFormat.color = '#F5C242'; box.lineFormat.weight = 1.5; });
    await step('corners', () => { box.adjustments.set(0, Math.min(0.5, 5 / Math.min(Wd, Ht))); });
    // the words written inside the rectangle itself, in its middle
    await step('words', () => {
      const tf = box.textFrame; tf.wordWrap = true; tf.autoSizeSetting = 'AutoSizeNone'; tf.verticalAlignment = 'Middle';
      tf.textRange.text = '⚠️ معلق';
      const f = tf.textRange.font; f.name = 'UULA Sans'; f.size = 20; f.bold = true; f.color = '#F5C242';
      tf.textRange.paragraphFormat.horizontalAlignment = 'Center';
    });
    return { n, failed: failed.filter(f => f !== 'frame' && f !== 'corners') };
  });
}
// fill the correct choices of one slide (in place when possible, otherwise the slide is rebuilt); returns the result
async function fillSlide(id, all) {
  const pkg = await UR.openPackage(await exportSlide(id));
  const r = UR.fillCorrect(pkg, all);
  if (!r.count && !r.dots && !/ #urfill/.test(pkg.files.slide)) return Object.assign(r, { id });
  // the highlight behind a letter can't be set in place by the PowerPoint API: the slide is rebuilt
  const newId = await insertAfter(await UR.buildPackage(pkg, r.xml, null), id);
  await deleteSlide(id);
  await run(async ctx => { ctx.presentation.setSelectedSlides([newId]); await ctx.sync(); }).catch(() => {});
  return Object.assign(r, { id: newId });
}
// «الخيار الصحيح» with nothing selected: a clear message (the hint line above the list too)
function needCorrect() {
  const msg = L('حدّد الخيار الصحيح أولًا', 'Select the correct choice first');
  say(msg + '.');
  const h = $('selHint'); if (!h) return;
  h.dataset.on = 'need'; h.innerHTML = msg + ' <b>!</b>';
  clearTimeout(needTimer); needTimer = setTimeout(selPaint, 3500);
}
// (kept, not on a button now) every choice marked correct before (or whose circled letter is blue) on the
// selected slides gets its filled circle, all at once
async function correctAll() {
  if (busy || !supported) return;
  busy = true; lock(); res.innerHTML = '';
  const ids = await selIds().catch(() => []);
  await snapOp(ids);
  try {
    if (!ids.length) { say(L('حدّد شريحة أولًا.', 'Select a slide first.')); return; }
    let done = 0, slides = 0, skipped = 0;
    const keep = [];
    for (let k = 0; k < ids.length; k++) {
      prog(k / ids.length);
      const r = await fillSlide(ids[k], true).catch(e => { line('err', '✗ ' + esc(errText(e))); return { count: 0, skipped: 0, id: ids[k] }; });
      keep.push(r.id || ids[k]); skipped += r.skipped || 0;
      if (r.count) { done += r.count; slides++; }
    }
    prog(null);
    await run(async ctx => { ctx.presentation.setSelectedSlides(keep); await ctx.sync(); }).catch(() => {});
    if (skipped) line('warn', L('• خيارات مميزة كصحيحة لم أعرف أي حرف فيها هو الصحيح (أكثر من حرف بنفس اللون): ', '• Choices marked correct where the right letter is unclear (several letters of one colour): ') + skipped + '.');
    const q = done === 1 ? 'سؤال واحد' : done === 2 ? 'سؤالين' : done <= 10 ? done + ' أسئلة' : done + ' سؤالًا';
    say(done ? L('ظُلّل حرف الإجابة الصحيحة في ' + q + (ids.length > 1 ? '، في ' + (slides === 2 ? 'شريحتين' : cnt(slides)) : '') + '.', 'The correct letter was highlighted in ' + done + ' questions' + (ids.length > 1 ? ', in ' + cnt(slides) : '') + '.')
      : L('لم أجد خيارات مميزة كصحيحة (أو حرفها أزرق) بحرف غير مظلّل. لتمييز خيار: حدّده ثم اضغط الزر.', 'No choice marked correct (or with a blue letter) left unhighlighted. To mark one: select it, then press the button.'));
  } catch (e) { say(L('تعذّر: ', 'Could not: ') + errText(e)); }
  finally { busy = false; lock(); }
}
async function pinRole(role, keepColour, label) {
  if (busy || !supported) return;
  if (role === 'correct') {
    const n = await run(async ctx => { const ss = ctx.presentation.getSelectedShapes(); ss.load('items'); await ctx.sync(); return ss.items.length; }).catch(() => 0);
    if (!n) return needCorrect();
  }
  if (role === 'cancelled') return insertTemplate('cancelled');
  busy = true; lock(); rsay('');
  await snapOp([await currentId().catch(() => null)].filter(Boolean));
  if (role in QUIET) {
    try {
      let n = await quietMark(role, keepColour);
      if (fillAfter) { const id0 = await currentId().catch(() => null); if (id0) { await fillSlide(id0, false).catch(() => null); undoStack.length = 0; redoStack.length = 0; undoPaint(); } }
      if (fillAfter) { rsay(L('تعذّر قياس مكان الحرف، فظُلّل بدل الدائرة.', 'The letter could not be measured, so it was highlighted instead.') + (dotMeasure ? ' [' + dotMeasure + ']' : '')); return; }
      if (n < 0 && role === 'graph') { rsay(L('عُلِّم كحل بياني ووُضعت مكانه الشبكة الفارغة، لأن حلول الشريحة مخفية الآن. يرجع مع «إظهار الحلول».', 'Marked as a graph solution and replaced by the empty grid, since the slide\'s solutions are hidden now. «Show solutions» brings it back.')); return; }
      if (n < 0) { rsay(L('عُلِّم كحل وأُخفي، لأن حلول الشريحة مخفية الآن. يظهر مع «إظهار الحلول».', 'Marked as a solution and hidden, since the slide\'s solutions are hidden now. «Show solutions» brings it back.')); return; }
      rsay(!n ? L('حدّد أولًا الكائن الذي تريد تمييزه.', 'First select the object to mark.')
        : role === 'given' ? L('عُلِّم كجزء من السؤال: يبقى ظاهرًا عند إخفاء الحلول.', 'Marked as part of the question: it stays when solutions are hidden.')
        : role === 'correct' ? L('عُلِّم كخيار صحيح: صار حرفه دائرة مملوءة تظهر حتى في الطباعة بالأبيض والأسود، ويعود حرفًا عاديًا عند إخفاء الحلول.', 'Marked as the correct choice: its letter is now white on a blue highlight, clear even in black-and-white print; it turns back to a plain letter when solutions are hidden.')
        : role === 'graph' ? L('عُلِّم كحل بياني: تحل مكانه شبكة فارغة عند إخفاء الحلول.', 'Marked as a graph solution: an empty grid takes its place when solutions are hidden.')
        : keepColour ? L('عُلِّم كحل: يُخفى عند إخفاء الحلول.', 'Marked as a solution: it is hidden when solutions are hidden.') : L('عُلِّم كحل (أزرق): يُخفى عند إخفاء الحلول.', 'Marked as a solution (blue): it is hidden when solutions are hidden.'));
    } catch (e) { rsay(L('تعذّر التمييز: ', 'Could not mark: ') + errText(e)); }
    finally { busy = false; lock(); }
    return;
  }
  let slideId = null;
  try {
    const got = await run(async ctx => {
      const slides = ctx.presentation.getSelectedSlides(); slides.load('items/id');
      const shapes = ctx.presentation.getSelectedShapes(); shapes.load('items/name,items/type');
      await ctx.sync();
      if (!slides.items.length || !shapes.items.length) return null;
      shapes.items.forEach(s => { s.name = (s.name || '').replace(/ #ursel$/, '') + ' #ursel'; });
      await ctx.sync();
      // pictures (an equation from UULA Arabic Math, a graph …), groups and other objects are not text boxes
      const other = shapes.items.some(s => !['TextBox', 'GeometricShape'].includes(s.type));
      return { id: slides.items[0].id, n: shapes.items.length, other };
    });
    if (!got) { rsay(L('حدّد مربعًا في الشريحة أولًا.', 'Select a box on the slide first.')); return; }
    // several objects selected and a frame chosen: one frame around all of them
    // a picture or other object in the selection: the frame goes around it (as for several objects)
    if ((got.n > 1 || got.other) && FRAME_ROLES.includes(role)) {
      if (await wrapSelected(got.id, role)) rsay(got.n > 1 ? L('وُضع إطار واحد حول العناصر المحددة.', 'One frame was put around the selected objects.') : L('وُضع الإطار حول العنصر المحدد.', 'The frame was put around the selected object.'));
      return;
    }
    slideId = got.id;
    const pkg = await UR.openPackage(await exportSlide(slideId));
    let r;
    try { r = UR.applyRole(pkg, role, { dir: mcqDir }); if (['given', 'correct'].includes(role)) r.targets = []; }
    catch (e) { await clearSel(slideId); rsay(e.message === 'nosel' ? L('حدّد مربعًا في الشريحة أولًا.', 'Select a box on the slide first.') : L('تعذّر التحويل: ', 'Could not restyle: ') + errText(e)); return; }
    // in place when it can be done exactly (nothing moves on screen); otherwise the slide is rebuilt
    let newId = slideId;
    if (!(await UQ.apply(slideId, pkg.files.slide, r.xml, exportSlide).catch(() => false))) {
      newId = await insertAfter(await UR.buildPackage(pkg, r.xml, r.rels), slideId);
      await deleteSlide(slideId);
    }
    slideId = null;
    // real text heights: fit the container around the text
    await run(async ctx => {
      const { map } = await shapesByMark(ctx, newId);
      for (const t of r.targets.filter(t => t.otherForm && map[t.idx])) await fitOtherForm(ctx, map[t.idx], t.icon != null ? map[t.icon] : null, t.otherForm);
      const texts = r.targets.filter(t => t.kind === 'text' && !t.otherForm && map[t.idx]);
      texts.forEach(t => { const s = map[t.idx]; try { s.textFrame.wordWrap = true; s.textFrame.autoSizeSetting = 'AutoSizeShapeToFitText'; } catch (e) {} });
      await ctx.sync();
      texts.forEach(t => map[t.idx].load('height,top'));
      await ctx.sync();
      for (const t of texts) {
        if (!t.box || !map[t.box]) continue;
        const h = map[t.idx].height, other = t.boxType === 'other';
        const b = map[t.box]; b.top = t.top / PT; b.height = other ? h + 8 : h + 3 * 13.3;
        if (t.line != null && map[t.line]) map[t.line].height = Math.max(13.3, h - 17);
      }
      await ctx.sync();
      // on the page grid: two grid steps under what is above, and what is under keeps two grid steps
      const sh = ctx.presentation.slides.getItem(newId).shapes;
      sh.load('items/name,items/left,items/top,items/width,items/height'); await ctx.sync();
      const H = r.H / PT;
      const rects = sh.items.map((s, k) => ({ key: k, x: s.left * PT, y: s.top * PT, w: s.width * PT, h: s.height * PT,
        fixed: /^UULA (Footer|Watermark)|^CustomPageNumber_/.test((s.name || '').replace(/ #ur\d+$/, '')) || s.top > H - 54 || s.left + s.width <= 0 || s.left >= r.W / PT }));
      const keyOf = idx => { const s = map[idx]; return s ? sh.items.findIndex(x => x.name === s.name) : -1; };
      const order = r.targets.slice().sort((a, c) => (rects[keyOf(a.idx)] || {}).y - (rects[keyOf(c.idx)] || {}).y);
      for (const t of order) {
        const tk = keyOf(t.idx); if (tk < 0) continue;
        const group = [tk, t.box != null ? keyOf(t.box) : -1, t.icon != null ? keyOf(t.icon) : -1, t.line != null ? keyOf(t.line) : -1].filter(k => k >= 0);
        // every text stays in its place (and so in its order); only the unit / lesson titles go to their fixed places,
        // and a frame drawn around a text pushes what is under it down to make room
        const fixedPlace = t.role === 'chapter' || t.role === 'lesson';
        const mv = UR.reflow(rects, group, { textKey: tk, keepX: !!t.box || fixedPlace, keepY: !fixedPlace, noUp: fixedPlace, push: !!t.box });
        for (const [k, m] of Object.entries(mv)) {
          const R = rects[+k], s = sh.items[+k];
          if (m.y != null) { R.y = m.y; s.top = m.y / PT; }
          if (m.x != null) { R.x = m.x; s.left = m.x / PT; }
          if (m.w != null) { R.w = m.w; s.width = m.w / PT; }
        }
      }
      await ctx.sync();
      ctx.presentation.setSelectedSlides([newId]); await ctx.sync();
      try { const ids = r.targets.map(t => map[t.idx]).filter(Boolean).map(s => s.id); ctx.presentation.slides.getItem(newId).setSelectedShapes(ids); await ctx.sync(); } catch (e) {}
    });
    await unmark(newId);
    await clearSel(newId).catch(() => {});   // Design test 2026-12-22: a « #ursel» mark was left in a box's name
    rsay(role === 'given' ? L('عُلِّم كشكل من السؤال: يبقى ظاهرًا عند إخفاء الحلول.', 'Marked as part of the question: it stays when solutions are hidden.')
      : role === 'correct' ? L('عُلِّم كخيار صحيح (أزرق عريض): يتحول للأسود عند إخفاء الحلول.', 'Marked as the correct choice (bold blue): it turns black when solutions are hidden.')
      : role === 'choice' ? L('حُوِّل إلى خيارات.', 'Turned into options.')
      : ITEM[label || role] ? L('حُوِّل إلى «' + ITEM[label || role].ar + '».', 'Turned into «' + ITEM[label || role].en + '».') : L('تم.', 'Done.'));
  } catch (e) { if (slideId) await clearSel(slideId); rsay(L('تعذّر التحويل: ', 'Could not restyle: ') + errText(e)); }
  finally { busy = false; lock(); }
}

// ---------- subjects (SG 4.4 p.96–137; one tool with a subject switch, Zaher 2026-12-21) ----------
// Each subject has its own page: the guide's sections in the guide's order, the subject's own buttons inside their section.
// The choice is kept in the file (and on this computer for this file), like the direction of the options.
function subjName(id) { const s = USUB.LIST.find(x => x.id === id) || USUB.LIST.find(x => x.id === 'math'); return L(s.ar, s.en); }
function setSubject(v, store) {
  if (!USUB.LIST.some(x => x.id === v)) v = 'math';   // unknown saved value → Math
  subject = v;
  if (store) keepOpt('urSubject', v);
  buildRoleList(); lock();
}
function subjIcon(it) {
  const o = it.op || {}, col = o.color || (it.line && it.line.color) || '333333';
  return '<i class="ic" style="color:#' + col + ';font-weight:' + (o.b === false ? 400 : 700) + (o.i ? ';font-style:italic' : '') + '">' + it.sign + '</i>';
}
// the subject's own buttons of one section of the guide ('text' | 'questions'), as labelled rows: a list of buttons is
// one row with the subject's name; rows keep their own label (and the direction / letters switches)
function subjRows(sec) {
  const s = USUB.LIST.find(x => x.id === subject), it = USUB.ITEMS[subject];
  if (!s || !it) return [];
  const rows = Array.isArray(it) ? [{ label: s.short || s.ar, le: s.en, items: it }] : it.rows;
  return rows.map(r => Object.assign({}, r, { items: r.items.filter(x => (x.sec || r.sec || 'questions') === sec) })).filter(r => r.items.length)
    .map(r => (r.dir || r.letters) && !r.items.length ? null : r).filter(Boolean);
}
function subjBtn(it) {
  const b = document.createElement('button'); b.type = 'button'; b.className = 'tbtn'; b.dataset.sitem = it.id;
  b.title = L(it.tip[0], it.tip[1]); b.innerHTML = subjIcon(it) + '<span>' + L(it.ar, it.en) + '</span>';
  return btnKind(b, !!(it.tpl || it.zubda || it.symbols || it.noteHeads || it.line || it.ksaAnswers || USUB.sample(it)));
}
// the subject's icon (USUB.LIST ico) in its colour; the general page in grey
function subjSvg(x, sz) {
  return '<svg viewBox="0 0 16 16" width="' + sz + '" height="' + sz + '" aria-hidden="true" style="flex:none;color:#' + x.col + '" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round">' + (x.ico || '') + '</svg>';
}
function subjMenu(o) { $('subjMenu').hidden = !o; $('subjBtn').setAttribute('aria-expanded', String(o)); }
$('subjBtn').addEventListener('click', e => {
  e.stopPropagation();
  $('subjMenu').innerHTML = USUB.LIST.map(x => '<button type="button" role="menuitemradio" data-subj="' + x.id + '" aria-checked="' + (x.id === subject) + '" style="display:flex;align-items:center;gap:8px">' + subjSvg(x, 16) + '<span>' + L(x.ar, x.en) + '</span></button>' + (x.hr ? '<hr style="margin:4px 0;border:0;border-top:1px solid #e1e4e8">' : '')).join('');
  subjMenu($('subjMenu').hidden);
});
$('subjMenu').addEventListener('click', e => { const b = e.target.closest('button[data-subj]'); if (!b) return; subjMenu(false); setSubject(b.dataset.subj, true); say(L('المادة: ', 'Subject: ') + subjName(subject)); });
document.addEventListener('click', e => { if (!$('subjMenu').hidden && !e.target.closest('#subjWrap')) subjMenu(false); });
document.addEventListener('keydown', e => { if (e.key === 'Escape') subjMenu(false); });

// The cells the user selected (or put the cursor in), for «خلايا غير مستخدمة», «ارتفاع الصف», «عرض الجدول».
// The API does not say which cells are selected. In order, and never writing over selected text:
// 1) the selected text (Office's own selection read, no change) matched against the tables' cells;
// 2) a marker colour on the selected text, read back from the XML (Windows; the text itself is not touched);
// 3) only a bare cursor (nothing selected): a hidden marker character inserted at the cursor.
// Whatever was marked, the slide is put back AT ONCE from its XML exported before any mark (Zaher 2026-12-23: cells
// selected on the Mac lost their text: the marker replaced the selection and an early «select first» return left it).
// Returns { cells, pkg, slide } (slide = the id of the slide now, a restored copy if anything was marked) or null.
const CELL_MARK = '010203', CELL_CH = '\u2063\u2063';
function cellGrid(xml) {
  const doc = UR.parseXml(xml), out = [];
  const seen = new Set();   // a table with equations is twice in the XML (mc:Choice and its Fallback): the first
  for (const fr of doc.getElementsByTagNameNS(UR.NS.p, 'graphicFrame')) {
    const id = (fr.getElementsByTagNameNS(UR.NS.p, 'cNvPr')[0] || { getAttribute: () => '' }).getAttribute('id');
    if (seen.has(id)) continue; seen.add(id);
    for (const tbl of fr.getElementsByTagNameNS(UR.NS.a, 'tbl'))
      out.push({ frame: id, rows: [...tbl.children].filter(x => x.localName === 'tr').map(tr => [...tr.children].filter(x => x.localName === 'tc')) });
  }
  return out;
}
const squash = s => (s || '').replace(/[\s\u200e\u200f\u2063\u00a0]+/g, '');
// the cells whose text, read row by row, is the selected text: the one rectangle of cells that gives it
function cellsByText(xml, sel) {
  const want = squash(sel); if (!want) return [];
  let best = null, n = 0;
  for (const t of cellGrid(xml)) {
    // the text of the cell with its equations (m:t), in order
    const txt = t.rows.map(r => r.map(tc => squash([...tc.getElementsByTagName('*')].filter(x => x.localName === 't').map(x => x.textContent).join(''))));
    const R = txt.length;
    for (let r0 = 0; r0 < R; r0++) for (let r1 = r0; r1 < R; r1++) {
      const C = Math.min(...txt.slice(r0, r1 + 1).map(r => r.length));
      for (let c0 = 0; c0 < C; c0++) for (let c1 = c0; c1 < C; c1++) {
        let s = ''; for (let r = r0; r <= r1 && s.length <= want.length; r++) for (let c = c0; c <= c1; c++) s += txt[r][c];
        if (s !== want) continue;
        const area = (r1 - r0 + 1) * (c1 - c0 + 1);
        if (!best || area > best.area) { best = { t, r0, r1, c0, c1, area }; n = 1; } else if (area === best.area) n++;
      }
    }
  }
  if (!best || n > 1) return [];                      // not found, or the same text in more than one place: unknown
  const cells = [];
  for (let r = best.r0; r <= best.r1; r++) for (let c = best.c0; c <= best.c1; c++) cells.push({ frame: best.t.frame, r, c });
  return cells;
}
function officeSel() {
  return new Promise(res => {
    try {
      const d = typeof Office !== 'undefined' && Office.context && Office.context.document;
      if (!d || !d.getSelectedDataAsync) return res(null);
      d.getSelectedDataAsync(Office.CoercionType.Text, r => res(r && r.status === 'succeeded' && typeof r.value === 'string' ? r.value : null));
    } catch (e) { res(null); }
  });
}
async function selectedCells(slideId) {
  const before = await exportSlide(slideId), pkg = await UR.openPackage(before);
  const find = async hit => {
    const cells = [];
    for (const t of cellGrid((await UR.openPackage(await exportSlide(slideId))).files.slide))
      t.rows.forEach((row, r) => row.forEach((tc, c) => { if (hit(tc)) cells.push({ frame: t.frame, r, c }); }));
    return cells;
  };
  // what is selected, read only: the text range's text (Windows), else Office's selection as text (Mac cells)
  const tr0 = await run(async ctx => { const tr = ctx.presentation.getSelectedTextRange(); tr.load('text'); await ctx.sync(); return { text: tr.text || '' }; }).catch(() => null);
  const os = tr0 ? null : await officeSel();
  const selText = tr0 ? tr0.text : os;
  // 1) selected text: the cells that hold it, nothing written
  let cells = selText ? cellsByText(pkg.files.slide, selText) : [];
  if (cells.length) return { cells, pkg, slide: slideId };
  let marked = false;
  try {
    // 2) a marker colour on the selected text (only the colour; the slide is restored below)
    if (tr0 && selText) {
      marked = await run(async ctx => { const tr = ctx.presentation.getSelectedTextRange(); tr.font.color = '#' + CELL_MARK; await ctx.sync(); return true; }).catch(() => false);
      if (marked) cells = await find(tc => [...tc.getElementsByTagNameNS(UR.NS.a, 'srgbClr')].some(x => (x.getAttribute('val') || '').toUpperCase() === CELL_MARK));
    }
    // 3) a bare cursor only (the selection read back as empty text): a marker character inserted there
    const has = tc => (tc.textContent || '').includes(CELL_CH);
    if (!cells.length && tr0 && tr0.text === '') {
      const put = await run(async ctx => { const tr = ctx.presentation.getSelectedTextRange(); tr.load('text,length'); await ctx.sync(); if (tr.text || tr.length) return false; tr.text = CELL_CH; await ctx.sync(); return true; }).catch(() => false);
      if (put) { marked = true; cells = await find(has); }
    }
    // PowerPoint for Mac gives no text range for a cursor in a table cell: the older API, only if its selection is empty
    if (!cells.length && !tr0 && os === '' && Office.context.document.setSelectedDataAsync) {
      const done = await new Promise(res => { try { Office.context.document.setSelectedDataAsync(CELL_CH, { coercionType: Office.CoercionType.Text }, r => res(!!r && r.status === 'succeeded')); } catch (e) { res(false); } });
      if (done) { marked = true; cells = await find(has); }
    }
  } finally {
    // anything marked: the slide back from its XML before the marks, at once, whatever happens next
    if (marked) {
      const back = await insertAfter(await UR.buildPackage(pkg, pkg.files.slide, null), slideId);
      await deleteSlide(slideId);
      await run(async ctx => { ctx.presentation.setSelectedSlides([back]); await ctx.sync(); }).catch(() => {});
      slideId = back;
    }
  }
  if (selText == null && !marked) return null;
  return { cells, pkg: await UR.openPackage(before), slide: slideId };
}
// «رموز إسلامية»: { none } = nothing selected (a new box), { at } = a text cursor in one box (no characters selected),
// null = a selection (the button converts it)
// the text selection or the text cursor, and its box. While typing in a box real PowerPoint gives no selected shape
// (getSelectedShapes is empty), so the box comes from the text range itself (getParentTextFrame → getParentShape),
// else from the one selected shape. null = no text selection, or a host without these APIs
async function textSel() {
  return run(async ctx => {
    let tr; try { tr = ctx.presentation.getSelectedTextRange(); tr.load('text,start,length'); await ctx.sync(); } catch (e) { return null; }
    if (!tr || tr.isNullObject || typeof tr.start !== 'number') return null;
    const text = tr.text || '', length = typeof tr.length === 'number' ? tr.length : text.length;
    let sh = null;
    try { sh = tr.getParentTextFrame().getParentShape(); sh.load('id,name'); await ctx.sync(); } catch (e) { sh = null; }
    if (!sh) {
      const shapes = ctx.presentation.getSelectedShapes(); shapes.load('items/id,items/name'); await ctx.sync();
      if (shapes.items.length !== 1) return { noShape: true, why: String(tr.start) + '/' + length };
      sh = shapes.items[0];
    }
    const all = sh.textFrame.textRange; all.load('text'); await ctx.sync();
    return { id: sh.id, start: tr.start, length, text, all: all.text || '' };
  }).catch(() => null);
}
// «رموز إسلامية»: { none } = nothing selected (a new box), { at } = where the symbol goes in the box (the text cursor,
// or the end of a whole box that has no phrase to convert); null = the button converts (a whole box with a phrase,
// or a selected part of the text)
async function symMode(ts) {
  if (ts) {
    // a text cursor (nothing selected in the text): the symbol goes there
    if (!ts.length || !ts.text.trim()) return { at: ts.start };
    // a selected part: converted only if it has a phrase, else the symbol goes after it
    if (ts.text.trim() !== ts.all.trim()) return USUB.hasHonorific(ts.text) ? null : { at: ts.start + ts.length };
    return USUB.hasHonorific(ts.all) ? null : { at: ts.all.length };
  }
  return run(async ctx => {
    const shapes = ctx.presentation.getSelectedShapes(); shapes.load('items/id'); await ctx.sync();
    if (!shapes.items.length) return { none: true };
    if (shapes.items.length > 1) return null;
    const all = shapes.items[0].textFrame.textRange; all.load('text');
    try { await ctx.sync(); } catch (e) { return null; }      // not a text box
    return USUB.hasHonorific(all.text || '') ? null : { at: (all.text || '').length };
  });
}
// the list under the button; resolves with the chosen symbol, or null (Esc, a click elsewhere)
function pickSymbol(btn, items) {
  return new Promise(done => {
    document.querySelectorAll('.symmenu').forEach(m => m.remove());
    const m = document.createElement('div'); m.className = 'menu symmenu'; m.setAttribute('role', 'menu');
    const list = items || USUB.symbols();
    m.innerHTML = list.map((x, i) => '<button type="button" role="menuitem" data-i="' + i + '">' + L(x.ar, x.en) + '</button>').join('');
    const r = (btn || document.body).getBoundingClientRect();
    Object.assign(m.style, { position: 'fixed', top: Math.round(r.bottom + 2) + 'px', insetInlineStart: 'auto', left: Math.max(4, Math.round(Math.min(r.left, innerWidth - 190))) + 'px', minWidth: '180px', zIndex: 50 });
    document.body.appendChild(m);
    // no room under the button (a card low in the pane: the menu was cut by the pane's bottom, Mac test 2026-12-22): open it above
    const h = m.offsetHeight;
    if (r.bottom + 2 + h > innerHeight - 4) {
      const up = r.top - 2 - h;
      if (up >= 4) m.style.top = Math.round(up) + 'px';
      else Object.assign(m.style, { top: '4px', maxHeight: (innerHeight - 8) + 'px', overflowY: 'auto' });
    }
    const close = v => { m.remove(); document.removeEventListener('click', away, true); document.removeEventListener('keydown', esc); done(v); };
    const away = e => { if (!m.contains(e.target)) { e.stopPropagation(); close(null); } };
    const esc = e => { if (e.key === 'Escape') close(null); };
    m.addEventListener('click', e => { const b = e.target.closest('button[data-i]'); if (b) close(list[+b.dataset.i]); });
    setTimeout(() => { document.addEventListener('click', away, true); document.addEventListener('keydown', esc); });
  });
}
// a subject button: the selected text (a part of a box, when only a part is selected) or the selected objects
// take the subject's style in their place; nothing moves
// the types of the selected shapes ('Table', 'TextBox', 'Image', 'Group' …)
async function selTypes() {
  return run(async ctx => { const ss = ctx.presentation.getSelectedShapes(); ss.load('items/type'); await ctx.sync(); return ss.items.map(x => x.type); }).catch(() => []);
}
// how many objects of the current slide are content (the footer, watermark and page number are not)
async function slideItems() {
  return run(async ctx => {
    const sl = ctx.presentation.getSelectedSlides(); sl.load('items'); await ctx.sync();
    if (!sl.items.length) return 0;
    const sh = sl.items[0].shapes; sh.load('items/name,items/top,items/left,items/width'); await ctx.sync();
    return sh.items.filter(x => !/^UULA (Footer|Watermark)|^CustomPageNumber_/.test((x.name || '').replace(/ #ur\d+$/, '')) && x.top < 779.5 - 54 && x.left + x.width > 0 && x.left < 540).length;
  }).catch(() => 0);
}
async function subjPress(id, btn, force) {
  let it = USUB.item(id);
  if (!it || busy || !supported) return;
  // «ارتفاع الصف» and «عرض الجدول» (Zaher 2026-12-21: «زرين فقط، واحد أفقي وواحد رأسي»): the guide's three sizes first
  if (it.menu) {
    const c = await pickSymbol(btn, it.menu); if (!c) return;
    it = Object.assign({}, it, it.menu === USUB.ROW_MENU ? { rowH: c.v } : { tWidth: c.v });
  }
  let again = null;   // «رموز إسلامية» found nothing to convert: the list of symbols, inserted at this place
  // «رموز إسلامية» with nothing selected or a text cursor: the list of symbols first, the chosen one goes in
  let mode = null, pick = null;
  // the text cursor or a selected part of the text, with its box (also while typing in it)
  const ts = it.symbols || (it.op && (it.op.brackets || it.op.marks)) ? await textSel() : null;
  // a text cursor PowerPoint does not tie to its box (an older PowerPoint without getParentTextFrame): say so plainly
  if (ts && ts.noShape) { say(L('حدّد مربع النص نفسه ثم ضع المؤشر فيه: PowerPoint لم يعطِ الأداة مكان المؤشر !', 'Select the text box, then put the cursor in it: PowerPoint did not give the cursor position!')); toast(L('PowerPoint لم يعطِ الأداة مكان المؤشر', 'PowerPoint did not give the cursor position')); return; }
  // p.99: «ملاحظة عربية»: the list of the headings, then a note box with the chosen one
  // a page template of the subject (p.145 «نموذج رسالة»): insert only
  if (it.tpl) {
    if (selNow && TABLE_TPLS.includes(it.tpl) && (await insertTemplate(it.tpl, true)) !== false) return;
    // a table selected + «جدول المتغيرات»: the table takes the design in its place (Design test 2026-12-22: a new one was added)
    if (selNow && it.tpl === 'varsTable' && (await selTypes()).every(t => t === 'Table')) return pinRole('table');
    // p.145 «نموذج رسالة» is a whole page at the guide's places: only on an empty slide (it covered the content)
    if (it.tpl === 'letter' && (await slideItems()) > 0) { const m = L('«نموذج رسالة» صفحة كاملة: أدرجه في شريحة فارغة !', '«Letter» is a whole page: insert it on an empty slide!'); say(m); toast(m); return; }
    return insertTemplate(it.tpl);
  }
  if (it.noteHeads) {
    const h = await pickSymbol(btn, it.noteHeads.map(t => ({ ar: t.replace(/:$/, ''), en: t.replace(/:$/, ''), head: t })));
    if (!h) return;
    URT.setOpt({ noteHead: h.head });
    try { await insertTemplate('note'); } finally { URT.setOpt({ noteHead: null }); }
    return;
  }
  if (it.symbols) {
    mode = force || await symMode(ts).catch(() => null);
    if (mode) { pick = await pickSymbol(btn, USUB.symbols(it.symbols)); if (!pick) return; }
  }
  busy = true; lock(); rsay('');
  await snapOp([await currentId().catch(() => null)].filter(Boolean));
  let slideId = null;
  try {
    // a selected part of the text of one box: «أقواس الآية» / «علامات « »» put only that part between them, «رموز
    // إسلامية» converts only the phrases in it (Zaher 2026-12-21)
    let range = null;
    if (ts && !pick && it.symbols !== 'marks' && ts.text.trim() && ts.text.trim() !== ts.all.trim()) {
      const lead = ts.text.length - ts.text.replace(/^\s+/, '').length, trail = ts.text.length - ts.text.replace(/\s+$/, '').length;
      range = { start: ts.start + lead, length: ts.length - lead - trail };
    }
    // 1) a part of the text of one box selected: only that part changes (the colours of a physics solution …)
    if (USUB.rangeOk(it.op)) {
      const part = await run(async ctx => {
        const shapes = ctx.presentation.getSelectedShapes(); shapes.load('items/type'); await ctx.sync();
        if (shapes.items.length > 1) return false;
        let tr = null; try { tr = ctx.presentation.getSelectedTextRange(); tr.load('text'); await ctx.sync(); } catch (e) { return false; }
        const t = tr && !tr.isNullObject ? (tr.text || '') : '';
        if (!t.trim()) return false;
        // the whole text of the box selected: the object path (it may also mark the box as a solution)
        if (shapes.items.length === 1 && ['TextBox', 'GeometricShape'].includes(shapes.items[0].type)) {
          const all = shapes.items[0].textFrame.textRange; all.load('text'); await ctx.sync();
          if ((all.text || '').trim() === t.trim()) return false;
        }
        const f = tr.font, o = it.op;
        if (o.color) f.color = '#' + o.color;
        if (o.b != null) f.bold = !!o.b;
        if (o.i != null) f.italic = !!o.i;
        if (o.font) f.name = o.font;
        if (o.sz) f.size = o.sz / 100;
        await ctx.sync(); return true;
      }).catch(() => false);
      if (part) { rsay(L('تم على الجزء المحدد من النص: «' + it.ar + '».', 'Done on the selected part of the text: «' + it.en + '».')); return; }
    }
    // 2) the selected objects (XML of the slide, in place when it can be done exactly)
    const got = await run(async ctx => {
      const slides = ctx.presentation.getSelectedSlides(); slides.load('items/id');
      const shapes = ctx.presentation.getSelectedShapes(); shapes.load('items/id,items/name'); await ctx.sync();
      if (!slides.items.length) return null;
      // typing in a box (no shape selected): the box of the text cursor
      let list = shapes.items;
      if (!list.length && ts && (range || (mode && mode.at != null))) { const sh = ctx.presentation.slides.getItem(slides.items[0].id).shapes.getItem(ts.id); sh.load('name'); await ctx.sync(); list = [sh]; }
      list.forEach(x => { x.name = (x.name || '').replace(/ #ursel$/, '') + ' #ursel'; });
      await ctx.sync(); return { id: slides.items[0].id, n: list.length };
    });
    if (!got) return;
    // «خلايا غير مستخدمة»: the selected cells (the slide is rebuilt from its XML before the marker colour)
    let cellSel = (it.table === 'unused' || it.rowH != null || it.tWidth) ? await selectedCells(got.id).catch(() => null) : null;
    if (cellSel) got.id = cellSel.slide;      // restored at once if a marker was used
    // cells selected but not known (Mac gives no shape and no text range for them): the slide's only table
    if ((it.rowH != null || it.tWidth) && !got.n && !(cellSel && cellSel.cells.length)) {
      const p0 = cellSel ? cellSel.pkg : await UR.openPackage(await exportSlide(got.id)), tb = cellGrid(p0.files.slide);
      if (tb.length === 1) { const cells = []; tb[0].rows.forEach((row, r) => row.forEach((tc, c) => cells.push({ frame: tb[0].frame, r, c }))); cellSel = { cells, pkg: p0, slide: got.id, whole: true }; }
    }
    if (cellSel && !cellSel.cells.length && it.rowH == null && !it.tWidth) { await clearSel(got.id).catch(() => {}); say(L('حدّد الخلايا أولًا: ضع المؤشر في خلية أو حدّد عدة خلايا !', 'Select the cells first: put the cursor in a cell or select several cells!')); return; }
    // nothing selected: a button that can insert puts a new box under the last object, and converts it (Zaher 2026-12-21)
    const sample = !got.n && !it.line && !it.ksaAnswers && !it.zubda && !it.tableSizes && !cellSel ? (pick ? ['x'] : USUB.sample(it)) : null;
    if (!got.n && !it.line && !it.ksaAnswers && !it.zubda && !it.tableSizes && !sample && !(cellSel && cellSel.cells.length)) { if (it.rowH != null || it.tWidth) { say(L('حدّد الجدول أو ضع المؤشر في خلية أولًا !', 'Select the table or put the cursor in a cell first!')); return; } if (it.tableBeside) { say(L('حدّد الصورة أولًا !', 'Select the picture first!')); return; } return needSel(it); }
    slideId = got.id;
    const pkg = cellSel ? cellSel.pkg : await UR.openPackage(await exportSlide(slideId));
    const before = pkg.files.slide;
    let rels = null;
    if (sample) {
      URT.setOpt({ sample, sampleGap: it.op && (it.op.tag === 'topic') ? 3 : 1 });
      const t = URT.apply(pkg, 'subjSample');
      // the new box is «the selection» for the conversion; the other marks of the template go
      let k = 0;
      pkg.files.slide = t.xml.replace(/ name="UULA subjSample #ur\d+"/g, () => ' name="' + (k++ ? 'UULA ' + it.en : 'UULA ' + it.en + ' #ursel') + '"').replace(/ #ur\d+"/g, '"');
      rels = t.rels;
    }
    let r;
    try { r = range ? (it.symbols ? USUB.honorRange(pkg, range.start, range.length) : USUB.wrapRange(pkg, range.start, range.length, it.op.brackets ? 'verse' : 'hadith')) : pick ? USUB.insertAt(pkg, mode.none ? 'all' : mode.at, pick.pieces) : it.line ? USUB.addLine(pkg, it.line) : it.pics ? USUB.pics(pkg, it.pics, it.pics === 'ratio' ? await UR.picDims(pkg) : null) : it.tableSizes ? UR.tableSizes(pkg) : it.rowH != null ? UR.rowHeights(pkg, it.rowH, cellSel && cellSel.cells) : it.tWidth ? UR.tableWidth(pkg, it.tWidth, cellSel && cellSel.cells, { ltr: subjLtr() }) : it.table ? USUB.unusedCells(pkg, cellSel && cellSel.cells) : it.tableQ ? USUB.tableQuestion(pkg) : it.tableBeside ? USUB.tableBeside(pkg) : it.words ? USUB.wordsTable(pkg) : it.ksaAnswers ? USUB.ksaAnswers(pkg) : it.zubda ? USUB.zubda(pkg) : it.followUp ? USUB.followUp(pkg) : it.poem ? USUB.poemCols(pkg) : it.choices ? USUB.options(pkg, it.choices, it.bullet) : USUB.apply(pkg, it.op, it.pin); }
    catch (e) { await clearSel(slideId); slideId = null; if (e.message === 'nosel') return needSel(it); if (e.message === 'notable') { say(L('حدّد جدولًا أولًا !', 'Select a table first!')); return; } if (e.message === 'nopic') { say(L('حدّد الصورة أولًا !', 'Select the picture first!')); return; } if (e.message === 'noroom') { say(L('لا يبقى بجانب الصورة مكان يكفي جدولًا: ضعه تحتها !', 'No room for a table beside the picture: put it under it!')); return; } if (e.message === 'two') { say(L('حدّد صورتين أو أكثر أولًا !', 'Select two or more pictures first!')); return; } throw e; }
    if (it.symbols && !pick && !r.count) { await clearSel(slideId); slideId = null; again = { at: ts ? (range ? range.start + range.length : ts.start + (ts.length || 0)) : -1 }; return; }
    if (!it.line && !it.choices && !it.pin && !r.count) { await clearSel(slideId); slideId = null; rsay(L('لا يوجد في المحدد ما يتغيّر بـ«' + it.ar + '».', 'Nothing in the selection changes with «' + it.en + '».')); return; }
    let newId = slideId;
    // a new box (its picture rels), or the cell markers on the live slide: always rebuilt from the XML
    if (sample || cellSel || ((it.tableQ || it.tableBeside) && r.moved) || it.tableSizes || it.rowH != null || it.tWidth || !(await UQ.apply(slideId, before, r.xml, exportSlide).catch(() => false))) {   // tables moved: rebuilt
      newId = await insertAfter(await UR.buildPackage(pkg, r.xml, rels), slideId);
      await deleteSlide(slideId);
    }
    slideId = null;
    // the same objects stay selected
    await run(async ctx => {
      ctx.presentation.setSelectedSlides([newId]); await ctx.sync();
      const sh = ctx.presentation.slides.getItem(newId).shapes; sh.load('items/id,items/name'); await ctx.sync();
      const sel = sh.items.filter(x => / #ursel$/.test(x.name || ''));
      sel.forEach(x => { x.name = x.name.replace(/ #ursel$/, ''); }); await ctx.sync();
      try { if (sel.length) ctx.presentation.slides.getItem(newId).setSelectedShapes(sel.map(x => x.id)); await ctx.sync(); } catch (e) {}
    }).catch(() => {});
    if (range && it.symbols) { rsay(L('حُوّلت العبارات في الجزء المحدد إلى رموز.', 'The phrases in the selected part became symbols.')); return; }
    if (range) { rsay(L('وُضع الجزء المحدد بين ' + (it.op.brackets ? '﴿ ﴾' : '« »') + '.', 'The selected part was put between ' + (it.op.brackets ? '﴿ ﴾' : '« »') + '.')); return; }
    if (pick) { rsay(mode.none ? L('أُضيف الرمز «' + pick.ar + '» في الأسفل.', 'The symbol «' + pick.en + '» was added at the bottom.') : L('أُدرج الرمز «' + pick.ar + '».', 'The symbol «' + pick.en + '» was inserted.')); return; }
    if (sample) { rsay(L('أُضيف «' + it.ar + '» في الأسفل، اكتب فيه.', '«' + it.en + '» was added at the bottom: type in it.')); return; }
    rsay(it.ksaAnswers ? (r.empty ? L('أُضيف جدول أجوبة فارغ: اكتب الحروف واسم الوحدة والدرس', 'An empty answers table was added: type the letters and the names') : L('أُضيف جدول الأجوبة، وفيه ' + r.count + ' من الإجابات', 'Answers table added: ' + r.count + ' answers')) + (r.over ? L('، وتجاوز أسفل الصفحة.', ', and it goes past the bottom.') : '.')
      : it.tableQ ? (r.many ? L('سؤال بـ' + r.tables + ' جداول: نصه أحمر عريض بلا Q، وسطر بين الجداول.', 'A question with ' + r.tables + ' tables: red bold text, no Q, one row apart.') : L('سؤال بجدول واحد: رمز Q، ونصه ليس أحمر عريضًا.', 'A question with one table: the Q symbol, not red bold.'))
      : it.tableSizes ? (r.all ? L('ضُبطت مقاسات كل جداول الشريحة (' + r.count + ') على الدليل.', 'All the tables of the slide (' + r.count + ') now have the guide sizes.') : L('ضُبطت مقاسات الجدول على الدليل: العرض وارتفاع الصفوف.', 'The table has the guide sizes: width and row heights.'))
      : it.rowH === 'auto' ? L('صار ارتفاع ' + r.count + ' من الصفوف حسب أسطرها (0.71 / 1.20 / 1.65).', r.count + ' rows now fit their lines (0.71 / 1.20 / 1.65).')
      : it.rowH != null ? L('صار ارتفاع ' + r.count + ' من الصفوف ' + ['0.71', '1.20', '1.65'][it.rowH] + ' سم.', r.count + ' rows are now ' + ['0.71', '1.20', '1.65'][it.rowH] + ' cm high.')
        + (r.grown ? L(' محتوى ' + r.grown + ' منها أكبر، فأخذ المقاس التالي.', ' ' + r.grown + ' of them took the next height for their content.') : '')
        + (cellSel && cellSel.whole ? L(' (لم يصل تحديد الخلايا، فشمل الجدول كله)', ' (the selected cells were not known, so the whole table)') : '')
      : it.tWidth ? L('صار عرض ' + (r.count > 1 ? r.count + ' جداول ' : 'الجدول ') + (it.tWidth === 'full' ? '16.51 سم' : it.tWidth === 'qr' ? '14.75 سم بجانب QR' : 'حتى الصورة، والصورة على الهامش') + '.', 'The table' + (r.count > 1 ? 's are' : ' is') + ' now ' + (it.tWidth === 'full' ? '16.51 cm' : it.tWidth === 'qr' ? '14.75 cm beside the QR' : 'up to the picture, the picture on the margin') + '.')
      : it.tableBeside ? L('وُضع الجدول بجانب الصورة، ويملأ المكان حتى الصورة.', 'The table is beside the picture, filling the room up to it.')
      : it.zubda ? L('حُذف «تدرب وتفوق» مع QR الكويز (' + r.count + ' عناصر)، وبقي QR الفيديو وخانة «QR الاختبار».', '«Practice» and the quiz QR went (' + r.count + ' objects); the video QRs stay.')
      : it.line ? L('أُضيف الخط الفاصل.', 'The divider line was added.')
      : it.choices === 'pics' ? L('أُضيفت ' + r.count + ' نقاط O تحت الصور.', r.count + ' O bullets added under the pictures.')
      : it.choices && it.bullet ? L('رُتّبت ' + r.count + ' نقاط.', r.count + ' points arranged.')
      : it.choices ? L('رُتّبت ' + r.count + ' خيارات بنقاط O.', r.count + ' options arranged with O bullets.')
      : it.pin ? L('تم «' + it.ar + '».', '«' + it.en + '» done.')
      : L('تم «' + it.ar + '».', '«' + it.en + '» done.'));
  } catch (e) { if (slideId) await clearSel(slideId); rsay(L('تعذّر التنفيذ: ', 'Could not do it: ') + errText(e)); }
  finally { busy = false; lock(); }
  if (again) return subjPress(id, btn, again);
}

// ---------- vertical spacing only ----------
// the gaps of the objective tables exactly as in Zaher's booklet (MATH NEW DESIGN 3.pptx, 2026-12-10): table → table
// 85039 (half a line), instruction line → its table: the table's top 247914 under the line's top, table → the next
// instruction line 235683. Everything under a changed gap moves with it; other gaps stay as UR.spacing set them
const OBJ_GAP = { tt: 85039, it: 247914, ti: 235683 };
function objGaps(list, mv) {
  const at = r => { const m = mv[r.key] || {}; return { y: m.y != null ? m.y : r.y, h: m.h != null ? m.h : r.h }; };
  // a picture or a grouped shape beside a table is left out of the bands (its tall frame joined the tables beside it
  // into one band, so their gaps were never set, Zaher 2026-12-23): it moves with the object beside it
  const side = UR.sideAnchors(list.filter(r => !r.fixed).map(r => Object.assign({}, r, at(r))));
  const sideKeys = new Map([...side].map(([u, a]) => [u.key, a.key]));
  const live = list.filter(r => !r.fixed && !sideKeys.has(r.key)).map(r => Object.assign({ r }, at(r))).sort((a, b) => a.y - b.y);
  if (!live.some(o => o.r.okind)) return;
  const bands = [];
  for (const o of live) { const b = bands[bands.length - 1]; if (b && o.y < b.bot - 0.5 * PT) { b.items.push(o); b.bot = Math.max(b.bot, o.y + o.h); } else bands.push({ items: [o], bot: o.y + o.h }); }
  // a band counts as a table / instruction line only when that is its edge: a table inside a tall writing box (or with
  // a drawing above it) is not a table → table gap, else the whole band jumped onto what is above it (2026-12-15)
  const info = b => { const ins = b.items.filter(o => o.r.okind === 'ins'), tb = b.items.filter(o => o.r.okind === 'tbl');
    const btop = Math.min(...b.items.map(o => o.y)), bbot = Math.max(...b.items.map(o => o.y + o.h));
    if (ins.length) { const t = Math.min(...ins.map(o => o.y)); return t <= btop + PT ? { k: 'ins', top: t, bot: bbot } : { k: '' }; }
    if (tb.length) { const t = Math.min(...tb.map(o => o.y)), bt = Math.max(...tb.map(o => o.y + o.h));
      return { k: 'tbl', top: t, bot: bt, topOk: t <= btop + PT, botOk: bt >= bbot - PT }; }
    return { k: '' }; };
  // figures beside two tables, one above the other in the same column and clear of each other: closing the tables up
  // to one row must not lay the lower figure on the upper one (Mac mini test, 2026-12-24)
  const cols = (a, b) => Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > PT;
  const figs = [...side].map(([u, a]) => ({ r: list.find(r => r.key === u.key), o: live.find(o => o.r.key === a.key) })).filter(f => f.r && f.o && !f.r.qr);
  const figY = f => at(f.r).y + f.o.y - at(f.o.r).y;
  // the least move down of a band that keeps its figures, and its tables and texts, clear of the figures above
  const clearOf = (b, above) => { const row = SG.spacing.row, ups = figs.filter(g => above.includes(g.o));
    const need = (r, now) => ups.filter(g => g.r !== r && cols(r, g.r) && r.y >= g.r.y + g.r.h - row).map(g => figY(g) + g.r.h + Math.min(row, Math.max(0, r.y - g.r.y - g.r.h)) - now);
    return Math.max(-Infinity, ...figs.filter(f => b.items.includes(f.o)).flatMap(f => need(f.r, figY(f))), ...b.items.flatMap(o => need(o.r, o.y))); };
  let shift = 0;
  for (let k = 0; k < bands.length; k++) {
    const b = bands[k];
    if (shift) b.items.forEach(o => { o.y += shift; });
    if (!k) continue;
    const p = info(bands[k - 1]), c = info(b);
    let want = null;
    if (p.k === 'tbl' && c.k === 'tbl' && p.botOk && c.topOk) want = p.bot + OBJ_GAP.tt;
    else if (p.k === 'ins' && c.k === 'tbl' && c.topOk && c.top - p.bot > -PT) want = p.top + OBJ_GAP.it;
    else if (p.k === 'tbl' && c.k === 'ins' && p.botOk) want = p.bot + OBJ_GAP.ti;
    if (want == null || b.items.some(o => o.r.pin)) continue;   // a gap set by hand stays
    let d = Math.round(want - c.top);
    d = Math.max(d, Math.round(clearOf(b, bands.slice(0, k).flatMap(q => q.items))));   // clearOf: the least move down that keeps them clear
    if (!d) continue;
    b.items.forEach(o => { o.y += d; }); shift += d;
  }
  const byKey = new Map(live.map(o => [o.r.key, o]));
  for (const [uk, ak] of sideKeys) { const a = byKey.get(ak), u = list.find(r => r.key === uk); if (!a || !u) continue;
    const d = a.y - at(a.r).y; if (Math.abs(d) > 1) mv[uk] = Object.assign(mv[uk] || {}, { y: Math.round(at(u).y + d) }); }
  for (const b of bands) for (const o of b.items) if (Math.abs(o.y - at(o.r).y) > 1) mv[o.r.key] = Object.assign(mv[o.r.key] || {}, { y: o.y });
}
// only: the ids of the selected objects (two or more) — then the gaps are set between those only, the rest stays
// the height (pt) of a text wrapped in a width (pt): greedy by words, measured with the text's font; null = unknown
// (mixed sizes). One line = 1.2 × the font size, as PowerPoint draws single spacing
let wrapCv = null;
function wrapHeight(text, size, name, bold, width) {
  if (!size || !text.trim() || width < 20) return null;
  wrapCv = wrapCv || document.createElement('canvas').getContext('2d');
  wrapCv.font = (bold ? 'bold ' : '') + size + 'px "' + (name || 'Arial') + '", Arial, sans-serif';
  let lines = 0;
  for (const para of text.split(/\r\n|[\r\n\v]/)) {
    let n = 1, cur = '';
    for (const w of para.split(/\s+/).filter(Boolean)) {
      const t = cur ? cur + ' ' + w : w;
      if (cur && wrapCv.measureText(t).width > width * 1.03) { n++; cur = w; } else cur = t;
    }
    lines += n;
  }
  return lines * size * 1.2;
}
// where the written lines of a text reach in its box (UR.spaceFlags' ink): { x, w } in pt, 10% and 8pt to be safe;
// null = unknown, or a line that fills the box and wraps
function inkBox(ink, left, width) {
  if (!ink || !ink.lines) return null;
  wrapCv = wrapCv || document.createElement('canvas').getContext('2d');
  let w = 0;
  for (const l of ink.lines) {
    let n = l.mar / PT;
    for (const r of l.runs) { wrapCv.font = (r.b ? 'bold ' : '') + r.sz + 'px "UULA Sans", Arial, sans-serif'; n += wrapCv.measureText(r.t).width * 1.1; }
    w = Math.max(w, n);
  }
  w += 8;
  return w >= width ? null : { x: ink.side === 'r' ? left + width - w : ink.side === 'c' ? left + (width - w) / 2 : left, w };
}
// how wide (pt) each line of a text is written (UR.spaceFlags' wide); null = unknown. In an equation PowerPoint leaves
// room on both sides of = ≠ < … (5/18 em) and of + − × ⋅ between two terms (4/18 em)
function lineWidths(lines) {
  if (!lines || !lines.length) return null;
  wrapCv = wrapCv || document.createElement('canvas').getContext('2d');
  return lines.map(l => { let before = '';
    return l.runs.reduce((n, r) => {
      wrapCv.font = (r.b ? 'bold ' : '') + r.sz + 'px ' + (r.m ? '"Cambria Math", "STIX Two Math", Cambria, "Times New Roman", serif' : '"UULA Sans", Arial, sans-serif');
      if (!r.m) before = ''; else if (r.t === 'mm') before = ''; else for (const c of r.t) {
        if (/[=≠<>≤≥≈≡⇒⇔→∈]/.test(c)) { n += r.sz * 10 / 18; before = ''; }
        else if (/[+−×⋅÷±]/.test(c)) { if (before) n += r.sz * 8 / 18; before = ''; }
        else if (c.trim()) before = c;
      }
      return n + wrapCv.measureText(r.t).width; }, l.mar / PT); });
}
let strictGaps = false;   // «إعادة ضبط المسافات» is running: no kept gap counts ('closed': rows left touching stay so)
async function spaceSlide(id, only, boxIds) {
  const { W, H } = await getSize();
  let fl = null;
  try { const pkg = await UR.openPackage(await exportSlide(id)); fl = UR.spaceFlags(pkg, await UR.mathSources(pkg)); } catch (e) {}
  return run(async ctx => {
    const sh = ctx.presentation.slides.getItem(id).shapes;
    sh.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height'); await ctx.sync();
    // a cover (a picture over the whole page): it has a layout of its own, no guide rows
    if (!only && sh.items.some(s => s.type === 'Image' && !/^UULA Watermark/.test(s.name || '') && s.left <= 2 && s.top <= 2 && s.left + s.width >= W - 2 && s.top + s.height >= H - 2)) return { status: 'ok', moved: 0, far: 0, frames: 0, narrow: 0, warn: [] };
    // text boxes take the height of their text (so the gaps are real)
    const prac = await practiceKeys(ctx, sh.items, W);
    // and so does a shape that is only text (no fill, no line: a rectangle used as a text box): its frame was taller or
    // shorter than its text, so the same gap looked different from one question to the next (Zaher 2026-12-23)
    const looks = sh.items.map(s => { if (s.type !== 'GeometricShape') return null; try { s.fill.load('type'); s.lineFormat.load('visible'); s.textFrame.load('hasText'); return s; } catch (e) { return null; } });
    await ctx.sync().catch(() => {});
    const textOnly = k => { const s = looks[k]; try { return !!s && s.textFrame.hasText && s.fill.type === 'NoFill' && !s.lineFormat.visible; } catch (e) { return false; } };
    for (const [k, s] of sh.items.entries()) if ((s.type === 'TextBox' || textOnly(k)) && !prac.has(k) && (!only || only.includes(s.id))) { try { s.textFrame.autoSizeSetting = 'AutoSizeShapeToFitText'; } catch (e) {} }
    await ctx.sync().catch(() => {});
    const fills = sh.items.map(s => { try { s.fill.load('type'); return s.fill; } catch (e) { return null; } });
    sh.items.forEach(s => s.load('top,height'));
    await ctx.sync();
    // a picture, a grouped shape or a QR beside a table starts with it: its top on the table's top (SG p.80, as
    // «عرض الجدول ← حتى الصورة» does; Zaher 2026-12-22)
    const snapB = new Map();
    for (const t of sh.items.filter(x => x.type === 'Table' && (!only || only.includes(x.id)))) for (const p of sh.items) {
      if (p === t || !/^(Image|Group)$/.test(p.type) || p.left + p.width <= 0 || p.left >= W || (only && !only.includes(p.id)) || p.top >= H - 54) continue;
      const side = p.left + p.width <= t.left + 2 || p.left >= t.left + t.width - 2;
      const over = Math.min(p.top + p.height, t.top + t.height) - Math.max(p.top, t.top) > Math.min(p.height, t.height) * 0.3;
      // only the first thing beside the table on that side, and not an equation of Arabic Math (a column of text and
      // equations beside a table keeps its order: Zaher 2026-12-22, the equations went up onto the heading)
      const sameSide = q => q !== p && q !== t && q.top < p.top - 0.5 && q.top + q.height > t.top && q.top < t.top + t.height && (p.left + p.width <= t.left + 2 ? q.left + q.width <= t.left + 2 : q.left >= t.left + t.width - 2);
      // nor when a text beside the picture starts nearer to its top than the table (the picture belongs to that
      // text, a heading or a question: UR.spacing moves it with it; it jumped onto the table at a second ↕, 2026-12-23)
      const nearer = q => q !== p && q !== t && !/^(Image|Group)$/.test(q.type) && q.top < H - 54 && (q.left >= p.left + p.width - 1 || q.left + q.width <= p.left + 1)
        && Math.min(q.top + q.height, p.top + p.height) - Math.max(q.top, p.top) > 0 && Math.abs(q.top - p.top) < Math.abs(t.top - p.top);
      if (/^UULA Math/.test(p.name || '') || sh.items.some(sameSide) || sh.items.some(nearer)) continue;
      if (side && over && Math.abs(p.top - t.top) > 0.2 && Math.abs(p.top - t.top) < 3 * 13.39) {
        // what is drawn on it goes with it, and its bottom before is kept: what was clear of it stays clear
        const f = x => ({ x: x.left, y: x.top, w: x.width, h: x.height, pl: true }), d = t.top - p.top;
        const on = sh.items.filter(o => o.type !== 'Table' && UR.rides(Object.assign(f(o), { pl: false }), f(p), 1));
        snapB.set(p.id, p.top + p.height); p.top = t.top; on.forEach(o => { o.top += d; });
      }
    }
    await ctx.sync();
    const rects = sh.items.map((s, k) => {
      const nm = s.name || '';
      const fixed = drawn(s, W) || /^UULA (Footer|Watermark)|^CustomPageNumber_/.test(nm) || s.top >= H - 54 || s.left + s.width <= 0 || s.left >= W || s.top + s.height <= 0 || (s.width > W * 0.85 && s.height > H * 0.6 && !(s.type === 'GeometricShape' && s.top > 20 && s.top + s.height <= H - 54)) || / #ur\d+$/.test(nm) && false;
      let solid = false; try { solid = fills[k] && fills[k].type === 'Solid' || fills[k] && fills[k].type === 'Gradient'; } catch (e) {}
      const box = !drawn(s, W) && ((s.type === 'GeometricShape' && solid && s.width > W * 0.5) || /Container$/.test(nm));
      return { key: k, x: s.left * PT, y: s.top * PT, w: s.width * PT, h: s.height * PT, fixed, box, tx: !box && (s.type === 'TextBox' || textOnly(k)) };
    });
    // the objective tables and their instruction line («ظلل…»)
    const txs = sh.items.map(s => { if (!/^(TextBox|GeometricShape)$/.test(s.type) || s.height > 36) return null; try { const r = s.textFrame.textRange; r.load('text,font/size'); return r; } catch (e) { return null; } });
    await ctx.sync().catch(() => {});
    rects.forEach((r, k) => { const s = sh.items[k]; let t = '', sz = 0; try { t = txs[k] ? txs[k].text || '' : ''; sz = txs[k] ? txs[k].font.size || 0 : 0; } catch (e) {}
      r.okind = s.type === 'Table' ? 'tbl' : (/^UULA Objective Instruction/.test(s.name || '') || /^\s*ظلل/.test(t)) ? 'ins' : '';
      // SG 4.4 p.22: three rows after the lesson name (22pt) and around a subtitle (16.5pt), compulsory
      const nm = s.name || '', one = t.trim() && !/[\r\n\v]/.test(t.trim());
      if (/UULA:lesson|^UULA header/.test(nm) || (one && Math.abs(sz - SG.font.lesson / 100) < 0.6)) { r.gapAfter = SG.spacing.afterLesson; r.lesson = true; }
      else if (/UULA:topic|^UULA topic/.test(nm) || (one && Math.abs(sz - SG.font.topic / 100) < 0.3)) r.gapBefore = r.gapAfter = SG.spacing.aroundSubtitle;
      // p.86: the main question of an exam («السؤال الأول» on its own line): three rows after it
      else if (/UULA:examq/.test(nm) || (one && new RegExp(SG.exam.questionRe).test(t) && t.trim().length < 60)) r.gapBefore = r.gapAfter = SG.spacing.afterExamQuestion; });
    // a text box whose text wraps to more lines than its height (real PowerPoint keeps the old height of an
    // auto-fit box until its text is edited, e.g. after a conversion made the text bigger): the height of the
    // wrapped text, measured line by line, so the next object does not land on it (Zaher 2026-12-21)
    const fit = sh.items.map((s, k) => { if (s.type !== 'TextBox' || prac.has(k) || (only && !only.includes(s.id))) return null; try { const f = s.textFrame, r = f.textRange; f.load('leftMargin,rightMargin,topMargin,bottomMargin,wordWrap'); r.load('text,font/size,font/name,font/bold'); return { f, r }; } catch (e) { return null; } });
    await ctx.sync().catch(() => {});
    // not a box with an equation: PowerPoint gives it as one long line of plain characters (a fraction or a root is wider
    // that way), so a one-line question measured two lines and its choices were set apart (MA12S1, 2026-12-24)
    const eq = k => !!(fl && fl.length === sh.items.length && fl[k] && fl[k].name === (sh.items[k].name || '') && fl[k].math);
    fit.forEach((o, k) => { try { if (!o || o.f.wordWrap === false || eq(k)) return; const need = wrapHeight(o.r.text || '', o.r.font.size, o.r.font.name, o.r.font.bold, sh.items[k].width - (o.f.leftMargin || 0) - (o.f.rightMargin || 0));
      if (need && need + (o.f.topMargin || 0) + (o.f.bottomMargin || 0) > sh.items[k].height + 3) { const h = need + (o.f.topMargin || 0) + (o.f.bottomMargin || 0); rects[k].h0 = rects[k].h; rects[k].h = h * PT; rects[k].grow = h; } } catch (e) {} });
    // a text box ends on a grid line (Zaher 2026-12-24, option C): its bottom margin grows to the next line of the
    // guide, so the gap from its edge is the same whole number of rows for every question and its text stays on the
    // grid; auto-fit keeps the margin (the box goes back to its own height only when its text is edited, until ↕)
    const pads = sh.items.map((s, k) => { if (!(s.type === 'TextBox' || textOnly(k)) || prac.has(k) || rects[k].fixed || (only && !only.includes(s.id))) return null; try { s.textFrame.load('bottomMargin'); return s.textFrame; } catch (e) { return null; } });
    await ctx.sync().catch(() => {});
    const Gp = SG.spacing.row / PT;
    // not a box with something right under it (lines kept touching, an equation box on the next line): growing it
    // would land it on that (MA12S2 slides 12 and 27)
    const tight = k => { const a = sh.items[k], aB = a.top + a.height; return sh.items.some((o, j) => j !== k && o.left < a.left + a.width - 1 && o.left + o.width > a.left + 1
      && o.top > a.top + 0.5 && o.top < aB + 0.75 * Gp && o.top + o.height > aB - 0.5); };
    pads.forEach((f, k) => { if (!f) return; try {
      const bm = typeof f.bottomMargin === 'number' ? f.bottomMargin : 3.6, keep = Math.min(bm, 3.6), base = rects[k].h / PT - (bm - keep);
      const hn = Math.max(1, Math.ceil(base / Gp - 0.05)) * Gp;
      if (subject !== 'math') rects[k].h1 = base * PT;   // the text's own height
      if (tight(k)) return;
      if (Math.abs(hn - rects[k].h / PT) < 0.2) return;
      rects[k].h = hn * PT; rects[k].grow = hn; rects[k].pad = keep + hn - base; } catch (e) {} });
    // «تدرب وتفوق» (Zaher 2026-12-13): never moved nor changed by the spacing buttons — the box and all on it stay
    // exactly where they are; the content above it must stay above its top (the trophy rises above the box)
    prac.forEach(k => { rects[k].fixed = true; });
    const pracTop = prac.size ? Math.min(...[...prac].map(k => rects[k].y)) : Infinity;
    // an equation of Arabic Math with nothing written in it: nobody sees it, it stays and takes no room (MA9S2: 4 pages)
    if (fl && fl.length === sh.items.length) fl.forEach((f, k) => { if (f.blank && f.name === (sh.items[k].name || '')) { rects[k].fixed = true; rects[k].blank = true; } });
    const mine = (only ? rects.filter(r => only.includes(sh.items[r.key].id)) : rects).filter(r => !r.fixed);
    // something fixed at the top of the page over the content (the «تدرب وتفوق» banner opening a page, a header):
    // the content stays under it
    let ceil = 0;
    if (!only && mine.length) {
      const first = Math.min(...mine.map(r => r.y));
      for (const r of rects) if (r.fixed && !r.blank && !mine.includes(r) && r.y < first && r.y + r.h <= first + PT && r.y < (H - 54) * PT && r.x < W * PT && r.x + r.w > 0 && r.y + r.h > 0 && !(r.w > W * PT * 0.85 && r.h > H * PT * 0.6)) ceil = Math.max(ceil, r.y + r.h);
    }
    // SG 4.4 p.22: 3 rows before a new question (and a verse), 1 between related objects — what each object is comes
    // from the slide's XML (the Q bullet, a red bold headline, «UULA:question»…), matched to the shapes by order and name
    if (fl) {
      const byOrder = fl.length === sh.items.length && fl.every((f, k) => f.name === (sh.items[k].name || ''));
      sh.items.forEach((s, k) => { const f = byOrder ? fl[k] : fl.filter(x => x.name === (s.name || '')).length === 1 ? fl.find(x => x.name === (s.name || '')) : null;
        if (f) { rects[k].q = f.q; rects[k].num = f.num; rects[k].verse = f.verse; rects[k].head = f.head; rects[k].begins = f.begins; rects[k].topic = f.topic; rects[k].own = f.own; rects[k].ans = f.ans;
          rects[k].side = f.ink ? f.ink.side : ''; rects[k].eq = !!f.ink && f.ink.eq; const ib = rects[k].tx ? inkBox(f.ink, s.left, s.width) : null; if (ib) { rects[k].ix = ib.x * PT; rects[k].iw = ib.w * PT; } const nl = rects[k].tx ? lineWidths(f.wide) : null; if (nl) { rects[k].nl = nl.map(v => v * PT); rects[k].lh = f.math && 1.2 * Math.max(...f.wide.flatMap(l => l.runs.map(r => r.sz)), 0); } } });
    }
    // ✨ the AI read the slide (aiSpace): what each object is (a new question, a heading, a part of the one above…)
    // replaces the guess from fonts and colours; the gaps themselves still come from the guide's rules (UR rowGap)
    if (aiRoles) sh.items.forEach((s, k) => { const role = aiRoles.byId.get(s.id) || (aiRoles.byName.get(s.name || '') || null); if (role) aiApply(rects[k], role); });
    sh.items.forEach((s, k) => { rects[k].pin = UR.gapPin(s.name); rects[k].pic = s.type === 'Image'; rects[k].eqp = s.type === 'Image' && /^UULA Math/.test(s.name || ''); if (snapB.has(s.id)) rects[k].oldB = snapB.get(s.id) * PT; rects[k].pill = /Definition Pill/i.test(s.name || '');
      // picture-like (a picture or a grouped shape, Zaher's rule: a group = one picture), not an equation of Arabic
      // Math nor a group of the tool's own: beside a text or a table it moves with it (UR.spacing)
      rects[k].qr = s.type === 'Image' && (/QR/i.test(s.name || '') || Math.abs(s.width - 40.3) < 3 && Math.abs(s.height - 46.8) < 3);   // or an unnamed picture of the QR's size (1.42 × 1.65 cm)
      rects[k].pl = !rects[k].box && (s.type === 'Image' && !/^UULA Math/.test(s.name || '') || s.type === 'Group' && (!/^UULA/.test(s.name || '') || /^UULA (Geometry|Shapes|Figure|Graph)/.test(s.name || ''))); });
    // a figure drawn with Arabic Math at the left of a text is a figure, not a line of the solution: it moves with the
    // text beside it (the text under the first line went under the whole figure, MA9S2 p.4 and p.7, 2026-12-24). Not a
    // column of a solution: a page with a column line, or a short text (its own question) right above it
    if (!rects.some(r => r.w < 3 * PT && r.h > 80 * PT && !r.fixed)) for (const u of rects) {
      if (!u.eqp || u.fixed || u.h < 50 * PT || u.x + u.w > W * PT / 2) continue;
      const txt = rects.filter(t => t.tx && !t.fixed && t.w > 0), ink = t => t.iw ? { x: t.ix, w: t.iw } : t;
      const by = txt.some(t => ink(t).x >= u.x + u.w - 4 * PT && Math.min(t.y + t.h, u.y + u.h) - Math.max(t.y, u.y) > 0);
      const own = txt.some(t => t.x + t.w <= W * PT * 0.55 && t.y < u.y && u.y - t.y - t.h < 3 * SG.spacing.row);
      if (by && !own) { u.mf = true; u.pl = true; }
    }
    // inside «ملاحظة مهمة», «نشاط» and «أسئلة من المريخ» the text is one row under the heading, even a question
    // (SG p.58–60): not «a new question» there (it took 3 rows under the heading of «أسئلة من المريخ»)
    if (boxIds && boxIds.length) for (const b of rects.filter(r => boxIds.includes(sh.items[r.key].id))) for (const r of rects)
      if (r !== b && r.x + r.w / 2 >= b.x && r.x + r.w / 2 <= b.x + b.w && r.y + r.h / 2 >= b.y && r.y + r.h / 2 <= b.y + b.h) { r.q = false; r.num = false; r.verse = false; r.head = false; }
    // SG p.31: no picture beside the lesson name, only a QR code (Arabic: allowed when the teacher asks for it);
    // a picture beside it starts three rows under it instead (it becomes its own row, rowGap gives the 3 rows)
    const lessons = rects.filter(r => r.gapAfter === SG.spacing.afterLesson);
    if (subject !== 'arabic') for (const l of lessons) for (const r of mine) {
      if (!r.pic || r.qr || r.y >= l.y + l.h - PT || r.y + r.h <= l.y + PT) continue;
      const was = r.y + r.h; r.oldB = was; r.y = l.y + l.h + PT;
      // a picture under it in the same column stays under it
      for (const o of rects.filter(o => o !== r && o.pl && !o.qr && o.y >= was - SG.spacing.row && o.y < r.y + r.h && Math.min(o.x + o.w, r.x + r.w) - Math.max(o.x, r.x) > PT)) { o.oldB = o.y + o.h; o.y = r.y + r.h + Math.min(SG.spacing.row, Math.max(0, o.y - was)); }
    }
    for (const b of rects) if (b.box) for (const r of rects) if (r !== b && !r.box && r.gapAfter === SG.spacing.aroundSubtitle && r.x + r.w / 2 >= b.x && r.x + r.w / 2 <= b.x + b.w && r.y + r.h / 2 >= b.y && r.y + r.h / 2 <= b.y + b.h) r.gapBefore = r.gapAfter = 0;
    let numRoom = 0, apart = strictGaps === true, snug = false;
    const lay = list => { const m = UR.spacing(list, W * PT, H * PT, !only, ceil, { math: subject === 'math' && !strictGaps, maths: subject === 'math', strict: apart, numRoom, tight: snug }); objGaps(list, m); return m; };
    // laid out again from where it would land, so that a second ↕ finds nothing left to move (a figure the text was
    // inside before may be clear of it now, and then it takes its row under it)
    const settle = () => { const mv = lay(mine); for (let k = 0; k < 2; k++) {
      const m2 = lay(mine.map(r => Object.assign({}, r, { oldB: null }, mv[r.key] || {})));
      let more = false;
      for (const r of mine) { const a = mv[r.key] || {}, b = m2[r.key]; if (!b) continue;
        for (const f of ['y', 'h']) if (b[f] != null && Math.abs(b[f] - (a[f] != null ? a[f] : r[f])) > 0.3 * PT) { more = true; mv[r.key] = Object.assign(mv[r.key] || {}, { [f]: b[f] }); } }
      if (!more) break;
    }
    if (!only) for (const [k, y] of Object.entries(UR.clearQrs(rects.map(r => Object.assign({}, r, mv[r.key] || {})), rects, W * PT, H * PT))) mv[k] = Object.assign(mv[k] || {}, { y });
    return mv; };
    let mv = settle();
    // with a selection, the others stay where they are but still count: a selected object that would land on one of
    // them goes under it (one grid row lower, on the page grid), and the selected ones after it follow by as much
    if (only) {
      const others = rects.filter(r => !mine.includes(r) && (!r.fixed || prac.has(r.key)));
      const ROWE = 2 * 6.695 * PT, Y0 = 22.58 * PT, snap = y => Y0 + Math.ceil((y - Y0 - 0.3 * PT) / ROWE * 2) * ROWE / 2;
      const placed = mine.map(r => ({ r, y: mv[r.key] && mv[r.key].y != null ? mv[r.key].y : r.y, h: mv[r.key] && mv[r.key].h != null ? mv[r.key].h : r.h })).sort((a, b) => a.y - b.y);
      let push = 0;
      for (const p of placed) {
        p.y += push;
        for (let guard = 0; guard < 20; guard++) {
          const hit = others.find(o => o.x < p.r.x + p.r.w - PT && o.x + o.w > p.r.x + PT && o.y < p.y + p.h - PT && o.y + o.h > p.y + PT);
          if (!hit) break;
          const ny = snap(hit.y + hit.h + ROWE / 2); push += ny - p.y; p.y = ny;   // one row of the guide (6.695pt) under it
        }
        mv[p.r.key] = Object.assign(mv[p.r.key] || {}, { y: p.y });
      }
    }
    // the rule: the content must fit between the top of the page and its bottom limit — if it can't, nothing moves
    const floorY = mine.some(r => r.y >= pracTop - PT) ? (H - 54) * PT : Math.min((H - 54) * PT, pracTop);
    const tall = r => r.w < 3 * PT && r.h > H * PT * 0.4 || /^UULA Column Divider/.test(sh.items[r.key].name || '');   // a column line may run behind the banner
    const lowest = () => { let low = 0; for (const r of mine) if (!r.fixed && !(floorY < (H - 54) * PT && tall(r))) { const m = mv[r.key] || {}; low = Math.max(low, (m.y != null ? m.y : r.y) + (m.h != null ? m.h : r.h)); } return low; };
    let low = lowest();
    // too tall only because of the solution room above the numbered exercises: less room (down to 4 rows, then the plain gap)
    if (!only && low > floorY + PT && mine.some(r => r.num)) for (const n of [10, 8, 7, 6, 5, 4, 1]) { numRoom = n; mv = settle(); low = lowest(); if (low <= floorY + PT) break; }
    // the reset opens the rows left touching only when the page has the room for it
    if (apart && low > floorY + PT) { apart = false; mv = settle(); low = lowest(); }
    // too tall with the guide's rooms, outside Math: the gaps the page has narrower than the guide stay so, rather than nothing
    // set at all (Science 9: 23 full pages, their new QR over the text, 2026-12-24)
    if (!only && low > floorY + PT && subject !== 'math' && !strictGaps) { snug = true; mv = settle(); low = lowest(); }
    if (low > floorY + PT) return { status: 'big', moved: 0 };
    let moved = 0, far = 0, frames = 0;
    for (const [k, m] of Object.entries(mv)) {
      const s = sh.items[+k];
      if (boxIds && boxIds.includes(s.id) && Math.abs((m.y != null ? m.y / PT : s.top) + (m.h != null ? m.h / PT : s.height) - s.top - s.height) > 0.5) frames++;
      if (m.y != null && Math.abs(m.y / PT - s.top) > 0.2) { far = Math.max(far, Math.abs(m.y / PT - s.top)); s.top = m.y / PT; moved++; }
      if (m.h != null) s.height = m.h / PT;
    }
    rects.forEach(r => { if (r.pad != null) { try { sh.items[r.key].textFrame.bottomMargin = r.pad; } catch (e) {} }
      if (r.grow && !(mv[r.key] && mv[r.key].h != null)) sh.items[r.key].height = r.grow; });
    await ctx.sync();
    // a text box that now stands beside a QR and runs over it: its edge goes to the guide after the QR (Zaher 2026-12-24).
    // Its text may take one more line: the next pass of the same press moves what is under it
    let narrow = 0;
    const now = (r, f) => mv[r.key] && mv[r.key][f] != null ? mv[r.key][f] : r[f];
    for (const q of rects) if (q.qr && !prac.has(q.key)) for (const r of mine) {
      if (now(r, 'y') >= now(q, 'y') + q.h + SG.spacing.row - PT || now(r, 'y') + now(r, 'h') <= now(q, 'y') + PT) continue;
      const b = UR.besideQr(q, r); if (!b) continue;
      const s = sh.items[r.key]; s.left = b.x / PT; s.width = b.w / PT; r.x = b.x; r.w = b.w; narrow++;
      // a text with equations keeps its old height in PowerPoint when a line of it is broken: the lines it gains are added
      // and what stands under it goes down as much, so that the next pass does not take the two for one row
      if (b.more && r.lh) { const end = now(r, 'y') + now(r, 'h') - 2 * PT, more = b.more * r.lh; s.height = now(r, 'h') / PT + more;
        for (const o of mine) if (o !== r && !o.box && now(o, 'y') >= end) { sh.items[o.key].top = now(o, 'y') / PT + more; mv[o.key] = { ...mv[o.key], y: now(o, 'y') + more * PT }; } }
    }
    if (narrow) await ctx.sync();
    // SG p.31: a lesson does not start in the last 20–30% of a page, and a new unit starts on a page of its own —
    // the tool adds no slides (Zaher's rule), so it only says so
    const warn = [];
    const yOf = r => mv[r.key] && mv[r.key].y != null ? mv[r.key].y : r.y;
    if (!only && lessons.some(l => l.lesson && yOf(l) > (H - 54) * PT * SG.lesson.lowStart)) warn.push('lessonLow');
    const units = rects.filter(r => /UULA:chapter|^UULA chapter|^UULA unit/i.test(sh.items[r.key].name || ''));
    if (!only && units.some(u => rects.some(r => r !== u && !r.fixed && yOf(r) + r.h <= yOf(u) + PT && !units.includes(r) && r.y < (H - 54) * PT))) warn.push('unitMid');
    return { status: 'ok', moved, far, frames, narrow, warn };
  }).then(async r => { await frameTop(id); return r; });
}
// distribute: after the gaps are fixed, the whole page is used — the content is cut into bands (objects that overlap in
// height stay together, so a box keeps its content and a figure stays beside its question), the first band goes up to the
// top margin and the free space (top, middle, bottom) is shared out equally under every band, in whole page-grid lines.
// Nothing is resized or restyled: whole bands only move down. With a selection only the selected objects move, inside the
// room between the first of them and the next unselected object under them.
async function distributeSlide(id, only) {
  if ((await spaceSlide(id, only)).status === 'big') return { status: 'big' };
  const { W, H } = await getSize();
  return run(async ctx => {
    const sh = ctx.presentation.slides.getItem(id).shapes;
    sh.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height'); await ctx.sync();
    const G2 = 13.39, Y0 = 22.58;
    // «تدرب وتفوق» never moves (Zaher 2026-12-13): when it is under the content, the room ends one line above it
    const prac = await practiceKeys(ctx, sh.items, W), pracS = new Set([...prac].map(k => sh.items[k]));
    const pracTop = pracS.size ? Math.min(...[...pracS].map(s => s.top)) : Infinity;
    const under = !sh.items.some(s => !pracS.has(s) && s.top >= pracTop && s.top < H - 54 && s.left < W && s.left + s.width > 0);
    const lim = pracS.size && under ? Math.min(H - 54, pracTop - G2) : H - 54;
    const isFixed = s => pracS.has(s) || /^UULA (Footer|Watermark)|^CustomPageNumber_/.test(s.name || '') || s.top >= lim || s.left + s.width <= 0 || s.left >= W || s.top + s.height <= 0 || (s.width > W * 0.85 && s.height > H * 0.6);
    const all = sh.items.filter(s => !isFixed(s));
    const tallLine = s => s.width < 3 && s.height > H * 0.4 || /^UULA Column Divider/.test(s.name || '');
    const free = all.filter(s => (!only || only.includes(s.id)) && !tallLine(s));
    if (!free.length) return { status: 'none' };
    // bands
    const bands = [];
    for (const s of free.slice().sort((a, b) => a.top - b.top)) {
      const b = bands[bands.length - 1];
      if (b && s.top < b.bottom - 0.5) { b.items.push(s); b.bottom = Math.max(b.bottom, s.top + s.height); }
      else bands.push({ top: s.top, bottom: s.top + s.height, items: [s] });
    }
    // the room: from the top margin (or, with a selection, from the first selected object) down to the footer,
    // or to the first unselected object that sits under the selection
    let top = only ? bands[0].top : Math.min(bands[0].top, Y0), floor = Y0 + Math.floor((lim - Y0) / G2 + 1e-6) * G2;
    // something fixed at the top of the page (a header) keeps its place: the content starts under it
    if (!only) for (const s of sh.items) if (isFixed(s) && s.top < bands[0].top && s.top + s.height > top && s.top + s.height <= bands[0].top && s.left < W && s.left + s.width > 0 && s.top < lim) top = s.top + s.height + G2;
    if (only) {
      const last = bands[bands.length - 1].bottom;
      const under = all.filter(s => !only.includes(s.id) && s.top >= last - 0.5).map(s => s.top);
      if (under.length) floor = Math.min(...under) - G2;
    }
    const lift = Math.max(0, bands[0].top - top);
    const room = floor - (bands[bands.length - 1].bottom - lift);
    // Zaher 2026-12-12: every part gets the same room under it, the last one too (its room reaches the last line of
    // the page), so each problem has the same space for its solution. Only real gaps count (a question and the next
    // one…), not lines that sit tight together (the options of one question), so the look of each part stays as it is.
    const gaps = bands.slice(0, -1).map((b, k) => ({ k, g: bands[k + 1].top - b.bottom }));
    let cand = gaps.filter(x => x.g >= G2 * 0.75);
    if (!cand.length) cand = gaps;
    const total = cand.reduce((t, x) => t + x.g, 0) + room;
    const want = total / (cand.length + 1);
    if (want < -0.5 || (lift < 0.5 && cand.every(x => Math.abs(x.g - want) < 0.5) && Math.abs(room - want) < 0.5)) return { status: 'full' };
    const add = new Array(bands.length).fill(0);
    cand.forEach(x => { add[x.k] = Math.max(0, want) - x.g; });
    let dy = -lift;
    bands.forEach((b, k) => { if (Math.abs(dy) > 0.2) b.items.forEach(s => { s.top = s.top + dy; }); dy += add[k]; });
    await ctx.sync();
    return { status: 'ok', pts: Math.round(want), gaps: cand.length + 1 };
  }).then(async r => { await frameTop(id); return r; });
}
// horizontal: to the right / left margin (selected objects only, if any are selected on the current slide)
let hMode = load('ur-halign', 'auto');
function setH(v) { hMode = v; save('ur-halign', v); $('hAlign').querySelectorAll('button').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.v === v))); }
$('hAlign').addEventListener('click', e => { const b = e.target.closest('button'); if (b) setH(b.dataset.v); });
setH(hMode);
// «ملاحظة مهمة», «نشاط» and «أسئلة من المريخ» as the guide draws them (SG 4.4 p.58–60, Zaher 2026-12-22: ↔ and ↕
// set these boxes exactly like the inserted ones): the icon's right edge on the margin, the heading 2pt left of the
// icon with its top 2pt under the icon's, the text under it one guide row lower with its right edge on the margin.
// Boxes of an older version or moved by hand are set right; a box that is already right does not move. With a
// selection: only the boxes that are selected or hold a selected object. Returns how far the box's bottom moved.
const BOX_KEYS = /^\s*(ملاحظ|تذك|تنبيه|انتبه|هام|مهم|نشاط|أسئلة من المريخ|اسئلة من المريخ|من المريخ|Note|Remember|Activity|Questions from Mars)/i;
async function boxLayout(id, only) {
  const { W, H } = await getSize();
  return run(async ctx => {
    const sh = ctx.presentation.slides.getItem(id).shapes;
    sh.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height'); await ctx.sync();
    const it = sh.items, M = SG.grid.margin / PT, G = SG.spacing.row / PT;
    const prac = await practiceKeys(ctx, it, W);
    const tr = it.map(s => { if (s.type === 'Image' || s.type === 'Table' || s.type === 'Group' || s.type === 'Line') return null; try { const r = s.textFrame.textRange; r.load('text'); return r; } catch (e) { return null; } });
    const fills = it.map(s => { if (s.type !== 'GeometricShape' || s.width < W * 0.85) return null; try { s.fill.load('type,foregroundColor'); return s.fill; } catch (e) { return null; } });
    await ctx.sync().catch(() => {});
    const txt = k => { try { return tr[k] ? tr[k].text || '' : ''; } catch (e) { return ''; } };
    const inside = (o, b) => { const cx = o.left + o.width / 2, cy = o.top + o.height / 2; return cx >= b.left && cx <= b.left + b.width && cy >= b.top && cy <= b.top + b.height; };
    let moved = 0; const found = [];
    const set = (s, k, v) => { if (Math.abs(s[k] - v) > 0.3) { s[k] = v; moved++; } };
    // the green box («نص مقتطف»، تعريف، SG p.57): the book beside the first line of the heading, its right edge on the
    // margin, and the green line from just under the book down to the end of the text (Zaher 2026-12-22: ↕ had put the
    // book down on the line; old boxes are put right too). The texts keep their places.
    const greenBox = (b, B) => {
      const kids = it.map((o, k) => k).filter(k => k !== b && !prac.has(k) && inside(it[k], B) && it[k].width < B.width * 0.95);
      const texts = kids.filter(k => tr[k] && txt(k).trim()).sort((x, y) => it[x].top - it[y].top);
      if (!texts.length) return false;
      const hs = it[texts[0]];
      const icons = kids.filter(k => it[k].type === 'Image' && it[k].width < 30 && it[k].height < 30 && it[k].top < hs.top + hs.height + 40);
      const icon = icons.sort((x, y) => (it[y].left + it[y].width) - (it[x].left + it[x].width))[0];
      if (icon == null) return false;
      if (only && !only.includes(B.id) && !kids.some(k => only.includes(it[k].id))) return true;
      const ic = it[icon];
      // the book on the margin when it was near it (a box narrowed beside a figure keeps its own side)
      const over = (SG.box.icon.over.book || 0) / PT, gap = (SG.box.icon.headGap.book || 2 * PT) / PT;
      if (Math.abs(ic.left + ic.width - (W - M)) < 30) set(ic, 'left', W - M + over - ic.width);   // p.57: the book a little past the margin
      set(ic, 'top', hs.top - 2);   // as the box is made (engine: the book 2pt over the heading's top)
      // the heading clear of the book
      if (hs.left + hs.width > ic.left - gap && hs.left < ic.left) set(hs, 'width', Math.max(10, ic.left - gap - hs.left));
      // the green line: a thin upright line inside the box near the book
      const cx = ic.left + ic.width / 2;
      const ln = kids.find(k => k !== icon && (it[k].type === 'Line' || it[k].width < 4) && it[k].height > 12 && Math.abs(it[k].left + it[k].width / 2 - cx) < 20);
      // p.57: what is under the heading (or under the quote's first text) starts one guide row under it, like the note
      // (Zaher 2026-12-23: «تعاريف متعلقة بالدائرة» had ~6 rows under its heading, «تعريف الدائرة» one); the box
      // follows by as much, and a taller box pushes what is under it down
      const below = kids.filter(k => k !== texts[0] && k !== icon && k !== ln && it[k].top >= hs.top + hs.height - 2);
      if (below.length) {
        const top = Math.min(...below.map(k => it[k].top)), d = hs.top + hs.height + G - top;
        if (Math.abs(d) > 0.3) {
          const bot = B.top + B.height;
          below.forEach(k => { it[k].top += d; }); B.height = Math.max(B.height + d, 1); moved++;
          if (d > 0) it.forEach((o, k) => { if (k !== b && !kids.includes(k) && !prac.has(k) && o.top >= bot - 1 && o.top < H - 54 && !/^UULA (Footer|Watermark)|^CustomPageNumber_/.test(o.name || '')) o.top += d; });
        }
      }
      if (ln != null) {
        // as the box is made: from 17pt under the heading's top to the bottom of the last thing in the box
        // p.57: from 249659 under the first text's top to 51106 above the bottom of the main (longest) text, in the book's middle
        const L = it[ln], top = hs.top + SG.box.line.top / PT;
        // the main text = the lowest text in the box, but not a short source line under it («المصدر», p.57); not the
        // tallest one (Zaher 2026-12-22: a big heading over one line of text made the line end at the heading)
        const byBot = kids.filter(k => k !== ln && k !== icon && it[k].width > 30 && it[k].top > hs.top + 1 || k === texts[0]).sort((x, y) => (it[y].top + it[y].height) - (it[x].top + it[x].height));
        const short = k => tr[k] && txt(k).trim().length < 25 && it[k].height < 20;
        const main = byBot.length > 1 && short(byBot[0]) ? byBot[1] : byBot[0];
        const bot = main != null ? it[main].top + it[main].height - SG.box.line.endUp / PT : L.top + L.height;
        set(L, 'left', ic.left + SG.box.line.dx / PT - L.width / 2); set(L, 'top', top); set(L, 'height', Math.max(G, bot - top));
      }
      return true;
    };
    for (const [b, B] of it.entries()) {
      if (prac.has(b) || B.type !== 'GeometricShape' || B.width < W * 0.85 || B.height > H * 0.6) continue;
      const named = /^UULA (Note|Activity|Challenge) Container/.test(B.name || '');
      let fc = ''; try { fc = fills[b] && fills[b].type === 'Solid' ? String(fills[b].foregroundColor || '').replace('#', '').toUpperCase() : ''; } catch (e) {}
      if (/^UULA (Quote|Definition) Container/.test(B.name || '') || ['E1EFD8', 'E2F0D9'].includes(fc)) { if (greenBox(b, B)) found.push(B.id); continue; }
      if (!named && !['FBEBD3', 'F1F1F1'].includes(fc)) continue;
      const kids = it.map((o, k) => k).filter(k => k !== b && !prac.has(k) && inside(it[k], B) && it[k].width < B.width * 0.95);
      const texts = kids.filter(k => tr[k] && txt(k).trim()).sort((x, y) => it[x].top - it[y].top);
      if (!texts.length) continue;
      const head = texts[0], hs = it[head];
      if (!named && !BOX_KEYS.test(txt(head))) continue;
      // the icon: a small picture beside the heading
      const icon = kids.filter(k => it[k].type === 'Image' && it[k].width < 30 && it[k].height < 30 && Math.abs(it[k].top - hs.top) < 20).sort((x, y) => (it[y].left + it[y].width) - (it[x].left + it[x].width))[0];
      if (icon == null) continue;
      found.push(B.id);
      if (only && !only.includes(B.id) && !kids.some(k => only.includes(it[k].id))) continue;
      const ic = it[icon], iL = W - M - ic.width;
      // p.58–59: the room between the icon and its heading as the guide draws it (the bulb 67018, the palette 27630 EMU)
      const ikey = /Activity/.test(B.name || '') || (fc === 'F1F1F1' && /نشاط|Activity/i.test(txt(head))) ? 'palette' : 'bulb';
      set(ic, 'left', iL); set(ic, 'top', hs.top - 2);
      const hl = M; set(hs, 'left', hl); set(hs, 'width', iL - SG.box.icon.headGap[ikey] / PT - hl);
      // the content under the heading: one guide row lower; the texts on the right side end on the margin
      const below = kids.filter(k => k !== head && k !== icon && it[k].top >= hs.top + hs.height - 2);
      if (below.length) {
        const top = Math.min(...below.map(k => it[k].top)), d = hs.top + hs.height + G - top;
        if (Math.abs(d) > 0.3) {
          const bot = B.top + B.height;
          below.forEach(k => { it[k].top += d; }); B.height = Math.max(B.height + d, 1); moved++;
          // a taller box pushes what is under it down by as much (nothing lands on it); a shorter one leaves it
          if (d > 0) it.forEach((o, k) => { if (k !== b && !kids.includes(k) && !prac.has(k) && o.top >= bot - 1 && o.top < H - 54 && !/^UULA (Footer|Watermark)|^CustomPageNumber_/.test(o.name || '')) o.top += d; });
        }
        for (const k of below) {
          const s = it[k];
          if (!tr[k] || s.type === 'Image' || s.type === 'Table') continue;
          if (s.left + s.width < W - M - 40 || s.left + s.width > W) continue;   // a text in a column of its own (beside a figure) keeps its place
          const l = Math.max(M, s.left); set(s, 'left', l); set(s, 'width', W - M - l);
        }
      }
    }
    await ctx.sync();
    return { moved, boxes: found };
  });
}
// ↔ and a table ready beside a picture, a grouped shape or a QR (Zaher 2026-12-22): after the picture went to its
// margin, the table takes the guide's width for its place (UR.tableFit, width 'auto': up to the picture with the gap of
// p.74, 14.75 cm away from a QR); its rows and text stay. A table's grid cannot be set in place: the slide is rebuilt
// (only when a table changes). Returns the slide's id (new when rebuilt).
// ↔ and ↕ first give the tool's own pictures back where the deck showed another picture in their place (a QR or a box
// icon showing an image of text, Zaher 2026-12-22; UR.fixSwappedPics). The slide is rebuilt only then; returns its id.
async function fixPics(id) {
  const pkg = await UR.openPackage(await exportSlide(id));
  const r = await UR.fixSwappedPics(pkg);
  // and a true/false line with broken combining circles (2026-12-22 build) gets its drawn circles back
  const fx = UOBJ.fixInstr(r.count ? r.xml : pkg.files.slide);
  if (fx) { r.xml = fx; r.count++; if (!r.rels) r.rels = null; }
  if (!r.count) return id;
  const newId = await insertAfter(await UR.buildPackage(pkg, r.xml, r.rels), id);
  await deleteSlide(id);
  return newId;
}
async function tablesBeside(id) {
  const pkg = await UR.openPackage(await exportSlide(id));
  const r = UR.tableFit(pkg, { width: 'auto', rows: null, besidePics: true });
  if (!r.changed) return id;
  const newId = await insertAfter(await UR.buildPackage(pkg, r.xml, null), id);
  await deleteSlide(id);
  return newId;
}
async function alignSlide(id, mode, useSel) {
  const { W, H } = await getSize();
  return run(async ctx => {
    const sh = ctx.presentation.slides.getItem(id).shapes;
    sh.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height');
    let selIds = [];
    if (useSel) { const ss = ctx.presentation.getSelectedShapes(); ss.load('items/id'); await ctx.sync(); selIds = ss.items.map(s => s.id); }
    await ctx.sync();
    const fills = sh.items.map(s => { try { s.fill.load('type'); return s.fill; } catch (e) { return null; } });
    await ctx.sync();
    const rects = sh.items.map((s, k) => {
      const nm = s.name || '';
      const fixed = drawn(s, W) || /^UULA (Footer|Watermark)|^CustomPageNumber_/.test(nm) || s.top >= H - 54 || s.left + s.width <= 0 || s.left >= W || (s.width > W * 0.85 && s.height > H * 0.6);
      let solid = false; try { solid = fills[k] && (fills[k].type === 'Solid' || fills[k].type === 'Gradient'); } catch (e) {}
      return { key: k, x: s.left * PT, y: s.top * PT, w: s.width * PT, h: s.height * PT, fixed, box: !drawn(s, W) && ((s.type === 'GeometricShape' && solid && s.width > W * 0.5) || /Container$/.test(nm)), kind: s.type === 'Line' ? 'line' : '', pic: s.type === 'Image' };
    });
    // «تدرب وتفوق» stays exactly as it is (size and place of the box and all on it)
    const prac = await practiceKeys(ctx, sh.items, W);
    prac.forEach(k => { rects[k].fixed = true; });
    const only = selIds.length ? sh.items.map((s, k) => selIds.includes(s.id) ? k : -1).filter(k => k >= 0) : null;
    const mv = UR.align(rects, W * PT, mode, only);
    for (const [k, m] of Object.entries(mv)) { if (m.w != null) sh.items[+k].width = m.w / PT; if (m.x != null) sh.items[+k].left = m.x / PT; }
    await ctx.sync();
    return Object.keys(mv).length;
  }).then(async r => { await frameTop(id); return r; });
}
// every text box between two lines of the guide (Zaher 2026-12-24: «حده العلوي عند خط أفقي وحده السفلي عند خط
// أفقي آخر»): its top on the nearest line, its bottom margin grown so its bottom reaches the next line; never smaller
// than its text, and «تدرب وتفوق», the footer and the frames are not touched. ↔ and ↕ both run it.
async function snapTextBoxes(id, sel) {
  const { W, H } = await getSize();
  return run(async ctx => {
    const sh = ctx.presentation.slides.getItem(id).shapes;
    sh.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height'); await ctx.sync();
    const prac = await practiceKeys(ctx, sh.items, W);
    const looks = sh.items.map(s => { if (s.type !== 'GeometricShape') return null; try { s.fill.load('type'); s.lineFormat.load('visible'); s.textFrame.load('hasText'); return s; } catch (e) { return null; } });
    await ctx.sync().catch(() => {});
    const textOnly = k => { const s = looks[k]; try { return !!s && s.textFrame.hasText && s.fill.type === 'NoFill' && !s.lineFormat.visible; } catch (e) { return false; } };
    const G = SG.spacing.row / PT, Y0 = 22.58;
    const pick = sh.items.map((s, k) => {
      if (!(s.type === 'TextBox' || textOnly(k)) || prac.has(k) || (sel && !sel.includes(s.id))) return null;
      if (/^UULA (Footer|Watermark)|^CustomPageNumber_/.test(s.name || '') || s.top >= H - 54 || s.top + s.height <= 0 || s.left >= W || s.left + s.width <= 0) return null;
      try { s.textFrame.autoSizeSetting = 'AutoSizeShapeToFitText'; s.textFrame.load('bottomMargin'); return s.textFrame; } catch (e) { return null; } });
    await ctx.sync().catch(() => {});
    sh.items.forEach(s => s.load('top,height')); await ctx.sync();
    let n = 0;
    // an answer a few points off the line it is written on goes to it first, so both round to the same line of the guide
    const rs = sh.items.map((s, k) => { const f = pick[k]; let bm = 3.6; try { if (f && typeof f.bottomMargin === 'number') bm = f.bottomMargin; } catch (e) {}
      return { k, x: s.left * PT, y: s.top * PT, w: s.width * PT, h: s.height * PT, h1: (s.height - Math.max(0, bm - 3.6)) * PT, tx: !!f, pin: UR.gapPin(s.name) }; });
    if (subject !== 'math') for (const [r, y] of UR.onLine(rs)) { sh.items[r.k].top = y / PT; n++; }
    pick.forEach((f, k) => { if (!f) return; const s = sh.items[k]; try {
      const bm = typeof f.bottomMargin === 'number' ? f.bottomMargin : 3.6, keep = Math.min(bm, 3.6), base = s.height - (bm - keep);
      const top = Y0 + Math.max(0, Math.round((s.top - Y0) / G)) * G;
      const bottom = Y0 + Math.ceil((top + base - Y0) / G - 0.05) * G, h = Math.max(G, bottom - top);
      // only where there is room: the gap to what is above or under it does not shrink below one row (or below what
      // it was); otherwise ↕ does it, moving what is under it (↔ moves nothing up or down)
      const oT = s.top, oB = s.top + s.height, nB = top + h;
      const room = sh.items.every((o, j) => { if (j === k || o.top >= H - 54) return true;
        const oB2 = o.top + o.height;
        if (o.left >= s.left + s.width - 1 || o.left + o.width <= s.left + 1) return true;                       // not in its columns
        if (o.top <= oT + 0.5 && oB2 >= oB - 0.5) return true;                                                     // a frame around it
        if (o.top >= oT - 0.5 && oB2 <= oB + 0.5) return true;                                                     // inside it
        // under it (1.5pt into its bottom still counts as under): it never grows (further) over that
        if (o.top >= oB - 1.5) return nB <= Math.max(oB, o.top - Math.min(G, Math.max(0, o.top - oB))) + 0.3;
        if (oB2 <= oT + 0.5) return top >= oB2 + Math.min(G, Math.max(0, oT - oB2)) - 0.3;
        return true; });
      if (!room) return;
      if (Math.abs(top - s.top) > 0.2) { s.top = top; n++; }
      if (Math.abs(h - s.height) > 0.2) { f.bottomMargin = keep + h - base; s.height = h; n++; }
    } catch (e) {} });
    await ctx.sync();
    return n;
  });
}
// every shape's place and size on a slide; with `put`, sets them back (only those that changed)
async function shapeGeo(id, put) {
  return run(async ctx => {
    const sh = ctx.presentation.slides.getItem(id).shapes; sh.load('items/id,items/left,items/top,items/width,items/height'); await ctx.sync();
    if (!put) return sh.items.map(x => ({ id: x.id, l: x.left, t: x.top, w: x.width, h: x.height }));
    const m = new Map(put.map(g => [g.id, g]));
    sh.items.forEach(x => { const g = m.get(x.id); if (!g) return;
      if (Math.abs(x.width - g.w) > 0.05) x.width = g.w; if (Math.abs(x.height - g.h) > 0.05) x.height = g.h;
      if (Math.abs(x.left - g.l) > 0.05) x.left = g.l; if (Math.abs(x.top - g.t) > 0.05) x.top = g.t; });
    await ctx.sync();
  });
}
async function spacingRun(kind, pre) {
  if (busy || !supported) return;
  busy = true; lock(); res.innerHTML = '';
  await snapOp(await targetIds().catch(() => []));
  try {
    const ids = await targetIds();
    if (!ids.length) { say(L('حدّد شريحة أولًا.', 'Select a slide first.')); return; }
    const over = [], skipped = [], spread = [], warns = [], rebuilt = [];
    // «المسافة فوق المحدد»: the tag goes on the selected objects first (inside the same undo step), then the whole slide
    if (pre && !(await pre())) return;
    // two or more objects selected: only those are spaced (vertical, distribute and horizontal alike)
    const only = pre ? [] : await run(async ctx => { const ss = ctx.presentation.getSelectedShapes(); ss.load('items/id'); await ctx.sync(); return ss.items.map(x => x.id); }).catch(() => []);
    const sel = only.length > 1 ? only : null;
    // where everything is before, so a press that moves nothing says so (Zaher 2026-12-23: «↕ didn't seem to work» on
    // tables already at the guide's gaps)
    const geo = async list => run(async ctx => { const out = []; for (const i of list) { const sh = ctx.presentation.slides.getItem(i).shapes; sh.load('items/id,items/left,items/top,items/width,items/height'); out.push(sh); } await ctx.sync(); return out.map(sh => sh.items.map(x => [x.id, Math.round(x.left * 10), Math.round(x.top * 10), Math.round(x.width * 10), Math.round(x.height * 10)].join()).join(';')).join('|'); }).catch(() => null);
    const geo0 = await geo(ids);
    for (let k = 0; k < ids.length; k++) {
      prog(k / ids.length); say(L('تنسيق المسافات ', 'Spacing ') + (k + 1) + L(' من ', ' of ') + ids.length + '…');
      if (strictGaps) strictGaps = true;
      try {
        if (kind !== 'd' && !sel) { const nid = await fixPics(ids[k]).catch(() => ids[k]); if (nid !== ids[k]) { rebuilt.push(nid); ids[k] = nid; } }   // the shapes' ids change: not with a selection
        if (kind === 'hv') await alignSlide(ids[k], hMode, scope === 'cur');
        // too tall: nothing moves (tester 2026-12-24, MA12S1 p.140: boxLayout had already resized a green frame);
        // where everything was before the frames were laid out, to put it back
        const g0 = kind === 'v' || kind === 'hv' ? await shapeGeo(ids[k]).catch(() => null) : null;
        const bx = kind !== 'd' ? await boxLayout(ids[k], sel).catch(() => null) : null;
        if (kind === 'v' || kind === 'hv') { const r = await spaceSlide(ids[k], sel, bx && bx.boxes);
          if (r.status === 'big' && g0) await shapeGeo(ids[k], g0).catch(() => {}); if (r.status !== 'big' && bx && bx.boxes.length) await boxLayout(ids[k], sel).catch(() => null); if (r.status !== 'big') { const sn = await snapTextBoxes(ids[k], sel).catch(() => 0);
          // the boxes now on the lines, and the frames sized again, change the gaps once more: more passes inside the same
          // press, so the next ↕ moves nothing. The third and fourth only after a real move or a frame sized again: a lone box a
          // fraction of a row off would go back and forth between the row and its line
          for (let n = 0, again = sn || r.narrow; again && n < 3; n++) {
            const r2 = await spaceSlide(ids[k], sel, bx && bx.boxes); if (r2.status === 'big') {
              // the reset had opened the touching rows and the page is full now: once more from the start, those rows kept as they are
              if (strictGaps === true && g0) { await shapeGeo(ids[k], g0).catch(() => {}); strictGaps = 'closed'; n = -1; continue; }
              if (r.narrow && g0) { await shapeGeo(ids[k], g0).catch(() => {}); r.status = 'big'; } break; }   // a box beside a QR took more lines than the page has
            again = r2.far > SG.spacing.row / PT / 2 || r2.frames || r2.narrow;
            if (bx && bx.boxes.length) await boxLayout(ids[k], sel).catch(() => null); await snapTextBoxes(ids[k], sel).catch(() => 0);
          } }
          if (r.status === 'big') over.push(ids[k]); (r.warn || []).forEach(w => warns.push(w)); }
        else if (kind === 'd') { const r = await distributeSlide(ids[k], sel); if (r.status === 'big') over.push(ids[k]); else if (r.status !== 'ok') skipped.push({ id: ids[k], why: r.status }); else spread.push(r.pts); }
        else {
          await alignSlide(ids[k], hMode, scope === 'cur'); await boxLayout(ids[k], sel).catch(() => null);
          await snapTextBoxes(ids[k], sel).catch(() => 0);
          if (!sel) { const nid = await tablesBeside(ids[k]).catch(() => ids[k]); if (nid !== ids[k]) { rebuilt.push(nid); ids[k] = nid; } }
        }
      } catch (e) { line('err', '✗ ' + esc(errText(e))); }
    }
    prog(null);
    if (rebuilt.length) await run(async ctx => { ctx.presentation.setSelectedSlides(ids); await ctx.sync(); }).catch(() => {});
    const BIG = kind === 'hv' ? L('كمية المحتوى أكبر من حجم الشريحة، فلم يتحرك شيء رأسيًا', 'There is more content than the slide can hold, so nothing moved vertically') : L('كمية المحتوى أكبر من حجم الشريحة، فلم يتحرك شيء', 'There is more content than the slide can hold, so nothing moved');
    if (over.length && ids.length > 1) { const all = await allIds(); line('warn', '• ' + BIG + ': ' + slideLinks(over, i => all.indexOf(i) + 1)); }
    if (over.length && over.length === ids.length) { say(BIG + '.'); toast(BIG + ' !'); return; }
    if (kind === 'd') {
      const all = await allIds(), num = i => all.indexOf(i) + 1;
      if (spread.length) line('ok', L('✓ نفس المسافة تحت كل جزء، والأخير حتى آخر خط في الصفحة.', '✓ The same space under every part, the last one down to the last line of the page.'));
      const why = { full: L('لا توجد مساحة فارغة', 'no free space'), none: L('فارغة', 'empty') };
      for (const w of ['full', 'none']) { const list = skipped.filter(x => x.why === w).map(x => x.id); if (list.length) line('', '• ' + why[w] + ': ' + slideLinks(list, num)); }
    }
    // SG p.31 (the tool adds no slides): what the designer has to move by hand
    if (warns.includes('lessonLow')) toast(L('اسم الدرس في آخر 30% من الصفحة: انقله إلى الصفحة التالية!', 'The lesson name is in the last 30% of the page: move it to the next page!'));
    else if (warns.includes('unitMid')) toast(L('الوحدة الجديدة تبدأ في صفحة مستقلة!', 'A new unit starts on a page of its own!'));
    if (geo0 && !rebuilt.length && !warns.length && geo0 === await geo(ids)) { say(L('المسافات مضبوطة على الدليل، فلم يتحرك شيء.', 'The spacing already follows the guide, so nothing moved.')); return; }
    say(sel ? L('تم تنسيق المسافات بين ' + sel.length + ' عناصر محددة فقط.', 'Spacing done between the ' + sel.length + ' selected objects only.') : L('تم تنسيق المسافات.', 'Spacing done.'));
  } catch (e) { prog(null); say(L('حدث خطأ: ', 'Error: ') + errText(e)); }
  finally { busy = false; lock(); }
}
$('spV').addEventListener('click', () => spacingRun('v')); // Zaher 2026-12-21: ↕ and ↔ apart again (2026-12-15 they were one)
$('spH').addEventListener('click', () => spacingRun('h'));
// «إعادة ضبط المسافات» (Zaher 2026-12-24: «زر يلغي كل القيود عن الصفحة»), for a page ↕ does not get right: the gaps kept
// from ▲ ▼ (« #gapN») are cleared, the Math solution room and rows left touching are not kept, and the whole page is laid
// out by the guide's gaps. The selection does not matter; one undo step
async function clearGaps() {
  const ids = await targetIds();
  await run(async ctx => {
    const all = ids.map(i => { const sh = ctx.presentation.slides.getItem(i).shapes; sh.load('items/name'); return sh; }); await ctx.sync();
    for (const sh of all) for (const x of sh.items) if (UR.gapPin(x.name)) x.name = x.name.replace(/ #gap\d+\b/g, '');
    await ctx.sync();
  });
  return true;
}
$('spR').addEventListener('click', async () => {
  if (busy || !supported) return;
  strictGaps = true;
  try { await spacingRun('v', clearGaps); } finally { strictGaps = false; }
});
$('spD').addEventListener('click', () => spacingRun('d'));
// «المسافة فوق المحدد» (Zaher 2026-12-23: «زر يضمن كل الحالات: سطر، سطران، 3 أو أكثر»): ● objects → the gap above
// each one is set by hand in guide rows and kept in its name (« #gapN»), then ↕ runs on the slide and keeps it for
// good (UR rowGap). «سطر أكثر» adds one row to the kept gap (from 3); «تلقائي» takes the tag off (↕ decides again).
// What the frames hold (the row under a frame's top, the 2 rows above its bottom, «معلّق») is set by ↕ itself.
const GAP_CHOICES = [
  { n: 1, ar: 'سطر · بين المترابط', en: '1 row · related' },
  { n: 2, ar: 'سطران', en: '2 rows' },
  { n: 3, ar: '3 أسطر · سؤال جديد', en: '3 rows · new question' },
  { n: '+', ar: 'سطر أكثر', en: 'One more row' },
  { n: 0, ar: 'تلقائي (إلغاء المحفوظ)', en: 'Automatic (clear)' }];
async function gapTag(choice) {
  // while typing in a box nothing is «selected»: the box comes from the text cursor (as for the honorifics)
  const ts = await textSel().catch(() => null);
  const n = await run(async ctx => {
    const ss = ctx.presentation.getSelectedShapes(); ss.load('items/id,items/name'); await ctx.sync();
    let items = ss.items;
    if (!items.length && ts && ts.id) {
      const sl = ctx.presentation.getSelectedSlides(); sl.load('items/id'); await ctx.sync();
      if (sl.items.length) { const x = sl.items[0].shapes.getItem(ts.id); x.load('id,name'); await ctx.sync(); items = [x]; }
    }
    for (const x of items) {
      const was = UR.gapPin(x.name), base = (x.name || '').replace(/ #gap\d+\b/g, '');
      const g = choice === '+' ? Math.max(was || 3, 3) + 1 : choice;
      x.name = g ? base + ' #gap' + g : base;
    }
    await ctx.sync();
    return items.length;
  }).catch(() => 0);
  if (!n) { toast(L('حدّد العنصر أولًا !', 'Select the object first!')); return false; }
  return true;
}
$('spG').addEventListener('click', async () => {
  if (busy || !supported) return;
  const c = await pickSymbol($('spG'), GAP_CHOICES);
  if (!c) return;
  await spacingRun('v', () => gapTag(c.n));
});
// ---------- ✨ AI spacing (Zaher 2026-12-23: «صمم زر الذكاء الاصطناعي»; shown only when turned on in ☰, off by
// default). The AI only tells what each object of the slide is — a lesson name, a subtitle, a heading of a question
// (or of several), an object that starts a new question, or a part of the one above it (its text, choices, solution,
// table, picture, a frame's content). The gaps come from the guide's rules as for ↕ (UR rowGap), the gaps set by hand
// with ⇕ win, and nothing is written or moved before the AI's answer is checked: on any failure nothing moves. One
// undo step. Each user brings their own key, kept on the device and shared with UULA Shapes and Arabic Math (the
// «ushp-» keys of the same site), never in the code.
let aiRoles = null;
const AI_ROLES = ['lesson', 'subtitle', 'head', 'question', 'part', 'other'];
function aiApply(r, role) {
  if (role === 'other') return;
  r.q = role === 'head' || role === 'question'; r.head = role === 'head' && (r.head || true);
  if (role === 'lesson') r.gapAfter = Math.max(r.gapAfter || 0, SG.spacing.afterLesson);
  if (role === 'subtitle') { r.gapBefore = Math.max(r.gapBefore || 0, SG.spacing.aroundSubtitle); r.gapAfter = Math.max(r.gapAfter || 0, SG.spacing.aroundSubtitle); }
}
const AIS = { get(k, d) { try { const v = localStorage.getItem('ushp-' + k); return v == null ? d : v; } catch (e) { return d; } },
  set(k, v) { try { localStorage.setItem('ushp-' + k, v); } catch (e) {} } };
const AI_PROV = {
  claude: { name: 'Claude (Anthropic)', model: 'claude-opus-5-5', key: true, url: 'https://platform.claude.com/settings/keys' },
  gemini: { name: 'Gemini (Google)', model: 'gemini-flash-latest', key: true, url: 'https://aistudio.google.com/apikey' },
  openai: { name: 'ChatGPT (OpenAI)', model: 'gpt-6.2-sol', key: true, url: 'https://platform.openai.com/api-keys' },
  local: { name: L('على الجهاز (Ollama / LM Studio)', 'On this computer (Ollama / LM Studio)'), model: '', key: false }
};
const aiProv = () => AI_PROV[AIS.get('prov', '')] ? AIS.get('prov', '') : '';
const aiModel = p => AIS.get('model-' + p, AI_PROV[p].model);
const aiReady = () => { const p = aiProv(); return !!p && (!AI_PROV[p].key || !!AIS.get('key-' + p, '')) && !!aiModel(p) && (p !== 'local' || !!AIS.get('url', '')); };
async function aiFetch(url, opt) {
  let r; try { r = await fetch(url, opt); } catch (e) { throw new Error(L('تعذّر الاتصال بخدمة الذكاء الاصطناعي.', 'Could not reach the AI service.')); }
  const t = await r.text(); let j = null; try { j = JSON.parse(t); } catch (e) {}
  if (!r.ok) { const em = (j && (j.error && (j.error.message || j.error) || j.message)) || t.slice(0, 160);
    throw new Error((r.status === 401 || r.status === 403 ? L('المفتاح غير صحيح. ', 'Wrong key. ') : r.status === 429 ? L('تجاوزت الحد المسموح، حاول بعد قليل. ', 'Rate limit, try again soon. ') : '') + '(' + r.status + ') ' + String(em).slice(0, 160)); }
  return j;
}
const AI_SCHEMA = { type: 'object', additionalProperties: false, required: ['items'], properties: { items: { type: 'array', items: { type: 'object', additionalProperties: false, required: ['id', 'role'], properties: { id: { type: 'string' }, role: { type: 'string', enum: AI_ROLES } } } } } };
function aiPrompt(list) {
  return 'You label the objects of ONE slide of an Arabic (or English) school study booklet (UULA), so a layout tool can set the vertical gaps from its design rules. '
    + 'Give each object exactly one role:\n'
    + '- lesson: the lesson name (big title at the top of a lesson).\n'
    + '- subtitle: a topic subtitle inside the lesson (a section heading, not the heading of a question).\n'
    + '- head: a heading alone on its line that introduces one question or a group of questions, e.g. «مثال 3», «تحقق من فهمك 2», «حاول أن تحل», «أسئلة الدرس», «السؤال الأول», «Example 2».\n'
    + '- question: an object that STARTS a new question or exercise (it often begins with a red Q, a number or a question word, or ends with ؟ ? or :). The first question right under a head is still "question".\n'
    + '- part: anything that continues the object above it: the rest of a question, sub-parts (أ، ب، a, b), choices, an answer, a solution, an explanation, a table/picture/equation/graph that belongs to a question or a text, the content of a frame, a source line.\n'
    + '- other: footer, page number, watermark, decoration.\n'
    + 'Frames (coloured boxes: note, definition, activity…) are "part" unless they start something new. Judge by meaning, not only by colour: the tool already guessed from fonts and colours ("guess") and is sometimes wrong.\n'
    + 'Objects are listed from top to bottom; y and h are in points from the page top, x/w across the page; red/bold describe the first text run.\n'
    + 'Answer with JSON only: {"items":[{"id":"<id>","role":"<role>"}]} with every id once.\n\n'
    + JSON.stringify(list);
}
async function aiCall(text) {
  const p = aiProv(), key = AIS.get('key-' + p, ''), model = aiModel(p);
  let out;
  if (p === 'claude') {
    const j = await aiFetch('https://api.anthropic.com/v1/messages', { method: 'POST', headers: { 'content-type': 'application/json', 'x-api-key': key, 'anthropic-version': '2023-06-01', 'anthropic-dangerous-direct-browser-access': 'true' },
      body: JSON.stringify({ model, max_tokens: 8000, output_config: { effort: 'medium', format: { type: 'json_schema', schema: AI_SCHEMA } }, messages: [{ role: 'user', content: text }] }) });
    if (j.stop_reason === 'refusal') throw new Error(L('رفض الذكاء الاصطناعي الطلب.', 'The AI refused.'));
    out = (j.content || []).filter(b => b.type === 'text').map(b => b.text).join('');
  } else if (p === 'gemini') {
    const j = await aiFetch('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent', { method: 'POST', headers: { 'content-type': 'application/json', 'x-goog-api-key': key },
      body: JSON.stringify({ contents: [{ role: 'user', parts: [{ text }] }], generationConfig: { responseMimeType: 'application/json' } }) });
    const c = (j.candidates || [])[0]; out = c && c.content && (c.content.parts || []).map(x => x.text || '').join('');
  } else if (p === 'openai') {
    const j = await aiFetch('https://api.openai.com/v1/responses', { method: 'POST', headers: { 'content-type': 'application/json', authorization: 'Bearer ' + key },
      body: JSON.stringify({ model, input: text, text: { format: { type: 'json_object' } } }) });
    out = j.output_text || (j.output || []).flatMap(o => o.content || []).filter(c => c.type === 'output_text').map(c => c.text).join('');
  } else {
    const j = await aiFetch(AIS.get('url', '').replace(/\/+$/, '') + '/chat/completions', { method: 'POST', headers: Object.assign({ 'content-type': 'application/json' }, key ? { authorization: 'Bearer ' + key } : {}),
      body: JSON.stringify({ model, messages: [{ role: 'user', content: text }], temperature: 0 }) });
    out = j.choices && j.choices[0] && j.choices[0].message && j.choices[0].message.content;
  }
  return aiParse(out);
}
function aiParse(t) {
  if (t && typeof t === 'object') return t;
  const s = String(t || '').trim().replace(/^```(?:json)?\s*/i, '').replace(/```\s*$/, '');
  try { return JSON.parse(s); } catch (e) {}
  const a = s.indexOf('{'), b = s.lastIndexOf('}');
  if (a >= 0 && b > a) try { return JSON.parse(s.slice(a, b + 1)); } catch (e) {}
  return null;
}
// what the AI reads: each object of the slide with its kind, place, first text and the tool's own guess
async function aiObjects(id) {
  let fl = null; try { const pkg = await UR.openPackage(await exportSlide(id)); fl = UR.spaceFlags(pkg, await UR.mathSources(pkg)); } catch (e) {}
  const { H } = await getSize();
  return run(async ctx => {
    const sh = ctx.presentation.slides.getItem(id).shapes;
    sh.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height'); await ctx.sync();
    const tr = sh.items.map(s => { if (!/^(TextBox|GeometricShape|Placeholder)$/.test(s.type)) return null; try { const r = s.textFrame.textRange; r.load('text,font/size,font/bold,font/color'); return r; } catch (e) { return null; } });
    await ctx.sync().catch(() => {});
    const byOrder = fl && fl.length === sh.items.length && fl.every((f, k) => f.name === (sh.items[k].name || ''));
    return sh.items.map((s, k) => {
      let t = '', sz = 0, b = false, c = '';
      try { if (tr[k]) { t = (tr[k].text || '').replace(/\s+/g, ' ').trim(); sz = tr[k].font.size || 0; b = !!tr[k].font.bold; c = tr[k].font.color || ''; } } catch (e) {}
      const f = byOrder ? fl[k] : null, o = { id: String(s.id), kind: s.type, name: (s.name || '').replace(/ #\S+/g, '').slice(0, 40), x: Math.round(s.left), y: Math.round(s.top), w: Math.round(s.width), h: Math.round(s.height) };
      if (t) { o.text = t.slice(0, 220); if (sz) o.size = sz; if (b) o.bold = true; if (/^#?(FF0000|C00000)$/i.test(c)) o.red = true; }
      if (f) o.guess = f.head ? 'head' : f.q ? 'question' : 'part';
      return o;
    }).filter(o => o.y < H - 54 && o.y + o.h > 0).sort((a, b) => a.y - b.y || b.x - a.x);
  });
}
async function aiClassify() {
  const ids = (await targetIds()).slice(0, 10), byId = new Map(), byName = new Map(), count = {};
  for (let k = 0; k < ids.length; k++) {
    say(L('✨ الذكاء الاصطناعي يقرأ الشريحة ', '✨ The AI is reading slide ') + (k + 1) + L(' من ', ' of ') + ids.length + '…');
    const list = await aiObjects(ids[k]);
    if (!list.length) continue;
    const ans = await aiCall(aiPrompt(list));
    // checked before anything moves: known ids, known roles, and most of the objects answered
    const known = new Map(list.map(o => [o.id, o]));
    const items = (ans && Array.isArray(ans.items) ? ans.items : []).filter(x => x && known.has(String(x.id)) && AI_ROLES.includes(x.role));
    if (items.length < Math.ceil(list.length / 2)) throw new Error(L('رد الذكاء الاصطناعي غير مكتمل، فلم يتحرك شيء. حاول مرة أخرى.', 'The AI answer was incomplete, so nothing moved. Try again.'));
    for (const x of items) {
      byId.set(String(x.id), x.role); count[x.role] = (count[x.role] || 0) + 1;
      const n = known.get(String(x.id)).name; if (n) byName.set(n, byName.has(n) ? null : x.role);
    }
  }
  return { byId, byName, count };
}
function aiSettings() {
  menu(false);
  const p0 = aiProv() || 'claude';
  modal(L('إعدادات الذكاء الاصطناعي', 'AI settings'),
    '<p>' + L('مفتاحك يُحفظ على جهازك فقط، وهو نفسه في Shapes وArabic Math.', 'Your key stays on this device only; the same one as in Shapes and Arabic Math.') + '</p>'
    + '<label class="aif">' + L('الخدمة', 'Service') + '<select id="aiP">' + Object.keys(AI_PROV).map(p => '<option value="' + p + '"' + (p === p0 ? ' selected' : '') + '>' + esc(AI_PROV[p].name) + '</option>').join('') + '</select></label>'
    + '<label class="aif" id="aiUF">' + L('عنوان الخادم', 'Server address') + '<input id="aiU" dir="ltr" placeholder="http://localhost:11434/v1"></label>'
    + '<label class="aif" id="aiKF">' + L('المفتاح (API key)', 'API key') + '<input id="aiK" type="password" dir="ltr" autocomplete="off" spellcheck="false"></label>'
    + '<label class="aif">' + L('النموذج', 'Model') + '<input id="aiM" dir="ltr" spellcheck="false"></label>'
    + '<p id="aiN" class="foot" style="text-align:start"></p>'
    + '<button type="button" class="mini" id="aiSave">' + L('حفظ', 'Save') + '</button>');
  const fill = () => { const p = $('aiP').value, P = AI_PROV[p];
    $('aiKF').hidden = !P.key && p !== 'local'; $('aiUF').hidden = p !== 'local';
    $('aiK').value = AIS.get('key-' + p, ''); $('aiM').value = aiModel(p); $('aiU').value = AIS.get('url', p === 'local' ? 'http://localhost:11434/v1' : '');
    $('aiN').innerHTML = P.url ? L('أنشئ مفتاحًا من ', 'Create a key at ') + '<a href="' + P.url + '" target="_blank" rel="noopener">' + esc(P.url.replace(/^https:\/\//, '').split('/')[0]) + '</a>' : L('يعمل مع Ollama أو LM Studio على جهازك.', 'Works with Ollama or LM Studio on your computer.'); };
  fill(); $('aiP').addEventListener('change', fill);
  $('aiSave').addEventListener('click', () => { const p = $('aiP').value;
    AIS.set('prov', p); AIS.set('key-' + p, $('aiK').value.trim()); AIS.set('model-' + p, $('aiM').value.trim() || AI_PROV[p].model); if (p === 'local') AIS.set('url', $('aiU').value.trim());
    $('modal').hidden = true; say(aiReady() ? L('حُفظت إعدادات الذكاء الاصطناعي.', 'AI settings saved.') : L('أكمل الإعدادات: الخدمة والمفتاح والنموذج.', 'Complete the settings: service, key and model.')); });
}
function aiShow() {
  const on = !!load('ur-ai', false);
  $('spAI').hidden = !on; $('aiSetBtn').hidden = !on; $('aiToggle').setAttribute('aria-checked', String(on));
}
$('aiToggle').addEventListener('click', () => { save('ur-ai', !load('ur-ai', false)); aiShow(); menu(false); });
$('aiSetBtn').addEventListener('click', aiSettings);
aiShow();
$('spAI').addEventListener('click', async () => {
  if (busy || !supported) return;
  if (!aiReady()) { aiSettings(); return; }
  let got = null;
  try {
    await spacingRun('v', async () => {
      try { got = aiRoles = await aiClassify(); return true; }
      catch (e) { say('✨ ' + errText(e)); return false; }
    });
  } finally { aiRoles = null; }
  if (got) { const c = got.count, part = [];
    if (c.question) part.push(L(c.question + ' سؤال', c.question + ' question(s)'));
    if (c.head) part.push(L(c.head + ' عنوان سؤال', c.head + ' question heading(s)'));
    if (c.lesson || c.subtitle) part.push(L((c.lesson || 0) + (c.subtitle || 0) + ' عنوان درس', (c.lesson || 0) + (c.subtitle || 0) + ' lesson title(s)'));
    if (part.length) line('ok', '✨ ' + L('قرأ الذكاء الاصطناعي: ', 'The AI found: ') + esc(part.join('، '))); }
});
// «مساحة الحل» (Math only, Zaher 2026-12-21; SG 4.4 p.126: Math may leave 5–6 rows, or the teacher's room, between
// questions instead of 3). A question and its solution stay together as one block — nothing inside a block moves —
// and the room grows only between the end of one block (its solution) and the next question. A block starts at a
// band (objects overlapping in height: a question with its figure, two problems side by side) that holds a question:
// the Q bullet, a red bold headline or «UULA:question», read from the slide's XML (UR.spaceFlags). Every press: each
// gap = 5 rows if it was less, else one row more. With a selection: only the gaps under the selected questions.
async function solSpaceSlide(id, only) {
  const { W, H } = await getSize();
  let fl = null;
  try { const pkg = await UR.openPackage(await exportSlide(id)); fl = UR.spaceFlags(pkg, await UR.mathSources(pkg)); } catch (e) {}
  if (!fl) return { status: 'none' };
  return run(async ctx => {
    const sh = ctx.presentation.slides.getItem(id).shapes;
    sh.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height'); await ctx.sync();
    const prac = await practiceKeys(ctx, sh.items, W), pracS = new Set([...prac].map(k => sh.items[k]));
    const G = SG.spacing.row / PT, Y0 = 22.58, BASE = SG.spacing.mathQuestions[0];
    const endRow = y => Y0 + Math.max(0, Math.ceil((y - Y0 - 0.3) / G - SG.spacing.overflowRow)) * G;
    const byOrder = fl.length === sh.items.length && fl.every((f, k) => f.name === (sh.items[k].name || ''));
    const isQ = (s, k) => { const f = byOrder ? fl[k] : fl.filter(x => x.name === (s.name || '')).length === 1 ? fl.find(x => x.name === (s.name || '')) : null; return !!(f && f.q); };
    const pracTop = pracS.size ? Math.min(...[...pracS].map(s => s.top)) : Infinity;
    const fixed = s => pracS.has(s) || /^UULA (Footer|Watermark)|^CustomPageNumber_/.test(s.name || '') || s.top >= H - 54 || s.left + s.width <= 0 || s.left >= W || s.top + s.height <= 0 || (s.width > W * 0.85 && s.height > H * 0.6);
    const tall = s => s.width < 3 && s.height > H * 0.4 || /^UULA Column Divider/.test(s.name || '');
    const items = sh.items.map((s, k) => ({ s, k })).filter(o => !fixed(o.s) && !tall(o.s));
    if (!items.length) return { status: 'none' };
    // bands, then blocks: a block starts at a band with a question in it
    const bands = [];
    for (const o of items.sort((a, b) => a.s.top - b.s.top)) {
      const b = bands[bands.length - 1];
      if (b && o.s.top < b.bottom - 0.5) { b.items.push(o); b.bottom = Math.max(b.bottom, o.s.top + o.s.height); }
      else bands.push({ top: o.s.top, bottom: o.s.top + o.s.height, items: [o] });
    }
    const blocks = [];
    bands.forEach(b => { const q = b.items.some(o => isQ(o.s, o.k)); if (!blocks.length || q) blocks.push({ q, top: b.top, bottom: b.bottom, items: b.items.slice() }); else { const l = blocks[blocks.length - 1]; l.items.push(...b.items); l.bottom = Math.max(l.bottom, b.bottom); } });
    // the gaps that grow: before every question block but the first one (the lesson name, a frame… above the first
    // question keep their own gap); with a selection, only the gap under a block that holds a selected object
    const grow = blocks.map((b, i) => i > 0 && b.q && blocks.slice(0, i).some(x => x.q) && (!only || blocks[i - 1].items.some(o => only.includes(o.s.id))));
    if (!grow.some(Boolean)) return { status: 'noq' };
    let shift = 0; const dys = [];
    blocks.forEach((b, i) => {
      if (grow[i]) { const prevEnd = endRow(blocks[i - 1].bottom), was = Math.round((b.top - prevEnd) / G), want = was < BASE ? BASE : was + 1;
        shift = prevEnd + shift + want * G - b.top; }
      dys.push(shift);
    });
    // the content must still fit above the footer (and above «تدرب وتفوق» when it is under the content)
    const floorY = sh.items.some(s => !pracS.has(s) && !fixed(s) && s.top >= pracTop - 1) ? H - 54 : Math.min(H - 54, pracTop);
    const low = Math.max(...blocks.map((b, i) => b.bottom + dys[i]));
    if (low > floorY + 1) return { status: 'big' };
    const last = blocks[blocks.length - 1];
    blocks.forEach((b, i) => { if (Math.abs(dys[i]) > 0.1) b.items.forEach(o => { o.s.top = o.s.top + dys[i]; }); });
    // a column line between two problems grows with the content it runs beside
    for (const s of sh.items) if (!fixed(s) && tall(s)) {
      const inside = blocks.map((b, i) => ({ b, d: dys[i] })).filter(x => x.b.top < s.top + s.height - 0.5 && x.b.bottom > s.top + 0.5);
      if (inside.length) { const d0 = inside[0].d, d1 = inside[inside.length - 1].d; s.top = s.top + d0; s.height = Math.max(1, s.height + d1 - d0); }
    }
    await ctx.sync();
    return { status: 'ok', gaps: grow.filter(Boolean).length, last: last === blocks[0] ? 0 : 1 };
  });
}
// Zaher 2026-12-21 22:23: the room grows only where he wants it: he selects the solution of a problem and presses; what
// is under it moves down (the first press makes the gap under the selection 5 rows of the guide, SG 4.4 p.126, then each
// press one row more). Only the selection's column moves (a two-column page), and what is under what moved, so
// nothing overlaps. «تدرب وتفوق», the footer and the column lines stay; no room above them → a red message.
async function solSpaceSel(id, selIds) {
  const { W, H } = await getSize();
  return run(async ctx => {
    const sh = ctx.presentation.slides.getItem(id).shapes;
    sh.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height'); await ctx.sync();
    const prac = await practiceKeys(ctx, sh.items, W), pracS = new Set([...prac].map(k => sh.items[k]));
    const G = SG.spacing.row / PT, Y0 = 22.58, BASE = SG.spacing.mathQuestions[0];
    const endRow = y => Y0 + Math.max(0, Math.ceil((y - Y0 - 0.3) / G - SG.spacing.overflowRow)) * G;
    const fixed = s => pracS.has(s) || /^UULA (Footer|Watermark)|^CustomPageNumber_/.test(s.name || '') || s.top >= H - 54 || s.left + s.width <= 0 || s.left >= W || (s.width > W * 0.85 && s.height > H * 0.6)
      || (s.width < 3 && s.height > H * 0.4) || /^UULA Column Divider/.test(s.name || '');
    const sel = sh.items.filter(s => selIds.includes(s.id));
    if (!sel.length) return { status: 'nosel' };
    const bottom = Math.max(...sel.map(s => s.top + s.height));
    // its column, not its own width (Zaher 2026-12-22: a small solution, or anything selected, moves all under it): between the
    // column lines on each side of the selection, or the whole page when there is none
    const sx0 = Math.min(...sel.map(s => s.left)), sx1 = Math.max(...sel.map(s => s.left + s.width)), cx = (sx0 + sx1) / 2;
    const lines = sh.items.filter(s => ((s.width < 3 && s.height > H * 0.2) || /^UULA Column Divider/.test(s.name || '')) && s.top < bottom + 40 && s.top + s.height > bottom - 40).map(s => s.left + s.width / 2);
    const x0 = Math.max(0, ...lines.filter(x => x <= cx).map(x => x + 1)), x1 = Math.min(W, ...lines.filter(x => x > cx).map(x => x - 1));
    const across = (s, l, r) => s.left < r - 1 && s.left + s.width > l + 1;
    const rest = sh.items.filter(s => !fixed(s) && !selIds.includes(s.id));
    // under the selection in its column, then under anything that moves (cascade)
    // Zaher 2026-12-22 (second request): both columns move together, so a row's questions stay level: everything under the
    // selection's bottom on the whole page; what is beside or above it stays. The gap is still measured in its own column.
    const moving = new Set(rest.filter(s => s.top >= bottom - 0.5));
    if (!moving.size) return { status: 'none' };
    for (let grew = true; grew;) {
      grew = false;
      for (const s of rest) if (!moving.has(s) && [...moving].some(m => s.top >= m.top + m.height - 0.5 && across(s, m.left, m.left + m.width))) { moving.add(s); grew = true; }
    }
    const inCol = rest.filter(s => s.top >= bottom - 0.5 && across(s, x0, x1));
    const next = Math.min(...(inCol.length ? inCol : [...moving]).map(s => s.top));
    const end = endRow(bottom), was = Math.round((next - end) / G), want = was < BASE ? BASE : was + 1;
    const dy = end + want * G - next;
    if (dy <= 0.1) return { status: 'none' };
    const pracTop = pracS.size ? Math.min(...[...pracS].map(s => s.top)) : Infinity;
    const floorY = pracTop > bottom ? Math.min(H - 54, pracTop - G) : H - 54;
    // the floor (Zaher 22:24: «الحد السفلي للشريحة»): a press that would pass it moves only by the whole rows left
    const left = floorY - Math.max(...[...moving].map(s => s.top + s.height));
    let d = dy, cut = false;
    if (d > left) { d = Math.floor(left / G + 0.01) * G; cut = true; }
    if (d <= 0.1) return { status: 'big' };
    moving.forEach(s => { s.top = s.top + d; });
    // a column line beside the selection grows with the content (it is not moved)
    sh.items.filter(s => ((s.width < 3 && s.height > H * 0.2) || /^UULA Column Divider/.test(s.name || '')) && s.top < bottom && s.top + s.height > bottom - 0.5)
      .forEach(s => { s.height = Math.min(floorY - s.top, s.height + d); });
    // a column line under the selection (the next row's) moves down with its row
    sh.items.filter(s => ((s.width < 3 && s.height > H * 0.2) || /^UULA Column Divider/.test(s.name || '')) && s.top >= bottom - 0.5)
      .forEach(s => { s.top = s.top + d; s.height = Math.max(1, Math.min(s.height, floorY - s.top)); });
    await ctx.sync();
    return { status: 'ok', rows: Math.round((next + d - end) / G), cut };
  });
}
async function solSpaceRun() {
  if (busy || !supported) return;
  const only = await run(async ctx => { const ss = ctx.presentation.getSelectedShapes(); ss.load('items/id'); await ctx.sync(); return ss.items.map(x => x.id); }).catch(() => []);
  if (!only.length) { toast(L('حدّد الحل أو ما تريد زيادة المسافة تحته أولًا', 'Select the solution, or what to add space under, first') + ' !'); return; }
  busy = true; lock(); res.innerHTML = '';
  try {
    const id = await currentId();
    if (!id) { say(L('حدّد شريحة أولًا.', 'Select a slide first.')); return; }
    await snapOp([id]);
    const r = await solSpaceSel(id, only);
    if (r.status === 'ok') say(L('نزل ما تحت المحدد: صارت المسافة ' + r.rows + ' أسطر من الدليل' + (r.cut ? '، ووصل المحتوى إلى أسفل الصفحة.' : '.'), 'What is under the selection moved down: the gap is now ' + r.rows + ' guide rows' + (r.cut ? ', and the content reached the bottom of the page.' : '.')));
    else if (r.status === 'big') toast(L('لا مكان في الشريحة لمسافة أكبر', 'No room left on the slide for a bigger gap') + ' !');
    else toast(L('لا يوجد شيء تحت المحدد لإنزاله', 'Nothing under the selection to move down') + ' !');
  } catch (e) { say(L('حدث خطأ: ', 'Error: ') + errText(e)); }
  finally { busy = false; lock(); }
}
$('spM').addEventListener('click', solSpaceRun);   // «مساحة الحل»: button removed (Zaher 2026-12-23, ▲ ▼ instead), code kept
// ▲ ▼ (Zaher 2026-12-23: «زر يحرك الشيء المحدد للأعلى خطوة واحدة وللأسفل خطوة واحدة… أسرع قليلًا»): ● the selection and
// everything under it (both columns, as «مساحة الحل» did) move one guide row (G) up or down, in one quick Office.js
// step with no rebuild. The new gap above the selection is kept in its name (« #gapN», as ⇕ does), so ↕ keeps it.
// Never under one row above it, never past the footer or onto «تدرب وتفوق». Presses that follow each other on the same
// slide share one undo copy (the copy is the slow part), so ↶ takes the whole series back at once.
let nudgeLast = null;
async function nudgeSel(id, selIds, dir) {
  const { W, H } = await getSize();
  return run(async ctx => {
    const sh = ctx.presentation.slides.getItem(id).shapes;
    sh.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height'); await ctx.sync();
    const prac = await practiceKeys(ctx, sh.items, W), pracS = new Set([...prac].map(k => sh.items[k]));
    const G = SG.spacing.row / PT, Y0 = 22.58;
    const endRow = y => Y0 + Math.max(0, Math.ceil((y - Y0 - 0.3) / G - SG.spacing.overflowRow)) * G;
    const line = s => (s.width < 3 && s.height > H * 0.2) || /^UULA Column Divider/.test(s.name || '');
    const fixed = s => pracS.has(s) || drawn(s, W) || /^UULA (Footer|Watermark)|^CustomPageNumber_/.test(s.name || '') || s.top >= H - 54 || s.left + s.width <= 0 || s.left >= W || (s.width > W * 0.85 && s.height > H * 0.6) || line(s);
    const sel = sh.items.filter(s => selIds.includes(s.id));
    if (!sel.length) return { status: 'nosel' };
    const top = Math.min(...sel.map(s => s.top));
    const moving = sh.items.filter(s => !fixed(s) && (selIds.includes(s.id) || s.top >= top - 0.5));
    const above = sh.items.filter(s => !fixed(s) && !moving.includes(s) && s.top + s.height <= top + 0.5);
    const prevB = above.length ? Math.max(...above.map(s => s.top + s.height)) : null;
    // on the grid: the gap above becomes a whole number of guide rows, one more or one less than now
    // an edge between two lines goes to the nearest line in the button's direction (Zaher 2026-12-24), one on a line moves a whole row
    const step = (pos, base) => { const k = (pos - base) / G; return dir > 0 ? Math.floor(k + 0.02) + 1 : Math.ceil(k - 0.02) - 1; };
    let d;
    if (prevB != null) { const base = endRow(prevB), want = step(top, base);
      if (want < 1) return { status: 'top' };
      d = base + want * G - top; }
    else { const want = step(top, Y0); if (want < 0) return { status: 'top' }; d = Y0 + want * G - top; }
    if (dir < 0) {} else {
      const pracTop = pracS.size ? Math.min(...[...pracS].map(s => s.top)) : Infinity;
      const floorY = pracTop > top ? Math.min(H - 54, pracTop - G) : H - 54;
      if (Math.max(...moving.map(s => s.top + s.height)) + d > floorY + 0.3) return { status: 'big' };
    }
    const heads = sel.filter(s => s.top < top + 0.6);
    moving.forEach(s => { s.top = s.top + d; });
    // a column line beside the selection grows or shrinks with the content; one under it moves with its row
    sh.items.filter(s => line(s) && s.top < top - 0.5 && s.top + s.height > top - 0.5).forEach(s => { s.height = Math.max(1, s.height + d); });
    sh.items.filter(s => line(s) && s.top >= top - 0.5).forEach(s => { s.top = s.top + d; });
    let rows = null;
    if (prevB != null) {
      rows = Math.max(1, Math.round((top + d - endRow(prevB)) / G));
      heads.forEach(s => { s.name = (s.name || '').replace(/ #gap\d+\b/g, '') + ' #gap' + rows; });
    }
    await ctx.sync();
    return { status: 'ok', rows };
  });
}
async function nudgeRun(dir) {
  if (busy || !supported) return;
  let only = await run(async ctx => { const ss = ctx.presentation.getSelectedShapes(); ss.load('items/id'); await ctx.sync(); return ss.items.map(x => x.id); }).catch(() => []);
  if (!only.length) { const ts = await textSel().catch(() => null); if (ts && ts.id) only = [ts.id]; }
  if (!only.length) { toast(L('حدّد العنصر أولًا', 'Select the object first') + ' !'); return; }
  busy = true; lock();
  try {
    const id = await currentId();
    if (!id) { say(L('حدّد شريحة أولًا.', 'Select a slide first.')); return; }
    const key = id + '|' + only.join();
    if (!(nudgeLast && nudgeLast.key === key && nudgeLast.n === opStack[opStack.length - 1] && Date.now() - nudgeLast.t < 15000)) await snapOp([id]);
    const r = await nudgeSel(id, only, dir);
    if (r.status === 'ok') { nudgeLast = { key, n: opStack[opStack.length - 1], t: Date.now() }; say(r.rows ? L('المسافة فوق المحدد ' + r.rows + (r.rows === 1 ? ' سطر' : ' أسطر') + ' من الدليل.', 'Gap above the selection: ' + r.rows + ' guide row(s).') : L('تم.', 'Done.')); }
    else if (r.status === 'top') toast(L('لا يمكن أقل من سطر فوق المحدد', 'Not less than one row above the selection') + ' !');
    else if (r.status === 'big') toast(L('لا مكان أسفل الشريحة', 'No room left at the bottom of the slide') + ' !');
    else toast(L('حدّد العنصر أولًا', 'Select the object first') + ' !');
  } catch (e) { say(L('حدث خطأ: ', 'Error: ') + errText(e)); }
  finally { busy = false; lock(); }
}
$('spUp').addEventListener('click', () => nudgeRun(-1));
$('spDn').addEventListener('click', () => nudgeRun(1));

// ---------- hide / show the solutions ----------
// an empty grid from a graph picture: the coloured drawing is removed and the grid lines / axes it covered are drawn again
// whole square cells of about one step fitted in w×h and centred: { nx, ny, s, gw, gh, ox, oy }
function gridFit(w, h, step) {
  const nx = Math.max(1, Math.round(w / step)), ny = Math.max(1, Math.round(h / step)), s = Math.min(w / nx, h / ny);
  return { nx, ny, s, gw: nx * s, gh: ny * s, ox: (w - nx * s) / 2, oy: (h - ny * s) / 2 };
}
// the UULA empty grid (SG 4.4 p.69–70: boxes of two rows, lines BFBFBF 0.5pt), cut to w×h points
function gridPicture(wPt, hPt) {
  const S = 4, cell = SG.graphGrid.cell / 12700, cv = document.createElement('canvas');
  cv.width = Math.max(4, Math.round(wPt * S)); cv.height = Math.max(4, Math.round(hPt * S));
  const g = cv.getContext('2d');
  g.strokeStyle = '#' + SG.graphGrid.color; g.lineWidth = SG.graphGrid.w / 12700 * S;
  const step = cell * S;
  // whole square cells centred on the picture, every line ending on the outer frame
  const f = gridFit(cv.width, cv.height, step), hw = g.lineWidth / 2;
  const at = (v, lo, hi) => Math.min(Math.max(v, lo + hw), hi - hw);
  g.beginPath();
  for (let k = 0; k <= f.nx; k++) { const x = at(f.ox + k * f.s, f.ox, f.ox + f.gw); g.moveTo(x, f.oy); g.lineTo(x, f.oy + f.gh); }
  for (let k = 0; k <= f.ny; k++) { const y = at(f.oy + k * f.s, f.oy, f.oy + f.gh); g.moveTo(f.ox, y); g.lineTo(f.ox + f.gw, y); }
  g.stroke();
  return cv.toDataURL('image/png').split(',')[1];
}
async function emptyGrid(b64, ext) {
  const mime = /jpe?g/i.test(ext) ? 'image/jpeg' : 'image/png';
  const img = await new Promise((ok, no) => { const i = new Image(); i.onload = () => ok(i); i.onerror = no; i.src = 'data:' + mime + ';base64,' + b64; });
  const w = img.naturalWidth, h = img.naturalHeight;
  const cv = document.createElement('canvas'); cv.width = w; cv.height = h;
  const g = cv.getContext('2d'); g.drawImage(img, 0, 0);
  const im = g.getImageData(0, 0, w, h), d = im.data;
  const colGray = new Uint32Array(w), rowGray = new Uint32Array(h), colDark = new Uint32Array(w), rowDark = new Uint32Array(h);
  let colored = 0, transparent = 0, grayR = 0, grayN = 0;
  const kind = new Uint8Array(w * h);           // 1 coloured, 2 gray, 3 dark
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
    const k = (y * w + x) * 4, a = d[k + 3]; if (a < 30) { transparent++; continue; }
    const r = d[k], gg = d[k + 1], b = d[k + 2], mx = Math.max(r, gg, b), mn = Math.min(r, gg, b), av = (r + gg + b) / 3;
    if (mx - mn > 55) { kind[y * w + x] = 1; colored++; }
    else if (mx - mn < 25 && av >= 130 && av <= 238) { kind[y * w + x] = 2; colGray[x]++; rowGray[y]++; grayR += av; grayN++; }
    else if (mx - mn < 45 && av < 110) { kind[y * w + x] = 3; colDark[x]++; rowDark[y]++; }
  }
  if (colored < w * h * 0.002) return null;     // nothing drawn on it
  const bgClear = transparent > w * h * 0.3;
  const gv = grayN ? Math.round(grayR / grayN) : 190;
  const gx = new Uint8Array(w), gy = new Uint8Array(h), ax = new Uint8Array(w), ay = new Uint8Array(h);
  for (let x = 0; x < w; x++) { if (colGray[x] > h * 0.3) gx[x] = 1; if (colDark[x] > h * 0.45) ax[x] = 1; }
  for (let y = 0; y < h; y++) { if (rowGray[y] > w * 0.3) gy[y] = 1; if (rowDark[y] > w * 0.45) ay[y] = 1; }
  // a coloured pixel is erased (with a 1px halo for antialiasing), then the line under it comes back
  const erase = new Uint8Array(w * h);
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (kind[y * w + x] === 1)
    for (let yy = Math.max(0, y - 1); yy <= Math.min(h - 1, y + 1); yy++) for (let xx = Math.max(0, x - 1); xx <= Math.min(w - 1, x + 1); xx++) if (kind[yy * w + xx] !== 3 || kind[y * w + x] === 1) erase[yy * w + xx] = 1;
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
    if (!erase[y * w + x]) continue;
    const k = (y * w + x) * 4;
    if (ax[x] || ay[y]) { d[k] = d[k + 1] = d[k + 2] = 0; d[k + 3] = 255; }
    else if (gx[x] || gy[y]) { d[k] = d[k + 1] = d[k + 2] = gv; d[k + 3] = 255; }
    else if (bgClear) d[k + 3] = 0;
    else { d[k] = d[k + 1] = d[k + 2] = 255; d[k + 3] = 255; }
  }
  g.putImageData(im, 0, 0);
  return cv.toDataURL('image/png').split(',')[1];
}
// empty lines for the student in the place of a hidden solution, or nothing (saved on this device)
// 0 no lines · 1 writing lines (from the left margin, p.154) · 2 full lines from margin to margin (p.156); an old saved true = 1
let solLines = +load('ur-sollines', 0) || 0;
function paintSolLines() { document.querySelectorAll('#solLines button').forEach(b => b.setAttribute('aria-pressed', String(+b.dataset.v === solLines))); }
document.getElementById('solLines').addEventListener('click', e => { const b = e.target.closest('button'); if (!b) return; solLines = +b.dataset.v; save('ur-sollines', solLines); paintSolLines(); });
paintSolLines();
// the button follows the slide on screen: its solutions hidden → «Show solutions», shown → «Hide solutions»
let solState = false;
async function slideSolHidden(id) {
  if (!id) return false;
  if (hideModeGet().includes(id)) return true;
  return run(async ctx => { const sh = ctx.presentation.slides.getItem(id).shapes; sh.load('items/name'); await ctx.sync(); return sh.items.some(x => /^UULA Sol(Hidden|View) /.test(x.name || '')); }).catch(() => false);
}
function solHidden() { return solState; }
function solPaint() { const h = solState; $('solLbl').textContent = h ? L('إظهار الحلول', 'Show solutions') : L('إخفاء الحلول', 'Hide solutions'); $('solSlash').style.display = h ? 'none' : ''; }
async function solLabel() {
  solPaint();
  if (!supported) return;
  try { solState = await slideSolHidden(await currentId()); } catch (e) {}
  solPaint();
}
// another slide chosen: the button is checked again
let solTimer = 0, solSlideId = null;
let solWatching = false;
function solWatch() {
  if (solWatching) return; solWatching = true;
  try {
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => {
      clearTimeout(solTimer); solTimer = setTimeout(async () => {
        if (busy || isWord) return;
        const id = await currentId().catch(() => null);
        if (id && id !== solSlideId) { solSlideId = id; solLabel(); }
        selCheck();
      }, 300);
    });
  } catch (e) {}
  window.addEventListener('focus', () => { if (!busy && !isWord) { solLabel(); selCheck(); } });
  selCheck();
}
// hide / show without rebuilding the slide (nothing moves on screen) when only whole objects go aside or come back;
// returns null when the slide needs the full way (copies, empty grids, writing lines, or objects PowerPoint keeps hidden)
async function solInPlace(id, mode, pkg) {
  const U = UR.util, W = pkg.slideW / PT;
  const doc = UR.parseXml(pkg.files.slide);
  const tops = U.topItems(doc).map(el => { const c = U.core(el), n = U.cnvOf(c); return { el, n, name: n ? n.getAttribute('name') || '' : '', g: U.geomOf(el, pkg) }; });
  if (mode === 'show') {
    if (tops.some(t => /^UULA SolHidden /.test(t.name) && [...t.el.getElementsByTagNameNS(UR.NS.p, 'cNvPr')].some(n => n.getAttribute('hidden') === '1'))) return null;
    return run(async ctx => {
      const sh = ctx.presentation.slides.getItem(id).shapes; sh.load('items/name,items/left'); await ctx.sync();
      let n = 0;
      for (const s of sh.items) {
        if (/^UULA SolView /.test(s.name || '')) s.delete();
        else if (/^UULA SolHidden /.test(s.name || '')) { s.name = s.name.replace(/^UULA SolHidden /, ''); if (s.left >= 2.5 * W) s.left = s.left - 3 * W; n++; }
      }
      await ctx.sync(); return n;
    });
  }
  if (solLines) return null;
  const found = UR.findSolutions(pkg);
  if (!found.length || found.some(f => f.how !== 'hide')) return null;
  const want = found.map(f => tops[f.i]).filter(Boolean);
  if (want.length !== found.length || want.some(t => !t.g)) return null;
  return run(async ctx => {
    const sh = ctx.presentation.slides.getItem(id).shapes; sh.load('items/name,items/left,items/top'); await ctx.sync();
    const used = new Set(), match = [];
    for (const t of want) {
      const s = sh.items.find(x => !used.has(x) && (x.name || '') === t.name && Math.abs(x.left - t.g.x / PT) < 1.5 && Math.abs(x.top - t.g.y / PT) < 1.5);
      if (!s) return null;                                  // not sure which object it is: the full way
      used.add(s); match.push(s);
    }
    match.forEach(s => { s.name = 'UULA SolHidden ' + s.name; s.left = s.left + 3 * W; });
    await ctx.sync(); return match.length;
  });
}
async function solSlide(id, mode) {
  const pkg = await UR.openPackage(await exportSlide(id));
  if (mode === 'show' ? UR.hasSolutions(pkg.files.slide) : !UR.hasSolutions(pkg.files.slide)) {
    const quick = await solInPlace(id, mode, pkg).catch(() => null);
    if (quick != null) return quick;
  }
  let r;
  if (mode === 'show') { if (!UR.hasSolutions(pkg.files.slide)) return 0; r = UR.showSolutions(pkg); r.rels = null; }
  else {
    if (UR.hasSolutions(pkg.files.slide)) return 0;
    const found = UR.findSolutions(pkg);
    if (!found.length) return 0;
    const grids = {};
    for (const f of found.filter(x => x.how === 'grid')) {
      // marked «حل بياني»: the empty grid at its size, whatever the object is
      if (f.pinned && f.w && f.h) { grids[f.i] = gridPicture(f.w, f.h); continue; }
      const file = f.media && pkg.zip.file(f.media); if (!file || !/\.(png|jpe?g)$/i.test(f.media)) continue;
      try {
        // a graph that is part of a solution: in its place the UULA empty grid, cut to the picture's size
        const drawn = await emptyGrid(await file.async('base64'), f.media);
        if (drawn) grids[f.i] = f.w && f.h ? gridPicture(f.w, f.h) : drawn;
      } catch (e) {}
    }
    r = UR.hideSolutions(pkg, grids, { lines: solLines > 0, whole: solLines === 2, ltr: subjLtr(), problemsNoLines: !!(SG.subjects[subject] && SG.subjects[subject].problemsNoLines) });
  }
  if (!r.count) return 0;
  const newId = await insertAfter(await UR.buildPackage(pkg, r.xml, r.rels), id);
  await deleteSlide(id);
  solNew[id] = newId;
  return r.count;
}
let solNew = {};
$('solBtn').addEventListener('click', async () => {
  if (busy || !supported) return;
  busy = true; lock(); res.innerHTML = '';
  const ids0 = await selIds().catch(() => []);
  await snapOp(ids0);
  solState = await slideSolHidden(await currentId().catch(() => null));
  const mode = solState ? 'show' : 'hide';
  solNew = {};
  try {
    const ids = ids0;
    if (!ids.length) { say(L('حدّد شريحة أولًا.', 'Select a slide first.')); return; }
    let total = 0, slides = 0;
    for (let k = 0; k < ids.length; k++) {
      prog(k / ids.length); say((mode === 'hide' ? L('إخفاء الحلول ', 'Hiding solutions ') : L('إظهار الحلول ', 'Showing solutions ')) + (k + 1) + L(' من ', ' of ') + ids.length + '…');
      try { const n = await solSlide(ids[k], mode); if (n) { total += n; slides++; } }
      catch (e) { line('err', '✗ ' + esc(errText(e))); }
    }
    prog(null);
    // the same slides stay selected (a rebuilt slide in place of the old one)
    const keep = ids.map(i => solNew[i] || i);
    if (mode === 'hide') hideModeSet([...hideModeGet(), ...keep]);
    else { const off = new Set([...ids, ...keep]); hideModeSet(hideModeGet().filter(i => !off.has(i))); }
    await run(async ctx => { ctx.presentation.setSelectedSlides(keep); await ctx.sync(); }).catch(() => {});
    await solLabel();
    say(total ? (mode === 'hide' ? L('أُخفيت الحلول في ', 'Solutions hidden in ') : L('ظهرت الحلول في ', 'Solutions shown in ')) + cnt(slides) + '.' : (mode === 'hide' ? L('لم أجد حلولًا لإخفائها.', 'No solutions found to hide.') : L('لا توجد حلول مخفية.', 'No hidden solutions.')));
  } catch (e) { prog(null); say(L('حدث خطأ: ', 'Error: ') + errText(e)); }
  finally { busy = false; lock(); }
});

// ---------- Word file → slides ----------
// every tagged part of the Word file becomes its own text box (named "UULA:<type>"), then the slide is restyled
function slideEmpty(pkg) {
  const doc = UR.parseXml(pkg.files.slide), U = UR.util;
  return !U.topItems(doc).some(el => { const c = U.core(el), n = U.cnvOf(c), nm = n ? n.getAttribute('name') || '' : ''; if (/^CustomPageNumber_/.test(nm)) return false; return c.localName !== 'sp' || /\S/.test([...c.getElementsByTagNameNS(UR.NS.a, 't')].map(t => t.textContent).join('')); });
}
let docxPending = null;
async function importDocx(file) {
  res.innerHTML = '';
  say(L('قراءة ملف الوورد…', 'Reading the Word file…'));
  const parsed = await UW.read(await file.arrayBuffer());
  const units = parsed.units;
  const rp0 = parsed.report;
  if (!units.length) {
    say(rp0.skippedParts ? L('لا يوجد في الملف أي جزء مميز. ميّز الأجزاء في الوورد أولًا.', 'Nothing in the file is tagged. Tag the parts in Word first.') : L('لم أجد محتوى في الملف.', 'No content found in the file.'));
    return;
  }
  const id = await currentId();
  if (!id) { say(L('حدّد شريحة أولًا.', 'Select a slide first.')); return; }
  const b64 = await exportSlide(id);
  const pkg0 = await UR.openPackage(b64);
  const parts = UW.batches(units, pkg0.slideW, pkg0.slideH);
  const empty = slideEmpty(pkg0);
  const adds = parts.length - (empty ? 1 : 0);
  const rp = parsed.report;
  line('', esc(L('عدد الأجزاء المميزة التي ستُنقل: ', 'Tagged parts to bring over: ') + units.length + '.'));
  if (rp.skippedParts) line('warn', L('• في ملف الوورد أجزاء غير مميزة (عددها ' + rp.skippedParts + ')، تجاهلتها ولن تُنقل. لرؤيتها: في الوورد افتح «مراجعة» واضغط «لوّن غير المميز».', '• ' + rp.skippedParts + ' untagged parts of the Word file are skipped. To see them: in Word open Review and press Colour untagged.')
    + (rp.skippedText.length ? '<br><span class="note">' + rp.skippedText.slice(0, 4).map(x => '«' + esc(x) + '…»').join('، ') + '</span>' : ''));
  if (adds > 0) {
    docxPending = { units, parts, b64, id, empty, report: rp };
    const d = line('warn splitask', L('سيُضاف تقريبًا ', 'About ') + cnt(adds) + L(' بعد الشريحة الحالية' + (empty ? ' (والشريحة الحالية الفارغة تُستخدم أولًا)' : '') + '.', ' will be added after the current slide' + (empty ? ' (the empty current slide is used first)' : '') + '.')
      + '<br><span style="display:flex;gap:6px;margin-top:4px"><button type="button" class="mini" data-dx="yes">' + L('موافق، أضفها', 'OK, add them') + '</button><button type="button" class="mini" data-dx="no">' + L('إلغاء', 'Cancel') + '</button></span>');
    d.style.display = 'block';
    d.querySelector('[data-dx="yes"]').addEventListener('click', () => { d.remove(); runDocx(); });
    d.querySelector('[data-dx="no"]').addEventListener('click', () => { d.remove(); docxPending = null; say(L('أُلغي الإدراج.', 'Cancelled.')); });
    say(L('بانتظار موافقتك.', 'Waiting for your OK.'));
    return;
  }
  docxPending = { units, parts, b64, id, empty, report: rp };
  await runDocx(true);
}
async function runDocx(already) {
  const st = docxPending; if (!st) return;
  if (!already) { if (busy) return; busy = true; lock(); }
  try {
    let prev = st.id, made = [], mediaKey = 1, first = true;
    for (let k = 0; k < st.parts.length; k++) {
      prog(k / st.parts.length); say(L('إنشاء الشريحة ', 'Building slide ') + (k + 1) + L(' من ', ' of ') + st.parts.length + '…');
      const pkg = await UR.openPackage(st.b64);
      UW.fillSlide(pkg, st.parts[k], { clear: true, mediaKey });
      mediaKey += st.parts[k].length + 1;
      const r = UR.restyle(pkg, {});
      r.xml = UW.syncFallback(r.xml);
      const newId = await insertAfter(await UR.buildPackage(pkg, r.xml, r.rels), prev);
      if (first && st.empty) await deleteSlide(st.id);
      first = false;
      const lay = await refine(newId, r.plan);
      await unmark(newId);
      // still longer than the page: split it (already agreed)
      if (lay.overflow >= 0 && UR.splitPoint(r.plan, lay) > 0) {
        pendingSplit.set(newId, { pkg, rels: r.rels, xml: r.xml, plan: r.plan });
        const ids = await splitSlide(newId);
        made.push(...ids); prev = ids[ids.length - 1];
      } else { made.push(newId); prev = newId; }
    }
    prog(null);
    // ↶ takes the inserted slides away again (and brings back the empty slide they replaced): Design test 2026-12-22
    if (made.length) { opStack.push({ added: made.slice(), restore: st.empty ? st.b64 : null }); if (opStack.length > 10) opStack.shift(); opRedo.length = 0; opPaint(); }
    if ($('numChk').checked) { try { await renumber(); } catch (e) {} }
    await run(async ctx => { ctx.presentation.setSelectedSlides([made[0]]); await ctx.sync(); }).catch(() => {});
    const all = await allIds(), num = i => all.indexOf(i) + 1;
    line('ok', L('✓ أُدرج ملف الوورد في ', '✓ The Word file was inserted in ') + cnt(made.length) + ': ' + slideLinks(made, num));
    if (st.report.inlineObj) line('warn', L('• ' + st.report.inlineObj + ' معادلة كصورة داخل السطر وُضعت كصورة مستقلة، راجعها.', '• ' + st.report.inlineObj + ' inline equation pictures were placed as separate pictures; check them.'));
    line('', '<span class="note">' + L('يلزم تثبيت خط UULA Sans على الجهاز.', 'The UULA Sans font must be installed.') + '</span>');
    say(L('تم إدراج ملف الوورد.', 'The Word file was inserted.'));
  } catch (e) { prog(null); say(L('تعذّر الإدراج: ', 'Could not insert: ') + errText(e)); }
  finally { docxPending = null; busy = false; lock(); }
}
$('docxBtn').addEventListener('click', () => { menu(false); if (!busy && supported && !isWord) $('docxFile').click(); });
$('docxFile').addEventListener('change', async e => {
  const f = e.target.files[0]; e.target.value = '';
  if (!f || busy) return;
  busy = true; lock();
  try { await importDocx(f); }
  catch (e2) { prog(null); say(L('تعذّر قراءة الملف: ', 'Could not read the file: ') + errText(e2)); }
  finally { busy = false; lock(); }
});

// ---------- Word: tagging ----------
let isWord = false;
const wtype = id => UW.TYPE[id];
const wname = id => { const t = wtype(id); return t ? L(t.ar, t.en) : id; };
function buildWordRoles() {
  const host = $('wroles'); host.innerHTML = '';
  for (const g of UW.TYPES) {
    const { d, grid } = groupCard('word', g.g, L(g.g, g.ge));
    for (const [id, ar, en, col] of g.items) {
      const b = document.createElement('button'); b.type = 'button'; b.className = 'tbtn'; b.dataset.wrole = id;
      b.title = L(ar, en); b.innerHTML = iconHtml(id, col) + '<span>' + L(ar, en) + '</span>'; tint(b, id);
      grid.appendChild(b);
    }
    d.appendChild(grid); host.appendChild(d);
  }
}
function styleCC(cc, type) {
  const t = wtype(type);
  cc.tag = 'UULA:' + type; cc.title = L(t.ar, t.en); cc.color = '#' + t.col; cc.appearance = 'BoundingBox';
}
const isRedHex = h => { const m = /^#?([0-9A-F]{2})([0-9A-F]{2})([0-9A-F]{2})$/i.exec(h || ''); if (!m) return false; const [r, g, b] = m.slice(1).map(x => parseInt(x, 16)); return r > 170 && g < 90 && b < 90; };
const isUula = cc => cc && !cc.isNullObject && /^UULA:/.test(cc.tag || '');
// an empty line between two tagged parts that touch (so their frames do not stick together)
function spacer(par, where) {
  const s = par.insertParagraph('', where);
  try { s.spaceAfter = 0; s.spaceBefore = 0; s.font.size = 6; } catch (e) {}
  return s;
}
async function tagSelection(type) {
  return Word.run(async ctx => {
    const sel = ctx.document.getSelection();
    sel.load('text,isEmpty');
    const pcc = sel.parentContentControlOrNullObject; pcc.load('isNullObject,tag,text');
    await ctx.sync();
    // inside a tagged part with nothing (or all of it) selected: change its type
    if (isUula(pcc) && (sel.isEmpty || sel.text.trim() === (pcc.text || '').trim())) { styleCC(pcc, type); await ctx.sync(); return 'retag'; }
    // the cursor (or a selection) inside a text box / shape: the whole box is tagged
    let pb = null;
    try { pb = sel.parentBody; pb.load('type'); await ctx.sync(); } catch (e) { pb = null; }
    if (pb && pb.type && !['MainDoc', 'TableCell', 'Header', 'Footer', 'Section', 'Footnote', 'Endnote'].includes(pb.type)) {
      const all = pb.getRange('Content'); all.load('text'); await ctx.sync();
      const whole = sel.isEmpty || sel.text.trim().length >= all.text.trim().length - 1;
      if (whole && all.text.trim()) {
        const cc = all.insertContentControl(); styleCC(cc, type); await ctx.sync();
        return 'box';
      }
    }
    if (sel.isEmpty || !sel.text.trim()) {
      // the cursor in a paragraph: that whole paragraph
      const ps = sel.paragraphs; ps.load('items/text'); await ctx.sync();
      if (!ps.items.length || !ps.items[0].text.trim()) return 'empty';
    }
    const ps = sel.paragraphs; ps.load('items/text,items/tableNestingLevel'); await ctx.sync();
    const first = ps.items[0], last = ps.items[ps.items.length - 1];
    const partial = !sel.isEmpty && ps.items.length === 1 && sel.text.trim().length < first.text.trim().length - 1;
    let range;
    if (partial) range = sel;                       // part of one paragraph: an inline frame
    else if (first.tableNestingLevel > 0 && ps.items.every(p => p.tableNestingLevel > 0)) { const tb = first.parentTable; range = tb.getRange('Whole'); }
    else {
      const prev = first.getPreviousOrNullObject(), next = last.getNextOrNullObject();
      prev.load('isNullObject,text'); next.load('isNullObject,text');
      await ctx.sync();
      const pc = prev.isNullObject ? null : prev.parentContentControlOrNullObject, nc = next.isNullObject ? null : next.parentContentControlOrNullObject;
      if (pc) pc.load('isNullObject,tag'); if (nc) nc.load('isNullObject,tag');
      await ctx.sync();
      const inPrev = isUula(pc) && !(isUula(pcc) && pc.tag === pcc.tag), inNext = isUula(nc) && !(isUula(pcc) && nc.tag === pcc.tag);
      if (inPrev && prev.text.trim()) spacer(first, 'Before');
      if (inNext && next.text.trim()) spacer(last, 'After');
      range = first.getRange('Whole').expandTo(last.getRange('Whole'));
    }
    const cc = range.insertContentControl();
    styleCC(cc, type);
    cc.font.load('highlightColor');
    await ctx.sync();
    // the "not tagged" colour goes once the part is tagged
    if ((cc.font.highlightColor || '').toUpperCase() === UW.UNTAGGED) { cc.font.highlightColor = null; await ctx.sync(); }
    return partial ? 'inline' : 'new';
  });
}
async function untagSelection() {
  return Word.run(async ctx => {
    const sel = ctx.document.getSelection();
    const pcc = sel.parentContentControlOrNullObject; pcc.load('isNullObject,tag');
    const inside = sel.contentControls; inside.load('items/tag');
    await ctx.sync();
    let n = 0;
    for (const c of inside.items) if (/^UULA:/.test(c.tag || '')) { c.delete(true); n++; }
    if (isUula(pcc)) { pcc.delete(true); n++; }
    await ctx.sync();
    return n;
  });
}
async function autoTag() {
  return Word.run(async ctx => {
    const ps = ctx.document.body.paragraphs;
    ps.load('items/text,items/style,items/tableNestingLevel');
    await ctx.sync();
    const extra = ps.items.map(p => {
      const cc = p.parentContentControlOrNullObject; cc.load('isNullObject,tag');
      const pics = p.inlinePictures; pics.load('items/width');
      p.font.load('color,bold,size');
      return { cc, pics };
    });
    await ctx.sync();
    const paras = ps.items.map((p, i) => {
      const e = extra[i];
      const tagged = !e.cc.isNullObject;
      const table = p.tableNestingLevel > 0;
      const pic = e.pics.items.length > 0;
      const o = { text: p.text, style: p.style, color: p.font.color || '', bold: p.font.bold === true, size: p.font.size || 0, table, pic, big: pic && Math.max(...e.pics.items.map(x => x.width)) > 230 };
      o.type = tagged ? null : UW.guess(o);
      o.skip = tagged;
      return o;
    });
    // table paragraphs: one group per table
    const groups = [];
    const plain = paras.map((p, i) => p.table ? Object.assign({}, p, { skip: true }) : p);
    UW.group(plain).forEach(g => groups.push(g));
    for (let i = 0; i < paras.length; i++) {
      if (!paras[i].table || paras[i].skip) continue;
      let j = i; while (j + 1 < paras.length && paras[j + 1].table) j++;
      groups.push({ type: 'table', from: i, to: j, table: true });
      i = j;
    }
    groups.sort((a, b) => a.from - b.from);
    // ranges first (before anything moves), then spacers, then the frames
    const plans = groups.map(g => ({ g, range: g.table ? ps.items[g.from].parentTable.getRange('Whole') : ps.items[g.from].getRange('Whole').expandTo(ps.items[g.to].getRange('Whole')) }));
    let prevEnd = -10, prevTagged = false;
    for (let k = 0; k < plans.length; k++) {
      const g = plans[k].g;
      const touch = g.from === prevEnd + 1 || (g.from > 0 && paras[g.from - 1].skip && paras[g.from - 1].text.trim() && !paras[g.from - 1].table);
      if (touch && !g.table) spacer(ps.items[g.from], 'Before');
      // a part tagged before, right after this one
      const nx = paras[g.to + 1];
      if (nx && nx.skip && (nx.text.trim() || nx.table) && !g.table && !(plans[k + 1] && plans[k + 1].g.from === g.to + 1)) spacer(ps.items[g.to], 'After');
      prevEnd = g.to;
    }
    let n = 0;
    for (const pl of plans) { const cc = pl.range.insertContentControl(); styleCC(cc, pl.g.type); n++; if (n % 40 === 0) await ctx.sync(); }
    await ctx.sync();
    // answers of a word or two written inside a question in another colour (red / blue): an inline «حل» frame
    const qpars = [];
    for (const pl of plans) if (['question', 'choice'].includes(pl.g.type)) for (let i = pl.g.from; i <= pl.g.to; i++) if (paras[i].text.trim()) qpars.push(ps.items[i]);
    const words = qpars.map(p => { const w = p.getTextRanges([' '], false); w.load('items/text,items/font/color'); return w; });
    await ctx.sync();
    for (const w of words) {
      const it = w.items; if (it.length < 2) continue;
      const base = (it[0].font.color || '').toUpperCase();
      const odd = x => { const c = (x.font.color || '').toUpperCase(); return c && c !== base && (UW.isBlue(c) || isRedHex(c)); };
      for (let a = 0; a < it.length; a++) {
        if (!odd(it[a])) continue;
        let b = a; while (b + 1 < it.length && odd(it[b + 1])) b++;
        const cc = it[a].expandTo(it[b]).insertContentControl(); styleCC(cc, 'answer'); n++;
        a = b;
      }
    }
    await ctx.sync();
    return n;
  });
}
async function clearAllTags() {
  return Word.run(async ctx => {
    const ccs = ctx.document.contentControls; ccs.load('items/tag'); await ctx.sync();
    let n = 0;
    for (const c of ccs.items) if (/^UULA:/.test(c.tag || '')) { c.delete(true); n++; }
    await ctx.sync();
    return n;
  });
}
// content that is not tagged: counted, and coloured on request so it stands out
async function untaggedParas(ctx) {
  const ps = ctx.document.body.paragraphs; ps.load('items/text,items/tableNestingLevel'); await ctx.sync();
  const ex = ps.items.map(p => { const cc = p.parentContentControlOrNullObject; cc.load('isNullObject,tag'); const pics = p.inlinePictures; pics.load('items/width'); p.font.load('highlightColor'); return { cc, pics }; });
  await ctx.sync();
  // tables count as tagged (their content is text; solutions inside are tagged by hand)
  return ps.items.filter((p, i) => (p.text.trim() || ex[i].pics.items.length) && !(isUula(ex[i].cc)) && !(p.tableNestingLevel > 0));
}
async function markUntagged(on) {
  return Word.run(async ctx => {
    if (on) { const list = await untaggedParas(ctx); list.forEach(p => { p.font.highlightColor = UW.UNTAGGED; }); await ctx.sync(); return list.length; }
    const ps = ctx.document.body.paragraphs; ps.load('items/font/highlightColor'); await ctx.sync();
    let n = 0; for (const p of ps.items) if ((p.font.highlightColor || '').toUpperCase() === UW.UNTAGGED) { p.font.highlightColor = null; n++; }
    await ctx.sync(); return n;
  });
}
async function reviewList() {
  const items = await Word.run(async ctx => {
    const ccs = ctx.document.contentControls; ccs.load('items/id,items/tag,items/text'); await ctx.sync();
    return ccs.items.filter(c => /^UULA:[a-z]+$/.test(c.tag || '')).map(c => ({ id: c.id, type: c.tag.slice(5), text: (c.text || '').replace(/\s+/g, ' ').trim().slice(0, 70) }));
  });
  const list = $('wlist'), sum = $('wsum');
  list.innerHTML = ''; sum.innerHTML = '';
  const counts = {};
  for (const it of items) {
    counts[it.type] = (counts[it.type] || 0) + 1;
    const t = wtype(it.type) || { col: '999999' };
    const d = document.createElement('div'); d.className = 'witem'; d.dataset.id = it.id;
    d.innerHTML = '<i style="background:#' + t.col + '"></i><b>' + esc(wname(it.type)) + '</b><span>' + esc(it.text || '—') + '</span><button type="button" class="x" title="' + L('إزالة التمييز', 'Remove tag') + '">×</button>';
    list.appendChild(d);
  }
  for (const [k, v] of Object.entries(counts)) { const s = document.createElement('span'); s.textContent = wname(k) + ' ' + v; sum.appendChild(s); }
  const un = await Word.run(async ctx => (await untaggedParas(ctx)).length).catch(() => 0);
  $('wwarn').hidden = !un;
  $('wwarnT').textContent = L('⚠ فقرات غير مميزة (عددها ' + un + ')، ولن تُنقل إلى الباوربوينت.', '⚠ ' + un + ' paragraphs are not tagged and will not be brought into PowerPoint.');
  if (!items.length) list.innerHTML = '<span class="note">' + L('لا توجد أجزاء مميزة بعد.', 'No tagged parts yet.') + '</span>';
}
$('wlist').addEventListener('click', e => {
  const it = e.target.closest('.witem'); if (!it) return;
  const id = +it.dataset.id;
  if (e.target.closest('.x')) {
    Word.run(async ctx => { ctx.document.contentControls.getById(id).delete(true); await ctx.sync(); }).then(reviewList).catch(er => say(errText(er)));
    return;
  }
  Word.run(async ctx => { ctx.document.contentControls.getById(id).select('Select'); await ctx.sync(); }).catch(() => {});
});
$('wroles').addEventListener('click', async e => {
  const b = e.target.closest('.tbtn'); if (!b || busy || !supported) return;
  busy = true; lock();
  try {
    const r = await tagSelection(b.dataset.wrole);
    if (r === 'empty') say(L('حدّد المحتوى أولًا.', 'Select the content first.'));
    else say((r === 'retag' ? L('تغيّر النوع إلى: ', 'Type changed to: ') : r === 'box' ? L('مُيّز مربع النص كاملًا كـ: ', 'The whole text box is tagged as: ') : L('مُيّز كـ: ', 'Tagged as: ')) + wname(b.dataset.wrole));
  } catch (er) { say(L('تعذّر التمييز: ', 'Could not tag: ') + errText(er)); }
  finally { busy = false; lock(); }
});
$('wUntag').addEventListener('click', async () => {
  if (busy || !supported) return; busy = true; lock();
  try { const n = await untagSelection(); say(n ? L('أُزيل التمييز.', 'Tag removed.') : L('لا يوجد تمييز في المحدد.', 'Nothing tagged in the selection.')); }
  catch (er) { say(errText(er)); } finally { busy = false; lock(); }
});
$('wAuto').addEventListener('click', async () => {
  if (busy || !supported) return; busy = true; lock();
  try { say(L('تمييز المستند…', 'Tagging the document…')); const n = await autoTag(); say(n ? L('مُيّز ', 'Tagged ') + n + L(' جزءًا. راجعها في «مراجعة».', ' parts. Check them in Review.') : L('كل المحتوى مميز.', 'Everything is already tagged.')); }
  catch (er) { say(L('تعذّر التمييز التلقائي: ', 'Auto-tag failed: ') + errText(er)); } finally { busy = false; lock(); }
});
$('wMark').addEventListener('click', async () => {
  if (busy || !supported) return; busy = true; lock();
  try { const n = await markUntagged(true); say(n ? L('لُوّنت الفقرات غير المميزة (' + n + ') بالأزرق الفاتح.', n + ' untagged paragraphs are coloured light blue.') : L('كل المحتوى مميز.', 'Everything is tagged.')); }
  catch (er) { say(errText(er)); } finally { busy = false; lock(); }
});
$('wUnmark').addEventListener('click', async () => {
  if (busy || !supported) return; busy = true; lock();
  try { await markUntagged(false); say(L('أُزيل التلوين.', 'Colouring removed.')); }
  catch (er) { say(errText(er)); } finally { busy = false; lock(); }
});
$('wRefresh').addEventListener('click', () => { if (supported) reviewList().catch(er => say(errText(er))); });
$('wClear').addEventListener('click', () => {
  if (busy || !supported) return;
  res.innerHTML = '';
  const d = line('warn', L('إزالة كل التمييز من المستند؟ (يبقى النص كما هو)', 'Remove all tags from the document? (the text stays)')
    + '<br><span style="display:flex;gap:6px;margin-top:4px"><button type="button" class="mini" data-c="yes">' + L('نعم، أزلها', 'Yes, remove') + '</button><button type="button" class="mini" data-c="no">' + L('لا', 'No') + '</button></span>');
  d.style.display = 'block';
  d.querySelector('[data-c="no"]').addEventListener('click', () => d.remove());
  d.querySelector('[data-c="yes"]').addEventListener('click', async () => {
    d.remove(); busy = true; lock();
    try { const n = await clearAllTags(); say(L('أُزيل ', 'Removed ') + n + L(' تمييز.', ' tags.')); await reviewList(); }
    catch (er) { say(errText(er)); } finally { busy = false; lock(); }
  });
});

// ---------- main button ----------
function lock() {
  $('goBtn').disabled = busy || !supported;
  $('solBtn').disabled = busy || !supported;
  $('spV').disabled = busy || !supported; $('spG').disabled = busy || !supported; $('spAI').disabled = busy || !supported; $('spM').disabled = busy || !supported; $('spUp').disabled = busy || !supported; $('spDn').disabled = busy || !supported; $('spR').disabled = busy || !supported; $('spH').disabled = busy || !supported;
  document.querySelectorAll('.tbtn').forEach(b => { b.disabled = busy || !supported; });
  undoPaint(); opPaint();
  ['docxBtn', 'numDel', 'wAuto', 'wUntag', 'wClear', 'wMark', 'wUnmark'].forEach(k => { if ($(k)) $(k).disabled = busy || !supported; });
}
$('goMenu').addEventListener('click', () => { menu(false); if (!$('goBtn').disabled) $('goBtn').click(); });
$('goBtn').addEventListener('click', async () => {
  if (busy || !supported) return;
  busy = true; lock(); res.innerHTML = '';
  await snapOp(await targetIds().catch(() => []));
  try { await doConvert(); }
  catch (e) { prog(null); say(L('حدث خطأ: ', 'Error: ') + errText(e)); }
  finally { busy = false; lock(); }
});

// tabs
function setTab(t) {
  document.querySelectorAll('#tabs button, #wtabs button').forEach(b => b.setAttribute('aria-selected', String(b.dataset.tab === t)));
  document.querySelectorAll('[data-pane]').forEach(s => { s.hidden = s.dataset.pane !== t; });
  save(isWord ? 'ur-wtab' : 'ur-tab', t);
  if (t === 'wrev' && supported) reviewList().catch(() => {});
}
$('tabs').addEventListener('click', e => { const b = e.target.closest('button[data-tab]'); if (b) setTab(b.dataset.tab); });
$('wtabs').addEventListener('click', e => { const b = e.target.closest('button[data-tab]'); if (b) setTab(b.dataset.tab); });
setTab((t => t === 'conv' || t === 'spc' || t === 'set' || t === 'ins' ? 'obj' : t)(load('ur-tab', 'obj')));   // «أدوات» removed (Zaher 2026-12-21): PowerPoint opens «تنسيق وإدراج»  // the old تحويل and تنسيق المسافات tabs are now inside تنسيق; الحلول is inside أدوات
// language
function applyLang() {
  document.documentElement.lang = lang; document.documentElement.dir = lang === 'en' ? 'ltr' : 'rtl';
  document.querySelectorAll('[data-en]').forEach(el => { if (el.dataset.ar == null) el.dataset.ar = el.textContent; el.textContent = lang === 'en' ? el.dataset.en : el.dataset.ar; });
  document.querySelectorAll('[data-en-title]').forEach(el => { el.title = lang === 'en' ? el.dataset.enTitle : el.dataset.arTitle; });
  $('langBtn').textContent = lang === 'en' ? 'ع' : 'EN';
  buildRoleList(); buildSolRoles(); buildWordRoles(); solLabel(); lock(); if (!isWord) solWatch();
  if (isWord && supported && !$('wlist').closest('[data-pane]').hidden) reviewList().catch(() => {});
}
$('langBtn').addEventListener('click', () => { lang = lang === 'en' ? 'ar' : 'en'; save('ur-lang', lang); applyLang(); say(''); res.innerHTML = ''; });   // result lines were written in the old language

// ---------- menu / about ----------
function menu(o) { $('appMenu').hidden = !o; $('menuBtn').setAttribute('aria-expanded', String(o)); }
$('menuBtn').addEventListener('click', e => { e.stopPropagation(); menu($('appMenu').hidden); });
document.addEventListener('click', e => { if (!$('appMenu').hidden && !e.target.closest('.appmenu')) menu(false); });
document.addEventListener('keydown', e => { if (e.key === 'Escape') { menu(false); $('modal').hidden = true; } });
function modal(t, html) { $('modalT').textContent = t; $('modalB').innerHTML = html; $('modal').hidden = false; }
$('modalX').addEventListener('click', () => { $('modal').hidden = true; });
$('modal').addEventListener('click', e => { if (e.target === $('modal')) $('modal').hidden = true; });
$('aboutBtn').addEventListener('click', () => {
  menu(false);
  modal(L('حول الأداة', 'About'), (lang === 'en'
    ? '<p>Restyles A4 slides into the UULA study-guide style with one click, and inserts the ready study-guide objects.</p><ul><li>UULA Sans font, 11pt text on the page grid</li><li>Headings, questions and answers in UULA colors</li><li>Full-width containers, tables and pictures in one style</li><li>Hide / show the solutions</li><li>In Word: tag the parts (question, solution, definition…), then insert the Word file into PowerPoint</li></ul><p>No content is deleted; only old decoration is removed.</p>'
    : '<p>تحوّل شرائح A4 إلى ستايل مذكرات علا بضغطة زر، وتضيف قوالب المذكرة الجاهزة.</p><ul><li>خط UULA Sans، والنص 11 على شبكة الصفحة</li><li>العناوين والأسئلة والإجابات بألوان علا</li><li>إطارات بعرض الصفحة، وجداول وصور بالشكل الموحّد</li><li>إخفاء الحلول وإظهارها</li><li>في الوورد: تمييز الأجزاء (سؤال، حل، تعريف…) ثم إدراج ملف الوورد في الباوربوينت</li></ul><p>لا يُحذف أي محتوى؛ تُحذف الزخارف القديمة فقط.</p>')
    + '<p class="foot" dir="ltr">Developed by <b>Zaher Alkablawi</b> · Version ' + VER + ' (' + BUILD + ')<br>© 2026 UULA. All rights reserved.</p>');
});


// ---------- updates (same method as UULA Arabic Math) ----------
(function () {
  const head = () => fetch('app.html?chk=' + Date.now(), { method: 'HEAD', cache: 'no-store' })
    .then(r => r.ok ? (r.headers.get('etag') || r.headers.get('last-modified')) : null).catch(() => null);
  let base = null, last = 0;
  const note = m => { if (busy) return; say(m); setTimeout(() => { if (status.textContent === m) say(''); }, 5000); };
  async function check(manual) {
    last = Date.now(); const t = await head();
    if (!base) { base = t; if (manual) note(t ? L('لديك آخر إصدار.', 'You have the latest version.') : L('تعذّر الاتصال.', 'Could not connect.')); return; }
    if (t && t !== base) { $('updBtn').hidden = false; if (manual) note(L('يوجد تحديث.', 'An update is available.')); }
    else if (manual) note(t ? L('لديك آخر إصدار.', 'You have the latest version.') : L('تعذّر الاتصال.', 'Could not connect.'));
  }
  head().then(t => { base = t; });
  setInterval(() => check(false), 60 * 60 * 1000);
  const soon = () => { if (Date.now() - last > 60 * 60 * 1000) check(false); };
  window.addEventListener('focus', soon); document.addEventListener('visibilitychange', () => { if (!document.hidden) soon(); });
  $('updBtn').addEventListener('click', () => { if (!busy) location.replace('app.html?v=' + Date.now()); });
  $('chkUpd').addEventListener('click', () => { menu(false); check(true); });
})();

// ---------- start ----------
$('appVer').textContent = VER + ' · ' + BUILD;
applyLang();
const ready = (window.Office && Office.onReady) ? Office.onReady() : Promise.resolve({});
ready.then(info => {
  if (info && info.host === Office.HostType.Word) {
    isWord = true; $('docxBtn').hidden = true;
    $('tabs').hidden = true; $('wtabs').hidden = false;
    let wt = load('ur-wtab', 'wtag'); if (!['wtag', 'wrev'].includes(wt)) wt = 'wtag';
    if (!Office.context.requirements.isSetSupported('WordApi', '1.3')) { setTab(wt); say(L('حدّث برنامج Word لاستخدام الأداة.', 'Update Word to use this tool.')); return; }
    supported = true; lock(); setTab(wt);
    return;
  }
  if (!window.PowerPoint || (info && info.host && info.host !== Office.HostType.PowerPoint)) { say(L('هذه الأداة تعمل داخل PowerPoint وWord فقط.', 'This tool works inside PowerPoint and Word only.')); return; }
  if (!Office.context.requirements.isSetSupported('PowerPointApi', '1.8')) { say(L('حدّث برنامج PowerPoint لاستخدام الأداة.', 'Update PowerPoint to use this tool.')); return; }
  supported = true; selCheck();
  const s = docSettings();
  if (s) {
    const st = s.get('urNumStart'); if (st) $('numStart').value = st;
    const md = readOpt('urMcqDir'); if (md) setMcqDir(md);
    const ol = readOpt('urObjLet'); if (ol) setObjLet(ol);
    const sj = readOpt('urSubject'); if (sj) setSubject(sj);
    const on = s.get('urNum'); $('numChk').checked = on === true;   // off by default (Zaher 2026-12-21): numbered at the end with «تحديث الأرقام الآن»
  }
  solLabel();
  lock();
});
})();
