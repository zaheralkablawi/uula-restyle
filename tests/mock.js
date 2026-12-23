// A small fake of the PowerPoint JS API, backed by real single-slide packages (for testing app.js end to end)
window.__mock = (() => {
  const P = 'http://schemas.openxmlformats.org/presentationml/2006/main', A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  let nextId = 300;
  const slides = [];           // { id, zip, path, doc }
  let selected = [];
  const pending = [];
  const parse = s => new DOMParser().parseFromString(s, 'application/xml');
  async function addPkg(b64, at) {
    const zip = await JSZip.loadAsync(b64, { base64: true });
    const path = Object.keys(zip.files).find(n => /^ppt\/slides\/slide\d+\.xml$/.test(n));
    const doc = parse(await zip.file(path).async('string'));
    const s = { id: String(nextId++) + '#', zip, path, doc };
    if (at == null) slides.push(s); else slides.splice(at, 0, s);
    return s;
  }
  const E = 12700;
  const SHAPES = ['sp', 'pic', 'cxnSp', 'graphicFrame', 'grpSp', 'AlternateContent', 'contentPart'];
  function coreOf(el) { if (el.localName !== 'AlternateContent') return el; const ch = el.firstElementChild; return ch ? ch.firstElementChild : el; }

  // text editing like PowerPoint: ranges over characters (paragraphs end with one character), fonts per range
  function mockText(c, o) {
    const doc = c.ownerDocument;
    const body = [...c.children].find(x => x.localName === 'txBody');
    const bp = () => body && [...body.children].find(x => x.localName === 'bodyPr');
    const paras = () => body ? [...body.children].filter(x => x.localName === 'p') : [];
    const chars = () => { const out = []; paras().forEach((p, pi) => { for (const r of [...p.children]) { if (r.localName === 'r') { const t = [...r.children].find(x => x.localName === 't'); for (const ch of (t ? t.textContent : '')) out.push({ p, pi, ch, rPr: [...r.children].find(x => x.localName === 'rPr') }); } else if (r.localName === 'br') out.push({ p, pi, ch: '\v', br: true }); } if (pi < paras().length - 1) out.push({ p, pi, ch: '\r', end: true }); }); return out; };
    const rewrite = (list, fn) => {
      // split every paragraph into one-character runs, change some, then merge equal neighbours
      const all = chars();
      list.forEach(k => { const x = all[k]; if (x && !x.end && !x.br) { x.rPr = x.rPr ? x.rPr.cloneNode(true) : doc.createElementNS(A, 'a:rPr'); fn(x.rPr); } });
      for (const p of paras()) {
        const mine = all.filter(x => x.p === p && !x.end);
        [...p.children].filter(x => x.localName === 'r' || x.localName === 'br').forEach(x => p.removeChild(x));
        const endPr = [...p.children].find(x => x.localName === 'endParaRPr');
        let last = null, lastKey = null;
        for (const x of mine) {
          if (x.br) { const b = doc.createElementNS(A, 'a:br'); p.insertBefore(b, endPr || null); last = null; continue; }
          const key = x.rPr ? new XMLSerializer().serializeToString(x.rPr) : '';
          if (last && key === lastKey) { last.t.textContent += x.ch; continue; }
          const r = doc.createElementNS(A, 'a:r'); if (x.rPr) r.appendChild(x.rPr.cloneNode(true));
          const t = doc.createElementNS(A, 'a:t'); t.textContent = x.ch; r.appendChild(t); p.insertBefore(r, endPr || null);
          last = { t }; lastKey = key;
        }
      }
    };
    const setFill = (pr, col) => { [...pr.children].filter(x => /Fill$/.test(x.localName)).forEach(x => pr.removeChild(x)); const f = doc.createElementNS(A, 'a:solidFill'), k = doc.createElementNS(A, 'a:srgbClr'); k.setAttribute('val', col.replace('#', '').toUpperCase()); f.appendChild(k); const before = [...pr.children].find(x => /^(effectLst|highlight|latin|ea|cs|sym)$/.test(x.localName)); pr.insertBefore(f, before || null); };
    const setFace = (pr, tag, v) => { let e = [...pr.children].find(x => x.localName === tag); if (!e) { e = doc.createElementNS(A, 'a:' + tag); const order = ['latin', 'ea', 'cs', 'sym']; const after = [...pr.children].find(x => order.indexOf(x.localName) > order.indexOf(tag)); pr.insertBefore(e, after || null); } e.setAttribute('typeface', v); };
    const range = (start, len) => {
      const idx = () => { const out = []; const n = len == null ? chars().length - start : len; for (let k = start; k < start + n; k++) out.push(k); return out; };
      return {
        get text() { return chars().map(x => x.ch).join('').slice(start, len == null ? undefined : start + len); },
        set text(v) { const ts = c.getElementsByTagNameNS(A, 't'); if (ts[0]) { ts[0].textContent = v; for (let k = 1; k < ts.length; k++) ts[k].textContent = ''; } else { const p0 = c.getElementsByTagNameNS(A, 'p')[0]; if (p0) { const r = doc.createElementNS(A, 'a:r'), t = doc.createElementNS(A, 'a:t'); t.textContent = v; r.appendChild(doc.createElementNS(A, 'a:rPr')); r.appendChild(t); const e = [...p0.children].find(x => x.localName === 'endParaRPr'); p0.insertBefore(r, e || null); } } },
        load() { return this; },
        getSubstring(a, b) { return range(start + a, b); },
        font: {
          set size(v) { rewrite(idx(), pr => pr.setAttribute('sz', String(Math.round(v * 100)))); },
          // read back like PowerPoint: the first character's value (the spacing test needs the size of a lesson name)
          get size() { const x = chars().slice(start, len == null ? undefined : start + len).find(x => x.ch.trim() && x.rPr && x.rPr.getAttribute('sz')); if (x) return +x.rPr.getAttribute('sz') / 100; const d = body && [...body.getElementsByTagNameNS(A, 'defRPr')].find(e => e.getAttribute('sz')); return d ? +d.getAttribute('sz') / 100 : null; },
          get bold() { const x = chars().slice(start).find(x => x.ch.trim()); return !!(x && x.rPr && x.rPr.getAttribute('b') === '1'); },
          get name() { const x = chars().slice(start).find(x => x.ch.trim() && x.rPr); const f = x && [...x.rPr.children].find(e => e.localName === 'cs' || e.localName === 'latin'); return f ? f.getAttribute('typeface') : null; },
          set bold(v) { rewrite(idx(), pr => v ? pr.setAttribute('b', '1') : pr.removeAttribute('b')); },
          set italic(v) { rewrite(idx(), pr => v ? pr.setAttribute('i', '1') : pr.removeAttribute('i')); },
          set color(v) { rewrite(idx(), pr => setFill(pr, v)); },
          set name(v) { rewrite(idx(), pr => { setFace(pr, 'latin', v); if (window.__fontCs !== false) setFace(pr, 'cs', v); }); }
        },
        paragraphFormat: {
          set horizontalAlignment(v) { const ps = new Set(chars().slice(start, len == null ? undefined : start + len).map(x => x.p)); ps.forEach(p => { let pr = [...p.children].find(x => x.localName === 'pPr'); if (!pr) { pr = doc.createElementNS(A, 'a:pPr'); p.insertBefore(pr, p.firstChild); } pr.setAttribute('algn', { Left: 'l', Right: 'r', Center: 'ctr', Justify: 'just' }[v] || 'l'); }); },
          bulletFormat: { set visible(v) { const ps = new Set(chars().slice(start, len == null ? undefined : start + len).map(x => x.p)); ps.forEach(p => { let pr = [...p.children].find(x => x.localName === 'pPr'); if (!pr) { pr = doc.createElementNS(A, 'a:pPr'); p.insertBefore(pr, p.firstChild); } if (!v) { [...pr.children].filter(x => /^bu(Char|AutoNum|None)$/.test(x.localName)).forEach(x => pr.removeChild(x)); pr.appendChild(doc.createElementNS(A, 'a:buNone')); } }); } }
        }
      };
    };
    const bset = (a, v) => { const b = bp(); if (b) b.setAttribute(a, String(v)); };
    return {
      load() { return this; },
      set wordWrap(v) { bset('wrap', v ? 'square' : 'none'); },
      set leftMargin(v) { bset('lIns', Math.round(v * E)); }, set rightMargin(v) { bset('rIns', Math.round(v * E)); },
      set topMargin(v) { bset('tIns', Math.round(v * E)); }, set bottomMargin(v) { bset('bIns', Math.round(v * E)); },
      get bottomMargin() { const b = bp(); return b && b.hasAttribute('bIns') ? +b.getAttribute('bIns') / E : 3.6; },
      get topMargin() { const b = bp(); return b && b.hasAttribute('tIns') ? +b.getAttribute('tIns') / E : 3.6; },
      set verticalAlignment(v) { bset('anchor', { Top: 't', Middle: 'ctr', Bottom: 'b' }[v] || 't'); },
      set autoSizeSetting(v) {
        const b = bp(); if (b) { [...b.children].filter(x => /AutoFit$|Autofit$/.test(x.localName)).forEach(x => b.removeChild(x)); b.appendChild(doc.createElementNS(A, v === 'AutoSizeShapeToFitText' ? 'a:spAutoFit' : v === 'AutoSizeTextToFitShape' ? 'a:normAutofit' : 'a:noAutofit')); }
        if (v === 'AutoSizeShapeToFitText' && !window.__keepH) { const b2 = bp(), bi = b2 && b2.hasAttribute('bIns') ? +b2.getAttribute('bIns') / E - 3.6 : 0; const est = UR.util.estimateText(c, o.width * E) / E; o.height = est + Math.max(0, bi); }
      },
      textRange: range(0, null)
    };
  }
  function shapeObj(slide, el) {
    const c = coreOf(el);
    const cnv = c.getElementsByTagNameNS(P, 'cNvPr')[0];
    const xf = () => { const sp = [...c.children].find(x => /spPr|grpSpPr/.test(x.localName)); return c.localName === 'graphicFrame' ? [...c.children].find(x => x.localName === 'xfrm') : sp && [...sp.children].find(x => x.localName === 'xfrm'); };
    const get = (tag, attr) => { const x = xf(); const n = x && [...x.children].find(y => y.localName === tag); return n ? +n.getAttribute(attr) / E : 0; };
    const set = (tag, attr, v) => { const x = xf(); const n = x && [...x.children].find(y => y.localName === tag); if (n) n.setAttribute(attr, String(Math.round(v * E))); };
    const textLen = () => [...c.getElementsByTagNameNS(A, 't')].map(t => t.textContent).join('').length;
    const o = {
      get id() { return cnv.getAttribute('id'); },
      get name() { return cnv.getAttribute('name'); }, set name(v) { cnv.setAttribute('name', v); },
      get type() { const t = c.localName; if (t === 'sp') return c.getElementsByTagNameNS(P, 'cNvSpPr')[0] && c.getElementsByTagNameNS(P, 'cNvSpPr')[0].getAttribute('txBox') === '1' ? 'TextBox' : 'GeometricShape'; return { pic: 'Image', graphicFrame: 'Table', grpSp: 'Group', cxnSp: 'Line' }[t] || t; },
      get fill() { const sp = [...c.children].find(x => x.localName === 'spPr'); const f = sp && [...sp.children].find(x => /Fill$/.test(x.localName)); return { type: f ? (f.localName === 'solidFill' ? 'Solid' : f.localName === 'gradFill' ? 'Gradient' : 'NoFill') : 'NoFill', foregroundColor: (() => { const k = f && f.localName === 'solidFill' && [...f.children].find(x => x.localName === 'srgbClr'); return k ? '#' + k.getAttribute('val') : ''; })(), load() { return this; },
        setSolidColor(col) { const sp = [...c.children].find(x => x.localName === 'spPr'); [...sp.children].filter(x => /Fill$/.test(x.localName)).forEach(x => sp.removeChild(x)); const f = c.ownerDocument.createElementNS(A, 'a:solidFill'); const k = c.ownerDocument.createElementNS(A, 'a:srgbClr'); k.setAttribute('val', col.replace('#', '')); f.appendChild(k); const ln = [...sp.children].find(x => x.localName === 'ln'); sp.insertBefore(f, ln || null); },
        clear() { const sp = [...c.children].find(x => x.localName === 'spPr'); [...sp.children].filter(x => /Fill$/.test(x.localName)).forEach(x => sp.removeChild(x)); const n = c.ownerDocument.createElementNS(A, 'a:noFill'); const ln = [...sp.children].find(x => x.localName === 'ln'); sp.insertBefore(n, ln || null); },
        set transparency(v) { const k = c.getElementsByTagNameNS(A, 'srgbClr')[0]; if (k) { const a = c.ownerDocument.createElementNS(A, 'a:alpha'); a.setAttribute('val', String(Math.round((1 - v) * 100000))); k.appendChild(a); } } }; },
      get lineFormat() { return { set color(v) { const ln = c.getElementsByTagNameNS(A, 'ln')[0]; const k = ln && ln.getElementsByTagNameNS(A, 'srgbClr')[0]; if (k) k.setAttribute('val', v.replace('#', '')); }, set weight(v) { const ln = c.getElementsByTagNameNS(A, 'ln')[0]; if (ln) ln.setAttribute('w', String(Math.round(v * 12700))); }, set visible(v) { if (!v) { let ln = c.getElementsByTagNameNS(A, 'ln')[0]; if (!ln) { const sp = [...c.children].find(x => x.localName === 'spPr'); if (sp) { ln = c.ownerDocument.createElementNS(A, 'a:ln'); sp.appendChild(ln); } } if (ln) { while (ln.firstChild) ln.removeChild(ln.firstChild); ln.appendChild(c.ownerDocument.createElementNS(A, 'a:noFill')); } } } }; },
      get left() { return get('off', 'x'); }, set left(v) { set('off', 'x', v); },
      get top() { return get('off', 'y'); }, set top(v) { set('off', 'y', v); },
      get width() { return get('ext', 'cx'); }, set width(v) { set('ext', 'cx', v); },
      get height() { return get('ext', 'cy'); }, set height(v) { set('ext', 'cy', v); },
      load() { return o; },
      delete() { el.parentNode && el.parentNode.removeChild(el); },
      get textFrame() { return mockText(c, o); }
    };
    return o;
  }
  function shapesOf(slide) {
    const tree = slide.doc.getElementsByTagNameNS(P, 'spTree')[0];
    const items = [...tree.children].filter(x => SHAPES.includes(x.localName)).map(el => shapeObj(slide, el));
    return {
      items, load() { return this; },
      getItem(id) { return items.find(s => s.id === id); },
      addLine(type, opt) {
        const xml = '<p:cxnSp xmlns:p="' + P + '" xmlns:a="' + A + '"><p:nvCxnSpPr><p:cNvPr id="' + (900 + tree.children.length) + '" name="Line"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(opt.left * E) + '" y="' + Math.round(opt.top * E) + '"/><a:ext cx="' + Math.round(opt.width * E) + '" cy="' + Math.round(opt.height * E) + '"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="6350"><a:solidFill><a:srgbClr val="D3D8E0"/></a:solidFill></a:ln></p:spPr></p:cxnSp>';
        const el = slide.doc.importNode(parse(xml).documentElement, true); tree.appendChild(el);
        const o = shapeObj(slide, el); Object.defineProperty(o, 'lineFormat', { value: { set color(v) {}, set weight(v) {} } }); return o;
      },
      addGroup(ids) {
        const els = ids.map(id => [...tree.children].find(x => { const n = x.getElementsByTagNameNS(P, 'cNvPr')[0]; return n && n.getAttribute('id') === id; })).filter(Boolean);
        const xml = '<p:grpSp xmlns:p="' + P + '" xmlns:a="' + A + '"><p:nvGrpSpPr><p:cNvPr id="' + (900 + tree.children.length) + '" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:grpSp>';
        const g = slide.doc.importNode(parse(xml).documentElement, true); tree.appendChild(g); els.forEach(e => g.appendChild(e));
        let x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity;
        els.forEach(e => { const o = e.getElementsByTagNameNS(A, 'off')[0], x = e.getElementsByTagNameNS(A, 'ext')[0]; if (!o) return; const ox = +o.getAttribute('x'), oy = +o.getAttribute('y'); x0 = Math.min(x0, ox); y0 = Math.min(y0, oy); x1 = Math.max(x1, ox + +x.getAttribute('cx')); y1 = Math.max(y1, oy + +x.getAttribute('cy')); });
        if (x0 < Infinity) { const gx = g.getElementsByTagNameNS(A, 'xfrm')[0]; const set = (n, a, v) => gx.getElementsByTagNameNS(A, n)[0].setAttribute(a, String(Math.round(v))); set('off', 'x', x0); set('off', 'y', y0); set('ext', 'cx', x1 - x0); set('ext', 'cy', y1 - y0); set('chOff', 'x', x0); set('chOff', 'y', y0); set('chExt', 'cx', x1 - x0); set('chExt', 'cy', y1 - y0); }
        return shapeObj(slide, g);
      },
      addGeometricShape(type, opt) {
        const xml = '<p:sp xmlns:p="' + P + '" xmlns:a="' + A + '"><p:nvSpPr><p:cNvPr id="' + (900 + tree.children.length) + '" name="Rect"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(opt.left * E) + '" y="' + Math.round(opt.top * E) + '"/><a:ext cx="' + Math.round(opt.width * E) + '" cy="' + Math.round(opt.height * E) + '"/></a:xfrm><a:prstGeom prst="' + ({ RoundRectangle: 'roundRect', Triangle: 'triangle' }[type] || 'rect') + '"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr><p:txBody><a:bodyPr anchor="ctr" lIns="0" rIns="0"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>';
        const el = slide.doc.importNode(parse(xml).documentElement, true); tree.appendChild(el);
        return shapeObj(slide, el);
      },
      addTextBox(text, opt) {
        const xml = '<p:sp xmlns:p="' + P + '" xmlns:a="' + A + '"><p:nvSpPr><p:cNvPr id="' + (900 + tree.children.length) + '" name="TextBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + Math.round(opt.left * E) + '" y="' + Math.round(opt.top * E) + '"/><a:ext cx="' + Math.round(opt.width * E) + '" cy="' + Math.round(opt.height * E) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1100"><a:solidFill><a:srgbClr val="A6A6A6"/></a:solidFill></a:rPr><a:t>' + text + '</a:t></a:r></a:p></p:txBody></p:sp>';
        const el = slide.doc.importNode(parse(xml).documentElement, true); tree.appendChild(el);
        return shapeObj(slide, el);
      }
    };
  }
  function slideObj(s) {
    return {
      get id() { return s.id; },
      get shapes() { return shapesOf(s); },
      tags: { add() {}, load() { return this; }, items: [] },
      exportAsBase64() {
        const r = { value: null };
        pending.push((async () => { s.zip.file(s.path, new TextEncoder().encode(new XMLSerializer().serializeToString(s.doc))); r.value = await s.zip.generateAsync({ type: 'base64' }); })());
        return r;
      },
      delete() { const i = slides.indexOf(s); if (i >= 0) slides.splice(i, 1); },
      setSelectedShapes(ids) { const names = shapesOf(s).items.filter(x => (ids || []).includes(x.id)).map(x => '@' + x.name); window.__selText = names.length ? names : []; }
    };
  }
  const col = list => ({ get items() { return list().map(slideObj); }, load() { return this; }, getItem(id) { const s = slides.find(x => x.id === id); if (!s) throw new Error('ItemNotFound ' + id); return slideObj(s); } });
  const presentation = {
    get slides() { return col(() => slides); },
    getSelectedSlides() { return col(() => slides.filter(s => selected.includes(s.id))); },
    setSelectedSlides(ids) { selected = ids.slice(); },
    getSelectedShapes() {
      const s = slides.find(x => selected.includes(x.id));
      // while typing in a box real PowerPoint gives no selected shape: window.__editing
      const items = s && !window.__editing ? shapesOf(s).items.filter(sh => (window.__selText || []).some(t => (t[0] === '@' && (sh.name || '').includes(t.slice(1))) || (sh.type === 'TextBox' || sh.type === 'GeometricShape') && sh.name && s.doc && [...s.doc.getElementsByTagNameNS(A, 't')].length && (function(){ const c = [...s.doc.getElementsByTagNameNS(P, 'cNvPr')].find(n => n.getAttribute('name') === sh.name); const sp = c && c.parentNode.parentNode; return sp && sp.textContent.includes(t); })())) : [];
      return { items, load() { return this; } };
    },
    // a part of a box's text selected: window.__textSel = { name, start, len } (by the box's name)
    getSelectedTextRange() {
      const q = window.__textSel; if (!q) throw new Error('InvalidSelection');
      const s = slides.find(x => selected.includes(x.id));
      const sh = s && shapesOf(s).items.find(x => (x.name || '').includes(q.name));
      if (!sh) throw new Error('InvalidSelection');
      return Object.assign(sh.textFrame.textRange.getSubstring(q.start, q.len), { isNullObject: false, start: q.start, length: q.len, getParentTextFrame: () => ({ getParentShape: () => sh }) });
    },
    insertSlidesFromBase64(b64, opt) {
      const i = slides.findIndex(s => s.id === (opt && opt.targetSlideId));
      pending.push((async () => { const s = await addPkg(b64, i >= 0 ? i + 1 : slides.length); })());
    }
  };
  const ctx = { presentation, async sync() { while (pending.length) await pending.shift(); } };
  window.PowerPoint = { run: async f => { const r = await f(ctx); await ctx.sync(); return r; } };
  const settings = {};
  window.Office = {
    HostType: { PowerPoint: 'PowerPoint' },
    CoercionType: { Text: 'text' },
    onReady: () => Promise.resolve({ host: 'PowerPoint' }),
    context: { requirements: { isSetSupported: () => true }, document: {
      // the cursor in a table cell (window.__cellCaret = { name, r, c }): the text goes into that cell, like PowerPoint
      // window.__cellSel = { name, r0, r1, c0, c1 }: cells selected (Mac: no text range); their text, row by row
      getSelectedDataAsync(opt, cb) {
        const q = window.__cellSel || window.__cellCaret, s = slides.find(x => selected.includes(x.id));
        if (!q) { cb({ status: 'failed' }); return; }
        if (!window.__cellSel) { cb({ status: 'succeeded', value: '' }); return; }
        const fr = [...s.doc.getElementsByTagNameNS(P, 'graphicFrame')].find(f => (f.getElementsByTagNameNS(P, 'cNvPr')[0].getAttribute('name') || '').includes(q.name));
        const rows = [...fr.getElementsByTagNameNS(A, 'tr')].slice(q.r0, q.r1 + 1).map(tr => [...tr.children].filter(x => x.localName === 'tc').slice(q.c0, q.c1 + 1).map(tc => tc.textContent).join('\t'));
        cb({ status: 'succeeded', value: rows.join('\n') });
      },
      setSelectedDataAsync(text, opt, cb) {
        // cells selected: like the Mac, the text REPLACES every selected cell's text (the bug of 2026-12-23)
        if (window.__cellSel) { const q = window.__cellSel, s = slides.find(x => selected.includes(x.id));
          const fr = [...s.doc.getElementsByTagNameNS(P, 'graphicFrame')].find(f => (f.getElementsByTagNameNS(P, 'cNvPr')[0].getAttribute('name') || '').includes(q.name));
          [...fr.getElementsByTagNameNS(A, 'tr')].slice(q.r0, q.r1 + 1).forEach(tr => [...tr.children].filter(x => x.localName === 'tc').slice(q.c0, q.c1 + 1).forEach(tc => [...tc.getElementsByTagNameNS(A, 't')].forEach(t => { t.textContent = text; })));
          cb({ status: 'succeeded' }); return; }
        const q = window.__cellCaret, s = slides.find(x => selected.includes(x.id));
        const fr = q && s && [...s.doc.getElementsByTagNameNS(P, 'graphicFrame')].find(f => (f.getElementsByTagNameNS(P, 'cNvPr')[0].getAttribute('name') || '').includes(q.name));
        const tr = fr && [...fr.getElementsByTagNameNS(A, 'tr')][q.r], tc = tr && [...tr.children].filter(x => x.localName === 'tc')[q.c];
        const p = tc && tc.getElementsByTagNameNS(A, 'p')[0];
        if (!p) { cb({ status: 'failed' }); return; }
        const r = s.doc.createElementNS(A, 'a:r'), t = s.doc.createElementNS(A, 'a:t'); t.textContent = text; r.appendChild(t);
        p.insertBefore(r, [...p.children].find(x => x.localName === 'endParaRPr') || null);
        cb({ status: 'succeeded' });
      },
      settings: { get: k => settings[k], set: (k, v) => { settings[k] = v; }, saveAsync() {} } } }
  };
  return {
    addPkg, slides,
    select(ids) { selected = ids; },
    async exportAll() { const out = []; for (const s of slides) { s.zip.file(s.path, new TextEncoder().encode(new XMLSerializer().serializeToString(s.doc))); out.push(await s.zip.generateAsync({ type: 'base64' })); } return out; }
  };
})();
