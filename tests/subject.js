// Choose a subject from the subject switch, then press one of its buttons on the first slide.
//   node tests/subject.js <file.pptx> <outdir> <subject> <button id> ["@Shape name" …] [--part=Name:start:len]
// e.g. node tests/subject.js tests/fixtures/subjects.pptx /tmp/out chemistry cFormula @Chem
//      node tests/subject.js tests/fixtures/subjects.pptx /tmp/out physics pGivens @Phys --part=Phys:27:3
//      no @Shape = nothing selected (a button that inserts); --pick=N chooses the N-th symbol of «رموز إسلامية»
const { open, save, status } = require('./common');
(async () => {
  const args = process.argv.slice(2);
  const part = (args.find(a => a.startsWith('--part=')) || '').slice(7);
  const pick = (args.find(a => a.startsWith('--pick=')) || '').slice(7), editing = args.includes('--editing');
  const cell = (args.find(a => a.startsWith('--cell=')) || '').slice(7);
  const cells = (args.find(a => a.startsWith('--cells=')) || '').slice(8);   // --cells=Name:r0:r1:c0:c1: cells selected (Mac)   // --cell=Name:row:col: the cursor in a table cell (Mac: no text range)
  const [file, outdir, subject, item, ...sels] = args.filter(a => !a.startsWith('--part=') && !a.startsWith('--pick=') && !a.startsWith('--cell=') && !a.startsWith('--cells=') && a !== '--editing');
  const { b, pg } = await open(file);
  await pg.evaluate(([s, e]) => { window.__selText = s; window.__editing = e; }, [sels.filter(Boolean), editing]);   // --editing: typing in the box (no shape selected)
  if (cells) { const [name, r0, r1, c0, c1] = cells.split(':'); await pg.evaluate(q => { window.__cellSel = q; }, { name, r0: +r0, r1: +r1, c0: +c0, c1: +c1 }); }
  if (cell) { const [name, r, c] = cell.split(':'); await pg.evaluate(q => { window.__cellCaret = q; }, { name, r: +r, c: +c }); }
  if (part) { const [name, start, len] = part.split(':'); await pg.evaluate(q => { window.__textSel = q; }, { name, start: +start, len: +len }); }
  await pg.click('#subjBtn');
  await pg.click('#subjMenu button[data-subj="' + subject + '"]');
  await pg.evaluate(() => { document.getElementById('status').textContent = ''; });
  await pg.click('.tbtn[data-sitem="' + item + '"], .tbtn[data-item="' + item + '"]', { force: true });
  if (pick) await pg.click('.symmenu button[data-i="' + pick + '"]');
  console.log(await status(pg, '.'));
  await save(pg, outdir); await b.close();
})();
