// «المسافة فوق المحدد»: select shapes, press ⇕ and pick the N-th menu item (0: 1 row, 1: 2, 2: 3, 3: one more, 4: auto)
//   node tests/gap.js <file.pptx> <outdir> <pick> "@Shape" …
const { open, save, status, subject } = require('./common');
(async () => {
  const [file, outdir, pick, ...sels] = process.argv.slice(2);
  const { b, pg } = await open(file);
  await subject(pg, process.env.SUBJ || 'math');
  await pg.evaluate(s => { window.__selText = s; }, sels.filter(Boolean));
  await pg.click('#spG', { force: true });
  await pg.waitForSelector('.symmenu button');
  await pg.click('.symmenu button[data-i="' + pick + '"]');
  console.log(await status(pg, /تم|مضبوطة|حدّد|Error|خطأ/));
  await save(pg, outdir); await b.close();
})();
