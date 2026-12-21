// «صح وخطأ» / «اختيار بجدول» on the first slide, optionally with shapes selected (by name: @Name, or by text).
//   node tests/objective.js <file.pptx> <outdir> tfTable|mcqTable [dir[,letters]: auto|rtl|ltr , auto|ar|lat] ["@Shape 1" "@Shape 2" …]
const { open, save, status, subject } = require('./common');
(async () => {
  const [file, outdir, item, dir, ...sel] = process.argv.slice(2);
  const { b, pg } = await open(file);
  await subject(pg, 'math');
  const [d, l] = (dir || 'auto').split(',');
  if (d && d !== 'auto') for (let k = 0; k < 3 && await pg.getAttribute('.dirseg:not(.letseg)', 'data-v') !== d; k++) await pg.click('.dirseg:not(.letseg)', { force: true });
  if (l && l !== 'auto') for (let k = 0; k < 3 && await pg.getAttribute('.letseg', 'data-v') !== l; k++) await pg.click('.letseg', { force: true });
  await pg.evaluate(s => { window.__selText = s; }, sel);
  await pg.click('.tbtn[data-item="' + item + '"]', { force: true });
  console.log(await status(pg, '\\.|!|:'));
  await save(pg, outdir); await b.close();
})();
