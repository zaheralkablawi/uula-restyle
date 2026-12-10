// «صح وخطأ» / «اختيار بجدول» on the first slide, optionally with shapes selected (by name: @Name, or by text).
//   node tests/objective.js <file.pptx> <outdir> tfTable|mcqTable [dir[,letters]: auto|rtl|ltr , auto|ar|lat] ["@Shape 1" "@Shape 2" …]
const { open, save, status } = require('./common');
(async () => {
  const [file, outdir, item, dir, ...sel] = process.argv.slice(2);
  const { b, pg } = await open(file);
  const [d, l] = (dir || 'auto').split(',');
  if (d && d !== 'auto') await pg.click('.dirseg:not(.letseg) button[data-v="' + d + '"]', { force: true });
  if (l && l !== 'auto') await pg.click('.letseg button[data-v="' + l + '"]', { force: true });
  await pg.evaluate(s => { window.__selText = s; }, sel);
  await pg.click('.tbtn[data-item="' + item + '"]', { force: true });
  console.log(await status(pg, '\\.|!|:'));
  await save(pg, outdir); await b.close();
})();
