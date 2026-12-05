// The spacing buttons in turn: ↕ (twice, it must not drift), then «توزيع»; saves the result.
//   node tests/spacing.js <file.pptx> <outdir>
const { open, save, status } = require('./common');
(async () => {
  const [file, outdir] = process.argv.slice(2);
  const { b, pg } = await open(file);
  await pg.evaluate(() => { window.__selText = []; });
  for (const btn of ['#spV', '#spV', '#spD']) { await pg.click(btn, { force: true }); console.log(btn + ': ' + await status(pg, 'تم|خطأ|أكبر|تعذّر|وُزّعت|لا توجد')); }
  await save(pg, outdir); await b.close();
})();
