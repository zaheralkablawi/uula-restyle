// The spacing buttons in turn: ↕ (twice, it must not drift), then «توزيع»; saves the result.
//   node tests/spacing.js <file.pptx> <outdir>   (↔ then ↕ twice; «توزيع» hidden since 2026-12-21)
const { open, save, status } = require('./common');
(async () => {
  const [file, outdir] = process.argv.slice(2);
  const { b, pg } = await open(file);
  await pg.evaluate(() => { window.__selText = []; });
  for (const btn of ['#spH', '#spV', '#spV']) { await pg.click(btn, { force: true }); console.log(btn + ': ' + await status(pg, 'تم|خطأ|أكبر|تعذّر|وُزّعت|لا توجد|مضبوطة')); }
  await save(pg, outdir); await b.close();
})();
