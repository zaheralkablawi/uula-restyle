// «إخفاء الحلول» then «إظهار الحلول» on the first slide; saves the hidden state (outdir/hidden) and the shown one (outdir/shown).
//   node tests/solutions.js <file.pptx> <outdir>
const { open, save, status } = require('./common');
const path = require('path');
(async () => {
  const [file, outdir] = process.argv.slice(2);
  const { b, pg } = await open(file);
  await pg.evaluate(() => { window.__selText = []; });
  // the «بدون إجابة» card on the subject page (2026-12-21: no «أدوات» tab)
  if (process.env.LINES) await pg.click('#solLines button[data-v="' + process.env.LINES + '"]');
  for (const step of ['hidden', 'shown']) {
    await pg.evaluate(() => { const s = window.__mock.slides; window.__mock.select([s[s.length - 1].id]); window.dispatchEvent(new Event('focus')); });
    await pg.waitForTimeout(300);
    await pg.click('#solBtn');
    console.log(step + ': ' + await status(pg, 'أُخفيت|ظهرت|لا توجد|لم أجد|تعذّر|hidden|shown'));
    await save(pg, path.join(outdir, step));
  }
  await b.close();
})();
