// A press that changes nothing must not need its own ↶ (Design test 2026-12-22):
//   node tests/undo_noop.js <file.pptx> <outdir> <subject> <button id>
// presses the button twice (the second changes nothing), then ↶ once: the slide is back as before the first press
const { open, save, status } = require('./common');
(async () => {
  const [file, outdir, subject, item] = process.argv.slice(2);
  const { b, pg } = await open(file);
  await pg.click('#subjBtn'); await pg.click('#subjMenu button[data-subj="' + subject + '"]');
  const press = async () => { await pg.evaluate(() => { document.getElementById('status').textContent = ''; }); await pg.click('.tbtn[data-sitem="' + item + '"], .tbtn[data-item="' + item + '"]', { force: true }); return status(pg, '.'); };
  console.log('1:', await press()); console.log('2:', await press());
  await pg.evaluate(() => { document.getElementById('status').textContent = ''; }); await pg.click('#opUndo'); console.log('undo:', await status(pg, '.'));
  await save(pg, outdir); await b.close();
})();
