// Press one button of «تنسيق وإدراج» on the first slide, optionally with a shape selected (by name: @Name, or by text).
//   node tests/press.js <file.pptx> <outdir> <data-item> ["@Shape name" | "text in it"] … (several: several selected)
// PICK=N chooses the N-th item of the button's menu (e.g. the note heading).
// e.g. node tests/press.js tests/fixtures/blank_uula.pptx /tmp/out ab
//      node tests/press.js tests/fixtures/choices.pptx /tmp/out correct "@TextBox 1"
const { open, save, status, subject } = require('./common');
(async () => {
  const [file, outdir, item, ...sels] = process.argv.slice(2);
  const { b, pg } = await open(file);
  await subject(pg, process.env.SUBJ || 'math');
  await pg.evaluate(s => { window.__selText = s; }, sels.filter(Boolean));
  await pg.click('.tbtn[data-item="' + item + '"]', { force: true });
  if (process.env.PICK) { await pg.waitForSelector('.symmenu button'); await pg.click('.symmenu button[data-i="' + process.env.PICK + '"]'); }   // a button with a menu (note heading…)
  console.log(await status(pg, '.'));
  await save(pg, outdir); await b.close();
})();
