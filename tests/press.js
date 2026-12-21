// Press one button of «تنسيق وإدراج» on the first slide, optionally with a shape selected (by name: @Name, or by text).
//   node tests/press.js <file.pptx> <outdir> <data-item> ["@Shape name" | "text in it"] … (several: several selected)
// e.g. node tests/press.js tests/fixtures/blank_uula.pptx /tmp/out ab
//      node tests/press.js tests/fixtures/choices.pptx /tmp/out correct "@TextBox 1"
const { open, save, status, subject } = require('./common');
(async () => {
  const [file, outdir, item, ...sels] = process.argv.slice(2);
  const { b, pg } = await open(file);
  await subject(pg, process.env.SUBJ || 'math');
  await pg.evaluate(s => { window.__selText = s; }, sels.filter(Boolean));
  await pg.click('.tbtn[data-item="' + item + '"]', { force: true });
  console.log(await status(pg, '.'));
  await save(pg, outdir); await b.close();
})();
