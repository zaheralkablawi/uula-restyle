// Flip a table already on the slide with the direction switch (the table selected).
//   node tests/flip_only.js <file.pptx> <outdir> rtl|ltr ["@UULA Choice Table"]
const { open, save, status } = require('./common');
(async () => {
  const [file, outdir, to, sel] = process.argv.slice(2);
  const { b, pg } = await open(file);
  await pg.evaluate(s => { window.__selText = [s]; }, sel || '@UULA Choice Table');
  await pg.click('.dirseg:not(.letseg) button[data-v="' + to + '"]', { force: true });
  console.log(await status(pg, '\\.|!|:'));
  await save(pg, outdir); await b.close();
})();
