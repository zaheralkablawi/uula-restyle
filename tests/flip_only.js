// Flip a table already on the slide with the direction switch (the table selected).
//   node tests/flip_only.js <file.pptx> <outdir> rtl|ltr ["@UULA Choice Table"]
const { open, save, status, subject } = require('./common');
(async () => {
  const [file, outdir, to, sel] = process.argv.slice(2);
  const { b, pg } = await open(file);
  await subject(pg, 'math');
  await pg.evaluate(s => { window.__selText = [s]; }, sel || '@UULA Choice Table');
  for (let k = 0; k < 3 && await pg.getAttribute('.dirseg:not(.letseg)', 'data-v') !== to; k++) await pg.click('.dirseg:not(.letseg)', { force: true });
  console.log(await status(pg, '\\.|!|:'));
  await save(pg, outdir); await b.close();
})();
