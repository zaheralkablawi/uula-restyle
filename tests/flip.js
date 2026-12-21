// Convert with a table button, then flip the new table with the direction switch (the table selected).
//   node tests/flip.js <file.pptx> <outdir> tfTable|mcqTable <dir[,letters]> <flip rtl|ltr> ["@Shape" …]
const { open, save, status, subject } = require('./common');
(async () => {
  const [file, outdir, item, dir, to, ...sel] = process.argv.slice(2);
  const { b, pg } = await open(file);
  await subject(pg, 'math');
  const [d, l] = (dir || 'auto').split(',');
  if (d && d !== 'auto') for (let k = 0; k < 3 && await pg.getAttribute('.dirseg:not(.letseg)', 'data-v') !== d; k++) await pg.click('.dirseg:not(.letseg)', { force: true });
  if (l && l !== 'auto') for (let k = 0; k < 3 && await pg.getAttribute('.letseg', 'data-v') !== l; k++) await pg.click('.letseg', { force: true });
  await pg.evaluate(s => { window.__selText = s; }, sel);
  await pg.click('.tbtn[data-item="' + item + '"]', { force: true });
  console.log(await status(pg, '\\.|!|:'));
  await pg.evaluate(() => { window.__selText = ['@UULA ']; });
  await pg.evaluate(s => { window.__selText = [s]; }, item === 'tfTable' ? '@UULA True False Table' : '@UULA Choice Table');
  for (let k = 0; k < 3 && await pg.getAttribute('.dirseg:not(.letseg)', 'data-v') !== to; k++) await pg.click('.dirseg:not(.letseg)', { force: true });
  console.log(await status(pg, '\\.|!|:'));
  await save(pg, outdir); await b.close();
})();
