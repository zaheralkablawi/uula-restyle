// Convert with a table button, then flip the new table with the direction switch (the table selected).
//   node tests/flip.js <file.pptx> <outdir> tfTable|mcqTable <dir[,letters]> <flip rtl|ltr> ["@Shape" …]
const { open, save, status } = require('./common');
(async () => {
  const [file, outdir, item, dir, to, ...sel] = process.argv.slice(2);
  const { b, pg } = await open(file);
  const [d, l] = (dir || 'auto').split(',');
  if (d && d !== 'auto') await pg.click('.dirseg:not(.letseg) button[data-v="' + d + '"]', { force: true });
  if (l && l !== 'auto') await pg.click('.letseg button[data-v="' + l + '"]', { force: true });
  await pg.evaluate(s => { window.__selText = s; }, sel);
  await pg.click('.tbtn[data-item="' + item + '"]', { force: true });
  console.log(await status(pg, '\\.|!|:'));
  await pg.evaluate(() => { window.__selText = ['@UULA ']; });
  await pg.evaluate(s => { window.__selText = [s]; }, item === 'tfTable' ? '@UULA True False Table' : '@UULA Choice Table');
  await pg.click('.dirseg:not(.letseg) button[data-v="' + to + '"]', { force: true });
  console.log(await status(pg, '\\.|!|:'));
  await save(pg, outdir); await b.close();
})();
