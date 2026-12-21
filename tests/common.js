// Shared setup for the browser tests: opens build/app.html in Chrome with tests/mock.js in place of office.js
// (a fake PowerPoint that keeps the slides as XML), loads a .pptx and returns the page.
const fs = require('fs'), path = require('path');
const { chromium } = require(process.env.PLAYWRIGHT || '/opt/npm-tools/node_modules/playwright');
const APP = path.join(__dirname, '..', 'build', 'app.html');
async function open(file) {
  const b = await chromium.launch({ executablePath: process.env.CHROME || '/usr/bin/google-chrome', args: ['--no-sandbox'] });
  const pg = await b.newPage({ viewport: { width: 520, height: 1000 } });
  pg.on('pageerror', e => console.log('[pageerror]', e.message));
  if (process.env.CONSOLE) pg.on('console', m => console.log('[console]', m.text()));
  await pg.route('https://appsforoffice.microsoft.com/**', r => r.fulfill({ body: fs.readFileSync(path.join(__dirname, 'mock.js'), 'utf8'), contentType: 'text/javascript' }));
  await pg.goto('file://' + APP);
  await pg.evaluate(x => window.__mock.addPkg(x), fs.readFileSync(file).toString('base64'));
  await pg.evaluate(() => window.__mock.select([window.__mock.slides[0].id]));
  return { b, pg };
}
async function save(pg, outdir) {
  fs.mkdirSync(outdir, { recursive: true });
  const out = await pg.evaluate(() => window.__mock.exportAll());
  out.forEach((x, k) => fs.writeFileSync(path.join(outdir, 's' + String(k + 1).padStart(2, '0') + '.pptx'), Buffer.from(x, 'base64')));
}
async function status(pg, re) {
  await pg.waitForFunction(r => new RegExp(r).test(document.getElementById('status').textContent), re, { timeout: 30000 });
  const t = (await pg.textContent('#status')).trim();
  await pg.evaluate(() => { document.getElementById('status').textContent = ''; });
  return t;
}
// choose a subject in the subject switch (the objective tables are in the Math card, SG 4.4 p.124–125)
async function subject(pg, id) {
  await pg.click('#subjBtn'); await pg.click('#subjMenu button[data-subj="' + id + '"]');
  await pg.evaluate(() => { document.getElementById('status').textContent = ''; });
}
module.exports = { open, save, status, subject };
