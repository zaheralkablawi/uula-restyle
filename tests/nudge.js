// ▲ ▼: select shapes and press ▲ (up) or ▼ (down) n times
//   node tests/nudge.js <file.pptx> <outdir> up|down <n> "@Shape" …
const { open, save, status, subject } = require('./common');
(async () => {
  const [file, outdir, dir, n, ...sels] = process.argv.slice(2);
  const { b, pg } = await open(file);
  await subject(pg, process.env.SUBJ || 'math');
  await pg.evaluate(s => { window.__selText = s; }, sels.filter(Boolean));
  for (let k = 0; k < +n; k++) { await pg.click(dir === 'up' ? '#spUp' : '#spDn', { force: true }); console.log(await status(pg, /المسافة|تم|خطأ|Error/).catch(() => 'toast: ' + (document => '')())); }
  await save(pg, outdir); await b.close();
})();
