// ✨ AI spacing with a fake AI: turns the button on in ☰, saves a Claude key, answers the request with the tool's own
// guess («guess») except the roles given here, then checks what ↕ did.
//   node tests/ai.js <file.pptx> <outdir> "Name=role" …        roles: lesson subtitle head question part other
//   BAD=1 → the AI answers with nonsense: nothing must move
const { open, save, status, subject } = require('./common');
(async () => {
  const [file, outdir, ...over] = process.argv.slice(2);
  const want = Object.fromEntries(over.map(x => x.split('=')));
  const { b, pg } = await open(file);
  let asked = null;
  await pg.route('https://api.anthropic.com/**', async r => {
    const body = JSON.parse(r.request().postData()), txt = body.messages[0].content;
    const list = JSON.parse(txt.slice(txt.indexOf('\n\n[') + 2));
    asked = list;
    const items = process.env.BAD ? [{ id: 'zz', role: 'nope' }] : list.map(o => ({ id: o.id, role: want[o.name] || o.guess || 'part' }));
    r.fulfill({ contentType: 'application/json', body: JSON.stringify({ stop_reason: 'end_turn', content: [{ type: 'text', text: JSON.stringify({ items }) }] }) });
  });
  await subject(pg, process.env.SUBJ || 'math');
  await pg.evaluate(() => { localStorage.setItem('ushp-prov', 'claude'); localStorage.setItem('ushp-key-claude', 'sk-test'); });
  console.log('hidden before:', await pg.$eval('#spAI', e => e.hidden));
  await pg.click('#menuBtn'); await pg.click('#aiToggle');
  console.log('hidden after:', await pg.$eval('#spAI', e => e.hidden));
  await pg.click('#spAI', { force: true });
  console.log(await status(pg, /تم|مضبوطة|✨ .*(غير|خطأ|Error|رفض)|خطأ/));
  if (asked) console.log('sent:', asked.map(o => o.name + ':' + (o.guess || '-')).join(' '));
  console.log('result:', (await pg.textContent('#res')).trim());
  await save(pg, outdir); await b.close();
})();
