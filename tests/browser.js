// Tests dans un vrai navigateur (Playwright) : npm run test:browser
// Piloter l'interface réelle, enregistrer, rouvrir et vérifier les fichiers produits.
const path = require('path');
const fs = require('fs');
const os = require('os');
const { chromium } = require('playwright');

const SRC = path.join(__dirname, '../src');
let JSZIP;
try { JSZIP = require.resolve('jszip/dist/jszip.min.js', { paths: [path.join(__dirname, '..')] }); } catch (e) { JSZIP = '/opt/npm-tools/node_modules/jszip/dist/jszip.min.js'; }
const OUT = process.env.TEST_OUT || fs.mkdtempSync(path.join(os.tmpdir(), 'officesuite-'));

function page(scripts) {
  const file = path.join(OUT, 'harness-' + scripts.join('-').replace(/\W+/g, '_') + '.html');
  fs.writeFileSync(file, `<!doctype html><meta charset="utf-8"><link rel="stylesheet" href="file://${SRC}/style.css"><body data-type="x"><div id="app"><div id="root" class="editor"></div></div>` +
    [JSZIP, ...['common/ui.js', 'common/ooxml.js', ...scripts].map((s) => path.join(SRC, s))].map((s) => `<script src="file://${s}"></script>`).join(''));
  return 'file://' + file;
}
let failed = 0;
const check = (name, ok, extra = '') => { if (!ok) failed++; console.log(ok ? 'ok  ' : 'FAIL', name, ok ? '' : extra); };

(async () => {
  const browser = await chromium.launch();
  const ctx = await browser.newContext({ viewport: { width: 1400, height: 900 }, acceptDownloads: true });
  const pg = await ctx.newPage();
  pg.on('pageerror', (e) => { failed++; console.log('ERREUR PAGE', e.message); });
  const results = {};

  // ---------------- Texte ----------------
  await pg.goto(page(['word/extras.js', 'word/docx.js', 'word/editor.js']));
  await pg.evaluate(() => { document.body.dataset.type = 'word'; window.ed = WordApp.mount(document.getElementById('root'), { changed() {}, openLink() {}, fullscreen() {} }); });
  const tab = (n) => pg.click(`.tabs button[data-tab="${n}"]`);
  const btn = (t) => pg.click(`.panel:not([hidden]) button:text-is("${t}")`);
  const ok = () => pg.click('.backdrop button[type=submit]');
  const select = (word) => pg.evaluate((w) => {
    const body = document.querySelector('.doc-body'); body.focus();
    const walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) { const n = walker.currentNode, i = n.nodeValue.indexOf(w); if (i >= 0) { const r = document.createRange(); r.setStart(n, i); r.setEnd(n, i + w.length); const s = getSelection(); s.removeAllRanges(); s.addRange(r); return true; } }
    return false;
  }, word);
  const caretAfter = (word) => pg.evaluate((w) => {
    const body = document.querySelector('.doc-body'); body.focus();
    const walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) { const n = walker.currentNode, i = n.nodeValue.indexOf(w); if (i >= 0) { const r = document.createRange(); r.setStart(n, i + w.length); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); return true; } }
    return false;
  }, word);

  await pg.click('.doc-body');
  await pg.keyboard.type('Bonjour le monde. Deuxieme phrase. Fin.');
  await select('monde');
  await tab('Révision'); await btn('Nouveau commentaire');
  await pg.fill('.backdrop textarea', 'Un commentaire de test'); await ok();
  await caretAfter('. Deuxieme phrase.');
  await tab('Insertion'); await btn('Note de bas de page');
  await pg.fill('.backdrop textarea', 'Texte de la note'); await ok();
  await caretAfter('Fin.');
  await btn('Équation');
  await pg.fill('.backdrop textarea', '\\frac{a}{b}+x^2+\\sqrt{y}+\\sum_{i=1}^{n} i'); await ok();
  await btn('Zone de texte');
  await pg.fill('.backdrop textarea', 'Ma zone'); await ok();
  await tab('Mise en page'); await pg.selectOption('#cols-sel', '2');
  // suivi des modifications : frappe puis suppression
  await tab('Révision'); await btn('Suivi des modifications');
  await caretAfter('Deuxieme phrase.');
  await pg.keyboard.type(' ajout');
  await select('Bonjour');
  await pg.keyboard.press('Delete');
  const state = await pg.evaluate(() => ({
    html: document.querySelector('.doc-body').innerHTML,
    cmt: document.querySelectorAll('.cmt-s').length, fn: document.querySelectorAll('sup.fn').length, eq: document.querySelectorAll('.eq').length,
    shape: document.querySelectorAll('.shape').length, ins: document.querySelectorAll('ins.tc').length, del: document.querySelectorAll('del.tc').length,
    cols: document.querySelector('.doc-body').style.columnCount,
  }));
  check('commentaire inséré', state.cmt === 1, state.html);
  check('note de bas de page insérée', state.fn === 1);
  check('équation insérée', state.eq === 1);
  check('zone de texte insérée', state.shape === 1);
  check('deux colonnes', state.cols === '2');
  check('insertion suivie', state.ins === 1, state.html);
  check('suppression suivie', state.del === 1, state.html);
  await pg.screenshot({ path: path.join(OUT, 'word.png') });
  const bytes = await pg.evaluate(async () => Array.from(await ed.save('docx', 'essai')));
  fs.writeFileSync(path.join(OUT, 'essai.docx'), Buffer.from(bytes));
  results.docx = path.join(OUT, 'essai.docx');

  // relecture : tout doit revenir
  const back = await pg.evaluate(async (b) => {
    const w = await ed.open(new Uint8Array(b), 'docx');
    const d = document.querySelector('.doc-body');
    return { warnings: w, cmt: d.querySelectorAll('.cmt-s').length, fn: d.querySelectorAll('sup.fn').length, note: d.querySelector('sup.fn')?.dataset.note, eq: d.querySelector('.eq')?.dataset.eq,
      shape: d.querySelector('.shape')?.dataset.text, ins: d.querySelectorAll('ins.tc').length, del: d.querySelectorAll('del.tc').length, cols: d.style.columnCount, text: d.textContent };
  }, bytes);
  check('relecture : commentaire', back.cmt === 1, JSON.stringify(back));
  check('relecture : note', back.fn === 1 && back.note === 'Texte de la note');
  check('relecture : équation', /\\frac\{a\}\{b\}/.test(back.eq || ''), back.eq);
  check('relecture : forme', back.shape === 'Ma zone');
  check('relecture : suivi', back.ins === 1 && back.del === 1);
  check('relecture : colonnes', back.cols === '2');
  check('relecture : sans avertissement inattendu', back.warnings.length === 0, back.warnings.join(' | '));

  // accepter tout
  await tab('Révision'); await btn('Tout accepter');
  const acc = await pg.evaluate(() => document.querySelectorAll('ins.tc, del.tc').length);
  check('tout accepter', acc === 0);

  await browser.close();
  fs.writeFileSync(path.join(OUT, 'results.json'), JSON.stringify(results));
  console.log('Sortie :', OUT);
  process.exit(failed ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
