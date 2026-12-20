// End to end: the real Sqiril core and panel with the built Docs app, in headless Chrome. Not part of `npm test` (it needs a Sqiril checkout and Chrome):
//   npm run build && npm run e2e          SQIRIL_REPO=<path of the Sqiril Copilot repo, built: npm run build there>  CHROME=<path of Chrome>
// It opens the app from the Apps page, types in a paragraph, splits and joins paragraphs, changes a style, has the Copilot's tool change the file, then
// keeps and undoes its changes, checks that everything else in the file stays as it was, and checks the sandbox.
import fs from 'node:fs'; import os from 'node:os'; import path from 'node:path';
const HERE = path.dirname(new URL(import.meta.url).pathname), DOCS = path.resolve(HERE, '..'), SQIRIL = path.resolve(process.env.SQIRIL_REPO || path.join(DOCS, '..', 'SqirilCopilot'));
process.env.SQIRIL_VERSION ??= JSON.parse(fs.readFileSync(path.join(DOCS, 'app.json'), 'utf8')).minSqirilVersion;
const home = fs.mkdtempSync(path.join(os.tmpdir(), 'e2e-home-')); process.env.HOME = home; process.env.USERPROFILE = home;
fs.mkdirSync(path.join(home, 'Documents'));
await import(`${SQIRIL}/test/helpers.mjs`);
const { start, loadToken } = await import(`${SQIRIL}/packages/core/server.js`);
const apps = await import(`${SQIRIL}/packages/core/lib/sites/apps.js`);
const mcp = await import(`${SQIRIL}/packages/core/lib/sites/mcp-servers.js`);
const { zip } = await import(`${DOCS}/src/office/office.js`);
const { unzip } = await import(`${DOCS}/src/office/extract.js`);
const settings = await import(`${SQIRIL}/packages/core/lib/base/settings.js`); await settings.save({ onboarded: true });
const puppeteer = (await import('puppeteer-core')).default;
const OUT = fs.mkdtempSync(path.join(os.tmpdir(), 'docs-e2e-')); console.log('screenshots in', OUT);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const results = []; const ok = (n, c, extra = '') => { results.push([c ? 'PASS' : 'FAIL', n, extra]); console.log(c ? 'PASS' : 'FAIL', n, extra); };

const docs = fs.realpathSync(path.join(home, 'Documents'));
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const PICTURE = Buffer.from([137, 80, 78, 71, 1, 2, 3, 250, 0, 7]);
const body = [
  '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Launch plan</w:t></w:r></w:p>',
  '<w:p><w:r><w:t xml:space="preserve">We start in </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>May</w:t></w:r><w:r><w:t xml:space="preserve"> and ship in June.</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>First task</w:t></w:r></w:p>',
  '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Owner</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Ada</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
  '<w:p><w:r><w:t>Closing words.</w:t></w:r></w:p>',
].join('');
const make = () => zip([
  { name: '[Content_Types].xml', data: '<Types/>' },
  { name: 'word/document.xml', data: `<?xml version="1.0"?><w:document ${W}><w:body>${body}</w:body></w:document>` },
  { name: 'word/styles.xml', data: `<w:styles ${W}><w:style w:styleId="Heading1"/><w:style w:styleId="Heading2"/><w:style w:styleId="Title"/></w:styles>` },
  { name: 'word/media/logo.png', data: PICTURE },
]);
const docx = path.join(docs, 'plan.docx');
fs.writeFileSync(docx, make());
const STYLED = zip([
  { name: '[Content_Types].xml', data: '<Types/>' },
  { name: 'word/styles.xml', data: `<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:style></w:styles>` },
  { name: 'word/document.xml', data: `<?xml version="1.0"?><w:document ${W}><w:body>`
    + '<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="1C033C"/><w:sz w:val="56"/></w:rPr><w:t>Devaraju</w:t></w:r></w:p>'
    + '<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="1C033C"/></w:pBdr></w:pPr><w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>Summary</w:t></w:r></w:p>'
    + '<w:p><w:pPr><w:ind w:left="420" w:hanging="200"/></w:pPr><w:r><w:t>• a bullet</w:t></w:r></w:p>'
    + '<w:p><w:r><w:t>Closing words.</w:t></w:r></w:p>'
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="567" w:right="600" w:bottom="567" w:left="600"/></w:sectPr></w:body></w:document>' },
]);
fs.writeFileSync(path.join(docs, 'styled.docx'), STYLED);
fs.mkdirSync(path.join(docs, 'Archive')); fs.writeFileSync(path.join(docs, 'Archive', 'old-plan.docx'), make());
const original = fs.readFileSync(docx);

const port = 19600 + Math.floor(Math.random() * 300);
const s = await start({ port, log: () => {} }); const token = loadToken();
const own = apps.defaultFolders().filter((f) => ['my-files', 'made-files'].includes(path.basename(f)));
const inst = await apps.install({ folder: `${DOCS}/dist` }, { folders: [docs, ...own] });
ok('Docs installs from its built folder', !!inst, JSON.stringify(inst.notes || []));
const row = apps.list().find((a) => a.id === 'docs');
ok('it is on and lists a screen for .docx', row?.on === true && row.screen?.opens?.includes('.docx'), JSON.stringify(row?.screen));
const call = (tool, args) => mcp.callDirect('app-docs', tool, args).then((r) => r.text);
const read = async () => (await call('doc_read', { path: docx })).split('\n').slice(1).join('\n');

const browser = await puppeteer.launch({ executablePath: process.env.CHROME || '/usr/bin/google-chrome', headless: 'new', args: ['--no-sandbox', '--disable-gpu', '--window-size=1400,900'], defaultViewport: { width: 1400, height: 900 } });
const page = await browser.newPage();
await page.evaluateOnNewDocument(() => { window.open = () => null; }); // the Apps page's Open: a blocked pop-up shows the app in place
const errors = []; page.on('pageerror', (e) => errors.push(String(e).slice(0, 200))); page.on('console', (m) => { if (m.type() === 'error') errors.push('console: ' + m.text().slice(0, 200)); });
try {
  const code = (await (await fetch(`http://127.0.0.1:${port}/launch`, { method: 'POST', headers: { authorization: `Bearer ${token}` } })).json()).code;
  await page.goto(`http://127.0.0.1:${port}/apps?code=${code}`, { waitUntil: 'networkidle0', timeout: 30000 });
  await page.waitForFunction(() => document.body.innerText.includes('Docs'), { timeout: 15000 });
  await page.evaluate(() => { const t = [...document.querySelectorAll('button,a,[role=button]')].find((e) => e.innerText.trim().startsWith('Docs')); t?.click(); });
  await page.waitForFunction(() => [...document.querySelectorAll('button')].some((b) => b.innerText.trim() === 'Open'), { timeout: 15000 });
  await page.evaluate(() => [...document.querySelectorAll('button')].find((b) => b.innerText.trim() === 'Open').click());
  await page.waitForSelector('iframe[title="Docs"]', { timeout: 15000 });
  const frameEl = await page.$('iframe[title="Docs"]'); const sandbox = await page.evaluate((e) => e.getAttribute('sandbox'), frameEl);
  ok('the screen is in a sandboxed frame', sandbox === 'allow-scripts', sandbox);
  const frame = await frameEl.contentFrame();
  await frame.waitForSelector('.file', { timeout: 20000 });
  const listed = await frame.$$eval('.file b', (n) => n.map((x) => x.textContent));
  ok('the file list shows the Word files', listed.includes('plan.docx') && listed.includes('old-plan.docx') && listed.includes('styled.docx'), JSON.stringify(listed));
  await frame.evaluate(() => [...document.querySelectorAll('.file')].find((b) => b.querySelector('b').textContent === 'plan.docx').click());
  await frame.waitForSelector('#page .para', { timeout: 20000 });
  ok('the editor opens the file', (await frame.$eval('#title', (e) => e.textContent)) === 'plan.docx');
  const shape = await frame.evaluate(() => ({
    kinds: [...document.querySelectorAll('#page .para')].map((p) => p.className.replace(/\s*(hl|empty)\b/g, '').trim()),
    bold: [...document.querySelectorAll('#page .para span')].filter((s) => getComputedStyle(s).fontWeight === '700').map((s) => s.textContent), cells: document.querySelectorAll('#page table td').length,
    editable: document.querySelector('#page .para').contentEditable,
  }));
  ok('headings, list items, bold text and the table are shown', shape.kinds[0] === 'para h1' && shape.kinds[2].startsWith('para li') && shape.bold.includes('May') && shape.cells === 2, JSON.stringify(shape));
  ok('paragraphs are editable as plain text', ['plaintext-only', 'true'].includes(shape.editable), shape.editable);
  await page.screenshot({ path: path.join(OUT, '1-opened.png') });

  // you type: click at the end of the second paragraph and add words
  const para = async (i) => (await frame.$(`#page .para[data-i="${i}"]`));
  const endOf = async (i) => { const h = await para(i); await h.click(); await page.keyboard.down('Control'); await page.keyboard.press('End'); await page.keyboard.up('Control'); };
  await endOf(1); await page.keyboard.type(' Then we celebrate.'); await sleep(2200);
  ok('what you type is saved into the file', /We start in May and ship in June\. Then we celebrate\./.test(await read()), (await read()).split('\n')[1]);
  ok('the status says Saved', /Saved/.test(await frame.$eval('#status', (e) => e.textContent)), await frame.$eval('#status', (e) => e.textContent));
  const stillBold = unzip(fs.readFileSync(docx), () => true)['word/document.xml'].toString().includes('<w:rPr><w:b/></w:rPr><w:t>May</w:t>');
  ok('the bold word kept its formatting', stillBold);

  // Enter splits a paragraph at the caret; Backspace at the start joins it back
  await endOf(0); await page.keyboard.press('ArrowLeft'); await page.keyboard.press('ArrowLeft'); await page.keyboard.press('ArrowLeft'); await page.keyboard.press('ArrowLeft'); await page.keyboard.press('Enter'); await sleep(2200);
  ok('Enter splits the paragraph at the caret', /^\[0\] \(Heading 1\) Launch \n\[1\] \(Heading 1\) plan/m.test(await read()), (await read()).split('\n').slice(0, 2).join(' | '));
  await page.keyboard.press('Backspace'); await sleep(2200);
  ok('Backspace at the start joins it back', /^\[0\] \(Heading 1\) Launch plan\n/.test(await read()), (await read()).split('\n').slice(0, 2).join(' | '));

  // the style box
  await (await para(1)).click(); await frame.select('#style', 'heading2'); await sleep(1800);
  ok('the style box turns a paragraph into a heading', /\[1\] \(Heading 2\) We start/.test(await read()), (await read()).split('\n')[1]);
  await frame.select('#style', 'normal'); await sleep(1800);
  ok('and back to normal', /\[1\] We start/.test(await read()));

  // the Copilot's tool changes the file: the editor notices, marks the paragraph, shows the change; Undo and Keep
  await call('doc_apply', { path: docx, label: 'Move the date', edits: [{ op: 'replace', find: 'June', replace: 'July' }, { op: 'insert', after: 5, text: 'P.S. Sign here.' }] });
  await frame.waitForFunction(() => document.querySelector('#changes .turn'), { timeout: 12000 });
  const marks = await frame.evaluate(() => ({ hl: [...document.querySelectorAll('#page .para.hl')].map((p) => p.textContent), side: !document.getElementById('side').hidden, btn: document.getElementById('changesBtn').textContent, turn: document.querySelector('#changes .turn').textContent }));
  ok('the editor shows the Copilot\'s change, marked in the text, with the panel opened', marks.hl.some((t) => /July/.test(t)) && marks.hl.includes('P.S. Sign here.') && marks.side && /Copilot changes · 1/.test(marks.btn), JSON.stringify(marks));
  ok('the panel says what the change did', /Move the date/.test(marks.turn) && /June/.test(marks.turn) && /July/.test(marks.turn), marks.turn.slice(0, 160));
  await page.screenshot({ path: path.join(OUT, '2-copilot-change.png') });
  await frame.evaluate(() => [...document.querySelectorAll('#changes button')].find((b) => b.textContent === 'Undo').click());
  await frame.waitForFunction(() => !document.querySelector('#changes .turn'), { timeout: 12000 });
  ok('Undo brings the paragraphs back', /ship in June/.test(await read()) && !/P\.S\./.test(await read()));
  await call('doc_apply', { path: docx, edits: [{ op: 'set', paragraph: 5, text: 'Closing words, kept.' }] });
  await frame.waitForFunction(() => document.querySelector('#changes .turn'), { timeout: 12000 });
  await frame.evaluate(() => [...document.querySelectorAll('#changes button')].find((b) => b.textContent === 'Keep').click());
  await frame.waitForFunction(() => !document.querySelector('#changes .turn'), { timeout: 12000 });
  ok('Keep makes it final', /Closing words, kept\./.test(await read()));

  // what the app never touched is still as it was
  const now = unzip(fs.readFileSync(docx), () => true), was = unzip(original, () => true);
  ok('the picture and the styles are byte for byte as before', Buffer.compare(now['word/media/logo.png'], PICTURE) === 0 && now['word/styles.xml'].toString() === was['word/styles.xml'].toString() && now['[Content_Types].xml'].toString() === '<Types/>');
  ok('the table was not touched', now['word/document.xml'].toString().includes('<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Owner</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Ada</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'));

  // a document that says how it looks is drawn that way: the file's fonts, colours, alignment, rule under a heading, hanging bullets, on a white page of its size
  await frame.click('#back'); await frame.waitForSelector('.file', { timeout: 10000 });
  await frame.evaluate(() => [...document.querySelectorAll('.file')].find((b) => b.querySelector('b').textContent === 'styled.docx').click());
  await frame.waitForSelector('#page.fmt .para', { timeout: 20000 });
  const look = await frame.evaluate(() => {
    const q = (i) => document.querySelector(`#page .para[data-i="${i}"]`), cs = (e) => getComputedStyle(e), r0 = q(0).firstElementChild, pg = document.getElementById('page');
    return { page: { bg: cs(pg).backgroundColor, w: Math.round(parseFloat(pg.style.width)) }, name: { align: cs(q(0)).textAlign, font: cs(r0).fontFamily.split(',')[0], size: cs(r0).fontSize, color: cs(r0).color, weight: cs(r0).fontWeight },
      rule: { border: cs(q(1)).borderBottomStyle, width: cs(q(1)).borderBottomWidth, weight: cs(q(1).firstElementChild).fontWeight }, bullet: { left: cs(q(2)).marginLeft, indent: cs(q(2)).textIndent, align: cs(q(2)).textAlign } };
  });
  ok('the page is white at the size the file says (A4, 794 px wide)', look.page.bg === 'rgb(255, 255, 255)' && look.page.w === 794, JSON.stringify(look.page));
  ok('the name is centred, in the file\'s font, size, colour and weight', look.name.align === 'center' && /Arial/.test(look.name.font) && look.name.size === '37.3333px' && look.name.color === 'rgb(28, 3, 60)' && look.name.weight === '700', JSON.stringify(look.name));
  ok('a heading has the rule under it, and its bold is off as the file says', look.rule.border === 'solid' && parseFloat(look.rule.width) >= 1 && look.rule.weight === '400', JSON.stringify(look.rule));
  ok('a bullet has the file\'s hanging indent', look.bullet.left === '28px' && look.bullet.indent === '-13.3333px', JSON.stringify(look.bullet));
  await frame.screenshot?.({ path: path.join(OUT, '3-styled.png') }).catch(() => {}); await page.screenshot({ path: path.join(OUT, '3-styled.png') });
  await (await frame.$('#page .para[data-i="3"]')).click(); await page.keyboard.type(' more'); await sleep(2200);
  ok('typing in a styled document is still saved', /\[3\] Closing words\. more|\[3\] .* more/.test((await call('doc_read', { path: path.join(docs, 'styled.docx') }))), await call('doc_read', { path: path.join(docs, 'styled.docx') }));

  // the window and the sandbox
  const blocked = await frame.evaluate(async () => { try { await fetch('https://example.com/', { mode: 'no-cors' }); return false; } catch { return true; } });
  ok('the frame cannot reach the network', blocked);
  const parentAccess = await frame.evaluate(() => { try { return typeof window.parent.document.body; } catch (e) { return 'blocked'; } });
  ok('the frame cannot read the panel page', parentAccess === 'blocked', parentAccess);
  await frame.click('#back'); await frame.waitForSelector('.file', { timeout: 10000 });
  ok('Files goes back to the list', true);
} catch (e) { ok('the run finished without an exception', false, String(e.stack || e).slice(0, 400)); await page.screenshot({ path: path.join(OUT, 'fail.png') }).catch(() => {}); }
const real = errors.filter((x) => !x.includes('example.com')); ok('no page errors (the blocked network probe is expected)', real.length === 0, real.slice(0, 3).join(' || '));
await browser.close(); s.close(); await mcp.closeAll();
const failed = results.filter((r) => r[0] === 'FAIL').length; console.log(`\n${results.length - failed} passed, ${failed} failed`);
fs.rmSync(home, { recursive: true, force: true }); process.exit(failed ? 1 : 0);
