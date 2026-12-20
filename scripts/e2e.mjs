// End to end: the real Sqiril core and panel with the built Docs app, in headless Chrome. Not part of `npm test` (it needs a Sqiril checkout and Chrome):
//   npm run build && npm run e2e          SQIRIL_REPO=<path of the Sqiril Copilot repo, built: npm run build there>  CHROME=<path of Chrome>
// It opens the app from the Apps page, types in a paragraph, splits and joins paragraphs, changes a style, has the Copilot's tool change the file, then
// keeps and undoes its changes, checks that everything else in the file stays as it was, and checks the sandbox.
import fs from 'node:fs'; import os from 'node:os'; import path from 'node:path'; import zlib from 'node:zlib';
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
/** A real PNG of w by h pixels, one colour (for adding a picture). */
const png = (w, h, rgb = [30, 120, 200]) => {
  const crc = (b) => { let c, t = []; for (let n = 0; n < 256; n++) { c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } let x = 0xffffffff; for (const v of b) x = t[(x ^ v) & 255] ^ (x >>> 8); return (x ^ 0xffffffff) >>> 0; };
  const chunk = (type, data) => { const len = Buffer.alloc(4); len.writeUInt32BE(data.length); const td = Buffer.concat([Buffer.from(type), data]), c = Buffer.alloc(4); c.writeUInt32BE(crc(td)); return Buffer.concat([len, td, c]); };
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 2;
  const row = Buffer.concat([Buffer.from([0]), Buffer.from(Array.from({ length: w }, () => rgb).flat())]);
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk('IHDR', ihdr), chunk('IDAT', zlib.deflateSync(Buffer.concat(Array.from({ length: h }, () => row)))), chunk('IEND', Buffer.alloc(0))]);
};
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
const rich = path.join(docs, 'rich.docx');
fs.writeFileSync(rich, zip([
  { name: '[Content_Types].xml', data: '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="x"/></Types>' },
  { name: 'word/_rels/document.xml.rels', data: '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>' },
  { name: 'word/document.xml', data: `<?xml version="1.0"?><w:document ${W} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>`
    + ['Quarterly report', 'Revenue grew in March and April.', 'We will celebrate on Friday.', 'Costs stayed flat.', 'Thanks everyone'].map((t) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`).join('')
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/></w:sectPr></w:body></w:document>' },
]));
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
  ok('the file list shows the Word files', listed.includes('plan.docx') && listed.includes('old-plan.docx') && listed.includes('styled.docx') && listed.includes('rich.docx'), JSON.stringify(listed));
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
  await (await para(1)).click(); await frame.select('.fbar [data-key="style"]', 'heading2'); await sleep(1800);
  ok('the style box turns a paragraph into a heading', /\[1\] \(Heading 2\) We start/.test(await read()), (await read()).split('\n')[1]);
  await frame.select('.fbar [data-key="style"]', 'normal'); await sleep(1800);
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

  // the formatting bar: select words, press buttons, and the file changes; what is on the screen is the file as it is after
  await frame.click('#back'); await frame.waitForSelector('.file', { timeout: 10000 });
  await frame.evaluate(() => [...document.querySelectorAll('.file')].find((b) => b.querySelector('b').textContent === 'rich.docx').click());
  await frame.waitForSelector('#page .para[data-i="4"]', { timeout: 20000 });
  const doc = () => unzip(fs.readFileSync(rich), () => true)['word/document.xml'].toString(), part = (n) => unzip(fs.readFileSync(rich), () => true)[n]?.toString() ?? '';
  const pick = (i, from, to) => frame.evaluate((i, from, to) => {
    const d = document.querySelector(`#page .para[data-i="${i}"]`); d.focus(); const w = document.createTreeWalker(d, NodeFilter.SHOW_TEXT); let left = [from, to], at = [null, 0, null, 0], n, acc = 0;
    while ((n = w.nextNode())) { for (const [k, v] of [[0, from], [2, to]]) if (!at[k] && v >= acc && v <= acc + n.length) { at[k] = n; at[k + 1] = v - acc; } acc += n.length; }
    const r = document.createRange(); r.setStart(at[0], at[1]); r.setEnd(at[2], at[3]); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
  }, i, from, to);
  const bar = (key) => `.fbar [data-key="${key}"]`, settle = () => sleep(1300);
  await pick(1, 0, 7); await frame.click(bar('b')); await settle();
  ok('Bold makes the selected word bold in the file, and only it', /<w:rPr><w:b\/><w:bCs\/><\/w:rPr><w:t[^>]*>Revenue<\/w:t>/.test(doc()) && !(doc().match(/<w:r>(?:(?!<\/w:r>)[^])*<\/w:r>/g) || []).find((r) => r.includes(' grew in')).includes('<w:b/>'), doc().slice(doc().indexOf('Revenue') - 120, doc().indexOf('Revenue') + 20));
  ok('the Bold button shows it is on, and the word is still selected', await frame.$eval(bar('b'), (b) => b.classList.contains('on')) && await frame.evaluate(() => getSelection().toString() === 'Revenue'));
  await page.keyboard.down('Control'); await page.keyboard.press('b'); await page.keyboard.up('Control'); await settle();
  ok('Ctrl+B turns it off again', /<w:b w:val="0"\/>[^]*?<w:t[^>]*>Revenue/.test(doc()));
  await pick(1, 8, 12); await frame.select(bar('ff'), 'Georgia'); await settle();
  ok('a font from the list is written to the file', /<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"[^>]*\/>[^]*?<w:t[^>]*>grew/.test(doc()));
  await pick(1, 16, 21); await frame.click(bar('sz'), { clickCount: 3 }); await page.keyboard.type('20'); await page.keyboard.press('Enter'); await settle();
  ok('a size typed in the size box is written in half-points', /<w:sz w:val="40"\/>[^]*?<w:t[^>]*>March/.test(doc()));
  await pick(1, 26, 31); await frame.click(bar('c')); await frame.click('.pop .cell[title="#ff0000"]'); await settle();
  ok('a colour from the palette is written to the file', /<w:color w:val="FF0000"\/>[^]*?<w:t[^>]*>April/.test(doc()));
  await (await frame.$('#page .para[data-i="2"]')).click(); await frame.click(bar('al-center')); await settle();
  ok('Align centre is written to the paragraph and shown', /<w:jc w:val="center"\/>/.test(doc()) && await frame.$eval('#page .para[data-i="2"]', (e) => getComputedStyle(e).textAlign) === 'center');
  await (await frame.$('#page .para[data-i="3"]')).click(); await frame.click(bar('bullets')); await settle();
  const lbl = await frame.$eval('#page .para[data-i="3"]', (e) => e.dataset.lbl);
  ok('Bullets make a list item: numbering is added to the package and the bullet is shown', /<w:numId w:val="\d+"\/>/.test(doc()) && part('word/numbering.xml').includes('w:numFmt w:val="bullet"') && part('[Content_Types].xml').includes('numbering') && lbl === '\u2022', String(lbl));
  await frame.click(bar('bullets')); await settle();
  ok('pressing Bullets again takes it away', !/<w:numPr>/.test(doc()));
  await pick(2, 8, 17); await page.keyboard.down('Control'); await page.keyboard.press('k'); await page.keyboard.up('Control'); await frame.waitForSelector('.pop .urlbox'); await page.keyboard.type('example.com/plan'); await page.keyboard.press('Enter'); await settle();
  const href = await frame.$eval('#page a.lnk', (a) => a.title).catch(() => '');
  ok('Ctrl+K makes a link: it is in the file and shown as one', href === 'https://example.com/plan' && /<w:hyperlink r:id="rId\d+"/.test(doc()) && /Target="https:\/\/example.com\/plan" TargetMode="External"/.test(part('word/_rels/document.xml.rels')), href);
  await page.keyboard.down('Control'); await page.keyboard.press('f'); await page.keyboard.up('Control'); await frame.waitForSelector('#findbar:not([hidden])');
  await page.keyboard.type('flat'); await sleep(300); const found = await frame.$eval('#fcount', (e) => e.textContent);
  await frame.click('#fr'); await page.keyboard.type('stable'); await frame.click('#frall'); await settle();
  ok('Find counts the matches and Replace all changes the file, keeping the formatting around', found === '1 of 1' && /Costs stayed stable\./.test(await call('doc_read', { path: rich })), found);
  await frame.click('#fclose');
  ok('the word count is shown', /^\d+ words$/.test(await frame.$eval('#words', (e) => e.textContent)));
  await (await frame.$('#page .para[data-i="1"]')).click(); await page.keyboard.down('Shift'); await (await frame.$('#page .para[data-i="3"]')).click(); await page.keyboard.up('Shift');
  const selected = await frame.$$eval('#page .para.sel', (a) => a.length); await frame.click(bar('al-right')); await settle();
  ok('Shift+click picks several paragraphs and a layout button applies to all of them', selected === 3 && (doc().match(/<w:jc w:val="right"\/>/g) || []).length === 3, `${selected} selected`);
  await call('doc_apply', { path: rich, edits: [{ op: 'format', paragraph: 4, set: { i: true } }], label: 'Make the last line italic' });
  await frame.waitForFunction(() => /formatting changed/.test(document.getElementById('changes').textContent), { timeout: 12000 }).catch(() => {});
  ok('a formatting-only change by the Copilot shows in the changes list and is marked in the text', /formatting changed/.test(await frame.$eval('#changes', (e) => e.textContent)) && await frame.$eval('#page .para[data-i="4"]', (e) => e.classList.contains('hl')));
  await (await frame.$('#page .para[data-i="4"]')).click(); await frame.click(bar('insert')); await frame.hover('.pop .gc[data-r="2"][data-c="3"]'); await frame.click('.pop .gc[data-r="2"][data-c="3"]'); await settle();
  ok('Insert > Table adds a 2 by 3 table after the paragraph', await frame.$$eval('#page .docTable td', (a) => a.length) === 6);
  await (await frame.$('#page .docTable td .para')).click(); await sleep(400);
  ok('the table tools show while the caret is in a table', await frame.$eval('.tbar', (e) => !e.hidden));
  await frame.evaluate(() => [...document.querySelectorAll('.tbar button')].find((b) => b.textContent === 'Row below').click()); await settle();
  ok('Row below adds a row', await frame.$$eval('#page .docTable td', (a) => a.length) === 9);
  await page.screenshot({ path: path.join(OUT, '4-rich.png') });

  // undo and redo of your own edits: the buttons and the keys
  const cells = () => frame.$$eval('#page .docTable td', (a) => a.length);
  ok('Undo is available after your edits', await frame.$eval(bar('undo'), (b) => !b.disabled));
  await frame.click(bar('undo')); await settle();
  ok('the Undo button takes back the last edit (the added row)', await cells() === 6, String(await cells()));
  ok('Redo is now available', await frame.$eval(bar('redo'), (b) => !b.disabled));
  await frame.click(bar('redo')); await settle();
  ok('the Redo button puts it back', await cells() === 9);
  await page.keyboard.down('Control'); await page.keyboard.press('z'); await page.keyboard.up('Control'); await settle();
  ok('Ctrl+Z steps back too', await cells() === 6);
  await page.keyboard.down('Control'); await page.keyboard.press('y'); await page.keyboard.up('Control'); await settle();
  ok('Ctrl+Y steps forward', await cells() === 9);

  // pictures: Insert > Picture (the file chooser), shown, selected, resized, deleted
  const pngFile = path.join(os.tmpdir(), `e2e-${process.pid}.png`); fs.writeFileSync(pngFile, png(160, 80));
  await (await frame.$('#page .para[data-i="4"]')).click(); await frame.click(bar('insert'));
  const [chooser] = await Promise.all([page.waitForFileChooser({ timeout: 8000 }).catch(() => null), frame.evaluate(() => [...document.querySelectorAll('.pop button')].find((b) => b.textContent.startsWith('Picture')).click())]);
  ok('Insert > Picture opens the file chooser', !!chooser);
  if (chooser) await chooser.accept([pngFile]); await frame.waitForSelector('#page img.pic[src]', { timeout: 10000 }).catch(() => {}); await settle();
  const shownPic = await frame.$eval('#page img.pic', (i) => ({ w: i.naturalWidth, h: i.naturalHeight, at: i.closest('.para').dataset.i })).catch(() => null);
  ok('the picture is in the file and shown in the page, after the paragraph', /<w:drawing>/.test(doc()) && part('word/media/image1.png')?.length > 50 && shownPic?.w === 160 && shownPic?.h === 80 && shownPic?.at === '5', JSON.stringify(shownPic));
  await frame.click('#page img.pic'); await sleep(300);
  ok('clicking the picture selects it and shows the picture tools', await frame.$eval('#page img.pic', (i) => i.classList.contains('on')) && await frame.evaluate(() => [...document.querySelectorAll('.tbar:not([hidden])')].some((b) => b.textContent.startsWith('Picture'))));
  await frame.evaluate(() => [...document.querySelectorAll('.tbar:not([hidden]) button')].find((b) => b.textContent === '50%').click()); await settle();
  const extent = Number(/<wp:extent cx="(\d+)"/.exec(doc())?.[1]);
  ok('50% makes it half the width of the text', Math.abs(extent - 481.9 / 2 * 12700) < 30000, String(extent));
  ok('the picture stays selected after the change', await frame.$eval('#page img.pic', (i) => i.classList.contains('on')));
  await frame.evaluate(() => [...document.querySelectorAll('.tbar:not([hidden]) button')].find((b) => b.textContent === 'Description…').click());
  await frame.waitForSelector('.pop .urlbox', { timeout: 5000 }).catch(() => {}); await page.keyboard.type('A blue box'); await page.keyboard.press('Enter'); await settle();
  ok('Description saves the picture\'s alt text in the file', /descr="A blue box"/.test(doc()) && await frame.$eval('#page img.pic', (i) => i.alt) === 'A blue box');
  await page.keyboard.press('Delete'); await settle();
  ok('Delete removes the picture', !/<w:drawing>/.test(doc()) && !(await frame.$('#page img.pic')));

  // a picture dropped on the page, as from the desktop
  await frame.evaluate((b64) => { const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)); const dt = new DataTransfer(); dt.items.add(new File([bytes], 'dropped.png', { type: 'image/png' })); const t = document.querySelector('#page .para[data-i="3"]'); t.dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true })); }, fs.readFileSync(pngFile).toString('base64'));
  await frame.waitForSelector('#page img.pic[src]', { timeout: 10000 }).catch(() => {}); await settle();
  ok('a picture dropped on the page is added after that paragraph', await frame.$eval('#page img.pic', (i) => i.closest('.para').dataset.i).catch(() => '') === '4');
  await frame.click('#page img.pic'); await page.keyboard.press('Delete'); await settle();

  // header, footer and page number
  await frame.click('#page .hf.footer'); await page.keyboard.type('Confidential'); await sleep(2200);
  const footerPart = () => part('word/footer1.xml') || '';
  ok('text typed in the footer is saved as the footer', /Confidential/.test(footerPart()) && /footerReference/.test(doc()));
  await frame.click(bar('insert')); await frame.evaluate(() => [...document.querySelectorAll('.pop button')].find((b) => b.textContent === 'Page number, bottom centre').click()); await settle();
  ok('Insert > Page number adds the page number field to the footer, centred, and keeps its text', /PAGE/.test(footerPart()) && /Confidential/.test(footerPart()) && /<w:jc w:val="center"\/>/.test(footerPart()) && /Confidential\s+·\s+\{page\}/.test(await frame.$eval('#page .hf.footer', (e) => e.textContent)));
  await frame.click('#page .hf.header'); await page.keyboard.type('Quarterly report, draft'); await sleep(2200);
  ok('text typed in the header is saved as the header', /Quarterly report, draft/.test(part('word/header1.xml') || ''));

  // several paragraphs at once: drag across them, delete, undo; paste several lines
  const box = async (i) => (await (await frame.$(`#page .para[data-i="${i}"]`)).boundingBox());
  const a = await box(1), b2 = await box(2);
  await page.mouse.move(a.x + 20, a.y + a.height / 2); await page.mouse.down(); await page.mouse.move(b2.x + 20, b2.y + b2.height / 2, { steps: 6 }); await page.mouse.up(); await sleep(300);
  ok('dragging from one paragraph into the next selects both', await frame.$$eval('#page .para.sel', (x) => x.length) === 2);
  await page.keyboard.press('Delete'); await settle();
  const afterDelete = await call('doc_read', { path: rich });
  ok('Delete removes the selected paragraphs', !/Revenue/.test(afterDelete) && !/celebrate/.test(afterDelete) && /Costs/.test(afterDelete));
  await page.keyboard.down('Control'); await page.keyboard.press('z'); await page.keyboard.up('Control'); await settle();
  ok('Ctrl+Z brings them back', /Revenue/.test(await call('doc_read', { path: rich })) && /celebrate/.test(await call('doc_read', { path: rich })));
  await (await frame.$('#page .para[data-i="1"]')).click(); await page.keyboard.down('Control'); await page.keyboard.press('End'); await page.keyboard.up('Control');
  await frame.evaluate(() => { const dt = new DataTransfer(); dt.setData('text/plain', 'First pasted\nSecond pasted\nThird pasted'); document.querySelector('#page .para[data-i="1"]').dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true })); }); await settle();
  const pasted = await call('doc_read', { path: rich });
  ok('pasting several lines makes several paragraphs, the first joined to the one pasted into', /Revenue[^\n]*First pasted\n\[\d+\] Second pasted\n\[\d+\] Third pasted\n/.test(pasted), pasted.split('\n').slice(2, 6).join(' | '));
  ok('the table and picture tools are out of sight when they do not apply', await frame.evaluate(() => [...document.querySelectorAll('.tbar')].every((b) => getComputedStyle(b).display === 'none')));
  await pick(3, 0, 5); await frame.click(bar('sup')); await settle();
  ok('Superscript is written to the file and the button shows it', /<w:vertAlign w:val="superscript"\/>/.test(doc()) && await frame.$eval(bar('sup'), (b) => b.classList.contains('on')));
  await page.screenshot({ path: path.join(OUT, '5-features.png') });

  // tables laid out as the file says, footnotes, comments, outline, zoom and page setup
  const full = path.join(docs, 'full.docx');
  const tcx = (t, pr = '') => `<w:tc>${pr ? `<w:tcPr>${pr}</w:tcPr>` : ''}<w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
  fs.writeFileSync(full, zip([
    { name: '[Content_Types].xml', data: '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="x"/></Types>' },
    { name: 'word/_rels/document.xml.rels', data: '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>' },
    { name: 'word/styles.xml', data: `<w:styles ${W}><w:style w:styleId="Heading1"/><w:style w:styleId="Heading2"/></w:styles>` },
    { name: 'word/document.xml', data: `<?xml version="1.0"?><w:document ${W}><w:body>`
      + '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Budget overview</w:t></w:r></w:p>'
      + '<w:p><w:r><w:t>Revenue grew in March and April.</w:t></w:r></w:p>'
      + '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Details</w:t></w:r></w:p>'
      + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/><w:gridCol w:w="1000"/></w:tblGrid><w:tr>${tcx('Wide', '<w:gridSpan w:val="2"/><w:shd w:val="clear" w:fill="FFEE00"/>')}${tcx('R1')}</w:tr><w:tr>${tcx('Tall', '<w:vMerge w:val="restart"/>')}${tcx('x')}${tcx('y')}</w:tr><w:tr>${tcx('', '<w:vMerge/>')}${tcx('z')}${tcx('w')}</w:tr></w:tbl>`
      + '<w:p><w:r><w:t>Closing words.</w:t></w:r></w:p>'
      + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>' },
  ]));
  const fullDoc = () => unzip(fs.readFileSync(full), () => true)['word/document.xml'].toString(), fullPart = (n) => unzip(fs.readFileSync(full), () => true)[n]?.toString() ?? '';
  await frame.click('#back'); await frame.waitForSelector('.file', { timeout: 10000 });
  await frame.evaluate(() => [...document.querySelectorAll('.file')].find((b) => b.querySelector('b').textContent === 'full.docx').click());
  await frame.waitForSelector('#page .docTable', { timeout: 15000 });
  const tds = await frame.$$eval('#page .docTable td', (t) => t.map((c) => ({ t: c.textContent.trim(), cs: c.colSpan, rs: c.rowSpan, bg: c.style.background })));
  ok('merged cells are drawn merged: two columns wide, two rows tall, shaded', tds[0]?.cs === 2 && /255, 238, 0|ffee00/i.test(tds[0].bg) && tds.find((c) => c.t === 'Tall')?.rs === 2 && tds.length === 7, JSON.stringify(tds));
  ok('column widths are the file\'s (three columns, the middle widest)', await frame.$$eval('#page .docTable col', (c) => c.map((x) => x.style.width).join()) === '100pt,150pt,50pt');
  ok('a table with no borders in its file is drawn without them', await frame.$eval('#page .docTable', (t) => t.classList.contains('nob')));
  await frame.click('#outlineBtn'); await sleep(200);
  ok('the outline lists the headings', await frame.$$eval('#outlineList .olink', (b) => b.map((x) => x.textContent).join('|')) === 'Budget overview|Details');
  await frame.click('#outlineList .olink:last-child'); await sleep(300);
  ok('clicking an outline entry marks that heading', await frame.$eval('#page .para.flash', (e) => e.textContent).catch(() => '') === 'Details');
  await frame.select('#zoom', '0.5'); await sleep(200);
  ok('the zoom box scales the page', await frame.$eval('#page', (e) => e.style.zoom) === '0.5');
  await frame.select('#zoom', 'fit');
  // footnote through the Insert menu, its text typed under the page
  await frame.click('#page .para[data-i="1"]'); await page.keyboard.down('Control'); await page.keyboard.press('End'); await page.keyboard.up('Control');
  await frame.click(bar('insert')); await frame.evaluate(() => [...document.querySelectorAll('.pop button')].find((b) => b.textContent === 'Footnote').click()); await settle();
  ok('Insert > Footnote adds a footnote mark after the caret and a note under the page', /<w:footnoteReference w:id="1"\/>/.test(fullDoc()) && await frame.$$eval('#page .fnotes .ft', (x) => x.length) === 1 && await frame.$eval('#page .para[data-i="1"] .fnref', (e) => e.dataset.n) === '1');
  await page.keyboard.type('Source: finance team'); await sleep(2300);
  ok('text typed in the footnote is saved into the file', /Source: finance team/.test(fullPart('word/footnotes.xml')) && !/Revenue grew in March and April\.Source/.test(fullDoc()));
  ok('the footnote mark did not change the paragraph text', (await call('doc_read', { path: full })).includes('Revenue grew in March and April. [footnote 1]'));
  // a comment from the Copilot appears beside the text with its words marked
  await call('doc_apply', { path: full, label: 'Ask about the figure', edits: [{ op: 'comment', paragraph: 1, find: 'Revenue grew', text: 'Is this the audited figure?', author: 'Copilot' }] });
  await frame.waitForSelector('#comments .cmt', { timeout: 15000 });
  ok('a comment shows in the comments panel with its author, the words and its text', await frame.$eval('#comments .cmt', (c) => /Copilot/.test(c.textContent) && /Revenue grew/.test(c.textContent) && /audited figure/.test(c.textContent)));
  ok('the words a comment is about are marked in the text', await frame.$eval('#page .para[data-i="1"] .cm', (e) => e.textContent) === 'Revenue grew');
  await frame.click('#comments .cmt button:last-child'); await settle();
  ok('Delete removes the comment and its markers from the file', !/commentRange/.test(fullDoc()) && !/audited figure/.test(fullPart('word/comments.xml')));
  // a comment from the person: select words, Insert > Comment
  await pick(1, 0, 7); await frame.click(bar('insert')); await frame.evaluate(() => [...document.querySelectorAll('.pop button')].find((b) => b.textContent === 'Comment…').click());
  await frame.waitForSelector('.pop textarea', { timeout: 5000 }); await frame.type('.pop textarea', 'Check March'); await frame.evaluate(() => [...document.querySelectorAll('.pop button')].find((b) => b.textContent === 'Comment').click()); await settle();
  ok('Insert > Comment on the selected words saves a comment by You', /w:author="You"/.test(fullPart('word/comments.xml')) && /Check March/.test(fullPart('word/comments.xml')) && await frame.$$eval('#comments .cmt', (x) => x.length) === 1);
  // page setup
  await frame.click(bar('insert')); await frame.evaluate(() => [...document.querySelectorAll('.pop button')].find((b) => b.textContent === 'Page setup…').click());
  await frame.waitForSelector('.pop select', { timeout: 5000 });
  await frame.evaluate(() => { const sels = document.querySelectorAll('.pop select'); sels[0].value = 'a4'; sels[1].value = 'landscape'; sels[2].value = 'narrow'; });
  await frame.evaluate(() => [...document.querySelectorAll('.pop button')].find((b) => b.textContent === 'Apply').click()); await settle();
  ok('Page setup writes the paper, orientation and margins', /<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"\/>/.test(fullDoc()) && /w:left="720"/.test(fullDoc()));
  ok('the page on screen follows the new size', await frame.$eval('#page', (e) => Math.round(parseFloat(e.dataset.w))) === Math.round(841.9 * 96 / 72));
  await frame.click(bar('insert')); await frame.evaluate(() => [...document.querySelectorAll('.pop button')].find((b) => b.textContent === 'Symbols').click());
  await frame.waitForSelector('.pop .sym button', { timeout: 5000 });
  await frame.click('#page .para[data-i="3"]'); await frame.click(bar('insert')); await frame.evaluate(() => [...document.querySelectorAll('.pop button')].find((b) => b.textContent === 'Symbols').click());
  await frame.evaluate(() => [...document.querySelectorAll('.sym button')].find((b) => b.textContent === '€').click()); await sleep(2300);
  ok('a symbol from the Symbols menu is typed at the caret and saved', /€/.test(fullDoc()));
  await page.screenshot({ path: path.join(OUT, '6-notes.png') });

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
