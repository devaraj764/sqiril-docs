// Does a real word processor open what the app writes? Builds a document with every kind of edit the editor and the Copilot make, has LibreOffice turn it
// into a PDF, and reads the PDF back: the text, the page number in the footer, the picture. Not part of `npm test` (it needs LibreOffice: soffice, and
// pdftotext and pdfimages from poppler):   npm run compat
import { execFileSync } from 'node:child_process';
import fs from 'node:fs'; import os from 'node:os'; import path from 'node:path'; import zlib from 'node:zlib';
import { zip } from '../src/office/office.js';
import { edit } from '../src/office/docx.js';

const png = (w, h) => {
  const crc = (b) => { let c, t = []; for (let n = 0; n < 256; n++) { c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } let x = 0xffffffff; for (const v of b) x = t[(x ^ v) & 255] ^ (x >>> 8); return (x ^ 0xffffffff) >>> 0; };
  const chunk = (type, data) => { const len = Buffer.alloc(4); len.writeUInt32BE(data.length); const td = Buffer.concat([Buffer.from(type), data]), c = Buffer.alloc(4); c.writeUInt32BE(crc(td)); return Buffer.concat([len, td, c]); };
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 2;
  const row = Buffer.concat([Buffer.from([0]), Buffer.from(Array.from({ length: w }, (_, i) => [i * 3 % 256, 60, 200]).flat())]);
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk('IHDR', ihdr), chunk('IDAT', zlib.deflateSync(Buffer.concat(Array.from({ length: h }, () => row)))), chunk('IEND', Buffer.alloc(0))]);
};
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const start = zip([
  { name: '[Content_Types].xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>' },
  { name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>' },
  { name: 'word/_rels/document.xml.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
  { name: 'word/styles.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${W}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style></w:styles>` },
  { name: 'word/document.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body>${['Annual plan', 'Revenue grows in March and April.', 'First task', 'Second task', 'Visit the site for details.', 'Closing words.'].map((t) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`).join('')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>` },
]);
const edits = [
  { op: 'style', paragraph: 0, style: 'heading1' },
  { op: 'format', paragraph: 1, find: 'March', set: { b: true, c: '#cc0000', ff: 'Georgia', sz: 14 } },
  { op: 'format', paragraph: 1, find: 'April', set: { i: true, u: true, hl: '#ffff00' } },
  { op: 'paragraph', paragraph: 1, set: { al: 'center', ln: 1.5, sa: 12 } },
  { op: 'list', paragraph: 2, type: 'bullet' }, { op: 'list', paragraph: 3, type: 'number' },
  { op: 'link', paragraph: 4, find: 'site', url: 'https://example.com/plan' },
  { op: 'footer', text: 'Plan, page {page} of {pages}', al: 'center' }, { op: 'header', text: 'Confidential' },
  { op: 'image', after: 4, bytes: png(240, 120), alt: 'A gradient' },
  { op: 'table', before: 5, rows: 2, cols: 3 }, { op: 'pagebreak', before: 5 },
  { op: 'footnote', paragraph: 1, find: 'April', text: 'Preliminary figures.' },
  { op: 'comment', paragraph: 2, text: 'Add the owner here.', author: 'Copilot' },
];
const r = edit(start, edits);
if (!r.buf) { console.log('FAIL the edits made nothing:', r.notes.join(' ')); process.exit(1); }
const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'docs-compat-')), file = path.join(dir, 'plan.docx'); fs.writeFileSync(file, r.buf);
const run = (cmd, args) => execFileSync(cmd, args, { encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'], timeout: 120000 });
run('soffice', ['--headless', `-env:UserInstallation=file://${dir}/profile`, '--convert-to', 'pdf', '--outdir', dir, file]);
const pdf = path.join(dir, 'plan.pdf'), text = run('pdftotext', ['-layout', pdf, '-']), images = run('pdfimages', ['-list', pdf]).split('\n').filter((l) => /^\s*\d+\s+\d+\s+image/.test(l));
const checks = [
  ['LibreOffice opened the file and made a PDF', fs.existsSync(pdf)],
  ['the heading, the formatted words and the list text are in it', ['Annual plan', 'First task', 'Second task', 'Visit the site for details.'].every((t) => text.includes(t)) && /Revenue grows in March and April1?\./.test(text)],
  ['the bullet and the number of the lists are drawn', /•\s+First task/.test(text) && /1\.\s+Second task/.test(text)],
  ['the footer has its text and the real page number and count', /Plan, page 1 of 2/.test(text) && /Plan, page 2 of 2/.test(text)],
  ['the header is there', /Confidential/.test(text)],
  ['the picture is in the PDF', images.length === 1],
  ['the footnote has its mark in the text and its words at the foot of the page', /April1\./.test(text) && /^\s*1 Preliminary figures\./m.test(text)],
  ['the page break made a second page', (text.match(/\f/g) || []).length >= 1 && /Closing words\./.test(text.split('\f')[1] || '')],
];
// the page setup, checked on its own: A4 landscape is wider than tall, and LibreOffice must say so
const land = edit(r.buf, [{ op: 'page', size: 'a4', orientation: 'landscape', margins: 'narrow' }]);
if (!land.buf) { console.log('FAIL the page edit made nothing:', land.notes.join(' ')); process.exit(1); }
const f2 = path.join(dir, 'land.docx'); fs.writeFileSync(f2, land.buf); run('soffice', ['--headless', `-env:UserInstallation=file://${dir}/profile`, '--convert-to', 'pdf', '--outdir', dir, f2]);
const sizes = run('pdfinfo', [path.join(dir, 'land.pdf')]), m = /Page size:\s+([\d.]+) x ([\d.]+) pts/.exec(sizes);
checks.push(['the page setup gives an A4 landscape page', !!m && Math.abs(Number(m[1]) - 841.9) < 2 && Math.abs(Number(m[2]) - 595.3) < 2]);
let failed = 0; for (const [name, ok] of checks) { console.log(ok ? 'PASS' : 'FAIL', name); if (!ok) failed++; }
if (failed) console.log('\n' + text.slice(0, 1500));
fs.rmSync(dir, { recursive: true, force: true }); process.exit(failed ? 1 : 0);
