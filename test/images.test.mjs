import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import zlib from 'node:zlib';

const root = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'docs-img-')));
process.env.SQIRIL_APP_FOLDERS = root;
const { zip } = await import('../src/office/office.js');
const { unzip } = await import('../src/office/extract.js');
const tools = Object.fromEntries((await import('../src/tools/doc.js')).default.map((t) => [t.name, t]));
const { model, edit } = await import('../src/office/docx.js');
const { sniff } = await import('../src/office/images.js');
after(() => fs.rmSync(root, { recursive: true, force: true }));

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const crc = (b) => { let c, t = []; for (let n = 0; n < 256; n++) { c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } let x = 0xffffffff; for (const v of b) x = t[(x ^ v) & 255] ^ (x >>> 8); return (x ^ 0xffffffff) >>> 0; };
const chunk = (type, data) => { const len = Buffer.alloc(4); len.writeUInt32BE(data.length); const td = Buffer.concat([Buffer.from(type), data]), c = Buffer.alloc(4); c.writeUInt32BE(crc(td)); return Buffer.concat([len, td, c]); };
/** A real PNG of w by h pixels, one colour. */
const png = (w, h, rgb = [200, 30, 30]) => {
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 2;
  const row = Buffer.concat([Buffer.from([0]), Buffer.from(Array.from({ length: w }, () => rgb).flat())]);
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk('IHDR', ihdr), chunk('IDAT', zlib.deflateSync(Buffer.concat(Array.from({ length: h }, () => row)))), chunk('IEND', Buffer.alloc(0))]);
};
const docx = (...t) => zip([{ name: '[Content_Types].xml', data: '<Types/>' }, { name: 'word/document.xml', data: `<w:document ${W}><w:body>${t.map((x) => `<w:p><w:r><w:t>${x}</w:t></w:r></w:p>`).join('')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>` }]);
const run = (n, a) => tools[n].run(a);
const part = (f, n) => unzip(fs.readFileSync(f), (x) => x === n)[n]?.toString('utf8');
const fresh = (n) => { const f = path.join(root, n); fs.writeFileSync(f, docx('One', 'Two')); return f; };
const load = async (f) => JSON.parse(await run('doc_load', { path: f }));

test('sniff reads the kind and size of PNG, JPEG and GIF, and refuses anything else', () => {
  assert.deepEqual(sniff(png(30, 20)), { ext: 'png', mime: 'image/png', w: 30, h: 20 });
  const gif = Buffer.concat([Buffer.from('GIF89a'), Buffer.from([7, 0, 5, 0]), Buffer.alloc(20)]);
  assert.deepEqual(sniff(gif), { ext: 'gif', mime: 'image/gif', w: 7, h: 5 });
  const jpg = Buffer.concat([Buffer.from([0xff, 0xd8, 0xff, 0xe0, 0, 4, 0, 0, 0xff, 0xc0, 0, 11, 8, 0, 40, 0, 60, 3]), Buffer.alloc(30)]);
  assert.deepEqual(sniff(jpg), { ext: 'jpg', mime: 'image/jpeg', w: 60, h: 40 });
  assert.equal(sniff(Buffer.from('<svg xmlns="http://www.w3.org/2000/svg"></svg>   ')), null);
  assert.equal(sniff(Buffer.alloc(100)), null);
});

test('a picture is added in its own paragraph with its part, relationship and content type; the document stays well formed', async () => {
  const f = fresh('a.docx'), img = path.join(root, 'p.png'); fs.writeFileSync(img, png(300, 150));
  const r = await run('doc_apply', { path: f, edits: [{ op: 'image', after: 0, path: img, alt: 'A red box' }] });
  assert.match(r, /picture after 0/);
  assert.ok(part(f, 'word/media/image1.png').length > 50);
  assert.match(part(f, '[Content_Types].xml'), /<Default Extension="png" ContentType="image\/png"\/>/);
  assert.match(part(f, 'word/_rels/document.xml.rels'), /Type="[^"]*\/image" Target="media\/image1.png"/);
  const doc = part(f, 'word/document.xml');
  assert.match(doc, /<wp:extent cx="2857500" cy="1428750"\/>/); // 300 px = 225 pt, at 12700 EMU a point
  assert.match(doc, /descr="A red box"/); assert.match(doc, /<a:blip r:embed="rId1"\/>/); assert.match(doc, /xmlns:r="http:\/\/schemas.openxmlformats.org\/officeDocument\/2006\/relationships"/);
  const open = (doc.match(/<w:p[ >]/g) || []).length, close = (doc.match(/<\/w:p>/g) || []).length; assert.equal(open, close);
  const m = await load(f);
  assert.deepEqual(m.paragraphs.map((p) => !!p.img), [false, true, false]);
  assert.deepEqual(m.paragraphs[1].pics.map((x) => ({ w: x.w, h: x.h, alt: x.alt })), [{ w: 225, h: 112.5, alt: 'A red box' }]);
  const media = JSON.parse(await run('doc_media', { path: f, rid: m.paragraphs[1].pics[0].rid }));
  assert.equal(media.mime, 'image/png'); assert.ok(Buffer.from(media.data, 'base64').equals(png(300, 150)));
});

test('a big picture is brought down to the width of the text; a second picture gets its own number and the same type is declared once', async () => {
  const f = fresh('b.docx'), big = path.join(root, 'big.png'); fs.writeFileSync(big, png(1600, 800));
  await run('doc_apply', { path: f, edits: [{ op: 'image', after: 1, path: big }] });
  await run('doc_apply', { path: f, edits: [{ op: 'image', after: 0, path: big, width: 100 }] });
  const doc = part(f, 'word/document.xml');
  assert.match(doc, /<wp:extent cx="5943600" cy="2971800"\/>/); // 6.5 inch of text at most: 468 pt
  assert.match(doc, /<wp:extent cx="1270000" cy="635000"\/>/);
  assert.ok(part(f, 'word/media/image1.png') && part(f, 'word/media/image2.png'));
  assert.equal((part(f, '[Content_Types].xml').match(/Extension="png"/g) || []).length, 1);
  assert.equal(new Set([...doc.matchAll(/<wp:docPr id="(\d+)"/g)].map((x) => x[1])).size, 2); // ids differ
});

test('imagesize keeps the shape; delete needs picture: true and then removes the picture paragraph', async () => {
  const f = fresh('c.docx'), img = path.join(root, 'c.png'); fs.writeFileSync(img, png(200, 100));
  await run('doc_apply', { path: f, edits: [{ op: 'image', after: 0, path: img }] });
  await run('doc_apply', { path: f, edits: [{ op: 'imagesize', paragraph: 1, width: 72 }] });
  assert.deepEqual((await load(f)).paragraphs[1].pics.map((x) => [x.w, x.h]), [[72, 36]]);
  assert.match(part(f, 'word/document.xml'), /<a:ext cx="914400" cy="457200"\/>/); // the picture's own size follows
  assert.match(await run('doc_apply', { path: f, edits: [{ op: 'imagesize', paragraph: 0, width: 50 }] }), /no picture/);
  assert.match(await run('doc_apply', { path: f, edits: [{ op: 'delete', paragraph: 1 }] }), /has a picture in it/);
  await run('doc_apply', { path: f, edits: [{ op: 'delete', paragraph: 1, picture: true }] });
  assert.deepEqual((await load(f)).paragraphs.map((p) => p.text), ['One', 'Two']);
});

test('what is not a picture, is too big, is in a table, or is outside the folders is refused with a sentence', async () => {
  const f = fresh('d.docx'), txt = path.join(root, 'x.png'); fs.writeFileSync(txt, Buffer.from('not really a picture, just text bytes here'));
  assert.match(await run('doc_apply', { path: f, edits: [{ op: 'image', after: 0, path: txt }] }), /PNG, JPEG or GIF/);
  const r = edit(docx('a'), [{ op: 'image', after: 0, bytes: Buffer.concat([png(10, 10), Buffer.alloc(9 * 1024 * 1024)]) }]); assert.match(r.notes.join(' '), /larger than 8 MB/);
  const out = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'docs-img-out-'))); fs.writeFileSync(path.join(out, 'o.png'), png(5, 5));
  await assert.rejects(() => run('doc_apply', { path: f, edits: [{ op: 'image', after: 0, path: path.join(out, 'o.png') }] }), /outside|allowed|not/i); fs.rmSync(out, { recursive: true, force: true });
  const inTable = zip([{ name: '[Content_Types].xml', data: '<Types/>' }, { name: 'word/document.xml', data: `<w:document ${W}><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>c</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>` }]);
  assert.match(edit(inTable, [{ op: 'image', after: 0, bytes: png(10, 10) }]).notes.join(' '), /in a table/);
});

test('the pictures already in a file stay byte for byte when the text is edited', async () => {
  const f = fresh('e.docx'), img = path.join(root, 'e.png'); fs.writeFileSync(img, png(50, 50, [1, 2, 3]));
  await run('doc_apply', { path: f, edits: [{ op: 'image', after: 0, path: img }] });
  const before = unzip(fs.readFileSync(f), (n) => n === 'word/media/image1.png')['word/media/image1.png'];
  await run('doc_save_edits', { path: f, edits: [{ op: 'set', paragraph: 0, text: 'Uno' }] });
  assert.ok(unzip(fs.readFileSync(f), (n) => n === 'word/media/image1.png')['word/media/image1.png'].equals(before));
  assert.equal(model(fs.readFileSync(f)).paragraphs[0].text, 'Uno');
});

test('alt text can be set on a picture, and one picture can be taken out of a paragraph that has text', async () => {
  const f = fresh('f.docx'), img = path.join(root, 'f.png'); fs.writeFileSync(img, png(40, 20));
  await run('doc_apply', { path: f, edits: [{ op: 'image', after: 0, path: img, alt: 'Old words' }] });
  await run('doc_apply', { path: f, edits: [{ op: 'imagealt', paragraph: 1, alt: 'A "blue" box & more' }] });
  assert.match(part(f, 'word/document.xml'), /descr="A &quot;blue&quot; box &amp; more"/);
  assert.equal((await load(f)).paragraphs[1].pics[0].alt, 'A "blue" box & more');
  assert.equal((part(f, 'word/document.xml').match(/descr=/g) || []).length, 1); // replaced, not added twice
  assert.match(await run('doc_apply', { path: f, edits: [{ op: 'imagealt', paragraph: 0, alt: 'x' }] }), /no picture/);
  // a paragraph with a word and a picture in it: only the picture goes
  const doc = part(f, 'word/document.xml').replace(/(<w:p><w:r><w:drawing>[\s\S]*?<\/w:drawing><\/w:r>)(<\/w:p>)/, '$1<w:r><w:t>caption</w:t></w:r>$2');
  const both = zip([{ name: '[Content_Types].xml', data: part(f, '[Content_Types].xml') }, { name: 'word/document.xml', data: doc }, { name: 'word/_rels/document.xml.rels', data: part(f, 'word/_rels/document.xml.rels') }, { name: 'word/media/image1.png', data: png(40, 20) }]);
  fs.writeFileSync(f, both);
  assert.equal((await load(f)).paragraphs[1].text, 'caption');
  await run('doc_apply', { path: f, edits: [{ op: 'imagedelete', paragraph: 1 }] });
  const m = await load(f); assert.deepEqual(m.paragraphs.map((p) => p.text), ['One', 'caption', 'Two']); assert.equal(m.paragraphs[1].pics, undefined);
  assert.doesNotMatch(part(f, 'word/document.xml'), /<w:drawing/);
});
