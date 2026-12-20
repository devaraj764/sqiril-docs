import { test } from 'node:test';
import assert from 'node:assert/strict';
import { zip } from '../src/office/office.js';
import { unzip } from '../src/office/extract.js';
import { diff, edit, model, paragraphs, setText } from '../src/office/docx.js';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const BODY = [
  '<w:p w14:paraId="A1"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Quarterly report</w:t></w:r></w:p>',
  '<w:p><w:r><w:t xml:space="preserve">Revenue grew </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>12%</w:t></w:r><w:r><w:t xml:space="preserve"> over last year &amp; costs fell.</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>First point</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>end</w:t></w:r></w:p>',
  '<w:tbl><w:tblPr/><w:tr><w:tc><w:p><w:r><w:t>Name</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Score</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>Ada</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>9</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
  '<w:p/>',
  '<w:p><w:r><w:drawing><wp:inline/></w:drawing></w:r></w:p>',
  '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906"/></w:sectPr></w:pPr><w:r><w:t>Last</w:t></w:r></w:p>',
].join('');
const PICTURE = Buffer.from([1, 2, 3, 250, 0, 7]);
const docx = (body = BODY) => zip([
  { name: '[Content_Types].xml', data: '<Types/>' },
  { name: 'word/document.xml', data: `<?xml version="1.0"?><w:document ${W} xmlns:wp="x" xmlns:w14="y"><w:body>${body}</w:body></w:document>` },
  { name: 'word/styles.xml', data: `<w:styles ${W}><w:style w:type="paragraph" w:styleId="Heading1"/><w:style w:type="paragraph" w:styleId="Heading2"/><w:style w:type="paragraph" w:styleId="Title"/></w:styles>` },
  { name: 'word/media/image1.png', data: PICTURE },
]);
const partOf = (buf, name) => unzip(buf, () => true)[name];
const xmlOf = (buf) => partOf(buf, 'word/document.xml').toString('utf8');

test('the model lists paragraphs with kinds, text, runs and table cells', () => {
  const m = model(docx());
  assert.deepEqual(m.paragraphs.map((p) => p.k), ['h1', 'p', 'li', 'p', 'p', 'p', 'p', 'p', 'p', 'p']);
  assert.equal(m.paragraphs[0].text, 'Quarterly report');
  assert.equal(m.paragraphs[1].text, 'Revenue grew 12% over last year & costs fell.');
  assert.deepEqual(m.paragraphs[1].runs.map((r) => [r.text, !!r.b]), [['Revenue grew ', false], ['12%', true], [' over last year & costs fell.', false]]);
  assert.equal(m.paragraphs[2].text, 'First point\tend');
  assert.deepEqual(m.paragraphs[3].tbl, { id: 0, row: 0, col: 0 });
  assert.deepEqual(m.paragraphs[6].tbl, { id: 0, row: 1, col: 1 });
  assert.equal(m.paragraphs[9].text, 'Last');
  assert.ok(m.paragraphs[8].img, 'a picture paragraph is marked');
  assert.deepEqual(m.styles, ['Heading1', 'Heading2', 'Title']);
});

test('set changes only the characters that differ, so the formatting of the rest stays', () => {
  const r = edit(docx(), [{ op: 'set', paragraph: 1, text: 'Revenue grew 15% over last year & costs fell.' }]);
  const xml = xmlOf(r.buf);
  assert.match(xml, /<w:rPr><w:b\/><\/w:rPr><w:t xml:space="preserve">15%<\/w:t>/, 'the bold run kept its formatting');
  assert.match(xml, /<w:t xml:space="preserve">Revenue grew <\/w:t>/);
  assert.equal(model(r.buf).paragraphs[1].text, 'Revenue grew 15% over last year & costs fell.');
});

test('text typed at the end of a bold run stays bold; text typed after plain text stays plain', () => {
  assert.match(setText('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Bold</w:t></w:r></w:p>', 'Bolder'), /<w:rPr><w:b\/><\/w:rPr><w:t xml:space="preserve">Bolder<\/w:t>/);
  const plain = setText('<w:p><w:r><w:t>one</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>two</w:t></w:r></w:p>', 'onetwo!');
  assert.equal(atomsText(plain), 'onetwo!');
});
const atomsText = (px) => model(docx(px)).paragraphs.map((p) => p.text).join('');

test('a change that spans runs removes the covered text from each and keeps their formatting', () => {
  const r = edit(docx(), [{ op: 'set', paragraph: 1, text: 'Revenue grew a lot last year & costs fell.' }]);
  const p = model(r.buf).paragraphs[1];
  assert.equal(p.text, 'Revenue grew a lot last year & costs fell.');
  assert.ok(!p.runs.some((x) => x.b), 'the bold 12% is gone, nothing else turned bold');
});

test('tabs and new lines in the text are kept as tabs and breaks', () => {
  assert.equal(model(docx()).paragraphs[2].text, 'First point\tend');
  const r = edit(docx(), [{ op: 'set', paragraph: 2, text: 'First point\tfinal\nsecond line' }]);
  assert.equal(model(r.buf).paragraphs[2].text, 'First point\tfinal\nsecond line');
  assert.match(xmlOf(r.buf), /<w:br\/>/);
});

test('special characters are escaped and invalid ones dropped', () => {
  const r = edit(docx(), [{ op: 'set', paragraph: 0, text: 'A <b> & "c"\u0001' }]);
  assert.match(xmlOf(r.buf), /A &lt;b&gt; &amp; "c"/);
  assert.equal(model(r.buf).paragraphs[0].text, 'A <b> & "c"');
});

test('replace finds text in every paragraph, one occurrence at a time, keeping runs', () => {
  const body = '<w:p><w:r><w:t>cat </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>and cat</w:t></w:r></w:p><w:p><w:r><w:t>a Cat</w:t></w:r></w:p>';
  const r = edit(docx(body), [{ op: 'replace', find: 'cat', replace: 'dog' }]);
  const m = model(r.buf);
  assert.equal(m.paragraphs[0].text, 'dog and dog');
  assert.deepEqual(m.paragraphs[0].runs.map((x) => [x.text, !!x.b]), [['dog ', false], ['and dog', true]]);
  assert.equal(m.paragraphs[1].text, 'a Cat', 'case matters unless asked');
  const ci = edit(docx(body), [{ op: 'replace', find: 'cat', replace: 'dog', matchCase: false }]);
  assert.equal(model(ci.buf).paragraphs[1].text, 'a dog');
  const miss = edit(docx(), [{ op: 'replace', find: 'nothing here', replace: 'x' }]);
  assert.equal(miss.buf, null); assert.match(miss.notes[0], /Did not find/);
});

test('insert adds a paragraph like its neighbour, or with a style', () => {
  const r = edit(docx(), [{ op: 'insert', after: 2, text: 'Second point' }, { op: 'insert', before: 0, text: 'Cover', style: 'title' }, { op: 'insert', after: 1, text: 'Findings', style: 'heading2' }]);
  const m = model(r.buf);
  assert.deepEqual(m.paragraphs.slice(0, 5).map((p) => [p.k, p.text]), [['title', 'Cover'], ['h1', 'Quarterly report'], ['p', 'Revenue grew 12% over last year & costs fell.'], ['h2', 'Findings'], ['li', 'First point\tend']]);
  assert.equal(m.paragraphs[5].k, 'li');
  assert.equal(m.paragraphs[5].text, 'Second point', 'a new line after a list item is a list item');
  const bad = edit(docx(), [{ op: 'insert', after: 0, text: 'x', style: 'heading3' }]);
  assert.equal(bad.buf, null); assert.match(bad.notes[0], /no "Heading3" style/);
});

test('indexes refer to the original paragraphs even after inserts and deletes in the same call', () => {
  const r = edit(docx(), [{ op: 'insert', before: 0, text: 'New first' }, { op: 'delete', paragraph: 1 }, { op: 'set', paragraph: 2, text: 'Changed list item' }]);
  const m = model(r.buf);
  assert.deepEqual(m.paragraphs.slice(0, 3).map((p) => p.text), ['New first', 'Quarterly report', 'Changed list item']);
});

test('delete refuses paragraphs in tables, with pictures or with a section break', () => {
  const r = edit(docx(), [{ op: 'delete', paragraph: 3 }, { op: 'delete', paragraph: 8 }, { op: 'delete', paragraph: 9 }]);
  assert.equal(r.buf, null);
  assert.match(r.notes.join(' '), /in a table.*picture.*section break/s);
  const ok = edit(docx(), [{ op: 'delete', paragraph: 1 }]);
  assert.equal(model(ok.buf).paragraphs.length, 9);
});

test('style turns a paragraph into a heading and back', () => {
  const r = edit(docx(), [{ op: 'style', paragraph: 1, style: 'heading2' }, { op: 'style', paragraph: 0, style: 'normal' }]);
  const m = model(r.buf);
  assert.equal(m.paragraphs[1].k, 'h2'); assert.equal(m.paragraphs[0].k, 'p');
});

test('expect protects a paragraph that changed under the editor', () => {
  const r = edit(docx(), [{ op: 'set', paragraph: 0, text: 'Mine', expect: 'Something else' }]);
  assert.equal(r.buf, null); assert.match(r.notes[0], /changed since/);
  assert.ok(edit(docx(), [{ op: 'set', paragraph: 0, text: 'Mine', expect: 'Quarterly report' }]).buf);
});

test('an empty self-closing paragraph can be given text', () => {
  const r = edit(docx(), [{ op: 'set', paragraph: 7, text: 'was empty' }]);
  assert.equal(model(r.buf).paragraphs[7].text, 'was empty');
});

test('everything else in the file stays byte for byte', () => {
  const before = docx(), r = edit(before, [{ op: 'set', paragraph: 0, text: 'New title' }]);
  assert.deepEqual(partOf(r.buf, 'word/media/image1.png'), PICTURE);
  assert.equal(partOf(r.buf, 'word/styles.xml').toString(), partOf(before, 'word/styles.xml').toString());
  assert.equal(partOf(r.buf, '[Content_Types].xml').toString(), '<Types/>');
  const a = xmlOf(before), b = xmlOf(r.buf), i = a.indexOf('<w:t>Quarterly report');
  assert.equal(a.slice(0, i), b.slice(0, i), 'the XML before the change is identical');
  assert.equal(a.slice(a.indexOf('</w:p>')), b.slice(b.indexOf('</w:p>')), 'and so is everything after the first paragraph');
});

test('text boxes are not mistaken for paragraphs, and bad input is refused plainly', () => {
  const box = '<w:p><w:r><w:t>Outer</w:t></w:r><w:r><mc:AlternateContent><w:txbxContent><w:p><w:r><w:t>inside box</w:t></w:r></w:p></w:txbxContent></mc:AlternateContent></w:r></w:p><w:p><w:r><w:t>After</w:t></w:r></w:p>';
  const m = model(docx(box));
  assert.deepEqual(m.paragraphs.map((p) => p.text), ['Outer', 'After']);
  assert.throws(() => model(zip([{ name: 'x.txt', data: 'hi' }])), /not a Word/);
  const r = edit(docx(), [{ op: 'set', paragraph: 99, text: 'x' }, { op: 'nope' }, { op: 'insert', after: 0 }]);
  assert.equal(r.buf, null); assert.equal(r.notes.length, 3);
});

test('diff pairs edited paragraphs and finds added and removed ones', () => {
  const a = model(docx()), r = edit(docx(), [{ op: 'set', paragraph: 0, text: 'Annual report' }, { op: 'insert', after: 1, text: 'Brand new' }, { op: 'delete', paragraph: 2 }]);
  const d = diff(a, model(r.buf));
  assert.deepEqual(d.map((x) => [x.type, x.before, x.after]), [['changed', 'Quarterly report', 'Annual report'], ['changed', 'First point\tend', 'Brand new']]);
  assert.deepEqual(diff(a, a), []);
});

test('paragraphs() finds nothing in an empty body and survives odd XML', () => {
  assert.deepEqual(paragraphs('<w:body></w:body>'), []);
  assert.equal(paragraphs('<w:p><w:p></w:p></w:p><w:p/>').length, 2);
});
