import test from 'node:test';
import assert from 'node:assert/strict';
import { edit, model, suggestions } from '../src/office/docx.js';
import { makeDocx } from '../src/office/office.js';
import { unzip } from '../src/office/extract.js';

const xmlOf = (buf) => unzip(buf, (n) => n === 'word/document.xml')['word/document.xml'].toString('utf8');
const texts = (b) => model(b).paragraphs.map((p) => p.text);
const base = () => makeDocx('# Title\n\nThe quick brown fox.\n\nSecond paragraph.');
const idx = (b, t) => model(b).paragraphs.findIndex((p) => p.text === t);

test('a replace as a suggestion marks old words deleted and new ones inserted', () => {
  const b = base(), r = edit(b, [{ op: 'replace', find: 'quick', replace: 'slow' }], { suggest: true, author: 'Copilot' });
  assert.deepEqual(r.notes, []); const x = xmlOf(r.buf);
  assert.match(x, /<w:del w:id="\d+" w:author="Copilot" w:date="[^"]+"><w:r>[\s\S]*?<w:delText xml:space="preserve">quick<\/w:delText>/);
  assert.match(x, /<w:ins w:id="\d+" w:author="Copilot"[^>]*><w:r>[\s\S]*?<w:t xml:space="preserve">slow<\/w:t>/);
  assert.equal(texts(r.buf)[idx(b, 'The quick brown fox.')], 'The slow brown fox.'); // the text as read has the suggestion accepted
  const list = suggestions(r.buf); assert.deepEqual(list.map((s) => [s.kind, s.text, s.author]), [['deletion', 'quick', 'Copilot'], ['insertion', 'slow', 'Copilot']]);
});
test('rejecting puts the original back and accepting keeps the change', () => {
  const b = base(), s = edit(b, [{ op: 'set', paragraph: idx(b, 'Second paragraph.'), text: 'Second part.' }], { suggest: true }).buf;
  const rej = edit(s, [{ op: 'reject', all: true }]); assert.deepEqual(rej.notes, []); assert.deepEqual(texts(rej.buf), texts(b)); assert.doesNotMatch(xmlOf(rej.buf), /<w:(ins|del)\b|delText/);
  const acc = edit(s, [{ op: 'accept', all: true }]); assert.equal(texts(acc.buf)[idx(b, 'Second paragraph.')], 'Second part.'); assert.doesNotMatch(xmlOf(acc.buf), /<w:(ins|del)\b|delText/);
  const one = suggestions(s)[0].id, part = edit(s, [{ op: 'accept', id: one }]); assert.equal(suggestions(part.buf).length, suggestions(s).length - 1);
});
test('a paragraph inserted or deleted as a suggestion', () => {
  const b = base(), i = idx(b, 'The quick brown fox.');
  const ins = edit(b, [{ op: 'insert', after: i, text: 'Brand new.' }], { suggest: true });
  assert.deepEqual(suggestions(ins.buf).map((s) => s.kind).sort(), ['insertion', 'new paragraph']);
  const gone = edit(ins.buf, [{ op: 'reject', all: true }]); assert.deepEqual(texts(gone.buf), texts(b));
  assert.equal(model(gone.buf).paragraphs.length, model(b).paragraphs.length);
  const del = edit(b, [{ op: 'delete', paragraph: i }], { suggest: true }); assert.deepEqual(del.notes, []);
  assert.deepEqual(suggestions(del.buf).map((s) => s.kind).sort(), ['deleted paragraph', 'deletion']);
  assert.equal(edit(del.buf, [{ op: 'reject', all: true }]).buf && texts(edit(del.buf, [{ op: 'reject', all: true }]).buf)[i], 'The quick brown fox.');
  const acc = edit(del.buf, [{ op: 'accept', all: true }]); assert.equal(model(acc.buf).paragraphs.length, model(b).paragraphs.length - 1);
});
test('mistakes with suggestions are said', () => {
  assert.match(edit(base(), [{ op: 'accept' }]).notes[0], /id .* or all/);
  assert.match(edit(base(), [{ op: 'accept', all: true }]).notes[0], /no suggestions/);
  assert.match(edit(base(), [{ op: 'reject', id: 5 }]).notes[0], /no suggestion 5/);
  // without suggest, a replace changes the text outright
  assert.doesNotMatch(xmlOf(edit(base(), [{ op: 'replace', find: 'quick', replace: 'slow' }]).buf), /<w:del /);
});
