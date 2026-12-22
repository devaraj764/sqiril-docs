import test from 'node:test';
import assert from 'node:assert/strict';
import { edit, model } from '../src/office/docx.js';
import { makeDocx } from '../src/office/office.js';
import { unzip } from '../src/office/extract.js';
import { toMarkdown } from '../src/office/markdown.js';

const xmlOf = (buf) => unzip(buf, (n) => n === 'word/document.xml')['word/document.xml'].toString('utf8');
const withTable = () => edit(makeDocx('# T\n\nintro'), [{ op: 'table', after: 2, rows: 3, cols: 3 }]).buf;
const cellAt = (b, row, col) => model(b).paragraphs.find((p) => p.tbl && p.tbl.row === row && p.tbl.col === col).i;

test('a header row is bold, repeats, and can be turned off', () => {
  let b = withTable(); b = edit(b, [{ op: 'set', paragraph: cellAt(b, 0, 0), text: 'Name' }]).buf;
  const on = edit(b, [{ op: 'cellfmt', paragraph: cellAt(b, 0, 0), header: true }]); assert.deepEqual(on.notes, []);
  assert.equal((xmlOf(on.buf).match(/<w:tblHeader\/>/g) || []).length, 1); assert.match(xmlOf(on.buf), /<w:b\/>[\s\S]*Name/);
  const off = edit(on.buf, [{ op: 'cellfmt', paragraph: cellAt(on.buf, 0, 0), header: false }]); assert.doesNotMatch(xmlOf(off.buf), /tblHeader/);
  const both = edit(b, [{ op: 'cellfmt', paragraph: cellAt(b, 0, 0), header: true, shade: '#eeeeee' }]); assert.deepEqual(both.notes, []);
  assert.match(xmlOf(both.buf), /tblHeader/); assert.match(xmlOf(both.buf), /w:fill="EEEEEE"/);
});
test('cells merge to the right and say when they cannot', () => {
  let b = withTable(); b = edit(b, [{ op: 'set', paragraph: cellAt(b, 1, 0), text: 'one' }]).buf; b = edit(b, [{ op: 'set', paragraph: cellAt(b, 1, 1), text: 'two' }]).buf;
  const r = edit(b, [{ op: 'cellmerge', paragraph: cellAt(b, 1, 0), count: 2 }]); assert.deepEqual(r.notes, []);
  assert.match(xmlOf(r.buf), /<w:gridSpan w:val="2"\/>/);
  const row1 = model(r.buf).paragraphs.filter((p) => p.tbl?.row === 1); assert.equal(row1.length, 3); assert.match(row1.map((p) => p.text).join('|'), /one.*two|one\|two/s);
  assert.match(edit(b, [{ op: 'cellmerge', paragraph: cellAt(b, 1, 2), count: 2 }]).notes[0], /too big/);
  assert.match(edit(r.buf, [{ op: 'cellmerge', paragraph: cellAt(r.buf, 1, 0), count: 2 }]).notes[0], /already has merged/);
});
test('a column gets a width', () => {
  const b = withTable(), r = edit(b, [{ op: 'colwidth', paragraph: cellAt(b, 0, 1), width: 100 }]); assert.deepEqual(r.notes, []);
  assert.equal((xmlOf(r.buf).match(/<w:tcW w:w="2000" w:type="dxa"\/>/g) || []).length, 3); assert.match(xmlOf(r.buf), /<w:gridCol w:w="2000"\/>/);
  assert.match(edit(b, [{ op: 'colwidth', paragraph: 0, width: 100 }]).notes[0], /not in a table/); assert.match(edit(b, [{ op: 'colwidth', paragraph: cellAt(b, 0, 1), width: 2 }]).notes[0], /points/);
});
test('page columns', () => {
  const r = edit(makeDocx('x'), [{ op: 'page', columns: 2 }]); assert.deepEqual(r.notes, []); assert.match(xmlOf(r.buf), /<w:cols w:num="2" w:space="720"\/>/);
  assert.equal((xmlOf(edit(r.buf, [{ op: 'page', columns: 3 }]).buf).match(/<w:cols /g) || []).length, 1);
  assert.match(edit(makeDocx('x'), [{ op: 'page', columns: 9 }]).notes[0], /1, 2, 3 or 4/);
});
test('markdown export', () => {
  let b = makeDocx('# Title\n\nSome **bold** and *it* text.\n\n- one\n- two\n\n1. first\n2. second'); b = edit(b, [{ op: 'table', after: 0, rows: 2, cols: 2 }]).buf;
  b = edit(b, [{ op: 'set', paragraph: cellAt(b, 0, 0), text: 'A' }, { op: 'set', paragraph: cellAt(b, 1, 1), text: 'D|x' }]).buf;
  const md = toMarkdown(model(b, { format: true }).paragraphs);
  assert.match(md, /^## Title|^# Title/m); assert.match(md, /\*\*bold\*\*/); assert.match(md, /\*it\*/); assert.match(md, /^- one\n- two/m); assert.match(md, /^1\. first\n2\. second/m);
  assert.match(md, /\| A \|  \|\n\| --- \| --- \|\n\|  \| D\\\|x \|/);
});
