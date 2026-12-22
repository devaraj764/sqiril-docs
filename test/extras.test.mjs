import test from 'node:test';
import assert from 'node:assert/strict';
import { edit, model, notesOf } from '../src/office/docx.js';
import { makeDocx } from '../src/office/office.js';
import { unzip } from '../src/office/extract.js';

const md = '# Intro\n\nHello world.\n\n## Part one\n\nText here.\n\n## Part two\n\nMore.';
const doc = () => makeDocx(md);
const xmlOf = (buf) => unzip(buf, (n) => n === 'word/document.xml')['word/document.xml'].toString('utf8');

test('bookmark names a place and a link can go to it', () => {
  const a = edit(doc(), [{ op: 'bookmark', paragraph: 0, name: 'top' }]);
  assert.deepEqual(a.notes, []); assert.match(xmlOf(a.buf), /<w:bookmarkStart w:id="0" w:name="top"\/>[\s\S]*<w:bookmarkEnd w:id="0"\/>/);
  const b = edit(a.buf, [{ op: 'link', paragraph: 2, find: 'Hello', anchor: 'top' }]);
  assert.deepEqual(b.notes, []); assert.match(xmlOf(b.buf), /<w:hyperlink w:anchor="top"/);
  assert.equal(model(b.buf).paragraphs.length, model(a.buf).paragraphs.length);
});
test('bookmark and anchor mistakes are said, not guessed', () => {
  assert.match(edit(doc(), [{ op: 'bookmark', paragraph: 0, name: '1 bad' }]).notes[0], /letters, digits/);
  assert.match(edit(doc(), [{ op: 'link', paragraph: 2, find: 'Hello', anchor: 'nowhere' }]).notes[0], /no bookmark/);
  const a = edit(doc(), [{ op: 'bookmark', paragraph: 0, name: 'top' }]);
  assert.match(edit(a.buf, [{ op: 'bookmark', paragraph: 2, name: 'top' }]).notes[0], /already/);
});
test('toc lists the headings as links and leaves the rest alone', () => {
  const before = model(doc()).paragraphs.length;
  const r = edit(doc(), [{ op: 'toc', before: 0 }]); assert.deepEqual(r.notes, []);
  const x = xmlOf(r.buf);
  assert.match(x, /TOC \\o "1-3"/); assert.match(x, /w:dirty="true"/);
  for (const h of ['Intro', 'Part one', 'Part two']) assert.match(x, new RegExp(`w:anchor="_Toc\\d+"[^>]*><w:r><w:t[^>]*>${h}<`));
  assert.equal((x.match(/<w:fldChar w:fldCharType="begin"/g) || []).length, 1); assert.equal((x.match(/<w:fldChar w:fldCharType="end"/g) || []).length, 1);
  assert.equal(model(r.buf).paragraphs.length, before + 1 + 3); // a title and three entries
  assert.equal(edit(doc(), [{ op: 'toc', before: 0, levels: 1 }]).done.length, 1);
});
test('props set the title and author', () => {
  const r = edit(doc(), [{ op: 'props', title: 'My <doc>', author: 'Deva' }]); assert.deepEqual(r.notes, []);
  const core = unzip(r.buf, (n) => n === 'docProps/core.xml')['docProps/core.xml'].toString('utf8');
  assert.match(core, /<dc:title>My &lt;doc&gt;<\/dc:title>/); assert.match(core, /<dc:creator>Deva<\/dc:creator>/);
  const again = edit(r.buf, [{ op: 'props', title: 'Second' }]);
  const c2 = unzip(again.buf, (n) => n === 'docProps/core.xml')['docProps/core.xml'].toString('utf8');
  assert.equal((c2.match(/<dc:title>/g) || []).length, 1); assert.match(c2, /Deva/);
  assert.match(edit(doc(), [{ op: 'props' }]).notes[0], /need/);
});
test('cellfmt shades a cell, a row, a column or the table', () => {
  const t = edit(doc(), [{ op: 'table', after: 2, rows: 2, cols: 2 }]).buf;
  const cell = model(t).paragraphs.find((p) => p.tbl && p.tbl.row === 1 && p.tbl.col === 1).i;
  const one = edit(t, [{ op: 'cellfmt', paragraph: cell, shade: '#d9e2f3', valign: 'center' }]);
  assert.deepEqual(one.notes, []); assert.equal((xmlOf(one.buf).match(/w:fill="D9E2F3"/g) || []).length, 1); assert.match(xmlOf(one.buf), /<w:vAlign w:val="center"\/>/);
  assert.equal((xmlOf(edit(t, [{ op: 'cellfmt', paragraph: cell, shade: '#ff0000', scope: 'row' }]).buf).match(/w:fill="FF0000"/g) || []).length, 2);
  assert.equal((xmlOf(edit(t, [{ op: 'cellfmt', paragraph: cell, shade: '#ff0000', scope: 'column' }]).buf).match(/w:fill="FF0000"/g) || []).length, 2);
  assert.equal((xmlOf(edit(t, [{ op: 'cellfmt', paragraph: cell, shade: '#ff0000', scope: 'table' }]).buf).match(/w:fill="FF0000"/g) || []).length, 4);
  const clear = edit(one.buf, [{ op: 'cellfmt', paragraph: cell, shade: null }]); assert.doesNotMatch(xmlOf(clear.buf), /w:fill=/);
  assert.match(edit(t, [{ op: 'cellfmt', paragraph: cell, shade: 'red' }]).notes[0], /colour/);
  assert.match(edit(doc(), [{ op: 'cellfmt', paragraph: 0, shade: '#ffffff' }]).notes[0], /not in a table/);
});
