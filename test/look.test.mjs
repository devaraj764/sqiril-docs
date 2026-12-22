import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const root = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'docs-look-')));
process.env.SQIRIL_APP_FOLDERS = root;
const { makeDocx } = await import('../src/office/office.js');
const tools = Object.fromEntries((await import('../src/tools/doc.js')).default.map((t) => [t.name, t]));
after(() => fs.rmSync(root, { recursive: true, force: true }));
const json = async (name, args) => JSON.parse(await tools[name].run(args));
const file = (n) => path.join(root, n);
const md = '# Plan\n\nWe start in May.\n\n## Costs\n\nWe ship in June, in MAY too.\n\n- one\n- two';
const fresh = (n, text = md) => { fs.writeFileSync(file(n), makeDocx(text)); return file(n); };

test('doc_outline lists the headings with their paragraph numbers and levels', async () => {
  const r = await json('doc_outline', { path: fresh('a.docx') });
  assert.deepEqual(r.headings.map((h) => [h.level, h.text]), [[1, 'Plan'], [2, 'Costs']]);
  assert.equal(r.headings[0].paragraph, 0);
  assert.equal(r.more, false);
});

test('doc_find gives every place a phrase occurs, ignoring case unless asked', async () => {
  const p = fresh('b.docx');
  const r = await json('doc_find', { path: p, text: 'may' });
  assert.equal(r.count, 2);
  assert.ok(r.hits.every((h) => /may/i.test(h.context)));
  assert.equal((await json('doc_find', { path: p, text: 'may', matchCase: true })).count, 0);
  assert.equal((await json('doc_find', { path: p, text: 'MAY', matchCase: true })).count, 1);
  assert.equal((await json('doc_find', { path: p, text: 'nothing here' })).count, 0);
  await assert.rejects(() => tools.doc_find.run({ path: p, text: ' ' }), /words to look for/);
});

test('doc_stats counts words, headings, list items and the page', async () => {
  const r = await json('doc_stats', { path: fresh('c.docx') });
  assert.equal(r.headings, 2); assert.equal(r.tables, 0); assert.equal(r.comments, 0);
  assert.ok(r.words >= 14 && r.paragraphs >= 6);
  assert.ok(r.page.w > 500 && r.page.h > 700);
});

test('doc_comments and doc_tables answer with nothing for a plain document', async () => {
  const p = fresh('d.docx');
  assert.deepEqual(await json('doc_comments', { path: p }), { comments: [] });
  assert.deepEqual(await json('doc_tables', { path: p }), { tables: [] });
});

test('doc_tables reads a table the Copilot added, as a grid with the paragraph of each cell; doc_comments finds a comment and its paragraph', async () => {
  const p = fresh('e.docx');
  await tools.doc_apply.run({ path: p, edits: [{ op: 'table', after: 2, rows: 2, cols: 2 }] });
  const t0 = await json('doc_tables', { path: p });
  assert.equal(t0.tables.length, 1); assert.equal(t0.tables[0].rows.length, 2); assert.equal(t0.tables[0].rows[0].length, 2);
  const cell = t0.tables[0].rows[1][1].paragraph;
  await tools.doc_apply.run({ path: p, edits: [{ op: 'set', paragraph: cell, text: 'Total' }] });
  const t1 = await json('doc_tables', { path: p, table: 1 });
  assert.equal(t1.tables[0].rows[1][1].text, 'Total');
  assert.deepEqual((await json('doc_tables', { path: p, table: 7 })).tables, []);
  await tools.doc_apply.run({ path: p, edits: [{ op: 'comment', paragraph: 2, text: 'Check the date' }] });
  const c = await json('doc_comments', { path: p });
  assert.equal(c.comments.length, 1); assert.equal(c.comments[0].text, 'Check the date'); assert.equal(c.comments[0].author, 'Copilot'); assert.equal(c.comments[0].paragraph, 2);
});

test('doc_read with formatting shows how paragraphs look', async () => {
  const p = fresh('f.docx');
  const plain = await tools.doc_read.run({ path: p }), look = await tools.doc_read.run({ path: p, formatting: true });
  assert.ok(!/\{/.test(plain)); assert.match(look, /\{[^}]*Calibri[^}]*bold/);
});

test('doc_create makes a new document, never replaces one unless asked, and stays in the allowed folders', async () => {
  const p = file('new/made.docx');
  const said = await tools.doc_create.run({ path: p, text: '# Hello\n\nA new page.' });
  assert.match(said, /Made made\.docx/);
  assert.equal((await json('doc_outline', { path: p })).headings[0].text, 'Hello');
  await assert.rejects(() => tools.doc_create.run({ path: p, text: 'x' }), /already exists/);
  await tools.doc_create.run({ path: p, text: '# Again', overwrite: true });
  assert.equal((await json('doc_outline', { path: p })).headings[0].text, 'Again');
  await assert.rejects(() => tools.doc_create.run({ path: path.join(os.tmpdir(), 'elsewhere.docx'), text: 'x' }), /allow|folder|outside/i);
  await assert.rejects(() => tools.doc_create.run({ path: file('x.txt'), text: 'x' }), /right ending|\.docx/i);
});
