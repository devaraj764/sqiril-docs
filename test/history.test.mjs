import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const root = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'docs-hist-')));
process.env.SQIRIL_APP_FOLDERS = root;
const { zip } = await import('../src/office/office.js');
const tools = Object.fromEntries((await import('../src/tools/doc.js')).default.map((t) => [t.name, t]));
const { model } = await import('../src/office/docx.js');
const { unzip } = await import('../src/office/extract.js');
after(() => fs.rmSync(root, { recursive: true, force: true }));

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const docx = (...t) => zip([{ name: '[Content_Types].xml', data: '<Types/>' }, { name: 'word/document.xml', data: `<w:document ${W}><w:body>${t.map((x) => `<w:p><w:r><w:t>${x}</w:t></w:r></w:p>`).join('')}</w:body></w:document>` }]);
const run = (n, a) => tools[n].run(a);
const texts = (f) => model(fs.readFileSync(f)).paragraphs.map((p) => p.text);
const xml = (f) => unzip(fs.readFileSync(f), (n) => n === 'word/document.xml')['word/document.xml'].toString('utf8');
const hist = async (f) => JSON.parse(await run('doc_history', { path: f }));
const fresh = (n) => { const f = path.join(root, n); fs.writeFileSync(f, docx('One', 'Two')); return f; };
const edit = (f, ...edits) => run('doc_save_edits', { path: f, edits });

test('a fresh file has nothing to undo; your edits can be stepped back and forward, exactly', async () => {
  const f = fresh('a.docx'); const original = fs.readFileSync(f);
  assert.deepEqual(await hist(f), { canUndo: false, canRedo: false });
  await edit(f, { op: 'set', paragraph: 0, text: 'Uno' });
  await edit(f, { op: 'format', paragraph: 1, set: { b: true } });
  assert.deepEqual(await hist(f), { canUndo: true, canRedo: false });
  await run('doc_step_back', { path: f });
  assert.deepEqual(texts(f), ['Uno', 'Two']); assert.doesNotMatch(xml(f), /<w:b\/>/); // the bold is undone
  assert.deepEqual(await hist(f), { canUndo: true, canRedo: true });
  await run('doc_step_back', { path: f });
  assert.ok(fs.readFileSync(f).equals(original), 'back to the exact original bytes');
  assert.deepEqual(await hist(f), { canUndo: false, canRedo: true });
  await run('doc_step_forward', { path: f }); await run('doc_step_forward', { path: f });
  assert.deepEqual(texts(f), ['Uno', 'Two']); assert.match(xml(f), /<w:b\/>/);
  assert.deepEqual(await hist(f), { canUndo: true, canRedo: false });
  await assert.rejects(() => run('doc_step_forward', { path: f }), /nothing to redo/);
});

test('a new edit after undoing drops what could have been redone', async () => {
  const f = fresh('b.docx');
  await edit(f, { op: 'set', paragraph: 0, text: 'A' }); await edit(f, { op: 'set', paragraph: 0, text: 'B' });
  await run('doc_step_back', { path: f }); assert.deepEqual(texts(f), ['A', 'Two']);
  await edit(f, { op: 'set', paragraph: 1, text: 'C' });
  assert.deepEqual(await hist(f), { canUndo: true, canRedo: false });
  await run('doc_step_back', { path: f }); assert.deepEqual(texts(f), ['A', 'Two']);
});

test('if something else changed the file, undo refuses and the next edit starts a new history', async () => {
  const f = fresh('c.docx');
  await edit(f, { op: 'set', paragraph: 0, text: 'Mine' });
  fs.writeFileSync(f, docx('Changed outside', 'Two'));
  assert.deepEqual(await hist(f), { canUndo: false, canRedo: false });
  await assert.rejects(() => run('doc_step_back', { path: f }), /changed by something else/);
  assert.deepEqual(texts(f), ['Changed outside', 'Two']); // nothing was lost
  await edit(f, { op: 'set', paragraph: 1, text: 'Next' });
  assert.deepEqual(await hist(f), { canUndo: true, canRedo: false });
  await run('doc_step_back', { path: f }); assert.deepEqual(texts(f), ['Changed outside', 'Two']);
});

test("the Copilot's changes are not in your history, and a file outside the folders is refused", async () => {
  const f = fresh('d.docx');
  await run('doc_apply', { path: f, edits: [{ op: 'set', paragraph: 0, text: 'By the Copilot' }] });
  assert.deepEqual(await hist(f), { canUndo: false, canRedo: false });
  const out = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'docs-hist-out-'))); fs.writeFileSync(path.join(out, 'x.docx'), docx('x'));
  await assert.rejects(() => run('doc_history', { path: path.join(out, 'x.docx') }), /outside|allowed|not/i); fs.rmSync(out, { recursive: true, force: true });
});

test('only the last 40 steps are kept', async () => {
  const f = fresh('e.docx');
  for (let i = 0; i < 45; i++) await edit(f, { op: 'set', paragraph: 0, text: `v${i}` });
  let back = 0; while ((await hist(f)).canUndo) { await run('doc_step_back', { path: f }); back++; }
  assert.equal(back, 39); // 40 snapshots = 39 steps back
  assert.deepEqual(texts(f), ['v5', 'Two']);
});
