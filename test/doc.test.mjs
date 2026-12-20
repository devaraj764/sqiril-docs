import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const root = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'docs-')));
const outside = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'docs-out-')));
process.env.SQIRIL_APP_FOLDERS = root;
const { zip } = await import('../src/office/office.js');
const tools = Object.fromEntries((await import('../src/tools/doc.js')).default.map((t) => [t.name, t]));
const app = JSON.parse(fs.readFileSync(new URL('../app.json', import.meta.url), 'utf8'));
after(() => { fs.rmSync(root, { recursive: true, force: true }); fs.rmSync(outside, { recursive: true, force: true }); });

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const paras = (...t) => t.map((x) => (Array.isArray(x) ? `<w:p><w:pPr><w:pStyle w:val="${x[0]}"/></w:pPr><w:r><w:t>${x[1]}</w:t></w:r></w:p>` : `<w:p><w:r><w:t>${x}</w:t></w:r></w:p>`)).join('');
const docx = (body) => zip([
  { name: '[Content_Types].xml', data: '<Types/>' },
  { name: 'word/document.xml', data: `<?xml version="1.0"?><w:document ${W}><w:body>${body}</w:body></w:document>` },
  { name: 'word/styles.xml', data: `<w:styles ${W}><w:style w:styleId="Heading1"/><w:style w:styleId="Title"/></w:styles>` },
]);
const run = (name, args) => tools[name].run(args);
const json = async (name, args) => JSON.parse(await run(name, args));
const file = (n) => path.join(root, n);
const fresh = (n, body = paras(['Heading1', 'Plan'], 'We start in May.', 'We ship in June.')) => { fs.writeFileSync(file(n), docx(body)); return file(n); };

test('app.json lists exactly the tools the program offers, with the right changes flag, and names a screen', () => {
  const offered = new Map(Object.values(tools).map((t) => [t.name, t]));
  assert.deepEqual([...offered.keys()].sort(), app.tools.map((t) => t.name).sort());
  for (const t of app.tools) assert.equal(t.changes, !offered.get(t.name).readOnly, t.name);
  assert.deepEqual(app.screen, { dir: 'ui', entry: 'index.html', opens: ['.docx'] }); assert.equal(app.folders, true);
});

test("docs_list finds Word files in the allowed folders, newest first, and skips hidden, temporary and Sqiril's own folders", async () => {
  const a = fresh('old.docx'), b = fresh('new.docx'); fs.mkdirSync(file('sub')); fs.writeFileSync(file('sub/deep.docx'), fs.readFileSync(a));
  const t = Date.now() / 1000; fs.utimesSync(a, t - 1000, t - 1000); fs.utimesSync(file('sub/deep.docx'), t - 500, t - 500); fs.utimesSync(b, t, t);
  for (const bad of ['.hidden.docx', '~$lock.docx', 'Sqiril undo/x.docx', 'node_modules/z.docx']) { fs.mkdirSync(path.dirname(file(bad)), { recursive: true }); fs.writeFileSync(file(bad), fs.readFileSync(a)); }
  fs.writeFileSync(file('notes.txt'), 'x');
  const r = await json('docs_list', {});
  assert.deepEqual(r.files.map((f) => f.name), ['new.docx', 'deep.docx', 'old.docx']); assert.equal(r.more, false);
});

test('doc_load gives the paragraphs for the editor; doc_version tells when the file changed', async () => {
  const f = fresh('load.docx');
  const d = await json('doc_load', { path: f });
  assert.equal(d.name, 'load.docx'); assert.deepEqual(d.paragraphs.map((p) => [p.k, p.text]), [['h1', 'Plan'], ['p', 'We start in May.'], ['p', 'We ship in June.']]);
  const v = await json('doc_version', { path: f });
  assert.equal(v.mtimeMs, fs.statSync(f).mtimeMs);
});

test('doc_read numbers the paragraphs, names their kind, and reads a part of a long document', async () => {
  const f = fresh('read.docx');
  const t = await run('doc_read', { path: f });
  assert.match(t, /read\.docx: 3 paragraphs/); assert.match(t, /\[0\] \(Heading 1\) Plan/); assert.match(t, /\[2\] We ship in June\./);
  assert.doesNotMatch(await run('doc_read', { path: f, from: 1, to: 1 }), /Plan|June/);
  const long = fresh('long.docx', Array.from({ length: 800 }, (_, i) => paras(`Paragraph number ${i} has some text in it to fill the page.`)).join(''));
  const cut = await run('doc_read', { path: long });
  assert.match(cut, /\[cut at paragraph \d+: the document has 800 paragraphs\. Ask for from: \d+/);
  const next = Number(/from: (\d+)/.exec(cut)[1]);
  assert.match(await run('doc_read', { path: long, from: next, to: next }), new RegExp(`\\[${next}\\] Paragraph number ${next} `));
});

test("doc_apply changes the file in place, can be undone, and doc_changes shows what changed", async () => {
  const f = fresh('apply.docx'), before = fs.readFileSync(f);
  const said = await run('doc_apply', { path: f, label: 'Move the launch', edits: [{ op: 'replace', find: 'June', replace: 'July' }, { op: 'insert', after: 2, text: 'Then we rest.' }] });
  assert.match(said, /replaced "June" 1 time/); assert.match(said, /new paragraph after 2/);
  assert.match(await run('doc_read', { path: f }), /We ship in July\.\n\[3\] Then we rest\./);
  const { turns } = await json('doc_changes', { path: f });
  assert.equal(turns.length, 1); assert.equal(turns[0].label, 'Move the launch');
  assert.deepEqual(turns[0].changes.map((c) => [c.type, c.before, c.after]), [['changed', 'We ship in June.', 'We ship in July.'], ['added', undefined, 'Then we rest.']]);
  await run('doc_undo', { path: f, change: turns[0].id });
  assert.deepEqual(fs.readFileSync(f), before, 'undo brings the file back exactly');
  assert.deepEqual((await json('doc_changes', { path: f })).turns, []);
});

test('your own edits are saved but are not listed as the Copilot\'s; keep makes a change permanent', async () => {
  const f = fresh('mine.docx');
  await run('doc_save_edits', { path: f, edits: [{ op: 'set', paragraph: 1, text: 'We start in April.', expect: 'We start in May.' }] });
  assert.deepEqual((await json('doc_changes', { path: f })).turns, []);
  await run('doc_apply', { path: f, edits: [{ op: 'set', paragraph: 2, text: 'We ship later.' }] });
  const { turns } = await json('doc_changes', { path: f });
  assert.equal(turns.length, 1);
  await run('doc_keep', { path: f, change: turns[0].id });
  assert.deepEqual((await json('doc_changes', { path: f })).turns, []);
  assert.match(await run('doc_read', { path: f }), /We start in April\.\n\[2\] We ship later\./);
});

test('a save that does not apply says why, a stale paragraph is refused, and nothing is saved', async () => {
  const f = fresh('refuse.docx'), before = fs.readFileSync(f);
  assert.match(await run('doc_apply', { path: f, edits: [{ op: 'replace', find: 'nothing', replace: 'x' }] }), /Nothing was changed\. Not done: Did not find/);
  assert.match(await run('doc_save_edits', { path: f, edits: [{ op: 'set', paragraph: 0, text: 'x', expect: 'old' }] }), /changed since you read it/);
  assert.match(await run('doc_apply', { path: f, edits: [{ op: 'insert', after: 0, text: 'x', style: 'heading3' }] }), /no "Heading3" style/);
  assert.deepEqual(fs.readFileSync(f), before);
  await assert.rejects(() => run('doc_apply', { path: f, edits: [] }), /Give the edits as a list/);
  await assert.rejects(() => run('doc_apply', { path: f, edits: Array.from({ length: 301 }, () => ({ op: 'delete', paragraph: 0 })) }), /At most 300/);
});

test('files outside the allowed folders and files of another type are refused', async () => {
  const out = path.join(outside, 'secret.docx'); fs.writeFileSync(out, docx(paras('nope')));
  await assert.rejects(() => run('doc_read', { path: out }), /folder/i);
  await assert.rejects(() => run('doc_apply', { path: out, edits: [{ op: 'set', paragraph: 0, text: 'x' }] }), /folder/i);
  fs.writeFileSync(file('plain.txt'), 'hi');
  await assert.rejects(() => run('doc_read', { path: file('plain.txt') }), /Word/);
  fs.writeFileSync(file('broken.docx'), 'not a zip at all');
  await assert.rejects(() => run('doc_read', { path: file('broken.docx') }));
});

test("the Copilot's change list is what it left, not what you did to the file after it", async () => {
  const f = fresh('after.docx');
  await run('doc_apply', { path: f, label: 'Move the launch', edits: [{ op: 'replace', find: 'June', replace: 'July' }] });
  await run('doc_save_edits', { path: f, edits: [{ op: 'insert', after: 0, text: 'Typed by the person.' }] });
  const { turns } = await json('doc_changes', { path: f });
  assert.equal(turns.length, 1);
  assert.deepEqual(turns[0].changes.map((c) => [c.type, c.before, c.after]), [['changed', 'We ship in June.', 'We ship in July.']], 'the new paragraph is yours, not the Copilot\'s');
});

test("a change of how text looks is a change the Copilot can make, and the list says it is formatting", async () => {
  const f = fresh('look.docx'), said = await run('doc_apply', { path: f, label: 'Make it loud', edits: [{ op: 'format', paragraph: 2, find: 'ship', set: { b: true, c: '#ff0000' } }, { op: 'paragraph', paragraph: 0, set: { al: 'center' } }] });
  assert.match(said, /paragraph 2 formatting/); assert.match(said, /paragraph 0 layout/);
  assert.match(await run('doc_read', { path: f }), /We ship in June\./, 'the text is untouched');
  const { turns } = await json('doc_changes', { path: f });
  assert.deepEqual(turns[0].changes.map((c) => [c.type, c.i, !!c.format]), [['changed', 0, true], ['changed', 2, true]]);
  const bad = await run('doc_apply', { path: f, edits: [{ op: 'format', paragraph: 2, find: 'nothing', set: { b: true } }] });
  assert.match(bad, /does not contain/);
});
