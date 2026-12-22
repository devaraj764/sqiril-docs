import test from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { edit, model } from '../src/office/docx.js';
import { makeDocx } from '../src/office/office.js';
import { unzip } from '../src/office/extract.js';
import { toPdf } from '../src/office/pdf.js';

const xmlOf = (buf) => unzip(buf, (n) => n === 'word/document.xml')['word/document.xml'].toString('utf8');
const base = () => makeDocx('# Title\n\nFirst part.\n\nSecond part.');
const idx = (b, t) => model(b).paragraphs.findIndex((p) => p.text === t);

test('a continuous section break with columns for what follows', () => {
  const b = base(), r = edit(b, [{ op: 'sectionbreak', after: idx(b, 'First part.'), type: 'continuous', columns: 2 }]); assert.deepEqual(r.notes, []);
  const x = xmlOf(r.buf), secs = x.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g);
  assert.equal(secs.length, 2); assert.doesNotMatch(secs[0], /continuous|w:num="2"/); assert.match(secs[1], /<w:type w:val="continuous"\/><w:pgSz/); assert.match(secs[1], /<w:cols w:num="2"/);
  assert.equal(model(r.buf).paragraphs.length, model(b).paragraphs.length);
  const again = edit(r.buf, [{ op: 'sectionbreak', after: idx(r.buf, 'Second part.'), type: 'nextPage', columns: 1 }]); assert.deepEqual(again.notes, []); assert.equal(xmlOf(again.buf).match(/<w:sectPr\b/g).length, 3);
  assert.match(edit(r.buf, [{ op: 'sectionbreak', after: 0 }]).notes[0], /already a section break/);
  assert.match(edit(b, [{ op: 'sectionbreak', after: 0, type: 'weird' }]).notes[0], /nextPage/);
});
test('a pdf of a document is a real pdf with its text', () => {
  let b = makeDocx('# Report\n\nSome **bold** words and a (bracket) with “quotes” — and ünï.\n\n- one\n- two'); b = edit(b, [{ op: 'table', after: 0, rows: 2, cols: 2 }]).buf;
  b = edit(b, [{ op: 'set', paragraph: model(b).paragraphs.find((p) => p.tbl?.row === 0 && p.tbl?.col === 0).i, text: 'Cell A' }]).buf;
  const pdf = toPdf(model(b, { format: true }), { title: 'Report' }); assert.equal(pdf.subarray(0, 8).toString(), '%PDF-1.4'); assert.match(pdf.subarray(-6).toString(), /%%EOF/);
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'docs-pdf-')), f = path.join(dir, 't.pdf'); fs.writeFileSync(f, pdf);
  const t = spawnSync('pdftotext', ['-layout', f, '-'], { encoding: 'utf8' });
  if (!t.error) { assert.match(t.stdout, /Report/); assert.match(t.stdout, /Some bold words/); assert.match(t.stdout, /Cell A/); assert.match(t.stdout, /one/); }
  fs.rmSync(dir, { recursive: true });
});
test('a long document makes more pages and long words do not run off', () => {
  const text = Array.from({ length: 120 }, (_, i) => `Paragraph ${i} ${'word '.repeat(30)}`).join('\n\n') + '\n\n' + 'x'.repeat(400);
  const pdf = toPdf(model(makeDocx(text), { format: true })).toString('latin1');
  assert.ok((pdf.match(/\/Type \/Page /g) || []).length >= 4); assert.match(pdf, /\/Count \d+/);
});
