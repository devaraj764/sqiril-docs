import test from 'node:test';
import assert from 'node:assert/strict';
import { zip } from '../src/office/office.js';
import { unzip } from '../src/office/extract.js';
import { edit, model } from '../src/office/docx.js';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const para = (t, ppr = '') => `<w:p>${ppr}<w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const make = (body, { root = `<w:document ${W} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`, rels = true } = {}) => zip([
  { name: '[Content_Types].xml', data: '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="x"/></Types>' },
  ...(rels ? [{ name: 'word/_rels/document.xml.rels', data: '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' }] : []),
  { name: 'word/document.xml', data: `<?xml version="1.0"?>${root}<w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>` },
]);
const part = (buf, n) => unzip(buf, () => true)[n]?.toString('utf8');
/** every tag is closed by its own kind, in order: the cheapest check that the XML we wrote is well formed */
function balanced(xml) {
  const stack = [];
  for (const m of xml.replace(/<\?[\s\S]*?\?>/g, '').matchAll(/<(\/?)([\w:]+)(?:\s[^>]*?)?(\/?)>/g)) {
    if (m[3]) continue; if (m[1]) { if (stack.pop() !== m[2]) return false; } else stack.push(m[2]);
  }
  return stack.length === 0;
}
const apply = (buf, edits) => { const r = edit(buf, edits); assert.ok(r.buf, `nothing changed: ${r.notes.join(' ')}`); assert.ok(balanced(part(r.buf, 'word/document.xml')), 'document.xml is well formed'); return r; };

test('format by the words to find: only those words change, the text is the same', () => {
  const buf = make(para('Total due: 120 euro, total paid: 0'));
  const r = apply(buf, [{ op: 'format', paragraph: 0, find: 'total', set: { b: true } }]);
  assert.equal(r.notes.length, 0); assert.match(r.notes.join(), /^$/);
  const m = model(r.buf, { format: true }).paragraphs[0];
  assert.equal(m.text, 'Total due: 120 euro, total paid: 0');
  assert.deepEqual(m.runs.map((x) => [x.text, !!x.f.b]), [['Total due: 120 euro, ', false], ['total', true], [' paid: 0', false]], 'the capital-T "Total" is not "total": matching is exact');
  const all = apply(buf, [{ op: 'format', paragraph: 0, find: 'o', set: { c: '#ff0000' } }]);
  assert.equal(model(all.buf, { format: true }).paragraphs[0].runs.filter((x) => x.f.c === '#FF0000').length, 3, 'every place: Total, euro, total');
  assert.match(edit(buf, [{ op: 'format', paragraph: 0, find: 'nothing here', set: { b: true } }]).notes.join(), /does not contain/);
  assert.match(edit(buf, [{ op: 'format', paragraph: 0, from: 5, to: 2, set: { b: true } }]).notes.join(), /character positions/);
  assert.match(edit(buf, [{ op: 'format', paragraph: 0, set: { sz: 0 } }]).notes.join(), /size in points/);
});

test('paragraph layout and indent', () => {
  const r = apply(make(para('a') + para('b')), [{ op: 'paragraph', paragraph: 0, set: { al: 'center', sb: 6, ln: 1.5 } }, { op: 'paragraph', paragraph: 1, indent: 1 }]);
  const p = model(r.buf, { format: true }).paragraphs;
  assert.equal(p[0].fmt.al, 'center'); assert.equal(p[0].fmt.sb, 6); assert.equal(p[0].fmt.ln, 1.5); assert.equal(p[1].fmt.il, 36);
});

test('a bullet list: the package gets its numbering part, content type and relationship once, and the items show a bullet', () => {
  const buf = make(para('one') + para('two') + para('three'));
  const r = apply(buf, [{ op: 'list', paragraph: 0, type: 'bullet' }, { op: 'list', paragraph: 1, type: 'bullet' }]);
  const num = part(r.buf, 'word/numbering.xml');
  assert.ok(num && balanced(num)); assert.equal((num.match(/<w:abstractNum /g) || []).length, 1); assert.equal((num.match(/<w:num /g) || []).length, 1, 'both items share the one list');
  assert.match(part(r.buf, '[Content_Types].xml'), /PartName="\/word\/numbering.xml" ContentType="[^"]*numbering\+xml"/);
  assert.match(part(r.buf, 'word/_rels/document.xml.rels'), /Target="numbering.xml"/); assert.match(part(r.buf, 'word/_rels/document.xml.rels'), /Id="rId1"[^>]*styles/, 'what was there stays');
  const p = model(r.buf, { format: true }).paragraphs;
  assert.deepEqual(p.map((x) => [x.k, x.lbl]), [['li', '\u2022'], ['li', '\u2022'], ['p', undefined]]);
  assert.equal(p[0].fmt.il, 36); assert.equal(p[0].fmt.lh, 18, 'indented 36pt with an 18pt hanging label');
  const again = apply(r.buf, [{ op: 'list', paragraph: 2, type: 'bullet' }]); assert.equal((part(again.buf, 'word/numbering.xml').match(/<w:num /g) || []).length, 1, 'a later bullet reuses the list');
  const off = apply(r.buf, [{ op: 'list', paragraph: 0, type: 'none' }]); assert.equal(model(off.buf, { format: true }).paragraphs[0].k, 'p');
});

test('a numbered list counts 1, 2, 3, and a separate one starts again at 1', () => {
  const buf = make(para('a') + para('b') + para('c') + para('gap') + para('d') + para('e'));
  let r = apply(buf, [0, 1, 2].map((i) => ({ op: 'list', paragraph: i, type: 'number' })));
  r = apply(r.buf, [4, 5].map((i) => ({ op: 'list', paragraph: i, type: 'number' })));
  assert.deepEqual(model(r.buf, { format: true }).paragraphs.map((x) => x.lbl), ['1.', '2.', '3.', undefined, '1.', '2.']);
  assert.match(part(r.buf, 'word/numbering.xml'), /<w:startOverride w:val="1"\/>/, 'the second list is its own, restarting at 1');
  const deeper = apply(r.buf, [{ op: 'paragraph', paragraph: 1, indent: 1 }]);
  assert.deepEqual(model(deeper.buf, { format: true }).paragraphs.slice(0, 3).map((x) => x.lbl), ['1.', 'a.', '2.'], 'a deeper level counts in letters, and the outer list goes on');
});

test('a link: a relationship is added, the words are wrapped, and taking it away leaves the words', () => {
  const buf = make(para('Read the docs today'), { root: `<w:document ${W}>` }); // no r: namespace declared in the file
  const r = apply(buf, [{ op: 'link', paragraph: 0, find: 'docs', url: 'https://example.com/a?b=1&c=2' }]);
  assert.match(part(r.buf, 'word/_rels/document.xml.rels'), /Target="https:\/\/example.com\/a\?b=1&amp;c=2" TargetMode="External"/);
  assert.match(part(r.buf, 'word/document.xml'), /^<\?xml version="1.0"\?><w:document xmlns:r="[^"]+" /, 'the namespace the link needs is declared');
  const m = model(r.buf, { format: true }).paragraphs[0];
  assert.deepEqual(m.runs.map((x) => [x.text, x.lk]), [['Read the ', undefined], ['docs', 'https://example.com/a?b=1&c=2'], [' today', undefined]]);
  assert.equal(m.runs[1].f.c, '#0563C1'); assert.equal(m.runs[1].f.u, true);
  const gone = apply(r.buf, [{ op: 'link', paragraph: 0, find: 'docs', url: '' }]), g = model(gone.buf, { format: true }).paragraphs[0];
  assert.equal(g.text, 'Read the docs today'); assert.ok(g.runs.every((x) => !x.lk && !x.f.c && !x.f.u), 'and the blue and underline go with it');
  assert.match(edit(buf, [{ op: 'link', paragraph: 0, find: 'docs', url: 'javascript:alert(1)' }]).notes.join(), /must start with http/);
  const twice = apply(r.buf, [{ op: 'link', paragraph: 0, find: 'Read', url: 'https://example.com/a?b=1&c=2' }]);
  assert.equal((part(twice.buf, 'word/_rels/document.xml.rels').match(/TargetMode="External"/g) || []).length, 1, 'the same address is one relationship');
});

test('a table is added between paragraphs; rows and columns are added and removed one change at a time', () => {
  let r = apply(make(para('before') + para('after')), [{ op: 'table', after: 0, rows: 2, cols: 3 }]);
  let p = model(r.buf, { format: true }).paragraphs;
  assert.deepEqual(p.filter((x) => x.tbl).map((x) => [x.tbl.row, x.tbl.col]), [[0, 0], [0, 1], [0, 2], [1, 0], [1, 1], [1, 2]]);
  assert.deepEqual(p.map((x) => x.text), ['before', '', '', '', '', '', '', '', 'after'], 'the table is followed by an empty paragraph to carry on typing in');
  assert.equal(p.findIndex((x) => x.tbl), 1);
  r = apply(r.buf, [{ op: 'tablerow', paragraph: 1, where: 'below' }]); p = model(r.buf).paragraphs; assert.equal(Math.max(...p.filter((x) => x.tbl).map((x) => x.tbl.row)), 2);
  r = apply(r.buf, [{ op: 'tablecol', paragraph: 1, where: 'right' }]); p = model(r.buf).paragraphs; assert.equal(Math.max(...p.filter((x) => x.tbl).map((x) => x.tbl.col)), 3);
  assert.equal((part(r.buf, 'word/document.xml').match(/<w:gridCol /g) || []).length, 4, 'the grid has the new column too');
  r = apply(r.buf, [{ op: 'tablecol', paragraph: 1, where: 'delete' }, ]); r = apply(r.buf, [{ op: 'tablerow', paragraph: 1, where: 'delete' }]);
  p = model(r.buf).paragraphs; assert.equal(p.filter((x) => x.tbl).length, 6, '2 rows by 3 columns again');
  r = apply(r.buf, [{ op: 'tabledelete', paragraph: 1 }]); assert.deepEqual(model(r.buf).paragraphs.map((x) => x.text), ['before', '', 'after'].slice(0, 1).concat(['', 'after']));
  assert.match(edit(make(para('x') + para('y')), [{ op: 'tablerow', paragraph: 0, where: 'below' }]).notes.join(), /not in a table/);
  assert.match(edit(r.buf, [{ op: 'tablerow', paragraph: 0, where: 'below' }, { op: 'set', paragraph: 0, text: 'x' }]).notes.join(), /on its own/);
  assert.match(edit(make(para('x')), [{ op: 'table', after: 0, rows: 0, cols: 2 }]).notes.join(), /rows \(1 to 50\)/);
});

test('page break and horizontal line are paragraphs of their own', () => {
  const r = apply(make(para('a') + para('b')), [{ op: 'pagebreak', after: 0 }, { op: 'hr', before: 1 }]);
  const p = model(r.buf, { format: true }).paragraphs;
  assert.deepEqual(p.map((x) => [x.text, !!x.pb, !!x.fmt.bd]), [['a', false, false], ['', true, false], ['', false, true], ['b', false, false]]);
});

test('formatting an empty paragraph, then typing in it, keeps the look', () => {
  const r = apply(make('<w:p/>'), [{ op: 'format', paragraph: 0, set: { b: true, sz: 20 } }]);
  const t = apply(r.buf, [{ op: 'set', paragraph: 0, text: 'typed' }]), m = model(t.buf, { format: true }).paragraphs[0];
  assert.deepEqual([m.text, m.runs[0].f.b, m.runs[0].f.sz], ['typed', true, 20]);
});

test('a change of formatting alone is a change, and typing in a run is not one by itself', async () => {
  const { diff } = await import('../src/office/docx.js');
  const buf = make(para('same text') + para('other')), r = apply(buf, [{ op: 'format', paragraph: 0, set: { b: true } }]);
  assert.deepEqual(diff(model(buf), model(r.buf)), [{ type: 'changed', i: 0, before: 'same text', after: 'same text', format: true }]);
  const split = apply(buf, [{ op: 'format', paragraph: 0, find: 'text', set: { b: true } }, { op: 'format', paragraph: 0, find: 'text', set: { b: null } }]);
  assert.deepEqual(diff(model(buf), model(split.buf)), [], 'runs split for a moment and put back look the same');
  const typed = apply(buf, [{ op: 'set', paragraph: 1, text: 'other!' }]);
  assert.deepEqual(diff(model(buf), model(typed.buf)), [{ type: 'changed', i: 1, before: 'other', after: 'other!' }]);
});
