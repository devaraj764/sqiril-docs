import test from 'node:test';
import assert from 'node:assert/strict';
const { zip } = await import('../src/office/office.js');
const { unzip } = await import('../src/office/extract.js');
const { edit, model, notesOf } = await import('../src/office/docx.js');

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const base = (...t) => zip([{ name: '[Content_Types].xml', data: '<Types/>' }, { name: 'word/document.xml', data: `<w:document ${W}><w:body>${t.map((x) => `<w:p><w:r><w:t>${x}</w:t></w:r></w:p>`).join('')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>` }]);
const part = (b, n) => unzip(b, (x) => x === n)[n]?.toString('utf8');
const m = (b) => model(b, { format: true });
const ok = (r) => { assert.ok(r.buf, r.notes.join(' ')); return r.buf; };

test('a footnote is added after the named words, creating its part, type and relationship; the reference is found again at the right place', () => {
  const b = ok(edit(base('We ship in June.', 'Second'), [{ op: 'footnote', paragraph: 0, find: 'ship', text: 'Subject to review.' }]));
  assert.match(part(b, 'word/footnotes.xml'), /w:type="separator" w:id="-1"/); assert.match(part(b, 'word/footnotes.xml'), /<w:footnote w:id="1"><w:p>[^]*Subject to review\./);
  assert.match(part(b, '[Content_Types].xml'), /PartName="\/word\/footnotes.xml"/); assert.match(part(b, 'word/_rels/document.xml.rels'), /Type="[^"]*\/footnotes" Target="footnotes.xml"/);
  assert.match(part(b, 'word/document.xml'), /<w:t xml:space="preserve">We ship<\/w:t><\/w:r><w:r><w:rPr><w:vertAlign w:val="superscript"\/><\/w:rPr><w:footnoteReference w:id="1"\/><\/w:r><w:r><w:t xml:space="preserve"> in June\.<\/w:t>/);
  const mm = m(b); assert.deepEqual(mm.paragraphs[0].fn, [{ id: 1, at: 7 }]); assert.equal(mm.paragraphs[0].text, 'We ship in June.'); // the text is not changed by the marker
  assert.deepEqual(mm.notes.footnotes, [{ id: 1, text: 'Subject to review.' }]);
  const b2 = ok(edit(b, [{ op: 'footnote', paragraph: 1, text: 'Another' }])); assert.deepEqual(notesOf(b2).footnotes.map((f) => f.id), [1, 2]);
});

test('a footnote text can be changed and a footnote deleted with its reference', () => {
  let b = ok(edit(base('One two'), [{ op: 'footnote', paragraph: 0, at: 3, text: 'Old' }]));
  b = ok(edit(b, [{ op: 'footnotetext', id: 1, text: 'New words' }])); assert.deepEqual(notesOf(b).footnotes, [{ id: 1, text: 'New words' }]);
  assert.match(part(b, 'word/footnotes.xml'), /<w:footnoteRef\/>/); // the number mark stays
  b = ok(edit(b, [{ op: 'footnotedelete', id: 1 }])); assert.deepEqual(notesOf(b).footnotes, []); assert.doesNotMatch(part(b, 'word/document.xml'), /footnoteReference/);
  assert.equal(m(b).paragraphs[0].text, 'One two');
  assert.match(edit(b, [{ op: 'footnotetext', id: 9, text: 'x' }]).notes.join(' '), /no footnote 9/);
});

test('a comment is anchored on words, read back with its author, and deleted with its markers', () => {
  let b = ok(edit(base('Revenue grew in March.', 'Costs'), [{ op: 'comment', paragraph: 0, find: 'grew', text: 'Is this the final figure?', author: 'Copilot', date: '2026-01-02T03:04:05Z' }]));
  const doc = part(b, 'word/document.xml'); assert.match(doc, /<w:commentRangeStart w:id="0"\/>/); assert.match(doc, /<w:commentRangeEnd w:id="0"\/><w:r><w:commentReference w:id="0"\/><\/w:r>/);
  assert.match(part(b, 'word/comments.xml'), /w:author="Copilot" w:date="2026-01-02T03:04:05Z" w:initials="C"/);
  const mm = m(b); assert.deepEqual(mm.paragraphs[0].cm, [{ id: 0, from: 8, to: 12 }]); assert.equal(mm.paragraphs[0].text, 'Revenue grew in March.');
  assert.deepEqual(mm.notes.comments, [{ id: 0, author: 'Copilot', date: '2026-01-02T03:04:05Z', text: 'Is this the final figure?' }]);
  b = ok(edit(b, [{ op: 'comment', paragraph: 1, text: 'Whole paragraph' }])); assert.deepEqual(m(b).paragraphs[1].cm, [{ id: 1, from: 0, to: 5 }]);
  b = ok(edit(b, [{ op: 'commentdelete', id: 0 }]));
  assert.doesNotMatch(part(b, 'word/document.xml'), /w:id="0"/); assert.deepEqual(notesOf(b).comments.map((c) => c.id), [1]);
  assert.equal(m(b).paragraphs[0].text, 'Revenue grew in March.');
  assert.match(edit(b, [{ op: 'comment', paragraph: 0, text: ' ' }]).notes.join(' '), /needs text/);
});

test('typing in a paragraph keeps its comment and footnote markers; the paragraph\'s look changes with them', () => {
  const b = ok(edit(base('Alpha beta gamma'), [{ op: 'comment', paragraph: 0, find: 'beta', text: 'c' }, { op: 'footnote', paragraph: 0, find: 'gamma', text: 'f' }]));
  const c = ok(edit(b, [{ op: 'set', paragraph: 0, text: 'Alpha beta gamma delta' }]));
  assert.equal(m(c).paragraphs[0].text, 'Alpha beta gamma delta'); assert.equal(m(c).paragraphs[0].cm.length, 1); assert.equal(m(c).paragraphs[0].fn.length, 1);
  assert.notEqual(model(base('Alpha beta gamma')).paragraphs[0].look, model(b).paragraphs[0].look); // a diff sees the added marks
});

test('page setup changes the size, orientation and margins of the last section and nothing else', () => {
  const b = ok(edit(base('x'), [{ op: 'page', size: 'a4', orientation: 'landscape', margins: 'narrow' }]));
  assert.match(part(b, 'word/document.xml'), /<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"\/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="708" w:footer="708" w:gutter="0"\/>/);
  assert.deepEqual(m(b).page, { w: 841.9, h: 595.3, ml: 36, mr: 36, mt: 36, mb: 36 });
  const c = ok(edit(b, [{ op: 'page', orientation: 'portrait', margins: { left: 100 } }])); assert.match(part(c, 'word/document.xml'), /<w:pgSz w:w="11906" w:h="16838"\/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="2000"/);
  assert.match(edit(base('x'), [{ op: 'page', size: 'poster' }]).notes.join(' '), /Unknown page size/); assert.match(edit(base('x'), [{ op: 'page' }]).notes.join(' '), /needs size/);
  const d = ok(edit(zip([{ name: '[Content_Types].xml', data: '<Types/>' }, { name: 'word/document.xml', data: `<w:document ${W}><w:body><w:p/></w:body></w:document>` }]), [{ op: 'page', size: 'letter' }])); assert.match(part(d, 'word/document.xml'), /<w:sectPr><w:pgSz w:w="12240" w:h="15840"\/><w:pgMar/);
});

test('tables report their column widths, merged cells, shading and whether they are drawn with borders', () => {
  const tc = (txt, pr = '') => `<w:tc>${pr ? `<w:tcPr>${pr}</w:tcPr>` : ''}<w:p><w:r><w:t>${txt}</w:t></w:r></w:p></w:tc>`;
  const tbl = (pr, cells) => `<w:tbl><w:tblPr>${pr}</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/><w:gridCol w:w="1000"/></w:tblGrid>${cells}</w:tbl>`;
  const body = tbl('<w:tblStyle w:val="Grid"/>', `<w:tr>${tc('a', '<w:gridSpan w:val="2"/><w:shd w:val="clear" w:fill="FFEE00"/>')}${tc('b')}</w:tr><w:tr>${tc('c', '<w:vMerge w:val="restart"/>')}${tc('d')}${tc('e')}</w:tr><w:tr>${tc('', '<w:vMerge/>')}${tc('f')}${tc('g')}</w:tr>`)
    + tbl('', `<w:tr>${tc('h')}</w:tr>`) + tbl('<w:tblBorders><w:top w:val="single"/></w:tblBorders>', `<w:tr>${tc('i')}</w:tr>`);
  const b = zip([{ name: '[Content_Types].xml', data: '<Types/>' }, { name: 'word/styles.xml', data: `<w:styles ${W}><w:style w:type="table" w:styleId="Base"><w:tblPr><w:tblBorders><w:top w:val="single"/></w:tblBorders></w:tblPr></w:style><w:style w:type="table" w:styleId="Grid"><w:basedOn w:val="Base"/></w:style></w:styles>` }, { name: 'word/document.xml', data: `<w:document ${W}><w:body>${body}</w:body></w:document>` }]);
  const t = m(b).tables;
  assert.deepEqual(t[0].grid, [100, 150, 50]); assert.equal(t[0].borders, true); // from the style it is based on
  assert.deepEqual(t[0].rows[0], [{ c: 0, span: 2, fill: '#FFEE00' }, { c: 1, span: 1 }]);
  assert.deepEqual(t[0].rows[1].map((x) => x.vm), ['restart', undefined, undefined]); assert.deepEqual(t[0].rows[2].map((x) => x.vm), ['cont', undefined, undefined]);
  assert.equal(t[1].borders, false); assert.equal(t[2].borders, true);
  assert.deepEqual(m(b).paragraphs.map((p) => p.tbl?.id), [0, 0, 0, 0, 0, 0, 0, 0, 1, 2]);
});
