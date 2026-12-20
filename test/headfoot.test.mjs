import test from 'node:test';
import assert from 'node:assert/strict';
const { zip } = await import('../src/office/office.js');
const { unzip } = await import('../src/office/extract.js');
const { edit, model } = await import('../src/office/docx.js');

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const base = (extra = [], sect = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>') => zip([
  { name: '[Content_Types].xml', data: '<Types/>' },
  { name: 'word/document.xml', data: `<w:document ${W}><w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p>${sect}</w:body></w:document>` }, ...extra]);
const part = (buf, n) => unzip(buf, (x) => x === n)[n]?.toString('utf8');
const m = (buf) => model(buf, { format: true });

test('a document without header or footer has none; setting a footer with a page number makes the part, the type, the relationship and the reference', () => {
  const b = base(); assert.deepEqual(m(b).footer, { exists: false, simple: true, text: '', al: 'left' });
  const r = edit(b, [{ op: 'footer', text: 'Page {page} of {pages}', al: 'center' }]); assert.ok(r.buf, r.notes.join());
  assert.match(part(r.buf, 'word/footer1.xml'), /<w:fldSimple w:instr=" PAGE ">/); assert.match(part(r.buf, 'word/footer1.xml'), /<w:jc w:val="center"\/>/);
  assert.match(part(r.buf, '[Content_Types].xml'), /PartName="\/word\/footer1.xml" ContentType="[^"]*footer\+xml"/);
  assert.match(part(r.buf, 'word/_rels/document.xml.rels'), /Type="[^"]*\/footer" Target="footer1.xml"/);
  const doc = part(r.buf, 'word/document.xml'); assert.match(doc, /<w:sectPr><w:footerReference w:type="default" r:id="rId1"\/><w:pgSz/);
  assert.match(doc, /xmlns:r=/);
  assert.deepEqual(m(r.buf).footer, { exists: true, simple: true, text: 'Page {page} of {pages}', al: 'center' });
  assert.equal(m(r.buf).paragraphs.length, 1); // the body is untouched
});

test('a document with no section at all gets one for the header', () => {
  const r = edit(base([], ''), [{ op: 'header', text: 'Quarterly report' }]); assert.ok(r.buf);
  assert.match(part(r.buf, 'word/document.xml'), /<w:sectPr><w:headerReference w:type="default" r:id="rId1"\/><\/w:sectPr><\/w:body>/);
  assert.equal(m(r.buf).header.text, 'Quarterly report');
});

test('an existing header is rewritten in place keeping its look; text with a line break is two paragraphs', () => {
  const hdr = `<w:hdr ${W}><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Old</w:t></w:r></w:p></w:hdr>`;
  const b = base([{ name: 'word/header1.xml', data: hdr }, { name: 'word/_rels/document.xml.rels', data: '<Relationships><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>' }],
    '<w:sectPr><w:headerReference w:type="default" r:id="rId5"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>');
  assert.deepEqual(m(b).header, { exists: true, simple: true, text: 'Old', al: 'right' });
  const r = edit(b, [{ op: 'header', text: 'New\nSecond' }]); assert.ok(r.buf);
  const h = part(r.buf, 'word/header1.xml'); assert.match(h, /<w:jc w:val="right"\/>/); assert.match(h, /<w:rPr><w:b\/><\/w:rPr><w:t xml:space="preserve">New/);
  assert.equal(part(r.buf, 'word/document.xml').match(/headerReference/g).length, 1); // no second reference
  assert.deepEqual(m(r.buf).header, { exists: true, simple: true, text: 'New\nSecond', al: 'right' });
  assert.equal(m(edit(b, [{ op: 'header', text: 'Left', al: 'left' }]).buf).header.al, 'left');
});

test('a header with a picture or table is left alone with a sentence; complex page fields read as {page}', () => {
  const rels = '<Relationships><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>';
  const ref = '<w:sectPr><w:footerReference w:type="default" r:id="rId5"/></w:sectPr>';
  const logo = base([{ name: 'word/footer1.xml', data: `<w:ftr ${W}><w:p><w:r><w:drawing/></w:r></w:p></w:ftr>` }, { name: 'word/_rels/document.xml.rels', data: rels }], ref);
  assert.equal(m(logo).footer.simple, false);
  const r = edit(logo, [{ op: 'footer', text: 'x' }]); assert.equal(r.buf, null); assert.match(r.notes.join(' '), /only Word can edit safely/);
  const fld = '<w:p><w:r><w:t>Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t> / </w:t></w:r><w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>9</w:t></w:r></w:fldSimple></w:p>';
  assert.equal(m(base([{ name: 'word/footer1.xml', data: `<w:ftr ${W}>${fld}</w:ftr>` }, { name: 'word/_rels/document.xml.rels', data: rels }], ref)).footer.text, 'Page {page} / {pages}');
});

test('wrong input is refused with a sentence and nothing changes', () => {
  const b = base();
  assert.match(edit(b, [{ op: 'footer' }]).notes.join(' '), /needs text/);
  assert.match(edit(b, [{ op: 'footer', text: 'x', al: 'middle' }]).notes.join(' '), /"al" must be/);
  assert.match(edit(b, [{ op: 'footer', text: 'a' }, { op: 'footer', text: 'b' }]).notes.join(' '), /Only one footer/);
  assert.equal(edit(b, [{ op: 'footer', text: '<b>&</b>' }]).buf !== null, true);
  assert.match(part(edit(b, [{ op: 'footer', text: '<b>&</b>' }]).buf, 'word/footer1.xml'), /&lt;b&gt;&amp;&lt;\/b&gt;/); // escaped
});
