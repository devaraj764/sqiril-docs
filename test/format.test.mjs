import test from 'node:test';
import assert from 'node:assert/strict';
import { zip } from '../src/office/office.js';
import { model } from '../src/office/docx.js';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const STYLES = `<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="240" w:after="80"/></w:pPr><w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Sub"><w:name w:val="Sub"/><w:basedOn w:val="Heading1"/><w:rPr><w:i/><w:color w:val="336699"/></w:rPr></w:style>
<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style></w:styles>`;
const BODY = [
  '<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:spacing w:before="0" w:after="40"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="1C033C"/><w:sz w:val="56"/></w:rPr><w:t>Name</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="1C033C"/></w:pBdr></w:pPr><w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>Summary</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:pStyle w:val="Sub"/></w:pPr><w:r><w:t>Inherited</w:t></w:r><w:r><w:rPr><w:rStyle w:val="Strong"/><w:u w:val="single"/><w:vertAlign w:val="superscript"/></w:rPr><w:t>bold</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:ind w:left="420" w:hanging="200"/><w:jc w:val="both"/><w:shd w:val="clear" w:fill="EEEEEE"/></w:pPr><w:r><w:t>• hanging</w:t></w:r></w:p>',
  '<w:p><w:pPr><w:spacing w:line="360" w:lineRule="exact"/><w:rPr><w:sz w:val="40"/></w:rPr></w:pPr></w:p>',
].join('');
const docx = (sect = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="567" w:right="600" w:bottom="567" w:left="600"/></w:sectPr>') => zip([
  { name: '[Content_Types].xml', data: '<Types/>' }, { name: 'word/styles.xml', data: STYLES },
  { name: 'word/document.xml', data: `<?xml version="1.0"?><w:document ${W}><w:body>${BODY}${sect}</w:body></w:document>` },
]);

test('a paragraph\'s look is its style (and what that is based on) under what it sets itself', () => {
  const m = model(docx(), { format: true }), p = m.paragraphs;
  assert.deepEqual(p[0].fmt, { al: 'center', sb: 0, sa: 2, ln: 1.1 }, 'direct spacing beats the style; the default line spacing (264/240) is kept; centred');
  assert.equal(p[1].fmt.sb, 12, 'the heading style gives the space before'); assert.equal(p[1].fmt.sa, 4);
  assert.deepEqual(p[1].fmt.bd, { b: { w: 0.75, s: 1, c: '#1C033C' } }, 'a bottom rule: 6 eighths of a point, 1pt away');
  assert.deepEqual(p[3].fmt, { al: 'justify', il: 21, fl: -10, bg: '#EEEEEE', sb: 0, sa: 6, ln: 1.1 }, 'a hanging indent is a negative first line');
  assert.deepEqual(p[4].fmt.ln, { pt: 18 }, 'an exact line height is in points'); assert.equal(p[4].fmt.mk, 20, 'an empty paragraph has the size of its mark');
});

test('a run\'s look is the defaults, the paragraph style chain, a character style and its own properties; an explicit off beats a style', () => {
  const p = model(docx(), { format: true }).paragraphs;
  assert.deepEqual(p[0].runs[0].f, { ff: 'Arial', sz: 28, c: '#1C033C', b: true }, 'bold comes from the style, the font, size and colour are its own');
  assert.equal(p[1].runs[0].f.b, undefined, 'b val=0 turns the heading style\'s bold off'); assert.equal(p[1].runs[0].f.sz, 18); assert.equal(p[1].runs[0].f.ff, 'Calibri');
  assert.deepEqual(p[2].runs[0].f, { ff: 'Calibri', sz: 18, c: '#336699', b: true, i: true }, 'a style based on a style has both');
  assert.deepEqual(p[2].runs[1].f, { ff: 'Calibri', sz: 18, c: '#336699', b: true, i: true, u: true, sup: true });
});

test('the page is its size and margins in points, landscape turned the right way up; no section says nothing', () => {
  assert.deepEqual(model(docx(), { format: true }).page, { w: 595.3, h: 841.9, ml: 30, mr: 30, mt: 28.35, mb: 28.35 });
  assert.deepEqual(model(docx('<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr>'), { format: true }).page, { w: 792, h: 612, ml: 72, mr: 72, mt: 72, mb: 72 });
  assert.equal(model(docx(''), { format: true }).page, null);
});

test('without format the model is as before: no look, no page, so the Copilot\'s reads stay small', () => {
  const m = model(docx()); assert.equal(m.page, undefined); assert.equal(m.paragraphs[0].fmt, undefined); assert.deepEqual(Object.keys(m.paragraphs[0].runs[0]), ['text']);
});

test('a style based on itself, or a missing one, does not loop or break', () => {
  const loop = zip([{ name: '[Content_Types].xml', data: '<Types/>' }, { name: 'word/styles.xml', data: `<w:styles ${W}><w:style w:type="paragraph" w:styleId="A"><w:basedOn w:val="A"/><w:rPr><w:b/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="B"><w:basedOn w:val="Gone"/></w:style></w:styles>` },
    { name: 'word/document.xml', data: `<w:document ${W}><w:body><w:p><w:pPr><w:pStyle w:val="A"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="B"/></w:pPr><w:r><w:t>y</w:t></w:r></w:p></w:body></w:document>` }]);
  const m = model(loop, { format: true }); assert.equal(m.paragraphs[0].runs[0].f.b, true); assert.deepEqual(m.paragraphs[1].runs[0].f, {});
});

test('a run that names a theme font or colour is drawn with the theme\'s', async () => {
  const { zip } = await import('../src/office/office.js'); const { model } = await import('../src/office/docx.js');
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"', A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
  const theme = `<a:theme ${A}><a:themeElements><a:clrScheme><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2></a:clrScheme><a:fontScheme><a:majorFont><a:latin typeface="Calibri Light"/></a:majorFont><a:minorFont><a:latin typeface="Aptos"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>`;
  const run = (rpr, t) => `<w:r><w:rPr>${rpr}</w:rPr><w:t>${t}</w:t></w:r>`;
  const buf = zip([{ name: '[Content_Types].xml', data: '<Types/>' }, { name: 'word/theme/theme1.xml', data: theme },
    { name: 'word/styles.xml', data: `<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>` },
    { name: 'word/document.xml', data: `<w:document ${W}><w:body><w:p>${run('', 'plain')}${run('<w:rFonts w:asciiTheme="majorHAnsi"/><w:color w:val="auto" w:themeColor="accent1"/>', 'head')}${run('<w:color w:themeColor="accent1" w:themeShade="BF"/>', 'dark')}${run('<w:color w:themeColor="accent2" w:themeTint="99"/>', 'light')}${run('<w:rFonts w:ascii="Arial"/><w:color w:val="FF0000"/>', 'own')}</w:p></w:body></w:document>` }]);
  const f = model(buf, { format: true }).paragraphs[0].runs.map((r) => r.f);
  assert.equal(f[0].ff, 'Aptos'); // the document's default font is the theme's minor font
  assert.deepEqual([f[1].ff, f[1].c], ['Calibri Light', '#4472c4']);
  assert.equal(f[2].c, '#335593'); // accent1 at shade BF (74.9%)
  assert.equal(f[3].c, '#f4b183'); // accent2 at tint 99 (60%)
  assert.deepEqual([f[4].ff, f[4].c], ['Arial', '#FF0000']); // its own values win
});
