import test from 'node:test';
import assert from 'node:assert/strict';
import { applyRun, checkRun, checkPara, formatText, clearText, setParagraph, indentStep } from '../src/office/rich.js';

const run = (t, rpr = '') => `<w:r>${rpr}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const para = (inner, ppr = '') => `<w:p>${ppr}${inner}</w:p>`;
const texts = (px) => [...px.matchAll(/<w:r>(<w:rPr>[\s\S]*?<\/w:rPr>)?<w:t[^>]*>([^<]*)<\/w:t><\/w:r>/g)].map((m) => [m[2], m[1] || '']);

test('properties are written in the order the schema lists them, whatever order they were set in', () => {
  const r = applyRun('', { sz: 12, c: '#ff0000', b: true, ff: 'Arial', u: true });
  assert.equal(r, '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" w:cs="Arial"/><w:b/><w:bCs/><w:color w:val="FF0000"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:u w:val="single"/></w:rPr>');
  assert.equal(applyRun(r, { b: false, c: null }).includes('<w:b w:val="0"/>'), true, 'off is written as off, so it beats a style');
  assert.equal(applyRun(r, { b: null, c: null, ff: null, sz: null, u: null }), '', 'null takes each away; nothing left means no <w:rPr>');
});

test('a range inside a run splits it in three, and the two outer parts keep what they had', () => {
  const px = para(run('Hello brave world', '<w:rPr><w:i/></w:rPr>'));
  const out = formatText(px, 6, 11, { b: true });
  assert.deepEqual(texts(out), [['Hello ', '<w:rPr><w:i/></w:rPr>'], ['brave', '<w:rPr><w:b/><w:bCs/><w:i/></w:rPr>'.replace('<w:b/><w:bCs/><w:i/>', '<w:b/><w:bCs/><w:i/>')], [' world', '<w:rPr><w:i/></w:rPr>']]);
});

test('a range over several runs formats the parts of each it covers, and no more', () => {
  const px = para(run('one ') + run('two ', '<w:rPr><w:b/></w:rPr>') + run('three'));
  const out = formatText(px, 2, 10, { c: '#00ff00' });
  assert.deepEqual(texts(out).map((x) => x[0]), ['on', 'e ', 'two ', 'th', 'ree']);
  assert.deepEqual(texts(out).map((x) => /00FF00/.test(x[1])), [false, true, true, true, false]);
  assert.match(texts(out)[2][1], /<w:b\/>/, 'what the run already had stays');
});

test('text, tabs and breaks keep their place and the text does not change', () => {
  const px = para('<w:r><w:t>ab</w:t><w:tab/><w:t>cd</w:t><w:br/><w:t>ef</w:t></w:r>');
  const out = formatText(px, 1, 5, { i: true });
  const flat = (x) => x.replace(/<w:rPr>[\s\S]*?<\/w:rPr>/g, '').replace(/<\/w:r><w:r>/g, '').replace(/<w:t xml:space="preserve">/g, '<w:t>').replace(/<\/w:t><w:t>/g, '');
  assert.equal(flat(out), flat(px), 'once the splits are joined up again it is the paragraph it was');
  const italic = [...out.matchAll(/<w:r>(<w:rPr><w:i\/><w:iCs\/><\/w:rPr>)([\s\S]*?)<\/w:r>/g)].map((m) => m[2].replace(/<[^>]+>/g, '|'));
  assert.match(italic.join(''), /b/, 'the span from b to d is italic'); assert.doesNotMatch(italic.join(''), /a|e|f/, 'and nothing outside it');
  assert.equal((out.match(/<w:tab\/>/g) || []).length, 1); assert.equal((out.match(/<w:br\/>/g) || []).length, 1);
});

test('formatting a whole paragraph, or a range that covers nothing', () => {
  const px = para(run('a') + run('b'));
  assert.deepEqual(texts(formatText(px, undefined, undefined, { b: true })).map((x) => /<w:b\/>/.test(x[1])), [true, true]);
  assert.equal(formatText(px, 5, 9, { b: true }), px); assert.equal(formatText(px, 1, 1, { b: true }), px);
});

test('an empty paragraph keeps the formatting on its mark, so typing there has it', () => {
  const out = formatText('<w:p/>', undefined, undefined, { sz: 20 });
  assert.equal(out, '<w:p><w:pPr><w:rPr><w:sz w:val="40"/><w:szCs w:val="40"/></w:rPr></w:pPr></w:p>');
});

test('clear formatting leaves clean runs', () => {
  const px = para(run('plain ') + run('loud', '<w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr>'));
  assert.deepEqual(texts(clearText(px)).map((x) => x[1]), ['', '']);
});

test('paragraph properties merge into what is there and keep the order', () => {
  const px = para(run('x'), '<w:pPr><w:pStyle w:val="Heading1"/><w:spacing w:after="80" w:line="300" w:lineRule="exact"/><w:ind w:left="720" w:hanging="360"/></w:pPr>');
  const out = setParagraph(px, { al: 'justify', sb: 12, ln: 1.5, il: 36, fl: 18 });
  const attrs = (tag) => Object.fromEntries([...new RegExp(`<w:${tag}\\s([^>]*)/>`).exec(out)[1].matchAll(/w:(\w+)="([^"]*)"/g)].map((m) => [m[1], m[2]]));
  assert.deepEqual(attrs('spacing'), { after: '80', line: '360', before: '240', lineRule: 'auto' }, 'what was there and not named (after) stays; the rest is replaced');
  assert.deepEqual(attrs('ind'), { left: '720', firstLine: '360' }, 'a first-line indent replaces the hanging one');
  assert.match(out, /^<w:p><w:pPr><w:pStyle w:val="Heading1"\/><w:spacing [^>]*\/><w:ind [^>]*\/><w:jc w:val="both"\/><\/w:pPr>/, 'in schema order');
  assert.match(setParagraph(para(run('x')), { al: 'center' }), /^<w:p><w:pPr><w:jc w:val="center"\/><\/w:pPr><w:r>/);
});

test('indent steps move a plain paragraph by 36 points and a list item by one level', () => {
  assert.match(indentStep(para(run('x')), 1), /<w:ind w:left="720"\/>/);
  assert.equal(indentStep(para(run('x')), -1), para(run('x')), 'it does not go left of the margin');
  const li = para(run('x'), '<w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="3"/></w:numPr></w:pPr>');
  assert.match(indentStep(li, 1), /<w:ilvl w:val="2"\/>/); assert.match(indentStep(li, -1), /<w:ilvl w:val="0"\/>/);
});

test('what is asked is checked: unknown or wrong values come back as sentences, not as XML', () => {
  const n = [];
  assert.deepEqual(checkRun({ b: true, sz: 12, c: '#12abEF', ff: 'Arial', zzz: 1 }, n), { b: true, sz: 12, c: '#12abEF', ff: 'Arial' }); assert.match(n.join(), /Unknown text property "zzz"/);
  const m = []; assert.deepEqual(checkRun({ c: 'red', sz: 0, ff: '<x>', b: 'yes' }, m), {}); assert.equal(m.length, 4);
  const q = []; assert.deepEqual(checkPara({ al: 'center', ln: 1.15, fl: -18, sb: -1, x: 1 }, q), { al: 'center', ln: 1.15, fl: -18 }); assert.equal(q.length, 2);
});
