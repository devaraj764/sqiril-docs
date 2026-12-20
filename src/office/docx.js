// Reading and changing the text of a Word (.docx) file, without a library. A .docx is a zip of XML; the text lives in word/document.xml as
// paragraphs (<w:p>) made of runs (<w:r>) of text (<w:t>). Everything here works on that XML as text and patches it, so what the app does not
// touch (pictures, styles, headers, comments, the formatting of every other word) stays byte for byte as Word wrote it.
//
//   model(buf)          the paragraphs of the document: index, kind (heading, list item, ...), text, runs (for bold/italic/underline), table cell
//   edit(buf, edits)    { buf, done, notes }: a new file with the edits applied. Edits refer to paragraphs by the index they have in model(buf).
//   diff(before, after) what changed between two models, paragraph by paragraph
//
// Not handled on purpose: text boxes, headers and footers, footnotes, tracked changes already in the file (inserted text counts, deleted text does not).
import { unzip } from './extract.js';
import { zip } from './office.js';
import { pageOf, paraFormat, runFormat, styleSheet } from './format.js';

const PART = 'word/document.xml';
const MAX_PARAGRAPHS = 20000;
const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const unesc = (s) => s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) => {
  if (e[0] === '#') { const c = e[1].toLowerCase() === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10); return c > 0 && c < 0x110000 ? String.fromCodePoint(c) : ''; }
  return ENT[e] ?? m;
});
// characters XML 1.0 cannot hold
const clean = (s) => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '');
/** The same text with the contents of text boxes blanked out (same length), so scanning for runs does not find the runs inside them. */
const masked = (xml) => xml.replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, (m) => ' '.repeat(m.length));

/* ---------- finding the paragraphs ---------- */

const TOKEN = /<w:p(?:\s[^>]*)?\/>|<w:p(?:\s[^>]*)?>|<\/w:p>|<w:tbl(?:\s[^>]*)?>|<\/w:tbl>|<w:tr(?:\s[^>]*)?>|<\/w:tr>|<w:tc(?:\s[^>]*)?>|<\/w:tc>/g;

/** The top-level paragraphs of document.xml: [{ index, start, end, tbl }], where tbl is { id, row, col } inside a table. */
export function paragraphs(xml) {
  const out = [], tables = [];
  let depth = 0, at = 0, next = 0, from = 0;
  const src = masked(xml);
  TOKEN.lastIndex = 0;
  for (let m; (m = TOKEN.exec(src)); ) {
    const t = m[0];
    if (t.startsWith('<w:p')) {
      if (t.endsWith('/>')) { if (depth === 0) out.push({ index: out.length, start: m.index, end: m.index + t.length, tbl: tables[0] ? { ...tables[0] } : undefined }); continue; }
      if (depth++ === 0) from = m.index;
    } else if (t === '</w:p>') {
      if (--depth === 0) out.push({ index: out.length, start: from, end: m.index + t.length, tbl: tables[0] ? { id: tables[0].id, row: tables[0].row, col: tables[0].col } : undefined });
      if (depth < 0) depth = 0;
    } else if (depth === 0) {
      if (t.startsWith('<w:tbl')) tables.push({ id: next++, row: -1, col: -1 });
      else if (t === '</w:tbl>') tables.pop();
      else if (t.startsWith('<w:tr')) { const c = tables[tables.length - 1]; if (c) { c.row++; c.col = -1; } }
      else if (t.startsWith('<w:tc')) { const c = tables[tables.length - 1]; if (c) c.col++; }
    }
    if (out.length > MAX_PARAGRAPHS) break;
  }
  return out;
}

/* ---------- one paragraph ---------- */

const PPR = /<w:pPr>[\s\S]*?<\/w:pPr>/;
const flag = (rpr, tag) => {
  const m = new RegExp(`<w:${tag}(?:\\s[^>]*)?\\/?>`).exec(rpr || '');
  if (!m) return false;
  const v = /w:val="([^"]*)"/.exec(m[0]);
  return !v || !/^(0|false|off|none)$/i.test(v[1]);
};

/** The pieces of a paragraph that hold text, in order: text (<w:t>), tabs and line breaks. Each has the XML span it occupies. */
function atoms(px) {
  const src = masked(px), out = [];
  let at = 0;
  for (const run of src.matchAll(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g)) {
    const rpr = /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(run[0])?.[0] || '';
    const props = { b: flag(rpr, 'b'), i: flag(rpr, 'i'), u: flag(rpr, 'u') };
    for (const a of run[0].matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\/>|<w:br(?:\s[^>]*)?\/>/g)) {
      const start = run.index + a.index, end = start + a[0].length, tok = a[0];
      let kind, text;
      if (tok.startsWith('<w:tab')) { kind = 'tab'; text = '\t'; }
      else if (tok.startsWith('<w:br')) { if (/w:type="(page|column)"/.test(tok)) continue; kind = 'br'; text = '\n'; }
      else { kind = 't'; text = unesc(a[1]); }
      out.push({ kind, start, end, text, from: at, to: at + text.length, run: run.index, props, rpr });
      at += text.length;
    }
  }
  return out;
}

/** What kind of paragraph this is, from its style and numbering: { kind: 'title' | 'h1'..'h9' | 'li' | 'p', level, style }. */
function kindOf(px) {
  const ppr = PPR.exec(px)?.[0] || '';
  const style = /<w:pStyle\s+w:val="([^"]*)"/.exec(ppr)?.[1] || '';
  const h = /^heading\s?([1-9])$/i.exec(style);
  const listed = /<w:numPr>[\s\S]*?<\/w:numPr>/.exec(ppr)?.[0];
  const numId = listed && /<w:numId\s+w:val="(\d+)"/.exec(listed)?.[1];
  const level = listed ? Number(/<w:ilvl\s+w:val="(\d+)"/.exec(listed)?.[1] || 0) : 0;
  if (/^title$/i.test(style)) return { kind: 'title', style };
  if (h) return { kind: `h${h[1]}`, style };
  if (listed && numId !== '0') return { kind: 'li', level, style };
  return { kind: 'p', style };
}

/** One paragraph for the editor and the Copilot: { i, k, text, runs, lvl?, tbl?, img? }. */
function describe(xml, p, sheet) {
  const px = xml.slice(p.start, p.end), a = atoms(px), k = kindOf(px);
  const runs = [];
  for (const x of a) {
    const last = runs[runs.length - 1];
    if (last && last.run === x.run) last.text += x.text; else runs.push({ run: x.run, text: x.text, b: x.props.b, i: x.props.i, u: x.props.u, rpr: x.rpr });
  }
  const o = { i: p.index, k: k.kind, text: a.map((x) => x.text).join(''), runs: runs.map(({ text, b, i, u, rpr }) => (sheet ? { text, f: runFormat(rpr, px, sheet) } : { text, ...(b ? { b } : {}), ...(i ? { i } : {}), ...(u ? { u } : {}) })) };
  if (sheet) o.fmt = paraFormat(px, sheet);
  if (k.level) o.lvl = k.level;
  if (p.tbl) o.tbl = p.tbl;
  if (/<w:drawing|<w:pict/.test(masked(px))) o.img = true;
  return o;
}

/* ---------- reading ---------- */

function open(buf) {
  const all = unzip(buf, () => true);
  if (!all[PART]) throw new Error('This is not a Word (.docx) file: it has no document.xml.');
  return { all, names: Object.keys(all), xml: all[PART].toString('utf8') };
}

/** The document as { paragraphs: [...], styles: [ids], cut }: what the editor shows and the Copilot reads. With format, each paragraph also says how it looks
 *  (fmt, and f on each run) and the page's size is given: that is for drawing the document, and makes it larger, so the Copilot's reads leave it out. */
export function model(buf, { format = false } = {}) {
  const { all, xml } = open(buf);
  const ps = paragraphs(xml);
  const ids = all['word/styles.xml'] ? [...all['word/styles.xml'].toString('utf8').matchAll(/<w:style\s[^>]*w:styleId="([^"]*)"/g)].map((m) => m[1]) : [];
  const sheet = format ? styleSheet(all['word/styles.xml']?.toString('utf8')) : null;
  return { paragraphs: ps.map((p) => describe(xml, p, sheet)), styles: ids, cut: ps.length >= MAX_PARAGRAPHS, ...(format ? { page: pageOf(xml) } : {}) };
}

/* ---------- changing one paragraph's text ---------- */

/** The XML for some text: <w:t>, <w:tab/> and <w:br/> pieces (a tab or new line in the text becomes the real thing). */
function pieces(text) {
  return clean(text).split(/(\t|\n)/).map((s) => (s === '\t' ? '<w:tab/>' : s === '\n' ? '<w:br/>' : s ? `<w:t xml:space="preserve">${esc(s)}</w:t>` : '')).join('');
}

/** The paragraph with its text set to `text`. Only the characters that differ are touched, in the run they are in, so bold, colours and the rest stay. */
export function setText(px, text) {
  if (/\/>$/.test(px) && !/<\/w:p>$/.test(px)) px = `${px.replace(/\s*\/>$/, '>')}</w:p>`;
  const a = atoms(px), old = a.map((x) => x.text).join('');
  text = clean(text);
  if (old === text) return px;
  const max = Math.min(old.length, text.length);
  let p = 0, s = 0;
  while (p < max && old[p] === text[p]) p++;
  while (s < max - p && old[old.length - 1 - s] === text[text.length - 1 - s]) s++;
  const hi = (c) => c >= 0xd800 && c <= 0xdbff, lo = (c) => c >= 0xdc00 && c <= 0xdfff;
  if (p > 0 && hi(old.charCodeAt(p - 1))) p--;
  if (s > 0 && lo(old.charCodeAt(old.length - s))) s--;
  const cut0 = p, cut1 = old.length - s, ins = text.slice(p, text.length - s);
  // the text atom that takes the new text: the one just before the change (it has the formatting you were typing in), else the first
  const ts = a.filter((x) => x.kind === 't');
  const host = ins ? (ts.find((x) => x.from < cut0 && cut0 <= x.to) || ts.find((x) => x.from <= cut0 && cut0 < x.to) || ts[0]) : undefined;
  let out = px;
  for (let n = a.length - 1; n >= 0; n--) {
    const x = a[n], len = x.to - x.from, lo2 = Math.min(Math.max(cut0 - x.from, 0), len), hi2 = Math.min(Math.max(cut1 - x.from, 0), len);
    if (x === host) out = out.slice(0, x.start) + pieces(x.text.slice(0, lo2) + ins + x.text.slice(hi2)) + out.slice(x.end);
    else if (hi2 > lo2) out = out.slice(0, x.start) + (x.kind === 't' ? pieces(x.text.slice(0, lo2) + x.text.slice(hi2)) : '') + out.slice(x.end);
  }
  if (ins && !host) { // no text in this paragraph yet: a new run, with the formatting of the first run if there is one
    const rpr = /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(masked(px).match(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/)?.[0] || '')?.[0] || '';
    out = out.replace(/<\/w:p>$/, `<w:r>${rpr}${pieces(ins)}</w:r></w:p>`);
  }
  return out;
}

/** The paragraph with its style set (a styleId like "Heading1") or removed (null). */
function setStyle(px, id) {
  if (/\/>$/.test(px) && !/<\/w:p>$/.test(px)) px = `${px.replace(/\s*\/>$/, '>')}</w:p>`;
  const tag = id ? `<w:pStyle w:val="${esc(id)}"/>` : '';
  if (PPR.test(px)) {
    return px.replace(PPR, (ppr) => {
      const had = /<w:pStyle\s[^>]*\/>/.test(ppr);
      if (had) return ppr.replace(/<w:pStyle\s[^>]*\/>/, tag);
      return tag ? ppr.replace('<w:pPr>', `<w:pPr>${tag}`) : ppr;
    });
  }
  return tag ? px.replace(/^(<w:p(?:\s[^>]*)?>)/, `$1<w:pPr>${tag}</w:pPr>`) : px;
}

/** A new paragraph with `text`, shaped like `ref` (same style and numbering, and the first run's formatting), unless a style is given. */
function newParagraph(ref, text, styleId) {
  let ppr = PPR.exec(ref)?.[0] || '';
  ppr = ppr.replace(/<w:sectPr[\s\S]*?<\/w:sectPr>/g, '').replace(/<w:pPrChange[\s\S]*?<\/w:pPrChange>/g, '');
  if (ppr === '<w:pPr></w:pPr>') ppr = '';
  let px = `<w:p>${ppr}</w:p>`;
  if (styleId !== undefined) { px = setStyle(px, styleId || null); if (!styleId) px = px.replace(/<w:numPr>[\s\S]*?<\/w:numPr>/, ''); }
  const rpr = styleId !== undefined ? '' : /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(masked(ref).match(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/)?.[0] || '')?.[0] || '';
  return clean(text) ? px.replace(/<\/w:p>$/, `<w:r>${rpr}${pieces(text)}</w:r></w:p>`) : px;
}

/* ---------- applying a list of edits ---------- */

const STYLES = { normal: null, title: 'Title', heading1: 'Heading1', heading2: 'Heading2', heading3: 'Heading3', heading4: 'Heading4' };

/**
 * Apply edits to the document. Each edit names paragraphs by their index in model(buf) (so earlier edits in the same call never shift later ones):
 *   { op: 'set', paragraph, text, expect? }        the paragraph's text becomes `text` (with `expect`, refuses if the paragraph changed)
 *   { op: 'replace', find, replace, paragraph?, all?, matchCase? }   replace text in one paragraph or every paragraph
 *   { op: 'insert', after | before, text, style? }  a new paragraph (style: normal, title, heading1..heading4)
 *   { op: 'delete', paragraph }                    remove a paragraph (not one in a table, with a picture or a section break)
 *   { op: 'style', paragraph, style }              make a paragraph a heading, a title or normal
 * Returns { buf, done: [text], notes: [text] }; buf is null when nothing changed.
 */
export function edit(buf, edits) {
  const { all, names, xml } = open(buf);
  const ps = paragraphs(xml), done = [], notes = [];
  const sty = (id) => (all['word/styles.xml'] || Buffer.alloc(0)).toString('utf8').includes(`w:styleId="${id}"`);
  const px = ps.map((p) => xml.slice(p.start, p.end)), dead = new Set(), before = new Map(), after = new Map();
  const at = (e, key) => {
    const n = e[key];
    if (!Number.isInteger(n) || n < 0 || n >= ps.length) { notes.push(`There is no paragraph ${JSON.stringify(n)} (the document has paragraphs 0 to ${ps.length - 1}).`); return -1; }
    if (dead.has(n)) { notes.push(`Paragraph ${n} is deleted by an earlier edit.`); return -1; }
    return n;
  };
  const styleId = (name) => {
    const k = String(name ?? '').toLowerCase().replace(/[\s_-]/g, '');
    if (!(k in STYLES)) { notes.push(`Unknown style ${JSON.stringify(name)}: use normal, title, heading1, heading2, heading3 or heading4.`); return undefined; }
    const id = STYLES[k];
    if (id && !sty(id)) { notes.push(`This document has no "${id}" style, so ${JSON.stringify(name)} cannot be used.`); return undefined; }
    return id;
  };
  const textOf = (s) => atoms(s).map((x) => x.text).join('');
  for (const e of Array.isArray(edits) ? edits : []) {
    if (!e || typeof e !== 'object') continue;
    if (e.op === 'set') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      if (typeof e.text !== 'string') { notes.push(`Paragraph ${n}: "text" must be text.`); continue; }
      if (typeof e.expect === 'string' && textOf(px[n]) !== e.expect) { notes.push(`Paragraph ${n} changed since you read it, so it was not edited.`); continue; }
      const next = setText(px[n], e.text);
      if (next !== px[n]) { px[n] = next; done.push(`paragraph ${n} text`); }
    } else if (e.op === 'replace') {
      const find = String(e.find ?? ''), rep = String(e.replace ?? '');
      if (!find) { notes.push('A replace needs the text to find.'); continue; }
      const list = e.paragraph === undefined ? ps.map((p) => p.index) : [at(e, 'paragraph')];
      let count = 0;
      for (const n of list) {
        if (n < 0 || dead.has(n)) continue;
        let text = textOf(px[n]), from = 0;
        for (;;) {
          const i = (e.matchCase === false ? text.toLowerCase().indexOf(find.toLowerCase(), from) : text.indexOf(find, from));
          if (i < 0) break;
          const nextText = text.slice(0, i) + rep + text.slice(i + find.length);
          px[n] = setText(px[n], nextText); text = nextText; from = i + rep.length; count++;
          if (e.all === false) break;
        }
      }
      if (count) done.push(`replaced ${JSON.stringify(find)} ${count} ${count === 1 ? 'time' : 'times'}`); else notes.push(`Did not find ${JSON.stringify(find)}${e.paragraph === undefined ? '' : ` in paragraph ${e.paragraph}`}.`);
    } else if (e.op === 'insert') {
      const key = Number.isInteger(e.after) ? 'after' : 'before';
      const n = at(e, key); if (n < 0) continue;
      if (typeof e.text !== 'string') { notes.push('An insert needs the text of the new paragraph.'); continue; }
      let id; if (e.style !== undefined) { id = styleId(e.style); if (id === undefined) continue; }
      const np = newParagraph(px[n], e.text, id);
      (key === 'after' ? after : before).set(n, [...((key === 'after' ? after : before).get(n) || []), np]);
      done.push(`new paragraph ${key} ${n}`);
    } else if (e.op === 'delete') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      if (ps[n].tbl) { notes.push(`Paragraph ${n} is in a table: set its text to "" instead.`); continue; }
      if (/<w:sectPr/.test(masked(px[n]))) { notes.push(`Paragraph ${n} holds a section break: set its text to "" instead.`); continue; }
      if (/<w:drawing|<w:pict/.test(masked(px[n]))) { notes.push(`Paragraph ${n} has a picture in it, so it was not deleted.`); continue; }
      dead.add(n); done.push(`deleted paragraph ${n}`);
    } else if (e.op === 'style') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      const id = styleId(e.style); if (id === undefined) continue;
      let next = setStyle(px[n], id); if (id === null) next = next.replace(/<w:numPr>[\s\S]*?<\/w:numPr>/, ''); if (next !== px[n]) { px[n] = next; done.push(`paragraph ${n} style`); }
    } else notes.push(`Unknown edit ${JSON.stringify(e.op)}: use set, replace, insert, delete or style.`);
  }
  if (!done.length) return { buf: null, done, notes };
  // put the document back together from the original pieces: what lies between the paragraphs is copied as it was
  let out = '', cursor = 0;
  for (const p of ps) {
    out += xml.slice(cursor, p.start) + (before.get(p.index) || []).join('');
    if (!dead.has(p.index)) out += px[p.index];
    out += (after.get(p.index) || []).join('');
    cursor = p.end;
  }
  out += xml.slice(cursor);
  all[PART] = Buffer.from(out, 'utf8');
  return { buf: zip(names.map((n) => ({ name: n, data: all[n] }))), done, notes };
}

/* ---------- what changed ---------- */

/**
 * The difference between two models: [{ type: 'changed' | 'added' | 'removed', i, before?, after? }] in document order. `i` is the paragraph's
 * index in the new document (for a removed paragraph: the index of the paragraph that follows it). Paragraphs are matched by their text.
 */
export function diff(a, b, limit = 200) {
  const x = a.paragraphs.map((p) => p.text), y = b.paragraphs.map((p) => p.text), out = [];
  // trim what both ends share, then compare the middle (a longest common subsequence, unless it is too big to be worth it)
  let lo = 0; while (lo < x.length && lo < y.length && x[lo] === y[lo]) lo++;
  let hx = x.length, hy = y.length; while (hx > lo && hy > lo && x[hx - 1] === y[hy - 1]) { hx--; hy--; }
  const mx = x.slice(lo, hx), my = y.slice(lo, hy);
  const ops = [];
  if (mx.length * my.length > 25_000_000) { for (const t of mx) ops.push(['-', t]); for (const t of my) ops.push(['+', t]); }
  else {
    const w = my.length + 1, dp = new Uint32Array((mx.length + 1) * w);
    for (let i = mx.length - 1; i >= 0; i--) for (let j = my.length - 1; j >= 0; j--) dp[i * w + j] = mx[i] === my[j] ? dp[(i + 1) * w + j + 1] + 1 : Math.max(dp[(i + 1) * w + j], dp[i * w + j + 1]);
    let i = 0, j = 0;
    while (i < mx.length || j < my.length) {
      if (i < mx.length && j < my.length && mx[i] === my[j]) { ops.push(['=', mx[i]]); i++; j++; }
      else if (j < my.length && (i === mx.length || dp[i * w + j + 1] >= dp[(i + 1) * w + j])) ops.push(['+', my[j++]]);
      else ops.push(['-', mx[i++]]);
    }
  }
  // a run of removed paragraphs next to a run of added ones is paragraphs that were edited: pair them in order
  let yi = lo, k = 0;
  while (k < ops.length) {
    if (ops[k][0] === '=') { yi++; k++; continue; }
    const gone = [], came = [];
    while (k < ops.length && ops[k][0] !== '=') { (ops[k][0] === '-' ? gone : came).push(ops[k][1]); k++; }
    const pair = Math.min(gone.length, came.length);
    for (let n = 0; n < pair; n++) out.push({ type: 'changed', i: yi + n, before: gone[n], after: came[n] });
    for (let n = pair; n < came.length; n++) out.push({ type: 'added', i: yi + n, after: came[n] });
    for (let n = pair; n < gone.length; n++) out.push({ type: 'removed', i: yi + came.length, before: gone[n] });
    yi += came.length;
  }
  return out.length > limit ? Object.assign(out.slice(0, limit), { more: out.length - limit }) : out;
}
