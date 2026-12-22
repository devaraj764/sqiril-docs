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
import { numberingSheet, pageOf, paraFormat, runFormat, styleSheet } from './format.js';
import { checkPara, checkRun, clearText, formatText, indentStep, setParagraph } from './rich.js';
import { linkTargets, setLink, setList } from './lists.js';
import { changeTable, tableXml, textWidth } from './tables.js';
import { insertPicture, mediaOf, picsOf, removePicture, resizePicture, setAlt } from './images.js';
import { addRefs, readHeadFoot, writeHeadFoot } from './headfoot.js';
import { addComment, addFootnote, marksOf, readNotes, removeComment, removeFootnote, setFootnote, stripMarks } from './notes.js';
import { tablesOf } from './tableview.js';
import { TYPES, checkPage, setPage } from './page.js';
import { resolveIn, suggestionsOf, trackedDelete, trackedParagraph, trackedText, tracker } from './track.js';
import { addBookmark, bookmarkNames, nextBookmarkId, setProps, tocParagraphs, validName } from './extras.js';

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

const fingerprint = (s) => { let h = 0x811c9dc5; for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 0x01000193); } return (h >>> 0).toString(36); };

/** One paragraph for the editor and the Copilot: { i, k, text, runs, lvl?, tbl?, img? }. */
function describe(xml, p, sheet) {
  const px = xml.slice(p.start, p.end), a = atoms(px), k = kindOf(px);
  const links = [...masked(px).matchAll(/<w:hyperlink\b[^>]*?\br:id="([^"]+)"[^>]*>[\s\S]*?<\/w:hyperlink>/g)].map((m) => ({ s: m.index, e: m.index + m[0].length, id: m[1], url: sheet?.links?.[m[1]] }));
  const runs = [];
  for (const x of a) {
    const last = runs[runs.length - 1];
    if (last && last.run === x.run) last.text += x.text; else runs.push({ run: x.run, text: x.text, b: x.props.b, i: x.props.i, u: x.props.u, rpr: x.rpr, link: links.find((l) => x.run >= l.s && x.run < l.e) });
  }
  const o = { i: p.index, k: k.kind, text: a.map((x) => x.text).join(''), runs: runs.map(({ text, b, i, u, rpr, link }) => (sheet ? { text, f: runFormat(rpr, px, sheet), ...(link?.url ? { lk: link.url } : {}) } : { text, ...(b ? { b } : {}), ...(i ? { i } : {}), ...(u ? { u } : {}) })) };
  if (sheet) {
    const np = /<w:numPr>[\s\S]*?<\/w:numPr>/.exec(PPR.exec(px)?.[0] || '')?.[0], id = Number(/<w:numId\s+w:val="(\d+)"/.exec(np || '')?.[1] || 0), lv = Number(/<w:ilvl\s+w:val="(\d+)"/.exec(np || '')?.[1] || 0);
    const level = id ? sheet.numbering.level(id, lv) : null;
    o.fmt = paraFormat(px, sheet, level);
    if (level) { o.lbl = sheet.numbering.next(id, lv) ?? ''; o.ls = level.fmt === 'bullet' ? 'bullet' : 'number'; o.fmt.lh = Math.max(0, -(o.fmt.fl ?? 0)); }
    if (/<w:br\s+w:type="page"\s*\/>/.test(masked(px))) o.pb = true;
  }
  // a short fingerprint of how the paragraph looks (its properties and its runs', neighbouring runs that look alike counted as one): what lets a change of formatting alone show up as a change
  const mk = /<w:footnoteReference|<w:commentRangeStart/.test(px) ? marksOf(px) : null;
  if (mk?.fn.length) o.fn = mk.fn; if (mk?.cm.length) o.cm = mk.cm;
  o.look = fingerprint(`${PPR.exec(px)?.[0] || ''}\u0001${mk ? `${mk.fn.map((x) => `f${x.id}`)}${mk.cm.map((x) => `c${x.id}`)}` : ''}\u0001${runs.map((r) => `${r.rpr}@${r.link?.id || ''}`).filter((v, n, all) => n === 0 || v !== all[n - 1]).join('\u0002')}`);
  if (k.level) o.lvl = k.level;
  if (p.tbl) o.tbl = p.tbl;
  if (/<w:drawing|<w:pict/.test(masked(px))) { o.img = true; if (sheet) { const pics = picsOf(masked(px), sheet.media); if (pics.length) o.pics = pics; } }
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
  const sheet = format ? Object.assign(styleSheet(all['word/styles.xml']?.toString('utf8'), all['word/theme/theme1.xml']?.toString('utf8')), { numbering: numberingSheet(all['word/numbering.xml']?.toString('utf8')), links: linkTargets(all['word/_rels/document.xml.rels']?.toString('utf8')), media: mediaOf(all['word/_rels/document.xml.rels']?.toString('utf8'), all) }) : null;
  return { paragraphs: ps.map((p) => describe(xml, p, sheet)), styles: ids, cut: ps.length >= MAX_PARAGRAPHS, ...(format ? { page: pageOf(xml), header: readHeadFoot(all, xml, 'header'), footer: readHeadFoot(all, xml, 'footer'), notes: readNotes(all), tables: tablesOf(xml, all['word/styles.xml']?.toString('utf8') || ''), boxes: (xml.match(/<wps:txbx\b/g) || xml.match(/<w:txbxContent\b/g) || []).length } : {}) };
}

/** The suggestions (tracked changes) in a document: [{ id, kind, author, date, text, paragraph }]. */
export function suggestions(buf) { const { xml } = open(buf); return suggestionsOf(paragraphs(xml).map((p) => xml.slice(p.start, p.end))); }

/** The footnotes and comments of a document: { footnotes: [{ id, text }], comments: [{ id, author, date, text }] }. */
export function notesOf(buf) { return readNotes(open(buf).all); }

/* ---------- changing one paragraph's text ---------- */

/** The XML for some text: <w:t>, <w:tab/> and <w:br/> pieces (a tab or new line in the text becomes the real thing). */
function pieces(text) {
  return clean(text).split(/(\t|\n)/).map((s) => (s === '\t' ? '<w:tab/>' : s === '\n' ? '<w:br/>' : s ? `<w:t xml:space="preserve">${esc(s)}</w:t>` : '')).join('');
}

/** The paragraph with its text set to `text`. Only the characters that differ are touched, in the run they are in, so bold, colours and the rest stay. */
export function setText(px, text, track) {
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
  if (track) return trackedText(px, cut0, cut1, ins, track) ?? px; // as a suggestion: the old words marked deleted, the new ones marked inserted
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
    const rpr = /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(masked(px).match(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/)?.[0] || '')?.[0] || /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(PPR.exec(px)?.[0] || '')?.[0] || ''; // else the paragraph mark's, which is how an empty paragraph keeps its look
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
export function edit(buf, edits, opts = {}) {
  const { all, names, xml } = open(buf);
  const track = opts.suggest === true ? tracker(xml, opts.author || 'Copilot') : null; // with suggest: true, text changes are made as suggestions to accept or reject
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
  const ctx = { get: (n) => all[n]?.toString('utf8'), set: (n, v) => { if (!(n in all)) names.push(n); all[n] = Buffer.from(v, 'utf8'); }, put: (n, b) => { if (!(n in all)) names.push(n); all[n] = b; }, names: () => names, needR: false };
  const list = Array.isArray(edits) ? edits : [];
  const marks = bookmarkNames(xml); let markId = nextBookmarkId(xml); // bookmarks that are there, and the ones this call adds
  const usedHF = new Set(), refs = [], pageOps = []; // header and footer edits: one of each per call; new parts need a reference in the last section
  // a row, a column or a whole table changes the XML between paragraphs, so it is done on its own (the numbers in one call mean the paragraphs as they were)
  const whole = list.find((e) => e && ['tablerow', 'tablecol', 'tabledelete', 'cellfmt', 'cellmerge', 'colwidth'].includes(e.op));
  if (whole) {
    if (list.length > 1) return { buf: null, done, notes: ['A row, column or table change has to be sent on its own, in a call with nothing else, so the paragraph numbers stay right.'] };
    const n = at(whole, 'paragraph'); if (n < 0) return { buf: null, done, notes };
    const next = changeTable(xml, ps[n].start, whole, notes); if (next === null) return { buf: null, done, notes };
    all[PART] = Buffer.from(next, 'utf8'); done.push(whole.op === 'tabledelete' ? 'deleted a table' : ['cellfmt', 'cellmerge', 'colwidth'].includes(whole.op) ? { cellfmt: 'table cell look', cellmerge: 'merged cells', colwidth: 'column width' }[whole.op] : `${whole.op === 'tablerow' ? 'row' : 'column'} ${whole.where}`);
    return { buf: zip(names.map((n2) => ({ name: n2, data: all[n2] }))), done, notes };
  }
  /** The characters an edit means: from..to, or each place the text `find` is in the paragraph (a list of [from, to]); null with a note when it is wrong. */
  const spans = (e, n) => {
    if (typeof e.find === 'string') {
      if (!e.find) { notes.push(`Paragraph ${n}: "find" is empty.`); return null; }
      const text = textOf(px[n]), out = []; for (let i = text.indexOf(e.find); i >= 0; i = text.indexOf(e.find, i + e.find.length)) { out.push([i, i + e.find.length]); if (e.all === false) break; }
      if (!out.length) notes.push(`Paragraph ${n} does not contain ${JSON.stringify(e.find)}.`); return out.length ? out : null;
    }
    const a = e.from, b = e.to;
    if ((a !== undefined && !Number.isInteger(a)) || (b !== undefined && !Number.isInteger(b)) || (a !== undefined && b !== undefined && b < a) || a < 0) { notes.push(`Paragraph ${n}: "from" and "to" must be character positions in the paragraph, from before to.`); return null; }
    return [[a, b]];
  };
  for (const e of list) {
    if (!e || typeof e !== 'object') continue;
    if (e.op === 'set') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      if (typeof e.text !== 'string') { notes.push(`Paragraph ${n}: "text" must be text.`); continue; }
      if (typeof e.expect === 'string' && textOf(px[n]) !== e.expect) { notes.push(`Paragraph ${n} changed since you read it, so it was not edited.`); continue; }
      const next = setText(px[n], e.text, track);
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
          px[n] = setText(px[n], nextText, track); text = nextText; from = i + rep.length; count++;
          if (e.all === false) break;
        }
      }
      if (count) done.push(`replaced ${JSON.stringify(find)} ${count} ${count === 1 ? 'time' : 'times'}`); else notes.push(`Did not find ${JSON.stringify(find)}${e.paragraph === undefined ? '' : ` in paragraph ${e.paragraph}`}.`);
    } else if (e.op === 'insert') {
      const key = Number.isInteger(e.after) ? 'after' : 'before';
      const n = at(e, key); if (n < 0) continue;
      if (typeof e.text !== 'string') { notes.push('An insert needs the text of the new paragraph.'); continue; }
      let id; if (e.style !== undefined) { id = styleId(e.style); if (id === undefined) continue; }
      let np = newParagraph(px[n], e.text, id); if (track) np = trackedParagraph(np, track);
      (key === 'after' ? after : before).set(n, [...((key === 'after' ? after : before).get(n) || []), np]);
      done.push(`new paragraph ${key} ${n}`);
    } else if (e.op === 'delete') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      if (ps[n].tbl) { notes.push(`Paragraph ${n} is in a table: set its text to "" instead.`); continue; }
      if (/<w:sectPr/.test(masked(px[n]))) { notes.push(`Paragraph ${n} holds a section break: set its text to "" instead.`); continue; }
      if (/<w:drawing|<w:pict/.test(masked(px[n])) && e.picture !== true) { notes.push(`Paragraph ${n} has a picture in it, so it was not deleted (to delete the picture too, send picture: true).`); continue; }
      if (track) { const d = trackedDelete(px[n], track); if (d === null) continue; px[n] = d; done.push(`suggested deleting paragraph ${n}`); continue; }
      dead.add(n); done.push(`deleted paragraph ${n}`);
    } else if (e.op === 'style') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      const id = styleId(e.style); if (id === undefined) continue;
      let next = setStyle(px[n], id); if (id === null) next = next.replace(/<w:numPr>[\s\S]*?<\/w:numPr>/, ''); if (next !== px[n]) { px[n] = next; done.push(`paragraph ${n} style`); }
    } else if (e.op === 'format') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      const set = e.clear ? null : checkRun(e.set, notes);
      if (!e.clear && !Object.keys(set).length) { notes.push(`Paragraph ${n}: nothing to format: give "set" (b, i, u, st, ff, sz, c, hl, va, caps, sc) or "clear": true.`); continue; }
      const sp = spans(e, n); if (!sp) continue;
      let next = px[n]; for (const [a, b] of sp.slice().reverse()) next = e.clear ? clearText(next, a, b) : formatText(next, a, b, set);
      if (next !== px[n]) { px[n] = next; done.push(`paragraph ${n} ${e.clear ? 'formatting cleared' : 'formatting'}`); }
    } else if (e.op === 'paragraph') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      const set = checkPara(e.set, notes); let next = Object.keys(set).length ? setParagraph(px[n], set) : px[n];
      if (e.indent === 1 || e.indent === -1) next = indentStep(next, e.indent); else if (e.indent !== undefined) notes.push('"indent" must be 1 (further in) or -1 (further out).');
      if (next !== px[n]) { px[n] = next; done.push(`paragraph ${n} layout`); } else if (!Object.keys(set).length && e.indent === undefined) notes.push(`Paragraph ${n}: nothing to change: give "set" (al, sb, sa, ln, il, ir, fl, keepNext) or "indent".`);
    } else if (e.op === 'list') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      if (!['bullet', 'number', 'none'].includes(e.type)) { notes.push('A list change needs type: "bullet", "number" or "none".'); continue; }
      const next = setList(px[n], e.type, ctx, n > 0 && !dead.has(n - 1) ? px[n - 1] : '');
      if (next !== px[n]) { px[n] = next; done.push(`paragraph ${n} ${e.type === 'none' ? 'not a list item' : `${e.type} list item`}`); }
    } else if (e.op === 'link') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      const sp = spans(e, n); if (!sp) continue;
      let url = e.url;
      if (typeof e.anchor === 'string') { if (!marks.has(e.anchor)) { notes.push(`There is no bookmark ${JSON.stringify(e.anchor)}: add it first with a bookmark edit.`); continue; } url = `#${e.anchor}`; }
      let next = px[n]; for (const [a, b] of sp.slice().reverse()) { next = setLink(next, a, b, url, ctx, notes); if (next === null) break; }
      if (next !== null && next !== px[n]) { px[n] = next; done.push(`paragraph ${n} ${url ? 'link' : 'link removed'}`); }
    } else if (e.op === 'pagebreak' || e.op === 'hr' || e.op === 'table') {
      const key = Number.isInteger(e.after) ? 'after' : 'before', n = at(e, key); if (n < 0) continue;
      if (ps[n].tbl) { notes.push(`Paragraph ${n} is in a table: a ${e.op} goes between paragraphs, not inside a cell.`); continue; }
      let block;
      if (e.op === 'pagebreak') block = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
      else if (e.op === 'hr') block = '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/></w:pBdr></w:pPr></w:p>';
      else {
        const r = e.rows, c = e.cols;
        if (!Number.isInteger(r) || !Number.isInteger(c) || r < 1 || r > 50 || c < 1 || c > 10) { notes.push('A table needs rows (1 to 50) and cols (1 to 10).'); continue; }
        block = tableXml(r, c, textWidth(xml));
      }
      const map = key === 'after' ? after : before; map.set(n, [...(map.get(n) || []), block]);
      done.push(`${e.op === 'hr' ? 'horizontal line' : e.op === 'pagebreak' ? 'page break' : `${e.rows} by ${e.cols} table`} ${key} ${n}`);
    } else if (e.op === 'image') {
      const key = Number.isInteger(e.after) ? 'after' : 'before', n = at(e, key); if (n < 0) continue;
      if (ps[n].tbl) { notes.push(`Paragraph ${n} is in a table: a picture goes between paragraphs, not inside a cell.`); continue; }
      const bytes = Buffer.isBuffer(e.bytes) ? e.bytes : typeof e.data === 'string' ? Buffer.from(e.data, 'base64') : null;
      if (!bytes) { notes.push('A picture needs its file: "path" (a PNG, JPEG or GIF in an allowed folder).'); continue; }
      const r = insertPicture(ctx, xml, bytes, { width: e.width, alt: typeof e.alt === 'string' ? e.alt : '', name: typeof e.name === 'string' && e.name ? e.name.replace(/\.[a-z0-9]+$/i, '') : 'Picture', textPt: textWidth(xml) / 20 });
      if (typeof r === 'string') { notes.push(r); continue; }
      const map = key === 'after' ? after : before; map.set(n, [...(map.get(n) || []), r.xml]); done.push(`picture ${key} ${n}`);
    } else if (e.op === 'imagealt' || e.op === 'imagedelete') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      const idx = Number.isInteger(e.index) ? e.index : 0;
      const next = e.op === 'imagealt' ? (typeof e.alt === 'string' ? setAlt(px[n], idx, e.alt) : null) : removePicture(px[n], idx);
      if (e.op === 'imagealt' && typeof e.alt !== 'string') { notes.push('Alt text needs "alt": the words describing the picture.'); continue; }
      if (next === null) { notes.push(`Paragraph ${n} has no picture${idx ? ` number ${idx}` : ''}.`); continue; }
      if (next !== px[n]) { px[n] = next; done.push(`paragraph ${n} ${e.op === 'imagealt' ? 'picture description' : 'picture removed'}`); }
    } else if (e.op === 'imagesize') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      if (!(Number.isFinite(e.width) && e.width > 0)) { notes.push('A picture size needs width in points (a number above 0).'); continue; }
      const next = resizePicture(px[n], Number.isInteger(e.index) ? e.index : 0, e.width, textWidth(xml) / 20);
      if (next === null) { notes.push(`Paragraph ${n} has no picture${Number.isInteger(e.index) ? ` number ${e.index}` : ''}.`); continue; }
      if (next !== px[n]) { px[n] = next; done.push(`paragraph ${n} picture size`); }
    } else if (e.op === 'footnote') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      if (typeof e.text !== 'string') { notes.push('A footnote needs text (it can be empty: "").'); continue; }
      let pos;
      if (typeof e.find === 'string') { const t = textOf(px[n]), i = e.find ? t.indexOf(e.find) : -1; if (i < 0) { notes.push(`Paragraph ${n} does not contain ${JSON.stringify(e.find)}.`); continue; } pos = i + e.find.length; }
      else if (e.at === undefined) pos = textOf(px[n]).length; else if (Number.isInteger(e.at) && e.at >= 0) pos = e.at; else { notes.push('"at" must be a character position in the paragraph.'); continue; }
      const r = addFootnote(ctx, px[n], pos, e.text); if (typeof r === 'string') { notes.push(r); continue; }
      px[n] = r.px; done.push(`footnote ${r.id} in paragraph ${n}`);
    } else if (e.op === 'footnotetext') {
      if (typeof e.text !== 'string' || !Number.isInteger(e.id)) { notes.push('A footnote text change needs id (a number) and text.'); continue; }
      const r = setFootnote(ctx, e.id, e.text); if (r) { notes.push(r); continue; } done.push(`footnote ${e.id} text`);
    } else if (e.op === 'footnotedelete') {
      if (!Number.isInteger(e.id) || !removeFootnote(ctx, e.id)) { notes.push(`There is no footnote ${JSON.stringify(e.id)}.`); continue; }
      for (const p of ps) px[p.index] = stripMarks(px[p.index], 'fn', e.id); done.push(`footnote ${e.id} deleted`);
    } else if (e.op === 'comment') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      if (typeof e.text !== 'string' || !e.text.trim()) { notes.push('A comment needs text.'); continue; }
      const sp = spans(e, n); if (!sp) continue; const len = textOf(px[n]).length;
      const r = addComment(ctx, px[n], sp[0][0] ?? 0, Math.min(sp[0][1] ?? len, len), { text: e.text, author: typeof e.author === 'string' && e.author ? e.author : 'You', date: typeof e.date === 'string' ? e.date : undefined });
      if (typeof r === 'string') { notes.push(`Paragraph ${n}: ${r}`); continue; }
      px[n] = r.px; done.push(`comment ${r.id} on paragraph ${n}`);
    } else if (e.op === 'commentdelete') {
      if (!Number.isInteger(e.id) || !removeComment(ctx, e.id)) { notes.push(`There is no comment ${JSON.stringify(e.id)}.`); continue; }
      for (const p of ps) px[p.index] = stripMarks(px[p.index], 'cm', e.id); done.push(`comment ${e.id} deleted`);
    } else if (e.op === 'sectionbreak') {
      const n = at(e, 'after'); if (n < 0) continue;
      if (ps[n].tbl) { notes.push(`Paragraph ${n} is in a table: put the section break after the table.`); continue; }
      const type = e.type ?? 'nextPage';
      if (!TYPES[type]) { notes.push('"type" must be nextPage, continuous, evenPage or oddPage.'); continue; }
      if (e.columns !== undefined && !(Number.isInteger(e.columns) && e.columns >= 1 && e.columns <= 4)) { notes.push('"columns" must be 1, 2, 3 or 4.'); continue; }
      if (px.some((x, i) => i > n && !dead.has(i) && /<w:sectPr\b/.test(masked(x)))) { notes.push('There is already a section break after that paragraph: add the new one after the last one.'); continue; }
      if (/<w:sectPr\b/.test(masked(px[n]))) { notes.push(`Paragraph ${n} already ends a section.`); continue; }
      const last = xml.lastIndexOf('<w:sectPr'), cur = last < 0 ? '<w:sectPr></w:sectPr>' : xml.slice(last, xml.indexOf('</w:sectPr>', last) + '</w:sectPr>'.length);
      const brk = cur.replace(/<w:sectPr\b([^>]*)\/>/, '<w:sectPr$1></w:sectPr>');
      let pp = /\/>$/.test(px[n]) && !/<\/w:p>$/.test(px[n]) ? `${px[n].replace(/\s*\/>$/, '>')}</w:p>` : px[n];
      pp = /<w:pPr>/.test(pp) ? pp.replace(/(<w:pPrChange\b|<\/w:pPr>)/, `${brk}$1`) : pp.replace(/^(<w:p(?:\s[^>]*)?>)/, `$1<w:pPr>${brk}</w:pPr>`);
      px[n] = pp; pageOps.push({ type, ...(e.columns ? { columns: e.columns } : {}) }); done.push(`${type === 'continuous' ? 'continuous section break' : 'section break'} after paragraph ${n}`);
    } else if (e.op === 'accept' || e.op === 'reject') {
      if (e.id === undefined && e.all !== true) { notes.push(`To ${e.op} suggestions give an id (from doc_suggestions) or all: true.`); continue; }
      if (e.id !== undefined && !Number.isInteger(e.id)) { notes.push('"id" must be a whole number.'); continue; }
      let n2 = 0; for (const p of ps) { if (dead.has(p.index)) continue; const r = resolveIn(px[p.index], e.op === 'accept', e.id); if (!r.changed) continue; px[p.index] = r.px; if (r.drop) dead.add(p.index); n2++; }
      if (n2) done.push(`${e.op === 'accept' ? 'accepted' : 'rejected'} ${e.all === true ? 'every suggestion' : `suggestion ${e.id}`}`); else notes.push(e.all === true ? 'There are no suggestions.' : `There is no suggestion ${e.id}.`);
    } else if (e.op === 'bookmark') {
      const n = at(e, 'paragraph'); if (n < 0) continue;
      if (!validName(e.name)) { notes.push('A bookmark needs a name of letters, digits and underscores, starting with a letter, up to 40 characters.'); continue; }
      if (marks.has(e.name)) { notes.push(`There is already a bookmark ${JSON.stringify(e.name)}.`); continue; }
      px[n] = addBookmark(px[n], e.name, markId++); marks.add(e.name); done.push(`paragraph ${n} bookmark ${e.name}`);
    } else if (e.op === 'toc') {
      const key = Number.isInteger(e.after) ? 'after' : 'before';
      const n = at(e, key); if (n < 0) continue;
      const levels = e.levels === undefined ? 3 : e.levels;
      if (!Number.isInteger(levels) || levels < 1 || levels > 6) { notes.push('"levels" must be a whole number from 1 to 6.'); continue; }
      const kinds = model(buf).paragraphs, heads = [];
      kinds.forEach((p, i) => { const h = /^h([1-6])$/.exec(p.k); if (h && !dead.has(i) && p.text.trim()) heads.push({ i, level: Number(h[1]), text: p.text.trim() }); });
      for (const h of heads.filter((x) => x.level <= levels)) { h.mark = `_Toc${100000 + h.i}`; if (!marks.has(h.mark)) { px[h.i] = addBookmark(px[h.i], h.mark, markId++); marks.add(h.mark); } }
      const made = tocParagraphs(heads, { levels, title: typeof e.title === 'string' ? e.title : 'Contents', styles: new Set([...(all['word/styles.xml'] || Buffer.alloc(0)).toString('utf8').matchAll(/w:styleId="(TOC\d)"/g)].map((m) => m[1])) });
      (key === 'after' ? after : before).set(n, [...((key === 'after' ? after : before).get(n) || []), ...made]);
      done.push(`table of contents ${key} ${n}`);
    } else if (e.op === 'props') {
      const o = {}; for (const k of ['title', 'subject', 'author', 'keywords', 'description']) if (typeof e[k] === 'string') o[k] = e[k];
      if (!Object.keys(o).length) { notes.push('Document properties need title, subject, author, keywords or description.'); continue; }
      ctx.set('docProps/core.xml', setProps(ctx.get('docProps/core.xml'), o)); done.push('document properties');
    } else if (e.op === 'page') {
      const [o, bad] = checkPage(e); notes.push(...bad); if (bad.length || !Object.keys(o).length) continue;
      pageOps.push(o); done.push('page setup');
    } else if (e.op === 'header' || e.op === 'footer') {
      if (typeof e.text !== 'string') { notes.push(`A ${e.op} needs text (use {page} for the page number and {pages} for the page count).`); continue; }
      if (e.al !== undefined && !['left', 'center', 'right', 'justify'].includes(e.al)) { notes.push('"al" must be left, center, right or justify.'); continue; }
      if (usedHF.has(e.op)) { notes.push(`Only one ${e.op} edit in a call.`); continue; }
      const r = writeHeadFoot(ctx, all, xml, e.op, e.text, e.al);
      if (r.note) { notes.push(r.note); continue; }
      usedHF.add(e.op); if (r.ref) refs.push(r.ref); done.push(`${e.op} text`);
    } else notes.push(`Unknown edit ${JSON.stringify(e.op)}: use sectionbreak, accept, reject, bookmark, toc, props, cellfmt, cellmerge, colwidth, set, replace, insert, delete, style, format, paragraph, list, link, pagebreak, hr, table, image, imagesize, imagealt, imagedelete, footnote, footnotetext, footnotedelete, comment, commentdelete, page, header, footer, tablerow, tablecol or tabledelete.`);
  }
  if (track) notes.push(...track.notes);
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
  out = addRefs(out, refs); for (const o of pageOps) out = setPage(out, o);
  if (ctx.needR && !/<w:document\b[^>]*\sxmlns:r=/.test(out)) out = out.replace(/<w:document\b/, '<w:document xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"');
  all[PART] = Buffer.from(out, 'utf8');
  return { buf: zip(names.map((n) => ({ name: n, data: all[n] }))), done, notes };
}

/* ---------- what changed ---------- */

/**
 * The difference between two models: [{ type: 'changed' | 'added' | 'removed', i, before?, after? }] in document order. `i` is the paragraph's
 * index in the new document (for a removed paragraph: the index of the paragraph that follows it). Paragraphs are matched by their text and how they
 * look, so a paragraph whose formatting alone changed is a 'changed' one with the same text before and after, and format: true.
 */
export function diff(a, b, limit = 200) {
  const key = (p) => `${p.text}\u0000${p.look || ''}`, x = a.paragraphs.map(key), y = b.paragraphs.map(key), out = [];
  const text = (k) => k.slice(0, k.indexOf('\u0000'));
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
    for (let n = 0; n < pair; n++) out.push({ type: 'changed', i: yi + n, before: text(gone[n]), after: text(came[n]), ...(text(gone[n]) === text(came[n]) ? { format: true } : {}) });
    for (let n = pair; n < came.length; n++) out.push({ type: 'added', i: yi + n, after: text(came[n]) });
    for (let n = pair; n < gone.length; n++) out.push({ type: 'removed', i: yi + came.length, before: text(gone[n]) });
    yi += came.length;
  }
  return out.length > limit ? Object.assign(out.slice(0, limit), { more: out.length - limit }) : out;
}
