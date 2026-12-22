// The Docs tools the Copilot uses to LOOK at a document before changing it: its outline, a search, its counts, a table as a grid and its comments;
// and to start a new document. None of them changes an existing file. Paragraph numbers are the ones doc_read uses.
import fs from 'node:fs';
import path from 'node:path';
import { input, output } from '../sdk/index.js';
import { makeDocx } from '../office/office.js';
import { model, notesOf, paragraphs, suggestions } from '../office/docx.js';
import { unzip } from '../office/extract.js';
import { toMarkdown } from '../office/markdown.js';
import { toPdf } from '../office/pdf.js';

const DOCX = /\.docx$/i;
const prop = { type: 'string', description: 'The full path of the .docx file.' };
const FIND_MAX = 100, CONTEXT = 70, OUTLINE_MAX = 400, TABLE_ROWS_MAX = 200, TABLE_CELL = 120;
const HEADING = /^h([1-6])$/;

const open = (p) => { const f = input(p, DOCX, 'Word (.docx) file'), buf = fs.readFileSync(f); return { f, buf, m: model(buf) }; };
const clip = (s, n) => (s.length > n ? `${s.slice(0, n - 1)}…` : s);

/** The headings (and the Title) of a model as a flat list with their level. */
export function outlineOf(m) {
  const out = [];
  for (const p of m.paragraphs) {
    if (p.tbl) continue; // a heading inside a table cell is not part of the outline
    const h = HEADING.exec(p.k || '');
    if (p.k === 'title') out.push({ paragraph: p.i, level: 0, text: p.text });
    else if (h && p.text.trim()) out.push({ paragraph: p.i, level: Number(h[1]), text: p.text });
  }
  return out;
}

/** Where `needle` occurs: [{ paragraph, at, context }]. */
export function findIn(m, needle, { matchCase = false, max = FIND_MAX } = {}) {
  const hits = []; const n = matchCase ? needle : needle.toLowerCase();
  for (const p of m.paragraphs) {
    const t = matchCase ? p.text : p.text.toLowerCase();
    for (let at = t.indexOf(n); at !== -1; at = t.indexOf(n, at + Math.max(1, n.length))) {
      const a = Math.max(0, at - CONTEXT / 2), b = Math.min(p.text.length, at + n.length + CONTEXT / 2);
      hits.push({ paragraph: p.i, at, context: `${a > 0 ? '…' : ''}${p.text.slice(a, b)}${b < p.text.length ? '…' : ''}` });
      if (hits.length >= max) return { hits, more: true };
    }
  }
  return { hits, more: false };
}

/** The counts of a document. */
export function statsOf(m, notes, links = 0) {
  const text = m.paragraphs.map((p) => p.text).join('\n');
  const words = (text.match(/\S+/g) || []).length;
  const count = (k) => m.paragraphs.filter((p) => p.k === k).length;
  return {
    paragraphs: m.paragraphs.length, nonEmpty: m.paragraphs.filter((p) => p.text.trim()).length, words, characters: text.replace(/\n/g, '').length,
    headings: m.paragraphs.filter((p) => HEADING.test(p.k || '')).length, listItems: count('li'),
    tables: new Set(m.paragraphs.filter((p) => p.tbl).map((p) => p.tbl.id)).size, pictures: m.paragraphs.filter((p) => p.img).length,
    links, footnotes: notes.footnotes.length, comments: notes.comments.length,
  };
}

/** Every table as a grid of cell text: [{ id, rows: [[{ text, paragraph }]] }]. A cell with several paragraphs is joined with " / ". */
export function tablesOf(m) {
  const tables = new Map();
  for (const p of m.paragraphs) {
    if (!p.tbl) continue;
    const { id, row, col } = p.tbl; if (row < 0 || col < 0) continue;
    if (!tables.has(id)) tables.set(id, []);
    const rows = tables.get(id); while (rows.length <= row) rows.push([]);
    const r = rows[row]; while (r.length <= col) r.push(null);
    if (!r[col]) r[col] = { text: p.text, paragraph: p.i };
    else r[col].text += ` / ${p.text}`;
  }
  return [...tables.entries()].map(([id, rows]) => ({ id: id + 1, rows: rows.map((r) => r.map((c) => c || { text: '', paragraph: null })) }));
}

/** The comments with the paragraph each one is on (the paragraph its range starts in). */
export function commentsOf(buf) {
  const doc = unzip(buf, (n) => n === 'word/document.xml')['word/document.xml']?.toString('utf8') || '';
  const spans = paragraphs(doc), on = new Map();
  for (const s of spans) for (const m of doc.slice(s.start, s.end).matchAll(/<w:commentRangeStart\s[^>]*w:id="(\d+)"/g)) if (!on.has(m[1])) on.set(m[1], s.index);
  for (const s of spans) for (const m of doc.slice(s.start, s.end).matchAll(/<w:commentReference\s[^>]*w:id="(\d+)"/g)) if (!on.has(m[1])) on.set(m[1], s.index);
  return notesOf(buf).comments.map((c) => ({ id: c.id, author: c.author || '', date: c.date || '', text: c.text, paragraph: on.has(String(c.id)) ? on.get(String(c.id)) : null }));
}

const fmtLine = (p) => {
  const f = p.fmt || {}, r = (p.runs || []).find((x) => x.text.trim())?.f || {};
  const bits = [r.ff && `${r.ff}${r.sz ? ` ${r.sz}` : ''}`, r.b && 'bold', r.i && 'italic', r.u && 'underline', r.st && 'strike', r.c && `colour ${r.c}`, f.al && f.al !== 'left' && f.al, f.ln && `line ${f.ln}`, f.sb && `before ${f.sb}pt`, f.sa && `after ${f.sa}pt`, f.il && `indent ${f.il}pt`].filter(Boolean);
  return bits.join(', ');
};

export default [
  {
    name: 'doc_outline', readOnly: true,
    description: 'The structure of a Word document: its Title and headings as JSON, each with the paragraph number (the one doc_read and doc_apply use), its level (0 for the Title, 1-6 for headings) and text. Read this first on a long document, then doc_read only the part you need with from and to.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => { const o = outlineOf(open(p).m); return JSON.stringify({ headings: o.slice(0, OUTLINE_MAX), more: o.length > OUTLINE_MAX }); },
  },
  {
    name: 'doc_find', readOnly: true,
    description: 'Find a word or phrase in a Word document: every place it occurs, as JSON with the paragraph number, the position in that paragraph and a short line of context. Case is ignored unless matchCase is true. Use it to get the paragraph number to change, instead of reading the whole document.',
    inputSchema: { type: 'object', properties: { path: prop, text: { type: 'string', description: 'The words to look for.' }, matchCase: { type: 'boolean' } }, required: ['path', 'text'] },
    run: async ({ path: p, text, matchCase }) => {
      if (typeof text !== 'string' || !text.trim()) throw new Error('Give the words to look for in "text".');
      const r = findIn(open(p).m, text, { matchCase: matchCase === true });
      return JSON.stringify({ count: r.hits.length, more: r.more, hits: r.hits });
    },
  },
  {
    name: 'doc_stats', readOnly: true,
    description: 'The counts of a Word document as JSON: words, characters, paragraphs, headings, list items, tables, pictures, footnotes and comments, and the page size in points.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => {
      const { buf, m } = open(p), full = model(buf, { format: true });
      const links = (unzip(buf, (n) => n === 'word/document.xml')['word/document.xml']?.toString('utf8').match(/<w:hyperlink\b/g) || []).length;
      return JSON.stringify({ ...statsOf(m, notesOf(buf), links), page: full.page });
    },
  },
  {
    name: 'doc_tables', readOnly: true,
    description: 'Every table of a Word document as a grid of cell text, as JSON: for each table its number (the one doc_read shows) and its rows of cells, each with its text and the paragraph number inside that cell, so doc_apply can change it. Long cells are shortened.',
    inputSchema: { type: 'object', properties: { path: prop, table: { type: 'integer', description: 'Only this table (as numbered in doc_read, from 1).' } }, required: ['path'] },
    run: async ({ path: p, table }) => {
      let t = tablesOf(open(p).m); if (Number.isInteger(table)) t = t.filter((x) => x.id === table);
      let cut = false;
      t = t.map((x) => { if (x.rows.length > TABLE_ROWS_MAX) cut = true; return { id: x.id, rows: x.rows.slice(0, TABLE_ROWS_MAX).map((r) => r.map((c) => ({ ...c, text: clip(c.text, TABLE_CELL) }))) }; });
      return JSON.stringify({ tables: t, ...(cut ? { note: `Only the first ${TABLE_ROWS_MAX} rows of a long table are shown.` } : {}) });
    },
  },
  {
    name: 'doc_comments', readOnly: true,
    description: 'The comments of a Word document as JSON: each one\'s id (what doc_apply uses to delete it), author, date, text and the paragraph it is on.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => JSON.stringify({ comments: commentsOf(open(p).buf) }),
  },
  {
    name: 'doc_create', destructive: true,
    description: 'Make a new Word document from simple markdown (# headings, - bullets, 1. numbers, **bold**, *italic*, a blank line between paragraphs) in a folder you may change. It never replaces a file unless overwrite is true. Then use doc_apply to format it.',
    inputSchema: { type: 'object', properties: { path: { type: 'string', description: 'The full path of the new .docx file.' }, text: { type: 'string', description: 'The content, as markdown.' }, overwrite: { type: 'boolean' } }, required: ['path', 'text'] },
    run: async ({ path: p, text, overwrite }) => {
      if (typeof text !== 'string') throw new Error('Give the content of the document in "text".');
      const target = output({ to: p, overwrite: overwrite === true, kind: DOCX, what: 'Word (.docx) file' });
      fs.mkdirSync(path.dirname(target), { recursive: true });
      fs.writeFileSync(target, makeDocx(text));
      return `Made ${path.basename(target)} (${(text.match(/\S+/g) || []).length} words) in ${path.dirname(target)}.`;
    },
  },
  {
    name: 'doc_suggestions', readOnly: true,
    description: 'The suggestions (tracked changes) waiting in a Word document: id, who made it, what kind (insertion, deletion, new paragraph, deleted paragraph), the words, and the paragraph number. Settle them with doc_apply accept or reject.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => {
      const f = input(p, DOCX, 'Word (.docx) file'), list = suggestions(fs.readFileSync(f));
      if (!list.length) return `${path.basename(f)} has no suggestions waiting.`;
      return `${path.basename(f)}: ${list.length} suggestion${list.length === 1 ? '' : 's'}\n` + list.slice(0, 200).map((x) => `[${x.id}] ${x.kind} by ${x.author || 'someone'}${x.date ? ` on ${x.date.slice(0, 10)}` : ''}, paragraph ${x.paragraph}${x.text ? `: ${JSON.stringify(x.text.length > 120 ? `${x.text.slice(0, 120)}…` : x.text)}` : ''}`).join('\n');
    },
  },
  {
    name: 'doc_export', destructive: true,
    description: 'Save a Word document as Markdown text (format "markdown", the default: headings, bullets, numbers, bold, italic, tables as pipe tables) or as a simple PDF (format "pdf": the text, headings, bullets, bold, italic and tables on pages the size the document says; no pictures, colours or fonts, and letters outside Western European ones become "?"). Pictures are marked, not exported. The .docx is not changed. It never replaces a file unless overwrite is true.',
    inputSchema: { type: 'object', properties: { path: prop, format: { type: 'string', description: 'markdown (default) or pdf.' }, to: { type: 'string', description: 'The full path of the new file (default: next to the document).' }, overwrite: { type: 'boolean' } }, required: ['path'] },
    run: async ({ path: p, format = 'markdown', to, overwrite }) => {
      const kind = String(format).toLowerCase(); if (!['markdown', 'md', 'pdf'].includes(kind)) throw new Error('format must be markdown or pdf.');
      const pdf = kind === 'pdf', f = input(p, DOCX, 'Word (.docx) file');
      const target = output({ from: f, to, ext: pdf ? '.pdf' : '.md', suffix: 'export', overwrite: overwrite === true, kind: pdf ? /\.pdf$/i : /\.md$/i, what: pdf ? 'PDF file' : 'Markdown (.md) file' });
      const m = model(fs.readFileSync(f), { format: true }), data = pdf ? toPdf(m, { title: path.basename(f, path.extname(f)) }) : toMarkdown(m.paragraphs);
      fs.mkdirSync(path.dirname(target), { recursive: true }); fs.writeFileSync(target, data);
      return `Saved ${path.basename(target)} in ${path.dirname(target)}.`;
    },
  },
];

export { fmtLine };
