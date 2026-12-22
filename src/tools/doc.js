// The Docs tools. The Copilot uses doc_read, doc_apply, doc_changes, doc_undo and doc_keep; the editor screen uses docs_list, doc_load, doc_version,
// doc_save_edits and the same changes/undo/keep. Every change to a file goes through the SDK's saveFile, so it can be undone or kept.
// A file is changed in place (patched, so what the app does not touch stays byte for byte); the old version is kept in "Sqiril undo".
import fs from 'node:fs';
import path from 'node:path';
import { allowed, changes, input, resolveInside } from '../sdk/index.js';
import { diff, edit, model, notesOf } from '../office/docx.js';
import * as history from '../office/history.js';
import { unzip } from '../office/extract.js';
import { MIME, mediaOf } from '../office/images.js';
import look, { fmtLine } from './doc-look.js';

const DOCX = /\.docx$/i, PICTURE = /\.(png|jpe?g|gif)$/i;
const SKIP = new Set(['node_modules', '.git', 'Sqiril undo', 'Deleted by Sqiril']);
const LIST_MAX = 200, WALK_MAX = 20000, DEPTH = 5, LOAD_MAX = 1_900_000, READ_MAX = 18_000, EDITS_MAX = 300, TURNS_SHOWN = 5, SHOWN_CHANGES = 120;
const prop = { type: 'string', description: 'The full path of the .docx file.' };
const stopped0 = (lines, stopped) => stopped >= 0; // notes and comments come at the end of the document: only with the last part
const KIND = { title: 'Title', h1: 'Heading 1', h2: 'Heading 2', h3: 'Heading 3', h4: 'Heading 4', h5: 'Heading 5', h6: 'Heading 6', li: 'List item' };

/** The model of a .docx file, or a plain sentence. */
function open(p) {
  const f = input(p, DOCX, 'Word (.docx) file');
  return { f, buf: fs.readFileSync(f), m: model(fs.readFileSync(f)) };
}

/** Apply edits to the file and save the result as one undoable change. */
function apply(p, edits, source, label, opts = {}) {
  const { f, buf } = open(p);
  if (Array.isArray(edits) && source === 'copilot') edits = edits.map((e) => (e && e.op === 'comment' && !e.author ? { ...e, author: 'Copilot' } : e));
  if (Array.isArray(edits)) edits = edits.map((e) => (e && e.op === 'image' && typeof e.path === 'string' ? { ...e, bytes: fs.readFileSync(input(e.path, PICTURE, 'picture file')), path: undefined } : e));
  if (!Array.isArray(edits) || !edits.length) throw new Error('Give the edits as a list, like { "op": "set", "paragraph": 3, "text": "..." }.');
  if (edits.length > EDITS_MAX) throw new Error(`At most ${EDITS_MAX} edits in one go.`);
  const r = edit(buf, edits, opts);
  const notes = r.notes.length ? ` Not done: ${r.notes.join(' ')}` : '';
  if (!r.buf) return `Nothing was changed.${notes || ' The text was already like that.'}`;
  const saved = changes.saveFile(f, r.buf, { source, label });
  if (source === 'you') { try { history.record(f, buf, r.buf); } catch { /* the edit is saved; only its undo is lost */ } } // your own edits can be stepped back in the editor
  return `Done in ${path.basename(f)}: ${r.done.join('; ')}.${notes} This is change ${saved.turn}: say so if the person wants it undone.`;
}

/** The docx files in the allowed folders, newest first. */
function list() {
  const out = []; let seen = 0;
  const walk = (dir, depth) => {
    let entries; try { entries = fs.readdirSync(dir, { withFileTypes: true }); } catch { return; }
    for (const e of entries) {
      if (++seen > WALK_MAX) return;
      if (e.name.startsWith('.') || e.name.startsWith('~$') || SKIP.has(e.name)) continue;
      const full = path.join(dir, e.name);
      if (e.isDirectory()) { if (depth < DEPTH) walk(full, depth + 1); } else if (e.isFile() && DOCX.test(e.name)) { try { const st = fs.statSync(full); out.push({ path: full, name: e.name, modified: st.mtimeMs, size: st.size }); } catch { /* gone */ } }
    }
  };
  for (const root of allowed()) walk(root, 0);
  out.sort((x, y) => y.modified - x.modified);
  return { files: out.slice(0, LIST_MAX), more: out.length > LIST_MAX };
}

/** One paragraph as a line for the Copilot: "[3] (Heading 1) text", with table cells and pictures marked. */
const line = (p) => `[${p.i}]${KIND[p.k] ? ` (${KIND[p.k]}${p.lvl ? `, level ${p.lvl + 1}` : ''})` : ''}${p.tbl ? ` (table ${p.tbl.id + 1}, row ${p.tbl.row + 1}, column ${p.tbl.col + 1})` : ''}${p.img ? ' (picture)' : ''} ${p.text.replace(/\n/g, '\\n').replace(/\t/g, '\\t')}${(p.fn || []).map((x) => ` [footnote ${x.id}]`).join('')}${(p.cm || []).map((x) => ` [comment ${x.id}]`).join('')}`;

export default [
  {
    name: 'docs_list', readOnly: true,
    description: 'List the Word files (.docx) in the folders you allowed, newest first, as JSON: path, name, modified, size. It is what the Docs screen shows when it opens.',
    inputSchema: { type: 'object', properties: {} },
    run: async () => JSON.stringify(list()),
  },
  {
    name: 'doc_load', readOnly: true,
    description: 'For the Docs screen: a whole document as JSON (every paragraph with its kind, text and bold/italic/underline runs, and the table cell it is in). It is large: the Copilot should use doc_read instead.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => {
      const f = input(p, DOCX, 'Word (.docx) file'), m = model(fs.readFileSync(f), { format: true }), st = fs.statSync(f);
      let json = JSON.stringify({ path: f, name: path.basename(f), mtimeMs: st.mtimeMs, size: st.size, styles: m.styles, page: m.page, header: m.header, footer: m.footer, notes: m.notes, tables: m.tables, boxes: m.boxes, cut: m.cut, paragraphs: m.paragraphs });
      if (json.length > LOAD_MAX) { // show the start of a very long document, and say so
        let keep = m.paragraphs.length; while (keep > 1 && json.length > LOAD_MAX) { keep = Math.floor(keep * 0.8); json = JSON.stringify({ path: f, name: path.basename(f), mtimeMs: st.mtimeMs, size: st.size, styles: m.styles, page: m.page, header: m.header, footer: m.footer, notes: m.notes, tables: m.tables, boxes: m.boxes, cut: true, paragraphs: m.paragraphs.slice(0, keep) }); }
      }
      return json;
    },
  },
  {
    name: 'doc_version', readOnly: true,
    description: 'When a file last changed (and its size), as JSON. The Docs screen asks every few seconds to notice that the Copilot changed the file.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => { const st = fs.statSync(input(p, DOCX, 'Word (.docx) file')); return JSON.stringify({ mtimeMs: st.mtimeMs, size: st.size }); },
  },
  {
    name: 'doc_read', readOnly: true,
    description: 'Read a Word document as numbered paragraphs, one per line: "[3] (Heading 1) text". The numbers are what doc_apply uses. Table cells are marked with their table, row and column; pictures are marked, not shown. Give from and to to read part of a long document. It reads the text only, not headers, footers or text boxes.',
    inputSchema: { type: 'object', properties: { path: prop, from: { type: 'integer', description: 'The first paragraph number to read (default 0).' }, to: { type: 'integer', description: 'The last paragraph number to read (default: as many as fit).' }, formatting: { type: 'boolean', description: 'Also show how each paragraph looks: font, size, bold, colour, alignment, spacing.' } }, required: ['path'] },
    run: async ({ path: p, from = 0, to, formatting }) => {
      const o = open(p), m = formatting === true ? model(o.buf, { format: true }) : o.m, n = m.paragraphs.length;
      const lo = Math.max(0, Number.isInteger(from) ? from : 0), hi = Math.min(n - 1, Number.isInteger(to) ? to : n - 1);
      const lines = []; let size = 0, stopped = -1;
      for (let i = lo; i <= hi; i++) { const l = formatting === true ? `${line(m.paragraphs[i])}${fmtLine(m.paragraphs[i]) ? ` {${fmtLine(m.paragraphs[i])}}` : ''}` : line(m.paragraphs[i]); if (size + l.length > READ_MAX && lines.length) { stopped = i; break; } lines.push(l); size += l.length + 1; }
      let out = lines.join('\n') || (n ? 'No paragraphs in that range.' : 'The document has no text.');
      if (stopped >= 0) out += `\n[cut at paragraph ${stopped}: the document has ${n} paragraphs. Ask for from: ${stopped} to read on.]`;
      else if (m.cut) out += '\n[the document is longer than this tool reads]';
      if (!stopped0(lines, stopped)) { const nt = notesOf(fs.readFileSync(input(p, DOCX, 'Word (.docx) file'))); const extra = [...nt.footnotes.map((x) => `[footnote ${x.id}] ${x.text.replace(/\n/g, '\\n')}`), ...nt.comments.map((x) => `[comment ${x.id} by ${x.author || 'someone'}] ${x.text.replace(/\n/g, '\\n')}`)]; if (extra.length) out += `\n${extra.join('\n')}`; }
      return `${path.basename(p)}: ${n} paragraphs\n${out}`;
    },
  },
  {
    name: 'doc_apply', destructive: true,
    description: 'Change a Word document you may edit, in place; formatting you do not touch stays as it was, and the change can be undone. edits is a list; every paragraph number is the one from doc_read as it was before this call. Each edit has an "op". Text: "set" (paragraph, text: the new text of the paragraph), "replace" (find, replace, optional paragraph, all, matchCase), "insert" (after or before: a paragraph number, text, optional style), "delete" (paragraph), "style" (paragraph, style: normal, title, heading1 to heading4). Look: "format" (paragraph; the words by find, or from and to as character positions in the paragraph, else all of it; set: any of b, i, u, st, caps, sc true or false, va "sup" | "sub" | null, ff a font name, sz points, c and hl colours like "#1c033c" or null for none; or clear: true), "paragraph" (paragraph; set: al left | center | right | justify, sb and sa points of space before and after, ln line spacing as a multiple like 1.15, il, ir, fl indents in points, fl negative for hanging; or indent 1 or -1), "list" (paragraph, type: bullet, number or none; numbered items in a row continue one list), "link" (paragraph, find or from and to, url starting with http://, https:// or mailto:, or "" to take it away; or anchor: the name of a bookmark, to jump inside the document). Navigation: "bookmark" (paragraph, name: letters, digits, underscores), "toc" (after or before a paragraph number, optional levels 1 to 6 and title; lists the headings as links and Word fills in the page numbers when the file is opened), "props" (title, subject, author, keywords, description of the file). Table cells: "cellfmt" (paragraph in the cell, shade "#d9e2f3" or null, valign top | center | bottom, scope cell | row | column | table; or header true/false: the row becomes a bold header row that repeats on each page), \"cellmerge\" (paragraph in the first cell, count: how many cells from there to the right become one), \"colwidth\" (paragraph in a cell, width in points of its column); these three are sent on their own like the row and column changes. Suggestions: with suggest: true on the call, set, replace, insert and delete are made as tracked changes by Copilot; \"accept\" and \"reject\" (id from doc_suggestions, or all: true) settle them. \"page\" also takes columns 1 to 4 (the whole document). \"sectionbreak\" (after a paragraph number; type nextPage | continuous | evenPage | oddPage; optional columns 1 to 4 for the text that follows) starts a new section, so part of a document can have columns or a different page. Pictures: "image" (after or before a paragraph number, path of a PNG, JPEG or GIF file you may read, optional width in points and alt text; it is placed in its own paragraph), "imagesize" (paragraph, width in points; the shape stays), "imagealt" (paragraph, alt: its description for people who cannot see it, optional index when a paragraph has several pictures), "imagedelete" (paragraph, optional index: takes just that picture out and keeps the text of the paragraph) and, to remove a picture paragraph, "delete" with picture: true. Notes: "footnote" (paragraph, text, and where: find (right after those words) or at (a character position), else the end of the paragraph), "footnotetext" (id, text), "footnotedelete" (id); "comment" (paragraph, text, and the words it is about: find, or from and to, else the whole paragraph; the comment is shown to the person beside the text, so use it to suggest or ask instead of changing the text) and "commentdelete" (id). doc_read lists the footnote and comment ids. Page: "page" (size letter, a4, legal or a5; orientation portrait or landscape; margins narrow, normal, wide or { top, right, bottom, left } in points), "header" and "footer" (text: what shows at the top or bottom of every page, a new line makes another line; {page} is the page number and {pages} the page count, so "Page {page} of {pages}"; optional al); a header or footer with a table or picture is left alone. Structure: "pagebreak", "hr" (a horizontal line) and "table" (rows, cols) each with after or before a paragraph number; "tablerow" (paragraph in the table, where above | below | delete), "tablecol" (where left | right | delete) and "tabledelete" must be sent alone in their call. Edit with replace or set rather than rewriting whole paragraphs, so bold and other formatting inside stay; to change how words look use format, which leaves the text alone.',
    inputSchema: {
      type: 'object',
      properties: { path: prop, edits: { type: 'array', items: { type: 'object', properties: { op: { type: 'string', enum: ['set', 'replace', 'insert', 'delete', 'style', 'format', 'paragraph', 'list', 'link', 'pagebreak', 'hr', 'table', 'image', 'imagesize', 'imagealt', 'imagedelete', 'footnote', 'footnotetext', 'footnotedelete', 'comment', 'commentdelete', 'page', 'header', 'footer', 'tablerow', 'tablecol', 'tabledelete', 'bookmark', 'toc', 'props', 'cellfmt', 'cellmerge', 'colwidth', 'accept', 'reject', 'sectionbreak'] }, paragraph: { type: 'integer' }, after: { type: 'integer' }, before: { type: 'integer' }, text: { type: 'string' }, find: { type: 'string' }, replace: { type: 'string' }, all: { type: 'boolean' }, matchCase: { type: 'boolean' }, style: { type: 'string' }, from: { type: 'integer' }, to: { type: 'integer' }, set: { type: 'object' }, clear: { type: 'boolean' }, indent: { type: 'integer' }, type: { type: 'string' }, url: { type: 'string' }, where: { type: 'string' }, rows: { type: 'integer' }, cols: { type: 'integer' }, path: { type: 'string', description: 'For "image": the full path of a PNG, JPEG or GIF file.' }, width: { type: 'number' }, alt: { type: 'string' }, index: { type: 'integer' }, picture: { type: 'boolean' }, id: { type: 'integer' }, at: { type: 'integer' }, author: { type: 'string' }, size: { type: 'string' }, orientation: { type: 'string' }, margins: { description: 'narrow, normal, wide, or an object { top, right, bottom, left } in points.' }, al: { type: 'string', description: 'For header and footer: left, center, right or justify.' }, name: { type: 'string', description: 'For bookmark: its name.' }, anchor: { type: 'string', description: 'For link: the name of a bookmark to go to, instead of url.' }, levels: { type: 'integer' }, title: { type: 'string' }, subject: { type: 'string' }, keywords: { type: 'string' }, description: { type: 'string' }, shade: { type: ['string', 'null'] }, valign: { type: ['string', 'null'] }, scope: { type: 'string' }, header: { type: 'boolean' }, count: { type: 'integer' }, columns: { type: 'integer' } }, required: ['op'] } }, label: { type: 'string', description: 'A few words on what this change does, shown to the person.' }, suggest: { type: 'boolean', description: 'true: make text changes (set, replace, insert, delete) as suggestions the person accepts or rejects, instead of changing the text outright. Use it when the person asks for suggestions or tracked changes.' } },
      required: ['path', 'edits'],
    },
    run: async ({ path: p, edits, label, suggest }) => apply(p, edits, 'copilot', label, { suggest: suggest === true, author: 'Copilot' }),
  },
  {
    name: 'doc_save_edits', destructive: true,
    description: 'For the Docs screen: save what the person typed in the editor (same edits as doc_apply, and "expect" on a set to refuse a paragraph that changed). The Copilot should use doc_apply.',
    inputSchema: { type: 'object', properties: { path: prop, edits: { type: 'array', items: { type: 'object' } } }, required: ['path', 'edits'] },
    run: async ({ path: p, edits }) => apply(p, edits, 'you', 'your edits'),
  },
  {
    name: 'doc_media', readOnly: true,
    description: 'For the Docs screen: one picture of a document as JSON { mime, data } (data is base64), so the editor can show it. rid is the picture\'s id from doc_load.',
    inputSchema: { type: 'object', properties: { path: prop, rid: { type: 'string' } }, required: ['path', 'rid'] },
    run: async ({ path: p, rid }) => {
      const buf = fs.readFileSync(input(p, DOCX, 'Word (.docx) file'));
      const rels = unzip(buf, (n) => n === 'word/_rels/document.xml.rels')['word/_rels/document.xml.rels']?.toString('utf8');
      const target = mediaOf(rels, {})[String(rid)]?.target; if (!target) return JSON.stringify({ missing: true });
      const ext = /\.([a-z0-9]+)$/i.exec(target)?.[1]?.toLowerCase(), mime = MIME[ext || ''];
      if (!mime) return JSON.stringify({ unsupported: ext || 'unknown' });
      const data = unzip(buf, (n) => n === target)[target]; if (!data) return JSON.stringify({ missing: true });
      if (data.length > 4 * 1024 * 1024) return JSON.stringify({ tooBig: data.length });
      return JSON.stringify({ mime, data: data.toString('base64') });
    },
  },
  {
    name: 'doc_history', readOnly: true,
    description: 'For the Docs screen: whether the editor can undo or redo your own last edit, as JSON { canUndo, canRedo }.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => JSON.stringify(history.state(input(p, DOCX, 'Word (.docx) file'))),
  },
  {
    name: 'doc_step_back', destructive: true,
    description: 'For the Docs screen: undo your own last edit in the editor (typing, formatting, an insertion). It refuses if the file was changed by something else since. The Copilot\'s changes are undone with doc_undo.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => history.undo(input(p, DOCX, 'Word (.docx) file')),
  },
  {
    name: 'doc_step_forward', destructive: true,
    description: 'For the Docs screen: redo what doc_step_back undid, if nothing was edited since.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => history.redo(input(p, DOCX, 'Word (.docx) file')),
  },
  {
    name: 'doc_changes', readOnly: true,
    description: 'The Copilot\'s changes to this document that are neither undone nor kept yet, newest first, as JSON: for each, its id, when, what it said it did, and the paragraphs it changed, added or removed with their text before and after.',
    inputSchema: { type: 'object', properties: { path: prop }, required: ['path'] },
    run: async ({ path: p }) => {
      const { f, m } = open(p), out = [], all = changes.turns(f).filter((x) => x.files.some((y) => y.path === f)); // newest first
      for (const [k, t] of all.entries()) {
        if (t.source !== 'copilot' || t.kept) continue;
        if (out.length >= TURNS_SHOWN) break;
        let before = null, created = false;
        try { const b = changes.beforeOf(f, t.id, f); if (b) before = model(b); else created = true; } catch { continue; }
        // what the Copilot left is the file as it was just before the next change to it (yours, say), so what you did after is not counted as its work
        let after = m; if (k > 0) { try { const a = changes.beforeOf(f, all[k - 1].id, f); if (a) after = model(a); } catch { /* the current file will do */ } }
        const d = created ? [] : diff(before, after, SHOWN_CHANGES);
        out.push({ id: t.id, at: t.at, label: t.label, files: t.files.length, created, changes: [...d], more: d.more || 0 });
      }
      return JSON.stringify({ turns: out });
    },
  },
  {
    name: 'doc_undo', destructive: true,
    description: 'Undo one of the Copilot\'s changes (an id from doc_changes): the file goes back as it was before. It refuses if the file was changed after that, unless force is true.',
    inputSchema: { type: 'object', properties: { path: prop, change: { type: 'string', description: 'The id of the change.' }, force: { type: 'boolean' } }, required: ['path', 'change'] },
    run: async ({ path: p, change, force }) => { const f = resolveInside(p); const r = changes.undo(f, String(change), { force: force === true }); return `Undone: ${r.restored.map((x) => path.basename(x)).join(', ')} is back as it was.`; },
  },
  {
    name: 'doc_keep', destructive: true,
    description: 'Accept one of the Copilot\'s changes (an id from doc_changes): it stays, and can no longer be undone.',
    inputSchema: { type: 'object', properties: { path: prop, change: { type: 'string', description: 'The id of the change.' } }, required: ['path', 'change'] },
    run: async ({ path: p, change }) => { changes.keep(resolveInside(p), String(change)); return 'Kept.'; },
  },
  ...look,
];
