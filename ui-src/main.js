// The Docs screen: a Word document in Sqiril's window, plus the list of the Copilot's changes. It runs in a sandboxed frame and talks to this
// app's tools only, through src/sdk/screen.js. It never writes a file itself: your typing goes to doc_save_edits, the Copilot's changes to doc_apply.
import { connect } from '../src/sdk/screen.js';
import { ago, cleanName, dirOf, folders as foldersOf, select, sizeLabel } from './explorer.js';
import { setupRich } from './rich.js';

const $ = (id) => document.getElementById(id);
const el = (tag, props = {}, ...kids) => { const e = Object.assign(document.createElement(tag), props); for (const k of kids) e.append(k); return e; };
const POLL_MS = 2000, SAVE_MS = 900;

const state = { header: null, footer: null, hf: { header: null, footer: null }, sqiril: null, file: null, mtime: 0, paras: [], base: new Map(), dirty: new Map(), saving: false, turns: [], busy: false, lastTurns: -1, sideOpen: false };
let saveTimer, rich = null;

const say = (text, bad = false) => { const s = $('status'); s.textContent = text; s.className = bad ? 'status bad' : 'status'; };
const call = (tool, args) => state.sqiril.call(tool, args);
const callJson = (tool, args) => state.sqiril.callJson(tool, args);

// ---- the file list: a small explorer (search, folders, sort) over what the app was given ----------------------------------------------------------
const ICON = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5M9 13h6M9 17h4"/></svg>';
const ex = { files: [], more: false, q: '', dir: '', sort: 'recent' };

function paintList() {
  const box = $('files'), shown = select(ex.files, ex), groups = foldersOf(ex.files);
  $('tools').hidden = !ex.files.length;
  $('count').textContent = ex.files.length ? `${shown.length === ex.files.length ? shown.length : `${shown.length} of ${ex.files.length}`} file${ex.files.length === 1 ? '' : 's'}${ex.more ? ' (the newest)' : ''}` : '';
  $('folders').replaceChildren(...(groups.length > 1 ? [{ dir: '', label: 'All', count: ex.files.length }, ...groups] : []).map((g) => {
    const chip = el('button', { type: 'button', className: 'chip' }, g.label, el('i', { textContent: String(g.count) }));
    chip.title = g.dir || 'Every folder'; chip.setAttribute('aria-pressed', String(ex.dir === g.dir));
    chip.onclick = () => { ex.dir = g.dir; paintList(); }; return chip;
  }));
  if (!ex.files.length) { box.replaceChildren(el('p', { className: 'muted empty', textContent: 'No Word files (.docx) in the folders you chose for this app. Add a folder on the Apps page.' })); return; }
  if (!shown.length) { box.replaceChildren(el('p', { className: 'muted empty', textContent: ex.q.trim() ? `No document matches "${ex.q.trim()}".` : 'No document in this folder.' })); return; }
  box.replaceChildren(...shown.map((f) => {
    const b = el('button', { type: 'button', className: 'file' });
    const ico = el('span', { className: 'ico' }); ico.innerHTML = ICON;
    const where = foldersOf([f])[0].label;
    b.append(ico, el('span', { className: 'txt' }, el('b', { textContent: cleanName(f) }), el('span', { className: 'muted', textContent: `${where} · ${ago(f.modified)} · ${sizeLabel(f.size)}` })));
    b.title = f.path; b.onclick = () => openFile(f.path, cleanName(f)); return b;
  }));
}

async function showList() {
  state.file = null; stopWatching();
  $('book').hidden = true; $('side').hidden = true; $('changesBtn').hidden = true; rich?.show(false); $('picker').hidden = false; $('title').textContent = 'Docs'; say(''); $('back').hidden = true; $('cut').hidden = true;
  $('files').replaceChildren(el('p', { className: 'muted empty', textContent: 'Looking for Word files…' }));
  try {
    const { files, more } = await callJson('docs_list', {});
    ex.files = files; ex.more = more;
    if (ex.dir && !files.some((f) => dirOf(f.path) === ex.dir)) ex.dir = '';
    paintList(); $('search').focus();
  } catch (e) { $('files').replaceChildren(el('p', { className: 'bad empty', textContent: String(e.message || e) })); }
}

// ---- the document -----------------------------------------------------------------------------------------------------------------------------
const kindClass = (p) => `para ${p.k}${p.lvl ? ` l${Math.min(p.lvl, 2)}` : ''}`;

// ---- how the document looks: the formatting the file carries (fonts, sizes, colours, alignment, spacing, borders), drawn as inline styles ---------------------------
const FONT = (n) => `"${n}", ${/calibri/i.test(n) ? 'Carlito, ' : ''}${/times|georgia|cambria|garamond|palatino|book|serif/i.test(n) && !/sans/i.test(n) ? 'serif' : /courier|mono|consolas/i.test(n) ? 'monospace' : 'sans-serif'}`;
function runStyle(f = {}) {
  const css = [];
  if (f.ff) css.push(`font-family:${FONT(f.ff)}`); if (f.sz) css.push(`font-size:${f.sz}pt`); if (f.c) css.push(`color:${f.c}`);
  css.push(`font-weight:${f.b ? 700 : 400}`); if (f.i) css.push('font-style:italic');
  const deco = [f.u && 'underline', f.st && 'line-through'].filter(Boolean).join(' '); if (deco) css.push(`text-decoration:${deco}`);
  if (f.caps) css.push('text-transform:uppercase'); if (f.sc) css.push('font-variant:small-caps');
  if (f.sup) css.push('vertical-align:super;font-size:smaller'); if (f.sub) css.push('vertical-align:sub;font-size:smaller'); if (f.hl) css.push(`background:${f.hl}`);
  return css.join(';');
}
function paraStyle(fm, empty) {
  const css = [`margin-top:${fm.sb ?? 0}pt`, `margin-bottom:${fm.sa ?? 0}pt`];
  if (fm.al) css.push(`text-align:${fm.al}`);
  if (fm.ln) css.push(`line-height:${typeof fm.ln === 'number' ? Math.round(fm.ln * 1.15 * 1000) / 1000 : `${fm.ln.pt}pt`}`);
  if (fm.il) css.push(`margin-left:${fm.il}pt`); if (fm.ir) css.push(`margin-right:${fm.ir}pt`); if (fm.fl) css.push(`text-indent:${fm.fl}pt`);
  for (const [k, side] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']]) { const b = fm.bd?.[k]; if (b) css.push(`border-${side}:${b.w}pt solid ${b.c}`, `padding-${side}:${b.s}pt`); }
  if (fm.bg) css.push(`background:${fm.bg}`);
  if (empty && fm.mk) css.push(`font-size:${fm.mk}pt`);
  return css.join(';');
}

// ---- pictures: fetched one at a time from the app's tool and kept while the file is open (the key says when a picture's bytes changed) ----------------------
const picCache = new Map();
function loadPic(path, pic) {
  const key = `${path}|${pic.rid}|${pic.key}`;
  if (!picCache.has(key)) {
    if (picCache.size > 40) picCache.delete(picCache.keys().next().value);
    picCache.set(key, callJson('doc_media', { path, rid: pic.rid }).then((m) => (m.data ? `data:${m.mime};base64,${m.data}` : null), () => null));
  }
  return picCache.get(key);
}
function picEl(path, pic, k) {
  const im = el('img', { className: 'pic', alt: pic.alt || 'Picture', draggable: false }); im.dataset.k = String(k);
  im.style.cssText = `width:${pic.w}pt;max-width:100%;height:auto;aspect-ratio:${pic.w}/${pic.h}`;
  loadPic(path, pic).then((src) => { if (src) im.src = src; else im.classList.add('missing'); });
  return im;
}

/** The page's header or footer: its text, editable when it is only text (one with a table or picture is left to Word). {page} stands for the page number. */
function hfEl(kind, h) {
  const d = el('div', { className: `hf ${kind}` }); d.dataset.kind = kind;
  d.dataset.hint = kind === 'header' ? 'Header: click to add text' : 'Footer: click to add text ({page} is the page number)';
  d.textContent = h?.text ?? ''; if (!d.textContent) d.classList.add('empty');
  if (h?.al && h.al !== 'left') d.style.textAlign = h.al;
  if (h && !h.simple) { d.contentEditable = 'false'; d.title = 'This has a picture or a table in it: change it in Word.'; } else d.contentEditable = 'plaintext-only';
  d.spellcheck = true;
  return d;
}

function paragraphEl(p, marked) {
  const d = el('div', { className: `${kindClass(p)}${marked.has(p.i) ? ' hl' : ''}${p.text ? '' : ' empty'}` });
  d.dataset.i = String(p.i); d.dataset.hint = p.img ? 'Picture' : 'Type here';
  if (p.fmt) { d.style.cssText = paraStyle(p.fmt, !p.text); for (const r of p.runs) d.append(el(r.lk ? 'a' : 'span', { textContent: r.text, style: runStyle(r.f), ...(r.lk ? { className: 'lnk', title: r.lk } : {}) })); }
  else for (const r of p.runs) { let n = document.createTextNode(r.text); if (r.u) n = el('u', {}, n); if (r.i) n = el('i', {}, n); if (r.b) n = el('b', {}, n); d.append(n); }
  if (p.lbl !== undefined) { d.dataset.lbl = p.lbl; d.style.setProperty('--lh', `${p.fmt?.lh || 18}pt`); }
  if (p.pb) { d.classList.add('pb'); d.dataset.hint = 'Page break'; }
  if (p.pics?.length) { d.classList.add('hasPic'); d.prepend(...p.pics.map((pic, k) => picEl(state.file.path, pic, k))); }
  if (p.img && !p.text) { if (!p.pics?.length) d.textContent = '[Picture]'; d.classList.add('img'); d.contentEditable = 'false'; d.classList.remove('empty'); }
  else if (p.pb && !p.text) { d.contentEditable = 'false'; d.classList.remove('empty'); }
  else d.contentEditable = 'plaintext-only';
  d.spellcheck = true;
  return d;
}

/** The document as HTML: paragraphs in order, with the ones of a table put into its rows and columns. */
function renderDoc(load, marked) {
  const page = $('page'), nodes = [];
  for (let k = 0; k < load.paragraphs.length; ) {
    const p = load.paragraphs[k];
    if (!p.tbl) { nodes.push(paragraphEl(p, marked)); k++; continue; }
    const id = p.tbl.id, cells = new Map();
    for (; k < load.paragraphs.length && load.paragraphs[k].tbl?.id === id; k++) {
      const q = load.paragraphs[k]; const key = `${q.tbl.row}:${q.tbl.col}`;
      if (!cells.has(key)) cells.set(key, { row: q.tbl.row, col: q.tbl.col, items: [] });
      cells.get(key).items.push(paragraphEl(q, marked));
    }
    const rows = new Map();
    for (const c of cells.values()) { if (!rows.has(c.row)) rows.set(c.row, []); rows.get(c.row).push(c); }
    const table = el('table', { className: 'docTable' });
    for (const [, cs] of [...rows.entries()].sort((a, b) => a[0] - b[0])) table.append(el('tr', {}, ...cs.sort((a, b) => a.col - b.col).map((c) => el('td', {}, ...c.items))));
    nodes.push(table);
  }
  page.classList.toggle('fmt', !!load.page);
  if (load.page) { const px = (pt) => `${pt * 96 / 72}px`; page.style.width = px(load.page.w); page.style.minHeight = px(load.page.h); page.style.padding = `${px(load.page.mt)} ${px(load.page.mr)} ${px(load.page.mb)} ${px(load.page.ml)}`; page.dataset.w = String(load.page.w * 96 / 72); }
  else { for (const k of ['width', 'minHeight', 'padding', 'zoom']) page.style[k] = ''; delete page.dataset.w; }
  page.replaceChildren(hfEl('header', load.header), ...nodes, hfEl('footer', load.footer)); fitPage();
  $('cut').textContent = load.cut ? 'This document is long: only its first part is shown here. What you type is still saved paragraph by paragraph.' : '';
  $('cut').hidden = !load.cut;
}

/** A page wider than the window is shrunk to fit it, as a page of a letter is on a phone; the text stays the same size relative to it. */
function fitPage() {
  const page = $('page'), w = Number(page.dataset.w); if (!w) return;
  page.style.zoom = String(Math.min(1, Math.max(0.4, ($('book').clientWidth - 32) / w)));
}
const paraEl = (i) => $('page').querySelector(`.para[data-i="${i}"]`);
const textOf = (e) => e.textContent;

/** Where the caret is in a paragraph, as a number of characters, or null. */
function caret(e) {
  const sel = getSelection();
  if (!sel.rangeCount || !e.contains(sel.anchorNode)) return null;
  const r = sel.getRangeAt(0), pre = document.createRange(); pre.selectNodeContents(e); pre.setEnd(r.startContainer, r.startOffset);
  const start = pre.toString().length; pre.setEnd(r.endContainer, r.endOffset);
  return { start, end: pre.toString().length };
}
function focusAt(i, offset = 0) {
  const e = paraEl(i); if (!e) return;
  e.focus({ preventScroll: false });
  const w = document.createTreeWalker(e, NodeFilter.SHOW_TEXT); let left = offset, node = w.nextNode(), last = null;
  while (node) { last = node; if (left <= node.length) break; left -= node.length; node = w.nextNode(); }
  const r = document.createRange();
  if (node || last) { r.setStart(node || last, node ? left : last.length); } else r.setStart(e, 0);
  r.collapse(true); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
}

async function loadFile(path, { keepPlace = true } = {}) {
  const load = await callJson('doc_load', { path });
  const { turns } = await callJson('doc_changes', { path });
  const book = $('book'), top = book.scrollTop, active = keepPlace ? document.activeElement?.closest?.('.para') : null;
  const at = active ? { i: Number(active.dataset.i), offset: caret(active)?.start ?? 0 } : null;
  state.turns = turns; state.mtime = load.mtimeMs; state.file = { path: load.path, name: load.name }; state.paras = load.paragraphs; state.header = load.header ?? null; state.footer = load.footer ?? null; state.hf = { header: null, footer: null }; state.page = load.page ?? null;
  state.base = new Map(load.paragraphs.map((p) => [p.i, p.text])); state.dirty.clear();
  const marked = new Set(turns.flatMap((t) => t.changes.filter((c) => c.type !== 'removed').map((c) => c.i)));
  renderDoc(load, marked); rich?.mark(); rich?.refresh();
  book.scrollTop = top;
  if (at && paraEl(at.i)) focusAt(at.i, at.offset);
  renderChanges(); refreshHistory();
}

async function openFile(path, shownName) {
  $('picker').hidden = true; $('book').hidden = false; say('Opening…'); $('back').hidden = false; state.lastTurns = -1; state.sideOpen = false;
  try { await loadFile(path, { keepPlace: false }); $('title').textContent = shownName || state.file.name; rich?.show(true); say('Saved'); startWatching(); }
  catch (e) { say(String(e.message || e), true); showList(); }
}

// ---- your edits: typed in a paragraph, saved a moment after you stop ---------------------------------------------------------------------------
const hfPending = () => state.hf.header !== null || state.hf.footer !== null;
function onHf(h) {
  const kind = h.dataset.kind, text = h.textContent.replace(/\n+$/, ''), saved = state[kind]?.text ?? '';
  h.classList.toggle('empty', !text); state.hf[kind] = text === saved ? null : text;
  const busy = hfPending() || state.dirty.size; say(busy ? 'Editing…' : 'Saved'); clearTimeout(saveTimer); if (busy) saveTimer = setTimeout(save, SAVE_MS);
}
function onInput(e) {
  const h = e.target.closest?.('.hf'); if (h) { onHf(h); return; }
  const d = e.target.closest?.('.para'); if (!d) return;
  const i = Number(d.dataset.i), text = textOf(d), base = state.base.get(i) ?? '';
  d.classList.toggle('empty', !text); d.classList.remove('hl');
  if (text === base) state.dirty.delete(i); else state.dirty.set(i, { op: 'set', paragraph: i, text, expect: base });
  say(state.dirty.size ? 'Editing…' : 'Saved'); clearTimeout(saveTimer); if (state.dirty.size) saveTimer = setTimeout(save, SAVE_MS);
}

/** Send edits (your typing waiting to be saved, plus any structure change like a new paragraph) and show the file as it is after. */
async function send(extra = [], { reload = false } = {}) {
  const pending = [...state.dirty.values()].filter((d) => !extra.some((x) => x.paragraph === d.paragraph && x.op === 'set'));
  const hfOps = ['header', 'footer'].filter((k) => state.hf[k] !== null && !extra.some((x) => x.op === k)).map((k) => ({ op: k, text: state.hf[k] }));
  const edits = [...pending, ...extra, ...hfOps];
  if (!edits.length) return true;
  state.saving = true; say('Saving…');
  try {
    for (let i = 0; i < edits.length; i += 300) await call('doc_save_edits', { path: state.file.path, edits: edits.slice(i, i + 300) });
    for (const d of pending) { state.base.set(d.paragraph, d.text); if (state.dirty.get(d.paragraph)?.text === d.text) state.dirty.delete(d.paragraph); }
    for (const o of hfOps) { state[o.op] = { al: 'left', ...(state[o.op] || {}), exists: true, simple: true, text: o.text }; if (state.hf[o.op] === o.text) state.hf[o.op] = null; }
    state.mtime = (await callJson('doc_version', { path: state.file.path })).mtimeMs;
    say('Saved'); if (!reload) refreshHistory();
    if (reload) await loadFile(state.file.path);
    return true;
  } catch (e) {
    const text = String(e.message || e);
    say(/changed since/.test(text) ? 'The document changed under you: showing it as it is now.' : `Not saved: ${text}`, true);
    if (/changed since/.test(text)) { state.dirty.clear(); try { await loadFile(state.file.path); } catch { /* shown above */ } }
    return false;
  } finally { state.saving = false; if (state.dirty.size || hfPending()) { clearTimeout(saveTimer); saveTimer = setTimeout(save, 3000); } }
}
const save = () => (state.saving || !state.file || !(state.dirty.size || hfPending()) ? undefined : send());

/** Enter splits the paragraph at the caret (the second half becomes a new paragraph like it); Backspace at the start joins it to the one before. */
async function onKey(e) {
  const d = e.target.closest?.('.para'); if (!d || e.isComposing || state.saving || state.busy) return;
  const i = Number(d.dataset.i), p = state.paras.find((x) => x.i === i);
  if (!p) return;
  if (e.key === 'Enter' && !e.shiftKey && !e.ctrlKey && !e.metaKey) {
    e.preventDefault();
    if (p.tbl) return; // a table cell keeps its paragraph; Shift+Enter makes a new line in it
    const text = textOf(d), c = caret(d) || { start: text.length, end: text.length };
    if (p.k === 'li' && !text) { await send([{ op: 'style', paragraph: i, style: 'normal' }], { reload: true }); focusAt(i, 0); return; } // Enter on an empty list item ends the list
    const before = text.slice(0, c.start), after = text.slice(c.end);
    const extra = []; if (before !== text) extra.push({ op: 'set', paragraph: i, text: before, expect: state.base.get(i) ?? '' });
    extra.push({ op: 'insert', after: i, text: after });
    state.busy = true; try { if (await send(extra, { reload: true })) focusAt(i + 1, 0); } finally { state.busy = false; }
  } else if (e.key === 'Backspace' && i > 0) {
    const c = caret(d), prev = state.paras.find((x) => x.i === i - 1), pe = paraEl(i - 1);
    if (!c || c.start !== 0 || c.end !== 0 || !prev || !pe || p.tbl || prev.tbl || (prev.img && !prev.text)) return;
    e.preventDefault();
    const joined = textOf(pe), text = textOf(d);
    state.dirty.delete(i - 1); state.dirty.delete(i);
    state.busy = true;
    try { if (await send([{ op: 'set', paragraph: i - 1, text: joined + text, expect: state.base.get(i - 1) ?? '' }, { op: 'delete', paragraph: i }], { reload: true })) focusAt(i - 1, joined.length); } finally { state.busy = false; }
  }
}

function onFocus(e) { if (e.target.closest?.('.para')) rich?.refresh(); }

// ---- the Copilot's changes: noticed by looking at the file's time every few seconds ------------------------------------------------------------
let poll;
const stopWatching = () => { clearInterval(poll); poll = null; };
function startWatching() {
  stopWatching();
  poll = setInterval(async () => {
    if (document.hidden || !state.file || state.saving || state.dirty.size || hfPending() || state.busy) return;
    try {
      const v = await callJson('doc_version', { path: state.file.path });
      if (v.mtimeMs === state.mtime) return;
      state.busy = true; say('The Copilot changed this file…');
      await loadFile(state.file.path); say('Updated');
    } catch (e) { say(String(e.message || e), true); } finally { state.busy = false; }
  }, POLL_MS);
}

// ---- undo and redo of your own edits (the Copilot's changes have their own Keep and Undo) ---------------------------------------------------------
async function refreshHistory() {
  if (!state.file) return;
  try { rich?.history(await callJson('doc_history', { path: state.file.path })); } catch { /* the buttons stay as they were */ }
}
async function step(tool) {
  if (state.busy || state.saving || !state.file) return;
  clearTimeout(saveTimer);
  try {
    if ((state.dirty.size || hfPending()) && !(await send())) return;
    state.busy = true; await call(tool, { path: state.file.path }); await loadFile(state.file.path); say(tool === 'doc_step_back' ? 'Undone' : 'Redone');
  } catch (e) { say(String(e.message || e), true); refreshHistory(); } finally { state.busy = false; }
}

/** The Copilot's changes panel is out of the way until there is something to decide, and the button in the bar opens and closes it. */
function syncSide() {
  const n = state.turns.length;
  $('side').hidden = !(state.file && state.sideOpen);
  const b = $('changesBtn'); b.hidden = !state.file; b.textContent = n ? `Copilot changes · ${n}` : 'Copilot changes'; b.setAttribute('aria-expanded', String(!$('side').hidden));
}
const short = (s, n = 140) => (s.length > n ? `${s.slice(0, n)}…` : s) || '(empty)';

function renderChanges() {
  if (state.turns.length !== state.lastTurns) { state.sideOpen = state.turns.length > 0; state.lastTurns = state.turns.length; }
  syncSide();
  const box = $('changes');
  if (!state.turns.length) { box.replaceChildren(el('p', { className: 'muted', textContent: 'No changes from the Copilot waiting for you. When it changes this document they appear here, marked in the text, and you keep or undo each one.' })); return; }
  box.replaceChildren(...state.turns.map((t) => {
    const card = el('section', { className: 'turn' }), n = t.changes.length + t.more;
    card.append(el('h3', { textContent: t.label || 'A change by the Copilot' }), el('p', { className: 'muted', textContent: `${new Date(t.at).toLocaleTimeString()} · ${n} ${n === 1 ? 'paragraph' : 'paragraphs'}` }));
    const ul = el('ul');
    for (const c of t.changes.slice(0, 8)) {
      if (c.type === 'changed' && c.format) ul.append(el('li', {}, el('span', { textContent: short(c.after, 80) }), el('i', { className: 'muted', textContent: ' · formatting changed' })));
      else if (c.type === 'changed') ul.append(el('li', {}, el('span', { className: 'was', textContent: short(c.before, 80) }), ' → ', el('span', { textContent: short(c.after, 80) })));
      else if (c.type === 'added') ul.append(el('li', { className: 'add' }, el('b', { textContent: 'Added ' }), short(c.after)));
      else ul.append(el('li', { className: 'rem' }, el('b', { textContent: 'Removed ' }), short(c.before)));
    }
    if (t.changes.length > 8 || t.more) ul.append(el('li', { className: 'muted', textContent: `and ${t.changes.length - 8 + t.more} more` }));
    const msg = el('p', { className: 'bad' }); msg.hidden = true;
    const act = async (tool, force) => {
      state.busy = true; msg.hidden = true;
      try { await call(tool, { path: state.file.path, change: t.id, ...(force ? { force: true } : {}) }); await loadFile(state.file.path); say(tool === 'doc_keep' ? 'Kept' : 'Undone'); }
      catch (e) {
        const text = String(e.message || e); msg.hidden = false;
        if (/changed after/.test(text)) { msg.textContent = 'You changed the file after this, so undoing it would lose those edits.'; const b = el('button', { type: 'button', textContent: 'Undo anyway' }); b.onclick = () => act('doc_undo', true); msg.append(' ', b); } else msg.textContent = text;
      } finally { state.busy = false; }
    };
    const keep = el('button', { type: 'button', textContent: 'Keep' }), undo = el('button', { type: 'button', className: 'quiet', textContent: 'Undo' });
    keep.onclick = () => act('doc_keep'); undo.onclick = () => act('doc_undo');
    card.append(ul, el('div', { className: 'row' }, keep, undo), msg); return card;
  }));
}

// ---- start ---------------------------------------------------------------------------------------------------------------------------------
async function main() {
  try { state.sqiril = await connect(); } catch (e) { document.body.textContent = String(e.message || e); return; }
  document.documentElement.classList.toggle('dark', state.sqiril.dark);
  const page = $('page');
  page.addEventListener('input', onInput); page.addEventListener('keydown', onKey); page.addEventListener('focusin', onFocus);
  rich = setupRich({ state, $, el, send, say, paraEl, focusAt, step });
  window.addEventListener('resize', fitPage);
  $('back').onclick = async () => { clearTimeout(saveTimer); await save(); showList(); };
  $('changesBtn').onclick = () => { state.sideOpen = !state.sideOpen; syncSide(); };
  $('search').oninput = (e) => { ex.q = e.target.value; paintList(); };
  $('search').onkeydown = (e) => { if (e.key === 'Enter') { const first = select(ex.files, ex)[0]; if (first) openFile(first.path, cleanName(first)); } else if (e.key === 'Escape' && ex.q) { ex.q = ''; e.target.value = ''; paintList(); } };
  $('sort').onchange = (e) => { ex.sort = e.target.value; paintList(); };
  window.addEventListener('beforeunload', () => { if (state.dirty.size || hfPending()) save(); });
  if (new URLSearchParams(location.search).has('test')) window.__docs = { state, save, loadFile, openFile, focusAt, get rich() { return rich; } };
  // Opened from Sqiril's Files page with a file: open that one straight away; otherwise show the list.
  if (state.sqiril.file) { await openFile(state.sqiril.file.path, state.sqiril.file.name); return; }
  showList();
}
main();
