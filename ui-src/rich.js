// What turns the Docs screen from a text box into an editor: the formatting bar, the paragraphs you select together, the table tools, find and replace
// and the word count. Nothing here writes a file. A button works out what the selection is (which paragraph, which characters), asks the app's tools
// for the change as an edit ({ op: 'format' ... }) and shows the file again as it is after: so what you see is always what is saved.
import { buildBar, covers, stepSize, uniform, wordAt } from './richbar.js';

const STYLE_OF = { title: 'title', h1: 'heading1', h2: 'heading2', h3: 'heading3', h4: 'heading4' };

export function setupRich(app) {
  const { state, $, el, send, say, paraEl, focusAt, step } = app;
  const page = $('page');
  const multi = { a: -1, b: -1 };
  let last = null, findOn = false, find = { matches: [], at: -1 }, frame = 0, dragFrom = -1;

  const para = (i) => state.paras.find((p) => p.i === i);
  const text = (i) => paraEl(i)?.textContent ?? para(i)?.text ?? '';
  const paraOf = (node) => (node?.nodeType === 1 ? node : node?.parentElement)?.closest?.('.para');
  const offsetIn = (d, node, off) => { const r = document.createRange(); r.selectNodeContents(d); r.setEnd(node, off); return r.toString().length; };
  /** [node, offset] for a character position in a paragraph. */
  function where(d, off) {
    const w = document.createTreeWalker(d, NodeFilter.SHOW_TEXT); let left = off, n = w.nextNode(), prev = null;
    while (n) { prev = n; if (left <= n.length) return [n, left]; left -= n.length; n = w.nextNode(); }
    return prev ? [prev, prev.length] : [d, 0];
  }
  function select(i, from, to) {
    const d = paraEl(i); if (!d || d.contentEditable === 'false') return;
    d.focus({ preventScroll: true }); const r = document.createRange(), [a, ao] = where(d, from), [b, bo] = where(d, to ?? from);
    r.setStart(a, ao); r.setEnd(b, bo); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
  }

  /* ---- what is selected ---- */
  function current() {
    const sel = getSelection(); let at = null;
    if (sel.rangeCount && page.contains(sel.anchorNode)) {
      const r = sel.getRangeAt(0), d = paraOf(r.startContainer);
      if (d && d.contains(r.endContainer)) at = { i: Number(d.dataset.i), from: offsetIn(d, r.startContainer, r.startOffset), to: offsetIn(d, r.endContainer, r.endOffset) };
    }
    if (at) last = at;
    return at || (last && para(last.i) ? last : null);
  }
  const indexes = () => (multi.a >= 0 ? Array.from({ length: multi.b - multi.a + 1 }, (_, k) => multi.a + k) : current() ? [current().i] : []);
  /** The characters a text change applies to: every selected paragraph whole, the selection, or the word the caret is in; null when there is nothing to apply it to. */
  function targets() {
    if (multi.a >= 0) return indexes().map((i) => ({ i, whole: true }));
    const c = current(); if (!c) return null;
    if (c.to > c.from) return [c];
    const t = text(c.i); if (!t) return [{ i: c.i, whole: true }];
    const w = wordAt(t, c.from); return w ? [{ i: c.i, from: w[0], to: w[1] }] : null;
  }
  const range = (t) => (t.whole ? [undefined, undefined] : [t.from, t.to]);
  const hint = () => say('Select some text first.', true);

  /* ---- making a change ---- */
  async function run(ops, { keep, then } = {}) {
    if (!ops.length || state.busy || state.saving || !state.file) return;
    state.busy = true;
    try {
      if (await send(ops, { reload: true })) { restore(keep); then?.(); }
    } finally { state.busy = false; refresh(); }
  }
  function restore(keep) {
    if (multi.a >= 0) { mark(); return; }
    if (keep) select(keep.i, keep.from, keep.to);
  }
  const keepOf = (ts) => (ts.length === 1 && !ts[0].whole ? ts[0] : ts.length === 1 ? { i: ts[0].i, from: current()?.from ?? 0, to: current()?.to ?? 0 } : null);

  function format(set) {
    const ts = targets(); if (!ts) return hint();
    run(ts.map((t) => ({ op: 'format', paragraph: t.i, ...(t.whole ? {} : { from: t.from, to: t.to }), set })), { keep: keepOf(ts) });
  }
  function toggle(key) {
    const ts = targets(); if (!ts) return hint();
    const on = ts.flatMap((t) => covers(para(t.i)?.runs || [], ...range(t), (f) => !!f[key]));
    format({ [key]: on.length ? !on.every(Boolean) : true });
  }
  const paragraphs = (ops) => { const is = indexes(); if (!is.length) return hint(); run(is.flatMap((i) => ops(i)), { keep: multi.a >= 0 ? null : current() }); };
  const layout = (set) => paragraphs((i) => [{ op: 'paragraph', paragraph: i, set }]);
  const indent = (dir) => paragraphs((i) => [{ op: 'paragraph', paragraph: i, indent: dir }]);
  const list = (type) => { const is = indexes(); const all = is.length && is.every((i) => para(i)?.ls === type); paragraphs((i) => [{ op: 'list', paragraph: i, type: all ? 'none' : type }]); };
  const style = (value) => paragraphs((i) => [{ op: 'style', paragraph: i, style: value }]);
  const clear = () => { const ts = targets(); if (!ts) return hint(); run(ts.map((t) => ({ op: 'format', paragraph: t.i, ...(t.whole ? {} : { from: t.from, to: t.to }), clear: true })), { keep: keepOf(ts) }); };
  const size = (dir) => {
    const ts = targets(); if (!ts) return hint();
    const cur = uniform(ts.flatMap((t) => covers(para(t.i)?.runs || [], ...range(t), (f) => f.sz))) ?? 11; format({ sz: stepSize(cur, dir) });
  };

  /** Where a new block (table, picture, line, page break) goes: after the paragraph the caret is in (or the one given), or after the table it is in. */
  function placement(at = current()?.i) {
    if (at === undefined) { const n = state.paras.findLast((q) => !q.tbl); if (!n) { say('Click where it should go first.', true); return null; } return { after: n.i }; }
    const p = para(at); if (!p?.tbl) return { after: at };
    const next = state.paras.find((q) => q.i > at && q.tbl?.id !== p.tbl.id);
    if (!next) { say('There is no paragraph under this table to put it after: click in another paragraph first.', true); return null; }
    return { before: next.i };
  }
  const insert = (op, extra = {}) => { const at = placement(); if (at) { clearMulti(); run([{ op, ...at, ...extra }]); } };

  function link() {
    const ts = targets(); if (!ts) return hint();
    const first = ts[0], runs = para(first.i)?.runs || [];
    let at = 0, url = '';
    for (const r of runs) { const end = at + r.text.length; if (r.lk && (first.whole || (end > first.from && at < first.to))) { url = r.lk; break; } at = end; }
    bar.popover(document.querySelector('[data-key="link"]'), (p) => {
      const input = el('input', { type: 'url', placeholder: 'https://…', value: url, className: 'urlbox' }); input.setAttribute('aria-label', 'Link address');
      const apply = () => { let v = input.value.trim(); if (!v) return; if (!/^(https?:|mailto:)/i.test(v)) v = /@/.test(v) && !/\s/.test(v) ? `mailto:${v}` : `https://${v}`; bar.close(); run(ts.map((t) => ({ op: 'link', paragraph: t.i, ...(t.whole ? {} : { from: t.from, to: t.to }), url: v })), { keep: keepOf(ts) }); };
      const go = el('button', { type: 'button', className: 'wide', textContent: 'Apply' }); go.onclick = apply;
      input.onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); apply(); } };
      p.append(input, go);
      if (url) { const rm = el('button', { type: 'button', className: 'wide', textContent: 'Remove link' }); rm.onclick = () => { bar.close(); run(ts.map((t) => ({ op: 'link', paragraph: t.i, ...(t.whole ? {} : { from: t.from, to: t.to }), url: '' })), { keep: keepOf(ts) }); }; p.append(rm); }
    });
  }

  function script(kind) {
    const ts = targets(); if (!ts) return hint();
    const on = ts.flatMap((t) => covers(para(t.i)?.runs || [], ...range(t), (f) => !!f[kind]));
    format({ va: on.length && on.every(Boolean) ? null : kind });
  }
  /** A comment on the selected words: asks for its text, then leaves it beside the text. */
  function comment() {
    const c = current(); if (!c || multi.a >= 0) { say('Select the words the comment is about.', true); return; }
    const t = text(c.i); const from = c.from, to = c.to > c.from ? c.to : (wordAt(t, c.from)?.[1] ?? 0), start = c.to > c.from ? c.from : (wordAt(t, c.from)?.[0] ?? 0);
    if (!(to > start)) { say('Select the words the comment is about.', true); return; }
    bar.popover(document.querySelector('[data-key="insert"]'), (p) => {
      const box = el('textarea', { placeholder: 'Write a comment', className: 'urlbox', rows: 3 }); box.setAttribute('aria-label', 'Comment');
      const go = el('button', { type: 'button', className: 'wide', textContent: 'Comment' });
      const apply = () => { const v = box.value.trim(); if (!v) return; bar.close(); run([{ op: 'comment', paragraph: c.i, from: start, to, text: v, author: 'You' }], { then: () => app.showComments?.() }); };
      go.onclick = apply; box.onkeydown = (e) => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); apply(); } };
      p.append(box, go); setTimeout(() => box.focus(), 0);
    });
  }
  /** A footnote at the caret (or the end of the selection): the note's text is typed in the list under the page. */
  function footnote() {
    const c = current(); if (!c || multi.a >= 0) { say('Click where the footnote mark should go first.', true); return; }
    run([{ op: 'footnote', paragraph: c.i, at: c.to, text: '' }], { then: () => setTimeout(() => { const f = [...page.querySelectorAll('.fnotes .ft')].pop(); f?.focus(); }, 30) });
  }
  /** A symbol or the date typed at the caret. */
  function type(chars) {
    const c = current(); if (!c || multi.a >= 0) { say('Click where it should go first.', true); return; }
    select(c.i, c.from, c.to); document.execCommand('insertText', false, chars);
  }
  /** Page size, orientation and margins, from a small form. */
  function pageSetup() {
    bar.popover(document.querySelector('[data-key="insert"]'), (p) => {
      const sel = (label, opts, v) => { const w = el('label', { className: 'pf' }, el('span', { textContent: label })), x = el('select'); for (const [val, t] of opts) x.append(new Option(t, val)); x.value = v; w.append(x); p.append(w); return x; };
      const pg = state.page || { w: 612, h: 792, ml: 72 }, land = pg.w > pg.h, short = Math.min(pg.w, pg.h), long = Math.max(pg.w, pg.h);
      const near = (a, b) => Math.abs(a - b) < 3, sz = near(short, 595.3) ? 'a4' : near(short, 419.55) ? 'a5' : near(long, 1008) ? 'legal' : 'letter';
      const size = sel('Paper', [['letter', 'Letter'], ['a4', 'A4'], ['legal', 'Legal'], ['a5', 'A5']], sz), ori = sel('Orientation', [['portrait', 'Portrait'], ['landscape', 'Landscape']], land ? 'landscape' : 'portrait');
      const mar = sel('Margins', [['narrow', 'Narrow (0.5 in)'], ['normal', 'Normal (1 in)'], ['wide', 'Wide (1.5 in)']], pg.ml <= 40 ? 'narrow' : pg.ml >= 100 ? 'wide' : 'normal');
      const go = el('button', { type: 'button', className: 'wide', textContent: 'Apply' }); go.onclick = () => { bar.close(); run([{ op: 'page', size: size.value, orientation: ori.value, margins: mar.value }]); };
      p.append(go);
    });
  }
  function pageNumber(al) {
    const f = state.footer || { text: '' };
    if (/\{page\}/.test(f.text)) { say('The footer already has a page number.'); return; }
    run([{ op: 'footer', text: f.text ? `${f.text}  ·  {page}` : '{page}', al }]);
  }

  /* ---- pictures: add (a button, paste or drop), select, resize, delete ---- */
  const pic = { i: -1, k: 0 }, MAXB = 3.4 * 1024 * 1024, KEEP_PX = 1600;
  const pbar = el('div', { className: 'tbar', hidden: true });
  const textPt = () => (state.page ? state.page.w - state.page.ml - state.page.mr : 468);
  const picInfo = () => para(pic.i)?.pics?.[pic.k];
  function markPic() {
    for (const im of page.querySelectorAll('img.pic')) im.classList.toggle('on', pic.i >= 0 && Number(im.closest('.para')?.dataset.i) === pic.i && Number(im.dataset.k) === pic.k);
    pbar.hidden = pic.i < 0 || !picInfo();
  }
  function selectPic(i, k) { pic.i = i; pic.k = k; clearMulti(); markPic(); }
  function clearPic() { if (pic.i < 0) return; pic.i = -1; markPic(); }
  const resizePic = (width) => { if (pic.i < 0) return; const keep = { i: pic.i, k: pic.k }; return run([{ op: 'imagesize', paragraph: keep.i, index: keep.k, width: Math.round(width * 10) / 10 }], { then: () => selectPic(keep.i, keep.k) }); };
  function deletePic() {
    if (pic.i < 0) return; const i = pic.i, k = pic.k, p = para(i);
    pic.i = -1;
    // a paragraph that holds only this picture goes with it; one with text or other pictures keeps them
    return run([p?.text || (p?.pics?.length || 0) > 1 ? { op: 'imagedelete', paragraph: i, index: k } : { op: 'delete', paragraph: i, picture: true }]);
  }
  function altText(anchor) {
    if (pic.i < 0) return; const keep = { i: pic.i, k: pic.k };
    bar.popover(anchor, (p) => {
      const input = el('input', { type: 'text', placeholder: 'Describe the picture for people who cannot see it', value: picInfo()?.alt || '', className: 'urlbox' }); input.setAttribute('aria-label', 'Picture description');
      const apply = () => { bar.close(); run([{ op: 'imagealt', paragraph: keep.i, index: keep.k, alt: input.value.trim() }], { then: () => selectPic(keep.i, keep.k) }); };
      const go = el('button', { type: 'button', className: 'wide', textContent: 'Save description' }); go.onclick = apply;
      input.onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); apply(); } };
      p.append(input, go); queueMicrotask(() => input.focus());
    });
  }
  /** The picture as base64, brought down to a size that fits when it is a big photo. */
  async function prepare(file) {
    if (!/^image\/(png|jpeg|gif)$/.test(file.type)) throw new Error('Pictures can be PNG, JPEG or GIF files.');
    let blob = file;
    if (file.type !== 'image/gif' && file.size > 1_500_000) {
      const bmp = await createImageBitmap(file), f = Math.min(1, KEEP_PX / Math.max(bmp.width, bmp.height)), cv = document.createElement('canvas');
      cv.width = Math.max(1, Math.round(bmp.width * f)); cv.height = Math.max(1, Math.round(bmp.height * f)); cv.getContext('2d').drawImage(bmp, 0, 0, cv.width, cv.height);
      const small = await new Promise((r) => cv.toBlob(r, file.type, 0.85)); if (small && small.size < file.size) blob = small;
    }
    if (blob.size > MAXB) throw new Error('That picture is too large to add (over 3 MB even after shrinking it).');
    const bytes = new Uint8Array(await blob.arrayBuffer()); let bin = '';
    for (let n = 0; n < bytes.length; n += 0x8000) bin += String.fromCharCode(...bytes.subarray(n, n + 0x8000));
    return btoa(bin);
  }
  async function addPicture(file, at = current()?.i) {
    const where = placement(at); if (!where) return;
    try { const data = await prepare(file); clearMulti(); await run([{ op: 'image', ...where, data, name: file.name || 'Picture' }], { then: () => say('Picture added') }); }
    catch (e) { say(String(e.message || e), true); }
  }
  function picture() { const input = el('input', { type: 'file', accept: 'image/png,image/jpeg,image/gif' }); input.onchange = () => { const f = input.files?.[0]; if (f) addPicture(f); }; input.click(); }

  const bar = buildBar({ undo: () => step('doc_step_back'), redo: () => step('doc_step_forward'), picture, pageNumber, comment, footnote, type, pageSetup, script, style, format, toggle, para: layout, indent, list, link, clear, size, table: (rows, cols) => insert('table', { rows, cols }), insert: (op) => insert(op), find: () => openFind() });
  const tools = $('tools2'); tools.append(bar.bar);

  /* ---- tables: the row and column tools show while the caret is in a table ---- */
  const tbar = el('div', { className: 'tbar', hidden: true });
  const tbtn = (label, op, where) => { const b = el('button', { type: 'button', className: 'quiet small', textContent: label }); b.onmousedown = (e) => e.preventDefault(); b.onclick = () => { const c = current(); if (c) { clearMulti(); run([{ op, paragraph: c.i, ...(where ? { where } : {}) }], { then: () => focusAt(Math.min(c.i, state.paras.length - 1), 0) }); } }; return b; };
  tbar.append(el('span', { className: 'muted', textContent: 'Table' }), tbtn('Row above', 'tablerow', 'above'), tbtn('Row below', 'tablerow', 'below'), tbtn('Delete row', 'tablerow', 'delete'), tbtn('Column left', 'tablecol', 'left'), tbtn('Column right', 'tablecol', 'right'), tbtn('Delete column', 'tablecol', 'delete'), tbtn('Delete table', 'tabledelete'));
  tools.append(tbar);
  const pbtn = (label, f) => { const b = el('button', { type: 'button', className: 'quiet small', textContent: label }); b.onmousedown = (e) => e.preventDefault(); b.onclick = f; return b; };
  const altBtn = pbtn('Description…', () => altText(altBtn));
  pbar.append(el('span', { className: 'muted', textContent: 'Picture' }), ...[25, 50, 75, 100].map((n) => pbtn(`${n}%`, () => resizePic(textPt() * n / 100))), pbtn('Smaller', () => resizePic((picInfo()?.w || 100) * 0.8)), pbtn('Larger', () => resizePic((picInfo()?.w || 100) * 1.25)), altBtn, pbtn('Delete picture', deletePic));
  tools.append(pbar);

  /* ---- paragraphs selected together: shift-click, or Ctrl+A ---- */
  function mark() { for (const d of page.querySelectorAll('.para')) { const i = Number(d.dataset.i); d.classList.toggle('sel', multi.a >= 0 && i >= multi.a && i <= multi.b); } markPic(); }
  function setMulti(a, b) { multi.a = Math.min(a, b); multi.b = Math.max(a, b); getSelection().removeAllRanges(); mark(); refresh(); }
  function clearMulti() { if (multi.a < 0) return; multi.a = multi.b = -1; mark(); }
  page.addEventListener('mousedown', (e) => {
    const d = paraOf(e.target), c = last, im = e.target.closest?.('img.pic');
    if (im && d) { e.preventDefault(); dragFrom = -1; selectPic(Number(d.dataset.i), Number(im.dataset.k)); return; }
    clearPic(); dragFrom = !e.shiftKey && e.button === 0 && d ? Number(d.dataset.i) : -1;
    if (e.shiftKey && d && c && Number(d.dataset.i) !== c.i) { e.preventDefault(); setMulti(c.i, Number(d.dataset.i)); } else clearMulti();
  });
  // dragging from one paragraph into another selects them together (the browser cannot select across the paragraphs, which are each their own box)
  page.addEventListener('mousemove', (e) => {
    if (dragFrom < 0 || !(e.buttons & 1)) return;
    const d = paraOf(e.target); if (!d) return; const i = Number(d.dataset.i);
    if (i !== dragFrom) setMulti(dragFrom, i); else if (multi.a >= 0) { clearMulti(); }
  });
  document.addEventListener('mouseup', () => { dragFrom = -1; });
  page.addEventListener('copy', (e) => { if (multi.a < 0) return; e.preventDefault(); e.clipboardData.setData('text/plain', indexes().map(text).join('\n')); });
  page.addEventListener('cut', (e) => { if (multi.a < 0) return; e.preventDefault(); e.clipboardData.setData('text/plain', indexes().map(text).join('\n')); removeSelected(); });
  /** Take out the paragraphs selected together (a table cell is emptied, not removed; when it is everything, one empty paragraph is left). */
  function removeSelected() {
    const is = indexes(); if (!is.length) return; const everything = is.length === state.paras.length;
    const ops = is.map((i, n) => { const p = para(i); return p.tbl || (everything && n === 0) ? { op: 'set', paragraph: i, text: '', expect: state.base.get(i) ?? '' } : { op: 'delete', paragraph: i, ...(p.img ? { picture: true } : {}) }; });
    clearMulti(); run(ops);
  }
  /** Pasted text with several lines becomes several paragraphs, shaped like the one it went into. */
  function pasteLines(d, t) {
    const i = Number(d.dataset.i), p = para(i), c = current(); if (!p) return;
    const lines = t.replace(/\r/g, '').replace(/\n$/, '').split('\n'), cur = text(i), at = c && c.i === i ? c : { from: cur.length, to: cur.length };
    const before = cur.slice(0, at.from), after = cur.slice(at.to), expect = state.base.get(i) ?? '';
    if (p.tbl) { run([{ op: 'set', paragraph: i, text: before + lines.join(' ') + after, expect }]); return; }
    const ops = [{ op: 'set', paragraph: i, text: before + lines[0], expect }];
    for (const l of lines.slice(1, -1)) ops.push({ op: 'insert', after: i, text: l });
    ops.push({ op: 'insert', after: i, text: lines.at(-1) + after }); run(ops);
  }
  page.addEventListener('paste', (e) => {
    const f = [...(e.clipboardData?.files || [])].find((x) => x.type.startsWith('image/'));
    if (f) { e.preventDefault(); addPicture(f); return; }
    const t = e.clipboardData?.getData('text/plain') ?? '', d = paraOf(e.target);
    if (d && d.contentEditable !== 'false' && /\n/.test(t.replace(/\r?\n$/, ''))) { e.preventDefault(); pasteLines(d, t); }
  });
  page.addEventListener('dragover', (e) => { if ([...(e.dataTransfer?.items || [])].some((x) => x.kind === 'file')) e.preventDefault(); });
  page.addEventListener('drop', (e) => {
    const f = [...(e.dataTransfer?.files || [])].find((x) => x.type.startsWith('image/')); if (!f) return;
    e.preventDefault(); const d = paraOf(e.target); addPicture(f, d ? Number(d.dataset.i) : current()?.i);
  });
  page.addEventListener('keydown', (e) => {
    const mod = e.ctrlKey || e.metaKey, k = e.key.toLowerCase();
    if (mod && k === 'a') { e.preventDefault(); if (state.paras.length) setMulti(0, state.paras.length - 1); return; }
    if (mod && !e.altKey && ['b', 'i', 'u'].includes(k)) { e.preventDefault(); toggle(k); return; }
    if (mod && k === 'k') { e.preventDefault(); link(); return; }
    if (multi.a >= 0 && !mod && (e.key === 'Backspace' || e.key === 'Delete')) { e.preventDefault(); removeSelected(); return; }
    if (multi.a >= 0 && ((!mod && e.key.length === 1) || e.key === 'Enter')) { e.preventDefault(); if (e.key !== 'Enter') say('Several paragraphs are selected: click one to type in it, or press Delete to remove them.'); clearMulti(); }
  }, true);
  document.addEventListener('keydown', (e) => {
    if ($('book').hidden) return;
    const mod = e.ctrlKey || e.metaKey, k = e.key.toLowerCase(), field = !!e.target.closest?.('input, select, textarea');
    if (mod && k === 'f') { e.preventDefault(); openFind(); return; }
    // Ctrl+Z steps back your last saved edit; while something typed is still waiting to be saved, the browser's own undo of the typing is left alone
    if (mod && !field && !state.dirty.size && (k === 'y' || k === 'z')) { e.preventDefault(); step(k === 'z' && !e.shiftKey ? 'doc_step_back' : 'doc_step_forward'); return; }
    if (!mod && !field && pic.i >= 0 && (e.key === 'Delete' || e.key === 'Backspace')) { e.preventDefault(); deletePic(); }
  });

  /* ---- showing what the selection is like ---- */
  function refresh() {
    cancelAnimationFrame(frame);
    frame = requestAnimationFrame(() => {
      if ($('book').hidden) return;
      const ts = multi.a >= 0 ? targets() : (() => { const c = current(); if (!c) return null; return c.to > c.from ? [c] : [{ i: c.i, from: c.from, to: c.from }]; })();
      const first = ts?.[0] && para(ts[0].i);
      if (first) {
        const vals = (pick) => uniform(ts.flatMap((t) => covers(para(t.i)?.runs || [], ...(t.whole ? [undefined, undefined] : t.to > t.from ? [t.from, t.to] : [Math.max(0, t.from - 1), t.from + 1]), pick)));
        bar.update({ style: STYLE_OF[first.k], ff: vals((f) => f.ff), sz: vals((f) => f.sz), b: vals((f) => !!f.b), i: vals((f) => !!f.i), u: vals((f) => !!f.u), st: vals((f) => !!f.st), sup: vals((f) => !!f.sup), sub: vals((f) => !!f.sub), c: vals((f) => f.c), hl: vals((f) => f.hl), al: first.fmt?.al, ln: first.fmt?.ln, list: first.ls });
        tbar.hidden = !first.tbl;
      } else tbar.hidden = true;
      const words = state.paras.reduce((n, p) => n + (p.text.match(/\S+/g)?.length ?? 0), 0);
      $('words').textContent = `${words} ${words === 1 ? 'word' : 'words'}`;
      if (findOn) paintFind();
    });
  }
  document.addEventListener('selectionchange', refresh);

  /* ---- find and replace ---- */
  const fb = $('findbar'), fq = $('fq'), fr = $('fr'), fc = $('fcase'), count = $('fcount');
  function matchesFor() {
    const q = fq.value, out = []; if (!q) return out;
    const sensitive = fc.checked, needle = sensitive ? q : q.toLowerCase();
    for (const p of state.paras) { const t = sensitive ? text(p.i) : text(p.i).toLowerCase(); for (let k = t.indexOf(needle); k >= 0; k = t.indexOf(needle, k + Math.max(1, needle.length))) out.push({ i: p.i, from: k, to: k + q.length }); }
    return out;
  }
  function paintFind() {
    find.matches = matchesFor(); if (find.at >= find.matches.length) find.at = find.matches.length - 1; if (find.at < 0 && find.matches.length) find.at = 0;
    count.textContent = fq.value ? (find.matches.length ? `${find.at + 1} of ${find.matches.length}` : 'Not found') : '';
    if (!window.CSS?.highlights || typeof Highlight === 'undefined') return;
    const ranges = (list) => list.map((m) => { const d = paraEl(m.i); if (!d) return null; const r = document.createRange(), [a, ao] = where(d, m.from), [b, bo] = where(d, m.to); r.setStart(a, ao); r.setEnd(b, bo); return r; }).filter(Boolean);
    CSS.highlights.set('find', new Highlight(...ranges(find.matches))); CSS.highlights.set('findcur', new Highlight(...ranges(find.matches[find.at] ? [find.matches[find.at]] : [])));
  }
  function go(dir) { if (!find.matches.length) return; find.at = (find.at + dir + find.matches.length) % find.matches.length; paintFind(); paraEl(find.matches[find.at].i)?.scrollIntoView({ block: 'center' }); }
  function openFind() { findOn = true; fb.hidden = false; const c = current(); const sel = c && c.to > c.from ? text(c.i).slice(c.from, c.to) : ''; if (sel && !sel.includes('\n')) fq.value = sel; fq.focus(); fq.select(); find.at = -1; paintFind(); }
  function closeFind() { findOn = false; fb.hidden = true; CSS.highlights?.delete('find'); CSS.highlights?.delete('findcur'); }
  fq.oninput = () => { find.at = -1; paintFind(); if (find.matches.length) go(0); }; fc.onchange = fq.oninput;
  fq.onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); go(e.shiftKey ? -1 : 1); } else if (e.key === 'Escape') closeFind(); };
  fr.onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); $('frep').click(); } else if (e.key === 'Escape') closeFind(); };
  $('fprev').onclick = () => go(-1); $('fnext').onclick = () => go(1); $('fclose').onclick = closeFind;
  $('frep').onclick = () => {
    const m = find.matches[find.at]; if (!m) return;
    const t = text(m.i); run([{ op: 'set', paragraph: m.i, text: t.slice(0, m.from) + fr.value + t.slice(m.to), expect: state.base.get(m.i) ?? '' }], { then: () => { find.at = Math.max(0, find.at); paintFind(); go(0); } });
  };
  $('frall').onclick = () => { if (!fq.value || !find.matches.length) return; const n = find.matches.length; run([{ op: 'replace', find: fq.value, replace: fr.value, matchCase: fc.checked }], { then: () => { say(`Replaced ${n} ${n === 1 ? 'time' : 'times'}`); paintFind(); } }); };

  return { refresh, history: (h) => bar.history(h), show(on) { tools.hidden = !on; if (!on) { closeFind(); clearMulti(); clearPic(); bar.close(); } }, clearMulti, mark };
}
