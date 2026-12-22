// The formatting bar of the Docs screen: the buttons and menus, and the small calculations behind them (which word a caret is in, what a selection looks
// like to the bar). It makes no changes itself: each button calls a handler with what the person asked for, and the screen turns that into edits.

export const FONTS = ['Arial', 'Calibri', 'Cambria', 'Comic Sans MS', 'Courier New', 'Garamond', 'Georgia', 'Impact', 'Lato', 'Open Sans', 'Palatino Linotype', 'Roboto', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana'];
export const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72];
export const SPACINGS = [1, 1.15, 1.5, 2];
export const COLORS = [
  ['#000000', '#434343', '#666666', '#999999', '#b7b7b7', '#cccccc', '#d9d9d9', '#efefef', '#f3f3f3', '#ffffff'],
  ['#980000', '#ff0000', '#ff9900', '#ffff00', '#00ff00', '#00ffff', '#4a86e8', '#0000ff', '#9900ff', '#ff00ff'],
  ['#e6b8af', '#f4cccc', '#fce5cd', '#fff2cc', '#d9ead3', '#d0e0e3', '#c9daf8', '#cfe2f3', '#d9d2e9', '#ead1dc'],
  ['#dd7e6b', '#ea9999', '#f9cb9c', '#ffe599', '#b6d7a8', '#a2c4c9', '#a4c2f4', '#9fc5e8', '#b4a7d6', '#d5a6bd'],
  ['#cc4125', '#e06666', '#f6b26b', '#ffd966', '#93c47d', '#76a5af', '#6d9eeb', '#6fa8dc', '#8e7cc3', '#c27ba0'],
  ['#a61c00', '#cc0000', '#e69138', '#f1c232', '#6aa84f', '#45818e', '#3c78d8', '#3d85c6', '#674ea7', '#a64d79'],
  ['#5b0f00', '#660000', '#783f04', '#7f6000', '#274e13', '#0c343d', '#1c4587', '#073763', '#20124d', '#4c1130'],
];

/** The word the caret is in or touches, as [from, to), or null when it is between spaces. */
export function wordAt(text, pos) {
  const w = (c) => c !== undefined && /[\p{L}\p{N}_'\u2019-]/u.test(c);
  let a = pos, b = pos;
  while (a > 0 && w(text[a - 1])) a--;
  while (b < text.length && w(text[b])) b++;
  return b > a ? [a, b] : null;
}
/** The values `pick(run.f)` takes over the runs of a paragraph that the characters from..to touch (all of it when they are left out). */
export function covers(runs, from, to, pick) {
  const out = []; let at = 0;
  for (const r of runs) {
    const end = at + r.text.length;
    if (r.text.length && (from === undefined || (end > from && at < to))) out.push(pick(r.f || {}));
    at = end;
  }
  return out;
}
/** The one value of a list when they are all the same; undefined when they differ or there are none. */
export const uniform = (values) => (values.length && values.every((v) => v === values[0]) ? values[0] : undefined);
/** The next size up (1) or down (-1) from the list, as Google Docs steps it. */
export function stepSize(cur, dir) {
  const n = Number(cur) || 11;
  if (dir > 0) return SIZES.find((s) => s > n) ?? Math.min(400, n + 10);
  return [...SIZES].reverse().find((s) => s < n) ?? Math.max(1, n - 1);
}

/* ---------- the bar ---------- */

const svg = (inner) => `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${inner}</svg>`;
const ICON = {
  left: svg('<path d="M4 6h16M4 10h10M4 14h16M4 18h10"/>'), center: svg('<path d="M4 6h16M7 10h10M4 14h16M7 18h10"/>'), right: svg('<path d="M4 6h16M10 10h10M4 14h16M10 18h10"/>'), justify: svg('<path d="M4 6h16M4 10h16M4 14h16M4 18h16"/>'),
  bullets: svg('<path d="M9 6h11M9 12h11M9 18h11"/><circle cx="4.5" cy="6" r="1" fill="currentColor"/><circle cx="4.5" cy="12" r="1" fill="currentColor"/><circle cx="4.5" cy="18" r="1" fill="currentColor"/>'),
  numbers: svg('<path d="M10 6h10M10 12h10M10 18h10"/><text x="3" y="8" font-size="6" fill="currentColor" stroke="none">1</text><text x="3" y="14" font-size="6" fill="currentColor" stroke="none">2</text><text x="3" y="20" font-size="6" fill="currentColor" stroke="none">3</text>'),
  indent: svg('<path d="M4 6h16M11 10h9M11 14h9M4 18h16M4 9l3 3-3 3"/>'), outdent: svg('<path d="M4 6h16M11 10h9M11 14h9M4 18h16M7 9l-3 3 3 3"/>'),
  link: svg('<path d="M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1M14 10a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1"/>'), clear: svg('<path d="M6 5h12M12 5v5M9 19h6M4 20 20 4"/>'),
  undo: svg('<path d="M9 14 4 9l5-5"/><path d="M4 9h10a6 6 0 0 1 0 12h-3"/>'), redo: svg('<path d="m15 14 5-5-5-5"/><path d="M20 9H10a6 6 0 0 0 0 12h3"/>'),
  picture: svg('<rect x="3" y="5" width="18" height="14" rx="2"/><circle cx="9" cy="10" r="1.5"/><path d="m21 16-5-5-8 8"/>'),
  table: svg('<rect x="4" y="5" width="16" height="14" rx="1"/><path d="M4 10h16M4 15h16M10 5v14M15 5v14"/>'), find: svg('<circle cx="11" cy="11" r="6"/><path d="m21 21-5.2-5.2"/>'), plus: svg('<path d="M12 5v14M5 12h14"/>'), minus: svg('<path d="M5 12h14"/>'),
};

/**
 * The bar as an element, and update(state) to show what the selection is like. `h` has the handlers: format(set), para(set), indent(dir), list(type), style(value), link(), table(rows, cols), insert('hr' | 'pagebreak'), clear(), find().
 * Every button keeps the selection where it is (mousedown does not take focus), so what was selected is still selected when the handler runs.
 */
export function buildBar(h) {
  const bar = document.createElement('div'); bar.className = 'fbar'; bar.setAttribute('role', 'toolbar'); bar.setAttribute('aria-label', 'Formatting');
  const btn = (key, label, html, on) => { const b = document.createElement('button'); b.type = 'button'; b.className = 'tb'; b.dataset.key = key; b.dataset.testid = `docs-${key}`; b.title = label; b.setAttribute('aria-label', label); b.innerHTML = html; b.onmousedown = (e) => e.preventDefault(); b.onclick = on; return b; };
  const sep = () => { const s = document.createElement('span'); s.className = 'sep'; return s; };
  const field = (tag, key, label, cls) => { const e = document.createElement(tag); e.className = cls || ''; e.dataset.key = key; e.dataset.testid = `docs-${key}`; e.title = label; e.setAttribute('aria-label', label); return e; };
  let pop = null;
  const close = () => { pop?.remove(); pop = null; };
  const open = (anchor, build) => {
    close(); pop = document.createElement('div'); pop.className = 'pop'; build(pop);
    document.body.append(pop); pop.querySelector('input[type=url]')?.focus(); const r = anchor.getBoundingClientRect(); pop.style.left = `${Math.max(4, Math.min(r.left, innerWidth - pop.offsetWidth - 4))}px`; pop.style.top = `${r.bottom + 4}px`;
    pop.onmousedown = (e) => { if (!/^(INPUT|SELECT|TEXTAREA)$/.test(e.target.tagName)) e.preventDefault(); };
  };
  document.addEventListener('mousedown', (e) => { if (pop && !pop.contains(e.target) && !e.target.closest?.('.fbar')) close(); }, true);
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape') close(); });

  const style = field('select', 'style', 'Paragraph style', 'sel');
  for (const [v, t] of [['normal', 'Normal text'], ['title', 'Title'], ['heading1', 'Heading 1'], ['heading2', 'Heading 2'], ['heading3', 'Heading 3'], ['heading4', 'Heading 4']]) style.append(new Option(t, v));
  style.onchange = () => h.style(style.value);

  const ff = field('select', 'ff', 'Font', 'sel font'); ff.append(new Option('Font', ''));
  for (const f of FONTS) ff.append(new Option(f, f));
  ff.onchange = () => { if (ff.value) h.format({ ff: ff.value }); };

  const sz = field('input', 'sz', 'Font size (points)', 'size'); sz.type = 'text'; sz.inputMode = 'decimal'; sz.size = 3; sz.autocomplete = 'off'; sz.setAttribute('list', 'sizes');
  const dl = document.createElement('datalist'); dl.id = 'sizes'; for (const s of SIZES) dl.append(new Option(String(s)));
  const setSize = () => { const n = Number(sz.value.replace(',', '.')); if (Number.isFinite(n) && n >= 1 && n <= 400) h.format({ sz: n }); else sz.value = ''; };
  sz.onchange = setSize; sz.onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); setSize(); } };

  const toggle = (key, label, html) => { const b = btn(key, label, html, () => h.toggle(key)); return b; };
  const colour = (key, label, glyph) => {
    const b = btn(key, label, `${glyph}<i class="swatch"></i>`, () => open(b, (p) => {
      for (const row of COLORS) { const r = document.createElement('div'); r.className = 'row'; for (const c of row) { const s = document.createElement('button'); s.type = 'button'; s.className = 'cell'; s.title = c; s.style.background = c; s.onclick = () => { close(); h.format({ [key]: c }); }; r.append(s); } p.append(r); }
      const none = document.createElement('button'); none.type = 'button'; none.className = 'wide'; none.textContent = key === 'c' ? 'Automatic' : 'None'; none.onclick = () => { close(); h.format({ [key]: null }); }; p.append(none);
      const custom = document.createElement('label'); custom.className = 'custom'; custom.append('Custom '); const pick = document.createElement('input'); pick.type = 'color'; pick.onchange = () => { close(); h.format({ [key]: pick.value }); }; custom.append(pick); p.append(custom);
    }));
    return b;
  };
  const spacing = field('select', 'ln', 'Line spacing', 'sel narrow'); spacing.append(new Option('Spacing', ''));
  for (const s of SPACINGS) spacing.append(new Option(s === 1 ? 'Single' : String(s), String(s)));
  spacing.onchange = () => { if (spacing.value) h.para({ ln: Number(spacing.value) }); };

  const insert = btn('insert', 'Insert', `${ICON.plus}<span>Insert</span>`, () => open(insert, (p) => {
    const item = (t, f) => { const b = document.createElement('button'); b.type = 'button'; b.className = 'wide'; b.textContent = t; b.onclick = () => { close(); f(); }; return b; };
    const g = document.createElement('div'); g.className = 'grid'; const cap = document.createElement('div'); cap.className = 'cap'; cap.textContent = 'Table';
    for (let r = 1; r <= 6; r++) for (let c = 1; c <= 8; c++) { const s = document.createElement('button'); s.type = 'button'; s.className = 'gc'; s.dataset.r = String(r); s.dataset.c = String(c); s.setAttribute('aria-label', `${r} by ${c} table`);
      s.onmouseenter = () => { for (const x of g.children) x.classList.toggle('on', Number(x.dataset.r) <= r && Number(x.dataset.c) <= c); cap.textContent = `Table ${r} × ${c}`; }; s.onclick = () => { close(); h.table(r, c); }; g.append(s); }
    p.append(cap, g, item('Picture…', () => h.picture()), item('Link…', () => h.link()), item('Horizontal line', () => h.insert('hr')), item('Page break', () => h.insert('pagebreak')), item('Page number, bottom centre', () => h.pageNumber('center')), item('Page number, bottom right', () => h.pageNumber('right')), item('Footnote', () => h.footnote()), item('Comment…', () => h.comment()), item('Date', () => h.type(new Date().toLocaleDateString(undefined, { dateStyle: 'long' }))), item('Symbols', () => symbols()), item('Page setup…', () => h.pageSetup()));
  }));
  insert.classList.add('text');
  function symbols() {
    open(insert, (p) => {
      const g = document.createElement('div'); g.className = 'sym';
      for (const ch of ['—', '–', '…', '•', '·', '©', '®', '™', '°', '±', '×', '÷', '≠', '≤', '≥', '≈', '→', '←', '↑', '↓', '€', '£', '¥', '§', '¶', '†', '‡', 'α', 'β', 'π', 'Ω', '✓', '✗']) { const b = document.createElement('button'); b.type = 'button'; b.textContent = ch; b.setAttribute('aria-label', `Insert ${ch}`); b.onclick = () => { close(); h.type(ch); }; g.append(b); }
      p.append(g);
    });
  }

  const align = (al) => btn(`al-${al}`, `Align ${al}`, ICON[al], () => h.para({ al }));
  bar.append(
    btn('undo', 'Undo (Ctrl+Z)', ICON.undo, () => h.undo()), btn('redo', 'Redo (Ctrl+Y)', ICON.redo, () => h.redo()), sep(),
    style, ff, btn('size-', 'Smaller', ICON.minus, () => h.size(-1)), sz, dl, btn('size+', 'Bigger', ICON.plus, () => h.size(1)), sep(),
    toggle('b', 'Bold (Ctrl+B)', '<b>B</b>'), toggle('i', 'Italic (Ctrl+I)', '<i>I</i>'), toggle('u', 'Underline (Ctrl+U)', '<u>U</u>'), toggle('st', 'Strikethrough', '<s>S</s>'), btn('sup', 'Superscript', 'x<sup>2</sup>', () => h.script('sup')), btn('sub', 'Subscript', 'x<sub>2</sub>', () => h.script('sub')), colour('c', 'Text colour', '<b>A</b>'), colour('hl', 'Highlight colour', '<span class="hlg">ab</span>'), sep(),
    align('left'), align('center'), align('right'), align('justify'), spacing, sep(),
    btn('bullets', 'Bulleted list', ICON.bullets, () => h.list('bullet')), btn('numbers', 'Numbered list', ICON.numbers, () => h.list('number')), btn('outdent', 'Decrease indent', ICON.outdent, () => h.indent(-1)), btn('indent', 'Increase indent', ICON.indent, () => h.indent(1)), sep(),
    btn('link', 'Link (Ctrl+K)', ICON.link, () => h.link()), insert, btn('clear', 'Clear formatting', ICON.clear, () => h.clear()), btn('find', 'Find and replace (Ctrl+F)', ICON.find, () => h.find()),
  );

  /** Show what the selection is like: { style, ff, sz, b, i, u, st, c, hl, al, ln, list } (a missing value means mixed). */
  function update(s) {
    const set = (key, on) => bar.querySelector(`[data-key="${key}"]`)?.classList.toggle('on', !!on);
    for (const k of ['b', 'i', 'u', 'st', 'sup', 'sub']) set(k, s[k]);
    for (const al of ['left', 'center', 'right', 'justify']) set(`al-${al}`, (s.al || 'left') === al);
    set('bullets', s.list === 'bullet'); set('numbers', s.list === 'number');
    style.value = s.style || 'normal'; ff.value = FONTS.includes(s.ff) ? s.ff : ''; if (document.activeElement !== sz) sz.value = s.sz ? String(s.sz) : '';
    spacing.value = SPACINGS.includes(s.ln) ? String(s.ln) : '';
    const sw = (key) => bar.querySelector(`[data-key="${key}"] .swatch`); if (sw('c')) sw('c').style.background = s.c || '#000000'; if (sw('hl')) sw('hl').style.background = s.hl || 'transparent';
  }
  /** Grey out Undo and Redo when there is nothing to step to. */
  function history(s) { for (const [k, on] of [['undo', s.canUndo], ['redo', s.canRedo]]) { const b = bar.querySelector(`[data-key="${k}"]`); if (b) { b.disabled = !on; b.setAttribute('aria-disabled', String(!on)); } } }
  history({ canUndo: false, canRedo: false });
  return { bar, update, history, close, popover: (anchorEl, build) => open(anchorEl, build) };
}
