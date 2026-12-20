// How a Word document looks, read from the file for the editor to draw: a paragraph's alignment, spacing, indents and borders; a run's font, size, colour and
// emphasis; the page's size and margins; and the theme's fonts and colours, which a run can name instead of giving its own. Word keeps this in three places that are layered: the document's defaults, the paragraph's and character's styles (which
// can be based on one another) and the direct formatting on the paragraph or run. This resolves the layers into plain values. Nothing here changes a file: it is
// only for showing it. What it does not read (table styles, text boxes) is left out, not guessed.

const TW = 20; // twips in a point
const attrs = (s) => { const o = {}; for (const m of String(s).matchAll(/w:([\w]+)="([^"]*)"/g)) o[m[1]] = m[2]; return o; };
const tag = (x, name) => { const m = new RegExp(`<w:${name}(\\s[^>]*?)?\\/?>`).exec(x || ''); return m ? attrs(m[1] || '') : null; };
const on = (a) => !a || !/^(0|false|off|none)$/i.test(a.val ?? '');
const num = (v) => { const n = Number(v); return Number.isFinite(n) ? n : undefined; };
const pt = (v) => { const n = num(v); return n === undefined ? undefined : Math.round((n / TW) * 100) / 100; };
const HEX = /^[0-9a-f]{6}$/i;

/* ---------- the theme: fonts and colours that a run names ("minorHAnsi", "accent1") instead of giving ---------- */
const THEME_COLOR = { text1: 'dk1', dark1: 'dk1', background1: 'lt1', light1: 'lt1', text2: 'dk2', dark2: 'dk2', background2: 'lt2', light2: 'lt2', accent1: 'accent1', accent2: 'accent2', accent3: 'accent3', accent4: 'accent4', accent5: 'accent5', accent6: 'accent6', hyperlink: 'hlink', followedHyperlink: 'folHlink' };
const cur = { theme: { fonts: {}, colors: {} } };
/** The theme's fonts (major, minor) and colours (dk1, lt1, accent1...) from word/theme/theme1.xml. */
export function themeOf(xml) {
  const t = String(xml || ''), fonts = {}, colors = {};
  for (const k of ['major', 'minor']) { const f = new RegExp(`<a:${k}Font>\\s*<a:latin\\s+typeface="([^"]*)"`).exec(t)?.[1]; if (f) fonts[k] = f; }
  for (const k of ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']) {
    const m = new RegExp(`<a:${k}>\\s*<a:(?:srgbClr\\s+val="([0-9A-Fa-f]{6})"|sysClr\\s[^>]*lastClr="([0-9A-Fa-f]{6})")`).exec(t); if (m) colors[k] = (m[1] || m[2]).toLowerCase();
  }
  return { fonts, colors };
}
/** A theme colour with its tint (lighter) or shade (darker), both given by Word as two hex digits out of ff. */
function themed(name, tint, shade) {
  const base = cur.theme.colors[THEME_COLOR[name]]; if (!base) return undefined;
  const ch = [0, 2, 4].map((i) => parseInt(base.slice(i, i + 2), 16));
  const out = ch.map((c) => { let v = c; if (/^[0-9a-f]{2}$/i.test(shade || '')) v = v * parseInt(shade, 16) / 255; if (/^[0-9a-f]{2}$/i.test(tint || '')) v = 255 - (255 - v) * parseInt(tint, 16) / 255; return Math.max(0, Math.min(255, Math.round(v))); });
  return `#${out.map((c) => c.toString(16).padStart(2, '0')).join('')}`;
}
const ALIGN = { center: 'center', right: 'right', end: 'right', both: 'justify', distribute: 'justify', left: 'left', start: 'left' };
const HIGHLIGHT = { yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000', darkBlue: '#00008b', darkCyan: '#008b8b', darkGreen: '#006400', darkMagenta: '#8b008b', darkRed: '#8b0000', darkYellow: '#808000', darkGray: '#a9a9a9', lightGray: '#d3d3d3', black: '#000000' };

/** The paragraph properties present in a <w:pPr> (only those it sets). */
function pprProps(ppr) {
  const o = {};
  const jc = tag(ppr, 'jc'); if (jc && ALIGN[jc.val]) o.al = ALIGN[jc.val];
  const sp = tag(ppr, 'spacing');
  if (sp) { if (pt(sp.before) !== undefined) o.sb = pt(sp.before); if (pt(sp.after) !== undefined) o.sa = pt(sp.after); if (num(sp.line) !== undefined) o.ln = { v: num(sp.line), rule: sp.lineRule || 'auto' }; }
  const ind = tag(ppr, 'ind');
  if (ind) {
    const l = pt(ind.left ?? ind.start), r = pt(ind.right ?? ind.end), fl = pt(ind.firstLine), hg = pt(ind.hanging);
    if (l !== undefined) o.il = l; if (r !== undefined) o.ir = r; if (hg !== undefined) o.fl = -hg; else if (fl !== undefined) o.fl = fl;
  }
  const bd = /<w:pBdr>([\s\S]*?)<\/w:pBdr>/.exec(ppr || '')?.[1];
  if (bd) for (const [k, side] of [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']]) {
    const a = tag(bd, side); if (a && !/^(nil|none)$/.test(a.val || '')) (o.bd ??= {})[k] = { w: Math.max(0.5, (num(a.sz) || 4) / 8), s: num(a.space) || 0, c: HEX.test(a.color || '') ? `#${a.color}` : '#000000' };
  }
  const shd = tag(ppr, 'shd'); if (shd && HEX.test(shd.fill || '')) o.bg = `#${shd.fill}`;
  const mark = /<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(ppr || '')?.[1]; if (mark) { const sz = num(tag(mark, 'sz')?.val); if (sz) o.mk = sz / 2; }
  return o;
}

/** The run properties present in a <w:rPr> (only those it sets; false means "explicitly off", which overrides a style). */
function rprProps(rpr) {
  const o = {};
  const ff = tag(rpr, 'rFonts');
  if (ff) { const th = ff.asciiTheme || ff.hAnsiTheme; o.ff = ff.ascii || ff.hAnsi || (th && cur.theme.fonts[/^major/i.test(th) ? 'major' : 'minor']) || undefined; if (o.ff === undefined) delete o.ff; }
  const sz = num(tag(rpr, 'sz')?.val); if (sz) o.sz = sz / 2;
  const c = tag(rpr, 'color'); if (c) { if (c.themeColor) { const t = themed(c.themeColor, c.themeTint, c.themeShade); if (t) o.c = t; } else if (HEX.test(c.val || '')) o.c = `#${c.val}`; }
  for (const [k, t] of [['b', 'b'], ['i', 'i'], ['st', 'strike'], ['caps', 'caps'], ['sc', 'smallCaps']]) { const a = tag(rpr, t); if (a) o[k] = on(a); }
  const u = tag(rpr, 'u'); if (u) o.u = on(u);
  const va = tag(rpr, 'vertAlign'); if (va) { o.sup = va.val === 'superscript'; o.sub = va.val === 'subscript'; }
  const hl = tag(rpr, 'highlight'), shd = tag(rpr, 'shd');
  if (hl && HIGHLIGHT[hl.val]) o.hl = HIGHLIGHT[hl.val]; else if (shd && HEX.test(shd.fill || '')) o.hl = `#${shd.fill}`;
  return o;
}
const merge = (...layers) => { const out = {}; for (const l of layers) for (const [k, v] of Object.entries(l || {})) out[k] = v; return out; };

/** The document's styles, ready to resolve: { para(styleId), char(styleId), defaults }. */
export function styleSheet(xml, themeXml) {
  cur.theme = themeOf(themeXml);
  const text = String(xml || ''), styles = new Map();
  for (const m of text.matchAll(/<w:style\s([^>]*)>([\s\S]*?)<\/w:style>/g)) {
    const a = attrs(m[1]); if (!a.styleId) continue;
    styles.set(a.styleId, { type: a.type, def: a.default === '1' || a.default === 'true', based: tag(m[2], 'basedOn')?.val, p: pprProps(/<w:pPr>[\s\S]*?<\/w:pPr>/.exec(m[2])?.[0] || ''), r: rprProps(/<w:rPr>[\s\S]*?<\/w:rPr>/.exec(m[2])?.[0] || '') });
  }
  const dd = /<w:docDefaults>([\s\S]*?)<\/w:docDefaults>/.exec(text)?.[1] || '';
  const defaults = { p: pprProps(/<w:pPrDefault>([\s\S]*?)<\/w:pPrDefault>/.exec(dd)?.[1] || ''), r: rprProps(/<w:rPrDefault>([\s\S]*?)<\/w:rPrDefault>/.exec(dd)?.[1] || '') };
  const chain = (id, kind) => { const out = []; for (let s = styles.get(id), n = 0; s && n < 12; s = styles.get(s.based), n++) out.unshift(s[kind]); return out; };
  const standard = [...styles.entries()].find(([, s]) => s.def && s.type === 'paragraph')?.[0];
  return { theme: cur.theme, defaults, para: (id) => merge(...chain(id || standard, 'p')), paraRun: (id) => merge(...chain(id || standard, 'r')), char: (id) => merge(...chain(id, 'r')) };
}

/** A paragraph's look from its XML: { al, sb, sa, ln, il, ir, fl, bd, bg, mk }, layers resolved (defaults, then its style, then what it sets itself). */
export function paraFormat(px, sheet, level) {
  const ppr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(px)?.[0] || '', style = tag(ppr, 'pStyle')?.val;
  const f = merge(sheet.defaults.p, sheet.para(style), level ? { il: level.il, fl: level.fl } : {}, pprProps(ppr)); // a list level's indent sits between the style's and the paragraph's own
  const out = {};
  for (const k of ['al', 'il', 'ir', 'fl', 'bd', 'bg', 'mk']) if (f[k] !== undefined && !(f[k] === 0 && k !== 'fl')) out[k] = f[k];
  out.sb = f.sb ?? 0; out.sa = f.sa ?? 0;
  if (f.ln) out.ln = f.ln.rule === 'auto' ? Math.round((f.ln.v / 240) * 1000) / 1000 : { pt: pt(f.ln.v) };
  return out;
}

/** A run's look from its <w:rPr> (or ''), with the paragraph's style under it: { ff, sz, c, b, i, u, st, caps, sc, sup, sub, hl } (only those that are on, a font, size or colour). */
export function runFormat(rpr, px, sheet) {
  const style = tag(/<w:pPr>[\s\S]*?<\/w:pPr>/.exec(px)?.[0] || '', 'pStyle')?.val, rs = tag(rpr, 'rStyle')?.val;
  cur.theme = sheet.theme || cur.theme;
  const f = merge(sheet.defaults.r, sheet.paraRun(style), rs ? sheet.char(rs) : {}, rprProps(rpr));
  const out = {};
  for (const k of ['ff', 'sz', 'c', 'hl']) if (f[k] !== undefined) out[k] = f[k];
  for (const k of ['b', 'i', 'u', 'st', 'caps', 'sc', 'sup', 'sub']) if (f[k]) out[k] = true;
  return out;
}

/** The page: { w, h, ml, mr, mt, mb } in points, from the last section, or null when the file does not say. */
export function pageOf(xml) {
  const secs = [...String(xml).matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)], last = secs[secs.length - 1]?.[0]; if (!last) return null;
  const sz = tag(last, 'pgSz'), mar = tag(last, 'pgMar'); if (!sz || !pt(sz.w) || !pt(sz.h)) return null;
  const w = pt(sz.w), h = pt(sz.h), landscape = sz.orient === 'landscape' && w < h;
  return { w: landscape ? h : w, h: landscape ? w : h, ml: pt(mar?.left) ?? 72, mr: pt(mar?.right) ?? 72, mt: pt(mar?.top) ?? 72, mb: pt(mar?.bottom) ?? 72 };
}

/* ---------- lists ---------- */

const PUA = { 0xf0b7: '\u2022', 0xf0a7: '\u25aa', 0xf0d8: '\u25b8', 0xf076: '\u2756', 0xf0fc: '\u2713' };
const letters = (n, upper) => { let s = ''; for (let k = n; k > 0; k = Math.floor((k - 1) / 26)) s = String.fromCharCode(97 + ((k - 1) % 26)) + s; return upper ? s.toUpperCase() : s; };
const roman = (n, upper) => { let s = ''; for (const [v, r] of [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]) while (n >= v) { s += r; n -= v; } return upper ? s.toUpperCase() : s; };
const counted = (fmt, n) => (fmt === 'lowerLetter' ? letters(n) : fmt === 'upperLetter' ? letters(n, true) : fmt === 'lowerRoman' ? roman(n) : fmt === 'upperRoman' ? roman(n, true) : fmt === 'decimalZero' ? String(n).padStart(2, '0') : String(n));

/** The numbering definitions (word/numbering.xml): for a list item, its level's look and its label as counted along the document. */
export function numberingSheet(xml) {
  const text = String(xml || ''), abs = new Map(), nums = new Map();
  for (const m of text.matchAll(/<w:abstractNum\s[^>]*w:abstractNumId="(\d+)"[^>]*>([\s\S]*?)<\/w:abstractNum>/g)) {
    const lv = new Map();
    for (const l of m[2].matchAll(/<w:lvl\s[^>]*w:ilvl="(\d+)"[^>]*>([\s\S]*?)<\/w:lvl>/g)) {
      const ind = tag(/<w:pPr>[\s\S]*?<\/w:pPr>/.exec(l[2])?.[0] || '', 'ind') || {}, left = pt(ind.left ?? ind.start), hang = pt(ind.hanging), first = pt(ind.firstLine);
      lv.set(Number(l[1]), { fmt: tag(l[2], 'numFmt')?.val || 'decimal', text: tag(l[2], 'lvlText')?.val ?? '', start: num(tag(l[2], 'start')?.val) ?? 1, il: left, fl: hang !== undefined ? -hang : first });
    }
    abs.set(Number(m[1]), lv);
  }
  for (const m of text.matchAll(/<w:num\s[^>]*w:numId="(\d+)"[^>]*>([\s\S]*?)<\/w:num>/g)) {
    const over = new Map(); for (const o of m[2].matchAll(/<w:lvlOverride\s[^>]*w:ilvl="(\d+)"[^>]*>([\s\S]*?)<\/w:lvlOverride>/g)) { const s = num(tag(o[2], 'startOverride')?.val); if (s !== undefined) over.set(Number(o[1]), s); }
    nums.set(Number(m[1]), { abs: Number(tag(m[2], 'abstractNumId')?.val), over });
  }
  const counters = new Map();
  const level = (id, l) => { const n = nums.get(id), d = abs.get(n?.abs)?.get(l); return d ? { ...d, start: n.over.get(l) ?? d.start } : null; };
  return {
    level,
    /** The label of the next item at this level of this list ("1.", "b)", a bullet), counting as it goes. */
    next(id, l) {
      const d = level(id, l); if (!d) return null;
      if (d.fmt === 'bullet' || d.fmt === 'none') { const c = d.text.codePointAt(0); return d.fmt === 'none' ? '' : PUA[c] || (c >= 0xf000 && c <= 0xf0ff ? '\u2022' : d.text || '\u2022'); }
      const have = counters.get(id) || []; counters.set(id, have);
      have[l] = (have[l] ?? d.start - 1) + 1; have.length = l + 1;
      return d.text.replace(/%([1-9])/g, (_, k) => { const lv = level(id, k - 1); return counted(lv?.fmt, have[k - 1] ?? lv?.start ?? 1); });
    },
  };
}
