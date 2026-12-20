// Changing how a paragraph and the words in it look, by patching the XML: the font, size, colour, bold, italic and the rest of a run, the alignment,
// spacing and indent of a paragraph, bullet and numbered lists, and links. Like the text edits in docx.js, each change touches only what it names:
// a word is given its own run (the run it was in is split around it, both halves keeping the formatting they had), and the properties are written
// in the order Word's schema wants them, so Word opens the result without a repair. Everything here takes and returns plain XML text.

const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unesc = (s) => s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) => (e[0] === '#' ? String.fromCodePoint(e[1].toLowerCase() === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)) : { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[e] ?? m));
const masked = (xml) => xml.replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, (m) => ' '.repeat(m.length));
const HEX = /^#?([0-9a-f]{6})$/i;

const RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath', 'rPrChange'];
const PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'];

/** The properties inside a <w:rPr> or <w:pPr> as [{ tag, xml }]. */
function props(xml, name) {
  const inner = String(xml || '').replace(new RegExp(`^<w:${name}(?:\\s[^>]*)?\\/>$`), '').replace(new RegExp(`^<w:${name}(?:\\s[^>]*)?>`), '').replace(new RegExp(`<\\/w:${name}>$`), '');
  return [...inner.matchAll(/<w:([A-Za-z0-9]+)(?:\s[^>]*)?\/>|<w:([A-Za-z0-9]+)(?:\s[^>]*)?>[\s\S]*?<\/w:\2>/g)].map((m) => ({ tag: m[1] || m[2], xml: m[0] }));
}
/** Properties back into an element, in the order the schema lists them (an unknown one goes before the change-tracking record, as Word writes them). */
function build(name, list, order) {
  const at = (t) => { const i = order.indexOf(t); return i < 0 ? order.length - 1.5 : i; };
  return list.length ? `<w:${name}>${list.map((x, k) => [at(x.tag), k, x.xml]).sort((a, b) => a[0] - b[0] || a[1] - b[1]).map((x) => x[2]).join('')}</w:${name}>` : '';
}
const putter = (list) => (tag, xml) => { const i = list.findIndex((c) => c.tag === tag); if (i >= 0) list.splice(i, 1); if (xml) list.push({ tag, xml }); };

/* ---------- what can be set ---------- */

export const RUN_KEYS = ['b', 'i', 'u', 'st', 'caps', 'sc', 'va', 'ff', 'sz', 'c', 'hl'];
export const PARA_KEYS = ['al', 'sb', 'sa', 'ln', 'il', 'ir', 'fl', 'keepNext'];
const FONT = /^[\p{L}\p{N} .,'()&+-]{1,64}$/u;

/** Check a set of run properties, giving { set, notes }: booleans for b i u st caps sc; va 'sup' | 'sub' | null; ff a font name; sz points; c / hl a colour (#rrggbb) or null for none. */
export function checkRun(set, notes) {
  const out = {};
  for (const [k, v] of Object.entries(set && typeof set === 'object' ? set : {})) {
    if (!RUN_KEYS.includes(k)) { notes.push(`Unknown text property ${JSON.stringify(k)}: use ${RUN_KEYS.join(', ')}.`); continue; }
    if (['b', 'i', 'u', 'st', 'caps', 'sc'].includes(k)) { if (typeof v === 'boolean' || v === null) out[k] = v; else notes.push(`"${k}" must be true or false.`); }
    else if (k === 'va') { if (v === 'sup' || v === 'sub' || v === null) out.va = v; else notes.push('"va" must be "sup", "sub" or null.'); }
    else if (k === 'ff') { if (v === null || (typeof v === 'string' && FONT.test(v))) out.ff = v; else notes.push('"ff" must be a font name.'); }
    else if (k === 'sz') { if (v === null || (Number.isFinite(v) && v >= 1 && v <= 400)) out.sz = v; else notes.push('"sz" must be a size in points, 1 to 400.'); }
    else if (k === 'c' || k === 'hl') { if (v === null || (typeof v === 'string' && HEX.test(v))) out[k] = v; else notes.push(`"${k}" must be a colour like "#1c033c", or null for none.`); }
  }
  return out;
}
/** Check a set of paragraph properties: al left | center | right | justify; sb, sa spacing before and after, il, ir, fl indents in points (fl negative is a hanging indent); ln line spacing as a multiple (1, 1.15, 2). */
export function checkPara(set, notes) {
  const out = {};
  for (const [k, v] of Object.entries(set && typeof set === 'object' ? set : {})) {
    if (!PARA_KEYS.includes(k)) { notes.push(`Unknown paragraph property ${JSON.stringify(k)}: use ${PARA_KEYS.join(', ')}.`); continue; }
    if (k === 'al') { if (['left', 'center', 'right', 'justify'].includes(v)) out.al = v; else notes.push('"al" must be left, center, right or justify.'); }
    else if (k === 'keepNext') { if (typeof v === 'boolean') out.keepNext = v; else notes.push('"keepNext" must be true or false.'); }
    else if (k === 'ln') { if (Number.isFinite(v) && v >= 0.5 && v <= 5) out.ln = v; else notes.push('"ln" must be a line spacing from 0.5 to 5 (1, 1.15, 1.5, 2).'); }
    else if (Number.isFinite(v) && v >= (k === 'fl' ? -720 : 0) && v <= 1440) out[k] = v;
    else notes.push(`"${k}" must be a number of points${k === 'fl' ? '' : ', 0 or more'}.`);
  }
  return out;
}

/* ---------- runs ---------- */

/** A run's properties with `set` applied (see checkRun); null values take the property away. Returns the new <w:rPr> ('' if none are left). */
export function applyRun(rpr, set) {
  const list = props(rpr, 'rPr'), put = putter(list);
  const onoff = (tag, v) => put(tag, v === true ? `<w:${tag}/>` : v === false ? `<w:${tag} w:val="0"/>` : '');
  for (const [k, v] of Object.entries(set)) {
    if (k === 'b') { onoff('b', v); onoff('bCs', v); } else if (k === 'i') { onoff('i', v); onoff('iCs', v); }
    else if (k === 'st') onoff('strike', v); else if (k === 'caps') onoff('caps', v); else if (k === 'sc') onoff('smallCaps', v);
    else if (k === 'u') put('u', v === true ? '<w:u w:val="single"/>' : v === false ? '<w:u w:val="none"/>' : '');
    else if (k === 'va') put('vertAlign', v ? `<w:vertAlign w:val="${v === 'sup' ? 'superscript' : 'subscript'}"/>` : '');
    else if (k === 'ff') put('rFonts', v ? `<w:rFonts w:ascii="${esc(v)}" w:hAnsi="${esc(v)}" w:eastAsia="${esc(v)}" w:cs="${esc(v)}"/>` : '');
    else if (k === 'sz') { const h = Math.round(v * 2); put('sz', v ? `<w:sz w:val="${h}"/>` : ''); put('szCs', v ? `<w:szCs w:val="${h}"/>` : ''); }
    else if (k === 'c') put('color', v ? `<w:color w:val="${HEX.exec(v)[1].toUpperCase()}"/>` : '');
    else if (k === 'hl') { put('highlight', ''); put('shd', v ? `<w:shd w:val="clear" w:color="auto" w:fill="${HEX.exec(v)[1].toUpperCase()}"/>` : ''); }
  }
  return build('rPr', list, RPR_ORDER);
}

const RUN = /<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g;
const TOKENS = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\/>|<w:br(?:\s[^>]*)?\/>/g;

/** The runs of a paragraph: where each is in the XML, its text length and the offset its text starts at in the paragraph. */
function runsOf(px) {
  const out = []; let at = 0;
  for (const m of masked(px).matchAll(RUN)) {
    const xml = px.slice(m.index, m.index + m[0].length), open = /^<w:r(?:\s[^>]*)?>/.exec(xml)[0], body = xml.slice(open.length, -'</w:r>'.length);
    const rpr = /^<w:rPr\s*\/>|^<w:rPr>[\s\S]*?<\/w:rPr>/.exec(body)?.[0] || '', rest = body.slice(rpr.length), toks = [];
    for (const a of rest.matchAll(TOKENS)) {
      if (a[0].startsWith('<w:br') && /w:type="(page|column)"/.test(a[0])) continue;
      toks.push({ s: a.index, e: a.index + a[0].length, t: a[0].startsWith('<w:tab') ? '\t' : a[0].startsWith('<w:br') ? '\n' : unesc(a[1]) });
    }
    const len = toks.reduce((n, t) => n + t.t.length, 0);
    out.push({ start: m.index, end: m.index + m[0].length, open, rpr, rest, toks, len, ts: at });
    at += len;
  }
  return out;
}
/** One run cut in two at character k of its text (0 < k < length): both halves keep the run's properties. */
function cut(run, k) {
  const mk = (rest) => `${run.open}${run.rpr}${rest}</w:r>`, tx = (s) => `<w:t xml:space="preserve">${esc(s)}</w:t>`;
  let n = 0;
  for (const t of run.toks) {
    if (k === n) return [mk(run.rest.slice(0, t.s)), mk(run.rest.slice(t.s))];
    if (k < n + t.t.length) { const j = k - n; return [mk(run.rest.slice(0, t.s) + tx(t.t.slice(0, j))), mk(tx(t.t.slice(j)) + run.rest.slice(t.e))]; } // only text is longer than one character
    n += t.t.length;
  }
  return [mk(run.rest), mk('')];
}
/** XML (a run, or range markers) put between the characters offset-1 and offset of a paragraph, splitting the run it falls inside; at the end when offset is past the text. */
export function insertAt(px, offset, xml) {
  if (/\/>$/.test(px) && !/<\/w:p>$/.test(px)) px = `${px.replace(/\s*\/>$/, '>')}</w:p>`;
  const runs = runsOf(px);
  for (const r of runs) if (offset > r.ts && offset < r.ts + r.len) { const [a, b] = cut(r, offset - r.ts); return px.slice(0, r.start) + a + xml + b + px.slice(r.end); }
  const next = runs.find((r) => r.len > 0 && r.ts >= offset);
  return next ? px.slice(0, next.start) + xml + px.slice(next.start) : px.replace(/<\/w:p>$/, `${xml}</w:p>`);
}
const total = (px) => runsOf(px).reduce((n, r) => n + r.len, 0);
/** The characters of a paragraph from..to, as the runs that hold them given a run of their own; fn turns each one's <w:rPr> into the new one. */
function reshape(px, from, to, fn) {
  for (const r of runsOf(px).reverse()) {
    if (!r.len || r.ts + r.len <= from || r.ts >= to) continue;
    const text = r.toks.map((t) => t.t).join(''), hs = (k) => (k > 0 && k < text.length && text.charCodeAt(k - 1) >= 0xd800 && text.charCodeAt(k - 1) <= 0xdbff ? k - 1 : k);
    const lo = hs(Math.max(from, r.ts) - r.ts), hi = hs(Math.min(to, r.ts + r.len) - r.ts);
    if (hi <= lo) continue;
    let head = '', mid = px.slice(r.start, r.end), tail = '', run = r;
    if (lo > 0) { const [x, y] = cut(run, lo); head = x; mid = y; run = runsOf(y)[0]; }
    if (hi - lo < run.len) { const [x, y] = cut(run, hi - lo); mid = x; tail = y; }
    const m = runsOf(mid)[0];
    px = px.slice(0, r.start) + head + `${m.open}${fn(m.rpr)}${m.rest}</w:r>` + tail + px.slice(r.end);
  }
  return px;
}

/** Give the characters from..to of a paragraph (all of it when they are left out) the run properties in `set`. Returns the new paragraph. */
export function formatText(px, from, to, set) {
  if (/\/>$/.test(px) && !/<\/w:p>$/.test(px)) px = `${px.replace(/\s*\/>$/, '>')}</w:p>`;
  const len = total(px);
  if (from === undefined && to === undefined && len === 0) return markFormat(px, set); // an empty paragraph: its mark carries what the next typing looks like
  const a = Math.max(0, from ?? 0), b = Math.min(len, to ?? len);
  return b > a ? reshape(px, a, b, (rpr) => applyRun(rpr, set)) : px;
}
/** Remove the formatting of the characters from..to (a clean run, as Word's "clear formatting"). */
export function clearText(px, from, to) {
  if (/\/>$/.test(px) && !/<\/w:p>$/.test(px)) px = `${px.replace(/\s*\/>$/, '>')}</w:p>`;
  const len = total(px), a = Math.max(0, from ?? 0), b = Math.min(len, to ?? len);
  return b > a ? reshape(px, a, b, () => '') : px;
}
function markFormat(px, set) {
  const ppr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(px)?.[0] || '', list = props(ppr, 'pPr'), put = putter(list);
  const i = list.findIndex((c) => c.tag === 'rPr'), mark = applyRun(i >= 0 ? list[i].xml : '', set);
  put('rPr', mark); const next = build('pPr', list, PPR_ORDER);
  return ppr ? px.replace(ppr, next) : px.replace(/^(<w:p(?:\s[^>]*)?>)/, `$1${next}`);
}

/* ---------- paragraphs ---------- */

const tw = (pt) => Math.round(pt * 20);
const attrOf = (xml, name) => new RegExp(`w:${name}="([^"]*)"`).exec(xml || '')?.[1];
const withAttrs = (tag, current, set, drop = []) => {
  const a = {}; for (const m of String(current || '').matchAll(/w:([\w]+)="([^"]*)"/g)) if (!drop.includes(m[1])) a[m[1]] = m[2];
  Object.assign(a, set);
  return `<w:${tag}${Object.entries(a).map(([k, v]) => ` w:${k}="${esc(v)}"`).join('')}/>`;
};

/** A paragraph's properties with `set` applied (see checkPara). Returns the paragraph. */
export function setParagraph(px, set) {
  if (/\/>$/.test(px) && !/<\/w:p>$/.test(px)) px = `${px.replace(/\s*\/>$/, '>')}</w:p>`;
  const ppr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(px)?.[0] || '', list = props(ppr, 'pPr'), put = putter(list), cur = (t) => list.find((c) => c.tag === t)?.xml;
  if (set.al) put('jc', `<w:jc w:val="${{ left: 'left', center: 'center', right: 'right', justify: 'both' }[set.al]}"/>`);
  if (set.keepNext !== undefined) put('keepNext', set.keepNext ? '<w:keepNext/>' : '');
  if ('sb' in set || 'sa' in set || 'ln' in set) {
    const a = {}; if ('sb' in set) a.before = tw(set.sb); if ('sa' in set) a.after = tw(set.sa); if ('ln' in set) { a.line = Math.round(set.ln * 240); a.lineRule = 'auto'; }
    put('spacing', withAttrs('spacing', cur('spacing'), a, ['beforeAutospacing', 'afterAutospacing', ...('sb' in set ? ['beforeLines'] : []), ...('sa' in set ? ['afterLines'] : []), ...('ln' in set ? ['lineRule'] : [])]));
  }
  if ('il' in set || 'ir' in set || 'fl' in set) {
    const a = {}, drop = [];
    if ('il' in set) { a.left = tw(set.il); drop.push('start', 'leftChars'); } if ('ir' in set) { a.right = tw(set.ir); drop.push('end', 'rightChars'); }
    if ('fl' in set) { drop.push('firstLine', 'hanging', 'firstLineChars', 'hangingChars'); if (set.fl > 0) a.firstLine = tw(set.fl); else if (set.fl < 0) a.hanging = tw(-set.fl); else a.firstLine = 0; }
    put('ind', withAttrs('ind', cur('ind'), a, drop));
  }
  const next = build('pPr', list, PPR_ORDER);
  return ppr ? px.replace(ppr, next) : px.replace(/^(<w:p(?:\s[^>]*)?>)/, `$1${next}`);
}

/** Move a paragraph's indent one step (36 points) right (+1) or left (-1); in a list it is one level deeper or shallower. */
export function indentStep(px, dir) {
  const ppr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(px)?.[0] || '', num = /<w:numPr>[\s\S]*?<\/w:numPr>/.exec(ppr)?.[0];
  if (num) { const l = Number(/<w:ilvl\s+w:val="(\d+)"/.exec(num)?.[1] || 0), n = Math.min(8, Math.max(0, l + dir)); return n === l ? px : px.replace(num, num.replace(/<w:ilvl\s+w:val="\d+"\/>/, `<w:ilvl w:val="${n}"/>`).replace(/^<w:numPr>(?!<w:ilvl)/, `<w:numPr><w:ilvl w:val="${n}"/>`)); }
  const ind = /<w:ind\s[^>]*\/>/.exec(ppr)?.[0], left = Number(attrOf(ind, 'left') ?? attrOf(ind, 'start') ?? 0) / 20, next = Math.max(0, left + 36 * dir);
  return next === left ? px : setParagraph(px, { il: next });
}

export { PPR_ORDER, RPR_ORDER, build, esc, masked, props, putter, reshape, runsOf, unesc };
