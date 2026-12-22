// Suggestions (tracked changes): an edit made as a suggestion is marked as an insertion (<w:ins>) or a deletion (<w:del>) by an author, so the
// person can accept or reject each one, as in Word. The text the tools read is the text with every suggestion accepted (deleted text is not shown).
import { esc, insertAt, reshape, runsOf } from './rich.js';

const open = (px) => (/\/>$/.test(px) && !/<\/w:p>$/.test(px) ? `${px.replace(/\s*\/>$/, '>')}</w:p>` : px);

/** The next free suggestion id after the ones in some XML. */
export const nextTrackId = (xml) => Math.max(900, ...[...String(xml).matchAll(/<w:(?:ins|del)\b[^>]*\sw:id="(\d+)"/g)].map((m) => Number(m[1]))) + 1;

/** { next(): the attributes for one suggestion } for an author. */
export function tracker(xml, author = 'Copilot', now = new Date()) {
  let id = nextTrackId(xml); const date = now.toISOString().replace(/\.\d+Z$/, 'Z');
  return { notes: [], attrs: () => `w:id="${id++}" w:author="${esc(author)}" w:date="${date}"` };
}

const balanced = (xml, tag) => (xml.match(new RegExp(`<w:${tag}[\\s>]`, 'g')) || []).length === (xml.match(new RegExp(`</w:${tag}>`, 'g')) || []).length;
const asDeleted = (xml) => xml.replace(/<w:t(\s[^>]*)?>/g, '<w:delText xml:space="preserve">').replace(/<\/w:t>/g, '</w:delText>');
const plainAgain = (xml) => xml.replace(/<w:delText(\s[^>]*)?>/g, '<w:t xml:space="preserve">').replace(/<\/w:delText>/g, '</w:t>');

/**
 * The paragraph with the characters from..to marked as deleted and `ins` inserted where they were, as suggestions. null (with a note) when the
 * words lie in something that cannot be suggested over (a link, a field, another suggestion).
 */
export function trackedText(px, from, to, ins, track) {
  px = open(px);
  let at = from;
  if (to > from) {
    px = reshape(px, from, to, (rpr) => rpr);
    const inside = runsOf(px).filter((r) => r.len && r.ts >= from && r.ts + r.len <= to);
    if (!inside.length) { track.notes.push('That text cannot be changed as a suggestion.'); return null; }
    const s = inside[0].start, e = inside[inside.length - 1].end, span = px.slice(s, e);
    if (!['hyperlink', 'ins', 'del', 'fldSimple', 'smartTag'].every((t) => balanced(span, t)) || /<w:fldChar|<w:ins\b|<w:del\b/.test(span)) { track.notes.push('That text is inside a link, a field or another suggestion, so it cannot be changed as a suggestion.'); return null; }
    const wrapped = `<w:del ${track.attrs()}>${asDeleted(span)}</w:del>`;
    px = px.slice(0, s) + wrapped + px.slice(e); at = -1;
    if (ins) { const k = s + wrapped.length; return px.slice(0, k) + insRun(px, from, ins, track) + px.slice(k); }
    return px;
  }
  return insertAt(px, at, insRun(px, from, ins, track));
}

/** The XML of an inserted run, with the look of the text just before the place (else the first run). */
function insRun(px, offset, ins, track) {
  const runs = runsOf(px).filter((r) => r.len), prev = runs.filter((r) => r.ts < offset).pop() || runs[0];
  const text = String(ins).split(/(\t|\n)/).map((x) => (x === '\t' ? '<w:tab/>' : x === '\n' ? '<w:br/>' : x ? `<w:t xml:space="preserve">${esc(x)}</w:t>` : '')).join('');
  return `<w:ins ${track.attrs()}><w:r>${prev?.rpr || ''}${text}</w:r></w:ins>`;
}

/** Mark a paragraph's mark (the end of the paragraph) as inserted or deleted: kind is 'ins' or 'del'. */
export function markParagraph(px, kind, track) {
  px = open(px);
  const tag = `<w:${kind} ${track.attrs()}/>`;
  if (/<w:pPr>/.test(px)) {
    if (/<w:pPr>[\s\S]*?<w:rPr>/.test(px.slice(0, px.indexOf('</w:pPr>')))) return px.replace(/(<w:pPr>[\s\S]*?<w:rPr>)/, `$1${tag}`);
    return px.replace(/(<w:sectPr\b|<w:pPrChange\b|<\/w:pPr>)/, `<w:rPr>${tag}</w:rPr>$1`);
  }
  return px.replace(/^(<w:p(?:\s[^>]*)?>)/, `$1<w:pPr><w:rPr>${tag}</w:rPr></w:pPr>`);
}

/** The whole paragraph deleted as a suggestion: every run in it and its mark. */
export function trackedDelete(px, track) {
  px = open(px);
  const runs = runsOf(px).filter((r) => r.len);
  if (runs.length) {
    const s = runs[0].start, e = runs[runs.length - 1].end, span = px.slice(s, e);
    if (!['hyperlink', 'ins', 'del', 'fldSimple', 'smartTag'].every((t) => balanced(span, t)) || /<w:fldChar|<w:ins\b|<w:del\b/.test(span)) { track.notes.push('That paragraph has a link, a field or another suggestion in it, so it cannot be deleted as a suggestion.'); return null; }
    px = px.slice(0, s) + `<w:del ${track.attrs()}>${asDeleted(span)}</w:del>` + px.slice(e);
  }
  return markParagraph(px, 'del', track);
}

/** A new paragraph (XML) as a suggestion: its runs inside an insertion and its mark inserted. */
export function trackedParagraph(px, track) {
  px = open(px);
  const runs = runsOf(px).filter((r) => r.len);
  if (runs.length) { const s = runs[0].start, e = runs[runs.length - 1].end; px = px.slice(0, s) + `<w:ins ${track.attrs()}>${px.slice(s, e)}</w:ins>` + px.slice(e); }
  return markParagraph(px, 'ins', track);
}

/** The suggestions in a document's paragraphs: [{ id, kind: 'insertion' | 'deletion' | 'new paragraph' | 'deleted paragraph', author, date, text, paragraph }]. */
export function suggestionsOf(paras) {
  const out = [];
  paras.forEach((px, i) => {
    for (const m of px.matchAll(/<w:(ins|del)\b((?:[^>/]|\/(?!>))*)>([\s\S]*?)<\/w:\1>/g)) {
      const a = (n) => new RegExp(`w:${n}="([^"]*)"`).exec(m[2])?.[1] || '';
      const text = [...m[3].matchAll(/<w:(?:t|delText)(?:\s[^>]*)?>([\s\S]*?)<\/w:(?:t|delText)>/g)].map((x) => x[1]).join('').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
      out.push({ id: Number(a('id')), kind: m[1] === 'ins' ? 'insertion' : 'deletion', author: a('author'), date: a('date'), text, paragraph: i });
    }
    for (const m of px.matchAll(/<w:rPr>\s*<w:(ins|del)\b([^>]*)\/>/g)) {
      if (!/<w:pPr>[\s\S]*<w:rPr>\s*<w:(?:ins|del)\b/.test(px.slice(0, px.indexOf('</w:pPr>') + 8))) continue;
      const a = (n) => new RegExp(`w:${n}="([^"]*)"`).exec(m[2])?.[1] || '';
      out.push({ id: Number(a('id')), kind: m[1] === 'ins' ? 'new paragraph' : 'deleted paragraph', author: a('author'), date: a('date'), text: '', paragraph: i });
    }
  });
  return out.filter((x, k) => out.findIndex((y) => y.id === x.id && y.kind === x.kind) === k);
}

/**
 * Accept or reject suggestions in one paragraph (all of them, or the one with `id`). Returns { px, drop }: drop is true when the paragraph itself
 * goes away (a new paragraph that was rejected, or a deleted one that was accepted) and there is nothing left in it.
 */
export function resolveIn(px, accept, id) {
  px = open(px); let drop = false, changed = false;
  const mine = (attrs) => id === undefined || new RegExp(`w:id="${id}"`).test(attrs);
  px = px.replace(/<w:ins\b((?:[^>/]|\/(?!>))*)>([\s\S]*?)<\/w:ins>/g, (all, a, inner) => { if (!mine(a)) return all; changed = true; return accept ? inner : ''; });
  px = px.replace(/<w:del\b((?:[^>/]|\/(?!>))*)>([\s\S]*?)<\/w:del>/g, (all, a, inner) => { if (!mine(a)) return all; changed = true; return accept ? '' : plainAgain(inner); });
  px = px.replace(/(<w:pPr>[\s\S]*?<w:rPr>\s*)<w:(ins|del)\b([^>]*)\/>/, (all, pre, kind, a) => {
    if (!mine(a)) return all; changed = true;
    if ((kind === 'ins') === !accept || (kind === 'del') === accept) drop = true; // rejected insertion, accepted deletion
    return pre;
  });
  px = px.replace(/<w:rPr>\s*<\/w:rPr>/g, '').replace(/<w:pPr>\s*<\/w:pPr>/g, '');
  if (drop && runsOf(px).some((r) => r.len)) drop = false; // something is still in it: keep the paragraph
  return { px, drop, changed };
}
