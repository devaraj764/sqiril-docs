// Footnotes and comments. Each lives in a part of its own (word/footnotes.xml, word/comments.xml) and is joined to the text by markers in the paragraph:
// a footnote by a reference run at the spot the note is for, a comment by a start and an end marker around the words it is about, and a reference run.
// Everything here patches XML text and leaves the rest of the file as it was.
import { addOverride, addRel } from './lists.js';
import { insertAt, runsOf } from './rich.js';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"', HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const FN = 'word/footnotes.xml', CM = 'word/comments.xml';
const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unesc = (s) => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
const clean = (s) => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '');
const textOf = (xml) => [...xml.matchAll(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g)].map((p) => [...p[0].matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\/>|<w:br\s*\/>/g)].map((t) => (t[0].startsWith('<w:t') && t[1] !== undefined ? unesc(t[1]) : t[0].startsWith('<w:tab') ? '\t' : '\n')).join('')).join('\n');
const MAX_NOTE = 4000;

/** The footnotes and comments of a document: { footnotes: [{ id, text }], comments: [{ id, author, date, text }] }. */
export function readNotes(all) {
  const get = (n) => (all[n] ? all[n].toString('utf8') : '');
  const footnotes = [...get(FN).matchAll(/<w:footnote\b([^>]*)>([\s\S]*?)<\/w:footnote>/g)].filter((m) => !/w:type="/.test(m[1])).map((m) => ({ id: Number(/w:id="(-?\d+)"/.exec(m[1])?.[1]), text: textOf(m[2]).replace(/^ /, '') })).filter((f) => Number.isInteger(f.id));
  const comments = [...get(CM).matchAll(/<w:comment\b([^>]*)>([\s\S]*?)<\/w:comment>/g)].map((m) => ({ id: Number(/w:id="(\d+)"/.exec(m[1])?.[1]), author: unesc(/w:author="([^"]*)"/.exec(m[1])?.[1] || ''), date: /w:date="([^"]*)"/.exec(m[1])?.[1] || '', text: textOf(m[2]) })).filter((c) => Number.isInteger(c.id));
  return { footnotes, comments };
}

/** Where the markers of a paragraph sit, as character offsets: { fn: [{ id, at }], cm: [{ id, from, to }] }. */
export function marksOf(px) {
  const runs = runsOf(px), fn = [], cm = [];
  for (const r of runs) { const m = /<w:footnoteReference\s+w:id="(\d+)"/.exec(r.rest); if (m) fn.push({ id: Number(m[1]), at: r.ts }); }
  const offset = (pos) => runs.filter((r) => r.end <= pos).reduce((n, r) => n + r.len, 0);
  for (const s of px.matchAll(/<w:commentRangeStart\s+w:id="(\d+)"\s*\/>/g)) {
    const e = new RegExp(`<w:commentRangeEnd\\s+w:id="${s[1]}"\\s*/>`).exec(px); if (!e) continue;
    cm.push({ id: Number(s[1]), from: offset(s.index), to: offset(e.index) });
  }
  return { fn, cm };
}

const nextId = (xml, tag, min) => Math.max(min - 1, ...[...xml.matchAll(new RegExp(`<w:${tag}\\b[^>]*w:id="(-?\\d+)"`, 'g'))].map((m) => Number(m[1]))) + 1;

function footnotesPart(ctx) {
  let xml = ctx.get(FN);
  if (xml) return xml;
  const sep = (type, id, inner) => `<w:footnote w:type="${type}" w:id="${id}"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r>${inner}</w:r></w:p></w:footnote>`;
  xml = `${HEAD}<w:footnotes ${W}>${sep('separator', -1, '<w:separator/>')}${sep('continuationSeparator', 0, '<w:continuationSeparator/>')}</w:footnotes>`;
  ctx.set(FN, xml); addOverride(ctx, FN, 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml'); addRel(ctx, 'footnotes', 'footnotes.xml');
  return xml;
}
function commentsPart(ctx) {
  let xml = ctx.get(CM);
  if (xml) return xml;
  xml = `${HEAD}<w:comments ${W}></w:comments>`;
  ctx.set(CM, xml); addOverride(ctx, CM, 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'); addRel(ctx, 'comments', 'comments.xml');
  return xml;
}
const body = (text) => clean(text).split('\n').slice(0, 30).map((l) => (l ? `<w:r><w:t xml:space="preserve">${esc(l)}</w:t></w:r>` : '')).join('');

/** A footnote at character `at` of the paragraph: { px, id }, or a sentence when it cannot. */
export function addFootnote(ctx, px, at, text) {
  if (String(text).length > MAX_NOTE) return `A footnote is at most ${MAX_NOTE} characters.`;
  const xml = footnotesPart(ctx), id = nextId(xml, 'footnote', 1);
  const note = `<w:footnote w:id="${id}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>${text ? `<w:r><w:t xml:space="preserve"> </w:t></w:r>${body(text)}` : ''}</w:p></w:footnote>`;
  ctx.set(FN, xml.replace('</w:footnotes>', `${note}</w:footnotes>`));
  return { px: insertAt(px, at, `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`), id };
}
/** Replace the text of footnote `id`; a sentence when there is no such note or it has more than one paragraph. */
export function setFootnote(ctx, id, text) {
  const xml = ctx.get(FN) || '', m = new RegExp(`<w:footnote\\b(?![^>]*w:type=)[^>]*w:id="${id}"[^>]*>([\\s\\S]*?)</w:footnote>`).exec(xml);
  if (!m) return `There is no footnote ${id}.`;
  if (String(text).length > MAX_NOTE) return `A footnote is at most ${MAX_NOTE} characters.`;
  if ((m[1].match(/<w:p[\s>]/g) || []).length !== 1) return `Footnote ${id} has more than one paragraph, which only Word can edit safely.`;
  const p = /^(<w:p(?:\s[^>]*)?>(?:<w:pPr>[\s\S]*?<\/w:pPr>)?)([\s\S]*)<\/w:p>$/.exec(m[1].trim()); if (!p) return `Footnote ${id} could not be read.`;
  const ref = /<w:r(?:\s[^>]*)?>(?:(?!<\/w:r>)[\s\S])*?<w:footnoteRef\s*\/>[\s\S]*?<\/w:r>/.exec(p[2])?.[0] || '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>';
  ctx.set(FN, xml.replace(m[0], m[0].replace(m[1], `${p[1]}${ref}${text ? `<w:r><w:t xml:space="preserve"> </w:t></w:r>${body(text)}` : ''}</w:p>`))); return null;
}
/** Take footnote `id` out of the notes; the caller takes its reference out of the text with `stripRefs`. */
export function removeFootnote(ctx, id) {
  const xml = ctx.get(FN) || '', re = new RegExp(`<w:footnote\\b(?![^>]*w:type=)[^>]*w:id="${id}"[^>]*>[\\s\\S]*?</w:footnote>`);
  if (!re.test(xml)) return false; ctx.set(FN, xml.replace(re, '')); return true;
}
const RUN_WITH = (inner) => new RegExp(`<w:r(?:\\s[^>]*)?>(?:(?!<\\/w:r>)[\\s\\S])*?${inner}[\\s\\S]*?<\\/w:r>`, 'g');
/** The paragraph without the markers of a footnote (kind 'fn') or a comment (kind 'cm') with this id. */
export function stripMarks(px, kind, id) {
  if (kind === 'fn') return px.replace(RUN_WITH(`<w:footnoteReference\\s+w:id="${id}"\\s*/>`), '');
  return px.replace(new RegExp(`<w:commentRange(?:Start|End)\\s+w:id="${id}"\\s*/>`, 'g'), '').replace(RUN_WITH(`<w:commentReference\\s+w:id="${id}"\\s*/>`), '');
}

/** A comment on characters from..to of the paragraph: { px, id }, or a sentence. */
export function addComment(ctx, px, from, to, { text, author = 'You', date }) {
  if (!(to > from)) return 'A comment needs some words to be about (from and to, or find).';
  if (String(text).length > MAX_NOTE) return `A comment is at most ${MAX_NOTE} characters.`;
  const xml = commentsPart(ctx), id = nextId(xml, 'comment', 0), when = date || new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  const who = clean(author).slice(0, 60) || 'You', initials = who.split(/\s+/).map((w) => w[0]).join('').slice(0, 4).toUpperCase();
  ctx.set(CM, xml.replace('</w:comments>', `<w:comment w:id="${id}" w:author="${esc(who)}" w:date="${esc(when)}" w:initials="${esc(initials)}"><w:p>${body(text) || '<w:r><w:t/></w:r>'}</w:p></w:comment></w:comments>`));
  let next = insertAt(px, to, `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`);
  next = insertAt(next, from, `<w:commentRangeStart w:id="${id}"/>`);
  return { px: next, id };
}
export function removeComment(ctx, id) {
  const xml = ctx.get(CM) || '', re = new RegExp(`<w:comment\\b[^>]*w:id="${id}"[^>]*>[\\s\\S]*?</w:comment>`);
  if (!re.test(xml)) return false; ctx.set(CM, xml.replace(re, '')); return true;
}
