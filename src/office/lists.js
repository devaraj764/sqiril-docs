// Lists and links: the two changes that need more of the package than a paragraph. A list needs numbering definitions (word/numbering.xml), which a
// document may not have yet; a link needs a relationship (word/_rels/document.xml.rels) that names where it goes. Both are added only when needed and
// everything else in those parts is left as it was. `ctx` is { get(name) -> text | undefined, set(name, text) } over the package's parts.

import { PPR_ORDER, build, esc, props, putter, reshape, runsOf, applyRun } from './rich.js';

export const NUM_PART = 'word/numbering.xml', RELS_PART = 'word/_rels/document.xml.rels', TYPES_PART = '[Content_Types].xml';
const NUM_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const open = (px) => (/\/>$/.test(px) && !/<\/w:p>$/.test(px) ? `${px.replace(/\s*\/>$/, '>')}</w:p>` : px);

/* ---------- the package ---------- */

/** A relationship from the document to something, giving its id. The same target is not added twice. */
export function addRel(ctx, type, target, external = false) {
  let xml = ctx.get(RELS_PART) ?? `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
  xml = xml.replace(/<Relationships([^>]*)\/>/, '<Relationships$1></Relationships>');
  const same = [...xml.matchAll(/<Relationship\s[^>]*\/>/g)].map((m) => m[0]).find((r) => r.includes(`Type="${REL}${type}"`) && r.includes(`Target="${esc(target)}"`));
  if (same) return /Id="([^"]+)"/.exec(same)[1];
  const id = `rId${Math.max(0, ...[...xml.matchAll(/Id="rId(\d+)"/g)].map((m) => Number(m[1]))) + 1}`;
  ctx.set(RELS_PART, xml.replace('</Relationships>', `<Relationship Id="${id}" Type="${REL}${type}" Target="${esc(target)}"${external ? ' TargetMode="External"' : ''}/></Relationships>`));
  return id;
}
export function addOverride(ctx, part, type) {
  let xml = ctx.get(TYPES_PART) ?? `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>`;
  if (xml.includes(`PartName="/${part}"`)) return;
  xml = xml.replace(/<Types([^>]*)\/>/, '<Types$1></Types>');
  ctx.set(TYPES_PART, xml.replace('</Types>', `<Override PartName="/${part}" ContentType="${type}"/></Types>`));
}
/** Where each hyperlink relationship goes: { rId: url }. */
export function linkTargets(relsXml) {
  const out = {};
  for (const m of String(relsXml || '').matchAll(/<Relationship\s[^>]*\/>/g)) if (m[0].includes('/relationships/hyperlink"')) { const id = /Id="([^"]+)"/.exec(m[0])?.[1], t = /Target="([^"]*)"/.exec(m[0])?.[1]; if (id && t) out[id] = t.replace(/&amp;/g, '&'); }
  return out;
}

/* ---------- lists ---------- */

const BULLETS = ['\u2022', '\u25E6', '\u25AA'], FORMS = ['decimal', 'lowerLetter', 'lowerRoman'];
const abstract = (id, kind) => `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="hybridMultilevel"/>${Array.from({ length: 9 }, (_, l) =>
  `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="${kind === 'bullet' ? 'bullet' : FORMS[l % 3]}"/><w:lvlText w:val="${kind === 'bullet' ? BULLETS[l % 3] : `%${l + 1}.`}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 + 360 * l}" w:hanging="360"/></w:pPr></w:lvl>`).join('')}</w:abstractNum>`;
const kindsOf = (xml) => new Map([...xml.matchAll(/<w:abstractNum\s[^>]*w:abstractNumId="(\d+)"[^>]*>([\s\S]*?)<\/w:abstractNum>/g)].map((m) => [Number(m[1]), /<w:lvl\s[^>]*w:ilvl="0"[^>]*>[\s\S]*?<w:numFmt\s+w:val="([^"]+)"/.exec(m[2])?.[1] === 'bullet' ? 'bullet' : 'number']));
const numsOf = (xml) => new Map([...xml.matchAll(/<w:num\s[^>]*w:numId="(\d+)"[^>]*>([\s\S]*?)<\/w:num>/g)].map((m) => [Number(m[1]), Number(/<w:abstractNumId\s+w:val="(\d+)"/.exec(m[2])?.[1])]));
const numPrOf = (px) => { const m = /<w:numPr>[\s\S]*?<\/w:numPr>/.exec(/<w:pPr>[\s\S]*?<\/w:pPr>/.exec(px)?.[0] || '')?.[0]; return m ? { numId: Number(/<w:numId\s+w:val="(\d+)"/.exec(m)?.[1] || 0), ilvl: Number(/<w:ilvl\s+w:val="(\d+)"/.exec(m)?.[1] || 0) } : null; };

/** The paragraph as a bullet item, a numbered item (continuing the list the paragraph before it is in, else starting at 1) or a plain paragraph ('none'). `prev` is the paragraph before it. */
export function setList(px, type, ctx, prev = '') {
  px = open(px);
  const ppr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(px)?.[0] || '', list = props(ppr, 'pPr'), put = putter(list);
  const write = (numPr) => { put('numPr', numPr); const next = build('pPr', list, PPR_ORDER); return ppr ? px.replace(ppr, next) : px.replace(/^(<w:p(?:\s[^>]*)?>)/, `$1${next}`); };
  if (type === 'none') return write('');
  let xml = ctx.get(NUM_PART); const fresh = !xml;
  if (fresh) xml = `${HEAD}<w:numbering ${W}></w:numbering>`;
  xml = xml.replace(/<w:numbering([^>]*)\/>/, '<w:numbering$1></w:numbering>');
  const kinds = kindsOf(xml), nums = numsOf(xml), here = numPrOf(px), before = numPrOf(prev);
  if (here?.numId && kinds.get(nums.get(here.numId)) === type) return px;
  let numId = type === 'bullet' ? [...nums].find(([, a]) => kinds.get(a) === 'bullet')?.[0] : before?.numId && kinds.get(nums.get(before.numId)) === 'number' ? before.numId : undefined;
  if (!numId) {
    let abs = [...kinds].find(([, k]) => k === (type === 'bullet' ? 'bullet' : 'number'))?.[0];
    if (abs === undefined) {
      abs = Math.max(-1, ...kinds.keys()) + 1;
      const at = xml.search(/<w:num\s/); xml = at >= 0 ? `${xml.slice(0, at)}${abstract(abs, type)}${xml.slice(at)}` : xml.replace('</w:numbering>', `${abstract(abs, type)}</w:numbering>`);
    }
    numId = Math.max(0, ...nums.keys()) + 1;
    xml = xml.replace('</w:numbering>', `<w:num w:numId="${numId}"><w:abstractNumId w:val="${abs}"/>${type === 'number' ? '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>' : ''}</w:num></w:numbering>`);
  }
  ctx.set(NUM_PART, xml);
  if (fresh) { addOverride(ctx, NUM_PART, NUM_TYPE); addRel(ctx, 'numbering', 'numbering.xml'); }
  return write(`<w:numPr><w:ilvl w:val="${here?.ilvl ?? 0}"/><w:numId w:val="${numId}"/></w:numPr>`);
}

/* ---------- links ---------- */

const URL = /^(https?:\/\/|mailto:)[^\s<>"']{1,2000}$/i;
const SPANNING = ['ins', 'del', 'smartTag', 'sdt', 'sdtContent', 'fldSimple', 'customXml', 'moveFrom', 'moveTo'];
const LINK = /<w:hyperlink\b[^>]*>[\s\S]*?<\/w:hyperlink>/g;

/** Take the links that touch the characters from..to out of the paragraph, leaving their text (and removing the blue and underline a link gets). */
function unlink(px, from, to) {
  const runs = runsOf(px);
  return px.replace(LINK, (m, at) => {
    const inside = runs.filter((r) => r.start >= at && r.end <= at + m.length), a = Math.min(...inside.map((r) => r.ts)), b = Math.max(...inside.map((r) => r.ts + r.len));
    if (inside.length && (b <= from || a >= to)) return m;
    return m.replace(/^<w:hyperlink\b[^>]*>/, '').replace(/<\/w:hyperlink>$/, '').replace(/<w:rPr>[\s\S]*?<\/w:rPr>/g, (rpr) => {
      const blue = /<w:color\s+w:val="0563C1"/i.test(rpr), styled = /<w:rStyle\s+w:val="Hyperlink"/.test(rpr);
      return blue || styled ? applyRun(rpr.replace(/<w:rStyle\s+w:val="Hyperlink"\/>/, ''), { c: null, u: null }) : rpr;
    });
  });
}
const textLength = (px) => runsOf(px).reduce((n, r) => n + r.len, 0);

/** Make the characters from..to (all of the paragraph when left out) a link to `url`; a null or empty url takes the link away instead. Returns the paragraph, or null with a note. */
export function setLink(px, from, to, url, ctx, notes) {
  px = open(px);
  const len = textLength(px), a = Math.max(0, from ?? 0), b = Math.min(len, to ?? len);
  if (url === null || url === '') return unlink(px, a, b);
  const anchor = typeof url === 'string' && url.startsWith('#') ? url.slice(1) : null;
  if (!anchor && (typeof url !== 'string' || !URL.test(url.trim()))) { notes.push('A link must start with http://, https:// or mailto:.'); return null; }
  if (b <= a) { notes.push('Select the words to make into a link.'); return null; }
  px = unlink(px, a, b);
  px = reshape(px, a, b, (rpr) => applyRun(rpr, { c: '#0563C1', u: true }));
  const inside = runsOf(px).filter((r) => r.len && r.ts >= a && r.ts + r.len <= b);
  if (!inside.length) { notes.push('Select the words to make into a link.'); return null; }
  const s = inside[0].start, e = inside[inside.length - 1].end, span = px.slice(s, e);
  for (const t of SPANNING) if ((span.match(new RegExp(`<w:${t}[\\s>]`, 'g')) || []).length !== (span.match(new RegExp(`</w:${t}>`, 'g')) || []).length) { notes.push('That selection cannot be made a link: it crosses a tracked change or a field.'); return null; }
  if (anchor) return `${px.slice(0, s)}<w:hyperlink w:anchor="${esc(anchor)}" w:history="1">${span}</w:hyperlink>${px.slice(e)}`;
  const id = addRel(ctx, 'hyperlink', url.trim(), true); ctx.needR = true;
  return `${px.slice(0, s)}<w:hyperlink r:id="${id}" w:history="1">${span}</w:hyperlink>${px.slice(e)}`;
}
