// The page header and footer (the "default" ones, which show on every page unless the file says otherwise): reading their text, and replacing it.
// A header or footer is its own part (word/header1.xml, word/footer1.xml), joined to the section by a reference in the document's last <w:sectPr>.
// The text uses {page} and {pages} for the page number and the page count, which Word fills in when it shows or prints the page.
import { addRel, RELS_PART, TYPES_PART } from './lists.js';

const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const unesc = (s) => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"', R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const KIND = {
  header: { root: 'hdr', ref: 'headerReference', ct: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml' },
  footer: { root: 'ftr', ref: 'footerReference', ct: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml' },
};
const JC = { left: 'left', start: 'left', center: 'center', right: 'right', end: 'right', both: 'justify', distribute: 'justify' };
const lastSect = (xml) => { const i = xml.lastIndexOf('<w:sectPr'); if (i < 0) return null; const j = xml.indexOf('</w:sectPr>', i); return j < 0 ? null : { start: i, end: j + '</w:sectPr>'.length }; };

/** The part (its name and XML) that is the default header or footer, or null. */
function find(all, xml, kind) {
  const sect = lastSect(xml); if (!sect) return null;
  const sx = xml.slice(sect.start, sect.end);
  const refs = [...sx.matchAll(new RegExp(`<w:${KIND[kind].ref}\\b[^>]*>`, 'g'))].map((m) => m[0]);
  const ref = refs.find((r) => /w:type="default"/.test(r)); const id = ref && /\br:id="([^"]+)"/.exec(ref)?.[1]; if (!id) return null;
  const rel = [...String(all['word/_rels/document.xml.rels'] || '').matchAll(/<Relationship\s[^>]*\/>/g)].map((m) => m[0]).find((r) => new RegExp(`\\bId="${id}"`).test(r));
  const t = rel && /\bTarget="([^"]+)"/.exec(rel)?.[1]; if (!t) return null;
  const name = t.startsWith('/') ? t.slice(1) : `word/${t}`; return all[name] ? { name, xml: all[name].toString('utf8') } : null;
}

/** The text of a header or footer paragraph, with {page} and {pages} where the fields are. */
function textOfParagraph(px) {
  let out = '', field = null, skipping = false;
  for (const m of px.matchAll(/<w:fldSimple\b([^>]*)>[\s\S]*?<\/w:fldSimple>|<w:fldChar\b[^>]*w:fldCharType="(begin|separate|end)"[^>]*\/>|<w:instrText\b[^>]*>([\s\S]*?)<\/w:instrText>|<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\/>/g)) {
    const tok = (instr) => (/^\s*PAGE\b/i.test(instr) ? '{page}' : /^\s*NUMPAGES\b/i.test(instr) ? '{pages}' : '');
    if (m[0].startsWith('<w:fldSimple')) out += tok(unesc(/w:instr="([^"]*)"/.exec(m[1])?.[1] || ''));
    else if (m[2] === 'begin') { field = ''; skipping = false; } else if (m[2] === 'separate') { out += tok(field || ''); skipping = true; } else if (m[2] === 'end') { field = null; skipping = false; }
    else if (m[3] !== undefined) { if (field !== null) field += unesc(m[3]); }
    else if (m[4] !== undefined) { if (!skipping) out += unesc(m[4]); } else if (m[0] === '<w:tab/>' && !skipping) out += '\t';
  }
  return out;
}

/** { exists, simple, text, al } for the default header or footer: simple means only paragraphs of text (no table or picture), which can be replaced safely. */
export function readHeadFoot(all, xml, kind) {
  const part = find(all, xml, kind); if (!part) return { exists: false, simple: true, text: '', al: 'left' };
  const ps = [...part.xml.matchAll(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>|<w:p(?:\s[^>]*)?\/>/g)].map((m) => m[0]);
  const al = JC[/<w:jc\s+w:val="([^"]+)"/.exec(ps[0] || '')?.[1] || 'left'] || 'left';
  return { exists: true, simple: !/<w:tbl\b|<w:drawing|<w:pict|<mc:AlternateContent|<w:sdt\b/.test(part.xml), text: ps.map(textOfParagraph).join('\n'), al };
}

function paragraphs(text, al, templatePpr, templateRpr) {
  const lines = String(text).replace(/\r/g, '').split('\n').slice(0, 20);
  const ppr = (() => { let p = templatePpr || ''; if (al) { p = p.replace(/<w:jc\s[^>]*\/>/, ''); const jc = `<w:jc w:val="${al === 'justify' ? 'both' : al}"/>`; p = p ? p.replace('</w:pPr>', `${jc}</w:pPr>`) : `<w:pPr>${jc}</w:pPr>`; } return p; })();
  return lines.map((line) => {
    const runs = line.split(/(\{pages?\})/).map((piece) => {
      if (piece === '{page}' || piece === '{pages}') return `<w:fldSimple w:instr=" ${piece === '{page}' ? 'PAGE' : 'NUMPAGES'} "><w:r>${templateRpr || ''}<w:t>1</w:t></w:r></w:fldSimple>`;
      return piece ? `<w:r>${templateRpr || ''}<w:t xml:space="preserve">${esc(piece.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, ''))}</w:t></w:r>` : '';
    }).join('');
    return `<w:p>${ppr}${runs}</w:p>`;
  }).join('');
}

/**
 * Set the text of the default header or footer, creating it when the document has none. `ctx` is the package ({ get, set, names }). Returns { note }
 * (why it cannot: a header with a table or picture is left alone), { done } when an existing part was rewritten, or { ref } when a new part was made:
 * the reference the document's last section needs, which the caller adds. al: left | center | right | justify (optional).
 */
export function writeHeadFoot(ctx, all, xml, kind, text, al) {
  const k = KIND[kind], part = find(all, xml, kind);
  if (part) {
    if (!readHeadFoot(all, xml, kind).simple) return { note: `The ${kind} has a table or a picture in it, which only Word can edit safely: it was left as it is.` };
    const m = /^([\s\S]*?<w:(?:hdr|ftr)\b[^>]*>)([\s\S]*?)(<\/w:(?:hdr|ftr)>\s*)$/.exec(part.xml); if (!m) return { note: `The ${kind} could not be read, so it was left as it is.` };
    const first = /<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/.exec(m[2])?.[0] || '';
    const ppr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(first)?.[0] || '', rpr = /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/.exec(first)?.[0] || '')?.[0] || '';
    ctx.set(part.name, m[1] + paragraphs(text, al, ppr, rpr) + m[3]); return { done: true };
  }
  const n = Math.max(0, ...ctx.names().map((x) => Number(new RegExp(`^word/${kind}(\\d+)\\.xml$`).exec(x)?.[1] || 0))) + 1, name = `word/${kind}${n}.xml`;
  ctx.set(name, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:${k.root} ${W} ${R}>${paragraphs(text, al)}</w:${k.root}>`);
  let types = ctx.get(TYPES_PART) ?? '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>';
  types = types.replace(/<Types([^>]*)\/>/, '<Types$1></Types>');
  if (!types.includes(`PartName="/${name}"`)) ctx.set(TYPES_PART, types.replace('</Types>', `<Override PartName="/${name}" ContentType="${k.ct}"/></Types>`));
  const rid = addRel(ctx, kind, `${kind}${n}.xml`);
  ctx.needR = true;
  return { ref: `<w:${k.ref} w:type="default" r:id="${rid}"/>` };
}

/** The document XML with these references (from writeHeadFoot) put at the start of its last section, or in a new one at the end of the body. */
export function addRefs(xml, refs) {
  if (!refs.length) return xml;
  const sect = lastSect(xml), add = refs.join('');
  if (sect) return xml.slice(0, sect.start) + xml.slice(sect.start, sect.end).replace(/^(<w:sectPr\b[^>]*>)/, `$1${add}`) + xml.slice(sect.end);
  return xml.replace(/<\/w:body>/, `<w:sectPr>${add}</w:sectPr></w:body>`);
}
