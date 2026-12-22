// The page of a document: its size, orientation and margins, kept in the last section's <w:sectPr>. Changing them patches that one element.
const SIZES = { letter: [12240, 15840], a4: [11906, 16838], legal: [12240, 20160], a5: [8391, 11906] };
const MARGINS = { narrow: 720, normal: 1440, wide: 2160 };
export const TYPES = { nextPage: 'nextPage', continuous: 'continuous', evenPage: 'evenPage', oddPage: 'oddPage' };
const attr = (x, n) => { const v = new RegExp(`w:${n}="(\\d+)"`).exec(x || '')?.[1]; return v === undefined ? undefined : Number(v); };

/** Check page options: { size: letter | a4 | legal | a5, orientation: portrait | landscape, margins: narrow | normal | wide | { top, right, bottom, left } in points }. Returns [options, notes]. */
export function checkPage(e) {
  const o = {}, notes = [];
  if (e.size !== undefined) { if (SIZES[String(e.size).toLowerCase()]) o.size = String(e.size).toLowerCase(); else notes.push(`Unknown page size ${JSON.stringify(e.size)}: use letter, a4, legal or a5.`); }
  if (e.orientation !== undefined) { if (['portrait', 'landscape'].includes(e.orientation)) o.orientation = e.orientation; else notes.push('"orientation" must be portrait or landscape.'); }
  if (e.margins !== undefined) {
    if (typeof e.margins === 'string' && MARGINS[e.margins]) o.margins = { top: MARGINS[e.margins], right: MARGINS[e.margins], bottom: MARGINS[e.margins], left: MARGINS[e.margins] };
    else if (e.margins && typeof e.margins === 'object' && ['top', 'right', 'bottom', 'left'].every((k) => e.margins[k] === undefined || (Number.isFinite(e.margins[k]) && e.margins[k] >= 0 && e.margins[k] <= 288))) o.margins = Object.fromEntries(Object.entries(e.margins).filter(([k]) => ['top', 'right', 'bottom', 'left'].includes(k)).map(([k, v]) => [k, Math.round(v * 20)]));
    else notes.push('"margins" must be narrow, normal, wide, or { top, right, bottom, left } in points (0 to 288).');
  }
  if (e.type !== undefined) { if (TYPES[e.type]) o.type = e.type; else notes.push('"type" must be nextPage, continuous, evenPage or oddPage.'); }
  if (e.columns !== undefined) { if (Number.isInteger(e.columns) && e.columns >= 1 && e.columns <= 4) o.columns = e.columns; else notes.push('"columns" must be 1, 2, 3 or 4.'); }
  if (!Object.keys(o).length && !notes.length) notes.push('A page change needs size, orientation, margins or columns.');
  return [o, notes];
}

/** The document XML with the last section's page set. */
export function setPage(xml, o) {
  let i = xml.lastIndexOf('<w:sectPr'), j = i < 0 ? -1 : xml.indexOf('</w:sectPr>', i);
  if (i < 0 || j < 0) { xml = xml.replace(/<\/w:body>/, '<w:sectPr></w:sectPr></w:body>'); i = xml.lastIndexOf('<w:sectPr'); j = xml.indexOf('</w:sectPr>', i); }
  const open = /^<w:sectPr\b[^>]*>/.exec(xml.slice(i))[0];
  let inner = xml.slice(i + open.length, j);
  if (o.type) { inner = inner.replace(/<w:type\b[^>]*\/>/, ''); inner = /<w:pgSz\b/.test(inner) ? inner.replace(/<w:pgSz\b/, `<w:type w:val="${o.type}"/><w:pgSz`) : inner + `<w:type w:val="${o.type}"/>`; }
  const sz = /<w:pgSz\b[^>]*\/>/.exec(inner)?.[0] || '', mar = /<w:pgMar\b[^>]*\/>/.exec(inner)?.[0] || '';
  let w = attr(sz, 'w') || 12240, h = attr(sz, 'h') || 15840; const landscape = /w:orient="landscape"/.test(sz);
  if (landscape && w > h) [w, h] = [h, w]; // keep w the short side while deciding
  if (o.size) [w, h] = SIZES[o.size];
  const land = o.orientation ? o.orientation === 'landscape' : landscape;
  const newSz = `<w:pgSz w:w="${land ? h : w}" w:h="${land ? w : h}"${land ? ' w:orient="landscape"' : ''}/>`;
  const m = { top: attr(mar, 'top') ?? 1440, right: attr(mar, 'right') ?? 1440, bottom: attr(mar, 'bottom') ?? 1440, left: attr(mar, 'left') ?? 1440, ...(o.margins || {}) };
  const newMar = `<w:pgMar w:top="${m.top}" w:right="${m.right}" w:bottom="${m.bottom}" w:left="${m.left}" w:header="${attr(mar, 'header') || 708}" w:footer="${attr(mar, 'footer') || 708}" w:gutter="${attr(mar, 'gutter') || 0}"/>`;
  // pgSz and pgMar come after the header and footer references and before the columns, as the schema orders them
  inner = sz ? inner.replace(sz, newSz) : inner.replace(/((?:<w:(?:header|footer)Reference\b[^>]*\/>)*)/, `$1${newSz}`);
  inner = mar ? inner.replace(mar, newMar) : inner.replace(newSz, newSz + newMar);
  if (o.columns) { const cols = `<w:cols w:num="${o.columns}" w:space="720"/>`; inner = /<w:cols\b[^>]*\/>|<w:cols\b[\s\S]*?<\/w:cols>/.test(inner) ? inner.replace(/<w:cols\b[^>]*\/>|<w:cols\b[\s\S]*?<\/w:cols>/, cols) : inner.replace(newMar, newMar + cols); }
  return xml.slice(0, i + open.length) + inner + xml.slice(j);
}
