// Four smaller changes the Copilot needs: bookmarks (a name for a place, so a link can go to it), a table of contents, the look of a table cell, and
// the document's properties (title, author). Each is applied to the XML of one paragraph, one cell or one part; the rest of the file is left as it was.
import { esc, formatText } from './rich.js';

const NAME = /^[A-Za-z_][A-Za-z0-9_]{0,39}$/;
export const validName = (n) => typeof n === 'string' && NAME.test(n);
const open = (px) => (/\/>$/.test(px) && !/<\/w:p>$/.test(px) ? `${px.replace(/\s*\/>$/, '>')}</w:p>` : px);

/** The names of the bookmarks in some XML. */
export const bookmarkNames = (xml) => new Set([...String(xml).matchAll(/<w:bookmarkStart\b[^>]*\sw:name="([^"]*)"/g)].map((m) => m[1]));
/** The next free bookmark id after the ones in some XML. */
export const nextBookmarkId = (xml) => Math.max(-1, ...[...String(xml).matchAll(/<w:bookmarkStart\b[^>]*\sw:id="(\d+)"/g)].map((m) => Number(m[1]))) + 1;

/** A paragraph with everything in it (after its properties) inside a bookmark of that name. */
export function addBookmark(px, name, id) {
  px = open(px);
  const head = /^<w:p(?:\s[^>]*)?>(?:\s*<w:pPr>[\s\S]*?<\/w:pPr>)?/.exec(px)[0];
  return `${head}<w:bookmarkStart w:id="${id}" w:name="${esc(name)}"/>${px.slice(head.length, -'</w:p>'.length)}<w:bookmarkEnd w:id="${id}"/></w:p>`;
}

/**
 * The paragraphs of a table of contents as XML strings: a field (so Word can update it, with page numbers, when the file is opened) whose
 * stored result already lists the headings as links. headings: [{ level, text, mark }] where mark is the bookmark the entry goes to.
 */
export function tocParagraphs(headings, { levels = 3, title = 'Contents', styles = new Set() } = {}) {
  const out = [], hs = headings.filter((h) => h.level <= levels);
  const field = (t) => `<w:r><w:fldChar w:fldCharType="${t}"${t === 'begin' ? ' w:dirty="true"' : ''}/></w:r>`;
  const instr = `<w:r><w:instrText xml:space="preserve"> TOC \\o "1-${levels}" \\h \\z \\u </w:instrText></w:r>`;
  const para = (inner, lvl) => `<w:p><w:pPr>${styles.has(`TOC${lvl}`) ? `<w:pStyle w:val="TOC${lvl}"/>` : ''}<w:ind w:left="${(lvl - 1) * 240}"/></w:pPr>${inner}</w:p>`;
  if (title) out.push(`<w:p><w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t>${esc(title)}</w:t></w:r></w:p>`);
  if (!hs.length) { out.push(para(`${field('begin')}${instr}${field('separate')}<w:r><w:t>No headings yet: give a paragraph a heading style, then update this table.</w:t></w:r>${field('end')}`, 1)); return out; }
  hs.forEach((h, i) => {
    const entry = `<w:hyperlink w:anchor="${esc(h.mark)}" w:history="1"><w:r><w:t xml:space="preserve">${esc(h.text)}</w:t></w:r></w:hyperlink>`;
    out.push(para(`${i === 0 ? `${field('begin')}${instr}${field('separate')}` : ''}${entry}${i === hs.length - 1 ? field('end') : ''}`, h.level));
  });
  return out;
}

/** The cell XML with its look changed: { shade: "#RRGGBB" | null, valign: top | center | bottom }. */
export function formatCell(cell, o) {
  let pr = /^<w:tc(?:\s[^>]*)?>(<w:tcPr>[\s\S]*?<\/w:tcPr>)?/.exec(cell)[1] || '<w:tcPr></w:tcPr>';
  // the order in a cell's properties: ... borders, shd, noWrap, tcMar, textDirection, tcFitText, vAlign ...
  if ('shade' in o) { pr = pr.replace(/<w:shd\b[^>]*\/>/, ''); if (o.shade) pr = pr.replace(/(<w:vAlign\b|<w:noWrap\b|<w:tcMar\b|<w:textDirection\b|<w:tcFitText\b|<w:hideMark\b|<\/w:tcPr>)/, `<w:shd w:val="clear" w:color="auto" w:fill="${o.shade.slice(1).toUpperCase()}"/>$1`); }
  if ('valign' in o) { pr = pr.replace(/<w:vAlign\b[^>]*\/>/, ''); if (o.valign) pr = pr.replace(/(<w:hideMark\b|<\/w:tcPr>)/, `<w:vAlign w:val="${o.valign}"/>$1`); }
  return cell.replace(/^(<w:tc(?:\s[^>]*)?>)(<w:tcPr>[\s\S]*?<\/w:tcPr>)?/, (_, a) => a + pr);
}

/** The core properties part with the given title, subject, author and keywords set (the others stay). */
export function setProps(xml, o) {
  const NS = { title: 'dc:title', subject: 'dc:subject', author: 'dc:creator', keywords: 'cp:keywords', description: 'dc:description' };
  let out = xml || '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"></cp:coreProperties>';
  out = out.replace(/<cp:coreProperties([^>]*)\/>/, '<cp:coreProperties$1></cp:coreProperties>');
  for (const [k, tag] of Object.entries(NS)) {
    if (typeof o[k] !== 'string') continue;
    out = out.replace(new RegExp(`<${tag}(?:\\s[^>]*)?(?:/>|>[\\s\\S]*?</${tag}>)`), '');
    if (o[k]) out = out.replace('</cp:coreProperties>', `<${tag}>${esc(o[k])}</${tag}></cp:coreProperties>`);
  }
  return out;
}

/** A table row with its text bold and marked as the header row (repeated at the top of each page), or back to ordinary. */
export function headerRow(row, on) {
  let out = row.replace(/<w:p\b[^>]*?(?:\/>|>[\s\S]*?<\/w:p>)/g, (px) => formatText(px, undefined, undefined, { b: on ? true : null }));
  out = out.replace(/<w:tblHeader\b[^>]*\/>/g, '');
  if (on) out = /<w:trPr>/.test(out) ? out.replace('<w:trPr>', '<w:trPr><w:tblHeader/>') : out.replace(/^(<w:tr(?:\s[^>]*)?>(?:<w:tblPrEx>[\s\S]*?<\/w:tblPrEx>)?)/, '$1<w:trPr><w:tblHeader/></w:trPr>');
  return out.replace('<w:trPr></w:trPr>', '');
}

const widthOf = (cell) => Number(/<w:tcW\b[^>]*\sw:w="(\d+)"/.exec(cell)?.[1] || 0);
/** Cells joined into one that spans them: the first one's look, the widths added, every paragraph that has something in it. */
export function mergeCells(cells) {
  const open = /^<w:tc(?:\s[^>]*)?>/.exec(cells[0])[0], total = cells.reduce((a, x) => a + widthOf(x), 0);
  let pr = /<w:tcPr>[\s\S]*?<\/w:tcPr>/.exec(cells[0])?.[0] || '<w:tcPr></w:tcPr>';
  pr = pr.replace(/<w:gridSpan\b[^>]*\/>/, '');
  const span = `<w:gridSpan w:val="${cells.length}"/>`;
  if (total) pr = /<w:tcW\b[^>]*\/>/.test(pr) ? pr.replace(/<w:tcW\b[^>]*\/>/, `<w:tcW w:w="${total}" w:type="dxa"/>${span}`) : pr.replace('<w:tcPr>', `<w:tcPr><w:tcW w:w="${total}" w:type="dxa"/>${span}`);
  else pr = pr.replace('<w:tcPr>', `<w:tcPr>${span}`);
  const paras = cells.flatMap((x) => [...x.matchAll(/<w:p\b[^>]*?(?:\/>|>[\s\S]*?<\/w:p>)/g)].map((m) => m[0]));
  const full = paras.filter((p) => /<w:t[\s>]/.test(p) || /<w:drawing\b/.test(p));
  return `${open}${pr}${(full.length ? full : [paras[0] || '<w:p/>']).join('')}</w:tc>`;
}

/** The table XML with column c made `tw` twips wide (the grid and every row's cell). null if the rows do not match the grid. */
export function setColWidth(tbl, c, tw, ncells, rowsOf, cellsOf) {
  let out = tbl;
  for (const row of rowsOf(tbl).reverse()) {
    const cs = cellsOf(row.xml); if (cs.length !== ncells) return null;
    const x = cs[c].xml, nx = /<w:tcW\b[^>]*\/>/.test(x) ? x.replace(/<w:tcW\b[^>]*\/>/, `<w:tcW w:w="${tw}" w:type="dxa"/>`) : /<w:tcPr>/.test(x) ? x.replace('<w:tcPr>', `<w:tcPr><w:tcW w:w="${tw}" w:type="dxa"/>`) : x.replace(/^(<w:tc(?:\s[^>]*)?>)/, `$1<w:tcPr><w:tcW w:w="${tw}" w:type="dxa"/></w:tcPr>`);
    out = out.slice(0, row.start) + row.xml.slice(0, cs[c].start) + nx + row.xml.slice(cs[c].end) + out.slice(row.end);
  }
  const grid = /<w:tblGrid>([\s\S]*?)<\/w:tblGrid>/.exec(out);
  if (grid) { const gc = [...grid[1].matchAll(/<w:gridCol\b[^>]*\/>/g)].map((m) => m[0]); if (gc.length === ncells) { gc[c] = `<w:gridCol w:w="${tw}"/>`; out = out.replace(grid[0], `<w:tblGrid>${gc.join('')}</w:tblGrid>`); } }
  // a table that was told to fill the page would stretch the column back: fixed widths now
  return out.replace(/<w:tblW\b[^>]*\/>/, '<w:tblW w:w="0" w:type="auto"/>');
}
