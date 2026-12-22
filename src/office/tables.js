// Tables: making a new one, and adding or removing a row or a column of one that is there. These change the document's XML around the paragraphs rather
// than inside one, so they are done on their own, one change to a call. A table with merged cells or another table inside it is left alone, because
// adding a column to it correctly needs the merges worked out; that is said, not guessed at.

import { formatCell, headerRow, mergeCells, setColWidth } from './extras.js';
const TBL = /<w:tbl(?:\s[^>]*)?>|<\/w:tbl>/g;
const masked = (xml) => xml.replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, (m) => ' '.repeat(m.length));

/** The width of the text area in twips, from the last section (page minus margins), or 9360 (a letter page with inch margins) when the file does not say. */
export function textWidth(xml) {
  const secs = [...String(xml).matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g)], last = secs[secs.length - 1]?.[0] || '';
  const n = (tag, a) => Number(new RegExp(`<w:${tag}\\s[^>]*w:${a}="(\\d+)"`).exec(last)?.[1]);
  const w = n('pgSz', 'w'), l = n('pgMar', 'left'), r = n('pgMar', 'right');
  return w > 0 && w - (l || 0) - (r || 0) > 1440 ? w - (l || 0) - (r || 0) : 9360;
}

/** A table of rows x cols empty cells with thin borders, filling the width, as the XML to put into the document. */
export function tableXml(rows, cols, width) {
  const w = Math.floor(width / cols), line = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join('');
  const row = `<w:tr>${`<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`.repeat(cols)}</w:tr>`;
  return `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>${line}</w:tblBorders><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${`<w:gridCol w:w="${w}"/>`.repeat(cols)}</w:tblGrid>${row.repeat(rows)}</w:tbl><w:p/>`;
}

/** The outermost table around a position: { start, end }. */
function tableAround(xml, at) {
  const src = masked(xml); let depth = 0, from = 0;
  TBL.lastIndex = 0;
  for (let m; (m = TBL.exec(src)); ) {
    if (m[0].startsWith('</')) { if (--depth === 0 && at >= from && at < m.index + m[0].length) return { start: from, end: m.index + m[0].length }; if (depth < 0) depth = 0; }
    else if (depth++ === 0) from = m.index;
  }
  return null;
}
const cellsOf = (row) => [...row.matchAll(/<w:tc(?:\s[^>]*)?>[\s\S]*?<\/w:tc>/g)].map((m) => ({ start: m.index, end: m.index + m[0].length, xml: m[0] }));
const rowsOf = (tbl) => [...tbl.matchAll(/<w:tr(?:\s[^>]*)?>[\s\S]*?<\/w:tr>/g)].map((m) => ({ start: m.index, end: m.index + m[0].length, xml: m[0] }));
const emptyCell = (cell) => `<w:tc>${/<w:tcPr>[\s\S]*?<\/w:tcPr>/.exec(cell)?.[0] || ''}<w:p/></w:tc>`;

/** Do one change to the table that paragraph `at` (a position in the XML) is in: { op: 'tablerow', where: 'above' | 'below' | 'delete' }, { op: 'tablecol', where: 'left' | 'right' | 'delete' } or { op: 'tabledelete' }. Returns the new XML, or null with a note. */
export function changeTable(xml, at, e, notes) {
  const t = tableAround(xml, at);
  if (!t) { notes.push('That paragraph is not in a table.'); return null; }
  const tbl = xml.slice(t.start, t.end);
  if (e.op === 'cellfmt') return formatCellOp(xml, t, tbl, at, e, notes);
  if (e.op === 'cellmerge') return mergeOp(xml, t, tbl, at, e, notes);
  if (e.op !== 'tabledelete') {
    if ((tbl.match(/<w:tbl[\s>]/g) || []).length > 1) { notes.push('This table has another table inside it, so a row or column cannot be added or removed here.'); return null; }
    if (/<w:gridSpan\b|<w:vMerge\b|<w:hMerge\b/.test(tbl)) { notes.push('This table has merged cells, so a row or column cannot be added or removed here.'); return null; }
  }
  const drop = () => { let out = xml.slice(0, t.start) + xml.slice(t.end); if (/<w:body>\s*(<w:sectPr|<\/w:body>)/.test(out)) out = out.replace('<w:body>', '<w:body><w:p/>'); return out; };
  if (e.op === 'tabledelete') return drop();
  if (e.op === 'colwidth') return widthOp(xml, t, tbl, at, e, notes);
  const rows = rowsOf(tbl), where = e.where, rel = at - t.start;
  const r = rows.findIndex((x) => rel >= x.start && rel < x.end); if (r < 0) { notes.push('That paragraph is not in a table row.'); return null; }
  const cells = cellsOf(rows[r].xml), c = cells.findIndex((x) => rel - rows[r].start >= x.start && rel - rows[r].start < x.end);
  const put = (s) => xml.slice(0, t.start) + s + xml.slice(t.end);
  if (e.op === 'tablerow') {
    if (where === 'delete') return rows.length === 1 ? drop() : put(tbl.slice(0, rows[r].start) + tbl.slice(rows[r].end));
    if (where !== 'above' && where !== 'below') { notes.push('A row change needs where: "above", "below" or "delete".'); return null; }
    const open = /^<w:tr(?:\s[^>]*)?>/.exec(rows[r].xml)[0], trPr = (/<w:trPr>[\s\S]*?<\/w:trPr>/.exec(rows[r].xml)?.[0] || '').replace(/<w:tblHeader\b[^>]*\/>/, '');
    const fresh = `${open}${trPr === '<w:trPr></w:trPr>' ? '' : trPr}${cells.map((x) => emptyCell(x.xml)).join('')}</w:tr>`, at2 = where === 'above' ? rows[r].start : rows[r].end;
    return put(tbl.slice(0, at2) + fresh + tbl.slice(at2));
  }
  if (c < 0) { notes.push('That paragraph is not in a table cell.'); return null; }
  if (where === 'delete' && cells.length === 1) return drop();
  if (where !== 'left' && where !== 'right' && where !== 'delete') { notes.push('A column change needs where: "left", "right" or "delete".'); return null; }
  let out = tbl;
  for (const row of rowsOf(tbl).reverse()) {
    const cs = cellsOf(row.xml); if (cs.length !== cells.length) { notes.push('The rows of this table do not all have the same number of cells, so a column cannot be changed here.'); return null; }
    const x = cs[c], at2 = row.start + (where === 'right' ? x.end : x.start);
    out = out.slice(0, row.start) + row.xml.slice(0, at2 - row.start) + (where === 'delete' ? '' : emptyCell(x.xml)) + row.xml.slice(where === 'delete' ? x.end : at2 - row.start) + out.slice(row.end);
  }
  const grid = /<w:tblGrid>([\s\S]*?)<\/w:tblGrid>/.exec(out);
  if (grid) { const gc = [...grid[1].matchAll(/<w:gridCol\b[^>]*\/>/g)].map((m) => m[0]); if (gc.length === cells.length) { if (where === 'delete') gc.splice(c, 1); else gc.splice(where === 'right' ? c + 1 : c, 0, gc[c]); out = out.replace(grid[0], `<w:tblGrid>${gc.join('')}</w:tblGrid>`); } }
  return put(out);
}

/** The look of cells: { op: 'cellfmt', paragraph, shade: "#RRGGBB" | null, valign: top | center | bottom, scope: cell (default) | row | column | table }. */
function formatCellOp(xml, t, tbl, at, e, notes) {
  const o = {};
  if ('shade' in e) { if (e.shade !== null && !/^#[0-9a-f]{6}$/i.test(String(e.shade))) { notes.push('"shade" must be a colour like "#d9e2f3", or null for none.'); return null; } o.shade = e.shade; }
  if ('valign' in e) { if (e.valign !== null && !['top', 'center', 'bottom'].includes(e.valign)) { notes.push('"valign" must be top, center or bottom.'); return null; } o.valign = e.valign; }
  if (e.header !== undefined && typeof e.header !== 'boolean') { notes.push('"header" must be true or false.'); return null; }
  if (!Object.keys(o).length && e.header === undefined) { notes.push('A cell change needs "shade", "valign" and/or "header".'); return null; }
  const scope = e.scope ?? 'cell';
  if (!['cell', 'row', 'column', 'table'].includes(scope)) { notes.push('"scope" must be cell, row, column or table.'); return null; }
  const rows = rowsOf(tbl), rel = at - t.start, r = rows.findIndex((x) => rel >= x.start && rel < x.end);
  if (r < 0) { notes.push('That paragraph is not in a table row.'); return null; }
  const c = cellsOf(rows[r].xml).findIndex((x) => rel - rows[r].start >= x.start && rel - rows[r].start < x.end);
  if (c < 0) { notes.push('That paragraph is not in a table cell.'); return null; }
  let out = tbl;
  if (e.header !== undefined) { out = out.slice(0, rows[r].start) + headerRow(rows[r].xml, e.header) + out.slice(rows[r].end); if (!Object.keys(o).length) return xml.slice(0, t.start) + out + xml.slice(t.end); return formatCellOp(xml.slice(0, t.start) + out + xml.slice(t.end), { start: t.start, end: t.start + out.length }, out, at, { ...e, header: undefined }, notes); }
  for (let i = rows.length - 1; i >= 0; i--) {
    if ((scope === 'row' && i !== r) || (scope === 'cell' && i !== r)) continue;
    const cs = cellsOf(rows[i].xml); let row = rows[i].xml;
    for (let j = cs.length - 1; j >= 0; j--) {
      if ((scope === 'cell' || scope === 'column') && j !== c) continue;
      row = row.slice(0, cs[j].start) + formatCell(cs[j].xml, o) + row.slice(cs[j].end);
    }
    out = out.slice(0, rows[i].start) + row + out.slice(rows[i].end);
  }
  return xml.slice(0, t.start) + out + xml.slice(t.end);
}

const rowAndCell = (tbl, t, at, notes) => {
  const rows = rowsOf(tbl), rel = at - t.start, r = rows.findIndex((x) => rel >= x.start && rel < x.end);
  if (r < 0) { notes.push('That paragraph is not in a table row.'); return null; }
  const cells = cellsOf(rows[r].xml), c = cells.findIndex((x) => rel - rows[r].start >= x.start && rel - rows[r].start < x.end);
  if (c < 0) { notes.push('That paragraph is not in a table cell.'); return null; }
  return { rows, r, cells, c };
};

/** { op: 'cellmerge', paragraph, count }: this cell and the count - 1 cells to its right become one cell. */
function mergeOp(xml, t, tbl, at, e, notes) {
  if ((tbl.match(/<w:tbl[\s>]/g) || []).length > 1) { notes.push('This table has another table inside it, so cells cannot be merged here.'); return null; }
  const count = e.count === undefined ? 2 : e.count;
  if (!Number.isInteger(count) || count < 2 || count > 20) { notes.push('"count" must be a whole number from 2 up: how many cells become one.'); return null; }
  const at2 = rowAndCell(tbl, t, at, notes); if (!at2) return null;
  const { rows, r, cells, c } = at2;
  if (/<w:vMerge\b|<w:hMerge\b/.test(tbl) || /<w:gridSpan\b/.test(rows[r].xml)) { notes.push('This row already has merged cells, so more cannot be merged here.'); return null; }
  if (c + count > cells.length) { notes.push(`Only ${cells.length - c} cell${cells.length - c === 1 ? '' : 's'} from there to the end of the row: "count" is too big.`); return null; }
  const merged = mergeCells(cells.slice(c, c + count).map((x) => x.xml));
  const row = rows[r].xml.slice(0, cells[c].start) + merged + rows[r].xml.slice(cells[c + count - 1].end);
  return xml.slice(0, t.start) + tbl.slice(0, rows[r].start) + row + tbl.slice(rows[r].end) + xml.slice(t.end);
}

/** { op: 'colwidth', paragraph, width }: the width in points of the column that cell is in. */
function widthOp(xml, t, tbl, at, e, notes) {
  if (!Number.isFinite(e.width) || e.width < 18 || e.width > 1440) { notes.push('"width" must be a number of points, from 18 to 1440.'); return null; }
  const a = rowAndCell(tbl, t, at, notes); if (!a) return null;
  const { c, cells } = a;
  const out = setColWidth(tbl, c, Math.round(e.width * 20), cells.length, rowsOf, cellsOf);
  if (out === null) { notes.push('The rows of this table do not all have the same number of cells, so a column cannot be resized here.'); return null; }
  return xml.slice(0, t.start) + out + xml.slice(t.end);
}
