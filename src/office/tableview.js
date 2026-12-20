// How the tables of a document are laid out, for drawing them: the column widths, which cells are merged (across columns with gridSpan, down rows with
// vMerge), each cell's shading, and whether the table has borders (its own, or its style's). Nothing here changes a file.

const TOKEN = /<w:tbl(?:\s[^>]*)?>|<\/w:tbl>|<w:tr(?:\s[^>]*)?>|<\/w:tr>|<w:tc(?:\s[^>]*)?>|<\/w:tc>/g;
const masked = (xml) => xml.replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, (m) => ' '.repeat(m.length));
const val = (x, tag) => new RegExp(`<w:${tag}(?:\\s[^>]*?)?\\sw:val="([^"]*)"`).exec(x || '')?.[1];
const drawn = (borders) => !!borders && [...borders.matchAll(/<w:(?:top|left|right|bottom|insideH|insideV|start|end)\s[^>]*?w:val="([^"]*)"/g)].some((m) => !/^(nil|none)$/i.test(m[1]));

/** { [tableId]: { grid: [width in points], rows: [[{ c, span, vm, fill }]], borders } } for the top-level tables; ids are in the order tables open in the XML, like the paragraphs' `tbl.id`. */
export function tablesOf(xml, stylesXml = '') {
  const src = masked(xml), out = {}, stack = [];
  let next = 0;
  const styleBorders = (id) => { for (let n = 0; id && n < 6; n++) { const m = new RegExp(`<w:style\\b[^>]*w:styleId="${id}"[^>]*>([\\s\\S]*?)</w:style>`).exec(stylesXml); if (!m) return false; const b = /<w:tblBorders>([\s\S]*?)<\/w:tblBorders>/.exec(m[1])?.[1]; if (b !== undefined) return drawn(b); id = val(m[1], 'basedOn'); } return false; };
  TOKEN.lastIndex = 0;
  for (let m; (m = TOKEN.exec(src)); ) {
    const t = m[0], end = m.index + t.length;
    if (t.startsWith('<w:tbl')) {
      const id = next++;
      if (stack.length) { stack.push({ id, info: null }); continue; } // inside a cell of another table: not drawn as a table of its own
      const after = src.slice(end, end + 6000), pr = /^\s*<w:tblPr>([\s\S]*?)<\/w:tblPr>/.exec(after)?.[1] || '', grid = /<w:tblGrid>([\s\S]*?)<\/w:tblGrid>/.exec(after)?.[1] || '';
      const own = /<w:tblBorders>([\s\S]*?)<\/w:tblBorders>/.exec(pr)?.[1];
      const info = { grid: [...grid.matchAll(/<w:gridCol\s[^>]*w:w="(\d+)"/g)].map((g) => Math.round(Number(g[1]) / 20 * 10) / 10), rows: [], borders: own !== undefined ? drawn(own) : styleBorders(val(pr, 'tblStyle')) };
      out[id] = info; stack.push({ id, info });
    } else if (t === '</w:tbl>') stack.pop();
    else { const top = stack[stack.length - 1]; if (!top?.info || stack.length !== 1) continue;
      if (t.startsWith('<w:tr')) top.info.rows.push([]);
      else if (t.startsWith('<w:tc')) {
        const pr = /^\s*<w:tcPr>([\s\S]*?)<\/w:tcPr>/.exec(src.slice(end, end + 2000))?.[1] || '', vm = /<w:vMerge(?:\s[^>]*)?\/?>/.exec(pr)?.[0], row = top.info.rows[top.info.rows.length - 1]; if (!row) continue;
        const fill = /<w:shd\s[^>]*w:fill="([0-9a-fA-F]{6})"/.exec(pr)?.[1];
        row.push({ c: row.length, span: Math.max(1, Math.min(60, Number(val(pr, 'gridSpan')) || 1)), ...(vm ? { vm: /w:val="restart"/.test(vm) ? 'restart' : 'cont' } : {}), ...(fill ? { fill: `#${fill}` } : {}) });
      }
    }
  }
  return out;
}
