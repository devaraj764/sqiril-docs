// A document as a plain PDF, made here without any other program (apps may not start one). It has the text, headings, bullets, bold and italic, and
// tables as ruled grids, on pages the size the document says; pictures, fonts and colours are left out, and letters outside Western European ones
// become "?". It is for reading and sharing, not a print-perfect copy.
const W = '278 278 355 556 556 889 667 191 333 333 389 584 278 333 278 278 556 556 556 556 556 556 556 556 556 556 278 278 584 584 584 556 1015 667 667 722 722 667 611 778 722 278 500 667 556 833 722 778 667 778 722 667 611 722 667 944 667 667 611 278 278 278 469 556 333 556 556 500 556 556 278 556 556 222 222 500 222 833 556 556 556 556 333 500 278 556 500 722 500 500 500 334 260 334 584'.split(' ').map(Number);
const CP1252 = { '‘': 0x91, '’': 0x92, '“': 0x93, '”': 0x94, '•': 0x95, '–': 0x96, '—': 0x97, '…': 0x85, '€': 0x80, '™': 0x99 };
const code = (ch) => { const c = ch.charCodeAt(0); if (c >= 32 && c < 127) return c; if (CP1252[ch]) return CP1252[ch]; if (c >= 160 && c <= 255) return c; return ch === '\t' || ch === '\u00a0' ? 32 : 63; };
const width = (s, size, bold) => { let w = 0; for (const ch of s) { const c = code(ch); w += (c >= 32 && c < 127 ? W[c - 32] : 556) * (bold ? 1.06 : 1); } return (w * size) / 1000; };
const pdfStr = (s) => '(' + [...s].map((ch) => { const c = code(ch); return c === 40 || c === 41 || c === 92 ? `\\${String.fromCharCode(c)}` : c < 127 ? String.fromCharCode(c) : `\\${c.toString(8).padStart(3, '0')}`; }).join('') + ')';
const FONT = (b, i) => (b ? (i ? 'F4' : 'F2') : i ? 'F3' : 'F1');
const SIZE = { title: 22, h1: 18, h2: 15, h3: 13, h4: 12, h5: 11, h6: 11 };

/** model(buf, { format: true }) → a PDF as a Buffer. */
export function toPdf(m, { title = '' } = {}) {
  const pg = m.page || {}, pw = pg.w || 595.28, ph = pg.h || 841.89, clamp = (v) => Math.min(100, Math.max(36, v ?? 56));
  const mx = clamp(pg.ml), my = clamp(pg.mt), cw = Math.max(120, pw - mx - clamp(pg.mr));
  const pages = []; let ops = [], y = ph - my;
  const flush = () => { pages.push(ops.join('\n')); ops = []; y = ph - my; };
  const need = (h) => { if (y - h < my && ops.length) flush(); };
  const words = (p, size, forceBold) => {
    const runs = Array.isArray(p.runs) && p.runs.length ? p.runs : [{ text: p.text || '', f: {} }], out = [];
    for (const r of runs) for (const part of String(r.text).split(/(\s+)/)) { if (part) out.push({ t: part.replace(/\s+/g, ' '), b: forceBold || !!r.f?.b, i: !!r.f?.i, space: /^\s+$/.test(part) }); }
    return out;
  };
  const wrap = (ws, size, avail) => {
    const lines = []; let cur = [], w = 0;
    for (const x of ws) {
      const xw = width(x.t, size, x.b);
      if (cur.length && !x.space && w + xw > avail) { while (cur.length && cur[cur.length - 1].space) cur.pop(); lines.push(cur); cur = []; w = 0; }
      if (!cur.length && x.space) continue;
      if (xw > avail && !x.space) { // a word longer than the line: broken where it must
        let piece = ''; for (const ch of x.t) { if (width(piece + ch, size, x.b) > avail && piece) { cur.push({ ...x, t: piece }); lines.push(cur); cur = []; piece = ''; } piece += ch; }
        cur.push({ ...x, t: piece }); w = width(piece, size, x.b); continue;
      }
      cur.push(x); w += xw;
    }
    if (cur.length) lines.push(cur);
    return lines.length ? lines : [[]];
  };
  const draw = (line, x, yy, size) => { let cx = x; for (const w of line) { if (!w.space) ops.push(`BT /${FONT(w.b, w.i)} ${size} Tf ${cx.toFixed(2)} ${yy.toFixed(2)} Td ${pdfStr(w.t)} Tj ET`); cx += width(w.t, size, w.b); } };
  const paras = m.paragraphs; let i = 0;
  while (i < paras.length) {
    const p = paras[i];
    if (p.tbl) { // a table: equal columns, wrapped cells, ruled
      const id = p.tbl.id, rows = []; while (i < paras.length && paras[i].tbl?.id === id) { const q = paras[i++]; ((rows[q.tbl.row] ||= [])[q.tbl.col] ||= []).push(q); }
      const grid = rows.filter(Boolean), cols = Math.max(...grid.map((r) => r.length)), colw = cw / cols, size = 10, lead = size * 1.3;
      for (const r of grid) {
        const cells = Array.from({ length: cols }, (_, c) => (r[c] || []).flatMap((q) => wrap(words(q, size, false), size, colw - 8)));
        const h = Math.max(...cells.map((l) => l.length), 1) * lead + 6; need(h);
        cells.forEach((lines, c) => { ops.push(`${(mx + c * colw).toFixed(2)} ${(y - h).toFixed(2)} ${colw.toFixed(2)} ${h.toFixed(2)} re S`); lines.forEach((l, k) => draw(l, mx + c * colw + 4, y - 3 - size - k * lead + 2, size)); });
        y -= h;
      }
      y -= 8; continue;
    }
    i++;
    const kind = p.k || 'p', head = SIZE[kind], size = head || 11, lead = size * 1.35;
    const bullet = kind === 'li' || /^\s*[•▪◦]\s/.test(p.text || ''), indent = bullet ? 18 + (p.lvl || 0) * 18 : 0;
    let ws = words(p, size, !!head);
    if (bullet) { const first = ws[0]; if (first && /^[•▪◦]$/.test(first.t.trim())) ws = ws.slice(2); ws = [{ t: '•', b: false, i: false }, { t: ' ', b: false, i: false, space: true }, ...ws]; }
    if (!ws.some((x) => !x.space)) { y -= size * 0.8; continue; }
    const lines = wrap(ws, size, cw - indent);
    if (head) y -= size * 0.5;
    lines.forEach((l) => { need(lead); y -= lead; draw(l, mx + indent, y + lead * 0.22, size); });
    y -= head ? size * 0.35 : 5;
  }
  if (ops.length || !pages.length) flush();
  // the file: catalog, page tree, four fonts, then a page and its content for each page
  const objs = []; const add = (s) => { objs.push(s); return objs.length; };
  add('<< /Type /Catalog /Pages 2 0 R >>'); add(''); // 2: the page tree, filled below
  for (const [n, f] of [['F1', 'Helvetica'], ['F2', 'Helvetica-Bold'], ['F3', 'Helvetica-Oblique'], ['F4', 'Helvetica-BoldOblique']]) add(`<< /Type /Font /Subtype /Type1 /BaseFont /${f} /Encoding /WinAnsiEncoding >>`);
  const kids = [];
  for (const content of pages) { const body = `0.5 w\n${content}`; const c = add(`<< /Length ${Buffer.byteLength(body, 'latin1')} >>\nstream\n${body}\nendstream`); kids.push(add(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pw} ${ph}] /Contents ${c} 0 R /Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 5 0 R /F4 6 0 R >> >> >>`)); }
  objs[1] = `<< /Type /Pages /Kids [${kids.map((k) => `${k} 0 R`).join(' ')}] /Count ${kids.length} >>`;
  const info = add(`<< /Producer (Sqiril Docs) ${title ? `/Title ${pdfStr(title)} ` : ''}>>`);
  let out = '%PDF-1.4\n'; const offs = [];
  objs.forEach((o, k) => { offs.push(Buffer.byteLength(out, 'latin1')); out += `${k + 1} 0 obj\n${o}\nendobj\n`; });
  const xref = Buffer.byteLength(out, 'latin1');
  out += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n${offs.map((o) => `${String(o).padStart(10, '0')} 00000 n \n`).join('')}trailer\n<< /Size ${objs.length + 1} /Root 1 0 R /Info ${info} 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  return Buffer.from(out, 'latin1');
}
