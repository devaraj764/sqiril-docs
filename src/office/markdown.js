// A document as Markdown: headings, bullets and numbers, bold and italic, links, and tables as pipe tables. Pictures are marked, not exported.
const esc = (t) => String(t).replace(/([\\`*_{}[\]<>])/g, '\\$1');
const inline = (p) => {
  const runs = Array.isArray(p.runs) && p.runs.length ? p.runs : [{ text: p.text, f: {} }];
  return runs.map((r) => { const t = esc(r.text).replace(/\n/g, '  \n'); if (!t.trim()) return t; const f = r.f || {}; const w = f.b && f.i ? '***' : f.b ? '**' : f.i ? '*' : ''; const s = f.st ? '~~' : ''; return `${t.match(/^\s*/)[0]}${s}${w}${t.trim()}${w}${s}${t.match(/\s*$/)[0]}`; }).join('');
};

/** model(buf, { format: true }).paragraphs → Markdown text. */
export function toMarkdown(paragraphs) {
  const out = []; let i = 0, num = 0;
  while (i < paragraphs.length) {
    const p = paragraphs[i];
    if (p.tbl) {
      const id = p.tbl.id, cells = []; while (i < paragraphs.length && paragraphs[i].tbl?.id === id) { const q = paragraphs[i++], t = (cells[q.tbl.row] ||= [])[q.tbl.col]; (cells[q.tbl.row][q.tbl.col] = t ? `${t} ${inline(q)}` : inline(q)); }
      const w = Math.max(...cells.filter(Boolean).map((r) => r.length)), row = (r) => `| ${Array.from({ length: w }, (_, c) => String(r?.[c] ?? '').replace(/\|/g, '\\|').trim()).join(' | ')} |`;
      const rows = cells.filter(Boolean); out.push([row(rows[0]), `| ${Array(w).fill('---').join(' | ')} |`, ...rows.slice(1).map(row)].join('\n')); num = 0; continue;
    }
    i++;
    const heading = p.k === 'title' || /^h[1-6]$/.test(p.k || '');
    let text = heading ? esc(p.text).trim() : inline(p); // a heading's own bold is its style, not emphasis
    if (!heading && p.k !== 'li' && /^\s*[•▪◦·]\s+/.test(text)) { text = text.replace(/^\s*[•▪◦·]\s+/, ''); out.push(`- ${text}`); continue; }
    if (p.img && !text.trim()) { out.push('*(picture)*'); continue; }
    if (!text.trim()) continue;
    if (p.k === 'title') { out.push(`# ${text}`); num = 0; }
    else if (/^h[1-6]$/.test(p.k || '')) { out.push(`${'#'.repeat(Math.min(6, Number(p.k[1]) + 1))} ${text}`); num = 0; }
    else if (p.k === 'li') { const pad = '  '.repeat(Math.max(0, p.lvl || 0)); const ordered = p.fmt?.ordered || /^\d+[.)]\s/.test(p.text || ''); out.push(`${pad}${ordered ? `${++num}.` : '-'} ${text.replace(/^\d+[.)]\s/, '')}`); }
    else { out.push(text); num = 0; }
  }
  // list items in a row belong together: single newline between them, a blank line between everything else
  return out.reduce((a, x, k) => a + (k && /^(\s*)(-|\d+\.) /.test(x) && /^(\s*)(-|\d+\.) /.test(out[k - 1]) ? '\n' : k ? '\n\n' : '') + x, '') + '\n';
}
