// Pictures in a Word file: finding them, adding one, changing its size. A picture is a <w:drawing> in a run of a paragraph; its bytes are a file in
// word/media/ and a relationship (word/_rels/document.xml.rels) joins the two. Only PNG, JPEG and GIF can be added (what every Word opens); any
// picture already in the file stays as it is, whatever its type.
import { addRel, RELS_PART, TYPES_PART } from './lists.js';

export const MAX_PICTURE = 8 * 1024 * 1024;
const EMU = 12700; // per point
const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unesc = (s) => String(s).replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
export const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml' };

/** What a picture file is, from its first bytes, with its size in pixels: { ext, mime, w, h }, or null when it is not a PNG, JPEG or GIF. */
export function sniff(buf) {
  if (!Buffer.isBuffer(buf) || buf.length < 24) return null;
  let ext, w, h;
  if (buf.readUInt32BE(0) === 0x89504e47 && buf.readUInt32BE(4) === 0x0d0a1a0a) { ext = 'png'; w = buf.readUInt32BE(16); h = buf.readUInt32BE(20); }
  else if (buf.toString('latin1', 0, 4) === 'GIF8') { ext = 'gif'; w = buf.readUInt16LE(6); h = buf.readUInt16LE(8); }
  else if (buf[0] === 0xff && buf[1] === 0xd8) {
    ext = 'jpg';
    for (let i = 2; i + 9 < buf.length; ) {
      if (buf[i] !== 0xff) { i++; continue; }
      const m = buf[i + 1];
      if (m === 0xff) { i++; continue; }
      if (m >= 0xc0 && m <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(m)) { h = buf.readUInt16BE(i + 5); w = buf.readUInt16BE(i + 7); break; }
      if (m === 0xd8 || (m >= 0xd0 && m <= 0xd7) || m === 0x01) { i += 2; continue; }
      i += 2 + buf.readUInt16BE(i + 2);
    }
  } else return null;
  if (!(w > 0 && h > 0 && w <= 30000 && h <= 30000)) return null;
  return { ext, mime: MIME[ext], w, h };
}

/** The picture relationships of the document: { rId: { target: 'word/media/image1.png', key } }, key being what tells one picture's bytes from another's. */
export function mediaOf(relsXml, all) {
  const out = {};
  for (const m of String(relsXml || '').matchAll(/<Relationship\s[^>]*\/>/g)) {
    const r = m[0]; if (!/Type="[^"]*\/image"/.test(r) || /TargetMode="External"/.test(r)) continue;
    const id = /\bId="([^"]+)"/.exec(r)?.[1], t = /\bTarget="([^"]+)"/.exec(r)?.[1]; if (!id || !t) continue;
    const target = t.startsWith('/') ? t.slice(1) : `word/${t}`.replace(/\/\.\//g, '/');
    const bytes = all[target]; out[id] = { target, key: bytes ? `${target}:${bytes.length}:${bytes.readUInt32LE(Math.min(bytes.length - 4, 16))}` : '' };
  }
  return out;
}

/** The pictures in a paragraph's XML: [{ rid, w, h (points), alt, key, float }]. */
export function picsOf(px, media = {}) {
  const out = [];
  for (const m of px.matchAll(/<wp:(inline|anchor)\b[\s\S]*?<\/wp:\1>/g)) {
    const b = m[0], ext = /<wp:extent\s+cx="(\d+)"\s+cy="(\d+)"/.exec(b), rid = /<a:blip\b[^>]*\br:embed="([^"]+)"/.exec(b)?.[1];
    if (!ext || !rid) continue;
    out.push({ rid, w: Math.round(Number(ext[1]) / EMU * 10) / 10, h: Math.round(Number(ext[2]) / EMU * 10) / 10, alt: unesc(/<wp:docPr\b[^>]*\bdescr="([^"]*)"/.exec(b)?.[1] || ''), key: media[rid]?.key || '', ...(m[1] === 'anchor' ? { float: true } : {}) });
  }
  return out;
}

function addDefault(ctx, ext, mime) {
  let xml = ctx.get(TYPES_PART) ?? '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>';
  if (new RegExp(`<Default\\s[^>]*Extension="${ext}"`, 'i').test(xml)) return;
  xml = xml.replace(/<Types([^>]*)\/>/, '<Types$1></Types>');
  ctx.set(TYPES_PART, xml.replace(/(<Types\b[^>]*>)/, `$1<Default Extension="${ext}" ContentType="${mime}"/>`));
}

/**
 * A new paragraph holding the picture `bytes`, as XML, and the parts it needs added through ctx ({ get, set, put, names }). width is in points
 * (default: as big as it is on screen, at most the width of the text). Returns { xml, w, h } or a sentence saying why not.
 */
export function insertPicture(ctx, docXml, bytes, { width, alt = '', name = 'Picture', textPt }) {
  if (bytes.length > MAX_PICTURE) return `That picture is larger than ${MAX_PICTURE / 1048576} MB.`;
  const info = sniff(bytes); if (!info) return 'A picture has to be a PNG, JPEG or GIF file.';
  const max = Math.max(36, textPt || 468);
  let w = Number.isFinite(width) && width > 0 ? width : info.w * 0.75; w = Math.min(Math.max(w, 8), max);
  const h = w * info.h / info.w;
  const n = Math.max(0, ...ctx.names().map((x) => Number(/^word\/media\/image(\d+)\./.exec(x)?.[1] || 0))) + 1, part = `word/media/image${n}.${info.ext}`;
  ctx.put(part, bytes); addDefault(ctx, info.ext, info.mime);
  const rid = addRel(ctx, 'image', `media/image${n}.${info.ext}`);
  const id = Math.max(0, ...[...docXml.matchAll(/<wp:docPr\b[^>]*\bid="(\d+)"/g)].map((m) => Number(m[1]))) + 1;
  const cx = Math.round(w * EMU), cy = Math.round(h * EMU), A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const xml = `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="${esc(name).slice(0, 80)} ${id}" descr="${esc(alt).slice(0, 500)}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${A}" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="${A}"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="image${n}.${info.ext}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
  ctx.needR = true;
  return { xml, w, h };
}

/** The paragraph with its `index`-th picture made `width` points wide, the same shape. Null when there is no such picture. */
export function resizePicture(px, index, width, textPt) {
  let seen = -1, done = false;
  const out = px.replace(/<wp:(inline|anchor)\b[\s\S]*?<\/wp:\1>/g, (b) => {
    const ext = /<wp:extent\s+cx="(\d+)"\s+cy="(\d+)"/.exec(b); if (!ext || !/<a:blip\b/.test(b) || ++seen !== index) return b;
    const cx0 = Number(ext[1]), cy0 = Number(ext[2]); if (!(cx0 > 0 && cy0 > 0)) return b;
    const w = Math.min(Math.max(width, 8), Math.max(36, textPt || 468)), cx = Math.round(w * EMU), cy = Math.round(cy0 * cx / cx0);
    done = true;
    return b.replace(/<wp:extent\s+cx="\d+"\s+cy="\d+"/, `<wp:extent cx="${cx}" cy="${cy}"`).replace(/(<a:ext\s+)cx="\d+"(\s+)cy="\d+"/, `$1cx="${cx}"$2cy="${cy}"`);
  });
  return done ? out : null;
}

/** The paragraph with the description (alt text) of its `index`-th picture set; null when there is no such picture. */
export function setAlt(px, index, alt) {
  let seen = -1, done = false;
  const out = px.replace(/<wp:(inline|anchor)\b[\s\S]*?<\/wp:\1>/g, (b) => {
    if (!/<a:blip\b/.test(b) || ++seen !== index) return b;
    done = true;
    return b.replace(/<wp:docPr\b([^>]*?)(\/?)>/, (_, a, close) => `<wp:docPr${a.replace(/\s+descr="[^"]*"/, '')} descr="${esc(alt).slice(0, 500)}"${close}>`);
  });
  return done ? out : null;
}

/** The paragraph without its `index`-th picture (the run it was in goes too when nothing else is in it); the paragraph itself stays. Null when there is no such picture. */
export function removePicture(px, index) {
  let seen = -1, done = false;
  const out = px.replace(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g, (run) => {
    if (!/<w:drawing\b/.test(run)) return run;
    const next = run.replace(/<mc:AlternateContent>[\s\S]*?<\/mc:AlternateContent>|<w:drawing\b[\s\S]*?<\/w:drawing>/g, (d) => (/<a:blip\b/.test(d) && ++seen === index ? (done = true, '') : d));
    return next === run ? run : /<w:t[\s>]|<w:tab|<w:br|<w:drawing|<mc:AlternateContent|<w:pict/.test(next) ? next : '';
  });
  return done ? out : null;
}
