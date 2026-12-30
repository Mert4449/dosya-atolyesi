// Ekrandaki sayfaları (Word, Excel, slayt) seçilebilir yazılı PDF'e çevirir.
import { pdfLib, fontSet, faceFor, canvasBlob, blobBytes, pause, el } from './util.js';

const cx = el('canvas', { width: 1, height: 1 }).getContext('2d', { willReadFrequently: true }), cc = {};
function color(s) { // css rengi -> [r,g,b,a] 0..1
  return cc[s] ??= (() => { cx.clearRect(0, 0, 1, 1); cx.fillStyle = '#000'; cx.fillStyle = s; cx.fillRect(0, 0, 1, 1); const d = cx.getImageData(0, 0, 1, 1).data; return [d[0] / 255, d[1] / 255, d[2] / 255, d[3] / 255]; })();
}
const asc = {};
const ascent = font => asc[font] ??= (() => { cx.font = font; const m = cx.measureText('Ag'); return m.fontBoundingBoxAscent / (m.fontBoundingBoxAscent + m.fontBoundingBoxDescent); })();
const svgImage = async (svg, w, h, k) => {
  const c = svg.cloneNode(true); c.setAttribute('xmlns', 'http://www.w3.org/2000/svg'); c.setAttribute('width', w); c.setAttribute('height', h);
  for (const i of c.querySelectorAll('image')) { const h = i.getAttribute('href') || i.getAttributeNS('http://www.w3.org/1999/xlink', 'href'); if (h?.startsWith('blob:')) { const b = await (await fetch(h)).blob(); i.setAttribute('href', await new Promise(ok => { const r = new FileReader(); r.onload = () => ok(r.result); r.readAsDataURL(b); })); } }
  return rasterSvg(new XMLSerializer().serializeToString(c), w, h, k);
};
export async function rasterSvg(text, w, h, k = 3) {
  const img = new Image(); img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(text); await img.decode();
  const cv = el('canvas', { width: Math.max(1, Math.round(w * k)), height: Math.max(1, Math.round(h * k)) }); cv.getContext('2d').drawImage(img, 0, 0, cv.width, cv.height); return cv;
}

// pages: DOM öğeleri; opt.size: (öğe, dikdörtgen) => [pt genişlik, pt yükseklik]; opt.textOnly: yalnızca görünmez yazı
export async function domToPdf(pages, { size, note, doc, background } = {}) {
  const L = await pdfLib(), { rgb } = L, out = doc || await L.PDFDocument.create(), fonts = await fontSet(out), pics = new Map();
  for (const [n, el0] of [...pages].entries()) {
    note?.(n + 1, pages.length); await pause();
    const P = el0.getBoundingClientRect(), [W, H] = size ? size(el0, P) : [P.width * .75, P.height * .75], k = W / P.width, pg = out.addPage([W, H]);
    const X = x => (x - P.left) * k, Y = y => H - (y - P.top) * k, hidden = !!background;
    if (background) { const c = await background(el0, n); pg.drawImage(await out.embedJpg(await blobBytes(await canvasBlob(c, 'image/jpeg', .92))), { x: 0, y: 0, width: W, height: H }); c.width = 0; }
    const rect = (x, y, w, h, c, a = 1) => { if (w > 0 && h > 0 && c[3] * a > 0) pg.drawRectangle({ x: X(x), y: Y(y + h), width: w * k, height: h * k, color: rgb(c[0], c[1], c[2]), opacity: c[3] * a < 1 ? c[3] * a : undefined }); };

    async function word(text, r, cs, a) {
      if (r.width <= 0) return; const px = parseFloat(cs.fontSize), fam = faceFor(cs.fontFamily.split(',')[0]), bold = +cs.fontWeight >= 600, it = cs.fontStyle !== 'normal', c = color(cs.color);
      const base = r.top + r.height * ascent(`${it ? 'italic ' : ''}${bold ? 700 : 400} 100px ${cs.fontFamily}`), parts = await fonts.split(text, fam, bold, it), size = px * k;
      const nat = parts.reduce((s, [t, f]) => s + (f ? f.widthOfTextAtSize(t, size) : size * t.length), 0); if (!nat) return;
      const sq = r.width * k / nat; let x = X(r.left); const fix = Math.abs(sq - 1) > .004;
      for (const [t, f] of parts) {
        if (!f) { // gömülü tiplerde olmayan karakter (ör. emoji): resim olarak
          const w = size * t.length * sq; if (!hidden) { const cv = el('canvas', { width: Math.ceil(px * 4 * t.length), height: Math.ceil(px * 5) }), q = cv.getContext('2d'); q.font = `${px * 4}px sans-serif`; q.fillStyle = cs.color; q.fillText(t, 0, px * 4, cv.width); pg.drawImage(await out.embedPng(await blobBytes(await canvasBlob(cv))), { x, y: Y(base) - size * .25, width: w, height: size * 1.25 }); }
          x += w; continue;
        }
        pg.pushOperators(L.pushGraphicsState(), ...(fix ? [L.setCharacterSqueeze(sq * 100)] : []), ...(hidden ? [L.setTextRenderingMode(L.TextRenderingMode.Invisible)] : []));
        pg.drawText(t, { x, y: Y(base), size, font: f, color: rgb(c[0], c[1], c[2]), opacity: c[3] * a < 1 ? c[3] * a : undefined });
        pg.pushOperators(L.popGraphicsState()); x += f.widthOfTextAtSize(t, size) * sq;
      }
    }
    async function textNode(node, cs, deco, a) {
      const s = node.data; if (!s.trim()) return; const rg = document.createRange(), up = cs.textTransform === 'uppercase' ? t => t.toLocaleUpperCase('tr') : cs.textTransform === 'lowercase' ? t => t.toLocaleLowerCase('tr') : t => t;
      for (const m of s.matchAll(/\S+/g)) {
        rg.setStart(node, m.index); rg.setEnd(node, m.index + m[0].length); const rs = rg.getClientRects();
        if (rs.length === 1) { await word(up(m[0]), rs[0], cs, a); continue; }
        let run = ''; let box = null; // satıra bölünmüş sözcük
        for (let i = 0; i < m[0].length; i++) { rg.setStart(node, m.index + i); rg.setEnd(node, m.index + i + 1); const r = rg.getClientRects()[0]; if (!r) { run += m[0][i]; continue; } if (box && Math.abs(r.top - box.top) > 2) { await word(up(run), box, cs, a); run = ''; box = null; } run += m[0][i]; box = box ? { left: box.left, top: box.top, height: box.height, width: r.right - box.left } : { left: r.left, top: r.top, height: r.height, width: r.width }; }
        if (box) await word(up(run), box, cs, a);
      }
      if (deco.length && !hidden) { rg.selectNodeContents(node); const px = parseFloat(cs.fontSize), A = ascent(`${cs.fontWeight} 100px ${cs.fontFamily}`); for (const r of rg.getClientRects()) for (const [kind, c] of deco) { const b = r.top + r.height * A, y = kind === 'underline' ? b + px * .1 : kind === 'line-through' ? b - px * .28 : r.top; rect(r.left, y, r.width, Math.max(.7, px / 16), c, a); } }
    }
    async function walk(e, deco, a) {
      const cs = getComputedStyle(e); if (cs.display === 'none') return; a *= +cs.opacity; if (!a) return; const vis = cs.visibility === 'visible', r = e.getBoundingClientRect();
      if (vis && !hidden && e !== el0) {
        const bg = color(cs.backgroundColor); if (bg[3]) rect(r.left, r.top, r.width, r.height, bg, a);
        for (const [s, x, y, w, h] of [['Top', r.left, r.top, r.width, 0], ['Bottom', r.left, r.bottom, r.width, 0], ['Left', r.left, r.top, 0, r.height], ['Right', r.right, r.top, 0, r.height]]) {
          const t = parseFloat(cs[`border${s}Width`]), st = cs[`border${s}Style`]; if (!t || st === 'none' || st === 'hidden') continue; const c = color(cs[`border${s}Color`]); if (!c[3]) continue;
          const ix = s === 'Right' ? -t : 0, iy = s === 'Bottom' ? -t : 0, line = (d, q) => rect(x + ix + (w ? 0 : d), y + iy + (h ? 0 : d), w || q, h || q, c, a);
          if (st === 'double' && t >= 3) { line(0, t / 3); line(t * 2 / 3, t / 3); }
          else if (st === 'dashed' || st === 'dotted') pg.drawLine({ start: { x: X(x + (w ? 0 : ix + t / 2)), y: Y(y + (h ? 0 : iy + t / 2)) }, end: { x: X(x + w + (w ? 0 : ix + t / 2)), y: Y(y + h + (h ? 0 : iy + t / 2)) }, thickness: t * k, color: rgb(c[0], c[1], c[2]), dashArray: st === 'dotted' ? [t * k, t * k] : [t * k * 3, t * k * 2] });
          else line(0, t);
        }
      }
      const tag = e.localName;
      if (tag === 'img' || tag === 'canvas' || (tag === 'svg' && !hidden)) {
        if (vis && !hidden && r.width && r.height) try {
          const key = tag === 'img' ? e.src : e; let p = pics.get(key);
          if (!p) {
            let c = e; if (tag === 'svg') c = await svgImage(e, r.width, r.height, 3); else if (tag === 'img') { await e.decode(); const s = Math.min(1, 3000 / Math.max(e.naturalWidth, e.naturalHeight)); c = el('canvas', { width: Math.max(1, e.naturalWidth * s), height: Math.max(1, e.naturalHeight * s) }); c.getContext('2d').drawImage(e, 0, 0, c.width, c.height); }
            const png = await canvasBlob(c), jpg = png.size > 3e5 && !hasAlpha(c) ? await canvasBlob(c, 'image/jpeg', .9) : null; p = jpg && jpg.size < png.size ? await out.embedJpg(await blobBytes(jpg)) : await out.embedPng(await blobBytes(png)); pics.set(key, p);
          }
          pg.drawImage(p, { x: X(r.left), y: Y(r.bottom), width: r.width * k, height: r.height * k, opacity: a < 1 ? a : undefined });
        } catch (x) { console.warn('resim atlandı', x); }
        return;
      }
      const d = cs.textDecorationLine === 'none' ? deco : [...deco, ...cs.textDecorationLine.split(' ').map(x => [x, color(cs.textDecorationColor)])];
      for (const c of e.childNodes) if (c.nodeType === 3) { if (vis) await textNode(c, cs, d, a); } else if (c.nodeType === 1) await walk(c, d, a);
      if (tag === 'a' && /^(https?|mailto):/.test(e.href || '')) for (const q of e.getClientRects()) { const A = out.context.obj({ Type: 'Annot', Subtype: 'Link', Rect: [X(q.left), Y(q.bottom), X(q.right), Y(q.top)], Border: [0, 0, 0], A: { Type: 'Action', S: 'URI', URI: L.PDFString.of(e.href) } }); pg.node.addAnnot(out.context.register(A)); }
    }
    await walk(el0, [], 1);
  }
  return out.save();
}
function hasAlpha(c) { const s = el('canvas', { width: 40, height: 40 }), x = s.getContext('2d'); x.drawImage(c, 0, 0, 40, 40); const d = x.getImageData(0, 0, 40, 40).data; for (let i = 3; i < d.length; i += 4) if (d[i] < 250) return true; return false; }
// Ölçüm için sayfaların gerçekten çizildiği ama görünmediği alan
export function offstage() { const h = el('div', { className: 'offstage' }); h.setAttribute('aria-hidden', 'true'); document.body.append(h); return h; }
