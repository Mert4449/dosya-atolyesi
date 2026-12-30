// Word, Excel ve PowerPoint belgelerinin açıldığı ekran
import { $, el, url, css, toast, hideToast, idb, faceFor, loadFaces, canvasBlob, blobBytes, zipLib, pause } from './util.js';
import { domToPdf, offstage, rasterSvg } from './dompdf.js';
import * as C from './convert.js';
import * as X from './excel.js';

export let cur = null; // {kind:'word'|'excel'|'slides', name, api, wb?}
const theme = () => document.documentElement.dataset.theme || (matchMedia('(prefers-color-scheme:dark)').matches ? 'dark' : 'light');
const mods = {}; const mod = k => mods[k] ??= Promise.all([import(url(`vendor/office/dist/${k}.js`)), css(`vendor/office/dist/${k}.css`)]).then(r => r[0]).catch(e => { delete mods[k]; throw new Error('düzenleyici yüklenemedi, internet bağlantını kontrol et'); });

let saveT, onSaveKey = () => {};
export const onSave = f => { onSaveKey = f; };
const changed = () => { clearTimeout(saveT); saveT = setTimeout(async () => { if (!cur) return; try { const { kind, name } = cur, bytes = await nativeBytes(); idb('readwrite', s => s.put({ kind, name, bytes }, 'office')); } catch (e) { console.warn('taslak', e); } }, 1500); };
export async function nativeBytes() { if (cur.kind === 'excel') { cur.api.flush(); return X.bookBytes(cur.wb); } return cur.api.save(); }

export async function openOffice(kind, name, bytes) {
  close(); const host = $('officehost'); $('office').hidden = false; $('offname').textContent = name; host.className = kind;
  const box = el('div', { className: 'edhost' }); host.replaceChildren(box); hideToast(); box.textContent = 'Düzenleyici yükleniyor…';
  try {
    if (kind === 'excel') { const wb = await X.loadBook(bytes, name); box.textContent = ''; cur = { kind, name, wb, api: X.openGrid(box, wb, changed) }; }
    else { const m = await mod(kind === 'word' ? 'word' : 'slides'); box.textContent = ''; cur = { kind, name, bytes, api: m.open(box, bytes, { colorMode: theme(), onChange: changed, onSave: () => onSaveKey(), onOpen: () => $('file').click() }) }; }
    idb('readwrite', s => s.put({ kind, name, bytes }, 'office'));
  } catch (e) { close(); throw e; }
}
export function close() { clearTimeout(saveT); try { cur?.api.close?.(); } catch {} cur = null; $('officehost').replaceChildren(); $('office').hidden = true; }
export const forget = () => idb('readwrite', s => s.delete('office'));
export const restore = () => idb('readonly', s => s.get('office'));

const aliases = new Set(); const alias = f => { const x = faceFor(f); aliases.add(x); return `DX ${x}`; };
export async function wordToPdf(bytes, note) {
  const m = await mod('word'), h = offstage(); h.classList.add('docx-editor');
  try { await loadFaces(['Carlito', 'Caladea', 'LiberationSans', 'LiberationSerif']); await m.paint(h, bytes, alias); await loadFaces([...aliases]); await pause(); const pg = [...h.querySelectorAll('.docx-page')]; if (!pg.length) throw new Error('belge boş'); return await domToPdf(pg, { note, size: e => [e.offsetWidth * .75, e.offsetHeight * .75] }); } finally { h.remove(); }
}
async function slideNodes(note, each) {
  const ed = cur.api.editor(), n = ed.snapshot().slides.length, h = offstage(), out = [];
  try { for (let i = 0; i < n; i++) { note?.(i + 1, n); const d = el('div'); d.style.cssText = 'width:1280px;height:720px;position:relative'; h.append(d); const off = ed.renderThumbnail(i, d); await pause(); const svg = d.querySelector('svg'); if (!svg) { off?.(); continue; } const vb = svg.viewBox.baseVal, r = svg.getBoundingClientRect(); const w = 1280, hh = Math.round(1280 * (vb?.height && vb?.width ? vb.height / vb.width : r.height / r.width)); d.style.height = hh + 'px'; svg.style.width = w + 'px'; svg.style.height = hh + 'px'; out.push(await each(d, svg, w, hh)); off?.(); } return out; } finally { h.remove(); }
}
// Slayt düzenleyicinin kendi adıyla yüklediği yazı tiplerinin kaynağını hatırla
const faces = {}, FF = window.FontFace; if (FF) window.FontFace = class extends FF { constructor(f, src, d) { super(f, src, d); if (/^pptx-f/.test(f)) faces[f] = src; } };
const srcOf = async s => dataUrl(typeof s === 'string' ? await (await fetch(s.match(/url\(["']?([^"')]+)/)[1])).blob() : new Blob([s], { type: 'font/ttf' }));
const dataUrl = b => new Promise(ok => { const r = new FileReader(); r.onload = () => ok(r.result); r.readAsDataURL(b); }), fontUrl = {};
async function slideCanvas(svg, w, h, k) {
  const c = svg.cloneNode(true); c.setAttribute('xmlns', 'http://www.w3.org/2000/svg'); c.setAttribute('width', w); c.setAttribute('height', h);
  for (const i of c.querySelectorAll('image')) { const u = i.getAttribute('href') || i.getAttribute('xlink:href'); if (u?.startsWith('blob:')) { i.removeAttribute('xlink:href'); i.setAttribute('href', await dataUrl(await (await fetch(u)).blob())); } }
  // resim olarak çizilen SVG sayfanın yazı tiplerini göremez; kullanılanları içine koy
  const need = new Map(); for (const t of svg.querySelectorAll('text,tspan')) { const s = getComputedStyle(t), fam = s.fontFamily.split(',')[0].replace(/["']/g, '').trim(); need.set([fam, +s.fontWeight >= 600, s.fontStyle !== 'normal'].join('|'), 1); }
  let cssText = ''; for (const k of need.keys()) { const [fam, b, i] = k.split('|'); if (faces[fam]) { fontUrl[fam] ??= srcOf(faces[fam]); cssText += `@font-face{font-family:"${fam}";src:url(${await fontUrl[fam]})}`; continue; } const f = faceFor(fam), B = b === 'true', I = i === 'true', n = f === 'Selawik' ? (B ? 'Bold' : 'Regular') : B && I ? 'BoldItalic' : B ? 'Bold' : I ? 'Italic' : 'Regular', p = `vendor/office/assets/${f}-${n}.${f === 'TeXGyreAdventor' ? 'otf' : 'ttf'}`; fontUrl[p] ??= fetch(url(p)).then(r => r.blob()).then(dataUrl); cssText += `@font-face{font-family:"${fam}";font-weight:${B ? 700 : 400};font-style:${I ? 'italic' : 'normal'};src:url(${await fontUrl[p]})}`; }
  const st = document.createElementNS('http://www.w3.org/2000/svg', 'style'); st.textContent = cssText; c.prepend(st); const cv = await rasterSvg(new XMLSerializer().serializeToString(c), w, h, k), o = el('canvas', { width: cv.width, height: cv.height }), x = o.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, o.width, o.height); x.drawImage(cv, 0, 0); return o;
}
async function slidesToPdf(note) { let doc; const L = await (await import('./util.js')).pdfLib(); doc = await L.PDFDocument.create(); let last; await slideNodes(note, async (d, svg, w, h) => { last = await domToPdf([d], { doc, size: () => [w * .75, h * .75], background: () => slideCanvas(svg, w, h, 2) }); }); if (!last) throw new Error('sunu boş'); return last; }
async function sheetsToPdf(note) { cur.api.flush(); const h = offstage(); try { await loadFaces(['Carlito']); return await domToPdf(await X.paintSheets(h, cur.wb), { note, size: e => [e.offsetWidth * .75, e.offsetHeight * .75] }); } finally { h.remove(); } }
export const toPdf = async note => cur.kind === 'word' ? wordToPdf(await cur.api.save(), note) : cur.kind === 'excel' ? sheetsToPdf(note) : slidesToPdf(note);

export const KINDS = {
  word: [['docx', 'Word (DOCX)', 'Düzenlediğin belge'], ['pdf', 'PDF', 'Yazılar seçilebilir kalır'], ['topdf', 'PDF araçlarında aç', 'İmzala, böl, başka PDF ile birleştir'], ['txt', 'Düz metin', 'Sadece yazılar'], ['md', 'Markdown', 'Notlar ve web için'], ['html', 'Web sayfası (HTML)', 'Tarayıcıda açılır']],
  excel: [['xlsx', 'Excel (XLSX)', 'Düzenlediğin tablo'], ['pdf', 'PDF', 'A4 sayfalara sığdırır'], ['topdf', 'PDF araçlarında aç', 'İmzala, böl, birleştir'], ['csv', 'CSV', 'Açık olan sayfa'], ['docx', 'Word (DOCX)', 'Tabloları Word belgesine koyar'], ['html', 'Web sayfası (HTML)', 'Tarayıcıda açılır']],
  slides: [['pptx', 'PowerPoint (PPTX)', 'Düzenlediğin sunu'], ['pdf', 'PDF', 'Her slayt bir sayfa'], ['topdf', 'PDF araçlarında aç', 'İmzala, böl, birleştir'], ['png', 'PNG resim', 'Her slayt bir resim']],
};
// [[dosya adı, bayt]] döndürür
export async function exportAs(k, name, note) {
  const T = s => new TextEncoder().encode(s);
  if (k === 'docx' && cur.kind === 'word' || k === 'xlsx' || k === 'pptx') return [[`${name}.${k}`, await nativeBytes()]];
  if (k === 'pdf' || k === 'topdf') return [[`${name}.pdf`, await toPdf(note)]];
  if (k === 'csv') { cur.api.flush(); return [[`${name}.csv`, T(X.toCsv(cur.api.sheet()))]]; }
  if (k === 'png') { let i = 0; return slideNodes(note, async (d, svg, w, h) => [`${name}-${String(++i).padStart(2, '0')}.png`, await blobBytes(await canvasBlob(await slideCanvas(svg, w, h, 1.5)))]); }
  const b = cur.kind === 'excel' ? (cur.api.flush(), X.toBlocks(cur.wb)) : await C.docxToBlocks(await cur.api.save());
  if (k === 'docx') return [[`${name}.docx`, await C.writeDocx(b, { w: 841.9, h: 595.3, margin: 36 })]];
  if (k === 'txt') return [[`${name}.txt`, T('\ufeff' + C.blocksToText(b))]]; if (k === 'md') return [[`${name}.md`, T(C.blocksToMd(b))]]; return [[`${name}.html`, T(C.blocksToHtml(b, name))]];
}
export async function toDocx(name, bytes) {
  const e = name.split('.').pop().toLowerCase(), txt = () => { const s = new TextDecoder('utf-8').decode(bytes); return s.includes('\ufffd') ? new TextDecoder('windows-1254').decode(bytes) : s; };
  const b = e === 'odt' ? await C.odtToBlocks(bytes) : e === 'rtf' ? C.rtfToBlocks(bytes) : e === 'epub' ? await C.epubToBlocks(bytes) : e === 'md' || e === 'markdown' ? await C.mdToBlocks(txt()) : /^x?html?$/.test(e) ? await C.htmlToBlocks(txt()) : C.textToBlocks(txt());
  return C.writeDocx(b);
}
export async function sampleDocx() { return C.writeDocx([{ t: 'p', runs: [] }]); }
export async function blankPptx() { await (await import('./util.js')).script('pptxgen.bundle.js'); const p = new window.PptxGenJS(); p.layout = 'LAYOUT_WIDE'; const s = p.addSlide(); s.addText('Başlık', { x: 1, y: 2.4, w: 11.3, h: 1.2, fontSize: 44, bold: true, align: 'center', fontFace: 'Calibri' }); s.addText('Alt başlık', { x: 1, y: 3.8, w: 11.3, h: .8, fontSize: 24, align: 'center', fontFace: 'Calibri', color: '666666' }); return new Uint8Array(await p.write({ outputType: 'arraybuffer' })); }
