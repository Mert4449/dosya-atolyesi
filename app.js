// Dosya atölyesi. Her şey tarayıcıda çalışır; hiçbir dosya bir sunucuya gönderilmez.
import * as pdfjs from './vendor/pdf.js';
import { $, el, uid, url, toast, hideToast, script, pdfLib, zipLib, canvasBlob, blobBytes, fontSet, loadFaces, saveBlob, idb, pause } from './util.js';
import * as C from './convert.js';
import * as O from './office.js';
pdfjs.GlobalWorkerOptions.workerSrc = url('vendor/pdf.worker.js');

const mod = a => ((a % 360) + 360) % 360;
const ICON = {
  plus: 'M12 5v14M5 12h14', minus: 'M5 12h14', undo: 'M9 14 4 9l5-5M4 9h10a6 6 0 0 1 0 12h-3', redo: 'm15 14 5-5-5-5M20 9H10a6 6 0 0 0 0 12h3',
  left: 'm15 5-7 7 7 7', right: 'm9 5 7 7-7 7', dup: 'M9 9h11v11H9zM5 15H4V4h11v1', del: 'M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13',
  text: 'M5 6V4h14v2M12 4v16M9 20h6', edit: 'm4 20 1-5L16 4l4 4L9 19z', sign: 'M3 17c4-9 6-9 5-3s3-1 4-1-1 3 1 3 2-2 8-2M3 21h18',
  img: 'M4 5h16v14H4zM4 16l5-5 4 4 3-3 4 4', mark: 'm9 15-3-3 9-9 5 5-9 9H7l2-2M4 21h16', cover: 'M4 7h16v10H4zM8 7l-4 5M14 7l-8 10M20 8l-8 9',
  pen: 'M4 20c3-8 5 2 8-6s5 1 8-8', shape: 'M4 4h9v9H4zM15 11a5 5 0 1 1-4 8', crop: 'M6 2v16h16M2 6h16v16', form: 'M4 5h16v5H4zM4 14h10v5H4z', tools: 'M4 6h16M4 12h16M4 18h16',
};
document.querySelectorAll('[data-i]').forEach(b => b.insertAdjacentHTML('afterbegin', `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="${ICON[b.dataset.i]}"/></svg>`));
const fontReady = loadFaces(['LiberationSans', 'LiberationSerif', 'LiberationMono']);

/* ---------- durum ---------- */
const docs = {};    // id -> {id, name, bytes, pdf, ppp?}  ppp: resimden gelen sayfada pt başına piksel
const assets = {};  // id -> {bytes, url, img}  (PNG)
let pages = [];     // {id, doc, src, base, rot, items:[], crop?, ocr?}  değişmez nesneler
let sel = new Set(), anchor = null;
let past = [], future = [];

function commit(next) { past.push(pages); if (past.length > 100) past.shift(); future = []; pages = next; refresh(); }
function step(from, to) { if (!from.length) return; to.push(pages); pages = from.pop(); refresh(); if (!$('editor').hidden) edRefresh(true); }
const undo = () => step(past, future), redo = () => step(future, past);
function refresh() {
  sel = new Set(pages.filter(p => sel.has(p.id)).map(p => p.id));
  $('start').hidden = pages.length > 0 || past.length > 0; $('work').hidden = !$('start').hidden;
  drawGrid(); persist();
}

/* ---------- cihazda saklama (sekme kapanırsa iş kaybolmasın) ---------- */
let persistT;
function persist() {
  clearTimeout(persistT);
  persistT = setTimeout(() => {
    const used = new Set(pages.flatMap(p => p.items.map(i => i.asset)).filter(Boolean));
    idb('readwrite', s => s.put({ pages, docs: [...new Set(pages.map(p => p.doc))].map(id => ({ id, name: docs[id].name, ppp: docs[id].ppp })), assets: [...used].map(id => ({ id, bytes: assets[id].bytes })) }, 'state'));
  }, 400);
}
async function restore() {
  const st = await idb('readonly', s => s.get('state')); let back = false;
  if (st?.pages?.length && !pages.length) try {
    for (const a of st.assets) await addAsset(a.bytes, a.id);
    for (const d of st.docs) { const bytes = await idb('readonly', s => s.get('doc:' + d.id)); docs[d.id] = { ...d, bytes, pdf: await openPdf(bytes) }; }
    if (pages.length) return;
    idb('readwrite', s => { s.getAllKeys().onsuccess = e => e.target.result.forEach(k => { if (k.startsWith('doc:') && !docs[k.slice(4)]) s.delete(k); }); });
    // ilk sürümde kaydedilen "üstünü kapat" kutuları olduğu gibi kalır
    pages = st.pages; refresh(); back = true;
  } catch (e) { console.warn('restore', e); }
  const o = await O.restore(); if (o?.bytes && !O.cur && !busy) try { await O.openOffice(o.kind, o.name, o.bytes); back = true; } catch (e) { console.warn('office restore', e); }
  if (back) toast('Kaldığın yerden devam ediyorsun.', 3000);
}

/* ---------- soru penceresi ---------- */
// fields: [{id,label,type,value,options,placeholder,hint}] -> {id: değer} veya null
function ask(title, text, fields, ok = 'Tamam') {
  return new Promise(done => {
    const d = $('dask'), box = $('askf'); $('askh').textContent = title; $('askp').textContent = text || ''; $('askp').hidden = !text; $('askyes').textContent = ok; let v = null;
    box.replaceChildren(...fields.map(f => {
      let i; if (f.type === 'select') { i = el('select', { id: 'f-' + f.id }, ...f.options.map(([k, l]) => new Option(l, k))); i.value = f.value ?? f.options[0][0]; }
      else if (f.type === 'check') { i = el('input', { id: 'f-' + f.id, type: 'checkbox', checked: !!f.value }); return el('label', { className: 'chk' }, i, f.label); }
      else i = el('input', { id: 'f-' + f.id, type: f.type || 'text', value: f.value ?? '', placeholder: f.placeholder || '', autocomplete: f.type === 'password' ? 'new-password' : 'off', ...(f.min !== undefined ? { min: f.min } : {}), ...(f.max !== undefined ? { max: f.max } : {}) });
      return el('label', { className: 'f' }, f.label, i);
    }));
    $('fask').onsubmit = () => { v = {}; for (const f of fields) { const i = $('f-' + f.id); v[f.id] = f.type === 'check' ? i.checked : i.value; } }; $('askno').onclick = () => d.close(); d.onclose = () => { box.replaceChildren(); done(v); }; d.showModal();
  });
}

/* ---------- dosya açma ---------- */
const openPdf = (bytes, password) => pdfjs.getDocument({ data: bytes.slice(), password, wasmUrl: url('vendor/'), useWasm: false, fontExtraProperties: true, isEvalSupported: false, enableXfa: false }).promise;
async function readImage(file) {
  let f = file; const n = file.name || '';
  if (/\.hei[cf]$/i.test(n) || /hei[cf]/.test(file.type)) { const native = await tryImage(f); if (native) return native; const { heicTo } = await import(url('vendor/heic-to.js')); f = await heicTo({ blob: file, type: 'image/png' }); }
  if (/\.tiff?$/i.test(n) || /tiff/.test(file.type)) { await script('utif.js'); const b = await blobBytes(file), ifd = window.UTIF.decode(b); window.UTIF.decodeImage(b, ifd[0]); const c = el('canvas', { width: ifd[0].width, height: ifd[0].height }), d = c.getContext('2d').createImageData(c.width, c.height); d.data.set(window.UTIF.toRGBA8(ifd[0])); c.getContext('2d').putImageData(d, 0, 0); f = await canvasBlob(c); }
  const img = await tryImage(f); if (!img) throw new Error('bu resim türünü tarayıcın açamıyor'); return img;
}
async function tryImage(f) { const u = URL.createObjectURL(f); try { const img = new Image(); img.src = u; await img.decode(); return img; } catch { return null; } finally { setTimeout(() => URL.revokeObjectURL(u), 60000); } }
function toCanvas(img, max, white) {
  const W = img.naturalWidth || 1000, H = img.naturalHeight || 1000, k = Math.min(1, max / Math.max(W, H));
  const c = el('canvas', { width: Math.max(1, Math.round(W * k)), height: Math.max(1, Math.round(H * k)) }), x = c.getContext('2d');
  if (white) { x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); }
  x.drawImage(img, 0, 0, c.width, c.height); return c;
}
async function imageToPdf(file) { // sayfa resimle aynı oranda; kısa kenar A4 genişliğinde
  const L = await pdfLib(), img = await readImage(file), out = await L.PDFDocument.create(), png = /png|svg|gif/.test(file.type), c = toCanvas(img, 4000, true);
  const bytes = await blobBytes(await canvasBlob(c, png ? 'image/png' : 'image/jpeg', .93)), pic = png ? await out.embedPng(bytes) : await out.embedJpg(bytes), k = 595.28 / Math.min(c.width, c.height), w = c.width * k, h = c.height * k;
  out.addPage([w, h]).drawImage(pic, { x: 0, y: 0, width: w, height: h }); return { bytes: await out.save(), ppp: 1 / k };
}
// Kitaplığın hiç açamadığı dosyaları sayfa görüntülerinden yeniden kurar.
async function flatten(pdf, note) {
  const L = await pdfLib(), out = await L.PDFDocument.create();
  for (let i = 1; i <= pdf.numPages; i++) {
    note(i, pdf.numPages); const pg = await pdf.getPage(i), vp1 = pg.getViewport({ scale: 1 }), c = await renderPage(pg, pg.rotate, 2.2), pic = await out.embedJpg(await blobBytes(await canvasBlob(c, 'image/jpeg', .88)));
    out.addPage([vp1.width, vp1.height]).drawImage(pic, { x: 0, y: 0, width: vp1.width, height: vp1.height }); c.width = 0;
  }
  return out.save();
}
// Kırpılmış sayfada görünüm kutusu olarak p.crop kullanılır (PDF uzayında [x0,y0,x1,y1])
function viewOf(pg, scale, rotation, crop) { const v = pg.getViewport({ scale, rotation }); return crop ? new v.constructor({ viewBox: crop, userUnit: 1, scale, rotation }) : v; }
async function renderPage(pg, rotation, scale, crop) {
  let vp = viewOf(pg, scale, rotation, crop); const area = vp.width * vp.height, MAX = 16e6;
  if (area > MAX) vp = viewOf(pg, scale * Math.sqrt(MAX / area), rotation, crop);
  const c = el('canvas', { width: Math.max(1, Math.round(vp.width)), height: Math.max(1, Math.round(vp.height)) });
  await pg.render({ canvasContext: c.getContext('2d', { willReadFrequently: true }), canvas: c, viewport: vp }).promise; c.vp = vp; return c;
}

let busy = false, intent = null; const BLANK = 'Boş sayfa';
const OFFICE = { docx: 'word', docm: 'word', dotx: 'word', xlsx: 'excel', xlsm: 'excel', csv: 'excel', tsv: 'excel', pptx: 'slides', pptm: 'slides' }, TEXTY = /^(odt|rtf|epub|md|markdown|html?|xhtml|txt|log)$/;
async function addDoc(name, bytes, extra = {}) { // PDF baytlarını belge olarak kaydeder, sayfa listesini döndürür
  const pdf = await openPdf(bytes), id = uid(), list = []; docs[id] = { id, name, bytes, pdf, ...extra }; idb('readwrite', s => s.put(bytes, 'doc:' + id));
  for (let i = 0; i < pdf.numPages; i++) list.push({ id: uid(), doc: id, src: i, base: (await pdf.getPage(i + 1)).rotate, rot: 0, items: [] }); return list;
}
async function addFiles(list) {
  const files = [...list], then = intent; intent = null; if (!files.length) return;
  if (busy) return toast('Önceki dosyalar hâlâ açılıyor, birazdan tekrar dene.');
  busy = true; const added = [], errs = []; let flat = false, unlocked = false, opened = false; const ext = f => f.name.split('.').pop().toLowerCase(), solo = files.length === 1 && !(then && /^(m|ed|x|w)/.test(then));
  for (const f of files) {
    toast(`Açılıyor: ${f.name}`, 0); await pause();
    try {
      const e = ext(f), base = f.name.replace(/\.[^.]+$/, ''); let bytes, extra; const isPdf = e === 'pdf' || f.type === 'application/pdf';
      if (!f.size) throw new Error('dosya boş');
      if (OFFICE[e] || TEXTY.test(e)) {
        bytes = await blobBytes(f); let kind = OFFICE[e], name = f.name; if (!kind) { bytes = await O.toDocx(f.name, bytes); kind = 'word'; name = base + '.docx'; }
        if (solo) { await O.openOffice(kind, name, bytes); opened = true; continue; }
        if (kind !== 'word') throw new Error('Excel ve PowerPoint dosyalarını tek tek aç');
        added.push(...await addDoc(f.name, await O.wordToPdf(bytes))); continue;
      }
      if (e === 'doc' || e === 'xls' || e === 'ppt') throw new Error(`eski Office türü (.${e}) açılamıyor; Office’te .${e}x olarak kaydedip tekrar dene`);
      if (isPdf) bytes = await blobBytes(f); else if (/^image\//.test(f.type) || /^(jpe?g|png|webp|gif|bmp|hei[cf]|avif|svg|tiff?)$/.test(e)) ({ bytes, ...extra } = await imageToPdf(f)); else throw new Error('bu dosya türü desteklenmiyor');
      if (isPdf) {
        let pdf, pw;
        for (;;) { try { pdf = await openPdf(bytes, pw); break; } catch (x) { if (x?.name !== 'PasswordException') throw new Error('dosya bozuk veya PDF değil'); const a = await ask(pw === undefined ? 'Bu PDF şifreli' : 'Şifre yanlış', `${f.name} dosyasını açmak için şifresini yaz.`, [{ id: 'pw', label: 'Şifre', type: 'password' }], 'Aç'); if (!a) throw new Error('şifre girilmedi'); pw = a.pw; toast(`Açılıyor: ${f.name}`, 0); } }
        const L = await pdfLib(); let ok = false;
        try { const locked = pw !== undefined || pdf.numPages && !!(await pdf.getPermissions()), d = await L.PDFDocument.load(bytes, { updateMetadata: false, ...(locked ? { password: pw ?? '' } : {}) }); ok = true; if (d.isEncrypted || locked || /\/Encrypt\b/.test(tail(bytes))) { const plain = await d.save(); const t = await openPdf(plain); ok = t.numPages === pdf.numPages && await sameText(t, pdf); if (ok) { bytes = plain; unlocked = true; } } } catch (x) { console.warn('pdf-lib', x); ok = false; }
        if (!ok) { bytes = await flatten(pdf, (i, n) => toast(`Dosya onarılıyor: ${i} / ${n}`, 0)); flat = true; } pdf.loadingTask.destroy();
      }
      added.push(...await addDoc(f.name, bytes, extra));
    } catch (x) { console.warn(x); errs.push(`${f.name}: ${x.message}`); }
  }
  busy = false;
  if (added.length) { if (pages.length || past.length) commit([...pages, ...added]); else { pages = added; refresh(); } }
  if (errs.length) toast(errs.join('\n'), 9000);
  else if (flat) toast('Dosya onarılarak açıldı. Sayfaları resme çevrildi, bu yüzden içindeki yazı seçilemez.', 9000);
  else if (unlocked) toast('PDF açıldı. Buradan kaydedersen şifresiz olur.', 5000);
  else if (added.length) toast(`${added.length} sayfa eklendi.`, 2500); else hideToast();
  if (then && (added.length || opened)) runIntent(then);
}
const tail = b => new TextDecoder('latin1').decode(b.subarray(Math.max(0, b.length - 4096))) + new TextDecoder('latin1').decode(b.subarray(0, 4096));
async function sameText(a, b) { const t = async d => (await (await d.getPage(1)).getTextContent()).items.map(i => i.str).join(''); return await t(a) === await t(b); }
function pickFiles(accept, then, multiple = true) { intent = then || null; $('file').accept = accept || ''; $('file').multiple = multiple; $('file').click(); }

async function sample() {
  const L = await pdfLib(), d = await L.PDFDocument.create(), F = await fontSet(d), r = await F.get('LiberationSans'), b = await F.get('LiberationSans', true), red = L.rgb(.78, .22, .12);
  const T = [['Kira sözleşmesi (örnek)', ['Bu belge, uygulamayı denemen için hazırlanmış bir örnektir.', '', 'Kiracı: Ayşe Yılmaz', 'Başlangıç tarihi: 1 Şubat 2027', 'Aylık bedel: 18.500 TL', '', 'Yazıyı değiştir aracıyla bu satırlardan birine dokunup düzenleyebilirsin.', '', '', 'İmza:']], ['Ödeme planı (örnek)', [['Ay', 'Tutar', 'Durum'], ['Şubat', '18.500 TL', 'Ödendi'], ['Mart', '18.500 TL', 'Bekliyor'], ['Nisan', '18.500 TL', 'Bekliyor'], '', 'Bu sayfayı sürükleyip başa alabilirsin.']], ['Ek notlar (örnek)', ['Bu sayfayı seçip silebilir, döndürebilir', 'veya tek başına JPG olarak kaydedebilirsin.']]];
  for (const [h, ls] of T) { const p = d.addPage([595.28, 841.89]); p.drawRectangle({ x: 0, y: 800, width: 596, height: 42, color: red }); p.drawText(h, { x: 56, y: 720, size: 28, font: b }); ls.forEach((t, i) => [t].flat().forEach((q, j) => p.drawText(q, { x: 56 + j * 150, y: 670 - i * 26, size: 14, font: r }))); }
  addFiles([new File([await d.save()], 'Örnek belge.pdf', { type: 'application/pdf' })]);
}

/* ---------- eklenen öğeler: ölçme ve çizme ---------- */
// Öğe: {id, t:'text'|'img'|'rect'|'ink', x,y (PDF uzayında sol üst köşe), a (açı), o? (saydamlık), ...}
// text: ax (0|.5|1) verilirse x,y yazının sol, orta veya sağ üst noktasıdır; içindeki {n} ve {N} sayfa numarası olur.
const mctx = el('canvas').getContext('2d');
const FAM = { sans: 'LiberationSans', serif: 'LiberationSerif', mono: 'LiberationMono' };
const css = it => `${it.italic ? 'italic ' : ''}${it.bold ? '700 ' : ''}100px "DX ${FAM[it.font]}"`;
const BASE = .9465; // satır yüksekliği 1.2 iken Liberation yazı tabanı
const auto = it => it.t === 'text' && /\{n\}|\{N\}/.test(it.text);
const textOf = (it, p) => { if (!auto(it)) return it.text; const i = pages.findIndex(q => q.id === p.id); return it.text.replaceAll('{n}', i + 1).replaceAll('{N}', pages.length); };
function dims(it, text = it.text) {
  if (it.t !== 'text') return [it.w, it.h];
  mctx.font = css(it); const ls = text.split('\n');
  return [Math.max(it.mw || 0, ...ls.map(l => mctx.measureText(l).width * it.size / 100), it.size * .3), Math.max(it.mh || 0, ls.length * it.size * 1.2)];
}
function geom(it, p) { const text = it.t === 'text' ? textOf(it, p) : undefined, [w, h] = dims(it, text), t = it.a * Math.PI / 180, d = (it.ax || 0) * w; return { text, w, h, x: it.x - d * Math.cos(t), y: it.y - d * Math.sin(t) }; }
const inkPath = (it, k = 1) => it.pts.map(s => 'M' + s.map(q => `${(q[0] * it.w * k).toFixed(2)} ${(q[1] * it.h * k).toFixed(2)}`).join('L')).join('');
function paint(ctx, p, vp) {
  for (const it of p.items) {
    const g = geom(it, p), [x, y] = vp.convertToViewportPoint(g.x, g.y);
    ctx.save(); ctx.translate(x, y); ctx.rotate((vp.rotation - it.a) * Math.PI / 180); ctx.scale(vp.scale, vp.scale); if (it.o) ctx.globalAlpha = it.o;
    if (it.t === 'rect') { if (it.mark) ctx.globalCompositeOperation = 'multiply'; ctx.fillStyle = it.color; ctx.fillRect(0, 0, g.w, g.h); }
    else if (it.t === 'img') ctx.drawImage(assets[it.asset].img, 0, 0, g.w, g.h);
    else if (it.t === 'ink') { ctx.strokeStyle = it.color; ctx.lineWidth = it.lw; ctx.lineCap = ctx.lineJoin = 'round'; ctx.stroke(new Path2D(inkPath(it))); }
    else {
      if (it.bg) { ctx.fillStyle = it.bg; ctx.fillRect(-1, -1, g.w + 2, g.h + 2); }
      ctx.fillStyle = it.color; ctx.scale(it.size / 100, it.size / 100); ctx.font = css(it); ctx.textBaseline = 'alphabetic';
      g.text.split('\n').forEach((l, i) => ctx.fillText(l, 0, (BASE + i * 1.2) * 100));
    }
    ctx.restore();
  }
}
async function addAsset(bytes, id = uid()) {
  const u = URL.createObjectURL(new Blob([bytes], { type: 'image/png' })), img = new Image(); img.src = u; await img.decode();
  assets[id] = { bytes, url: u, img }; return id;
}
const rotOf = p => mod(p.base + p.rot), pageOf = p => docs[p.doc].pdf.getPage(p.src + 1);
async function pageCanvas(p, scale) { await fontReady; const pg = await pageOf(p), c = await renderPage(pg, rotOf(p), scale, p.crop); paint(c.getContext('2d'), p, c.vp); return c; }

/* ---------- sayfa ızgarası ---------- */
const cards = new Map(), thumbs = new Map(); // thumbs: içerik anahtarı -> blob url
const keyOf = p => `${p.doc}/${p.src}/${rotOf(p)}/${p.crop || ''}/${p.items.some(auto) ? pages.indexOf(p) + '/' + pages.length : ''}/${JSON.stringify(p.items)}`;
const queue = []; let running = 0;
const seen = new IntersectionObserver(es => es.forEach(e => { e.target.vis = e.isIntersecting; if (e.isIntersecting) want(e.target); }), { root: $('scroll'), rootMargin: '400px' });
function want(card) { const p = pages.find(q => q.id === card.dataset.id); if (!p || card.key === keyOf(p)) return; if (!queue.includes(card)) queue.push(card); pump(); }
async function pump() {
  if (running >= 2 || !queue.length) return; running++;
  const card = queue.shift(), p = pages.find(q => q.id === card.dataset.id);
  if (p) try {
    const k = keyOf(p); let u = thumbs.get(k);
    if (!u) { const v = viewOf(await pageOf(p), 1, 0, p.crop), c = await pageCanvas(p, 380 / Math.max(v.width, v.height)); u = URL.createObjectURL(await canvasBlob(c)); c.width = 0; thumbs.set(k, u); }
    card.key = k; card.pic.src = u; card.pic.hidden = false;
  } catch (e) { console.warn('thumb', e); }
  running--; pump();
}
function makeCard(p) {
  const c = el('div', { className: 'card', role: 'listitem' }); c.dataset.id = p.id;
  c.pic = el('img', { alt: '', draggable: false, hidden: true }); c.no = el('span', { className: 'no' }); c.srcl = el('div', { className: 'src' });
  const box = el('div', { className: 'thumb', tabIndex: 0 }, c.pic); box.setAttribute('role', 'checkbox'); c.box = box;
  box.onkeydown = e => { if (e.key === ' ' || e.key === 'Enter') { e.preventDefault(); toggle(p.id, e.shiftKey); } };
  c.append(box, c.no, c.srcl, el('button', { textContent: 'Düzenle', onclick: () => openEditor(p.id) }));
  seen.observe(c); return c;
}
function drawGrid() {
  const g = $('grid'), live = new Set(pages.map(p => p.id));
  for (const [id, c] of cards) if (!live.has(id)) { seen.unobserve(c); c.remove(); cards.delete(id); }
  pages.forEach((p, i) => {
    let c = cards.get(p.id); if (!c) cards.set(p.id, c = makeCard(p));
    if (g.children[i] !== c) g.insertBefore(c, g.children[i] || null);
    c.no.textContent = i + 1; c.srcl.textContent = `${docs[p.doc].name}, s. ${p.src + 1}`; c.srcl.title = c.srcl.textContent;
    c.box.setAttribute('aria-label', `Sayfa ${i + 1}`); if (c.vis) want(c);
  });
  drawSel();
}
function drawSel() {
  for (const [id, c] of cards) { c.classList.toggle('on', sel.has(id)); c.box.setAttribute('aria-checked', sel.has(id)); }
  $('selbar').hidden = !sel.size; if (sel.size) $('hint').hidden = true; $('selcount').textContent = `${sel.size} sayfa`;
  $('all').textContent = sel.size && sel.size === pages.length ? 'Seçimi kaldır' : 'Tümünü seç';
  $('undo').disabled = $('eundo').disabled = !past.length; $('redo').disabled = $('eredo').disabled = !future.length;
  $('export').disabled = $('all').disabled = !pages.length;
}
function toggle(id, range) {
  const i = pages.findIndex(p => p.id === id), a = pages.findIndex(p => p.id === anchor);
  if (range && a >= 0) for (let k = Math.min(a, i); k <= Math.max(a, i); k++) sel.add(pages[k].id);
  else sel.has(id) ? sel.delete(id) : sel.add(id);
  anchor = id; drawSel();
}

/* sürükleyerek sıralama */
let drag = null;
$('grid').addEventListener('pointerdown', e => {
  const c = e.target.closest('.card'); if (!c || e.button || e.target.closest('button') || drag) return;
  drag = { c, id: c.dataset.id, pid: e.pointerId, x: e.clientX, y: e.clientY, on: false, touch: e.pointerType !== 'mouse', shift: e.shiftKey };
  if (drag.touch) drag.timer = setTimeout(() => drag && startDrag(), 320);
});
function startDrag() {
  drag.on = true; drag.ids = sel.has(drag.id) ? pages.filter(p => sel.has(p.id)).map(p => p.id) : [drag.id]; navigator.vibrate?.(15);
  drag.ghost = el('div', { id: 'ghost' }, el('img', { src: drag.c.pic.src })); if (drag.ids.length > 1) drag.ghost.append(el('b', { textContent: drag.ids.length })); document.body.append(drag.ghost);
  drag.ids.forEach(id => cards.get(id).classList.add('drag')); moveDrag(drag.x, drag.y); autoScroll();
}
function moveDrag(x, y) {
  drag.x = x; drag.y = y; drag.ghost.style.left = x + 'px'; drag.ghost.style.top = y + 'px';
  const over = document.elementFromPoint(x, y)?.closest?.('.card'); if (!over || drag.ids.includes(over.dataset.id)) return;
  const r = over.getBoundingClientRect(), after = x > r.left + r.width / 2, g = $('grid');
  let ref = after ? over.nextElementSibling : over; const moving = drag.ids.map(id => cards.get(id));
  while (ref && moving.includes(ref)) ref = ref.nextElementSibling;
  moving.forEach(m => g.insertBefore(m, ref));
}
function autoScroll() { if (!drag?.on) return; const s = $('scroll'), r = s.getBoundingClientRect(); if (drag.y < r.top + 60) s.scrollTop -= 10; else if (drag.y > r.bottom - 60) s.scrollTop += 10; requestAnimationFrame(autoScroll); }
addEventListener('pointermove', e => {
  if (!drag || e.pointerId !== drag.pid) return;
  if (drag.on) return moveDrag(e.clientX, e.clientY);
  if (Math.hypot(e.clientX - drag.x, e.clientY - drag.y) > 8) { if (drag.touch) { clearTimeout(drag.timer); drag = null; } else startDrag(); }
});
$('grid').addEventListener('touchmove', e => { if (drag?.on) e.preventDefault(); }, { passive: false });
$('grid').addEventListener('contextmenu', e => { if (drag?.touch) e.preventDefault(); });
function endDrag(e, ok) {
  if (!drag || e.pointerId !== drag.pid) return; clearTimeout(drag.timer); const d = drag; drag = null;
  if (!d.on) { if (ok) toggle(d.id, d.shift); return; }
  d.ghost.remove(); d.ids.forEach(id => cards.get(id)?.classList.remove('drag'));
  const order = [...$('grid').children].map(c => pages.find(p => p.id === c.dataset.id));
  if (ok && order.some((p, i) => p !== pages[i])) commit(order); else drawGrid();
}
addEventListener('pointerup', e => endDrag(e, true)); addEventListener('pointercancel', e => endDrag(e, false));

// "1-3, 6" -> [[0,1,2],[5]]; geçersizse null
function parseRanges(s, n) {
  const out = [];
  for (const part of s.split(/[,;]+/).map(x => x.trim()).filter(Boolean)) {
    const m = part.match(/^(\d+)(?:\s*[-–]\s*(\d+))?$/); if (!m) return null;
    const a = +m[1], b = +(m[2] ?? a); if (a < 1 || b > n || b < a) return null;
    out.push(Array.from({ length: b - a + 1 }, (_, i) => a - 1 + i));
  }
  return out.length ? out : null;
}
const picked = () => sel.size ? pages.filter(p => sel.has(p.id)) : pages;
const swap = (ids, f) => commit(pages.map(p => ids.has(p.id) ? f(p) : p));
const ACT = {
  del() { commit(pages.filter(p => !sel.has(p.id))); toast('Silindi. Geri al ile döndürebilirsin.', 3000); },
  cw() { swap(sel, p => ({ ...p, rot: mod(p.rot + 90) })); },
  ccw() { swap(sel, p => ({ ...p, rot: mod(p.rot - 90) })); },
  dup() { commit(pages.flatMap(p => sel.has(p.id) ? [p, { ...p, id: uid() }] : [p])); },
  left() { const a = [...pages]; for (let i = 1; i < a.length; i++) if (sel.has(a[i].id) && !sel.has(a[i - 1].id)) [a[i - 1], a[i]] = [a[i], a[i - 1]]; commit(a); },
  right() { const a = [...pages]; for (let i = a.length - 2; i >= 0; i--) if (sel.has(a[i].id) && !sel.has(a[i + 1].id)) [a[i + 1], a[i]] = [a[i], a[i + 1]]; commit(a); },
  save() { openExport('sel'); },
};
$('selbar').onclick = e => ACT[e.target.closest('button')?.dataset.act]?.();
$('all').onclick = () => { sel = sel.size === pages.length ? new Set() : new Set(pages.map(p => p.id)); drawSel(); };
$('range').onchange = e => {
  if (!e.target.value.trim()) return; const r = parseRanges(e.target.value, pages.length);
  if (!r) return toast(`Sayfaları 1-3, 6 gibi yaz. Belgede ${pages.length} sayfa var.`);
  sel = new Set(r.flat().map(i => pages[i].id)); drawSel();
};
$('undo').onclick = $('eundo').onclick = undo; $('redo').onclick = $('eredo').onclick = redo;
$('file').onchange = e => { const f = [...e.target.files]; e.target.value = ''; addFiles(f); };
$('file').addEventListener('cancel', () => { intent = null; });
$('add').onclick = () => pickFiles(''); $('cam').onclick = () => $('camfile').click();
$('camfile').onchange = e => { const f = [...e.target.files]; e.target.value = ''; addFiles(f); };
let clearArm = 0;
$('clear').onclick = () => {
  if (Date.now() - clearArm > 4000) { clearArm = Date.now(); return toast('Tüm sayfalar kapanacak. Emin isen Kapat’a bir kez daha bas.', 4000); }
  clearArm = 0; pages = []; past = []; future = []; sel.clear(); for (const k in docs) { docs[k].pdf.loadingTask.destroy(); delete docs[k]; }
  thumbs.forEach(u => URL.revokeObjectURL(u)); thumbs.clear(); clearTimeout(persistT); hideToast(); $('range').value = '';
  $('start').hidden = false; $('work').hidden = true; drawGrid(); idb('readwrite', s => { s.getAllKeys().onsuccess = e => e.target.result.forEach(k => { if (k !== 'office') s.delete(k); }); });
};
addEventListener('dragover', e => { if (e.dataTransfer?.types.includes('Files')) { e.preventDefault(); document.body.classList.add('drop'); } });
addEventListener('dragleave', e => { if (!e.relatedTarget) document.body.classList.remove('drop'); });
addEventListener('drop', e => { document.body.classList.remove('drop'); if (O.cur) return; if (e.dataTransfer?.files.length) { e.preventDefault(); if ($('editor').hidden) addFiles(e.dataTransfer.files); } });
addEventListener('paste', e => { if (O.cur || e.target.closest?.('input,textarea') || !e.clipboardData?.files.length) return; e.preventDefault(); if ($('editor').hidden) addFiles(e.clipboardData.files); else putImage(e.clipboardData.files[0]); });
addEventListener('keydown', e => {
  if (O.cur || e.target.closest('input,textarea,select,dialog')) return; const c = e.ctrlKey || e.metaKey, k = e.key.toLowerCase(), ed = !$('editor').hidden;
  if (c && k === 'z') { e.preventDefault(); e.shiftKey ? redo() : undo(); }
  else if (c && k === 'y') { e.preventDefault(); redo(); }
  else if (c && k === 's' && pages.length && !ed) { e.preventDefault(); openExport('all'); }
  else if (ed && k === 'escape') { if (tool) setTool(null); else if (cur) pickItem(null); else closeEditor(); }
  else if (ed && cur && (k === 'delete' || k === 'backspace')) { e.preventDefault(); removeItem(); }
  else if (ed && cur && k.startsWith('arrow')) { e.preventDefault(); const it = item(), d = e.shiftKey ? 10 : 1, [x, y] = vp.convertToViewportPoint(it.x, it.y), [nx, ny] = vp.convertToPdfPoint(x + (k === 'arrowright' ? d : k === 'arrowleft' ? -d : 0), y + (k === 'arrowdown' ? d : k === 'arrowup' ? -d : 0)); live({ x: nx, y: ny }, 'move'); }
  else if (ed && !cur && (k === 'arrowright' || k === 'arrowleft')) go(k === 'arrowright' ? 1 : -1);
  else if (!ed && c && k === 'a' && pages.length) { e.preventDefault(); sel = new Set(pages.map(p => p.id)); drawSel(); }
  else if (!ed && sel.size && (k === 'delete' || k === 'backspace')) ACT.del();
  else if (!ed && k === 'escape') { sel.clear(); drawSel(); }
});

/* ---------- sayfa düzenleyici ---------- */
let edId = null, zoom = 1, vp = null, cur = null, tool = null, lastTyped = null, edSeq = 0;
const draw = { kind: 'box', color: '#c8371e', lw: 2 };
const page = () => pages.find(p => p.id === edId);
const item = () => page()?.items.find(i => i.id === cur);
const setItems = items => commit(pages.map(p => p.id === edId ? { ...p, items } : p));
const putItem = it => { const p = page(); setItems(p.items.some(i => i.id === it.id) ? p.items.map(i => i.id === it.id ? it : i) : [...p.items, it]); };
const TIP = { text: 'Yazının geleceği yere dokun.', replace: 'Değiştirmek istediğin satıra dokun.', mark: 'Vurgulanacak yerin üzerinde sürükle.', cover: 'Kapatılacak yerin üzerinde sürükle.', pen: 'Sayfaya çizebilirsin. Bitince Kalem’e tekrar bas.', shape: 'Şekli çizmek için sürükle.', crop: 'Sayfada kalacak bölümü sürükleyerek seç.', form: 'Kutuları doldur, sonra Formu uygula’ya bas.' };
const DRAG = /^(mark|cover|pen|shape|crop)$/;

function openEditor(id) { edId = id; cur = null; zoom = 1; $('editor').hidden = false; hideToast(); setTool(null); return edRefresh(true); }
function closeEditor() { $('editor').hidden = true; edId = cur = null; setTool(null); }
async function edRefresh(full) {
  const p = page(); if (!p) return closeEditor(); if (cur && !item()) cur = null;
  $('epos').textContent = `${pages.indexOf(p) + 1} / ${pages.length}`; $('eprev').disabled = pages[0] === p; $('enext').disabled = pages.at(-1) === p;
  lastTyped = null;
  if (full) {
    const seq = ++edSeq, pg = await pageOf(p); await fontReady; if (seq !== edSeq) return;
    const v1 = viewOf(pg, 1, rotOf(p), p.crop), box = $('stagewrap'), fit = Math.min((box.clientWidth - 32) / v1.width, Math.max((box.clientHeight - 32) / v1.height, Math.min(1.3, (box.clientWidth - 32) / v1.width)));
    vp = viewOf(pg, fit * zoom, rotOf(p), p.crop); $('stage').style.width = vp.width + 'px'; $('stage').style.height = vp.height + 'px'; drawItems();
    const c = await renderPage(pg, rotOf(p), vp.scale * Math.min(devicePixelRatio || 1, 2.5), p.crop); if (seq !== edSeq) return;
    const cv = $('cv'); cv.width = c.width; cv.height = c.height; cv.getContext('2d', { willReadFrequently: true }).drawImage(c, 0, 0); c.width = 0;
    if (tool === 'replace') showHits(); if (tool === 'form') showForm();
  } else drawItems();
}
const SVG = 'http://www.w3.org/2000/svg';
function place(n, it) {
  const g = geom(it, page()), [x, y] = vp.convertToViewportPoint(g.x, g.y), s = vp.scale;
  n.style.cssText = `transform:translate(${x}px,${y}px) rotate(${vp.rotation - it.a}deg);width:${g.w * s}px;height:${g.h * s}px;`; if (it.o) n.style.opacity = it.o;
  if (it.t === 'rect') { n.style.background = it.color; if (it.mark) n.style.mixBlendMode = 'multiply'; }
  if (it.t === 'ink') { const q = n.querySelector('path'); q.setAttribute('d', inkPath(it, s)); q.setAttribute('stroke', it.color); q.setAttribute('stroke-width', it.lw * s); }
  if (it.t === 'text') { n.firstChild.data = g.text; Object.assign(n.style, { fontFamily: `"DX ${FAM[it.font]}"`, fontWeight: it.bold ? 700 : 400, fontStyle: it.italic ? 'italic' : 'normal', fontSize: it.size * s + 'px', color: it.color }); if (it.bg) { n.style.background = it.bg; n.style.boxShadow = `0 0 0 ${s}px ${it.bg}`; } }
}
function drawItems() {
  $('layer').querySelectorAll('.it').forEach(n => n.remove());
  for (const it of page().items) {
    const n = el('div', { className: 'it' + (it.id === cur ? ' sel' : '') + (it.wm ? ' wm' : '') }); n.dataset.id = it.id;
    if (it.t === 'text') n.append(document.createTextNode('')); if (it.t === 'img') n.append(el('img', { src: assets[it.asset].url, alt: '' }));
    if (it.t === 'ink') { const q = document.createElementNS(SVG, 'svg'); q.append(document.createElementNS(SVG, 'path')); n.append(q); }
    place(n, it); if (it.id === cur) n.append(el('i')); $('layer').append(n);
  }
  drawProps();
}
function pickItem(id, focus) { cur = id; lastTyped = null; drawItems(); if (focus) { const t = $('p-text'); t?.focus(); t?.select(); } }
function removeItem() { const id = cur; cur = null; setItems(page().items.filter(i => i.id !== id)); drawItems(); }
// Yazarken her harf ayrı bir geri alma adımı olmasın diye aynı alandaki değişiklikler birleştirilir.
function live(patch, field) {
  const next = { ...item(), ...patch }, tag = cur + field;
  if (lastTyped === tag) { future = []; pages = pages.map(p => p.id === edId ? { ...p, items: p.items.map(i => i.id === cur ? next : i) } : p); refresh(); } else { putItem(next); lastTyped = tag; }
  const n = $('layer').querySelector('.it.sel'); if (n) place(n, next);
}
const btn = (id, text, f, on) => { const b = el('button', { id, textContent: text, onclick: f }); if (on !== undefined) { b.setAttribute('aria-pressed', !!on); if (on) b.className = 'main'; } return b; };
function drawProps() {
  const b = $('props'), it = item(); b.replaceChildren(); b.hidden = false;
  if (!it) {
    if (tool === 'shape' || tool === 'pen') {
      if (tool === 'shape') for (const [k, l] of [['box', 'Kutu'], ['oval', 'Daire'], ['line', 'Çizgi'], ['arrow', 'Ok'], ['tick', 'Tik'], ['cross', 'Çarpı']]) b.append(btn('d-' + k, l, () => { draw.kind = k; drawProps(); }, draw.kind === k));
      const c = el('input', { id: 'd-color', type: 'color', value: draw.color }), w = el('input', { id: 'd-lw', type: 'range', min: 1, max: 14, step: .5, value: draw.lw }); c.oninput = () => draw.color = c.value; w.oninput = () => draw.lw = +w.value; b.append(el('label', {}, 'Renk', c), el('label', {}, 'Kalınlık', w)); return;
    }
    if (tool === 'form') { b.append(btn('formok', 'Formu uygula', applyForm)); b.firstChild.className = 'main'; return; }
    if (page()?.crop && (!tool || tool === 'crop')) { b.append(btn('uncrop', 'Kırpmayı kaldır', () => { const { crop, ...rest } = page(); commit(pages.map(p => p.id === edId ? rest : p)); edRefresh(true); }), btn('cropall', 'Aynısını tüm sayfalara uygula', () => cropAll())); return; }
    b.hidden = true; return;
  }
  if (it.t === 'text') {
    const t = el('textarea', { id: 'p-text', value: it.text, rows: 1 }); t.setAttribute('aria-label', 'Yazı'); t.oninput = () => live({ text: t.value }, 'text');
    const f = el('select', { id: 'p-font' }, new Option('Düz yazı tipi', 'sans'), new Option('Tırnaklı yazı tipi', 'serif'), new Option('Daktilo', 'mono')); f.value = it.font; f.setAttribute('aria-label', 'Yazı tipi'); f.onchange = () => live({ font: f.value }, 'font');
    const s = el('input', { id: 'p-size', type: 'number', min: 4, max: 200, value: Math.round(it.size * 10) / 10, step: 'any' }); s.oninput = () => { if (+s.value >= 4 && +s.value <= 400) live({ size: +s.value }, 'size'); };
    b.append(t, f, el('label', {}, 'Boyut', s), btn('p-bold', 'Kalın', () => { live({ bold: !item().bold }, 'bold'); drawItems(); }, it.bold), btn('p-italic', 'Eğik', () => { live({ italic: !item().italic }, 'italic'); drawItems(); }, it.italic));
  }
  if (it.t !== 'img') { const c = el('input', { id: 'p-color', type: 'color', value: it.color }); c.oninput = () => live({ color: c.value }, 'color'); b.append(el('label', {}, 'Renk', c)); }
  if (it.t === 'rect' && !it.mark) { const c = el('input', { id: 'p-perm', type: 'checkbox', checked: !!it.perm }); c.onchange = () => { live({ perm: c.checked }, 'perm'); }; b.append(el('label', { title: 'Kaydederken sayfa resme çevrilir, böylece alttaki yazı dosyada kalmaz' }, c, 'Alttakini dosyadan kalıcı sil')); }
  if (it.t !== 'rect') b.append(btn('p-turn', 'Döndür', () => { const i = item(), g = geom(i, page()), t = i.a * Math.PI / 180, cx = g.x + g.w / 2 * Math.cos(t) + g.h / 2 * Math.sin(t), cy = g.y + g.w / 2 * Math.sin(t) - g.h / 2 * Math.cos(t), a = i.a - 15, q = a * Math.PI / 180; live({ a, ax: 0, x: cx - g.w / 2 * Math.cos(q) - g.h / 2 * Math.sin(q), y: cy - g.w / 2 * Math.sin(q) + g.h / 2 * Math.cos(q) }, 'turn'); }));
  b.append(btn('p-copy', 'Çoğalt', () => { const i = item(), [x, y] = vp.convertToViewportPoint(i.x, i.y), [nx, ny] = vp.convertToPdfPoint(x + 16, y + 16), n = { ...i, id: uid(), x: nx, y: ny }; putItem(n); pickItem(n.id); }));
  if (pages.length > 1) b.append(btn('p-every', 'Tüm sayfalara koy', () => { const i = item(); commit(pages.map(p => p.id === edId ? p : { ...p, items: [...p.items, { ...i, id: uid() }] })); toast(`${pages.length} sayfaya kondu.`, 2500); }));
  b.append(btn('p-del', 'Sil', removeItem), btn('p-ok', 'Tamam', () => pickItem(null)));
}
function setTool(t) {
  tool = t; $('tools').querySelectorAll('button').forEach(b => b.setAttribute('aria-pressed', b.dataset.tool === t)); $('etip').textContent = TIP[t] || '';
  $('layer').className = DRAG.test(t || '') ? 'arm' : t || ''; $('layer').querySelectorAll('.hit,.ff').forEach(n => n.remove()); cur = null; if (edId && page()) drawItems(); else $('props').hidden = true;
}
$('tools').onclick = e => {
  const t = e.target.closest('button')?.dataset.tool; if (!t) return;
  if (t === 'sign') { setTool(null); return openSign(); } if (t === 'image') { setTool(null); return $('imgfile').click(); }
  setTool(tool === t ? null : t); if (tool === 'replace') showHits(); if (tool === 'form') showForm();
};
$('edone').onclick = closeEditor;
const go = d => { const i = pages.indexOf(page()) + d; if (pages[i]) { edId = pages[i].id; cur = null; setTool(DRAG.test(tool || '') && tool !== 'crop' ? tool : null); $('stagewrap').scrollTop = 0; edRefresh(true); } };
$('eprev').onclick = () => go(-1); $('enext').onclick = () => go(1);
const setZoom = z => { const w = $('stagewrap'), fx = (w.scrollLeft + w.clientWidth / 2) / w.scrollWidth, fy = (w.scrollTop + w.clientHeight / 2) / w.scrollHeight; zoom = Math.min(5, Math.max(.4, z)); edRefresh(true).then(() => { w.scrollLeft = fx * w.scrollWidth - w.clientWidth / 2; w.scrollTop = fy * w.scrollHeight - w.clientHeight / 2; }); };
$('zin').onclick = () => setZoom(zoom * 1.3); $('zout').onclick = () => setZoom(zoom / 1.3);
let wheelT, wheelZ = 1; $('stagewrap').addEventListener('wheel', e => { if (!e.ctrlKey) return; e.preventDefault(); wheelZ *= Math.exp(-e.deltaY / 300); clearTimeout(wheelT); wheelT = setTimeout(() => { setZoom(zoom * wheelZ); wheelZ = 1; }, 80); }, { passive: false });
let rsT, rsW = innerWidth; addEventListener('resize', () => { clearTimeout(rsT); rsT = setTimeout(() => { if (edId && innerWidth !== rsW) edRefresh(true); rsW = innerWidth; }, 200); });

const toPdf = (cx, cy) => { const r = $('layer').getBoundingClientRect(); return vp.convertToPdfPoint(cx - r.left, cy - r.top); };
const ARC = Array.from({ length: 49 }, (_, i) => [.5 + Math.cos(i * Math.PI / 24) / 2, .5 + Math.sin(i * Math.PI / 24) / 2]);
function shapePts(kind, fx, fy, w, h) { // fx, fy: ters yöne çekildi mi
  if (kind === 'box') return [[[0, 0], [1, 0], [1, 1], [0, 1], [0, 0]]]; if (kind === 'oval') return [ARC]; if (kind === 'tick') return [[[0, .55], [.38, 1], [1, 0]]]; if (kind === 'cross') return [[[0, 0], [1, 1]], [[1, 0], [0, 1]]];
  const a = [fx ? 1 : 0, fy ? 1 : 0], b = [1 - a[0], 1 - a[1]]; if (kind === 'line') return [[a, b]]; const dx = (b[0] - a[0]) * w, dy = (b[1] - a[1]) * h, L = Math.hypot(dx, dy) || 1, s = Math.min(16, L * .35), head = t => { const c = Math.cos(t), q = Math.sin(t), ux = -dx / L * s, uy = -dy / L * s; return [b[0] + (ux * c - uy * q) / w, b[1] + (ux * q + uy * c) / h]; }; return [[a, b], [head(.5), b, head(-.5)]];
}
let mv = null, justDrew = -1e9; // çizimi bitiren dokunuşun click olayı seçimi bozmasın
$('layer').addEventListener('pointerdown', e => {
  if (e.button || mv) return; const n = e.target.closest('.it');
  if (tool === 'pen') { e.preventDefault(); const s = document.createElementNS(SVG, 'svg'); s.classList.add('live'); const q = document.createElementNS(SVG, 'path'); q.setAttribute('stroke', draw.color); q.setAttribute('stroke-width', draw.lw * vp.scale); s.append(q); $('layer').append(s); const r = $('layer').getBoundingClientRect(); mv = { kind: 'pen', pid: e.pointerId, q, g: s, r, pts: [[e.clientX - r.left, e.clientY - r.top]] }; }
  else if (DRAG.test(tool || '')) { e.preventDefault(); const g = el('div', { className: 'it rub ' + tool }); $('layer').append(g); mv = { kind: 'rect', pid: e.pointerId, x: e.clientX, y: e.clientY, g }; }
  else if (n && !tool) { e.preventDefault(); document.activeElement?.blur?.(); const grip = e.target.tagName === 'I'; if (cur !== n.dataset.id) pickItem(n.dataset.id); const it = item(); mv = { kind: grip ? 'size' : 'move', pid: e.pointerId, x: e.clientX, y: e.clientY, it, next: it, node: $('layer').querySelector('.it.sel') }; }
});
addEventListener('pointermove', e => {
  if (!mv || e.pointerId !== mv.pid) return;
  if (mv.kind === 'pen') { for (const q of (e.getCoalescedEvents?.() || []).concat(e)) { const p = [q.clientX - mv.r.left, q.clientY - mv.r.top], l = mv.pts.at(-1); if (Math.hypot(p[0] - l[0], p[1] - l[1]) > 1.2) mv.pts.push(p); } mv.q.setAttribute('d', 'M' + mv.pts.map(p => p.join(' ')).join('L')); return; }
  const dx = e.clientX - mv.x, dy = e.clientY - mv.y, s = vp.scale;
  if (mv.kind === 'rect') { const r = $('layer').getBoundingClientRect(); mv.g.style.transform = `translate(${Math.min(mv.x, e.clientX) - r.left}px,${Math.min(mv.y, e.clientY) - r.top}px)`; mv.g.style.width = Math.abs(dx) + 'px'; mv.g.style.height = Math.abs(dy) + 'px'; return; }
  if (!mv.moved && Math.hypot(dx, dy) < 4) return; mv.moved = true; const it = mv.it;
  if (mv.kind === 'move') { const [x, y] = vp.convertToViewportPoint(it.x, it.y), [nx, ny] = vp.convertToPdfPoint(x + dx, y + dy); mv.next = { ...it, x: nx, y: ny }; }
  else {
    const t = -(vp.rotation - it.a) * Math.PI / 180, lx = (dx * Math.cos(t) - dy * Math.sin(t)) / s, ly = (dx * Math.sin(t) + dy * Math.cos(t)) / s, { w, h } = geom(it, page());
    if (it.t === 'rect' || it.t === 'ink') mv.next = { ...it, w: Math.max(4, w + lx), h: Math.max(4, h + ly) };
    else { const k = Math.max(.1, (w + lx) / w); mv.next = it.t === 'img' ? { ...it, w: w * k, h: h * k } : { ...it, size: Math.min(400, Math.max(4, it.size * k)) }; }
  }
  place(mv.node, mv.next);
});
function endMove(e, ok) {
  if (!mv || e.pointerId !== mv.pid) return; const m = mv; mv = null;
  if (m.kind === 'pen') {
    m.g.remove(); justDrew = e.timeStamp; if (!ok) return; if (m.pts.length < 2) m.pts.push([m.pts[0][0] + .5, m.pts[0][1]]); const xs = m.pts.map(p => p[0]), ys = m.pts.map(p => p[1]), x0 = Math.min(...xs), y0 = Math.min(...ys), w = Math.max(1, Math.max(...xs) - x0), h = Math.max(1, Math.max(...ys) - y0), [x, y] = vp.convertToPdfPoint(x0, y0);
    putItem({ id: uid(), t: 'ink', x, y, a: vp.rotation, w: w / vp.scale, h: h / vp.scale, color: draw.color, lw: draw.lw, pts: [m.pts.map(p => [+((p[0] - x0) / w).toFixed(4), +((p[1] - y0) / h).toFixed(4)])] }); drawItems();
  } else if (m.kind === 'rect') {
    justDrew = e.timeStamp; m.g.remove(); let w = Math.abs(e.clientX - m.x), h = Math.abs(e.clientY - m.y); const flat = tool === 'shape' && /line|arrow/.test(draw.kind); if (!ok || (flat ? Math.hypot(w, h) < 5 : w < 5 || h < 5)) return; w = Math.max(w, .5); h = Math.max(h, .5);
    const [x, y] = toPdf(Math.min(m.x, e.clientX), Math.min(m.y, e.clientY)), at = { id: uid(), x, y, a: vp.rotation, w: w / vp.scale, h: h / vp.scale };
    if (tool === 'crop') { const [x1, y1] = toPdf(Math.max(m.x, e.clientX), Math.max(m.y, e.clientY)), v = vp.viewBox, cl = (n, a, b) => Math.min(Math.max(n, a), b), c = [cl(Math.min(x, x1), v[0], v[2]), cl(Math.min(y, y1), v[1], v[3]), cl(Math.max(x, x1), v[0], v[2]), cl(Math.max(y, y1), v[1], v[3])]; if (c[2] - c[0] < 10 || c[3] - c[1] < 10) return; commit(pages.map(p => p.id === edId ? { ...p, crop: c } : p)); setTool(null); edRefresh(true); return; }
    const it = tool === 'shape' ? { ...at, t: 'ink', color: draw.color, lw: draw.lw, pts: shapePts(draw.kind, e.clientX < m.x, e.clientY < m.y, at.w, at.h) } : { ...at, t: 'rect', color: tool === 'mark' ? '#ffe14d' : '#ffffff', mark: tool === 'mark', perm: tool === 'cover' }; setTool(null); putItem(it); pickItem(it.id);
  } else if (ok && m.moved) { lastTyped = null; putItem(m.next); drawItems(); } else if (m.moved) drawItems();
}
addEventListener('pointerup', e => endMove(e, true)); addEventListener('pointercancel', e => endMove(e, false));
$('layer').addEventListener('click', e => {
  if (e.timeStamp - justDrew < 400) return;
  if (tool === 'text') { const [x, y] = toPdf(e.clientX, e.clientY - 9 * vp.scale), it = { id: uid(), t: 'text', x, y, a: vp.rotation, text: 'Yazı', size: 14, font: 'sans', bold: false, color: '#111111' }; setTool(null); putItem(it); pickItem(it.id, true); }
  else if (!tool && cur && !e.target.closest('.it')) pickItem(null);
});
async function cropAll() { // kırpma oranını her sayfanın kendi boyutuna uygular
  const p = page(), v = (await pageOf(p)).view, r = [(p.crop[0] - v[0]) / (v[2] - v[0]), (p.crop[1] - v[1]) / (v[3] - v[1]), (p.crop[2] - v[0]) / (v[2] - v[0]), (p.crop[3] - v[1]) / (v[3] - v[1])];
  commit(await Promise.all(pages.map(async q => { const w = (await pageOf(q)).view; return { ...q, crop: [w[0] + r[0] * (w[2] - w[0]), w[1] + r[1] * (w[3] - w[1]), w[0] + r[2] * (w[2] - w[0]), w[1] + r[3] * (w[3] - w[1])] }; }))); toast('Tüm sayfalar kırpıldı.', 2500);
}

/* ---------- sayfadaki yazılar ---------- */
async function lines(p) {
  if (p.ocr) return { pg: await pageOf(p), out: p.ocr };
  const pg = await pageOf(p), tc = await pg.getTextContent(), out = [];
  for (const t of tc.items) {
    if (!t.str?.trim()) continue; const m = t.transform, size = Math.hypot(m[2], m[3]) || Math.hypot(m[0], m[1]), ang = Math.atan2(m[1], m[0]); if (size < 2) continue;
    const c = Math.cos(ang), s = Math.sin(ang), u = m[4] * c + m[5] * s, v = -m[4] * s + m[5] * c, l = out.at(-1), str = t.str.replace(/[\u0000-\u001f]/g, '');
    if (l && l.fn === t.fontName && Math.abs(l.ang - ang) < .01 && Math.abs(l.v - v) < size * .2 && Math.abs(l.size - size) < .5 && u - l.u - l.w > -size * .5 && u - l.u - l.w < size * .9) { const gap = u - l.u - l.w; l.text += (gap > size * .15 && !/\s$/.test(l.text) ? ' ' : '') + str; l.w = u + t.width - l.u; }
    else out.push({ text: str, x: m[4], y: m[5], u, v, w: t.width, size, ang, fn: t.fontName, fam: tc.styles[t.fontName]?.fontFamily || '' });
  }
  return { pg, out };
}
function fontInfo(pg, l) { let F = {}; try { F = pg.commonObjs.get(l.fn) || F; } catch {} const n = F.name || ''; return { bold: !!(F.bold || F.black) || /bold|black|heavy|semibold|demi/i.test(n), italic: !!F.italic || /ital|obli/i.test(n), mono: /cour|mono|consol/i.test(n) || l.fam === 'monospace', serif: (/times|serif|roman|georgia|garamond|cambria|book|minion/i.test(n) && !/sans/i.test(n)) || l.fam === 'serif' }; }
// Kutunun PDF uzayındaki sınırları
function bounds(it, p) { const g = geom(it, p), t = it.a * Math.PI / 180, c = Math.cos(t), s = Math.sin(t), q = [[0, 0], [g.w, 0], [0, g.h], [g.w, g.h]].map(([a, b]) => [g.x + a * c + b * s, g.y + a * s - b * c]); return [Math.min(...q.map(v => v[0])), Math.min(...q.map(v => v[1])), Math.max(...q.map(v => v[0])), Math.max(...q.map(v => v[1]))]; }
// Kullanıcının düzenlemeleri işlenmiş satırlar: kapatılan sözcükler çıkar, eklenen yazılar girer
async function contentLines(p, { added = true, all = true } = {}) {
  const { pg, out } = await lines(p); if (!p.ocr) await pg.getOperatorList(); const kill = p.items.filter(i => (i.t === 'rect' && !i.mark && (all || i.perm)) || (all && i.t === 'text' && i.bg)).map(i => bounds(i, p)); let res = out.map(l => ({ ...l, ...(p.ocr ? { serif: true } : fontInfo(pg, l)) }));
  if (kill.length) res = res.flatMap(l => {
    const c = Math.cos(l.ang), s = Math.sin(l.ang); mctx.font = '100px "DX LiberationSans"'; const tw = mctx.measureText(l.text).width || 1, keep = []; let run = null;
    for (const m of l.text.matchAll(/\S+\s*/g)) { const a = mctx.measureText(l.text.slice(0, m.index)).width / tw * l.w, w = mctx.measureText(m[0]).width / tw * l.w, xs = [a, a + w * .97].flatMap(d => [[d, -l.size * .1], [d, l.size * .65]]).map(([d, h]) => [l.x + d * c - h * s, l.y + d * s + h * c]), b = [Math.min(...xs.map(v => v[0])), Math.min(...xs.map(v => v[1])), Math.max(...xs.map(v => v[0])), Math.max(...xs.map(v => v[1]))]; if (kill.some(k => b[0] < k[2] - .5 && b[2] > k[0] + .5 && b[1] < k[3] - .5 && b[3] > k[1] + .5)) { run = null; continue; } if (run) { run.text += m[0]; run.w = a + w - run.a; } else keep.push(run = { ...l, text: m[0], a, x: l.x + a * c, y: l.y + a * s, w }); }
    return keep;
  });
  if (p.crop) res = res.filter(l => { const x = l.x + l.w / 2 * Math.cos(l.ang), y = l.y + l.w / 2 * Math.sin(l.ang); return x > p.crop[0] && x < p.crop[2] && y > p.crop[1] && y < p.crop[3]; });
  if (added) for (const i of p.items) if (i.t === 'text' && !i.wm) { const g = geom(i, p), t = i.a * Math.PI / 180; g.text.split('\n').forEach((x, k) => { if (!x.trim()) return; mctx.font = css(i); const d = (BASE + k * 1.2) * i.size; res.push({ text: x, x: g.x + d * Math.sin(t), y: g.y - d * Math.cos(t), w: mctx.measureText(x).width * i.size / 100, size: i.size, ang: t, bold: i.bold, italic: i.italic, serif: i.font === 'serif', mono: i.font === 'mono', color: i.color }); }); }
  return { pg, out: res };
}
/* mevcut yazıyı değiştirme: satırın üstünü kapatıp aynı yere yeni yazı koyar */
async function showHits() {
  const p = page(), { pg, out } = await lines(p); if (tool !== 'replace' || page() !== p) return; $('layer').querySelectorAll('.hit').forEach(n => n.remove());
  if (!out.length) { setTool(null); if (await askOcr([p])) { setTool('replace'); showHits(); } return; }
  for (const l of out) {
    const it = { id: uid(), t: 'text', x: l.x - Math.sin(l.ang) * l.size * BASE, y: l.y + Math.cos(l.ang) * l.size * BASE, a: l.ang * 180 / Math.PI, text: l.text, size: Math.round(l.size * 100) / 100, font: 'sans', bold: false, color: '#000000', mw: l.w, mh: l.size * 1.2 };
    const n = el('button', { className: 'hit', title: l.text }); n.setAttribute('aria-label', l.text); const [x, y] = vp.convertToViewportPoint(it.x, it.y);
    n.style.cssText = `left:0;top:0;transform:translate(${x}px,${y}px) rotate(${vp.rotation - it.a}deg);width:${l.w * vp.scale}px;height:${l.size * 1.2 * vp.scale}px`;
    n.onclick = e => {
      e.stopPropagation(); const f = p.ocr ? { serif: true } : fontInfo(pg, l); it.bold = !!f.bold; it.italic = !!f.italic; it.font = f.mono ? 'mono' : f.serif ? 'serif' : 'sans'; const r = n.getBoundingClientRect(), o = $('layer').getBoundingClientRect(), k = $('cv').width / o.width;
      Object.assign(it, colors($('cv'), (r.left - o.left) * k, (r.top - o.top) * k, r.width * k, r.height * k)); setTool(null); putItem(it); pickItem(it.id, true);
    };
    $('layer').append(n);
  }
}
function colors(cv, x, y, w, h) { // kutudaki en yaygın renk zemin, ona en uzak renk yazı rengi sayılır
  x = Math.max(0, Math.floor(x)); y = Math.max(0, Math.floor(y)); w = Math.min(cv.width - x, Math.ceil(w)); h = Math.min(cv.height - y, Math.ceil(h)); if (w < 1 || h < 1) return { bg: '#ffffff' };
  const d = cv.getContext('2d').getImageData(x, y, w, h).data, cnt = new Map(); for (let i = 0; i < d.length; i += 4) { const c = d[i] << 16 | d[i + 1] << 8 | d[i + 2]; cnt.set(c, (cnt.get(c) || 0) + 1); }
  const rgb = c => [c >> 16, c >> 8 & 255, c & 255], hex = c => '#' + c.toString(16).padStart(6, '0'), bg = [...cnt].reduce((a, b) => b[1] > a[1] ? b : a)[0], B = rgb(bg);
  let ink = 0, far = -1; for (const c of cnt.keys()) { const D = rgb(c).reduce((s, q, i) => s + Math.abs(q - B[i]), 0); if (D > far) { far = D; ink = c; } } return { bg: hex(bg), color: hex(ink) };
}

/* ---------- form doldurma ---------- */
const formVals = {}; // belge -> {alan adı: değer}
async function showForm() {
  const p = page(), pg = await pageOf(p), an = (await pg.getAnnotations()).filter(a => a.subtype === 'Widget' && !a.readOnly && a.fieldName && /^(Tx|Btn|Ch)$/.test(a.fieldType) && !a.pushButton); if (tool !== 'form' || page() !== p) return; $('layer').querySelectorAll('.ff').forEach(n => n.remove());
  if (!an.length) { setTool(null); return toast('Bu sayfada doldurulabilir form alanı yok. Yazı ekle ile üzerine yazabilirsin.', 6000); }
  const V = formVals[p.doc] ??= {};
  an.forEach((a, k) => {
    const n = a.fieldName, set = v => { V[n] = v; }; let i; const val = V[n] ?? a.fieldValue;
    if (a.checkBox || a.radioButton) { i = el('input', { type: a.checkBox ? 'checkbox' : 'radio', name: 'ff-' + n, checked: a.checkBox ? (typeof val === 'boolean' ? val : !!val && val !== 'Off') : val === a.buttonValue }); i.onchange = () => set(a.checkBox ? i.checked : a.buttonValue); }
    else if (a.fieldType === 'Ch') { i = el('select', {}, new Option('', ''), ...a.options.map(o => new Option(o.displayValue, o.displayValue))); i.value = [val].flat()[0] ?? ''; i.onchange = () => set(i.value); }
    else { i = el(a.multiLine ? 'textarea' : 'input', { value: val || '' }); if (a.maxLen) i.maxLength = a.maxLen; i.oninput = () => set(i.value); }
    i.id = 'ff' + k; i.classList.add('ff'); i.setAttribute('aria-label', a.alternativeText || n); i.title = a.alternativeText || n; const [x0, y0] = vp.convertToViewportPoint(a.rect[0], a.rect[1]), [x1, y1] = vp.convertToViewportPoint(a.rect[2], a.rect[3]), h = Math.abs(y1 - y0); i.style.cssText = `left:${Math.min(x0, x1)}px;top:${Math.min(y0, y1)}px;width:${Math.abs(x1 - x0)}px;height:${h}px;font-size:${Math.min(16 * vp.scale, h * .62)}px`; $('layer').append(i);
  });
}
async function applyForm() {
  const p = page(), id = p.doc, V = formVals[id] || {}; if (!Object.keys(V).length) { setTool(null); return; }
  try {
    const L = await pdfLib(), d = await L.PDFDocument.load(docs[id].bytes, { updateMetadata: false }), F = await fontSet(d), form = d.getForm();
    for (const [n, v] of Object.entries(V)) { let f; try { f = form.getField(n); } catch { continue; } if (f instanceof L.PDFCheckBox) v ? f.check() : f.uncheck(); else if (f instanceof L.PDFRadioGroup) { const o = f.getOptions(); f.select(o.includes(v) ? v : o[+v] ?? o[0]); } else if (f instanceof L.PDFDropdown || f instanceof L.PDFOptionList) v ? f.select(v) : f.clear(); else if (f instanceof L.PDFTextField) f.setText(v || undefined); }
    form.updateFieldAppearances(await F.get('LiberationSans')); const bytes = await d.save({ updateFieldAppearances: false }), nid = uid(); docs[nid] = { ...docs[id], id: nid, bytes, pdf: await openPdf(bytes) }; idb('readwrite', s => s.put(bytes, 'doc:' + nid)); delete formVals[id];
    commit(pages.map(q => q.doc === id ? { ...q, doc: nid } : q)); setTool(null); await edRefresh(true); toast('Form dolduruldu.', 2500);
  } catch (e) { console.error(e); toast('Form uygulanamadı: ' + e.message); }
}

/* resim ve imza */
async function dropImage(bytes, ratio) {
  const asset = await addAsset(bytes), img = assets[asset].img, W = vp.width / vp.scale, H = vp.height / vp.scale; let w = W * ratio, h = w * img.naturalHeight / img.naturalWidth; if (h > H * .6) { w *= H * .6 / h; h = H * .6; }
  const b = $('stagewrap').getBoundingClientRect(), s = $('layer').getBoundingClientRect(), cx = (Math.max(b.left, s.left) + Math.min(b.right, s.right)) / 2, cy = (Math.max(b.top, s.top) + Math.min(b.bottom, s.bottom)) / 2;
  const [x, y] = toPdf(cx - w * vp.scale / 2, cy - h * vp.scale / 2), it = { id: uid(), t: 'img', asset, x, y, a: vp.rotation, w, h }; putItem(it); pickItem(it.id);
}
$('imgfile').onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f) putImage(f); };
async function putImage(f) { try { await dropImage(await blobBytes(await canvasBlob(toCanvas(await readImage(f), 2000))), .4); } catch (x) { toast(`${f.name}: ${x.message}`); } }
const pad = $('pad'), pc = pad.getContext('2d'); let ink = '#1d3fbf', stroke = null, drawn = false, saved = null;
$('inks').append(...[['#1d3fbf', 'Mavi'], ['#111111', 'Siyah'], ['#c8371e', 'Kırmızı']].map(([c, n]) => { const b = el('button', { type: 'button', className: 'ink', title: n, onclick() { ink = c; $('inks').childNodes.forEach(q => q.setAttribute('aria-pressed', q === b)); } }); b.style.background = c; b.setAttribute('aria-label', n); b.setAttribute('aria-pressed', c === ink); return b; }));
const clearPad = () => { pc.clearRect(0, 0, pad.width, pad.height); drawn = false; };
function openSign() { clearPad(); try { saved = localStorage.getItem('imza'); } catch {} $('padlast').hidden = !saved; $('dsign').showModal(); }
const at = e => { const r = pad.getBoundingClientRect(); return [(e.clientX - r.left) * pad.width / r.width, (e.clientY - r.top) * pad.height / r.height]; };
pad.onpointerdown = e => { pad.setPointerCapture(e.pointerId); stroke = at(e); drawn = true; pc.fillStyle = ink; pc.beginPath(); pc.arc(...stroke, 4, 0, 7); pc.fill(); };
pad.onpointermove = e => { if (!stroke) return; for (const q of (e.getCoalescedEvents?.() || []).concat(e)) { const p = at(q); pc.strokeStyle = ink; pc.lineWidth = 8; pc.lineCap = 'round'; pc.beginPath(); pc.moveTo(...stroke); pc.lineTo(...p); pc.stroke(); stroke = p; } };
pad.onpointerup = pad.onpointercancel = () => stroke = null;
$('padclear').onclick = clearPad; $('padcancel').onclick = () => $('dsign').close();
$('padok').onclick = async () => {
  if (!drawn) return toast('Önce kutuya imzanı çiz.'); const d = pc.getImageData(0, 0, pad.width, pad.height).data; let x0 = pad.width, y0 = pad.height, x1 = 0, y1 = 0;
  for (let y = 0; y < pad.height; y++) for (let x = 0; x < pad.width; x++) if (d[(y * pad.width + x) * 4 + 3]) { x0 = Math.min(x0, x); x1 = Math.max(x1, x); y0 = Math.min(y0, y); y1 = Math.max(y1, y); }
  const c = el('canvas', { width: x1 - x0 + 1, height: y1 - y0 + 1 }); c.getContext('2d').drawImage(pad, -x0, -y0); $('dsign').close();
  if ($('keepsign').checked) try { localStorage.setItem('imza', c.toDataURL()); } catch {}
  await dropImage(await blobBytes(await canvasBlob(c)), .3);
};
$('padlast').onclick = async () => { $('dsign').close(); await dropImage(Uint8Array.from(atob(saved.split(',')[1]), c => c.charCodeAt(0)), .3); };

/* ---------- taranmış yazıyı tanıma (OCR) ---------- */
let ocrWorker;
async function ocr(list, note) {
  ocrWorker ??= (async () => {
    await script('ocr/tesseract.min.js'); const simd = WebAssembly.validate(new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0, 1, 5, 1, 96, 0, 1, 123, 3, 2, 1, 0, 10, 10, 1, 8, 0, 65, 0, 253, 15, 253, 98, 11]));
    const langs = await Promise.all(['tur', 'eng'].map(async code => { const r = await fetch(url(`vendor/ocr/${code}.txt`)); if (!r.ok) throw new Error('dil verisi inmedi'); return { code, data: Uint8Array.from(atob(await r.text()), c => c.charCodeAt(0)) }; }));
    return window.Tesseract.createWorker(langs, 1, { workerPath: url('vendor/ocr/worker.min.js'), corePath: url(`vendor/ocr/tesseract-core-${simd ? 'simd-' : ''}lstm.wasm.js`), workerBlobURL: false, cacheMethod: 'none', gzip: true });
  })().catch(e => { ocrWorker = null; throw new Error('yazı tanıma yüklenemedi (' + (e?.message || e) + ')'); });
  const w = await ocrWorker, res = new Map(); let i = 0;
  for (const p of list) {
    note?.(++i, list.length); const pg = await pageOf(p), v = viewOf(pg, 1, rotOf(p)), c = await renderPage(pg, rotOf(p), Math.min(3.2, 2600 / Math.max(v.width, v.height) * 1.1)), { data } = await w.recognize(c, {}, { blocks: true, text: false }), out = [];
    for (const l of (data.blocks || []).flatMap(b => b.paragraphs).flatMap(q => q.lines)) { const ws = l.words.filter(q => q.confidence > 25 && q.text.trim()); if (!ws.length) continue; let run = []; const push = () => { if (!run.length) return; const x0 = run[0].bbox.x0, x1 = run.at(-1).bbox.x1, t = (x0 - l.bbox.x0) / Math.max(1, l.bbox.x1 - l.bbox.x0), by = l.baseline.y0 + (l.baseline.y1 - l.baseline.y0) * t, [x, y] = c.vp.convertToPdfPoint(x0, by), text = run.map(q => q.text).join(' '); mctx.font = '100px "DX LiberationSerif"'; const hh = (l.bbox.y1 - l.bbox.y0) / c.vp.scale, ww = (x1 - x0) / c.vp.scale, byW = ww / (mctx.measureText(text).width / 100), size = Math.min(hh * 1.15, Math.max(hh * .7, byW)); out.push({ text, x, y, w: ww, size: Math.round(size * 2) / 2, ang: rotOf(p) * Math.PI / 180, fn: 'ocr', fam: 'serif' }); run = []; }; for (const q of ws) { if (run.length && q.bbox.x0 - run.at(-1).bbox.x1 > (l.bbox.y1 - l.bbox.y0) * 1.3) push(); run.push(q); } push(); }
    c.width = 0; res.set(p.id, out);
  }
  pages = pages.map(p => res.has(p.id) ? { ...p, ocr: res.get(p.id) } : p); past = past.map(s => s.map(p => res.has(p.id) ? { ...p, ocr: res.get(p.id) } : p)); refresh(); return [...res.values()].some(r => r.length);
}
async function askOcr(list) { const a = await ask('Bu sayfada yazı yok', 'Büyük ihtimalle taranmış bir görüntü. İçindeki yazıyı tanımamı ister misin? İlk seferde birkaç MB veri iner.', [], 'Yazıyı tanı'); if (!a) return false; try { const ok = await ocr(list, (i, n) => toast(`Yazı tanınıyor: ${i} / ${n}`, 0)); toast(ok ? 'Yazı tanındı.' : 'Okunabilir yazı bulunamadı.', 3000); return ok; } catch (e) { toast('Olmadı: ' + e.message); return false; } }
const noText = async p => !p.ocr && !(await lines(p)).out.length;

/* ---------- PDF oluşturma ---------- */
const col = (L, h) => L.rgb(...[1, 3, 5].map(i => parseInt(h.slice(i, i + 2), 16) / 255));
async function ghost(L, pg, F, ls) { // görünmez ama aranabilir ve seçilebilir yazı
  for (const l of ls) { const f = await F.get('LiberationSans'), t = l.text.trim(); if (!t) continue; const parts = await F.split(t, 'LiberationSans'), nat = parts.reduce((s, [q, g]) => s + (g ? g.widthOfTextAtSize(q, l.size) : 0), 0) || 1, sq = l.w / nat; let d = 0; for (const [q, g] of parts) { if (!g) continue; pg.pushOperators(L.pushGraphicsState(), L.setCharacterSqueeze(sq * 100), L.setTextRenderingMode(L.TextRenderingMode.Invisible)); pg.drawText(q, { x: l.x + d * Math.cos(l.ang), y: l.y + d * Math.sin(l.ang), size: l.size, font: g || f, rotate: L.radians(l.ang) }); pg.pushOperators(L.popGraphicsState()); d += g.widthOfTextAtSize(q, l.size) * sq; } }
}
async function buildPdf(list, note) {
  const L = await pdfLib(), { PDFDocument, degrees, BlendMode } = L, load = id => PDFDocument.load(docs[id].bytes, { updateMetadata: false }), burn = p => p.items.some(i => i.perm);
  const ids = [...new Set(list.filter(p => !burn(p)).map(p => p.doc))]; let out, target; await fontReady;
  // Belge olduğu gibi duruyorsa üzerinde çalış: form alanları, bağlantılar ve içindekiler korunur.
  if (ids.length === 1 && !list.some(burn) && list.length === docs[ids[0]].pdf.numPages && list.every((p, i) => p.src === i)) { out = await load(ids[0]); target = out.getPages(); }
  else {
    out = await PDFDocument.create(); target = [];
    for (const id of ids) {
      const src = await load(id), rounds = []; try { if (src.catalog.lookup(L.PDFName.of('AcroForm'))) src.getForm().flatten({ updateFieldAppearances: false }); } catch (e) { console.warn('form düzleştirilemedi', e); }
      // aynı sayfanın kopyaları ayrı turda kopyalanır ki birbirinden bağımsız olsun
      list.forEach((p, i) => { if (p.doc !== id || burn(p)) return; let r = rounds.find(q => !q.some(j => list[j].src === p.src)); if (!r) rounds.push(r = []); r.push(i); });
      for (const r of rounds) (await out.copyPages(src, r.map(i => list[i].src))).forEach((pg, k) => target[r[k]] = pg);
    }
    for (let i = 0; i < list.length; i++) { if (target[i]) { out.addPage(target[i]); continue; } target[i] = out.addPage([100, 100]); }
  }
  const F = await fontSet(out), pics = {};
  for (let i = 0; i < list.length; i++) {
    const p = list[i], pg = target[i]; if (i % 5 === 0) { note?.(i + 1, list.length); await pause(); }
    if (burn(p)) { // kalıcı kapatma: sayfanın kendisi değil, görüntüsü yazılır; kalan yazılar aranabilir katman olur
      const c = await pageCanvas(p, 200 / 72), w = c.vp.width / c.vp.scale, h = c.vp.height / c.vp.scale, pic = await out.embedJpg(await blobBytes(await canvasBlob(c, 'image/jpeg', .93))); pg.setSize(w, h); pg.drawImage(pic, { x: 0, y: 0, width: w, height: h }); const v = viewOf(await pageOf(p), 1, rotOf(p), p.crop);
      await ghost(L, pg, F, (await contentLines(p)).out.map(l => { const [x, y] = v.convertToViewportPoint(l.x, l.y); return { ...l, x, y: h - y, ang: l.ang - rotOf(p) * Math.PI / 180 }; })); c.width = 0; continue;
    }
    if (p.rot) pg.setRotation(degrees(rotOf(p))); if (p.crop) pg.setCropBox(p.crop[0], p.crop[1], p.crop[2] - p.crop[0], p.crop[3] - p.crop[1]); if (p.ocr?.length) await ghost(L, pg, F, p.ocr);
    for (const it of p.items) {
      const { w, h, x, y, text } = geom(it, p), t = it.a * Math.PI / 180, rotate = degrees(it.a), opacity = it.o, pt = (rx, dn) => ({ x: x + rx * Math.cos(t) + dn * Math.sin(t), y: y + rx * Math.sin(t) - dn * Math.cos(t) });
      if (it.t === 'rect') pg.drawRectangle({ ...pt(0, h), width: w, height: h, rotate, color: col(L, it.color), blendMode: it.mark ? BlendMode.Multiply : undefined });
      else if (it.t === 'img') pg.drawImage(pics[it.asset] ??= await out.embedPng(assets[it.asset].bytes), { ...pt(0, h), width: w, height: h, rotate, opacity });
      else if (it.t === 'ink') { const q = it.pts.map(s => s.map(v => pt(v[0] * w, v[1] * h))), ops = [L.pushGraphicsState(), L.setStrokingColor(col(L, it.color)), L.setLineWidth(it.lw), L.setLineCap(1), L.setLineJoin(1)]; for (const s of q) s.forEach((v, k) => ops.push(k ? L.lineTo(v.x, v.y) : L.moveTo(v.x, v.y))); pg.pushOperators(...ops, L.stroke(), L.popGraphicsState()); }
      else {
        if (it.bg) pg.drawRectangle({ ...pt(-1, h + 1), width: w + 2, height: h + 2, rotate, color: col(L, it.bg) });
        for (const [k, l] of text.split('\n').entries()) { let d = 0; for (const [s, f] of await F.split(l.replace(/\t/g, '    '), FAM[it.font], it.bold, it.italic)) { if (!f) { const c = el('canvas', { width: 160 * [...s].length, height: 160 }), z = c.getContext('2d'); z.font = '120px sans-serif'; z.fillText(s, 0, 122); const W = z.measureText(s).width / 120 * it.size; pg.drawImage(await out.embedPng(await blobBytes(await canvasBlob(c))), { ...pt(d, (k * 1.2 + .95 + 38 / 120 - .02) * it.size), width: c.width / 120 * it.size, height: 160 / 120 * it.size, rotate }); d += W; continue; } if (s) pg.drawText(s, { ...pt(d, (BASE + k * 1.2) * it.size), size: it.size, font: f, color: col(L, it.color), rotate, opacity }); d += f.widthOfTextAtSize(s, it.size); } }
      }
    }
  }
  return out.save();
}
async function shrink(bytes, level, note) { // resimleri küçültür ve yeniden sıkıştırır; yazılara dokunmaz
  const L = await pdfLib(), d = await L.PDFDocument.load(bytes, { updateMetadata: false }), N = L.PDFName.of, [max, q] = level === 'max' ? [1000, .5] : [1700, .72], ims = d.context.enumerateIndirectObjects().filter(([, o]) => o instanceof L.PDFRawStream && o.dict.get(N('Subtype')) === N('Image')); let k = 0;
  const masks = new Set(ims.flatMap(([, o]) => ['SMask', 'Mask'].map(m => o.dict.get(N(m))?.toString()).filter(Boolean)));
  for (const [ref, o] of ims) {
    if (++k % 4 === 0) { note?.(k, ims.length); await pause(); } if (masks.has(ref.toString()) || o.contents.length < 15000) continue; const D = o.dict, f = D.get(N('Filter'))?.toString().replace(/[[\]\s]/g, ''), W = D.lookup(N('Width'))?.asNumber(), H = D.lookup(N('Height'))?.asNumber(); if (!W || !H || D.get(N('ImageMask')) || D.get(N('Decode'))) continue;
    const cs = D.lookup(N('ColorSpace')), nm = cs instanceof L.PDFName ? cs.toString() : cs instanceof L.PDFArray && cs.lookup(0)?.toString() === '/ICCBased' ? ({ 1: '/DeviceGray', 3: '/DeviceRGB' })[cs.lookup(1).dict.lookup(N('N'))?.asNumber()] : null; if (nm !== '/DeviceRGB' && nm !== '/DeviceGray') continue;
    try {
      let src; if (f?.endsWith('/DCTDecode')) { let raw = o.contents; const pre = f.split('/').slice(1, -1); if (pre.length) raw = L.decodePDFRawStream(L.PDFRawStream.of(d.context.obj({ Filter: pre }), raw)).decode(); src = await createImageBitmap(new Blob([raw], { type: 'image/jpeg' })); } else if ((f === '/FlateDecode') && D.lookup(N('BitsPerComponent'))?.asNumber() === 8 && !D.get(N('DecodeParms'))) { const raw = L.decodePDFRawStream(o).decode(), n = nm === '/DeviceRGB' ? 3 : 1; if (raw.length < W * H * n || W * H > 3e7) continue; const id = new ImageData(W, H); for (let i = 0; i < W * H; i++) { id.data[i * 4] = raw[i * n]; id.data[i * 4 + 1] = raw[i * n + (n > 1)]; id.data[i * 4 + 2] = raw[i * n + (n > 1 ? 2 : 0)]; id.data[i * 4 + 3] = 255; } src = await createImageBitmap(id); } else continue;
      const s = Math.min(1, max / Math.max(W, H)), c = el('canvas', { width: Math.max(1, Math.round(W * s)), height: Math.max(1, Math.round(H * s)) }); c.getContext('2d').drawImage(src, 0, 0, c.width, c.height); src.close(); const b = await blobBytes(await canvasBlob(c, 'image/jpeg', q)); if (b.length > o.contents.length * .92) continue;
      const nd = {}; for (const [a, v] of D.entries()) if (!/^\/(Filter|DecodeParms|Width|Height|Length|ColorSpace|BitsPerComponent)$/.test(a.toString())) nd[a.decodeText()] = v; d.context.assign(ref, d.context.stream(b, { ...nd, Width: c.width, Height: c.height, ColorSpace: 'DeviceRGB', BitsPerComponent: 8, Filter: 'DCTDecode' }));
    } catch (e) { console.warn('resim küçültülemedi', e); }
  }
  const res = await d.save({ useObjectStreams: true }); return res.length < bytes.length ? res : bytes;
}
async function toA4(bytes) {
  const L = await pdfLib(), src = await L.PDFDocument.load(bytes, { updateMetadata: false }), out = await L.PDFDocument.create();
  for (const p of src.getPages()) { const r = mod(p.getRotation().angle), b = p.getCropBox(), e = p.node.Contents() && await out.embedPage(p, { left: b.x, bottom: b.y, right: b.x + b.width, top: b.y + b.height }), turn = r % 180 !== 0, w = turn ? b.height : b.width, h = turn ? b.width : b.height, A = w > h ? [841.89, 595.28] : [595.28, 841.89], k = Math.min(A[0] / w, A[1] / h), x = (A[0] - w * k) / 2, y = (A[1] - h * k) / 2, o = { 0: [x, y], 90: [x, y + h * k], 180: [x + w * k, y + h * k], 270: [x + w * k, y] }[r]; const q = out.addPage(A); if (e) q.drawPage(e, { x: o[0], y: o[1], width: b.width * k, height: b.height * k, rotate: L.degrees(-r) }); }
  return out.save();
}
async function protect(bytes, pw) { const L = await pdfLib(), d = await L.PDFDocument.load(bytes, { updateMetadata: false }); d.encrypt({ userPassword: pw, ownerPassword: pw, permissions: { printing: 'highResolution', modifying: true, copying: true, annotating: true, fillingForms: true, contentAccessibility: true, documentAssembly: true } }); return d.save({ useObjectStreams: false }); }

/* ---------- PDF'ten diğer türlere ---------- */
async function model(p, images) { const { out } = await contentLines(p), pg = await pageOf(p), v = viewOf(pg, 1, rotOf(p), p.crop), m = await C.pageModel(pg, v, out, { images }); if (images && m.lines.length) { const c = await renderPage(pg, rotOf(p), 1, p.crop); for (const l of m.lines) if (!l.color) { const q = colors(c, l.vx, l.vy - l.size * .75, l.w, l.size * .8).color; const n = parseInt((q || '#000000').slice(1), 16), dark = (n >> 16) + (n >> 8 & 255) + (n & 255); l.color = q && dark > 90 && dark < 700 ? q : undefined; } c.width = 0; } return m; }
async function toBlocks(list, note, images = true) {
  const ms = []; for (const [i, p] of list.entries()) { note(i + 1, list.length); ms.push(await model(p, images)); } const body = C.bodySize(ms.flatMap(m => m.lines)), out = [];
  for (const [i, m] of ms.entries()) { if (i) out.push({ t: 'break' }); if (!m.lines.length && !m.images.length && images) { const c = await pageCanvas(list[i], 1.8); out.push({ t: 'img', bytes: await blobBytes(await canvasBlob(c, 'image/jpeg', .88)), ext: 'jpg', w: m.w, h: m.h }); continue; } for (const im of m.images) im.canvas = im.canvas; out.push(...await C.modelToBlocks(m, body)); }
  const m0 = ms[0], left = Math.min(...ms.flatMap(m => m.lines.map(l => l.vx)), 72); return { blocks: out, size: { w: m0.w, h: m0.h, margin: Math.max(28, Math.min(72, left)), top: Math.max(24, Math.min(56, ...ms.flatMap(m => m.lines.map(l => l.vy - l.size)))), bottom: 24 } };
}
async function toXlsx(list, note) {
  await script('exceljs.min.js'); const wb = new window.ExcelJS.Workbook(); let any = false;
  for (const [i, p] of list.entries()) { note(i + 1, list.length); const m = await model(p, false), { rows, cols } = C.modelToRows(m), ws = wb.addWorksheet(`Sayfa ${i + 1}`); if (rows.length) any = true; for (const r of rows) { const x = ws.addRow(r.cells.map(s => C.toNumber(s) ?? (s || null))); if (r.bold) x.font = { bold: true }; } cols.forEach((c, k) => ws.getColumn(k + 1).width = Math.min(60, Math.max(9, ...rows.map(r => rows.length > 1 && r.cells.filter(Boolean).length < 2 ? 0 : r.cells[k].length + 2)))); }
  if (!any) throw new Error('bu sayfalarda yazı bulunamadı'); return new Uint8Array(await wb.xlsx.writeBuffer());
}
async function toPptx(list, note) {
  await script('pptxgen.bundle.js'); const P = new window.PptxGenJS(), v0 = viewOf(await pageOf(list[0]), 1, rotOf(list[0]), list[0].crop), W = v0.width / 72, H = v0.height / 72; P.defineLayout({ name: 'S', width: W, height: H }); P.layout = 'S';
  for (const [i, p] of list.entries()) { note(i + 1, list.length); const c = await pageCanvas(p, 2), k = Math.min(W / c.width, H / c.height), w = c.width * k, h = c.height * k; P.addSlide().addImage({ data: c.toDataURL('image/jpeg', .9), x: (W - w) / 2, y: (H - h) / 2, w, h }); c.width = 0; } return new Uint8Array(await P.write({ outputType: 'arraybuffer' }));
}

/* ---------- kaydet / dönüştür penceresi ---------- */
const PDFKINDS = [['pdf', 'Tek PDF', 'Sayfaları tek dosyada birleştirir'], ['split', 'Bölünmüş PDF', 'Birden çok dosyaya ayırır'], ['docx', 'Word (DOCX)', 'Yazı, tablo ve resimler düzenlenebilir'], ['xlsx', 'Excel (XLSX)', 'Tabloları hücrelere yerleştirir'], ['pptx', 'PowerPoint (PPTX)', 'Her sayfa bir slayt resmi'], ['jpg', 'JPG resim', 'Her sayfa bir resim olur'], ['png', 'PNG resim', 'Daha net, daha büyük'], ['webp', 'WebP resim', 'Web için küçük boyutlu'], ['txt', 'Düz metin', 'Sadece yazılar'], ['md', 'Markdown', 'Başlık ve tabloları korur'], ['html', 'Web sayfası (HTML)', 'Tarayıcıda açılır']];
let result = null, job = 0, ctx = 'pdf';
const kind = () => document.querySelector('[name=kind]:checked')?.value;
function xform() {
  const k = kind(), pdf = ctx === 'pdf'; job++; result = null; $('opts').hidden = false; $('xmsg').textContent = ''; $('xgo').textContent = k === 'topdf' ? 'Aç' : 'Hazırla'; $('xgo').disabled = false; $('xopen').hidden = true;
  $('wsplit').hidden = !pdf || k !== 'split'; $('wn').hidden = $('splitby').value !== 'n'; $('wr').hidden = $('splitby').value !== 'r'; $('wq').hidden = !pdf || !/^(jpg|png|webp)$/.test(k); $('wpdf').hidden = !(pdf && /^(pdf|split)$/.test(k)) && k !== 'pdf'; $('wscope').hidden = !pdf || !sel.size; $('wpaper').hidden = !pdf;
}
function openExport(scope = 'all', preset = {}) {
  ctx = O.cur ? 'office' : 'pdf'; const ks = ctx === 'pdf' ? PDFKINDS : O.KINDS[O.cur.kind], first = preset.kind || ks[0][0];
  $('kinds').replaceChildren(el('legend', { textContent: 'Ne olarak?' }), ...ks.map(([k, l, d]) => el('label', {}, el('input', { type: 'radio', name: 'kind', id: 'k-' + k, value: k, checked: k === first }), el('span', {}, el('b', { textContent: l }), d))));
  $('scope').options[1].text = `Seçili ${sel.size} sayfa`; $('scope').value = sel.size ? scope : 'all'; $('fname').value = (ctx === 'pdf' ? docs[(pages.find(p => docs[p.doc].name !== BLANK) || pages[0]).doc].name : O.cur.name).replace(/\.[^.]+$/, ''); $('small').value = preset.small || 'no'; $('paper').value = 'same'; $('pw').value = ''; xform(); if (!$('dexport').open) $('dexport').showModal(); (preset.focus ? $(preset.focus) : $('k-' + first))?.focus(); document.querySelector('[name=kind]:checked')?.scrollIntoView({ block: 'nearest' });
}
O.onSave(() => openExport()); $('export').onclick = () => openExport('all'); $('offsave').onclick = () => openExport(); $('fexport').onchange = e => { if (!/^(fname|pw)$/.test(e.target.id)) xform(); }; $('fexport').oninput = e => { if (result && /^(fname|pw|splitn|splitr)$/.test(e.target.id)) xform(); }; $('xcancel').onclick = () => { job++; $('dexport').close(); };
$('dexport').addEventListener('close', () => { job++; $('pw').value = ''; });
const size = n => n > 1e6 ? (n / 1e6).toFixed(1).replace('.', ',') + ' MB' : Math.max(1, Math.round(n / 1e3)) + ' KB';
const MIME = { pdf: 'application/pdf', zip: 'application/zip', txt: 'text/plain', md: 'text/markdown', html: 'text/html', csv: 'text/csv', jpg: 'image/jpeg', png: 'image/png', webp: 'image/webp', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' };
class Stop extends Error {}
$('fexport').onsubmit = async e => {
  e.preventDefault(); if (result) { const m = await saveBlob(result.fn, result.blob); if (m) $('xmsg').textContent = m; else { const n = result.fn; $('dexport').close(); toast(`${n} kaydedildi.`); } return; }
  const k = kind(), name = $('fname').value.trim().replace(/[\\/:*?"<>|]/g, '-') || 'belge', small = $('small').value, paper = $('paper').value, pw = $('pw').value; let files = [], groups, extra = '';
  const all = ctx === 'pdf' ? ($('scope').value === 'sel' ? pages.filter(p => sel.has(p.id)) : pages) : [];
  if (ctx === 'pdf' && k === 'split') {
    if ($('splitby').value === 'n') { const n = Math.max(1, Math.floor(+$('splitn').value || 1)); groups = []; for (let i = 0; i < all.length; i += n) groups.push(all.slice(i, i + n)); }
    else { const r = parseRanges($('splitr').value, all.length); if (!r) { $('xmsg').textContent = `Aralıkları 1-3, 4-7 gibi yaz. En fazla ${all.length} sayfa var.`; return; } groups = r.map(g => g.map(i => all[i])); }
  }
  const my = ++job, say = t => { if (my !== job) throw new Stop(); $('xmsg').textContent = t; }, note = (i, n) => say(`Sayfa ${i} / ${n}`); $('xgo').disabled = true; say('Hazırlanıyor…');
  const finish = async b => { const was = b.length; if (paper === 'a4' && ctx === 'pdf') b = await toA4(b); if (small !== 'no') { b = await shrink(b, small, (i, n) => say(`Resim ${i} / ${n}`)); extra = b.length < was * .97 ? `, küçültmeden önce ${size(was)}` : ', daha fazla küçülmüyor'; } return pw ? protect(b, pw) : b; };
  try {
    await fontReady;
    if (ctx === 'office') {
      files = await O.exportAs(k, name, note); say('Hazırlanıyor…');
      if (k === 'topdf') { const f = new File([files[0][1]], files[0][0], { type: MIME.pdf }); $('dexport').close(); closeOffice(); return addFiles([f]); } if (k === 'pdf') files[0][1] = await finish(files[0][1]);
    } else if (k === 'pdf') files.push([`${name}.pdf`, await finish(await buildPdf(all, note))]);
    else if (k === 'split') for (const [i, g] of groups.entries()) { say(`Dosya ${i + 1} / ${groups.length}`); files.push([groups.length > 1 ? `${name}-${String(i + 1).padStart(2, '0')}.pdf` : `${name}.pdf`, await finish(await buildPdf(g))]); }
    else if (/^(jpg|png|webp)$/.test(k)) for (const [i, p] of all.entries()) {
      note(i + 1, all.length); const c = await pageCanvas(p, docs[p.doc].ppp || +$('quality').value / 72), b = await canvasBlob(c, MIME[k], .9); if (b.type !== MIME[k]) throw new Error('bu tarayıcı WebP kaydedemiyor, PNG veya JPG seç'); files.push([all.length > 1 ? `${name}-${String(i + 1).padStart(2, '0')}.${k}` : `${name}.${k}`, await blobBytes(b)]); c.width = 0;
    } else if (k === 'pptx') files.push([`${name}.pptx`, await toPptx(all, note)]);
    else {
      const scan = []; for (const p of all) if (await noText(p)) scan.push(p.id); if (scan.length) { say('Yazı tanıma hazırlanıyor…'); await ocr(all.filter(p => scan.includes(p.id)), (i, n) => say(`Taranmış sayfadaki yazı tanınıyor: ${i} / ${n}`)); }
      const list = all.map(p => pages.find(q => q.id === p.id) || p); if (k === 'xlsx') files.push([`${name}.xlsx`, await toXlsx(list, note)]);
      else { const { blocks, size: s } = await toBlocks(list, note, k === 'docx' || k === 'html'); if (/txt|md/.test(k) && !blocks.some(b => b.runs?.length || b.rows)) throw new Error('bu sayfalarda yazı bulunamadı'); const T = q => new TextEncoder().encode(q); files.push([`${name}.${k}`, k === 'docx' ? await C.writeDocx(blocks, s) : k === 'txt' ? T('\ufeff' + C.blocksToText(blocks)) : k === 'md' ? T(C.blocksToMd(blocks)) : T(C.blocksToHtml(blocks, name))]); }
    }
    let [fn, data] = files[0]; if (files.length > 1) { const Z = await zipLib(), z = new Z(); files.forEach(([n, d]) => z.file(n, d)); data = await z.generateAsync({ type: 'uint8array' }); fn = `${name}.zip`; }
    say(''); result = { fn, data, blob: new Blob([data], { type: MIME[fn.split('.').pop()] }) }; $('opts').hidden = true; $('xmsg').textContent = `Hazır: ${fn} (${size(result.blob.size)}${files.length > 1 ? `, içinde ${files.length} dosya` : ''}${extra}${pw ? ', şifreli' : ''})`; $('xgo').textContent = 'Cihaza kaydet'; $('xopen').hidden = ctx !== 'pdf' || !/^(docx|xlsx)$/.test(k); $('xgo').disabled = false; $('xgo').focus();
  } catch (x) { if (x instanceof Stop) return; console.error(x); if (my === job) { $('xmsg').textContent = 'Olmadı: ' + x.message; $('xgo').disabled = false; } }
};
$('xopen').onclick = async () => { const { fn, data } = result; $('dexport').close(); try { await O.openOffice(/x?lsx$/.test(fn) ? 'excel' : 'word', fn, data); } catch (e) { toast('Açılamadı: ' + e.message); } };

/* ---------- Office ekranı ---------- */
function closeOffice() { O.close(); O.forget(); }
let offArm = 0; $('offclose').onclick = () => { if (Date.now() - offArm > 4000) { offArm = Date.now(); return toast('Belge kapanacak. Kaydettiysen Kapat’a bir kez daha bas.', 4000); } offArm = 0; hideToast(); closeOffice(); };
$('offname').onclick = async () => { const m = O.cur.name.match(/^(.*?)(\.[^.]+)?$/), a = await ask('Dosya adı', '', [{ id: 'n', label: 'Yeni ad', value: m[1] }]); if (a?.n.trim()) { O.cur.name = a.n.trim() + (m[2] || ''); $('offname').textContent = O.cur.name; } };
const make = { word: async () => ['Yeni belge.docx', await C.writeDocx([{ t: 'p', runs: [] }])], excel: async () => { await script('exceljs.min.js'); const w = new window.ExcelJS.Workbook(); w.addWorksheet('Sayfa1'); return ['Yeni tablo.xlsx', new Uint8Array(await w.xlsx.writeBuffer())]; }, slides: async () => ['Yeni sunu.pptx', await O.blankPptx()] };
async function blank(k) { toast('Hazırlanıyor…', 0); try { const [n, b] = await make[k](); await O.openOffice(k, n, b); } catch (e) { toast('Açılamadı: ' + e.message); } }

/* ---------- araçlar ---------- */
const POS = [['bc', 'Alt orta'], ['br', 'Alt sağ'], ['bl', 'Alt sol'], ['tc', 'Üst orta'], ['tr', 'Üst sağ'], ['tl', 'Üst sol']];
async function stamp(list, f) { const add = new Map(); for (const p of list) add.set(p.id, f(viewOf(await pageOf(p), 1, rotOf(p), p.crop), p)); commit(pages.map(p => add.has(p.id) ? { ...p, items: [...p.items, ...[add.get(p.id)].flat()] } : p)); }
const whom = () => sel.size ? `Seçili ${sel.size} sayfaya uygulanır.` : 'Tüm sayfalara uygulanır.';
const MENU = {
  async num() {
    const a = await ask('Sayfa numarası veya üst/alt yazı', whom() + ' {n} sayfa numarası, {N} toplam sayfa olur.', [{ id: 't', label: 'Yazı', value: '{n} / {N}' }, { id: 'pos', label: 'Yeri', type: 'select', options: POS }, { id: 's', label: 'Boyut', type: 'number', value: 11, min: 5, max: 60 }], 'Ekle'); if (!a?.t.trim()) return;
    await stamp(picked(), v => { const ax = { l: 0, c: .5, r: 1 }[a.pos[1]], s = Math.min(60, Math.max(5, +a.s || 11)), [x, y] = v.convertToPdfPoint(ax === .5 ? v.width / 2 : ax ? v.width - 36 : 36, a.pos[0] === 'b' ? v.height - 24 - s * 1.2 : 24); return { id: uid(), t: 'text', x, y, a: v.rotation, ax, text: a.t, size: s, font: 'sans', color: '#333333' }; });
  },
  async wm() {
    const a = await ask('Filigran', whom(), [{ id: 't', label: 'Yazı', value: 'TASLAK' }, { id: 'o', label: 'Koyuluk', type: 'select', value: '.18', options: [['.1', 'Çok açık'], ['.18', 'Açık'], ['.35', 'Belirgin']] }, { id: 'd', label: 'Yön', type: 'select', options: [['1', 'Çapraz'], ['0', 'Düz']] }, { id: 'c', label: 'Renk', type: 'color', value: '#c8371e' }], 'Ekle'); if (!a?.t.trim()) return; await fontReady;
    await stamp(picked(), v => { const t = a.d === '1' ? Math.atan2(v.height, v.width) : 0, it = { t: 'text', text: a.t, size: 100, font: 'sans', bold: true }, w = dims(it)[0], L = a.d === '1' ? Math.hypot(v.width, v.height) * .62 : v.width * .8, s = Math.min(160, L / w * 100), W = w * s / 100, H = s * 1.2 * a.t.split('\n').length, x0 = v.width / 2 - W / 2 * Math.cos(t) - H / 2 * Math.sin(t), y0 = v.height / 2 + W / 2 * Math.sin(t) - H / 2 * Math.cos(t), [x, y] = v.convertToPdfPoint(x0, y0); return { ...it, id: uid(), x, y, a: v.rotation + t * 180 / Math.PI, size: s, color: a.c, o: +a.o, wm: true }; });
  },
  async blank() { const L = await pdfLib(), at = sel.size ? pages.findLastIndex(p => sel.has(p.id)) : pages.length - 1, near = pages[at], v = near ? viewOf(await pageOf(near), 1, rotOf(near), near.crop) : { width: 595.28, height: 841.89 }, d = await L.PDFDocument.create(); d.addPage([v.width, v.height]); const [p] = await addDoc(BLANK, await d.save()); commit([...pages.slice(0, at + 1), p, ...pages.slice(at + 1)]); toast(`Boş sayfa ${at + 2}. sıraya eklendi.`, 2500); },
  rev() { commit([...pages].reverse()); }, odd() { sel = new Set(pages.filter((_, i) => i % 2 === 0).map(p => p.id)); drawSel(); }, even() { sel = new Set(pages.filter((_, i) => i % 2).map(p => p.id)); drawSel(); },
  async ocr() { const l = picked(); try { const ok = await ocr(l, (i, n) => toast(`Yazı tanınıyor: ${i} / ${n}`, 0)); toast(ok ? 'Yazı tanındı. PDF artık aranabilir olarak kaydedilir; Word’e de çevirebilirsin.' : 'Okunabilir yazı bulunamadı.', 6000); } catch (e) { toast('Olmadı: ' + e.message); } },
  small() { openExport(sel.size ? 'sel' : 'all', { kind: 'pdf', small: 'mid', focus: 'small' }); }, lock() { openExport(sel.size ? 'sel' : 'all', { kind: 'pdf', focus: 'pw' }); },
  clean() { const l = new Set(picked().map(p => p.id)); if (!pages.some(p => l.has(p.id) && (p.items.length || p.crop))) return toast('Kaldırılacak bir ekleme yok.', 2500); commit(pages.map(p => { if (!l.has(p.id)) return p; const { crop, ...r } = p; return { ...r, items: [] }; })); toast('Eklenenler ve kırpma kaldırıldı.', 2500); },
  async diff() {
    const ds = [...new Set(pages.map(p => p.doc))].filter(id => docs[id].name !== BLANK); if (ds.length < 2) return toast('Karşılaştırmak için iki belge aç: Dosya ekle ile ikincisini ekle.', 5000);
    const words = async id => { const o = []; for (const p of pages.filter(q => q.doc === id)) o.push(...(await contentLines(p)).out.flatMap(l => l.text.trim().split(/\s+/))); return o; }; toast('Karşılaştırılıyor…', 0); const [a, b] = [await words(ds[0]), await words(ds[1])]; hideToast();
    let s = 0; while (s < a.length && s < b.length && a[s] === b[s]) s++; let t = 0; while (t < a.length - s && t < b.length - s && a.at(-1 - t) === b.at(-1 - t)) t++; const A = a.slice(s, a.length - t), B = b.slice(s, b.length - t), box = $('diff'); box.replaceChildren(); if (A.length * B.length > 4e7) return toast('Belgeler karşılaştırmak için çok farklı veya çok uzun.');
    const n = A.length, m = B.length, T = Array.from({ length: n + 1 }, () => new Uint16Array(m + 1)); for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) T[i][j] = A[i] === B[j] ? T[i + 1][j + 1] + 1 : Math.max(T[i + 1][j], T[i][j + 1]);
    const ops = []; const put = (k, w) => { const l = ops.at(-1); l && l[0] === k ? l[1].push(w) : ops.push([k, [w]]); }; a.slice(0, s).forEach(w => put('', w)); let i = 0, j = 0; while (i < n || j < m) if (i < n && j < m && A[i] === B[j]) { put('', A[i]); i++; j++; } else if (j >= m || (i < n && T[i + 1][j] >= T[i][j + 1])) put('del', A[i++]); else put('ins', B[j++]); a.slice(a.length - t).forEach(w => put('', w));
    const ch = ops.filter(o => o[0]).length; $('diffsum').textContent = ch ? `${docs[ds[0]].name} ile ${docs[ds[1]].name} arasında ${ch} fark var. Üstü çizili olan ilk belgede, altı çizili olan ikinci belgede.` : 'İki belgenin yazıları aynı.';
    ops.forEach(([k, w], q) => { let x = w.join(' '); if (!k && w.length > 24) x = (q ? w.slice(0, 10).join(' ') : '') + ' … ' + (q < ops.length - 1 ? w.slice(-10).join(' ') : ''); box.append(k ? el(k, { textContent: x }) : x, ' '); }); $('ddiff').showModal();
  },
};
$('diffok').onclick = () => $('ddiff').close();
const MENUTXT = [['num', 'Sayfa numarası, üst/alt yazı'], ['wm', 'Filigran ekle'], ['ocr', 'Taranmış yazıyı tanı (OCR)'], ['small', 'PDF boyutunu küçült'], ['lock', 'Şifre koy'], ['blank', 'Boş sayfa ekle'], ['rev', 'Sayfa sırasını tersine çevir'], ['odd', 'Tek sayfaları seç'], ['even', 'Çift sayfaları seç'], ['diff', 'İki belgeyi karşılaştır'], ['clean', 'Eklediklerimi kaldır']];
$('menu').append(...MENUTXT.map(([k, t]) => el('button', { type: 'button', textContent: t, onclick: () => { $('dmenu').close(); MENU[k](); } }))); $('more').onclick = () => { $('menuwho').textContent = whom(); $('dmenu').showModal(); }; $('menuno').onclick = () => $('dmenu').close();

const PDF = '.pdf,application/pdf', IMG = 'image/*,.heic,.heif,.tif,.tiff', WORD = '.docx,.docm,.odt,.rtf,.txt,.md,.html,.htm,.epub';
// [grup, [[ad, dosya türü, sonra yapılacak iş]]]  iş: x:tür (kaydet penceresi) | ed:araç | m:menü | w:ipucu | o:tür (Office kaydet) | b:boş belge
const TILES = [
  ['Düzenle', [['PDF düzenle', PDF, 'ed:'], ['PDF imzala', PDF, 'ed:sign'], ['PDF form doldur', PDF, 'ed:form'], ['Word düzenle', WORD, ''], ['Excel düzenle', '.xlsx,.xlsm,.csv,.tsv', ''], ['PowerPoint düzenle', '.pptx', ''], ['Yeni Word belgesi', null, 'b:word'], ['Yeni Excel tablosu', null, 'b:excel'], ['Yeni sunu', null, 'b:slides']]],
  ['Sayfalar', [['PDF birleştir', PDF + ',' + IMG + ',.docx', 'w:Dosyaları sürükleyerek sırala, bitince Kaydet’e bas.'], ['PDF böl', PDF, 'x:split'], ['Sayfa sil, sırala, döndür', PDF, 'w:Sayfalara dokunup seç; alttaki düğmelerle sil, döndür veya taşı.'], ['PDF kırp', PDF, 'ed:crop'], ['Sayfa numarası ekle', PDF, 'm:num'], ['Filigran ekle', PDF, 'm:wm']]],
  ['PDF’e çevir', [['Word → PDF', WORD, 'o:pdf'], ['Excel → PDF', '.xlsx,.xlsm,.csv,.tsv', 'o:pdf'], ['PowerPoint → PDF', '.pptx', 'o:pdf'], ['Resim → PDF', IMG, 'x:pdf'], ['Metin, HTML, e-kitap → PDF', WORD, 'o:pdf']]],
  ['PDF’ten çevir', [['PDF → Word', PDF, 'x:docx'], ['PDF → Excel', PDF, 'x:xlsx'], ['PDF → PowerPoint', PDF, 'x:pptx'], ['PDF → JPG', PDF, 'x:jpg'], ['PDF → metin', PDF, 'x:txt']]],
  ['Diğer', [['PDF küçült', PDF, 'm:small'], ['PDF’e şifre koy', PDF, 'm:lock'], ['PDF şifresini kaldır', PDF, 'x:pdf'], ['Taranmış yazıyı tanı (OCR)', PDF + ',' + IMG, 'm:ocr'], ['Resim türünü değiştir', IMG, 'x:jpg'], ['İki PDF’i karşılaştır', PDF, 'm:diff']]],
];
function runIntent(t) { const [k, v] = [t[0] === 'e' ? 'ed' : t[0], t.slice(t.indexOf(':') + 1)]; if (k === 'o') { if (O.cur) openExport('all', { kind: v }); } else if (O.cur || !pages.length) return; else if (k === 'x') openExport('all', { kind: v }); else if (k === 'm') MENU[v](); else if (k === 'w') toast(v, 7000); else if (k === 'ed') openEditor(pages[0].id).then(() => { if (v) $('tools').querySelector(`[data-tool=${v}]`).click(); }); }
$('tiles').append(...TILES.map(([g, ts]) => el('div', {}, el('h2', { textContent: g }), ...ts.map(([n, a, t]) => el('button', { textContent: n, onclick: () => a === null ? blank(t.slice(2)) : pickFiles(a, t) })))));
$('pick').onclick = () => pickFiles(''); $('newword').onclick = () => blank('word'); $('sample').onclick = () => sample().catch(e => toast(e.message));

/* bilgisayara uygulama olarak kurma (Claude masaüstü uygulamasında) */
window.claude?.use?.('desktop').then(async d => {
  if (!d) return; if (d.app) { const c = el('canvas', { width: 256, height: 256 }), x = c.getContext('2d'); x.fillStyle = '#c8371e'; x.beginPath(); x.roundRect(8, 8, 240, 240, 52); x.fill(); x.fillStyle = '#fff'; x.beginPath(); x.moveTo(74, 48); x.lineTo(150, 48); x.lineTo(188, 86); x.lineTo(188, 208); x.lineTo(74, 208); x.fill(); x.fillStyle = '#171513'; for (const [y, w] of [[104, 80], [126, 80], [148, 52]]) x.fillRect(92, y, w, 9); x.strokeStyle = '#1d3fbf'; x.lineWidth = 8; x.lineCap = 'round'; x.beginPath(); x.moveTo(94, 188); x.bezierCurveTo(110, 156, 118, 200, 130, 180); x.bezierCurveTo(138, 168, 146, 196, 168, 178); x.stroke(); d.app.dock.setIcon(c.toDataURL('image/png')).catch(() => {}); return; }
  const b = $('install'), set = s => { b.hidden = !(s === 'available' || (s === 'installed' && d.install.open)); b.textContent = s === 'installed' ? 'Kurulu uygulamayı aç' : 'Bilgisayara kur'; b.onclick = () => (s === 'installed' ? d.install.open() : d.install.request()).then(r => { if (r === 'installed') set(r); }, console.warn); }; set(await d.install.state());
}).catch(() => {});

// Windows programında: açılış belgesi varsa eski işten sonra onu aç
restore().then(() => window.kabuk?.onFiles(async l => { if (O.cur) { if (!await ask('Yeni dosya açılsın mı?', `${O.cur.name} kapanacak. Kaydetmediysen önce vazgeçip kaydet.`, [], 'Kapat ve aç')) return; O.close(); } addFiles(l.map(f => new File([f.bytes], f.name))); }));
