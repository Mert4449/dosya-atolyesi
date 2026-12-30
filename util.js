// Ortak yardımcılar
export const url = p => new URL(p, import.meta.url).href;
export const $ = id => document.getElementById(id);
export const el = (tag, props = {}, ...kids) => { const e = Object.assign(document.createElement(tag), props); e.append(...kids); return e; };
export const uid = () => Math.random().toString(36).slice(2, 10);
let toastT;
export function toast(msg, ms = 5000) { const t = $('toast'); t.textContent = msg; t.hidden = false; clearTimeout(toastT); if (ms) toastT = setTimeout(() => t.hidden = true, ms); }
export const hideToast = () => { $('toast').hidden = true; };
const loaded = {};
export const script = src => loaded[src] ??= new Promise((ok, no) => document.head.append(el('script', { src: url('vendor/' + src), onload: ok, onerror: () => { delete loaded[src]; no(new Error('gerekli parça yüklenemedi, internet bağlantını kontrol et')); } })));
export const css = href => loaded[href] ??= new Promise(ok => document.head.append(el('link', { rel: 'stylesheet', href: url(href), onload: ok, onerror: ok })));
export const pdfLib = async () => { await script('pdf-lib.min.js'); return window.PDFLib; };
export const zipLib = async () => { await script('jszip.min.js'); return window.JSZip; };
export const canvasBlob = (c, type = 'image/png', q) => new Promise((ok, no) => c.toBlob(b => b ? ok(b) : no(new Error('resim oluşturulamadı')), type, q));
export const blobBytes = async b => new Uint8Array(await b.arrayBuffer());
export const pause = () => new Promise(r => setTimeout(r));
export const esc = s => String(s).replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
export const xml = s => esc(String(s).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, ''));

/* ---------- yazı tipleri: ekranda ve PDF'te aynı dosyalar kullanılır ---------- */
const FACE = { Carlito: 4, Caladea: 4, LiberationSans: 4, LiberationSerif: 4, LiberationMono: 4, Selawik: 2, TeXGyreAdventor: 4 };
const file = (f, b, i) => `vendor/office/assets/${f}-${FACE[f] === 2 ? (b ? 'Bold' : 'Regular') : b && i ? 'BoldItalic' : b ? 'Bold' : i ? 'Italic' : 'Regular'}.${f === 'TeXGyreAdventor' ? 'otf' : 'ttf'}`;
document.head.append(el('style', { textContent: Object.entries(FACE).flatMap(([f, n]) => [[0, 0], [1, 0], [0, 1], [1, 1]].slice(0, n).map(([b, i]) => `@font-face{font-family:"DX ${f}";font-weight:${b ? 700 : 400};font-style:${i ? 'italic' : 'normal'};src:url(${url(file(f, b, i))})}`)).join('') }));
export function faceFor(name) {
  const n = String(name).toLowerCase().replace(/["']/g, '');
  if (n.startsWith('dx ')) return Object.keys(FACE).find(f => f.toLowerCase() === n.slice(3)) || 'LiberationSans';
  if (/calibri|carlito|aptos|candara|corbel/.test(n)) return 'Carlito';
  if (/cambria|caladea|constantia/.test(n)) return 'Caladea';
  if (/segoe|selawik/.test(n)) return 'Selawik';
  if (/century gothic|adventor/.test(n)) return 'TeXGyreAdventor';
  if (/courier|consol|mono|menlo/.test(n)) return 'LiberationMono';
  if (/times|georgia|garamond|palatino|book|roman|liberation serif|tinos|(^|[^-])\bserif/.test(n) && !/sans/.test(n)) return 'LiberationSerif';
  return 'LiberationSans';
}
export const loadFaces = fams => Promise.all(fams.flatMap(f => ['', '700 ', 'italic ', 'italic 700 '].map(w => document.fonts.load(`${w}20px "DX ${f}"`, 'Ağış')))).catch(() => {});
const bytesOf = {};
const fetchBytes = p => bytesOf[p] ??= fetch(url(p)).then(r => { if (!r.ok) throw new Error('yazı tipi yüklenemedi'); return r.arrayBuffer(); }).catch(e => { delete bytesOf[p]; throw e; });
const SPARE = ['vendor/office/assets/LiberationSans-Regular.ttf', 'vendor/office/assets/NotoSansSymbols2-Regular.ttf', 'vendor/office/assets/NotoSansMath-Regular.ttf', 'vendor/office/assets/NotoSansArabic-Regular.ttf'];
// Bir PDF belgesine yazı tipi gömer; eksik karakterler için yedek tiplere geçer.
export async function fontSet(doc) {
  await script('fontkit.umd.min.js'); doc.registerFontkit(kit); const got = {};
  const load = p => got[p] ??= fetchBytes(p).then(b => doc.embedFont(b, { subset: true }));
  const has = (f, c) => { try { return f.embedder.font.hasGlyphForCodePoint(c.codePointAt(0)); } catch { return true; } };
  return {
    get: (fam, b, i) => load(file(FACE[fam] ? fam : faceFor(fam), b, i)),
    // Yazıyı aynı tiple yazılabilen parçalara böler: [[yazı, tip | null]]
    async split(text, fam, b, i) {
      const main = await this.get(fam, b, i); if ([...text].every(c => has(main, c))) return [[text, main]];
      const out = [];
      for (const c of text) { let f = has(main, c) ? main : null; for (const p of SPARE) { if (f) break; const s = await load(p); if (has(s, c)) f = s; } const l = out.at(-1); if (l && l[1] === f) l[0] += c; else out.push([c, f]); }
      return out;
    },
  };
}

/* ---------- kaydetme ---------- */
const claudeDl = window.claude?.use ? window.claude.use('downloads').catch(() => null) : null;
// Başarılıysa null, değilse kullanıcıya gösterilecek iletiyi döndürür.
export async function saveBlob(name, blob) {
  if (window.kabuk) try { return await window.kabuk.save(name, await blobBytes(blob)) ? null : 'Kaydetme iptal edildi. İstersen tekrar basabilirsin.'; } catch (x) { return 'Kaydedilemedi. Dosya başka bir programda açıksa kapatıp tekrar dene.'; }
  const dl = await claudeDl;
  if (!dl) {
    if (window.claude?.use) return 'Bu görünümde dosya kaydedilemiyor. Uygulamayı claude.ai üzerinde, kendi hesabınla aç.';
    // iPhone ve iPad'de paylaş menüsü "Dosyalara Kaydet" seçeneğini verir; ana ekrandaki uygulamada indirme bağlantısı güvenilir değil
    if (/iPad|iPhone|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1)) { const f = new File([blob], name, { type: blob.type }); if (navigator.canShare?.({ files: [f] })) try { await navigator.share({ files: [f] }); return null; } catch (x) { return x.name === 'AbortError' ? 'Kaydetme iptal edildi. İstersen tekrar basabilirsin.' : 'Kaydedilemedi. Biraz sonra tekrar dene.'; } }
    const a = el('a', { href: URL.createObjectURL(blob), download: name }); document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000); return null;
  }
  try { await dl.save({ filename: name, data: blob }); return null; }
  catch (x) { return x.code === 'declined' ? 'Kaydetme iptal edildi. İstersen tekrar basabilirsin.' : x.code === 'host_unavailable' ? 'Bu uygulama dosya kaydedemiyor. Bağlantıyı telefonun tarayıcısında açıp tekrar dene.' : `Kaydedilemedi (${x.code || x.message}). Biraz sonra tekrar dene.`; }
}

/* ---------- cihazda saklama ---------- */
const dbp = new Promise(ok => { try { const r = indexedDB.open('dosya-atolyesi', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => ok(r.result); r.onerror = () => ok(null); } catch { ok(null); } });
export const idb = async (mode, fn) => { const db = await dbp; if (!db) return; return new Promise(ok => { try { const t = db.transaction('kv', mode), r = fn(t.objectStore('kv')); t.oncomplete = () => ok(r?.result); t.onerror = t.onabort = () => ok(); } catch { ok(); } }); };
// pdf-lib'in bu sürümü alt kümede encode() arar; fontkit 1.x ise encodeStream() verir
const kit = { create(...a) { const f = window.fontkit.create(...a), mk = f.createSubset; f.createSubset = function () { const s = mk.call(f); return { includeGlyph: g => s.includeGlyph(g), encodeStream: () => s.encodeStream(), cff: s.cff }; }; return f; } };
