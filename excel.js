// Excel tablosu: açma, düzenleme, basit formül hesaplama, PDF'e sayfalama
import { el, script, pause } from './util.js';

const A1 = n => { let s = ''; for (n++; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
const col = s => [...s].reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0) - 1;
const nf = new Intl.NumberFormat('tr-TR', { maximumFractionDigits: 10 });
const raw = v => v && typeof v === 'object' && !(v instanceof Date) ? ('result' in v || 'formula' in v || 'sharedFormula' in v ? v.result ?? 0 : v.richText ? v.richText.map(r => r.text).join('') : v.text !== undefined ? (v.text?.richText ? v.text.richText.map(r => r.text).join('') : v.text) : v.error || '') : v;
export function show(c) {
  const v = raw(c.value), f = c.numFmt || ''; if (v === null || v === undefined) return ''; if (typeof v === 'boolean') return v ? 'DOĞRU' : 'YANLIŞ'; if (v?.error) return v.error;
  if (v instanceof Date) return isNaN(v) ? '' : /h|s{1,2}/i.test(f) && /h/i.test(f) ? v.toLocaleString('tr-TR', { timeZone: 'UTC', dateStyle: 'short', timeStyle: 'short' }) : v.toLocaleDateString('tr-TR', { timeZone: 'UTC' });
  if (typeof v === 'number') { const d = f.match(/0\.(0+)/)?.[1].length ?? 0; if (/%/.test(f)) return (v * 100).toLocaleString('tr-TR', { minimumFractionDigits: d, maximumFractionDigits: d }) + '%'; const cur = f.match(/₺|TL|\$|€|£/)?.[0]; if (/[0#]/.test(f) && f !== 'General') return v.toLocaleString('tr-TR', { useGrouping: /#,|,#|,0/.test(f), minimumFractionDigits: d, maximumFractionDigits: d }) + (cur ? ' ' + cur : ''); return String(nf.format(v)).replace(/\./g, ''); }
  return String(v);
}
const formulaOf = c => { try { return c.formula || null; } catch { return null; } };

/* formül hesaplayıcı: desteklenmeyen formülde null döner ve Excel'in son sonucu korunur */
const FN = { TOPLA: 'SUM', ORTALAMA: 'AVERAGE', MİN: 'MIN', MAK: 'MAX', BAĞ_DEĞ_SAY: 'COUNT', BAĞ_DEĞ_DOLU_SAY: 'COUNTA', EĞER: 'IF', YUVARLA: 'ROUND', MUTLAK: 'ABS', KAREKÖK: 'SQRT', VE: 'AND', YADA: 'OR', DEĞİL: 'NOT', TAMSAYI: 'INT', ÇARPIM: 'PRODUCT', BİRLEŞTİR: 'CONCATENATE', UZUNLUK: 'LEN' };
export const toEnglish = f => f.replace(/"[^"]*"|[^"]+/g, p => p[0] === '"' ? p : p.replace(/;/g, ',').replace(/(\d),(\d)(?=\D|$)/g, (m, a, b, i, s) => /;/.test(f) ? `${a}.${b}` : m).replace(/[A-ZÇĞİÖŞÜ_]+(?=\s*\()/gi, w => FN[w.toLocaleUpperCase('tr')] || w.toUpperCase()));
function evaluate(src, get) {
  const tk = src.match(/"(?:[^"]|"")*"|(?:'[^']+'|[\p{L}\d_.]+)!(?=\$?[A-Za-z])|\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|[A-Za-z_.]+(?=\()|TRUE|FALSE|\d+\.?\d*(?:e[+-]?\d+)?|<=|>=|<>|[-+*\/^&=<>(),%]|\S/giu) || []; let i = 0; const bad = () => { throw 0; };
  const num = v => { if (Array.isArray(v)) v = v[0]; if (v === null || v === undefined || v === '') return 0; if (typeof v === 'boolean') return +v; const n = v instanceof Date ? v / 864e5 + 25569 : Number(v); return isNaN(n) ? bad() : n; }, one = v => Array.isArray(v) ? v[0] : v, nums = a => a.flat().filter(v => typeof v === 'number' || v instanceof Date).map(num);
  const F = { SUM: a => nums(a).reduce((x, y) => x + y, 0), AVERAGE: a => { const n = nums(a); return n.length ? n.reduce((x, y) => x + y, 0) / n.length : bad(); }, MIN: a => Math.min(...nums(a), ...(nums(a).length ? [] : [0])), MAX: a => Math.max(...nums(a), ...(nums(a).length ? [] : [0])), COUNT: a => nums(a).length, COUNTA: a => a.flat().filter(v => v !== null && v !== undefined && v !== '').length, IF: a => one(a[0]) ? one(a[1]) : a.length > 2 ? one(a[2]) : false, ROUND: a => { const p = 10 ** num(a[1] ?? 0), n = num(a[0]); return Math.sign(n) * Math.round(Math.abs(n) * p + 1e-9) / p; }, ABS: a => Math.abs(num(a[0])), SQRT: a => num(a[0]) < 0 ? bad() : Math.sqrt(num(a[0])), AND: a => a.flat().every(Boolean), OR: a => a.flat().some(Boolean), NOT: a => !one(a[0]), INT: a => Math.floor(num(a[0])), PRODUCT: a => nums(a).reduce((x, y) => x * y, 1), CONCATENATE: a => a.map(v => one(v) ?? '').join(''), LEN: a => String(one(a[0]) ?? '').length };
  function atom() {
    let t = tk[i++]; if (t === undefined) bad(); if (t === '(') { const v = cmp(); if (tk[i++] !== ')') bad(); return v; } if (t === '-') return -num(pow()); if (t === '+') return num(pow()); if (t[0] === '"') return t.slice(1, -1).replace(/""/g, '"'); if (/^\d/.test(t)) return +t; if (/^(true|false)$/i.test(t)) return t.toUpperCase() === 'TRUE';
    if (tk[i] === '(' && F[t.toUpperCase()]) { i++; const a = []; if (tk[i] !== ')') for (;;) { a.push(cmp()); if (tk[i] === ',') { i++; continue; } break; } if (tk[i++] !== ')') bad(); return F[t.toUpperCase()](a); }
    let sh; if (t.length > 1 && t.endsWith('!')) { sh = t.slice(0, -1).replace(/^'|'$/g, ''); t = tk[i++] || ''; } const m = t.match(/^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i); if (!m || tk[i] === '!') bad(); const c0 = col(m[1].toUpperCase()), r0 = +m[2]; if (!m[3]) return get(r0, c0 + 1, sh); const o = [], c1 = col(m[3].toUpperCase()), r1 = +m[4]; if ((c1 - c0 + 1) * (r1 - r0 + 1) > 2e5) bad(); for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) o.push(get(r, c + 1, sh)); return o;
  }
  const pct = () => { let v = atom(); while (tk[i] === '%') { i++; v = num(v) / 100; } return v; };
  function pow() { let v = pct(); while (tk[i] === '^') { i++; v = num(v) ** num(pct()); } return v; }
  const mul = () => { let v = pow(); while (tk[i] === '*' || tk[i] === '/') { const o = tk[i++], w = num(pow()); if (o === '/' && !w) bad(); v = o === '*' ? num(v) * w : num(v) / w; } return v; };
  const add = () => { let v = mul(); while (tk[i] === '+' || tk[i] === '-') { const o = tk[i++], w = num(mul()); v = o === '+' ? num(v) + w : num(v) - w; } return v; };
  const cat = () => { let v = add(); while (tk[i] === '&') { i++; v = String(one(v) ?? '') + String(one(add()) ?? ''); } return v; };
  function cmp() { let v = cat(); while (/^(=|<>|<|>|<=|>=)$/.test(tk[i])) { const o = tk[i++], a = one(v) ?? 0, b = one(cat()) ?? 0; v = o === '=' ? a === b : o === '<>' ? a !== b : o === '<' ? a < b : o === '>' ? a > b : o === '<=' ? a <= b : a >= b; } return v; }
  const v = one(cmp()); if (i !== tk.length) bad(); return v ?? 0;
}
export function recalc(ws) {
  const memo = new Map(), busy = new Set(); let missed = 0;
  const getter = here => (r, c, sh) => { const w = sh ? here.workbook.getWorksheet(sh) : here; if (!w) throw 0; const cell = w.getCell(r, c), f = formulaOf(cell); if (!f) return raw(cell.value); const k = w.id + ',' + r + ',' + c; if (memo.has(k)) return memo.get(k); if (busy.has(k)) throw 0; busy.add(k); let v; try { v = evaluate(f, getter(w)); } catch { v = raw(cell.value); missed++; } busy.delete(k); memo.set(k, v); return v; }, get = getter(ws);
  ws.eachRow(row => row.eachCell(c => { const f = formulaOf(c); if (!f) return; const v = get(c.row, c.col); if (c.value?.sharedFormula || c.value?.formula) { const old = raw(c.value); if (old !== v) c.value = { formula: f, result: v }; } })); return missed;
}

export async function loadBook(bytes, name) {
  await script('exceljs.min.js'); const wb = new window.ExcelJS.Workbook();
  if (/\.(csv|tsv)$/i.test(name)) {
    let s = new TextDecoder('utf-8').decode(bytes); if (s.includes('\ufffd')) s = new TextDecoder('windows-1254').decode(bytes); s = s.replace(/^\ufeff/, '');
    const line = s.split('\n')[0], sep = ['\t', ';', ','].sort((a, b) => line.split(b).length - line.split(a).length)[0], ws = wb.addWorksheet('Sayfa1'); let row = [], cur = '', q = false; const cell = () => { row.push(parse(cur, sep === ';')); cur = ''; }, end = () => { cell(); ws.addRow(row); row = []; };
    for (let i = 0; i < s.length; i++) { const c = s[i]; if (q) { if (c === '"') { if (s[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += c; } else if (c === '"' && !cur) q = true; else if (c === sep) cell(); else if (c === '\n') end(); else if (c !== '\r') cur += c; } if (cur || row.length) end();
  } else try { await wb.xlsx.load(bytes.slice().buffer); } catch { throw new Error('Excel dosyası okunamadı, bozuk veya şifreli olabilir'); }
  if (!wb.worksheets.length) wb.addWorksheet('Sayfa1'); return wb;
}
function parse(s, tr = true) { const t = s.trim(); if (/^-?(0|[1-9]\d{0,14})$/.test(t)) return +t; if (tr && /^-?(\d+|\d{1,3}(\.\d{3})+),\d+$/.test(t)) return +t.replace(/\./g, '').replace(',', '.'); if (!tr && /^-?\d+\.\d+$/.test(t)) return +t; return s === '' ? null : s; }
const argb = c => c?.argb ? '#' + c.argb.slice(-6) : null;
const contrast = h => { const n = parseInt(h.slice(1), 16); return (n >> 16) * .3 + (n >> 8 & 255) * .59 + (n & 255) * .11 > 140 ? '#111' : '#fff'; };
function style(td, c) { const f = c.font || {}, bg = c.fill?.type === 'pattern' && c.fill.pattern === 'solid' ? argb(c.fill.fgColor) : null, fg = argb(f.color); if (f.bold) td.style.fontWeight = 700; if (f.italic) td.style.fontStyle = 'italic'; if (f.underline) td.style.textDecoration = 'underline'; if (bg) { td.style.background = bg; td.style.color = contrast(bg); } if (fg) td.style.color = fg; const h = c.alignment?.horizontal, v = raw(c.value); td.style.textAlign = /^(left|center|right)$/.test(h) ? h : typeof v === 'number' || v instanceof Date ? 'right' : ''; if (c.alignment?.wrapText) td.style.whiteSpace = 'pre-wrap'; }
function dimsOf(ws, pad) { // gerçekten dolu alan; biçimsiz boş hücreler sayılmaz
  let R = pad ? 20 : 1, C = pad ? 8 : 1; ws.eachRow({ includeEmpty: false }, row => row.eachCell({ includeEmpty: false }, c => { const v = raw(c.value); if ((v !== null && v !== undefined && v !== '') || formulaOf(c) || (c.fill?.fgColor && c.fill.pattern === 'solid')) { R = Math.max(R, c.row); C = Math.max(C, c.col); } })); return [R, Math.min(C, 200)];
}

// Düzenlenebilir ızgara
export function openGrid(host, wb, onChange) {
  let ws = wb.worksheets.find(w => w.state !== 'hidden') || wb.worksheets[0], cur = [1, 1], limit = 200, undo = [], redo = []; const tds = new Map();
  const tabs = el('div', { className: 'sheets' }), wrap = el('div', { className: 'gridwrap' }), at = el('b', { className: 'at' }), bar = el('input', { id: 'xl-bar', autocomplete: 'off', spellcheck: false }); bar.setAttribute('aria-label', 'Hücre içeriği');
  const B = (t, f, title) => el('button', { textContent: t, onclick: f, title: title || t }), u = B('Geri al', () => step(undo, redo)), r = B('Yinele', () => step(redo, undo)), bold = B('Kalın', () => { const c = ws.getCell(...cur); snap(); c.font = { ...(c.font || {}), bold: !c.font?.bold }; done(); });
  const tool = el('div', { className: 'xlbar' }, u, r, bold, B('Satır ekle', () => { snap(); ws.spliceRows(cur[0] + 1, 0, []); done(true); }, 'Seçili hücrenin altına'), B('Satır sil', () => { snap(); ws.spliceRows(cur[0], 1); done(true); }), B('Sütun ekle', () => { snap(); ws.spliceColumns(cur[1] + 1, 0, []); done(true); }, 'Seçili hücrenin sağına'), B('Sütun sil', () => { snap(); ws.spliceColumns(cur[1], 1); done(true); }));
  host.replaceChildren(tool, el('div', { className: 'fx' }, at, bar), wrap, tabs);
  // Geri alma: sayfanın hücrelerinin kopyası
  const copy = () => { const o = []; ws.eachRow({ includeEmpty: false }, row => row.eachCell({ includeEmpty: false }, c => o.push([c.row, c.col, c.value, c.font, c.fill, c.numFmt, c.alignment]))); return { id: ws.id, o, w: ws.columns?.map(c => c.width) }; };
  const snap = () => { undo.push(copy()); if (undo.length > 30) undo.shift(); redo = []; };
  function step(a, b) { const s = a.pop(); if (!s) return; ws = wb.getWorksheet(s.id) || ws; b.push(copy()); ws.eachRow({ includeEmpty: false }, row => row.eachCell({ includeEmpty: false }, c => { c.value = null; c.style = {}; })); for (const [r, c, v, font, fill, numFmt, alignment] of s.o) { const x = ws.getCell(r, c); x.value = v; for (const [k, q] of Object.entries({ font, fill, numFmt, alignment })) if (q) x[k] = q; } done(true); }
  function done(all) { recalc(ws); if (all) draw(); else for (const [k, td] of tds) { const c = ws.getCell(...k.split(',').map(Number)); td.textContent = show(c); td.removeAttribute('style'); style(td, c); } pick(...cur); u.disabled = !undo.length; r.disabled = !redo.length; onChange(); }
  function draw() {
    tds.clear(); const [R, C] = dimsOf(ws, true), n = Math.min(R, limit), t = el('table', { className: 'xl' }), skip = new Set(), head = el('tr', {}, el('th')); for (let c = 1; c <= C; c++) head.append(el('th', { textContent: A1(c - 1) })); t.append(el('colgroup', {}, el('col'), ...Array.from({ length: C }, (_, c) => { const o = el('col'); o.style.width = Math.round((ws.getColumn(c + 1).width || 11) * 7.5 + 10) + 'px'; return o; })), el('thead', {}, head));
    const body = el('tbody'); for (let r = 1; r <= n; r++) { const tr = el('tr', {}, el('th', { textContent: r })); for (let c = 1; c <= C; c++) { if (skip.has(r + ',' + c)) continue; const cell = ws.getCell(r, c), td = el('td', { textContent: show(cell) }); td.dataset.k = r + ',' + c; const m = span(ws, r, c); if (m) { td.rowSpan = Math.min(m[0], n - r + 1); td.colSpan = Math.min(m[1], C - c + 1); for (let i = 0; i < m[0]; i++) for (let j = 0; j < m[1]; j++) skip.add((r + i) + ',' + (c + j)); } style(td, cell); tds.set(td.dataset.k, td); tr.append(td); } body.append(tr); } t.append(body); wrap.replaceChildren(t); if (R > n) wrap.append(B(`Devamını göster (${R - n} satır daha)`, () => { limit += 500; draw(); }));
    tabs.replaceChildren(...wb.worksheets.map(w => { const b = B(w.name, () => { ws = w; cur = [1, 1]; limit = 200; draw(); pick(1, 1); }); b.setAttribute('aria-pressed', w === ws); return b; }), B('+ Sayfa', () => { ws = wb.addWorksheet(`Sayfa${wb.worksheets.length + 1}`); cur = [1, 1]; draw(); pick(1, 1); onChange(); }));
  }
  function pick(r, c) { tds.get(cur.join())?.classList.remove('on'); cur = [Math.max(1, r), Math.max(1, c)]; const td = tds.get(cur.join()); td?.classList.add('on'); td?.scrollIntoView({ block: 'nearest', inline: 'nearest' }); const cell = ws.getCell(...cur), f = formulaOf(cell), v = raw(cell.value); at.textContent = A1(cur[1] - 1) + cur[0]; bar.value = f ? '=' + f : typeof v === 'number' ? String(v).replace('.', ',') : v instanceof Date ? show(cell) : v?.toString() ?? ''; }
  let dirty = false;
  const put = () => { if (!dirty) return; dirty = false; snap(); const c = ws.getCell(...cur), s = bar.value; if (s[0] === '=' && s.length > 1) { const f = toEnglish(s.slice(1)); c.value = { formula: f, result: 0 }; } else { const d = s.match(/^(\d{1,2})[./](\d{1,2})[./](\d{4})$/); if (d && +d[2] <= 12) { c.value = new Date(Date.UTC(+d[3], d[2] - 1, +d[1])); c.numFmt = 'dd.mm.yyyy'; } else c.value = parse(s); } done(); };
  bar.oninput = () => { dirty = true; }; bar.onblur = put;
  bar.onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); put(); pick(cur[0] + 1, cur[1]); bar.select(); } else if (e.key === 'Tab') { e.preventDefault(); put(); pick(cur[0], cur[1] + (e.shiftKey ? -1 : 1)); bar.select(); } else if (e.key === 'Escape') { dirty = false; pick(...cur); } else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); put(); pick(cur[0] + (e.key === 'ArrowDown' ? 1 : -1), cur[1]); bar.select(); } };
  wrap.onclick = e => { const td = e.target.closest('td'); if (!td) return; put(); pick(...td.dataset.k.split(',').map(Number)); if (matchMedia('(pointer:fine)').matches) { bar.focus(); bar.select(); } }; wrap.ondblclick = () => bar.focus();
  recalc(ws); draw(); pick(1, 1); u.disabled = r.disabled = true; return { flush: put, sheet: () => ws };
}
const span = (ws, r, c) => { const x = ws.getCell(r, c); if (!x.isMerged || x.master.address !== x.address) return null; const m = ws._merges?.[x.address]; return m ? [m.bottom - m.top + 1, m.right - m.left + 1] : null; };
export async function bookBytes(wb) { wb.calcProperties = { ...(wb.calcProperties || {}), fullCalcOnLoad: true }; return new Uint8Array(await wb.xlsx.writeBuffer()); }
export function toCsv(ws) { const out = [], [R, C] = dimsOf(ws); for (let r = 1; r <= R; r++) out.push(Array.from({ length: C }, (_, c) => { const x = ws.getCell(r, c + 1), v = raw(x.value), s = typeof v === 'number' ? String(v).replace('.', ',') : show(x); return /[;"\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; }).join(';')); return '\ufeff' + out.join('\r\n') + '\r\n'; }
export function toBlocks(wb) { return wb.worksheets.filter(w => w.state !== 'hidden' && w.rowCount).flatMap(ws => { const [R, C] = dimsOf(ws); return [{ t: 'p', h: 2, runs: [{ text: ws.name }] }, { t: 'table', rows: Array.from({ length: R }, (_, r) => Array.from({ length: C }, (_, c) => { const x = ws.getCell(r + 1, c + 1); return { runs: x.isMerged && x.master.address !== x.address ? [] : [{ text: show(x), b: x.font?.bold || undefined }], align: typeof raw(x.value) === 'number' ? 'right' : undefined }; })) }]; }); }

// PDF için A4 sayfaları çizer; geniş tabloyu yatay sayfaya küçülterek sığdırır
export async function paintSheets(host, wb) {
  const out = [];
  for (const ws of wb.worksheets) {
    if (ws.state === 'hidden' || !ws.rowCount) continue; recalc(ws); const [R, C] = dimsOf(ws), ws_ = Array.from({ length: C }, (_, c) => Math.round((ws.getColumn(c + 1).width || 11) * 7.2 + 8)), total = ws_.reduce((a, b) => a + b, 0), land = ws.pageSetup?.orientation === 'landscape' || total > 760, W = land ? 1123 : 794, H = land ? 794 : 1123, M = 45, k = Math.min(1, (W - 2 * M) / total);
    const make = () => { const p = el('div', { className: 'xlpage' }); p.style.cssText = `width:${W}px;height:${H}px;padding:${M}px`; const t = el('table', { className: 'xlprint' }); t.style.cssText = `width:${total * k}px;font-size:${14 * k}px`; t.append(el('colgroup', {}, ...ws_.map(w => { const c = el('col'); c.style.width = w * k + 'px'; return c; })), el('tbody')); p.append(t); host.append(p); out.push(p); return t; };
    let t = make(), used = 0; const covered = new Set();
    for (let r = 1; r <= R; r++) {
      const tr = el('tr'); for (let c = 1; c <= C; c++) { if (covered.has(r + ',' + c)) continue; const cell = ws.getCell(r, c), td = el('td', { textContent: show(cell) }), m = span(ws, r, c); if (m) { td.colSpan = Math.min(m[1], C - c + 1); td.rowSpan = m[0]; for (let i = 0; i < m[0]; i++) for (let j = 0; j < m[1]; j++) covered.add((r + i) + ',' + (c + j)); } style(td, cell); td.style.padding = `${2 * k}px ${5 * k}px`; tr.append(td); }
      t.tBodies[0].append(tr); if (t.offsetHeight > H - 2 * M && t.rows.length > 1) { tr.remove(); t = make(); t.tBodies[0].append(tr); } if (++used % 200 === 0) await pause();
    }
  }
  if (!out.length) throw new Error('tabloda yazdırılacak veri yok'); return out;
}
