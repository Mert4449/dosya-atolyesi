// Biçim dönüştürücüler. Ortak ara biçim "bloklar":
// {t:'p',h:0-3,align,list:'ul'|'ol',lvl,runs:[{text,b,i,u,s,size,color,font,link}]} | {t:'table',rows:[[{runs,h}]]} | {t:'img',bytes,ext,w,h,align} | {t:'break'}
import { $, el, script, zipLib, xml, esc, canvasBlob, blobBytes, pause } from './util.js';
import * as pdfjs from './vendor/pdf.js';

/* ---------- bloklar -> .docx ---------- */
export async function writeDocx(blocks, { w = 595.3, h = 841.9, margin = 56, top = margin, bottom = margin } = {}) {
  const Z = await zipLib(), z = new Z(), rels = [], tw = n => Math.round(n * 20); let id = 0, lists = 0, last = null;
  const run = r => {
    const p = `${r.font ? `<w:rFonts w:ascii="${xml(r.font)}" w:hAnsi="${xml(r.font)}" w:cs="${xml(r.font)}"/>` : ''}${r.b ? '<w:b/>' : ''}${r.i ? '<w:i/>' : ''}${r.s ? '<w:strike/>' : ''}${r.color ? `<w:color w:val="${r.color.replace('#', '')}"/>` : ''}${r.size ? `<w:sz w:val="${Math.max(2, Math.round(r.size * 2))}"/>` : ''}${r.u || r.link ? '<w:u w:val="single"/>' : ''}`;
    const x = `<w:r>${p ? `<w:rPr>${p}</w:rPr>` : ''}${String(r.text).split('\n').map(t => t.split('\t').map(q => q ? `<w:t xml:space="preserve">${xml(q)}</w:t>` : '').join('<w:tab/>')).join('<w:br/>')}</w:r>`;
    if (!r.link) return x; rels.push([`l${++id}`, 'hyperlink', r.link, true]); return `<w:hyperlink r:id="l${id}">${x}</w:hyperlink>`;
  };
  const para = b => {
    let num = ''; if (b.list) { if (b.list === 'ol' && (last?.list !== 'ol')) lists++; num = `<w:numPr><w:ilvl w:val="${Math.min(b.lvl || 0, 3)}"/><w:numId w:val="${b.list === 'ul' ? 1 : lists + 1}"/></w:numPr>`; }
    const p = `${b.h ? `<w:pStyle w:val="Heading${b.h}"/>` : ''}${num}${b.after !== undefined ? `<w:spacing w:after="${tw(b.after)}"/>` : ''}${b.indent ? `<w:ind w:left="${tw(b.indent)}"/>` : ''}${b.align && b.align !== 'left' ? `<w:jc w:val="${b.align === 'justify' ? 'both' : b.align}"/>` : ''}`;
    last = b; return `<w:p>${p ? `<w:pPr>${p}</w:pPr>` : ''}${b.runs.map(run).join('')}</w:p>`;
  };
  const max = w - 2 * margin;
  const one = b => {
    if (b.t === 'p') return para(b); last = null;
    if (b.t === 'break') return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
    if (b.t === 'img') {
      const k = Math.min(1, max / b.w, (h - top - bottom - 20) / b.h), n = ++id, cx = Math.round(b.w * k * 12700), cy = Math.round(b.h * k * 12700); z.file(`word/media/i${n}.${b.ext}`, b.bytes); rels.push([`l${n}`, 'image', `media/i${n}.${b.ext}`]);
      return `<w:p>${b.align ? `<w:pPr><w:jc w:val="${b.align}"/></w:pPr>` : ''}<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${n}" name="Resim ${n}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${n}" name="i${n}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="l${n}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
    }
    const n = Math.max(1, ...b.rows.map(r => r.length)), ws = b.widths?.length === n ? b.widths : Array(n).fill(max / n), sum = ws.reduce((a, c) => a + c, 0), W = ws.map(v => tw(v * max / sum));
    return `<w:tbl><w:tblPr><w:tblW w:w="${tw(max)}" w:type="dxa"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(s => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="999999"/>`).join('')}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${W.map(v => `<w:gridCol w:w="${v}"/>`).join('')}</w:tblGrid>${b.rows.map(r => `<w:tr>${W.map((v, i) => `<w:tc><w:tcPr><w:tcW w:w="${v}" w:type="dxa"/></w:tcPr>${para({ after: 0, runs: r[i]?.runs || [], align: r[i]?.align })}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl><w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>`;
  };
  const body = blocks.map(one).join(''), NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"', H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  z.file('[Content_Types].xml', `${H}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>`);
  z.file('_rels/.rels', `${H}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${T}officeDocument" Target="word/document.xml"/></Relationships>`);
  z.file('word/_rels/document.xml.rels', `${H}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="s1" Type="${T}styles" Target="styles.xml"/><Relationship Id="n1" Type="${T}numbering" Target="numbering.xml"/>${rels.map(([i, t, g, x]) => `<Relationship Id="${i}" Type="${T}${t}" Target="${xml(g)}"${x ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`);
  z.file('word/document.xml', `${H}<w:document ${NS}><w:body>${body || '<w:p/>'}<w:sectPr><w:pgSz w:w="${tw(w)}" w:h="${tw(h)}"${w > h ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="${tw(top)}" w:right="${tw(margin)}" w:bottom="${tw(bottom)}" w:left="${tw(margin)}" w:header="600" w:footer="600" w:gutter="0"/></w:sectPr></w:body></w:document>`);
  z.file('word/styles.xml', `${H}<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="22"/><w:lang w:val="tr-TR"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>${[[1, 32], [2, 26], [3, 24]].map(([n, s]) => `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="${n === 1 ? 320 : 200}" w:after="80"/><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr><w:b/><w:sz w:val="${s}"/></w:rPr></w:style>`).join('')}</w:styles>`);
  const lv = f => [0, 1, 2, 3].map(l => `<w:lvl w:ilvl="${l}"><w:start w:val="1"/>${f(l)}<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 + l * 360}" w:hanging="360"/></w:pPr></w:lvl>`).join('');
  z.file('word/numbering.xml', `${H}<w:numbering ${NS}><w:abstractNum w:abstractNumId="0">${lv(() => '<w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>')}</w:abstractNum><w:abstractNum w:abstractNumId="1">${lv(l => `<w:numFmt w:val="decimal"/><w:lvlText w:val="%${l + 1}."/>`)}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>${Array.from({ length: Math.max(1, lists) }, (_, i) => `<w:num w:numId="${i + 2}"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>`).join('')}</w:numbering>`);
  return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/* ---------- HTML -> bloklar ---------- */
const hex = c => { const m = c?.match(/^#([0-9a-f]{3}|[0-9a-f]{6})$/i); if (m) return '#' + (m[1].length === 3 ? [...m[1]].map(x => x + x).join('') : m[1]); const r = c?.match(/^rgba?\((\d+),\s*(\d+),\s*(\d+)/); return r ? '#' + r.slice(1).map(v => (+v).toString(16).padStart(2, '0')).join('') : undefined; };
export async function htmlToBlocks(html) {
  const doc = new DOMParser().parseFromString(html, 'text/html'), out = []; let cur = null;
  const flush = () => { if (cur) { const f = cur.runs[0], l = cur.runs.at(-1); if (f) f.text = f.text.replace(/^[ \n]+/, ''); if (l) l.text = l.text.replace(/[ \n]+$/, ''); cur.runs = cur.runs.filter(r => r.text); if (cur.runs.length) out.push(cur); } cur = null; };
  const BLOCK = /^(p|div|h[1-6]|li|section|article|header|footer|main|blockquote|pre|figure|figcaption|dt|dd|address|center)$/;
  async function walk(n, f, ctx) {
    if (n.nodeType === 3) { let t = ctx.pre ? n.data : n.data.replace(/\s+/g, ' '); if (!t || (!cur && !t.trim())) return; cur ??= { t: 'p', ...ctx.p, runs: [] }; if (/\s$/.test(cur.runs.at(-1)?.text || ' ') && !ctx.pre) t = t.replace(/^ /, ''); if (t) cur.runs.push({ ...f, text: t }); return; }
    if (n.nodeType !== 1) return; const tag = n.localName, st = n.style || {}; if (/^(script|style|head|title|meta|link|noscript|template|iframe|object|svg)$/.test(tag) || st.display === 'none') return;
    if (tag === 'br') { cur ??= { t: 'p', ...ctx.p, runs: [] }; cur.runs.push({ ...f, text: '\n' }); return; }
    if (tag === 'hr') { flush(); return; }
    if (tag === 'img') {
      const s = n.getAttribute('src') || ''; if (!s.startsWith('data:image/') && !s.startsWith('blob:')) return;
      try { const i = new Image(); i.src = s; await i.decode(); const c = el('canvas', { width: i.naturalWidth || 300, height: i.naturalHeight || 200 }); c.getContext('2d').drawImage(i, 0, 0, c.width, c.height); flush(); out.push({ t: 'img', bytes: await blobBytes(await canvasBlob(c)), ext: 'png', w: (+n.getAttribute('width') || c.width) * .75, h: (+n.getAttribute('height') || (+n.getAttribute('width') ? n.getAttribute('width') * c.height / c.width : c.height)) * .75 }); } catch {} return;
    }
    if (tag === 'table') {
      flush(); const rows = [];
      for (const tr of n.querySelectorAll('tr')) { if (tr.closest('table') !== n) continue; const row = []; for (const td of tr.children) { const sub = await htmlToBlocks(td.innerHTML); row.push({ align: td.style.textAlign || undefined, runs: sub.flatMap((b, i) => [...(i ? [{ text: '\n' }] : []), ...(b.runs || (b.rows || []).flatMap(r => r.flatMap(c => [...c.runs, { text: ' ' }])))]).map(r => td.localName === 'th' ? { ...r, b: true } : r) }); for (let i = 1; i < Math.min(50, td.colSpan); i++) row.push({ runs: [] }); } rows.push(row); }
      if (rows.length) out.push({ t: 'table', rows }); return;
    }
    const g = { ...f }; if (/^(b|strong|th)$/.test(tag) || +st.fontWeight >= 600 || st.fontWeight === 'bold') g.b = true; if (/^(i|em|cite)$/.test(tag) || st.fontStyle === 'italic') g.i = true; if (/^(u|ins)$/.test(tag) || /underline/.test(st.textDecoration)) g.u = true; if (/^(s|del|strike)$/.test(tag) || /line-through/.test(st.textDecoration)) g.s = true;
    if (/^(code|kbd|samp|pre)$/.test(tag)) g.font = 'Courier New'; if (st.color && hex(st.color)) g.color = hex(st.color); const fs = st.fontSize?.match(/^([\d.]+)(px|pt)$/); if (fs) g.size = fs[1] * (fs[2] === 'px' ? .75 : 1); if (tag === 'a' && /^(https?:|mailto:)/i.test(n.getAttribute('href') || '')) { g.link = n.getAttribute('href'); g.color = '#0563c1'; }
    if (tag === 'ul' || tag === 'ol') { flush(); const lvl = ctx.p.list ? (ctx.p.lvl || 0) + 1 : 0; for (const c of n.childNodes) await walk(c, g, { ...ctx, p: { ...ctx.p, list: tag, lvl } }); flush(); return; }
    if (BLOCK.test(tag)) {
      flush(); const p = { ...ctx.p }; const m = tag.match(/^h(\d)/); if (m) p.h = Math.min(3, +m[1]); if (/^(center|right|justify)$/.test(st.textAlign || n.getAttribute('align') || '')) p.align = st.textAlign || n.getAttribute('align'); if (tag === 'center') p.align = 'center'; if (tag === 'blockquote' || tag === 'dd') p.indent = 28;
      for (const c of n.childNodes) await walk(c, g, { ...ctx, p, pre: ctx.pre || tag === 'pre' }); flush(); if (st.pageBreakAfter === 'always' || st.breakAfter === 'page') out.push({ t: 'break' }); return;
    }
    for (const c of n.childNodes) await walk(c, g, ctx);
  }
  for (const c of [...doc.body.childNodes]) await walk(c, {}, { p: {} }); flush(); return out;
}
export const textToBlocks = s => s.replace(/^\ufeff/, '').replace(/\r\n?/g, '\n').split('\n').map(l => ({ t: 'p', after: 0, runs: l ? [{ text: l }] : [] }));
export async function mdToBlocks(s) { await script('marked.umd.js'); return htmlToBlocks(window.marked.parse(s)); }

/* ---------- bloklar -> metin, Markdown, HTML ---------- */
const plain = b => b.runs.map(r => r.text).join('');
export function blocksToText(bs) { let n = 0; return bs.map(b => { if (b.list !== 'ol') n = 0; return b.t === 'p' ? (b.list ? '  '.repeat(b.lvl || 0) + (b.list === 'ol' ? `${++n}. ` : '• ') : '') + plain(b) + (b.h ? '\n' : '') : b.t === 'table' ? b.rows.map(r => r.map(c => plain(c).replace(/\s+/g, ' ')).join('\t')).join('\n') + '\n' : b.t === 'break' ? '' : ''; }).join('\n').replace(/\n{4,}/g, '\n\n\n').trim() + '\n'; }
const mdRun = r => { const m = r.text.match(/^(\s*)([\s\S]*?)(\s*)$/); let t = m[2].replace(/([\\`*_[\]<>#|])/g, '\\$1'); if (!t) return r.text; if (r.b) t = `**${t}**`; if (r.i) t = `*${t}*`; if (r.s) t = `~~${t}~~`; if (r.link) t = `[${t}](${r.link})`; return m[1] + t + m[3]; };
const join = rs => rs.reduce((a, r) => { const l = a.at(-1); if (l && ['b', 'i', 's', 'link'].every(k => !l[k] === !r[k] && (k !== 'link' || l[k] === r[k]))) l.text += r.text; else a.push({ ...r }); return a; }, []);
export function blocksToMd(bs) {
  let n = 0; return bs.map((b, i) => {
    if (b.list !== 'ol') n = 0; if (b.t === 'p') { const s = join(b.runs.map(r => b.h ? { ...r, b: false } : r)).map(mdRun).join('').replace(/\n/g, '  \n'); return b.h ? `${'#'.repeat(b.h)} ${s}\n` : b.list ? `${'   '.repeat(b.lvl || 0)}${b.list === 'ol' ? `${++n}.` : '-'} ${s}${bs[i + 1]?.list ? '' : '\n'}` : s + '\n'; }
    if (b.t === 'table') { const w = Math.max(...b.rows.map(r => r.length)), row = r => `| ${Array.from({ length: w }, (_, j) => (r[j] ? join(r[j].runs).map(mdRun).join('') : '').replace(/\n/g, ' ')).join(' | ')} |`; return [row(b.rows[0]), `|${' --- |'.repeat(w)}`, ...b.rows.slice(1).map(row)].join('\n') + '\n'; }
    return b.t === 'img' ? '*(resim)*\n' : '';
  }).join('\n').trim() + '\n';
}
const b64 = u8 => { let s = ''; for (let i = 0; i < u8.length; i += 32768) s += String.fromCharCode(...u8.subarray(i, i + 32768)); return btoa(s); };
export function blocksToHtml(bs, title) {
  const run = r => { let t = esc(r.text).replace(/\n/g, '<br>'); const st = [r.size && `font-size:${r.size}pt`, r.color && `color:${r.color}`, r.font && `font-family:'${esc(r.font)}'`].filter(Boolean).join(';'); if (st) t = `<span style="${st}">${t}</span>`; for (const k of ['b', 'i', 'u', 's']) if (r[k]) t = `<${k}>${t}</${k}>`; return r.link ? `<a href="${esc(r.link)}">${t}</a>` : t; };
  let h = '', open = []; const close = n => { while (open.length > n) h += `</${open.pop()}>`; };
  for (const b of bs) {
    if (b.t === 'p' && b.list) { const l = (b.lvl || 0) + 1; close(l); if (open.length === l && open[l - 1] !== b.list) close(l - 1); while (open.length < l) { open.push(b.list); h += `<${b.list}>`; } h += `<li>${b.runs.map(run).join('')}</li>`; continue; }
    close(0); const tag = b.h ? 'h' + b.h : 'p'; h += b.t === 'p' ? `<${tag}${b.align ? ` style="text-align:${b.align}"` : ''}>${b.runs.map(run).join('') || '&nbsp;'}</${tag}>\n` : b.t === 'table' ? `<table>${b.rows.map(r => `<tr>${r.map(c => `<td>${c.runs.map(run).join('')}</td>`).join('')}</tr>`).join('')}</table>\n` : b.t === 'img' ? `<p><img src="data:image/${b.ext === 'jpg' ? 'jpeg' : 'png'};base64,${b64(b.bytes)}" width="${Math.round(b.w / .75)}" alt=""></p>\n` : '<hr>\n';
  }
  close(0); return `<!DOCTYPE html>\n<html lang="tr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width"><title>${esc(title)}</title><style>body{font:16px/1.5 Calibri,Carlito,sans-serif;max-width:800px;margin:2em auto;padding:0 16px}table{border-collapse:collapse}td{border:1px solid #999;padding:4px 8px}img{max-width:100%}</style></head><body>\n${h}</body></html>\n`;
}
export async function docxToBlocks(bytes) {
  await script('mammoth.browser.min.js'); const r = await window.mammoth.convertToHtml({ arrayBuffer: bytes.slice().buffer }, { styleMap: ["p[style-name='Title'] => h1:fresh", 'u => u', 'strike => s'] }); return htmlToBlocks(r.value);
}

/* ---------- ODT, RTF, EPUB -> bloklar ---------- */
export async function odtToBlocks(bytes) {
  const Z = await zipLib(), z = await Z.loadAsync(bytes), f = z.file('content.xml'); if (!f) throw new Error('ODT dosyası okunamadı');
  const x = new DOMParser().parseFromString(await f.async('string'), 'text/xml'), sty = {}, A = (n, k) => [...n.attributes].find(a => a.localName === k)?.value;
  for (const s of x.getElementsByTagName('style:style')) { const p = s.getElementsByTagName('style:text-properties')[0], q = s.getElementsByTagName('style:paragraph-properties')[0]; sty[A(s, 'name')] = [p && A(p, 'font-weight') === 'bold' && 'font-weight:bold', p && A(p, 'font-style') === 'italic' && 'font-style:italic', p && /solid/.test(A(p, 'text-underline-style') || '') && 'text-decoration:underline', p && A(p, 'color') && 'color:' + A(p, 'color'), p && /pt$/.test(A(p, 'font-size') || '') && 'font-size:' + A(p, 'font-size'), q && { center: 'text-align:center', end: 'text-align:right', justify: 'text-align:justify' }[A(q, 'text-align')]].filter(Boolean).join(';'); }
  async function conv(n) {
    if (n.nodeType === 3) return esc(n.data); if (n.nodeType !== 1) return ''; const t = n.localName, kids = async () => (await Promise.all([...n.childNodes].map(conv))).join(''), s = sty[A(n, 'style-name')], st = s ? ` style="${esc(s)}"` : '';
    if (t === 's') return '&nbsp;'.repeat(+A(n, 'c') || 1); if (t === 'tab') return '\t'; if (t === 'line-break') return '<br>'; if (/^(annotation|tracked-changes|sequence-decls|title|desc)$/.test(t)) return '';
    if (t === 'h') { const l = Math.min(3, +A(n, 'outline-level') || 1); return `<h${l}${st}>${await kids()}</h${l}>`; } if (t === 'p') return `<p${st}>${await kids() || ''}</p>`; if (t === 'span') return `<span${st}>${await kids()}</span>`; if (t === 'a') return `<a href="${esc(A(n, 'href') || '')}">${await kids()}</a>`;
    if (t === 'list') return `<ul>${await kids()}</ul>`; if (t === 'list-item') return `<li>${(await kids()).replace(/<\/?p[^>]*>/g, '')}</li>`; if (t === 'table') return `<table>${await kids()}</table>`; if (t === 'table-row') return `<tr>${await kids()}</tr>`; if (t === 'table-cell') return `<td>${await kids()}</td>`;
    if (t === 'image') { const p = z.file(A(n, 'href') || ''); if (!p) return ''; const e = p.name.split('.').pop().toLowerCase(); return `<img src="data:image/${e === 'jpg' ? 'jpeg' : e === 'svg' ? 'svg+xml' : e};base64,${await p.async('base64')}">`; } return kids();
  }
  return htmlToBlocks(await conv(x.getElementsByTagName('office:text')[0] || x.documentElement));
}
export function rtfToBlocks(bytes) {
  const s = new TextDecoder('latin1').decode(bytes), out = []; let cur = [], st = { uc: 1 }, skip = 0; const stack = [], cp = +(s.match(/\\ansicpg(\d+)/)?.[1] || 1254); let dec; try { dec = new TextDecoder('windows-' + cp); } catch { dec = new TextDecoder('windows-1254'); }
  const put = t => { if (st.skip) return; const l = cur.at(-1); if (l && l.b === st.b && l.i === st.i && l.u === st.u && l.size === st.size) l.text += t; else cur.push({ text: t, b: st.b, i: st.i, u: st.u, size: st.size }); }, end = () => { const o = { t: 'p', align: st.align, runs: cur }, m = cur[0]?.text.match(/^\s*(?:([\uf0b7\u2022\u00b7])|\d{1,3}[.)])\s*(?=\t|$)\t?/); if (m && (cur.length > 1 || m[0].length < cur[0].text.length)) { o.list = m[1] ? 'ul' : 'ol'; cur[0].text = cur[0].text.slice(m[0].length); if (!cur[0].text) cur.shift(); if (cur[0]) cur[0].text = cur[0].text.replace(/^\t/, ''); } out.push(o); cur = []; };
  const re = /\\([a-z]+)(-?\d+)? ?|\\'([0-9a-f]{2})|\\([^a-z])|([{}])|([^\\{}\r\n]+)|[\r\n]+/gi; let m;
  while ((m = re.exec(s))) {
    const [, w, n, h, sym, br, txt] = m;
    if (br === '{') stack.push({ ...st }); else if (br === '}') st = stack.pop() || st;
    else if (h) { if (skip) skip--; else put(dec.decode(new Uint8Array([parseInt(h, 16)]))); }
    else if (sym) { if (sym === '*') st.skip = true; else if (sym === '~') put('\u00a0'); else if (/[\\{}]/.test(sym)) put(sym); }
    else if (txt) { const t = txt.slice(skip); skip = Math.max(0, skip - txt.length); if (t) put(t); }
    else if (w) { const on = n !== '0'; if (/^(fonttbl|colortbl|stylesheet|info|pict|header|footer|headerf|footerf|generator|themedata|listtable|listoverridetable|object)$/.test(w)) st.skip = true; else if (w === 'b') st.b = on || undefined; else if (w === 'i') st.i = on || undefined; else if (w === 'ul') st.u = on || undefined; else if (w === 'ulnone') st.u = undefined; else if (w === 'fs') st.size = n / 2; else if (w === 'plain') { st.b = st.i = st.u = st.size = undefined; } else if (w === 'pard') st.align = undefined; else if (w === 'qc') st.align = 'center'; else if (w === 'qr') st.align = 'right'; else if (w === 'qj') st.align = 'justify'; else if (w === 'par') { if (!st.skip) end(); } else if (w === 'line') put('\n'); else if (w === 'tab' || w === 'cell') put('\t'); else if (w === 'row') { if (!st.skip) end(); } else if (w === 'uc') st.uc = +n; else if (w === 'u') { put(String.fromCharCode((+n + 65536) % 65536)); skip = st.uc; } else if (w === 'emdash') put('—'); else if (w === 'endash') put('–'); else if (w === 'bullet') put('•'); else if (w === 'lquote') put('‘'); else if (w === 'rquote') put('’'); else if (w === 'ldblquote') put('“'); else if (w === 'rdblquote') put('”'); }
  }
  if (cur.length) end(); return out;
}
export async function epubToBlocks(bytes) {
  const Z = await zipLib(), z = await Z.loadAsync(bytes), P = (s) => new DOMParser().parseFromString(s, 'text/xml'), c = P(await z.file('META-INF/container.xml').async('string')), opf = c.getElementsByTagName('rootfile')[0].getAttribute('full-path'), o = P(await z.file(opf).async('string')), dir = opf.replace(/[^/]*$/, ''), items = Object.fromEntries([...o.getElementsByTagName('item')].map(i => [i.id, i.getAttribute('href')])), out = [];
  for (const r of o.getElementsByTagName('itemref')) { const f = z.file(decodeURIComponent(dir + items[r.getAttribute('idref')])); if (!f) continue; if (out.length) out.push({ t: 'break' }); out.push(...await htmlToBlocks((await f.async('string')).replace(/<\?xml[^>]*\?>/, ''))); await pause(); } return out;
}

/* ---------- PDF sayfası -> satırlar, resimler ---------- */
// Dönen satırlar sayfanın göründüğü yönde: x soldan, y üstten, pt cinsinden.
export async function pageModel(pg, vp, lines, { images = true } = {}) {
  const m = { w: vp.width, h: vp.height, images: [], lines: [] };
  for (const l of lines) { const [x, y] = vp.convertToViewportPoint(l.x, l.y), turn = Math.abs((((vp.rotation - l.ang * 180 / Math.PI) % 360) + 540) % 360 - 180); if (turn < 3 && x > -5 && y > 0 && x < m.w + 5 && y < m.h + 5) m.lines.push({ ...l, vx: x, vy: y }); }
  if (images) {
    const ops = await pg.getOperatorList(), O = pdfjs.OPS, stack = []; let M = vp.transform.slice(); const mul = (a, b) => [a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1], a[0] * b[2] + a[2] * b[3], a[1] * b[2] + a[3] * b[3], a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5]];
    for (let i = 0; i < ops.fnArray.length && m.images.length < 60; i++) {
      const f = ops.fnArray[i], a = ops.argsArray[i];
      if (f === O.save) stack.push(M); else if (f === O.restore) M = stack.pop() || M; else if (f === O.transform) M = mul(M, a.length === 6 ? a : a[0]); else if (f === O.paintFormXObjectBegin) { stack.push(M); if (a[0]) M = mul(M, a[0]); } else if (f === O.paintFormXObjectEnd) M = stack.pop() || M;
      else if (f === O.paintImageXObject || f === O.paintInlineImageXObject) {
        const w = Math.hypot(M[0], M[1]), h = Math.hypot(M[2], M[3]); if (w < 12 || h < 12) continue;
        try {
          const o = f === O.paintInlineImageXObject ? a[0] : await new Promise((ok, no) => { const s = a[0].startsWith('g_') ? pg.commonObjs : pg.objs; s.get(a[0], ok); setTimeout(() => no(new Error('zaman aşımı')), 4000); });
          const c = el('canvas', { width: o.width, height: o.height }), q = c.getContext('2d'); if (o.bitmap) q.drawImage(o.bitmap, 0, 0); else { const d = q.createImageData(o.width, o.height), S = o.data, n = o.width * o.height; if (o.kind === 1) { const rb = (o.width + 7) >> 3; for (let k = 0; k < n; k++) { const v = S[Math.floor(k / o.width) * rb + ((k % o.width) >> 3)] >> (7 - (k % o.width) % 8) & 1 ? 255 : 0; d.data.set([v, v, v, 255], k * 4); } } else if (o.kind === 2) for (let k = 0; k < n; k++) { d.data[k * 4] = S[k * 3]; d.data[k * 4 + 1] = S[k * 3 + 1]; d.data[k * 4 + 2] = S[k * 3 + 2]; d.data[k * 4 + 3] = 255; } else d.data.set(S.subarray(0, n * 4)); q.putImageData(d, 0, 0); }
          const xs = [M[4], M[4] + M[0], M[4] + M[2], M[4] + M[0] + M[2]], ys = [M[5], M[5] + M[1], M[5] + M[3], M[5] + M[1] + M[3]], x = Math.min(...xs), y = Math.min(...ys), W = Math.max(...xs) - x, H = Math.max(...ys) - y;
          const out = el('canvas', { width: Math.max(1, Math.round(W * c.width / w)), height: Math.max(1, Math.round(H * c.height / h)) }), z = out.getContext('2d'), k = out.width / W; z.setTransform(M[0] * k / c.width, M[1] * k / c.width, -M[2] * k / c.height, -M[3] * k / c.height, (M[4] + M[2] - x) * k, (M[5] + M[3] - y) * k); z.drawImage(c, 0, 0);
          m.images.push({ x, y, w: W, h: H, canvas: out });
        } catch (e) { console.warn('resim alınamadı', e); }
      }
    }
  }
  return m;
}
// Aynı hizadaki parçaları satırlara toplar
function rowsOf(lines) {
  const rows = []; for (const l of [...lines].sort((a, b) => a.vy - b.vy || a.vx - b.vx)) { const r = rows.at(-1); if (r && Math.abs(r.y - l.vy) < Math.min(l.size, r.size) * .45) { r.segs.push(l); r.size = Math.max(r.size, l.size); } else rows.push({ y: l.vy, size: l.size, segs: [l] }); }
  for (const r of rows) r.segs.sort((a, b) => a.vx - b.vx); return rows;
}
function columns(rows) { // sütun başlangıçları: birbirine binen aralıkları birleştirir
  const iv = rows.flatMap(r => r.segs.map(s => [s.vx, s.vx + s.w])).sort((a, b) => a[0] - b[0]), c = []; for (const [a, b] of iv) { const l = c.at(-1); if (l && a < l[1] - 1) l[1] = Math.max(l[1], b); else c.push([a, b]); } return c;
}
const colOf = (cols, s) => { let k = 0; cols.forEach((c, i) => { if (s.vx + 1 >= c[0]) k = i; }); return k; };
const runOf = l => ({ text: l.text, b: l.bold || undefined, i: l.italic || undefined, size: Math.round(l.size * 2) / 2, font: l.mono ? 'Courier New' : l.serif ? 'Times New Roman' : 'Arial', color: l.color && l.color !== '#000000' ? l.color : undefined });

export async function modelToBlocks(m, body) {
  const out = [], rows = rowsOf(m.lines), left = Math.min(...m.lines.map(l => l.vx), m.w), right = Math.max(...m.lines.map(l => l.vx + l.w), 0), full = m.images.find(i => i.w * i.h > m.w * m.h * .85), imgs = m.images.filter(i => i !== full || !m.lines.length).sort((a, b) => a.y - b.y);
  // iki sütunlu metin sayfası: sütunları sırayla oku
  const mid = m.w / 2, wide = m.lines.filter(l => l.text.length > 25); if (wide.length > 12) { const L = wide.filter(l => l.vx + l.w < mid + 8), R = wide.filter(l => l.vx > mid - 8); if (L.length > 5 && R.length > 5 && L.length + R.length > wide.length * .85) { const top = Math.min(...[...L, ...R].map(l => l.vy)) - 2, sp = l => l.vy < top || (l.vx < mid - 10 && l.vx + l.w > mid + 10); const H = m.lines.filter(sp), rest = m.lines.filter(l => !sp(l)), part = async (ls, im) => modelToBlocks({ ...m, lines: ls, images: im, one: true }, body); return [...(H.length ? await part(H, []) : []), ...await part(rest.filter(l => l.vx + l.w / 2 < mid), imgs.filter(i => i.x + i.w / 2 < mid)), ...await part(rest.filter(l => l.vx + l.w / 2 >= mid), imgs.filter(i => i.x + i.w / 2 >= mid))]; } }
  const pushImg = async i => { const big = i.canvas.width * i.canvas.height > 4e5; out.push({ t: 'img', bytes: await blobBytes(await canvasBlob(i.canvas, big ? 'image/jpeg' : 'image/png', .88)), ext: big ? 'jpg' : 'png', w: i.w, h: i.h, align: Math.abs(i.x + i.w / 2 - m.w / 2) < 15 && i.w < m.w * .7 ? 'center' : undefined }); };
  let p = null, prev = null; const item = w => w.segs.length === 2 && /^\s*([•●▪◦‣·–-]|\d{1,2}[.)])\s*$/.test(w.segs[0].text); // madde işareti + yazı tablo sayılmaz
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r]; while (imgs[0] && imgs[0].y < row.y) { p = null; await pushImg(imgs.shift()); }
    let e = r; while (e < rows.length && rows[e].segs.length > 1 && !item(rows[e]) && (e === r || rows[e].y - rows[e - 1].y < rows[e].size * 3.2)) e++;
    if (e - r >= 2) { const grp = rows.slice(r, e), cols = columns(grp); if (cols.length > 1 && grp.filter(g => new Set(g.segs.map(s => colOf(cols, s))).size > 1).length >= 2) { out.push({ t: 'table', widths: cols.map((c, i) => Math.max(20, (cols[i + 1]?.[0] ?? Math.max(right, c[1])) - c[0])), rows: grp.map(g => { const cells = cols.map(() => ({ runs: [] })); for (const s of g.segs) { const c = cells[colOf(cols, s)]; if (c.runs.length) c.runs.push({ text: ' ' }); c.runs.push(runOf(s)); } return cells; }) }); p = null; prev = null; r = e - 1; continue; } }
    const s0 = row.segs[0], sN = row.segs.at(-1), x0 = s0.vx, x1 = sN.vx + sN.w, runs = row.segs.flatMap((s, i) => [...(i ? [{ ...runOf(s), text: s.vx - row.segs[i - 1].vx - row.segs[i - 1].w > s.size * 2 ? '\t' : ' ' }] : []), runOf(s)]);
    const bul = runs[0].text.match(/^\s*[•●▪◦‣·–-]\s+/) || (/^\s*[•●▪◦‣]\s*$/.test(runs[0].text) && [runs[0].text]), num = runs[0].text.match(/^\s*\d{1,2}[.)]\s+/) || (/^\s*\d{1,2}[.)]$/.test(runs[0].text) && runs.length > 1 && [runs[0].text]);
    const mx = (x0 + x1) / 2, center = !m.one && (Math.abs(mx - (left + right) / 2) < 6 || Math.abs(mx - m.w / 2) < 4) && x0 - left > 25, r0 = !center && x0 - left > (right - left) * .5 && right - x1 < 4;
    const same = p && prev && !bul && !num && Math.abs(prev.size - row.size) < .8 && row.y - prev.y < row.size * 1.75 && row.y - prev.y > 0 && p.head === (row.size > body * 1.18) && (center ? p.align === 'center' : p.align !== 'center' && prev.x1 > right - (right - left) * (p.list ? .3 : .2) && (p.list || Math.abs(prev.x0 - x0) < row.size * 3));
    if (same) { const l = p.runs.at(-1); if (/[a-zçğıöşü]-$/i.test(l.text)) l.text = l.text.slice(0, -1); else if (!/\s$/.test(l.text)) l.text += ' '; p.runs.push(...runs); }
    else {
      const size = row.size, h = size > body * 1.6 ? 1 : size > body * 1.3 ? 2 : size > body * 1.18 ? 3 : 0; const gap = prev ? row.y - prev.y - row.size * 1.25 : 0; if (p && gap > 0) p.after = Math.min(24, Math.round(gap));
      p = { t: 'p', after: 2, h: h || undefined, head: size > body * 1.18, align: center ? 'center' : r0 ? 'right' : undefined, runs };
      if (bul || num) { p.list = bul ? 'ul' : 'ol'; runs[0].text = runs[0].text.slice((bul || num)[0].length); if (!runs[0].text) { runs.shift(); if (runs[0]?.text.trim() === '') runs.shift(); } if (p.list === 'ol' && +(num[0].match(/\d+/)[0]) !== (out.filter(b => b.t === 'p').at(-1)?.n || 0) + 1) { p.list = undefined; runs.unshift({ ...runOf(s0), text: num[0].trim() + ' ' }); } else if (p.list === 'ol') p.n = +num[0].match(/\d+/)[0]; } else if (!center && !r0 && x0 - left > 14) p.indent = Math.round(x0 - left);
      out.push(p);
    }
    prev = { y: row.y, size: row.size, x0, x1 };
  }
  for (const i of imgs) await pushImg(i); return out;
}
export const bodySize = lines => { const c = {}; for (const l of lines) { const k = Math.round(l.size * 2) / 2; c[k] = (c[k] || 0) + l.text.length; } return +(Object.entries(c).sort((a, b) => b[1] - a[1])[0]?.[0] || 11); };
export function modelToRows(m) { const rows = rowsOf(m.lines); if (!rows.length) return { rows: [], cols: [] }; const multi = rows.filter(r => r.segs.length > 1), cols = columns(multi.length > 1 ? multi : rows); return { cols, rows: rows.map(r => { const o = Array(cols.length).fill(''); for (const s of r.segs) { const k = colOf(cols, s); o[k] = o[k] ? o[k] + ' ' + s.text.trim() : s.text.trim(); } return { cells: o, bold: r.segs.every(s => s.bold) }; }) }; }
export function toNumber(s) { // Türkçe yazımlı sayıları sayıya çevirir; emin olunmayan yazı olarak kalır
  if (/^-?(0|[1-9]\d{0,14})$/.test(s)) return +s; if (/^-?\d{1,3}(\.\d{3})*,\d+$/.test(s) || /^-?\d+,\d+$/.test(s)) return +s.replace(/\./g, '').replace(',', '.'); if (/^-?\d{1,3}(\.\d{3}){2,}$/.test(s)) return +s.replace(/\./g, ''); return null;
}
