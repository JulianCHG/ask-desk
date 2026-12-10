// Ask Desk - file readers: Excel (incl. HR-system exports with prefixed XML), PowerPoint (text, chart series,
// speaker notes, OCR of pictures), Word, PDF (text, OCR fallback for scans via ocr-pdf.ps1 = Windows built-in OCR), draw.io.
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { createRequire } from 'node:module';
import { execFileSync } from 'node:child_process';
const require = createRequire(import.meta.url);
const JSZip = require('jszip');
const HERE = path.dirname(decodeURIComponent(new URL(import.meta.url).pathname).replace(/^\/(\w:)/, '$1'));
export const BIG_SHEET = 60_000;
const OCR_DIR = process.env.ASK_DESK_OCR || path.join(HERE, '..', 'data', 'cache', 'ocr');
const OCR_PS = path.join(HERE, 'ocr-pdf.ps1');
const MIN_IMG_BYTES = 15_000;
// ---------- helpers ----------
const unesc = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d)).replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&amp;/g, '&');
const xmlText = s => unesc(s.replace(/<[^>]+>/g, ''));
const hash = s => crypto.createHash('sha1').update(s).digest('hex').slice(0, 16);
const round = v => String(Math.round(v * 10000) / 10000);
const stamp = ms => { const d = new Date(ms), p = n => String(n).padStart(2, '0'); return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`; }; // local time

// ---------- xlsx (own reader: tolerant of prefixed XML from HR-system exports) ----------
// Strip namespace prefixes on tags so <x:c> and <c> parse the same.
const noNs = xml => xml.replace(/<(\/?)[A-Za-z0-9]+:/g, '<$1');
const attr = (tag, name) => tag.match(new RegExp(`\\s${name}="([^"]*)"`))?.[1];
const colIdx = ref => { let n = 0; for (const ch of ref.match(/^[A-Z]+/)[0]) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; };
const BUILTIN_DATE = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47]);
function excelDate(v, withTime) {
  const d = new Date(Math.round((v - 25569) * 86400000));
  if (isNaN(d)) return String(v);
  const iso = d.toISOString();
  return withTime && v % 1 ? iso.slice(0, 16).replace('T', ' ') : (v < 1 ? iso.slice(11, 16) : iso.slice(0, 10));
}

async function xlsxSheets(abs) {
  const zip = await JSZip.loadAsync(fs.readFileSync(abs));
  const get = async p => { const f = zip.file(p.replace(/^\//, '')); return f ? noNs(await f.async('string')) : null; };
  const resolve = (base, t) => t.startsWith('/') ? t.slice(1) : path.posix.normalize(path.posix.join(path.posix.dirname(base), t));
  const rootRels = await get('_rels/.rels');
  const wbPath = resolve('', rootRels?.match(/Target="([^"]*)"[^>]*Type="[^"]*officeDocument"|Type="[^"]*officeDocument"[^>]*Target="([^"]*)"/)?.slice(1).find(Boolean) ?? 'xl/workbook.xml');
  const wb = await get(wbPath);
  const wbRels = await get(path.posix.join(path.posix.dirname(wbPath), '_rels', path.posix.basename(wbPath) + '.rels')) ?? '';
  const relMap = {}; let ssPath, stPath;
  for (const m of wbRels.matchAll(/<Relationship\b[^>]*>/g)) {
    const t = resolve(wbPath, attr(m[0], 'Target')), type = attr(m[0], 'Type') ?? '';
    relMap[attr(m[0], 'Id')] = t;
    if (type.endsWith('/sharedStrings')) ssPath = t;
    if (type.endsWith('/styles')) stPath = t;
  }
  // shared strings
  const ss = [];
  const ssx = ssPath && await get(ssPath);
  if (ssx) for (const m of ssx.matchAll(/<si>([\s\S]*?)<\/si>/g)) ss.push(unesc([...m[1].replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(t => t[1]).join('')));
  // date styles
  const dateXf = [];
  const stx = stPath && await get(stPath);
  if (stx) {
    const custom = {};
    for (const m of stx.matchAll(/<numFmt\b[^>]*>/g)) custom[attr(m[0], 'numFmtId')] = unesc(attr(m[0], 'formatCode') ?? '');
    const xfs = stx.match(/<cellXfs\b[\s\S]*?<\/cellXfs>/)?.[0] ?? '';
    for (const m of xfs.matchAll(/<xf\b[^>]*>/g)) {
      const id = +attr(m[0], 'numFmtId'); const code = custom[id];
      dateXf.push(BUILTIN_DATE.has(id) || (code != null && /[dmy]/i.test(code.replace(/"[^"]*"|\[[^\]]*\]/g, '')) && !/^[#0.,%]/.test(code)) ? (/h/i.test(code ?? '') || id === 22 ? 2 : 1) : 0);
    }
  }
  const sheets = [];
  for (const m of (wb.match(/<sheets>([\s\S]*?)<\/sheets>/)?.[1] ?? '').matchAll(/<sheet\b[^>]*>/g)) {
    const name = unesc(attr(m[0], 'name')), rid = attr(m[0], 'r:id') ?? attr(m[0], 'id');
    const hidden = (attr(m[0], 'state') ?? 'visible') !== 'visible';
    const sx = relMap[rid] && await get(relMap[rid]);
    const rows = [];
    if (sx) for (const r of sx.matchAll(/<row\b([^>]*)>([\s\S]*?)<\/row>/g)) {
      const cells = [];
      for (const c of r[2].matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const a = c[1], body = c[2] ?? '';
        const ref = attr(a, 'r'); const t = attr(a, 't'); const s = +(attr(a, 's') ?? 0);
        const v = body.match(/<v>([\s\S]*?)<\/v>/)?.[1];
        let val = '';
        if (t === 's') val = ss[+v] ?? '';
        else if (t === 'inlineStr') val = unesc([...body.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(x => x[1]).join(''));
        else if (t === 'str' || t === 'e') val = unesc(v ?? '');
        else if (t === 'b') val = v === '1' ? 'TRUE' : 'FALSE';
        else if (v != null && v !== '') val = dateXf[s] ? excelDate(+v, dateXf[s] === 2) : (isNaN(+v) ? v : round(+v));
        val = val.replace(/[\t\r\n]+/g, ' ').trim();
        const idx = ref ? colIdx(ref) : cells.length;
        cells[idx] = val;
      }
      while (cells.length && !cells[cells.length - 1]) cells.pop();
      if (cells.some(x => x)) rows.push({ n: +(attr(r[1], 'r') ?? rows.length + 1), cells: Array.from(cells, x => x ?? '') });
    }
    // Excel tables stretched to the sheet edge leave thousands of placeholder headers ("Column1".."Column16384")
    // over empty columns; drop trailing columns that hold nothing but such placeholders.
    let width = 0;
    for (const r of rows) for (let i = r.cells.length - 1; i >= width; i--) if (r.cells[i] && !/^Column\d+$/i.test(r.cells[i])) { width = i + 1; break; }
    for (const r of rows) if (r.cells.length > width) r.cells.length = width;
    sheets.push({ name, hidden, rows: rows.filter(r => r.cells.some(x => x)) });
  }
  return sheets;
}

// header row = the row among the first 6 with the most filled cells; a filled row just above it is a group header
function tableShape(rows) {
  let hi = 0, best = -1;
  rows.slice(0, 6).forEach((r, i) => { const f = r.cells.filter(Boolean).length; if (f > best) { best = f; hi = i; } });
  const width = Math.max(...rows.map(r => r.cells.length));
  const head = rows[hi].cells, grp = hi > 0 ? rows[hi - 1].cells : [];
  let lastGrp = '';
  const cols = Array.from({ length: width }, (_, i) => {
    if (grp[i]) lastGrp = grp[i];
    const h = head[i] || `col${i + 1}`;
    return hi > 0 && lastGrp && lastGrp !== h ? `${lastGrp} / ${h}` : h;
  });
  return { cols, headerRows: hi + 1 };
}

function profile(cols, data) {
  const lines = [];
  cols.forEach((c, i) => {
    const vals = data.map(r => r[i]).filter(v => v !== '' && v != null);
    if (!vals.length) return;
    const uniq = [...new Set(vals)];
    const nums = vals.every(v => !isNaN(+v));
    const dates = vals.every(v => /^\d{4}-\d{2}-\d{2}/.test(v));
    let d = `${c}: ${vals.length} filled, ${uniq.length} distinct`;
    if (dates || nums) { const s = [...uniq].sort((a, b) => nums && !dates ? a - b : a < b ? -1 : 1); d += `, range ${s[0]} .. ${s[s.length - 1]}`; }
    else if (uniq.length <= 25) d += `: ${uniq.join(' | ')}`;
    else d += `, e.g. ${uniq.slice(0, 6).join(' | ')}`;
    lines.push('  - ' + d.slice(0, 700));
  });
  return lines.join('\n');
}

async function xlsx(abs, rel) {
  const parts = [], tables = [], sheets = [];
  for (const sh of await xlsxSheets(abs)) {
    const hid = sh.hidden ? ' (hidden sheet)' : '';
    const text = sh.rows.map(r => `r${r.n}\t` + r.cells.join('\t')).join('\n');
    if (sh.rows.length) {
      const { cols, headerRows } = tableShape(sh.rows);
      const named = cols.filter(c => !/^col\d+$/.test(c));
      sheets.push(`"${sh.name}"${hid}: ${Math.max(0, sh.rows.length - headerRows)} data rows; columns: ${named.slice(0, 30).join(', ')}${named.length > 30 ? ` … (+${named.length - 30} more)` : ''}`);
    } else sheets.push(`"${sh.name}"${hid}: empty`);
    if (text.length <= BIG_SHEET) {
      parts.push({ loc: `Sheet "${sh.name}"${hid}`, text: text || '(empty)', header: sh.rows.slice(0, 2).map(r => `r${r.n}\t` + r.cells.join('\t')).join('\n') });
      continue;
    }
    const { cols, headerRows } = tableShape(sh.rows);
    const data = sh.rows.slice(headerRows).map(r => [r.n, ...cols.map((_, i) => r.cells[i] ?? '')]);
    const tid = 't' + hash(JSON.stringify([cols, data]));
    tables.push({ id: tid, cols: ['row', ...cols], data, sheet: sh.name });
    parts.push({
      loc: `Sheet "${sh.name}"${hid}`,
      text: `[LARGE TABLE — ${data.length} rows x ${cols.length} columns. Full rows are NOT in this text; use the query_table tool with table_id "${tid}".]\n` +
        `Columns (with profile):\n${profile(cols, data.map(r => r.slice(1)))}\n` +
        `First rows:\n` + sh.rows.slice(0, headerRows + 5).map(r => `r${r.n}\t` + r.cells.join('\t')).join('\n'),
    });
  }
  return { parts, tables, overview: `Excel workbook with ${sheets.length} sheet(s):\n` + sheets.map(s => '- ' + s).join('\n') };
}

// ---------- OCR (Windows built-in, via ocr-pdf.ps1), cached by content hash ----------
fs.mkdirSync(path.join(OCR_DIR, 'img'), { recursive: true });
const runOcr = args => execFileSync('powershell', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', OCR_PS, ...args], { stdio: ['ignore', 'pipe', 'pipe'], timeout: 900_000 });
function ocrPdf(abs) {
  const h = hash(fs.readFileSync(abs));
  const cache = path.join(OCR_DIR, h + '.txt');
  if (!fs.existsSync(cache)) runOcr(['-Pdf', abs, '-Out', cache]);
  return fs.readFileSync(cache, 'utf8');
}
const imgCacheF = path.join(OCR_DIR, 'images.json');
const imgCache = fs.existsSync(imgCacheF) ? JSON.parse(fs.readFileSync(imgCacheF, 'utf8')) : {};
function ocrImages(bufs) { // bufs: [{h, buf, ext}] -> fills imgCache[h]
  const todo = bufs.filter(b => !(b.h in imgCache));
  if (!todo.length) return;
  const paths = todo.map(b => { const p = path.join(OCR_DIR, 'img', b.h + b.ext); fs.writeFileSync(p, b.buf); return p; });
  const list = path.join(OCR_DIR, 'img', 'list.txt'), out = path.join(OCR_DIR, 'img', 'out.json');
  fs.writeFileSync(list, paths.join('\n'));
  try { runOcr(['-ImageList', list, '-Out', out]); } catch { }
  const res = fs.existsSync(out) ? JSON.parse(fs.readFileSync(out, 'utf8').replace(/^﻿/, '')) : {};
  todo.forEach((b, i) => { imgCache[b.h] = (res[paths[i]] ?? '').trim(); fs.unlinkSync(paths[i]); });
  fs.writeFileSync(imgCacheF, JSON.stringify(imgCache));
}

// ---------- pptx / docx / pdf / drawio ----------
async function pptx(abs) {
  const zip = await JSZip.loadAsync(fs.readFileSync(abs));
  const slideNames = Object.keys(zip.files).filter(f => /^ppt\/slides\/slide\d+\.xml$/.test(f))
    .sort((a, b) => +a.match(/\d+/)[0] - +b.match(/\d+/)[0]);
  // real slide order from presentation.xml
  const pres = await zip.file('ppt/presentation.xml')?.async('string') ?? '';
  const presRels = await zip.file('ppt/_rels/presentation.xml.rels')?.async('string') ?? '';
  const ridT = {}; for (const m of presRels.matchAll(/<Relationship\b[^>]*>/g)) ridT[attr(m[0], 'Id')] = attr(m[0], 'Target');
  const order = [...pres.matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g)].map(m => 'ppt/' + ridT[m[1]]);
  const names = order.length ? order.filter(n => zip.file(n)) : slideNames;
  // OCR every sizeable picture used by any slide, in one batch per deck
  const slideImgs = {};
  const bufs = [];
  for (const sn of names) {
    const num = +sn.match(/slide(\d+)/)[1];
    const rels = await zip.file(`ppt/slides/_rels/slide${num}.xml.rels`)?.async('string') ?? '';
    slideImgs[sn] = [];
    for (const m of rels.matchAll(/Target="\.\.\/media\/([^"]+\.(png|jpe?g|bmp|gif|tiff?))"/gi)) {
      const buf = await zip.file('ppt/media/' + m[1])?.async('nodebuffer');
      if (!buf || buf.length < MIN_IMG_BYTES) continue;
      const h = hash(buf);
      slideImgs[sn].push(h);
      if (!bufs.some(b => b.h === h)) bufs.push({ h, buf, ext: path.extname(m[1]).toLowerCase() });
    }
  }
  ocrImages(bufs);
  const parts = [], titles = [];
  for (const [i, sn] of names.entries()) {
    const num = +sn.match(/slide(\d+)/)[1];
    const xml = await zip.file(sn).async('string');
    const hidden = /<p:sld\b[^>]*show="0"/.test(xml) ? ' (hidden slide)' : '';
    const paras = [...xml.matchAll(/<a:p>([\s\S]*?)<\/a:p>/g)]
      .map(m => [...m[1].matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)].map(t => xmlText(t[1])).join('')).filter(Boolean);
    let text = paras.join('\n');
    const relsF = zip.file(`ppt/slides/_rels/slide${num}.xml.rels`);
    if (relsF) {
      const rels = await relsF.async('string');
      for (const m of rels.matchAll(/Target="\.\.\/charts\/(chart\d+\.xml)"/g)) {
        const cf = zip.file('ppt/charts/' + m[1]);
        if (cf) text += '\n' + chartText(await cf.async('string'));
      }
      for (const m of rels.matchAll(/Target="\.\.\/notesSlides\/(notesSlide\d+\.xml)"/g)) {
        const nf = zip.file('ppt/notesSlides/' + m[1]);
        if (nf) {
          const nt = [...(await nf.async('string')).matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)].map(t => xmlText(t[1])).join(' ').trim();
          if (nt && !/^\d+$/.test(nt)) text += '\n[Speaker notes] ' + nt;
        }
      }
    }
    for (const h of slideImgs[sn]) {
      const t = imgCache[h];
      text += t ? `\n[Text read from a picture on this slide by OCR — may have recognition errors; chart bars/lines themselves are not readable]\n${t}` : '\n(slide has a picture with no readable text)';
    }
    parts.push({ loc: `Slide ${i + 1}${hidden}`, text: text.trim() || '(no text)' });
    const charts = [...text.matchAll(/^\[Chart[^\]]*\]/gm)].map(m => m[0]);
    titles.push(`${i + 1}. ${(paras[0] ?? '(no title)').slice(0, 90)}${hidden}${charts.length ? ' — ' + charts.join(' ').slice(0, 200) : ''}`);
  }
  return { parts, overview: `PowerPoint deck, ${names.length} slide(s):\n` + titles.join('\n') };
}

function chartText(xml) {
  const title = [...(xml.match(/<c:title>[\s\S]*?<\/c:title>/)?.[0] ?? '').matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)].map(t => xmlText(t[1])).join('');
  const type = xml.match(/<c:(\w+)Chart>/)?.[1] ?? '';
  const lines = [`[Chart${type ? ' (' + type + ')' : ''}${title ? ': ' + title : ''}]`];
  for (const s of xml.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)) {
    const ser = s[1];
    const name = xmlText(ser.match(/<c:tx>[\s\S]*?<c:v>([\s\S]*?)<\/c:v>/)?.[1] ?? '');
    const pts = block => {
      const out = [];
      for (const p of (block ?? '').matchAll(/<c:pt idx="(\d+)">\s*<c:v>([\s\S]*?)<\/c:v>/g)) out[+p[1]] = xmlText(p[2]);
      return out;
    };
    const cats = pts(ser.match(/<c:(?:cat|xVal)>([\s\S]*?)<\/c:(?:cat|xVal)>/)?.[1]);
    const vals = pts(ser.match(/<c:(?:val|yVal)>([\s\S]*?)<\/c:(?:val|yVal)>/)?.[1]);
    const n = Math.max(cats.length, vals.length);
    const pairs = [];
    for (let i = 0; i < n; i++) {
      let v = vals[i];
      if (v != null && v !== '' && !isNaN(+v)) v = round(+v);
      pairs.push(`${cats[i] ?? i + 1}=${v ?? ''}`);
    }
    lines.push(`  series "${name}": ${pairs.join('; ')}`);
  }
  return lines.join('\n');
}

async function docx(abs) {
  const zip = await JSZip.loadAsync(fs.readFileSync(abs));
  const xml = await zip.file('word/document.xml').async('string');
  const body = xml.replace(/<w:tab\/>/g, '<w:t>\t</w:t>').replace(/<w:br\/>/g, '<w:t>\n</w:t>');
  const out = [];
  const para = p => [...p.matchAll(/<w:t(?: [^>]*)?>([\s\S]*?)<\/w:t>/g)].map(t => xmlText(t[1])).join('');
  for (const m of body.matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>|<w:p[ >][\s\S]*?<\/w:p>/g)) {
    if (m[0].startsWith('<w:tbl>')) {
      for (const r of m[0].matchAll(/<w:tr[ >][\s\S]*?<\/w:tr>/g))
        out.push([...r[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/g)].map(c => [...c[0].matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map(p => para(p[0])).join(' ').trim()).join('\t'));
    } else {
      const t = para(m[0]);
      if (t.trim()) out.push(t);
    }
  }
  return { parts: [{ loc: '', text: out.join('\n') || '(no text)' }] };
}

let pdfjs;
async function pdf(abs) {
  pdfjs ??= await import('pdfjs-dist/legacy/build/pdf.mjs');
  const doc = await pdfjs.getDocument({ data: new Uint8Array(fs.readFileSync(abs)), verbosity: 0, useSystemFonts: true }).promise;
  const parts = [];
  for (let i = 1; i <= doc.numPages; i++) {
    const tc = await (await doc.getPage(i)).getTextContent();
    let text = '', lastY = null;
    for (const it of tc.items) {
      const y = it.transform?.[5];
      if (lastY != null && y != null && Math.abs(y - lastY) > 2) text += '\n'; else if (text && !text.endsWith(' ')) text += ' ';
      text += it.str; lastY = y;
    }
    parts.push({ loc: `Page ${i}`, text: text.replace(/[ \t]+\n/g, '\n').replace(/ {2,}/g, ' ').trim() });
  }
  const pages = doc.numPages;
  await doc.destroy();
  const chars = parts.reduce((a, p) => a + p.text.length, 0);
  if (chars < 60 * pages) {
    // scanned document: OCR it
    const txt = ocrPdf(abs);
    const ocrParts = txt.split(/^=== Page (\d+) ===\r?$/m).slice(1);
    const out = [];
    for (let i = 0; i < ocrParts.length; i += 2) {
      const t = ocrParts[i + 1].trim();
      if (t) out.push({ loc: `Page ${ocrParts[i]} (OCR)`, text: t });
    }
    if (out.length) {
      out[0].text = '[Scanned document — text recognized by OCR, may contain small recognition errors]\n' + out[0].text;
      return { parts: out };
    }
    return { parts: [{ loc: '', text: '(scanned PDF: OCR found no text)' }] };
  }
  return { parts: parts.filter(p => p.text) };
}

function drawio(abs) {
  const xml = fs.readFileSync(abs, 'utf8');
  const vals = [...xml.matchAll(/value="([^"]*)"/g)].map(m => unesc(m[1]).replace(/<br\s*\/?>/g, ' ').replace(/<[^>]+>/g, '').trim()).filter(Boolean);
  return { parts: [{ loc: 'Diagram labels', text: vals.join('\n') }] };
}

async function extract(abs, rel) {
  const ext = path.extname(abs).toLowerCase();
  if (ext === '.xlsx' || ext === '.xlsm') return xlsx(abs, rel);
  if (ext === '.pptx') return pptx(abs);
  if (ext === '.docx') return docx(abs);
  if (ext === '.pdf') return pdf(abs);
  if (ext === '.drawio') return drawio(abs);
  return { parts: [{ loc: '', text: fs.readFileSync(abs, 'utf8').replace(/^\uFEFF/, '') }] };
}

export { extract, hash, stamp };
