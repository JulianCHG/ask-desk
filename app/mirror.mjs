// Ask Desk - indexer.
// Keeps a plain-text copy ("mirror") of every file in the source folder so the desk can search and read it:
//   data\mirror\files\<same path>.txt                one text file per source file (sheets / slides / pages)
//   data\mirror\files\<same path>.tables\<sheet>.tsv full rows of big sheets (too large for the .txt)
//   data\mirror\_FILE INDEX.tsv                      every file: path, period (from its name), modified, kind
//   data\mirror\_LAST UPDATE.txt                     when this last ran + what changed
// Incremental (size + modified time). Originals are only read, never changed.
// Settings: config\desk.config.json (or the file named in env ASK_DESK_CONFIG).
// Usage: node app\mirror.mjs [--full]
import fs from 'node:fs';
import path from 'node:path';

const BASE = path.resolve(path.dirname(decodeURIComponent(new URL(import.meta.url).pathname).replace(/^\/(\w:)/, '$1')), '..');
const CFG_PATH = process.env.ASK_DESK_CONFIG ? path.resolve(process.env.ASK_DESK_CONFIG) : path.join(BASE, 'config', 'desk.config.json');
const CFG = JSON.parse(fs.readFileSync(CFG_PATH, 'utf8').replace(/^﻿/, ''));
const DATA = path.resolve(path.dirname(CFG_PATH), CFG.data_folder ?? path.join('..', 'data'));
const ROOT = path.resolve(path.dirname(CFG_PATH), CFG.source_folder);
const NOTES = CFG.extra_notes?.folder && fs.existsSync(CFG.extra_notes.folder) ? CFG.extra_notes : null;
const NOTE_OK = n => new RegExp(NOTES.include_pattern ?? '.').test(n) && !(NOTES.exclude_pattern && new RegExp(NOTES.exclude_pattern).test(n));
const SKIP_TOP = CFG.skip_top_folders ?? [];
const SKIP_SEG = new RegExp(CFG.skip_folder_pattern ?? '^(node_modules|\\.git)$', 'i');
const SKIP_NAME = new RegExp(CFG.skip_file_pattern ?? '^~\\$', 'i');
const WORKING = CFG.working_copy_pattern ? new RegExp(CFG.working_copy_pattern, 'i') : null;
const EXT = new Set(['.xlsx', '.xlsm', '.pptx', '.docx', '.pdf', '.md', '.markdown', '.txt', '.csv', '.ps1', '.py', '.drawio', '.mjs']);
const VERSION = 1;

const MIR = path.join(DATA, 'mirror');
const FILES = path.join(MIR, 'files');
const STATE = path.join(DATA, 'cache', 'state.json');
process.env.ASK_DESK_OCR = path.join(DATA, 'cache', 'ocr');   // OCR results are cached here (read by readers.mjs)
const { extract, stamp } = await import('./readers.mjs');
const full = process.argv.includes('--full');
fs.mkdirSync(FILES, { recursive: true });
let state = (!full && fs.existsSync(STATE)) ? JSON.parse(fs.readFileSync(STATE, 'utf8')) : null;
if (!state || state.version !== VERSION) state = { version: VERSION, files: {} };

function walk(dir, rel = '') {
  const out = [];
  for (const e of fs.readdirSync(dir, { withFileTypes: true })) {
    const r = rel ? rel + '\\' + e.name : e.name;
    if (e.isDirectory()) {
      if (!rel && SKIP_TOP.includes(e.name)) continue;
      if (SKIP_SEG.test(e.name)) continue;
      out.push(...walk(path.join(dir, e.name), r));
    } else if (EXT.has(path.extname(e.name).toLowerCase()) && !SKIP_NAME.test(e.name)) out.push({ abs: path.join(dir, e.name), rel: r });
  }
  return out;
}
const files = walk(ROOT);
if (NOTES) for (const n of fs.readdirSync(NOTES.folder)) if (n.endsWith('.md') && NOTE_OK(n)) files.push({ abs: path.join(NOTES.folder, n), rel: (NOTES.label ?? '_notes') + '\\' + n });

// ---- period from file / folder name (e.g. W49, 1129-1205, 202611, Y2026Q3, "29 Nov to 5 Dec") ----
const MON = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
const MSUF = '(?:uary|ruary|ch|il|e|y|ust|t|tember|ober|ember)?(?![a-z])';
const pad2 = n => String(n).padStart(2, '0');
const lastDay = (y, m) => new Date(Date.UTC(y, m, 0)).getUTCDate();
function yearFor(m, d) { const now = new Date(); let y = now.getFullYear(); if (m * 100 + d > (now.getMonth() + 1) * 100 + now.getDate() + 7) y--; return y; }
function isoWeekEnd(y, w) { const jan4 = new Date(Date.UTC(y, 0, 4)); const mon = new Date(jan4); mon.setUTCDate(jan4.getUTCDate() - ((jan4.getUTCDay() + 6) % 7) + (w - 1) * 7); mon.setUTCDate(mon.getUTCDate() + 6); return mon.toISOString().slice(0, 10); }
function periodOfName(s) {
  const t = s.toLowerCase().replace(/\.[a-z0-9]+$/, '');
  let m;
  const mo = '(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)' + MSUF;
  if ((m = t.match(new RegExp(`(\\d{1,2})\\s*${mo}\\s*(?:to|-|–)\\s*(\\d{1,2})\\s*${mo}\\s*(20\\d\\d)?`))))
    { const y = m[5] ? +m[5] : yearFor(MON[m[4]], +m[3]); return { end: `${y}-${pad2(MON[m[4]])}-${pad2(+m[3])}`, label: `${+m[1]} ${m[2]} - ${+m[3]} ${m[4]} ${y}` }; }
  if ((m = t.match(new RegExp(`(\\d{1,2})\\s*(?:to|-|–)\\s*(\\d{1,2})\\s*${mo}\\s*(20\\d\\d)?`))))
    { const y = m[4] ? +m[4] : yearFor(MON[m[3]], +m[2]); return { end: `${y}-${pad2(MON[m[3]])}-${pad2(+m[2])}`, label: `${+m[1]}-${+m[2]} ${m[3]} ${y}` }; }
  if ((m = t.match(/(?:^|[^\d])(0[1-9]|1[0-2])([0-3]\d)\s*-\s*(0[1-9]|1[0-2])([0-3]\d)(?:[^\d]|$)/)))
    { const y = yearFor(+m[3], +m[4]); return { end: `${y}-${m[3]}-${m[4]}`, label: `week ${m[1]}/${m[2]}-${m[3]}/${m[4]}` }; }
  if ((m = t.match(/(?:^|[^a-z\d])y?(20[12]\d)\s*q([1-4])(?:[^\d]|$)/)) || (m = t.match(/(?:^|[^a-z\d])q([1-4])\s*(?:fy)?\s*'?(\d{2})(?:[^\d]|$)/)))
    { const y = m[1].length === 4 ? +m[1] : 2000 + +m[2], q = m[1].length === 4 ? +m[2] : +m[1]; return { end: `${y}-${pad2(q * 3)}-${pad2(lastDay(y, q * 3))}`, label: `quarter ${y} Q${q}` }; }
  if ((m = t.match(/(?:^|[^\d])(20[12]\d)(0[1-9]|1[0-2])(?:[^\d]|$)/)))
    return { end: `${m[1]}-${m[2]}-${pad2(lastDay(+m[1], +m[2]))}`, label: `month ${m[1]}-${m[2]}` };
  if ((m = t.match(/(?:^|[^a-z])wk?\s?(\d{1,2})(?:[^\d]|$)/)) && +m[1] >= 1 && +m[1] <= 53)
    { const y = new Date().getFullYear(); return { end: isoWeekEnd(y, +m[1]), label: `week ${+m[1]}` }; }
  if ((m = t.match(/(?:^|[^\d])(0[1-9]|1[0-2])([0-3]\d)(?:[^\d]|$)/)) && +m[2] >= 1 && +m[2] <= 31)
    { const y = yearFor(+m[1], +m[2]); return { end: `${y}-${m[1]}-${m[2]}`, label: `dated ${y}-${m[1]}-${m[2]}` }; }
  const ms = [...t.matchAll(new RegExp('(?:^|[^a-z])' + mo, 'g'))].map(x => MON[x[1]]);
  if (ms.length) { const mm = Math.max(...ms), yy = t.match(/20[12]\d/), y = yy ? +yy[0] : yearFor(mm, 1); return { end: `${y}-${pad2(mm)}-${pad2(lastDay(y, mm))}`, label: ms.length > 1 ? `months up to ${y}-${pad2(mm)}` : `month ${y}-${pad2(mm)}` }; }
  return null;
}
function periodOf(p) { const segs = p.split('\\'); for (let i = segs.length - 1; i >= 0; i--) { const r = periodOfName(segs[i]); if (r) return r; } return null; }
const isWorking = p => !!WORKING && WORKING.test('\\' + p);

// ---- write one mirror file ----
const safe = s => s.replace(/[<>:"/\\|?*\x00-\x1f]/g, '_').slice(0, 80);
const outOf = rel => path.join(FILES, rel + '.txt');
const tabDirOf = rel => path.join(FILES, rel + '.tables');
function rmOut(rel) { fs.rmSync(outOf(rel), { force: true }); fs.rmSync(tabDirOf(rel), { recursive: true, force: true }); }

async function mirrorOne(f, st) {
  let res, error;
  try { res = await extract(f.abs, f.rel); } catch (e) { error = String(e.message || e).slice(0, 200); res = { parts: [{ loc: '', text: `(could not read this file: ${error})` }] }; }
  rmOut(f.rel);
  fs.mkdirSync(path.dirname(outOf(f.rel)), { recursive: true });
  const tabFiles = {};
  for (const t of res.tables ?? []) {
    fs.mkdirSync(tabDirOf(f.rel), { recursive: true });
    const tp = path.join(tabDirOf(f.rel), safe(t.sheet) + '.tsv');
    const clean = v => String(v ?? '').replace(/[\t\r\n]+/g, ' ');
    fs.writeFileSync(tp, [t.cols, ...t.data].map(r => r.map(clean).join('\t')).join('\n'), 'utf8');
    tabFiles[t.id] = path.relative(MIR, tp);
  }
  const per = periodOf(f.rel);
  let txt = `SOURCE FILE: ${f.abs}\nModified: ${stamp(st.mtimeMs)}\nPeriod (from name): ${per ? per.label + ' (ends ' + per.end + ')' : 'not in name'}\n`;
  if (isWorking(f.rel)) txt += 'STATUS: working / backup / old-version copy - record only, not an official source\n';
  if (res.overview) txt += `\n=== File overview ===\n${res.overview}\n`;
  for (const p of res.parts) {
    let t = p.text;
    t = t.replace(/use the query_table tool with table_id "(t[0-9a-f]+)"/g, (_, id) => `full rows are in "data\\mirror\\${tabFiles[id]}" (tab-separated, first line = column names; first column "row" = Excel row number)`);
    txt += `\n=== ${p.loc || 'Content'} ===\n${t}\n`;
  }
  fs.writeFileSync(outOf(f.rel), txt, 'utf8');
  return { error, chars: txt.length, tables: Object.keys(tabFiles).length };
}

// ---- main ----
const t0 = Date.now();
const rep = { changed: [], failed: [], removed: [], unchanged: 0 };
const seen = new Set();
for (const f of files) {
  seen.add(f.rel);
  const st = fs.statSync(f.abs);
  const prev = state.files[f.rel];
  if (prev && prev.size === st.size && prev.mtime === st.mtimeMs && fs.existsSync(outOf(f.rel))) { rep.unchanged++; continue; }
  const r = await mirrorOne(f, st);
  state.files[f.rel] = { size: st.size, mtime: st.mtimeMs, modified: stamp(st.mtimeMs), kind: path.extname(f.rel).slice(1).toLowerCase(), error: r.error };
  (r.error ? rep.failed : rep.changed).push(f.rel + (r.error ? '  ERROR ' + r.error : ''));
  if ((rep.changed.length + rep.failed.length) % 50 === 0) console.error(`...${rep.changed.length + rep.failed.length} read`);
}
for (const rel of Object.keys(state.files)) if (!seen.has(rel)) { rmOut(rel); delete state.files[rel]; rep.removed.push(rel); }
fs.writeFileSync(STATE, JSON.stringify(state));

// index: newest period first, files without a period last
const rows = Object.entries(state.files).map(([rel, s]) => { const p = periodOf(rel); return { rel, s, p }; })
  .sort((a, b) => (b.p?.end ?? '').localeCompare(a.p?.end ?? '') || a.rel.localeCompare(b.rel));
fs.writeFileSync(path.join(MIR, '_FILE INDEX.tsv'),
  ['path in source folder\tperiod ends\tperiod\tmodified\tkind\tstatus', ...rows.map(({ rel, s, p }) =>
    [rel, p?.end ?? '', p?.label ?? '', s.modified, s.kind, [isWorking(rel) ? 'working/old copy' : '', s.error ? 'unreadable' : ''].filter(Boolean).join(', ')].join('\t'))].join('\n'), 'utf8');
const summary = `files: ${files.length} | read ${rep.changed.length} | unchanged ${rep.unchanged} | failed ${rep.failed.length} | removed ${rep.removed.length} | ${Math.round((Date.now() - t0) / 1000)}s`;
fs.writeFileSync(path.join(MIR, '_LAST UPDATE.txt'),
  `Last updated: ${stamp(Date.now())}\n${summary}\n\n-- changed --\n${rep.changed.join('\n')}\n\n-- failed --\n${rep.failed.join('\n')}\n\n-- removed --\n${rep.removed.join('\n')}\n`, 'utf8');
console.log(summary);
