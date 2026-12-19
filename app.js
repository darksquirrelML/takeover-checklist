/* Take-over Checklist: offline phone app. All data stays in this phone's storage (IndexedDB). */
'use strict';
const APP_VERSION = '1.4.0';
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const BAD_CONDITIONS = ['Missing', 'Not working', 'Poor'];
const DEFAULT_CONDITIONS = ['Good', 'Fair', 'Poor', 'Not working', 'Missing', 'Not seen'];
const PHOTO_MAX = 1600, PHOTO_QUALITY = 0.7;
const PART_LIMIT = 120 * 1024 * 1024; // split photo zips at about 120 MB

/* ---------------- storage ---------------- */
let _db, _dbName = 'takeover-checklist';
function openDb() {
  if (_db) return Promise.resolve(_db);
  return new Promise((res, rej) => {
    const r = indexedDB.open(_dbName, 1);
    r.onupgradeneeded = () => {
      const d = r.result;
      d.createObjectStore('meta');
      d.createObjectStore('entries', { keyPath: 'k' });
      d.createObjectStore('photos', { keyPath: 'name' });
      d.createObjectStore('log', { keyPath: 'id' });
    };
    r.onsuccess = () => { _db = r.result; res(_db); };
    r.onerror = () => rej(r.error);
  });
}
async function store(name, mode, fn) {
  const d = await openDb();
  return new Promise((res, rej) => {
    const t = d.transaction(name, mode);
    const s = t.objectStore(name);
    let out;
    const r = fn(s);
    if (r && 'onsuccess' in r) r.onsuccess = () => { out = r.result; };
    t.oncomplete = () => res(out);
    t.onerror = () => rej(t.error);
    t.onabort = () => rej(t.error || new Error('Storage write aborted (phone storage may be full)'));
  });
}
const dbGet = (s, k) => store(s, 'readonly', st => st.get(k));
const dbAll = (s) => store(s, 'readonly', st => st.getAll());
const dbPut = (s, v, k) => store(s, 'readwrite', st => k === undefined ? st.put(v) : st.put(v, k));
const dbDel = (s, k) => store(s, 'readwrite', st => st.delete(k));
const dbClear = (s) => store(s, 'readwrite', st => st.clear());

/* ---------------- state ---------------- */
const S = {
  model: null, entries: new Map(), photos: new Map(), log: [],
  settings: { lastBackup: null, changes: 0, uncheckedOnly: false },
  filter: {}, search: {}
};
const $ = (sel, el = document) => el.querySelector(sel);
const esc = (v) => String(v == null ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const blank = (v) => v === undefined || v === null || v === '';
const key = (sheet, row) => sheet + '!' + row;

/* ---------------- several checklists: one database each ---------------- */
const REG_KEY = 'tc.projects', CUR_KEY = 'tc.current', DEFAULT_DB = 'takeover-checklist';
function regList() { try { return JSON.parse(localStorage.getItem(REG_KEY)) || []; } catch (e) { return []; } }
function regSave(list) { try { localStorage.setItem(REG_KEY, JSON.stringify(list)); } catch (e) { /* ignore */ } }
function regCurrent() { const l = regList(); return l.find(p => p.db === _dbName) || { id: 'p0', db: _dbName, title: '' }; }
async function initRegistry() {
  const list = regList();
  if (!list.some(p => p.db === DEFAULT_DB)) list.unshift({ id: 'p0', db: DEFAULT_DB, title: '' });
  try { // recover any checklist databases missing from the list
    if (indexedDB.databases) for (const d of await indexedDB.databases()) {
      if (d.name && d.name.startsWith(DEFAULT_DB + '-') && !list.some(p => p.db === d.name)) list.push({ id: d.name.slice(DEFAULT_DB.length + 1), db: d.name, title: '' });
    }
  } catch (e) { /* ignore */ }
  regSave(list);
  let cur = null; try { cur = localStorage.getItem(CUR_KEY); } catch (e) { /* ignore */ }
  const p = list.find(x => x.id === cur) || list[0];
  _dbName = p.db;
}
async function switchProject(id) {
  const p = regList().find(x => x.id === id);
  if (!p) return;
  if (_db) { _db.close(); _db = null; }
  _dbName = p.db;
  try { localStorage.setItem(CUR_KEY, p.id); } catch (e) { /* ignore */ }
  S.filter = {}; S.search = {};
  S.settings = { lastBackup: null, changes: 0, uncheckedOnly: false };
  await loadState();
}
function newProject() {
  const id = 'c' + Date.now().toString(36);
  const list = regList(); const p = { id, db: DEFAULT_DB + '-' + id, title: '' };
  list.push(p); regSave(list); return p;
}
async function removeProject(id) {
  const list = regList(); const p = list.find(x => x.id === id);
  if (!p) return;
  if (p.db === _dbName && _db) { _db.close(); _db = null; }
  if (p.db === DEFAULT_DB) { // keep the first database, just empty it
    const keep = _dbName; _dbName = DEFAULT_DB;
    for (const st of ['entries', 'photos', 'log', 'meta']) await dbClear(st);
    if (_db) { _db.close(); _db = null; } _dbName = keep;
    p.title = ''; regSave(list);
  } else {
    await new Promise(res => { const r = indexedDB.deleteDatabase(p.db); r.onsuccess = r.onerror = r.onblocked = () => res(); });
    regSave(list.filter(x => x !== p));
  }
}
function projectTitle(p, model) {
  return p.title || (model && model.fileName ? model.fileName.replace(/\.xlsx$/i, '') : '') || 'Empty checklist';
}
async function peekModel(p) { // read another checklist's name and progress without switching
  return new Promise(res => {
    const r = indexedDB.open(p.db, 1);
    r.onupgradeneeded = () => { const d = r.result; d.createObjectStore('meta'); d.createObjectStore('entries', { keyPath: 'k' }); d.createObjectStore('photos', { keyPath: 'name' }); d.createObjectStore('log', { keyPath: 'id' }); };
    r.onsuccess = () => {
      const d = r.result; const t = d.transaction(['meta', 'entries'], 'readonly');
      const out = {};
      t.objectStore('meta').get('model').onsuccess = e => { const m = e.target.result; out.fileName = m && m.fileName; out.loaded = !!m; };
      t.objectStore('entries').count().onsuccess = e => { out.entries = e.target.result; };
      t.oncomplete = () => { d.close(); res(out); }; t.onerror = () => { d.close(); res(out); };
    };
    r.onerror = () => res({});
  });
}

async function loadState() {
  S.model = await dbGet('meta', 'model') || null;
  if (S.model && S.model.v !== 2) { // saved by an older version: read the master again with the new reader
    const buf = await dbGet('meta', 'master');
    if (buf) { const m = await parseMaster(buf); m.fileName = S.model.fileName; S.model = m; await dbPut('meta', m, 'model'); }
  }
  const st = await dbGet('meta', 'settings');
  if (st) Object.assign(S.settings, st);
  S.entries = new Map((await dbAll('entries')).map(e => [e.k, e]));
  S.photos = new Map();
  // getAll would load every blob into memory; use a cursor and keep only the small fields
  await new Promise(async (res) => {
    const d = await openDb();
    const t = d.transaction('photos', 'readonly');
    t.objectStore('photos').openCursor().onsuccess = (ev) => {
      const c = ev.target.result;
      if (!c) return;
      const v = c.value;
      S.photos.set(v.name, { name: v.name, ref: v.ref, sheet: v.sheet, row: v.row, n: v.n, size: v.size, created: v.created });
      c.continue();
    };
    t.oncomplete = res; t.onerror = res;
  });
  S.log = (await dbAll('log')).sort((a, b) => a.seq - b.seq);
  S.conflicts = ((await dbGet('meta', 'conflicts')) || []).length;
}
async function saveSettings() { await dbPut('meta', S.settings, 'settings'); }

let savedTimer;
function flashSaved(ok = true) {
  const el = $('#saved');
  el.textContent = ok ? 'Saved ✓' : 'NOT saved!';
  el.style.color = ok ? '' : '#ffd0cc';
  clearTimeout(savedTimer);
  savedTimer = setTimeout(() => { el.textContent = ''; }, 1800);
}
async function bumpChanges() {
  S.settings.changes = (S.settings.changes || 0) + 1;
  await saveSettings();
  if (S.settings.changes > 0 && S.settings.changes % 40 === 0) toast('Reminder: tap Export / Backup at the end of this walk.');
}

function sheetBy(name) { return S.model.sheets.find(s => s.name === name); }
function masterRow(sh, row) { return sh.rows[row] || {}; }
function val(sh, row, col) {
  const e = S.entries.get(key(sh.name, row));
  if (e && e.f && col in e.f) return e.f[col];
  const c = masterRow(sh, row)[col];
  return c === undefined ? '' : c;
}
async function setVal(sh, row, col, v) {
  const k = key(sh.name, row);
  const e = S.entries.get(k) || { k, sheet: sh.name, row, f: {} };
  e.f[col] = v;
  e.updated = Date.now();
  S.entries.set(k, e);
  try { await dbPut('entries', e); await bumpChanges(); flashSaved(true); }
  catch (err) { flashSaved(false); toast('Could not save: ' + err.message); }
}
function isUsed(sh, row) { // spare rows that have been taken into use
  const e = S.entries.get(key(sh.name, row));
  return !!(e && e.f && e.f._added);
}
function extraRows(sh) { // rows added past the end of a sheet that had no spare rows
  const out = [];
  for (const e of S.entries.values()) if (e.sheet === sh.name && e.f && e.f._added && e.row > sh.maxRow) out.push(e.row);
  return out.sort((a, b) => a - b);
}
function rowsOf(sh) { return sh.items.concat(sh.spares.filter(r => isUsed(sh, r)), extraRows(sh)); }
function rowExists(sh, r) { return (r in sh.rows) || isUsed(sh, r); }

/* ---------------- result logic (same as the Excel formulas) ---------------- */
function areaResult(sh, row) {
  const C = val(sh, row, 'C'), G = val(sh, row, 'G'), H = val(sh, row, 'H'), J = val(sh, row, 'J');
  if (blank(C) && blank(H) && blank(J)) return '';
  if (blank(H) && blank(J)) return 'Not checked';
  const gNum = typeof G === 'number';
  if (BAD_CONDITIONS.includes(J) || (gNum && !blank(H) && Number(H) !== G)) return 'Discrepancy';
  if (blank(J) || (gNum && blank(H))) return 'Incomplete';
  return 'OK';
}
function variance(sh, row) {
  const G = val(sh, row, 'G'), H = val(sh, row, 'H');
  if (blank(H) || blank(G)) return '';
  const d = Number(H) - Number(G);
  return isNaN(d) ? '' : Math.round(d * 1000) / 1000;
}
function areaStats(sh) {
  const s = { items: 0, notChecked: 0, incomplete: 0, ok: 0, disc: 0 };
  for (const r of rowsOf(sh)) {
    const res = areaResult(sh, r);
    if (!res) continue;
    s.items++;
    if (res === 'Not checked') s.notChecked++; else if (res === 'Incomplete') s.incomplete++;
    else if (res === 'OK') s.ok++; else if (res === 'Discrepancy') s.disc++;
  }
  s.pct = s.items ? (s.items - s.notChecked) / s.items : 0;
  return s;
}
function otherStats() {
  const m = S.model.sheets.find(s => s.kind === 'meters');
  const d = S.model.sheets.find(s => s.kind === 'docs');
  const out = { readings: 0, meters: 0, received: 0, docs: 0, chase: 0, openLog: 0, cost: 0 };
  if (m) for (const r of rowsOf(m)) { if (!blank(val(m, r, 'C'))) out.meters++; if (typeof val(m, r, 'G') === 'number') out.readings++; }
  if (d) for (const r of rowsOf(d)) {
    if (!blank(val(d, r, 'C'))) out.docs++;
    const g = val(d, r, 'G');
    if (g === 'Received') out.received++;
    if (g === 'Requested' || g === 'Not received') out.chase++;
  }
  for (const l of S.log) {
    if (!blank(l.f.E) && l.f.L !== 'Closed') out.openLog++;
    if (typeof l.f.I === 'number') out.cost += l.f.I;
  }
  return out;
}

/* ---------------- reading the master Excel ---------------- */
function parseXml(s) { return new DOMParser().parseFromString(s, 'application/xml'); }
function els(node, tag) { return Array.from(node.getElementsByTagNameNS('*', tag)); }
function colOf(ref) { return ref.replace(/[0-9$]/g, ''); }
function rowOf(ref) { return parseInt(ref.replace(/[^0-9]/g, ''), 10); }
function colNum(c) { let n = 0; for (const ch of c) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
function textOf(node) { return els(node, 't').map(t => t.textContent).join(''); }

async function readWorkbook(buf) {
  const zip = await JSZip.loadAsync(buf);
  const wb = parseXml(await zip.file('xl/workbook.xml').async('string'));
  const rels = parseXml(await zip.file('xl/_rels/workbook.xml.rels').async('string'));
  const relMap = {};
  for (const r of els(rels, 'Relationship')) {
    let t = r.getAttribute('Target');
    t = t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '');
    relMap[r.getAttribute('Id')] = t;
  }
  let sst = [];
  const sstFile = zip.file('xl/sharedStrings.xml');
  if (sstFile) sst = els(parseXml(await sstFile.async('string')), 'si').map(textOf);
  const sheets = [];
  for (const s of els(wb, 'sheet')) {
    const rid = s.getAttributeNS(NS_R, 'id') || s.getAttribute('r:id');
    sheets.push({ name: s.getAttribute('name'), path: relMap[rid] });
  }
  return { zip, sheets, sst };
}
function cellValue(c, sst) {
  const t = c.getAttribute('t');
  const v = els(c, 'v')[0];
  if (t === 's') return v ? (sst[parseInt(v.textContent, 10)] || '') : '';
  if (t === 'inlineStr') return textOf(c);
  if (t === 'str' || t === 'e') return v ? v.textContent : '';
  if (t === 'b') return v ? v.textContent === '1' : '';
  if (v && v.textContent !== '') { const n = Number(v.textContent); return isNaN(n) ? v.textContent : n; }
  return '';
}
/* Canonical columns: the app works with the T741 layout's column letters internally.
   Each sheet's real columns are found by their header labels and mapped to these. */
const CANON = {
  area: [
    ['H', /actual|found|counted/], ['I', /variance|difference/], ['J', /condition/], ['K', /^result|^status/],
    ['L', /photo/], ['M', /remark|comment|note/], ['A', /^(ref|ref\.? ?no\.?|item ref|item no\.?|s\/?n|s\/no|no\.?|#|code|tag|tag no\.?|asset (no|tag)\.?)$/],
    ['E', /spec\.? ?ref|reference|clause|source/], ['F', /qty.*written/], ['G', /qty|quantity|^nos?\.?$/],
    ['C', /^item|description|equipment|^name|^asset/], ['D', /spec|size|type|model|requirement|make/], ['B', /area|zone|location|room|level|floor|block/]
  ],
  meters: [['E', /serial/], ['F', /location/], ['G', /reading/], ['H', /unit/], ['I', /date|time/], ['J', /photo/],
    ['A', /^ref|^no/], ['B', /utility|type/], ['C', /meter|item/], ['D', /account|note/]],
  docs: [['G', /status/], ['H', /received/], ['I', /held|location/], ['J', /remark|comment/], ['A', /^ref|^no/],
    ['B', /category|type/], ['C', /document|item/], ['D', /source/], ['E', /why|purpose/], ['F', /deadline|expir/]],
  new: [['G', /status/], ['H', /supplier|target/], ['A', /^ref|^no/], ['B', /area|location/], ['C', /item/], ['D', /spec/],
    ['E', /ref|source/], ['F', /qty|quantity/]],
  log: [['A', /log no|^no\.?$|^ref/], ['B', /date found|^date$/], ['C', /sheet|area/], ['D', /item ref|ref/], ['E', /wrong|issue|description|defect/],
    ['F', /spec/], ['G', /found|actual/], ['H', /photo/], ['I', /cost/], ['J', /raised with|with/], ['K', /raised/], ['L', /status/], ['M', /remark|comment/]]
};
const ADD_COLS = { H: 'Actual qty found', I: 'Variance (actual - spec)', J: 'Condition', K: 'Result', L: 'Photo ref', M: 'Remarks' };
const NEVER = /initial|signature|signed/;
function letter(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function mapColumns(kind, header) {
  const used = new Set(), map = {};
  const cols = Object.keys(header).sort((a, b) => colNum(a) - colNum(b));
  for (const [canon, re] of CANON[kind]) {
    const c = cols.find(c2 => !used.has(c2) && re.test(String(header[c2]).trim().toLowerCase()) && !NEVER.test(String(header[c2]).toLowerCase()));
    if (c) { map[canon] = c; used.add(c); }
  }
  return map;
}
function detectKind(name, header) {
  const n = name.toLowerCase();
  if (n === 'guide') return 'guide';
  if (n === 'summary') return 'summary';
  const hv = Object.values(header).map(x => String(x).trim().toLowerCase());
  const has = (re) => hv.some(x => re.test(x));
  if (has(/^log no/) || has(/what is wrong/)) return 'log';
  if (has(/^reading/)) return 'meters';
  if (has(/date received/)) return 'docs';
  if (has(/supplier/) && has(/status/)) return 'new';
  if (has(/^item|description|equipment|^name|^asset/)) return 'area';
  return 'other';
}
function findHeaderRow(rows, maxRow) {
  for (let i = 1; i <= Math.min(20, maxRow); i++) {
    const r = rows[i] || {};
    const a = String(r.A || '').toLowerCase();
    if (a === 'ref' || a === 'log no.' || a === 'area (sheet)') return i;
  }
  for (let i = 1; i <= Math.min(20, maxRow); i++) {
    const r = rows[i] || {};
    const texts = Object.values(r).filter(v => typeof v === 'string');
    if (texts.length >= 3 && texts.some(t => /^(ref|s\/?n|no\.?|item|description|item no\.?|#)/i.test(t.trim()))) return i;
  }
  return 0;
}
function qtyNumber(v) {
  if (typeof v === 'number') return v;
  const s = String(v || '').trim();
  if (!s) return '';
  let m = s.match(/^(\d+(?:\.\d+)?)\s*[x×]\s*(\d+(?:\.\d+)?)/i);
  if (m) return Number(m[1]) * Number(m[2]);
  m = s.match(/^(\d+(?:\.\d+)?)(\s*[a-z.]*)?$/i);
  return m ? Number(m[1]) : '';
}
async function parseMaster(buf) {
  const { zip, sheets, sst } = await readWorkbook(buf);
  const out = [];
  for (const sh of sheets) {
    const doc = parseXml(await zip.file(sh.path).async('string'));
    const raw = {}; const formulas = {};
    let maxRow = 0, maxCol = 0;
    for (const r of els(doc, 'row')) {
      const rn = parseInt(r.getAttribute('r'), 10);
      maxRow = Math.max(maxRow, rn);
      const cells = {};
      for (const c of els(r, 'c')) {
        const ref = c.getAttribute('r');
        const col = colOf(ref);
        maxCol = Math.max(maxCol, colNum(col));
        const f = els(c, 'f')[0];
        if (f) { formulas[ref] = true; continue; }
        const v = cellValue(c, sst);
        if (v !== '') cells[col] = typeof v === 'string' ? v.trim() : v;
      }
      raw[rn] = cells;
    }
    const dvRaw = {};
    for (const d of els(doc, 'dataValidation')) {
      const f1 = els(d, 'formula1')[0];
      if (d.getAttribute('type') !== 'list' || !f1 || !/^"/.test(f1.textContent)) continue;
      const list = f1.textContent.replace(/^"|"$/g, '').split(',').map(x => x.trim()).filter(Boolean);
      for (const rng of (d.getAttribute('sqref') || '').split(/\s+/)) if (rng) dvRaw[colOf(rng.split(':')[0])] = list;
    }
    const headerRow = findHeaderRow(raw, maxRow);
    const rawHeader = headerRow ? raw[headerRow] : {};
    const kind = detectKind(sh.name, rawHeader);
    if (kind === 'guide' || kind === 'summary' || kind === 'other') {
      out.push({ name: sh.name, path: sh.path, kind, title: (raw[1] || {}).A || sh.name, notes: [], header: rawHeader, headerRow, rows: raw, items: [], spares: [], dv: dvRaw, maxRow, map: {}, addCols: {}, extra: [] });
      continue;
    }
    const map = mapColumns(kind, rawHeader);
    const addCols = {};
    if (kind === 'area') {
      let next = maxCol;
      for (const c of ['H', 'I', 'J', 'K', 'L', 'M']) {
        if (map[c]) continue;
        if (c === 'I' && !map.G) continue;
        if (c === 'K' && !map.G && !map.J) { /* result still useful */ }
        map[c] = letter(++next); addCols[c] = ADD_COLS[c];
      }
    }
    const inv = {}; for (const [k, v] of Object.entries(map)) inv[v] = k;
    const extra = Object.keys(rawHeader).filter(c => !inv[c] && !NEVER.test(String(rawHeader[c]).toLowerCase())).map(c => ({ col: c, label: String(rawHeader[c]) }));
    const header = {}; for (const [k, v] of Object.entries(map)) header[k] = addCols[k] || rawHeader[v];
    const dv = {}; for (const [k, v] of Object.entries(map)) if (dvRaw[v]) dv[k] = dvRaw[v];
    const canonRow = (r) => {
      const o = {};
      for (const [k, v] of Object.entries(map)) if (r[v] !== undefined && !addCols[k]) o[k] = r[v];
      for (const e of extra) if (r[e.col] !== undefined) o['x:' + e.col] = r[e.col];
      if (kind === 'area' && o.G !== undefined && typeof o.G !== 'number') { const n = qtyNumber(o.G); if (n !== '') { if (o.F === undefined && !map.F) o.F = o.G; o.G = n; } }
      if (kind === 'area' && !map.G && o.F !== undefined) { const n = qtyNumber(o.F); if (n !== '') o.G = n; }
      return o;
    };
    const rows = {}, items = [], spares = [];
    const refC = map.A, itemC = map.C || map.A;
    if (headerRow) {
      for (let i = headerRow + 1; i <= maxRow; i++) {
        const r = raw[i] || {};
        const refV = refC ? r[refC] : undefined, itemV = itemC ? r[itemC] : undefined;
        if (kind === 'log') { if (!blank(refV) && String(refV).toUpperCase() !== 'EX') { items.push(i); rows[i] = canonRow(r); } continue; }
        if (!blank(refV) || !blank(itemV)) { items.push(i); rows[i] = canonRow(r); }
        else if (kind !== 'area' || (map.K && !addCols.K ? formulas[map.K + i] : true)) { spares.push(i); rows[i] = canonRow(r); }
      }
    }
    const notes = [];
    for (let i = 2; i < (headerRow || 5); i++) { const a = (raw[i] || {}).A; if (a) notes.push(a); }
    out.push({ name: sh.name, path: sh.path, kind, title: (raw[1] || {}).A || sh.name, notes, header, rawHeader, headerRow, rows, items, spares, dv, maxRow, map, addCols, extra, growable: spares.length === 0 });
  }
  return { sheets: out, importedAt: Date.now(), v: 2 };
}

/* ---------------- photos ---------------- */
function loadImg(file) {
  return new Promise((res, rej) => {
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => { res(img); setTimeout(() => URL.revokeObjectURL(url), 1000); };
    img.onerror = () => { URL.revokeObjectURL(url); rej(new Error('Could not read the photo')); };
    img.src = url;
  });
}
async function compressPhoto(file, label) {
  const img = await loadImg(file);
  const w0 = img.naturalWidth, h0 = img.naturalHeight;
  const sc = Math.min(1, PHOTO_MAX / Math.max(w0, h0));
  const w = Math.round(w0 * sc), h = Math.round(h0 * sc);
  const cv = document.createElement('canvas'); cv.width = w; cv.height = h;
  const g = cv.getContext('2d');
  g.drawImage(img, 0, 0, w, h);
  // date and ref stamp, bottom left
  const fs = Math.max(16, Math.round(w / 40));
  g.font = `bold ${fs}px sans-serif`;
  const tw = g.measureText(label).width;
  g.fillStyle = 'rgba(0,0,0,.6)'; g.fillRect(0, h - fs * 1.7, tw + fs, fs * 1.7);
  g.fillStyle = '#fff'; g.fillText(label, fs / 2, h - fs * 0.5);
  return new Promise((res, rej) => cv.toBlob(b => b ? res(b) : rej(new Error('Could not compress the photo')), 'image/jpeg', PHOTO_QUALITY));
}
function sheetCode(sh) { return (sh.name.replace(/[^A-Za-z0-9]+/g, '') || 'Sheet').slice(0, 12); }
function photosFor(sheet, row) {
  return Array.from(S.photos.values()).filter(p => p.sheet === sheet && p.row === row).sort((a, b) => a.n - b.n);
}
function photoRefText(sheet, row) { return photosFor(sheet, row).map(p => p.name).join(', '); }
function fmtStamp(d) {
  const m = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][d.getMonth()];
  return `${String(d.getDate()).padStart(2, '0')}-${m}-${d.getFullYear()} ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
}
function takePhoto(sh, row, ref, after) {
  const inp = $('#camInput');
  inp.value = '';
  inp.onchange = async () => {
    const f = inp.files && inp.files[0];
    if (!f) return;
    const plain = String(ref || '').trim();
    const safeRef = (!plain ? sheetCode(sh) + '-R' + row : /^\d+(\.\d+)?$/.test(plain) ? sheetCode(sh) + '-' + plain : plain).replace(/[^A-Za-z0-9_-]/g, '_');
    const used = Array.from(S.photos.values()).filter(p => p.ref === safeRef).map(p => p.n);
    const n = (used.length ? Math.max(...used) : 0) + 1;
    const name = `${safeRef}-${n}.jpg`;
    toast('Saving photo…');
    try {
      const blob = await compressPhoto(f, `${safeRef}-${n}  ${fmtStamp(new Date())}`);
      const rec = { name, ref: safeRef, sheet: sh.name, row, n, size: blob.size, created: Date.now(), blob };
      await dbPut('photos', rec);
      delete rec.blob; S.photos.set(name, rec);
      await bumpChanges(); flashSaved(true);
      toast('Photo saved as ' + name);
      after && after();
    } catch (e) { flashSaved(false); toast('Photo NOT saved: ' + e.message); }
  };
  inp.click();
}
async function photoUrl(name) {
  const r = await dbGet('photos', name);
  return r && r.blob ? URL.createObjectURL(r.blob) : '';
}
async function fillThumbs(container) {
  for (const img of container.querySelectorAll('img[data-photo]')) {
    const u = await photoUrl(img.dataset.photo);
    if (u) img.src = u;
  }
}
async function deletePhoto(name) {
  await dbDel('photos', name); S.photos.delete(name); await bumpChanges();
}

/* ---------------- UI helpers ---------------- */
function toast(msg, ms = 2600) {
  const t = document.createElement('div'); t.className = 'toast'; t.textContent = msg;
  document.body.appendChild(t); setTimeout(() => t.remove(), ms);
}
function modal(html, bind) {
  const m = document.createElement('div'); m.className = 'modal';
  m.innerHTML = `<div class="sheet">${html}</div>`;
  document.body.appendChild(m);
  const close = () => m.remove();
  m.addEventListener('click', e => { if (e.target === m) close(); });
  bind && bind(m, close);
  return close;
}
function ask(msg, okLabel = 'Yes', danger = false) {
  return new Promise(res => {
    modal(`<p style="font-size:19px;font-weight:600">${msg}</p><button class="btn ${danger ? 'redfill' : 'primary'}" data-ok>${esc(okLabel)}</button><button class="btn" data-no>Cancel</button>`,
      (m, close) => {
        $('[data-ok]', m).onclick = () => { close(); res(true); };
        $('[data-no]', m).onclick = () => { close(); res(false); };
      });
  });
}
function setTitle(t) { $('#title').textContent = t; document.title = t; }
function setNav(html) {
  const n = $('#nav');
  if (!html) { n.classList.add('hidden'); n.innerHTML = ''; return n; }
  n.classList.remove('hidden'); n.innerHTML = html; return n;
}
function go(h) { location.hash = h; }
function num(v) {
  if (blank(v)) return '';
  const n = Number(String(v).replace(/,/g, ''));
  return isNaN(n) ? null : n;
}
function debounce(fn, ms = 400) { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; }
function sheetIndex(sh) { return S.model.sheets.indexOf(sh); }
function pctTxt(p) { return Math.round(p * 100) + '%'; }
function ago(ts) {
  if (!ts) return 'never';
  const m = Math.round((Date.now() - ts) / 60000);
  if (m < 2) return 'just now'; if (m < 60) return m + ' min ago';
  const h = Math.round(m / 60); if (h < 36) return h + ' h ago';
  return Math.round(h / 24) + ' days ago';
}
function backupBanner() {
  const c = S.settings.changes || 0;
  if (!c) return S.settings.lastBackup ? `<div class="banner info">Last backup ${ago(S.settings.lastBackup)}. No changes since.</div>` : '';
  const old = !S.settings.lastBackup || Date.now() - S.settings.lastBackup > 4 * 3600e3;
  return `<div class="banner ${old && c >= 10 ? 'bad' : 'warn'}">${c} change${c === 1 ? '' : 's'} since last backup (${ago(S.settings.lastBackup)}).<br>At the end of each walk, tap <b>Export / Backup</b> and save the files off the phone.</div>`;
}

/* ---------------- screens ---------------- */
const routes = [];
function route(re, fn) { routes.push([re, fn]); }
async function render() {
  S.view = (S.view || 0) + 1;
  window.scrollTo(0, 0);
  const h = decodeURIComponent(location.hash.slice(1) || '/');
  setNav('');
  $('#backBtn').style.visibility = h === '/' ? 'hidden' : 'visible';
  if (!S.model && !/^\/(help|settings|projects)/.test(h)) return welcome();
  for (const [re, fn] of routes) { const m = h.match(re); if (m) return fn(...m.slice(1)); }
  return home();
}
function main(html) { const m = $('#main'); m.innerHTML = html; return m; }

function welcome() {
  setTitle('Take-over Checklist');
  main(`<h2>Welcome</h2>
  <div class="card"><p>This app works with no signal. Everything you enter is saved on this phone straight away.</p>
  <p>First, load the master checklist Excel file (the .xlsx) from this phone. It is read on the phone and is never uploaded.</p></div>
  <button class="btn primary" id="imp">Load master checklist (Excel)</button>
  <button class="btn" id="rest">Restore from a backup</button>
  <a class="btn" href="#/help">How to use and test offline</a>`);
  $('#imp').onclick = () => importMaster(false);
  $('#rest').onclick = restoreBackup;
  if (regList().length > 1) { const a = document.createElement('a'); a.className = 'btn'; a.href = '#/projects'; a.textContent = 'Open another checklist'; $('#main').appendChild(a); }
}
function pickFile(accept, multiple = false) {
  return new Promise(res => {
    const inp = $('#fileInput');
    inp.value = ''; inp.accept = accept; inp.multiple = multiple;
    inp.onchange = () => res(Array.from(inp.files || []));
    inp.click();
  });
}
/* ---------------- updating the master file: carry entries over by item ref ---------------- */
function planMigration(oldM, newM) {
  const oldSheet = (n) => oldM.sheets.find(s => s.name === n);
  const newSheet = (n) => newM.sheets.find(s => s.name === n);
  const refOf = (sh, row, e) => String((e && e.f && e.f._added ? e.f.A : (sh.rows[row] || {}).A) || '').trim();
  const taken = new Set(), rowMap = new Map(); // old key -> new key
  const stats = { same: 0, moved: 0, kept: 0, noSheet: 0, newItems: 0 };
  const newRefIndex = new Map();
  for (const sh of newM.sheets) for (const r of sh.items) {
    const ref = String((sh.rows[r] || {}).A || '').trim();
    if (ref) { const k = sh.name + '|' + ref; if (!newRefIndex.has(k)) newRefIndex.set(k, r); }
  }
  const nextFree = new Map();
  const freeRow = (nsh) => {
    let r = nsh.spares.find(x => !taken.has(key(nsh.name, x)));
    if (!r) { const n = Math.max(nsh.maxRow, nextFree.get(nsh.name) || 0) + 1; nextFree.set(nsh.name, n); r = n; }
    taken.add(key(nsh.name, r)); return r;
  };
  const entries = Array.from(S.entries.values());
  // first pass: items found by ref
  const later = [];
  for (const e of entries) {
    const osh = oldSheet(e.sheet), nsh = newSheet(e.sheet);
    if (!nsh || !osh) { rowMap.set(e.k, { k: e.k, row: e.row, sheet: e.sheet, f: e.f }); stats.noSheet++; continue; }
    const ref = refOf(osh, e.row, e);
    const nr = ref && (!e.f._added || e.f._orphan) ? newRefIndex.get(nsh.name + '|' + ref) : undefined;
    if (nr !== undefined && !taken.has(key(nsh.name, nr))) {
      taken.add(key(nsh.name, nr));
      let f = e.f;
      if (f._orphan) { // item is back in the file: drop the copied master text and the marker
        f = Object.assign({}, f); for (const c of ['_added', '_orphan', 'A', 'B', 'C', 'D', 'G']) delete f[c];
        f.M = String(f.M || '').replace(/\s?\[Not in updated checklist\]/, '');
      }
      rowMap.set(e.k, { k: key(nsh.name, nr), sheet: nsh.name, row: nr, f });
      if (nr === e.row) stats.same++; else stats.moved++;
    } else later.push(e);
  }
  // second pass: extra items, and items no longer in the new file, become extra rows (nothing is dropped)
  for (const e of later) {
    const osh = oldSheet(e.sheet), nsh = newSheet(e.sheet);
    const f = Object.assign({}, e.f);
    if (!f._added) {
      const old = osh.rows[e.row] || {};
      for (const c of ['A', 'B', 'C', 'D', 'G']) if (!(c in f) && !blank(old[c])) f[c] = old[c];
      f._added = true; f._orphan = true;
      f.M = (f.M ? f.M + ' ' : '') + '[Not in updated checklist]';
      stats.kept++;
    } else stats.newItems++;
    const r = freeRow(nsh);
    rowMap.set(e.k, { k: key(nsh.name, r), sheet: nsh.name, row: r, f });
  }
  return { rowMap, stats };
}
async function applyMigration(buf, model, plan) {
  // keep everything needed to undo
  const photoRows = Array.from(S.photos.values()).map(p => [p.name, p.sheet, p.row]);
  await dbPut('meta', { at: Date.now(), master: await dbGet('meta', 'master'), model: S.model, entries: Array.from(S.entries.values()), photoRows, conflicts: await getConflicts() }, 'undo');
  const newEntries = [];
  for (const e of S.entries.values()) {
    const m = plan.rowMap.get(e.k) || e;
    newEntries.push({ k: m.k, sheet: m.sheet, row: m.row, f: m.f, updated: e.updated });
  }
  await dbClear('entries');
  for (const e of newEntries) await dbPut('entries', e);
  const byOld = new Map(); for (const [ok, m] of plan.rowMap) byOld.set(ok, m);
  for (const p of Array.from(S.photos.values())) {
    const m = byOld.get(key(p.sheet, p.row));
    if (!m || (m.sheet === p.sheet && m.row === p.row)) continue;
    const rec = await dbGet('photos', p.name);
    if (rec) { rec.sheet = m.sheet; rec.row = m.row; await dbPut('photos', rec); }
  }
  const conf = (await getConflicts()).map(c => { const m = byOld.get(key(c.sheet, c.row)); return m ? Object.assign({}, c, { sheet: m.sheet, row: m.row }) : c; });
  await setConflicts(conf);
  await dbPut('meta', buf, 'master');
  await dbPut('meta', model, 'model');
  await loadState();
  await bumpChanges();
}
async function undoMigration() {
  const u = await dbGet('meta', 'undo');
  if (!u) return;
  if (!(await ask(`Go back to the checklist file used before ${esc(fmtStamp(new Date(u.at)))}? Entries made since then are kept but moved back by item ref.`, 'Go back'))) return;
  // re-plan from the current file back to the old one, so newer entries are not lost
  const plan = planMigration(S.model, u.model);
  const keepUndo = u;
  await applyMigration(u.master, u.model, plan);
  await dbDel('meta', 'undo'); void keepUndo;
  toast('Back on the earlier checklist file.', 4000);
  go('/'); render();
}

async function importMaster(asNew) {
  const [f] = await pickFile('.xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  if (!f) return;

  toast('Reading the Excel file…');
  const prev = regCurrent().id;
  let created = null;
  try {
    const buf = await f.arrayBuffer();
    const model = await parseMaster(buf);
    if (!model.sheets.some(s => s.kind === 'area')) throw new Error('No checklist sheet found. A sheet needs a header row with an Item or Description column.');
    model.fileName = f.name;
    if (!asNew && S.model) { // updated version of the same checklist: carry entries over by item ref
      const plan = planMigration(S.model, model);
      const st = plan.stats;
      const ok = await ask(`<b>Update this checklist to “${esc(f.name)}”?</b><br><br>Nothing is deleted. Entries and photos are matched by item ref (e.g. SO-014):<ul>
        <li>${st.same + st.moved} item${st.same + st.moved === 1 ? '' : 's'} with entries found in the new file${st.moved ? ` (${st.moved} moved to a new row)` : ''}</li>
        ${st.newItems ? `<li>${st.newItems} item(s) you added yourself: kept</li>` : ''}
        ${st.kept ? `<li class="redtxt">${st.kept} item(s) with entries are not in the new file: kept as extra items marked “Not in updated checklist”</li>` : ''}
        ${st.noSheet ? `<li class="redtxt">${st.noSheet} entr(ies) on a sheet that is missing from the new file: kept in backups, not shown</li>` : ''}
        </ul>You can go back to the old file in Settings.`, 'Update');
      if (!ok) return;
      await applyMigration(buf, model, plan);
      toast('Checklist updated. Your entries and photos are kept.', 4000);
      go('/'); render();
      return;
    }
    if (asNew && S.model) { created = newProject(); await switchProject(created.id); }
    await dbPut('meta', buf, 'master');
    await dbPut('meta', model, 'model');
    S.model = model;
    if (navigator.storage && navigator.storage.persist) { try { await navigator.storage.persist(); } catch (e) { /* ignore */ } }
    toast('Checklist loaded: ' + model.sheets.filter(s => s.kind === 'area').length + ' checklist sheet(s).');
    go('/'); render();
  } catch (e) {
    if (created) { await removeProject(created.id); await switchProject(prev); }
    toast('Could not load: ' + e.message, 6000);
  }
}

function home() {
  setTitle('Take-over Checklist');
  const areas = S.model.sheets.filter(s => s.kind === 'area');
  const o = otherStats();
  let tot = { items: 0, notChecked: 0, disc: 0 };
  const areaHtml = areas.map(sh => {
    const s = areaStats(sh); tot.items += s.items; tot.notChecked += s.notChecked; tot.disc += s.disc;
    return `<button class="areabtn" data-go="/s/${sheetIndex(sh)}">${esc(sh.name)}
      <small>${s.items - s.notChecked} of ${s.items} checked${s.disc ? ` · <span class="redtxt">${s.disc} discrepanc${s.disc === 1 ? 'y' : 'ies'}</span>` : ''}${s.incomplete ? ` · ${s.incomplete} incomplete` : ''}</small>
      <div class="bar"><i style="width:${pctTxt(s.pct)}"></i></div></button>`;
  }).join('');
  const other = S.model.sheets.filter(s => ['meters', 'docs', 'new'].includes(s.kind)).map(sh => {
    let sub = '';
    if (sh.kind === 'meters') sub = `${o.readings} of ${o.meters} readings taken`;
    if (sh.kind === 'docs') sub = `${o.received} of ${o.docs} received${o.chase ? ` · ${o.chase} to chase` : ''}`;
    if (sh.kind === 'new') sub = `${rowsOf(sh).length} items`;
    return `<button class="areabtn" data-go="/s/${sheetIndex(sh)}">${esc(sh.name)}<small>${sub}</small></button>`;
  }).join('');
  const logSh = S.model.sheets.find(s => s.kind === 'log');
  const m = main(`<div class="card result"><span style="font-size:16px">Checklist:<br><b style="font-size:18px">${esc(projectTitle(regCurrent(), S.model))}</b></span><a class="btn small" href="#/projects">Switch / add</a></div>
    ${S.conflicts ? `<a class="banner bad" style="display:block;text-decoration:none;color:inherit" href="#/merge">${S.conflicts} item${S.conflicts === 1 ? '' : 's'} differ between phones. Tap to choose.</a>` : ''}
    ${backupBanner()}
    <input id="q" type="search" placeholder="Search all items (ref, name, zone)" enterkeyhint="search">
    <div style="height:8px"></div>
    <label class="switch">Show only unchecked items <input type="checkbox" id="unc" ${S.settings.uncheckedOnly ? 'checked' : ''}></label>
    <div class="card"><b>Overall:</b> ${tot.items - tot.notChecked} of ${tot.items} checked (${pctTxt(tot.items ? (tot.items - tot.notChecked) / tot.items : 0)})${tot.disc ? ` · <span class="redtxt">${tot.disc} discrepancies</span>` : ''}</div>
    <h3>Areas</h3>${areaHtml}
    <h3>Meters, documents, new items</h3>${other}
    <button class="areabtn" data-go="/log">${esc(logSh ? logSh.name : 'Discrepancy Log')}<small>${S.log.length} logged · ${o.openLog} not closed · S$ ${o.cost.toLocaleString()}</small></button>
    <button class="areabtn" data-go="/summary">Summary<small>Live totals per area</small></button>
    <h3>More</h3>
    <button class="btn" id="merge">Combine another phone's backup</button>
    <a class="btn" href="#/settings">Settings and storage</a>
    <a class="btn" href="#/help">Help: how to use and test offline</a>
    <p class="muted" style="text-align:center">App version ${APP_VERSION}</p>`);
  m.querySelectorAll('[data-go]').forEach(b => b.onclick = () => go(b.dataset.go));
  $('#q').addEventListener('keydown', e => { if (e.key === 'Enter') go('/search/' + encodeURIComponent($('#q').value.trim())); });
  $('#q').addEventListener('search', () => { if ($('#q').value.trim()) go('/search/' + encodeURIComponent($('#q').value.trim())); });
  $('#merge').onclick = mergeBackup;
  $('#unc').onchange = async () => { S.settings.uncheckedOnly = $('#unc').checked; await saveSettings(); };
  setNav(`<button class="btn primary" id="exp">Export / Backup</button>`);
  $('#exp').onclick = () => go('/export');
}

/* status of a row for lists and filters */
function rowStatus(sh, r) {
  if (sh.kind === 'area') return areaResult(sh, r);
  if (sh.kind === 'meters') return typeof val(sh, r, 'G') === 'number' ? 'Read' : 'Not checked';
  if (sh.kind === 'docs' || sh.kind === 'new') return val(sh, r, 'G') || 'Not checked';
  return '';
}
function pillClass(st) {
  if (st === 'OK' || st === 'Read' || st === 'Received' || st === 'Installed' || st === 'Delivered' || st === 'Not applicable') return 'OK';
  if (st === 'Discrepancy' || st === 'Not received') return 'Discrepancy';
  if (st === 'Incomplete' || st === 'Requested' || st === 'Ordered') return 'Incomplete';
  return '';
}
function itemCard(sh, r) {
  const st = rowStatus(sh, r);
  const pc = pillClass(st);
  let sub = '';
  if (sh.kind === 'area') {
    const G = val(sh, r, 'G'), H = val(sh, r, 'H'), J = val(sh, r, 'J');
    sub = `Spec ${esc(val(sh, r, 'F') || G || '–')}${!blank(H) ? ` · Found ${esc(H)}` : ''}${J ? ` · ${esc(J)}` : ''}`;
  } else if (sh.kind === 'meters') {
    sub = `${esc(val(sh, r, 'B'))}${!blank(val(sh, r, 'G')) ? ` · ${esc(val(sh, r, 'G'))} ${esc(val(sh, r, 'H'))}` : ''}`;
  } else sub = esc(val(sh, r, 'B'));
  const np = photosFor(sh.name, r).length;
  return `<button class="item ${pc}" data-row="${r}" data-sheet="${sheetIndex(sh)}">
    <div class="result"><b>${esc(val(sh, r, 'A'))}</b><span class="pill ${pc}">${esc(st || '')}</span></div>
    <div>${esc(val(sh, r, 'C'))}</div><div class="sub">${sub}${np ? ` · 📷 ${np}` : ''}</div></button>`;
}
function matches(sh, r, q) {
  if (!q) return true;
  const hay = ['A', 'B', 'C', 'D', 'E', 'M'].map(c => val(sh, r, c)).join(' ').toLowerCase();
  return q.toLowerCase().split(/\s+/).every(w => hay.includes(w));
}
function bindItemCards(m) {
  m.querySelectorAll('.item[data-row]').forEach(b => b.onclick = () => go(`/i/${b.dataset.sheet}/${b.dataset.row}`));
}

function sheetList(idx) {
  const sh = S.model.sheets[+idx];
  if (!sh) return home();
  setTitle(sh.name);
  const filters = sh.kind === 'area' ? ['All', 'Not checked', 'Incomplete', 'Discrepancy', 'OK']
    : sh.kind === 'meters' ? ['All', 'Not checked', 'Read'] : ['All', 'Not checked', ...(sh.dv.G || [])];
  let f = S.filter[sh.name] || (S.settings.uncheckedOnly ? 'Not checked' : 'All');
  const q = S.search[sh.name] || '';
  const draw = () => {
    const rows = rowsOf(sh).filter(r => (f === 'All' || rowStatus(sh, r) === f) && matches(sh, r, q));
    let lastZone = null, html = '';
    for (const r of rows) {
      const z = sh.kind === 'area' ? val(sh, r, 'B') : (sh.kind === 'docs' ? val(sh, r, 'B') : null);
      if (z !== null && z !== lastZone) { html += `<div class="zone">${esc(z || 'Other')}</div>`; lastZone = z; }
      html += itemCard(sh, r);
    }
    const list = $('#list');
    list.innerHTML = html || '<p class="muted">Nothing matches.</p>';
    $('#count').textContent = `${rows.length} shown`;
    bindItemCards(list);
  };
  const stats = sh.kind === 'area' ? areaStats(sh) : null;
  const m = main(`${sh.notes.map(n => `<p class="muted">${esc(n)}</p>`).join('')}
    ${stats ? `<div class="card"><b>${stats.items - stats.notChecked} of ${stats.items} checked</b> · OK ${stats.ok} · <span class="redtxt">Discrepancy ${stats.disc}</span> · Incomplete ${stats.incomplete}</div>` : ''}
    <input id="q" type="search" placeholder="Search this sheet" value="${esc(q)}">
    <div style="height:8px"></div>
    <div class="chips">${filters.map(x => `<button data-f="${esc(x)}" class="${x === f ? 'on' : ''}">${esc(x)}</button>`).join('')}</div>
    <div class="muted" id="count"></div><div id="list"></div>
    ${(sh.spares.length || sh.growable) && sh.kind !== 'log' ? `<button class="btn" id="add">+ Add an item not on the list</button>` : ''}`);
  m.querySelectorAll('[data-f]').forEach(b => b.onclick = () => {
    f = b.dataset.f; S.filter[sh.name] = f;
    m.querySelectorAll('[data-f]').forEach(x => x.classList.toggle('on', x === b)); draw();
  });
  $('#q').addEventListener('input', debounce(() => { S.search[sh.name] = $('#q').value.trim(); draw(); }, 250));
  const add = $('#add');
  if (add) add.onclick = () => addRow(sh);
  draw();
}
async function addRow(sh) {
  let free = sh.spares.find(r => !isUsed(sh, r));
  if (!free && sh.growable) free = Math.max(sh.maxRow, ...extraRows(sh)) + 1;
  if (!free) { toast('No spare rows left on this sheet in the Excel. Use Remarks or the Discrepancy Log.', 4500); return; }
  const prefix = String((sh.items.length && val(sh, sh.items[0], 'A')) || sheetCode(sh)).split('-')[0];
  const nums = rowsOf(sh).map(r => parseInt(String(val(sh, r, 'A')).split('-')[1], 10)).filter(n => !isNaN(n));
  const ref = `${prefix}-${String((nums.length ? Math.max(...nums) : 0) + 1).padStart(3, '0')}`;
  await setVal(sh, free, '_added', true);
  await setVal(sh, free, 'A', ref);
  go(`/i/${sheetIndex(sh)}/${free}`);
}

function searchAll(q) {
  setTitle('Search');
  const sheets = S.model.sheets.filter(s => ['area', 'meters', 'docs', 'new'].includes(s.kind));
  let html = '', n = 0;
  for (const sh of sheets) {
    const rows = rowsOf(sh).filter(r => matches(sh, r, q) && (!S.settings.uncheckedOnly || rowStatus(sh, r) === 'Not checked'));
    if (!rows.length) continue;
    n += rows.length;
    html += `<div class="zone">${esc(sh.name)} (${rows.length})</div>` + rows.slice(0, 200).map(r => itemCard(sh, r)).join('');
  }
  const m = main(`<input id="q" type="search" value="${esc(q)}" placeholder="Search all items">
    <p class="muted">${n} found${S.settings.uncheckedOnly ? ' (unchecked only)' : ''}</p>${html}`);
  $('#q').addEventListener('keydown', e => { if (e.key === 'Enter') go('/search/' + encodeURIComponent($('#q').value.trim())); });
  bindItemCards(m);
}

/* ---------------- item screen ---------------- */
function extraInfo(sh, r) {
  return (sh.extra || []).map(e => { const v = masterRow(sh, r)['x:' + e.col]; return blank(v) ? '' : `<dt>${esc(e.label)}</dt><dd>${esc(v)}</dd>`; }).join('');
}
function fieldLabel(sh, col, fallback) { return esc(sh.header[col] || fallback || col); }
function textField(sh, r, col, opts = {}) {
  const v = val(sh, r, col);
  const id = 'f_' + col;
  const lab = `<label class="l" for="${id}">${fieldLabel(sh, col, opts.label)}</label>`;
  if (opts.type === 'textarea') return lab + `<textarea id="${id}" data-col="${col}">${esc(v)}</textarea>`;
  if (opts.type === 'select') {
    const list = opts.list || [];
    return lab + `<select id="${id}" data-col="${col}"><option value="">– choose –</option>${list.map(x => `<option ${x === v ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select>`;
  }
  return lab + `<input id="${id}" data-col="${col}" ${opts.type === 'number' ? 'inputmode="decimal"' : ''} type="${opts.type === 'date' ? 'date' : opts.type === 'datetime' ? 'datetime-local' : 'text'}" value="${esc(v)}" ${opts.type === 'number' ? 'data-num="1"' : ''}>`;
}
function bindFields(m, sh, r, onChange) {
  m.querySelectorAll('[data-col]').forEach(el => {
    const save = async () => {
      let v = el.value;
      if (el.dataset.num) {
        const n = num(v);
        if (n === null) { el.style.borderColor = 'var(--bad)'; toast('Please enter a number'); return; }
        el.style.borderColor = ''; v = n;
      }
      if (v === val(sh, r, el.dataset.col)) return;
      await setVal(sh, r, el.dataset.col, v);
      onChange && onChange(el.dataset.col);
    };
    el.addEventListener(el.tagName === 'SELECT' ? 'change' : 'input', debounce(save, el.tagName === 'SELECT' ? 0 : 500));
    el.addEventListener('blur', save);
    el.addEventListener('change', save);
  });
}
function photoBlock(sh, r, ref) {
  const ps = photosFor(sh.name, r);
  return `<label class="l">Photos (${ps.length})</label>
    <button class="btn primary" id="cam">📷 Take photo</button>
    <div class="thumbs">${ps.map(p => `<figure><img data-photo="${esc(p.name)}" alt=""><button class="del" data-del="${esc(p.name)}" aria-label="Delete photo">✕</button><figcaption>${esc(p.name)}</figcaption></figure>`).join('')}</div>`;
}
function bindPhotos(m, sh, r, ref, rerender) {
  $('#cam', m).onclick = () => takePhoto(sh, r, ref, rerender);
  m.querySelectorAll('[data-del]').forEach(b => b.onclick = async () => {
    if (await ask(`Delete photo ${esc(b.dataset.del)}?`, 'Delete', true)) { await deletePhoto(b.dataset.del); rerender(); }
  });
  m.querySelectorAll('img[data-photo]').forEach(img => img.onclick = async () => {
    const u = img.src; if (!u) return;
    modal(`<img src="${u}" style="width:100%;border-radius:8px"><p>${esc(img.dataset.photo)}</p><button class="btn" data-x>Close</button>`, (mm, close) => { $('[data-x]', mm).onclick = close; });
  });
  fillThumbs(m);
}
function prevNext(sh, r) {
  const f = S.filter[sh.name] || (S.settings.uncheckedOnly ? 'Not checked' : 'All');
  const q = S.search[sh.name] || '';
  let rows = rowsOf(sh).filter(x => x === r || ((f === 'All' || rowStatus(sh, x) === f) && matches(sh, x, q)));
  const i = rows.indexOf(r);
  return [rows[i - 1], rows[i + 1]];
}
function itemScreen(idx, row) {
  const sh = S.model.sheets[+idx]; const r = +row;
  if (!sh || !rowExists(sh, r)) return home();
  const [prev, next] = prevNext(sh, r);
  const nav = setNav(`<button class="btn" id="prev" ${prev ? '' : 'disabled'}>◀ Prev</button><button class="btn primary" id="next" ${next ? '' : 'disabled'}>Next ▶</button>`);
  $('#prev', nav).onclick = () => prev && go(`/i/${idx}/${prev}`);
  $('#next', nav).onclick = () => next && go(`/i/${idx}/${next}`);
  if (sh.kind === 'area') return areaItem(sh, r);
  if (sh.kind === 'meters') return meterItem(sh, r);
  return genericItem(sh, r);
}
function addedFields(sh, r, cols) {
  if (!isUsed(sh, r)) return '';
  return `<div class="card"><b>Item not on the spec list</b>${cols.map(([c, t]) => textField(sh, r, c, { type: t })).join('')}
    <button class="btn red" id="rmrow" style="margin-top:12px">Remove this added item</button></div>`;
}
function bindAdded(m, sh, r) {
  const b = $('#rmrow', m);
  if (!b) return;
  b.onclick = async () => {
    if (!(await ask('Remove this added item and its entries?', 'Remove', true))) return;
    for (const p of photosFor(sh.name, r)) await deletePhoto(p.name);
    S.entries.delete(key(sh.name, r)); await dbDel('entries', key(sh.name, r)); await bumpChanges();
    go('/s/' + sheetIndex(sh));
  };
}
function areaItem(sh, r) {
  const view = S.view;
  const draw = () => {
    if (S.view !== view) return;
    const ref = val(sh, r, 'A');
    setTitle(ref || sh.name);
    const G = val(sh, r, 'G'), H = val(sh, r, 'H'), J = val(sh, r, 'J');
    const res = areaResult(sh, r), vr = variance(sh, r);
    const conds = sh.dv.J || DEFAULT_CONDITIONS;
    const logs = S.log.filter(l => l.f.D === ref && l.f.C === sh.name);
    const m = main(`
      ${addedFields(sh, r, [['A'], ['B'], ['C'], ['D', 'textarea'], ['G', 'number']])}
      <div class="card">
        <div class="result"><span>${esc(ref)}</span><span class="pill ${pillClass(res)}">${esc(res || '—')}</span></div>
        <div style="font-size:20px;font-weight:700;margin:6px 0">${esc(val(sh, r, 'C'))}</div>
        <dl class="kv">
          ${val(sh, r, 'B') ? `<dt>Zone</dt><dd>${esc(val(sh, r, 'B'))}</dd>` : ''}
          ${val(sh, r, 'D') ? `<dt>Spec</dt><dd>${esc(val(sh, r, 'D'))}</dd>` : ''}
          ${val(sh, r, 'E') ? `<dt>${fieldLabel(sh, 'E', 'Spec ref')}</dt><dd>${esc(val(sh, r, 'E'))}</dd>` : ''}
          ${extraInfo(sh, r)}
          <dt>Spec qty</dt><dd>${esc(val(sh, r, 'F') || (blank(G) ? '–' : G))}${!blank(G) && String(val(sh, r, 'F')) !== String(G) ? ` (= ${esc(G)})` : ''}</dd>
          <dt>Variance</dt><dd id="var">${vr === '' ? '–' : (vr > 0 ? '+' : '') + vr}</dd>
        </dl>
      </div>
      ${res === 'Discrepancy' && !logs.length ? `<div class="banner bad">This is a discrepancy. Add it to the Discrepancy Log?<button class="btn redfill" id="disc2" style="margin:8px 0 0">+ Add to Discrepancy Log</button></div>` : ''}
      <label class="l" for="qtyIn">${fieldLabel(sh, 'H', 'Actual qty found')}</label>
      <div class="qty"><button id="minus" aria-label="Less">−</button><input id="qtyIn" inputmode="decimal" type="text" value="${esc(H)}" placeholder="–"><button id="plus" aria-label="More">+</button></div>
      ${typeof G === 'number' ? `<button class="btn" id="same" style="margin-top:8px">Found = spec (${esc(G)})</button>` : ''}
      <label class="l">${fieldLabel(sh, 'J', 'Condition')}</label>
      <div class="grid2">${conds.map(c => `<button class="cond ${BAD_CONDITIONS.includes(c) ? 'bad' : ''} ${J === c ? 'on' : ''}" data-cond="${esc(c)}">${esc(c)}</button>`).join('')}</div>
      ${textField(sh, r, 'M', { type: 'textarea', label: 'Remarks' })}
      ${photoBlock(sh, r, ref)}
      <div style="height:12px"></div>
      <button class="btn red" id="disc">+ Add discrepancy${logs.length ? ` (${logs.length} logged)` : ''}</button>
      ${logs.map(l => `<button class="item Discrepancy" data-log="${l.id}"><b>${esc(logNo(l))}</b> ${esc(l.f.E || '')}<div class="sub">${esc(l.f.L || 'Open')}</div></button>`).join('')}
      ${J || !blank(H) ? `<button class="btn" id="clear">Clear qty and condition</button>` : ''}`);
    const qtyIn = $('#qtyIn');
    const saveQty = async (v) => {
      const n = num(v);
      if (n === null || (n !== '' && n < 0)) { qtyIn.style.borderColor = 'var(--bad)'; toast('Please enter a number, 0 or more'); return; }
      qtyIn.style.borderColor = '';
      if (n === val(sh, r, 'H')) return;
      await setVal(sh, r, 'H', n); refresh();
    };
    qtyIn.addEventListener('input', debounce(() => saveQty(qtyIn.value), 600));
    qtyIn.addEventListener('blur', () => saveQty(qtyIn.value));
    $('#minus').onclick = () => { const c = num(qtyIn.value) || 0; qtyIn.value = Math.max(0, c - 1); saveQty(qtyIn.value).then(draw); };
    $('#plus').onclick = () => { const c = num(qtyIn.value) || 0; qtyIn.value = c + 1; saveQty(qtyIn.value).then(draw); };
    const same = $('#same'); if (same) same.onclick = async () => { qtyIn.value = G; await saveQty(G); draw(); };
    m.querySelectorAll('[data-cond]').forEach(b => b.onclick = async () => {
      const c = b.dataset.cond === val(sh, r, 'J') ? '' : b.dataset.cond;
      await setVal(sh, r, 'J', c); draw();
    });
    bindFields(m, sh, r, (col) => { if (col !== 'M') draw(); });
    bindPhotos(m, sh, r, ref, draw);
    bindAdded(m, sh, r);
    $('#disc').onclick = () => newDiscrepancy(sh, r);
    const d2 = $('#disc2'); if (d2) d2.onclick = () => newDiscrepancy(sh, r);
    m.querySelectorAll('[data-log]').forEach(b => b.onclick = () => go('/log/' + b.dataset.log));
    const cl = $('#clear'); if (cl) cl.onclick = async () => {
      if (!(await ask('Clear the quantity and condition for this item?', 'Clear'))) return;
      await setVal(sh, r, 'H', ''); await setVal(sh, r, 'J', ''); draw();
    };
  };
  // light refresh of result and variance without re-rendering (keeps keyboard open)
  const refresh = () => {
    if (S.view !== view) return;
    const res = areaResult(sh, r), vr = variance(sh, r);
    const p = $('.card .pill'); if (p) { p.textContent = res || '—'; p.className = 'pill ' + pillClass(res); }
    const v = $('#var'); if (v) v.textContent = vr === '' ? '–' : (vr > 0 ? '+' : '') + vr;
  };
  draw();
}
function nowLocal() {
  const d = new Date(); const p = n => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}T${p(d.getHours())}:${p(d.getMinutes())}`;
}
function today() { return nowLocal().slice(0, 10); }
function meterItem(sh, r) {
  const view = S.view;
  const draw = () => {
    if (S.view !== view) return;
    const ref = val(sh, r, 'A');
    setTitle(ref || sh.name);
    const m = main(`
      ${addedFields(sh, r, [['A'], ['B'], ['C'], ['D']])}
      <div class="card"><div class="result"><span>${esc(ref)}</span><span class="pill ${pillClass(rowStatus(sh, r))}">${esc(rowStatus(sh, r))}</span></div>
      <div style="font-size:20px;font-weight:700;margin:6px 0">${esc(val(sh, r, 'C'))}</div>
      <dl class="kv"><dt>${fieldLabel(sh, 'B', 'Utility')}</dt><dd>${esc(val(sh, r, 'B'))}</dd><dt>${fieldLabel(sh, 'D', 'Account')}</dt><dd>${esc(val(sh, r, 'D'))}</dd></dl></div>
      ${textField(sh, r, 'E')}
      ${textField(sh, r, 'F')}
      ${textField(sh, r, 'G', { type: 'number' })}
      ${textField(sh, r, 'H')}
      ${textField(sh, r, 'I', { type: 'datetime' })}
      <button class="btn" id="now" style="margin-top:8px">Set date / time to now</button>
      ${photoBlock(sh, r, ref)}
      <div style="height:12px"></div>
      <button class="btn red" id="disc">+ Add discrepancy</button>`);
    bindFields(m, sh, r, (col) => { if (col === 'G' && blank(val(sh, r, 'I'))) setVal(sh, r, 'I', nowLocal()).then(draw); });
    $('#now').onclick = async () => { await setVal(sh, r, 'I', nowLocal()); draw(); };
    bindPhotos(m, sh, r, ref, draw);
    bindAdded(m, sh, r);
    $('#disc').onclick = () => newDiscrepancy(sh, r);
  };
  draw();
}
function genericItem(sh, r) {
  const view = S.view;
  const draw = () => {
    if (S.view !== view) return;
    const ref = val(sh, r, 'A');
    setTitle(ref || sh.name);
    let fields = '', info = '';
    if (sh.kind === 'docs') {
      info = ['B', 'D', 'E', 'F'].filter(c => val(sh, r, c)).map(c => `<dt>${fieldLabel(sh, c)}</dt><dd>${esc(val(sh, r, c))}</dd>`).join('');
      fields = `<label class="l">${fieldLabel(sh, 'G', 'Status')}</label><div class="grid2">${(sh.dv.G || []).map(c => `<button class="cond ${val(sh, r, 'G') === c ? 'on' : ''}" data-st="${esc(c)}">${esc(c)}</button>`).join('')}</div>`
        + textField(sh, r, 'H', { type: 'date' }) + textField(sh, r, 'I') + textField(sh, r, 'J', { type: 'textarea' });
    } else if (sh.kind === 'new') {
      info = ['B', 'D', 'E', 'F'].filter(c => val(sh, r, c)).map(c => `<dt>${fieldLabel(sh, c)}</dt><dd>${esc(val(sh, r, c))}</dd>`).join('');
      fields = `<label class="l">${fieldLabel(sh, 'G', 'Status')}</label><div class="grid2">${(sh.dv.G || []).map(c => `<button class="cond ${val(sh, r, 'G') === c ? 'on' : ''}" data-st="${esc(c)}">${esc(c)}</button>`).join('')}</div>`
        + textField(sh, r, 'H');
    }
    const m = main(`${addedFields(sh, r, [['A'], ['B'], ['C']])}
      <div class="card"><div class="result"><span>${esc(ref)}</span><span class="pill ${pillClass(rowStatus(sh, r))}">${esc(rowStatus(sh, r))}</span></div>
      <div style="font-size:20px;font-weight:700;margin:6px 0">${esc(val(sh, r, 'C'))}</div><dl class="kv">${info}</dl></div>
      ${fields}
      ${photoBlock(sh, r, ref)}
      <p class="muted">Photos here are saved with the export but this sheet has no photo column.</p>
      ${sh.kind === 'docs' ? '<button class="btn red" id="disc">+ Add discrepancy</button>' : ''}`);
    m.querySelectorAll('[data-st]').forEach(b => b.onclick = async () => {
      const c = b.dataset.st === val(sh, r, 'G') ? '' : b.dataset.st;
      await setVal(sh, r, 'G', c);
      if (c === 'Received' && sh.kind === 'docs' && blank(val(sh, r, 'H'))) await setVal(sh, r, 'H', today());
      draw();
    });
    bindFields(m, sh, r);
    bindPhotos(m, sh, r, ref, draw);
    bindAdded(m, sh, r);
    const d = $('#disc'); if (d) d.onclick = () => newDiscrepancy(sh, r);
  };
  draw();
}

/* ---------------- discrepancy log ---------------- */
function logSheet() { return S.model.sheets.find(s => s.kind === 'log'); }
function logNo(l) {
  const sh = logSheet(); const i = S.log.indexOf(l);
  if (sh && sh.items[i] !== undefined) return val(sh, sh.items[i], 'A');
  return 'D-' + String(i + 1).padStart(3, '0');
}
async function newDiscrepancy(sh, r) {
  const ref = val(sh, r, 'A');
  let what = '';
  if (sh.kind === 'area') {
    const parts = []; const G = val(sh, r, 'G'), H = val(sh, r, 'H'), J = val(sh, r, 'J');
    if (typeof G === 'number' && !blank(H) && Number(H) !== G) parts.push(H < G ? `${G - H} short` : `${H - G} more than spec`);
    if (BAD_CONDITIONS.includes(J)) parts.push(J.toLowerCase());
    what = `${val(sh, r, 'C')}${val(sh, r, 'B') ? ' (' + val(sh, r, 'B') + ')' : ''}${parts.length ? ': ' + parts.join(', ') : ''}`;
  } else what = String(val(sh, r, 'C'));
  const l = {
    id: 'L' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
    seq: Date.now(),
    f: {
      B: today(), C: sh.name, D: ref, E: what,
      F: sh.kind === 'area' ? val(sh, r, 'G') : '', G: sh.kind === 'area' ? val(sh, r, 'H') : '',
      H: photoRefText(sh.name, r), I: '', J: S.settings.raisedWith || '', K: '', L: 'Open', M: ''
    }
  };
  S.log.push(l);
  await dbPut('log', l); await bumpChanges(); flashSaved(true);
  go('/log/' + l.id);
}
function logList() {
  const sh = logSheet();
  setTitle(sh ? sh.name : 'Discrepancy Log');
  const o = otherStats();
  const m = main(`<div class="card">${S.log.length} logged · ${o.openLog} not closed · Est. cost S$ ${o.cost.toLocaleString()}</div>
    ${S.log.length ? '' : '<p class="muted">No discrepancies yet. Open any item and tap “+ Add discrepancy”.</p>'}
    ${S.log.map(l => `<button class="item ${l.f.L === 'Closed' ? 'OK' : 'Discrepancy'}" data-log="${l.id}">
      <div class="result"><b>${esc(logNo(l))} · ${esc(l.f.D || '')}</b><span class="pill ${l.f.L === 'Closed' ? 'OK' : 'Discrepancy'}">${esc(l.f.L || 'Open')}</span></div>
      <div>${esc(l.f.E || '')}</div><div class="sub">${esc(l.f.C || '')} · ${esc(l.f.B || '')}${typeof l.f.I === 'number' ? ' · S$ ' + l.f.I.toLocaleString() : ''}</div></button>`).join('')}
    <button class="btn" id="addb">+ Add a discrepancy not linked to an item</button>`);
  m.querySelectorAll('[data-log]').forEach(b => b.onclick = () => go('/log/' + b.dataset.log));
  $('#addb').onclick = async () => {
    const l = { id: 'L' + Date.now().toString(36), seq: Date.now(), f: { B: today(), C: '', D: '', E: '', F: '', G: '', H: '', I: '', J: S.settings.raisedWith || '', K: '', L: 'Open', M: '' } };
    S.log.push(l); await dbPut('log', l); await bumpChanges(); go('/log/' + l.id);
  };
}
function logItem(id) {
  const l = S.log.find(x => x.id === id);
  if (!l) return logList();
  const sh = logSheet();
  const H = (c, d) => esc((sh && sh.header[c]) || d);
  setTitle(logNo(l));
  const statuses = (sh && sh.dv.L) || ['Open', 'Closed'];
  const fld = (c, d, type) => {
    const v = l.f[c] == null ? '' : l.f[c];
    if (type === 'textarea') return `<label class="l">${H(c, d)}</label><textarea data-lc="${c}">${esc(v)}</textarea>`;
    return `<label class="l">${H(c, d)}</label><input data-lc="${c}" ${type === 'number' ? 'inputmode="decimal" data-num="1"' : ''} type="${type === 'date' ? 'date' : 'text'}" value="${esc(v)}">`;
  };
  const m = main(`<div class="card"><b>${esc(logNo(l))}</b> · ${esc(l.f.C || '')} ${esc(l.f.D || '')}</div>
    ${fld('B', 'Date found', 'date')}
    ${fld('E', 'What is wrong', 'textarea')}
    <div class="row"><div>${fld('F', 'Qty per spec', 'number')}</div><div>${fld('G', 'Qty found', 'number')}</div></div>
    ${fld('H', 'Photo ref')}
    ${fld('I', 'Est. cost to make good (S$)', 'number')}
    ${fld('J', 'Raised with')}
    ${fld('K', 'Date raised', 'date')}
    <label class="l">${H('L', 'Status')}</label>
    <div class="grid2">${statuses.map(s => `<button class="cond ${l.f.L === s ? 'on' : ''}" data-ls="${esc(s)}">${esc(s)}</button>`).join('')}</div>
    ${fld('M', 'Remarks', 'textarea')}
    ${l.f.D ? `<button class="btn" id="toItem" style="margin-top:12px">Open item ${esc(l.f.D)}</button>` : ''}
    ${!l.f.C ? fld('C', 'Sheet') + fld('D', 'Item ref') : ''}
    <button class="btn red" id="dellog" style="margin-top:16px">Delete this log entry</button>`);
  const save = async () => { await dbPut('log', l); await bumpChanges(); flashSaved(true); };
  m.querySelectorAll('[data-lc]').forEach(el => {
    const h = async () => {
      let v = el.value;
      if (el.dataset.num) { const n = num(v); if (n === null) { el.style.borderColor = 'var(--bad)'; toast('Please enter a number'); return; } el.style.borderColor = ''; v = n; }
      if (l.f[el.dataset.lc] === v) return;
      l.f[el.dataset.lc] = v; await save();
      if (el.dataset.lc === 'J' && v) { S.settings.raisedWith = v; await saveSettings(); }
    };
    el.addEventListener('input', debounce(h, 500)); el.addEventListener('blur', h); el.addEventListener('change', h);
  });
  m.querySelectorAll('[data-ls]').forEach(b => b.onclick = async () => {
    l.f.L = b.dataset.ls;
    if (/^raised/i.test(l.f.L) && !l.f.K) l.f.K = today();
    await save(); if (location.hash.slice(1) === '/log/' + id) logItem(id);
  });
  const ti = $('#toItem'); if (ti) ti.onclick = () => {
    const s2 = sheetBy(l.f.C); if (!s2) return;
    const r = rowsOf(s2).find(x => val(s2, x, 'A') === l.f.D); if (r) go(`/i/${sheetIndex(s2)}/${r}`);
  };
  $('#dellog').onclick = async () => {
    if (!(await ask('Delete this log entry? Log numbers after it move up by one.', 'Delete', true))) return;
    S.log = S.log.filter(x => x !== l); await dbDel('log', l.id); await bumpChanges(); go('/log');
  };
}

/* ---------------- summary ---------------- */
function summary() {
  setTitle('Summary');
  const areas = S.model.sheets.filter(s => s.kind === 'area');
  const t = { items: 0, notChecked: 0, incomplete: 0, ok: 0, disc: 0 };
  const rows = areas.map(sh => {
    const s = areaStats(sh);
    for (const k in t) t[k] += s[k];
    return `<tr data-go="/s/${sheetIndex(sh)}"><td>${esc(sh.name)}</td><td>${s.items}</td><td>${s.notChecked}</td><td>${s.incomplete}</td><td>${s.ok}</td><td class="${s.disc ? 'redtxt' : ''}">${s.disc}</td><td>${pctTxt(s.pct)}</td></tr>`;
  }).join('');
  const o = otherStats();
  const m = main(`<p class="muted">Updates as you enter. Tap a row to open that area.</p>
    <div style="overflow-x:auto"><table class="sum"><thead><tr><th>Area</th><th>Items</th><th>Not checked</th><th>Incom&shy;plete</th><th>OK</th><th>Discre&shy;pancy</th><th>% checked</th></tr></thead>
    <tbody>${rows}<tr class="tot"><td>Total</td><td>${t.items}</td><td>${t.notChecked}</td><td>${t.incomplete}</td><td>${t.ok}</td><td>${t.disc}</td><td>${pctTxt(t.items ? (t.items - t.notChecked) / t.items : 0)}</td></tr></tbody></table></div>
    <h3>Meters, documents and log</h3>
    <div class="card"><dl class="kv">
      <dt>Meter readings taken</dt><dd>${o.readings} of ${o.meters}</dd>
      <dt>Documents received</dt><dd>${o.received} of ${o.docs}</dd>
      <dt>Documents to chase</dt><dd>${o.chase}</dd>
      <dt>Discrepancies not closed</dt><dd>${o.openLog}</dd>
      <dt>Cost to make good</dt><dd>S$ ${o.cost.toLocaleString()}</dd>
      <dt>Photos on phone</dt><dd>${S.photos.size}</dd>
    </dl></div>`);
  m.querySelectorAll('[data-go]').forEach(b => b.onclick = () => go(b.dataset.go));
}

/* ---------------- export to Excel ---------------- */
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
function excelSerial(y, mo, d, h = 0, mi = 0) { return (Date.UTC(y, mo, d, h, mi) - Date.UTC(1899, 11, 30)) / 86400000; }
function parseLocalDate(s) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}))?/);
  if (!m) return null;
  return { y: +m[1], mo: +m[2] - 1, d: +m[3], h: m[4] ? +m[4] : null, mi: m[5] ? +m[5] : 0 };
}
function dateText(p) {
  return `${String(p.d).padStart(2, '0')}-${MONTHS[p.mo]}-${p.y}${p.h !== null ? ` ${String(p.h).padStart(2, '0')}:${String(p.mi).padStart(2, '0')}` : ''}`;
}
function readDateStyles(stylesXml) {
  const doc = parseXml(stylesXml);
  const custom = {};
  for (const n of els(doc, 'numFmt')) custom[n.getAttribute('numFmtId')] = n.getAttribute('formatCode');
  const isDate = (id) => {
    id = +id;
    if ((id >= 14 && id <= 22) || (id >= 45 && id <= 47)) return true;
    const code = custom[id];
    if (!code) return false;
    const c = code.replace(/"[^"]*"|\[[^\]]*\]|\\./g, '');
    return /[dmyhs]/i.test(c) && !/^general$/i.test(c);
  };
  const xfs = els(doc, 'cellXfs')[0];
  const set = new Set();
  if (xfs) Array.from(xfs.children).forEach((xf, i) => { if (isDate(xf.getAttribute('numFmtId'))) set.add(String(i)); });
  return set;
}
class SheetWriter {
  constructor(doc, dateStyles) {
    this.doc = doc; this.dateStyles = dateStyles;
    this.sheetData = els(doc, 'sheetData')[0];
    this.rowMap = new Map(els(this.sheetData, 'row').map(r => [parseInt(r.getAttribute('r'), 10), r]));
  }
  row(n) {
    let r = this.rowMap.get(n);
    if (r) return r;
    r = this.doc.createElementNS(NS, 'row'); r.setAttribute('r', n);
    const after = Array.from(this.rowMap.keys()).filter(k => k > n).sort((a, b) => a - b)[0];
    this.sheetData.insertBefore(r, after ? this.rowMap.get(after) : null);
    this.rowMap.set(n, r); return r;
  }
  cell(ref) {
    const r = this.row(rowOf(ref));
    const cells = Array.from(r.children).filter(c => c.localName === 'c');
    let c = cells.find(x => x.getAttribute('r') === ref);
    if (c) return c;
    c = this.doc.createElementNS(NS, 'c'); c.setAttribute('r', ref);
    const cn = colNum(colOf(ref));
    const after = cells.find(x => colNum(colOf(x.getAttribute('r'))) > cn);
    r.insertBefore(c, after || null);
    return c;
  }
  set(ref, value, opts = {}) {
    const c = this.cell(ref);
    const f = Array.from(c.children).find(x => x.localName === 'f');
    while (c.firstChild) c.removeChild(c.firstChild);
    if (f) c.appendChild(f);
    if (opts.date && !blank(value)) {
      const p = parseLocalDate(value);
      if (p) {
        if (this.dateStyles.has(c.getAttribute('s') || '0')) value = excelSerial(p.y, p.mo, p.d, p.h || 0, p.mi);
        else value = dateText(p);
      }
    }
    if (blank(value)) {
      if (f) { c.setAttribute('t', 'str'); c.appendChild(this.doc.createElementNS(NS, 'v')); } else c.removeAttribute('t');
      return;
    }
    if (typeof value === 'number') {
      c.removeAttribute('t');
      const v = this.doc.createElementNS(NS, 'v'); v.textContent = String(value); c.appendChild(v);
      return;
    }
    const sv = String(value);
    if (f) {
      c.setAttribute('t', 'str');
      const v = this.doc.createElementNS(NS, 'v'); v.textContent = sv; c.appendChild(v);
    } else {
      c.setAttribute('t', 'inlineStr');
      const is = this.doc.createElementNS(NS, 'is'); const t = this.doc.createElementNS(NS, 't');
      if (/^\s|\s$|\n/.test(sv)) t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
      t.textContent = sv; is.appendChild(t); c.appendChild(is);
    }
  }
  cloneRow(fromN, toN) {
    const src = this.rowMap.get(fromN); if (!src) return;
    const r = src.cloneNode(true); r.setAttribute('r', toN);
    for (const c of Array.from(r.children)) {
      if (c.localName !== 'c') continue;
      c.setAttribute('r', colOf(c.getAttribute('r')) + toN);
      while (c.firstChild) c.removeChild(c.firstChild); c.removeAttribute('t');
    }
    const after = Array.from(this.rowMap.keys()).filter(k => k > toN).sort((a, b) => a - b)[0];
    this.sheetData.insertBefore(r, after ? this.rowMap.get(after) : null);
    this.rowMap.set(toN, r);
  }
  xml() {
    let s = new XMLSerializer().serializeToString(this.doc);
    if (!s.startsWith('<?xml')) s = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + s;
    return s;
  }
}
/* ---------------- photos inside the Excel report ---------------- */
const THUMB_H = 76, THUMB_MAXW = 110, THUMB_GAP = 4, THUMB_MAX_PER_ROW = 6, EMU = 9525;
async function makeThumb(name) {
  const rec = await dbGet('photos', name);
  if (!rec || !rec.blob) return null;
  const img = await loadImg(rec.blob);
  const ratio = img.naturalWidth / img.naturalHeight || 1.33;
  let h = THUMB_H, w = Math.round(h * ratio);
  if (w > THUMB_MAXW) { w = THUMB_MAXW; h = Math.round(w / ratio); }
  const cv = document.createElement('canvas'); cv.width = w * 2; cv.height = h * 2;
  cv.getContext('2d').drawImage(img, 0, 0, cv.width, cv.height);
  const blob = await new Promise(res => cv.toBlob(res, 'image/jpeg', 0.75));
  return blob ? { w, h, data: await blob.arrayBuffer() } : null;
}
function xmlAttr(v) { return String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function insertBeforeTail(xml, tag) {
  // drawing must come after pageSetup/headerFooter etc. and before legacyDrawing, tableParts, extLst
  const m = xml.match(/<(legacyDrawing|legacyDrawingHF|drawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)[\s>\/]/);
  return m ? xml.slice(0, m.index) + tag + xml.slice(m.index) : xml.replace('</worksheet>', tag + '</worksheet>');
}
async function addPhotosToSheets(zip) {
  const sheets = S.model.sheets.filter(s => ['area', 'meters', 'docs', 'new'].includes(s.kind));
  let ct = await zip.file('[Content_Types].xml').async('string');
  let drawN = 1, imgN = 1, any = false;
  for (const sh of sheets) {
    const byRow = new Map();
    for (const p of S.photos.values()) if (p.sheet === sh.name) { if (!byRow.has(p.row)) byRow.set(p.row, []); byRow.get(p.row).push(p); }
    const rows = Array.from(byRow.keys()).filter(r => rowsOf(sh).includes(r)).sort((a, b) => a - b);
    if (!rows.length) continue;
    let xml = await zip.file(sh.path).async('string');
    if (/<drawing\s/.test(xml)) continue; // sheet already has pictures of its own: leave it alone
    // the new column goes just right of the last used column
    const used = Object.keys(sh.rawHeader || sh.header).concat(Object.values(sh.map || {}));
    const colIdx = Math.max(...used.map(colNum)) + 1; // 1-based
    const col = letter(colIdx);
    const doc = parseXml(xml);
    const w = new SheetWriter(doc, new Set());
    if (sh.headerRow) {
      w.set(col + sh.headerRow, 'Photos (click to enlarge)');
      const prev = w.cell(letter(colIdx - 1) + sh.headerRow).getAttribute('s');
      if (prev) w.cell(col + sh.headerRow).setAttribute('s', prev);
    }
    let pics = '', relsX = '', relId = 1, picId = 2, maxW = 0;
    for (const r of rows) {
      const list = byRow.get(r).sort((a, b) => a.n - b.n).slice(0, THUMB_MAX_PER_ROW);
      let x = THUMB_GAP, rowH = 0;
      for (const p of list) {
        const t = await makeThumb(p.name);
        if (!t) continue;
        const media = `image_app${imgN++}.jpeg`;
        zip.file('xl/media/' + media, t.data);
        const rImg = 'rId' + relId++, rLink = 'rId' + relId++;
        relsX += `<Relationship Id="${rImg}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${media}"/>`;
        relsX += `<Relationship Id="${rLink}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="photos/${xmlAttr(encodeURI(p.name))}" TargetMode="External"/>`;
        const cx = t.w * EMU, cy = t.h * EMU, id = picId++;
        pics += `<xdr:oneCellAnchor><xdr:from><xdr:col>${colIdx - 1}</xdr:col><xdr:colOff>${x * EMU}</xdr:colOff><xdr:row>${r - 1}</xdr:row><xdr:rowOff>${THUMB_GAP * EMU}</xdr:rowOff></xdr:from><xdr:ext cx="${cx}" cy="${cy}"/>`
          + `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="${xmlAttr(p.name)}" descr="${xmlAttr(p.name)}"><a:hlinkClick r:id="${rLink}" tooltip="Open ${xmlAttr(p.name)}"/></xdr:cNvPr><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>`
          + `<xdr:blipFill><a:blip r:embed="${rImg}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>`
          + `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`;
        x += t.w + THUMB_GAP; rowH = Math.max(rowH, t.h);
      }
      maxW = Math.max(maxW, x);
      const re = w.row(r);
      const needPt = Math.ceil((rowH + THUMB_GAP * 2) * 0.75);
      const cur = parseFloat(re.getAttribute('ht') || '0');
      if (cur < needPt) { re.setAttribute('ht', needPt); re.setAttribute('customHeight', '1'); }
    }
    if (!pics) continue;
    any = true;
    // column width (characters ≈ pixels / 7)
    let cols = els(doc, 'cols')[0];
    if (!cols) { cols = doc.createElementNS(NS, 'cols'); doc.documentElement.insertBefore(cols, els(doc, 'sheetData')[0]); }
    const c = doc.createElementNS(NS, 'col');
    c.setAttribute('min', colIdx); c.setAttribute('max', colIdx); c.setAttribute('width', Math.max(14, Math.ceil(maxW / 7) + 1)); c.setAttribute('customWidth', '1');
    cols.appendChild(c);
    while (zip.file(`xl/drawings/drawing${drawN}.xml`)) drawN++;
    const dPath = `xl/drawings/drawing${drawN}.xml`;
    zip.file(dPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${NS_R}">${pics}</xdr:wsDr>`);
    zip.file(`xl/drawings/_rels/drawing${drawN}.xml.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relsX}</Relationships>`);
    ct = ct.replace('</Types>', `<Override PartName="/${dPath}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>`);
    // link the drawing from the sheet
    const relPath = sh.path.replace(/([^/]+)$/, '_rels/$1.rels');
    let srels = zip.file(relPath) ? await zip.file(relPath).async('string') : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
    let rid = 1; while (srels.includes(`Id="rIdPh${rid}"`)) rid++;
    srels = srels.replace('</Relationships>', `<Relationship Id="rIdPh${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${drawN}.xml"/></Relationships>`);
    zip.file(relPath, srels);
    let out = w.xml();
    if (!/xmlns:r=/.test(out.slice(0, out.indexOf('>', out.indexOf('<worksheet')) + 1))) out = out.replace('<worksheet', `<worksheet xmlns:r="${NS_R}"`);
    out = insertBeforeTail(out, `<drawing r:id="rIdPh${rid}"/>`);
    zip.file(sh.path, out);
    drawN++;
  }
  if (any) {
    if (!/Extension="jpeg"/i.test(ct)) ct = ct.replace('</Types>', '<Default Extension="jpeg" ContentType="image/jpeg"/></Types>');
    zip.file('[Content_Types].xml', ct);
  }
}

async function buildXlsx() {
  const buf = await dbGet('meta', 'master');
  if (!buf) throw new Error('The master Excel file is missing. Load it again in Settings.');
  const zip = await JSZip.loadAsync(buf);
  const dateStyles = readDateStyles(await zip.file('xl/styles.xml').async('string'));
  let logLast = null;
  for (const sh of S.model.sheets) {
    if (!['area', 'meters', 'docs', 'new', 'log'].includes(sh.kind)) continue;
    const w = new SheetWriter(parseXml(await zip.file(sh.path).async('string')), dateStyles);
    const M = sh.map || {};
    const ws = (col, r, v, opts) => { if (M[col]) w.set(M[col] + r, v, opts); };
    const put = (r, col, opts) => ws(col, r, val(sh, r, col), opts);
    for (const [c, label] of Object.entries(sh.addCols || {})) if (sh.headerRow) w.set(M[c] + sh.headerRow, label);
    if (sh.kind === 'area') {
      for (const r of sh.items.concat(sh.spares, extraRows(sh))) {
        const used = isUsed(sh, r);
        if (used) ['A', 'B', 'C', 'D', 'G'].forEach(c => put(r, c));
        if (sh.items.includes(r) || used) {
          put(r, 'H'); put(r, 'J'); put(r, 'M');
          ws('L', r, photoRefText(sh.name, r));
        }
        if (sh.items.includes(r) || used || !(sh.addCols || {}).K) { ws('I', r, variance(sh, r)); ws('K', r, areaResult(sh, r)); }
      }
    } else if (sh.kind === 'meters') {
      for (const r of rowsOf(sh)) {
        if (isUsed(sh, r)) ['A', 'B', 'C', 'D'].forEach(c => put(r, c));
        ['E', 'F', 'G', 'H'].forEach(c => put(r, c)); put(r, 'I', { date: true });
        ws('J', r, photoRefText(sh.name, r));
      }
    } else if (sh.kind === 'docs') {
      for (const r of rowsOf(sh)) {
        if (isUsed(sh, r)) ['A', 'B', 'C'].forEach(c => put(r, c));
        put(r, 'G'); put(r, 'H', { date: true }); put(r, 'I'); put(r, 'J');
      }
    } else if (sh.kind === 'new') {
      for (const r of rowsOf(sh)) { if (isUsed(sh, r)) ['A', 'B', 'C'].forEach(c => put(r, c)); put(r, 'G'); put(r, 'H'); }
    } else if (sh.kind === 'log') {
      const rows = sh.items.slice();
      let last = rows[rows.length - 1] || sh.headerRow;
      S.log.forEach((l, i) => {
        let r = rows[i];
        if (r === undefined) { r = ++last; if (rows.length) w.cloneRow(rows[rows.length - 1], r); ws('A', r, 'D-' + String(i + 1).padStart(3, '0')); logLast = r; }
        for (const c of ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M']) ws(c, r, l.f[c], { date: c === 'B' || c === 'K' });
      });
      if (logLast) { const dim = els(w.doc, 'dimension')[0]; if (dim) dim.setAttribute('ref', dim.getAttribute('ref').replace(/\d+$/, logLast)); }
    }
    zip.file(sh.path, w.xml());
  }
  // Summary: refresh cached values so phone previews show current numbers (Excel recalculates on open)
  const sum = S.model.sheets.find(s => s.kind === 'summary');
  if (sum) {
    let xml = await zip.file(sum.path).async('string');
    const ls = logSheet();
    if (logLast && ls) xml = xml.replace(new RegExp(`('${ls.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}'!\\$?[A-Z]+\\$?\\d+:\\$?[A-Z]+\\$?)(\\d+)`, 'g'), (m0, a, b) => +b === ls.items[ls.items.length - 1] ? a + logLast : m0);
    const w = new SheetWriter(parseXml(xml), dateStyles);
    const t = { items: 0, notChecked: 0, incomplete: 0, ok: 0, disc: 0 };
    const o = otherStats();
    for (const [rn, cells] of Object.entries(sum.rows)) {
      const a = String(cells.A || ''); const r = +rn;
      const ash = S.model.sheets.find(s => s.kind === 'area' && s.name === a);
      const setRow = (s, pct) => { ['B', 'C', 'D', 'E', 'F'].forEach((c, i) => w.set(c + r, [s.items, s.notChecked, s.incomplete, s.ok, s.disc][i])); w.set('G' + r, pct); w.set('H' + r, 0); w.set('I' + r, 0); };
      if (ash) { const s = areaStats(ash); for (const k in t) t[k] += s[k]; setRow(s, s.pct); }
      else if (a === 'Total') setRow(t, t.items ? (t.items - t.notChecked) / t.items : 0);
      else if (/^Meter readings/i.test(a)) { w.set('B' + r, o.readings); w.set('C' + r, o.meters); }
      else if (/^Documents received/i.test(a)) { w.set('B' + r, o.received); w.set('C' + r, o.docs); }
      else if (/^Documents still/i.test(a)) w.set('B' + r, o.chase);
      else if (/^Discrepancies in log/i.test(a)) w.set('B' + r, o.openLog);
      else if (/^Cost to make good/i.test(a)) w.set('B' + r, o.cost);
    }
    zip.file(sum.path, w.xml());
  }
  if (!logSheet() && S.log.length) await addLogSheet(zip);
  // make sure Excel recalculates everything on open
  const wbx = await zip.file('xl/workbook.xml').async('string');
  if (!/fullCalcOnLoad/.test(wbx)) {
    zip.file('xl/workbook.xml', /<calcPr/.test(wbx) ? wbx.replace(/<calcPr/, '<calcPr fullCalcOnLoad="1"') : wbx.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>'));
  }
  if (S.photos.size) await addPhotosToSheets(zip);
  if (zip.file('xl/calcChain.xml')) zip.remove('xl/calcChain.xml');
  for (const n of Object.keys(zip.files)) if (zip.files[n].dir) delete zip.files[n]; // folder entries are not needed in .xlsx
  return zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}
async function addLogSheet(zip) {
  const heads = ['Log no.', 'Date found', 'Sheet', 'Item ref', 'What is wrong', 'Qty per spec', 'Qty found', 'Photo ref', 'Est. cost to make good', 'Raised with', 'Date raised', 'Status', 'Remarks'];
  const cell = (ref, v) => typeof v === 'number' ? `<c r="${ref}"><v>${v}</v></c>` : `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
  const cols = 'ABCDEFGHIJKLM'.split('');
  let rows = `<row r="1">${heads.map((h, i) => cell(cols[i] + 1, h)).join('')}</row>`;
  S.log.forEach((l, i) => {
    const r = i + 2;
    const vals = ['D-' + String(i + 1).padStart(3, '0')].concat(cols.slice(1).map(c => {
      const v = l.f[c]; if (blank(v)) return '';
      if (c === 'B' || c === 'K') { const p = parseLocalDate(v); return p ? dateText(p) : v; }
      return v;
    }));
    rows += `<row r="${r}">${vals.map((v, j) => blank(v) ? '' : cell(cols[j] + r, v)).join('')}</row>`;
  });
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${NS}"><sheetData>${rows}</sheetData></worksheet>`;
  let n = 1; while (zip.file(`xl/worksheets/sheet${n}.xml`)) n++;
  const path = `xl/worksheets/sheet${n}.xml`;
  zip.file(path, xml);
  let rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
  let rid = 1; while (rels.includes(`Id="rId${rid}"`)) rid++;
  rels = rels.replace('</Relationships>', `<Relationship Id="rId${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${n}.xml"/></Relationships>`);
  zip.file('xl/_rels/workbook.xml.rels', rels);
  let wb = await zip.file('xl/workbook.xml').async('string');
  const ids = Array.from(wb.matchAll(/sheetId="(\d+)"/g)).map(m => +m[1]);
  let name = 'Discrepancy Log'; while (S.model.sheets.some(x => x.name === name)) name += ' (app)';
  wb = wb.replace('</sheets>', `<sheet xmlns:r="${NS_R}" name="${esc(name)}" sheetId="${Math.max(0, ...ids) + 1}" r:id="rId${rid}"/></sheets>`);
  zip.file('xl/workbook.xml', wb);
  let ct = await zip.file('[Content_Types].xml').async('string');
  ct = ct.replace('</Types>', `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`);
  zip.file('[Content_Types].xml', ct);
}
function stamp() { const d = new Date(), p = n => String(n).padStart(2, '0'); return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}`; }
function baseName() { return (S.model.fileName || 'Checklist.xlsx').replace(/\.xlsx$/i, ''); }

async function buildBackupParts(includeXlsx) {
  const entries = Array.from(S.entries.values());
  const backup = { app: 'takeover-checklist', version: APP_VERSION, exportedAt: new Date().toISOString(), fileName: S.model.fileName, entries, log: S.log, settings: { uncheckedOnly: S.settings.uncheckedOnly }, photos: Array.from(S.photos.values()) };
  const names = Array.from(S.photos.keys()).sort();
  const parts = [];
  let zip = new JSZip(), size = 0;
  zip.file('backup.json', JSON.stringify(backup));
  zip.file('master/' + (S.model.fileName || 'master.xlsx'), await dbGet('meta', 'master'));
  if (includeXlsx) zip.file(`${baseName()}_${stamp()}.xlsx`, includeXlsx);
  for (const n of names) {
    const rec = await dbGet('photos', n);
    if (!rec || !rec.blob) continue;
    if (size + rec.blob.size > PART_LIMIT && size > 0) { parts.push(zip); zip = new JSZip(); size = 0; }
    zip.file('photos/' + n, rec.blob, { compression: 'STORE' });
    size += rec.blob.size;
  }
  parts.push(zip);
  const out = [];
  for (let i = 0; i < parts.length; i++) {
    const blob = await parts[i].generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/zip' });
    out.push({ name: `${baseName()}_backup+photos_${stamp()}${parts.length > 1 ? `_part${i + 1}of${parts.length}` : ''}.zip`, blob, backup: true });
  }
  return out;
}
function saveBlob(name, blob) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 60000);
}
async function shareBlob(name, blob) {
  const file = new File([blob], name, { type: blob.type });
  if (navigator.canShare && navigator.canShare({ files: [file] })) { await navigator.share({ files: [file], title: name }); return true; }
  return false;
}
function fmtSize(b) { return b > 1048576 ? (b / 1048576).toFixed(1) + ' MB' : Math.round(b / 1024) + ' KB'; }

function exportScreen() {
  setTitle('Export / Backup');
  let photoBytes = 0; for (const p of S.photos.values()) photoBytes += p.size || 0;
  const m = main(`${S.conflicts ? `<a class="banner bad" style="display:block;color:inherit" href="#/merge">${S.conflicts} item(s) still differ between phones. This phone's answers are used unless you choose.</a>` : ''}${backupBanner()}
    <div class="card"><p><b>What you get</b></p>
    <ol><li><b>Excel report</b>: the master checklist with your entries filled in, same layout. Initials and signature columns are left blank.</li>
    <li><b>Backup + photos (.zip)</b>: all photos named by item ref (e.g. SO-001-1.jpg), a copy of the Excel report, and a backup file that can restore everything on any phone.</li></ol>
    <p>The Excel shows a small photo beside each item. <b>To open a photo full size by clicking it:</b> on a computer, right-click the backup zip, choose <b>Extract All</b>, then open the Excel inside the extracted folder (next to the <b>photos</b> folder).</p>
    <p class="muted">${S.photos.size} photos (${fmtSize(photoBytes)}). Large photo sets are split into parts of about 120 MB.</p></div>
    <button class="btn primary" id="go">Prepare report and backup</button>
    <div id="files"></div>
    <div class="card"><p><b>After saving</b>, send or copy the files off the phone (email, WhatsApp to yourself, Google Drive, or a USB cable) when you have signal. Phone storage can be cleared.</p>
    <p class="muted">Android: files go to <b>Downloads</b>. iPhone: tap <b>Share / Save</b> and choose <b>Save to Files</b>.</p></div>`);
  $('#go').onclick = async () => {
    const b = $('#go'); b.disabled = true; b.textContent = 'Preparing… please wait';
    try {
      const xlsx = await buildXlsx();
      const files = [{ name: `${baseName()}_${stamp()}.xlsx`, blob: xlsx }];
      files.push(...await buildBackupParts(xlsx));
      const saved = new Set();
      const fc = $('#files');
      fc.innerHTML = `<h3>Ready. Save each file:</h3>` + files.map((f, i) => `<div class="card"><b>${esc(f.name)}</b><div class="muted">${fmtSize(f.blob.size)}</div>
        <div class="row" style="margin-top:8px"><button class="btn primary small" data-save="${i}">Save to phone</button>${navigator.canShare ? `<button class="btn small" data-share="${i}">Share / Save</button>` : ''}</div></div>`).join('');
      const markDone = async (i) => {
        saved.add(i);
        if (files.filter(f => f.backup).every(f => saved.has(files.indexOf(f)))) {
          S.settings.lastBackup = Date.now(); S.settings.changes = 0; await saveSettings();
          toast('Backup recorded. Now copy the files off the phone.');
        }
      };
      fc.querySelectorAll('[data-save]').forEach(x => x.onclick = () => { const f = files[+x.dataset.save]; saveBlob(f.name, f.blob); markDone(+x.dataset.save); x.textContent = 'Saved ✓ (tap to save again)'; });
      fc.querySelectorAll('[data-share]').forEach(x => x.onclick = async () => {
        const f = files[+x.dataset.share];
        try { if (await shareBlob(f.name, f.blob)) markDone(+x.dataset.share); else saveBlob(f.name, f.blob); } catch (e) { if (e.name !== 'AbortError') toast('Share failed: ' + e.message); }
      });
      b.textContent = 'Prepare again'; b.disabled = false;
    } catch (e) { b.disabled = false; b.textContent = 'Prepare report and backup'; toast('Export failed: ' + e.message, 6000); console.error(e); }
  };
}

/* ---------------- restore ---------------- */
async function restoreBackup() {
  const files = await pickFile('.zip,application/zip', true);
  if (!files.length) return;
  toast('Reading backup…');
  try {
    const { backup, master, photos } = await readBackupFiles(files);
    if (!backup || !master) throw new Error('No backup file found. Pick the backup zip (part 1 if it was split).');
    const intoNew = !!S.model;
    if (!(await ask(`Restore this backup of ${esc(backup.fileName || 'a checklist')} from ${esc(backup.exportedAt.slice(0, 16).replace('T', ' '))}? ${intoNew ? 'It is added as a separate checklist; your other checklists are not touched.' : ''} (${photos.length} photos found in the selected file${files.length > 1 ? 's' : ''}.)`, 'Restore'))) return;
    const model = await parseMaster(master);
    if (intoNew) { const p = newProject(); await switchProject(p.id); }
    model.fileName = backup.fileName;
    await dbClear('entries'); await dbClear('log'); await dbClear('photos');
    await dbPut('meta', master, 'master'); await dbPut('meta', model, 'model');
    for (const e of backup.entries) await dbPut('entries', e);
    for (const l of backup.log) await dbPut('log', l);
    const pmeta = new Map((backup.photos || []).map(p => [p.name, p]));
    for (const [name, zf] of photos) {
      const blob = new Blob([await zf.async('arraybuffer')], { type: 'image/jpeg' });
      const meta = pmeta.get(name) || { name, ref: name.replace(/-\d+\.jpg$/, ''), n: parseInt((name.match(/-(\d+)\.jpg$/) || [0, 1])[1], 10) };
      await dbPut('photos', Object.assign({}, meta, { blob, size: blob.size }));
    }
    S.settings.changes = 0; S.settings.lastBackup = Date.parse(backup.exportedAt) || Date.now();
    Object.assign(S.settings, backup.settings || {}); await saveSettings();
    await loadState();
    const missing = (backup.photos || []).filter(p => !S.photos.has(p.name)).length;
    toast(missing ? `Restored. ${missing} photos are in other parts: restore again and pick all parts.` : 'Restored.', 5000);
    go('/'); render();
  } catch (e) { toast('Restore failed: ' + e.message, 6000); }
}

/* ---------------- combine another phone's backup ---------------- */
async function readBackupFiles(files) {
  let backup = null, master = null; const photos = [];
  for (const f of files) {
    const z = await JSZip.loadAsync(f);
    const bj = z.file('backup.json');
    if (bj) backup = JSON.parse(await bj.async('string'));
    const mf = Object.keys(z.files).find(n => n.startsWith('master/') && n.toLowerCase().endsWith('.xlsx'));
    if (mf) master = await z.file(mf).async('arraybuffer');
    for (const n of Object.keys(z.files)) if (n.startsWith('photos/') && !z.files[n].dir) photos.push([n.slice(7), z.file(n)]);
  }
  return { backup, master, photos };
}
function sameLayout(a, b) {
  const sig = (m) => m.sheets.filter(s => ['area', 'meters', 'docs', 'new', 'log'].includes(s.kind)).map(s => s.name + ':' + s.items.length).join('|');
  return sig(a) === sig(b);
}
const fieldEq = (a, b) => String(a == null ? '' : a).trim() === String(b == null ? '' : b).trim();
async function getConflicts() { return (await dbGet('meta', 'conflicts')) || []; }
async function setConflicts(list) { await dbPut('meta', list, 'conflicts'); S.conflicts = list.length; }

async function mergeBackup() {
  if (!S.model) { toast('Open or load the checklist first, then combine.'); return; }
  const files = await pickFile('.zip,application/zip', true);
  if (!files.length) return;
  toast('Reading the other phone\'s backup…');
  try {
    const { backup, master, photos } = await readBackupFiles(files);
    if (!backup || !master) throw new Error('No backup file found. Pick the other phone\'s backup zip (all parts if it was split).');
    const theirModel = await parseMaster(master);
    if (!sameLayout(theirModel, S.model)) throw new Error(`That backup is for a different checklist (${backup.fileName || 'unknown file'}). Open the matching checklist first.`);
    if (!(await ask(`Combine the backup from ${esc(backup.exportedAt.slice(0, 16).replace('T', ' '))} into “${esc(projectTitle(regCurrent(), S.model))}”?<br><br>Nothing on this phone is overwritten. Where the two phones differ, you choose.`, 'Combine'))) return;

    // 1. items the other phone added in spare rows: keep them apart from ours
    const rowMap = new Map(); const reserved = new Set(); const refMap = new Map(); let skippedAdded = 0;
    const freeRow = (sh) => {
      let r = sh.spares.find(x => !isUsed(sh, x) && !reserved.has(key(sh.name, x)));
      if (!r && sh.growable) { r = Math.max(sh.maxRow, ...extraRows(sh), ...Array.from(reserved).filter(k => k.startsWith(sh.name + '!')).map(k => +k.split('!').pop())) + 1; }
      return r;
    };
    for (const e of backup.entries) {
      if (!e.f || !e.f._added) continue;
      const sh = sheetBy(e.sheet); if (!sh) continue;
      const same = rowsOf(sh).find(r => isUsed(sh, r) && (fieldEq(val(sh, r, 'A'), e.f.A) || fieldEq(val(sh, r, '_origRef'), e.f.A)) && fieldEq(val(sh, r, 'C'), e.f.C));
      if (same && !fieldEq(val(sh, same, 'A'), e.f.A)) { refMap.set(sh.name + '|' + e.f.A, val(sh, same, 'A')); e.f = Object.assign({}, e.f, { A: val(sh, same, 'A') }); }
      if (same) { rowMap.set(e.k, same); continue; }
      const mine = S.entries.get(key(sh.name, e.row));
      if (!(mine && mine.f && mine.f._added) && !reserved.has(e.k)) { rowMap.set(e.k, e.row); reserved.add(e.k); continue; }
      const r = freeRow(sh);
      if (!r) { skippedAdded++; rowMap.set(e.k, null); continue; }
      rowMap.set(e.k, r); reserved.add(key(sh.name, r));
      // both phones may have given their extra item the same ref: give this one the next free ref
      const refs = new Set(rowsOf(sh).map(x => String(val(sh, x, 'A'))));
      for (const ee of backup.entries) if (ee.sheet === sh.name && ee.f && ee.f.A && ee !== e) refs.add(String(ee.f.A));
      if (e.f.A && refs.has(String(e.f.A))) {
        const parts = String(e.f.A).match(/^(.*?)(\d+)$/);
        let nr = String(e.f.A) + '-B';
        if (parts) { let n = +parts[2]; do { n++; nr = parts[1] + String(n).padStart(parts[2].length, '0'); } while (refs.has(nr)); }
        refMap.set(sh.name + '|' + e.f.A, nr);
        e.f = Object.assign({}, e.f, { A: nr, _origRef: e.f.A });
      }
    }

    // 2. answers: fill gaps, list differences
    let filled = 0; const newConf = [];
    for (const e of backup.entries) {
      const sh = sheetBy(e.sheet); if (!sh || !e.f) continue;
      const row = rowMap.has(e.k) ? rowMap.get(e.k) : e.row;
      if (row == null) continue;
      const k = key(sh.name, row);
      const mine = S.entries.get(k) || { k, sheet: sh.name, row, f: {} };
      const theirs = {}; let changed = false;
      for (const [col, inc] of Object.entries(e.f)) {
        if (col.startsWith('_')) { if (!(col in mine.f)) { mine.f[col] = inc; changed = true; } continue; }
        if (blank(inc)) continue;
        const has = col in mine.f && !blank(mine.f[col]);
        if (!has) { mine.f[col] = inc; changed = true; filled++; }
        else if (!fieldEq(mine.f[col], inc)) theirs[col] = inc;
      }
      if (changed) { mine.updated = Date.now(); S.entries.set(k, mine); await dbPut('entries', mine); }
      if (Object.keys(theirs).length) newConf.push({ sheet: sh.name, row, theirs, at: Date.now() });
    }

    // 3. photos: keep all; rename the other phone's photo if the name is taken by a different photo
    const meta = new Map((backup.photos || []).map(p => [p.name, p]));
    const nameMap = {}; let addedPhotos = 0;
    for (const [name, zf] of photos) {
      const m0 = meta.get(name) || { name, ref: name.replace(/-\d+\.jpg$/i, ''), n: parseInt((name.match(/-(\d+)\.jpg$/i) || [0, 1])[1], 10) };
      const ref = refMap.get(m0.sheet + '|' + m0.ref) || m0.ref;
      const dup = Array.from(S.photos.values()).find(p => p.ref === ref && p.size === m0.size && p.created === m0.created);
      if (dup) { nameMap[name] = dup.name; continue; } // this photo is already here
      const pk = m0.sheet ? m0.sheet + '!' + m0.row : null;
      const row = pk && rowMap.has(pk) ? rowMap.get(pk) : m0.row;
      if (pk && row == null) continue;
      let newName = ref === m0.ref ? name : `${ref}-${m0.n}.jpg`, n = m0.n;
      if (S.photos.has(newName)) {
        const used = Array.from(S.photos.values()).filter(p => p.ref === ref).map(p => p.n);
        n = Math.max(0, ...used) + 1; newName = `${ref}-${n}.jpg`;
      }
      const blob = new Blob([await zf.async('arraybuffer')], { type: 'image/jpeg' });
      const rec = { name: newName, ref, sheet: m0.sheet, row, n, size: blob.size, created: m0.created || Date.now(), from: 'other phone', blob };
      await dbPut('photos', rec); delete rec.blob; S.photos.set(newName, rec);
      nameMap[name] = newName; addedPhotos++;
    }

    // 4. discrepancy log: add the other phone's entries after ours, skip ones already here
    let addedLog = 0; let seq = Math.max(Date.now(), ...S.log.map(l => l.seq + 1));
    for (const l of (backup.log || []).slice().sort((a, b) => a.seq - b.seq)) {
      if (S.log.some(x => x.id === l.id)) continue;
      const c = JSON.parse(JSON.stringify(l));
      if (refMap.has(c.f.C + '|' + c.f.D)) c.f.D = refMap.get(c.f.C + '|' + c.f.D);
      if (c.f.H) c.f.H = String(c.f.H).split(/\s*,\s*/).map(n => nameMap[n] || n).join(', ');
      c.seq = seq++; c.from = 'other phone';
      S.log.push(c); await dbPut('log', c); addedLog++;
    }

    const all = (await getConflicts()).filter(c => !newConf.some(n => n.sheet === c.sheet && n.row === c.row)).concat(newConf);
    await setConflicts(all);
    await bumpChanges();
    const dupHint = addedLog ? ' Check the Discrepancy Log in case both phones logged the same problem.' : '';
    modal(`<h3>Combined</h3><ul>
      <li>${filled} answer${filled === 1 ? '' : 's'} filled in from the other phone</li>
      <li>${addedPhotos} photo${addedPhotos === 1 ? '' : 's'} added</li>
      <li>${addedLog} discrepancy log entr${addedLog === 1 ? 'y' : 'ies'} added.${dupHint}</li>
      ${skippedAdded ? `<li class="redtxt">${skippedAdded} extra item(s) not added: no spare rows left</li>` : ''}
      <li><b>${newConf.length} item${newConf.length === 1 ? '' : 's'} where the phones differ</b>${newConf.length ? ': choose the right answer on the next screen.' : '.'}</li></ul>
      <button class="btn primary" data-x>${newConf.length ? 'Choose answers' : 'OK'}</button>`, (mm, close) => {
      $('[data-x]', mm).onclick = () => { close(); go(all.length ? '/merge' : '/'); render(); };
    });
  } catch (e) { toast('Combine failed: ' + e.message, 7000); console.error(e); }
}

function showVal(sh, col, v) {
  if (blank(v)) return '<i class="muted">blank</i>';
  if (col === 'I' && sh.kind === 'meters' || col === 'H' && sh.kind === 'docs') { const p = parseLocalDate(v); if (p) return esc(dateText(p)); }
  return esc(v);
}
async function mergeScreen() {
  setTitle('Choose answers');
  const list = (await getConflicts()).filter(c => sheetBy(c.sheet));
  if (!list.length) { main(`<div class="banner info">Nothing left to choose. All answers are combined.</div><a class="btn primary" href="#/">Home</a>`); return; }
  const card = (c, i) => {
    const sh = sheetBy(c.sheet);
    const rows = Object.entries(c.theirs).map(([col, v]) => `<tr><td>${fieldLabel(sh, col, col)}</td><td>${showVal(sh, col, val(sh, c.row, col))}</td><td>${showVal(sh, col, v)}</td></tr>`).join('');
    return `<div class="card"><div class="result"><span>${esc(val(sh, c.row, 'A'))}</span><span class="muted">${esc(sh.name)}</span></div>
      <div style="font-weight:700;margin:4px 0 8px">${esc(val(sh, c.row, 'C'))}</div>
      <table class="sum"><thead><tr><th></th><th>This phone</th><th>Other phone</th></tr></thead><tbody>${rows}</tbody></table>
      <div class="row" style="margin-top:10px"><button class="btn small" data-keep="${i}">Keep this phone</button><button class="btn primary small" data-use="${i}">Use other phone</button></div></div>`;
  };
  const m = main(`<div class="banner warn">${list.length} item${list.length === 1 ? '' : 's'} where the two phones gave different answers. Choose the right one for each. Until you choose, this phone's answer is used.</div>
    ${list.map(card).join('')}
    <button class="btn" id="keepAll">Keep this phone for all</button>
    <button class="btn" id="useAll">Use other phone for all</button>`);
  const resolve = async (idxs, useTheirs) => {
    const cur = await getConflicts();
    for (const i of idxs) {
      const c = list[i];
      if (useTheirs) { const sh = sheetBy(c.sheet); for (const [col, v] of Object.entries(c.theirs)) await setVal(sh, c.row, col, v); }
    }
    const gone = idxs.map(i => list[i]);
    await setConflicts(cur.filter(c => !gone.some(g => g.sheet === c.sheet && g.row === c.row)));
    mergeScreen();
  };
  m.querySelectorAll('[data-keep]').forEach(b => b.onclick = () => resolve([+b.dataset.keep], false));
  m.querySelectorAll('[data-use]').forEach(b => b.onclick = () => resolve([+b.dataset.use], true));
  $('#keepAll').onclick = async () => { if (await ask('Keep this phone\'s answer for every item listed?', 'Keep all')) resolve(list.map((_, i) => i), false); };
  $('#useAll').onclick = async () => { if (await ask('Use the other phone\'s answer for every item listed?', 'Use all')) resolve(list.map((_, i) => i), true); };
}

/* ---------------- settings and help ---------------- */
async function settings() {
  setTitle('Settings and storage');
  let est = '', persisted = false;
  try { if (navigator.storage && navigator.storage.estimate) { const e = await navigator.storage.estimate(); est = `${fmtSize(e.usage || 0)} used of about ${fmtSize(e.quota || 0)} available to this app`; } } catch (e) { /* ignore */ }
  try { if (navigator.storage && navigator.storage.persisted) persisted = await navigator.storage.persisted(); } catch (e) { /* ignore */ }
  const m = main(`<div class="card"><p><b>Storage:</b> ${esc(est || 'unknown')}</p>
    <p><b>Protected from automatic clean-up:</b> ${persisted ? 'Yes' : 'No'}</p>
    ${persisted ? '' : '<button class="btn" id="persist">Ask the phone to keep this data</button><p class="muted">Installing the app on the home screen helps. Even so, make a backup after each walk.</p>'}
    <p><b>Master file:</b> ${esc(S.model ? S.model.fileName : 'not loaded')}</p></div>
    <a class="btn" href="#/projects">Switch or add a checklist</a>
    <button class="btn" id="imp">${S.model ? 'Update to a new version of this checklist (Excel)' : 'Load master checklist (Excel)'}</button>
    <div id="undoBox"></div>
    <button class="btn" id="rest">Restore from a backup</button>
    <button class="btn redfill" id="wipe" ${S.model ? '' : 'disabled'}>Delete this checklist from the phone</button>
    <p class="muted">App version ${APP_VERSION}. Nothing is sent over the internet. The app only downloads its own files once, so it can open with no signal.</p>`);
  const p = $('#persist'); if (p) p.onclick = async () => { const ok = navigator.storage && navigator.storage.persist ? await navigator.storage.persist() : false; toast(ok ? 'Done: the phone will keep this data.' : 'The phone said no. Install the app on the home screen, then try again.', 4000); settings(); };
  $('#imp').onclick = () => importMaster(false);
  $('#rest').onclick = restoreBackup;
  dbGet('meta', 'undo').then(u => { if (u && $('#undoBox')) { $('#undoBox').innerHTML = `<button class="btn" id="undo">Go back to the earlier checklist file</button>`; $('#undo').onclick = undoMigration; } });
  $('#wipe').onclick = () => modal(`<p style="font-size:19px;font-weight:600">This deletes every entry and photo of “${esc(projectTitle(regCurrent(), S.model))}” from this phone. Other checklists are not touched. Make a backup first.</p><p>Type DELETE to confirm:</p><input id="conf" autocomplete="off"><div style="height:10px"></div><button class="btn redfill" id="ok">Delete everything</button><button class="btn" id="no">Cancel</button>`, (mm, close) => {
    $('#no', mm).onclick = close;
    $('#ok', mm).onclick = async () => {
      if ($('#conf', mm).value.trim().toUpperCase() !== 'DELETE') { toast('Type DELETE to confirm'); return; }
      const cur = regCurrent();
      await removeProject(cur.id);
      const rest = regList();
      await switchProject((rest.find(p => p.id !== cur.id) || rest[0]).id);
      close(); go('/'); render();
    };
  });
  void m;
}
async function projects() {
  setTitle('Checklists');
  const list = regList(); const cur = regCurrent();
  const infos = await Promise.all(list.map(p => p.db === cur.db ? Promise.resolve({ loaded: !!S.model, fileName: S.model && S.model.fileName, entries: S.entries.size }) : peekModel(p)));
  const shown = list.map((p, i) => [p, infos[i]]).filter(([p, inf]) => inf.loaded || p.db === cur.db);
  const m = main(`<p class="muted">Each checklist keeps its own entries, photos and backups. Tap one to open it.</p>
    ${shown.map(([p, inf]) => `<button class="areabtn" data-p="${esc(p.id)}" style="${p.db === cur.db ? 'border:3px solid var(--brand)' : ''}">${esc(p.title || (inf.fileName ? inf.fileName.replace(/\.xlsx$/i, '') : 'Empty checklist'))}
      <small>${p.db === cur.db ? 'Open now · ' : ''}${inf.loaded ? `${inf.entries || 0} items with entries` : 'No master file loaded yet'}</small></button>`).join('')}
    <button class="btn primary" id="addp">+ Add another checklist (load Excel)</button>
    ${S.model ? '<button class="btn" id="ren">Rename the open checklist</button>' : ''}
    <p class="muted">Tip: back up each checklist separately from its own Export / Backup screen.</p>`);
  m.querySelectorAll('[data-p]').forEach(b => b.onclick = async () => { await switchProject(b.dataset.p); go('/'); render(); });
  $('#addp').onclick = () => importMaster(true);
  const ren = $('#ren'); if (ren) ren.onclick = () => modal(`<label class="l">Name for this checklist</label><input id="nm" value="${esc(projectTitle(cur, S.model))}"><div style="height:10px"></div><button class="btn primary" id="ok">Save</button><button class="btn" id="no">Cancel</button>`, (mm, close) => {
    $('#no', mm).onclick = close;
    $('#ok', mm).onclick = () => { const l = regList(); const p = l.find(x => x.db === cur.db); if (p) { p.title = $('#nm', mm).value.trim(); regSave(l); } close(); projects(); };
  });
}
function help() {
  setTitle('Help');
  const g = S.model && S.model.sheets.find(s => s.kind === 'guide');
  const guide = g ? Object.keys(g.rows).sort((a, b) => a - b).map(r => g.rows[r]).map(c => c.B ? `<p>${esc(c.B)}</p>` : '').join('') : '';
  main(`<div class="card"><h3>Using the app</h3><ol>
    <li>Pick an area, then tap an item.</li>
    <li>Enter the <b>actual qty</b> (or tap “Found = spec”), then tap a <b>condition</b>. Result and variance work out by themselves, same as the Excel.</li>
    <li>Tap <b>📷 Take photo</b>. Photos are named by item ref: SO-001-1, SO-001-2…</li>
    <li>Tap <b>+ Add discrepancy</b> to log a problem. Date, ref, quantities and photo refs fill in for you.</li>
    <li>Use <b>Next ▶</b> at the bottom to move through the list with one thumb.</li>
    <li>Everything saves as you go. “Saved ✓” shows at the top.</li>
    <li>At the end of each walk tap <b>Export / Backup</b> and save the files.</li></ol></div>
    <div class="card"><h3>Several phones on one checklist</h3><ol>
    <li>Each person loads the same master Excel and records their part.</li>
    <li>Each person taps <b>Export / Backup</b> and sends the backup zip to one person.</li>
    <li>That person opens the same checklist and taps <b>Combine another phone's backup</b> on the home screen.</li>
    <li>Blanks are filled from the other phone. Quantities are never added together. Where both phones answered differently, you choose which is right.</li>
    <li>All photos are kept. A photo with the same name gets the next number (e.g. SO-001-3).</li></ol></div>
    <div class="card"><h3>Several projects</h3><ol>
    <li>Tap <b>Switch / add</b> at the top of the home screen.</li>
    <li>Tap <b>+ Add another checklist</b> and pick that project's Excel file. Each checklist keeps its own entries, photos and backups.</li>
    <li>The Excel needs a header row with an <b>Item</b> or <b>Description</b> column. Columns such as Ref, Area, Qty, Actual qty found, Condition, Result, Photo ref and Remarks are found by their names. If the file has no columns for actual qty, condition, result, photo ref or remarks, the export adds them on the right.</li></ol></div>
    <div class="card"><h3>Test with no signal before the real walk</h3><ol>
    <li>With signal, open the app link once and load the master Excel.</li>
    <li>Install it: Android Chrome menu ⋮ then <b>Add to Home screen / Install app</b>. iPhone Safari: Share button then <b>Add to Home Screen</b>.</li>
    <li>Close the browser. Turn on <b>flight mode</b> (also turn off Wi-Fi).</li>
    <li>Open the app from the home-screen icon. It should open normally.</li>
    <li>Fill in 3 items, take 2 photos, add 1 discrepancy, and a meter reading.</li>
    <li>Swipe the app away fully, then open it again. Your entries and photos should still be there.</li>
    <li>Tap <b>Export / Backup</b>, save both files, and open the Excel on the phone to check it.</li>
    <li>Turn flight mode off and send the files to yourself to check on a computer.</li>
    <li>When done, use Settings, Delete all data (or keep the test entries and clear them by hand).</li></ol></div>
    ${guide ? `<div class="card"><h3>From the checklist Guide sheet</h3>${guide}</div>` : ''}`);
}

route(/^\/s\/(\d+)$/, sheetList);
route(/^\/i\/(\d+)\/(\d+)$/, itemScreen);
route(/^\/search\/(.*)$/, searchAll);
route(/^\/log$/, logList);
route(/^\/log\/(.+)$/, logItem);
route(/^\/summary$/, summary);
route(/^\/export$/, exportScreen);
route(/^\/settings$/, settings);
route(/^\/help$/, help);
route(/^\/projects$/, projects);
route(/^\/merge$/, mergeScreen);

/* ---------------- start ---------------- */
$('#backBtn').onclick = () => {
  const h = location.hash.slice(1);
  const m = h.match(/^\/i\/(\d+)\//);
  if (m) return go('/s/' + m[1]);
  if (/^\/log\/.+/.test(h)) return history.length > 1 ? history.back() : go('/log');
  if (/^\/s\//.test(h) || h === '/log' || h === '/summary' || h === '/export') return go('/');
  history.length > 1 ? history.back() : go('/');
};
$('#homeBtn').onclick = () => go('/');
window.addEventListener('hashchange', render);
window.addEventListener('error', e => toast('Error: ' + e.message, 5000));
window.addEventListener('unhandledrejection', e => toast('Error: ' + (e.reason && e.reason.message || e.reason), 5000));
(async () => {
  try { await initRegistry(); await loadState(); } catch (e) { main(`<div class="banner bad">This browser cannot store data (${esc(e.message)}). Do not use private browsing mode.</div>`); return; }
  render();
  if ('serviceWorker' in navigator && location.protocol !== 'file:') {
    const hadController = !!navigator.serviceWorker.controller;
    let reloaded = false;
    navigator.serviceWorker.addEventListener('controllerchange', () => { // a new app version was installed: load it once
      if (hadController && !reloaded) { reloaded = true; location.reload(); }
    });
    try { const reg = await navigator.serviceWorker.register('sw.js'); reg.update && reg.update().catch(() => {}); } catch (e) { console.warn('SW', e); }
  }
})();
