// Reading and writing plan files, with no library: .xlsx and .csv in, .xlsx out. Headers match the web edition's template,
// so a file saved here opens there and the other way round. Exports from other tools go through the same column guesser.
import { formatDeps, isPoint, newPlan, normHealth, normType, parseDeps, toISO } from './plan.js';

const dec = new TextDecoder(), text = v => (v == null ? '' : String(v).trim());

// ── zip and xlsx reading ───────────────────────────────────────────────────────────────────────────────────
async function unzip(buf) {
  const view = new DataView(buf), bytes = new Uint8Array(buf), files = {};
  let e = bytes.length - 22;
  while (e >= 0 && view.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new Error('This is not an Excel workbook (.xlsx). Older .xls files need saving as .xlsx first.');
  let p = view.getUint32(e + 16, true);
  for (let i = 0, n = view.getUint16(e + 10, true); i < n; i++) {
    const method = view.getUint16(p + 10, true), size = view.getUint32(p + 20, true), nl = view.getUint16(p + 28, true), at = view.getUint32(p + 42, true);
    const name = dec.decode(bytes.slice(p + 46, p + 46 + nl)), from = at + 30 + view.getUint16(at + 26, true) + view.getUint16(at + 28, true), raw = bytes.slice(from, from + size);
    if (/\.(xml|rels)$/.test(name)) files[name] = dec.decode(method ? await new Response(new Response(raw).body.pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer() : raw);
    p += 46 + nl + view.getUint16(p + 30, true) + view.getUint16(p + 32, true);
  }
  return files;
}
// A small XML reader, so this works the same in the pane and in Node tests: tags, attributes and text only.
const unesc = s => s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi, (m, h, d, n) => (h ? String.fromCodePoint(parseInt(h, 16)) : d ? String.fromCodePoint(+d) : { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[n] ?? m));
const attr = (a, k) => { const m = new RegExp(`(?:^|\\s)${k}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(a); return m ? unesc(m[1] ?? m[2]) : null; };
function* tags(xml, name) {
  const re = new RegExp(`<(?:\\w+:)?${name}(\\s[^>]*?)?(?:/>|>([\\s\\S]*?)</(?:\\w+:)?${name}>)`, 'g');
  for (let m; (m = re.exec(xml));) yield { a: m[1] || '', body: m[2] || '' };
}
const runs = body => [...tags(body.replace(/<(?:\w+:)?rPh[\s>][\s\S]*?<\/(?:\w+:)?rPh>/g, ''), 't')].map(t => unesc(t.body)).join('');
const colIndex = ref => [...ref.match(/^[A-Z]+/)[0]].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;

export async function readXlsx(buf) {
  const files = await unzip(buf);
  if (!files['xl/workbook.xml']) throw new Error('This file is a zip, but not an Excel workbook.');
  const shared = files['xl/sharedStrings.xml'] ? [...tags(files['xl/sharedStrings.xml'], 'si')].map(s => runs(s.body)) : [];
  const base = /date1904\s*=\s*"(1|true)"/.test(files['xl/workbook.xml']) ? 1462 : 0;
  const rels = Object.fromEntries([...tags(files['xl/_rels/workbook.xml.rels'], 'Relationship')].map(r => [attr(r.a, 'Id'), attr(r.a, 'Target').replace(/^\/+/, '').replace(/^(?!xl\/)/, 'xl/')]));
  return [...tags(files['xl/workbook.xml'], 'sheet')].filter(s => attr(s.a, 'state') !== 'veryHidden').map(s => {
    const xml = files[rels[attr(s.a, 'r:id') || attr(s.a, '\\w+:id')]] || '', rows = [], levels = [];
    for (const r of tags(xml, 'row')) {
      const row = []; let next = 0;
      for (const c of tags(r.body, 'c')) {
        const t = attr(c.a, 't'), v = [...tags(c.body, 'v')][0], ref = attr(c.a, 'r'), i = ref ? colIndex(ref) : next;
        next = i + 1;
        row[i] = t === 's' ? shared[+v?.body] : t === 'inlineStr' ? runs(c.body) : t === 'b' ? v?.body === '1' : t === 'str' ? unesc(v?.body || '') : t === 'e' || !v ? undefined : +v.body;
      }
      rows.push(row); levels.push(+(attr(r.a, 'outlineLevel') || 0));
    }
    return { name: attr(s.a, 'name'), rows, levels, base };
  }).filter(s => s.rows.length);
}
export function readCsv(src) {
  let s = src.replace(/^﻿/, '');
  let sep = /^sep=(.)\r?\n/i.exec(s);
  if (sep) { s = s.slice(sep[0].length); sep = sep[1]; } else { const h = s.split(/\r?\n/, 1)[0]; sep = [',', ';', '\t'].sort((a, b) => h.split(b).length - h.split(a).length)[0]; }
  const rows = [[]]; let cell = '', q = false;
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if (q) { if (c === '"') { if (s[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += c; }
    else if (c === '"' && !cell) q = true;
    else if (c === sep) { rows[rows.length - 1].push(cell); cell = ''; }
    else if (c === '\n' || c === '\r') { if (c === '\r' && s[i + 1] === '\n') i++; rows[rows.length - 1].push(cell); cell = ''; rows.push([]); }
    else cell += c;
  }
  rows[rows.length - 1].push(cell);
  return [{ name: 'CSV', rows: rows.filter(r => r.some(v => v.trim())), levels: [], base: 0 }];
}
export async function readFile(file) {
  const buf = await file.arrayBuffer(), b = new Uint8Array(buf, 0, Math.min(4, buf.byteLength));
  if (b[0] === 0x50 && b[1] === 0x4b) return readXlsx(buf);
  if (b[0] === 0xd0 && b[1] === 0xcf) throw new Error('This is an older .xls file or a protected workbook. Save it as a plain .xlsx and try again.');
  return readCsv(b[0] === 0xff && b[1] === 0xfe ? new TextDecoder('utf-16le').decode(buf) : dec.decode(buf));
}

// ── columns to plan fields ─────────────────────────────────────────────────────────────────────────────────
// Names are matched whole, ignoring case, in this order. The template's own headers come first.
export const MAP_FIELDS = [
  ['title', 'Title', ['milestone/task title', 'task name', 'name', 'task', 'title', 'summary', 'item', 'activity', 'subject']],
  ['end', 'End date', ['end date', 'due date', 'finish', 'finish date', 'due', 'end', 'target date', 'deadline', 'timeline - end']],
  ['start', 'Start date', ['start date', 'start', 'begin', 'begin date', 'planned start', 'timeline - start']],
  ['lane', 'Swimlane', ['swimlane', 'bucket name', 'bucket', 'workstream', 'phase', 'section/column', 'section', 'group', 'list', 'list name', 'category', 'team', 'project', 'epic link', 'parent', 'project name']],
  ['sub', 'Sub-swimlane', ['sub-swimlane', 'sub swimlane']],
  ['pct', '% done', ['% complete', 'percent complete', 'progress', '% done', 'completion']],
  ['owner', 'Owner', ['owner', 'assigned to', 'assignee', 'assignees', 'person', 'assign', 'resource names', 'responsible']],
  ['type', 'Type', ['item type', 'type', 'issue type']],
  ['reported', 'Reported health', ['health', 'rag', 'rag status', 'project health']],
  ['status', 'Status (for % done)', ['status', 'state', 'status category', 'completed at']],
  ['deps', 'Depends on', ['depends on', 'predecessors', 'dependencies', 'blocked by', 'blocked by (dependencies)']],
  ['id', 'Row ID', ['row id', 'task id', 'id', 'unique id', 'issue key', 'key', 'custom id']],
  ['baseStart', 'Baseline start', ['baseline start', 'baseline start date']],
  ['baseEnd', 'Baseline end', ['baseline end', 'baseline finish', 'baseline end date', 'baseline finish date']],
  ['shown', 'Shown', ['shown']], ['color', 'Color', ['color category']], ['shape', 'Milestone shape', ['milestone shape']]
];
export function readTable(sheet) {
  // The header is the first of the top 10 rows with at least two text cells and a title-like name in it
  const known = new Set(MAP_FIELDS.flatMap(f => f[2])), score = r => r.filter(v => typeof v === 'string' && known.has(v.trim().toLowerCase())).length;
  const top = sheet.rows.slice(0, 10).map(score), best = Math.max(...top), hi = best > 0 ? top.indexOf(best) : 0;
  const cols = [...(sheet.rows[hi] || [])].map((v, i) => ({ i, name: text(v) })).filter(c => c.name);
  const rows = sheet.rows.slice(hi + 1).map((r, i) => ({ r, n: i + 1, level: sheet.levels[hi + 1 + i] || 0 })).filter(x => x.r.some(v => text(v)));
  const map = {};
  MAP_FIELDS.forEach(([f, , names]) => { const c = names.map(n => cols.find(c => c.name.toLowerCase() === n && !Object.values(map).includes(c.i))).find(Boolean); if (c) map[f] = c.i; });
  if (map.lane == null && rows.some(x => x.level > 0)) map.lane = 'outline';
  return { name: sheet.name, cols, rows, map, base: sheet.base };
}
// A workbook usually has one plan sheet: the template's own name first, else the sheet whose columns match best
export function bestSheet(sheets) {
  const t = sheets.map(s => ({ s, t: readTable(s) })), score = x => (x.s.name === 'TimelineExcel' ? 100 : 0) + (x.t.map.title != null ? 4 : 0) + (x.t.map.end != null ? 4 : 0) + Object.keys(x.t.map).length;
  return t.sort((a, b) => score(b) - score(a))[0]?.s;
}
const DONE = /^(done|complete|completed|closed|resolved|finished|shipped)$/i, STUCK = /^(blocked|off track|stuck)$/i, DROPPED = /^(cancell?ed|duplicate|won'?t do|abandoned)$/i;
const email = t => (/^[^@\s]+@[^@\s]+$/.test(t) ? t.split('@')[0].replace(/[._]+/g, ' ').replace(/\b\w/g, c => c.toUpperCase()) : t);

export function toPlan(table, map, { title = '', skipDone = false } = {}) {
  const get = (x, f) => (typeof map[f] === 'number' ? x.r[map[f]] : undefined), notes = [], date = v => toISO(typeof v === 'number' ? v + table.base : v);
  const pctRaw = table.rows.map(x => parseFloat(get(x, 'pct'))).filter(v => !isNaN(v)), fraction = pctRaw.some(v => v > 0) && pctRaw.every(v => v <= 1);
  let noDate = 0, dropped = 0, badDate = 0, lane = '', sub = '';
  const rows = table.rows, parentAt = i => rows[i + 1]?.level > rows[i].level, oneRoot = rows.filter(x => x.level === 0).length === 1 && rows.length > 1 ? 1 : 0;
  const items = [];
  rows.forEach((x, i) => {
    const name = text(get(x, 'title'));
    if (map.lane === 'outline') {                  // Project and Smartsheet: indent levels become swimlanes
      if (parentAt(i)) { if (x.level === 0 && oneRoot) title = title || name; else if (x.level === oneRoot) { lane = name; sub = ''; } else if (x.level === oneRoot + 1) sub = name; return; }
      if (x.level <= oneRoot + 1) sub = '';
    }
    if (!name) return;
    const status = text(get(x, 'status')), sRaw = get(x, 'start'), eRaw = get(x, 'end');
    let start = date(sRaw), end = date(eRaw), pct = parseFloat(get(x, 'pct'));
    // Notion and monday.com put a range in one cell: "November 16, 2026 → February 26, 2027"
    const range = typeof eRaw === 'string' && eRaw.split(/\s*(?:→|\s[–-]\s|\sto\s)\s*/);
    if (range && range.length === 2 && toISO(range[0]) && toISO(range[1])) { start = toISO(range[0]); end = toISO(range[1]); }
    if ((text(eRaw) && !end) || (text(sRaw) && !start)) badDate++;
    if (DROPPED.test(status)) { dropped++; return; }
    pct = isNaN(pct) ? (DONE.test(status) || (status && toISO(status)) ? 100 : 0) : fraction ? pct * 100 : pct;
    if (DONE.test(status)) pct = 100;
    if (skipDone && pct >= 100) return;
    if (!end && !start) noDate++;
    const type = normType(get(x, 'type')), rep = normHealth(text(get(x, 'reported')));
    const raw = { id: text(get(x, 'id')) || String(x.n), title: name, lane: map.lane === 'outline' ? lane || title || 'General' : email(text(get(x, 'lane')).split(/[,;]/)[0]) || 'General', sub: map.lane === 'outline' ? sub : text(get(x, 'sub')),
      start, end: end || start, type: type || (end && start && start !== end ? 'Task' : ''), pct, owner: text(get(x, 'owner')).split(/[;,]/).map(s => email(s.trim())).filter(Boolean).join(', '),
      reported: rep || (STUCK.test(status) ? 'Off Track' : ''), deps: text(get(x, 'deps')), baseStart: date(get(x, 'baseStart')), baseEnd: date(get(x, 'baseEnd')), shown: !/^(false|no|n|0|off|hide|hidden)$/i.test(text(get(x, 'shown')) || 'yes') };
    const col = text(get(x, 'color')), shape = text(get(x, 'shape')).toLowerCase();
    if (/^#[0-9a-f]{6}$/i.test(col)) raw.color = col.toLowerCase();
    if (shape) raw.shape = shape.startsWith('diamond') ? 'diamond' : shape === 'triangle-right' ? 'arrow' : shape.startsWith('triangle') ? 'triangle' : shape;
    items.push(raw);
  });
  // Links given as titles (Asana, Notion) become IDs; links to rows that are not items are dropped
  const ids = new Set(items.map(i => i.id)), byTitle = new Map(items.map(i => [i.title.toLowerCase(), i.id]));
  let lost = 0;
  items.forEach(i => {
    if (!i.deps) return;
    const { links, bad } = parseDeps(i.deps), good = links.filter(l => ids.has(l.id));
    if (good.length === links.length && !bad.length) return;
    const named = i.deps.split(/[,;\n]+/).map(s => byTitle.get(s.replace(/\(https?:.*?\)/g, '').trim().toLowerCase())).filter(Boolean);
    if (named.length) i.deps = named.join(', '); else { lost += links.length + bad.length - good.length; i.deps = formatDeps(good.map(l => l.id + (l.type === 'FS' && !l.lag ? '' : l.type + (l.lag < 0 ? l.lag : '+' + l.lag))).join(', ')); }
  });
  const s = (n, one, many) => `${n} ${n === 1 ? one : many}`;
  if (noDate) notes.push(`${s(noDate, 'item has', 'items have')} no date. Kept in the data, not drawn on the slide.`);
  if (badDate) notes.push(`${s(badDate, 'row has a date', 'rows have dates')} Lanetrace could not read.`);
  if (dropped) notes.push(`${s(dropped, 'cancelled item was', 'cancelled items were')} left out.`);
  if (lost) notes.push(`${s(lost, 'link was', 'links were')} dropped: the item it points to is not in the file.`);
  return { plan: newPlan({ title: title || 'New timeline', items }), notes, fields: Object.keys(map).filter(f => map[f] != null && map[f] !== '').flatMap(f => (f === 'status' ? ['pct'] : f === 'lane' && map.lane === 'outline' ? ['lane', 'sub'] : [f])), hasIds: typeof map.id === 'number' };
}

// Rows copied from Excel: with a header row the columns are matched by name, without one they are read in grid order
export function fromClipboard(src) {
  const rows = src.replace(/\r/g, '').replace(/\n$/, '').split('\n').map(l => l.split('\t')), t = readTable({ name: '', rows, levels: [], base: 0 });
  if (t.map.title != null && (t.map.end != null || t.map.start != null)) return toPlan(t, t.map).plan.items;
  return toPlan({ rows: rows.map((r, i) => ({ r, n: i + 1, level: 0 })), base: 0 }, { title: 0, lane: 1, start: 2, end: 3, pct: 4, owner: 5 }).plan.items;
}

// ── xlsx writing ───────────────────────────────────────────────────────────────────────────────────────────
const OUT = [['Row ID', 'id', 9], ['Swimlane', 'lane', 20], ['Sub-swimlane', 'sub', 18], ['Milestone/Task Title', 'title', 38], ['Start date', 'start', 12], ['End date', 'end', 12], ['% Complete', 'pct', 12], ['Owner', 'owner', 20],
  ['Depends on', 'deps', 14], ['Item Type', 'type', 12], ['Milestone Shape', 'shape', 16], ['Shown', 'shown', 9], ['Color Category', 'color', 15], ['Health', 'reported', 12], ['Baseline Start', 'baseStart', 14], ['Baseline End', 'baseEnd', 14]];
const x = s => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const crcTable = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
const crc = b => { let c = 0xffffffff; for (const v of b) c = crcTable[(c ^ v) & 255] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
function zip(files) {
  const enc = new TextEncoder(), parts = [], dir = []; let at = 0;
  Object.entries(files).forEach(([name, body]) => {
    const nb = enc.encode(name), data = enc.encode(body), h = new DataView(new ArrayBuffer(26)), c = crc(data);
    [[0, 20], [2, 0x800], [4, 0], [6, 0], [8, 0x21]].forEach(([o, v]) => h.setUint16(o, v, true));
    h.setUint32(10, c, true); h.setUint32(14, data.length, true); h.setUint32(18, data.length, true); h.setUint16(22, nb.length, true);
    const head = new Uint8Array(h.buffer), tail = new DataView(new ArrayBuffer(14)); tail.setUint32(10, at, true);
    parts.push(new Uint8Array([0x50, 0x4b, 3, 4]), head, nb, data);
    dir.push(new Uint8Array([0x50, 0x4b, 1, 2, 20, 0]), head, new Uint8Array(tail.buffer), nb);
    at += 30 + nb.length + data.length;
  });
  const size = dir.reduce((s, p) => s + p.length, 0), end = new DataView(new ArrayBuffer(22)), n = Object.keys(files).length;
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, n, true); end.setUint16(10, n, true); end.setUint32(12, size, true); end.setUint32(16, at, true);
  const all = [...parts, ...dir, new Uint8Array(end.buffer)], out = new Uint8Array(all.reduce((s, p) => s + p.length, 0)); let o = 0;
  all.forEach(p => { out.set(p, o); o += p.length; });
  return out;
}
export function writeXlsx(plan) {
  const L = i => String.fromCharCode(65 + i), str = (r, s, v) => `<c r="${r}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${x(v)}</t></is></c>`;
  const cell = (it, k, r) => {
    let v = it[k];
    if (k === 'shown') v = it.shown ? '' : 'No';
    if (k === 'start' && isPoint(it)) v = '';
    if (v == null || v === '') return '';
    if (['start', 'end', 'baseStart', 'baseEnd'].includes(k)) return `<c r="${r}" s="2"><v>${Date.parse(v) / 864e5 + 25569}</v></c>`;
    if (k === 'pct' || (k === 'id' && /^[1-9]\d{0,8}$/.test(v))) return `<c r="${r}"><v>${v}</v></c>`;
    return str(r, 0, v);
  };
  const rows = plan.items.map((it, n) => `<row r="${n + 2}">${OUT.map(([, k], i) => cell(it, k, L(i) + (n + 2))).join('')}</row>`).join('');
  const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
  return zip({
    '[Content_Types].xml': `${H}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${ct}worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${ct}styles+xml"/></Types>`,
    '_rels/.rels': `${H}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `${H}<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets><sheet name="TimelineExcel" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `${H}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`,
    'xl/styles.xml': `${H}<styleSheet xmlns="${ns}"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/></numFmts><fonts count="2"><font><sz val="10"/><name val="Segoe UI"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Segoe UI"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1A2540"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf fontId="0"/><xf fontId="1" fillId="2" applyFont="1" applyFill="1"/><xf fontId="0" numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>`,
    'xl/worksheets/sheet1.xml': `${H}<worksheet xmlns="${ns}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${OUT.map(([, , w], i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData><row r="1">${OUT.map(([h], i) => str(L(i) + '1', 1, h)).join('')}</row>${rows}</sheetData><autoFilter ref="A1:${L(OUT.length - 1)}${plan.items.length + 1}"/></worksheet>`
  });
}
