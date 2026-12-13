// The plan: dates, items, status rules. Plain functions, no page or Office access, so Node tests call them directly.
// The status, dependency and baseline rules match the Lanetrace web edition (honestHealth, scheduleStatus, depConflict).
// Dates are 'YYYY-MM-DD' strings in the plan and whole day numbers in arithmetic, so time zones never matter.

export const PLAN_VERSION = 2;
const DAY = 864e5;
export const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

export function dayNum(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || '');
  if (!m) return null;
  const d = new Date(Date.UTC(+m[1], m[2] - 1, +m[3]));
  return d.getUTCMonth() === m[2] - 1 && d.getUTCDate() === +m[3] ? d.getTime() / DAY : null;
}
export const isoDay = n => new Date(n * DAY).toISOString().slice(0, 10);
export const ymd = n => { const d = new Date(n * DAY); return { y: d.getUTCFullYear(), m: d.getUTCMonth(), d: d.getUTCDate(), wd: d.getUTCDay() }; };
export const dayOf = (y, m, d = 1) => Date.UTC(y, m, d) / DAY;
export function todayISO(now = new Date()) { return isoDay(dayOf(now.getFullYear(), now.getMonth(), now.getDate())); }

// Anything a person or a file may hold as a date: ISO, M/D/YYYY, 'Nov 16, 2026', '16 Nov 2026', an Excel serial. '' when unreadable.
export function toISO(v) {
  if (v == null || v === '') return '';
  if (typeof v === 'number') return v > 20000 && v < 80000 ? isoDay(Math.floor(v) - 25569) : '';
  const s = String(v).trim();
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ].*)?$/.exec(s);
  const make = (y, mo, d) => { const t = `${y}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}`; return dayNum(t) == null ? '' : t; };
  const year = y => (String(y).length === 2 ? 2000 + +y : +y);
  if (m) return make(m[1], m[2], m[3]);
  if ((m = /^(\d{1,2})\/(\d{1,2})\/(\d{4}|\d{2})(?:\s.*)?$/.exec(s))) return make(year(m[3]), m[1], m[2]);
  const mon = t => MONTHS.findIndex(x => x.toLowerCase() === t.slice(0, 3).toLowerCase()) + 1;
  if ((m = /^(?:[a-z]{3,9},?\s+)?([a-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})(?:\s.*)?$/i.exec(s)) && mon(m[1])) return make(m[3], mon(m[1]), m[2]);
  if ((m = /^(?:[a-z]{3,9},?\s+)?(\d{1,2})[\s-]([a-z]{3,9})\.?,?[\s-](\d{4}|\d{2})(?:\s.*)?$/i.exec(s)) && mon(m[2])) return make(year(m[3]), mon(m[2]), m[1]);
  return '';
}
export const DATE_FORMATS = { 'mon-d': 'Nov 16', 'd-mon': '16 Nov', 'm/d': '11/16', 'm/d/y': '11/16/26', 'mon-d-y': 'Nov 16, 2026' };
export function fmtDay(s, f = 'mon-d') {
  const n = typeof s === 'number' ? s : dayNum(s);
  if (n == null) return '';
  const { y, m, d } = ymd(n);
  return { 'mon-d': `${MONTHS[m]} ${d}`, 'd-mon': `${d} ${MONTHS[m]}`, 'm/d': `${m + 1}/${d}`, 'm/d/y': `${m + 1}/${d}/${String(y).slice(2)}`, 'mon-d-y': `${MONTHS[m]} ${d}, ${y}` }[f] || `${MONTHS[m]} ${d}`;
}
export function fmtDuration(a, b, working) {
  const s = dayNum(a), e = dayNum(b);
  if (s == null || e == null) return '';
  let n = e - s + 1;
  if (working) { n = 0; for (let i = s; i <= e; i++) { const w = ymd(i).wd; if (w && w < 6) n++; } }
  const week = working ? 5 : 7;
  return n >= week * 2 ? `${+(n / week).toFixed(1)} wks` : `${n} day${n === 1 ? '' : 's'}`;
}
const days = n => `${n} day${n === 1 ? '' : 's'}`;

// ── items ──────────────────────────────────────────────────────────────────────────────────────────────────
export const TYPES = ['Task', 'Phase', 'Milestone', 'Event', 'Decision'];
export const isPoint = it => it.type === 'Milestone' || it.type === 'Event' || it.type === 'Decision';
export const SHAPES = ['diamond', 'star', 'triangle', 'circle', 'flag', 'arrow'];
const TYPE_SHAPE = { Milestone: 'diamond', Event: 'arrow', Decision: 'star' };
export const shapeOf = it => (SHAPES.includes(it.shape) ? it.shape : TYPE_SHAPE[it.type] || 'diamond');
// A blank type is worked out the way the web edition does: no start, or one day, is a milestone; over 92 days is a phase.
export function inferType(start, end) {
  const s = dayNum(start), e = dayNum(end);
  if (s == null || s === e) return 'Milestone';
  return e - s > 92 ? 'Phase' : 'Task';
}
export function normType(v) { return TYPES.find(t => t.toLowerCase() === String(v || '').trim().toLowerCase()) || ''; }
export function normHealth(v) {
  const t = String(v ?? '').trim(), k = t.toLowerCase().replace(/[-_]/g, ' ');
  if (['on track', 'green'].includes(k)) return 'On Track';
  if (['at risk', 'amber', 'yellow'].includes(k)) return 'At Risk';
  if (['off track', 'red'].includes(k)) return 'Off Track';
  return t;
}

export const LOOK = {
  font: 'Segoe UI', shape: 'round', thick: 'regular', titlePos: 'inside', titleSize: 10,
  dates: true, dateFmt: 'mon-d', duration: false, working: false, pct: true, pctNum: true, owner: false,
  msSize: 'm', band: true, spacing: 'm', laneW: 'm',
  deps: true, depTypes: false, depColor: '#5f6368',
  from: '', to: '', topTier: 'auto', bottomTier: 'auto', fyStart: 1, today: true, elapsed: true,
  honest: true, base: true, slip: false, title: true, legend: true
};
export const PALETTE = ['#0f6cbd', '#038387', '#5c2e91', '#498205', '#c43e1c', '#bc4b09', '#1a2540', '#616161'];

export function newPlan(over = {}) {
  return normalize({ v: PLAN_VERSION, title: 'New timeline', subtitle: '', lanes: [], items: [], look: {}, baselineDate: '', source: null, ...over });
}
const str = v => (v == null ? '' : String(v));
// Makes any saved, imported or edited plan safe to draw: unique IDs, known types, every lane listed once with a colour.
export function normalize(p) {
  const seen = new Set();
  let next = Math.max(0, ...p.items.map(i => (/^\d+$/.test(i.id) ? +i.id : 0))) + 1;
  const items = p.items.map(i => {
    let id = str(i.id).trim();
    if (!id || seen.has(id)) id = String(next++);
    seen.add(id);
    const start = toISO(i.start), end = toISO(i.end);
    let type = normType(i.type) || inferType(start, end || start);
    const it = { ...i, id, type, title: str(i.title).trim() || 'Untitled', lane: str(i.lane).trim() || 'General', sub: str(i.sub).trim(),
      start, end: end || start, pct: Math.max(0, Math.min(100, Math.round(+i.pct || 0))), owner: str(i.owner).trim(),
      reported: normHealth(i.reported), deps: formatDeps(i.deps), baseStart: toISO(i.baseStart), baseEnd: toISO(i.baseEnd), shown: i.shown !== false };
    if (isPoint(it)) { it.start = ''; it.baseStart = ''; }
    else {
      if (it.start && it.end && dayNum(it.start) > dayNum(it.end)) [it.start, it.end] = [it.end, it.start];
      if (!it.start) it.start = it.end;
    }
    return it;
  });
  const lanes = [];
  const add = l => { if (!lanes.some(x => x.name === l.name)) lanes.push({ name: l.name, color: l.color || PALETTE.find(c => !lanes.some(x => x.color === c)) || PALETTE[lanes.length % PALETTE.length] }); };
  (p.lanes || []).forEach(l => add({ ...l, name: str(l.name).trim() || 'General' }));
  items.forEach(i => add({ name: i.lane }));
  return { ...p, v: PLAN_VERSION, title: str(p.title), subtitle: str(p.subtitle), items, lanes, look: { ...LOOK, ...p.look }, baselineDate: p.baselineDate || '' };
}
export const nextId = p => String(Math.max(0, ...p.items.map(i => (/^\d+$/.test(i.id) ? +i.id : 0))) + 1);
// Items that can be drawn: shown, with readable dates
export const drawable = p => p.items.filter(i => i.shown && dayNum(i.end) != null && (isPoint(i) || dayNum(i.start) != null));
export const undated = p => p.items.filter(i => dayNum(i.end) == null);

// ── links between items ────────────────────────────────────────────────────────────────────────────────────
const LINK_RE = /^([^\s+]+?)(?:\s*(FS|SS|FF|SF)(?:\s*([+-])\s*(\d+(?:\.\d+)?)\s*(e?d|e?days?|e?w|e?wks?|e?weeks?)?)?)?$/i;
export function parseDeps(v) {
  const links = [], bad = [], seen = new Set();
  const add = tok => {
    const m = tok.match(LINK_RE);
    if (!m) return false;
    const unit = (m[5] || 'd').toLowerCase().replace(/^e/, '');
    const n = m[4] ? Math.round(+m[4] * (unit[0] === 'w' ? 7 : 1)) : 0;
    if (!seen.has(m[1])) { seen.add(m[1]); links.push({ id: m[1], type: (m[2] || 'FS').toUpperCase(), lag: m[3] === '-' ? -n || 0 : n }); }
    return true;
  };
  str(v).split(/[,;]+/).map(s => s.trim()).filter(Boolean).forEach(piece => {
    if (add(piece)) return;
    const toks = piece.split(/\s+/);
    if (toks.length > 1 && toks.every(t => LINK_RE.test(t))) toks.forEach(add); else bad.push(piece);
  });
  return { links, bad };
}
export const formatDep = l => l.id + (l.type === 'FS' && !l.lag ? '' : l.type + (l.lag ? (l.lag > 0 ? '+' : '') + l.lag : ''));
export function formatDeps(v) { const { links, bad } = parseDeps(v); return [...links.map(formatDep), ...bad].join(', '); }
const span = i => ({ start: dayNum(isPoint(i) ? i.end : i.start), end: dayNum(i.end) });
// Days the successor starts (or ends) too early for the link; 0 when the link is kept. Same day is fine.
export function depShort(link, pred, succ) {
  const a = span(pred), b = span(succ);
  const from = link.type[0] === 'S' ? a.start : a.end, at = link.type[1] === 'S' ? b.start : b.end;
  return from == null || at == null ? 0 : Math.max(0, from + link.lag - at);
}

// ── status ─────────────────────────────────────────────────────────────────────────────────────────────────
// Same rule as the web edition: behind pace means more than 20 points under the share of time used.
export function scheduleStatus(it, today) {
  const t = dayNum(today), { start, end } = span(it);
  if (it.pct >= 100) return 'Complete';
  if (end == null || start == null) return '';
  if (end < t) return 'Overdue';
  if (isPoint(it) || start > t) return 'Upcoming';
  const expected = Math.round(Math.min(100, (t - start) / Math.max(1, end - start) * 100));
  return it.pct + 20 < expected ? 'Behind pace' : 'In progress';
}
const AUTO = { Overdue: 'Off Track', 'Behind pace': 'At Risk', Upcoming: 'On Track', 'In progress': 'On Track' };
const RANK = { 'On Track': 0, 'At Risk': 1, 'Off Track': 2 };
export const variance = it => { const a = dayNum(it.baseEnd), b = dayNum(it.end); return a == null || b == null ? null : b - a; };
// What the dates say next to what was reported. A slip past the baseline counts as a disagreement with "On Track" too:
// that is this add-in's addition to the web edition's rule.
export function health(it, today) {
  const status = scheduleStatus(it, today), dates = AUTO[status] || '', late = Math.max(0, variance(it) || 0), rep = it.reported;
  if (status === 'Complete') return { status, shown: 'Done', late, disagrees: false, why: '' };
  let shown = rep || dates, disagrees = false;
  if (rep in RANK && dates && RANK[dates] > RANK[rep]) { shown = dates; disagrees = true; }
  const reasons = [];
  if (status === 'Overdue') reasons.push(`${days(dayNum(today) - dayNum(it.end))} overdue`);
  if (status === 'Behind pace') reasons.push('behind pace');
  if (late) reasons.push(`${days(late)} late`);
  if (late && rep === 'On Track') { disagrees = true; if (shown === 'On Track') shown = 'At Risk'; }
  if (late && !rep && shown === 'On Track') shown = 'At Risk';
  return { status, shown, late, disagrees, why: reasons.join(' · ') };
}
// Who is pushed by a slip upstream. An item counts when a predecessor is late or pushed, and either its own dates have
// moved past its baseline, or the link no longer holds. days: how far it has moved, or still has to move (needs: true).
export function slipImpact(p) {
  const byId = new Map(p.items.map(i => [i.id, i])), out = new Map(), open = new Set();
  const walk = it => {
    if (out.has(it.id) || open.has(it.id)) return out.get(it.id);
    open.add(it.id);
    let hit = null;
    const late = variance(it) || 0;
    for (const l of parseDeps(it.deps).links) {
      const pred = byId.get(l.id);
      if (!pred || pred === it) continue;
      const up = walk(pred), short = depShort(l, pred, it);
      if (!up) continue;
      if (short > 0 && it.pct < 100) hit = { days: Math.max(short, hit?.days || 0), needs: true, by: pred.id, root: up.root };
      else if (late > 0 && !hit) hit = { days: late, needs: false, by: pred.id, root: up.root };
    }
    if (!hit && late > 0) hit = { days: late, needs: false, by: null, root: it.id };
    open.delete(it.id);
    if (hit) out.set(it.id, hit);
    return hit;
  };
  p.items.forEach(walk);
  return out;
}
// Things worth fixing before the slide goes out
export function problems(p) {
  const byId = new Map(p.items.map(i => [i.id, i])), out = [];
  p.items.forEach(it => {
    if (dayNum(it.end) == null) out.push({ id: it.id, text: `${it.title} has no date, so it is not on the slide` });
    const { links, bad } = parseDeps(it.deps);
    bad.forEach(b => out.push({ id: it.id, text: `${it.title}: can't read the link "${b}"` }));
    links.forEach(l => {
      const pred = byId.get(l.id);
      if (!pred) out.push({ id: it.id, text: `${it.title} depends on ${l.id}, which is not in the plan` });
      else if (pred === it) out.push({ id: it.id, text: `${it.title} depends on itself` });
      else { const n = depShort(l, pred, it); if (n && it.pct < 100) out.push({ id: it.id, text: `${it.title} is ${days(n)} too early for ${pred.title}` }); }
    });
  });
  return out;
}
export function setBaseline(p, today) {
  return { ...p, baselineDate: today, items: p.items.map(i => ({ ...i, baseStart: isPoint(i) ? '' : i.start, baseEnd: i.end })) };
}
export function shiftDates(items, n) {
  const mv = s => { const d = dayNum(s); return d == null ? s : isoDay(d + n); };
  return items.map(i => ({ ...i, start: mv(i.start), end: mv(i.end) }));
}
// Overall rating. Same thresholds as the web edition's status prompt, but it uses the honest health, not the reported one.
export function overall(p, today) {
  const open = p.items.filter(i => i.pct < 100 && dayNum(i.end) != null).map(i => ({ it: i, h: health(i, today) }));
  const red = open.some(o => o.h.status === 'Overdue' && (o.it.type === 'Milestone' || o.it.type === 'Decision')) ||
    open.filter(o => o.h.status === 'Behind pace').length >= 3 || open.some(o => o.it.reported === 'Off Track');
  if (red) return 'Off Track';
  return open.some(o => ['At Risk', 'Off Track'].includes(o.h.shown)) ? 'At Risk' : 'On Track';
}

// ── what a refresh would change ────────────────────────────────────────────────────────────────────────────
const FIELDS = [['title', 'Title'], ['lane', 'Swimlane'], ['sub', 'Sub-swimlane'], ['type', 'Type'], ['start', 'Start'], ['end', 'End'], ['pct', 'Progress'], ['owner', 'Owner'], ['reported', 'Reported'], ['deps', 'Depends on']];
// Matches by ID when the file carried IDs, else by title within the swimlane, then by title alone.
// A field the file has no column for is left as it is in the plan (fields: the plan fields the file supplies).
export function diffPlans(cur, next, { fields = FIELDS.map(f => f[0]), byId = true } = {}) {
  const used = new Set(), low = s => s.toLowerCase(), out = [];
  const find = n => (byId ? cur.items.find(c => !used.has(c.id) && c.id === n.id) : null) ||
    (byId ? null : cur.items.find(c => !used.has(c.id) && low(c.title) === low(n.title) && c.lane === n.lane) || cur.items.find(c => !used.has(c.id) && low(c.title) === low(n.title)));
  const pairs = next.items.map(n => { const c = find(n); if (c) used.add(c.id); return [n, c]; });
  // Without IDs the file's row numbers mean nothing here: new items get fresh IDs and links are pointed at the right items
  if (!byId) {
    let free = +nextId(cur);
    const to = new Map(pairs.map(([n, c]) => [n.id, c ? c.id : String(free++)]));
    pairs.forEach(p => { p[0] = { ...p[0], id: to.get(p[0].id), deps: parseDeps(p[0].deps).links.map(l => formatDep({ ...l, id: to.get(l.id) || l.id })).join(', ') }; });
  }
  pairs.forEach(([n, c]) => {
    if (!c) { out.push({ kind: 'new', item: n }); return; }
    const changes = FIELDS.filter(([k]) => fields.includes(k) && str(c[k]) !== str(n[k])).map(([k, label]) => ({ k, label, from: c[k], to: n[k] }));
    if (changes.length) out.push({ kind: 'changed', id: c.id, item: c, changes });
  });
  cur.items.filter(c => !used.has(c.id)).forEach(c => out.push({ kind: 'deleted', id: c.id, item: c }));
  return out;
}
export function applyDiff(cur, diff) {
  let items = cur.items.slice();
  diff.forEach(d => {
    if (d.kind === 'deleted') items = items.filter(i => i.id !== d.id);
    if (d.kind === 'changed') items = items.map(i => (i.id === d.id ? { ...i, ...Object.fromEntries(d.changes.map(c => [c.k, c.to])) } : i));
    if (d.kind === 'new') items.push({ ...d.item, id: items.some(i => i.id === d.item.id) ? '' : d.item.id });
  });
  return normalize({ ...cur, items });
}
// What a set of changes does to the plan, in sentences: what ends later or earlier, and which links stop holding
export function impactOf(cur, next) {
  const out = [], was = new Map(cur.items.map(i => [i.id, i]));
  next.items.filter(isPoint).forEach(n => {
    const c = was.get(n.id), d = c && dayNum(n.end) - dayNum(c.end);
    if (d) out.push({ level: d > 0 ? 'bad' : 'good', title: `${n.title} moves ${days(Math.abs(d))} ${d > 0 ? 'later' : 'earlier'}, to ${fmtDay(n.end)}`, text: variance(n) > 0 ? `${days(variance(n))} after its baseline.` : '' });
  });
  const key = x => x.id + x.text, before = new Set(problems(cur).map(key));
  problems(next).filter(x => !before.has(key(x))).forEach(x => out.push({ level: 'warn', title: 'Link no longer holds', text: x.text + '.' }));
  next.items.filter(n => variance(n) > 0 && n.reported === 'On Track' && !isPoint(n) && !(variance(was.get(n.id) || n) > 0 && was.has(n.id))).forEach(n =>
    out.push({ level: 'warn', title: 'Past the baseline', text: `${n.title} is ${days(variance(n))} late, and still reported On Track.` }));
  return out;
}

// ── starting points ────────────────────────────────────────────────────────────────────────────────────────
// Dates are offsets from the first of last month, so a new timeline always sits around today.
export const TEMPLATES = [
  ['roadmap', 'Program roadmap', 'Swimlanes by team, tasks and milestones'],
  ['release', 'Release plan', 'Phases in a row, then the detail'],
  ['exec', 'Executive milestones', 'Milestones only, one row per workstream'],
  ['portfolio', 'Portfolio by quarter', 'One swimlane per project'],
  ['baseline', 'Status with baseline', 'Current dates against the baseline'],
  ['blank', 'Blank', 'Start with an empty grid']
];
const T = {
  roadmap: [['Product', 'Discovery and requirements', 0, 24, 100, '', 'On Track'], ['Product', 'Scope sign-off', null, 27, 100], ['Product', 'Pricing decision', null, 113, 0, '', 'On Track', 'Decision'],
    ['Engineering', 'API build', 25, 148, 20, '', 'On Track'], ['Engineering', 'Portal UI', 95, 141, 0], ['Engineering', 'Integration testing', 151, 190, 0, '4'],
    ['Operations', 'Support training', 193, 232, 0, '6'], ['Operations', 'Go-live', null, 239, 0, '7', 'On Track'], ['Marketing', 'Launch campaign', 158, 232, 0], ['Marketing', 'Launch announcement', null, 239, 0, '', '', 'Event']],
  release: [['Phases', 'Plan', 0, 27, 100, '', '', 'Phase'], ['Phases', 'Build', 28, 104, 20, '1', '', 'Phase'], ['Phases', 'Test and release', 105, 146, 0, '2', '', 'Phase'],
    ['Build', 'Core service', 28, 76, 45], ['Build', 'Admin screens', 63, 104, 0], ['Release', 'Beta', 105, 125, 0, '2'], ['Release', 'Release decision', null, 132, 0, '6', '', 'Decision'], ['Release', 'General release', null, 146, 0, '7']],
  exec: [['Product', 'Scope agreed', null, 18, 100], ['Product', 'Pricing set', null, 83, 0], ['Product', 'Launch ready', null, 170, 0], ['Technology', 'Design approved', null, 27, 100], ['Technology', 'Build complete', null, 128, 0], ['Technology', 'Security approved', null, 150, 0],
    ['Change', 'Champions named', null, 60, 0], ['Change', 'Training complete', null, 160, 0]],
  portfolio: [['Customer portal', 'Build', 0, 100, 40], ['Customer portal', 'Go-live', null, 130, 0], ['Data platform', 'Migrate sources', 30, 150, 10], ['Data platform', 'Old platform off', null, 200, 0], ['Workforce app', 'Pilot', 70, 130, 0], ['Workforce app', 'Roll out', 131, 230, 0, '5'], ['Payments', 'Vendor selection', 10, 60, 60], ['Payments', 'Contract signed', null, 75, 0, '7']],
  baseline: [['Engineering', 'API build', 20, 89, 50, '', 'On Track', '', [20, 80]], ['Engineering', 'Integration testing', 90, 124, 0, '1', '', '', [81, 115]], ['Operations', 'Support training', 125, 153, 0, '2', '', '', [116, 144]], ['Operations', 'Go-live', null, 160, 0, '3', 'On Track', '', [null, 151]]],
  blank: []
};
export function template(key, today, look = {}) {
  const t = ymd(dayNum(today)), d0 = dayOf(t.y, t.m - 1), at = n => (n == null ? '' : isoDay(d0 + n));
  const name = TEMPLATES.find(x => x[0] === key)[1];
  return newPlan({
    title: key === 'blank' ? 'New timeline' : name, look, baselineDate: key === 'baseline' ? at(5) : '',
    items: T[key].map(([lane, title, s, e, pct, deps, reported, type, base], i) => ({ id: String(i + 1), lane, title, start: at(s), end: at(e), pct, deps: deps || '', reported: reported || '', type: type || (s == null ? 'Milestone' : 'Task'), baseStart: base ? at(base[0]) : '', baseEnd: base ? at(base[1]) : '' }))
  });
}
