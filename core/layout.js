// The layout engine. Turns a plan into a flat list of drawing pieces, in points on the slide. The preview (svg.js) and the
// PowerPoint writer (ppt/writer.js) both draw this same list, so what the pane shows is what lands on the slide.
// Only pieces PowerPoint's shape API can make are used: no arrowheads, no rotation, no custom outlines.
//
// A piece: { key, kind, x, y, w, h, fill, alpha, stroke, sw, dash, text, size, bold, color, align, item, name }
//   kind  rect | round | plate | diamond | star | triangle | circle | chevron | larrow | down | line | text
//   key   stable across redraws ("bar:4"), so an update changes a shape instead of replacing it
//   item  the plan item it belongs to
import { MONTHS, dayNum, dayOf, drawable, fmtDay, fmtDuration, health, isPoint, isoDay, parseDeps, shapeOf, slipImpact, ymd } from './plan.js';

export const INK = '#1a2540', GREY = '#616161', RED = '#c50f1f';
const BASE = '#9aa0a6', WHITE = '#ffffff';

// Text width in points. Segoe UI advance widths per em, close enough for Node; the pane passes a canvas measurer instead.
const NARROW = { i: .24, l: .24, j: .24, I: .27, t: .34, f: .31, r: .35, ' ': .27, '.': .22, ',': .22, ':': .22, "'": .23, '·': .22, '-': .4, '–': .5, '(': .3, ')': .3, '/': .39, m: .86, w: .72, M: .9, W: .93, '%': .82, '…': .73 };
export function estimate(text, size, bold) {
  let w = 0;
  for (const c of String(text)) w += NARROW[c] ?? (/[A-Z]/.test(c) ? .64 : /[0-9]/.test(c) ? .54 : c > '⺀' ? 1 : .55);
  return w * size * (bold ? 1.05 : 1);
}
export function mix(c, a) { return '#' + [1, 3, 5].map(i => Math.round(parseInt(c.slice(i, i + 2), 16) * a + 255 * (1 - a)).toString(16).padStart(2, '0')).join(''); }
// White or dark text, whichever reads better on the colour (WCAG contrast)
export function textOn(c) {
  const L = h => { const v = [1, 3, 5].map(i => parseInt(h.slice(i, i + 2), 16) / 255).map(x => (x <= .03928 ? x / 12.92 : ((x + .055) / 1.055) ** 2.4)); return .2126 * v[0] + .7152 * v[1] + .0722 * v[2]; };
  const l = L(c);
  return 1.05 / (l + .05) >= (l + .05) / (L(INK) + .05) ? WHITE : INK;
}

// ── time ───────────────────────────────────────────────────────────────────────────────────────────────────
const monthStart = n => { const t = ymd(n); return dayOf(t.y, t.m); };
const nextMonth = n => { const t = ymd(n); return dayOf(t.y, t.m + 1); };
const monday = n => n - ((ymd(n).wd + 6) % 7);
// [first day, day after the last]. Fits the plan to whole months (whole weeks for a plan under 10 weeks) unless the look sets dates.
export function rangeOf(items, look, view = {}) {
  let a = Infinity, b = -Infinity;
  items.forEach(i => [i.start, i.end, look.base && i.baseStart, look.base && i.baseEnd].forEach(s => { const n = dayNum(s); if (n != null) { a = Math.min(a, n); b = Math.max(b, n); } }));
  if (a === Infinity) { a = dayNum(view.today); b = a + 90; }
  const weeks = b - a < 70, t0 = weeks ? monday(a) : monthStart(a), t1 = weeks ? monday(b) + 7 : nextMonth(b);
  const from = dayNum(view.from || look.from) ?? t0, to = dayNum(view.to || look.to);
  const end = to != null ? to + 1 : t1;
  return end > from ? [from, end] : [from, from + 7];
}
export function tiersFor(span, look) {
  const top = look.topTier === 'auto' ? (span <= 120 ? 'month' : span <= 1100 ? 'quarter' : 'year') : look.topTier;
  let bottom = look.bottomTier === 'auto' ? (span <= 120 ? 'week' : span <= 1100 ? 'month' : 'quarter') : look.bottomTier;
  if (bottom === top) bottom = 'none';
  return [top, bottom].filter(t => t !== 'none');
}
export function segments(t0, t1, unit, look) {
  const out = [], fy = (look.fyStart || 1) - 1;
  let n = unit === 'week' ? monday(t0) : monthStart(t0);
  if (unit === 'quarter' || unit === 'year') { const t = ymd(n), back = (t.m - fy + 12) % (unit === 'year' ? 12 : 3); n = dayOf(t.y, t.m - back); }
  while (n < t1 && out.length < 400) {
    const t = ymd(n);
    const end = unit === 'week' ? n + 7 : dayOf(t.y, t.m + { month: 1, quarter: 3, year: 12 }[unit]);
    const fyear = fy ? t.y + (t.m >= fy ? 1 : 0) : t.y, q = Math.floor((t.m - fy + 12) % 12 / 3) + 1;
    const labels = { week: [`${MONTHS[t.m]} ${t.d}`, String(t.d)], month: [MONTHS[t.m], MONTHS[t.m][0]],
      quarter: [`${fy ? 'FY' + String(fyear).slice(2) : fyear} · Q${q}`, `Q${q}`], year: [fy ? 'FY' + String(fyear).slice(2) : String(fyear)] }[unit];
    if (unit === 'month' && look._monthYear) labels.unshift(`${MONTHS[t.m]} ${t.y}`);
    out.push({ a: Math.max(n, t0), b: Math.min(end, t1), labels });
    n = end;
  }
  return out;
}

// ── views: which part of the plan a slide shows ────────────────────────────────────────────────────────────
// { lanes: [names], from, to, rollup }. Empty means the whole plan.
export function viewItems(plan, view = {}) {
  let items = drawable(plan);
  if (view.lanes) items = items.filter(i => view.lanes.includes(i.lane));
  if (view.rollup) {
    items = plan.lanes.flatMap(L => {
      const its = items.filter(i => i.lane === L.name), bars = its.filter(i => !isPoint(i)), pts = its.filter(isPoint).map(i => ({ ...i, sub: '', deps: '' }));
      if (!bars.length) return pts;
      const len = i => dayNum(i.end) - dayNum(i.start) + 1, sum = bars.reduce((s, i) => s + len(i), 0);
      const sorted = k => bars.map(i => i[k]).filter(Boolean).sort();
      return [{ id: 'lane-' + L.name, lane: L.name, sub: '', type: 'Phase', title: `${bars.length} item${bars.length === 1 ? '' : 's'}`, start: sorted('start')[0], end: sorted('end').pop(),
        pct: Math.round(bars.reduce((s, i) => s + i.pct * len(i), 0) / sum), deps: '', owner: '', reported: '', baseStart: '', baseEnd: '', shown: true }, ...pts];
    });
  }
  const lo = dayNum(view.from), hi = dayNum(view.to);
  if (lo != null || hi != null) items = items.filter(i => (hi == null || dayNum(i.start || i.end) <= hi) && (lo == null || dayNum(i.end) >= lo));
  return items;
}

export const clipText = (text, max, size, bold, measure) => {
  if (measure(text, size, bold) <= max) return text;
  let s = text;
  while (s.length > 1 && measure(s + '…', size, bold) > max) s = s.slice(0, -1);
  return s.trimEnd() + '…';
};

// ── the timeline ───────────────────────────────────────────────────────────────────────────────────────────
export function layout(plan, { width: W = 960, height: H = 540, today, view = {}, measure = estimate } = {}) {
  const S = plan.look, prims = [], push = p => { prims.push(p); return p; };
  const items = viewItems(plan, view);
  const lanes = plan.lanes.filter(L => items.some(i => i.lane === L.name));
  const slip = S.slip ? slipImpact(plan) : new Map();
  // Items with a link leaving or arriving keep their labels clear of the line
  const leaves = new Set(), arrives = new Set();
  if (S.deps) items.forEach(i => parseDeps(i.deps).links.forEach(l => { if (items.some(p => p.id === l.id)) { leaves.add(l.id); arrives.add(i.id); } }));
  const t = dayNum(today);
  const text = (key, x, y, w, h, s, o = {}) => push({ key, kind: 'text', x, y, w, h, text: s, size: 10, bold: false, color: INK, align: 'left', ...o });

  const M = Math.round(W * .03125);
  let y = S.title ? Math.round(H * .04) : 12;
  if (S.title) {
    text('title', M, y, W - 2 * M, 34, clipText(plan.title, W - 2 * M, 24, true, measure), { size: 24, bold: true, name: 'Title' }); y += 34;
    const sub = [plan.subtitle, `as of ${fmtDay(today, 'mon-d-y')}`, S.base && plan.baselineDate ? `baseline set ${fmtDay(plan.baselineDate, 'mon-d-y')}` : '', view.label].filter(Boolean).join(' · ');
    text('subtitle', M, y, W - 2 * M, 16, sub[0].toUpperCase() + sub.slice(1), { size: 11, color: GREY, name: 'Subtitle' }); y += 18;
  }
  const [t0, t1] = rangeOf(items, S, { ...view, today });
  const hasSub = items.some(i => i.sub);
  const laneW = { s: 100, m: 140, l: 180 }[S.laneW] * W / 960, subW = hasSub ? 78 * W / 960 : 0;
  const X0 = M + laneW + (hasSub ? subW + 2 : 0) + 12, X1 = W - M, px = (X1 - X0) / (t1 - t0);
  const X = n => X0 + (Math.max(t0, Math.min(t1, n)) - t0) * px;
  const todayIn = S.today && t >= t0 && t < t1;
  y += todayIn ? 14 : 6;

  // Timescale
  const tsTop = y, tiers = tiersFor(t1 - t0, S), grid = new Set();
  tiers.forEach((unit, ti) => {
    const h = ti ? 15 : 17, size = ti ? 8.5 : 9.5;
    const segs = segments(t0, t1, unit, { ...S, _monthYear: unit === 'month' && ti === 0 });
    const every = unit === 'week' ? Math.max(1, Math.ceil(measure('30', size) * 1.6 / (7 * px))) : 1;
    segs.forEach((s, i) => {
      if (every > 1 && i % every) return;
      const x = X(s.a), w = X(segs[Math.min(segs.length, i + every) - 1].b) - x;
      const label = s.labels.find(l => measure(l, size, !ti) <= w - 3) || '';
      push({ key: `scale${ti}:${isoDay(s.a)}`, kind: 'rect', x, y, w: Math.max(1, w - 1), h, fill: ti ? '#3d4d7a' : INK, text: label, size, bold: !ti, color: WHITE, align: 'center', name: 'Timescale' });
      if (ti === tiers.length - 1 && i) grid.add(s.a);
    });
    y += h + 1;
  });
  const tsBottom = y - 1;
  if (S.elapsed && tiers.length && t > t0) push({ key: 'elapsed', kind: 'rect', x: X0, y: tsTop, w: X(t) - X0, h: tsBottom - tsTop, fill: WHITE, alpha: .16, name: 'Elapsed time' });
  y += 6;

  // Measure every item, then pack items into rows that never overlap
  const legendH = S.legend ? 24 : 0, availH = H - y - legendH - 10;
  const gap = 4, pad = 5, wantRow = { n: 26, m: 34, w: 42 }[S.spacing], above = S.titlePos === 'above';
  const thick = { thin: 10, regular: 16, thick: 22 }[S.thick], msR = { s: 5, m: 7, l: 9 }[S.msSize];

  const measureItem = (it, f) => {                // f scales text and shapes down on a crowded slide
    const ts = Math.max(8, S.titleSize * f), ds = Math.max(8, 9 * f), h = Math.max(7, thick * f), r = Math.max(4, msR * f);
    const col = it.color || lanes.find(l => l.name === it.lane).color, hit = slip.get(it.id);
    const hl = it.id.startsWith('lane-') ? { disagrees: false } : health(it, today);
    const point = isPoint(it), tw = measure(it.title, ts, true) + 2;
    const part = (k, s, size, o = {}) => ({ k, s, w: measure(s, size, o.bold) + 2, size, ...o });
    const title = part('label', it.title, ts, { bold: true });
    const dates = S.dates && part('dates', point ? fmtDay(it.end, S.dateFmt) : `${fmtDay(it.start, S.dateFmt)} – ${fmtDay(it.end, S.dateFmt)}`, ds, { color: GREY });
    const dur = S.duration && !point && part('dur', fmtDuration(it.start, it.end, S.working), ds, { color: GREY });
    const owner = S.owner && it.owner && part('owner', it.owner, ds, { color: GREY });
    const pct = S.pct && S.pctNum && it.pct > 0 && it.pct < 100 && part('pct', it.pct + '%', ds, { color: '#424242', bold: true });
    let note = null;
    if (hit?.by) note = part('slip', hit.needs ? `needs +${hit.days}d` : `+${hit.days}d`, ds, { color: RED, bold: true });
    else if (S.honest && hl.disagrees) { note = part('flag', `Reported ${it.reported.toLowerCase()} · ${hl.why || hl.shown.toLowerCase()}`, Math.max(7.5, 8.5 * f), { bold: true, pill: true }); note.w += 20; }
    const extra = [dates, dur, owner, pct, note].filter(Boolean), sum = a => a.reduce((s, p) => s + p.w + 6, 0);
    const half = point ? r : 0, x = point ? X(dayNum(it.end) + .5) : X(dayNum(it.start)), w = point ? 0 : Math.max(3, X(dayNum(it.end) + 1) - x);
    const g = { it, col, hit, point, ts, h, r, x, w, base: null, inside: null, aboveTitle: null, right: [], left: [] };
    if (S.base && it.baseEnd) {
      if (!point) g.base = [X(dayNum(it.baseStart || it.baseEnd)), X(dayNum(it.baseEnd) + 1)];
      else if (it.baseEnd !== it.end) { const b = X(dayNum(it.baseEnd) + .5); g.base = [b, b]; }
    }
    g.L0 = Math.min(x, g.base ? g.base[0] : Infinity) - half - (arrives.has(it.id) ? 13 : 5);
    g.R0 = Math.max(x + w, g.base ? g.base[1] : 0) + half + (leaves.has(it.id) ? 13 : 5);
    let labels = [title, ...extra];
    if (above) { g.aboveTitle = title; labels = extra; }
    else if (!point && S.titlePos === 'inside' && h >= ts * 1.15) {
      const done = S.pct && it.pct < 100 ? w * it.pct / 100 : w;   // the solid part of the bar
      if (tw + 12 <= done) { g.inside = { ...title, x: x + 6, color: textOn(col) }; labels = extra; }
      else if (done + 5 + tw + 4 <= w) { g.inside = { ...title, x: x + done + 5 }; labels = extra; }
    }
    // Right of the shape, else left, else drop the least useful labels, else cut the title to what fits
    const fit = a => (g.R0 + sum(a) - 6 <= X1 + 2 ? ['right', a] : g.L0 - sum(a) + 6 >= X0 ? ['left', a] : null);
    const tries = [labels, labels.filter(p => p !== dur && p !== owner), labels.filter(p => p === title || p === note), labels.filter(p => p === title)];
    const ok = tries.map(fit).find(Boolean);
    if (ok) g[ok[0]] = ok[1];
    else if (labels.includes(title)) {
      const roomR = X1 - g.R0, roomL = g.L0 - X0, s = clipText(it.title, Math.max(roomR, roomL) - 4, ts, true, measure);
      g[roomR >= roomL ? 'right' : 'left'] = [{ ...title, s, w: measure(s, ts, true) + 2 }];
    }
    g.x0 = g.L0 + 5 - (g.left.length ? sum(g.left) : 0);
    g.x1 = g.R0 - 5 + (g.right.length ? sum(g.right) : 0);
    if (above) {
      const ax = point ? Math.max(X0, Math.min(X1 - tw, x - tw / 2)) : Math.max(X0, Math.min(x, X1 - tw));
      g.aboveTitle = { ...title, x: ax }; g.x0 = Math.min(g.x0, ax); g.x1 = Math.max(g.x1, ax + tw);
    }
    return g;
  };
  const pack = f => {
    let rows = 0;
    const out = lanes.map(L => {
      const its = items.filter(i => i.lane === L.name);
      const bands = [...new Set(its.map(i => i.sub))].map(sub => {
        const lines = [], place = its.filter(i => i.sub === sub).map(i => measureItem(i, f));
        place.map((g, i) => [g, i]).sort((a, b) => a[0].x - b[0].x || a[1] - b[1]).forEach(([g]) => {
          let n = lines.findIndex(line => line.every(o => g.x0 > o.x1 + 8 || g.x1 < o.x0 - 8));
          if (n < 0) { n = lines.length; lines.push([]); }
          lines[n].push(g); g.row = n;
        });
        rows += lines.length;
        return { sub, place, lines: lines.length };
      });
      return { L, bands };
    });
    return { out, rows };
  };
  const extraRow = above ? S.titleSize + 3 : 0, fixed = lanes.length * (pad * 2 + gap) - gap;
  const rowFor = n => Math.min(wantRow * 1.4 + extraRow, (availH - fixed) / Math.max(1, n));
  let f = 1, packed = pack(1), rowH = rowFor(packed.rows);
  if (rowH < 24 + extraRow) { f = Math.max(.5, rowH / (24 + extraRow)); packed = pack(f); rowH = rowFor(packed.rows); }
  rowH = Math.max(4, rowH);
  const tight = rowH < 16 + (above ? 9 : 0);        // below this, text is down to 8 pt and hard to read in a meeting

  // Swimlanes
  const laneBoxes = [], bodyTop = y;
  packed.out.forEach(({ L, bands }, li) => {
    const h = bands.reduce((s, b) => s + b.lines, 0) * rowH + pad * 2, size = 11.5 * Math.max(f, .75);
    const label = (s, w, hh, sz, bold) => clipText(s, (w - 12) * Math.max(1, Math.floor(hh / (sz * 1.5))), sz, bold, measure);
    push({ key: `laneback:${L.name}`, kind: 'rect', x: X0 - 10, y, w: X1 - X0 + 10, h, fill: S.band && li % 2 ? '#f0f2f4' : '#f8f9fa', name: `${L.name} background` });
    push({ key: `lane:${L.name}`, kind: 'rect', x: M, y, w: laneW, h, fill: L.color, text: label(L.name, laneW, h, size, true), size, bold: true, color: textOn(L.color), align: 'center', wrap: true, name: L.name });
    let by = y + pad;
    bands.forEach((b, bi) => {
      const bh = b.lines * rowH;
      if (hasSub) {
        const y0 = bi ? by : y, y1 = bi === bands.length - 1 ? y + h : by + bh;
        push({ key: `sub:${L.name}|${b.sub}`, kind: 'rect', x: M + laneW + 2, y: y0, w: subW, h: y1 - y0 - (bi < bands.length - 1 ? 1 : 0), fill: mix(L.color, .16), text: label(b.sub, subW, bh, 8.5, false), size: 8.5, bold: false, color: INK, align: 'center', wrap: true, name: b.sub || L.name });
        if (bi) push({ key: `subline:${L.name}|${b.sub}`, kind: 'line', x: X0 - 10, y: by, w: X1 - X0 + 10, h: 0, stroke: '#d5d9de', sw: .75, name: 'Divider' });
      }
      b.place.forEach(g => { g.cy = by + g.row * rowH + (rowH + (above ? g.ts * 1.2 : 0)) / 2; });
      by += bh;
    });
    laneBoxes.push({ name: L.name, y, h, fill: S.band && li % 2 ? '#f0f2f4' : '#f8f9fa' });
    y += h + gap;
  });
  const bottom = y - gap;
  if (lanes.length) [...grid].forEach(n => push({ key: `grid:${isoDay(n)}`, kind: 'line', x: X(n), y: bodyTop, w: 0, h: bottom - bodyTop, stroke: '#e1e4e8', sw: .75, name: 'Gridline' }));
  if (todayIn) {
    const x = X(t + .5);
    push({ key: 'today', kind: 'line', x, y: tsTop - 1, w: 0, h: Math.max(bottom, tsBottom) - tsTop + 1, stroke: RED, sw: 1.25, name: 'Today line' });
    push({ key: 'todaytag', kind: 'round', x: x - 16, y: tsTop - 13, w: 32, h: 12, fill: RED, text: 'Today', size: 8, bold: true, color: WHITE, align: 'center', name: 'Today' });
  }
  const geo = new Map(packed.out.flatMap(o => o.bands.flatMap(b => b.place)).map(g => [g.it.id, g]));

  // Links. Elbows are straight segments plus a small arrow shape, because the API has no arrowheads.
  if (S.deps) geo.forEach(q => parseDeps(q.it.deps).links.forEach(l => {
    const p = geo.get(l.id);
    if (!p || p === q) return;
    const hot = slip.get(q.it.id)?.by === l.id, c = hot ? RED : S.depColor, sw = hot ? 1.5 : 1;
    const edge = (g, side) => (g.point ? g.x + (side === 'S' ? -g.r : g.r) : side === 'S' ? g.x : g.x + g.w);
    const x1 = edge(p, l.type[0]), x2 = edge(q, l.type[1]), y1 = p.cy, y2 = q.cy, out = l.type[0] === 'S' ? -5 : 5, into = l.type[1] === 'S' ? -1 : 1;
    const pts = [[x1, y1]], drop = l.type === 'FS' && x2 - 7 < x1 + 3 && x2 >= x1 - 3 && y1 !== y2, dir = Math.sign(y2 - y1);
    const reach = q.point ? q.r : q.h / 2, xd = q.point ? q.x : Math.max(x1, x2) + 5;
    if (drop) pts.push([xd, y1], [xd, y2 - dir * (reach + 4)]); else {
    if (l.type === 'FS' && x2 - 7 >= x1 + 3) { const xm = Math.min(x1 + 5, x2 - 7); if (y1 !== y2) pts.push([xm, y1], [xm, y2]); }
    else if (l.type[0] === l.type[1]) { const xm = into < 0 ? Math.min(x1, x2) - 9 : Math.max(x1, x2) + 9; pts.push([xm, y1], [xm, y2]); }
    else { const ym = y2 + (y1 < y2 || y1 === y2 ? -1 : 1) * rowH / 2; pts.push([x1 + out, y1], [x1 + out, ym], [x2 + into * 9, ym], [x2 + into * 9, y2]); }
    pts.push([x2 + into * 4, y2]); }
    const key = `link:${l.id}>${q.it.id}`, name = `${p.it.title} to ${q.it.title}`;
    for (let i = 1; i < pts.length; i++) {
      const [ax, ay] = pts[i - 1], [bx, by] = pts[i];
      if (Math.abs(ax - bx) < .05 && Math.abs(ay - by) < .05) continue;
      push({ key: `${key}:${i}`, kind: 'line', x: Math.min(ax, bx), y: Math.min(ay, by), w: Math.abs(bx - ax), h: Math.abs(by - ay), stroke: c, sw, name });
    }
    if (drop) push({ key: `${key}:head`, kind: dir > 0 ? 'down' : 'triangle', x: xd - 3, y: dir > 0 ? y2 - reach - 5 : y2 + reach, w: 6, h: 5, fill: c, name });
    else push({ key: `${key}:head`, kind: into < 0 ? 'chevron' : 'larrow', x: into < 0 ? x2 - 6 : x2, y: y2 - 3, w: 6, h: 6, fill: c, name });
    if (S.depTypes && (l.type !== 'FS' || l.lag)) text(`${key}:type`, into < 0 ? x2 - 42 : x2 + 8, y2 - 12, 34, 10, l.type + (l.lag ? (l.lag > 0 ? '+' : '') + l.lag : ''), { size: 8, color: c, align: into < 0 ? 'right' : 'left', name });
  }));

  // Items
  const hits = [], WHAT = { label: 'title', dates: 'dates', pct: 'progress', owner: 'owner', dur: 'duration', slip: 'slip' };
  geo.forEach(g => {
    const { it, col, x, w, h, r, cy } = g, id = it.id, nm = it.title;
    const shape = (key, kind, bx, by, bw, bh, o) => push({ key: `${key}:${id}`, kind, x: bx, y: by, w: bw, h: bh, item: id, name: nm, ...o });
    if (!g.point) {
      const yy = cy - h / 2, kind = { round: 'round', rect: 'rect', chevron: 'plate' }[S.shape] || 'round';
      if (g.base) shape('base', 'rect', g.base[0], yy + h + 2, Math.max(2, g.base[1] - g.base[0]), Math.max(2, 3 * f), { fill: BASE, name: `${nm} baseline` });
      const part = S.pct && it.pct < 100, dw = w * it.pct / 100;
      shape('bar', kind, x, yy, w, h, { fill: part ? mix(col, .3) : col });
      if (part && dw >= 1) shape('done', kind === 'plate' ? 'rect' : kind, x, yy, kind === 'plate' ? Math.min(dw, Math.max(1, w - Math.min(w, h) / 2)) : dw, h, { fill: col, name: `${nm} progress` });
      hits.push({ id, x, y: yy, w, h });
    } else {
      if (g.base) {
        const bx = g.base[0], br = r * .75, a = Math.min(bx + br, x + r), b = Math.max(bx - br, x - r);
        if (b > a) shape('baseline', 'line', a, cy, b - a, 0, { stroke: BASE, sw: 1, dash: true, name: `${nm} baseline` });
        shape('base', 'diamond', bx - br, cy - br, br * 2, br * 2, { fill: WHITE, stroke: BASE, sw: 1, name: `${nm} baseline` });
      }
      const s = shapeOf(it);
      if (s === 'flag') {
        shape('pole', 'rect', x - r, cy - r, 1.5, r * 2, { fill: '#424242', name: `${nm} pole` });
        shape('bar', 'plate', x - r + 1.5, cy - r, r * 1.8, r * 1.15, { fill: col });
      } else { const k = s === 'star' ? 1.2 : 1; shape('bar', s === 'arrow' ? 'plate' : s, x - r * k, cy - r * k, r * 2 * k, r * 2 * k, { fill: col }); }
      hits.push({ id, x: x - r, y: cy - r, w: r * 2, h: r * 2 });
    }
    const label = (p, tx, ty = cy - p.size * 1.45 / 2) => {
      const th = p.size * 1.45;
      if (p.pill) {
        push({ key: `flag:${id}`, kind: 'round', x: tx, y: ty - 1, w: p.w, h: th + 2, fill: '#fdf3e7', stroke: '#f0c38a', sw: .75, text: p.s, size: p.size, bold: true, color: '#8a4b08', align: 'center', inset: 8, item: id, name: `${nm} status` });
        push({ key: `flagdot:${id}`, kind: 'circle', x: tx + 6, y: cy - 2.5, w: 5, h: 5, fill: '#bc4b09', item: id, name: `${nm} status` });
      } else text(`${p.k}:${id}`, tx, ty, p.w, th, p.s, { size: p.size, bold: !!p.bold, color: p.color || INK, item: id, name: `${nm} ${WHAT[p.k]}` });
    };
    if (g.inside) label(g.inside, g.inside.x);
    if (above) label(g.aboveTitle, g.aboveTitle.x, cy - (g.point ? r : h / 2) - g.ts * 1.45);
    let cx = g.R0; g.right.forEach(p => { label(p, cx); cx += p.w + 6; });
    cx = g.L0; g.left.slice().reverse().forEach(p => { cx -= p.w; label(p, cx); cx -= 6; });
  });

  // A label that a link or the today line runs through gets the swimlane's background, so the line stops either side of the words
  const lines = prims.filter(p => p.kind === 'line' && (p.key === 'today' || p.key.startsWith('link:')));
  prims.forEach(p => {
    if (p.kind !== 'text' || !p.item || geo.get(p.item).inside && p.key.startsWith('label:')) return;
    if (lines.some(l => l.x < p.x + p.w - 1 && l.x + l.w > p.x - 1 && l.y < p.y + p.h - 3 && l.y + l.h > p.y + 3)) p.fill = laneBoxes.find(b => p.y + p.h / 2 >= b.y && p.y + p.h / 2 <= b.y + b.h)?.fill;
  });

  // Legend
  if (S.legend && items.length) {
    const all = [...geo.values()], ly = Math.min(bottom + 14, H - 12);
    let lx = X0;
    const add = (k, kind, dx, dy, w, h, o, label) => {
      push({ key: `legend:${k}`, kind, x: lx, y: ly + dy, w, h, name: 'Legend', ...o });
      const tw = measure(label, 9) + 4; text(`legend:${k}t`, lx + dx + 5, ly - 6.5, tw, 13, label, { size: 9, color: GREY, name: 'Legend' }); lx += dx + tw + 17;
    };
    if (all.some(g => !g.point)) add('task', 'round', 22, -4, 22, 8, { fill: lanes[0].color }, 'Task');
    if (all.some(g => g.point)) add('ms', 'diamond', 10, -5, 10, 10, { fill: lanes[0].color }, 'Milestone');
    if (all.some(g => g.base)) add('base', 'rect', 22, -1.5, 22, 3, { fill: BASE }, 'Baseline');
    if (todayIn) add('today', 'line', 2, -6, 0, 12, { stroke: RED, sw: 1.25 }, 'Today');
    if (all.some(g => [...g.right, ...g.left].some(p => p.pill))) add('flag', 'circle', 8, -4, 8, 8, { fill: '#bc4b09' }, 'Dates disagree with reported status');
    if (all.some(g => g.hit?.by)) add('slip', 'line', 16, 0, 16, 0, { stroke: RED, sw: 1.5 }, 'Pushed by a slip upstream');
  }
  return { prims, hits, rows: packed.rows, rowH, tight, width: W, height: H, chart: { x0: X0, x1: X1, t0, t1, px, top: bodyTop, bottom, lanes: laneBoxes } };
}

// ── splitting a plan that does not fit ─────────────────────────────────────────────────────────────────────
// Whole swimlanes per slide, filled in order, until a slide would stop being readable. Every slide keeps the same timescale.
export function splitByLane(plan, opts) {
  const items = viewItems(plan), [t0, t1] = rangeOf(items, plan.look, { today: opts.today }), from = isoDay(t0), to = isoDay(t1 - 1), groups = [];
  plan.lanes.map(l => l.name).filter(n => items.some(i => i.lane === n)).forEach(n => {
    const g = groups[groups.length - 1];
    if (g && layout(plan, { ...opts, view: { lanes: [...g, n], from, to } }).rowH >= 22) g.push(n); else groups.push([n]);
  });
  return groups.map((lanes, i) => ({ lanes, from, to, label: groups.length > 1 ? `slide ${i + 1} of ${groups.length}` : '' }));
}
