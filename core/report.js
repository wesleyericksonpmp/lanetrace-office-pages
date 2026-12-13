// The status report slide, built only from the plan's dates. Uses the same drawing pieces as the timeline.
import { dayNum, drawable, fmtDay, health, isPoint, overall, slipImpact, variance } from './plan.js';
import { GREY, INK, RED, clipText, estimate } from './layout.js';

const TONE = { 'On Track': ['#f1faf1', '#9fd89f', '#0e700e'], 'At Risk': ['#fdf3e7', '#f0c38a', '#8a4b08'], 'Off Track': ['#fdf3f4', '#eeacb2', '#b10e1c'], Done: ['#f0f0f0', '#d1d1d1', '#424242'] };
const days = n => `${n} day${n === 1 ? '' : 's'}`, NAME = 'Status report', SEV = { 'Off Track': 2, 'At Risk': 1 };

// The facts first, so the slide and the copied text can't disagree
export function reportFacts(plan, today) {
  const t = dayNum(today), items = drawable(plan), slip = slipImpact(plan), open = items.filter(i => i.pct < 100), hs = new Map(items.map(i => [i.id, health(i, today)]));
  const ms = items.filter(isPoint).sort((a, b) => dayNum(a.end) - dayNum(b.end)), final = ms[ms.length - 1], rating = overall(plan, today);
  const reported = ['Off Track', 'At Risk', 'On Track'].find(r => items.some(i => i.reported === r)) || '';
  const cards = [{ label: 'Overall, from the dates', big: rating, small: reported ? `Reported: ${reported}` : 'No status reported', tone: rating }];
  const v = final && variance(final);
  cards.push(!final ? { label: 'Final milestone', big: 'None', small: 'The plan has no milestones' } : { label: final.title, big: fmtDay(final.end, 'mon-d-y'), tone: v > 0 ? 'At Risk' : '',
    small: v == null ? 'No baseline date' : v > 0 ? `${days(v)} after baseline (${fmtDay(final.baseEnd)})` : v < 0 ? `${days(-v)} ahead of baseline` : 'On its baseline date' });
  const soon = ms.filter(i => i.pct < 100 && dayNum(i.end) >= t && dayNum(i.end) <= t + 30).length;
  cards.push({ label: 'Complete', big: `${items.length - open.length} of ${items.length} items`, small: `${soon} milestone${soon === 1 ? '' : 's'} due in the next 30 days` });
  const lanes = plan.lanes.filter(L => items.some(i => i.lane === L.name)).map(L => {
    const its = items.filter(i => i.lane === L.name), live = its.filter(i => i.pct < 100).map(i => hs.get(i.id)), late = Math.max(0, ...live.map(h => h.late));
    const worst = Math.max(0, ...live.map(h => SEV[h.shown] || 0)), state = !live.length ? 'Done' : ['On Track', 'At Risk', 'Off Track'][worst];
    return { name: L.name, color: L.color, state, text: `${state} · ${late ? `${days(late)} late` : `${its.length - live.length} of ${its.length} done`}` };
  });
  const attention = open.map(i => ({ i, h: hs.get(i.id), s: slip.get(i.id) })).filter(o => o.h.why || SEV[o.h.shown] || o.s?.needs)
    .sort((a, b) => (b.h.status === 'Overdue') - (a.h.status === 'Overdue') || b.h.late - a.h.late)
    .map(o => `${o.i.title}: ${o.h.why || (o.s?.needs ? `must move ${days(o.s.days)} to follow its predecessor` : o.h.shown.toLowerCase())}${o.h.disagrees ? `, reported ${o.i.reported.toLowerCase()}` : ''}`);
  const from = i => dayNum(i.start || i.end);
  const coming = open.filter(i => from(i) >= t && from(i) <= t + 30).sort((a, b) => from(a) - from(b))
    .map(i => `${fmtDay(i.start || i.end)}: ${i.title}${isPoint(i) ? (i.type === 'Decision' ? ' (decision due)' : '') : ' starts'}${i.owner ? `, ${i.owner}` : ''}`);
  const milestones = ms.map(i => { const h = hs.get(i.id); return { it: i, tone: h.shown, cells: [i.title, i.baseEnd ? fmtDay(i.baseEnd) : 'None', fmtDay(i.end), i.pct >= 100 ? 'Done' : i.reported || 'Not reported', h.status === 'Overdue' ? h.why : h.late && h.shown !== 'Done' ? `${days(h.late)} late` : h.shown || 'Not known'] }; });
  return { title: `${plan.title}: status`, sub: `As of ${fmtDay(today, 'mon-d-y')} · ${plan.baselineDate ? `compared with the ${fmtDay(plan.baselineDate)} baseline` : 'no baseline set'}`, cards, lanes, attention, coming, milestones, rating };
}

export function layoutReport(plan, { width: W = 960, height: H = 540, today, measure = estimate } = {}) {
  const F = reportFacts(plan, today), prims = [], M = 30, k = H / 540, tw = W - 2 * M;
  const rect = (key, x, y, w, h, o) => prims.push({ key, kind: 'rect', x, y, w, h, name: NAME, ...o });
  const line = (key, y, stroke, sw) => prims.push({ key, kind: 'line', x: M, y, w: tw, h: 0, stroke, sw, name: NAME });
  const text = (key, x, y, w, s, o = {}) => { const size = o.size || 10.5; prims.push({ key, kind: 'text', x, y, w, h: size * 1.45, text: clipText(s, w - 2, size, o.bold, measure), bold: false, color: INK, align: 'left', name: NAME, ...o, size }); };
  text('r:title', M, 20 * k, tw, F.title, { size: 24, bold: true });
  text('r:sub', M, 56 * k, tw, F.sub, { size: 11, color: GREY });
  const cw = (tw - 24) / 3;
  F.cards.forEach((c, i) => {
    const [bg, edge, ink] = TONE[c.tone] || ['#ffffff', '#d1d1d1', '#424242'], x = M + i * (cw + 12), y = 84 * k;
    rect(`r:card${i}`, x, y, cw, 70 * k, { fill: bg, stroke: edge, sw: 1 });
    text(`r:card${i}a`, x + 12, y + 6 * k, cw - 24, c.label, { size: 10, color: GREY });
    text(`r:card${i}b`, x + 12, y + 21 * k, cw - 24, c.big, { size: 18, bold: true });
    text(`r:card${i}c`, x + 12, y + 49 * k, cw - 24, c.small, { size: 10, color: ink, bold: !!c.tone });
  });
  const L = F.lanes.slice(0, 5), lw = (tw - 10 * (L.length - 1)) / Math.max(1, L.length);
  L.forEach((l, i) => {
    const x = M + i * (lw + 10), y = 168 * k, last = i === 4 && F.lanes.length > 5;
    rect(`r:lane${i}`, x, y, 4, 34 * k, { fill: last ? GREY : l.color });
    text(`r:lane${i}a`, x + 11, y, lw - 12, last ? `${F.lanes.length - 4} more swimlanes` : l.name, { size: 11.5, bold: true });
    const worst = last ? ['Off Track', 'At Risk', 'On Track', 'Done'].find(s => F.lanes.slice(4).some(o => o.state === s)) : l.state;
    text(`r:lane${i}b`, x + 11, y + 17 * k, lw - 12, last ? `Worst: ${worst}` : l.text, { size: 10, color: worst === 'Off Track' ? RED : worst === 'At Risk' ? '#8a4b08' : GREY, bold: !!SEV[worst] });
  });
  const ly = 222 * k, colW = (tw - 24) / 2, MAX = 5;
  const list = (id, x, head, rows, none) => {
    text(`r:${id}h`, x, ly, colW, head, { size: 12, bold: true });
    (rows.length ? rows.slice(0, MAX) : [none]).forEach((s, i) => {
      const y = ly + (23 + i * 17) * k;
      if (rows.length) prims.push({ key: `r:${id}${i}d`, kind: 'circle', x: x + 1, y: y + 6, w: 4, h: 4, fill: GREY, name: NAME });
      text(`r:${id}${i}`, x + (rows.length ? 12 : 0), y, colW - 12, i === MAX - 1 && rows.length > MAX ? `and ${rows.length - MAX + 1} more` : s, { color: '#424242' });
    });
  };
  list('att', M, 'Needs attention', F.attention, 'Nothing is late, behind pace or at risk.');
  list('next', M + colW + 24, 'Next 30 days', F.coming, 'Nothing starts or is due in the next 30 days.');
  const my = 340 * k, MS = 7, at = [[0, .39], [.4, .13], [.54, .13], [.68, .13], [.82, .18]];
  if (F.milestones.length) {
    ['Milestone', 'Baseline', 'Now', 'Reported', 'From the dates'].forEach((s, i) => text(`r:mh${i}`, M + at[i][0] * tw, my, at[i][1] * tw, s, { size: 10, bold: true, color: GREY }));
    line('r:ml', my + 18 * k, '#c7c7c7', 1);
  }
  const open = F.milestones.filter(m => m.it.pct < 100), done = F.milestones.filter(m => m.it.pct >= 100).reverse();
  const pick = new Set([...open, ...done].slice(0, MS)), shown = F.milestones.filter(m => pick.has(m));
  shown.forEach((m, n) => {
    const y = my + (23 + n * 21) * k;
    m.cells.forEach((c, i) => text(`r:m${n}:${i}`, M + at[i][0] * tw, y, at[i][1] * tw, c, { bold: !i || i === 4, color: i === 4 ? (TONE[m.tone] || TONE.Done)[2] : i ? '#424242' : INK }));
    line(`r:m${n}l`, y + 17.5 * k, '#ededed', .75);
  });
  if (shown.length < F.milestones.length) text('r:more', M, my + (23 + shown.length * 21) * k, tw, `${F.milestones.length - shown.length} more milestones not shown`, { size: 9, color: GREY });
  return { prims, width: W, height: H };
}

export function reportText(plan, today) {
  const F = reportFacts(plan, today), list = (a, none) => (a.length ? a.map(s => '- ' + s) : [none]);
  return [F.title, F.sub, '', ...F.cards.map(c => `${c.label}: ${c.big} (${c.small})`), '', ...F.lanes.map(l => `${l.name}: ${l.text}`), '',
    'Needs attention', ...list(F.attention, 'Nothing is late, behind pace or at risk.'), '', 'Next 30 days', ...list(F.coming, 'Nothing starts or is due.'), '',
    'Milestones (baseline, now, from the dates)', ...F.milestones.map(m => `- ${m.cells[0]}: ${m.cells[1]}, ${m.cells[2]}, ${m.cells[4]}`)].join('\n');
}
