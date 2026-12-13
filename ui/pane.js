// The Style pane, and the add-in's home: it holds the plan, talks to PowerPoint, opens the windows and answers the ribbon.
// With a shared runtime this page keeps running while the pane is closed, so ribbon buttons work either way.
import * as P from '../core/plan.js';
import { layout } from '../core/layout.js';
import { layoutReport } from '../core/report.js';
import { toSVG } from '../core/svg.js';
import { addSlide, drawSlide, forgetSlide, isFree, readDeck, readSelection, selectSlide, supports } from '../ppt/writer.js';
import { loadPlan, savePlan } from '../ppt/store.js';
import { $, $$, COLORS, COLOR_NAMES, HEALTHS, esc, icon, measurer, options, receiver, sender, toast } from './common.js';

let plan = null, undo = [], redo = [], sel = { kind: 'item', id: null }, tab = 'tasks', scope = 'one', busy = null, again = null, saveTimer, drawTimer, dialog = null, showPreview = false;
let deck = { slides: [], selected: null, size: { width: 960, height: 540 } };
const open = new Set(['details', 'shape', 'mshape', 'lcolor', 'links', 'range', 'tiers', 'honest', 'base', 'slip']);   // sections unfolded at first
const today = () => P.todayISO();
const opts = () => ({ ...deck.size, today: today(), measure: measurer(plan.look.font) });
const drawn = () => deck.slides.filter(s => s.meta);
const item = () => plan.items.find(i => i.id === sel.id);
const lane = () => plan.lanes.find(l => l.name === (sel.kind === 'lane' ? sel.id : item()?.lane)) || plan.lanes[0];

let said = null;
function status(msg, isError) { said = { msg, isError }; const s = $('#status'); if (s) { s.textContent = msg; s.className = isError ? 'err' : ''; } if (isError) toast(msg, true); }
const explain = e => (e?.code === 'GeneralException' || e?.code === 'AccessDenied' ? 'PowerPoint refused the change. If the deck is read-only, open it for editing and try again.' : e?.message || String(e));

// ── changing the plan ──────────────────────────────────────────────────────────────────────────────────────
function commit(next, { draw = true, quiet = false } = {}) {
  if (plan) { undo.push(plan); if (undo.length > 60) undo.shift(); }
  redo = [];
  set(next, draw, quiet);
}
let renames = [];
function set(next, draw = true, quiet = false) {
  const was = plan?.lanes || [];
  plan = P.normalize(next);
  // A slide that shows some swimlanes lists them by name, so it has to follow a rename (and the undo of one)
  if (was.length === plan.lanes.length) was.forEach((l, i) => { const n = plan.lanes[i].name; if (n !== l.name && !plan.lanes.some(x => x.name === l.name) && !was.some(x => x.name === n)) renames.push([l.name, n]); });
  if (sel.kind === 'item' && !item()) sel = { kind: 'item', id: plan.items[0]?.id || null };
  if (sel.kind === 'lane' && !plan.lanes.some(l => l.name === sel.id)) sel = { kind: 'item', id: plan.items[0]?.id || null };
  clearTimeout(saveTimer); saveTimer = setTimeout(save, 400);
  if (!quiet) render();
  if (draw && drawn().length) { clearTimeout(drawTimer); drawTimer = setTimeout(() => redrawAll(), 450); }
}
async function save() { clearTimeout(saveTimer); try { await savePlan(plan); } catch (e) { status(`The plan could not be saved in this presentation: ${explain(e)}`, true); } }
const look = o => commit({ ...plan, look: { ...plan.look, ...o } });
const edit = (id, o) => commit({ ...plan, items: plan.items.map(i => (i.id === id ? { ...i, ...o } : i)) });
function step(from, to) { if (!from.length) return; to.push(plan); set(from.pop()); }

// ── the slides ─────────────────────────────────────────────────────────────────────────────────────────────
// One drawing job at a time. A change that arrives while one is running is drawn right after it.
async function job(name, fn) {
  if (busy) { again = again || (() => redrawAll()); await busy; return; }
  busy = (async () => { try { status(`${name}…`); await fn(); } catch (e) { console.error(e); status(explain(e), true); } })();
  await busy; busy = null;
  if (again) { const f = again; again = null; await f(); }
}
const pieces = meta => (meta.kind === 'report' ? layoutReport(plan, opts()) : layout(plan, { ...opts(), view: meta.view }));
async function drawOne(id, meta, reset) {
  if (meta.view?.lanes) meta = { ...meta, view: { ...meta.view, lanes: renames.reduce((a, [from, to]) => a.map(n => (n === from ? to : n)), meta.view.lanes) } };
  const l = pieces(meta), s = await drawSlide(id, l, { meta, font: plan.look.font, reset });
  return { ...s, tight: l.tight, meta };
}
// Swimlanes with items that no timeline slide shows, when the plan was split by swimlane
function leftOut(all) {
  const views = all.filter(s => s.meta.kind === 'timeline').map(s => s.meta.view || {});
  return views.length && views.every(v => v.lanes) ? plan.lanes.map(l => l.name).filter(n => P.drawable(plan).some(i => i.lane === n) && !views.some(v => v.lanes.includes(n))) : [];
}
function report(all) {
  const sum = k => all.reduce((n, s) => n + s[k], 0), kept = sum('kept'), off = sum('off');
  const hand = [kept && `${kept} shape${kept === 1 ? '' : 's'} kept as you changed ${kept === 1 ? 'it' : 'them'}`, off && `${off} you deleted ${off === 1 ? 'stays' : 'stay'} off`].filter(Boolean).join(', ');
  const out = leftOut(all);
  if (out.length) return status(`${out.join(', ')} ${out.length === 1 ? 'is' : 'are'} not on any slide. Use Fit to slide to split the plan again.`, true);
  status(all.some(s => s.tight) ? 'This many rows make the text small. Try Fit to slide.' : `Slide is up to date.${hand ? ` ${hand[0].toUpperCase() + hand.slice(1)}.` : ''}`);
}
function redrawAll(reset = false) {
  clearTimeout(drawTimer); drawTimer = null;
  return job('Updating the slide', async () => {
    deck = await readDeck();
    const all = [];
    for (const s of drawn()) all.push(await drawOne(s.id, { kind: s.meta.kind, view: s.meta.view }, reset));
    renames = [];
    if (all.length) report(all); else status('Not on a slide yet.');
    render();
  });
}
// The main button: refresh the timeline slides, or put the timeline on the selected slide when there is none
async function updateSlide() {
  if (!plan) return openWindow('new');
  await job('Updating the slide', async () => {
    deck = await readDeck();
    const here = deck.slides.find(s => s.id === deck.selected);
    const all = [];
    if (!drawn().some(s => s.meta.kind === 'timeline')) {
      const id = here && await isFree(here.id) ? here.id : await addSlide();   // never on top of a slide that is in use
      all.push(await drawOne(id, { kind: 'timeline', view: {} }));
      deck = await readDeck();
    }
    for (const s of drawn()) all.push(await drawOne(s.id, { kind: s.meta.kind, view: s.meta.view }));
    renames = [];
    await savePlan(plan);
    report(all); render();
  });
}
async function newSlide(meta) {
  await job('Adding a slide', async () => {
    const id = await addSlide(), s = await drawOne(id, meta);
    deck = await readDeck(); await savePlan(plan);
    report(meta.kind === 'timeline' ? [s] : []); render();
  });
}
// Fit to slide: the first view goes on the first timeline slide, the rest on slides of their own. Slides left over are kept, unlinked.
async function applyViews(views) {
  await job('Fitting the timeline', async () => {
    deck = await readDeck();
    const have = drawn().filter(s => s.meta.kind === 'timeline'), all = [];
    let first = null;
    for (let i = 0; i < views.length; i++) {
      const id = have[i] ? have[i].id : i === 0 && deck.selected && await isFree(deck.selected) ? deck.selected : await addSlide();
      first = first || id;
      all.push(await drawOne(id, { kind: 'timeline', view: views[i] }));
    }
    for (const s of have.slice(views.length)) { await drawSlide(s.id, { prims: [] }, { meta: { kind: 'timeline' }, font: plan.look.font }); await forgetSlide(s.id); }
    await selectSlide(first);
    deck = await readDeck(); await savePlan(plan);
    report(all);
    if (have.length > views.length) status(`${have.length - views.length} slide${have.length - views.length === 1 ? ' is' : 's are'} now empty of the timeline. Delete ${have.length - views.length === 1 ? 'it' : 'them'} if you don't need ${have.length - views.length === 1 ? 'it' : 'them'}.`);
    render();
  });
}

// ── windows ────────────────────────────────────────────────────────────────────────────────────────────────
const SIZES = { data: [90, 85], timeline: [85, 88], new: [70, 75], import: [75, 82], refresh: [75, 80], fit: [55, 68], report: [72, 88] };
function openWindow(view) {
  if (!plan && !['new', 'import'].includes(view)) view = 'new';
  if (dialog) { dialog.close(); dialog = null; }
  const [width, height] = SIZES[view], url = new URL(`window.html?view=${view}`, location.href).href;
  Office.context.ui.displayDialogAsync(url, { width, height, displayInIframe: true }, r => {
    if (r.status !== Office.AsyncResultStatus.Succeeded) {
      Office.addin.showAsTaskpane().catch(() => {});
      return status(r.error.code === 12007 ? 'A Lanetrace window is already open.' : r.error.code === 12009 ? 'The window was blocked. Allow pop-ups for this add-in and try again.' : `The window could not open: ${r.error.message}`, true);
    }
    const d = dialog = r.value, send = sender(m => d.messageChild(m)), take = receiver(m => onWindow(d, send, m));
    d.addEventHandler(Office.EventType.DialogMessageReceived, a => take(a.message));
    // Closed with the X: edits made in the window are kept, and Undo takes them back
    d.addEventHandler(Office.EventType.DialogEventReceived, () => { if (dialog === d) dialog = null; if (drafts.has(d)) { commit(drafts.get(d)); toast('Your edits were kept. Undo takes them back.'); } });
  });
}
const drafts = new WeakMap();
async function onWindow(d, send, m) {
  if (m.t === 'draft') { drafts.set(d, m.plan); return; }
  if (m.t === 'ready') return send({ t: 'init', plan, size: deck.size, today: today(), sel: sel.kind === 'item' ? sel.id : null });
  if (m.t === 'go') return openWindow(m.view);      // closes this window and opens another
  if (m.t === 'close' || m.t === 'apply' || m.t === 'views' || m.t === 'report') { d.close(); if (dialog === d) dialog = null; }
  if (m.t === 'apply') {
    if (m.sel) sel = { kind: 'item', id: m.sel };
    commit(m.plan, { draw: false });
    if (m.toSlide) await updateSlide(); else if (drawn().length) redrawAll(); else { showPreview = true; render(); }
  }
  if (m.t === 'views') await applyViews(m.views);
  if (m.t === 'report') {
    deck = await readDeck();
    const r = drawn().find(s => s.meta.kind === 'report');
    if (r) { await redrawAll(); await selectSlide(r.id); } else await newSlide({ kind: 'report' });
  }
}

// ── drawing the pane ───────────────────────────────────────────────────────────────────────────────────────
const TABS = [['tasks', 'task', 'Tasks'], ['milestones', 'milestone', 'Milestones'], ['lanes', 'swimlane', 'Lanes'], ['links', 'dependency', 'Links'], ['time', 'timescale', 'Timescale'], ['status', 'status', 'Status']];
const sw = (k, label) => `<button class="sw" role="switch" aria-checked="${!!plan.look[k]}" data-look="${k}" aria-label="${esc(label)}"></button>`;
const seg = (k, list, label) => `<span class="seg" role="group" aria-label="${esc(label)}">${list.map(([v, l]) => `<button data-set="${k}" data-v="${v}" aria-pressed="${plan.look[k] === v}">${l}</button>`).join('')}</span>`;
const pick = (k, list, label) => `<select data-pick="${k}" aria-label="${esc(label)}">${options(list, plan.look[k])}</select>`;
const fr = (l, c) => `<div class="fr"><span>${l}</span>${c}</div>`;
const acc = (id, title, body, head = '') => `<section class="acc${open.has(id) ? ' open' : ''}"><header><h3><button data-acc="${id}" aria-expanded="${open.has(id)}">${title}${icon('chev')}</button></h3>${head}</header><div>${body}</div></section>`;
const swatches = cur => `<div class="swatches">${COLORS.map((c, i) => `<button class="swatch" data-color="${c}" aria-pressed="${c === cur}" aria-label="${COLOR_NAMES[i]}" title="${COLOR_NAMES[i]}" style="background:${c}"></button>`).join('')}</div>`;
const field = (k, label, v, type = 'text', extra = '') => fr(label, `<input type="${type}" data-field="${k}" value="${esc(v)}" aria-label="${label}" ${extra}>`);

function details(it) {
  const point = P.isPoint(it), h = P.health(it, today());
  return field('title', 'Title', it.title) + (point ? '' : field('start', 'Start', it.start, 'date')) + field('end', point ? 'Date' : 'End', it.end, 'date') +
    field('pct', '% done', it.pct, 'number', 'min="0" max="100" step="5"') + field('owner', 'Owner', it.owner) +
    fr('Reported', `<select data-field="reported" aria-label="Reported">${options(HEALTHS.includes(it.reported) ? HEALTHS.map(v => [v, v || 'Not reported']) : [...HEALTHS.map(v => [v, v || 'Not reported']), it.reported], it.reported)}</select>`) +
    (h.disagrees ? `<div class="card warn"><b>The dates disagree</b>Reported ${esc(it.reported)}, but ${esc(h.why || h.shown.toLowerCase())}.</div>` : '');
}
const byHand = () => `<p class="hint">A shape you move, resize, recolor or retype on the slide stays that way when the plan changes.</p><button class="btn wide" data-do="resetItem">Put this item back</button><button class="btn wide" style="margin-top:6px" data-do="reset">Put everything back</button>`;
const scopes = kind => fr('Color applies to', `<span class="seg" role="group" aria-label="Color applies to">${[['one', 'This'], ['lane', 'Its lane'], ['all', 'All']].map(([v, l]) => `<button data-scope="${v}" aria-pressed="${scope === v}">${l}</button>`).join('')}</span>`);
const MARK = { diamond: '<path d="M12 4 20 12 12 20 4 12z"/>', star: '<path d="m12 3 2.6 6.2 6.700.5-5.100 4.400 1.600 6.500L12 17.100 6.200 20.600l1.600-6.500L2.700 9.700l6.700-.5z"/>', triangle: '<path d="M12 5 20 19H4z"/>', circle: '<circle cx="12" cy="12" r="7.5"/>', flag: '<path d="M6 21V4M6 4h8l4 4-4 4H6z"/>', arrow: '<path d="M5 5h8l7 7-7 7H5z"/>' };
const TIER = [['auto', 'Automatic'], ['year', 'Years'], ['quarter', 'Quarters'], ['month', 'Months'], ['week', 'Weeks'], ['none', 'None']];

const BODY = {
  tasks() {
    const it = item(), ok = it && !P.isPoint(it);
    return (ok ? acc('details', 'Details', details(it)) : `<div style="padding:10px 12px" class="hint">Choose a task above to edit it. The settings below apply to every task.</div>`) +
      acc('shape', 'Shape', (ok ? swatches(it.color || lane().color) + scopes() : '') + fr('Shape', seg('shape', [['round', 'Rounded'], ['rect', 'Square'], ['chevron', 'Arrow']], 'Shape')) + fr('Thickness', seg('thick', [['thin', 'Thin'], ['regular', 'Regular'], ['thick', 'Thick']], 'Thickness'))) +
      acc('text', 'Title', fr('Position', seg('titlePos', [['inside', 'Inside'], ['above', 'Above'], ['right', 'Beside']], 'Title position')) + fr('Font', pick('font', ['Segoe UI', 'Aptos', 'Calibri', 'Arial', 'Verdana', 'Georgia'], 'Font')) + fr('Size', pick('titleSize', [[8, '8 pt'], [9, '9 pt'], [10, '10 pt'], [11, '11 pt'], [12, '12 pt'], [14, '14 pt']], 'Title size')) + fr('Show the owner', sw('owner', 'Show the owner'))) +
      acc('dates', 'Dates', fr('Format', pick('dateFmt', Object.entries(P.DATE_FORMATS), 'Date format')) + fr('Show duration', sw('duration', 'Show duration')) + fr('Count', seg('working', [[false, 'All days'], [true, 'Weekdays']], 'Count days')), sw('dates', 'Show dates')) +
      acc('prog', 'Progress', `<p class="hint">Fills each bar to its % done.</p>` + fr('Show the number', sw('pctNum', 'Show the number')), sw('pct', 'Show progress')) +
      (ok && drawn().length ? acc('hand', 'Changed by hand', byHand()) : '');
  },
  milestones() {
    const it = item(), ok = it && P.isPoint(it);
    return (ok ? acc('details', 'Details', details(it)) + acc('mshape', 'Shape', `<div class="shapes">${P.SHAPES.map(s => `<button data-shape="${s}" aria-pressed="${P.shapeOf(it) === s}" aria-label="${s}" title="${s[0].toUpperCase() + s.slice(1)}"><i class="ic"><svg viewBox="0 0 24 24">${MARK[s]}</svg></i></button>`).join('')}</div>` + swatches(it.color || lane().color) + scopes()) : `<div style="padding:10px 12px" class="hint">Choose a milestone above to edit it. The settings below apply to every milestone.</div>`) +
      acc('msize', 'Size', fr('Marker size', seg('msSize', [['s', 'Small'], ['m', 'Medium'], ['l', 'Large']], 'Marker size'))) + (ok && drawn().length ? acc('hand', 'Changed by hand', byHand()) : '');
  },
  lanes() {
    const L = lane();
    return (L ? acc('lcolor', 'This swimlane', `<div class="fr"><span>Name</span><input type="text" data-lane="name" value="${esc(L.name)}" aria-label="Swimlane name"></div>` + swatches(L.color) + fr('Order', `<span><button class="btn" data-move="-1">Move up</button> <button class="btn" data-move="1">Move down</button></span>`)) : '') +
      acc('lrows', 'All swimlanes', fr('Header width', seg('laneW', [['s', 'Narrow'], ['m', 'Medium'], ['l', 'Wide']], 'Header width')) + fr('Row height', seg('spacing', [['n', 'Short'], ['m', 'Medium'], ['w', 'Tall']], 'Row height')) + fr('Alternate shading', sw('band', 'Alternate shading'))) +
      acc('lsub', 'Sub-swimlanes', `<p class="hint">Fill in the Sub-swimlane column to split a swimlane, for example Backend and Frontend under Engineering.</p><button class="btn" data-open="data">Edit data</button>`);
  },
  links() {
    const it = item(), list = it ? P.parseDeps(it.deps).links : [], bad = P.problems(plan).filter(p => /depends on|too early|link/.test(p.text));
    const others = plan.items.filter(i => it && i.id !== it.id && !list.some(l => l.id === i.id));
    return acc('links', 'Links', fr('Show type on the arrow', sw('depTypes', 'Show link type')) + (it ? `<h2 style="margin:8px 0 0">${esc(it.title)} follows</h2>${list.map(l => { const p = plan.items.find(i => i.id === l.id); return `<div class="linkrow"><span>${esc(p ? p.title : `Item ${l.id} (missing)`)}${l.type !== 'FS' || l.lag ? ` · ${esc(P.formatDep(l).slice(l.id.length))}` : ''}</span><button class="ib" data-unlink="${esc(l.id)}" aria-label="Remove link" title="Remove link">${icon('close')}</button></div>`; }).join('') || '<p class="hint" style="margin-top:6px">Nothing yet.</p>'}
      <div class="fr"><select data-addlink style="width:100%" aria-label="Add a link">${options([['', 'Add an item it waits for'], ...others.map(i => [i.id, i.title])], '')}</select></div>` : ''), sw('deps', 'Show links')) +
      (bad.length ? acc('lbad', `Needs attention (${bad.length})`, bad.slice(0, 12).map(b => `<div class="card warn">${esc(b.text)}.</div>`).join('')) : '');
  },
  time() {
    const L = plan.look;
    return acc('range', 'Range', `<p class="hint">Leave a date empty to fit it to the plan.</p>` + fr('From', `<input type="date" data-date="from" value="${esc(L.from)}" aria-label="From">`) + fr('To', `<input type="date" data-date="to" value="${esc(L.to)}" aria-label="To">`)) +
      acc('tiers', 'Rows', fr('Top', pick('topTier', TIER, 'Top row')) + fr('Bottom', pick('bottomTier', TIER, 'Bottom row')) + fr('Year starts in', pick('fyStart', P.MONTHS.map((m, i) => [i + 1, m]), 'Fiscal year start'))) +
      acc('today', 'Today line', fr('Shade the time already past', sw('elapsed', 'Shade elapsed time')), sw('today', 'Show today')) +
      acc('frame', 'Title and legend', fr('Title on the slide', sw('title', 'Title on the slide')) + `<div class="fr"><span>Subtitle</span><input type="text" data-plan="subtitle" value="${esc(plan.subtitle)}" aria-label="Subtitle"></div>` + fr('Legend', sw('legend', 'Legend')));
  },
  status() {
    const bad = P.drawable(plan).map(i => ({ i, h: P.health(i, today()) })).filter(o => o.h.disagrees), hit = [...P.slipImpact(plan)].filter(([, v]) => v.by).map(([id, v]) => ({ i: plan.items.find(x => x.id === id), v }));
    return acc('honest', 'Honest status', `<p class="hint">Works health out from the dates and flags it on the slide when it is worse than what was reported.</p>` + (bad.length ? `<div class="card warn"><b>${bad.length} item${bad.length === 1 ? ' disagrees' : 's disagree'}</b>${bad.slice(0, 8).map(o => `${esc(o.i.title)}: reported ${esc(o.i.reported)}, ${esc(o.h.why)}.`).join('<br>')}</div>` : '<div class="card good">No reported status is better than its dates.</div>'), sw('honest', 'Honest status')) +
      acc('base', 'Baseline', `<p class="hint">${plan.baselineDate ? `Set ${P.fmtDay(plan.baselineDate, 'mon-d-y')}. The grey mark shows where each item was planned.` : 'No baseline yet. Set one to keep today\'s dates and show later changes against them.'}</p><button class="btn" data-do="baseline">${plan.baselineDate ? 'Set a new baseline' : 'Set baseline'}</button>`, sw('base', 'Show baseline')) +
      acc('slip', 'Slip impact', `<p class="hint">Marks every item pushed by a late one before it, following the links.</p>` + (hit.length ? `<div class="card bad"><b>${hit.length} item${hit.length === 1 ? '' : 's'} pushed</b>${hit.slice(0, 8).map(o => `${esc(o.i.title)}: ${o.v.needs ? `needs to move ${o.v.days}` : `moved ${o.v.days}`} day${o.v.days === 1 ? '' : 's'}.`).join('<br>')}</div>` : `<div class="card">${plan.items.some(i => i.deps) ? 'Nothing is pushed by a slip.' : 'Link items first, so a slip can be followed.'}</div>`), sw('slip', 'Slip impact')) +
      `<div style="padding:12px"><button class="btn wide" data-open="report">${icon('report')}Status report</button></div>`;
  }
};

// Redraws wait for the current click or Tab to finish: replacing a button between mouse down and mouse up would swallow the click
let held = false, paintTimer = null;
function render() { clearTimeout(paintTimer); paintTimer = setTimeout(paint, held ? 600 : 0); }
addEventListener('pointerdown', () => { held = true; }, true);
['pointerup', 'pointercancel'].forEach(t => addEventListener(t, () => { held = false; if (paintTimer) render(); }, true));
function paint() {
  paintTimer = null;
  const app = $('#app'), scroll = $('.body')?.scrollTop || 0, focus = document.activeElement && ['data-field', 'data-date', 'data-plan', 'data-lane', 'data-look', 'data-set', 'data-pick', 'data-acc', 'data-tab', 'data-color', 'data-scope'].map(a => document.activeElement.hasAttribute?.(a) && `[${a}="${CSS.escape(document.activeElement.getAttribute(a))}"]${document.activeElement.dataset.v ? `[data-v="${document.activeElement.dataset.v}"]` : ''}`).find(Boolean);
  if (!plan) {
    app.innerHTML = `<div class="empty"><h1>Build a timeline</h1><p>It lands on your slide as PowerPoint shapes you can select, move and restyle.</p>
      <button class="btn pri wide" data-open="new">New timeline</button><button class="btn wide" data-open="import">Import from Excel or CSV</button>
      <ul><li>The plan is saved inside this presentation and sent nowhere.</li><li>Change a date and the slide follows.</li><li>Shapes you adjust by hand stay as you left them.</li></ul></div>`;
    return;
  }
  const L = lane(), it = item(), on = drawn().some(s => s.meta.kind === 'timeline'), prev = !on || showPreview, forLane = tab === 'lanes';
  const groups = plan.lanes.map(l => `<optgroup label="${esc(l.name)}">${options(plan.items.filter(i => i.lane === l.name).map(i => [i.id, i.title]), sel.id)}</optgroup>`).join('');
  app.innerHTML = `
    <div class="bar"><input class="plan" type="text" data-plan="title" value="${esc(plan.title)}" aria-label="Timeline title" title="Timeline title">
      <button class="ib" data-do="undo" aria-label="Undo" title="Undo"${undo.length ? '' : ' disabled'}>${icon('undo')}</button><button class="ib" data-do="redo" aria-label="Redo" title="Redo"${redo.length ? '' : ' disabled'}>${icon('redo')}</button></div>
    <div class="open2"><button class="btn" data-open="data">${icon('data')}Edit data</button><button class="btn" data-open="timeline">${icon('timeline')}Edit timeline</button></div>
    ${prev ? `<div class="prev" id="prev"></div>` : ''}
    <div class="ctx"><span class="dot" style="background:${forLane ? L?.color : it?.color || L?.color || '#ccc'}"></span><label>${forLane ? 'Swimlane' : 'Selected item'}<select id="pickitem">${forLane ? options(plan.lanes.map(l => l.name), L?.name) : groups || '<option>No items yet</option>'}</select></label></div>
    <div class="tabs" role="tablist">${TABS.map(([k, ic, l]) => `<button role="tab" data-tab="${k}" aria-selected="${tab === k}">${icon(ic)}${l}</button>`).join('')}</div>
    <div class="body" role="tabpanel">${BODY[tab]()}</div>
    <div class="foot"><span id="status" role="status"${said?.isError ? ' class="err"' : ''}>${esc(said?.msg || (on ? 'Saved in this presentation. The slide follows your changes.' : 'Saved in this presentation. Not on a slide yet.'))}</span><button class="btn pri" data-do="update">${on ? 'Update slide' : 'Add to slide'}</button></div>`;
  $('.body').scrollTop = scroll;
  if (prev) { const l = layout(plan, opts()); $('#prev').innerHTML = toSVG(l, { font: plan.look.font, selected: sel.kind === 'item' && sel.id, hits: l.hits }); }
  if (focus) $(focus)?.focus({ preventScroll: true });
}
function choose(id) {
  const it = plan.items.find(i => i.id === id); if (!it) return;
  sel = { kind: 'item', id };
  if (tab === 'tasks' || tab === 'milestones' || tab === 'lanes') tab = P.isPoint(it) ? 'milestones' : 'tasks';
  render();
}

// ── events ─────────────────────────────────────────────────────────────────────────────────────────────────
const DO = {
  undo: () => step(undo, redo), redo: () => step(redo, undo), update: () => updateSlide(),
  baseline: () => { commit(P.setBaseline(plan, today())); toast('Baseline set to today\'s dates'); },
  reset: () => redrawAll(true), resetItem: () => redrawAll(sel.id)
};
document.addEventListener('click', ev => {
  const q = a => ev.target.closest(`[data-${a}]`)?.dataset[a];
  let v;
  if ((v = q('open'))) return openWindow(v);
  if ((v = q('do'))) return DO[v]();
  if ((v = q('tab'))) {
    tab = v;
    if (v !== 'lanes' && sel.kind === 'lane') sel = { kind: 'item', id: (plan.items.find(i => i.lane === sel.id) || plan.items[0])?.id || null };
    const it = item(); if (v === 'tasks' && it && P.isPoint(it)) sel = { kind: 'item', id: plan.items.find(i => !P.isPoint(i))?.id || sel.id }; if (v === 'milestones' && it && !P.isPoint(it)) sel = { kind: 'item', id: plan.items.find(P.isPoint)?.id || sel.id };
    return render();
  }
  if ((v = q('acc'))) { open.has(v) ? open.delete(v) : open.add(v); return render(); }
  if ((v = q('look'))) return look({ [v]: !plan.look[v] });
  if ((v = q('set'))) { const x = ev.target.closest('[data-set]').dataset.v; return look({ [v]: x === 'true' ? true : x === 'false' ? false : x }); }
  if ((v = q('scope'))) { scope = v; return render(); }
  if ((v = q('color'))) {
    if (tab === 'lanes') return commit({ ...plan, lanes: plan.lanes.map(l => (l === lane() ? { ...l, color: v } : l)) });
    const it = item(), hit = i => (scope === 'one' ? i === it : P.isPoint(i) === P.isPoint(it) && (scope === 'all' || i.lane === it.lane));
    return commit({ ...plan, items: plan.items.map(i => (hit(i) ? { ...i, color: v } : i)) });
  }
  if ((v = q('shape'))) return edit(sel.id, { shape: v });
  if ((v = q('move'))) { const a = plan.lanes.slice(), i = a.indexOf(lane()), j = i + +v; if (j < 0 || j >= a.length) return; [a[i], a[j]] = [a[j], a[i]]; return commit({ ...plan, lanes: a }); }
  if ((v = q('unlink'))) return edit(sel.id, { deps: P.parseDeps(item().deps).links.filter(l => l.id !== v).map(P.formatDep).join(', ') });
  const g = ev.target.closest('#prev [data-id]');
  if (g) choose(g.dataset.id);
});
document.addEventListener('change', ev => {
  const e = ev.target, d = e.dataset;
  if (e.id === 'pickitem') { if (tab === 'lanes') { sel = { kind: 'lane', id: e.value }; render(); } else choose(e.value); return; }
  if (d.pick) { const v = e.value; return look({ [d.pick]: /^\d+$/.test(v) ? +v : v }); }
  if (d.date) return look({ [d.date]: e.value });
  if (d.plan) return commit({ ...plan, [d.plan]: e.value.trim() || (d.plan === 'title' ? 'New timeline' : '') });
  if ('addlink' in d && e.value) return edit(sel.id, { deps: [item().deps, e.value].filter(Boolean).join(', ') });
  if (d.lane) {
    const old = lane().name, name = e.value.trim();
    if (!name || name === old) return render();
    if (plan.lanes.some(l => l.name === name)) { status(`There is already a swimlane called ${name}.`, true); return render(); }
    sel = { kind: 'lane', id: name };
    return commit({ ...plan, lanes: plan.lanes.map(l => (l.name === old ? { ...l, name } : l)), items: plan.items.map(i => (i.lane === old ? { ...i, lane: name } : i)) });
  }
  if (d.field) {
    if ((d.field === 'start' || d.field === 'end') && !e.value) { status('A date is needed here. To remove the item, use Edit data.', true); return render(); }
    const o = { [d.field]: e.value }, it = item();
    // Moving one end past the other keeps the bar's length instead of flipping it
    if (d.field === 'start' && P.dayNum(e.value) > P.dayNum(it.end)) o.end = P.isoDay(P.dayNum(e.value) + P.dayNum(it.end) - P.dayNum(it.start));
    if (d.field === 'end' && !P.isPoint(it) && P.dayNum(e.value) < P.dayNum(it.start)) { status('The end is before the start, so the date was not changed.', true); return render(); }
    edit(it.id, o);
  }
});
document.addEventListener('keydown', ev => {
  if (ev.key === 'Enter' && ev.target.matches('input')) ev.target.blur();
  if ((ev.ctrlKey || ev.metaKey) && !ev.target.matches('input') && /^[zy]$/i.test(ev.key)) { ev.preventDefault(); (ev.key.toLowerCase() === 'y' || ev.shiftKey ? DO.redo : DO.undo)(); }
});

// ── the ribbon ─────────────────────────────────────────────────────────────────────────────────────────────
// Each name is a FunctionName in src/manifest.xml. Buttons that only change how the slide looks do it straight away.
const flip = (k, on, off) => async () => { if (!plan) return openWindow('new'); look({ [k]: !plan.look[k] }); toast(plan.look[k] ? on : off); await redrawAll(); };
const RIBBON = {
  openNew: () => openWindow('new'), openImport: () => openWindow('import'), openRefresh: () => openWindow('refresh'), openData: () => openWindow('data'), openTimeline: () => openWindow('timeline'), openReport: () => openWindow('report'), openFit: () => openWindow('fit'),
  toggleHonest: flip('honest', 'Honest status is on', 'Honest status is off'), toggleBaseline: flip('base', 'Baseline is on', 'Baseline is off'), toggleSlip: flip('slip', 'Slip impact is on', 'Slip impact is off'),
  updateSlide, newSlide: () => (plan ? newSlide({ kind: 'timeline', view: {} }) : openWindow('new')), resetLayout: () => (plan ? redrawAll(true) : openWindow('new'))
};

// Follow what is selected on the slide. PowerPoint does not document a shape-selection event, so this also looks every second.
let lastSel = '';
async function follow() {
  if (!plan || busy || dialog || document.visibilityState !== 'visible' || (document.hasFocus() && document.activeElement?.matches('input'))) return;
  let s; try { s = await readSelection(); } catch (_) { return; }
  const k = JSON.stringify(s);
  if (k === lastSel || !s) { lastSel = k; return; }
  lastSel = k;
  if (s.kind === 'item') { if (plan.items.some(i => i.id === s.id)) choose(s.id); else { const name = s.id.replace(/^lane-/, ''); if (plan.lanes.some(l => l.name === name)) { tab = 'lanes'; sel = { kind: 'lane', id: name }; render(); } } }
  if (s.kind === 'lane' && plan.lanes.some(l => l.name === s.id)) { tab = 'lanes'; sel = { kind: 'lane', id: s.id }; render(); }
  if (s.kind === 'timescale') { tab = 'time'; render(); }
}

Office.onReady(async info => {
  if (info.host !== Office.HostType.PowerPoint) { $('#app').innerHTML = '<div class="empty"><h1>Lanetrace for PowerPoint</h1><p>This page is the add-in\'s pane. Open it from the Lanetrace tab in PowerPoint.</p></div>'; return; }
  Object.entries(RIBBON).forEach(([name, fn]) => Office.actions?.associate(name, async ev => { try { await start; await fn(); } catch (e) { status(explain(e), true); } finally { ev?.completed?.(); } }));
  const start = (async () => {
    if (!supports('1.5')) { $('#app').innerHTML = '<div class="empty"><h1>PowerPoint needs an update</h1><p>Lanetrace draws with PowerPoint features from version 2208 or later. PowerPoint for the web always has them.</p></div>'; throw new Error('This version of PowerPoint is too old for Lanetrace.'); }
    try { plan = await loadPlan(); } catch (e) { render(); toast(explain(e), true); throw e; }
    if (plan) sel = { kind: 'item', id: plan.items[0]?.id || null };
    try { deck = await readDeck(); } catch (e) { console.error(e); }
    render();
  })();
  await start;
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => follow(), () => {});
  setInterval(follow, 1000);
  window.LANETRACE = { ready: true, get plan() { return plan; }, get busy() { return !!busy; }, get deck() { return deck; }, get idle() { return !busy && !paintTimer && !drawTimer; } };   // read by tests
});
