// The add-in's windows: edit data, edit timeline, new, import, refresh, fit to slide, status report.
// A window cannot touch the presentation. It gets the plan from the pane and sends back what to do.
import * as P from '../core/plan.js';
import { layout, splitByLane } from '../core/layout.js';
import { layoutReport, reportText } from '../core/report.js';
import { toSVG } from '../core/svg.js';
import { MAP_FIELDS, bestSheet, fromClipboard, readFile, readTable, toPlan, writeXlsx } from '../core/files.js';
import { $, $$, HEALTHS, esc, icon, measurer, options, receiver, sender, toast } from './common.js';

let plan, today, size, sel, undo = [], redo = [], draftTimer;
const view = new URLSearchParams(location.search).get('view'), post = sender(m => Office.context.ui.messageParent(m)), app = $('#app');
const opts = () => ({ ...size, today, measure: measurer((plan || { look: P.LOOK }).look.font) });
const item = () => plan.items.find(i => i.id === sel);
const draw = (p, v) => toSVG(layout(p, { ...opts(), view: v }), { font: p.look.font });
const count = (n, one) => `${n} ${one}${n === 1 ? '' : 's'}`;

const tbb = (id, ic, label) => `<button class="tbb" data-do="${id}">${icon(ic)}${label}</button>`, sep = '<span class="sep"></span>';
const tabs = on => `<div class="wtabs" role="tablist"><button role="tab" data-do="toData" aria-selected="${on === 'data'}">Data</button><button role="tab" data-do="toTimeline" aria-selected="${on === 'timeline'}">Timeline</button></div>`;
const shell = (title, sub, body, foot, bar = '') => { app.innerHTML = `<div class="wh"><h1>${title}</h1>${sub.startsWith('<') ? sub : `<span class="sub">${sub}</span>`}</div>${bar ? `<div class="tb">${bar}</div>` : ''}<div class="wb">${body}</div><div class="wf">${foot}</div>`; };
const foot = (label, { off, note = '' } = {}) => `<span class="note" id="note">${note}</span><button class="btn" data-do="close">Cancel</button><button class="btn pri" data-do="ok"${off ? ' disabled' : ''}>${label}</button>`;

function change(next) { undo.push(plan); if (undo.length > 60) undo.shift(); redo = []; setPlan(next); }
// The pane keeps a draft, so closing the window with its X does not lose the edits
function setPlan(next) { plan = P.normalize(next); clearTimeout(draftTimer); draftTimer = setTimeout(() => post({ t: 'draft', plan }), 500); }
const back = (from, to, then) => { if (!from.length) return toast('Nothing to undo'); to.push(plan); setPlan(from.pop()); then(); };
function apply(o) { clearTimeout(draftTimer); post({ t: 'apply', plan, sel, ...o }); }
const without = gone => ({ ...plan, items: plan.items.filter(i => !gone.has(i.id)).map(i => ({ ...i, deps: P.parseDeps(i.deps).links.filter(d => !gone.has(d.id)).map(P.formatDep).join(', ') })) });

function save(bytes, name) {
  const a = Object.assign(document.createElement('a'), { href: URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })), download: name });
  document.body.appendChild(a); a.click(); a.remove();
}
function ask(title, body, ok) {
  return new Promise(done => {
    const d = document.createElement('div'); d.className = 'ask';
    d.innerHTML = `<form role="dialog" aria-modal="true" aria-label="${esc(title)}"><h2>${esc(title)}</h2>${body}<div class="acts"><button type="button" class="btn">Cancel</button><button class="btn pri">${ok}</button></div></form>`;
    document.body.appendChild(d);
    const end = v => { d.remove(); done(v); };
    $('button[type=button]', d).onclick = () => end(null);
    $('form', d).onsubmit = e => { e.preventDefault(); end($('input,textarea', d).value); };
    d.onkeydown = e => { if (e.key === 'Escape') { e.stopPropagation(); end(null); } };
    $('input,textarea', d).focus();
  });
}
function addItem(type, lane) {
  const id = P.nextId(plan), at = item(), L = lane || at?.lane || plan.lanes[0]?.name || 'General', point = type === 'Milestone';
  const it = { id, lane: L, sub: at?.lane === L ? at.sub : '', title: point ? 'New milestone' : 'New task', type, start: point ? '' : today, end: P.isoDay(P.dayNum(today) + (point ? 0 : 13)), pct: 0 };
  const items = plan.items.slice(); items.splice(at && at.lane === L ? items.indexOf(at) + 1 : items.length, 0, it);
  sel = id; change({ ...plan, items });
}
const DO = { close: () => { clearTimeout(draftTimer); post({ t: 'close' }); } };

// ── edit data ──────────────────────────────────────────────────────────────────────────────────────────────
const checked = new Set(); let find = '';
const COLS = [['title', 'Title', 210], ['lane', 'Swimlane', 125], ['sub', 'Sub-swimlane', 100], ['type', 'Type', 98], ['start', 'Start', 124], ['end', 'End', 124], ['pct', '% done', 62], ['owner', 'Owner', 115], ['reported', 'Reported', 104], ['deps', 'Depends on', 92]];
function rowHtml(i, issues) {
  const point = P.isPoint(i), v = P.variance(i), bad = issues.filter(p => p.id === i.id && !/no date/.test(p.text)).map(p => p.text).join('. ');
  const cell = ([k, label]) => {
    const a = `data-id="${esc(i.id)}" data-f="${k}" aria-label="${label}, ${esc(i.title)}"`;
    if (k === 'type') return `<td><select ${a}>${options(P.TYPES, i.type)}</select></td>`;
    if (k === 'reported') return `<td><select ${a}>${options([...new Set([...HEALTHS, i.reported])].map(h => [h, h || '–']), i.reported)}</select></td>`;
    if (k === 'start' && point) return '<td class="ro"></td>';
    const type = k === 'start' || k === 'end' ? 'date' : k === 'pct' ? 'number' : 'text';
    return `<td${k === 'deps' && bad ? ` class="badd" title="${esc(bad)}"` : ''}><input type="${type}" ${a} value="${esc(i[k])}"${k === 'lane' ? ' list="lanes"' : ''}${k === 'pct' ? ' min="0" max="100" step="5" class="num"' : ''}></td>`;
  };
  const moved = v ? `<span style="color:var(--${v > 0 ? 'red' : 'green'})">${v > 0 ? '+' : ''}${v} d</span>` : v === 0 ? 'On plan' : '';
  return `<tr data-row="${esc(i.id)}" class="${i.id === sel ? 'cur ' : ''}${i.shown ? '' : 'off'}"><td><input type="checkbox" data-check="${esc(i.id)}"${checked.has(i.id) ? ' checked' : ''} aria-label="Select ${esc(i.title)}"></td><td class="ro">${esc(i.id)}</td>${COLS.map(cell).join('')}<td class="ro">${moved}</td></tr>`;
}
function grid() {
  const hit = i => !find || [i.title, i.lane, i.owner, i.sub].join(' ').toLowerCase().includes(find), top = $('.wb').scrollTop, left = $('.wb').scrollLeft, at = document.activeElement?.dataset, issues = P.problems(plan);
  const focus = at?.f && `[data-id="${CSS.escape(at.id)}"][data-f="${at.f}"]`;
  const lanes = plan.lanes.map(l => {
    const its = plan.items.filter(i => i.lane === l.name && hit(i));
    return find && !its.length ? '' : `<tr class="g"><td colspan="13"><span class="lc" style="background:${l.color}"></span>${esc(l.name)}<small>${count(its.length, 'item')}</small><button class="btn" data-add="${esc(l.name)}">Add task</button></td></tr>${its.map(i => rowHtml(i, issues)).join('')}`;
  });
  $('#grid').innerHTML = `<datalist id="lanes">${plan.lanes.map(l => `<option value="${esc(l.name)}">`).join('')}</datalist>
    <table class="grid"><thead><tr><th><input type="checkbox" data-do="all" aria-label="Select all rows" style="width:16px;height:16px;margin:0"></th><th>ID</th>${COLS.map(c => `<th style="min-width:${c[2]}px">${c[1]}</th>`).join('')}<th>Baseline</th></tr></thead><tbody>${lanes.join('')}</tbody></table>
    ${plan.items.length ? '' : '<p class="hint" style="padding:18px">Nothing here yet. Add a task, or copy rows in Excel and choose Paste from Excel.</p>'}`;
  $('.wb').scrollTop = top; $('.wb').scrollLeft = left;
  if (focus) $(focus)?.focus({ preventScroll: true });
  note(issues);
}
function note(bad = P.problems(plan)) {
  $('#note').className = bad.length ? 'note warn' : 'note';
  $('#note').textContent = bad.length ? `${bad[0].text}.${bad.length > 1 ? ` ${bad.length - 1} more to check.` : ''}` : `${count(plan.items.length, 'item')} in ${count(plan.lanes.length, 'swimlane')}`;
}
const picked = () => new Set(checked.size ? plan.items.filter(i => checked.has(i.id)).map(i => i.id) : item() ? [sel] : []);

const VIEWS = {
  data() {
    shell('Edit data', tabs('data'), '<div id="grid"></div>', foot('Save'), tbb('addTask', 'plus', 'Task') + tbb('addMs', 'milestone', 'Milestone') + sep + tbb('dup', 'dup', 'Duplicate') + tbb('hide', 'hide', 'Hide or show') + tbb('del', 'trash', 'Delete') + sep +
      tbb('shift', 'timescale', 'Shift dates') + tbb('paste', 'import', 'Paste from Excel') + tbb('xlsx', 'data', 'Save as Excel') + sep + tbb('undo', 'undo', 'Undo') + '<input type="search" id="find" placeholder="Find" aria-label="Find items">');
    find = ''; grid();
    const focusTitle = () => { grid(); $(`[data-id="${CSS.escape(sel)}"][data-f="title"]`)?.select(); };
    const many = f => async () => { const ids = picked(); if (!ids.size) return toast('Select a row first'); await f(ids); grid(); };
    Object.assign(DO, {
      addTask: () => { addItem('Task'); focusTitle(); }, addMs: () => { addItem('Milestone'); focusTitle(); }, undo: () => back(undo, redo, grid),
      dup: many(ids => { let n = +P.nextId(plan); change({ ...plan, items: plan.items.flatMap(i => (ids.has(i.id) ? [i, { ...i, id: String(n++), title: `${i.title} (copy)` }] : [i])) }); }),
      hide: many(ids => { const show = plan.items.filter(i => ids.has(i.id)).every(i => !i.shown); change({ ...plan, items: plan.items.map(i => (ids.has(i.id) ? { ...i, shown: show } : i)) }); toast(show ? 'Shown on the slide' : 'Kept in the data, hidden on the slide'); }),
      del: many(ids => { change(without(ids)); checked.clear(); sel = plan.items[0]?.id; toast(`${count(ids.size, 'item')} deleted. Undo brings ${ids.size === 1 ? 'it' : 'them'} back.`); }),
      shift: many(async ids => { const v = parseInt(await ask(`Shift ${count(ids.size, 'item')}`, '<p class="hint">Days to move. Use a minus sign to move earlier.</p><input type="number" value="7" style="width:120px" aria-label="Days">', 'Shift')); if (v) change({ ...plan, items: plan.items.map(i => (ids.has(i.id) ? P.shiftDates([i], v)[0] : i)) }); }),
      paste: async () => {
        const v = await ask('Paste from Excel', '<p class="hint">Copy rows in Excel with their header row, then paste them here. Without headers, columns are read as title, swimlane, start, end, % done and owner.</p><textarea aria-label="Pasted rows"></textarea>', 'Add rows');
        if (!v?.trim()) return;
        const rows = fromClipboard(v); if (!rows.length) return toast('No rows with a title were found', true);
        let n = +P.nextId(plan); const to = new Map(rows.map(r => [r.id, String(n++)]));
        change({ ...plan, items: [...plan.items, ...rows.map(r => ({ ...r, id: to.get(r.id), deps: P.parseDeps(r.deps).links.map(l => P.formatDep({ ...l, id: to.get(l.id) || l.id })).join(', ') }))] });
        grid(); toast(`${count(rows.length, 'row')} added`);
      },
      xlsx: () => save(writeXlsx(plan), `${plan.title.replace(/[\\/:*?"<>|]+/g, ' ').trim() || 'Timeline'}.xlsx`),
      all: () => { const all = checked.size < plan.items.length; checked.clear(); if (all) plan.items.forEach(i => checked.add(i.id)); grid(); },
      toData: () => {}, toTimeline: () => VIEWS.timeline(), ok: () => apply()
    });
    $('#find').oninput = e => { find = e.target.value.trim().toLowerCase(); grid(); };
    const g = $('#grid');
    g.addEventListener('focusin', e => { const r = e.target.closest('[data-row]'); if (!r) return; sel = r.dataset.row; $$('tr.cur').forEach(t => t.classList.remove('cur')); r.classList.add('cur'); });
    g.onclick = e => { const a = e.target.closest('[data-add]'); if (a) { addItem('Task', a.dataset.add); focusTitle(); } };
    g.onkeydown = e => { const f = e.target.dataset.f; if (!f || e.key !== 'Enter') return; e.preventDefault(); const list = $$(`#grid [data-f="${f}"]`), n = list[list.indexOf(e.target) + (e.shiftKey ? -1 : 1)]; n ? n.focus() : e.target.blur(); };
    g.onchange = e => {
      const { id, f, check } = e.target.dataset;
      if (check) { e.target.checked ? checked.add(check) : checked.delete(check); return; }
      if (!f) return;
      const was = plan.items.find(i => i.id === id), v = e.target.value, o = { [f]: v };
      if (v && !P.isPoint(was) && f === 'start' && P.dayNum(v) > P.dayNum(was.end)) o.end = P.isoDay(P.dayNum(v) + P.dayNum(was.end) - P.dayNum(was.start));
      if (v && !P.isPoint(was) && f === 'end' && P.dayNum(v) < P.dayNum(was.start)) { toast('The end is before the start, so it was not changed', true); e.target.value = was.end; return; }
      if (f === 'type' && P.isPoint({ type: v }) !== P.isPoint(was)) o.start = P.isPoint(was) && was.end ? P.isoDay(P.dayNum(was.end) - 13) : '';
      change({ ...plan, items: plan.items.map(i => (i.id === id ? { ...i, ...o } : i)) });
      // Only this row is refreshed, so the cell you move to keeps the cursor. A new swimlane or type rebuilds the grid.
      if (f === 'lane' || f === 'type') return setTimeout(grid);
      const now = plan.items.find(i => i.id === id), tr = e.target.closest('tr'), fresh = document.createElement('tbody'); fresh.innerHTML = rowHtml(now, P.problems(plan));
      $$('[data-f]', tr).forEach(c => { if (c !== document.activeElement || c === e.target) c.value = now[c.dataset.f]; });
      tr.lastElementChild.innerHTML = $('tr', fresh).lastElementChild.innerHTML;
      const d = $('[data-f=deps]', tr).parentElement, fd = $('[data-f=deps]', fresh).parentElement; d.className = fd.className; d.title = fd.title;
      note();
    };
  },

  // ── edit timeline ────────────────────────────────────────────────────────────────────────────────────────
  timeline() {
    shell('Edit timeline', tabs('timeline'), '<div class="stage"><div class="sl" id="sl" tabindex="0" aria-label="Timeline. Click an item, then use the arrow keys to move it by a day."></div></div>', foot('Save'),
      tbb('addTask', 'plus', 'Task') + tbb('addMs', 'milestone', 'Milestone') + tbb('del', 'trash', 'Delete') + sep + tbb('undo', 'undo', 'Undo') + tbb('redo', 'redo', 'Redo') + sep +
      '<label class="tbb"><span>Snap to</span><select id="snap"><option value="1">Days</option><option value="7">Weeks</option></select></label><label class="tbb"><input type="checkbox" id="chain" checked> Move linked items too</label>');
    const el = $('#sl'); el.style.setProperty('--ratio', size.width / size.height);
    let L, drag = null, downAt = -1e9;
    const info = () => { const i = item(); $('#note').textContent = i ? `${i.title} · ${P.isPoint(i) ? P.fmtDay(i.end, 'mon-d-y') : `${P.fmtDay(i.start)} – ${P.fmtDay(i.end, 'mon-d-y')} · ${P.fmtDuration(i.start, i.end)}`} · ${i.lane}` : 'Drag an item to move it, or drag its edge to change its length. Double-click to rename.'; };
    const show = (p = plan) => { L = layout(p, opts()); el.innerHTML = toSVG(L, { font: p.look.font, selected: sel, hits: L.hits }) + (drag?.tip ? `<div class="tip" style="${drag.tip.at}">${esc(drag.tip.text)}</div>` : ''); if (!drag) info(); };
    // Everything that follows an item through its links
    const followers = id => { const out = new Set(), go = x => plan.items.forEach(i => { if (!out.has(i.id) && i.id !== id && P.parseDeps(i.deps).links.some(l => l.id === x)) { out.add(i.id); go(i.id); } }); go(id); return out; };
    const moved = (how, n, lane, chain) => plan.items.map(i => {
      if (i.id !== sel) return how !== 'start' && n && $('#chain').checked && chain.has(i.id) && i.pct < 100 ? P.shiftDates([i], n)[0] : i;
      const s = P.dayNum(i.start), e = P.dayNum(i.end);
      if (how === 'start') return { ...i, start: P.isoDay(Math.min(e, s + n)) };
      if (how === 'end') return { ...i, end: P.isoDay(Math.max(s, e + n)) };
      return { ...P.shiftDates([i], n)[0], lane: lane || i.lane, sub: lane && lane !== i.lane ? '' : i.sub };
    });
    const at = ev => { const b = el.getBoundingClientRect(), k = size.width / b.width; return { x: (ev.clientX - b.left) * k, y: (ev.clientY - b.top) * k, k }; };
    const grip = (ev, p) => {                       // which part of which item is under the pointer
      const id = ev.target.closest('[data-id]')?.dataset.id, i = plan.items.find(x => x.id === id), h = L.hits.find(x => x.id === id), e = 6 * p.k;
      return !i || !h ? null : { id, how: P.isPoint(i) || h.w < e * 3 ? 'move' : Math.abs(p.x - h.x - h.w) < e ? 'end' : Math.abs(p.x - h.x) < e ? 'start' : 'move' };
    };
    el.onpointerdown = ev => {
      if (ev.target.closest('.ren') || ev.button) return;
      const p = at(ev), g = grip(ev, p);
      if (!g) { sel = null; show(); return; }
      const again = sel === g.id && ev.timeStamp - downAt < 450;   // the browser's own dblclick is lost, because a click redraws the item
      sel = g.id; downAt = ev.timeStamp;
      drag = { ...p, again, how: g.how, px: L.chart.px, lanes: L.chart.lanes, n: 0, lane: item().lane, chain: followers(sel), look: { ...plan.look, from: P.isoDay(L.chart.t0), to: P.isoDay(L.chart.t1 - 1) } };   // the timescale holds still while dragging
      el.setPointerCapture(ev.pointerId); show();
    };
    el.onpointermove = ev => {
      const p = at(ev);
      if (!drag) { const g = grip(ev, p); el.style.cursor = !g ? '' : g.how === 'move' ? 'grab' : 'ew-resize'; return; }
      const i = item(), from = P.dayNum(drag.how === 'end' || P.isPoint(i) ? i.end : i.start);
      let n = Math.abs(p.x - drag.x) < 3 ? 0 : Math.round((p.x - drag.x) / drag.px);
      if ($('#snap').value === '7' && n) { const t = from + n, m = t - ((P.ymd(t).wd + 6) % 7); n = (t - m > 3 ? m + 7 : m) - from - (drag.how === 'end' ? 3 : 0); }   // starts on Mondays, ends on Fridays
      const over = drag.how === 'move' && Math.abs(p.y - drag.y) > 10 && drag.lanes.find(l => p.y >= l.y && p.y <= l.y + l.h);
      drag.n = n; drag.lane = over ? over.name : i.lane;
      const items = moved(drag.how, n, drag.lane, drag.chain), now = items.find(x => x.id === sel), b = el.getBoundingClientRect();
      drag.tip = { text: (P.isPoint(now) ? P.fmtDay(now.end, 'mon-d-y') : `${P.fmtDay(now.start)} – ${P.fmtDay(now.end)} · ${P.fmtDuration(now.start, now.end)}`) + (drag.lane !== i.lane ? ` · ${drag.lane}` : ''), at: `left:${Math.min(ev.clientX - b.left + 14, b.width - 200)}px;top:${Math.max(0, ev.clientY - b.top - 32)}px` };
      show({ ...plan, items, look: drag.look });
    };
    el.onpointerup = el.onpointercancel = ev => {
      if (!drag) return;
      const d = drag, changed = ev.type === 'pointerup' && (d.n || d.lane !== item().lane); drag = null;
      if (changed) change({ ...plan, items: moved(d.how, d.n, d.lane, d.chain) });
      show();
      if (!changed && d.again) rename();
    };
    const rename = () => {
      const h = L.hits.find(x => x.id === sel), k = el.getBoundingClientRect().width / size.width, box = Object.assign(document.createElement('input'), { type: 'text', className: 'ren', value: item().title });
      box.setAttribute('aria-label', 'Title'); box.style.left = `${h.x * k}px`; box.style.top = `${(h.y + h.h / 2) * k - 13}px`; el.appendChild(box); box.select();
      let done = false;
      const end = keep => { if (done) return; done = true; const v = box.value.trim(); if (keep && v && v !== item().title) change({ ...plan, items: plan.items.map(i => (i.id === sel ? { ...i, title: v } : i)) }); show(); };
      box.onblur = () => end(true);
      box.onkeydown = e => { e.stopPropagation(); if (e.key === 'Enter') end(true); if (e.key === 'Escape') end(false); };
    };
    el.onkeydown = ev => {
      if (!item()) return;
      const n = { ArrowLeft: -1, ArrowRight: 1 }[ev.key];
      if (n) { ev.preventDefault(); change({ ...plan, items: moved(ev.shiftKey && !P.isPoint(item()) ? 'end' : 'move', n * +$('#snap').value, null, followers(sel)) }); show(); }
      if (ev.key === 'Delete') DO.del();
    };
    Object.assign(DO, {
      addTask: () => { addItem('Task'); show(); }, addMs: () => { addItem('Milestone'); show(); }, undo: () => back(undo, redo, show), redo: () => back(redo, undo, show),
      del: () => { if (!item()) return toast('Click an item first'); const id = sel; sel = null; change(without(new Set([id]))); show(); toast('Deleted. Undo brings it back.'); },
      toData: () => VIEWS.data(), toTimeline: () => {}, ok: () => apply()
    });
    show();
  },

  // ── new ──────────────────────────────────────────────────────────────────────────────────────────────────
  new() {
    shell('New timeline', 'Pick a starting point. Its dates sit around today.', `<div style="padding:16px 18px"><div class="gal">${P.TEMPLATES.map(([k, n, d]) => `<button class="tpl" data-tpl="${k}">${draw(P.template(k, today))}<b>${n}</b><small>${d}</small></button>`).join('')}</div></div>`,
      `<span class="note">${plan?.items.length ? 'A new timeline replaces the one in this presentation. Undo in the pane brings it back.' : ''}</span><button class="btn" data-do="toImport">${icon('import')}Import a file</button><button class="btn" data-do="close">Cancel</button>`);
    DO.toImport = () => post({ t: 'go', view: 'import' });
    $('.gal').onclick = e => {
      const k = e.target.closest('[data-tpl]')?.dataset.tpl; if (!k) return;
      plan = P.template(k, today, plan ? { font: plan.look.font } : {}); sel = plan.items[0]?.id;
      if (k === 'blank') VIEWS.data(); else apply({ toSlide: true });
    };
  },

  // ── import ───────────────────────────────────────────────────────────────────────────────────────────────
  import() {
    shell('Import a plan', 'From an Excel workbook or a CSV file', `<div style="padding:16px 18px">${drop('Choose a file')}
      <h2 style="margin-top:20px">Getting the file from your tool</h2><table class="how">${GUIDES.map(([t, d]) => `<tr><td>${t}</td><td>${d}</td></tr>`).join('')}</table>
      <p class="hint" style="margin-top:10px">Lanetrace reads the file on this computer and does not sign in to these tools. When the plan changes, export again and choose Refresh.</p></div>`,
      '<span class="note"></span><button class="btn" data-do="close">Cancel</button>');
    wireDrop(mapColumns);
  },

  // ── refresh ──────────────────────────────────────────────────────────────────────────────────────────────
  refresh() {
    const s = plan.source;
    shell('Refresh from a file', s ? `Last read from ${esc(s.file)} on ${P.fmtDay(s.when, 'mon-d-y')}` : 'Bring in new dates and progress', `<div style="padding:16px 18px">${drop(s ? `Choose the latest ${esc(s.file)}` : 'Choose the updated file')}<p class="hint" style="margin-top:14px">You see every change before anything moves. Colors, shapes and settings stay as they are.</p></div>`,
      '<span class="note"></span><button class="btn" data-do="close">Cancel</button>');
    wireDrop(async file => review(await load(file, s)));
  },

  // ── fit to slide ─────────────────────────────────────────────────────────────────────────────────────────
  fit() {
    const whole = layout(plan, opts()), split = splitByLane(plan, opts()), t = P.dayNum(today);
    let pick = whole.tight ? (split.length > 1 ? 'split' : 'roll') : 'one', from = P.isoDay(t - 30), to = P.isoDay(t + 90);
    const views = () => ({ one: [{}], split, dates: [{ from, to }], roll: [{ rollup: true }] }[pick]);
    const CHOICES = [['one', 'Everything on one slide', whole.tight ? `${whole.rows} rows. The text drops to 8 pt, which is hard to read in a meeting.` : `${whole.rows} rows fit at a readable size.`],
      ['split', 'Split by swimlane', split.length > 1 ? `${split.length} slides with the same timescale, so they can be compared.` : 'This plan fits on one slide, so there is nothing to split.'],
      ['dates', 'Only a date range', 'Items outside the range are left off this slide.'], ['roll', 'Roll up', 'One summary bar per swimlane, with every milestone kept.']];
    const paint = () => {
      const v = views();
      shell('Fit to slide', count(P.drawable(plan).length, 'item'), `<div class="two"><div class="side" style="border:0;border-right:1px solid var(--stroke)">${CHOICES.map(([k, n, d]) => `<label class="pick"><input type="radio" name="fit" value="${k}"${k === pick ? ' checked' : ''}${k === 'split' && split.length < 2 ? ' disabled' : ''}><span><b>${n}</b><small>${d}</small></span></label>`).join('')}
        ${pick === 'dates' ? `<div class="fr"><span>From</span><input type="date" id="from" value="${from}" aria-label="From"></div><div class="fr"><span>To</span><input type="date" id="to" value="${to}" aria-label="To"></div>` : ''}</div>
        <div class="main">${v.map((x, i) => `${v.length > 1 ? `<p class="hint">Slide ${i + 1}: ${esc(x.lanes.join(', '))}</p>` : ''}<div class="prev" style="margin:0 0 14px">${draw(plan, x)}</div>`).join('')}</div></div>`, foot(v.length > 1 ? `Make ${v.length} slides` : 'Use this'));
      $('.side').onchange = e => {
        if (e.target.name === 'fit') pick = e.target.value;
        else if (e.target.value) { if (e.target.id === 'from') from = e.target.value; else to = e.target.value; if (P.dayNum(from) > P.dayNum(to)) [from, to] = [to, from]; }
        setTimeout(paint);
      };
    };
    DO.ok = () => post({ t: 'views', views: views() });
    paint();
  },

  // ── status report ────────────────────────────────────────────────────────────────────────────────────────
  report() {
    const text = reportText(plan, today);
    shell('Status report', `As of ${P.fmtDay(today, 'mon-d-y')}`, `<div class="two"><div class="main"><div class="prev" style="margin:0">${toSVG(layoutReport(plan, opts()), { font: plan.look.font })}</div></div>
      <div class="side"><h2>As text</h2><textarea id="txt" readonly aria-label="Report as text" style="width:100%;height:calc(100% - 78px);min-height:220px;padding:10px">${esc(text)}</textarea><button class="btn" data-do="copy" style="margin-top:8px">${icon('dup')}Copy text</button></div></div>`,
      foot('Add to the deck', { note: 'Every figure comes from the plan.' }));
    DO.ok = () => post({ t: 'report' });
    DO.copy = async () => { try { await navigator.clipboard.writeText(text); } catch (_) { $('#txt').select(); document.execCommand('copy'); } toast('Copied'); };
  }
};

// ── files ──────────────────────────────────────────────────────────────────────────────────────────────────
const GUIDES = [['Microsoft Planner', 'Open the plan, then its options menu and Export plan to Excel.'], ['Microsoft Project', 'File, Save As, Excel Workbook.'], ['Jira', 'Open the filter or search, then Export and CSV.'], ['Linear', 'Export the issues as CSV.'], ['Notion', 'Open the database, then the ••• menu and Export, as Markdown and CSV.'],
  ['ClickUp', 'Open the list view, then export the view as CSV or Excel.'], ['Asana', 'Open the project menu, then Export and CSV.'], ['monday.com', 'Open the board menu, then export the board to Excel.'], ['Smartsheet', 'File, Export, Export to Microsoft Excel.'], ['Anything else', 'Any sheet with a title and a date in each row works.']];
const drop = label => `<div class="drop" id="drop"><button class="btn pri" id="choose">${icon('import')}${label}</button><br>or drop an .xlsx or .csv file here<input type="file" id="file" accept=".xlsx,.xlsm,.csv,.txt" hidden></div>`;
function wireDrop(use) {
  const go = async f => { if (!f) return; try { await use(f); } catch (e) { console.warn(e); toast(e.message, true); } }, d = $('#drop');
  $('#choose').onclick = () => $('#file').click();
  $('#file').onchange = e => go(e.target.files[0]);
  d.ondragover = e => { e.preventDefault(); d.classList.add('on'); };
  d.ondragleave = () => d.classList.remove('on');
  d.ondrop = e => { e.preventDefault(); d.classList.remove('on'); go(e.dataTransfer.files[0]); };
}
// Reads a file with the sheet and columns remembered from last time, when they are still there
async function load(file, src) {
  const sheets = await readFile(file); if (!sheets.length) throw new Error('This file has no rows.');
  const sheet = sheets.find(s => s.name === src?.sheet) || bestSheet(sheets), table = readTable(sheet), map = { ...table.map };
  if (src) Object.entries(src.map).forEach(([f, name]) => { if (name === 'outline') map[f] = name; else if (name === '') delete map[f]; else { const c = table.cols.find(c => c.name === name); if (c) map[f] = c.i; } });
  return { file: file.name, sheets, sheet, table, map, skipDone: !!src?.skipDone };
}
const sourceOf = s => ({ file: s.file, sheet: s.sheet.name, when: today, skipDone: s.skipDone, map: Object.fromEntries(MAP_FIELDS.map(([f]) => [f, s.map[f] === 'outline' ? 'outline' : s.table.cols.find(c => c.i === s.map[f])?.name || ''])) });
const SHOWN = ['title', 'lane', 'start', 'end', 'pct', 'status', 'owner', 'deps', 'reported', 'type', 'id'];

async function mapColumns(file) {
  const s = await load(file); let title = file.name.replace(/\.[^.]+$/, '').replace(/[_-]+/g, ' ');
  const paint = () => {
    const ready = s.map.title != null && (s.map.end != null || s.map.start != null), r = ready ? toPlan(s.table, s.map, { title, skipDone: s.skipDone }) : null, its = r?.plan.items || [];
    const extra = MAP_FIELDS.map(f => f[0]).filter(f => !SHOWN.includes(f) && s.map[f] != null), indents = s.table.rows.some(x => x.level);
    const row = f => { const label = MAP_FIELDS.find(x => x[0] === f)[1]; return `<tr><td>${label}</td><td><select data-map="${f}" aria-label="${label}">${options([['', 'Not in the file'], ...(f === 'lane' && indents ? [['outline', 'From the indent levels']] : []), ...s.table.cols.map(c => [c.i, c.name])], s.map[f] ?? '')}</select></td></tr>`; };
    const day = d => P.fmtDay(d, 'mon-d-y');
    const left = !r ? '<div class="card warn"><b>Pick the columns</b>Lanetrace needs a title and at least one date column. Choose them on the right.</div>' :
      `<div class="prev" style="margin:0 0 14px">${draw(r.plan)}</div>${r.notes.map(n => `<div class="card warn">${esc(n)}</div>`).join('')}<h2 style="margin-top:14px">First rows</h2>
       <table class="mini"><tr><th>Title</th><th>Swimlane</th><th>Start</th><th>End</th><th>% done</th><th>Owner</th></tr>${its.slice(0, 8).map(i => `<tr><td>${esc(i.title)}</td><td>${esc(i.lane)}</td><td>${day(i.start)}</td><td>${day(i.end)}</td><td>${i.pct}</td><td>${esc(i.owner)}</td></tr>`).join('')}</table>`;
    shell('Import a plan', esc(s.file), `<div class="two"><div class="main">${left}</div><div class="side"><h2>Timeline</h2><div class="fr"><span>Title</span><input type="text" id="ttl" value="${esc(title)}" aria-label="Title"></div>
      ${s.sheets.length > 1 ? `<div class="fr"><span>Sheet</span><select id="sheet" aria-label="Sheet">${options(s.sheets.map(x => x.name), s.sheet.name)}</select></div>` : ''}
      <div class="fr"><span>Leave out finished items</span><button class="sw" role="switch" id="skip" aria-checked="${s.skipDone}" aria-label="Leave out finished items"></button></div>
      <h2 style="margin-top:14px">Columns</h2><table class="map">${[...SHOWN, ...extra].map(row).join('')}</table></div></div>`,
      foot('Import', { off: !its.length, note: r ? `${count(its.length, 'item')} in ${count(r.plan.lanes.length, 'swimlane')}.${plan?.items.length ? ' This replaces the timeline in this presentation.' : ''}` : '' }));
    $('.side').onchange = e => {
      const f = e.target.dataset.map, v = e.target.value;
      if (f) { if (v === '') delete s.map[f]; else s.map[f] = v === 'outline' ? v : +v; }
      if (e.target.id === 'ttl') { title = v; return; }
      if (e.target.id === 'sheet') { s.sheet = s.sheets.find(x => x.name === v); s.table = readTable(s.sheet); s.map = { ...s.table.map }; }
      const top = $('.wb').scrollTop; setTimeout(() => { paint(); $('.wb').scrollTop = top; });
    };
    $('#skip').onclick = () => { s.skipDone = !s.skipDone; title = $('#ttl').value; paint(); };
    DO.ok = () => { plan = P.normalize({ ...toPlan(s.table, s.map, { title: $('#ttl').value.trim() || title, skipDone: s.skipDone }).plan, source: sourceOf(s) }); sel = plan.items[0]?.id; apply({ toSlide: true }); };
  };
  paint();
}

function review(s) {
  if (s.map.title == null || (s.map.end == null && s.map.start == null)) throw new Error('Lanetrace could not find a title and a date column in this file. Use Import to choose them.');
  const r = toPlan(s.table, s.map, { skipDone: s.skipDone }), diff = P.diffPlans(plan, r.plan, { fields: r.fields, byId: r.hasIds }), on = new Set(diff.keys());
  const show = (k, v) => esc(k === 'start' || k === 'end' ? P.fmtDay(v, 'mon-d-y') || 'none' : k === 'pct' ? `${v}%` : v || 'none'), NAME = { new: 'New', changed: 'Changed', deleted: 'Removed' };
  const next = () => ({ ...P.applyDiff(plan, diff.filter((_, i) => on.has(i))), source: sourceOf(s) });
  const side = () => {
    $('#imp').innerHTML = P.impactOf(plan, next()).map(x => `<div class="card ${x.level}"><b>${esc(x.title)}</b>${esc(x.text)}</div>`).join('') || '<div class="card good">No milestone moves and no link breaks.</div>';
    $('[data-do=ok]').textContent = on.size ? `Apply ${count(on.size, 'change')}` : 'Done';
  };
  const what = d => (d.kind === 'changed' ? d.changes.map(c => `${c.label} <s>${show(c.k, c.from)}</s> <em>${show(c.k, c.to)}</em>`).join('<br>') : d.kind === 'new' ? `${esc(d.item.lane)}, ${show('end', d.item.end)}` : 'Not in the file any more');
  shell('Refresh from a file', esc(s.file), `<div class="two"><div class="main">${r.notes.map(n => `<div class="card warn">${esc(n)}</div>`).join('')}${diff.length ? '<p class="hint">Untick anything you don\'t want.</p>' + diff.map((d, i) => `<div class="chg"><input type="checkbox" id="c${i}" data-c="${i}" checked><span class="bdg ${d.kind}">${NAME[d.kind]}</span><label for="c${i}">${esc(d.item.title)}</label><span>${what(d)}</span></div>`).join('') : '<div class="card good"><b>Nothing has changed</b>The file matches the timeline.</div>'}</div>
    <div class="side"><h2>What this does to the plan</h2><div id="imp"></div></div></div>`, foot('Apply'));
  $('.main').onchange = e => { const i = +e.target.dataset.c; e.target.checked ? on.add(i) : on.delete(i); side(); };
  DO.ok = () => { plan = next(); apply(); };
  side();
}

// ── start ──────────────────────────────────────────────────────────────────────────────────────────────────
document.addEventListener('click', e => { const b = e.target.closest('[data-do]'); if (b && !b.disabled) DO[b.dataset.do]?.(); });
document.addEventListener('keydown', e => { if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z' && !e.target.matches('input[type=text],input[type=number],textarea')) { e.preventDefault(); DO.undo?.(); } });
Office.onReady(() => {
  const take = receiver(m => { if (m.t !== 'init') return; ({ plan, today, size, sel } = m); VIEWS[view in VIEWS ? view : 'data'](); document.body.dataset.ready = view; });
  Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, a => take(a.message), () => post({ t: 'ready' }));
});
