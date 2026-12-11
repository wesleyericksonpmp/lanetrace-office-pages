// Lanetrace Office bridge. Loaded after the web edition's own script. It only acts inside a PowerPoint task pane.
// It adds what an add-in needs: the plan is saved inside the presentation, and one button puts the timeline on
// the selected slide (or replaces the one already there). Editing and formatting are the web edition's own
// screens, running in the pane. The web edition is not changed.
//
// Globals used from lanetrace.html: SETTINGS, SETTINGS_DEFAULTS, HISTORY, DATA_ROWS, LOADED_FILE_NAME, SANDBOXED,
// handleFile, exportTable, generateXlsxTemplate, resolveCssVarsInSvg, saveSettingsLocal, applySettings,
// syncSettingsUi, applyTitleFromSettings, render, pushHistory, layoutNoticeBars.
(() => {
  'use strict';
  if (typeof Office === 'undefined') return;

  const KEY = 'lanetrace-plan';          // document setting that holds the plan
  const TAG = 'LANETRACE';               // tag on the timeline picture, so Update finds it again
  const SHAPE_NAME = 'Lanetrace timeline';
  const SLIDE = { w: 960, h: 540 };      // points, 16:9. Only used to place the first picture on a slide.
  const LS_FORMAT = 'lanetrace-office-format';
  // The web edition keeps item edits as an overlay on the loaded rows. The saved workbook already has them merged in.
  const EDIT_KEYS = { dataOverlay: () => ({}), addedItems: () => [], deletedKeys: () => [], rowOrder: () => [] };

  let loading = false, busy = false, lastSig = '', statusEl = null;
  const lsGet = k => { try { return localStorage.getItem(k); } catch (_) { return null; } };
  const lsSet = (k, v) => { try { localStorage.setItem(k, v); } catch (_) {} };

  function toBase64(bytes) {
    let s = '';
    for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(s);
  }
  function fromBase64(b64) {
    const s = atob(b64), out = new Uint8Array(s.length);
    for (let i = 0; i < s.length; i++) out[i] = s.charCodeAt(i);
    return out;
  }
  function setStatus(msg, isError) {
    statusEl.textContent = msg;
    statusEl.classList.toggle('err', !!isError);
  }

  // ── the plan lives in the presentation ───────────────────────────────────────────────────────────────
  // Saved as a Lanetrace workbook (rows with edits merged in) plus the look settings, in the deck's add-in settings.
  const deck = () => Office.context.document.settings;
  const sig = () => JSON.stringify(SETTINGS) + '|' + LOADED_FILE_NAME + '|' + DATA_ROWS.length;

  function saveDeck() {
    const { extra, rows } = exportTable();
    const bytes = new Uint8Array(generateXlsxTemplate({ rows, extraColumns: extra, creator: 'Lanetrace' }));
    const look = { ...SETTINGS };
    Object.keys(EDIT_KEYS).forEach(k => delete look[k]);
    const name = (LOADED_FILE_NAME || 'Lanetrace plan').replace(/\.[^.]+$/, '') + '.xlsx';
    deck().set(KEY, { v: 1, name, savedAt: new Date().toISOString(), workbook: toBase64(bytes), look });
    lastSig = sig();
    return new Promise(resolve => deck().saveAsync(r => {
      const ok = r.status === Office.AsyncResultStatus.Succeeded;
      setStatus(ok ? 'Plan saved in this presentation' : 'Could not save the plan in this presentation: ' + r.error.message, !ok);
      resolve(ok);
    }));
  }

  // Shows the deck's plan, or a clean sample when the deck has none. The page's own saved settings belong to
  // whichever deck was open last, so they are never kept.
  async function restore(saved) {
    loading = true;
    try {
      SETTINGS = { ...structuredClone(SETTINGS_DEFAULTS), ...(saved ? saved.look : {}) };
      Object.entries(EDIT_KEYS).forEach(([k, empty]) => { SETTINGS[k] = empty(); });
      saveSettingsLocal();
      if (saved) {
        LOADED_FILE_NAME = '';
        await handleFile(new File([fromBase64(saved.workbook)], saved.name), { fromSyncFolder: true });
      }
      applySettings(); applyTitleFromSettings(); render(); syncSettingsUi();
      HISTORY.stack = []; HISTORY.cursor = -1; pushHistory();   // undo can't cross a load
    } finally { loading = false; }
  }

  // ── the timeline on the slide ────────────────────────────────────────────────────────────────────────
  // The chart as it is drawn now, with every style written out so it reads the same outside the page.
  // PowerPoint draws rgba() colours as black and then shows nothing on the slide (seen in PowerPoint for the web,
  // 12/11/2026). A plain colour with a separate opacity draws correctly.
  const hex2 = n => Math.max(0, Math.min(255, Math.round(+n))).toString(16).padStart(2, '0');
  const plainColours = svg => svg.replace(/(fill|stroke)="rgba\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)\s*\)"/g,
    (m, paint, r, g, b, a) => `${paint}="#${hex2(r)}${hex2(g)}${hex2(b)}" ${paint}-opacity="${+a}"`);

  async function chart() {
    const text = plainColours(new XMLSerializer().serializeToString(resolveCssVarsInSvg(document.getElementById('tl'))));
    const url = URL.createObjectURL(new Blob([text], { type: 'image/svg+xml;charset=utf-8' }));
    const img = new Image();
    try {
      await new Promise((resolve, reject) => {
        img.onload = resolve;
        img.onerror = () => reject(new Error('the timeline could not be drawn'));
        img.src = url;
      });
    } finally { URL.revokeObjectURL(url); }
    if (!img.width || !img.height) throw new Error('the timeline is empty');
    return { text, img, w: img.width, h: img.height };
  }
  function png(art) {
    const scale = Math.max(1, Math.min(3, 2880 / art.w));
    const canvas = document.createElement('canvas');
    canvas.width = Math.round(art.w * scale); canvas.height = Math.round(art.h * scale);
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.scale(scale, scale);
    ctx.drawImage(art.img, 0, 0);
    return canvas.toDataURL('image/png').split(',')[1];
  }
  // A replacement keeps the place and width the old picture had. A first picture sits under the slide title.
  function fit(art, prev) {
    const ratio = art.h / art.w;
    if (prev) return { left: prev.left, top: prev.top, width: prev.width, height: prev.width * ratio };
    const width = Math.min(SLIDE.w - 60, (SLIDE.h - 150) / ratio);
    return { left: (SLIDE.w - width) / 2, top: 120, width, height: width * ratio };
  }
  function insertImage(data, coercionType, box) {
    return new Promise((resolve, reject) => Office.context.document.setSelectedDataAsync(data,
      { coercionType, imageLeft: box.left, imageTop: box.top, imageWidth: box.width, imageHeight: box.height },
      r => r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error(r.error.message))));
  }
  const selectedSlide = ctx => ctx.presentation.getSelectedSlides().getItemAt(0);

  async function updateSlide() {
    if (busy) return;
    busy = true;
    setStatus('Updating the slide…');
    try {
      const art = await chart();
      const asSvg = lsGet(LS_FORMAT) === 'svg';

      // What is on the slide now: every shape's id, and the timeline picture's place if there is one.
      let before = [], prev = null;
      await PowerPoint.run(async ctx => {
        const shapes = selectedSlide(ctx).shapes;
        shapes.load('items/id,items/left,items/top,items/width');
        await ctx.sync();
        const tags = shapes.items.map(s => s.tags.getItemOrNullObject(TAG));
        tags.forEach(t => t.load('value'));
        await ctx.sync();
        before = shapes.items.map(s => s.id);
        const i = tags.findIndex(t => !t.isNullObject);
        if (i >= 0) { const s = shapes.items[i]; prev = { left: s.left, top: s.top, width: s.width }; }
      });

      await insertImage(asSvg ? art.text : png(art), asSvg ? Office.CoercionType.XmlSvg : Office.CoercionType.Image, fit(art, prev));

      // Mark the new picture, then remove the old one. The old one goes last, so a failed insert loses nothing.
      await PowerPoint.run(async ctx => {
        const shapes = selectedSlide(ctx).shapes;
        shapes.load('items/id');
        await ctx.sync();
        const added = shapes.items.filter(s => !before.includes(s.id));
        if (added.length !== 1) throw new Error('the picture is on the slide, but Lanetrace could not mark it as the timeline');
        const tags = shapes.items.map(s => s.tags.getItemOrNullObject(TAG));
        tags.forEach(t => t.load('value'));
        await ctx.sync();
        shapes.items.forEach((s, i) => { if (!tags[i].isNullObject) s.delete(); });
        added[0].tags.add(TAG, '1');
        added[0].name = SHAPE_NAME;
        await ctx.sync();
      });

      // PowerPoint for the web often leaves a newly inserted SVG blank in the editing view, though the thumbnail and
      // a reload show it (seen 12/11/2026). Say so, or the update looks like it failed.
      const blankNote = asSvg && Office.context.platform === Office.PlatformType.OfficeOnline
        ? '. If it looks blank, reload the presentation, or use Picture.' : '';
      if (await saveDeck()) setStatus((prev ? 'Timeline updated on this slide' : 'Timeline added to this slide') + blankNote);
    } catch (e) {
      setStatus('Could not update the slide: ' + (e.message || e), true);
    } finally { busy = false; }
  }

  // ── the bar at the bottom of the pane ────────────────────────────────────────────────────────────────
  function buildBar() {
    const style = document.createElement('style');
    style.textContent = `
      body{padding-bottom:76px}
      #toast{bottom:88px}
      #lt-office-bar{position:fixed;left:0;right:0;bottom:0;z-index:2000;display:flex;flex-wrap:wrap;align-items:center;gap:6px 8px;
        padding:8px 12px;background:var(--card);border-top:1px solid var(--border);color:var(--text);font-size:12px}
      #lt-office-update{flex:none;padding:6px 12px;border:0;border-radius:6px;background:var(--blue);
        color:var(--bar-text-light);font:inherit;font-weight:600;cursor:pointer}
      #lt-office-format{flex:none;padding:5px 6px;border:1px solid var(--border);border-radius:6px;
        background:var(--card);color:var(--text);font:inherit}
      #lt-office-status{flex:1 1 100%;min-width:0;min-height:15px;color:var(--muted)}
      #lt-office-status.err{color:var(--red)}`;
    document.head.appendChild(style);

    const bar = document.createElement('div');
    bar.id = 'lt-office-bar';
    bar.innerHTML = `
      <button id="lt-office-update" type="button" title="Put the timeline on the selected slide, or replace the one already there">Update slide</button>
      <select id="lt-office-format" aria-label="Picture type" title="Picture: looks the same everywhere. Sharp: stays crisp when resized, and PowerPoint can convert it to shapes">
        <option value="png">Picture</option><option value="svg">Sharp (SVG)</option>
      </select>
      <span id="lt-office-status" role="status" aria-live="polite"></span>`;
    document.body.appendChild(bar);
    statusEl = document.getElementById('lt-office-status');
    const format = document.getElementById('lt-office-format');
    format.value = lsGet(LS_FORMAT) === 'svg' ? 'svg' : 'png';
    format.addEventListener('change', () => lsSet(LS_FORMAT, format.value));
    document.getElementById('lt-office-update').addEventListener('click', updateSlide);
  }

  // The web edition takes any frame without clipboard access for SharePoint's file preview and turns exports off.
  // A task pane is a frame too, but not that one. Its check finishes after the pane has started (seen in real
  // PowerPoint, 12/11/2026), so the once-a-second check below calls this again whenever it has switched back on.
  function leaveSandboxMode() {
    SANDBOXED = false;
    document.getElementById('sandbox-banner').style.display = 'none';
    document.body.classList.remove('has-sandbox-banner');
    layoutNoticeBars();
  }

  // Opening a workbook is a plain import here: the deck holds the plan, so there is no live link back to the file,
  // and a task pane is not allowed to show the browser's file picker anyway.
  document.addEventListener('click', ev => {
    if (!statusEl || !ev.target.closest('#live-open-btn, #sp-live-open, #sp-load-xlsx, [data-act="open"]')) return;
    ev.preventDefault(); ev.stopImmediatePropagation();
    document.getElementById('sp-file-input').click();
  }, true);

  // ── start ────────────────────────────────────────────────────────────────────────────────────────────
  // The web edition finishes its own start-up by seeding the undo history; wait for that.
  const ready = () => new Promise(resolve => { const t = setInterval(() => { if (HISTORY.stack.length) { clearInterval(t); resolve(); } }, 50); });
  Office.onReady(async info => {
    if (info.host !== Office.HostType.PowerPoint) return;   // opened in a browser: stay the plain web edition
    await ready();
    leaveSandboxMode();
    buildBar();
    lsSet('lanetrace-sync-tip', '1');   // the web edition's sync-folder tip doesn't apply here
    const stored = deck().get(KEY);
    const saved = stored && stored.v === 1 ? stored : null;
    await restore(saved);
    lastSig = sig();
    setStatus(saved ? 'Showing the plan saved in this presentation' : 'New timeline. It is saved in this presentation once you change it.');
    // Any change to the plan or its look is saved into the deck within a second.
    setInterval(() => {
      if (SANDBOXED) leaveSandboxMode();
      if (!loading && !busy && sig() !== lastSig) saveDeck();
    }, 1000);
    window.LANETRACE_OFFICE = { ready: true, updateSlide, saveDeck };   // read by tests
  });
})();
