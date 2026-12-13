// Puts layout pieces on a slide as native PowerPoint shapes, and updates them in place later.
//
// Every shape carries a tag with what Lanetrace last wrote. On the next update a shape that no longer matches its tag was
// changed by hand, so that change (place, size, colour or text) is kept and only the rest is updated. A shape deleted by
// hand stays off the slide. Reset puts everything back where the plan says.
//
// Needs PowerPointApi 1.5. Uses 1.8 for stacking order and 1.10 for the slide size when they are there.

const TAG = 'LANETRACE_SHAPE', SLIDE_TAG = 'LANETRACE_SLIDE';
const TYPE = { rect: 'Rectangle', round: 'RoundRectangle', plate: 'HomePlate', diamond: 'Diamond', star: 'Star5', triangle: 'Triangle', circle: 'Ellipse', chevron: 'Chevron', larrow: 'LeftArrow', down: 'FlowChartMerge' };
const BATCH = 60;                                   // shapes per round trip
export const supports = v => Office.context.requirements.isSetSupported('PowerPointApi', v);
const parse = s => { try { return JSON.parse(s); } catch (_) { return null; } };
const r2 = n => Math.round(n * 100) / 100;
const isPlaceholder = s => s.type === 'Placeholder' || /placeholder|^(title|subtitle)\s*\d*$/i.test(s.name);
const hex = c => String(c || '').toLowerCase();

// Everything Lanetrace needs to know about the deck: its slides, which is selected, and the slide size
export function readDeck() {
  return PowerPoint.run(async ctx => {
    const slides = ctx.presentation.slides, sel = ctx.presentation.getSelectedSlides(), page = supports('1.10') ? ctx.presentation.pageSetup : null;
    slides.load('items/id'); sel.load('items/id');
    if (page) page.load('slideWidth,slideHeight');
    await ctx.sync();
    const tags = slides.items.map(s => { const t = s.tags.getItemOrNullObject(SLIDE_TAG); t.load('value'); return t; });
    await ctx.sync();
    return {
      slides: slides.items.map((s, i) => ({ id: s.id, number: i + 1, meta: tags[i].isNullObject ? null : parse(tags[i].value) })),
      selected: sel.items[0]?.id || null,
      size: page ? { width: page.slideWidth, height: page.slideHeight } : { width: 960, height: 540 }
    };
  });
}

// What is selected on the slide, as a plan item or a swimlane. Null when it is not a Lanetrace shape.
export function readSelection() {
  return PowerPoint.run(async ctx => {
    const shapes = ctx.presentation.getSelectedShapes();
    shapes.load('items/id');
    await ctx.sync();
    if (!shapes.items.length) return null;
    const tag = shapes.items[0].tags.getItemOrNullObject(TAG);
    tag.load('value');
    await ctx.sync();
    const v = tag.isNullObject ? null : parse(tag.value);
    if (!v) return null;
    return v.i ? { kind: 'item', id: v.i } : v.k.startsWith('lane') ? { kind: 'lane', id: v.k.slice(v.k.indexOf(':') + 1) } : v.k.startsWith('scale') || v.k.startsWith('today') ? { kind: 'timescale' } : { kind: 'other' };
  });
}

// True when a slide holds nothing but empty placeholders, so a timeline can go on it
export const isFree = id => PowerPoint.run(async ctx => {
  const shapes = ctx.presentation.slides.getItem(id).shapes;
  shapes.load('items/id,items/type,items/name');
  await ctx.sync();
  if (!shapes.items.every(isPlaceholder)) return false;
  const texts = shapes.items.map(s => s.textFrame.textRange);
  texts.forEach(t => t.load('text'));
  try { await ctx.sync(); } catch (_) { return false; }   // a picture or chart placeholder has no text to read
  return texts.every(t => !t.text.trim());
});
// A new slide at the end of the deck, on a blank layout when the theme has one. Resolves to its ID, selected.
export async function addSlide() {
  const id = await PowerPoint.run(async ctx => {
    const layouts = ctx.presentation.slideMasters.getItemAt(0).layouts, slides = ctx.presentation.slides;
    layouts.load('items/id,items/name');
    await ctx.sync();
    const blank = layouts.items.find(l => /^blank$/i.test(l.name.trim())) || layouts.items.find(l => /blank|title only/i.test(l.name));
    slides.add(blank ? { layoutId: blank.id } : {});
    await ctx.sync();
    slides.load('items/id');
    await ctx.sync();
    return slides.items[slides.items.length - 1].id;
  });
  await selectSlide(id);
  return id;
}
export const selectSlide = id => PowerPoint.run(async ctx => { ctx.presentation.setSelectedSlides([id]); await ctx.sync(); });
export const forgetSlide = id => PowerPoint.run(async ctx => { ctx.presentation.slides.getItem(id).tags.delete(SLIDE_TAG); await ctx.sync(); });

const tagOf = p => JSON.stringify({ k: p.key, i: p.item, g: p.kind, b: [p.x, p.y, p.w, p.h].map(r2), f: hex(p.kind === 'line' ? p.stroke : p.fill), x: p.text || '', s: sigOf(p) });
// Everything about a piece except its place and text, so an update writes only what changed
const sigOf = p => [p.alpha ?? '', p.stroke || '', p.sw || '', p.dash ? 1 : '', p.size ? r2(p.size) : '', p.bold ? 1 : '', p.color || '', p.align || '', p.inset || '', p.font || '', p.name].join('|');

function place(s, p) { s.left = p.x; s.top = p.y; s.width = p.w; s.height = p.h; }
function style(s, p, keep) {
  s.name = p.name || 'Lanetrace';
  if (p.kind === 'line') {
    if (!keep.fill) s.lineFormat.color = p.stroke;
    s.lineFormat.weight = p.sw; s.lineFormat.dashStyle = p.dash ? 'Dash' : 'Solid';
    return;
  }
  if (p.kind !== 'text') {
    if (!keep.fill) s.fill.setSolidColor(p.fill);
    s.fill.transparency = p.alpha != null ? r2(1 - p.alpha) : 0;
    if (p.stroke) { s.lineFormat.visible = true; s.lineFormat.color = p.stroke; s.lineFormat.weight = p.sw; } else s.lineFormat.visible = false;
  } else if (p.fill) s.fill.setSolidColor(p.fill); else s.fill.clear();
  if (p.text) {
    const t = s.textFrame, f = t.textRange.font;
    t.autoSizeSetting = 'AutoSizeNone'; t.wordWrap = !!p.wrap;
    t.leftMargin = (p.wrap ? 4 : 0) + (p.inset || 0); t.rightMargin = p.wrap ? 4 : 0; t.topMargin = 0; t.bottomMargin = 0;
    t.verticalAlignment = 'Middle';
    t.textRange.paragraphFormat.horizontalAlignment = { left: 'Left', center: 'Center', right: 'Right' }[p.align];
    f.name = p.font; f.size = p.size; f.bold = !!p.bold; f.color = p.color;
  }
}
function add(shapes, p) {
  const box = { left: p.x, top: p.y, width: p.w, height: p.h };
  const s = p.kind === 'line' ? shapes.addLine('Straight', box) : p.kind === 'text' ? shapes.addTextBox(p.text, box) : shapes.addGeometricShape(TYPE[p.kind], box);
  if (p.text && p.kind !== 'text') s.textFrame.textRange.text = p.text;
  style(s, p, {});
  if (p.text) place(s, p);                          // a text box may have resized itself to its text
  s.tags.add(TAG, tagOf(p));
  return s;
}

// Draws pieces on one slide. meta is stored on the slide: { kind: 'timeline' | 'report', view }.
// reset: true puts every shape back; an item ID puts back only that item's shapes.
export async function drawSlide(slideId, { prims }, { meta, font, reset = false }) {
  const want = prims.map(p => ({ ...p, font: font || 'Segoe UI' })), back = p => reset === true || (reset && p.item === reset);
  return PowerPoint.run(async ctx => {
    const slide = ctx.presentation.slides.getItem(slideId), shapes = slide.shapes;
    shapes.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height');
    const metaTag = slide.tags.getItemOrNullObject(SLIDE_TAG);
    metaTag.load('value');
    await ctx.sync();
    const all = shapes.items, tags = all.map(s => { const t = s.tags.getItemOrNullObject(TAG); t.load('value'); return t; });
    await ctx.sync();
    const before = metaTag.isNullObject ? null : parse(metaTag.value);

    // What Lanetrace wrote last time, and how each shape differs from that now
    const old = new Map(), extra = [];
    all.forEach((s, z) => {
      const t = tags[z].isNullObject ? null : parse(tags[z].value);
      if (!t) return;
      if (old.has(t.k)) extra.push(s);              // a copy made by hand: leave it alone, it is the user's now
      else old.set(t.k, { s, t, z });
    });
    old.forEach(({ s, t }) => {
      if (t.g === 'line') s.lineFormat.load('color');
      else { if (t.g !== 'text') s.fill.load('foregroundColor'); if (t.x) s.textFrame.textRange.load('text'); }
    });
    await ctx.sync();
    old.forEach(o => {
      const { s, t } = o, now = [s.left, s.top, s.width, s.height];
      o.moved = now.some((v, i) => Math.abs(v - t.b[i]) > .75);
      o.filled = t.g === 'line' ? hex(s.lineFormat.color) !== t.f : t.g !== 'text' && hex(s.fill.foregroundColor) !== t.f;
      o.typed = !!t.x && s.textFrame.textRange.text !== t.x;
    });

    // Shapes deleted by hand stay deleted. When most of them are missing, the slide was cleared or undone: start over.
    const had = before?.keys || [], missing = had.filter(k => !old.has(k)), fresh = !old.size || missing.length > had.length / 2;
    const gone = new Set(reset === true || fresh ? [] : [...(before?.gone || []), ...missing]);
    if (reset && reset !== true) want.forEach(p => { if (p.item === reset) gone.delete(p.key); });
    const goneItems = new Set(want.filter(p => p.item && gone.has(p.key) && p.key.startsWith('bar:')).map(p => p.item));
    const off = p => gone.has(p.key) || (p.item && goneItems.has(p.item));
    const list = want.filter(p => !off(p));

    // First time on this slide: empty "Click to add title" boxes would sit on top of the timeline
    if (!before && !old.size) {
      const boxes = all.filter(isPlaceholder), texts = boxes.map(s => { try { s.textFrame.textRange.load('text'); return s; } catch (_) { return null; } });
      try { await ctx.sync(); texts.forEach(s => { if (s && !s.textFrame.textRange.text.trim()) s.delete(); }); } catch (_) { /* a picture or chart placeholder has no text: leave them all */ }
    }

    const stats = { added: 0, updated: 0, removed: 0, kept: 0, off: gone.size }, done = new Set();
    const live = [];                                // our shapes in the order they should stack
    let pending = 0;
    const flush = async force => { if (pending >= BATCH || (force && pending)) { await ctx.sync(); pending = 0; } };
    for (const p of list) {
      const o = old.get(p.key);
      if (o && (o.t.g !== p.kind || !!o.t.x !== !!p.text)) { o.s.delete(); old.delete(p.key); pending++; }   // a different shape now
      const cur = old.get(p.key);
      if (!cur) { live.push({ key: p.key, s: add(shapes, p), z: Infinity }); stats.added++; pending++; await flush(); continue; }
      done.add(p.key);
      live.push({ key: p.key, s: cur.s, z: cur.z });
      const keep = back(p) ? {} : { box: cur.moved, fill: cur.filled, text: cur.typed }, touched = cur.moved || cur.filled || cur.typed, tag = tagOf(p);
      if (touched && !back(p)) stats.kept++;
      if (tag === JSON.stringify(cur.t) && !(touched && back(p))) continue;
      const next = parse(tag);
      if (!keep.text && p.text && (next.x !== cur.t.x || cur.typed)) cur.s.textFrame.textRange.text = p.text;
      if (next.s !== cur.t.s || next.f !== cur.t.f || (back(p) && touched)) style(cur.s, p, keep);
      if (!keep.box && (cur.moved || next.b.some((v, i) => v !== cur.t.b[i]))) place(cur.s, p);
      cur.s.tags.add(TAG, tag);
      stats.updated++; pending++; await flush();
    }
    old.forEach((o, k) => { if (!done.has(k) && !list.some(p => p.key === k)) { o.s.delete(); stats.removed++; pending++; } });
    slide.tags.add(SLIDE_TAG, JSON.stringify({ ...meta, keys: list.map(p => p.key), gone: [...gone].filter(k => want.some(p => p.key === k)) }));
    pending++;
    await flush(true);

    // New shapes land on top. Restack ours in drawing order, then lift back anything of the user's that was above them.
    const from = live.findIndex((l, i) => live.slice(i + 1).some(n => n.z < l.z));
    if (stats.added && from >= 0 && supports('1.8')) {
      const mine = new Set(old.size ? [...old.values()].map(o => o.s) : []), low = Math.min(...[...old.values()].map(o => o.z));
      const above = all.filter((s, z) => !mine.has(s) && z > low && tags[z].isNullObject).concat(extra);
      for (const l of live.slice(from)) { l.s.setZOrder('BringToFront'); pending++; await flush(); }
      above.forEach(s => { s.setZOrder('BringToFront'); pending++; });
      await flush(true);
    }
    return stats;
  });
}
