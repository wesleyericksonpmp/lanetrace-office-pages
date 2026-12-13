// Small pieces shared by the Style pane and the windows
import { ICONS } from './icons.js';
import { esc } from '../core/svg.js';
export { esc };

export const $ = (s, r = document) => r.querySelector(s), $$ = (s, r = document) => [...r.querySelectorAll(s)];
export const icon = n => `<i class="ic" aria-hidden="true"><svg viewBox="0 0 24 24">${ICONS[n] || ''}</svg></i>`;

// Text widths from the real font, so labels on the slide are placed for the font they use
const ctx = document.createElement('canvas').getContext('2d'), cache = new Map();
export const measurer = font => (text, size, bold) => {
  const k = `${font}|${bold ? 1 : 0}|${text}`;
  if (!cache.has(k)) { ctx.font = `${bold ? 700 : 400} 100px "${font}", "Segoe UI", system-ui, sans-serif`; cache.set(k, ctx.measureText(text).width / 100); }
  return cache.get(k) * size * 1.02;                // a little slack: PowerPoint sets type slightly wider than the browser
};

let toastTimer;
export function toast(msg, isError) {
  let t = $('#toast');
  if (!t) { t = document.createElement('div'); t.id = 'toast'; t.setAttribute('role', 'status'); document.body.appendChild(t); }
  t.textContent = msg; t.className = isError ? 'on err' : 'on';
  clearTimeout(toastTimer); toastTimer = setTimeout(() => { t.className = ''; }, isError ? 8000 : 3000);
}

// Messages between the pane and a window. Office limits the size of one message, so long ones go in pieces.
const SIZE = 16000;
export function sender(post) { let n = 0; return msg => { const s = JSON.stringify(msg), of = Math.ceil(s.length / SIZE), id = ++n; for (let i = 0; i < of; i++) post(JSON.stringify({ id, i, of, d: s.slice(i * SIZE, (i + 1) * SIZE) })); }; }
export function receiver(handle) {
  const parts = new Map();
  return text => { const { id, i, of, d } = JSON.parse(text), a = parts.get(id) || []; a[i] = d; parts.set(id, a); if (Object.keys(a).length === of) { parts.delete(id); handle(JSON.parse(a.join(''))); } };
}

export const COLORS = ['#0f6cbd', '#038387', '#498205', '#5c2e91', '#c43e1c', '#bc4b09', '#1a2540', '#616161'];
export const COLOR_NAMES = ['Blue', 'Teal', 'Green', 'Purple', 'Red', 'Orange', 'Navy', 'Grey'];
export const HEALTHS = ['', 'On Track', 'At Risk', 'Off Track'];
export const options = (list, cur) => list.map(o => { const [v, l] = Array.isArray(o) ? o : [o, o]; return `<option value="${esc(v)}"${String(v) === String(cur) ? ' selected' : ''}>${esc(l)}</option>`; }).join('');
