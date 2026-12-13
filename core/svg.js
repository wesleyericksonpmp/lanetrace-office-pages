// Draws layout pieces as SVG, matching how PowerPoint draws the preset shapes at their default proportions.
export const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const n = v => +v.toFixed(2);

function outline(p) {
  const { x, y, w, h } = p, tip = Math.min(w, h) / 2, poly = a => `<polygon points="${a.map(([i, j]) => `${n(i)},${n(j)}`).join(' ')}"`;
  switch (p.kind) {
    case 'round': return `<rect x="${n(x)}" y="${n(y)}" width="${n(w)}" height="${n(h)}" rx="${n(Math.min(w, h) * .16667)}"`;
    case 'plate': return poly([[x, y], [x + w - tip, y], [x + w, y + h / 2], [x + w - tip, y + h], [x, y + h]]);
    case 'chevron': return poly([[x, y], [x + w - tip, y], [x + w, y + h / 2], [x + w - tip, y + h], [x, y + h], [x + tip, y + h / 2]]);
    case 'larrow': return poly([[x, y + h / 2], [x + tip, y], [x + tip, y + h / 4], [x + w, y + h / 4], [x + w, y + h * .75], [x + tip, y + h * .75], [x + tip, y + h]]);
    case 'diamond': return poly([[x + w / 2, y], [x + w, y + h / 2], [x + w / 2, y + h], [x, y + h / 2]]);
    case 'triangle': return poly([[x + w / 2, y], [x + w, y + h], [x, y + h]]);
    case 'down': return poly([[x, y], [x + w, y], [x + w / 2, y + h]]);
    case 'star': return poly([...Array(10).keys()].map(k => { const r = k % 2 ? .2 : .5, a = Math.PI * k / 5 - Math.PI / 2; return [x + w / 2 + w * r * Math.cos(a), y + h / 2 + h * r * Math.sin(a)]; }));
    case 'circle': return `<ellipse cx="${n(x + w / 2)}" cy="${n(y + h / 2)}" rx="${n(w / 2)}" ry="${n(h / 2)}"`;
    default: return `<rect x="${n(x)}" y="${n(y)}" width="${n(w)}" height="${n(h)}"`;
  }
}
// Text that may wrap (swimlane names) breaks on spaces at an estimated width
function lines(p) {
  if (!p.wrap) return [p.text];
  const max = (p.w - 8) / (p.size * .56), out = [''];
  p.text.split(' ').forEach(w => { const i = out.length - 1; if (out[i] && (out[i] + ' ' + w).length > max) out.push(w); else out[i] += (out[i] ? ' ' : '') + w; });
  return out;
}
export function svgPiece(p, font = 'Segoe UI') {
  let s = '';
  if (p.kind === 'line') s = `<line x1="${n(p.x)}" y1="${n(p.y)}" x2="${n(p.x + p.w)}" y2="${n(p.y + p.h)}" stroke="${p.stroke}" stroke-width="${p.sw}"${p.dash ? ' stroke-dasharray="3 2"' : ''}/>`;
  else if (p.kind !== 'text' || p.fill) s = `${outline(p)} fill="${p.fill}"${p.alpha != null ? ` fill-opacity="${p.alpha}"` : ''}${p.stroke ? ` stroke="${p.stroke}" stroke-width="${p.sw}"` : ''}/>`;
  if (p.text) {
    const ls = lines(p), lh = p.size * 1.2, x = p.align === 'center' ? p.x + (p.w + (p.inset || 0)) / 2 : p.align === 'right' ? p.x + p.w : p.x;
    const y0 = p.y + p.h / 2 + p.size * .36 - (ls.length - 1) * lh / 2, anchor = { left: 'start', center: 'middle', right: 'end' }[p.align];
    s += ls.map((t, i) => `<text x="${n(x)}" y="${n(y0 + i * lh)}" font-family="${esc(font)}, 'Segoe UI', system-ui, sans-serif" font-size="${n(p.size)}"${p.bold ? ' font-weight="700"' : ''} fill="${p.color}" text-anchor="${anchor}">${esc(t)}</text>`).join('');
  }
  return s;
}
export function toSVG({ prims, width, height }, { font, selected, hits } = {}) {
  let out = '', open = null;
  prims.forEach(p => {
    if ((p.item || null) !== open) { if (open) out += '</g>'; open = p.item || null; if (open) out += `<g data-id="${esc(open)}">`; }
    out += svgPiece(p, font);
  });
  if (open) out += '</g>';
  const h = selected && hits?.find(x => x.id === selected);
  if (h) out += `<rect x="${n(h.x - 3)}" y="${n(h.y - 3)}" width="${n(h.w + 6)}" height="${n(h.h + 6)}" fill="none" stroke="#0f5fc2" stroke-width="1.5" pointer-events="none"/>`;
  return `<svg viewBox="0 0 ${width} ${height}" xmlns="http://www.w3.org/2000/svg"><rect width="${width}" height="${height}" fill="#fff"/>${out}</svg>`;
}
