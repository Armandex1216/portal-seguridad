/* Gráficos del CPI (mismo estilo del informe: barras verdes con tabla de valores) dibujados en canvas → PNG */
(function (root) {
'use strict';
function wrap(ctx, text, maxW) {
  const words = String(text).split(/\s+/); const lines = []; let cur = '';
  for (const w of words) { const t = cur ? cur + ' ' + w : w; if (ctx.measureText(t).width > maxW && cur) { lines.push(cur); cur = w; } else cur = t; }
  if (cur) lines.push(cur);
  const out = []; for (const l of lines) { if (ctx.measureText(l).width <= maxW) { out.push(l); continue; } let s = ''; for (const ch of l) { if (ctx.measureText(s + ch).width > maxW) { out.push(s); s = ch; } else s += ch; } out.push(s); }
  return out;
}
/* opts: { titulo, labels[], values[] (null = vacío), min, max, paso, serie } */
function barras(opts) {
  const W = 1675, H = 780, cv = document.createElement('canvas'); cv.width = W; cv.height = H;
  const c = cv.getContext('2d'); c.fillStyle = '#fff'; c.fillRect(0, 0, W, H);
  c.strokeStyle = '#bfbfbf'; c.lineWidth = 2; c.strokeRect(1, 1, W - 2, H - 2);
  c.fillStyle = '#1f1f1f'; c.font = 'bold 34px Calibri, Arial, sans-serif'; c.textAlign = 'center'; c.fillText(opts.titulo, W / 2, 58);
  const L = 190, R = W - 30, T = 100, B = 560, n = opts.labels.length, cw = (R - L) / n;
  const min = opts.min != null ? opts.min : 0, max = opts.max != null ? opts.max : 100, paso = opts.paso || 10;
  const y = v => B - (Math.max(min, Math.min(max, v)) - min) / (max - min) * (B - T);
  c.font = '22px Calibri, Arial, sans-serif'; c.textAlign = 'right';
  for (let v = min; v <= max + 1e-9; v += paso) { const yy = y(v); c.strokeStyle = '#1f9d55'; c.lineWidth = 1; c.beginPath(); c.moveTo(L, yy); c.lineTo(R, yy); c.stroke(); c.fillStyle = '#333'; c.fillText(v === 0 ? '-' : v.toFixed(2), L - 12, yy + 7); }
  opts.values.forEach((v, i) => {
    if (v == null || v === '') return;
    const x0 = L + i * cw + cw * 0.18, bw = cw * 0.5, top = y(v);
    const g = c.createLinearGradient(x0, 0, x0 + bw, 0); g.addColorStop(0, '#00b050'); g.addColorStop(1, '#1fd06a');
    c.fillStyle = g; c.fillRect(x0, top, bw, B - top);
    c.fillStyle = '#008a3e'; c.beginPath(); c.moveTo(x0 + bw, top); c.lineTo(x0 + bw + 14, top - 10); c.lineTo(x0 + bw + 14, B - 10); c.lineTo(x0 + bw, B); c.fill();
    c.fillStyle = '#13c25e'; c.beginPath(); c.moveTo(x0, top); c.lineTo(x0 + 14, top - 10); c.lineTo(x0 + bw + 14, top - 10); c.lineTo(x0 + bw, top); c.fill();
  });
  // tabla inferior
  const tT = B + 14, rowH = 110, valH = 56; c.strokeStyle = '#9a9a9a'; c.lineWidth = 1;
  c.strokeRect(L, tT, R - L, rowH + valH); c.strokeRect(20, tT + rowH, L - 20, valH);
  c.fillStyle = '#00b050'; c.fillRect(34, tT + rowH + 14, 14, 14);
  c.fillStyle = '#222'; c.font = '22px Calibri, Arial, sans-serif'; c.textAlign = 'left'; c.fillText(opts.serie || '% Cumplimiento', 56, tT + rowH + 34);
  for (let i = 0; i < n; i++) {
    const x = L + i * cw; c.beginPath(); c.moveTo(x, tT); c.lineTo(x, tT + rowH + valH); c.stroke();
    c.textAlign = 'center'; c.font = '22px Calibri, Arial, sans-serif'; c.fillStyle = '#222';
    const lines = wrap(c, opts.labels[i], cw - 10).slice(0, 3); lines.forEach((l, k) => c.fillText(l, x + cw / 2, tT + 32 + k * 26));
    const v = opts.values[i]; if (v != null && v !== '') c.fillText((+v).toFixed(2), x + cw / 2, tT + rowH + 36);
  }
  c.beginPath(); c.moveTo(L, tT + rowH); c.lineTo(R, tT + rowH); c.stroke();
  return cv;
}
function toBytes(cv) { const d = cv.toDataURL('image/png'); const b = atob(d.split(',')[1]); const u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return { url: d, bytes: u }; }
root.Charts = { barras, toBytes };
})(window);
