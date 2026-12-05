/* Lee el PPT de salud e higiene: textos y tablas por diapositiva, y dibuja las tablas (p. ej. monitoreo de gases) como imagen PNG. */
(function (root) {
'use strict';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const key = s => String(s || '').toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim();
const SCHEME = { bg1: 'FFFFFF', lt1: 'FFFFFF', tx1: '000000', dk1: '000000', bg2: 'E7E6E6', tx2: '44546A', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47' };

function color(el) {
  if (!el) return null;
  const sf = Array.from(el.childNodes).find(n => n.localName === 'solidFill'); if (!sf) return null;
  const c = Array.from(sf.childNodes).find(n => n.nodeType === 1); if (!c) return null;
  if (c.localName === 'srgbClr') return '#' + c.getAttribute('val');
  if (c.localName === 'schemeClr') return '#' + (SCHEME[c.getAttribute('val')] || '000000');
  return null;
}
function leerPPT(bytes) {
  const z = new PizZip(bytes); const dp = new DOMParser();
  const slides = Object.keys(z.files).filter(f => /^ppt\/slides\/slide\d+\.xml$/.test(f)).sort((a, b) => +a.match(/\d+/)[0] - +b.match(/\d+/)[0]);
  return slides.map(f => {
    const d = dp.parseFromString(z.file(f).asText(), 'application/xml');
    const tablas = Array.from(d.getElementsByTagNameNS(A, 'tbl')).map(tb => {
      const cols = Array.from(tb.getElementsByTagNameNS(A, 'gridCol')).map(g => +g.getAttribute('w'));
      const rows = Array.from(tb.getElementsByTagNameNS(A, 'tr')).map(tr => ({
        h: +tr.getAttribute('h'),
        cells: Array.from(tr.childNodes).filter(n => n.localName === 'tc').map(tc => {
          const pr = Array.from(tc.childNodes).find(n => n.localName === 'tcPr');
          const paras = Array.from(tc.getElementsByTagNameNS(A, 'p')).map(p => {
            const ppr = Array.from(p.childNodes).find(n => n.localName === 'pPr');
            const runs = Array.from(p.childNodes).filter(n => n.localName === 'r' || n.localName === 'fld').map(r => {
              const rp = Array.from(r.childNodes).find(n => n.localName === 'rPr'); const t = r.getElementsByTagNameNS(A, 't')[0];
              return { t: t ? t.textContent : '', b: rp && rp.getAttribute('b') === '1', sz: rp && rp.getAttribute('sz') ? +rp.getAttribute('sz') / 100 : 10, color: color(rp), base: rp && rp.getAttribute('baseline') ? +rp.getAttribute('baseline') : 0 };
            });
            return { algn: ppr ? ppr.getAttribute('algn') : null, runs };
          });
          return { span: +(tc.getAttribute('gridSpan') || 1), rspan: +(tc.getAttribute('rowSpan') || 1), hm: tc.getAttribute('hMerge') === '1', vm: tc.getAttribute('vMerge') === '1', fill: color(pr), anchor: pr ? pr.getAttribute('anchor') : null, paras, text: paras.map(p => p.runs.map(r => r.t).join('')).join('\n') };
        })
      }));
      return { cols, rows };
    });
    const textos = Array.from(d.getElementsByTagNameNS(A, 't')).map(t => t.textContent);
    return { n: +f.match(/\d+/)[0], texto: textos.join(' '), tablas };
  });
}
/* diapositivas con tablas de higiene (monitoreo de gases); devuelve las tablas en orden */
function tablasHigiene(slides) {
  const out = [];
  for (const s of slides) if (/HIGIENE/.test(key(s.texto)) && s.tablas.length) for (const t of s.tablas) out.push(t);
  return out;
}
/* dibuja una tabla de PowerPoint en un canvas (ancho fijo, proporción original) */
function dibujarTabla(t, ancho) {
  ancho = ancho || 1675;
  const totW = t.cols.reduce((s, x) => s + x, 0); const k = ancho / totW;
  const colX = [0]; t.cols.forEach(w => colX.push(colX[colX.length - 1] + w * k));
  const rowH = t.rows.map(r => Math.max(26, r.h * k)); const rowY = [0]; rowH.forEach(h => rowY.push(rowY[rowY.length - 1] + h));
  const cv = document.createElement('canvas'); cv.width = Math.round(ancho); cv.height = Math.round(rowY[rowY.length - 1]) + 2;
  const c = cv.getContext('2d'); c.fillStyle = '#fff'; c.fillRect(0, 0, cv.width, cv.height);
  const esc = k * 12700 * 1.2;   // pt → px
  t.rows.forEach((r, ri) => {
    let ci = 0;
    r.cells.forEach(cell => {
      const myCol = ci; ci += 1;
      if (cell.hm || cell.vm) return;
      const x0 = colX[myCol], x1 = colX[Math.min(myCol + cell.span, t.cols.length)];
      const y0 = rowY[ri], y1 = rowY[Math.min(ri + cell.rspan, t.rows.length)];
      c.fillStyle = cell.fill || '#ffffff'; c.fillRect(x0, y0, x1 - x0, y1 - y0);
      c.strokeStyle = '#7f7f7f'; c.lineWidth = 1; c.strokeRect(x0 + .5, y0 + .5, x1 - x0, y1 - y0);
      // texto (varios párrafos, con ajuste de línea)
      const lines = [];
      for (const p of cell.paras) {
        let sz = Math.max(9, (p.runs[0] ? p.runs[0].sz : 10) * esc);
        const b = p.runs.some(r => r.b); const col = (p.runs.find(r => r.color) || {}).color || '#000';
        const txt = p.runs.map(r => r.t).join(''); if (!txt.trim()) continue;
        c.font = (b ? 'bold ' : '') + sz.toFixed(1) + 'px Calibri, Arial, sans-serif';
        // ninguna palabra debe salirse de la celda
        const maxW = Math.max(...txt.split(/\s+/).map(w => c.measureText(w).width));
        if (maxW > x1 - x0 - 6) { sz = sz * (x1 - x0 - 6) / maxW; c.font = (b ? 'bold ' : '') + sz.toFixed(1) + 'px Calibri, Arial, sans-serif'; }
        const words = txt.split(/\s+/); let cur = '';
        for (const w of words) { const tt = cur ? cur + ' ' + w : w; if (c.measureText(tt).width > (x1 - x0 - 8) && cur) { lines.push({ t: cur, sz, b, col, a: p.algn }); cur = w; } else cur = tt; }
        if (cur) lines.push({ t: cur, sz, b, col, a: p.algn });
      }
      const lh = l => l.sz * 1.18; const H = lines.reduce((s, l) => s + lh(l), 0);
      let y = y0 + Math.max(2, (y1 - y0 - H) / 2);
      for (const l of lines) {
        c.font = (l.b ? 'bold ' : '') + l.sz.toFixed(1) + 'px Calibri, Arial, sans-serif'; c.fillStyle = l.col; c.textBaseline = 'top';
        if (l.a === 'r') { c.textAlign = 'right'; c.fillText(l.t, x1 - 4, y); } else if (l.a === 'l' || l.a === 'just') { c.textAlign = 'left'; c.fillText(l.t, x0 + 4, y); } else { c.textAlign = 'center'; c.fillText(l.t, (x0 + x1) / 2, y); }
        y += lh(l);
      }
    });
  });
  return cv;
}
root.PPT = { leerPPT, tablasHigiene, dibujarTabla };
})(window);
