/* Informe semanal · calcula la sección 5 desde ConsultaEvento (acumulado del año) y llena el formato "Reporte Semanal". */
(function (root) {
'use strict';
const isNode = typeof module !== 'undefined' && module.exports;
const XP = isNode ? require('./xlsxpatch.js') : root.XlsxPatch;
const E = isNode ? require('./hoc-engine.js') : root.HOCEngine;
const key = s => String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '');

const CORTOS = { 'COMIN S.A.C.': 'Comin SAC', 'ÉPICA': 'Épica', 'EPICA': 'Épica', 'CONTRATISTAS MINEROS DEL SUR S.A.C.': 'Consur SAC', 'GESTIÓN DE SERVICIOS AMBIENTALES S.A.C.': 'Ambipar', 'CONSTRUCTORA GALAXIA S.A.C.': 'Constructora Galaxia SAC', 'ESFAMIN EIRL': 'Esfamin EIRL', 'CONTRATISTAS GENERALES HOUMAX': 'Houmax' };
const MIN = new Set(['de', 'e', 'y', 'del', 'la']);
function titulo(s) { return String(s).toLowerCase().split(' ').map((w, i) => (i && MIN.has(w)) ? w : w === 'gum' ? 'GUM' : w.charAt(0).toUpperCase() + w.slice(1)).join(' '); }
const SLOTS = 23;   // filas 46..68 del formato

/* Sección 5.1 a partir del modelo del motor HOC */
function resumenHOC(model, cortos) {
  cortos = Object.assign({}, CORTOS, cortos || {});
  const areas = model.areas.filter(a => a.area !== E.SIN_AREA).map(a => ({ nombre: titulo(a.area), n: a.n, tipo: 'area' }));
  const sinArea = model.areas.find(a => a.area === E.SIN_AREA);
  const emps = model.empresas.map(e => ({ nombre: cortos[e.empresa] || cortos[key(e.empresa)] || titulo(e.empresa), n: e.n, tipo: 'empresa' }));
  let filas = [...areas.sort((a, b) => b.n - a.n), ...emps.sort((a, b) => b.n - a.n)];
  if (sinArea && sinArea.n) filas.push({ nombre: 'Sin área asignada', n: sinArea.n, tipo: 'area' });
  if (filas.length > SLOTS) {
    const keep = filas.slice().sort((a, b) => b.n - a.n).slice(0, SLOTS - 1);
    const otros = filas.filter(f => !keep.includes(f)).reduce((s, f) => s + f.n, 0);
    filas = filas.filter(f => keep.includes(f)); filas.push({ nombre: 'Otros', n: otros, tipo: 'otros' });
  }
  const niv = l => model.niveles.find(x => x.nivel === l) || { total: 0, fuera: 0 };
  return {
    filas, total: filas.reduce((s, f) => s + f.n, 0),
    abiertos: { ALTO: niv('ALTO').total, MEDIO: niv('MEDIO').total, BAJO: niv('BAJO').total },
    fuera: { ALTO: niv('ALTO').fuera || 0, MEDIO: niv('MEDIO').fuera || 0, BAJO: niv('BAJO').fuera || 0 },
    sinNivel: niv('SIN NIVEL').total
  };
}

/* Eventos (no hallazgos) de la semana para prellenar la sección 2 */
function eventosSemana(rows, desde, hasta) {
  const g = (o, k) => { for (const x in o) if (key(x) === key(k)) return o[x]; return ''; };
  return rows.filter(r => !/HALLAZGO/.test(key(g(r, 'TIPO DE EVENTO')))).map(r => ({ r, d: E.parseD(g(r, 'FECHA DEL EVENTO')) || E.parseD(g(r, 'FECHA DEL REPORTE')) }))
    .filter(x => x.d && x.d >= desde && x.d <= hasta).map(({ r, d }) => ({
      fecha: d.toISOString().slice(0, 10), tipo: String(g(r, 'CLASIFICACIÓN') || g(r, 'TIPO DE EVENTO')).trim(), area: String(g(r, 'ÁREA DEL EVENTO')).trim(),
      descripcion: String(g(r, 'DESCRIPCIÓN DEL EVENTO')).trim(), accion: String(g(r, 'MEDIDA CORRECTIVA')).trim(), estado: 'En investigación', causas: '', planes: '• \n• \n• ', fotos: []
    }));
}

/* ---- tamaños para ubicar fotos dentro de las celdas I:J ---- */
const EMU_PX = 9525;
function colPx(chars) { return Math.floor(chars * 7 + 5); }
function anchorsFoto(colsPx, rowPx, row0, n, aspects) {
  // caja = suma de anchos de I y J; se reparten n fotos lado a lado, manteniendo proporción
  const pad = 6, W = colsPx.reduce((s, x) => s + x, 0) - pad * 2, H = rowPx - pad * 2;
  const slot = (W - (n - 1) * pad) / n; const out = [];
  let x = pad;
  for (let i = 0; i < n; i++) {
    const ar = aspects[i] || 4 / 3; let w = slot, h = w / ar; if (h > H) { h = H; w = h * ar; }
    const x0 = x + (slot - w) / 2, y0 = pad + (H - h) / 2;
    const toCol = px => { let acc = 0; for (let c = 0; c < colsPx.length; c++) { if (px <= acc + colsPx[c] || c === colsPx.length - 1) return { c, off: Math.round(Math.min(px - acc, colsPx[c]) * EMU_PX) }; acc += colsPx[c]; } };
    const a = toCol(x0), b = toCol(x0 + w);
    out.push({ c1: 8 + a.c, x1: a.off, r1: row0, y1: Math.round(y0 * EMU_PX), c2: 8 + b.c, x2: b.off, r2: row0, y2: Math.round((y0 + h) * EMU_PX), cx: Math.round(w * EMU_PX), cy: Math.round(h * EMU_PX) });
    x += slot + pad;
  }
  return out;
}

/* Busca la fila del encabezado de una sección por el texto de la columna B */
function filaDe(S, re, desde) { for (const row of S.rowEls()) { const r = +row.getAttribute('r'); if (r < (desde || 1)) continue; const v = S.get('B' + r); if (typeof v === 'string' && re.test(key(v))) return r; } return -1; }
/* filas de datos de una tabla: desde la fila siguiente al encabezado "N°" hasta antes de la primera fila sin número */
function filasTabla(S, hdr) {
  let r = hdr + 1, last = hdr; while (typeof S.get('B' + r) === 'number') { last = r; r++; }
  return { start: hdr + 1, end: last };
}
function prepTabla(wb, S, hdrRe, desde, need) {
  const hdr = filaDe(S, hdrRe, desde); if (hdr < 0) throw new Error('No se encontró la sección ' + hdrRe);
  const nRow = filaDe(S, /^N/, hdr + 1);
  let t = filasTabla(S, nRow);
  const have = t.end - t.start + 1;
  if (need > have) { wb.insertRows(S.name, t.end, need - have, t.end - 1); t = { start: t.start, end: t.end + (need - have) }; }
  return t;
}
const toDate = v => { if (!v) return null; if (v instanceof Date) return v; const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(v); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : v; };

/* d = { unidad, desde, hasta, pendientes:[{texto, accion, responsable, estado}], eventos:[...], actividades:[{fecha, area, riesgo, preocupacion, comentarios, estado, fotos:[{bytes, ext, w, h}]}],
         visitas:[{fecha, autoridad, motivo, obs, nobs, estado}], hoc: resumenHOC(), avance:{OTO, OPT, IG}, dnv:[{unidad, sgrT, sgrL, cfT, cfL, comentario}] } */
function escribirSemanal(buf, d) {
  const wb = new XP.Workbook(buf); const S = wb.sheet('Reporte Semanal');
  S.set('D3', d.unidad || 'Pallancata-Selene'); S.set('H3', toDate(d.desde)); S.set('K3', toDate(d.hasta));
  // se procesa de abajo hacia arriba para que las filas insertadas no muevan las secciones pendientes
  // 6. DNV
  const dnv = d.dnv && d.dnv.length ? d.dnv : [{ unidad: 'Pallancata - Selene', comentario: 'No hubo' }];
  {
    const hdr = filaDe(S, /^6\. AUDITORIAS/); const sub = filaDe(S, /^UNIDAD AUDITADA/, hdr); const start = sub + 2;
    let end = start; while (S.formula('H' + (end + 1))) end++;
    const need = dnv.length; if (need > end - start + 1) { wb.insertRows(S.name, end, need - (end - start + 1), end - 1); end = start + need - 1; }
    for (let r = start; r <= end; r++) {
      const x = dnv[r - start] || {};
      S.set('B' + r, x.unidad || null); S.set('F' + r, x.sgrT === '' || x.sgrT == null ? null : +x.sgrT); S.set('G' + r, x.sgrL === '' || x.sgrL == null ? null : +x.sgrL);
      S.set('I' + r, x.cfT === '' || x.cfT == null ? null : +x.cfT); S.set('J' + r, x.cfL === '' || x.cfL == null ? null : +x.cfL); S.set('L' + r, x.comentario || null);
      S.setFormula('H' + r, 'IF(OR(F' + r + '="",F' + r + '=0),"",G' + r + '/F' + r + ')'); S.setFormula('K' + r, 'IF(OR(I' + r + '="",I' + r + '=0),"",J' + r + '/I' + r + ')');
    }
  }
  // 5.3 avance de herramientas
  {
    const r0 = filaDe(S, /^OTO/); const a = d.avance || {};
    if (r0 > 0) { S.set('F' + r0, a.OTO === '' || a.OTO == null ? null : +a.OTO / 100); S.set('F' + (r0 + 1), a.OPT === '' || a.OPT == null ? null : +a.OPT / 100); S.set('F' + (r0 + 2), a.IG === '' || a.IG == null ? null : +a.IG / 100); }
  }
  // 5.1 hallazgos
  if (d.hoc) {
    const h = filaDe(S, /^5\.1/); const start = h + 2;
    for (let i = 0; i < SLOTS; i++) { const f = d.hoc.filas[i]; S.set('B' + (start + i), f ? f.nombre : null); S.set('E' + (start + i), f ? f.n : null); }
    S.set('J' + start, d.hoc.abiertos.ALTO); S.set('J' + (start + 1), d.hoc.abiertos.MEDIO); S.set('J' + (start + 2), d.hoc.abiertos.BAJO);
    S.set('L' + start, d.hoc.fuera.ALTO); S.set('L' + (start + 1), d.hoc.fuera.MEDIO); S.set('L' + (start + 2), d.hoc.fuera.BAJO);
    actualizarGraficos(wb, d.hoc);
  }
  // 4. visitas
  {
    const vis = d.visitas && d.visitas.length ? d.visitas : [{ autoridad: 'No hubo' }];
    const t = prepTabla(wb, S, /^4\. VISITAS/, 1, vis.length);
    for (let r = t.start; r <= t.end; r++) {
      const x = vis[r - t.start] || {};
      S.set('B' + r, r - t.start + 1); S.set('C' + r, toDate(x.fecha) || null); S.set('D' + r, x.autoridad || null); S.set('F' + r, x.motivo || null); S.set('H' + r, x.obs || null);
      S.set('L' + r, x.nobs === '' || x.nobs == null ? null : +x.nobs); S.set('M' + r, x.estado || null);
    }
  }
  // 3. actividades críticas (con fotos)
  {
    const act = d.actividades && d.actividades.length ? d.actividades : [{}];
    const hdr = filaDe(S, /^3\. ACTIVIDADES/); const nRow = filaDe(S, /^N/, hdr + 1);
    let t = filasTabla(S, nRow);
    wb.removeImages(S.name, t.start, t.end);
    t = prepTabla(wb, S, /^3\. ACTIVIDADES/, 1, act.length);
    const cols = [colPx(20.44140625), colPx(39.44140625)];
    for (let r = t.start; r <= t.end; r++) {
      const x = act[r - t.start] || {};
      S.set('B' + r, r - t.start + 1); S.set('C' + r, toDate(x.fecha) || null); S.set('D' + r, x.area || null); S.set('E' + r, x.riesgo || null);
      S.set('F' + r, x.preocupacion || null); S.set('I' + r, null); S.set('K' + r, x.comentarios || null); S.set('M' + r, x.estado || null);
      const fotos = (x.fotos || []).slice(0, 2);
      if (fotos.length) {
        const rowPx = 109.95 * 96 / 72;
        const an = anchorsFoto(cols, rowPx, r - 1, fotos.length, fotos.map(f => (f.w && f.h) ? f.w / f.h : 4 / 3));
        fotos.forEach((f, i) => wb.addImage(S.name, f.bytes, f.ext || 'jpeg', an[i]));
      }
    }
  }
  // 2. accidentes e incidentes
  {
    const ev = d.eventos && d.eventos.length ? d.eventos : [{ tipo: 'sin eventos' }];
    const t = prepTabla(wb, S, /^2\. ACCIDENTES/, 1, ev.length);
    for (let r = t.start; r <= t.end; r++) {
      const x = ev[r - t.start] || {};
      S.set('B' + r, r - t.start + 1); S.set('C' + r, toDate(x.fecha) || null); S.set('D' + r, x.tipo || null); S.set('E' + r, x.area || null); S.set('F' + r, x.descripcion || null);
      S.set('H' + r, x.accion || null); S.set('K' + r, x.estado || null); S.set('L' + r, x.causas || null); S.set('M' + r, x.planes || '• \n• \n• ');
    }
  }
  // 1. seguimiento de la semana anterior
  {
    const pen = d.pendientes && d.pendientes.length ? d.pendientes : [{ texto: 'no hay pendientes' }];
    const t = prepTabla(wb, S, /^1\. SEGUIMIENTO/, 1, pen.length);
    for (let r = t.start; r <= t.end; r++) {
      const x = pen[r - t.start] || {};
      S.set('B' + r, r - t.start + 1); S.set('C' + r, x.texto || null); S.set('G' + r, x.accion || null); S.set('J' + r, x.responsable || null); S.set('L' + r, x.estado || null);
    }
  }
  return wb.generate();
}
/* actualiza los valores en caché de los gráficos (Excel igual los recalcula al abrir) */
function actualizarGraficos(wb, hoc) {
  for (const p of Object.keys(wb.zip.files)) {
    if (!/^xl\/charts\/chart\d+\.xml$/.test(p)) continue;
    const doc = wb.xml(p);
    for (const ser of Array.from(doc.getElementsByTagName('c:ser'))) {
      const cat = ser.getElementsByTagName('c:cat')[0], val = ser.getElementsByTagName('c:val')[0];
      const f = val && val.getElementsByTagName('c:f')[0]; if (!f) continue;
      let labels, values;
      if (/\$E\$46/.test(f.textContent)) { labels = Array.from({ length: SLOTS }, (_, i) => hoc.filas[i] ? hoc.filas[i].nombre : ''); values = Array.from({ length: SLOTS }, (_, i) => hoc.filas[i] ? hoc.filas[i].n : ''); }
      else if (/\$J\$46/.test(f.textContent)) { labels = ['Alto', 'Medio', 'Bajo']; values = [hoc.abiertos.ALTO, hoc.abiertos.MEDIO, hoc.abiertos.BAJO]; }
      else if (/\$L\$46/.test(f.textContent)) { labels = ['Alto', 'Medio', 'Bajo']; values = [hoc.fuera.ALTO, hoc.fuera.MEDIO, hoc.fuera.BAJO]; }
      else continue;
      const fill = (cache, arr) => { if (!cache) return; for (const pt of Array.from(cache.getElementsByTagName('c:pt'))) pt.parentNode.removeChild(pt);
        const pc = cache.getElementsByTagName('c:ptCount')[0]; if (pc) pc.setAttribute('val', arr.length);
        arr.forEach((v, i) => { if (v === '' || v == null) return; const pt = doc.createElementNS('http://schemas.openxmlformats.org/drawingml/2006/chart', 'c:pt'); pt.setAttribute('idx', i); const vv = doc.createElementNS('http://schemas.openxmlformats.org/drawingml/2006/chart', 'c:v'); vv.textContent = v; pt.appendChild(vv); cache.appendChild(pt); }); };
      if (cat) fill(cat.getElementsByTagName('c:strCache')[0] || cat.getElementsByTagName('c:numCache')[0], labels);
      fill(val.getElementsByTagName('c:numCache')[0], values);
    }
  }
}

/* Lee un reporte semanal ya hecho (para continuar: pendientes, actividades en proceso, visitas, DNV) */
function leerSemanal(XLSX, wbx) {
  const ws = wbx.Sheets['Reporte Semanal'] || wbx.Sheets[wbx.SheetNames[0]];
  const a = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
  const rowOf = re => a.findIndex(r => re.test(key(r[1])));
  const tabla = (re, cols) => { const h = rowOf(re); if (h < 0) return []; let i = a.findIndex((r, j) => j > h && /^N/.test(key(r[1]))) + 1; const out = [];
    while (i < a.length && typeof a[i][1] === 'number') { const o = {}; for (const [k, c] of Object.entries(cols)) o[k] = a[i][c]; out.push(o); i++; } return out; };
  const fecha = v => typeof v === 'number' ? new Date(Math.round((v - 25569) * 864e5)).toISOString().slice(0, 10) : (v || '');
  const act = tabla(/^3\. ACTIVIDADES/, { fecha: 2, area: 3, riesgo: 4, preocupacion: 5, comentarios: 10, estado: 12 }).filter(x => x.area || x.preocupacion).map(x => ({ ...x, fecha: fecha(x.fecha), fotos: [] }));
  const pen = tabla(/^1\. SEGUIMIENTO/, { texto: 2, accion: 6, responsable: 9, estado: 11 }).filter(x => x.texto);
  const vis = tabla(/^4\. VISITAS/, { fecha: 2, autoridad: 3, motivo: 5, obs: 7, nobs: 11, estado: 12 }).filter(x => x.autoridad).map(x => ({ ...x, fecha: fecha(x.fecha) }));
  const h53 = rowOf(/^OTO/); const pct = v => typeof v === 'number' ? +(v * 100).toFixed(1) : '';
  const avance = h53 >= 0 ? { OTO: pct(a[h53][5]), OPT: pct(a[h53 + 1][5]), IG: pct(a[h53 + 2][5]) } : {};
  const hd = rowOf(/^UNIDAD AUDITADA/); const dnv = [];
  if (hd >= 0) for (let i = hd + 2; i < a.length && (a[i][1] || a[i][11]); i++) dnv.push({ unidad: a[i][1], sgrT: a[i][5], sgrL: a[i][6], cfT: a[i][8], cfL: a[i][9], comentario: a[i][11] });
  const desde = fecha(a[2] && a[2][7]), hasta = fecha(a[2] && a[2][10]);
  return { desde, hasta, actividades: act, pendientes: pen, visitas: vis, avance, dnv };
}

const api = { resumenHOC, eventosSemana, escribirSemanal, leerSemanal, CORTOS, titulo };
if (isNode) module.exports = api; else root.Semanal = api;
})(typeof window !== 'undefined' ? window : globalThis);
