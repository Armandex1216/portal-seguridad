/* Escritura de los entregables Excel del informe mensual sobre las plantillas oficiales (Anexos MEM, Indicadores y CPI). */
(function (root) {
'use strict';
const isNode = typeof module !== 'undefined' && module.exports;
const XP = isNode ? require('./xlsxpatch.js') : root.XlsxPatch;
const M = isNode ? require('./mensual.js') : root.Mensual;
const { key, clean, MESES } = M;
const RX_MES = /(ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|AGOSTO|SETIEMBRE|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE)(\s+(?:DEL?\s+)?)(20\d\d)/i;

function cap(s) { return s.charAt(0) + s.slice(1).toLowerCase(); }
/* reemplaza "OCTUBRE DEL 2026" por el mes/año nuevo en las primeras filas de la hoja */
function retitular(S, mes, anio, maxRow) {
  for (const row of S.rowEls()) {
    const r = +row.getAttribute('r'); if (r > (maxRow || 12)) break;
    for (const c of Array.from(row.getElementsByTagName('c'))) {
      const ref = c.getAttribute('r'); const v = S.get(ref);
      if (typeof v !== 'string') continue;
      if (RX_MES.test(v)) { const nv = v.replace(RX_MES, (m, a, b) => (a === a.toUpperCase() ? MESES[mes - 1] : cap(MESES[mes - 1])) + b + anio); if (nv !== v) S.set(ref, nv); }
      else if (MESES.includes(key(v)) || ['SEPTIEMBRE', 'AGSOTO', 'SETIEMRE', 'OCTUBE', 'NOVIEMRE'].includes(key(v))) S.set(ref, MESES[mes - 1]);
      else if (/^A[NÑ]O\s*:?$/.test(key(v).replace('Ñ', 'N'))) { /* año en la celda siguiente */ }
    }
  }
}
function setYearNext(S, label, anio, maxRow) {
  for (const row of S.rowEls()) { const r = +row.getAttribute('r'); if (r > (maxRow || 12)) break;
    const cells = Array.from(row.getElementsByTagName('c'));
    cells.forEach((c, i) => { const v = S.get(c.getAttribute('r')); if (typeof v === 'string' && key(v).replace(/\s/g, '') === label) { const n = cells[i + 1]; if (n && typeof S.get(n.getAttribute('r')) === 'number') S.set(n.getAttribute('r'), anio); } });
  }
}
/* rango de datos a partir de la fórmula SUM de la fila TOTAL, columna col */
function rango(S, col, desde) {
  for (const row of S.rowEls()) {
    const r = +row.getAttribute('r'); if (r < (desde || 6)) continue;
    const b = S.get('B' + r);
    if (typeof b === 'string' && /^TOTAL/.test(key(b))) {
      const f = S.formula(col + r) || '';
      const m = /SUM\(\$?[A-Z]+\$?(\d+):\$?[A-Z]+\$?(\d+)\)/i.exec(f);
      if (m) return { start: +m[1], end: +m[2], total: r };
      return { start: null, end: r - 1, total: r };
    }
  }
  return null;
}
/* asegura `need` filas de datos en [start,end]; inserta filas dentro del rango si faltan. Devuelve el rango final. */
function asegurar(wb, name, R, need) {
  const have = R.end - R.start + 1;
  if (need > have) { const n = need - have; wb.insertRows(name, R.end, n, R.end - 1 >= R.start ? R.end - 1 : R.end); R = { start: R.start, end: R.end + n, total: R.total + n }; }
  return R;
}
const C = XP.colName, N = XP.colNum;

/* ===================== ANEXOS MEM ===================== */
function escribirAnexos(buf, mdl, extra) {
  extra = extra || {};
  const wb = new XP.Workbook(buf); const mes = mdl.mes, anio = mdl.anio, dias = mdl.dias;
  const has = n => wb.sheetList.some(s => key(s.name) === key(n));
  // ---- Anexo A
  if (has('Anexo A')) {
    const n = wb.sheetList.find(s => key(s.name) === 'ANEXO A').name; const S = wb.sheet(n);
    let R = rango(S, 'E', 7); R = asegurar(wb, n, R, mdl.anexoA.length);
    for (let r = R.start; r <= R.end; r++) {
      const x = mdl.anexoA[r - R.start];
      if (!x) { ['B', 'C', 'D'].forEach(c => S.set(c + r, null)); for (let k = 0; k < 16; k++) S.set(C(5 + k) + r, null); continue; }
      S.set('B' + r, x.tipo); S.set('C' + r, x.ruc ? +x.ruc : null); S.set('D' + r, x.nombre);
      x.v.forEach((v, k) => S.set(C(5 + k) + r, v));
      S.setFormula('U' + r, 'W' + r + '*' + dias + '*8'); S.setFormula('W' + r, 'SUM(E' + r + ':T' + r + ')');
    }
    for (let k = 0; k <= 16; k++) S.setFormula(C(5 + k) + R.total, 'SUM(' + C(5 + k) + R.start + ':' + C(5 + k) + R.end + ')');
  }
  // ---- HORAS H. ACUM
  const hhName = (wb.sheetList.find(s => /^HORAS H/.test(key(s.name))) || {}).name;
  const filas = mdl.filas;
  if (hhName) {
    const S = wb.sheet(hhName);
    const t = S.get('B4'); if (typeof t === 'string') S.set('B4', t.replace(/20\d\d/, anio));
    let R = rango(S, 'S', 8); if (!R.start) R.start = 10;
    R = asegurar(wb, hhName, R, filas.length);
    for (let r = R.start; r <= R.end; r++) {
      const f = filas[r - R.start];
      if (r === R.start) S.set('A' + r, 1); else S.setFormula('A' + r, 'A' + (r - 1) + '+1');
      S.setFormula('B' + r, 'R' + r);
      if (!f) { for (let k = 0; k < 12; k++) S.set(C(3 + k) + r, null); ['R', 'S', 'T', 'V'].forEach(c => S.set(c + r, null)); S.setFormula('U' + r, 'S' + r + '+T' + r); S.set('W' + r, null); S.setFormula('O' + r, 'SUM(C' + r + ':N' + r + ')'); continue; }
      f.meses.forEach((v, k) => S.set(C(3 + k) + r, k < mes ? v : null));
      S.setFormula('O' + r, 'SUM(C' + r + ':N' + r + ')');
      S.set('R' + r, f.nombre); S.set('S' + r, f.empFL); S.set('T' + r, f.obr); S.setFormula('U' + r, 'S' + r + '+T' + r); S.set('V' + r, f.ev);
      S.setFormula('W' + r, f.formula.replace(/^=/, '').replace('{r}', r));
    }
    for (let k = 3; k <= 15; k++) S.setFormula(C(k) + R.total, 'SUM(' + C(k) + R.start + ':' + C(k) + R.end + ')');
    ['S', 'T', 'V', 'W'].forEach(c => S.setFormula(c + R.total, 'SUM(' + c + R.start + ':' + c + R.end + ')'));
    S.setFormula('U' + R.total, 'SUM(U' + R.start + ':U' + R.end + ')+V' + R.total);
  }
  // ---- Anexos 24 a 27 (por tipo de evento)
  const porTipo = { 'ANEXO 24': ['INC'], 'ANEXO 25': ['INCP'], 'ANEXO 26': ['LEVE'], 'ANEXO 27': ['ATP', 'MORTAL'] };
  for (const s of wb.sheetList) {
    const k = key(s.name);
    if (porTipo[k]) {
      const S = wb.sheet(s.name); retitular(S, mes, anio, 12);
      let R = rango(S, 'C', 12); R = asegurar(wb, s.name, R, filas.length);
      for (let r = R.start; r <= R.end; r++) {
        const f = filas[r - R.start];
        for (let c = 6; c <= 27; c++) S.set(C(c) + r, f ? 0 : null);
        if (!f) { ['B', 'C', 'D'].forEach(c => S.set(c + r, null)); continue; }
        S.set('B' + r, f.nombre); S.set('C' + r, f.emp); S.set('D' + r, f.obr); S.setFormula('E' + r, 'SUM(C' + r + ':D' + r + ')');
        for (const e of f.eventos.filter(e => porTipo[k].includes(e.clase))) {
          const tt = +e.tipoTabla; if (tt >= 1 && tt <= 22) { const ref = C(5 + tt) + r; S.set(ref, (+S.get(ref) || 0) + 1); }
        }
        S.setFormula('AB' + r, 'SUM(F' + r + ':AA' + r + ')');
      }
      for (let c = 3; c <= 28; c++) S.setFormula(C(c) + R.total, 'SUM(' + C(c) + R.start + ':' + C(c) + R.end + ')');
    }
    if (k === 'ANEXO 28') {
      const S = wb.sheet(s.name); retitular(S, mes, anio, 12);
      let R = rango(S, 'C', 12); retitular(S, mes, anio, R.start - 1); R = asegurar(wb, s.name, R, filas.length);
      for (let r = R.start; r <= R.end; r++) {
        const f = filas[r - R.start];
        if (!f) { for (let c = 2; c <= 21; c++) S.set(C(c) + r, null); continue; }
        const vals = { B: f.nombre, C: f.emp, D: f.obr, F: f.inc, G: f.incA, H: f.incp, I: f.incpA, J: f.leve, K: f.leveA, L: f.incap, M: f.mortal, O: f.incapA, P: f.mortalA, R: f.dias, S: f.diasA, T: f.hh, U: f.hhA };
        for (const c in vals) S.set(c + r, vals[c]);
        S.setFormula('E' + r, 'SUM(C' + r + ':D' + r + ')'); S.setFormula('N' + r, 'L' + r + '+M' + r); S.setFormula('Q' + r, 'O' + r + '+P' + r);
        S.setFormula('V' + r, 'IFERROR(N' + r + '*1000000/T' + r + ',0)'); S.setFormula('W' + r, 'IFERROR(Q' + r + '*1000000/U' + r + ',0)');
        S.setFormula('X' + r, 'IFERROR(R' + r + '*1000000/T' + r + ',0)'); S.setFormula('Y' + r, 'IFERROR(S' + r + '*1000000/U' + r + ',0)');
        S.setFormula('Z' + r, 'V' + r + '*X' + r + '/1000'); S.setFormula('AA' + r, 'W' + r + '*Y' + r + '/1000');
      }
      const T = R.total;
      for (let c = 3; c <= 21; c++) S.setFormula(C(c) + T, 'SUM(' + C(c) + R.start + ':' + C(c) + R.end + ')');
      S.setFormula('V' + T, 'IFERROR(N' + T + '*1000000/T' + T + ',0)'); S.setFormula('W' + T, 'IFERROR(Q' + T + '*1000000/U' + T + ',0)');
      S.setFormula('X' + T, 'IFERROR(R' + T + '*1000000/T' + T + ',0)'); S.setFormula('Y' + T, 'IFERROR(S' + T + '*1000000/U' + T + ',0)');
      S.setFormula('Z' + T, 'V' + T + '*X' + T + '/1000'); S.setFormula('AA' + T, 'W' + T + '*Y' + T + '/1000');
    }
    if (k === 'ANEXO 29' || k === 'ANEXO 30') {
      const S = wb.sheet(s.name); retitular(S, mes, anio, 8); setYearNext(S, 'ANO:', anio, 8); setYearNext(S, 'AÑO:', anio, 8);
    }
    if (k === 'ANEXO 30') {
      const S = wb.sheet(s.name);
      const atp = (extra.anexo30 || []);
      // filas de datos: desde la 14 hasta antes de las notas; columnas B..U
      const cols = { empresa: 'B', edad: 'C', civil: 'D', instruccion: 'E', experiencia: 'F', hora: 'G', dia: 'H', mes: 'I', lesion: 'J', diasPerdidos: 'L', anexo33: 'M', diasCargo: 'O', incapacidad: 'P', ocupacion: 'R', remuneracion: 'U' };
      for (let i = 0; i < Math.max(atp.length, 1); i++) {
        const r = 14 + i; const a = atp[i] || {};
        for (const [fk, c] of Object.entries(cols)) S.set(c + r, a[fk] == null || a[fk] === '' ? null : (/^\d+(\.\d+)?$/.test(String(a[fk])) && ['L', 'U', 'O'].includes(c) ? +a[fk] : a[fk]));
      }
    }
  }
  return wb.generate();
}

/* ===================== INDICADORES DE SEGURIDAD ===================== */
/* ind: { mes, anio, unidad, leves, atp, mortales, dias, hht, incidentes, insp:{realizadas, observaciones, A,M,B, levA,levM,levB, procA,procM,procB} } */
function escribirIndicadores(buf, ind) {
  const wb = new XP.Workbook(buf); const S = wb.sheet(wb.sheetList[0].name);
  const mes = ind.mes, anio = ind.anio;
  const b1 = S.get('B1'); const yPrev = typeof b1 === 'string' && /20\d\d/.test(b1) ? +b1.match(/20\d\d/)[0] : anio;
  S.set('B1', M.UNIDADES[ind.unidad].nombre.toUpperCase() + ' - ' + anio);
  const nuevoAnio = yPrev !== anio;
  const colMes = m => C(2 + m);           // C..N (enero..diciembre)
  if (nuevoAnio) for (let m = 1; m <= 12; m++) for (const r of [4, 5, 6, 7, 8]) S.set(colMes(m) + r, null);
  const cI = m => C(3 + m);
  if (nuevoAnio) { for (let m = 1; m <= 12; m++) { S.set('C' + (13 + m), null); for (const r of [37, 39, 41, 42, 43, 45, 46, 48, 49, 51, 52]) S.set(cI(m) + r, null); } }
  const putMes = (m, x) => {
    S.set(colMes(m) + 4, x.leves || 0); S.set(colMes(m) + 5, x.atp || 0); S.set(colMes(m) + 6, x.mortales || 0); S.set(colMes(m) + 7, x.dias || 0); S.set(colMes(m) + 8, x.hht || 0);
    S.set('C' + (13 + m), x.incidentes || 0);
    const i = x.insp || {}; const put = (r, v) => S.set(cI(m) + r, v || 0);
    put(37, i.realizadas); put(39, i.observaciones); put(41, i.A); put(42, i.M); put(43, i.B);
    put(45, i.levA); put(46, i.procA); put(48, i.levM); put(49, i.procM); put(51, i.levB); put(52, i.procB);
  };
  for (const [m, x] of Object.entries(ind.historial || {})) if (+m < mes) putMes(+m, x);
  for (let m = mes + 1; m <= 12; m++) { for (const r of [4, 5, 6, 7, 8]) S.set(colMes(m) + r, null); S.set('C' + (13 + m), null); for (const r of [37, 39, 41, 42, 43, 45, 46, 48, 49, 51, 52]) S.set(cI(m) + r, null); }
  putMes(mes, ind);
  S.set('B13', anio);
  // bloque de clasificación de observaciones (mes en curso)
  const i = ind.insp || {};
  S.set('B28', MESES[mes - 1]);
  S.set('C30', i.A || 0); S.set('C31', i.M || 0); S.set('C32', i.B || 0);
  const pct = (l, t) => t ? +(l / t).toFixed(4) : 0;
  S.set('D30', i.A ? pct(i.levA, i.A) : 1); S.setFormula('E30', '1-D30');
  S.set('D31', i.M ? pct(i.levM, i.M) : 1); S.setFormula('E31', '1-D31');
  S.set('D32', i.B ? pct(i.levB, i.B) : 1); S.setFormula('E32', '1-D32');
  return wb.generate();
}

/* ===================== CPI CONSOLIDADO ===================== */
/* cpi: { mes, anio, areas: [[I,II,III,IV]|null x 11], poblacion: [11], resultado } */
function escribirCPI(buf, cpi) {
  const wb = new XP.Workbook(buf); const mes = cpi.mes, anio = cpi.anio;
  const hojaMes = wb.sheetList.find(s => MESES.includes(key(s.name)) || key(s.name) === 'SEPTIEMBRE');
  if (hojaMes) {
    renombrarHoja(wb, hojaMes.name, MESES[mes - 1]);
    const S = wb.sheet(MESES[mes - 1]);
    S.set('J3', MESES[mes - 1]); S.set('J25', MESES[mes - 1]);
    const t = S.get('B2'); if (typeof t === 'string') S.set('B2', t.replace(/20\d\d/, anio));
    // columnas G..Q = MANTENIMIENTO, MEDIO AMBIENTE, GESTIÓN HUMANA, LOGISTICA, PLAN/INFRA, PROYECTOS, SEG. CIVIL, SALUD E HIGIENE, GESTIÓN SOCIAL, GEOLOGÍA BF, TECNOLOGÍA
    const orden = ['MANTENIMIENTO', 'MEDIO AMBIENTE', 'GESTIÓN HUMANA', 'LOGISTICA', 'PLAN/INFRA', 'PROYECTOS', 'SEG. CIVIL', 'SALUD E HIGIENE', 'GESTIÓN SOCIAL', 'GEOLOGÍA BF', 'TECNOLOGÍA'];
    orden.forEach((nm, j) => {
      const idx = M.CPI_AREAS.findIndex(a => a[0] === nm); const v = cpi.areas[idx];
      for (let q = 0; q < 4; q++) S.set(C(7 + j) + (28 + q), v ? +(+v[q] || 0).toFixed(4) : 0);
      S.set(C(7 + j) + 35, v ? 'OK' : '');
    });
    // población (filas 39..49 en el orden del formato)
    const pobOrden = ['MANTENIMIENTO', 'MEDIO AMBIENTE', 'GESTIÓN HUMANA', 'LOGISTICA', 'PLAN/INFRA', 'PROYECTOS', 'SEG. CIVIL', 'TECNOLOGÍA', 'GESTIÓN SOCIAL', 'GEOLOGÍA BF', 'SALUD E HIGIENE'];
    pobOrden.forEach((nm, j) => { const idx = M.CPI_AREAS.findIndex(a => a[0] === nm); S.set('C' + (39 + j), +cpi.poblacion[idx] || 0); });
  }
  const R = wb.sheetList.find(s => /RESUMEN/.test(key(s.name)));
  if (R) {
    const S = wb.sheet(R.name);
    const t = S.get('B2'); const y = typeof t === 'string' && /20\d\d/.test(t) ? +t.match(/20\d\d/)[0] : anio;
    if (typeof t === 'string') S.set('B2', t.replace(/20\d\d/, anio));
    for (let m = 1; m <= 12; m++) {
      const r = 4 + m;
      if (y !== anio && m !== mes) S.set('C' + r, null);
      if (cpi.meses && cpi.meses[m - 1] != null && m < mes) S.set('C' + r, +(+cpi.meses[m - 1]).toFixed(4));
      if (m === mes) S.set('C' + r, +cpi.resultado.toFixed(4));
      if (m > mes) S.set('C' + r, null);
    }
  }
  return wb.generate();
}
function renombrarHoja(wb, viejo, nuevo) {
  if (viejo === nuevo) return;
  const d = wb.xml('xl/workbook.xml');
  for (const s of Array.from(d.getElementsByTagName('sheet'))) if (s.getAttribute('name') === viejo) s.setAttribute('name', nuevo);
  const q = n => /[^A-Za-z0-9_]/.test(n) ? "'" + n.replace(/'/g, "''") + "'" : n;
  wb.eachFormula(f => XP.mapRefs(f, (sheet, ca, c, ra, r, sh) => (sheet && key(sheet.replace(/^'|'$/g, '')) === key(viejo) ? q(nuevo) + '!' : sh) + ca + c + ra + r));
  const s = wb.sheetList.find(x => x.name === viejo); if (s) s.name = nuevo;
  const k = viejo.toUpperCase(); if (wb.sheets[k]) { wb.sheets[nuevo.toUpperCase()] = wb.sheets[k]; wb.sheets[nuevo.toUpperCase()].name = nuevo; delete wb.sheets[k]; }
  const app = wb.text('docProps/app.xml'); if (app) wb.zip.file('docProps/app.xml', app.split('>' + viejo + '<').join('>' + nuevo + '<'));
}

const api = { escribirAnexos, escribirIndicadores, escribirCPI, renombrarHoja };
if (isNode) module.exports = api; else root.MensualXlsx = api;
})(typeof window !== 'undefined' ? window : globalThis);
