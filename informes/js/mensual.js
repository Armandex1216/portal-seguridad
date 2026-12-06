/* Motor del Informe Mensual · fuerza laboral, Anexos MEM, horas hombre, eventos, indicadores, inspecciones y CPI.
   Lee con SheetJS (XLSX). Funciona en navegador y en Node. */
(function (root) {
'use strict';

const MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO', 'SETIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE'];
const MESES_ALT = { SEPTIEMBRE: 8, SETIEMBRE: 8, AGOSTO: 7, AGOS: 7, SET: 8, SEP: 8 };
const mesNom = m => MESES[m - 1];
const mesCap = m => { const s = MESES[m - 1].toLowerCase(); return s[0].toUpperCase() + s.slice(1); };
const diasMes = (y, m) => new Date(Date.UTC(y, m, 0)).getUTCDate();

const clean = s => String(s == null ? '' : s).replace(/[ \s]+/g, ' ').trim();
const key = s => clean(s).toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
const num = v => { if (v == null || v === '') return 0; if (typeof v === 'number') return v; const n = parseFloat(String(v).replace(',', '.')); return isFinite(n) ? n : 0; };

/* ---------- Unidades ---------- */
const UNIDADES = {
  PALLANCATA: { id: 'PALLANCATA', nombre: 'Pallancata', region: 'AYACUCHO', hoc: 'U.O. PALLANCATA', uea: 'UNIDAD PALLANCATA DE CIA ARES S.A.C', titularHH: 'CIA MINERA ARES- U.O. PALLANCATA', prefijo: 'PAL' },
  SELENE: { id: 'SELENE', nombre: 'Selene', region: 'APURIMAC', hoc: 'U. SELENE', uea: 'UNIDAD SELENE DE CIA ARES S.A.C', titularHH: 'CIA MINERA ARES', prefijo: 'SEL' }
};
const TITULAR = { ruc: 20192779333, nombre: 'COMPAÑIA MINERA ARES S.A.C.' };
/* RUC y nombre oficial de empresas (del Anexo A de octubre 2026); se amplía en Configuración */
const RUCS = {"AUSENCO PERU S.R.L.": 20421421669, "COMIN SAC": 20453668984, "CONSUR SAC": 20498174958, "CORPORACIÓN SAYMAR": 20613052977, "ECOQORIS": 20611196696, "EPICA": 20608407821, "ET Y MULTISERVICIOS F.O.C. EIRL": 20610131400, "GEOXPERT SAC": 20487332471, "GESTIÓN DE SERVICIOS AMBIENTALES SAC": 20507850091, "GRUPO RAMOS Y PANUERA SRL": 20603770669, "J&V RESGUARDO SAC.": 20100901481, "MB RENTING SA": 20605414410, "TRASHUMANTES S.A.C.": 20507157794, "INVERSIONES GRUPO JOFAEL S.R.L": 20613165917, "GEOTECNICA Y CONSTRUCCIONES DEL PERU SAC": 20601537193, "GRAMSA CONSULTORIA E INGENIERIA SAC": 20453656200, "EMPRESA DE TRANSMISION AYMARAES SAC": 20547365331, "HUGO MARINO CASTRO ALBA": 10090423644, "PIONEERING COMPANY S.R.L.": 20609090295, "SMETAL GROUP SAC": 20600209991, "ESFAMIN": 20612332585, "EXTILSA PERU SAC": 20501649008};

/* Provincias y ciudades → departamento (para que "ANDAHUAYLAS" cuente como Apurímac, "TRUJILLO" como La Libertad, etc.) */
const DEPTOS = ['AMAZONAS', 'ANCASH', 'APURIMAC', 'AREQUIPA', 'AYACUCHO', 'CAJAMARCA', 'CALLAO', 'CUSCO', 'HUANCAVELICA', 'HUANUCO', 'ICA', 'JUNIN', 'LA LIBERTAD', 'LAMBAYEQUE', 'LIMA', 'LORETO', 'MADRE DE DIOS', 'MOQUEGUA', 'PASCO', 'PIURA', 'PUNO', 'SAN MARTIN', 'TACNA', 'TUMBES', 'UCAYALI'];
const PROV = {
  AYACUCHO: ['HUAMANGA', 'CANGALLO', 'HUANCA SANCOS', 'HUANTA', 'LA MAR', 'LUCANAS', 'PARINACOCHAS', 'PAUCAR DEL SARA SARA', 'SUCRE', 'VICTOR FAJARDO', 'VILCAS HUAMAN', 'CORACORA', 'PUQUIO', 'PAUZA', 'QUEROBAMBA', 'SAN JAVIER DE ALPABAMBA', 'PULLO', 'CHUMPI', 'OYOLO', 'SAN FRANCISCO'],
  APURIMAC: ['ABANCAY', 'ANDAHUAYLAS', 'ANTABAMBA', 'AYMARAES', 'COTABAMBAS', 'CHINCHEROS', 'GRAU', 'CHALHUANCA', 'CHUQUIBAMBILLA', 'TAMBOBAMBA', 'TALAVERA', 'SAN JERONIMO', 'HUAQUIRCA', 'IZCAHUACA', 'ISCAHUACA', 'COTARUSE', 'PAMPAMARCA'],
  CUSCO: ['CUZCO', 'SICUANI', 'ESPINAR', 'QUILLABAMBA', 'URUBAMBA', 'CALCA', 'ANTA', 'CANCHIS', 'CHUMBIVILCAS', 'SANTO TOMAS'],
  'LA LIBERTAD': ['TRUJILLO', 'CHEPEN', 'PACASMAYO', 'OTUZCO', 'HUAMACHUCO'],
  AREQUIPA: ['CAMANA', 'CAYLLOMA', 'CHIVAY', 'ORCOPAMPA', 'CASTILLA', 'CONDESUYOS', 'ISLAY', 'MOLLENDO', 'LA UNION', 'CARAVELI', 'CHALA', 'APLAO'],
  LIMA: ['HUACHO', 'HUARAL', 'CAÑETE', 'CANETE', 'BARRANCA', 'HUAURA', 'CHANCAY'],
  JUNIN: ['HUANCAYO', 'TARMA', 'JAUJA', 'LA OROYA', 'SATIPO', 'CHANCHAMAYO'],
  PUNO: ['JULIACA', 'AZANGARO', 'ILAVE', 'MELGAR', 'AYAVIRI'],
  ANCASH: ['HUARAZ', 'CHIMBOTE', 'CASMA', 'HUARI'],
  ICA: ['NAZCA', 'NASCA', 'PISCO', 'CHINCHA'],
  MOQUEGUA: ['ILO'], TACNA: [], HUANCAVELICA: [], CAJAMARCA: ['JAEN', 'CHOTA'], PIURA: ['SULLANA', 'TALARA', 'PAITA'], LAMBAYEQUE: ['CHICLAYO'], CALLAO: [], HUANUCO: ['TINGO MARIA'], LORETO: ['IQUITOS'], UCAYALI: ['PUCALLPA'], 'SAN MARTIN': ['TARAPOTO', 'MOYOBAMBA']
};
const PAISES = ['VENEZUELA', 'CHILE', 'COLOMBIA', 'BOLIVIA', 'ECUADOR', 'ARGENTINA', 'BRASIL', 'BRAZIL', 'MEXICO', 'ESPAÑA', 'ESPANA', 'ESTADOS UNIDOS', 'USA', 'EEUU', 'CANADA', 'CHINA', 'AUSTRALIA', 'SUDAFRICA', 'REINO UNIDO', 'INGLATERRA', 'ALEMANIA', 'FRANCIA', 'ITALIA', 'CUBA', 'PARAGUAY', 'URUGUAY', 'PANAMA', 'COSTA RICA', 'FINLANDIA', 'SUECIA', 'JAPON', 'INDIA', 'EXTRANJERO'];
function deptoDe(lugar) {
  const k = key(lugar).replace(/[.\-]/g, ' ').replace(/\s+/g, ' ').trim();
  if (!k) return '';
  if (DEPTOS.includes(k)) return k;
  for (const d of DEPTOS) if (k.startsWith(d + ' ') || k.endsWith(' ' + d)) return d;
  for (const d in PROV) if (PROV[d].some(p => k === p || k.startsWith(p + ' ') || k.endsWith(' ' + p))) return d;
  if (PAISES.some(p => k === key(p) || k.includes(key(p)))) return 'EXTRANJERO';
  return k;
}
/* LOCAL = pertenece a comunidad · REGIONAL = nació en el departamento de la unidad · EXTRANJERO = otro país · NACIONAL = resto */
function clasificar(comunidad, lugar, region) {
  if (key(comunidad) === 'SI') return 'L';
  const d = deptoDe(lugar);
  if (d === region) return 'R';
  if (d === 'EXTRANJERO') return 'X';
  return 'N';
}

/* ---------- utilidades de hojas ---------- */
function aoaOf(XLSX, ws) {
  // siempre desde A1, para que los índices de columna sean absolutos (A=0, B=1, …)
  if (!ws || !ws['!ref']) return [];
  const r = XLSX.utils.decode_range(ws['!ref']); r.s.c = 0; r.s.r = 0;
  return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', range: r });
}
function findHeader(aoa, must) {
  for (let i = 0; i < Math.min(aoa.length, 30); i++) { const r = aoa[i].map(key); if (must.every(m => r.some(c => c === m || c.startsWith(m)))) return i; }
  return -1;
}
function colIdx(head, names, from) { const H = head.map(key); for (const n of names) { const i = H.findIndex((h, j) => j >= (from || 0) && (h === key(n))); if (i >= 0) return i; } for (const n of names) { const i = H.findIndex((h, j) => j >= (from || 0) && h.startsWith(key(n))); if (i >= 0) return i; } return -1; }
function findSheet(wb, pats) { return wb.SheetNames.find(n => pats.some(p => p.test(key(n)))); }
function parseD(v) {
  if (v == null || v === '') return null;
  if (typeof v === 'number') return new Date(Math.round((v - 25569) * 864e5));
  if (v instanceof Date) return new Date(Date.UTC(v.getFullYear(), v.getMonth(), v.getDate()));
  const m = String(v).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/); return m ? new Date(Date.UTC(+m[3], +m[2] - 1, +m[1])) : null;
}

/* ---------- Nombres de empresas: normalización y emparejamiento ---------- */
const STOP = new Set(['SAC', 'SA', 'SRL', 'EIRL', 'SCRL', 'SAA', 'S', 'A', 'C', 'E', 'I', 'R', 'L', 'DE', 'DEL', 'LA', 'LOS', 'Y', 'E', 'EL', 'EMPRESA', 'CONTRATISTAS', 'CONTRATISTA', 'GENERALES', 'GENERAL', 'GRUPO', 'PERU', 'SERVICIOS', 'SERVICIO', 'MULTISERVICIOS', 'INGENIERIA', 'CONSTRUCTORA', 'CORPORACION', 'COMPANY', 'CIA', 'INVERSIONES', 'CONSULTORES', 'CONSULTORIA', 'MINEROS', 'MINERA', 'MINERIA', 'Y', 'COMPANIA', 'SOLUCIONES', 'SOLUTIONS', 'GROUP', 'TRANSPORTES', 'OF', 'LIMA']);
function toks(name) {
  return key(name).replace(/\(.*?\)/g, m => ' ' + m.slice(1, -1) + ' ').replace(/(^|[^A-Z])S\.?\s?A\.?\s?C\.?(?![A-Z])/g, '$1 SAC ').replace(/(^|[^A-Z])E\.?\s?I\.?\s?R\.?\s?L\.?(?![A-Z])/g, '$1 EIRL ').replace(/(^|[^A-Z])S\.?\s?C?\.?\s?R\.?\s?L\.?(?![A-Z])/g, '$1 SRL ')
    .replace(/&/g, ' Y ').replace(/[^A-Z0-9 ]/g, ' ').split(/\s+/).filter(Boolean)
    .reduce((acc, t) => { if (t.length === 1 && acc.length && acc[acc.length - 1].solo) { acc[acc.length - 1].t += t; } else acc.push({ t, solo: t.length === 1 }); return acc; }, [])
    .map(x => x.t);
}
const sig = name => toks(name).filter(t => !STOP.has(t) && t.length > 1);
function lev(a, b) { const m = a.length, n = b.length; if (Math.abs(m - n) > 2) return 9; const d = Array.from({ length: m + 1 }, (_, i) => [i]); for (let j = 1; j <= n; j++) d[0][j] = j; for (let i = 1; i <= m; i++) for (let j = 1; j <= n; j++) d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); return d[m][n]; }
const tokEq = (a, b) => a === b || (a.length >= 5 && b.length >= 5 && lev(a, b) <= (Math.min(a.length, b.length) >= 8 ? 2 : 1));
function acronym(name) { return toks(name).filter(t => !['SAC', 'SA', 'SRL', 'EIRL', 'SCRL', 'DE', 'DEL', 'LA', 'Y', 'E', 'EL', 'S', 'A', 'C'].includes(t)).map(t => t[0]).join(''); }
function score(a, b) {
  if (key(a) === key(b)) return 1;
  const A = sig(a), B = sig(b);
  if (A.length && B.length) {
    const hit = A.filter(x => B.some(y => tokEq(x, y))).length;
    const s = hit / Math.min(A.length, B.length);
    if (s > 0) return s * (hit >= 1 ? 1 : 0.5);
  }
  const ta = toks(a).filter(t => !['SAC', 'SA', 'SRL', 'EIRL', 'SCRL'].includes(t)), tb = toks(b).filter(t => !['SAC', 'SA', 'SRL', 'EIRL', 'SCRL'].includes(t));
  if (ta.length === 1 && ta[0].length >= 3 && ta[0] === acronym(b)) return 0.9;
  if (tb.length === 1 && tb[0].length >= 3 && tb[0] === acronym(a)) return 0.9;
  return 0;
}
function esTitular(name) { const k = key(name); return /^CIA\b|^CIA -|COMPA[NÑ]IA MINERA ARES|^ARES\b|MINERA ARES|CIA MINERA|CIA\. MINERA|OF\. LIMA/.test(k) || k === 'CIA'; }
/* empareja un nombre contra una lista de nombres; devuelve índice o -1. `map` = alias guardados {KEY(nombre): nombreDestino} */
function matchEmpresa(name, list, map) {
  if (map) { const d = map[key(name)]; if (d) { const i = list.findIndex(x => key(x) === key(d)); if (i >= 0) return i; } }
  let best = -1, bs = 0;
  list.forEach((x, i) => { const s = score(name, x); if (s > bs) { bs = s; best = i; } });
  return bs >= 0.99 || (bs >= 0.5 && sig(name).length) ? best : -1;
}

/* ---------- Fuerza laboral ---------- */
function leerFuerzaLaboral(XLSX, wb, unidadId) {
  const U = UNIDADES[unidadId]; const warn = [];
  const out = { cia: [], eecc: [], visitas: [], eventuales: [], warn };
  // compañía
  const shC = findSheet(wb, [/^CIA\b/, /CIA MINERA/, /^COMPA/]);
  if (shC) {
    const a = aoaOf(XLSX, wb.Sheets[shC]); const h = findHeader(a, ['APELLIDOS Y NOMBRES']);
    if (h >= 0) {
      const H = a[h]; const iN = colIdx(H, ['APELLIDOS Y NOMBRES']), iT = colIdx(H, ['TIPO (EMPLEADO U OBRERO)', 'TIPO', 'CATEGORIA']), iS = colIdx(H, ['SEXO']), iC = colIdx(H, ['PERTENECE A COMUNIDAD', 'COMUNIDAD']), iD = colIdx(H, ['DEPARTAMENTO']), iDni = colIdx(H, ['DNI']), iSub = colIdx(H, ['SUB DIVISION']), iCese = colIdx(H, ['FECHA DE CESE']);
      for (const r of a.slice(h + 1)) {
        if (!clean(r[iN])) continue;
        const tipo = key(r[iT]);
        const cat = tipo.startsWith('OBR') ? 'O' : tipo.startsWith('EMP') ? 'E' : tipo.startsWith('PRACT') ? 'P' : '?';
        out.cia.push({ nombre: clean(r[iN]), dni: clean(r[iDni]), cat, sexo: sexoDe(r[iS]), com: clean(r[iC]), lugar: clean(r[iD]), area: clean(r[iSub]), cese: clean(r[iCese]) });
      }
    }
  } else warn.push('No se encontró la hoja de personal de compañía (CIA).');
  // contratistas
  const shE = findSheet(wb, [/^HC EECC/, /EECC/, /CONTRAT/]);
  if (shE) {
    const a = aoaOf(XLSX, wb.Sheets[shE]); const h = findHeader(a, ['APELLIDOS Y NOMBRES', 'EMPRESA']);
    if (h >= 0) {
      const H = a[h]; const iE = colIdx(H, ['EMPRESA']), iN = colIdx(H, ['APELLIDOS Y NOMBRES']), iT = colIdx(H, ['CATEGORIA (EMPLEADO U OBRERO)', 'CATEGORIA', 'TIPO']), iS = colIdx(H, ['SEXO']), iC = colIdx(H, ['COMUNIDAD']), iD = colIdx(H, ['DEPARTAMENTO']), iDni = colIdx(H, ['NRO. DE DNI', 'DNI']);
      let last = '';
      for (const r of a.slice(h + 1)) {
        if (!clean(r[iN])) continue;
        const emp = clean(r[iE]) || last; last = emp;
        const tipo = key(r[iT]);
        out.eecc.push({ empresa: emp, nombre: clean(r[iN]), dni: clean(r[iDni]), cat: tipo.startsWith('OBR') ? 'O' : 'E', sexo: sexoDe(r[iS]), com: clean(r[iC]), lugar: clean(r[iD]) });
      }
    }
  } else warn.push('No se encontró la hoja HC EECC de contratistas.');
  // visitas y eventuales
  for (const [pats, dest] of [[[/VISITA/], 'visitas'], [[/EVENTUAL/], 'eventuales']]) {
    const sh = findSheet(wb, pats); if (!sh) continue;
    const a = aoaOf(XLSX, wb.Sheets[sh]); const h = findHeader(a, ['EMPRESA', 'DIAS']); if (h < 0) continue;
    const H = a[h]; const iE = colIdx(H, ['EMPRESA']), iR = colIdx(H, ['RUC']), iN = colIdx(H, ['APELLIDOS Y NOMBRES']), iD = colIdx(H, ['DIAS']);
    for (const r of a.slice(h + 1)) {
      const emp = clean(r[iE]); if (!emp) continue;
      const dias = num(r[iD]);
      out[dest].push({ empresa: emp, ruc: clean(r[iR]), nombre: clean(r[iN]), dias: dias > 0 ? Math.round(dias) : 1 });
    }
  }
  const sinSexo = [...out.cia, ...out.eecc].filter(p => !p.sexo);
  for (const p of sinSexo) { p.sexo = adivinaSexo(p.nombre); p.sexoAdivinado = true; }
  if (sinSexo.length) warn.push(sinSexo.length + ' trabajador(es) sin sexo en la fuerza laboral: se asignó por el nombre (' + sinSexo.filter(p => p.sexo === 'F').length + ' mujeres). Revísalos en la tabla de personal sin sexo.');
  out.sinSexo = sinSexo.map(p => ({ dni: p.dni, nombre: p.nombre, empresa: p.empresa || 'CIA', sexo: p.sexo }));
  return out;
}
function sexoDe(v) { const k = key(v); return k.startsWith('F') ? 'F' : k.startsWith('M') ? 'M' : ''; }
/* cuando falta el sexo se sugiere por el nombre (se marca para revisión) */
const FEM = new Set('MILAGROS ROSARIO CARMEN RUTH LUZ ISABEL MARIBEL NOEMI BEATRIZ INES DOLORES MERCEDES SOLEDAD MARLENE KATHERINE KATHERIN KAREN JENNIFER LIZ NANCY ELIZABETH RAQUEL ESTHER EDITH JUDITH MIRIAM MARISOL LISBETH YENNY JENNY GLADYS ROCIO PILAR CONSUELO AMPARO MARGOT LOURDES IRIS ABIGAIL SHIRLEY EVELYN MADELEYNE YAMILE NATALY NATALI NAYELI ARACELI DEYSI DAISY SUSAN GISELLE GISELL MARYORI MAYUMI NOHEMI ZORAIDA YAQUELIN JAQUELINE JACKELINE MERY MARY BETTY KELLY SHEYLA ROSMERY LIZBETH YESENIA'.split(' '));
const MASC_A = new Set('BAUTISTA JOSHUA LUCA NICOLA ZACARIAS ELIAS GARCIA'.split(' '));
function adivinaSexo(nombre) {
  const t = key(nombre).split(/\s+/).filter(Boolean); if (!t.length) return 'M';
  const isF = w => FEM.has(w) || (w.length > 2 && w.endsWith('A') && !MASC_A.has(w));
  const last = t[t.length - 1], prev = t.length >= 4 ? t[t.length - 2] : '';
  return (isF(last) || FEM.has(prev)) ? 'F' : 'M';
}

/* ---------- Anexo A (clasificación) ---------- */
const COLS16 = []; for (const c of ['O', 'E']) for (const s of ['M', 'F']) for (const l of ['L', 'R', 'N', 'X']) COLS16.push(c + s + l);
function conteo16(personas, region, sexoFix) {
  const v = Array(16).fill(0);
  for (const p of personas) {
    const sx = (sexoFix && sexoFix[p.dni]) || p.sexo || 'M';
    const i = COLS16.indexOf((p.cat === 'O' ? 'O' : 'E') + sx + clasificar(p.com, p.lugar, region));
    if (i >= 0) v[i]++;
  }
  return v;
}
/* devuelve filas del Anexo A: titular + contratistas (orden alfabético) */
function anexoA(fl, unidadId, cfg, ordenPrevio) {
  cfg = cfg || {}; const U = UNIDADES[unidadId];
  const rucs = {}, disp = {}; for (const [k, v] of Object.entries(Object.assign({}, RUCS, cfg.rucs || {}))) { rucs[key(k)] = v; disp[key(k)] = clean(k); } delete rucs[key(TITULAR.nombre)];
  const ciaPers = fl.cia.filter(p => p.cat === 'E' || p.cat === 'O');
  const rows = [{ tipo: 'TITULAR', ruc: TITULAR.ruc, nombre: TITULAR.nombre, v: conteo16(ciaPers, U.region, cfg.sexoFix), titular: true }];
  const by = new Map();
  for (const p of fl.eecc) { const k = key(p.empresa); if (!by.has(k)) by.set(k, { nombre: p.empresa, pers: [] }); by.get(k).pers.push(p); }
  const visRuc = {}; for (const x of [...fl.visitas, ...fl.eventuales]) if (/^\d{11}$/.test(x.ruc)) visRuc[key(x.empresa)] = +x.ruc;
  const cont = [...by.values()].map(e => {
    const canon = Object.keys(rucs);
    let nombre = (cfg.anexoNombre || {})[key(e.nombre)] || '';
    let ruc = '';
    if (!nombre) { const i = matchEmpresa(e.nombre, canon, null); if (i >= 0) { nombre = disp[canon[i]]; ruc = rucs[canon[i]]; } }
    if (!ruc && nombre) ruc = rucs[key(nombre)] || '';
    if (!ruc) ruc = visRuc[key(e.nombre)] || '';
    return { tipo: 'EMPRESA CONEXA', ruc, nombre: nombre || e.nombre.toUpperCase(), fuente: e.nombre, v: conteo16(e.pers, U.region, cfg.sexoFix) };
  });
  // mismo orden del Anexo A anterior; las empresas nuevas van al final en orden alfabético
  const ord = (ordenPrevio || []).filter(o => !esTitular(o.nombre) && key(o.nombre) !== key(TITULAR.nombre));
  const pos = x => { let i = ord.findIndex(o => key(o.nombre) === key(x.nombre)); if (i < 0) i = matchEmpresa(x.nombre, ord.map(o => o.nombre)); if (i < 0 && x.fuente) i = matchEmpresa(x.fuente, ord.map(o => o.nombre)); return i; };
  for (const x of cont) { const i = pos(x); if (i >= 0) { x.nombre = ord[i].nombre; if (!x.ruc && ord[i].ruc) x.ruc = ord[i].ruc; } x._o = i < 0 ? 1e6 : i; }
  cont.sort((a, b) => a._o - b._o || key(a.nombre).localeCompare(key(b.nombre)));
  return rows.concat(cont);
}

/* ---------- Horas hombre del mes por empresa ---------- */
/* lista = nombres de empresas del cuadro acumulado (fila "HORAS H. ACUM"); devuelve filas emparejadas y nuevas */
function horasHombre(fl, unidadId, year, month, lista, cfg) {
  cfg = cfg || {}; const U = UNIDADES[unidadId]; const dias = diasMes(year, month);
  const map = Object.assign({}, cfg.empresaMap || {});
  const rows = (lista || []).map(n => ({ nombre: n, emp: 0, obr: 0, ev: 0, evDias: 0, fuentes: [] }));
  const titIdx = () => { let i = rows.findIndex(r => esTitular(r.nombre)); if (i < 0) { rows.unshift({ nombre: U.titularHH, emp: 0, obr: 0, ev: 0, evDias: 0, fuentes: [], nuevo: true }); i = 0; } return i; };
  const get = (name, isTit) => {
    if (isTit || esTitular(name)) return rows[titIdx()];
    let i = matchEmpresa(name, rows.map(r => r.nombre), map);
    if (i < 0) { rows.push({ nombre: clean(name).toUpperCase(), emp: 0, obr: 0, ev: 0, evDias: 0, fuentes: [], nuevo: true }); i = rows.length - 1; }
    const r = rows[i]; if (!r.fuentes.includes(clean(name))) r.fuentes.push(clean(name)); return r;
  };
  const t = get(U.titularHH, true);
  for (const p of fl.cia) { if (p.cat === 'O') t.obr++; else t.emp++; }   // practicantes cuentan como empleados
  t.fuentes.push('Personal de compañía');
  for (const p of fl.eecc) { const r = get(p.empresa); if (p.cat === 'O') r.obr++; else r.emp++; }
  const excl = (cfg.excluirVisitas || EXCLUIR_VISITAS).map(key);
  const excluidas = [];
  for (const v of [...fl.visitas, ...fl.eventuales]) {
    if (excl.some(x => x && (key(v.empresa) === x || key(v.empresa).startsWith(x + ' ') || sig(v.empresa).includes(x)))) { excluidas.push(v); continue; }
    const r = get(v.empresa); r.ev++; r.evDias += v.dias;
  }
  for (const r of rows) { r.hh = (r.emp + r.obr) * 8 * dias + r.evDias * 8; r.formula = '=(U{r}*8*' + dias + ')' + (r.evDias ? '+(' + r.evDias + '*8)' : ''); }
  return { dias, rows: rows, excluidas };
}
/* visitas de autoridades que no suman horas hombre (fiscalizaciones); editable en Configuración */
const EXCLUIR_VISITAS = ['OSINERGMIN', 'SUNAFIL', 'OEFA', 'ANA', 'SENACE', 'MINEM', 'DREM', 'DIRESA', 'SUCAMEC', 'DIGESA'];

/* ---------- Anexos del mes anterior (historial acumulado) ---------- */
function totalRange(aoa, col) {
  // busca la fila TOTAL en la columna B y lee el rango del SUM de la columna indicada
  for (let i = 5; i < aoa.length; i++) if (/^TOTAL/.test(key(aoa[i][1]))) return { totalRow: i };
  return null;
}
function leerAnexosPrevios(XLSX, wb) {
  const res = { companias: [], anio: null, mes: null };
  const sh = findSheet(wb, [/^HORAS H/]); if (!sh) return null;
  const a = aoaOf(XLSX, wb.Sheets[sh]);
  const tit = a.slice(0, 6).map(r => r.map(clean).join(' ')).join(' ');
  const my = tit.match(/(20\d\d)/); if (my) res.anio = +my[1];
  const h = a.findIndex(r => key(r[2]) === 'ENERO'); if (h < 0) return null;
  for (let i = h + 1; i < a.length; i++) {
    const r = a[i]; const n = clean(r[17]) ? String(r[17]) : String(r[1] || '');
    if (/^TOTAL/.test(key(r[1])) || /^TOTAL/.test(key(r[17]))) break;
    if (!clean(n) || /^=/.test(n)) continue;
    res.companias.push({ nombre: n, meses: Array.from({ length: 12 }, (_, k) => num(r[2 + k])) });
  }
  // último mes con datos
  let last = 0; for (let k = 0; k < 12; k++) if (res.companias.some(c => c.meses[k] > 0)) last = k + 1;
  res.mes = last;
  // orden y nombres del Anexo A anterior
  const sA = wb.SheetNames.find(n => key(n) === 'ANEXO A');
  res.ordenA = [];
  if (sA) { const b = aoaOf(XLSX, wb.Sheets[sA]); for (let i = 6; i < b.length; i++) { if (/^TOTAL/.test(key(b[i][1]))) break; const nm = String(b[i][3] || '').trim(); if (nm) res.ordenA.push({ nombre: nm, ruc: b[i][2] }); } }
  // acumulados del Anexo 28
  const s28 = findSheet(wb, [/ANEXO 28/]);
  if (s28) {
    const b = aoaOf(XLSX, wb.Sheets[s28]);
    const hh = b.findIndex(r => key(r[2]) === 'EMPLEADOS');
    for (let i = hh + 1; i < b.length; i++) {
      const r = b[i]; if (/^TOTAL/.test(key(r[1]))) break; if (!clean(r[1])) continue;
      const c = res.companias.find(x => key(x.nombre) === key(r[1])) || res.companias[matchEmpresa(r[1], res.companias.map(x => x.nombre))];
      const acum = { inc: num(r[6]), incp: num(r[8]), leve: num(r[10]), incap: num(r[14]), mortal: num(r[15]), dias: num(r[18]) };
      acum.mes = { inc: num(r[5]), incp: num(r[7]), leve: num(r[9]), incap: num(r[11]), mortal: num(r[12]), dias: num(r[17]) };
      if (c) c.acum = acum; else res.companias.push({ nombre: clean(r[1]), meses: Array(12).fill(0), acum });
    }
  }
  return res;
}

/* ---------- Eventos (accidentes / incidentes) desde ConsultaEvento ---------- */
const CLASES = { INC: 'Incidente', INCP: 'Incidente peligroso', LEVE: 'Accidente leve', ATP: 'Accidente con tiempo perdido', MORTAL: 'Accidente mortal', DAP: 'Daño a la propiedad', NO: 'No se reporta' };
function eventosMes(rows, unidadId, year, month) {
  const U = UNIDADES[unidadId]; const g = (o, k) => { for (const x in o) if (key(x) === key(k)) return o[x]; return ''; };
  return rows.filter(r => !/HALLAZGO/.test(key(g(r, 'TIPO DE EVENTO'))) && key(g(r, 'UNIDAD/DEPENDENCIA')) === key(U.hoc)).map(r => {
    const d = parseD(g(r, 'FECHA DEL EVENTO')) || parseD(g(r, 'FECHA DEL REPORTE'));
    return { r, d };
  }).filter(x => x.d && x.d.getUTCFullYear() === year && x.d.getUTCMonth() + 1 === month).map(({ r, d }) => {
    const te = key(g(r, 'TIPO DE EVENTO')), cl = key(g(r, 'CLASIFICACION') || g(r, 'CLASIFICACIÓN'));
    let clase = 'INC';
    if (/TRANSITO|FUERA DE LA UNIDAD/.test(te)) clase = 'NO';
    else if (/MORTAL/.test(cl)) clase = 'MORTAL';
    else if (/TIEMPO PERDIDO|INCAPACIT/.test(cl)) clase = 'ATP';
    else if (/LEVE/.test(cl)) clase = 'LEVE';
    else if (/PELIGROSO/.test(cl)) clase = 'INCP';
    else if (/DANO|PROPIEDAD/.test(cl)) clase = 'DAP';
    const rep = clean(g(r, 'REPORTADO POR')); const i = rep.indexOf(' - ');
    const empresa = /CONTRA/.test(key(g(r, 'TIPO USUARIO'))) && i > 0 ? rep.slice(i + 3) : 'CIA';
    return { codigo: clean(g(r, 'CÓDIGO') || g(r, 'CODIGO')), fecha: d.toISOString().slice(0, 10), tipoEvento: clean(g(r, 'TIPO DE EVENTO')), clasificacion: clean(g(r, 'CLASIFICACIÓN') || g(r, 'CLASIFICACION')),
      clase, empresa, reporta: rep, descripcion: clean(g(r, 'DESCRIPCIÓN DEL EVENTO') || g(r, 'DESCRIPCION DEL EVENTO')), riesgo: clean(g(r, 'RIESGO CRÍTICO ASOCIADO')), tipoTabla: '', dias: 0,
      nota: !cl && /ACCIDENTE/.test(te) ? 'Accidente sin clasificación en Safety HOC: revisa la clase.' : '' };
  }).sort((a, b) => a.fecha.localeCompare(b.fecha));
}

/* ---------- Inspecciones planeadas (INPListaExcel) ---------- */
function inspecciones(rows, unidadId, year, month) {
  const U = UNIDADES[unidadId]; const g = (o, k) => { for (const x in o) if (key(x) === key(k)) return o[x]; return ''; };
  // líneas numeradas "1. …", "2) …" → {n, texto}
  const lines = s => String(s || '').replace(/\r/g, '').split('\n').map(x => x.trim()).filter(x => /^\d+\s*[.)-]/.test(x)).map(x => ({ n: +x.match(/^\d+/)[0], texto: x.replace(/^\d+\s*[.)-]\s*/, '') }));
  const obsLista = [];
  const lst = rows.filter(r => key(g(r, 'UNIDAD/DEPENDENCIA')) === key(U.hoc) && /PLANEADA/.test(key(g(r, 'TIPO DE INSPECCION'))))
    .filter(r => { const d = parseD(g(r, 'FECHA INSPECCION') || g(r, 'FECHA INSPECCIÓN')); return d && d.getUTCFullYear() === year && d.getUTCMonth() + 1 === month; })
    .map(r => {
      const codigo = clean(g(r, 'CODIGO') || g(r, 'CÓDIGO')), area = clean(g(r, 'AREA INSPECCIONADA') || g(r, 'ÁREA INSPECCIONADA'));
      const obs = lines(g(r, 'PROBLEMA'));
      const est = lines(g(r, 'ESTADO PLAN ACCION') || g(r, 'ESTADO PLAN ACCIÓN'));
      // cada observación toma el estado de su plan de acción con el mismo número (si no hay, el estado de la inspección)
      const cerradaInsp = /CERRAD/.test(key(g(r, 'ESTADO')));
      obs.forEach((o, i) => { const e = est.find(x => x.n === o.n) || est[i]; const cerrada = e ? /CERRAD/.test(key(e.texto)) : cerradaInsp;
        obsLista.push({ id: codigo + '#' + o.n, codigo, area, n: o.n, texto: o.texto, cerrada }); });
      const cerr = obsLista.filter(x => x.codigo === codigo && x.cerrada).length;
      return { codigo, area, fecha: clean(g(r, 'FECHA INSPECCION') || g(r, 'FECHA INSPECCIÓN')), tipo: clean(g(r, 'TIPO DE INSPECCION PLANEADA') || g(r, 'TIPO DE INSPECCIÓN PLANEADA')), estado: clean(g(r, 'ESTADO')), obs: obs.length, cerradas: cerr };
    });
  const obs = obsLista.length, lev = obsLista.filter(x => x.cerrada).length;
  return { lista: lst, observacionesLista: obsLista, realizadas: lst.length, observaciones: obs, levantadas: lev, enProceso: obs - lev };
}
/* conteos por clase a partir de la clasificación de cada observación ({id: 'A'|'M'|'B'}) */
function conteoClases(obsLista, clases) {
  const r = { A: 0, M: 0, B: 0, levA: 0, levM: 0, levB: 0, procA: 0, procM: 0, procB: 0 };
  for (const o of obsLista) { const c = (clases && clases[o.id]) || 'B'; r[c]++; if (o.cerrada) r['lev' + c]++; else r['proc' + c]++; }
  return r;
}
/* incidentes/accidentes del año hasta el mes, por clase (para cruzar con los acumulados) */
function eventosAnio(rows, unidadId, year, month) {
  const out = { INC: 0, INCP: 0, LEVE: 0, ATP: 0, MORTAL: 0, DAP: 0, NO: 0 };
  for (let m = 1; m <= month; m++) for (const e of eventosMes(rows, unidadId, year, m)) out[e.clase]++;
  return out;
}
/* ---------- CPI ---------- */
/* CPI de un área. Usa la hoja resumen del mes ("FORMATO DE PUNTUACIÓN POR ÁREAS : AREA Y EC."), que ya pondera
   el área con su contratista (p. ej. Mantenimiento 90 % + MITTA 10 %) y trae la población. Si no existe, usa la primera hoja. */
function hojaResumenCpi(wb) {
  return wb.SheetNames.find(n => { const a = aoaOf(XLSX_(), wb.Sheets[n]).slice(0, 4).map(r => r.join(' ')).join(' '); return /PUNTACION POR AREAS|PUNTUACION POR AREAS/.test(key(a)); });
}
let _X = null; const XLSX_ = () => _X;
function leerCpiArea(XLSX, wb, wbFirst) {
  _X = XLSX;
  const w1 = wbFirst || wb; const a1 = aoaOf(XLSX, w1.Sheets[w1.SheetNames[0]]);
  let area = '', mes = '';
  for (const r of a1.slice(0, 12)) for (const c of r) { const k = key(c); if (k.startsWith('AREA/EC')) area = clean(String(c).split(':').slice(1).join(':')); if (k.startsWith('FECHA:')) mes = clean(String(c).split(':')[1]); }
  const find = (a, re, P) => { for (let i = 0; i < a.length; i++) if (re.test(key(a[i][0]) + ' ' + key(a[i][1]))) { for (let j = i; j < i + 4 && j < a.length; j++) if (typeof a[j][P] === 'number') return a[j][P]; } return null; };
  const RX = [/I\. CUMPLIMIENTO/, /II\. SEGUIMIENTO/, /III\. ENTREVISTAS/, /IV\. REVISION/];
  let v = RX.map(re => find(a1, new RegExp('^' + re.source), 15)), poblacion = null, combinado = false, partes = [];
  const hr = hojaResumenCpi(wb);
  if (hr) {
    const a = aoaOf(XLSX, wb.Sheets[hr]);
    const filas = RX.map(re => a.find(r => re.test(key(r[1]))));
    if (filas.every(Boolean)) {
      // última columna numérica de cada fila = promedio ponderado final
      const last = r => { for (let j = r.length - 1; j >= 2; j--) if (typeof r[j] === 'number') return r[j]; return null; };
      const vv = filas.map(last); if (vv.every(x => x != null)) { v = vv; combinado = true; }
    }
    // tabla de población: filas con nombre en B, número en C y peso en D, cerrada por la suma
    const pi = a.findIndex((r, i) => i > 11 && typeof r[2] === 'number' && typeof r[3] === 'number' && clean(r[1]));
    if (pi >= 0) { let tot = 0; for (let i = pi; i < a.length && typeof a[i][2] === 'number'; i++) { if (/^TOTAL/.test(key(a[i][1])) || !clean(a[i][1])) { tot = a[i][2]; break; } partes.push({ nombre: clean(a[i][1]), n: a[i][2] }); tot += 0; }
      poblacion = tot || partes.reduce((s, x) => s + x.n, 0); }
  }
  if (!mes && hr) mes = hr;
  return { area, mes, v, total: v.reduce((s, x) => s + (+x || 0), 0), poblacion, combinado, partes, hoja: hr || '' };
}
const CPI_AREAS = [['MANTENIMIENTO', /MANTEN/], ['MEDIO AMBIENTE', /MEDIO AMB/], ['GESTIÓN HUMANA', /GESTION HUMANA|GEST\. HUMANA|RECURSOS HUMANOS/], ['LOGISTICA', /LOGIST/], ['PLAN/INFRA', /PLANEAM|INFRAEST/], ['PROYECTOS', /PROYECT/], ['SEG. CIVIL', /SEGURIDAD CIVIL|SEG\. CIVIL|SSCC/], ['SALUD E HIGIENE', /SALUD/], ['GESTIÓN SOCIAL', /GESTION SOCIAL|RELAC/], ['GEOLOGÍA BF', /GEOLOG/], ['TECNOLOGÍA', /TECNOLOG/]];
function areaCpiIdx(area) { const k = key(area); return CPI_AREAS.findIndex(([, re]) => re.test(k)); }
function cpiPonderado(areas, poblacion) {
  // areas: array alineado a CPI_AREAS con total (o null); poblacion: array alineado
  let tot = 0, pt = 0;
  CPI_AREAS.forEach(([n], i) => { const p = +poblacion[i] || 0; pt += p; });
  CPI_AREAS.forEach(([n], i) => { if (n === 'GEOLOGÍA BF') return; const t = areas[i] == null ? 0 : areas[i]; tot += t * ((+poblacion[i] || 0) / (pt || 1)); });
  return tot;
}
function leerCpiFinal(XLSX, wb) {
  const out = { meses: Array(12).fill(null), poblacion: null, anio: null };
  const r = wb.SheetNames.find(n => /RESUMEN/.test(key(n)));
  if (r) { const a = aoaOf(XLSX, wb.Sheets[r]); for (const row of a) { const k = key(row[1]); const m = MESES.findIndex(x => k.startsWith(x)) >= 0 ? MESES.findIndex(x => k.startsWith(x)) : (MESES_ALT[k] != null ? MESES_ALT[k] : -1); if (m >= 0 && typeof row[2] === 'number') out.meses[m] = row[2]; }
    const t = a.slice(0, 4).map(x => x.join(' ')).join(' ').match(/20\d\d/); if (t) out.anio = +t[0]; }
  const m = wb.SheetNames.find(n => MESES.some(x => key(n).startsWith(x)) || /SEPTIEMBRE/.test(key(n)));
  if (m) { const a = aoaOf(XLSX, wb.Sheets[m]); const hi = a.findIndex(row => key(row[1]).startsWith('POBLACION'));
    if (hi >= 0) { out.poblacion = CPI_AREAS.map(() => 0); for (let i = hi + 1; i < hi + 14 && i < a.length; i++) { const ix = areaCpiIdx(a[i][1]); if (ix >= 0 && typeof a[i][2] === 'number') out.poblacion[ix] = a[i][2]; } } }
  return out;
}

/* ---------- Totales del Anexo 28 e índices ---------- */
function totales28(rows) {
  const T = { emp: 0, obr: 0, inc: 0, incA: 0, incp: 0, incpA: 0, leve: 0, leveA: 0, incap: 0, mortal: 0, incapA: 0, mortalA: 0, dias: 0, diasA: 0, hh: 0, hhA: 0, dap: 0 };
  for (const r of rows) for (const k in T) T[k] += +r[k] || 0;
  T.IF = T.hh ? (T.incap + T.mortal) * 1e6 / T.hh : 0; T.IFA = T.hhA ? (T.incapA + T.mortalA) * 1e6 / T.hhA : 0;
  T.IS = T.hh ? T.dias * 1e6 / T.hh : 0; T.ISA = T.hhA ? T.diasA * 1e6 / T.hhA : 0;
  T.IA = T.IF * T.IS / 1000; T.IAA = T.IFA * T.ISA / 1000;
  return T;
}

/* ---------- Modelo completo del mes ---------- */
/* entradas: { fl (leerFuerzaLaboral), previo (leerAnexosPrevios|null), eventos (array editado), insp, cpi:{areas:[...], poblacion:[...], previo} } */
function construirMes(unidadId, year, month, ent, cfg) {
  cfg = cfg || {}; const warn = [...((ent.fl && ent.fl.warn) || [])];
  const prev = ent.previo && ent.previo.anio === year ? ent.previo : null;
  if (ent.previo && ent.previo.anio !== year) warn.push('Los anexos anteriores son de ' + ent.previo.anio + ': se inicia un año nuevo y los acumulados empiezan en cero.');
  if (prev && prev.mes > month) warn.push('Los anexos cargados llegan hasta ' + mesCap(prev.mes) + ': se reemplaza ' + mesCap(month) + ' y se ignoran los meses posteriores. Lo ideal es cargar los anexos del mes anterior.');
  if (prev && prev.mes === month) warn.push('Los anexos cargados ya son de ' + mesCap(month) + ': se regenera el mes y los acumulados se recalculan descontando lo que ese archivo tenía en el mes.');
  if (prev && prev.mes < month - 1) warn.push('Los anexos cargados llegan hasta ' + mesCap(prev.mes) + ' y falta ' + mesCap(month - 1) + ': los acumulados podrían quedar incompletos.');
  const lista = prev ? prev.companias.map(c => c.nombre) : [];
  const A = anexoA(ent.fl, unidadId, cfg, ent.previo && ent.previo.ordenA);
  const HH = horasHombre(ent.fl, unidadId, year, month, lista, cfg);
  // eventos por empresa
  const evs = (ent.eventos || []).filter(e => e.clase !== 'NO');
  const nombres = HH.rows.map(r => r.nombre);
  const empOf = e => { if (!e.empresa || e.empresa === 'CIA' || esTitular(e.empresa)) return HH.rows.findIndex(r => esTitular(r.nombre)); return matchEmpresa(e.empresa, nombres, cfg.empresaMap); };
  const filas = HH.rows.map((r, i) => {
    const p = prev && prev.companias.find(c => key(c.nombre) === key(r.nombre));
    const meses = p ? p.meses.slice() : Array(12).fill(0);
    for (let k = month - 1; k < 12; k++) meses[k] = 0;
    meses[month - 1] = r.hh;
    const pa = (p && p.acum) || {};
    const mine = evs.filter(e => empOf(e) === i);
    const cnt = c => mine.filter(e => e.clase === c).length;
    const f = { nombre: r.nombre, nuevo: !!r.nuevo, fuentes: r.fuentes, emp: r.emp + r.ev, empFL: r.emp, obr: r.obr, ev: r.ev, evDias: r.evDias, hh: r.hh, formula: r.formula, meses,
      inc: cnt('INC'), incp: cnt('INCP'), leve: cnt('LEVE'), incap: cnt('ATP'), mortal: cnt('MORTAL'), dap: cnt('DAP'), dias: mine.reduce((s, e) => s + (+e.dias || 0), 0), eventos: mine };
    // si el archivo previo es del mismo mes (se regenera), se descuenta lo que ese archivo tenía en el mes
    const mismo = prev && prev.mes === month, pm = (mismo && pa.mes) || {};
    const base = k => Math.max(0, (pa[k] || 0) - (pm[k] || 0));
    f.incA = base('inc') + f.inc; f.incpA = base('incp') + f.incp; f.leveA = base('leve') + f.leve;
    f.incapA = base('incap') + f.incap; f.mortalA = base('mortal') + f.mortal; f.diasA = base('dias') + f.dias;
    f.hhA = meses.slice(0, month).reduce((s, x) => s + x, 0);
    f.IF = f.hh ? (f.incap + f.mortal) * 1e6 / f.hh : 0; f.IFA = f.hhA ? (f.incapA + f.mortalA) * 1e6 / f.hhA : 0;
    f.IS = f.hh ? f.dias * 1e6 / f.hh : 0; f.ISA = f.hhA ? f.diasA * 1e6 / f.hhA : 0;
    f.IA = f.IF * f.IS / 1000; f.IAA = f.IFA * f.ISA / 1000;
    return f;
  });
  const sinEmpresa = evs.filter(e => empOf(e) < 0);
  if (sinEmpresa.length) warn.push(sinEmpresa.length + ' evento(s) sin empresa reconocida: asígnalos en la tabla de eventos.');
  const sinTipo = evs.filter(e => ['INC', 'INCP', 'LEVE', 'ATP', 'MORTAL'].includes(e.clase) && !e.tipoTabla);
  if (sinTipo.length) warn.push(sinTipo.length + ' evento(s) sin tipo de la Tabla 9/10 del Anexo 31: elige el tipo para que aparezca en los Anexos 24–27.');
  const T = totales28(filas);
  return { unidad: unidadId, anio: year, mes: month, dias: HH.dias, anexoA: A, filas, T, eventos: ent.eventos || [], warn };
}

const api = { RUCS, EXCLUIR_VISITAS, MESES, mesNom, mesCap, diasMes, UNIDADES, TITULAR, CLASES, CPI_AREAS, COLS16, key, clean, num, parseD, deptoDe, clasificar, score, matchEmpresa, esTitular,
  leerFuerzaLaboral, anexoA, horasHombre, leerAnexosPrevios, eventosMes, eventosAnio, inspecciones, conteoClases, leerCpiArea, leerCpiFinal, areaCpiIdx, cpiPonderado, totales28, construirMes, aoaOf, findSheet };
if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Mensual = api;
})(typeof window !== 'undefined' ? window : globalThis);
