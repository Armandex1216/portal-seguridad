/* Informes de Seguridad · interfaz (semanal + mensual + historial + configuración) */
(function () {
'use strict';
const E = window.HOCEngine, SM = window.Semanal, M = window.Mensual, MX = window.MensualXlsx, DG = window.DocGen, CH = window.Charts;
const CFG = { url: 'https://sivlsmvdmvrdmldfvqle.supabase.co', key: 'sb_publishable_PSNPWJlTzF7kDVbE34tnyw_bY059IwG' };
const $ = s => document.querySelector(s);
const $$ = s => Array.from(document.querySelectorAll(s));
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const nf = (n, d) => Number(n || 0).toLocaleString('es-PE', { minimumFractionDigits: d || 0, maximumFractionDigits: d || 0 });
const key = M.key;
const MSG = { PIN_INCORRECTO: 'Tu sesión expiró. Vuelve a ingresar.', CREDENCIALES_INCORRECTAS: 'Correo o contraseña incorrectos.' };

function toast(t, k) { const d = document.createElement('div'); d.className = 'toast ' + (k || ''); d.textContent = t; document.body.appendChild(d); setTimeout(() => d.remove(), 4200); }
function bajar(data, nombre, mime) {
  const blob = data instanceof Blob ? data : new Blob([data], { type: mime || 'application/octet-stream' });
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = nombre; document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
}
const XMIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
async function plantilla(n) { const r = await fetch('templates/' + n, { cache: 'no-cache' }); if (!r.ok) throw new Error('No se pudo cargar la plantilla ' + n); return new Uint8Array(await r.arrayBuffer()); }
const isoDate = d => d.toISOString().slice(0, 10);
const pDate = s => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || ''); return m ? new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])) : null; };
const fmtD = s => { const d = pDate(s); return d ? E.fmtD(d) : (s || ''); };

/* ================= Supabase y sesión ================= */
async function rpc(fn, args) {
  let r;
  try { r = await fetch(CFG.url + '/rest/v1/rpc/' + fn, { method: 'POST', headers: { apikey: CFG.key, 'Content-Type': 'application/json' }, body: JSON.stringify(args || {}) }); }
  catch (e) { throw new Error('Sin conexión con Supabase.'); }
  const txt = await r.text(); const data = txt ? JSON.parse(txt) : null;
  if (!r.ok) { const m = (data && (data.message || data.hint)) || 'Error ' + r.status; const code = Object.keys(MSG).find(k => m.includes(k)); const err = new Error(code ? MSG[code] : m); err.code = code; throw err; }
  return data;
}
let SES = null;
try { const g = JSON.parse(localStorage.getItem('evses') || 'null'); if (g && new Date(g.expira) > new Date()) SES = g; } catch (e) {}
const A = async (fn, args) => { if (!SES) throw new Error('Inicia sesión para usar Supabase.'); try { return await rpc(fn, Object.assign({ p_pin: SES.token }, args || {})); } catch (e) { if (e.code === 'PIN_INCORRECTO') salir(); throw e; } };
function salir() { try { localStorage.removeItem('evses'); } catch (e) {} SES = null; drawAcct(); }
function drawAcct() {
  const el = $('#acct');
  el.innerHTML = SES ? '<span class="vivo on"><i></i>Conectado a Supabase</span><b>' + esc(SES.email) + '</b><button class="btn btn-line" id="bOut">Cerrar sesión</button>'
    : '<span class="vivo"><i></i>Sin sesión</span><span>Inicia sesión para guardar informes, historial y configuración.</span><button class="btn btn-gold" id="bIn">Iniciar sesión</button>';
  const o = $('#bOut'), i = $('#bIn');
  if (o) o.onclick = async () => { try { await rpc('eval_admin_salir', { p_pin: SES.token }); } catch (e) {} salir(); toast('Sesión cerrada'); };
  if (i) i.onclick = abrirLogin;
  $('#cfgDonde').textContent = SES ? 'Los cambios se guardan en Supabase y valen para cualquier computadora.' : 'Sin sesión: los cambios se guardan solo en este navegador.';
}
function abrirLogin() { $('#mLogin').classList.remove('hide'); $('#mail').focus(); }
$('#bCancel').onclick = () => $('#mLogin').classList.add('hide');
$('#fLogin').onsubmit = async e => {
  e.preventDefault(); const b = $('#bLogin'); b.disabled = true; b.textContent = 'Ingresando…';
  try { SES = await rpc('eval_admin_login', { p_email: $('#mail').value.trim(), p_password: $('#pin').value }); try { localStorage.setItem('evses', JSON.stringify(SES)); } catch (x) {}
    $('#pin').value = ''; $('#mLogin').classList.add('hide'); drawAcct(); toast('Sesión iniciada', 'ok'); await cargarCfgRemota(); }
  catch (x) { toast(x.message, 'err'); }
  b.disabled = false; b.textContent = 'Ingresar';
};

/* ================= Configuración ================= */
const LS = 'inf-seg-cfg-v2';
const DEF_MENSUAL = { rucs: {}, empresaMap: {}, excluirVisitas: M.EXCLUIR_VISITAS.slice(), firmante: 'Carlos Bustamante Navarrete', cargo: 'Jefe de Seguridad Industrial', poblacion: [20, 30, 45, 10, 70, 330, 24, 5, 14, 0, 2] };
function cfgDefault() { const d = JSON.parse(JSON.stringify(E.DEFAULT_CONFIG)); d.plazos = { ALTO: 1, MEDIO: 3, BAJO: 7 }; d.cortos = Object.assign({}, SM.CORTOS); d.mensual = JSON.parse(JSON.stringify(DEF_MENSUAL)); return d; }
let cfg; try { cfg = JSON.parse(localStorage.getItem(LS)) || null; } catch (e) { cfg = null; }
if (!cfg || cfg.version !== E.DEFAULT_CONFIG.version) cfg = cfgDefault();
cfg.cortos = cfg.cortos || Object.assign({}, SM.CORTOS); cfg.mensual = Object.assign(JSON.parse(JSON.stringify(DEF_MENSUAL)), cfg.mensual || {});
const KEYS = ['personasArea', 'empresaAlias', 'areaAlias', 'plazos', 'cortos', 'mensual'];
const saveLocal = () => { try { localStorage.setItem(LS, JSON.stringify(cfg)); } catch (e) {} };
const tSave = {};
function guardar(k) { saveLocal(); if (!SES) return; clearTimeout(tSave[k]); tSave[k] = setTimeout(() => A('inf_config_set', { p_k: k, p_v: cfg[k] }).catch(e => toast('No se guardó en Supabase: ' + e.message, 'err')), 600); }
async function cargarCfgRemota() {
  if (!SES) return;
  try { const r = await A('inf_config_get'); let n = 0;
    KEYS.forEach(k => { if (r && r[k]) { cfg[k] = k === 'mensual' ? Object.assign(JSON.parse(JSON.stringify(DEF_MENSUAL)), r[k]) : r[k]; n++; } else A('inf_config_set', { p_k: k, p_v: cfg[k] }).catch(() => {}); });
    saveLocal(); renderCfg(); sRefresh(); if (n) toast('Configuración cargada desde Supabase', 'ok');
  } catch (e) { toast('Supabase: ' + e.message, 'err'); }
}
const AREAS = () => [...new Set(cfg.personasArea.map(p => p[1]))].sort((a, b) => a.localeCompare(b, 'es'));
function renderCfg() {
  $('#plz').innerHTML = ['ALTO', 'MEDIO', 'BAJO'].map(l => '<div><label class="small" for="pz' + l + '">Riesgo ' + l.toLowerCase() + '</label><input type="number" min="0" class="inp sm" id="pz' + l + '" value="' + cfg.plazos[l] + '"></div>').join('');
  ['ALTO', 'MEDIO', 'BAJO'].forEach(l => $('#pz' + l).onchange = e => { cfg.plazos[l] = Math.max(0, +e.target.value || 0); guardar('plazos'); sRefresh(); });
  const q = E.key($('#q').value);
  $('#pInfo').textContent = cfg.personasArea.length + ' personas · ' + AREAS().length + ' áreas';
  $('#pTb').innerHTML = cfg.personasArea.map((p, i) => (!q || E.key(p[0] + ' ' + p[1]).includes(q)) ? '<tr><td><input data-i="' + i + '" data-c="0" value="' + esc(p[0]) + '" aria-label="Nombre"></td><td><input data-i="' + i + '" data-c="1" value="' + esc(p[1]) + '" aria-label="Área" list="dlAreas"></td><td><button class="xbtn" data-del="' + i + '" aria-label="Quitar">✕</button></td></tr>' : '').join('') +
    '<datalist id="dlAreas">' + AREAS().map(a => '<option>' + esc(a) + '</option>').join('') + '</datalist>';
  $('#cCortos').innerHTML = Object.entries(cfg.cortos).map(([k, v]) => '<tr><td><input data-ck="' + esc(k) + '" data-c="k" value="' + esc(k) + '"></td><td><input data-ck="' + esc(k) + '" data-c="v" value="' + esc(v) + '"></td><td><button class="xbtn" data-cdel="' + esc(k) + '">✕</button></td></tr>').join('');
  const rucs = Object.assign({}, M.RUCS, cfg.mensual.rucs);
  $('#cRucs').innerHTML = Object.entries(rucs).sort((a, b) => a[0].localeCompare(b[0])).map(([k, v]) => '<tr><td><input data-rk="' + esc(k) + '" data-c="k" value="' + esc(k) + '"></td><td><input data-rk="' + esc(k) + '" data-c="v" value="' + esc(v) + '" inputmode="numeric"></td><td><button class="xbtn" data-rdel="' + esc(k) + '">✕</button></td></tr>').join('');
  $('#cExcl').value = cfg.mensual.excluirVisitas.join(', ');
  $('#cPob').innerHTML = M.CPI_AREAS.map(([n], i) => '<div><label class="small" for="pob' + i + '">' + esc(n) + '</label><input type="number" min="0" class="inp sm" id="pob' + i + '" data-pob="' + i + '" value="' + (cfg.mensual.poblacion[i] || 0) + '"></div>').join('');
}
$('#pTb').addEventListener('change', e => { const t = e.target; if (t.dataset.i == null) return; cfg.personasArea[+t.dataset.i][+t.dataset.c] = t.value.toUpperCase().trim(); guardar('personasArea'); sRefresh(); });
$('#pTb').addEventListener('click', e => { const d = e.target.dataset.del; if (d == null) return; cfg.personasArea.splice(+d, 1); guardar('personasArea'); renderCfg(); sRefresh(); });
$('#addP').onclick = () => { cfg.personasArea.unshift(['NUEVA PERSONA', AREAS()[0] || '']); $('#q').value = ''; guardar('personasArea'); renderCfg(); };
$('#q').addEventListener('input', renderCfg);
$('#cCortos').addEventListener('change', e => { const t = e.target, k = t.dataset.ck; if (k == null) return; const v = cfg.cortos[k]; delete cfg.cortos[k]; if (t.dataset.c === 'k') cfg.cortos[t.value.trim()] = v; else cfg.cortos[k] = t.value.trim(); guardar('cortos'); renderCfg(); sRefresh(); });
$('#cCortos').addEventListener('click', e => { const k = e.target.dataset.cdel; if (k == null) return; delete cfg.cortos[k]; guardar('cortos'); renderCfg(); sRefresh(); });
$('#cCortoAdd').onclick = () => { cfg.cortos['NOMBRE EN HOC ' + (Object.keys(cfg.cortos).length + 1)] = 'Nombre corto'; guardar('cortos'); renderCfg(); };
$('#cRucs').addEventListener('change', e => { const t = e.target, k = t.dataset.rk; if (k == null) return; const all = Object.assign({}, M.RUCS, cfg.mensual.rucs); const v = all[k];
  if (t.dataset.c === 'k') { cfg.mensual.rucs[t.value.trim().toUpperCase()] = v; cfg.mensual.rucs[k] = ''; } else cfg.mensual.rucs[k] = +String(t.value).replace(/\D/g, '') || '';
  guardar('mensual'); renderCfg(); });
$('#cRucs').addEventListener('click', e => { const k = e.target.dataset.rdel; if (k == null) return; cfg.mensual.rucs[k] = ''; guardar('mensual'); renderCfg(); });
$('#cRucAdd').onclick = () => { cfg.mensual.rucs['NUEVA EMPRESA S.A.C.'] = ''; guardar('mensual'); renderCfg(); };
$('#cExcl').onchange = e => { cfg.mensual.excluirVisitas = e.target.value.split(',').map(x => x.trim().toUpperCase()).filter(Boolean); guardar('mensual'); };
$('#cPob').addEventListener('change', e => { const i = e.target.dataset.pob; if (i == null) return; cfg.mensual.poblacion[+i] = +e.target.value || 0; guardar('mensual'); if (MS.cpi) { recalcCPI(); if (MS.listo) renderCPI(); } });

/* ================= Pestañas ================= */
const TIT = {
  semanal: ['Informe <span>semanal</span> de seguridad', 'Reporte dominical: la sección 5 se calcula sola desde Safety HOC; completa lo manual y descarga el Excel para enviarlo por correo.'],
  mensual: ['Informe <span>mensual</span> de seguridad', 'Carga la carpeta DOCUMENTACION REQUERIDA y obtén los 9 entregables de Pallancata y Selene: Anexos MEM, CPI consolidado, Indicadores e informes ejecutivo y mensual.'],
  historial: ['Historial de <span>informes</span>', 'Informes guardados en Supabase. El mes guardado sirve de base para el siguiente (acumulados del año).'],
  config: ['<span>Configuración</span>', 'Áreas del personal, nombres de empresas, RUC, plazos y población del CPI.']
};
$$('.side nav button[data-t]').forEach(b => b.onclick = () => tab(b.dataset.t));
function tab(t) {
  $$('.side nav button[data-t]').forEach(b => b.classList.toggle('on', b.dataset.t === t));
  $$('.tab').forEach(x => x.classList.toggle('hide', x.id !== 't-' + t));
  $('#hTit').innerHTML = TIT[t][0]; $('#hSub').textContent = TIT[t][1];
  if (t === 'historial') historial();
  hero();
}
function hero() {
  const t = ($$('.side nav button.on')[0] || {}).dataset ? $$('.side nav button.on')[0].dataset.t : 'semanal';
  if (t === 'mensual') { $('#wkL').textContent = 'Informe mensual'; $('#wkW').textContent = M.mesCap(MS.mes) + ' ' + MS.anio; $('#wkR').textContent = 'Pallancata y Selene'; }
  else if (t === 'semanal') { $('#wkL').textContent = 'Semana'; $('#wkW').textContent = SS.desde ? fmtD(SS.desde).slice(0, 5) + ' – ' + fmtD(SS.hasta) : '—'; $('#wkR').textContent = SS.ce ? 'ConsultaEvento: ' + nf(SS.ce.rows.length) + ' registros' : 'Carga ConsultaEvento para empezar'; }
  else { $('#wkL').textContent = 'Supabase'; $('#wkW').textContent = SES ? 'Conectado' : 'Sin sesión'; $('#wkR').textContent = SES ? SES.email : 'Inicia sesión para guardar'; }
}

/* ================= Utilidades de lectura ================= */
async function leerXLSX(f, opts) { return XLSX.read(new Uint8Array(await f.arrayBuffer()), Object.assign({ type: 'array', cellDates: false }, opts || {})); }
function tablaHOC(wb) { const ws = wb.Sheets[wb.SheetNames[0]]; return XLSX.utils.sheet_to_json(ws, { defval: '', raw: true }); }
async function comprimir(file, max) {
  max = max || 1280;
  const url = await new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(file); });
  const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = url; });
  const s = Math.min(1, max / Math.max(img.width, img.height)); const w = Math.round(img.width * s), h = Math.round(img.height * s);
  const cv = document.createElement('canvas'); cv.width = w; cv.height = h; const c = cv.getContext('2d'); c.fillStyle = '#fff'; c.fillRect(0, 0, w, h); c.drawImage(img, 0, 0, w, h);
  const out = cv.toDataURL('image/jpeg', 0.82);
  return { url: out, bytes: dataBytes(out), ext: 'jpeg', w, h, nombre: file.name };
}
function dataBytes(u) { const b = atob(u.split(',')[1]); const a = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) a[i] = b.charCodeAt(i); return a; }

/* ================= Editor genérico de filas ================= */
/* fields: [{k, l, t:'text'|'date'|'textarea'|'select'|'number', o:[opciones], c:'w2'|'wf'}] */
function editor(el, rows, fields, opts) {
  opts = opts || {};
  const draw = () => {
    el.innerHTML = '<div class="ed">' + rows.map((r, i) => '<div class="erow"><div class="eh"><b>' + esc((opts.titulo || 'Fila') + ' ' + (i + 1)) + '</b><button class="xbtn" data-rm="' + i + '" aria-label="Quitar fila">✕ Quitar</button></div><div class="efl">' +
      fields.map(f => { const id = 'e' + Math.random().toString(36).slice(2, 8); const v = r[f.k] == null ? '' : r[f.k];
        let inp;
        if (f.t === 'textarea') inp = '<textarea id="' + id + '" data-i="' + i + '" data-k="' + f.k + '">' + esc(v) + '</textarea>';
        else if (f.t === 'select') inp = '<select id="' + id + '" data-i="' + i + '" data-k="' + f.k + '"><option value=""></option>' + f.o.map(o => '<option' + (o === v ? ' selected' : '') + '>' + esc(o) + '</option>').join('') + (v && !f.o.includes(v) ? '<option selected>' + esc(v) + '</option>' : '') + '</select>';
        else inp = '<input id="' + id + '" type="' + (f.t || 'text') + '" data-i="' + i + '" data-k="' + f.k + '" value="' + esc(v) + '"' + (f.t === 'number' ? ' step="any"' : '') + (f.list ? ' list="' + f.list + '"' : '') + '>';
        return '<div class="' + (f.c || '') + '"><label for="' + id + '">' + esc(f.l) + '</label>' + inp + '</div>'; }).join('') +
      (opts.fotos ? '<div class="wf"><label>Fotos</label><div class="fotos">' + (r.fotos || []).map((p, j) => '<div class="ph"><img src="' + p.url + '" alt="Foto ' + (j + 1) + '"><button data-fdel="' + i + ':' + j + '" aria-label="Quitar foto">✕</button></div>').join('') +
        ((r.fotos || []).length < 2 ? '<label class="addph">＋ Foto<input type="file" accept="image/*" data-fadd="' + i + '" multiple></label>' : '') + '</div></div>' : '') +
      '</div></div>').join('') + '</div><button class="btn btn-line small addrow" data-add="1">＋ Agregar ' + esc((opts.titulo || 'fila').toLowerCase()) + '</button>';
  };
  el.oninput = e => { const t = e.target; if (t.dataset.k == null) return; rows[+t.dataset.i][t.dataset.k] = t.value; opts.onChange && opts.onChange(); };
  el.onchange = async e => { const t = e.target;
    if (t.dataset.fadd != null) { const r = rows[+t.dataset.fadd]; r.fotos = r.fotos || []; for (const f of Array.from(t.files).slice(0, 2 - r.fotos.length)) { try { r.fotos.push(await comprimir(f)); } catch (x) { toast('No se pudo leer la imagen ' + f.name, 'err'); } } draw(); opts.onChange && opts.onChange(); } };
  el.onclick = e => { const t = e.target;
    if (t.dataset.rm != null) { rows.splice(+t.dataset.rm, 1); draw(); opts.onChange && opts.onChange(); }
    if (t.dataset.add) { rows.push(opts.nuevo ? opts.nuevo() : {}); draw(); opts.onChange && opts.onChange(); }
    if (t.dataset.fdel) { const [i, j] = t.dataset.fdel.split(':').map(Number); rows[i].fotos.splice(j, 1); draw(); opts.onChange && opts.onChange(); } };
  draw();
}

/* =========================================================
   INFORME SEMANAL
   ========================================================= */
const SS = { ce: null, ceName: '', prevName: '', desde: '', hasta: '', hoc: null, model: null,
  form: { pendientes: [], eventos: [], actividades: [], visitas: [], avance: { OTO: '', OPT: '', IG: '' }, dnv: [] } };
const RIESGOS = ['1. Tránsito y transporte', '2. Desprendimiento de rocas', '3. Energía eléctrica', '4. Caída de personas a diferente nivel', '5. Intoxicación con gases', '6. Sustancias peligrosas', '7. Explosivos', '8. Manipulación de materiales', '9. Máquina en movimiento', '10. Tormentas eléctricas', '11. Soplado', '12. Espacios confinados'];
const ESTADOS = ['Cerrado', 'En proceso', 'Pendiente'];
const TIPOS_EV = ['EAP', 'ACTP', 'Accidente leve', 'Daño a la propiedad', 'Incidente', 'sin eventos'];
const EST_INV = ['En investigación', 'Investigación concluida', 'Pendiente'];
const AUTORIDADES = ['OSINERGMIN', 'SUNAFIL', 'Secretaría de Trabajo', 'Dirección Provincial de Minería', 'Bomberos', 'No hubo'];

function semanaDefault(ref) {
  // última semana lunes–domingo que termina en (o antes de) la fecha de referencia
  const d = new Date(Date.UTC(ref.getUTCFullYear(), ref.getUTCMonth(), ref.getUTCDate()));
  const dow = d.getUTCDay(); const hasta = new Date(d.getTime() - ((dow + 7) % 7) * 864e5);
  return { desde: isoDate(new Date(hasta.getTime() - 6 * 864e5)), hasta: isoDate(hasta) };
}
function isoWeek(d) { const t = new Date(d.getTime()); t.setUTCDate(t.getUTCDate() + 3 - ((t.getUTCDay() + 6) % 7)); const y = new Date(Date.UTC(t.getUTCFullYear(), 0, 4)); return 1 + Math.round(((t - y) / 864e5 - 3 + ((y.getUTCDay() + 6) % 7)) / 7); }

async function sAddFiles(list) {
  const msg = $('#sMsg'); msg.style.color = ''; msg.innerHTML = '<span class="spin"></span> Leyendo archivos…';
  const bad = [];
  for (const f of list) {
    try {
      const wb = await leerXLSX(f);
      if (wb.SheetNames.some(n => /REPORTE SEMANAL/i.test(n))) { const p = SM.leerSemanal(XLSX, wb); SS.prevName = f.name; cargarPrevSemanal(p); continue; }
      const t = E.readTable(XLSX, new Uint8Array(await f.arrayBuffer()));
      if (E.detectType(t.head) === 'CE') { SS.ce = t; SS.ceName = f.name; continue; }
      bad.push(f.name);
    } catch (e) { bad.push(f.name); }
  }
  if (SS.ce && !SS.desde) { const ds = SS.ce.rows.map(r => E.parseD(r['FECHA DEL REPORTE'])).filter(Boolean); const mx = new Date(Math.max(...ds)); const w = semanaDefault(mx); SS.desde = w.desde; SS.hasta = w.hasta; $('#sDesde').value = SS.desde; $('#sHasta').value = SS.hasta; }
  msg.style.color = bad.length ? 'var(--bad)' : ''; msg.textContent = bad.length ? 'No se reconoció: ' + bad.join(', ') + '. Usa el ConsultaEvento de Safety HOC o un reporte semanal .xlsx.' : '';
  sRefresh(); sEventosSemana(true);
}
function cargarPrevSemanal(p) {
  // lo que quedó "En proceso" pasa a pendientes de esta semana
  const pend = p.actividades.filter(a => /PROCES|PENDIENT/.test(key(a.estado))).map(a => ({ texto: (a.area ? a.area + ': ' : '') + String(a.preocupacion || '').slice(0, 240), accion: a.comentarios || '', responsable: '', estado: 'En proceso' }));
  SS.form.pendientes = pend.length ? pend : [{ texto: 'no hay pendientes', accion: '', responsable: '', estado: '' }];
  SS.form.actividades = p.actividades.map(a => Object.assign({}, a, { fotos: [] }));
  SS.form.avance = Object.assign({ OTO: '', OPT: '', IG: '' }, p.avance);
  SS.form.dnv = p.dnv.length ? p.dnv : SS.form.dnv;
  if (p.hasta) { const h = pDate(p.hasta); if (h) { const d = new Date(h.getTime() + 864e5), n = new Date(h.getTime() + 7 * 864e5); SS.desde = isoDate(d); SS.hasta = isoDate(n); $('#sDesde').value = SS.desde; $('#sHasta').value = SS.hasta; } }
  toast('Reporte anterior cargado: pendientes y actividades listos para editar', 'ok');
  renderForm();
}
function sEventosSemana(soloSiVacio) {
  if (!SS.ce || !SS.desde || !SS.hasta) return;
  if (soloSiVacio && SS.form.eventos.length) return;
  const ev = SM.eventosSemana(SS.ce.rows, pDate(SS.desde), pDate(SS.hasta));
  SS.form.eventos = ev.length ? ev : [{ fecha: '', tipo: 'sin eventos', area: '', descripcion: '', accion: '', estado: '', causas: '', planes: '• \n• \n• ' }];
  $('#fEvInfo').textContent = ev.length ? ev.length + ' evento(s) de Safety HOC en la semana' : 'sin eventos en Safety HOC esta semana';
  renderForm();
}
function sRefresh() {
  $('#sSlots').innerHTML = [['CE', 'ConsultaEvento', SS.ce ? esc(SS.ceName) + ' · ' + nf(SS.ce.rows.length) + ' registros' : 'Hallazgos acumulados del año · obligatorio', !!SS.ce],
    ['ANT', 'Reporte semanal anterior', SS.prevName ? esc(SS.prevName) : 'Opcional · para continuar pendientes', !!SS.prevName]]
    .map(([k, n, d, ok]) => '<div class="slot' + (ok ? ' ok' : '') + '"><span class="av">' + (ok ? '✓' : k) + '</span><div><b>' + n + '</b><small>' + d + '</small></div></div>').join('');
  $('#sGo').disabled = !SS.ce; $('#sSave').disabled = !SS.ce;
  $('#sForm').classList.toggle('hide', !SS.ce);
  if (!SS.ce) { $('#sPrev').classList.add('hide'); $('#sEmpty').classList.remove('hide'); hero(); return; }
  if (!SS.form.pendientes.length) SS.form.pendientes = [{ texto: 'no hay pendientes', accion: '', responsable: '', estado: '' }];
  if (!SS.form.actividades.length) SS.form.actividades = [{ fecha: '', area: '', riesgo: '', preocupacion: '', comentarios: '', estado: 'En proceso', fotos: [] }];
  if (!SS.form.visitas.length) SS.form.visitas = [{ fecha: '', autoridad: 'No hubo', motivo: '', obs: '', nobs: '', estado: '' }];
  if (!SS.form.dnv.length) SS.form.dnv = [{ unidad: 'Pallancata - Selene', sgrT: '', sgrL: '', cfT: '', cfL: '', comentario: 'No hubo' }];
  try {
    const corte = SS.hasta ? fmtD(SS.hasta) : undefined;
    const rows = corte ? SS.ce.rows.filter(r => { const d = E.parseD(r['FECHA DEL REPORTE']); return !d || d <= pDate(SS.hasta); }) : SS.ce.rows;
    const ecfg = { version: cfg.version, tipoEvento: cfg.tipoEvento || E.DEFAULT_CONFIG.tipoEvento, plazos: cfg.plazos, personasArea: cfg.personasArea, empresaAlias: cfg.empresaAlias, areaAlias: cfg.areaAlias };
    SS.model = E.buildModel({ CE: Object.assign({}, SS.ce, { rows }) }, ecfg, { corte });
    SS.hoc = SM.resumenHOC(SS.model, cfg.cortos);
  } catch (e) { $('#sMsg').style.color = 'var(--bad)'; $('#sMsg').textContent = 'Error al procesar: ' + e.message; return; }
  const h = SS.hoc;
  $('#sEmpty').classList.add('hide'); $('#sPrev').classList.remove('hide');
  const abiertos = h.abiertos.ALTO + h.abiertos.MEDIO + h.abiertos.BAJO, fuera = h.fuera.ALTO + h.fuera.MEDIO + h.fuera.BAJO;
  $('#sKpis').innerHTML = '<div class="kpi dk"><small>Hallazgos del año</small><b>' + nf(h.total) + '</b><em>al ' + esc(fmtD(SS.hasta)) + '</em></div>' +
    '<div class="kpi"><small>Abiertos</small><b>' + nf(abiertos) + '</b><em>A ' + h.abiertos.ALTO + ' · M ' + h.abiertos.MEDIO + ' · B ' + h.abiertos.BAJO + '</em></div>' +
    '<div class="kpi"><small>Fuera de plazo</small><b class="' + (fuera ? 'dn' : 'up') + '">' + nf(fuera) + '</b><em>A ' + h.fuera.ALTO + ' · M ' + h.fuera.MEDIO + ' · B ' + h.fuera.BAJO + '</em></div>' +
    '<div class="kpi"><small>Áreas y empresas</small><b>' + h.filas.length + '</b><em>' + (h.sinNivel ? h.sinNivel + ' abiertos sin nivel' : 'en el gráfico') + '</em></div>';
  const mx = Math.max(1, ...h.filas.map(f => f.n));
  $('#sBars').innerHTML = h.filas.map(f => '<div class="hb' + (f.tipo === 'empresa' ? '' : ' k') + '"><span title="' + esc(f.nombre) + '">' + esc(f.nombre) + '</span><div class="t"><i style="width:' + (f.n / mx * 100).toFixed(1) + '%"></i></div><b>' + nf(f.n) + '</b></div>').join('');
  $('#sTotN').textContent = 'negro = áreas de compañía · dorado = contratistas';
  const sa = SS.model.areas.find(a => a.area === E.SIN_AREA);
  $('#sSemInfo').innerHTML = (SS.desde && SS.hasta ? 'Semana ' + isoWeek(pDate(SS.hasta)) + ' · ' + esc(fmtD(SS.desde)) + ' al ' + esc(fmtD(SS.hasta)) + '. ' : '') + (sa && sa.n ? '<span style="color:var(--bad)">' + sa.n + ' hallazgos de personas sin área: asígnalas en Configuración.</span>' : '');
  hero();
}
function renderForm() {
  editor($('#fPend'), SS.form.pendientes, [{ k: 'texto', l: 'Pendiente / compromiso', t: 'textarea', c: 'w2' }, { k: 'accion', l: 'Acción realizada', t: 'textarea', c: 'w2' }, { k: 'responsable', l: 'Responsable' }, { k: 'estado', l: 'Estado', t: 'select', o: ESTADOS }], { titulo: 'Pendiente', nuevo: () => ({}) });
  editor($('#fEv'), SS.form.eventos, [{ k: 'fecha', l: 'Fecha', t: 'date' }, { k: 'tipo', l: 'Tipo de evento', t: 'select', o: TIPOS_EV }, { k: 'area', l: 'Área' }, { k: 'estado', l: 'Estado de la investigación', t: 'select', o: EST_INV },
    { k: 'descripcion', l: 'Descripción', t: 'textarea', c: 'w2' }, { k: 'accion', l: 'Acción inmediata / preventiva', t: 'textarea', c: 'w2' }, { k: 'causas', l: 'Causas raíz', t: 'textarea', c: 'w2' }, { k: 'planes', l: 'Planes de acción / responsable', t: 'textarea', c: 'w2' }], { titulo: 'Evento', nuevo: () => ({ planes: '• \n• \n• ' }) });
  editor($('#fAct'), SS.form.actividades, [{ k: 'fecha', l: 'Fecha', t: 'date' }, { k: 'area', l: 'Área / superintendencia' }, { k: 'riesgo', l: 'Riesgo crítico', t: 'select', o: RIESGOS }, { k: 'estado', l: 'Estado', t: 'select', o: ESTADOS },
    { k: 'preocupacion', l: 'Preocupación / descripción', t: 'textarea', c: 'w2' }, { k: 'comentarios', l: 'Comentarios', t: 'textarea', c: 'w2' }], { titulo: 'Actividad', fotos: true, nuevo: () => ({ estado: 'En proceso', fotos: [] }) });
  editor($('#fVis'), SS.form.visitas, [{ k: 'fecha', l: 'Fecha', t: 'date' }, { k: 'autoridad', l: 'Autoridad', t: 'select', o: AUTORIDADES }, { k: 'nobs', l: 'N° de observaciones', t: 'number' }, { k: 'estado', l: 'Estado', t: 'select', o: ESTADOS },
    { k: 'motivo', l: 'Motivo de la visita', t: 'textarea', c: 'w2' }, { k: 'obs', l: 'Observaciones preliminares / finales', t: 'textarea', c: 'w2' }], { titulo: 'Visita', nuevo: () => ({}) });
  editor($('#fDnv'), SS.form.dnv, [{ k: 'unidad', l: 'Unidad auditada', c: 'w2' }, { k: 'sgrT', l: 'SGR total', t: 'number' }, { k: 'sgrL', l: 'SGR levantadas', t: 'number' }, { k: 'cfT', l: 'CF total', t: 'number' }, { k: 'cfL', l: 'CF levantadas', t: 'number' }, { k: 'comentario', l: 'Comentarios', c: 'w2' }], { titulo: 'Unidad', nuevo: () => ({}) });
  ['OTO', 'OPT', 'IG'].forEach(k => { $('#a' + k).value = SS.form.avance[k] == null ? '' : SS.form.avance[k]; $('#a' + k).oninput = e => { SS.form.avance[k] = e.target.value; }; });
}
const sDrop = $('#sDrop');
['dragenter', 'dragover'].forEach(ev => sDrop.addEventListener(ev, e => { e.preventDefault(); sDrop.classList.add('over'); }));
['dragleave', 'drop'].forEach(ev => sDrop.addEventListener(ev, () => sDrop.classList.remove('over')));
sDrop.addEventListener('drop', e => { e.preventDefault(); if (e.dataTransfer.files.length) sAddFiles(Array.from(e.dataTransfer.files)); });
$('#sFile').onchange = e => { if (e.target.files.length) sAddFiles(Array.from(e.target.files)); e.target.value = ''; };
$('#sDesde').onchange = e => { SS.desde = e.target.value; const d = pDate(SS.desde); if (d) { SS.hasta = isoDate(new Date(d.getTime() + 6 * 864e5)); $('#sHasta').value = SS.hasta; } sRefresh(); sEventosSemana(false); };
$('#sHasta').onchange = e => { SS.hasta = e.target.value; sRefresh(); };
$('#sGo').onclick = async () => {
  const b = $('#sGo'); b.disabled = true; const t0 = b.textContent; b.innerHTML = '<span class="spin"></span> Generando…';
  try {
    const buf = await plantilla('semanal.xlsx');
    const out = SM.escribirSemanal(buf, Object.assign({ unidad: $('#sUnidad').value, desde: SS.desde, hasta: SS.hasta, hoc: SS.hoc }, SS.form));
    const d = pDate(SS.hasta) || new Date();
    bajar(out, 'Reporte semanal Pallancata Selene ' + E.fmtD(d).replace(/\//g, '-') + '.xlsx', XMIME);
    toast('Excel generado', 'ok');
  } catch (e) { console.error(e); toast('No se pudo generar: ' + e.message, 'err'); }
  b.disabled = false; b.textContent = t0;
};
$('#sSave').onclick = async () => {
  if (!SES) { abrirLogin(); return; }
  try {
    const d = pDate(SS.hasta); const form = JSON.parse(JSON.stringify(SS.form, (k, v) => k === 'bytes' ? undefined : v));
    await A('inf_guardar', { p_inf: { tipo: 'semanal', anio: d.getUTCFullYear(), periodo: isoWeek(d), inicio: SS.desde, fin: SS.hasta, corte: SS.hasta, archivos: { CE: SS.ceName },
      kpis: { total: SS.hoc.total, abiertos: SS.hoc.abiertos, fuera: SS.hoc.fuera }, resumen: { form, hoc: SS.hoc, unidad: $('#sUnidad').value } } });
    toast('Reporte semanal guardado en Supabase', 'ok');
  } catch (e) { toast(e.message, 'err'); }
};

/* =========================================================
   INFORME MENSUAL · Pallancata y Selene a la vez
   Entradas (carpeta DOCUMENTACION REQUERIDA): fuerza laboral de cada unidad, CPI de las áreas,
   INPListaExcel, informe de salud e higiene (Word + PPT). Opcionales: ConsultaEvento, anexos/indicadores/CPI del mes anterior.
   Salidas: ANEXOS MEM (2), CPI (1), INDICADORES (2) e INFORMES (4).
   ========================================================= */
const UNI = ['PALLANCATA', 'SELENE'];
const hoy = new Date(); const mPrev = new Date(hoy.getFullYear(), hoy.getMonth() - 1, 1);
const nuevaU = () => ({ files: { fotos: [] }, eventos: null, model: null, textos: null, insp: null, inspLista: [], anexo30: [], sexoFix: {}, guardado: null, hist: {}, previo: null, previoFuente: '', fl: null });
const MS = { unidad: 'PALLANCATA', anio: mPrev.getFullYear(), mes: mPrev.getMonth() + 1, sh: { cpiAreas: [], inp: null }, u: { PALLANCATA: nuevaU(), SELENE: nuevaU() }, cpi: null, listo: false };
const U = u => MS.u[u || MS.unidad];
let DEFAULTS = null;
$('#mMes').innerHTML = M.MESES.map((m, i) => '<option value="' + (i + 1) + '">' + M.mesCap(i + 1) + '</option>').join('');
$('#mMes').value = MS.mes; $('#mAnio').value = MS.anio;
const reiniciarCalculo = () => { for (const u of UNI) Object.assign(U(u), { eventos: null, textos: null, model: null, guardado: null, anexo30: [] }); MS.listo = false; };
$('#mMes').onchange = e => { MS.mes = +e.target.value; reiniciarCalculo(); invalidar(); };
$('#mAnio').onchange = e => { MS.anio = +e.target.value; reiniciarCalculo(); invalidar(); };
$$('#mUni button').forEach(b => b.onclick = () => { MS.unidad = b.dataset.u; $$('#mUni button').forEach(x => x.classList.toggle('on', x === b)); const s = +($$('#mSteps button.on')[0] || { dataset: { s: 1 } }).dataset.s; paso(s); hero(); });
function invalidar() { MS.listo = false; for (const u of UNI) U(u).model = null; renderSlotsM(); paso(1); hero(); }
$$('#mSteps button').forEach(b => b.onclick = () => irPaso(+b.dataset.s));
document.addEventListener('click', e => { const g = e.target.closest('[data-go]'); if (g) irPaso(+g.dataset.go); });
const unidadesConFL = () => UNI.filter(u => U(u).files.fl);
async function irPaso(n) {
  if (n > 1 && !MS.listo) { if (!unidadesConFL().length) { toast('Primero carga la fuerza laboral de Pallancata y/o Selene', 'err'); return; } await calcular(); if (!MS.listo) return; }
  if (n > 1 && !U().model) { MS.unidad = unidadesConFL()[0]; $$('#mUni button').forEach(x => x.classList.toggle('on', x.dataset.u === MS.unidad)); }
  paso(n);
}
function paso(n) {
  $$('.mstep').forEach(x => x.classList.toggle('hide', x.id !== 'm' + n));
  $$('#mSteps button').forEach(b => { b.classList.toggle('on', +b.dataset.s === n); b.classList.toggle('done', +b.dataset.s < n && MS.listo); });
  $('#mUniWrap').classList.toggle('hide', n === 1 || n === 4);
  $$('#mUni button').forEach(b => { b.disabled = !U(b.dataset.u).files.fl; b.title = b.disabled ? 'Falta la fuerza laboral de esta unidad' : ''; });
  if (n === 2) renderRevision(); if (n === 3) renderTextos(); if (n === 4) renderDescargas();
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

/* ---- carga de archivos ---- */
const mDrop = $('#mDrop');
['dragenter', 'dragover'].forEach(ev => mDrop.addEventListener(ev, e => { e.preventDefault(); mDrop.classList.add('over'); }));
['dragleave', 'drop'].forEach(ev => mDrop.addEventListener(ev, () => mDrop.classList.remove('over')));
mDrop.addEventListener('drop', async e => { e.preventDefault(); const fs = await archivosDeDrop(e.dataTransfer); if (fs.length) mAddFiles(fs); });
$('#mFile').onchange = e => { if (e.target.files.length) mAddFiles(Array.from(e.target.files)); e.target.value = ''; };
$('#mDir').onchange = e => { if (e.target.files.length) mAddFiles(Array.from(e.target.files)); e.target.value = ''; };
/* permite soltar la carpeta completa (DOCUMENTACION REQUERIDA) */
async function archivosDeDrop(dt) {
  const items = Array.from(dt.items || []).map(i => i.webkitGetAsEntry && i.webkitGetAsEntry()).filter(Boolean);
  if (!items.length) return Array.from(dt.files);
  const out = [];
  const walk = ent => new Promise(res => {
    if (ent.isFile) ent.file(f => { out.push(f); res(); }, () => res());
    else { const rd = ent.createReader(); const all = []; const next = () => rd.readEntries(async es => { if (!es.length) { for (const x of all) await walk(x); res(); } else { all.push(...es); next(); } }, () => res()); next(); }
  });
  for (const it of items) await walk(it);
  return out;
}
function unidadDe(texto) { const k = key(texto); return /SELENE/.test(k) ? 'SELENE' : /PALLANCATA/.test(k) ? 'PALLANCATA' : null; }
function mesDe(texto) {
  const k = key(texto); const m = /(ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|AGOSTO|SETIEMBRE|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE)[^0-9]{0,6}(20\d\d)?/.exec(k);
  if (!m) return null; return { mes: m[1] === 'SEPTIEMBRE' ? 9 : M.MESES.indexOf(m[1]) + 1, anio: m[2] ? +m[2] : null };
}
async function mAddFiles(list) {
  const bad = [], usados = []; const st = $('#mSlots');
  st.insertAdjacentHTML('afterbegin', '<div class="slot" id="mLoading"><span class="spin"></span><div><b>Leyendo ' + list.length + ' archivo(s)…</b><small>los CPI de área pesan varios MB: puede tardar unos segundos</small></div></div>');
  let fechaFL = null;
  for (const f of list) {
    try {
      const n = f.name; const ext = n.split('.').pop().toLowerCase();
      if (/^~\$|^\./.test(n) || !['xls', 'xlsx', 'xlsm', 'docx', 'pptx', 'jpg', 'jpeg', 'png'].includes(ext)) continue;
      if (/^(1\.-|2\.-)\s*INF\./i.test(key(n))) continue;   // informes finales de ejemplo: no son entradas
      if (['jpg', 'jpeg', 'png'].includes(ext)) { U().files.fotos.push(await comprimir(f, 1600)); usados.push(n); continue; }
      const buf = new Uint8Array(await f.arrayBuffer());
      if (ext === 'docx') { MS.sh.salud = { name: n, data: await leerSalud(buf) }; for (const u of UNI) U(u).textos = null; usados.push(n); continue; }
      if (ext === 'pptx') { const sl = PPT.leerPPT(buf); MS.sh.ppt = { name: n, slides: sl, higiene: PPT.tablasHigiene(sl) }; usados.push(n); continue; }
      const names = XLSX.read(buf, { type: 'array', bookSheets: true }).SheetNames; const K = names.map(key);
      if (K.some(s => s.startsWith('HC EECC'))) {
        const wb = XLSX.read(buf, { type: 'array' }); let u = unidadDe(n);
        if (!u) { const r = wb.Sheets[names[0]]; u = unidadDe(XLSX.utils.sheet_to_csv(r).slice(0, 4000)); }
        if (!u) { bad.push(n + ' (no se sabe si es Pallancata o Selene)'); continue; }
        U(u).files.fl = { name: n, wb }; U(u).model = null; fechaFL = fechaFL || mesDe(n); usados.push(n); continue;
      }
      if (K.some(s => s.startsWith('HORAS H'))) { const u = unidadDe(n); if (!u) { bad.push(n); continue; } U(u).files.anexos = { name: n, buf, wb: XLSX.read(buf, { type: 'array' }) }; usados.push(n); continue; }
      if (K.some(s => s === 'RESUMEN') && K.some(s => M.MESES.includes(s) || s === 'SEPTIEMBRE')) { MS.sh.cpiFinal = { name: n, buf, wb: XLSX.read(buf, { type: 'array' }) }; usados.push(n); continue; }
      const wb1 = XLSX.read(buf, { type: 'array', sheets: 0, sheetRows: 40 });
      const flat = key(XLSX.utils.sheet_to_json(wb1.Sheets[wb1.SheetNames[0]], { header: 1, defval: '' }).slice(0, 15).map(r => r.join(' ')).join(' '));
      if (/AREA\/EC/.test(flat)) {
        const hr = names.find(x => M.MESES.includes(key(x)) || key(x) === 'SEPTIEMBRE');
        const wbx = XLSX.read(buf, { type: 'array', sheets: hr ? [names[0], hr] : [names[0]] });
        const c = M.leerCpiArea(XLSX, wbx, wb1);
        MS.sh.cpiAreas = MS.sh.cpiAreas.filter(x => M.areaCpiIdx(x.area) !== M.areaCpiIdx(c.area)); MS.sh.cpiAreas.push(Object.assign(c, { name: n })); usados.push(n); continue;
      }
      if (/INSPECCIONES Y OBSERVACIONES/.test(key(XLSX.utils.sheet_to_csv(XLSX.read(buf, { type: 'array' }).Sheets[names[0]])))) { const u = unidadDe(n) || unidadDe(XLSX.utils.sheet_to_csv(XLSX.read(buf, { type: 'array' }).Sheets[names[0]]).slice(0, 200)); if (!u) { bad.push(n); continue; } U(u).files.indic = { name: n, buf }; usados.push(n); continue; }
      const full = XLSX.read(buf, { type: 'array' }); const rows = XLSX.utils.sheet_to_json(full.Sheets[full.SheetNames[0]], { defval: '', raw: true });
      const H = rows.length ? Object.keys(rows[0]).map(key) : [];
      if (H.includes('TIPO DE EVENTO') && H.includes('NIVEL DEL RIESGO')) { MS.sh.ce = { name: n, rows }; for (const u of UNI) U(u).eventos = null; usados.push(n); continue; }
      if (H.some(h => h.startsWith('TIPO DE INSPECCION'))) {
        const prev = MS.sh.inp || { names: [], rows: [] }; if (!prev.names.includes(n)) { prev.names.push(n); prev.rows = prev.rows.concat(rows); }
        MS.sh.inp = prev; usados.push(n); continue;
      }
      bad.push(n);
    } catch (e) { console.error(e); bad.push(f.name); }
  }
  if (fechaFL && fechaFL.mes) { MS.mes = fechaFL.mes; $('#mMes').value = MS.mes; if (fechaFL.anio) { MS.anio = fechaFL.anio; $('#mAnio').value = MS.anio; } }
  MS.listo = false; for (const u of UNI) U(u).model = null;
  renderSlotsM(); hero();
  if (usados.length) toast(usados.length + ' archivo(s) reconocidos', 'ok');
  if (bad.length) toast('No se reconoció: ' + bad.join(', '), 'err');
}
function slot(k, n, d, ok, id, req) { return '<div class="slot' + (ok ? ' ok' : '') + '"><span class="av">' + (ok ? '✓' : k) + '</span><div><b>' + n + (req && !ok ? ' <span class="tag tag-gold">obligatorio</span>' : '') + '</b><small>' + d + '</small></div>' + (ok && id ? '<button class="xbtn x" data-unset="' + id + '" aria-label="Quitar">✕</button>' : '') + '</div>'; }
function renderSlotsM() {
  const P = U('PALLANCATA').files, S = U('SELENE').files, sh = MS.sh;
  const nA = sh.cpiAreas.length;
  const g = (t, items) => '<div class="sgrp"><h4>' + t + '</h4>' + items.join('') + '</div>';
  $('#mSlots').innerHTML =
    g('📁 ANEXOS MEM · fuerza laboral', [
      slot('PAL', 'Fuerza laboral Pallancata', P.fl ? esc(P.fl.name) : 'Hojas: CIA, HC EECC, visitas y eventuales', !!P.fl, 'PALLANCATA:fl', true),
      slot('SEL', 'Fuerza laboral Selene', S.fl ? esc(S.fl.name) : 'Hojas: CIA, HC EECC, visitas y eventuales', !!S.fl, 'SELENE:fl', true)]) +
    g('📁 CPI · CPIs del mes', [slot('CPI', 'CPI de las áreas', nA ? nA + ' de 10 áreas: ' + esc(sh.cpiAreas.map(c => c.area).join(', ')) : 'Los 10 archivos "CPI - ÁREA - MES"', nA >= 10, nA ? 'sh:cpiAreas' : '', true)]) +
    g('📁 INDICADORES · Safety HOC', [slot('INP', 'Inspecciones (INPListaExcel)', sh.inp ? esc(sh.inp.names.join(', ')) + ' · ' + nf(sh.inp.rows.length) + ' inspecciones' : 'Exportación de inspecciones de Safety HOC', !!sh.inp, 'sh:inp', true),
      slot('CE', 'ConsultaEvento del año', sh.ce ? esc(sh.ce.name) + ' · ' + nf(sh.ce.rows.length) + ' registros' : 'Todo el año: accidentes e incidentes del mes y control de acumulados', !!sh.ce, 'sh:ce', true)]) +
    g('📁 Informe de salud e higiene', [
      slot('W', 'Informe de salud (Word)', sh.salud ? esc(sh.salud.name) : 'Resumen, exámenes, capacitación, ausentismo y conclusiones', !!sh.salud, 'sh:salud', true),
      slot('P', 'Presentación (PPT)', sh.ppt ? esc(sh.ppt.name) + ' · ' + sh.ppt.higiene.length + ' tabla(s) de higiene' : 'Tablas de monitoreo de gases para higiene industrial', !!sh.ppt, 'sh:ppt', true)]) +
    g('Opcionales', [
      slot('A', 'Anexos del mes anterior', [P.anexos && 'Pallancata', S.anexos && 'Selene'].filter(Boolean).join(' · ') || 'Para los acumulados del año. Si no, Supabase o la plantilla', !!(P.anexos || S.anexos)),
      slot('IND', 'Indicadores del mes anterior', [P.indic && 'Pallancata', S.indic && 'Selene'].filter(Boolean).join(' · ') || 'Si no, Supabase o la plantilla', !!(P.indic || S.indic)),
      slot('COF', 'CPI consolidado anterior', sh.cpiFinal ? esc(sh.cpiFinal.name) : 'Trae el historial de CPI del año', !!sh.cpiFinal, 'sh:cpiFinal')]);
  const falta = []; if (!P.fl) falta.push('fuerza laboral de Pallancata'); if (!S.fl) falta.push('fuerza laboral de Selene'); if (nA < 10) falta.push((10 - nA) + ' CPI de área'); if (!sh.inp) falta.push('INPListaExcel'); if (!sh.ce) falta.push('ConsultaEvento del año'); if (!sh.salud) falta.push('informe de salud (Word)'); if (!sh.ppt) falta.push('PPT de salud e higiene');
  $('#mGo1').disabled = falta.length > 0;
  $('#mGoIgual').classList.toggle('hide', !falta.length || !(P.fl || S.fl));
  $('#mFalta').innerHTML = falta.length ? '<span style="color:var(--bad)">Falta: ' + esc(falta.join(' · ')) + '</span>' : '<span style="color:var(--ok)">✓ Están todos los documentos obligatorios.</span>';
}
$('#mSlots').addEventListener('click', e => { const k = e.target.dataset.unset; if (!k) return; const [a, b] = k.split(':');
  if (a === 'sh') { if (b === 'cpiAreas') MS.sh.cpiAreas = []; else delete MS.sh[b]; if (b === 'ce') for (const u of UNI) U(u).eventos = null; if (b === 'salud') for (const u of UNI) U(u).textos = null; }
  else delete U(a).files[b];
  MS.listo = false; renderSlotsM(); });
$('#mGo1').onclick = () => irPaso(2);
$('#mGoIgual').onclick = () => { if (confirm('Faltan documentos obligatorios. ¿Calcular igual? Lo que falte quedará en cero o para llenar a mano.')) irPaso(2); };

/* ---- informe de salud e higiene (.docx) ---- */
async function leerSalud(bytes) {
  const z = new PizZip(bytes); const x = new DOMParser().parseFromString(z.file('word/document.xml').asText(), 'application/xml');
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const body = x.getElementsByTagNameNS(W, 'body')[0]; const items = [];
  const txt = el => Array.from(el.getElementsByTagNameNS(W, 't')).map(t => t.textContent).join('').replace(/\s+/g, ' ').trim();
  for (const el of Array.from(body.childNodes)) {
    if (el.localName === 'p') { const t = txt(el); if (t) items.push({ p: t }); }
    if (el.localName === 'tbl') items.push({ t: Array.from(el.getElementsByTagNameNS(W, 'tr')).map(tr => Array.from(tr.getElementsByTagNameNS(W, 'tc')).map(txt)) });
  }
  const out = { resumen: [], realizo: [], concl: [], tablas: [] }; let sec = '';
  for (const it of items) {
    if (it.t) { out.tablas.push(it.t); continue; }
    const k = key(it.p);
    if (/^RESUMEN EJECUTIVO/.test(k)) { sec = 'res'; continue; }
    if (/EXAMENES OCUPACIONALES EN UNIDAD|^CAPACITACION|^CUADRO MENSUAL|^DIAS DE AUSENTISMO|^HIGIENE|^PSICOLOGIA|^SALUD OCUPACIONAL/.test(k)) { sec = ''; continue; }
    if (/^CONCLUSIONES/.test(k)) { sec = 'con'; continue; }
    if (sec === 'res') {
      if (/^SE REALIZO:?$/.test(k)) { out.resumen.push(it.p); sec = 'rea'; continue; }
      if (/^\d/.test(it.p) && out.resumen.length && /:$/.test(out.resumen[out.resumen.length - 1])) { out.resumen[out.resumen.length - 1] += ' ' + it.p; continue; }
      out.resumen.push(it.p);
    } else if (sec === 'rea') out.realizo.push(it.p);
    else if (sec === 'con') out.concl.push(it.p);
  }
  return out;
}

/* ---- historial desde Supabase ---- */
async function cargarHist(u) {
  const X = U(u); X.hist = {}; if (!SES) return;
  try {
    const lst = await A('inf_mensual_listar', { p_unidad: u });
    for (const r of lst.filter(r => r.anio === MS.anio && r.mes < MS.mes)) { try { const d = await A('inf_mensual_detalle', { p_unidad: u, p_anio: r.anio, p_mes: r.mes }); if (d) X.hist[r.mes] = d.datos; } catch (e) {} }
    const act = lst.find(r => r.anio === MS.anio && r.mes === MS.mes);
    if (act) { const d = await A('inf_mensual_detalle', { p_unidad: u, p_anio: MS.anio, p_mes: MS.mes }); X.guardado = d && d.datos; }
  } catch (e) { toast('Supabase: ' + e.message, 'err'); }
}

/* ---- cálculo de las dos unidades ---- */
async function calcular() {
  const b = $('#mGo1'); const t0 = b.textContent; b.disabled = true; b.innerHTML = '<span class="spin"></span> Calculando las dos unidades…';
  try {
    if (!DEFAULTS) DEFAULTS = await (await fetch('templates/mensual_defaults.json', { cache: 'no-cache' })).json();
    for (const u of unidadesConFL()) await calcUnidad(u);
    prepararCPI();
    for (const u of unidadesConFL()) { const X = U(u); if (!X.textos) X.textos = textosIniciales(u); }
    MS.listo = true;
  } catch (e) { console.error(e); toast('Error al calcular: ' + e.message, 'err'); MS.listo = false; }
  b.textContent = t0; renderSlotsM();
}
async function calcUnidad(u) {
  const X = U(u);
  await cargarHist(u);
  X.fl = M.leerFuerzaLaboral(XLSX, X.files.fl.wb, u);
  let previo = null;
  if (X.files.anexos) { previo = M.leerAnexosPrevios(XLSX, X.files.anexos.wb); X.previoFuente = 'Anexos cargados (' + X.files.anexos.name + ')'; }
  else if (X.hist[MS.mes - 1] && X.hist[MS.mes - 1].previo) { previo = X.hist[MS.mes - 1].previo; X.previoFuente = 'Supabase · ' + M.mesCap(MS.mes - 1) + ' ' + MS.anio; }
  else { const tb = await plantilla('anexos_' + u + '.xlsx'); previo = M.leerAnexosPrevios(XLSX, XLSX.read(tb, { type: 'array' })); X.previoFuente = 'Plantilla del sistema (' + M.mesCap(previo.mes) + ' ' + previo.anio + ')'; }
  X.previo = previo;
  if (!X.eventos) {
    X.eventos = MS.sh.ce ? M.eventosMes(MS.sh.ce.rows, u, MS.anio, MS.mes) : [];
    const g = X.guardado && X.guardado.eventos;
    if (g) { if (!MS.sh.ce) X.eventos = g; else for (const e of X.eventos) { const o = g.find(x => x.codigo === e.codigo); if (o) Object.assign(e, { clase: o.clase, empresa: o.empresa, tipoTabla: o.tipoTabla, dias: o.dias }); } }
  }
  X.model = M.construirMes(u, MS.anio, MS.mes, { fl: X.fl, previo, eventos: X.eventos }, cfgMensual(u));
  const ins = MS.sh.inp ? M.inspecciones(MS.sh.inp.rows, u, MS.anio, MS.mes) : { lista: [], observacionesLista: [], realizadas: 0, observaciones: 0, levantadas: 0, enProceso: 0 };
  const gi = X.guardado && X.guardado.insp;
  X.inspObs = ins.observacionesLista; X.clases = Object.assign({}, (X.guardado && X.guardado.clases) || {}, X.clases || {});
  X.insp = MS.sh.inp ? Object.assign({ realizadas: ins.realizadas, observaciones: ins.observaciones }, M.conteoClases(X.inspObs, X.clases)) : Object.assign({ realizadas: 0, observaciones: 0, A: 0, M: 0, B: 0, levA: 0, procA: 0, levM: 0, procM: 0, levB: 0, procB: 0 }, gi || {});
  X.inspLista = ins.lista;
  if (X.anexo30.length !== X.eventos.filter(e => e.clase === 'ATP').length) syncA30(u);
}
function cfgMensual(u) { const c = JSON.parse(JSON.stringify(cfg.mensual)); for (const k in c.rucs) if (!c.rucs[k]) delete c.rucs[k]; c.sexoFix = U(u).sexoFix; return c; }
function recalc() { const X = U(); X.model = M.construirMes(MS.unidad, MS.anio, MS.mes, { fl: X.fl, previo: X.previo, eventos: X.eventos }, cfgMensual(MS.unidad)); }

function prepararCPI() {
  const areas = M.CPI_AREAS.map(() => null); let fuente = '';
  let meses = Array(12).fill(null), pob = cfg.mensual.poblacion.slice(), pobArchivo = false;
  // plantilla del sistema: historial del año (si es el mismo año)
  if (MS.cpiPlantilla) { const f = MS.cpiPlantilla; if (f.anio === MS.anio) meses = f.meses.slice(); }
  const fin = MS.sh.cpiFinal && M.leerCpiFinal(XLSX, MS.sh.cpiFinal.wb);
  if (fin) { if (fin.anio === MS.anio || fin.anio == null) meses = fin.meses.map((v, i) => v != null ? v : meses[i]); if (fin.poblacion && fin.poblacion.some(x => x)) { pob = fin.poblacion; pobArchivo = true; }
    const wb = MS.sh.cpiFinal.wb; const sh = wb.SheetNames.find(n => M.MESES.includes(key(n)) || key(n) === 'SEPTIEMBRE');
    if (sh && (key(sh) === M.MESES[MS.mes - 1] || (key(sh) === 'SEPTIEMBRE' && MS.mes === 9))) {
      const a = XLSX.utils.sheet_to_json(wb.Sheets[sh], { header: 1, defval: '' }); const orden = ['MANTENIMIENTO', 'MEDIO AMBIENTE', 'GESTIÓN HUMANA', 'LOGISTICA', 'PLAN/INFRA', 'PROYECTOS', 'SEG. CIVIL', 'SALUD E HIGIENE', 'GESTIÓN SOCIAL', 'GEOLOGÍA BF', 'TECNOLOGÍA'];
      orden.forEach((nm, j) => { const v = [27, 28, 29, 30].map(r => +((a[r] || [])[6 + j]) || 0); const i = M.CPI_AREAS.findIndex(x => x[0] === nm); if (v.some(x => x)) areas[i] = v; }); fuente = 'CPI consolidado'; }
  }
  if (MS.sh.cpiAreas.length) { for (const c of MS.sh.cpiAreas) { const i = M.areaCpiIdx(c.area); if (i >= 0) areas[i] = c.v.map(v => +v || 0); } fuente = (fuente ? fuente + ' + ' : '') + MS.sh.cpiAreas.length + ' CPI de área'; }
  for (const u of UNI) for (let m = 1; m < MS.mes; m++) { const h = U(u).hist[m]; if (h && h.cpi && h.cpi.resultado != null) meses[m - 1] = h.cpi.resultado; }
  const prevManual = MS.cpi && MS.cpi.manual;
  MS.cpi = { areas, poblacion: pob, pobArchivo, meses, fuente, manual: prevManual != null ? prevManual : null };
  const g = U('PALLANCATA').guardado || U('SELENE').guardado;
  if (!fuente && g && g.cpi) { MS.cpi.areas = g.cpi.areas; MS.cpi.fuente = 'Guardado en Supabase'; }
  recalcCPI();
}
function recalcCPI() { const c = MS.cpi; if (!c.pobArchivo) c.poblacion = cfg.mensual.poblacion.slice(); c.calc = c.areas.some(a => a) ? M.cpiPonderado(c.areas.map(a => a ? a.reduce((s, x) => s + (+x || 0), 0) : null), c.poblacion) : null; c.resultado = c.manual != null ? c.manual : c.calc; }

function textosIniciales(u) {
  const D = JSON.parse(JSON.stringify(DEFAULTS[u])); const X = U(u);
  const prev = X.hist[MS.mes - 1] && X.hist[MS.mes - 1].textos; const g = X.guardado && X.guardado.textos; const base = g || prev;
  const t = { grupos: {}, lecc: D.lecc, aud: D.aud, valores: D.valores, firmante: cfg.mensual.firmante, cargo: cfg.mensual.cargo, dap: 0, dapA: 0, eo: 0, eoA: 0 };
  for (const gr of D.grupos) t.grupos[gr.id] = gr.items.slice();
  if (base) { Object.assign(t.valores, base.valores || {}); if (base.lecc) t.lecc = base.lecc; if (base.aud) t.aud = base.aud; for (const k in (base.grupos || {})) t.grupos[k] = base.grupos[k]; ['firmante', 'cargo', 'dap', 'dapA', 'eo', 'eoA'].forEach(k => { if (base[k] != null) t[k] = base[k]; }); }
  if (!g && prev) { t.dapA = prev.dapA || 0; t.eoA = prev.eoA || 0; t.dap = 0; t.eo = 0; }
  const s = MS.sh.salud && MS.sh.salud.data;
  if (s && D.grupos.some(x => x.id === 'salud_resumen')) {
    if (s.resumen.length) t.grupos.salud_resumen = s.resumen; if (s.realizo.length) t.grupos.salud_realizo = s.realizo; if (s.concl.length) t.grupos.salud_concl = s.concl;
    const [ex, cap, aus] = s.tablas; const V = t.valores;
    if (ex) for (let r = 1; r <= 3; r++) for (let c = 1; c <= 4; c++) if (ex[r] && ex[r][c] != null) V['ex_' + r + '_' + c] = ex[r][c];
    if (cap) { const rows = cap.filter(r => /CAP\.|TOTAL/i.test(r[0] || '')); rows.slice(0, 3).forEach((r, i) => { for (let c = 1; c <= 4; c++) if (r[c] != null) V['cap_' + (i + 2) + '_' + c] = r[c]; }); }
    if (aus) for (let r = 1; r <= 3; r++) if (aus[r] && aus[r][1] != null) V['aus_' + r] = aus[r][1];
  }
  const mesTxt = M.MESES[MS.mes - 1].toLowerCase();
  if (t.valores.capTexto) t.valores.capTexto = t.valores.capTexto.replace(/mes de \w+/i, 'mes de ' + mesTxt);
  return t;
}
function syncA30(u) {
  const X = U(u); const atp = X.eventos.filter(e => e.clase === 'ATP'); const g = (X.guardado && X.guardado.anexo30) || [];
  X.anexo30 = atp.map((e, i) => Object.assign({ empresa: (e.empresa || '').replace(/ S\.?A\.?C\.?$/i, '').toUpperCase(), edad: '', civil: '', instruccion: '', experiencia: '', hora: '', dia: '', mes: 'G.' + MS.mes + '. ' + M.mesCap(MS.mes), lesion: '', diasPerdidos: e.dias || '', anexo33: '-', diasCargo: '-', incapacidad: '', ocupacion: '', remuneracion: '' }, X.anexo30[i] || g[i] || {}));
}

/* ---- revisión (por unidad) ---- */
const CLS = Object.entries(M.CLASES);
function renderRevision() {
  const X = U(), m = X.model; if (!m) return; const T = m.T;
  const info = m.warn.filter(x => /sin sexo/.test(x)).map(x => x.replace(' Revísalos en la tabla de personal sin sexo.', ''));
  const w = m.warn.filter(x => !/sin sexo/.test(x));
  if (MS.sh.ce) {
    const ey = M.eventosAnio(MS.sh.ce.rows, MS.unidad, MS.anio, MS.mes), dif = [];
    if (ey.INC !== T.incA) dif.push('incidentes ' + T.incA + ' vs ' + ey.INC);
    if (ey.LEVE !== T.leveA) dif.push('accidentes leves ' + T.leveA + ' vs ' + ey.LEVE);
    if (ey.ATP !== T.incapA) dif.push('con tiempo perdido ' + T.incapA + ' vs ' + ey.ATP);
    if (ey.MORTAL !== T.mortalA) dif.push('mortales ' + T.mortalA + ' vs ' + ey.MORTAL);
    if (dif.length) w.push('Acumulado del año distinto a Safety HOC (anexos vs ConsultaEvento): ' + dif.join(' · ') + '. Revisa la clase de los eventos o los anexos del mes anterior.');
  }
  if (MS.cpi && MS.cpi.resultado == null) w.push('No hay CPI de áreas para este mes: carga los CPI o escribe el resultado a mano.');
  if (!MS.sh.ce) w.push('Falta el ConsultaEvento del año: los accidentes e incidentes del mes no se cargaron.');
  if (!MS.sh.inp) w.push('Sin INPListaExcel: las inspecciones quedan en cero (puedes escribirlas a mano).');
  const otroMes = MS.sh.cpiAreas.filter(c => { const k = key(c.mes || ''); const mi = M.MESES.findIndex(x => k.includes(x)); return mi >= 0 && mi + 1 !== MS.mes; });
  if (otroMes.length) w.push('CPI de otro mes: ' + otroMes.map(c => c.area + ' (' + c.mes + ')').join(', ') + '. Carga los CPI de ' + M.mesCap(MS.mes) + '.');
  const ev = X.eventos.filter(e => e.clase === 'ATP' && !e.dias); if (ev.length) w.push(ev.length + ' accidente(s) con tiempo perdido sin días perdidos: escríbelos para el índice de severidad.');
  $('#mWarn').innerHTML = '<div class="okbox"><b>' + esc(M.UNIDADES[MS.unidad].nombre) + ' · acumulados del año</b>Tomados de: ' + esc(X.previoFuente) + '</div>' + (info.length ? '<div class="okbox"><b>Sexo asignado por el nombre</b>' + esc(info.join(' ')) + ' Puedes cambiarlo abajo si alguno no corresponde.</div>' : '') + (w.length ? '<div class="warnbox"><b>Revisa antes de descargar</b><ul>' + w.map(x => '<li>' + esc(x) + '</li>').join('') + '</ul></div>' : '');
  $('#mKpis').innerHTML = [
    ['dk', 'Trabajadores', nf(T.emp + T.obr), 'Emp. ' + nf(T.emp) + ' · Obr. ' + nf(T.obr)], ['', 'Horas hombre del mes', nf(T.hh), 'Acumulado ' + nf(T.hhA)],
    ['', 'Índice de frecuencia', T.IF.toFixed(2), 'Acum. ' + T.IFA.toFixed(2)], ['', 'Índice de severidad', T.IS.toFixed(2), 'Acum. ' + T.ISA.toFixed(2)],
    ['', 'Accidentabilidad', T.IA.toFixed(2), 'Acum. ' + T.IAA.toFixed(2)], ['', 'Eventos del mes', nf(T.inc + T.incp + T.leve + T.incap + T.mortal), 'Inc ' + T.inc + ' · AL ' + T.leve + ' · ATP ' + T.incap]
  ].map(([c, s, b, e]) => '<div class="kpi ' + c + '"><small>' + s + '</small><b>' + b + '</b><em>' + e + '</em></div>').join('');
  renderEventos(); renderA30();
  const tot = Array(16).fill(0); m.anexoA.forEach(r => r.v.forEach((x, i) => tot[i] += x));
  const hd = ['Empresa', 'RUC'].concat(['L', 'R', 'N', 'X'].map(x => 'Obr H ' + x), ['L', 'R', 'N', 'X'].map(x => 'Obr M ' + x), ['L', 'R', 'N', 'X'].map(x => 'Emp H ' + x), ['L', 'R', 'N', 'X'].map(x => 'Emp M ' + x), ['Total']);
  $('#mA').innerHTML = '<thead><tr>' + hd.map((h, i) => '<th' + (i > 1 ? ' class="n"' : '') + '>' + h + '</th>').join('') + '</tr></thead><tbody>' +
    m.anexoA.map(r => '<tr><td>' + esc(r.nombre) + '</td><td' + (r.ruc ? '' : ' style="color:var(--bad)"') + '>' + esc(r.ruc || 'falta RUC') + '</td>' + r.v.map(x => '<td class="n">' + (x || '') + '</td>').join('') + '<td class="n"><b>' + r.v.reduce((s, x) => s + x, 0) + '</b></td></tr>').join('') +
    '<tr class="tot"><td>TOTALES</td><td></td>' + tot.map(x => '<td class="n">' + x + '</td>').join('') + '<td class="n">' + tot.reduce((s, x) => s + x, 0) + '</td></tr></tbody>';
  $('#mAinfo').textContent = 'L local · R regional (' + (MS.unidad === 'SELENE' ? 'Apurímac' : 'Ayacucho') + ') · N nacional · X extranjero';
  const opts = m.filas.map(f => f.nombre);
  $('#mHH').innerHTML = '<thead><tr><th>Empresa (cuadro acumulado)</th><th>Viene de</th><th class="n">Emp.</th><th class="n">Obr.</th><th class="n">Eventual / visita</th><th class="n">Días</th><th class="n">HH mes</th><th class="n">HH acum.</th></tr></thead><tbody>' +
    m.filas.filter(f => f.hh || f.emp || f.obr || f.nuevo).map(f => '<tr class="' + (f.nuevo ? 'new' : '') + '"><td>' + esc(f.nombre) + (f.nuevo ? ' <span class="tag tag-gold">nueva</span>' : '') + '</td><td><small>' + esc((f.fuentes || []).join(' · ')) + '</small>' +
      ((f.fuentes || []).filter(x => x !== 'Personal de compañía').length ? ' <select class="selc" data-remap="' + esc(f.fuentes.filter(x => x !== 'Personal de compañía')[0]) + '" aria-label="Reasignar"><option value="">↔ reasignar…</option>' + opts.filter(o => o !== f.nombre).map(o => '<option>' + esc(o) + '</option>').join('') + '</select>' : '') + '</td>' +
      '<td class="n">' + f.empFL + '</td><td class="n">' + f.obr + '</td><td class="n">' + f.ev + '</td><td class="n">' + f.evDias + '</td><td class="n"><b>' + nf(f.hh) + '</b></td><td class="n">' + nf(f.hhA) + '</td></tr>').join('') +
    '<tr class="tot"><td>TOTAL (' + m.filas.length + ' empresas en el cuadro)</td><td></td><td class="n">' + nf(m.filas.reduce((s, f) => s + f.empFL, 0)) + '</td><td class="n">' + nf(T.obr) + '</td><td class="n">' + nf(m.filas.reduce((s, f) => s + f.ev, 0)) + '</td><td></td><td class="n">' + nf(T.hh) + '</td><td class="n">' + nf(T.hhA) + '</td></tr></tbody>';
  $('#mHHinfo').textContent = '(emp. + obr.) × 8 h × ' + m.dias + ' días + días de eventuales y visitas × 8 h';
  const ex = X.fl ? M.horasHombre(X.fl, MS.unidad, MS.anio, MS.mes, [], cfgMensual(MS.unidad)).excluidas : [];
  $('#mExcl').textContent = ex.length ? 'No suman horas hombre (fiscalizaciones): ' + [...new Set(ex.map(x => x.empresa))].join(', ') + ' · ' + ex.length + ' persona(s). Se cambia en Configuración.' : '';
  const ss = (X.fl && X.fl.sinSexo) || [];
  $('#mSexC').classList.toggle('hide', !ss.length);
  $('#mSex').innerHTML = '<thead><tr><th>Trabajador</th><th>Empresa</th><th>Sexo</th></tr></thead><tbody>' + ss.map(p => { const v = X.sexoFix[p.dni] || p.sexo; return '<tr><td>' + esc(p.nombre) + '</td><td>' + esc(p.empresa) + '</td><td><select class="selc" data-sx="' + esc(p.dni) + '"><option value="M"' + (v === 'M' ? ' selected' : '') + '>Hombre</option><option value="F"' + (v === 'F' ? ' selected' : '') + '>Mujer</option></select></td></tr>'; }).join('') + '</tbody>';
  renderInsp(); renderCPI();
}
$('#mHH').addEventListener('change', e => { const s = e.target.dataset.remap; if (s == null || !e.target.value) return; cfg.mensual.empresaMap[key(s)] = e.target.value; guardar('mensual'); recalc(); renderRevision(); toast(s + ' → ' + e.target.value, 'ok'); });
$('#mSex').addEventListener('change', e => { const d = e.target.dataset.sx; if (d == null) return; U().sexoFix[d] = e.target.value; recalc(); renderRevision(); });
function renderEventos() {
  const X = U(); const emps = ['CIA'].concat(X.model.filas.map(f => f.nombre).filter(n => !M.esTitular(n)));
  const el = $('#mEv');
  if (!X.eventos.length) { el.innerHTML = '<p class="small muted" style="margin:0">' + (MS.sh.ce ? 'Sin accidentes ni incidentes en Safety HOC para ' + M.mesCap(MS.mes) + '.' : 'Sin ConsultaEvento cargado.') + ' Si hubo alguno, agrégalo.</p>'; return; }
  el.innerHTML = '<div class="tscroll"><table class="tbl tsm"><thead><tr><th>Fecha</th><th>Código / descripción</th><th>Clase</th><th>Empresa</th><th>Tipo (tabla)</th><th class="n">Días perdidos</th><th></th></tr></thead><tbody>' +
    X.eventos.map((e, i) => '<tr><td><input type="date" class="selc" data-ev="' + i + '" data-k="fecha" value="' + esc(e.fecha) + '"></td><td><b>' + esc(e.codigo || 'Manual') + '</b><br><small>' + esc((e.descripcion || '').slice(0, 140)) + '</small>' + (e.nota ? '<br><small style="color:var(--bad)">' + esc(e.nota) + '</small>' : '') + '</td>' +
      '<td><select class="selc" data-ev="' + i + '" data-k="clase">' + CLS.map(([k, v]) => '<option value="' + k + '"' + (e.clase === k ? ' selected' : '') + '>' + esc(v) + '</option>').join('') + '</select></td>' +
      '<td><select class="selc" data-ev="' + i + '" data-k="empresa">' + (emps.some(x => key(x) === key(e.empresa)) || M.matchEmpresa(e.empresa, emps) >= 0 ? '' : '<option selected>' + esc(e.empresa) + '</option>') + emps.map(x => '<option' + ((key(x) === key(e.empresa) || (e.empresa !== 'CIA' && emps[M.matchEmpresa(e.empresa, emps)] === x)) ? ' selected' : '') + '>' + esc(x) + '</option>').join('') + '</select></td>' +
      '<td><select class="selc" data-ev="' + i + '" data-k="tipoTabla"><option value="">—</option>' + Array.from({ length: 22 }, (_, k) => '<option' + (+e.tipoTabla === k + 1 ? ' selected' : '') + '>' + (k + 1) + '</option>').join('') + '</select></td>' +
      '<td class="n"><input type="number" min="0" class="numi" data-ev="' + i + '" data-k="dias" value="' + esc(e.dias || 0) + '"></td><td><button class="xbtn" data-evdel="' + i + '" aria-label="Quitar">✕</button></td></tr>').join('') + '</tbody></table></div>';
}
$('#mEv').addEventListener('change', e => { const i = e.target.dataset.ev; if (i == null) return; const k = e.target.dataset.k; const X = U(); X.eventos[+i][k] = k === 'dias' ? (+e.target.value || 0) : e.target.value; X.eventos[+i].nota = ''; if (k === 'clase' || k === 'dias') syncA30(MS.unidad); recalc(); renderRevision(); });
$('#mEv').addEventListener('click', e => { const i = e.target.dataset.evdel; if (i == null) return; U().eventos.splice(+i, 1); syncA30(MS.unidad); recalc(); renderRevision(); });
$('#mEvAdd').onclick = () => { U().eventos.push({ codigo: '', fecha: MS.anio + '-' + String(MS.mes).padStart(2, '0') + '-01', clase: 'INC', empresa: 'CIA', descripcion: 'Evento agregado manualmente', tipoTabla: '', dias: 0 }); recalc(); renderRevision(); };
function renderA30() {
  const X = U(); $('#mA30c').classList.toggle('hide', !X.anexo30.length); if (!X.anexo30.length) return;
  editor($('#mA30'), X.anexo30, [{ k: 'empresa', l: 'Empresa' }, { k: 'edad', l: 'Edad (A)' }, { k: 'civil', l: 'Estado civil (B)' }, { k: 'instruccion', l: 'Grado de instrucción (C)' }, { k: 'experiencia', l: 'Años de experiencia (D)' }, { k: 'hora', l: 'Hora (E)' }, { k: 'dia', l: 'Día (F)' }, { k: 'mes', l: 'Mes (G)' },
    { k: 'lesion', l: 'Clasificación de lesión (Tabla 6)' }, { k: 'diasPerdidos', l: 'Días perdidos' }, { k: 'incapacidad', l: 'Incapacidad (H)' }, { k: 'ocupacion', l: 'Ocupación (Tabla 3)' }, { k: 'remuneracion', l: 'Remuneración diaria S/.' }], { titulo: 'ATP' });
}
function renderInsp() {
  const X = U(), i = X.insp; const f = (k, l) => '<div><label class="small" for="in_' + k + '">' + l + '</label><input type="number" min="0" class="inp sm" id="in_' + k + '" data-in="' + k + '" value="' + (i[k] || 0) + '"></div>';
  $('#mInsInfo').textContent = MS.sh.inp ? X.inspLista.length + ' planeadas · ' + X.inspObs.length + ' observaciones (celda PROBLEMA)' : 'sin INPListaExcel';
  const tabla = X.inspObs.length ? '<span class="lbl" style="margin-top:12px">Clase de cada observación <small class="muted" style="text-transform:none;letter-spacing:0">el INP no la trae · por defecto B</small></span>' +
    '<div class="row" style="gap:6px;margin-bottom:6px"><button class="btn btn-line mini" data-todas="B">Todas B</button><button class="btn btn-line mini" data-todas="M">Todas M</button></div>' +
    '<div class="tscroll" style="max-height:340px"><table class="tbl tsm"><thead><tr><th>Inspección</th><th>Observación</th><th>Estado</th><th>Clase</th></tr></thead><tbody>' +
    X.inspObs.map(o => { const c = X.clases[o.id] || 'B'; return '<tr><td><b>' + esc(o.codigo.replace(/^.*-(\d+)$/, '$1')) + '</b><br><small>' + esc(o.area) + '</small></td><td><small>' + o.n + '. ' + esc(o.texto.slice(0, 160)) + '</small></td><td>' + (o.cerrada ? '<span class="tag tag-ok">levantada</span>' : '<span class="tag tag-warn">en proceso</span>') + '</td><td><div class="seg segs" role="group">' +
      ['A', 'M', 'B'].map(k => '<button data-cl="' + esc(o.id) + '" data-v="' + k + '" class="' + (c === k ? 'on' : '') + '">' + k + '</button>').join('') + '</div></td></tr>'; }).join('') + '</tbody></table></div>' : '';
  $('#mIns').innerHTML = '<div class="g3">' + f('realizadas', 'Inspecciones realizadas') + f('observaciones', 'N° de observaciones') + '<div></div>' + f('A', 'Clase A') + f('M', 'Clase M') + f('B', 'Clase B') + f('levA', 'A levantadas') + f('levM', 'M levantadas') + f('levB', 'B levantadas') + f('procA', 'A en proceso') + f('procM', 'M en proceso') + f('procB', 'B en proceso') + '</div>' + tabla;
}
$('#mIns').addEventListener('click', e => {
  const X = U(); const b = e.target.closest('[data-cl],[data-todas]'); if (!b) return;
  if (b.dataset.todas) X.inspObs.forEach(o => X.clases[o.id] = b.dataset.todas); else X.clases[b.dataset.cl] = b.dataset.v;
  Object.assign(X.insp, M.conteoClases(X.inspObs, X.clases)); renderInsp();
});
$('#mIns').addEventListener('input', e => { const k = e.target.dataset.in; if (!k) return; U().insp[k] = +e.target.value || 0; });
function renderCPI() {
  const c = MS.cpi; $('#mCpiInfo').textContent = (c.fuente || 'sin datos') + ' · común a las dos unidades';
  $('#mCpi').innerHTML = '<div class="tscroll"><table class="tbl tsm"><thead><tr><th>Área</th><th class="n">I</th><th class="n">II</th><th class="n">III</th><th class="n">IV</th><th class="n">Total</th><th class="n">Población</th></tr></thead><tbody>' +
    M.CPI_AREAS.map(([n], i) => { const a = c.areas[i]; return '<tr><td>' + esc(n) + '</td>' + [0, 1, 2, 3].map(q => '<td class="n"><input class="numi" type="number" step="0.01" data-cpi="' + i + ':' + q + '" value="' + (a ? +(+a[q]).toFixed(4) : '') + '"></td>').join('') + '<td class="n"><b>' + (a ? a.reduce((s, x) => s + (+x || 0), 0).toFixed(2) : '—') + '</b></td><td class="n">' + (c.poblacion[i] || 0) + '</td></tr>'; }).join('') +
    '<tr class="tot"><td>PALLANCATA / SELENE</td><td colspan="4"></td><td class="n">' + (c.calc != null ? c.calc.toFixed(2) : '—') + '</td><td class="n">' + c.poblacion.reduce((s, x) => s + (+x || 0), 0) + '</td></tr></tbody></table></div>' +
    '<div class="row" style="margin-top:10px"><label class="small" for="cpiMan" style="margin:0">Resultado a usar (%)</label><input id="cpiMan" type="number" step="0.01" class="inp sm" style="width:120px" value="' + (c.resultado != null ? c.resultado.toFixed(2) : '') + '"><span class="small muted">ponderado por la población del CPI consolidado (se edita en Configuración)</span></div>';
}
$('#mCpi').addEventListener('change', e => {
  const t = e.target;
  if (t.id === 'cpiMan') { MS.cpi.manual = t.value === '' ? null : +t.value; recalcCPI(); renderCPI(); return; }
  const k = t.dataset.cpi; if (!k) return; const [i, q] = k.split(':').map(Number); if (!MS.cpi.areas[i]) MS.cpi.areas[i] = [0, 0, 0, 0]; MS.cpi.areas[i][q] = +t.value || 0; MS.cpi.manual = null; recalcCPI(); renderCPI();
});

/* ---- textos (por unidad) ---- */
function fotosHigiene(u) {
  const X = U(u);
  if (X.files.fotos.length) return X.files.fotos.map(f => ({ bytes: f.bytes, url: f.url }));
  if (u === 'PALLANCATA' && MS.sh.ppt && MS.sh.ppt.higiene.length) return MS.sh.ppt.higiene.slice(0, 2).map(t => CH.toBytes(PPT.dibujarTabla(t)));
  return [];
}
function renderTextos() {
  const X = U(), t = X.textos, D = DEFAULTS[MS.unidad];
  $('#tFirm').value = t.firmante; $('#tCargo').value = t.cargo; $('#tCpiTxt').value = MS.cpi.resultado != null ? MS.cpi.resultado.toFixed(2) : '';
  ['dap', 'dapA', 'eo', 'eoA'].forEach(k => { const el = $('#t' + k[0].toUpperCase() + k.slice(1)); el.value = t[k] || 0; el.oninput = e => { t[k] = +e.target.value || 0; }; });
  $('#tFirm').oninput = e => { t.firmante = e.target.value; cfg.mensual.firmante = e.target.value; guardar('mensual'); };
  $('#tCargo').oninput = e => { t.cargo = e.target.value; cfg.mensual.cargo = e.target.value; guardar('mensual'); };
  $('#tCpiTxt').onchange = e => { MS.cpi.manual = e.target.value === '' ? null : +e.target.value; recalcCPI(); };
  const V = t.valores;
  const val = (k, l) => k in V ? '<div><label class="small" for="v_' + k + '">' + l + '</label><input class="inp sm" id="v_' + k + '" data-v="' + k + '" value="' + esc(V[k]) + '"></div>' : '';
  let h = '<div class="card"><h3 class="ttl">Capacitación y requisitos legales</h3><label class="small" for="v_capTexto">Texto de capacitación</label><textarea class="ta" id="v_capTexto" data-v="capTexto">' + esc(V.capTexto || '') + '</textarea>' +
    '<div class="g4" style="margin-top:10px">' + val('rl_c', 'Cumple') + val('rl_nc', 'No cumple') + val('rl_na', 'No aplica') + val('rl_t', 'Total de requisitos') + '</div></div>';
  h += '<div class="g2e"><div class="card"><h3 class="ttl">Planes de acción de lecciones aprendidas</h3><div id="tLecc"></div></div><div class="card"><h3 class="ttl">Cumplimiento a las auditorías</h3><div id="tAud"></div></div></div>';
  if ('ex_1_1' in V) {
    const tab = (rows, cols, pref) => '<table class="tbl tsm"><thead><tr><th></th>' + cols.map(c => '<th>' + c + '</th>').join('') + '</tr></thead><tbody>' + rows.map(([r, n]) => '<tr><td>' + n + '</td>' + cols.map((_, c) => '<td><input class="numi" style="width:90px" data-v="' + pref + r + '_' + (c + 1) + '" value="' + esc(V[pref + r + '_' + (c + 1)]) + '"></td>').join('') + '</tr>').join('') + '</tbody></table>';
    h += '<div class="card"><h3 class="ttl">Salud ocupacional <small>' + (MS.sh.salud ? 'tomado de ' + esc(MS.sh.salud.name) : 'carga el informe de salud e higiene (Word) para llenarlo solo') + '</small></h3>' +
      '<div class="g2e"><div><span class="lbl">Exámenes ocupacionales</span>' + tab([[1, 'CIA'], [2, 'Contratas'], [3, 'Total']], ['Ingreso', 'Periódico', 'Retiro', 'Total'], 'ex_') + '</div>' +
      '<div><span class="lbl">Capacitación en salud ocupacional</span>' + tab([[2, 'Interna'], [3, 'Externa'], [4, 'Total']], ['Asistencia', 'Horas', 'H/H', 'Acum. año'], 'cap_') + '</div></div>' +
      '<div class="g3" style="margin-top:10px">' + val('aus_1', 'Ausentismo · CÍA ARES (días)') + val('aus_2', 'Ausentismo · contrata') + val('aus_3', 'Ausentismo · total') + '</div></div>';
  }
  if ('saludTexto' in V) h += '<div class="card"><h3 class="ttl">Salud ocupacional</h3><textarea class="ta" data-v="saludTexto">' + esc(V.saludTexto) + '</textarea></div>';
  if (D.imagenes.hig1) {
    const fh = fotosHigiene(MS.unidad);
    h += '<div class="card"><h3 class="ttl">Higiene industrial · monitoreo de gases <small>' + (X.files.fotos.length ? 'imágenes cargadas a mano' : MS.sh.ppt ? 'tablas tomadas del PPT (' + esc(MS.sh.ppt.name) + ')' : 'carga el PPT de salud e higiene') + '</small></h3><div class="higs">' + fh.map((f, i) => '<img src="' + f.url + '" alt="Higiene ' + (i + 1) + '" class="chartimg">').join('') + '</div>' +
      '<div class="fotos" style="margin-top:8px">' + X.files.fotos.map((f, i) => '<div class="ph"><img src="' + f.url + '" alt=""><button data-hdel="' + i + '">✕</button></div>').join('') + (X.files.fotos.length < 2 ? '<label class="addph">＋ Usar otra imagen<input type="file" accept="image/*" id="higAdd" multiple></label>' : '') + '</div></div>';
  }
  h += '<div class="card"><h3 class="ttl">Textos con viñetas <small>una línea = una viñeta · se guardan para el mes siguiente</small></h3><div class="cols2">' +
    D.grupos.map(g => '<div class="grp"><h4>' + esc(g.titulo) + '</h4><textarea class="ta" data-g="' + g.id + '" aria-label="' + esc(g.titulo) + '">' + esc((t.grupos[g.id] || []).join('\n')) + '</textarea></div>').join('') + '</div></div>';
  $('#mTextos').innerHTML = h;
  editor($('#tLecc'), t.lecc, [{ k: 'evento', l: 'Evento', c: 'w2' }, { k: 'impl', l: 'Implementados' }, { k: 'proc', l: 'En proceso' }, { k: 'total', l: 'Total' }], { titulo: 'Evento' });
  editor($('#tAud'), t.aud, [{ k: 'auditoria', l: 'Auditoría (fecha)', t: 'textarea', c: 'wf' }, { k: 'pend', l: 'Pendientes' }, { k: 'impl', l: 'Implementadas' }, { k: 'total', l: 'Total' }], { titulo: 'Auditoría' });
}
$('#mTextos').addEventListener('input', e => { const t = e.target, X = U(); if (t.dataset.v) X.textos.valores[t.dataset.v] = t.value; if (t.dataset.g) X.textos.grupos[t.dataset.g] = t.value.split('\n').map(x => x.trim()).filter(Boolean); });
$('#mTextos').addEventListener('change', async e => { if (e.target.id === 'higAdd') { const X = U(); for (const f of Array.from(e.target.files).slice(0, 2 - X.files.fotos.length)) X.files.fotos.push(await comprimir(f, 1600)); renderTextos(); } });
$('#mTextos').addEventListener('click', e => { const i = e.target.dataset.hdel; if (i == null) return; U().files.fotos.splice(+i, 1); renderTextos(); });

/* ---- entregables ---- */
const ENTREG = [
  ['ANEXOS MEM', 'ax', 'Anexos A, A-II, 24 a 30 + horas hombre', true],
  ['CPI', 'cpi', 'CPI consolidado de las dos unidades', false],
  ['INDICADORES', 'in', 'Indicadores de seguridad', true],
  ['INFORMES', 'ej', 'Informe ejecutivo', true],
  ['INFORMES', 'me', 'Informe mensual con CPI, salud e higiene', true]
];
function nombre(k, u) {
  const N = u ? M.UNIDADES[u].nombre : '', mm = M.mesCap(MS.mes), y = MS.anio;
  return { ej: '1.- Inf. Ejecutivo ' + N + ' ' + mm + ' ' + y + '.docx', me: '2.- Inf. Mensual ' + N + ' ' + mm + ' ' + y + '.docx', in: '3.-Indicadores de Seguridad ' + N + ' ' + mm + ' ' + y + '.xlsx',
    ax: '4.- Anexos A, A-II, 24,25,26,27,28,29,30 ' + N + ' ' + mm + ' ' + y + '.xlsx', cpi: 'COF-DGG14-07 CPI Pallancata - Selene ' + M.MESES[MS.mes - 1] + ' ' + y + '.xlsx' }[k];
}
function graficos() {
  const c = MS.cpi; const orden = ['MANTENIMIENTO', 'MEDIO AMBIENTE', 'GESTIÓN HUMANA', 'LOGISTICA', 'PLAN/INFRA', 'SEG. CIVIL', 'PROYECTOS', 'TECNOLOGÍA', 'GESTIÓN SOCIAL', 'SALUD E HIGIENE'];
  const vals = orden.map(n => { const a = c.areas[M.CPI_AREAS.findIndex(x => x[0] === n)]; return a ? a.reduce((s, x) => s + (+x || 0), 0) : null; });
  const g1 = CH.toBytes(CH.barras({ titulo: 'Cumplimiento por área y resultado final Unidad: PALLANCATA - SELENE', labels: orden.concat(['PALLANCATA / SELENE']), values: vals.concat([c.resultado]), min: 0, max: 100, paso: 10, serie: '% Cumplimiento x área' }));
  const meses = c.meses.slice(); meses[MS.mes - 1] = c.resultado; for (let m = MS.mes; m < 12; m++) meses[m] = null;
  const usados = meses.filter(v => v != null); const prom = usados.length ? usados.reduce((s, x) => s + x, 0) / usados.length : null;
  const g2 = CH.toBytes(CH.barras({ titulo: 'Cumplimiento por área y resultado final Unidad PALLANCATA - SELENE', labels: M.MESES.concat(['PALLANCATA / SELENE']), values: meses.concat([prom]), min: 50, max: 100, paso: 10, serie: '% Cumplimiento' }));
  return { g1, g2 };
}
function datosDoc(u) {
  const X = U(u), T = X.model.T, t = X.textos; const mesN = M.MESES[MS.mes - 1];
  const cpiPct = MS.cpi.resultado != null ? MS.cpi.resultado.toFixed(2) : '—';
  const base = Object.assign({}, DG.datosIndicadores(T, { dap: t.dap, dapA: t.dapA, eo: t.eo, eoA: t.eoA, eol: 0, eolA: 0 }), {
    resumen: DG.resumenEjecutivo(mesN, T, { dap: t.dap }), firmante: t.firmante, cargo: t.cargo, MESANIO: mesN + ' ' + MS.anio, MES: mesN, MesCap: M.mesCap(MS.mes), anio: MS.anio });
  const ej = Object.assign({}, base, { cpiTexto: 'CPI del mes de ' + mesN.toLowerCase() + ', se obtuvo ' + cpiPct + '%.' });
  const me = Object.assign({}, base, t.valores, { lecc: t.lecc, aud: t.aud, cpiTexto: 'El resultado de la evaluación de CPI del mes de ' + mesN.toLowerCase() + ' es de ' + (MS.cpi.resultado != null ? (Math.round(MS.cpi.resultado * 100) / 100) : '—') + '%.' });
  for (const g of DEFAULTS[u].grupos) me[g.id] = (t.grupos[g.id] || []).length ? t.grupos[g.id] : ['—'];
  return { ej, me };
}
function indicadoresMes(u) { const X = U(u), T = X.model.T; return { unidad: u, mes: MS.mes, anio: MS.anio, leves: T.leve, atp: T.incap, mortales: T.mortal, dias: T.dias, hht: T.hh, incidentes: T.inc, insp: X.insp }; }
async function generar(k, u) {
  if (k === 'cpi') { const buf = MS.sh.cpiFinal ? MS.sh.cpiFinal.buf : await plantilla('cpi.xlsx'); return [nombre('cpi'), MX.escribirCPI(buf, { mes: MS.mes, anio: MS.anio, areas: MS.cpi.areas, poblacion: MS.cpi.poblacion, resultado: MS.cpi.resultado || 0, meses: MS.cpi.meses }), XMIME]; }
  const X = U(u);
  if (k === 'ax') { const buf = X.files.anexos ? X.files.anexos.buf : await plantilla('anexos_' + u + '.xlsx'); return [nombre(k, u), MX.escribirAnexos(buf, X.model, { anexo30: X.anexo30 }), XMIME]; }
  if (k === 'in') {
    const buf = X.files.indic ? X.files.indic.buf : await plantilla('indicadores_' + u + '.xlsx');
    const historial = {}; for (let mm = 1; mm < MS.mes; mm++) if (X.hist[mm] && X.hist[mm].indicadores) historial[mm] = X.hist[mm].indicadores;
    return [nombre(k, u), MX.escribirIndicadores(buf, Object.assign(indicadoresMes(u), { historial })), XMIME];
  }
  const d = datosDoc(u); const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  if (k === 'ej') return [nombre(k, u), DG.render(await plantilla('ejecutivo_' + u + '.docx'), d.ej), DOCX];
  if (k === 'me') {
    const D = DEFAULTS[u]; const g = graficos(); const imgs = {};
    imgs[D.imagenes.cpi_mes] = g.g1.bytes; imgs[D.imagenes.cpi_anio] = g.g2.bytes;
    if (D.imagenes.hig1) { const fh = fotosHigiene(u); imgs[D.imagenes.hig1] = fh[0] ? fh[0].bytes : null; imgs[D.imagenes.hig2] = fh[1] ? fh[1].bytes : null; }
    return [nombre(k, u), DG.render(await plantilla('mensual_' + u + '.docx'), d.me, imgs), DOCX];
  }
}
function listaEntregables() {
  const out = [];
  for (const [carpeta, k, desc, porUnidad] of ENTREG) {
    if (!porUnidad) { out.push({ carpeta, k, u: null, desc, n: nombre(k) }); continue; }
    for (const u of UNI) out.push({ carpeta, k, u, desc: desc + ' · ' + M.UNIDADES[u].nombre, n: nombre(k, u), off: !U(u).model });
  }
  return out;
}
function renderDescargas() {
  const L = listaEntregables(); const grupos = [...new Set(L.map(x => x.carpeta))];
  $('#mDl').innerHTML = grupos.map(gp => '<div class="dlg"><h4>📁 ' + gp + '</h4><div class="dlgrid">' + L.filter(x => x.carpeta === gp).map(x => '<button class="dl" data-dl="' + x.k + '" data-u="' + (x.u || '') + '"' + (x.off ? ' disabled title="Falta la fuerza laboral de esta unidad"' : '') + '><span class="ic ' + (/docx$/.test(x.n) ? 'w' : 'x') + '">' + (/docx$/.test(x.n) ? 'DOCX' : 'XLSX') + '</span><span><b>' + esc(x.n) + '</b><small>' + esc(x.off ? 'Falta la fuerza laboral' : x.desc) + '</small></span></button>').join('') + '</div></div>').join('');
  const n = L.filter(x => !x.off).length;
  $('#mDlInfo').textContent = n + ' de 9 entregables · ' + M.mesCap(MS.mes) + ' ' + MS.anio;
  try { const g = graficos(); $('#cpiImg1').src = g.g1.url; $('#cpiImg2').src = g.g2.url; } catch (e) { console.error(e); }
  $('#mMsg').textContent = '';
}
$('#mDl').addEventListener('click', async e => {
  const b = e.target.closest('[data-dl]'); if (!b || b.disabled) return; const html = b.innerHTML; b.disabled = true;
  try { const [n, data, mime] = await generar(b.dataset.dl, b.dataset.u || null); bajar(data, n, mime); }
  catch (x) { console.error(x); toast('No se pudo generar: ' + x.message, 'err'); }
  b.disabled = false; b.innerHTML = html;
});
$('#mZip').onclick = async () => {
  const b = $('#mZip'); const t0 = b.textContent; b.disabled = true; b.innerHTML = '<span class="spin"></span> Generando los entregables…';
  try {
    const z = new PizZip(); const base = 'ENTREGABLES ' + M.MESES[MS.mes - 1] + ' ' + MS.anio + '/';
    for (const x of listaEntregables().filter(x => !x.off)) { const [n, data] = await generar(x.k, x.u); z.file(base + x.carpeta + '/' + n, data instanceof Blob ? new Uint8Array(await data.arrayBuffer()) : data); }
    bajar(z.generate({ type: 'blob', compression: 'DEFLATE' }), 'Entregables ' + M.mesCap(MS.mes) + ' ' + MS.anio + ' Pallancata - Selene.zip', 'application/zip');
    toast('Listo: entregables ordenados por carpeta en el .zip', 'ok');
  } catch (x) { console.error(x); toast('No se pudo generar: ' + x.message, 'err'); }
  b.disabled = false; b.textContent = t0;
};
$('#mSave').onclick = async () => {
  if (!SES) { abrirLogin(); return; }
  let ok = 0;
  for (const u of unidadesConFL()) {
    const X = U(u), m = X.model, T = m.T;
    const datos = {
      resumen: { trabajadores: T.emp + T.obr, hh: T.hh, hhA: T.hhA, IF: T.IF, IS: T.IS, IA: T.IA, eventos: T.inc + T.incp + T.leve + T.incap + T.mortal, cpi: MS.cpi.resultado },
      previo: { anio: MS.anio, mes: MS.mes, ordenA: m.anexoA.filter(r => !r.titular).map(r => ({ nombre: r.nombre, ruc: r.ruc })), companias: m.filas.map(f => ({ nombre: f.nombre, meses: f.meses, acum: { inc: f.incA, incp: f.incpA, leve: f.leveA, incap: f.incapA, mortal: f.mortalA, dias: f.diasA, mes: { inc: f.inc, incp: f.incp, leve: f.leve, incap: f.incap, mortal: f.mortal, dias: f.dias } } })) },
      indicadores: indicadoresMes(u), insp: X.insp, clases: X.clases, eventos: X.eventos, anexo30: X.anexo30,
      cpi: { resultado: MS.cpi.resultado, areas: MS.cpi.areas, poblacion: MS.cpi.poblacion },
      textos: X.textos, archivos: Object.fromEntries(Object.entries(X.files).filter(([k, v]) => v && v.name).map(([k, v]) => [k, v.name]))
    };
    try { await A('inf_mensual_guardar', { p_d: { unidad: u, anio: MS.anio, mes: MS.mes, datos } }); ok++; } catch (e) { toast(M.UNIDADES[u].nombre + ': ' + e.message, 'err'); }
  }
  if (ok) { $('#mMsg').textContent = 'Guardado en Supabase (' + ok + ' unidad' + (ok > 1 ? 'es' : '') + '). El próximo mes tomará estos acumulados y textos.'; toast('Informe mensual guardado', 'ok'); }
};
plantilla('cpi.xlsx').then(b => { MS.cpiPlantilla = M.leerCpiFinal(XLSX, XLSX.read(b, { type: 'array' })); }).catch(() => {});

/* ================= Historial ================= */
async function historial() {
  if (!SES) { $('#hMen').innerHTML = $('#hSem').innerHTML = '<p class="small muted">Inicia sesión para ver los informes guardados.</p><button class="btn btn-gold small" onclick="document.getElementById(\'bIn\').click()">Iniciar sesión</button>'; return; }
  $('#hMen').innerHTML = $('#hSem').innerHTML = '<span class="spin"></span>';
  try {
    const men = await A('inf_mensual_listar', { p_unidad: null });
    $('#hMinfo').textContent = men.length + ' guardado(s)';
    $('#hMen').innerHTML = men.length ? men.map(r => '<div class="hrow"><span class="av">' + esc(M.MESES[r.mes - 1].slice(0, 3)) + '<br>' + r.anio + '</span><div class="grow"><b>' + esc(M.UNIDADES[r.unidad].nombre) + ' · ' + M.mesCap(r.mes) + ' ' + r.anio + '</b><small>' +
      (r.resumen ? nf(r.resumen.trabajadores) + ' trabajadores · ' + nf(r.resumen.hh) + ' HH · IF ' + (+r.resumen.IF || 0).toFixed(2) + ' · CPI ' + (r.resumen.cpi != null ? (+r.resumen.cpi).toFixed(2) + '%' : '—') : '') + '</small></div>' +
      '<button class="btn btn-line mini" data-abrir="' + r.unidad + ':' + r.anio + ':' + r.mes + '">Abrir</button><button class="xbtn" data-mdel="' + r.id + '" aria-label="Borrar">✕</button></div>').join('') : '<p class="small muted">Aún no hay informes mensuales guardados.</p>';
    const sem = await A('inf_listar', { p_tipo: 'semanal' });
    $('#hSinfo').textContent = sem.length + ' guardado(s)';
    $('#hSem').innerHTML = sem.length ? sem.map(r => '<div class="hrow"><span class="av">S' + r.periodo + '<br>' + r.anio + '</span><div class="grow"><b>' + esc(fmtD(r.inicio)) + ' – ' + esc(fmtD(r.fin)) + '</b><small>' + (r.kpis && r.kpis.total ? nf(r.kpis.total) + ' hallazgos del año' : '') + '</small></div><button class="btn btn-line mini" data-sabrir="' + r.id + '">Abrir</button><button class="xbtn" data-sdel="' + r.id + '" aria-label="Borrar">✕</button></div>').join('') : '<p class="small muted">Aún no hay reportes semanales guardados.</p>';
  } catch (e) { toast(e.message, 'err'); }
}
$('#t-historial').addEventListener('click', async e => {
  const t = e.target;
  if (t.dataset.abrir) { const [u, y, m] = t.dataset.abrir.split(':'); MS.anio = +y; MS.mes = +m; $('#mMes').value = m; $('#mAnio').value = y; MS.unidad = u; $$('#mUni button').forEach(x => x.classList.toggle('on', x.dataset.u === u)); reiniciarCalculo(); tab('mensual'); renderSlotsM(); paso(1); toast('Carga los documentos de ' + M.mesCap(+m) + ' para regenerar: los textos y eventos guardados se recuperan solos.'); }
  if (t.dataset.mdel && confirm('¿Borrar este informe mensual guardado? No se puede deshacer.')) { try { await A('inf_mensual_borrar', { p_id: t.dataset.mdel }); historial(); } catch (x) { toast(x.message, 'err'); } }
  if (t.dataset.sdel && confirm('¿Borrar este reporte semanal guardado? No se puede deshacer.')) { try { await A('inf_borrar', { p_id: t.dataset.sdel }); historial(); } catch (x) { toast(x.message, 'err'); } }
  if (t.dataset.sabrir) { try { const r = await A('inf_detalle', { p_id: t.dataset.sabrir }); const f = r.resumen && r.resumen.form; if (f) { for (const a of f.actividades || []) for (const p of a.fotos || []) p.bytes = dataBytes(p.url); SS.form = f; SS.desde = r.inicio; SS.hasta = r.fin; $('#sDesde').value = r.inicio; $('#sHasta').value = r.fin; renderForm(); tab('semanal'); sRefresh(); toast(SS.ce ? 'Reporte recuperado' : 'Reporte recuperado: carga el ConsultaEvento para recalcular la sección 5', 'ok'); } } catch (x) { toast(x.message, 'err'); } }
});

/* ================= Inicio ================= */
drawAcct(); renderCfg(); renderSlotsM(); renderForm(); sRefresh(); tab('semanal');
if (SES) cargarCfgRemota();
})();
