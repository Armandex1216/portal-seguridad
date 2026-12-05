/* HOC · Motor del Informe Semanal de Seguridad. Funciona en navegador y en Node. */
(function(root){
'use strict';
const DEFAULT_CONFIG={
  version:1,
  tipoEvento:'Hallazgo de Acto Condición',
  plazos:{ALTO:1,MEDIO:3,BAJO:30},
  personasArea:[["CARLOS QUITO", "GEOLOGÍA"], ["JENNY URTECHO", "GEOLOGÍA"], ["MARCO FLORES", "GEOLOGÍA"], ["RENE BARRETO", "GEOLOGÍA"], ["ELIEZER ATENCIO", "GEOTECNIA"], ["GIOVANNA MENDOZA", "GESTIÓN HUMANA"], ["DAVID BERMUDEZ", "GESTIÓN HUMANA"], ["SONIA GONZALES", "GESTIÓN HUMANA"], ["VICTOR GUILLEN", "GESTIÓN HUMANA"], ["EVER PAQUI", "GESTIÓN SOCIAL"], ["JHON HUMALLA", "GESTIÓN SOCIAL"], ["JIMMY QUILLA", "GESTIÓN SOCIAL"], ["MARICRUZ BUENDIA", "GESTIÓN SOCIAL"], ["FREDY FARFAN", "GESTIÓN SOCIAL"], ["GERMAN QUISPE", "GESTIÓN SOCIAL"], ["CLEOFE SORIA", "GESTIÓN SOCIAL"], ["JOSE JIMENEZ", "GUM"], ["ELVIS CORDOVA", "INFRAESTRUCTURA"], ["NICOLLE GUTIERREZ", "INFRAESTRUCTURA"], ["GUIDO GOMEZ", "INFRAESTRUCTURA"], ["WENDY GUTIERREZ", "LEGAL"], ["JIM JOVE", "LOGÍSTICA"], ["PAUL VARILLAS", "LOGÍSTICA"], ["WILFREDO CUYO", "LOGÍSTICA"], ["FIDEL AGUILAR", "LOGÍSTICA"], ["GONZALO CONDO", "MANTENIMIENTO"], ["GELVER ROCA", "MANTENIMIENTO"], ["JULIO SAMANIEGO", "MANTENIMIENTO"], ["ALDO ANCASI", "MANTENIMIENTO"], ["ANTHONY ZEA PINTO", "MANTENIMIENTO"], ["YORKA FREUNDT", "MEDIO AMBIENTE"], ["MANUEL QUISPE", "MEDIO AMBIENTE"], ["MERITZA PANUERA", "MEDIO AMBIENTE"], ["VANIA REVILLA", "MEDIO AMBIENTE"], ["JORGE CLAVERIAS", "MINA"], ["EDWIN QUISPE", "PLANEAMIENTO"], ["ABEL MARCELO", "PLANEAMIENTO"], ["JUAN PINTO", "PLANTA"], ["WILDER BEDOYA", "PLANTA"], ["JUNIOR ACUÑA", "PROYECTOS"], ["DIEGO LUNA", "PROYECTOS"], ["PERCY ESPILCO", "PROYECTOS"], ["JHONNY CHACON", "PROYECTOS"], ["JEAN NUÑEZ", "PROYECTOS"], ["VICTOR QUIROZ", "PROYECTOS"], ["HUGO LEIVA", "PROYECTOS"], ["SERGIO LAVARELLO", "PROYECTOS"], ["RENZO PUERTAS", "PROYECTOS"], ["SORAIDA PEVE", "SALUD E HIGIENE"], ["MARIA ENRIQUEZ", "SALUD E HIGIENE"], ["JUAN RUIZ", "SALUD E HIGIENE"], ["JESSICA CHAMA", "SALUD E HIGIENE"], ["JONEL SAAVEDRA", "SALUD E HIGIENE"], ["JOSE POSTIGO", "SEGURIDAD CIVIL"], ["LUIS BENEGAS", "SEGURIDAD CIVIL"], ["SANTOS GONZALES", "SEGURIDAD CIVIL"], ["CARLOS BUSTAMANTE", "SEGURIDAD INDUSTRIAL"], ["JAROL RUIZ", "SEGURIDAD INDUSTRIAL"], ["MYDORI ATENCIO", "SEGURIDAD INDUSTRIAL"], ["MARCO CUADROS", "SEGURIDAD INDUSTRIAL"], ["JOSE ARANGO", "SEGURIDAD INDUSTRIAL"], ["MIKEMALHONE RUIZ", "SEGURIDAD INDUSTRIAL"], ["JOSE FLORES", "TECNOLOGÍA"], ["CHRISTIAN CALSINO", "TECNOLOGÍA"]],
  empresaAlias:{'EPICA':'ÉPICA','GESTION DE SERVICIOS AMBIENTALES S.A.C.':'GESTIÓN DE SERVICIOS AMBIENTALES S.A.C.'},
  areaAlias:{'PALNEAMIENTO':'PLANEAMIENTO'}
};
const SIN_AREA='SIN ÁREA ASIGNADA', LEVELS=['ALTO','MEDIO','BAJO','SIN NIVEL'];
const clean=s=>String(s==null?'':s).replace(/\s+/g,' ').trim();
const up=s=>clean(s).toUpperCase();
const key=s=>up(s).normalize('NFD').replace(/[̀-ͯ]/g,'');
const pad=n=>String(n).padStart(2,'0');
const fmtD=d=>pad(d.getUTCDate())+'/'+pad(d.getUTCMonth()+1)+'/'+d.getUTCFullYear();
function parseD(v){
  if(v==null||v==='')return null;
  if(typeof v==='number'){return new Date(Math.round((v-25569)*864e5));}
  if(v instanceof Date)return new Date(Date.UTC(v.getFullYear(),v.getMonth(),v.getDate()));
  const m=String(v).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m?new Date(Date.UTC(+m[3],+m[2]-1,+m[1])):null;
}
const dstr=v=>{const d=parseD(v);return d?fmtD(d):clean(v);};
const coll=new Intl.Collator('es',{sensitivity:'base'});

/* ---------- Lectura de archivos Safety HOC ---------- */
function readTable(XLSX,buf){
  const wb=XLSX.read(buf,{type:'array'});
  const ws=wb.Sheets[wb.SheetNames[0]];
  const aoa=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:''});
  let h=aoa.findIndex(r=>r.some(c=>key(c)==='CODIGO'));
  if(h<0)throw new Error('No se encontró la columna CÓDIGO');
  const head=aoa[h].map(clean);
  const rows=aoa.slice(h+1).filter(r=>clean(r[head.findIndex(x=>key(x)==='CODIGO')])).map(r=>{const o={};head.forEach((k,i)=>{if(k)o[k]=r[i];});return o;});
  return {head,rows,sheet:wb.SheetNames[0]};
}
function detectType(head){
  const H=new Set(head.map(key));
  if(H.has('TIPO DE EVENTO')&&H.has('NIVEL DEL RIESGO'))return 'CE';
  if(H.has('ESTADO IGE')||H.has('INSPECCIONADO POR'))return 'IGE';
  if(H.has('ES BIEN HECHO')||H.has('TIPO DE OTO'))return 'OTO';
  if(H.has('REQUIERE MODIFICACIONES')||(H.has('OBSERVADO POR')&&H.has('TURNO OBSERVADO')))return 'OPT';
  return null;
}
const g=(o,k)=>{if(k in o)return o[k];const kk=key(k);for(const x in o)if(key(x)===kk)return o[x];return '';};

/* ---------- Normalización ---------- */
function makeNorm(cfg){
  const areaCanon={};
  cfg.personasArea.forEach(([,a])=>{areaCanon[key(a)]=up(a);});
  const normArea=a=>{let k=key(a);for(const x in cfg.areaAlias)if(key(x)===k)return up(cfg.areaAlias[x]);return areaCanon[k]||up(a);};
  const pmap={};cfg.personasArea.forEach(([n,a])=>{pmap[key(n)]=normArea(a);});
  const empCanon={};Object.values(cfg.empresaAlias).forEach(v=>{empCanon[key(v)]=up(v);});
  const normEmp=e=>{const k=key(e);for(const x in cfg.empresaAlias)if(key(x)===k)return up(cfg.empresaAlias[x]);return empCanon[k]||up(e);};
  function person(rep,tipoUsuario){
    const r=up(rep),i=r.indexOf(' - ');
    let tipo=key(tipoUsuario);
    tipo=tipo?(tipo.startsWith('CONTRA')?'CONTRATISTA':'COMPAÑÍA'):(i>0?'CONTRATISTA':'COMPAÑÍA');
    if(tipo==='CONTRATISTA'&&i>0)return {tipo,persona:r.slice(0,i).trim(),empresa:normEmp(r.slice(i+3))};
    if(tipo==='CONTRATISTA')return {tipo,persona:r,empresa:'SIN EMPRESA'};
    return {tipo,persona:i>0?r.slice(0,i).trim():r,empresa:null};
  }
  return {person,normArea,areaOf:n=>pmap[key(n)]||null,normEmp};
}

/* ---------- Modelo del informe ---------- */
function weekOf(d){const day=(d.getUTCDay()+6)%7;const s=new Date(d.getTime()-day*864e5);return {start:s,end:new Date(s.getTime()+6*864e5)};}
function isoWeek(d){const t=new Date(d.getTime());t.setUTCDate(t.getUTCDate()+3-((t.getUTCDay()+6)%7));const y=new Date(Date.UTC(t.getUTCFullYear(),0,4));return 1+Math.round(((t-y)/864e5-3+((y.getUTCDay()+6)%7))/7);}

function buildModel(inputs,cfg,opts){
  cfg=cfg||DEFAULT_CONFIG;opts=opts||{};
  const N=makeNorm(cfg),warn=[];
  const ce=inputs.CE;if(!ce)throw new Error('Falta el archivo ConsultaEvento');
  const tipoEv=key(cfg.tipoEvento);
  const allDates=ce.rows.map(r=>parseD(g(r,'FECHA DEL REPORTE'))).filter(Boolean);
  const excluded=ce.rows.filter(r=>key(g(r,'TIPO DE EVENTO'))!==tipoEv).length;
  let data=ce.rows.filter(r=>key(g(r,'TIPO DE EVENTO'))===tipoEv).map((r,i)=>{
    const rep=up(g(r,'REPORTADO POR')),p=N.person(rep,g(r,'TIPO USUARIO'));
    const area=p.tipo==='COMPAÑÍA'?(N.areaOf(rep)||SIN_AREA):null;
    const niv=up(g(r,'NIVEL DEL RIESGO'))||'SIN NIVEL';
    const d=parseD(g(r,'FECHA DEL REPORTE'));
    let dias=g(r,'DIAS');dias=dias===''?0:Math.round(+dias)||0;
    return {i,codigo:clean(g(r,'CÓDIGO')),rep,tipo:p.tipo,persona:p.persona,empresa:p.empresa,area,
      unidad:clean(g(r,'UNIDAD/DEPENDENCIA')),fecha:d?fmtD(d):clean(g(r,'FECHA DEL REPORTE')),date:d,
      tipoEvento:clean(g(r,'TIPO DE EVENTO')),estado:up(g(r,'ESTADO')),nivel:LEVELS.includes(niv)?niv:niv,dias};
  });
  const dmin=new Date(Math.min(...allDates)),dmax=new Date(Math.max(...allDates));
  const corte=opts.corte?parseD(opts.corte):dmax;
  const ini=opts.inicio?parseD(opts.inicio):dmin;
  const meta={fuente:opts.fuenteCE||'ConsultaEvento',n:data.length,inicio:fmtD(ini),fin:fmtD(corte),excluded,generado:fmtD(new Date(Date.now()))};

  const count=(arr,f)=>{const m=new Map();arr.forEach(x=>{const k=f(x);m.set(k,(m.get(k)||0)+1);});return m;};
  const comp=data.filter(d=>d.tipo==='COMPAÑÍA'),cont=data.filter(d=>d.tipo==='CONTRATISTA');
  // Personas compañía
  const pc=[...count(comp,d=>d.rep)].map(([n,c])=>({nombre:n,area:N.areaOf(n)||SIN_AREA,n:c}));
  const areaTot=count(comp,d=>d.area);
  pc.sort((a,b)=>coll.compare(a.area,b.area)||b.n-a.n||coll.compare(a.nombre,b.nombre));
  const sinArea=pc.filter(p=>p.area===SIN_AREA).map(p=>p.nombre);
  if(sinArea.length)warn.push({tipo:'sinArea',nombres:sinArea});
  const areas=[...new Set(pc.map(p=>p.area))].map(a=>({area:a,personas:pc.filter(p=>p.area===a).length,n:areaTot.get(a)||0}))
    .sort((a,b)=>(a.area===SIN_AREA)-(b.area===SIN_AREA)||b.n-a.n||a.personas-b.personas||coll.compare(a.area,b.area));
  // Contratistas
  const empTot=count(cont,d=>d.empresa);
  const empresas=[...empTot].map(([e,n])=>({empresa:e,n})).sort((a,b)=>b.n-a.n||coll.compare(a.empresa,b.empresa));
  const ord=new Map(empresas.map((e,i)=>[e.empresa,i]));
  const pk=[...count(cont,d=>d.persona+'\u0001'+d.empresa)].map(([k,n])=>{const [p,e]=k.split('\u0001');return {persona:p,empresa:e,n};})
    .sort((a,b)=>ord.get(a.empresa)-ord.get(b.empresa)||b.n-a.n||(a.persona<b.persona?-1:a.persona>b.persona?1:0));
  empresas.forEach(e=>{e.personas=pk.filter(p=>p.empresa===e.empresa).length;});
  // nombres parecidos dentro de una empresa
  const similares=[];
  const lev=(a,b)=>{const m=a.length,n=b.length;const d=Array.from({length:m+1},(_,i)=>[i]);for(let j=1;j<=n;j++)d[0][j]=j;for(let i=1;i<=m;i++)for(let j=1;j<=n;j++)d[i][j]=Math.min(d[i-1][j]+1,d[i][j-1]+1,d[i-1][j-1]+(a[i-1]===b[j-1]?0:1));return d[m][n];};
  for(let i=0;i<pk.length;i++)for(let j=i+1;j<pk.length;j++)if(pk[i].empresa===pk[j].empresa&&lev(key(pk[i].persona),key(pk[j].persona))<=1)similares.push([pk[i].persona,pk[j].persona]);
  // Abiertos
  const plazo=l=>l in cfg.plazos?+cfg.plazos[l]:null;
  const abiertos=data.filter(d=>d.estado==='ABIERTO');
  const lvl=l=>{const i=LEVELS.indexOf(l);return i<0?2.5:i;};
  const det=abiertos.slice().sort((a,b)=>lvl(a.nivel)-lvl(b.nivel)||b.dias-a.dias||a.i-b.i);
  const niveles=LEVELS.map(l=>{const ab=abiertos.filter(d=>d.nivel===l),p=plazo(l);
    return {nivel:l,plazo:p,comp:ab.filter(d=>d.tipo==='COMPAÑÍA').length,cont:ab.filter(d=>d.tipo==='CONTRATISTA').length,total:ab.length,fuera:p==null?null:ab.filter(d=>d.dias>p).length};});
  // Semana
  const wk=weekOf(corte),pw={start:new Date(wk.start-7*864e5),end:new Date(wk.end-7*864e5)};
  const inW=(d,w)=>d&&d>=w.start&&d<=w.end;
  const semana={num:isoWeek(corte),inicio:fmtD(wk.start),fin:fmtD(wk.end),ant:{inicio:fmtD(pw.start),fin:fmtD(pw.end)},w:wk,pw};
  // Herramientas
  const unidades=new Set(data.map(d=>d.unidad));
  const tools={};
  const TDEF={IGE:{fecha:'FECHA INSPECCIÓN',por:'INSPECCIONADO POR',area:'ÁREA INSPECCIONADA',estado:'ESTADO IGE'},
    OPT:{fecha:'FECHA OBSERVACIÓN',por:'OBSERVADO POR',area:'ÁREA OBSERVADA',estado:'ESTADO'},
    OTO:{fecha:'FECHA OBSERVACIÓN',por:'OBSERVADO POR',area:'ÁREA OBSERVADA',estado:null}};
  const normEstado=e=>{const k=key(e);if(!k)return '';if(/^(ABIERT|ABERT)/.test(k))return 'ABIERTO';if(/^(CERRAD|FECHAD)/.test(k))return 'CERRADO';return k;};
  for(const t of ['IGE','OPT','OTO']){
    const src=inputs[t];if(!src)continue;const D=TDEF[t];
    const all=src.rows.map(r=>{const rep=up(g(r,D.por)),p=N.person(rep,g(r,'TIPO USUARIO'));const d=parseD(g(r,D.fecha));
      return {codigo:clean(g(r,'CÓDIGO')),unidad:clean(g(r,'UNIDAD/DEPENDENCIA')),area:up(g(r,D.area)),fecha:d?fmtD(d):'',date:d,rep,tipo:p.tipo,persona:p.persona,
        empresa:p.empresa,areaPersona:p.tipo==='COMPAÑÍA'?(N.areaOf(rep)||SIN_AREA):p.empresa,estado:D.estado?normEstado(g(r,D.estado)):'',
        tarea:clean(g(r,'TAREA OBSERVADA')||g(r,'INSPECCIÓN SOBRE')),bien:t==='OTO'?up(g(r,'ES BIEN HECHO')):'',sector:clean(g(r,'SECTOR')||g(r,'SECTOR/ZONA'))};});
    const rows=all.filter(x=>unidades.has(x.unidad));
    const ds=all.map(x=>x.date).filter(Boolean);
    tools[t]={rows,total:all.length,fuera:all.length-rows.length,otrasUnidades:[...new Set(all.filter(x=>!unidades.has(x.unidad)).map(x=>x.unidad))],
      inicio:ds.length?fmtD(new Date(Math.min(...ds))):'',fin:ds.length?fmtD(new Date(Math.max(...ds))):'',fuente:opts['fuente'+t]||t};
  }
  const kpi=w=>{const h=data.filter(d=>inW(d.date,w));const o={hall:h.length,comp:h.filter(d=>d.tipo==='COMPAÑÍA').length,cont:h.filter(d=>d.tipo==='CONTRATISTA').length,
      alto:h.filter(d=>d.nivel==='ALTO').length,medio:h.filter(d=>d.nivel==='MEDIO').length,bajo:h.filter(d=>d.nivel==='BAJO').length,abiertos:h.filter(d=>d.estado==='ABIERTO').length};
    for(const t of ['IGE','OPT','OTO'])o[t]=tools[t]?tools[t].rows.filter(x=>inW(x.date,w)).length:null;
    const ob=tools.OTO?tools.OTO.rows.filter(x=>inW(x.date,w)&&x.bien):[];o.otoBien=ob.length?ob.filter(x=>x.bien==='SI').length/ob.length:null;return o;};
  semana.act=kpi(wk);semana.prev=kpi(pw);
  const hw=data.filter(d=>inW(d.date,wk));
  semana.top=[...count(hw,d=>d.rep)].map(([r,n])=>{const x=hw.find(d=>d.rep===r);return {rep:r,tipo:x.tipo,grupo:x.tipo==='COMPAÑÍA'?x.area:x.empresa,n};}).sort((a,b)=>b.n-a.n||coll.compare(a.rep,b.rep)).slice(0,10);
  semana.unidades=[...count(hw,d=>d.unidad)].map(([u,n])=>({u,n})).sort((a,b)=>b.n-a.n);
  semana.matriz=LEVELS.map(l=>({nivel:l,comp:hw.filter(d=>d.nivel===l&&d.tipo==='COMPAÑÍA').length,cont:hw.filter(d=>d.nivel===l&&d.tipo==='CONTRATISTA').length}));
  // Matriz de herramientas por persona
  const pers=new Map();
  const addP=(x,col)=>{const k=x.tipo+'|'+x.persona+'|'+(x.empresa||'');if(!pers.has(k))pers.set(k,{persona:x.persona,tipo:x.tipo,grupo:x.tipo==='COMPAÑÍA'?(N.areaOf(x.rep)||SIN_AREA):x.empresa,IGE:0,OPT:0,OTO:0,H:0});pers.get(k)[col]++;};
  for(const t of ['IGE','OPT','OTO'])if(tools[t])tools[t].rows.forEach(x=>addP(x,t));
  const tr=Object.values(tools).flatMap(t=>[t.inicio,t.fin]).filter(Boolean).map(parseD);
  const hr={start:tr.length?new Date(Math.min(...tr)):wk.start,end:tr.length?new Date(Math.max(...tr)):wk.end};
  data.filter(d=>inW(d.date,hr)).forEach(d=>addP(d,'H'));
  const herr=[...pers.values()].map(p=>({...p,total:p.IGE+p.OPT+p.OTO+p.H})).sort((a,b)=>coll.compare(a.tipo,b.tipo)||(b.IGE+b.OPT+b.OTO)-(a.IGE+a.OPT+a.OTO)||b.total-a.total||coll.compare(a.persona,b.persona));
  return {meta,data,pc,areas,empresas,pk,similares,niveles,det,abiertosTot:abiertos.length,cerrados:data.filter(d=>d.estado==='CERRADO').length,semana,tools,herr,herrRango:{inicio:fmtD(hr.start),fin:fmtD(hr.end)},warn,sinArea,cfg};
}

/* ---------- Escritor XLSX (XML propio: estilos, fórmulas con valor, filtros, formato condicional, gráficos) ---------- */
const esc=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g,'');
const colL=n=>{let s='';n++;while(n){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=(n-m-1)/26;}return s;};
const ref=(c,r)=>colL(c)+r;
const decode=a=>{const m=a.match(/^([A-Z]+)(\d+)$/);let c=0;for(const ch of m[1])c=c*26+ch.charCodeAt(0)-64;return [c-1,+m[2]];};
class Styles{
  constructor(){this.fonts=['<font><name val="Calibri"/><family val="2"/><color theme="1"/><sz val="11"/><scheme val="minor"/></font>'];this.fills=['<fill><patternFill/></fill>','<fill><patternFill patternType="gray125"/></fill>'];
    this.borders=['<border><left/><right/><top/><bottom/><diagonal/></border>'];this.numFmts=[];this.xfs=['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];this.map=new Map();}
  idx(arr,x){let i=arr.indexOf(x);if(i<0){arr.push(x);i=arr.length-1;}return i;}
  get(sp){if(!sp)return 0;const k=JSON.stringify(sp);if(this.map.has(k))return this.map.get(k);
    const f=sp.font||{};const font='<font><name val="Arial"/>'+(f.b?'<b val="1"/>':'')+(f.i?'<i val="1"/>':'')+(f.color?'<color rgb="00'+f.color+'"/>':'')+(f.sz?'<sz val="'+f.sz+'"/>':'<sz val="10"/>')+'</font>';
    const fi=this.idx(this.fonts,font);
    const fl=sp.fill?this.idx(this.fills,'<fill><patternFill patternType="solid"><fgColor rgb="00'+sp.fill+'"/><bgColor rgb="00'+sp.fill+'"/></patternFill></fill>'):0;
    const bd=sp.border?this.idx(this.borders,'<border><left style="thin"><color rgb="00BFBFBF"/></left><right style="thin"><color rgb="00BFBFBF"/></right><top style="thin"><color rgb="00BFBFBF"/></top><bottom style="thin"><color rgb="00BFBFBF"/></bottom><diagonal/></border>'):0;
    let nf=0;if(sp.num){const built={'0':1,'0.00':2,'#,##0':3,'0%':9,'0.00%':10};if(sp.num in built)nf=built[sp.num];else{let j=this.numFmts.indexOf(sp.num);if(j<0){this.numFmts.push(sp.num);j=this.numFmts.length-1;}nf=164+j;}}
    const al=(sp.h||sp.wrap||sp.v||sp.ind)?'<alignment'+(sp.ind?' horizontal="left" indent="'+sp.ind+'"':'')+(sp.h?' horizontal="'+sp.h+'"':'')+(sp.v?' vertical="'+sp.v+'"':' vertical="center"')+(sp.wrap?' wrapText="1"':'')+'/>':'';
    this.xfs.push('<xf numFmtId="'+nf+'" fontId="'+fi+'" fillId="'+fl+'" borderId="'+bd+'" xfId="0"'+(nf?' applyNumberFormat="1"':'')+' applyFont="1"'+(fl?' applyFill="1"':'')+(bd?' applyBorder="1"':'')+(al?' applyAlignment="1">'+al+'</xf>':'/>'));
    const id=this.xfs.length-1;this.map.set(k,id);return id;}
  xml(dxfs){return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+
    (this.numFmts.length?'<numFmts count="'+this.numFmts.length+'">'+this.numFmts.map((f,i)=>'<numFmt numFmtId="'+(164+i)+'" formatCode="'+esc(f)+'"/>').join('')+'</numFmts>':'')+
    '<fonts count="'+this.fonts.length+'">'+this.fonts.join('')+'</fonts><fills count="'+this.fills.length+'">'+this.fills.join('')+'</fills><borders count="'+this.borders.length+'">'+this.borders.join('')+'</borders>'+
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="'+this.xfs.length+'">'+this.xfs.join('')+'</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'+
    '<dxfs count="'+dxfs.length+'">'+dxfs.map(d=>'<dxf><font>'+(d.b?'<b val="1"/>':'')+'<color rgb="00'+d.color+'"/></font><fill><patternFill patternType="solid"><bgColor rgb="00'+d.fill+'"/></patternFill></fill></dxf>').join('')+'</dxfs></styleSheet>';}
}
class Sheet{
  constructor(name,tab){this.name=name;this.tab=tab;this.rows=new Map();this.cols=[];this.charts=[];this.cf=[];this.merges=[];this.heights={};}
  set(a,v,st,f){const [c,r]=decode(a);if(!this.rows.has(r))this.rows.set(r,new Map());this.rows.get(r).set(c,{v,st,f});return this;}
  row(r,c0,vals,st){vals.forEach((v,i)=>{if(v&&typeof v==='object'&&!Array.isArray(v))this.set(ref(c0+i,r),v.v,v.st||st,v.f);else this.set(ref(c0+i,r),v,st);});}
}
function sheetXml(sh,S){
  let maxR=1,maxC=0;for(const [r,m] of sh.rows){maxR=Math.max(maxR,r);for(const c of m.keys())maxC=Math.max(maxC,c);}
  let x='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">';
  x+='<sheetPr>'+(sh.tab?'<tabColor rgb="00'+sh.tab+'"/>':'')+'</sheetPr><dimension ref="A1:'+ref(maxC,maxR)+'"/><sheetViews><sheetView workbookViewId="0"'+(sh.grid===false?' showGridLines="0"':'')+'>';
  if(sh.freeze){const [c,r]=decode(sh.freeze);x+='<pane'+(c?' xSplit="'+c+'"':'')+(r>1?' ySplit="'+(r-1)+'"':'')+' topLeftCell="'+sh.freeze+'" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="'+sh.freeze+'" sqref="'+sh.freeze+'"/>';}
  x+='</sheetView></sheetViews><sheetFormatPr baseColWidth="8" defaultRowHeight="15"/>';
  if(sh.cols.length)x+='<cols>'+sh.cols.map((w,i)=>w?'<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+w+'" customWidth="1"/>':'').join('')+'</cols>';
  x+='<sheetData>';
  for(const r of [...sh.rows.keys()].sort((a,b)=>a-b)){const m=sh.rows.get(r);x+='<row r="'+r+'"'+(sh.heights[r]?' ht="'+sh.heights[r]+'" customHeight="1"':'')+'>';
    for(const c of [...m.keys()].sort((a,b)=>a-b)){const {v,st,f}=m.get(c);const s=S.get(st);const a=ref(c,r);
      if(f!=null){const fv=v==null?'':(typeof v==='number'?'<v>'+(isFinite(v)?v:0)+'</v>':'<v>'+esc(v)+'</v>');x+='<c r="'+a+'" s="'+s+'"'+(typeof v==='string'?' t="str"':'')+'><f>'+esc(f)+'</f>'+fv+'</c>';}
      else if(v==null||v==='')x+='<c r="'+a+'" s="'+s+'"/>';
      else if(typeof v==='number')x+='<c r="'+a+'" s="'+s+'"><v>'+v+'</v></c>';
      else x+='<c r="'+a+'" s="'+s+'" t="inlineStr"><is><t xml:space="preserve">'+esc(v)+'</t></is></c>';}
    x+='</row>';}
  x+='</sheetData>';
  if(sh.autoFilter)x+='<autoFilter ref="'+sh.autoFilter+'"/>';
  if(sh.merges.length)x+='<mergeCells count="'+sh.merges.length+'">'+sh.merges.map(m=>'<mergeCell ref="'+m+'"/>').join('')+'</mergeCells>';
  let pr=1;sh.cf.forEach(c=>{x+='<conditionalFormatting sqref="'+c.sqref+'">'+c.rules.map(r=>'<cfRule type="cellIs" dxfId="'+r.dxf+'" priority="'+(pr++)+'" operator="equal"><formula>"'+esc(r.text)+'"</formula></cfRule>').join('')+'</conditionalFormatting>';});
  x+='<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/>';
  if(sh.charts.length)x+='<drawing r:id="rId1"/>';
  return x+'</worksheet>';
}
const A='xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
function chartXml(ch){
  const title='<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1200" b="1"><a:solidFill><a:srgbClr val="1F4E78"/></a:solidFill></a:defRPr></a:pPr><a:r><a:rPr lang="es-PE" sz="1200" b="1"><a:solidFill><a:srgbClr val="1F4E78"/></a:solidFill></a:rPr><a:t>'+esc(ch.title)+'</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>';
  const ser='<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>'+esc(ch.tx)+'</c:f></c:strRef></c:tx>'+
    (ch.type==='pie'?ch.colors.map((c,i)=>'<c:dPt><c:idx val="'+i+'"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="'+c+'"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>').join('')
      :'<c:spPr><a:solidFill><a:srgbClr val="'+ch.color+'"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>')+
    '<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900" b="1"'+(ch.type==='pie'?'><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:defRPr>':'/>')+'</a:pPr><a:endParaRPr lang="es-PE"/></a:p></c:txPr>'+
    (ch.type==='pie'?'<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/><c:showLeaderLines val="0"/>':'<c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>')+'</c:dLbls>'+
    '<c:cat><c:strRef><c:f>'+esc(ch.cat)+'</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'+esc(ch.val)+'</c:f></c:numRef></c:val></c:ser>';
  let plot;
  if(ch.type==='pie')plot='<c:pieChart><c:varyColors val="1"/>'+ser+'<c:firstSliceAng val="0"/></c:pieChart>';
  else plot='<c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/><c:varyColors val="0"/>'+ser+'<c:gapWidth val="60"/><c:axId val="10"/><c:axId val="100"/></c:barChart>'+
    '<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="maxMin"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="800"/></a:pPr><a:endParaRPr lang="es-PE"/></a:p></c:txPr><c:crossAx val="100"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'+
    '<c:valAx><c:axId val="100"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="t"/><c:majorGridlines><c:spPr><a:ln><a:solidFill><a:srgbClr val="E7E6E6"/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode="#,##0" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="800"/></a:pPr><a:endParaRPr lang="es-PE"/></a:p></c:txPr><c:crossAx val="10"/><c:crosses val="max"/><c:crossBetween val="between"/></c:valAx>';
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '+A+' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart>'+title+'<c:plotArea><c:layout/>'+plot+'</c:plotArea>'+
    (ch.type==='pie'?'<c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>':'')+'<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:chartSpace>';
}
async function writeWorkbook(JSZip,sheets,dxfs){
  const S=new Styles(),z=new JSZip();let chartN=0,drawN=0;
  const ct=['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>',
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'];
  sheets.forEach((sh,i)=>{
    z.file('xl/worksheets/sheet'+(i+1)+'.xml',sheetXml(sh,S));
    ct.push('<Override PartName="/xl/worksheets/sheet'+(i+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
    if(sh.charts.length){drawN++;
      z.file('xl/worksheets/_rels/sheet'+(i+1)+'.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing'+drawN+'.xml"/></Relationships>');
      let dr='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '+A+'>',rels='';
      sh.charts.forEach((ch,j)=>{chartN++;
        z.file('xl/charts/chart'+chartN+'.xml',chartXml(ch));
        ct.push('<Override PartName="/xl/charts/chart'+chartN+'.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>');
        rels+='<Relationship Id="rId'+(j+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart'+chartN+'.xml"/>';
        dr+='<xdr:oneCellAnchor><xdr:from><xdr:col>'+ch.col+'</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>'+ch.row+'</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="'+ch.cx+'" cy="'+ch.cy+'"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="'+(j+2)+'" name="Gráfico '+(j+1)+'"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId'+(j+1)+'"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>';});
      z.file('xl/drawings/drawing'+drawN+'.xml',dr+'</xdr:wsDr>');
      z.file('xl/drawings/_rels/drawing'+drawN+'.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+rels+'</Relationships>');
      ct.push('<Override PartName="/xl/drawings/drawing'+drawN+'.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>');}
  });
  const dn=sheets.map((sh,i)=>sh.autoFilter?'<definedName name="_xlnm._FilterDatabase" localSheetId="'+i+'" hidden="1">\''+esc(sh.name)+'\'!'+sh.autoFilter.replace(/([A-Z]+)(\d+)/g,'$$$1$$$2')+'</definedName>':'').join('');
  z.file('xl/workbook.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr/><bookViews><workbookView activeTab="0"/></bookViews><sheets>'+
    sheets.map((sh,i)=>'<sheet name="'+esc(sh.name)+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join('')+'</sheets>'+(dn?'<definedNames>'+dn+'</definedNames>':'')+'<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>');
  z.file('xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+sheets.map((s,i)=>'<Relationship Id="rId'+(i+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet'+(i+1)+'.xml"/>').join('')+'<Relationship Id="rId'+(sheets.length+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  z.file('xl/styles.xml',S.xml(dxfs));
  z.file('_rels/.rels','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>');
  const now=new Date().toISOString().replace(/\.\d+Z$/,'Z');
  z.file('docProps/core.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Resumen Reportes Consolidado</dc:title><dc:creator>Sistema de Informes HOC</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">'+now+'</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">'+now+'</dcterms:modified></cp:coreProperties>');
  z.file('docProps/app.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application></Properties>');
  z.file('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'+ct.join('')+'</Types>');
  return z.generateAsync({type:'uint8array',compression:'DEFLATE'});
}

/* ---------- Hojas del informe (estructura idéntica al v21 + hojas semanales) ---------- */
const ST={T:{font:{b:1,sz:14,color:'1F4E78'}},SUB:{font:{i:1,sz:9,color:'595959'}},SEC:{font:{b:1,sz:11,color:'1F4E78'}},
  H:{font:{b:1,color:'FFFFFF'},fill:'1F4E78',h:'center',wrap:1,border:1},TD:{border:1},TDI:{border:1,num:'#,##0'},TD0:{border:1,num:'0'},TDP:{border:1,num:'0.0%'},
  TDC:{border:1,h:'center'},TDN:{border:1,ind:2},TDB:{border:1,font:{b:1}},TOT:{font:{b:1},fill:'DDEBF7',border:1},TOTI:{font:{b:1},fill:'DDEBF7',border:1,num:'#,##0'},
  TOT0:{font:{b:1},fill:'DDEBF7',border:1,num:'0'},TOTP:{font:{b:1},fill:'DDEBF7',border:1,num:'0.0%'},
  PLZ:{font:{color:'0000FF'},border:1,num:'0',h:'center'},FPI:{fill:'FCE4E4',border:1,num:'#,##0',h:'center'},FPP:{fill:'FCE4E4',border:1,num:'0.0%',h:'center'},
  DH:{font:{b:1,color:'FFFFFF'},fill:'1F4E78',h:'center',wrap:1,border:1},D:null,
  BIG:{font:{b:1,sz:20,color:'1F4E78'},border:1,h:'center',num:'#,##0'},VAR:{border:1,h:'center',num:'+0;-0;0'},BAND:{font:{b:1,sz:16,color:'FFFFFF'},fill:'1F4E78',v:'center'},BAND2:{font:{sz:10,color:'FFFFFF'},fill:'1F4E78',v:'center'}};
const LVF={'ALTO':'F8CBAD','MEDIO':'FFE699','BAJO':'C6EFCE','SIN NIVEL':'EDEDED'};
const lv=l=>({border:1,fill:LVF[l]||'EDEDED'});
const fuente=m=>'Fuente: '+m.fuente+', '+m.n.toLocaleString('en-US')+' reportes del '+m.inicio+' al '+m.fin+'.';

function buildSheets(M,opts){
  opts=opts||{};const out=[],cfg=M.cfg,tot=M.data.length;
  const extra=opts.extras!==false;
  // 0. Resumen semanal (portada)
  if(extra)out.push(semanal(M));
  // 1. Compañía vs Contratistas
  {const s=new Sheet('Compañía vs Contratistas');s.cols=[24,14,12];
   const nC=M.data.filter(d=>d.tipo==='COMPAÑÍA').length,nK=tot-nC;
   s.set('A1','REPORTES POR TIPO DE REPORTANTE',ST.T);s.set('A2',fuente(M.meta),ST.SUB);
   s.row(4,0,['TIPO DE REPORTANTE','N° REPORTES','%'],ST.H);
   [['COMPAÑÍA',nC],['CONTRATISTA',nK]].forEach(([t,n],i)=>{const r=5+i;s.set('A'+r,t,ST.TD);s.set('B'+r,n,ST.TDI,"COUNTIF('Data'!$C:$C,A"+r+")");s.set('C'+r,tot?n/tot:0,ST.TDP,'IFERROR(B'+r+'/$B$7,0)');});
   s.set('A7','TOTAL',ST.TOT);s.set('B7',tot,ST.TOTI,'SUM(B5:B6)');s.set('C7',tot?1:0,ST.TOTP,'SUM(C5:C6)');
   s.set('A9','Criterio: nombre con guion y empresa = contratista; solo nombre y apellido = compañía.',ST.SUB);
   s.charts.push({type:'pie',title:'Distribución de reportes',tx:"'Compañía vs Contratistas'!$B$4",cat:"'Compañía vs Contratistas'!$A$5:$A$6",val:"'Compañía vs Contratistas'!$B$5:$B$6",colors:['1F4E78','C55A11'],col:4,row:3,cx:4320000,cy:2880000});
   out.push(s);}
  // 2. Por Área
  {const s=new Sheet('Por Área');s.cols=[26,14,14,14];const A_=M.areas,last=4+A_.length,T=last+1,nComp=A_.reduce((a,x)=>a+x.n,0);
   s.set('A1','REPORTES DE PERSONAL DE COMPAÑÍA POR ÁREA',ST.T);s.set('A2',fuente(M.meta)+' Áreas según Personas_Compania.',ST.SUB);
   s.row(4,0,['ÁREA','N° PERSONAS','N° REPORTES','% DEL TOTAL'],ST.H);
   A_.forEach((a,i)=>{const r=5+i;s.set('A'+r,a.area,ST.TD);s.set('B'+r,a.personas,ST.TD0,"COUNTIF('Personas Compañía'!$B:$B,A"+r+")");s.set('C'+r,a.n,ST.TDI,"COUNTIF('Data'!$F:$F,A"+r+")");s.set('D'+r,nComp?a.n/nComp:0,ST.TDP,'IFERROR(C'+r+'/$C$'+T+',0)');});
   s.set('A'+T,'TOTAL',ST.TOT);s.set('B'+T,M.pc.length,ST.TOT0,'SUM(B5:B'+last+')');s.set('C'+T,nComp,ST.TOTI,'SUM(C5:C'+last+')');s.set('D'+T,nComp?1:0,ST.TOTP,'SUM(D5:D'+last+')');
   s.set('A'+(T+2),'Se unificaron áreas escritas con y sin tilde y se corrigió "PALNEAMIENTO" a "PLANEAMIENTO". No incluye reportes de contratistas.',ST.SUB);
   if(M.sinArea.length)s.set('A'+(T+3),'Personas sin área asignada (asignar en el sistema): '+M.sinArea.join(', ')+'.',ST.SUB);
   s.charts.push({type:'bar',title:'Reportes por Área (Personal de Compañía)',tx:"'Por Área'!$C$4",cat:"'Por Área'!$A$5:$A$"+last,val:"'Por Área'!$C$5:$C$"+last,color:'1F4E78',col:5,row:3,cx:6480000,cy:Math.max(2880000,A_.length*240000)});
   out.push(s);}
  // 3. Por Empresa
  {const s=new Sheet('Por Empresa');s.cols=[42,14,14,14];const E=M.empresas,last=4+E.length,T=last+1,nK=E.reduce((a,x)=>a+x.n,0);
   s.set('A1','REPORTES DE PERSONAL CONTRATISTA POR EMPRESA',ST.T);s.set('A2',fuente(M.meta),ST.SUB);
   s.row(4,0,['EMPRESA CONTRATISTA','N° PERSONAS','N° REPORTES','% DEL TOTAL'],ST.H);
   E.forEach((e,i)=>{const r=5+i;s.set('A'+r,e.empresa,ST.TD);s.set('B'+r,e.personas,ST.TD0,"COUNTIF('Personas Contratistas'!$B:$B,A"+r+")");s.set('C'+r,e.n,ST.TDI,"COUNTIF('Data'!$E:$E,A"+r+")");s.set('D'+r,nK?e.n/nK:0,ST.TDP,'IFERROR(C'+r+'/$C$'+T+',0)');});
   s.set('A'+T,'TOTAL',ST.TOT);s.set('B'+T,M.pk.length,ST.TOT0,'SUM(B5:B'+last+')');s.set('C'+T,nK,ST.TOTI,'SUM(C5:C'+last+')');s.set('D'+T,nK?1:0,ST.TOTP,'SUM(D5:D'+last+')');
   if(M.similares.length)s.set('A'+(T+2),M.similares.map(([a,b])=>'"'+a+'" y "'+b+'"').join('; ')+' figuran por separado tal como aparecen en Safety HOC (posible error de digitación).',ST.SUB);
   s.charts.push({type:'bar',title:'Reportes por Empresa Contratista',tx:"'Por Empresa'!$C$4",cat:"'Por Empresa'!$A$5:$A$"+last,val:"'Por Empresa'!$C$5:$C$"+last,color:'C55A11',col:5,row:3,cx:6480000,cy:Math.max(2160000,E.length*330000)});
   out.push(s);}
  // 4. Abiertos por Riesgo
  {const s=new Sheet('Abiertos por Riesgo');s.cols=[26,16,13,13,18,44,16,40,22,16,28];
   s.set('A1','REPORTES ABIERTOS POR NIVEL DE RIESGO',ST.T);s.set('A2',fuente(M.meta),ST.SUB);
   s.row(4,0,['NIVEL DE RIESGO','PLAZO (DÍAS)','COMPAÑÍA','CONTRATISTA','TOTAL ABIERTOS','% DEL TOTAL','FUERA DE PLAZO','% FUERA DE PLAZO'],ST.H);
   const ab=M.abiertosTot,conN=M.niveles.filter(n=>n.plazo!=null).reduce((a,n)=>a+n.total,0),fueraT=M.niveles.reduce((a,n)=>a+(n.fuera||0),0);
   M.niveles.forEach((n,i)=>{const r=5+i;s.set('A'+r,n.nivel,lv(n.nivel));
     if(n.plazo!=null)s.set('B'+r,n.plazo,ST.PLZ);else s.set('B'+r,'N/A',ST.TDC);
     s.set('C'+r,n.comp,ST.TDI,'COUNTIFS(\'Data\'!$J:$J,"ABIERTO",\'Data\'!$K:$K,A'+r+',\'Data\'!$C:$C,"COMPAÑÍA")');
     s.set('D'+r,n.cont,ST.TDI,'COUNTIFS(\'Data\'!$J:$J,"ABIERTO",\'Data\'!$K:$K,A'+r+',\'Data\'!$C:$C,"CONTRATISTA")');
     s.set('E'+r,n.total,ST.TDI,'C'+r+'+D'+r);s.set('F'+r,ab?n.total/ab:0,ST.TDP,'IFERROR(E'+r+'/$E$9,0)');
     if(n.plazo!=null){s.set('G'+r,n.fuera,ST.FPI,'COUNTIFS(\'Data\'!$J:$J,"ABIERTO",\'Data\'!$K:$K,A'+r+',\'Data\'!$L:$L,">"&B'+r+')');s.set('H'+r,n.total?n.fuera/n.total:0,ST.FPP,'IFERROR(G'+r+'/E'+r+',0)');}
     else{s.set('G'+r,'N/A',ST.FPI);s.set('H'+r,'N/A',ST.FPP);}});
   s.set('A9','TOTAL',ST.TOT);s.set('B9',null,ST.TOT);
   ['C','D','E'].forEach((c,j)=>s.set(c+'9',[M.niveles.reduce((a,n)=>a+n.comp,0),M.niveles.reduce((a,n)=>a+n.cont,0),ab][j],ST.TOTI,'SUM('+c+'5:'+c+'8)'));
   s.set('F9',ab?1:0,ST.TOTP,'SUM(F5:F8)');s.set('G9',fueraT,ST.TOTI,'SUM(G5:G8)');s.set('H9',conN?fueraT/conN:0,ST.TOTP,'IFERROR(G9/SUM(E5:E7),0)');
   const pz=cfg.plazos;s.set('A10','Fuera de plazo = días abierto mayor que el plazo del nivel (Alto: '+pz.ALTO+' día'+(pz.ALTO==1?'':'s')+', Medio: '+pz.MEDIO+' días, Bajo: '+pz.BAJO+' días). Los plazos de la columna B se pueden editar. "Sin nivel" no tiene plazo definido; el % fuera de plazo del total se calcula sobre los reportes con nivel.',ST.SUB);
   s.set('A12','Total de reportes',ST.TDB);s.set('B12',tot,ST.TDI,"COUNTA('Data'!A:A)-1");
   s.set('A13','Reportes cerrados',ST.TDB);s.set('B13',M.cerrados,ST.TDI,'COUNTIF(\'Data\'!$J:$J,"CERRADO")');
   s.set('A14','Reportes abiertos',ST.TDB);s.set('B14',ab,ST.TDI,'COUNTIF(\'Data\'!$J:$J,"ABIERTO")');
   s.set('A15','% abiertos',ST.TDB);s.set('B15',tot?ab/tot:0,ST.TDP,'IFERROR(B14/B12,0)');
   s.set('A18','DETALLE DE REPORTES ABIERTOS (ordenados por nivel de riesgo y antigüedad)',ST.SEC);
   s.row(19,0,['CÓDIGO','NIVEL DE RIESGO','DÍAS ABIERTO','PLAZO (DÍAS)','ESTADO DEL PLAZO','REPORTADO POR','TIPO REPORTANTE','ÁREA / EMPRESA','UNIDAD/DEPENDENCIA','FECHA DEL REPORTE','TIPO DE EVENTO'],ST.H);
   M.det.forEach((d,i)=>{const r=20+i,p=d.nivel in pz?+pz[d.nivel]:null;
     s.set('A'+r,d.codigo,ST.TD);s.set('B'+r,d.nivel,lv(d.nivel));s.set('C'+r,d.dias,ST.TDC);
     s.set('D'+r,p==null?'N/A':p,ST.TDC,'IFERROR(INDEX($B$5:$B$8,MATCH(B'+r+',$A$5:$A$8,0)),"N/A")');
     s.set('E'+r,p==null?'SIN PLAZO':(d.dias>p?'FUERA DE PLAZO':'EN PLAZO'),ST.TDC,'IF(ISNUMBER(D'+r+'),IF(C'+r+'>D'+r+',"FUERA DE PLAZO","EN PLAZO"),"SIN PLAZO")');
     s.set('F'+r,d.rep,ST.TD);s.set('G'+r,d.tipo,ST.TD);
     if(d.tipo==='COMPAÑÍA')s.set('H'+r,d.area,ST.TD,'IFERROR(VLOOKUP(F'+r+',\'Personas Compañía\'!$A:$B,2,FALSE),"SIN ÁREA ASIGNADA")');else s.set('H'+r,d.empresa,ST.TD);
     s.set('I'+r,d.unidad,ST.TD);s.set('J'+r,d.fecha,ST.TD);s.set('K'+r,d.tipoEvento,ST.TD);});
   const lr=Math.max(20,19+M.det.length);s.autoFilter='A19:K'+lr;
   s.cf.push({sqref:'E20:E'+lr,rules:[{text:'FUERA DE PLAZO',dxf:0},{text:'EN PLAZO',dxf:1}]});
   out.push(s);}
  // 5. Personas Compañía
  {const s=new Sheet('Personas Compañía');s.cols=[28,24,14];s.freeze='A2';
   s.row(1,0,['NOMBRE','ÁREA','N° REPORTES'],ST.H);
   M.pc.forEach((p,i)=>{const r=2+i;s.set('A'+r,p.nombre,ST.TD);s.set('B'+r,p.area,ST.TD);s.set('C'+r,p.n,ST.TDI,"COUNTIF('Data'!$B:$B,A"+r+")");});
   s.autoFilter='A1:C'+(1+Math.max(1,M.pc.length));out.push(s);}
  // 6. Personas Contratistas
  {const s=new Sheet('Personas Contratistas');s.cols=[28,42,14];s.freeze='A2';
   s.row(1,0,['PERSONA','EMPRESA CONTRATISTA','N° REPORTES'],ST.H);
   M.pk.forEach((p,i)=>{const r=2+i;s.set('A'+r,p.persona,ST.TD);s.set('B'+r,p.empresa,ST.TD);s.set('C'+r,p.n,ST.TDI,"COUNTIFS('Data'!$D:$D,A"+r+",'Data'!$E:$E,B"+r+")");});
   s.autoFilter='A1:C'+(1+Math.max(1,M.pk.length));out.push(s);}
  // 7. Data
  {const s=new Sheet('Data');s.cols=[24,48,16,24,40,24,22,16,28,12,16,8];s.freeze='A2';
   s.row(1,0,['CÓDIGO','REPORTADO POR','TIPO REPORTANTE','PERSONA','EMPRESA','ÁREA','UNIDAD/DEPENDENCIA','FECHA DEL REPORTE','TIPO DE EVENTO','ESTADO','NIVEL DEL RIESGO','DÍAS'],ST.H);
   M.data.forEach((d,i)=>{const r=2+i;s.row(r,0,[d.codigo,d.rep,d.tipo,d.persona,d.empresa]);
     if(d.tipo==='COMPAÑÍA')s.set('F'+r,d.area,null,'IFERROR(VLOOKUP(B'+r+',\'Personas Compañía\'!$A:$B,2,FALSE),"SIN ÁREA ASIGNADA")');
     s.row(r,6,[d.unidad,d.fecha,d.tipoEvento,d.estado,d.nivel,d.dias]);});
   s.autoFilter='A1:L'+(1+M.data.length);out.push(s);}
  if(extra){out.push(herramientas(M));for(const t of ['IGE','OPT','OTO'])if(M.tools[t])out.push(toolData(M,t));}
  return out;
}
function semanal(M){
  const W=M.semana,s=new Sheet('Resumen Semanal','C55A11');s.cols=[46,16,16,14,16,4,30,16,14];s.grid=false;
  s.heights[1]=30;s.heights[2]=20;
  for(let c=0;c<9;c++){s.set(ref(c,1),c?null:'INFORME SEMANAL DE SEGURIDAD · SEMANA '+W.num,c?ST.BAND:ST.BAND);s.set(ref(c,2),c?null:'Del '+W.inicio+' al '+W.fin+' · Hallazgos de Acto/Condición, IGE, OPT y OTO · Fuente: Safety HOC',ST.BAND2);}
  s.set('A3','Generado el '+M.meta.generado+'. Acumulado del año: '+M.meta.inicio+' al '+M.meta.fin+'.',ST.SUB);
  s.set('A5','INDICADORES DE LA SEMANA',ST.SEC);
  s.row(6,0,['INDICADOR','SEMANA '+W.num,'SEMANA ANTERIOR','VARIACIÓN','ACUMULADO AÑO'],ST.H);
  const a=W.act,p=W.prev,acc={hall:M.data.length,comp:M.data.filter(d=>d.tipo==='COMPAÑÍA').length,cont:M.data.filter(d=>d.tipo==='CONTRATISTA').length,
    alto:M.data.filter(d=>d.nivel==='ALTO').length,medio:M.data.filter(d=>d.nivel==='MEDIO').length,bajo:M.data.filter(d=>d.nivel==='BAJO').length,abiertos:M.abiertosTot};
  const rows=[['Hallazgos reportados','hall'],['Personal de compañía','comp'],['Personal contratista','cont'],['Riesgo alto','alto'],['Riesgo medio','medio'],['Riesgo bajo','bajo'],['Hallazgos de la semana aún abiertos','abiertos'],
    ['Inspecciones (IGE)','IGE'],['Observaciones planeadas (OPT)','OPT'],['Observaciones de trabajo (OTO)','OTO']];
  let r=7;rows.forEach(([lab,k])=>{s.set('A'+r,lab,k==='hall'?ST.TDB:(['comp','cont','alto','medio','bajo'].includes(k)?ST.TDN:ST.TD));const va=a[k],vp=p[k];
    s.set('B'+r,va==null?'—':va,ST.TDI);s.set('C'+r,vp==null?'—':vp,ST.TDI);
    s.set('D'+r,(va==null||vp==null)?'—':va-vp,ST.VAR);s.set('E'+r,k in acc?acc[k]:(M.tools[k]?M.tools[k].rows.length:'—'),ST.TDI);r++;});
  s.set('A'+r,'OTO bien hecho (%)',ST.TD);s.set('B'+r,a.otoBien==null?'—':a.otoBien,ST.TDP);s.set('C'+r,p.otoBien==null?'—':p.otoBien,ST.TDP);s.set('D'+r,'',ST.TD);
  const ob=M.tools.OTO?M.tools.OTO.rows.filter(x=>x.bien):[];s.set('E'+r,ob.length?ob.filter(x=>x.bien==='SI').length/ob.length:'—',ST.TDP);r++;
  s.set('A'+r,'Abiertos fuera de plazo (total vigente)',ST.TDB);const fp=M.niveles.reduce((x,n)=>x+(n.fuera||0),0);s.set('B'+r,'',ST.TD);s.set('C'+r,'',ST.TD);s.set('D'+r,'',ST.TD);s.set('E'+r,fp,ST.FPI);r++;
  s.set('A'+(r),'IGE, OPT y OTO cuentan solo las unidades presentes en ConsultaEvento. Acumulado de herramientas = periodo de cada archivo cargado.',ST.SUB);
  // derecha: matriz de riesgo y unidades
  s.set('G5','HALLAZGOS DE LA SEMANA POR NIVEL',ST.SEC);s.row(6,6,['NIVEL DE RIESGO','COMPAÑÍA','CONTRATISTA'],ST.H);
  W.matriz.forEach((m,i)=>{s.set('G'+(7+i),m.nivel,lv(m.nivel));s.set('H'+(7+i),m.comp,ST.TDI);s.set('I'+(7+i),m.cont,ST.TDI);});
  s.set('G11','TOTAL',ST.TOT);s.set('H11',W.matriz.reduce((x,m)=>x+m.comp,0),ST.TOTI,'SUM(H7:H10)');s.set('I11',W.matriz.reduce((x,m)=>x+m.cont,0),ST.TOTI,'SUM(I7:I10)');
  s.set('G13','HALLAZGOS DE LA SEMANA POR UNIDAD',ST.SEC);s.row(14,6,['UNIDAD','N° REPORTES'],ST.H);
  W.unidades.forEach((u,i)=>{s.set('G'+(15+i),u.u,ST.TD);s.set('H'+(15+i),u.n,ST.TDI);});
  // top reportantes
  r=Math.max(r+3,16+W.unidades.length+2);
  s.set('A'+r,'TOP 10 REPORTANTES DE LA SEMANA',ST.SEC);r++;
  s.row(r,0,['REPORTADO POR','N° REPORTES','TIPO','ÁREA / EMPRESA',''],ST.H);s.merges.push('D'+r+':E'+r);r++;
  if(!W.top.length){s.set('A'+r,'Sin hallazgos registrados en la semana.',ST.SUB);}
  W.top.forEach(t=>{s.set('A'+r,t.rep,ST.TD);s.set('B'+r,t.n,ST.TDI);s.row(r,2,[t.tipo,t.grupo,''],ST.TD);s.merges.push('D'+r+':E'+r);r++;});
  s.charts.push({type:'pie',title:'Hallazgos de la semana: compañía vs contratistas',tx:"'Resumen Semanal'!$B$6",cat:"'Resumen Semanal'!$A$8:$A$9",val:"'Resumen Semanal'!$B$8:$B$9",colors:['1F4E78','C55A11'],col:10,row:4,cx:4320000,cy:2700000});
  return s;
}
function herramientas(M){
  const s=new Sheet('Herramientas de Gestión','2E75B6');s.cols=[34,14,40,10,10,10,14,10];
  s.set('A1','HERRAMIENTAS DE GESTIÓN: IGE, OPT Y OTO',ST.T);
  s.set('A2','Periodo de los archivos: '+M.herrRango.inicio+' al '+M.herrRango.fin+'. Hallazgos = reportes de Acto/Condición en el mismo periodo.',ST.SUB);
  s.row(4,0,['HERRAMIENTA','REGISTROS','PERIODO','ABIERTOS','CERRADOS','% CERRADO','EXCLUIDOS*'],ST.H);
  let r=5;const names={IGE:'Inspección General (IGE)',OPT:'Observación Planeada (OPT)',OTO:'Observación de Trabajo (OTO)'};
  for(const t of ['IGE','OPT','OTO']){const T=M.tools[t];s.set('A'+r,names[t],ST.TD);
    if(!T){s.row(r,1,['No cargado','','','','',''],ST.TD);r++;continue;}
    const ab=T.rows.filter(x=>x.estado==='ABIERTO').length,ce=T.rows.filter(x=>x.estado==='CERRADO').length;
    s.set('B'+r,T.rows.length,ST.TDI);s.set('C'+r,T.inicio+' al '+T.fin,ST.TD);
    if(t==='OTO'){s.set('D'+r,'—',ST.TDC);s.set('E'+r,'—',ST.TDC);s.set('F'+r,'—',ST.TDC);}
    else{s.set('D'+r,ab,ST.TDI);s.set('E'+r,ce,ST.TDI);s.set('F'+r,(ab+ce)?ce/(ab+ce):0,ST.TDP);}
    s.set('G'+r,T.fuera,ST.TDI);r++;}
  const otras=[...new Set(Object.values(M.tools).flatMap(t=>t.otrasUnidades))];
  s.set('A'+r,'* Registros de otras unidades no incluidas en ConsultaEvento'+(otras.length?' ('+otras.join(', ')+')':'')+'.',ST.SUB);r+=2;
  s.set('A'+r,'CUMPLIMIENTO POR PERSONA',ST.SEC);r++;const h0=r;
  s.row(r,0,['PERSONA','TIPO','ÁREA / EMPRESA','IGE','OPT','OTO','HALLAZGOS','TOTAL'],ST.H);r++;
  M.herr.forEach(p=>{s.row(r,0,[p.persona,p.tipo,p.grupo],ST.TD);s.set('D'+r,p.IGE,ST.TDI);s.set('E'+r,p.OPT,ST.TDI);s.set('F'+r,p.OTO,ST.TDI);s.set('G'+r,p.H,ST.TDI);s.set('H'+r,p.total,ST.TOTI,'SUM(D'+r+':G'+r+')');r++;});
  s.autoFilter='A'+h0+':H'+Math.max(h0+1,r-1);
  return s;
}
function toolData(M,t){
  const T=M.tools[t],s=new Sheet('Data '+t);s.freeze='A2';
  const H=['CÓDIGO','UNIDAD/DEPENDENCIA','ÁREA','FECHA','REALIZADO POR','TIPO','PERSONA','ÁREA / EMPRESA',t==='IGE'?'INSPECCIÓN SOBRE':'TAREA OBSERVADA'].concat(t==='OTO'?['ES BIEN HECHO']:['ESTADO']);
  s.cols=[26,20,22,12,44,14,24,34,40,14];s.row(1,0,H,ST.H);
  T.rows.forEach((x,i)=>s.row(2+i,0,[x.codigo,x.unidad,x.area,x.fecha,x.rep,x.tipo,x.persona,x.areaPersona,x.tarea,t==='OTO'?x.bien:x.estado]));
  s.autoFilter='A1:'+colL(H.length-1)+(1+Math.max(1,T.rows.length));return s;
}
const DXFS=[{b:1,color:'9C0006',fill:'FFC7CE'},{color:'006100',fill:'C6EFCE'}];
async function generate(libs,inputs,cfg,opts){
  const M=buildModel(inputs,cfg,opts);const sheets=buildSheets(M,opts);
  const bytes=await writeWorkbook(libs.JSZip,sheets,DXFS);return {model:M,bytes,sheets:sheets.map(s=>s.name)};
}
const api={DEFAULT_CONFIG,readTable,detectType,buildModel,buildSheets,writeWorkbook,generate,parseD,fmtD,key,SIN_AREA};
if(typeof module!=='undefined'&&module.exports)module.exports=api;else root.HOCEngine=api;
})(typeof self!=='undefined'?self:this);
