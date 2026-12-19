/**
 * CIERRE DIARIO V2 — generación de filas preliminares.
 * Disparador opcional de cinco minutos; sin cierre definitivo ni escrituras en PARAMETROS.
 * La fecha de operación y el vendedor identifican una sola fila.
 */
const CDV2_CONFIG = Object.freeze({
  reparto: '1sPVwm2CV2b4CwydTLunN_DKyoHnPLeUtfkgvPgxtPNw',
  opsu: '1pFHTYT57JGyadfGivwATo50wXqNmziJcqaAhHuwqtUU',
  tz: 'America/Merida',
  origenes: ['Cargas Ligeras Prueba', 'Cargas Cerradas'],
  destino: 'CIERRES_REPARTO'
});

function CDV2_previsualizar() {
  return CDV2_ejecutar_(false);
}

function CDV2_generarPreliminares() {
  return CDV2_ejecutar_(true);
}

function CDV2_ejecutar_(escribir) {
  const lock = escribir ? LockService.getScriptLock() : null;
  if (lock && !lock.tryLock(1000)) {
    const resultado = {modo:'ESCRITURA', estado:'OCUPADO', creados:0, motivo:'Otro proceso tiene el bloqueo. Reintentar en una ejecución posterior.'};
    console.log(JSON.stringify(resultado));
    return resultado;
  }
  try {
    const c = CDV2_CONFIG;
    const reparto = SpreadsheetApp.openById(c.reparto);
    const opsu = SpreadsheetApp.openById(c.opsu);
    const hoy = Utilities.formatDate(new Date(), c.tz, 'yyyy-MM-dd');
    const vendedores = CDV2_leer_(reparto, 'PARAMETROS', ['id_vendedor','COD','Ruta','activo']);
    const destino = CDV2_leer_(reparto, c.destino, ['id_cierre','Fecha','Ruta','id_vendedor','Estatus']);
    const fuentes = c.origenes.map(n => CDV2_leer_(opsu, n, ['Folio','Fecha_Operacion','COD','Estatus_OPSU']));
    const plan = CDV2_plan_(hoy, vendedores, destino, fuentes, reparto.getSpreadsheetTimeZone(), opsu.getSpreadsheetTimeZone());
    if (escribir && plan.filas.length) {
      const fecha = Utilities.parseDate(hoy, reparto.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
      const filas = plan.filas.map(item => {
        const row = Array(destino.headers.length).fill('');
        for (const [k,v] of Object.entries(item)) row[destino.idx[k]] = k === 'Fecha' ? fecha : v;
        return row;
      });
      const inicio = destino.sheet.getLastRow() + 1;
      if (inicio + filas.length - 1 > destino.sheet.getMaxRows()) {
        destino.sheet.insertRowsAfter(destino.sheet.getMaxRows(), inicio + filas.length - 1 - destino.sheet.getMaxRows());
      }
      destino.sheet.getRange(inicio, 1, filas.length, destino.headers.length).setValues(filas);
      SpreadsheetApp.flush();
    }
    const resultado = {fecha:hoy, modo:escribir?'ESCRITURA':'SIMULACION', creados:escribir?plan.filas.length:0, candidatos:plan.filas.length, omitidos:plan.omitidos, claves:plan.filas.map(f=>f.id_cierre)};
    console.log(JSON.stringify(resultado));
    return resultado;
  } finally {
    if (lock) lock.releaseLock();
  }
}

function CDV2_leer_(ss, nombre, requeridos) {
  const sheet = ss.getSheetByName(nombre);
  if (!sheet) throw Error('No existe la hoja '+nombre);
  const values = sheet.getRange(1,1,Math.max(1,sheet.getLastRow()),Math.max(1,sheet.getLastColumn())).getValues();
  const headers = values.shift().map(v=>String(v).trim());
  const idx = {};
  headers.forEach((h,i)=>{ if(h){if(Object.prototype.hasOwnProperty.call(idx,h)) throw Error('Encabezado duplicado: '+nombre+' / '+h);idx[h]=i;} });
  requeridos.forEach(h=>{if(!Object.prototype.hasOwnProperty.call(idx,h)) throw Error('Falta columna '+nombre+' / '+h);});
  return {sheet,headers,idx,rows:values};
}

function CDV2_fecha_(v,tz) {
  if (v instanceof Date && !isNaN(v.getTime())) return Utilities.formatDate(v,tz,'yyyy-MM-dd');
  if (typeof v === 'number' && isFinite(v) && v>0) return new Date(Date.UTC(1899,11,30)+Math.floor(v)*86400000).toISOString().slice(0,10);
  const s=String(v==null?'':v).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const m=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? m[3]+'-'+m[2].padStart(2,'0')+'-'+m[1].padStart(2,'0') : '';
}

function CDV2_cod_(v) {
  const s=String(v==null?'':v).trim();
  return /^\d+$/.test(s)?String(Number(s)):'';
}

function CDV2_email_(v) { return String(v==null?'':v).trim().toLowerCase(); }

function CDV2_plan_(hoy, vendedores, destino, fuentes, tzReparto, tzOpsu) {
  const mapa = new Map(), existentes = new Map(), ids = new Set(), cods = new Set(), omitidos=[];
  const v=vendedores.idx, d=destino.idx;
  vendedores.rows.forEach(r=>{
    const cod=CDV2_cod_(r[v.COD]);
    if(!cod) return;
    if(mapa.has(cod)) throw Error('COD duplicado en PARAMETROS: '+cod);
    mapa.set(cod,{email:CDV2_email_(r[v.id_vendedor]),ruta:r[v.Ruta],activo:['SI','SÍ','TRUE','Y','1'].includes(String(r[v.activo]).trim().toUpperCase())});
  });
  destino.rows.forEach(r=>{
    const id=String(r[d.id_cierre]||'').trim();
    const email=CDV2_email_(r[d.id_vendedor]);
    const fecha=CDV2_fecha_(r[d.Fecha],tzReparto);
    if(!id && !email && !fecha) return;
    if(!id || !email || !fecha) throw Error('Registro de cierre incompleto: revisar CIERRES_REPARTO');
    if(ids.has(id)) throw Error('id_cierre duplicado: '+id);
    ids.add(id);
    const k=fecha+'|'+email;
    if(existentes.has(k)) throw Error('Más de un cierre para '+k);
    existentes.set(k,id);
  });
  fuentes.forEach(f=>{
    const i=f.idx;
    f.rows.forEach(r=>{
      if(!String(r[i.Folio]||'').trim() || CDV2_fecha_(r[i.Fecha_Operacion],tzOpsu)!==hoy) return;
      if(!['ABIERTO','CERRADO'].includes(String(r[i.Estatus_OPSU]).trim().toUpperCase())) return;
      const cod=CDV2_cod_(r[i.COD]);
      if(cod) cods.add(cod);
    });
  });
  const filas=[];
  Array.from(cods).sort((a,b)=>Number(a)-Number(b)).forEach(cod=>{
    const p=mapa.get(cod);
    if(!p || !p.activo || !p.email || p.ruta==='' || p.ruta==null) {omitidos.push({cod,motivo:'Sin vendedor activo, correo o ruta válida'});return;}
    const k=hoy+'|'+p.email;
    if(existentes.has(k)) {omitidos.push({cod,motivo:'Ya existe registro del día'});return;}
    const id='CDV2-'+hoy.replace(/-/g,'')+'-'+p.email;
    if(ids.has(id)) throw Error('Colisión de clave '+id);
    filas.push({id_cierre:id,Fecha:hoy,Ruta:p.ruta,id_vendedor:p.email,Estatus:'PENDIENTE'});
    existentes.set(k,id);ids.add(id);
  });
  return {filas,omitidos};
}

/** Ejecutar una vez desde el editor con la cuenta propietaria de la automatización. */
function CDV2_instalarTrigger() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const handler = 'CDV2_generarPreliminares';
    const anteriores = ScriptApp.getProjectTriggers().filter(t =>
      t.getHandlerFunction() === handler &&
      t.getEventType() === ScriptApp.EventType.CLOCK);
    // Crear primero: si falla, no perder el disparador anterior.
    const nuevo = ScriptApp.newTrigger(handler).timeBased().everyMinutes(5).create();
    anteriores.forEach(t => ScriptApp.deleteTrigger(t));
    const resultado = {estado:'INSTALADO', minutos:5, id:nuevo.getUniqueId(), reemplazados:anteriores.length};
    console.log(JSON.stringify(resultado));
    return resultado;
  } finally {
    lock.releaseLock();
  }
}
