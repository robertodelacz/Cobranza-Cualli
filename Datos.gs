/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — Datos.gs
 *  Reportes (Rep1/Rep9), cortes, catálogos, ajustes y bitácora.
 * ═══════════════════════════════════════════════════════════════════════════
 */

// ─── ESTRUCTURAS DE LOS REPORTES ───────────────────────────────────────────

const REP1_HEADERS = [
  'Fecha Vencimiento', 'Línea de Crédito', 'Nombre de Cliente', 'Capital',
  'Interés', 'Otros', 'IVA', 'Importe', 'Moneda'
];

const REP9_HEADERS = [
  'Línea de crédito', 'Nombre Cliente', 'Num. Cliente_ID', 'Moneda',
  'Fecha Alta', 'Fijo hasta', '*Saldo disp. de la línea', '*Monto línea',
  'Monto del crédito', 'Cap. Vigente', 'Cap. Vencido', '*Saldo Cap.',
  'IVA Cliente', 'Int. Vigente', 'IVA Int. Vigente', 'Int. Vencido',
  'IVA Int. Vencido', 'Moratorios', 'IVA Moratorios', 'Mor. Contabilizados',
  'IVA Mor. Contabilizados', '*Saldo Int.', 'IVA Comisiones',
  '*Saldo Comisiones', '*IVA Saldo Comisiones', '*Saldo Vigente',
  '*Saldo Vencido', '*SALDO TOTAL', 'Pagos No Aplicados', 'Promotor'
];

const REP1 = { FECHA_VENC: 0, LINEA: 1, NOMBRE: 2, CAPITAL: 3, INTERES: 4, OTROS: 5, IVA: 6, IMPORTE: 7, MONEDA: 8 };
const REP9 = {
  LINEA: 0, NOMBRE: 1, CLIENTE_ID: 2, MONEDA: 3, CAP_VIGENTE: 9, CAP_VENCIDO: 10, SALDO_CAP: 11, INT_VENCIDO: 15, IVA_INT_VENCIDO: 16,
  MORATORIOS: 17, IVA_MORATORIOS: 18, MOR_CONT: 19, IVA_MOR_CONT: 20, SALDO_INT: 21, SALDO_VIGENTE: 25, SALDO_VENCIDO: 26, SALDO_TOTAL: 27,
  PAGOS_NO_APLICADOS: 28
};

// ─── NORMALIZACIÓN DE NÚMEROS Y LÍNEAS ─────────────────────────────────────

function num_(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  let s = String(v).trim();
  let neg = false;
  if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
  s = s.replace(/[$\s,]/g, '');
  const n = Number(s);
  if (isNaN(n)) return 0;
  return neg ? -n : n;
}
function round2_(n) { return Math.round((n + Number.EPSILON) * 100) / 100; }

function normLinea_(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return String(Math.round(v));
  const s = String(v).trim();
  if (s === '') return null;
  const n = Number(s);
  if (!isNaN(n) && isFinite(n)) return String(Math.round(n));
  return s;
}

function colToLetter_(col) {
  let letter = '';
  while (col > 0) {
    const rem = (col - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    col = Math.floor((col - 1) / 26);
  }
  return letter;
}

/** Minúsculas, sin acentos y con espacios colapsados: para comparar encabezados. */
function normEnc_(s) { return String(s === null || s === undefined ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim(); }

function esCorreo_(s) { return /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(String(s).trim()); }
function parsearDestinatarios_(raw) {
  if (!raw) return [];
  return String(raw).split(/[,;]/).map(s => s.trim()).filter(s => s.length > 0 && esCorreo_(s));
}

// ─── DOMINIOS DE CORREO: ¿existe lo que va después de la @? ────────────────

/** Dominios grandes que sabemos que existen: no se consultan. */
const DOMINIOS_CONOCIDOS_ = new Set(['gmail.com', 'googlemail.com', 'hotmail.com', 'hotmail.es', 'outlook.com', 'outlook.es', 'live.com', 'live.com.mx', 'msn.com',
  'yahoo.com', 'yahoo.com.mx', 'yahoo.es', 'icloud.com', 'me.com', 'mac.com', 'prodigy.net.mx', 'aol.com', 'protonmail.com', 'proton.me']);

function dominioDe_(correo) { const i = String(correo || '').lastIndexOf('@'); return i < 0 ? '' : String(correo).slice(i + 1).trim().toLowerCase(); }

/**
 * Pregunta al DNS público de Google (sin enviar ningún correo) si cada dominio
 * existe y recibe correo. Devuelve Map dominio → '' (bien) | motivo (mal).
 * Si la consulta falla, el dominio se da por bueno: solo se marca lo que el DNS
 * dice con certeza. Los resultados se guardan 6 horas para no repetir consultas.
 */
function revisarDominios_(dominios) {
  const out = new Map(), pedir = [];
  const cache = typeof CacheService !== 'undefined' ? CacheService.getScriptCache() : null;
  Array.from(new Set(dominios.map(d => String(d || '').toLowerCase()).filter(Boolean))).forEach(d => {
    if (DOMINIOS_CONOCIDOS_.has(d)) { out.set(d, ''); return; }
    const c = cache ? cache.get('dom:' + d) : null;
    if (c !== null && c !== undefined) out.set(d, c === 'ok' ? '' : c); else pedir.push(d);
  });
  if (!pedir.length) return out;
  const consulta = (lista, tipo) => {
    try {
      return UrlFetchApp.fetchAll(lista.map(d => ({ url: 'https://dns.google/resolve?name=' + encodeURIComponent(d) + '&type=' + tipo, muteHttpExceptions: true })))
        .map(r => { try { return r.getResponseCode() === 200 ? JSON.parse(r.getContentText()) : null; } catch (e) { return null; } });
    } catch (e) { logErr_('revisar dominios', e); return lista.map(() => null); }
  };
  const mx = consulta(pedir, 'MX'), sinMx = [];
  pedir.forEach((d, i) => {
    const r = mx[i];
    if (!r) return;                                                     // no se pudo saber: se da por bueno
    if (r.Status === 3) out.set(d, 'El dominio ' + d + ' no existe');
    else if (r.Status === 0 && (r.Answer || []).some(a => a.type === 15)) out.set(d, '');
    else if (r.Status === 0) sinMx.push(d);
  });
  if (sinMx.length) {                                                   // sin registro de correo: aún puede recibir si el dominio tiene servidor
    const a = consulta(sinMx, 'A');
    sinMx.forEach((d, i) => { if (a[i] && a[i].Status === 0) out.set(d, (a[i].Answer || []).length ? '' : 'El dominio ' + d + ' no recibe correo'); });
  }
  if (cache) out.forEach((v, d) => { if (pedir.indexOf(d) >= 0) cache.put('dom:' + d, v || 'ok', 21600); });
  return out;
}

/** Motivo por el que alguno de los correos no puede recibir avisos ('' si todos están bien). */
function problemaDominio_(correos, revisados) {
  const m = revisados || revisarDominios_(parsearDestinatarios_(correos).map(dominioDe_));
  for (const c of parsearDestinatarios_(correos)) { const p = m.get(dominioDe_(c)); if (p) return p + ' (' + c + ')'; }
  return '';
}

// ─── REP1: DETECCIÓN DE ENCABEZADO Y NORMALIZACIÓN ─────────────────────────

/**
 * Toma el Rep1 tal cual lo leyó el navegador y devuelve { allRows, dataRows }
 * con las 9 columnas estándar. Busca el encabezado en las primeras 10 filas y
 * descarta la segunda columna "Linea de Crédito" que el reporte trae repetida.
 */
function normalizarRep1Raw_(rows) {
  if (!Array.isArray(rows) || rows.length < 2) {
    return { ok: false, error: 'Rep1: el archivo no contiene datos suficientes.' };
  }
  let headerRowIdx = -1;
  for (let i = 0; i < Math.min(rows.length, 10); i++) {
    const fila = rows[i].map(c => normEnc_(c));
    if (fila.some(c => c.indexOf('fecha vencimiento') >= 0 || c === 'fecha venc.')) { headerRowIdx = i; break; }
  }
  if (headerRowIdx === -1) {
    return { ok: false, error: 'Rep1: no se encontró el encabezado "Fecha Vencimiento" en las primeras 10 filas.' };
  }
  const rawHeaders = rows[headerRowIdx].map(c => String(c || '').trim());
  const findIdx = (target) => {
    const t = normEnc_(target);
    for (let i = 0; i < rawHeaders.length; i++) {
      if (normEnc_(rawHeaders[i]) === t) return i;
    }
    return -1;
  };
  const idx = {
    fecha: findIdx('fecha vencimiento'), linea: findIdx('linea de crédito'), nombre: findIdx('nombre de cliente'),
    capital: findIdx('capital'), interes: findIdx('interés'), otros: findIdx('otros'),
    iva: findIdx('iva'), importe: findIdx('importe'), moneda: findIdx('moneda')
  };
  const nombres = { fecha: 'Fecha Vencimiento', linea: 'Linea de Crédito', nombre: 'Nombre de Cliente', capital: 'Capital',
    interes: 'Interés', otros: 'Otros', iva: 'IVA', importe: 'Importe', moneda: 'Moneda' };
  const faltantes = Object.keys(idx).filter(k => idx[k] < 0).map(k => nombres[k]);
  if (faltantes.length) {
    return { ok: false, error: 'Rep1: faltan columnas requeridas: ' + faltantes.join(', '),
             mismatches: faltantes.map(n => 'Columna no encontrada: "' + n + '"') };
  }
  const dataRows = [];
  rows.slice(headerRowIdx + 1).forEach(row => {
    if (!row || !row.some(c => c !== null && c !== undefined && c !== '')) return;
    const fechaCell = row[idx.fecha], lineaCell = row[idx.linea];
    if (!fechaCell || !lineaCell) return;
    if (typeof lineaCell === 'string' && !/^\d+$/.test(String(lineaCell).trim())) return;   // subtotales
    dataRows.push([
      fechaCell, lineaCell, row[idx.nombre] || '',
      num_(row[idx.capital]), num_(row[idx.interes]), num_(row[idx.otros]), num_(row[idx.iva]), num_(row[idx.importe]),
      String(row[idx.moneda] || 'MXN').trim().toUpperCase()
    ]);
  });
  if (!dataRows.length) return { ok: false, error: 'Rep1: no se encontraron filas de datos válidas después del encabezado.' };
  return { ok: true, allRows: [REP1_HEADERS].concat(dataRows), dataRows: dataRows };
}

/** Valida el Rep9 (30 columnas con encabezado exacto en la fila 1). */
function validarRep9Raw_(rows) {
  if (!Array.isArray(rows) || rows.length < 2) return { ok: false, error: 'Rep9: el archivo no contiene datos.' };
  const headers = rows[0].map(h => String(h || '').trim());
  if (headers.length < REP9_HEADERS.length) {
    return { ok: false, error: 'Rep9: se esperaban ' + REP9_HEADERS.length + ' columnas, se recibieron ' + headers.length + '.' };
  }
  const mismatches = [];
  REP9_HEADERS.forEach((h, i) => {
    const a = normEnc_(headers[i]), b = normEnc_(h);
    if (a !== b) mismatches.push('Col ' + (i + 1) + ': esperaba "' + h + '", recibió "' + headers[i] + '"');
  });
  if (mismatches.length) return { ok: false, error: 'Rep9: las columnas no coinciden con el formato esperado.', mismatches: mismatches };
  const dataRows = rows.slice(1).filter(r => r.some(c => c !== null && c !== undefined && c !== ''));
  return { ok: true, allRows: rows.slice(0, 1).concat(dataRows), dataRows: dataRows };
}

// ─── CORTES (cada carga queda registrada) ──────────────────────────────────

/** Lee los metadatos que se escriben en la fila 2 del caché. */
function leerCorteMeta_(sh) {
  const v = sh.getRange(2, 1, 1, 10).getValues()[0];
  let ts = v[1];
  if (Object.prototype.toString.call(ts) === '[object Date]') ts = Utilities.formatDate(ts, ssTz_(), 'yyyy-MM-dd HH:mm:ss');
  ts = String(ts || '').replace(/^'/, '').trim();
  const fechaKey = /^\d{4}-\d{2}-\d{2}/.test(ts) ? ts.slice(0, 10) : null;
  return {
    cargado: !!fechaKey, fechaHora: ts, fechaKey: fechaKey, usuario: String(v[3] || ''),
    corteId: String(v[5] || ''), archivo: String(v[7] || ''), rango: String(v[9] || ''),
    filas: Math.max(0, sh.getLastRow() - 4)
  };
}

function registrarCorte_(tipo, corteId, ahora, usuario, archivo, filas, minK, maxK, rango, controlTotal) {
  const sh = spreadsheet_().getSheetByName(SHEETS.CORTES);
  if (!sh) return;
  const r = Math.max(sh.getLastRow(), 1) + 1;
  sh.getRange(r, 1, 1, 10).setValues([[corteId, tipo, ahora, usuario, archivo, filas, minK || '', maxK || '', rango || '', controlTotal]]);
  sh.getRange(r, 3).setNumberFormat('@');
}


// ─── ID DE CLIENTE (archivo de Sheets externo, cruce por línea) ─────────────

function letraACol_(L) { return String(L || '').trim().toUpperCase().split('').reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0); }

/**
 * Lee del archivo configurado (ID_ARCHIVO_SHEETS, pestaña ID_HOJA_GID) la columna de línea y la del ID.
 * Devuelve { ok, ids: { línea: ID }, total, duplicadas }. Nunca lanza: si falla, devuelve ok:false con el motivo,
 * para que la plataforma siga funcionando sin el ID.
 */
function leerIdsArchivo_(forzar) {
  const crudo = cfgStr_('ID_ARCHIVO_SHEETS', '');
  if (!crudo) return { ok: false, sinConfig: true, ids: {}, error: 'No hay archivo de IDs configurado.' };
  const m = crudo.match(/\/d\/([A-Za-z0-9_-]+)/), archivoId = m ? m[1] : crudo.trim();
  const cacheKey = 'ids_clientes_' + archivoId.slice(0, 12) + '_' + cfgStr_('ID_HOJA_GID', '') + cfgStr_('ID_COL_LINEA', 'H') + cfgStr_('ID_COL_ID', 'O');
  let cache = null;
  try { if (typeof CacheService !== 'undefined') cache = CacheService.getScriptCache(); } catch (e) { cache = null; }
  if (cache && !forzar) { try { const c = cache.get(cacheKey); if (c) return JSON.parse(c); } catch (e) {} }
  try {
    const ss = SpreadsheetApp.openById(archivoId);
    const gid = cfgStr_('ID_HOJA_GID', '');
    const sh = gid ? ss.getSheets().find(s => String(s.getSheetId()) === gid) : ss.getSheets()[0];
    if (!sh) return { ok: false, ids: {}, error: 'No encontré la pestaña con gid ' + gid + ' en el archivo de IDs.' };
    const cL = letraACol_(cfgStr_('ID_COL_LINEA', 'H')), cI = letraACol_(cfgStr_('ID_COL_ID', 'O'));
    const n = sh.getLastRow();
    if (n < 1) return { ok: false, ids: {}, error: 'La pestaña del archivo de IDs está vacía.' };
    const lin = sh.getRange(1, cL, n, 1).getValues(), idv = sh.getRange(1, cI, n, 1).getValues();
    const ids = {}; let duplicadas = 0;
    for (let i = 0; i < n; i++) {
      const l = normLinea_(lin[i][0]); const v = String(idv[i][0] === null || idv[i][0] === undefined ? '' : idv[i][0]).trim().replace(/\.0+$/, '');
      if (!l || !/^\d+$/.test(l) || !v) continue;   // salta encabezados y filas que no son una línea de crédito
      if (ids[l] !== undefined) { if (ids[l] !== v) duplicadas++; continue; }
      ids[l] = v;
    }
    const res = { ok: true, ids: ids, total: Object.keys(ids).length, duplicadas: duplicadas };
    if (cache) { try { cache.put(cacheKey, JSON.stringify(res), 1800); } catch (e) {} }
    return res;
  } catch (e) {
    logErr_('ids de clientes', e);
    return { ok: false, ids: {}, error: 'No pude abrir el archivo de IDs: ' + String(e && e.message ? e.message : e) + ' Revisa que esté compartido con la cuenta que instaló la plataforma.' };
  }
}

/**
 * Busca líneas en el Maestro (el mismo archivo y pestaña de los IDs) y devuelve lo que ahí está
 * capturado para completar los datos faltantes: correo, cuenta STP, tasa y teléfonos. Las columnas se ubican por
 * su encabezado ("Correo", "Cuenta Clabe STP Pago Cliente", "Tasa"), así que no importa si se mueven.
 * Devuelve { ok, datos: { línea: { correo, stp, tasa, cliente, estatus } } }. Nunca lanza.
 */
function leerDatosMaestro_(forzar) {
  const crudo = cfgStr_('ID_ARCHIVO_SHEETS', '');
  if (!crudo) return { ok: false, datos: {}, error: 'No hay archivo Maestro configurado (Administración › Configuración › archivo de IDs).' };
  const m = crudo.match(/\/d\/([A-Za-z0-9_-]+)/), archivoId = m ? m[1] : crudo.trim();
  const cacheKey = 'maestro_datos_' + archivoId.slice(0, 12) + '_' + cfgStr_('ID_HOJA_GID', '');
  let cache = null;
  try { if (typeof CacheService !== 'undefined') cache = CacheService.getScriptCache(); } catch (e) { cache = null; }
  if (cache && !forzar) { try { const c = cache.get(cacheKey); if (c) return JSON.parse(c); } catch (e) {} }
  try {
    const ss = SpreadsheetApp.openById(archivoId), gid = cfgStr_('ID_HOJA_GID', '');
    const sh = gid ? ss.getSheets().find(s => String(s.getSheetId()) === gid) : ss.getSheets()[0];
    if (!sh) return { ok: false, datos: {}, error: 'No encontré la pestaña con gid ' + gid + ' en el Maestro.' };
    const rango = sh.getDataRange(), vals = rango.getValues();
    const disp = typeof rango.getDisplayValues === 'function' ? rango.getDisplayValues() : vals;   // la STP como se ve: un número de 18 dígitos pierde precisión
    const norm = s => String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim();
    let fila = -1, col = {};
    for (let i = 0; i < Math.min(vals.length, 10) && fila < 0; i++) {
      const h = vals[i].map(norm);
      const c = { correo: h.indexOf('correo'), stp: h.findIndex(x => x.indexOf('stp') >= 0 && x.indexOf('clabe') >= 0), tasa: h.indexOf('tasa'),
        contacto: h.indexOf('interlocutor'), telefono: h.indexOf('telefono'), celular: h.findIndex(x => x === 'movil' || x === 'celular'),
        cliente: h.indexOf('cliente'), estatus: h.indexOf('estatus'), linea: h.findIndex(x => x.indexOf('no. de contrato') === 0) };
      if (c.correo >= 0 || c.stp >= 0) { fila = i; col = c; }
    }
    if (fila < 0) return { ok: false, datos: {}, error: 'No encontré las columnas "Correo" ni "Cuenta Clabe STP" en el Maestro.' };
    const cL = col.linea >= 0 ? col.linea : letraACol_(cfgStr_('ID_COL_LINEA', 'H')) - 1;
    const datos = {}, txt = v => String(v === null || v === undefined ? '' : v).trim();
    for (let i = fila + 1; i < vals.length; i++) {
      const r = vals[i], l = normLinea_(r[cL]);
      if (!l || !/^\d+$/.test(l) || datos[l]) continue;
      const correos = col.correo >= 0 ? txt(r[col.correo]).split(/[\s,;]+/).filter(s => s.indexOf('@') > 0) : [];
      const stp = col.stp >= 0 ? txt(disp[i][col.stp]).replace(/\D/g, '') : '';
      let tasa = col.tasa >= 0 ? num_(r[col.tasa]) : 0; if (tasa > 0 && tasa <= 1.5) tasa = Math.round(tasa * 100000) / 1000;   // 0.36 → 36
      datos[l] = { correo: correos.join(', '), stp: stp.length === 18 ? stp : '', tasa: tasa > 0 ? tasa : '',
        cliente: col.cliente >= 0 ? txt(r[col.cliente]) : '', estatus: col.estatus >= 0 ? txt(r[col.estatus]) : '' };
      const tel = c => c >= 0 ? telefonosParaCampo_(r[c]) : '', crudoTel = c => c >= 0 && Object.prototype.toString.call(r[c]) !== '[object Date]' ? txt(r[c]).replace(/\s+/g, ' ') : '';
      const conTel = { contacto: col.contacto >= 0 ? txt(r[col.contacto]).replace(/\s+/g, ' ') : '', telefono: tel(col.telefono), celular: tel(col.celular) };
      if (conTel.contacto || conTel.telefono || conTel.celular) Object.assign(datos[l], conTel, { telOriginal: [crudoTel(col.telefono), crudoTel(col.celular)].filter(Boolean).join(' · ') });
    }
    const res = { ok: true, datos: datos };
    if (cache) { try { cache.put(cacheKey, JSON.stringify(res), 1800); } catch (e) {} }
    return res;
  } catch (e) {
    logErr_('datos del maestro', e);
    return { ok: false, datos: {}, error: 'No pude abrir el Maestro: ' + String(e && e.message ? e.message : e) };
  }
}

/**
 * El ID de cada línea, como lo usa toda la plataforma. Manda, en este orden: el ID corregido a mano en la
 * ficha del cliente, el del archivo de IDs y el que se capturó al dar de alta la línea.
 * Si el archivo no se pudo leer pero hay IDs propios, esos se siguen usando (error dice qué pasó con el archivo).
 */
function leerIdsClientes_(forzar) {
  const r = leerIdsArchivo_(forzar), propios = {}, manuales = {};
  try {
    estadoLineas_().forEach((x, l) => { if (x.id) propios[l] = x.id; if (x.idManual) manuales[l] = x.idManual; });
  } catch (e) { logErr_('ids de la ficha', e); }
  if (!Object.keys(propios).length && !Object.keys(manuales).length) return r;
  return Object.assign({}, r, { ok: true, ids: Object.assign({}, propios, r.ids || {}, manuales) });
}

// ─── HISTÓRICO (cada carga deja su foto; nunca se borra) ───────────────────
// Los cachés solo guardan el último reporte. Estas dos hojas acumulan lo que traía cada
// carga: Hist_Rep9 = saldos de cada línea por corte; Hist_Rep1 = cuotas que traía cada archivo.

const HIST_REP9_HEADERS = ['Corte', 'Fecha del corte', 'Línea', 'Cliente', 'Moneda', 'Cap. vigente', 'Cap. vencido', 'Int. vencido', 'IVA int. vencido',
  'Moratorios', 'IVA moratorios', 'Mor. contabilizados', 'IVA mor. contab.', 'Saldo vencido', 'Saldo total', 'Pagos no aplicados'];
const HIST_REP1_HEADERS = ['Corte', 'Fecha de carga', 'Fecha vencimiento', 'Línea', 'Cliente', 'Moneda', 'Capital', 'Interés', 'Otros', 'IVA', 'Importe'];

function asegurarHistorico_(esRep1) {
  const ss = spreadsheet_(), nombre = esRep1 ? SHEETS.HIST_REP1 : SHEETS.HIST_REP9, headers = esRep1 ? HIST_REP1_HEADERS : HIST_REP9_HEADERS;
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    formatoEncabezado_(sh, 1, headers.length);
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Filas del histórico a partir de filas ya guardadas en el caché (mismo formato de hoja). */
function filasHistorico_(esRep1, corteId, fecha, filas) {
  if (esRep1) return filas.map(r => [corteId, fecha, r[REP1.FECHA_VENC], r[REP1.LINEA], r[REP1.NOMBRE], r[REP1.MONEDA], r[REP1.CAPITAL], r[REP1.INTERES], r[REP1.OTROS], r[REP1.IVA], r[REP1.IMPORTE]]);
  return filas.filter(r => normLinea_(r[REP9.LINEA])).map(r => [corteId, fecha, normLinea_(r[REP9.LINEA]), r[REP9.NOMBRE], r[REP9.MONEDA], r[REP9.CAP_VIGENTE], r[REP9.CAP_VENCIDO], r[REP9.INT_VENCIDO], r[REP9.IVA_INT_VENCIDO],
    r[REP9.MORATORIOS], r[REP9.IVA_MORATORIOS], r[REP9.MOR_CONT], r[REP9.IVA_MOR_CONT], r[REP9.SALDO_VENCIDO], r[REP9.SALDO_TOTAL], r[REP9.PAGOS_NO_APLICADOS]]);
}

/** Agrega la foto de una carga al histórico. Si falla, la carga NO se frena: solo queda el aviso en el log. */
function guardarHistorico_(esRep1, corteId, fecha, filas) {
  try {
    if (!filas.length) return 0;
    const sh = asegurarHistorico_(esRep1), out = filasSeguras_(filasHistorico_(esRep1, corteId, fecha, filas));
    if (!out.length) return 0;
    const r = Math.max(sh.getLastRow(), 1) + 1, rng = sh.getRange(r, 1, out.length, out[0].length);
    rng.setValues(out);
    sh.getRange(r, 2, out.length, 1).setNumberFormat('@').setValues(out.map(() => [fecha]));
    if (esRep1) sh.getRange(r, 3, out.length, 1).setNumberFormat('dd/MM/yyyy');
    return out.length;
  } catch (e) { logErr_('histórico', e); return 0; }
}

/** Una sola vez: si el histórico está vacío, parte de lo que ya hay cargado en el caché. */
function sembrarHistorico_(reporte) {
  [true, false].forEach(esRep1 => {
    try {
      const sh = asegurarHistorico_(esRep1);
      if (sh.getLastRow() > 1) return;
      const cache = spreadsheet_().getSheetByName(esRep1 ? SHEETS.CACHE_REP1 : SHEETS.CACHE_REP9);
      if (!cache || cache.getLastRow() < 5) return;
      const meta = leerCorteMeta_(cache); if (!meta.cargado) return;
      const n = guardarHistorico_(esRep1, meta.corteId, meta.fechaKey, leerCache_(cache, esRep1 ? REP1_HEADERS.length : REP9_HEADERS.length));
      if (reporte) reporte.push('📚 ' + sh.getName() + ': se inició con el ' + (esRep1 ? 'Rep1' : 'Rep9') + ' ya cargado (' + n + ' filas)');
    } catch (e) { logErr_('sembrar histórico', e); }
  });
}

/** Historial de saldos de una línea: una foto por día (la última del día), de la más vieja a la más nueva. */
function historialSaldosLinea_(linea, maxDias) {
  const sh = spreadsheet_().getSheetByName(SHEETS.HIST_REP9);
  if (!sh || sh.getLastRow() < 2) return [];
  const datos = sh.getRange(2, 1, sh.getLastRow() - 1, HIST_REP9_HEADERS.length).getValues();
  const porDia = new Map();
  datos.forEach(r => {
    if (normLinea_(r[2]) !== linea) return;
    let f = r[1]; if (Object.prototype.toString.call(f) === '[object Date]') f = Utilities.formatDate(f, ssTz_(), 'yyyy-MM-dd');
    f = String(f || '').replace(/^'/, '').slice(0, 10); if (!f) return;
    porDia.set(f, { fecha: f, corte: String(r[0]), moneda: String(r[4] || ''), capVencido: round2_(num_(r[6])),
      moratorios: round2_(num_(r[9]) + num_(r[10]) + num_(r[11]) + num_(r[12])), saldoVencido: round2_(num_(r[13])), saldoTotal: round2_(num_(r[14])), pagosNoAplicados: round2_(num_(r[15])) });
  });
  const lista = Array.from(porDia.values()).sort((a, b) => a.fecha < b.fecha ? -1 : 1);
  lista.forEach((x, i) => { x.cambio = i ? round2_(x.saldoTotal - lista[i - 1].saldoTotal) : null; });
  return lista.slice(-(maxDias || 40));
}

/**
 * Guarda el reporte validado en su caché (reemplaza el anterior) y deja
 * constancia en la hoja Cortes. Devuelve el resumen del corte.
 */
function guardarCache_(tipo, rows, meta) {
  const esRep1 = tipo === 'rep1';
  const nombreHoja = esRep1 ? SHEETS.CACHE_REP1 : SHEETS.CACHE_REP9;
  const headers = esRep1 ? REP1_HEADERS : REP9_HEADERS;
  const sh = spreadsheet_().getSheetByName(nombreHoja);
  if (!sh) return { ok: false, error: 'Hoja "' + nombreHoja + '" no encontrada. Ejecuta inicializarV2().' };

  const usuario = usuarioActual_().email;
  const ahora = ahoraMX_();
  const corteId = (esRep1 ? 'R1-' : 'R9-') + ahora.replace(/[-: ]/g, '').slice(0, 14) + '-' + Math.floor(Math.random() * 1679616).toString(36).padStart(4, '0');

  const dataRows = rows.slice(1).filter(r => r.some(c => c !== null && c !== undefined && c !== ''));
  if (!dataRows.length) return { ok: false, error: tipo.toUpperCase() + ': no hay filas con datos.' };

  const n = headers.length;
  // Una fecha imposible (mes 23) quiere decir que el día y el mes se leyeron al revés: se rechaza el archivo.
  const malas = [];
  dataRows.forEach(r => r.forEach(cell => { if (typeof cell === 'string' && /^\d{4}-\d{2}-\d{2}T/.test(cell) && !fechaKeyDeHoja_(cell)) malas.push(cell.slice(0, 10)); }));
  if (malas.length) return { ok: false, error: tipo.toUpperCase() + ': ' + malas.length + ' fechas no son válidas (por ejemplo ' + malas[0] + '). Parece que el día y el mes vienen al revés. Revisa el formato de fecha del archivo y vuelve a subirlo.' };
  let minK = null, maxK = null, control = 0;
  const salida = dataRows.map(r => {
    const row = r.slice(0, n);
    while (row.length < n) row.push('');
    return row.map((cell, c) => {
      if (typeof cell === 'string' && /^\d{4}-\d{2}-\d{2}T/.test(cell)) {
        const k = cell.slice(0, 10);
        if ((esRep1 && c === 0)) { if (!minK || k < minK) minK = k; if (!maxK || k > maxK) maxK = k; }
        return fechaDeKey_(k);
      }
      if (!esRep1 && c >= 6 && c <= 28) return cell === '' ? '' : num_(cell);   // montos del Rep9 como número
      return cell;
    });
  });
  salida.forEach(r => { control += esRep1 ? num_(r[REP1.IMPORTE]) : num_(r[REP9.SALDO_TOTAL]); });

  // Rep1: las cuotas del archivo anterior que este archivo ya no cubre y que siguen
  // pendientes se conservan, para no perder sus avisos. Las que caen dentro del rango
  // de este archivo se reemplazan (si ya no vienen, se pagaron o cambiaron).
  let conservadas = [];
  if (esRep1) conservadas = cuotasPendientesAnteriores_(sh, n, minK, maxK, meta && meta.previas);
  const grabar = conservadas.length ? salida.concat(conservadas).sort((a, b) => {
    const ka = fechaKeyDeHoja_(a[REP1.FECHA_VENC]) || '', kb = fechaKeyDeHoja_(b[REP1.FECHA_VENC]) || '';
    return ka < kb ? -1 : ka > kb ? 1 : 0;
  }) : salida;

  const last = sh.getLastRow();
  if (last > 4) sh.getRange(5, 1, last - 4, sh.getMaxColumns()).clearContent();
  sh.getRange(4, 1, 1, n).setValues([headers]);
  sh.getRange(5, 1, grabar.length, n).setValues(filasSeguras_(grabar));
  if (esRep1) sh.getRange(5, 1, grabar.length, 1).setNumberFormat('dd/MM/yyyy');
  else sh.getRange(5, 5, grabar.length, 2).setNumberFormat('dd/MM/yyyy');

  const rango = (meta && meta.rangoDesde && meta.rangoHasta) ? (meta.rangoDesde + ' a ' + meta.rangoHasta) : '';
  sh.getRange(2, 1, 1, 10).setValues([['Fecha de carga:', "'" + ahora, 'Cargado por:', usuario, 'Corte:', corteId,
                                       'Archivo:', (meta && meta.archivo) || '', 'Rango declarado:', rango]]);
  sh.getRange(2, 1, 1, 10).setFontFamily('Arial').setFontSize(10);
  [1, 3, 5, 7, 9].forEach(c => sh.getRange(2, c).setFontWeight('bold'));

  registrarCorte_(esRep1 ? 'Rep1' : 'Rep9', corteId, ahora, usuario, (meta && meta.archivo) || '', salida.length, minK, maxK, rango, round2_(control));
  guardarHistorico_(esRep1, corteId, ahora.slice(0, 10), salida);
  const cons = conservadas.map(r => fechaKeyDeHoja_(r[REP1.FECHA_VENC])).filter(Boolean).sort();
  return { ok: true, tipo: tipo, corteId: corteId, filas: salida.length, fechaHora: ahora, usuario: usuario,
           fechaMin: minK, fechaMax: maxK, controlTotal: round2_(control),
           conservadas: conservadas.length, conservadasDesde: cons[0] || null, conservadasHasta: cons[cons.length - 1] || null };
}

/**
 * Cuotas del Rep1 anterior que se conservan al cargar uno nuevo: su vencimiento cae
 * fuera de las fechas que trae el archivo nuevo (el archivo no habla de ellas) y su
 * pago todavía no llega. Lo que cae dentro de esas fechas se reemplaza: si ya no
 * viene, se pagó o cambió. Devuelve filas ya en el formato de la hoja.
 */
function cuotasPendientesAnteriores_(sh, n, minK, maxK, desde) {
  const previas = desde || leerCache_(sh, n);
  if (!previas.length || !minK || !maxK) return [];
  const hoy = hoyKey_();
  return previas.filter(r => {
    const k = fechaKeyDeHoja_(r[REP1.FECHA_VENC]);
    if (!k || !normLinea_(r[REP1.LINEA])) return false;
    if (k >= minK && k <= maxK) return false;
    if (k > maxK && k > addDays_(maxK, 31)) return false;   // muy lejos de lo que trae el archivo nuevo: no se arrastra
    return habilesEntre_(hoy, siguienteHabil_(k)) > 0;
  });
}

/**
 * Vuelve a dejar como Rep1 vigente una carga anterior, tomada de su copia en Hist_Rep1.
 * Se arma igual que cuando esa carga se subió: sus cuotas más las pendientes de la carga
 * que había antes de ella. Lo que se subió después (por ejemplo, un archivo equivocado) se descarta.
 * Queda como una carga nueva en el historial, marcada como restaurada.
 */
function restaurarCargaRep1_(corteId) {
  const cortes = leerCortes_(400).filter(c => c.reporte === 'Rep1');       // del más nuevo al más viejo
  const i = cortes.findIndex(c => c.corte === corteId);
  if (i < 0) return { ok: false, error: 'No encontré esa carga del Rep1 en el historial.' };
  const sh = spreadsheet_().getSheetByName(SHEETS.HIST_REP1);
  if (!sh || sh.getLastRow() < 2) return { ok: false, error: 'No hay copias guardadas de cargas anteriores del Rep1.' };
  const todas = sh.getRange(2, 1, sh.getLastRow() - 1, HIST_REP1_HEADERS.length).getValues();
  const filasDe = id => todas.filter(r => String(r[0]) === id).map(r => {
    const k = fechaKeyDeHoja_(r[2]);
    return [k ? k + 'T12:00:00' : r[2], r[3], r[4], r[6], r[7], r[8], r[9], r[10], r[5]];   // al orden de REP1_HEADERS
  });
  const elegidas = filasDe(corteId);
  if (!elegidas.length) return { ok: false, error: 'Esa carga no tiene copia guardada (es anterior a que la plataforma guardara el histórico). Vuelve a subir su archivo.' };
  let previas = [];
  for (let j = i + 1; j < cortes.length && !previas.length; j++) previas = filasDe(cortes[j].corte).map(r => { const k = String(r[0]).slice(0, 10); r[0] = /^\d{4}-\d{2}-\d{2}$/.test(k) ? fechaDeKey_(k) : r[0]; return r; });
  const c = cortes[i];
  const r = guardarCache_('rep1', [REP1_HEADERS].concat(elegidas), { archivo: 'Restaurada: ' + (c.archivo || c.corte) + ' (' + (c.usuario || '').split('@')[0] + ', ' + c.fechaHora.slice(8, 10) + '/' + c.fechaHora.slice(5, 7) + ' ' + c.fechaHora.slice(11, 16) + ')', previas: previas });
  if (r.ok) r.restaurada = c;
  return r;
}

function leerCache_(sh, numCols) {
  const lastRow = sh.getLastRow();
  if (lastRow < 5) return [];
  return sh.getRange(5, 1, lastRow - 4, numCols).getValues()
    .filter(r => r.some(c => c !== null && c !== undefined && c !== ''));
}

// ─── CATÁLOGOS ─────────────────────────────────────────────────────────────

function leerTasas_() {
  const sh = spreadsheet_().getSheetByName(SHEETS.TASAS);
  const map = new Map();
  if (!sh || sh.getLastRow() < 3) return map;
  sh.getRange(3, 1, sh.getLastRow() - 2, 3).getValues().forEach((r, i) => {
    const linea = normLinea_(r[0]);
    if (!linea) return;
    if (map.has(linea)) { map.get(linea).duplicada = true; return; }
    map.set(linea, { nombre: r[1], tasa: num_(r[2]), fila: i + 3, duplicada: false });
  });
  return map;
}

function leerContactos_() {
  const sh = spreadsheet_().getSheetByName(SHEETS.CORREOS);
  const map = new Map();
  if (!sh || sh.getLastRow() < 3) return map;
  sh.getRange(3, 1, sh.getLastRow() - 2, 5).getValues().forEach((r, i) => {
    const linea = normLinea_(r[1]);
    if (!linea) return;
    if (map.has(linea)) { map.get(linea).duplicado = true; return; }
    map.set(linea, { numCliente: r[0], cliente: r[2], correo: String(r[3] || '').trim(), stp: String(r[4] || '').trim(), fila: i + 3, duplicado: false });
  });
  return map;
}

/**
 * Map línea → nombre del cliente en el catálogo (hoja Correos y, si ahí no está, hoja Tasas).
 * Es el nombre que sale en los avisos; los reportes solo se usan para las líneas que no están en el catálogo.
 */
function nombresCatalogo_(contactos, tasas) {
  const m = new Map(), toma = (n, l) => { const t = String(n === null || n === undefined ? '' : n).trim(); if (t) m.set(l, t); };
  (tasas || leerTasas_()).forEach((t, l) => toma(t.nombre, l));
  (contactos || leerContactos_()).forEach((c, l) => toma(c.cliente, l));
  return m;
}

// ─── AJUSTES DE SALDO ──────────────────────────────────────────────────────
// Hoja Ajustes: A ID | B Fecha | C Usuario | D Línea | E Vencimiento (opcional) | F Tipo |
//               G Monto (con signo) | H Motivo | I Estado | J Corte Rep9 | K Aprobó | L Nota
// Un ajuste sólo aplica mientras el Rep9 cargado sea el mismo corte en que se capturó:
// al cargar un Rep9 nuevo se asume que ya trae el pago o la disposición.

function leerAjustes_() {
  const sh = spreadsheet_().getSheetByName(SHEETS.AJUSTES);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues().map((r, i) => ({
    fila: i + 2, id: String(r[0] || ''), fecha: r[1] instanceof Date ? Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd HH:mm') : String(r[1] || ''),
    usuario: String(r[2] || ''), linea: normLinea_(r[3]), vencimiento: fechaKeyDeHoja_(r[4]) || '',
    tipo: String(r[5] || ''), monto: num_(r[6]), motivo: String(r[7] || ''), estado: String(r[8] || ''),
    corte9: String(r[9] || ''), aprobo: String(r[10] || ''), nota: String(r[11] || '')
  })).filter(a => a.id);
}

// ─── DESCARTES ─────────────────────────────────────────────────────────────
// Avisos que la coordinadora decidió NO enviar, con el porqué. Mientras estén ACTIVOS,
// el motor deja la cuota fuera de la cola (no cuenta como pendiente ni se envía sola).
// A ID | B Fecha | C Usuario | D Línea | E Vencimiento | F Aviso | G Cliente | H Total |
// I Motivo (código) | J Detalle | K Estado (ACTIVO / RESTAURADO) | L Restauró | M Fecha restauró

const DESCARTES_HEADERS = ['ID', 'Fecha', 'Usuario', 'Línea', 'Vencimiento', 'Aviso', 'Cliente', 'Total', 'Motivo', 'Detalle', 'Estado', 'Restauró', 'Fecha restauró', 'Fecha de pago o promesa'];
const MOTIVOS_DESCARTE = {
  PAGADO: 'El cliente ya pagó o se puso al corriente',
  ACUERDO: 'Hay un acuerdo o promesa de pago',
  OTRO_MEDIO: 'Se le avisará por otro medio (llamada, mensaje)',
  SIN_DATOS: 'Faltan datos y no se enviará este aviso',
  ERROR_REPORTE: 'El dato del reporte está mal',
  OTRO: 'Otro motivo'
};

function leerDescartes_() {
  const sh = spreadsheet_().getSheetByName(SHEETS.DESCARTES);
  if (!sh || sh.getLastRow() < 2) return [];
  const f = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm') : String(v || '');
  return sh.getRange(2, 1, sh.getLastRow() - 1, Math.min(DESCARTES_HEADERS.length, sh.getMaxColumns())).getValues().map((r, i) => ({
    fila: i + 2, id: String(r[0] || ''), fecha: f(r[1]), usuario: String(r[2] || ''), linea: normLinea_(r[3]),
    vencimiento: fechaKeyDeHoja_(r[4]) || '', aviso: String(r[5] || ''), cliente: String(r[6] || ''), total: num_(r[7]),
    motivo: String(r[8] || ''), motivoTexto: MOTIVOS_DESCARTE[String(r[8] || '')] || String(r[8] || ''), detalle: String(r[9] || ''),
    estado: String(r[10] || 'ACTIVO') || 'ACTIVO', restauro: String(r[11] || ''), fechaRestauro: f(r[12]), fechaRef: fechaKeyDeHoja_(r[13]) || ''
  })).filter(d => d.id);
}

/** Mapa "línea|vencimiento|aviso" → descarte ACTIVO. Si hay varios, gana el más reciente. */
function descartesActivosMapa_() {
  const m = new Map();
  leerDescartes_().forEach(d => { if (d.estado === 'ACTIVO' && d.linea && d.vencimiento) m.set(d.linea + '|' + d.vencimiento + '|' + d.aviso, d); });
  return m;
}

function asegurarHojaDescartes_() {
  const ss = spreadsheet_();
  let sh = ss.getSheetByName(SHEETS.DESCARTES);
  if (sh) {   // hojas anteriores: se agrega la columna de la fecha de pago o promesa
    if (sh.getMaxColumns() < DESCARTES_HEADERS.length) sh.insertColumnsAfter(sh.getMaxColumns(), DESCARTES_HEADERS.length - sh.getMaxColumns());
    if (!String(sh.getRange(1, DESCARTES_HEADERS.length).getValue() || '').trim()) { sh.getRange(1, DESCARTES_HEADERS.length).setValue(DESCARTES_HEADERS[DESCARTES_HEADERS.length - 1]); formatoEncabezado_(sh, 1, DESCARTES_HEADERS.length); }
    return sh;
  }
  sh = ss.insertSheet(SHEETS.DESCARTES);
  sh.getRange(1, 1, 1, DESCARTES_HEADERS.length).setValues([DESCARTES_HEADERS]);
  formatoEncabezado_(sh, 1, DESCARTES_HEADERS.length);
  sh.setFrozenRows(1);
  for (let c = 1; c <= DESCARTES_HEADERS.length; c++) sh.setColumnWidth(c, c === 7 || c === 10 ? 220 : 120);
  return sh;
}

/** La hoja de accesos solo la usa la plataforma (pantalla Accesos); se crea sola la primera vez. */
const USUARIOS_HEADERS = ['Correo', 'Nombre', 'Rol', 'Activo', 'Última modificación', 'Modificó'];
function asegurarHojaUsuarios_() {
  const ss = spreadsheet_();
  let sh = ss.getSheetByName(SHEETS.USUARIOS);
  if (sh) return sh;
  sh = ss.insertSheet(SHEETS.USUARIOS);
  sh.getRange(1, 1, 1, USUARIOS_HEADERS.length).setValues([USUARIOS_HEADERS]);
  formatoEncabezado_(sh, 1, USUARIOS_HEADERS.length);
  sh.setFrozenRows(1);
  for (let c = 1; c <= USUARIOS_HEADERS.length; c++) sh.setColumnWidth(c, c === 1 ? 240 : 140);
  try { protegerHojasCriticas_(ss, null); } catch (e) { logErr_('proteger Usuarios', e); }
  return sh;
}

// ─── BITÁCORA ──────────────────────────────────────────────────────────────
// A Timestamp | B Venc. | C Tipo | D Línea | E Cliente | F Correos | G Total | H Status | I Mensaje |
// J Usuario | K Corte Rep1 | L Corte Rep9 | M Moneda | N Días háb. | O Cuota | P Vencido | Q Moratorios | R Origen | S ID aviso | T Pago efectivo
// (B es la fecha NOMINAL del Rep1, que junto con la línea identifica la cuota.)

const BITACORA_COLS = 20;
const BITACORA_HEADERS = ['Timestamp Envío', 'Fecha Vencimiento', 'Tipo Aviso', 'Línea Crédito', 'Cliente', 'Correos Destino',
  'Total Aviso', 'Status', 'Mensaje / Error', 'Usuario', 'Corte Rep1', 'Corte Rep9', 'Moneda', 'Días háb. al pago',
  'Cuota', 'Vencido', 'Moratorios', 'Origen', 'ID aviso', 'Pago efectivo'];

function esTipoPrevio_(t) { return t === 'PREVENTIVO' || t === 'T-5'; }
function esTipoVispera_(t) { return t === 'VISPERA' || t === 'T-1' || t === 'T+0'; }

/**
 * Mapa linea|vencimiento → { previo, vispera, ultimo, reenvios }.
 * Sólo cuentan los ENVIADO reales: ENVIADO_PRUEBA, ERROR y OMITIDO no consumen el aviso.
 */
function leerBitacoraMapa_() {
  const map = new Map();
  const sh = spreadsheet_().getSheetByName(SHEETS.BITACORA);
  if (!sh || sh.getLastRow() < 3) return map;
  const total = sh.getLastRow() - 2;
  const filas = Math.min(total, 6000);
  const ini = sh.getLastRow() - filas + 1;
  sh.getRange(ini, 1, filas, 17).getValues().forEach(r => {
    const status = String(r[7] || '');
    if (status !== 'ENVIADO') return;
    const linea = normLinea_(r[3]);
    const venc = fechaKeyDeHoja_(r[1]);
    if (!linea || !venc) return;
    const ts = r[0];
    const tsKey = (Object.prototype.toString.call(ts) === '[object Date]') ? Utilities.formatDate(ts, TZ, 'yyyy-MM-dd') : fechaKeyDeHoja_(ts);
    if (!tsKey || String(r[2] || '') === 'POSVENC') return;   // el de pago pendiente no es ninguno de los dos avisos
    const key = linea + '|' + venc;
    let e = map.get(key);
    if (!e) { e = { previo: null, vispera: null, ultimo: null, reenvios: 0 }; map.set(key, e); }
    const tipo = String(r[2] || '');
    const reg = { fechaKey: tsKey, total: num_(r[6]), tipo: tipo, cuota: num_(r[14]), vencido: num_(r[15]), moratorios: num_(r[16]) };
    if (esTipoPrevio_(tipo)) { if (!e.previo || tsKey < e.previo.fechaKey) e.previo = reg; }
    else if (esTipoVispera_(tipo)) { if (!e.vispera || tsKey < e.vispera.fechaKey) e.vispera = reg; }
    else if (tipo === 'REENVIO') e.reenvios++;
    if (!e.ultimo || tsKey >= e.ultimo.fechaKey) e.ultimo = reg;
  });
  return map;
}

function agregarBitacora_(filas) {
  if (!filas.length) return;
  const sh = spreadsheet_().getSheetByName(SHEETS.BITACORA);
  if (!sh) throw new Error('Hoja Bitacora_Envios no encontrada.');
  const r = Math.max(sh.getLastRow(), 2) + 1;
  sh.getRange(r, 1, filas.length, BITACORA_COLS).setValues(filasSeguras_(filas));
  sh.getRange(r, 1, filas.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  sh.getRange(r, 2, filas.length, 1).setNumberFormat('dd/mm/yyyy');
  sh.getRange(r, 7, filas.length, 1).setNumberFormat('$#,##0.00');
  sh.getRange(r, 15, filas.length, 3).setNumberFormat('$#,##0.00');
  sh.getRange(r, 20, filas.length, 1).setNumberFormat('dd/mm/yyyy');
}
