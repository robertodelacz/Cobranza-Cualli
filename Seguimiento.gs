/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — Seguimiento.gs
 *  Qué pasó con las cuotas que ya recibieron aviso y con la cartera vencida:
 *   · Rep 11 (antigüedad de saldos): días vencido y rangos por línea de crédito.
 *   · Seguimiento: la bitácora que llena el equipo de Cobranza (pagos, promesas,
 *     llamadas, acuerdos). También recibe lo que se anota al "No enviar" un aviso.
 *   · Alerta diaria por Chat (por omisión a las 12:00).
 * ═══════════════════════════════════════════════════════════════════════════
 */

// ─── Rep 11 ────────────────────────────────────────────────────────────────

const REP11_HEADERS = ['Línea', 'Núm. cliente', 'Cliente', 'Contrato', 'Producto', 'Moneda', 'De 0 a 30', 'De 31 a 60', 'De 61 a 90', 'De 91 a 180', 'Más de 180', 'Vencido', 'Días vencido'];
const REP11 = { LINEA: 0, NUM_CLIENTE: 1, CLIENTE: 2, CONTRATO: 3, PRODUCTO: 4, MONEDA: 5, B0: 6, B1: 7, B2: 8, B3: 9, B4: 10, VENCIDO: 11, DIAS: 12 };
const HIST_REP11_HEADERS = ['Corte', 'Fecha del reporte', 'Línea', 'Núm. cliente', 'Cliente', 'Contrato', 'Moneda', 'De 0 a 30', 'De 31 a 60', 'De 61 a 90', 'De 91 a 180', 'Más de 180', 'Vencido', 'Días vencido'];
const RANGOS11 = [
  { k: 'r0', t: '0 a 30 días', desde: 0, hasta: 30 },
  { k: 'r1', t: '31 a 60 días', desde: 31, hasta: 60 },
  { k: 'r2', t: '61 a 90 días', desde: 61, hasta: 90 },
  { k: 'r3', t: '91 a 180 días', desde: 91, hasta: 180 },
  { k: 'r4', t: 'Más de 180 días', desde: 181, hasta: 999999 }
];
function rangoDeDias_(d) {
  for (let i = 0; i < RANGOS11.length; i++) if (d <= RANGOS11[i].hasta) return RANGOS11[i];
  return RANGOS11[RANGOS11.length - 1];
}

/**
 * Lee el Rep 11 tal como viene de Excel (una fila por contrato, con fila de totales al final).
 * Busca las columnas por su nombre, así que no importa si cambia el orden. Ignora los totales.
 */
function normalizarRep11Raw_(rows) {
  if (!Array.isArray(rows) || rows.length < 2) return { ok: false, error: 'Rep 11: el archivo no contiene datos.' };
  const NOMBRES = {
    linea: ['proy. financiero', 'proy financiero', 'proy.financiero'], contrato: ['num. contrato', 'num contrato'], cliente: ['num. cliente', 'num cliente'],
    nombre: ['nombre cliente'], moneda: ['moneda'], b0: ['de 0 a 30'], b1: ['de 31 a 60'], b2: ['de 61 a 90'], b3: ['91 a 180', 'de 91 a 180'],
    b4: ['> 180', '>180', 'mas de 180'], vencido: ['vencido'], dias: ['dias vencido'], producto: ['producto'], sub: ['subproducto']
  };
  let h = -1, cols = null;
  for (let i = 0; i < Math.min(10, rows.length) && h < 0; i++) {
    const enc = (rows[i] || []).map(normEnc_), f = {};
    Object.keys(NOMBRES).forEach(k => { const ix = enc.findIndex(x => NOMBRES[k].indexOf(x) >= 0); if (ix >= 0) f[k] = ix; });
    if (f.linea !== undefined && f.dias !== undefined && f.vencido !== undefined) { h = i; cols = f; }
  }
  if (h < 0) return { ok: false, error: 'Rep 11: no encuentro las columnas "Proy. Financiero", "VENCIDO" y "DIAS VENCIDO". ¿Es el reporte de antigüedad de saldos?' };
  const faltan = [['nombre', 'NOMBRE CLIENTE'], ['b0', 'DE 0 A 30'], ['b1', 'DE 31 A 60'], ['b2', 'DE 61 A 90'], ['b3', '91 A 180'], ['b4', '> 180']].filter(x => cols[x[0]] === undefined).map(x => x[1]);
  if (faltan.length) return { ok: false, error: 'Rep 11: faltan estas columnas: ' + faltan.join(', ') + '.' };
  const dataRows = [], avisos = [];
  let totalArchivo = null, sinLinea = 0, descuadre = 0;
  rows.slice(h + 1).forEach(r => {
    if (!r || !r.some(c => c !== null && c !== undefined && c !== '')) return;
    const linea = normLinea_(r[cols.linea]);
    const contrato = String(cols.contrato !== undefined ? (r[cols.contrato] || '') : '').trim();
    if (!linea || !/^\d+$/.test(linea)) {
      // la fila de totales no trae línea ni contrato pero sí el total vencido
      if (!contrato && num_(r[cols.vencido]) > 0 && totalArchivo === null) totalArchivo = round2_(num_(r[cols.vencido]));
      else if (contrato) sinLinea++;
      return;
    }
    const b = [num_(r[cols.b0]), num_(r[cols.b1]), num_(r[cols.b2]), num_(r[cols.b3]), num_(r[cols.b4])].map(round2_);
    const vencido = round2_(num_(r[cols.vencido]));
    if (Math.abs(b.reduce((s, x) => s + x, 0) - vencido) > 0.05) descuadre++;
    const prod = [cols.producto !== undefined ? r[cols.producto] : '', cols.sub !== undefined ? r[cols.sub] : ''].map(x => String(x || '').trim()).filter(Boolean).join(' ');
    dataRows.push([linea, String(cols.cliente !== undefined ? (r[cols.cliente] || '') : '').trim().replace(/\.0+$/, ''),
      String(r[cols.nombre] || '').replace(/\s+/g, ' ').trim(), contrato, prod,
      String(cols.moneda !== undefined ? (r[cols.moneda] || 'MXN') : 'MXN').trim().toUpperCase() || 'MXN',
      b[0], b[1], b[2], b[3], b[4], vencido, Math.max(0, Math.round(num_(r[cols.dias])))]);
  });
  if (!dataRows.length) return { ok: false, error: 'Rep 11: no encontré filas de datos con línea de crédito.' };
  const control = round2_(dataRows.reduce((s, r) => s + r[REP11.VENCIDO], 0));
  if (sinLinea) avisos.push({ nivel: 'warn', texto: sinLinea + ' fila(s) con contrato pero sin línea de crédito; se ignoraron.' });
  if (descuadre) avisos.push({ nivel: 'warn', texto: descuadre + ' fila(s) donde los rangos no suman el total vencido.' });
  if (totalArchivo !== null && Math.abs(totalArchivo - control) > 0.05) avisos.push({ nivel: 'warn', texto: 'La fila de totales del archivo dice ' + totalArchivo + ' y las filas suman ' + control + '. Revisa que el archivo esté completo.' });
  return { ok: true, allRows: [REP11_HEADERS].concat(dataRows), dataRows: dataRows, control: control, totalArchivo: totalArchivo, avisos: avisos };
}

function asegurarCacheRep11_() {
  const ss = spreadsheet_();
  let sh = ss.getSheetByName(SHEETS.CACHE_REP11);
  if (sh) return sh;
  const rep = [];
  sh = asegurarHoja_(ss, SHEETS.CACHE_REP11, 'CACHE — ÚLTIMO REP 11 CARGADO (antigüedad de saldos)', REP11_HEADERS, 4, rep);
  return sh;
}

function asegurarHistRep11_() {
  const ss = spreadsheet_();
  let sh = ss.getSheetByName(SHEETS.HIST_REP11);
  if (sh) return sh;
  sh = ss.insertSheet(SHEETS.HIST_REP11);
  sh.getRange(1, 1, 1, HIST_REP11_HEADERS.length).setValues([HIST_REP11_HEADERS]);
  formatoEncabezado_(sh, 1, HIST_REP11_HEADERS.length);
  sh.setFrozenRows(1);
  return sh;
}

/** Revisa el archivo antes de guardarlo. */
function validarRep11_(rows) {
  const n = normalizarRep11Raw_(rows);
  if (!n.ok) return n;
  const lineas = new Set(n.dataRows.map(r => r[REP11.LINEA]));
  const monedas = {}; n.dataRows.forEach(r => monedas[r[REP11.MONEDA]] = (monedas[r[REP11.MONEDA]] || 0) + 1);
  const avisos = n.avisos.slice();
  if (Object.keys(monedas).length === 1 && monedas.MXN) avisos.push({ nivel: 'info', texto: 'Este Rep 11 solo trae pesos (MXN). Si hay clientes con dólares vencidos, revisa que el reporte los incluya.' });
  const max = n.dataRows.reduce((m, r) => Math.max(m, r[REP11.DIAS]), 0);
  return { ok: true, tipo: 'rep11', filas: n.dataRows.length, lineas: lineas.size, clientes: new Set(n.dataRows.map(r => r[REP11.NUM_CLIENTE])).size,
           monedas: monedas, control: n.control, maxDias: max, avisos: avisos, fechaSugerida: addDays_(hoyKey_(), 1) };
}

/** Guarda el Rep 11 (reemplaza el anterior en Cache_Rep11 y suma una foto al histórico). */
function guardarRep11_(rows, meta) {
  const n = normalizarRep11Raw_(rows);
  if (!n.ok) return n;
  const F = String((meta && meta.fechaReporte) || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(F)) return { ok: false, error: 'Indica la fecha del reporte (la fecha de corte con la que lo descargaste).' };
  const hoy = hoyKey_(), d = diffDays_(hoy, F);
  if (d < -40 || d > 7) return { ok: false, error: 'Esa fecha de reporte (' + fechaDMA_(F) + ') no parece correcta: debe estar cerca de hoy (normalmente mañana).' };
  const sh = asegurarCacheRep11_();
  const usuario = usuarioActual_().email, ahora = ahoraMX_();
  const corteId = 'R11-' + ahora.replace(/[-: ]/g, '').slice(0, 14) + '-' + Math.floor(Math.random() * 1679616).toString(36).padStart(4, '0');
  const archivo = String((meta && meta.archivo) || '');
  const last = sh.getLastRow();
  if (last > 4) sh.getRange(5, 1, last - 4, sh.getMaxColumns()).clearContent();
  const nc = REP11_HEADERS.length;
  sh.getRange(4, 1, 1, nc).setValues([REP11_HEADERS]);
  sh.getRange(5, 1, n.dataRows.length, nc).setValues(filasSeguras_(n.dataRows));
  sh.getRange(5, 1, n.dataRows.length, 1).setNumberFormat('@').setValues(n.dataRows.map(r => [r[0]]));
  sh.getRange(5, REP11.B0 + 1, n.dataRows.length, 6).setNumberFormat('#,##0.00');
  sh.getRange(2, 1, 1, 10).setValues([['Fecha de carga:', "'" + ahora, 'Cargado por:', usuario, 'Corte:', corteId, 'Archivo:', archivo, 'Fecha del reporte:', "'" + F]]);
  sh.getRange(2, 1, 1, 10).setFontFamily('Arial').setFontSize(10);
  [1, 3, 5, 7, 9].forEach(c => sh.getRange(2, c).setFontWeight('bold'));
  registrarCorte_('Rep11', corteId, ahora, usuario, archivo, n.dataRows.length, F, F, F, n.control);
  guardarHistoricoRep11_(corteId, F, n.dataRows);
  return { ok: true, tipo: 'rep11', corteId: corteId, filas: n.dataRows.length, lineas: new Set(n.dataRows.map(r => r[0])).size, fechaReporte: F, control: n.control };
}

function guardarHistoricoRep11_(corteId, F, filas) {
  try {
    const sh = asegurarHistRep11_();
    const out = filasSeguras_(filas.map(r => [corteId, F, r[0], r[1], r[2], r[3], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12]]));
    if (!out.length) return 0;
    const r = Math.max(sh.getLastRow(), 1) + 1;
    sh.getRange(r, 1, out.length, out[0].length).setValues(out);
    sh.getRange(r, 2, out.length, 1).setNumberFormat('@').setValues(out.map(() => [F]));
    sh.getRange(r, 3, out.length, 1).setNumberFormat('@').setValues(out.map(x => [x[2]]));
    return out.length;
  } catch (e) { logErr_('histórico Rep11', e); return 0; }
}

/** Rep 11 cargado: { cargado, corte{fechaReporte, fechaCarga, usuario, archivo, corteId}, filas }. */
function leerRep11_() {
  const sh = spreadsheet_().getSheetByName(SHEETS.CACHE_REP11);
  if (!sh || sh.getLastRow() < 5) return { cargado: false, filas: [] };
  const m = leerCorteMeta_(sh);
  const F = String(m.rango || '').replace(/^'/, '').slice(0, 10);
  if (!m.cargado || !/^\d{4}-\d{2}-\d{2}$/.test(F)) return { cargado: false, filas: [] };
  const filas = leerCache_(sh, REP11_HEADERS.length).map(r => [normLinea_(r[0]), String(r[1] || ''), String(r[2] || ''), String(r[3] || ''), String(r[4] || ''), String(r[5] || 'MXN'),
    num_(r[6]), num_(r[7]), num_(r[8]), num_(r[9]), num_(r[10]), num_(r[11]), Math.round(num_(r[12]))]).filter(r => r[0]);
  return { cargado: true, corte: { fechaReporte: F, fechaCarga: m.fechaHora, usuario: m.usuario, archivo: m.archivo, corteId: m.corteId }, filas: filas };
}

/** Une los contratos de cada línea: días vencido = el del contrato más viejo; los montos se suman por rango. */
function lineasRep11_(filas) {
  const m = new Map();
  filas.forEach(r => {
    let e = m.get(r[REP11.LINEA]);
    if (!e) { e = { linea: r[REP11.LINEA], numCliente: r[REP11.NUM_CLIENTE], cliente: r[REP11.CLIENTE], moneda: r[REP11.MONEDA], contratos: 0, b: [0, 0, 0, 0, 0], vencido: 0, dias: 0, detalle: [] }; m.set(e.linea, e); }
    e.contratos++;
    for (let i = 0; i < 5; i++) e.b[i] += r[REP11.B0 + i];
    e.vencido += r[REP11.VENCIDO];
    if (r[REP11.DIAS] > e.dias) e.dias = r[REP11.DIAS];
    e.detalle.push({ contrato: r[REP11.CONTRATO], producto: r[REP11.PRODUCTO], b: [r[6], r[7], r[8], r[9], r[10]], vencido: r[REP11.VENCIDO], dias: r[REP11.DIAS] });
  });
  const out = Array.from(m.values());
  out.forEach(e => { e.b = e.b.map(round2_); e.vencido = round2_(e.vencido); e.rango = rangoDeDias_(e.dias).k; });
  return out;
}

// ─── Bitácora de seguimiento ───────────────────────────────────────────────
// A ID | B Fecha y hora | C Usuario | D Línea | E Cliente | F Tipo | G Fecha (pago o promesa) | H Monto |
// I Comentario | J Origen | K Cuota (vencimiento) | L Estado | M Cerró | N Fecha de cierre

const SEGUIMIENTO_HEADERS = ['ID', 'Fecha y hora', 'Usuario', 'Línea', 'Cliente', 'Tipo', 'Fecha (pago o promesa)', 'Monto', 'Comentario', 'Origen', 'Cuota (vencimiento)', 'Estado', 'Cerró', 'Fecha de cierre'];
const TIPOS_SEG = {
  PAGO: 'Pagó',
  NO_PAGO: 'No pagó',
  PROMESA: 'Promesa de pago',
  CONTACTO: 'Se habló con el cliente',
  SIN_RESPUESTA: 'No contesta',
  ACUERDO: 'Acuerdo o convenio',
  NOTA: 'Nota'
};

function asegurarHojaSeguimiento_() {
  const ss = spreadsheet_();
  let sh = ss.getSheetByName(SHEETS.SEGUIMIENTO);
  if (sh) return sh;
  sh = ss.insertSheet(SHEETS.SEGUIMIENTO);
  sh.getRange(1, 1, 1, SEGUIMIENTO_HEADERS.length).setValues([SEGUIMIENTO_HEADERS]);
  formatoEncabezado_(sh, 1, SEGUIMIENTO_HEADERS.length);
  sh.setFrozenRows(1);
  for (let c = 1; c <= SEGUIMIENTO_HEADERS.length; c++) sh.setColumnWidth(c, c === 5 || c === 9 ? 240 : 125);
  return sh;
}

function leerSeguimiento_() {
  const sh = spreadsheet_().getSheetByName(SHEETS.SEGUIMIENTO);
  if (!sh || sh.getLastRow() < 2) return [];
  const f = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm') : String(v || '');
  return sh.getRange(2, 1, sh.getLastRow() - 1, SEGUIMIENTO_HEADERS.length).getValues().map((r, i) => ({
    fila: i + 2, id: String(r[0] || ''), fecha: f(r[1]), usuario: String(r[2] || ''), linea: normLinea_(r[3]), cliente: String(r[4] || ''),
    tipo: String(r[5] || ''), tipoTxt: TIPOS_SEG[String(r[5] || '')] || String(r[5] || ''), fechaRef: fechaKeyDeHoja_(r[6]) || '',
    monto: r[7] === '' ? null : num_(r[7]), comentario: String(r[8] || ''), origen: String(r[9] || ''), cuota: fechaKeyDeHoja_(r[10]) || '',
    estado: String(r[11] || ''), cerro: String(r[12] || ''), fechaCierre: f(r[13])
  })).filter(x => x.id);
}

/**
 * Agrega una anotación. reg = { linea, cliente, tipo, fechaRef, monto, comentario, origen, cuota }.
 * Un pago cierra las promesas abiertas de la línea (cumplidas); una promesa nueva reprograma la anterior.
 */
function agregarSeguimiento_(reg, usuario) { return agregarSeguimientos_([reg], usuario)[0]; }

/**
 * Agrega varias anotaciones de una vez (una sola lectura y una sola escritura de la hoja). Un pago cierra las
 * promesas abiertas de su línea; una promesa nueva deja las anteriores como reprogramadas. Devuelve los IDs.
 */
function agregarSeguimientos_(regs, usuario) {
  if (!regs.length) return [];
  const sh = asegurarHojaSeguimiento_();
  const ahora = new Date(), todos = leerSeguimiento_(), usados = new Set(todos.map(x => x.id));
  const sello = 'SG-' + Utilities.formatDate(ahora, TZ, 'yyyyMMddHHmmss') + '-';
  const abiertas = new Map(), cierres = new Map(), filas = [], ids = [];
  todos.forEach(x => { if (x.tipo !== 'PROMESA' || x.estado !== 'ABIERTA') return; if (!abiertas.has(x.linea)) abiertas.set(x.linea, []); abiertas.get(x.linea).push(estado => cierres.set(x.fila, estado)); });
  regs.forEach((reg, n) => {
    let id; let v = 0;
    do { id = sello + (10 + n + (v++)) + Math.floor(Math.random() * 90 + 10); } while (usados.has(id));
    usados.add(id); ids.push(id);
    const linea = normLinea_(reg.linea);
    const fila = [id, ahora, usuario, linea, reg.cliente || '', reg.tipo, reg.fechaRef ? fechaDeKey_(reg.fechaRef) : '', reg.monto === null || reg.monto === undefined || reg.monto === '' ? '' : num_(reg.monto),
      String(reg.comentario || '').trim(), reg.origen || 'Bitácora', reg.cuota ? fechaDeKey_(reg.cuota) : '', reg.tipo === 'PROMESA' ? 'ABIERTA' : '', '', ''];
    if (reg.tipo === 'PAGO' || reg.tipo === 'PROMESA') {
      (abiertas.get(linea) || []).forEach(cerrar => cerrar(reg.tipo === 'PAGO' ? 'CUMPLIDA' : 'REPROGRAMADA'));
      abiertas.set(linea, reg.tipo === 'PROMESA' ? [estado => { fila[11] = estado; fila[12] = usuario; fila[13] = ahora; }] : []);
    }
    filas.push(fila);
  });
  cierres.forEach((estado, f) => { sh.getRange(f, 12, 1, 3).setValues([[estado, usuario, ahora]]); sh.getRange(f, 14).setNumberFormat('yyyy-mm-dd hh:mm'); });
  const r = Math.max(sh.getLastRow(), 1) + 1, m = filas.length;
  sh.getRange(r, 4, m, 1).setNumberFormat('@');
  sh.getRange(r, 1, m, SEGUIMIENTO_HEADERS.length).setValues(filasSeguras_(filas));
  sh.getRange(r, 2, m, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  sh.getRange(r, 7, m, 1).setNumberFormat('dd/mm/yyyy');
  sh.getRange(r, 8, m, 1).setNumberFormat('$#,##0.00');
  sh.getRange(r, 11, m, 1).setNumberFormat('dd/mm/yyyy');
  sh.getRange(r, 14, m, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  return ids;
}

/** Si se restaura un aviso descartado, lo que se anotó por ese descarte se anula. */
function anularSeguimientoDeDescarte_(idDescarte, usuario) {
  try {
    const sh = spreadsheet_().getSheetByName(SHEETS.SEGUIMIENTO);
    if (!sh) return 0;
    let n = 0;
    leerSeguimiento_().forEach(x => {
      if (x.origen === 'Descarte ' + idDescarte && x.estado !== 'ANULADA') { sh.getRange(x.fila, 12, 1, 3).setValues([['ANULADA', usuario, new Date()]]); sh.getRange(x.fila, 14).setNumberFormat('yyyy-mm-dd hh:mm'); n++; }
    });
    return n;
  } catch (e) { logErr_('anular seguimiento', e); return 0; }
}

/**
 * Los avisos que se decidió NO enviar (por cualquier motivo) también forman parte del seguimiento.
 * Los de "ya pagó" y "promesa" ya quedan anotados como pago/promesa, así que aquí no se repiten.
 */
function descartesComoAnotaciones_(linea) {
  let d = [];
  try { d = leerDescartes_(); } catch (e) { logErr_('descartes en seguimiento', e); return []; }
  return d.filter(x => x.motivo !== 'PAGADO' && x.motivo !== 'ACUERDO' && (!linea || x.linea === linea)).map(x => ({
    fila: 0, id: x.id, fecha: x.fecha, usuario: x.usuario, linea: x.linea, cliente: x.cliente, tipo: 'DESCARTE', tipoTxt: 'No se envió el aviso',
    fechaRef: '', monto: x.total, origen: 'Descarte', cuota: x.vencimiento, cerro: x.restauro, fechaCierre: x.fechaRestauro,
    estado: x.estado === 'ACTIVO' ? '' : 'ANULADA',
    comentario: 'No se envió el ' + (x.aviso === 'VISPERA' ? 'segundo' : 'primer') + ' aviso de la cuota del ' + (x.vencimiento ? fechaDMA_(x.vencimiento) : '—') + ': ' + x.motivoTexto + (x.detalle ? ' — ' + x.detalle : '') + (x.estado === 'ACTIVO' ? '' : ' (se restauró)')
  }));
}

// ─── Avisos enviados cuya cuota ya venció ──────────────────────────────────

/** Mapa línea → [{ venc, cliente, total, previo, vispera }] de avisos ENVIADO de los últimos días. */
function avisosEnviadosRecientes_(desdeVenc) {
  const sh = spreadsheet_().getSheetByName(SHEETS.BITACORA);
  const porKey = new Map();
  if (!sh || sh.getLastRow() < 3) return porKey;
  const filas = Math.min(sh.getLastRow() - 2, 6000), ini = sh.getLastRow() - filas + 1;
  sh.getRange(ini, 1, filas, 9).getValues().forEach(r => {
    if (String(r[7] || '') !== 'ENVIADO') return;
    const linea = normLinea_(r[3]), venc = fechaKeyDeHoja_(r[1]);
    if (!linea || !venc || venc < desdeVenc) return;
    const ts = r[0], tsKey = (Object.prototype.toString.call(ts) === '[object Date]') ? Utilities.formatDate(ts, TZ, 'yyyy-MM-dd') : fechaKeyDeHoja_(ts);
    const k = linea + '|' + venc;
    let e = porKey.get(k);
    if (String(r[2] || '') === 'POSVENC') { if (e) e.posvenc = tsKey; return; }
    if (!e) { e = { linea: linea, venc: venc, cliente: String(r[4] || ''), total: 0, previo: null, vispera: null, reenvio: null }; porKey.set(k, e); }
    const tipo = String(r[2] || '');
    e.total = num_(r[6]) || e.total;
    if (esTipoPrevio_(tipo)) { if (!e.previo || tsKey < e.previo) e.previo = tsKey; }
    else if (esTipoVispera_(tipo)) { if (!e.vispera || tsKey < e.vispera) e.vispera = tsKey; }
    else e.reenvio = tsKey;
  });
  return porKey;
}

// ─── Armado de la pantalla ─────────────────────────────────────────────────

function estadoGestion_(entradas, enRep11, hoy) {
  const validas = entradas.filter(x => x.estado !== 'ANULADA');
  const promesa = validas.filter(x => x.tipo === 'PROMESA' && x.estado === 'ABIERTA').sort((a, b) => a.fechaRef < b.fechaRef ? 1 : -1)[0] || null;
  const ultimo = validas.length ? validas[validas.length - 1] : null;
  let estado = 'SIN_GESTION';
  if (promesa) estado = promesa.fechaRef && promesa.fechaRef < hoy ? 'PROMESA_VENCIDA' : 'PROMESA';
  else if (ultimo) {
    const t = ultimo.tipo;
    estado = t === 'SIN_RESPUESTA' ? 'SIN_RESPUESTA' : t === 'NO_PAGO' ? 'NO_PAGO' : t === 'CONTACTO' ? 'CONTACTADO' : t === 'ACUERDO' ? 'ACUERDO' : t === 'PAGO' ? (enRep11 ? 'PAGO_REPORTADO' : 'PAGADO') : 'CONTACTADO';
  }
  return { estado: estado, promesa: promesa, ultimo: ultimo };
}

/** ¿Una anotación de pago cubre la cuota que vencía el día `venc`? */
function pagoCubreCuota_(p, venc) {
  if (p.tipo !== 'PAGO' || p.estado === 'ANULADA') return false;
  if (p.cuota) return p.cuota === venc;
  return !!p.fechaRef && venc <= addDays_(p.fechaRef, 3) && p.fechaRef >= addDays_(venc, -10);
}

function armarSeguimiento_() {
  const hoy = hoyKey_();
  const r11 = leerRep11_();
  const lineas = r11.cargado ? lineasRep11_(r11.filas) : [];
  const F = r11.cargado ? r11.corte.fechaReporte : null;
  const nombres = nombresCatalogo_();
  lineas.forEach(l => { l.cliente = nombres.get(l.linea) || l.cliente; });
  const mapa = new Map(lineas.map(l => [l.linea, l]));
  const seg = leerSeguimiento_();
  const porLinea = new Map();
  seg.forEach(x => { if (!x.linea) return; if (!porLinea.has(x.linea)) porLinea.set(x.linea, []); porLinea.get(x.linea).push(x); });
  const tol = Math.round(cfgNum_('SEGUIMIENTO_TOLERANCIA', 3));
  const dias = Math.round(cfgNum_('SEGUIMIENTO_DIAS', 20));
  const avisos = avisosEnviadosRecientes_(addDays_(hoy, -Math.max(dias, 60)));
  const avisosPorLinea = new Map();
  avisos.forEach(a => { if (!avisosPorLinea.has(a.linea)) avisosPorLinea.set(a.linea, []); avisosPorLinea.get(a.linea).push(a); });

  // Cobranza administrativa: cada línea del Rep 11
  const lista = lineas.map(l => {
    const ent = porLinea.get(l.linea) || [];
    const g = estadoGestion_(ent, true, hoy);
    const av = (avisosPorLinea.get(l.linea) || []).sort((a, b) => a.venc < b.venc ? 1 : -1);
    const rg = rangoDeDias_(l.dias);
    return { linea: l.linea, numCliente: l.numCliente, cliente: l.cliente, moneda: l.moneda, contratos: l.contratos, b: l.b, vencido: l.vencido, dias: l.dias,
      rango: rg.k, detalle: l.detalle, gestion: g.estado,
      ultimo: g.ultimo ? { tipo: g.ultimo.tipo, tipoTxt: g.ultimo.tipoTxt, fecha: g.ultimo.fecha, usuario: g.ultimo.usuario, comentario: g.ultimo.comentario, fechaRef: g.ultimo.fechaRef } : null,
      promesa: g.promesa ? { id: g.promesa.id, fechaRef: g.promesa.fechaRef, monto: g.promesa.monto, comentario: g.promesa.comentario } : null,
      avisado: av.length ? { cuota: av[0].venc, previo: av[0].previo, vispera: av[0].vispera, total: av[0].total } : null,
      anotaciones: ent.filter(x => x.estado !== 'ANULADA').length };
  }).sort((a, b) => b.dias - a.dias || b.vencido - a.vencido);

  // Avisados que ya debieron pagar: ¿pagaron?
  const porConfirmar = [];
  avisos.forEach(a => {
    const pago = siguienteHabil_(a.venc);
    if (!(pago < hoy) || a.venc < addDays_(hoy, -dias)) return;
    const ent = porLinea.get(a.linea) || [];
    if (ent.some(p => pagoCubreCuota_(p, a.venc))) return;
    let st, l = mapa.get(a.linea) || null;
    if (!r11.cargado || F <= pago) st = 'SIN_REP11';
    else if (!l || l.dias + tol < diffDays_(a.venc, F)) st = 'PROBABLE_PAGO';
    else st = 'VENCIDA';
    const g = estadoGestion_(ent, !!l, hoy);
    // ¿Alguien anotó algo de ESTA cuota? (una anotación sin cuota cuenta si es de ese día de pago en adelante)
    const deCuota = ent.filter(x => x.estado !== 'ANULADA' && (x.cuota === a.venc || (!x.cuota && x.fecha.slice(0, 10) >= pago)));
    const ult = deCuota.length ? deCuota[deCuota.length - 1] : null;
    porConfirmar.push({ linea: a.linea, cliente: nombres.get(a.linea) || a.cliente || (l ? l.cliente : ''), cuota: a.venc, pagoDia: pago, total: a.total, previo: a.previo, vispera: a.vispera,
      estado: st, dias: l ? l.dias : null, rango: l ? l.rango : null, vencido: l ? l.vencido : null, moneda: l ? l.moneda : 'MXN', gestion: g.estado,
      promesaFecha: g.promesa ? g.promesa.fechaRef : null, diasDesdePago: diffDays_(pago, hoy), sinGestion: !ult,
      accion: ult ? { tipo: ult.tipo, tipoTxt: ult.tipoTxt, fecha: ult.fecha, usuario: ult.usuario, comentario: ult.comentario } : null });
  });
  porConfirmar.sort((a, b) => a.cuota < b.cuota ? -1 : a.cuota > b.cuota ? 1 : 0);

  // Promesas abiertas
  const promesas = seg.filter(x => x.tipo === 'PROMESA' && x.estado === 'ABIERTA').map(x => ({ id: x.id, linea: x.linea, cliente: nombres.get(x.linea) || x.cliente, fechaRef: x.fechaRef, monto: x.monto,
    comentario: x.comentario, usuario: x.usuario, creada: x.fecha, cuota: x.cuota, dias: x.fechaRef ? diffDays_(hoy, x.fechaRef) : null,
    enRep11: mapa.has(x.linea), vencido: mapa.has(x.linea) ? mapa.get(x.linea).vencido : null, moneda: mapa.has(x.linea) ? mapa.get(x.linea).moneda : 'MXN' }))
    .sort((a, b) => (a.fechaRef || '9999') < (b.fechaRef || '9999') ? -1 : 1);

  // Totales por rango y moneda
  const totales = {};
  lista.forEach(l => {
    const t = totales[l.moneda] = totales[l.moneda] || { lineas: 0, vencido: 0, rangos: {} };
    t.lineas++; t.vencido = round2_(t.vencido + l.vencido);
    for (let i = 0; i < 5; i++) { const r = t.rangos[RANGOS11[i].k] = t.rangos[RANGOS11[i].k] || { monto: 0, lineas: 0 }; r.monto = round2_(r.monto + l.b[i]); }
    const rr = t.rangos[l.rango] = t.rangos[l.rango] || { monto: 0, lineas: 0 }; rr.lineas++;
  });

  const bit = seg.concat(descartesComoAnotaciones_()).sort((a, b) => a.fecha < b.fecha ? -1 : a.fecha > b.fecha ? 1 : 0).slice(-300).reverse();
  const resumen = {
    porConfirmar: porConfirmar.length, avisosSinGestion: porConfirmar.filter(x => x.sinGestion).length,
    avisosSinGestionDesde: porConfirmar.filter(x => x.sinGestion).reduce((m, x) => !m || x.pagoDia < m ? x.pagoDia : m, ''), probables: porConfirmar.filter(x => x.estado === 'PROBABLE_PAGO').length,
    siguenVencidas: porConfirmar.filter(x => x.estado === 'VENCIDA').length, sinRep11: porConfirmar.filter(x => x.estado === 'SIN_REP11').length,
    promesasHoy: promesas.filter(p => p.fechaRef === hoy).length, promesasVencidas: promesas.filter(p => p.fechaRef && p.fechaRef < hoy).length,
    sinGestion: lista.filter(l => l.gestion === 'SIN_GESTION').length, lineas: lista.length
  };
  return { ok: true, hoy: hoy, rep11: r11.cargado ? { cargado: true, fechaReporte: F, fechaCarga: r11.corte.fechaCarga, usuario: r11.corte.usuario, archivo: r11.corte.archivo, alDia: diffDays_(hoy, F) >= 1, esperada: addDays_(hoy, 1) } : { cargado: false, esperada: addDays_(hoy, 1) },
    lineas: lista, porConfirmar: porConfirmar, promesas: promesas, bitacora: bit, totales: totales, resumen: resumen, tipos: TIPOS_SEG, rangos: RANGOS11, tolerancia: tol, dias: dias };
}

/** Todo lo de una línea: anotaciones, avisos y cómo ha evolucionado en el Rep 11. */
function armarSeguimientoLinea_(linea) {
  linea = normLinea_(linea);
  if (!linea) return { ok: false, error: 'Línea no válida.' };
  const hoy = hoyKey_();
  const anot = leerSeguimiento_().filter(x => x.linea === linea).concat(descartesComoAnotaciones_(linea)).sort((a, b) => a.fecha < b.fecha ? -1 : a.fecha > b.fecha ? 1 : 0).reverse();
  const hist = [];
  const sh = spreadsheet_().getSheetByName(SHEETS.HIST_REP11);
  if (sh && sh.getLastRow() >= 2) {
    const porDia = new Map();
    sh.getRange(2, 1, sh.getLastRow() - 1, HIST_REP11_HEADERS.length).getValues().forEach(r => {
      if (normLinea_(r[2]) !== linea) return;
      const f = String(r[1] || '').replace(/^'/, '').slice(0, 10); if (!f) return;
      const e = porDia.get(f) || { fecha: f, vencido: 0, dias: 0 };
      e.vencido = round2_(e.vencido + num_(r[12])); e.dias = Math.max(e.dias, Math.round(num_(r[13])));
      porDia.set(f, e);
    });
    Array.from(porDia.values()).sort((a, b) => a.fecha < b.fecha ? -1 : 1).slice(-30).forEach(x => hist.push(x));
  }
  const av = Array.from(avisosEnviadosRecientes_(addDays_(hoy, -180)).values()).filter(a => a.linea === linea).sort((a, b) => a.venc < b.venc ? 1 : -1).slice(0, 10);
  return { ok: true, linea: linea, anotaciones: anot, historialRep11: hist, avisos: av };
}

// ─── Cartera vencida: comparativo entre cortes del Rep 11 ─────────────────
// Lee el histórico (Hist_Rep11): no pide ninguna carga nueva. Compara el corte elegido contra el anterior,
// contrato por contrato, y explica el cambio de saldo de cada línea. Los importes de cada moneda van aparte.

/** Cortes guardados, uno por fecha de reporte (si se cargó dos veces el mismo día, vale el último). */
function cortesHistRep11_() {
  const sh = spreadsheet_().getSheetByName(SHEETS.HIST_REP11);
  if (!sh || sh.getLastRow() < 2) return { sh: sh, cortes: [] };
  const n = sh.getLastRow() - 1;
  const ab = sh.getRange(2, 1, n, 2).getValues();
  const porFecha = new Map();
  ab.forEach((r, i) => {
    const id = String(r[0] || ''), F = String(r[1] instanceof Date ? Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd') : r[1] || '').replace(/^'/, '').slice(0, 10);
    if (!id || !/^\d{4}-\d{2}-\d{2}$/.test(F)) return;
    const e = porFecha.get(F);
    if (!e) porFecha.set(F, { fecha: F, id: id, desde: i + 2, hasta: i + 2 });
    else if (e.id === id) e.hasta = i + 2;
    else porFecha.set(F, { fecha: F, id: id, desde: i + 2, hasta: i + 2 });   // las cargas se agregan al final: si ese día se cargó dos veces, vale la última
  });
  const cortes = Array.from(porFecha.values()).sort((a, b) => a.fecha < b.fecha ? 1 : -1);
  return { sh: sh, cortes: cortes };
}

function leerCorteHist_(sh, c) {
  if (!c) return [];
  return sh.getRange(c.desde, 1, c.hasta - c.desde + 1, HIST_REP11_HEADERS.length).getValues()
    .filter(r => String(r[0]) === c.id && normLinea_(r[2]))
    .map(r => ({ linea: normLinea_(r[2]), numCliente: String(r[3] || ''), cliente: String(r[4] || ''), contrato: String(r[5] || ''), moneda: String(r[6] || 'MXN').toUpperCase() || 'MXN',
      vencido: round2_(num_(r[12])), dias: Math.max(0, Math.round(num_(r[13]))) }));
}

/** Foto de un corte: contratos por clave y líneas agrupadas. */
function fotoCorte_(filas, diasMin) {
  const contratos = new Map(), lineas = new Map(), datos = new Map();
  let repetidos = 0;
  filas.forEach(r => {
    if (!datos.has(r.linea)) datos.set(r.linea, r);
    const k = r.linea + '|' + r.contrato;
    if (contratos.has(k)) repetidos++;
    contratos.set(k, { linea: r.linea, contrato: r.contrato, moneda: r.moneda, cent: Math.round(r.vencido * 100), dias: r.dias, cuenta: r.dias >= diasMin });
  });
  contratos.forEach(c => {
    let l = lineas.get(c.linea);
    const f = datos.get(c.linea);
    if (!l) { l = { linea: c.linea, numCliente: f.numCliente, cliente: f.cliente, moneda: c.moneda, cent: 0, dias: 0, contratos: 0, enReporte: true }; lineas.set(c.linea, l); }
    if (c.cuenta) { l.cent += c.cent; l.contratos++; if (c.dias > l.dias) l.dias = c.dias; }
  });
  return { contratos: contratos, lineas: lineas, repetidos: repetidos };
}

function armarCarteraVencida_(fecha) {
  const diasMin = Math.max(0, Math.round(cfgNum_('CARTERA_DIAS_MIN', 2)));
  const { sh, cortes } = cortesHistRep11_();
  if (!cortes.length) return { ok: true, hayDatos: false, diasMin: diasMin, cortes: [] };
  let i = cortes.findIndex(c => c.fecha === fecha); if (i < 0) i = 0;
  const sel = cortes[i], prev = cortes[i + 1] || null;
  const act = fotoCorte_(leerCorteHist_(sh, sel), diasMin), pre = prev ? fotoCorte_(leerCorteHist_(sh, prev), diasMin) : null;
  const hoy = hoyKey_();
  const comp = new Map(), ev = new Map();
  const C = linea => { let c = comp.get(linea); if (!c) { c = { nuevos: { n: 0, cent: 0 }, cruzaron: { n: 0, cent: 0 }, liquidados: { n: 0, cent: 0 }, bajaron: { n: 0, cent: 0 }, cambioImporte: { n: 0, cent: 0 } }; comp.set(linea, c); } return c; };
  const suma = (o, cent) => { o.n++; o.cent += cent; };
  act.contratos.forEach((a, k) => {
    const p = pre ? pre.contratos.get(k) : null;
    let e;
    if (!pre) e = a.cuenta ? 'CUENTA' : 'NO_CUENTA';
    else if (a.cuenta) {
      if (!p) { e = 'NUEVO'; suma(C(a.linea).nuevos, a.cent); }
      else if (!p.cuenta) { e = 'CRUZO'; suma(C(a.linea).cruzaron, a.cent); }
      else if (p.cent !== a.cent) { e = 'CAMBIO'; suma(C(a.linea).cambioImporte, a.cent - p.cent); }
      else e = 'SIN_CAMBIO';
    } else if (p && p.cuenta) { e = 'BAJO'; suma(C(a.linea).bajaron, -p.cent); }
    else e = 'NO_CUENTA';
    ev.set(k, e);
  });
  const liquidados = new Map();
  if (pre) pre.contratos.forEach((p, k) => {
    if (!act.contratos.has(k) && p.cuenta) { suma(C(p.linea).liquidados, -p.cent); if (!liquidados.has(p.linea)) liquidados.set(p.linea, []); liquidados.get(p.linea).push(p); }
  });
  const seg = new Map();
  leerSeguimiento_().forEach(x => { if (!x.linea) return; if (!seg.has(x.linea)) seg.set(x.linea, []); seg.get(x.linea).push(x); });
  const pesos = o => { const r = {}; Object.keys(o).forEach(k => r[k] = { n: o[k].n, monto: o[k].cent / 100 }); return r; };

  const nombres = nombresCatalogo_();
  const lineas = [];
  act.lineas.forEach(l => {
    if (l.contratos === 0) return;                                   // ningún contrato llega al mínimo de días
    const p = pre ? pre.lineas.get(l.linea) : null;
    const prevCuenta = p && p.contratos > 0;
    const c = comp.get(l.linea), tot = c ? Object.keys(c).reduce((s, k) => s + c[k].cent, 0) : 0;
    const previoCent = prevCuenta ? p.cent : 0;
    const g = estadoGestion_(seg.get(l.linea) || [], true, hoy);
    const detalle = [];
    act.contratos.forEach((x, k) => { if (x.linea === l.linea) detalle.push({ contrato: x.contrato, vencido: x.cent / 100, dias: x.dias, cuenta: x.cuenta, evento: ev.get(k) || '' }); });
    (liquidados.get(l.linea) || []).forEach(x => detalle.push({ contrato: x.contrato, vencido: x.cent / 100, dias: x.dias, cuenta: true, evento: 'LIQUIDADO' }));
    detalle.sort((a, b) => (a.cuenta === b.cuenta ? 0 : a.cuenta ? -1 : 1) || (a.contrato < b.contrato ? -1 : 1));
    lineas.push({
      linea: l.linea, numCliente: l.numCliente, cliente: nombres.get(l.linea) || l.cliente, moneda: l.moneda, saldo: l.cent / 100, dias: l.dias, contratos: l.contratos,
      evento: !pre ? null : prevCuenta ? 'PERMANECE' : (p ? 'CRUZO' : 'NUEVA'),
      saldoPrevio: pre ? previoCent / 100 : null, diasPrevios: prevCuenta ? p.dias : null,
      deltaSaldo: pre ? (l.cent - previoCent) / 100 : null, deltaDias: prevCuenta ? l.dias - p.dias : null,
      componentes: pre ? pesos(c || { nuevos: { n: 0, cent: 0 }, cruzaron: { n: 0, cent: 0 }, liquidados: { n: 0, cent: 0 }, bajaron: { n: 0, cent: 0 }, cambioImporte: { n: 0, cent: 0 } }) : null,
      cuadra: !pre || tot === l.cent - previoCent, gestion: g.estado,
      ultimo: g.ultimo ? { tipoTxt: g.ultimo.tipoTxt, fecha: g.ultimo.fecha, usuario: g.ultimo.usuario } : null,
      promesa: g.promesa ? { fechaRef: g.promesa.fechaRef, monto: g.promesa.monto } : null,
      detalle: detalle
    });
  });
  lineas.sort((a, b) => b.saldo - a.saldo);

  const salidas = [];
  if (pre) pre.lineas.forEach(p => {
    if (p.contratos === 0 || act.lineas.has(p.linea) && act.lineas.get(p.linea).contratos > 0) return;
    const enAct = act.lineas.get(p.linea);
    const g = estadoGestion_(seg.get(p.linea) || [], !!enAct, hoy);
    salidas.push({ linea: p.linea, numCliente: p.numCliente, cliente: nombres.get(p.linea) || p.cliente, moneda: p.moneda, saldoPrevio: p.cent / 100, diasPrevios: p.dias,
      motivo: enAct ? 'SOLO_RECIENTES' : 'NO_APARECE', gestion: g.estado, ultimo: g.ultimo ? { tipoTxt: g.ultimo.tipoTxt, fecha: g.ultimo.fecha } : null });
  });
  salidas.sort((a, b) => b.saldoPrevio - a.saldoPrevio);

  // Totales por moneda (nunca se mezclan pesos con dólares)
  const monedas = {};
  const M = m => monedas[m] = monedas[m] || { saldo: 0, lineas: 0, saldoPrevio: pre ? 0 : null, lineasPrevias: pre ? 0 : null, entradas: 0, salidas: 0, saldoSalidas: 0, cuadra: true };
  lineas.forEach(l => { const t = M(l.moneda); t.saldo = round2_(t.saldo + l.saldo); t.lineas++; if (l.evento === 'NUEVA' || l.evento === 'CRUZO') t.entradas++; if (!l.cuadra) t.cuadra = false; });
  if (pre) pre.lineas.forEach(p => { if (p.contratos > 0) { const t = M(p.moneda); t.saldoPrevio = round2_(t.saldoPrevio + p.cent / 100); t.lineasPrevias++; } });
  salidas.forEach(s => { const t = M(s.moneda); t.salidas++; t.saldoSalidas = round2_(t.saldoSalidas + s.saldoPrevio); });
  Object.keys(monedas).forEach(m => { const t = monedas[m]; t.delta = pre ? round2_(t.saldo - t.saldoPrevio) : null; });

  return {
    ok: true, hayDatos: true, hoy: hoy, diasMin: diasMin, cortes: cortes.slice(0, 40).map(c => c.fecha), sel: sel.fecha, prev: prev ? prev.fecha : null,
    monedas: monedas, lineas: lineas, salidas: salidas, repetidos: act.repetidos + (pre ? pre.repetidos : 0), sinPrevio: !pre,
    lineasEnReporte: act.lineas.size
  };
}

// ─── Descargas para auditoría ──────────────────────────────────────────────

const EXPORTE_MAX_ = 50000;

/**
 * Historial de envíos completo (las mismas columnas de la hoja Bitacora_Envios), para auditoría.
 * f = { desde, hasta } en yyyy-mm-dd; sin fechas trae todo. Solo lee; no cambia nada.
 */
function armarExporteEnvios_(f) {
  f = f || {};
  const sh = spreadsheet_().getSheetByName(SHEETS.BITACORA);
  const base = { ok: true, encabezados: BITACORA_HEADERS.slice(), filas: [], total: 0, desde: f.desde || '', hasta: f.hasta || '' };
  if (!sh || sh.getLastRow() < 3) return base;
  const esFecha = v => Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime());
  const fmtF = v => { const k = fechaKeyDeHoja_(v); return k ? fechaDMA_(k) : String(v || ''); };
  const vals = sh.getRange(3, 1, sh.getLastRow() - 2, BITACORA_COLS).getValues();
  const filas = [];
  vals.forEach(r => {
    if (r.every(c => c === '' || c === null)) return;
    const dia = esFecha(r[0]) ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd') : '';
    if (f.desde && (!dia || dia < f.desde)) return;
    if (f.hasta && (!dia || dia > f.hasta)) return;
    filas.push([esFecha(r[0]) ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd HH:mm:ss') : String(r[0] || ''), fmtF(r[1]), String(r[2] || ''), String(normLinea_(r[3]) || ''), String(r[4] || ''), String(r[5] || ''),
      r[6] === '' ? '' : num_(r[6]), String(r[7] || ''), String(r[8] || ''), String(r[9] || ''), String(r[10] || ''), String(r[11] || ''), String(r[12] || ''), r[13] === '' ? '' : r[13],
      r[14] === '' ? '' : num_(r[14]), r[15] === '' ? '' : num_(r[15]), r[16] === '' ? '' : num_(r[16]), String(r[17] || ''), String(r[18] || ''), fmtF(r[19])]);
  });
  base.total = filas.length;
  if (filas.length > EXPORTE_MAX_) return { ok: false, error: 'Son ' + filas.length + ' registros, demasiados para una sola descarga. Elige un periodo más corto.' };
  base.filas = filas;
  return base;
}

/** Todo lo anotado en el seguimiento (pagos, promesas, llamadas y avisos que no se enviaron). */
function armarExporteSeguimiento_(f) {
  f = f || {};
  const todo = leerSeguimiento_().concat(descartesComoAnotaciones_()).sort((a, b) => a.fecha < b.fecha ? -1 : a.fecha > b.fecha ? 1 : 0);
  const d = k => k ? fechaDMA_(k) : '';
  const filas = todo.filter(x => (!f.desde || x.fecha.slice(0, 10) >= f.desde) && (!f.hasta || x.fecha.slice(0, 10) <= f.hasta)).map(x => [
    x.fecha, x.usuario, x.linea || '', x.cliente, x.tipoTxt, d(x.fechaRef), x.monto === null || x.monto === undefined ? '' : x.monto, x.comentario, x.origen,
    d(x.cuota), x.estado === 'ANULADA' ? 'Anulada' : x.estado, x.cerro, x.fechaCierre, x.id]);
  if (filas.length > EXPORTE_MAX_) return { ok: false, error: 'Son ' + filas.length + ' registros, demasiados para una sola descarga. Elige un periodo más corto.' };
  return { ok: true, encabezados: ['Fecha y hora', 'Usuario', 'Línea', 'Cliente', 'Acción', 'Fecha (pago o promesa)', 'Monto', 'Comentario', 'Origen', 'Cuota (vencimiento)', 'Estado', 'Cerró', 'Fecha de cierre', 'ID'], filas: filas, total: filas.length, desde: f.desde || '', hasta: f.hasta || '' };
}

// ─── Chat: seguimiento de cobranza (12:00) ─────────────────────────────────

function textoSeguimientoChat_() {
  const s = armarSeguimiento_();
  const hoy = s.hoy, $ = (n, m) => formatearMoney_(n, m || 'MXN') + ((m || 'MXN') === 'MXN' ? ' MXN' : '');
  const L = [], MAX = 6;
  const cola = (n, k) => n > k ? ['… y ' + (n - k) + ' más en la plataforma.'] : [];
  const prHoy = s.promesas.filter(p => p.fechaRef === hoy), prVenc = s.promesas.filter(p => p.fechaRef && p.fechaRef < hoy);
  if (prHoy.length) {
    L.push('*Prometieron pagar hoy* (' + prHoy.length + ')');
    prHoy.slice(0, MAX).forEach(p => L.push('• ' + p.cliente + ' · línea ' + p.linea + (p.monto ? ' — ' + $(p.monto) : '') + (p.comentario ? ' · ' + p.comentario : '')));
    cola(prHoy.length, MAX).forEach(x => L.push(x)); L.push('');
  }
  if (prVenc.length) {
    L.push('*Ya pasó la fecha prometida y no se ha cerrado* (' + prVenc.length + ')');
    prVenc.slice(0, MAX).forEach(p => L.push('• ' + p.cliente + ' · línea ' + p.linea + ' — prometió el ' + fechaChat_(p.fechaRef) + (p.enRep11 && p.vencido ? ' · sigue vencido ' + $(p.vencido, p.moneda) : '')));
    cola(prVenc.length, MAX).forEach(x => L.push(x)); L.push('');
  }
  const sinG0 = s.porConfirmar.filter(x => x.sinGestion).sort((x, y) => x.pagoDia < y.pagoDia ? 1 : x.pagoDia > y.pagoDia ? -1 : 0);
  if (sinG0.length) {
    const cuando = x => x.diasDesdePago <= 1 ? 'venció ayer' : 'venció el ' + fechaChat_(x.pagoDia) + ' (hace ' + x.diasDesdePago + ' días)';
    L.push('*Venció su pago y nadie ha anotado qué pasó* (' + sinG0.length + ')');
    sinG0.slice(0, 8).forEach(x => L.push('• ' + x.cliente + ' · línea ' + x.linea + ' — ' + $(x.total, x.moneda) + ' · ' + cuando(x) + (x.estado === 'PROBABLE_PAGO' ? ' · parece que ya pagó, falta confirmarlo' : '')));
    cola(sinG0.length, 8).forEach(x => L.push(x));
    L.push('Anota qué pasó (pagó, no pagó, promesa) en Cobranza › Seguimiento.', '');
  }
  const sig = s.porConfirmar.filter(x => x.estado === 'VENCIDA' && x.gestion !== 'PROMESA' && !x.sinGestion);
  if (sig.length) {
    L.push('*Avisados que siguen sin pagar* (' + sig.length + ')');
    sig.slice().sort((a, b) => (b.dias || 0) - (a.dias || 0)).slice(0, MAX).forEach(x => L.push('• ' + x.cliente + ' · línea ' + x.linea + ' — ' + x.dias + ' días vencido' + (x.gestion === 'SIN_GESTION' ? ' · sin gestión' : '')));
    cola(sig.length, MAX).forEach(x => L.push(x)); L.push('');
  }
  const probSG = s.porConfirmar.filter(x => x.estado === 'PROBABLE_PAGO' && !x.sinGestion).length;   // los que no tienen gestión ya salieron arriba
  if (probSG) L.push('Parece que ya pagaron ' + probSG + ' cliente(s) avisados (ya no aparecen en el Rep 11). Falta confirmarlo en la plataforma.', '');
  if (s.resumen.sinRep11) L.push('Hay ' + s.resumen.sinRep11 + ' cuota(s) avisadas cuyo pago ya pasó y todavía no se sabe si pagaron: falta cargar el Rep 11 más reciente.', '');
  const sinG = s.lineas.filter(l => l.gestion === 'SIN_GESTION');
  if (sinG.length) {
    L.push('*Con saldo vencido y sin ninguna gestión anotada* (' + sinG.length + ')');
    sinG.slice(0, 5).forEach(l => L.push('• ' + l.cliente + ' · línea ' + l.linea + ' — ' + $(l.vencido, l.moneda) + ' · ' + l.dias + ' días'));
    cola(sinG.length, 5).forEach(x => L.push(x)); L.push('');
  }
  try {
    const pv = armarPosVencimiento_().items.filter(i => i.estado !== 'BLOQUEADO').length;
    if (pv) L.push('*Aviso de pago pendiente:* ' + pv + (pv === 1 ? ' cliente listo' : ' clientes listos') + ' para revisar y enviar en Cobranza › Pago pendiente.', '');
  } catch (e) { logErr_('posvencimiento en el Chat', e); }
  if (!L.filter(x => x !== '').length) return { ok: true, vacio: true, texto: '' };   // nada que dar seguimiento: no se manda nada
  if (!s.rep11.cargado) L.push('_Aún no hay un Rep 11 cargado._');
  else if (!s.rep11.alDia) L.push('_El Rep 11 cargado es del ' + fechaChat_(s.rep11.fechaReporte) + '. Cárgalo con fecha de mañana para tener los días vencidos de hoy._');
  if (L.length && L[L.length - 1] === '') L.pop();
  const url = urlApp_();
  const texto = ['📌 *Seguimiento de cobranza* (' + fechaChat_(hoy) + ')', ''].concat(L).concat(url ? ['', 'Detalle: ' + url] : []).join('\n');
  return { ok: true, texto: texto.length > 3900 ? texto.slice(0, 3850).replace(/\n[^\n]*$/, '') + '\n… (recortado, ve el detalle en la plataforma)' : texto, resumen: s.resumen };
}

function seguimientoChat_(manual) {
  const r = textoSeguimientoChat_();
  if (!r.ok) return r;
  if (r.vacio) return { ok: true, enviado: false, vacio: true, mensaje: 'Por ahora no hay nada que dar seguimiento.' };
  const env = chatEnviar_(r.texto, false);
  if (!env.ok) return { ok: false, error: env.error };
  return { ok: true, enviado: true };
}

/** Trigger diario (días hábiles, por omisión 12:00). */
function seguimientoCobranzaDiario() {
  if (!cfgBool_('CHAT_SEGUIMIENTO', true)) return;
  if (!esHabil_(hoyKey_()) || !webhookChat_()) return;
  try { seguimientoChat_(false); } catch (e) { logErr_('seguimiento de cobranza', e); }
}
