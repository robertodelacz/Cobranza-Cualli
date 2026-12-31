/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — Api.gs
 *  Puntos de entrada de la web app (lo que llama el front con google.script.run).
 * ═══════════════════════════════════════════════════════════════════════════
 *  Las funciones públicas devuelven siempre { ok: true, ... } o { ok: false, error }.
 */

function doGet(e) {
  try { migrarCalendarioDescargas_(); } catch (err) { console.warn('migrarCalendarioDescargas_: ' + err); }
  try { activarRevisionNoEntregados_(); } catch (err) { console.warn('activarRevisionNoEntregados_: ' + err); }
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Cobranza Preventiva · Cualli')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) { return HtmlService.createHtmlOutputFromFile(filename).getContent(); }

function envolver_(fn) {
  try { return fn(); } catch (err) {
    const msg = String(err && err.message ? err.message : err);
    const falta = msg.match(/^(\w+) is not defined/);
    if (falta) return { ok: false, codigo: 'ARCHIVO_DESACTUALIZADO', error: 'Al proyecto de Apps Script le falta la función "' + falta[1] + '": alguno de sus archivos es de una versión anterior. Revisa el aviso rojo de la parte superior para ver cuál.' };
    return { ok: false, error: msg };
  }
}

/**
 * ¿Cada archivo del proyecto es de la versión nueva? Se revisa una función "centinela" por archivo.
 * (typeof no falla aunque el nombre no exista.) Devuelve la lista de archivos que hay que reemplazar.
 */
function archivosDesactualizados_() {
  const centinelas = [
    ['Config', () => typeof cfg_ === 'function' && typeof VERSION === 'string' && !!SHEETS.TELEFONOS, 'SHEETS.TELEFONOS'],
    ['Calendario', () => typeof cargarCalendario_ === 'function', 'cargarCalendario_'],
    ['Tandas', () => typeof longitudTanda_ === 'function', 'longitudTanda_'],
    ['Datos', () => typeof nombresCatalogo_ === 'function' && String(leerDatosMaestro_).indexOf('telOriginal') > 0, 'telefonos del Maestro'],
    ['Motor', () => typeof calcularCola_ === 'function', 'calcularCola_'],
    ['Cartera', () => typeof identidadLinea_ === 'function', 'identidadLinea_'],
    ['Email', () => typeof construirCorreo_ === 'function' && typeof textoContactoCliente_ === 'function', 'textoContactoCliente_'],
    ['Sender', () => typeof previsualizar_ === 'function' && typeof opcionesRespuesta_ === 'function', 'opcionesRespuesta_'],
    ['Chat', () => typeof chatEnviar_ === 'function' && typeof vigilanteEnvios === 'function', 'vigilanteEnvios'],
    ['Setup', () => typeof inicializarV2 === 'function', 'inicializarV2'],
    ['Seguridad', () => typeof protegerHojasCriticas_ === 'function', 'protegerHojasCriticas_'],
    ['Seguimiento', () => typeof agregarSeguimientos_ === 'function', 'agregarSeguimientos_'],
    ['Importar', () => typeof aplicarImportacion === 'function', 'aplicarImportacion'],
    ['Clientes', () => typeof accionLineas_ === 'function', 'accionLineas_'],
    ['Directorio', () => typeof armarDirectorio_ === 'function', 'armarDirectorio_'],
    ['PosVencimiento', () => typeof armarPosVencimiento_ === 'function', 'armarPosVencimiento_'],
    ['Resultados', () => typeof armarResultados_ === 'function', 'armarResultados_']
  ];
  return centinelas.filter(c => { try { return !c[1](); } catch (e) { return true; } }).map(c => ({ archivo: c[0], funcion: c[2] }));
}

/** Para correr desde el editor de Apps Script: dice qué archivos faltan o son de la versión anterior. */
function verificarInstalacion() {
  const m = archivosDesactualizados_();
  const txt = m.length ? 'Archivos por reemplazar: ' + m.map(x => x.archivo + ' (falta ' + x.funcion + ')').join(', ') + '. Copia el archivo .gs del repositorio, guarda y publica una nueva versión.' : 'Todos los archivos están en la versión nueva.';
  console.log(txt);
  return txt;
}

function conCandado_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Hay otra operación en curso. Intenta de nuevo en unos segundos.');
  try { return fn(); } finally { lock.releaseLock(); }
}

// ─── ESTADO INICIAL ────────────────────────────────────────────────────────

function getEstadoInicial() {
  return envolver_(() => {
    const u = usuarioActual_();
    const ss = spreadsheet_();
    const sh1 = ss.getSheetByName(SHEETS.CACHE_REP1), sh9 = ss.getSheetByName(SHEETS.CACHE_REP9);
    let triggers = [];
    try { triggers = triggersActivos_(); } catch (e) { logErr_('triggers', e); }
    const cortes = { rep1: sh1 ? leerCorteMeta_(sh1) : { cargado: false }, rep9: sh9 ? leerCorteMeta_(sh9) : { cargado: false } };
    const cubre = maxFechaRep1_(sh1);
    const fr = calcularFrescura_(cortes.rep1, cortes.rep9, hoyKey_(), longitudTanda_(), cubre);
    ['rep1', 'rep9'].forEach(k => { if (cortes[k].cargado) { cortes[k].edad = fr[k].edad; cortes[k].max = fr[k].max; cortes[k].ok = fr[k].ok; } });
    if (cortes.rep1.cargado) { cortes.rep1.cubreHasta = cubre; cortes.rep1.cubreEnviosHasta = fr.rep1.hasta === undefined ? null : fr.rep1.hasta; }
    return {
      ok: true, version: VERSION,
      usuario: u, permisos: Object.keys(PERMISOS).filter(p => puede_(p)),
      tanda: estadoTanda_(cortes),
      cortes: cortes,
      chatConfigurado: !!webhookChat_(), triggers: triggers,
      horariosFaltantes: triggersFaltantes_(triggers), sinContactoCliente: sinRespuesta_() && !cfgStr_('CONTACTO_CLIENTES_CORREO', '') && !cfgStr_('REPLY_TO', '') && !cfgStr_('CONTACTO_CLIENTES_TELEFONO', ''),
      correosPausados: !cfgBool_('CORREOS_ACTIVOS', true),
      modoPrueba: cfgBool_('MODO_PRUEBA', false), fechaSimulada: fechaSimulada_(), permiteReportesViejos: permitirViejos_(),
      inicializado: !!(sh1 && sh9 && ss.getSheetByName(SHEETS.CORTES)),
      archivosDesactualizados: archivosDesactualizados_()
    };
  });
}

// ─── CARGA DE REPORTES ─────────────────────────────────────────────────────

function validarReporte(tipo, rows, meta) {
  return envolver_(() => {
    requerir_('cargar');
    const t = estadoTanda_();
    if (tipo === 'rep1') {
      const n = normalizarRep1Raw_(rows);
      if (!n.ok) return n;
      const v = t.ventana, hoy = t.hoy;
      const keys = n.dataRows.map(r => fechaKeyDeHoja_(r[0]));
      const validas = keys.filter(k => k);
      const porFecha = {};
      validas.forEach(k => porFecha[k] = (porFecha[k] || 0) + 1);
      const min = validas.length ? validas.reduce((a, b) => a < b ? a : b) : null;
      const max = validas.length ? validas.reduce((a, b) => a > b ? a : b) : null;
      const avisos = [];
      // Lo que ya está cargado y este archivo no cubre se conserva: la cobertura se juzga con ambos.
      const sh1c = spreadsheet_().getSheetByName(SHEETS.CACHE_REP1);
      const previas = (sh1c && min && max) ? cuotasPendientesAnteriores_(sh1c, REP1_HEADERS.length, min, max) : [];
      const kPrev = previas.map(r => fechaKeyDeHoja_(r[REP1.FECHA_VENC])).filter(Boolean).sort();
      const cobMin = kPrev.length && kPrev[0] < min ? kPrev[0] : min, cobMax = kPrev.length && kPrev[kPrev.length - 1] > max ? kPrev[kPrev.length - 1] : max;
      if (previas.length) avisos.push({ nivel: 'info', texto: 'Ya hay ' + previas.length + ' cuota(s) cargadas que vencen del ' + fechaDMA_(kPrev[0]) + ' al ' + fechaDMA_(kPrev[kPrev.length - 1]) + '; se conservan junto con las de este archivo.' });
      if (validas.length < keys.length) avisos.push({ nivel: 'warn', texto: (keys.length - validas.length) + ' fila(s) con fecha de vencimiento ilegible; se ignorarán.' });
      if (cobMax && cobMax < addDays_(v.nominalHasta, -2)) avisos.push({ nivel: 'warn', texto: 'Lo cargado llega hasta el ' + fechaDMA_(cobMax) + ' y el Rep1 de hoy necesita hasta el ' + fechaDMA_(v.nominalHasta) + '. Confirma que el filtro del reporte fue el recomendado.' });
      if (cobMin && cobMin > addDays_(v.nominalDesde, 2)) avisos.push({ nivel: 'warn', texto: 'Lo cargado empieza el ' + fechaDMA_(cobMin) + ' y el Rep1 de hoy necesita desde el ' + fechaDMA_(v.nominalDesde) + '.' });
      const fuera = validas.filter(k => k < v.nominalDesde || k > v.nominalHasta).length;
      if (fuera) avisos.push({ nivel: 'info', texto: fuera + ' cuota(s) quedan fuera del rango recomendado (' + fechaDMA_(v.nominalDesde) + ' a ' + fechaDMA_(v.nominalHasta) + ').' });
      const hoyOAntes = validas.filter(k => siguienteHabil_(k) <= hoy).length;
      if (hoyOAntes) avisos.push({ nivel: 'info', texto: hoyOAntes + ' cuota(s) vencen hoy o antes: no reciben aviso preventivo.' });
      const lineas = n.dataRows.map(r => normLinea_(r[1]));
      const repetidas = lineas.length - new Set(lineas).size;
      if (repetidas) avisos.push({ nivel: 'info', texto: repetidas + ' línea(s) tienen más de una cuota en el archivo; el saldo vencido se cobra solo en la primera.' });
      const monedas = {};
      n.dataRows.forEach(r => monedas[r[8]] = (monedas[r[8]] || 0) + 1);
      return {
        ok: true, tipo: 'rep1', filas: n.dataRows.length, fechaMin: min, fechaMax: max,
        porFecha: Object.keys(porFecha).sort().map(k => ({ fecha: k, habil: esHabil_(k), n: porFecha[k] })),
        requerido: { desde: v.nominalDesde, hasta: v.nominalHasta }, monedas: monedas, avisos: avisos,
        control: round2_(n.dataRows.reduce((s, r) => s + num_(r[7]), 0)), normalizadas: n.allRows.length
      };
    }
    if (tipo === 'rep9') {
      const n = validarRep9Raw_(rows);
      if (!n.ok) return n;
      const avisos = [];
      const lineas = new Set(n.dataRows.map(r => normLinea_(r[0])));
      const sh1 = spreadsheet_().getSheetByName(SHEETS.CACHE_REP1);
      if (sh1 && sh1.getLastRow() >= 5) {
        const faltan = leerCache_(sh1, 9).map(r => normLinea_(r[1])).filter(l => l && !lineas.has(l));
        if (faltan.length) avisos.push({ nivel: 'warn', texto: faltan.length + ' línea(s) del Rep1 cargado no están en este Rep9: ' + Array.from(new Set(faltan)).slice(0, 8).join(', ') + (faltan.length > 8 ? '…' : '') + '.' });
      }
      const monedas = {};
      n.dataRows.forEach(r => { const m = String(r[3] || '—').trim().toUpperCase(); monedas[m] = (monedas[m] || 0) + 1; });
      if (Object.keys(monedas).length === 1 && monedas.MXN) avisos.push({ nivel: 'info', texto: 'Este Rep9 sólo trae líneas en MXN. Si tienes créditos en USD, revisa que el reporte los incluya.' });
      return { ok: true, tipo: 'rep9', filas: n.dataRows.length, monedas: monedas, avisos: avisos,
               control: round2_(n.dataRows.reduce((s, r) => s + num_(r[27]), 0)) };
    }
    return { ok: false, error: 'Tipo de reporte desconocido.' };
  });
}

function guardarReporte(tipo, rows, meta) {
  return envolver_(() => {
    requerir_('cargar');
    return conCandado_(() => {
      let filas;
      if (tipo === 'rep1') { const n = normalizarRep1Raw_(rows); if (!n.ok) return n; filas = n.allRows; }
      else if (tipo === 'rep9') { const n = validarRep9Raw_(rows); if (!n.ok) return n; filas = n.allRows; }
      else return { ok: false, error: 'Tipo de reporte desconocido.' };
      const r = guardarCache_(tipo, filas, meta || {});
      if (r.ok) invalidarConfig_();
      return r;
    });
  });
}

// ─── COLA, VISTA PREVIA Y ENVÍO ────────────────────────────────────────────

function getCola() {
  return envolver_(() => {
    requerir_('ver');
    const c = calcularCola_();
    if (c.ok) { c.tanda = estadoTanda_(); c.ventana = ventanaContacto_(); c.envioAuto = envioAutomaticoListo_(); c.horaAuto = Math.round(cfgNum_('HORA_ENVIO_AUTOMATICO', 10)); }
    return c;
  });
}

function previsualizarAviso(key) { return envolver_(() => { requerir_('ver'); return previsualizar_(String(key)); }); }

/** opts: { confirmarRevision: boolean }. El front envía en bloques de ~12 llaves. */
function enviarAvisos(keys, opts) {
  return envolver_(() => {
    requerir_('enviar');
    if (!Array.isArray(keys) || !keys.length) return { ok: false, error: 'No hay cuotas seleccionadas.' };
    if (keys.length > 40) return { ok: false, error: 'Envía como máximo 40 cuotas por llamada.' };
    return ejecutarEnvios_(keys.map(String), { origen: 'MANUAL', confirmarRevision: !!(opts && opts.confirmarRevision) });
  });
}

function reenviarAviso(key, motivo) {
  return envolver_(() => {
    requerir_('enviar');
    const m = String(motivo || '').trim();
    if (m.length < 5) return { ok: false, error: 'Escribe el motivo del reenvío (mínimo 5 caracteres).' };
    return ejecutarEnvios_([String(key)], { origen: 'REENVIO', motivo: m });
  });
}

function resumenEnChat(res, bloqueadas) {
  return envolver_(() => {
    requerir_('enviar');
    return chatResumenEnvio_(res || {}, new Array(Number(bloqueadas) || 0), 'manual');
  });
}

// ─── BITÁCORA ──────────────────────────────────────────────────────────────

function getBitacora(f) {
  return envolver_(() => {
    requerir_('ver');
    f = f || {};
    let regs = bitacoraRegistros_(Math.max(50, Math.min(2000, Number(f.limite) || 400)));
    if (f.status) regs = regs.filter(x => x.status === f.status);
    if (f.texto) { const q = String(f.texto).toLowerCase(); regs = regs.filter(x => (x.linea + ' ' + x.cliente + ' ' + x.correos).toLowerCase().indexOf(q) >= 0); }
    if (f.desde) regs = regs.filter(x => x.timestamp.slice(0, 10) >= f.desde);
    let ne = null; try { ne = estadoNoEntregados_(); } catch (e) {}
    return { ok: true, registros: regs.reverse(), noEntregados: ne };
  });
}

// ─── AJUSTES DE SALDO ──────────────────────────────────────────────────────

function getAjustes() {
  return envolver_(() => {
    requerir_('ver');
    const sh9 = spreadsheet_().getSheetByName(SHEETS.CACHE_REP9);
    const corte9 = sh9 ? leerCorteMeta_(sh9).corteId : '';
    const lista = leerAjustes_().reverse().slice(0, 300).map(a => Object.assign({ vigente: a.corte9 === corte9 && (a.estado === 'ACTIVO' || a.estado === 'PENDIENTE') }, a));
    const u = usuarioActual_();
    return { ok: true, ajustes: lista, corteRep9: corte9, umbral: cfgNum_('UMBRAL_AJUSTE_APROBACION', 50000), conAprobacion: !!cfgStr_('APROBADORES', ''), yo: u.email };
  });
}

function crearAjuste(a) {
  return envolver_(() => {
    requerir_('ajustar');
    const linea = normLinea_(a && a.linea);
    const motivo = String((a && a.motivo) || '').trim();
    const tipo = String((a && a.tipo) || '');
    if (!linea) return { ok: false, error: 'Indica la línea de crédito.' };
    if (['PAGO_APLICADO', 'DISPOSICION', 'CORRECCION'].indexOf(tipo) < 0) return { ok: false, error: 'Elige el tipo de ajuste.' };
    if (motivo.length < 8) return { ok: false, error: 'Escribe el motivo con un poco más de detalle (mínimo 8 caracteres).' };
    let monto = num_(a.monto);
    if (!monto) return { ok: false, error: 'El monto debe ser distinto de cero.' };
    if (tipo === 'PAGO_APLICADO') monto = -Math.abs(monto);
    if (tipo === 'DISPOSICION') monto = Math.abs(monto);
    const sh9 = spreadsheet_().getSheetByName(SHEETS.CACHE_REP9);
    const corte9 = sh9 ? leerCorteMeta_(sh9).corteId : '';
    if (!corte9) return { ok: false, error: 'Primero carga un Rep9: el ajuste se liga a ese corte.' };
    const existe = sh9 && leerCache_(sh9, 1).some(r => normLinea_(r[0]) === linea);
    if (!existe) return { ok: false, error: 'La línea ' + linea + ' no está en el Rep9 cargado.' };
    const venc = a.vencimiento ? fechaKeyDeHoja_(a.vencimiento) : '';
    const aprobadores = cfgStr_('APROBADORES', '');
    const pendiente = !!aprobadores && Math.abs(monto) >= cfgNum_('UMBRAL_AJUSTE_APROBACION', 50000);
    const u = usuarioActual_();
    return conCandado_(() => {
      const sh = spreadsheet_().getSheetByName(SHEETS.AJUSTES);
      if (!sh) return { ok: false, error: 'Falta la hoja Ajustes. Ejecuta inicializarV2().' };
      const id = 'AJ-' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + '-' + Math.floor(Math.random() * 900 + 100);
      const r = Math.max(sh.getLastRow(), 1) + 1;
      sh.getRange(r, 1, 1, 12).setValues(filasSeguras_([[id, new Date(), u.email, linea, venc ? fechaDeKey_(venc) : '', tipo, monto, motivo, pendiente ? 'PENDIENTE' : 'ACTIVO', corte9, '', '']]));
      sh.getRange(r, 2).setNumberFormat('yyyy-mm-dd hh:mm'); sh.getRange(r, 5).setNumberFormat('dd/mm/yyyy'); sh.getRange(r, 7).setNumberFormat('$#,##0.00');
      return { ok: true, id: id, estado: pendiente ? 'PENDIENTE' : 'ACTIVO', monto: monto };
    });
  });
}

/**
 * Descarta avisos que hoy tocaba enviar: dejan de aparecer como pendientes y no salen solos ni a mano.
 * Queda registrado quién, cuándo y por qué, y se puede restaurar.
 */
function descartarAvisos(keys, motivo, detalle, fecha) {
  return envolver_(() => {
    requerir_('enviar');
    const lista = (Array.isArray(keys) ? keys : []).map(String).filter(Boolean);
    const cod = String(motivo || '');
    const txt = String(detalle || '').trim();
    if (!lista.length) return { ok: false, error: 'Elige al menos un aviso para descartar.' };
    if (!MOTIVOS_DESCARTE[cod]) return { ok: false, error: 'Elige el motivo del descarte.' };
    if (cod === 'OTRO' && txt.length < 8) return { ok: false, error: 'Cuéntanos el motivo con un poco más de detalle (mínimo 8 caracteres).' };
    // Si ya pagó: qué día pagó. Si hay promesa: qué día prometió pagar (se alerta por Chat y queda en Seguimiento).
    const fechaRef = String(fecha || '').trim(), hoy = hoyKey_();
    if (cod === 'PAGADO' || cod === 'ACUERDO') {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(fechaRef)) return { ok: false, error: cod === 'PAGADO' ? 'Indica el día en que el cliente pagó.' : 'Indica el día en que el cliente prometió pagar.' };
      if (cod === 'PAGADO' && fechaRef > hoy) return { ok: false, error: 'El día de pago no puede ser una fecha futura.' };
      if (cod === 'ACUERDO' && fechaRef < hoy) return { ok: false, error: 'La fecha prometida no puede ser anterior a hoy. Si ya pasó, elige "El cliente ya pagó" o anota el seguimiento.' };
      if (cod === 'ACUERDO' && diffDays_(hoy, fechaRef) > 365) return { ok: false, error: 'Esa fecha prometida está demasiado lejos. Revísala.' };
    }
    const u = usuarioActual_();
    return conCandado_(() => {
      const calc = calcularCola_();
      if (!calc.ok) return { ok: false, error: calc.error || 'No se pudo calcular la cola.' };
      const sh = asegurarHojaDescartes_();
      const porKey = new Map(calc.items.map(i => [i.key, i]));
      const filas = [], omitidos = [], ahora = new Date(), pendSeg = [];
      const usados = new Set(leerDescartes_().map(d => d.id));   // el ID nunca se repite aunque dos descartes caigan en el mismo segundo
      lista.forEach((k, n) => {
        const i = porKey.get(k);
        if (!i) { omitidos.push({ key: k, motivo: 'Ya no está en la cola.' }); return; }
        if (i.estado === 'DESCARTADA') { omitidos.push({ key: k, motivo: 'Ya estaba descartado.' }); return; }
        const aviso = i.accion || i.proximoAviso;
        if (!aviso) { omitidos.push({ key: k, motivo: 'Ya no tiene avisos por salir.' }); return; }
        let id;
        do { id = 'DS-' + Utilities.formatDate(ahora, TZ, 'yyyyMMddHHmmss') + '-' + (100 + n) + Math.floor(Math.random() * 90 + 10); } while (usados.has(id));
        usados.add(id);
        filas.push([id, ahora, u.email, i.linea, fechaDeKey_(i.fechaNominal), aviso, i.cliente, i.total, cod, txt, 'ACTIVO', '', '', (cod === 'PAGADO' || cod === 'ACUERDO') ? fechaDeKey_(fechaRef) : '']);
        if (cod === 'PAGADO' || cod === 'ACUERDO') pendSeg.push({ id: id, linea: i.linea, cliente: i.cliente, tipo: cod === 'PAGADO' ? 'PAGO' : 'PROMESA', fechaRef: fechaRef, cuota: i.fechaNominal, comentario: 'No se envió el ' + (aviso === 'VISPERA' ? 'segundo' : 'primer') + ' aviso (' + (cod === 'PAGADO' ? 'el cliente ya pagó' : 'hay una promesa de pago') + ')' + (txt ? ' — ' + txt : '') });
      });
      if (filas.length) {
        const r = Math.max(sh.getLastRow(), 1) + 1;
        sh.getRange(r, 1, filas.length, DESCARTES_HEADERS.length).setValues(filasSeguras_(filas));
        sh.getRange(r, 2, filas.length, 1).setNumberFormat('yyyy-mm-dd hh:mm');
        sh.getRange(r, 5, filas.length, 1).setNumberFormat('dd/mm/yyyy');
        sh.getRange(r, 8, filas.length, 1).setNumberFormat('$#,##0.00');
        sh.getRange(r, 14, filas.length, 1).setNumberFormat('dd/mm/yyyy');
      }
      // Lo que se supo del cliente (pagó o prometió pagar) también queda en la bitácora de seguimiento.
      let seguimiento = 0;
      try { seguimiento = agregarSeguimientos_(pendSeg.map(p => ({ linea: p.linea, cliente: p.cliente, tipo: p.tipo, fechaRef: p.fechaRef, cuota: p.cuota, comentario: p.comentario, origen: 'Descarte ' + p.id })), u.email).length; } catch (e) { logErr_('seguimiento desde descarte', e); }
      return { ok: true, descartados: filas.length, omitidos: omitidos, seguimiento: seguimiento };
    });
  });
}

/** Regresa un aviso descartado a la cola (si todavía le toca, vuelve a aparecer). */
function restaurarDescarte(id) {
  const r = restaurarDescartes([id]);
  if (!r.ok) return r;
  return r.restaurados ? { ok: true, id: String(id) } : { ok: false, error: 'Ese descarte ya no está activo.' };
}

/** Lo mismo para varios descartes a la vez. Los que ya no estaban activos se omiten. */
function restaurarDescartes(ids) {
  return envolver_(() => {
    requerir_('enviar');
    const u = usuarioActual_(), pedidos = new Set((Array.isArray(ids) ? ids : []).map(String).filter(Boolean));
    if (!pedidos.size) return { ok: false, error: 'Elige al menos un aviso para restaurar.' };
    return conCandado_(() => {
      const activos = leerDescartes_().filter(x => pedidos.has(x.id) && x.estado === 'ACTIVO');
      const sh = spreadsheet_().getSheetByName(SHEETS.DESCARTES);
      activos.forEach(d => {
        sh.getRange(d.fila, 11, 1, 3).setValues([['RESTAURADO', u.email, new Date()]]);
        sh.getRange(d.fila, 13).setNumberFormat('yyyy-mm-dd hh:mm');
        anularSeguimientoDeDescarte_(d.id, u.email);
      });
      return { ok: true, restaurados: activos.length, omitidos: pedidos.size - activos.length };
    });
  });
}

/** Historial de descartes (activos y restaurados), lo más reciente primero. */
function getDescartes() {
  return envolver_(() => {
    requerir_('ver');
    const todos = leerDescartes_().reverse().slice(0, 300);
    return { ok: true, descartes: todos, motivos: MOTIVOS_DESCARTE };
  });
}

function cambiarEstadoAjuste_(id, nuevo, nota) {
  const sh = spreadsheet_().getSheetByName(SHEETS.AJUSTES);
  const a = leerAjustes_().find(x => x.id === id);
  if (!a) throw new Error('No se encontró el ajuste ' + id + '.');
  const u = usuarioActual_();
  if (nuevo === 'ACTIVO') {
    if (a.estado !== 'PENDIENTE') throw new Error('El ajuste no está pendiente de aprobación.');
    if (a.usuario.toLowerCase() === u.email) throw new Error('Quien captura el ajuste no puede aprobarlo.');
    const lista = cfgStr_('APROBADORES', '').toLowerCase().split(/[,;]/).map(s => s.trim()).filter(Boolean);
    if (lista.length && lista.indexOf(u.email) < 0 && u.rol !== 'ADMIN') throw new Error('Tu cuenta no está en la lista de aprobadores.');
    sh.getRange(a.fila, 9).setValue('ACTIVO'); sh.getRange(a.fila, 11).setValue(u.email);
  } else {
    sh.getRange(a.fila, 9).setValue('ANULADO');
    sh.getRange(a.fila, 12).setValue(textoSeguro_('Anulado por ' + u.email + ' (' + ahoraMX_() + '): ' + nota));
  }
}

function aprobarAjuste(id) {
  return envolver_(() => { requerir_('aprobar'); return conCandado_(() => { cambiarEstadoAjuste_(String(id), 'ACTIVO'); return { ok: true }; }); });
}

function anularAjuste(id, motivo) {
  return envolver_(() => {
    requerir_('ajustar');
    const m = String(motivo || '').trim();
    if (m.length < 5) return { ok: false, error: 'Escribe por qué se anula (mínimo 5 caracteres).' };
    return conCandado_(() => { cambiarEstadoAjuste_(String(id), 'ANULADO', m); return { ok: true }; });
  });
}

/** Aprueba o anula varios ajustes. Cada uno se revisa por separado: los que no se puedan se devuelven con su razón. */
function resolverAjustes(ids, accion, motivo) {
  return envolver_(() => {
    const aprobar = accion === 'APROBAR', m = String(motivo || '').trim();
    if (!aprobar && accion !== 'ANULAR') return { ok: false, error: 'Acción no válida.' };
    requerir_(aprobar ? 'aprobar' : 'ajustar');
    if (!aprobar && m.length < 5) return { ok: false, error: 'Escribe por qué se anulan (mínimo 5 caracteres).' };
    const lista = Array.from(new Set((Array.isArray(ids) ? ids : []).map(String).filter(Boolean)));
    if (!lista.length) return { ok: false, error: 'Elige al menos un ajuste.' };
    return conCandado_(() => {
      const omitidos = [], estados = new Map(leerAjustes_().map(a => [a.id, a.estado])); let hechos = 0;
      lista.forEach(id => {
        try {
          if (!aprobar && ['ACTIVO', 'PENDIENTE'].indexOf(estados.get(id)) < 0) throw new Error('El ajuste ya estaba anulado.');
          cambiarEstadoAjuste_(id, aprobar ? 'ACTIVO' : 'ANULADO', m); hechos++;
        } catch (e) { omitidos.push({ id: id, motivo: String(e && e.message || e) }); }
      });
      return { ok: true, hechos: hechos, omitidos: omitidos };
    });
  });
}

// ─── ACCESOS (quién puede entrar y con qué rol) ────────────────────────────

function getUsuarios() {
  return envolver_(() => {
    requerir_('accesos');
    const u = usuarioActual_(), dueno = duenoPlataforma_();
    const lista = leerUsuarios_().filter(x => x.email !== dueno).map(x => ({ email: x.email, nombre: x.nombre, rol: x.rol, activo: x.activo, esDueno: false }));
    lista.unshift({ email: dueno, nombre: '', rol: 'ADMIN', activo: true, esDueno: true });
    const roles = Object.keys(ROLES_INFO).map(k => ({ codigo: k, nombre: ROLES_INFO[k].nombre, desc: ROLES_INFO[k].desc }));
    return { ok: true, usuarios: lista, roles: roles, yo: u.email, dominio: dueno.split('@')[1] || '' };
  });
}

/** a = { email, nombre, rol, activo }. Alta, cambio de rol, baja (activo = false) o reactivación. */
function guardarUsuario(a) {
  return envolver_(() => {
    requerir_('accesos');
    a = a || {};
    const email = String(a.email || '').trim().toLowerCase();
    const nombre = String(a.nombre || '').trim();
    const rol = String(a.rol || '').trim().toUpperCase();
    const activo = !(a.activo === false || String(a.activo).toUpperCase() === 'NO' || String(a.activo).toUpperCase() === 'FALSE');
    if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(email)) return { ok: false, error: 'Escribe un correo válido (una sola persona por vez).' };
    if (!ROLES_INFO[rol]) return { ok: false, error: 'Elige el rol de la persona.' };
    const u = usuarioActual_(), dueno = duenoPlataforma_();
    if (email === dueno) return { ok: false, error: 'Esta cuenta implementó la plataforma: siempre es Administración y no se puede cambiar ni quitar.' };
    if (email === u.email && (!activo || rol !== 'ADMIN')) return { ok: false, error: 'No puedes quitarte ni bajarte tu propio rol: pídeselo a otro administrador.' };
    return conCandado_(() => {
      const sh = asegurarHojaUsuarios_();
      const previo = leerUsuarios_().find(x => x.email === email);
      const fila = [email, nombre || (previo ? previo.nombre : ''), rol, activo ? 'SI' : 'NO', new Date(), u.email];
      let r;
      if (previo) r = previo.fila; else r = Math.max(sh.getLastRow(), 1) + 1;
      sh.getRange(r, 1, 1, 6).setValues(filasSeguras_([fila]));
      sh.getRange(r, 5).setNumberFormat('yyyy-mm-dd hh:mm');
      registrarCambio_('Accesos', '', email, previo ? previo.rol + (previo.activo ? '' : ' (sin acceso)') : '', rol + (activo ? '' : ' (sin acceso)'));
      const otroDominio = dueno.split('@')[1] && email.split('@')[1] !== dueno.split('@')[1];
      return { ok: true, aviso: otroDominio && activo ? 'Ese correo es de otro dominio; solo podrá entrar si tu organización permite abrir la plataforma a esa cuenta.' : '' };
    });
  });
}

// ─── CATÁLOGOS ─────────────────────────────────────────────────────────────

function getCatalogos() {
  return envolver_(() => {
    requerir_('ver');
    const a = auditarCatalogos_();
    let ne = null; try { ne = estadoNoEntregados_(); } catch (e) {}
    return { ok: true, auditoria: a, puedeTasas: puede_('tasas'), puedeContactos: puede_('catalogo'), noEntregados: ne };
  });
}

function getFichaLinea(linea) {
  return envolver_(() => {
    requerir_('ver');
    const l = normLinea_(linea);
    if (!l) return { ok: false, error: 'Indica la línea.' };
    const t = leerTasas_().get(l), c = leerContactos_().get(l);
    const sh9 = spreadsheet_().getSheetByName(SHEETS.CACHE_REP9);
    const r9 = sh9 ? leerCache_(sh9, 30).find(r => normLinea_(r[0]) === l) : null;
    return { ok: true, linea: l, cliente: (c && c.cliente) || (t && t.nombre) || (r9 ? r9[1] : ''), enRep9: !!r9,
             tasa: t ? t.tasa : null, correo: c ? c.correo : '', stp: c ? c.stp : '', numCliente: c ? c.numCliente : (r9 ? r9[2] : '') };
  });
}

function registrarCambio_(hoja, linea, campo, antes, despues) { registrarCambios_([[hoja, linea, campo, antes, despues]]); }

/** Varios cambios en un solo bloque. filas = [[hoja, línea, campo, antes, después]]. */
function registrarCambios_(filas) {
  const sh = spreadsheet_().getSheetByName(SHEETS.CAMBIOS);
  if (!sh || !filas.length) return;
  const ahora = new Date(), usuario = usuarioActual_().email;
  sh.getRange(Math.max(sh.getLastRow(), 1) + 1, 1, filas.length, 7).setValues(filasSeguras_(filas.map(f => [ahora, usuario].concat(f))));
}

function guardarTasa(linea, nombre, tasa) {
  return envolver_(() => {
    requerir_('tasas');
    const l = normLinea_(linea);
    let t = num_(tasa);
    if (t > 1.5) t = t / 100;               // 36 → 0.36
    if (!l || !(t > 0 && t <= 1.5)) return { ok: false, error: 'Indica la línea y una tasa válida (por ejemplo 36% o 0.36).' };
    return conCandado_(() => {
      const sh = spreadsheet_().getSheetByName(SHEETS.TASAS);
      const previa = leerTasas_().get(l);
      if (previa) {
        sh.getRange(previa.fila, 3).setValue(t);
        registrarCambio_('Tasas', l, 'Tasa', previa.tasa, t);
      } else {
        const r = Math.max(sh.getLastRow(), 2) + 1;
        sh.getRange(r, 1, 1, 3).setValues(filasSeguras_([[Number(l), String(nombre || ''), t]]));
        registrarCambio_('Tasas', l, 'Alta', '', t);
      }
      return { ok: true, tasa: t };
    });
  });
}

/** Lo que el Maestro tiene capturado para estas líneas (correo, STP, tasa), para precargarlo y que una persona lo revise. */
function vincularMaestro(lineas) {
  return envolver_(() => {
    requerir_('ver');
    const r = leerDatosMaestro_(true);
    if (!r.ok) return { ok: false, error: r.error };
    const out = {};
    (Array.isArray(lineas) ? lineas : [lineas]).map(normLinea_).filter(Boolean).forEach(l => { out[l] = r.datos[l] || null; });
    return { ok: true, datos: out };
  });
}

function guardarContacto(linea, cliente, correos, stp) {
  return envolver_(() => {
    requerir_('catalogo');
    const l = normLinea_(linea);
    const lista = parsearDestinatarios_(correos);
    const raw = String(correos || '').split(/[,;]/).map(s => s.trim()).filter(Boolean);
    const cuenta = String(stp || '').replace(/\s/g, '');
    if (!l) return { ok: false, error: 'Indica la línea.' };
    if (!lista.length || lista.length !== raw.length) return { ok: false, error: 'Revisa los correos: todos deben ser válidos y estar separados por coma.' };
    if (!/^\d{18}$/.test(cuenta)) return { ok: false, error: 'La cuenta STP debe tener 18 dígitos.' };
    const malDominio = problemaDominio_(lista.join(','));
    if (malDominio) return { ok: false, error: malDominio + '. Revisa lo que va después de la @.' };
    return conCandado_(() => {
      const sh = spreadsheet_().getSheetByName(SHEETS.CORREOS);
      const previo = leerContactos_().get(l);
      if (previo) {
        sh.getRange(previo.fila, 5).setNumberFormat('@');
        sh.getRange(previo.fila, 3, 1, 3).setValues(filasSeguras_([[previo.cliente || cliente, lista.join(', '), cuenta]]));
        registrarCambio_('Correos', l, 'Correos / STP', previo.correo + ' | ' + previo.stp, lista.join(', ') + ' | ' + cuenta);
      } else {
        const sh9 = spreadsheet_().getSheetByName(SHEETS.CACHE_REP9);
        const r9 = sh9 ? leerCache_(sh9, 30).find(r => normLinea_(r[0]) === l) : null;
        const r = Math.max(sh.getLastRow(), 2) + 1;
        sh.getRange(r, 5).setNumberFormat('@');
        sh.getRange(r, 1, 1, 5).setValues(filasSeguras_([[r9 ? r9[2] : '', Number(l), cliente || (r9 ? r9[1] : ''), lista.join(', '), cuenta]]));
        registrarCambio_('Correos', l, 'Alta', '', lista.join(', ') + ' | ' + cuenta);
      }
      return { ok: true };
    });
  });
}

// ─── CONFIGURACIÓN ─────────────────────────────────────────────────────────

const VALIDADORES_CONFIG = {
  DIAS_DESCARGA: v => v === '' || (v.split(/[,;\s]+/).filter(Boolean).every(x => /^[1-5]$/.test(x)) && v.split(/[,;\s]+/).filter(Boolean).length > 0),
  HORA_VISPERA_DESCARGA: v => /^\d+$/.test(v) && Number(v) <= 23,
  TANDA_DIAS_HABILES: v => /^\d+$/.test(v) && Number(v) >= 1 && Number(v) <= 10,
  BASE_MORATORIOS: v => ['NOMINAL', 'EFECTIVA'].indexOf(String(v).toUpperCase()) >= 0,
  HORA_RECORDATORIO: v => /^\d+$/.test(v) && Number(v) <= 23,
  HORA_ESCALACION: v => /^\d+$/.test(v) && Number(v) <= 23,
  HORA_RESUMEN_VENCIMIENTOS: v => /^\d+$/.test(v) && Number(v) <= 23,
  HORA_VIGILANTE: v => /^\d+$/.test(v) && Number(v) <= 23,
  POSVENC_DIAS_HABILES: v => /^\d+$/.test(v) && Number(v) >= 1 && Number(v) <= 10,
  POSVENC_MAX_DIAS: v => /^\d+$/.test(v) && Number(v) >= 3 && Number(v) <= 45,
  CONTACTO_CLIENTES_CORREO: v => v === '' || (esCorreo_(v) && !problemaDominio_(v)),
  CONTACTO_CLIENTES_TELEFONO: v => v.length <= 80,
  HORA_SEGUIMIENTO: v => /^\d+$/.test(v) && Number(v) <= 23,
  SEGUIMIENTO_DIAS: v => /^\d+$/.test(v) && Number(v) >= 3 && Number(v) <= 90,
  SEGUIMIENTO_TOLERANCIA: v => /^\d+$/.test(v) && Number(v) <= 10,
  CARTERA_DIAS_MIN: v => /^\d+$/.test(v) && Number(v) <= 30,
  CHAT_RESUMEN_DIAS: v => /^\d+$/.test(v) && Number(v) >= 1 && Number(v) <= 14,
  ID_ARCHIVO_SHEETS: v => v === '' || /[A-Za-z0-9_-]{20,}/.test(v),
  ID_HOJA_GID: v => /^\d*$/.test(v),
  ID_COL_LINEA: v => /^[A-Za-z]{1,2}$/.test(v),
  CALC_PENA_PORCENTAJE: v => v !== '' && !isNaN(Number(v)) && Number(v) >= 0 && Number(v) <= 10,
  ID_COL_ID: v => /^[A-Za-z]{1,2}$/.test(v),
  HORA_ENVIO_AUTOMATICO: v => /^\d+$/.test(v) && Number(v) <= 23,
  TOPE_EDAD_REP9_DIAS_HABILES: v => /^\d+$/.test(v) && Number(v) >= 1 && Number(v) <= 10,
  MAX_EDAD_REP9_DIAS_HABILES: v => /^\d+$/.test(v) && Number(v) <= 10,
  MAX_EDAD_REP1_DIAS_HABILES: v => v === '' || (/^\d+$/.test(v) && Number(v) <= 10),
  CONTEO_DIAS_AVISO: v => v === 'NATURALES' || v === 'HABILES',
  DIAS_TIPO_T_MENOS_5: v => /^\d+$/.test(v) && Number(v) >= 1 && Number(v) <= 15,
  DIAS_TIPO_T_MENOS_1: v => /^\d+$/.test(v) && Number(v) >= 1 && Number(v) <= 15,
  TANDA_ANCHOR_FECHA: v => v === '' || /^\d{4}-\d{2}-\d{2}$/.test(v),
  AVISOS_DESDE_VENCIMIENTO: v => v === '' || /^\d{4}-\d{2}-\d{2}$/.test(v),
  FONDEO_PREFIJOS_ID: v => v.length <= 60,
  HORA_CONTACTO_DESDE: v => /^\d+$/.test(v) && Number(v) >= 7 && Number(v) <= 21,
  HORA_CONTACTO_HASTA: v => /^\d+$/.test(v) && Number(v) >= 8 && Number(v) <= 22,
  ALERTA_CUOTA_CORREOS: v => /^\d+$/.test(v) && Number(v) <= 2000,
  RESPALDO_SEMANAS: v => /^\d+$/.test(v) && Number(v) >= 1 && Number(v) <= 52
};

function getConfigUI() {
  return envolver_(() => {
    requerir_('config');
    const sh = spreadsheet_().getSheetByName(SHEETS.CONFIG);
    const filas = sh && sh.getLastRow() >= 3 ? sh.getRange(3, 1, sh.getLastRow() - 2, 3).getValues() : [];
    const params = filas.filter(r => String(r[0]).trim()).map(r => ({
      clave: String(r[0]).trim(), valor: r[1] === true ? 'TRUE' : r[1] === false ? 'FALSE' : (Object.prototype.toString.call(r[1]) === '[object Date]' ? Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd') : String(r[1] === null || r[1] === undefined ? '' : r[1])),
      descripcion: String(r[2] || ''), sensible: /^CUENTA_/.test(String(r[0]))
    }));
    // Parámetros nuevos que la hoja Config todavía no tiene: se muestran con su valor por omisión.
    CONFIG_DEFAULTS.forEach(d => {
      if (!params.some(p => p.clave === d[0])) params.push({ clave: d[0], valor: d[1] === true ? 'TRUE' : d[1] === false ? 'FALSE' : String(d[1]), descripcion: d[2], sensible: false });
    });
    return { ok: true, params: params, inhabiles: inhabilesDelAnio_(Number(hoyKey_().slice(0, 4))).concat(inhabilesDelAnio_(Number(hoyKey_().slice(0, 4)) + 1)),
             chatConfigurado: !!webhookChat_(), triggers: triggersActivos_(), puedeConfig: puede_('config') };
  });
}

/** Al cambiar cualquiera de estos se reinstalan los horarios. */
const CLAVES_HORARIO = ['ENVIO_AUTOMATICO', 'HORA_ENVIO_AUTOMATICO', 'VIGILANTE_ENVIOS', 'HORA_VIGILANTE', 'HORA_RECORDATORIO', 'HORA_VISPERA_DESCARGA', 'HORA_ESCALACION',
  'CHAT_RESUMEN_VENCIMIENTOS', 'HORA_RESUMEN_VENCIMIENTOS', 'CHAT_SEGUIMIENTO', 'HORA_SEGUIMIENTO', 'RESPALDO_SEMANAL', 'REVISAR_REBOTES'];

function setConfig(clave, valor) {
  return envolver_(() => {
    requerir_('config');
    const k = String(clave || '').trim();
    const v = String(valor === null || valor === undefined ? '' : valor).trim();
    if (VALIDADORES_CONFIG[k] && !VALIDADORES_CONFIG[k](v)) return { ok: false, error: 'Valor no válido para ' + k + '.' };
    return conCandado_(() => {
      const sh = spreadsheet_().getSheetByName(SHEETS.CONFIG);
      let filas = sh.getRange(3, 1, sh.getLastRow() - 2, 2).getValues();
      let i = filas.findIndex(r => String(r[0]).trim() === k);
      if (i < 0) {
        const def = CONFIG_DEFAULTS.find(d => d[0] === k);
        if (!def) return { ok: false, error: 'No existe el parámetro ' + k + '.' };
        sh.getRange(sh.getLastRow() + 1, 1, 1, 3).setValues([[def[0], def[1], def[2]]]);
        filas = sh.getRange(3, 1, sh.getLastRow() - 2, 2).getValues();
        i = filas.findIndex(r => String(r[0]).trim() === k);
      }
      const actual = filas[i][1];
      let nuevo = v;
      if (typeof actual === 'boolean' || /^(TRUE|FALSE)$/i.test(v)) nuevo = /^(TRUE|VERDADERO|SI|SÍ|1)$/i.test(v);
      else if (v !== '' && !isNaN(Number(v)) && typeof actual === 'number') nuevo = Number(v);
      sh.getRange(3 + i, 2).setValue(textoSeguro_(nuevo));
      registrarCambio_('Config', '', k, String(actual), String(nuevo));
      invalidarConfig_();
      if (CLAVES_HORARIO.indexOf(k) < 0) return { ok: true, valor: nuevo };
      try { instalarTriggers(); return { ok: true, valor: nuevo, horarios: true }; }   // el cambio se aplica solo, sin ir a reinstalar
      catch (e) { logErr_('horarios', e); return { ok: true, valor: nuevo, horarios: false, avisoHorarios: 'Se guardó, pero no se pudieron actualizar los horarios: ' + String(e && e.message ? e.message : e) }; }
    });
  });
}

function guardarInhabil(fecha, descripcion, estado) {
  return envolver_(() => {
    requerir_('config');
    const k = fechaKeyDeHoja_(fecha);
    if (!k) return { ok: false, error: 'Fecha no válida.' };
    const est = String(estado).toUpperCase() === 'QUITAR' ? 'QUITAR' : 'ACTIVO';
    return conCandado_(() => {
      const sh = spreadsheet_().getSheetByName(SHEETS.INHABILES);
      const r = Math.max(sh.getLastRow(), 1) + 1;
      sh.getRange(r, 1, 1, 4).setValues(filasSeguras_([[fechaDeKey_(k), descripcion || (est === 'QUITAR' ? 'Se quita de inhábiles' : 'Inhábil adicional'), 'Captura en plataforma (' + usuarioActual_().email + ')', est]]));
      sh.getRange(r, 1).setNumberFormat('dd/mm/yyyy');
      invalidarCalendario_();
      return { ok: true };
    });
  });
}

function guardarWebhookChat(url) {
  return envolver_(() => {
    requerir_('config');
    const u = String(url || '').trim();
    if (u && !/^https:\/\/chat\.googleapis\.com\//.test(u)) return { ok: false, error: 'El webhook debe empezar con https://chat.googleapis.com/' };
    if (u) PropertiesService.getScriptProperties().setProperty('CHAT_WEBHOOK_URL', u);
    else PropertiesService.getScriptProperties().deleteProperty('CHAT_WEBHOOK_URL');
    return { ok: true, configurado: !!u };
  });
}

function probarChat() {
  return envolver_(() => { requerir_('config'); return chatEnviar_('Prueba desde la plataforma de Cobranza Preventiva. Si ves este mensaje, el espacio quedó conectado.', false); });
}

function instalarTriggersUI() {
  return envolver_(() => { requerir_('config'); return instalarTriggers(); });
}

function setFechaSimulada(k) {
  return envolver_(() => {
    requerir_('config');
    if (!cfgBool_('MODO_PRUEBA', false)) return { ok: false, error: 'Sólo se puede simular una fecha con MODO_PRUEBA activo.' };
    const p = PropertiesService.getScriptProperties();
    if (!k) p.deleteProperty('FECHA_SIMULADA');
    else if (/^\d{4}-\d{2}-\d{2}$/.test(k)) p.setProperty('FECHA_SIMULADA', k);
    else return { ok: false, error: 'Usa el formato aaaa-mm-dd.' };
    return { ok: true };
  });
}

// ─── CARTERA Y FICHA DE CLIENTE ────────────────────────────────────────────

function getCartera() { return envolver_(() => { requerir_('ver'); return armarCartera_(); }); }
/** ID de cada cliente, tomado del archivo de Sheets externo (cruce por número de línea). */
// ─── SEGUIMIENTO DE COBRANZA (Rep 11 y bitácora) ───────────────────────────

function getSeguimiento() { return envolver_(() => { requerir_('ver'); return armarSeguimiento_(); }); }
function getCarteraVencida(fecha) { return envolver_(() => { requerir_('ver'); return armarCarteraVencida_(String(fecha || '')); }); }
/** Descargas para auditoría. f = { desde, hasta } (yyyy-mm-dd), opcionales. */
function exportarHistorialEnvios(f) { return envolver_(() => { requerir_('ver'); return armarExporteEnvios_(f || {}); }); }
function exportarSeguimiento(f) { return envolver_(() => { requerir_('ver'); return armarExporteSeguimiento_(f || {}); }); }
function getSeguimientoLinea(linea) { return envolver_(() => { requerir_('ver'); return armarSeguimientoLinea_(linea); }); }

function validarRep11(rows) { return envolver_(() => { requerir_('seguimiento'); return validarRep11_(rows); }); }
function guardarRep11(rows, meta) { return envolver_(() => { requerir_('seguimiento'); return conCandado_(() => guardarRep11_(rows, meta || {})); }); }

/** Revisa lo que se va a anotar (sin la línea). Devuelve { error } o los datos ya limpios. */
function validarSeguimiento_(reg) {
  const tipo = String(reg.tipo || ''), hoy = hoyKey_();
  const fechaRef = String(reg.fechaRef || '').trim(), coment = String(reg.comentario || '').trim();
  if (!TIPOS_SEG[tipo]) return { error: 'Elige qué pasó con el cliente.' };
  if (tipo === 'PAGO' || tipo === 'PROMESA') {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(fechaRef)) return { error: tipo === 'PAGO' ? 'Indica el día en que pagó.' : 'Indica el día que prometió pagar.' };
    if (tipo === 'PAGO' && fechaRef > hoy) return { error: 'El día de pago no puede ser futuro.' };
    if (tipo === 'PROMESA' && fechaRef < hoy) return { error: 'La fecha prometida no puede ser anterior a hoy.' };
    if (tipo === 'PROMESA' && diffDays_(hoy, fechaRef) > 365) return { error: 'Esa fecha prometida está demasiado lejos. Revísala.' };
  }
  if ((tipo === 'NOTA' || tipo === 'ACUERDO') && coment.length < 3) return { error: 'Escribe un comentario.' };
  const monto = reg.monto === '' || reg.monto === null || reg.monto === undefined ? '' : num_(reg.monto);
  if (monto !== '' && monto < 0) return { error: 'El monto no puede ser negativo.' };
  return { tipo: tipo, fechaRef: fechaRef, comentario: coment, monto: monto };
}
const cuotaSeg_ = c => /^\d{4}-\d{2}-\d{2}$/.test(String(c || '')) ? String(c) : '';

/** reg = { linea, tipo, fechaRef, monto, comentario, cuota }. Una anotación de la bitácora de cobranza. */
function registrarSeguimiento(reg) {
  return envolver_(() => {
    requerir_('seguimiento');
    reg = reg || {};
    const linea = normLinea_(reg.linea);
    if (!linea || !/^\d+$/.test(linea)) return { ok: false, error: 'Falta la línea de crédito.' };
    const v = validarSeguimiento_(reg);
    if (v.error) return { ok: false, error: v.error };
    const u = usuarioActual_();
    return conCandado_(() => {
      let cliente = String(reg.cliente || '').slice(0, 200);
      if (!cliente) { const l = lineasRep11_(leerRep11_().filas).find(x => x.linea === linea); cliente = l ? l.cliente : ''; }
      const id = agregarSeguimiento_({ linea: linea, cliente: cliente, tipo: v.tipo, fechaRef: v.fechaRef, monto: v.monto, comentario: v.comentario, origen: 'Bitácora', cuota: cuotaSeg_(reg.cuota) }, u.email);
      return { ok: true, id: id };
    });
  });
}

/** La misma anotación para varios clientes. items = [{ linea, cliente, cuota }]; reg = { tipo, fechaRef, comentario }. */
function registrarSeguimientoVarios(items, reg) {
  return envolver_(() => {
    requerir_('seguimiento');
    const vistos = new Set(), lista = [];
    (Array.isArray(items) ? items : []).forEach(it => {
      const linea = normLinea_(it && it.linea), cuota = cuotaSeg_(it && it.cuota), k = linea + '|' + cuota;
      if (!linea || !/^\d+$/.test(linea) || vistos.has(k)) return;
      vistos.add(k); lista.push({ linea: linea, cuota: cuota, cliente: String(it.cliente || '').slice(0, 200) });
    });
    if (!lista.length) return { ok: false, error: 'Elige al menos un cliente.' };
    const v = validarSeguimiento_(Object.assign({}, reg, { monto: '' }));   // el monto es de cada cliente: no se anota igual para todos
    if (v.error) return { ok: false, error: v.error };
    const u = usuarioActual_();
    return conCandado_(() => ({ ok: true, anotados: agregarSeguimientos_(lista.map(x => Object.assign(x, { tipo: v.tipo, fechaRef: v.fechaRef, monto: '', comentario: v.comentario, origen: 'Bitácora' })), u.email).length }));
  });
}

/** Cierra una promesa: INCUMPLIDA, o REPROGRAMADA con nueva fecha (la nueva queda como promesa abierta). */
function cerrarPromesa(id, resultado, nuevaFecha, nota) {
  const r = cerrarPromesas([id], resultado, nuevaFecha, nota);
  if (!r.ok) return r;
  return r.cerradas ? { ok: true } : { ok: false, error: 'Esa promesa ya está cerrada.' };
}

/** Cierra varias promesas con el mismo resultado. Las que ya estaban cerradas se omiten. */
function cerrarPromesas(ids, resultado, nuevaFecha, nota) {
  return envolver_(() => {
    requerir_('seguimiento');
    const u = usuarioActual_(), res = String(resultado || ''), hoy = hoyKey_(), txt = String(nota || '').trim();
    const pedidas = new Set((Array.isArray(ids) ? ids : []).map(String).filter(Boolean));
    if (!pedidas.size) return { ok: false, error: 'Elige al menos una promesa.' };
    if (['INCUMPLIDA', 'REPROGRAMADA'].indexOf(res) < 0) return { ok: false, error: 'Resultado no válido.' };
    if (res === 'REPROGRAMADA') {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(String(nuevaFecha || ''))) return { ok: false, error: 'Indica la nueva fecha prometida.' };
      if (nuevaFecha < hoy) return { ok: false, error: 'La nueva fecha no puede ser anterior a hoy.' };
    }
    return conCandado_(() => {
      const ps = leerSeguimiento_().filter(x => pedidas.has(x.id) && x.tipo === 'PROMESA' && x.estado === 'ABIERTA');
      if (res === 'REPROGRAMADA') {
        agregarSeguimientos_(ps.map(p => ({ linea: p.linea, cliente: p.cliente, tipo: 'PROMESA', fechaRef: nuevaFecha, monto: p.monto, comentario: txt || 'Reprogramada', origen: 'Bitácora', cuota: p.cuota })), u.email);
      } else {
        const sh = spreadsheet_().getSheetByName(SHEETS.SEGUIMIENTO);
        ps.forEach(p => { sh.getRange(p.fila, 12, 1, 3).setValues([['INCUMPLIDA', u.email, new Date()]]); sh.getRange(p.fila, 14).setNumberFormat('yyyy-mm-dd hh:mm'); });
        if (txt) agregarSeguimientos_(ps.map(p => ({ linea: p.linea, cliente: p.cliente, tipo: 'NOTA', comentario: 'Promesa incumplida: ' + txt, origen: 'Bitácora' })), u.email);
      }
      return { ok: true, cerradas: ps.length, omitidas: pedidas.size - ps.length };
    });
  });
}

/** Marca como pagadas las cuotas que ya no aparecen en el Rep 11. items = [{ linea, cuota }]. */
function confirmarPagosProbables(items) {
  return envolver_(() => {
    requerir_('seguimiento');
    const u = usuarioActual_();
    return conCandado_(() => {
      const s = armarSeguimiento_();
      const validos = new Map(s.porConfirmar.filter(x => x.estado === 'PROBABLE_PAGO').map(x => [x.linea + '|' + x.cuota, x]));
      const pagos = (Array.isArray(items) ? items : []).map(it => validos.get(String(it.linea) + '|' + String(it.cuota))).filter((x, n, a) => x && a.indexOf(x) === n);
      agregarSeguimientos_(pagos.map(x => ({ linea: x.linea, cliente: x.cliente, tipo: 'PAGO', fechaRef: '', cuota: x.cuota, comentario: 'Ya no aparece en el Rep 11 del ' + fechaDMA_(s.rep11.fechaReporte), origen: 'Rep 11' })), u.email);
      return { ok: true, confirmados: pagos.length };
    });
  });
}

function enviarSeguimientoChat() { return envolver_(() => { requerir_('seguimiento'); return seguimientoChat_(true); }); }

function getIdsClientes(forzar) { return envolver_(() => { requerir_('ver'); return leerIdsClientes_(!!forzar); }); }
/** Publica en el Chat el resumen de próximos vencimientos (botón de la plataforma). */
function enviarResumenVencimientos() { return envolver_(() => { requerir_('enviar'); return resumenVencimientosChat_(true); }); }
/** Calculadora de saldos (asistente): líneas para buscar, datos de la línea elegida y el cálculo. */
function getCalcLineas() { return envolver_(() => { requerir_('ver'); return calcLineas_(); }); }
function calcPreparar(linea) { return envolver_(() => { requerir_('ver'); return calcPreparar_(linea); }); }
/** Catálogo completo de líneas con su tasa, cuenta STP y correos de hoy (para bajarlo en Excel y actualizarlo en bloque). */
function getCatalogoClientes() { return envolver_(() => { if (!puede_('tasas') && !puede_('catalogo')) throw new Error('Tu rol no puede actualizar tasas, cuentas ni correos.'); return catalogoClientes_(); }); }
function calcPdf(payload) { return envolver_(() => { requerir_('ver'); return calcPdf_(payload || {}); }); }
function calcSaldo(payload) { return envolver_(() => { requerir_('ver'); return calcSaldo_(payload || {}); }); }
// ─── CARTERA DE CLIENTES (catálogo, altas y liquidaciones) ─────────────────
function getCarteraClientes() { return envolver_(() => { requerir_('ver'); return armarCarteraClientes_(); }); }
function getCatalogoDepuracion() { return envolver_(() => { requerir_('ver'); return armarCatalogoDepuracion_(); }); }
function revisarRebotesAhora() { return envolver_(() => { requerir_('enviar'); const r = conCandado_(() => revisarRebotes({ forzar: true, dias: 7 })); if (r && r.ok) { try { activarRevisionNoEntregados_(); } catch (e) {} r.estado = estadoNoEntregados_(); } return r; }); }
function marcarTipoLinea(linea, tipo, motivo) { return envolver_(() => { requerir_('catalogo'); return conCandado_(() => marcarTipoLinea_(linea, tipo, motivo)); }); }
function sugerirDatosCliente(texto) { return envolver_(() => { requerir_('catalogo'); return sugerirDatosCliente_(texto); }); }
function altaLinea(d) {
  return envolver_(() => {
    requerir_('catalogo');
    if (!puede_('tasas')) throw new Error('Para dar de alta una línea se necesita el permiso de tasas (Gerencia o Administración).');
    return conCandado_(() => altaLinea_(d));
  });
}
function liquidarLinea(linea, motivo, relacionada) { return envolver_(() => { requerir_('catalogo'); return conCandado_(() => liquidarLinea_(linea, motivo, relacionada)); }); }
/** Liquidar, reactivar, o marcar como fondeo o cobranza varias líneas a la vez. */
function accionLineas(lineas, accion, motivo) { return envolver_(() => { requerir_('catalogo'); return conCandado_(() => accionLineas_(lineas, accion, motivo)); }); }
/** Cambiar el nombre o el ID de un cliente desde su ficha. d = { cliente, id }. */
function guardarIdentidad(linea, d) { return envolver_(() => { requerir_('catalogo'); return conCandado_(() => guardarIdentidad_(linea, d)); }); }
function reactivarLinea(linea, motivo) { return envolver_(() => { requerir_('catalogo'); return conCandado_(() => reactivarLinea_(linea, motivo)); }); }

function getFichaCliente(linea) { return envolver_(() => { requerir_('ver'); return armarFichaCliente_(linea); }); }
function calcularSaldoAFecha(linea, fecha) { return envolver_(() => { requerir_('ver'); return calcularSaldoAFecha_(linea, String(fecha || '')); }); }
function getResumenInicio() { return envolver_(() => { requerir_('ver'); return armarResumenInicio_(); }); }

/** A quién le toca el aviso que sale el día k: fecha de vencimiento y fecha en que paga. */
/** Marca las cuotas que vencen antes del arranque en producción (AVISOS_DESDE_VENCIMIENTO): no reciben avisos reales. */
function marcarArranque_(lista, desde) {
  if (desde) lista.forEach(a => { if (a.vence < desde) a.antesArranque = desde; });
  return lista;
}

function avisosDelDia_(k, n, natural) {
  return pagosDelEnvio_(k, n).map(x => ({ vence: x, paga: natural ? siguienteHabil_(x) : x }));
}

/**
 * Calendario de un mes para la pantalla "Calendario": por cada día de la
 * cuadrícula (lunes a domingo) dice si es hábil, si toca descargar y qué avisos salen.
 * No cambia ninguna regla: solo reúne lo que ya calculan las reglas de avisos y descargas.
 */
function getCalendarioMes(anio, mes) {
  return envolver_(() => {
    requerir_('ver');
    const hoy = hoyKey_();
    const a = Number(anio) || Number(hoy.slice(0, 4)), m = Number(mes) || Number(hoy.slice(5, 7));
    if (m < 1 || m > 12 || a < 2000 || a > 2100) return { ok: false, error: 'Mes no válido.' };
    const pad = n => (n < 10 ? '0' : '') + n;
    const primero = a + '-' + pad(m) + '-01';
    const sigMes = m === 12 ? (a + 1) + '-01-01' : a + '-' + pad(m + 1) + '-01';
    const ultimo = addDays_(sigMes, -1);
    const ini = addDays_(primero, -((dow_(primero) + 6) % 7));            // lunes de la primera semana
    const fin = addDays_(ultimo, (7 - dow_(ultimo)) % 7);                 // domingo de la última
    const ctx = contextoCalendario_(hoy);
    const celdas = [];
    for (let k = ini; k <= fin; k = addDays_(k, 1)) celdas.push(celdaCalendario_(k, ctx, primero, ultimo));
    let env = {}; try { env = enviosPorDia_(ini, fin < hoy ? fin : hoy); } catch (e) { logErr_('envíos del calendario', e); }
    celdas.forEach(c => { if (c.fecha <= hoy) c.envios = env[c.fecha] || { total: 0, a1: 0, a2: 0, reenv: 0, prueba: 0, error: 0, grupos: {} }; });
    return { ok: true, anio: a, mes: m, hoy: hoy, natural: ctx.natural, a1: ctx.a1, a2: ctx.a2, coberturaHasta: ctx.ult, celdas: celdas };
  });
}

/**
 * Resumen de la bitácora por día de envío (para el calendario): cuántos avisos reales salieron,
 * de qué tipo, cuántos de prueba y con error, y por grupo "A1|vencimiento" o "A2|vencimiento".
 */
function enviosPorDia_(desde, hasta) {
  const out = {};
  if (!desde || !hasta || hasta < desde) return out;
  const sh = spreadsheet_().getSheetByName(SHEETS.BITACORA);
  if (!sh || sh.getLastRow() < 3) return out;
  sh.getRange(3, 1, sh.getLastRow() - 2, 8).getValues().forEach(r => {
    if (Object.prototype.toString.call(r[0]) !== '[object Date]') return;
    const f = Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd');
    if (f < desde || f > hasta) return;
    const tipo = String(r[2] || ''), st = String(r[7] || ''), vence = fechaKeyDeHoja_(r[1]) || '';
    const d = out[f] || (out[f] = { total: 0, a1: 0, a2: 0, reenv: 0, prueba: 0, error: 0, grupos: {} });
    if (st === 'ERROR') { d.error++; return; }
    if (st === 'ENVIADO_PRUEBA') { d.prueba++; return; }
    if (st !== 'ENVIADO' || tipo === 'POSVENC') return;
    d.total++;
    const g = tipo === 'REENVIO' ? 'R' : esTipoPrevio_(tipo) ? 'A1' : esTipoVispera_(tipo) ? 'A2' : '';
    if (g === 'A1') d.a1++; else if (g === 'A2') d.a2++; else if (g === 'R') d.reenv++;
    if (g) d.grupos[g + '|' + vence] = (d.grupos[g + '|' + vence] || 0) + 1;
  });
  return out;
}

/** Lo que comparten todas las celdas del calendario: reglas de avisos y hasta dónde alcanza el Rep1 cargado. */
function contextoCalendario_(hoy) {
  const dias = diasAviso_();
  const sh1 = spreadsheet_().getSheetByName(SHEETS.CACHE_REP1);
  const cub = sh1 ? maxFechaRep1_(sh1) : null;
  const desde = cfgStr_('AVISOS_DESDE_VENCIMIENTO', '');
  return { hoy: hoy, natural: dias.natural, a1: dias.a1, a2: dias.a2, ult: cub ? ultimoEnvioCubierto_(cub, hoy) : null,
           desde: /^\d{4}-\d{2}-\d{2}$/.test(desde) ? desde : '' };
}

/** Un día del calendario: si es hábil, si toca descargar, qué avisos salen y si el Rep1 cargado lo cubre. */
function celdaCalendario_(k, ctx, primero, ultimo) {
  const hab = esHabil_(k), hoy = ctx.hoy;
  const sale = ctx.natural || hab;
  const descarga = tocaDescargar_(k);
  let v = null;
  if (descarga) {
    const w = ventanaDescarga_(k);
    v = { desde: w.nominalDesde, hasta: w.nominalHasta, enviosDesde: k, enviosHasta: ultimoEnvioCiclo_(k, longitudDesde_(k)) };
  }
  return {
    fecha: k, dow: dow_(k), delMes: primero ? (k >= primero && k <= ultimo) : true, esHoy: k === hoy,
    habil: hab, motivo: hab ? '' : motivoInhabil_(k),
    rep9: hab, descarga: descarga, ventana: v,
    a1: sale ? marcarArranque_(avisosDelDia_(k, ctx.a1, ctx.natural), ctx.desde) : [], a2: sale ? marcarArranque_(avisosDelDia_(k, ctx.a2, ctx.natural), ctx.desde) : [],
    cubierto: k >= hoy && !!ctx.ult && k <= ctx.ult
  };
}

/**
 * Para la barra de cobertura de Inicio: los próximos `n` días (por omisión 14) con lo mismo que el calendario.
 * Solo lee; no cambia ninguna regla.
 */
function getCoberturaInicio(n) {
  return envolver_(() => {
    requerir_('ver');
    const hoy = hoyKey_();
    const total = Math.min(Math.max(Number(n) || 14, 7), 31);
    const ctx = contextoCalendario_(hoy);
    const celdas = [];
    for (let i = 0; i < total; i++) celdas.push(celdaCalendario_(addDays_(hoy, i), ctx, null, null));
    return { ok: true, hoy: hoy, natural: ctx.natural, a1: ctx.a1, a2: ctx.a2, coberturaHasta: ctx.ult, celdas: celdas };
  });
}
function getHojaTrabajo() { return envolver_(() => { requerir_('ver'); return armarHojaTrabajo_(); }); }
function getSaldosVencidos() { return envolver_(() => { requerir_('ver'); return armarSaldosVencidos_(); }); }
function getReporteCargado(tipo) { return envolver_(() => { requerir_('ver'); return leerReporteCargado_(tipo); }); }
function restaurarCargaRep1(corteId) {
  return envolver_(() => {
    requerir_('cargar');
    return conCandado_(() => { const r = restaurarCargaRep1_(String(corteId || '')); if (r.ok) invalidarConfig_(); return r; });
  });
}

function getCortes() { return envolver_(() => { requerir_('ver'); const s1 = spreadsheet_().getSheetByName(SHEETS.CACHE_REP1); return ({ ok: true, actualRep1: s1 ? leerCorteMeta_(s1).corteId : '', cortes: leerCortes_(80), catalogos: { tasas: leerTasas_().size, correos: leerContactos_().size } }); }); }
