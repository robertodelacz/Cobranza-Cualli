/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — Sender.gs
 *  Envío en lote, reenvío, vista previa y envío automático.
 * ═══════════════════════════════════════════════════════════════════════════
 *
 *  - El motor se calcula UNA vez por llamada (la v1 lo recalculaba por correo).
 *  - Un candado impide que dos personas envíen al mismo tiempo.
 *  - Se respeta el límite de 6 min de Apps Script: si se agota el presupuesto
 *    de tiempo, lo que falte se devuelve como "pendientes" y se retoma después
 *    (el estado sale de la bitácora, así que nada se envía dos veces).
 *  - En MODO_PRUEBA todo llega a un buzón de prueba, se marca ENVIADO_PRUEBA
 *    y NO consume el aviso real.
 *  - Cada correo enviado se anota en la Bitácora AL MOMENTO (no en bloques): si la
 *    ejecución se corta, no quedan correos sin registrar y no se duplican al reintentar.
 *  - Solo se envía dentro de la ventana de contacto (por omisión 7:00 a 22:00).
 */

const PRESUPUESTO_MS = 240000;

function destinoReal_(item) {
  if (cfgBool_('MODO_PRUEBA', false)) {
    const d = cfgStr_('MODO_PRUEBA_DESTINO', '');
    const buzon = d || usuarioActual_().email;
    return { prueba: true, to: [buzon], cc: '', bcc: '' };
  }
  // Copias limpias: acepta coma o punto y coma, quita correos mal escritos, repetidos y a quien ya va en Para.
  const vistos = new Set(item.destinatarios.map(x => String(x).trim().toLowerCase()));
  const limpia = raw => parsearDestinatarios_(raw).filter(x => { const k = x.toLowerCase(); if (vistos.has(k)) return false; vistos.add(k); return true; }).join(', ');
  const cc = limpia(cfgStr_('CC_FIJO', ''));
  return { prueba: false, to: item.destinatarios, cc: cc, bcc: limpia(cfgStr_('BCC_FIJO', '')) };
}

function asuntoCodificado_(asunto) {
  if (!cfgBool_('ASUNTO_RFC2047', true)) return asunto;
  return '=?UTF-8?B?' + Utilities.base64Encode(Utilities.newBlob(asunto).getBytes()) + '?=';
}

function sinRespuesta_() { return cfgBool_('ENVIO_SIN_RESPUESTA', true); }
/** Correos de REPLY_TO válidos, separados por coma ('' si no hay). */
function respuestasA_() { return parsearDestinatarios_(cfgStr_('REPLY_TO', '')).join(','); }
/** Sale de noreply pero con REPLY_TO lleno: al dar Responder, la contestación va a esos correos. */
function puedeResponder_() { return !sinRespuesta_() || !!respuestasA_(); }
/** Remitente y respuesta de cualquier correo a clientes. */
function opcionesRespuesta_(adv) {
  if (sinRespuesta_()) { adv.noReply = true; if (respuestasA_()) adv.replyTo = respuestasA_(); } else adv.replyTo = replyTo_();
  return adv;
}

function replyTo_() {
  // NOTIFICAR_A puede traer varios correos: para que el cliente responda se usa solo el primero
  return respuestasA_() || cfgStr_('CONTACTO_CLIENTES_CORREO', '') || parsearDestinatarios_(cfgStr_('NOTIFICAR_A', ''))[0] || usuarioActual_().email;
}

// ─── VISTA PREVIA ──────────────────────────────────────────────────────────

function previsualizar_(key) {
  const calc = calcularCola_();
  if (!calc.ok) return calc;
  const item = calc.items.find(i => i.key === key);
  if (!item) return { ok: false, error: 'La cuota ya no aparece en los reportes cargados.' };
  const reg = leerBitacoraMapa_().get(key);
  const mail = construirCorreo_(item, { montoAnterior: reg && reg.ultimo ? reg.ultimo.total : null, esReenvio: false });
  const d = destinoReal_(item);
  return { ok: true, asunto: mail.asunto, html: mail.htmlVista, para: item.destinatarios, cc: cfgStr_('CC_FIJO', ''),
           desde: usuarioActual_().email, responderA: replyTo_(), sinRespuesta: !puedeResponder_(), pruebaDestino: d.prueba ? d.to[0] : '',
           item: item };
}

// ─── ENVÍO ─────────────────────────────────────────────────────────────────

/**
 * Envía las cuotas indicadas. opts: { origen: 'MANUAL'|'AUTO'|'REENVIO', confirmarRevision, motivo }.
 * Devuelve { ok, enviados, errores, omitidos, pendientes[], resultados[] }.
 */
function ejecutarEnvios_(keys, opts) {
  opts = opts || {};
  const origen = opts.origen || 'MANUAL';
  const esReenvio = origen === 'REENVIO';
  if (!cfgBool_('CORREOS_ACTIVOS', true)) return { ok: false, codigo: 'CORREOS_PAUSADOS', error: 'El envío de correos está en pausa. Solo el administrador puede reactivarlo en Configuración › Envío y Chat › Correos a los clientes.' };
  const vent = ventanaContacto_();
  if (!vent.abierta) return { ok: false, codigo: 'FUERA_DE_HORARIO', ventana: vent, error: textoFueraDeHorario_(vent) };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, error: 'Hay otro envío en curso. Espera a que termine e intenta de nuevo.' };

  const inicio = Date.now();
  const bitacora = [];
  const resultados = [];
  const pendientes = [];
  const sinRegistrar = [];      // filas de correos ya enviados que no se pudieron anotar (se reintenta al final)
  let enviados = 0, errores = 0, omitidos = 0, cuotaRestante = null;
  // Un correo enviado se anota en la Bitácora de inmediato; si la hoja falla, se reintenta al terminar.
  const anotarYa = fila => { try { agregarBitacora_([fila]); } catch (e) { logErr_('bitácora', e); sinRegistrar.push(fila); } };

  try {
    const calc = calcularCola_();
    if (!calc.ok) return calc;
    const mapa = new Map(calc.items.map(i => [i.key, i]));
    const reg = leerBitacoraMapa_();
    const usuario = usuarioActual_().email;
    const ahora = new Date();
    let cuotaDisponible = Infinity;
    try { cuotaDisponible = MailApp.getRemainingDailyQuota(); } catch (e) { logErr_('cuota diaria', e); }

    for (let n = 0; n < keys.length; n++) {
      const key = keys[n];
      if (Date.now() - inicio > PRESUPUESTO_MS) { pendientes.push.apply(pendientes, keys.slice(n)); break; }
      if (!ventanaContacto_().abierta) { pendientes.push.apply(pendientes, keys.slice(n)); resultados.push({ key: key, ok: false, estado: 'PENDIENTE', error: 'Se cerró la ventana de contacto; el resto sale mañana.' }); break; }
      const item = mapa.get(key);
      const omitir = (motivo) => {
        omitidos++;
        resultados.push({ key: key, ok: false, estado: 'OMITIDO', error: motivo });
        if (item) bitacora.push(filaBitacora_(item, ahora, usuario, calc, 'OMITIDO', motivo, origen, (item.accion || 'AVISO'), [], ''));
      };
      if (!item) { omitidos++; resultados.push({ key: key, ok: false, estado: 'OMITIDO', error: 'La cuota ya no aparece en los reportes.' }); continue; }

      if (esReenvio) {
        if (item.diasHabiles < 0 || item.estado === 'VENCIDA') { omitir('La cuota ya venció; no se reenvía un aviso preventivo.'); continue; }
        if (item.bloqueos.length) { omitir(item.bloqueos.map(b => b.texto).join(' ')); continue; }
      } else {
        if (!item.accion) { omitir('Hoy no le toca aviso (estado: ' + item.estado + ').'); continue; }
        if (item.bloqueos.length) { omitir(item.bloqueos.map(b => b.texto).join(' ')); continue; }
        if (item.estado === 'REVISAR' && !opts.confirmarRevision) { omitir('Tiene alertas por revisar; confírmalas para enviarla.'); continue; }
      }

      const destino = destinoReal_(item);
      const necesarios = destino.to.length + (destino.cc ? destino.cc.split(',').length : 0) + (destino.bcc ? destino.bcc.split(',').length : 0);
      if (cuotaDisponible < necesarios) { pendientes.push.apply(pendientes, keys.slice(n)); resultados.push({ key: key, ok: false, estado: 'PENDIENTE', error: 'Se agotó la cuota diaria de correos de Google.' }); break; }

      const previo = reg.get(key);
      const mail = construirCorreo_(item, { montoAnterior: previo && previo.ultimo ? previo.ultimo.total : null, esReenvio: esReenvio });
      const tipo = esReenvio ? 'REENVIO' : item.accion;
      try {
        const asunto = (destino.prueba ? '[PRUEBA] ' : '') + mail.asunto;
        const advanced = { htmlBody: mail.html, inlineImages: mail.imagenes, name: cfgStr_('REMITENTE_NOMBRE', 'Cobranza Cualli') };
        opcionesRespuesta_(advanced);
        if (destino.cc) advanced.cc = destino.cc;
        if (destino.bcc) advanced.bcc = destino.bcc;
        MailApp.sendEmail(destino.to.join(','), asuntoCodificado_(asunto), mail.plain, advanced);
        cuotaDisponible -= necesarios;
        enviados++;
        const status = destino.prueba ? 'ENVIADO_PRUEBA' : 'ENVIADO';
        const msg = (esReenvio ? 'Reenvío: ' + (opts.motivo || '') : 'OK') + (destino.prueba ? ' (modo prueba → ' + destino.to[0] + ')' : '')
          + (destino.bcc ? ' · copia oculta: ' + destino.bcc : '') + (destino.cc ? ' · copia: ' + destino.cc : '')
          + (!calc.frescura.rep9.ok && calc.frescura.rep9.corte && calc.frescura.rep9.corte.fechaKey ? ' · saldos del Rep9 del ' + calc.frescura.rep9.corte.fechaKey : '');
        anotarYa(filaBitacora_(item, ahora, usuario, calc, status, msg, origen, tipo, destino.to, destino.prueba ? destino.to[0] : item.destinatarios.join(', ')));
        resultados.push({ key: key, ok: true, estado: status, cliente: item.cliente });
        Utilities.sleep(150);
      } catch (err) {
        errores++;
        bitacora.push(filaBitacora_(item, ahora, usuario, calc, 'ERROR', String(err.message || err), origen, tipo, destino.to, item.destinatarios.join(', ')));
        resultados.push({ key: key, ok: false, estado: 'ERROR', error: String(err.message || err), cliente: item.cliente });
      }
      if (bitacora.length >= 10) { agregarBitacora_(bitacora.splice(0, bitacora.length)); }
    }
  } finally {
    try {
      if (bitacora.length) agregarBitacora_(bitacora.splice(0, bitacora.length));
      if (sinRegistrar.length) agregarBitacora_(sinRegistrar.splice(0, sinRegistrar.length));
    } catch (e) {
      logErr_('bitácora (cierre)', e);
      chatEnviar_('⚠️ *Bitácora incompleta:* se enviaron correos que no se pudieron anotar en la hoja Bitacora_Envios (' + String(e && e.message ? e.message : e) + '). Revisa la hoja antes de volver a enviar para no duplicar avisos.', false);
    } finally { lock.releaseLock(); }
  }
  try { cuotaRestante = MailApp.getRemainingDailyQuota(); } catch (e) { logErr_('cuota restante', e); }
  const umbral = Math.round(cfgNum_('ALERTA_CUOTA_CORREOS', 150));
  if (enviados && umbral > 0 && cuotaRestante !== null && cuotaRestante < umbral) {
    chatEnviar_('⚠️ *Cuota diaria de correos de Google:* quedan *' + cuotaRestante + '* destinatarios por hoy (cada copia CC/BCC cuenta como uno).', false);
  }
  return { ok: true, enviados: enviados, errores: errores, omitidos: omitidos, pendientes: pendientes, resultados: resultados,
           cuotaRestante: cuotaRestante, duracionSeg: Math.round((Date.now() - inicio) / 1000) };
}

function textoFueraDeHorario_(v) {
  return 'Fuera del horario de contacto con clientes (' + v.desde + ':00 a ' + v.hasta + ':00 hora de México). Los avisos se envían dentro de ese horario; ahora son las ' + v.hora + ':00.';
}

function filaBitacora_(item, ahora, usuario, calc, status, mensaje, origen, tipo, destinatarios, correosTexto) {
  const d = item.desglose;
  const id = 'AV-' + item.linea + '-' + item.fechaNominal.replace(/-/g, '') + '-' + Utilities.formatDate(ahora, TZ, 'yyyyMMddHHmmss');
  return [ahora, fechaDeKey_(item.fechaNominal), tipo, item.linea, item.cliente,
          correosTexto || (destinatarios || []).join(', '), item.total, status, mensaje, usuario,
          calc.frescura.rep1.corte.corteId, calc.frescura.rep9.corte.corteId, item.moneda, item.diasHabiles,
          d.cuota, round2_(d.capVencido + d.intVencidos), round2_(d.moratoriosAcum + d.moratoriosProy), origen, id, fechaDeKey_(item.fechaPago)];
}

// ─── ENVÍO AUTOMÁTICO (trigger) ────────────────────────────────────────────

function envioAutomaticoDiario() {
  try { envioAutomaticoDiario_(); } catch (e) {
    logErr_('envío automático', e);
    chatEnviar_('⚠️ *Envío automático con falla:* ' + String(e && e.message ? e.message : e) + '. Revisa la plataforma y la hoja Bitacora_Envios antes de reenviar.', false);
    throw e;
  }
}

function envioAutomaticoDiario_() {
  if (!cfgBool_('ENVIO_AUTOMATICO', false)) return;
  if (!cfgBool_('CORREOS_ACTIVOS', true)) return;   // pausa total de correos: el automático no hace nada
  const hoy = hoyKey_();
  // con días naturales los avisos también salen en sábado, domingo e inhábiles (con los reportes del último día hábil)
  if (!esHabil_(hoy) && !conteoNatural_()) return;
  const calc = calcularCola_();
  if (!calc.ok) { chatEnviar_('⚠️ *Envío automático detenido:* ' + calc.error); return; }
  const listas = calc.items.filter(i => i.estado === 'LISTA').map(i => i.key);
  const bloqueadas = calc.items.filter(i => i.estado === 'BLOQUEADA' || i.estado === 'REVISAR');
  if (!listas.length && !bloqueadas.length) return;
  const res = listas.length ? ejecutarEnvios_(listas, { origen: 'AUTO' }) : { ok: true, enviados: 0, errores: 0, omitidos: 0, pendientes: [] };
  if (!res.ok) { chatEnviar_('⚠️ *Envío automático no realizado:* ' + res.error, false); return; }
  if (res.enviados && calc.frescura && !calc.frescura.rep9.ok && calc.frescura.rep9.corte) res.conSaldosViejos = calc.frescura.rep9.corte.fechaKey;
  chatResumenEnvio_(res, bloqueadas, 'automático');
}
