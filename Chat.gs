/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — Chat.gs
 *  Recordatorios y resúmenes en un espacio de Google Chat (webhook entrante).
 * ═══════════════════════════════════════════════════════════════════════════
 *  El URL del webhook NO va en el código ni en la hoja: se guarda en las
 *  Propiedades del script (Configuración > Chat, o guardarWebhookChat).
 */

function webhookChat_() {
  return PropertiesService.getScriptProperties().getProperty('CHAT_WEBHOOK_URL') || '';
}

function urlApp_() {
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

function mencionChat_() {
  const m = cfgStr_('CHAT_MENCION', '');
  if (!m) return '';
  if (m.toLowerCase() === 'all') return '<users/all> ';
  return '<' + (m.indexOf('users/') === 0 ? m : 'users/' + m) + '> ';
}

/** Publica un mensaje de texto. Devuelve { ok, codigo, error }. */
function chatEnviar_(texto, conMencion) {
  const url = webhookChat_();
  if (!url) return { ok: false, error: 'No hay webhook de Chat configurado.' };
  try {
    const resp = UrlFetchApp.fetch(url, {
      method: 'post', contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true,
      payload: JSON.stringify({ text: (conMencion ? mencionChat_() : '') + texto })
    });
    const code = resp.getResponseCode();
    return code >= 200 && code < 300 ? { ok: true, codigo: code } : { ok: false, codigo: code, error: 'Chat respondió ' + code };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

function fechaChat_(k) {
  const d = ['dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb'][dow_(k)];
  return d + ' ' + Number(k.slice(8, 10)) + '-' + MESES_CORTO[Number(k.slice(5, 7)) - 1];
}

// ─── Recordatorios de descarga (Chat y correo) ─────────────────────────────
//  Tres momentos, todos con el rango exacto del Rep1:
//   · víspera (~16:00): "mañana toca descargar".
//   · mañana (~8:00):   "hoy toca descargar" o, si se pasó una descarga, "atraso".
//   · escalación (~9:00): sigue sin cargarse.

function nombreDia_(k) { return ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'][dow_(k)]; }

/** Fines de semana o feriados dentro del rango nominal: se pagan el siguiente día hábil. */
function notaInhabiles_(v) {
  const porPago = {};
  for (let k = v.nominalDesde; k <= v.nominalHasta; k = addDays_(k, 1)) {
    if (esHabil_(k)) continue;
    const p = siguienteHabil_(k);
    (porPago[p] = porPago[p] || []).push(fechaChat_(k));
  }
  const grupos = Object.keys(porPago).sort().map(p => porPago[p].join(' y ') + ', que se pagan el ' + fechaChat_(p));
  return grupos.length ? 'El rango incluye ' + grupos.join('; ') + ': por eso van dentro del filtro.' : '';
}

function lineasRango_(v, diaCorte) {
  return [
    '• *Rep1*: filtra Fecha Vencimiento del *' + fechaDMA_(v.nominalDesde) + '* al *' + fechaDMA_(v.nominalHasta) + '* (' + fechaChat_(v.nominalDesde) + ' a ' + fechaChat_(v.nominalHasta) + ').',
    '• *Rep9*: con corte de ' + (diaCorte && diaCorte !== hoyKey_() ? fechaChat_(diaCorte) : 'hoy (' + fechaChat_(hoyKey_()) + ')') + ', todas las líneas, en pesos y en dólares.'
  ];
}

/** Manda el mismo texto por Chat y por correo (a NOTIFICAR_A). */
function notificarEquipo_(asunto, lineas, conMencion) {
  const url = urlApp_();
  const cuerpo = lineas.concat(url ? ['Cárgalos aquí: ' + url] : []);
  const res = { chat: null, correo: null };
  if (webhookChat_()) res.chat = chatEnviar_('*' + asunto + '*\n' + cuerpo.join('\n'), conMencion);
  const to = cfgStr_('NOTIFICAR_A', '');
  if (to) {
    try {
      const html = '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.5"><h3 style="margin:0 0 8px">' + asunto + '</h3>' +
        cuerpo.map(l => '<p style="margin:4px 0">' + l.replace(/\*([^*]+)\*/g, '<b>$1</b>').replace(/(https?:\/\/\S+)/g, '<a href="$1">$1</a>') + '</p>').join('') + '</div>';
      MailApp.sendEmail(to, '[Cobranza] ' + asunto, asunto + '\n\n' + cuerpo.join('\n').replace(/\*/g, ''), { htmlBody: html, name: 'Cobranza Preventiva' });
      res.correo = { ok: true };
    } catch (e) { res.correo = { ok: false, error: String(e.message || e) }; }
  }
  return res;
}

/** Qué falta hoy: descarga del día, atraso de una descarga anterior, o nada. */
function situacionDescarga_() {
  const ss = spreadsheet_();
  const sh1 = ss.getSheetByName(SHEETS.CACHE_REP1), sh9 = ss.getSheetByName(SHEETS.CACHE_REP9);
  const c1 = sh1 && sh1.getLastRow() >= 5 ? leerCorteMeta_(sh1) : { fechaKey: null }, c9 = sh9 && sh9.getLastRow() >= 5 ? leerCorteMeta_(sh9) : { fechaKey: null };
  const t = estadoTanda_({ rep1: c1, rep9: c9 });
  const fr = calcularFrescura_(c1, c9, t.hoy, t.longitud);
  const rep9Diario = t.modo === 'semana' || cfgNum_('MAX_EDAD_REP9_DIAS_HABILES', 0) === 0;
  const faltan = [];
  if (t.esHabil && t.inicioTanda) {
    if (!(c1.fechaKey && c1.fechaKey >= t.hoy)) faltan.push('Rep1');
    if (rep9Diario && !(c9.fechaKey && c9.fechaKey >= t.hoy)) faltan.push('Rep9');
  }
  const vencidos = [];
  if (!fr.rep1.ok) vencidos.push('Rep1');
  if (!fr.rep9.ok) vencidos.push('Rep9');
  const atraso = t.esHabil && !t.inicioTanda && vencidos.length > 0;
  return { t: t, c1: c1, c9: c9, fr: fr, faltan: faltan, vencidos: vencidos, atraso: atraso };
}

/** Dos líneas que explican hasta cuándo cubre una descarga y cuándo toca la siguiente. */
function lineasCobertura_(k, v) {
  const fin = sumarHabiles_(k, v.longitud - 1);
  const out = [fin === k ? '• Esta descarga cubre el envío del *' + fechaChat_(k) + '*.' : '• Esta descarga cubre los envíos del *' + fechaChat_(k) + '* al *' + fechaChat_(fin) + '*.'];
  const dows = diasDescarga_();
  if (dows) out.push('• La siguiente descarga toca el *' + fechaChat_(siguienteDescarga_(k, dows)) + '*.');
  return out;
}

/** Víspera: si el siguiente día hábil toca descargar, se avisa hoy. */
function avisoVisperaDescarga() {
  const hoy = hoyKey_();
  if (!esHabil_(hoy)) return;
  const sig = siguienteHabil_(addDays_(hoy, 1));
  if (!tocaDescargar_(sig)) return;
  const v = ventanaDescarga_(sig);
  const cuando = sig === addDays_(hoy, 1) ? 'Mañana' : 'El ' + nombreDia_(sig);
  const lineas = ['Descárgalos ' + (cuando === 'Mañana' ? 'mañana' : 'el ' + nombreDia_(sig)) + ' a primera hora (' + fechaChat_(sig) + '):'].concat(lineasRango_(v, sig));
  lineas.push('• Los reportes que tienes ahora valen hasta hoy: si no cargas los nuevos, ' + (cuando === 'Mañana' ? 'mañana' : 'ese día') + ' no sale ningún aviso.');
  lineas.push('• Los vencimientos de ese día ya no van en el filtro: sus avisos salieron con la descarga anterior.');
  lineas.push.apply(lineas, lineasCobertura_(sig, v));
  const nota = notaInhabiles_(v); if (nota) lineas.push('• ' + nota);
  notificarEquipo_(cuando + ' toca descargar los reportes de cobranza', lineas, false);
}

/** Mañana: hoy toca descargar, o se pasó una descarga. */
function recordatorioDescarga() {
  const s = situacionDescarga_(), t = s.t;
  if (!t.esHabil) return;
  if (t.inicioTanda) {
    if (!s.faltan.length) return;                         // ya se cargó todo
    const v = t.ventana;
    const lineas = lineasRango_(v, t.hoy).concat(lineasCobertura_(t.hoy, v), ['• Los vencimientos de hoy ya no van en el filtro: sus avisos salieron con la descarga anterior.']);
    const nota = notaInhabiles_(v); if (nota) lineas.push('• ' + nota);
    notificarEquipo_('Hoy toca descargar los reportes de cobranza', lineas, true);
  } else if (s.atraso) {
    const v = t.ventana;
    const lineas = ['Los reportes ' + s.vencidos.join(' y ') + ' ya no están al día, así que hoy no sale ningún aviso. Cárgalos hoy para retomar:'].concat(lineasRango_(v, t.hoy), lineasCobertura_(t.hoy, v));
    const nota = notaInhabiles_(v); if (nota) lineas.push('• ' + nota);
    notificarEquipo_('Atraso: faltó la descarga de reportes', lineas, true);
  } else if (t.modo !== 'semana' && cfgNum_('MAX_EDAD_REP9_DIAS_HABILES', 0) === 0) {
    notificarEquipo_('Hoy no toca descargar el Rep1, pero falta el Rep9', ['• *Rep9* con corte de hoy (' + fechaChat_(t.hoy) + ').'], true);
  }
}

/** Segundo aviso: si ya pasó la hora límite y los reportes no están cargados. */
function escalarDescarga() {
  const s = situacionDescarga_(), t = s.t;
  if (!t.esHabil) return;
  if (s.faltan.length) {
    const v = t.ventana;
    const detalle = s.faltan.map(x => x === 'Rep1' ? 'Rep1 (vencimientos del ' + fechaDMA_(v.nominalDesde) + ' al ' + fechaDMA_(v.nominalHasta) + ')' : 'Rep9 con corte de hoy');
    notificarEquipo_('Falta cargar reportes y hoy hay avisos por enviar', detalle.map(x => '• ' + x), true);
  } else if (s.atraso) {
    const v = t.ventana;
    notificarEquipo_('Siguen sin cargarse los reportes: hoy no sale ningún aviso', ['• ' + s.vencidos.join(' y ') + ' vencido(s). Rep1 del ' + fechaDMA_(v.nominalDesde) + ' al ' + fechaDMA_(v.nominalHasta) + '; Rep9 con corte de hoy.'], true);
  }
}

/** Resumen posterior a un envío (lo llama la plataforma y el envío automático). */
function chatResumenEnvio_(res, pendientesRevision, origen) {
  const lineas = ['*Avisos de cobranza (' + (origen || 'manual') + ')*',
    '• Enviados: *' + (res.enviados || 0) + '*' + (res.errores ? '  • Con error: *' + res.errores + '*' : '') + (res.omitidos ? '  • Omitidos: ' + res.omitidos : '')];
  if (res.pendientes && res.pendientes.length) lineas.push('• Quedaron *' + res.pendientes.length + '* por enviar (tiempo o cuota diaria agotados).');
  if (pendientesRevision && pendientesRevision.length) lineas.push('• Esperan revisión o tienen bloqueo: *' + pendientesRevision.length + '*. Revísalas en la plataforma.');
  if (cfgBool_('MODO_PRUEBA', false)) lineas.push('_Modo prueba: los correos fueron a un buzón interno._');
  return chatEnviar_(lineas.join('\n'), false);
}

// ─── Triggers ──────────────────────────────────────────────────────────────

/**
 * Crea (o recrea) los triggers diarios. Ejecutar una vez desde el editor o
 * desde Configuración. Apps Script lanza el trigger en algún momento de la
 * hora indicada.
 */
function instalarTriggers() {
  const manejadores = ['avisoVisperaDescarga', 'recordatorioDescarga', 'escalarDescarga', 'envioAutomaticoDiario', 'cronEnvioDiario'];
  ScriptApp.getProjectTriggers().forEach(t => { if (manejadores.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  const creados = [];
  const crear = (fn, hora) => { ScriptApp.newTrigger(fn).timeBased().everyDays(1).atHour(hora).nearMinute(5).inTimezone(TZ).create(); creados.push(fn + ' ~' + hora + ':05'); };
  crear('avisoVisperaDescarga', Math.round(cfgNum_('HORA_VISPERA_DESCARGA', 16)));
  crear('recordatorioDescarga', Math.round(cfgNum_('HORA_RECORDATORIO', 8)));
  crear('escalarDescarga', Math.round(cfgNum_('HORA_ESCALACION', 9)));
  if (cfgBool_('ENVIO_AUTOMATICO', false)) crear('envioAutomaticoDiario', Math.round(cfgNum_('HORA_ENVIO_AUTOMATICO', 10)));
  return { ok: true, triggers: creados };
}

function triggersActivos_() {
  return ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
}
