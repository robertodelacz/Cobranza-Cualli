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
      // se escapa primero y después se aplican negritas y enlaces: nada de lo que venga en el texto se interpreta como HTML
      const html = '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.5"><h3 style="margin:0 0 8px">' + escaparHtml_(asunto) + '</h3>' +
        cuerpo.map(l => '<p style="margin:4px 0">' + escaparHtml_(l).replace(/\*([^*]+)\*/g, '<b>$1</b>').replace(/(https?:\/\/[^\s<>"']+)/g, '<a href="$1">$1</a>') + '</p>').join('') + '</div>';
      MailApp.sendEmail(to, '[Cobranza] ' + asunto, asunto + '\n\n' + cuerpo.join('\n').replace(/\*/g, ''), { htmlBody: html, name: 'Cobranza Preventiva' });
      res.correo = { ok: true };
    } catch (e) { res.correo = { ok: false, error: String(e.message || e) }; }
  }
  return res;
}

/**
 * Qué falta hoy.
 *  Con días de descarga elegidos: el Rep9 se baja cada día hábil (corte de hoy) y el
 *  Rep1 solo cuando lo cargado ya no cubre los avisos de hoy (obligatorio) .
 *  Sin días elegidos: la regla anterior (Rep1 cada L días, Rep9 según MAX_EDAD_REP9).
 */
function situacionDescarga_() {
  const ss = spreadsheet_();
  const sh1 = ss.getSheetByName(SHEETS.CACHE_REP1), sh9 = ss.getSheetByName(SHEETS.CACHE_REP9);
  const c1 = sh1 && sh1.getLastRow() >= 5 ? leerCorteMeta_(sh1) : { fechaKey: null }, c9 = sh9 && sh9.getLastRow() >= 5 ? leerCorteMeta_(sh9) : { fechaKey: null };
  const cubre = maxFechaRep1_(sh1);
  const t = estadoTanda_({ rep1: Object.assign({}, c1, { cubreHasta: cubre }), rep9: c9 });
  const fr = calcularFrescura_(c1, c9, t.hoy, t.longitud, cubre);
  const semana = t.modo === 'semana';
  const faltan = [];
  if (semana) {
    // Rep1: hoy debe alcanzar hasta el último día antes de la siguiente descarga posible (con días naturales, el fin de semana)
    if (t.esHabil && (!fr.rep1.ok || (fr.rep1.hasta && fr.rep1.hasta < envioObligatorioHasta_(t.hoy)))) faltan.push('Rep1');
    if (t.esHabil && !fr.rep9.ok) faltan.push('Rep9');
  } else if (t.esHabil && t.inicioTanda) {
    if (!(c1.fechaKey && c1.fechaKey >= t.hoy)) faltan.push('Rep1');
    if (cfgNum_('MAX_EDAD_REP9_DIAS_HABILES', 0) === 0 && !(c9.fechaKey && c9.fechaKey >= t.hoy)) faltan.push('Rep9');
  }
  const vencidos = [];
  if (!fr.rep1.ok) vencidos.push('Rep1');
  if (!fr.rep9.ok) vencidos.push('Rep9');
  // atraso: no era día de descarga y ya hay un reporte vencido (sin calendario por días solo cuenta un día sin descarga)
  const atraso = t.esHabil && !t.inicioTanda && vencidos.length > 0;
  return { t: t, c1: c1, c9: c9, fr: fr, cubre: cubre, semana: semana, faltan: faltan, vencidos: vencidos, atraso: atraso };
}

/** Dos líneas que explican hasta cuándo cubre una descarga y cuándo toca la siguiente. */
function lineasCobertura_(k, v) {
  const fin = ultimoEnvioCiclo_(k, v.longitud);
  const out = [fin === k ? '• Esta descarga cubre el envío del *' + fechaChat_(k) + '*.' : '• Esta descarga cubre los envíos del *' + fechaChat_(k) + '* al *' + fechaChat_(fin) + '*.'];
  const dows = diasDescarga_();
  if (dows) out.push('• Si bajas más rango, cubre más días: el Rep1 vale hasta donde llegue lo que cargues.');
  return out;
}

/** ¿Mañana (siguiente día hábil) ya no estará cubierto por el Rep1? */
function rep1FaltaManana_(sig) {
  const dows = diasDescarga_();
  if (!dows) return tocaDescargar_(sig);
  const sh1 = spreadsheet_().getSheetByName(SHEETS.CACHE_REP1);
  const ult = ultimoEnvioCubierto_(maxFechaRep1_(sh1), sig);
  return !ult || ult < envioObligatorioHasta_(sig);
}

/** Víspera: si el siguiente día hábil hay que cargar el Rep1, se avisa hoy. */
function avisoVisperaDescarga() {
  const hoy = hoyKey_();
  if (!esHabil_(hoy)) return;
  const sig = siguienteHabil_(addDays_(hoy, 1));
  if (!rep1FaltaManana_(sig)) return;
  const v = ventanaDescarga_(sig);
  const cuando = sig === addDays_(hoy, 1) ? 'Mañana' : 'El ' + nombreDia_(sig);
  const dia = cuando === 'Mañana' ? 'mañana' : 'el ' + nombreDia_(sig);
  const lineas = ['Descárgalos ' + dia + ' a primera hora (' + fechaChat_(sig) + '):'].concat(lineasRango_(v, sig));
  const ult = ultimoEnvioCubierto_(maxFechaRep1_(spreadsheet_().getSheetByName(SHEETS.CACHE_REP1)), hoy);
  if (ult && ult >= sig) lineas.push('• Lo que tienes cargado alcanza hasta el ' + fechaChat_(ult) + ', pero no cubre los envíos que siguen (fin de semana o inhábiles): sin Rep1 nuevo, esos días no sale ningún aviso.');
  else lineas.push('• Lo que tienes cargado llega hasta ' + (ult && ult >= hoy ? 'el ' + fechaChat_(ult) : 'hoy') + ': si no cargas el Rep1 nuevo, ' + dia + ' no sale ningún aviso.');
  lineas.push('• Los vencimientos de ese día ya no van en el filtro: sus avisos salieron con la descarga anterior.');
  lineas.push.apply(lineas, lineasCobertura_(sig, v));
  const nota = notaInhabiles_(v); if (nota) lineas.push('• ' + nota);
  notificarEquipo_(cuando + ' toca descargar los reportes de cobranza', lineas, false);
}

/** Mañana: qué hay que bajar hoy. */
function recordatorioDescarga() {
  const s = situacionDescarga_(), t = s.t;
  if (!t.esHabil) return;
  if (s.semana) {
    const rep1 = s.faltan.indexOf('Rep1') >= 0, rep9 = s.faltan.indexOf('Rep9') >= 0;
    if (!rep1 && !rep9) return;
    const v = t.ventana, lineas = [];
    let titulo;
    if (rep1) {
      lineas.push('• *Rep1*: filtra Fecha Vencimiento del *' + fechaDMA_(v.nominalDesde) + '* al *' + fechaDMA_(v.nominalHasta) + '* (' + fechaChat_(v.nominalDesde) + ' a ' + fechaChat_(v.nominalHasta) + ').');
      lineas.push.apply(lineas, lineasCobertura_(t.hoy, v));
      lineas.push('• Los vencimientos de hoy ya no van en el filtro: sus avisos salieron con la descarga anterior.');
      const nota = notaInhabiles_(v); if (nota) lineas.push('• ' + nota);
    }
    if (rep9) lineas.push('• *Rep9*: con corte de hoy (' + fechaChat_(t.hoy) + '), todas las líneas, en pesos y en dólares.');
    if (rep1 && rep9) titulo = t.inicioTanda ? 'Hoy toca descargar los reportes de cobranza' : 'Atraso: el Rep1 ya no cubre los avisos de hoy';
    else if (rep1) titulo = t.inicioTanda ? 'Hoy toca descargar el Rep1' : 'Atraso: el Rep1 ya no cubre los avisos de hoy';
    else titulo = 'Hoy baja el Rep9 con corte de hoy';
    notificarEquipo_(titulo, lineas, true);
    return;
  }
  if (t.inicioTanda) {
    if (!s.faltan.length) return;                         // ya se cargó todo
    const v = t.ventana;
    const lineas = lineasRango_(v, t.hoy).concat(lineasCobertura_(t.hoy, v), ['• Los vencimientos de hoy ya no van en el filtro: sus avisos salieron con la descarga anterior.']);
    const nota = notaInhabiles_(v); if (nota) lineas.push('• ' + nota);
    notificarEquipo_('Hoy toca descargar los reportes de cobranza', lineas, true);
  } else if (s.atraso) {
    const v = t.ventana;
    const lineas = ['Los reportes ' + s.vencidos.join(' y ') + (permitirViejos_() ? ' ya no están al día: los avisos de hoy saldrían con saldos viejos. Cárgalos hoy para actualizarlos:' : ' ya no están al día, así que hoy no sale ningún aviso. Cárgalos hoy para retomar:')].concat(lineasRango_(v, t.hoy), lineasCobertura_(t.hoy, v));
    const nota = notaInhabiles_(v); if (nota) lineas.push('• ' + nota);
    notificarEquipo_('Atraso: faltó la descarga de reportes', lineas, true);
  } else if (cfgNum_('MAX_EDAD_REP9_DIAS_HABILES', 0) === 0) {
    notificarEquipo_('Hoy no toca descargar el Rep1, pero falta el Rep9', ['• *Rep9* con corte de hoy (' + fechaChat_(t.hoy) + ').'], true);
  }
}

/**
 * Antes del envío automático: si van a salir avisos con un Rep9 (o Rep1) que no es el de hoy, el equipo se entera
 * con tiempo para descartar a quien ya pagó o cargar el Rep9 de hoy.
 */
function advertirEnvioConSaldosViejos_(s) {
  if (!cfgBool_('ENVIO_AUTOMATICO', false) || !permitirViejos_()) return;
  if (s.fr.rep9.ok && s.fr.rep1.ok) return;
  const calc = calcularCola_();
  if (!calc.ok) return;
  const salen = calc.items.filter(i => i.estado === 'LISTA' && i.accion);
  if (!salen.length) return;
  const hora = Math.round(cfgNum_('HORA_ENVIO_AUTOMATICO', 10));
  const k9 = calc.frescura.rep9.corte && calc.frescura.rep9.corte.fechaKey;
  const lineas = ['• A las *' + hora + ':00* saldrán *' + salen.length + '* avisos' + (!calc.frescura.rep9.ok && k9 ? ' con los saldos del Rep9 del *' + fechaChat_(k9) + '*' : '') + '.'];
  if (!calc.frescura.rep9.ok) lineas.push('• Si algún cliente ya pagó o su saldo cambió, carga el Rep9 de hoy (se actualizan solos) o descarta ese aviso en el Centro de avisos.');
  if (!calc.frescura.rep1.ok) lineas.push('• El Rep1 cargado ya no cubre todos los vencimientos de hoy: puede faltar algún aviso.');
  notificarEquipo_('Hoy saldrán avisos con saldos que no son de hoy', lineas, true);
}

/** Segundo aviso: si ya pasó la hora límite y los reportes no están cargados. */
function escalarDescarga() {
  const s = situacionDescarga_(), t = s.t;
  if (!t.esHabil) return;
  try { advertirEnvioConSaldosViejos_(s); } catch (e) { logErr_('aviso previo al envío automático', e); }
  if (s.semana) {
    if (!s.faltan.length) return;
    const v = t.ventana;
    const detalle = s.faltan.map(x => x === 'Rep1' ? 'Rep1 (vencimientos del ' + fechaDMA_(v.nominalDesde) + ' al ' + fechaDMA_(v.nominalHasta) + ')' : 'Rep9 con corte de hoy');
    notificarEquipo_(permitirViejos_() ? 'Faltan reportes: los avisos de hoy saldrían con saldos viejos' : 'Faltan reportes: hoy no sale ningún aviso hasta cargarlos', detalle.map(x => '• ' + x), true);
    return;
  }
  if (s.faltan.length) {
    const v = t.ventana;
    const detalle = s.faltan.map(x => x === 'Rep1' ? 'Rep1 (vencimientos del ' + fechaDMA_(v.nominalDesde) + ' al ' + fechaDMA_(v.nominalHasta) + ')' : 'Rep9 con corte de hoy');
    notificarEquipo_('Falta cargar reportes y hoy hay avisos por enviar', detalle.map(x => '• ' + x), true);
  } else if (s.atraso) {
    const v = t.ventana;
    notificarEquipo_(permitirViejos_() ? 'Siguen sin cargarse los reportes: los avisos de hoy saldrán con saldos viejos' : 'Siguen sin cargarse los reportes: hoy no sale ningún aviso', ['• ' + s.vencidos.join(' y ') + ' vencido(s). Rep1 del ' + fechaDMA_(v.nominalDesde) + ' al ' + fechaDMA_(v.nominalHasta) + '; Rep9 con corte de hoy.'], true);
  }
}

/** Resumen posterior a un envío (lo llama la plataforma y el envío automático). */
function chatResumenEnvio_(res, pendientesRevision, origen) {
  const lineas = ['*Avisos de cobranza (' + (origen || 'manual') + ')*',
    '• Enviados: *' + (res.enviados || 0) + '*' + (res.errores ? '  • Con error: *' + res.errores + '*' : '') + (res.omitidos ? '  • Omitidos: ' + res.omitidos : '')];
  if (res.pendientes && res.pendientes.length) lineas.push('• Quedaron *' + res.pendientes.length + '* por enviar (tiempo o cuota diaria agotados).');
  if (res.conSaldosViejos) lineas.push('• Salieron con los saldos del Rep9 del *' + fechaChat_(res.conSaldosViejos) + '* (no era el de hoy).');
  if (pendientesRevision && pendientesRevision.length) lineas.push('• Esperan revisión o tienen bloqueo: *' + pendientesRevision.length + '*. Revísalas en la plataforma.');
  if (cfgBool_('MODO_PRUEBA', false)) lineas.push('_Modo prueba: los correos fueron a un buzón interno._');
  return chatEnviar_(lineas.join('\n'), false);
}

// ─── Resumen de próximos vencimientos (Chat) ───────────────────────────────

/** Texto del resumen: clientes que pagan hoy y en los próximos N días, con su total a pagar. */
function textoResumenVencimientos_(dias) {
  const c = calcularCola_();
  if (!c.ok) return { ok: false, error: c.error };
  const hoy = hoyKey_(), hasta = addDays_(hoy, Math.max(1, dias));
  const its = c.items.filter(i => i.fechaPago >= hoy && i.fechaPago <= hasta);
  if (!its.length) return { ok: true, vacio: true, texto: '', clientes: 0 };
  let idsRes = { ids: {} }; try { idsRes = leerIdsClientes_(false); } catch (e) {}
  const ids = (idsRes && idsRes.ids) || {};
  const porDia = {}; its.forEach(i => { (porDia[i.fechaPago] = porDia[i.fechaPago] || []).push(i); });
  const MAX_POR_DIA = 12, fecha = k => { const d = diffDays_(hoy, k); return fechaChat_(k) + (d === 0 ? ' · hoy' : d === 1 ? ' · mañana' : ''); };
  const sumaPorMoneda = arr => { const m = {}; arr.forEach(i => { m[i.moneda] = (m[i.moneda] || 0) + i.desglose.total; }); return Object.keys(m).sort().map(k => formatearMoney_(m[k], k) + (k === 'MXN' ? ' MXN' : '')).join(' y '); };
  const f9 = c.frescura && c.frescura.rep9;
  const lineas = ['*Próximos vencimientos de pago* (' + fechaChat_(hoy) + ' al ' + fechaChat_(hasta) + ')'];
  if (f9 && !f9.ok && f9.corte && f9.corte.fechaKey) lineas.push('_Saldos del Rep9 del ' + fechaChat_(f9.corte.fechaKey) + ', no de hoy._');
  Object.keys(porDia).sort().forEach(k => {
    const arr = porDia[k].slice().sort((a, b) => b.desglose.total - a.desglose.total);
    lineas.push('', '*' + fecha(k) + '* — ' + arr.length + (arr.length === 1 ? ' cliente' : ' clientes') + ' · ' + sumaPorMoneda(arr));
    arr.slice(0, MAX_POR_DIA).forEach(i => {
      const atraso = i.desglose.capVencido + i.desglose.intVencidos + i.desglose.moratoriosAcum + i.desglose.moratoriosProy;
      lineas.push('• ' + (ids[i.linea] ? ids[i.linea] + ' · ' : '') + i.cliente + ' — ' + formatearMoney_(i.desglose.total, i.moneda) + (i.moneda === 'MXN' ? '' : ' ' + i.moneda) + (atraso > 0.005 ? ' (incluye atraso ' + formatearMoney_(atraso, i.moneda) + ')' : ''));
    });
    if (arr.length > MAX_POR_DIA) lineas.push('… y ' + (arr.length - MAX_POR_DIA) + ' más en la plataforma.');
  });
  lineas.push('', '*Total del periodo:* ' + sumaPorMoneda(its));
  const url = urlApp_(); if (url) lineas.push('Detalle: ' + url);
  let texto = lineas.join('\n');
  if (texto.length > 3900) texto = texto.slice(0, 3850).replace(/\n[^\n]*$/, '') + '\n… (resumen recortado, ve el detalle en la plataforma)';
  return { ok: true, texto: texto, clientes: its.length, sinIds: !(idsRes && idsRes.ok) };
}

/** Arma y publica el resumen. manual = desde el botón de la plataforma (siempre publica); automático = solo si hay algo. */
function resumenVencimientosChat_(manual) {
  const r = textoResumenVencimientos_(Math.round(cfgNum_('CHAT_RESUMEN_DIAS', 3)));
  if (!r.ok) return r;
  if (r.vacio) return { ok: true, enviado: false, vacio: true, mensaje: 'No hay vencimientos en los próximos días.' };
  const env = chatEnviar_(r.texto, false);
  if (!env.ok) return { ok: false, error: env.error };
  return { ok: true, enviado: true, clientes: r.clientes };
}

/** Trigger diario (días hábiles): publica el resumen de vencimientos en el Chat. */
function resumenVencimientosDiario() {
  if (!cfgBool_('CHAT_RESUMEN_VENCIMIENTOS', true)) return;
  if (!esHabil_(hoyKey_()) || !webhookChat_()) return;
  try { resumenVencimientosChat_(false); } catch (e) { logErr_('resumen de vencimientos', e); }
}

// ─── Triggers ──────────────────────────────────────────────────────────────

/**
 * Crea (o recrea) los triggers diarios. Ejecutar una vez desde el editor o
 * desde Configuración. Apps Script lanza el trigger en algún momento de la
 * hora indicada.
 */
function instalarTriggers() {
  const manejadores = ['avisoVisperaDescarga', 'recordatorioDescarga', 'escalarDescarga', 'envioAutomaticoDiario', 'cronEnvioDiario', 'respaldoSemanal', 'revisarRebotes', 'resumenVencimientosDiario', 'seguimientoCobranzaDiario'];
  ScriptApp.getProjectTriggers().forEach(t => { if (manejadores.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  const creados = [];
  const crear = (fn, hora) => { ScriptApp.newTrigger(fn).timeBased().everyDays(1).atHour(hora).nearMinute(5).inTimezone(TZ).create(); creados.push(fn + ' ~' + hora + ':05'); };
  crear('avisoVisperaDescarga', Math.round(cfgNum_('HORA_VISPERA_DESCARGA', 16)));
  crear('recordatorioDescarga', Math.round(cfgNum_('HORA_RECORDATORIO', 8)));
  crear('escalarDescarga', Math.round(cfgNum_('HORA_ESCALACION', 9)));
  if (cfgBool_('CHAT_RESUMEN_VENCIMIENTOS', true)) crear('resumenVencimientosDiario', Math.round(cfgNum_('HORA_RESUMEN_VENCIMIENTOS', 9)));
  if (cfgBool_('CHAT_SEGUIMIENTO', true)) crear('seguimientoCobranzaDiario', Math.round(cfgNum_('HORA_SEGUIMIENTO', 12)));
  if (cfgBool_('ENVIO_AUTOMATICO', false)) crear('envioAutomaticoDiario', Math.round(cfgNum_('HORA_ENVIO_AUTOMATICO', 10)));
  if (cfgBool_('RESPALDO_SEMANAL', true)) {
    ScriptApp.newTrigger('respaldoSemanal').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(6).nearMinute(30).inTimezone(TZ).create();
    creados.push('respaldoSemanal ~lunes 6:30');
  }
  if (cfgBool_('REVISAR_REBOTES', false)) { ScriptApp.newTrigger('revisarRebotes').timeBased().everyHours(1).create(); creados.push('revisarRebotes cada hora'); }
  return { ok: true, triggers: creados };
}

function triggersActivos_() {
  return ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
}
