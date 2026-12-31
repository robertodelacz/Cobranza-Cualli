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

/**
 * Publica un mensaje en el Chat como tarjeta (más ordenada y legible que el texto plano).
 * Todos los mensajes de la plataforma se escriben con la misma gramática sencilla y aquí se
 * convierten en tarjeta (ver tarjetaDeTexto_). Si Chat rechaza la tarjeta, se manda como texto.
 * Devuelve { ok, codigo, error }.
 */
function chatEnviar_(texto, conMencion) {
  const url = webhookChat_();
  if (!url) return { ok: false, error: 'No hay webhook de Chat configurado.' };
  const post = payload => {
    const resp = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true, payload: JSON.stringify(payload) });
    return resp.getResponseCode();
  };
  try {
    const plano = (conMencion ? mencionChat_() : '') + texto;
    let code = 0;
    if (cfgBool_('CHAT_TARJETAS', true)) {
      const card = tarjetaDeTexto_(texto);
      const payload = { fallbackText: plano, cardsV2: [{ cardId: 'cobranza', card: card }] };
      const men = conMencion ? mencionChat_() : '';
      if (men) payload.text = men + (card.header ? card.header.title : '');
      code = post(payload);
      if (code >= 200 && code < 300) return { ok: true, codigo: code };
    }
    code = post({ text: plano });                        // respaldo: texto plano
    return code >= 200 && code < 300 ? { ok: true, codigo: code, sinTarjeta: true } : { ok: false, codigo: code, error: 'Chat respondió ' + code };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

/** *negritas* y _cursivas_ del texto del Chat al HTML que aceptan las tarjetas (escapado primero). */
function htmlChat_(s) {
  return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/\*([^*\n]+)\*/g, '<b>$1</b>').replace(/(^|[\s(])_([^_\n]+)_(?=$|[\s).,:;])/g, '$1<i>$2</i>');
}

/**
 * Convierte el texto de un mensaje en una tarjeta de Google Chat (cardsV2).
 *  · 1.ª línea "*Título* (subtítulo)"           → encabezado de la tarjeta.
 *  · "## Sección" o una línea sola "*Sección* (n)" → nueva sección con su título.
 *  · "• texto — detalle"                         → renglón: el texto arriba y el detalle abajo, en gris.
 *  · "_nota_"                                    → nota en gris.
 *  · "Detalle: https://…" / "Cárgalos aquí: …"   → botón para abrir la plataforma.
 *  · cualquier otra línea                        → párrafo.
 */
function tarjetaDeTexto_(texto) {
  const lineas = String(texto || '').split('\n');
  let primera = (lineas.shift() || '').trim();
  const m = primera.match(/^(\S+\s+)?\*([^*]+)\*\s*(?:\((.+)\))?\s*:?\s*(.*)$/);
  let titulo = primera.replace(/\*/g, ''), subtitulo = '';
  if (m) { titulo = ((m[1] || '') + m[2]).trim(); subtitulo = [m[3] || '', m[4] || ''].filter(Boolean).join(' · '); }
  const card = { header: { title: titulo.slice(0, 200) }, sections: [] };
  if (subtitulo) card.header.subtitle = subtitulo.slice(0, 200);
  let sec = { widgets: [] }, boton = '';
  const cerrar = () => {
    if (!sec.widgets.length) return;
    if (sec.widgets.length > 7) { sec.collapsible = true; sec.uncollapsibleWidgetsCount = 6; }
    card.sections.push(sec);
  };
  lineas.forEach(raw => {
    const l = raw.trim();
    if (!l) return;
    const url = l.match(/^(Detalle|Cárgalos aquí|Abrir|Plataforma):\s*(https?:\/\/\S+)$/i);
    if (url) { boton = url[2]; return; }
    const h = l.match(/^##\s+(.+)$/) || l.match(/^\*([^*]+)\*(\s*\([^)]*\))?$/);
    if (h) { cerrar(); sec = { header: htmlChat_((h[1] + (h[2] || '')).trim()), widgets: [] }; return; }
    if (/^[•·-]\s+/.test(l)) {
      const cuerpo = l.replace(/^[•·-]\s+/, ''), partes = cuerpo.split(' — ');
      const w = { decoratedText: { text: htmlChat_(partes[0]), wrapText: true } };
      if (partes.length > 1) w.decoratedText.bottomLabel = partes.slice(1).join(' — ').replace(/\*/g, '');
      sec.widgets.push(w);
      return;
    }
    if (/^_.+_$/.test(l)) { sec.widgets.push({ textParagraph: { text: '<font color="#6B7280"><i>' + htmlChat_(l.slice(1, -1)) + '</i></font>' } }); return; }
    sec.widgets.push({ textParagraph: { text: htmlChat_(l) } });
  });
  cerrar();
  if (boton) card.sections.push({ widgets: [{ buttonList: { buttons: [{ text: 'Abrir la plataforma', onClick: { openLink: { url: boton } } }] } }] });
  if (!card.sections.length) card.sections.push({ widgets: [{ textParagraph: { text: htmlChat_(titulo) } }] });
  return card;
}

/** "jueves 31 de diciembre" */
function fechaChatLarga_(k) {
  return nombreDia_(k) + ' ' + Number(k.slice(8, 10)) + ' de ' + ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'][Number(k.slice(5, 7)) - 1];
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

/** Manda el mismo mensaje por Chat (como tarjeta) y por correo (a NOTIFICAR_A). subtitulo va junto al título. */
function notificarEquipo_(asunto, lineas, conMencion, subtitulo, textoUrl) {
  const url = urlApp_();
  const cuerpo = lineas.concat(url ? [(textoUrl || 'Cárgalos aquí') + ': ' + url] : []);
  const mm = asunto.match(/^([^A-Za-zÁÉÍÓÚáéíóú¿¡\s]+)\s+(.*)$/), titulo = mm ? mm[1] + ' *' + mm[2] + '*' : '*' + asunto + '*';
  const res = { chat: null, correo: null };
  if (webhookChat_()) res.chat = chatEnviar_(titulo + (subtitulo ? ' (' + subtitulo + ')' : '') + '\n' + cuerpo.join('\n'), conMencion);
  const to = parsearDestinatarios_(cfgStr_('NOTIFICAR_A', '')).join(',');   // uno o varios, separados por coma o punto y coma
  if (to) {
    try {
      const limpio = asunto.replace(/^[^A-Za-zÁÉÍÓÚáéíóú¿¡]+/, '');
      // se escapa primero y después se aplican negritas y enlaces: nada de lo que venga en el texto se interpreta como HTML
      const linea = l => /^##\s+/.test(l) ? '<h4 style="margin:14px 0 4px;color:#111">' + escaparHtml_(l.replace(/^##\s+/, '')) + '</h4>'
        : '<p style="margin:4px 0' + (/^_.*_$/.test(l) ? ';color:#6B7280;font-style:italic' : '') + '">' + escaparHtml_(l.replace(/^_(.*)_$/, '$1')).replace(/\*([^*]+)\*/g, '<b>$1</b>').replace(/ — /g, ' · ').replace(/(https?:\/\/[^\s<>"']+)/g, '<a href="$1">$1</a>') + '</p>';
      const html = '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.5"><h3 style="margin:0 0 4px">' + escaparHtml_(limpio) + '</h3>' + (subtitulo ? '<p style="margin:0 0 10px;color:#6B7280">' + escaparHtml_(subtitulo) + '</p>' : '') +
        cuerpo.map(linea).join('') + '</div>';
      MailApp.sendEmail(to, '[Cobranza] ' + limpio, limpio + (subtitulo ? ' (' + subtitulo + ')' : '') + '\n\n' + cuerpo.map(l => l.replace(/^##\s+/, '').replace(/ — /g, ' · ')).join('\n').replace(/\*/g, ''), { htmlBody: html, name: 'Cobranza Preventiva' });
      res.correo = { ok: true };
    } catch (e) { res.correo = { ok: false, error: String(e.message || e) }; }
  }
  return res;
}

/** Sección del Rep1 para una descarga hecha el día k: el filtro exacto, qué envíos cubre y la siguiente descarga. */
function seccionRep1Chat_(k, v) {
  const out = ['## Rep1 · vencimientos',
    '• Filtra *Fecha Vencimiento* del *' + fechaDMA_(v.nominalDesde) + '* al *' + fechaDMA_(v.nominalHasta) + '* — ' + fechaChat_(v.nominalDesde) + ' a ' + fechaChat_(v.nominalHasta) + ', producto 304, por línea de crédito'];
  const fin = ultimoEnvioCiclo_(k, v.longitud), dows = diasDescarga_(), sig = dows ? siguienteDescarga_(k, dows) : null;
  out.push('• Cubre los avisos ' + (fin === k ? 'del *' + fechaChat_(k) + '*' : 'del *' + fechaChat_(k) + '* al *' + fechaChat_(fin) + '*') + (sig ? ' — la siguiente descarga es el ' + fechaChatLarga_(sig) : ''));
  const nota = notaInhabiles_(v); if (nota) out.push('_' + nota + '_');
  return out;
}

/** Sección del Rep9: corte del día k. */
function seccionRep9Chat_(k) {
  return ['## Rep9 · saldos', '• Corte del *' + (k === hoyKey_() ? 'día de hoy' : fechaChat_(k)) + '* (' + fechaDMA_(k) + ') — todas las líneas, en pesos y en dólares'];
}

/** "Ya está cargado": quién y a qué hora, para que el equipo no lo vuelva a bajar. */
function lineaCargadoChat_(nombre, c) {
  const h = String(c && c.fechaHora || '').slice(11, 16), u = String(c && c.usuario || '').split('@')[0];
  return '• ✅ ' + nombre + ' ya está cargado' + (h ? ' — a las ' + h + (u ? ' por ' + u : '') : '');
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
  try { avisarCambiosMonto_(hoy, sig); } catch (e) { logErr_('aviso de importes que cambiaron', e); }
  if (!rep1FaltaManana_(sig)) return;
  const v = ventanaDescarga_(sig);
  const manana = sig === addDays_(hoy, 1);
  const lineas = ['Descárgalo a primera hora, junto con el Rep9 de ese día.'].concat(seccionRep1Chat_(sig, v));
  const ult = ultimoEnvioCubierto_(maxFechaRep1_(spreadsheet_().getSheetByName(SHEETS.CACHE_REP1)), hoy);
  lineas.push('## Lo que hay cargado');
  if (ult && ult >= sig) lineas.push('• Alcanza hasta el *' + fechaChat_(ult) + '* — no cubre los envíos que siguen: sin el Rep1 nuevo, esos días no sale ningún aviso');
  else lineas.push('• Llega hasta ' + (ult && ult >= hoy ? 'el *' + fechaChat_(ult) + '*' : '*hoy*') + ' — sin el Rep1 nuevo, ' + (manana ? 'mañana' : 'el ' + nombreDia_(sig)) + ' no sale ningún aviso');
  notificarEquipo_('🗓️ ' + (manana ? 'Mañana' : 'El ' + nombreDia_(sig)) + ' toca descargar el Rep1', lineas, false, fechaChatLarga_(sig));
}

/** Mañana: qué hay que bajar hoy. */
function recordatorioDescarga() {
  const s = situacionDescarga_(), t = s.t;
  if (!t.esHabil) return;
  if (s.semana) {
    const rep1 = s.faltan.indexOf('Rep1') >= 0, rep9 = s.faltan.indexOf('Rep9') >= 0;
    if (!rep1 && !rep9) return;
    const v = t.ventana, dows = diasDescarga_();
    let lineas = [];
    if (rep9) lineas = lineas.concat(seccionRep9Chat_(t.hoy));
    if (rep1) lineas = lineas.concat(seccionRep1Chat_(t.hoy, v));
    else if (dows) { const sig = siguienteDescarga_(t.hoy, dows); if (sig) lineas.push('## Rep1 · vencimientos', '• Hoy no toca — lo cargado cubre los avisos; la siguiente descarga es el ' + fechaChatLarga_(sig)); }
    if (!rep9 && s.c9 && s.c9.fechaKey === t.hoy) lineas.push('## Ya cargado', lineaCargadoChat_('El Rep9 de hoy', s.c9));
    let titulo;
    if (rep1 && !t.inicioTanda) titulo = '⚠️ Atraso: el Rep1 ya no cubre los avisos de hoy';
    else if (rep1 && rep9) titulo = '📥 Hoy toca descargar el Rep1 y el Rep9';
    else if (rep1) titulo = '📥 Hoy toca descargar el Rep1';
    else titulo = '📥 Hoy toca descargar el Rep9';
    notificarEquipo_(titulo, lineas, true, fechaChatLarga_(t.hoy));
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
  const lineas = ['• A las *' + hora + ':00* saldrán *' + salen.length + '* avisos' + (!calc.frescura.rep9.ok && k9 ? ' — con los saldos del Rep9 del ' + fechaChat_(k9) : '')];
  if (!calc.frescura.rep9.ok) lineas.push('• Si algún cliente ya pagó o su saldo cambió — carga el Rep9 de hoy (los avisos se actualizan solos) o descarta ese aviso');
  if (!calc.frescura.rep1.ok) lineas.push('• El Rep1 cargado ya no cubre todos los vencimientos de hoy — puede faltar algún aviso');
  notificarEquipo_('⚠️ Hoy saldrán avisos con saldos que no son de hoy', lineas, true, fechaChatLarga_(hoyKey_()));
}

/**
 * Segundos avisos que saldrán con un importe distinto al que ya se le avisó al cliente. Se avisa la tarde anterior
 * (todo lo que sale hasta el siguiente día hábil, incluidos fines de semana e inhábiles) y por la mañana, antes del envío.
 */
function avisarCambiosMonto_(hoy, hasta) {
  const calc = calcularCola_();
  if (!calc.ok) return 0;
  const sale = i => i.accion ? hoy : i.programadaPara;
  const lista = calc.items.filter(i => i.cambioMonto && !i.cambioMonto.confirmado && sale(i) && sale(i) <= hasta)
    .sort((a, b) => Math.abs(b.cambioMonto.diferencia) - Math.abs(a.cambioMonto.diferencia));
  if (!lista.length) return 0;
  const MAX = 12, n = lista.length;
  const lineas = ['*No salen hasta que alguien confirme el importe.* Si es correcto, toca “Confirmar importe”; si no, “No enviar” o ajusta el saldo.'];
  lista.slice(0, MAX).forEach(i => lineas.push('## ' + i.cliente, '• Línea ' + i.linea + ', toca ' + (sale(i) === hoy ? '*hoy*' : 'el *' + fechaChat_(sale(i)) + '*') + ' — ' + textoCambioMonto_(i.cambioMonto, i.moneda)));
  if (n > MAX) lineas.push('_Y ' + (n - MAX) + ' más en Inicio._');
  notificarEquipo_('⚠️ ' + (n === 1 ? 'Un segundo aviso cambió' : n + ' segundos avisos cambiaron') + ' de importe', lineas, true, fechaChatLarga_(hoy), 'Plataforma');
  return n;
}

/** Segundo aviso: si ya pasó la hora límite y los reportes no están cargados. */
function escalarDescarga() {
  const s = situacionDescarga_(), t = s.t;
  if (!t.esHabil) return;
  try { avisarCambiosMonto_(t.hoy, t.hoy); } catch (e) { logErr_('aviso de importes que cambiaron', e); }
  try { advertirEnvioConSaldosViejos_(s); } catch (e) { logErr_('aviso previo al envío automático', e); }
  if (s.semana) {
    if (!s.faltan.length) return;
    const v = t.ventana;
    const detalle = s.faltan.map(x => x === 'Rep1' ? '• *Rep1* — Fecha Vencimiento del ' + fechaDMA_(v.nominalDesde) + ' al ' + fechaDMA_(v.nominalHasta) : '• *Rep9* — corte de hoy (' + fechaDMA_(t.hoy) + ')');
    const efecto = permitirViejos_() ? 'Mientras no se carguen, los avisos de hoy salen con saldos viejos.' : 'Mientras no se carguen, hoy no sale ningún aviso.';
    notificarEquipo_('⏰ Siguen faltando reportes', ['## Falta cargar'].concat(detalle, ['_' + efecto + '_']), true, fechaChatLarga_(t.hoy));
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
  const lineas = ['✉️ *Avisos enviados* (' + (origen === 'automático' || origen === 'AUTO' ? 'envío automático' : 'envío ' + (origen || 'manual')) + ' · ' + fechaChat_(hoyKey_()) + ')',
    '• Enviados: *' + (res.enviados || 0) + '*' + (res.errores ? ' · Con error: *' + res.errores + '*' : '') + (res.omitidos ? ' · Omitidos: ' + res.omitidos : '')];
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
  const lineas = ['📅 *Próximos vencimientos de pago* (' + fechaChat_(hoy) + ' al ' + fechaChat_(hasta) + ')'];
  if (f9 && !f9.ok && f9.corte && f9.corte.fechaKey) lineas.push('_Saldos del Rep9 del ' + fechaChat_(f9.corte.fechaKey) + ', no de hoy._');
  Object.keys(porDia).sort().forEach(k => {
    const arr = porDia[k].slice().sort((a, b) => b.desglose.total - a.desglose.total);
    lineas.push('', '## ' + fecha(k) + ' · ' + arr.length + (arr.length === 1 ? ' cliente' : ' clientes') + ' · ' + sumaPorMoneda(arr));
    arr.slice(0, MAX_POR_DIA).forEach(i => {
      const atraso = i.desglose.capVencido + i.desglose.intVencidos + i.desglose.moratoriosAcum + i.desglose.moratoriosProy;
      lineas.push('• *' + i.cliente + '* · ' + formatearMoney_(i.desglose.total, i.moneda) + (i.moneda === 'MXN' ? '' : ' ' + i.moneda) + ' — ' + (ids[i.linea] ? ids[i.linea] + ' · ' : '') + 'Línea ' + i.linea + (atraso > 0.005 ? ' · incluye atraso ' + formatearMoney_(atraso, i.moneda) : ''));
    });
    if (arr.length > MAX_POR_DIA) lineas.push('… y ' + (arr.length - MAX_POR_DIA) + ' más en la plataforma.');
  });
  lineas.push('', '## Total del periodo', '• *' + sumaPorMoneda(its) + '* — ' + its.length + (its.length === 1 ? ' cliente' : ' clientes'));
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

// ─── Vigilante: ¿salieron los avisos de hoy? ───────────────────────────────

/** Qué avisos tocaban hoy, cuáles salieron y por qué faltan los demás. Solo lee. */
function revisarEnviosDelDia_() {
  const hoy = hoyKey_(), calc = calcularCola_();
  if (!calc.ok) return { ok: false, error: calc.error };
  const salieron = new Set(), conError = new Set();
  bitacoraRegistros_(1500).forEach(b => {
    if (b.timestamp.slice(0, 10) !== hoy || !(esTipoPrevio_(b.tipo) || esTipoVispera_(b.tipo))) return;
    if (b.status === 'ENVIADO') salieron.add(b.linea + '|' + b.fechaVenc); else if (b.status === 'ERROR') conError.add(b.linea + '|' + b.fechaVenc);
  });
  const auto = cfgBool_('ENVIO_AUTOMATICO', false), pausa = !cfgBool_('CORREOS_ACTIVOS', true);
  const faltan = calc.items.filter(i => i.accion).map(i => ({ linea: i.linea, cliente: i.cliente, aviso: i.accion === 'VISPERA' ? '2º aviso' : '1er aviso', pago: i.fechaPago,
    motivo: pausa ? 'El envío de correos está en pausa' : i.bloqueos.length ? i.bloqueos[0].texto : i.estado === 'REVISAR' ? 'Espera revisión: ' + (i.alertas.find(a => a.nivel === 'warn') || { texto: '' }).texto
      : conError.has(i.key) ? 'El correo dio error al enviarse' : auto ? 'Estaba listo y el envío automático no lo mandó' : 'Está listo y nadie lo ha enviado (el envío automático está apagado)' }));
  return { ok: true, hoy: hoy, enviados: salieron.size, faltan: faltan, tocaban: salieron.size + faltan.length, rep1Cubre: !!calc.frescura.rep1.ok };
}

/** Trigger diario, también en fin de semana: confirma que salió todo o avisa qué faltó (Chat y correo). */
function vigilanteEnvios() {
  if (!cfgBool_('VIGILANTE_ENVIOS', true) || cfgBool_('MODO_PRUEBA', false)) return { ok: true, omitido: true };
  let r; try { r = revisarEnviosDelDia_(); } catch (e) { logErr_('vigilante de envíos', e); r = { ok: false, error: String(e && e.message ? e.message : e) }; }
  const sub = fechaChat_(hoyKey_()), ir = 'Abrir el Centro de avisos';
  if (!r.ok) { notificarEquipo_('🚨 No se pudo revisar si salieron los avisos', ['• ' + r.error], true, sub, ir); return r; }
  if (r.faltan.length || !r.rep1Cubre) {
    const L = ['Tocaban *' + r.tocaban + '*, salieron *' + r.enviados + '* y faltan *' + r.faltan.length + '*.'], por = new Map();
    r.faltan.forEach(f => { if (!por.has(f.motivo)) por.set(f.motivo, []); por.get(f.motivo).push(f); });
    por.forEach((fs, motivo) => {
      L.push('## ' + motivo.replace(/\.$/, '') + ' (' + fs.length + ')');
      fs.slice(0, 10).forEach(f => L.push('• *' + f.cliente + '* · línea ' + f.linea + ' · ' + f.aviso + ' · paga ' + fechaChat_(f.pago)));
      if (fs.length > 10) L.push('… y ' + (fs.length - 10) + ' más en la plataforma.');
    });
    if (!r.rep1Cubre) L.push('_El Rep1 cargado no cubre los avisos de hoy: puede haber clientes por avisar que no aparecen. Carga el Rep1._');
    notificarEquipo_(r.faltan.length ? '🚨 Faltan avisos por salir hoy' : '⚠️ Revisa el Rep1: puede faltar algún aviso', L, true, sub, ir);
  } else chatEnviar_('✅ *Avisos de hoy completos* (' + sub + ')\n' + (r.tocaban ? 'Tocaban *' + r.tocaban + '* y salieron todos.' : 'Hoy no tocaba ningún aviso.'), false);
  return r;
}

// ─── Triggers ──────────────────────────────────────────────────────────────

/**
 * Crea (o recrea) los triggers diarios. Ejecutar una vez desde el editor o
 * desde Configuración. Apps Script lanza el trigger en algún momento de la
 * hora indicada.
 */
function instalarTriggers() {
  const manejadores = ['avisoVisperaDescarga', 'recordatorioDescarga', 'escalarDescarga', 'envioAutomaticoDiario', 'cronEnvioDiario', 'respaldoSemanal', 'revisarRebotes', 'resumenVencimientosDiario', 'seguimientoCobranzaDiario', 'vigilanteEnvios'];
  ScriptApp.getProjectTriggers().forEach(t => { if (manejadores.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  const creados = [];
  const crear = (fn, hora) => { ScriptApp.newTrigger(fn).timeBased().everyDays(1).atHour(hora).nearMinute(5).inTimezone(TZ).create(); creados.push(fn + ' ~' + hora + ':05'); };
  crear('avisoVisperaDescarga', Math.round(cfgNum_('HORA_VISPERA_DESCARGA', 16)));
  crear('recordatorioDescarga', Math.round(cfgNum_('HORA_RECORDATORIO', 8)));
  crear('escalarDescarga', Math.round(cfgNum_('HORA_ESCALACION', 9)));
  if (cfgBool_('CHAT_RESUMEN_VENCIMIENTOS', true)) crear('resumenVencimientosDiario', Math.round(cfgNum_('HORA_RESUMEN_VENCIMIENTOS', 9)));
  if (cfgBool_('CHAT_SEGUIMIENTO', true)) crear('seguimientoCobranzaDiario', Math.round(cfgNum_('HORA_SEGUIMIENTO', 12)));
  if (cfgBool_('VIGILANTE_ENVIOS', true)) crear('vigilanteEnvios', Math.round(cfgNum_('HORA_VIGILANTE', 13)));
  if (cfgBool_('ENVIO_AUTOMATICO', false)) crear('envioAutomaticoDiario', Math.round(cfgNum_('HORA_ENVIO_AUTOMATICO', 10)));
  if (cfgBool_('RESPALDO_SEMANAL', true)) {
    ScriptApp.newTrigger('respaldoSemanal').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(6).nearMinute(30).inTimezone(TZ).create();
    creados.push('respaldoSemanal ~lunes 6:30');
  }
  if (cfgBool_('REVISAR_REBOTES', false)) { ScriptApp.newTrigger('revisarRebotes').timeBased().everyHours(1).create(); creados.push('revisarRebotes cada hora'); }
  return { ok: true, triggers: creados };
}

/** Tareas que deberían estar instaladas según la Configuración y no lo están. */
function triggersFaltantes_(activos) {
  const e = ['avisoVisperaDescarga', 'recordatorioDescarga', 'escalarDescarga'];
  if (cfgBool_('CHAT_RESUMEN_VENCIMIENTOS', true)) e.push('resumenVencimientosDiario');
  if (cfgBool_('CHAT_SEGUIMIENTO', true)) e.push('seguimientoCobranzaDiario');
  if (cfgBool_('VIGILANTE_ENVIOS', true)) e.push('vigilanteEnvios');
  if (cfgBool_('ENVIO_AUTOMATICO', false)) e.push('envioAutomaticoDiario');
  if (cfgBool_('RESPALDO_SEMANAL', true)) e.push('respaldoSemanal');
  return e.filter(x => activos.indexOf(x) < 0);
}

/** ¿Los avisos salen solos de verdad? Encendido en Configuración y con su horario instalado. */
function envioAutomaticoListo_() {
  if (!cfgBool_('ENVIO_AUTOMATICO', false)) return false;
  try { return triggersActivos_().indexOf('envioAutomaticoDiario') >= 0; } catch (e) { logErr_('triggers', e); return true; }
}

function triggersActivos_() {
  return ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
}
