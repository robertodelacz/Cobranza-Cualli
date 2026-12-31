/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — Seguridad.gs
 *  Protección de las hojas críticas, respaldo semanal y vigilancia de rebotes.
 * ═══════════════════════════════════════════════════════════════════════════
 *
 *  - protegerHojasCriticas_(): deja las hojas de evidencia (Bitácora, Descartes,
 *    Ajustes, Usuarios, Cambios, Cortes) editables SOLO por quien despliega la
 *    plataforma. La plataforma escribe con esa cuenta, así que sigue funcionando;
 *    lo que se evita es que alguien con acceso al archivo las altere a mano.
 *  - respaldoSemanal(): cada lunes copia las hojas críticas a un archivo aparte
 *    (una pestaña por hoja y por semana) y borra las más viejas que RESPALDO_SEMANAS.
 *    Solo usa el permiso de hojas de cálculo que la plataforma ya tiene.
 *  - revisarRebotes(): OPCIONAL y apagado de fábrica. Lee los avisos de "no se pudo
 *    entregar" de la bandeja de la cuenta que envía y los anota en la Bitácora.
 *    Necesita el permiso de lectura de Gmail (ver README, "Rebotes").
 */

const DESC_PROTECCION = 'Cobranza Preventiva: solo la plataforma escribe aquí';

const HOJAS_CRITICAS = () => [SHEETS.BITACORA, SHEETS.DESCARTES, SHEETS.AJUSTES, SHEETS.USUARIOS, SHEETS.CAMBIOS, SHEETS.CORTES, SHEETS.HIST_REP9, SHEETS.HIST_REP1, SHEETS.SEGUIMIENTO, SHEETS.HIST_REP11];
const HOJAS_RESPALDO = () => [SHEETS.BITACORA, SHEETS.DESCARTES, SHEETS.AJUSTES, SHEETS.USUARIOS, SHEETS.CAMBIOS, SHEETS.CORTES, SHEETS.HIST_REP9, SHEETS.HIST_REP1, SHEETS.SEGUIMIENTO, SHEETS.HIST_REP11, SHEETS.TASAS, SHEETS.CORREOS, SHEETS.TELEFONOS, SHEETS.CONFIG, SHEETS.INHABILES];

// ─── PROTECCIÓN DE HOJAS ───────────────────────────────────────────────────

function protegerHojasCriticas_(ss, reporte) {
  const hechas = [];
  let yo = null;
  try { yo = Session.getEffectiveUser(); } catch (e) { logErr_('protección/dueño', e); }
  HOJAS_CRITICAS().forEach(nombre => {
    const sh = ss.getSheetByName(nombre);
    if (!sh) return;
    try {
      const previas = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET) || [];
      let p = previas.find(x => x.getDescription && x.getDescription() === DESC_PROTECCION);
      if (!p) p = sh.protect().setDescription(DESC_PROTECCION);
      if (yo) p.addEditor(yo);
      const otros = p.getEditors().filter(u => !yo || u.getEmail() !== yo.getEmail());
      if (otros.length) p.removeEditors(otros);
      if (p.canDomainEdit && p.canDomainEdit()) p.setDomainEdit(false);
      hechas.push(nombre);
    } catch (e) {
      logErr_('protección/' + nombre, e);
      if (reporte) reporte.push('⚠️ No se pudo proteger ' + nombre + ': ' + String(e && e.message ? e.message : e));
    }
  });
  if (reporte) reporte.push(hechas.length ? '🔒 Hojas protegidas (solo la plataforma edita): ' + hechas.join(', ') : 'Sin hojas que proteger');
  return hechas;
}

// ─── RESPALDO SEMANAL ──────────────────────────────────────────────────────

function respaldoSemanal() {
  try { return respaldoSemanal_(); } catch (e) {
    logErr_('respaldo semanal', e);
    chatEnviar_('⚠️ *Respaldo semanal con falla:* ' + String(e && e.message ? e.message : e), false);
    throw e;
  }
}

function respaldoSemanal_() {
  if (!cfgBool_('RESPALDO_SEMANAL', true)) return { ok: true, omitido: true };
  const ss = spreadsheet_();
  const props = PropertiesService.getScriptProperties();
  let dest = null;
  const id = props.getProperty('RESPALDO_SS_ID');
  if (id) { try { dest = SpreadsheetApp.openById(id); } catch (e) { logErr_('respaldo/abrir', e); dest = null; } }
  let nuevo = false;
  if (!dest) {
    dest = SpreadsheetApp.create('Respaldo Cobranza Preventiva (no editar)');
    props.setProperty('RESPALDO_SS_ID', dest.getId());
    nuevo = true;
  }
  const hoy = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const existentes = dest.getSheets();
  const copiadas = [];
  HOJAS_RESPALDO().forEach(nombre => {
    const sh = ss.getSheetByName(nombre);
    if (!sh) return;
    const titulo = (hoy + ' ' + nombre).slice(0, 99);
    const previa = dest.getSheetByName(titulo);
    if (previa) dest.deleteSheet(previa);           // si se corre dos veces el mismo día, se reemplaza
    const copia = sh.copyTo(dest);
    copia.setName(titulo);
    copiadas.push(nombre);
  });
  // se quita la hoja vacía que trae un archivo recién creado
  if (nuevo) existentes.forEach(h => { try { if (dest.getSheets().length > 1) dest.deleteSheet(h); } catch (e) { logErr_('respaldo/hoja inicial', e); } });
  // se borran las semanas viejas
  const semanas = Math.max(1, Math.round(cfgNum_('RESPALDO_SEMANAS', 8)));
  const limite = addDays_(hoy, -7 * semanas);
  let borradas = 0;
  dest.getSheets().forEach(h => {
    const m = h.getName().match(/^(\d{4}-\d{2}-\d{2}) /);
    if (m && m[1] < limite && dest.getSheets().length > 1) { dest.deleteSheet(h); borradas++; }
  });
  return { ok: true, respaldoId: dest.getId(), hojas: copiadas, borradas: borradas };
}

// ─── REBOTES (opcional) ────────────────────────────────────────────────────

/** Extrae direcciones de correo de un texto, sin repetir y sin las del propio sistema. */
function correosEnTexto_(txt, excluir) {
  const vistos = {}, out = [];
  const ex = (excluir || []).map(x => String(x || '').toLowerCase());
  (String(txt || '').match(/[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}/g) || []).forEach(c => {
    const k = c.toLowerCase();
    if (vistos[k] || /^(mailer-daemon|postmaster|no-?reply)@/.test(k) || ex.indexOf(k) >= 0) return;
    vistos[k] = 1; out.push(k);
  });
  return out;
}

/** Por qué no se entregó, en palabras de la coordinadora, a partir del texto del rebote. */
function motivoRebote_(txt) {
  const t = String(txt || '').toLowerCase();
  if (/nxdomain|no encontramos el dominio|domain name not found|dns error|domain .* not found|no such domain/.test(t)) return 'El dominio del correo no existe (revisa lo que va después de la @)';
  if (/5\.1\.1|user unknown|does not exist|doesn.t exist|no existe|no such user|recipient address rejected|address not found|no se encontró la dirección|mailbox unavailable|invalid recipient|unknown user/.test(t)) return 'El buzón no existe en ese dominio';
  if (/5\.2\.2|quota|mailbox full|buzón lleno|over quota|insufficient storage|storage/.test(t)) return 'El buzón del cliente está lleno';
  if (/spam|blocked|bloquead|policy|rechaz|rejected|denied|5\.7\./.test(t)) return 'El servidor del cliente rechazó el correo';
  if (/delay|retrying|reintent|temporar|4\.\d\.\d/.test(t)) return 'Entrega demorada: el servidor del cliente no respondió';
  return 'No se pudo entregar';
}

/** Direcciones que fallaron en un rebote: primero el encabezado X-Failed-Recipients; si no, el texto antes del mensaje original. */
function direccionesRebote_(m, excluir) {
  let h = '';
  try { h = m.getHeader ? String(m.getHeader('X-Failed-Recipients') || '') : ''; } catch (e) { h = ''; }
  if (h) return correosEnTexto_(h, excluir);
  const cuerpo = String(m.getPlainBody() || '');
  const corte = cuerpo.search(/la respuesta fue|the response was|mensaje original|original message|-----/i);
  return correosEnTexto_((m.getSubject() || '') + '\n' + (corte > 0 ? cuerpo.slice(0, corte) : cuerpo.slice(0, 1500)), excluir);
}

/**
 * Busca avisos de rebote (por omisión de los últimos 2 días) y los anota en la Bitácora (status REBOTADO)
 * ligados al último envío a esa dirección, con el motivo. No repite lo ya anotado. Avisa por Chat.
 * opts.forzar: corre aunque REVISAR_REBOTES esté apagado (botón "Revisar rebotes ahora"). opts.dias: ventana de búsqueda.
 */
function revisarRebotes(opts) {
  opts = opts && typeof opts === 'object' && !opts.triggerUid ? opts : {};
  if (!opts.forzar && !cfgBool_('REVISAR_REBOTES', false)) return { ok: true, omitido: true };
  const dias = Math.max(1, Math.min(30, Number(opts.dias) || 2));
  let hilos;
  try { hilos = GmailApp.search('from:(mailer-daemon OR postmaster) newer_than:' + dias + 'd', 0, 100); }
  catch (e) {
    logErr_('rebotes/gmail', e);
    return { ok: false, sinPermiso: true, error: 'La plataforma todavía no tiene permiso para leer los rebotes en Gmail. Agrega el permiso https://www.googleapis.com/auth/gmail.readonly en appsscript.json, guarda y vuelve a autorizar (ver README, sección Rebotes). (' + String(e && e.message ? e.message : e) + ')' };
  }
  const yo = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  const excluir = [yo].concat(parsearDestinatarios_(cfgStr_('NOTIFICAR_A', ''))).concat(parsearDestinatarios_(cfgStr_('BCC_FIJO', ''))).concat(parsearDestinatarios_(cfgStr_('CC_FIJO', '')));
  const rebotados = {};
  hilos.forEach(h => h.getMessages().forEach(m => {
    const de = m.getFrom ? String(m.getFrom() || '') : '';
    if (de && !/mailer-daemon|postmaster/i.test(de)) return;   // en el hilo puede venir el mensaje original
    const motivo = motivoRebote_((m.getSubject() || '') + '\n' + (m.getPlainBody() || '').slice(0, 4000));
    direccionesRebote_(m, excluir).forEach(c => { rebotados[c] = { motivo: motivo }; });
  }));
  const direcciones = Object.keys(rebotados);
  try { PropertiesService.getScriptProperties().setProperty('ULTIMA_REVISION_NO_ENTREGADOS', new Date().toISOString()); } catch (e) {}
  if (!direcciones.length) return { ok: true, rebotes: 0, revisados: hilos.length, nuevos: [] };

  const sh = spreadsheet_().getSheetByName(SHEETS.BITACORA);
  if (!sh || sh.getLastRow() < 3) return { ok: true, rebotes: 0, revisados: hilos.length, nuevos: [] };
  const filas = Math.min(sh.getLastRow() - 2, 1500);
  const ini = sh.getLastRow() - filas + 1;
  const datos = sh.getRange(ini, 1, filas, BITACORA_COLS).getValues();
  const yaAnotado = {};
  datos.forEach(r => { if (String(r[7]) === 'REBOTADO') { const k = claveRebote_(String(r[8])); if (k) yaAnotado[k] = true; } });
  const nuevas = [], avisos = [], nuevos = [];
  const ahora = new Date();
  direcciones.forEach(dir => {
    for (let i = datos.length - 1; i >= 0; i--) {
      const r = datos[i];
      if (String(r[7]) !== 'ENVIADO' || parsearDestinatarios_(String(r[5])).map(x => x.toLowerCase()).indexOf(dir) < 0) continue;
      if (yaAnotado[(dir + '|' + r[18]).toLowerCase()]) break;
      const mot = rebotados[dir].motivo;
      const fila = r.slice(0, BITACORA_COLS);
      fila[0] = ahora; fila[2] = 'REBOTE'; fila[7] = 'REBOTADO'; fila[8] = 'Rebote de ' + dir + ': ' + mot + ' · ' + r[18];
      fila[9] = 'sistema'; fila[17] = 'AUTO'; fila[18] = 'RB-' + r[3] + '-' + Utilities.formatDate(ahora, TZ, 'yyyyMMddHHmmss');
      nuevas.push(fila); avisos.push('• *' + r[4] + '* · ' + dir + ' — Línea ' + r[3] + ' · ' + mot);
      nuevos.push({ linea: normLinea_(r[3]), cliente: String(r[4] || ''), correo: dir, motivo: mot });
      break;
    }
  });
  if (nuevas.length) {
    agregarBitacora_(nuevas);
    chatEnviar_('⚠️ *Correos no entregados* (el cliente no recibió el aviso)\n' + avisos.join('\n') + '\n_Corrige el correo en Datos faltantes › Correos no entregados y reenvía el aviso desde el Historial._' + (urlApp_() ? '\nAbrir: ' + urlApp_() : ''), false);
  }
  return { ok: true, rebotes: nuevas.length, revisados: hilos.length, nuevos: nuevos };
}

/**
 * Deja la revisión de correos no entregados funcionando sola: enciende REVISAR_REBOTES y deja un
 * recordatorio cada hora. Solo lo hace una vez y solo si la cuenta ya dio permiso de leer Gmail.
 * Se llama al abrir la plataforma y al usar "Revisar ahora". Si alguien la apaga después, se respeta.
 */
function activarRevisionNoEntregados_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('MIG_NO_ENTREGADOS_AUTO')) return false;
  try { GmailApp.search('from:mailer-daemon', 0, 1); } catch (e) { return false; }   // sin permiso todavía: se intenta en la próxima apertura
  const sh = spreadsheet_().getSheetByName(SHEETS.CONFIG);
  if (!sh) return false;
  const lr = sh.getLastRow();
  const vals = lr >= 3 ? sh.getRange(3, 1, lr - 2, 1).getValues() : [];
  const i = vals.findIndex(r => String(r[0]).trim() === 'REVISAR_REBOTES');
  const def = CONFIG_DEFAULTS.filter(d => d[0] === 'REVISAR_REBOTES')[0];
  if (i < 0) sh.getRange(sh.getLastRow() + 1, 1, 1, 3).setValues([[def[0], true, def[2]]]);
  else sh.getRange(3 + i, 2, 1, 2).setValues([[true, def[2]]]);
  invalidarConfig_();
  instalarRevisionNoEntregados_();
  props.setProperty('MIG_NO_ENTREGADOS_AUTO', new Date().toISOString());
  return true;
}

/** Un solo recordatorio que revisa los correos no entregados cada hora (quita los diarios de antes). */
function instalarRevisionNoEntregados_() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'revisarRebotes') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('revisarRebotes').timeBased().everyHours(1).create();
}

/** Para el Historial y Datos faltantes: si la revisión automática está encendida y cuándo corrió por última vez. */
function estadoNoEntregados_() {
  let ultima = '';
  try { ultima = PropertiesService.getScriptProperties().getProperty('ULTIMA_REVISION_NO_ENTREGADOS') || ''; } catch (e) {}
  return { activo: cfgBool_('REVISAR_REBOTES', false), ultima: ultima };
}

/** "Rebote de x@y.com: motivo · AV-…" (o el formato viejo "Rebote de x@y.com · AV-…") → "x@y.com|av-…". */
function claveRebote_(msg) {
  const m = /rebote de\s+([^\s:·]+)\s*(?::[^·]*)?·\s*(\S+)/i.exec(String(msg || ''));
  return m ? (m[1] + '|' + m[2]).toLowerCase() : '';
}

/** Rebotes anotados en la bitácora cuyo correo sigue en el catálogo de esa línea (lo que falta corregir). */
function rebotesPendientes_(contactos) {
  const sh = spreadsheet_().getSheetByName(SHEETS.BITACORA);
  if (!sh || sh.getLastRow() < 3) return [];
  const filas = Math.min(sh.getLastRow() - 2, 3000);
  const datos = sh.getRange(sh.getLastRow() - filas + 1, 1, filas, 9).getValues();
  const vistos = {}, out = [];
  for (let i = datos.length - 1; i >= 0; i--) {
    const r = datos[i];
    if (String(r[7]) !== 'REBOTADO') continue;
    const m = /rebote de\s+([^\s:·]+)\s*(?::\s*([^·]*))?/i.exec(String(r[8] || ''));
    if (!m) continue;
    const dir = m[1].toLowerCase(), l = normLinea_(r[3]), k = l + '|' + dir;
    if (vistos[k]) continue; vistos[k] = 1;
    const c = contactos.get(l);
    if (!c || parsearDestinatarios_(c.correo).map(x => x.toLowerCase()).indexOf(dir) < 0) continue;   // ya se corrigió
    out.push({ linea: l, cliente: String(r[4] || ''), correo: c.correo || '', stp: c.stp || '', rebotado: dir, motivo: (m[2] || 'No se pudo entregar').trim(),
               fecha: Object.prototype.toString.call(r[0]) === '[object Date]' ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd') : '' });
  }
  return out;
}
