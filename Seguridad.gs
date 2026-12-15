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
const HOJAS_RESPALDO = () => [SHEETS.BITACORA, SHEETS.DESCARTES, SHEETS.AJUSTES, SHEETS.USUARIOS, SHEETS.CAMBIOS, SHEETS.CORTES, SHEETS.HIST_REP9, SHEETS.HIST_REP1, SHEETS.SEGUIMIENTO, SHEETS.HIST_REP11, SHEETS.TASAS, SHEETS.CORREOS, SHEETS.CONFIG, SHEETS.INHABILES];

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

/**
 * Busca avisos de rebote de los últimos 2 días y los anota en la Bitácora (status REBOTADO)
 * ligados al último envío a esa dirección. No repite lo ya anotado. Avisa por Chat.
 */
function revisarRebotes() {
  if (!cfgBool_('REVISAR_REBOTES', false)) return { ok: true, omitido: true };
  let hilos;
  try { hilos = GmailApp.search('from:(mailer-daemon OR postmaster) newer_than:2d', 0, 50); }
  catch (e) {
    logErr_('rebotes/gmail', e);
    return { ok: false, error: 'No se pudo leer Gmail. Para vigilar rebotes agrega el permiso https://www.googleapis.com/auth/gmail.readonly en appsscript.json y vuelve a autorizar la plataforma. (' + String(e && e.message ? e.message : e) + ')' };
  }
  const yo = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  const rebotados = {};
  hilos.forEach(h => h.getMessages().forEach(m => {
    correosEnTexto_((m.getSubject() || '') + '\n' + (m.getPlainBody() || ''), [yo, cfgStr_('NOTIFICAR_A', '')]).forEach(c => { rebotados[c] = true; });
  }));
  const direcciones = Object.keys(rebotados);
  if (!direcciones.length) return { ok: true, rebotes: 0 };

  const sh = spreadsheet_().getSheetByName(SHEETS.BITACORA);
  if (!sh || sh.getLastRow() < 3) return { ok: true, rebotes: 0 };
  const filas = Math.min(sh.getLastRow() - 2, 1500);
  const ini = sh.getLastRow() - filas + 1;
  const datos = sh.getRange(ini, 1, filas, BITACORA_COLS).getValues();
  const yaAnotado = {};
  datos.forEach(r => { if (String(r[7]) === 'REBOTADO') yaAnotado[String(r[8]).toLowerCase()] = true; });
  const nuevas = [], avisos = [];
  const ahora = new Date();
  direcciones.forEach(dir => {
    for (let i = datos.length - 1; i >= 0; i--) {
      const r = datos[i];
      if (String(r[7]) !== 'ENVIADO' || String(r[5]).toLowerCase().indexOf(dir) < 0) continue;
      const marca = ('rebote de ' + dir + ' · ' + r[18]).toLowerCase();
      if (yaAnotado[marca]) break;
      const fila = r.slice(0, BITACORA_COLS);
      fila[0] = ahora; fila[2] = 'REBOTE'; fila[7] = 'REBOTADO'; fila[8] = 'Rebote de ' + dir + ' · ' + r[18];
      fila[9] = 'sistema'; fila[17] = 'AUTO'; fila[18] = 'RB-' + r[3] + '-' + Utilities.formatDate(ahora, TZ, 'yyyyMMddHHmmss');
      nuevas.push(fila); avisos.push('• Línea ' + r[3] + ' · ' + r[4] + ' → ' + dir);
      break;
    }
  });
  if (nuevas.length) {
    agregarBitacora_(nuevas);
    chatEnviar_('⚠️ *Avisos que rebotaron* (el cliente no los recibió):\n' + avisos.join('\n') + '\nCorrige el correo en Catálogos y usa Reenviar.', false);
  }
  return { ok: true, rebotes: nuevas.length };
}
