/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — Config.gs
 *  Financiera Cualli SAPI de CV SOFOM ENR
 * ═══════════════════════════════════════════════════════════════════════════
 *  Constantes, lectura de la hoja Config (una sola lectura por ejecución),
 *  helpers de fecha tolerantes a zona horaria y control de acceso por rol.
 */

const SPREADSHEET_ID = '16SwfLDtLKsVsRPJd0ZdWKCH3J7Lt6GAdG1FACDLiwbY';
const TZ = 'America/Mexico_City';
const VERSION = '2.0.0';

const SHEETS = {
  CONFIG: 'Config',
  TASAS: 'Tasas',
  CORREOS: 'Correos',
  CACHE_REP1: 'Cache_Rep1',
  CACHE_REP9: 'Cache_Rep9',
  BITACORA: 'Bitacora_Envios',
  CORTES: 'Cortes',
  HIST_REP9: 'Hist_Rep9',
  HIST_REP1: 'Hist_Rep1',
  AJUSTES: 'Ajustes',
  INHABILES: 'Calendario_Inhabiles',
  USUARIOS: 'Usuarios',
  CAMBIOS: 'Cambios_Catalogo',
  DESCARTES: 'Descartes',
  CACHE_REP11: 'Cache_Rep11',
  HIST_REP11: 'Hist_Rep11',
  SEGUIMIENTO: 'Seguimiento',
  GESTION: 'Gestion_Lineas',
  TELEFONOS: 'Telefonos'
};

// Parámetros nuevos de la v2. inicializarV2() los agrega a Config SOLO si no existen.
const CONFIG_DEFAULTS = [
  ['DIAS_DESCARGA', '3,1', 'Días de la semana en que descargas el Rep1 (1 = lunes … 5 = viernes), separados por coma. Calendario 2026-2027: 3,1 = miércoles y lunes. El Rep9 se baja cada día hábil con corte de hoy. Si el día es inhábil, pasa al siguiente hábil. Vacío = usar TANDA_DIAS_HABILES.'],
  ['FONDEO_ACTIVO', false, 'TRUE = las líneas de fondeo (por ID o marcadas a mano) no reciben avisos ni cuentan en Datos faltantes; siguen en Saldos, Hoja de trabajo y Calculadora.'],
  ['FONDEO_PREFIJOS_ID', 'C-', 'Inicio del ID de cliente que identifica una línea de fondeo (varios separados por coma). Vacío = solo las marcadas a mano.'],
  ['AVISOS_DESDE_VENCIMIENTO', '2026-12-28', 'Fecha aaaa-mm-dd: solo se avisan las cuotas que vencen en esta fecha o después (arranque en producción). Las anteriores no salen aunque vengan en el Rep1. En MODO_PRUEBA no aplica. Vacío = sin límite.'],
  ['CONTEO_DIAS_AVISO', 'NATURALES', 'Cómo se cuentan los días de los avisos: NATURALES = días de calendario antes de la fecha de pago; el aviso sale ese día exacto aunque sea sábado, domingo o inhábil (con ENVIO_AUTOMATICO encendido, usando los reportes del último día hábil); HABILES = días hábiles antes del pago.'],
  ['TANDA_DIAS_HABILES', 1, 'Solo si DIAS_DESCARGA está vacío: cada cuántos días hábiles se descarga un Rep1 nuevo (1 = todos los días hábiles).'],
  ['TANDA_ANCHOR_FECHA', '', 'Fecha aaaa-mm-dd de un día hábil en que se descargó el Rep1. Solo aplica si el Rep1 se descarga cada más de un día hábil.'],
  ['BASE_MORATORIOS', 'NOMINAL', 'Hasta qué fecha se proyectan los moratorios: NOMINAL (fecha del Rep1) o EFECTIVA (día hábil de pago).'],
  ['CHAT_RESUMEN_VENCIMIENTOS', true, 'TRUE = cada día hábil se publica en el Chat un resumen de los clientes que pagan hoy y en los próximos días, con su total a pagar.'],
  ['CHAT_RESUMEN_DIAS', 3, 'Cuántos días hacia adelante cubre el resumen de vencimientos del Chat (además de hoy). Con 3, de hoy a dentro de 3 días.'],
  ['HORA_RESUMEN_VENCIMIENTOS', 9, 'Hora (0-23) del resumen diario de vencimientos en el Chat. Se aplica al guardarla desde la plataforma.'],
  ['ID_ARCHIVO_SHEETS', '1QdhZO6I575sja1FcaipM7h_bDqei_M-7iW3kjsc9Su0', 'Archivo de Google Sheets (ID o enlace) del que se toma el ID de cada cliente para Próximos vencimientos y el Chat. Debe estar compartido con quien instaló la plataforma.'],
  ['ID_HOJA_GID', '1105318301', 'Número de la pestaña del archivo de IDs (lo que va después de gid= en el enlace). Vacío = la primera pestaña.'],
  ['ID_COL_LINEA', 'H', 'Columna del archivo de IDs donde viene el número de línea de crédito.'],
  ['CALC_PENA_PORCENTAJE', 1, 'Calculadora de saldos: porcentaje mensual de pena por pago tardío que propone el asistente cuando eliges que sí aplica (sobre el capital vigente). 1 = 1 %.'],
  ['ID_COL_ID', 'O', 'Columna del archivo de IDs donde viene el ID del cliente.'],
  ['CHAT_SEGUIMIENTO', true, 'TRUE = cada día hábil se publica en el Chat el seguimiento de cobranza: promesas de pago de hoy o vencidas, avisados que todavía no se sabe si pagaron y cuotas vencidas sin gestión.'],
  ['HORA_SEGUIMIENTO', 12, 'Hora (0-23) del aviso de seguimiento de cobranza en el Chat. Se aplica al guardarla desde la plataforma.'],
  ['SEGUIMIENTO_DIAS', 20, 'Cuántos días hacia atrás se vigilan los avisos enviados cuya cuota ya venció, para confirmar si pagaron.'],
  ['CARTERA_DIAS_MIN', 2, 'En "Cartera vencida": desde cuántos días vencido cuenta un contrato. Con 2, lo que lleva 1 día vencido todavía no se cuenta (da tiempo de que el pago se refleje).'],
  ['SEGUIMIENTO_TOLERANCIA', 3, 'Días de margen al comparar la fecha de la cuota con los días vencidos del Rep 11 (cubre fines de semana y días inhábiles).'],
  ['ENVIAR_CON_REPORTES_VIEJOS', true, 'TRUE = si el Rep9 o el Rep1 ya no están al día, los avisos de hoy salen igual (con una advertencia) y tú decides si descartar o cargar el Rep9 de hoy. FALSE = no sale ningún aviso hasta cargar los reportes.'],
  ['TOPE_EDAD_REP9_DIAS_HABILES', 3, 'Con ENVIAR_CON_REPORTES_VIEJOS = TRUE: antigüedad máxima del Rep9 (días hábiles) para enviar con saldos viejos. Pasado el tope, los avisos se bloquean.'],
  ['MAX_EDAD_REP9_DIAS_HABILES', 0, 'Antigüedad máxima del Rep9 para poder enviar, en días hábiles (0 = debe ser de hoy).'],
  ['MAX_EDAD_REP1_DIAS_HABILES', '', 'Antigüedad máxima del Rep1 en días hábiles. Con DIAS_DESCARGA vacío = días entre descargas - 1; con días elegidos, vacío = sin tope (el Rep1 vale hasta donde llegue lo cargado).'],
  ['CORREOS_ACTIVOS', true, 'TRUE = la plataforma puede mandar correos a los clientes. FALSE = PAUSA TOTAL: no sale ningún correo (ni desde el Centro de avisos ni el envío automático). El Chat sigue funcionando igual.'],
  ['ENVIO_AUTOMATICO', false, 'TRUE = un trigger envía solo las cuotas LISTAS a HORA_ENVIO_AUTOMATICO, todos los días (con CONTEO_DIAS_AVISO = NATURALES también sábado, domingo e inhábiles). FALSE = solo se envía desde la plataforma.'],
  ['VIGILANTE_ENVIOS', true, 'TRUE = todos los días (también sábado, domingo e inhábiles) se revisa si salieron los avisos que tocaban. Si faltó alguno se avisa por Chat y por correo, con el motivo; si salieron todos, se confirma por Chat.'],
  ['HORA_VIGILANTE', 13, 'Hora (0-23) en que se revisa si salieron los avisos del día. Debe ir después del envío automático.'],
  ['POSVENC_DIAS_HABILES', 2, 'Aviso de pago pendiente: cuántos días hábiles después del día de pago se ofrece enviarlo. Nunca sale solo.'],
  ['POSVENC_MAX_DIAS', 15, 'Aviso de pago pendiente: hasta cuántos días después del día de pago se ofrece. Después es cobranza administrativa.'],
  ['CONTACTO_CLIENTES_CORREO', '', 'Correo que ve el cliente en el aviso para mandar su comprobante o aclarar dudas cuando el aviso sale como "no responder".'],
  ['WHATSAPP_CLIENTES', '', 'WhatsApp de 10 dígitos que ve el cliente en el aviso para mandar su comprobante. Vacío = no aparece.'],
  ['CONTACTO_CLIENTES_TELEFONO', '', 'Teléfono que ve el cliente en el aviso para aclarar dudas. Vacío = no aparece.'],
  ['HORA_RECORDATORIO', 8, 'Hora (0-23) del recordatorio por Chat para descargar reportes.'],
  ['HORA_VISPERA_DESCARGA', 16, 'Hora (0-23) del aviso del día anterior: "mañana toca descargar".'],
  ['HORA_ESCALACION', 9, 'Hora (0-23) en que se avisa por Chat si todavía no se cargaron los reportes.'],
  ['HORA_ENVIO_AUTOMATICO', 10, 'Hora (0-23) del envío automático (solo si ENVIO_AUTOMATICO = TRUE).'],
  ['ENVIO_SIN_RESPUESTA', true, 'TRUE = los avisos salen de la dirección de "no responder" de Google Workspace  y el cliente no puede contestarlos; el aviso trae un botón para escribir a REPLY_TO. FALSE = salen de la cuenta que envía y las respuestas van a REPLY_TO.'],
  ['REPLY_TO', '', 'Correo al que responde el cliente (varios con coma), salga o no de noreply. Vacío y sin noreply = NOTIFICAR_A, y si tampoco existe, la cuenta que despliega.'],
  ['MODO_PRUEBA_DESTINO', '', 'En modo prueba todos los correos llegan aquí. Vacío = la cuenta de quien envía.'],
  ['FIRMA_NOMBRE', 'Karelia Monroy', 'Nombre que firma el correo.'],
  ['UMBRAL_AJUSTE_APROBACION', 50000, 'Ajustes de saldo por este monto o más requieren aprobación de otra persona (solo si hay APROBADORES).'],
  ['APROBADORES', '', 'Correos (separados por coma) que pueden aprobar ajustes grandes. Vacío = sin aprobación.'],
  ['CHAT_TARJETAS', true, 'TRUE = los mensajes del Chat se publican como tarjetas ordenadas (título, secciones y botón). FALSE = texto plano.'],
  ['CHAT_MENCION', '', 'A quién mencionar en el Chat: all, o el ID de usuario (users/123...). Vacío = sin mención.'],
  ['ASUNTO_RFC2047', true, 'TRUE conserva la codificación manual del asunto que ya funcionaba en la v1.'],
  ['HORA_CONTACTO_DESDE', 7, 'Hora (0-23) a partir de la cual se pueden enviar avisos. Las disposiciones de CONDUSEF para cobranza fijan contacto entre las 7:00 y las 22:00 (hora del deudor). Solo puede acortarse (entre 7 y 21); no se puede abrir más. Fuera de la ventana la plataforma no envía.'],
  ['HORA_CONTACTO_HASTA', 22, 'Hora (8-22) en que se cierra el envío de avisos: a partir de ahí no sale ninguno hasta el día siguiente.'],
  ['CONTACTO_ACLARACIONES', '', 'Texto que aparece al pie del aviso con el medio para aclaraciones o quejas (unidad especializada: correo, teléfono y domicilio). Vacío = no se agrega esa línea. Se recomienda llenarlo.'],
  ['ALERTA_CUOTA_CORREOS', 150, 'Si después de un envío quedan menos de estos correos de la cuota diaria de Google, se avisa por Chat. 0 = sin alerta.'],
  ['RESPALDO_SEMANAL', true, 'TRUE = cada semana se copian las hojas críticas (Bitácora, Descartes, Ajustes, Usuarios, catálogos) a un archivo de respaldo. Se instala con "Instalar triggers".'],
  ['REVISAR_REBOTES', false, 'TRUE = cada día se revisan en la bandeja de la cuenta que envía los avisos de "no se pudo entregar" y se anotan en la Bitácora. Requiere el permiso de lectura de Gmail (ver README, sección Rebotes). Corre cada hora.'],
  ['RESPALDO_SEMANAS', 8, 'Cuántas semanas de respaldo se conservan en el archivo de respaldo.']
];

// Valores por omisión de parámetros que ya existían en la v1.
const LEGACY_DEFAULTS = {
  FACTOR_TASA_MORATORIA: 2,
  DIAS_TIPO_T_MENOS_5: 5,
  DIAS_TIPO_T_MENOS_1: 1,
  SEPARACION_MINIMA_DIAS: 1,
  MODO_PRUEBA: false,
  REMITENTE_NOMBRE: 'Cobranza Cualli'
};

const BASE_DIAS_ANIO = 360;

// ─── Hoja de cálculo y configuración ───────────────────────────────────────

var _ss = null;
function spreadsheet_() {
  if (!_ss) _ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  return _ss;
}

var _ssTz = null;
function ssTz_() {
  if (!_ssTz) _ssTz = spreadsheet_().getSpreadsheetTimeZone() || TZ;
  return _ssTz;
}

var _cfg = null;
function cfg_() {
  if (_cfg) return _cfg;
  const map = {};
  Object.keys(LEGACY_DEFAULTS).forEach(k => map[k] = LEGACY_DEFAULTS[k]);
  CONFIG_DEFAULTS.forEach(d => map[d[0]] = d[1]);
  const sh = spreadsheet_().getSheetByName(SHEETS.CONFIG);
  if (sh && sh.getLastRow() >= 3) {
    sh.getRange(3, 1, sh.getLastRow() - 2, 2).getValues().forEach(r => {
      const k = String(r[0] || '').trim();
      if (k) map[k] = (Object.prototype.toString.call(r[1]) === '[object Date]') ? Utilities.formatDate(r[1], TZ, 'yyyy-MM-dd') : r[1];
    });
  }
  _cfg = map;
  return map;
}
function invalidarConfig_() { _cfg = null; }

function cfgStr_(k, def) {
  const v = cfg_()[k];
  return (v === undefined || v === null || String(v).trim() === '') ? (def === undefined ? '' : def) : String(v).trim();
}
function cfgNum_(k, def) {
  const v = cfg_()[k];
  if (v === undefined || v === null || String(v).trim() === '') return def;
  const n = Number(v);
  return isNaN(n) ? def : n;
}
function cfgBool_(k, def) {
  const v = cfg_()[k];
  if (typeof v === 'boolean') return v;
  if (v === undefined || v === null || String(v).trim() === '') return def;
  const s = String(v).trim().toUpperCase();
  return s === 'TRUE' || s === 'VERDADERO' || s === '1' || s === 'SI' || s === 'SÍ';
}

// ─── Fechas: todo se maneja como texto aaaa-mm-dd ──────────────────────────
// Evita los corrimientos de un día entre la zona del script y la de la hoja.

function pad2_(n) { return String(n).padStart(2, '0'); }

function parseKey_(k) {
  const p = String(k).split('-');
  return new Date(Date.UTC(Number(p[0]), Number(p[1]) - 1, Number(p[2])));
}
function keyOf_(d) {
  return d.getUTCFullYear() + '-' + pad2_(d.getUTCMonth() + 1) + '-' + pad2_(d.getUTCDate());
}
function addDays_(k, n) {
  const d = parseKey_(k);
  d.setUTCDate(d.getUTCDate() + n);
  return keyOf_(d);
}
function dow_(k) { return parseKey_(k).getUTCDay(); }              // 0 = domingo
function diffDays_(a, b) { return Math.round((parseKey_(b) - parseKey_(a)) / 86400000); } // b - a

/** Fecha de hoy en México. __HOY__ (pruebas) y FECHA_SIMULADA (solo modo prueba) la sustituyen. */
function hoyKey_() {
  if (typeof __HOY__ !== 'undefined' && __HOY__) return __HOY__;
  if (cfgBool_('MODO_PRUEBA', false)) {
    const s = PropertiesService.getScriptProperties().getProperty('FECHA_SIMULADA');
    if (s && /^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  }
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

function fechaSimulada_() {
  if (typeof __HOY__ !== 'undefined' && __HOY__) return __HOY__;
  if (!cfgBool_('MODO_PRUEBA', false)) return '';
  return PropertiesService.getScriptProperties().getProperty('FECHA_SIMULADA') || '';
}

/**
 * Convierte lo que venga de una celda (Date, texto ISO, dd/mm/aaaa) a aaaa-mm-dd.
 * Un Date de la hoja se lee con la zona de la HOJA; si la hora es >= 18:00 se
 * interpreta como medianoche del día siguiente (así se corrige el desfase de
 * 1 hora histórico: fechas guardadas a las 23:00 del día anterior).
 */
function fechaKeyDeHoja_(v) {
  if (v === null || v === undefined || v === '') return null;
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return null;
    const s = Utilities.formatDate(v, ssTz_(), 'yyyy-MM-dd HH');
    let k = s.slice(0, 10);
    if (Number(s.slice(11, 13)) >= 18) k = addDays_(k, 1);
    return k;
  }
  const t = String(v).trim();
  let m = t.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return (+m[2] >= 1 && +m[2] <= 12 && +m[3] >= 1 && +m[3] <= 31) ? m[1] + '-' + m[2] + '-' + m[3] : null;
  m = t.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (m) {
    const y = Number(m[3]) < 100 ? 2000 + Number(m[3]) : Number(m[3]);
    return y + '-' + pad2_(Number(m[2])) + '-' + pad2_(Number(m[1]));
  }
  return null;
}

/** Date al mediodía en la zona de la hoja: es lo que se escribe en las celdas de fecha. */
function fechaDeKey_(k) {
  return Utilities.parseDate(k + ' 12:00', ssTz_(), 'yyyy-MM-dd HH:mm');
}

function ahoraMX_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

// ─── Usuarios y permisos ───────────────────────────────────────────────────

const PERMISOS = {
  ver:      ['COORDINADORA', 'GERENTE', 'AUDITORIA', 'COBRANZA', 'ADMIN'],
  cargar:   ['COORDINADORA', 'GERENTE', 'ADMIN'],
  enviar:   ['COORDINADORA', 'GERENTE', 'ADMIN'],
  ajustar:  ['COORDINADORA', 'GERENTE', 'ADMIN'],
  aprobar:  ['GERENTE', 'ADMIN'],
  catalogo: ['COORDINADORA', 'GERENTE', 'ADMIN'],
  tasas:    ['GERENTE', 'ADMIN'],
  config:   ['ADMIN'],
  accesos:  ['ADMIN'],
  seguimiento: ['COBRANZA', 'COORDINADORA', 'GERENTE', 'ADMIN']
};

/** Roles que se pueden asignar desde la pantalla Accesos de la plataforma. */
const ROLES_INFO = {
  ADMIN:        { nombre: 'Administración', desc: 'Todo: configuración, accesos, tasas, aprobaciones y envíos.' },
  GERENTE:      { nombre: 'Gerencia', desc: 'Carga reportes, envía, ajusta saldos y aprueba ajustes grandes; edita tasas y catálogos.' },
  COORDINADORA: { nombre: 'Coordinación', desc: 'Carga reportes, envía, descarta y ajusta saldos; edita correos de clientes. No cambia tasas, configuración ni accesos.' },
  COBRANZA:     { nombre: 'Cobranza', desc: 'Ve la información, carga el Rep 11 y llena la bitácora de seguimiento (pagos, promesas, llamadas). No envía avisos, no ajusta saldos y no cambia configuración.' },
  AUDITORIA:    { nombre: 'Consulta', desc: 'Solo ve la información: no envía, no carga ni cambia nada.' }
};

var _usuario = null;

/** Todas las personas dadas de alta desde la pantalla Accesos (guardadas en la hoja Usuarios, que la plataforma administra). */
function leerUsuarios_() {
  const sh = spreadsheet_().getSheetByName(SHEETS.USUARIOS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().map((r, i) => ({
    fila: i + 2, email: String(r[0] || '').trim().toLowerCase(), nombre: String(r[1] || '').trim(),
    rol: String(r[2] || 'AUDITORIA').trim().toUpperCase(), activo: String(r[3] === '' ? 'SI' : r[3]).trim().toUpperCase() !== 'NO'
  })).filter(u => u.email);
}

function duenoPlataforma_() {
  try { return String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (e) { logErr_('dueño de la plataforma', e); return ''; }
}

/**
 * Quién es quien abre la plataforma y qué rol tiene. Los accesos se dan desde la pantalla Accesos.
 * La cuenta que implementó la plataforma (el dueño) siempre es Administración, para que nadie pueda
 * quedarse sin acceso; cualquier otra cuenta necesita estar dada de alta y activa.
 */
function usuarioActual_() {
  if (_usuario) return _usuario;
  let email = '';
  try { email = String(Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) { logErr_('usuarioActual_/activo', e); }
  const dueno = duenoPlataforma_();
  let rol = 'SIN_ACCESO';
  try {
    const mine = leerUsuarios_().find(u => u.activo && u.email === email);
    if (mine) rol = ROLES_INFO[mine.rol] ? mine.rol : 'AUDITORIA';
  } catch (e) { logErr_('usuarioActual_/accesos', e); }
  const esDueno = !!(email && email === dueno);
  if (esDueno) rol = 'ADMIN';
  _usuario = { email: email || 'desconocido', rol: rol, esDueno: esDueno };
  return _usuario;
}

/** Deja huella de un error que se decidió no propagar (se ve en Ejecuciones / Cloud Logging). */
function logErr_(contexto, e) {
  try { console.error('[' + contexto + '] ' + String(e && e.message ? e.message : e)); } catch (_) {}
}

/** Hora (0-23) en la zona de la plataforma. __HORA__ solo existe en las pruebas. */
function horaActual_() {
  if (typeof __HORA__ !== 'undefined' && __HORA__ !== '' && __HORA__ !== null) return Number(__HORA__);
  return Number(Utilities.formatDate(new Date(), TZ, 'H'));
}

/**
 * Ventana de contacto con el cliente (por omisión 7:00 a 22:00). En MODO_PRUEBA no aplica:
 * los correos van a un buzón interno.
 */
/** ¿Los avisos salen aunque el Rep9/Rep1 no sean de hoy (con advertencia)? */
function permitirViejos_() { return cfgBool_('ENVIAR_CON_REPORTES_VIEJOS', true); }

function ventanaContacto_() {
  // La ventana puede acortarse pero nunca salir de 7:00 a 22:00 (límite de las disposiciones de CONDUSEF).
  const desde = Math.max(7, Math.min(21, Math.round(cfgNum_('HORA_CONTACTO_DESDE', 7))));
  const hasta = Math.max(desde + 1, Math.min(22, Math.round(cfgNum_('HORA_CONTACTO_HASTA', 22))));
  const h = horaActual_();
  const prueba = cfgBool_('MODO_PRUEBA', false);
  return { desde: desde, hasta: hasta, hora: h, abierta: prueba || (h >= desde && h < hasta), prueba: prueba };
}

/** Evita que Sheets interprete como fórmula un texto que empieza con = + - @ (inyección de fórmulas). */
function textoSeguro_(v) {
  if (typeof v !== 'string' || !v) return v;
  if (/^[=@]/.test(v)) return "'" + v;
  if (/^[+\-]/.test(v) && !/^[+\-]?[\d.,\s$%()]+$/.test(v)) return "'" + v;
  return v;
}
function filasSeguras_(filas) { return filas.map(f => f.map(textoSeguro_)); }

function puede_(permiso) {
  const u = usuarioActual_();
  return (PERMISOS[permiso] || []).indexOf(u.rol) >= 0;
}

function requerir_(permiso) {
  if (!puede_(permiso)) {
    throw new Error('Tu rol (' + usuarioActual_().rol + ') no permite esta acción.');
  }
}
