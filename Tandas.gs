/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — Tandas.gs
 *  Qué reporte descargar hoy, con qué rango, y qué avisos salen cada día.
 * ═══════════════════════════════════════════════════════════════════════════
 *
 *  Regla (CONTEO_DIAS_AVISO = NATURALES, la de uso): "5 días" y "1 día" son días de
 *  calendario antes de la fecha de VENCIMIENTO (la nominal del Rep1). El aviso sale
 *  ESE día, aunque sea sábado, domingo o inhábil, y dice como fecha de pago la del
 *  siguiente día hábil (vence sábado → aviso el viernes, paga el lunes). El
 *  envío automático corre todos los días y usa los reportes del último día hábil
 *  (el Rep9 del viernes sirve para el sábado y el domingo). Así no hay que
 *  descargar reportes en fin de semana: la descarga del último día hábil antes
 *  del fin de semana debe cubrir los envíos de sábado y domingo.
 *  Con CONTEO_DIAS_AVISO = HABILES se cuentan días hábiles (regla anterior).
 *
 *  (Regla HABILES) Si hoy (día D0) se descarga el Rep1 y la tanda dura L días hábiles, el envío
 *  del día k (k = 0..L-1) cubre:
 *      aviso 1: pagos que caen en D0 + k + 5 días hábiles
 *      aviso 2: pagos que caen en D0 + k + 1 día hábil
 *  Por eso el Rep1 debe traer los pagos efectivos de D0+1 hábil a D0+(L+4) hábiles.
 *  Con L = 1 son los siguientes 5 días hábiles; el rango en fechas nominales
 *  incluye sábado y domingo cuando corresponde (por eso a veces son 7 días).
 */

/**
 * Cómo se cuentan los "5 días" y "1 día" de los avisos (CONTEO_DIAS_AVISO):
 *  · NATURALES (por omisión): días de calendario antes de la fecha de VENCIMIENTO (la nominal del Rep1).
 *    El aviso sale exactamente ese día, aunque sea sábado, domingo o inhábil (envío automático con los
 *    reportes del último día hábil). Un vencimiento en sábado o domingo se avisa el día antes de su fecha
 *    (viernes o sábado) y el aviso dice que paga el siguiente día hábil.
 *  · HABILES: días hábiles antes de la fecha de pago (regla anterior).
 */
function conteoNatural_() { return cfgStr_('CONTEO_DIAS_AVISO', 'NATURALES').toUpperCase() !== 'HABILES'; }

/** Día en que sale el aviso con antelación a (en días) para una cuota con esa fecha de vencimiento (nominal). */
function diaDeEnvio_(nominal, a) {
  if (!conteoNatural_()) return restarHabiles_(siguienteHabil_(nominal), a);
  return addDays_(nominal, -a);
}

/**
 * Fechas de las cuotas a las que les toca, el día de envío e, el aviso de antelación a.
 * Con días naturales son fechas de vencimiento (cualquier día de la semana): e + a.
 * Con días hábiles es la fecha de pago (siempre hábil).
 */
function pagosDelEnvio_(e, a) {
  if (!conteoNatural_()) return [sumarHabiles_(e, a)];
  return [addDays_(e, a)];
}

/**
 * ¿Ya pasó lo suficiente entre el primer aviso (desde) y el segundo (hasta)? Con días naturales el segundo
 * aviso sale siempre un día antes del vencimiento; solo se omite si el primero salió ese mismo día.
 * Con días hábiles rige SEPARACION_MINIMA_DIAS.
 */
function separacionCumple_(desde, hasta, dias) {
  if (dias.natural) return diffDays_(desde, hasta) >= 1;
  return habilesEntre_(desde, hasta) >= dias.separacion;
}

/**
 * Último día de envío de una descarga hecha el día hábil f que cubre L días hábiles:
 * con días naturales llega hasta el día anterior a la siguiente descarga (incluye
 * sábado, domingo e inhábiles); con días hábiles, hasta el último día hábil del bloque.
 */
function ultimoEnvioCiclo_(f, L) {
  return conteoNatural_() ? addDays_(sumarHabiles_(f, L), -1) : sumarHabiles_(f, L - 1);
}

/**
 * Último día en que hay que tener cargado el Rep1 un día hábil h: con días naturales,
 * el día anterior al siguiente día hábil (no se descarga en fin de semana, así que lo
 * que se cargue hoy debe alcanzar para sábado y domingo).
 */
function envioObligatorioHasta_(h) {
  return conteoNatural_() ? addDays_(siguienteHabil_(addDays_(h, 1)), -1) : h;
}

function diasAviso_() {
  return {
    natural: conteoNatural_(),
    a1: Math.max(1, Math.round(cfgNum_('DIAS_TIPO_T_MENOS_5', 5))),
    a2: Math.max(1, Math.round(cfgNum_('DIAS_TIPO_T_MENOS_1', 1))),
    separacion: Math.max(0, Math.round(cfgNum_('SEPARACION_MINIMA_DIAS', 2)))
  };
}

function longitudTanda_() {
  return Math.max(1, Math.round(cfgNum_('TANDA_DIAS_HABILES', 1)));
}

// ─── Calendario de descargas por día de la semana ──────────────────────────
//  DIAS_DESCARGA = "3,1" → se descarga cada miércoles y cada lunes (0 = domingo …
//  6 = sábado; solo valen 1 a 5). Si el día cae inhábil, la descarga pasa al
//  siguiente día hábil. Cada descarga cubre los envíos hasta el día hábil
//  anterior a la siguiente descarga. Vacío = la regla anterior (cada L días).
//  Los días elegidos son solo del Rep1. El Rep9 se baja cada día hábil con corte
//  de hoy (MAX_EDAD_REP9_DIAS_HABILES = 0). El Rep1 vale hasta donde llegue lo
//  cargado: si bajas más de lo recomendado, vale más días.

const DIAS_NOMBRE_ = { lun: 1, lunes: 1, mar: 2, martes: 2, mie: 3, 'mié': 3, miercoles: 3, 'miércoles': 3, jue: 4, jueves: 4, vie: 5, viernes: 5 };

/** Días de la semana (1-5) en que se descarga, o null si no hay calendario por días. */
function diasDescarga_() {
  const txt = cfgStr_('DIAS_DESCARGA', '').toLowerCase();
  if (!txt) return null;
  const set = {};
  txt.split(/[,;\s]+/).forEach(x => {
    if (!x) return;
    const n = DIAS_NOMBRE_[x] !== undefined ? DIAS_NOMBRE_[x] : Number(x);
    if (Math.floor(n) === n && n >= 1 && n <= 5) set[n] = true;
  });
  const a = Object.keys(set).map(Number).sort((p, q) => p - q);
  return a.length ? a : null;
}

/** Días de descarga (hábiles, sin repetir) entre desde y hasta, ambos incluidos. */
function diasDeDescargaEntre_(desde, hasta, dows) {
  const out = [], vistos = {};
  // se arranca una semana antes: un feriado corre la descarga al siguiente día hábil
  for (let k = addDays_(desde, -7); k <= hasta; k = addDays_(k, 1)) {
    if (dows.indexOf(dow_(k)) < 0) continue;
    const d = esHabil_(k) ? k : siguienteHabil_(k);
    if (d >= desde && d <= hasta && !vistos[d]) { vistos[d] = true; out.push(d); }
  }
  return out.sort();
}

function esDiaDescarga_(k, dows) {
  return esHabil_(k) && diasDeDescargaEntre_(k, k, dows).length > 0;
}

/** Primera descarga estrictamente posterior a la fecha d. */
function siguienteDescarga_(d, dows) {
  return diasDeDescargaEntre_(addDays_(d, 1), addDays_(d, 28), dows)[0];
}

/** Fecha de vencimiento más lejana que trae el Rep1 cargado (hasta dónde llega lo cargado), o null. */
function maxFechaRep1_(sh) {
  if (!sh || sh.getLastRow() < 5) return null;
  let max = null;
  sh.getRange(5, 1, sh.getLastRow() - 4, 1).getValues().forEach(r => { const k = fechaKeyDeHoja_(r[0]); if (k && (!max || k > max)) max = k; });
  return max;
}

/**
 * Último día de envío que cubre un Rep1 que llega hasta fechaMax: el día cuyo primer
 * aviso (el de más anticipación) corresponde al último vencimiento que ya viene completo.
 */
function ultimoEnvioCubierto_(fechaMax, desde) {
  if (!fechaMax) return null;
  const dias = diasAviso_();
  // Días naturales: el Rep1 trae todos los vencimientos hasta fechaMax; el envío del día s necesita hasta s + a1.
  if (dias.natural) return addDays_(fechaMax, -Math.max(dias.a1, dias.a2));
  const pcov = anteriorHabil_(fechaMax);                    // último pago que ya viene completo
  return restarHabiles_(pcov, Math.max(dias.a1, dias.a2));
}

/** Días hábiles que cubre una descarga hecha en d0 (hasta la siguiente descarga). */
function longitudDesde_(d0) {
  const dows = diasDescarga_();
  if (!dows) return longitudTanda_();
  return Math.max(1, habilesEntre_(d0, siguienteDescarga_(d0, dows)));
}

/** ¿El día k toca descargar? (con calendario por días o con la regla de L días). */
function tocaDescargar_(k) {
  if (!esHabil_(k)) return false;
  const dows = diasDescarga_();
  if (dows) return esDiaDescarga_(k, dows);
  return esInicioTanda_(k, longitudTanda_(), cfgStr_('TANDA_ANCHOR_FECHA', ''));
}

/** Ventana de una descarga hecha en la fecha k. */
function ventanaDescarga_(k) {
  const dias = diasAviso_();
  return ventanaTanda_(k, longitudDesde_(k), dias.a1, dias.a2);
}

/**
 * Las próximas descargas (desde la fecha dada), con el rango del Rep1 y los
 * envíos que cubre cada una. cortes (opcional) marca las ya hechas.
 */
function calendarioDescargas_(desde, n, cortes) {
  const dows = diasDescarga_();
  if (!dows) return [];
  const lista = diasDeDescargaEntre_(desde, addDays_(desde, 120), dows).slice(0, n);
  const cub = cortes && cortes.rep1 && cortes.rep1.cubreHasta;
  return lista.map(f => {
    const L = longitudDesde_(f), v = ventanaDescarga_(f), sig = siguienteDescarga_(f, dows);
    const fin = ultimoEnvioCiclo_(f, L);
    const ult = cub ? ultimoEnvioCubierto_(cub, f) : null;           // lo cargado, contando desde el primer día de esta descarga
    const hecha = !!(ult && ult >= fin);     // lo cargado ya llega hasta donde cubre esta descarga
    let inh = false;
    for (let k = v.nominalDesde; k <= v.nominalHasta && !inh; k = addDays_(k, 1)) if (!esHabil_(k)) inh = true;
    return { fecha: f, dow: dow_(f), longitud: L, incluyeInhabiles: inh, ventana: v, enviosDesde: f, enviosHasta: fin, siguiente: sig, hecha: hecha };
  });
}

/** Día hábil que se toma como D0: hoy si es hábil, si no el siguiente. */
function diaBaseTanda_(hoy) { return esHabil_(hoy) ? hoy : siguienteHabil_(hoy); }

/** ¿D0 es día de inicio de tanda (toca descargar Rep1)? */
function esInicioTanda_(d0, L, anchor) {
  if (L <= 1) return true;
  if (!anchor || !esHabil_(anchor)) return true;       // sin ancla válida: se avisa todos los días
  const n = habilesEntre_(anchor, d0);
  return n >= 0 && n % L === 0;
}

/** Ventana de descarga para una descarga que inicia en d0 y cubre L días hábiles de envío. */
function ventanaTanda_(d0, L, a1, a2) {
  const aviso1 = a1 || 5, aviso2 = a2 || 1;
  const dias = [];
  let desde = null, hasta = null;
  const agregar = envio => {
    const p1 = pagosDelEnvio_(envio, aviso1), p2 = pagosDelEnvio_(envio, aviso2);
    p1.concat(p2).forEach(p => { if (!desde || p < desde) desde = p; if (!hasta || p > hasta) hasta = p; });
    dias.push({ envio: envio, aviso1Pagos: p1, aviso2Pagos: p2, aviso1Pago: p1.length ? p1[0] : null, aviso2Pago: p2.length ? p2[0] : null });
  };
  let nominalDesde, nominalHasta, pagoDesde, pagoHasta;
  if (conteoNatural_()) {
    // todos los días naturales, de d0 al día anterior a la siguiente descarga (fin de semana incluido)
    const fin = ultimoEnvioCiclo_(d0, L);
    for (let e = d0; e <= fin; e = addDays_(e, 1)) agregar(e);
    if (!desde) desde = hasta = addDays_(d0, 1);
    nominalDesde = desde; nominalHasta = hasta;                 // son fechas de vencimiento: el filtro del Rep1
    pagoDesde = siguienteHabil_(desde); pagoHasta = siguienteHabil_(hasta);
  } else {
    let envio = d0;
    for (let k = 0; k < L; k++) { if (k > 0) envio = sumarHabiles_(envio, 1); agregar(envio); }
    if (!desde) desde = hasta = siguienteHabil_(addDays_(d0, 1));
    pagoDesde = desde; pagoHasta = hasta;
    nominalDesde = addDays_(anteriorHabil_(addDays_(pagoDesde, -1)), 1);
    nominalHasta = pagoHasta;
  }
  return { d0: d0, longitud: L, pagoDesde: pagoDesde, pagoHasta: pagoHasta,
           nominalDesde: nominalDesde, nominalHasta: nominalHasta, dias: dias };
}

/** Línea de tiempo para la "regla" del front: desde hoy hasta pagoHasta + 2 días naturales. */
function lineaDeTiempo_(hoy, d0, vent, a1, a2) {
  const fin = addDays_(vent.pagoHasta, 2);
  const ref = conteoNatural_() ? hoy : d0;                     // el envío que se marca: el de hoy (aunque sea fin de semana)
  const p1 = pagosDelEnvio_(ref, a1), p2 = pagosDelEnvio_(ref, a2);
  const out = [];
  for (let k = hoy; k <= fin; k = addDays_(k, 1)) {
    const hab = esHabil_(k);
    out.push({
      fecha: k, dow: dow_(k), habil: hab, motivo: hab ? '' : motivoInhabil_(k),
      idx: (hab && k >= d0) ? habilesEntre_(d0, k) : null,
      esHoy: k === hoy, enRep1: k >= vent.nominalDesde && k <= vent.nominalHasta,
      aviso1: p1.indexOf(k) >= 0, aviso2: p2.indexOf(k) >= 0
    });
  }
  return out;
}

/** ¿El Rep1 que hay cargado ya cubre los avisos de hoy? (con cortes dados o leyendo la hoja del Rep1) */
function rep1CubreHoy_(cortes, hoy) {
  let c1 = cortes && cortes.rep1, cub = c1 && c1.cubreHasta;
  if (!c1) {
    try {
      const sh = spreadsheet_().getSheetByName(SHEETS.CACHE_REP1);
      if (sh) { c1 = leerCorteMeta_(sh); cub = maxFechaRep1_(sh); }
    } catch (e) { return false; }
  }
  if (!c1 || !c1.cargado || !c1.fechaKey || !cub) return false;
  const ult = ultimoEnvioCubierto_(cub, c1.fechaKey);
  return !!ult && ult >= hoy;
}

/** Estado completo de la descarga de hoy (lo consume el front). cortes (opcional): marca las descargas hechas. */
function estadoTanda_(cortes) {
  const hoy = hoyKey_();
  const dias = diasAviso_();
  const d0 = diaBaseTanda_(hoy);
  const dows = diasDescarga_();
  const L = longitudDesde_(d0);
  const anchor = cfgStr_('TANDA_ANCHOR_FECHA', '');
  let vent = ventanaTanda_(d0, L, dias.a1, dias.a2);
  // Día hábil que NO es de descarga del Rep1: el Rep1 que sirve es el de la última descarga programada
  // (misma regla del calendario: filtro desde el día siguiente a esa descarga). Si no se cargó, es el que falta.
  let descargaDeRef = null;
  if (dows && esHabil_(hoy) && !tocaDescargar_(hoy) && !rep1CubreHoy_(cortes, hoy)) {
    const ant = diasDeDescargaEntre_(addDays_(hoy, -14), addDays_(hoy, -1), dows).pop();
    if (ant) { vent = ventanaDescarga_(ant); descargaDeRef = ant; }
  }
  const calendario = calendarioDescargas_(d0, 6, cortes);
  const proxima = calendario.find(c => c.fecha > hoy) || null;
  return {
    hoy: hoy,
    esHabil: esHabil_(hoy),
    motivoInhabil: motivoInhabil_(hoy),
    d0: d0,
    obligatorioHasta: esHabil_(hoy) ? envioObligatorioHasta_(hoy) : hoy,     // hasta qué día debe alcanzar lo que se cargue hoy
    longitud: L,
    modo: dows ? 'semana' : 'uniforme',
    diasDescarga: dows || [],
    inicioTanda: tocaDescargar_(hoy),
    sinAncla: !dows && L > 1 && (!anchor || !esHabil_(anchor)),
    ventana: vent,
    descargaDeRef: descargaDeRef,        // fecha de la descarga programada a la que corresponde la ventana (solo en día sin descarga)
    calendario: calendario,
    coberturaRep1: cortes && cortes.rep1 && cortes.rep1.cubreHasta ? ultimoEnvioCubierto_(cortes.rep1.cubreHasta, cortes.rep1.fechaKey || hoy) : null,
    proxima: proxima ? Object.assign({ habilesFaltan: habilesEntre_(hoy, proxima.fecha) }, proxima) : null,
    dias: dias,
    linea: lineaDeTiempo_(hoy, d0, vent, dias.a1, dias.a2)
  };
}

/** aaaa-mm-dd → dd/mm/aaaa (para copiar al filtro del reporte). */
function fechaDMA_(k) { return k.slice(8, 10) + '/' + k.slice(5, 7) + '/' + k.slice(0, 4); }


// ─── Arranque en producción y calendario 2026-2027 ─────────────────────────

/** Primera fecha de vencimiento que se avisa (aaaa-mm-dd), o '' si no hay límite o si está el modo prueba. */
function avisosDesdeVencimiento_() {
  if (cfgBool_('MODO_PRUEBA', false)) return '';   // en modo prueba se ve todo: el arranque solo aplica a los envíos reales
  const v = cfgStr_('AVISOS_DESDE_VENCIMIENTO', '');
  return /^\d{4}-\d{2}-\d{2}$/.test(v) ? v : '';
}

/**
 * Una sola vez: pasa la hoja Config al calendario de descargas 2026-2027
 * (Rep1 miércoles y lunes, avisos desde lo que vence el 28/12/2026).
 * Solo cambia DIAS_DESCARGA si sigue en el ritmo anterior (lunes y jueves, o solo lunes);
 * si alguien ya eligió otros días, los respeta. También se puede correr a mano desde el editor.
 */
function migrarCalendarioDescargas_() {
  const props = PropertiesService.getScriptProperties();
  const MARCA = 'MIG_CALENDARIO_2026_2027';
  if (props.getProperty(MARCA)) return null;
  const sh = spreadsheet_().getSheetByName(SHEETS.CONFIG);
  if (!sh) return null;
  const hechos = [];
  const lr = sh.getLastRow();
  const vals = lr >= 3 ? sh.getRange(3, 1, lr - 2, 2).getValues() : [];
  const fila = k => { for (let i = 0; i < vals.length; i++) if (String(vals[i][0]).trim() === k) return i; return -1; };
  const iDias = fila('DIAS_DESCARGA');
  const def = CONFIG_DEFAULTS.filter(d => d[0] === 'DIAS_DESCARGA')[0];
  if (iDias < 0) { sh.getRange(sh.getLastRow() + 1, 1, 1, 3).setValues([def]); hechos.push('DIAS_DESCARGA = 3,1'); }
  else {
    const actual = String(vals[iDias][1]).replace(/\s+/g, '').split(/[,;]/).filter(Boolean).sort().join(',');
    if (actual === '1,4' || actual === '1' || actual === '') { sh.getRange(3 + iDias, 2, 1, 2).setValues([[def[1], def[2]]]); hechos.push('DIAS_DESCARGA: ' + (vals[iDias][1] || 'vacío') + ' → 3,1'); }
  }
  if (fila('AVISOS_DESDE_VENCIMIENTO') < 0) {
    sh.getRange(sh.getLastRow() + 1, 1, 1, 3).setValues([CONFIG_DEFAULTS.filter(d => d[0] === 'AVISOS_DESDE_VENCIMIENTO')[0]]);
    hechos.push('AVISOS_DESDE_VENCIMIENTO = 2026-12-28');
  }
  props.setProperty(MARCA, new Date().toISOString());
  invalidarConfig_();
  return hechos;
}

/** Para correr desde el editor de Apps Script: aplica el calendario 2026-2027 aunque ya se haya aplicado. */
function aplicarCalendarioDescargas() {
  PropertiesService.getScriptProperties().deleteProperty('MIG_CALENDARIO_2026_2027');
  const r = migrarCalendarioDescargas_() || [];
  console.log(r.length ? 'Cambios: ' + r.join(' · ') : 'La hoja Config ya tenía el calendario 2026-2027 (o días elegidos a mano, que se respetan).');
  return r;
}
