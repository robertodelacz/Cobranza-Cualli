/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — Tandas.gs
 *  Qué reporte descargar hoy, con qué rango, y qué avisos salen cada día.
 * ═══════════════════════════════════════════════════════════════════════════
 *
 *  Regla: "5 días" y "1 día" son DÍAS HÁBILES contados contra la fecha de pago
 *  efectiva (la fecha nominal pasada al siguiente día hábil). Un vencimiento en
 *  domingo se paga el lunes y se avisa como lunes.
 *
 *  Si hoy (día D0) se descarga el Rep1 y la tanda dura L días hábiles, el envío
 *  del día k (k = 0..L-1) cubre:
 *      aviso 1: pagos que caen en D0 + k + 5 días hábiles
 *      aviso 2: pagos que caen en D0 + k + 1 día hábil
 *  Por eso el Rep1 debe traer los pagos efectivos de D0+1 hábil a D0+(L+4) hábiles.
 *  Con L = 1 son los siguientes 5 días hábiles; el rango en fechas nominales
 *  incluye sábado y domingo cuando corresponde (por eso a veces son 7 días).
 */

function diasAviso_() {
  return {
    a1: Math.max(1, Math.round(cfgNum_('DIAS_TIPO_T_MENOS_5', 5))),
    a2: Math.max(1, Math.round(cfgNum_('DIAS_TIPO_T_MENOS_1', 1))),
    separacion: Math.max(0, Math.round(cfgNum_('SEPARACION_MINIMA_DIAS', 2)))
  };
}

function longitudTanda_() {
  return Math.max(1, Math.round(cfgNum_('TANDA_DIAS_HABILES', 1)));
}

// ─── Calendario de descargas por día de la semana ──────────────────────────
//  DIAS_DESCARGA = "1,4" → se descarga cada lunes y cada jueves (0 = domingo …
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
 * aviso (el de más anticipación) corresponde al último pago que ya viene completo.
 */
function ultimoEnvioCubierto_(fechaMax) {
  if (!fechaMax) return null;
  const dias = diasAviso_();
  return restarHabiles_(anteriorHabil_(fechaMax), Math.max(dias.a1, dias.a2));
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
  const ult = ultimoEnvioCubierto_(cortes && cortes.rep1 && cortes.rep1.cubreHasta);
  return lista.map(f => {
    const L = longitudDesde_(f), v = ventanaDescarga_(f), sig = siguienteDescarga_(f, dows);
    const hecha = !!(ult && ult >= sumarHabiles_(f, L - 1));     // lo cargado ya llega hasta donde cubre esta descarga
    let inh = false;
    for (let k = v.nominalDesde; k <= v.nominalHasta && !inh; k = addDays_(k, 1)) if (!esHabil_(k)) inh = true;
    return { fecha: f, dow: dow_(f), longitud: L, incluyeInhabiles: inh, ventana: v, enviosDesde: f, enviosHasta: sumarHabiles_(f, L - 1), siguiente: sig, hecha: hecha };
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

/** Ventana de descarga para una tanda que inicia en d0 y dura L días hábiles. */
function ventanaTanda_(d0, L, a1, a2) {
  const aviso1 = a1 || 5, aviso2 = a2 || 1;
  const pagoDesde = sumarHabiles_(d0, Math.min(aviso1, aviso2));
  const pagoHasta = sumarHabiles_(d0, (L - 1) + Math.max(aviso1, aviso2));
  const nominalDesde = addDays_(anteriorHabil_(addDays_(pagoDesde, -1)), 1);
  const nominalHasta = pagoHasta;
  const dias = [];
  let envio = d0;
  for (let k = 0; k < L; k++) {
    if (k > 0) envio = sumarHabiles_(envio, 1);
    dias.push({ envio: envio, aviso1Pago: sumarHabiles_(envio, aviso1), aviso2Pago: sumarHabiles_(envio, aviso2) });
  }
  return { d0: d0, longitud: L, pagoDesde: pagoDesde, pagoHasta: pagoHasta,
           nominalDesde: nominalDesde, nominalHasta: nominalHasta, dias: dias };
}

/** Línea de tiempo para la "regla" del front: desde hoy hasta pagoHasta + 2 días naturales. */
function lineaDeTiempo_(hoy, d0, vent, a1, a2) {
  const fin = addDays_(vent.pagoHasta, 2);
  const out = [];
  for (let k = hoy; k <= fin; k = addDays_(k, 1)) {
    const hab = esHabil_(k);
    const item = {
      fecha: k, dow: dow_(k), habil: hab, motivo: hab ? '' : motivoInhabil_(k),
      idx: (hab && k >= d0) ? habilesEntre_(d0, k) : null,
      esHoy: k === hoy, enRep1: k >= vent.nominalDesde && k <= vent.nominalHasta,
      aviso1: false, aviso2: false
    };
    vent.dias.forEach(dd => {
      if (dd.aviso1Pago === k) item.aviso1 = dd.envio === d0;
      if (dd.aviso2Pago === k) item.aviso2 = dd.envio === d0;
    });
    out.push(item);
  }
  return out;
}

/** Estado completo de la descarga de hoy (lo consume el front). cortes (opcional): marca las descargas hechas. */
function estadoTanda_(cortes) {
  const hoy = hoyKey_();
  const dias = diasAviso_();
  const d0 = diaBaseTanda_(hoy);
  const dows = diasDescarga_();
  const L = longitudDesde_(d0);
  const anchor = cfgStr_('TANDA_ANCHOR_FECHA', '');
  const vent = ventanaTanda_(d0, L, dias.a1, dias.a2);
  const calendario = calendarioDescargas_(d0, 6, cortes);
  const proxima = calendario.find(c => c.fecha > hoy) || null;
  return {
    hoy: hoy,
    esHabil: esHabil_(hoy),
    motivoInhabil: motivoInhabil_(hoy),
    d0: d0,
    longitud: L,
    modo: dows ? 'semana' : 'uniforme',
    diasDescarga: dows || [],
    inicioTanda: tocaDescargar_(hoy),
    sinAncla: !dows && L > 1 && (!anchor || !esHabil_(anchor)),
    ventana: vent,
    calendario: calendario,
    coberturaRep1: cortes && cortes.rep1 && cortes.rep1.cubreHasta ? ultimoEnvioCubierto_(cortes.rep1.cubreHasta) : null,
    proxima: proxima ? Object.assign({ habilesFaltan: habilesEntre_(hoy, proxima.fecha) }, proxima) : null,
    dias: dias,
    linea: lineaDeTiempo_(hoy, d0, vent, dias.a1, dias.a2)
  };
}

/** aaaa-mm-dd → dd/mm/aaaa (para copiar al filtro del reporte). */
function fechaDMA_(k) { return k.slice(8, 10) + '/' + k.slice(5, 7) + '/' + k.slice(0, 4); }
