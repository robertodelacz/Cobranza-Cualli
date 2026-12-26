/**
 * CalculadoraSaldos.gs — Calculadora de Saldos dentro de la plataforma de cobranza.
 *
 * El motor (dentro de CalcSaldo) son funciones puras: reciben datos y regresan resultados.
 * Al final están las funciones que lo conectan con los reportes y el catálogo de la plataforma.
 *
 * Referencia de reglas: hoja "Calculadora" del archivo Nuevo_Maestro.xlsx.
 * Diferencias deliberadas contra la hoja (todas marcadas con "DIF-HOJA"):
 *   1. Rep1 y Rep11 se filtran por la línea elegida (la hoja los sumaba completos).
 *   2. Rep1 solo cuenta parcialidades con fecha de vencimiento entre la fecha
 *      de corte y la fecha promesa (las anteriores ya vienen vencidas en Rep9).
 *   3. La tasa ordinaria ya no se lee del Maestro: se estima con Rep1 y Rep9 (estimarTasa) y el usuario
 *      la confirma o la captura a mano (la hoja la traía escrita a mano).
 *   4. Se suman las comisiones que ya trae Rep9 (*Saldo Comisiones + IVA), porque
 *      el *Saldo Vencido de Rep9 las incluye (verificado en las 3 líneas que las tienen).
 */


/* Motor de cálculo: idéntico al de la Calculadora de Saldos independiente (Calculo.gs). Va dentro de CalcSaldo para no chocar con los nombres de la plataforma. */
const CalcSaldo = (function () {
var CALC_DEFAULTS = {
  baseAnio: 360,                 // año comercial
  multiplicadorMoratoria: 2,     // tasa moratoria = tasa ordinaria x 2
  diaExtraMoratorio: 1,          // la hoja suma +1 día a los moratorios (día de la solicitud)
  baseDiasComision: 30,          // la hoja divide la pena entre 30
  penaPagoTardio: 0,             // % mensual de la pena proyectada (decimal o %); 0 = apagada, solo se suma la comisión de Rep9
  ivaComision: 0.16              // la hoja usa 16% fijo en la comisión (Hoja 8, col T)
};

/* ───────────── utilidades ───────────── */

function _norm(k) {
  return String(k == null ? '' : k)
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toLowerCase().replace(/\s+/g, ' ').trim();
}

/** Devuelve {clave_normalizada: valor}; si hay encabezados repetidos conserva el primero. */
function _normalizarFila(fila) {
  var out = {};
  for (var k in fila) {
    if (!Object.prototype.hasOwnProperty.call(fila, k)) continue;
    var nk = _norm(k);
    if (!(nk in out)) out[nk] = fila[k];
  }
  return out;
}

function _num(v) {
  if (v == null || v === '') return 0;
  if (typeof v === 'number') return isNaN(v) ? 0 : v;
  var n = parseFloat(String(v).replace(/[$,\s]/g, '').replace('%', ''));
  return isNaN(n) ? 0 : n;
}

function _lineaNum(v) {
  var n = parseInt(String(v == null ? '' : v).replace(/[^\d]/g, ''), 10);
  return isNaN(n) ? null : n;
}

/** Acepta 'yyyy-mm-dd', 'dd/mm/yyyy' o serial de Excel. Regresa 'yyyy-mm-dd' o null. */
function _aIso(v) {
  if (v == null || v === '') return null;
  if (typeof v === 'number') {
    if (v < 20000 || v > 80000) return null;
    var d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
    return d.toISOString().substring(0, 10);
  }
  var s = String(v).trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return null;
}

function _utc(iso) {
  var p = iso.split('-');
  return Date.UTC(+p[0], +p[1] - 1, +p[2]);
}

function _dias(isoA, isoB) {
  return Math.round((_utc(isoB) - _utc(isoA)) / 86400000);
}

/** Redondeo a 2 decimales, simétrico para negativos. */
function _r2(n) {
  var s = n < 0 ? -1 : 1;
  return s * Math.round((Math.abs(n) + 1e-9) * 100) / 100;
}

/** Formatos para los textos de fórmula del desglose. */
function _fmt(n) {
  var s = Math.abs(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return (n < 0 ? '-$' : '$') + s;
}
function _pct(n) { return (Math.round(n * 10000) / 100) + '%'; }
function _fecha(iso) { var p = iso.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }

/** Clave para comparar nombres de cliente: sin acentos, sin signos, en mayúsculas. */
function _clave(s) {
  return _norm(s).toUpperCase().replace(/[^A-Z0-9]/g, '');
}

function _sumarDias(iso, n) {
  return new Date(_utc(iso) + n * 86400000).toISOString().substring(0, 10);
}

function _tasaDecimal(t) {
  var n = _num(t);
  return n > 1 ? n / 100 : n;   // 36 -> 0.36 ; 0.36 -> 0.36
}

/* ───────────── consultas sobre los reportes ───────────── */

/** Líneas disponibles en Rep9: [{linea, cliente, idCliente}] */
function listarLineasRep9(rep9) {
  var out = [];
  for (var i = 0; i < rep9.length; i++) {
    var f = _normalizarFila(rep9[i]);
    var l = _lineaNum(f['linea de credito']);
    if (l == null) continue;
    out.push({ linea: l, cliente: f['nombre cliente'] || '', idCliente: f['num. cliente_id'] });
  }
  return out;
}

/** Otras líneas del mismo cliente en Rep9. */
function lineasDelCliente(rep9, linea) {
  var todas = listarLineasRep9(rep9);
  var yo = null;
  for (var i = 0; i < todas.length; i++) if (todas[i].linea === linea) yo = todas[i];
  if (!yo) return [];
  return todas.filter(function (x) {
    return x.linea !== linea && String(x.idCliente) === String(yo.idCliente);
  }).map(function (x) { return x.linea; });
}

/* Pena encendida (para validar el porcentaje antes de calcularla) */
function penaAplicaPre(cfg, pena) { return cfg ? !!cfg.aplica : pena > 0; }

/* ───────────── estimación de la tasa ───────────── */

/**
 * Sugiere la tasa ordinaria anual de una línea usando solo Rep9 y Rep1 (sin Maestro).
 * Idea: el interés de una parcialidad de Rep1 es saldo × tasa ÷ 360 × días del periodo, así que se despeja la tasa.
 *   - Si la primera parcialidad vence después del corte: (interés Rep1 − Int. Vigente de Rep9) cubre solo los días
 *     que faltan para ese vencimiento, sobre el capital vigente.
 *   - Si vence justo el día del corte: se usa la siguiente parcialidad (periodo completo entre ambos vencimientos).
 * No se puede estimar si la línea ya tiene saldo vencido o si Rep1 no trae parcialidades posteriores al corte.
 * Es solo una sugerencia: líneas revolventes con disposiciones de distinta fecha pueden dar una tasa distinta.
 * @param {Object} p {linea, fechaCorte, rep9, rep1, rep11}
 * @return {{ok:boolean, tasa?:number, detalle?:string, motivo?:string}}
 */
function estimarTasa(p) {
  var B = CALC_DEFAULTS.baseAnio;
  var linea = _lineaNum(p.linea), fc = _aIso(p.fechaCorte);
  if (linea == null || !fc) return { ok: false, motivo: 'Falta la línea o la fecha de solicitud.' };

  var r9 = null, rep9 = p.rep9 || [];
  for (var i = 0; i < rep9.length; i++) {
    var f9 = _normalizarFila(rep9[i]);
    if (_lineaNum(f9['linea de credito']) === linea) { r9 = f9; break; }
  }
  if (!r9) return { ok: false, motivo: 'La línea no aparece en Rep9.' };
  var capVig = _num(r9['cap. vigente']), intVig = _num(r9['int. vigente']);
  if (_num(r9['cap. vencido']) > 0 || _num(r9['int. vencido']) > 0)
    return { ok: false, motivo: 'La línea ya tiene saldo vencido: no se puede estimar la tasa con Rep1 y Rep9.' };
  if (!(capVig > 0)) return { ok: false, motivo: 'La línea no tiene capital vigente.' };

  var claveCliente = _clave(r9['nombre cliente']);
  var contratoLinea = {}, rep11 = p.rep11 || [];
  for (var z = 0; z < rep11.length; z++) {
    var g11 = _normalizarFila(rep11[z]);
    var kc = _lineaNum(g11['num. contrato']), kl = _lineaNum(g11['proy. financiero']);
    if (kc != null && kl != null) contratoLinea[kc] = kl;
  }
  var grupos = {}, rep1 = p.rep1 || [];
  var hermanas = lineasDelCliente(rep9, linea), sinSeparar = 0;
  for (var j = 0; j < rep1.length; j++) {
    var f1 = _normalizarFila(rep1[j]);
    var lr = f1['linea de credito'];
    if (lr !== undefined && lr !== null && lr !== '') {
      if (_lineaNum(lr) !== linea) continue;
    } else {
      if (!claveCliente || _clave(f1['nombre de cliente']) !== claveCliente) continue;
      var lc = contratoLinea[_lineaNum(f1['no. contrato'])];
      if (lc != null && lc !== linea) continue;
      if (lc == null && hermanas.length) sinSeparar++;       // contrato que Rep11 no ubica y el cliente tiene otras líneas
    }
    var v = _aIso(f1['fecha vencimiento']);
    if (!v || v < fc) continue;
    var g = grupos[v] || (grupos[v] = { cap: 0, int: 0 });
    g.cap += _num(f1['capital']); g.int += _num(f1['interes']);
  }
  if (sinSeparar) return { ok: false, motivo: 'El cliente tiene otras líneas (' + hermanas.join(', ') + ') y Rep1/Rep11 no permiten separar las parcialidades de esta.' };
  var fechas = Object.keys(grupos).sort();
  if (!fechas.length) return { ok: false, motivo: 'Rep1 no trae parcialidades de la línea a partir de la fecha de solicitud.' };

  var bal = capVig, prev = null, t = null, detalle = '';
  for (var k = 0; k < fechas.length; k++) {
    var fv = fechas[k], gk = grupos[fv];
    if (fv === fc) { bal -= gk.cap; prev = fv; continue; }          // vence el día del corte: sirve de punto de partida
    if (prev === null) {
      var dias1 = _dias(fc, fv), dif = gk.int - intVig;
      if (!(dif > 0) || dias1 <= 0) return { ok: false, motivo: 'El interés de Rep1 no supera al Int. Vigente de Rep9: no se puede estimar.' };
      t = dif * B / (bal * dias1);
      detalle = '(interés Rep1 ' + _fmt(gk.int) + ' − Int. Vigente Rep9 ' + _fmt(intVig) + ') × ' + B + ' ÷ (' + _fmt(bal) + ' capital vigente × ' + dias1 + ' días al ' + _fecha(fv) + ')';
    } else {
      var dias2 = _dias(prev, fv);
      if (!(gk.int > 0) || !(bal > 0) || dias2 <= 0) return { ok: false, motivo: 'La parcialidad siguiente no trae interés para estimar.' };
      t = gk.int * B / (bal * dias2);
      detalle = 'interés Rep1 ' + _fmt(gk.int) + ' × ' + B + ' ÷ (' + _fmt(bal) + ' saldo × ' + dias2 + ' días entre ' + _fecha(prev) + ' y ' + _fecha(fv) + ')';
    }
    break;
  }
  if (t === null) return { ok: false, motivo: 'La única parcialidad vence el mismo día de la solicitud: no hay periodo para estimar.' };
  var t3 = Math.round(t * 1000) / 1000;                              // las tasas de los contratos vienen a 0.1 % (rango real observado: hasta 60 %)
  if (!(t3 >= 0.03 && t3 <= 0.6)) return { ok: false, motivo: 'El resultado (' + _pct(t) + ') no es razonable; captura la tasa a mano.' };
  return { ok: true, tasa: t3, detalle: detalle + ' = ' + _pct(t) + ', redondeada a ' + _pct(t3) };
}

/* ───────────── cálculo principal ───────────── */

/**
 * @param {Object} p
 *   linea            número de línea de crédito
 *   fechaCorte       'yyyy-mm-dd' — fecha de solicitud = fecha de descarga de los reportes
 *   fechaPromesa     'yyyy-mm-dd'
 *   rep9, rep1, rep11  arreglos de filas (objetos con encabezados del reporte)
 *   tasaManual       tasa ordinaria anual (36 o 0.36), sugerida por estimarTasa o capturada
 *   tasaOrigen       texto con el origen de la tasa (para mostrarlo en pantalla y en parámetros)
 *   pena             {aplica, porcentaje (decimal: 0.01 = 1 %), comisionCubiertaHasta 'yyyy-mm-dd'} — pena por pago tardío
 *   opciones         sobrescribe CALC_DEFAULTS
 */
function calcularSaldo(p) {
  var o = {};
  var k;
  for (k in CALC_DEFAULTS) o[k] = CALC_DEFAULTS[k];
  if (p.opciones) for (k in p.opciones) o[k] = p.opciones[k];

  var adv = [];
  var linea = _lineaNum(p.linea);
  if (linea == null) return { ok: false, error: 'Captura el número de línea de crédito.' };

  var fc = _aIso(p.fechaCorte), fp = _aIso(p.fechaPromesa);
  if (!fc || !fp) return { ok: false, error: 'Falta la fecha de solicitud o la fecha promesa.' };
  var d = _dias(fc, fp);
  if (d < 0) return { ok: false, error: 'La fecha promesa no puede ser anterior a la fecha de solicitud.' };

  /* Rep9 */
  var r9 = null;
  var rep9 = p.rep9 || [];
  for (var i = 0; i < rep9.length; i++) {
    var f9 = _normalizarFila(rep9[i]);
    if (_lineaNum(f9['linea de credito']) === linea) { r9 = f9; break; }
  }
  if (!r9) return { ok: false, error: 'La línea ' + linea + ' no aparece en el Rep9 cargado.' };

  /* Tasa: ya no hay Maestro; viene de la pantalla (sugerida con Rep1/Rep9 o capturada) */
  var tasa = _tasaDecimal(p.tasaManual);
  var tasaOrigen = p.tasaOrigen || 'Captura manual';
  if (!(tasa > 0)) {
    return { ok: false, necesitaTasa: true, error: 'Captura la tasa ordinaria anual de la línea ' + linea + '.' };
  }
  var tasaMor = tasa * o.multiplicadorMoratoria;
  var B = o.baseAnio;

  /* IVA: Rep9 "IVA Cliente" (16 = PF, 0 = PFAE/PM) */
  var ivaRaw = r9['iva cliente'];
  if (ivaRaw === undefined || ivaRaw === null || ivaRaw === '')
    return { ok: false, error: 'Rep9 no trae "IVA Cliente" para la línea ' + linea + ' y no se puede definir el IVA.' };
  var ivaNum = _num(ivaRaw);
  var iva = ivaNum > 1 ? ivaNum / 100 : ivaNum;
  var ivaOrigen = 'Rep9 · IVA Cliente';

  /* Datos Rep9 */
  var capVig = _num(r9['cap. vigente']), capVenc = _num(r9['cap. vencido']);
  var intVig = _num(r9['int. vigente']), ivaIntVig = _num(r9['iva int. vigente']);
  var intVenc = _num(r9['int. vencido']), ivaIntVenc = _num(r9['iva int. vencido']);
  var morSap = _num(r9['moratorios']), ivaMorSap = _num(r9['iva moratorios']);
  var comR9 = _num(r9['*saldo comisiones']), ivaComR9 = _num(r9['*iva saldo comisiones']);
  var pagos = _num(r9['pagos no aplicados']);
  var morCont = _num(r9['mor. contabilizados']) + _num(r9['iva mor. contabilizados']);
  var moneda = r9['moneda'];
  if (moneda && String(moneda).toUpperCase() !== 'MXN') adv.push('La línea está en ' + moneda + '; esta calculadora asume pesos.');
  if (morCont) adv.push('Rep9 trae "Mor. Contabilizados" por ' + _r2(morCont) + '; no se suman (la hoja tampoco los usa). Revísalo.');

  /* Rep1: solo parcialidades de esta línea con corte <= vencimiento <= promesa.
     El Rep1 del SAP no siempre trae la línea (solo No. Contrato y nombre): en ese caso se ligan por
     nombre del cliente, y el Rep11 (contrato -> línea) separa los contratos de otras líneas del mismo cliente. */
  var inc = [], exc = [];
  var sR = 0, sS = 0, sT = 0, sU = 0, otros = 0;
  var rep1 = p.rep1 || [];
  var claveCliente = _clave(r9['nombre cliente']);
  var contratoLinea = {};
  var rep11all = p.rep11 || [];
  for (var z = 0; z < rep11all.length; z++) {
    var g11 = _normalizarFila(rep11all[z]);
    var kc = _lineaNum(g11['num. contrato']), kl = _lineaNum(g11['proy. financiero']);
    if (kc != null && kl != null) contratoLinea[kc] = kl;
  }
  var porNombre = 0, primerVenc = null;
  for (var j = 0; j < rep1.length; j++) {
    var f1 = _normalizarFila(rep1[j]);
    var lr = f1['linea de credito'];
    var tieneLinea = lr !== undefined && lr !== null && lr !== '';
    var cap = _num(f1['capital']), inte = _num(f1['interes']), ivaP = _num(f1['iva']), otr = _num(f1['otros']);
    var venc = _aIso(f1['fecha vencimiento']);
    var fila = { vencimiento: venc, capital: cap, interes: inte, iva: ivaP, otros: otr, contrato: f1['no. contrato'] };
    if (tieneLinea) {
      if (_lineaNum(lr) !== linea) continue;
    } else {
      if (!claveCliente || _clave(f1['nombre de cliente']) !== claveCliente) continue;
      porNombre++;
      var lc = contratoLinea[_lineaNum(f1['no. contrato'])];
      if (lc != null && lc !== linea) { fila.motivo = 'Contrato de otra línea del cliente (según Rep11)'; exc.push(fila); continue; }
    }
    if (venc && venc >= fc && (primerVenc === null || venc < primerVenc)) primerVenc = venc;
    if (!venc) { fila.motivo = 'Sin fecha de vencimiento válida'; exc.push(fila); continue; }
    if (venc < fc) { fila.motivo = 'Vence antes de la fecha de solicitud: ya viene vencida en Rep9'; exc.push(fila); continue; }
    if (venc > fp) { fila.motivo = 'Vence después de la fecha promesa'; exc.push(fila); continue; }
    var dr = _dias(venc, fp);
    fila.dias = dr;
    fila.interesOrdinarioQueNoCorre = cap * tasa / B * dr;
    fila.moratorio = cap * tasaMor / B * dr;
    sR += fila.interesOrdinarioQueNoCorre;
    sS += fila.moratorio;
    // Si vence justo el día de la promesa, ese día todavía es vigente (se paga ese día): no pasa a vencido.
    if (dr > 0) { sT += inte + ivaP; sU += cap; }
    otros += otr;
    inc.push(fila);
  }
  if (porNombre > 0) {
    var hermanas = lineasDelCliente(p.rep9 || [], linea);
    adv.push('Este Rep1 no trae la línea de crédito: sus parcialidades se ligaron por el nombre del cliente.' +
      (hermanas.length ? ' El cliente tiene otras líneas (' + hermanas.join(', ') + '): revisa en el detalle de Rep1 que las parcialidades sean de esta línea.' : ''));
  }
  if (otros) adv.push('Rep1 trae "Otros" por ' + _r2(otros) + ' en parcialidades que vencen antes de la promesa; no se suman (la hoja tampoco).');
  if (exc.length) adv.push(exc.length + ' renglón(es) de Rep1 de esta línea no se usaron (ver detalle).');

  /* Interés ordinario proyectado (sobre capital vigente), descontando lo que dejaría de correr */
  var intProy = capVig * tasa / B * d - sR;
  var ivaIntProy = intProy * iva;

  /* Moratorios: SAP (Rep9) + manuales sobre capital vencido (+día extra) + capital que vence antes de la promesa */
  var morManual = capVenc * tasaMor / B * (d + o.diaExtraMoratorio) + sS;
  var ivaMorManual = morManual * iva;

  /* Pena convencional por pago tardío (solo créditos en cuenta corriente / revolventes).
     Regla (Roberto, 9-dic-2026): 1 % (porcentaje del contrato) mensual, ÷ 30 por día, sobre el CAPITAL VIGENTE
     (el vencido ya genera moratorios) + IVA.
       - Si Rep9 no trae comisión: días = días vencido de Rep11 a la fecha de solicitud + días hasta la promesa.
         Si la línea aún no está vencida pero una parcialidad de Rep1 vence antes de la promesa: días desde ese vencimiento.
       - Si Rep9 ya trae comisión (se calculó a mano): solo los días nuevos, desde la fecha que cubre esa comisión
         (la captura el usuario; si no la da, desde la fecha de solicitud).
     p.pena = {aplica, porcentaje, comisionCubiertaHasta}. Sin p.pena (pruebas antiguas) se usa opciones.penaPagoTardio. */
  var penaCfg = p.pena || null;
  // p.pena.porcentaje va SIEMPRE como decimal (0.01 = 1 %): con 1 % no se puede adivinar si escribieron 1 o 0.01.
  var pena = penaCfg ? _num(penaCfg.porcentaje) : _tasaDecimal(o.penaPagoTardio);
  if (penaAplicaPre(penaCfg, pena) && pena > 0.1) adv.push('El porcentaje de pena (' + _pct(pena) + ' mensual) es muy alto; revisa que no se haya capturado mal.');
  var penaAplica = penaCfg ? !!penaCfg.aplica : pena > 0;
  var yaCobrada = (comR9 + ivaComR9) > 0;
  var penaProy = 0, diasPena = 0, dv = 0, filas11 = 0, fDiasPena = '', cubiertaIso = null;
  var rep11 = p.rep11 || [];
  for (var q = 0; q < rep11.length; q++) {
    var f11 = _normalizarFila(rep11[q]);
    if (_lineaNum(f11['proy. financiero']) !== linea) continue;
    filas11++;
    dv = Math.max(dv, _num(f11['dias vencido']));          // una sola vez por línea (el renglón más atrasado)
  }
  if (penaAplica && pena > 0) {
    if (yaCobrada) {
      cubiertaIso = penaCfg && penaCfg.comisionCubiertaHasta ? _aIso(penaCfg.comisionCubiertaHasta) : null;
      var desde = cubiertaIso || fc;
      diasPena = Math.max(0, _dias(desde, fp));
      fDiasPena = diasPena + ' días nuevos (del ' + _fecha(desde) + ' al ' + _fecha(fp) + '; la comisión de Rep9 ya cubre ' +
                  (cubiertaIso ? 'hasta el ' + _fecha(cubiertaIso) : 'hasta la fecha de solicitud') + ')';
      if (!cubiertaIso) adv.push('Rep9 ya trae comisión y no indicaste hasta qué fecha cubre: la pena nueva se contó desde la fecha de solicitud.');
    } else if (dv > 0) {
      diasPena = dv + d;
      fDiasPena = diasPena + ' días (' + dv + ' vencido según Rep11 + ' + d + ' proyectados)';
    } else {
      var maxDr = 0;
      for (var w = 0; w < inc.length; w++) if (inc[w].dias > maxDr) maxDr = inc[w].dias;
      diasPena = maxDr;
      fDiasPena = maxDr > 0 ? maxDr + ' días desde la primera parcialidad que vence antes de la promesa (la línea no está vencida en Rep11)'
                            : '0 días (la línea no tiene vencido en Rep11 ni parcialidades que venzan antes de la promesa)';
    }
    if (capVig === 0) adv.push('La base de la pena es el capital vigente y esta línea no tiene; la pena sale en 0.');
    penaProy = capVig * pena / o.baseDiasComision * diasPena;
  }
  // IVA de la comisión: columna "IVA Comisiones" de Rep9 (p. ej. "16%"); si no viene, el 16 % de la hoja
  var ivaComRaw = r9['iva comisiones'], ivaPena = o.ivaComision, ivaPenaOrigen = 'fijo de la hoja';
  if (ivaComRaw !== undefined && ivaComRaw !== null && ivaComRaw !== '') {
    var ivc = _num(ivaComRaw); ivaPena = ivc > 1 ? ivc / 100 : ivc; ivaPenaOrigen = 'Rep9 · IVA Comisiones';
  }
  var ivaPenaProy = penaProy * ivaPena;

  /* Conceptos (redondeados por concepto) */
  var C = {
    capitalVigente: _r2(capVig),
    capitalVencido: _r2(capVenc),
    interesVigente: _r2(intVig),
    ivaInteresVigente: _r2(ivaIntVig),
    interesProyectado: _r2(intProy),
    ivaInteresProyectado: _r2(ivaIntProy),
    interesVencido: _r2(intVenc),
    ivaInteresVencido: _r2(ivaIntVenc),
    moratoriosSap: _r2(morSap),
    ivaMoratoriosSap: _r2(ivaMorSap),
    moratoriosProyectados: _r2(morManual),
    ivaMoratoriosProyectados: _r2(ivaMorManual),
    comisionesRep9: _r2(comR9),
    ivaComisionesRep9: _r2(ivaComR9),
    penaProyectada: _r2(penaProy),
    ivaPenaProyectada: _r2(ivaPenaProy),
    pagosPorAplicar: _r2(pagos)
  };
  var trasladoCap = _r2(sU), trasladoInt = _r2(sT);

  var capital = _r2(C.capitalVigente + C.capitalVencido);
  var intereses = _r2(C.interesVigente + C.ivaInteresVigente + C.interesProyectado + C.ivaInteresProyectado +
                      C.interesVencido + C.ivaInteresVencido);
  var moratorios = _r2(C.moratoriosSap + C.ivaMoratoriosSap + C.moratoriosProyectados + C.ivaMoratoriosProyectados);
  var comisiones = _r2(C.comisionesRep9 + C.ivaComisionesRep9 + C.penaProyectada + C.ivaPenaProyectada);
  var total = _r2(capital + intereses + moratorios + comisiones + C.pagosPorAplicar);

  /* Vigente / vencido (misma lógica de la hoja, celdas C30 y C31) */
  // El vencido se suma directo de sus conceptos y el vigente es el resto: así el centavo de redondeo
  // queda en el vigente y un saldo 100% vigente no muestra centavos sueltos en el vencido.
  var vencido = _r2(C.capitalVencido + C.interesVencido + C.ivaInteresVencido + trasladoCap + trasladoInt +
                    moratorios + comisiones + C.pagosPorAplicar);
  var vigente = _r2(total - vencido);

  if (!(Math.abs(vigente + vencido - total) < 0.005)) adv.push('El cuadre vigente + vencido no coincide con el total. Avísale a sistemas.');
  if (total < 0) adv.push('El total sale negativo: hay pagos por aplicar mayores al saldo.');

  /* ───── Desglose para revisión: cada renglón con su fórmula y los números usados ───── */
  var tasaTxt = _pct(tasa), tasaMorTxt = _pct(tasaMor), ivaTxt = _pct(iva);
  var fProyecto = _fmt(capVig) + ' capital vigente × ' + tasaTxt + ' ÷ ' + B + ' × ' + d + ' día(s)';
  if (inc.length) fProyecto += ' − ' + _fmt(sR) + ' (interés que dejan de generar ' + inc.length + ' parcialidad(es) de Rep1 que se pagan antes de la promesa)';
  fProyecto += ' = ' + _fmt(C.interesProyectado);
  var fMorProy = _fmt(capVenc) + ' capital vencido × ' + tasaMorTxt + ' ÷ ' + B + ' × (' + d + ' día(s) + ' + o.diaExtraMoratorio + ' del día de la solicitud)';
  if (inc.length) fMorProy += ' + ' + _fmt(sS) + ' (moratorio de ' + inc.length + ' parcialidad(es) de Rep1 que vencen antes de la promesa)';
  fMorProy += ' = ' + _fmt(C.moratoriosProyectados);
  var fPena;
  if (penaAplica && pena > 0) {
    fPena = _fmt(capVig) + ' capital vigente × ' + _pct(pena) + ' ÷ ' + o.baseDiasComision + ' × ' + fDiasPena + ' = ' + _fmt(C.penaProyectada);
  } else if (penaAplica) {
    fPena = 'Marcaste que aplica pena por pago tardío pero el porcentaje es 0: no se proyecta nada.';
  } else {
    fPena = 'No aplica pena por pago tardío (no es cuenta corriente o no se marcó); solo se suma la comisión que ya trae Rep9.';
  }
  var fVig = _fmt(C.capitalVigente) + ' capital vigente + ' + _fmt(C.interesVigente + C.ivaInteresVigente) + ' intereses vigentes con IVA + ' +
             _fmt(C.interesProyectado + C.ivaInteresProyectado) + ' proyectados con IVA';
  if (trasladoCap || trasladoInt) fVig += ' − ' + _fmt(trasladoCap) + ' capital y ' + _fmt(trasladoInt) + ' intereses de parcialidades que pasan a vencido antes de la promesa';
  fVig += ' ≈ ' + _fmt(vigente) + ' (se obtiene como total − vencido; puede diferir un centavo por redondeo)';
  var fVenc = _fmt(C.capitalVencido) + ' capital vencido + ' + _fmt(C.interesVencido + C.ivaInteresVencido) + ' intereses vencidos con IVA + ' +
              _fmt(trasladoCap + trasladoInt) + ' de parcialidades que pasan a vencido + ' + _fmt(moratorios) + ' moratorios + ' +
              _fmt(comisiones) + ' comisiones + ' + _fmt(C.pagosPorAplicar) + ' pagos por aplicar = ' + _fmt(vencido);

  var desglose = [
    { grupo: 'capital', titulo: 'Capital', monto: capital, items: [
      { etiqueta: 'Vigente', monto: C.capitalVigente, formula: 'Rep9 · Cap. Vigente' },
      { etiqueta: 'Vencido', monto: C.capitalVencido, formula: 'Rep9 · Cap. Vencido' } ] },
    { grupo: 'intereses', titulo: 'Intereses ordinarios (con IVA)', monto: intereses, items: [
      { etiqueta: 'Vigentes a la fecha del reporte', monto: C.interesVigente, formula: 'Rep9 · Int. Vigente' },
      { etiqueta: 'IVA de vigentes', monto: C.ivaInteresVigente, formula: 'Rep9 · IVA Int. Vigente' },
      { etiqueta: 'Proyectados a la fecha promesa', monto: C.interesProyectado, formula: fProyecto },
      { etiqueta: 'IVA de proyectados', monto: C.ivaInteresProyectado, formula: _fmt(intProy) + ' × ' + ivaTxt + ' (' + ivaOrigen + ') = ' + _fmt(C.ivaInteresProyectado) },
      { etiqueta: 'Vencidos', monto: C.interesVencido, formula: 'Rep9 · Int. Vencido' },
      { etiqueta: 'IVA de vencidos', monto: C.ivaInteresVencido, formula: 'Rep9 · IVA Int. Vencido' } ] },
    { grupo: 'moratorios', titulo: 'Intereses moratorios (con IVA)', monto: moratorios, items: [
      { etiqueta: 'Ya calculados en SAP', monto: C.moratoriosSap, formula: 'Rep9 · Moratorios' },
      { etiqueta: 'IVA de los de SAP', monto: C.ivaMoratoriosSap, formula: 'Rep9 · IVA Moratorios' },
      { etiqueta: 'Proyectados a la fecha promesa', monto: C.moratoriosProyectados, formula: fMorProy },
      { etiqueta: 'IVA de proyectados', monto: C.ivaMoratoriosProyectados, formula: _fmt(morManual) + ' × ' + ivaTxt + ' (' + ivaOrigen + ') = ' + _fmt(C.ivaMoratoriosProyectados) } ] },
    { grupo: 'comisiones', titulo: 'Comisiones (con IVA)', monto: comisiones, items: [
      { etiqueta: 'Pendientes en Rep9', monto: C.comisionesRep9, formula: 'Rep9 · *Saldo Comisiones' },
      { etiqueta: 'IVA de las de Rep9', monto: C.ivaComisionesRep9, formula: 'Rep9 · *IVA Saldo Comisiones' },
      { etiqueta: 'Pena por pago tardío proyectada', monto: C.penaProyectada, formula: fPena },
      { etiqueta: 'IVA de la pena', monto: C.ivaPenaProyectada, formula: _fmt(penaProy) + ' × ' + _pct(ivaPena) + ' (' + ivaPenaOrigen + ') = ' + _fmt(C.ivaPenaProyectada) } ] },
    { grupo: 'pagos', titulo: 'Pagos por aplicar', monto: C.pagosPorAplicar, items: [
      { etiqueta: 'Pagos no aplicados', monto: C.pagosPorAplicar, formula: 'Rep9 · Pagos No Aplicados (negativo = a favor del cliente)' } ] }
  ];

  var cierre = [
    { etiqueta: 'Saldo total a pagar', monto: total, formula: _fmt(capital) + ' capital + ' + _fmt(intereses) + ' intereses + ' + _fmt(moratorios) + ' moratorios + ' +
        _fmt(comisiones) + ' comisiones + ' + _fmt(C.pagosPorAplicar) + ' pagos por aplicar = ' + _fmt(total) },
    { etiqueta: 'Saldo vigente', monto: vigente, formula: fVig },
    { etiqueta: 'Saldo vencido', monto: vencido, formula: fVenc }
  ];

  var parametros = [
    ['Fecha de solicitud (corte de los reportes)', _fecha(fc)],
    ['Fecha promesa de pago', _fecha(fp)],
    ['Días proyectados', d + ' = fecha promesa − fecha de solicitud'],
    ['Tasa ordinaria anual', tasaTxt + ' (' + tasaOrigen + ')'],
    ['Tasa moratoria anual', tasaMorTxt + ' = tasa ordinaria × ' + o.multiplicadorMoratoria],
    ['IVA', ivaTxt + ' (' + ivaOrigen + ')'],
    ['Año comercial', B + ' días'],
    ['Día extra en moratorios', '+' + o.diaExtraMoratorio + ' (el día de la solicitud)'],
    ['Pena por pago tardío', (penaAplica && pena > 0) ? _pct(pena) + ' mensual sobre capital vigente, ' + diasPena + ' día(s)' : 'No aplica: solo la comisión que trae Rep9']
  ];
  var rep9Usado = [
    ['Cap. Vigente', capVig], ['Cap. Vencido', capVenc],
    ['Int. Vigente', intVig], ['IVA Int. Vigente', ivaIntVig],
    ['Int. Vencido', intVenc], ['IVA Int. Vencido', ivaIntVenc],
    ['Moratorios', morSap], ['IVA Moratorios', ivaMorSap],
    ['*Saldo Comisiones', comR9], ['*IVA Saldo Comisiones', ivaComR9],
    ['Pagos No Aplicados', pagos]
  ];

  return {
    ok: true,
    entrada: {
      linea: linea,
      cliente: r9['nombre cliente'] || '',
      idCliente: r9['num. cliente_id'],
      fechaCorte: fc, fechaPromesa: fp, dias: d,
      tasaOrdinaria: tasa, tasaMoratoria: tasaMor, tasaOrigen: tasaOrigen,
      iva: iva, penaPagoTardio: pena, penaAplica: penaAplica, penaDias: diasPena,
      diaExtraMoratorio: o.diaExtraMoratorio
    },
    conceptos: C,
    traslado: { capital: trasladoCap, intereses: trasladoInt },
    resumen: {
      capital: capital,
      interesesOrdinarios: intereses,
      moratorios: moratorios,
      comisiones: comisiones,
      pagosPorAplicar: C.pagosPorAplicar,
      total: total
    },
    vigente: vigente,
    vencido: vencido,
    desglose: desglose,
    cierre: cierre,
    parametros: parametros,
    rep9Usado: rep9Usado,
    rep1Incluidos: inc,
    rep1Excluidos: exc,
    primerVencimiento: primerVenc,
    advertencias: adv
  };
}

/**
 * ¿Qué pasa si no paga a tiempo? Recalcula el saldo para varias fechas de pago a partir del
 * primer vencimiento de Rep1 de la línea (o de la fecha promesa si no hay parcialidades).
 * Cada fila es un cálculo completo, con las mismas reglas que calcularSaldo.
 */
function proyectarPagoTardio(p, offsets) {
  var base = calcularSaldo(p);
  if (!base.ok) return null;
  var inicio = base.primerVencimiento || base.entrada.fechaPromesa;
  var offs = offsets || [0, 1, 2, 3, 5, 7, 10, 15, 30];
  var filas = [], prev = null, r0 = null;
  for (var i = 0; i < offs.length; i++) {
    var fecha = _sumarDias(inicio, offs[i]);
    var q = {};
    for (var k in p) q[k] = p[k];
    q.fechaPromesa = fecha;
    var r = calcularSaldo(q);
    if (!r.ok) continue;
    if (!r0) r0 = r;
    filas.push({
      fecha: fecha, offset: offs[i],
      total: r.resumen.total, moratorios: r.resumen.moratorios,
      cambio: prev === null ? null : _r2(r.resumen.total - prev)
    });
    prev = r.resumen.total;
  }
  if (!r0) return null;
  // Lo que vence en la fecha de inicio (ese día todavía es vigente, por eso no sale de "traslado")
  var capVence = 0, intVence = 0;
  for (var m = 0; m < r0.rep1Incluidos.length; m++) {
    capVence += r0.rep1Incluidos[m].capital;
    intVence += r0.rep1Incluidos[m].interes + r0.rep1Incluidos[m].iva;
  }
  return {
    fechaInicio: inicio,
    hayParcialidades: !!base.primerVencimiento,
    capitalQueVence: _r2(capVence),
    interesQueVence: _r2(intVence),
    moratorioPorDia: filas.length > 1 ? _r2(filas[1].moratorios - filas[0].moratorios) : 0,
    tasaMoratoria: base.entrada.tasaMoratoria,
    filas: filas
  };
}

  return { calcularSaldo: calcularSaldo, estimarTasa: estimarTasa, proyectarPagoTardio: proyectarPagoTardio, lineasDelCliente: lineasDelCliente, listarLineasRep9: listarLineasRep9, lineaNum: _lineaNum, CALC_DEFAULTS: CALC_DEFAULTS };
})();

/* ═══════════════════════════════════════════════════════════════════════════
   CONEXIÓN CON LA PLATAFORMA
   El motor de arriba no sabe nada de hojas: aquí se le entregan los reportes que
   la plataforma ya tiene cargados (Rep9, Rep1, Rep 11), la tasa del catálogo y las
   reglas que marca el usuario en el asistente (fecha promesa y pena).
   ═══════════════════════════════════════════════════════════════════════════ */

/** Filas del caché como objetos con los encabezados del reporte (el motor las lee por nombre). */
function calcFilasComoObjetos_(sh, n) {
  const enc = sh.getRange(4, 1, 1, n).getValues()[0].map(h => String(h || '').trim());
  return leerCache_(sh, n).map(r => {
    const o = {};
    enc.forEach((h, i) => {
      if (!h || (h in o)) return;
      const v = r[i];
      o[h] = Object.prototype.toString.call(v) === '[object Date]' ? fechaKeyDeHoja_(v) : v;
    });
    return o;
  });
}

/** Reportes cargados, ya listos para el motor. */
function calcReportes_() {
  const ss = spreadsheet_();
  const sh9 = ss.getSheetByName(SHEETS.CACHE_REP9), sh1 = ss.getSheetByName(SHEETS.CACHE_REP1);
  if (!sh9 || sh9.getLastRow() < 5) return { ok: false, error: 'Todavía no hay un Rep9 cargado. Súbelo en Hoy › Cargar reportes.' };
  const c9 = leerCorteMeta_(sh9);
  if (!c9.fechaKey) return { ok: false, error: 'No pude leer la fecha del Rep9 cargado.' };
  const hay1 = !!(sh1 && sh1.getLastRow() >= 5);
  return {
    ok: true, c9: c9, c1: hay1 ? leerCorteMeta_(sh1) : null,
    rep9: calcFilasComoObjetos_(sh9, REP9_HEADERS.length),
    rep1: hay1 ? calcFilasComoObjetos_(sh1, REP1_HEADERS.length) : [],
    rep1Hasta: hay1 ? maxFechaRep1_(sh1) : null
  };
}

/** Días vencido de la línea según el Rep 11 cargado, ajustados al corte del Rep9. */
function calcDiasVencido_(linea, corte9) {
  let r11 = null;
  try { r11 = leerRep11_(); } catch (e) { logErr_('calculadora rep11', e); }
  if (!r11 || !r11.cargado) return { cargado: false, dias: 0, fecha: null, ajuste: 0 };
  const l = lineasRep11_(r11.filas).find(x => x.linea === linea);
  const F = r11.corte.fechaReporte;
  if (!l || !(l.dias > 0)) return { cargado: true, dias: 0, fecha: F, ajuste: 0, enRep11: !!l };
  const ajuste = F && corte9 ? diffDays_(F, corte9) : 0;
  return { cargado: true, dias: Math.max(0, l.dias + ajuste), fecha: F, ajuste: ajuste, enRep11: true, diasRep11: l.dias };
}

/** Todas las líneas del Rep9 para buscar en el asistente. */
function calcLineas_() {
  const r9 = rep9Cargado_();
  if (!r9) return { ok: false, error: 'Todavía no hay un Rep9 cargado. Súbelo en Hoy › Cargar reportes.' };
  const tasas = leerTasas_(), contactos = leerContactos_();
  const lineas = [];
  r9.mapa.forEach((x, linea) => {
    const s = saldosDeRep9_(x), t = tasas.get(linea), c = contactos.get(linea);
    lineas.push({ linea: linea, cliente: (c && c.cliente) || String(x[REP9.NOMBRE] || ''), grupo: String(x[REP9.CLIENTE_ID] || '').replace(/\.0+$/, ''),
      moneda: String(x[REP9.MONEDA] || 'MXN').trim().toUpperCase() || 'MXN', saldoTotal: s.saldoTotal, saldoVencido: s.saldoVencido, tasa: t && t.tasa > 0 ? t.tasa : null });
  });
  lineas.sort((a, b) => a.cliente < b.cliente ? -1 : a.cliente > b.cliente ? 1 : (a.linea < b.linea ? -1 : 1));
  return { ok: true, corte: { fechaKey: r9.corte.fechaKey, fechaHora: r9.corte.fechaHora }, penaPct: cfgNum_('CALC_PENA_PORCENTAJE', 1), lineas: lineas };
}

/** Lo que el asistente necesita saber en cuanto eligen al cliente: tasa, comisión del Rep9, otras líneas. */
function calcPreparar_(lineaIn) {
  const linea = normLinea_(lineaIn);
  if (!linea) return { ok: false, error: 'Indica la línea de crédito.' };
  const R = calcReportes_(); if (!R.ok) return R;
  let fila = null;
  for (let i = 0; i < R.rep9.length; i++) { if (CalcSaldo.lineaNum(R.rep9[i]['Línea de crédito']) === Number(linea)) { fila = R.rep9[i]; break; } }
  if (!fila) return { ok: false, error: 'La línea ' + linea + ' no aparece en el Rep9 cargado.' };
  const t = leerTasas_().get(linea) || null;
  const com = round2_(num_(fila['*Saldo Comisiones']) + num_(fila['*IVA Saldo Comisiones']));
  const dv = calcDiasVencido_(linea, R.c9.fechaKey);
  const out = {
    ok: true, linea: linea, cliente: nombresCatalogo_().get(linea) || String(fila['Nombre Cliente'] || ''), moneda: String(fila['Moneda'] || 'MXN').toUpperCase(),
    corte9: R.c9.fechaKey, corte1: R.c1 ? R.c1.fechaKey : null, rep1Hasta: R.rep1Hasta,
    tasa: t && t.tasa > 0 ? t.tasa : null, tasaOrigen: t && t.tasa > 0 ? 'Catálogo de tasas' : null,
    comisionRep9: com, rep11: dv,
    otrasLineas: CalcSaldo.lineasDelCliente(R.rep9, Number(linea)),
    capVencido: round2_(num_(fila['Cap. Vencido']))
  };
  if (!out.tasa) {
    const e = CalcSaldo.estimarTasa({ linea: linea, fechaCorte: R.c9.fechaKey, rep9: R.rep9, rep1: R.rep1, rep11: [] });
    out.tasaSugerida = e.ok ? { tasa: e.tasa, detalle: e.detalle } : null;
    out.tasaMotivo = e.ok ? '' : e.motivo;
  }
  return out;
}

/**
 * payload: { linea, fechaPromesa (aaaa-mm-dd), tasa (opcional, 0.36 o 36), tasaOrigen (opcional),
 *            pena: { aplica, porcentaje (decimal), comisionCubiertaHasta } }
 */
function calcSaldo_(p) {
  const linea = normLinea_(p && p.linea);
  if (!linea) return { ok: false, error: 'Indica la línea de crédito.' };
  const R = calcReportes_(); if (!R.ok) return R;
  const t = leerTasas_().get(linea) || null;
  const tasa = p.tasa > 0 ? p.tasa : (t && t.tasa > 0 ? t.tasa : null);
  const tasaOrigen = p.tasa > 0 ? (p.tasaOrigen || 'Captura manual') : 'Catálogo de tasas';
  const pena = p.pena || { aplica: false };
  const dv = calcDiasVencido_(linea, R.c9.fechaKey);
  const rep11 = dv.dias > 0 ? [{ 'Proy. Financiero': Number(linea), 'Días Vencido': dv.dias }] : [];
  const res = CalcSaldo.calcularSaldo({
    linea: Number(linea), fechaCorte: R.c9.fechaKey, fechaPromesa: p.fechaPromesa, rep9: R.rep9, rep1: R.rep1, rep11: rep11,
    tasaManual: tasa, tasaOrigen: tasaOrigen, pena: { aplica: !!pena.aplica, porcentaje: Number(pena.porcentaje) || 0, comisionCubiertaHasta: pena.comisionCubiertaHasta || null }
  });
  if (!res.ok) return res;
  res.entrada.cliente = nombresCatalogo_().get(linea) || res.entrada.cliente;   // el nombre del catálogo, igual que en los avisos
  res.otrasLineas = CalcSaldo.lineasDelCliente(R.rep9, Number(linea));
  res.proyeccion = CalcSaldo.proyectarPagoTardio({
    linea: Number(linea), fechaCorte: R.c9.fechaKey, fechaPromesa: p.fechaPromesa, rep9: R.rep9, rep1: R.rep1, rep11: rep11,
    tasaManual: tasa, tasaOrigen: tasaOrigen, pena: { aplica: !!pena.aplica, porcentaje: Number(pena.porcentaje) || 0, comisionCubiertaHasta: pena.comisionCubiertaHasta || null }
  });
  // Avisos de la plataforma (de dónde salieron los datos y qué tan frescos son)
  const av = [];
  if (R.c9.fechaKey < hoyKey_()) av.push('El Rep9 es del ' + fechaDMA_(R.c9.fechaKey) + ': los pagos posteriores a ese corte no están reflejados.');
  if (!R.c1) av.push('No hay un Rep1 cargado: no se consideraron cuotas que venzan antes de la fecha promesa.');
  else if (R.rep1Hasta && R.rep1Hasta < p.fechaPromesa) av.push('El Rep1 cargado llega hasta el ' + fechaDMA_(R.rep1Hasta) + ': las cuotas posteriores a esa fecha no se consideraron.');
  if (pena.aplica && dv.enRep11 && dv.cargado) av.push('Los días vencidos de la pena salen del Rep 11 del ' + fechaDMA_(dv.fecha) + (dv.ajuste ? ', ajustados ' + (dv.ajuste > 0 ? '+' : '') + dv.ajuste + ' día(s) al corte del Rep9' : '') + '.');
  if (pena.aplica && !dv.cargado && res.entrada.penaDias === 0 && res.conceptos.capitalVencido > 0) av.push('No hay un Rep 11 cargado: sin él, los días vencidos de la pena se toman como 0.');
  res.avisosPlataforma = av;
  res.contexto = { corte9: R.c9.fechaKey, corte1: R.c1 ? R.c1.fechaKey : null, rep1Hasta: R.rep1Hasta, rep11: dv, tasaOrigen: tasaOrigen };
  return res;
}

/* ───────────── PDF del saldo ─────────────
   El PDF se arma en el servidor volviendo a calcular con los mismos datos que se eligieron en la pantalla
   (no se confía en las cifras que mande el navegador). Colores de Cualli: amarillo y grises. */

function calcEsc_(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function calcMx_(n, mon) {
  const v = Number(n) || 0, s = Math.abs(v).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return (v < 0 ? '-' : '') + (mon === 'USD' ? 'US$' : '$') + s;
}
function calcPctTxt_(n) { return (Math.round(Number(n) * 10000) / 100) + '%'; }

function calcPdfHtml_(res, ctx) {
  const e = res.entrada, r = res.resumen, mon = ctx.moneda || 'MXN', M = n => calcMx_(n, mon);
  const td = 'padding:7px 10px;border-bottom:1px solid #E3E3E3;';
  const filas = [['Capital', r.capital], ['Intereses ordinarios (con IVA)', r.interesesOrdinarios], ['Intereses moratorios (con IVA)', r.moratorios], ['Comisiones (con IVA)' + (e.penaAplica ? ', incluye la pena por pago tardío' : ''), r.comisiones]];
  if (r.pagosPorAplicar) filas.push(['Pagos por aplicar', r.pagosPorAplicar]);
  const comp = filas.map(f => '<tr><td style="' + td + '">' + calcEsc_(f[0]) + '</td><td style="' + td + 'text-align:right;">' + M(f[1]) + '</td></tr>').join('');
  const detalle = (res.desglose || []).map(g => '<tr><td colspan="2" style="padding:8px 10px 3px;font-weight:bold;color:#2A2A2A;border-bottom:2px solid #2A2A2A;">' + calcEsc_(g.titulo) + ' <span style="float:right;">' + M(g.monto) + '</span></td></tr>' +
    g.items.filter(i => Math.abs(i.monto) > 0.004).map(i => '<tr><td style="padding:4px 10px 4px 18px;border-bottom:1px solid #F1F1F1;color:#515151;">' + calcEsc_(i.etiqueta) + '</td><td style="padding:4px 10px;border-bottom:1px solid #F1F1F1;text-align:right;color:#515151;">' + M(i.monto) + '</td></tr>').join('')).join('');
  const notas = (res.avisosPlataforma || []).concat(res.advertencias || []).map(n => '<li style="margin:0 0 3px;">' + calcEsc_(n) + '</li>').join('');
  const dato = (k, v) => '<tr><td style="padding:3px 0;color:#6B6B6B;width:170px;">' + k + '</td><td style="padding:3px 0;color:#1F1F1F;">' + v + '</td></tr>';
  let idc = '';
  try { const ids = leerIdsClientes_(); if (ids && ids.ok && ids.ids && ids.ids[e.linea]) idc = String(ids.ids[e.linea]); } catch (x) { logErr_('calculadora pdf id', x); }
  let quien = ''; try { quien = usuarioActual_().email; } catch (x) { quien = ''; }
  const ahora = Utilities.formatDate(new Date(), 'America/Mexico_City', 'dd/MM/yyyy HH:mm');
  return '<html><head><meta charset="utf-8"></head><body style="font-family:Arial,Helvetica,sans-serif;color:#1F1F1F;font-size:12px;margin:0;">' +
    '<table style="width:100%;border-collapse:collapse;"><tr><td style="background:#FDB913;padding:16px 28px;">' +
    '<div style="font-size:11px;color:#2A2A2A;font-weight:bold;">Financiera Cualli</div>' +
    '<div style="font-size:20px;font-weight:bold;color:#1F1F1F;margin-top:3px;">Saldo proyectado al ' + calcEsc_(fechaDMA_(e.fechaPromesa)) + '</div></td></tr></table>' +
    '<div style="margin:18px 28px 0;">' +
    '<table style="width:100%;border-collapse:collapse;margin-bottom:16px;">' +
      dato('Cliente', '<b>' + calcEsc_(e.cliente) + '</b>') + (idc ? dato('ID del cliente', calcEsc_(idc)) : '') + dato('Línea de crédito', calcEsc_(e.linea) + ' · ' + calcEsc_(mon)) +
      dato('Reportes del', calcEsc_(fechaDMA_(e.fechaCorte))) + dato('Fecha de pago', calcEsc_(fechaDMA_(e.fechaPromesa)) + ' (' + e.dias + ' día(s) después de los reportes)') +
      dato('Pena por pago tardío', e.penaAplica ? 'Sí, ' + calcPctTxt_(e.penaPagoTardio) + ' mensual sobre el capital vigente' : 'No aplica') + '</table>' +
    '<table style="width:100%;border-collapse:collapse;"><tr style="background:#F1F1F1;"><td style="padding:8px 10px;font-weight:bold;">Concepto</td><td style="padding:8px 10px;font-weight:bold;text-align:right;">Importe</td></tr>' + comp +
      '<tr style="background:#FDB913;"><td style="padding:11px 10px;font-weight:bold;font-size:14px;">SALDO TOTAL A PAGAR</td><td style="padding:11px 10px;font-weight:bold;font-size:14px;text-align:right;">' + M(r.total) + ' ' + calcEsc_(mon) + '</td></tr></table>' +
    '<div style="margin-top:6px;color:#6B6B6B;font-size:11px;">Del total, ' + M(res.vigente) + ' es saldo vigente y ' + M(res.vencido) + ' es saldo vencido.</div>' +
    (notas ? '<div style="margin-top:14px;padding:8px 12px;background:#FFF9E6;border-left:4px solid #FDB913;font-size:10.5px;color:#6B4A00;"><b>Ten en cuenta:</b><ul style="margin:4px 0 0 16px;padding:0;">' + notas + '</ul></div>' : '') +
    '<div style="margin-top:20px;font-weight:bold;font-size:12.5px;">Cómo se compone</div><table style="width:100%;border-collapse:collapse;font-size:11px;margin-top:4px;">' + detalle + '</table>' +
    '<div style="margin-top:20px;color:#6B6B6B;font-size:9.5px;line-height:1.5;">Tasa ordinaria anual ' + calcPctTxt_(e.tasaOrdinaria) + ' (' + calcEsc_(e.tasaOrigen) + '); tasa moratoria anual ' + calcPctTxt_(e.tasaMoratoria) + '; año de 360 días. ' +
      'El monto puede cambiar si se aplican pagos o se registran movimientos posteriores a la fecha de los reportes.<br>Generado el ' + ahora + (quien ? ' por ' + calcEsc_(quien) : '') + '.</div>' +
    '</div></body></html>';
}

/** payload igual al de calcSaldo_. Devuelve { nombre, base64 } del PDF. */
function calcPdf_(p) {
  const res = calcSaldo_(p || {});
  if (!res.ok) return res;
  const prep = calcPreparar_(p.linea);
  const html = calcPdfHtml_(res, { moneda: prep.ok ? prep.moneda : 'MXN' });
  const blob = Utilities.newBlob(html, 'text/html', 'saldo.html').getAs('application/pdf');
  const nombre = 'Saldo_' + res.entrada.linea + '_' + String(res.entrada.fechaPromesa).replace(/-/g, '') + '.pdf';
  return { ok: true, nombre: nombre, base64: Utilities.base64Encode(blob.getBytes()) };
}
