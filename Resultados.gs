/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — Resultados.gs
 *  ¿Pagaron a tiempo? Cruza cada cuota (histórico del Rep1) con los avisos que
 *  recibió (Bitácora) y con el saldo vencido de los días siguientes (histórico del Rep9).
 * ═══════════════════════════════════════════════════════════════════════════
 *
 *  Una cuota se cuenta "a tiempo" si CARTERA_DIAS_MIN días después de su día de pago la
 *  línea ya no tenía saldo vencido, o si alguien anotó un pago con fecha de ese día o antes.
 *  Se mira la línea completa: quien ya arrastraba atraso cuenta como vencido.
 */

const RESULTADOS_MAX_FILAS = 80000;

function fechaHist_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, ssTz_(), 'yyyy-MM-dd');
  return String(v || '').replace(/^'/, '').slice(0, 10);
}

/** Fotos del Rep9: { dias: [fechas], porDia: Map fecha → Map línea → vencido }. La última carga de cada día manda. */
function fotosRep9_(desde) {
  const sh = spreadsheet_().getSheetByName(SHEETS.HIST_REP9), porDia = new Map(), corteDe = new Map();
  if (!sh || sh.getLastRow() < 2) return { dias: [], porDia: porDia };
  const n = Math.min(sh.getLastRow() - 1, RESULTADOS_MAX_FILAS), ini = sh.getLastRow() - n + 1;
  sh.getRange(ini, 1, n, 13).getValues().forEach(r => {
    const f = fechaHist_(r[1]), l = normLinea_(r[2]); if (!f || !l || f < desde) return;
    const corte = String(r[0]);
    if (corteDe.get(f) !== corte) { corteDe.set(f, corte); porDia.set(f, new Map()); }
    let t = 0; for (let i = 6; i <= 12; i++) t += num_(r[i]);
    porDia.get(f).set(l, round2_(t));
  });
  return { dias: Array.from(porDia.keys()).sort(), porDia: porDia };
}

function armarResultados_(meses) {
  const hoy = hoyKey_(), nMeses = Math.max(1, Math.min(12, Number(meses) || 6));
  const y = Number(hoy.slice(0, 4)), m = Number(hoy.slice(5, 7)), d0 = new Date(Date.UTC(y, m - nMeses, 1));
  let desde = d0.toISOString().slice(0, 10);
  const arranque = avisosDesdeVencimiento_(); if (arranque && arranque > desde) desde = arranque;
  const margen = Math.max(1, Math.round(cfgNum_('CARTERA_DIAS_MIN', 2)));
  const out = { ok: true, hoy: hoy, desde: desde, margen: margen, filas: [], porVencer: 0 };
  const sh = spreadsheet_().getSheetByName(SHEETS.HIST_REP1);
  if (!sh || sh.getLastRow() < 2) return out;

  const fondeo = lineasFondeo_(), nombres = nombresCatalogo_(), cuotas = new Map();
  const n = Math.min(sh.getLastRow() - 1, RESULTADOS_MAX_FILAS), ini = sh.getLastRow() - n + 1;
  sh.getRange(ini, 1, n, HIST_REP1_HEADERS.length).getValues().forEach(r => {   // la última carga de cada cuota manda
    const l = normLinea_(r[3]), venc = fechaKeyDeHoja_(r[2]);
    if (!l || !venc || venc < desde || fondeo.has(l)) return;
    cuotas.set(l + '|' + venc, { linea: l, venc: venc, cliente: String(r[4] || ''), moneda: String(r[5] || 'MXN').trim().toUpperCase() || 'MXN', monto: round2_(num_(r[10])) });
  });
  const avisos = avisosEnviadosRecientes_(desde), fotos = fotosRep9_(addDays_(desde, -15)), pagos = new Map();
  leerSeguimiento_().forEach(x => { if (x.linea && x.tipo === 'PAGO' && x.estado !== 'ANULADA') { if (!pagos.has(x.linea)) pagos.set(x.linea, []); pagos.get(x.linea).push(x); } });

  cuotas.forEach((c, key) => {
    const pago = siguienteHabil_(c.venc);
    if (addDays_(pago, margen) > hoy) { out.porVencer++; return; }
    const a = avisos.get(key) || null;
    const f = { linea: c.linea, cliente: nombres.get(c.linea) || c.cliente, venc: c.venc, pago: pago, mes: pago.slice(0, 7), moneda: c.moneda, monto: c.monto,
      avisos: a ? (a.previo ? 1 : 0) + (a.vispera ? 1 : 0) : 0, pagoPendiente: !!(a && a.posvenc), resultado: 'SIN_DATO', dias: null };
    const anot = (pagos.get(c.linea) || []).filter(p => pagoCubreCuota_(p, c.venc)).sort((x, z) => x.fechaRef < z.fechaRef ? -1 : 1)[0];
    if (anot && anot.fechaRef) {
      f.dias = Math.max(0, diffDays_(pago, anot.fechaRef)); f.resultado = f.dias ? 'TARDE' : 'A_TIEMPO'; f.fuente = 'Seguimiento';
    } else {
      const lim = addDays_(pago, margen), despues = fotos.dias.filter(k => k >= lim);
      const antes = fotos.dias.filter(k => k < lim).some(k => fotos.porDia.get(k).has(c.linea));
      const v = k => { const t = fotos.porDia.get(k); return t.has(c.linea) ? t.get(c.linea) : antes ? 0 : null; };   // si estaba y ya no viene, liquidó
      if (despues.length && diffDays_(lim, despues[0]) <= 7 && v(despues[0]) !== null) {
        f.fuente = 'Rep9';
        if (v(despues[0]) <= 1) f.resultado = 'A_TIEMPO';
        else { const k = despues.find(x => v(x) <= 1); if (k) { f.resultado = 'TARDE'; f.dias = diffDays_(pago, k); } else { f.resultado = 'VENCIDO'; f.dias = diffDays_(pago, hoy); } }
      }
    }
    out.filas.push(f);
  });
  out.filas.sort((a, b) => a.pago < b.pago ? 1 : a.pago > b.pago ? -1 : (a.cliente < b.cliente ? -1 : 1));
  return out;
}

function getResultados(meses) { return envolver_(() => { requerir_('ver'); return armarResultados_(meses); }); }
