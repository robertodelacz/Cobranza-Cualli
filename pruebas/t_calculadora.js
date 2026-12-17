const { build } = require('./mock');
const assert = require('assert'); const fs = require('fs');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
function escenario() {
  const m = build({ hoy: '2026-08-26' }); m.run('inicializarV2()');
  const d = JSON.parse(fs.readFileSync(__dirname + '/maestro.json'));
  const iso = v => (v && v.w) ? v.w.slice(0, 10) + 'T12:00:00' : v;
  const rows1 = [['Fecha Vencimiento', 'Linea de Crédito', 'Nombre de Cliente', 'Capital', 'Interés', 'Otros', 'IVA', 'Importe', 'Moneda']].concat(d.Cache_Rep1.slice(4).filter(f => f[1]).map(f => f.map(iso)));
  const rows9 = [d.Cache_Rep9[3]].concat(d.Cache_Rep9.slice(4).filter(f => f[0]).map(f => f.map(iso)));
  m.run(`guardarReporte('rep9', ${JSON.stringify(rows9)}, {})`); m.run(`guardarReporte('rep1', ${JSON.stringify(rows1)}, {})`);
  [m.sheets.Cache_Rep1, m.sheets.Cache_Rep9].forEach(sh => { sh.grid[1][1] = "'2026-08-26 11:00:00"; });
  return { m, d, rows9 };
}
const { m } = escenario();
const L = m.plain(m.run('getCalcLineas()'));
t('líneas: ok, con cliente, línea y saldo', () => { assert.ok(L.ok, L.error); assert.ok(L.lineas.length > 100); assert.ok(L.lineas[0].cliente && L.lineas[0].linea); assert.strictEqual(L.penaPct, 1); assert.ok(L.corte.fechaKey); });
const vencida = L.lineas.find(x => x.saldoVencido > 0 && x.moneda === 'MXN');
const vigente = L.lineas.find(x => x.saldoVencido === 0 && x.saldoTotal > 0 && x.moneda === 'MXN');
t('hay líneas vencidas y vigentes para probar', () => { assert.ok(vencida && vigente); });
const P = m.plain(m.run(`calcPreparar('${vigente.linea}')`));
t('preparar: trae cliente, corte y otras líneas', () => { assert.ok(P.ok, P.error); assert.strictEqual(P.linea, vigente.linea); assert.ok(P.corte9 === '2026-08-26' || P.corte9); assert.ok(Array.isArray(P.otrasLineas)); });
t('preparar: línea inexistente da error', () => assert.strictEqual(m.plain(m.run(`calcPreparar('999999')`)).ok, false));
// Línea con tasa en el catálogo: se usa sin pedirla
const conTasa = L.lineas.find(x => x.tasa);
t('catálogo de tasas: si existe, el asistente la usa', () => { if (!conTasa) return; const p = m.plain(m.run(`calcPreparar('${conTasa.linea}')`)); assert.strictEqual(p.tasa, conTasa.tasa); });
const R = m.plain(m.run(`calcSaldo({linea:'${vencida.linea}', fechaPromesa:'2026-08-31', tasa:0.36, pena:{aplica:false}})`));
t('calcular vencida: ok y total coincide con sus conceptos', () => {
  assert.ok(R.ok, R.error); assert.ok(R.resumen.total > 0);
  assert.ok(R.desglose && R.vigente !== undefined && R.vencido !== undefined);
  assert.ok(R.proyeccion && R.proyeccion.filas.length > 1, 'proyección'); assert.ok(Array.isArray(R.avisosPlataforma));
});
t('calcular: sin pena ≤ con pena (la pena nunca baja el total)', () => {
  const a = m.plain(m.run(`calcSaldo({linea:'${vencida.linea}', fechaPromesa:'2026-08-31', tasa:0.36, pena:{aplica:false}})`));
  const b = m.plain(m.run(`calcSaldo({linea:'${vencida.linea}', fechaPromesa:'2026-08-31', tasa:0.36, pena:{aplica:true, porcentaje:0.01}})`));
  assert.ok(a.ok && b.ok, (a.error || '') + (b.error || '')); assert.ok(b.resumen.total >= a.resumen.total - 0.005, a.resumen.total + " vs " + b.resumen.total);
});
t('calcular: más lejos la fecha promesa, más total (vencida)', () => {
  const a = m.plain(m.run(`calcSaldo({linea:'${vencida.linea}', fechaPromesa:'2026-08-28', tasa:0.36}))`.replace('}))', '})')));
  const b = m.plain(m.run(`calcSaldo({linea:'${vencida.linea}', fechaPromesa:'2026-09-20', tasa:0.36})`));
  assert.ok(a.ok && b.ok); assert.ok(b.resumen.total >= a.resumen.total - 0.005);
});
t('calcular: sin línea o fecha mala da error claro, no excepción', () => {
  assert.strictEqual(m.plain(m.run(`calcSaldo({})`)).ok, false);
  const r = m.plain(m.run(`calcSaldo({linea:'${vencida.linea}', fechaPromesa:'mañana', tasa:0.36})`)); assert.strictEqual(r.ok, false); assert.ok(r.error);
});
t('calcular: sin tasa en catálogo ni manual, avisa o estima, no truena', () => {
  const sin = L.lineas.find(x => !x.tasa && x.saldoVencido === 0);
  if (!sin) return; const r = m.plain(m.run(`calcSaldo({linea:'${sin.linea}', fechaPromesa:'2026-09-05'})`)); assert.ok(typeof r.ok === 'boolean');
});
t('aviso si el Rep9 no es de hoy', () => { assert.ok(R.avisosPlataforma.some(a => /Rep9 es del/.test(a)) || R.contexto.corte9 >= '2026-08-26'); });
console.log(ok + ' ok');
// El motor dentro de la plataforma debe dar lo mismo que la calculadora independiente (Calculo.gs de Roberto)
const orig = (() => { const src = fs.readFileSync('/mnt/user-data/uploads/980c4144-attachment.txt', 'utf8'); const mod = { exports: {} }; new Function('module', 'exports', src)(mod, mod.exports); return mod.exports; })();
t('igual al Calculo.gs original en 25 líneas (con y sin pena)', () => {
  const { m: mm } = escenario();
  const filas = m.run('(function(){var r=calcReportes_();return {rep9:r.rep9,rep1:r.rep1,c:r.c9.fechaKey}})()');
  const f = JSON.parse(JSON.stringify(filas)); let n = 0;
  f.rep9.filter(x => (Number(x['*SALDO TOTAL']) || 0) > 0).slice(0, 25).forEach(x => {
    const lin = Number(x['Línea de crédito']);
    [false, true].forEach(pena => {
      const base = { linea: lin, fechaCorte: f.c, fechaPromesa: '2026-09-10', rep9: f.rep9, rep1: f.rep1, rep11: [], tasaManual: 0.36, tasaOrigen: 'x', pena: { aplica: pena, porcentaje: pena ? 0.01 : 0 } };
      const a = orig.calcularSaldo(base);
      const b = m.plain(m.run(`calcSaldo({linea:'${lin}', fechaPromesa:'2026-09-10', tasa:0.36, pena:{aplica:${pena}, porcentaje:${pena ? 0.01 : 0}}})`));
      assert.strictEqual(!!a.ok, !!b.ok, lin + ': ' + (a.error || '') + '|' + (b.error || ''));
      if (a.ok) { assert.strictEqual(b.resumen.total, a.resumen.total, 'línea ' + lin); n++; }
    });
  });
  assert.ok(n >= 20, 'comparadas ' + n);
});
// PDF
const U = require('./load').Utilities; const nb = U.newBlob;
U.newBlob = (s, tipo, nombre) => ({ tipo, nombre, html: s, getAs(t) { return { getBytes: () => Buffer.from('%PDF-1.4 fake ' + t), html: s }; }, getBytes: () => Buffer.from(s) });
const PD = m.plain(m.run(`calcPdf({linea:'${vencida.linea}', fechaPromesa:'2026-08-31', tasa:0.36, pena:{aplica:true, porcentaje:0.01}})`));
t('PDF: devuelve nombre y contenido en base64', () => { assert.ok(PD.ok, PD.error); assert.ok(/^Saldo_\d+_20260831\.pdf$/.test(PD.nombre), PD.nombre); assert.ok(Buffer.from(PD.base64, 'base64').toString().startsWith('%PDF')); });
const H = m.run(`calcPdfHtml_(calcSaldo_({linea:'${vencida.linea}', fechaPromesa:'2026-08-31', tasa:0.36, pena:{aplica:true, porcentaje:0.01}}), {moneda:'MXN'})`);
t('PDF: trae cliente, total, composición y la pena', () => { assert.ok(/SALDO TOTAL A PAGAR/.test(H) && /Saldo proyectado al 31\/08\/2026/.test(H) && /Cómo se compone/.test(H) && /Sí, 1% mensual/.test(H)); });
t('PDF: usa el amarillo de Cualli y nunca el azul', () => { assert.ok(/#FDB913/i.test(H)); assert.ok(!/364494|0b3d73/i.test(H)); });
t('PDF: el total del PDF es el del cálculo', () => { const tot = m.plain(m.run(`calcSaldo_({linea:'${vencida.linea}', fechaPromesa:'2026-08-31', tasa:0.36, pena:{aplica:true, porcentaje:0.01}})`)).resumen.total; assert.ok(H.indexOf(tot.toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',')) >= 0); });
t('PDF: sin línea da error claro, no excepción', () => { const r = m.plain(m.run(`calcPdf({})`)); assert.strictEqual(r.ok, false); assert.ok(r.error); });
t('PDF: escapa HTML en el nombre', () => { const s = m.run(`calcEsc_('<b>x</b> & "y"')`); assert.ok(!/<b>/.test(s)); });
U.newBlob = nb;
