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

// ── Mismos importes que la calculadora independiente de Roberto (Calculo_referencia.js es su Calculo.gs, sin cambios) ──
const REF = require('./Calculo_referencia.js');
const { rows9, d } = escenario();
const aObj = (enc, filas) => filas.map(f => { const o = {}; enc.forEach((h, i) => { if (h && !(h in o)) o[h] = f[i] === undefined ? null : f[i]; }); return o; });
const rep9 = aObj(rows9[0], rows9.slice(1)), num = v => Number(String(v).replace(/[^\d.-]/g, '')) || 0;
const FC = '2026-08-26', masDias = n => new Date(Date.UTC(2026, 7, 26) + n * 864e5).toISOString().slice(0, 10);
// Rep1 y Rep11 inventados con la forma del SAP: el Rep1 sin columna de línea (solo contrato y nombre) y el Rep11 con capital por contrato.
const rep1 = [], rep11 = [];
rep9.forEach((f, i) => {
  const L = num(f['Línea de crédito']), cv = num(f['Cap. Vigente']);
  [0, 1].forEach(k => {
    const c = 400000000 + i * 10 + k;
    rep1.push({ 'No. Contrato': c, 'Nombre de Cliente': f['Nombre Cliente'], 'Fecha Vencimiento': masDias([-3, 0, 4, 9, 40][(i + k) % 5]), 'Capital': Math.round(cv / 10) + k, 'Interés': 1000 + i, 'IVA': i % 3 ? 0 : 160, 'Otros': 0 });
    if ((i + k) % 4) rep11.push({ 'NUM. CONTRATO': c, 'Proy. Financiero': L, 'CAP. VIGENTE': Math.round(cv / 2), 'DIAS VENCIDO': i % 3 ? (i * 7) % 60 : 0 });
  });
});
const lin = x => num(x['Línea de crédito']);
// Igual que la pantalla: solo viajan los renglones del cliente.
const recorte = f => { const id = String(f['Num. Cliente_ID']), r9 = rep9.filter(x => x === f || String(x['Num. Cliente_ID']) === id), ls = new Set(r9.map(lin)), r1 = rep1.filter(x => x['Nombre de Cliente'] === f['Nombre Cliente']), cs = new Set(r1.map(x => x['No. Contrato']));
  return { fechaCorte: FC, rep9: r9, rep1: r1, rep11: rep11.filter(x => ls.has(x['Proy. Financiero']) || cs.has(x['NUM. CONTRATO'])), hayRep1: true, hayRep11: true, rep1Hasta: masDias(40) }; };
const claves = ['resumen', 'conceptos', 'vigente', 'vencido', 'vencidoDetalle', 'desglose', 'cierre', 'traslado', 'advertencias', 'rep1Incluidos', 'rep1Excluidos', 'proyeccion'];
const PARTE = process.env.PARTE ? Number(process.env.PARTE) : null, MIN = PARTE === null ? 400 : 100;   // PARTE=0..3 corre una cuarta parte, para lanzarlas a la vez
const comparar = (pena, inh) => { let n = 0;
  rep9.filter((f, i) => PARTE === null || i % 4 === PARTE).forEach(f => [1, 10, 35].forEach(k => {
    const base = { linea: lin(f), fechaPromesa: masDias(k) }, pr = Object.assign({}, base, { fechaCorte: FC, rep9, rep1, rep11, tasaManual: 0.36, tasaOrigen: 'Captura manual', pena: Object.assign({}, pena, { diasInhabiles: inh }) });
    const suyo = REF.calcularSaldo(pr); if (suyo.ok) suyo.proyeccion = REF.proyectarPagoTardio(pr);
    const mio = m.plain(m.run('calcSaldo(' + JSON.stringify(Object.assign({}, base, { tasa: 0.36, tasaOrigen: 'Captura manual', pena, reportes: recorte(f) })) + ')'));
    assert.strictEqual(mio.ok, suyo.ok, base.linea + ' ' + mio.error + ' / ' + suyo.error);
    if (suyo.ok) { claves.forEach(c => assert.deepStrictEqual(mio[c], JSON.parse(JSON.stringify(suyo[c])), base.linea + ' +' + k + ' ' + c)); n++; }
  }));
  return n; };
t('igual que su calculadora, todas las líneas del Rep9: sin pena', () => { const n = comparar({ aplica: false }, []); assert.ok(n > MIN, String(n)); console.log('   ' + n + ' cálculos idénticos'); });
t('igual que su calculadora: con pena en días naturales', () => { const n = comparar({ aplica: true, porcentaje: 0.01, modoDias: 'naturales' }, []); assert.ok(n > MIN); console.log('   ' + n + ' cálculos idénticos'); });
t('igual que su calculadora: con pena en días hábiles y los mismos inhábiles', () => {
  const cal = m.plain(m.run("calcInhabiles_('2026-06-01','2027-03-31')")); assert.deepStrictEqual(cal.slice(0, 2), ['2026-09-16', '2026-11-02']);
  const n = comparar({ aplica: true, porcentaje: 0.01, modoDias: 'habiles', comisionCubiertaHasta: '2026-08-20' }, cal); assert.ok(n > MIN); console.log('   ' + n + ' cálculos idénticos'); });
t('días vencidos a mano: lo mismo que su calculadora con un Rep11 que dijera esos días', () => {
  let n = 0; const CL = ['resumen', 'conceptos', 'vigente', 'vencido', 'vencidoDetalle', 'proyeccion'], plano = x => JSON.parse(JSON.stringify(x));
  rep9.filter((f, i) => i % 8 === (PARTE || 0)).forEach(f => [0, 12, 45].forEach(d => ['habiles', 'naturales'].forEach(modo => [true, false].forEach(con => {
    const L = lin(f), rc = recorte(f), pena = { aplica: true, porcentaje: 0.01, modoDias: modo }, suyas = rep11.filter(x => x['Proy. Financiero'] === L), hay = suyas.some(x => x['DIAS VENCIDO'] > 0);
    if (!con) { rc.rep11 = rc.rep11.filter(x => x['Proy. Financiero'] !== L); }
    const mios = rc.rep11.map(x => x['Proy. Financiero'] === L && (!hay || x['DIAS VENCIDO'] > 0) ? Object.assign({}, x, { 'DIAS VENCIDO': d }) : x);
    if (!mios.some(x => x['Proy. Financiero'] === L) && d) mios.push({ 'Proy. Financiero': L, 'DIAS VENCIDO': d });
    const inh = m.plain(m.run("calcInhabiles_('2026-06-01','2027-03-31')"));
    const pr = { linea: L, fechaPromesa: masDias(10), fechaCorte: FC, rep9: rc.rep9, rep1: rc.rep1, rep11: mios, tasaManual: 0.36, tasaOrigen: 'Captura manual', pena: Object.assign({}, pena, { diasInhabiles: modo === 'habiles' ? inh : [] }) };
    const suyo = REF.calcularSaldo(pr), mio = m.plain(m.run('calcSaldo(' + JSON.stringify({ linea: L, fechaPromesa: masDias(10), tasa: 0.36, tasaOrigen: 'Captura manual', pena: Object.assign({}, pena, { diasVencidos: d }), reportes: rc }) + ')'));
    assert.strictEqual(mio.ok, suyo.ok); if (!suyo.ok) return; suyo.proyeccion = REF.proyectarPagoTardio(pr);
    CL.forEach(c => assert.deepStrictEqual(mio[c], plano(suyo[c]), [L, d, modo, con, c].join(' ')));
    assert.ok(mio.avisosPlataforma.some(x => x.indexOf('Días vencidos escritos a mano: ' + d + ' al 26/08/2026') === 0)); n++;
  })))); assert.ok(n > 50, String(n)); console.log('   ' + n + ' cálculos idénticos');
});
t('días vencidos a mano: vacío usa el Rep11, sin pena no cuentan, y no acepta valores raros', () => {
  const f = rep9.find(x => rep11.some(y => y['Proy. Financiero'] === lin(x) && y['DIAS VENCIDO'] > 0)), q = pena => m.plain(m.run('calcSaldo(' + JSON.stringify({ linea: lin(f), fechaPromesa: masDias(10), tasa: 0.36, pena, reportes: recorte(f) }) + ')')), P = x => Object.assign({ aplica: true, porcentaje: 0.01 }, x);
  assert.deepStrictEqual(q(P({ diasVencidos: null })).resumen, q(P({})).resumen); assert.deepStrictEqual(q({ aplica: false, diasVencidos: 90 }).resumen, q({ aplica: false }).resumen);
  assert.ok(q(P({ diasVencidos: 200 })).resumen.total > q(P({ diasVencidos: 100 })).resumen.total);
  [-1, 1.5, 'x', 9999].forEach(d => assert.ok(/número entero/.test(q(P({ diasVencidos: d })).error), String(d)));
});
t('misma tasa sugerida que su calculadora', () => { let con = 0; rep9.forEach(f => { const e = JSON.parse(JSON.stringify(REF.estimarTasa({ linea: lin(f), fechaCorte: FC, rep9, rep1, rep11 }))), p = m.plain(m.run('calcPreparar(' + JSON.stringify({ linea: lin(f), reportes: recorte(f) }) + ')')); assert.ok(p.ok, p.error); assert.strictEqual(p.tasaSugerida ? p.tasaSugerida.tasa : null, e.ok ? e.tasa : null); if (e.ok) con++; }); console.log('   ' + con + ' con tasa estimada'); });
t('subir reportes no toca nada de la plataforma', () => {
  const foto = () => JSON.stringify(['Cache_Rep1', 'Cache_Rep9', 'Config', 'Tasas', 'Bitacora_Envios'].map(k => m.sheets[k] && m.sheets[k].grid)); const a = foto(), f = rep9[3], x = JSON.stringify({ linea: lin(f), fechaPromesa: masDias(5), tasa: 0.36, reportes: recorte(f) });
  assert.ok(m.run('calcSaldo(' + x + ')').ok); m.run('calcPreparar(' + x + ')'); assert.strictEqual(foto(), a); assert.strictEqual(m.mails.length, 0);
});
t('reportes subidos sin Rep9 o sin fecha: error claro', () => {
  assert.ok(/Rep9 que subiste/.test(m.run("calcSaldo({linea:'101199', fechaPromesa:'2026-09-01', tasa:0.36, reportes:{fechaCorte:'2026-08-26'}})").error));
  assert.ok(/fecha en que se bajaron/.test(m.run("calcSaldo({linea:'101199', fechaPromesa:'2026-09-01', tasa:0.36, reportes:{rep9:[{}]}})").error));
});
t('Maestro: tipo de crédito, contrato y pena; texto en la columna de pena cuenta como 0', () => {
  m.run(`SpreadsheetApp = { openById: () => ({ getSheets: () => [{ getSheetId: () => 1105318301, getLastColumn: () => 6, getLastRow: () => 4, getRange: (r, c, n, k) => ({ getValues: () => [
    ['Cliente', 'No. de Contrato', 'Tipo de Crédito', 'Tipo de Contrato', 'Pena por pago tardio', 'Tipo de Crédito'], ['UNO', 101199, '', 'Cuenta  Corriente', 0.01, 'Simple'], ['DOS', 101200, 'Revolvente', 'Cuenta corriente', 'Adelanto', ''], ['TRES', 101201, 'Simple', 'Simple', '1%', '']].slice(r - 1, r - 1 + n).map(f => f.slice(c - 1, c - 1 + k)) }) }] }) }`);
  const q = l => m.plain(m.run('calcMaestroLinea_(' + l + ')'));
  assert.deepStrictEqual(q(101199), { ok: true, encontrado: true, tipoCredito: 'Simple', tipoContrato: 'Cuenta Corriente', esCuentaCorriente: true, discrepancia: true, pena: 0.01 });
  assert.strictEqual(q(101200).pena, 0); assert.strictEqual(q(101200).discrepancia, false); assert.strictEqual(q(101201).esCuentaCorriente, false); assert.strictEqual(q(101201).pena, 0.01); assert.strictEqual(q(5).encontrado, false);
});
t('PDF: trae el saldo vencido por concepto y el total', () => { const f = rep9.find(x => num(x['Cap. Vencido']) > 0), h = m.run('(function(p){ const r = calcSaldo_(p); return calcPdfHtml_(r, { moneda: r.contexto.moneda }); })(' + JSON.stringify({ linea: lin(f), fechaPromesa: masDias(5), tasa: 0.36, reportes: recorte(f) }) + ')'); assert.ok(/Saldo vencido al 31\/08\/2026/.test(h) && /Capital vencido/.test(h) && /SALDO TOTAL A PAGAR/.test(h) && !/undefined|NaN/.test(h)); });
