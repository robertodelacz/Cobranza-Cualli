// Restaurar una carga anterior del Rep1: se descarta un archivo equivocado y vuelve el de antes.
const { build } = require('./mock');
const assert = require('assert'); const fs = require('fs');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const J = x => JSON.parse(JSON.stringify(x));
const call = (m, fn, ...a) => J(m.run(fn + '(' + a.map(x => JSON.stringify(x)).join(',') + ')'));
const m = build({ hoy: '2026-08-26' }); m.run('inicializarV2()');
const d = JSON.parse(fs.readFileSync(__dirname + '/maestro.json'));
const iso = v => (v && v.w) ? v.w.slice(0, 10) + 'T12:00:00' : v;
const H = ['Fecha Vencimiento', 'Linea de Crédito', 'Nombre de Cliente', 'Capital', 'Interés', 'Otros', 'IVA', 'Importe', 'Moneda'];
const buenas = d.Cache_Rep1.slice(4).filter(f => f[1]).map(f => f.map(iso));
const rows9 = [d.Cache_Rep9[3]].concat(d.Cache_Rep9.slice(4).filter(f => f[0]).map(f => f.map(iso)));
m.run(`guardarReporte('rep9', ${JSON.stringify(rows9)}, {})`);
const g1 = call(m, 'guardarReporte', 'rep1', [H].concat(buenas), { archivo: 'Rep1 bueno.xlsx' }); assert.ok(g1.ok, g1.error);
m.run('var __f = () => leerCache_(spreadsheet_().getSheetByName(SHEETS.CACHE_REP1), 9).map(r => [fechaKeyDeHoja_(r[0]), normLinea_(r[1]), Math.round(num_(r[7]) * 100)].join("|")).sort().join(";")');
const antes = m.run('__f()');
// archivo equivocado: cada cuota partida en dos filas
const malas = []; buenas.forEach(f => { const a = f.slice(), b = f.slice(); a[7] = b[7] = (Number(f[7]) || 0) / 2; malas.push(a, b); });
const g2 = call(m, 'guardarReporte', 'rep1', [H].concat(malas), { archivo: 'Rep1 por contrato.xlsx' }); assert.ok(g2.ok, g2.error);

t('la carga mala cambia el Rep1 vigente', () => assert.notStrictEqual(m.run('__f()'), antes));
t('getCortes marca cuál está en uso', () => { const c = call(m, 'getCortes'); assert.strictEqual(c.actualRep1, g2.corteId); });
t('restaurar la carga anterior deja el Rep1 igual que antes', () => {
  const r = call(m, 'restaurarCargaRep1', g1.corteId); assert.ok(r.ok, r.error);
  assert.strictEqual(m.run('__f()'), antes);
  const c = call(m, 'getCortes'); assert.strictEqual(c.actualRep1, r.corteId); assert.ok(/Restaurada: Rep1 bueno\.xlsx/.test(c.cortes[0].archivo), c.cortes[0].archivo);
});
t('una carga que no existe da un mensaje claro', () => { const r = call(m, 'restaurarCargaRep1', 'R1-NOEXISTE'); assert.strictEqual(r.ok, false); assert.ok(/No encontré/.test(r.error)); });
console.log(ok + ' pruebas pasaron');
