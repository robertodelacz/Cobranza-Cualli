// Vincular con el Maestro: lee correo, STP y tasa del archivo de IDs (por encabezado) para precargar Datos faltantes.
const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const J = x => JSON.parse(JSON.stringify(x));
const call = (m, fn, ...a) => J(m.run(fn + '(' + a.map(x => JSON.stringify(x)).join(',') + ')'));
const maestro = (m, filas) => { m.ctx.__filas = filas; m.run(`SpreadsheetApp.openById = () => ({ getSheets: () => [{ getSheetId: () => 1105318301, getDataRange: () => ({ getValues: () => __filas }) }] });`); };
const H = ['Actualización', 'Numero de Cliente', 'No. de Contrato', 'Estatus', 'Cliente', 'ID', 'Tasa ', 'Correo', 'Cuenta Clabe STP Pago Cliente'];

t('encuentra la línea y limpia correo (varios en renglones), STP y tasa', () => {
  const m = build({ hoy: '2026-08-26' }); m.run('inicializarV2()');
  maestro(m, [H, ['', 1, 101434, 'Activo', 'GRUPO ROMA', 'C-1', 0.25, 'rmac@gruporoma.com.mx\njrmo@gruporoma.com.mx', '646180153110006523'], ['', 2, '101435.0', 'Activo', 'X', 'C-2', 0.279, '', '6461 8015 3110 0079 88']]);
  const r = call(m, 'vincularMaestro', ['101434', '101435', '999999']); assert.ok(r.ok, r.error);
  assert.deepStrictEqual(r.datos['101434'], { correo: 'rmac@gruporoma.com.mx, jrmo@gruporoma.com.mx', stp: '646180153110006523', tasa: 25, cliente: 'GRUPO ROMA', estatus: 'Activo' });
  assert.strictEqual(r.datos['101435'].tasa, 27.9); assert.strictEqual(r.datos['101435'].stp, '646180153110007988'); assert.strictEqual(r.datos['101435'].correo, '');
  assert.strictEqual(r.datos['999999'], null);
});
t('si el archivo no abre, lo dice', () => {
  const m = build({ hoy: '2026-08-26' }); m.run('inicializarV2()');
  m.run('SpreadsheetApp.openById = () => { throw new Error("sin acceso") }');
  const r = call(m, 'vincularMaestro', ['101434']); assert.strictEqual(r.ok, false); assert.ok(/sin acceso/.test(r.error));
});
console.log(ok + ' pruebas pasaron');
