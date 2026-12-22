// Descargar el catálogo para depurar y volver a subirlo reemplazando todo (sin duplicados).
const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const J = x => JSON.parse(JSON.stringify(x));
const nuevo = () => { const m = build({ hoy: '2026-08-26' }); m.run('inicializarV2()'); return m; };
const call = (m, fn, ...a) => J(m.run(fn + '(' + a.map(x => JSON.stringify(x)).join(',') + ')'));
const H = ['No. de línea', 'Núm. de cliente', 'Nombre del cliente', 'Tasa', 'Clabe STP', 'Correo o correos', 'Estado de la línea'];
const STP = '646180153110000777';
const lineasEn = (m, hoja, col) => m.sheets[hoja].grid.slice(2).map(r => r && r[col]).filter(x => x !== undefined && x !== null && x !== '').map(String);

t('la descarga marca las líneas repetidas en el catálogo', () => {
  const m = nuevo();
  const l = String(m.sheets.Tasas.grid[2][0]);
  m.sheets.Tasas.grid.push([Number(l), 'X', 0.5]);
  const d = call(m, 'getCatalogoDepuracion'); assert.ok(d.ok, d.error);
  const f = d.filas.find(x => x.linea === l);
  assert.strictEqual(f.repetidaTasas, 2); assert.ok(/Repetida 2 veces en Tasas/.test(f.observaciones) && /distintas/.test(f.observaciones), f.observaciones);
  assert.ok(d.repetidas >= 1);
});

t('reemplazar todo: el catálogo queda igual al archivo, sin repetidas, con respaldo y estados', () => {
  const m = nuevo();
  const l0 = String(m.sheets.Tasas.grid[2][0]);
  m.sheets.Tasas.grid.push([Number(l0), 'X', 0.5]);           // repetida
  const c = call(m, 'getCarteraClientes').filas;
  const usa = c.slice(0, 3);
  const rows = [H].concat(usa.map((f, i) => [f.linea, '', f.cliente, '30%', STP, 'a' + i + '@x.mx', i === 2 ? 'Liquidada' : 'Activa']), [['199900', '77', 'NUEVO SA', '0.25', STP, 'n@x.mx', 'Activa']]);
  const v = call(m, 'validarImportacion', rows, 'reemplazar'); assert.ok(v.ok, v.error);
  assert.strictEqual(v.modo, 'reemplazar'); assert.ok(v.totalEliminadas > 100, 'avisa cuántas se quitan: ' + v.totalEliminadas); assert.ok(v.resumen.nuevas >= 1);
  const r = call(m, 'aplicarImportacion', rows, 'reemplazar'); assert.ok(r.ok, r.error);
  assert.ok(/^Respaldo_Catalogo_/.test(r.respaldo) && m.sheets[r.respaldo].grid.length > 100, 'hay respaldo');
  const lt = lineasEn(m, 'Tasas', 0), lc = lineasEn(m, 'Correos', 1);
  assert.strictEqual(lt.length, 4); assert.strictEqual(new Set(lt).size, 4); assert.strictEqual(lc.length, 4);
  assert.deepStrictEqual(new Set(lc), new Set(usa.map(f => f.linea).concat(['199900'])));
  const c2 = call(m, 'getCarteraClientes');
  assert.strictEqual(c2.filas.find(f => f.linea === usa[2].linea).estado, 'LIQUIDADA');
  assert.strictEqual(c2.filas.find(f => f.linea === '199900').tasa, 0.25);
  assert.strictEqual(c2.filas.find(f => f.linea === '199900').numCliente, '77');
});

t('reemplazar todo no guarda nada si una fila trae error ni si falta una columna', () => {
  const m = nuevo(); const antes = lineasEn(m, 'Tasas', 0).length;
  const r = call(m, 'aplicarImportacion', [H, ['101199', '', 'X', '30', '123', 'a@x.mx', 'Activa']], 'reemplazar');
  assert.strictEqual(r.ok, false); assert.strictEqual(lineasEn(m, 'Tasas', 0).length, antes);
  const r2 = call(m, 'validarImportacion', [['No. de línea', 'Tasa'], ['101199', '30']], 'reemplazar');
  assert.strictEqual(r2.ok, false); assert.ok(/Clabe STP/.test(r2.error));
});

t('modo actualizar sigue igual y también aplica el estado', () => {
  const m = nuevo(); const l = call(m, 'getCarteraClientes').filas[0].linea; const antes = lineasEn(m, 'Tasas', 0).length;
  const r = call(m, 'aplicarImportacion', [['No. de línea', 'Tasa', 'Estado de la línea'], [l, '', 'Liquidada']]);
  assert.ok(r.ok, r.error); assert.strictEqual(lineasEn(m, 'Tasas', 0).length, antes);
  assert.strictEqual(call(m, 'getCarteraClientes').filas.find(f => f.linea === l).estado, 'LIQUIDADA');
});
console.log(ok + ' pruebas OK');
