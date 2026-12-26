// Líneas de fondeo: se reconocen por ID (C-) o marca manual; no reciben avisos ni cuentan en Datos faltantes,
// pero siguen en la hoja de trabajo, la ficha y la calculadora.
const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const J = x => JSON.parse(JSON.stringify(x));
const call = (m, fn, ...a) => J(m.run(fn + '(' + a.map(x => JSON.stringify(x)).join(',') + ')'));
const nuevo = () => {
  const m = build({ hoy: '2026-08-26' }); m.run('inicializarV2()');
  const items = call(m, 'calcularCola_').items;
  const lineas = [...new Set(items.map(i => i.linea))];
  const ids = {}; ids[lineas[0]] = 'C-07-036'; ids[lineas[1]] = 'c-06-002'; ids[lineas[2]] = 'A-123';
  m.run('leerIdsClientes_ = function () { return { ok: true, ids: ' + JSON.stringify(ids) + ' }; }');
  return { m, l: lineas };
};

t('apagado (por omisión): se listan para revisar pero siguen recibiendo avisos', () => {
  const { m, l } = nuevo();
  const c = call(m, 'getCarteraClientes'); assert.ok(c.ok, c.error);
  assert.strictEqual(c.fondeoActivo, false); assert.deepStrictEqual(c.prefijosFondeo, ['C-']);
  const f0 = c.filas.find(f => f.linea === l[0]), f1 = c.filas.find(f => f.linea === l[1]), f2 = c.filas.find(f => f.linea === l[2]);
  assert.strictEqual(f0.tipo, 'FONDEO'); assert.strictEqual(f0.tipoPor, 'ID');
  assert.strictEqual(f1.tipo, 'FONDEO', 'no distingue mayúsculas'); assert.strictEqual(f2.tipo, 'COBRANZA');
  assert.ok(c.resumen.fondeo >= 2);
  const items = call(m, 'calcularCola_').items;
  assert.ok(items.some(i => i.linea === l[0]) && !items.some(i => i.fondeo), 'sin activar no cambia nada');
});

t('activado: fuera de avisos y de datos faltantes; dentro de hoja de trabajo y ficha', () => {
  const { m, l } = nuevo();
  const antes = call(m, 'calcularCola_');
  const cuotasFondeo = antes.items.filter(i => i.linea === l[0] || i.linea === l[1]).length;
  assert.ok(cuotasFondeo > 0);
  assert.ok(call(m, 'setConfig', 'FONDEO_ACTIVO', 'TRUE').ok);
  const cola = call(m, 'calcularCola_');
  assert.ok(!cola.items.some(i => i.linea === l[0] || i.linea === l[1]), 'no aparecen en avisos');
  assert.ok(cola.items.some(i => i.linea === l[2]), 'la de otro ID sí');
  assert.strictEqual(cola.items.length, antes.items.length - cuotasFondeo);
  const hoja = call(m, 'getHojaTrabajo'); assert.ok(hoja.ok, hoja.error);
  const fh = hoja.filas.filter(x => x.linea === l[0]);
  assert.ok(fh.length > 0, 'siguen en la hoja de trabajo'); assert.ok(fh.every(x => x.estado === 'FONDEO' && !x.accion));
  assert.ok(fh[0].total > 0, 'con su cálculo');
  const ficha = call(m, 'getFichaCliente', l[0]); assert.ok(ficha.ok, ficha.error);
  assert.strictEqual(ficha.gestion.fondeo, true); assert.strictEqual(ficha.gestion.fondeoActivo, true);
  const sinCorreo = call(m, 'getCatalogos').auditoria.sinCorreo[0].linea;   // se apaga después: debe salir de faltantes
  assert.ok(call(m, 'marcarTipoLinea', sinCorreo, 'FONDEO', '').ok);
  const lin = a => JSON.stringify([a.sinCorreo, a.sinStp, a.correoInvalido].map(x => x.map(y => y.linea)));
  const cat = call(m, 'getCatalogos'); assert.ok(cat.ok, cat.error);
  assert.ok(lin(cat.auditoria).indexOf('"' + l[0] + '"') < 0 && lin(cat.auditoria).indexOf('"' + l[1] + '"') < 0, 'no se pide correo ni STP');
  assert.ok(lin(cat.auditoria).indexOf('"' + sinCorreo + '"') < 0, 'la que no tenía correo ya no aparece');
  assert.ok(cat.auditoria.fondeo >= 2);
  const c = call(m, 'getCarteraClientes'); const f0 = c.filas.find(f => f.linea === l[0]);
  assert.ok(f0.faltan.every(k => k === 'tasa'));
  assert.strictEqual(c.resumen.activas + c.resumen.fondeo + c.resumen.liquidadas, c.resumen.total);
});

t('marca manual: Cobranza gana sobre el ID y Fondeo aplica a cualquier línea', () => {
  const { m, l } = nuevo();
  call(m, 'setConfig', 'FONDEO_ACTIVO', 'TRUE');
  assert.strictEqual(call(m, 'marcarTipoLinea', l[0], 'otro').ok, false);
  assert.ok(call(m, 'marcarTipoLinea', l[0], 'COBRANZA', '').ok);
  assert.ok(call(m, 'marcarTipoLinea', l[3], 'FONDEO', '').ok);
  const cola = call(m, 'calcularCola_');
  assert.ok(cola.items.some(i => i.linea === l[0]), 'vuelve a avisarse');
  assert.ok(!cola.items.some(i => i.linea === l[3]), 'la marcada a mano sale');
  const c = call(m, 'getCarteraClientes');
  assert.strictEqual(c.filas.find(f => f.linea === l[3]).tipoPor, 'MANUAL');
  const g = call(m, 'getFichaCliente', l[0]).gestion;
  assert.strictEqual(g.fondeo, false); assert.strictEqual(g.porId, true);
  assert.ok(g.movimientos.some(x => x.mov === 'COBRANZA'));
});

t('sin prefijo configurado solo cuentan las marcadas a mano; Auditoría no puede marcar', () => {
  const { m, l } = nuevo();
  call(m, 'setConfig', 'FONDEO_ACTIVO', 'TRUE'); call(m, 'setConfig', 'FONDEO_PREFIJOS_ID', '');
  assert.ok(call(m, 'calcularCola_').items.some(i => i.linea === l[0]));
  const a = build({ hoy: '2026-08-26', usuario: 'audit@cualli.mx' }); a.run('inicializarV2()');
  const r = call(a, 'marcarTipoLinea', l[0], 'FONDEO', ''); assert.strictEqual(r.ok, false);
});

console.log(ok + ' pruebas ok');
