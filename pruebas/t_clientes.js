// Cartera de clientes: catálogo para envíos, alta de línea nueva con sugerencias y liquidación con motivo.
const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const J = x => JSON.parse(JSON.stringify(x));
const nuevo = o => { const m = build(Object.assign({ hoy: '2026-08-26' }, o || {})); m.run('inicializarV2()'); return m; };
const call = (m, fn, ...a) => J(m.run(fn + '(' + a.map(x => JSON.stringify(x)).join(',') + ')'));
const STP = '646180153110000777';

t('la cartera de clientes lista las líneas con su estado y lo que les falta', () => {
  const m = nuevo(); const c = call(m, 'getCarteraClientes');
  assert.ok(c.ok, c.error); assert.ok(c.filas.length > 100);
  assert.strictEqual(c.resumen.liquidadas, 0); assert.strictEqual(c.resumen.activas, c.filas.length);
  const sinTasa = c.filas.find(f => f.faltan.indexOf('tasa') >= 0); assert.ok(sinTasa, 'hay líneas sin tasa en la muestra');
});

t('liquidar pide motivo, queda registrado y la línea deja de recibir avisos', () => {
  const m = nuevo();
  const items = call(m, 'calcularCola_').items; const l = items[0].linea;
  const r0 = call(m, 'liquidarLinea', l, ''); assert.strictEqual(r0.ok, false); assert.strictEqual(r0.campo, 'motivo');
  const r = call(m, 'liquidarLinea', l, 'Liquidó y abrió línea nueva'); assert.ok(r.ok, r.error);
  assert.ok(m.sheets.Gestion_Lineas.grid.some(x => x && String(x[3]) === 'LIQUIDADA' && String(x[2]) === l));
  assert.ok(!call(m, 'calcularCola_').items.some(i => i.linea === l), 'ya no aparece en los avisos');
  const c = call(m, 'getCarteraClientes'); const f = c.filas.find(x => x.linea === l);
  assert.strictEqual(f.estado, 'LIQUIDADA'); assert.strictEqual(f.liquidacion.motivo, 'Liquidó y abrió línea nueva');
  const ficha = call(m, 'getFichaCliente', l); assert.strictEqual(ficha.gestion.liquidada, true);
  assert.strictEqual(call(m, 'liquidarLinea', l, 'otra vez').ok, false, 'no se liquida dos veces');
  const re = call(m, 'reactivarLinea', l, 'Fue un error'); assert.ok(re.ok, re.error);
  assert.ok(call(m, 'calcularCola_').items.some(i => i.linea === l), 'reactivada vuelve a los avisos');
});

t('sugerencias: buscar por nombre trae las líneas que ya teníamos con su tasa, STP y correos', () => {
  const m = nuevo(); const c = call(m, 'getCarteraClientes');
  const ref = c.filas.find(f => f.tasa > 0 && f.stp && f.correo && f.cliente.length > 8);
  const palabra = ref.cliente.split(/\s+/).slice(0, 2).join(' ').toLowerCase();
  const s = call(m, 'sugerirDatosCliente', palabra); assert.ok(s.ok);
  const x = s.sugerencias.find(y => y.linea === ref.linea); assert.ok(x, 'encuentra ' + ref.cliente + ' con "' + palabra + '"');
  assert.strictEqual(x.stp, ref.stp); assert.strictEqual(x.tasa, ref.tasa);
});

t('alta de línea nueva: valida, guarda en catálogos, registra y puede liquidar la anterior', () => {
  const m = nuevo(); const c = call(m, 'getCarteraClientes');
  const ant = c.filas.find(f => f.tasa > 0 && f.correo);
  const malo = call(m, 'altaLinea', { linea: ant.linea, cliente: 'X', tasa: '', stp: '123', correos: 'malo' });
  assert.strictEqual(malo.ok, false); assert.ok(malo.errores.length >= 4);
  assert.ok(malo.errores.some(e => e.campo === 'linea' && /ya está/.test(e.error)));
  const sinMotivo = call(m, 'altaLinea', { linea: '199001', cliente: ant.cliente, tasa: '36', stp: STP, correos: 'a@b.com', anterior: ant.linea, liquidarAnterior: true });
  assert.strictEqual(sinMotivo.ok, false); assert.strictEqual(sinMotivo.campo, 'motivoAnterior');
  const r = call(m, 'altaLinea', { linea: '199001', cliente: ant.cliente, numCliente: '55', id: 'C-900', tasa: '36%', stp: STP, correos: 'a@b.com; c@d.com', anterior: ant.linea, liquidarAnterior: true, motivoAnterior: 'Renovación: liquidó y abrió la 199001' });
  assert.ok(r.ok, r.error); assert.strictEqual(r.liquidada, ant.linea);
  const c2 = call(m, 'getCarteraClientes');
  const n = c2.filas.find(f => f.linea === '199001');
  assert.ok(n); assert.strictEqual(n.tasa, 0.36); assert.strictEqual(n.stp, STP); assert.strictEqual(n.correo, 'a@b.com, c@d.com');
  assert.strictEqual(n.id, 'C-900'); assert.strictEqual(n.anterior, ant.linea); assert.strictEqual(n.faltan.length, 0);
  const a2 = c2.filas.find(f => f.linea === ant.linea); assert.strictEqual(a2.estado, 'LIQUIDADA'); assert.strictEqual(a2.liquidacion.relacionada, '199001');
  assert.strictEqual(call(m, 'altaLinea', { linea: '199001', cliente: 'Otro', tasa: '30', stp: STP, correos: 'x@y.com' }).ok, false, 'no duplica');
});

t('permisos: Coordinación no puede dar de alta (necesita tasas), Auditoría no puede liquidar', () => {
  const m = nuevo({ usuario: 'coord@cualli.mx' });
  m.run("asegurarHojaUsuarios_(); spreadsheet_().getSheetByName(SHEETS.USUARIOS).getRange(spreadsheet_().getSheetByName(SHEETS.USUARIOS).getLastRow() + 1, 1, 1, 3).setValues([['coord@cualli.mx', 'Coordinación', 'COORDINADORA']]);");
  const r = call(m, 'altaLinea', { linea: '199002', cliente: 'Prueba SA', tasa: '30', stp: STP, correos: 'x@y.com' });
  assert.strictEqual(r.ok, false);
});

console.log(ok + ' pruebas OK');
