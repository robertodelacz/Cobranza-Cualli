// "Ya atendidos" conserva los avisos enviados cuya cuota ya salió del Rep1 cargado (se rearman desde la bitácora de envíos).
const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const m = build({ hoy: '2026-12-17' });
m.run('inicializarV2()');
const fila = (ts, venc, tipo, linea, cli, total, mon) => [new Date(ts), new Date(venc + 'T12:00:00'), tipo, linea, cli, 'a@b.com', total, 'ENVIADO', '', 'x@cualli.mx', '', '', mon || 'MXN'];
m.run('agregarBitacora_(' + JSON.stringify([
  fila('2026-12-09T15:00:00', '2026-12-14', 'PREVENTIVO', '700001', 'CLIENTE UNO', 1000),
  fila('2026-12-13T15:00:00', '2026-12-14', 'VISPERA', '700001', 'CLIENTE UNO', 1000),
  fila('2026-12-10T15:00:00', '2026-12-15', 'PREVENTIVO', '700002', 'CLIENTE DOS', 2000, 'USD'),
  fila('2026-12-04T15:00:00', '2026-12-09', 'PREVENTIVO', '700003', 'CLIENTE TRES', 3000)
]).replace(/"(\d{4}-\d{2}-\d{2}T[\d:.]+Z?)"/g, 'new Date("$1")') + ')');
const c = m.plain(m.run('calcularCola_()'));
t('la cola trae historicos', () => assert.ok(Array.isArray(c.historicos), JSON.stringify(Object.keys(c))));
const h = (c.historicos || []);
t('los avisos enviados de cuotas que ya no están en el Rep1 aparecen como VENCIDA, del más reciente al más antiguo', () => {
  const mios = h.filter(x => /^7000/.test(x.linea));
  assert.deepStrictEqual(mios.map(x => x.linea), ['700002', '700001', '700003']);
  assert.ok(mios.every(x => x.estado === 'VENCIDA' && x.historico));
});
t('llevan fecha de pago, total, moneda y cuándo salió cada aviso', () => {
  const u = h.find(x => x.linea === '700001'), d = h.find(x => x.linea === '700002');
  assert.strictEqual(u.fechaPago, '2026-12-14'); assert.strictEqual(u.total, 1000);
  assert.strictEqual(u.calendario.a1.fecha, '2026-12-09'); assert.strictEqual(u.calendario.a2.fecha, '2026-12-13');
  assert.strictEqual(d.moneda, 'USD'); assert.strictEqual(d.calendario.a2, null);
});
t('no se duplican las cuotas que siguen en la cola', () => {
  const claves = new Set(c.items.map(i => i.key));
  assert.ok(h.every(x => !claves.has(x.key)));
});
console.log(ok + ' ok');
