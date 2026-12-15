const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.message); process.exitCode = 1; } };

// "Descartar envío": el aviso sale de la cola con su motivo, no se envía ni cuenta como pendiente, y se puede restaurar.
const m = build({ hoy: '2026-08-26' });
const cola0 = m.plain(m.run('calcularCola_()'));
const pend = cola0.items.filter(i => i.accion);
t('hay avisos pendientes para probar', () => assert.ok(pend.length >= 3, 'hay ' + pend.length));
const [a, b, c] = pend;

t('motivo obligatorio y "otro" pide detalle', () => {
  const r1 = m.plain(m.run('descartarAvisos(' + JSON.stringify([a.key]) + ', "", "")'));
  assert.strictEqual(r1.ok, false);
  const r2 = m.plain(m.run('descartarAvisos(' + JSON.stringify([a.key]) + ', "OTRO", "corto")'));
  assert.strictEqual(r2.ok, false); assert.ok(/detalle/.test(r2.error));
  const r3 = m.plain(m.run('descartarAvisos([], "PAGADO", "")')); assert.strictEqual(r3.ok, false);
  assert.strictEqual(m.plain(m.run('leerDescartes_()')).length, 0, 'no se escribió nada');
});

t('descartar uno: queda registrado con quién, cuándo, motivo, cliente y total', () => {
  const r = m.plain(m.run('descartarAvisos(' + JSON.stringify([a.key]) + ', "ACUERDO", "Convenio firmado el lunes", "2026-08-28")'));
  assert.strictEqual(r.ok, true, r.error); assert.strictEqual(r.descartados, 1);
  const l = m.plain(m.run('leerDescartes_()'));
  assert.strictEqual(l.length, 1);
  const d = l[0];
  assert.strictEqual(d.linea, a.linea); assert.strictEqual(d.vencimiento, a.fechaNominal); assert.strictEqual(d.aviso, a.accion);
  assert.strictEqual(d.motivo, 'ACUERDO'); assert.strictEqual(d.detalle, 'Convenio firmado el lunes'); assert.strictEqual(d.estado, 'ACTIVO');
  assert.ok(d.usuario && d.fecha); assert.ok(Math.abs(d.total - a.total) < 0.01); assert.strictEqual(d.cliente, a.cliente);
});

t('el motor lo saca de la cola: estado DESCARTADA, sin acción, no cuenta como por enviar', () => {
  const cola = m.plain(m.run('calcularCola_()'));
  const i = cola.items.find(x => x.key === a.key);
  assert.strictEqual(i.estado, 'DESCARTADA'); assert.strictEqual(i.accion, null); assert.strictEqual(i.accionDescartada, a.accion);
  assert.strictEqual(i.descarte.motivo, 'ACUERDO');
  assert.strictEqual(cola.stats.porEnviar, cola0.stats.porEnviar - 1);
  assert.strictEqual(cola.stats.descartadas, 1);
  assert.strictEqual(cola.items.filter(x => x.accion).length, pend.length - 1);
});

t('no se puede enviar un aviso descartado (ni a mano)', () => {
  const r = m.plain(m.run('ejecutarEnvios_(' + JSON.stringify([a.key]) + ', {})'));
  const txt = JSON.stringify(r);
  assert.ok(!/"enviados":[1-9]/.test(txt), txt.slice(0, 300));
  assert.ok(/no le toca aviso|omitid/i.test(txt), txt.slice(0, 300));
});

t('descartar otro igual dos veces no duplica; uno que no toca se omite', () => {
  const r = m.plain(m.run('descartarAvisos(' + JSON.stringify([a.key, b.key, 'X|2000-01-01']) + ', "PAGADO", "", "2026-08-25")'));
  assert.strictEqual(r.ok, true); assert.strictEqual(r.descartados, 1); assert.strictEqual(r.omitidos.length, 2);
  assert.strictEqual(m.plain(m.run('leerDescartes_()')).length, 2);
});

t('restaurar: vuelve a la cola y queda el rastro de quién lo restauró', () => {
  const l = m.plain(m.run('leerDescartes_()')).find(x => x.linea === a.linea);
  const r = m.plain(m.run('restaurarDescarte(' + JSON.stringify(l.id) + ')'));
  assert.strictEqual(r.ok, true, r.error);
  const cola = m.plain(m.run('calcularCola_()'));
  assert.strictEqual(cola.items.find(x => x.key === a.key).accion, a.accion);
  assert.strictEqual(cola.items.find(x => x.key === b.key).estado, 'DESCARTADA');
  const l2 = m.plain(m.run('leerDescartes_()')).find(x => x.id === l.id);
  assert.strictEqual(l2.estado, 'RESTAURADO'); assert.ok(l2.restauro && l2.fechaRestauro);
  assert.strictEqual(m.plain(m.run('restaurarDescarte(' + JSON.stringify(l.id) + ')')).ok, false, 'no se restaura dos veces');
});

t('descartar uno ya restaurado es posible otra vez (nuevo registro)', () => {
  const r = m.plain(m.run('descartarAvisos(' + JSON.stringify([a.key]) + ', "OTRO", "El cliente pidió que no le escribamos")'));
  assert.strictEqual(r.ok, true); assert.strictEqual(m.plain(m.run('leerDescartes_()')).length, 3);
  assert.strictEqual(m.plain(m.run('calcularCola_()')).items.find(x => x.key === a.key).estado, 'DESCARTADA');
});

t('getDescartes trae el historial, lo más reciente primero, con los motivos', () => {
  const r = m.plain(m.run('getDescartes()'));
  assert.strictEqual(r.ok, true); assert.strictEqual(r.descartes.length, 3);
  assert.ok(r.motivos.PAGADO && r.motivos.OTRO);
  assert.ok(r.descartes[0].id !== r.descartes[2].id);
});

t('un descarte del aviso 1 no tapa el aviso 2 de la misma cuota', () => {
  const m2 = build({ hoy: '2026-08-26' });
  const cola = m2.plain(m2.run('calcularCola_()')); const x = cola.items.find(i => i.accion === 'PREVENTIVO');
  m2.run('descartarAvisos(' + JSON.stringify([x.key]) + ', "PAGADO", "", "2026-08-25")');
  m2.run("descartesActivosMapa_().has('" + x.key + "|VISPERA')");
  assert.strictEqual(m2.run("descartesActivosMapa_().has('" + x.key + "|VISPERA')"), false);
  assert.strictEqual(m2.run("descartesActivosMapa_().has('" + x.key + "|PREVENTIVO')"), true);
});

t('el cliente paga antes del segundo aviso: se descarta por adelantado y no sale cuando le toque', () => {
  const m4 = build({ hoy: '2026-08-26' });
  const c0 = m4.plain(m4.run('calcularCola_()'));
  const x = c0.items.find(i => i.accion === 'PREVENTIVO');
  // simula que su primer aviso ya salió: queda esperando el segundo
  m4.run("var __lb = leerBitacoraMapa_; leerBitacoraMapa_ = function () { const mp = __lb(); mp.set('" + x.key + "', { previo: { fechaKey: '2026-08-19', total: " + x.total + " }, vispera: null, ultimo: null, reenvios: 0 }); return mp; }");
  const y = m4.plain(m4.run('calcularCola_()')).items.find(i => i.key === x.key);
  assert.ok(y.proximoAviso === 'VISPERA', 'proximo ' + y.proximoAviso + ' estado ' + y.estado);
  const r = m4.plain(m4.run('descartarAvisos(' + JSON.stringify([x.key]) + ', "PAGADO", "Pagó el lunes por SPEI", "2026-08-24")'));
  assert.strictEqual(r.ok, true, r.error); assert.strictEqual(r.descartados, 1);
  assert.strictEqual(m4.plain(m4.run('leerDescartes_()'))[0].aviso, 'VISPERA');
  const z = m4.plain(m4.run('calcularCola_()')).items.find(i => i.key === x.key);
  assert.strictEqual(z.estado, 'DESCARTADA'); assert.strictEqual(z.accion, null); assert.strictEqual(z.accionDescartada, 'VISPERA');
});
t('un aviso programado (todavía no le toca) también se puede descartar por adelantado', () => {
  const m5 = build({ hoy: '2026-08-26' });
  const x = m5.plain(m5.run('calcularCola_()')).items.find(i => i.estado === 'PROGRAMADA');
  if (!x) return;   // el Maestro de ejemplo puede no traer ninguno
  assert.strictEqual(x.proximoAviso, 'PREVENTIVO');
  assert.strictEqual(m5.plain(m5.run('descartarAvisos(' + JSON.stringify([x.key]) + ', "ACUERDO", "", "2026-08-28")')).ok, true);
  assert.strictEqual(m5.plain(m5.run('calcularCola_()')).items.find(i => i.key === x.key).estado, 'DESCARTADA');
});
t('inicializarV2 crea la hoja Descartes con sus encabezados', () => {
  const m3 = build({ hoy: '2026-08-26' }); m3.run('inicializarV2()');
  assert.ok(m3.sheets.Descartes, 'no existe la hoja');
  assert.strictEqual(m3.sheets.Descartes.grid[0][0], 'ID'); assert.strictEqual(m3.sheets.Descartes.grid[0][8], 'Motivo');
});
console.log('\n' + ok + ' pruebas OK');
