// "Sin atender": avisos cuyo pago ya venció y nadie anotó qué pasó; alerta en el Chat y descargas para auditoría.
const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const J = x => JSON.parse(JSON.stringify(x));
const nuevo = o => { const m = build(Object.assign({ hoy: '2026-08-26', dias: '1,4', conteo: 'NATURALES' }, o || {})); m.run('inicializarV2()'); m.sheets.Bitacora_Envios.grid = m.sheets.Bitacora_Envios.grid.slice(0, 2); return m; };
const comoUsuario = (m, email) => { m.ctx.Session = { getActiveUser: () => ({ getEmail: () => email }), getEffectiveUser: () => ({ getEmail: () => 'robertodelacruz@cualli.mx' }) }; m.run('_usuario = null'); };
const aviso = (m, linea, venc, cliente, tipo, status, ts) => m.run(`agregarBitacora_([[${ts ? "new Date('" + ts + "')" : 'new Date()'}, fechaDeKey_('${venc}'), '${tipo || 'T-5'}', '${linea}', '${cliente}', 'x@x.mx', 1000, '${status || 'ENVIADO'}', 'OK', 'u', '', '', 'MXN', 3, 0, 0, 0, 'MANUAL', 'AV-${linea}-${venc}', fechaDeKey_('${venc}')]])`);

const m = nuevo();
// hoy = miércoles 26 ago. Pagos que ya pasaron: ayer (25), hace 5 días (21) y uno con gestión
aviso(m, '200001', '2026-08-25', 'CLIENTE AYER');
aviso(m, '200002', '2026-08-21', 'CLIENTE VIEJO');
aviso(m, '200003', '2026-08-24', 'CLIENTE CON PROMESA');
aviso(m, '200004', '2026-08-24', 'CLIENTE NO PAGO');
aviso(m, '200005', '2026-08-24', 'CLIENTE NOTA ANULADA');
aviso(m, '200006', '2026-08-25', 'CLIENTE NOTA ANTIGUA');
aviso(m, '200007', '2026-08-27', 'CLIENTE FUTURO');        // todavía no paga
m.run(`registrarSeguimiento({linea:'200003', tipo:'PROMESA', fechaRef:'2026-08-28', cuota:'2026-08-24'})`);
m.run(`registrarSeguimiento({linea:'200004', tipo:'NO_PAGO', cuota:'2026-08-24', comentario:'No contestó'})`);
const a = J(m.run(`registrarSeguimiento({linea:'200005', tipo:'CONTACTO', cuota:'2026-08-24'})`));
m.run(`(function(){ const sh = spreadsheet_().getSheetByName(SHEETS.SEGUIMIENTO); const x = leerSeguimiento_().find(r => r.linea === '200005'); sh.getRange(x.fila, 12).setValue('ANULADA'); })()`);
// una anotación de la misma línea pero de otra cuota (anterior) no cuenta para esta
m.run(`registrarSeguimiento({linea:'200006', tipo:'CONTACTO', cuota:'2026-08-10'})`);

const s = J(m.run('armarSeguimiento_()'));
const p = l => s.porConfirmar.find(x => x.linea === l);
t('marca como sin gestión lo que nadie ha anotado y deja fuera lo que aún no vence', () => {
  assert.ok(s.ok); assert.ok(p('200001').sinGestion && p('200002').sinGestion, 'ayer y hace 5 días');
  assert.strictEqual(p('200007'), undefined);
});
t('una promesa o un "no pagó" de esa cuota cuentan como gestión y muestran la última acción', () => {
  assert.strictEqual(p('200003').sinGestion, false); assert.strictEqual(p('200003').accion.tipo, 'PROMESA');
  assert.strictEqual(p('200004').sinGestion, false); assert.strictEqual(p('200004').accion.tipoTxt, 'No pagó'); assert.ok(/No contestó/.test(p('200004').accion.comentario));
});
t('una anotación anulada, o de otra cuota, no cuenta como gestión de esta', () => {
  assert.strictEqual(p('200005').sinGestion, true, 'anulada'); assert.strictEqual(p('200006').sinGestion, true, 'otra cuota');
});
t('trae los días desde el pago, el conteo y la fecha del más antiguo', () => {
  assert.strictEqual(p('200001').diasDesdePago, 1); assert.strictEqual(p('200002').diasDesdePago, 5);
  assert.strictEqual(s.resumen.avisosSinGestion, 4, JSON.stringify(s.resumen)); assert.strictEqual(s.resumen.avisosSinGestionDesde, '2026-08-21');
});
t('el Chat de las 12:00 abre con lo que venció sin gestión: ayer y hace N días', () => {
  const tx = J(m.run('textoSeguimientoChat_()')).texto;
  assert.ok(/\*Venció su pago y nadie ha anotado qué pasó\* \(4\)/.test(tx), tx);
  assert.ok(/CLIENTE AYER · línea 200001 — \$1,000\.00 MXN · venció ayer/.test(tx), tx);
  assert.ok(/CLIENTE VIEJO · línea 200002 .*\(hace 5 días\)/.test(tx), tx);
  assert.ok(!/CLIENTE CON PROMESA · línea 200003/.test(tx.split('Venció su pago')[1].split('\n\n')[0]), 'lo que ya tiene gestión no se alerta');
});
t('al anotar qué pasó, el aviso sale de la lista sin gestión', () => {
  assert.ok(J(m.run(`registrarSeguimiento({linea:'200001', tipo:'NO_PAGO', cuota:'2026-08-25'})`)).ok);
  const s2 = J(m.run('armarSeguimiento_()')); assert.strictEqual(s2.resumen.avisosSinGestion, 3);
  assert.strictEqual(s2.porConfirmar.find(x => x.linea === '200001').sinGestion, false);
});

// ── Descargas para auditoría
aviso(m, '200010', '2026-08-25', 'CLIENTE PRUEBA', 'VISPERA', 'ENVIADO_PRUEBA', '2026-07-15T10:00:00');
aviso(m, '200011', '2026-08-25', 'CLIENTE ERROR', 'T-5', 'ERROR', '2026-06-01T10:00:00');
t('el historial de envíos se descarga completo, con todas las columnas de la hoja', () => {
  const r = J(m.run('exportarHistorialEnvios({})'));
  assert.ok(r.ok, r.error); assert.strictEqual(r.encabezados.length, 20); assert.strictEqual(r.encabezados[0], 'Timestamp Envío'); assert.strictEqual(r.encabezados[19], 'Pago efectivo');
  assert.strictEqual(r.total, 9); assert.ok(r.filas.every(f => f.length === 20));
  const f = r.filas.find(x => x[3] === '200001'); assert.strictEqual(f[1], '25/08/2026'); assert.strictEqual(f[7], 'ENVIADO'); assert.strictEqual(f[6], 1000); assert.strictEqual(f[19], '25/08/2026'); assert.ok(/^\d{4}-\d\d-\d\d \d\d:\d\d:\d\d$/.test(f[0]), f[0]);
});
t('incluye pruebas y errores (el auditor los ve) y se puede acotar por fechas', () => {
  const todo = J(m.run('exportarHistorialEnvios({})')); assert.ok(todo.filas.some(x => x[7] === 'ENVIADO_PRUEBA') && todo.filas.some(x => x[7] === 'ERROR'));
  const jul = J(m.run(`exportarHistorialEnvios({desde:'2026-07-01', hasta:'2026-07-31'})`)); assert.strictEqual(jul.total, 1); assert.strictEqual(jul.filas[0][3], '200010');
  const vacio = J(m.run(`exportarHistorialEnvios({desde:'2025-01-01', hasta:'2025-01-31'})`)); assert.ok(vacio.ok && vacio.total === 0);
});
t('la bitácora de seguimiento se descarga completa: acciones, anuladas y avisos no enviados', () => {
  const r = J(m.run('exportarSeguimiento({})')); assert.ok(r.ok, r.error);
  assert.strictEqual(r.encabezados.length, r.filas[0].length); assert.ok(r.total >= 5);
  assert.ok(r.filas.some(f => f[4] === 'No pagó' && /No contestó/.test(f[7]))); assert.ok(r.filas.some(f => f[10] === 'Anulada'));
  assert.strictEqual(J(m.run(`exportarSeguimiento({desde:'2030-01-01'})`)).total, 0);
});
t('las descargas son de solo lectura: las ve Consulta (auditoría) y no quien no tiene acceso', () => {
  const antes = J(m.run('exportarHistorialEnvios({})')).total;
  comoUsuario(m, 'sin.acceso@cualli.mx');
  assert.strictEqual(J(m.run('exportarHistorialEnvios({})')).ok, false); assert.strictEqual(J(m.run('exportarSeguimiento({})')).ok, false);
  comoUsuario(m, 'robertodelacruz@cualli.mx');
  assert.strictEqual(J(m.run('exportarHistorialEnvios({})')).total, antes);
});
console.log(ok + ' pruebas OK');
