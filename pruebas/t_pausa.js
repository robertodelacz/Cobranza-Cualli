// Pausa total de correos: CORREOS_ACTIVOS = FALSE bloquea el envío manual, el reenvío y el automático; el Chat sigue.
const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.message); process.exitCode = 1; } };
const setCfg = (m, k, v) => { const f = m.sheets.Config.grid.find(x => x[0] === k); if (f) f[1] = v; else m.sheets.Config.grid.push([k, v, '']); m.run('invalidarConfig_()'); };
const listas = m => m.plain(m.run('calcularCola_()')).items.filter(i => i.estado === 'LISTA').map(i => i.key);

t('por omisión los correos están activos y salen', () => {
  const m = build({ hoy: '2026-08-26' }); setCfg(m, 'MODO_PRUEBA', false);
  const k = listas(m).slice(0, 1); const r = m.plain(m.run('ejecutarEnvios_(' + JSON.stringify(k) + ", {origen:'MANUAL'})"));
  assert.ok(r.ok && r.enviados === 1); assert.strictEqual(m.plain(m.run('getEstadoInicial()')).correosPausados, false);
});
t('en pausa: el envío manual no manda nada y lo dice', () => {
  const m = build({ hoy: '2026-08-26' }); setCfg(m, 'MODO_PRUEBA', false); setCfg(m, 'CORREOS_ACTIVOS', false);
  const k = listas(m).slice(0, 2);
  const r = m.plain(m.run('enviarAvisos(' + JSON.stringify(k) + ', {})'));
  assert.strictEqual(r.ok, false); assert.strictEqual(r.codigo, 'CORREOS_PAUSADOS'); assert.ok(/pausa/i.test(r.error));
  assert.strictEqual(m.mails.length, 0);
});
t('en pausa: tampoco sale en modo prueba ni en reenvío', () => {
  const m = build({ hoy: '2026-08-26' }); setCfg(m, 'MODO_PRUEBA', true); setCfg(m, 'CORREOS_ACTIVOS', false);
  const k = listas(m).slice(0, 1);
  assert.strictEqual(m.plain(m.run('ejecutarEnvios_(' + JSON.stringify(k) + ", {origen:'MANUAL'})")).codigo, 'CORREOS_PAUSADOS');
  assert.strictEqual(m.plain(m.run('ejecutarEnvios_(' + JSON.stringify(k) + ", {origen:'REENVIO'})")).codigo, 'CORREOS_PAUSADOS');
  assert.strictEqual(m.mails.length, 0);
});
t('en pausa: el envío automático no manda y no falla', () => {
  const m = build({ hoy: '2026-08-26' }); setCfg(m, 'MODO_PRUEBA', false); setCfg(m, 'ENVIO_AUTOMATICO', true); setCfg(m, 'CORREOS_ACTIVOS', false);
  m.run('envioAutomaticoDiario_()'); assert.strictEqual(m.mails.length, 0);
});
t('en pausa: el estado inicial lo avisa a la pantalla', () => {
  const m = build({ hoy: '2026-08-26' }); setCfg(m, 'CORREOS_ACTIVOS', false);
  assert.strictEqual(m.plain(m.run('getEstadoInicial()')).correosPausados, true);
});
t('el parámetro aparece en Configuración y se puede apagar desde ahí', () => {
  const m = build({ hoy: '2026-08-26' });
  const p = m.plain(m.run('getConfigUI()')).params.find(x => x.clave === 'CORREOS_ACTIVOS'); assert.ok(p); assert.strictEqual(p.valor, 'TRUE');
  assert.ok(m.plain(m.run("setConfig('CORREOS_ACTIVOS', 'FALSE')")).ok);
  assert.strictEqual(m.plain(m.run('getEstadoInicial()')).correosPausados, true);
});
console.log(ok + ' pruebas OK');
