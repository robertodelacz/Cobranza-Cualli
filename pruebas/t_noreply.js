const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.message); process.exitCode = 1; } };
const setCfg = (m, k, v) => { const f = m.sheets.Config.grid.find(x => x[0] === k); if (f) f[1] = v; else m.sheets.Config.grid.push([k, v, '']); m.run('invalidarConfig_()'); };
const listas = m => m.plain(m.run('calcularCola_()')).items.filter(i => i.estado === 'LISTA').map(i => i.key);

t('por omisión (sin la fila en Config) el aviso sale como noReply y sin reply-to', () => {
  const m = build({ hoy: '2026-08-26' }); setCfg(m, 'MODO_PRUEBA', false);
  const k = listas(m).slice(0, 1); assert.ok(k.length);
  const r = m.plain(m.run('ejecutarEnvios_(' + JSON.stringify(k) + ", {origen:'MANUAL'})")); assert.ok(r.ok && r.enviados === 1);
  assert.strictEqual(m.mails[0].adv.noReply, true); assert.strictEqual(m.mails[0].adv.replyTo, undefined);
  assert.ok(m.mails[0].adv.name);   // el nombre visible se conserva
});
t('con ENVIO_SIN_RESPUESTA = FALSE vuelve a salir con reply-to', () => {
  const m = build({ hoy: '2026-08-26' }); setCfg(m, 'MODO_PRUEBA', false); setCfg(m, 'ENVIO_SIN_RESPUESTA', false);
  const k = listas(m).slice(0, 1);
  m.run('ejecutarEnvios_(' + JSON.stringify(k) + ", {origen:'MANUAL'})");
  assert.ok(m.mails[0].adv.replyTo); assert.strictEqual(m.mails[0].adv.noReply, undefined);
});
t('noreply con REPLY_TO: sin reply-to, con botón y correos visibles; sin noreply vuelve "por este medio"', () => {
  const m = build({ hoy: '2026-08-26' }); setCfg(m, 'MODO_PRUEBA', false); m.run("setConfig('REPLY_TO', 'a@cualli.mx, b@cualli.mx,c@cualli.mx')");
  const k = listas(m).slice(0, 1); m.run('ejecutarEnvios_(' + JSON.stringify(k) + ", {origen:'MANUAL'})"); const x = m.mails[0];
  assert.strictEqual(x.adv.noReply, true); assert.strictEqual(x.adv.replyTo, undefined);
  assert.ok(/href="mailto:a@cualli\.mx,b@cualli\.mx,c@cualli\.mx\?subject=/.test(x.adv.htmlBody)); assert.ok(/a@cualli\.mx, b@cualli\.mx, c@cualli\.mx/.test(x.plain) && !/por este medio/.test(x.plain + x.adv.htmlBody));
  assert.strictEqual(m.plain(m.run('previsualizarAviso(' + JSON.stringify(k[0]) + ')')).sinRespuesta, true);
  m.run("setConfig('ENVIO_SIN_RESPUESTA', 'FALSE')"); const h = m.plain(m.run('previsualizarAviso(' + JSON.stringify(k[0]) + ')')).html; assert.ok(/por este medio/.test(h) && !/mailto:a@/.test(h));
});
t('el botón trae los datos del aviso y WhatsApp solo aparece con un número válido', () => {
  const m = build({ hoy: '2026-08-26' }); m.run("setConfig('REPLY_TO', 'a@cualli.mx')"); const k = listas(m)[0];
  const ver = () => m.plain(m.run('previsualizarAviso(' + JSON.stringify(k) + ')')).html;
  const h = ver(), cuerpo = decodeURIComponent(/&amp;body=([^"]*)"/.exec(h)[1].replace(/&#039;/g, "'"));
  assert.ok(/Línea de crédito: \d+\r\nFecha de vencimiento: .+\r\nCantidad a pagar: \$[\d,.]+ MXN$/.test(cuerpo), cuerpo); assert.ok(!/wa\.me/.test(h));
  assert.ok(m.run("setConfig('WHATSAPP_CLIENTES', '123')").ok); assert.ok(!/wa\.me/.test(ver()));
  m.run("setConfig('WHATSAPP_CLIENTES', '55 1234 5678')"); assert.ok(/https:\/\/wa\.me\/525512345678\?text=/.test(ver()) && /WhatsApp al 5512345678/.test(ver()));
});
t('el modo prueba también sale como noReply', () => {
  const m = build({ hoy: '2026-08-26' }); setCfg(m, 'MODO_PRUEBA', true);
  const k = listas(m).slice(0, 1);
  m.run('ejecutarEnvios_(' + JSON.stringify(k) + ", {origen:'MANUAL'})");
  assert.strictEqual(m.mails[0].adv.noReply, true);
});
t('la pantalla de Configuración lista el parámetro aunque la hoja aún no lo tenga', () => {
  const m = build({ hoy: '2026-08-26' });
  const c = m.plain(m.run('getConfigUI()')); const p = c.params.find(x => x.clave === 'ENVIO_SIN_RESPUESTA');
  assert.ok(p); assert.strictEqual(p.valor, 'TRUE');
});
t('al cambiarlo desde la pantalla se crea la fila y queda guardado', () => {
  const m = build({ hoy: '2026-08-26' });
  const r = m.plain(m.run("setConfig('ENVIO_SIN_RESPUESTA', 'FALSE')")); assert.ok(r.ok, r.error);
  const f = m.sheets.Config.grid.find(x => x[0] === 'ENVIO_SIN_RESPUESTA'); assert.ok(f); assert.strictEqual(f[1], false);
  assert.strictEqual(m.plain(m.run('sinRespuesta_()')), false);
});
t('un parámetro que no existe sigue rechazándose', () => {
  const m = build({ hoy: '2026-08-26' }); assert.strictEqual(m.plain(m.run("setConfig('NO_EXISTE', 'x')")).ok, false);
});
t('la vista previa indica que no admite respuestas', () => {
  const m = build({ hoy: '2026-08-26' }); const k = listas(m)[0];
  const p = m.plain(m.run('previsualizar_(' + JSON.stringify(k) + ')')); assert.ok(p.ok); assert.strictEqual(p.sinRespuesta, true);
});
console.log('\n' + ok + ' pruebas OK');
