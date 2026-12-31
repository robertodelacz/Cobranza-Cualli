// Probar el correo: nunca a clientes, sin Bitácora, y sin cambiar los avisos reales.
const { build } = require('./mock'); const assert = require('assert');
let n = 0; const t = (d, f) => { try { f(); n++; console.log('ok -', d); } catch (e) { console.log('FALLA -', d, e.stack.split('\n').slice(0, 4).join('\n')); process.exitCode = 1; } };
const m = build({ hoy: '2026-08-26', dias: '1,4', conteo: 'NATURALES' }); m.run('inicializarV2()');
const call = (f, ...a) => JSON.parse(JSON.stringify(m.run(f + '(' + a.map(x => JSON.stringify(x)).join(',') + ')')));
call('setConfig', 'MODO_PRUEBA', 'FALSE'); call('setConfig', 'REPLY_TO', 'lizbethserrato@cualli.mx, normagarcia@cualli.mx');
const o = call('opcionesPruebaCorreo'), dom = o.yo.split('@')[1], P = { tipo: 'PREVENTIVO', key: '', textos: {} };
t('trae los avisos cargados sin sus correos', () => { assert.ok(o.ok && o.avisos.length > 10); assert.ok(!/@/.test(JSON.stringify(o.avisos))); });
t('sin cambios queda igual que el aviso real', () => {
  const k = o.avisos[0].key, i = call('verPruebaCorreo', Object.assign({}, P, { key: k }));
  const real = m.run(`(() => { const x = calcularCola_().items.find(i => i.key === ${JSON.stringify(k)}); return construirCorreo_(Object.assign({}, x, { accion: 'PREVENTIVO', previo: null }), {}).htmlVista; })()`); assert.strictEqual(i.html, real);
});
t('solo acepta correos internos', () => { ['cliente@gmail.com', 'a@' + dom + ', cliente@gmail.com', 'x@' + dom + '.evil.com', '', 'hola'].forEach(x => assert.strictEqual(call('enviarPruebaCorreo', P, x).ok, false, x)); assert.strictEqual(m.mails.length, 0); });
t('se envía con noreply y botón de contacto, sin copias ni Bitácora', () => {
  const b = m.sheets.Bitacora_Envios.grid.length, cola = JSON.stringify(call('getCola').stats); const r = call('enviarPruebaCorreo', Object.assign({}, P, { key: o.avisos[0].key }), 'a@' + dom); assert.ok(r.ok, r.error);
  const x = m.mails[0]; assert.strictEqual(x.to, 'a@' + dom); assert.ok(x.adv.noReply && !x.adv.cc && !x.adv.bcc); assert.strictEqual(x.adv.replyTo, undefined); assert.ok(/mailto:lizbethserrato@cualli\.mx,normagarcia@cualli\.mx\?subject=L%C3%ADnea/.test(x.adv.htmlBody) && /escribiendo a: lizbeth/.test(x.plain));
  assert.strictEqual(m.sheets.Bitacora_Envios.grid.length, b); assert.strictEqual(JSON.stringify(call('getCola').stats), cola);
});
t('cambios de texto, título, color y logo; sirven con otro cliente y no tocan el aviso real', () => {
  const b = call('verPruebaCorreo', P).bloques.find(x => /recordamos/.test(x.molde)); assert.ok(/\{1\}.*\{2\}/.test(b.molde));
  const p = Object.assign({}, P, { titulo: 'Tu <pago>', color: '#0055AA', logo: 'https://cualli.mx/x.png', textos: { [b.molde]: 'Hola, pagas el {1} la línea {2}. <script>' } });
  const e = call('verPruebaCorreo', p).html, a = o.avisos[1], r = call('verPruebaCorreo', Object.assign({}, p, { key: a.key })).html;
  assert.ok(/Tu &lt;pago&gt;<\/div>/.test(e) && /#0055AA/.test(e) && !/#FDB913/i.test(e) && /src="https:\/\/cualli\.mx\/x\.png"/.test(e) && !/<script>/.test(e));
  assert.ok(new RegExp('la línea <strong[^>]*>' + a.linea + '</strong>').test(r)); assert.ok(!/0055AA/.test(m.run('construirCorreo_(calcularCola_().items[0], {}).html')));
  assert.strictEqual(call('verPruebaCorreo', Object.assign({}, P, { logo: 'javascript:1' })).ok, false); assert.strictEqual(call('verPruebaCorreo', Object.assign({}, P, { color: 'red;' })).ok, false);
});
t('solo administración', () => { m.run("requerir_ = p => { if (p === 'config') throw new Error('no'); }"); assert.strictEqual(call('enviarPruebaCorreo', P, 'a@' + dom).ok, false); });
console.log(n + ' pruebas OK');
