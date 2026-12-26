// La copia oculta fija va en cada aviso real, queda anotada en la bitácora y se limpia la lista.
const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const J = x => JSON.parse(JSON.stringify(x));
const call = (m, fn, ...a) => J(m.run(fn + '(' + a.map(x => JSON.stringify(x)).join(',') + ')'));
const BCC = 'gerente@cualli.mx, roberto@cualli.mx, otro@cualli.mx';
const preparar = () => {
  const m = build({ hoy: '2026-08-26' }); m.run('inicializarV2()');
  call(m, 'setConfig', 'MODO_PRUEBA', 'FALSE'); assert.ok(call(m, 'setConfig', 'BCC_FIJO', BCC).ok);
  return m;
};
const enviar = m => { const it = call(m, 'calcularCola_').items.find(i => i.accion && i.estado === 'LISTA'); assert.ok(it, 'hay un aviso listo'); return { it, r: call(m, 'enviarAvisos', [it.key], {}) }; };

t('cada aviso real lleva la copia oculta y la bitácora lo anota', () => {
  const m = preparar(); const { r } = enviar(m);
  assert.ok(r.ok !== false, JSON.stringify(r).slice(0, 300));
  const mail = m.mails[m.mails.length - 1]; assert.ok(mail, 'se envió'); assert.strictEqual(mail.adv.bcc, BCC);
  const fila = m.sheets.Bitacora_Envios.grid.find(x => x && x.some(v => /copia oculta: gerente@cualli\.mx, roberto@cualli\.mx, otro@cualli\.mx/.test(String(v))));
  assert.ok(fila, 'la bitácora anota a quién fue la copia oculta');
});

t('en modo prueba no se manda copia oculta (va solo al buzón de prueba)', () => {
  const m = preparar(); call(m, 'setConfig', 'MODO_PRUEBA', 'TRUE'); enviar(m);
  assert.ok(!m.mails[m.mails.length - 1].adv.bcc);
});
t('la lista de copia oculta se limpia: punto y coma, repetidos y mal escritos', () => {
  const m = preparar(); call(m, 'setConfig', 'BCC_FIJO', 'gerente@cualli.mx; roberto@cualli.mx, GERENTE@cualli.mx, malo@, otro@cualli.mx');
  enviar(m); assert.strictEqual(m.mails[m.mails.length - 1].adv.bcc, BCC);
});
console.log(ok + ' pruebas ok');
