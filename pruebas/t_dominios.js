// Dominios de correo: se consulta el DNS (sin enviar nada) y los que no existen salen en Datos faltantes y no se dejan guardar.
const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const J = x => JSON.parse(JSON.stringify(x));
const call = (m, fn, ...a) => J(m.run(fn + '(' + a.map(x => JSON.stringify(x)).join(',') + ')'));

// DNS simulado: pretenblock.mx no existe, sinmx.mx existe pero no recibe correo, caido.mx no responde
const dns = (m, log) => {
  m.ctx.__dnsLog = log;
  m.run(`UrlFetchApp.fetchAll = reqs => reqs.map(q => { __dnsLog.push(q.url); const d = decodeURIComponent(q.url.split('name=')[1].split('&')[0]), tipo = q.url.split('type=')[1];
    const body = d === 'pretenblock.mx' ? { Status: 3 } : d === 'sinmx.mx' ? { Status: 0 } : d === 'caido.mx' ? null : (tipo === 'MX' ? { Status: 0, Answer: [{ type: 15 }] } : { Status: 0, Answer: [{ type: 1 }] });
    return { getResponseCode: () => body ? 200 : 500, getContentText: () => JSON.stringify(body) }; });`);
};
const preparar = () => {
  const m = build({ hoy: '2026-08-26' }); m.run('inicializarV2()');
  const its = call(m, 'calcularCola_').items.filter(i => i.accion);
  return { m, a: its[0], b: its[1] };
};

t('no deja guardar un correo cuyo dominio no existe, y sí uno bueno', () => {
  const { m, a } = preparar(); const log = []; dns(m, log);
  const r = call(m, 'guardarContacto', a.linea, a.cliente, 'javier@pretenblock.mx', '646180153110000777');
  assert.strictEqual(r.ok, false); assert.ok(/pretenblock\.mx no existe/.test(r.error), r.error);
  assert.ok(call(m, 'guardarContacto', a.linea, a.cliente, 'javier@pretenblock.com.mx', '646180153110000777').ok);
  assert.ok(call(m, 'guardarContacto', a.linea, a.cliente, 'x@gmail.com', '646180153110000777').ok);
  assert.ok(!log.some(u => /gmail/.test(u)), 'gmail no se consulta');
});

t('Datos faltantes lista los dominios malos con el motivo; si el DNS no responde no se marca', () => {
  const { m, a, b } = preparar();
  call(m, 'guardarContacto', a.linea, a.cliente, 'bien@empresa.mx, javier@pretenblock.mx', '646180153110000777');   // sin DNS: se guarda
  call(m, 'guardarContacto', b.linea, b.cliente, 'ana@sinmx.mx', '646180153110000777');
  const log = []; dns(m, log);
  const inv = call(m, 'getCatalogos').auditoria.correoInvalido;
  const xa = inv.find(x => x.linea === a.linea), xb = inv.find(x => x.linea === b.linea);
  assert.ok(xa && /pretenblock\.mx no existe \(javier@pretenblock\.mx\)/.test(xa.problema), JSON.stringify(xa));
  assert.ok(xb && /sinmx\.mx no recibe correo/.test(xb.problema), JSON.stringify(xb));
  assert.strictEqual(xa.correo, 'bien@empresa.mx, javier@pretenblock.mx');
  m.run('UrlFetchApp.fetchAll = () => { throw new Error("sin red") }');
  call(m, 'guardarContacto', a.linea, a.cliente, 'x@caido.mx', '646180153110000777');
  assert.ok(!call(m, 'getCatalogos').auditoria.correoInvalido.some(x => x.linea === a.linea), 'sin respuesta del DNS se da por bueno');
});

console.log(ok + ' pruebas pasaron');
