const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.message); process.exitCode = 1; } };

// Datos faltantes: la auditoría debe traer lo que el cliente YA tiene, para que la fila pida solo lo que falta.
const m = build({ hoy: '2026-08-26' });
const lineas = m.plain(m.run('getCatalogos()')).auditoria.sinCorreo.map(i => i.linea);
t('hay clientes de prueba sin correo', () => assert.ok(lineas.length >= 3, 'hay ' + lineas.length));
const [a, b, c] = lineas;
m.run("var __orig = leerContactos_; leerContactos_ = function () { const mp = __orig(); " +
  "mp.set('" + a + "', { correo: 'bueno@empresa.com', stp: '', duplicado: false }); " +
  "mp.set('" + b + "', { correo: 'sin-arroba', stp: '646180153110001997', duplicado: false }); " +
  "mp.set('" + c + "', { correo: '', stp: '646180153110001997', duplicado: false }); return mp; }");
const au = m.plain(m.run('auditarCatalogos_()'));
t('sin STP: la fila trae el correo que ya existe', () => { const x = au.sinStp.find(i => i.linea === a); assert.ok(x); assert.strictEqual(x.correo, 'bueno@empresa.com'); assert.strictEqual(x.stp, ''); });
t('correo inválido: trae el texto mal escrito y la STP que ya había', () => { const x = au.correoInvalido.find(i => i.linea === b); assert.ok(x); assert.strictEqual(x.correo, 'sin-arroba'); assert.strictEqual(x.stp, '646180153110001997'); });
t('sin correo pero con STP: trae la STP para no pedirla otra vez', () => { const x = au.sinCorreo.find(i => i.linea === c); assert.ok(x); assert.strictEqual(x.stp, '646180153110001997'); });
console.log(ok + ' pruebas OK');
