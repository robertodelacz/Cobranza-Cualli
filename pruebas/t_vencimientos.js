const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };

// ── ID de cliente desde un archivo externo (línea en H, ID en O)
const m = build({ hoy: '2026-08-26', dias: '1,4', conteo: 'NATURALES' });
m.run('inicializarV2()');
const cfg = (k, v) => { const f = m.sheets.Config.grid.find(x => x[0] === k); if (f) f[1] = v; else m.sheets.Config.grid.push([k, v, '']); m.run('invalidarConfig_()'); };
const idArchivo = m.run("SpreadsheetApp.create('IDs').getId()");
const fila = (linea, id) => { const r = new Array(15).fill(''); r[7] = linea; r[14] = id; return r; };
m.run(`(function(){ const sh = SpreadsheetApp.openById('${idArchivo}').getSheets()[0]; sh.getSheetId = () => 1105318301; sh.grid = ${JSON.stringify([
  fila('Línea', 'ID'), fila(101321, 801), fila('101219', '199.0'), fila(101306, 'A-795'), fila('', 'sin línea'), fila(101321, 999), fila(101000, '')])}; })()`);
cfg('ID_ARCHIVO_SHEETS', idArchivo); cfg('ID_HOJA_GID', '1105318301');

t('lee el ID de la columna O cruzando por la línea de la columna H', () => {
  const r = m.plain(m.run('leerIdsClientes_(true)'));
  assert.ok(r.ok, r.error); assert.strictEqual(r.ids['101321'], '801'); assert.strictEqual(r.ids['101219'], '199'); assert.strictEqual(r.ids['101306'], 'A-795');
});
t('ignora el encabezado, filas sin línea y líneas sin ID; avisa de líneas repetidas con otro ID', () => {
  const r = m.plain(m.run('leerIdsClientes_(true)'));
  assert.strictEqual(r.total, 3); assert.strictEqual(r.duplicadas, 1); assert.ok(!('101000' in r.ids));
});
t('acepta el enlace completo del archivo en lugar del ID', () => {
  cfg('ID_ARCHIVO_SHEETS', 'https://docs.google.com/spreadsheets/d/' + idArchivo + '/edit?gid=1105318301#gid=1105318301');
  assert.ok(m.plain(m.run('leerIdsClientes_(true)')).ok);
  cfg('ID_ARCHIVO_SHEETS', idArchivo);
});
t('si la pestaña no existe, no se cae: avisa con un mensaje claro', () => {
  cfg('ID_HOJA_GID', '555'); const r = m.plain(m.run('leerIdsClientes_(true)')); assert.strictEqual(r.ok, false); assert.ok(/gid 555/.test(r.error)); cfg('ID_HOJA_GID', '1105318301');
});
t('si el archivo no se puede abrir, devuelve el motivo y la plataforma sigue', () => {
  m.run("(function(){ const o = SpreadsheetApp.openById; SpreadsheetApp.openById = function(id){ if (id === '" + idArchivo + "') throw new Error('No tienes acceso'); return o(id); }; globalThis.__o = o; })()");
  const r = m.plain(m.run('leerIdsClientes_(true)')); m.run('SpreadsheetApp.openById = globalThis.__o');
  assert.strictEqual(r.ok, false); assert.ok(/No tienes acceso/.test(r.error) && /compartido/.test(r.error));
});
t('getIdsClientes lo ve cualquier usuario con permiso de ver', () => assert.ok(m.plain(m.run('getIdsClientes(true)')).ok));

// ── Resumen de próximos vencimientos para el Chat
m.run("PropertiesService.getScriptProperties().setProperty('CHAT_WEBHOOK_URL','https://chat.googleapis.com/v1/spaces/X/messages?key=k&token=t')");
const r1 = m.plain(m.run('textoResumenVencimientos_(3)'));
t('el resumen lista a los clientes que pagan hoy y en los próximos días, con su total', () => {
  assert.ok(r1.ok, r1.error); assert.ok(r1.clientes > 0);
  assert.ok(/\*Próximos vencimientos de pago\*/.test(r1.texto) && /· hoy/.test(r1.texto) && /Total del periodo/.test(r1.texto), r1.texto);
});
t('cada cliente lleva su ID cuando existe en el archivo', () => assert.ok(/• \*JORGE FRANCISCO ROJAS SEGURA\* · \$197,201\.05 — 801 · Línea/.test(r1.texto), r1.texto.slice(0, 600)));
t('el resumen no pasa del límite de Chat y separa pesos y dólares', () => { assert.ok(r1.texto.length <= 4000); assert.ok(/US\$/.test(r1.texto) || /MXN/.test(r1.texto)); });
t('con un horizonte largo, recorta por día en vez de pasarse del límite', () => { const x = m.plain(m.run('textoResumenVencimientos_(14)')); assert.ok(x.ok && x.texto.length <= 4000); });
t('publicar en Chat manda un solo mensaje con ese texto', () => {
  const n = m.fetches.length; const r = m.plain(m.run('resumenVencimientosChat_(true)'));
  assert.ok(r.ok && r.enviado); assert.strictEqual(m.fetches.length - n, 1);
  assert.ok(/Próximos vencimientos de pago/.test(((p => p.fallbackText || p.text)(JSON.parse(m.fetches.slice(-1)[0].o.payload)))));
});
t('sin webhook configurado, avisa en vez de fallar', () => {
  m.run("PropertiesService.getScriptProperties().deleteProperty('CHAT_WEBHOOK_URL')");
  const r = m.plain(m.run('resumenVencimientosChat_(true)')); assert.strictEqual(r.ok, false); assert.ok(/webhook/i.test(r.error));
});
t('el envío diario solo corre en día hábil y con la opción encendida', () => {
  m.run("PropertiesService.getScriptProperties().setProperty('CHAT_WEBHOOK_URL','https://x')");
  cfg('CHAT_RESUMEN_VENCIMIENTOS', false); let n = m.fetches.length; m.run('resumenVencimientosDiario()'); assert.strictEqual(m.fetches.length, n);
  cfg('CHAT_RESUMEN_VENCIMIENTOS', true); n = m.fetches.length; m.run('resumenVencimientosDiario()'); assert.strictEqual(m.fetches.length - n, 1);
});
t('instalarTriggers crea el del resumen de vencimientos', () => {
  const r = m.plain(m.run('instalarTriggers()')); assert.ok(r.triggers.some(x => /resumenVencimientosDiario ~9:05/.test(x)), JSON.stringify(r));
});
t('solo quien puede enviar publica el resumen desde la plataforma', () => {
  const v = build({ hoy: '2026-08-26', usuario: 'lector@cualli.mx' }); v.run('inicializarV2()');
  const r = v.plain(v.run('enviarResumenVencimientos()')); assert.strictEqual(r.ok, false);
});
console.log(ok + ' ok');
if (process.env.DUMP_CARDS) { const fs_ = require('fs'); const out = (typeof m !== 'undefined' && m.fetches ? m.fetches : []).map(x => { try { return JSON.parse(x.o.payload); } catch (e) { return null; } }).filter(p => p && p.cardsV2); fs_.appendFileSync(process.env.DUMP_CARDS, out.map(p => JSON.stringify(p)).join('\n') + '\n'); }
