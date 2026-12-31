// Rebotes: se leen de Gmail, se anotan en la bitácora con su motivo y aparecen en Datos faltantes hasta corregir el correo.
const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const J = x => JSON.parse(JSON.stringify(x));
const call = (m, fn, ...a) => J(m.run(fn + '(' + a.map(x => JSON.stringify(x)).join(',') + ')'));

const preparar = () => {
  const m = build({ hoy: '2026-08-26' }); m.run('inicializarV2()');
  call(m, 'setConfig', 'MODO_PRUEBA', 'FALSE'); call(m, 'setConfig', 'BCC_FIJO', 'gerente@cualli.mx');
  const it = call(m, 'calcularCola_').items.find(i => i.accion && i.estado === 'LISTA');
  // el cliente tiene un correo malo y uno bueno
  call(m, 'guardarContacto', it.linea, it.cliente, 'javier.ramos@pretenblock.mx, bueno@cliente.mx', it.cuentaSTP || '646180153110000777');
  const it2 = call(m, 'calcularCola_').items.find(i => i.key === it.key);
  const r = call(m, 'enviarAvisos', [it2.key], {}); assert.strictEqual(r.enviados, 1, JSON.stringify(r).slice(0, 300));
  return { m, it: it2 };
};
const gmail = (m, rebotes) => {
  m.ctx.__rebotes = rebotes;
  m.run(`GmailApp = { search: () => __rebotes.map(x => ({ getMessages: () => [{ getFrom: () => 'Mail Delivery Subsystem <mailer-daemon@googlemail.com>', getSubject: () => 'Delivery Status Notification (Failure)',
    getPlainBody: () => x.cuerpo, getDate: () => new Date(), getHeader: h => h === 'X-Failed-Recipients' ? (x.header || '') : '' }] })) };`);
};
const CUERPO = 'No se encontró la dirección\nTu mensaje no se entregó a javier.ramos@pretenblock.mx porque no encontramos el dominio pretenblock.mx.\n\nLa respuesta fue:\nDNS Error: DNS type \'mx\' lookup of pretenblock.mx responded with code NXDOMAIN\n\n----- Original message -----\nTo: javier.ramos@pretenblock.mx, bueno@cliente.mx\nBcc: gerente@cualli.mx';

t('sin permiso de Gmail explica qué falta', () => {
  const { m } = preparar(); m.run('GmailApp = { search: () => { throw new Error("No tienes permiso") } }');
  const r = call(m, 'revisarRebotesAhora'); assert.strictEqual(r.ok, false); assert.ok(r.sinPermiso); assert.ok(/gmail.readonly/.test(r.error));
});

t('anota solo la dirección que falló (no las demás del mensaje original) y con su motivo', () => {
  const { m, it } = preparar(); gmail(m, [{ cuerpo: CUERPO }]);
  const r = call(m, 'revisarRebotesAhora'); assert.ok(r.ok, r.error); assert.strictEqual(r.rebotes, 1);
  assert.strictEqual(r.nuevos[0].correo, 'javier.ramos@pretenblock.mx'); assert.ok(/dominio/.test(r.nuevos[0].motivo));
  const b = call(m, 'getBitacora', { status: 'REBOTADO' }).registros; assert.strictEqual(b.length, 1);
  assert.ok(/Rebote de javier\.ramos@pretenblock\.mx: El dominio/.test(b[0].mensaje));
  assert.strictEqual(call(m, 'revisarRebotesAhora').rebotes, 0, 'no se repite');
  const a = call(m, 'getCatalogos').auditoria.rebotados;
  assert.strictEqual(a.length, 1); assert.strictEqual(a[0].linea, it.linea); assert.strictEqual(a[0].rebotado, 'javier.ramos@pretenblock.mx');
  call(m, 'guardarContacto', it.linea, it.cliente, 'javier.ramos@pretenblock.com.mx, bueno@cliente.mx', a[0].stp);
  assert.strictEqual(call(m, 'getCatalogos').auditoria.rebotados.length, 0, 'al corregir el correo sale de la lista');
});

t('usa X-Failed-Recipients cuando viene y reconoce buzón inexistente', () => {
  const { m } = preparar(); gmail(m, [{ header: 'bueno@cliente.mx', cuerpo: '550 5.1.1 The email account that you tried to reach does not exist.' }]);
  const r = call(m, 'revisarRebotesAhora'); assert.strictEqual(r.rebotes, 1); assert.strictEqual(r.nuevos[0].correo, 'bueno@cliente.mx'); assert.ok(/buzón no existe/.test(r.nuevos[0].motivo));
});

t('el formato viejo de la bitácora se sigue reconociendo para no duplicar', () => {
  const { m } = preparar();
  assert.strictEqual(m.run('claveRebote_("Rebote de a@b.mx · AV-1-2-3")'), 'a@b.mx|av-1-2-3');
  assert.strictEqual(m.run('claveRebote_("Rebote de a@b.mx: El buzón no existe · AV-1-2-3")'), 'a@b.mx|av-1-2-3');
});

t('el trigger diario respeta REVISAR_REBOTES apagado', () => {
  const { m } = preparar(); gmail(m, [{ cuerpo: CUERPO }]);
  assert.ok(call(m, 'revisarRebotes', { triggerUid: 'x' }).omitido);
});
console.log(ok + ' pruebas ok');
if (process.env.DUMP_CARDS) { const fs_ = require('fs'); const out = (typeof m !== 'undefined' && m.fetches ? m.fetches : []).map(x => { try { return JSON.parse(x.o.payload); } catch (e) { return null; } }).filter(p => p && p.cardsV2); fs_.appendFileSync(process.env.DUMP_CARDS, out.map(p => JSON.stringify(p)).join('\n') + '\n'); }
