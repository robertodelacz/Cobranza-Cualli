// Vigilante, horarios que se instalan solos, contacto en el correo, teléfonos, directorio, pago pendiente y resultados.
const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 4).join('\n    ')); process.exitCode = 1; } };
const J = x => JSON.parse(JSON.stringify(x));
const call = (m, fn, ...a) => J(m.run(fn + '(' + a.map(x => JSON.stringify(x)).join(',') + ')'));
const nuevo = o => { const m = build(Object.assign({ hoy: '2026-08-26', dias: '1,4', conteo: 'NATURALES' }, o)); m.run('inicializarV2()'); m.run('problemaDominio_ = () => ""'); m.run('revisarDominios_ = () => new Map()'); call(m, 'setConfig', 'MODO_PRUEBA', 'FALSE'); return m; };
const chats = m => m.fetches.filter(f => /chat\.googleapis/.test(f.u)).map(f => f.o.payload).join('\n');
const conChat = m => { m.props.CHAT_WEBHOOK_URL = 'https://chat.googleapis.com/x'; call(m, 'setConfig', 'NOTIFICAR_A', 'a@cualli.mx, b@cualli.mx'); m.fetches.length = 0; m.mails.length = 0; };

t('encender el envío automático instala su horario; apagarlo lo quita', () => {
  const m = nuevo(); const hay = () => m.triggers.some(x => x.fn === 'envioAutomaticoDiario');
  assert.ok(!hay()); const r = call(m, 'setConfig', 'ENVIO_AUTOMATICO', 'TRUE'); assert.ok(r.ok && r.horarios); assert.ok(hay());
  assert.strictEqual(m.triggers.filter(x => x.fn === 'vigilanteEnvios').length, 1);
  call(m, 'setConfig', 'HORA_ENVIO_AUTOMATICO', '11'); assert.strictEqual(m.triggers.filter(x => x.fn === 'envioAutomaticoDiario').length, 1);
  call(m, 'setConfig', 'ENVIO_AUTOMATICO', 'FALSE'); assert.ok(!hay());
});
t('encendido sin horario: la plataforma lo dice y no lo da por automático', () => {
  const m = nuevo(); call(m, 'setConfig', 'ENVIO_AUTOMATICO', 'TRUE'); m.triggers.length = 0;
  assert.ok(call(m, 'getEstadoInicial').horariosFaltantes.includes('envioAutomaticoDiario')); assert.strictEqual(call(m, 'getCola').envioAuto, false);
  call(m, 'instalarTriggersUI'); assert.deepStrictEqual(call(m, 'getEstadoInicial').horariosFaltantes, []); assert.strictEqual(call(m, 'getCola').envioAuto, true);
});
t('vigilante: avisa por Chat y correo lo que faltó con su motivo, y confirma cuando salió todo', () => {
  const m = nuevo(); conChat(m);
  const r = call(m, 'vigilanteEnvios'); assert.ok(r.ok && r.faltan.length > 0, JSON.stringify(r).slice(0, 200)); assert.strictEqual(r.tocaban, r.faltan.length + r.enviados);
  assert.ok(/Faltan avisos por salir hoy/.test(chats(m))); assert.strictEqual(m.mails.length, 1); assert.strictEqual(m.mails[0].to, 'a@cualli.mx,b@cualli.mx'); assert.ok(!/undefined|Cárgalos/.test(m.mails[0].plain), m.mails[0].plain);
  const listas = J(m.run("calcularCola_().items.filter(i=>i.estado==='LISTA').map(i=>i.key)")); assert.ok(listas.length);
  const e = call(m, 'enviarAvisos', listas, {}); assert.strictEqual(e.enviados, listas.length, JSON.stringify(e).slice(0, 300));
  // el simulador fecha los envíos con el reloj real: se pasan al día simulado
  m.run("bitacoraRegistros_ = (o => n => o(n).map(b => b.usuario && b.timestamp > '2026-08-27' ? Object.assign(b, { timestamp: '2026-08-26T10:00:00' }) : b))(bitacoraRegistros_)");
  const r2 = call(m, 'vigilanteEnvios'); assert.strictEqual(r2.enviados, r.enviados + listas.length); assert.strictEqual(r2.tocaban, r.tocaban);
  m.run("revisarEnviosDelDia_ = () => ({ok:true,hoy:'2026-08-26',enviados:12,faltan:[],tocaban:12,rep1Cubre:true})"); m.fetches.length = 0; m.mails.length = 0;
  call(m, 'vigilanteEnvios'); assert.ok(/Avisos de hoy completos/.test(chats(m))); assert.strictEqual(m.mails.length, 0);
});
t('correo: como "no responder" ya no pide contestar; usa el contacto si existe', () => {
  const m = nuevo(); const k = m.run("calcularCola_().items.find(i=>i.estado==='LISTA').key");
  let h = call(m, 'previsualizarAviso', k).html; assert.ok(!/por este medio/.test(h)); assert.ok(/no recibe respuestas/.test(h) && /ejecutivo/.test(h)); assert.strictEqual(call(m, 'getEstadoInicial').sinContactoCliente, true);
  assert.ok(call(m, 'setConfig', 'CONTACTO_CLIENTES_CORREO', 'pagos@cualli.mx').ok); assert.strictEqual(call(m, 'setConfig', 'CONTACTO_CLIENTES_CORREO', 'malo@').ok, false);
  h = call(m, 'previsualizarAviso', k).html; assert.ok(/mailto:pagos@cualli\.mx/.test(h)); assert.strictEqual(call(m, 'getEstadoInicial').sinContactoCliente, false);
  call(m, 'setConfig', 'ENVIO_SIN_RESPUESTA', 'FALSE'); assert.ok(/confirmación de depósito por este medio/.test(call(m, 'previsualizarAviso', k).html));
});
t('teléfonos: limpia prefijos viejos, separa varios y marca los que no tienen LADA', () => {
  const m = nuevo(); const p = x => call(m, 'parsearTelefonos_', x);
  assert.deepStrictEqual(p(5512345678).ok, ['5512345678']); assert.deepStrictEqual(p('0445512345678').ok, ['5512345678']); assert.deepStrictEqual(p('+52 1 55 1234 5678').ok, ['5512345678']);
  assert.deepStrictEqual(p('Oficina: 55 1234 5678 ext. 101\nJuan 5587654321').ok, ['5512345678', '5587654321']); assert.deepStrictEqual(p('(55) 1234-5678').ok, ['5512345678']);
  assert.strictEqual(p('53736079, 53988575 o   53655674').mal.length, 3); assert.deepStrictEqual(p('NC'), { ok: [], mal: [] }); assert.deepStrictEqual(p('+1 305 555 1234').ok, ['+13055551234']);
});
t('Maestro: trae contacto, teléfono y celular', () => {
  const m = nuevo(); m.ctx.__filas = [['No. de Contrato', 'Estatus', 'Cliente', 'Tasa ', 'Interlocutor', 'Teléfono', 'Móvil', 'Correo', 'Cuenta Clabe STP Pago Cliente'], [101434, 'Activo', 'X', 0.3, 'Ana  Ruiz', '53736079, 5512345678', '0445587654321', 'a@x.mx', '']];
  m.run('SpreadsheetApp.openById = () => ({ getSheets: () => [{ getSheetId: () => 1105318301, getDataRange: () => ({ getValues: () => __filas }) }] })');
  const d = call(m, 'vincularMaestro', ['101434']).datos['101434']; assert.strictEqual(d.contacto, 'Ana Ruiz'); assert.strictEqual(d.telefono, '5512345678, 53736079'); assert.strictEqual(d.celular, '5587654321'); assert.ok(/53736079/.test(d.telOriginal));
});
t('guardar teléfonos: valida, actualiza sin duplicar, deja rastro y sale de Datos faltantes', () => {
  const m = nuevo(); const f = call(m, 'getCatalogos').auditoria.sinTelefono; assert.ok(f.length > 50, String(f.length));
  const x = f[0]; assert.strictEqual(call(m, 'guardarTelefonos', { linea: x.linea, telefono: '53736079' }).ok, false); assert.strictEqual(call(m, 'guardarTelefonos', { linea: x.linea }).ok, false);
  assert.ok(call(m, 'guardarTelefonos', { linea: x.linea, cliente: x.cliente, contacto: 'Ana', telefono: '55 1234 5678', celular: '' }).ok);
  assert.strictEqual(call(m, 'getCatalogos').auditoria.sinTelefono.length, f.length - 1);
  assert.ok(call(m, 'guardarTelefonos', { linea: x.linea, contacto: 'Ana', telefono: '5512345678', celular: '5599998888' }).ok); assert.strictEqual(m.run('leerTelefonos_().size'), 1); assert.strictEqual(call(m, 'getFichaCliente', x.linea).telefonos.celular, '5599998888');
  const v = call(m, 'guardarTelefonosVarios', [{ linea: f[1].linea, telefono: '5511112222' }, { linea: f[2].linea, telefono: '123' }]); assert.strictEqual(v.guardados, 1); assert.strictEqual(v.errores[0].linea, f[2].linea);
  assert.ok(m.sheets.Cambios_Catalogo.grid.some(r => r[2] === 'Telefonos'));
});
t('directorio: un renglón por cliente con sus líneas, correos y teléfonos; sin liquidadas', () => {
  const m = nuevo(); const d = call(m, 'getDirectorio'); assert.ok(d.ok && d.clientes.length > 50); assert.strictEqual(new Set(d.clientes.map(c => c.clave)).size, d.clientes.length);
  const c = d.clientes.find(c => c.lineas.length > 1 && c.enRep9); assert.ok(c); const l = c.lineas.map(x => x.linea);
  call(m, 'guardarTelefonos', { linea: l[0], telefono: '5511112222' }); call(m, 'guardarTelefonos', { linea: l[1], celular: '5533334444', telefono: '5511112222', contacto: 'Luis' });
  const c2 = call(m, 'getDirectorio').clientes.find(x => x.clave === c.clave); assert.strictEqual(c2.telefonos.length, 2); assert.strictEqual(c2.contacto, 'Luis');
  call(m, 'liquidarLinea', l[0], 'Ya pagó todo', ''); assert.ok(!call(m, 'getDirectorio').clientes.find(x => x.clave === c.clave).lineas.some(x => x.linea === l[0]));
});
t('teléfonos: Consulta no puede cambiarlos y Cobranza sí', () => {
  const m = nuevo(); ['auditor@cualli.mx|AUDITORIA', 'cob@cualli.mx|COBRANZA'].forEach(u => m.run(`spreadsheet_().getSheetByName('Usuarios').getRange(${u[0] === 'a' ? 2 : 3},1,1,4).setValues([['${u.split('|')[0]}','X','${u.split('|')[1]}','SI']])`));
  const como = e => m.run(`_usuario=null; Session.getActiveUser = () => ({getEmail:()=>'${e}'})`);
  como('auditor@cualli.mx'); assert.strictEqual(call(m, 'guardarTelefonos', { linea: '101434', telefono: '5512345678' }).ok, false); assert.ok(call(m, 'getDirectorio').ok);
  como('cob@cualli.mx'); assert.ok(call(m, 'guardarTelefonos', { linea: '101434', telefono: '5512345678' }).ok); assert.strictEqual(call(m, 'enviarPosVencimiento', ['101434']).ok, false);
});

// ── Pago pendiente ── cuota que venció el jue 20-ago-2026; hoy es mié 26-ago
const L9 = m => J(m.run('Array.from(rep9Cargado_().mapa.keys())'));
const hoyRep9 = m => { m.run("leerCorteMeta_ = (o => s => { const r = o(s); if (s.getName() === 'Cache_Rep9') { r.fechaKey = globalThis.__CORTE9 || '2026-08-26'; r.corteId = r.corteId || 'C9'; } return r; })(leerCorteMeta_)"); };
const conHora = m => m.run("parseKeyHora_ = k => Utilities.parseDate(k + ' 10:00:00', TZ, 'yyyy-MM-dd HH:mm:ss')");
t('pago pendiente: solo quien sigue vencido, no quien pagó ni quien prometió', () => {
  const { m, ls } = armar([5000, 0, 3000, 2000]);
  m.run(`agregarSeguimiento_({linea:'${ls[2]}',cliente:'c',tipo:'PROMESA',fechaRef:'2026-08-28',comentario:'x'},'u@x.mx')`); m.run(`agregarSeguimiento_({linea:'${ls[3]}',cliente:'c',tipo:'PAGO',fechaRef:'2026-08-21',comentario:'x',cuota:'2026-08-20'},'u@x.mx')`);
  const p = call(m, 'getPosVencimiento'); assert.ok(p.ok, p.error); assert.deepStrictEqual(p.items.map(i => i.linea), [ls[0]]); assert.strictEqual(p.items[0].total, 5000); assert.strictEqual(p.items[0].estado, 'LISTO', JSON.stringify(p.items[0].bloqueos)); assert.strictEqual(p.alCorriente, 1); assert.strictEqual(p.conPromesa, 1); assert.strictEqual(p.conPago, 1);
});
t('pago pendiente: se envía una vez, queda en la Bitácora y no altera los dos avisos', () => {
  const { m, ls } = armar([5000]); const antes = J(m.run('Array.from(leerBitacoraMapa_().entries())'));
  const pv = call(m, 'previsualizarPosVencimiento', ls[0]); assert.ok(/no hemos identificado el pago/.test(pv.html) && /Saldo pendiente/.test(pv.html) && !/Es importante realizar su pago en tiempo/.test(pv.html)); assert.ok(/Pago pendiente/.test(pv.asunto));
  m.mails.length = 0; const r = call(m, 'enviarPosVencimiento', [ls[0]]); assert.strictEqual(r.enviados, 1, JSON.stringify(r)); assert.strictEqual(m.mails.length, 1); assert.ok(/5,000\.00/.test(m.mails[0].plain) && !/undefined|null/.test(m.mails[0].plain), m.mails[0].plain);
  assert.deepStrictEqual(J(m.run('Array.from(leerBitacoraMapa_().entries())')), antes);
  const p = call(m, 'getPosVencimiento'); assert.strictEqual(p.items.length, 0); assert.strictEqual(p.enviados.length, 1); assert.strictEqual(call(m, 'enviarPosVencimiento', [ls[0]]).enviados, 0); assert.strictEqual(m.mails.length, 1);
});
t('pago pendiente: con Rep9 viejo se bloquea; en pausa o fuera de horario no sale', () => {
  const { m, ls } = armar([5000]); m.run("globalThis.__CORTE9 = '2026-08-25'"); assert.strictEqual(call(m, 'getPosVencimiento').items[0].estado, 'BLOQUEADO'); assert.strictEqual(call(m, 'enviarPosVencimiento', [ls[0]]).enviados, 0);
  m.run("globalThis.__CORTE9 = '2026-08-26'"); call(m, 'setConfig', 'CORREOS_ACTIVOS', 'FALSE'); assert.strictEqual(call(m, 'enviarPosVencimiento', [ls[0]]).ok, false); call(m, 'setConfig', 'CORREOS_ACTIVOS', 'TRUE');
  m.ctx.__HORA__ = 23; assert.strictEqual(call(m, 'enviarPosVencimiento', [ls[0]]).ok, false);
});
t('pago pendiente: un ajuste por pago recibido baja el saldo y pagos sin aplicar piden revisión', () => {
  const { m, ls } = armar([5000, 4000]); const g = m.sheets.Cache_Rep9.grid.find((r, n) => n > 3 && r && String(Math.round(Number(r[0]))) === ls[1]); g[28] = 3900;
  m.run(`leerAjustes_ = () => [{ linea: '${ls[0]}', corte9: leerCorteMeta_(spreadsheet_().getSheetByName('Cache_Rep9')).corteId, estado: 'ACTIVO', monto: -5000 }]`);
  const p = call(m, 'getPosVencimiento'); assert.deepStrictEqual(p.items.map(i => [i.linea, i.estado]), [[ls[1], 'REVISAR']]);
});

// ── Resultados ──
t('resultados: a tiempo, tarde, sigue vencido, sin dato y pago anotado', () => {
  const m = nuevo({ sinArranque: false }); m.run("avisosDesdeVencimiento_ = () => ''"); const ls = L9(m).slice(0, 5);
  m.sheets.Hist_Rep1.grid.length = 1; m.sheets.Hist_Rep9.grid.length = 1;
  ls.forEach(l => m.run(`(() => { const s = spreadsheet_().getSheetByName('Hist_Rep1'); s.getRange(s.getLastRow()+1,1,1,11).setValues([['K1','2026-08-05',fechaDeKey_('2026-08-10'),'${l}','C','MXN',900,100,0,0,1000]]); })()`));
  const foto = (f, vs) => vs.forEach((v, i) => { if (v !== null) m.run(`(() => { const s = spreadsheet_().getSheetByName('Hist_Rep9'); s.getRange(s.getLastRow()+1,1,1,16).setValues([['K${f}','${f}','${ls[i]}','C','MXN',0,${v},0,0,0,0,0,0,${v},9,0]]); })()`); });
  foto('2026-08-07', [0, 0, 0, null, 0]); foto('2026-08-12', [0, 500, 500, null, 700]); foto('2026-08-14', [0, 0, 500, null, 700]);
  m.run(`agregarSeguimiento_({linea:'${ls[4]}',cliente:'c',tipo:'PAGO',fechaRef:'2026-08-10',comentario:'x',cuota:'2026-08-10'},'u')`);
  const r = call(m, 'getResultados', 3); const de = l => r.filas.find(f => f.linea === l); assert.strictEqual(r.filas.length, 5);
  assert.deepStrictEqual(ls.map(l => de(l).resultado), ['A_TIEMPO', 'TARDE', 'VENCIDO', 'SIN_DATO', 'A_TIEMPO']); assert.strictEqual(de(ls[1]).dias, 4); assert.strictEqual(de(ls[0]).monto, 1000);
});
function armar(s) {
  const m = nuevo(); m.run("globalThis.__CORTE9 = '2026-08-26'"); hoyRep9(m); conHora(m); m.sheets.Bitacora_Envios.grid.length = 2;
  const con = J(m.run('Array.from(leerContactos_().entries()).filter(e=>parsearDestinatarios_(e[1].correo).length&&e[1].stp).map(e=>e[0])')); const ls = L9(m).filter(l => con.includes(l)).slice(0, s.length);
  ls.forEach((l, i) => { const r = m.sheets.Cache_Rep9.grid.find((r, n) => n > 3 && r && String(Math.round(Number(r[0]))) === l); [10, 15, 16, 17, 18, 19, 20, 28].forEach(c => { r[c] = 0; }); r[10] = s[i];
    m.run(`agregarBitacora_([[parseKeyHora_('2026-08-19'), fechaDeKey_('2026-08-20'), 'VISPERA', '${l}', 'Cliente ${i}', 'x@x.mx', 1000, 'ENVIADO', 'OK', 'u', '', '', 'MXN', 1, 1000, 0, 0, 'AUTO', 'AV-${i}', fechaDeKey_('2026-08-20')]])`); });
  return { m, ls };
}
console.log(ok + ' pruebas OK');
