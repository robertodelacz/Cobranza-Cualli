// Seguimiento de cobranza: Rep 11 (antigüedad de saldos), bitácora, promesas, avisados por confirmar y Chat.
// La muestra del Rep 11 es el reporte real con los nombres anonimizados.
const { build } = require('./mock');
const assert = require('assert');
const fs = require('fs');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const REP11 = JSON.parse(fs.readFileSync(__dirname + '/rep11_muestra.json', 'utf8'));
const J = x => JSON.parse(JSON.stringify(x));
const nuevo = o => { const m = build(Object.assign({ hoy: '2026-08-26', dias: '1,4', conteo: 'NATURALES' }, o || {})); m.run('inicializarV2()'); m.sheets.Bitacora_Envios.grid = m.sheets.Bitacora_Envios.grid.slice(0, 2); return m; };
const cfg = (m, k, v) => { const f = m.sheets.Config.grid.find(x => x[0] === k); if (f) f[1] = v; else m.sheets.Config.grid.push([k, v, '']); m.run('invalidarConfig_()'); };
const comoUsuario = (m, email) => { m.ctx.Session = { getActiveUser: () => ({ getEmail: () => email }), getEffectiveUser: () => ({ getEmail: () => 'robertodelacruz@cualli.mx' }) }; m.run('_usuario = null'); };
const chats = m => m.fetches.map(f => ((p => p.fallbackText || p.text)(JSON.parse(f.o.payload))));
// avisos ENVIADO en la bitácora de envíos: línea, vencimiento nominal, cliente
const aviso = (m, linea, venc, cliente, tipo) => m.run(`agregarBitacora_([[new Date(), fechaDeKey_('${venc}'), '${tipo || 'T-5'}', '${linea}', '${cliente}', 'x@x.mx', 1000, 'ENVIADO', 'OK', 'u', '', '', 'MXN', 3, 0, 0, 0, 'MANUAL', 'AV-${linea}-${venc}', fechaDeKey_('${venc}')]])`);

const m = nuevo();
const F = '2026-08-27';   // hoy + 1

// ── Lectura del archivo
t('el Rep 11 real se lee por nombre de columna: 148 contratos, 45 líneas, sin la fila de totales', () => {
  const r = J(m.run(`normalizarRep11Raw_(${JSON.stringify(REP11)})`));
  assert.ok(r.ok, r.error); assert.strictEqual(r.dataRows.length, 148); assert.strictEqual(new Set(r.dataRows.map(x => x[0])).size, 45);
  assert.strictEqual(r.control, 44347681); assert.strictEqual(r.totalArchivo, 44347681); assert.strictEqual(r.avisos.length, 0, JSON.stringify(r.avisos));
});
t('acepta montos con comas y miles ("20,051.16") y deja los días como número', () => {
  const r = J(m.run(`normalizarRep11Raw_(${JSON.stringify(REP11)})`)); const f = r.dataRows[0];
  assert.strictEqual(f[0], '100977'); assert.strictEqual(f[1], '649'); assert.strictEqual(f[7], 20051.16); assert.strictEqual(f[12], 129); assert.strictEqual(f[5], 'MXN');
});
t('si el archivo no es un Rep 11 o le falta una columna, lo dice', () => {
  assert.strictEqual(J(m.run(`normalizarRep11Raw_([['a','b'],['1','2']])`)).ok, false);
  const sin = REP11.map(r => r.filter((_, i) => i !== 11));   // quita "91 A 180"
  const r = J(m.run(`normalizarRep11Raw_(${JSON.stringify(sin)})`)); assert.strictEqual(r.ok, false); assert.ok(/91 A 180/.test(r.error), r.error);
});
t('avisa si los totales del archivo no cuadran o los rangos no suman', () => {
  const x = JSON.parse(JSON.stringify(REP11)); x[1][13] = '1.00';
  const r = J(m.run(`normalizarRep11Raw_(${JSON.stringify(x)})`)); assert.ok(r.ok); assert.ok(r.avisos.some(a => /no suman/.test(a.texto)) && r.avisos.some(a => /totales/.test(a.texto)), JSON.stringify(r.avisos));
});
t('validar propone la fecha de hoy + 1', () => { const r = J(m.run(`validarRep11(${JSON.stringify(REP11)})`)); assert.ok(r.ok, r.error); assert.strictEqual(r.fechaSugerida, F); assert.strictEqual(r.lineas, 45); });

// ── Antes de cargar el Rep 11
aviso(m, '100977', '2026-08-20', 'CLIENTE 649');
aviso(m, '101402', '2026-08-10', 'CLIENTE 212');
aviso(m, '101999', '2026-08-20', 'CLIENTE SIN SALDO');
aviso(m, '101425', '2026-08-06', 'CLIENTE 783');       // línea con 10 días vencido: su cuota de hace 21 días ya no está vencida
aviso(m, '101306', '2026-08-27', 'CLIENTE FUTURO');    // todavía no vence: no entra
aviso(m, '100977', '2026-07-01', 'CLIENTE VIEJO');     // fuera de la ventana de 20 días
t('sin Rep 11, los avisados cuyo pago ya pasó quedan "por confirmar" y se pide el Rep 11', () => {
  const s = J(m.run('armarSeguimiento_()')); assert.ok(s.ok); assert.strictEqual(s.rep11.cargado, false);
  assert.strictEqual(s.porConfirmar.length, 4, JSON.stringify(s.porConfirmar.map(x => x.linea + x.cuota)));
  assert.ok(s.porConfirmar.every(x => x.estado === 'SIN_REP11'));
});

// ── Cargar
t('guardar exige la fecha del reporte y rechaza una fecha absurda', () => {
  assert.ok(/fecha del reporte/i.test(J(m.run(`guardarRep11(${JSON.stringify(REP11)}, {archivo:'a.xlsx'})`)).error));
  assert.strictEqual(J(m.run(`guardarRep11(${JSON.stringify(REP11)}, {archivo:'a.xlsx', fechaReporte:'2027-06-01'})`)).ok, false);
});
const g = J(m.run(`guardarRep11(${JSON.stringify(REP11)}, {archivo:'Rep_antiguedad.XLSX', fechaReporte:'${F}'})`));
t('se guarda en Cache_Rep11, queda en Cortes y en el histórico', () => {
  assert.ok(g.ok, g.error); assert.strictEqual(g.filas, 148);
  const c = J(m.run('leerRep11_()')); assert.ok(c.cargado); assert.strictEqual(c.corte.fechaReporte, F); assert.strictEqual(c.filas.length, 148); assert.strictEqual(c.corte.archivo, 'Rep_antiguedad.XLSX');
  assert.ok(m.sheets.Cortes.grid.some(r => r[1] === 'Rep11'));
  assert.strictEqual(m.sheets.Hist_Rep11.grid.filter(r => r && r[2]).length - 1, 148);
});
const s1 = J(m.run('armarSeguimiento_()'));
t('cobranza administrativa: una fila por línea con días (el contrato más viejo) y rango', () => {
  assert.strictEqual(s1.lineas.length, 45); const l = s1.lineas.find(x => x.linea === '100977');
  assert.strictEqual(l.contratos, 3); assert.strictEqual(l.dias, 129); assert.strictEqual(l.rango, 'r3'); assert.strictEqual(l.vencido, 396567.48);
  assert.deepStrictEqual(l.b, [0, 119825.24, 119825.24, 156917, 0]); assert.strictEqual(s1.lineas[0].dias >= s1.lineas[1].dias, true);
  assert.strictEqual(l.gestion, 'SIN_GESTION'); assert.strictEqual(l.numCliente, '649');
});
t('totales por rango suman el total vencido del reporte', () => {
  const tt = s1.totales.MXN; assert.strictEqual(tt.lineas, 45); assert.strictEqual(tt.vencido, 44347681);
  const suma = Object.keys(tt.rangos).reduce((a, k) => a + tt.rangos[k].monto, 0); assert.ok(Math.abs(suma - 44347681) < 0.05, suma);
  assert.strictEqual(Object.keys(tt.rangos).reduce((a, k) => a + tt.rangos[k].lineas, 0), 45);
});
t('avisados por confirmar: sigue vencida, probable pago y los que quedan fuera de la ventana', () => {
  const p = x => s1.porConfirmar.find(i => i.linea === x);
  assert.strictEqual(p('100977').estado, 'VENCIDA'); assert.strictEqual(p('100977').dias, 129); assert.strictEqual(p('101402').estado, 'VENCIDA');
  assert.strictEqual(p('101999').estado, 'PROBABLE_PAGO'); assert.strictEqual(p('101425').estado, 'PROBABLE_PAGO');
  assert.strictEqual(s1.porConfirmar.length, 4);
  assert.strictEqual(s1.resumen.probables, 2); assert.strictEqual(s1.resumen.siguenVencidas, 2);
});
t('el Rep 11 es de mañana: queda "al día"; uno de hoy se marca como atrasado', () => {
  assert.strictEqual(s1.rep11.alDia, true);
  m.run(`(function(){ const sh = spreadsheet_().getSheetByName(SHEETS.CACHE_REP11); sh.getRange(2, 10).setValue("'2026-08-26"); })()`);
  assert.strictEqual(J(m.run('armarSeguimiento_()')).rep11.alDia, false);
  m.run(`(function(){ const sh = spreadsheet_().getSheetByName(SHEETS.CACHE_REP11); sh.getRange(2, 10).setValue("'${F}"); })()`);
});
t('un Rep 11 anterior o igual al día de pago no sirve para confirmar ese pago', () => {
  const x = J(m.run(`(function(){ const sh = spreadsheet_().getSheetByName(SHEETS.CACHE_REP11); sh.getRange(2, 10).setValue("'2026-08-20"); const r = armarSeguimiento_(); sh.getRange(2, 10).setValue("'${F}"); return r; })()`));
  assert.ok(x.porConfirmar.find(i => i.linea === '100977').estado === 'SIN_REP11');
});

// ── Bitácora
t('anotar un pago exige el día de pago y no admite fechas futuras; un tipo desconocido se rechaza', () => {
  assert.ok(/día/i.test(J(m.run(`registrarSeguimiento({linea:'100977', tipo:'PAGO'})`)).error));
  assert.strictEqual(J(m.run(`registrarSeguimiento({linea:'100977', tipo:'PAGO', fechaRef:'2026-09-30'})`)).ok, false);
  assert.strictEqual(J(m.run(`registrarSeguimiento({linea:'100977', tipo:'XYZ'})`)).ok, false);
  assert.strictEqual(J(m.run(`registrarSeguimiento({tipo:'NOTA', comentario:'hola'})`)).ok, false);
  assert.strictEqual(J(m.run(`registrarSeguimiento({linea:'100977', tipo:'NOTA'})`)).ok, false);
});
t('una promesa exige fecha de hoy en adelante', () => {
  assert.strictEqual(J(m.run(`registrarSeguimiento({linea:'101402', tipo:'PROMESA', fechaRef:'2026-08-20'})`)).ok, false);
  assert.strictEqual(J(m.run(`registrarSeguimiento({linea:'101402', tipo:'PROMESA', fechaRef:'2028-08-20'})`)).ok, false);
});
const pr = J(m.run(`registrarSeguimiento({linea:'101402', tipo:'PROMESA', fechaRef:'2026-08-26', monto:'164.47', comentario:'Pagará en la tarde'})`));
t('la promesa queda abierta, con cliente tomado del Rep 11, y aparece en la lista de promesas', () => {
  assert.ok(pr.ok, pr.error); const s = J(m.run('armarSeguimiento_()'));
  assert.strictEqual(s.promesas.length, 1); assert.strictEqual(s.promesas[0].fechaRef, '2026-08-26'); assert.strictEqual(s.promesas[0].dias, 0); assert.strictEqual(s.promesas[0].cliente, 'CLIENTE 212');
  assert.strictEqual(s.lineas.find(x => x.linea === '101402').gestion, 'PROMESA'); assert.strictEqual(s.resumen.promesasHoy, 1);
});
t('una promesa nueva de la misma línea reprograma la anterior: solo queda una abierta', () => {
  assert.ok(J(m.run(`registrarSeguimiento({linea:'101402', tipo:'PROMESA', fechaRef:'2026-08-28', comentario:'Pidió dos días'})`)).ok);
  const seg = J(m.run('leerSeguimiento_()')).filter(x => x.linea === '101402');
  assert.strictEqual(seg.filter(x => x.estado === 'ABIERTA').length, 1); assert.strictEqual(seg.filter(x => x.estado === 'REPROGRAMADA').length, 1);
});
t('un pago cierra la promesa abierta como cumplida y saca la cuota de "por confirmar"', () => {
  assert.ok(J(m.run(`registrarSeguimiento({linea:'101402', tipo:'PAGO', fechaRef:'2026-08-26', cuota:'2026-08-10', monto:164.47})`)).ok);
  const s = J(m.run('armarSeguimiento_()'));
  assert.strictEqual(s.promesas.length, 0); assert.ok(!s.porConfirmar.some(x => x.linea === '101402'));
  assert.strictEqual(J(m.run('leerSeguimiento_()')).filter(x => x.linea === '101402' && x.estado === 'CUMPLIDA').length, 1);
  assert.strictEqual(s.lineas.find(x => x.linea === '101402').gestion, 'PAGO_REPORTADO');   // sigue en el Rep 11 hasta que se aplique
});
t('promesa incumplida y promesa reprogramada con nueva fecha', () => {
  const a = J(m.run(`registrarSeguimiento({linea:'100977', tipo:'PROMESA', fechaRef:'2026-08-27', comentario:'x'})`)); assert.ok(a.ok);
  assert.strictEqual(J(m.run(`cerrarPromesa('${a.id}', 'REPROGRAMADA', '')`)).ok, false);
  const b = J(m.run(`cerrarPromesa('${a.id}', 'REPROGRAMADA', '2026-09-02', 'Otra semana')`)); assert.ok(b.ok, b.error);
  const seg = J(m.run('leerSeguimiento_()')).filter(x => x.linea === '100977');
  assert.strictEqual(seg.find(x => x.id === a.id).estado, 'REPROGRAMADA'); assert.strictEqual(seg.filter(x => x.estado === 'ABIERTA')[0].fechaRef, '2026-09-02');
  const abierta = seg.filter(x => x.estado === 'ABIERTA')[0];
  assert.ok(J(m.run(`cerrarPromesa('${abierta.id}', 'INCUMPLIDA', '', 'No contestó')`)).ok);
  assert.strictEqual(J(m.run(`cerrarPromesa('${abierta.id}', 'INCUMPLIDA', '')`)).ok, false);   // ya cerrada
  assert.strictEqual(J(m.run('armarSeguimiento_()')).promesas.length, 0);
});
t('confirmar los probables pagos los anota como pagados desde el Rep 11 y los saca de la lista', () => {
  const s = J(m.run('armarSeguimiento_()')); const items = s.porConfirmar.filter(x => x.estado === 'PROBABLE_PAGO').map(x => ({ linea: x.linea, cuota: x.cuota }));
  assert.strictEqual(items.length, 2);
  const r = J(m.run(`confirmarPagosProbables(${JSON.stringify(items.concat([{ linea: '100977', cuota: '2026-08-20' }]))})`));   // el tercero sigue vencido: no se confirma
  assert.ok(r.ok); assert.strictEqual(r.confirmados, 2);
  const s2 = J(m.run('armarSeguimiento_()')); assert.ok(!s2.porConfirmar.some(x => x.estado === 'PROBABLE_PAGO')); assert.ok(s2.porConfirmar.some(x => x.linea === '100977'));
  assert.ok(J(m.run('leerSeguimiento_()')).some(x => x.origen === 'Rep 11' && x.tipo === 'PAGO'));
});

// ── Descartes que alimentan la bitácora
const cola = () => J(m.run('calcularCola_()')).items.filter(i => i.accion && i.estado !== 'BLOQUEADA');
t('"ya pagó" pide el día de pago y no acepta una fecha futura', () => {
  const k = cola()[0].key;
  assert.ok(/pagó/i.test(J(m.run(`descartarAvisos(['${k}'], 'PAGADO', '')`)).error));
  assert.strictEqual(J(m.run(`descartarAvisos(['${k}'], 'PAGADO', '', '2026-09-10')`)).ok, false);
});
t('"acuerdo o promesa" pide la fecha prometida (de hoy en adelante)', () => {
  const k = cola()[0].key;
  assert.ok(/prometió/i.test(J(m.run(`descartarAvisos(['${k}'], 'ACUERDO', '')`)).error));
  assert.strictEqual(J(m.run(`descartarAvisos(['${k}'], 'ACUERDO', '', '2026-08-20')`)).ok, false);
});
const dsP = cola()[0], dsA = cola()[1];
t('descartar con "ya pagó" guarda la fecha y anota el pago en Seguimiento', () => {
  const r = J(m.run(`descartarAvisos(['${dsP.key}'], 'PAGADO', 'Pagó por SPEI', '2026-08-26')`)); assert.ok(r.ok, r.error); assert.strictEqual(r.descartados, 1); assert.strictEqual(r.seguimiento, 1);
  const d = J(m.run('leerDescartes_()')).find(x => x.linea === dsP.linea); assert.strictEqual(d.fechaRef, '2026-08-26');
  const sg = J(m.run('leerSeguimiento_()')).find(x => x.origen === 'Descarte ' + d.id); assert.strictEqual(sg.tipo, 'PAGO'); assert.strictEqual(sg.fechaRef, '2026-08-26'); assert.strictEqual(sg.cuota, dsP.fechaNominal);
});
t('descartar con promesa guarda la fecha, abre la promesa y avisará por Chat ese día', () => {
  const r = J(m.run(`descartarAvisos(['${dsA.key}'], 'ACUERDO', 'Dijo que paga el viernes', '2026-08-28')`)); assert.ok(r.ok, r.error);
  const s = J(m.run('armarSeguimiento_()')); const p = s.promesas.find(x => x.linea === dsA.linea); assert.ok(p); assert.strictEqual(p.fechaRef, '2026-08-28'); assert.strictEqual(p.cuota, dsA.fechaNominal);
});
t('restaurar el aviso anula lo que se había anotado en Seguimiento', () => {
  const d = J(m.run('leerDescartes_()')).find(x => x.linea === dsA.linea && x.estado === 'ACTIVO');
  assert.ok(J(m.run(`restaurarDescarte('${d.id}')`)).ok);
  assert.strictEqual(J(m.run('leerSeguimiento_()')).find(x => x.origen === 'Descarte ' + d.id).estado, 'ANULADA');
  assert.ok(!J(m.run('armarSeguimiento_()')).promesas.some(x => x.linea === dsA.linea));
});
t('los descartes de siempre (otros motivos) no piden fecha ni tocan Seguimiento', () => {
  const k = cola()[1].key; const n = J(m.run('leerSeguimiento_()')).length;
  const r = J(m.run(`descartarAvisos(['${k}'], 'OTRO_MEDIO', '')`)); assert.ok(r.ok, r.error); assert.strictEqual(r.seguimiento, 0);
  assert.strictEqual(J(m.run('leerSeguimiento_()')).length, n);
});
t('los descartes de cualquier motivo aparecen en la Bitácora y en la ficha de la línea, sin repetirse', () => {
  const s = J(m.run('armarSeguimiento_()'));
  const otro = s.bitacora.find(x => x.tipo === 'DESCARTE'); assert.ok(otro, 'falta el descarte de otro medio'); assert.ok(/No se envió el/.test(otro.comentario) && /otro medio/i.test(otro.comentario));
  // el de "ya pagó" ya está como PAGO: una sola entrada, y su texto dice que no se envió el aviso
  const pagos = s.bitacora.filter(x => x.linea === dsP.linea && x.cuota === dsP.fechaNominal); assert.strictEqual(pagos.length, 1); assert.strictEqual(pagos[0].tipo, 'PAGO'); assert.ok(/No se envió el .* aviso \(el cliente ya pagó\)/.test(pagos[0].comentario));
  const l = J(m.run(`armarSeguimientoLinea_('${otro.linea}')`)); assert.ok(l.anotaciones.some(x => x.tipo === 'DESCARTE'));
});
t('una hoja Descartes anterior (13 columnas) recibe la columna nueva', () => {
  const x = nuevo(); const g = x.sheets.Descartes.grid; g[0] = g[0].slice(0, 13);
  x.run('asegurarHojaDescartes_()'); assert.strictEqual(x.sheets.Descartes.grid[0][13], 'Fecha de pago o promesa');
});

// ── Historial de una línea
t('la ficha de una línea trae sus anotaciones, sus avisos y cómo cambió en el Rep 11', () => {
  m.run(`guardarRep11(${JSON.stringify(REP11.map((r, i) => i && r[15] === '100977' ? r.map((c, j) => j === 14 ? '130' : c) : r))}, {archivo:'otro.xlsx', fechaReporte:'2026-08-28'})`);
  const f = J(m.run(`getSeguimientoLinea('100977')`)); assert.ok(f.ok);
  assert.strictEqual(f.historialRep11.length, 2); assert.deepStrictEqual(f.historialRep11.map(x => x.dias), [129, 130]);
  assert.ok(f.anotaciones.length >= 2); assert.ok(f.avisos.some(a => a.venc === '2026-08-20'));
  m.run(`guardarRep11(${JSON.stringify(REP11)}, {archivo:'Rep_antiguedad.XLSX', fechaReporte:'${F}'})`);
});

// ── Permisos
t('Cobranza carga el Rep 11 y llena la bitácora, pero no envía ni descarta ni ajusta', () => {
  const x = nuevo(); x.run("guardarUsuario({email:'cob@cualli.mx', nombre:'Cobranza', rol:'COBRANZA'})"); comoUsuario(x, 'cob@cualli.mx');
  const e = J(x.run('getEstadoInicial()')); assert.ok(e.permisos.indexOf('seguimiento') >= 0 && e.permisos.indexOf('ver') >= 0); assert.ok(e.permisos.indexOf('enviar') < 0 && e.permisos.indexOf('cargar') < 0 && e.permisos.indexOf('config') < 0);
  assert.ok(J(x.run(`guardarRep11(${JSON.stringify(REP11)}, {archivo:'a', fechaReporte:'${F}'})`)).ok);
  assert.ok(J(x.run(`registrarSeguimiento({linea:'100977', tipo:'CONTACTO', comentario:'Se le llamó'})`)).ok);
  assert.strictEqual(J(x.run(`enviarAvisos(['x'], {})`)).ok, false); assert.strictEqual(J(x.run(`descartarAvisos(['x'], 'OTRO', 'xxxxxxxxx')`)).ok, false);
  assert.strictEqual(J(x.run(`guardarReporte('rep9', [], {})`)).ok, false);
  assert.ok(J(x.run('getSeguimiento()')).ok);
});
t('Consulta puede ver el seguimiento pero no anotar ni cargar', () => {
  const x = nuevo(); x.run("guardarUsuario({email:'a@cualli.mx', rol:'AUDITORIA'})"); comoUsuario(x, 'a@cualli.mx');
  assert.ok(J(x.run('getSeguimiento()')).ok); assert.strictEqual(J(x.run(`registrarSeguimiento({linea:'100977', tipo:'NOTA', comentario:'hola'})`)).ok, false);
  assert.strictEqual(J(x.run(`guardarRep11(${JSON.stringify(REP11)}, {fechaReporte:'${F}'})`)).ok, false);
});
t('Cobranza aparece entre los roles que se pueden asignar desde Accesos', () => {
  assert.ok(J(m.run('getUsuarios()')).roles.some(r => r.codigo === 'COBRANZA' && /Cobranza/.test(r.nombre)));
});

// ── Chat de las 12:00
const m2 = nuevo(); const run2 = c => m2.run(c);
run2("PropertiesService.getScriptProperties().setProperty('CHAT_WEBHOOK_URL','https://chat.googleapis.com/v1/spaces/X/messages?key=k&token=t')");
aviso(m2, '100977', '2026-08-20', 'CLIENTE 649'); aviso(m2, '101999', '2026-08-20', 'CLIENTE SIN SALDO');
run2(`guardarRep11(${JSON.stringify(REP11)}, {archivo:'a.xlsx', fechaReporte:'${F}'})`);
run2(`registrarSeguimiento({linea:'101402', tipo:'PROMESA', fechaRef:'2026-08-26', monto:164.47, comentario:'Paga hoy'})`);
run2(`registrarSeguimiento({linea:'101166', tipo:'PROMESA', fechaRef:'2026-08-27', comentario:'Mañana'})`);
const tx = J(m2.run('textoSeguimientoChat_()'));
t('el aviso de las 12:00 dice quién prometió pagar hoy, quién sigue sin pagar y quién parece haber pagado', () => {
  assert.ok(tx.ok && !tx.vacio); assert.ok(/\*Seguimiento de cobranza\*/.test(tx.texto), tx.texto);
  assert.ok(/\*Prometieron pagar hoy\* \(1\)/.test(tx.texto) && /CLIENTE 212 · línea 101402/.test(tx.texto) && /Paga hoy/.test(tx.texto), tx.texto);
  assert.ok(/\*Venció su pago y nadie ha anotado qué pasó\* \(2\)/.test(tx.texto) && /línea 100977 — \$1,000\.00 MXN · venció el jue 20-ago \(hace 6 días\)/.test(tx.texto), tx.texto);
  assert.ok(/línea 101999 .* parece que ya pagó, falta confirmarlo/.test(tx.texto), tx.texto);
  assert.ok(!/Avisados que siguen sin pagar/.test(tx.texto) && !/ya pagaron 1 cliente/.test(tx.texto), 'no se repite lo que ya salió arriba'); assert.ok(/Con saldo vencido y sin ninguna gestión/.test(tx.texto));
  assert.ok(!/Mañana/.test(tx.texto)); assert.ok(tx.texto.length <= 4000);
});
t('una promesa cuya fecha ya pasó sale como "ya pasó la fecha prometida"', () => {
  const x = nuevo({ hoy: '2026-08-26' }); run2c(x);
  function run2c(w) { w.run(`guardarRep11(${JSON.stringify(REP11)}, {archivo:'a.xlsx', fechaReporte:'${F}'})`); w.run(`registrarSeguimiento({linea:'101402', tipo:'PROMESA', fechaRef:'2026-08-26'})`); w.run('__HOY__ = "2026-08-31"'); }
  const r = J(x.run('textoSeguimientoChat_()')); assert.ok(/Ya pasó la fecha prometida/.test(r.texto) && /prometió el/.test(r.texto), r.texto);
});
t('publicar manda un solo mensaje; el trigger solo corre en día hábil y con la opción encendida', () => {
  let n = m2.fetches.length; assert.ok(J(m2.run('enviarSeguimientoChat()')).enviado); assert.strictEqual(m2.fetches.length - n, 1);
  cfg(m2, 'CHAT_SEGUIMIENTO', false); n = m2.fetches.length; m2.run('seguimientoCobranzaDiario()'); assert.strictEqual(m2.fetches.length, n);
  cfg(m2, 'CHAT_SEGUIMIENTO', true); n = m2.fetches.length; m2.run('seguimientoCobranzaDiario()'); assert.strictEqual(m2.fetches.length - n, 1);
});
t('sin nada que dar seguimiento no se publica nada; sin webhook avisa con claridad', () => {
  const x = nuevo(); x.run("PropertiesService.getScriptProperties().setProperty('CHAT_WEBHOOK_URL','https://x')");
  const n = x.fetches.length; const r = J(x.run('seguimientoChat_(false)')); assert.ok(r.ok && r.vacio === true && !r.enviado); assert.ok(x.fetches.length >= n);
  const y = nuevo(); y.run(`guardarRep11(${JSON.stringify(REP11)}, {fechaReporte:'${F}'})`);
  const e = J(y.run('seguimientoChat_(true)')); assert.strictEqual(e.ok, false); assert.ok(/webhook/i.test(e.error));
});
t('instalar triggers incluye el seguimiento a las 12 (configurable)', () => {
  const r = J(m2.run('instalarTriggers()')); assert.ok(r.triggers.some(x => /seguimientoCobranzaDiario ~12:05/.test(x)), JSON.stringify(r.triggers));
  cfg(m2, 'HORA_SEGUIMIENTO', 13); assert.ok(J(m2.run('instalarTriggers()')).triggers.some(x => /seguimientoCobranzaDiario ~13:05/.test(x)));
  cfg(m2, 'CHAT_SEGUIMIENTO', false); assert.ok(!J(m2.run('instalarTriggers()')).triggers.some(x => /seguimiento/.test(x)));
});
t('las hojas nuevas quedan en la lista de protegidas y de respaldo', () => {
  assert.ok(J(m.run('HOJAS_CRITICAS()')).indexOf('Seguimiento') >= 0 && J(m.run('HOJAS_RESPALDO()')).indexOf('Hist_Rep11') >= 0);
});
t('inicializarV2 crea Seguimiento, Cache_Rep11 e Hist_Rep11 con sus encabezados', () => {
  const x = nuevo(); assert.strictEqual(x.sheets.Seguimiento.grid[0][5], 'Tipo'); assert.strictEqual(x.sheets.Cache_Rep11.grid[3][0], 'Línea'); assert.strictEqual(x.sheets.Hist_Rep11.grid[0][1], 'Fecha del reporte');
});
t('con la instalación completa no faltan archivos (Seguimiento incluido)', () => assert.deepStrictEqual(J(m.run('archivosDesactualizados_()')), []));
console.log(ok + ' ok');
if (process.env.DUMP_CARDS) { const fs_ = require('fs'); const out = (typeof m !== 'undefined' && m.fetches ? m.fetches : []).map(x => { try { return JSON.parse(x.o.payload); } catch (e) { return null; } }).filter(p => p && p.cardsV2); fs_.appendFileSync(process.env.DUMP_CARDS, out.map(p => JSON.stringify(p)).join('\n') + '\n'); }
