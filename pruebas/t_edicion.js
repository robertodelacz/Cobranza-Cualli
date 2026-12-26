// Editar nombre e ID desde la ficha, y acciones sobre varios a la vez (líneas, avisos, seguimiento, promesas y ajustes).
const { build } = require('./mock');
const assert = require('assert'), fs = require('fs');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 4).join('\n    ')); process.exitCode = 1; } };
const nuevo = o => { const m = build(Object.assign({ hoy: '2026-08-26', dias: '1,4', conteo: 'NATURALES' }, o || {})); m.run('inicializarV2()'); return m; };
const call = (m, fn, ...a) => JSON.parse(JSON.stringify(m.run(fn + '(' + a.map(x => JSON.stringify(x)).join(',') + ')')));
const cfg = (m, k, v) => { const f = m.sheets.Config.grid.find(x => x && x[0] === k); if (f) f[1] = v; else m.sheets.Config.grid.push([k, v, '']); m.run('invalidarConfig_()'); };
const REP11 = JSON.parse(fs.readFileSync(__dirname + '/rep11_muestra.json', 'utf8'));
const conArchivoIds = (m, pares) => {
  const id = m.run("SpreadsheetApp.create('ids').getId()"), fila = p => { const r = Array(15).fill(''); r[7] = p[0]; r[14] = p[1]; return r; };
  m.run(`(function(){ const sh = SpreadsheetApp.openById('${id}').getSheets()[0]; sh.getSheetId = () => 77; sh.grid = ${JSON.stringify([fila(['Línea', 'ID'])].concat(pares.map(fila)))}; })()`);
  cfg(m, 'ID_ARCHIVO_SHEETS', id); cfg(m, 'ID_HOJA_GID', '77');
};

t('cambiar el nombre: se guarda en Correos y Tasas y se ve igual en avisos, cartera, saldos, calculadora y seguimiento', () => {
  const m = nuevo(), l = call(m, 'calcularCola_').items.find(i => m.run(`leerTasas_().has('${i.linea}') && leerContactos_().has('${i.linea}')`) && call(m, 'getFichaCliente', i.linea).enRep9).linea;
  const antes = call(m, 'getFichaCliente', l), r = call(m, 'guardarIdentidad', l, { cliente: '  Nombre  Corregido SA ' });
  assert.ok(r.ok, r.error); assert.strictEqual(r.cliente, 'Nombre Corregido SA');
  const N = 'Nombre Corregido SA';
  assert.strictEqual(call(m, 'getFichaCliente', l).cliente, N);
  assert.ok(call(m, 'calcularCola_').items.filter(i => i.linea === l).every(i => i.cliente === N));
  assert.strictEqual(call(m, 'getCarteraClientes').filas.find(f => f.linea === l).cliente, N);
  assert.strictEqual(call(m, 'getCartera').lineas.find(f => f.linea === l).cliente, N);
  assert.strictEqual(call(m, 'armarSaldosVencidos_').filas.find(f => f.linea === l).cliente, N);
  assert.strictEqual(call(m, 'getCalcLineas').lineas.find(f => f.linea === l).cliente, N);
  assert.strictEqual(call(m, 'calcPreparar', l).cliente, N);
  assert.ok(m.sheets.Cambios_Catalogo.grid.some(x => x && x[4] === 'Nombre del cliente' && x[5] === antes.cliente && x[6] === N), 'queda en Cambios');
  assert.ok(call(m, 'getFichaCliente', l).gestion.movimientos.some(x => x.mov === 'NOMBRE' && x.nota === N));
  call(m, 'guardarContacto', l, 'Otro nombre', 'a@b.com', '646180153110000777');
  assert.strictEqual(call(m, 'getFichaCliente', l).cliente, N, 'guardar los correos no regresa el nombre del reporte');
});
t('una línea que solo está en el Rep9 también se puede renombrar, y sigue pidiendo correo y STP', () => {
  const m = nuevo(), f = call(m, 'getCarteraClientes').filas.find(x => x.enRep9 && !m.run(`leerContactos_().has('${x.linea}')`));
  assert.ok(f, 'hay una en la muestra'); const r = call(m, 'guardarIdentidad', f.linea, { cliente: 'Cliente Nuevo' }); assert.ok(r.ok, r.error);
  const d = call(m, 'getCarteraClientes').filas.find(x => x.linea === f.linea); assert.strictEqual(d.cliente, 'Cliente Nuevo'); assert.ok(d.faltan.indexOf('correo') >= 0 && d.faltan.indexOf('cuenta STP') >= 0);
  assert.ok(call(m, 'getCatalogos').auditoria.sinCorreo.some(x => x.linea === f.linea && x.cliente === 'Cliente Nuevo'));
});
t('nombre muy corto o fórmula: no rompe la hoja; sin cambios no escribe nada', () => {
  const m = nuevo(), f = call(m, 'getCarteraClientes').filas[0];
  assert.strictEqual(call(m, 'guardarIdentidad', f.linea, { cliente: 'X' }).campo, 'cliente');
  assert.strictEqual(call(m, 'guardarIdentidad', f.linea, { cliente: f.cliente, id: '' }).sinCambios, true);
  assert.ok(call(m, 'guardarIdentidad', f.linea, { cliente: '=1+1 SA' }).ok);
  assert.ok(m.sheets.Correos.grid.some(x => x && String(x[2]) === "'=1+1 SA"));
});
t('cambiar el ID: gana sobre el archivo en todos lados, el archivo no se toca y se puede volver a él', () => {
  const m = nuevo(), l = call(m, 'getCarteraClientes').filas.find(x => x.enRep9).linea; conArchivoIds(m, [[l, '4455']]);
  assert.strictEqual(call(m, 'getIdsClientes').ids[l], '4455');
  const r = call(m, 'guardarIdentidad', l, { id: '00981' }); assert.ok(r.ok, r.error); assert.strictEqual(r.id, '00981');
  assert.strictEqual(call(m, 'getIdsClientes').ids[l], '00981'); assert.strictEqual(call(m, 'leerIdsArchivo_').ids[l], '4455');
  const d = call(m, 'getFichaCliente', l).identidad; assert.strictEqual(d.idManual, '00981'); assert.strictEqual(d.idArchivo, '4455');
  assert.strictEqual(call(m, 'getCarteraClientes').filas.find(x => x.linea === l).id, '00981');
  assert.ok(call(m, 'guardarIdentidad', l, { id: '4455' }).ok); assert.strictEqual(call(m, 'getFichaCliente', l).identidad.idManual, '');
  assert.strictEqual(call(m, 'getIdsClientes').ids[l], '4455');
  assert.strictEqual(call(m, 'guardarIdentidad', l, { id: '' }).campo, 'id', 'no se puede borrar el del archivo');
});
t('un ID de fondeo escrito a mano cambia el tipo de la línea y se avisa; sin archivo de IDs también funciona', () => {
  const m = nuevo(), l = call(m, 'getCarteraClientes').filas[0].linea, r = call(m, 'guardarIdentidad', l, { id: 'C-07-036' });
  assert.strictEqual(r.cambioTipo, 'FONDEO'); assert.strictEqual(call(m, 'getCarteraClientes').filas.find(x => x.linea === l).tipo, 'FONDEO');
  assert.strictEqual(call(m, 'getIdsClientes').ids[l], 'C-07-036');
  assert.ok(call(m, 'guardarIdentidad', l, { id: '' }).ok, 'un ID propio sí se puede quitar'); assert.strictEqual(call(m, 'getCarteraClientes').filas.find(x => x.linea === l).tipo, 'COBRANZA');
});
t('varias líneas: liquidar con motivo, omite las que ya estaban, reactivar y marcar fondeo', () => {
  const m = nuevo(), ls = call(m, 'getCarteraClientes').filas.slice(0, 5).map(x => x.linea);
  assert.strictEqual(call(m, 'accionLineas', ls, 'LIQUIDAR', '').campo, 'motivo'); assert.strictEqual(call(m, 'accionLineas', [], 'FONDEO', '').ok, false); assert.strictEqual(call(m, 'accionLineas', ls, 'BORRAR', 'x').ok, false);
  call(m, 'liquidarLinea', ls[0], 'De una en una');
  const r = call(m, 'accionLineas', ls.concat(ls[1]), 'LIQUIDAR', 'Ya no están en la cartera'); assert.strictEqual(r.hechas, 4); assert.strictEqual(r.omitidas.length, 1);
  const c = call(m, 'getCarteraClientes'); assert.strictEqual(c.resumen.liquidadas, 5); assert.strictEqual(c.filas.find(x => x.linea === ls[0]).liquidacion.motivo, 'De una en una');
  assert.strictEqual(call(m, 'accionLineas', ls.slice(0, 2), 'REACTIVAR', 'Fue un error').hechas, 2); assert.strictEqual(call(m, 'getCarteraClientes').resumen.liquidadas, 3);
  assert.strictEqual(call(m, 'accionLineas', ls.slice(0, 2), 'FONDEO', '').hechas, 2); assert.strictEqual(call(m, 'getCarteraClientes').resumen.fondeo, 2);
  assert.strictEqual(call(m, 'accionLineas', ls.slice(0, 2), 'COBRANZA', '').hechas, 2); assert.strictEqual(call(m, 'getCarteraClientes').resumen.fondeo, 0);
});
t('descartar y restaurar varios avisos: el pago anotado por el descarte también se anula', () => {
  const m = nuevo(), ks = call(m, 'calcularCola_').items.filter(i => i.accion || i.proximoAviso).slice(0, 3).map(i => i.key);
  const r = call(m, 'descartarAvisos', ks, 'PAGADO', '', '2026-08-26'); assert.strictEqual(r.descartados, 3); assert.strictEqual(r.seguimiento, 3);
  const ids = call(m, 'getDescartes').descartes.map(d => d.id); assert.strictEqual(new Set(ids).size, 3);
  const q = call(m, 'restaurarDescartes', ids.concat('NO-EXISTE')); assert.strictEqual(q.restaurados, 3); assert.strictEqual(q.omitidos, 1);
  assert.ok(call(m, 'leerSeguimiento_').every(x => x.estado === 'ANULADA')); assert.strictEqual(call(m, 'restaurarDescarte', ids[0]).ok, false);
});
t('anotar lo mismo a varios: una fila por cliente, IDs distintos, y el pago cierra sus promesas', () => {
  const m = nuevo(); call(m, 'guardarRep11', REP11, { archivo: 'a.xlsx', fechaReporte: '2026-08-27' });
  const cl = call(m, 'getSeguimiento').lineas.slice(0, 4).map(l => ({ linea: l.linea, cliente: l.cliente }));
  assert.strictEqual(call(m, 'registrarSeguimientoVarios', cl, { tipo: 'NOTA' }).ok, false); assert.strictEqual(call(m, 'registrarSeguimientoVarios', [], { tipo: 'SIN_RESPUESTA' }).ok, false);
  assert.strictEqual(call(m, 'registrarSeguimientoVarios', cl.concat(cl[0]), { tipo: 'PROMESA', fechaRef: '2026-08-28' }).anotados, 4);
  let s = call(m, 'getSeguimiento'); assert.strictEqual(s.promesas.length, 4); assert.strictEqual(new Set(s.promesas.map(p => p.id)).size, 4);
  assert.strictEqual(call(m, 'cerrarPromesas', s.promesas.slice(0, 2).map(p => p.id), 'REPROGRAMADA', '2026-08-31', '').cerradas, 2);
  s = call(m, 'getSeguimiento'); assert.strictEqual(s.promesas.length, 4); assert.strictEqual(s.promesas.filter(p => p.fechaRef === '2026-08-31').length, 2);
  assert.strictEqual(call(m, 'cerrarPromesas', [s.promesas[0].id], 'INCUMPLIDA', '', 'No contestó').cerradas, 1); assert.strictEqual(call(m, 'cerrarPromesa', s.promesas[0].id, 'INCUMPLIDA', '', '').ok, false);
  assert.strictEqual(call(m, 'registrarSeguimientoVarios', cl, { tipo: 'PAGO', fechaRef: '2026-08-26' }).anotados, 4); assert.strictEqual(call(m, 'getSeguimiento').promesas.length, 0);
});
t('ajustes: anular varios con un motivo; quien captura no los aprueba', () => {
  const m = nuevo(), ls = call(m, 'getCartera').lineas.slice(0, 3).map(x => x.linea); cfg(m, 'APROBADORES', 'otra@cualli.mx');
  m.sheets.Cache_Rep9.grid[1][5] = 'R9-PRUEBA';
  const ids = ls.map(l => call(m, 'crearAjuste', { linea: l, tipo: 'PAGO_APLICADO', monto: 60000, motivo: 'SPEI recibido hoy' }).id);
  const a = call(m, 'resolverAjustes', ids, 'APROBAR', ''); assert.ok(a.ok); assert.strictEqual(a.hechos, 0); assert.strictEqual(a.omitidos.length, 3); assert.ok(/no puede aprobarlo/.test(a.omitidos[0].motivo));
  assert.strictEqual(call(m, 'resolverAjustes', ids, 'ANULAR', '').ok, false); assert.strictEqual(call(m, 'resolverAjustes', ids.slice(0, 2), 'ANULAR', 'Se capturó dos veces').hechos, 2);
  const r = call(m, 'resolverAjustes', ids, 'ANULAR', 'Se capturó dos veces'); assert.strictEqual(r.hechos, 1); assert.strictEqual(r.omitidos.length, 2);
});
t('permisos: Auditoría no puede cambiar nombres, liquidar varias, anotar ni anular', () => {
  const m = nuevo({ usuario: 'audi@cualli.mx' });
  m.run("asegurarHojaUsuarios_(); (function(){ const s = spreadsheet_().getSheetByName(SHEETS.USUARIOS); s.getRange(s.getLastRow() + 1, 1, 1, 3).setValues([['audi@cualli.mx', 'Auditoría', 'AUDITORIA']]); })()");
  [['guardarIdentidad', '101306', { cliente: 'Otro nombre' }], ['accionLineas', ['101306'], 'LIQUIDAR', 'motivo'], ['registrarSeguimientoVarios', [{ linea: '101306' }], { tipo: 'NO_PAGO' }], ['cerrarPromesas', ['x'], 'INCUMPLIDA'], ['restaurarDescartes', ['x']], ['resolverAjustes', ['x'], 'ANULAR', 'motivo']]
    .forEach(a => { const r = call(m, ...a); assert.strictEqual(r.ok, false, a[0]); assert.ok(/rol|permiso|acceso/i.test(r.error), a[0] + ': ' + r.error); });
});
console.log(ok + ' pruebas OK');
