// Importar tasas, cuenta STP y correos desde Excel (plantilla: No. de línea, Nombre del cliente, Tasa, Clabe STP, Correo o correos)
const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.message); process.exitCode = 1; } };
const J = x => JSON.parse(JSON.stringify(x));
const nuevo = o => { const m = build(Object.assign({ hoy: '2026-08-26' }, o || {})); m.run('inicializarV2()'); return m; };
const H = ['No. de línea', 'Nombre del cliente', 'Tasa', 'Clabe STP', 'Correo o correos'];
const val = (m, rows) => J(m.run('validarImportacion(' + JSON.stringify(rows) + ')'));
const apl = (m, rows) => J(m.run('aplicarImportacion(' + JSON.stringify(rows) + ')'));
const STP = '646180153110000150', STP2 = '646180153110000999';

t('reconoce la plantilla aunque cambien mayúsculas y acentos, y la encabezada no está en la primera fila', () => {
  const m = nuevo();
  const r = val(m, [['Reporte de tasas'], ['NO. DE LINEA', 'nombre del cliente', 'TASA', 'clabe stp', 'Correos'], ['101199', 'X', '24%', '', '']]);
  assert.ok(r.ok, r.error); assert.deepStrictEqual(r.columnas.sort(), ['cliente', 'correo', 'linea', 'stp', 'tasa']);
});
t('sin las columnas pide la plantilla con un mensaje claro', () => {
  const r = val(nuevo(), [['Algo', 'Otra cosa'], [1, 2]]); assert.strictEqual(r.ok, false); assert.ok(/No\. de línea/.test(r.error));
});
t('clasifica: tasa que cambia, igual, línea nueva y con error', () => {
  const m = nuevo();
  const r = val(m, [H,
    ['101199', 'SUSANA', '30%', '', ''],            // existía 24 % → cambia
    ['101206', 'JUAN', '0.36', '', ''],             // igual
    ['999001', 'CLIENTE NUEVO', '28', STP, 'a@x.mx, b@x.mx'],   // alta de tasa y de contacto
    ['101173', 'CONSTRUCTORA', '', STP2, ''],       // cambia solo la STP
    ['999002', 'MAL', '', '123', 'a@x.mx']]);
  assert.ok(r.ok, r.error); const s = r.resumen;
  assert.strictEqual(s.filas, 5); assert.strictEqual(s.cambian, 2); assert.strictEqual(s.nuevas, 1); assert.strictEqual(s.sinCambios, 1); assert.strictEqual(s.conError, 1);
  const c = r.cambios.find(x => x.linea === '101199'); assert.strictEqual(c.cambios[0].antes, 0.24); assert.strictEqual(c.cambios[0].despues, 0.3);
  assert.ok(/18 dígitos/.test(r.errores[0].errores[0]));
});
t('valida tasa, STP, correos, líneas repetidas y filas vacías', () => {
  const m = nuevo();
  const r = val(m, [H,
    ['101199', '', 'abc', '', ''],
    ['101206', '', '', '6.4618015311E+17', ''],
    ['101173', '', '', '', 'no-es-correo'],
    ['101177', '', '200%', '', ''],
    ['101199', '', '10%', '', ''],
    ['', '', '10%', '', ''],
    ['101200', '', '', '', ''],
    ['', '', '', '', '']]);
  const msgs = r.errores.map(e => e.errores.join(' ')).join(' | ');
  assert.strictEqual(r.resumen.filas, 7);   // la fila totalmente vacía no cuenta
  assert.ok(/no es un número/.test(msgs) && /número científico/.test(msgs) && /Correo no válido/.test(msgs) && /no es válida/.test(msgs) && /ya aparece en la fila/.test(msgs) && /Falta el número de línea/.test(msgs), msgs);
  // una línea sin ningún dato (p. ej. no estaba en el Maestro) no es un error: se avisa y no se cambia
  assert.ok(!/no trae tasa/.test(msgs) && r.resumen.sinCambios === 1 && r.ignoradas.some(x => /1 línea viene sin tasa, cuenta STP ni correo/.test(x)), JSON.stringify([r.resumen, r.ignoradas]));
});
t('una línea nueva de correos necesita correo y STP los dos', () => {
  const r = val(nuevo(), [H, ['999003', 'N', '', STP, '']]); assert.strictEqual(r.resumen.conError, 1); assert.ok(/hacen falta el correo y la cuenta STP/.test(r.errores[0].errores[0]));
});
t('la tasa acepta 36, 36%, 0.36 y 36,5%', () => {
  const m = nuevo(); const r = val(m, [H, ['101199', '', '36', '', ''], ['101206', '', '36.5%', '', ''], ['101177', '', '0.25', '', ''], ['101183', '', '36,5%', '', '']]);
  const v = Object.fromEntries(r.cambios.map(c => [c.linea, c.cambios[0].despues]));
  assert.strictEqual(v['101199'], 0.36); assert.strictEqual(v['101206'], 0.365); assert.strictEqual(v['101177'], 0.25); assert.strictEqual(v['101183'], 0.365);
});
t('aplicar guarda solo lo correcto, deja la STP como texto y anota cada cambio en Cambios_Catalogo', () => {
  const m = nuevo();
  const antes = m.sheets.Cambios_Catalogo.grid.length;
  const rows = [H, ['101199', '', '30%', '', ''], ['999001', 'CLIENTE NUEVO', '28', STP, 'a@x.mx; b@x.mx'], ['101173', '', '', STP2, 'z@x.mx'], ['999002', 'MAL', '', '123', 'a@x.mx'], ['101206', '', '36%', '', '']];
  const r = apl(m, rows); assert.ok(r.ok, r.error);
  assert.strictEqual(r.guardadas, 3); assert.strictEqual(r.nuevas, 1); assert.strictEqual(r.cambiadas, 2); assert.strictEqual(r.omitidas, 1);
  const T = J(m.run('Array.from(leerTasas_().entries())')); const tm = new Map(T);
  assert.strictEqual(tm.get('101199').tasa, 0.3); assert.strictEqual(tm.get('999001').tasa, 0.28); assert.strictEqual(tm.get('101206').tasa, 0.36);
  const C = new Map(J(m.run('Array.from(leerContactos_().entries())')));
  assert.strictEqual(C.get('101173').stp, STP2); assert.strictEqual(C.get('101173').correo, 'z@x.mx');
  assert.strictEqual(C.get('999001').stp, STP); assert.strictEqual(C.get('999001').correo, 'a@x.mx, b@x.mx'); assert.ok(!C.has('999002'));
  const log = m.sheets.Cambios_Catalogo.grid.slice(antes); assert.ok(log.length >= 5); assert.ok(log.every(f => f[1] && /importación|Alta/.test(f[4])), JSON.stringify(log.map(f => f[4])));
});
t('volver a importar el mismo archivo ya no tiene nada que guardar', () => {
  const m = nuevo(); const rows = [H, ['101199', '', '30%', '', '']];
  assert.ok(apl(m, rows).ok); const r2 = apl(m, rows); assert.strictEqual(r2.ok, false); assert.ok(/nada que guardar/.test(r2.error));
});
t('la cuenta STP guardada no pierde los ceros del principio', () => {
  const m = nuevo(); const stp0 = '012345678901234567';
  assert.ok(apl(m, [H, ['999010', 'CERO', '', stp0, 'a@x.mx']]).ok);
  assert.strictEqual(new Map(J(m.run('Array.from(leerContactos_().entries())'))).get('999010').stp, stp0);
});
t('un correo que parece fórmula no se guarda como fórmula', () => {
  const m = nuevo(); const r = val(m, [H, ['999011', '=HYPERLINK("x")', '', STP, 'a@x.mx']]); assert.ok(r.ok);
  assert.ok(apl(m, [H, ['999011', '=HYPERLINK("x")', '', STP, 'a@x.mx']]).ok);
  const fila = m.sheets.Correos.grid.find(f => f[1] === 999011); assert.ok(!/^=/.test(String(fila[2])), String(fila[2]));
});
t('Coordinación importa correos y STP pero no tasas; se lo dice', () => {
  const m = nuevo({ usuario: 'coord@cualli.mx' }); m.run("leerUsuarios_ = function () { return [{ fila: 2, email: 'coord@cualli.mx', nombre: '', rol: 'COORDINADORA', activo: true }]; }");
  const r = val(m, [H, ['101199', '', '30%', STP2, 'z@x.mx']]); assert.ok(r.ok, r.error);
  assert.ok(r.ignoradas.some(x => /Tasa/.test(x))); assert.ok(r.cambios[0].cambios.every(c => c.campo !== 'Tasa'));
});
t('Cobranza (solo consulta) no puede importar nada', () => {
  const m = nuevo({ usuario: 'cobra@cualli.mx' }); m.run("leerUsuarios_ = function () { return [{ fila: 2, email: 'cobra@cualli.mx', nombre: '', rol: 'COBRANZA', activo: true }]; }");
  assert.strictEqual(val(m, [H, ['101199', '', '30%', '', '']]).ok, false);
  assert.strictEqual(apl(m, [H, ['101199', '', '30%', '', '']]).ok, false);
});
t('un archivo muy grande se rechaza con mensaje', () => {
  const rows = [H]; for (let i = 0; i < 5100; i++) rows.push([String(200000 + i), '', '30%', '', '']);
  const r = val(nuevo(), rows); assert.strictEqual(r.ok, false); assert.ok(/más de 5000/.test(r.error));
});
console.log(ok + ' pruebas OK');
