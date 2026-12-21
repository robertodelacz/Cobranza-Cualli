// Calendario de descargas 2026-2027 (miércoles y lunes) y arranque en producción (avisar solo lo que vence desde una fecha).
const { build } = require('./mock');
const assert = require('assert');
const fs = require('fs');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const J = o => JSON.parse(JSON.stringify(o));
const cfgFila = (m, k) => m.sheets.Config.grid.filter(r => r && String(r[0]).trim() === k);

t('migración: lunes y jueves pasa a miércoles y lunes, y se agrega el arranque del 28-dic', () => {
  const m = build({ hoy: '2026-12-21', dias: '1,4', sinArranque: true });
  const r = J(m.run('migrarCalendarioDescargas_()'));
  assert.strictEqual(r.length, 2);
  assert.strictEqual(cfgFila(m, 'DIAS_DESCARGA').length, 1);
  assert.strictEqual(cfgFila(m, 'DIAS_DESCARGA')[0][1], '3,1');
  assert.strictEqual(cfgFila(m, 'AVISOS_DESDE_VENCIMIENTO')[0][1], '2026-12-28');
  assert.deepStrictEqual(J(m.run('diasDescarga_()')), [1, 3]);
  assert.strictEqual(m.run('avisosDesdeVencimiento_()'), '2026-12-28');
  assert.strictEqual(m.run('migrarCalendarioDescargas_()'), null, 'solo corre una vez');
});
t('migración: si ya se eligieron otros días a mano, se respetan', () => {
  const m = build({ hoy: '2026-12-21', dias: '2,5', sinArranque: true });
  m.run('migrarCalendarioDescargas_()');
  assert.strictEqual(cfgFila(m, 'DIAS_DESCARGA')[0][1], '2,5');
  assert.strictEqual(cfgFila(m, 'AVISOS_DESDE_VENCIMIENTO')[0][1], '2026-12-28');
});
t('migración: no pisa una fecha de arranque ya capturada', () => {
  const m = build({ hoy: '2026-12-21', dias: '1,4', desdeVenc: '2027-01-04' });
  m.run('migrarCalendarioDescargas_()');
  assert.strictEqual(cfgFila(m, 'AVISOS_DESDE_VENCIMIENTO').length, 1);
  assert.strictEqual(cfgFila(m, 'AVISOS_DESDE_VENCIMIENTO')[0][1], '2027-01-04');
});

const esperado = JSON.parse(fs.readFileSync(__dirname + '/calendario_2026_2027.json', 'utf8'));
t('las 107 descargas del Excel Calendario_descargas_2026-2027 coinciden con la plataforma', () => {
  const m = build({ hoy: '2026-12-21', dias: '3,1', conteo: 'NATURALES' });
  m.run('inicializarV2()');
  const fechas = J(m.run("diasDeDescargaEntre_('2026-12-23', '2027-12-29', diasDescarga_())"));
  assert.deepStrictEqual(fechas, esperado.map(e => e[0]));
  const dif = [];
  esperado.forEach(e => {
    const c = J(m.run(`calendarioDescargas_('${e[0]}', 1)`))[0];
    const got = [c.fecha, c.enviosDesde, c.enviosHasta, c.ventana.nominalDesde, c.ventana.nominalHasta];
    if (JSON.stringify(got) !== JSON.stringify(e)) dif.push(e[0] + ' esperado ' + e.join(' ') + ' / plataforma ' + got.join(' '));
  });
  assert.deepStrictEqual(dif, []);
});
t('feriados en lunes recorren la descarga al martes (2-feb, 16-mar, 16-nov 2027)', () => {
  const f = esperado.map(e => e[0]);
  ['2027-02-02', '2027-03-16', '2027-11-16'].forEach(d => assert.ok(f.includes(d), d));
  ['2027-02-01', '2027-03-15', '2027-11-15'].forEach(d => assert.ok(!f.includes(d), d));
});

t('arranque: las cuotas que vencen antes de la fecha no se avisan; las demás sí', () => {
  const base = build({ hoy: '2026-08-26' }); base.run('inicializarV2()');
  const todas = J(base.run("calcularCola_({})")).items;
  const m = build({ hoy: '2026-08-26', desdeVenc: '2026-08-28' }); m.run('inicializarV2()');
  const items = J(m.run("calcularCola_({})")).items;
  assert.ok(todas.some(i => i.fechaNominal < '2026-08-28' || i.nominal < '2026-08-28'), 'la muestra trae cuotas anteriores');
  const fechaDe = i => i.fechaNominal || i.nominal;
  assert.ok(items.length > 0 && items.length < todas.length);
  assert.ok(items.every(i => fechaDe(i) >= '2026-08-28'));
  assert.strictEqual(items.length, todas.filter(i => fechaDe(i) >= '2026-08-28').length);
});

console.log(ok + ' pruebas OK');
