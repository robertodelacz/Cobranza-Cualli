const { build } = require('./mock');
const assert = require('assert'); const fs = require('fs');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };

const m = build({ hoy: '' });
const maestro = JSON.parse(fs.readFileSync('maestro.json'));
const g9 = maestro.Cache_Rep9;
const toIso = v => (v && v.w) ? v.w.slice(0, 10) + 'T12:00:00' : v;
const rows9 = [g9[3]].concat(g9.slice(4).filter(f => f[0]).map(f => f.map(toIso)));
const lineas = rows9.slice(1).length;

// 1. Instalación: se crean las hojas del histórico y se siembran con lo ya cargado
const r = m.plain(m.run('inicializarV2()'));
t('inicializarV2 crea Hist_Rep9 y Hist_Rep1 con encabezados', () => {
  assert.ok(r.ok);
  assert.strictEqual(m.sheets.Hist_Rep9.grid[0][2], 'Línea'); assert.strictEqual(m.sheets.Hist_Rep1.grid[0][3], 'Línea');
});
const sembradas = m.sheets.Hist_Rep9.grid.length - 1;
console.log('   filas sembradas Rep9:', sembradas);
t('si ya había un Rep9 cargado, el histórico arranca con él (una sola vez)', () => {
  const antes = m.sheets.Hist_Rep9.grid.length;
  m.run('inicializarV2()');
  assert.strictEqual(m.sheets.Hist_Rep9.grid.length, antes);
});

// 2. Cada carga agrega su foto sin borrar las anteriores
const base = m.sheets.Hist_Rep9.grid.length;
let g = m.plain(m.run(`guardarReporte('rep9', ${JSON.stringify(rows9)}, {archivo:'Rep9.xlsx'})`));
t('guardar Rep9 agrega una fila por línea al histórico', () => { assert.ok(g.ok, g.error); assert.strictEqual(m.sheets.Hist_Rep9.grid.length - base, lineas); });
t('las filas del histórico llevan el corte, la fecha y el saldo total', () => {
  const f = m.sheets.Hist_Rep9.grid[m.sheets.Hist_Rep9.grid.length - 1];
  assert.strictEqual(f[0], g.corteId); assert.ok(/^\d{4}-\d{2}-\d{2}$/.test(String(f[1]).replace(/^'/, ''))); assert.ok(Number(f[14]) >= 0);
});
g = m.plain(m.run(`guardarReporte('rep9', ${JSON.stringify(rows9)}, {archivo:'Rep9b.xlsx'})`));
t('una segunda carga NO borra la primera', () => assert.strictEqual(m.sheets.Hist_Rep9.grid.length - base, lineas * 2));
t('el caché sigue guardando solo el último Rep9', () => assert.strictEqual(m.sheets.Cache_Rep9.grid.slice(4).filter(f => f[0]).length, lineas));

// 3. Historial por línea: una foto por día, la última del día
const lin = String(rows9[1][0]).replace(/\D/g, '');
const h = m.plain(m.run(`historialSaldosLinea_('${lin}', 40)`));
const hoyK = m.run("Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd')");
t('historial de una línea: un renglón por día aunque haya varias cargas ese día', () => { const hoyN = h.filter(x => x.fecha === hoyK); assert.strictEqual(hoyN.length, 1); assert.strictEqual(hoyN[0].corte, g.corteId); });
const nHist = h.length;
t('historial con varios días calcula el cambio contra el día anterior', () => {
  const sh = m.sheets.Hist_Rep9, fila = sh.grid.find((f, i) => i > 0 && String(f[2]) === lin);
  const ayer = fila.slice(); ayer[0] = 'R9-AYER'; ayer[1] = '2026-01-01'; ayer[14] = Number(fila[14]) + 1000;
  sh.grid.push(ayer);
  const x = m.plain(m.run(`historialSaldosLinea_('${lin}', 40)`));
  assert.strictEqual(x.length, nHist + 1); assert.strictEqual(x[0].fecha, '2026-01-01'); assert.strictEqual(x[0].cambio, null); assert.strictEqual(x[1].cambio, -1000 + 0 * 0);
});
t('la ficha del cliente trae el historial', () => { const f = m.plain(m.run(`armarFichaCliente_('${lin}')`)); assert.ok(f.ok); assert.ok(Array.isArray(f.historial) && f.historial.length === nHist + 1); });

// 4. Rep1: cada archivo deja las cuotas que traía
const e = m.plain(m.run('estadoTanda_()'));
const real1 = maestro.Cache_Rep1.slice(4).filter(f => f[1]);
const fechas = []; for (let k = e.ventana.nominalDesde; k <= e.ventana.nominalHasta; k = m.run(`addDays_('${k}',1)`)) fechas.push(k);
const rows1 = [['Reporte de vencimientos'], ['Fecha Vencimiento', 'Linea de Crédito', 'Nombre de Cliente', 'Capital', 'Interés', 'Otros', 'IVA', 'Importe', 'Moneda']]
  .concat(real1.map((f, i) => [fechas[i % fechas.length] + 'T12:00:00', f[1], f[2], f[3], f[4], f[5], f[6], f[7], f[8]]));
const b1 = m.sheets.Hist_Rep1.grid.length;
const g1 = m.plain(m.run(`guardarReporte('rep1', ${JSON.stringify(rows1)}, {archivo:'Rep1.xlsx', rangoDesde:'${e.ventana.nominalDesde}', rangoHasta:'${e.ventana.nominalHasta}'})`));
t('guardar Rep1 agrega las cuotas del archivo al histórico', () => { assert.ok(g1.ok, g1.error); assert.strictEqual(m.sheets.Hist_Rep1.grid.length - b1, g1.filas); });

// 5. Si el histórico falla, la carga no se frena
t('si el histórico falla, la carga se guarda igual', () => {
  m.ctx.__rompe__ = true; m.run("(function(){ const orig = asegurarHistorico_; asegurarHistorico_ = function(){ throw new Error('sin permiso'); }; globalThis.__orig = orig; })()");
  const x = m.plain(m.run(`guardarReporte('rep9', ${JSON.stringify(rows9)}, {archivo:'Rep9c.xlsx'})`));
  m.run('asegurarHistorico_ = globalThis.__orig');
  assert.ok(x.ok, x.error);
});

// 6. Protección y respaldo incluyen el histórico
t('las hojas del histórico están en protección y respaldo', () => {
  assert.ok(m.run('HOJAS_CRITICAS()').includes('Hist_Rep9') && m.run('HOJAS_RESPALDO()').includes('Hist_Rep1'));
});
console.log(ok + ' ok');
