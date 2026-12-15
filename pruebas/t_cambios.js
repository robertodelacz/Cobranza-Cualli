// "Qué cambió": comparativo del Rep 11 contra el corte anterior, leído del histórico (sin cargas nuevas).
const { build } = require('./mock');
const assert = require('assert');
const fs = require('fs');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const REP11 = JSON.parse(fs.readFileSync(__dirname + '/rep11_muestra.json', 'utf8'));
const J = x => JSON.parse(JSON.stringify(x));
const m = build({ hoy: '2026-08-26', dias: '1,4', conteo: 'NATURALES' }); m.run('inicializarV2()');
const guardar = (rows, f) => J(m.run(`guardarRep11(${JSON.stringify(rows)}, {archivo:'r.xlsx', fechaReporte:'${f}'})`));
const COL = { contrato: 4, moneda: 7, b: [8, 9, 10, 11, 12], venc: 13, dias: 14, linea: 15 };
const head = REP11[0], datos = REP11.slice(1).filter(r => r[COL.linea]);

t('sin ningún Rep 11 guardado, avisa que no hay cortes', () => {
  const r = J(m.run(`armarCarteraVencida_('')`)); assert.ok(r.ok); assert.strictEqual(r.hayDatos, false);
});

assert.ok(guardar(REP11, '2026-08-20').ok);
t('con un solo corte no hay con qué comparar: se muestra el saldo y nada más', () => {
  const r = J(m.run(`armarCarteraVencida_('')`)); assert.ok(r.hayDatos && r.sinPrevio && r.prev === null);
  assert.ok(r.lineas.length > 0 && r.lineas.every(l => l.deltaSaldo === null && l.evento === null));
  assert.strictEqual(r.monedas.MXN.delta, null);
});

// Segundo corte: cambia un importe, sale una línea, entra una nueva, una línea con 1 día vencido y una en dólares
const lineaSale = '100977', lineaCambia = datos.find(r => r[COL.linea] !== lineaSale)[COL.linea];
const c2 = [head].concat(datos.filter(r => r[COL.linea] !== lineaSale).map(r => r.slice()));
const filaCambia = c2.find((r, i) => i && r[COL.linea] === lineaCambia); const ventesAntes = Number(String(filaCambia[COL.venc]).replace(/,/g, ''));
filaCambia[COL.venc] = (ventesAntes + 1000).toFixed(2); filaCambia[COL.b[1]] = (Number(String(filaCambia[COL.b[1]]).replace(/,/g, '')) + 1000).toFixed(2);
const nueva = datos[0].slice(); nueva[COL.contrato] = '499999999'; nueva[COL.linea] = '109999'; nueva[6] = 'CLIENTE NUEVO'; nueva[COL.venc] = '5,000.00'; nueva[COL.b[1]] = '5,000.00'; nueva[COL.dias] = '40';
const reciente = datos[0].slice(); reciente[COL.contrato] = '499999998'; reciente[COL.linea] = '109998'; reciente[6] = 'CLIENTE RECIENTE'; reciente[COL.venc] = '700.00'; reciente[COL.b[0]] = '700.00'; reciente[COL.dias] = '1';
const usd = datos[0].slice(); usd[COL.contrato] = '499999997'; usd[COL.linea] = '109997'; usd[6] = 'CLIENTE DOLARES'; usd[COL.moneda] = 'USD'; usd[COL.venc] = '2,000.00'; usd[COL.b[0]] = '2,000.00'; usd[COL.dias] = '10';
c2.push(nueva, reciente, usd);
assert.ok(guardar(c2, '2026-08-27').ok);

const R = J(m.run(`armarCarteraVencida_('')`));
const prevSaldoMXN = R.monedas.MXN.saldoPrevio;

t('compara contra el corte anterior y lo dice', () => { assert.strictEqual(R.sel, '2026-08-27'); assert.strictEqual(R.prev, '2026-08-20'); assert.strictEqual(R.sinPrevio, false); assert.deepStrictEqual(R.cortes, ['2026-08-27', '2026-08-20']); });
t('la línea que dejó de aparecer sale como "ya no aparece" con el saldo que tenía', () => {
  const s = R.salidas.find(x => x.linea === lineaSale); assert.ok(s, 'no salió'); assert.strictEqual(s.motivo, 'NO_APARECE'); assert.ok(s.saldoPrevio > 0);
  assert.ok(!R.lineas.some(l => l.linea === lineaSale));
});
t('la línea nueva entra marcada como nueva y su cambio es todo su saldo', () => {
  const l = R.lineas.find(x => x.linea === '109999'); assert.ok(l); assert.strictEqual(l.evento, 'NUEVA'); assert.strictEqual(l.saldo, 5000); assert.strictEqual(l.deltaSaldo, 5000); assert.strictEqual(l.componentes.nuevos.monto, 5000);
});
t('el cambio de importe de una línea que ya existía se explica como "cambio de importe"', () => {
  const l = R.lineas.find(x => x.linea === lineaCambia); assert.strictEqual(l.evento, 'PERMANECE'); assert.strictEqual(l.deltaSaldo, 1000); assert.strictEqual(l.componentes.cambioImporte.monto, 1000);
});
t('un contrato con 1 día vencido todavía no cuenta (mínimo 2 días)', () => {
  assert.ok(!R.lineas.some(l => l.linea === '109998')); assert.strictEqual(R.diasMin, 2);
});
t('el mínimo de días se puede cambiar en Configuración', () => {
  const f = m.sheets.Config.grid.find(x => x[0] === 'CARTERA_DIAS_MIN'); if (f) f[1] = 1; else m.sheets.Config.grid.push(['CARTERA_DIAS_MIN', 1, '']); m.run('invalidarConfig_()');
  const r = J(m.run(`armarCarteraVencida_('')`)); const l = r.lineas.find(x => x.linea === '109998'); assert.ok(l && l.evento === 'NUEVA', 'con mínimo 1 debe contar');
  f ? (f[1] = 2) : m.sheets.Config.grid.find(x => x[0] === 'CARTERA_DIAS_MIN')[1] = 2; m.run('invalidarConfig_()');
});
t('los componentes de cada línea suman exactamente su cambio de saldo', () => {
  assert.ok(R.lineas.every(l => l.cuadra), JSON.stringify(R.lineas.filter(l => !l.cuadra).map(l => l.linea)));
  R.lineas.forEach(l => { const s = Object.values(l.componentes).reduce((a, c) => a + c.monto, 0); assert.ok(Math.abs(s - l.deltaSaldo) < 0.005, l.linea + ' ' + s + ' vs ' + l.deltaSaldo); });
});
t('dólares y pesos van por separado (nunca se suman entre sí)', () => {
  assert.ok(R.monedas.USD && R.monedas.MXN); assert.strictEqual(R.monedas.USD.saldo, 2000); assert.strictEqual(R.monedas.USD.lineas, 1);
  const mxn = R.lineas.filter(l => l.moneda === 'MXN').reduce((a, l) => a + l.saldo, 0); assert.ok(Math.abs(mxn - R.monedas.MXN.saldo) < 0.01);
});
t('el total en pesos cuadra: saldo anterior + cambios − lo que salió = saldo actual', () => {
  const mx = R.monedas.MXN; const cambios = R.lineas.filter(l => l.moneda === 'MXN').reduce((a, l) => a + l.deltaSaldo, 0);
  assert.ok(Math.abs(mx.saldoPrevio + cambios - mx.saldoSalidas - mx.saldo) < 0.01, [mx.saldoPrevio, cambios, mx.saldoSalidas, mx.saldo].join(' '));
  assert.ok(Math.abs(mx.delta - (mx.saldo - mx.saldoPrevio)) < 0.01);
});
t('se puede elegir un corte anterior (y el primero ya no tiene con qué compararse)', () => {
  const r = J(m.run(`armarCarteraVencida_('2026-08-20')`)); assert.strictEqual(r.sel, '2026-08-20'); assert.strictEqual(r.prev, null); assert.strictEqual(r.sinPrevio, true);
  assert.strictEqual(J(m.run(`armarCarteraVencida_('1999-01-01')`)).sel, '2026-08-27');
});
t('si el mismo día se carga dos veces, vale la última carga', () => {
  const c3 = c2.filter(r => r !== nueva); assert.ok(guardar(c3, '2026-08-27').ok);
  const r = J(m.run(`armarCarteraVencida_('')`)); assert.deepStrictEqual(r.cortes, ['2026-08-27', '2026-08-20']); assert.ok(!r.lineas.some(l => l.linea === '109999'));
});
t('la línea muestra lo anotado en Seguimiento (promesa de pago)', () => {
  m.run(`agregarSeguimiento_({ linea: '${lineaCambia}', cliente: 'X', tipo: 'PROMESA', fechaRef: '2026-09-01', comentario: 'prometió' }, 'a@cualli.mx')`);
  const l = J(m.run(`armarCarteraVencida_('')`)).lineas.find(x => x.linea === lineaCambia); assert.strictEqual(l.gestion, 'PROMESA'); assert.strictEqual(l.promesa.fechaRef, '2026-09-01');
});
t('el rol Cobranza y cualquiera con acceso puede consultarlo; sin acceso, no', () => {
  assert.ok(J(m.run(`getCarteraVencida('')`)).ok);
  m.ctx.Session = { getActiveUser: () => ({ getEmail: () => 'desconocido@otro.com' }), getEffectiveUser: () => ({ getEmail: () => 'robertodelacruz@cualli.mx' }) }; m.run('_usuario = null');
  assert.strictEqual(J(m.run(`getCarteraVencida('')`)).ok, false);
});

// ── "No pagó" como tipo de anotación (botones de Ya atendidos)
t('se puede anotar "No pagó" y la línea queda con esa gestión', () => {
  m.ctx.Session = { getActiveUser: () => ({ getEmail: () => 'robertodelacruz@cualli.mx' }), getEffectiveUser: () => ({ getEmail: () => 'robertodelacruz@cualli.mx' }) }; m.run('_usuario = null');
  const r = J(m.run(`registrarSeguimiento({ linea: '${lineaCambia}', cliente: 'X', tipo: 'NO_PAGO', comentario: 'No alcanzó a depositar' })`)); assert.ok(r.ok, r.error);
  const s = J(m.run('armarSeguimiento_()')); const l = s.lineas.find(x => x.linea === lineaCambia);
  assert.ok(l, 'la línea debe estar en el Rep 11');
  const e = J(m.run(`estadoGestion_(leerSeguimiento_().filter(x => x.linea === '${lineaCambia}' && x.tipo !== 'PROMESA'), true, '2026-08-26')`)); assert.strictEqual(e.estado, 'NO_PAGO');
  assert.ok(s.bitacora.some(x => x.tipo === 'NO_PAGO' && x.tipoTxt === 'No pagó'));
});
console.log(ok + ' pruebas OK (con No pagó)');
