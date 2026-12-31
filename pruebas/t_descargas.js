// Calendario de descargas por día de la semana: ciclos, vigencia de reportes y recordatorios.
const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };

const m = build({ hoy: '2026-12-07', dias: '1,4' });
m.run('inicializarV2()');
const J = o => JSON.parse(JSON.stringify(o));
const dias = s => { m.run(`cfg_().DIAS_DESCARGA = ${JSON.stringify(s)}`); };
const hoy = k => { m.ctx.__HOY__ = k; };
const corte = (c1, c9) => { m.sheets.Cache_Rep1.grid[1][1] = "'" + c1 + ' 09:00:00'; m.sheets.Cache_Rep9.grid[1][1] = "'" + (c9 || c1) + ' 09:00:00'; };

t('lunes y jueves: las descargas de diciembre (el jueves 24 cubre un solo día porque el 25 es inhábil)', () => {
  dias('1,4'); const c = J(m.run("calendarioDescargas_('2026-12-07', 7)"));
  assert.deepStrictEqual(c.map(x => x.fecha), ['2026-12-07', '2026-12-10', '2026-12-14', '2026-12-17', '2026-12-21', '2026-12-24', '2026-12-28']);
  assert.deepStrictEqual(c.map(x => x.longitud), [3, 2, 3, 2, 3, 1, 3]);
});
t('ventana del lunes 7-dic: pagos del 8 al 16 y envíos lun-mié', () => {
  const v = J(m.run("ventanaDescarga_('2026-12-07')"));
  assert.strictEqual(v.pagoDesde, '2026-12-08'); assert.strictEqual(v.pagoHasta, '2026-12-16'); assert.strictEqual(v.nominalDesde, '2026-12-08'); assert.strictEqual(v.nominalHasta, '2026-12-16');
});
t('ventana del jueves 10-dic: el sábado/domingo caen dentro del Rep1 (se pagan el lunes)', () => {
  const v = J(m.run("ventanaDescarga_('2026-12-10')"));
  assert.strictEqual(v.nominalDesde, '2026-12-11'); assert.strictEqual(v.nominalHasta, '2026-12-18');
  const c = J(m.run("calendarioDescargas_('2026-12-10', 1)"))[0]; assert.strictEqual(c.incluyeInhabiles, true);
});
t('un feriado corre la descarga al siguiente día hábil y no se duplica (viernes + lunes)', () => {
  dias('1,5'); const c = J(m.run("calendarioDescargas_('2026-12-21', 4)")).map(x => x.fecha);
  assert.ok(c.includes('2026-12-28') && !c.includes('2026-12-25') && !c.includes('2027-01-01'));
  assert.strictEqual(new Set(c).size, c.length);
  dias('1,4');
});
t('estado en día de descarga (jue 10-dic)', () => {
  hoy('2026-12-10'); const e = J(m.run('estadoTanda_()'));
  assert.strictEqual(e.inicioTanda, true); assert.strictEqual(e.modo, 'semana'); assert.strictEqual(e.longitud, 2);
  assert.strictEqual(e.proxima.fecha, '2026-12-14'); assert.strictEqual(e.proxima.habilesFaltan, 2);
});
t('estado en día sin descarga (mar 8-dic): la siguiente es el jueves', () => {
  hoy('2026-12-08'); const e = J(m.run('estadoTanda_()'));
  assert.strictEqual(e.inicioTanda, false); assert.strictEqual(e.proxima.fecha, '2026-12-10'); assert.strictEqual(e.proxima.habilesFaltan, 2);
});
t('sin días elegidos vuelve la regla anterior (cada día)', () => {
  dias(''); hoy('2026-12-08'); const e = J(m.run('estadoTanda_()')); assert.strictEqual(e.modo, 'uniforme'); assert.strictEqual(e.inicioTanda, true); assert.deepStrictEqual(e.calendario, []);
  dias('1,4');
});
const FR = (c1, c9, h, cub) => J(m.run(`calcularFrescura_({fechaKey:${JSON.stringify(c1)}}, {fechaKey:${JSON.stringify(c9)}}, ${JSON.stringify(h)}, 1, ${JSON.stringify(cub)})`));
t('Rep9: solo vale el mismo día (por omisión), aunque el Rep1 siga vigente', () => {
  dias('1,4');
  assert.ok(FR('2026-12-07', '2026-12-08', '2026-12-08', '2026-12-16').rep9.ok);
  assert.ok(!FR('2026-12-07', '2026-12-07', '2026-12-08', '2026-12-16').rep9.ok);
  assert.ok(FR('2026-12-07', '2026-12-07', '2026-12-08', '2026-12-16').rep1.ok);
});
t('Rep1: vale hasta donde llegue lo cargado; el del lunes (hasta el 16) cubre lun-mié y vence el jueves', () => {
  const f = d => FR('2026-12-07', d, d, '2026-12-16').rep1;
  assert.ok(f('2026-12-07').ok && f('2026-12-08').ok && f('2026-12-09').ok); assert.ok(!f('2026-12-10').ok);
  assert.strictEqual(f('2026-12-07').hasta, '2026-12-09');
});
t('Rep1: si bajas más rango (todo diciembre) vale más días, sin importar los días de la semana', () => {
  const f = d => FR('2026-12-07', d, d, '2026-12-31').rep1;
  assert.ok(f('2026-12-17').ok && f('2026-12-23').ok); assert.ok(!f('2026-12-24').ok); // el 24 ya necesita pagos del 4-ene (1-ene inhábil)
});
t('Rep1: sin nada cargado no vale; el tope MAX_EDAD_REP1 (si se llena) también aplica', () => {
  assert.ok(!FR(null, '2026-12-08', '2026-12-08', null).rep1.ok);
  m.run("cfg_().MAX_EDAD_REP1_DIAS_HABILES = '1'");
  assert.ok(!FR('2026-12-07', '2026-12-09', '2026-12-09', '2026-12-31').rep1.ok);
  m.run("cfg_().MAX_EDAD_REP1_DIAS_HABILES = ''");
});

// ── Propiedad: con cualquier combinación de días, todo aviso de todo día de envío cae dentro de la ventana que se descargó ──
t('propiedad: 31 combinaciones de días × nov-2026 a feb-2027, el aviso 1 y el 2 siempre quedan cubiertos y vigentes', () => {
  const res = m.run(`(function(){
    const fallos = []; let comprobados = 0;
    for (let mask = 1; mask < 32; mask++) {
      const set = [1,2,3,4,5].filter((d, i) => mask & (1 << i));
      cfg_().DIAS_DESCARGA = set.join(',');
      const inicio = '2026-11-02', fin = '2027-02-26';
      const cargas = diasDeDescargaEntre_(inicio, fin, set);
      for (let s = cargas[0]; s <= fin; s = addDays_(s, 1)) {
        if (!esHabil_(s)) continue;
        let f = cargas[0]; cargas.forEach(c => { if (c <= s) f = c; });
        const v = ventanaDescarga_(f);
        const a1 = sumarHabiles_(s, 5), a2 = sumarHabiles_(s, 1);
        [['a1', a1], ['a2', a2]].forEach(([n, p]) => {
          comprobados++;
          if (p < v.pagoDesde || p > v.pagoHasta) fallos.push(set.join(',') + ' envío ' + s + ' ' + n + ' paga ' + p + ' fuera de ' + v.pagoDesde + '..' + v.pagoHasta);
          for (let nom = p; ; nom = addDays_(nom, -1)) { if (nom < v.nominalDesde || nom > v.nominalHasta) { fallos.push(set.join(',') + ' envío ' + s + ' nominal ' + nom + ' fuera del filtro'); break; } if (esHabil_(addDays_(nom, -1))) break; }
        });
        // si el Rep1 se baja con el rango recomendado, y el Rep9 del día, ambos valen ese día
        const fr = calcularFrescura_({ fechaKey: f }, { fechaKey: s }, s, 1, v.nominalHasta);
        if (!fr.rep1.ok || !fr.rep9.ok) fallos.push(set.join(',') + ' envío ' + s + ' con Rep1 de ' + f + ' marcado vencido');
      }
      // el día de la siguiente descarga, el Rep1 recomendado de la anterior ya no alcanza
      for (let i = 1; i < cargas.length; i++) { const fr = calcularFrescura_({ fechaKey: cargas[i-1] }, { fechaKey: cargas[i] }, cargas[i], 1, ventanaDescarga_(cargas[i-1]).nominalHasta); if (fr.rep1.ok) fallos.push(set.join(',') + ' el Rep1 de ' + cargas[i-1] + ' sigue vigente el día de la descarga ' + cargas[i]); }
    }
    return { fallos: fallos.slice(0, 8), n: fallos.length, comprobados: comprobados };
  })()`);
  const r = J(res); console.log('   comprobados:', r.comprobados);
  assert.strictEqual(r.n, 0, r.fallos.join('\n'));
  dias('1,4');
});

// ── Recordatorios ──
m.run(`guardarWebhookChat('https://chat.googleapis.com/v1/spaces/AAA/messages?key=k&token=t')`);
m.run("cfg_().NOTIFICAR_A = 'mesa@cualli.mx'");
m.run("var __CUBRE = null; maxFechaRep1_ = function () { return __CUBRE; };");
const cubre = k => m.run(`__CUBRE = ${JSON.stringify(k)}`);
const ultimoChat = () => ((p => p.fallbackText || p.text)(JSON.parse(m.fetches.slice(-1)[0].o.payload)));
const nuevos = f => { const n = m.fetches.length; f(); return m.fetches.length - n; };
t('mañana con todo vencido (lunes 7): pide Rep1 con su rango y Rep9 de hoy', () => {
  dias('1,4'); hoy('2026-12-07'); corte('2026-12-04'); cubre(null);
  assert.strictEqual(nuevos(() => m.run('recordatorioDescarga()')), 1);
  const p = ultimoChat(); console.log('   ' + p.split('\n').join('\n    '));
  assert.ok(p.includes('Hoy toca descargar el Rep1 y el Rep9') && p.includes('08/12/2026') && p.includes('16/12/2026') && p.includes('Rep9'));
  assert.ok(m.mails.slice(-1)[0].to === 'mesa@cualli.mx');
});
t('martes con Rep1 vigente: solo recuerda el Rep9 de hoy; si ya lo cargaste, calla', () => {
  hoy('2026-12-08'); cubre('2026-12-16'); m.sheets.Cache_Rep1.grid[1][1] = "'2026-12-07 09:00:00"; m.sheets.Cache_Rep9.grid[1][1] = "'2026-12-07 09:00:00";
  assert.strictEqual(nuevos(() => m.run('recordatorioDescarga()')), 1);
  assert.ok(ultimoChat().includes('Hoy toca descargar el Rep9') && !ultimoChat().includes('Filtra'));
  m.sheets.Cache_Rep9.grid[1][1] = "'2026-12-08 09:00:00";
  assert.strictEqual(nuevos(() => { m.run('recordatorioDescarga()'); m.run('escalarDescarga()'); }), 0);
});
t('escalación: Rep9 sin cargar a las 9 insiste, y dice que no sale ningún aviso', () => {
  m.sheets.Cache_Rep9.grid[1][1] = "'2026-12-07 09:00:00";
  assert.strictEqual(nuevos(() => m.run('escalarDescarga()')), 1); assert.ok(ultimoChat().includes('*Rep9* — corte de hoy') && !ultimoChat().includes('Fecha Vencimiento del'));
});
t('víspera: miércoles 9 avisa que el jueves el Rep1 ya no cubre; trae rango, fin de semana y por qué', () => {
  hoy('2026-12-09'); cubre('2026-12-16'); const nm = m.mails.length;
  assert.strictEqual(nuevos(() => m.run('avisoVisperaDescarga()')), 1); assert.strictEqual(m.mails.length, nm + 1);
  const p = ultimoChat(); console.log('   ' + p.split('\n').join('\n    '));
  assert.ok(p.includes('Mañana toca') && p.includes('11/12/2026') && p.includes('18/12/2026') && p.includes('sáb 12-dic') && p.includes('lun 14-dic'));
});
t('víspera: si bajaste más rango (todo diciembre) no avisa; el viernes avisa del lunes si no alcanza', () => {
  hoy('2026-12-09'); cubre('2026-12-31'); assert.strictEqual(nuevos(() => m.run('avisoVisperaDescarga()')), 0);
  hoy('2026-12-11'); cubre('2026-12-16'); assert.strictEqual(nuevos(() => m.run('avisoVisperaDescarga()')), 1); assert.ok(ultimoChat().includes('El lunes toca'));
});
t('día de descarga del Rep1 (jueves 10) sin cargar: recuerda y escala', () => {
  hoy('2026-12-10'); cubre('2026-12-16'); m.sheets.Cache_Rep9.grid[1][1] = "'2026-12-10 09:00:00";
  assert.strictEqual(nuevos(() => m.run('recordatorioDescarga()')), 1); assert.ok(ultimoChat().includes('Hoy toca descargar el Rep1') && ultimoChat().includes('11/12/2026'));
  assert.strictEqual(nuevos(() => m.run('escalarDescarga()')), 1); assert.ok(ultimoChat().includes('Rep1') && !ultimoChat().includes('Rep9 con corte'));
});
t('atraso: el viernes 11 (no era día de descarga) con el Rep1 vencido avisa que no sale ningún aviso', () => {
  hoy('2026-12-11'); cubre('2026-12-16'); m.sheets.Cache_Rep9.grid[1][1] = "'2026-12-11 09:00:00";
  assert.strictEqual(nuevos(() => m.run('recordatorioDescarga()')), 1); const p = ultimoChat(); assert.ok(p.includes('Atraso') && p.includes('11/12/2026') && p.includes('18/12/2026'), p);
});
t('miércoles 16 (lunes y jueves) con el Rep1 sin cargar: el filtro es el de la descarga del lunes 14, como en la hoja del calendario', () => {
  m.run("cfg_().CONTEO_DIAS_AVISO = 'NATURALES'"); hoy('2026-12-16'); cubre(null);
  const e = m.plain(m.run('estadoTanda_()'));
  assert.strictEqual(e.inicioTanda, false);
  assert.strictEqual(e.descargaDeRef, '2026-12-14');
  assert.deepStrictEqual([e.ventana.nominalDesde, e.ventana.nominalHasta], ['2026-12-15', '2026-12-21']);
  hoy('2026-12-17'); const j = m.plain(m.run('estadoTanda_()'));
  assert.deepStrictEqual([j.ventana.nominalDesde, j.ventana.nominalHasta], ['2026-12-18', '2026-12-25']);
  m.run("cfg_().CONTEO_DIAS_AVISO = 'HABILES'");
});
t('Rep1 cargado de todo el mes: el jueves 10 solo falta el Rep9 (no insiste con el Rep1)', () => {
  hoy('2026-12-10'); cubre('2026-12-31'); m.sheets.Cache_Rep9.grid[1][1] = "'2026-12-09 09:00:00";
  assert.strictEqual(nuevos(() => m.run('recordatorioDescarga()')), 1); assert.ok(ultimoChat().includes('Hoy toca descargar el Rep9') && !ultimoChat().includes('Filtra'));
});
t('fin de semana y feriado: no hay recordatorios', () => {
  hoy('2026-12-12'); cubre(null); assert.strictEqual(nuevos(() => { m.run('recordatorioDescarga()'); m.run('escalarDescarga()'); m.run('avisoVisperaDescarga()'); }), 0);
});
t('instalar triggers incluye la víspera con su hora', () => {
  const r = J(m.run('instalarTriggers()')); assert.ok(r.triggers.some(x => x === 'avisoVisperaDescarga ~16:05'), r.triggers.join());
});
t('configuración: DIAS_DESCARGA valida y se guarda desde la pantalla', () => {
  const ok1 = J(m.run("setConfig('DIAS_DESCARGA', '1,3,5')")); assert.ok(ok1.ok, ok1.error);
  assert.strictEqual(J(m.run("setConfig('DIAS_DESCARGA', '1,7')")).ok, false);
  assert.strictEqual(J(m.run("setConfig('DIAS_DESCARGA', 'xx')")).ok, false);
  assert.ok(J(m.run("setConfig('DIAS_DESCARGA', '')")).ok);
});
console.log('\n' + ok + ' pruebas OK');
if (process.env.DUMP_CARDS) { const fs_ = require('fs'); const out = (typeof m !== 'undefined' && m.fetches ? m.fetches : []).map(x => { try { return JSON.parse(x.o.payload); } catch (e) { return null; } }).filter(p => p && p.cardsV2); fs_.appendFileSync(process.env.DUMP_CARDS, out.map(p => JSON.stringify(p)).join('\n') + '\n'); }
