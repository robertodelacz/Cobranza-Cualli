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
t('vigencia: el reporte del lunes vale lun-mié y vence el jueves', () => {
  dias('1,4'); corte('2026-12-07');
  const f = d => { hoy(d); return J(m.run('calcularFrescura_(leerCorteMeta_(spreadsheet_().getSheetByName(SHEETS.CACHE_REP1)), leerCorteMeta_(spreadsheet_().getSheetByName(SHEETS.CACHE_REP9)), hoyKey_(), 1)')); };
  assert.ok(f('2026-12-07').rep1.ok && f('2026-12-09').rep1.ok && f('2026-12-09').rep9.ok);
  assert.ok(!f('2026-12-10').rep1.ok && !f('2026-12-10').rep9.ok);
});
t('vigencia: la descarga del jueves vale jue y vie (el lunes toca otra)', () => {
  corte('2026-12-10'); hoy('2026-12-11');
  const fr = J(m.run('calcularFrescura_(leerCorteMeta_(spreadsheet_().getSheetByName(SHEETS.CACHE_REP1)), leerCorteMeta_(spreadsheet_().getSheetByName(SHEETS.CACHE_REP9)), hoyKey_(), 1)'));
  assert.ok(fr.rep1.ok); assert.strictEqual(fr.rep1.max, 1); hoy('2026-12-14');
  const fr2 = J(m.run('calcularFrescura_(leerCorteMeta_(spreadsheet_().getSheetByName(SHEETS.CACHE_REP1)), leerCorteMeta_(spreadsheet_().getSheetByName(SHEETS.CACHE_REP9)), hoyKey_(), 1)'));
  assert.ok(!fr2.rep1.ok);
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
          // en fechas nominales: la fecha de vencimiento (o el fin de semana previo) que paga p debe estar en el filtro
          for (let nom = p; ; nom = addDays_(nom, -1)) { if (nom < v.nominalDesde || nom > v.nominalHasta) { fallos.push(set.join(',') + ' envío ' + s + ' nominal ' + nom + ' fuera del filtro'); break; } if (esHabil_(addDays_(nom, -1))) break; }
        });
        const c1 = { fechaKey: f }, fr = calcularFrescura_(c1, c1, s, 1);
        if (!fr.rep1.ok || !fr.rep9.ok) fallos.push(set.join(',') + ' envío ' + s + ' con reportes de ' + f + ' marcado vencido');
      }
      // el día de la siguiente descarga, el reporte anterior ya no vale
      for (let i = 1; i < cargas.length; i++) { const fr = calcularFrescura_({ fechaKey: cargas[i-1] }, { fechaKey: cargas[i-1] }, cargas[i], 1); if (fr.rep1.ok) fallos.push(set.join(',') + ' el reporte de ' + cargas[i-1] + ' sigue vigente el día de la descarga ' + cargas[i]); }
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
const ultimoChat = () => JSON.parse(m.fetches.slice(-1)[0].o.payload).text;
t('víspera: miércoles 9-dic avisa que el jueves toca, con el rango exacto, por Chat y correo', () => {
  dias('1,4'); hoy('2026-12-09'); corte('2026-12-07'); const nf = m.fetches.length, nm = m.mails.length;
  m.run('avisoVisperaDescarga()');
  assert.strictEqual(m.fetches.length, nf + 1); assert.strictEqual(m.mails.length, nm + 1);
  const p = ultimoChat(); console.log('   ' + p.split('\n').join('\n    '));
  assert.ok(p.includes('Mañana toca') && p.includes('11/12/2026') && p.includes('18/12/2026') && p.includes('sáb 12-dic') && p.includes('lun 14-dic'));
  assert.ok(m.mails.slice(-1)[0].to === 'mesa@cualli.mx' && m.mails.slice(-1)[0].subj.includes('Mañana toca'));
});
t('víspera: el viernes avisa del lunes y el martes no avisa nada', () => {
  hoy('2026-12-11'); let n = m.fetches.length; m.run('avisoVisperaDescarga()'); assert.strictEqual(m.fetches.length, n + 1);
  assert.ok(ultimoChat().includes('El lunes toca') && ultimoChat().includes('lun 14-dic'));
  hoy('2026-12-08'); n = m.fetches.length; m.run('avisoVisperaDescarga()'); assert.strictEqual(m.fetches.length, n);
});
t('mañana de descarga: avisa; si ya se cargó todo hoy, no insiste', () => {
  hoy('2026-12-10'); corte('2026-12-07'); let n = m.fetches.length; m.run('recordatorioDescarga()'); assert.strictEqual(m.fetches.length, n + 1);
  assert.ok(ultimoChat().includes('Hoy toca descargar') && ultimoChat().includes('11/12/2026'));
  corte('2026-12-10'); n = m.fetches.length; m.run('recordatorioDescarga()'); assert.strictEqual(m.fetches.length, n);
});
t('escalación: el día de la descarga sin cargar insiste; ya cargado, calla', () => {
  corte('2026-12-07'); let n = m.fetches.length; m.run('escalarDescarga()'); assert.strictEqual(m.fetches.length, n + 1); assert.ok(ultimoChat().includes('Falta cargar'));
  corte('2026-12-10'); n = m.fetches.length; m.run('escalarDescarga()'); assert.strictEqual(m.fetches.length, n);
});
t('atraso: se pasó la descarga del jueves y el viernes avisa que hoy no sale nada, con el rango para retomar', () => {
  hoy('2026-12-11'); corte('2026-12-07'); let n = m.fetches.length; m.run('recordatorioDescarga()'); assert.strictEqual(m.fetches.length, n + 1);
  const p = ultimoChat(); assert.ok(p.includes('Atraso') && p.includes('no sale ningún aviso') && p.includes('12/12/2026'), p);
  n = m.fetches.length; m.run('escalarDescarga()'); assert.strictEqual(m.fetches.length, n + 1); assert.ok(ultimoChat().includes('Siguen sin cargarse'));
});
t('un día sin descarga y con reportes vigentes: ningún mensaje', () => {
  hoy('2026-12-08'); corte('2026-12-07'); const n = m.fetches.length; m.run('recordatorioDescarga()'); m.run('escalarDescarga()'); assert.strictEqual(m.fetches.length, n);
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
