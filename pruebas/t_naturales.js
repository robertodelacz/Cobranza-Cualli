// Avisos contados en DÍAS NATURALES: aviso 1 a 5 días y aviso 2 a 1 día antes de la fecha de pago;
// si ese día cae en fin de semana o inhábil, el aviso sale el día hábil anterior (el viernes).
const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const J = o => JSON.parse(JSON.stringify(o));
const m = build({ hoy: '2026-12-10', dias: '4', conteo: 'NATURALES' });
m.run('inicializarV2()');
const hoy = k => { m.ctx.__HOY__ = k; };
m.run("cfg_().SEPARACION_MINIMA_DIAS = 1");
const dE = (p, a) => m.run(`diaDeEnvio_('${p}', ${a})`);

t('vence martes 15: aviso 1 el jueves 10 y aviso 2 el lunes 14 (el ejemplo de Roberto)', () => {
  assert.strictEqual(dE('2026-12-15', 5), '2026-12-10'); assert.strictEqual(dE('2026-12-15', 1), '2026-12-14');
});
t('vence jueves 17: el aviso 1 cae en sábado 12 → sale el viernes 11', () => { assert.strictEqual(dE('2026-12-17', 5), '2026-12-11'); assert.strictEqual(dE('2026-12-17', 1), '2026-12-16'); });
t('paga lunes 14 (vence sáb 12 o dom 13): aviso 1 miércoles 9, aviso 2 domingo 13 → viernes 11', () => {
  assert.strictEqual(m.run("siguienteHabil_('2026-12-12')"), '2026-12-14'); assert.strictEqual(m.run("siguienteHabil_('2026-12-13')"), '2026-12-14');
  assert.strictEqual(dE('2026-12-14', 5), '2026-12-09'); assert.strictEqual(dE('2026-12-14', 1), '2026-12-11');
});
t('feriados: paga lun 28-dic (25-dic inhábil): aviso 2 el domingo 27 → jueves 24', () => { assert.strictEqual(dE('2026-12-28', 1), '2026-12-24'); assert.strictEqual(dE('2026-12-28', 5), '2026-12-23'); });
t('el viernes se juntan los pagos del fin de semana siguiente; el lunes no trae aviso 1', () => {
  assert.deepStrictEqual(J(m.run("pagosDelEnvio_('2026-12-11', 5)")), ['2026-12-16', '2026-12-17', '2026-12-18']);
  assert.deepStrictEqual(J(m.run("pagosDelEnvio_('2026-12-11', 1)")), ['2026-12-14']);
  assert.deepStrictEqual(J(m.run("pagosDelEnvio_('2026-12-14', 5)")), []);
  assert.deepStrictEqual(J(m.run("pagosDelEnvio_('2026-12-10', 5)")), ['2026-12-15']);
});
t('Rep1 de la descarga del jueves 10-dic (envíos jue 10 a mié 16): vencimientos del 11/12 al 21/12', () => {
  const v = J(m.run("ventanaDescarga_('2026-12-10')"));
  assert.strictEqual(v.longitud, 5); assert.strictEqual(v.nominalDesde, '2026-12-11'); assert.strictEqual(v.nominalHasta, '2026-12-21');
});
t('Rep1 de la descarga del viernes: empieza el sábado (los que vencen en fin de semana se pagan el lunes)', () => {
  m.run("cfg_().DIAS_DESCARGA = '5'");
  const v = J(m.run("ventanaDescarga_('2026-12-11')")); assert.strictEqual(v.nominalDesde, '2026-12-12');
  m.run("cfg_().DIAS_DESCARGA = '4'");
});
t('hasta qué día cubre un Rep1 que llega al 21-dic: el miércoles 16; si llega al 18-dic: el martes 15', () => {
  assert.strictEqual(m.run("ultimoEnvioCubierto_('2026-12-21')"), '2026-12-16');
  assert.strictEqual(m.run("ultimoEnvioCubierto_('2026-12-18')"), '2026-12-15');
});
t('calendario de una cuota: vence mar 15, hoy jue 10 → aviso 1 HOY, aviso 2 lun 14', () => {
  hoy('2026-12-10'); const c = J(m.run("calendarioAvisos_('2026-12-15', habilesEntre_('2026-12-10','2026-12-15'), {}, diasAviso_(), '2026-12-10', null)"));
  assert.strictEqual(c.a1.estado, 'HOY'); assert.strictEqual(c.a1.fecha, '2026-12-10'); assert.strictEqual(c.a2.fecha, '2026-12-14'); assert.strictEqual(c.a2.estado, 'PROGRAMADO');
});
t('calendario: vence jue 17, hoy miércoles 9 → aviso 1 programado el viernes 11', () => {
  hoy('2026-12-09'); const c = J(m.run("calendarioAvisos_('2026-12-17', habilesEntre_('2026-12-09','2026-12-17'), {}, diasAviso_(), '2026-12-09', null)"));
  assert.strictEqual(c.a1.fecha, '2026-12-11'); assert.strictEqual(c.a1.estado, 'PROGRAMADO'); assert.strictEqual(c.a2.fecha, '2026-12-16');
});
t('se cargó tarde: vence mar 15 y hoy es viernes 11 → el aviso 1 sale hoy con retraso y el 2 el lunes 14', () => {
  hoy('2026-12-11'); const c = J(m.run("calendarioAvisos_('2026-12-15', habilesEntre_('2026-12-11','2026-12-15'), {}, diasAviso_(), '2026-12-11', null)"));
  assert.strictEqual(c.a1.estado, 'ATRASADO'); assert.strictEqual(c.a1.fecha, '2026-12-11'); assert.strictEqual(c.a2.fecha, '2026-12-14'); assert.strictEqual(c.a2.estado, 'PROGRAMADO');
});

// ── Propiedad, con una regla escrita aparte: todo aviso de toda cuota cae en un día cubierto por la descarga vigente ──
t('propiedad: 31 combinaciones de días × cuotas nov-2026 a feb-2027, cada aviso cae dentro del Rep1 de su descarga', () => {
  const r = J(m.run(`(function(){
    const fallos = []; let comprobados = 0;
    for (let mask = 1; mask < 32; mask++) {
      const set = [1,2,3,4,5].filter((d, i) => mask & (1 << i));
      cfg_().DIAS_DESCARGA = set.join(',');
      const cargas = diasDeDescargaEntre_('2026-11-02', '2027-02-26', set);
      const primera = cargas[0];
      for (let n = '2026-11-20'; n <= '2027-01-31'; n = addDays_(n, 1)) {            // n = fecha nominal de la cuota
        const P = siguienteHabil_(n);                                                    // fecha de pago efectiva
        [5, 1].forEach(a => {
          let S = addDays_(P, -a); while (!esHabil_(S)) S = addDays_(S, -1);             // día en que sale el aviso
          if (S < primera) return;
          let f = primera; cargas.forEach(c => { if (c <= S) f = c; });                  // descarga vigente ese día
          const v = ventanaDescarga_(f); comprobados++;
          if (n < v.nominalDesde || n > v.nominalHasta) fallos.push(set.join(',') + ' cuota ' + n + ' (paga ' + P + ') aviso ' + a + ' sale ' + S + ' con descarga ' + f + ' que filtra ' + v.nominalDesde + '..' + v.nominalHasta);
        });
      }
      cargas.forEach(f => { const v = ventanaDescarga_(f); const u = ultimoEnvioCubierto_(v.nominalHasta); const fin = sumarHabiles_(f, v.longitud - 1); if (!u || u < fin) fallos.push(set.join(',') + ' el Rep1 recomendado de ' + f + ' cubre solo hasta ' + u + ' y el ciclo llega a ' + fin); });
    }
    return { fallos: fallos.slice(0, 8), n: fallos.length, comprobados: comprobados };
  })()`));
  console.log('   comprobados:', r.comprobados); assert.strictEqual(r.n, 0, r.fallos.join('\n'));
  m.run("cfg_().DIAS_DESCARGA = '4'");
});

// ── El motor con los datos reales del libro, comparado con la regla escrita aparte ──
t('motor: acción y fecha programada de cada cuota coinciden con la regla (14 fechas de hoy)', () => {
  const r = J(m.run(`(function(){
    const fallos = []; let n = 0;
    for (let h = '2026-08-17'; h <= '2026-09-04'; h = addDays_(h, 1)) {
      if (!esHabil_(h)) continue;
      __HOY__ = h;
      const cola = calcularCola_();
      cola.items.forEach(i => {
        const P = i.fechaPago; if (i.estado === 'VENCE_HOY' || i.estado === 'VENCIDA' || i.vispera) return;
        const S = a => { let s = addDays_(P, -a); while (!esHabil_(s)) s = addDays_(s, -1); return s; };
        n++;
        if (!i.previo) {
          const toca = h >= S(5);
          if (toca && i.accion !== 'PREVENTIVO') fallos.push(h + ' ' + i.key + ' debía tocar aviso 1 y quedó ' + i.estado + '/' + i.accion);
          if (!toca && (i.accion || i.programadaPara !== S(5))) fallos.push(h + ' ' + i.key + ' el aviso 1 debía programarse para ' + S(5) + ' y dice ' + i.programadaPara + '/' + i.accion);
        } else if (!i.vispera) {
          const toca = h >= S(1);
          if (!toca && (i.accion || i.programadaPara !== S(1))) fallos.push(h + ' ' + i.key + ' el aviso 2 debía programarse para ' + S(1) + ' y dice ' + i.programadaPara);
          if (toca && i.accion !== 'VISPERA' && i.estado !== 'COMPLETA') fallos.push(h + ' ' + i.key + ' debía tocar aviso 2 y quedó ' + i.estado);
        }
      });
    }
    return { fallos: fallos.slice(0, 6), total: fallos.length, n: n };
  })()`));
  console.log('   cuotas comprobadas:', r.n); assert.ok(r.n > 50); assert.strictEqual(r.total, 0, r.fallos.join('\n'));
});
console.log('\n' + ok + ' pruebas OK');
