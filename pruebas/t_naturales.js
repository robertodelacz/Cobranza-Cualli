// Avisos contados en DÍAS NATURALES: aviso 1 a 5 días y aviso 2 a 1 día antes de la fecha de pago.
// Se cuentan desde la fecha de VENCIMIENTO (nominal). El aviso sale ESE día exacto, aunque sea sábado, domingo o inhábil
// (envío automático con los reportes del último día hábil); si vence en fin de semana, se avisa el día antes de su fecha y paga el lunes.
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
t('vence jueves 17 y viernes 18: el aviso 1 sale el sábado 12 y el domingo 13 (no se adelanta al viernes)', () => {
  assert.strictEqual(dE('2026-12-17', 5), '2026-12-12'); assert.strictEqual(dE('2026-12-17', 1), '2026-12-16');
  assert.strictEqual(dE('2026-12-18', 5), '2026-12-13'); assert.strictEqual(dE('2026-12-18', 1), '2026-12-17');
});
t('vence domingo 13: aviso 2 el sábado 12; vence sábado 12: aviso 2 el viernes 11; en los dos casos paga el lunes 14 (respuesta de Roberto)', () => {
  assert.strictEqual(m.run("siguienteHabil_('2026-12-12')"), '2026-12-14'); assert.strictEqual(m.run("siguienteHabil_('2026-12-13')"), '2026-12-14');
  assert.strictEqual(dE('2026-12-13', 1), '2026-12-12'); assert.strictEqual(dE('2026-12-12', 1), '2026-12-11');
  assert.strictEqual(dE('2026-12-13', 5), '2026-12-08'); assert.strictEqual(dE('2026-12-12', 5), '2026-12-07');
  assert.strictEqual(dE('2026-12-14', 1), '2026-12-13');                                             // vence lunes: aviso 2 el domingo
});
t('feriados: vence vie 25-dic (inhábil, paga lun 28): aviso 2 el jueves 24; vence lun 28: aviso 2 el domingo 27', () => { assert.strictEqual(dE('2026-12-25', 1), '2026-12-24'); assert.strictEqual(dE('2026-12-28', 1), '2026-12-27'); });
t('qué vencimientos avisa cada día natural: todos los días salen aviso 1 y aviso 2 (e + 5 y e + 1)', () => {
  const P = (e, a) => J(m.run(`pagosDelEnvio_('${e}', ${a})`));
  assert.deepStrictEqual(P('2026-12-11', 5), ['2026-12-16']); assert.deepStrictEqual(P('2026-12-11', 1), ['2026-12-12']);   // el viernes ya avisa al que vence el sábado
  assert.deepStrictEqual(P('2026-12-12', 5), ['2026-12-17']); assert.deepStrictEqual(P('2026-12-12', 1), ['2026-12-13']);   // el sábado, al del domingo
  assert.deepStrictEqual(P('2026-12-13', 5), ['2026-12-18']); assert.deepStrictEqual(P('2026-12-13', 1), ['2026-12-14']);
  assert.deepStrictEqual(P('2026-12-14', 5), ['2026-12-19']);                                                                // vence sábado 19: aviso 1 el lunes 14
});
t('Rep1 de la descarga del jueves 10-dic (solo jueves: envíos jue 10 a mié 16): vencimientos del 11/12 al 21/12 (sin recortar el fin de semana)', () => {
  const v = J(m.run("ventanaDescarga_('2026-12-10')"));
  assert.strictEqual(v.longitud, 5); assert.strictEqual(v.nominalDesde, '2026-12-11'); assert.strictEqual(v.nominalHasta, '2026-12-21');
  assert.deepStrictEqual(v.dias.map(d => d.envio), ['2026-12-10', '2026-12-11', '2026-12-12', '2026-12-13', '2026-12-14', '2026-12-15', '2026-12-16']);
  const sab = v.dias.find(d => d.envio === '2026-12-12'); assert.deepStrictEqual(sab.aviso1Pagos, ['2026-12-17']); assert.deepStrictEqual(sab.aviso2Pagos, ['2026-12-13']);
});
t('Rep1 del viernes 11 (lunes y viernes): cubre sábado y domingo, y se filtra del 12/12 al 18/12', () => {
  m.run("cfg_().DIAS_DESCARGA = '1,5'");
  const v = J(m.run("ventanaDescarga_('2026-12-11')"));
  assert.strictEqual(v.nominalDesde, '2026-12-12'); assert.strictEqual(v.nominalHasta, '2026-12-18');
  assert.deepStrictEqual(v.dias.map(d => d.envio), ['2026-12-11', '2026-12-12', '2026-12-13']);
  assert.strictEqual(m.run("ultimoEnvioCiclo_('2026-12-11', 1)"), '2026-12-13');
  const c = J(m.run("calendarioDescargas_('2026-12-11', 1)"))[0]; assert.strictEqual(c.enviosHasta, '2026-12-13');
  m.run("cfg_().DIAS_DESCARGA = '4'");
});
t('hasta qué día cubre un Rep1 (envío = último vencimiento − 5): al 21-dic → miércoles 16; al 18-dic → domingo 13; al 17-dic → sábado 12', () => {
  assert.strictEqual(m.run("ultimoEnvioCubierto_('2026-12-21')"), '2026-12-16');
  assert.strictEqual(m.run("ultimoEnvioCubierto_('2026-12-18')"), '2026-12-13');
  assert.strictEqual(m.run("ultimoEnvioCubierto_('2026-12-17')"), '2026-12-12');
});
t('vigencia del Rep1 en sábado y domingo: el del viernes con rango hasta el 18 sirve el sábado 12 y el domingo 13; el Rep9 del viernes también', () => {
  const fr = (h, cubre) => J(m.run(`calcularFrescura_({fechaKey:'2026-12-11'}, {fechaKey:'2026-12-11'}, '${h}', 1, '${cubre}')`));
  ['2026-12-11', '2026-12-12', '2026-12-13'].forEach(h => { const f = fr(h, '2026-12-18'); assert.strictEqual(f.rep1.ok, true, h); assert.strictEqual(f.rep9.ok, true, h); });
  assert.strictEqual(fr('2026-12-14', '2026-12-18').rep9.ok, false);            // el lunes sí hay que bajar el Rep9
  assert.strictEqual(fr('2026-12-13', '2026-12-16').rep1.ok, false);            // un Rep1 que solo llega al 16 no alcanza para el aviso del domingo (pago 18)
  assert.strictEqual(fr('2026-12-12', '2026-12-16').rep1.ok, false);
});
t('hasta cuándo hay que tener cargado el Rep1: el viernes debe alcanzar para el domingo; antes de un feriado también', () => {
  assert.strictEqual(m.run("envioObligatorioHasta_('2026-12-11')"), '2026-12-13'); assert.strictEqual(m.run("envioObligatorioHasta_('2026-12-10')"), '2026-12-10');
  assert.strictEqual(m.run("envioObligatorioHasta_('2026-12-24')"), '2026-12-27'); assert.strictEqual(m.run("envioObligatorioHasta_('2026-12-23')"), '2026-12-23');
});
t('calendario de una cuota: vence mar 15, hoy jue 10 → aviso 1 HOY, aviso 2 lun 14', () => {
  hoy('2026-12-10'); const c = J(m.run("calendarioAvisos_('2026-12-15', habilesEntre_('2026-12-10','2026-12-15'), {}, diasAviso_(), '2026-12-10', null)"));
  assert.strictEqual(c.a1.estado, 'HOY'); assert.strictEqual(c.a1.fecha, '2026-12-10'); assert.strictEqual(c.a2.fecha, '2026-12-14'); assert.strictEqual(c.a2.estado, 'PROGRAMADO');
});
t('calendario: vence jue 17, hoy miércoles 9 → aviso 1 programado el sábado 12; vence vie 18 → domingo 13', () => {
  hoy('2026-12-09'); const c = J(m.run("calendarioAvisos_('2026-12-17', habilesEntre_('2026-12-09','2026-12-17'), {}, diasAviso_(), '2026-12-09', null)"));
  assert.strictEqual(c.a1.fecha, '2026-12-12'); assert.strictEqual(c.a1.estado, 'PROGRAMADO'); assert.strictEqual(c.a2.fecha, '2026-12-16');
  const d = J(m.run("calendarioAvisos_('2026-12-18', habilesEntre_('2026-12-09','2026-12-18'), {}, diasAviso_(), '2026-12-09', null)")); assert.strictEqual(d.a1.fecha, '2026-12-13');
});
t('el sábado 12 el aviso del jueves 17 es de HOY (no hay que esperar al lunes)', () => {
  hoy('2026-12-12'); const c = J(m.run("calendarioAvisos_('2026-12-17', habilesEntre_('2026-12-12','2026-12-17'), {}, diasAviso_(), '2026-12-12', null)"));
  assert.strictEqual(c.a1.estado, 'HOY'); assert.strictEqual(c.a1.fecha, '2026-12-12');
});
t('se cargó tarde: vence mar 15 y hoy es viernes 11 → el aviso 1 sale hoy con retraso y el 2 el lunes 14', () => {
  hoy('2026-12-11'); const c = J(m.run("calendarioAvisos_('2026-12-15', habilesEntre_('2026-12-11','2026-12-15'), {}, diasAviso_(), '2026-12-11', null)"));
  assert.strictEqual(c.a1.estado, 'ATRASADO'); assert.strictEqual(c.a1.fecha, '2026-12-11'); assert.strictEqual(c.a2.fecha, '2026-12-14'); assert.strictEqual(c.a2.estado, 'PROGRAMADO');
});

t('calendario: vence domingo 13 (paga lunes 14), hoy jueves 10 → aviso 2 el sábado 12; vence sábado 12 → aviso 2 el viernes 11', () => {
  hoy('2026-12-10');
  const c = J(m.run("calendarioAvisos_('2026-12-13', habilesEntre_('2026-12-10','2026-12-14'), {}, diasAviso_(), '2026-12-10', null)")); assert.strictEqual(c.a2.fecha, '2026-12-12'); assert.strictEqual(c.a1.previsto, '2026-12-08'); assert.strictEqual(c.a1.estado, 'ATRASADO');
  const d = J(m.run("calendarioAvisos_('2026-12-12', habilesEntre_('2026-12-10','2026-12-14'), {}, diasAviso_(), '2026-12-10', null)")); assert.strictEqual(d.a2.fecha, '2026-12-11');
});
t('el aviso 2 siempre sale un día antes: solo se omite si el aviso 1 salió ese mismo día (se cargó el día anterior al vencimiento)', () => {
  hoy('2026-12-14');
  const sinSep = J(m.run("calendarioAvisos_('2026-12-15', habilesEntre_('2026-12-14','2026-12-15'), { previo: { fechaKey: '2026-12-11' } }, diasAviso_(), '2026-12-14', null)"));
  assert.strictEqual(sinSep.a2.estado, 'HOY');
  const mismo = J(m.run("calendarioAvisos_('2026-12-15', habilesEntre_('2026-12-14','2026-12-15'), { previo: { fechaKey: '2026-12-14' } }, diasAviso_(), '2026-12-14', null)"));
  assert.strictEqual(mismo.a2.estado, 'OMITIDO');
  // aunque en la hoja quede SEPARACION_MINIMA_DIAS = 2 (regla de días hábiles), con días naturales no estorba
  m.run("cfg_().SEPARACION_MINIMA_DIAS = 2");
  const dosDias = J(m.run("calendarioAvisos_('2026-12-15', habilesEntre_('2026-12-14','2026-12-15'), { previo: { fechaKey: '2026-12-13' } }, diasAviso_(), '2026-12-14', null)"));
  assert.strictEqual(dosDias.a2.estado, 'HOY'); m.run("cfg_().SEPARACION_MINIMA_DIAS = 1");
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
          const S = addDays_(n, -a);                                                         // día en que sale el aviso (natural exacto, desde el vencimiento)
          if (S < primera) return;
          let f = primera; cargas.forEach(c => { if (c <= S) f = c; });                  // descarga vigente ese día
          const v = ventanaDescarga_(f); comprobados++;
          if (n < v.nominalDesde || n > v.nominalHasta) fallos.push(set.join(',') + ' cuota ' + n + ' (paga ' + P + ') aviso ' + a + ' sale ' + S + ' con descarga ' + f + ' que filtra ' + v.nominalDesde + '..' + v.nominalHasta);
        });
      }
      cargas.forEach(f => { const v = ventanaDescarga_(f); const u = ultimoEnvioCubierto_(v.nominalHasta, f); const fin = addDays_(sumarHabiles_(f, v.longitud), -1); if (!u || u < fin) fallos.push(set.join(',') + ' el Rep1 recomendado de ' + f + ' cubre solo hasta ' + u + ' y el ciclo llega a ' + fin); });
    }
    return { fallos: fallos.slice(0, 8), n: fallos.length, comprobados: comprobados };
  })()`));
  console.log('   comprobados:', r.comprobados); assert.strictEqual(r.n, 0, r.fallos.join('\n'));
  m.run("cfg_().DIAS_DESCARGA = '4'");
});

// ── El motor con los datos reales del libro, comparado con la regla escrita aparte ──
t('motor: acción y fecha programada de cada cuota coinciden con la regla (19 fechas de hoy, fines de semana incluidos)', () => {
  const r = J(m.run(`(function(){
    const fallos = []; let n = 0;
    for (let h = '2026-08-17'; h <= '2026-09-04'; h = addDays_(h, 1)) {            // todos los días naturales, sábados y domingos incluidos
      __HOY__ = h;
      const cola = calcularCola_();
      cola.items.forEach(i => {
        const P = i.fechaPago; if (i.estado === 'VENCE_HOY' || i.estado === 'VENCIDA' || i.vispera) return;
        const S = a => addDays_(i.fechaNominal, -a);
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

// ── Envío automático en fin de semana (con los reportes del viernes) ──
{
  const w = build({ hoy: '2026-08-22', dias: '4', conteo: 'NATURALES' });     // sábado 22-ago-2026
  w.run('inicializarV2()'); w.run("cfg_().SEPARACION_MINIMA_DIAS = 1");
  w.sheets.Cache_Rep1.grid[1][1] = "'2026-08-20 09:00:00"; w.sheets.Cache_Rep9.grid[1][1] = "'2026-08-21 09:00:00";   // Rep1 del jueves, Rep9 del viernes
  w.run("cfg_().ENVIO_AUTOMATICO = true; cfg_().MODO_PRUEBA = true;");
  t('sábado con el Rep9 del viernes y un Rep1 que alcanza: hay avisos LISTOS (se pueden mandar sin descargar nada)', () => {
    const c = J(w.run('calcularCola_()')); assert.ok(c.ok, c.error); assert.strictEqual(c.frescura.rep9.ok, true); assert.strictEqual(c.frescura.rep1.ok, true);
    assert.ok(c.items.filter(i => i.estado === 'LISTA').length > 0);
  });
  t('el envío automático corre el sábado y manda los avisos del día', () => {
    w.mails.length = 0; w.run('envioAutomaticoDiario()'); assert.ok(w.mails.length > 0, 'no mandó nada el sábado');
  });
  t('con la regla anterior (HABILES) el sábado no se manda nada', () => {
    const h = build({ hoy: '2026-08-22', dias: '4', conteo: 'HABILES' }); h.run('inicializarV2()');
    h.sheets.Cache_Rep1.grid[1][1] = "'2026-08-20 09:00:00"; h.sheets.Cache_Rep9.grid[1][1] = "'2026-08-21 09:00:00";
    h.run("cfg_().ENVIO_AUTOMATICO = true; cfg_().MODO_PRUEBA = true;"); h.mails.length = 0; h.run('envioAutomaticoDiario()'); assert.strictEqual(h.mails.length, 0);
  });
  t('el lunes con el Rep9 del viernes: salen LISTOS con una advertencia (REP9_VIEJO), no se bloquean', () => {
    w.ctx.__HOY__ = '2026-08-24'; const c = J(w.run('calcularCola_()')); assert.strictEqual(c.frescura.rep9.ok, false);
    const hoy = c.items.filter(i => i.accion);
    assert.ok(hoy.length > 0);
    assert.ok(hoy.every(i => !i.bloqueos.some(b => /VENCIDO/.test(b.codigo)) && i.alertas.some(a => a.codigo === 'REP9_VIEJO')));
    assert.ok(hoy.filter(i => i.estado === 'LISTA').length > 0);
  });
  t('con ENVIAR_CON_REPORTES_VIEJOS = FALSE el lunes se bloquean hasta cargar el Rep9 del día (regla anterior)', () => {
    w.ctx.__HOY__ = '2026-08-24'; w.run("cfg_().ENVIAR_CON_REPORTES_VIEJOS = false;");
    const c = J(w.run('calcularCola_()'));
    assert.ok(c.items.filter(i => i.accion).every(i => i.estado === 'BLOQUEADA' && i.bloqueos.some(b => b.codigo === 'REP9_VENCIDO')));
    w.run("cfg_().ENVIAR_CON_REPORTES_VIEJOS = true;");
  });
  t('pasado el tope (Rep9 de hace más de 3 días hábiles) se bloquea aunque se permitan reportes viejos', () => {
    w.ctx.__HOY__ = '2026-08-24'; w.run("cfg_().TOPE_EDAD_REP9_DIAS_HABILES = 1;"); w.sheets.Cache_Rep9.grid[1][1] = "'2026-08-19 09:00:00";
    const c = J(w.run('calcularCola_()'));
    const h = c.items.filter(i => i.accion); assert.ok(h.length > 0);
    assert.ok(h.every(i => i.estado === 'BLOQUEADA' && i.bloqueos.some(b => b.codigo === 'REP9_VENCIDO' && /tope/.test(b.texto))));
    w.sheets.Cache_Rep9.grid[1][1] = "'2026-08-21 09:00:00"; w.run("cfg_().TOPE_EDAD_REP9_DIAS_HABILES = 3;");
  });
  t('9:00 con envío automático y Rep9 viejo: Chat avisa cuántos saldrán, con qué fecha y cómo corregir', () => {
    w.ctx.__HOY__ = '2026-08-24';
    w.run("guardarWebhookChat('https://chat.googleapis.com/v1/spaces/AAA/messages?key=k&token=t'); cfg_().NOTIFICAR_A = 'mesa@cualli.mx'; cfg_().ENVIO_AUTOMATICO = true; cfg_().HORA_ENVIO_AUTOMATICO = 10;");
    const antes = w.fetches.length; w.run('escalarDescarga()');
    const textos = w.fetches.slice(antes).map(f => ((p => p.fallbackText || p.text)(JSON.parse(f.o.payload))));
    const p = textos.find(x => /Hoy saldrán avisos/.test(x));
    assert.ok(p, textos.join('\n--\n'));
    assert.ok(/10:00/.test(p) && /Rep9 del/.test(p) && /descarta/.test(p), p);
    w.run("cfg_().ENVIO_AUTOMATICO = false;");
    const n0 = w.fetches.length; w.run('escalarDescarga()');
    assert.ok(!w.fetches.slice(n0).some(f => /Hoy saldrán avisos/.test(((p => p.fallbackText || p.text)(JSON.parse(f.o.payload))))));
  });
  t('el envío manual con Rep9 viejo sale y deja anotado de qué fecha eran los saldos', () => {
    w.ctx.__HOY__ = '2026-08-24'; w.run("cfg_().MODO_PRUEBA = true;");
    const c = J(w.run('calcularCola_()')); const k = c.items.filter(i => i.estado === 'LISTA').slice(0, 1).map(i => i.key);
    const r = J(w.run('ejecutarEnvios_(' + JSON.stringify(k) + ", { origen: 'MANUAL' })")); assert.strictEqual(r.enviados, 1, JSON.stringify(r));
    const bit = w.sheets.Bitacora_Envios.grid; const fila = bit[bit.length - 1];
    assert.ok(fila.some(x => /saldos del Rep9 del 2026-08-21/.test(String(x))), JSON.stringify(fila));
  });
}

// ── Recordatorios: el viernes el Rep1 debe alcanzar para sábado y domingo ──
{
  const r = build({ hoy: '2026-12-11', dias: '1,4', conteo: 'NATURALES' });
  r.run('inicializarV2()');
  r.run(`guardarWebhookChat('https://chat.googleapis.com/v1/spaces/AAA/messages?key=k&token=t')`); r.run("cfg_().NOTIFICAR_A = 'mesa@cualli.mx'");
  r.run("var __CUBRE = null; maxFechaRep1_ = function () { return __CUBRE; };");
  const cubre = k => r.run(`__CUBRE = ${JSON.stringify(k)}`);
  const ultimoChat = () => ((p => p.fallbackText || p.text)(JSON.parse(r.fetches.slice(-1)[0].o.payload)));
  const nuevos = f => { const n = r.fetches.length; f(); return r.fetches.length - n; };
  const corte = (c1, c9) => { r.sheets.Cache_Rep1.grid[1][1] = "'" + c1 + ' 09:00:00'; r.sheets.Cache_Rep9.grid[1][1] = "'" + c9 + ' 09:00:00'; };
  t('viernes 11: un Rep1 del jueves que solo llega al 16 sirve para hoy, pero no para el fin de semana → pide el Rep1 hoy con rango 12/12–18/12', () => {
    r.ctx.__HOY__ = '2026-12-11'; corte('2026-12-10', '2026-12-11'); cubre('2026-12-16');
    assert.strictEqual(nuevos(() => r.run('recordatorioDescarga()')), 1);
    const p = ultimoChat(); assert.ok(p.includes('Rep1 · vencimientos') && p.includes('12/12/2026') && p.includes('18/12/2026') && p.includes('dom 13-dic') && !p.includes('Rep9 · saldos'), p);
  });
  t('viernes 11: con el Rep1 que llega al 21 y el Rep9 de hoy no hay nada que recordar', () => {
    cubre('2026-12-21'); assert.strictEqual(nuevos(() => { r.run('recordatorioDescarga()'); r.run('escalarDescarga()'); }), 0);
  });
  t('víspera: el jueves 10 avisa que el viernes hay que cargar si lo cargado no alcanza para el fin de semana; con rango suficiente calla', () => {
    r.ctx.__HOY__ = '2026-12-10'; corte('2026-12-10', '2026-12-10'); cubre('2026-12-16');
    assert.strictEqual(nuevos(() => r.run('avisoVisperaDescarga()')), 1);
    cubre('2026-12-21'); assert.strictEqual(nuevos(() => r.run('avisoVisperaDescarga()')), 0);
  });
  t('sábado y domingo: ningún recordatorio (no hay que descargar nada)', () => {
    ['2026-12-12', '2026-12-13'].forEach(k => { r.ctx.__HOY__ = k; cubre(null); assert.strictEqual(nuevos(() => { r.run('recordatorioDescarga()'); r.run('escalarDescarga()'); r.run('avisoVisperaDescarga()'); }), 0); });
  });
}
console.log('\n' + ok + ' pruebas OK');
