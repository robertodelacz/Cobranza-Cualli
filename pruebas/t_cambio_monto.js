// El importe del segundo aviso cambió desde el primero: se avisa desde el día anterior y no altera ni el monto ni el envío.
const { build } = require('./mock'); const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.stack.split('\n').slice(0, 3).join('\n    ')); process.exitCode = 1; } };
const nuevo = hoy => { const m = build({ hoy: hoy || '2026-08-26', dias: '1,4', conteo: 'NATURALES' }); m.run('inicializarV2()'); m.sheets.Bitacora_Envios.grid = m.sheets.Bitacora_Envios.grid.slice(0, 2); return m; };
const cola = m => m.plain(m.run('calcularCola_()'));
const v2 = x => Math.round(x * 100) / 100;
// primer aviso ya enviado con el desglose indicado
const previo = (m, i, d, tipo) => { const x = Object.assign({ cuota: i.desglose.cuota, venc: v2(i.desglose.capVencido + i.desglose.intVencidos), mor: v2(i.desglose.moratoriosAcum + i.desglose.moratoriosProy) }, d);
  const tot = d && d.total !== undefined ? d.total : v2(x.cuota + x.venc + x.mor);
  m.run(`agregarBitacora_([[new Date('2026-08-23T10:00:00'), fechaDeKey_('${i.fechaNominal}'), '${tipo || 'PREVENTIVO'}', '${i.linea}', 'C', 'x@x.mx', ${tot}, 'ENVIADO', 'OK', 'u', '', '', 'MXN', 3, ${x.cuota}, ${x.venc}, ${x.mor}, 'AUTO', 'AV-1', fechaDeKey_('${i.fechaPago}')]])`); return tot; };
const base = nuevo(), c0 = cola(base);
const mananaI = c0.items.find(i => i.fechaNominal === '2026-08-28' && i.accion && !i.bloqueos.length), hoyI = c0.items.find(i => i.fechaNominal === '2026-08-27' && i.accion && !i.bloqueos.length);
assert.ok(mananaI && hoyI, 'faltan cuotas de muestra ' + c0.items.map(i => i.fechaNominal + i.estado).slice(0, 12));
const de = (m, k) => cola(m).items.find(i => i.key === k);

t('sale mañana y bajó el saldo vencido: se señala hoy, con la causa', () => {
  const m = nuevo(); const antes = previo(m, mananaI, { venc: v2(mananaI.desglose.capVencido + mananaI.desglose.intVencidos) + 179639.73 });
  const i = de(m, mananaI.key); assert.strictEqual(i.estado, 'ESPERA_VISPERA'); assert.strictEqual(i.programadaPara, '2026-08-27');
  assert.strictEqual(i.cambioMonto.diferencia, -179639.73); assert.strictEqual(i.cambioMonto.antes, antes);
  assert.strictEqual(i.cambioMonto.partes.length, 1); assert.strictEqual(i.cambioMonto.partes[0].concepto, 'Saldo vencido');
  assert.ok(/bajó \$179,639\.73/.test(i.alertas.find(a => a.codigo === 'MONTO_CAMBIO').texto));
  assert.strictEqual(i.total, mananaI.total, 'el monto no se toca');
});
t('sale hoy: se detiene hasta confirmar', () => {
  const m = nuevo(); previo(m, hoyI, { cuota: hoyI.desglose.cuota + 500 });
  const i = de(m, hoyI.key); assert.strictEqual(i.accion, 'VISPERA'); assert.strictEqual(i.estado, 'REVISAR'); assert.strictEqual(i.total, hoyI.total); assert.strictEqual(i.cambioMonto.diferencia, -500); assert.strictEqual(i.cambioMonto.partes[0].concepto, 'Cuota del periodo');
});
t('sin cambio, o de menos de un peso: no molesta', () => {
  const m = nuevo(); previo(m, mananaI, {}); assert.strictEqual(de(m, mananaI.key).cambioMonto, null);
  const n = nuevo(); previo(n, mananaI, { mor: v2(mananaI.desglose.moratoriosAcum + mananaI.desglose.moratoriosProy) + 0.6 }); assert.strictEqual(de(n, mananaI.key).cambioMonto, null);
});
t('sin primer aviso no hay nada que comparar', () => assert.ok(c0.items.every(i => !i.cambioMonto)));
t('avisos viejos sin desglose: compara el total y no inventa la causa', () => {
  const m = nuevo(); previo(m, mananaI, { cuota: 0, venc: 0, mor: 0, total: mananaI.total + 100 });
  const c = de(m, mananaI.key).cambioMonto; assert.strictEqual(c.diferencia, -100); assert.strictEqual(c.partes.length, 0);
});
t('un ajuste de saldo se nombra como ajuste', () => {
  const m = nuevo(); previo(m, mananaI, { total: mananaI.total - 250 });
  const c = de(m, mananaI.key).cambioMonto; assert.strictEqual(c.partes.length, 1); assert.strictEqual(c.partes[0].concepto, 'Ajustes de saldo'); assert.strictEqual(c.partes[0].ahora, 250);
});
t('descartado: deja de señalarse', () => {
  const m = nuevo(); previo(m, mananaI, { cuota: mananaI.desglose.cuota + 900 });
  const r = m.plain(m.run('descartarAvisos(' + JSON.stringify([mananaI.key]) + ', "PAGADO", "Pagó por SPEI ayer", "2026-08-25")')); assert.ok(r.ok, r.error);
  const i = de(m, mananaI.key); assert.strictEqual(i.estado, 'DESCARTADA'); assert.strictEqual(i.cambioMonto, null);
});
t('todo lo demás de la cola queda idéntico', () => {
  const m = nuevo(); previo(m, mananaI, { cuota: mananaI.desglose.cuota + 900 });
  const f = c => JSON.stringify(c.items.filter(i => i.key !== mananaI.key).map(i => [i.key, i.estado, i.total, i.alertas, i.bloqueos])); assert.strictEqual(f(cola(m)), f(c0));
});
const oir = m => { m.run('var __n = []; notificarEquipo_ = function (a, l, c, s, p) { __n.push({ a: a, l: l, p: p }); return {}; }; rep1FaltaManana_ = function () { return false; };'); return () => m.plain(m.run('__n')); };
t('la tarde anterior llega el aviso al equipo, con antes, ahora y causa', () => {
  const m = nuevo(), n = oir(m); previo(m, mananaI, { cuota: mananaI.desglose.cuota + 1234.5 }); m.run('avisoVisperaDescarga()');
  const x = n(); assert.strictEqual(x.length, 1); assert.ok(/Un segundo aviso cambió de importe/.test(x[0].a)); assert.ok(/bajó \$1,234\.50/.test(x[0].l.join('\n'))); assert.ok(/Cuota del periodo/.test(x[0].l.join('\n')));
});
t('sin cambios no llega nada', () => { const m = nuevo(), n = oir(m); previo(m, mananaI, {}); m.run('avisoVisperaDescarga()'); assert.strictEqual(n().length, 0); });
t('por la mañana, antes del envío, se repite solo lo que sale hoy', () => {
  const m = nuevo(), n = oir(m); previo(m, hoyI, { cuota: hoyI.desglose.cuota + 77 }); previo(m, mananaI, { cuota: mananaI.desglose.cuota + 88 }); m.run('escalarDescarga()');
  const x = n().filter(y => /cambi/.test(y.a)); assert.strictEqual(x.length, 1); const s = x[0].l.join('\n'); assert.ok(/77\.00/.test(s) && !/88\.00/.test(s)); 
});
t('antes de un inhábil incluye lo que sale en los días sin oficina', () => {
  const m = nuevo('2026-08-28'), n = oir(m); const c = cola(m).items.find(i => i.fechaNominal > '2026-08-29' && i.fechaNominal <= '2026-09-01'); assert.ok(c, 'sin cuota: ' + cola(m).items.map(i => i.fechaNominal).join(' '));
  previo(m, c, { cuota: c.desglose.cuota + 50 }); m.run('avisoVisperaDescarga()'); assert.strictEqual(n().filter(y => /cambi/.test(y.a)).length, 1);
});
t('un reenvío posterior con el importe nuevo apaga la alerta', () => {
  const m = nuevo(); previo(m, mananaI, { cuota: mananaI.desglose.cuota + 900 }); previo(m, mananaI, {}, 'REENVIO'); assert.strictEqual(de(m, mananaI.key).cambioMonto, null);
});
const auto = m => { m.run("cfgBool_ = (function (o) { return function (k, d) { return k === 'ENVIO_AUTOMATICO' || k === 'CORREOS_ACTIVOS' ? true : k === 'MODO_PRUEBA' ? false : o(k, d); }; })(cfgBool_)"); const n = m.mails.length; m.run('envioAutomaticoDiario_()'); return m.sheets.Bitacora_Envios.grid.slice(2).filter(f => f[2] === 'VISPERA' && f[7] === 'ENVIADO').map(f => String(f[3])).concat(m.mails.length > n ? [] : ['sin correos']); };
const conf = (m, k, v) => m.plain(m.run('confirmarImporteAviso(' + JSON.stringify(k) + ',' + v + ')'));
t('envío automático: el que cambió NO sale; los demás sí', () => {
  const m = nuevo(); previo(m, hoyI, { cuota: hoyI.desglose.cuota + 500 }); const s = auto(m);
  assert.ok(!s.includes(String(hoyI.linea)), s.join()); assert.ok(!s.includes('sin correos'), 'no salió ninguno'); assert.strictEqual(de(m, hoyI.key).estado, 'REVISAR');
});
t('confirmado hoy: el automático sí lo manda, con el importe nuevo', () => {
  const m = nuevo(); previo(m, hoyI, { cuota: hoyI.desglose.cuota + 500 }); const r = conf(m, hoyI.key, hoyI.total); assert.ok(r.ok, r.error); assert.strictEqual(r.hoy, true);
  assert.strictEqual(de(m, hoyI.key).estado, 'LISTA'); assert.ok(auto(m).includes(String(hoyI.linea)));
  const f = m.sheets.Bitacora_Envios.grid.slice(-20).find(x => x[2] === 'VISPERA' && String(x[3]) === String(hoyI.linea)); assert.ok(Math.abs(f[6] - hoyI.total) < 0.01);
});
t('se confirma desde el día anterior, deja de avisarse y queda registrado quién', () => {
  const m = nuevo(), n = oir(m); previo(m, mananaI, { cuota: mananaI.desglose.cuota + 500 }); const r = conf(m, mananaI.key, mananaI.total); assert.ok(r.ok, r.error); assert.strictEqual(r.sale, '2026-08-27');
  const i = de(m, mananaI.key); assert.strictEqual(i.cambioMonto.confirmado, true); assert.strictEqual(i.alertas.find(a => a.codigo === 'MONTO_CAMBIO').nivel, 'info');
  m.run('avisoVisperaDescarga()'); assert.strictEqual(n().length, 0); assert.ok(/Importe confirmado/.test(JSON.stringify(m.sheets.Cambios_Catalogo.grid.slice(-1))));
});
t('si vuelve a cambiar después de confirmar, se detiene otra vez', () => {
  const m = nuevo(); previo(m, hoyI, { cuota: hoyI.desglose.cuota + 500 }); conf(m, hoyI.key, hoyI.total);
  m.run("var __p = PropertiesService.getScriptProperties(); __p.setProperty('IMPORTES_CONFIRMADOS', JSON.stringify({ '" + hoyI.key + "': " + (hoyI.total + 300) + " }))"); assert.strictEqual(de(m, hoyI.key).estado, 'REVISAR');
});
t('no confirma a ciegas: importe distinto al que se veía, o aviso sin cambio', () => {
  const m = nuevo(); previo(m, hoyI, { cuota: hoyI.desglose.cuota + 500 }); assert.strictEqual(conf(m, hoyI.key, hoyI.total + 10).ok, false); assert.strictEqual(conf(m, mananaI.key, mananaI.total).ok, false);
});
t('sin permiso de enviar no se puede confirmar', () => {
  const m = nuevo(); previo(m, hoyI, { cuota: hoyI.desglose.cuota + 500 }); m.run("puede_ = function (p) { return p !== 'enviar'; }; requerir_ = (function (o) { return function (p) { if (p === 'enviar') throw new Error('Tu acceso no permite esto.'); return o(p); }; })(requerir_)");
  assert.strictEqual(conf(m, hoyI.key, hoyI.total).ok, false);
});
console.log(ok + ' pruebas');
