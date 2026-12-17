// Seguridad y cumplimiento en Chromium real: usuario sin acceso y envío fuera del horario de contacto.
const path = require('path'), fs = require('fs');
const ROOT = path.resolve(__dirname, '..');
const NM = process.env.NODE_MODULES_EXTRA || '/opt/npm-tools/node_modules';
const { chromium } = require(NM + '/playwright');
const { build } = require('./mock');
const inc = n => fs.readFileSync(ROOT + '/' + n + '.html', 'utf8');
const html = inc('index').replace(/<\?!= include\('(\w+)'\); \?>/g, (_, n) => inc(n));
const OUT = process.env.SHOTS || '/tmp/claude-0/shots'; fs.mkdirSync(OUT, { recursive: true });
const log = []; const check = (n, ok, x) => { log.push((ok ? 'ok   - ' : 'FALLA - ') + n + (x ? '  ' + x : '')); if (!ok) process.exitCode = 1; };

async function abrir(browser, m, ancho) {
  const page = await (await browser.newContext({ viewport: { width: ancho || 1440, height: 900 } })).newPage();
  const errs = []; page.on('pageerror', e => errs.push(e.message));
  await page.route('**/xlsx.full.min.js', r => r.abort()); await page.route('https://fonts.googleapis.com/**', r => r.abort()); await page.route('https://fonts.gstatic.com/**', r => r.abort());
  const llamadas = [];
  await page.exposeFunction('__gs', (fn, args) => { llamadas.push(fn); try { return JSON.stringify(m.plain(m.run(fn + '(' + args.map(a => JSON.stringify(a === undefined ? null : a)).join(',') + ')'))); } catch (e) { return JSON.stringify({ ok: false, error: String(e.message) }); } });
  const mock = `<script>(function(){const mk=(ok,ko)=>new Proxy({},{get:(_,p)=>{if(p==='withSuccessHandler')return f=>mk(f,ko);if(p==='withFailureHandler')return f=>mk(ok,f);return (...a)=>{window.__gs(p,a).then(r=>ok&&ok(JSON.parse(r)))}}});window.google={script:{run:mk(null,null)}};})();</script>`;
  await page.setContent(html.replace('<body>', '<body>' + mock), { waitUntil: 'load' });
  return { page, errs, llamadas };
}

(async () => {
  const browser = await chromium.launch({ executablePath: '/opt/pw-browsers/chromium', args: ['--no-sandbox'] });

  // 1. Cuenta que no está en la hoja Usuarios
  const m1 = build({ hoy: '2026-08-26', usuario: 'otro@cualli.mx' });
  const a = await abrir(browser, m1);
  await a.page.waitForSelector('#v-hoy .vacio', { timeout: 8000 }); await a.page.waitForTimeout(500);
  const txt = await a.page.textContent('#v-hoy');
  check('sin acceso: se explica qué hacer', /no tiene acceso/.test(txt) && /otro@cualli\.mx/.test(txt) && /sección Accesos/.test(txt));
  check('sin acceso: el menú de secciones no se muestra', await a.page.evaluate(() => document.getElementById('nav').classList.contains('oculto')));
  await a.page.evaluate(() => irA('cartera')); await a.page.waitForTimeout(400);
  check('sin acceso: no se puede navegar a otras secciones', /no tiene acceso/.test(await a.page.textContent('#v-hoy')) && !(await a.page.evaluate(() => !document.getElementById('v-hoy').classList.contains('oculto') ? false : true)));
  check('sin acceso: la interfaz no pidió datos al servidor', a.llamadas.every(f => f === 'getEstadoInicial'), a.llamadas.join(','));
  await a.page.screenshot({ path: OUT + '/seg1_sin_acceso.png' });
  check('sin acceso: sin errores de JavaScript', a.errs.length === 0, a.errs.join(' | '));

  // 2. Fuera del horario de contacto (23:00)
  const m2 = build({ hoy: '2026-08-26', hora: 23 }); m2.sheets.Config.grid.push(['MODO_PRUEBA', false, '']); m2.run('invalidarConfig_()');
  const b = await abrir(browser, m2);
  await b.page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 8000 }); await b.page.waitForTimeout(700);
  await b.page.evaluate(() => cargarCola(true)); await b.page.waitForTimeout(500); await b.page.evaluate(() => irA('avisos')); await b.page.waitForSelector('#v-avisos .av-tabs'); await b.page.waitForTimeout(400);
  check('fuera de horario: la pantalla de avisos lo dice con el horario', /horario de contacto con clientes es de 7:00 a 22:00/.test(await b.page.textContent('#v-avisos')));
  await b.page.screenshot({ path: OUT + '/seg2_fuera_horario.png' });
  const btn = await b.page.$('[data-enviar-sel]');
  check('hay botón de envío para probar', !!btn);
  if (btn) { await btn.click(); await b.page.waitForSelector('.modal', { timeout: 3000 }); }
  const modal = await b.page.textContent('.modal');
  check('fuera de horario: el botón Enviar muestra el motivo y no envía', /Ahora no se pueden enviar avisos/.test(modal) && /7:00/.test(modal) && /22:00/.test(modal) && m2.mails.length === 0);
  await b.page.screenshot({ path: OUT + '/seg3_modal_horario.png' });
  check('fuera de horario: sin errores de JavaScript', b.errs.length === 0, b.errs.join(' | '));

  // 3. Dentro del horario todo sigue igual
  const m3 = build({ hoy: '2026-08-26', hora: 12 }); m3.sheets.Config.grid.push(['MODO_PRUEBA', false, '']); m3.run('invalidarConfig_()');
  const c = await abrir(browser, m3);
  await c.page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 8000 }); await c.page.waitForTimeout(700);
  await c.page.evaluate(() => cargarCola(true)); await c.page.waitForTimeout(500); await c.page.evaluate(() => irA('avisos')); await c.page.waitForSelector('#v-avisos .av-tabs'); await c.page.waitForTimeout(400);
  check('en horario: no aparece el aviso de horario', !/horario de contacto con clientes/.test(await c.page.textContent('#v-avisos')));
  const b3 = await c.page.$('[data-enviar-sel]'); if (b3) { await b3.click(); await c.page.waitForSelector('.modal'); }
  check('en horario: el botón abre la confirmación normal', /Enviar \d+ avisos?|Enviar este aviso/.test(await c.page.textContent('.modal')));
  // Configuración muestra el grupo nuevo
  await c.page.keyboard.press('Escape'); await c.page.evaluate(() => irA('config')); await c.page.waitForTimeout(600);
  await c.page.click('[data-cfgtab="cumplimiento"]'); await c.page.waitForTimeout(300); await c.page.click('#v-config details.plegable summary'); await c.page.waitForTimeout(250);
  const cfg = await c.page.textContent('#v-config');
  check('Configuración trae la pestaña "Cumplimiento y respaldo" con horario, aclaraciones y respaldo', /Cumplimiento y respaldo/.test(cfg) && /Hora desde la que se envían avisos/.test(cfg) && /aclaraciones o quejas/i.test(cfg) && /Respaldo semanal/.test(cfg));
  await c.page.screenshot({ path: OUT + '/seg4_config.png', fullPage: true });
  check('en horario: sin errores de JavaScript', c.errs.length === 0, c.errs.join(' | '));


  // 4. Accesos desde la plataforma + nombre del Centro de avisos
  const m4 = build({ hoy: '2026-08-26' });
  const d = await abrir(browser, m4);
  await d.page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 8000 }); await d.page.waitForTimeout(600);
  await d.page.evaluate(() => irA('avisos')); const tabsHoy = await d.page.textContent('#mod-tabs'); await d.page.evaluate(() => irA('historial')); const tabsCli = await d.page.textContent('#mod-tabs');
  check('las pestañas se llaman Centro de avisos e Historial de envíos', /Centro de avisos/.test(tabsHoy) && /Historial de envíos/.test(tabsCli) && !/Enviar avisos/.test(await d.page.textContent('#nav') + tabsHoy));
  check('el dueño ve Accesos y Configuración en las pestañas de Administración', await d.page.evaluate(() => { irA('ajustes'); const t = document.getElementById('mod-tabs').textContent; return /Accesos/.test(t) && /Configuración/.test(t); }));
  await d.page.evaluate(() => cargarCola(true)); await d.page.waitForTimeout(400);
  await d.page.evaluate(() => irA('avisos')); await d.page.waitForSelector('#v-avisos .av-tabs');
  check('la pantalla se titula Centro de avisos', (await d.page.textContent('#v-avisos h2')) === 'Centro de avisos');
  await d.page.evaluate(() => irA('accesos')); await d.page.waitForSelector('#v-accesos .tabla'); await d.page.waitForTimeout(300);
  check('Accesos: aparece el dueño como acceso permanente', /Acceso permanente/.test(await d.page.textContent('#v-accesos')));
  await d.page.fill('#acc-correo', 'sin-arroba'); await d.page.click('#acc-dar'); await d.page.waitForTimeout(300);
  check('Accesos: un correo inválido muestra el error junto al campo', /correo válido/.test(await d.page.textContent('#acc-err')) && m4.sheets.Usuarios === undefined);
  await d.page.fill('#acc-correo', 'karelia@cualli.mx'); await d.page.fill('#acc-nombre', 'Karelia Monroy'); await d.page.selectOption('#acc-rol', 'GERENTE');
  await d.page.click('#acc-dar'); await d.page.waitForSelector('.acc-fila[data-email="karelia@cualli.mx"]'); await d.page.waitForTimeout(300);
  check('Accesos: la persona aparece con su rol y quedó guardada', (await d.page.inputValue('.acc-fila[data-email="karelia@cualli.mx"] [data-acc-rol]')) === 'GERENTE' && m4.sheets.Usuarios.grid[1][2] === 'GERENTE');
  await d.page.screenshot({ path: OUT + '/seg5_accesos.png', fullPage: true });
  await d.page.selectOption('.acc-fila[data-email="karelia@cualli.mx"] [data-acc-rol]', 'AUDITORIA'); await d.page.waitForTimeout(600);
  check('Accesos: cambiar el rol se guarda', m4.sheets.Usuarios.grid[1][2] === 'AUDITORIA');
  await d.page.click('.acc-fila[data-email="karelia@cualli.mx"] [data-acc-quitar]'); await d.page.waitForSelector('.modal'); await d.page.click('.modal [data-ok]'); await d.page.waitForTimeout(700);
  check('Accesos: quitar el acceso la deja como Sin acceso y se puede restablecer', /Sin acceso/.test(await d.page.textContent('.acc-fila[data-email="karelia@cualli.mx"]')) && (await d.page.$$('.acc-fila[data-email="karelia@cualli.mx"] [data-acc-volver]')).length === 1 && m4.sheets.Usuarios.grid[1][3] === 'NO');
  check('Accesos: sin errores de JavaScript', d.errs.length === 0, d.errs.join(' | '));

  // 5. Un Coordinador no ve Accesos
  const m5 = build({ hoy: '2026-08-26', usuario: 'coord@cualli.mx' }); m5.run("var __u = leerUsuarios_; leerUsuarios_ = function () { return [{ fila: 2, email: 'coord@cualli.mx', nombre: '', rol: 'COORDINADORA', activo: true }]; }");
  const e5 = await abrir(browser, m5);
  await e5.page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 8000 }); await e5.page.waitForTimeout(600);
  check('Coordinación no ve Accesos en el menú', await e5.page.evaluate(() => { irA('ajustes'); return !/Accesos/.test(document.getElementById('mod-tabs').textContent); }));

  // 6. Reportes que no son de hoy: los avisos salen en "Salen hoy" con advertencia
  const m6 = build({ hoy: '2026-08-27', dias: '1,4', conteo: 'NATURALES' }); m6.sheets.Config.grid.push(['MODO_PRUEBA', false, '']); m6.run('invalidarConfig_()');
  const f = await abrir(browser, m6);
  await f.page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 8000 }); await f.page.waitForTimeout(600);
  await f.page.evaluate(() => cargarCola(true)); await f.page.waitForTimeout(500);
  const hero = await f.page.textContent('#v-hoy h1');
  check('Inicio: con el Rep9 de ayer dice cuántos avisos salen hoy (no pide frenar)', /Hoy sal(e|en) \d+ aviso/.test(hero), hero);
  await f.page.evaluate(() => irA('avisos')); await f.page.waitForSelector('#v-avisos .av-tabs');
  const tx = await f.page.textContent('#v-avisos');
  check('Centro de avisos: la pestaña se llama "Salen hoy" y trae los avisos', /Salen hoy/.test(tx) && !/Listos para enviar/.test(tx) && (await f.page.$$('#v-avisos details.av-grupo')).length >= 1);
  check('Centro de avisos: advertencia con la fecha del Rep9 y cómo actualizar', /Hoy salen con saldos de otro día/.test(tx) && /Rep9 de hoy: los saldos salen del último|Rep9 del/.test(tx) && /descarta su aviso o carga el Rep9 de hoy/.test(tx), tx.slice(0, 300));
  check('Centro de avisos: ningún aviso quedó bloqueado por reportes viejos', !/El Rep9 ya no está al día|Falta el Rep9 de hoy/.test(tx));
  await f.page.screenshot({ path: OUT + '/seg6_reportes_viejos.png', fullPage: true });
  await f.page.evaluate(() => irA('hoy')); await f.page.waitForTimeout(500);
  const pasos6 = await f.page.textContent('#v-hoy .pasos');
  check('Inicio con saldos de otro día: el paso 1 es "Opcional" (no un falso Listo) y el 3 dice cuántos salen', /Opcional|Toca hoy/.test(pasos6) && !/Reportes de hoy\s*Listo/.test(pasos6) && /Sal(e|en) \d+ aviso/.test(pasos6), pasos6);
  await f.page.screenshot({ path: OUT + '/seg6_inicio_viejos.png', fullPage: true });
  await f.page.click('[data-enviar-listos], .av-barra ~ * [data-enviar]', { timeout: 1500 }).catch(() => null);
  await f.page.evaluate(() => confirmarEnvio(grupos().listos.map(i => i.key))); await f.page.waitForSelector('.modal');
  check('Al enviar, el cuadro de confirmación repite la advertencia de los saldos', /saldos salen del Rep9 del|saldos salen del Rep9|saldos salen del último/.test(await f.page.textContent('.modal')));
  await f.page.keyboard.press('Escape'); await f.page.waitForTimeout(200);

  // 6c. Todo vencido y nada que enviar (la pantalla que se ve un lunes sin descargar)
  const m8c = build({ hoy: '2026-12-14', dias: '1,4', conteo: 'NATURALES' }); m8c.sheets.Config.grid.push(['MODO_PRUEBA', false, '']); m8c.run('invalidarConfig_()');
  const f3c = await abrir(browser, m8c);
  await f3c.page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 8000 }); await f3c.page.waitForTimeout(600);
  await f3c.page.evaluate(() => cargarCola(true)); await f3c.page.waitForTimeout(500);
  const h8c = await f3c.page.textContent('#v-hoy h1'), p8c = await f3c.page.textContent('#v-hoy .pasos');
  check('Inicio sin reportes de hoy: el mensaje dice qué descargar y el paso 1 no dice Listo', /Hoy toca descargar|Falta el Rep9 de hoy|Falta subir|ya no cubre/.test(h8c) && !/Reportes de hoy\s*Listo/.test(p8c) && /Ahora/.test(p8c), h8c + ' | ' + p8c);
  check('Inicio sin reportes de hoy: un solo botón principal', (await f3c.page.$$('#v-hoy .hero2 .btn.principal')).length === 1);
  await f3c.page.screenshot({ path: OUT + '/seg6c_inicio_sin_reportes.png', fullPage: true });

  // 6b. Si se apaga la opción, vuelve el bloqueo con mensajes claros
  const m7 = build({ hoy: '2026-08-27', dias: '1,4', conteo: 'NATURALES' }); m7.sheets.Config.grid.push(['MODO_PRUEBA', false, ''], ['ENVIAR_CON_REPORTES_VIEJOS', false, '']); m7.run('invalidarConfig_()');
  const f2 = await abrir(browser, m7);
  await f2.page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 8000 }); await f2.page.waitForTimeout(600);
  await f2.page.evaluate(() => cargarCola(true)); await f2.page.waitForTimeout(500);
  await f2.page.evaluate(() => irA('avisos')); await f2.page.waitForSelector('#v-avisos .av-tabs'); await f2.page.click('[data-avtab="atencion"]'); await f2.page.waitForTimeout(300);
  const tx2 = await f2.page.textContent('#v-avisos');
  check('Con la opción apagada: bloquea y dice qué falta y de qué fecha es lo cargado', /Falta el Rep9 de hoy \(el cargado es del/.test(tx2) && /Falta un Rep1 nuevo/.test(tx2) && /falta cargar el Rep9 de hoy/.test(tx2), tx2.slice(0, 200));
  check('Sin errores de JavaScript (reportes viejos)', f.errs.length === 0 && f2.errs.length === 0, f.errs.concat(f2.errs).join(' | '));

  // 7. Configuración por pestañas
  const m8 = build({ hoy: '2026-08-26', dias: '1,4', conteo: 'NATURALES' }); m8.sheets.Config.grid.push(['TANDA_ANCHOR_FECHA', new Date(2026, 9, 22), '']); m8.run('invalidarConfig_()');
  const g = await abrir(browser, m8);
  await g.page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 8000 }); await g.page.waitForTimeout(500);
  await g.page.evaluate(() => irA('config')); await g.page.waitForSelector('#v-config .cfg-tabs');
  const tabs = await g.page.$$eval('#v-config .cfg-tab', els => els.map(e => e.textContent));
  check('Configuración: pestañas arriba (calendario, envío, correo, cálculo, cumplimiento, inhábiles, otros)', tabs.length === 7 && tabs[0] === 'Calendario' && tabs.indexOf('Envío y Chat') === 1, tabs.join(' | '));
  check('Configuración: leyenda con los tres niveles', (await g.page.$$('#v-config .cfg-leyenda .cfg-niv')).length === 3);
  check('Configuración: cada ajuste lleva su marca de nivel', (await g.page.$$('#v-config .ajuste-param .cfg-niv')).length >= 6);
  check('Configuración: lo técnico queda plegado al final de la pestaña', (await g.page.$$('#v-config details.plegable')).length === 1 && !(await g.page.$eval('#v-config details.plegable', d => d.open)));
  await g.page.waitForTimeout(700);
  await g.page.screenshot({ path: OUT + '/seg7_config_calendario.png', fullPage: true });
  await g.page.click('#v-config details.plegable summary'); await g.page.waitForTimeout(250);
  const campoFecha = await g.page.$eval('#v-config [data-clave="TANDA_ANCHOR_FECHA"]', e => e.type + '|' + e.value);
  check('Configuración: la fecha de arranque se ve como fecha (aaaa-mm-dd), no como texto largo', campoFecha === 'date|2026-10-22', campoFecha);
  const tx7 = await g.page.textContent('#v-config');
  check('Configuración: ya no dice "Solo cuando se descarga cada más de un día hábil"', !/Solo cuando se descarga cada más/.test(tx7) && /Regla anterior/.test(tx7));
  await g.page.click('[data-cfgtab="envio"]'); await g.page.waitForSelector('#cfg-triggers');
  check('Configuración: Envío y Chat trae modo prueba, envío automático y conexión con Chat', /Modo prueba/.test(await g.page.textContent('#v-config')) && /Conexión con Chat/.test(await g.page.textContent('#v-config')));
  await g.page.waitForTimeout(700);
  await g.page.screenshot({ path: OUT + '/seg7_config_envio.png', fullPage: true });
  await g.page.click('[data-cfgtab="inhabiles"]'); await g.page.waitForSelector('#inh-g');
  check('Configuración: pestaña Días inhábiles con su formulario', !!(await g.page.$('#inh-f')));
  await g.page.click('[data-cfgtab="otros"]'); await g.page.waitForTimeout(200);
  check('Configuración: sin errores de JavaScript', g.errs.length === 0, g.errs.join(' | '));
  const m9 = build({ hoy: '2026-08-26', usuario: 'coord@cualli.mx' }); m9.run("leerUsuarios_ = function () { return [{ fila: 2, email: 'coord@cualli.mx', nombre: '', rol: 'COORDINADORA', activo: true }]; }");
  const h9 = await abrir(browser, m9);
  await h9.page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 8000 }); await h9.page.waitForTimeout(500);
  check('Coordinación no ve Configuración ni Accesos en las pestañas', await h9.page.evaluate(() => { irA('ajustes'); const t = document.getElementById('mod-tabs').textContent; return !/Configuración|Accesos/.test(t) && S.vista === 'ajustes'; }));
  await h9.page.evaluate(() => irA('config')); await h9.page.waitForTimeout(300);
  check('Coordinación no puede abrir Configuración (la pantalla la manda a Inicio)', await h9.page.evaluate(() => S.vista === 'hoy'));

  // 8. Rol Cobranza: solo ve su trabajo
  const m10 = build({ hoy: '2026-08-26', usuario: 'cobra@cualli.mx' }); m10.run("leerUsuarios_ = function () { return [{ fila: 2, email: 'cobra@cualli.mx', nombre: '', rol: 'COBRANZA', activo: true }]; }");
  const c10 = await abrir(browser, m10);
  await c10.page.waitForSelector('#v-seg', { state: 'visible', timeout: 8000 }); await c10.page.waitForTimeout(800);
  const mods = await c10.page.$$eval('#nav [data-mod]', els => els.map(e => e.dataset.mod));
  check('Cobranza: el menú solo tiene Cobranza, Clientes y Calculadora', mods.join(',') === 'cobranza,clientes,calculadora', mods.join(','));
  check('Cobranza: abre directo en Seguimiento', await c10.page.evaluate(() => S.vista === 'seg'));
  check('Cobranza: las pestañas son Seguimiento y Próximos vencimientos (sin Calendario)', await c10.page.evaluate(() => { const t = document.getElementById('mod-tabs').textContent; return /Seguimiento/.test(t) && /Próximos vencimientos/.test(t) && !/Calendario/.test(t); }));
  check('Cobranza: no puede ir a Cargar reportes ni a Configuración', await c10.page.evaluate(() => { irA('reportes'); const a = S.vista; irA('config'); return a === 'seg' && S.vista === 'seg'; }));
  check('Cobranza: no se pidió el motor de avisos al abrir', !c10.llamadas.some(f => /getCola|getResumenInicio|getCobertura/i.test(f)), c10.llamadas.join(','));
  await c10.page.evaluate(() => irA('cartera')); await c10.page.waitForTimeout(500);
  check('Cobranza: la Cartera de clientes sí se abre', await c10.page.evaluate(() => S.vista === 'cartera'));
  check('Cobranza: sin errores de JavaScript', c10.errs.length === 0, c10.errs.join(' | '));


  await browser.close();
  console.log(log.join('\n')); console.log('\n' + log.filter(l => l.startsWith('ok')).length + ' ok, ' + log.filter(l => l.startsWith('FALLA')).length + ' FALLA');
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exit(1); });
