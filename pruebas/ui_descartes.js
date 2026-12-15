// Descartar envío en Chromium real: botones, motivo, sección Descartados, restaurar, historial.
const path = require('path'), fs = require('fs');
const ROOT = path.resolve(__dirname, '..');
const NM = process.env.NODE_MODULES_EXTRA || '/opt/npm-tools/node_modules';
const { chromium } = require(NM + '/playwright');
const { build } = require('./mock');
const inc = n => fs.readFileSync(ROOT + '/' + n + '.html', 'utf8');
const html = inc('index').replace(/<\?!= include\('(\w+)'\); \?>/g, (_, n) => inc(n));
const OUT = process.env.SHOTS || '/tmp/claude-0/shots'; fs.mkdirSync(OUT, { recursive: true });
const m = build({ hoy: '2026-08-26' });
const log = []; const check = (n, ok, x) => { log.push((ok ? 'ok   - ' : 'FALLA - ') + n + (x ? '  ' + x : '')); if (!ok) process.exitCode = 1; };
(async () => {
  const browser = await chromium.launch({ executablePath: '/opt/pw-browsers/chromium', args: ['--no-sandbox'] });
  const page = await (await browser.newContext({ viewport: { width: 1440, height: 900 } })).newPage();
  const errs = []; page.on('pageerror', e => errs.push(e.message));
  await page.route('**/xlsx.full.min.js', r => r.abort()); await page.route('https://fonts.googleapis.com/**', r => r.abort()); await page.route('https://fonts.gstatic.com/**', r => r.abort());
  await page.exposeFunction('__gs', (fn, args) => { try { return JSON.stringify(m.plain(m.run(fn + '(' + args.map(a => JSON.stringify(a === undefined ? null : a)).join(',') + ')'))); } catch (e) { return JSON.stringify({ ok: false, error: String(e.message) }); } });
  const SPLASH = process.env.CON_SPLASH ? '' : '<script>window.SPLASH_MS=0;</script>';
  const mock = SPLASH + `<script>(function(){const mk=(ok,ko)=>new Proxy({},{get:(_,p)=>{if(p==='withSuccessHandler')return f=>mk(f,ko);if(p==='withFailureHandler')return f=>mk(ok,f);return (...a)=>{window.__gs(p,a).then(r=>ok&&ok(JSON.parse(r)))}}});window.google={script:{run:mk(null,null)}};})();</script>`;
  await page.setContent(html.replace('<body>', '<body>' + mock), { waitUntil: 'load' });
  await page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 8000 }); await page.waitForTimeout(600);
  const shot = async (n, full) => page.screenshot({ path: OUT + '/' + n + '.png', fullPage: !!full });
  const cola = () => m.plain(m.run('calcularCola_()'));
  const antes = cola(); const rev = antes.items.filter(i => i.estado === 'REVISAR');
  check('hay avisos por revisar para probar', rev.length >= 2, String(rev.length));
  // un cliente sin correo para tener también un aviso "no se puede enviar"
  const lis = antes.items.find(i => i.estado === 'LISTA');
  m.run("var __lc = leerContactos_; leerContactos_ = function () { const mp = __lc(); mp.set('" + lis.linea + "', { correo: '', stp: '646180153110001997', duplicado: false }); return mp; }");

  await page.evaluate(() => cargarCola(true)); await page.waitForTimeout(500);
  await page.evaluate(() => irA('avisos')); await page.waitForSelector('#v-avisos .av-tabs'); await page.waitForTimeout(500);
  check('hay pestañas de clasificación', (await page.$$('#v-avisos .av-tab')).length >= 4);
  check('Listos para enviar viene agrupado por día de pago', (await page.$$('#v-avisos details.av-grupo')).length >= 1 && /Paga el/.test(await page.textContent('#v-avisos details.av-grupo h3')));
  await shot('ds0_salen_hoy', true);
  await page.click('[data-avtab="atencion"]'); await page.waitForTimeout(300);
  const c1 = cola(), bl = c1.items.filter(i => i.estado === 'BLOQUEADA'), rv = c1.items.filter(i => i.estado === 'REVISAR');
  check('hay uno bloqueado y varios por revisar', bl.length === 1 && rv.length >= 2, bl.length + ' / ' + rv.length);
  const nBtn = (await page.$$('#v-avisos [data-descartar]')).length;
  check('cada aviso de "Revisa" y "No se pueden enviar" tiene su botón Descartar envío', nBtn === bl.length + rv.length, String(nBtn));
  check('hay "Descartar todos" en el grupo con varios', (await page.$$('#v-avisos [data-descartar-grupo="revisar"]')).length === 1);
  check('el menú muestra los avisos que salen hoy (igual que la pestaña)', (await page.textContent('#cuenta-avisos')) === String(c1.stats.porEstado.LISTA || 0));
  await shot('ds1_avisos', true);

  // abrir y validar
  await page.click('#v-avisos [data-descartar="' + rv[0].key + '"]'); await page.waitForSelector('.modal .motivos-desc');
  await shot('ds2_modal');
  check('el modal lista los motivos', (await page.$$('.motivos-desc input')).length === 6);
  await page.click('[data-ds-ok]'); await page.waitForTimeout(200);
  check('sin motivo: avisa y no guarda', /Elige por qué/.test(await page.textContent('#ds-err')) && m.plain(m.run('leerDescartes_()')).length === 0);
  await page.click('.motivos-desc label:last-child'); await page.click('[data-ds-ok]'); await page.waitForTimeout(200);
  check('"Otro" sin detalle: pide el detalle', /un poco más de detalle/.test(await page.textContent('#ds-err')) && m.plain(m.run('leerDescartes_()')).length === 0);
  await page.fill('#ds-det', 'El cliente pidió que no le escribamos hasta el lunes');
  await shot('ds3_modal_otro');
  await page.click('[data-ds-ok]'); await page.waitForTimeout(1200);
  const ds = m.plain(m.run('leerDescartes_()'));
  check('se guardó con motivo, detalle y quién', ds.length === 1 && ds[0].motivo === 'OTRO' && /no le escribamos/.test(ds[0].detalle) && ds[0].usuario, JSON.stringify(ds[0] || {}));
  check('el modal se cerró', (await page.$$('.modal')).length === 0);
  check('ya no aparece en "Revisa antes de enviar"', (await page.$$('#v-avisos [data-descartar="' + rv[0].key + '"]')).length === 0);
  check('aparece en Descartados con su motivo y quién', (await page.click('[data-avtab="descartados"]'), await page.waitForSelector('#sec-descartados'), true) && /no le escribamos/.test(await page.evaluate(() => document.getElementById('sec-descartados').textContent)));
  check('el contador del menú bajó solo si era de los por enviar', (await page.textContent('#cuenta-avisos')) === String(cola().stats.porEstado.LISTA || 0));
  await shot('ds4_descartados', true);
  await page.click('[data-avtab="atencion"]'); await page.waitForTimeout(300);

  // grupo completo con un motivo de lista
  await page.click('#v-avisos [data-descartar-grupo="revisar"]'); await page.waitForSelector('.motivos-desc');
  check('el modal de grupo dice cuántos', /Descartar \d+ envíos/.test(await page.textContent('.modal-cab h2')), await page.textContent('.modal-cab h2'));
  await page.click('.motivos-desc label:nth-child(2)'); await page.click('[data-ds-ok]'); await page.waitForTimeout(1200);
  check('el grupo "Revisa" quedó vacío', (await page.$$('#v-avisos [data-descartar-grupo="revisar"]')).length === 0 && cola().items.filter(i => i.estado === 'REVISAR').length === 0);

  // desde la ficha de la cuota
  await page.click('#v-avisos [data-descartar="' + bl[0].key + '"]'); await page.waitForSelector('.motivos-desc');
  await page.click('.motivos-desc label:nth-child(4)'); await page.click('[data-ds-ok]'); await page.waitForTimeout(1200);
  check('el bloqueado también se descarta', cola().items.find(i => i.key === bl[0].key).estado === 'DESCARTADA');
  check('ya no queda nada que "necesite atención"', cola().items.filter(i => i.estado === 'REVISAR' || i.estado === 'BLOQUEADA').length === 0);
  // "Salen hoy" ahora tiene su propio botón "No enviar" en cada fila
  check('Salen hoy tiene "No enviar" en cada fila', await page.evaluate(() => { const f = [...document.querySelectorAll('#v-avisos tr[data-key]')]; return f.length === 0 || f.every(r => r.querySelector('[data-descartar]')); }));

  // Inicio: sin pendientes de atención
  await page.evaluate(() => irA('hoy')); await page.waitForTimeout(700);
  const g = cola().items.filter(i => i.estado === 'REVISAR' || i.estado === 'BLOQUEADA').length;
  check('Inicio: ya no cuenta los descartados como atención', g === 0);
  await shot('ds5_inicio');

  // restaurar
  await page.evaluate(() => irA('avisos')); await page.waitForSelector('.av-tabs'); await page.click('[data-avtab="descartados"]'); await page.waitForSelector('#sec-descartados'); await page.waitForTimeout(300);
  const nRes = (await page.$$('#sec-descartados [data-restaurar]')).length;
  check('cada descartado tiene Restaurar', nRes === cola().stats.descartadas && nRes >= 3, String(nRes));
  await page.click('#sec-descartados [data-restaurar]'); await page.waitForTimeout(1200);
  check('al restaurar vuelve a la cola', cola().stats.descartadas === nRes - 1 && m.plain(m.run('leerDescartes_()')).some(d => d.estado === 'RESTAURADO'));

  // ficha de cuota de un descartado y de un aviso normal
  const dk = cola().items.find(i => i.estado === 'DESCARTADA');
  await page.evaluate(k => abrirCuota(k), dk.key); await page.waitForSelector('.lateral-pie'); await page.waitForTimeout(500);
  check('la ficha de un descartado muestra quién y por qué', /Descartado por/.test(await page.textContent('.lateral-cuerpo')) && (await page.$$('.lateral-pie [data-restaurar-uno]')).length === 1);
  check('...y no ofrece enviarlo', (await page.$$('.lateral-pie [data-enviar]')).length === 0);
  await shot('ds6_ficha_descartado');
  await page.keyboard.press('Escape'); await page.evaluate(() => cerrarLateral());
  const lk = cola().items.find(i => i.accion);
  await page.evaluate(k => abrirCuota(k), lk.key); await page.waitForSelector('.lateral-pie'); await page.waitForTimeout(400);
  check('la ficha de un aviso pendiente ofrece Descartar envío', (await page.$$('.lateral-pie [data-descartar-uno]')).length === 1);
  await page.click('.lateral-pie [data-descartar-uno]'); await page.waitForSelector('.motivos-desc'); await page.keyboard.press('Escape');
  await page.evaluate(() => { cerrarModal(); cerrarLateral(); });

  // historial
  await page.click('[data-hist-descartes]'); await page.waitForSelector('.modal .tabla'); await page.waitForTimeout(300);
  const filas = await page.$$('.modal .tabla tbody tr');
  check('el historial lista todos (activos y restaurados)', filas.length === m.plain(m.run('leerDescartes_()')).length, String(filas.length));
  check('el historial dice quién, cuándo y por qué', /Otro motivo|El cliente ya pagó|Hay un acuerdo/.test(await page.textContent('.modal .tabla')) && /Restaurado/.test(await page.textContent('.modal .tabla')));
  await shot('ds7_historial');
  await page.evaluate(() => cerrarModal());

  // el cliente paga antes de su segundo aviso: se descarta por adelantado desde "Más adelante"
  const esp = cola().items.find(i => i.estado === 'LISTA' && i.accion === 'PREVENTIVO' && i.fechaPago >= '2026-08-31');
  m.run("var __lb = leerBitacoraMapa_; leerBitacoraMapa_ = function () { const mp = __lb(); mp.set('" + esp.key + "', { previo: { fechaKey: '2026-08-19', total: " + esp.total + " }, vispera: null, ultimo: null, reenvios: 0 }); return mp; }");
  await page.evaluate(() => cargarCola(true)); await page.waitForTimeout(500);
  await page.evaluate(() => irA('hoy')); await page.evaluate(() => irA('avisos')); await page.waitForSelector('#v-avisos .av-tabs'); await page.click('[data-avtab="luego"]'); await page.waitForTimeout(400);
  const det = await page.$('#v-avisos details.av-grupo');
  check('"Más adelante" lista los que esperan su segundo aviso, por día de salida', !!det && /Sale el/.test(await det.textContent()) && cola().items.some(i => i.estado === 'ESPERA_VISPERA'));
  await det.evaluate(e => e.open = true); await page.waitForTimeout(200);
  const bt = await page.$('#v-avisos [data-descartar="' + esp.key + '"]');
  check('tiene el botón "No enviar el segundo aviso"', !!bt && /No enviar el segundo aviso/.test(await bt.textContent()));
  await bt.click(); await page.waitForSelector('.motivos-desc');
  check('el modal habla del siguiente aviso', /No enviar el siguiente aviso/.test(await page.textContent('.modal-cab h2')) && /todavía no sale/.test(await page.textContent('.modal-cuerpo')));
  await shot('ds8_futuro');
  await page.click('.motivos-desc input[value=PAGADO]'); await page.fill('#ds-det', 'Pagó el lunes por SPEI'); await page.click('[data-ds-ok]'); await page.waitForTimeout(1200);
  const dx = cola().items.find(i => i.key === esp.key);
  check('queda descartado el segundo aviso con su motivo', dx.estado === 'DESCARTADA' && dx.accionDescartada === 'VISPERA' && dx.descarte.motivo === 'PAGADO');
  await page.click('[data-avtab="descartados"]'); await page.waitForSelector('#sec-descartados');
  check('aparece en Descartados como segundo aviso', /Segundo aviso descartado/.test(await page.evaluate(() => document.getElementById('sec-descartados').textContent)));

  check('sin errores de JavaScript', errs.length === 0, errs.join(' | '));
  console.log(log.join('\n')); await browser.close();
})().catch(e => { console.log('CRASH', e.stack || e.message); process.exit(1); });
