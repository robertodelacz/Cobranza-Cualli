// Rebotes: Historial y Datos faltantes en Chromium real.
const path = require('path'), fs = require('fs');
const ROOT = path.resolve(__dirname, '..');
const NM = process.env.NODE_MODULES_EXTRA || '/opt/npm-tools/node_modules';
let pw; try { pw = require(NM + '/playwright'); } catch (e) { pw = require(NM + '/playwright-core'); }
const { chromium } = pw;
const { build } = require('./mock');
const inc = n => fs.readFileSync(ROOT + '/' + n + '.html', 'utf8');
const html = inc('index').replace(/<\?!= include\('(\w+)'\); \?>/g, (_, n) => inc(n));
const OUT = process.env.SHOTS || '/tmp/claude-0/shots'; fs.mkdirSync(OUT, { recursive: true });
const m = build({ hoy: '2026-08-26', dias: '1,4', conteo: 'NATURALES' });
m.run('inicializarV2()');
m.run("setConfig('MODO_PRUEBA','FALSE')");
const IT0 = m.plain(m.run('calcularCola_()')).items.find(i => i.accion && i.estado === 'LISTA');
m.run('guardarContacto(' + JSON.stringify(IT0.linea) + ',' + JSON.stringify(IT0.cliente) + ',"javier.ramos@pretenblock.mx, bueno@cliente.mx","646180153110000777")');
m.run('enviarAvisos(' + JSON.stringify([IT0.key]) + ', {})');
m.ctx.__cuerpo = 'Tu mensaje no se entregó a javier.ramos@pretenblock.mx porque no encontramos el dominio pretenblock.mx.\nLa respuesta fue: DNS Error NXDOMAIN';
m.run("GmailApp = { search: () => [{ getMessages: () => [{ getFrom: () => 'mailer-daemon@googlemail.com', getSubject: () => 'Delivery Status Notification', getPlainBody: () => __cuerpo, getDate: () => new Date(), getHeader: () => '' }] }] };");
const log = []; const check = (n, ok, x) => { log.push((ok ? 'ok   - ' : 'FALLA - ') + n + (x ? '  ' + x : '')); if (!ok) process.exitCode = 1; };

(async () => {
  const browser = await chromium.launch({ executablePath: process.env.CHROME || '/opt/pw-browsers/chromium', args: ['--no-sandbox'] });
  const ctx = await browser.newContext({ viewport: { width: 1440, height: 900 } }); const page = await ctx.newPage();
  const errs = []; page.on('pageerror', e => errs.push('pageerror: ' + e.message));
  page.on('console', c => { if (c.type() === 'error' && !/ERR_FAILED|ERR_TUNNEL|ERR_NAME|ERR_INTERNET|Failed to load resource/.test(c.text())) errs.push('console: ' + c.text()); });
  await ctx.route(/googleapis|gstatic|cualli\.mx|accounts\.google\.com|cdnjs|jsdelivr/, r => r.abort());
  await page.exposeFunction('__gs', (fn, args) => { try { return JSON.stringify(m.plain(m.run(fn + '(' + args.map(a => JSON.stringify(a === undefined ? null : a)).join(',') + ')'))); } catch (e) { return JSON.stringify({ ok: false, error: 'EXC ' + e.message }); } });
  const mock = '<script>window.SPLASH_MS=0;</script>' + `<script>(function(){const mk=(ok,ko)=>new Proxy({},{get:(_,p)=>{if(p==='withSuccessHandler')return f=>mk(f,ko);if(p==='withFailureHandler')return f=>mk(ok,f);return (...a)=>{window.__gs(p,a).then(s=>ok&&ok(JSON.parse(s)),e=>ko&&ko(e));};}});window.google={script:{run:mk(null,null)}};})();</script>`;
  await page.setContent(html.replace('<body>', '<body>' + mock), { waitUntil: 'load' });
  await page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 15000 }); await page.waitForTimeout(800);
  const shot = async n => page.screenshot({ path: OUT + '/' + n + '.png' });



  await page.evaluate(() => { S.filtroHist.status = 'REBOTADO'; irA('historial'); }); await page.waitForSelector('[data-revisar-rebotes]', { timeout: 10000 });
  check('dice que la revisión es automática o cómo se enciende', /revisión automática|revisa sola cada hora/.test(await page.textContent('.ne-estado')));
  await page.click('[data-revisar-rebotes]'); await page.waitForTimeout(1800);
  check('tras revisar queda encendida y con la hora', /revisa sola cada hora/.test(await page.textContent('.ne-estado')) && /Última revisión: hoy a las/.test(await page.textContent('.ne-estado')), await page.textContent('.ne-estado'));
  check('se instaló la revisión cada hora', m.plain(m.run("cfgBool_('REVISAR_REBOTES', false)")) === true);
  check('avisa cuántos rebotaron', /1 correo no se entregó/.test(await page.textContent('body')));
  const hist = await page.textContent('#v-historial tbody');
  check('el Historial los muestra con filtro "No entregados"', /No entregado/.test(hist) && /pretenblock/.test(hist), hist.slice(0, 200));
  await page.waitForTimeout(500); await page.screenshot({ path: OUT + '/reb_historial.png', clip: { x: 0, y: 150, width: 1440, height: 500 } });
  await page.evaluate(async () => { S.resumen = await new Promise(r => google.script.run.withSuccessHandler(r).getResumenInicio()); irA('hoy'); }); await page.waitForTimeout(600);
  const ini = await page.textContent('#v-hoy');
  check('Inicio avisa que un aviso no llegó', /1 aviso no le llegó al cliente/.test(ini) && /pretenblock/.test(ini));
  await page.waitForTimeout(400); await page.screenshot({ path: OUT + '/reb_inicio.png', clip: { x: 0, y: 140, width: 1440, height: 260 } });
  await page.click('[data-no-entregados]'); await page.waitForTimeout(300); await page.waitForSelector('.rebote-info', { timeout: 10000 });
  const d = await page.textContent('#v-datos');
  check('Datos faltantes lista el correo que rebotó y por qué', /javier\.ramos@pretenblock\.mx/.test(d) && /dominio del correo no existe/.test(d));
  const val = await page.inputValue('#v-datos [data-campo="correos"]');
  check('el campo trae el correo actual para corregirlo', /pretenblock/.test(val), val);
  await page.screenshot({ path: OUT + '/reb_datos.png' });
  await page.fill('#v-datos [data-campo="correos"]', 'javier.ramos@pretenblock.com.mx, bueno@cliente.mx');
  await page.click('#v-datos [data-guardar-fila]'); await page.waitForTimeout(1500);
  const a = m.plain(m.run('auditarCatalogos_()'));
  check('al guardar el correo corregido sale de la lista', a.rebotados.length === 0);
  check('sin errores de JavaScript', errs.length === 0, errs.join(' | '));
  await browser.close(); console.log(log.join('\n'));
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exit(1); });
