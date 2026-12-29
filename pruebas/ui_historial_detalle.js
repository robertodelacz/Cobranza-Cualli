// Historial: detalle de cada envío en Chromium real.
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
m.run("setConfig('MODO_PRUEBA','FALSE'); setConfig('BCC_FIJO','gerente@cualli.mx, otro@cualli.mx')");
const IT = m.plain(m.run('calcularCola_()')).items.find(i => i.accion && i.estado === 'LISTA');
m.run('enviarAvisos(' + JSON.stringify([IT.key]) + ', {})');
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



  await page.evaluate(() => irA('historial')); await page.waitForSelector('#v-historial tr[data-hist]', { timeout: 10000 });
  await page.click('#v-historial tr[data-hist]'); await page.waitForSelector('.lateral .det-l', { timeout: 5000 });
  const t = await page.textContent('.lateral');
  check('el detalle muestra a quién se envió', /A quién se envió/.test(t) && /@/.test(t));
  check('muestra la copia oculta', /gerente@cualli\.mx/.test(t), t.slice(0, 200));
  check('muestra el monto y su desglose', /Total/.test(t) && /Cuota/.test(t));
  check('tiene botón para ver la ficha', !!(await page.$('[data-det-ficha]')));
  await page.waitForTimeout(800); await page.screenshot({ path: OUT + '/hist_detalle.png' });
  await page.evaluate(() => cerrarLateral()); await page.waitForTimeout(200);
  const filas = await page.$$('#v-historial tr[data-hist]'); await filas[filas.length - 1].click(); await page.waitForSelector('.lateral .det-l');
  check('en envíos viejos explica que no se anotaba la copia oculta', /No quedó anotada/.test(await page.textContent('.lateral')));
  await page.evaluate(() => cerrarLateral());
  check('sin errores de JavaScript', errs.length === 0, errs.join(' | '));
  await browser.close(); console.log(log.join('\n'));
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exit(1); });
