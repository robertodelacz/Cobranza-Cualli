// Botón Actualizar: trae lo nuevo sin cambiar de pantalla en Chromium real.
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


  check('el botón Actualizar está en el encabezado', !!(await page.$('#btn-actualizar')));
  check('dice la hora de la última actualización', /Última actualización/.test(await page.getAttribute('#btn-actualizar', 'title')));
  // En Historial: otra persona envía un aviso mientras tanto
  await page.evaluate(() => irA('historial')); await page.waitForSelector('#v-historial .tabla, #v-historial .vacio', { timeout: 10000 });
  await page.click('#v-historial [data-st="ENVIADO"]'); await page.waitForTimeout(200);
  const antes = (await page.$$('#v-historial tbody tr')).length;
  m.run("setConfig('MODO_PRUEBA','FALSE')");
  const it = m.plain(m.run('calcularCola_()')).items.find(i => i.accion && i.estado === 'LISTA');
  m.run('enviarAvisos(' + JSON.stringify([it.key]) + ', {})');
  await page.click('#btn-actualizar'); await page.waitForTimeout(1500);
  const despues = (await page.$$('#v-historial tbody tr')).length;
  check('se queda en Historial', await page.evaluate(() => S.vista) === 'historial');
  check('conserva el filtro Enviados', await page.evaluate(() => S.filtroHist.status) === 'ENVIADO');
  check('aparece el envío nuevo', despues === antes + 1, antes + ' → ' + despues);
  check('avisa que se actualizó', /actualizada a las/.test(await page.textContent('body')));
  // Con un panel abierto no actualiza
  await page.evaluate(() => irA('clientes')); await page.waitForSelector('#v-clientes tr[data-linea]', { timeout: 10000 });
  await page.click('#v-clientes tr[data-linea]'); await page.waitForTimeout(800);
  await page.evaluate(() => actualizarTodo()); await page.waitForTimeout(500);   // el panel tapa el encabezado; por si se llama con el teclado
  check('con un panel abierto pide cerrarlo primero', /Cierra el panel abierto/.test(await page.textContent('body')));
  await page.keyboard.press('Escape'); await page.waitForTimeout(300);
  await page.screenshot({ path: OUT + '/actualizar.png', clip: { x: 0, y: 0, width: 1440, height: 150 } });
  check('sin errores de JavaScript', errs.length === 0, errs.join(' | '));
  await browser.close(); console.log(log.join('\n'));
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exit(1); });
