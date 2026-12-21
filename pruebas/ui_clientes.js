// Cartera de clientes (catálogo, alta con sugerencias y liquidación) en Chromium real.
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

  await page.evaluate(() => irA('clientes')); await page.waitForSelector('#v-clientes tr[data-linea]', { timeout: 10000 }); await page.waitForTimeout(400);
  const tabs = await page.$$eval('#mod-tabs [role=tab]', b => b.map(x => x.textContent.replace(/\d+$/, '').trim()));
  check('las pestañas separan Cartera de clientes y Saldos (Rep9)', tabs[0].startsWith('Cartera de clientes') && tabs.some(t => t.startsWith('Saldos (Rep9)')), tabs.join(' | '));
  check('hay botón grande "Agregar nuevo cliente"', !!(await page.$('#v-clientes [data-alta-cliente]')));
  check('la tabla muestra tasa, cuenta STP y correos', /Cuenta STP/.test(await page.textContent('#v-clientes thead')));
  await shot('cc_01_cartera');

  // Alta con sugerencias
  await page.click('#v-clientes [data-alta-cliente]'); await page.waitForSelector('#al-buscar');
  const ref = m.plain(m.run('armarCarteraClientes_()')).filas.find(f => f.tasa > 0 && f.stp && f.correo && f.cliente.length > 8);
  await page.fill('#al-buscar', ref.cliente.split(/\s+/).slice(0, 2).join(' ')); await page.waitForSelector('[data-usar]', { timeout: 5000 });
  await shot('cc_02_sugerencias');
  const idx = await page.$$eval('.al-sug-item', (els, l) => els.findIndex(e => e.textContent.indexOf('Línea ' + l) >= 0), ref.linea);
  await page.click('[data-usar="' + Math.max(idx, 0) + '"]');
  check('al usar la línea anterior se llenan STP y correos', (await page.inputValue('#al-stp')) === ref.stp && (await page.inputValue('#al-correos')) === ref.correo);
  check('propone liquidar la línea anterior con motivo', !!(await page.$('#al-liq')) && (await page.inputValue('#al-motivo')).length > 5);
  await page.fill('#al-linea', '199555'); await page.fill('#al-id', 'C-777');
  await shot('cc_03_alta');
  await page.click('[data-alta-guardar]'); await page.waitForTimeout(1500);
  const c = m.plain(m.run('armarCarteraClientes_()'));
  const n = c.filas.find(f => f.linea === '199555'), a = c.filas.find(f => f.linea === ref.linea);
  check('la línea nueva queda en la cartera con los datos copiados', n && n.stp === ref.stp && n.id === 'C-777', JSON.stringify(n));
  check('la anterior queda liquidada', a && a.estado === 'LIQUIDADA');
  await page.waitForSelector('#v-clientes tr[data-linea]'); await page.waitForTimeout(400);
  await page.click('#v-clientes [data-fcc="liquidadas"]'); await page.waitForTimeout(300);
  check('el filtro Liquidadas la muestra', (await page.$$('#v-clientes tbody tr')).length === 1);
  await shot('cc_04_liquidadas');

  // Ficha: estado, reactivar y liquidar desde el detalle
  await page.click('#v-clientes tr[data-linea="' + ref.linea + '"]'); await page.waitForSelector('#fc-gestion', { timeout: 8000 });
  check('el detalle dice que está liquidada y por qué', /Línea liquidada/.test(await page.textContent('.lateral-cuerpo')));
  await page.evaluate(() => document.querySelector('#fc-gestion').scrollIntoView());
  await shot('cc_05_ficha_liquidada');
  await page.click('[data-reactivar]'); await page.fill('#fc-motivo', 'Prueba de reactivación'); await page.click('[data-confirmar]'); await page.waitForTimeout(1500);
  check('reactivar la regresa a activa', m.plain(m.run('armarCarteraClientes_()')).filas.find(f => f.linea === ref.linea).estado === 'ACTIVA');
  await page.waitForSelector('[data-liquidar]', { timeout: 8000 });
  await page.click('[data-liquidar]'); await page.click('[data-confirmar]'); await page.waitForTimeout(300);
  check('liquidar sin motivo no se permite', m.plain(m.run('armarCarteraClientes_()')).filas.find(f => f.linea === ref.linea).estado === 'ACTIVA');
  await page.fill('#fc-motivo', 'Liquidó y abrió la 199555'); await page.fill('#fc-nueva', '199555');
  await page.evaluate(() => document.querySelector('#fc-gestion').scrollIntoView());
  await shot('cc_06_liquidar');
  await page.click('[data-confirmar]'); await page.waitForTimeout(1500);
  check('liquidar desde el detalle funciona', m.plain(m.run('armarCarteraClientes_()')).filas.find(f => f.linea === ref.linea).estado === 'LIQUIDADA');

  await page.evaluate(() => { cerrarLateral(); irA('cartera'); }); await page.waitForTimeout(800);
  check('la vista de saldos ahora se llama Saldos (Rep9)', /Saldos \(Rep9\)/.test(await page.textContent('#v-cartera h2')));
  await page.setViewportSize({ width: 390, height: 844 }); await page.evaluate(() => irA('clientes')); await page.waitForTimeout(800); await shot('cc_07_movil');
  check('sin errores de JavaScript', !errs.length, errs.slice(0, 3).join(' | '));
  await browser.close();
  console.log(log.join('\n'));
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exitCode = 1; });
