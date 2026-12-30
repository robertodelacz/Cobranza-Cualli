// Líneas de fondeo: revisar, marcar y apartar en Chromium real.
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
const L = [...new Set(m.plain(m.run('calcularCola_()')).items.map(i => i.linea))];
const IDS = {}; IDS[L[0]] = 'C-07-036'; IDS[L[1]] = 'C-06-002';
m.run('leerIdsClientes_ = function () { return { ok: true, ids: ' + JSON.stringify(IDS) + ' }; }');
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


  const faltan = m.plain(m.run('getCatalogos()')).auditoria.sinCorreo.map(x => x.linea);
  m.ctx.__filas = [['No. de Contrato', 'Estatus', 'Cliente', 'Tasa ', 'Correo', 'Cuenta Clabe STP Pago Cliente'], [faltan[0], 'Activo', 'A', 0.36, 'pagos@empresa.mx\ncontador@empresa.mx', '646180153110006523'], [faltan[1], 'Activo', 'B', 0.3, 'b@cliente.mx', '']];
  m.run('SpreadsheetApp.openById = () => ({ getSheets: () => [{ getSheetId: () => 1105318301, getDataRange: () => ({ getValues: () => __filas, getDisplayValues: () => __filas.map(r => r.map(String)) }) }] });');
  await page.evaluate(() => { S.listaDatos = 'sinCorreo'; irA('datos'); }); await page.waitForSelector('[data-vincular-todo]', { timeout: 8000 });
  check('hay botón Vincular por cliente y para todos', (await page.$$('[data-vincular]')).length > 2);
  await page.click('[data-vincular-todo]'); await page.waitForTimeout(800);
  const v0 = await page.inputValue('.fila-datos[data-fila="' + faltan[0] + '"] [data-campo="correos"]');
  check('precarga el correo del Maestro', v0 === 'pagos@empresa.mx, contador@empresa.mx', v0);
  const s0 = await page.$('.fila-datos[data-fila="' + faltan[0] + '"] [data-campo="stp"]');
  check('precarga la STP si la pide', !s0 || (await s0.inputValue()) === '646180153110006523');
  const n2 = await page.textContent('.fila-datos[data-fila="' + faltan[2] + '"]');
  check('dice cuando la línea no está en el Maestro', /no está en el Maestro/.test(n2));
  const antes = m.plain(m.run('getCatalogos()')).auditoria.sinCorreo.length;
  check('no guarda nada solo con vincular', antes === faltan.length);
  await page.evaluate(() => window.scrollTo(0, 0)); await page.waitForTimeout(300);
  const box = await (await page.$('.vinc-barra')).boundingBox();
  await page.screenshot({ path: OUT + '/vincular.png', clip: { x: 0, y: Math.max(0, box.y - 10), width: 1440, height: 560 } });
  await page.click('.fila-datos[data-fila="' + faltan[0] + '"] [data-guardar-fila]'); await page.waitForTimeout(800);
  check('al guardar sale de la lista', m.plain(m.run('getCatalogos()')).auditoria.sinCorreo.length === antes - 1);
  check('sin errores de JavaScript', !errs.length, errs.join(' | '));
  await browser.close(); console.log(log.join('\n'));
})();
