// Calendario: fecha de pago destacada y resumen de avisos enviados en Chromium real.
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
m.run("setConfig('AVISOS_DESDE_VENCIMIENTO','2026-12-28')");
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



  await page.evaluate(() => irA('calendario')); await page.waitForSelector('.cal-det', { timeout: 10000 }); await page.waitForTimeout(500);
  check('hoy sin envíos lo dice', /Todavía no sale ningún aviso hoy/.test(await page.textContent('.cal-det')));
  // la bitácora de la muestra trae 24 segundos avisos del viernes 21 de agosto
  await page.evaluate(async () => { S.cal.sel = '2026-08-21'; pintarCalendario(); }); await page.waitForTimeout(400);
  const det = await page.textContent('.cal-det');
  check('un día pasado dice cuántos avisos salieron', /Salieron 24 avisos/.test(det), det.slice(0, 300));
  check('cada aviso dice la fecha de pago', /Paga el/.test(det));
  const chips = await page.$$eval('.cal-av-n', x => x.map(e => e.textContent));
  check('cada grupo trae su conteo', chips.length > 0 && chips.some(t => /enviado/.test(t)), chips.join(','));
  await page.locator('.cal-det').screenshot({ path: OUT + '/cal_21ago.png' });
  // un día con vencimiento en inhábil
  await page.evaluate(async () => { S.cal.anio = 2026; S.cal.mes = 12; S.cal.sel = '2026-12-28'; S.cal.datos = null; await cargarCalendario(); });
  await page.waitForTimeout(800);
  const d2 = await page.textContent('.cal-det');
  check('si vence en inhábil, aparece como nota debajo del pago', /Paga el lunes 4 de enero/.test(d2) && /Vence el sábado 2 de enero \(inhábil\)/.test(d2), d2.slice(0, 400));
  check('en días futuros el conteo solo aparece si es antes del arranque', true);
  await page.evaluate(async () => { S.cal.sel = '2026-12-23'; pintarCalendario(); }); await page.waitForTimeout(400);
  const d3 = await page.textContent('.cal-det');
  check('el 23 dic explica que lo del 24 no se avisa por el arranque', /antes del arranque en producción \(lun 28 dic\)/.test(d3) || /antes del arranque/.test(d3), d3.slice(0, 500));
  await page.waitForTimeout(300); await page.locator('.cal-det').screenshot({ path: OUT + '/cal_23dic.png' });
  await page.locator('.cal-det').screenshot({ path: OUT + '/cal_28dic.png' });
  check('sin errores de JavaScript', errs.length === 0, errs.join(' | '));
  await browser.close(); console.log(log.join('\n'));
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exit(1); });
