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


  const its = m.plain(m.run('calcularCola_()')).items.filter(i => i.estado === 'LISTA' && i.accion).slice(0, 4).map(i => i.key);
  m.run('enviarAvisos(' + JSON.stringify(its) + ', {})');
  await page.evaluate(() => { S.cola = null; S.bitacora = null; S.filtroHist.vista = 'dia'; irA('historial'); }); await page.waitForSelector('#v-historial tr[data-hist]', { timeout: 10000 }); await page.waitForTimeout(500);
  const t1 = await page.textContent('#v-historial');
  const mt = t1.match(/(1er|2º) aviso[^V]{0,20}/);
  check('cada envío dice qué aviso es con su anticipación', /1er aviso · \d+ días? antes|2º aviso · \d+ días? antes/.test(t1), mt && mt[0]);
  check('y cuándo vence y paga', /Vence (y paga )?(lun|mar|mié|jue|vie|sáb|dom)/.test(t1));
  check('y en qué van sus dos avisos', (await page.$$('.hist-cuota')).length > 0, (await page.$$eval('.hist-cuota', e => e.slice(0, 2).map(x => x.textContent).join(' | '))));
  const tb = await page.$('#v-historial .tabla-wrap'); await tb.screenshot({ path: OUT + '/hist_dia.png' });
  await page.click('[data-hvista="cuota"]'); await page.waitForTimeout(400);
  const t2 = await page.textContent('#v-historial');
  check('vista por cliente con filtros y columnas de 1er y 2º aviso', /Salió el 1º, falta el 2º/.test(t2) && /1er aviso/.test(t2) && /2º aviso/.test(t2));
  await page.screenshot({ path: OUT + '/hist_cuota.png' });
  await page.click('[data-hcuota="completo"]'); await page.waitForTimeout(300);
  const filas = await page.$$('#v-historial tr[data-hficha]');
  check('filtro por estado muestra sus cuotas', filas.length >= 1, filas.length + ' filas');
  check('sin errores de JavaScript', !errs.length, errs.join(' | '));
  await browser.close(); console.log(log.join('\n'));
})();
