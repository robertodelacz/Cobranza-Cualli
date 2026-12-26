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


  await page.evaluate(() => irA('clientes')); await page.waitForSelector('#v-clientes tr[data-linea]', { timeout: 10000 }); await page.waitForTimeout(400);
  const ban = await page.textContent('#ccli-fondeo').catch(() => '');
  check('aviso de revisión con las líneas encontradas', /Encontré 2 líneas de fondeo/.test(ban) && /C-/.test(ban), ban);
  await shot('fo_01_aviso');
  await page.click('[data-ver-fondeo]'); await page.waitForTimeout(300);
  const filas = await page.$$eval('#v-clientes tbody tr', t => t.map(x => x.dataset.linea));
  check('el filtro Fondeo muestra solo esas líneas', filas.length === 2 && filas.indexOf(L[0]) >= 0, filas.join(','));
  check('se ve el chip "Fondeo, por revisar"', /Fondeo, por revisar/.test(await page.textContent('#v-clientes tbody')));
  await shot('fo_02_lista');
  // Una sí es de cobranza: se marca desde la ficha
  await page.click('#v-clientes tr[data-linea="' + L[1] + '"]'); await page.waitForSelector('#fc-tipo', { timeout: 8000 });
  await page.evaluate(() => document.querySelector('#fc-tipo').scrollIntoView());
  await shot('fo_03_ficha');
  await page.click('[data-tipo-linea="COBRANZA"]'); await page.waitForTimeout(1500);
  check('la ficha ya dice Cobranza', /Cobranza/.test(await page.textContent('#fc-tipo')) && /ID parece de fondeo/.test(await page.textContent('#fc-tipo')));
  await page.keyboard.press('Escape'); await page.waitForTimeout(400);
  await page.evaluate(() => irA('clientes')); await page.waitForSelector('#ccli-fondeo', { timeout: 8000 }); await page.waitForTimeout(400);
  await page.click('[data-activar-fondeo="1"]'); await page.waitForTimeout(1800);
  const cola = m.plain(m.run('calcularCola_()')).items;
  check('al apartar, la de fondeo sale de los avisos y la corregida sigue', !cola.some(i => i.linea === L[0]) && cola.some(i => i.linea === L[1]));
  await page.waitForSelector('#ccli-fondeo'); 
  check('el aviso cambia a "apartadas"', /apartadas/.test(await page.textContent('#ccli-fondeo')));
  await shot('fo_04_apartadas');
  const hoja = m.plain(m.run('armarHojaTrabajo_()')).filas.filter(f => f.linea === L[0]);
  check('sigue en la hoja de trabajo con su cálculo', hoja.length > 0 && hoja[0].estado === 'FONDEO' && hoja[0].total > 0);
  check('sin errores de JavaScript', errs.length === 0, errs.join(' | '));
  await browser.close();
  console.log(log.join('\n'));
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exit(1); });
