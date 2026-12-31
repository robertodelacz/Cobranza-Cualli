// Sección Probar el correo, en Chromium real.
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


  if (process.env.SIN_VISTA_CORREO) await page.evaluate(() => Object.defineProperty(HTMLIFrameElement.prototype, 'srcdoc', { set(v) { window.__vista = v; } }));   // sin GPU, Chromium se cierra con el iframe
  await page.evaluate(() => { S.cfgTab = 'correo'; irA('config'); }); await page.waitForSelector('#pc-enviar', { timeout: 8000 });
  const vista = () => page.evaluate(() => window.__vista || document.querySelector('#pc-vista').srcdoc);
  await page.fill('#pc-titulo', 'Tu próximo pago'); await page.press('#pc-titulo', 'Tab'); await page.waitForTimeout(400);
  check('la vista cambia con el título', /Tu próximo pago/.test(await vista()));
  const ta = '[data-pc-txt="1"]', v0 = await page.inputValue(ta); await page.fill(ta, v0.replace('Por medio del presente le recordamos', 'Le recordamos')); await page.press(ta, 'Tab'); await page.waitForTimeout(400);
  check('cambia el texto', />Le recordamos que/.test(await vista()));
  const op = await page.evaluate(() => S.pc.o.avisos[2]); await page.fill('#pc-key', op.linea); await page.press('#pc-key', 'Tab'); await page.waitForTimeout(900);
  const v1 = await vista(); check('jala un aviso y conserva los cambios', v1.includes(op.linea) && />Le recordamos que/.test(v1) && /Tu próximo pago/.test(v1));
  await page.evaluate(() => document.querySelector('#pc-panel').scrollIntoView()); await page.waitForTimeout(300); await shot('probar_correo');
  const n0 = m.mails.length; await page.fill('#pc-para', 'cliente@gmail.com'); await page.click('#pc-enviar'); await page.waitForTimeout(700); check('rechaza un correo externo', m.mails.length === n0 && /solo se mandan a correos/.test(await page.textContent('#pc-err')));
  await page.fill('#pc-para', await page.evaluate(() => S.pc.o.yo)); await page.click('#pc-enviar'); await page.waitForTimeout(900); check('envía la prueba', m.mails.length === n0 + 1);
  await page.click('#pc-reset'); await page.waitForTimeout(700); check('vuelve al original', !/Tu próximo pago/.test(await vista()));
  await page.setViewportSize({ width: 390, height: 844 }); await page.waitForTimeout(300); check('sin desborde en celular', await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1));
  check('sin errores de JavaScript', !errs.length, errs.join(' | '));
  await browser.close(); console.log(log.join('\n'));
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exit(1); });
