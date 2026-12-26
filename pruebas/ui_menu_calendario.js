// Menú: Calendario como opción principal en Chromium real.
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


  const top = await page.$$eval('[data-mod], .mod-btn, nav [role=tab]', x => x.map(e => e.textContent.trim()).filter(Boolean));
  console.log('menu:', JSON.stringify(top.slice(0, 12)));
  await page.screenshot({ path: OUT + '/menu_inicio.png' });
  await page.evaluate(() => irA('calendario')); await page.waitForSelector('.cal-det', { timeout: 10000 }); await page.waitForTimeout(400);
  for (const w of [1280, 1440, 1600, 1760, 1920]) {
    await page.setViewportSize({ width: w, height: 900 }); await page.waitForTimeout(300);
    const solapa = await page.evaluate(() => { const its = [...document.querySelectorAll('.nav-item')]; const last = its[its.length - 1].getBoundingClientRect();
      const otros = [...document.querySelectorAll('.cab-acciones, .cab-der, .cab-dia, #btn-buscar, [data-ayuda-global]')].map(e => e.getBoundingClientRect()).filter(r => r.width);
      return { right: Math.round(last.right), minOtros: otros.length ? Math.round(Math.min(...otros.map(r => r.left))) : null, cabe: its.every(e => e.scrollWidth <= e.clientWidth + 1) }; });
    console.log(w, JSON.stringify(solapa));
    await page.screenshot({ path: OUT + '/menu_' + w + '.png', clip: { x: 0, y: 0, width: w, height: 150 } });
  }
  check('sin errores de JavaScript', errs.length === 0, errs.join(' | '));
  await browser.close(); console.log(log.join('\n'));
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exit(1); });
