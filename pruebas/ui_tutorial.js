// Tutorial por todas las secciones y ayuda "Para qué sirve cada sección", en Chromium real.
const path = require('path'), fs = require('fs');
const ROOT = path.resolve(__dirname, '..');
const NM = process.env.NODE_MODULES_EXTRA || '/opt/npm-tools/node_modules';
const XLSX_DIR = process.env.XLSX_DIR || '/tmp/claude-0/-home-claude/6575ef0f-af4e-54d4-a831-ca08dafd1df5/scratchpad/ui/node_modules/xlsx';
const { chromium } = require(NM + '/playwright');
const XLSX = require(XLSX_DIR);
const { build } = require('./mock');
const inc = n => fs.readFileSync(ROOT + '/' + n + '.html', 'utf8');
const html = inc('index').replace(/<\?!= include\('(\w+)'\); \?>/g, (_, n) => inc(n));
const OUT = process.env.SHOTS || '/tmp/claude-0/shots'; fs.mkdirSync(OUT, { recursive: true });
const TMP = fs.mkdtempSync(path.join(require('os').tmpdir(), 'sg-'));
const m = build({ hoy: '2026-08-26', dias: '1,4', conteo: 'NATURALES' });
m.run('inicializarV2()');
const log = []; const check = (n, ok, x) => { log.push((ok ? 'ok   - ' : 'FALLA - ') + n + (x ? '  ' + x : '')); if (!ok) process.exitCode = 1; };

(async () => {
  const browser = await chromium.launch({ executablePath: '/opt/pw-browsers/chromium', args: ['--no-sandbox'] });
  const ctx = await browser.newContext({ viewport: { width: 1440, height: 900 } }); const page = await ctx.newPage();
  const errs = []; page.on('pageerror', e => errs.push('pageerror: ' + e.message));
  page.on('console', c => { if (c.type() === 'error' && !/ERR_FAILED|ERR_TUNNEL|ERR_NAME|ERR_INTERNET/.test(c.text())) errs.push('console: ' + c.text()); });
  await page.route('**/xlsx.full.min.js', r => r.fulfill({ path: XLSX_DIR + '/dist/xlsx.full.min.js', contentType: 'application/javascript' }));
  await page.route('https://fonts.googleapis.com/**', r => r.abort()); await page.route('https://fonts.gstatic.com/**', r => r.abort());
  await ctx.route(/cualli\.mx|accounts\.google\.com/, r => r.abort());
  await page.exposeFunction('__gs', (fn, args) => { try { return JSON.stringify(m.plain(m.run(fn + '(' + args.map(a => JSON.stringify(a === undefined ? null : a)).join(',') + ')'))); } catch (e) { return JSON.stringify({ ok: false, error: 'EXC ' + e.message }); } });
  const mock = '<script>window.SPLASH_MS=0;</script>' + `<script>(function(){const mk=(ok,ko)=>new Proxy({},{get:(_,p)=>{if(p==='withSuccessHandler')return f=>mk(f,ko);if(p==='withFailureHandler')return f=>mk(ok,f);return (...a)=>{window.__gs(p,a).then(s=>ok&&ok(JSON.parse(s)),e=>ko&&ko(e));};}});window.google={script:{run:mk(null,null)}};})();</script>`;
  await page.setContent(html.replace('<body>', '<body>' + mock), { waitUntil: 'load' });
  await page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 8000 }); await page.waitForTimeout(800);
  const shot = async n => page.screenshot({ path: OUT + '/' + n + '.png' });
  await page.evaluate(() => abrirTour(0)); await page.waitForSelector('.tour-card', { timeout: 5000 });
  const titulos = [];
  for (let n = 0; n < 20; n++) {
    titulos.push(await page.textContent('.tour-card h3'));
    if (n === 4) await shot('tu1_hoy');
    if (n === 6) await shot('tu2_cobranza');
    const txt = (await page.textContent('[data-tour-sig]')).trim();
    if (txt === 'Terminar') break;
    await page.click('[data-tour-sig]'); await page.waitForTimeout(450);
  }
  check('el tutorial recorre las cuatro secciones', ['Cobranza', 'Clientes y consulta', 'Administración', 'Pestañas de Hoy'].every(t => titulos.includes(t)), titulos.join(' | '));
  check('explica el Seguimiento por partes y el Centro de avisos', titulos.includes('Seguimiento, por partes') && titulos.includes('Centro de avisos'));
  await page.click('[data-tour-sig]'); await page.waitForTimeout(400);
  check('al terminar vuelve a Hoy', await page.evaluate(() => S.vista) === 'hoy' && !(await page.$('.tour-card')));
  // Ayuda
  await page.click('#btn-ayuda2'); await page.waitForSelector('.ayuda-mod');
  const ay = await page.textContent('.modal');
  check('la ayuda explica cada sección por módulo', (await page.$$('.ayuda-mod')).length === 5 && /Historial de envíos/.test(ay) && /Qué cambió/.test(ay) && /Agregar acción/.test(ay) && /Importar desde Excel/.test(ay));
  check('el Historial de envíos aparece dentro de Hoy', await page.evaluate(() => { const m = document.querySelector('.ayuda-mod'); return /Historial de envíos/.test(m.textContent); }));
  await page.waitForTimeout(700); await shot('tu3_ayuda');
  await page.click('.ayuda-mod [data-ir-ayuda="seg"]'); await page.waitForTimeout(500);
  check('tocar el nombre de una sección te lleva a ella', await page.evaluate(() => S.vista) === 'seg');
  // Rol Cobranza: solo ve sus secciones en la ayuda
  await page.evaluate(() => { S.estado.usuario.rol = 'COBRANZA'; });
  await page.evaluate(() => abrirAyuda()); await page.waitForSelector('.ayuda-mod');
  const mods = await page.$$eval('.ayuda-mod .am-cab b', e => e.map(x => x.textContent));
  check('con rol Cobranza la ayuda solo muestra lo suyo', mods.length === 3 && !mods.includes('Hoy') && !mods.includes('Administración'), mods.join(','));
  await page.evaluate(() => cerrarModal());
  await page.setViewportSize({ width: 390, height: 800 }); await page.evaluate(() => abrirAyuda()); await page.waitForSelector('.ayuda-mod'); await page.waitForTimeout(300);
  check('en celular no hay desplazamiento horizontal', await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1));
  await shot('tu4_celular');
  check('sin errores de JavaScript', errs.length === 0, errs.slice(0, 3).join(' | '));
  console.log(log.join('\n')); console.log('\n' + log.filter(l => l.startsWith('ok')).length + ' ok, ' + log.filter(l => l.startsWith('FALLA')).length + ' FALLA');
  await browser.close();
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exit(1); });
