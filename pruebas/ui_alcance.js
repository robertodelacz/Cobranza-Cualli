// Alcance del Rep1: día de envío y día de vencimiento dichos por separado, en Inicio y Calendario.
const path = require('path'), fs = require('fs');
const ROOT = path.resolve(__dirname, '..');
const NM = process.env.NODE_MODULES_EXTRA || '/opt/npm-tools/node_modules';
let pw; try { pw = require(NM + '/playwright'); } catch (e) { pw = require(NM + '/playwright-core'); }
const { chromium } = pw;
const { build } = require('./mock');
const inc = n => fs.readFileSync(ROOT + '/' + n + '.html', 'utf8');
const html = inc('index').replace(/<\?!= include\('(\w+)'\); \?>/g, (_, n) => inc(n));
const OUT = process.env.SHOTS || '/tmp/claude-0/shots'; fs.mkdirSync(OUT, { recursive: true });
const m = build({ hoy: '2026-12-31', dias: '3,1', conteo: 'NATURALES' });
m.run('inicializarV2()');
m.run("maxFechaRep1_ = () => '2027-01-08'");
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
  const txt = s => page.$eval(s, e => e.innerText.replace(/\s+/g, ' ')), ancho = () => page.evaluate(() => document.documentElement.scrollWidth - innerWidth);
  await page.waitForSelector('#cobertura-root .cb-dia');
  const revisar = async (donde, t) => {
    check(donde + ': último día de envío y hasta qué vencimiento', /Ya puedes mandar avisos hasta el domingo 3 de enero/.test(t) && /quienes vencen hasta el viernes 8 de enero/.test(t), t.slice(0, 160));
    check(donde + ': explica qué pasa con quienes vencen el 4', /Quienes vencen el lunes 4 de enero no quedan fuera: su último aviso sale el domingo 3 de enero/.test(t));
  };
  const ini = await txt('#cobertura-root'); await revisar('Inicio', ini);
  check('Inicio: filtro del Rep1 nuevo y envíos que salen con él', /05\/01\/2027 al 10\/01\/2027; con él salen los avisos del lun 4 ene al mar 5 ene/.test(ini), ini.slice(-420));
  await (await page.$('#cobertura-root')).screenshot({ path: OUT + '/alc_inicio.png' });
  await page.evaluate(() => { S.cal = { anio: 2027, mes: 1, sel: '2027-01-03', datos: null }; irA('calendario'); }); await page.waitForSelector('.cal-alcance'); await page.waitForTimeout(400);
  await revisar('Calendario', await txt('.cal-alcance'));
  check('Calendario: el domingo 3 salen los avisos de quien paga el 4 y el 8', /lunes 4 de enero/.test(await txt('.cal-det')) && /viernes 8 de enero/.test(await txt('.cal-det')));
  await page.screenshot({ path: OUT + '/alc_cal.png', fullPage: true });
  await page.evaluate(() => { S.cal = { anio: 2027, mes: 3, sel: '2027-03-03', datos: null }; return cargarCalendario(); });
  check('Calendario de otro mes: sin errores ni fechas vacías', !/undefined|NaN/.test(await txt('#v-calendario')) && !/marzo se carga/.test(await txt('.cal-alcance')), await txt('.cal-alcance'));
  await page.setViewportSize({ width: 390, height: 844 });
  await page.evaluate(() => { S.cal = { anio: 2027, mes: 1, sel: '2027-01-04', datos: null }; return cargarCalendario(); }); await page.waitForTimeout(300);
  check('Celular: el Calendario no se desborda', (await ancho()) <= 0); await page.screenshot({ path: OUT + '/alc_cel.png' });
  await page.evaluate(() => irA('hoy')); await page.waitForSelector('#cobertura-root .cb-dia'); await page.waitForTimeout(300);
  check('Celular: el Inicio no se desborda', (await ancho()) <= 0); await (await page.$('#cobertura-root')).screenshot({ path: OUT + '/alc_cel_ini.png' });
  check('sin errores de JavaScript', !errs.length, errs.join(' | '));
  console.log(log.join('\n')); await browser.close();
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exit(1); });
