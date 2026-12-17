// Mañana de un día de descarga: los reportes del día anterior se muestran como "toca hoy", no como falla.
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
const m = build({ hoy: '2026-12-17', dias: '1,4', conteo: 'NATURALES' });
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
  const txt = async sel => (await page.textContent(sel)).replace(/\s+/g, ' ');
  // Caso 1: jueves por la mañana, con el Rep1 del lunes y el Rep9 de ayer (lo normal antes de descargar)
  await page.evaluate(() => {
    const c = S.estado.cortes; Object.assign(c.rep1, { cargado: true, fechaKey: '2026-12-14', fechaHora: '2026-12-14T17:56:00', edad: 3, max: null, ok: false, cubreHasta: '2026-12-20', rango: '2026-12-15 a 2026-12-21' });
    Object.assign(c.rep9, { cargado: true, fechaKey: '2026-12-16', fechaHora: '2026-12-16T19:15:00', edad: 1, max: 0, ok: false });
    S.cola = null; pintarCtx(); pintarHoy();
  });
  await page.waitForTimeout(400);
  const hero = await txt('.hero2'), ctxt = await txt('#ctx-reportes'), pasos = await txt('.pasos');
  check('Mañana: el titular es una tarea ("Hoy toca descargar…"), no una falla', /Hoy toca descargar el Rep1 y el Rep9\./.test(hero), hero.slice(0, 160));
  check('Mañana: la barra superior dice "toca hoy" en los dos y no usa "ya no cubre" ni "no es de hoy"', /Rep1\s*toca hoy/.test(ctxt) && /Rep9\s*toca hoy/.test(ctxt) && !/ya no cubre|no es de hoy/.test(ctxt), ctxt);
  check('Mañana: la barra superior no se pinta de alerta amarilla', await page.evaluate(() => !!document.querySelector('.ctx-rep.toca') && !document.querySelector('.ctx-rep.aviso')));
  check('Mañana: el paso 1 dice "Hoy toca descargar" y no "Falta cargar"', /Hoy toca descargar el Rep1 y el Rep9\./.test(pasos) && !/Falta cargar/.test(pasos), pasos.slice(0, 200));
  await page.evaluate(() => irA('reportes')); await page.waitForTimeout(500);
  const cargas = await txt('[data-cargas]');
  check('Mañana: las tarjetas dicen "Toca hoy" y no "Ya no cubre hoy" / "No es de hoy" / "Ya no está al día"', (cargas.match(/Toca hoy/g) || []).length === 2 && !/Ya no cubre|No es de hoy|Ya no está al día/.test(cargas), cargas.slice(0, 260));
  check('Mañana: ninguna tarjeta lleva la caja amarilla de alerta', await page.evaluate(() => document.querySelectorAll('[data-cargas] .carga-aviso:not(.toca)').length === 0));
  await shot('manana_reportes');
  await page.evaluate(() => irA('hoy')); await page.waitForTimeout(400); await shot('manana_hoy');
  // Caso 2: falla real: Rep9 con varios días de atraso y Rep1 de hace semanas -> sigue la alerta
  await page.evaluate(() => {
    const c = S.estado.cortes; Object.assign(c.rep1, { fechaKey: '2026-12-01', edad: 12, cubreHasta: '2026-12-07' });
    Object.assign(c.rep9, { fechaKey: '2026-12-11', edad: 4 });
    pintarCtx(); pintarHoy(); irA('reportes');
  });
  await page.waitForTimeout(400);
  const ctx2 = await txt('#ctx-reportes'), car2 = await txt('[data-cargas]');
  check('Falla real: Rep9 de hace 4 días y Rep1 de hace semanas siguen marcados como alerta', /ya no cubre/.test(ctx2) && /no es de hoy/.test(ctx2) && /Ya no está al día/.test(car2) && !/Toca hoy/.test(car2), ctx2 + ' | ' + car2.slice(0, 200));
  check('Falla real: la barra superior sí se pinta de alerta', await page.evaluate(() => !!document.querySelector('.ctx-rep.aviso')));
  check('Sin errores en la consola', errs.length === 0, errs.join(' | '));
  console.log(log.join('\n')); await browser.close(); process.exit(process.exitCode || 0);
})();
