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


  const fs = require('fs'); const d = JSON.parse(fs.readFileSync(__dirname + '/maestro.json'));
  const iso = v => (v && v.w) ? v.w.slice(0, 10) + 'T12:00:00' : v;
  const H = ['Fecha Vencimiento', 'Linea de Crédito', 'Nombre de Cliente', 'Capital', 'Interés', 'Otros', 'IVA', 'Importe', 'Moneda'];
  const buenas = d.Cache_Rep1.slice(4).filter(f => f[1]).map(f => f.map(iso));
  m.run(`guardarReporte('rep1', ${JSON.stringify([H].concat(buenas))}, {archivo:'Rep1 Karelia.xlsx'})`);
  const malas = []; buenas.forEach(f => { malas.push(f.slice(), f.slice()); });
  m.run(`guardarReporte('rep1', ${JSON.stringify([H].concat(malas))}, {archivo:'Rep1 por contrato.xlsx'})`);
  await page.evaluate(() => { S.cortes = null; irA('reportes'); }); await page.waitForSelector('[data-restaurar-carga]', { timeout: 8000 });
  check('el historial marca la carga en uso y ofrece Restaurar en las demás', /En uso/.test(await page.textContent('#v-reportes')) && (await page.$$('[data-restaurar-carga]')).length >= 1);
  await page.click('[data-restaurar-carga]'); await page.waitForTimeout(300);
  const txt = await page.textContent('.modal');
  check('pide confirmar y explica qué pasa', /Restaurar esta carga/.test(txt) && /ya se enviaron no se tocan/.test(txt), txt.slice(0, 120));
  await page.screenshot({ path: OUT + '/restaurar_modal.png' });
  await page.click('.modal [data-ok]'); await page.waitForTimeout(1500);
  const h = await page.textContent('#v-reportes');
  check('queda en uso la restaurada', /Restaurada: Rep1 Karelia\.xlsx/.test(h));
  const tb = await page.$('#v-reportes .tabla'); await tb.screenshot({ path: OUT + '/restaurar_hist.png' });
  check('sin errores de JavaScript', !errs.length, errs.join(' | '));
  await browser.close(); console.log(log.join('\n'));
})();
