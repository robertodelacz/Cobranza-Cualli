// Centro de avisos > Ya atendidos: los vencidos van agrupados por día de pago; el ID del Maestro se ve junto a la línea.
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
  // Centro de avisos > Ya atendidos: lo vencido se resume y se trabaja en Seguimiento (un solo lugar)
  await page.evaluate(() => {
    const base = S.cola.items[0];
    const mk = (n, est) => Object.assign({}, base, { key: 'x' + n, linea: '9000' + n, cliente: 'CLIENTE ' + n, estado: est });
    S.cola.items = [mk(1, 'VENCIDA'), mk(2, 'VENCE_HOY'), mk(3, 'COMPLETA')];
    S.cola.hoy = '2026-12-17'; S.avTab = 'atendidos'; S.ids = { ok: true, ids: { '90002': '5552' } };
    S.seg = { ok: true, hoy: '2026-12-17', rep11: { cargado: false }, totales: {}, resumen: { porConfirmar: 5, avisosSinGestion: 2 }, porConfirmar: [], lineas: [], promesas: [], bitacora: [] };
    irA('avisos'); pintarAvisos();
  });
  await page.waitForTimeout(400);
  const tit = await page.$$eval('#v-avisos .av-grupo h3', a => a.map(x => x.textContent));
  check('Ya atendidos: solo "Avisos enviados" y "Vencen hoy"; los vencidos ya no se listan aquí', JSON.stringify(tit) === JSON.stringify(['Avisos enviados', 'Vencen hoy']), JSON.stringify(tit));
  const pv = await page.textContent('.av-venc');
  check('Ya atendidos: el resumen de vencidos viene de Seguimiento (5 avisos, 2 sin acción)', /5 avisos ya vencieron/.test(pv) && /2 no tienen ninguna acción anotada/.test(pv) && /Seguimiento/.test(pv), pv.replace(/\s+/g, ' '));
  check('Ya atendidos: el contador de la pestaña suma enviados + vencen hoy + vencidos en seguimiento', (await page.textContent('[data-avtab="atendidos"] .num')).trim() === '7');
  check('Centro de avisos: el ID del Maestro aparece antes de la línea', /ID 5552 · Línea 90002/.test(await txt('#v-avisos')), '');
  await shot('vencidas_resumen');
  await page.evaluate(() => { window.__va = null; window.irA = v => { window.__va = v; }; });
  await page.click('[data-ver-seg]');
  check('"Ver y anotar" abre Seguimiento en Sin atender', await page.evaluate(() => window.__va === 'seg' && S.segTab === 'confirmar' && S.segVer === 'sin'));
  check('Sin errores en la consola', errs.length === 0, errs.join(' | '));
  console.log(log.join('\n')); await browser.close(); process.exit(process.exitCode || 0);
})();
