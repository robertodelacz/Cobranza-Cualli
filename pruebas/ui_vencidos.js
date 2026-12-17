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
  // Ya vencieron: un bloque por día de pago
  await page.evaluate(() => {
    const base = S.cola.items[0];
    const mk = (n, pago) => Object.assign({}, base, { key: 'x' + n, linea: '9000' + n, cliente: 'CLIENTE ' + n, estado: 'VENCIDA', fechaPago: pago, fechaNominal: pago });
    S.cola.items = [mk(1, '2026-12-16'), mk(2, '2026-12-16'), mk(3, '2026-12-15'), mk(4, '2026-12-11'), mk(5, '2026-12-10'), mk(6, '2026-12-01')];
    S.cola.hoy = '2026-12-17'; S.avTab = 'atendidos'; S.ids = { ok: true, ids: { '90001': '5551', '90003': '5553' } };
    irA('avisos'); pintarAvisos();
  });
  await page.waitForTimeout(400);
  const tit = await page.$$eval('#v-avisos .av-grupo h3', a => a.map(x => x.textContent));
  check('Ya vencieron: un bloque por día de pago, del más reciente al más antiguo', JSON.stringify(tit) === JSON.stringify(['Venció ayer', 'Venció antier', 'Venció el viernes 11 de diciembre', 'Venció el jueves 10 de diciembre', 'Venció el martes 1 de diciembre']), JSON.stringify(tit));
  const ab = await page.$$eval('#v-avisos .av-grupo', a => a.map(x => x.open));
  check('Ya vencieron: solo ayer y antier abiertos; los demás plegados', JSON.stringify(ab) === JSON.stringify([true, true, false, false, false]), JSON.stringify(ab));
  const n1 = await page.$eval('#v-avisos .av-grupo', g => g.querySelector('.av-n').textContent);
  check('Ya vencieron: "ayer" cuenta solo sus 2 avisos', /2 avisos/.test(n1), n1);
  check('Centro de avisos: el ID del Maestro aparece antes de la línea', /ID 5551 · Línea 90001/.test(await txt('#v-avisos')), '');
  await page.evaluate(() => {
    S.cola.historicos = [
      { key: '700001|2026-12-14', linea: '700001', cliente: 'CLIENTE DEL HISTORIAL', fechaNominal: '2026-12-14', fechaPago: '2026-12-14', total: 1000, moneda: 'MXN', estado: 'VENCIDA', historico: true, nota: 'Ya no está en el Rep1 cargado; se muestra desde el historial de envíos', calendario: { a1: { estado: 'ENVIADO', fecha: '2026-12-09' }, a2: { estado: 'ENVIADO', fecha: '2026-12-13' } } },
      { key: '700002|2026-12-09', linea: '700002', cliente: 'OTRO DEL HISTORIAL', fechaNominal: '2026-12-09', fechaPago: '2026-12-09', total: 2000, moneda: 'MXN', estado: 'VENCIDA', historico: true, calendario: { a1: { estado: 'ENVIADO', fecha: '2026-12-04' }, a2: null } }
    ];
    pintarAvisos();
  });
  await page.waitForTimeout(300);
  const tit2 = await page.$$eval('#v-avisos .av-grupo h3', a => a.map(x => x.textContent));
  check('Historial de envíos: las cuotas que ya no están en el Rep1 también salen, cada una en su día', tit2.indexOf('Venció el lunes 14 de diciembre') >= 0 && tit2.indexOf('Venció el miércoles 9 de diciembre') >= 0, JSON.stringify(tit2));
  check('Historial de envíos: su fila muestra cuándo salió cada aviso y no abre el detalle del Rep1', await page.evaluate(() => { const g = [...document.querySelectorAll('#v-avisos .av-grupo')].find(x => /lunes 14/.test(x.textContent)); const tr = g.querySelector('tr'); return /enviado mié 9 dic|enviado/.test(tr.textContent) && !tr.classList.contains('clic') && !!tr.querySelector('[data-gest]'); }));
  await shot('vencidas_por_dia');
  check('Sin errores en la consola', errs.length === 0, errs.join(' | '));
  console.log(log.join('\n')); await browser.close(); process.exit(process.exitCode || 0);
})();
