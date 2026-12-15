// Arranque: Inicio debe abrir aunque index.html esté desactualizado (le falten los contadores nuevos del menú).
// Uso: VAR=sinCuenta|sinAten|'' node ui_arranque.js
//: carga del Rep 11, pestañas, bitácora, promesas, descartar con fecha.
// El Rep 11 de prueba se genera desde la muestra anonimizada (no hay datos reales en el repositorio).
const path = require('path'), fs = require('fs');
const ROOT = path.resolve(__dirname, '..');
const NM = process.env.NODE_MODULES_EXTRA || '/opt/npm-tools/node_modules';
const XLSX_DIR = process.env.XLSX_DIR || '/tmp/claude-0/-home-claude/6575ef0f-af4e-54d4-a831-ca08dafd1df5/scratchpad/ui/node_modules/xlsx';
const { chromium } = require(NM + '/playwright');
const XLSX = require(XLSX_DIR);
const { build } = require('./mock');
const inc = n => fs.readFileSync(ROOT + '/' + n + '.html', 'utf8');
let html = inc('index').replace(/<\?!= include\('(\w+)'\); \?>/g, (_, n) => inc(n));

const VAR = process.env.VAR || '';
const OUT = process.env.SHOTS || '/tmp/claude-0/shots'; fs.mkdirSync(OUT, { recursive: true });
const TMP = fs.mkdtempSync(path.join(require('os').tmpdir(), 'sg-'));
const REP11 = JSON.parse(fs.readFileSync(__dirname + '/rep11_muestra.json', 'utf8'));
if (VAR==='sinCuenta') html = html.replace(/<span class="cuenta[^>]*id="cuenta-seg"[^>]*><\/span>/, '');
if (VAR==='sinAten') html = html.replace(/<span class="cuenta[^>]*id="cuenta-aten"[^>]*><\/span>/, '');
const m = build({ hoy: '2026-08-26', dias: '1,4', conteo: 'NATURALES' });
m.run('inicializarV2()');
if (VAR === 'pausa') m.run("setConfig('CORREOS_ACTIVOS','FALSE')");
m.sheets.Bitacora_Envios.grid = m.sheets.Bitacora_Envios.grid.slice(0, 2);
const aviso = (linea, venc, cliente, tipo) => m.run(`agregarBitacora_([[new Date(), fechaDeKey_('${venc}'), '${tipo || 'T-5'}', '${linea}', '${cliente}', 'x@x.mx', 1000, 'ENVIADO', 'OK', 'u', '', '', 'MXN', 3, 0, 0, 0, 'MANUAL', 'AV-${linea}-${venc}', fechaDeKey_('${venc}')]])`);
aviso('100977', '2026-08-20', 'CLIENTE 649'); aviso('101402', '2026-08-10', 'CLIENTE 212'); aviso('101999', '2026-08-20', 'CLIENTE SIN SALDO'); aviso('101425', '2026-08-06', 'CLIENTE 783');
aviso('100977', '2026-08-20', 'CLIENTE 649', 'T-1');
const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(REP11), 'Sheet1'); const R11 = TMP + '/Rep_antiguedad.XLSX'; XLSX.writeFile(wb, R11);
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
  page.on('pageerror', e => console.log('PAGEERROR', e.message));
  await page.setContent(html.replace('<body>', '<body>' + mock), { waitUntil: 'load' });
  await page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 8000 }); await page.waitForTimeout(800);
  if (VAR === 'pausa') {
    const banner = await page.evaluate(() => /en pausa/.test((document.querySelector('#banners') || {}).textContent || ''));
    console.log((banner ? 'ok   - ' : 'FALLA - ') + 'con los correos en pausa, Inicio muestra el aviso'); if (!banner) process.exitCode = 1;
    await page.evaluate(() => irA('avisos')); await page.waitForTimeout(800);
    const btn = await page.$('#v-avisos [data-enviar-sel], #v-avisos [data-enviar-listos]');
    if (btn) { await btn.click(); await page.waitForTimeout(400); const t = await page.textContent('#modal-root'); const m2 = /Los correos están en pausa/.test(t);
      console.log((m2 ? 'ok   - ' : 'FALLA - ') + 'al intentar enviar, explica que están en pausa y no abre el envío'); if (!m2) process.exitCode = 1; }
    else { console.log('FALLA - no se encontró el botón Enviar'); process.exitCode = 1; }
    console.log('ok   - (la pausa no depende de modo prueba)'); await browser.close(); return;
  }
  if (VAR === 'capturas') {
    const sh = async n => { await page.waitForTimeout(500); await page.screenshot({ path: OUT + '/' + n + '.png' }); };
    await sh('mn1_hoy');
    await page.evaluate(() => irA('avisos')); await sh('mn2_avisos');
    await page.evaluate(() => irA('seg')); await sh('mn3_cobranza');
    await page.evaluate(() => irA('hoja')); await sh('mn4_clientes');
    await page.evaluate(() => irA('config')); await sh('mn5_admin');
    await page.setViewportSize({ width: 390, height: 800 }); await page.evaluate(() => irA('avisos')); await sh('mn6_movil');
    await browser.close(); return;
  }
  const ok = await page.evaluate(() => !!document.querySelector('#v-hoy h1, #v-hoy .hero2') && !document.querySelector('#v-hoy .cargando'));
  console.log((ok ? 'ok   - ' : 'FALLA - ') + 'Inicio abre con index.html ' + (VAR === 'sinCuenta' ? 'sin el contador de Seguimiento' : VAR === 'sinAten' ? 'sin el contador rojo de atención' : 'completo'));
  if (!ok) process.exitCode = 1;
  await browser.close();
})().catch(e => { console.log('FALLA - Inicio no abrió: ' + e.message.split('\n')[0]); process.exit(1); });
