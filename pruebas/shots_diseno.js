// "Sin atender": avisos vencidos sin gestión (banner en Inicio, pestaña por día de pago, Excel) y descargas para auditoría, en Chromium real.
const path = require('path'), fs = require('fs');
const ROOT = path.resolve(__dirname, '..');
const NM = process.env.NODE_MODULES_EXTRA || '/opt/npm-tools/node_modules';
const XLSX_DIR = process.env.XLSX_DIR || '/tmp/claude-0/-home-claude/6575ef0f-af4e-54d4-a831-ca08dafd1df5/scratchpad/ui/node_modules/xlsx';
const { chromium } = require(NM + '/playwright');
const XLSX = require(XLSX_DIR);
const { build } = require('./mock');
const inc = n => fs.readFileSync(ROOT + '/' + n + '.html', 'utf8');
const html = inc('index').replace(/<\?!= include\('(\w+)'\); \?>/g, (_, n) => inc(n));
const OUT = process.env.SHOTS || "/home/claude/shots"; fs.mkdirSync(OUT, { recursive: true });
const TMP = fs.mkdtempSync(path.join(require('os').tmpdir(), 'sg-'));
const m = build({ hoy: '2026-08-26', dias: '1,4', conteo: 'NATURALES' });
m.run('inicializarV2()');
m.sheets.Bitacora_Envios.grid = m.sheets.Bitacora_Envios.grid.slice(0, 2);
const aviso = (linea, venc, cliente, tipo, status, ts) => m.run(`agregarBitacora_([[${ts ? "new Date('" + ts + "')" : 'new Date()'}, fechaDeKey_('${venc}'), '${tipo || 'T-5'}', '${linea}', '${cliente}', 'x@x.mx', 1000, '${status || 'ENVIADO'}', 'OK', 'u', '', '', 'MXN', 3, 0, 0, 0, 'MANUAL', 'AV-${linea}-${venc}', fechaDeKey_('${venc}')]])`);
aviso('200001', '2026-08-25', 'CLIENTE AYER'); aviso('200002', '2026-08-21', 'CLIENTE VIEJO'); aviso('200003', '2026-08-24', 'CLIENTE CON PROMESA'); aviso('200004', '2026-08-24', 'CLIENTE NO PAGO');
aviso('200005', '2026-08-25', 'CLIENTE DOS AYER'); aviso('200010', '2026-08-25', 'CLIENTE PRUEBA', 'VISPERA', 'ENVIADO_PRUEBA', '2026-07-15T10:00:00');
m.run(`registrarSeguimiento({linea:'200003', tipo:'PROMESA', fechaRef:'2026-08-28', cuota:'2026-08-24'})`);
m.run(`registrarSeguimiento({linea:'200004', tipo:'NO_PAGO', cuota:'2026-08-24', comentario:'No contestó'})`);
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
  const bajar = async (clic) => { const [dl] = await Promise.all([page.waitForEvent('download'), clic()]); const p = TMP + '/' + dl.suggestedFilename(); await dl.saveAs(p); return { nombre: dl.suggestedFilename(), wb: XLSX.readFile(p) }; };
  const filas = (wb, h) => XLSX.utils.sheet_to_json(wb.Sheets[h], { header: 1, defval: '' });

  const vistas = (process.env.VISTAS || 'hoy,reportes,avisos,historial,seg,venc,calendario,cartera,hoja,datos,ajustes,accesos,config,estilo').split(',');
  const pref = process.env.PREF || 'd';
  for (const v of vistas) {
    await page.evaluate(x => irA(x), v); await page.waitForTimeout(900);
    await page.screenshot({ path: OUT + '/' + pref + '_' + v + '.png' });
  }
  if (process.env.TAMBIEN_FULL) for (const v of ['hoy', 'seg']) { await page.evaluate(x => irA(x), v); await page.waitForTimeout(700); await page.screenshot({ path: OUT + '/' + pref + '_full_' + v + '.png', fullPage: true }); }
  console.log(errs.join('\n') || 'sin errores'); await browser.close();
})();
