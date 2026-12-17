// Calculadora de saldos: el chat pregunta cliente → fecha → pena y calcula con los reportes cargados.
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
const U = require('./load').Utilities; U.newBlob = (s, tipo, nombre) => ({ getAs() { return { getBytes: () => Buffer.from('%PDF-1.4 prueba') }; }, getBytes: () => Buffer.from(s) });
const m = build({ hoy: '2026-12-17', dias: '1,4', conteo: 'NATURALES' });
m.run('inicializarV2()');
{ const d = JSON.parse(fs.readFileSync(__dirname + '/maestro.json'));
  const iso = v => (v && v.w) ? v.w.slice(0, 10) + 'T12:00:00' : v;
  const rows1 = [['Fecha Vencimiento', 'Linea de Crédito', 'Nombre de Cliente', 'Capital', 'Interés', 'Otros', 'IVA', 'Importe', 'Moneda']].concat(d.Cache_Rep1.slice(4).filter(f => f[1]).map(f => f.map(iso)));
  const rows9 = [d.Cache_Rep9[3]].concat(d.Cache_Rep9.slice(4).filter(f => f[0]).map(f => f.map(iso)));
  m.run(`guardarReporte('rep9', ${JSON.stringify(rows9)}, {})`); m.run(`guardarReporte('rep1', ${JSON.stringify(rows1)}, {})`);
  [m.sheets.Cache_Rep1, m.sheets.Cache_Rep9].forEach(sh => { sh.grid[1][1] = "'2026-12-17 08:00:00"; }); }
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

  const L = m.plain(m.run('getCalcLineas()'));
  const cli = L.lineas.find(x => x.saldoVencido > 0 && x.moneda === 'MXN' && x.tasa);
  const otro = L.lineas.find(x => x.linea !== cli.linea && x.saldoVencido === 0 && x.moneda === 'MXN' && x.tasa);
  const nombre = cli.cliente.split(' ')[0];
  await page.evaluate(() => { S.ids = { ok: true, ids: {} }; irA('calc'); });
  await page.waitForSelector('#calc-q', { timeout: 6000 });
  check('Calculadora: es un módulo aparte en el menú', await page.evaluate(() => !!document.querySelector('#nav [data-mod="calculadora"]') && document.querySelector('#nav [data-mod="calculadora"]').getAttribute('aria-current') === 'page'));
  check('Calculadora: es un formulario con tres pasos (no un chat)', (await page.$$('.calc-paso')).length === 3 && (await page.$$('.cm')).length === 0);
  await page.click('[data-calc-calcular]');
  check('Calcular sin cliente avisa qué falta', /Primero elige al cliente/.test(await txt('#v-calc')));
  await page.fill('#calc-q', 'x'); check('Búsqueda: con una letra pide escribir más', /al menos dos letras/.test(await txt('#calc-sug')));
  await page.fill('#calc-q', 'zzzzqqq'); check('Búsqueda: sin resultados lo dice', /No encontré/.test(await txt('#calc-sug')));
  await page.fill('#calc-q', cli.linea);
  check('Búsqueda por número de línea encuentra al cliente', (await page.$$('#calc-sug [data-calc-sel]')).length >= 1);
  await page.fill('#calc-q', nombre); await shot('calc_1_busqueda');
  await page.fill('#calc-q', cli.linea); await page.click('#calc-sug [data-calc-sel="' + cli.linea + '"]');
  await page.waitForSelector('.calc-sel .cs-info', { timeout: 6000 });
  const t1 = await txt('.calc-sel');
  check('Al elegir: muestra cliente, línea, tasa del catálogo y Rep9 usado', t1.indexOf(cli.cliente) >= 0 && /línea /.test(t1) && /Tasa/.test(t1) && /Rep9 del 17\/12\/2026/.test(t1), t1);
  await page.click('[data-calc-calcular]');
  check('Calcular sin fecha avisa qué falta', /Elige la fecha/.test(await txt('#v-calc')));
  await page.click('[data-calc-fecha]:nth-child(2)'); // mañana
  check('El atajo de fecha queda marcado y la fecha puesta', await page.evaluate(() => document.querySelector('#calc-fecha').value === '2026-12-18' && !!document.querySelector('[data-calc-fecha].activa')));
  await page.click('[data-calc-pena="si"]'); await shot('calc_2_form');
  check('"Sí lleva pena" ya no pide el porcentaje: siempre es el 1% de Configuración', await page.evaluate(() => !document.querySelector('#calc-pct') && /1% mensual/.test(document.querySelector('#v-calc').textContent)));
  await page.click('[data-calc-calcular]'); await page.waitForSelector('#calc-res .cr-total', { timeout: 8000 });
  const srv = m.plain(m.run(`calcSaldo({linea:'${cli.linea}', fechaPromesa:'2026-12-18', pena:{aplica:true, porcentaje:0.01}})`));
  const t = await txt('#calc-res .cr-total');
  check('El resultado muestra el mismo total que el servidor', t.indexOf(srv.resumen.total.toLocaleString('en-US', { minimumFractionDigits: 2 })) >= 0, t + ' vs ' + srv.resumen.total);
  check('El resultado dice que lleva pena y de cuánto', /Con pena de 1% mensual/.test(await txt('.cr-chips')));
  check('Trae la tabla de composición con Total', /Capital/.test(await txt('.cr-tabla')) && /Total/.test(await txt('.cr-tabla tr.tot')));
  await page.click('.cd summary >> nth=0'); await page.waitForTimeout(200);
  check('"¿Cómo se calculó?" muestra fórmulas', /Rep9 ·/.test(await txt('.cd[open]')));
  await shot('calc_3_resultado');
  await page.evaluate(() => { Object.defineProperty(navigator, 'clipboard', { value: { writeText: t => { window.__cp = t; return Promise.resolve(); } }, configurable: true }); });
  await page.click('[data-calc-copiar]'); await page.waitForTimeout(200);
  check('Copiar resumen deja el texto con cliente y total', await page.evaluate(() => /Saldo a pagar de/.test(window.__cp || '') && /Capital:/.test(window.__cp)));
  check('Hay botón de PDF y de carta de saldo (en construcción)', (await page.$$('[data-calc-pdf]')).length === 1 && /En construcción/.test(await txt('[data-calc-carta]')) && /Generar carta de saldo/.test(await txt('[data-calc-carta]')));
  const [dl] = await Promise.all([page.waitForEvent('download', { timeout: 8000 }), page.click('[data-calc-pdf]')]);
  const nombrePdf = dl.suggestedFilename(); const ruta = await dl.path(); const bytes = fs.readFileSync(ruta).toString();
  check('Descargar PDF baja un archivo .pdf con el nombre línea + fecha', /^Saldo_\d+_20261218\.pdf$/.test(nombrePdf) && bytes.startsWith('%PDF'), nombrePdf);
  await page.click('[data-calc-carta]', { force: true }); await page.waitForTimeout(250);
  check('La carta de saldo avisa que está en construcción y no hace nada más', /en construcción/.test(await txt('#toasts')) && (await page.$$('#calc-res')).length === 1);
  await shot('calc_3b_botones');
  // cambiar la pena y volver a calcular, sin pasar por ningún chat
  await page.click('[data-calc-pena="no"]'); await page.click('[data-calc-calcular]'); await page.waitForFunction(() => /Sin pena/.test((document.querySelector('#calc-res .cr-chips') || {}).textContent || ''), null, { timeout: 8000 });
  check('Cambiar la pena y recalcular conserva cliente y fecha', await page.evaluate(() => !!document.querySelector('.calc-sel') && document.querySelector('#calc-fecha').value === '2026-12-18'));
  const sinPena = Number((await txt('#calc-res .cr-total')).replace(/MXN.*$/, '').replace(/[^0-9.]/g, ''));
  check('Sin pena sale menor o igual que con pena', sinPena <= srv.resumen.total + 0.005, sinPena + ' vs ' + srv.resumen.total);
  await page.fill('#calc-fecha', '2026-12-30'); await page.click('[data-calc-calcular]'); await page.waitForFunction(() => /30 de diciembre/.test((document.querySelector('#calc-res .cr-eti') || {}).textContent || ''), null, { timeout: 8000 });
  const lejos = Number((await txt('#calc-res .cr-total')).replace(/MXN.*$/, '').replace(/[^0-9.]/g, ''));
  check('Una fecha más lejana sube el saldo', lejos >= sinPena - 0.005, lejos + ' vs ' + sinPena);
  // cambiar de cliente cuando quiera, aunque ya haya fecha y resultado
  await page.click('[data-calc-quitar]'); await page.waitForSelector('#calc-q');
  check('"Elegir otro cliente" limpia al cliente y el resultado pero conserva la fecha', await page.evaluate(() => !document.querySelector('.calc-sel') && !document.querySelector('#calc-res') && document.querySelector('#calc-fecha').value === '2026-12-30'));
  await page.fill('#calc-q', otro.linea); await page.click('#calc-sug [data-calc-sel="' + otro.linea + '"]'); await page.waitForSelector('.calc-sel .cs-info');
  check('Elige otro cliente sin tener que contestar nada más', (await txt('.calc-sel')).indexOf(otro.cliente) >= 0);
  await page.click('[data-calc-calcular]'); await page.waitForSelector('#calc-res .cr-total', { timeout: 8000 });
  check('Calcula al otro cliente con la fecha que ya estaba', (await txt('#calc-res .cr-quien')).indexOf(otro.cliente) >= 0);
  // cambiar de cliente directo desde el buscador, sin pulsar "Elegir otro"
  await page.fill('#calc-q', cli.linea); await page.click('#calc-sug [data-calc-sel="' + cli.linea + '"]'); await page.waitForSelector('.calc-sel .cs-info');
  check('Se puede cambiar de cliente escribiendo directo en el buscador', (await txt('.calc-sel')).indexOf(cli.cliente) >= 0 && (await page.$$('#calc-res')).length === 0);
  await page.click('[data-calc-limpiar]'); await page.waitForSelector('#calc-q');
  check('"Limpiar" deja todo en blanco', await page.evaluate(() => document.querySelector('#calc-fecha').value === '' && !document.querySelector('.calc-sel')));
  // línea sin tasa en el catálogo: pide la tasa en el mismo formulario
  const sin2 = L.lineas.find(x => !x.tasa && x.saldoVencido === 0 && x.moneda === 'MXN');
  if (sin2) {
    await page.fill('#calc-q', sin2.linea); await page.click('#calc-sug [data-calc-sel="' + sin2.linea + '"]'); await page.waitForSelector('#calc-tasa', { timeout: 6000 });
    await page.click('[data-calc-fecha]:nth-child(2)'); await page.click('[data-calc-calcular]');
    check('Sin tasa en el catálogo: pide la tasa antes de calcular', /Escribe la tasa anual/.test(await txt('#v-calc')));
    await page.fill('#calc-tasa', '36'); await page.click('[data-calc-calcular]'); await page.waitForSelector('#calc-res .cr-total', { timeout: 8000 });
    check('Con la tasa capturada calcula', /Tasa 36% anual/.test(await txt('#calc-res .cr-chips')));
  } else check('(sin línea sin tasa en la muestra: se omite)', true);
  await page.setViewportSize({ width: 390, height: 800 }); await page.evaluate(() => { S.calc = null; irA('calc'); }); await page.waitForSelector('#calc-q');
  check('Móvil: sin desbordar horizontalmente', await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1));
  await shot('calc_4_movil');
  check('Sin errores en la consola', errs.length === 0, errs.join(' | '));
  console.log(log.join('\n')); await browser.close(); process.exit(process.exitCode || 0);
})();
