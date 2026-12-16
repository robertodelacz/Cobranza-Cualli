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
const OUT = process.env.SHOTS || '/tmp/claude-0/shots'; fs.mkdirSync(OUT, { recursive: true });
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

  // ── Inicio: la alerta
  await page.waitForSelector('.alerta-gest', { timeout: 6000 });
  const al = await page.textContent('.alerta-gest');
  check('Inicio avisa cuántos vencieron sin gestión y cuántos fueron ayer', /3 avisos vencieron y nadie ha anotado qué pasó/.test(al) && /2 vencieron ayer/.test(al) && /vie 21|viernes 21/.test(al), al);
  check('el botón dice "Ver y anotar"', /Ver y anotar/.test(al));
  const cm = await page.evaluate(() => { const e = document.querySelector('#cm-cobranza'); return e ? e.textContent : ''; });
  check('el número del módulo Cobranza cuenta lo que no tiene gestión', cm === '3', cm);
  await shot('sa1_inicio');
  await page.click('[data-sin-gestion]'); await page.waitForSelector('#v-seg [data-sgver]'); await page.waitForTimeout(500);

  // ── Pestaña "Sin atender"
  check('abre Seguimiento en "Sin atender"', /Sin atender/.test(await page.textContent('#v-seg .av-tab[aria-selected="true"]')));
  const t = await page.textContent('#v-seg');
  check('separa por día de pago: ayer y el viernes', /Venció ayer \(2\)/.test(t) && /Venció el viernes 21 de agosto \(1\)/.test(t) && /Hace 5 días/.test(t), t.replace(/\s+/g, ' ').slice(400, 900));
  check('por omisión solo muestra los 3 sin gestión', (await page.$$('#v-seg .sg-item')).length === 3);
  check('muestra el aviso de que ya vencieron sin la palabra "cola"', !/\bcola\b/i.test(t));
  await shot('sa2_sin_atender');
  await page.click('[data-sgver="todos"]'); await page.waitForTimeout(300);
  check('"Todos los avisados" suma los que ya tienen gestión y dice qué se anotó', (await page.$$('#v-seg .sg-item')).length === 5 && /No pagó/.test(await page.textContent('#v-seg')) && /Prometió pagar|Promesa/.test(await page.textContent('#v-seg')));
  await shot('sa3_todos');
  await page.click('[data-sgver="sin"]'); await page.waitForTimeout(300);

  // ── Excel de sin atender
  const x1 = await bajar(() => page.click('[data-sg-xls-conf]'));
  check('descarga Excel_ con hojas "Sin gestión" y "Todos los avisados"', /^Avisos_vencidos_sin_gestion_2026-08-26\.xlsx$/.test(x1.nombre) && x1.wb.SheetNames.join('|') === 'Sin gestión|Todos los avisados', x1.nombre + ' ' + x1.wb.SheetNames);
  const sg1 = filas(x1.wb, 'Sin gestión'), td = filas(x1.wb, 'Todos los avisados');
  check('trae encabezados completos y una fila por aviso', sg1[0].length === 17 && sg1[0][0] === 'Día de pago' && sg1[0][12] === 'Gestión' && sg1.length === 4 && td.length === 6, JSON.stringify(sg1[0]));
  check('las filas de "Todos" traen la última acción y quién la anotó', td.some(r => r[3] === '200004' && r[13] === 'No pagó' && /No contestó/.test(r[16]) && r[15] !== ''), JSON.stringify(td.find(r => r[3] === '200004')));
  check('los montos van como número y las fechas como dd/mm/aaaa', sg1.every((r, i) => i === 0 || (typeof r[6] === 'number' && /^\d\d\/\d\d\/\d{4}$/.test(r[0]))));

  // ── Anotar una acción: sale de la lista
  await page.click('[data-sg-fila="c|200001|2026-08-25"]'); await page.waitForSelector('[data-sg-fila="c|200001|2026-08-25"] + .sg-cuerpo [data-sg-reg]'); await page.waitForTimeout(500);
  await page.click('[data-sg-fila="c|200001|2026-08-25"] + .sg-cuerpo [data-sg-reg=""]'); await page.waitForSelector('input[name=sg-tipo]');
  await page.check('input[name=sg-tipo][value=SIN_RESPUESTA]'); await page.click('[data-sg-ok]'); await page.waitForTimeout(1500);
  check('al anotar qué pasó, el aviso sale de "Sin gestión" y baja el contador', (await page.$$('#v-seg .sg-item')).length === 2 && /Venció ayer \(1\)/.test(await page.textContent('#v-seg')) && (await page.textContent('#v-seg .av-tab[aria-selected="true"] .num')) === '2');

  // ── Historial de envíos: Excel para auditoría
  await page.evaluate(() => irA('historial')); await page.waitForSelector('[data-hist-xls]'); await page.waitForTimeout(500);
  await page.click('[data-hist-xls]'); await page.waitForSelector('#au-per'); await page.waitForTimeout(700);
  check('el modal ofrece periodos (todo, mes, mes pasado, 90 días, rango)', (await page.$$('#au-per option')).length === 5 && (await page.$eval('#au-rango', e => getComputedStyle(e).display === 'none')));
  await shot('sa4_modal_auditoria');
  const x2 = await bajar(() => page.click('[data-au-bajar]'));
  const h = filas(x2.wb, 'Historial de envíos'), dd = filas(x2.wb, 'Datos de la descarga');
  check('el Excel del historial trae las 20 columnas y todos los envíos (incluye pruebas)', /^Historial_de_envios_2026-08-26\.xlsx$/.test(x2.nombre) && h[0].length === 20 && h.length === 7 && h.some(r => r[7] === 'ENVIADO_PRUEBA'), x2.nombre + ' ' + h.length);
  check('deja constancia de quién descargó, cuándo y qué periodo', dd.some(r => r[0] === 'Descargado por' && /@/.test(r[1])) && dd.some(r => r[0] === 'Periodo' && /Todo el historial/.test(r[1])) && dd.some(r => r[0] === 'Registros' && r[1] === 6), JSON.stringify(dd));
  await page.click('[data-hist-xls]'); await page.waitForSelector('#au-per'); await page.selectOption('#au-per', 'rango');
  check('"Un rango de fechas" muestra Desde y Hasta', await page.$eval('#au-rango', e => getComputedStyle(e).display !== 'none'));
  await page.fill('#au-d', '2026-07-01'); await page.fill('#au-h', '2026-07-31');
  const x3 = await bajar(() => page.click('[data-au-bajar]'));
  const h3 = filas(x3.wb, 'Historial de envíos');
  check('el rango deja solo lo de julio', h3.length === 2 && h3[1][3] === '200010', String(h3.length));
  await page.click('[data-hist-xls]'); await page.waitForSelector('#au-per'); await page.selectOption('#au-per', 'rango'); await page.fill('#au-d', '2025-01-01'); await page.fill('#au-h', '2025-01-31');
  await page.click('[data-au-bajar]'); await page.waitForTimeout(900);
  check('si el periodo no tiene registros lo dice y no baja un archivo vacío', /No hay registros/.test(await page.textContent('body')) && !!(await page.$('#au-per')));
  await page.evaluate(() => cerrarModal());

  // ── Bitácora de seguimiento
  await page.evaluate(() => { S.segTab = 'bitacora'; irA('seg'); }); await page.waitForSelector('[data-sg-xls-bit]'); await page.waitForTimeout(400);
  await page.click('[data-sg-xls-bit]'); await page.waitForSelector('#au-per');
  const x4 = await bajar(() => page.click('[data-au-bajar]'));
  const b4 = filas(x4.wb, 'Bitácora de seguimiento');
  check('la bitácora de seguimiento también se descarga con quién y cuándo', /^Bitacora_de_seguimiento_/.test(x4.nombre) && b4[0].includes('Usuario') && b4.length >= 4 && b4.some(r => r[4] === 'No pagó' && /No contestó/.test(r[7])), JSON.stringify(b4[0]));

  // ── Celular
  await page.evaluate(() => { S.segTab = 'confirmar'; irA('seg'); }); await page.waitForTimeout(400);
  await page.setViewportSize({ width: 390, height: 800 }); await page.waitForTimeout(500);
  check('en celular no hay desplazamiento horizontal (Sin atender)', await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1));
  await shot('sa5_celular');
  await page.evaluate(() => irA('hoy')); await page.waitForTimeout(500);
  check('en celular no hay desplazamiento horizontal (Inicio con la alerta)', await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1));
  await shot('sa6_inicio_celular');
  check('sin errores de JavaScript', errs.length === 0, errs.slice(0, 3).join(' | '));
  console.log(log.join('\n')); console.log('\n' + log.filter(l => l.startsWith('ok')).length + ' ok, ' + log.filter(l => l.startsWith('FALLA')).length + ' FALLA');
  await browser.close();
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exit(1); });
