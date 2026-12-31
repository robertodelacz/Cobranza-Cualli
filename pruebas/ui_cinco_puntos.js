// Teléfonos vinculados con el Maestro, directorio, pago pendiente, resultados y avisos de horarios, en Chromium real.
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
m.run("setConfig('MODO_PRUEBA','FALSE')"); m.run('problemaDominio_ = () => ""'); m.run('revisarDominios_ = () => new Map()');
// Rep9 de hoy con 4 líneas ya avisadas (pagaban el 20-ago): dos deben, una pagó, otra trae pagos sin aplicar
m.run("leerCorteMeta_ = (o => s => { const r = o(s); if (s.getName() === 'Cache_Rep9') r.fechaKey = '2026-08-26'; return r; })(leerCorteMeta_)");
const P = m.plain(m.run('(() => { const r = rep9Cargado_().mapa; return Array.from(leerContactos_().entries()).filter(e => r.has(e[0]) && parsearDestinatarios_(e[1].correo).length && e[1].stp).map(e => e[0]).slice(0, 8); })()'));
P.slice(0, 4).forEach((l, i) => { const r = m.sheets.Cache_Rep9.grid.find((r, n) => n > 3 && r && String(Math.round(Number(r[0]))) === l); [10, 15, 16, 17, 18, 19, 20, 28].forEach(c => { r[c] = 0; }); r[10] = [52340.5, 18900, 0, 7400][i]; if (i === 3) r[28] = 7000;
  m.run(`agregarBitacora_([[Utilities.parseDate('2026-08-19 10:00:00', TZ, 'yyyy-MM-dd HH:mm:ss'), fechaDeKey_('2026-08-20'), 'VISPERA', '${l}', 'Cliente ${i}', 'x@x.mx', 1000, 'ENVIADO', 'OK', 'u', '', '', 'MXN', 1, 1000, 0, 0, 'AUTO', 'AV-${i}', fechaDeKey_('2026-08-20')]])`); });
// Historia para Resultados
m.run("avisosDesdeVencimiento_ = () => ''"); m.sheets.Hist_Rep1.grid.length = 1; m.sheets.Hist_Rep9.grid.length = 1;
m.run(`(() => { const L = ${JSON.stringify(P)}, a = spreadsheet_().getSheetByName('Hist_Rep1'), b = spreadsheet_().getSheetByName('Hist_Rep9'), h1 = [], h9 = [];
  [['2026-06-10', '2026-06-08', '2026-06-12', '2026-06-18'], ['2026-07-10', '2026-07-08', '2026-07-14', '2026-07-20'], ['2026-08-10', '2026-08-07', '2026-08-12', '2026-08-18']].forEach((m, k) => L.forEach((l, i) => {
    h1.push(['K' + k, m[1], fechaDeKey_(m[0]), l, 'C', 'MXN', 90000, 10000, 0, 0, 100000 + i * 1000]);
    [[m[1], 0], [m[2], i < 2 || (i === 2 && k === 2) ? 5000 : 0], [m[3], i === 0 && k === 2 ? 5000 : 0]].forEach(f => h9.push(['F' + f[0], f[0], l, 'C', 'MXN', 0, f[1], 0, 0, 0, 0, 0, 0, f[1], 9, 0]));
    if (i % 3 < 2) agregarBitacora_([[Utilities.parseDate(m[1] + ' 10:00:00', TZ, 'yyyy-MM-dd HH:mm:ss'), fechaDeKey_(m[0]), 'PREVENTIVO', l, 'C', 'x@x.mx', 1, 'ENVIADO', 'OK', 'u', '', '', 'MXN', 1, 1, 0, 0, 'AUTO', 'H', fechaDeKey_(m[0])]]);
    if (i % 3 < 1) agregarBitacora_([[Utilities.parseDate(m[1] + ' 11:00:00', TZ, 'yyyy-MM-dd HH:mm:ss'), fechaDeKey_(m[0]), 'VISPERA', l, 'C', 'x@x.mx', 1, 'ENVIADO', 'OK', 'u', '', '', 'MXN', 1, 1, 0, 0, 'AUTO', 'H', fechaDeKey_(m[0])]]);
  }));
  h9.sort((x, y) => x[1] < y[1] ? -1 : 1); a.getRange(2, 1, h1.length, 11).setValues(h1); b.getRange(2, 1, h9.length, 16).setValues(h9); })()`);
const L = [...new Set(m.plain(m.run('calcularCola_()')).items.map(i => i.linea))];
const IDS = {}; IDS[L[0]] = 'C-07-036'; IDS[L[1]] = 'C-06-002';
m.run('leerIdsClientes_ = function () { return { ok: true, ids: ' + JSON.stringify(IDS) + ' }; }');
const log = []; const check = (n, ok, x) => { log.push((ok ? 'ok   - ' : 'FALLA - ') + n + (x ? '  ' + x : '')); if (!ok) process.exitCode = 1; };

(async () => {
  const browser = await chromium.launch({ executablePath: process.env.CHROME || '/opt/pw-browsers/chromium', args: ['--no-sandbox'] });
  const ctx = await browser.newContext({ viewport: { width: 1440, height: 900 } }); const page = await ctx.newPage(); page.setDefaultTimeout(8000);
  const errs = []; page.on('pageerror', e => errs.push('pageerror: ' + e.message));
  page.on('console', c => { if (c.type() === 'error' && !/ERR_FAILED|ERR_TUNNEL|ERR_NAME|ERR_INTERNET|Failed to load resource/.test(c.text())) errs.push('console: ' + c.text()); });
  await ctx.route(/googleapis|gstatic|cualli\.mx|accounts\.google\.com|cdnjs|jsdelivr/, r => r.abort());
  await page.exposeFunction('__gs', (fn, args) => { try { return JSON.stringify(m.plain(m.run(fn + '(' + args.map(a => JSON.stringify(a === undefined ? null : a)).join(',') + ')'))); } catch (e) { return JSON.stringify({ ok: false, error: 'EXC ' + e.message }); } });
  const mock = '<script>window.SPLASH_MS=0;</script>' + `<script>(function(){const mk=(ok,ko)=>new Proxy({},{get:(_,p)=>{if(p==='withSuccessHandler')return f=>mk(f,ko);if(p==='withFailureHandler')return f=>mk(ok,f);return (...a)=>{window.__gs(p,a).then(s=>ok&&ok(JSON.parse(s)),e=>ko&&ko(e));};}});window.google={script:{run:mk(null,null)}};})();</script>`;
  await page.setContent(html.replace('<body>', '<body>' + mock), { waitUntil: 'load' });
  await page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 15000 }); await page.waitForTimeout(800);
  const shot = async n => page.screenshot({ path: OUT + '/' + n + '.png' });


  await page.addInitScript(() => {}); await page.evaluate(() => { window.XLSX = window.XLSX || { utils: { book_new: () => ({}), aoa_to_sheet: r => { (window.__xls = window.__xls || []).push(r); return {}; }, book_append_sheet() {} }, writeFile() {} }; window.__ab = []; window.open = u => { window.__ab.push(u); }; });
  const ir = async (v, sel) => { await page.evaluate(v => irA(v), v); await page.waitForSelector(sel, { timeout: 10000 }); await page.waitForTimeout(250); };
  const total = async n => { const h = await page.evaluate(() => document.documentElement.scrollHeight); await page.screenshot({ path: OUT + '/' + n + '.png', fullPage: h < 2600 }); };

  // Horarios y contacto
  check('avisa que faltan horarios y el contacto del cliente', (await page.$$('#banners [data-horarios], #banners [data-contacto-cli]')).length === 2);
  await page.click('[data-horarios]'); await page.waitForTimeout(1200);
  check('Instalar ahora los instala y quita el aviso', !(await page.$('[data-horarios]')) && m.triggers.some(t => t.fn === 'vigilanteEnvios'));
  await page.click('[data-contacto-cli]'); await page.waitForSelector('[data-clave="CONTACTO_CLIENTES_CORREO"]');
  await page.fill('[data-clave="CONTACTO_CLIENTES_CORREO"]', 'pagos@cualli.mx'); await page.keyboard.press('Tab'); await page.waitForTimeout(700);
  check('al poner el contacto desaparece el aviso', !(await page.$('[data-contacto-cli]')));
  await page.click('[data-cfgtab="envio"]'); await page.waitForSelector('[data-clave="ENVIO_AUTOMATICO"]', { state: 'attached' }); await page.evaluate(() => { const c = document.querySelector('[data-clave="ENVIO_AUTOMATICO"]'); c.checked = true; c.dispatchEvent(new Event('change')); }); await page.waitForTimeout(900);
  check('encender el envío automático instala su horario', m.triggers.some(t => t.fn === 'envioAutomaticoDiario')); await total('n1_config');

  // Teléfonos con el Maestro
  const f = m.plain(m.run('getCatalogos()')).auditoria.sinTelefono;
  m.ctx.__filas = [['No. de Contrato', 'Estatus', 'Cliente', 'Interlocutor', 'Teléfono', 'Móvil', 'Correo', 'Cuenta Clabe STP Pago Cliente'], [f[0].linea, 'Activo', 'A', 'Ana Ruiz', 5512345678, '0445587654321', '', ''], [f[1].linea, 'Activo', 'B', 'Luis Paz', '53736079', '', '', ''], [f[2].linea, 'Activo', 'C', 'Eva Gil', 'Oficina: 55 1111 2222, Eva 5533334444', '', '', '']];
  m.run('SpreadsheetApp.openById = () => ({ getSheets: () => [{ getSheetId: () => 1105318301, getDataRange: () => ({ getValues: () => __filas, getDisplayValues: () => __filas.map(r => r.map(String)) }) }] });');
  await page.evaluate(() => { S.listaDatos = 'sinTelefono'; S.datos = null; }); await ir('datos', '[data-vincular-todo]');
  await page.click('[data-vincular-todo]'); await page.waitForTimeout(900);
  const val = (l, c) => page.inputValue('.fila-datos[data-fila="' + l + '"] [data-campo="' + c + '"]');
  check('precarga contacto, teléfono y celular ya limpios', (await val(f[0].linea, 'contacto')) === 'Ana Ruiz' && (await val(f[0].linea, 'telefono')) === '5512345678' && (await val(f[0].linea, 'celular')) === '5587654321');
  check('marca el que no trae LADA', /LADA/.test(await page.textContent('.fila-datos[data-fila="' + f[1].linea + '"]')));
  const bt = await page.textContent('[data-guardar-todo]'); check('ofrece guardar juntos solo los correctos', /los 2 que/.test(bt), bt); await shot('n2_telefonos');
  await page.click('[data-guardar-todo]'); await page.waitForTimeout(900);
  check('guarda los 2 y deja el dudoso', m.run('leerTelefonos_().size') === 2 && !!(await page.$('.fila-datos[data-fila="' + f[1].linea + '"]')));
  await page.fill('.fila-datos[data-fila="' + f[1].linea + '"] [data-campo="telefono"]', '55 5373 6079'); await page.click('[data-guardar-fila="' + f[1].linea + '"]'); await page.waitForTimeout(2200);
  check('corregido, se guarda y sale de la lista', m.run('leerTelefonos_().size') === 3 && !(await page.$('.fila-datos[data-fila="' + f[1].linea + '"]')));

  // Directorio
  await ir('directorio', 'tr[data-dir]'); await shot('n3_directorio');
  await page.fill('#v-directorio .buscar', '5587654321'); await page.waitForTimeout(250); check('busca por teléfono', (await page.$$('tr[data-dir]')).length === 1);
  check('el teléfono se puede marcar', !!(await page.$('tr[data-dir] a[href="tel:+525512345678"]')));
  await page.click('tr[data-dir] .quien'); await page.waitForSelector('.lateral .dir-lista'); await page.waitForTimeout(300); await shot('n4_contacto');
  await page.click('[data-dir-editar]'); await page.waitForSelector('#dir-form [data-tel-guardar]'); check('edita lo ya guardado', (await page.inputValue('#dir-form [data-campo="contacto"]')) === 'Ana Ruiz');
  await page.fill('#dir-form [data-campo="nota"]', 'Contesta por las tardes'); await page.click('#dir-form [data-tel-guardar]'); await page.waitForTimeout(1300); check('no duplica al editar', m.run('leerTelefonos_().size') === 3 && !(await page.$('.lateral')));
  await page.fill('#v-directorio .buscar', ''); await page.waitForTimeout(250); await page.evaluate(() => { [...document.querySelectorAll('tr[data-dir] [data-mk]')].slice(0, 5).forEach(c => c.click()); }); await page.waitForTimeout(200); await shot('n5_dir_varios');
  await page.click('.barra-sel .btn.principal'); const u = await page.evaluate(() => window.__ab); check('varios clientes van en copia oculta', u.length === 1 && /mail\.google\.com.*bcc=/.test(u[0]) && !/[?&]to=/.test(u[0]), String(u).slice(0, 90));
  await page.evaluate(() => S.marcas.directorio.clear()); await page.click('[data-dir-xls]'); await page.waitForTimeout(200); check('Excel del directorio', (await page.evaluate(() => (window.__xls || []).length)) > 0);

  // Pago pendiente
  await ir('posvenc', '#v-posvenc .tabla'); await total('n6_posvenc');
  const nPv = (await page.$$('[data-pv-ver]')).length; check('aparecen los que deben, no el que pagó', nPv >= 3 && !!(await page.$('[data-pv-ver="' + P[0] + '"]')) && !(await page.$('[data-pv-ver="' + P[2] + '"]')));
  if (!process.env.SIN_VISTA_CORREO) { await page.click('[data-pv-ver="' + P[0] + '"]'); await page.waitForSelector('.marco-correo'); await page.waitForTimeout(700); await shot('n7_pv_correo'); await page.evaluate(() => cerrarLateral()); }
  fs.writeFileSync(OUT + '/pv.html', m.plain(m.run('previsualizarPosVencimiento("' + P[0] + '")')).html); fs.writeFileSync(OUT + '/aviso.html', m.plain(m.run("previsualizarAviso(calcularCola_().items.find(i=>i.estado==='LISTA').key)")).html);
  await page.click('#v-posvenc [data-mk-grupo]'); await page.click('#v-posvenc .barra-sel .btn.principal'); await page.waitForSelector('[data-pv-ok]'); await shot('n8_pv_confirmar');
  const n0 = m.mails.length; await page.click('[data-pv-ok]'); await page.waitForTimeout(2500);
  check('envía los 3 y quedan como enviados', m.mails.length === n0 + nPv && !(await page.$('[data-pv-ver]')), String(m.mails.length - n0));

  // Resultados
  await ir('resultados', '#v-resultados .kpis'); await total('n9_resultados');
  check('mide las 24 cuotas', /17 de 24|1[0-9] de 24/.test(await page.textContent('#v-resultados .kpi.dest')), await page.textContent('#v-resultados .kpi.dest'));
  // Historial y ficha
  await ir('historial', '#v-historial .tabla, #v-historial .titulo-pag'); await page.waitForTimeout(500);
  await page.evaluate(l => abrirCliente(l), P[0]); await page.waitForSelector('#fc-tel'); check('la ficha muestra el aviso y los teléfonos', /Pago pendiente/.test(await page.textContent('.lateral'))); await page.evaluate(() => document.querySelector('#fc-tel').scrollIntoView()); await page.waitForTimeout(300); await shot('n10_ficha'); await page.evaluate(() => cerrarLateral());
  await page.setViewportSize({ width: 390, height: 844 }); for (const v of ['directorio', 'posvenc', 'resultados']) { await ir(v, '#v-' + v + ' .titulo-pag'); const w = await page.evaluate(() => document.documentElement.scrollWidth); check('sin desborde en celular: ' + v, w <= 391, String(w)); await shot('m_' + v); }
  check('sin errores de JavaScript', !errs.length, errs.join(' | '));
  await browser.close(); console.log(log.join('\n'));
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exit(1); });
