// Editar nombre e ID desde la ficha, y elegir varios para actuar sobre todos, en Chromium real.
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
m.sheets.Cache_Rep9.grid[1][5] = 'R9-PRUEBA';
m.sheets.Bitacora_Envios.grid = m.sheets.Bitacora_Envios.grid.slice(0, 2);
const J = s => m.plain(m.run(s));
const aviso = (linea, venc, cliente) => m.run(`agregarBitacora_([[new Date(), fechaDeKey_('${venc}'), 'T-5', '${linea}', '${cliente}', 'x@x.mx', 1000, 'ENVIADO', 'OK', 'u', '', '', 'MXN', 3, 0, 0, 0, 'MANUAL', 'AV-${linea}', '']])`);
['200001', '200002', '200003', '200004'].forEach((l, n) => aviso(l, '2026-08-2' + (n % 2 ? 1 : 5), 'CLIENTE ' + (n + 1)));
m.run(`guardarRep11(${fs.readFileSync(__dirname + '/rep11_muestra.json', 'utf8')}, {archivo:'a.xlsx', fechaReporte:'2026-08-27'})`);
J('getCartera()').lineas.slice(0, 3).forEach(l => m.run(`crearAjuste({linea:'${l.linea}', tipo:'PAGO_APLICADO', monto:1000, motivo:'SPEI recibido hoy'})`));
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
  const ir = async (v, sel) => { await page.evaluate(x => { cerrarModal(); cerrarLateral(); irA(x); }, v); await page.waitForSelector(sel, { timeout: 12000 }); await page.waitForTimeout(700); };
  const marca = async (vista, n) => { for (let i = 0; i < n; i++) await page.locator(vista + ' [data-mk]:visible').nth(i).click(); };
  const barra = vista => page.textContent(vista + ' .barra-sel');
  const accionBarra = (vista, txt) => page.click(vista + ' .barra-sel [data-mk-acc]:has-text("' + txt + '")');

  // ── Ficha: nombre e ID
  await ir('clientes', '#v-clientes tr[data-linea]');
  const l0 = await page.getAttribute('#v-clientes tr[data-linea]', 'data-linea');
  await page.click('#v-clientes tr[data-linea="' + l0 + '"] .quien'); await page.waitForSelector('#fc-ident');
  check('la ficha abre con el nombre y el ID editables', await page.isEnabled('#fc-nombre') && await page.isEnabled('#fc-id') && await page.isDisabled('[data-guardar-ident]'));
  check('dice de dónde sale el nombre', /cat[aá]logo|Rep9/.test(await page.textContent('#fc-ident')));
  await page.fill('#fc-nombre', 'X'); await page.click('[data-guardar-ident]'); await page.waitForTimeout(200);
  check('un nombre muy corto se marca y no se guarda', !!(await page.$('#fc-ident .campo.mal, #fc-ident .campo.error, #fc-ident .campo.sacude')) && !/^X$/.test(J(`getFichaCliente('${l0}')`).cliente));
  await page.fill('#fc-nombre', 'Aaa Cliente Corregido SA'); await page.fill('#fc-id', 'C-07-099');
  check('avisa que ese ID la vuelve de fondeo', /fondeo/.test(await page.textContent('[data-nota-tipo]')));
  await shot('va_01_ficha');
  await page.fill('#fc-id', '7788'); await page.click('[data-guardar-ident]'); await page.waitForTimeout(1800);
  const f0 = J(`getFichaCliente('${l0}')`); check('se guardan nombre e ID', f0.cliente === 'Aaa Cliente Corregido SA' && f0.identidad.id === '7788', JSON.stringify(f0.identidad));
  check('la ficha y la lista ya los muestran', /Corregido/.test(await page.textContent('.lateral-cab')) && /ID 7788/.test(await page.textContent('.lateral-cab')) && /ID 7788/.test(await page.textContent('#v-clientes tr[data-linea="' + l0 + '"]')));
  check('el cambio queda en el historial de la línea', /Cambio de nombre/.test(await page.textContent('#fc-gestion')));

  // ── Cartera: varias
  await ir('clientes', '#v-clientes tr[data-linea]');
  check('sin elegir nada no hay barra', !(await page.isVisible('#v-clientes .barra-sel')));
  await marca('#v-clientes tbody', 3);
  check('marcar no abre la ficha y sale la barra', !(await page.$('#fc-ident')) && /3 líneas elegidas/.test(await barra('#v-clientes')));
  await shot('va_02_cartera');
  const el = await page.$$eval('#v-clientes tr.elegida', x => x.map(y => y.dataset.linea));
  await page.fill('#v-clientes .buscar', 'zzzz'); await page.waitForTimeout(300);
  check('al buscar se conserva lo elegido y lo avisa', /3 líneas elegidas/.test(await barra('#v-clientes')) && /no están a la vista/.test(await barra('#v-clientes')));
  await page.fill('#v-clientes .buscar', ''); await page.waitForTimeout(300);
  await page.click('#v-clientes [data-mk-todas]'); const todas = await barra('#v-clientes'); const act = J('getCarteraClientes()').resumen.activas + J('getCarteraClientes()').resumen.fondeo * 0;
  check('"Elegir los N" toma todo el filtro, no solo lo que se ve', new RegExp('^' + act + ' ').test(todas.trim()), todas.slice(0, 60));
  await page.click('#v-clientes [data-mk-nada]'); check('"Quitar selección" la vacía', !(await page.isVisible('#v-clientes .barra-sel')));
  await marca('#v-clientes tbody', 3); await accionBarra('#v-clientes', 'Liquidar');
  await page.click('.modal [data-ok]'); check('pide el motivo', await page.isVisible('#al-err-v'));
  await page.fill('#al-mot-v', 'Ya no aparecen en la cartera'); await shot('va_03_liquidar'); await page.click('.modal [data-ok]'); await page.waitForTimeout(1800);
  check('liquida las tres', J('getCarteraClientes()').filas.filter(f => el.indexOf(f.linea) >= 0 && f.estado === 'LIQUIDADA').length === 3);
  check('después no queda nada elegido', !(await page.isVisible('#v-clientes .barra-sel')));
  await page.click('#v-clientes [data-fcc="liquidadas"]'); await page.click('#v-clientes thead [data-mk-grupo]');
  check('la casilla de arriba elige todas las que se ven', /3 líneas elegidas/.test(await barra('#v-clientes')));
  await accionBarra('#v-clientes', 'Reactivar'); await page.fill('#al-mot-v', 'Fue un error'); await page.click('.modal [data-ok]'); await page.waitForTimeout(1800);
  check('reactiva las tres', J('getCarteraClientes()').resumen.liquidadas === 0);

  // ── Centro de avisos
  await ir('avisos', '#v-avisos .av-tabs');
  const tab = async t => { const b = await page.$('#v-avisos [data-avtab="' + t + '"]'); if (!b) return false; await b.click(); await page.waitForTimeout(400); return true; };
  await tab('listos');
  if (await page.$('#v-avisos [data-enviar-sel]')) check('en "Salen hoy" se puede no enviar los marcados', !!(await page.$('#v-avisos [data-descartar-sel]')));
  const nAt = J('getCola()').items.filter(i => i.estado === 'REVISAR' || i.estado === 'BLOQUEADA').length;
  await tab(nAt > 1 ? 'atencion' : 'luego'); await marca('#v-avisos', 2);
  check('en avisos la barra dice cuántos y cuánto suman', /2 avisos elegidos/.test(await barra('#v-avisos')) && /\$/.test(await barra('#v-avisos')));
  check('la barra de envío se esconde mientras hay algo elegido', !(await page.isVisible('#v-avisos .barra-envio:not(.barra-sel)')));
  await shot('va_04_avisos');
  await accionBarra('#v-avisos', 'No enviar'); check('el descarte trae los dos', /Descartar 2 envíos/.test(await page.textContent('.modal h2')));
  await page.check('input[name=ds-mot] >> nth=0'); await page.waitForTimeout(150); await page.click('[data-ds-ok]'); await page.waitForTimeout(2000);
  check('quedan descartados', J('getCola()').items.filter(i => i.estado === 'DESCARTADA').length === 2);
  await tab('descartados'); await marca('#v-avisos', 2); await shot('va_05_descartados'); await accionBarra('#v-avisos', 'Restaurar'); await page.waitForTimeout(2000);
  check('se restauran juntos', J('getCola()').items.filter(i => i.estado === 'DESCARTADA').length === 0);

  // ── Vencimientos
  await ir('venc', '#v-venc .vc-item'); await marca('#v-venc', 2); await shot('va_06_venc');
  check('en vencimientos se elige sin abrir el detalle', /2 cuotas elegidas/.test(await barra('#v-venc')) && !(await page.$('#v-venc .vc-fila[aria-expanded="true"]')));

  // ── Seguimiento
  await ir('seg', '#v-seg .av-tabs'); await page.click('#v-seg [data-sgtab="confirmar"]'); await marca('#v-seg', 3); await shot('va_07_sin_atender');
  await accionBarra('#v-seg', 'Anotar'); check('anota lo mismo a 3 clientes, sin pedir monto', /3 clientes/.test(await page.textContent('.modal h2')) && !(await page.$('#sg-monto')));
  await page.check('input[name=sg-tipo][value=PROMESA]'); await page.fill('#sg-fecha', '2026-08-28'); await shot('va_08_anotar'); await page.click('[data-sg-ok]'); await page.waitForTimeout(1800);
  check('quedan tres promesas', J('getSeguimiento()').promesas.length === 3);
  await page.click('#v-seg [data-sgtab="promesas"]'); await marca('#v-seg', 2); await shot('va_09_promesas'); await accionBarra('#v-seg', 'No cumplieron'); await page.click('[data-cp-ok]'); await page.waitForTimeout(1500);
  check('dos promesas se cierran juntas', J('getSeguimiento()').promesas.length === 1);
  await page.click('#v-seg [data-sgtab="cobranza"]'); await marca('#v-seg', 2); check('también en Cobranza administrativa', /2 clientes elegidos/.test(await barra('#v-seg'))); await shot('va_10_cobranza');

  // ── Ajustes y Datos faltantes
  await ir('ajustes', '#v-ajustes [data-mk]'); await marca('#v-ajustes', 2); await accionBarra('#v-ajustes', 'Anular'); await page.fill('#aj-mot-v', 'Se capturó dos veces'); await page.click('.modal [data-ok]'); await page.waitForTimeout(1800);
  check('se anulan dos ajustes juntos', J('leerAjustes_()').filter(a => a.estado === 'ANULADO').length === 2);
  await ir('datos', '#v-datos .fila-datos'); const antes = J('getCatalogos()').auditoria.cartera; await marca('#v-datos', 2); await shot('va_11_datos'); await accionBarra('#v-datos', 'liquidaron'); await page.fill('#al-mot-v', 'Ya liquidaron'); await page.click('.modal [data-ok]'); await page.waitForTimeout(1800);
  check('Datos faltantes: las liquidadas dejan de pedirse', J('getCatalogos()').auditoria.cartera === antes - 2);

  await page.setViewportSize({ width: 390, height: 844 });
  for (const [v, s] of [['clientes', '#v-clientes tr[data-linea]'], ['venc', '#v-venc .vc-item'], ['seg', '#v-seg .av-tabs'], ['datos', '#v-datos .fila-datos']]) {
    await ir(v, s); await marca('#v-' + v, 1); await page.waitForTimeout(300); await shot('va_m_' + v);
    check('en el teléfono ' + v + ' no se desborda', await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth + 1));
  }
  check('sin errores de JavaScript', !errs.length, errs.slice(0, 3).join(' | '));
  await browser.close();
  console.log(log.join('\n'));
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exitCode = 1; });
