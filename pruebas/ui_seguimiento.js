// Seguimiento de cobranza en Chromium real: carga del Rep 11, pestañas, bitácora, promesas, descartar con fecha.
// El Rep 11 de prueba se genera desde la muestra anonimizada (no hay datos reales en el repositorio).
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
const REP11 = JSON.parse(fs.readFileSync(__dirname + '/rep11_muestra.json', 'utf8'));
const m = build({ hoy: '2026-08-26', dias: '1,4', conteo: 'NATURALES' });
m.run('inicializarV2()');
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
  await page.setContent(html.replace('<body>', '<body>' + mock), { waitUntil: 'load' });
  await page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 8000 }); await page.waitForTimeout(800);
  const shot = async (n, full) => page.screenshot({ path: OUT + '/' + n + '.png', fullPage: !!full });
  const seg = () => m.plain(m.run('armarSeguimiento_()'));

  // ── Menú
  check('el menú tiene 4 módulos y Seguimiento va dentro de Cobranza', (await page.$$('#nav [data-mod]')).length === 4 && (await page.$$('#nav [data-nav]')).length === 0);
  const cuentaAv = await page.evaluate(() => { const e = document.querySelector('#cuenta-avisos'); return e ? getComputedStyle(e).backgroundColor : ''; });
  check('el contador de Centro de avisos ya no es rojo', !/rgb\(1[6-9]\d, 3\d, 3\d\)|rgb\(179, 38, 30\)/.test(cuentaAv), cuentaAv);

  // ── Sin Rep 11
  await page.evaluate(() => irA('seg')); await page.waitForSelector('#v-seg .sg-rep'); await page.waitForTimeout(500);
  check('sin Rep 11 pide cargarlo con la fecha de mañana', /Rep 11/.test(await page.textContent('#v-seg .sg-rep')) && /jueves 27 de agosto/.test(await page.textContent('#v-seg .sg-rep')));
  check('hay cinco pestañas (incluye "Qué cambió")', (await page.$$('#v-seg .av-tab')).length === 5);
  check('la pestaña por omisión es "Sin atender" y muestra a los avisados sin gestión', /Sin atender/.test(await page.textContent('#v-seg .av-tab[aria-selected="true"]')) && (await page.$$('#v-seg .sg-item')).length === 4);
  check('separa por día de pago y dice que falta el Rep 11 para saber', /Venció el/.test(await page.textContent('#v-seg')) && /Sin saber/.test(await page.textContent('#v-seg')));
  await shot('sg1_sin_rep11', true);

  // ── Cargar el Rep 11 desde el archivo de Excel
  await page.setInputFiles('[data-archivo11]', R11); await page.waitForSelector('.modal-cab h2');
  check('al elegir el archivo se abre "Cargar el Rep 11" con el resumen', /Cargar el Rep 11/.test(await page.textContent('.modal-cab h2')) && /148 contratos/.test(await page.textContent('.modal-cuerpo')) && /45 líneas/.test(await page.textContent('.modal-cuerpo')), (await page.textContent('.modal-cuerpo')).slice(0, 200));
  check('propone la fecha de mañana', (await page.inputValue('#r11-fecha')) === '2026-08-27');
  await shot('sg2_cargar_rep11');
  await page.click('[data-r11-ok]'); await page.waitForTimeout(1500);
  check('el Rep 11 queda guardado con su fecha', m.plain(m.run('leerRep11_()')).corte.fechaReporte === '2026-08-27' && /Del jueves 27 de agosto/.test(await page.textContent('#v-seg .sg-rep')));
  check('el Rep 11 aparece "Al día"', /Al día/.test(await page.textContent('#v-seg .sg-rep')));
  const bg = await page.evaluate(() => { const e = document.querySelector('#cuenta-seg'); return e && !e.classList.contains('oculto') ? [e.textContent, getComputedStyle(e).backgroundColor] : null; });
  check('el contador del menú cuenta lo que hay por revisar y no es rojo', bg && Number(bg[0]) === 4 && !/rgb\(179, 38, 30\)/.test(bg[1]), JSON.stringify(bg));

  // ── Por confirmar
  const t1 = await page.textContent('#v-seg');
  check('avisa "Parece que ya pagaron 2" y marca los que siguen vencidos', /Parece que ya pagaron 2\./.test(t1) && (await page.$$('#v-seg .sg-item .chip.oscuro')).length === 2 && /2\d\d días vencido|\d+ días vencido/.test(t1), t1.replace(/\s+/g, ' ').slice(300, 700));
  await shot('sg3_por_confirmar', true);
  const fila = await page.$('[data-sg-fila="c|100977|2026-08-20"]'); await fila.click(); await page.waitForSelector('.sg-det .sg-tab'); await page.waitForTimeout(700);
  check('abrir una fila muestra lo que debe por antigüedad (3 contratos y total)', (await page.$$('.sg-det .sg-tr')).length >= 5 && /129 días/.test(await page.textContent('.sg-det')));
  check('muestra los avisos que se enviaron', /primer aviso/.test(await page.textContent('.sg-det')) && /segundo aviso/.test(await page.textContent('.sg-det')));
  await shot('sg4_detalle', true);
  await page.click('[data-sg-confirmar]'); await page.waitForTimeout(1500);
  check('"Confirmar los pagos" anota los probables y desaparecen de la lista', !/Parece que ya pagaron/.test(await page.textContent('#v-seg')) && m.plain(m.run('leerSeguimiento_()')).filter(x => x.origen === 'Rep 11').length === 2);

  // ── Registrar gestión: promesa
  await page.click('[data-sg-fila="c|101402|2026-08-10"]'); await page.waitForSelector('[data-sg-fila="c|101402|2026-08-10"] + .sg-cuerpo [data-sg-reg]'); await page.waitForTimeout(500);
  await page.click('[data-sg-fila="c|101402|2026-08-10"] + .sg-cuerpo [data-sg-reg=""]'); await page.waitForSelector('input[name=sg-tipo]');
  await page.click('.motivos-desc input[value=PROMESA]'); await page.waitForTimeout(200);
  check('"Prometió pagar" pide el día', /prometió pagar/i.test(await page.textContent('#sg-fecha-lb')) && !(await page.inputValue('#sg-fecha')));
  await page.click('[data-sg-ok]'); await page.waitForTimeout(200);
  check('no deja guardar la promesa sin fecha', /prometió pagar/.test(await page.textContent('#sg-err')));
  await page.fill('#sg-fecha', '2026-08-26'); await page.fill('#sg-monto', '164.47'); await page.fill('#sg-com', 'Paga hoy por la tarde');
  await shot('sg5_registrar');
  await page.click('[data-sg-ok]'); await page.waitForTimeout(1500);
  check('la promesa quedó en la bitácora de seguimiento', seg().promesas.length === 1 && seg().promesas[0].fechaRef === '2026-08-26');

  // ── Promesas
  await page.click('[data-sgtab="promesas"]'); await page.waitForTimeout(300);
  check('en Promesas aparece quién prometió pagar hoy', /Prometieron pagar hoy \(1\)/.test(await page.textContent('#v-seg')) && /CLIENTE 212/.test(await page.textContent('#v-seg')));
  await shot('sg6_promesas', true);
  await page.click('[data-sg-prom][data-modo="REPROGRAMADA"]'); await page.waitForSelector('#cp-fecha');
  await page.click('[data-cp-ok]'); await page.waitForTimeout(200);
  check('reprogramar pide la nueva fecha', /nueva fecha/i.test(await page.textContent('#cp-err')));
  await page.fill('#cp-fecha', '2026-08-31'); await page.click('[data-cp-ok]'); await page.waitForTimeout(1500);
  check('la promesa cambia de fecha', seg().promesas.length === 1 && seg().promesas[0].fechaRef === '2026-08-31');
  await page.click('[data-sg-pago]'); await page.waitForSelector('input[name=sg-tipo]');
  check('"Ya pagó" abre el registro con "Pagó" elegido y la fecha de hoy', (await page.inputValue('#sg-fecha')) === '2026-08-26' && (await page.$('input[name=sg-tipo][value=PAGO]:checked')) !== null);
  await page.click('[data-sg-ok]'); await page.waitForTimeout(1500);
  check('al registrar el pago ya no quedan promesas abiertas', seg().promesas.length === 0);

  // ── Cobranza administrativa
  await page.click('[data-sgtab="cobranza"]'); await page.waitForTimeout(400);
  check('hay una tarjeta por rango más la del total', (await page.$$('#v-seg .sg-rg')).length === 6);
  check('el total vencido es el del reporte', /\$44,347,681/.test(await page.textContent('#v-seg .sg-rg.todo')));
  await shot('sg7_cobranza', true);
  await page.click('[data-sgr="r3"]'); await page.waitForTimeout(300);
  const nR3 = await page.$$('#v-seg .sg-lista .sg-item');
  check('filtrar por rango deja solo esos clientes', nR3.length > 0 && nR3.length < 45 && (await page.$$eval('#v-seg .sg-lista .sg-fila .sg-c2 .chip', els => els.every(e => /días vencido/.test(e.textContent)))));
  await page.click('[data-sgr=""]'); await page.waitForTimeout(200);
  await page.fill('#v-seg .buscar', '100977'); await page.waitForTimeout(300);
  check('buscar por línea encuentra al cliente', (await page.$$('#v-seg .sg-lista .sg-item')).length === 1);
  await page.fill('#v-seg .buscar', ''); await page.waitForTimeout(200);

  // ── Bitácora
  await page.click('[data-sgtab="bitacora"]'); await page.waitForTimeout(300);
  check('la bitácora lista lo anotado con quién y cuándo', (await page.$$('#v-seg .sg-an')).length >= 4 && /Promesa de pago/.test(await page.textContent('#v-seg')) && /Pagó/.test(await page.textContent('#v-seg')));
  await shot('sg8_bitacora', true);

  // ── Descartar con fecha (Centro de avisos)
  await page.evaluate(() => cargarCola(true)); await page.waitForTimeout(500);
  await page.evaluate(() => irA('avisos')); await page.waitForSelector('#v-avisos .av-tabs'); await page.waitForTimeout(500);
  check('cada aviso de "Salen hoy" trae su botón "No enviar"', (await page.$$('#v-avisos tr[data-key] [data-descartar]')).length >= 3);
  const key = await page.getAttribute('#v-avisos tr[data-key] [data-descartar]', 'data-descartar');
  await page.click('#v-avisos tr[data-key] [data-descartar]'); await page.waitForSelector('.motivos-desc');
  check('al abrir, el campo de fecha está oculto', await page.$eval('#ds-fecha-caja', e => e.hidden));
  await page.click('.motivos-desc input[value=PAGADO]'); await page.waitForTimeout(200);
  check('"ya pagó" pide el día de pago y propone hoy', !(await page.$eval('#ds-fecha-caja', e => e.hidden)) && /Qué día pagó/.test(await page.textContent('#ds-fecha-lb')) && (await page.inputValue('#ds-fecha')) === '2026-08-26');
  await shot('sg9_descartar_pago');
  await page.click('.motivos-desc input[value=ACUERDO]'); await page.waitForTimeout(200);
  check('"acuerdo o promesa" pide la fecha prometida, vacía, y avisa del Chat', /prometió pagar/.test(await page.textContent('#ds-fecha-lb')) && !(await page.inputValue('#ds-fecha')) && /Chat/.test(await page.textContent('#ds-fecha-ay')));
  await page.click('[data-ds-ok]'); await page.waitForTimeout(200);
  check('no deja descartar sin la fecha prometida', /prometió pagar/.test(await page.textContent('#ds-err')));
  await page.fill('#ds-fecha', '2026-08-28'); await shot('sg10_descartar_promesa');
  await page.fill('#ds-det', 'Dijo que paga el viernes'); await page.click('[data-ds-ok]'); await page.waitForTimeout(1500);
  const d = m.plain(m.run('leerDescartes_()')).find(x => x.motivo === 'ACUERDO');
  check('el descarte guarda la fecha prometida', d && d.fechaRef === '2026-08-28');
  const pr = seg().promesas.find(x => x.fechaRef === '2026-08-28');
  check('y la promesa queda en Seguimiento para el aviso de Chat', !!pr);
  check('el aviso descartado salió de "Salen hoy"', !(await page.$('#v-avisos [data-descartar="' + key + '"]')));
  await page.click('[data-avtab="descartados"]'); await page.waitForTimeout(300);
  check('en Descartados se ve "Prometió pagar el 28/08/2026"', /Prometió pagar el 28\/08\/2026/.test(await page.textContent('#sec-descartados')));

  // ── Celular
  await page.setViewportSize({ width: 390, height: 800 }); await page.evaluate(() => irA('seg')); await page.waitForTimeout(500);
  await page.click('[data-sgtab="cobranza"]'); await page.waitForTimeout(300);
  check('en celular no hay desplazamiento horizontal', await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1), await page.evaluate(() => document.documentElement.scrollWidth + ' / ' + window.innerWidth + ' ' + [...document.querySelectorAll('#v-seg *')].filter(e => e.getBoundingClientRect().right > window.innerWidth + 1 && e.offsetParent).slice(0, 6).map(e => e.tagName + '.' + e.className.toString().slice(0, 30) + ':' + Math.round(e.getBoundingClientRect().right)).join(' ')));
  await shot('sg11_celular', true);
  if (process.env.DEBUG_ANCHO) console.log('CULPABLES', await page.evaluate(() => { const out = []; const base = document.documentElement.scrollWidth;
    [...document.querySelectorAll('#v-seg *')].forEach(e => { const d = e.style.display; e.style.display = 'none'; const w = document.documentElement.scrollWidth; e.style.display = d; if (w < base && out.length < 8) out.push(e.tagName + '#' + e.id + '.' + e.className.toString().slice(0, 30) + ' ->' + w); }); return base + ' ' + out.join(' | '); }));

  check('sin errores de JavaScript', errs.length === 0, errs.slice(0, 3).join(' | '));
  console.log(log.join('\n')); console.log('\n' + log.filter(l => l.startsWith('ok')).length + ' ok, ' + log.filter(l => l.startsWith('FALLA')).length + ' FALLA');
  await browser.close();
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exit(1); });
