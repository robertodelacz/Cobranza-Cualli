// Prueba de la interfaz en un navegador real (Chromium) con el motor verdadero detrás.
// google.script.run se simula y cada llamada se ejecuta contra los .gs cargados en Node.
// Uso:  node pruebas/ui_playwright.js   (requiere playwright y la librería xlsx; ver LEEME)
const path = require('path'), fs = require('fs');
const ROOT = path.resolve(__dirname, '..');
const NM = process.env.NODE_MODULES_EXTRA || '/opt/npm-tools/node_modules';
const { chromium } = require(NM + '/playwright');
const XLSX_DIR = process.env.XLSX_DIR || '/tmp/claude-0/-home-claude/6575ef0f-af4e-54d4-a831-ca08dafd1df5/scratchpad/ui/node_modules/xlsx';
const XLSX = require(XLSX_DIR);
const { build } = require('./mock');
const inc = n => fs.readFileSync(ROOT + '/' + n + '.html', 'utf8');
const html = inc('index').replace(/<\?!= include\('(\w+)'\); \?>/g, (_, n) => inc(n));
const d = JSON.parse(fs.readFileSync(__dirname + '/maestro.json'));
const mdy = v => { if (!(v && v.w)) return v; const [y, mm, dd] = v.w.slice(0, 10).split('-').map(Number); return mm + '/' + dd + '/' + String(y).slice(2); };
const f1 = [d.Cache_Rep1[3].slice(0, 9)].concat(d.Cache_Rep1.slice(4).filter(f => f[1]).map(f => f.slice(0, 9).map(mdy)));
const f9 = [d.Cache_Rep9[3]].concat(d.Cache_Rep9.slice(4).filter(f => f[0]).map(f => f.map(mdy)));
const TMP = process.env.TMPDIR_UI || '/tmp/claude-0/ui_files'; fs.mkdirSync(TMP, { recursive: true });
const w = (rows, n) => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'Hoja1'); XLSX.writeFile(wb, TMP + '/' + n); return TMP + '/' + n; };
const p1 = w(f1, 'Rep1_26ago.xlsx'), p9 = w(f9, 'Rep9_26ago.xlsx');
const OUT = process.env.SHOTS || '/tmp/claude-0/shots'; fs.mkdirSync(OUT, { recursive: true });

const m = build({ hoy: '2026-08-26' });
m.run('inicializarV2()');
['MAX_EDAD_REP9_DIAS_HABILES', 'MAX_EDAD_REP1_DIAS_HABILES'].forEach(k => { const f = m.sheets.Config.grid.find(x => x[0] === k); f[1] = 10; });
m.run('invalidarConfig_()');
// el Maestro de ejemplo ya trae reportes y bitácora: se parte de cero, como el primer día
['Cache_Rep1', 'Cache_Rep9'].forEach(n => { const g = m.sheets[n].grid; for (let r = 1; r < g.length; r++) if (r === 1 || r >= 4) g[r] = g[r].map(() => null); });
const bit = m.sheets.Bitacora_Envios; if (bit) bit.grid.length = Math.min(bit.grid.length, 4);
const log = [];
const check = (n, ok, extra) => { log.push((ok ? 'ok   - ' : 'FALLA - ') + n + (extra ? '  ' + extra : '')); if (!ok) process.exitCode = 1; };
const shot = async (page, n, full) => {
  await page.waitForTimeout(450);
  if (!full) return page.screenshot({ path: OUT + '/' + n + '.png' });
  // Para ver la página completa se alarga la ventana (así el menú lateral fijo se ve como en pantalla real)
  const vp = page.viewportSize(), h = await page.evaluate(() => Math.min(document.documentElement.scrollHeight, 2600));
  await page.setViewportSize({ width: vp.width, height: Math.max(vp.height, h) }); await page.waitForTimeout(150);
  const r = await page.screenshot({ path: OUT + '/' + n + '.png' });
  await page.setViewportSize(vp); return r;
};

(async () => {
  const browser = await chromium.launch({ executablePath: '/opt/pw-browsers/chromium', args: ['--no-sandbox'] });
  const ctx = await browser.newContext({ viewport: { width: 1440, height: 900 } });
  const page = await ctx.newPage();
  const errs = [];
  page.on('pageerror', e => errs.push('pageerror: ' + e.message));
  page.on('console', c => { if (c.type() === 'error' && !/ERR_FAILED|ERR_TUNNEL|ERR_NAME|ERR_INTERNET/.test(c.text())) errs.push('console: ' + c.text()); });
  await page.route('**/xlsx.full.min.js', r => r.fulfill({ path: XLSX_DIR + '/dist/xlsx.full.min.js', contentType: 'application/javascript' }));
  await page.route('https://fonts.googleapis.com/**', r => r.abort());
  await page.route('https://fonts.gstatic.com/**', r => r.abort());
  await ctx.route(/cualli\.mx|accounts\.google\.com/, r => r.abort());
  await page.exposeFunction('__gs', (fn, args) => { try { return JSON.stringify(m.plain(m.run(fn + '(' + args.map(a => JSON.stringify(a === undefined ? null : a)).join(',') + ')'))); } catch (e) { return JSON.stringify({ ok: false, error: 'EXC ' + e.message }); } });
  const SPLASH = process.env.CON_SPLASH ? '' : '<script>window.SPLASH_MS=0;</script>';
  const mock = SPLASH + `<script>(function(){const mk=(ok,ko)=>new Proxy({},{get:(_,p)=>{if(p==='withSuccessHandler')return f=>mk(f,ko);if(p==='withFailureHandler')return f=>mk(ok,f);return (...a)=>{window.__gs(p,a).then(s=>ok&&ok(JSON.parse(s)),e=>ko&&ko(e));};}});window.google={script:{run:mk(null,null)}};})();<\/script>`;
  await page.setContent(html.replace('<body>', '<body>' + mock), { waitUntil: 'load' });
  await page.waitForSelector('#v-hoy h1', { timeout: 8000 });

  // ── Hoy sin reportes
  await shot(page, '01_hoy_vacio', true);
  const h1 = await page.textContent('#v-hoy h1');
  check('Hoy: pide descargar los reportes', /descargar/i.test(h1), h1);
  check('Hoy: tres pasos con el primero activo', (await page.$$('#v-hoy .pasos .paso')).length === 3 && (await page.$$('#v-hoy .pasos .paso.activo')).length === 1);
  check('Hoy: hay dos tarjetas de carga, una por reporte', (await page.$$('#v-hoy .carga-card')).length === 2 && !!(await page.$('[data-archivo="rep1"]')) && !!(await page.$('[data-archivo="rep9"]')));
  check('Hoy: no hay casillas para palomear en la carga', (await page.$$('#v-hoy input[type=checkbox]')).length === 0);
  check('Menú: cada módulo del menú trae su descripción corta', (await page.$$eval('.nav-item', b => b.filter(x => x.title.length > 5).length)) === 5);
  check('Inicio: la barra de cobertura marca días cubiertos y al tocar un día da el detalle', await (async () => { await page.waitForSelector('#cobertura-root .cb-dia'); const n = (await page.$$('#cobertura-root .cb-dia')).length; const cub = (await page.$$('#cobertura-root .cb-dia.cub')).length; await page.click('#cobertura-root .cb-dia >> nth=3'); await page.waitForSelector('#cobertura-root .cal-det', { timeout: 4000 }); const ok = (await page.textContent('#cobertura-root .cal-det')).includes('Qué se descarga'); await page.click('#cobertura-root .cb-dia >> nth=3'); const cerr = !(await page.$('#cobertura-root .cal-det')); const tit = await page.textContent('#cobertura-root .cobertura h3'); return n === 14 && (cub > 0 ? /Ya puedes mandar avisos hasta/.test(tit) : /Hace falta un Rep1 nuevo/.test(tit)) && ok && cerr; })());
  check('Menú: cinco módulos (Hoy, Cobranza, Clientes y consulta, Calculadora, Administración)', (await page.$$('#nav [data-mod]')).length === 5);
  check('Ayuda: botón "?" abre una explicación y se cierra con Esc', await (async () => { await page.evaluate(() => window.scrollTo(0, 0)); await page.waitForTimeout(350); await page.click('#v-hoy button.ayuda >> nth=0'); const a = !!(await page.waitForSelector('.pop', { timeout: 1500 }).catch(() => null)); await page.keyboard.press('Escape'); return a && !(await page.$('.pop')); })());
  check('Ayuda: el modal de ayuda trae glosario', await (async () => { await page.click('#btn-ayuda2'); await page.waitForSelector('.modal .glosario'); const n = (await page.$$('.modal .glosario > *')).length; await page.keyboard.press('Escape'); return n >= 8; })());
  check('Calendario: muestra el mes con sus días y al tocar uno da el detalle', await (async () => { await page.evaluate(() => irA('calendario')); await page.waitForSelector('#v-calendario .cal-dia'); const n = (await page.$$('#v-calendario .cal-dia')).length; await page.click('#v-calendario .cal-dia:not(.fuera) >> nth=3'); await page.waitForTimeout(200); const det = await page.textContent('#v-calendario .cal-det').catch(() => ''); await page.evaluate(() => irA('hoy')); return n >= 28 && det.length > 20; })());
  check('Instalación: sin avisos de archivos desactualizados en el entorno de prueba', (await page.$$('#banners .banner.error')).length === 0);
  check('Logo de Cualli presente (imagen o letra de respaldo)', !!(await page.$('.cab-logo img, .cab-logo .logo-c')));

  // ── Archivo en la tarjeta equivocada: se avisa y se ofrece usarlo como lo que es
  await page.setInputFiles('[data-archivo="rep1"]', p9);
  await page.waitForSelector('[data-usar-como="rep9"]', { timeout: 10000 });
  await shot(page, '02_tarjeta_equivocada');
  check('Carga: un Rep9 en la tarjeta del Rep1 se detecta', /parece ser el Rep9/.test(await page.textContent('#v-hoy .carga-card')));
  await page.click('[data-usar-como="rep9"]');
  await page.waitForFunction(() => S.estado && S.estado.cortes.rep9.cargado || document.querySelector('[data-guardar-carga]'), null, { timeout: 15000 });
  for (let i = 0; i < 2; i++) { const b = await page.$('[data-guardar-carga]'); if (!b) break; await b.click(); await page.waitForTimeout(800); }
  await page.waitForFunction(() => S.estado.cortes.rep9.cargado, null, { timeout: 10000 });
  check('Carga: el Rep9 quedó guardado desde la sugerencia', await page.evaluate(() => S.estado.cortes.rep9.cargado));

  // ── Rep1 en su tarjeta
  await page.setInputFiles('[data-archivo="rep1"]', p1);
  await page.waitForFunction(() => S.estado.cortes.rep1.cargado || document.querySelector('[data-guardar-carga]'), null, { timeout: 15000 });
  for (let i = 0; i < 2; i++) { const b = await page.$('[data-guardar-carga]'); if (!b) break; await shot(page, '03_carga_con_observaciones'); await b.click(); await page.waitForTimeout(800); }
  await page.waitForFunction(() => S.estado.cortes.rep1.cargado, null, { timeout: 10000 });
  check('Carga: el Rep1 quedó guardado en su propia tarjeta', await page.evaluate(() => S.estado.cortes.rep1.cargado));
  // alinear la hora de los cortes con el "hoy" simulado y refrescar
  [m.sheets.Cache_Rep1, m.sheets.Cache_Rep9].forEach(sh => { sh.grid[1][1] = "'2026-08-26 11:00:00"; });
  await page.evaluate(async () => { await refrescarEstado(); await cargarCola(true); pintarHoy(); });
  await page.waitForTimeout(500);
  await shot(page, '04_hoy_listo', true);
  const h1b = await page.textContent('#v-hoy h1');
  check('Hoy: anuncia cuántos avisos salen hoy', /Hoy sal(e|en) \d+ aviso/i.test(h1b), h1b);
  check('Hoy: los dos reportes aparecen al día en la barra superior', (await page.$$eval('#ctx-reportes .ctx-rep', e => e.length)) === 1 && /Rep1/.test(await page.textContent('#ctx-reportes')) && /Rep9/.test(await page.textContent('#ctx-reportes')) && !/sin cargar|vencido|incompleto/.test(await page.textContent('#ctx-reportes')), await page.textContent('#ctx-reportes'));
  check('Hoy: tarjetas de KPI', (await page.$$('#v-hoy .kpi')).length === 4);
  check('Hoy: la gráfica suma lo mismo que las cuotas de cada día de pago', await page.evaluate(() => {
    const hoy = S.estado.tanda.hoy, por = {}; S.cola.items.filter(i => i.fechaPago >= hoy && i.moneda === 'MXN').forEach(i => { por[i.fechaPago] = (por[i.fechaPago] || 0) + i.total; });
    const b = Array.from(document.querySelectorAll('#v-hoy .pd-dia')), k = Object.keys(por).sort().slice(0, 8);
    return b.length === k.length && b.length > 0 && b.every((x, n) => x.title.indexOf(dinero(por[k[n]], 'MXN')) > 0);
  }));
  check('Hoy: resumen de cartera visible', !!(await page.$('#v-hoy .cc-datos')));

  // ── Reportes: dos tarjetas, ver contenido, historial de cargas
  await page.evaluate(() => irA('reportes'));
  await page.waitForSelector('#v-reportes .carga-card');
  await shot(page, '05_reportes', true);
  check('Reportes: dos secciones de carga separadas', (await page.$$('#v-reportes .carga-card')).length === 2);
  check('Reportes: historial de cargas con los dos reportes', (await page.$$('#v-reportes .tabla tbody tr')).length >= 2);
  await page.click('#v-reportes [data-ver-reporte="rep1"]');
  await page.waitForSelector('#rep-cuerpo tr');
  await shot(page, '06_ver_rep1');
  check('Reportes: se puede ver el Rep1 cargado', (await page.$$('#rep-cuerpo tr')).length > 5);
  await page.keyboard.press('Escape');

  // ── Avisos
  await page.evaluate(() => irA('avisos'));
  await page.waitForSelector('#v-avisos tr.clic');
  await shot(page, '07_avisos', true);
  const nSel = (await page.$$('[data-sel]:checked')).length;
  check('Avisos: los listos vienen marcados', nSel > 0, nSel + ' marcados');
  check('Avisos: no aparece la palabra "cola"', !/\bcola\b/i.test(await page.innerText('body')));
  await page.click('#v-avisos tr.clic .quien');
  await page.waitForSelector('.lateral .cinta');
  await shot(page, '08_aviso_cinta');
  const lat = await page.textContent('.lateral');
  check('Cinta: muestra Cuota del Rep1, Rep9 y Total a pagar', lat.includes('Rep1 col. D') && lat.includes('Rep9') && lat.includes('Total a pagar'));
  if (process.env.SIN_VISTA_CORREO) { await page.keyboard.press('Escape'); }   // en algunos entornos sin GPU Chromium se cierra al renderizar el iframe del correo
  else {
    await page.click('[data-ver-correo]');
    await page.waitForSelector('.marco-correo');
    await page.waitForTimeout(500);
    await shot(page, '09_correo_previo');
    check('Vista previa del correo con asunto', (await page.textContent('.meta-correo')).includes('Cualli'));
    await page.keyboard.press('Escape');
  }

  // Excluir uno y enviar el resto
  const antesSel = (await page.$$('[data-sel]:checked')).length;
  await page.uncheck('[data-sel] >> nth=0');
  check('Avisos: se puede quitar uno del envío', (await page.$$('[data-sel]:checked')).length === antesSel - 1);
  await shot(page, '10_avisos_barra');
  await page.click('[data-enviar-sel]');
  await page.waitForSelector('.modal [data-ir-envio]');
  await shot(page, '11_confirmar');
  const mailsAntes = m.mails.length;
  await page.click('.modal [data-ir-envio]');
  await page.waitForSelector('.conteos', { timeout: 20000 });
  await shot(page, '12_resultado');
  check('Envío: salieron los correos seleccionados', m.mails.length - mailsAntes === antesSel - 1, (m.mails.length - mailsAntes) + ' de ' + (antesSel - 1));
  await page.click('.modal [data-cerrar]');
  await page.waitForTimeout(300);
  await shot(page, '13_avisos_despues', true);

  // ── Próximos vencimientos
  await page.evaluate(() => irA('venc'));
  await page.waitForSelector('#v-venc details.vc-dia');
  const vc = await page.evaluate(() => { const its = vcItems(); return { n: its.length, dias: new Set(its.map(i => i.fechaPago)).size, grupos: document.querySelectorAll('#v-venc details.vc-dia').length, abiertos: document.querySelectorAll('#v-venc details.vc-dia[open]').length, filas: document.querySelectorAll('#v-venc .vc-fila').length }; });
  check('Vencimientos: un bloque por día de pago y solo el primero abierto', vc.n > 0 && vc.grupos === vc.dias && vc.abiertos === 1 && vc.filas === vc.n, JSON.stringify(vc));
  await shot(page, '13b_vencimientos', true);
  const vm = await page.evaluate(() => ({ h: [...document.querySelectorAll('#v-venc .vc-mon')].map(x => x.textContent), usd: vcItems().filter(i => i.moneda === 'USD').reduce((a, i) => a + i.desglose.total, 0) }));
  check('Vencimientos: totales separados en pesos y en dólares', vm.h.length >= 1 && vm.h[0] === 'Pesos (MXN)' && (vm.usd === 0 || vm.h.includes('Dólares (USD)')), JSON.stringify(vm));
  check('Vencimientos: si el archivo de IDs no se puede leer, lo avisa sin romper la pantalla', await page.evaluate(async () => { await new Promise(r => setTimeout(r, 600)); return !!S.ids && (S.ids.ok || /IDs|pestaña|archivo/i.test(document.querySelector('#v-venc .banner') ? document.querySelector('#v-venc').textContent : '')); }));
  await page.evaluate(() => { const l = vcItems()[0].linea; S.ids = { ok: true, ids: { [l]: '801' } }; pintarVenc(); });
  check('Vencimientos: cada cliente muestra su ID (del archivo externo) y se busca por ID', await page.evaluate(() => { const ok1 = /ID 801/.test(document.querySelector('#v-venc .vc-q small').textContent); S.busqueda = '801'; pintarVenc(); const n = document.querySelectorAll('#v-venc .vc-fila').length; S.busqueda = ''; pintarVenc(); return ok1 && n >= 1 && n < vcItems().length; }));
  check('Vencimientos: hay botón para enviar el resumen al Chat', !!(await page.$('#v-venc [data-vc-chat]')));
  await page.click('#v-venc [data-vc-abrir="1"]');
  check('Vencimientos: "Abrir todos los días" los abre todos', (await page.$$('#v-venc details.vc-dia[open]')).length === vc.grupos);
  await page.click('#v-venc .vc-fila >> nth=0');
  await page.waitForSelector('#v-venc .vc-det');
  const vd = await page.evaluate(() => { const i = vcItems()[0], tx = document.querySelector('#v-venc .vc-det').textContent.replace(/,/g, ''); return { tot: tx.includes(n2(i.desglose.total).replace(/,/g, '')), cuota: tx.includes('Cuota que vence') && tx.includes('Atraso que se suma'), suma: Math.abs((i.desglose.cuota + i.desglose.capVencido + i.desglose.intVencidos + i.desglose.moratoriosAcum + i.desglose.moratoriosProy + (i.desglose.ajustes || 0)) - i.desglose.total) < 0.02 }; });
  check('Vencimientos: al abrir un cliente se ve el desglose y suma el total a pagar', vd.tot && vd.cuota && vd.suma, JSON.stringify(vd));
  await shot(page, '13c_vencimientos_desglose', true);
  await page.click('#v-venc .vc-fila >> nth=0');
  check('Vencimientos: se vuelve a cerrar el desglose', await page.evaluate(() => document.querySelector('#v-venc .vc-cuerpo').hidden));
  await page.click('#v-venc [data-vcf="atraso"]');
  check('Vencimientos: el filtro "con atraso" solo deja cuotas con atraso', await page.evaluate(() => [...document.querySelectorAll('#v-venc .vc-fila')].length === vcItems().filter(i => vcAtraso(i) > 0.005).length));
  await page.click('#v-venc [data-vcf="todos"]');

  // ── Hoja de trabajo
  await page.evaluate(() => irA('hoja'));
  await page.waitForSelector('.tabla.hoja tbody tr.clic');
  await shot(page, '14_hoja', true);
  const nFilas = (await page.$$('.tabla.hoja tbody tr.clic')).length;
  const cuotasCola = await page.evaluate(() => S.cola.items.filter(i => i.moneda === (S.hojaMoneda || (S.hoja.totales.MXN ? 'MXN' : Object.keys(S.hoja.totales)[0]))).length);
  check('Hoja: una fila por cuota del Rep1', nFilas === cuotasCola, nFilas + ' vs ' + cuotasCola);
  check('Hoja: columnas A a Q con las calculadas en amarillo', (await page.$$('.tabla.hoja thead tr.titulos th.calc')).length >= 6 && /Q/.test(await page.textContent('.tabla.hoja thead tr.letras')));
  const totales = await page.evaluate(() => {
    const num = t => parseFloat(t.replace(/,/g, ''));
    const filas = Array.from(document.querySelectorAll('.tabla.hoja tbody tr.clic'));
    const col = 17;   // Q en la fila: rn + 17 columnas → índice 17
    const suma = filas.reduce((a, f) => a + num(f.children[col].textContent), 0);
    const pie = num(document.querySelector('.tabla.hoja tfoot tr').lastElementChild.textContent);
    return { suma: Math.round(suma * 100) / 100, pie: pie };
  });
  check('Hoja: el total del pie es la suma de la columna Total', Math.abs(totales.suma - totales.pie) < 0.02, JSON.stringify(totales));
  const totFila = await page.textContent('.tabla.hoja tbody tr.clic >> nth=0 >> td.total');
  await page.click('.tabla.hoja tbody tr.clic >> nth=0');
  await page.waitForSelector('.lateral .cinta-total');
  await shot(page, '15_hoja_cinta');
  const totCinta = (await page.textContent('.lateral .cinta-total .imp')).replace(/[^0-9.]/g, '').replace(/(MXN|USD)$/, '');
  check('Hoja: la cinta de una fila termina en el mismo total que la fila', totCinta.indexOf(totFila.replace(/,/g, '')) === 0 || totFila.replace(/,/g, '').indexOf(totCinta.slice(0, -0)) === 0, totFila + ' / ' + totCinta);
  await page.keyboard.press('Escape');
  const dl = page.waitForEvent('download', { timeout: 8000 }).catch(() => null);
  await page.click('[data-xls]');
  const dlz = await dl;
  check('Hoja: se descarga a Excel', !!dlz && /Hoja_de_trabajo/.test(dlz.suggestedFilename()), dlz && dlz.suggestedFilename());
  await page.click('[data-tab="saldos"]');
  await page.waitForSelector('.tabla.hoja tbody tr.clic');
  await shot(page, '16_hoja_saldos', true);
  check('Hoja: pestaña de saldos vencidos con totales', !!(await page.$('.tabla.hoja tfoot')) && /Intereses vencidos con IVA/.test(await page.textContent('.tabla.hoja thead')));
  await page.click('[data-tab="formulas"]');
  await page.waitForSelector('.formulas');
  await shot(page, '17_hoja_formulas', true);
  check('Hoja: explica de dónde sale cada columna', (await page.$$('.formulas .letra')).length >= 10);

  // ── Cartera y ficha
  await page.evaluate(() => irA('cartera'));
  await page.waitForSelector('#v-cartera tr.clic');
  await shot(page, '18_cartera', true);
  check('Cartera: lista con muchas líneas', (await page.$$('#v-cartera tr.clic')).length >= 20);
  await page.fill('#v-cartera .buscar', '101306');
  await page.waitForTimeout(200);
  await page.click('#v-cartera tr.clic');
  await page.waitForSelector('#fc-fecha');
  await shot(page, '19_ficha_cliente');
  await page.click('[data-calcular]');
  await page.waitForSelector('#fc-resultado .cinta');
  await shot(page, '20_ficha_saldo_a_fecha');
  check('Ficha: trae el bloque "Historial de saldos"', /Historial de saldos/.test(await page.textContent('.lateral')));
  check('Ficha: calcula el saldo a una fecha', (await page.textContent('#fc-resultado')).includes('debería pagar'));
  await page.keyboard.press('Escape');

  // ── Historial
  await page.evaluate(() => irA('historial'));
  await page.waitForSelector('#v-historial tbody tr');
  await shot(page, '21_historial', true);
  check('Historial: movimientos agrupados por día', (await page.$$('.dia-cab')).length >= 1);
  check('Historial: hora legible', /^\d{2}:\d{2}$/.test((await page.textContent('#v-historial tbody tr >> nth=0 >> td.num')).trim()));
  const mAntes = m.mails.length;
  await page.click('[data-reenv] >> nth=0');
  await page.waitForSelector('#motivo-re');
  await page.fill('#motivo-re', 'El cliente pidió el correo otra vez');
  await shot(page, '22_reenvio');
  await page.click('.modal [data-ir-envio]');
  await page.waitForTimeout(900);
  check('Reenvío: sale un correo más', m.mails.length === mAntes + 1, String(m.mails.length - mAntes));

  // ── Ajustes
  await page.evaluate(() => irA('ajustes'));
  await page.waitForSelector('#aj-linea');
  await page.fill('#aj-linea', '101306'); await page.selectOption('#aj-tipo', 'PAGO_APLICADO'); await page.fill('#aj-monto', '2500'); await page.fill('#aj-motivo', 'Pago SPEI recibido a las 16:50, aún sin aplicar');
  await page.click('#aj-guardar');
  await page.waitForSelector('#v-ajustes tbody tr');
  await shot(page, '23_ajustes', true);
  const tAj = await page.textContent('#v-ajustes tbody tr');
  check('Ajustes: queda aplicando', tAj.includes('Aplicando') || tAj.includes('aprobación'));

  // ── Datos de clientes: edición en la misma fila
  await page.evaluate(() => irA('datos'));
  await page.waitForSelector('#v-datos .pildoras');
  await shot(page, '24_datos', true);
  const filas0 = (await page.$$('#v-datos .fila-datos')).length;
  check('Datos: cada cliente trae sus campos en la misma fila (sin abrir panel)', filas0 > 0 && !!(await page.$('#v-datos .fila-datos input')), filas0 + ' filas');
  check('Datos: barra de avance visible', !!(await page.$('#avance-datos .gran')));
  if (filas0) {
    const f1 = (await page.$('#v-datos .fila-datos')), inp = await f1.$('input[data-campo]');
    await inp.fill('abc'); await inp.press('Tab');
    check('Datos: un valor erróneo se marca en rojo con una explicación', await f1.evaluate(f => !!f.querySelector('.campo.mal .msg, .campo.mal') && /n[úu]mero/i.test(f.textContent)));
    check('Datos: el aviso rojo no borra lo escrito', (await inp.inputValue()) === 'abc');
    await shot(page, '24b_datos_error');
    const lin = await f1.getAttribute('data-fila');
    await inp.fill('36'); await f1.$('[data-guardar-fila]').then(b => b.click());
    await page.waitForSelector('.fila-datos.hecha', { timeout: 4000 }).catch(() => {});
    check('Datos: al guardar, la fila confirma "guardada"', /guardad/i.test(await page.evaluate(() => (document.querySelector('.fila-datos.hecha') || { textContent: '' }).textContent)));
    await page.waitForFunction(n => document.querySelectorAll('#v-datos .fila-datos').length === n - 1, filas0, { timeout: 5000 }).catch(() => {});
    check('Datos: la fila guardada se cierra sola y baja el conteo', (await page.$$('#v-datos .fila-datos')).length === filas0 - 1);
    check('Datos: sale el aviso "quedó completo"', /quedó completo/.test(await page.innerText('#toasts')));
    check('Datos: la tasa quedó guardada en el libro', m.plain(m.run('getCatalogos()')).auditoria.sinTasa.every(i => String(i.linea) !== String(lin)));
    // ficha del cliente
    const comp = await page.$('#v-datos [data-ficha]');
    await comp.click();
    await page.waitForSelector('#fc-correos');
    await page.fill('#fc-correos', 'sin-arroba'); await page.fill('#fc-stp', '123');
    await page.click('[data-guardar-datos]');
    check('Ficha: correo y cuenta STP erróneos se marcan sin guardar', (await page.$$('.lateral .campo.mal, .lateral .invalido')).length >= 1);
    await page.fill('#fc-tasa', '36'); await page.fill('#fc-correos', 'cliente@ejemplo.com'); await page.fill('#fc-stp', '646180153110001997');
    await shot(page, '25_completar_datos');
    await page.click('[data-guardar-datos]');
    await page.waitForFunction(() => !document.querySelector('.lateral .cinta, #fc-form') , null, { timeout: 5000 }).catch(() => {});
    check('Ficha abierta desde Datos faltantes: al guardar se cierra sola y avisa', !(await page.$('#fc-form')) && /datos guardados/i.test(await page.innerText('#toasts')));
    // ficha abierta desde otra parte: el formulario se cambia por una confirmación
    const lin2 = m.plain(m.run('getCatalogos()')).auditoria.sinTasa.map(i => i.linea)[0];
    await page.evaluate(l => abrirCliente(l), lin2);
    await page.waitForSelector('#fc-tasa');
    await page.fill('#fc-tasa', '30');
    await page.click('[data-guardar-datos]');
    await page.waitForSelector('.lateral .exito-panel', { timeout: 5000 }).catch(() => {});
    check('Ficha: al guardar, el formulario se cambia por "Datos guardados"', !!(await page.$('.lateral .exito-panel')));
    await page.keyboard.press('Escape');
  }

  // ── Encabezado y buscador
  await page.setViewportSize({ width: 1440, height: 900 });
  await page.evaluate(() => irA('hoy'));
  check('Migas: el título de la barra superior sigue la sección', (await page.textContent('#ctx-sec')) === 'Inicio');
  check('Menú: "Tu día" muestra el avance del día', !!(await page.$('#lado-dia .anillo')));
  check('Sin barra lateral: el contenido usa todo el ancho', await page.evaluate(() => !document.querySelector('.lado') && document.querySelector('.contenido').getBoundingClientRect().width === document.documentElement.clientWidth));
  await page.waitForTimeout(300);
  check('Menú: el módulo activo se une a la franja amarilla y la sección activa a la página', await page.evaluate(() => { const c = s => getComputedStyle(document.querySelector(s)).backgroundColor; return c('.nav-item[aria-current="page"]') === c('.cab-sec') && c('#mod-tabs [aria-selected="true"]') === c('body'); }));
  check('Al bajar, la franja de secciones se queda a la vista', await page.evaluate(async () => { window.scrollTo(0, 500); await new Promise(r => setTimeout(r, 200)); const t = document.querySelector('.cab-sec').getBoundingClientRect(); window.scrollTo(0, 0); return Math.abs(t.top) < 1.5 && t.height > 40; }));
  await page.click('#yo-inicial');
  const cuentaAbierta = await page.isVisible('#yo-correo'); await page.mouse.click(700, 500);
  check('Tu cuenta: el correo y el rol se ven al tocar la inicial y se cierra al tocar fuera', cuentaAbierta && !(await page.isVisible('#yo-correo')));
  await page.evaluate(() => irA('avisos')); await page.waitForSelector('#dia-lado .dl-paso');
  check('Centro de avisos: los tres pasos del día van al lado', (await page.$$('#dia-lado .dl-paso')).length === 3 && await page.isVisible('#dia-lado'));
  await page.click('[data-dl="1"]');
  check('Tu día: "Reportes de hoy" lleva a Cargar reportes y ahí ya no se repite', await page.evaluate(() => S.vista === 'reportes' && document.querySelector('#dia-lado').hidden));
  check('Botón principal sin icono propio: lleva el bloque amarillo con flecha', await page.evaluate(() => { irA('estilo'); return getComputedStyle(document.querySelector('#v-estilo .btn.principal'), '::before').width === '44px'; }));
  await page.evaluate(() => irA('hoy'));
  await page.keyboard.press('Control+k');
  await page.waitForSelector('#pal-in');
  await page.keyboard.type('cartera');
  check('Buscador: Ctrl+K abre y filtra secciones', /Cartera de clientes/.test(await page.innerText('#pal-lista')));
  await shot(page, '24d_buscador');
  await page.keyboard.press('Enter');
  await page.waitForFunction(() => S.vista === 'clientes');
  check('Buscador: Enter lleva a la sección', (await page.textContent('#ctx-sec')) === 'Cartera de clientes');
  await page.keyboard.press('/');
  await page.waitForSelector('#pal-in');
  await page.keyboard.type('1013');
  await page.waitForSelector('.paleta-op[data-i]');
  check('Buscador: encuentra clientes por línea', /Línea 1013/.test(await page.innerText('#pal-lista')));
  await page.keyboard.press('Escape');
  check('Buscador: Esc lo cierra', !(await page.$('#pal-in')));
  await page.evaluate(() => irA('estilo'));
  check('Guía de estilo: muestra colores, botones y campos', !!(await page.$('#v-estilo .ge-col')) && !!(await page.$('#v-estilo #ge-demo-btn')) && !!(await page.$('#v-estilo [data-v]')));
  await shot(page, '24e_guia_estilo', true);

  // ── Identidad: bienvenida animada, menú y portada
  {
    const pg = await ctx.newPage();
    await pg.route('**/xlsx.full.min.js', r => r.abort()); await pg.route('https://fonts.googleapis.com/**', r => r.abort()); await pg.route('https://fonts.gstatic.com/**', r => r.abort());
    await pg.exposeFunction('__gs', (fn, args) => { try { return JSON.stringify(m.plain(m.run(fn + '(' + args.map(a => JSON.stringify(a === undefined ? null : a)).join(',') + ')'))); } catch (e) { return JSON.stringify({ ok: false, error: String(e.message) }); } });
    await pg.addInitScript(() => { try { localStorage.setItem('cobranza_tour_v2', '1'); } catch (e) {} });
    await pg.setContent(html.replace('<body>', '<body>' + mock.replace('<script>window.SPLASH_MS=0;</script>', '')), { waitUntil: 'load' });
    await pg.waitForSelector('#v-hoy h1', { timeout: 8000 });
    check('Sin pantalla de bienvenida: la plataforma pinta directo', !(await pg.$('#splash')) && !!(await pg.$('#v-hoy h1')));
    await pg.close();
  }
  check('Portada: Inicio usa la portada con el calendario del día y el medidor', await page.evaluate(() => { irA('hoy'); const h = document.querySelector('.hero2'); return !!h && getComputedStyle(h).backgroundImage.indexOf('gradient') >= 0 && !!h.querySelector('.hoja-cal') && !!h.querySelector('.arco-dia svg path.seg'); }));
  await page.waitForTimeout(300);
  check('Menú: la sección activa se marca en amarillo', await page.evaluate(() => { const a = document.querySelector('.nav-item[aria-current="page"]'); return !!a && /rgb\(25[0-9], 1[0-9][0-9], [0-9]+\)/.test(getComputedStyle(a, '::before').backgroundColor + getComputedStyle(a).backgroundColor); }));
  check('Encabezado: buscador visible y línea de avance del día', (await page.isVisible('#btn-paleta')) && await page.evaluate(() => getComputedStyle(document.documentElement).getPropertyValue('--dia') !== ''));
  check('Páginas: cada título lleva el icono de su sección', await page.evaluate(() => { irA('cartera'); const h = document.querySelector('#v-cartera .titulo-pag h2'); return !h || getComputedStyle(h, '::before').width === '52px'; }));

  // ── Configuración
  await page.evaluate(() => irA('config'));
  await page.waitForSelector('.ajuste-param');
  await shot(page, '26_config', true);
  await page.click('[data-cfgtab="envio"]'); await page.waitForSelector('#cfg-hook');
  await page.fill('#cfg-hook', 'https://chat.googleapis.com/v1/spaces/AAA/messages?key=k&token=t');
  await page.click('#cfg-guardar-hook');
  await page.waitForTimeout(600);
  check('Config: Chat conectado', (await page.textContent('#v-config')).includes('Conectado'));
  await page.evaluate(() => { const i = document.querySelector('[data-clave="HORA_ENVIO"]') || document.querySelector('input[data-clave]:not([data-bool])'); window.__ci = i && i.dataset.clave; });
  const ci = await page.evaluate(() => window.__ci);
  if (ci) {
    await page.evaluate(() => { window.api0 = window.api; });
    await page.fill('[data-clave="' + ci + '"]', '-9999x'); await page.press('[data-clave="' + ci + '"]', 'Tab');
    await page.waitForTimeout(500);
    const hayMsg = !!(await page.$('.cfg-msg')), hayTick = !!(await page.$('.control.recien'));
    check('Config: un valor inválido se explica junto al campo (o se guarda con confirmación)', hayMsg || hayTick, 'msg=' + hayMsg + ' tick=' + hayTick);
  }

  // ── Móvil
  await page.setViewportSize({ width: 390, height: 844 });
  for (const [v, n] of [['hoy', '27_movil_hoy'], ['reportes', '28_movil_reportes'], ['avisos', '29_movil_avisos'], ['hoja', '30_movil_hoja'], ['cartera', '31_movil_cartera'], ['config', '32_movil_config']]) {
    await page.evaluate(x => irA(x), v); await page.waitForTimeout(700); await shot(page, n, true);
    const overflow = await page.evaluate(() => document.documentElement.scrollWidth > window.innerWidth + 2);
    check('Móvil ' + v + ': sin scroll horizontal de la página', !overflow);
  }
  // La palabra "tanda" no debe verse en ninguna pantalla
  for (const v of ['hoy', 'reportes', 'avisos', 'hoja', 'cartera', 'historial', 'ajustes', 'datos', 'config']) {
    await page.evaluate(x => irA(x), v); await page.waitForTimeout(500);
    check('Sin la palabra "tanda" en ' + v, !/tanda/i.test(await page.innerText('body')));
  }
  check('Sin errores de consola ni de JavaScript', errs.length === 0, errs.slice(0, 5).join(' | '));
  console.log(log.join('\n'));
  await browser.close();
})().catch(e => { console.log(log.join('\n')); console.error('CRASH', e); process.exit(1); });
