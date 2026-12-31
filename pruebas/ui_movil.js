// Celular: recorre todas las pantallas en 360/390/430 px y revisa que nada se salga, se encime o quede imposible de tocar.
// ANCHO=390 corre un solo ancho (para lanzarlos a la vez). SHOTS=carpeta guarda capturas.
const path = require('path'), fs = require('fs');
const ROOT = path.resolve(process.env.RAIZ || path.join(__dirname, '..'));
const NM = process.env.NODE_MODULES_EXTRA || '/opt/npm-tools/node_modules';
const XLSX_DIR = process.env.XLSX_DIR || '/tmp/claude-0/-home-claude/6575ef0f-af4e-54d4-a831-ca08dafd1df5/scratchpad/ui/node_modules/xlsx';
const { chromium } = require(NM + '/playwright');
const { build } = require('./mock');
const inc = n => fs.readFileSync(ROOT + '/' + n + '.html', 'utf8');
const html = inc('index').replace(/<\?!= include\('(\w+)'\); \?>/g, (_, n) => inc(n));
const OUT = process.env.SHOTS || ''; if (OUT) fs.mkdirSync(OUT, { recursive: true });
const m = build({ hoy: '2026-08-24', dias: '1,4', conteo: 'NATURALES' });
m.run('inicializarV2()');
{ const d = JSON.parse(fs.readFileSync(__dirname + '/maestro.json'));
  const iso = v => (v && v.w) ? v.w.slice(0, 10) + 'T12:00:00' : v;
  const rows1 = [['Fecha Vencimiento', 'Linea de Crédito', 'Nombre de Cliente', 'Capital', 'Interés', 'Otros', 'IVA', 'Importe', 'Moneda']].concat(d.Cache_Rep1.slice(4).filter(f => f[1]).map(f => f.map(iso)));
  const rows9 = [d.Cache_Rep9[3]].concat(d.Cache_Rep9.slice(4).filter(f => f[0]).map(f => f.map(iso)));
  m.run(`guardarReporte('rep9', ${JSON.stringify(rows9)}, {})`); m.run(`guardarReporte('rep1', ${JSON.stringify(rows1)}, {})`);
  [m.sheets.Cache_Rep1, m.sheets.Cache_Rep9].forEach(sh => { sh.grid[1][1] = "'2026-08-24 08:00:00"; });
  m.run('guardarRep11(' + JSON.stringify(JSON.parse(fs.readFileSync(__dirname + '/rep11_muestra.json', 'utf8'))) + ', {fechaReporte: "2026-08-25", archivo: "rep11.xlsx"})');
  const av = (l, v, c) => m.run(`agregarBitacora_([[new Date(), fechaDeKey_('${v}'), 'T-5', '${l}', '${c}', 'x@x.mx', 1000, 'ENVIADO', 'OK', 'u', '', '', 'MXN', 3, 0, 0, 0, 'MANUAL', 'AV-${l}-${v}', fechaDeKey_('${v}')]])`);
  av('100977', '2026-08-20', 'CLIENTE 649'); av('101402', '2026-08-10', 'CLIENTE 212'); }

/* Se ejecuta en la página: lo que se sale del ancho sin poder deslizarse, lo que no se puede tocar y las letras muy chicas. */
function revisar(raizSel) {
  const W = document.documentElement.clientWidth, raiz = document.querySelector(raizSel), fuera = [], chicos = [], letra = {}, campos = [], desliza = [];
  const visible = e => { const s = getComputedStyle(e), r = e.getBoundingClientRect(); return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.opacity !== '0'; };
  const nombre = e => e.tagName.toLowerCase() + (e.id ? '#' + e.id : '') + (typeof e.className === 'string' && e.className ? '.' + e.className.trim().split(/\s+/).slice(0, 2).join('.') : '') + ' "' + (e.textContent || '').trim().replace(/\s+/g, ' ').slice(0, 28) + '"';
  const contenido = e => { for (let p = e.parentElement; p; p = p.parentElement) { const s = getComputedStyle(p); if (/auto|scroll|hidden|clip/.test(s.overflowX) && p !== document.body && p !== document.documentElement) return p; } return null; };
  raiz.querySelectorAll('*').forEach(e => {
    if (e.closest('svg') && e.tagName !== 'svg') return; if (!visible(e)) return;
    const r = e.getBoundingClientRect(), c = contenido(e);
    if (r.right > W + 1 && !c) fuera.push(nombre(e) + ' ' + Math.round(r.right));
    if (/auto|scroll/.test(getComputedStyle(e).overflowX) && e.scrollWidth > e.clientWidth + 2) desliza.push(nombre(e) + ' ' + e.clientWidth + '/' + e.scrollWidth);
    if (e.matches('button, a[href], summary, select, input:not([type=hidden]):not([type=file])')) { const caja = e.matches('input[type=checkbox], input[type=radio]') && e.closest('label') ? e.closest('label').getBoundingClientRect() : r; if (caja.height < 32 || caja.width < 28) chicos.push(nombre(e) + ' ' + Math.round(caja.width) + 'x' + Math.round(caja.height)); }
    if (e.matches('input:not([type=checkbox]):not([type=radio]):not([type=file]):not([type=range]):not([type=color]), select, textarea') && parseFloat(getComputedStyle(e).fontSize) < 16) campos.push(nombre(e) + ' ' + getComputedStyle(e).fontSize);
    if ([...e.childNodes].some(n => n.nodeType === 3 && n.textContent.trim())) { const f = parseFloat(getComputedStyle(e).fontSize); if (f < 11) letra[nombre(e).split(' ')[0]] = f; }
  });
  return { doc: document.documentElement.scrollWidth, W, fuera: fuera.slice(0, 8), nFuera: fuera.length, desliza: desliza.slice(0, 6), chicos: [...new Set(chicos.map(x => x))].slice(0, 6), nChicos: chicos.length, letra, campos: campos.slice(0, 5), nCampos: campos.length };
}
module.exports = { revisar };

(async () => {
  const browser = await chromium.launch({ executablePath: '/opt/pw-browsers/chromium', args: ['--no-sandbox'] });
  for (const ancho of (process.env.ANCHO ? [Number(process.env.ANCHO)] : [360, 390, 430])) {
    const ctx = await browser.newContext({ viewport: { width: ancho, height: 800 }, isMobile: true, hasTouch: true, deviceScaleFactor: Number(process.env.ESCALA) || 1 }), page = await ctx.newPage(); page.setDefaultTimeout(4000);
    const errs = []; page.on('pageerror', e => errs.push(e.message));
    await page.route('**/xlsx.full.min.js', r => r.fulfill({ path: XLSX_DIR + '/dist/xlsx.full.min.js', contentType: 'application/javascript' }));
    await page.route('https://fonts.googleapis.com/**', r => r.abort()); await page.route('https://fonts.gstatic.com/**', r => r.abort());
    await ctx.route(/cualli\.mx|accounts\.google\.com/, r => r.abort());
    await page.exposeFunction('__gs', (fn, args) => { try { return JSON.stringify(m.plain(m.run(fn + '(' + args.map(a => JSON.stringify(a === undefined ? null : a)).join(',') + ')'))); } catch (e) { return JSON.stringify({ ok: false, error: 'EXC ' + e.message }); } });
    const mock = '<script>window.SPLASH_MS=0;</script>' + `<script>(function(){const mk=(ok,ko)=>new Proxy({},{get:(_,p)=>{if(p==='withSuccessHandler')return f=>mk(f,ko);if(p==='withFailureHandler')return f=>mk(ok,f);return (...a)=>{window.__gs(p,a).then(s=>ok&&ok(JSON.parse(s)),e=>ko&&ko(e));};}});window.google={script:{run:mk(null,null)}};})();</script>`;
    await page.setContent(html.replace('<body>', '<body>' + mock), { waitUntil: 'load' });
    if (process.env.SIN_VISTA_CORREO) await page.evaluate(() => Object.defineProperty(HTMLIFrameElement.prototype, 'srcdoc', { set() {} }));   // en esta máquina la vista previa cierra el navegador
    await page.waitForSelector('#v-hoy h1, #v-hoy .hero2', { timeout: 8000 }); await page.waitForTimeout(600);
    const PARTE = process.env.PARTE || '';   // 'vistas' o 'paneles' corre solo esa mitad
    const TODAS = await page.evaluate(() => VISTAS.filter(v => v !== 'estilo'));
    for (const v of PARTE === 'paneles' ? [] : TODAS) {
      await page.evaluate(x => { irA(x); scrollTo(0, 0); }, v); await page.waitForTimeout(450);
      const r = await page.evaluate(revisar, 'body');
      const mal = r.doc > r.W + 1 || r.nFuera > 0;
      console.log((mal ? 'FALLA - ' : 'ok   - ') + ancho + ' ' + v + (process.env.DETALLE ? '\n   ' + JSON.stringify(r) : mal ? '  ' + JSON.stringify(r.fuera) : ''));
      if (mal) process.exitCode = 1;
      if (OUT) { await page.addStyleTag({ content: '*,*::before,*::after{animation:none!important;transition:none!important}' }); const alto = Math.min(2600, await page.evaluate(() => document.documentElement.scrollHeight)); await page.setViewportSize({ width: ancho, height: alto }); await page.waitForTimeout(80); await page.screenshot({ path: OUT + '/m' + ancho + '_' + v + '.png' }); await page.setViewportSize({ width: ancho, height: 800 }); }
    }
    // ── Paneles y ventanas: se abre cada uno y se revisa igual ──
    const paso = async (n, abrir) => { if (PARTE === 'vistas') return; try { await abrir(); } catch (e) { console.log('FALLA - ' + ancho + ' ' + n + ' no se pudo abrir: ' + e.message.split('\n')[0]); process.exitCode = 1; return; } await page.waitForTimeout(500); const r = await page.evaluate(revisar, 'body'), mal = r.doc > r.W + 1 || r.nFuera > 0; console.log((mal ? 'FALLA - ' : 'ok   - ') + ancho + ' ' + n + (process.env.DETALLE ? '\n   ' + JSON.stringify(r) : mal ? '  ' + JSON.stringify(r.fuera) : '')); if (mal) process.exitCode = 1; if (OUT) await page.screenshot({ path: OUT + '/m' + ancho + '_x_' + n + '.png' }); };
    const ir = async v => { if (PARTE === 'vistas') return; await page.evaluate(x => { cerrarModal(); cerrarLateral(); irA(x); }, v); await page.waitForTimeout(450); };
    await ir('clientes'); await paso('ficha', () => page.click('#v-clientes tr[data-linea] .quien'));
    await ir('clientes'); await paso('alta', () => page.click('[data-alta-cliente]'));
    await ir('clientes'); await paso('marcar', () => page.click('#v-clientes tr[data-linea] .mk'));
    await ir('avisos'); await paso('aviso', () => page.click('#v-avisos tr.clic .quien'));
    await paso('correo', () => page.click('[data-ver-correo]'));
    await ir('avisos'); await paso('descartar', () => page.click('#v-avisos tr[data-key] [data-descartar]'));
    await ir('cartera'); await paso('saldo', () => page.click('#v-cartera tr.clic .quien'));
    await ir('historial'); await paso('envio', () => page.click('#v-historial tr[data-hist] .quien'));
    await ir('venc'); await paso('vencimiento', () => page.click('#v-venc .vc-fila >> nth=0'));
    await ir('seg'); await paso('seguimiento', () => page.click('#v-seg [data-sg-fila] >> nth=0'));
    await ir('hoja'); await paso('cuota', () => page.click('.tabla.hoja tbody tr.clic >> nth=0'));
    if (ancho <= 760) { await ir('avisos'); await page.evaluate(() => scrollTo(0, 900)); await paso('menu', () => page.click('#btn-menu')); }
    if (PARTE !== 'vistas' && ancho <= 760) { const n = await page.$$eval('[data-menu-v]', b => b.length); await page.click('[data-menu-v="calendario"]'); const bien = n === TODAS.length && await page.evaluate(() => S.vista === 'calendario' && !document.querySelector('#menu-m') && getComputedStyle(document.documentElement).overflow !== 'hidden'); console.log((bien ? 'ok   - ' : 'FALLA - ') + ancho + ' el menú abre todas las secciones y lleva a la elegida'); if (!bien) process.exitCode = 1; }
    if (ancho <= 760) { await ir('hoy'); await paso('tutorial', () => page.evaluate(() => abrirTour(0))); await page.evaluate(() => cerrarTour()); }
    await ir('hoy'); await paso('ayuda', () => page.click('#btn-ayuda2')); await ir('hoy'); await paso('buscador', () => page.click('#btn-paleta')); await page.keyboard.press('Escape');
    await ir('calc'); await paso('calculo', async () => { const l = await page.evaluate(() => S.calc.plat.lineas.find(x => x.tasa && x.saldoVencido > 0).linea); await page.fill('#calc-q', l); await page.click('#calc-sug [data-calc-sel]'); await page.waitForSelector('.cs-info'); await page.fill('#calc-fecha', '2026-09-01'); await page.click('[data-calc-pena="si"]'); await page.click('[data-calc-calcular]'); await page.waitForSelector('.cr-total'); });
    await ir('config'); await paso('prueba', () => page.evaluate(() => { const b = [...document.querySelectorAll('.cfg-tabs button')].find(x => /^Correo/.test(x.textContent.trim())); b.click(); }));
    console.log((errs.length ? 'FALLA - ' : 'ok   - ') + ancho + ' sin errores ' + errs.join(' | ')); if (errs.length) process.exitCode = 1;
    await ctx.close();
  }
  await browser.close(); process.exit(process.exitCode || 0);
})();
