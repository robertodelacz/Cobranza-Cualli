// Catálogo completo para actualizar: se baja en Excel con fórmulas que buscan en el Maestro; se recalcula (LibreOffice) y se importa.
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
{ const d = JSON.parse(fs.readFileSync(__dirname + '/maestro.json'));
  const iso = v => (v && v.w) ? v.w.slice(0, 10) + 'T12:00:00' : v;
  const rows9 = [d.Cache_Rep9[3]].concat(d.Cache_Rep9.slice(4).filter(f => f[0]).map(f => f.map(iso)));
  m.run(`guardarReporte('rep9', ${JSON.stringify(rows9)}, {})`);
  m.sheets.Cache_Rep9.grid[1][1] = "'2026-12-17 08:00:00"; }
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

  const { execSync } = require('child_process');
  const cat = m.plain(m.run('getCatalogoClientes()'));
  check('Servidor: el catálogo trae todas las líneas (Rep9 + tasas + correos) sin repetir', cat.ok && cat.filas.length > 100 && new Set(cat.filas.map(x => x.linea)).size === cat.filas.length, String(cat.total));
  await page.evaluate(() => { S.estado.permisos = (S.estado.permisos || []).concat(['tasas', 'catalogo']); irA('cartera'); });
  await page.waitForTimeout(600);
  await page.evaluate(() => abrirImportar());
  check('El cuadro de importar ofrece "Descargar el catálogo completo"', /Descargar el catálogo completo/.test(await txt('.modal, [role="dialog"]')));
  const [dl] = await Promise.all([page.waitForEvent('download', { timeout: 15000 }), page.click('[data-catalogo]')]);
  const bajado = TMP + '/' + dl.suggestedFilename(); await dl.saveAs(bajado);
  check('Baja un .xlsx con el nombre del catálogo', /^Catalogo_clientes_para_actualizar\.xlsx$/.test(dl.suggestedFilename()));
  const wb = XLSX.readFile(bajado, { sheetStubs: true });
  check('Hojas: Plantilla primero, luego Maestro, Columnas, Hoy en la plataforma y Cómo usarlo', JSON.stringify(wb.SheetNames) === JSON.stringify(['Plantilla', 'Maestro', 'Columnas', 'Hoy en la plataforma', 'Cómo usarlo']), wb.SheetNames.join('|'));
  const pl = XLSX.utils.sheet_to_json(wb.Sheets['Plantilla'], { header: 1, defval: '', raw: false });
  check('Plantilla: encabezados A–E iguales a los que lee la importación', JSON.stringify(pl[0].slice(0, 5)) === JSON.stringify(['No. de línea', 'Nombre del cliente', 'Tasa', 'Clabe STP', 'Correo o correos']));
  check('Plantilla: una fila por línea del catálogo', pl.length - 1 === cat.filas.length, (pl.length - 1) + ' vs ' + cat.filas.length);
  check('Plantilla: las columnas Tasa/STP/Correo traen fórmulas', !!wb.Sheets['Plantilla'].C2.f && !!wb.Sheets['Plantilla'].D2.f && !!wb.Sheets['Plantilla'].E2.f, '');
  const hoy = XLSX.utils.sheet_to_json(wb.Sheets['Hoy en la plataforma'], { header: 1, defval: '', raw: false });
  const cm = cat.filas.find(x => x.correo && x.stp);
  const filaHoy = hoy.find(r => r[0] === cm.linea);
  check('"Hoy en la plataforma" trae la tasa, STP y correos actuales', filaHoy && String(filaHoy[6]) === cm.stp && filaHoy[7] === cm.correo, JSON.stringify(filaHoy));
  // Maestro de ejemplo (con columnas distintas de las que se esperan, en otro orden y con tipos mezclados)
  const lineas = cat.filas.map(x => x.linea), L = lineas.slice(0, 30);
  const maestro = [['Folio', 'Cliente', 'No. de Contrato', 'Tasa Ordinaria', 'Cuenta CLABE', 'Correos de cobranza', 'Estatus']];
  L.slice(0, 24).forEach((l, i) => maestro.push([i + 1, 'X ' + l, i % 2 ? Number(l) : String(l), i % 3 === 0 ? '36%' : (i % 3 === 1 ? 0.3 : 24), '64618015311' + String(1000000 + i), 'cobro' + i + '@ejemplo.com, otro' + i + '@ejemplo.com', 'Vigente']));
  const mae = XLSX.utils.aoa_to_sheet(maestro); wb.Sheets['Maestro'] = mae;
  // el usuario ajusta los nombres de los encabezados en la hoja Columnas
  wb.Sheets['Columnas'].B3 = { t: 's', v: 'Tasa Ordinaria' }; wb.Sheets['Columnas'].B4 = { t: 's', v: 'Cuenta CLABE' }; wb.Sheets['Columnas'].B5 = { t: 's', v: 'Correos de cobranza' };
  const armado = TMP + '/armado.xlsx'; XLSX.writeFile(wb, armado);
  const out = TMP + '/calc'; fs.mkdirSync(out, { recursive: true });
  execSync('soffice --headless --convert-to xlsx --outdir ' + out + ' ' + armado, { stdio: 'pipe', timeout: 120000 });
  const wb2 = XLSX.readFile(out + '/armado.xlsx');
  const col2 = XLSX.utils.sheet_to_json(wb2.Sheets['Columnas'], { header: 1, defval: '', raw: false });
  check('Columnas: encuentra los 4 encabezados del Maestro', col2.slice(1).every(r => r[3] === 'Encontrado'), JSON.stringify(col2.slice(1).map(r => r[3])));
  const p2 = XLSX.utils.sheet_to_json(wb2.Sheets['Plantilla'], { header: 1, defval: '', raw: false });
  const byL = new Map(p2.slice(1).map(r => [String(r[0]), r]));
  const i0 = 0, i1 = 1, i2 = 2;
  const r0 = byL.get(L[i0]), r1 = byL.get(L[i1]), r2 = byL.get(L[i2]);
  check('Fórmulas: encuentra la línea aunque en el Maestro sea texto o número', r0[5] !== '' && r1[5] !== '' && r0[6] === 'En el Maestro' && r1[6] === 'En el Maestro', JSON.stringify([r0[5], r1[5]]));
  check('Fórmulas: trae el correo (con coma) del Maestro', r0[4] === 'cobro0@ejemplo.com, otro0@ejemplo.com', r0[4]);
  check('Fórmulas: trae la CLABE completa de 18 dígitos como texto', /^\d{18}$/.test(String(r0[3])) && r0[3] === '646180153111000000', String(r0[3]));
  check('Fórmulas: la tasa viene del Maestro (36% / 0.3 / 24)', /36/.test(r0[2]) && /0?\.3|30/.test(r1[2]) && /24/.test(r2[2]), JSON.stringify([r0[2], r1[2], r2[2]]));
  const fuera = p2.slice(1).find(r => !L.slice(0, 24).includes(String(r[0])));
  check('Las líneas que no están en el Maestro quedan vacías y lo dicen', fuera && fuera[2] === '' && fuera[3] === '' && fuera[4] === '' && fuera[6] === 'No está en el Maestro', JSON.stringify(fuera));
  // lo que sale de la plantilla ya recalculada se importa tal cual
  const val = m.plain(m.run(`validarImportacion(${JSON.stringify(p2.map(r => r.slice(0, 5)))})`));
  check('La importación acepta la Plantilla recalculada (cambian 24 líneas)', val.ok && val.resumen.cambian + val.resumen.nuevas === 24, JSON.stringify(val.resumen));
  check('Las líneas fuera del Maestro no cuentan como error: se avisan como "sin datos" y no se cambian', val.resumen.conError === 0 && val.resumen.sinCambios === p2.length - 1 - 24 && val.ignoradas.some(x => /sin tasa, cuenta STP ni correo/.test(x)), JSON.stringify([val.resumen, val.ignoradas]));
  // un Maestro sin la hoja pegada avisa en vez de llenar basura
  const wb3 = XLSX.readFile(bajado, { sheetStubs: true }); const armado3 = TMP + '/vacio.xlsx'; XLSX.writeFile(wb3, armado3);
  execSync('soffice --headless --convert-to xlsx --outdir ' + out + ' ' + armado3, { stdio: 'pipe', timeout: 120000 });
  const p3 = XLSX.utils.sheet_to_json(XLSX.readFile(out + '/vacio.xlsx').Sheets['Plantilla'], { header: 1, defval: '', raw: false });
  check('Sin pegar el Maestro: avisa y deja Tasa/STP/Correo vacíos', /Falta la hoja Maestro/.test(p3[1][6]) && p3[1][2] === '' && p3[1][3] === '' && p3[1][4] === '', JSON.stringify(p3[1]));
  check('Sin errores en la consola', errs.length === 0, errs.join(' | '));
  console.log(log.join('\n')); await browser.close(); process.exit(process.exitCode || 0);
})();
