// "Tu día" no marca pendientes mientras carga, y ningún fondo grande se ve rosado. SHOTS=carpeta guarda capturas; ANCHO=…
const path = require('path'), fs = require('fs');
const ROOT = path.resolve(process.env.RAIZ || path.join(__dirname, '..')), NM = process.env.NODE_MODULES_EXTRA || '/opt/npm-tools/node_modules';
const { chromium } = require(NM + '/playwright'), { build } = require('./mock');
const inc = n => fs.readFileSync(ROOT + '/' + n + '.html', 'utf8'), html = inc('index').replace(/<\?!= include\('(\w+)'\); \?>/g, (_, n) => inc(n));
const ANCHO = Number(process.env.ANCHO || 2500), OUT = process.env.SHOTS || ''; if (OUT) fs.mkdirSync(OUT, { recursive: true });
const m = build({ hoy: '2026-08-26', dias: '1,4', conteo: 'NATURALES' }); m.run('inicializarV2()');
m.sheets.Bitacora_Envios.grid = m.sheets.Bitacora_Envios.grid.slice(0, 2);
[m.sheets.Cache_Rep1, m.sheets.Cache_Rep9].forEach(sh => { sh.grid[1][1] = "'2026-08-26 08:00:00"; });
[['100977', '2026-08-20'], ['101402', '2026-08-10']].forEach(x => m.run(`agregarBitacora_([[new Date(), fechaDeKey_('${x[1]}'), 'T-5', '${x[0]}', 'CLIENTE', 'x@x.mx', 1000, 'ENVIADO', 'OK', 'u', '', '', 'MXN', 3, 0, 0, 0, 'MANUAL', 'AV-${x[0]}', fechaDeKey_('${x[1]}')]])`));
const check = (n, ok, x) => { console.log((ok ? 'ok   - ' : 'FALLA - ') + n + (!ok && x ? '  ' + x : '')); if (!ok) process.exitCode = 1; };
(async () => {
  const br = await chromium.launch({ executablePath: '/opt/pw-browsers/chromium', args: ['--no-sandbox'] }), page = await br.newPage({ viewport: { width: ANCHO, height: ANCHO > 800 ? 1250 : 900 } });
  const errs = []; page.on('pageerror', e => errs.push(e.message)); await page.route(/^https?:/, r => r.abort());
  let soltar; const espera = new Promise(r => { soltar = r; }); let primera = true;
  await page.exposeFunction('__gs', async (fn, a) => { if (fn === 'getCola' && primera) { primera = false; await espera; } try { return JSON.stringify(m.plain(m.run(fn + '(' + a.map(x => JSON.stringify(x === undefined ? null : x)).join(',') + ')'))); } catch (e) { return JSON.stringify({ ok: false, error: 'EXC ' + e.message }); } });
  await page.setContent(html.replace('<body>', "<body><script>window.SPLASH_MS=0;(function(){const mk=(ok,ko)=>new Proxy({},{get:(_,p)=>{if(p==='withSuccessHandler')return f=>mk(f,ko);if(p==='withFailureHandler')return f=>mk(ok,f);return (...a)=>{window.__gs(p,a).then(s=>ok&&ok(JSON.parse(s)),e=>ko&&ko(e));};}});window.google={script:{run:mk(),host:{},history:{push(){},replace(){},setChangeHandler(){}},url:{getLocation(f){f({hash:'',parameter:{}})}}}};})();</script>"), { waitUntil: 'load' });
  await page.waitForFunction(() => { const b = document.querySelector('#lado-dia'); return b && !b.hidden && b.innerHTML; }, null, { timeout: 8000 });
  await page.waitForTimeout(300); const t0 = await page.textContent('#lado-dia');
  check('mientras carga: no dice que falte algo ni muestra 1/3', !/Falta|Sigue|\d\/\d/.test(t0) && /Revisando/.test(t0), t0);
  if (OUT) await page.screenshot({ path: OUT + '/cargando-' + ANCHO + '.png' });
  soltar(); await page.waitForSelector('#v-hoy .hero2'); await page.waitForTimeout(1600);
  await page.evaluate(() => { document.querySelector('#modal-root').innerHTML = ''; document.querySelector('#tour-root').innerHTML = ''; });
  const t1 = await page.textContent('#lado-dia'); check('al terminar: muestra el estado real', /Sigue:|Todo listo/.test(t1) && !/Revisando/.test(t1), t1);
  const rosas = () => page.evaluate(() => [...document.querySelectorAll('body, body *')].filter(e => { const r = e.getBoundingClientRect(); if (r.width < 300 || r.height < 30) return false; const s = getComputedStyle(e), cs = (s.backgroundColor + s.backgroundImage).match(/rgba?\([^)]+\)/g) || []; return cs.some(c => { const v = c.match(/[\d.]+/g).map(Number); return !(v[3] === 0) && v[0] > 225 && v[0] - v[1] > 7 && Math.abs(v[1] - v[2]) < 9; }); }).map(e => e.className || e.tagName));
  for (const v of ['hoy', 'avisos', 'seg', 'datos', 'cartera', 'reportes']) { await page.evaluate(x => irA(x), v); await page.waitForTimeout(700); const r = await rosas(); check('sin fondos rosados en ' + v, !r.length, r.slice(0, 4).join(' | ')); if (OUT && (v === 'hoy' || v === 'avisos' || v === 'seg')) await page.screenshot({ path: OUT + '/' + v + '-' + ANCHO + '.png' }); }
  if (ANCHO > 1040) for (const v of ['hoy', 'cartera', 'config', 'seg']) { await page.evaluate(x => irA(x), v); await page.waitForTimeout(400); const r = await page.evaluate(() => { const t = [...document.querySelectorAll('#mod-tabs button')].map(b => b.getBoundingClientRect().right), i = document.querySelector('.cab-info').getBoundingClientRect(); return [Math.max(0, ...t), i.width ? i.left + 38 : innerWidth, document.documentElement.scrollWidth - innerWidth]; }); check('menú de ' + v + ' no choca con la franja gris', r[0] <= r[1] && r[2] <= 1, r.join(' ')); }
  check('sin errores en la página', !errs.length, errs.join(' | ')); await br.close();
})().catch(e => { console.log('FALLA -', e.message); process.exit(1); });
