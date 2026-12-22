// Lectura de fechas del Rep1 en el navegador: fechas reales de Excel (cualquier formato) y texto día/mes o mes/día.
const path = require('path'), fs = require('fs');
const ROOT = path.resolve(__dirname, '..');
const NM = process.env.NODE_MODULES_EXTRA || '/opt/npm-tools/node_modules';
let pw; try { pw = require(NM + '/playwright'); } catch (e) { pw = require(NM + '/playwright-core'); }
const XLSX_DIR = process.env.XLSX_DIR || NM + '/xlsx';
const XLSX = require(XLSX_DIR);
const inc = n => fs.readFileSync(ROOT + '/' + n + '.html', 'utf8');
const log = []; const check = (n, ok, x) => { log.push((ok ? 'ok   - ' : 'FALLA - ') + n + (x ? '  ' + x : '')); if (!ok) process.exitCode = 1; };
const H = ['Fecha Vencimiento', 'Línea de Crédito', 'Nombre de Cliente', 'Capital', 'Interés', 'Otros', 'IVA', 'Importe', 'Moneda'];
function libro(fechas, fmt) {
  const ws = XLSX.utils.aoa_to_sheet([H].concat(fechas.map((f, i) => [f, 101100 + i, 'X', 1, 1, 0, 0, 2, 'MXN'])), { cellDates: true });
  if (fmt) Object.keys(ws).forEach(k => { if (/^A\d+$/.test(k) && ws[k].t === 'd') ws[k].z = fmt; });
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'H'); return Buffer.from(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx', cellDates: false })).toString('base64');
}
const D = (y, m, d) => new Date(y, m - 1, d);
const casos = [
  ['fechas reales con formato día/mes', libro([D(2026, 12, 23), D(2026, 12, 28), D(2027, 1, 5)], 'dd/mm/yyyy'), ['2026-12-23', '2026-12-28', '2027-01-05']],
  ['fechas reales con formato mes/día', libro([D(2026, 12, 23), D(2026, 12, 28), D(2027, 1, 5)], 'mm/dd/yyyy'), ['2026-12-23', '2026-12-28', '2027-01-05']],
  ['texto día/mes', libro(['23/12/2026', '28/12/2026', '05/01/2027']), ['2026-12-23', '2026-12-28', '2027-01-05']],
  ['texto mes/día', libro(['12/23/2026', '12/28/2026', '01/05/2027']), ['2026-12-23', '2026-12-28', '2027-01-05']],
  ['texto ambiguo se toma mes/día como siempre', libro(['12/05/2026']), ['2026-12-05']]
];
(async () => {
  const browser = await pw.chromium.launch({ executablePath: process.env.CHROME || '/opt/pw-browsers/chromium', args: ['--no-sandbox'] });
  const page = await browser.newPage();
  await page.route('**/*', r => r.request().url().startsWith('data:') ? r.continue() : r.abort());
  const js = inc('app_js').match(/function parseXlsx[\s\S]*?\n}\n/)[0];
  await page.setContent('<html><body></body></html>');
  await page.addScriptTag({ path: XLSX_DIR + '/dist/xlsx.full.min.js' });
  await page.addScriptTag({ content: js });
  for (const [n, b64, esperado] of casos) {
    const r = await page.evaluate(async b64 => { const bin = Uint8Array.from(atob(b64), c => c.charCodeAt(0)); const f = new File([bin], 'r.xlsx'); const rows = await parseXlsx(f); return rows.slice(1).map(x => String(x[0]).slice(0, 10)); }, b64);
    check(n, JSON.stringify(r) === JSON.stringify(esperado), r.join(' '));
  }
  await browser.close(); console.log(log.join('\n'));
})().catch(e => { console.log(log.join('\n')); console.error(e); process.exitCode = 1; });
