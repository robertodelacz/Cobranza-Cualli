// Mocks de Apps Script respaldados por el Excel real (maestro.json)
const fs = require('fs');
const { makeContext, loadGs, Utilities, wallToInstant } = require('./load');

function build(opts) {
  opts = opts || {};
  const data = JSON.parse(fs.readFileSync(__dirname + '/maestro.json', 'utf8'));
  let tz = opts.sheetTz || 'America/Phoenix';          // inferencia: hoja en UTC-7
  const sheets = {};
  const mails = [], fetches = [], triggers = [], props = {}, destinos = {};

  const toCell = v => v;
  function Sheet(name, grid) { this.name = name; this.grid = grid || []; }
  const readCell = v => {
    if (v && typeof v === 'object' && v.w) { const m = v.w.match(/(\d+)-(\d+)-(\d+) (\d+):(\d+):(\d+)/); return wallToInstant(+m[1], +m[2], +m[3], +m[4], +m[5], +m[6], tz); }
    return v === undefined || v === null ? '' : v;
  };
  const writeCell = v => {
    if (Object.prototype.toString.call(v) === '[object Date]') return { w: Utilities.formatDate(v, tz, 'yyyy-MM-dd HH:mm:ss') };
    return v;
  };
  Sheet.prototype.getLastRow = function () {
    for (let i = this.grid.length - 1; i >= 0; i--) if ((this.grid[i] || []).some(c => c !== null && c !== undefined && c !== '')) return i + 1;
    return 0;
  };
  Sheet.prototype.getMaxColumns = function () { return 60; };
  Sheet.prototype.getRange = function (r, c, nr, nc) {
    const sh = this; nr = nr || 1; nc = nc || 1;
    if (typeof r === 'string') { // A1 notation simple: 'B2'
      const m = r.match(/^([A-Z]+)(\d+)$/); let col = 0; for (const ch of m[1]) col = col * 26 + ch.charCodeAt(0) - 64; r = +m[2]; c = col; nr = 1; nc = 1;
    }
    const rng = {
      getValues() { const out = []; for (let i = 0; i < nr; i++) { const row = []; for (let j = 0; j < nc; j++) row.push(readCell((sh.grid[r - 1 + i] || [])[c - 1 + j])); out.push(row); } return out; },
      getValue() { return rng.getValues()[0][0]; },
      setValues(vals) { vals.forEach((row, i) => { while (sh.grid.length < r + i) sh.grid.push([]); const g = sh.grid[r - 1 + i] = sh.grid[r - 1 + i] || []; row.forEach((v, j) => { while (g.length < c - 1 + j) g.push(null); g[c - 1 + j] = writeCell(v); }); }); return rng; },
      setValue(v) { return rng.setValues([[v]]); },
      clearContent() { for (let i = 0; i < nr; i++) { const g = sh.grid[r - 1 + i]; if (g) for (let j = 0; j < nc; j++) g[c - 1 + j] = null; } return rng; },
      setFormula() { return rng; }
    };
    return new Proxy(rng, { get(t, p) { if (p in t) return t[p]; return () => new Proxy(rng, this); } });
  };
  Sheet.prototype.getName = function () { return this.name; };
  Sheet.prototype.setName = function (n) { this.name = n; return this; };
  Sheet.prototype.getProtections = function () { return this.protecciones || []; };
  Sheet.prototype.protect = function () {
    const p = { desc: '', editores: [{ getEmail: () => 'robertodelacruz@cualli.mx' }, { getEmail: () => 'otro@cualli.mx' }], dominio: true };
    p.setDescription = d => { p.desc = d; return p; }; p.getDescription = () => p.desc;
    p.addEditor = u => { if (!p.editores.some(e => e.getEmail() === u.getEmail())) p.editores.push(u); return p; };
    p.getEditors = () => p.editores.slice();
    p.removeEditors = us => { p.editores = p.editores.filter(e => !us.some(u => u.getEmail() === e.getEmail())); return p; };
    p.canDomainEdit = () => p.dominio; p.setDomainEdit = v => { p.dominio = v; return p; };
    (this.protecciones = this.protecciones || []).push(p); return p;
  };
  Sheet.prototype.copyTo = function (dest) { const c = new Sheet(this.name, JSON.parse(JSON.stringify(this.grid))); dest.__sheets.push(c); return c; };
  Sheet.prototype.insertSheet = null;
  Sheet.prototype.setRowHeight = Sheet.prototype.setColumnWidth = Sheet.prototype.setFrozenRows = function () {};
  Object.keys(data).forEach(n => sheets[n] = new Sheet(n, data[n]));
  // Las pruebas viejas asumen la regla uniforme (cada L días): DIAS_DESCARGA vacío salvo que se pida otra cosa.
  if (sheets.Config) { sheets.Config.grid.push(['DIAS_DESCARGA', opts.dias === undefined ? '' : opts.dias, '']); sheets.Config.grid.push(['CONTEO_DIAS_AVISO', opts.conteo === undefined ? 'HABILES' : opts.conteo, '']); if (!opts.sinArranque) sheets.Config.grid.push(['AVISOS_DESDE_VENCIMIENTO', opts.desdeVenc || '', '']); }

  const ss = {
    getSheetByName: n => sheets[n] || null,
    insertSheet: n => (sheets[n] = new Sheet(n, [])),
    getSpreadsheetTimeZone: () => tz,
    setSpreadsheetTimeZone: z => { tz = z; }
  };
  const ctx = makeContext({
    SpreadsheetApp: {
      openById: id => id === (opts.idOriginal || 'ORIGINAL') || !destinos[id] ? ss : destinos[id],
      ProtectionType: { SHEET: 'SHEET', RANGE: 'RANGE' },
      create: nombre => { const id = 'DEST' + Object.keys(destinos).length; const sheetsD = [new Sheet('Hoja 1', [])]; const d = { id, nombre, __sheets: sheetsD,
        getId: () => id, getSheets: () => sheetsD.slice(), getSheetByName: n => sheetsD.find(x => x.name === n) || null,
        deleteSheet: sh => { sheetsD.splice(sheetsD.indexOf(sh), 1); } }; destinos[id] = d; return d; }
    },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = v; }, deleteProperty: k => { delete props[k]; } }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    MailApp: { sendEmail: (to, subj, plain, adv) => { if (opts.failTo && to.indexOf(opts.failTo) >= 0) throw new Error('Servicio no disponible'); mails.push({ to, subj, plain, adv }); }, getRemainingDailyQuota: () => opts.cuota === undefined ? 1500 : opts.cuota },
    Session: { getActiveUser: () => ({ getEmail: () => opts.usuario || 'robertodelacruz@cualli.mx' }), getEffectiveUser: () => ({ getEmail: () => opts.dueno || 'robertodelacruz@cualli.mx' }) },
    UrlFetchApp: { fetch: (u, o) => { fetches.push({ u, o }); return { getResponseCode: () => 200 }; } },
    ScriptApp: { getProjectTriggers: () => triggers, deleteTrigger: t => { triggers.splice(triggers.indexOf(t), 1); },
      newTrigger: fn => { const t = { fn, getHandlerFunction: () => fn }; const b = { timeBased: () => b, everyDays: () => b, onWeekDay: () => b, atHour: () => b, nearMinute: () => b, inTimezone: () => b, create: () => { triggers.push(t); return t; } }; return b; },
      getService: () => ({ getUrl: () => 'https://script.google.com/macros/s/XXXX/exec' }), WeekDay: { MONDAY: 'MONDAY' } },
    Logger: { log: () => {} },
    HtmlService: {},
    __HOY__: opts.hoy || '',
    __HORA__: opts.hora === undefined ? 12 : opts.hora
  });
  loadGs(ctx, ['Config.gs', 'Calendario.gs', 'Tandas.gs', 'Datos.gs', 'Motor.gs', 'Email.gs', 'PruebaCorreo.gs', 'Sender.gs', 'Chat.gs', 'Setup.gs', 'Seguridad.gs', 'Cartera.gs', 'CalculadoraSaldos.gs', 'Seguimiento.gs', 'Importar.gs', 'Clientes.gs', 'Directorio.gs', 'PosVencimiento.gs', 'Resultados.gs', 'Api.gs']);
  const run = s => require('vm').runInContext(s, ctx);
  return { ctx, run, sheets, mails, fetches, triggers, props, ss, destinos, setTz: z => { tz = z; }, plain: o => JSON.parse(JSON.stringify(o)) };
}
module.exports = { build };
