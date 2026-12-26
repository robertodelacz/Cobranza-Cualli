// ═══════════════════════════════════════════════════════════════════════════
// IMPORTAR TASAS, CUENTA STP Y CORREOS DESDE UN EXCEL
// Plantilla: No. de línea | Nombre del cliente | Tasa | Clabe STP | Correo o correos
// Primero se revisa todo (validarImportacion) y solo después se guarda (aplicarImportacion).
// Mismas reglas que la captura manual: tasa 0–150 % (36 o 0.36), STP de 18 dígitos, correos válidos.
// ═══════════════════════════════════════════════════════════════════════════

const IMPORTAR_MAX_FILAS = 5000;
const IMPORTAR_ENCABEZADOS = {
  linea: ['no de linea', 'no linea', 'numero de linea', 'num de linea', 'n de linea', 'linea', 'linea de credito'],
  cliente: ['nombre del cliente', 'nombre cliente', 'cliente', 'nombre', 'razon social'],
  tasa: ['tasa', 'tasa anual', 'tasa ordinaria', 'tasa de interes'],
  stp: ['clabe stp', 'clabe', 'cuenta stp', 'stp', 'clabe interbancaria', 'cuenta clabe'],
  correo: ['correo o correos', 'correos', 'correo', 'correo electronico', 'correos electronicos', 'email', 'e-mail'],
  estado: ['estado de la linea', 'estado linea'],
  numCliente: ['num cliente', 'num de cliente', 'numero de cliente', 'no de cliente', 'no cliente']
};

function encImp_(s) { return normEnc_(s).replace(/[.:#°º]/g, '').replace(/\s+/g, ' ').trim(); }

/** Busca la fila de encabezados (en las primeras 10) y devuelve { fila, col:{linea,cliente,tasa,stp,correo} }. */
function detectarColumnasImportacion_(rows) {
  for (let i = 0; i < Math.min(rows.length, 10); i++) {
    const enc = (rows[i] || []).map(encImp_), col = {};
    Object.keys(IMPORTAR_ENCABEZADOS).forEach(k => { const j = enc.findIndex(e => IMPORTAR_ENCABEZADOS[k].indexOf(e) >= 0); if (j >= 0) col[k] = j; });
    if (col.linea !== undefined && (col.tasa !== undefined || col.stp !== undefined || col.correo !== undefined)) return { fila: i, col: col };
  }
  return null;
}

function tasaImportacion_(v) {
  const s = String(v === null || v === undefined ? '' : v).trim();
  if (s === '') return { vacio: true };
  const pct = /%/.test(s);
  let x = Number(s.replace(/[%\s$]/g, '').replace(',', '.'));
  if (isNaN(x)) return { error: 'La tasa "' + s + '" no es un número.' };
  x = pct || x > 1.5 ? x / 100 : x;
  x = Math.round(x * 1e6) / 1e6;
  if (!(x > 0 && x <= 1.5)) return { error: 'La tasa "' + s + '" no es válida (debe estar entre 0 y 150 %; por ejemplo 36% o 0.36).' };
  return { valor: x };
}

function stpImportacion_(v) {
  const s = String(v === null || v === undefined ? '' : v).replace(/[\s-]/g, '');
  if (s === '') return { vacio: true };
  if (/e\+?\d+/i.test(s)) return { error: 'La cuenta STP vino como número científico (Excel la recortó). Pon la columna en formato Texto y vuelve a escribirla.' };
  if (!/^\d{18}$/.test(s)) return { error: 'La cuenta STP debe tener 18 dígitos (trae ' + s.replace(/\D/g, '').length + ').' };
  return { valor: s };
}

function correosImportacion_(v) {
  const s = String(v === null || v === undefined ? '' : v).trim();
  if (s === '') return { vacio: true };
  const partes = s.split(/[,;\n]/).map(x => x.trim()).filter(Boolean);
  const malos = partes.filter(x => !esCorreo_(x));
  if (!partes.length || malos.length) return { error: 'Correo no válido: ' + (malos[0] || s) + '. Separa varios con coma.' };
  const vistos = new Set(), lista = [];
  partes.forEach(x => { const k = x.toLowerCase(); if (!vistos.has(k)) { vistos.add(k); lista.push(x); } });
  return { valor: lista.join(', ') };
}

const claveCorreos_ = t => String(t || '').split(/[,;]/).map(x => x.trim().toLowerCase()).filter(Boolean).sort().join(',');

/** Revisa el archivo contra los catálogos actuales. No escribe nada. */
function analizarImportacion_(rows, modo) {
  const reemplazar = modo === 'reemplazar';
  if (!Array.isArray(rows) || rows.length < 2) return { ok: false, error: 'El archivo no tiene datos.' };
  if (rows.length > IMPORTAR_MAX_FILAS + 12) return { ok: false, error: 'El archivo tiene más de ' + IMPORTAR_MAX_FILAS + ' filas. Divídelo en partes.' };
  const det = detectarColumnasImportacion_(rows);
  if (!det) return { ok: false, error: 'No encontré las columnas. La primera fila debe decir: No. de línea, Nombre del cliente, Tasa, Clabe STP y Correo o correos (al menos la línea y una de las otras).' };
  const col = det.col, ignoradas = [];
  if (col.tasa !== undefined && !puede_('tasas')) { delete col.tasa; ignoradas.push('Tasa (solo Gerencia y Administración pueden cambiar tasas)'); }
  if ((col.stp !== undefined || col.correo !== undefined) && !puede_('catalogo')) { delete col.stp; delete col.correo; ignoradas.push('Clabe STP y correos (no tienes permiso para cambiarlos)'); }
  if (col.tasa === undefined && col.stp === undefined && col.correo === undefined) return { ok: false, error: 'Con tu rol no puedes importar ninguna de las columnas de este archivo.' };
  if (reemplazar) {
    if (!puede_('tasas') || !puede_('catalogo')) return { ok: false, error: 'Reemplazar todo el catálogo necesita permiso de tasas y de catálogo (Gerencia o Administración).' };
    const faltan = ['tasa', 'stp', 'correo'].filter(k => col[k] === undefined).map(k => ({ tasa: 'Tasa', stp: 'Clabe STP', correo: 'Correo o correos' })[k]);
    if (faltan.length) return { ok: false, error: 'Para reemplazar todo, el archivo debe traer las columnas de tasa, Clabe STP y correos. Falta: ' + faltan.join(', ') + '.' };
  }

  const tasas = leerTasas_(), contactos = leerContactos_();
  const vistas = new Map(), filas = []; let sinDatos = 0;
  for (let i = det.fila + 1; i < rows.length; i++) {
    const r = rows[i] || [];
    if (r.every(c => String(c === null || c === undefined ? '' : c).trim() === '')) continue;
    const n = i + 1;                                   // número de fila tal como se ve en Excel
    const linea = normLinea_(r[col.linea]);
    const f = { n: n, linea: linea, cliente: col.cliente !== undefined ? String(r[col.cliente] || '').trim() : '', cambios: [], errores: [], tipo: 'SIN_CAMBIOS', datos: {},
      numCliente: col.numCliente !== undefined ? String(r[col.numCliente] === null || r[col.numCliente] === undefined ? '' : r[col.numCliente]).trim().replace(/\.0+$/, '') : '' };
    if (col.estado !== undefined) {
      const e = normEnc_(r[col.estado]);
      f.estado = !e ? '' : /liquid/.test(e) ? 'LIQUIDADA' : /activ/.test(e) ? 'ACTIVA' : '?';
    }
    filas.push(f);
    if (!linea || !/^\d+$/.test(linea)) { f.errores.push('Falta el número de línea o no es válido.'); f.tipo = 'ERROR'; continue; }
    if (vistas.has(linea)) { f.errores.push('La línea ya aparece en la fila ' + vistas.get(linea) + ' del archivo.'); f.tipo = 'ERROR'; continue; }
    vistas.set(linea, n);
    const t = col.tasa !== undefined ? tasaImportacion_(r[col.tasa]) : { vacio: true };
    const s = col.stp !== undefined ? stpImportacion_(r[col.stp]) : { vacio: true };
    const c = col.correo !== undefined ? correosImportacion_(r[col.correo]) : { vacio: true };
    [t, s, c].forEach(x => { if (x.error) f.errores.push(x.error); });
    if (f.estado === '?') f.errores.push('En "Estado de la línea" escribe Activa o Liquidada.');
    if (f.errores.length) { f.tipo = 'ERROR'; continue; }
    const tp = tasas.get(linea), cp = contactos.get(linea);
    let nueva = false;
    if (!t.vacio) {
      if (!tp) { f.cambios.push({ campo: 'Tasa', antes: '', despues: t.valor }); nueva = true; }
      else if (Math.abs(tp.tasa - t.valor) > 1e-9) f.cambios.push({ campo: 'Tasa', antes: tp.tasa, despues: t.valor });
      f.datos.tasa = t.valor;
    }
    if (!s.vacio || !c.vacio) {
      if (!cp && !reemplazar && (s.vacio || c.vacio)) { f.errores.push('Para dar de alta la línea hacen falta el correo y la cuenta STP.'); f.tipo = 'ERROR'; continue; }
      if (!s.vacio) { if (!cp || cp.stp !== s.valor) f.cambios.push({ campo: 'Clabe STP', antes: cp ? cp.stp : '', despues: s.valor }); f.datos.stp = s.valor; }
      if (!c.vacio) { if (!cp || claveCorreos_(cp.correo) !== claveCorreos_(c.valor)) f.cambios.push({ campo: 'Correos', antes: cp ? cp.correo : '', despues: c.valor }); f.datos.correos = c.valor; }
      if (!cp) nueva = true;
    }
    if (reemplazar && t.vacio && tp) f.cambios.push({ campo: 'Tasa', antes: tp.tasa, despues: '' });
    if (reemplazar && cp && s.vacio && cp.stp) f.cambios.push({ campo: 'Clabe STP', antes: cp.stp, despues: '' });
    if (reemplazar && cp && c.vacio && cp.correo) f.cambios.push({ campo: 'Correos', antes: cp.correo, despues: '' });
    if (reemplazar && !tp && !cp) nueva = true;
    if (!reemplazar && t.vacio && s.vacio && c.vacio) { f.tipo = 'SIN_CAMBIOS'; f.sinDatos = true; sinDatos++; continue; }   // la línea viene sin ningún dato (por ejemplo, no estaba en el Maestro): no se toca
    f.tipo = !f.cambios.length ? 'SIN_CAMBIOS' : nueva ? 'NUEVA' : 'CAMBIA';
  }
  if (!filas.length) return { ok: false, error: 'El archivo no tiene filas con datos debajo de los encabezados.' };
  if (reemplazar) {
    const enArchivo = new Set(filas.filter(f => f.linea).map(f => f.linea));
    const quitar = new Map();
    tasas.forEach((t, l) => { if (!enArchivo.has(l)) quitar.set(l, t.nombre || ''); });
    contactos.forEach((c, l) => { if (!enArchivo.has(l)) quitar.set(l, c.cliente || quitar.get(l) || ''); });
    var eliminadas = Array.from(quitar.keys()).sort().map(l => ({ linea: l, cliente: quitar.get(l) }));
  }
  // Estado de la línea (Activa / Liquidada) que trae el archivo, contra el que tiene hoy
  const est = estadoLineas_();
  filas.forEach(f => {
    if (f.tipo === 'ERROR' || !f.estado) return;
    const hoy = est.get(f.linea) && est.get(f.linea).liquidada ? 'LIQUIDADA' : 'ACTIVA';
    if (hoy !== f.estado) { f.cambioEstado = f.estado; f.cambios.push({ campo: 'Estado', antes: hoy === 'LIQUIDADA' ? 'Liquidada' : 'Activa', despues: f.estado === 'LIQUIDADA' ? 'Liquidada' : 'Activa' }); if (f.tipo === 'SIN_CAMBIOS') f.tipo = 'CAMBIA'; }
  });
  let repetidas = 0;
  tasas.forEach(t => { if (t.duplicada) repetidas++; }); contactos.forEach(c => { if (c.duplicado) repetidas++; });
  if (sinDatos) ignoradas.push(sinDatos + (sinDatos === 1 ? ' línea viene' : ' líneas vienen') + ' sin tasa, cuenta STP ni correo, así que no se cambia');
  return { ok: true, modo: reemplazar ? 'reemplazar' : 'actualizar', columnas: Object.keys(col), ignoradas: ignoradas, filas: filas, eliminadas: reemplazar ? eliminadas : [], repetidas: repetidas };
}

function resumenImportacion_(a) {
  const cuenta = t => a.filas.filter(f => f.tipo === t).length;
  return { filas: a.filas.length, nuevas: cuenta('NUEVA'), cambian: cuenta('CAMBIA'), sinCambios: cuenta('SIN_CAMBIOS'), conError: cuenta('ERROR') };
}

function validarImportacion(rows, modo) {
  return envolver_(() => {
    if (!puede_('tasas') && !puede_('catalogo')) throw new Error('Tu rol no puede importar tasas, cuentas ni correos.');
    const a = analizarImportacion_(rows, modo);
    if (!a.ok) return a;
    const MAX = 300;
    return {
      ok: true, resumen: resumenImportacion_(a), columnas: a.columnas, ignoradas: a.ignoradas,
      cambios: a.filas.filter(f => f.cambios.length).slice(0, MAX).map(f => ({ n: f.n, linea: f.linea, cliente: f.cliente, tipo: f.tipo, cambios: f.cambios })),
      errores: a.filas.filter(f => f.tipo === 'ERROR').slice(0, MAX).map(f => ({ n: f.n, linea: f.linea, cliente: f.cliente, errores: f.errores })),
      hayMasCambios: a.filas.filter(f => f.cambios.length).length > MAX, hayMasErrores: a.filas.filter(f => f.tipo === 'ERROR').length > MAX,
      modo: a.modo, eliminadas: a.eliminadas.slice(0, MAX), totalEliminadas: a.eliminadas.length, repetidas: a.repetidas
    };
  });
}

/** Guarda las filas correctas. Las que traen error se omiten. Todo queda en la hoja Cambios. */
function aplicarImportacion(rows, modo) {
  return envolver_(() => {
    if (!puede_('tasas') && !puede_('catalogo')) throw new Error('Tu rol no puede importar tasas, cuentas ni correos.');
    return conCandado_(() => {
      const a = analizarImportacion_(rows, modo);
      if (!a.ok) return a;
      if (a.modo === 'reemplazar') return reemplazarCatalogo_(a);
      aplicarEstadosImportacion_(a);
      const aplicar = a.filas.filter(f => f.tipo !== 'ERROR' && f.cambios.length);
      if (!aplicar.length && !a.filas.some(f => f.cambioEstado)) return { ok: false, error: 'No hay nada que guardar: todo está igual o trae errores.' };
      const ss = spreadsheet_(), usuario = usuarioActual_().email, ahora = new Date(), bitacora = [];
      const tasas = leerTasas_(), contactos = leerContactos_();
      const r9 = (() => { const sh9 = ss.getSheetByName(SHEETS.CACHE_REP9); const m = new Map(); if (sh9) leerCache_(sh9, 30).forEach(x => { const l = normLinea_(x[0]); if (l && !m.has(l)) m.set(l, x); }); return m; })();

      // — Tasas: se actualiza la columna C en un solo bloque y las nuevas se agregan al final
      const shT = ss.getSheetByName(SHEETS.TASAS), nuevasT = [];
      let colT = null;
      aplicar.forEach(f => {
        const ct = f.cambios.find(x => x.campo === 'Tasa'); if (!ct) return;
        const prev = tasas.get(f.linea);
        if (prev) {
          if (!colT) colT = shT.getRange(3, 3, shT.getLastRow() - 2, 1).getValues();
          colT[prev.fila - 3][0] = ct.despues;
          bitacora.push([ahora, usuario, 'Tasas', f.linea, 'Tasa (importación)', prev.tasa, ct.despues]);
        } else {
          nuevasT.push([Number(f.linea), f.cliente || '', ct.despues]);
          bitacora.push([ahora, usuario, 'Tasas', f.linea, 'Alta (importación)', '', ct.despues]);
        }
      });
      if (colT) shT.getRange(3, 3, colT.length, 1).setValues(colT);
      if (nuevasT.length) shT.getRange(Math.max(shT.getLastRow(), 2) + 1, 1, nuevasT.length, 3).setValues(filasSeguras_(nuevasT));

      // — Correos y STP: columnas D y E en un solo bloque; las líneas nuevas se agregan al final
      const shC = ss.getSheetByName(SHEETS.CORREOS), nuevasC = [];
      let blk = null;
      aplicar.forEach(f => {
        const cc = f.cambios.filter(x => x.campo !== 'Tasa' && x.campo !== 'Estado'); if (!cc.length) return;
        const prev = contactos.get(f.linea);
        if (prev) {
          if (!blk) blk = shC.getRange(3, 4, shC.getLastRow() - 2, 2).getValues();
          const fila = blk[prev.fila - 3];
          cc.forEach(x => {
            if (x.campo === 'Correos') { bitacora.push([ahora, usuario, 'Correos', f.linea, 'Correos (importación)', fila[0], x.despues]); fila[0] = x.despues; }
            else { bitacora.push([ahora, usuario, 'Correos', f.linea, 'Clabe STP (importación)', fila[1], x.despues]); fila[1] = x.despues; }
          });
        } else {
          const base = r9.get(f.linea);
          nuevasC.push([base ? base[2] : '', Number(f.linea), f.cliente || (base ? base[1] : ''), f.datos.correos, f.datos.stp]);
          bitacora.push([ahora, usuario, 'Correos', f.linea, 'Alta (importación)', '', f.datos.correos + ' | ' + f.datos.stp]);
        }
      });
      if (blk) { blk.forEach(r => { r[0] = String(r[0] === null || r[0] === undefined ? '' : r[0]); r[1] = String(r[1] === null || r[1] === undefined ? '' : r[1]); }); shC.getRange(3, 5, blk.length, 1).setNumberFormat('@'); shC.getRange(3, 4, blk.length, 2).setValues(filasSeguras_(blk)); }
      if (nuevasC.length) {
        const r = Math.max(shC.getLastRow(), 2) + 1;
        shC.getRange(r, 5, nuevasC.length, 1).setNumberFormat('@');
        shC.getRange(r, 1, nuevasC.length, 5).setValues(filasSeguras_(nuevasC));
      }

      if (bitacora.length) {
        const shB = ss.getSheetByName(SHEETS.CAMBIOS);
        if (shB) shB.getRange(Math.max(shB.getLastRow(), 1) + 1, 1, bitacora.length, 7).setValues(filasSeguras_(bitacora));
      }
      const res = resumenImportacion_(a);
      return { ok: true, guardadas: aplicar.length, nuevas: aplicar.filter(f => f.tipo === 'NUEVA').length, cambiadas: aplicar.filter(f => f.tipo === 'CAMBIA').length, sinCambios: res.sinCambios, omitidas: res.conError };
    });
  });
}

// ─── CATÁLOGO COMPLETO PARA ACTUALIZAR ────────────────────────────────────
/**
 * Todas las líneas que conoce la plataforma (las del Rep9 cargado y las que están en los catálogos de
 * tasas y de correos), con lo que tienen hoy: tasa, cuenta STP y correos. La pantalla las baja en un
 * Excel con la plantilla de importación y fórmulas que buscan cada dato en el Maestro.
 */
function catalogoClientes_() {
  const tasas = leerTasas_(), contactos = leerContactos_(), r9 = rep9Cargado_();
  let ids = {}; try { const r = leerIdsClientes_(); if (r && r.ok && r.ids) ids = r.ids; } catch (e) { logErr_('catalogo ids', e); }
  const m = new Map();
  const toma = (linea, f) => { const x = m.get(linea) || { linea: linea, cliente: '', numCliente: '', moneda: '', saldoTotal: null, enRep9: false, tasa: null, stp: '', correo: '' }; Object.keys(f).forEach(k => { if (f[k] !== '' && f[k] !== null && f[k] !== undefined) x[k] = f[k]; }); m.set(linea, x); };
  tasas.forEach((t, linea) => toma(linea, { cliente: t.nombre, tasa: t.tasa > 0 ? t.tasa : null }));
  contactos.forEach((c, linea) => toma(linea, { cliente: c.cliente, numCliente: c.numCliente, correo: c.correo, stp: c.stp }));
  if (r9) r9.mapa.forEach((x, linea) => toma(linea, { cliente: (m.get(linea) && m.get(linea).cliente) || String(x[REP9.NOMBRE] || '').trim(), numCliente: String(x[REP9.CLIENTE_ID] || '').replace(/\.0+$/, ''), moneda: String(x[REP9.MONEDA] || '').trim().toUpperCase(), saldoTotal: saldosDeRep9_(x).saldoTotal, enRep9: true }));
  const filas = Array.from(m.values()).map(x => Object.assign(x, { id: ids[x.linea] || '' }));
  filas.sort((a, b) => (a.cliente < b.cliente ? -1 : a.cliente > b.cliente ? 1 : (a.linea < b.linea ? -1 : 1)));
  return { ok: true, filas: filas, corteRep9: r9 ? r9.corte.fechaKey : null, total: filas.length };
}

// ─── REEMPLAZAR TODO EL CATÁLOGO ──────────────────────────────────────────
/** Liquida o reactiva las líneas cuyo "Estado de la línea" cambió en el archivo. */
function aplicarEstadosImportacion_(a) {
  let n = 0;
  a.filas.forEach(f => {
    if (f.tipo === 'ERROR' || !f.cambioEstado) return;
    const r = f.cambioEstado === 'LIQUIDADA' ? liquidarLinea_(f.linea, 'Depuración del catálogo (importación desde Excel)') : reactivarLinea_(f.linea, 'Depuración del catálogo (importación desde Excel)');
    if (r.ok) n++;
  });
  return n;
}

/** Copia de Tasas y Correos antes de reemplazarlas, en una hoja nueva con fecha y hora. */
function respaldarCatalogo_() {
  const ss = spreadsheet_(), nombre = 'Respaldo_Catalogo_' + ahoraMX_().replace(/[-: ]/g, '').slice(0, 12);
  const sh = ss.insertSheet(nombre);
  const t = ss.getSheetByName(SHEETS.TASAS), c = ss.getSheetByName(SHEETS.CORREOS);
  const vt = t && t.getLastRow() >= 1 ? t.getRange(1, 1, t.getLastRow(), 3).getValues() : [];
  const vc = c && c.getLastRow() >= 1 ? c.getRange(1, 1, c.getLastRow(), 5).getValues() : [];
  const filas = [['Hoja', 'A', 'B', 'C', 'D', 'E']].concat(vt.map(r => ['Tasas'].concat(r, ['', ''])), vc.map(r => ['Correos'].concat(r)));
  sh.getRange(1, 1, filas.length, 6).setValues(filasSeguras_(filas));
  return nombre;
}

/**
 * El archivo pasa a ser el catálogo completo: Tasas y Correos se reescriben con lo que trae
 * (una fila por línea, sin repetidas) y las líneas que no vienen se quitan. Si alguna fila trae
 * error no se cambia nada, para no borrar líneas por accidente. Antes se guarda un respaldo.
 */
function reemplazarCatalogo_(a) {
  const conError = a.filas.filter(f => f.tipo === 'ERROR');
  if (conError.length) return { ok: false, error: 'Para reemplazar todo, el archivo no debe tener errores. Corrige ' + (conError.length === 1 ? 'la fila con error' : 'las ' + conError.length + ' filas con error') + ' y vuelve a subirlo.' };
  const ss = spreadsheet_(), usuario = usuarioActual_().email, ahora = new Date();
  const respaldo = respaldarCatalogo_();
  const contactos = leerContactos_();
  let r9 = new Map(); try { const x = rep9Cargado_(); if (x) r9 = x.mapa; } catch (e) {}
  const filas = a.filas.slice().sort((p, q) => Number(p.linea) - Number(q.linea));
  const ft = [], fc = [];
  filas.forEach(f => {
    const prev = contactos.get(f.linea), base9 = r9.get(f.linea);
    const nombre = f.cliente || (prev && prev.cliente) || (base9 ? String(base9[REP9.NOMBRE] || '') : '');
    const num = f.numCliente || (prev ? String(prev.numCliente === null || prev.numCliente === undefined ? '' : prev.numCliente) : '') || (base9 ? String(base9[REP9.CLIENTE_ID] || '').replace(/\.0+$/, '') : '');
    if (f.datos.tasa) ft.push([Number(f.linea), nombre, f.datos.tasa]);
    fc.push([num ? (Number(num) || num) : '', Number(f.linea), nombre, f.datos.correos || '', f.datos.stp || '']);
  });
  const escribir = (sh, n, datos, colTexto) => {
    const last = sh.getLastRow();
    if (last >= 3) sh.getRange(3, 1, last - 2, n).clearContent();
    if (!datos.length) return;
    if (colTexto) sh.getRange(3, colTexto, datos.length, 1).setNumberFormat('@');
    sh.getRange(3, 1, datos.length, n).setValues(filasSeguras_(datos));
  };
  escribir(ss.getSheetByName(SHEETS.TASAS), 3, ft);
  escribir(ss.getSheetByName(SHEETS.CORREOS), 5, fc, 5);
  const estados = aplicarEstadosImportacion_(a);
  const res = resumenImportacion_(a);
  const shB = ss.getSheetByName(SHEETS.CAMBIOS);
  if (shB) shB.getRange(Math.max(shB.getLastRow(), 1) + 1, 1, 1, 7).setValues(filasSeguras_([[ahora, usuario, 'Tasas y Correos', '(todas)', 'Reemplazo completo del catálogo',
    'Respaldo: ' + respaldo, filas.length + ' líneas; ' + res.nuevas + ' nuevas, ' + res.cambian + ' cambian, ' + a.eliminadas.length + ' quitadas, ' + a.repetidas + ' repetidas eliminadas']]));
  return { ok: true, modo: 'reemplazar', guardadas: filas.length, nuevas: res.nuevas, cambiadas: res.cambian, eliminadas: a.eliminadas.length, repetidas: a.repetidas, estados: estados, respaldo: respaldo, omitidas: 0 };
}
