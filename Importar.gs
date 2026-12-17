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
  correo: ['correo o correos', 'correos', 'correo', 'correo electronico', 'correos electronicos', 'email', 'e-mail']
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
function analizarImportacion_(rows) {
  if (!Array.isArray(rows) || rows.length < 2) return { ok: false, error: 'El archivo no tiene datos.' };
  if (rows.length > IMPORTAR_MAX_FILAS + 12) return { ok: false, error: 'El archivo tiene más de ' + IMPORTAR_MAX_FILAS + ' filas. Divídelo en partes.' };
  const det = detectarColumnasImportacion_(rows);
  if (!det) return { ok: false, error: 'No encontré las columnas. La primera fila debe decir: No. de línea, Nombre del cliente, Tasa, Clabe STP y Correo o correos (al menos la línea y una de las otras).' };
  const col = det.col, ignoradas = [];
  if (col.tasa !== undefined && !puede_('tasas')) { delete col.tasa; ignoradas.push('Tasa (solo Gerencia y Administración pueden cambiar tasas)'); }
  if ((col.stp !== undefined || col.correo !== undefined) && !puede_('catalogo')) { delete col.stp; delete col.correo; ignoradas.push('Clabe STP y correos (no tienes permiso para cambiarlos)'); }
  if (col.tasa === undefined && col.stp === undefined && col.correo === undefined) return { ok: false, error: 'Con tu rol no puedes importar ninguna de las columnas de este archivo.' };

  const tasas = leerTasas_(), contactos = leerContactos_();
  const vistas = new Map(), filas = []; let sinDatos = 0;
  for (let i = det.fila + 1; i < rows.length; i++) {
    const r = rows[i] || [];
    if (r.every(c => String(c === null || c === undefined ? '' : c).trim() === '')) continue;
    const n = i + 1;                                   // número de fila tal como se ve en Excel
    const linea = normLinea_(r[col.linea]);
    const f = { n: n, linea: linea, cliente: col.cliente !== undefined ? String(r[col.cliente] || '').trim() : '', cambios: [], errores: [], tipo: 'SIN_CAMBIOS', datos: {} };
    filas.push(f);
    if (!linea || !/^\d+$/.test(linea)) { f.errores.push('Falta el número de línea o no es válido.'); f.tipo = 'ERROR'; continue; }
    if (vistas.has(linea)) { f.errores.push('La línea ya aparece en la fila ' + vistas.get(linea) + ' del archivo.'); f.tipo = 'ERROR'; continue; }
    vistas.set(linea, n);
    const t = col.tasa !== undefined ? tasaImportacion_(r[col.tasa]) : { vacio: true };
    const s = col.stp !== undefined ? stpImportacion_(r[col.stp]) : { vacio: true };
    const c = col.correo !== undefined ? correosImportacion_(r[col.correo]) : { vacio: true };
    [t, s, c].forEach(x => { if (x.error) f.errores.push(x.error); });
    if (f.errores.length) { f.tipo = 'ERROR'; continue; }
    const tp = tasas.get(linea), cp = contactos.get(linea);
    let nueva = false;
    if (!t.vacio) {
      if (!tp) { f.cambios.push({ campo: 'Tasa', antes: '', despues: t.valor }); nueva = true; }
      else if (Math.abs(tp.tasa - t.valor) > 1e-9) f.cambios.push({ campo: 'Tasa', antes: tp.tasa, despues: t.valor });
      f.datos.tasa = t.valor;
    }
    if (!s.vacio || !c.vacio) {
      if (!cp && (s.vacio || c.vacio)) { f.errores.push('Para dar de alta la línea hacen falta el correo y la cuenta STP.'); f.tipo = 'ERROR'; continue; }
      if (!s.vacio) { if (!cp || cp.stp !== s.valor) f.cambios.push({ campo: 'Clabe STP', antes: cp ? cp.stp : '', despues: s.valor }); f.datos.stp = s.valor; }
      if (!c.vacio) { if (!cp || claveCorreos_(cp.correo) !== claveCorreos_(c.valor)) f.cambios.push({ campo: 'Correos', antes: cp ? cp.correo : '', despues: c.valor }); f.datos.correos = c.valor; }
      if (!cp) nueva = true;
    }
    if (t.vacio && s.vacio && c.vacio) { f.tipo = 'SIN_CAMBIOS'; f.sinDatos = true; sinDatos++; continue; }   // la línea viene sin ningún dato (por ejemplo, no estaba en el Maestro): no se toca
    f.tipo = !f.cambios.length ? 'SIN_CAMBIOS' : nueva ? 'NUEVA' : 'CAMBIA';
  }
  if (!filas.length) return { ok: false, error: 'El archivo no tiene filas con datos debajo de los encabezados.' };
  if (sinDatos) ignoradas.push(sinDatos + (sinDatos === 1 ? ' línea viene' : ' líneas vienen') + ' sin tasa, cuenta STP ni correo, así que no se cambia');
  return { ok: true, columnas: Object.keys(col), ignoradas: ignoradas, filas: filas };
}

function resumenImportacion_(a) {
  const cuenta = t => a.filas.filter(f => f.tipo === t).length;
  return { filas: a.filas.length, nuevas: cuenta('NUEVA'), cambian: cuenta('CAMBIA'), sinCambios: cuenta('SIN_CAMBIOS'), conError: cuenta('ERROR') };
}

function validarImportacion(rows) {
  return envolver_(() => {
    if (!puede_('tasas') && !puede_('catalogo')) throw new Error('Tu rol no puede importar tasas, cuentas ni correos.');
    const a = analizarImportacion_(rows);
    if (!a.ok) return a;
    const MAX = 300;
    return {
      ok: true, resumen: resumenImportacion_(a), columnas: a.columnas, ignoradas: a.ignoradas,
      cambios: a.filas.filter(f => f.cambios.length).slice(0, MAX).map(f => ({ n: f.n, linea: f.linea, cliente: f.cliente, tipo: f.tipo, cambios: f.cambios })),
      errores: a.filas.filter(f => f.tipo === 'ERROR').slice(0, MAX).map(f => ({ n: f.n, linea: f.linea, cliente: f.cliente, errores: f.errores })),
      hayMasCambios: a.filas.filter(f => f.cambios.length).length > MAX, hayMasErrores: a.filas.filter(f => f.tipo === 'ERROR').length > MAX
    };
  });
}

/** Guarda las filas correctas. Las que traen error se omiten. Todo queda en la hoja Cambios. */
function aplicarImportacion(rows) {
  return envolver_(() => {
    if (!puede_('tasas') && !puede_('catalogo')) throw new Error('Tu rol no puede importar tasas, cuentas ni correos.');
    return conCandado_(() => {
      const a = analizarImportacion_(rows);
      if (!a.ok) return a;
      const aplicar = a.filas.filter(f => f.tipo !== 'ERROR' && f.cambios.length);
      if (!aplicar.length) return { ok: false, error: 'No hay nada que guardar: todo está igual o trae errores.' };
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
        const cc = f.cambios.filter(x => x.campo !== 'Tasa'); if (!cc.length) return;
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
  if (r9) r9.mapa.forEach((x, linea) => toma(linea, { cliente: String(x[REP9.NOMBRE] || '').trim(), numCliente: String(x[REP9.CLIENTE_ID] || '').replace(/\.0+$/, ''), moneda: String(x[REP9.MONEDA] || '').trim().toUpperCase(), saldoTotal: saldosDeRep9_(x).saldoTotal, enRep9: true }));
  const filas = Array.from(m.values()).map(x => Object.assign(x, { id: ids[x.linea] || '' }));
  filas.sort((a, b) => (a.cliente < b.cliente ? -1 : a.cliente > b.cliente ? 1 : (a.linea < b.linea ? -1 : 1)));
  return { ok: true, filas: filas, corteRep9: r9 ? r9.corte.fechaKey : null, total: filas.length };
}
