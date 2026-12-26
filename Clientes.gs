/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — Clientes.gs
 *  Cartera de clientes: catálogo de líneas para los envíos, alta de líneas
 *  nuevas y liquidación de líneas (con motivo y registro).
 * ═══════════════════════════════════════════════════════════════════════════
 *  Hoja Gestion_Lineas (solo se agregan filas; la última de cada línea manda):
 *    A Fecha | B Usuario | C Línea | D Movimiento (ALTA, LIQUIDADA, REACTIVADA, FONDEO, COBRANZA, NOMBRE, ID) |
 *    E Motivo | F ID del cliente | G Línea relacionada | H Nota
 *  Una línea LIQUIDADA ya no recibe avisos aunque siga en el Rep1 o el Rep9.
 */

const GESTION_HEADERS = ['Fecha', 'Usuario', 'Línea', 'Movimiento', 'Motivo', 'ID del cliente', 'Línea relacionada', 'Nota'];

function asegurarHojaGestion_() {
  const ss = spreadsheet_();
  let sh = ss.getSheetByName(SHEETS.GESTION);
  if (!sh) {
    sh = ss.insertSheet(SHEETS.GESTION);
    sh.getRange(1, 1).setValue('GESTIÓN DE LÍNEAS (altas y liquidaciones)');
    sh.getRange(2, 1, 1, GESTION_HEADERS.length).setValues([GESTION_HEADERS]);
    try { formatoEncabezado_(sh, 2, GESTION_HEADERS.length); } catch (e) {}
  }
  return sh;
}

/** Movimientos de gestión, en orden. */
function leerGestion_() {
  const sh = spreadsheet_().getSheetByName(SHEETS.GESTION);
  if (!sh || sh.getLastRow() < 3) return [];
  return sh.getRange(3, 1, sh.getLastRow() - 2, GESTION_HEADERS.length).getValues().map(r => ({
    fecha: r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd HH:mm') : String(r[0] || ''),
    usuario: String(r[1] || ''), linea: normLinea_(r[2]), mov: String(r[3] || '').trim().toUpperCase(),
    motivo: String(r[4] || ''), id: String(r[5] === null || r[5] === undefined ? '' : r[5]).trim().replace(/\.0+$/, ''),
    relacionada: normLinea_(r[6]), nota: String(r[7] || '')
  })).filter(g => g.linea);
}

/** Agrega movimientos a Gestion_Lineas en un solo bloque. movs = [{ linea, mov, motivo, id, relacionada, nota }]. */
function agregarGestion_(movs) {
  if (!movs.length) return;
  const sh = asegurarHojaGestion_(), ahora = new Date(), usuario = usuarioActual_().email, num = l => (l ? (Number(l) || l) : '');
  const r = Math.max(sh.getLastRow(), 2) + 1;
  sh.getRange(r, 6, movs.length, 1).setNumberFormat('@');   // el ID se guarda tal cual, con sus ceros
  sh.getRange(r, 1, movs.length, GESTION_HEADERS.length).setValues(filasSeguras_(movs.map(m => [ahora, usuario, num(m.linea), m.mov, m.motivo || '', m.id || '', num(m.relacionada), m.nota || ''])));
}

/** Estado vigente por línea: { liquidada, fecha, usuario, motivo, id, idManual, relacionada, movimientos[] }. */
function estadoLineas_() {
  const m = new Map();
  leerGestion_().forEach(g => {
    const x = m.get(g.linea) || { liquidada: false, id: '', movimientos: [] };
    x.movimientos.push(g);
    if (g.mov === 'ID') x.idManual = g.id;   // corregido en la ficha (vacío: vuelve a usarse el del archivo)
    else if (g.id) x.id = g.id;
    if (g.mov === 'LIQUIDADA') Object.assign(x, { liquidada: true, fecha: g.fecha, usuario: g.usuario, motivo: g.motivo, relacionada: g.relacionada });
    else if (g.mov === 'REACTIVADA') Object.assign(x, { liquidada: false, fecha: g.fecha, usuario: g.usuario, motivo: g.motivo });
    else if (g.mov === 'ALTA' && g.relacionada) x.anterior = g.relacionada;
    else if (g.mov === 'FONDEO' || g.mov === 'COBRANZA') Object.assign(x, { tipoManual: g.mov, tipoFecha: g.fecha, tipoMotivo: g.motivo, tipoUsuario: g.usuario });
    m.set(g.linea, x);
  });
  return m;
}

// ─── Líneas de fondeo ─────────────────────────────────────────────────────
// Una línea es de fondeo si su ID empieza con un prefijo de FONDEO_PREFIJOS_ID (por omisión "C-")
// o si se marcó a mano. Una marca manual "Cobranza" gana sobre el ID.

function prefijosFondeo_() { return cfgStr_('FONDEO_PREFIJOS_ID', '').split(/[,;]/).map(x => x.trim().toUpperCase()).filter(Boolean); }

/** Map línea → { fondeo, por: 'ID' | 'MANUAL', id }, para todas las líneas que conoce la plataforma (aunque FONDEO_ACTIVO esté apagado). */
function tipoLineas_(est, ids) {
  est = est || estadoLineas_();
  if (!ids) { ids = {}; try { const r = leerIdsClientes_(); if (r && r.ok && r.ids) ids = r.ids; } catch (e) {} }
  const pref = prefijosFondeo_(), m = new Map();
  const lineas = new Set(Object.keys(ids));
  est.forEach((x, l) => lineas.add(l));
  lineas.forEach(l => {
    const e = est.get(l), id = String(ids[l] || (e && e.id) || '').trim();
    const porId = !!id && pref.some(p => id.toUpperCase().indexOf(p) === 0);
    const manual = e && e.tipoManual;
    const fondeo = manual ? manual === 'FONDEO' : porId;
    if (fondeo || manual) m.set(l, { fondeo: fondeo, por: manual ? 'MANUAL' : 'ID', id: id, porId: porId, motivo: e && e.tipoMotivo || '' });
  });
  return m;
}

function fondeoActivo_() { return cfgBool_('FONDEO_ACTIVO', false); }

/** Líneas de fondeo (Set) que el motor no avisa. Vacío si FONDEO_ACTIVO está apagado. */
function lineasFondeo_() {
  const s = new Set();
  if (!fondeoActivo_()) return s;
  try { tipoLineas_().forEach((x, l) => { if (x.fondeo) s.add(l); }); } catch (e) { logErr_('lineas fondeo', e); }
  return s;
}

const MOTIVO_TIPO = { FONDEO: 'Línea de fondeo: no se avisa', COBRANZA: 'Línea de cobranza: sí se avisa' };

/** Marca a mano una línea como Fondeo o Cobranza (queda en Gestion_Lineas). */
function marcarTipoLinea_(lineaIn, tipo, motivo) {
  const l = normLinea_(lineaIn), t = String(tipo || '').toUpperCase();
  if (!l) return { ok: false, error: 'Indica la línea.' };
  if (t !== 'FONDEO' && t !== 'COBRANZA') return { ok: false, error: 'El tipo debe ser Fondeo o Cobranza.' };
  agregarGestion_([{ linea: l, mov: t, motivo: String(motivo || MOTIVO_TIPO[t]) }]);
  registrarCambio_('Gestión', l, 'Tipo de línea', '', t === 'FONDEO' ? 'Fondeo' : 'Cobranza');
  return { ok: true, linea: l, tipo: t };
}

/** Líneas liquidadas (Set), para que el motor no las avise. */
function lineasLiquidadas_() {
  const s = new Set();
  try { estadoLineas_().forEach((x, l) => { if (x.liquidada) s.add(l); }); } catch (e) { logErr_('lineas liquidadas', e); }
  return s;
}

const nombreClave_ = s => normEnc_(s).replace(/[.,]/g, ' ').replace(/\b(s ?a|de|c ?v|s de r ?l|sapi|sofom|enr)\b/g, ' ').replace(/\s+/g, ' ').trim();

/**
 * Cartera de clientes para los envíos: todas las líneas que conoce la plataforma (catálogos y Rep9),
 * con sus datos (tasa, STP, correos), si están completas y si están activas o liquidadas.
 */
function armarCarteraClientes_() {
  const base = catalogoClientes_();
  const est = estadoLineas_();
  let ids = {}; try { const r = leerIdsClientes_(); if (r && r.ok && r.ids) ids = r.ids; } catch (e) {}
  const tipos = tipoLineas_(est, ids), activoF = fondeoActivo_();
  const filas = base.filas.map(x => {
    const e = est.get(x.linea) || null;
    const correos = parsearDestinatarios_(x.correo);
    const faltan = [];
    if (!(x.tasa > 0)) faltan.push('tasa');
    if (!/^\d{18}$/.test(String(x.stp || ''))) faltan.push('cuenta STP');
    if (!correos.length) faltan.push('correo');
    const out = {
      linea: x.linea, cliente: x.cliente, numCliente: String(x.numCliente || ''), id: ids[x.linea] || (e && e.id) || '',
      moneda: x.moneda, enRep9: x.enRep9, saldoTotal: x.saldoTotal,
      tasa: x.tasa, stp: x.stp, correo: x.correo, faltan: faltan,
      estado: e && e.liquidada ? 'LIQUIDADA' : 'ACTIVA',
      liquidacion: e && e.liquidada ? { fecha: e.fecha, usuario: e.usuario, motivo: e.motivo, relacionada: e.relacionada || '' } : null,
      anterior: e && e.anterior ? e.anterior : '',
      tipo: tipos.get(x.linea) && tipos.get(x.linea).fondeo ? 'FONDEO' : 'COBRANZA', tipoPor: tipos.get(x.linea) ? tipos.get(x.linea).por : ''
    };
    if (activoF && out.tipo === 'FONDEO') out.faltan = out.faltan.filter(k => k === 'tasa');   // sin avisos: no necesita correo ni STP
    return out;
  });
  const activas = filas.filter(f => f.estado === 'ACTIVA' && !(activoF && f.tipo === 'FONDEO'));
  return {
    ok: true, filas: filas, corteRep9: base.corteRep9,
    fondeoActivo: activoF, prefijosFondeo: prefijosFondeo_(),
    resumen: { total: filas.length, activas: activas.length, liquidadas: filas.filter(f => f.estado === 'LIQUIDADA').length, fondeo: filas.filter(f => f.estado === 'ACTIVA' && f.tipo === 'FONDEO').length, completas: activas.filter(f => !f.faltan.length).length, incompletas: activas.filter(f => f.faltan.length).length }
  };
}

/**
 * Para el alta: líneas que ya teníamos del mismo cliente (por nombre, núm. de cliente o ID),
 * con su tasa, cuenta STP y correos, para proponerlos en la línea nueva.
 */
function sugerirDatosCliente_(texto) {
  const q = String(texto || '').trim();
  if (q.length < 2) return { ok: true, sugerencias: [] };
  const c = armarCarteraClientes_();
  const qn = nombreClave_(q), qd = q.replace(/\D/g, '');
  const sug = c.filas.filter(f => {
    if (qd && qd === q.replace(/\s/g, '') && (f.linea === qd || f.numCliente.replace(/\.0+$/, '') === qd || f.id === qd)) return true;
    const n = nombreClave_(f.cliente);
    return qn.length >= 3 && n && (n.indexOf(qn) >= 0 || qn.indexOf(n) >= 0);
  });
  sug.sort((a, b) => (a.estado === b.estado ? 0 : a.estado === 'ACTIVA' ? -1 : 1) || (a.linea < b.linea ? 1 : -1));
  return { ok: true, sugerencias: sug.slice(0, 12) };
}

/** Marca una línea como liquidada (con motivo). Deja de recibir avisos. */
function liquidarLinea_(lineaIn, motivo, relacionada) {
  const l = normLinea_(lineaIn), mot = String(motivo || '').trim();
  if (!l) return { ok: false, error: 'Indica la línea.' };
  if (mot.length < 4) return { ok: false, campo: 'motivo', error: 'Escribe el motivo de la liquidación (por ejemplo: "Liquidó y abrió la línea 101500").' };
  const est = estadoLineas_().get(l);
  if (est && est.liquidada) return { ok: false, error: 'La línea ' + l + ' ya está liquidada desde el ' + est.fecha + '.' };
  const rel = normLinea_(relacionada);
  agregarGestion_([{ linea: l, mov: 'LIQUIDADA', motivo: mot, relacionada: rel }]);
  registrarCambio_('Gestión', l, 'Liquidada', 'Activa', mot);
  return { ok: true, linea: l };
}

/** Vuelve a activar una línea liquidada por error. */
function reactivarLinea_(lineaIn, motivo) {
  const l = normLinea_(lineaIn), mot = String(motivo || '').trim();
  const est = estadoLineas_().get(l);
  if (!est || !est.liquidada) return { ok: false, error: 'La línea ' + l + ' no está liquidada.' };
  if (mot.length < 4) return { ok: false, campo: 'motivo', error: 'Escribe por qué se reactiva.' };
  agregarGestion_([{ linea: l, mov: 'REACTIVADA', motivo: mot }]);
  registrarCambio_('Gestión', l, 'Reactivada', 'Liquidada', mot);
  return { ok: true, linea: l };
}

/**
 * Liquida, reactiva o cambia el tipo de varias líneas a la vez, con el mismo motivo.
 * Las que ya estaban así se omiten y se dice por qué. accion = LIQUIDAR | REACTIVAR | FONDEO | COBRANZA.
 */
function accionLineas_(lineasIn, accion, motivo) {
  const ac = String(accion || '').toUpperCase(), mot = String(motivo || '').trim();
  const MOV = { LIQUIDAR: 'LIQUIDADA', REACTIVAR: 'REACTIVADA', FONDEO: 'FONDEO', COBRANZA: 'COBRANZA' };
  if (!MOV[ac]) return { ok: false, error: 'Acción no válida.' };
  const lineas = Array.from(new Set((Array.isArray(lineasIn) ? lineasIn : []).map(normLinea_).filter(Boolean)));
  if (!lineas.length) return { ok: false, error: 'Elige al menos una línea.' };
  if ((ac === 'LIQUIDAR' || ac === 'REACTIVAR') && mot.length < 4) return { ok: false, campo: 'motivo', error: ac === 'LIQUIDAR' ? 'Escribe el motivo de la liquidación.' : 'Escribe por qué se reactivan.' };
  const est = estadoLineas_(), tipos = tipoLineas_(est), movs = [], cambios = [], omitidas = [];
  lineas.forEach(l => {
    const liq = !!(est.get(l) && est.get(l).liquidada), t = tipos.get(l), fondeo = !!(t && t.fondeo);
    const no = ac === 'LIQUIDAR' && liq ? 'Ya estaba liquidada.' : ac === 'REACTIVAR' && !liq ? 'No estaba liquidada.' : ac === 'FONDEO' && fondeo ? 'Ya era de fondeo.' : ac === 'COBRANZA' && !fondeo ? 'Ya era de cobranza.' : '';
    if (no) { omitidas.push({ linea: l, motivo: no }); return; }
    movs.push({ linea: l, mov: MOV[ac], motivo: mot || MOTIVO_TIPO[ac] });
    cambios.push(ac === 'LIQUIDAR' ? ['Gestión', l, 'Liquidada', 'Activa', mot] : ac === 'REACTIVAR' ? ['Gestión', l, 'Reactivada', 'Liquidada', mot] : ['Gestión', l, 'Tipo de línea', fondeo ? 'Fondeo' : 'Cobranza', ac === 'FONDEO' ? 'Fondeo' : 'Cobranza']);
  });
  agregarGestion_(movs);
  registrarCambios_(cambios);
  return { ok: true, hechas: movs.length, omitidas: omitidas };
}

/**
 * Cambia el nombre o el ID de un cliente desde su ficha. d = { cliente, id }; lo que no venga no se toca.
 * El nombre se guarda en el catálogo (Correos y Tasas), que es de donde lo toman los avisos. El ID se guarda en
 * Gestion_Lineas y manda sobre el del archivo de IDs, que no se modifica. Un ID vacío vuelve a usar el del archivo.
 */
function guardarIdentidad_(lineaIn, d) {
  d = d || {};
  const l = normLinea_(lineaIn);
  if (!l || !/^\d+$/.test(l)) return { ok: false, error: 'Indica la línea.' };
  const limpio = t => String(t === null || t === undefined ? '' : t).replace(/\s+/g, ' ').trim();
  const nombre = limpio(d.cliente), id = limpio(d.id), movs = [], cambios = [];
  const ss = spreadsheet_(), contacto = leerContactos_().get(l) || null, tasa = leerTasas_().get(l) || null;
  const r9 = rep9Cargado_(), x9 = r9 ? r9.mapa.get(l) || null : null;
  const antes = identidadLinea_(l, contacto, tasa, x9), nombreAntes = antes.nombreCatalogo || antes.nombreRep9;

  const cambiaNombre = d.cliente !== undefined && d.cliente !== null && nombre !== nombreAntes;
  if (cambiaNombre && nombre.length < 3) return { ok: false, campo: 'cliente', error: 'Escribe el nombre del cliente (mínimo 3 letras).' };
  if (cambiaNombre && nombre.length > 200) return { ok: false, campo: 'cliente', error: 'El nombre es demasiado largo (máximo 200 letras).' };
  const pideId = d.id !== undefined && d.id !== null;
  if (pideId && id.length > 40) return { ok: false, campo: 'id', error: 'El ID es demasiado largo (máximo 40 caracteres).' };

  if (cambiaNombre) {
    const shC = ss.getSheetByName(SHEETS.CORREOS);
    if (contacto) shC.getRange(contacto.fila, 3, 1, 1).setValues(filasSeguras_([[nombre]]));
    else {   // la línea solo venía en los reportes: se agrega al catálogo, sin correo ni cuenta todavía
      const num = x9 ? String(x9[REP9.CLIENTE_ID] || '').replace(/\.0+$/, '') : '';
      shC.getRange(Math.max(shC.getLastRow(), 2) + 1, 1, 1, 5).setValues(filasSeguras_([[num ? (Number(num) || num) : '', Number(l), nombre, '', '']]));
    }
    if (tasa) ss.getSheetByName(SHEETS.TASAS).getRange(tasa.fila, 2, 1, 1).setValues(filasSeguras_([[nombre]]));
    movs.push({ linea: l, mov: 'NOMBRE', motivo: 'Antes: ' + (nombreAntes || 'sin nombre'), nota: nombre });
    cambios.push(['Correos', l, 'Nombre del cliente', nombreAntes, nombre]);
  }
  if (pideId && id !== antes.id) {
    const sinPropio = antes.idArchivo || antes.idAlta;              // el que se usaría sin corrección a mano
    const guardar = id === sinPropio ? '' : id;                     // si es el mismo del archivo, no hace falta corregirlo
    if (!id && !antes.idManual) return { ok: false, campo: 'id', error: 'Escribe el ID correcto en lugar de borrarlo.' };
    movs.push({ linea: l, mov: 'ID', motivo: 'Antes: ' + (antes.id || 'sin ID') + (guardar ? '' : sinPropio ? '. Se vuelve a usar ' + sinPropio : ''), id: guardar });
    cambios.push(['Gestión', l, 'ID del cliente', antes.id, guardar || sinPropio]);
  }
  if (!movs.length) return { ok: true, sinCambios: true, linea: l, cliente: nombreAntes, id: antes.id };
  const eraFondeo = !!(tipoLineas_().get(l) || {}).fondeo;
  agregarGestion_(movs);
  registrarCambios_(cambios);
  const esFondeo = !!(tipoLineas_().get(l) || {}).fondeo;
  return { ok: true, linea: l, cliente: cambiaNombre ? nombre : nombreAntes, id: identidadLinea_(l, contacto, tasa, x9).id, cambioTipo: eraFondeo !== esFondeo ? (esFondeo ? 'FONDEO' : 'COBRANZA') : '' };
}

/**
 * Alta de una línea nueva: tasa, cuenta STP y correos en los catálogos, más el registro en Gestion_Lineas.
 * d = { linea, cliente, numCliente, id, tasa, stp, correos, anterior, liquidarAnterior, motivoAnterior }
 */
function altaLinea_(d) {
  d = d || {};
  const l = normLinea_(d.linea), errores = [];
  if (!l || !/^\d+$/.test(l)) errores.push({ campo: 'linea', error: 'El número de línea debe ser numérico.' });
  const nombre = String(d.cliente || '').trim();
  if (nombre.length < 3) errores.push({ campo: 'cliente', error: 'Escribe el nombre del cliente.' });
  const t = tasaImportacion_(d.tasa), s = stpImportacion_(d.stp), c = correosImportacion_(d.correos);
  if (t.vacio) errores.push({ campo: 'tasa', error: 'Falta la tasa.' }); else if (t.error) errores.push({ campo: 'tasa', error: t.error });
  if (s.vacio) errores.push({ campo: 'stp', error: 'Falta la cuenta STP.' }); else if (s.error) errores.push({ campo: 'stp', error: s.error });
  if (c.vacio) errores.push({ campo: 'correos', error: 'Falta al menos un correo.' }); else if (c.error) errores.push({ campo: 'correos', error: c.error });
  const tasas = leerTasas_(), contactos = leerContactos_();
  if (l && (tasas.has(l) || contactos.has(l))) errores.push({ campo: 'linea', error: 'La línea ' + l + ' ya está en la cartera. Ábrela para editar sus datos.' });
  const ant = normLinea_(d.anterior);
  if (ant && ant === l) errores.push({ campo: 'anterior', error: 'La línea anterior no puede ser la misma que la nueva.' });
  if (d.liquidarAnterior && ant && String(d.motivoAnterior || '').trim().length < 4) errores.push({ campo: 'motivoAnterior', error: 'Escribe el motivo para liquidar la línea anterior.' });
  if (errores.length) return { ok: false, errores: errores, campo: errores[0].campo, error: errores[0].error };

  const ss = spreadsheet_(), usuario = usuarioActual_().email, ahora = new Date();
  const numCli = String(d.numCliente || '').trim(), id = String(d.id || '').trim();
  const shT = ss.getSheetByName(SHEETS.TASAS);
  shT.getRange(Math.max(shT.getLastRow(), 2) + 1, 1, 1, 3).setValues(filasSeguras_([[Number(l), nombre, t.valor]]));
  const shC = ss.getSheetByName(SHEETS.CORREOS), rc = Math.max(shC.getLastRow(), 2) + 1;
  shC.getRange(rc, 5).setNumberFormat('@');
  shC.getRange(rc, 1, 1, 5).setValues(filasSeguras_([[numCli ? (Number(numCli) || numCli) : '', Number(l), nombre, c.valor, s.valor]]));
  const sh = asegurarHojaGestion_();
  sh.getRange(Math.max(sh.getLastRow(), 2) + 1, 1, 1, GESTION_HEADERS.length).setValues(filasSeguras_([[ahora, usuario, Number(l), 'ALTA', String(d.motivo || 'Alta de línea nueva'), id, ant ? (Number(ant) || ant) : '', '']]));
  const cambios = ss.getSheetByName(SHEETS.CAMBIOS);
  if (cambios) cambios.getRange(Math.max(cambios.getLastRow(), 1) + 1, 1, 1, 7).setValues(filasSeguras_([[ahora, usuario, 'Gestión', l, 'Alta de línea', ant ? 'Antes línea ' + ant : '', t.valor + ' | ' + s.valor + ' | ' + c.valor]]));
  let liquidada = null;
  if (d.liquidarAnterior && ant) {
    const r = liquidarLinea_(ant, d.motivoAnterior, l);
    liquidada = r.ok ? ant : null;
  }
  return { ok: true, linea: l, liquidada: liquidada };
}

/**
 * Catálogo completo para revisar y depurar: una fila por línea con lo que usa la plataforma
 * (la primera fila de cada hoja, como en los avisos), su estado y avisos de lo que hay que revisar:
 * líneas repetidas en Tasas o Correos (con los valores de cada repetición), datos faltantes y
 * clientes con varias líneas activas.
 */
function armarCatalogoDepuracion_() {
  const ss = spreadsheet_();
  const crudo = (nombre, n) => { const sh = ss.getSheetByName(nombre); return sh && sh.getLastRow() >= 3 ? sh.getRange(3, 1, sh.getLastRow() - 2, n).getValues() : []; };
  const repT = new Map(), repC = new Map();
  crudo(SHEETS.TASAS, 3).forEach((r, i) => { const l = normLinea_(r[0]); if (!l) return; (repT.get(l) || repT.set(l, []).get(l)).push({ fila: i + 3, tasa: num_(r[2]) }); });
  crudo(SHEETS.CORREOS, 5).forEach((r, i) => { const l = normLinea_(r[1]); if (!l) return; (repC.get(l) || repC.set(l, []).get(l)).push({ fila: i + 3, correo: String(r[3] || '').trim(), stp: String(r[4] || '').trim() }); });
  const c = armarCarteraClientes_();
  const porNombre = new Map();
  c.filas.forEach(f => { if (f.estado !== 'ACTIVA') return; const k = nombreClave_(f.cliente); if (!k) return; porNombre.set(k, (porNombre.get(k) || 0) + 1); });
  const filas = c.filas.map(f => {
    const t = repT.get(f.linea) || [], k = repC.get(f.linea) || [], obs = [];
    if (t.length > 1) obs.push('Repetida ' + t.length + ' veces en Tasas (filas ' + t.map(x => x.fila).join(', ') + (new Set(t.map(x => x.tasa)).size > 1 ? '; con tasas distintas: ' + t.map(x => Math.round(x.tasa * 10000) / 100 + '%').join(' / ') : '') + ')');
    if (k.length > 1) obs.push('Repetida ' + k.length + ' veces en Correos (filas ' + k.map(x => x.fila).join(', ') + (new Set(k.map(x => x.stp + '|' + x.correo)).size > 1 ? '; con datos distintos' : '') + ')');
    if (f.estado === 'ACTIVA' && f.faltan.length) obs.push('Falta ' + f.faltan.join(', '));
    if (f.estado === 'ACTIVA' && !f.enRep9 && c.corteRep9) obs.push('No viene en el Rep9 cargado (¿ya se liquidó?)');
    const mismas = f.estado === 'ACTIVA' ? (porNombre.get(nombreClave_(f.cliente)) || 0) : 0;
    return Object.assign({}, f, { repetidaTasas: t.length, repetidaCorreos: k.length, lineasActivasCliente: mismas, observaciones: obs.join(' · ') });
  });
  return { ok: true, filas: filas, resumen: c.resumen, corteRep9: c.corteRep9,
    repetidas: filas.filter(f => f.repetidaTasas > 1 || f.repetidaCorreos > 1).length };
}
