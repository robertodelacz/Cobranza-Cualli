/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — Directorio.gs
 *  Teléfonos de los clientes y directorio único para llamar o escribir.
 * ═══════════════════════════════════════════════════════════════════════════
 *
 *  Los teléfonos viven en su propia hoja (Telefonos), una fila por línea: así no se
 *  tocan las columnas de Correos y no se pierden al reemplazar el catálogo.
 *  Se precargan del Maestro (columnas Teléfono, Móvil e Interlocutor), una persona
 *  los revisa y los guarda. El directorio junta todas las líneas de un mismo cliente.
 */

const TELEFONOS_HEADERS = ['Línea', 'Cliente', 'Persona de contacto', 'Teléfono', 'Celular', 'Nota', 'Actualizó', 'Fecha'];

function asegurarHojaTelefonos_() {
  const ss = spreadsheet_();
  let sh = ss.getSheetByName(SHEETS.TELEFONOS);
  if (sh) return sh;
  sh = ss.insertSheet(SHEETS.TELEFONOS);
  sh.getRange(1, 1, 1, TELEFONOS_HEADERS.length).setValues([TELEFONOS_HEADERS]);
  try { formatoEncabezado_(sh, 1, TELEFONOS_HEADERS.length); sh.setFrozenRows(1); } catch (e) { logErr_('hoja Telefonos', e); }
  return sh;
}

/**
 * Números que hay en un texto libre ("Oficina: 55 1234 5678, Juan 0445512345678").
 * Devuelve { ok: [10 dígitos o +internacional], mal: [{ texto, motivo }] }. No adivina la LADA.
 */
function parsearTelefonos_(raw) {
  const out = { ok: [], mal: [] };
  if (raw === null || raw === undefined || Object.prototype.toString.call(raw) === '[object Date]') return out;
  const txt = (typeof raw === 'number' ? String(Math.round(raw)) : String(raw)).replace(/\bext(ensi[oó]n)?\.?\s*:?\s*\d+/gi, ' ');
  (txt.match(/\+?\(?\d[\d \t().\-]*\d/g) || []).forEach(t => {
    const mas = t.charAt(0) === '+';
    let d = t.replace(/\D/g, '');
    if (d.length < 7) return;                                                  // no es un teléfono (año, extensión, número de casa)
    if (d.length === 13 && /^(044|045|521)/.test(d)) d = d.slice(3);           // celular con el prefijo de antes
    else if (d.length === 12 && /^(52|01)/.test(d)) d = d.slice(2);
    const poner = n => { if (out.ok.indexOf(n) < 0) out.ok.push(n); };
    if (d.length === 10) poner(d);
    else if (d.length === 20) { poner(d.slice(0, 10)); poner(d.slice(10)); }   // dos números seguidos
    else if (mas && d.length >= 9 && d.length <= 15 && !/^52/.test(d)) poner('+' + d);
    else out.mal.push({ texto: t.trim(), motivo: d.length === 8 || d.length === 7 ? 'le falta la LADA' : 'tiene ' + d.length + ' dígitos y deben ser 10' });
  });
  return out;
}

/** Lo capturado en el Maestro, para precargar: los buenos ya limpios y los dudosos tal cual, para que se corrijan. */
function telefonosParaCampo_(raw) {
  const p = parsearTelefonos_(raw);
  return p.ok.concat(p.mal.map(x => x.texto)).join(', ');
}

/** Map línea → { fila, contacto, telefono, celular, nota, usuario }. */
function leerTelefonos_() {
  const m = new Map(), sh = spreadsheet_().getSheetByName(SHEETS.TELEFONOS);
  if (!sh || sh.getLastRow() < 2) return m;
  const txt = v => String(v === null || v === undefined ? '' : v).replace(/^'/, '').trim();
  sh.getRange(2, 1, sh.getLastRow() - 1, TELEFONOS_HEADERS.length).getValues().forEach((r, i) => {
    const l = normLinea_(r[0]); if (!l || m.has(l)) return;
    m.set(l, { fila: i + 2, cliente: txt(r[1]), contacto: txt(r[2]), telefono: txt(r[3]), celular: txt(r[4]), nota: txt(r[5]), usuario: txt(r[6]) });
  });
  return m;
}

function revisarTelefono_(texto, campo) {
  const t = String(texto || '').trim(); if (!t) return { valor: '' };
  const p = parsearTelefonos_(t);
  if (p.mal.length) return { error: 'El número ' + p.mal[0].texto + ' ' + p.mal[0].motivo + '.', campo: campo };
  if (!p.ok.length) return { error: 'No reconozco un número en "' + t.slice(0, 40) + '". Escríbelo con 10 dígitos.', campo: campo };
  return { valor: p.ok.join(', ') };
}

/** items = [{ linea, cliente, contacto, telefono, celular, nota }]. Guarda los válidos y dice cuáles no. */
function guardarTelefonosVarios_(items) {
  const buenos = [], errores = [], limpio = (s, n) => String(s || '').replace(/\s+/g, ' ').trim().slice(0, n);
  (items || []).forEach(x => {
    const l = normLinea_(x && x.linea);
    if (!l || !/^\d+$/.test(l)) { errores.push({ linea: String(x && x.linea || ''), error: 'Indica la línea.' }); return; }
    const t = revisarTelefono_(x.telefono, 'telefono'), c = revisarTelefono_(x.celular, 'celular'), mal = t.error ? t : c.error ? c : null;
    if (mal) { errores.push({ linea: l, campo: mal.campo, error: mal.error }); return; }
    if (!t.valor && !c.valor && !x.permitirVacio) { errores.push({ linea: l, campo: 'telefono', error: 'Escribe al menos un teléfono o un celular.' }); return; }
    buenos.push({ linea: l, cliente: limpio(x.cliente, 200), contacto: limpio(x.contacto, 120), telefono: t.valor, celular: c.valor, nota: x.nota === undefined ? null : limpio(x.nota, 300) });
  });
  if (!buenos.length) return { ok: !errores.length, guardados: 0, errores: errores, error: errores.length ? errores[0].error : '', campo: errores.length ? errores[0].campo : '' };
  const sh = asegurarHojaTelefonos_(), prev = leerTelefonos_(), usuario = usuarioActual_().email, ahora = new Date(), nuevas = [], cambios = [];
  const resumen = x => [x.contacto, x.telefono, x.celular].filter(Boolean).join(' | ');
  buenos.forEach(b => {
    const p = prev.get(b.linea) || null;
    const fila = [Number(b.linea), b.cliente || (p ? p.cliente : ''), b.contacto, b.telefono, b.celular, b.nota === null ? (p ? p.nota : '') : b.nota, usuario, ahora];
    if (p) { sh.getRange(p.fila, 4, 1, 2).setNumberFormat('@'); sh.getRange(p.fila, 1, 1, fila.length).setValues(filasSeguras_([fila])); } else nuevas.push(fila);
    cambios.push(['Telefonos', b.linea, 'Contacto y teléfonos', p ? resumen(p) : '', resumen(b)]);
  });
  if (nuevas.length) {
    const r = Math.max(sh.getLastRow(), 1) + 1;
    sh.getRange(r, 4, nuevas.length, 2).setNumberFormat('@');
    sh.getRange(r, 1, nuevas.length, TELEFONOS_HEADERS.length).setValues(filasSeguras_(nuevas));
  }
  registrarCambios_(cambios);
  return { ok: true, guardados: buenos.length, lineas: buenos.map(b => b.linea), errores: errores };
}

/** Líneas activas agrupadas por cliente (mismo nombre): [{ clave, filas[] }]. */
function clientesActivos_() {
  const c = armarCarteraClientes_(), m = new Map();
  c.filas.forEach(f => {
    if (f.estado !== 'ACTIVA' || (c.fondeoActivo && f.tipo === 'FONDEO')) return;
    const k = nombreClave_(f.cliente) || 'línea ' + f.linea;
    if (!m.has(k)) m.set(k, []);
    m.get(k).push(f);
  });
  return { grupos: Array.from(m.entries()).map(e => ({ clave: e[0], filas: e[1] })), corteRep9: c.corteRep9 };
}

/** Un cliente por renglón, con sus líneas, correos y teléfonos. */
function armarDirectorio_() {
  const base = clientesActivos_(), tels = leerTelefonos_(), r9 = rep9Cargado_();
  const clientes = base.grupos.map(g => {
    const lineas = g.filas.slice().sort((a, b) => a.linea < b.linea ? 1 : -1), correos = [], telefonos = [], ids = [], contactos = [], notas = [], saldo = {}, vencido = {};
    const unico = (arr, v) => { if (v && arr.indexOf(v) < 0) arr.push(v); };
    lineas.forEach(f => {
      parsearDestinatarios_(f.correo).forEach(x => unico(correos, x.toLowerCase()));
      unico(ids, f.id);
      const t = tels.get(f.linea);
      if (t) {
        unico(contactos, t.contacto); unico(notas, t.nota);
        [['Celular', t.celular], ['Teléfono', t.telefono]].forEach(p => parsearTelefonos_(p[1]).ok.forEach(n => { if (!telefonos.some(x => x.num === n)) telefonos.push({ num: n, tipo: p[0] }); }));
      }
      const x = r9 ? r9.mapa.get(f.linea) : null;
      if (x) { const s = saldosDeRep9_(x), m = f.moneda || 'MXN'; saldo[m] = round2_((saldo[m] || 0) + s.saldoTotal); if (s.saldoVencido > 0.005) vencido[m] = round2_((vencido[m] || 0) + s.saldoVencido); }
    });
    return { clave: g.clave, cliente: lineas[0].cliente || ('Línea ' + lineas[0].linea), ids: ids, lineas: lineas.map(f => ({ linea: f.linea, moneda: f.moneda, enRep9: !!f.enRep9 })), enRep9: lineas.some(f => f.enRep9),
      correos: correos, telefonos: telefonos, contacto: contactos.join(' / '), nota: notas.join(' · '), saldo: saldo, vencido: vencido };
  }).sort((a, b) => a.cliente.localeCompare(b.cliente, 'es'));
  return { ok: true, clientes: clientes, hayRep9: !!r9 };
}

/** Para Datos faltantes: un renglón por cliente de la cartera (Rep9) que no tiene ningún teléfono en ninguna de sus líneas. */
function clientesSinTelefono_() {
  const tels = leerTelefonos_();
  return clientesActivos_().grupos.filter(g => g.filas.some(f => f.enRep9) && !g.filas.some(f => { const t = tels.get(f.linea); return t && (t.telefono || t.celular); })).map(g => {
    const f = g.filas.filter(x => x.enRep9).sort((a, b) => a.linea < b.linea ? 1 : -1)[0];
    return { linea: f.linea, cliente: f.cliente, saldo: f.saldoTotal, moneda: f.moneda, otras: g.filas.length - 1, lineasCliente: g.filas.map(x => x.linea) };
  });
}

// ─── Lo que llama la pantalla ──────────────────────────────────────────────

function puedeTelefonos_() { if (!puede_('catalogo') && !puede_('seguimiento')) throw new Error('Tu rol no permite cambiar los teléfonos.'); }
function getDirectorio() { return envolver_(() => { requerir_('ver'); return armarDirectorio_(); }); }
/** De las líneas de un cliente, la que ya tiene teléfono guardado (para editarla en vez de duplicar). */
function getTelefonosCliente(lineas) {
  return envolver_(() => {
    requerir_('ver');
    const tels = leerTelefonos_(), l = (Array.isArray(lineas) ? lineas : [lineas]).map(normLinea_).find(x => tels.has(x));
    return { ok: true, linea: l || '', telefonos: l ? tels.get(l) : null };
  });
}
function guardarTelefonos(x) { return envolver_(() => { puedeTelefonos_(); return conCandado_(() => guardarTelefonosVarios_([x || {}])); }); }
function guardarTelefonosVarios(items) { return envolver_(() => { puedeTelefonos_(); return conCandado_(() => guardarTelefonosVarios_((Array.isArray(items) ? items : []).slice(0, 500))); }); }
