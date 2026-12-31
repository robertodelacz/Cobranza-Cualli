/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — PosVencimiento.gs
 *  Aviso de pago pendiente: para quien ya fue avisado, pasó su día de pago y sigue
 *  con saldo vencido en el Rep9. NUNCA sale solo: alguien lo revisa y lo envía.
 * ═══════════════════════════════════════════════════════════════════════════
 *
 *  Reglas:
 *   · Un solo aviso por línea y por vencimiento (queda en la Bitácora como POSVENC).
 *   · Se ofrece desde POSVENC_DIAS_HABILES días hábiles después del día de pago (2) y hasta
 *     POSVENC_MAX_DIAS días naturales (15); después ya es cobranza administrativa.
 *   · El Rep9 debe estar al día y ser posterior al día de pago: con uno viejo se le
 *     reclamaría a quien ya pagó.
 *   · No se ofrece si hay un pago anotado o una promesa de pago que todavía no vence.
 */

function armarPosVencimiento_() {
  const hoy = hoyKey_(), minHab = Math.max(1, Math.round(cfgNum_('POSVENC_DIAS_HABILES', 2))), maxDias = Math.max(3, Math.round(cfgNum_('POSVENC_MAX_DIAS', 15)));
  const base = { ok: true, hoy: hoy, minHabiles: minHab, maxDias: maxDias, corte9: null, rep9AlDia: false, items: [], enviados: [], esperando: 0, alCorriente: 0, conPago: 0, conPromesa: 0 };
  const r9 = rep9Cargado_();
  if (!r9) return Object.assign(base, { sinRep9: true });
  const c9 = r9.corte, f9 = calcularFrescura_(null, c9, hoy, longitudTanda_(), null).rep9;
  base.corte9 = c9; base.rep9AlDia = !!f9.ok;
  const contactos = leerContactos_(), nombres = nombresCatalogo_(contactos), liquidadas = lineasLiquidadas_(), fondeo = lineasFondeo_(), tels = leerTelefonos_();
  const seg = new Map(); leerSeguimiento_().forEach(x => { if (!x.linea) return; if (!seg.has(x.linea)) seg.set(x.linea, []); seg.get(x.linea).push(x); });
  const ajustes = leerAjustes_().filter(a => a.corte9 === c9.corteId && (a.estado === 'ACTIVO' || a.estado === 'PENDIENTE') && (!a.vencimiento || a.vencimiento <= hoy));

  // La cuota vencida más reciente de cada línea avisada (un solo correo por línea)
  const porLinea = new Map();
  avisosEnviadosRecientes_(addDays_(hoy, -maxDias - 10)).forEach(a => {
    if (liquidadas.has(a.linea) || fondeo.has(a.linea)) return;
    const pago = siguienteHabil_(a.venc);
    if (pago >= hoy || diffDays_(pago, hoy) > maxDias) return;
    const p = porLinea.get(a.linea);
    if (!p || a.venc > p.venc) porLinea.set(a.linea, Object.assign({}, a, { pago: pago }));
  });

  porLinea.forEach(a => {
    const c = contactos.get(a.linea) || null, cliente = nombres.get(a.linea) || a.cliente, ent = seg.get(a.linea) || [];
    if (a.posvenc) { base.enviados.push({ linea: a.linea, cliente: cliente, venc: a.venc, pago: a.pago, fecha: a.posvenc }); return; }
    if (ent.some(p => pagoCubreCuota_(p, a.venc))) { base.conPago++; return; }
    const g = estadoGestion_(ent, true, hoy);
    if (g.promesa && g.promesa.fechaRef >= hoy) { base.conPromesa++; return; }
    if (habilesEntre_(a.pago, hoy) < minHab) { base.esperando++; return; }
    const x = r9.mapa.get(a.linea), s = x ? saldosDeRep9_(x) : null;
    const aj = ajustes.filter(j => j.linea === a.linea), suma = aj.filter(j => j.estado === 'ACTIVO').reduce((t, j) => t + j.monto, 0);
    const total = s ? round2_(s.capVencido + s.intVencidos + s.moratorios + suma) : 0;
    if (!s || total <= 1) { base.alCorriente++; return; }                      // hasta $1 es redondeo del reporte
    const destinatarios = c ? parsearDestinatarios_(c.correo) : [], bloqueos = [], alertas = [];
    if (!f9.ok) bloqueos.push('El Rep9 no es de hoy: cárgalo antes de reclamar un pago.');
    else if (!(c9.fechaKey > a.pago)) bloqueos.push('El Rep9 es anterior al día de pago: todavía no se sabe si pagó.');
    if (!destinatarios.length) bloqueos.push('No hay un correo válido en el catálogo.');
    if (!c || !c.stp) bloqueos.push('No hay cuenta STP en el catálogo.');
    if (aj.some(j => j.estado === 'PENDIENTE')) bloqueos.push('Hay un ajuste de saldo esperando aprobación.');
    if (s.pagosNoAplicados > 0.005) alertas.push('Tiene ' + formatearMoney_(s.pagosNoAplicados, 'MXN') + ' en pagos sin aplicar: puede que ya haya pagado.');
    if (g.estado === 'PROMESA_VENCIDA') alertas.push('Prometió pagar el ' + fechaDMA_(g.promesa.fechaRef) + ' y no cumplió.');
    const t = tels.get(a.linea);
    base.items.push({ linea: a.linea, cliente: cliente, venc: a.venc, fechaPago: a.pago, fechaNominal: a.venc, diasDesdePago: diffDays_(a.pago, hoy), previo: a.previo, vispera: a.vispera,
      moneda: String(x[REP9.MONEDA] || 'MXN').trim().toUpperCase() || 'MXN', capVencido: s.capVencido, intVencidos: s.intVencidos, moratorios: s.moratorios, ajustes: round2_(suma), total: total,
      destinatarios: destinatarios, cuentaSTP: c ? c.stp : '', telefonos: t ? [t.celular, t.telefono].filter(Boolean).join(', ') : '', contacto: t ? t.contacto : '',
      ultimaGestion: g.ultimo ? { tipoTxt: g.ultimo.tipoTxt, fecha: g.ultimo.fecha, comentario: g.ultimo.comentario } : null,
      estado: bloqueos.length ? 'BLOQUEADO' : alertas.length ? 'REVISAR' : 'LISTO', bloqueos: bloqueos, alertas: alertas, corte: c9.fechaKey, posvenc: true });
  });
  base.items.sort((a, b) => b.diasDesdePago - a.diasDesdePago || b.total - a.total);
  base.enviados.sort((a, b) => a.fecha < b.fecha ? 1 : -1);
  return base;
}

function correoPosvenc_(item) { return construirCorreo_(item, {}); }

function filaBitacoraPosvenc_(item, ahora, usuario, corte9, status, mensaje, correos) {
  return [ahora, fechaDeKey_(item.venc), 'POSVENC', item.linea, item.cliente, correos, item.total, status, mensaje, usuario, '', corte9, item.moneda, -habilesEntre_(item.fechaPago, hoyKey_()),
    0, round2_(item.capVencido + item.intVencidos), item.moratorios, 'MANUAL',
    'PV-' + item.linea + '-' + item.venc.replace(/-/g, '') + '-' + Utilities.formatDate(ahora, TZ, 'yyyyMMddHHmmss'), fechaDeKey_(item.fechaPago)];
}

/** Envía el aviso de pago pendiente a las líneas elegidas. Vuelve a revisar todo antes de cada envío. */
function enviarPosVencimiento_(lineas) {
  const pedidas = new Set((lineas || []).map(normLinea_).filter(Boolean));
  if (!pedidas.size) return { ok: false, error: 'Elige al menos un cliente.' };
  if (!cfgBool_('CORREOS_ACTIVOS', true)) return { ok: false, error: 'El envío de correos está en pausa (Configuración › Envío y Chat).' };
  const v = ventanaContacto_(); if (!v.abierta) return { ok: false, error: textoFueraDeHorario_(v) };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, error: 'Hay otro envío en curso. Espera a que termine e intenta de nuevo.' };
  const inicio = Date.now(), res = { ok: true, enviados: 0, prueba: false, omitidos: [], errores: [] };
  try {
    const p = armarPosVencimiento_(), mapa = new Map(p.items.map(i => [i.linea, i])), usuario = usuarioActual_().email;
    let cuota = Infinity; try { cuota = MailApp.getRemainingDailyQuota(); } catch (e) { logErr_('cuota diaria', e); }
    pedidas.forEach(l => {
      const item = mapa.get(l), quien = item ? item.cliente : 'Línea ' + l;
      if (!item) { res.omitidos.push({ linea: l, cliente: quien, motivo: 'ya no tiene un pago pendiente por avisar' }); return; }
      if (item.bloqueos.length) { res.omitidos.push({ linea: l, cliente: quien, motivo: item.bloqueos[0] }); return; }
      if (Date.now() - inicio > PRESUPUESTO_MS) { res.omitidos.push({ linea: l, cliente: quien, motivo: 'se acabó el tiempo; envíalo otra vez' }); return; }
      const d = destinoReal_(item), n = d.to.length + (d.cc ? d.cc.split(',').length : 0) + (d.bcc ? d.bcc.split(',').length : 0);
      if (cuota < n) { res.omitidos.push({ linea: l, cliente: quien, motivo: 'se agotó la cuota diaria de correos de Google' }); return; }
      const ahora = new Date(), correos = d.prueba ? d.to[0] : item.destinatarios.join(', ');
      try {
        const mail = correoPosvenc_(item), adv = { htmlBody: mail.html, inlineImages: mail.imagenes, name: cfgStr_('REMITENTE_NOMBRE', 'Cobranza Cualli') };
        if (sinRespuesta_()) adv.noReply = true; else adv.replyTo = replyTo_();
        if (d.cc) adv.cc = d.cc; if (d.bcc) adv.bcc = d.bcc;
        MailApp.sendEmail(d.to.join(','), asuntoCodificado_((d.prueba ? '[PRUEBA] ' : '') + mail.asunto), mail.plain, adv);
      } catch (e) {
        const msg = String(e && e.message ? e.message : e);
        res.errores.push({ linea: l, cliente: quien, motivo: msg });
        try { agregarBitacora_([filaBitacoraPosvenc_(item, ahora, usuario, p.corte9.corteId, 'ERROR', msg, correos)]); } catch (e2) { logErr_('bitácora posvenc', e2); }
        return;
      }
      cuota -= n; res.enviados++; if (d.prueba) res.prueba = true;
      const fila = filaBitacoraPosvenc_(item, ahora, usuario, p.corte9.corteId, d.prueba ? 'ENVIADO_PRUEBA' : 'ENVIADO', 'Aviso de pago pendiente · saldos del Rep9 del ' + item.corte, correos);
      try { agregarBitacora_([fila]); } catch (e) {
        try { Utilities.sleep(800); agregarBitacora_([fila]); } catch (e2) {
          logErr_('bitácora posvenc', e2);
          chatEnviar_('⚠️ *Bitácora incompleta:* se envió el aviso de pago pendiente de ' + quien + ' (línea ' + l + ') y no se pudo anotar. Revisa antes de volver a enviarlo.', false);
        }
      }
      Utilities.sleep(150);
    });
  } finally { lock.releaseLock(); }
  return res;
}

function getPosVencimiento() { return envolver_(() => { requerir_('ver'); return armarPosVencimiento_(); }); }
function enviarPosVencimiento(lineas) { return envolver_(() => { requerir_('enviar'); return enviarPosVencimiento_(Array.isArray(lineas) ? lineas : [lineas]); }); }
function previsualizarPosVencimiento(linea) {
  return envolver_(() => {
    requerir_('ver');
    const item = armarPosVencimiento_().items.find(i => i.linea === normLinea_(linea));
    if (!item) return { ok: false, error: 'Este cliente ya no tiene un pago pendiente por avisar.' };
    const m = correoPosvenc_(item);
    return { ok: true, asunto: m.asunto, html: m.htmlVista, para: item.destinatarios };
  });
}
