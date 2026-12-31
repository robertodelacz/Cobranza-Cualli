/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — Motor.gs
 *  Calcula, una sola vez por llamada, la cola completa de avisos.
 * ═══════════════════════════════════════════════════════════════════════════
 *
 *  Cada cuota (línea + fecha nominal del Rep1) recibe como máximo dos avisos:
 *    PREVENTIVO  la primera vez que se ve a 5 días hábiles o menos de su pago.
 *    VISPERA     cuando falta 1 día hábil, si ya hubo preventivo y pasaron al
 *                menos SEPARACION_MINIMA_DIAS días hábiles desde entonces.
 *  Lo que ya se envió se lee de la bitácora, así el proceso es idempotente.
 *
 *  Estados de una cuota:
 *    LISTA          toca avisar y no falta nada.
 *    REVISAR        toca avisar, pero hay una alerta que conviene mirar antes.
 *    BLOQUEADA      toca avisar, pero falta un dato (o el Rep9 pasó el tope de antigüedad, o se configuró bloquear con reportes viejos).
 *    PROGRAMADA     aún no entra a la ventana del aviso 1.
 *    ESPERA_VISPERA ya tuvo aviso 1; falta el aviso 2.
 *    COMPLETA       ya recibió lo que le correspondía.
 *    DESCARTADA     la coordinadora decidió no enviar este aviso (hoja Descartes); no cuenta como pendiente.
 *    VENCE_HOY / VENCIDA   salen del flujo preventivo.
 */

/**
 * Vigencia de cada reporte.
 *  · Rep9 (saldos): MAX_EDAD_REP9_DIAS_HABILES (0 = debe ser de hoy).
 *  · Rep1 con días de descarga elegidos (DIAS_DESCARGA): vale mientras lo cargado
 *    llegue hasta las fechas que necesitan los avisos de hoy (cubreHasta = fecha de
 *    vencimiento más lejana del Rep1). No importa cuántos días atrás lo bajaste, y
 *    si bajaste más rango, vale más tiempo. MAX_EDAD_REP1 (si lo llenas) es un tope extra.
 *  · Sin días elegidos (regla anterior): MAX_EDAD_REP1 o L - 1.
 * hasta = último día de envío que cubre el reporte (null = se renueva a diario).
 */
function calcularFrescura_(c1, c9, hoy, L, cubreHasta) {
  const dows = diasDescarga_();
  const max9 = Math.round(cfgNum_('MAX_EDAD_REP9_DIAS_HABILES', 0));
  const edad1 = c1 && c1.fechaKey ? Math.max(0, habilesEntre_(c1.fechaKey, hoy)) : 999;
  const edad9 = c9 && c9.fechaKey ? Math.max(0, habilesEntre_(c9.fechaKey, hoy)) : 999;
  // con días naturales el aviso sale también en fin de semana: se compara con hoy tal cual
  const hoyH = (conteoNatural_() || esHabil_(hoy)) ? hoy : siguienteHabil_(hoy);
  const r9 = { corte: c9, edad: edad9, max: max9, ok: edad9 <= max9, hasta: dows ? null : undefined };
  if (!dows) {
    const max1 = Math.round(cfgNum_('MAX_EDAD_REP1_DIAS_HABILES', L - 1));
    return { rep1: { corte: c1, edad: edad1, max: max1, ok: edad1 <= max1 }, rep9: r9 };
  }
  const ult = (c1 && c1.fechaKey) ? ultimoEnvioCubierto_(cubreHasta, c1.fechaKey) : null;   // cobertura continua desde que se cargó
  const tope = cfgStr_('MAX_EDAD_REP1_DIAS_HABILES', '');
  const max1 = tope === '' ? null : Math.round(Number(tope));
  const ok1 = !!(c1 && c1.fechaKey && ult && hoyH <= ult && (max1 === null || isNaN(max1) || edad1 <= max1));
  return { rep1: { corte: c1, edad: edad1, max: max1, ok: ok1, hasta: ult, cubreHasta: cubreHasta || null }, rep9: r9 };
}

function vigenciaReportes_(frescura) {
  const f = x => {
    if (x.hasta !== undefined) return x.hasta;            // calendario por días: lo da el reporte mismo
    return (x.corte && x.corte.fechaKey) ? sumarHabiles_(x.corte.fechaKey, x.max) : null;
  };
  const v1 = f(frescura.rep1), v9 = f(frescura.rep9);
  if (!v1 || !v9) return v1 || v9 || null;
  return v1 < v9 ? v1 : v9;
}

/**
 * Cuándo sale cada aviso de una cuota (para mostrarlo en Avisos).
 *   estado: ENVIADO (ya salió; fecha real), HOY, PROGRAMADO (fecha futura),
 *           ATRASADO (su día ya pasó y saldrá en el primer envío posible) u
 *           OMITIDO (el aviso 2 no sale por quedar muy cerca del aviso 1).
 *   cubierto: la fecha cae dentro de la vigencia de los reportes cargados; si es
 *           false, antes de esa fecha hay que cargar reportes nuevos.
 */
function calendarioAvisos_(nominal, dh, reg, dias, hoy, vigenciaHasta) {
  const hoyH = (dias.natural || esHabil_(hoy)) ? hoy : siguienteHabil_(hoy);
  const cubre = f => !vigenciaHasta || f <= vigenciaHasta;
  let a1 = null, a2 = null;
  if (reg.previo) a1 = { fecha: reg.previo.fechaKey, estado: 'ENVIADO', cubierto: true };
  else if (dh > 0) {
    const plan = diaDeEnvio_(nominal, dias.a1), tarde = plan < hoyH;
    const f = tarde ? hoyH : plan;
    a1 = { fecha: f, estado: tarde ? 'ATRASADO' : (f === hoyH ? 'HOY' : 'PROGRAMADO'), previsto: plan, cubierto: cubre(f) };
  }
  if (reg.vispera) a2 = { fecha: reg.vispera.fechaKey, estado: 'ENVIADO', cubierto: true };
  else if (dh > 0) {
    const plan = diaDeEnvio_(nominal, dias.a2), f = plan < hoyH ? hoyH : plan;
    if (a1 && !separacionCumple_(a1.fecha, f, dias)) a2 = { fecha: f, estado: 'OMITIDO', cubierto: true };
    else a2 = { fecha: f, estado: f === hoyH ? 'HOY' : 'PROGRAMADO', cubierto: cubre(f) };
  }
  return { a1: a1, a2: a2 };
}

/** Último día hábil en que los reportes cargados todavía permiten enviar. */
function calcularCola_(opts) {
  opts = opts || {};
  const hoy = hoyKey_();
  const ss = spreadsheet_();
  const sh1 = ss.getSheetByName(SHEETS.CACHE_REP1);
  const sh9 = ss.getSheetByName(SHEETS.CACHE_REP9);
  if (!sh1 || !sh9) return { ok: false, codigo: 'SIN_HOJAS', error: 'Faltan las hojas de caché. Ejecuta inicializarV2().' };
  if (sh1.getLastRow() < 5) return { ok: false, codigo: 'SIN_REP1', error: 'Todavía no hay un Rep1 cargado.' };
  if (sh9.getLastRow() < 5) return { ok: false, codigo: 'SIN_REP9', error: 'Todavía no hay un Rep9 cargado.' };

  const confirmados = importesConfirmados_();
  const dias = diasAviso_();
  const L = longitudTanda_();
  const c1 = leerCorteMeta_(sh1), c9 = leerCorteMeta_(sh9);
  const frescura = calcularFrescura_(c1, c9, hoy, L, maxFechaRep1_(sh1));
  const max1 = frescura.rep1.max, max9 = frescura.rep9.max;
  const vigenciaHasta = vigenciaReportes_(frescura);
  const permitirViejos = cfgBool_('ENVIAR_CON_REPORTES_VIEJOS', true);
  const topeRep9 = Math.max(1, Math.round(cfgNum_('TOPE_EDAD_REP9_DIAS_HABILES', 3)));
  const rep9PasaTope = !frescura.rep9.ok && !(frescura.rep9.edad <= topeRep9);

  const factor = cfgNum_('FACTOR_TASA_MORATORIA', 2);
  const baseEfectiva = cfgStr_('BASE_MORATORIOS', 'NOMINAL').toUpperCase() === 'EFECTIVA';

  const rep1 = leerCache_(sh1, 9);
  const rep9 = leerCache_(sh9, 30);
  const tasas = leerTasas_();
  const contactos = leerContactos_();
  const bitacora = leerBitacoraMapa_();
  const descartes = descartesActivosMapa_();

  const r9 = new Map();
  rep9.forEach(r => { const l = normLinea_(r[REP9.LINEA]); if (l && !r9.has(l)) r9.set(l, r); });

  // Ajustes vigentes: activos y capturados sobre el Rep9 que está cargado hoy.
  const ajustesPorLinea = new Map();
  leerAjustes_().forEach(a => {
    if (!a.linea || (a.estado !== 'ACTIVO' && a.estado !== 'PENDIENTE')) return;
    if (a.corte9 !== c9.corteId) return;
    if (!ajustesPorLinea.has(a.linea)) ajustesPorLinea.set(a.linea, []);
    ajustesPorLinea.get(a.linea).push(a);
  });

  // Cuotas del Rep1 con su fecha de pago efectiva.
  const cuotas = [];
  const advertencias = [];
  const desdeVenc = avisosDesdeVencimiento_();
  const liquidadas = lineasLiquidadas_();
  const fondeo = lineasFondeo_();
  rep1.forEach(r => {
    const linea = normLinea_(r[REP1.LINEA]);
    if (!linea || liquidadas.has(linea)) return;   // línea liquidada: ya no se avisa
    if (fondeo.has(linea) && !opts.incluirFondeo) return;   // fondeo: no es cobranza (la hoja de trabajo y la ficha sí la piden)
    const nominal = fechaKeyDeHoja_(r[REP1.FECHA_VENC]);
    if (!nominal) { advertencias.push('Línea ' + linea + ': fecha de vencimiento inválida.'); return; }
    if (desdeVenc && nominal < desdeVenc) return;   // antes del arranque en producción: no se avisa
    cuotas.push({ r: r, linea: linea, nominal: nominal, pago: siguienteHabil_(nominal) });
  });
  cuotas.sort((a, b) => a.pago < b.pago ? -1 : a.pago > b.pago ? 1 : (a.nominal < b.nominal ? -1 : a.nominal > b.nominal ? 1 : (a.linea < b.linea ? -1 : 1)));

  const vistas = new Set();
  const lineasConVarias = new Set();
  cuotas.forEach(c => { if (vistas.has(c.linea)) lineasConVarias.add(c.linea); vistas.add(c.linea); });
  const yaConVencido = new Set();

  const items = cuotas.map(c => {
    const r = c.r, linea = c.linea;
    const nombreRep1 = String(r[REP1.NOMBRE] || '');
    const moneda1 = String(r[REP1.MONEDA] || 'MXN').trim().toUpperCase();
    const x9 = r9.get(linea) || null;
    const moneda9 = x9 ? String(x9[REP9.MONEDA] || '').trim().toUpperCase() : '';
    const tasaInfo = tasas.get(linea) || null;
    const contacto = contactos.get(linea) || null;
    const key = linea + '|' + c.nominal;
    const reg = bitacora.get(key) || { previo: null, vispera: null, ultimo: null, reenvios: 0 };

    // ─── Montos ───
    const capital = num_(r[REP1.CAPITAL]), intereses = num_(r[REP1.INTERES]), otros = num_(r[REP1.OTROS]);
    const iva = num_(r[REP1.IVA]), importe = num_(r[REP1.IMPORTE]);
    const cuota = round2_(capital + intereses + otros + iva);

    // El saldo vencido de la línea se cobra una sola vez: en su primera cuota.
    const primera = !yaConVencido.has(linea);
    yaConVencido.add(linea);
    let capVencido = 0, intVencidos = 0, moratoriosAcum = 0;
    if (x9 && primera) {
      capVencido = num_(x9[REP9.CAP_VENCIDO]);
      intVencidos = num_(x9[REP9.INT_VENCIDO]) + num_(x9[REP9.IVA_INT_VENCIDO]);
      moratoriosAcum = num_(x9[REP9.MORATORIOS]) + num_(x9[REP9.IVA_MORATORIOS]) + num_(x9[REP9.MOR_CONT]) + num_(x9[REP9.IVA_MOR_CONT]);
    }
    const tasaContrato = tasaInfo ? tasaInfo.tasa : 0;
    const tasaMoratoria = tasaContrato * factor;
    // Moratorios proyectados desde el corte del Rep9 (no desde hoy) hasta la fecha base.
    const base = baseEfectiva ? c.pago : c.nominal;
    const diasProy = c9.fechaKey ? diffDays_(c9.fechaKey, base) : 0;
    const moratoriosProy = (capVencido > 0 && diasProy > 0 && tasaMoratoria > 0)
      ? capVencido * tasaMoratoria / BASE_DIAS_ANIO * diasProy : 0;

    let ajustes = 0;
    const ajustesAplicados = [];
    let ajustePendiente = false;
    (ajustesPorLinea.get(linea) || []).forEach(a => {
      const aplica = a.vencimiento ? a.vencimiento === c.nominal : primera;
      if (!aplica) return;
      if (a.estado === 'PENDIENTE') { ajustePendiente = true; return; }
      ajustes += a.monto;
      ajustesAplicados.push({ id: a.id, tipo: a.tipo, monto: a.monto, motivo: a.motivo, usuario: a.usuario });
    });

    const total = round2_(cuota + capVencido + intVencidos + moratoriosAcum + moratoriosProy + ajustes);
    const desglose = {
      capital: round2_(capital), intereses: round2_(intereses), otros: round2_(otros), iva: round2_(iva), cuota: cuota,
      capVencido: round2_(capVencido), intVencidos: round2_(intVencidos), moratoriosAcum: round2_(moratoriosAcum),
      moratoriosProy: round2_(moratoriosProy), ajustes: round2_(ajustes), total: total
    };

    // Rastro: de dónde sale cada número (para la hoja de trabajo y el detalle del aviso).
    const traza = {
      rep1: { fecha: c.nominal, capital: round2_(capital), intereses: round2_(intereses), otros: round2_(otros), iva: round2_(iva), importe: round2_(importe) },
      rep9: x9 ? {
        moneda: moneda9, capVigente: round2_(num_(x9[REP9.CAP_VIGENTE])), capVencido: round2_(num_(x9[REP9.CAP_VENCIDO])),
        intVencido: round2_(num_(x9[REP9.INT_VENCIDO])), ivaIntVencido: round2_(num_(x9[REP9.IVA_INT_VENCIDO])),
        moratorios: round2_(num_(x9[REP9.MORATORIOS])), ivaMoratorios: round2_(num_(x9[REP9.IVA_MORATORIOS])),
        morCont: round2_(num_(x9[REP9.MOR_CONT])), ivaMorCont: round2_(num_(x9[REP9.IVA_MOR_CONT])),
        saldoVencido: round2_(num_(x9[REP9.SALDO_VENCIDO])), saldoTotal: round2_(num_(x9[REP9.SALDO_TOTAL]))
      } : null,
      primera: primera, aplicaVencido: !!(x9 && primera),
      tasaContrato: tasaContrato, factor: factor, baseDias: BASE_DIAS_ANIO, base: baseEfectiva ? 'EFECTIVA' : 'NOMINAL',
      fechaBase: base, corte9: c9.fechaKey, diasCrudos: diasProy, tasaEnCatalogo: !!tasaInfo
    };

    // ─── Calendario del aviso ───
    const dh = habilesEntre_(hoy, c.pago);
    // ¿ya toca el aviso de antelación a? (días naturales: el día de envío ya llegó; hábiles: faltan a días hábiles o menos)
    const toca = a => dias.natural ? hoy >= diaDeEnvio_(c.nominal, a) : dh <= a;
    let estado, accion = null, programadaPara = null, nota = '';
    if (dh < 0) estado = 'VENCIDA';
    else if (dh === 0) estado = 'VENCE_HOY';
    else if (reg.vispera) estado = 'COMPLETA';
    else if (!reg.previo) {
      if (toca(dias.a1)) accion = 'PREVENTIVO';
      else { estado = 'PROGRAMADA'; programadaPara = diaDeEnvio_(c.nominal, dias.a1); }
    } else if (toca(dias.a2)) {
      if (separacionCumple_(reg.previo.fechaKey, hoy, dias)) accion = 'VISPERA';
      else { estado = 'COMPLETA'; nota = 'El aviso 2 se omite: el aviso 1 salió hace muy poco.'; }
    } else { estado = 'ESPERA_VISPERA'; programadaPara = diaDeEnvio_(c.nominal, dias.a2); }

    // ─── Bloqueos y alertas ───
    const bloqueos = [], alertas = [];
    const destinatarios = contacto ? parsearDestinatarios_(contacto.correo) : [];
    if (!contacto || !destinatarios.length) bloqueos.push({ codigo: 'SIN_CORREO', texto: 'No hay un correo válido en el catálogo.' });
    if (!contacto || !contacto.stp) bloqueos.push({ codigo: 'SIN_STP', texto: 'No hay cuenta STP en el catálogo.' });
    // Reportes que ya no están al día: por omisión solo se advierte (el aviso sale con los saldos del último Rep9);
    // se bloquea si así se configuró o si el Rep9 pasó el tope de antigüedad.
    const txtRep1 = frescura.rep1.hasta !== undefined
      ? 'El Rep1 cargado llega hasta el ' + (frescura.rep1.cubreHasta || 'fecha desconocida') + ' y ya no cubre los avisos de hoy.'
      : 'El Rep1 es de ' + (c1.fechaKey || 'fecha desconocida') + ' (máximo ' + max1 + ' día(s) hábil(es) de antigüedad).';
    const txtRep9 = 'El Rep9 es de ' + (c9.fechaKey || 'fecha desconocida') + ' (máximo ' + max9 + ' día(s) hábil(es) de antigüedad).';
    if (!frescura.rep1.ok) {
      if (permitirViejos) alertas.push({ codigo: 'REP1_VIEJO', nivel: 'info', texto: txtRep1 });
      else bloqueos.push({ codigo: 'REP1_VENCIDO', texto: txtRep1 });
    }
    if (!frescura.rep9.ok) {
      if (permitirViejos && !rep9PasaTope) alertas.push({ codigo: 'REP9_VIEJO', nivel: 'info', texto: 'El saldo viene del Rep9 del ' + (c9.fechaKey || 'fecha desconocida') + ': si el cliente pagó después, el monto puede estar de más.' });
      else bloqueos.push({ codigo: 'REP9_VENCIDO', texto: rep9PasaTope ? 'El Rep9 es de ' + (c9.fechaKey || 'fecha desconocida') + ': pasó el tope de ' + topeRep9 + ' día(s) hábil(es) y no se puede enviar con un saldo tan viejo.' : txtRep9 });
    }
    if (x9 && moneda9 && moneda9 !== moneda1) bloqueos.push({ codigo: 'MONEDA_DISTINTA', texto: 'El Rep1 trae ' + moneda1 + ' y el Rep9 ' + moneda9 + '.' });
    if (ajustePendiente) bloqueos.push({ codigo: 'AJUSTE_PENDIENTE', texto: 'Hay un ajuste de saldo esperando aprobación.' });

    if (!x9) alertas.push({ codigo: 'SIN_REP9', nivel: 'warn', texto: 'La línea no aparece en el Rep9: el saldo vencido podría estar incompleto.' });
    if (!tasaInfo) {
      if (capVencido > 0) alertas.push({ codigo: 'SIN_TASA', nivel: 'warn', texto: 'Sin tasa en el catálogo y con capital vencido: los moratorios proyectados quedaron en $0.' });
      else alertas.push({ codigo: 'SIN_TASA', nivel: 'info', texto: 'Sin tasa en el catálogo (no afecta este monto: no hay capital vencido).' });
    }
    if (tasaInfo && tasaInfo.duplicada) alertas.push({ codigo: 'TASA_DUPLICADA', nivel: 'warn', texto: 'La línea está repetida en el catálogo de tasas; se usó la primera.' });
    if (contacto && contacto.duplicado) alertas.push({ codigo: 'CONTACTO_DUPLICADO', nivel: 'warn', texto: 'La línea está repetida en el catálogo de correos; se usó la primera.' });
    if (Math.abs(cuota - importe) > 0.01) alertas.push({ codigo: 'IMPORTE_NO_CUADRA', nivel: 'warn', texto: 'Capital + interés + otros + IVA ($' + cuota.toFixed(2) + ') no coincide con el Importe del Rep1 ($' + importe.toFixed(2) + ').' });
    if (!primera) alertas.push({ codigo: 'VENCIDO_EN_PRIMERA', nivel: 'info', texto: 'La línea tiene otra cuota antes: el saldo vencido va en esa.' });
    // El importe ya no es el que se le avisó al cliente: se señala desde que el segundo aviso está en espera, no hasta el día que sale.
    let cambioMonto = (accion === 'VISPERA' || estado === 'ESPERA_VISPERA') ? cambioDeMonto_(reg.ultimo || reg.previo, total, desglose, primera) : null;
    // No sale solo hasta que alguien confirme ese importe (se puede confirmar desde el día anterior). Si después vuelve a cambiar, se detiene otra vez.
    if (cambioMonto) {
      cambioMonto.confirmado = confirmados[key] !== undefined && Math.abs(Number(confirmados[key]) - total) < 1;
      alertas.push({ codigo: 'MONTO_CAMBIO', nivel: cambioMonto.confirmado ? 'info' : 'warn', texto: textoCambioMonto_(cambioMonto, moneda1) + (cambioMonto.confirmado ? ' Importe ya confirmado.' : ' No sale hasta que alguien confirme el importe.') });
    }
    if (ajustesAplicados.length) alertas.push({ codigo: 'CON_AJUSTES', nivel: 'info', texto: 'Incluye ' + ajustesAplicados.length + ' ajuste(s) de saldo.' });

    if (accion) {
      if (bloqueos.length) estado = 'BLOQUEADA';
      else if (alertas.some(a => a.nivel === 'warn')) estado = 'REVISAR';
      else estado = 'LISTA';
    }

    // Descartado a propósito por la coordinadora: sale de la cola y no vuelve a estorbar (se restaura desde Descartados).
    // También se puede descartar por adelantado el aviso que viene (p. ej. el cliente ya pagó antes de su segundo aviso).
    const proximoAviso = fondeo.has(linea) ? null : accion || (estado === 'ESPERA_VISPERA' ? 'VISPERA' : estado === 'PROGRAMADA' ? 'PREVENTIVO' : null);
    let descarte = null, accionDescartada = null;
    if (proximoAviso) {
      const d = descartes.get(key + '|' + proximoAviso);
      if (d) { descarte = d; accionDescartada = proximoAviso; accion = null; estado = 'DESCARTADA'; cambioMonto = null; }
    }

    const esFondeo = fondeo.has(linea);
    if (esFondeo) { cambioMonto = null; estado = 'FONDEO'; accion = null; programadaPara = null; nota = 'Línea de fondeo: no se avisa.'; }
    const tieneVencido = (capVencido + intVencidos + moratoriosAcum + moratoriosProy) > 0.005;
    return {
      key: key, linea: linea, cliente: (contacto && contacto.cliente) || nombreRep1 || (x9 ? String(x9[REP9.NOMBRE] || '') : ''),
      numCliente: String((contacto && contacto.numCliente) || (x9 && x9[REP9.CLIENTE_ID]) || '').replace(/\.0+$/, ''),
      nombreRep1: nombreRep1, moneda: moneda1, fechaNominal: c.nominal, fechaPago: c.pago, diasHabiles: dh,
      estado: estado, accion: accion, programadaPara: programadaPara, nota: nota, proximoAviso: proximoAviso, descarte: descarte, accionDescartada: accionDescartada,
      calendario: calendarioAvisos_(c.nominal, dh, reg, dias, hoy, vigenciaHasta),
      previo: reg.previo, vispera: reg.vispera, reenvios: reg.reenvios, ultimo: reg.ultimo, cambioMonto: cambioMonto,
      bloqueos: bloqueos, alertas: alertas, destinatarios: destinatarios, cuentaSTP: contacto ? contacto.stp : '',
      tasaContrato: tasaContrato, tasaMoratoria: tasaMoratoria, diasProy: Math.max(0, diasProy),
      desglose: desglose, traza: traza, ajustes: ajustesAplicados, plantilla: tieneVencido ? 'B' : 'A',
      sinRep9: !x9, sinTasa: !tasaInfo, multiCuota: lineasConVarias.has(linea), total: total, fondeo: esFondeo
    };
  });

  frescura.permitirViejos = permitirViejos; frescura.topeRep9 = topeRep9;
  return { ok: true, hoy: hoy, esHabil: esHabil_(hoy), fechaSimulada: fechaSimulada_(), frescura: frescura, vigenciaHasta: vigenciaHasta,
           dias: dias, longitud: L, items: items, stats: estadisticas_(items), advertencias: advertencias.slice(0, 50) };
}

/** Importes nuevos que ya confirmó alguien del equipo: { 'línea|vencimiento': total }. */
function importesConfirmados_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('IMPORTES_CONFIRMADOS') || '{}') || {}; } catch (e) { return {}; }
}

/** Confirma el importe nuevo de un segundo aviso para que pueda salir. visto = el importe que la persona tenía en pantalla. */
function confirmarImporteAviso(key, visto) {
  return envolver_(() => {
    requerir_('enviar');
    return conCandado_(() => {
      const calc = calcularCola_();
      if (!calc.ok) return { ok: false, error: calc.error || 'No se pudieron calcular los avisos.' };
      const i = calc.items.find(x => x.key === String(key));
      if (!i || !i.cambioMonto) return { ok: false, error: 'Ese aviso ya no tiene un cambio de importe por confirmar.' };
      if (!(Math.abs(Number(visto) - i.total) < 0.01)) return { ok: false, error: 'El importe volvió a cambiar: ahora es ' + montoTxt_(i.total, i.moneda) + '. Revísalo otra vez.' };
      const mapa = importesConfirmados_(), hoy = hoyKey_(), limpio = {};
      Object.keys(mapa).forEach(k => { if (String(k).split('|')[1] >= addDays_(hoy, -7)) limpio[k] = mapa[k]; });   // lo ya vencido se va
      limpio[i.key] = i.total;
      PropertiesService.getScriptProperties().setProperty('IMPORTES_CONFIRMADOS', JSON.stringify(limpio));
      registrarCambio_('Avisos', i.linea, 'Importe confirmado del segundo aviso (vence ' + i.fechaNominal + ')', i.cambioMonto.antes, i.total);
      return { ok: true, sale: i.accion ? hoy : i.programadaPara, hoy: !!i.accion };
    });
  });
}

/**
 * Diferencia entre lo último que se le avisó al cliente y lo que saldría ahora. null si es menor a un peso.
 * partes dice qué concepto se movió (la bitácora guarda cuota, saldo vencido y moratorios de cada aviso).
 */
function cambioDeMonto_(antes, total, d, primera) {
  if (!antes || Math.abs(total - antes.total) < 1) return null;
  const ahora = { cuota: d.cuota, vencido: round2_(d.capVencido + d.intVencidos), moratorios: round2_(d.moratoriosAcum + d.moratoriosProy) };
  const partes = [];
  if (antes.cuota > 0) {                                  // avisos viejos sin desglose: solo se compara el total
    [['cuota', 'Cuota del periodo'], ['vencido', 'Saldo vencido'], ['moratorios', 'Moratorios']].forEach(p => {
      if (Math.abs(ahora[p[0]] - antes[p[0]]) > 0.01) partes.push({ concepto: p[1], antes: antes[p[0]], ahora: ahora[p[0]] });
    });
    const resto = round2_((total - ahora.cuota - ahora.vencido - ahora.moratorios) - (antes.total - antes.cuota - antes.vencido - antes.moratorios));
    if (Math.abs(resto) > 0.01) partes.push({ concepto: 'Ajustes de saldo', antes: 0, ahora: resto });
  }
  return { antes: antes.total, ahora: total, diferencia: round2_(total - antes.total), fecha: antes.fechaKey, partes: partes,
           enOtraCuota: !primera && antes.vencido > 0.01 && ahora.vencido < 0.01 };
}

function montoTxt_(n, moneda) {
  const p = Math.abs(Number(n) || 0).toFixed(2).split('.');
  return (n < 0 ? '-' : '') + (moneda === 'USD' ? 'US$' : '$') + p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',') + '.' + p[1];
}

function textoCambioMonto_(c, moneda) {
  const m = n => montoTxt_(n, moneda);
  return 'El importe ' + (c.diferencia < 0 ? 'bajó ' : 'subió ') + m(Math.abs(c.diferencia)) + ' desde el aviso anterior: de ' + m(c.antes) + ' a ' + m(c.ahora) + '.' +
    (c.partes.length ? ' ' + c.partes.map(p => p.concepto === 'Ajustes de saldo' ? p.concepto + ': ' + m(p.ahora) : p.concepto + ': de ' + m(p.antes) + ' a ' + m(p.ahora)).join('. ') + '.' : '') +
    (c.enOtraCuota ? ' El saldo vencido ahora va en otra cuota de la misma línea que vence antes.' : '');
}

function estadisticas_(items) {
  const porEstado = {};
  items.forEach(i => porEstado[i.estado] = (porEstado[i.estado] || 0) + 1);
  const porEnviar = items.filter(i => i.accion);
  const suma = (arr, mon) => round2_(arr.filter(i => i.moneda === mon).reduce((s, i) => s + i.total, 0));
  return {
    total: items.length, porEstado: porEstado,
    porEnviar: porEnviar.length,
    aviso1: porEnviar.filter(i => i.accion === 'PREVENTIVO').length,
    aviso2: porEnviar.filter(i => i.accion === 'VISPERA').length,
    sumaMXN: suma(porEnviar, 'MXN'), sumaUSD: suma(porEnviar, 'USD'),
    sinTasa: items.filter(i => i.sinTasa).length, sinRep9: items.filter(i => i.sinRep9).length,
    conVencido: items.filter(i => i.plantilla === 'B').length,
    descartadas: items.filter(i => i.estado === 'DESCARTADA').length
  };
}

/** Auditoría de catálogos contra la cartera del Rep9 (lo que falta antes de que estorbe). */
function auditarCatalogos_() {
  const sh9 = spreadsheet_().getSheetByName(SHEETS.CACHE_REP9);
  const rep9 = sh9 ? leerCache_(sh9, 30) : [];
  const tasas = leerTasas_(), contactos = leerContactos_();
  const out = { cartera: rep9.length, sinTasa: [], sinCorreo: [], correoInvalido: [], sinStp: [], tasasDuplicadas: [], contactosDuplicados: [], fondeo: 0 };
  const fondeo = lineasFondeo_(), liquidadas = lineasLiquidadas_(), nombres = nombresCatalogo_(contactos, tasas);
  rep9.forEach(r => {
    const l = normLinea_(r[REP9.LINEA]);
    if (!l) return;
    if (liquidadas.has(l)) { out.cartera--; return; }
    const esFondeo = fondeo.has(l);
    if (esFondeo) out.fondeo++;
    const nombre = nombres.get(l) || String(r[REP9.NOMBRE] || '');
    const saldo = num_(r[REP9.SALDO_TOTAL]);
    const base = { linea: l, cliente: nombre, saldo: saldo, moneda: String(r[REP9.MONEDA] || '') };
    if (!tasas.has(l)) out.sinTasa.push(base);
    const c = contactos.get(l);
    if (c) { base.correo = c.correo || ''; base.stp = c.stp || ''; }   // lo que ya hay, para completar solo lo que falta
    if (esFondeo) return;   // fondeo: no necesita correo ni STP (la tasa sí, para el cálculo)
    if (!c) out.sinCorreo.push(base);
    else {
      if (!c.correo) out.sinCorreo.push(base);
      else if (!parsearDestinatarios_(c.correo).length) out.correoInvalido.push(base);
      if (!c.stp) out.sinStp.push(base);
    }
  });
  try {                                                     // correos bien escritos cuyo dominio no existe o no recibe correo
    const cand = [];
    rep9.forEach(r => { const l = normLinea_(r[REP9.LINEA]), c = contactos.get(l); if (l && c && c.correo && !liquidadas.has(l) && !fondeo.has(l) && parsearDestinatarios_(c.correo).length) cand.push([l, c]); });
    const rev = revisarDominios_([].concat.apply([], cand.map(x => parsearDestinatarios_(x[1].correo).map(dominioDe_))));
    const ya = new Set(out.correoInvalido.map(x => x.linea));
    cand.forEach(x => {
      const p = problemaDominio_(x[1].correo, rev); if (!p || ya.has(x[0])) return;
      const r = rep9.find(f => normLinea_(f[REP9.LINEA]) === x[0]);
      ya.add(x[0]);
      out.correoInvalido.push({ linea: x[0], cliente: nombres.get(x[0]) || String(r[REP9.NOMBRE] || ''), saldo: num_(r[REP9.SALDO_TOTAL]), moneda: String(r[REP9.MONEDA] || ''), correo: x[1].correo, stp: x[1].stp || '', problema: p });
    });
  } catch (e) { logErr_('dominios de correo', e); }
  try { out.rebotados = rebotesPendientes_(contactos).filter(x => !liquidadas.has(x.linea) && !fondeo.has(x.linea)); } catch (e) { logErr_('rebotes pendientes', e); out.rebotados = []; }
  try { out.sinTelefono = clientesSinTelefono_(); } catch (e) { logErr_('clientes sin teléfono', e); out.sinTelefono = []; }
  tasas.forEach((v, l) => { if (v.duplicada) out.tasasDuplicadas.push({ linea: l }); });
  contactos.forEach((v, l) => { if (v.duplicado) out.contactosDuplicados.push({ linea: l }); });
  return out;
}
