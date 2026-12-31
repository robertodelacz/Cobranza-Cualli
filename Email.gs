/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — Email.gs
 *  Plantillas del aviso de pago. Dos variantes de contenido:
 *    A  cuenta al corriente: monto de la cuota.
 *    B  con saldo vencido: el mismo importe único, con una nota breve.
 * ═══════════════════════════════════════════════════════════════════════════
 */

const BANCO_FIJO = 'Sistema de Transferencias y Pagos STP';
const BENEFICIARIO_FIJO = 'Financiera Cualli SAPI de CV SOFOM ENR';
const LOGO_URL = 'https://cualli.mx/wp-content/uploads/2022/07/cualli-bl@3x.png';
const EMAIL_WIDTH = 720;

// Franja de curvas del encabezado (PNG de 1440×144, ~3 KB). Viaja adjunta al correo (cid:ondas), no se aloja en ningún sitio.
const ONDAS_PNG_B64 = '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';
const ONDAS_CID = 'ondas';

/** Imágenes que acompañan al correo (para MailApp inlineImages). */
function imagenesCorreo_() {
  const m = {};
  m[ONDAS_CID] = Utilities.newBlob(Utilities.base64Decode(ONDAS_PNG_B64), 'image/png', 'ondas.png');
  return m;
}
/** Para la vista previa en pantalla: el mismo HTML con la imagen incrustada. */
function htmlParaVista_(html) {
  return String(html).split('cid:' + ONDAS_CID).join('data:image/png;base64,' + ONDAS_PNG_B64);
}

const COLOR = {
  YELLOW: '#FDB913', GRAY_INST: '#515151', GRAY_DARK: '#2E2E2E', GRAY_500: '#6B6B6B',
  GRAY_300: '#C8C8C8', GRAY_200: '#E5E5E5', GRAY_100: '#F2F2F2', GRAY_50: '#FAFAFA', WHITE: '#FFFFFF'
};

const AVISO_LEGAL = 'Financiera Cualli SAPI de CV SOFOM ENR no requiere autorización de la Secretaría de Hacienda y Crédito Público para su constitución y operación, y está sujeta a la supervisión de la Comisión Nacional Bancaria y de Valores (CNBV) únicamente en materia de prevención de operaciones con recursos de procedencia ilícita y financiamiento al terrorismo.';

// ─── API ───────────────────────────────────────────────────────────────────

/**
 * Arma el correo de una cuota. opts: { montoAnterior, esReenvio, motivoReenvio }.
 * El destinatario real se decide al enviar (en modo prueba se redirige).
 */
function construirCorreo_(item, opts) {
  opts = opts || {};
  const moneda = (item.moneda || 'MXN').toUpperCase();
  const fechaLarga = formatearFechaLarga_(item.fechaPago);
  const fechaCorta = formatearFechaCorta_(item.fechaPago);
  const esVispera = item.accion === 'VISPERA' || (item.previo && !item.accion && opts.esReenvio && item.estado !== 'PROGRAMADA');
  const prefijo = item.posvenc ? 'Pago pendiente' : esVispera ? 'Recordatorio de pago' : 'Aviso de Pago';
  const asunto = 'Cualli / ' + prefijo + ' / 🗓️ Vencimiento ' + fechaCorta + ' / Línea ' + item.linea;
  const actualizado = opts.montoAnterior !== undefined && opts.montoAnterior !== null && Math.abs(opts.montoAnterior - item.total) > 0.01;
  const html = construirHTML_(item, fechaLarga, moneda, esVispera, actualizado ? opts.montoAnterior : null);
  return {
    asunto: asunto,
    html: html,
    htmlVista: htmlParaVista_(html),
    imagenes: imagenesCorreo_(),
    plain: construirTextoPlano_(item, fechaLarga, moneda, esVispera, actualizado ? opts.montoAnterior : null)
  };
}

// ─── HTML ──────────────────────────────────────────────────────────────────

function construirHTML_(item, fechaLarga, moneda, esVispera, montoAnterior) {
  const totalFmt = formatearMoney_(item.total, moneda);
  const nombre = escaparHtml_(item.cliente || item.nombreRep1 || '');
  const linea = escaparHtml_(String(item.linea));
  const stp = escaparHtml_(String(item.cuentaSTP || '—'));
  const firma = escaparHtml_(cfgStr_('FIRMA_NOMBRE', 'Karelia Monroy'));
  const conVencido = item.plantilla === 'B';
  // Medio para aclaraciones o quejas (CONTACTO_ACLARACIONES en Config). Sin texto, no se agrega la línea.
  const contacto = cfgStr_('CONTACTO_ACLARACIONES', '').trim();
  const aclaraciones = contacto
    ? '<tr><td style="padding:0 36px 15px 36px;"><p style="font-family: Arial, sans-serif; margin:0; font-size:12px; color:' + COLOR.GRAY_INST + '; line-height:1.6; text-align: justify;"><strong style="color:' + COLOR.GRAY_DARK + ';">Aclaraciones o quejas:</strong> ' + escaparHtml_(contacto) + '</p></td></tr>\n'
    : '';

  const intro = item.posvenc
    ? 'A la fecha no hemos identificado el pago de su línea de crédito No. <strong style="color:' + COLOR.GRAY_DARK + ';">' + linea + '</strong> correspondiente al <strong style="color:' + COLOR.GRAY_DARK + ';">' + escaparHtml_(fechaLarga) + '</strong>. Este es el saldo pendiente de su línea al ' + escaparHtml_(formatearFechaLarga_(item.corte)) + ':'
    : esVispera
    ? 'Le enviamos un segundo recordatorio: el próximo <strong style="color:' + COLOR.GRAY_DARK + ';">' + escaparHtml_(fechaLarga) + '</strong> le corresponde realizar el pago de su línea de crédito No. <strong style="color:' + COLOR.GRAY_DARK + ';">' + linea + '</strong>, por el importe que se detalla a continuación:'
    : 'Por medio del presente le recordamos que el próximo <strong style="color:' + COLOR.GRAY_DARK + ';">' + escaparHtml_(fechaLarga) + '</strong> le corresponde realizar el pago de su línea de crédito No. <strong style="color:' + COLOR.GRAY_DARK + ';">' + linea + '</strong>, por el importe que se detalla a continuación:';

  const contactoCli = textoContactoCliente_(true);
  const notaVencido = conVencido
    ? '<p style="font-family: Arial, sans-serif; margin:0 0 14px 0; font-size:13px; color:' + COLOR.GRAY_INST + '; line-height:1.55; text-align: justify;">Su línea presenta saldos vencidos; el importe incluye lo vencido y los intereses moratorios calculados a la fecha de pago.</p>'
    : '';
  const notaActualizado = montoAnterior !== null
    ? '<p style="font-family: Arial, sans-serif; margin:0 0 14px 0; font-size:13px; color:' + COLOR.GRAY_INST + '; line-height:1.55; text-align: justify;">El importe se actualizó respecto del aviso anterior (' + escaparHtml_(formatearMoney_(montoAnterior, moneda)) + ') por movimientos aplicados en su cuenta.</p>'
    : '';

  return '<!DOCTYPE html>\n<html lang="es"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0"><title>Aviso de pago</title></head>\n' +
'<body style="margin:0; padding:0; background-color:' + COLOR.GRAY_50 + '; font-family: Arial, Helvetica, sans-serif; color:' + COLOR.GRAY_INST + ';">\n' +
'<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="background-color:' + COLOR.GRAY_50 + '; padding:32px 0;"><tr><td align="center">\n' +
'<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="' + EMAIL_WIDTH + '" style="max-width:' + EMAIL_WIDTH + 'px; width:100%; background-color:' + COLOR.WHITE + '; border:1px solid ' + COLOR.GRAY_200 + '; border-radius:8px; border-collapse: separate; border-spacing: 0; overflow:hidden;">\n' +
// Encabezado: logo + título sobre fondo blanco y franja de curvas (imagen adjunta) en la base
'<tr><td style="padding:26px 36px 0 36px; background-color:#FFFFFF;">\n' +
'<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%"><tr>\n' +
'<td valign="top" width="140"><img src="' + LOGO_URL + '" alt="Cualli Financiera" width="112" style="display:block; width:112px; max-width:112px; height:auto; border:0;"></td>\n' +
'<td align="right" valign="top" style="padding-top:10px;"><div style="font-family: Arial, Helvetica, sans-serif; font-size:26px; line-height:1.15; font-weight:bold; color:' + COLOR.GRAY_DARK + '; letter-spacing:0.01em;">' + (item.posvenc ? 'Pago pendiente' : esVispera ? 'Recordatorio de pago' : 'Aviso de pago') + '</div></td>\n' +
'</tr></table></td></tr>\n' +
'<tr><td style="background-color:#FFFFFF; line-height:0; font-size:0; padding:0;"><img src="cid:' + ONDAS_CID + '" alt="" width="718" style="display:block; width:100%; max-width:718px; height:auto; border:0;"></td></tr>\n' +
// Saludo
'<tr><td style="padding:22px 36px 0 36px;">\n' +
'<p style="font-family: Arial, sans-serif; margin:0 0 14px 0; font-size:14px; color:' + COLOR.GRAY_INST + '; line-height:1.55;">Estimado Cliente: <strong style="color:' + COLOR.GRAY_DARK + ';">' + nombre + '</strong></p>\n' +
'<p style="font-family: Arial, sans-serif; margin:0 0 18px 0; font-size:14px; color:' + COLOR.GRAY_INST + '; line-height:1.55; text-align: justify;">' + intro + '</p>\n' +
notaVencido + notaActualizado +
'</td></tr>\n' +
// Monto
'<tr><td style="padding:6px 36px 28px 36px;">\n' +
'<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="background-color:' + COLOR.GRAY_100 + '; border:1px solid ' + COLOR.GRAY_200 + '; border-radius:8px;"><tr><td style="padding:22px 24px;">\n' +
'<div align="center" style="font-family: Arial, sans-serif; font-size:14px; color:' + COLOR.GRAY_500 + '; letter-spacing:0.04em; font-weight:bold; text-transform:uppercase; margin-bottom:6px;">'  + (item.posvenc ? 'Saldo pendiente' : 'Cantidad a pagar') + '</div>\n' +
'<div align="center" style="font-family: Arial, sans-serif; font-size:26px; color:' + COLOR.GRAY_INST + '; font-weight:bold; line-height:1.2;">' + escaparHtml_(totalFmt) + ' <span style="font-size:14px; color:' + COLOR.GRAY_500 + '; font-weight:normal;">' + escaparHtml_(moneda) + '</span></div>\n' +
'</td></tr></table></td></tr>\n' +
// Cuenta
'<tr><td style="padding:0 36px 6px 36px;">\n' +
'<div style="font-family: Arial, sans-serif; font-size:14px; color:#000000; font-weight:bold; letter-spacing:0.05em; text-transform:uppercase; margin-bottom:10px; padding-bottom:8px; border-bottom:2px solid ' + COLOR.YELLOW + ';">Cuenta de depósito</div>\n' +
'<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="font-family: Arial, sans-serif; font-size:14px; margin-bottom:20px; color:#000000;">\n' +
'<tr><td style="font-weight:bold; padding:6px 0; width:30%;">Banco:</td><td>' + BANCO_FIJO + '</td></tr>\n' +
'<tr><td style="font-weight:bold; padding:6px 0;">Beneficiario:</td><td>' + BENEFICIARIO_FIJO + '</td></tr>\n' +
'<tr><td style="font-weight:bold; padding:6px 0; vertical-align:top;">CLABE:</td><td style="font-weight:bold; letter-spacing:0.04em;">' + stp + '</td></tr>\n' +
'</table></td></tr>\n' +
// Horario
'<tr><td style="padding:0 36px 22px 36px;"><p style="font-family: Arial, sans-serif; margin:0; font-size:14px; color:' + COLOR.GRAY_INST + '; line-height:1.55; padding-top:14px; border-top:2px solid ' + COLOR.YELLOW + '; text-align: justify;">' + (item.posvenc ? 'Le pedimos realizar su pago a la brevedad; mientras el saldo siga pendiente, los intereses moratorios pueden aumentar el importe. Si ya realizó su pago, le agradeceremos compartirnos el comprobante para identificarlo.' : 'Es importante realizar su pago en tiempo y forma para mantener su cuenta al corriente y evitar la generación de intereses moratorios y/o comisiones. Considere que la hora límite de recepción de pagos a fin de mes es a las <strong style="color:#000000;">5:00 pm</strong>; los depósitos realizados después de esta hora se aplicarán con fecha del día hábil siguiente.') + '</p></td></tr>\n' +
// Cierre y firma
'<tr><td style="padding:0 36px 15px 36px;"><p style="font-family: Arial, sans-serif; margin:0; font-size:13px; color:' + COLOR.GRAY_INST + '; line-height:1.6; text-align: justify;">' + contactoCli + '</p></td></tr>\n' +
botonContacto_(item, contactoNoreply_()) +
aclaraciones +
'<tr><td style="padding:0 36px 30px 36px;"><p style="font-family: Arial, sans-serif; margin:0 0 6px 0; font-size:13px; color:' + COLOR.GRAY_INST + ';">Atentamente,</p><p style="font-family: Arial, sans-serif; margin:0; font-size:14px; font-weight:bold; color:' + COLOR.GRAY_DARK + ';">' + firma + '</p></td></tr>\n' +
// Pie
'<tr><td style="padding:25px 36px; background-color:#F8F9FA; border-top:1px solid #E9ECEF;">\n' +
'<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%"><tr>\n' +
'<td align="left" valign="middle"><p style="font-family: Arial, sans-serif; margin:0 0 3px 0; font-size:12px; font-weight:bold; color:' + COLOR.GRAY_DARK + ';">Financiera Cualli, S.A.P.I. de C.V. SOFOM E.N.R.</p><div style="font-family: Arial, sans-serif; font-size:10px; font-weight:bold; letter-spacing:0.02em;"><span style="color:#fbb818;">acelerando</span><span style="color:#525352;">oportunidades</span></div></td>\n' +
'<td align="right" valign="middle"><a href="https://cualli.mx" target="_blank" style="font-family: Arial, sans-serif; font-size:12px; color:' + COLOR.GRAY_INST + '; text-decoration:none; font-weight:bold;">cualli.mx</a></td>\n' +
'</tr><tr><td colspan="2" style="padding-top:15px; border-bottom:1px solid #DEE2E6;"></td></tr>\n' +
'<tr><td colspan="2" style="padding-top:12px; text-align: justify;"><p style="font-family: Arial, sans-serif; margin:0 0 8px 0; font-size:10px; color:#868E96; line-height:1.5;">Este mensaje se generó automáticamente con fines informativos. Si usted ya realizó el pago correspondiente, le pedimos hacer caso omiso de este recordatorio.</p><p style="font-family: Arial, sans-serif; margin:0; font-size:10px; color:#868E96; line-height:1.5;">' + escaparHtml_(AVISO_LEGAL) + '</p></td></tr>\n' +
'</table></td></tr>\n' +
'</table>\n</td></tr></table>\n</body></html>';
}

/**
 * Cómo confirma o aclara el cliente. Si el aviso sale como "no responder" no se le puede pedir que conteste
 * ese correo: se le da el correo o teléfono de CONTACTO_CLIENTES_* y, si no hay, no se promete ninguno.
 */
function textoContactoCliente_(html) {
  const tel = cfgStr_('CONTACTO_CLIENTES_TELEFONO', '').trim(), t = html ? escaparHtml_(tel) : tel, c = contactoNoreply_();
  if (!sinRespuesta_()) return 'Agradecemos su confirmación de depósito por este medio. Cualquier duda o aclaración estamos a sus órdenes' + (tel ? ' en el teléfono ' + t : '') + '.';
  if (c.length) return 'Agradecemos enviar su comprobante de depósito, o cualquier duda o aclaración, a: ' + (html ? escaparHtml_(c.join(', ')) : c.join(', ')) + 
    (whatsClientes_() ? ', o por WhatsApp al ' + whatsClientes_().slice(2) : '') + (tel ? '. También puede llamar al ' + t : '') + '. Por favor no responda a este mensaje: sale de una dirección que no recibe correos.';
  if (tel) return 'Esta dirección no recibe respuestas. Para confirmar su depósito o aclarar cualquier duda, comuníquese al ' + t + '.';
  return 'Esta dirección no recibe respuestas. Para cualquier duda o aclaración, comuníquese con su ejecutivo de Financiera Cualli.';
}
/** Correos a los que escribe el cliente cuando el aviso sale de noreply ([] si sí puede responder o no hay correos). */
function contactoNoreply_() { return sinRespuesta_() ? parsearDestinatarios_(cfgStr_('CONTACTO_CLIENTES_CORREO', '') || cfgStr_('REPLY_TO', '')) : []; }

/** WhatsApp para comprobantes: 10 dígitos (se antepone 52) o 12 con el 52. Otra cosa = '' y no aparece. */
function whatsClientes_() {
  const d = cfgStr_('WHATSAPP_CLIENTES', '').replace(/\D/g, '');
  return d.length === 10 ? '52' + d : /^52\d{10}$/.test(d) ? d : '';
}

/** Datos del aviso que ya van escritos en el mensaje del cliente, para saber de cuál habla. */
function datosAviso_(item) {
  const moneda = (item.moneda || 'MXN').toUpperCase();
  return ['Aviso al que me refiero:', 'Cliente: ' + (item.cliente || item.nombreRep1 || ''), 'Línea de crédito: ' + item.linea,
    'Fecha de vencimiento: ' + formatearFechaLarga_(item.fechaPago), 'Cantidad a pagar: ' + formatearMoney_(item.total, moneda) + ' ' + moneda].join('\r\n');
}

/**
 * Botones para escribirle al equipo. Un correo que sale de noreply no admite respuesta (Google ignora el "responder a"),
 * así que el aviso abre un mensaje nuevo, por correo o por WhatsApp, con los datos del aviso ya escritos.
 */
function botonContacto_(item, correos) {
  const wa = whatsClientes_(), datos = datosAviso_(item), botones = [];
  const boton = (url, texto, fondo, color) => '<a href="' + url + '" target="_blank" style="display:inline-block; margin:4px; padding:12px 24px; background-color:' + fondo + '; border-radius:6px; font-family: Arial, sans-serif; font-size:14px; font-weight:bold; color:' + color + '; text-decoration:none;">' + texto + '</a>';
  if (correos.length) {
    const asunto = 'Línea ' + item.linea + ' - ' + (item.cliente || item.nombreRep1 || '') + ' - Vencimiento ' + formatearFechaCorta_(item.fechaPago);
    botones.push(boton('mailto:' + escaparHtml_(correos.join(',')) + '?subject=' + escaparHtml_(encodeURIComponent(asunto)) + '&amp;body=' + escaparHtml_(encodeURIComponent('Adjunto mi comprobante o escribo mi duda:\r\n\r\n\r\n' + datos)), 'Enviar comprobante por correo', COLOR.YELLOW, COLOR.GRAY_DARK));
  }
  if (wa) botones.push(boton('https://wa.me/' + wa + '?text=' + escaparHtml_(encodeURIComponent('Hola, envío mi comprobante o una duda.\r\n\r\n' + datos)), 'Enviar por WhatsApp', COLOR.GRAY_DARK, '#ffffff'));
  return botones.length ? '<tr><td align="center" style="padding:0 32px 18px 32px;">' + botones.join(' ') + '</td></tr>\n' : '';
}

// ─── TEXTO PLANO ───────────────────────────────────────────────────────────

function construirTextoPlano_(item, fechaLarga, moneda, esVispera, montoAnterior) {
  const nombre = item.cliente || item.nombreRep1 || '';
  const lineas = [
    item.posvenc ? 'PAGO PENDIENTE' : esVispera ? 'RECORDATORIO DE PAGO' : 'AVISO DE PAGO', '',
    'Estimado Cliente: ' + nombre, '',
    item.posvenc ? 'A la fecha no hemos identificado el pago de su línea de crédito No. ' + item.linea + ' correspondiente al ' + fechaLarga + '. Este es el saldo pendiente de su línea al ' + formatearFechaLarga_(item.corte) + '.' :
    (esVispera ? 'Le enviamos un segundo recordatorio: el próximo ' : 'Por medio del presente le recordamos que el próximo ') + fechaLarga +
      ' le corresponde realizar el pago de su línea de crédito No. ' + item.linea + ', por el importe que se detalla a continuación.', ''
  ];
  if (item.plantilla === 'B') lineas.push('Su línea presenta saldos vencidos; el importe incluye lo vencido y los intereses moratorios calculados a la fecha de pago.', '');
  if (montoAnterior !== null) lineas.push('El importe se actualizó respecto del aviso anterior (' + formatearMoney_(montoAnterior, moneda) + ') por movimientos aplicados en su cuenta.', '');
  lineas.push((item.posvenc ? 'Saldo pendiente: ' : 'Cantidad a pagar: ') + formatearMoney_(item.total, moneda) + ' ' + moneda);
  lineas.push('', 'Cuenta de depósito:', '  Banco: ' + BANCO_FIJO, '  Beneficiario: ' + BENEFICIARIO_FIJO, '  CLABE: ' + (item.cuentaSTP || '—'), '',
    item.posvenc ? 'Le pedimos realizar su pago a la brevedad; mientras el saldo siga pendiente, los intereses moratorios pueden aumentar el importe. Si ya realizó su pago, le agradeceremos compartirnos el comprobante para identificarlo.' : 'Es importante realizar su pago en tiempo y forma para evitar la generación de intereses moratorios y/o comisiones. La hora límite de recepción de pagos a fin de mes es las 5:00 pm; los depósitos posteriores se aplican con fecha del día hábil siguiente.', '',
    textoContactoCliente_(false), '');
  const contacto = cfgStr_('CONTACTO_ACLARACIONES', '').trim();
  if (contacto) lineas.push('Aclaraciones o quejas: ' + contacto, '');
  lineas.push('Atentamente,', cfgStr_('FIRMA_NOMBRE', 'Karelia Monroy'), '--', 'Financiera Cualli SAPI de CV SOFOM ENR', 'cualli.mx', '',
    'Este mensaje se generó automáticamente con fines informativos. Si usted ya realizó el pago correspondiente, le pedimos hacer caso omiso de este recordatorio.', '',
    'AVISO LEGAL: ' + AVISO_LEGAL);
  return lineas.join('\n');
}

// ─── HELPERS ───────────────────────────────────────────────────────────────

function escaparHtml_(s) {
  if (s === null || s === undefined) return '';
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#039;');
}

/** Formato $1,234.56 sin depender del idioma del servidor. */
function formatearMoney_(n, moneda) {
  const v = Number(n) || 0;
  const neg = v < 0;
  const partes = Math.abs(v).toFixed(2).split('.');
  const miles = partes[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return (neg ? '-' : '') + (moneda === 'USD' ? 'US$' : '$') + miles + '.' + partes[1];
}

const MESES_CORTO = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
const MESES_LARGO = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const DIAS_LARGO = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];

function formatearFechaCorta_(k) { return k.slice(8, 10) + '-' + MESES_CORTO[Number(k.slice(5, 7)) - 1] + '-' + k.slice(0, 4); }
function formatearFechaLarga_(k) {
  const dia = DIAS_LARGO[dow_(k)];
  return dia.charAt(0).toUpperCase() + dia.slice(1) + ' ' + Number(k.slice(8, 10)) + ' de ' + MESES_LARGO[Number(k.slice(5, 7)) - 1] + ' de ' + k.slice(0, 4);
}
