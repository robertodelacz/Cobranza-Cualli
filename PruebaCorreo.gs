/**
 * ═══════════════════════════════════════════════════════════════════════════
 *  COBRANZA PREVENTIVA v2 — PruebaCorreo.gs
 *  Probar cómo se ve el aviso (textos, logo, color) sin tocar a los clientes.
 * ═══════════════════════════════════════════════════════════════════════════
 *
 *  Reglas:
 *   · Solo se puede mandar a correos del mismo dominio de quien prueba: nunca a un cliente.
 *   · No se anota en la Bitácora, no cuenta como aviso y no depende del modo prueba.
 *   · Lo que se cambia aquí vale solo para la prueba; los avisos reales no cambian.
 *   · El correo se arma con la misma función de los avisos (construirCorreo_) y sale con el mismo
 *     remitente y las mismas respuestas, para que la prueba sea fiel.
 */

const PRUEBA_TIPOS = ['PREVENTIVO', 'VISPERA'];

function itemDePrueba_(p) {
  const tipo = PRUEBA_TIPOS.indexOf(p.tipo) >= 0 ? p.tipo : 'PREVENTIVO';
  let base = { linea: '000000', cliente: 'CLIENTE DE EJEMPLO, S.A. DE C.V.', moneda: 'MXN', total: 12345.67, cuentaSTP: '000000000000000000',
    fechaPago: siguienteHabil_(addDays_(hoyKey_(), tipo === 'VISPERA' ? 1 : 5)), plantilla: p.conVencido ? 'B' : 'A' };
  if (p.key) {
    const calc = calcularCola_(); if (!calc.ok) throw new Error(calc.error);
    const i = calc.items.find(x => x.key === String(p.key));
    if (!i) throw new Error('Ese aviso ya no está en los reportes cargados. Elige otro.');
    base = { linea: i.linea, cliente: i.cliente, nombreRep1: i.nombreRep1, moneda: i.moneda, total: i.total, cuentaSTP: i.cuentaSTP, fechaPago: i.fechaPago, plantilla: i.plantilla };
  }
  base.accion = tipo; base.destinatarios = [];          // sin el correo del cliente: aquí no hace falta y así no puede usarse
  return base;
}

/** Texto editable de un párrafo: las negritas van entre asteriscos. */
function textoDeParrafo_(html) {
  return String(html).replace(/<strong\b[^>]*>([\s\S]*?)<\/strong>/g, '*$1*').replace(/<[^>]+>/g, '')
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#0?39;/g, "'").replace(/&amp;/g, '&').trim();
}
function parrafoDeTexto_(texto) {
  return escaparHtml_(texto).replace(/\*([^*\n]+)\*/g, '<strong style="color:' + COLOR.GRAY_DARK + ';">$1</strong>').replace(/\r?\n/g, '<br>');
}

/** Arma el correo con los cambios de la prueba. p = { tipo, conVencido, key, titulo, logo, color, textos: { molde: texto } }. */
function armarCorreoPrueba_(p) {
  p = p || {};
  const limpio = (v, n) => String(v === null || v === undefined ? '' : v).trim().slice(0, n);
  const color = limpio(p.color, 7), logo = limpio(p.logo, 500), titulo = limpio(p.titulo, 80), textos = p.textos && typeof p.textos === 'object' ? p.textos : {};
  if (color && !/^#[0-9a-f]{6}$/i.test(color)) throw new Error('El color debe ser como #FDB913.');
  if (logo && !/^https:\/\/[^\s"'<>]+$/i.test(logo)) throw new Error('El logo debe ser un enlace que empiece con https://');
  const mail = construirCorreo_(itemDePrueba_(p), {});
  let html = mail.html, tituloBase = '';
  const bloques = [];
  html = html.replace(/(<p\b[^>]*>)([\s\S]*?)(<\/p>)/g, (todo, abre, dentro, cierra) => {
    const original = textoDeParrafo_(dentro), valores = [];
    // molde: el párrafo con {1}, {2}… en lugar de la fecha, la línea o el nombre; así un cambio sirve para cualquier cliente
    const molde = original.replace(/\*([^*]+)\*/g, (x, v) => { valores.push(v); return '{' + valores.length + '}'; });
    const cambiado = Object.prototype.hasOwnProperty.call(textos, molde);
    const texto = cambiado ? limpio(textos[molde], 2000).replace(/\{(\d+)\}/g, (x, n) => valores[n - 1] === undefined ? '' : '*' + valores[n - 1] + '*') : original;
    bloques.push({ molde: molde, valores: valores, original: original, texto: texto });
    return cambiado && texto !== original ? abre + parrafoDeTexto_(texto) + cierra : todo;
  });
  html = html.replace(/(font-size:26px; line-height:1\.15;[^>]*>)([^<]*)(<\/div>)/, (t, a, b, c) => { tituloBase = b; return a + (titulo ? escaparHtml_(titulo) : b) + c; });
  if (logo) html = html.split(LOGO_URL).join(escaparHtml_(logo));
  if (color) html = html.replace(new RegExp(COLOR.YELLOW + '|#fbb818', 'gi'), color);
  return { asunto: '[PRUEBA] ' + mail.asunto, html: html, htmlVista: htmlParaVista_(html), imagenes: mail.imagenes, bloques: bloques, titulo: tituloBase };
}

/** Solo correos internos: del mismo dominio que quien hace la prueba. */
function destinosPrueba_(raw) {
  const yo = String(usuarioActual_().email || '').toLowerCase(), dom = yo.split('@')[1] || '';
  if (!dom) return { error: 'No pude identificar tu cuenta para saber a qué correos se puede mandar la prueba.' };
  const lista = parsearDestinatarios_(raw).map(x => x.toLowerCase()), partes = String(raw || '').split(/[,;\s]+/).filter(Boolean);
  if (!lista.length || lista.length !== new Set(partes.map(x => x.toLowerCase())).size) return { error: 'Revisa los correos: escríbelos completos y sepáralos con coma.' };
  const fuera = lista.filter(x => x.split('@')[1] !== dom);
  if (fuera.length) return { error: 'Las pruebas solo se mandan a correos @' + dom + '. Quita ' + fuera[0] + '.' };
  if (lista.length > 5) return { error: 'Pon como máximo 5 correos.' };
  return { lista: lista };
}

function opcionesPruebaCorreo() {
  return envolver_(() => {
    requerir_('config');
    const calc = calcularCola_();
    return { ok: true, yo: usuarioActual_().email, colorBase: COLOR.YELLOW, logoBase: LOGO_URL, asuntoNoreply: sinRespuesta_(), responden: respuestasA_(),
      avisos: calc.ok ? calc.items.map(i => ({ key: i.key, linea: i.linea, cliente: i.cliente, fechaPago: i.fechaPago })).sort((a, b) => a.cliente < b.cliente ? -1 : a.cliente > b.cliente ? 1 : a.fechaPago < b.fechaPago ? -1 : 1) : [] };
  });
}
function verPruebaCorreo(p) {
  return envolver_(() => { requerir_('config'); const m = armarCorreoPrueba_(p); return { ok: true, asunto: m.asunto, html: m.htmlVista, bloques: m.bloques, titulo: m.titulo }; });
}
function enviarPruebaCorreo(p, para) {
  return envolver_(() => {
    requerir_('config');
    const d = destinosPrueba_(para); if (d.error) return { ok: false, error: d.error, campo: 'para' };
    const m = armarCorreoPrueba_(p);
    const adv = { htmlBody: m.html, inlineImages: m.imagenes, name: cfgStr_('REMITENTE_NOMBRE', 'Cobranza Cualli') };
    if (sinRespuesta_()) { adv.noReply = true; if (respuestasA_()) adv.replyTo = respuestasA_(); } else adv.replyTo = replyTo_();
    const plano = m.bloques.map(b => b.texto.replace(/\*/g, '')).join('\n\n');
    MailApp.sendEmail(d.lista.join(','), asuntoCodificado_(m.asunto), plano, adv);
    return { ok: true, para: d.lista };
  });
}
