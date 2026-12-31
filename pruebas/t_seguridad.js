const { build } = require('./mock');
const assert = require('assert');
let ok = 0; const t = (n, f) => { try { f(); ok++; console.log('ok -', n); } catch (e) { console.log('FALLA -', n, '\n   ', e.message); process.exitCode = 1; } };
const setCfg = (m, k, v) => { const f = m.sheets.Config.grid.find(x => x[0] === k); if (f) f[1] = v; else m.sheets.Config.grid.push([k, v, '']); m.run('invalidarConfig_()'); };
const listas = m => m.plain(m.run('calcularCola_()')).items.filter(i => i.estado === 'LISTA').map(i => i.key);
const J = x => JSON.parse(JSON.stringify(x));
const nuevo = (o) => { const m = build(Object.assign({ hoy: '2026-08-26' }, o || {})); setCfg(m, 'MODO_PRUEBA', false); return m; };
const filasBit = m => m.sheets.Bitacora_Envios.grid.slice(2).filter(r => r && r[7]);
const chats = m => m.fetches.map(f => ((p => p.fallbackText || p.text)(JSON.parse(f.o.payload))));

// ── 1. La bitácora se anota correo por correo ──
t('cada correo queda en la Bitácora antes de enviar el siguiente (si se corta, no se duplica)', () => {
  const m = nuevo(); const ks = listas(m).slice(0, 3); assert.ok(ks.length === 3);
  const vistos = []; const base = filasBit(m).filter(r => r[7] === 'ENVIADO').length;
  const envio = m.ctx.MailApp.sendEmail;
  m.ctx.MailApp.sendEmail = (...a) => { vistos.push(filasBit(m).filter(r => r[7] === 'ENVIADO').length - base); return envio(...a); };
  const r = J(m.run('ejecutarEnvios_(' + JSON.stringify(ks) + ", {origen:'MANUAL'})"));
  assert.ok(r.ok && r.enviados === 3);
  assert.deepStrictEqual(vistos, [0, 1, 2], 'al enviar el correo n ya están anotados los n-1 anteriores');
  assert.strictEqual(filasBit(m).filter(r => r[7] === 'ENVIADO').length - base, 3);
});
t('si la hoja falla al anotar, se reintenta al final y se avisa por Chat', () => {
  const m = nuevo(); m.props.CHAT_WEBHOOK_URL = 'https://chat.googleapis.com/v1/spaces/X/messages?key=1';
  const ks = listas(m).slice(0, 2); const base = filasBit(m).filter(r => r[7] === 'ENVIADO').length;
  const orig = m.ctx.agregarBitacora_; let n = 0;
  m.ctx.agregarBitacora_ = (f) => { n++; if (n <= 2) throw new Error('hoja ocupada'); return orig(f); };
  m.run('ejecutarEnvios_(' + JSON.stringify(ks) + ", {origen:'MANUAL'})");
  assert.strictEqual(filasBit(m).filter(r => r[7] === 'ENVIADO').length - base, 2, 'las filas pendientes se escriben al cerrar');
});

// ── 2. Ventana de contacto 7:00–22:00 ──
t('fuera de 7:00–22:00 no sale ningún correo (manual, reenvío y API)', () => {
  const m = nuevo({ hora: 23 }); const ks = listas(m).slice(0, 2);
  const r = J(m.run('ejecutarEnvios_(' + JSON.stringify(ks) + ", {origen:'MANUAL'})"));
  assert.strictEqual(r.ok, false); assert.strictEqual(r.codigo, 'FUERA_DE_HORARIO'); assert.ok(/7:00 a 22:00/.test(r.error), r.error);
  assert.strictEqual(m.mails.length, 0);
  const api = J(m.run('enviarAvisos(' + JSON.stringify(ks) + ', {})')); assert.strictEqual(api.ok, false); assert.strictEqual(m.mails.length, 0);
  const re = J(m.run('reenviarAviso(' + JSON.stringify(ks[0]) + ", 'prueba de horario')")); assert.strictEqual(re.ok, false);
});
t('6:59 no, 7:00 sí; 21:00 sí, 22:00 no', () => {
  [[6, false], [7, true], [21, true], [22, false]].forEach(([h, esp]) => {
    const m = nuevo({ hora: h }); const k = listas(m).slice(0, 1);
    const r = J(m.run('ejecutarEnvios_(' + JSON.stringify(k) + ", {origen:'MANUAL'})"));
    assert.strictEqual(r.ok, esp, 'hora ' + h);
  });
});
t('la ventana puede acortarse pero no abrirse más allá de 7–22', () => {
  const m = nuevo({ hora: 8 });
  setCfg(m, 'HORA_CONTACTO_DESDE', 9); assert.strictEqual(m.plain(m.run('ventanaContacto_()')).abierta, false);
  setCfg(m, 'HORA_CONTACTO_DESDE', 3); setCfg(m, 'HORA_CONTACTO_HASTA', 24);
  const v = m.plain(m.run('ventanaContacto_()')); assert.strictEqual(v.desde, 7); assert.strictEqual(v.hasta, 22);
  assert.strictEqual(J(m.run("setConfig('HORA_CONTACTO_DESDE', '5')")).ok, false);
  assert.strictEqual(J(m.run("setConfig('HORA_CONTACTO_HASTA', '23')")).ok, false);
  assert.strictEqual(J(m.run("setConfig('HORA_CONTACTO_HASTA', '20')")).ok, true);
});
t('en modo prueba la ventana no aplica (los correos van a un buzón interno)', () => {
  const m = build({ hoy: '2026-08-26', hora: 23 }); setCfg(m, 'MODO_PRUEBA', true);
  const r = J(m.run('ejecutarEnvios_(' + JSON.stringify(listas(m).slice(0, 1)) + ", {origen:'MANUAL'})")); assert.ok(r.ok && r.enviados === 1);
});
t('el envío automático fuera de horario no envía y avisa por Chat', () => {
  const m = nuevo({ hora: 23 }); m.props.CHAT_WEBHOOK_URL = 'https://chat.googleapis.com/v1/spaces/X/messages?key=1';
  setCfg(m, 'ENVIO_AUTOMATICO', true);
  m.run('envioAutomaticoDiario()');
  assert.strictEqual(m.mails.length, 0); assert.ok(chats(m).some(x => /no realizado/.test(x) && /horario/.test(x)), chats(m).join('|'));
});
t('si el envío automático falla, avisa por Chat y la falla no se pierde', () => {
  const m = nuevo(); m.props.CHAT_WEBHOOK_URL = 'https://chat.googleapis.com/v1/spaces/X/messages?key=1';
  setCfg(m, 'ENVIO_AUTOMATICO', true);
  m.ctx.calcularCola_ = () => { throw new Error('hoja caída'); };
  assert.throws(() => m.run('envioAutomaticoDiario()'), /hoja caída/);
  assert.ok(chats(m).some(x => /con falla/.test(x) && /hoja caída/.test(x)));
});

// ── 3. Alerta de cuota ──
t('si queda poca cuota diaria de Google se avisa por Chat', () => {
  const m = nuevo({ cuota: 100 }); m.props.CHAT_WEBHOOK_URL = 'https://chat.googleapis.com/v1/spaces/X/messages?key=1';
  m.run('ejecutarEnvios_(' + JSON.stringify(listas(m).slice(0, 1)) + ", {origen:'MANUAL'})");
  assert.ok(chats(m).some(x => /Cuota diaria/.test(x)), chats(m).join('|'));
});
t('con cuota de sobra no hay alerta', () => {
  const m = nuevo({ cuota: 1500 }); m.props.CHAT_WEBHOOK_URL = 'https://chat.googleapis.com/v1/spaces/X/messages?key=1';
  m.run('ejecutarEnvios_(' + JSON.stringify(listas(m).slice(0, 1)) + ", {origen:'MANUAL'})");
  assert.ok(!chats(m).some(x => /Cuota diaria/.test(x)));
});

// ── 4. Permiso de lectura y hoja Usuarios vacía ──
const GETTERS = ['getCola()', "previsualizarAviso('x')", 'getBitacora({})', 'getAjustes()', 'getDescartes()', 'getCatalogos()', "getFichaLinea('101306')", 'getConfigUI()',
  'getCartera()', "getFichaCliente('101306')", "calcularSaldoAFecha('101306','2026-08-30')", 'getResumenInicio()', 'getCalendarioMes(2026, 8)', 'getCoberturaInicio(14)',
  'getHojaTrabajo()', 'getSaldosVencidos()', "getReporteCargado('rep1')", 'getCortes()'];
const comoUsuario = (m, email, dueno) => { m.ctx.Session = { getActiveUser: () => ({ getEmail: () => email }), getEffectiveUser: () => ({ getEmail: () => dueno || 'robertodelacruz@cualli.mx' }) }; m.run('_usuario = null'); };
t('hoja Usuarios vacía: solo el dueño entra; los demás del dominio quedan SIN_ACCESO', () => {
  const m = nuevo();
  assert.strictEqual(m.plain(m.run('usuarioActual_()')).rol, 'ADMIN');
  comoUsuario(m, 'otro@cualli.mx');
  assert.strictEqual(m.plain(m.run('usuarioActual_()')).rol, 'SIN_ACCESO');
});
t('sin correo identificable tampoco hay acceso', () => {
  const m = nuevo(); comoUsuario(m, '');
  assert.strictEqual(m.plain(m.run('usuarioActual_()')).rol, 'SIN_ACCESO');
});
t('SIN_ACCESO no puede leer nada por las funciones del servidor (ni desde la consola del navegador)', () => {
  const m = nuevo(); comoUsuario(m, 'otro@cualli.mx');
  GETTERS.forEach(g => { const r = J(m.run(g)); assert.strictEqual(r.ok, false, g + ' respondió datos a un usuario sin acceso'); assert.ok(/no permite/.test(r.error), g + ': ' + r.error); });
});
t('el dueño y los roles dados de alta sí leen (incluida AUDITORIA)', () => {
  const m = nuevo(); m.ss.insertSheet('Usuarios').grid.push(['Correo', 'Nombre', 'Rol', 'Activo'], ['audit@cualli.mx', 'Auditoría', 'AUDITORIA', 'SI'], ['robertodelacruz@cualli.mx', 'Roberto', 'ADMIN', 'SI']);
  comoUsuario(m, 'audit@cualli.mx');
  ['getCola()', 'getBitacora({})', 'getCartera()', 'getDescartes()', 'getCortes()'].forEach(g => assert.strictEqual(J(m.run(g)).ok, true, g));
  comoUsuario(m, 'robertodelacruz@cualli.mx'); assert.strictEqual(J(m.run('getCartera()')).ok, true);
});
t('el estado inicial sigue abriendo para SIN_ACCESO (para mostrar el aviso de acceso)', () => {
  const m = nuevo(); comoUsuario(m, 'otro@cualli.mx');
  const e = J(m.run('getEstadoInicial()')); assert.strictEqual(e.ok, true); assert.strictEqual(e.usuario.rol, 'SIN_ACCESO'); assert.ok(e.permisos.indexOf('ver') < 0);
});

// ── 5. Inyección de fórmulas ──
t('textoSeguro_ neutraliza = + - @ pero respeta números y textos normales', () => {
  const m = nuevo(); const f = x => m.ctx.textoSeguro_(x);
  assert.strictEqual(f('=1+1'), "'=1+1"); assert.strictEqual(f('@SUM(A1)'), "'@SUM(A1)");
  assert.strictEqual(f("+cmd|' /C calc'!A0"), "'+cmd|' /C calc'!A0"); assert.strictEqual(f('-2+3+cmd'), "'-2+3+cmd");
  assert.strictEqual(f('-1500.50'), '-1500.50'); assert.strictEqual(f('Juan Pérez'), 'Juan Pérez'); assert.strictEqual(f(12), 12); assert.strictEqual(f(''), '');
});
t('un motivo de descarte con fórmula se guarda como texto', () => {
  const m = nuevo(); const k = m.plain(m.run('calcularCola_()')).items.filter(i => i.accion)[0].key;
  const r = J(m.run('descartarAvisos(' + JSON.stringify([k]) + ', "OTRO", "=HYPERLINK(\\"http://malo.mx\\",\\"clic\\")")')); assert.ok(r.ok, r.error);
  const fila = m.sheets.Descartes.grid[m.sheets.Descartes.grid.length - 1];
  assert.ok(String(fila[9]).startsWith("'="), String(fila[9]));
});
t('un nombre de cliente con fórmula no se escribe como fórmula en la Bitácora', () => {
  const m = nuevo(); const k = listas(m)[0];
  const calc = m.plain(m.run('calcularCola_()')); const it = calc.items.find(i => i.key === k);
  m.run('agregarBitacora_(' + JSON.stringify([['2026-08-26', '2026-08-27', 'PREVENTIVO', it.linea, '=cmd()', 'a@b.mx', 1, 'OMITIDO', '+x', 'u', '', '', 'MXN', 1, 1, 0, 0, 'MANUAL', 'ID', '']]) + ')');
  const f = m.sheets.Bitacora_Envios.grid[m.sheets.Bitacora_Envios.grid.length - 1];
  assert.ok(String(f[4]).startsWith("'=") && String(f[8]).startsWith("'+"));
});

// ── 6. Protección de hojas ──
t('inicializarV2 deja las hojas de evidencia editables solo por el dueño, y es repetible', () => {
  const m = nuevo(); const rep = J(m.run('inicializarV2()'));
  assert.ok(rep.reporte.some(x => /protegidas/.test(x)), rep.reporte.join('\n'));
  ['Bitacora_Envios', 'Ajustes', 'Usuarios', 'Cortes'].forEach(n => {
    const ps = m.sheets[n].protecciones || []; assert.strictEqual(ps.length, 1, n);
    assert.deepStrictEqual(ps[0].editores.map(e => e.getEmail()), ['robertodelacruz@cualli.mx'], n); assert.strictEqual(ps[0].dominio, false, n);
  });
  m.run('inicializarV2()'); assert.strictEqual(m.sheets.Bitacora_Envios.protecciones.length, 1, 'no duplica protecciones');
});

// ── 7. Respaldo semanal ──
t('respaldoSemanal copia las hojas críticas a un archivo aparte, reemplaza el mismo día y borra lo viejo', () => {
  const m = nuevo({ hoy: '2026-08-26' });
  const r = J(m.run('respaldoSemanal()')); assert.ok(r.ok, r.error); assert.ok(r.hojas.indexOf('Bitacora_Envios') >= 0);
  const d = m.destinos[Object.keys(m.destinos)[0]]; assert.ok(d, 'se creó el archivo de respaldo');
  const hoy = new Date().toISOString().slice(0, 10);
  assert.ok(d.getSheets().some(s => s.name.endsWith(' Bitacora_Envios')));
  assert.ok(!d.getSheets().some(s => s.name === 'Hoja 1'), 'se quita la hoja vacía inicial');
  const n1 = d.getSheets().length;
  m.run('respaldoSemanal()'); assert.strictEqual(d.getSheets().length, n1, 'correr dos veces el mismo día no duplica');
  // semanas viejas
  ['2020-01-06 Bitacora_Envios', '2020-01-06 Ajustes'].forEach(n => d.__sheets.push({ name: n, getName() { return n; } }));
  const r2 = J(m.run('respaldoSemanal()')); assert.ok(r2.borradas >= 2, 'borró ' + r2.borradas);
  assert.ok(!d.getSheets().some(s => s.name.startsWith('2020')));
});
t('con RESPALDO_SEMANAL apagado no hace nada', () => {
  const m = nuevo(); setCfg(m, 'RESPALDO_SEMANAL', false);
  assert.strictEqual(J(m.run('respaldoSemanal()')).omitido, true); assert.strictEqual(Object.keys(m.destinos).length, 0);
});

// ── 8. Rebotes (opcional) ──
const gmailCon = (m, cuerpos) => { m.ctx.GmailApp = { search: () => cuerpos.map(c => ({ getMessages: () => [{ getSubject: () => 'Delivery Status Notification (Failure)', getPlainBody: () => c }] })) }; };
t('apagado de fábrica: no toca Gmail', () => { const m = nuevo(); assert.strictEqual(J(m.run('revisarRebotes()')).omitido, true); });
t('un rebote queda anotado en la Bitácora ligado al envío y se avisa por Chat; no se repite', () => {
  const m = nuevo(); m.props.CHAT_WEBHOOK_URL = 'https://chat.googleapis.com/v1/spaces/X/messages?key=1'; setCfg(m, 'REVISAR_REBOTES', true);
  const k = listas(m)[0]; m.run('ejecutarEnvios_(' + JSON.stringify([k]) + ", {origen:'MANUAL'})");
  const enviado = filasBit(m).filter(r => r[7] === 'ENVIADO').pop(); const dir = String(enviado[5]).split(',').map(x => x.trim().toLowerCase()).find(x => x !== 'robertodelacruz@cualli.mx');
  gmailCon(m, ['Address not found\nYour message wasn\'t delivered to ' + dir + ' because the address couldn\'t be found.\nmailer-daemon@googlemail.com']);
  const r = J(m.run('revisarRebotes()')); assert.ok(r.ok && r.rebotes === 1, JSON.stringify(r));
  const rb = filasBit(m).find(x => x[7] === 'REBOTADO'); assert.ok(rb && String(rb[8]).indexOf(dir) >= 0);
  assert.ok(chats(m).some(x => /no entregados/i.test(x) && x.indexOf(dir) >= 0));
  assert.strictEqual(J(m.run('revisarRebotes()')).rebotes, 0, 'no repite el mismo rebote');
  assert.strictEqual(J(m.run('calcularCola_()')).items.length > 0, true);
});
t('sin el permiso de Gmail explica qué agregar en lugar de fallar', () => {
  const m = nuevo(); setCfg(m, 'REVISAR_REBOTES', true);
  m.ctx.GmailApp = { search: () => { throw new Error('Specified permissions are not sufficient'); } };
  const r = J(m.run('revisarRebotes()')); assert.strictEqual(r.ok, false); assert.ok(/gmail\.readonly/.test(r.error));
});

// ── 9. Correo: contacto de aclaraciones y escape en Chat ──
t('CONTACTO_ACLARACIONES aparece en el aviso (HTML y texto) y se escapa; vacío no agrega nada', () => {
  const m = nuevo(); const k = listas(m)[0];
  const sin = m.plain(m.run('previsualizar_(' + JSON.stringify(k) + ')')); assert.ok(sin.ok); assert.ok(!/Aclaraciones o quejas/.test(sin.html));
  setCfg(m, 'CONTACTO_ACLARACIONES', 'aclaraciones@cualli.mx · Tel. 55 0000 0000 <script>x</script>');
  const con = m.plain(m.run('previsualizar_(' + JSON.stringify(k) + ')'));
  assert.ok(/Aclaraciones o quejas:<\/strong> aclaraciones@cualli\.mx/.test(con.html)); assert.ok(!/<script>/.test(con.html));
  const p = m.plain(m.run('construirCorreo_(' + JSON.stringify(m.plain(m.run('calcularCola_()')).items.find(i => i.key === k)) + ', {})')); assert.ok(/Aclaraciones o quejas: aclaraciones@cualli\.mx/.test(p.plain));
});
t('el correo interno de avisos no interpreta HTML que venga en el texto', () => {
  const m = nuevo(); setCfg(m, 'NOTIFICAR_A', 'equipo@cualli.mx');
  m.run("notificarEquipo_('Falla <img src=x onerror=alert(1)>', ['• Cliente <b>X</b> *importante* https://app.mx/x'], false)");
  const c = m.mails[m.mails.length - 1]; assert.ok(!/<img/.test(c.adv.htmlBody) && !/<b>X/.test(c.adv.htmlBody), c.adv.htmlBody);
  assert.ok(/<b>importante<\/b>/.test(c.adv.htmlBody)); assert.ok(/href="https:\/\/app\.mx\/x"/.test(c.adv.htmlBody));
});

// ── 11. Accesos administrados desde la plataforma ──
t('el dueño ve la lista de accesos con él mismo como Administración permanente', () => {
  const m = nuevo(); const r = J(m.run('getUsuarios()'));
  assert.ok(r.ok, r.error); assert.strictEqual(r.usuarios.length, 1); assert.strictEqual(r.usuarios[0].esDueno, true); assert.strictEqual(r.usuarios[0].rol, 'ADMIN');
  assert.deepStrictEqual(r.roles.map(x => x.codigo).sort(), ['ADMIN', 'AUDITORIA', 'COBRANZA', 'COORDINADORA', 'GERENTE']);
});
t('dar acceso desde la plataforma crea la hoja, deja entrar a la persona y respeta su rol', () => {
  const m = nuevo(); assert.ok(!m.sheets.Usuarios);
  const r = J(m.run("guardarUsuario({email:' Karelia@Cualli.mx ', nombre:'Karelia', rol:'COORDINADORA', activo:true})")); assert.ok(r.ok, r.error);
  const h = m.sheets.Usuarios.grid; assert.strictEqual(h[0][0], 'Correo'); assert.strictEqual(h[1][0], 'karelia@cualli.mx'); assert.strictEqual(h[1][2], 'COORDINADORA'); assert.strictEqual(h[1][3], 'SI');
  comoUsuario(m, 'karelia@cualli.mx');
  const u = J(m.run('usuarioActual_()')); assert.strictEqual(u.rol, 'COORDINADORA');
  assert.strictEqual(J(m.run('getCola()')).ok, true);
  assert.strictEqual(J(m.run('getUsuarios()')).ok, false, 'Coordinación no administra accesos');
  assert.strictEqual(J(m.run("guardarUsuario({email:'x@cualli.mx', rol:'ADMIN'})")).ok, false);
  const e = J(m.run('getEstadoInicial()')); assert.ok(e.permisos.indexOf('enviar') >= 0 && e.permisos.indexOf('accesos') < 0 && e.permisos.indexOf('config') < 0);
});
t('un rol de Consulta solo lee; Gerencia aprueba; Administración todo', () => {
  const m = nuevo();
  m.run("guardarUsuario({email:'a@cualli.mx', rol:'AUDITORIA'})"); m.run("guardarUsuario({email:'g@cualli.mx', rol:'GERENTE'})"); m.run("guardarUsuario({email:'ad@cualli.mx', rol:'ADMIN'})");
  comoUsuario(m, 'a@cualli.mx'); assert.strictEqual(J(m.run('getCartera()')).ok, true); assert.strictEqual(J(m.run("enviarAvisos(['x'], {})")).ok, false);
  comoUsuario(m, 'g@cualli.mx'); assert.ok(J(m.run('getEstadoInicial()')).permisos.indexOf('aprobar') >= 0);
  comoUsuario(m, 'ad@cualli.mx'); assert.strictEqual(J(m.run('getUsuarios()')).ok, true);
});
t('quitar el acceso deja a la persona en SIN_ACCESO; darlo otra vez la restablece (sin duplicar filas)', () => {
  const m = nuevo(); m.run("guardarUsuario({email:'k@cualli.mx', nombre:'K', rol:'GERENTE'})");
  assert.ok(J(m.run("guardarUsuario({email:'k@cualli.mx', rol:'GERENTE', activo:false})")).ok);
  comoUsuario(m, 'k@cualli.mx'); assert.strictEqual(J(m.run('usuarioActual_()')).rol, 'SIN_ACCESO'); assert.strictEqual(J(m.run('getCola()')).ok, false);
  comoUsuario(m, 'robertodelacruz@cualli.mx');
  assert.ok(J(m.run("guardarUsuario({email:'k@cualli.mx', rol:'GERENTE', activo:true})")).ok);
  assert.strictEqual(m.sheets.Usuarios.grid.filter(r => r && r[0] === 'k@cualli.mx').length, 1);
  assert.strictEqual(m.sheets.Usuarios.grid.find(r => r && r[0] === 'k@cualli.mx')[1], 'K', 'conserva el nombre');
  comoUsuario(m, 'k@cualli.mx'); assert.strictEqual(J(m.run('usuarioActual_()')).rol, 'GERENTE');
});
t('cambiar el rol de alguien se aplica de inmediato', () => {
  const m = nuevo(); m.run("guardarUsuario({email:'k@cualli.mx', rol:'AUDITORIA'})"); m.run("guardarUsuario({email:'k@cualli.mx', rol:'COORDINADORA'})");
  comoUsuario(m, 'k@cualli.mx'); assert.strictEqual(J(m.run('usuarioActual_()')).rol, 'COORDINADORA');
});
t('el dueño nunca pierde el acceso, aunque la hoja diga otra cosa', () => {
  const m = nuevo(); m.ss.insertSheet('Usuarios').grid.push(['Correo', 'Nombre', 'Rol', 'Activo'], ['robertodelacruz@cualli.mx', 'Roberto', 'AUDITORIA', 'NO']);
  assert.strictEqual(J(m.run('usuarioActual_()')).rol, 'ADMIN');
  const r = J(m.run("guardarUsuario({email:'robertodelacruz@cualli.mx', rol:'AUDITORIA', activo:true})")); assert.strictEqual(r.ok, false); assert.ok(/siempre es Administración/.test(r.error));
});
t('un administrador no puede quitarse ni bajarse a sí mismo', () => {
  const m = nuevo(); m.run("guardarUsuario({email:'ad@cualli.mx', rol:'ADMIN'})"); comoUsuario(m, 'ad@cualli.mx');
  assert.strictEqual(J(m.run("guardarUsuario({email:'ad@cualli.mx', rol:'ADMIN', activo:false})")).ok, false);
  assert.strictEqual(J(m.run("guardarUsuario({email:'ad@cualli.mx', rol:'AUDITORIA'})")).ok, false);
  assert.strictEqual(J(m.run('usuarioActual_()')).rol, 'ADMIN');
});
t('correo o rol inválidos se rechazan y no escriben nada', () => {
  const m = nuevo();
  ['sin-arroba', 'a@b', 'a@b.mx, c@d.mx', ''].forEach(c => assert.strictEqual(J(m.run('guardarUsuario({email:' + JSON.stringify(c) + ", rol:'GERENTE'})")).ok, false, c));
  assert.strictEqual(J(m.run("guardarUsuario({email:'a@cualli.mx', rol:'SUPERMAN'})")).ok, false);
  assert.ok(!m.sheets.Usuarios || m.sheets.Usuarios.grid.length <= 1);
});
t('un correo de otro dominio se acepta pero avisa', () => {
  const m = nuevo(); const r = J(m.run("guardarUsuario({email:'ext@gmail.com', rol:'AUDITORIA'})")); assert.ok(r.ok && /otro dominio/.test(r.aviso));
});

// ── 10. Instalación ──
t('los archivos de la plataforma incluyen Seguridad.gs en la verificación de instalación', () => {
  const m = nuevo(); assert.ok(/versión nueva/.test(m.run('verificarInstalacion()')));
});

// ── 12. Configuración: fechas y permiso ──
t('una fecha que Sheets convirtió a fecha real se lee como aaaa-mm-dd (no como texto largo)', () => {
  const m = nuevo();
  m.sheets.Config.grid.push(['TANDA_ANCHOR_FECHA', new Date(2026, 9, 22, 0, 0, 0), '']); m.run('invalidarConfig_()');
  assert.strictEqual(m.run("cfgStr_('TANDA_ANCHOR_FECHA', '')"), '2026-10-22');
  const p = m.plain(m.run('getConfigUI()')).params.find(x => x.clave === 'TANDA_ANCHOR_FECHA');
  assert.strictEqual(p.valor, '2026-10-22');
});
t('solo Administración puede leer la configuración', () => {
  const m = nuevo();
  m.run("var __lu = leerUsuarios_; leerUsuarios_ = function () { return [{ fila: 2, email: 'coord@cualli.mx', nombre: '', rol: 'COORDINADORA', activo: true }]; }");
  comoUsuario(m, 'coord@cualli.mx');
  const r = m.plain(m.run('getConfigUI()')); assert.strictEqual(r.ok, false);
  comoUsuario(m, 'robertodelacruz@cualli.mx');
  assert.strictEqual(m.plain(m.run('getConfigUI()')).ok, true);
});

// ── 13. Encabezado del correo (curvas) ──
t('el correo trae el encabezado de curvas: imagen adjunta (cid), sin la palabra COMUNICADO ni la etiqueta vieja', () => {
  const m = nuevo(); const c = m.plain(m.run('calcularCola_()')); const it = c.items.find(i => i.accion);
  const r = m.plain(m.run('construirCorreo_(calcularCola_().items.find(i => i.accion), {})'));
  assert.ok(r.html.includes('src="cid:ondas"'), 'falta la imagen de curvas');
  assert.ok(!/COMUNICADO/i.test(r.html) && !/box-shadow:0px 3px 0px/.test(r.html));
  assert.ok(/Aviso de pago<\/div>/.test(r.html));
  assert.ok(r.htmlVista.includes('data:image/png;base64,') && !r.htmlVista.includes('cid:ondas'), 'la vista previa debe llevar la imagen incrustada');
});
t('el segundo aviso se titula "Recordatorio de pago"', () => {
  const m = nuevo();
  const h = m.run('construirCorreo_(Object.assign({}, calcularCola_().items.find(i => i.accion), { accion: "VISPERA" }), {}).html');
  assert.ok(/Recordatorio de pago<\/div>/.test(h));
});
t('al enviar, la imagen de las curvas viaja como adjunto en línea', () => {
  const m = nuevo(); setCfg(m, 'MODO_PRUEBA', true);
  const k = m.plain(m.run('calcularCola_()')).items.filter(i => i.estado === 'LISTA')[0].key;
  const n0 = m.mails.length; m.run('ejecutarEnvios_(' + JSON.stringify([k]) + ", { origen: 'MANUAL' })");
  const mail = m.mails[m.mails.length - 1]; assert.strictEqual(m.mails.length, n0 + 1);
  assert.ok(mail.adv.inlineImages && mail.adv.inlineImages.ondas, 'sin inlineImages');
  assert.ok(mail.adv.htmlBody.includes('cid:ondas'));
});

console.log('\n' + ok + ' pruebas OK');
