# Cobranza Preventiva v2 · Financiera Cualli

Plataforma de avisos de pago (aviso 1 a 5 días hábiles y aviso 2 a 1 día hábil del pago). Sigue siendo Apps Script + Google Sheets (libro "Maestro"), pero ahora trabaja por **ciclos de descarga de reportes** (cada día hábil por defecto), con bitácora, reenvío, ajustes de saldo, avisos en Chat y roles.

## Cómo funciona (resumen)
Diez secciones en el menú lateral, agrupadas en **Cada día** (Inicio, Cargar reportes, Enviar avisos, Calendario), **Consultar** (Hoja de trabajo, Cartera de clientes, Avisos enviados) y **Ajustes** (Pagos y ajustes, Datos faltantes, Configuración). Cada una con su descripción corta. En lenguaje de todos los días (diseño con el logo de Cualli, amarillo y grises).

**Para quien llega por primera vez:** la primera vez que se abre, un **tutorial de 8 pasos** señala las partes de la pantalla (se guarda en el navegador que ya se vio; se repite desde "Ayuda y tutorial" en el menú o "? Ayuda" arriba). Los botones **?** junto a Rep1, Rep9, primer/segundo aviso, "cubre", etc. abren una explicación breve; en Configuración, cada ajuste no obvio trae su **?**. La ventana **Ayuda** trae los cinco pasos para mandar los primeros avisos, el glosario y para qué sirve cada sección.

**Inicio**: arriba, una hoja de calendario con la fecha de hoy, qué falta y un botón con la acción siguiente. Debajo, los tres pasos (*Cargar reportes → Revisar pendientes → Enviar avisos*) con el activo marcado y su detalle; cuando todo está listo se resumen en tres etiquetas. Después, la **barra de cobertura**: los próximos 14 días, con lo ya cubierto por el Rep1 cargado en amarillo ("Tus avisos están cubiertos hasta el …"), los días de descarga marcados con *Rep1*, la próxima descarga con sus fechas de filtro, y al tocar un día, el detalle de qué se descarga y qué avisos salen (endpoint `getCoberturaInicio`). Al final, plegado, *Más detalles* (cifras, tarjetas de carga y cartera). El menú muestra cada subtítulo al pasar el mouse; las dos etiquetas de reportes son una sola arriba a la derecha y el botón "? Ayuda" está solo ahí.

**Calendario** (nuevo): vista mensual con los días de descarga del Rep1, los días ya cubiertos, fines de semana e inhábiles. Al tocar un día se ve qué se descarga, con qué fechas filtrar, qué avisos salen ese día y si ya está cubierto; abajo, las próximas descargas del Rep1.

1. **Inicio** guía los tres pasos (*Sube los reportes → Revisa lo pendiente → Envía los avisos*) y trae las **dos tarjetas de carga** y un resumen de cartera. Un vencimiento en sábado, domingo o inhábil CNBV se paga y se avisa el siguiente día hábil (el correo dice esa fecha).
2. **Reportes** (el Rep1 se puede cargar por días sueltos o por rangos completos): al cargar un Rep1 nuevo se **conservan las cuotas pendientes del anterior cuyo vencimiento cae fuera de las fechas que trae el archivo nuevo** (su pago aún no llega), para no perder sus avisos; lo que cae dentro de las fechas del archivo nuevo se reemplaza. La plataforma avisa cuántas conservó. **Una tarjeta para el Rep1 y otra para el Rep9** (con botones "Cargar más vencimientos" y "Cargar un Rep9 más reciente", y una nota que dice qué pasa con lo ya cargado; al subir, la cobertura se juzga con lo ya cargado más el archivo), cada una con su zona de arrastre, el filtro que hay que usar al descargar (con botón de copiar las fechas), estado "al día / vencido", **Ver contenido** del archivo guardado (con búsqueda y descarga a Excel) e historial de todas las cargas. Sin casillas: el archivo se revisa solo y se guarda; solo se detiene, con un botón claro, si ve algo raro. Si se suelta un Rep9 en la tarjeta del Rep1 (o al revés), lo avisa y ofrece *Usarlo como Rep9*.
3. **Avisos**: cada cuota muestra **cuándo sale su primer aviso y su segundo aviso** (hoy, una fecha, ya enviado, o "no sale" si el segundo quedaría muy cerca del primero) y la fecha hasta la que sirven los reportes cargados; si un aviso cae después de esa fecha, lo marca ("cargar reportes nuevos"). Grupos: *Listos para enviar* (ya marcados), *Revisa antes de enviar*, *No se pueden enviar todavía* (con el botón que lo resuelve), *Más adelante* y *Ya atendidos*. Al tocar una fila se abre **"la cinta"**: el cálculo del monto línea por línea, con la columna del reporte de donde sale cada número (Rep1 col. D, Rep9 col. K, P+Q, R+S+T+U…), la fórmula de los moratorios y el total que lleva el correo; también la vista previa del correo. Barra fija al fondo para enviar lo seleccionado.
4. **Hoja de trabajo**: réplica de la hoja de cálculo de la v1 dentro de la plataforma. Pestaña *Cuotas del Rep1* (columnas A–Q, las calculadas en amarillo, totales por moneda, filtros, búsqueda, descarga a Excel; tocar una fila abre su cinta), pestaña *Saldos vencidos del Rep9* (con las dos columnas calculadas: intereses vencidos con IVA y moratorios con IVA) y pestaña *Cómo se calcula* (de dónde sale cada columna y las reglas vigentes).
5. **Cartera**: todas las líneas del Rep9 con saldo total, vencido y próxima cuota; filtros y búsqueda. Al abrir un cliente: saldos, cuotas, avisos enviados, ajustes, edición de tasa, correos y STP, y la calculadora **"¿Cuánto debe al día…?"** (también en forma de cinta).
6. **Historial de envíos**: cada envío agrupado por día, con reenvío (motivo obligatorio). La bitácora es la fuente de verdad: no se duplican avisos.
7. **Ajustes de saldo** (pago que llegó, disposición, corrección): cambian el monto mientras siga vigente el mismo Rep9; si el monto es ≥ umbral y hay aprobadores, otra persona debe aprobar.
8. **Datos de clientes** (qué le falta a cada línea) y 9. **Configuración** (agrupada, con interruptores; incluye Chat, recordatorios, modo prueba y días inhábiles).
**Chat**: recordatorio de descarga, escalación si no hay reportes y resumen de cada envío.

## Instalación (una sola vez)
1. En el proyecto de Apps Script actual: copia **todos** los archivos de la raíz de este repositorio (los `.html` se llaman `index`, `styles`, `app_js`; reemplaza `appsscript.json`). Borra los `.gs` viejos que se repitan para que no haya funciones duplicadas.
2. Ejecuta **`inicializarV2`** una vez y acepta permisos. Crea las hojas Cortes, Ajustes, Calendario_Inhabiles, Usuarios y Cambios_Catalogo, agrega columnas a la bitácora, completa Config y pone la zona horaria America/Mexico_City.
3. Hoja **Usuarios** (correo, nombre, rol: COORDINADORA, GERENTE, AUDITORIA, ADMIN). Vacía = todos son administrador.
4. En **Configuración** de la plataforma: pega el webhook del espacio de Chat, "Enviar mensaje de prueba", y "Instalar recordatorios". Elimina los triggers viejos de la v1.
5. Completa el catálogo **Correos** con los correos reales de clientes y la hoja de **Tasas** (la sección Datos de clientes lista lo que falta).
6. Primera semana: `MODO_PRUEBA = TRUE` y `MODO_PRUEBA_DESTINO` con un buzón interno; los correos no llegan a clientes ni consumen avisos. Después ponlo en FALSE.
7. Implementar → Nueva versión de la aplicación web (ejecutar como tú, acceso dominio).

## Si algo marca "… is not defined"
Significa que algún archivo del proyecto de Apps Script es de una versión anterior (por ejemplo, el `Email.gs` de la v1 define `construirCorreoAviso`, no `construirCorreo_`). La plataforma lo detecta y muestra un aviso rojo arriba con el nombre del archivo; también puedes ejecutar **`verificarInstalacion`** en el editor. Solución: copiar el `.gs` completo del repositorio, guardar y publicar una nueva versión de la aplicación web.

## Supuestos que conviene confirmar
- **Cadencia de descarga**: se eligen en Configuración los días de la semana en que se baja el Rep1 (el Rep9 es diario) (`DIAS_DESCARGA`, por omisión `1` = lunes). Si dejas el parámetro vacío se usa la regla anterior (`TANDA_DIAS_HABILES`, cada N días hábiles). Ver la sección "Calendario de descargas y recordatorios".
- **Moratorios**: se proyectan con fecha nominal (como el motor v1): capital vencido × tasa contrato × 2 ÷ 360 × días desde el corte del Rep9 al vencimiento. Parámetro `BASE_MORATORIOS` (NOMINAL / EFECTIVA). Validar con Finanzas.
- **Antigüedad de reportes**: con días de descarga elegidos, un reporte vale hasta el día hábil anterior a la siguiente descarga; después, la cuota se bloquea hasta cargar los nuevos. Sin días elegidos se usan `MAX_EDAD_REP1/REP9_DIAS_HABILES`.
- **Inhábiles**: 2026 = calendario CNBV verificado. 2027–2028 se calculan por regla; validar cuando la CNBV publique el suyo (se puede corregir en Configuración).
- **Tasas**: no hay reporte que las traiga; siguen siendo catálogo manual.
- **Línea en USD 101335 (JKLD)**: en el Rep9 de agosto del libro no aparece; si el reporte real la trae, saldrá completa. Revisar el archivo original.
- **Calculadora "¿Cuánto debe al día…?"**: es una estimación con la fórmula del motor (cuotas del Rep1 hasta esa fecha + vencido + moratorios desde el corte). Conviene contrastarla con la hoja "Calculadora saldos" de Sheets antes de usarla con clientes.
- **Logo**: la barra lateral carga `https://cualli.mx/wp-content/uploads/2022/07/cualli-bl@3x.png` (el de otros desarrollos de Cualli); si no carga, muestra una "C". Cambia la URL en `index.html` si el logo vive en otro lado.
- **Hoja de trabajo**: las letras de columna (A–Q) son las de la plataforma; confirmar que coinciden con tu hoja de Sheets si quieres compararlas celda por celda.
- El envío es manual con selección; el envío automático existe (`ENVIO_AUTOMATICO`) pero está apagado.

## Pruebas incluidas (carpeta `pruebas/` (necesitan `maestro.json`, un volcado del libro, que no se versiona))
201 pruebas de Node (184 contra los datos reales del libro: calendario, motor, flujo de envío, ajustes, Chat, roles, cartera, ficha de cliente, hoja de trabajo/traza del cálculo y auditoría de datos faltantes; más 17 de los endpoints del calendario mensual y de la cobertura de Inicio, `t_calmes.js`) y dos pruebas de interfaz con Playwright (`ui_playwright.js`, `ui_descargas.js`: inicio en pasos, menú lateral contraíble, buscador Ctrl K, guía de estilo, ayuda y glosario, calendario, dos cargas separadas y reporte en tarjeta equivocada, Datos faltantes editables en la misma fila con validación, enviar, cinta, hoja de trabajo con sus totales, cartera, historial, ajustes, móvil). En equipos donde Chromium se cierra al mostrar la vista previa del correo, ejecuta `SIN_VISTA_CORREO=1 node ui_playwright.js`. No se despliegan en Apps Script.

## Diseño de la plataforma

La base visual y de comportamiento (colores, tipografía, botones, campos con validación, avisos, menú lateral contraíble, buscador Ctrl K) está documentada en `DESIGN.md`. Dentro de la plataforma, el buscador (Ctrl K) → "Guía de estilo" muestra todas las piezas en vivo. Los módulos futuros (calculadora de saldos, bitácora de cobranza) se arman con esas mismas piezas.

**Datos faltantes** se completa en la misma fila: cada cliente muestra solo los campos que le faltan, marca en rojo lo que está mal y explica cómo corregirlo, y al guardar la fila se cierra sola y baja el conteo.

## Cuándo sale cada aviso (días naturales)
`CONTEO_DIAS_AVISO = NATURALES` (por omisión): el aviso 1 sale 5 días **naturales** antes de la **fecha de vencimiento** (la del Rep1) y el aviso 2, 1 día antes. Sale **ese día exacto, aunque sea sábado, domingo o inhábil**: el envío automático corre todos los días (hay que tener `ENVIO_AUTOMATICO = TRUE`) y usa el Rep9 y el Rep1 del último día hábil (el Rep9 del viernes sirve el sábado y el domingo). Así no se descarga nada en fin de semana, pero **la descarga del último día hábil debe cubrir los envíos de sábado y domingo**.

Si el vencimiento cae en sábado, domingo o inhábil CNBV, la fecha de pago es el siguiente día hábil (el saldo se calcula con la fecha original), pero el aviso se manda el día antes del vencimiento: vence domingo 13 → aviso 2 el sábado 12; vence sábado 12 → aviso 2 el viernes 11; en los dos casos el aviso dice que paga el lunes 14.

Ejemplos: vence martes 15 → aviso 1 el jueves 10 y aviso 2 el lunes 14. Vence jueves 17 → aviso 1 el sábado 12 y aviso 2 el miércoles 16. Vence viernes 18 → aviso 1 el domingo 13. Vence lunes 14 → aviso 2 el domingo 13.

El aviso 2 sale siempre un día antes del vencimiento; solo se omite si el aviso 1 ya salió ese mismo día (por ejemplo, se cargó tarde el día anterior). Con días naturales `SEPARACION_MINIMA_DIAS` ya no aplica. Con `HABILES` se usa la regla anterior (días hábiles antes del pago y esa separación).

## Calendario de descargas y recordatorios
**Idea:** el saldo (Rep9) cambia cuando un cliente paga o pide dinero, y la cuota (Rep1) no. Por eso:

- **Rep9: cada día hábil, con corte de hoy.** Es lo que da el saldo correcto al aviso. Si no es de hoy, los avisos se bloquean (`MAX_EDAD_REP9_DIAS_HABILES`, 0 = del mismo día).
- **Rep1: se baja los días de la semana que elijas** (`DIAS_DESCARGA`, por omisión `1` = cada lunes; `1,4` = lunes y jueves). El Rep1 **vale hasta donde llegue lo que cargues**: si bajas todo el mes, vale todo el mes, sin importar qué día lo bajaste. Los días elegidos solo definen el rango recomendado y cuándo se recuerda.
- **Qué rango del Rep1 filtrar** (mínimo recomendado): la plataforma junta los pagos de todos los avisos que saldrán en los días que cubre la descarga, **hasta el día anterior a la siguiente descarga (fin de semana incluido)**. Ej. con lunes y jueves: la descarga del jueves 10-dic cubre envíos del jueves al domingo 13 (la siguiente es el lunes 14) y filtra vencimientos del 11/12 al 18/12; si prefieres descargar el viernes (días `1,5`), la del viernes 11 cubre viernes, sábado y domingo y filtra del 12/12 al 18/12. Los sábados, domingos y feriados dentro del rango van en el filtro (se pagan el siguiente día hábil). Los vencimientos del propio día D ya no van: sus avisos salieron con la descarga anterior.
- **Hasta qué día cubre un Rep1**: el envío de un día necesita cargados los pagos de 5 días naturales después. La plataforma lo calcula con la fecha de vencimiento más lejana del Rep1 cargado y lo muestra en la tarjeta del Rep1. `MAX_EDAD_REP1_DIAS_HABILES` (opcional) pone un tope de antigüedad adicional.
- **Feriados**: si un día de descarga es inhábil, se corre al siguiente día hábil.
- **Pantalla**: en Inicio aparece el *Calendario de descargas* (próximas 5, con el rango exacto de cada una) y arriba la fecha de la próxima. Los días se cambian en Configuración con botones Lun a Vie.
- **Recordatorios** (Chat y correo a `NOTIFICAR_A`): cada mañana (~8:00) si falta el Rep9 de hoy; la **víspera** (~16:00, `HORA_VISPERA_DESCARGA`) del día en que el Rep1 deja de cubrir, con el rango exacto (el último día hábil antes de un fin de semana también cuenta: lo cargado debe alcanzar hasta el domingo); ese día a las 8:00 y, si sigue sin cargarse, a las 9:00; y **atraso** si se pasó el día. Si ya cargaste todo, no insisten. Si bajaste más rango, la víspera no se manda hasta que lo cargado se acabe. Se instalan con *Instalar o reinstalar* en Configuración (o `instalarTriggers`).
- **Supuesto**: la cuota del Rep1 no cambia entre descargas (solo el saldo). Si un cliente paga por adelantado una cuota futura, esa cuota sigue en el Rep1 viejo; para eso está *Pagos y ajustes*.
- **Archivos a reemplazar en Apps Script**: `Tandas.gs`, `Motor.gs`, `Sender.gs`, `Chat.gs`, `Config.gs`, `Api.gs`, `app_js.html` y `styles.html`. Después, *Implementar → Nueva versión* y reinstalar los recordatorios (aparece uno nuevo).

## Desde qué dirección salen los correos

Apps Script envía siempre con la cuenta que ejecuta el código (la que implementó la aplicación web o la que instaló los disparadores); no admite elegir otro remitente con `MailApp`. Por eso, por omisión los avisos salen como **"no responder"** (`ENVIO_SIN_RESPUESTA` = TRUE, Configuración → Correo): el cliente ve el nombre de `REMITENTE_NOMBRE` y no puede contestar. Solo funciona en cuentas de Google Workspace. Si se apaga, salen de la cuenta que envía y las respuestas van a `REPLY_TO`. El parámetro aparece en Configuración aunque la hoja Config aún no tenga la fila: al cambiarlo se crea solo.
