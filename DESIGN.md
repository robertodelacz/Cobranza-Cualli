# Sistema de diseño de la plataforma de cobranza

Esta guía es la base visual y de comportamiento de toda la plataforma. Cualquier módulo nuevo (calculadora de saldos, bitácora de cobranza, etc.) debe armarse con estas mismas piezas para que se vea y se sienta igual. Dentro de la plataforma, la vista **Guía de estilo** (menú Ctrl K → "Guía de estilo") muestra todo en vivo.

## Identidad (v7: menú arriba, con color)

El menú va arriba y las tablas usan todo el ancho (hasta 2200 px; en monitores más anchos se centra junto con el menú). La capa v7 vive al final de `styles.html` (bloque "IDENTIDAD v7"), encima de la v6, y no cambia las clases de los componentes.

- **Fondo**: gris frío (`--fondo #F1F5F6`). Nada de grises cálidos: en algunos monitores se ven rosados.
- **Color con significado**: amarillo = actuar y marca; verde (`--verde`) = hecho, enviado, al día, y todo lo que baja a Excel; naranja (`--naranja`) = segundo aviso, pendiente o por vencer; rojo ladrillo = falta, venció o descartar.
- **Logo**: el de Cualli no se redibuja ni se deforma. Va sobre blanco, arriba a la izquierda (`.cab-logo`), y lleva a Inicio.
- **Encabezado en dos niveles** (`.cab`): arriba los módulos con su icono; el activo es amarillo y se une a la franja de abajo. En la franja amarilla (`.cab-sec`) van las secciones con su icono; la activa es del color del fondo y se une a la página. Al bajar, la franja se queda a la vista.
- **Botones**: principal = amarillo con el icono en un bloque grafito (blanco sobre fondo oscuro) que se abre al apuntarlo; si no trae icono, el CSS le pone una flecha. Secundario = amarillo claro. Descargas e importación de Excel = verde. Descartar = contorno rojo que se llena al apuntarlo. Cancelar, cerrar y limpiar = blanco. `.texto` = sin fondo hasta apuntarlo.
- **Filtros** (`.pildoras`): caja blanca con el activo en amarillo y su número en grafito.
- **Pestañas-tarjeta** (`.av-tab`): cada una con el color de lo que contiene; la elegida lleva contorno grafito y base amarilla.
- **Título de página**: icono de la sección en una pieza amarilla de 52 px (`--ic` por vista).
- **Portada de Inicio** (`.hero2`): grafito con el arco del logo, calendario del día y medidor (`arcoDiaHTML(P)`). Debajo, los tres pasos y el panorama (`panoramaHTML()`): lo que se cobra cada día de pago (`pagosDiaHTML()`) y los montos (`kpisHoyHTML()`).
- **Tu día**: anillo en el encabezado (`#lado-dia`) y, en el Centro de avisos con pantalla de 1360 px o más, los tres pasos al lado (`#dia-lado`, los pinta `pintarDiaLado()`).
- **Cifras de tablas**: IBM Plex Sans con numerales tabulares, alineadas a la derecha (`--f-cifra`). Lo demás va en Schibsted Grotesk.

## Principios

1. **Amarillo Cualli = acción y marca; verde = hecho o Excel; naranja = pendiente o por vencer; rojo ladrillo = falta o venció; grises = orden.** Nunca se usa #364494.
2. **Un solo botón principal por pantalla.** El resto son botones secundarios.
3. **Cada acción responde.** Botón → "Guardando…" → "Guardado" → la sección se cierra o cambia a una confirmación. Nunca "guarda y no pasa nada".
4. **El error se explica junto al campo**, aparece al salir del campo (no mientras se escribe), no borra lo escrito y dice qué corregir.
5. **Se pide solo lo que falta.** Si el dato ya existe, no se vuelve a pedir.
6. **Texto en lenguaje de oficina**, no del sistema. Verbos claros ("Guardar cambios", no "Enviar"). La misma acción se llama igual en el botón y en el aviso ("Guardar" → "Guardado"). Evitar "tanda" y "cola de envío".
7. **Movimiento solo para responder a una acción** (abrir, guardar, confirmar). Respeta `prefers-reduced-motion`.

## Tokens (en `styles.html`, bloque "SISTEMA DE DISEÑO v3")

| Grupo | Variables |
|---|---|
| Color | `--amarillo #FDB913`, `--amarillo-fuerte #E5A300`, `--amarillo-suave`, `--amarillo-tenue`, `--amarillo-tinta`, grises `--g900 … --g50`, `--fondo #F1F5F6`, `--verde`, `--naranja` (con su `-suave` y su tinta), `--papel #FFF`, `--ladrillo #B3261E`, `--ladrillo-suave`, `--borde` |
| Tipografía | `--f-titulo` y `--f-texto` Schibsted Grotesk, `--f-cifra` IBM Plex Sans (cifras de tablas) |
| Esquinas | `--r-s 5`, `--r-m 8` (botones y campos), `--r-l 12` (tarjetas), `--r-xl 16` (portada y ventanas) |
| Sombras | `--sh-1` (tarjeta), `--sh-2` (elevada), `--sh-3` (ventanas y buscador), `--anillo` (foco amarillo), `--anillo-rojo` (error) |
| Movimiento | `--mov` (curva), `--t-rapido .14s`, `--t-medio .24s`, `--t-lento .5s` |
| Estructura | `--cab-fila` (alto de la fila del logo), `--cab-sec` (franja amarilla), `--margen` (margen lateral) |

## Estructura de pantalla

- **Encabezado** (`.cab`): fila blanca con logo, módulos (`#nav` → `.nav-item`), "Tu día", buscador (Ctrl K), ayuda y cuenta (`#cab-yo`); franja amarilla con las secciones (`#mod-tabs`), la fecha y el estado de los reportes. En celular los módulos y las secciones se deslizan de lado y la activa queda centrada (`aLaVista`).
- **Página**: `.titulo-pag` (título + descripción), luego paneles `.panel` (con `.panel-cab`) sobre fondo `--fondo`.

## Componentes

| Pieza | Clases / función | Notas |
|---|---|---|
| Botones | `.btn`, `.btn.principal`, `.btn.peligro`, `.btn.chico`, `.btn.texto` | Estados hover, foco, `disabled`, `.cargando`, `.listo` |
| Botón con estados | `accion(btn, async () => api(...), {cargando, listo, espera})` | Devuelve la respuesta; el botón vuelve a su texto |
| Campo | `.campo` > `label` + `.entrada` (`.pre` / `.suf`) + `.msg`; estados `.mal`, `.bien` | Se valida con `data-v="correos\|stp\|tasa\|monto\|motivo\|linea\|num"` |
| Formulario | contenedor con `data-form`; botón con `data-enviar-form` | `enlazarValidacion(raiz)`, `validarForm(raiz)` (sacude y enfoca el primer error), `errorServidor(input, texto)` para errores que devuelve el servidor |
| Aviso (toast) | `toast(texto)` / `toast(texto, 'error')` | Abajo a la derecha, con icono, cierre y barra de tiempo; máximo 4 |
| Chips | `.chip`, `.oscuro` (verde: hecho), `.amarillo` (naranja: atención), `.suave` (amarillo claro), `.rojo` | Estados cortos |
| Vacío / éxito | `vacioHTML(icono, titulo, texto, ok)`, `.exito-panel` | Un estado vacío siempre indica el siguiente paso |
| Carga de datos | `.sk` (esqueleto) | Preferir esqueleto al texto "Cargando…" |
| Carga de archivos | `.zona`, `.carga-proceso`, `.carga-listo` | Arrastrar/clic → leyendo → revisando → guardando → confirmación |
| Filas editables | `.fila-datos` (`.hecha` → `.sale`) | Editar en la misma fila; al guardar confirma, se cierra y baja el conteo |
| Buscador general | `abrirPaleta()` (Ctrl/Cmd K o `/`) | Toma solo las secciones del menú, acciones y clientes |
| Ayuda | `ayudaBtn(clave)`, `ayudaTxt(titulo, texto)`, glosario, tutorial | Cada concepto técnico tiene su "?" |

## Cómo agregar un módulo nuevo

1. **Menú**: agrega la vista al módulo que corresponda en `MODULOS` (`app_js.html`), con su nombre en `TAB_TXT`, su descripción en `TAB_SUB` y su icono en `TAB_IC` (`<symbol id="i-…">` en `index.html`).
2. **Sección**: agrega `<section class="seccion oculto" id="v-mimodulo">` en `index.html`.
3. **JS**: agrega `'mimodulo'` a `VISTAS`, una función de pintado a `RENDER` y su nombre/descripción a `GUIA`. El buscador general y las migas lo toman solos.
4. **Pantalla**: arma con `.titulo-pag`, `.panel`, `.campo`, `.btn`, `accion(...)` y `toast(...)`. No inventes colores, sombras ni esquinas: usa los tokens.
5. **Ayuda**: agrega sus términos al glosario y a `AYUDA_CFG` si tiene configuración.

## Descartar envío
Un aviso que no se va a mandar (ya pagó, hay convenio, se avisa por otro medio…) se descarta con motivo desde el **Centro de avisos** (Revisa antes de enviar, No se pueden enviar, Más adelante), Inicio o la ficha de la cuota. Se guarda en la hoja `Descartes` (quién, cuándo, motivo, detalle; estado ACTIVO/RESTAURADO). El motor (`calcularCola_`) deja esa cuota+aviso como `DESCARTADA`: sin acción, fuera de "por enviar", del envío automático y de las alertas. También se puede descartar por adelantado el siguiente aviso (`proximoAviso`). Restaurar lo regresa a la cola. Los chips y textos del estado están en `CHIP_ESTADO` / `ESTADO_TXT`.

## Pruebas

`pruebas/ui_playwright.js` cubre bienvenida, portada, encabezado, buscador, guía de estilo, validación de campos, filas de Datos faltantes y fichas. Si cambias una pieza de este sistema, ejecuta las pruebas.


## Sin acceso y fuera de horario

- **Cuenta sin acceso** (no está dada de alta en Accesos y no es el dueño de la plataforma): la plataforma abre solo en Inicio con un aviso claro ("Esta cuenta aún no tiene acceso"), sin menú de secciones y sin pedir datos al servidor. El servidor además rechaza cualquier lectura de esa cuenta.
- **Fuera del horario de contacto** (antes de 7:00 o desde 22:00): el Centro de avisos muestra un aviso amarillo con el horario y, al pulsar Enviar, una ventana que explica por qué no sale nada ahora y que los pendientes siguen en la lista. No se esconden ni se bloquean los botones de revisión o descarte.

## Accesos

Sección propia (solo Administración) en el grupo Ajustes. Tabla de personas con su rol (selector), estado y "Quitar acceso" con confirmación; el dueño aparece fijo como "Acceso permanente" y nadie puede quitarse ni bajarse a sí mismo. Debajo, el formulario "Dar acceso a alguien" (correo, nombre opcional, rol) con el error junto al campo, y una explicación breve de qué puede hacer cada rol. No hay que tocar ninguna hoja.

## Nombres de las secciones

**Centro de avisos** concentra todos los avisos (listos, atención, más adelante, atendidos y descartados); **Historial de envíos** es solo el registro de lo que ya salió. Cuando faltan reportes, cada aviso dice exactamente qué falta y de qué fecha es lo cargado.

## Calculadora de saldos (formulario)

Módulo propio del menú (Calculadora). Una sola pantalla con tres pasos numerados que siempre se pueden cambiar: 1 Cliente (buscador con sugerencias; "Elegir otro cliente" y las otras líneas del mismo cliente), 2 Fecha de pago (teclas de atajo o fecha libre), 3 Pena (selector No lleva / Sí lleva, siempre al 1 % de Configuración). El botón "Calcular saldo" muestra debajo la tarjeta de resultado.

- Números de paso: tecla oscura con el número en amarillo (la misma que los botones y la marca de sumadora).
- Cliente elegido: caja amarillo tenue con regla amarilla a la izquierda (tasa, ID, Rep9 usado).
- Teclas de atajo (`.calc-rap`): borde inferior de 3 px que se hunde al pulsar. Selector de pena (`.calc-seg`): opción activa en amarillo.
- Tarjeta de resultado (`.cr-*`): cabecera amarilla con el total en 34 px y un anillo translúcido (el recurso de la portada), mosaico vigente/vencido (vencido en ladrillo), tabla de libro contable con regla negra sobre el total, avisos en cajas amarillo tenue y dos desplegables ("¿Cómo se calculó?" y "Si no paga ese día").
- Sin la palabra "tanda" ni "cola de envío" en ningún texto.

## Elegir varios

Una sola pieza para todas las listas (`casilla`, `casillaGrupo` y `enlazarMarcas` en app_js): casilla por fila, casilla por grupo (con estado intermedio) y la barra oscura de abajo con lo que se puede hacer.

- La barra solo aparece cuando hay algo elegido: cuántos, cuánto suman, "Elegir los N" (todo el filtro, no solo lo que se ve), "Quitar selección" y las acciones. Mientras está visible se esconde la barra de envío.
- Lo elegido se conserva al buscar o filtrar y la barra dice si algo no está a la vista. Fila elegida: fondo amarillo tenue con regla amarilla a la izquierda.
- Toda acción sobre varios abre una ventana con la lista completa antes de confirmar (salvo restaurar, que no quita nada), y en el servidor se guarda de una vez.
- Dónde: Cartera de clientes, Datos faltantes, Centro de avisos, Próximos vencimientos, Seguimiento (Sin atender, Cobranza administrativa y Promesas) y Pagos y ajustes. A propósito no: reenviar correos y quitar accesos van uno por uno; Saldos, Hoja de trabajo y Bitácora son de consulta.

## Nombre e ID en la ficha del cliente

Primer bloque de la ficha, siempre editable con permiso de catálogo. Debajo de cada campo se dice de dónde sale el dato. El nombre se guarda en el catálogo (Correos y Tasas) y manda sobre los reportes en toda la plataforma; el ID corregido se guarda en Gestion_Lineas y manda sobre el archivo de IDs, que nunca se modifica.

## Logo

En computadora el logo va en un colgante blanco de base curva con filo amarillo que cubre los dos niveles del menú (idea de la opción B, "La ruta del día"). Al bajar, se encoge y se queda en la franja amarilla (`.cab.fija`). En pantallas de menos de 1040 px va sin colgante. Si la imagen no carga, se dibujan el arco y el nombre.

## Directorio, pago pendiente y resultados
- **Teléfonos**: hoja `Telefonos` (una fila por línea), aparte de Correos para no perderse al reemplazar el catálogo. La regla para leer números está dos veces y debe ir igual: `parsearTelefonos_` (Directorio.gs) y `telLeer` (app_js).
- **Directorio**: un renglón por cliente (`nombreClave_`), no por línea. Un correo a varios clientes siempre va en copia oculta.
- **Pago pendiente**: tipo `POSVENC` en la Bitácora. No cuenta como primer ni segundo aviso, no se reenvía y nunca sale solo.
- **Resultados**: usa los históricos de Rep1 y Rep9. No afirma que el aviso sea la causa del pago.
- **Horarios**: al guardar una clave de `CLAVES_HORARIO` se reinstalan solos; `vigilanteEnvios` revisa cada día lo que salió.

## Probar el correo
Con noreply Google ignora `replyTo` (probado 31-dic-2026): el aviso trae un botón `mailto:` a REPLY_TO.

Configuración › Correo. `PruebaCorreo.gs` arma el aviso con `construirCorreo_` y cambia textos, título, logo y color solo para esa prueba. Solo manda a correos del dominio de quien prueba, sin copias ni Bitácora.

## Grises y fondos (31-dic-2026)

Fondo general BLANCO: junto al amarillo, Roberto percibe rosado cualquier gris claro (probado azulado, cálido y neutro); los paneles se separan con borde gris y sombra. Grises neutros derivados del gris del logotipo (#525352), sin tinte azul ni cálido. Nada de fondos rosados ni durazno: el rojo va solo en texto, filo o pastilla sólida. La franja del menú combina amarillo con gris institucional (`.cab-info`). Prueba: `pruebas/ui_apariencia.js`.

### Dirección institucional (31-dic-2026, vigente; manda sobre lo anterior de este documento)
Papel blanco, estructura en gris institucional `--inst #525352` y amarillo solo como señal (sección activa, acción principal, clasificación elegida, una cifra por pantalla). Roberto rechazó las tarjetas crema por poco profesionales: no usar rellenos crema ni grises claros en superficies grandes.
- La pestaña activa, el título de página y la portada de Inicio forman un solo bloque gris de orilla a orilla, con los arcos del logo en línea fina.
- Encabezados de panel, de grupo y de tabla en gris con texto blanco; dentro de un panel, la tabla lleva encabezado blanco con regla gris.
- Botones SIEMPRE con color sólido (Roberto rechazó los de contorno por minimalistas): amarillo = principal; gris = secundario; amarillo claro `#FFD773` = acción ligera (`.btn.texto`); verde = Excel; ladrillo = descartar. Sobre encabezado de panel gris el secundario es amarillo. Etiquetas blancas con contorno; rojo también para lo vencido o faltante y verde para lo hecho.
- Esquinas de 3 a 6 px, sin degradados ni brillos. Todo vive en styles.html, entre `TARJETAS-TONO` y `FIN-TONO`.
