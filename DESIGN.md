# Sistema de diseño de la plataforma de cobranza

Esta guía es la base visual y de comportamiento de toda la plataforma. Cualquier módulo nuevo (calculadora de saldos, bitácora de cobranza, etc.) debe armarse con estas mismas piezas para que se vea y se sienta igual. Dentro de la plataforma, la vista **Guía de estilo** (menú Ctrl K → "Guía de estilo") muestra todo en vivo.

## Identidad (v6: menú arriba, botones de bloque)

Sin barra lateral: el menú va arriba y las tablas usan todo el ancho. Plano, con esquinas de 3 px, reglas grafito de 2 px y sin sombras. La capa v6 vive al final de `styles.html` (bloque "IDENTIDAD v6") y reemplaza a la v5 sin cambiar las clases de los componentes. Las reglas del menú lateral se quitaron del archivo.

- **Logo**: el de Cualli no se redibuja ni se deforma. Va sobre blanco, arriba a la izquierda (`.cab-logo`), y lleva a Inicio.
- **Encabezado en dos niveles** (`.cab`): arriba los módulos sobre blanco; el activo es amarillo y se une a la franja de abajo. En la franja amarilla (`.cab-sec`) van las secciones del módulo; la activa es del color del fondo y se une a la página. Al bajar, la franja se queda a la vista.
- **Botones de bloque**: el principal es grafito con el icono en un bloque amarillo que se abre al apuntarlo. Si el botón no trae icono, el CSS le pone una flecha; si es `.peligro`, un bote sobre rojo. Secundario = borde grafito de 2 px que se pinta de amarillo. `.texto` = subrayado. Sobre la portada amarilla el bloque es blanco; en la barra para enviar, el botón es blanco.
- **Filtros** (`.pildoras`): una sola pieza segmentada, el activo en grafito con su número en amarillo.
- **Tu día**: anillo en el encabezado (`#lado-dia`) y, en el Centro de avisos con pantalla de 1360 px o más, los tres pasos al lado (`#dia-lado`, los pinta `pintarDiaLado()`).
- **Portada de Inicio** (`.hero2`): panel amarillo con anillos, calendario del día y medidor (`arcoDiaHTML(P)`).
- **Cifras de tablas**: IBM Plex Sans con numerales tabulares, alineadas a la derecha (`--f-cifra`). Lo demás va en Schibsted Grotesk.
- **Fondo**: gris liso (`--fondo #EFEFEE`), sin puntos ni degradados.

## Principios

1. **Amarillo Cualli = acción y marca; grises = orden; rojo ladrillo = solo errores.** Nunca se usa #364494.
2. **Un solo botón principal por pantalla.** El resto son botones secundarios.
3. **Cada acción responde.** Botón → "Guardando…" → "Guardado" → la sección se cierra o cambia a una confirmación. Nunca "guarda y no pasa nada".
4. **El error se explica junto al campo**, aparece al salir del campo (no mientras se escribe), no borra lo escrito y dice qué corregir.
5. **Se pide solo lo que falta.** Si el dato ya existe, no se vuelve a pedir.
6. **Texto en lenguaje de oficina**, no del sistema. Verbos claros ("Guardar cambios", no "Enviar"). La misma acción se llama igual en el botón y en el aviso ("Guardar" → "Guardado"). Evitar "tanda" y "cola de envío".
7. **Movimiento solo para responder a una acción** (abrir, guardar, confirmar). Respeta `prefers-reduced-motion`.

## Tokens (en `styles.html`, bloque "SISTEMA DE DISEÑO v3")

| Grupo | Variables |
|---|---|
| Color | `--amarillo #FDB913`, `--amarillo-fuerte #E5A300`, `--amarillo-suave`, `--amarillo-tenue`, `--amarillo-tinta`, grises `--g900 … --g50`, `--fondo #F0F0EE`, `--papel #FFF`, `--ladrillo #B3261E`, `--ladrillo-suave`, `--borde` |
| Tipografía | `--f-titulo` y `--f-texto` Schibsted Grotesk, `--f-cifra` IBM Plex Sans (cifras de tablas) |
| Esquinas | `--r-s 2`, `--r-m 3`, `--r-l 3`, `--r-xl 4` |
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
| Chips | `.chip`, `.oscuro`, `.amarillo`, `.suave`, `.rojo` | Estados cortos |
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
