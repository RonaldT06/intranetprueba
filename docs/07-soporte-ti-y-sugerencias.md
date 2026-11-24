# Soporte TI y buzón de sugerencias

> Parte de la guía del proyecto STEN Intranet (SPFx). Las secciones conservan su numeración original; para el índice completo ver [README](README.md).

## 22. Buzón de sugerencias (botón flotante, visible solo para administradores)

Application Customizer nuevo e independiente (no un webpart — como el encabezado y el pie de página, secciones 12 y 15): un botón circular Rojo Sten, fijo en la esquina inferior derecha de **cualquier** página del sitio, que al hacer clic despliega un formulario corto (Tipo + Comentario) para dejar una sugerencia o reportar un problema sin tener que buscar a quién escribirle. Archivo: `src/extensions/stenBuzonSugerencias/StenBuzonSugerenciasApplicationCustomizer.ts`.

**Por qué terminó siendo esto y no lo que se había planteado primero:** la idea original (sección 21) dudaba entre una lista de SharePoint (rápida, pero no anónima) o Microsoft Forms embebido (anónimo de verdad). La necesidad real, aclarada después, no era anonimato total sino **visibilidad restringida**: cualquiera puede enviar una sugerencia, pero **solo los administradores del sitio pueden leerlas** — ni todo el personal, ni siquiera la persona que la envió tiene después una forma de verla. Eso se resuelve con una lista de SharePoint + un **nivel de permisos personalizado** a nivel de esa lista (ver el paso 2 más abajo) — no hace falta Microsoft Forms ni nada externo.

**Por qué es una extensión (Application Customizer) y no un webpart:** igual que el encabezado y el pie de página, la gracia de este botón es que aparezca en **todas** las páginas del sitio automáticamente, sin tener que agregarlo página por página. A diferencia del encabezado/pie de página, no usa ningún placeholder (`Top`/`Bottom`) — el botón y el panel son `position: fixed`, así que se inyectan una sola vez directo al `<body>` de la página en `onInit()`, sin pelear por espacio con el resto del contenido. Se posiciona en `bottom: 56px` (no `bottom: 0`) para no quedar tapado por la franja de `StenFooter` (sección 15), que ocupa los últimos 40px de la pantalla.

**1. Crear la lista en SharePoint** (una sola vez, en el sitio `Intranet`):

1. Contenido del sitio → Nuevo → Lista → nombre: `Sugerencias`.
2. La columna `Title` ya viene por defecto — el webpart la completa solo (`Tipo + fecha`), nadie tiene que escribirla a mano.
3. Agregar una columna **Tipo**, tipo "Opción" con los valores `Sugerencia`, `Problema`, `Reconocimiento`, `Otro` (mismos cuatro valores que el desplegable del formulario).
4. Agregar una columna **Comentario**, tipo "Varias líneas de texto" (texto plano) — el cuerpo del mensaje.

**2. El paso clave — restringir quién puede VER los ítems (no solo quién puede editar la lista):** por defecto, cualquiera con acceso de lectura al sitio también puede leer todos los ítems de una lista nueva — eso no sirve acá, el requisito es que se pueda **escribir** sin poder **leer**. SharePoint no tiene un botón de "solo escritura" listo para usar; se arma con un **nivel de permisos personalizado**, aplicado a nivel de la lista (no del sitio completo):

   1. Ir a **Configuración del sitio → Niveles de permisos de sitio** (en un sitio de comunicación moderno: ⚙️ → Configuración del sitio → bajo "Usuarios y permisos" → Niveles de permisos).
   2. Copiar el nivel **Colaborar/Contribuir** ("Contribute") con el botón "Copiar nivel de permisos" — no se puede editar el nivel original, hay que partir de una copia. Ponerle un nombre, por ejemplo `Solo agregar (Sugerencias)`.
   3. En la copia, **destildar** "Ver elementos" y "Editar elementos" y "Eliminar elementos", dejando **tildado únicamente "Agregar elementos"** (y los permisos base de lectura del sitio que ya vienen marcados y no se pueden destildar individualmente, como "Abrir" — esos alcanzan para que la persona pueda cargar el formulario, no para leer ítems ya guardados).
   4. Ir a la lista `Sugerencias` → ⚙️ (engranaje de la lista) o **Configuración de la lista → Permisos para esta lista**.
   5. **Dejar de heredar permisos** del sitio (botón "Dejar de heredar permisos" — confirma que a partir de ahora esta lista tiene sus propios permisos, independientes del resto del sitio).
   6. Quitar (o dejar sin el nivel de lectura) al grupo general de miembros del sitio, y volver a concederles acceso pero con el nivel nuevo `Solo agregar (Sugerencias)` en vez de "Colaborar"/"Leer".
   7. Confirmar que el grupo de **Propietarios/Administradores del sitio** sigue con **Control total** sobre la lista (así son los únicos que pueden abrir la lista y leer las sugerencias ya enviadas).

   Con esto, cualquier persona del sitio puede enviar el formulario (el POST del código sigue funcionando igual, ver paso 3), pero si intenta abrir la lista `Sugerencias` directamente (por URL o desde "Contenido del sitio"), SharePoint le va a negar el acceso — es una restricción del lado del servidor, no algo que dependa de ocultar un botón en la interfaz.

**3. Cómo envía el formulario:** al tocar "Enviar", el código hace un `this.context.spHttpClient.post(...)` contra `_api/web/lists/getbytitle('Sugerencias')/items`, con el `Tipo` elegido en el desplegable y el `Comentario` escrito — usando la sesión de quien esté viendo la página (mismo mecanismo que Noticias y Avisos urgentes, sin ningún permiso de Entra ID adicional). El campo `Title` se genera solo como `"<Tipo> - <fecha>"` para que la columna obligatoria quede completa sin pedírselo a quien envía.

**4. Qué ve quien envía:** un mensaje de confirmación corto ("¡Gracias! Tu comentario fue enviado.") dentro del mismo panel, que se cierra solo a los 2-3 segundos; si falla el envío (por ejemplo sin conexión), un mensaje de error en rojo y el texto escrito **no se borra**, para poder reintentar sin tener que volver a escribirlo.

**5. Sobre el nombre de quien envía:** SharePoint igual va a guardar internamente quién creó cada ítem (columna `Author`, como en cualquier lista) — eso es inevitable y no afecta el requisito pedido (que **no todos**, mas sí los administradores, puedan ver las sugerencias); si en algún momento se necesitara anonimato real frente a los propios administradores, ahí sí haría falta reemplazar esta lista por un formulario externo tipo Microsoft Forms, que es una arquitectura distinta.

**Valores por defecto:** el nombre de la lista está fijo en el código como `'Sugerencias'` (constante `nombreLista` en la clase) en vez de ser una propiedad configurable — a diferencia de los webparts (Noticias, Avisos urgentes), las extensiones de este proyecto no usan panel de propiedades por página (sección 12, 15), así que cambiar el nombre de la lista requiere editar esa línea en el código y volver a compilar.

**Despliegue:** comparte el mismo `.sppkg` que el encabezado y el pie de página (es la misma solución) — el mismo procedimiento de la sección 12, paso 4 (catálogo de aplicaciones del sitio `Intranet` + casilla de disponible automáticamente) activa esta extensión junto con las otras dos la próxima vez que se suba una versión nueva del `.sppkg`. No hace falta ningún paso adicional de registro — a diferencia del permiso de Microsoft Graph de la sección 18, este webpart no pide ningún permiso nuevo de API.

**Corrección (octubre 2026): "no me deja cargar ninguna sugerencia".** La causa era que la lista `Sugerencias` **nunca se había creado** en el sitio Intranet (el botón enviaba a una lista inexistente → 404). Solución sin recompilar: `scripts/provision-sugerencias.js` (se pega en la consola del Intranet) crea la lista con las columnas `Tipo` y `Comentario`, la excluye de la búsqueda, crea el nivel de permisos **"Solo agregar (Sugerencias)"**, rompe la herencia de la lista, deja a los **Propietarios con Control total** y a todos los demás grupos del sitio con "solo agregar", y hace un envío de prueba. Repetible.

## 28. Sección Soporte TI: incidencias por correo, contacto y preguntas frecuentes (octubre 2026)

**Objetivo:** que el ítem "Soporte TI" del menú lleve a una página donde el personal puede **crear una incidencia** y consultar respuestas rápidas.

**Decisión clave:** en STEN las incidencias de Informática **se crean por correo** a `incidencias.informatica@sten.es` (no por un portal). Por eso el botón principal **"Crear una incidencia"** es un enlace `mailto:` que abre el correo del usuario con asunto "Incidencia: " y una **plantilla** (nombre —tomado de su sesión—, país/sede, equipo o aplicación, descripción con captura, urgencia, teléfono). Se descartó el botón al portal de Atlassian. Por si el correo no se abre (solo Outlook web), debajo se muestra la dirección en texto y un botón "Copiar dirección".

**Piezas:**
- `SoporteTIWebPart` (`src/webparts/soporteTI/`, GUID `f3a0cbd3-a957-4493-a048-6dd63790f26d`). Propiedades del webpart (panel lateral, grupo "Incidencias y contacto"): `correoIncidencias`, `asuntoIncidencia`, `telefono`, `horario`; y generales: `titulo`, `textoIntro`, `nombreLista`, `urlDocumentos`.
  - Bloque izquierdo oscuro con el botón y los 3 pasos (pulsa → completa → envía).
  - Bloque "Contacto y horario de TI": correo siempre; **teléfono y horario solo se muestran si se rellenan** (no se inventan).
  - **Preguntas frecuentes y guías:** buscador (sin distinguir tildes), chips por categoría y acordeón (`<details>`). La respuesta es texto enriquecido y se **sanitiza** (solo etiquetas básicas y enlaces http(s)/mailto).
  - Enlace "Ver manuales en Documentos →" a `Documentos.aspx`.
- Lista `PreguntasTI`: `Title` (pregunta), **Respuesta** (texto enriquecido), **Categoria** (opción: Incidencias, Cuenta y contraseñas, Correo y Teams, Acceso remoto y Citrix, Equipos e impresoras, Aplicaciones, Seguridad) y **Orden**. Agregar una pregunta = agregar una fila; una categoría nueva = agregar una opción a la columna.
- Script `scripts/provision-soporte.js` (se pega en la consola del Intranet tras subir el `.sppkg` **1.0.0.7**): crea la lista, carga **11 preguntas de ejemplo** (llevan `[Ejemplo]` en el título; son genéricas, sin procedimientos propios de STEN: se ajustan o borran desde la lista), crea/actualiza `SoporteTI.aspx` y corrige el tile de Inicio. Constantes `TELEFONO` y `HORARIO` al inicio: se rellenan y se vuelve a pegar para actualizar la página. Repetible.
- Menú rojo y tile "Soporte TI" de Accesos rápidos → `/sites/Intranet/SitePages/SoporteTI.aspx`.

**Pendiente:** teléfono/extensión y horario de TI; revisar y ajustar las preguntas de ejemplo (el procedimiento real de restablecer contraseñas, Citrix, etc.). Quien mantiene las preguntas: Informática (permiso de edición sobre la lista `PreguntasTI`).

## 50. Buzón de sugerencias: aviso por correo a Informática con Power Automate (noviembre 2026)

**Pedido:** que cada sugerencia enviada desde el buzón (sección 22) llegue por correo a `incidencias.informatica@sten.es`, con el asunto según el **Tipo**: «Sugerencia Intranet», «Problema Intranet», «Reconocimiento Intranet» (y «Otro Intranet»).

**Decisión:** se hace con un **flujo de Power Automate sobre la lista `Sugerencias`**, sin tocar el código ni pedir permisos nuevos. Se descartó enviar el correo desde el propio webpart con Microsoft Graph (`Mail.Send`): exigiría un permiso nuevo a nivel de tenant y el correo saldría desde la cuenta de quien escribe.

**Flujo (lo crea una persona en make.powerautomate.com; Claude no puede escribir en Power Automate):**
1. Crear → Flujo de nube automatizado → desencadenador SharePoint **«Cuando se crea un elemento»** → sitio `https://stensa.sharepoint.com/sites/Intranet`, lista `Sugerencias`.
2. Acción Office 365 Outlook **«Enviar un correo electrónico (V2)»**: Para = `incidencias.informatica@sten.es`; Asunto = expresión `concat(triggerOutputs()?['body/Tipo/Value'], ' Intranet')`; Cuerpo con Tipo, Comentario, fecha y (opcional) «Creado por».
3. Guardar y probar enviando una sugerencia desde el buzón.

**Detalles a tener presentes:**
- El flujo se ejecuta con la cuenta de quien lo crea (necesita poder leer la lista: los Propietarios tienen Control total). Agregar un **copropietario** para que no se detenga si esa persona se va.
- El correo sale **desde esa cuenta** (o desde un buzón compartido si se usa «Enviar desde un buzón compartido»). Si el buzón de incidencias genera tickets automáticamente, el solicitante sería esa cuenta; para identificar a quien sugiere, poner su nombre/correo en el cuerpo.
- Quien lea ese buzón verá lo que se incluya en el cuerpo: si se añade el nombre de quien envía, la visibilidad pasa a ser la del buzón de Informática y no solo la de los administradores del sitio (sección 22). Omitir «Creado por» mantiene el anonimato frente a ese buzón.
- Si se agrega una opción nueva a la columna `Tipo`, el asunto la usa sola («<Tipo> Intranet»).
