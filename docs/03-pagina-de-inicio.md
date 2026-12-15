# Página de Inicio: portada, accesos, mapa, avisos, directorio rápido y estilo

> Parte de la guía del proyecto STEN Intranet (SPFx). Las secciones conservan su numeración original; para el índice completo ver [README](README.md).

## 16. Webpart "Hero Bienvenida" (mensaje del CEO + video de YouTube + noticias destacadas)

Webpart nuevo e independiente (no reemplaza a `BienvenidaWebPart`), pensado como bloque visual fuerte para la parte de arriba de Inicio: tres columnas — mensaje/cita destacada con botón, video de YouTube embebido al centro, y una mini-lista de las 3 noticias más recientes a la derecha. Archivo: `src/webparts/heroInicio/HeroInicioWebPart.ts`.

**Por qué es un webpart aparte y no una modificación de Bienvenida:** así el usuario decide libremente en qué página(s) ponerlo (por ejemplo solo en Inicio) sin afectar el webpart de Bienvenida existente ni obligar a rehacer esa sección.

**Video de YouTube:** el campo `videoUrl` del panel de propiedades acepta el link normal que se copia del navegador o del botón "Compartir" de YouTube (`youtube.com/watch?v=...` o `youtu.be/...`) — el webpart lo convierte solo al formato de embed (`youtube.com/embed/ID`) con una expresión regular en `_obtenerEmbedUrl()`. No hace falta pegar manualmente la URL de embed.

**Noticias destacadas (columna derecha):** reutiliza la misma lista de SharePoint `Noticias` que ya usa `NoticiasWebPart` (sección 14) — mismo mecanismo de `spHttpClient`, mismos nombres de columna (`nombreLista`, `columnaImagen`). Muestra las 3 más recientes con imagen chica + título + resumen. Como comparte la fuente de datos, un tercero que agrega un ítem a la lista `Noticias` lo ve reflejado tanto acá como en el webpart de Noticias, sin ninguna configuración extra.

**Propiedades configurables:** etiqueta sobre el mensaje (ej. "Un mensaje del CEO"), el mensaje/cita, texto y URL del botón (si se deja la URL vacía, el botón no se muestra), el link de YouTube, y — para el panel derecho — nombre de lista, cantidad, URL de la página de Noticias y columna de imagen.

## 17. Webpart de Accesos rápidos (tarjetas visuales a las secciones del sitio)

Webpart nuevo e independiente, pensado para la parte de abajo de Inicio (o donde se quiera dentro del sitio): una grilla de tarjetas grandes, con ícono + etiqueta, que llevan directo a las mismas secciones que ya están en el menú de navegación — Noticias, Áreas, Documentos, Aplicaciones, Soporte TI, Directorio. Archivo: `src/webparts/accesosRapidos/AccesosRapidosWebPart.ts`.

**Por qué esto y no otra cosa de la sección 19:** de toda la lista de ideas para hacer Inicio más visual, esta es la única que resuelve algo real para quien usa el intranet a diario — reduce la fricción para llegar a lo que se busca — en vez de ser puramente decorativa/de marca (a diferencia de un contador de cifras o una galería de fotos, que refuerzan imagen pero no ayudan a nadie a encontrar un documento o el soporte de TI). Por eso se priorizó por sobre el resto de la lista.

**No hay que confundir esto con los quick-links de `BienvenidaWebPart`** (sección de "Bienvenido, [nombre]"): esos ya eran tarjetas con logo — pero de herramientas externas (Outlook, Teams, OneDrive, SIC4, Zoho, Tickets IT, Docuware). Este webpart nuevo es para las secciones **internas del propio sitio**, que hasta ahora solo existían como texto en el nav rojo de arriba (sección 12), sin ningún acceso visual en el cuerpo de Inicio.

**Íconos:** son SVG simples dibujados a mano (trazo genérico: sobre, edificio, carpeta, grilla de apps, auriculares, personas) en vez de íconos descargados de un banco/librería externa — misma razón que en el resto del proyecto (la política de red bloquea esas descargas, ver sección 18). No son logos de terceros, son formas genéricas en el color Rojo Sten.

**URLs configurables sin tocar código:** igual que con la lista `Noticias` (sección 14), la idea es que estas URLs se puedan corregir sin depender de programar. Por eso cada una es un campo de texto en el panel de propiedades (`urlNoticias`, `urlAreas`, `urlDocumentos`, `urlAplicaciones`, `urlSoporteTI`, `urlDirectorio`) en vez de estar fijas en el código — a diferencia del arreglo `navItems` de `StenHeaderApplicationCustomizer` (sección 12), que sigue siendo fijo en el código porque es una extensión que aplica a todo el sitio, no un webpart que se agrega y edita página por página.

**Valores por defecto** (en `AccesosRapidosWebPart.manifest.json`, dentro de `"properties"`):
```json
"properties": {
  "urlNoticias": "/sites/Intranet/SitePages/Noticias.aspx",
  "urlAreas": "#",
  "urlDocumentos": "#",
  "urlAplicaciones": "#",
  "urlSoporteTI": "#",
  "urlDirectorio": "#"
}
```
`urlNoticias` ya viene con la URL real (la misma que usa `NoticiasWebPart`), porque esa página ya existe. Las demás quedan en `#` hasta reemplazarlas —igual que los ítems pendientes del nav (sección 12)— desde el panel de propiedades del webpart una vez agregado a la página, sin necesitar un redeploy.

**Uso:** agregar el webpart a Inicio (o a cualquier página) desde el selector de webparts, y completar las URLs reales en el panel de propiedades a medida que cada página (Áreas, Documentos, Aplicaciones, Soporte TI, Directorio) esté lista.

## 18. Webpart de Directorio (buscador rápido de personas)

Webpart nuevo e independiente: un campo de búsqueda que, a medida que se escribe un nombre (con un pequeño debounce de 350ms para no disparar una consulta por cada tecla), muestra del lado derecho una grilla de fotos grandes (72px, circulares) con nombre y cargo/departamento debajo de cada una — cada tarjeta con foto es un link `mailto:` directo al email de esa persona (si el perfil tiene email cargado; si no, la tarjeta se muestra igual pero sin link). Archivo: `src/webparts/directorio/DirectorioWebPart.ts`.

**Layout en dos columnas, a pedido del usuario ("que se vea más visual, con las fotos"):** el panel izquierdo (angosto, ~260px) tiene el título, el buscador y el enlace opcional a "Ver directorio completo"; el panel derecho (el que más espacio ocupa) muestra siempre la grilla de resultados con fotos grandes — antes de escribir algo, muestra un ícono de personas y un mensaje invitando a buscar, en vez de quedar vacío.

**Por qué la foto no sale del mismo buscador que el nombre/cargo (y qué pasaba al principio):** la primera versión pedía la foto al mismo `_api/search/query` (columna `PictureURL`), y en la práctica casi todo el mundo aparecía con el mismo ícono gris genérico de "sin foto" — incluida gente que sí tiene una foto cargada. La causa: esa columna del buscador de SharePoint **siempre** devuelve una URL válida, aunque la persona nunca haya subido una foto — en ese caso la URL apunta al ícono gris genérico de SharePoint (una imagen real, no un error), así que el código no tenía forma de distinguir "tiene foto" de "no tiene foto": la condición era simplemente "¿hay una URL?" y siempre la había.

**Se probaron dos alternativas sin Microsoft Graph, y ninguna funcionó de verdad — esto quedó confirmado probándolo en vivo.** Primero se intentó con `_api/SP.UserProfiles.PeopleManager/GetPropertiesFor(accountName=@v)` (una API nativa de SharePoint, sin permisos extra), asumiendo que su propiedad `PictureUrl` vendría vacía para quien no tiene foto — igual que se había asumido antes con el campo `PictureURL` del buscador. Las dos veces, al probarlo contra el sitio real, pasó lo mismo: **hasta personas que sí tienen una foto real cargada** (confirmado comparando con el webpart nativo de Organigrama de SharePoint, que a esas mismas personas les mostraba su foto) **aparecían con el ícono gris genérico** en este webpart. O sea que esas dos APIs devuelven una URL de foto que no es la foto real de la persona, sea cual sea su estado.

**Por qué pasa esto en este tenant, y por qué el Organigrama nativo sí puede:** en un tenant moderno "cloud-only" como el de STEN, la foto de perfil real de cada persona (la que se carga desde Teams, Outlook o office.com) vive en Entra ID/Exchange — no en el repositorio clásico de fotos de perfil de SharePoint (el que usan `_api/search/query` y `SP.UserProfiles.PeopleManager`, pensado para una época donde la foto se sincronizaba a una biblioteca "User Photos" dentro del sitio). Esa ubicación moderna **solo la puede leer Microsoft Graph**. El propio webpart de Organigrama, al ser un componente de Microsoft, ya viene con ese acceso a Graph aprobado de fábrica — nuestra solución, al ser custom, necesita que se apruebe una vez.

**Por eso se volvió a la versión con Microsoft Graph** (`GET /users/{email}/photo/$value`) — es la única de las tres que, al probarla, mostró las fotos reales correctamente: responde con la imagen si la persona tiene foto, y **404** si no tiene ninguna (a diferencia de las otras dos APIs, que siempre devuelven algo). Con eso, el webpart pinta primero el círculo de iniciales en Rojo Sten para todos, y en paralelo le pide la foto a Graph para cada persona (por su email); si Graph la encuentra, recién ahí reemplaza el círculo por la foto real.

**Esto requiere un permiso nuevo, que un administrador tiene que aprobar una sola vez.** Se declara en `config/package-solution.json`:
```json
"webApiPermissionRequests": [
  { "resource": "Microsoft Graph", "scope": "User.Read.All" }
]
```
Ese permiso queda **pendiente de aprobación** recién cuando la solución se sube al catálogo de aplicaciones (sección 12, paso 4) — no durante `npm run start` en el workbench, así que probar esto en el workbench puede seguir mostrando solo iniciales (Graph responde 403 hasta que el permiso esté aprobado). Para aprobarlo: **Centro de administración de SharePoint → Más características (o "Avanzado") → Acceso a la API** ("API access") — ahí aparece una solicitud pendiente para "Microsoft Graph — User.Read.All".

**Importante, confirmado al probarlo con STEN:** aprobar esa solicitud pidió un tipo de administrador distinto al que ya se tenía — un "Administrador de SharePoint" solo, **no alcanza**. Conceder un permiso de Microsoft Graph es una acción a nivel de Entra ID (Azure AD), así que hace falta alguien con rol de **Administrador global** (Global Administrator) en Entra ID, o al menos **Administrador de aplicaciones en la nube** (Cloud Application Administrator) con consentimiento administrativo habilitado. Si la cuenta que están usando es "solo" Administrador de SharePoint, va a pedir elevar el rol o pedirle a otra persona con ese rol de Entra ID que apruebe la solicitud. **Esto quedó pendiente en STEN** — el webpart de Directorio funciona bien mostrando nombre/cargo/departamento/email y las iniciales en Rojo Sten mientras tanto; las fotos reales se van a activar solas en cuanto alguien con ese rol apruebe el permiso, sin tocar código de nuevo.

Subir versiones nuevas del `.sppkg` después no requiere volver a aprobar nada, salvo que se agregue un permiso distinto.

No hay forma de evitar ese paso y tener fotos reales correctas en este tenant (cloud-only, como se explicó arriba) — las dos alternativas "sin permiso" se dejan documentadas acá para no volver a probarlas de nuevo más adelante creyendo que son una opción.

**Por qué usa la búsqueda de SharePoint y no una lista propia (como Noticias):** a diferencia de las noticias, los datos de cada persona (nombre, cargo, departamento, foto, email) **ya existen** en el perfil de usuario de SharePoint/Microsoft 365 — los mantiene al día el propio directorio de Microsoft 365 (Entra ID) cuando entra o cambia alguien de puesto. Crear una lista `Directorio` aparte hubiera significado mantener a mano una copia de esos mismos datos, que se desactualiza apenas alguien cambia de cargo o entra personal nuevo. En cambio, consultando `_api/search/query` (la búsqueda de SharePoint, filtrada a resultados de tipo "persona" con el `sourceid` fijo `b09a7990-05ea-4af9-81ef-edfab16c4e31`, el ID estándar de "Local People Results" en cualquier tenant de SharePoint Online) el webpart siempre muestra el dato vigente, sin mantenimiento.

**Mismo mecanismo de permisos que el resto del proyecto, salvo para la foto:** la búsqueda de nombre/cargo/departamento/email usa `this.context.spHttpClient` con la sesión de quien esté viendo la página — no requiere ningún registro de app en Entra ID ni permiso adicional (misma razón que se usó para evitar PnP PowerShell en la sección 10.F), y cualquiera que pueda buscar personas en el sitio puede usar este buscador. La única excepción es la foto, que sí necesita el permiso de Microsoft Graph explicado arriba.

**Propiedades que se completan en el panel de propiedades del webpart:** `urlPaginaDirectorio` — la URL a la página de "Directorio completo" (si existe una vista más completa en el sitio), para el enlace "Ver directorio completo →" que aparece debajo de los resultados. Se deja en `#` por defecto hasta que esa página exista.

**Si algún dato no aparece (cargo, departamento o foto vienen vacíos):** eso depende de qué tan completo esté el perfil de usuario de cada persona en Microsoft 365/Entra ID (no es algo que se configure desde este webpart) — falta que la persona (o RRHH/IT) complete esos campos en su perfil de Microsoft 365 para que se vean acá.

## 19. Fondo/franja de marca para el encabezado — probado y descartado (historial, por si se retoma)

Esta sección documenta dos intentos de darle más identidad visual al encabezado, ambos **implementados, probados y finalmente sacados a pedido del usuario** — queda como historial para no repetir el mismo camino sin necesidad, no como algo activo en el código actual. Hoy `StenHeaderApplicationCustomizer` vuelve a ser solo el nav rojo con el logo (sección 12): sin fondo de página, sin franja decorativa con foto.

**Intento 1 — fondo de marca en toda la página (`_aplicarFondoGlobal()`):** aplicaba un `background-image` al `body` con un patrón SVG dibujado en código (una grilla que evocaba módulos/puntos de anclaje de un panel de encofrado), forzando `.CanvasZone` / `.CanvasSection` / `.ControlZone` a transparente para que se viera detrás del contenido. Probado en el sitio real, **no se veía en absoluto** — ni con el SVG chico original, ni con una segunda versión más grande y con `!important` + selectores `[class*="CanvasZone"]` (más robustos ante los nombres de clase con sufijo autogenerado que usa el canvas moderno de SharePoint, ej. `CanvasZone_170a1f16`). El sitio seguía viéndose completamente blanco — causa más probable: algún otro contenedor opaco, por encima del canvas y no identificado, sigue pintando blanco sin importar qué se le fuerce a `body` o al canvas.

**Intento 2 — franja `.stenBanda` con foto real, debajo del nav:** en vez de pelear contra un fondo de página incierto, se agregó un bloque `.stenBanda` (foto de obra real + degradé oscuro + titular "STEN Formwork Systems") **dentro del mismo placeholder `Top`** que ya renderiza el nav de forma confiable — inspirado en el hero de `stenformwork.com` (foto real a ancho completo + degradé + titular corto), sin adoptar su menú de navegación. Esto sí se veía correctamente (se validó con una vista previa antes de subir el código), pero el usuario pidió sacarlo por completo: no era lo que estaba buscando para el encabezado. Se revirtió `StenHeaderApplicationCustomizer.ts` a su versión simple (solo `.stenNav`, sin `.stenBanda` ni el import de `fotoEncofrado`).

**Fotos que quedaron guardadas sin usar:** `foto-encofrado-obra.jpg` y `foto-obra-aerea.jpg` siguen en `src/extensions/stenHeader/assets/` (subidas por el usuario, redimensionadas a 1600px de ancho) pero **ya no están referenciadas en ningún lado del código**. Quedan disponibles para si más adelante se quiere usar una foto real en otro lugar — por ejemplo la "galería de obras/proyectos destacados" de la sección 18 — sin tener que volver a pedírselas a STEN.

**Por qué no se pudieron descargar fotos de bancos de imágenes ni del sitio público:** se confirmó (con `curl` contra `images.unsplash.com` y contra `stenformwork.com`, revisando `$HTTPS_PROXY/__agentproxy/status`) que la política de red de la organización bloquea la descarga de imágenes externas tanto desde el entorno en la nube usado para programar como desde la red/PC de STEN — no es un problema puntual de un dominio, es un bloqueo general de salida a internet para este tipo de contenido. Si en el futuro se necesita una foto real para algo, la única vía es que alguien de STEN la suba directamente al chat.

**Lección para futuras secciones visuales de este proyecto:** si un elemento visual no aparece en el sitio real aunque el código esté bien y compile, antes de seguir peleando con selectores CSS contra el canvas interno de SharePoint (clases con sufijo autogenerado, contenedores no documentados que pueden tapar el fondo del `body`), conviene primero intentar renderizarlo **dentro de un placeholder de extensión** (`Top` o `Bottom`, secciones 12 y 15) — es contenido que SPFx garantiza que se inserta y se ve, en vez de depender de ganarle la carrera de especificidad CSS a los estilos internos de SharePoint. Eso sí funcionó (intento 2); que después se haya sacado fue una decisión de diseño del usuario, no una limitación técnica.

## 20. Webpart de Avisos urgentes (carrusel de tarjetas con imagen y vencimiento)

Webpart independiente para comunicados cortos y temporales (corte de energía, simulacro, mantenimiento de sistemas). Se muestra arriba de la página **Noticias** (zona 1) y se puede poner también en Inicio. Archivo: `src/webparts/avisosUrgentes/AvisosUrgentesWebPart.ts`.

**Rediseño (octubre 2026):** antes eran franjas de color a todo el ancho con botón "✕". Ahora es un **carrusel que se desliza hacia los lados** con tarjetas que llevan imagen:
- Pista horizontal con `scroll-snap-type: x mandatory`; cada tarjeta mide 340px (máx. 82vw en móvil, para que se asome la siguiente). En móvil se desliza con el dedo; en escritorio aparecen botones redondos ‹ › que se desactivan al llegar al principio o al final.
- Cada tarjeta: imagen (o, si no tiene, un degradé con ícono según la severidad), etiqueta de color (**Urgente** Rojo Sten `#D70D17`, **Advertencia** ámbar `#F5A623`, **Info** Gris Sten `#282323`), título, detalle, "Vigente hasta el <fecha>" y, si hay, enlace "Ver más →".
- Encabezado con un punto rojo que late y el título (propiedad `titulo`, por defecto "Avisos urgentes").
- Orden: Urgente → Advertencia → Info, y dentro de cada grupo por vencimiento más próximo.
- Si no hay avisos vigentes el webpart **no muestra nada**. Se quitó el botón "✕" y el `sessionStorage`: el aviso desaparece solo al vencer.
- Seguridad: todo el texto se escapa y los enlaces/imágenes solo se aceptan si son `http(s)` o rutas que empiezan con `/`. La imagen acepta URL simple, `{Url}` o el JSON de la columna nativa Imagen.

**Lista `AvisosUrgentes`** (columnas): `Title` (el titular), **FechaVencimiento** (fecha y hora, obligatoria), **Severidad** (Urgente/Advertencia/Info), y las tres nuevas: **Detalle** (texto plano), **Imagen** (hipervínculo con formato imagen) y **Enlace** (hipervínculo, opcional). La consulta pide `FechaVencimiento ge <ahora>`; si las columnas nuevas no existen, reintenta solo con Title/Fecha/Severidad (por eso no se rompe antes de ejecutar el script).

**Script:** `C:\mi-webpart\scripts\provision-avisos.js` (se pega en la consola del Intranet, abierta en la página Noticias, después de subir el `.sppkg` 1.0.0.3). Es repetible: agrega las columnas que falten, sube 5 ilustraciones SVG con los colores de STEN a *Activos del sitio / avisos* y crea 5 avisos "[Ejemplo]" solo si la lista está vacía (flag `CREAR_EJEMPLOS`). La página Noticias no cambia: su instancia ya lee `AvisosUrgentes`.

**Cómo crear un aviso real:** lista `AvisosUrgentes` → Nuevo → título corto, severidad, fecha de vencimiento, detalle (1-2 frases), imagen (opcional; ideal horizontal 800×450) y enlace (opcional). Al pasar la fecha de vencimiento desaparece solo. Borrar los "[Ejemplo]" al publicar los reales.

**Permisos:** mismo criterio que Noticias — solo Comunicaciones/IT (o el grupo de editores) con permiso de Colaborar sobre la lista; el resto solo lee.

## 21. Ideas para hacer Inicio más visual (y otras, más funcionales)

Lista de posibles agregados a la página de Inicio. Las primeras (marca/imagen) buscan reforzar la identidad de STEN sin sobrecargar la página (coherente con el tono fotográfico del manual: "tomas limpias, sin recargar la escena"); más abajo, otra tanda pensada directamente para el uso diario del intranet, no solo la imagen. Tachadas, las que ya se implementaron:

**Imagen de marca:**
- **Contador de cifras clave**: tarjetas con números grandes (años en el mercado, proyectos entregados, países donde opera STEN, m² de encofrado instalados) — refuerza la escala de la empresa de un vistazo.
- **Galería de obras/proyectos destacados**: carrusel de fotos reales de proyectos de STEN (a diferencia de la franja decorativa de la sección 19, acá se suman más fotos reales y propias de la empresa, no de stock — `foto-obra-aerea.jpg`, ya guardada en assets pero sin usar, es una buena candidata para arrancar esta galería).
- **Certificaciones y normativas de calidad**: fila de logos/sellos (ISO u otras certificaciones que tenga STEN) — refuerza "calidad" y "profesionalidad", valores que el manual de marca menciona explícitamente.
- **Mapa de oficinas más destacado**: ya existe `MapaGlobalWebPart` — si hoy está más abajo en la página, subirlo cerca del encabezado para que sea de lo primero que se ve (refuerza presencia internacional).

**Uso diario / funcional:**
- ~~**Accesos rápidos más visuales**~~ — implementado (ver sección 17, `AccesosRapidosWebPart`): tarjetas grandes con ícono a Noticias, Áreas, Documentos, Aplicaciones, Soporte TI y Directorio.
- ~~**Buscador rápido del Directorio**~~ — implementado (ver sección 18, `DirectorioWebPart`): campo de búsqueda por nombre con tarjetas de contacto (foto, cargo, departamento, email), alimentado por el perfil de usuario de SharePoint/Microsoft 365.
- ~~**Avisos urgentes**~~ — implementado (ver sección 20, `AvisosUrgentesWebPart`): banners cortos con fecha de vencimiento, para comunicados de vida corta.
- ~~**Buzón de sugerencias**~~ — implementado (ver sección 22, `StenBuzonSugerenciasApplicationCustomizer`): botón flotante en todo el sitio con un formulario corto; solo lo pueden ver los administradores del sitio (no es anónimo, pero sí de visibilidad restringida).
- **Indicador de seguridad (HSE)**: común en empresas de construcción/ingeniería — días sin incidentes, tips de seguridad del mes. Pendiente: falta el dato inicial y quién lo va a mantener actualizado.
- **Reconocimientos o novedades de RRHH (cumpleaños/aniversarios)**: en pausa a pedido del usuario — depende de que RRHH decida si quiere mostrar esto o no antes de construirlo.

Los que siguen sin marcar quedan como opciones para ir sumando de a una, según cuál priorice STEN primero.

## 30. Nuevo estilo visual, alineado con la web de STEN (octubre 2026)

**Motivo:** la web `stenformwork.com` se rediseñó (7 oct. 2026) y se pidió que la intranet se parezca en la estética (menús y estructura se mantienen). Se leyó la web nueva con el navegador del panel.

**Rasgos de la web nueva que se copiaron:** fondo de página gris muy claro `#F7F7F8`; texto `#313131`; tarjetas blancas **sin borde, esquinas de 20px**; títulos de sección muy grandes en negrita (la web usa 50px); hero oscuro con título blanco de 64px y **botón rojo en píldora** (`#DA1F26`, radio 50px); tarjetas de acceso grandes (~385px) con foto de fondo, etiqueta pequeña, título de 31px, y un círculo "+" que gira al pasar el mouse; hover con elevación suave. Tipografía: la web usa Helvetica Neue/Roboto; en la intranet se mantiene **Arimo** (marca) con respaldo a Helvetica Neue.

**Qué cambió (paquete 1.0.0.11):**
- `BienvenidaWebPart` → portada: tarjeta redondeada con la foto de obra (`assets/hero-obra.jpg`), velo oscuro, "Bienvenido, {primer nombre}" en grande, subtítulo, botón rojo (por defecto "Ver noticias" → `Noticias.aspx`) y las 7 apps en píldoras blancas. Propiedades nuevas en el panel: `subtitulo`, `textoBoton`, `urlBoton`, `imagenFondo`. No es de borde a borde (el lienzo de SharePoint no lo permite sin trucos); es una tarjeta del ancho del contenido.
- `AccesosRapidosWebPart` → 6 tarjetas grandes con **foto de fondo** (recortes de las dos fotos de obra, `assets/tile-*.jpg`), montadas sobre el borde inferior de la portada con un margen negativo (`.acc { margin-top: -100px }`; en móvil -50px). Cada foto se puede cambiar pegando una URL en las propiedades `imgNoticias`, `imgAreas`, `imgDocumentos`, `imgAplicaciones`, `imgSoporteTI`, `imgDirectorio` (por ejemplo una imagen subida a "Activos del sitio"). Ya no tiene el título "Accesos rápidos" (propiedad `titulo` opcional).
- Fondo gris: `StenHeaderApplicationCustomizer` inyecta `.CanvasZone { background-color: #F7F7F8 !important; }` junto con el CSS que oculta el encabezado nativo.
- Resto de webparts (Noticias, detalle de noticia, Avisos urgentes, mensaje del CEO/video, Mapa global, buscador rápido de Directorio, Áreas, Documentos, Aplicaciones, Soporte TI, Directorio): tarjetas a 20px, bordes quitados, botones en píldora, títulos de 34–40px en negrita sin la barra roja lateral, introducciones de 18px, buscadores con radio de 14px. El mensaje del CEO/video/noticias pasó de una sola franja a **tres tarjetas separadas**. El mapa quedó dentro de una tarjeta blanca.
- Se aplicó con un script de una sola vez (`scripts/restyle.py`, ya aplicado y retirado del repositorio; queda en el historial de git) más ajustes manuales.

**Para cambiar el estilo después:** los valores clave (radio 20px, rojo `#DA1F26`, fondo `#F7F7F8`) están repetidos en el CSS de cada webpart (no hay hoja de estilos común, porque cada webpart es independiente).

## 31. Portada a ancho completo, como la web de STEN (octubre 2026)

**Pregunta:** ¿hay que crear la portada como "otra cosa" y no como webpart para que ocupe toda la página? **No.** Sigue siendo el webpart `Bienvenida`; lo que limita el ancho es la **columna de contenido** del lienzo de SharePoint (~1.236 px máx.), no el tipo de componente. (Una "página completa" SPFx / aplicación sería mucho más trabajo y perdería la edición y el resto de secciones.)

**Cómo se resolvió (paquete 1.0.0.12), en tres piezas:**
1. **Ruptura de columna con código** (`BienvenidaWebPart._ajustarAnchoCompleto`): en modo lectura mide el contenedor de desplazamiento de la página (`[data-automation-id="contentScrollRegion"]`) y fija al webpart un margen izquierdo negativo y un ancho igual al de ese contenedor (se mide el ancho útil, **sin** la barra de desplazamiento, para no provocar scroll horizontal; `100vw` sí lo provocaría). Se recalcula al redimensionar la ventana (`resize` + `ResizeObserver`). Se verificó en vivo sobre el Inicio: antes 1.092 px de ancho (inicio 113), después 1.156 px = ancho exacto de la página (inicio 81). Todos los ancestros del webpart tienen `overflow: visible`, por eso funciona. **En modo edición no se aplica** (se queda en la columna para no tapar las barras de edición).
2. **Manifiesto:** `"supportsFullBleed": true` en `BienvenidaWebPart.manifest.json`. Permite además colocarlo, si algún día se prefiere, en una **sección de ancho completo** nativa (Editar → "+" sobre la primera sección → *Sección de ancho completo*); dentro de ella el ajuste de código vale 0 y no estorba. Solo existe en sitios de comunicación y la sección de ancho completo va arriba del todo.
3. **Diseño:** el hero pierde el radio y la tarjeta, mide **620 px de alto mínimo** (como la web) y su contenido (`.bv-in`) queda centrado a 1.268 px máx. con 32 px de margen lateral, para alinearse con las tarjetas de Accesos rápidos que se montan encima (`margin-top:-100px`). Móvil: 40/20/110 px de relleno.
4. **Franja del título del sitio:** `StenHeaderApplicationCustomizer` ahora también oculta `#spSiteHeader` (la fila "Intranet / Navegación Editar", 44 px), para que la portada quede pegada a la barra roja. La barra de comandos de SharePoint (`#spCommandBar`: Nuevo, Detalles de la página, Editar…) **se deja**: solo la ven quienes pueden editar y es necesaria para editar.

**Lo que no se puede quitar:** la barra superior de Microsoft 365 (buscador, notificaciones) y la barra lateral izquierda de aplicaciones (Descubrir, Publicar…) son de SharePoint; la intranet queda entre ambas. Para que la portada ocupe el 100 % de la ventana del navegador habría que ocultar también esa barra lateral (no se hizo; se puede evaluar).

**Despliegue:** solo hay que recompilar y subir el paquete (`npm run build`, subir `mi-webpart.sppkg` al catálogo y pulsar **Implementar**; ver el recuadro "Subir el paquete: no basta con cargarlo" al final de esta sección). **No hace falta cambiar nada en la página** ni correr scripts; el webpart ya está puesto en el Inicio.

**Accesos rápidos de esquina a esquina (paquete 1.0.0.14).** Pedido del usuario tras ver el hero a ancho completo: que las 6 tarjetas se distribuyan de borde a borde de la página, no en la cuadrícula centrada de 3×2. `AccesosRapidosWebPart` usa la misma ruptura de columna que la portada (mide `contentScrollRegion`, margen izquierdo negativo y ancho = `clientWidth`; no se aplica en modo edición; `ResizeObserver` + `resize`) y deja 20 px de margen a cada lado (`.acc { padding: 0 20px 40px }`). Columnas según el ancho de la ventana: **≥1500 px → 6 en una fila** (tarjetas ~290×400, gap 16 px, título 27 px, el "+" arriba a la derecha); **1000–1499 px → 3+3**; **≤1000 px → 2 columnas**; **≤620 px → 1 columna** (con `margin-top:-50px`). Para ajustar: el margen exterior es el `padding` lateral de `.acc` (0 = pegado al borde de la ventana); el umbral de las 6 en fila es `@media (min-width: 1500px)` (bajarlo a 1300px las pone en una fila también en portátiles, pero más angostas); el alto de las tarjetas es `.acc-card { min-height }`. Se verificó en una vista previa con Chromium a 1860, 1280 y 390 px sin desbordes ni errores. Se agregó también `DisplayMode` al import de `@microsoft/sp-core-library`.

**Subir el paquete: no basta con cargarlo.** En el catálogo del Intranet, después de cargar el `.sppkg` hay que pulsar **Implementar** (si no, la versión nueva queda subida pero no activa y la página sigue igual: pasó con la 1.0.0.13). Comprobación sin mirar la página: `_api/web/GetFolderByServerRelativePath(decodedurl='/sites/Intranet/AppCatalog')/Files?$expand=ListItemAllFields` → `AppVersion` debe ser la nueva e `IsClientSideSolutionCurrentVersionDeployed` debe ser `true`. Después, Ctrl+F5 en la página.

## 33. Mapa global a ancho completo, como la web de STEN (octubre 2026)

**Pedido:** reemplazar el mapa de puntos anterior por uno como el de `stenformwork.com`: mapa mundial de borde a borde, con las tres cifras a la izquierda (9 Países · 30 Delegaciones · 25 Centros logísticos), puntos rojos con halo y etiquetas blancas "STEN País". Se reescribió `MapaGlobalWebPart` (`src/webparts/mapaGlobal/`, paquete **1.0.0.15**); sigue siendo el mismo webpart y el mismo lugar en Inicio.

**Cómo está hecho:**
- **Mapa en SVG** (antes era un canvas de puntos): países de `world-atlas/countries-110m.json` (sin la Antártida) dibujados con `d3-geo` en gris muy claro `#E7E7EA` con fronteras blancas, proyección **Miller** (la de la web; menos deformación polar que Mercator) y un velo blanco que desvanece el lado derecho y el borde inferior. No requiere imágenes ni descargas externas.
- **Ancho completo:** misma técnica de las secciones 31 y 32 (mide `contentScrollRegion`, margen izquierdo negativo, `ResizeObserver` + `resize`, no se aplica en modo edición). Manifiesto con `"supportsFullBleed": true`.
- **Encuadre según el ancho:** ≥1700 px mundo completo (lng −170…180); 901–1699 px de Alaska a Asia occidental (el mapa se ve más grande y las etiquetas caben); ≤900 px solo América + Iberia con las cifras en una fila sobre el mapa; <620 px sin etiquetas, con una leyenda de países debajo.
- **Etiquetas sin pisarse:** tras pintar, cada etiqueta se coloca a la derecha (o izquierda, `izquierda: true`) de su punto; si choca con otra o con las cifras, prueba el otro lado y pequeños desplazamientos verticales; si queda lejos de su punto se une con una línea fina. Al pasar el mouse por un punto se resalta su etiqueta en rojo. Los halos laten suavemente (se desactiva con "reducir movimiento").
- **Cifras y título editables** desde el panel de propiedades: `titulo` (vacío = sin título), `cifra1`/`texto1` (por defecto = nº de países de la lista), `cifra2`/`texto2` (30 Delegaciones), `cifra3`/`texto3` (25 Centros logísticos).
- **Oficinas:** lista `oficinas` al inicio de la clase (país, ciudad, lat, lng, `sede: true` = punto grande —España, México y Colombia—, `izquierda: true`). Agregar o mover una oficina = editar esa lista y recompilar. Las coordenadas son las de ciudades (Barcelona, Lisboa, CDMX, Ciudad de Guatemala, Santo Domingo, Bogotá, Quito, São Paulo, Nueva York); en la web oficial el punto de EEUU está más al oeste, se ajusta cambiando lat/lng.
- Verificado en vista previa con Chromium a 1860, 1720, 1500, 1280, 1024, 780 y 390 px, sin desbordes ni errores, y con `tsc --strict` limpio.

**Despliegue:** `npm run build`, subir `mi-webpart.sppkg` 1.0.0.15 al catálogo y **Implementar**, Ctrl+F5 en Inicio. No hay que tocar la página (el webpart ya está puesto). Copia del archivo anterior (mapa de puntos en canvas) guardada fuera del proyecto por si se quisiera volver.

## 34. Inicio: Directorio, mensaje del CEO + video + noticias y Noticias a ancho completo (octubre 2026)

**Pedido:** que esas tres secciones del Inicio (buscador rápido de Directorio; bloque mensaje del CEO / video / noticias destacadas; sección Noticias) tengan **tarjetas más grandes y apropiadas** y abarquen **toda la página**, como ya hacen la portada, los Accesos rápidos y el Mapa. Paquete **1.0.0.16**.

**Pieza común nueva:** `src/common/anchoCompleto.ts` — función `anchoCompleto(anfitrion, selector, modoActual)` que aplica la ruptura de columna (sección 31) a cualquier bloque: mide `contentScrollRegion`, margen izquierdo negativo + ancho = `clientWidth`, no actúa en modo edición, recalcula con `resize` y `ResizeObserver`; devuelve `{ actualizar(), liberar() }` (se llama `liberar()` en `onDispose`). Los tres webparts la importan con `'../../common/anchoCompleto'`. Los webparts anteriores (Bienvenida, Accesos, Mapa, Portada de área) llevan su propia copia del código; si se tocan, conviene pasarlos a esta función.

**Directorio (`DirectorioWebPart`):** una **tarjeta blanca grande** (20 px de radio, relleno 48×52) a todo el ancho: a la izquierda título de 44 px, frase, buscador grande en píldora (foco con borde rojo) y botón rojo "Ver directorio completo →"; a la derecha los resultados como tarjetas de **96 px de foto/iniciales**, nombre de 16 px y cargo. Bajo 900 px las dos zonas se apilan; en móvil, 2 resultados por fila. La lógica de búsqueda, Graph y fotos no cambió.

**Mensaje del CEO + video + noticias (`HeroInicioWebPart`):** tres tarjetas a todo el ancho con 20 px de margen. **≥1600 px**: tres columnas (mensaje 1fr · video 1,8fr · noticias 1,1fr), el video en 16:9. **1100–1599 px**: fila 1 = mensaje + video, fila 2 = las noticias destacadas en tres columnas. **≤1100 px**: el video arriba a todo el ancho, y mensaje + noticias debajo; **≤700 px**: una columna. Mensaje en negrita cursiva con comillas grandes decorativas en rojo y botón en píldora. Noticias destacadas con encabezado "Noticias destacadas · Ver todas →" (usa `urlPaginaNoticias`), miniatura de 92 px (degradado de marca si no hay imagen), fecha, título de 18 px y resumen de 2 líneas. El video se mantiene en proporción con un espaciador (`::before` de 56,25 %): no se usa `aspect-ratio`, porque en una rejilla con `stretch` transfería la altura al ancho mínimo y desbordaba la página. Se corrigió además que las noticias se cortaban a una sola (había `<p>` dentro de `<a>`) y ahora todos los textos de la lista se escapan.

**Noticias del Inicio (`NoticiasWebPart`, modo `compacto`):** solo este modo va de borde a borde; la página Noticias (`pagina`/`destacado`) conserva su columna de 1100 px. Título de 44 px y botón rojo "Ver todas →"; **tarjetas grandes** en rejilla de 3 columnas (2 bajo 1000 px, 1 bajo 640 px) con imagen alta (200–300 px, zoom suave al pasar el mouse), **etiqueta de categoría** sobre la imagen, fecha, título de 24 px, resumen de 3 líneas y "Leer más →". Si la noticia no tiene imagen se muestra un **degradado de marca** (gris → rojo) en vez de dejar el bloque vacío.

**Despliegue:** `npm run build`, subir `mi-webpart.sppkg` 1.0.0.16 al catálogo, **Implementar**, Ctrl+F5. No hay que tocar la página. Copias de los archivos anteriores guardadas fuera del proyecto por si se quisiera volver.

## 37. Avisos urgentes pasan al Inicio, a ancho completo (octubre 2026)

**Pedido:** sacar los Avisos urgentes de la página Noticias y ponerlos en el **Inicio, debajo del mensaje del CEO + video**, con el diseño nuevo y a todo el ancho. Paquete **1.0.0.19**.

**Webpart (`AvisosUrgentesWebPart`):** ahora usa `anchoCompleto` (sección 34; se vuelve a medir cuando los avisos terminan de cargar, porque el bloque está oculto hasta entonces) y `esc` de `noticiasUtil.ts`. Diseño alineado con las demás secciones del Inicio: título de 44 px con el punto rojo que pulsa, flechas de 48 px (rojo al pasar el mouse), **tarjetas grandes de 20 px de radio**: **3 a la vez** en pantalla grande, 2 bajo 1000 px y 1 (con la siguiente asomando) bajo 640 px; imagen o fondo de color con ícono de 84 px (200–280 px de alto), chip de severidad, título de 24 px, detalle de 16 px, "Vigente hasta…" y "Ver más →". Se mantiene la lógica: solo avisos vigentes, orden urgente → advertencia → info y luego el que vence antes; si no hay avisos, no se muestra nada.

**Páginas:** `scripts/provision-avisos-inicio.js` (se pega en la consola del Intranet, repetible): en el **Inicio** inserta el webpart justo después de "Hero Bienvenida (mensaje + video + noticias)" y antes de Noticias (misma zona, los siguientes bajan un puesto en `controlIndex`); en **Noticias.aspx** lo quita y deja el slider como primer bloque. Orden final del Inicio: Bienvenida · Accesos rápidos · Mapa global · Directorio · Hero (CEO + video + noticias destacadas) · **Avisos urgentes** · Noticias.

**Despliegue:** `npm run build`, subir `mi-webpart.sppkg` 1.0.0.19, **Implementar**, y luego pegar el script en la consola del Intranet; Ctrl+F5. Copia del archivo anterior guardada fuera del proyecto (`bak_noticias_1014`).

## 44. Noticias suben justo debajo de la portada, tarjetas más grandes (noviembre 2026)

**Pedido:** que las noticias queden **antes** de las tarjetas de acceso (Noticias · Áreas · Documentos · Aplicaciones · Soporte TI · Directorio), con las mismas tarjetas pero **más grandes y más atractivas**, de forma que se vean inmersas en la portada. Paquete **1.0.0.28**.

**Orden nuevo del Inicio:** Bienvenida · **Noticias** · Accesos rápidos · Mapa global · Directorio · Hero (CEO + video + noticias destacadas) · Avisos urgentes. La sección Noticias se **mueve** (no se duplica): ya no queda al final.

**Qué cambió en el código:**
- `NoticiasWebPart` (modo `compacto`): propiedad nueva `sobrePortada` (por defecto activa; interruptor en el panel «Subir sobre la portada»). Con ella, el bloque lleva `margin-top: -190px` (−100 px en móvil) y `z-index: 3`: el título «Noticias» (blanco, con sombra) queda sobre la foto de la portada y las tarjetas montan su borde inferior. Tarjetas: radio 24 px, sombra, foto de 250–400 px de alto (`clamp(250px, 23vw, 400px)`), etiqueta de categoría en píldora roja, título de 28 px, resumen de 17 px, «Leer más →» que se abre al pasar el mouse, separación de 24 px, elevación de 6 px al pasar el mouse. Con `sobrePortada` en falso vuelve a verse como bloque normal.
- `BienvenidaWebPart`: degradado oscuro en la parte baja de la portada (`.bv-hero::after`, 300 px) para que el título blanco de Noticias se lea sobre cualquier foto; `.bv-in` con `z-index: 1`.
- `AccesosRapidosWebPart`: ya **no** se superpone a la portada (antes `margin: -100px 0 0`; ahora `margin: 0` con 8 px de relleno superior), porque ahora van debajo de las noticias.
- `scripts/mover-noticias-arriba.js`: se pega en la consola del Inicio (repetible); reordena el lienzo de `TopicHome.aspx` poniendo Noticias como primer bloque de la zona de contenido y renumera los demás. Si no gusta: Historial de versiones → Restaurar.

**Orden de despliegue:** 1) `npm run build`, subir `mi-webpart.sppkg` 1.0.0.28 al catálogo del Intranet (y al del tenant) → **Implementar**; 2) pegar `mover-noticias-arriba.js` en la consola del Inicio; 3) Ctrl+F5. (Si se ejecuta el script antes que el paquete, las noticias suben pero sin el montaje sobre la portada hasta implementar.)

**Para ajustar:** cuánto montan sobre la portada = el `-190px` de `.noticias.compacto.sobre` (más negativo = suben más; la portada tiene 200 px de relleno inferior); oscuridad del degradado = los `rgba(20,17,17,…)` de `.bv-hero::after`.

**Ajuste (1.0.0.29): las noticias del Inicio pasan a ser un carrusel.** Pedido: que la sección fuera un *slide* como «Últimos lanzamientos» de stenformwork.com, manteniéndola montada sobre la portada.
- `NoticiasWebPart` (modo `compacto`): la **noticia activa va al centro** (tarjeta de hasta 800 px, `clamp(300px, 46vw, 800px)`) y las vecinas **asoman a los lados**, más pequeñas (escala .93) y atenuadas. Debajo: flechas redondas y **puntos** (el activo en rojo). Es **infinito**: la lista se repite tres veces en la fila y, al terminar cada desplazamiento, si se salió de la copia del medio se salta en seco a la equivalente (sin que se note). Avanza solo cada 6,5 s y se detiene con el mouse o el teclado encima; también se desliza con el dedo o arrastrando; tocar una vecina primero la centra. En móvil: tarjeta de 82 vw y sin flechas (quedan los puntos). Respeta «reducir movimiento» y no avanza solo en modo edición.
- Sigue montado sobre la portada (`sobrePortada`, sección 44). Imagen 220–340 px, resumen de 2 líneas.
- **Cantidad:** en modo compacto, si `cantidad` está vacío ahora son **6** (antes 3). `scripts/mover-noticias-arriba.js` sube `cantidad` a 6 en el Inicio si tenía menos (se vuelve a pegar aunque Noticias ya esté arriba).
- Verificado con una prueba en Chromium (flechas, puntos, vuelta infinita en ambos sentidos, móvil). Paquete **1.0.0.29**; despliegue igual que la sección 44 (build → Implementar → pegar el script → Ctrl+F5).
- Ajustes: velocidad = `6500` en `_pintarCarrusel`; ancho de tarjeta = `flex: 0 0 clamp(...)` en `.nc-track .noticias-card-grande`; atenuado de vecinas = `opacity: .72`.

## 45. Accesos rápidos: encabezado centrado y tarjetas más pequeñas (noviembre 2026)

**Pedido:** que la sección de tarjetas (Noticias · Áreas · Documentos · Aplicaciones · Soporte TI · Directorio) se vea como la de la web de STEN («Sistema de encofrado, cimbra y andamio»): título y descripción centrados arriba y tarjetas más pequeñas, sin perder su diseño. Paquete **1.0.0.30**.

**Qué cambió (`AccesosRapidosWebPart`):**
- **Encabezado centrado:** título por defecto «Navega por la intranet de STEN» (hasta 46 px, negrita) y descripción «Todo lo que necesitas en un solo lugar: noticias, áreas, documentos, aplicaciones, soporte de TI y el directorio de tus compañeros.» (hasta 19 px, columna de 780 px). Propiedades `titulo` y `descripcion` del panel: sin configurar usan estos textos; si se **dejan vacías a propósito**, no se muestran.
- **Tarjetas más pequeñas, mismo diseño** (foto, velo oscuro que se vuelve rojo al pasar el mouse, categoría + título + frase, botón «+» que gira): filas de **6** en una columna centrada de 1200 px (antes ocupaban todo el ancho y medían 340–400 px de alto; ahora 250 px), título de 20 px, frase de 12 px a 2 líneas máximo, «+» de 30 px arriba a la derecha. Bajo 1100 px: 3 por fila; bajo 620 px: 2 por fila (antes 1).
- Más aire alrededor del bloque (64 px arriba, 72 px abajo). Las fotos y los enlaces no cambian (siguen las propiedades `img…` y `url…`).
- Verificado con una prueba en Chromium a 1600, 900 y 400 px de ancho.

**Despliegue:** `npm run build`, subir `mi-webpart.sppkg` 1.0.0.30 (catálogo del Intranet y del tenant) → **Implementar** → Ctrl+F5. No hay que tocar la página. Copia anterior del archivo: `AccesosRapidosWebPart.v1029.bak.ts` en la carpeta personal del equipo (fuera del proyecto).

**Ajuste (1.0.0.31): tarjetas de Accesos rápidos más grandes.** Las tarjetas de la versión 1.0.0.30 se veían muy pequeñas. Ahora la fila de 6 se abre hasta **1560 px** (antes 1200), con separación de 20 px, alto `clamp(300px, 24vw, 400px)` (≈ 400 px en pantalla de 1920), título de 25 px, categoría y frase de 14 px, botón «+» de 38 px y radio de 22 px. Bajo 1200 px pasan a 3 por fila (300 px de alto) y en celular a 2 (230 px). Si se quiere más grande o más pequeño: `.acc-in { max-width }` y el `min-height` de `.acc-card` en `AccesosRapidosWebPart.ts`. Paquete **1.0.0.31**.

**Ajuste (1.0.0.32): accesos directos de la portada más grandes.** En `BienvenidaWebPart` las píldoras blancas de la portada (Sten, Outlook, Teams, OneDrive, SIC4, ZOHO CRM, Incidencias, Docuware…) pasan de logo de 28 px / texto de 13 px a **logo de 38 px / texto de 16 px**, relleno de `10px 24px 10px 11px`, separación de 14 px y una sombra suave. En celular (rejilla de 2 columnas): logo de 32 px y texto de 14 px. Si se agregan muchos accesos, las píldoras saltan a una segunda fila. Para ajustar el tamaño: `.bv-app`, `.bv-app-logo` y `.bv-app-ini` en el `<style>` de `render()`. Paquete **1.0.0.32** (compilar → subir a los catálogos → Implementar → Ctrl+F5).

## 47. Directorio del Inicio: tarjetas con más datos de contacto (noviembre 2026)

**Pedido:** que cada persona del buscador de Directorio del Inicio muestre, además de foto, nombre y cargo, su **celular, chat por Teams, correo y ubicación** (Colombia, México…). Paquete **1.0.0.34**.

**Tarjeta nueva (`DirectorioWebPart`):** foto, nombre, cargo · departamento y, bajo una línea fina, tres renglones con ícono rojo: **ubicación**, **celular** (enlace `tel:`) y **correo** (enlace `mailto:`); abajo el botón rojo **«Chat en Teams»**, que abre `https://teams.microsoft.com/l/chat/0/0?users=<correo>` en otra pestaña. La tarjeta ya no es un enlace entero (antes abría el correo) porque ahora lleva varios enlaces; las más anchas (mínimo 250 px, 2–3 por fila) y de una columna en celular.

**De dónde sale cada dato:**
- **Ubicación:** campo *Oficina* del perfil (en la búsqueda de personas llega como `OfficeNumber`, p. ej. `20 Colombia`); se le quita el código numérico del inicio → **Colombia**. Si Graph trae `country`, tiene prioridad.
- **Celular:** el buscador de personas de SharePoint **no lo devuelve** (`CellPhone` llega vacío aunque el perfil lo tenga, como se comprobó con un usuario real), así que se pide a **Microsoft Graph** (`/users/{correo}` → `mobilePhone`), con el mismo permiso `User.Read.All` ya aprobado para las fotos. Aparece en cuanto responde Graph.
- **Si la persona no tiene celular** se muestra su **teléfono del trabajo** (`businessPhones` / `WorkPhone`) para que siempre haya un número; si tampoco hay, el renglón se oculta. Lo mismo con la ubicación y con el correo.
- Si Graph falla (sin permiso o sin conexión), la tarjeta se queda con lo que trajo el buscador (ubicación y teléfono del trabajo).

**Importante para que se vea completo:** los datos salen del **perfil de cada usuario** (Entra ID / Microsoft 365 admin center → Usuarios → Información de contacto: Celular y Oficina). Quien tenga esos campos vacíos no mostrará ese renglón.

**Pendiente (opcional):** el mismo cambio en la página **Directorio completo** (`DirectorioCompletoWebPart`), que no se tocó. Copia anterior: `DirectorioWebPart.v1033.bak.ts` (fuera del proyecto).

**Despliegue:** `npm run build` → subir `mi-webpart.sppkg` 1.0.0.34 (catálogos del Intranet y del tenant) → **Implementar** → Ctrl+F5. No requiere cambios en la página ni nuevos permisos.

**Orden del Inicio (actualizado, noviembre 2026):** Bienvenida · Noticias (carrusel) · Accesos rápidos · Directorio (buscador) · Hero (mensaje del CEO + video + noticias destacadas) · Avisos urgentes · **Mapa global (al final)**. El Mapa se bajó con `scripts/mover-mapa-abajo.js` (se pega en la consola del Inicio, no requiere compilar ni subir paquete; repetible; si no gusta: Historial de versiones → Restaurar). El script solo reordena los bloques de la misma zona de la página `TopicHome.aspx`.
