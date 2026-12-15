# Documentos y Aplicaciones

> Parte de la guía del proyecto STEN Intranet (SPFx). Las secciones conservan su numeración original; para el índice completo ver [README](README.md).

## 26. Sección Documentos: centro de documentos corporativo (octubre 2026)

**Objetivo:** que el ítem "Documentos" del menú lleve a un centro con lo que aplica a **toda la empresa** (políticas, procedimientos, formatos, manuales…). Los documentos propios de cada área se quedan en el sitio de esa área (no se duplican).

**Qué había (revisión de solo lectura, octubre 2026):** la biblioteca "Documentos" del Intranet estaba vacía. Los documentos de STEN están dispersos: en el sitio raíz antiguo (`stensa.sharepoint.com`: bibliotecas "Andamio" ~3.000 archivos, "Documents" ~1.400, "Lambda_Cloud" ~370.000 archivos técnicos), en OneDrives personales y en sitios de proyecto. No existía un lugar con "las políticas vigentes". Decisión del usuario: centro corporativo por categorías (8) + buscador; sin "documentos destacados" por ahora.

**Piezas:**
- `DocumentosWebPart` (`src/webparts/documentos/`, GUID `c1b7a3d2-6f4e-4a58-9d1c-2e8b5a7f90d3`).
  - Tarjetas por **categoría** (ícono, descripción, número de documentos). Al hacer clic filtran la lista; sin filtro muestra "Actualizados recientemente" (8).
  - Buscador que filtra al escribir (nombre, descripción, categoría; sin distinguir tildes). Con Enter o con el botón **"Buscar en todo SharePoint"** consulta `_api/search/query` con `IsDocument:true`; **respeta permisos** (cada persona solo ve lo suyo).
  - Cada fila: etiqueta de tipo con color (PDF rojo, Word azul, Excel verde, PowerPoint naranja), nombre, descripción, quién lo modificó y fecha. Los archivos de Office abren en el navegador (`?web=1`).
  - Las categorías **salen de la columna `Categoria` de la biblioteca**: agregar una opción nueva (Configuración de la columna) crea sola una tarjeta nueva. Los archivos sin categoría aparecen en "Otros".
- Biblioteca `Documentos` (URL `/sites/Intranet/Documentos compartidos`): se le agregan **Categoria** (opción) y **Descripcion** (texto).
- Categorías de partida: Políticas y normativas, Procedimientos e instrucciones, Formatos y plantillas, Manuales, Seguridad y salud, Calidad y certificaciones, Identidad de marca, Organigramas y directorios.
- Menú rojo y tile "Documentos" de Accesos rápidos → `/sites/Intranet/SitePages/Documentos.aspx`.
- Script `scripts/provision-documentos.js` (se pega en la consola del Intranet después de subir el `.sppkg` **1.0.0.5**): agrega las columnas, sube 4 archivos de ejemplo `Ejemplo - ….txt` solo si la biblioteca está vacía, crea y publica `Documentos.aspx` y corrige el tile en Inicio. Repetible. Flag `APROBACION` (por defecto `false`): si se pone `true`, los documentos nuevos quedan pendientes hasta que alguien los apruebe.

**Cómo publicar un documento:** biblioteca Documentos → Cargar → en el panel de detalles elegir **Categoria** (y una descripción corta). Aparece solo en la página. Un nombre amigable se puede poner en la columna **Título**; si está vacío se usa el nombre del archivo.

**Quién gestiona:** gente de cada categoría (RRHH → políticas de personal, Calidad → procedimientos, Seguridad → normas, etc.) con permiso de **Colaborar sobre la biblioteca** (recomendado: grupo "Editores de documentos"; no se crea por script). Con aprobación de contenido, lo que suben no se ve hasta que lo aprueba Comunicaciones/IT.

**Límites:** la página lee hasta 500 archivos de la biblioteca (si crece mucho, conviene separar por subbibliotecas o subir el límite); la búsqueda global muestra 25 resultados.

## 27. Sección Aplicaciones, agrupadas por área (octubre 2026)

**Objetivo:** que el ítem "Aplicaciones" del menú muestre las herramientas de la empresa **divididas por grupo/área** (ej. "Aplicaciones Comerciales"), cada una con su logo y enlace.

**Piezas:**
- `AplicacionesWebPart` (`src/webparts/aplicaciones/`, GUID `97e469eb-8b38-46a9-be28-782a7e4a2c99`): una sección por grupo (barra roja, título y contador) con tarjetas (logo, nombre, descripción, flecha ↗) que abren la app en una pestaña nueva. Buscador. Los grupos salen en el **orden de las opciones de la columna `Grupo`**. Si el enlace viene sin `https://` (ej. `sic4.sten.es`) se le agrega solo.
- Lista `AplicacionesSTEN`: `Title` (nombre), **Grupo** (opción, ej. "Aplicaciones Comerciales"), **Enlace**, **Descripcion** (opcional), **Logo** (hipervínculo con formato imagen, opcional) y **Orden**.
- **Logos:** los de SIC4, Zoho, Docuware, Incidencias, Outlook, Teams y OneDrive ya vienen dentro del paquete (copias de los de `Bienvenida`, en `src/webparts/aplicaciones/assets/`) y se detectan por el nombre de la aplicación. Para una aplicación nueva se pone su logo en la columna `Logo` (subir el archivo a una biblioteca y pegar el enlace); si no hay logo, se muestra la inicial en un círculo rojo.
- Script `scripts/provision-aplicaciones.js`: crea la lista, carga las aplicaciones de su arreglo `APPS`. Hoy: **Aplicaciones de uso general** (Outlook, Teams, OneDrive, Citrix → `https://citrix.stentic.es`), **Aplicaciones Comerciales** (SIC4 → `https://sic4.sten.es`) **Aplicaciones de Logística** (SIP4 → `https://sip4.sten.es`), **Aplicaciones de Finanzas Colombia** (Factus, Factus Pruebas = sandbox, Siigo, Captio) y **Aplicaciones de Recursos Humanos** (Woffu → `https://app.woffu.com`; Kiosco, portal de RRHH Colombia → `https://www.designer.com.co:8179/#/login/GrupoEmpresarial19`). Woffu, Kiosco y Citrix no tienen logo todavía (se muestra la inicial); se agrega en la columna `Logo`, crea `Aplicaciones.aspx` y corrige el tile de Inicio. Repetible; para sumar grupos o apps se editan `GRUPOS`/`APPS` y se vuelve a pegar (no duplica; agrega los grupos nuevos a la columna). Versión del paquete: 1.0.0.6.
- Menú rojo y tile "Aplicaciones" de Accesos rápidos → `/sites/Intranet/SitePages/Aplicaciones.aspx`.

**Pendiente:** el usuario irá pasando el resto de aplicaciones por grupo (Compras, Calidad, etc.) y los logos de Woffu, Kiosco y Citrix. Otras aplicaciones conocidas sin confirmar: Docuware (gestión documental), Incidencias (Atlassian Service Desk), Zoho CRM y Project Web App.

## 39. Documentos a ancho completo, con explorador de carpetas tipo OneDrive/SharePoint (octubre 2026)

**Pedido:** mantener lo que ya tenía la página (tarjetas por categoría, buscador y búsqueda en todo SharePoint), llevarla a **todo el ancho** con el diseño actual y organizarla **por carpetas / árbol**, como en OneDrive o SharePoint. Paquete **1.0.0.22**; solo cambia `src/webparts/documentos/DocumentosWebPart.ts` (mismas propiedades: `nombreLista`, `titulo`, `textoIntro`). Copia del archivo anterior en `bak_noticias_1014/DocumentosWebPart.ts`.

**Qué muestra:**
- Encabezado grande, buscador (filtra en vivo toda la biblioteca) y botón rojo **Buscar en todo SharePoint** (búsqueda de `_api/search`, como antes).
- **Explorar por categoría:** tarjetas con ícono, descripción y número de documentos (columna `Categoria`, ver sección 26).
- **Explorador:** a la izquierda un **árbol de carpetas reales** de la biblioteca (flechas para abrir/cerrar, contador de archivos) más los accesos **Recientes**, **Todos los documentos** y **Categorías**; a la derecha **ruta de migas** (Documentos › Carpeta › Subcarpeta), tabla con columnas ordenables (Nombre, Categoría, Modificado, Modificado por, Tamaño; carpetas primero) o **vista de mosaico** con selector de orden. Botón **Lista / Mosaico**.
- Si la biblioteca aún no tiene carpetas, abre en **Recientes**; en cuanto se crean carpetas, abre en la raíz mostrando el árbol.
- La navegación queda en la URL (`#carpeta=…`, `#cat=…`, `#vista=recientes|todos`), así se pueden compartir enlaces y funcionan los botones Atrás/Adelante.
- Responsive: ≤1250 px se oculta la columna Categoría; ≤960 px el árbol se pliega tras el botón "Carpetas y categorías"; en celular una sola columna y mosaico de 2.

**Cómo funciona por dentro:** una sola lectura de la biblioteca (páginas de 1.000 elementos, hasta 6.000; si hay más avisa), se indexa en memoria y toda la navegación es instantánea. Los archivos de Office abren en el navegador (`?web=1`).

**Despliegue:** `npm run build`, subir `mi-webpart.sppkg` 1.0.0.22, **Implementar**, Ctrl+F5 en la página Documentos. No hay que tocar la página ni correr scripts. Para ver el árbol hay que **crear carpetas** en la biblioteca "Documentos" (y mover archivos a ellas).

## 40. Aplicaciones a ancho completo, con fondo blanco suave, filtros y favoritas (octubre 2026)

**Pedido:** dejar la sección Aplicaciones como estaba en contenido, pero a **todo el ancho**, con un **fondo blanco no llamativo**, y con las ideas de mejora que Claude propusiera. Paquete **1.0.0.23**; solo cambia `src/webparts/aplicaciones/AplicacionesWebPart.ts` (secciones 17/24 para la lista `AplicacionesSTEN`: columnas Title, Grupo, Enlace, Descripcion, Logo, Orden; no cambia). Mismas propiedades (`nombreLista`, `titulo`, `textoIntro`).

**Diseño:** a todo el ancho con `anchoCompleto` (sección 34); fondo **blanco** con puntos muy tenues que se desvanecen hacia abajo y un halo rojo casi imperceptible en la esquina superior derecha; encabezado con título grande (hasta 64 px), intro y buscador en píldora de 56 px; tarjetas más grandes (logo de 68 px, nombre 18 px, descripción a 2 líneas, dominio del enlace en gris, flecha ↗ roja), 4 columnas en pantalla ancha y 1 en celular. Los logos incluidos en el paquete y la lógica de `LOGOS_INCLUIDOS` siguen igual.

**Ideas agregadas:**
- **Filtros por grupo** (chips con contador): Todas, Mis favoritas y un chip por cada opción de la columna Grupo; se combinan con el buscador.
- **Favoritas con estrella:** cada persona marca las suyas y aparecen arriba en "Mis favoritas". Se guardan **en el navegador de cada usuario** (localStorage, clave por usuario), no en SharePoint: no hace falta ninguna columna ni permiso, pero no viajan entre equipos.
- **Atajo `/`** para llevar el cursor al buscador.
- El resto (agrupar por Grupo, orden por Orden y nombre, búsqueda en nombre, descripción y grupo) se mantiene.

**Despliegue:** `npm run build`, subir `mi-webpart.sppkg` 1.0.0.23, **Implementar**, Ctrl+F5 en la página Aplicaciones. No hay que tocar la página ni correr scripts.

## 43. Accesos de la portada (Bienvenida) desde la lista AplicacionesSTEN (noviembre 2026)

**Antes:** los 7 accesos en píldora de la portada (Outlook, Teams, OneDrive, SIC4, ZOHO CRM, Incidencias, Docuware) estaban escritos en el código de `BienvenidaWebPart.ts` (arreglo `quickLinks`); cambiar uno exigía recompilar y subir el paquete.

**Ahora (paquete 1.0.0.25):** la portada lee de la lista **AplicacionesSTEN** del Intranet las filas con **Portada = Sí**, en el orden de **OrdenPortada** (máx. 24). Agregar o quitar un acceso de la portada = marcar o desmarcar `Portada` en la lista; sin recompilar.
- **Columnas nuevas** de `AplicacionesSTEN`: `Portada` (Sí/No, por defecto No) y `OrdenPortada` (número). Las crea y llena `provision-accesos-portada.js` (se pega en la consola del Intranet; repetible; marca las 7 actuales y crea las que falten con su enlace).
- **Logo:** el de la columna `Logo` si existe; si no, el incluido en el paquete según el nombre (sic4, zoho, docuware, incidencias, outlook, teams, onedrive); si tampoco, un círculo rojo con la inicial.
- **Enlace:** acepta `https://…`, rutas `/sites/…` o dominios sin protocolo (se les agrega `https://`); otros esquemas (p. ej. `javascript:`) se descartan.
- **Respaldo:** la lista fija de 7 se pinta primero y se usa si la lista no existe, falla o no tiene ninguna fila marcada; la portada nunca queda sin accesos. Cuando llegan los datos se reemplaza solo la fila de píldoras.
- Propiedad nueva del webpart: `nombreLista` (vacío = `AplicacionesSTEN`). Importa `SPHttpClient` de `@microsoft/sp-http`.
- Verificado con `tsc --strict` y una prueba en Chromium con tres casos (lista con datos y un enlace inválido, error 400, lista vacía).
- Esta edición se hizo sobre el archivo que el usuario adjuntó al chat, porque el enlace con su computador estaba caído; el archivo entregado es `BienvenidaWebPart.ts` y el usuario lo copia a `src\webparts\bienvenida\`.

**Orden de despliegue:** 1) pegar el script en la consola del Intranet (no cambia nada visible); 2) reemplazar `src\webparts\bienvenida\BienvenidaWebPart.ts`; 3) subir la versión a 1.0.0.25 (o 1.0.0.26 si ya incluye la corrección de logos) (líneas 6 y 33 de `config/package-solution.json`); 4) `npm run build`, subir `mi-webpart.sppkg` al catálogo del Intranet (y al del tenant si se usan sitios aparte), **Implementar**, Ctrl+F5.

**Logo que sale roto (1.0.0.26):** si en la columna `Logo` se pega el *vínculo para compartir* de un archivo (lo que da «Copiar vínculo», con forma `https://tenant.sharepoint.com/:i:/s/Sitio/Token?e=…`), esa dirección abre una página visor de SharePoint, no la imagen, y el `<img>` se ve roto. Los webparts Bienvenida y Aplicaciones ahora detectan esos vínculos (`/:i:/`, `/:x:/`…) y les agregan `download=1`, que redirige al archivo real. Aun así, lo más limpio es pegar la **ruta directa** del archivo (`https://stensa.sharepoint.com/sites/Intranet/SiteAssets/logo-sten.png`, obtenida con «Copiar ruta» o en Detalles → Ruta, no «Copiar vínculo»). Los archivos `__sitelogo__…` de Archivos del sitio son el logo/miniatura del sitio y suelen no ser la imagen que se quiere.

## 54. Barra «Mis favoritas» en el encabezado (diciembre 2026, paquete 1.0.0.48)

Las aplicaciones que cada persona marca con la **estrella** en Aplicaciones aparecen ahora también en una **barra fija bajo el menú superior**, en todas las páginas del Intranet y de los sitios de área, para abrirlas con un clic sin pasar por Aplicaciones.

- **Dónde está el código:** `src/common/appsFavoritas.ts` (módulo compartido: leer, guardar, marcar/desmarcar, avisar de cambios, logos incluidos y migración) · `AplicacionesWebPart.ts` (la estrella) · `StenHeaderApplicationCustomizer.ts` (método `_pintarFavoritas`, que dibuja la barra `.stenFav` debajo de `.stenNav`).
- **Dónde se guardan:** en el navegador de cada persona (`localStorage`, clave `sten-apps-fav2:<usuario>`), como lista de `{t: nombre, u: enlace, l: logo}`. Así la barra no lee ninguna lista de SharePoint y carga al instante. La identidad de una favorita es su **enlace**: «Outlook» marcada en el Intranet aparece también en el sitio de Comercial aunque cada sitio tenga su propia lista.
- **Migración:** la versión anterior guardaba números (Id de la fila del Intranet, clave `sten-apps-fav:<usuario>`). La primera vez que se abre Aplicaciones en el **Intranet** se convierten a la lista nueva y se borra la clave vieja; no hay que volver a marcar nada.
- **Cómo se ve:** estrella ámbar + «MIS FAVORITAS», y fichas redondas con el logo (el de la fila, el incluido en el paquete o la inicial si no hay o no carga), que al pasar el cursor se tiñen de rojo y se elevan. A la derecha, «Ver todas →» (lleva a Aplicaciones; en los sitios de una sola hoja baja a esa sección). Si no caben, se desliza de lado (rueda del ratón o dedo) y el borde se difumina. En celular (≤900 px) queda solo la estrella y las fichas.
- **Se oculta sola** cuando la persona no tiene favoritas. Se actualiza al instante al marcar o quitar una estrella (también entre pestañas abiertas). Respeta `prefers-reduced-motion`. Las fichas abren en pestaña nueva (`noopener noreferrer`).
- **Solo marcan las filas con enlace:** la estrella no se dibuja en una aplicación sin `Enlace`.
- **Límite conocido:** las favoritas viven en cada navegador, así que no viajan entre el computador y el celular. Si se quiere eso, el siguiente paso sería guardarlas en una lista de SharePoint por usuario.
- **Verificado:** `chk.js` sin errores de sintaxis en los tres archivos y una prueba en Chromium con datos simulados (aparece al marcar, se oculta sin favoritas, quita una, logo roto → inicial, rueda del ratón, sin scroll horizontal en 390 px).

**Despliegue:** compilar, subir `mi-webpart.sppkg` 1.0.0.48 a los catálogos del Intranet y del tenant, **Implementar** y Ctrl+F5. No hay scripts que pegar ni acciones personalizadas nuevas: el encabezado ya está registrado en cada sitio.

