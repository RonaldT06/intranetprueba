# Noticias: lista, página, detalle y publicación

> Parte de la guía del proyecto STEN Intranet (SPFx). Las secciones conservan su numeración original; para el índice completo ver [README](README.md).

## 14. Webpart de Noticias, alimentado desde una lista de SharePoint

Para la sección "Noticias" de la página de Inicio, en vez de escribir el texto de las noticias directamente en el código (lo que obligaría a recompilar y volver a desplegar el `.sppkg` cada vez que alguien de STEN quiera publicar una novedad), el webpart lee los datos de una **lista de SharePoint** vía REST — así cualquier persona con permiso de edición en esa lista puede agregar/editar/borrar noticias sin tocar código, y sin depender del webpart nativo "Noticias" de SharePoint (que no encajaba visualmente con la identidad de marca).

**Diseño para no dejar el ítem de navegación "Noticias" vacío/redundante:** el mismo webpart se usa dos veces, con configuración distinta en cada lugar (vía el panel de propiedades, sin duplicar código ni crear un segundo webpart):

- En **Inicio**: `modo = "compacto"` — muestra solo las últimas 3 noticias en una fila de tarjetas, a modo de vista previa, con un enlace "Ver todas →" que apunta a la página `Noticias`.
- En la página **Noticias** (la del ítem de navegación, reemplazando cualquier webpart nativo de SharePoint que hubiera ahí): `modo = "destacado"` — la noticia más reciente se muestra grande (estilo "portada"), y el resto en una grilla debajo. Configurado con `cantidad` alta (ej. 30) y sin el enlace "Ver todas" (no hace falta, ya se está ahí).

**1. Crear la lista en SharePoint** (una sola vez, en el sitio `Intranet`):

1. Contenido del sitio → Nuevo → Lista → nombre: `Noticias`.
2. Agregar una columna **Resumen**, tipo "Varias líneas de texto" (texto plano, no enriquecido, para que no arrastre HTML raro al mostrarlo).
3. La columna `Title` (título) ya viene por defecto — se usa como titular de la noticia.
4. La columna `Created` (fecha de creación) también viene por defecto — se usa para ordenar por más reciente y mostrar la fecha.
5. **Opcional** — columna **Imagen**, tipo "Hipervínculo o imagen": si se completa, la tarjeta y la noticia destacada muestran esa imagen como portada; si no se agrega esta columna (o se deja el campo del webpart vacío), simplemente no se muestra imagen y queda un bloque de color Rojo Sten en su lugar.
6. **Opcional** — columna **Categoria**, tipo texto: si se completa, aparece como una etiqueta chiquita en rojo arriba del título (ej. "RRHH", "Producción", "Eventos"). Si no se usa, no se muestra ninguna etiqueta.
7. Revisar permisos de la lista para que solo el equipo de comunicaciones/IT pueda agregar o editar ítems (el resto del personal solo necesita poder leerlos, que es el permiso que ya tiene por defecto al ver el sitio). Esto es lo que permite que un tercero (alguien de RRHH o comunicaciones, sin acceso al código) publique noticias nuevas simplemente agregando un ítem a esta lista, sin tocar el proyecto ni volver a desplegar nada.

**2. Generar el webpart:**

```bash
yo @microsoft/sharepoint
```

- **Which type of client-side component to create?** → `WebPart`
- **What is your Web part name?** → `Noticias`
- **Which template would you like to use?** → `No framework` (no hace falta React para esto)

**3. Código:** ver el archivo `src/webparts/noticias/NoticiasWebPart.ts` en el proyecto — implementa `modo` (`compacto` / `destacado`), y columnas opcionales `columnaImagen` / `columnaCategoria` configurables desde el panel de propiedades, todo alimentado vía `this.context.spHttpClient` contra la lista `Noticias`.

**4. Valores por defecto** (en `NoticiasWebPart.manifest.json`, dentro de `"properties"`):
```json
"properties": {
  "nombreLista": "Noticias",
  "cantidad": "3",
  "mostrarVerTodas": true,
  "urlPaginaNoticias": "/sites/Intranet/SitePages/Noticias.aspx",
  "modo": "compacto",
  "columnaImagen": "",
  "columnaCategoria": ""
}
```
(ajustar `urlPaginaNoticias` a la URL real de la página cuando exista).

**5. Uso:**

- En **Inicio**: agregar el webpart con los valores por defecto (`modo: compacto`, 3 noticias + "Ver todas").
- En la página **Noticias**: agregar el mismo webpart, y en el panel de propiedades cambiar `modo` a "Destacado", `cantidad` a algo como `30`, y desactivar "Mostrar enlace Ver todas". Si esa página ya tenía el webpart nativo de SharePoint para noticias, se puede quitar y dejar solo este.
- **Para activar imágenes o categorías**: agregar la columna correspondiente a la lista `Noticias` (ver paso 1) y escribir el nombre exacto de esa columna en los campos "Nombre de la columna de imagen/categoría" del panel de propiedades. Si se dejan vacíos, el webpart funciona igual, solo que sin esos elementos visuales — no rompe nada quedarse solo con `Title`, `Resumen` y `Created`.

**Por qué REST directo y no una API con más permisos:** `this.context.spHttpClient` ya usa el contexto de sesión del usuario que está viendo la página (no requiere ningún registro de app ni permiso adicional en Entra ID, a diferencia de lo evitado en la sección 12) — cualquiera que pueda ver el sitio y tenga permiso de lectura sobre la lista `Noticias` puede ver el webpart sin configuración extra. Y como el contenido vive en la lista y no en el código, un tercero (comunicaciones, RRHH, etc.) puede agregar, editar o borrar noticias — incluyendo imagen y categoría si esas columnas están activas — sin depender de que se vuelva a compilar o desplegar el `.sppkg`.

**Actualización (octubre 2026):** el webpart ganó un tercer estilo, `pagina` (destacada + grilla + buscador + filtro por categoría + "Cargar más"), cada tarjeta abre ahora una página de detalle (`Noticia.aspx?id=`), y las columnas `Imagen` / `Categoria` se usan **por defecto** aunque el panel de propiedades esté vacío (si la columna no existe, reintenta sin ella). Ver la sección 24 para el diseño completo, la lista real y el script de aprovisionamiento.

## 24. Sección Noticias completa: página, detalle, filtros y mantenimiento (octubre 2026)

**Objetivo:** que el ítem "Noticias" del menú lleve a una página real, coherente con lo ya construido y conectada con lo que se ve en Inicio (sección "Noticias", el hero, el tile de Accesos rápidos).

**Decisiones del usuario:** las noticias viven en una **lista de SharePoint** (`Noticias`), la página tiene **filtro por categoría + buscador + "Cargar más" + avisos urgentes arriba**, y cada tarjeta abre una **página de detalle**.

**Piezas:**
- `NoticiasWebPart` (modo `pagina`): trae hasta 200 noticias y filtra en el navegador. Mismo estilo que Inicio (Rojo Sten, tarjetas con borde rojo, destacada grande). Cada tarjeta enlaza a `Noticia.aspx?id=<Id>`. Todo el texto que viene de la lista se escapa antes de pintarlo.
- `NoticiaDetalleWebPart` (nuevo, `src/webparts/noticiaDetalle/`, GUID `3247eb27-3b01-4e11-b384-208ea34c79ee`): lee `?id=`, muestra imagen, categoría, fecha, título, resumen y el texto completo, con "← Volver a Noticias". El HTML de la columna `Contenido` se limpia con `DOMParser` (sin scripts, iframes, `onclick`, `javascript:`).
- `HeroInicioWebPart`: sus noticias ahora abren el detalle (propiedad nueva `urlPaginaDetalle`).
- Menú rojo → `Noticias.aspx`; el tile "Noticias" de Accesos rápidos ya apuntaba ahí.

**Lista `Noticias`** (creada por el script): `Title`, **Resumen** (texto plano, obligatorio), **Contenido** (texto enriquecido, el cuerpo completo), **Imagen** (hipervínculo con formato imagen), **Categoria** (opción: Corporativo, Recursos Humanos, HSE, Operaciones, Eventos). Se crearon 4 noticias de ejemplo con título "[Ejemplo] …" para borrar al publicar las reales. También se creó la lista `AvisosUrgentes` (`FechaVencimiento`, `Severidad`: Urgente/Advertencia/Info), vacía.

**Script de aprovisionamiento:** `C:\mi-webpart\scripts\provision-noticias.js`. Se pega en la consola del Intranet después de subir el `.sppkg`. Es repetible (lo que ya existe no se duplica): crea las listas, las 4 noticias, las páginas `Noticias` y `Noticia`, y corrige en el Inicio dos instancias de webparts (la de Noticias tenía una URL escrita por error en `columnaImagen`, y el hero apuntaba a `Noticias2.aspx`). El Inicio queda con historial de versiones por si hay que restaurar.

**Tres detalles técnicos que costaron tiempo:**
1. La API de Páginas modernas (`_api/sitepages/pages`) **no acepta el HTML** de `CanvasContent1` que se ve en la lista; espera un **arreglo JSON de controles** (`position`, `webPartId`, `webPartData` con `properties`…, más un último control `controlType: 0` con `pageSettingsSlice`). Con HTML devuelve 500 "Unexpected character encountered while parsing value: <". Para leer el formato exacto de una página existente: `GET _api/sitepages/pages(<id>)?$select=CanvasContent1`.
2. SharePoint pone al borrador un **nombre de archivo aleatorio** (ej. `c4vwp59k.aspx`), no `Noticias.aspx`. Hay que renombrar con `moveto(newurl=…)` (el script ya lo hace con `asegurarNombre`).
3. Si un intento falla a medias queda un **borrador vacío** con ese título; el script lo detecta y lo reutiliza.

**Mantenimiento — ¿pueden RRHH u otras áreas publicar noticias? (recomendado, aún no configurado):** sí, sin tocar código. Cualquier persona con permiso de **Colaborar** sobre la lista `Noticias` entra a la lista → **Nuevo** → completa título, resumen, contenido, categoría (e imagen) → **Guardar**, y la noticia aparece sola en Inicio, en el hero y en la página Noticias. Recomendación para hacerlo ordenado:
- Crear un grupo de SharePoint **"Editores de noticias"** y darle **Colaborar solo sobre la lista `Noticias`** (romper herencia en esa lista), no sobre todo el sitio. Se agregan ahí las personas de RRHH, Comunicaciones, etc.
- Opcional pero útil: activar **Aprobación de contenido** (Configuración de la lista → Configuración de versiones). Las noticias nuevas quedan pendientes y los lectores solo ven las aprobadas; aprueba Comunicaciones/IT.
- Las categorías se administran en la columna `Categoria` (agregar una opción nueva, ej. "Seguridad", la hace aparecer sola como botón de filtro).
- Límites a tener presentes: no hay publicación programada (se podría agregar una columna de fecha), no se muestra el autor, y SharePoint no impide que un editor modifique noticias de otra área salvo que se configuren permisos por elemento (más complejo; no recomendado al inicio).

**Imágenes de las noticias (pendiente de decidir):** hoy `Imagen` es un hipervínculo con formato imagen, que obliga a subir la foto a una biblioteca y pegar su enlace — incómodo para áreas no técnicas. Alternativa propuesta: cambiar a la columna nativa **"Imagen"** (tipo `Thumbnail`) que permite **subir la foto directamente en el formulario**; su valor llega como un texto JSON con `serverRelativeUrl`, y habría que ajustar `_obtenerImagenUrl` en Noticias, Detalle y Hero para leerlo. Sin imagen, las tarjetas ya funcionan (bloque Rojo Sten en la destacada, sin bloque en las tarjetas pequeñas). Medida recomendada para las fotos: horizontales, ~1200×630 px.

## 36. Noticias a ancho completo, modeladas en stenformwork.com/es/noticias (octubre 2026)

**Pedido:** que la sección Noticias (la página de listado y también la de cada noticia) abarque **todo el ancho** y siga la estructura de la web `stenformwork.com/es/noticias`. Paquete **1.0.0.18**.

**Pieza común nueva:** `src/common/noticiasUtil.ts` — `esc`, `urlDeImagen`, `tituloHtml` / `tituloPlano`, `etiquetasDe`, `fechaTexto` y `ESTILO_COMUN` (clases `.rojo` y `.pildora(s)`). **Convención de títulos:** las palabras entre asteriscos salen en **rojo** (`Nuevo *centro de formación* en Bogotá`), como en la web de STEN; en las listas pequeñas (Inicio, tarjetas compactas, título de la pestaña) los asteriscos se quitan con `tituloPlano`.

**Columnas nuevas (opcionales) de la lista Noticias** — `scripts/provision-noticias-columnas.js`, se pega en la consola del Intranet y es repetible:
- `Destacada` (Sí/No): las noticias en "Sí" (máx. 3) salen en el slider de arriba; si no hay ninguna, salen las 3 más recientes.
- `Etiquetas` (texto, separadas por `;` o `,`): se ven como pastillas con borde fino y filtran en el panel.
Si las columnas no existen, el webpart reintenta sin ellas (3 niveles: con todo → solo imagen/categoría → solo básicas) y no se rompe.

**Página Noticias (`NoticiasWebPart`, modo `pagina`):** a todo el ancho con `anchoCompleto` (sección 34).
1. **Slider de destacadas**, de borde a borde (≈ 450–580 px): panel izquierdo gris claro (`#f8f8f9`) con categoría en mayúsculas, título de hasta 50 px con palabras rojas, resumen, "Ver noticia ›" y pastillas de etiquetas; mitad derecha con la foto (degradado de marca si no hay). Puntos de 16 px, cambia solo cada 7 s, se pausa al pasar el mouse y no se mueve si el equipo pide "reducir movimiento". Bajo 860 px la foto pasa arriba.
2. **Botón "Filtrar"** centrado (círculo rojo con "+" que gira a "×"): abre un panel blanco con **Categoría** (opciones salidas de la lista), **Fecha de publicación** (Todo / Hoy / Esta semana / Último mes / Último año), **Buscar** (título, resumen y etiquetas) y **Etiquetas** (multiselección). Botón rojo "buscar" (también Enter), "Limpiar filtros" y contador "N noticias encontradas".
3. **Mosaico de 3 columnas** (CSS columns; 2 bajo 1100 px, 1 bajo 640 px) en un contenedor de hasta 1680 px: tarjetas blancas de 15 px de radio, foto de 216 px con zoom suave, categoría · fecha, título de 22 px con resalte, resumen, "Ver noticia ›" y pastillas. Sin filtros activos no se repiten abajo las del slider; **"Cargar más (N)"** de 9 en 9.
Los modos `compacto` (Inicio) y `destacado` siguen igual (en `destacado` solo se quitan los asteriscos del título).

**Detalle (`NoticiaDetalleWebPart`, `Noticia.aspx?id=`):** también a todo el ancho. Cabecera centrada en una columna de 950 px: "‹ Noticias", categoría · fecha, **título de hasta 75 px** con palabras rojas y resumen; **foto a todo el ancho** (hasta 771 px de alto); texto de la columna `Contenido` en columna de 950 px con letra de 19 px (títulos H2/H3 finos, imágenes con esquinas redondeadas, citas con borde rojo; el HTML sigue limpiándose); pastillas de etiquetas, botón rojo "← Volver a Noticias" y sección **"Más noticias"** (las 3 más recientes distintas, con el mismo diseño de tarjeta). El enlace de "Más noticias" usa la misma página (`location.pathname` + `?id=`). La pestaña del navegador usa el título sin asteriscos.

**Otros cambios:** `HeroInicioWebPart` quita los asteriscos de los títulos de "Noticias destacadas". El título "Noticias" y el buscador antiguos de la página se reemplazan por el slider + "Filtrar".

**Despliegue:** `npm run build`, subir `mi-webpart.sppkg` 1.0.0.18, **Implementar**, Ctrl+F5; pegar `provision-noticias-columnas.js` en la consola del Intranet y, en la lista Noticias, marcar `Destacada` y llenar `Etiquetas`. La página Noticias ya tiene el webpart en modo "Página completa" (no hay que editarla; si la sección de la página tiene márgenes, se ven anulados por el ancho completo). Copias de los archivos anteriores guardadas fuera del proyecto (`bak_noticias_1014`).

## 51. Clic en una noticia: la página salía en blanco por el parámetro `?id=` (noviembre 2026)

**Síntoma:** al abrir una noticia, `Noticia.aspx?id=3` mostraba solo el menú (a veces un segundo menú rojo del webpart «HelloWorld») o el error «No existe ningún elemento en …/Noticia.aspx». Se probó sin éxito reescribir la página por script y editarla en la interfaz; en el intento se dañó `Noticias.aspx` (quedó titulada «prueba» y vacía).

**Causa real:** en SharePoint, el parámetro **`id` de una página de `SitePages` está reservado**: lo interpreta como el **Id del elemento de la biblioteca de páginas**. `?id=3` pedía el elemento 3 de «Páginas del sitio» (que no existe) y el servidor respondía con error o con una página sin lienzo. La página `Noticia.aspx` en sí estaba bien; sin parámetro cargaba con normalidad. No era un fallo del webpart ni de la cabecera de página (esa hipótesis inicial era incorrecta).

**Arreglo (paquete 1.0.0.42):** se usa **`?n=<Id>`** en vez de `?id=`.
- `NoticiasWebPart._urlDetalle`, `HeroInicioWebPart` (noticias destacadas) y el enlace «Más noticias» del detalle generan `Noticia.aspx?n=<Id>`.
- `NoticiaDetalleWebPart._leerId` lee `n`.
- Regla para el futuro: **nunca usar `id`, `ID`, `Title` ni otros nombres de campo de la biblioteca como parámetros de una página de SitePages**; usar `n`, `u` (como el Organigrama), `q`, etc.

**Limpieza hecha por script (`scripts/arreglar-noticias.js`, repetible):** restaura `Noticias.aspx` a su versión 4.0 (la buena) si pierde el webpart de Noticias, y crea/rehace `Noticia.aspx` con un solo webpart «Noticia (detalle)» en formato JSON. Quedó `Noticias.aspx` v6.0 y `Noticia.aspx` nueva (v1.0). `reparar-pagina-noticia.js` solo hace la parte de `Noticia.aspx`.

**Lecciones:**
- Si una página moderna sale con un webpart «HelloWorld» que nadie puso, es porque alguien abrió **Editar** con el lienzo vacío y SharePoint guardó el primer webpart de la lista. No agregar webparts a ciegas.
- Para recuperar una página dañada: Historial de versiones → Restaurar, o `Versions/RestoreByLabel(versionlabel='4.0')` + `publish`.
- Los enlaces antiguos `Noticia.aspx?id=…` ya no sirven; no hay enlaces guardados porque se generan al vuelo.

**Despliegue:** `npm run build` → subir `mi-webpart.sppkg` 1.0.0.42 a los catálogos del Intranet y del tenant → **Implementar** → Ctrl+F5. No hay que tocar ninguna página. Probado: `Noticia.aspx?n=3` carga la página y el webpart (con la versión aún sin desplegar dice «No se indicó qué noticia mostrar», que es lo esperado hasta subir la 1.0.0.42).
