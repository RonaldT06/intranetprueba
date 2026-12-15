# Directorio completo, Organigrama y teléfonos

> Parte de la guía del proyecto STEN Intranet (SPFx). Las secciones conservan su numeración original; para el índice completo ver [README](README.md).

## 29. Sección Directorio: personas de la empresa (octubre 2026)

**Objetivo:** que el ítem "Directorio" lleve a un directorio completo de personas con foto, cargo, departamento y datos de contacto, sin mantener una lista a mano (los datos salen del perfil de Microsoft 365, igual que el buscador rápido de la sección 18).

**Qué se encontró (lectura de la búsqueda de personas, octubre 2026):** 1.541 resultados, con duplicados y mucha basura: invitados externos (Deloitte, Seidor, gmail…), cuentas de servicio (`gtc0813`…), buzones compartidos (`Citrix`, `aprobado`, `cobros`…). Cuentas reales de la empresa: dominios `stenformwork.com`, `sten.es`, `stencolombia.com`, `sten.mx`; ~600 con cargo y departamento. El **departamento** viene escrito de varias formas y en varios idiomas (Logistica y Almacen / Logistica e Armazém / Logistics and Warehouse; Comercial / Commercial / Handlowy; Compras-Producción / Compras & Producción…). No hay datos de móvil ni de oficina; el teléfono (`WorkPhone`) existe en ~300 perfiles.

**Piezas:**
- `DirectorioCompletoWebPart` (`src/webparts/directorioCompleto/`, GUID `7a3bc8d5-f530-4b00-8df7-81318e8637a5`): lee todas las páginas de `_api/search/query` (sourceid de personas, 500 por página), **filtra** a correos de los dominios de la propiedad `dominios` con cargo o departamento (fuera invitados, buzones y cuentas de servicio) y quita duplicados por correo. Tarjetas ordenadas A–Z con avatar (iniciales de color; **foto real de Microsoft Graph** solo para las tarjetas visibles y solo si el permiso `User.Read.All` está aprobado), nombre, cargo, etiqueta de departamento y botones **Correo**, **Teams** (chat directo) y **teléfono** (si existe). Buscador (nombre, cargo, departamento, correo; sin tildes), **filtro por departamento** (con conteo) y "Mostrar más" de 48 en 48. Los departamentos se **unifican** con una tabla de variantes dentro del código (`DEPARTAMENTOS`): para agregar otra variante se edita esa tabla.
- Buscador rápido (`DirectorioWebPart`, sección 18): ahora escapa el texto que muestra y su enlace "Ver directorio completo →" apunta por defecto a `Directorio.aspx`.
- Script `scripts/provision-directorio.js` (tras subir el `.sppkg` **1.0.0.8**): crea y publica `Directorio.aspx`, corrige el tile de Inicio y el enlace del buscador rápido. No necesita lista. Repetible.
- Menú rojo y tile "Directorio" → `/sites/Intranet/SitePages/Directorio.aspx`.

**Pendiente:** aprobar `User.Read.All` en Entra ID (Administrador global) para ver las fotos reales; los datos incompletos (cargo/departamento/teléfono vacíos) se corrigen en el perfil de Microsoft 365 de cada persona.

**Ajustes posteriores (octubre 2026):** (1) Al filtrar solo por "tiene cargo o departamento" faltaban personas reales; ahora también se aceptan perfiles sin cargo/departamento si el nombre parece de persona (se descartan buzones/cuentas de servicio por una lista de palabras en `_pareceNombreDePersona`), se usa `UserName` como correo de respaldo y se excluyen los nombres con "(antiguo)". (2) **Cuentas deshabilitadas:** al cargar, el webpart pide a Microsoft Graph `/users?$filter=accountEnabled eq false` (correo, UPN y alias) y las excluye antes de pintar. Usa el mismo permiso `User.Read.All` de las fotos; si Graph falla se muestra todo (no rompe la página). Si el AD es local y se sincroniza con Entra Connect, la cuenta deshabilitada en el AD aparece aquí cuando termina la sincronización. Una persona que ya no existe en el directorio (cuenta borrada) no se detecta por este medio.

## 48. Directorio completo: búsqueda arreglada + Organigrama (noviembre 2026)

### 48.1 Por qué la página Directorio no encontraba a nadie
La página mostraba «No se pudo cargar el directorio.» La causa: la consulta a la búsqueda de personas incluía `sortlist='PreferredName:ascending'`, y esa propiedad **no es ordenable** en el índice de personas, así que SharePoint respondía **HTTP 400**. Solución: se quitó el `sortlist` (la lista ya se ordena en el navegador). Archivo: `DirectorioCompletoWebPart.ts`, función `_pagina()`. Lección: en `_api/search/query` con `sourceid` de personas, ordenar siempre en el cliente.

### 48.2 Organigrama (árbol de jerarquía desde el AD)
Sí es posible: el árbol sale del campo **Administrador (manager)** de cada cuenta en Microsoft Entra ID / AD, leído con Microsoft Graph (`/users/{id}/manager` y `/users/{id}/directReports`, permiso `User.Read.All` ya aprobado; no se necesita ningún permiso nuevo).

**Qué se agregó**
- Webpart nuevo `OrganigramaWebPart` (`src/webparts/organigrama/`, id `8232c8b0-93bd-4961-a439-d851398e91f7`), registrado en `config/config.json` como `organigrama-web-part`.
- Opción **Organigrama** en el menú superior (`StenHeaderApplicationCustomizer.ts`, `navItems`, después de Directorio) → `/sites/Intranet/SitePages/Organigrama.aspx`.
- Botón **Organigrama** en cada tarjeta del Directorio completo → `Organigrama.aspx?u=<correo>` (propiedad `urlOrganigrama` para cambiar la dirección).
- Script `scripts/provision-organigrama.js` que crea y publica la página `Organigrama.aspx` (repetible).

**Cómo funciona**
- Arranca **desde la persona que abre la página** (o desde la del parámetro `?u=`): sube por la cadena de jefes hasta la cima (máx. 10 niveles), muestra los compañeros de cada nivel y el equipo directo de la persona; la persona de partida se resalta con borde rojo.
- Clic en una tarjeta (o en el botón `+ n`) abre o cierra su equipo; los equipos se piden solo al abrir.
- Cada tarjeta lleva foto (Graph, o iniciales en un círculo), nombre, cargo, departamento y accesos a chat de Teams y correo.
- Buscador (perfiles de SharePoint) para saltar a cualquier persona y botón **Mi posición** para volver a la propia.
- Se ocultan cuentas deshabilitadas y las marcadas «(antiguo)». Dibujo con CSS puro (ul/li con conectores), contenedor con desplazamiento horizontal centrado en la persona.
- Si alguien no tiene jefe asignado en el AD, aparece como cima; si no tiene equipo, no muestra el botón.

**Importante:** la calidad del organigrama depende de que el campo *Administrador* esté bien llenado en Entra ID / Microsoft 365 admin center (Usuarios → Información de la organización).

**Despliegue (versión 1.0.0.36, incluye también el arreglo del Directorio):** `npm run build` → subir `mi-webpart.sppkg` a los catálogos del Intranet y del tenant → **Implementar** → pegar `provision-organigrama.js` en la consola del Inicio → Ctrl+F5.

**Ajuste (1.0.0.37): Directorio completo a todo el ancho y con otro diseño.** La página se veía angosta (columna de 1100 px) y con tarjetas pequeñas. Ahora `DirectorioCompletoWebPart` usa `anchoCompleto` (sección 34) y tiene:
- **Cabecera oscura de borde a borde** (mismo lenguaje que Áreas): fondo `#2b2626 → #171414`, resplandor rojo en la esquina, trama de plano que se desvanece, etiqueta roja «EQUIPO STEN», título de hasta 68 px, introducción en blanco, **buscador y filtro de departamento en píldoras de 58 px** y contador de personas.
- **Tarjetas verticales más grandes** que suben sobre la cabecera (margen negativo de 64 px): banda superior oscura con acento rojo, **foto de 96 px** con anillo blanco montada sobre la banda, nombre de 18 px, cargo, etiqueta de departamento en rojo suave, teléfono con ícono y tres botones: **Teams** (rojo, principal), **Correo** y **Organigrama**. Elevación y banda más viva al pasar el mouse. Contenedor de hasta 1680 px: **5 por fila en pantalla de 1920 px**, y 1 columna en celular. Respeta «reducir movimiento».
- Botón «Mostrar más» rojo en píldora. La lógica (carga, filtros, fotos de Graph, cuentas deshabilitadas) no cambió. Copia anterior: `DirectorioCompleto.v1036.bak.ts` (fuera del proyecto).
- Pendiente opcional: agregar la **ubicación** (campo `OfficeNumber`) y el **celular** (Graph) a estas tarjetas, como en el buscador del Inicio.

**Ajuste (1.0.0.38): bandera del país en cada tarjeta del Directorio completo.** Arriba a la izquierda de cada tarjeta, sobre la banda oscura, aparece una píldora con la **bandera y el nombre del país**.
- **De dónde sale el país:** del campo *Oficina* del perfil (`OfficeNumber` en la búsqueda de personas: «20 Colombia», «01 Barcelona», «35 USA»…). Se comprobó en el directorio real: ~80 % de las cuentas de la empresa lo tienen. Las ciudades se traducen a país (Barcelona, Madrid, Valencia, Málaga, Casarrubios, Las Palmas… → España; Cali, Rionegro, «Madrid Cundinamarca»… → Colombia). Si la oficina está vacía se usa el **dominio del correo** (`stencolombia.com` → Colombia, `sten.mx` → México, `sten.es` → España); si tampoco sirve (p. ej. `stenformwork.com` sin oficina), la tarjeta no muestra bandera.
- **Países reconocidos:** España, Portugal, México, Guatemala, R. Dominicana, Colombia, Ecuador, Brasil, EE. UU. y Polonia. Para agregar uno: `src/common/paises.ts` (nombre en `PAISES`, palabras de ciudad en `REGLAS` y su dibujo en `banderaSvg`).
- **Banderas:** dibujos SVG sencillos dentro del código (sin escudos), porque los emoji de bandera no se ven en Windows y no se pueden descargar imágenes externas.
- Archivo nuevo `src/common/paises.ts` (`paisDe`, `banderaSvg`); cambios en `DirectorioCompletoWebPart.ts` (la consulta pide también `OfficeNumber`). Copia anterior: `DirectorioCompleto.v1037.bak.ts`.
- Se puede reutilizar en las tarjetas del Directorio del Inicio y en el Organigrama, y agregar un filtro por país.

## 52. Teléfono de las tarjetas: primero el celular, y si no hay, el del trabajo (paquete 1.0.0.43, noviembre 2026)

**Qué pasaba:** las tarjetas del **Directorio completo** (y las de personas del **Equipo** de cada sitio de área que salen de la búsqueda por departamento) mostraban solo `WorkPhone`, el teléfono fijo/extensión del perfil. Lo que se quería ver era el **celular**.

**Regla:** se muestra `mobilePhone` de Microsoft 365; **solo si la persona no tiene celular** se deja el teléfono del trabajo (`WorkPhone` de la búsqueda o, si falta, `businessPhones[0]` de Graph). Es la misma regla que ya usaba el buscador del Inicio.

**Por qué hace falta Graph:** la búsqueda de personas devuelve `CellPhone` siempre vacío, así que el celular solo se obtiene con `GET /users/{id}?$select=mobilePhone,businessPhones`.

**Cómo está hecho (`DirectorioCompletoWebPart.ts` y `EquipoAreaWebPart.ts`):**
- La tarjeta se pinta al instante con el teléfono que ya trae la búsqueda; el número va dentro de un contenedor `<span class="dir-telbox" data-tel="correo">` (`eq-telbox` en Equipo, ambos con `display: contents`, sin cambiar el diseño).
- Después se piden a Graph los celulares **solo de las tarjetas visibles**, en lotes `$batch` de hasta 20, y se actualiza el número en su sitio si hay celular. No se repite la consulta de una persona ya pedida (`_contactoPedido`). Con el filtro, el buscador o «Ver más» se piden solo los nuevos.
- Si Graph falla (sin permiso, sin red) o la persona no existe (404), no se rompe nada: se queda el teléfono del trabajo.
- Las personas que ya vienen del árbol de Graph en Equipo (jefe y subordinados) traen el celular desde el principio (`telGraph`), así que no se vuelven a consultar.
- **Clave de la consulta = UPN** (`UserName` de la búsqueda), no el correo, por las cuentas cuyo correo no coincide con el UPN (sección 51 / 1.0.0.41). La misma clave se usa ahora para la **foto** del Directorio completo, que antes usaba el correo y fallaba con esas cuentas.
- Permiso: `User.Read.All` (ya aprobado).

**Probado** en el navegador de pruebas con datos simulados: con celular se ve el celular; sin celular pero con teléfono de trabajo se ve el del trabajo; sin ninguno no sale número; un 404 de Graph deja el del trabajo; 15 tarjetas = 1 sola llamada `$batch`; sin errores en consola.

**Despliegue:** `npm run build` → subir `mi-webpart.sppkg` 1.0.0.43 a los catálogos del Intranet y del tenant → **Implementar** → Ctrl+F5. Incluye también la 1.0.0.42 (noticias `?n=`) si aún no se había desplegado.

**Si un celular no aparece:** el campo «Teléfono móvil» del usuario en Microsoft 365 / Entra ID está vacío; hay que rellenarlo allí (el Directorio lo lee de ese campo, no de SharePoint).

## 53. Ocultar por ahora el Organigrama y el buzón de sugerencias (paquetes 1.0.0.46 y 1.0.0.47, diciembre 2026)

**Qué se pidió:** esconder el Organigrama y el botón de sugerencias sin borrar nada, para habilitarlos más adelante.

**Cómo quedó:** un solo archivo de interruptores, `src/common/funciones.ts`:

```ts
export const FUNCIONES = {
  organigrama: false,        // menú «Organigrama» y acceso «Organigrama» en las tarjetas de personas
  buzonSugerencias: false    // botón flotante del buzón de sugerencias
};
```

- **Organigrama oculto** (`organigrama: false`): desaparece la opción del menú superior (`StenHeader`) y el enlace «Organigrama» de las tarjetas del **Directorio completo** y del **Equipo** de los sitios de área. La página `SitePages/Organigrama.aspx` y el webpart siguen intactos (quien tenga la dirección todavía puede abrirla). En los sitios de área (Informática, Comercial…) también se oculta la pestaña **Organigrama** del bloque Equipo y queda solo **Personas** (la lista sigue saliendo del jefe raíz y los departamentos).
- **Buzón oculto** (`buzonSugerencias: false`): la extensión `StenBuzonSugerencias` sale en el primer renglón de `onInit` y no pinta el botón. La lista `Sugerencias` y el flujo de Power Automate (sección 50) no se tocan, así que no se pierde nada.

**Para volver a habilitar:** poner el interruptor en `true`, subir la versión del paquete, `npm run build`, subir `mi-webpart.sppkg` a los catálogos del Intranet y del tenant → **Implementar** → Ctrl+F5. No hace falta volver a registrar nada en SharePoint ni ejecutar scripts.

**Despliegue ahora:** `npm run build` → subir `mi-webpart.sppkg` 1.0.0.47 a los catálogos → **Implementar** → Ctrl+F5.
