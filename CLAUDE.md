# CLAUDE.md — Intranet STEN (SPFx)

Contexto para Claude Code. Responde y documenta **en español**. La guía detallada está en `docs/` (índice en `docs/README.md`); este archivo solo trae lo imprescindible para retomar el trabajo.

## Qué es este proyecto

Intranet corporativa de **STEN Formwork Systems** hecha con **SharePoint Framework (SPFx 1.23, toolchain Heft)**: webparts y Application Customizers en una sola solución (`mi-webpart.sppkg`).

- Sitio en producción: `https://stensa.sharepoint.com/sites/Intranet` (página de inicio real: `SitePages/TopicHome.aspx`).
- Catálogo del Intranet: `/sites/Intranet/AppCatalog`. Catálogo del tenant: `https://stensa.sharepoint.com/sites/appcatalog`.
- Versión actual del paquete: ver `config/package-solution.json` (líneas `version`, dos veces; subirla en cada entrega).
- Node `>=22.14 <23`. Sin Gulp: se usa `npm run build`, `npm run start`.

## Comandos

```bash
npm run build     # heft test --clean --production + package-solution  → sharepoint/solution/mi-webpart.sppkg
npm run start     # workbench alojado; requiere initialPage en config/serve.json (tenant real)
```

Despliegue: subir el `.sppkg` al catálogo del Intranet **y** al del tenant → pulsar **Implementar** (marcar «disponible en todos los sitios») → Ctrl+F5. Subir el archivo no basta. Detalle en `docs/01-entorno-y-despliegue.md`.

## Estructura

- `src/webparts/<nombre>/` — un webpart por carpeta (manifest con su GUID). Inicio: bienvenida, accesosRapidos, noticias, heroInicio, avisosUrgentes, mapaGlobal, directorio. Secciones: areas, documentos, aplicaciones, soporteTI, directorioCompleto, organigrama, noticiaDetalle. Sitios de área: informacionArea, equipoArea, portadaArea, documentosCarpetas.
- `src/extensions/` — `stenHeader` (menú superior), `stenFooter` (barra inferior con relojes y redes), `stenBuzonSugerencias`. Se registran **a mano por REST** como acciones personalizadas (ver `docs/01-entorno-y-despliegue.md`, sección 23).
- `src/common/` — utilidades compartidas: `funciones.ts` (interruptores para ocultar/mostrar Organigrama y buzón de sugerencias), `appsFavoritas.ts` (favoritas por persona, compartidas por la página Aplicaciones y la barra «Mis favoritas» del encabezado), `anchoCompleto.ts`, `noticiasUtil.ts`, `organigramaVista.ts`, `paises.ts`, `desplazar.ts`.
- `scripts/` — scripts de aprovisionamiento (`provision-*.js`, `arreglar-noticias.js`, `mover-*.js`…), con índice en `scripts/README.md`. Se **pegan en la consola del navegador** (F12, `allow pasting`) estando en el Intranet; son repetibles.
- `docs/` — guía por temas y guía rápida en PDF para usuarios (`docs/Intranet-STEN-guia-rapida.pdf`).
- Raíz: `README.md` (presentación), `CONTRIBUTING.md` (flujo de trabajo), `SECURITY.md` (reglas de seguridad), `CHANGELOG.md` (versiones). `.github/workflows/build.yml` compila cada *pull request*.

## Reglas que ya costaron tiempo (no repetir)

1. **`?id=` está reservado en páginas de SitePages** (es el Id del elemento de la biblioteca). Usar `n`, `u`, `q`… como parámetros. Noticias usa `Noticia.aspx?n=<Id>`.
2. **En STEN el correo suele ser distinto del UPN.** Graph `/users/{x}` acepta solo id o UPN; si solo hay correo, resolver con `/users?$filter=mail eq '…'`. SharePoint `ensureuser` necesita el UPN (`UserName` de la búsqueda de personas).
3. **La búsqueda de personas** (`sourceid='b09a7990-05ea-4af9-81ef-edfab16c4e31'`): no usar `sortlist` (da 400; ordenar en el cliente) y `CellPhone` llega vacío → el celular sale de Graph `mobilePhone`; si no hay, se muestra `WorkPhone`/`businessPhones[0]`.
4. **Graph**: `msGraphClientFactory.getClient('3')`, permiso `User.Read.All` ya aprobado. Peticiones masivas con `$batch` (máx. 20 por llamada).
5. **API de páginas modernas**: `CanvasContent1` es un arreglo JSON de controles, no HTML. Las páginas nuevas salen con nombre aleatorio y hay que renombrarlas con `moveto`. No agregar webparts «a ciegas» en modo Editar con el lienzo vacío (guarda un HelloWorld). Recuperar versiones con `RestoreByLabel` + `publish`.
6. **Almacenamiento del navegador**: nada de `localStorage` para datos compartidos; solo comodidades por usuario (ej. aplicaciones favoritas, caché de redes sociales) y siempre dentro de try/catch.
7. **Todo texto que venga de listas se escapa** antes de pintarlo; enlaces/imágenes solo `http(s)` o rutas `/…`.
8. **Ancho completo**: los bloques a borde de página usan `src/common/anchoCompleto.ts` (mide `contentScrollRegion`); no se aplica en modo edición.
9. Claude no puede **escribir** en SharePoint desde su entorno: las escrituras se entregan como scripts para pegar en la consola; Claude solo lee.
10. **Nunca** escribir secretos (contraseñas, claves, `client secret`, `.env`) en el repositorio; ver `SECURITY.md`.

## Diseño (identidad STEN)

Rojo `#D70D17` (botones `#DA1F26`), texto `#313131`, fondo `#F7F7F8`, gris STEN `#282323`; tarjetas blancas sin borde con radio 20–24 px; botones en píldora; tipografía Arimo con respaldo a Helvetica Neue. Cada webpart lleva su propio CSS (no hay hoja común).

## Verificación sin compilar completo

`tsc` y `eslint` completos tardan demasiado en equipos limitados: comprobar sintaxis con `typescript.transpileModule` sobre los archivos tocados y probar el HTML en un Chromium con datos simulados. La compilación real (`npm run build`) se hace en Windows (la `node_modules` es de Windows).

## Convenciones de trabajo

- Antes de editar un archivo grande, guardar copia fuera del repo (`*.bak.ts` está ignorado por git).
- Cambios de datos/estructura en SharePoint → script en `scripts/` repetible, con mensajes en español y terminando en «LISTO».
- Trabajar en una rama y entregar por *pull request* contra `main` (ver `CONTRIBUTING.md`); commits en español con la sección delante (`noticias: …`).
- Al cerrar un cambio: subir versión del paquete, anotarla en `CHANGELOG.md`, añadir una sección a la guía en `docs/` y avisar los pasos de despliegue.
- Datos personales de empleados: no se escriben en `docs/`; en los scripts solo la configuración operativa necesaria (por ejemplo el jefe raíz de un equipo).

## Pendiente / ideas abiertas

Ver `docs/pendientes.md`.
