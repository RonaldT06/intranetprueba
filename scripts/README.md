# Scripts de aprovisionamiento

Scripts de JavaScript que crean y ajustan listas, columnas, páginas y sitios en SharePoint. **No se ejecutan con Node**: se pegan en la consola del navegador estando en el Intranet.

## Cómo se usan

1. Si el script lo pide, primero compila (`npm run build`) y sube e implementa el `.sppkg` con la versión indicada en su cabecera.
2. Abre `https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx` con una cuenta **propietaria** del sitio.
3. F12 → pestaña **Consola** → escribe `allow pasting` + Enter (solo la primera vez).
4. **Lee el script**, cambia el bloque de datos del principio si hace falta, pégalo entero y pulsa Enter.
5. Debe terminar con **«LISTO»**. Si no, lee el error antes de repetir.

Todos son **repetibles**: lo que ya existe no se duplica. Se ejecutan con tus permisos; ver [`../SECURITY.md`](../SECURITY.md).

## Índice

### Secciones del Intranet

| Script | Qué hace | Guía |
| --- | --- | --- |
| `provision-noticias.js` | Lista Noticias y páginas `Noticias.aspx` / `Noticia.aspx` | [04](../docs/04-noticias.md) |
| `provision-noticias-columnas.js` | Columnas extra de la lista Noticias | [04](../docs/04-noticias.md) |
| `provision-avisos.js` | Lista AvisosUrgentes (carrusel con imágenes) | [03](../docs/03-pagina-de-inicio.md) |
| `provision-areas.js` | Lista Areas con las 19 áreas y página `Areas.aspx` | [05](../docs/05-areas-y-sitios-de-area.md) |
| `provision-documentos.js` | Columnas de la biblioteca y página `Documentos.aspx` | [06](../docs/06-documentos-y-aplicaciones.md) |
| `provision-aplicaciones.js` | Lista AplicacionesSTEN y página `Aplicaciones.aspx` | [06](../docs/06-documentos-y-aplicaciones.md) |
| `provision-soporte.js` | Lista PreguntasTI y página `SoporteTI.aspx` | [07](../docs/07-soporte-ti-y-sugerencias.md) |
| `provision-sugerencias.js` | Lista Sugerencias con permisos de «solo agregar» | [07](../docs/07-soporte-ti-y-sugerencias.md) |
| `provision-directorio.js` | Página `Directorio.aspx` | [08](../docs/08-directorio-y-organigrama.md) |
| `provision-organigrama.js` | Página `Organigrama.aspx` | [08](../docs/08-directorio-y-organigrama.md) |
| `provision-redes-sociales.js` | Lista RedesSociales del pie de página | [02](../docs/02-encabezado-pie-y-redes.md) |

### Sitios de área

| Script | Qué hace |
| --- | --- |
| `provision-area-sitio.js` | **Plantilla**: copia, cambia el bloque «DATOS DEL ÁREA» y pega |
| `provision-area-comercial.js` | Subsitio Comercial (sale de la plantilla) |
| `provision-equipo-area.js` | Agrega el Equipo desde el AD a un sitio de área que ya existe |
| `provision-customerservice-colombia.js` | Sitio aparte Customer Service Colombia |
| `provision-customerservice-colombia-pagina-unica.js` | Customer Service Colombia en formato de una sola página |
| `portal-itinerarios/` | Portal de Itinerarios Colombia (tiene su propio [README](portal-itinerarios/README.md)) |

Guía: [05-areas-y-sitios-de-area.md](../docs/05-areas-y-sitios-de-area.md).

### Mantenimiento y reparación

| Script | Qué hace |
| --- | --- |
| `provision-avisos-inicio.js` | Mueve los Avisos urgentes de Noticias al Inicio |
| `mover-noticias-arriba.js` | Sube Noticias justo debajo de la portada del Inicio |
| `mover-mapa-abajo.js` | Baja el Mapa global al final del Inicio |
| `arreglar-noticias.js` | Restaura `Noticias.aspx` y rehace `Noticia.aspx` |
| `reparar-pagina-noticia.js` | Solo rehace `Noticia.aspx` |

Si un cambio de página no gusta: en SharePoint, *Historial de versiones → Restaurar*.

## Escribir un script nuevo

Copia la estructura de uno parecido: cabecera con **qué hace / antes / cómo usarlo**, bloque de datos al principio, todo dentro de `(async () => { … })()`, repetible, mensajes en español y «LISTO» al final. Añádelo a este índice.
