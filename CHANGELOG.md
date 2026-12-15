# Historial de cambios

Versiones del paquete `mi-webpart.sppkg` (número en [`config/package-solution.json`](config/package-solution.json)). Cada entrada enlaza a la sección de la guía que explica el cambio en detalle.

Formato: lo más nuevo arriba. Al entregar un cambio, añade una línea en **Sin publicar**; al subir la versión, muévela bajo su número.

## Sin publicar

- Repositorio preparado para GitHub: `README`, `CONTRIBUTING`, `SECURITY`, este `CHANGELOG`, plantillas de *issues* y *pull requests*, y compilación automática con GitHub Actions.
- Índice de scripts en [`scripts/README.md`](scripts/README.md); la guía rápida en PDF pasa a `docs/`; se retira `scripts/restyle.py` (ya aplicado).

## 1.0.0.48 — diciembre 2026

- Barra «Mis favoritas» en el encabezado, compartida con la página Aplicaciones ([§54](docs/06-documentos-y-aplicaciones.md)).

## 1.0.0.44 – 1.0.0.47 — diciembre 2026

- Portal de Itinerarios Colombia: sitio aparte de una sola página con formulario de Forms (1.0.0.44); en el celular, botón para abrir el formulario (1.0.0.45) ([README](scripts/portal-itinerarios/README.md)).
- Organigrama y buzón de sugerencias ocultos por ahora con interruptores en `src/common/funciones.ts` (1.0.0.46–47, [§53](docs/08-directorio-y-organigrama.md)).

## 1.0.0.29 – 1.0.0.43 — noviembre 2026

- Tarjetas de personas: primero el celular y, si no hay, el teléfono del trabajo (1.0.0.43, [§52](docs/08-directorio-y-organigrama.md)).
- Noticias: arreglo de la página en blanco por el parámetro `?id=` ([§51](docs/04-noticias.md)).
- Buzón de sugerencias con aviso por correo vía Power Automate ([§50](docs/07-soporte-ti-y-sugerencias.md)).
- Equipo de los sitios de área desde el AD: organigrama y personas con banderas ([§49](docs/05-areas-y-sitios-de-area.md)).
- Directorio completo: búsqueda arreglada y Organigrama ([§48](docs/08-directorio-y-organigrama.md)).
- Inicio: Noticias debajo de la portada, accesos rápidos más compactos, directorio con más datos y barra inferior con redes sociales ([§44–47](docs/03-pagina-de-inicio.md), [§46](docs/02-encabezado-pie-y-redes.md)).
- Accesos de la portada desde la lista AplicacionesSTEN ([§43](docs/06-documentos-y-aplicaciones.md)).

## 1.0.0.1 – 1.0.0.28 — septiembre y octubre 2026

- Nuevo estilo visual alineado con la web de STEN; portada, mapa, noticias, áreas, documentos y aplicaciones a ancho completo ([§30–40](docs/03-pagina-de-inicio.md)).
- Sitios de área: Customer Service Colombia, plantilla de una sola página e Informática como subsitio ([§32, 41, 42](docs/05-areas-y-sitios-de-area.md)).
- Secciones Áreas, Documentos, Aplicaciones, Soporte TI y Directorio ([§25–29](docs/README.md)).
- Despliegue en el sitio oficial `Intranet` ([§23](docs/01-entorno-y-despliegue.md)).
- Encabezado y pie como Application Customizers, Noticias, Hero de bienvenida, Accesos rápidos, Avisos urgentes y buzón de sugerencias ([§11–22](docs/README.md)).
