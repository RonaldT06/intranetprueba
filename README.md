# Intranet STEN — SharePoint Framework

Intranet corporativa de **STEN Formwork Systems** sobre SharePoint Online: portada, noticias, áreas, documentos, aplicaciones, soporte TI, directorio y organigrama, con el estilo visual de la web de STEN. Hecha con SPFx 1.23 (Heft) como una única solución con webparts y extensiones.

> Repositorio privado de uso interno. Contiene rutas del tenant de STEN.

## Qué incluye

| Sección | Componente principal |
| --- | --- |
| Portada y accesos | `BienvenidaWebPart`, `AccesosRapidosWebPart` |
| Noticias | `NoticiasWebPart` (carrusel, página con filtros), `NoticiaDetalleWebPart`, `HeroInicioWebPart` |
| Avisos urgentes | `AvisosUrgentesWebPart` |
| Áreas y sitios de área | `AreasWebPart`, `InformacionAreaWebPart`, `EquipoAreaWebPart`, `PortadaAreaWebPart` |
| Documentos | `DocumentosWebPart`, `DocumentosCarpetasWebPart` |
| Aplicaciones | `AplicacionesWebPart` |
| Soporte TI | `SoporteTIWebPart` |
| Personas | `DirectorioWebPart`, `DirectorioCompletoWebPart`, `OrganigramaWebPart` (Microsoft Graph) |
| Mapa global | `MapaGlobalWebPart` |
| Extensiones | `StenHeader` (menú), `StenFooter` (relojes y redes), `StenBuzonSugerencias` |

Los datos viven en listas de SharePoint (Noticias, AvisosUrgentes, Areas, AplicacionesSTEN, PreguntasTI, RedesSociales, Sugerencias…), de modo que el contenido se mantiene sin recompilar.

## Requisitos

- Node.js 22 LTS (`>=22.14 <23`).
- Permisos de administrador de SharePoint para el catálogo de aplicaciones y de Entra ID para aprobar el permiso de Microsoft Graph `User.Read.All` (fotos, celulares, organigrama).

## Compilar y desplegar

```bash
npm install
npm run build          # genera sharepoint/solution/mi-webpart.sppkg
```

1. Subir `mi-webpart.sppkg` al catálogo del sitio Intranet y al del tenant.
2. Pulsar **Implementar** (marcando «disponible en todos los sitios»).
3. Recargar la página con Ctrl+F5.

Para desarrollo: `npm run start` (hay que poner la dirección del workbench del tenant en `config/serve.json`).

## Scripts de aprovisionamiento

La carpeta `scripts/` contiene scripts JavaScript que crean listas, columnas y páginas. Se pegan en la consola del navegador (F12) abierta en el Intranet y son repetibles. Cada uno trae su explicación en la cabecera.

## Documentación

Guía completa por temas en [`docs/`](docs/README.md). Para quien retome el proyecto con Claude Code, ver [`CLAUDE.md`](CLAUDE.md). Guía rápida para usuarios: `documentacion/Intranet-STEN-guia-rapida.pdf`.

## Estado

El historial de versiones del paquete (1.0.0.1 → actual) y los cambios de cada una están en la guía; el pendiente en [`docs/pendientes.md`](docs/pendientes.md).
