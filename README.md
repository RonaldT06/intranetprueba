# Intranet STEN

[![Compilar](https://github.com/STEN-Formwork-Systems/STENIntranet/actions/workflows/build.yml/badge.svg)](https://github.com/STEN-Formwork-Systems/STENIntranet/actions/workflows/build.yml)
![SPFx 1.23](https://img.shields.io/badge/SPFx-1.23-0078d4)
![Node 22](https://img.shields.io/badge/Node.js-22_LTS-339933)
![Uso interno](https://img.shields.io/badge/uso-interno-D70D17)

Intranet corporativa de **STEN Formwork Systems** sobre SharePoint Online: portada, noticias, áreas, documentos, aplicaciones, soporte TI y directorio, con el estilo visual de [stenformwork.com](https://www.stenformwork.com).

Está hecha con **SharePoint Framework (SPFx 1.23, Heft)** como una única solución (`mi-webpart.sppkg`) con webparts y extensiones. El contenido vive en listas de SharePoint, así que se mantiene **sin recompilar**.

> **Repositorio privado de uso interno.** Contiene direcciones del tenant de STEN. Lee [`SECURITY.md`](SECURITY.md) antes de contribuir.

---

## Empezar en 3 pasos

Necesitas **Node.js 22 LTS** (`>=22.14 <23`) y Git.

```bash
npm ci            # instala las dependencias exactas
npm run build     # genera sharepoint/solution/mi-webpart.sppkg
```

Después, sube el `.sppkg` al catálogo de aplicaciones del Intranet **y** al del tenant, pulsa **Implementar** («disponible en todos los sitios») y recarga con Ctrl+F5. Detalle en [`CONTRIBUTING.md`](CONTRIBUTING.md#3-desplegar).

> Cada *pull request* se compila solo en GitHub Actions y deja el `.sppkg` listo para descargar en la pestaña **Actions**.

## Qué incluye

| Sección | Componentes |
| --- | --- |
| Portada y accesos | `bienvenida`, `accesosRapidos`, `heroInicio`, `mapaGlobal`, `zonasHorarias` |
| Noticias y avisos | `noticias` (carrusel y página con filtros), `noticiaDetalle`, `avisosUrgentes` |
| Áreas y sitios de área | `areas`, `informacionArea`, `equipoArea`, `portadaArea`, `documentosCarpetas` |
| Documentos y aplicaciones | `documentos`, `aplicaciones` (con favoritas) |
| Soporte TI | `soporteTI` |
| Personas | `directorio`, `directorioCompleto`, `organigrama` (Microsoft Graph) |
| Sitios especiales | `portalItinerarios` (Portal de Itinerarios Colombia) |
| Extensiones (en todas las páginas) | `stenHeader` (menú y «Mis favoritas»), `stenFooter` (relojes y redes), `stenBuzonSugerencias` |

Los datos vienen de listas de SharePoint: `Noticias`, `AvisosUrgentes`, `Areas`, `AplicacionesSTEN`, `PreguntasTI`, `RedesSociales`, `Sugerencias`, `EquipoArea`…

## Estructura del repositorio

```
├── src/
│   ├── webparts/        un webpart por carpeta (código + manifest + imágenes)
│   ├── extensions/      menú superior, barra inferior y buzón de sugerencias
│   └── common/          utilidades compartidas (favoritas, interruptores, ancho completo…)
├── scripts/             scripts para pegar en la consola de SharePoint (crean listas y páginas)
├── docs/                guía técnica por temas + guía rápida en PDF para usuarios
├── config/              configuración de SPFx (versión del paquete en package-solution.json)
├── sharepoint/assets/   definiciones que viajan en el paquete
├── teams/               iconos para Microsoft Teams
└── .github/             compilación automática y plantillas de issues / pull requests
```

## Documentación

| Para… | Lee |
| --- | --- |
| Entender cómo funciona cada sección | [`docs/`](docs/README.md) |
| Crear listas, páginas o sitios de área | [`scripts/README.md`](scripts/README.md) |
| Hacer y entregar un cambio | [`CONTRIBUTING.md`](CONTRIBUTING.md) |
| Saber qué cambió en cada versión | [`CHANGELOG.md`](CHANGELOG.md) |
| Reglas de seguridad y cómo reportar | [`SECURITY.md`](SECURITY.md) |
| Retomar el proyecto con Claude Code | [`CLAUDE.md`](CLAUDE.md) |
| Usuarios finales | [Guía rápida (PDF)](docs/Intranet-STEN-guia-rapida.pdf) |

Lo pendiente está en [`docs/pendientes.md`](docs/pendientes.md).

## Requisitos de permisos

- Administrador de SharePoint para el catálogo de aplicaciones.
- Administrador de Entra ID para aprobar el permiso de Microsoft Graph **`User.Read.All`** (fotos, teléfonos y organigrama).

## Licencia

Software propietario de STEN Formwork Systems, de uso interno. Ver [`LICENSE`](LICENSE).
