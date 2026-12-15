# Cómo trabajar en este repositorio

Guía para quien vaya a cambiar la Intranet: preparar el equipo, hacer un cambio, entregarlo y desplegarlo. La documentación técnica por temas está en [`docs/`](docs/README.md).

## 1. Preparar el equipo

| Herramienta | Versión |
| --- | --- |
| Node.js | 22 LTS (`>=22.14 <23`). Con otra versión `npm install` avisa y la compilación puede fallar. Recomendado: [nvm-windows](https://github.com/coreybutler/nvm-windows) para tener varias. |
| Git | Cualquier versión reciente |
| Editor | VS Code (el repositorio trae `.vscode/` y `.editorconfig`) |

```bash
git clone https://github.com/STEN-Formwork-Systems/STENIntranet.git
cd STENIntranet
npm ci            # instala exactamente lo que dice package-lock.json
npm run build     # debe terminar sin errores y generar sharepoint/solution/mi-webpart.sppkg
```

## 2. Flujo de trabajo

`main` es lo que está (o va a estar) en producción. **No se trabaja directamente sobre `main`.**

1. Crea una rama desde `main` con un nombre corto que diga qué haces:
   - `mejora/barra-favoritas`, `correccion/logo-roto`, `script/area-logistica`, `docs/despliegue`
2. Haz el cambio y compila (`npm run build`).
3. Si el cambio va al paquete, **sube la versión** en `config/package-solution.json` (aparece **dos veces**: `solution.version` y `features[0].version`). Ej.: `1.0.0.48` → `1.0.0.49`.
4. Anota el cambio en [`CHANGELOG.md`](CHANGELOG.md) y, si cambia cómo funciona algo, en la guía de `docs/`.
5. Abre un *pull request* contra `main`. La plantilla te pide lo necesario; GitHub Actions compila el proyecto y deja el `.sppkg` descargable.
6. Otra persona lo revisa y lo aprueba; después se fusiona.

### Mensajes de commit

En español, en presente y diciendo **qué cambia**, con la sección delante:

```
noticias: mostrar 6 noticias en el carrusel compacto
encabezado: agregar barra «Mis favoritas»
scripts: plantilla de sitio de área con equipo desde el AD
docs: pasos de despliegue en el catálogo del tenant
```

Un commit por cambio lógico. No mezclar en el mismo commit un arreglo y un rediseño.

## 3. Desplegar

1. Descarga el `.sppkg` del *pull request* fusionado (pestaña **Actions** → la ejecución → *Artifacts*) o compílalo tú con `npm run build`.
2. Súbelo al catálogo de aplicaciones del **Intranet** y al del **tenant** (`/sites/appcatalog`).
3. Pulsa **Implementar** marcando «disponible en todos los sitios». Subir el archivo no basta.
4. Recarga la página con Ctrl+F5.

Detalle y solución de problemas: [`docs/01-entorno-y-despliegue.md`](docs/01-entorno-y-despliegue.md).

## 4. Dónde va cada cosa

| Quiero… | Lo hago en |
| --- | --- |
| Un webpart nuevo | `src/webparts/<nombreEnCamelCase>/` con su `*.manifest.json` (GUID nuevo y único) |
| Cambiar el menú, el pie o el buzón | `src/extensions/stenHeader`, `stenFooter`, `stenBuzonSugerencias` |
| Código que usan varios webparts | `src/common/` |
| Crear listas, columnas o páginas en SharePoint | Un script en `scripts/` (ver abajo) |
| Explicar cómo funciona algo | `docs/` (el tema que corresponda) |

### Reglas para webparts

- Diseño STEN: rojo `#D70D17` (botones `#DA1F26`), texto `#313131`, fondo `#F7F7F8`, tarjetas blancas con radio 20–24 px, botones en píldora, tipografía Arimo. Cada webpart lleva su propio CSS.
- **Escapa todo texto que venga de listas** antes de pintarlo; enlaces e imágenes solo `http(s)` o rutas `/…`.
- Los datos viven en listas de SharePoint para que el contenido se edite sin recompilar.
- Lee las «Reglas que ya costaron tiempo» de [`CLAUDE.md`](CLAUDE.md) antes de tocar páginas, Graph o la búsqueda de personas.

### Reglas para scripts

- **Repetibles**: volver a pegarlos no duplica nada.
- Cabecera con *qué hace*, *antes* y *cómo usarlo*; los datos que se cambian, en un bloque al principio.
- Mensajes en español y terminan con «LISTO».
- Sin datos personales más allá de lo imprescindible. Índice en [`scripts/README.md`](scripts/README.md).

## 5. Seguridad

Antes del primer cambio lee [`SECURITY.md`](SECURITY.md). Lo más importante: **nunca subas contraseñas, claves ni archivos `.env`**, y lee cualquier script antes de pegarlo en la consola.
