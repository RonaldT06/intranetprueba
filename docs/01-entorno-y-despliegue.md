# Entorno, compilación y despliegue

> Parte de la guía del proyecto STEN Intranet (SPFx). Las secciones conservan su numeración original; para el índice completo ver [README](README.md).

## 1. Prerrequisitos

- **Node.js LTS** (v22 "Jod" o v24 "Krypton", ambas activas como LTS a esta fecha). SPFx solo soporta versiones LTS, no las "Current". Verificar con `node --version`.
- **Visual Studio Code** (o el editor que prefieras).
- Un **sitio de SharePoint real** donde tengas permisos suficientes para probar (ver sección 5 — ya no existe una alternativa 100% local) y, más adelante, acceso al **catálogo de aplicaciones** (App Catalog) del tenant o del sitio para publicar.

## 2. Instalar las herramientas globales

```bash
npm install @rushstack/heft yo @microsoft/generator-sharepoint --global
```

- `heft`: el motor que compila, empaqueta y sirve el proyecto (reemplazó a Gulp desde SPFx 1.22).
- `yo` (Yeoman): el generador de proyectos.
- `@microsoft/generator-sharepoint`: la plantilla específica de SPFx que usa Yeoman.

Verificar versión después de instalar: `npm list -g @microsoft/generator-sharepoint` debe mostrar 1.22.x o más nuevo (a esta fecha, la última es 1.23.2). Si muestra una versión vieja (1.11, 1.20, etc.), ver la sección 10 de solución de problemas.

## 3. Crear el proyecto

```bash
mkdir mi-webpart
cd mi-webpart
yo @microsoft/sharepoint
```

El asistente pregunta, en este orden (desde que se retiraron varias preguntas en SPFx v1.14, el flujo quedó más corto):

1. **What is your solution name?** → aceptar el default (Enter) o escribir un nombre.
2. **Which type of client-side component to create?** → `WebPart`
3. **What is your Web part name?** → p. ej. `HelloWorld`
4. **Which template would you like to use?** → `Minimal` para un primer webpart simple (la opción más rápida para confirmar que el entorno funciona); `React` cuando se vaya a construir algo más completo (por ejemplo conectado a una lista de SharePoint); `No framework` es la opción intermedia, ya menos usada.

Tarda 1-3 minutos instalando dependencias.

## 4. Estructura clave del proyecto generado

- `src/webparts/<nombre>/<Nombre>WebPart.ts` — el código del webpart (método `render()` dibuja el HTML).
- `src/webparts/<nombre>/<Nombre>WebPart.manifest.json` — metadatos y propiedades por defecto.
- `config/serve.json` — configura contra qué página abre el navegador al correr `npm run start` (ver sección 5).
- `config/package-solution.json` — configuración de cómo se empaqueta la solución (.sppkg).

## 5. Probar el webpart (workbench)

```bash
npm run start
```

(Ya no se usa `gulp serve` — las versiones actuales del generador, 1.22+, no incluyen Gulp para nada.)

**Importante — cambio respecto a tutoriales viejos:** el toolchain Heft (1.22+) **eliminó el workbench local puro** (`https://localhost:4321/temp/workbench.html`, el que no necesitaba ningún sitio de SharePoint). Ya no existe esa opción. Ahora `npm run start` solo funciona contra un **sitio real de SharePoint** (el "hosted workbench"): levanta un servidor local que sirve el código del webpart, y abre en el navegador una página dentro de tu propio tenant que carga ese código vía un parámetro de depuración (`debugManifestsFile`).

Pasos para que funcione:

1. Abrir `config/serve.json` y en la propiedad `"initialPage"` poner la URL del workbench de tu propio tenant:
   ```json
   "initialPage": "https://TU-TENANT.sharepoint.com/_layouts/15/workbench.aspx"
   ```
   (reemplazar `TU-TENANT` por el dominio real de SharePoint de STEN).
2. Guardar y correr `npm run start` de nuevo — si el proceso ya estaba corriendo, hay que pararlo del todo (`Ctrl+C`, y si sigue sin tomar el cambio, matar procesos colgados de Node con `taskkill /F /IM node.exe` en una terminal nueva) y volver a arrancarlo, porque `serve.json` solo se lee al iniciar, no en caliente.
3. Si el navegador pide confiar en el certificado de desarrollo local, aceptar.
4. Iniciar sesión con la cuenta de STEN si lo pide.
5. Una vez cargado, agregar el webpart al workbench con el ícono de la caja de herramientas y ver los cambios en vivo mientras se edita el código.

Nota: como el workbench alojado también se retira el 1 de diciembre de 2026 (según el roadmap publicado por Microsoft a mitad de 2026) y ya no hay alternativa local, es probable que para esa fecha Microsoft publique un reemplazo (posiblemente ligado a `@microsoft/spfx-cli` o a "in-page debugging"). Vale la pena revisar la documentación oficial más cerca de esa fecha.

## 6. Editar el webpart

En `<Nombre>WebPart.ts`, el método `render()` define qué se muestra. Para imágenes propias (por ejemplo un logo) que quieras que viajen empaquetadas con el proyecto en vez de depender de una URL externa: creá una carpeta `assets` dentro de `src/webparts/<nombre>/`, poné ahí el archivo, e importalo arriba del archivo con `import miLogo from './assets/mi-logo.png';` (mismo estilo que el import de `.module.scss` que ya trae el archivo por defecto), y usalo como `${miLogo}` dentro del template. Si TypeScript tira "Cannot find module... or its corresponding type declarations", crear un archivo `assets.d.ts` en esa misma carpeta con:
```typescript
declare module '*.png' {
  const value: string;
  export default value;
}
```

Las propiedades configurables por el usuario final (panel de propiedades) se definen en `getPropertyPaneConfiguration()`, usando controles como `PropertyPaneTextField`, `PropertyPaneCheckbox`, `PropertyPaneDropdown`, etc.

## 7. Empaquetar para producción

```bash
npm run build
```

En un proyecto Heft moderno, este comando compila y genera directamente el archivo `.sppkg` dentro de la carpeta `sharepoint/solution/`. (Los proyectos más viejos, basados en Gulp, usaban `gulp bundle --ship` y `gulp package-solution --ship` por separado — si ves esos comandos en tutoriales antiguos, es la versión previa del toolchain.)

## 8. Desplegar en SharePoint

1. Ir al **App Catalog** del tenant (o del sitio, si usas un catálogo a nivel de sitio).
2. Subir el archivo `.sppkg` generado.
3. SharePoint preguntará si confías en la solución (y si pide permisos de API, un administrador debe aprobarlos en el centro de administración).
4. Agregar la app al sitio donde la vas a usar (**Contenido del sitio → Agregar una aplicación**).
5. Editar una página del sitio y agregar el webpart desde el selector de webparts.

**Posible bloqueo organizacional:** si al ir a "Contenido del sitio → Nuevo → App" aparece el mensaje *"Su organización no permite aplicaciones personalizadas o de la Tienda SharePoint en este momento"*, es una política a nivel de todo el tenant — no algo que se resuelva desde el sitio ni con permisos de dueño de sitio, y **no hay ningún botón para esto en el Centro de administración de SharePoint moderno** (se buscó en "Más características" y no está ahí). Habilitar el catálogo de aplicaciones solo para un sitio se hace exclusivamente por **PowerShell**, con el módulo `Microsoft.Online.SharePoint.PowerShell`:

```powershell
Install-Module -Name Microsoft.Online.SharePoint.PowerShell -Force
Connect-SPOService -Url https://stensa-admin.sharepoint.com
Add-SPOSiteCollectionAppCatalog -Site "https://stensa.sharepoint.com/sites/intranetTESTCOLOMBIA"
```

Requiere: rol de **administrador de SharePoint** en el tenant, y ser administrador de la colección de sitios tanto del catálogo de aplicaciones del tenant como del sitio destino. Después de correr esto, volver a "Contenido del sitio → Nuevo → App" en el sitio y subir el `.sppkg` normalmente.

Alternativa sin PowerShell: pedirle a un administrador que suba el `.sppkg` directamente al **catálogo de aplicaciones del tenant** (Centro de administración → Más características → Aplicaciones), en vez de usar un catálogo a nivel de sitio.

Mientras esto no esté resuelto, se puede seguir desarrollando y probando normalmente con `npm run start` contra el Workbench (sección 5) — el bloqueo solo afecta el paso final de instalar la app en el sitio real.

**Flujo de dos sitios en este proyecto:** `intranetTESTCOLOMBIA` es exclusivamente el sandbox de desarrollo/pruebas (Workbench alojado, sección 5) — no necesita catálogo de aplicaciones propio. `Intranet` (alias "STEN INTRANET") es el sitio de producción real donde se instala la app terminada vía catálogo de aplicaciones (ya habilitado ahí con `Add-SPOSiteCollectionAppCatalog` apuntando a `/sites/Intranet`). No hace falta repetir el comando sobre TESTCOLOMBIA.

## 9. Notas

- Microsoft está reemplazando Yeoman por una nueva herramienta, `@microsoft/spfx-cli`, pero **todavía está en preview** (no recomendada para producción a septiembre 2026). Por ahora, Yeoman + `generator-sharepoint` sigue siendo el camino estable.
- Documentación oficial: [Set up your SPFx development environment](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/set-up-your-development-environment), [Build your first web part](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/web-parts/get-started/build-a-hello-world-web-part), [Yeoman generator for SPFx](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/yeoman-generator-for-spfx-intro), [Add-SPOSiteCollectionAppCatalog](https://learn.microsoft.com/en-us/powershell/module/microsoft.online.sharepoint.powershell/add-spositecollectionappcatalog?view=sharepoint-ps), [Debug SharePoint Framework Application Customizer](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/extensions/get-started/serving-your-extension-from-sharepoint).

## 10. Solución de problemas

### A. Falla compilando `node-sass` al crear el proyecto (busca `python2`)

Síntoma típico en Windows, justo después de `yo @microsoft/sharepoint`:

```
npm error path ...\node_modules\node-sass
gyp verb check python checking for Python executable "python2" in the PATH
gyp verb `which` failed Error: not found: python2
```

**Causa:** `node-sass` es un paquete descontinuado que ya no forma parte del generador actual de SPFx (desde el toolchain Heft, v1.22+, no se usa más). Si aparece, es señal de que el `@microsoft/generator-sharepoint` instalado globalmente en esa máquina está desactualizado (una versión vieja, basada en Gulp).

**Solución:**

1. Revisar qué versión hay instalada: `npm list -g --depth=0` (o `npm list -g @microsoft/generator-sharepoint`). Si muestra 1.20 o menos, confirma el diagnóstico.
2. Reinstalar apuntando explícitamente al registro público, por si hay un proxy/mirror corporativo sirviendo una versión vieja cacheada:
   ```powershell
   npm uninstall -g @microsoft/generator-sharepoint
   npm cache clean --force
   npm install -g @microsoft/generator-sharepoint@latest --registry=https://registry.npmjs.org
   ```
3. Confirmar que quedó en 1.22.x o más nuevo: `npm list -g @microsoft/generator-sharepoint`.
4. **Importante:** borrar por completo la carpeta del proyecto viejo y regenerarla desde cero — actualizar el generador global NO actualiza un proyecto ya creado. Salir de la carpeta antes de borrarla (no se puede borrar la carpeta en la que estás parado):
   ```powershell
   cd C:\code
   rmdir /s /q webpart
   mkdir webpart
   cd webpart
   yo @microsoft/sharepoint
   ```

### B. `gulp serve` dice "Local gulp not found" / `npm run start` dice "Missing script: start"

Ambos son síntoma de estar parado en un proyecto viejo (generado con una versión anterior del generador, basada en Gulp) o en una carpeta a medio generar. Las versiones actuales (1.22+) no usan Gulp — el comando correcto es siempre `npm run start`, nunca `gulp serve`. Si `npm run start` da "Missing script", repetir el paso 4 de arriba: salir de la carpeta, borrarla, recrearla con `yo @microsoft/sharepoint`, y recién ahí correr `npm run start` dentro de la carpeta ya regenerada.

### C. `npm run start` abre `https://{tenantdomain}/_layouts/workbench.aspx...` literal (DNS_PROBE_FINISHED_NXDOMAIN)

`{tenantdomain}` es un valor de ejemplo sin reemplazar en `config/serve.json`. Además, ojo: **el workbench local (`/temp/workbench.html`) ya no existe** en el toolchain Heft — da "Cannot GET" si se intenta usar. Hay que configurar `initialPage` en `config/serve.json` apuntando al workbench real del tenant de SharePoint (ver sección 5, punto 1) e iniciar sesión ahí.

### D. Al agregar una app al sitio: "Su organización no permite aplicaciones personalizadas..."

Ver sección 8 — es un bloqueo de política del tenant. Se resuelve con el cmdlet de PowerShell `Add-SPOSiteCollectionAppCatalog` (no hay opción equivalente en el Centro de administración moderno vía clics).

### E. La Application Customizer no aparece en el workbench (todo carga bien pero sin el encabezado)

Causas más comunes, en orden de probabilidad:

1. **El GUID no coincide**: el `id` que quedó como clave dentro de `customActions` en `config/serve.json` tiene que ser exactamente el mismo `id` que figura en el `.manifest.json` de la extensión.
2. **El servidor no tomó el `serve.json` nuevo**: como solo se lee al arrancar, hay que parar del todo (`Ctrl+C`, y si algo quedó colgado, `taskkill /F /IM node.exe`) y volver a correr `npm run start`.
3. Confirmar en la barra de direcciones del navegador que la URL del workbench, ya cargada, incluya un parámetro `customActions=...` con contenido.
4. Revisar la consola del navegador (F12) por errores relacionados a `ClientSideComponentId` o `manifests.js`.

### F. `Connect-PnPOnline -Interactive` da "Please specify a valid client id for an Entra ID App Registration" / "Specified method is not supported"

**Causa:** desde septiembre de 2024, `PnP.PowerShell` dejó de traer una app de Azure AD (Entra ID) multi-tenant lista para usar "de fábrica". Ya no alcanza con `-Interactive` a secas — hace falta registrar (una sola vez, por tenant) una app propia de Entra ID para el login interactivo. El cmdlet viejo que circula en tutoriales/foros, `Register-PnPManagementShellAccess`, **ya no existe** en versiones actuales del módulo (por eso tira "no se reconoce como nombre de un cmdlet" incluso con el módulo bien instalado) — fue reemplazado.

**Solución** (requiere permisos de administrador en Entra ID — Administrador global o Administrador de aplicaciones en el tenant; se hace una sola vez para todo STEN):

```powershell
Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "PnP PowerShell STEN" `
  -Tenant stensa.onmicrosoft.com `
  -SharePointDelegatePermissions "AllSites.FullControl"
```

(Reemplazar `stensa.onmicrosoft.com` por el dominio `.onmicrosoft.com` real del tenant de STEN si es distinto — se puede confirmar en el Centro de administración de Microsoft 365, o en Entra ID → Información general del inquilino.)

Este comando abre el navegador para iniciar sesión como admin y da de alta una app nueva en Entra ID de STEN. Al terminar, imprime un **Client Id** (GUID) en la terminal — copiarlo.

A partir de ahí, conectar siempre pasando ese Client Id:

```powershell
Connect-PnPOnline -Url "https://stensa.sharepoint.com/sites/Intranet" -Interactive -ClientId "EL-GUID-QUE-IMPRIMIÓ-EL-COMANDO-ANTERIOR"
```

Ese registro se hace una única vez por tenant — de ahí en más, cualquiera que use PnP PowerShell contra STEN solo necesita el Client Id (no repetir el `Register-PnPEntraIDAppForInteractiveLogin`).

**Importante — por qué en este proyecto se evitó esta vía:** este registro crea una app de Entra ID nueva con un permiso **delegado** `AllSites.FullControl` sobre todo el tenant. Es una concesión de permisos amplia (no acotada al sitio `Intranet`), y con razón se consideró una brecha de seguridad innecesaria para el caso de uso real (desplegar una extensión en un solo sitio). Por eso, para STEN, la sección 12 usa un método que **no requiere este registro ni PnP PowerShell en absoluto** (ver sección 12, paso 4). Esta sección queda como referencia si en el futuro se necesita automatizar el despliegue a muchos sitios a la vez y se decide asumir ese trade-off de forma consciente.

## 23. Llevarlo al sitio oficial `Intranet` (lecciones del despliegue real, octubre 2026)

Hasta aquí todo se había probado con `npm run start`. Al pasar al sitio real aparecieron varias cosas que no estaban en los tutoriales; quedan acá para no repetirlas.

**1. La página de inicio real es `TopicHome.aspx` (título "Inicio"), no `Home.aspx`.** `Home.aspx` es la plantilla vieja del sitio de comunicación (hero "Inspírese con el libro de apariencias…"). El botón "Inicio" del menú ya apunta a `/sites/Intranet/SitePages/TopicHome.aspx`. Se puede comprobar con `_api/web/RootFolder?$select=WelcomePage`.

**2. El catálogo estaba vacío al empezar.** Aunque en la sesión anterior parecía subido, `AppCatalog/Forms/AllItems.aspx` no tenía ningún paquete. Los webparts se veían en la página, pero las extensiones no. Hay que subir el `.sppkg` al catálogo del sitio `Intranet` (arrastrándolo a la zona "Arrastre archivos aquí para cargar"; si se usa el botón "Cargar", el selector de archivos de Windows lo maneja la persona, no Claude).

**3. "Agregado a todos los sitios" = Sí, y aun así no se activaron las extensiones.** Ver la corrección en la sección 12, paso 4. El síntoma de fondo: la lista oculta "Extensiones para todo el espacio empresarial" quedó vacía y `UserCustomActions` también.

**4. Solución que sí funcionó (instantánea): registrar las tres extensiones a mano** con una llamada REST a `_api/web/UserCustomActions` (el equivalente de `Add-PnPCustomAction` de la sección 12, sin PnP ni permisos de Entra ID). Se ejecuta en la consola del navegador (F12) estando en el Intranet; el navegador pide escribir `allow pasting` antes de poder pegar. Datos de cada acción: `Location: "ClientSideExtension.ApplicationCustomizer"`, `ClientSideComponentId` = el `id` del `.manifest.json` de la extensión y `ClientSideComponentProperties: "{}"`. Respuesta esperada: **201** por cada una.

| Extensión | ClientSideComponentId |
|---|---|
| StenHeader | `7e209bf1-25e9-4ed3-9442-9eaf97464423` |
| StenFooter | `746622ec-0f35-4dae-aff1-669cdae4ec2d` |
| StenBuzonSugerencias | `a2d995a7-9117-419e-8eaf-911a9dccfdba` |

Como el registro vive en SharePoint (no en el navegador), lo ve **cualquiera que abra el sitio**, en cualquier equipo. Está a nivel de la web `Intranet`, que no tiene subsitios; si algún día se crea un subsitio, hay que registrarlas también ahí. Para quitarlas: `DELETE` sobre `_api/web/UserCustomActions('<Id>')` o `Remove-PnPCustomAction`.

**5. Quién puede ejecutar qué (limitación de la herramienta de Claude).** Claude puede **leer** el sitio (REST GET, listas, páginas), pero cualquier **escritura** a SharePoint (crear acciones personalizadas, listas, páginas) la bloquea el control automático de la herramienta aunque el usuario lo haya confirmado en el chat. Por eso esas escrituras se hacen con **scripts que Ronald pega en su propia consola** (ver el de la sección 24, `scripts/provision-noticias.js`).

**6. Compilar: solo en Windows.** `npm run build` **no funciona desde la VM Linux** que usa Claude para editar archivos (falla con "Embedded Dart Sass couldn't find the embedded compiler executable… sass-embedded-linux-x64", porque `node_modules` se instaló en Windows). Claude edita el código y sube la versión en `config/package-solution.json` (campos `version` de las líneas 6 y 33); **Ronald corre `npm run build` en su PC** (`C:\mi-webpart`) y sube `sharepoint/solution/mi-webpart.sppkg`. Subir la versión (1.0.0.1, 1.0.0.2…) en cada entrega evita dudas con la caché. Versiones desplegadas: 1.0.0.1 (responsive de Bienvenida + menú), 1.0.0.2 (sección Noticias completa); 1.0.0.3 (carrusel de Avisos urgentes), 1.0.0.4 (sección Áreas), 1.0.0.5 (sección Documentos), 1.0.0.6 (sección Aplicaciones), 1.0.0.7 (sección Soporte TI), 1.0.0.8 (sección Directorio), 1.0.0.9 (Directorio: más personas), 1.0.0.10 (Directorio: oculta cuentas deshabilitadas), 1.0.0.11 (nuevo estilo visual alineado con la web de STEN), 1.0.0.12 (portada a ancho completo), 1.0.0.13 (sitio Customer Service Colombia: portada de área + documentos por carpetas), 1.0.0.14 (Accesos rápidos de esquina a esquina), 1.0.0.15 (Mapa global a ancho completo), 1.0.0.16 (Directorio, mensaje del CEO + video + noticias, y Noticias del Inicio a ancho completo), 1.0.0.17 (menú superior blanco con hover rojo), 1.0.0.18 (Noticias a ancho completo: slider, filtros, mosaico y detalle), 1.0.0.19 (Avisos urgentes movidos al Inicio, a ancho completo), 1.0.0.20 (Áreas a ancho completo con fondo STEN y tarjetas-botón grandes), 1.0.0.21 (Áreas: se quita el rótulo "Intranet STEN" del encabezado), 1.0.0.22 (Documentos a ancho completo con explorador de carpetas tipo OneDrive/SharePoint), 1.0.0.23 (Aplicaciones a ancho completo con fondo blanco suave, filtros por grupo y favoritas), 1.0.0.24 (sitio de área de una sola página: Información de área, menú por secciones y script plantilla; caso Informática).

**7. Probar en móvil sin celular.** El panel del navegador integrado de Claude permite emular 375×812 (`resize_window` preset `mobile`) sobre el sitio real. Cambios de CSS se pueden ensayar primero inyectando un `<style>` desde la consola y, si se ven bien, pasarlos al código. Cambios hechos en esta etapa:
- **Bienvenida:** el título usa `font-size: clamp(24px, 7vw, 38px)` (antes 38px fijo → 4 líneas en móvil) y, bajo 640px, los accesos pasan de una fila a una cuadrícula de 4 columnas (`display: grid`). El botón "Tickets IT" se renombró a **"Incidencias"** (mismo enlace e ícono).
- **Menú rojo (StenHeader):** bajo 900px el logo queda arriba y la lista de opciones debajo, en una fila con desplazamiento horizontal (`overflow-x: auto`) para que no se corte.
