# Menú superior, barra inferior y redes sociales

> Parte de la guía del proyecto STEN Intranet (SPFx). Las secciones conservan su numeración original; para el índice completo ver [README](README.md).

## 11. Usar el webpart de navegación como encabezado del sitio (centrado, ancho completo, enlaces reales)

Partiendo del webpart `stenNav` (barra roja + logo + hover), para convertirlo en un encabezado real de sitio:

**Centrado real (logo a la izquierda, ítems centrados):** usar CSS Grid de 3 columnas en el contenedor (`grid-template-columns: 1fr auto 1fr`), con el logo en la primera columna y la lista de navegación en la columna del medio. La tercera columna queda vacía a propósito — es lo que hace que el centrado sea real independientemente del ancho del logo (con `flex` + `justify-content: center` simple, el logo empuja la lista hacia la derecha y el centrado queda falso).

**Ítems clicables con URL real:** se refactorizó el HTML fijo por un arreglo `navItems` (label + url) al inicio de la clase, y `render()` genera los `<li><a>` recorriendo ese arreglo. Para completar las URLs reales de cada ítem (Noticias, Áreas, Documentos, Aplicaciones, Soporte TI, Directorio): abrir cada página/sitio de destino en el navegador, copiar la URL de la barra de direcciones, y pegarla en el arreglo (preferir la ruta relativa al sitio, ej. `/sites/Intranet/SitePages/Noticias.aspx`, para que no dependa del dominio completo).

**Ancho completo (ocupar todo el ancho de arriba de la página):** el CSS del webpart con `width: 100%` no alcanza por sí solo — SharePoint mete el webpart dentro de una sección de página con márgenes propios. Hay que, al editar la página: (1) borrar cualquier otra sección/webpart existente en esa página para que quede solo esta barra, (2) agregar una sección nueva de layout **"Ancho completo" / "Full width column"** (el ícono de layout al pasar el mouse entre secciones), y (3) poner el webpart `stenNav` como único contenido de esa sección, arriba del todo. Las secciones de ancho completo en SharePoint no tienen padding lateral, así que la barra llega borde a borde.

**Usarlo como encabezado en todo el sitio (no solo una página):** agregar el webpart manualmente arriba de cada página (Inicio, Noticias, Áreas, etc.) funciona, pero hay que repetirlo página por página y mantenerlo sincronizado a mano. La forma correcta para que aparezca automáticamente en todas las páginas del sitio sin repetir el paso es convertir este componente en una **SPFx Application Customizer** (extensión, no webpart) con un placeholder `Top`, desplegada una sola vez a nivel de sitio — se inyecta sola en la parte superior de cualquier página. Es un tipo de componente distinto al elegir la plantilla en `yo @microsoft/sharepoint` (`Extension` → `Application Customizer` en vez de `WebPart`).

## 12. Migrar el encabezado de WebPart a Application Customizer

Este es el paso que reemplaza al webpart `stenNav` para que el encabezado aparezca solo, en todas las páginas, sin agregarlo a mano y sin necesitar una sección de ancho completo (el placeholder `Top` de una extensión ya ocupa todo el ancho de la página por diseño — por eso al intentar meter el webpart de siempre en una sección de ancho completo daba problemas de encaje: son dos mecanismos distintos, no hace falta combinarlos).

**1. Generar el componente dentro del mismo proyecto** (no hace falta crear un proyecto nuevo; Yeoman detecta la solución existente):

```bash
cd mi-webpart
yo @microsoft/sharepoint
```

- **Which type of client-side component to create?** → `Extension`
- **Which type of client-side extension to create?** → `Application Customizer`
- **What is your Application Customizer name?** → p. ej. `StenHeader`

Esto crea `src/extensions/stenHeader/StenHeaderApplicationCustomizer.ts` y su `.manifest.json` (con un `id` GUID autogenerado — hay que copiarlo para el paso de despliegue). También agrega automáticamente una entrada `customActions` en `config/serve.json` para esta extensión (ver sección 13, para probarla en el workbench).

**2. Código del customizer** (diseño validado: grid de 3 columnas para centrado real, hover en Gris Sten, logo bundleado, `navItems` con URLs reales, y oculta el encabezado nativo de SharePoint):

```typescript
import { override } from '@microsoft/decorators';
import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName
} from '@microsoft/sp-application-base';
import logoSten from './assets/logo-sten-blanco.png';

export interface IStenHeaderApplicationCustomizerProperties {}

export default class StenHeaderApplicationCustomizer
  extends BaseApplicationCustomizer<IStenHeaderApplicationCustomizerProperties> {

  private topPlaceholder: PlaceholderContent | undefined;

  // 👉 Reemplazar cada "#" por la URL real de cada página.
  private navItems = [
    { label: 'Inicio',       url: '/sites/Intranet/SitePages/TopicHome.aspx' },
    { label: 'Noticias',     url: '/sites/Intranet/SitePages/Noticias.aspx' },
    { label: 'Áreas',        url: '#' },
    { label: 'Documentos',   url: '#' },
    { label: 'Aplicaciones', url: '#' },
    { label: 'Soporte TI',   url: '#' },
    { label: 'Directorio',   url: '#' },
  ];

  @override
  public onInit(): Promise<void> {
    this.context.placeholderProvider.changedEvent.add(this, this._renderPlaceHolder);
    this._renderPlaceHolder();
    this._hideNativeHeader();
    return Promise.resolve();
  }

  private _hideNativeHeader(): void {
    const styleId = 'sten-hide-native-header';
    if (document.getElementById(styleId)) {
      return; // ya insertado antes (por ejemplo al navegar sin recargar la página)
    }
    const style = document.createElement('style');
    style.id = styleId;
    style.innerHTML = `.ms-compositeHeader { display: none !important; }`;
    document.head.appendChild(style);
  }

  private _renderPlaceHolder(): void {
    if (!this.topPlaceholder) {
      this.topPlaceholder = this.context.placeholderProvider.tryCreateContent(
        PlaceholderName.Top,
        { onDispose: () => { /* no-op */ } }
      );
    }

    if (!this.topPlaceholder || !this.topPlaceholder.domElement) {
      return;
    }

    const itemsHtml = this.navItems
      .map(item => `<li class="stenNav-item"><a href="${item.url}">${item.label}</a></li>`)
      .join('');

    this.topPlaceholder.domElement.innerHTML = `
      <style>
        .stenNav {
          display: grid;
          grid-template-columns: 1fr auto 1fr;
          align-items: center;
          width: 100%;
          background: #D70D17;
          font-family: 'Arimo', Arial, sans-serif;
          box-sizing: border-box;
        }
        .stenNav-logo { grid-column: 1; display: flex; align-items: center; padding-left: 16px; }
        .stenNav-logo img { height: 32px; display: block; }
        .stenNav-list { grid-column: 2; display: flex; list-style: none; margin: 0; padding: 0; }
        .stenNav-item a {
          display: block; padding: 18px 20px; color: #ffffff; text-decoration: none;
          font-size: 14px; white-space: nowrap;
          transition: background-color 0.2s ease, box-shadow 0.2s ease;
        }
        .stenNav-item a:hover { background-color: #282323; box-shadow: inset 0 -3px 0 #ffffff; }
      </style>
      <nav class="stenNav">
        <div class="stenNav-logo"><img src="${logoSten}" alt="STEN" /></div>
        <ul class="stenNav-list">${itemsHtml}</ul>
      </nav>
    `;
  }
}
```

Guardar `logo-sten-blanco.png` en `src/extensions/stenHeader/assets/` (crear la carpeta). El webpart `HelloWorld` original puede quedarse o borrarse — ya no hace falta para el encabezado.

**Sobre `_hideNativeHeader()`:** oculta el encabezado nativo de SharePoint del sitio de comunicación (logo + título + "Navegación Editar") apuntando a la clase `.ms-compositeHeader`, que es el contenedor de toda esa caja. No existe un ajuste nativo (sin código) para eliminarla del todo — el panel "Cambiar la apariencia → Encabezado" solo la reduce a un modo mínimo, no la saca — así que este selector CSS es el método estándar usado en la comunidad SPFx para lograrlo. Importante: Microsoft no lo documenta como API soportada (podría cambiar el nombre de la clase en una futura actualización de la interfaz), así que conviene revisar visualmente después de cada actualización grande de SharePoint que note Microsoft. La franja de suite de Microsoft 365 (arriba de todo, con la búsqueda) es un elemento aparte y no se ve afectada por esto.

**3. Empaquetar:** igual que siempre, `npm run build` genera el `.sppkg` (ahora incluye el Application Customizer).

**4. Desplegar en el sitio `Intranet` — sin PowerShell y sin ampliar permisos de Entra ID (método validado para STEN):**

Antes de subir nada, revisar `config/package-solution.json` — tiene una propiedad `skipFeatureDeployment` que cambia por completo cómo hay que activar la extensión:

- **`skipFeatureDeployment: false`** (algunos proyectos lo traen así por defecto): al agregar la app a un sitio con "Contenido del sitio → Nuevo → Aplicación", SharePoint activa sola la "Feature" asociada y la extensión ya queda funcionando ahí. Simple, pero solo sirve si de verdad se quiere activar sitio por sitio a mano.
- **`skipFeatureDeployment: true`** (el caso real de este proyecto): la solución queda **invisible en "Agregar una aplicación" a nivel de sitio** — agregarla ahí no hace nada, ni error ni activación ("se agrega pero no cambia nada" fue exactamente este síntoma). Con este flag, la única forma de activarla es por el **catálogo de aplicaciones** con la casilla de "disponible automáticamente", o por PnP/CSOM.

Para STEN, con `skipFeatureDeployment: true` y sin querer usar PnP PowerShell (que hubiera requerido registrar una app de Entra ID con permiso delegado `AllSites.FullControl` sobre todo el tenant — ver sección 10.F), el método que sí funciona y queda acotado a un solo sitio es este:

1. Ir al **catálogo de aplicaciones propio del sitio `Intranet`** (no al catálogo del tenant — el de `Intranet` ya está habilitado ahí desde `Add-SPOSiteCollectionAppCatalog`, sección 8).
2. Subir el `.sppkg` a ese catálogo.
3. **Corrección (comprobado en el sitio real, octubre 2026):** al subir el archivo (arrastrándolo o con "Cargar") SharePoint **no** muestra siempre la pregunta de "disponible para todos los sitios"; la solución queda "Habilitada" e "Implementada" pero con **"Agregado a todos los sitios" = No**, y en ese estado las extensiones (encabezado, pie, buzón) **no se activan**. Para activarlas: en la lista del catálogo marcar la casilla de la fila del paquete → pestaña **ARCHIVOS** de la cinta → botón **Implementar** → en el cuadro que se abre, tildar **"Hacer que esta solución esté disponible en todos los sitios de la organización"** y pulsar **Implementar**. Confirmar que la columna **"Agregado a todos los sitios"** (columna oculta en la vista por defecto; se ve en la vista completa) pase a **Sí**.
4. Como este catálogo es un **catálogo de colección de sitios** (no el del tenant), "todos los sitios" en este contexto significa "todos los sitios dentro de esta colección de sitios" — es decir, en la práctica, solo `Intranet` y sus subsitios, no el resto de STEN. Esto es lo que hace que el método quede acotado a un solo sitio sin necesitar ningún permiso adicional.
5. Esperar unos minutos (puede tardar hasta ~20 minutos en propagarse) y recargar cualquier página del sitio `Intranet` — el encabezado debería aparecer solo, sin agregar la app manualmente en "Contenido del sitio".

   **Ojo — en STEN esto NO se propagó solo, ni tras muchas horas:** aunque "Agregado a todos los sitios" quedó en Sí, la lista oculta "Extensiones para todo el espacio empresarial" del sitio (equivalente a `TenantWideExtensions`) siguió con 0 elementos y `_api/web/UserCustomActions` / `_api/site/UserCustomActions` seguían vacíos. La solución que sí funcionó al instante está en la **sección 23** (registrar las tres extensiones a mano con una llamada REST).

**Importante — no confundir con el catálogo del tenant:** si en cambio se sube el `.sppkg` al catálogo de aplicaciones del **tenant** y se tilda esa misma casilla ahí, sí queda disponible automáticamente para **todos los sitios de STEN**, no solo la intranet. Por eso el paso 1 insiste en usar el catálogo del sitio `Intranet`, no el del tenant.

**Alternativa con PnP PowerShell** (deliberadamente descartada para este proyecto por el permiso amplio que requiere — ver sección 10.F —, pero queda documentada por si en el futuro se necesita automatizar el despliegue a muchos sitios a la vez de forma consciente). Requiere PowerShell 7 (`pwsh`, no la consola azul clásica de Windows) y, la primera vez que se usa contra el tenant de STEN, un registro de app en Entra ID:

```powershell
Install-Module PnP.PowerShell -Scope CurrentUser -Force

# Solo la primera vez en el tenant STEN (ver sección 10.F):
# Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "PnP PowerShell STEN" -Tenant stensa.onmicrosoft.com -SharePointDelegatePermissions "AllSites.FullControl"

Connect-PnPOnline -Url "https://stensa.sharepoint.com/sites/Intranet" -Interactive -ClientId "EL-GUID-DEL-REGISTRO-DE-APP"

Add-PnPCustomAction -Name "StenHeader" -Title "STEN Header" `
  -Location "ClientSideExtension.ApplicationCustomizer" `
  -ClientSideComponentId "PEGAR-AQUI-EL-GUID-DEL-MANIFEST" `
  -ClientSideComponentProperties "{}"
```

Para verificar que quedó activa: `Get-PnPCustomAction`. Para quitarla: `Remove-PnPCustomAction -Identity <Id>`.

Nota aparte: la barra de suite de Microsoft 365 (la franja azul/blanca con el logo de Microsoft) sigue apareciendo por encima de este encabezado; ocultarla del todo es una personalización distinta (no solicitada todavía).

## 13. Probar la Application Customizer en el workbench (antes de empaquetar/desplegar)

Sí se puede — y a diferencia del webpart, **no hay que agregarla a mano** desde la caja de herramientas del workbench (los customizers no aparecen ahí, porque no son un bloque que un editor arrastre a una página).

Cuando el paso 1 de la sección 12 generó el customizer, Yeoman modificó `config/serve.json` y le agregó una entrada `customActions` con el `id` del manifest, algo así:

```json
{
  "$schema": "https://developer.microsoft.com/json-schemas/core-build/serve.schema.json",
  "port": 4321,
  "https": true,
  "initialPage": "https://TU-TENANT.sharepoint.com/_layouts/15/workbench.aspx",
  "customActions": {
    "TU-GUID-AQUI": {
      "location": "ClientSideExtension.ApplicationCustomizer",
      "properties": {
        "testMessage": "Test message"
      }
    }
  }
}
```

Esa entrada es lo que le dice al workbench "cargá esta extensión automáticamente en el placeholder Top", sin que nadie la agregue manualmente. Con eso ya configurado:

```bash
npm run start
```

Al abrirse el workbench del tenant (la misma página que ya usás para el webpart), el encabezado rojo con el logo y el nav va a aparecer solo, arriba de la página, apenas cargue — igual que se va a ver una vez desplegado en el sitio real. Si no aparece, ver sección 10.E de solución de problemas.

Ojo con una diferencia frente al sitio real: el workbench no tiene el resto del contenido de una página normal (nav lateral, título, etc.), así que sirve perfecto para validar el diseño y el hover del encabezado, pero no para ver cómo conviven visualmente el encabezado con el resto del contenido del sitio — eso último solo se termina de confirmar una vez desplegado en `Intranet` (sección 12, paso 4).

## 15. Barra de pie de página (StenFooter), Application Customizer con las zonas horarias

Mismo patrón que el encabezado (sección 12), pero con el placeholder `Bottom` en vez de `Top`: una franja fija, angosta, pegada abajo de la pantalla en todo el sitio, con la hora de cada oficina de STEN. Se generó como una segunda extensión independiente (no reemplaza al webpart `ZonasHorariasWebPart`, que sigue disponible para usarlo dentro del contenido de una página si se quiere).

**1. Generar el componente:**

```bash
yo @microsoft/sharepoint
```

- **Which type of client-side component to create?** → `Extension`
- **Which type of client-side extension to create?** → `Application Customizer`
- **What is your Application Customizer name?** → `StenFooter`

Esto crea `src/extensions/stenFooter/StenFooterApplicationCustomizer.ts` y agrega su propia entrada en `config/serve.json` (bajo una configuración `"stenFooter"` separada). Para probar encabezado y pie de página juntos en el workbench con un solo `npm run start`, hay que copiar también la entrada de `customActions` del pie de página dentro de la configuración `"default"` de `serve.json` (así el workbench carga las dos extensiones a la vez, no solo una).

**2. Diseño:** fondo Gris Sten (`#282323`, no rojo, para no competir visualmente con el encabezado), con cada país en formato "STEN País hh:mm" separados por un punto, en una sola fila que se desliza horizontalmente (`overflow-x: auto`) en pantallas angostas en vez de amontonarse o crecer en alto. Las horas se recalculan solas cada 30 segundos con `Intl.DateTimeFormat` (mismo mecanismo que `ZonasHorariasWebPart`, sección de webparts de Inicio). Como la barra queda con `position: fixed` (siempre visible, no se va con el scroll), el customizer también inyecta un `padding-bottom` global al `body` de la página (mismo truco que `_hideNativeHeader()` en la sección 12, pero para reservar espacio en vez de ocultar algo) para que la barra no tape el final del contenido de ninguna página.

**3. Despliegue:** como comparte el mismo `.sppkg` que el encabezado (es la misma solución, un solo paquete), no hace falta ningún paso adicional de despliegue — el mismo procedimiento de la sección 12, paso 4 (catálogo de aplicaciones del sitio `Intranet` + casilla de disponible automáticamente) activa las dos extensiones juntas la próxima vez que se suba una versión nueva del `.sppkg`.

## 35. Menú superior blanco con hover rojo, como la web de STEN (octubre 2026)

**Pedido:** que la barra de arriba sea **blanca** (como la de `stenformwork.com`) y que **reluzca en rojo** al pasar el cursor por los botones. Paquete **1.0.0.17**; solo cambia `StenHeaderApplicationCustomizer.ts` (sección 12) y se agrega el logo rojo.

**Qué cambió:**
- Fondo blanco con una línea inferior fina gris (`#ececee`); texto `#313131` de 16 px; más alto (padding 24 px) y logo de 34 px a la izquierda, ahora **clicable** (lleva a Inicio).
- **Hover / foco de teclado:** el texto pasa a rojo `#D70D17`, aparece un fondo rojo muy suave (`rgba(215,13,23,.07)`), un leve resplandor (`text-shadow`) y una **línea roja de 2 px que crece desde el centro** bajo la palabra.
- **Opción activa:** la página donde está la persona queda en rojo con la línea fija (como "Home" en la web). Se calcula comparando la ruta actual con la de cada opción (en el Intranet y en los sitios de área); el menú se vuelve a pintar con `context.application.navigatedEvent` al navegar sin recargar.
- Móvil (≤900 px): logo arriba y opciones en una fila con desplazamiento; mismos colores y efecto.
- **Logo rojo:** `src/extensions/stenHeader/assets/logo-sten-rojo.png`, generado del logo blanco existente (misma transparencia, relleno `#D70D17`). El logo blanco sigue en la carpeta por si se quisiera una barra roja de nuevo.
- Se respeta "reducir movimiento" (sin transiciones). Para cambiar la intensidad del efecto: el fondo (`rgba(215,13,23,.07)`), el resplandor (`text-shadow`) y la línea (`::after`) están en el bloque `<style>` del customizer.

**Despliegue:** como las otras extensiones, basta con compilar y subir el paquete 1.0.0.17 y pulsar **Implementar** (las acciones personalizadas ya están registradas, sección 23). Ctrl+F5 en el Intranet.

## 46. Barra inferior más grande + redes sociales (noviembre 2026)

**Pedido:** dejar las **redes sociales de STEN** (LinkedIn, Instagram, TikTok, Facebook…) siempre presentes, con una lista que se pueda ampliar a mano; para ello, agrandar la barra inferior (la de los relojes por país) para que no pase desapercibida. Paquete **1.0.0.33**.

**Decisiones:** las redes van en la **barra inferior** (`StenFooterApplicationCustomizer`, visible en todas las páginas del Intranet y de los sitios de área) y salen de una **lista de SharePoint `RedesSociales`** (agregar una red = agregar una fila, sin recompilar).

**Barra inferior (cambios):**
- Alto de 40 → **60 px**, línea roja de 2 px arriba y sombra; texto de 12 → **15 px** (país y hora en negrita). `body` reserva 60 px abajo.
- **Los relojes ya no se cortan:** si no caben los 9 países (pantallas de menos de ~2300 px), se **desplazan solos** de forma continua y se detienen al pasar el mouse; si caben, quedan fijos. Con «reducir movimiento» activado vuelve a ser una barra con desplazamiento manual. (Para esto el contenido se repite dos veces; las horas se actualizan en ambas copias.)
- **Redes a la derecha**, separadas por una línea: texto «Síguenos» y botones circulares de **38 px** (34 px en celular) con el ícono en blanco; al pasar el mouse se vuelven rojos, suben 3 px y tienen resplandor. Se abren en otra pestaña (`noopener`). En celular se oculta el texto «Síguenos».

**Lista `RedesSociales`** (sitio `/sites/Intranet`; el pie la lee desde ahí aunque esté en otro sitio de área, con `spHttpClient`): columnas `Title` (nombre), `Enlace` (dirección), `Icono` (Automático, LinkedIn, Instagram, TikTok, Facebook, YouTube, X, Otra), `Logo` (imagen propia, opcional; si es un vínculo para compartir se corrige con `download=1`, sección «Logo que sale roto») y `Orden`.
- **Automático** reconoce la red por el nombre o por la dirección (linkedin, instagram, tiktok, facebook/fb.com, youtube/youtu.be, twitter/x.com). Una red desconocida muestra la **inicial** en el círculo, o su `Logo` si se pone.
- **Sin `Enlace` no hay botón** (así se «apaga» una red sin borrarla). Solo se aceptan enlaces `http(s)` (a `linkedin.com/…` sin protocolo se le agrega `https://`). Máximo 12 redes.
- **Caché:** el pie pinta al instante lo de la visita anterior (`localStorage`, clave `sten-redes-sociales`) y se actualiza si la lista cambió.
- Los íconos son dibujos SVG dentro del código (LinkedIn, Facebook, TikTok, X, Instagram y YouTube), así que no dependen de internet ni de imágenes.

**`scripts/provision-redes-sociales.js`** (se pega en la consola del Inicio; repetible): crea la lista y sus columnas y carga **LinkedIn** (`linkedin.com/company/stenformwork/`), **Instagram** (`instagram.com/sten_formwork/`) y **YouTube** (canal `UCvu3mrf…`) con los enlaces que aparecen en stenformwork.com, y **TikTok** y **Facebook sin enlace** (no se encontraron en la web; quedan apagadas hasta pegar su enlace en la lista).

**Despliegue:** `npm run build` → subir `mi-webpart.sppkg` 1.0.0.33 (catálogo del Intranet y del tenant) → **Implementar** → pegar el script en la consola del Inicio → Ctrl+F5. Sin la lista creada el pie funciona igual, solo sin los botones de redes. Copia anterior del pie: `StenFooter.v1032.bak.ts` (fuera del proyecto).
