# Portal de Itinerarios Colombia

Sitio **aparte** de SharePoint (`/sites/PortalItinerariosColombia`), de una sola página y **sin menús**, con el diseño de la intranet de STEN, que muestra un formulario de Microsoft Forms. Estas notas son independientes de la guía principal de la intranet (`docs/`).

## Dónde está cada cosa

| Qué | Dónde |
| --- | --- |
| Webpart de la página | `src/webparts/portalItinerarios/` (SPFx exige que viva en `src/webparts`; viaja en el mismo paquete `mi-webpart.sppkg`) |
| Script que crea el sitio y la página | `scripts/portal-itinerarios/provision-portal-itinerarios.js` |
| Estas notas | `scripts/portal-itinerarios/README.md` |

## Qué muestra la página

- Portada a ancho completo con el logo de STEN, el título, un subtítulo y un botón que baja al formulario. **No hay menú, ni barra inferior, ni buzón de sugerencias**: el webpart además oculta el encabezado nativo de SharePoint (nombre del sitio y navegación).
- Tarjeta «Antes de empezar» con puntos editables (si se deja vacía, el formulario ocupa todo el ancho).
- Tarjeta con el formulario de Forms incrustado y el botón «¿No se ve bien? Ábrelo en una pestaña nueva».
- Todo se edita en el panel del webpart (Editar → lápiz): textos, foto de fondo, alto del formulario y enlace.

## Puesta en marcha

1. **Compilar:** `npm run build` (versión 1.0.0.44 o superior del paquete).
2. **Hacer el paquete disponible para el sitio nuevo**, porque es un sitio aparte:
   - *Opción A (la más simple):* subir `mi-webpart.sppkg` al catálogo del tenant (`https://stensa.sharepoint.com/sites/appcatalog`), marcar «Hacer que esta solución esté disponible para todos los sitios de la organización» e **Implementar**.
   - *Opción B (solo este sitio):* un administrador de SharePoint ejecuta `Add-SPOSiteCollectionAppCatalog -Site "https://stensa.sharepoint.com/sites/PortalItinerariosColombia"` (después de crear el sitio) y sube el `.sppkg` al catálogo de ese sitio.
3. **Crear el sitio:** pegar `provision-portal-itinerarios.js` en la consola (F12) estando en el Inicio de la intranet. Termina en `LISTO` y avisa con un ⚠ si el webpart aún no está disponible en el sitio. Antes de pegarlo se puede rellenar `miembros` y `urlFormulario` al inicio del archivo.
4. **Poner el formulario:** en Microsoft Forms abre el formulario → **Compartir** → «Copiar vínculo» (o la pestaña «Insertar», que da un código `<iframe>`). En el sitio: Editar → lápiz del webpart → pegar en «Enlace del formulario de Forms» → Publicar. El webpart acepta el enlace o el código completo y agrega `embed=true` solo.

## Forms: lo que se hace allí, no en SharePoint

El interior del formulario lo dibuja Microsoft Forms dentro de un marco; la página no puede cambiar sus colores. Para que quede acorde a la intranet, en Forms usa **Tema** (pincel, arriba a la derecha): un color de acento rojo (`#D70D17` en «Color personalizado») y, si quieres, una imagen de fondo de STEN.

Quién puede responder lo decide **Forms** (Compartir → «Quién puede responder»): con «Solo las personas de mi organización» basta con tener cuenta de STEN. Que el sitio sea privado limita quién ve la página, no quién puede abrir el formulario si alguien tiene el enlace. Las respuestas las ve el propietario del formulario (Forms → Respuestas); conviene crearlo con una cuenta de grupo o agregar copropietarios.

## Límites y ajustes

- **Alto del formulario:** Forms no avisa a la página de cuánto mide su contenido, así que el alto es fijo (por defecto 1100 px, ajustable en el panel). Si el formulario es largo, súbelo; si es corto, bájalo. Dentro del marco, el formulario se desplaza solo.
- **Solo se aceptan enlaces** de `forms.office.com`, `forms.microsoft.com` y `forms.cloud.microsoft`.
- **Si el formulario no carga en el marco** (por ejemplo, bloqueado por la política de la organización), el botón «Ábrelo en una pestaña nueva» siempre funciona.
- El script no registra ninguna acción personalizada: el sitio queda sin `StenHeader`, `StenFooter` ni `StenBuzonSugerencias`.
- No se toca nada del Intranet: el sitio y el webpart son nuevos.

## Versiones

- 1.0.0.44: primera versión del portal (webpart `PortalItinerariosWebPart`, GUID `fafeafd6-ec73-42b6-83b2-020a2ac4b822`).

## Celular (versión 1.0.0.45)

En pantallas de hasta 700 px de ancho el formulario **no se incrusta**: los navegadores del celular bloquean las cookies de terceros y Forms no puede iniciar sesión dentro de un marco. En su lugar se muestra una tarjeta con el botón «Abrir el formulario» (y el botón de la portada también lo abre), que abre Forms en una pestaña nueva. En escritorio sigue el formulario incrustado. Si el usuario gira el celular o cambia el tamaño de la ventana, la página se vuelve a pintar sola.
