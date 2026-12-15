# Seguridad

Este repositorio contiene el código de la Intranet de STEN Formwork Systems. Es **privado y de uso interno**: incluye direcciones del tenant de SharePoint (`stensa.sharepoint.com`) y la configuración operativa de algunos sitios de área.

## Cómo reportar un problema de seguridad

**No abras un issue público** para una vulnerabilidad.

1. Escribe al equipo de Informática de STEN (`incidencias.informatica@sten.es`) con el asunto «Seguridad – Intranet».
2. Si el repositorio tiene activado el reporte privado de GitHub (*Security → Report a vulnerability*), puedes usarlo en su lugar.

Incluye qué encontraste, dónde (archivo, página o lista) y cómo reproducirlo. Se acusa recibo en un máximo de 3 días hábiles.

## Versiones con soporte

Solo la versión del paquete que está implementada en el catálogo de aplicaciones (ver `version` en [`config/package-solution.json`](config/package-solution.json)). Las versiones anteriores no reciben correcciones: se corrige y se sube una versión nueva.

## Reglas del repositorio

| Regla | Por qué |
| --- | --- |
| **Nunca subir secretos**: contraseñas, claves de acceso, `client secret`, certificados (`.pfx`, `.pem`, `.key`) ni archivos `.env`. | Quedan en el historial de git para siempre aunque se borren después. El `.gitignore` ya los excluye. |
| `config/deploy-azure-storage.json` se queda con sus marcadores `<!-- ACCESS KEY -->`. | Si algún día se usa Azure Storage, la clave real va en una copia local (`deploy-azure-storage.local.json`, ignorada) o en un *secret* de GitHub. |
| **Datos personales de empleados**: no se escriben en `docs/`. En los scripts solo va la configuración operativa imprescindible (p. ej. el correo del responsable raíz de un equipo). | Protección de datos. En la documentación se usan marcadores como `<correo-del-responsable-TI>`. |
| No subir compilados (`dist/`, `lib/`, `temp/`, `sharepoint/solution/*.sppkg`). | Se generan con `npm run build`; el paquete oficial se descarga de los *artifacts* de GitHub Actions. |
| Todo texto que venga de una lista de SharePoint se escapa antes de pintarlo; enlaces e imágenes solo `http(s)` o rutas `/…`. | Evita inyección de HTML/JavaScript desde el contenido que editan los usuarios. |
| Nada de `localStorage` para datos compartidos: solo preferencias del usuario, siempre dentro de `try/catch`. | Lo que vive en el navegador lo puede leer cualquier script de la página. |

## Scripts de aprovisionamiento (`scripts/`)

Los scripts se pegan en la consola del navegador (F12) **y se ejecutan con los permisos de quien los pega** (normalmente propietario del sitio). Por eso:

- **Lee el script antes de pegarlo.** Revisa sobre todo el bloque de datos del principio (sitio, correos, miembros).
- Solo se pegan scripts que vienen de este repositorio (rama `main`), nunca copias recibidas por correo o chat.
- Los cambios a un script pasan por *pull request* y los revisa otra persona.
- Los scripts son repetibles y terminan con «LISTO». Si no lo dicen, algo falló: no vuelvas a pegarlo a ciegas; revisa el mensaje de error.

## Permisos del paquete

La solución pide a Microsoft Graph el permiso **`User.Read.All`** (fotos, teléfonos y organigrama). Lo aprueba un administrador de Entra ID en *Centro de administración de SharePoint → Acceso a la API*. Cualquier permiso nuevo en `config/package-solution.json` debe justificarse en el *pull request* y aprobarlo Informática.

## Si se sube un secreto por error

1. **Revoca o cambia el secreto de inmediato** (es lo único que realmente protege).
2. Avisa a Informática.
3. Después se limpia el historial (`git filter-repo`) y se fuerza el *push*; borrar el archivo en un commit nuevo **no basta**.
