# Pendientes e ideas abiertas

Estado a diciembre de 2026 (paquete 1.0.0.48).

## Por desplegar / verificar

- **Paquete 1.0.0.48** (incluye la 1.0.0.42 a la 1.0.0.47; la .48 agrega la barra «Mis favoritas» del encabezado, sección 54): compilar, subir a los catálogos, **Implementar**, Ctrl+F5. La 1.0.0.46 y 1.0.0.47 ocultan el Organigrama y el buzón de sugerencias (sección 53).
- Detalle de lo que trae 1.0.0.43 (incluye la 1.0.0.42): compilar, subir a los catálogos del Intranet y del tenant, **Implementar**, Ctrl+F5. Con ello:
  - el clic en una noticia abre `Noticia.aspx?n=<Id>` con el contenido real (ver sección 51);
  - el Directorio completo y el Equipo de los sitios de área muestran el **celular**, y el teléfono del trabajo solo si no hay celular (sección 52).
- Volver a pegar `scripts/provision-area-comercial.js` (ya con la corrección de UPN) para agregar al director comercial como miembro del sitio Comercial; comprobar que el resultado termina en LISTO.
- Probar con una persona del equipo que no tenga acceso al Intranet que ve menú, portada y documentos del sitio de área.

## Mejoras propuestas, aún no hechas

- **Favoritas entre dispositivos:** hoy viven en el navegador de cada persona (sección 54). Para que sigan a la persona al celular o a otro computador habría que guardarlas en una lista de SharePoint por usuario.
- **Volver a habilitar el Organigrama y el buzón de sugerencias:** poner `organigrama` y `buzonSugerencias` en `true` en `src/common/funciones.ts` y desplegar (sección 53).
- **Noticias para Marketing:** cambiar la columna `Imagen` a la nativa (miniatura con carga directa de foto), añadir columna `Enlace` y una fecha de publicación (publicación programada).
- Mismo cambio de teléfono/UPN en el buscador del Inicio (fotos con la clave correcta para cuentas con correo distinto del UPN).
- Banderas de país en las tarjetas del Inicio y en el Organigrama; filtro por país en el Directorio completo.
- Icono de STEN (apple-touch-icon) para el acceso directo en móviles.
- Intranet como pestaña nueva en todos los navegadores de la empresa: directivas `NewTabPageLocation` y `HomepageLocation` de Edge/Chrome, desplegadas por Intune o GPO (Informática).
- Indicador de seguridad (HSE) y reconocimientos de RRHH: en pausa, dependen de quién mantenga los datos.
- Aplicaciones: faltan grupos por área (Compras, Calidad…) y logos de Woffu, Kiosco y Citrix.
- Soporte TI: completar teléfono y horario, y ajustar las preguntas de ejemplo.
- Fondo de Áreas generado con IA (hoy es un montaje con una foto real).

## Limpieza manual

- Eliminar el sitio aparte `/sites/Informatica` (si se llegó a crear) y el subsitio vacío `CustomerServiceColombia` (Centro de administración → Sitios activos, o `_layouts/15/deleteweb.aspx`).
- Borrar las noticias y avisos «[Ejemplo]» al publicar los reales.

## Flujo de correo de sugerencias

Funciona con Power Automate (sección 50). Pendiente recomendado: agregar un **copropietario** al flujo para que no se detenga si cambia la persona que lo creó.
