/*
 * Aprovisionamiento de AVISOS URGENTES (carrusel con imágenes) del Intranet de STEN.
 *
 * CÓMO USARLO
 *   1. Primero: compilar (npm run build) y subir el .sppkg 1.0.0.3 al catálogo de aplicaciones.
 *   2. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/Noticias.aspx
 *   3. F12 -> pestaña "Consola" -> escribir  allow pasting  + Enter (solo la primera vez).
 *   4. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO".
 *
 * QUÉ HACE (es seguro volver a ejecutarlo: lo que ya existe no se duplica)
 *   - Agrega a la lista AvisosUrgentes las columnas Detalle, Imagen y Enlace (si faltan).
 *   - Sube 5 ilustraciones de ejemplo (SVG con los colores de STEN) a Activos del sitio / avisos.
 *   - Crea 5 avisos de ejemplo "[Ejemplo]" solo si la lista está vacía.
 *   Para quitarlos después: borra los elementos "[Ejemplo]" de la lista AvisosUrgentes.
 */
(async () => {
  const SITE = 'https://stensa.sharepoint.com/sites/Intranet';
  const SITE_REL = '/sites/Intranet';
  const LISTA = 'AvisosUrgentes';
  const CREAR_EJEMPLOS = true;   // pon false si no quieres los avisos "[Ejemplo]"

  const log = (...a) => console.log('%c[Avisos]', 'color:#D70D17;font-weight:bold', ...a);
  const NM = { 'Accept': 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata' };
  const VB = { 'Accept': 'application/json;odata=verbose',    'Content-Type': 'application/json;odata=verbose' };

  const dig = await (await fetch(`${SITE}/_api/contextinfo`, { method: 'POST', headers: { 'Accept': 'application/json;odata=nometadata' } })).json();
  const digest = dig.FormDigestValue;

  async function get(path) {
    const r = await fetch(`${SITE}/_api/${path}`, { headers: { 'Accept': 'application/json;odata=nometadata' } });
    if (!r.ok) { throw new Error(`GET ${path} -> ${r.status}`); }
    return r.json();
  }
  async function post(path, body, headers, raw) {
    const r = await fetch(`${SITE}/_api/${path}`, {
      method: 'POST',
      headers: Object.assign({}, headers || NM, { 'X-RequestDigest': digest }),
      body: body === undefined ? undefined : (raw ? body : JSON.stringify(body))
    });
    const t = await r.text();
    if (!r.ok) { throw new Error(`POST ${path} -> ${r.status} ${t.slice(0, 300)}`); }
    try { return JSON.parse(t); } catch (e) { return {}; }
  }

  // ---------- 0. La lista debe existir ----------
  const rl = await fetch(`${SITE}/_api/web/lists/getbytitle('${LISTA}')?$select=Id,ItemCount`, { headers: NM });
  if (!rl.ok) { throw new Error(`No existe la lista ${LISTA}. Ejecuta primero provision-noticias.js`); }
  const info = await rl.json();

  // ---------- 1. Columnas nuevas ----------
  const campos = (await get(`web/lists/getbytitle('${LISTA}')/fields?$select=InternalName&$filter=Hidden eq false`)).value.map(f => f.InternalName);
  async function crearCampo(xml) {
    await post(`web/lists/getbytitle('${LISTA}')/fields/createfieldasxml`,
      { parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, SchemaXml: xml, Options: 24 } }, VB);
  }
  if (campos.indexOf('Detalle') < 0) {
    await crearCampo('<Field Type="Note" DisplayName="Detalle" Name="Detalle" StaticName="Detalle" NumLines="4" RichText="FALSE" />');
    log('Columna Detalle creada.');
  }
  if (campos.indexOf('Imagen') < 0) {
    await crearCampo('<Field Type="URL" DisplayName="Imagen" Name="Imagen" StaticName="Imagen" Format="Image" />');
    log('Columna Imagen creada.');
  }
  if (campos.indexOf('Enlace') < 0) {
    await crearCampo('<Field Type="URL" DisplayName="Enlace" Name="Enlace" StaticName="Enlace" Format="Hyperlink" />');
    log('Columna Enlace creada.');
  }

  // ---------- 2. Ilustraciones de ejemplo (SVG) ----------
  const iconos = {
    // rayo (corte de energía)
    energia: '<path d="M440 120 L330 270 H400 L370 380 L490 220 H415 Z" fill="#fff"/>',
    // persona corriendo hacia salida (simulacro) -> flecha + puerta
    simulacro: '<rect x="470" y="130" width="110" height="190" rx="8" fill="none" stroke="#fff" stroke-width="14"/><circle cx="525" cy="225" r="9" fill="#fff"/><path d="M220 225 H410 M365 180 L410 225 L365 270" fill="none" stroke="#fff" stroke-width="18" stroke-linecap="round" stroke-linejoin="round"/>',
    // servidor
    servidor: '<rect x="290" y="120" width="220" height="60" rx="10" fill="#fff"/><rect x="290" y="200" width="220" height="60" rx="10" fill="#fff"/><rect x="290" y="280" width="220" height="60" rx="10" fill="#fff"/><circle cx="330" cy="150" r="9" fill="#F5A623"/><circle cx="330" cy="230" r="9" fill="#F5A623"/><circle cx="330" cy="310" r="9" fill="#F5A623"/>',
    // calendario (festivo)
    festivo: '<rect x="280" y="140" width="240" height="210" rx="16" fill="#fff"/><rect x="280" y="140" width="240" height="56" rx="16" fill="#D70D17"/><rect x="320" y="110" width="16" height="50" rx="8" fill="#fff"/><rect x="464" y="110" width="16" height="50" rx="8" fill="#fff"/><path d="M350 270 L385 305 L455 235" fill="none" stroke="#282323" stroke-width="20" stroke-linecap="round" stroke-linejoin="round"/>',
    // globo de conversación (encuesta)
    encuesta: '<path d="M270 130 H530 a20 20 0 0 1 20 20 V280 a20 20 0 0 1 -20 20 H410 L330 350 V300 H270 a20 20 0 0 1 -20 -20 V150 a20 20 0 0 1 20 -20 Z" fill="#fff"/><rect x="300" y="170" width="200" height="16" rx="8" fill="#282323"/><rect x="300" y="210" width="160" height="16" rx="8" fill="#282323"/><rect x="300" y="250" width="110" height="16" rx="8" fill="#282323"/>'
  };
  const fondos = {
    energia:   ['#D70D17', '#7d0a10'],
    simulacro: ['#D70D17', '#282323'],
    servidor:  ['#F5A623', '#c26f00'],
    festivo:   ['#282323', '#4b4343'],
    encuesta:  ['#3c3737', '#282323']
  };
  function svg(clave) {
    const f = fondos[clave];
    return '<?xml version="1.0" encoding="UTF-8"?>' +
      '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 800 450" width="800" height="450">' +
      `<defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="${f[0]}"/><stop offset="1" stop-color="${f[1]}"/></linearGradient></defs>` +
      '<rect width="800" height="450" fill="url(#g)"/>' +
      '<circle cx="690" cy="60" r="150" fill="#fff" fill-opacity="0.07"/><circle cx="90" cy="420" r="120" fill="#fff" fill-opacity="0.07"/>' +
      '<g>' + iconos[clave] + '</g></svg>';
  }

  // Carpeta de "Activos del sitio" (el nombre/URL cambia según el sitio): se prueban varias rutas
  let raiz = null;
  const candidatas = [SITE_REL + '/SiteAssets', SITE_REL + '/Recursos del sitio', SITE_REL + '/Shared Documents', SITE_REL + '/Documentos compartidos'];
  for (const c of candidatas) {
    const rf = await fetch(`${SITE}/_api/web/getfolderbyserverrelativeurl('${c}')?$select=Exists`, { headers: NM });
    if (rf.ok && (await rf.json()).Exists) { raiz = c; break; }
  }
  if (!raiz) {
    // Último recurso: la primera biblioteca de documentos visible del sitio
    const bs = (await get(`web/lists?$filter=BaseTemplate eq 101 and Hidden eq false&$select=Title&$expand=RootFolder`)).value;
    if (!bs.length) { throw new Error('No encontré ninguna biblioteca de documentos donde subir las imágenes.'); }
    raiz = bs[0].RootFolder.ServerRelativeUrl;
  }
  log('Las imágenes se guardan en: ' + raiz + '/avisos');
  const carpeta = raiz + '/avisos';
  try { await post(`web/folders/add('${carpeta}')`); } catch (e) { log('Carpeta avisos: ' + e.message.slice(0, 80)); }
  for (const k of Object.keys(iconos)) {
    await post(`web/getfolderbyserverrelativeurl('${carpeta}')/files/add(url='aviso-${k}.svg',overwrite=true)`,
      svg(k), { 'Accept': 'application/json;odata=nometadata', 'Content-Type': 'image/svg+xml' }, true);
  }
  log('Ilustraciones subidas a ' + carpeta);

  // ---------- 3. Avisos de ejemplo ----------
  const actual = (await get(`web/lists/getbytitle('${LISTA}')?$select=ItemCount`)).ItemCount;
  if (actual > 0 || !CREAR_EJEMPLOS) {
    log(actual > 0 ? `La lista ya tiene ${actual} aviso(s): no se agregan ejemplos.` : 'Ejemplos desactivados.');
  } else {
    const dia = 86400000;
    const vence = d => new Date(Date.now() + d * dia).toISOString();
    const img = k => ({ Description: '', Url: `${carpeta}/aviso-${k}.svg` });
    const ejemplos = [
      { t: '[Ejemplo] Corte de energía programado en planta', s: 'Urgente', d: 12, k: 'energia',
        x: 'El sábado de 6:00 a 10:00 a. m. habrá un corte de energía por mantenimiento de la subestación. Programa tus labores con anticipación.' },
      { t: '[Ejemplo] Simulacro general de evacuación', s: 'Urgente', d: 20, k: 'simulacro',
        x: 'Se realizará un simulacro en todas las sedes. Al escuchar la alarma, dirígete al punto de encuentro de tu área y sigue a tu brigadista.' },
      { t: '[Ejemplo] Mantenimiento de servidores este fin de semana', s: 'Advertencia', d: 9, k: 'servidor',
        x: 'Algunas aplicaciones internas pueden no estar disponibles el sábado entre las 8:00 p. m. y las 11:00 p. m.' },
      { t: '[Ejemplo] Viernes festivo: horario especial', s: 'Info', d: 25, k: 'festivo',
        x: 'Recuerda el horario especial del viernes festivo. Las áreas de turno mantienen su programación habitual.' },
      { t: '[Ejemplo] Participa en la encuesta de clima laboral', s: 'Info', d: 30, k: 'encuesta',
        x: 'Tu opinión nos ayuda a mejorar. La encuesta toma menos de 5 minutos y es anónima.',
        e: { Description: 'Ver más', Url: '/sites/Intranet/SitePages/Noticias.aspx' } }
    ];
    for (const e of ejemplos) {
      const cuerpo = { Title: e.t, Severidad: e.s, FechaVencimiento: vence(e.d), Detalle: e.x, Imagen: img(e.k) };
      if (e.e) { cuerpo.Enlace = e.e; }
      await post(`web/lists/getbytitle('${LISTA}')/items`, cuerpo);
    }
    log('Avisos de ejemplo creados (' + ejemplos.length + ').');
  }

  log('LISTO. Recarga la página de Noticias (Ctrl+F5): arriba verás el carrusel de avisos.');
})().catch(e => console.error('[Avisos] ERROR', e));
