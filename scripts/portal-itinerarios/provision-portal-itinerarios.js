/*
 * PORTAL DE ITINERARIOS COLOMBIA — sitio aparte, privado, de una sola página y SIN menús.
 * Crea (o repara) el sitio  https://stensa.sharepoint.com/sites/PortalItinerariosColombia  con una única página (Home.aspx) que lleva el
 * webpart «Portal de itinerarios (formulario)»: portada con el diseño de la intranet y el formulario de Microsoft Forms incrustado.
 * No registra menú, pie ni buzón: el sitio no tiene ningún menú.
 *
 * ANTES (una sola vez, porque es un sitio aparte)
 *   El paquete mi-webpart.sppkg (1.0.0.44 o superior) debe estar disponible para este sitio. Dos formas:
 *   A) Catálogo del TENANT (la más simple): https://stensa.sharepoint.com/sites/appcatalog -> "Aplicaciones para SharePoint" -> subir el .sppkg
 *      (Reemplazar) y, en el cuadro de confianza, marcar «Hacer que esta solución esté disponible para todos los sitios de la organización» -> Implementar.
 *   B) Catálogo solo de este sitio (no toca al resto de STEN): un administrador de SharePoint ejecuta en PowerShell
 *        Connect-SPOService -Url https://stensa-admin.sharepoint.com
 *        Add-SPOSiteCollectionAppCatalog -Site "https://stensa.sharepoint.com/sites/PortalItinerariosColombia"
 *      (después de que este script cree el sitio) y sube el .sppkg a «Aplicaciones para SharePoint» de ESE sitio.
 *
 * CÓMO USARLO
 *   1. Abre https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx con tu cuenta (quedarás como propietario).
 *   2. F12 -> pestaña «Consola» -> escribe  allow pasting  + Enter (solo la primera vez).
 *   3. Pega TODO este archivo y pulsa Enter. Debe terminar en LISTO.
 *   4. Abre el sitio, pulsa «Editar», selecciona el webpart (lápiz) y pega el enlace del formulario en «Enlace del formulario de Forms».
 *
 * Es repetible: lo que ya existe no se duplica. Si quieres volver a generar la página con los textos de aquí, pon REHACER_PAGINA = true.
 */
(async () => {
  // ================= 👇 DATOS DEL PORTAL (lo único que se cambia) 👇 =================
  const PORTAL = {
    slug: 'PortalItinerariosColombia',      // dirección: /sites/<slug>  (sin espacios ni tildes)
    titulo: 'Portal de Itinerarios Colombia',
    descripcion: 'Formulario de itinerarios de STEN Colombia',
    etiqueta: 'STEN Colombia',
    subtitulo: 'Registra tu itinerario de viaje de forma rápida y ordenada.',
    textoBoton: 'Diligenciar el formulario',
    formTitulo: 'Formulario de itinerarios',
    formIntro: 'Completa todos los campos y envía el formulario. Recibirás la confirmación al terminar.',
    urlFormulario: '',                       // pega aquí el enlace de Forms (o déjalo vacío y pégalo después en el panel del webpart)
    alto: 1100,
    notasTitulo: 'Antes de empezar',
    notas: 'Ten a la mano las fechas y los destinos de tu viaje.\nRevisa que tus datos de contacto sean correctos.\nUsa tu cuenta de STEN para enviar el formulario.',
    pie: 'STEN Formwork Systems · Colombia',
    // Correos de quienes verán el sitio como MIEMBROS. Ej.: ['ana@stenformwork.com']. Vacío = solo tú (propietario).
    miembros: []
  };
  const REHACER_PAGINA = false;
  // ================= 👆 FIN DE LOS DATOS DEL PORTAL 👆 =================

  const ORIGEN = 'https://stensa.sharepoint.com';
  const SUBREL = `/sites/${PORTAL.slug}`;
  const SUB = ORIGEN + SUBREL;
  const IDIOMA = 3082;                       // español (España)
  const WP_PORTAL = 'fafeafd6-ec73-42b6-83b2-020a2ac4b822';

  const log = (...a) => console.log('%c[Portal Itinerarios]', 'color:#D70D17;font-weight:bold', ...a);
  const NM = { 'Accept': 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata' };
  const VB = { 'Accept': 'application/json;odata=verbose',    'Content-Type': 'application/json;odata=verbose' };
  const espera = ms => new Promise(r => setTimeout(r, ms));

  let BASE = ORIGEN;
  let digest = '';
  async function nuevoDigest() {
    const d = await (await fetch(`${BASE}/_api/contextinfo`, { method: 'POST', headers: { 'Accept': 'application/json;odata=nometadata' } })).json();
    digest = d.FormDigestValue;
  }
  async function get(path) {
    const r = await fetch(`${BASE}/_api/${path}`, { headers: { 'Accept': 'application/json;odata=nometadata' } });
    if (!r.ok) { throw new Error(`GET ${path} -> ${r.status} ${(await r.text()).slice(0, 200)}`); }
    return r.json();
  }
  async function post(path, body, headers, extra) {
    const r = await fetch(`${BASE}/_api/${path}`, {
      method: 'POST',
      headers: Object.assign({}, headers || NM, { 'X-RequestDigest': digest }, extra || {}),
      body: body === undefined ? undefined : JSON.stringify(body)
    });
    const t = await r.text();
    if (!r.ok) { throw new Error(`POST ${path} -> ${r.status} ${t.slice(0, 300)}`); }
    try { return JSON.parse(t); } catch (e) { return {}; }
  }
  const existeSitio = async () => (await fetch(`${SUB}/_api/web?$select=Id`, { headers: NM })).ok;   // 404 = aún no existe

  // ---------- 1. Sitio de comunicación aparte (privado) ----------
  await nuevoDigest();
  if (!(await existeSitio())) {
    let r;
    try {
      r = await post('SPSiteManager/create', { request: { Title: PORTAL.titulo, Url: SUB, Description: PORTAL.descripcion, Lcid: IDIOMA,
        ShareByEmailEnabled: false, WebTemplate: 'SITEPAGEPUBLISHING#0' } });
    } catch (e) {
      throw new Error('No se pudo crear el sitio con el script (' + e.message.slice(0, 220) + '). Créalo a mano: en ' + ORIGEN + '/_layouts/15/sharepoint.aspx -> «+ Crear sitio» -> '
        + '«Sitio de comunicación» -> plantilla en blanco, nombre «' + PORTAL.titulo + '», dirección «' + PORTAL.slug + '», idioma español, y vuelve a pegar este script.');
    }
    log('Solicitud de creación enviada (estado ' + r.SiteStatus + ').');
    if (r.SiteStatus === 3) { throw new Error('SharePoint no pudo crear el sitio. Créalo a mano (ver arriba) y vuelve a pegar el script.'); }
    for (let i = 0; i < 60 && !(await existeSitio()); i++) { await espera(3000); }
    if (!(await existeSitio())) { throw new Error('El sitio aún no está listo. Espera un minuto y vuelve a pegar el script.'); }
    log('Sitio creado (privado: solo tú como propietario).');
  } else {
    log('El sitio ya existe.');
  }

  BASE = SUB;
  await nuevoDigest();
  const web = await get('web?$select=Title,Url');
  log(`Trabajando en: ${web.Title} (${web.Url})`);

  // ---------- 2. Miembros ----------
  // El correo de una cuenta puede ser distinto del nombre de inicio de sesión (UPN): SharePoint solo reconoce el UPN,
  // así que se resuelve con la búsqueda de personas.
  async function loginDe(correo) {
    try {
      const q = encodeURIComponent(`'WorkEmail:"${correo}"'`);
      const r = await get(`search/query?querytext=${q}&sourceid='b09a7990-05ea-4af9-81ef-edfab16c4e31'&selectproperties='UserName,WorkEmail'&rowlimit=10`);
      const t = r.PrimaryQueryResult.RelevantResults.Table.Rows;
      for (const f of (t.results || t)) {
        const c = f.Cells.results || f.Cells;
        const g = k => (c.filter(x => x.Key === k)[0] || {}).Value || '';
        if (g('WorkEmail').toLowerCase() === correo.toLowerCase() && g('UserName')) { return g('UserName'); }
      }
    } catch (e) { /* si falla, se usa el correo tal cual */ }
    return correo;
  }
  if (PORTAL.miembros.length) {
    const grupo = await get('web/associatedmembergroup?$select=Id,Title');
    for (const correo of PORTAL.miembros) {
      try {
        const login = await loginDe(correo);
        const u = await post('web/ensureuser', { logonName: `i:0#.f|membership|${login}` });
        await post(`web/sitegroups/getbyid(${grupo.Id})/users`, { __metadata: { type: 'SP.User' }, LoginName: u.LoginName }, VB);
        log('Miembro agregado: ' + correo + (login !== correo ? ' (' + login + ')' : ''));
      } catch (e) { log('No se pudo agregar a ' + correo + ':', e.message.slice(0, 400)); }
    }
  }

  // ---------- 3. Comprobar que el paquete está disponible en este sitio ----------
  try {
    const disp = await get('web/GetClientSideWebParts');
    if (JSON.stringify(disp).toLowerCase().indexOf(WP_PORTAL) < 0) {
      log('⚠ El webpart del portal NO aparece disponible en este sitio. Sube mi-webpart.sppkg (1.0.0.44 o superior) al catálogo del tenant marcando «disponible para todos los sitios», o al catálogo de este sitio (ver el inicio de este archivo) y vuelve a pegar el script.');
    } else { log('Webpart del portal disponible en el sitio.'); }
  } catch (e) { log('No se pudo comprobar la disponibilidad del webpart:', e.message.slice(0, 160)); }

  // ---------- 4. Página única (Home.aspx) ----------
  const uuid = () => (crypto.randomUUID ? crypto.randomUUID() : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); }));
  const zonaId = uuid();
  const wpId = uuid();
  const controles = [
    {
      position: { layoutIndex: 1, zoneIndex: 1, zoneId: zonaId, sectionIndex: 1, sectionFactor: 12, controlIndex: 1 },
      emphasis: { zoneEmphasis: 0 }, id: wpId, controlType: 3, isFromSectionTemplate: false, addedFromPersistedData: true, webPartId: WP_PORTAL,
      webPartData: { id: WP_PORTAL, instanceId: wpId, title: 'Portal de itinerarios (formulario)', description: 'Formulario de Microsoft Forms con el diseño de la intranet', audiences: [], hideOn: { mobile: false },
        serverProcessedContent: { htmlStrings: {}, searchablePlainTexts: {}, imageSources: {}, links: {} }, dataVersion: '1.0',
        properties: { etiqueta: PORTAL.etiqueta, titulo: PORTAL.titulo, subtitulo: PORTAL.subtitulo, textoBoton: PORTAL.textoBoton, imagenFondo: '',
          formTitulo: PORTAL.formTitulo, formIntro: PORTAL.formIntro, urlFormulario: PORTAL.urlFormulario, alto: PORTAL.alto,
          notasTitulo: PORTAL.notasTitulo, notas: PORTAL.notas, pie: PORTAL.pie },
        containsDynamicDataSource: false }
    },
    { controlType: 0, pageSettingsSlice: { isDefaultDescription: true, isAIGeneratedDescription: false, isDefaultThumbnail: true,
      isSpellCheckEnabled: true, globalRichTextStylingVersion: 0, rtePageSettings: { contentVersion: 4, indentationVersion: 1 }, isEmailReady: false,
      webPartsPageSettings: { isTitleHeadingLevelsEnabled: false, isLowQualityImagePlaceholderEnabled: false } } }
  ];
  const LISTA_PAGINAS = `web/GetList('${SUBREL}/SitePages')`;

  try {
    const home = (await get(`${LISTA_PAGINAS}/items?$filter=FileLeafRef eq 'Home.aspx'&$select=Id`)).value[0];
    if (!home) { throw new Error('No se encontró Home.aspx'); }
    const pg = await get(`sitepages/pages(${home.Id})?$select=CanvasContent1`);
    const yaEsta = (pg.CanvasContent1 || '').toLowerCase().indexOf(WP_PORTAL) !== -1;
    if (yaEsta && !REHACER_PAGINA) {
      log('Home.aspx ya tiene el portal (para regenerarlo con los textos de aquí: REHACER_PAGINA = true; ojo: borra el enlace del formulario si no lo pones en urlFormulario).');
    } else {
      try { await post(`sitepages/pages(${home.Id})/checkoutpage`, undefined, VB); } catch (e) { log('checkoutpage:', e.message.slice(0, 120)); }
      const cuerpo = { __metadata: { type: 'SP.Publishing.SitePage' }, Title: PORTAL.titulo, CanvasContent1: JSON.stringify(controles) };
      try { await post(`sitepages/pages(${home.Id})/savepage`, cuerpo, VB, { 'IF-MATCH': '*' }); }
      catch (e1) {
        log('savepage falló, probando savepageasdraft...', e1.message.slice(0, 160));
        await post(`sitepages/pages(${home.Id})/savepageasdraft`, cuerpo, VB, { 'IF-MATCH': '*' });
      }
      await post(`sitepages/pages(${home.Id})/publish`, undefined, VB);
      log('Home.aspx actualizado con el portal.');
    }
  } catch (e) { log('No se pudo preparar Home.aspx (puedes editarla a mano y agregar el webpart «Portal de itinerarios (formulario)»):', e.message.slice(0, 200)); }

  log('LISTO ✅  Abre: ' + SUB + '/SitePages/Home.aspx');
  log('Siguiente paso: Editar -> lápiz del webpart -> pegar el enlace de Forms en «Enlace del formulario de Forms» -> Publicar.');
})().catch(e => console.error('[Portal Itinerarios] ERROR:', e));
