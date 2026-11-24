/*
 * Arregla las páginas de noticias del Intranet: (1) restaura Noticias.aspx a su versión 4.0 si se perdió su webpart,
 * y (2) crea/repara Noticia.aspx (detalle de una noticia).
 *
 * Qué hace: crea Noticia.aspx si no existe (o la vuelve a guardar si existe) con UN solo webpart, "Noticia (detalle)", usando el mismo formato de
 * controles (JSON) que usó provision-noticias.js, y le agrega la cabecera de página moderna (LayoutWebpartsContent
 * y BannerImageUrl), que es lo que tienen las páginas que sí cargan (p. ej. Noticias.aspx y Áreas.aspx) y a Noticia.aspx
 * le faltaba. También sirve si alguien dejó un webpart equivocado en la página (p. ej. "HelloWorld"). Es repetible.
 *
 * Cómo usarlo: abre cualquier página del Intranet, F12 -> Consola, escribe "allow pasting" la primera vez,
 * pega TODO este archivo y pulsa Enter. Debe terminar en LISTO. Después abre una noticia con Ctrl+F5.
 */
(async () => {
  const SITE = location.origin + '/sites/Intranet';
  const PAGINA = 'Noticia.aspx';
  const WP_DETALLE = '3247eb27-3b01-4e11-b384-208ea34c79ee';
  const VB = { 'Accept': 'application/json;odata=verbose', 'Content-Type': 'application/json;odata=verbose' };
  const log = (...a) => console.log('[Reparar Noticia]', ...a);
  let digest = '';

  async function nuevoDigest() {
    const r = await fetch(`${SITE}/_api/contextinfo`, { method: 'POST', headers: { 'Accept': 'application/json;odata=nometadata' } });
    digest = (await r.json()).FormDigestValue;
  }
  async function get(path) {
    const r = await fetch(`${SITE}/_api/${path}`, { headers: { 'Accept': 'application/json;odata=nometadata' } });
    if (!r.ok) { throw new Error(`GET ${path} -> ${r.status} ${(await r.text()).slice(0, 200)}`); }
    return r.json();
  }
  async function post(path, body) {
    const r = await fetch(`${SITE}/_api/${path}`, {
      method: 'POST', headers: Object.assign({}, VB, { 'X-RequestDigest': digest, 'IF-MATCH': '*' }),
      body: body === undefined ? undefined : JSON.stringify(body)
    });
    const t = await r.text();
    if (!r.ok) { throw new Error(`POST ${path} -> ${r.status} ${t.slice(0, 400)}`); }
    return t;
  }
  const uuid = () => (crypto.randomUUID ? crypto.randomUUID() : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); }));

  await nuevoDigest();
  const lista = "web/GetList('/sites/Intranet/SitePages')";
  // ---------- Parte 1: Noticias.aspx -> restaurar la versión buena (4.0) si perdió su webpart ----------
  const WP_NOTICIAS = '29e1d256-e11c-4fd5-88dc-331078781632';
  const archivoNoticias = "web/GetFileByServerRelativePath(decodedurl='/sites/Intranet/SitePages/Noticias.aspx')";
  const itNoticias = (await get(`${lista}/items?$filter=FileLeafRef eq 'Noticias.aspx'&$select=Id,Title`)).value[0];
  if (!itNoticias) {
    log('Noticias.aspx no existe: pega provision-noticias.js (solo si no existe) o pídeme ayuda.');
  } else {
    const cNoticias = (await get(`${lista}/items(${itNoticias.Id})?$select=CanvasContent1`)).CanvasContent1 || '';
    if (cNoticias.indexOf(WP_NOTICIAS) !== -1) {
      log('Noticias.aspx está bien (tiene el webpart de Noticias). No se toca.');
    } else {
      const versiones = (await get(`${archivoNoticias}/Versions?$select=VersionLabel,Url`)).value;
      const buena = versiones.filter(v => v.VersionLabel === '4.0')[0];
      const html = buena ? await (await fetch(`${SITE}/${buena.Url}`)).text() : '';
      if (!buena || html.indexOf(WP_NOTICIAS) === -1) {
        log('No encontré la versión 4.0 con el webpart de Noticias; restáurala a mano desde el Historial de versiones.');
      } else {
        await post(`${archivoNoticias}/Versions/RestoreByLabel(versionlabel='4.0')`);
        try { await post(`${archivoNoticias}/publish(comment='Restaurada la version 4.0')`); } catch (e) { log('publish:', e.message.slice(0, 200)); }
        const c2 = (await get(`${lista}/items(${itNoticias.Id})?$select=Title,CanvasContent1`));
        log(`Noticias.aspx restaurada (título "${c2.Title}"). Tiene el webpart de Noticias: ${(c2.CanvasContent1 || '').indexOf(WP_NOTICIAS) !== -1}`);
      }
    }
  }

  // ---------- Parte 2: Noticia.aspx (detalle de una noticia) ----------
  let fila = (await get(`${lista}/items?$filter=FileLeafRef eq '${PAGINA}'&$select=Id,Title`)).value[0];
  let id;
  if (!fila) {
    const creada = JSON.parse(await post('sitepages/pages', { __metadata: { type: 'SP.Publishing.SitePage' }, Title: 'Noticia', PageLayoutType: 'Home' }));
    id = (creada.d || creada).Id;
    log(`${PAGINA} no existía: se crea una página nueva (id ${id}).`);
  } else {
    id = fila.Id;
    log(`Página ${PAGINA} existente (id ${id}); se vuelve a guardar.`);
  }

  const wpId = uuid();
  const controles = [
    {
      position: { layoutIndex: 1, zoneIndex: 1, zoneId: uuid(), sectionIndex: 1, sectionFactor: 12, controlIndex: 1 },
      emphasis: { zoneEmphasis: 0 }, id: wpId, controlType: 3, isFromSectionTemplate: false, addedFromPersistedData: true, webPartId: WP_DETALLE,
      webPartData: { id: WP_DETALLE, instanceId: wpId, title: 'Noticia (detalle)', description: 'Muestra una noticia completa', audiences: [], hideOn: { mobile: false },
        serverProcessedContent: { htmlStrings: {}, searchablePlainTexts: {}, imageSources: {}, links: {} }, dataVersion: '1.0',
        properties: { nombreLista: 'Noticias', urlPaginaNoticias: '/sites/Intranet/SitePages/Noticias.aspx', columnaImagen: 'Imagen', columnaCategoria: 'Categoria', columnaContenido: 'Contenido' },
        containsDynamicDataSource: false }
    },
    { controlType: 0, pageSettingsSlice: { isDefaultDescription: true, isAIGeneratedDescription: false, isDefaultThumbnail: true,
      isSpellCheckEnabled: true, globalRichTextStylingVersion: 0, rtePageSettings: { contentVersion: 4, indentationVersion: 1 }, isEmailReady: false,
      webPartsPageSettings: { isTitleHeadingLevelsEnabled: false, isLowQualityImagePlaceholderEnabled: false } } }
  ];

  try { await post(`sitepages/pages(${id})/checkoutpage`); } catch (e) { log('checkoutpage:', e.message.slice(0, 120)); }

  const miniatura = location.origin + '/_layouts/15/images/sitepagethumbnail.png';
  const base = { __metadata: { type: 'SP.Publishing.SitePage' }, Title: 'Noticia', CanvasContent1: JSON.stringify(controles) };
  const intentos = [
    ['con cabecera de página y miniatura', Object.assign({}, base, { LayoutWebpartsContent: '<div></div>', BannerImageUrl: miniatura })],
    ['con cabecera de página', Object.assign({}, base, { LayoutWebpartsContent: '<div></div>' })],
    ['solo contenido', base]
  ];
  let ok = false;
  for (const [nombre, cuerpo] of intentos) {
    for (const metodo of ['savepage', 'savepageasdraft']) {
      try { await post(`sitepages/pages(${id})/${metodo}`, cuerpo); log(`Guardada (${nombre}, ${metodo}).`); ok = true; break; }
      catch (e) { log(`${metodo} ${nombre} falló:`, e.message.slice(0, 300)); }
    }
    if (ok) { break; }
  }
  if (!ok) { throw new Error('No se pudo guardar la página (mira los mensajes de arriba).'); }
  await post(`sitepages/pages(${id})/publish`);

  // SharePoint le pone a las páginas nuevas un nombre aleatorio (ej. c4vwp59k.aspx); se renombra a Noticia.aspx.
  const it = await get(`${lista}/items(${id})?$select=FileLeafRef`);
  if (it.FileLeafRef !== PAGINA) {
    const dir = '/sites/Intranet/SitePages/';
    await post(`web/getfilebyserverrelativeurl('${dir}${it.FileLeafRef}')/moveto(newurl='${dir}${PAGINA}',flags=1)`);
    log(`Página renombrada: ${it.FileLeafRef} -> ${PAGINA}`);
  }

  const despues = await get(`${lista}/items(${id})?$select=CanvasContent1,LayoutWebpartsContent,BannerImageUrl`);
  const idsDespues = (despues.CanvasContent1 || '').match(/data-sp-componentid="[0-9a-f-]{36}"/g) || [];
  log(`Después: webparts ${idsDespues.join(' ')}; LayoutWebpartsContent=${despues.LayoutWebpartsContent === null ? 'null' : 'ok'}, BannerImageUrl=${despues.BannerImageUrl === null ? 'null' : 'ok'}`);
  log('LISTO. Abre ' + SITE + '/SitePages/Noticia.aspx?n=3 con Ctrl+F5.');
})().catch(e => console.error('[Reparar Noticia] ERROR:', e));
