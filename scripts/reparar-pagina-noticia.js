/*
 * Repara la página Noticia.aspx (detalle de una noticia) del Intranet.
 *
 * Qué hace: vuelve a guardar Noticia.aspx con UN solo webpart, "Noticia (detalle)", usando el mismo formato de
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
  const fila = (await get(`${lista}/items?$filter=FileLeafRef eq '${PAGINA}'&$select=Id,Title`)).value[0];
  if (!fila) { throw new Error('No se encontró ' + PAGINA + ' en SitePages. Pega provision-noticias.js para crearla.'); }
  const id = fila.Id;
  const antes = await get(`${lista}/items(${id})?$select=CanvasContent1,LayoutWebpartsContent,BannerImageUrl`);
  const idsAntes = (antes.CanvasContent1 || '').match(/data-sp-componentid="[0-9a-f-]{36}"/g) || [];
  log(`Página ${PAGINA} (id ${id}). Webparts que tiene ahora: ${idsAntes.join(' ') || 'ninguno'}. `
    + `LayoutWebpartsContent=${antes.LayoutWebpartsContent === null ? 'null' : 'ok'}, BannerImageUrl=${antes.BannerImageUrl === null ? 'null' : 'ok'}`);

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

  const despues = await get(`${lista}/items(${id})?$select=CanvasContent1,LayoutWebpartsContent,BannerImageUrl`);
  const idsDespues = (despues.CanvasContent1 || '').match(/data-sp-componentid="[0-9a-f-]{36}"/g) || [];
  log(`Después: webparts ${idsDespues.join(' ')}; LayoutWebpartsContent=${despues.LayoutWebpartsContent === null ? 'null' : 'ok'}, BannerImageUrl=${despues.BannerImageUrl === null ? 'null' : 'ok'}`);
  log('LISTO. Abre ' + SITE + '/SitePages/Noticia.aspx?n=3 con Ctrl+F5.');
})().catch(e => console.error('[Reparar Noticia] ERROR:', e));
