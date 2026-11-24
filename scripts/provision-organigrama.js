/*
 * Aprovisionamiento de la página ORGANIGRAMA del Intranet de STEN.
 *
 * CÓMO USARLO
 *   1. Primero: compilar (npm run build) y subir el .sppkg al catálogo de aplicaciones (Intranet y tenant) y pulsar Implementar.
 *   2. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx
 *   3. F12 -> "Consola" -> escribir  allow pasting  + Enter (solo la primera vez).
 *   4. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO".
 *
 * QUÉ HACE (es seguro volver a ejecutarlo): crea y publica la página Organigrama.aspx con el webpart de organigrama.
 */
(async () => {
  const SITE = 'https://stensa.sharepoint.com/sites/Intranet';
  const CREAR_EJEMPLOS = true;
  const PARCHAR_INICIO = false;

  const WP = {
    paginaWp: '8232c8b0-93bd-4961-a439-d851398e91f7',
    buscador: 'e77ba47f-c192-4974-9440-9f17c3731d4d',
    accesos: '540f557d-acf4-4fea-b6bd-f62e55709e3f'
  };
  const URL_DIR = '/sites/Intranet/SitePages/Directorio.aspx';

  const log = (...a) => console.log('%c[Organigrama]', 'color:#D70D17;font-weight:bold', ...a);
  const NM = { 'Accept': 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata' };
  const VB = { 'Accept': 'application/json;odata=verbose',    'Content-Type': 'application/json;odata=verbose' };

  const dig = await (await fetch(`${SITE}/_api/contextinfo`, { method: 'POST', headers: { 'Accept': 'application/json;odata=nometadata' } })).json();
  const digest = dig.FormDigestValue;

  async function get(path) {
    const r = await fetch(`${SITE}/_api/${path}`, { headers: { 'Accept': 'application/json;odata=nometadata' } });
    if (!r.ok) { throw new Error(`GET ${path} -> ${r.status}`); }
    return r.json();
  }
  async function post(path, body, headers, extra) {
    const r = await fetch(`${SITE}/_api/${path}`, {
      method: 'POST',
      headers: Object.assign({}, headers || NM, { 'X-RequestDigest': digest }, extra || {}),
      body: body === undefined ? undefined : JSON.stringify(body)
    });
    const t = await r.text();
    if (!r.ok) { throw new Error(`POST ${path} -> ${r.status} ${t.slice(0, 300)}`); }
    try { return JSON.parse(t); } catch (e) { return {}; }
  }
  async function crearCampo(lista, xml) {
    await post(`web/lists/getbytitle('${lista}')/fields/createfieldasxml`,
      { parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, SchemaXml: xml, Options: 24 } }, VB);
  }

  // ---------- 1. Página Directorio.aspx ----------
  const uuid = () => (crypto.randomUUID ? crypto.randomUUID() : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); }));
  function control(zone, index, zoneId, wpId, title, desc, props) {
    const id = uuid();
    return {
      position: { layoutIndex: 1, zoneIndex: zone, zoneId: zoneId, sectionIndex: 1, sectionFactor: 12, controlIndex: index },
      emphasis: { zoneEmphasis: 0 }, id: id, controlType: 3, isFromSectionTemplate: false, addedFromPersistedData: true, webPartId: wpId,
      webPartData: { id: wpId, instanceId: id, title: title, description: desc, audiences: [], hideOn: { mobile: false },
        serverProcessedContent: { htmlStrings: {}, searchablePlainTexts: {}, imageSources: {}, links: {} },
        dataVersion: '1.0', properties: props, containsDynamicDataSource: false }
    };
  }
  const ajustes = { controlType: 0, pageSettingsSlice: { isDefaultDescription: true, isAIGeneratedDescription: false, isDefaultThumbnail: true,
    isSpellCheckEnabled: true, globalRichTextStylingVersion: 0, rtePageSettings: { contentVersion: 4, indentationVersion: 1 }, isEmailReady: false,
    webPartsPageSettings: { isTitleHeadingLevelsEnabled: false, isLowQualityImagePlaceholderEnabled: false } } };

  async function guardarYPublicar(id, titulo, controles) {
    const cuerpo = { __metadata: { type: 'SP.Publishing.SitePage' }, Title: titulo, CanvasContent1: JSON.stringify(controles) };
    try { await post(`sitepages/pages(${id})/savepage`, cuerpo, VB, { 'IF-MATCH': '*' }); }
    catch (e1) {
      log('savepage falló, probando savepageasdraft...', e1.message);
      await post(`sitepages/pages(${id})/savepageasdraft`, cuerpo, VB, { 'IF-MATCH': '*' });
    }
    await post(`sitepages/pages(${id})/publish`, undefined, VB);
  }
  async function asegurarNombre(id, archivo) {
    const it = await get(`web/lists/getbytitle('Páginas del sitio')/items(${id})?$select=FileLeafRef`);
    if (it.FileLeafRef === archivo) { return; }
    const dir = '/sites/Intranet/SitePages/';
    await post(`web/getfilebyserverrelativeurl('${dir}${it.FileLeafRef}')/moveto(newurl='${dir}${archivo}',flags=1)`);
    log(`Página renombrada: ${it.FileLeafRef} -> ${archivo}`);
  }
  async function crearPagina(titulo, archivo, controles) {
    const ya = await get(`web/lists/getbytitle('Páginas del sitio')/items?$filter=FileLeafRef eq '${archivo}' or Title eq '${titulo}'&$select=Id,Title`);
    let id;
    if (ya.value.length) {
      id = ya.value[0].Id;
      const actual = await get(`sitepages/pages(${id})?$select=CanvasContent1`);
      if ((actual.CanvasContent1 || '').indexOf(controles[0].webPartId) !== -1) {
        // La página ya existe con el webpart: se vuelve a guardar para aplicar teléfono/horario actualizados.
        try { await post(`sitepages/pages(${id})/checkoutpage`, undefined, VB); } catch (e) { log('checkoutpage:', e.message); }
        await guardarYPublicar(id, titulo, controles.concat([ajustes]));
        await asegurarNombre(id, archivo);
        log(`Página ${titulo} actualizada.`);
        return;
      }
      log(`Se reutiliza el borrador vacío de la página ${titulo} (Id ${id}).`);
    } else {
      const creada = await post('sitepages/pages', { __metadata: { type: 'SP.Publishing.SitePage' }, Title: titulo, PageLayoutType: 'Home' }, VB);
      id = (creada.d || creada).Id;
    }
    await guardarYPublicar(id, titulo, controles.concat([ajustes]));
    await asegurarNombre(id, archivo);
    log(`Página creada y publicada: ${titulo}`);
  }

  await crearPagina('Organigrama', 'Organigrama.aspx', [
    control(1, 1, uuid(), WP.paginaWp, 'Organigrama', 'Organigrama de STEN',
      {
        titulo: 'Organigrama',
        textoIntro: 'Conoce cómo está organizado el equipo de STEN: quién es el jefe de cada persona y quién forma parte de su equipo. Haz clic en una persona para ver su equipo.'
      })
  ]);

  log('LISTO ✅  ' + SITE + '/SitePages/Organigrama.aspx');
})().catch(e => console.error('[Organigrama] ERROR:', e));
