/*
 * Aprovisionamiento de la sección DOCUMENTOS del Intranet de STEN.
 *
 * CÓMO USARLO
 *   1. Primero: compilar (npm run build) y subir el .sppkg 1.0.0.5 al catálogo de aplicaciones.
 *   2. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx
 *   3. F12 -> pestaña "Consola" -> escribir  allow pasting  + Enter (solo la primera vez).
 *   4. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO".
 *
 * QUÉ HACE (es seguro volver a ejecutarlo: lo que ya existe no se duplica)
 *   - Usa la biblioteca "Documentos" del Intranet y le agrega las columnas Categoria (8 categorías) y Descripcion.
 *   - Si la biblioteca está vacía, sube 4 archivos de ejemplo (nombre "Ejemplo - ...") para ver la página llena.
 *   - Crea y publica la página Documentos.aspx.
 *   - Corrige en el Inicio la dirección del acceso rápido "Documentos".
 *   - Opcional (APROBACION = true): los documentos nuevos quedan pendientes hasta que alguien los apruebe.
 *
 *   Para agregar una categoría nueva: Biblioteca Documentos -> columna Categoria -> Configuración de la columna -> agregar opción.
 *   Aparece sola como tarjeta en la página.
 */
(async () => {
  const SITE = 'https://stensa.sharepoint.com/sites/Intranet';
  const LISTA = 'Documentos';
  const CREAR_EJEMPLOS = true;
  const PARCHAR_INICIO = true;
  const APROBACION = false;      // true = los documentos nuevos requieren aprobación antes de verse

  const CATEGORIAS = ['Políticas y normativas', 'Procedimientos e instrucciones', 'Formatos y plantillas', 'Manuales',
    'Seguridad y salud', 'Calidad y certificaciones', 'Identidad de marca', 'Organigramas y directorios'];

  const WP = {
    documentos: 'c1b7a3d2-6f4e-4a58-9d1c-2e8b5a7f90d3',
    accesos:    '540f557d-acf4-4fea-b6bd-f62e55709e3f'
  };
  const URL_DOCUMENTOS = '/sites/Intranet/SitePages/Documentos.aspx';

  const log = (...a) => console.log('%c[Documentos]', 'color:#D70D17;font-weight:bold', ...a);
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
  async function crearCampo(xml) {
    await post(`web/lists/getbytitle('${LISTA}')/fields/createfieldasxml`,
      { parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, SchemaXml: xml, Options: 24 } }, VB);
  }

  // ---------- 1. Biblioteca Documentos ----------
  const rl = await fetch(`${SITE}/_api/web/lists/getbytitle('${LISTA}')?$select=Id,ItemCount,RootFolder/ServerRelativeUrl&$expand=RootFolder`, { headers: NM });
  if (!rl.ok) { throw new Error(`No encontré la biblioteca "${LISTA}" en el Intranet.`); }
  const info = await rl.json();
  const raiz = info.RootFolder.ServerRelativeUrl;

  const campos = (await get(`web/lists/getbytitle('${LISTA}')/fields?$select=InternalName&$filter=Hidden eq false`)).value.map(f => f.InternalName);
  if (campos.indexOf('Categoria') < 0) {
    await crearCampo('<Field Type="Choice" DisplayName="Categoria" Name="Categoria" StaticName="Categoria" Format="Dropdown"><CHOICES>' +
      CATEGORIAS.map(c => `<CHOICE>${c}</CHOICE>`).join('') + '</CHOICES></Field>');
    log('Columna Categoria creada.');
  }
  if (campos.indexOf('Descripcion') < 0) {
    await crearCampo('<Field Type="Note" DisplayName="Descripcion" Name="Descripcion" StaticName="Descripcion" NumLines="3" RichText="FALSE" />');
    log('Columna Descripcion creada.');
  }
  if (APROBACION) {
    await post(`web/lists/getbytitle('${LISTA}')`, { EnableModeration: true }, NM, { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
    log('Aprobación de contenido activada.');
  }

  // ---------- 2. Archivos de ejemplo ----------
  const ejemplos = [
    { f: 'Ejemplo - Politica de uso de sistemas.txt', t: 'Política de uso de sistemas (ejemplo)', c: 'Políticas y normativas', d: 'Documento de ejemplo. Reemplázalo por la política vigente.' },
    { f: 'Ejemplo - Procedimiento de solicitud de vacaciones.txt', t: 'Procedimiento de solicitud de vacaciones (ejemplo)', c: 'Procedimientos e instrucciones', d: 'Documento de ejemplo.' },
    { f: 'Ejemplo - Formato de reporte de gastos.txt', t: 'Formato de reporte de gastos (ejemplo)', c: 'Formatos y plantillas', d: 'Documento de ejemplo.' },
    { f: 'Ejemplo - Guia de identidad de marca.txt', t: 'Guía de identidad de marca (ejemplo)', c: 'Identidad de marca', d: 'Documento de ejemplo.' }
  ];
  if (CREAR_EJEMPLOS && info.ItemCount === 0) {
    for (const e of ejemplos) {
      const ruta = `${raiz}/${e.f}`;
      const r = await fetch(`${SITE}/_api/web/getfolderbyserverrelativeurl('${raiz}')/files/add(url='${e.f}',overwrite=true)`, {
        method: 'POST', headers: { 'Accept': 'application/json;odata=nometadata', 'Content-Type': 'text/plain', 'X-RequestDigest': digest },
        body: 'Archivo de ejemplo creado para mostrar cómo se ve la sección Documentos. Puedes eliminarlo.\n'
      });
      if (!r.ok) { throw new Error(`No se pudo subir ${e.f}: ${r.status} ${(await r.text()).slice(0, 200)}`); }
      const item = await get(`web/getfilebyserverrelativeurl('${ruta}')/ListItemAllFields?$select=Id`);
      await post(`web/lists/getbytitle('${LISTA}')/items(${item.Id})`, { Title: e.t, Categoria: e.c, Descripcion: e.d }, NM, { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
    }
    log('Archivos de ejemplo subidos (' + ejemplos.length + ').');
  }

  // ---------- 3. Página Documentos.aspx ----------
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
      if ((actual.CanvasContent1 || '').indexOf(controles[0].webPartId) !== -1) { log(`La página ${titulo} ya está lista.`); await asegurarNombre(id, archivo); return; }
      log(`Se reutiliza el borrador vacío de la página ${titulo} (Id ${id}).`);
    } else {
      const creada = await post('sitepages/pages', { __metadata: { type: 'SP.Publishing.SitePage' }, Title: titulo, PageLayoutType: 'Home' }, VB);
      id = (creada.d || creada).Id;
    }
    await guardarYPublicar(id, titulo, controles.concat([ajustes]));
    await asegurarNombre(id, archivo);
    log(`Página creada y publicada: ${titulo}`);
  }

  await crearPagina('Documentos', 'Documentos.aspx', [
    control(1, 1, uuid(), WP.documentos, 'Documentos', 'Centro de documentos corporativos',
      { nombreLista: LISTA, titulo: 'Documentos',
        textoIntro: 'Políticas, procedimientos, formatos y manuales de toda la empresa. Los documentos propios de cada área están en su sitio.' })
  ]);

  // ---------- 4. Ajuste en el Inicio ----------
  if (PARCHAR_INICIO) {
    try {
      const it = (await get(`web/lists/getbytitle('Páginas del sitio')/items?$filter=FileLeafRef eq 'TopicHome.aspx'&$select=Id`)).value[0];
      const pg = await get(`sitepages/pages(${it.Id})?$select=CanvasContent1`);
      const ctrls = JSON.parse(pg.CanvasContent1);
      let cambios = 0;
      ctrls.forEach(c => {
        const d = c.webPartData;
        if (d && d.id === WP.accesos && d.properties && d.properties.urlDocumentos !== URL_DOCUMENTOS) { d.properties.urlDocumentos = URL_DOCUMENTOS; cambios++; }
      });
      if (cambios) {
        try { await post(`sitepages/pages(${it.Id})/checkoutpage`, undefined, VB); } catch (e) { log('checkoutpage:', e.message); }
        await guardarYPublicar(it.Id, 'Inicio', ctrls);
        log('Inicio actualizado: el acceso rápido "Documentos" ya apunta a la página nueva.');
      }
    } catch (e) { log('No se pudo ajustar el Inicio (no es grave, se puede hacer a mano):', e.message); }
  }

  log('LISTO ✅  ' + SITE + '/SitePages/Documentos.aspx');
})().catch(e => console.error('[Documentos] ERROR:', e));
