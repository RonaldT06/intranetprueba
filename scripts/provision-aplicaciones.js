/*
 * Aprovisionamiento de la sección APLICACIONES del Intranet de STEN.
 *
 * CÓMO USARLO
 *   1. Primero: compilar (npm run build) y subir el .sppkg 1.0.0.6 al catálogo de aplicaciones.
 *   2. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx
 *   3. F12 -> pestaña "Consola" -> escribir  allow pasting  + Enter (solo la primera vez).
 *   4. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO".
 *
 * QUÉ HACE (es seguro volver a ejecutarlo: lo que ya existe no se duplica)
 *   - Crea la lista "AplicacionesSTEN" (Grupo, Enlace, Descripcion, Logo, Orden) y carga las aplicaciones de la lista APPS de abajo.
 *   - Crea y publica la página Aplicaciones.aspx.
 *   - Corrige en el Inicio la dirección del acceso rápido "Aplicaciones".
 *
 *   Para agregar aplicaciones o grupos después: edita APPS/GRUPOS y vuelve a pegar el script, o añade filas en la lista.
 *   Los logos de SIC4, Zoho, Docuware, Incidencias, Outlook, Teams y OneDrive ya vienen en el paquete (se detectan por el nombre).
 */
(async () => {
  const SITE = 'https://stensa.sharepoint.com/sites/Intranet';
  const CREAR_EJEMPLOS = true;
  const PARCHAR_INICIO = true;

  // Grupos = secciones de la página, en este orden. Para agregar un grupo nuevo, añádelo aquí.
  const GRUPOS = ['Aplicaciones de uso general', 'Aplicaciones Comerciales', 'Aplicaciones de Logística',
    'Aplicaciones de Finanzas Colombia', 'Aplicaciones de Recursos Humanos'];
  // n = nombre, g = grupo, e = enlace, d = descripción (opcional), o = orden dentro del grupo
  const APPS = [
    { n: 'Outlook',  g: 'Aplicaciones de uso general', e: 'https://outlook.office.com/mail/', d: 'Correo y calendario', o: 10 },
    { n: 'Teams',    g: 'Aplicaciones de uso general', e: 'https://teams.microsoft.com/', d: 'Chat, reuniones y equipos', o: 20 },
    { n: 'OneDrive', g: 'Aplicaciones de uso general', e: 'https://office.com/onedrive', d: 'Tus archivos en la nube', o: 30 },
    { n: 'Citrix',   g: 'Aplicaciones de uso general', e: 'https://citrix.stentic.es', d: 'Escritorio y aplicaciones virtuales', o: 40 },
    { n: 'SIC4',     g: 'Aplicaciones Comerciales',    e: 'https://sic4.sten.es', d: '', o: 10 },
    { n: 'SIP4',     g: 'Aplicaciones de Logística',   e: 'https://sip4.sten.es', d: '', o: 10 },
    { n: 'Factus',          g: 'Aplicaciones de Finanzas Colombia', e: 'https://app.factus.com.co/login', d: 'Facturación electrónica', o: 10 },
    { n: 'Factus Pruebas',  g: 'Aplicaciones de Finanzas Colombia', e: 'https://app-sandbox.factus.com.co/login', d: 'Entorno de pruebas de Factus', o: 20 },
    { n: 'Siigo',    g: 'Aplicaciones de Finanzas Colombia', e: 'https://siigonube.siigo.com/', d: 'Contabilidad', o: 30 },
    { n: 'Captio',   g: 'Aplicaciones de Finanzas Colombia', e: 'https://login.captio.net', d: 'Gastos y viajes', o: 40 },
    { n: 'Woffu',    g: 'Aplicaciones de Recursos Humanos', e: 'https://app.woffu.com', d: 'Control horario y gestión de personas', o: 10 },
    { n: 'Kiosco',   g: 'Aplicaciones de Recursos Humanos', e: 'https://www.designer.com.co:8179/#/login/GrupoEmpresarial19', d: 'Portal de RRHH Colombia', o: 20 }
  ];

  const WP = {
    paginaWp: '97e469eb-8b38-46a9-be28-782a7e4a2c99',
    accesos: '540f557d-acf4-4fea-b6bd-f62e55709e3f'
  };
  const URL_APPS = '/sites/Intranet/SitePages/Aplicaciones.aspx';

  const log = (...a) => console.log('%c[Aplicaciones]', 'color:#D70D17;font-weight:bold', ...a);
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

  // ---------- 1. Lista AplicacionesSTEN ----------
  const LISTA = 'AplicacionesSTEN';
  const existe = (await fetch(`${SITE}/_api/web/lists/getbytitle('${LISTA}')?$select=Id`, { headers: NM })).ok;
  if (!existe) {
    await post('web/lists', { Title: LISTA, BaseTemplate: 100, Description: 'Aplicaciones de STEN agrupadas por área' });
    await crearCampo(LISTA, '<Field Type="Choice" DisplayName="Grupo" Name="Grupo" StaticName="Grupo" Format="Dropdown"><CHOICES>' +
      GRUPOS.map(c => `<CHOICE>${c}</CHOICE>`).join('') + '</CHOICES></Field>');
    await crearCampo(LISTA, '<Field Type="URL" DisplayName="Enlace" Name="Enlace" StaticName="Enlace" Format="Hyperlink" />');
    await crearCampo(LISTA, '<Field Type="Note" DisplayName="Descripcion" Name="Descripcion" StaticName="Descripcion" NumLines="3" RichText="FALSE" />');
    await crearCampo(LISTA, '<Field Type="URL" DisplayName="Logo" Name="Logo" StaticName="Logo" Format="Image" />');
    await crearCampo(LISTA, '<Field Type="Number" DisplayName="Orden" Name="Orden" StaticName="Orden" Decimals="0" />');
    log('Lista ' + LISTA + ' creada.');
  } else {
    // Si la lista ya existía, se agregan los grupos nuevos de GRUPOS a la columna Grupo.
    try {
      const f = await get(`web/lists/getbytitle('${LISTA}')/fields/getbyinternalnameortitle('Grupo')?$select=Choices`);
      const actuales = f.Choices || [];
      // Se deja el orden de GRUPOS y, al final, cualquier opción extra que alguien haya agregado a mano.
      const todos = GRUPOS.concat(actuales.filter(g => GRUPOS.indexOf(g) < 0));
      if (todos.join('|') !== actuales.join('|')) {
        await post(`web/lists/getbytitle('${LISTA}')/fields/getbyinternalnameortitle('Grupo')`,
          { __metadata: { type: 'SP.FieldChoice' }, Choices: { __metadata: { type: 'Collection(Edm.String)' }, results: todos } }, VB, { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
        log('Columna Grupo actualizada (grupos nuevos y orden).');
      }
    } catch (e) { log('No se pudo ampliar la lista de grupos (no es grave):', e.message.slice(0, 120)); }
  }

  const items = (await get(`web/lists/getbytitle('${LISTA}')/items?$select=Id,Title&$top=500`)).value;
  const existentes = items.map(x => x.Title.toLowerCase());
  let nuevas = 0;
  for (const a of APPS) {
    if (existentes.indexOf(a.n.toLowerCase()) < 0) {
      const cuerpo = { Title: a.n, Grupo: a.g, Enlace: { Description: a.n, Url: a.e }, Orden: a.o || 100 };
      if (a.d) { cuerpo.Descripcion = a.d; }
      await post(`web/lists/getbytitle('${LISTA}')/items`, cuerpo);
      nuevas++;
    }
  }
  log(`Aplicaciones cargadas: ${nuevas} nuevas de ${APPS.length}.`);

  // ---------- 2. Página Aplicaciones.aspx ----------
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

  await crearPagina('Aplicaciones', 'Aplicaciones.aspx', [
    control(1, 1, uuid(), WP.paginaWp, 'Aplicaciones', 'Aplicaciones de STEN por área',
      { nombreLista: LISTA, titulo: 'Aplicaciones', textoIntro: 'Las herramientas que usa cada área, a un clic.' })
  ]);

  // ---------- 3. Ajuste en el Inicio ----------
  if (PARCHAR_INICIO) {
    try {
      const it = (await get(`web/lists/getbytitle('Páginas del sitio')/items?$filter=FileLeafRef eq 'TopicHome.aspx'&$select=Id`)).value[0];
      const pg = await get(`sitepages/pages(${it.Id})?$select=CanvasContent1`);
      const ctrls = JSON.parse(pg.CanvasContent1);
      let cambios = 0;
      ctrls.forEach(c => {
        const d = c.webPartData;
        if (d && d.id === WP.accesos && d.properties && d.properties.urlAplicaciones !== URL_APPS) { d.properties.urlAplicaciones = URL_APPS; cambios++; }
      });
      if (cambios) {
        try { await post(`sitepages/pages(${it.Id})/checkoutpage`, undefined, VB); } catch (e) { log('checkoutpage:', e.message); }
        await guardarYPublicar(it.Id, 'Inicio', ctrls);
        log('Inicio actualizado: el acceso rápido "Aplicaciones" ya apunta a la página nueva.');
      }
    } catch (e) { log('No se pudo ajustar el Inicio (no es grave, se puede hacer a mano):', e.message); }
  }

  log('LISTO ✅  ' + SITE + '/SitePages/Aplicaciones.aspx');
})().catch(e => console.error('[Aplicaciones] ERROR:', e));
