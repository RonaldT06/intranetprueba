/*
 * Aprovisionamiento de la sección ÁREAS del Intranet de STEN.
 *
 * CÓMO USARLO
 *   1. Primero: compilar (npm run build) y subir el .sppkg 1.0.0.4 al catálogo de aplicaciones.
 *   2. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx
 *   3. F12 -> pestaña "Consola" -> escribir  allow pasting  + Enter (solo la primera vez).
 *   4. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO".
 *
 * QUÉ HACE (es seguro volver a ejecutarlo: lo que ya existe no se duplica)
 *   - Crea la lista "Areas" (Descripcion, Responsable, Icono, Orden, Enlace) y carga las 19 áreas de STEN.
 *     Las que no tienen Enlace se muestran como "Próximamente"; el enlace se agrega después en la lista.
 *   - Crea y publica la página  Areas.aspx.
 *   - Corrige en el Inicio la dirección del acceso rápido "Áreas".
 *
 *   Si ya habías ejecutado la versión anterior (áreas "[Ejemplo]"), esas se mandan a la papelera y se cargan las reales.
 */
(async () => {
  const SITE = 'https://stensa.sharepoint.com/sites/Intranet';
  const CREAR_EJEMPLOS = true;
  const PARCHAR_INICIO = true;

  // n = nombre, d = descripción, i = icono, r = responsable (opcional), e = enlace al sitio del área (opcional)
  // Sin enlace la tarjeta aparece como "Próximamente". Las descripciones son un punto de partida: edítalas en la lista.
  const AREAS = [
    { n: 'Comercial',          d: 'Ventas, ofertas y relación con clientes.',                         i: 'Grafica' },
    { n: 'Informática',        d: 'Soporte TI, infraestructura y sistemas de información.',          i: 'Chip' },
    { n: 'Logística',          d: 'Transporte, inventarios y almacenes.',                             i: 'Camion' },
    { n: 'Compras',            d: 'Proveedores, órdenes de compra y contratos.',                      i: 'Carrito' },
    { n: 'Finanzas',           d: 'Contabilidad, tesorería y presupuestos.',                          i: 'Moneda' },
    { n: 'Proyectos',          d: 'Seguimiento y entrega de los proyectos de la compañía.',          i: 'Tablero' },
    { n: 'Gestión producto',   d: 'Catálogo y ciclo de vida de los productos.',                       i: 'Caja' },
    { n: 'Industrialización',  d: 'Producción, fabricación y mejora de procesos industriales.',      i: 'Fabrica' },
    { n: 'I + D',              d: 'Investigación, desarrollo e innovación.',                          i: 'Matraz' },
    { n: 'DPO',                d: 'Protección de datos personales y cumplimiento.',                   i: 'Candado' },
    { n: 'Créditos y cobros',  d: 'Gestión de crédito a clientes y recuperación de cartera.',        i: 'Tarjeta' },
    { n: 'Recursos Humanos',   d: 'Selección, formación, bienestar y nómina.',                        i: 'Personas' },
    { n: 'Montajes',           d: 'Montaje e instalación de los sistemas en obra.',                   i: 'Grua' },
    { n: 'Seguridad',          d: 'Prevención de riesgos y seguridad en el trabajo.',                 i: 'Escudo' },
    { n: 'Calidad',            d: 'Gestión de calidad, auditorías y mejora continua.',                i: 'Check' },
    { n: 'Organización',       d: 'Procesos, estructura y organización de la empresa.',               i: 'Organigrama' },
    { n: 'Customer Service',   d: 'Atención y servicio al cliente.',                                  i: 'Auriculares' },
    { n: 'Marketing',          d: 'Marca, comunicación y campañas.',                                  i: 'Megafono' },
    { n: 'Planificación',      d: 'Planificación de producción y recursos.',                          i: 'Calendario' }
  ];
  const ICONOS = ['Edificio', 'Personas', 'Engranaje', 'Grafica', 'Moneda', 'Escudo', 'Chip', 'Check', 'Camion', 'Regla', 'Balanza', 'Carrito', 'Megafono',
    'Tablero', 'Caja', 'Fabrica', 'Matraz', 'Candado', 'Tarjeta', 'Grua', 'Organigrama', 'Auriculares', 'Calendario'];

  const WP = {
    areas:   '5e3f601e-f573-439d-a168-c9ac470984e4',
    accesos: '540f557d-acf4-4fea-b6bd-f62e55709e3f'
  };
  const URL_AREAS = '/sites/Intranet/SitePages/Areas.aspx';

  const log = (...a) => console.log('%c[Áreas]', 'color:#D70D17;font-weight:bold', ...a);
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

  // ---------- 1. Lista Areas ----------
  const existe = (await fetch(`${SITE}/_api/web/lists/getbytitle('Areas')?$select=Id`, { headers: NM })).ok;
  if (!existe) {
    await post('web/lists', { Title: 'Areas', BaseTemplate: 100, Description: 'Áreas de STEN y enlace al sitio de cada una' });
    await crearCampo('Areas', '<Field Type="Note" DisplayName="Descripcion" Name="Descripcion" StaticName="Descripcion" NumLines="3" RichText="FALSE" />');
    await crearCampo('Areas', '<Field Type="Text" DisplayName="Responsable" Name="Responsable" StaticName="Responsable" MaxLength="120" />');
    await crearCampo('Areas', '<Field Type="Choice" DisplayName="Icono" Name="Icono" StaticName="Icono" Format="Dropdown"><Default>Edificio</Default><CHOICES>' +
      ICONOS.map(c => `<CHOICE>${c}</CHOICE>`).join('') + '</CHOICES></Field>');
    await crearCampo('Areas', '<Field Type="Number" DisplayName="Orden" Name="Orden" StaticName="Orden" Decimals="0" />');
    await crearCampo('Areas', '<Field Type="URL" DisplayName="Enlace" Name="Enlace" StaticName="Enlace" Format="Hyperlink" />');
    log('Lista Areas creada.');
  } else {
    // Si la lista ya existía (versión anterior del script), se amplía la lista de íconos.
    try {
      await post(`web/lists/getbytitle('Areas')/fields/getbyinternalnameortitle('Icono')`,
        { __metadata: { type: 'SP.FieldChoice' }, Choices: { __metadata: { type: 'Collection(Edm.String)' }, results: ICONOS } }, VB, { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
    } catch (e) { log('No se pudo ampliar la lista de íconos (no es grave):', e.message.slice(0, 120)); }
  }

  if (CREAR_EJEMPLOS) {
    const items = (await get(`web/lists/getbytitle('Areas')/items?$select=Id,Title&$top=500`)).value;
    // Los elementos "[Ejemplo] ..." de la primera versión del script se mandan a la papelera.
    for (const it of items.filter(x => /^\[Ejemplo\]/.test(x.Title))) {
      await post(`web/lists/getbytitle('Areas')/items(${it.Id})/recycle`);
    }
    const existentes = items.map(x => x.Title.toLowerCase());
    let orden = 10, nuevas = 0;
    for (const a of AREAS) {
      if (existentes.indexOf(a.n.toLowerCase()) < 0) {
        const cuerpo = { Title: a.n, Descripcion: a.d, Icono: a.i || 'Edificio', Orden: orden };
        if (a.r) { cuerpo.Responsable = a.r; }
        if (a.e) { cuerpo.Enlace = { Description: a.n, Url: a.e }; }
        await post(`web/lists/getbytitle('Areas')/items`, cuerpo);
        nuevas++;
      }
      orden += 10;
    }
    log(`Áreas cargadas: ${nuevas} nuevas de ${AREAS.length}.`);
  }

  // ---------- 2. Página Areas.aspx ----------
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

  await crearPagina('Áreas', 'Areas.aspx', [
    control(1, 1, uuid(), WP.areas, 'Áreas', 'Sitios de cada área de STEN',
      { nombreLista: 'Areas', titulo: 'Áreas', textoIntro: 'Cada área tiene su propio sitio con sus documentos, noticias y equipo.' })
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
        if (d && d.id === WP.accesos && d.properties && d.properties.urlAreas !== URL_AREAS) { d.properties.urlAreas = URL_AREAS; cambios++; }
      });
      if (cambios) {
        try { await post(`sitepages/pages(${it.Id})/checkoutpage`, undefined, VB); } catch (e) { log('checkoutpage:', e.message); }
        await guardarYPublicar(it.Id, 'Inicio', ctrls);
        log('Inicio actualizado: el acceso rápido "Áreas" ya apunta a la página nueva.');
      }
    } catch (e) { log('No se pudo ajustar el Inicio (no es grave, se puede hacer a mano):', e.message); }
  }

  log('LISTO ✅  ' + SITE + '/SitePages/Areas.aspx');
})().catch(e => console.error('[Áreas] ERROR:', e));
