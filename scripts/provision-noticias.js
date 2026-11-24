/*
 * Aprovisionamiento de la sección Noticias del Intranet de STEN.
 *
 * CÓMO USARLO
 *   1. Primero: compilar (npm run build) y subir el .sppkg nuevo al catálogo de aplicaciones.
 *   2. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx en el navegador.
 *   3. F12 -> pestaña "Consola" -> escribir  allow pasting  + Enter (solo la primera vez).
 *   4. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO" y muestra las direcciones.
 *
 * QUÉ HACE (es seguro volver a ejecutarlo: lo que ya existe no se toca ni se duplica)
 *   - Crea la lista "Noticias" (Resumen, Contenido, Imagen, Categoria) y 4 noticias de ejemplo.
 *   - Crea la lista "AvisosUrgentes" (FechaVencimiento, Severidad), sin avisos cargados.
 *   - Crea y publica las páginas  Noticias.aspx  y  Noticia.aspx  (detalle).
 *   - Corrige en el Inicio dos ajustes de los webparts de noticias (columna de imagen y enlaces).
 */
(async () => {
  const SITE = 'https://stensa.sharepoint.com/sites/Intranet';
  const CREAR_EJEMPLOS = true;   // pon false si no quieres las 4 noticias "[Ejemplo]"
  const PARCHAR_INICIO = true;   // pon false para no tocar la página de Inicio

  const WP = {
    noticias: '29e1d256-e11c-4fd5-88dc-331078781632',
    detalle:  '3247eb27-3b01-4e11-b384-208ea34c79ee',
    avisos:   '4b58d6dc-b8f7-4180-a50a-67b3459ab968',
    hero:     'a79aee99-9724-4681-8467-fadd396492f1'
  };
  const URL_NOTICIAS = '/sites/Intranet/SitePages/Noticias.aspx';
  const URL_DETALLE  = '/sites/Intranet/SitePages/Noticia.aspx';

  const log = (...a) => console.log('%c[Noticias]', 'color:#D70D17;font-weight:bold', ...a);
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
  async function existeLista(titulo) {
    const r = await fetch(`${SITE}/_api/web/lists/getbytitle('${titulo}')?$select=Id`, { headers: NM });
    return r.ok;
  }
  async function crearCampo(lista, xml) {
    await post(`web/lists/getbytitle('${lista}')/fields/createfieldasxml`,
      { parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, SchemaXml: xml, Options: 24 } }, VB);
  }

  // ---------- 1. Lista Noticias ----------
  let listaNoticiasNueva = false;
  if (await existeLista('Noticias')) {
    log('La lista Noticias ya existe: no se modifica.');
  } else {
    await post('web/lists', { Title: 'Noticias', BaseTemplate: 100, Description: 'Noticias del Intranet de STEN' });
    await crearCampo('Noticias', '<Field Type="Note" DisplayName="Resumen" Name="Resumen" StaticName="Resumen" NumLines="4" RichText="FALSE" Required="TRUE" />');
    await crearCampo('Noticias', '<Field Type="Note" DisplayName="Contenido" Name="Contenido" StaticName="Contenido" NumLines="12" RichText="TRUE" RichTextMode="FullHtml" />');
    await crearCampo('Noticias', '<Field Type="URL" DisplayName="Imagen" Name="Imagen" StaticName="Imagen" Format="Image" />');
    await crearCampo('Noticias', '<Field Type="Choice" DisplayName="Categoria" Name="Categoria" StaticName="Categoria" Format="Dropdown"><Default>Corporativo</Default><CHOICES><CHOICE>Corporativo</CHOICE><CHOICE>Recursos Humanos</CHOICE><CHOICE>HSE</CHOICE><CHOICE>Operaciones</CHOICE><CHOICE>Eventos</CHOICE></CHOICES></Field>');
    listaNoticiasNueva = true;
    log('Lista Noticias creada.');
  }

  if (listaNoticiasNueva && CREAR_EJEMPLOS) {
    // Se crean de la más antigua a la más nueva: la última creada aparece como destacada.
    const ejemplos = [
      { t: '[Ejemplo] Cierre de mes: calendario de operaciones', c: 'Operaciones',
        r: 'Consulta las fechas clave del cierre mensual y los responsables de cada entrega.',
        h: '<p>Este es un texto de ejemplo para la noticia de operaciones. Reemplázalo por el contenido real.</p>' },
      { t: '[Ejemplo] Nuevo programa de formación para equipos', c: 'Recursos Humanos',
        r: 'Abrimos inscripciones al programa de formación interna para el segundo semestre.',
        h: '<p>Texto de ejemplo. Aquí puedes incluir fechas, modalidades y el enlace de inscripción.</p>' },
      { t: '[Ejemplo] Jornada de seguridad y salud en el trabajo', c: 'HSE',
        r: 'Participa en la jornada de HSE: buenas prácticas, simulacros y reconocimientos.',
        h: '<p>Texto de ejemplo para la jornada de seguridad. Puedes usar <strong>negritas</strong>, listas e imágenes.</p>' },
      { t: '[Ejemplo] Bienvenidos al nuevo Intranet de STEN', c: 'Corporativo',
        r: 'Estrenamos un espacio único para noticias, aplicaciones y directorio de todo el equipo.',
        h: '<p>Este es un texto de ejemplo. Edita o elimina estas noticias desde la lista <em>Noticias</em>.</p>' }
    ];
    for (const e of ejemplos) {
      await post(`web/lists/getbytitle('Noticias')/items`, { Title: e.t, Resumen: e.r, Contenido: e.h, Categoria: e.c });
    }
    log('Noticias de ejemplo creadas (' + ejemplos.length + ').');
  }

  // ---------- 2. Lista AvisosUrgentes ----------
  if (await existeLista('AvisosUrgentes')) {
    log('La lista AvisosUrgentes ya existe: no se modifica.');
  } else {
    await post('web/lists', { Title: 'AvisosUrgentes', BaseTemplate: 100, Description: 'Comunicados cortos con fecha de vencimiento' });
    await crearCampo('AvisosUrgentes', '<Field Type="DateTime" DisplayName="FechaVencimiento" Name="FechaVencimiento" StaticName="FechaVencimiento" Format="DateTime" Required="TRUE" />');
    await crearCampo('AvisosUrgentes', '<Field Type="Choice" DisplayName="Severidad" Name="Severidad" StaticName="Severidad" Format="Dropdown"><Default>Urgente</Default><CHOICES><CHOICE>Urgente</CHOICE><CHOICE>Advertencia</CHOICE><CHOICE>Info</CHOICE></CHOICES></Field>');
    log('Lista AvisosUrgentes creada (sin avisos: no se muestra nada hasta que agregues uno).');
  }

  // ---------- 3. Páginas ----------
  // La API de Páginas modernas recibe el contenido como una lista (JSON) de controles.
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

  // SharePoint le pone al borrador un nombre aleatorio (ej. c4vwp59k.aspx); aquí se renombra al definitivo.
  async function asegurarNombre(id, archivo) {
    const it = await get(`web/lists/getbytitle('Páginas del sitio')/items(${id})?$select=FileLeafRef`);
    if (it.FileLeafRef === archivo) { return; }
    const dir = '/sites/Intranet/SitePages/';
    await post(`web/getfilebyserverrelativeurl('${dir}${it.FileLeafRef}')/moveto(newurl='${dir}${archivo}',flags=1)`);
    log(`Página renombrada: ${it.FileLeafRef} -> ${archivo}`);
  }

  async function crearPagina(titulo, archivo, controles) {
    // ¿Ya existe (publicada, o un borrador vacío de un intento anterior)?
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

  const z1 = uuid(), z2 = uuid();
  await crearPagina('Noticias', 'Noticias.aspx', [
    control(1, 1, z1, WP.avisos, 'Avisos urgentes', 'Banners cortos de comunicados con fecha de vencimiento', { nombreLista: 'AvisosUrgentes' }),
    control(2, 1, z2, WP.noticias, 'Noticias', 'Noticias', { nombreLista: 'Noticias', cantidad: '3', mostrarVerTodas: false,
      urlPaginaNoticias: URL_NOTICIAS, urlPaginaDetalle: URL_DETALLE, modo: 'pagina', columnaImagen: 'Imagen', columnaCategoria: 'Categoria' })
  ]);
  await crearPagina('Noticia', 'Noticia.aspx', [
    control(1, 1, uuid(), WP.detalle, 'Noticia (detalle)', 'Muestra una noticia completa', { nombreLista: 'Noticias', urlPaginaNoticias: URL_NOTICIAS,
      columnaImagen: 'Imagen', columnaCategoria: 'Categoria', columnaContenido: 'Contenido' })
  ]);

  // ---------- 4. Ajustes en el Inicio ----------
  if (PARCHAR_INICIO) {
    try {
      const it = (await get(`web/lists/getbytitle('Páginas del sitio')/items?$filter=FileLeafRef eq 'TopicHome.aspx'&$select=Id`)).value[0];
      const pg = await get(`sitepages/pages(${it.Id})?$select=CanvasContent1`);
      const ctrls = JSON.parse(pg.CanvasContent1);
      let cambios = 0;
      ctrls.forEach(c => {
        const d = c.webPartData;
        if (!d) { return; }
        if (d.id === WP.noticias) {
          d.properties.columnaImagen = 'Imagen'; d.properties.urlPaginaDetalle = URL_DETALLE; d.properties.urlPaginaNoticias = URL_NOTICIAS; cambios++;
        } else if (d.id === WP.hero) {
          d.properties.urlPaginaNoticias = URL_NOTICIAS; d.properties.urlPaginaDetalle = URL_DETALLE; d.properties.columnaImagen = 'Imagen'; cambios++;
        }
      });
      if (cambios) {
        try { await post(`sitepages/pages(${it.Id})/checkoutpage`, undefined, VB); } catch (e) { log('checkoutpage:', e.message); }
        await guardarYPublicar(it.Id, 'Inicio', ctrls);
        log(`Inicio actualizado (${cambios} webparts). Si algo no te gusta: Inicio -> Historial de versiones -> Restaurar.`);
      }
    } catch (e) { log('No se pudo ajustar el Inicio (no es grave, se puede hacer a mano):', e.message); }
  }

  log('LISTO ✅  Noticias: ' + SITE + '/SitePages/Noticias.aspx   |   Detalle: ' + SITE + '/SitePages/Noticia.aspx');
})().catch(e => console.error('[Noticias] ERROR:', e));
