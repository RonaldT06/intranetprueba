/*
 * Aprovisionamiento del sitio CUSTOMER SERVICE COLOMBIA: un SITIO APARTE (colección de sitios propia, privada)
 *   https://stensa.sharepoint.com/sites/CustomerServiceColombia
 *
 * ANTES (una sola vez)
 *   1. Compilar (npm run build) y subir mi-webpart.sppkg (1.0.0.13) al catálogo de aplicaciones del TENANT:
 *        https://stensa.sharepoint.com/sites/appcatalog  -> "Aplicaciones para SharePoint" -> arrastrar el .sppkg (Reemplazar si ya está)
 *      En el cuadro "¿Confía en…?" marcar  "Hacer que esta solución esté disponible para todos los sitios de la organización"  y pulsar Implementar.
 *      (Así los webparts y el menú rojo funcionan en el sitio nuevo sin instalar nada en él.)
 *      Sube también el MISMO .sppkg 1.0.0.13 al catálogo del Intranet, para que ambos catálogos tengan la misma versión.
 *
 * CÓMO USARLO
 *   2. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx  (con tu cuenta de propietario).
 *   3. F12 -> pestaña "Consola" -> escribir  allow pasting  + Enter (solo la primera vez).
 *   4. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO".
 *
 * QUÉ HACE (es seguro volver a ejecutarlo: lo que ya existe no se duplica)
 *   - Crea el sitio de comunicación /sites/CustomerServiceColombia, PRIVADO (quien ejecuta el script queda como propietario;
 *     nadie más lo ve hasta que lo agregues). Si rellenas MIEMBROS, agrega a esas personas como miembros.
 *   - Deja una biblioteca "Documentos" lista para que subas tus dos carpetas.
 *   - Crea la lista "AplicacionesSTEN" con Outlook, Teams, OneDrive, SIC4 y Zoho Sign.
 *   - Registra el menú rojo y el pie de página en el sitio (el buzón de sugerencias NO: guarda en una lista del Intranet).
 *   - Pone la portada (introducción + accesos) en Home.aspx y crea Documentos.aspx y Aplicaciones.aspx.
 */
(async () => {
  const ORIGEN = 'https://stensa.sharepoint.com';
  const SITE = ORIGEN + '/sites/Intranet';     // solo se usa para obtener permiso (digest) y crear el sitio
  const SUB_NOMBRE = 'CustomerServiceColombia';
  const TITULO_SITIO = 'Customer Service Colombia';
  const DESCRIPCION = 'Espacio de trabajo del equipo de Administración Comercial de STEN Colombia';
  const IDIOMA = 3082;                // 3082 = español (España); da nombres como "Documentos" y "Páginas del sitio"
  // Correos de las personas que deben ver el sitio como MIEMBROS (pueden editar documentos). Ej.: ['ana@stenformwork.com', 'luis@stenformwork.com']
  const MIEMBROS = [];

  const SUB = `${ORIGEN}/sites/${SUB_NOMBRE}`;
  const SUBREL = `/sites/${SUB_NOMBRE}`;
  const BIBLIOTECA = 'Documentos';
  const LISTA = 'AplicacionesSTEN';
  const GRUPOS = ['Aplicaciones de uso general', 'Aplicaciones Comerciales'];
  // n = nombre, g = grupo, e = enlace, d = descripción (opcional), o = orden dentro del grupo
  const APPS = [
    { n: 'Outlook',   g: 'Aplicaciones de uso general', e: 'https://outlook.office.com/mail/', d: 'Correo y calendario', o: 10 },
    { n: 'Teams',     g: 'Aplicaciones de uso general', e: 'https://teams.microsoft.com/', d: 'Chat, reuniones y equipos', o: 20 },
    { n: 'OneDrive',  g: 'Aplicaciones de uso general', e: 'https://office.com/onedrive', d: 'Tus archivos en la nube', o: 30 },
    { n: 'SIC4',      g: 'Aplicaciones Comerciales',    e: 'https://sic4.sten.es', d: '', o: 10 },
    { n: 'Zoho Sign', g: 'Aplicaciones Comerciales',    e: 'https://sign.zoho.eu', d: 'Firma electrónica de documentos', o: 20 }
  ];
  const EXTENSIONES = [
    { nombre: 'StenHeader', id: '7e209bf1-25e9-4ed3-9442-9eaf97464423' },
    { nombre: 'StenFooter', id: '746622ec-0f35-4dae-aff1-669cdae4ec2d' }
  ];
  const WP = {
    portada: '906c03a3-978d-4bc7-b812-1f88426c5f9b',
    documentos: 'fc563284-0d54-4b58-bcb0-745f8679357f',
    aplicaciones: '97e469eb-8b38-46a9-be28-782a7e4a2c99'
  };

  const log = (...a) => console.log('%c[CustomerService Colombia]', 'color:#D70D17;font-weight:bold', ...a);
  const NM = { 'Accept': 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata' };
  const VB = { 'Accept': 'application/json;odata=verbose',    'Content-Type': 'application/json;odata=verbose' };
  const espera = ms => new Promise(r => setTimeout(r, ms));

  let BASE = SITE;      // sitio sobre el que trabajan get/post (primero la raíz del tenant, luego el sitio nuevo)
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
  async function crearCampo(lista, xml) {
    await post(`web/lists/getbytitle('${lista}')/fields/createfieldasxml`,
      { parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, SchemaXml: xml, Options: 24 } }, VB);
  }
  const existeSub = async () => (await fetch(`${SUB}/_api/web?$select=Id`, { headers: NM })).ok;   // 404 = aún no existe

  // ---------- 1. Sitio ----------
  await nuevoDigest();
  if (!(await existeSub())) {
    BASE = ORIGEN;
    await nuevoDigest();
    let r;
    try {
      r = await post('SPSiteManager/create', { request: { Title: TITULO_SITIO, Url: SUB, Description: DESCRIPCION, Lcid: IDIOMA,
        ShareByEmailEnabled: false, WebTemplate: 'SITEPAGEPUBLISHING#0' } });
    } catch (e) {
      throw new Error('No se pudo crear el sitio con el script (' + e.message.slice(0, 220) + '). Créalo a mano: en https://stensa.sharepoint.com/_layouts/15/sharepoint.aspx -> "+ Crear sitio" -> "Sitio de comunicación" -> '
        + 'plantilla en blanco, nombre "' + TITULO_SITIO + '", dirección "' + SUB_NOMBRE + '", idioma español, y vuelve a pegar este script.');
    }
    log('Solicitud de creación enviada (estado ' + r.SiteStatus + ').');
    if (r.SiteStatus === 3) { throw new Error('SharePoint no pudo crear el sitio. Créalo a mano (ver arriba) y vuelve a pegar el script.'); }
    for (let i = 0; i < 60 && !(await existeSub()); i++) { await espera(3000); }
    if (!(await existeSub())) { throw new Error('El sitio aún no está listo. Espera un minuto y vuelve a pegar el script.'); }
    log('Sitio creado.');
  } else {
    log('El sitio ya existe.');
  }

  BASE = SUB;
  await nuevoDigest();
  const web = await get('web?$select=Title,Url,Language,HasUniqueRoleAssignments');
  log(`Trabajando en: ${web.Title} (${web.Url})`);

  // ---------- 2. Miembros ----------
  if (MIEMBROS.length) {
    const grupo = await get('web/associatedmembergroup?$select=Id,Title');
    for (const correo of MIEMBROS) {
      try {
        const u = await post('web/ensureuser', { logonName: `i:0#.f|membership|${correo}` });
        await post(`web/sitegroups/getbyid(${grupo.Id})/users`, { __metadata: { type: 'SP.User' }, LoginName: u.LoginName }, VB);
        log('Miembro agregado: ' + correo);
      } catch (e) { log('No se pudo agregar a ' + correo + ':', e.message.slice(0, 160)); }
    }
  }

  // ---------- 3. Biblioteca Documentos ----------
  const bibliotecas = (await get("web/lists?$filter=BaseTemplate eq 101 and Hidden eq false&$select=Title,Id,RootFolder/ServerRelativeUrl&$expand=RootFolder&$top=50")).value;
  let doc = bibliotecas.filter(b => b.Title === BIBLIOTECA)[0];
  if (!doc) {
    const porDefecto = bibliotecas.filter(b => /\/(Shared Documents|Documentos compartidos)$/i.test((b.RootFolder || {}).ServerRelativeUrl || ''))[0];
    if (porDefecto) {
      await post(`web/lists(guid'${porDefecto.Id}')`, { __metadata: { type: 'SP.List' }, Title: BIBLIOTECA }, VB, { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
      log(`Biblioteca "${porDefecto.Title}" renombrada a "${BIBLIOTECA}".`);
    } else {
      await post('web/lists', { Title: BIBLIOTECA, BaseTemplate: 101, Description: 'Documentos del equipo de Customer Service Colombia', OnQuickLaunch: true });
      log(`Biblioteca "${BIBLIOTECA}" creada.`);
    }
  }
  const rutaBiblioteca = (await get(`web/lists/getbytitle('${BIBLIOTECA}')/rootfolder?$select=ServerRelativeUrl`)).ServerRelativeUrl;
  log('Biblioteca lista: ' + rutaBiblioteca);

  // ---------- 4. Lista de aplicaciones ----------
  const existeLista = (await fetch(`${SUB}/_api/web/lists/getbytitle('${LISTA}')?$select=Id`, { headers: NM })).ok;
  if (!existeLista) {
    await post('web/lists', { Title: LISTA, BaseTemplate: 100, Description: 'Aplicaciones del equipo agrupadas por tipo' });
    await crearCampo(LISTA, '<Field Type="Choice" DisplayName="Grupo" Name="Grupo" StaticName="Grupo" Format="Dropdown"><CHOICES>' +
      GRUPOS.map(c => `<CHOICE>${c}</CHOICE>`).join('') + '</CHOICES></Field>');
    await crearCampo(LISTA, '<Field Type="URL" DisplayName="Enlace" Name="Enlace" StaticName="Enlace" Format="Hyperlink" />');
    await crearCampo(LISTA, '<Field Type="Note" DisplayName="Descripcion" Name="Descripcion" StaticName="Descripcion" NumLines="3" RichText="FALSE" />');
    await crearCampo(LISTA, '<Field Type="URL" DisplayName="Logo" Name="Logo" StaticName="Logo" Format="Image" />');
    await crearCampo(LISTA, '<Field Type="Number" DisplayName="Orden" Name="Orden" StaticName="Orden" Decimals="0" />');
    log('Lista ' + LISTA + ' creada.');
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

  // ---------- 5. Menú rojo y pie en el subsitio ----------
  const acciones = (await get('web/usercustomactions?$select=Id,ClientSideComponentId')).value.map(a => (a.ClientSideComponentId || '').toLowerCase());
  for (const ext of EXTENSIONES) {
    if (acciones.indexOf(ext.id) >= 0) { log(ext.nombre + ' ya estaba registrado.'); continue; }
    try {
      await post('web/usercustomactions', { Title: ext.nombre, Name: ext.nombre, Location: 'ClientSideExtension.ApplicationCustomizer',
        ClientSideComponentId: ext.id, ClientSideComponentProperties: '{}' });
      log(ext.nombre + ' registrado.');
    } catch (e) { log('No se pudo registrar ' + ext.nombre + ':', e.message.slice(0, 200)); }
  }

  // ---------- 6. Páginas ----------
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
  const LISTA_PAGINAS = `web/GetList('${SUBREL}/SitePages')`;

  async function guardarYPublicar(id, titulo, controles) {
    const cuerpo = { __metadata: { type: 'SP.Publishing.SitePage' }, Title: titulo, CanvasContent1: JSON.stringify(controles) };
    try { await post(`sitepages/pages(${id})/savepage`, cuerpo, VB, { 'IF-MATCH': '*' }); }
    catch (e1) {
      log('savepage falló, probando savepageasdraft...', e1.message.slice(0, 160));
      await post(`sitepages/pages(${id})/savepageasdraft`, cuerpo, VB, { 'IF-MATCH': '*' });
    }
    await post(`sitepages/pages(${id})/publish`, undefined, VB);
  }
  async function asegurarNombre(id, archivo) {
    const it = await get(`${LISTA_PAGINAS}/items(${id})?$select=FileLeafRef`);
    if (it.FileLeafRef === archivo) { return; }
    const dir = SUBREL + '/SitePages/';
    await post(`web/getfilebyserverrelativeurl('${dir}${it.FileLeafRef}')/moveto(newurl='${dir}${archivo}',flags=1)`);
    log(`Página renombrada: ${it.FileLeafRef} -> ${archivo}`);
  }
  async function crearPagina(titulo, archivo, controles) {
    const ya = await get(`${LISTA_PAGINAS}/items?$filter=FileLeafRef eq '${archivo}' or Title eq '${titulo}'&$select=Id,Title`);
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
    control(1, 1, uuid(), WP.documentos, 'Documentos por carpetas', 'Carpetas y archivos del equipo',
      { nombreBiblioteca: BIBLIOTECA, carpetaInicial: '', titulo: 'Documentos', textoIntro: 'Las carpetas y archivos del equipo, tal como están organizados.' })
  ]);
  await crearPagina('Aplicaciones', 'Aplicaciones.aspx', [
    control(1, 1, uuid(), WP.aplicaciones, 'Aplicaciones', 'Aplicaciones del equipo',
      { nombreLista: LISTA, titulo: 'Aplicaciones', textoIntro: 'Las herramientas que usa el equipo, a un clic.' })
  ]);

  // Home.aspx: se reemplaza su contenido de ejemplo por la portada.
  try {
    const home = (await get(`${LISTA_PAGINAS}/items?$filter=FileLeafRef eq 'Home.aspx'&$select=Id`)).value[0];
    if (!home) { throw new Error('No se encontró Home.aspx'); }
    const pg = await get(`sitepages/pages(${home.Id})?$select=CanvasContent1`);
    if ((pg.CanvasContent1 || '').indexOf(WP.portada) !== -1) {
      log('Home.aspx ya tiene la portada.');
    } else {
      try { await post(`sitepages/pages(${home.Id})/checkoutpage`, undefined, VB); } catch (e) { log('checkoutpage:', e.message.slice(0, 120)); }
      await guardarYPublicar(home.Id, 'Inicio', [
        control(1, 1, uuid(), WP.portada, 'Portada de sitio de área', 'Portada con introducción',
          { etiqueta: 'Intranet STEN', titulo: TITULO_SITIO,
            subtitulo: 'Administración Comercial: documentos y aplicaciones del equipo, en un solo lugar.',
            textoBoton: 'Ver documentos', urlBoton: '', urlDocumentos: '', urlAplicaciones: '',
            introTitulo: 'Introducción',
            introTexto: 'Bienvenido al espacio de trabajo del equipo de Administración Comercial de STEN Colombia.\n\nAquí encontrarás los documentos de consulta del área y las aplicaciones que usamos a diario.' }),
        ajustes
      ]);
      log('Home.aspx actualizado con la portada.');
    }
  } catch (e) { log('No se pudo preparar Home.aspx (puedes poner el webpart "Portada de sitio de área" a mano):', e.message.slice(0, 200)); }

  const grupos = await get('web/sitegroups?$select=Title');
  log('Grupos del sitio: ' + grupos.value.map(g => g.Title).join(' | '));
  log('LISTO ✅  Abre: ' + SUB + '/SitePages/Home.aspx   (Documentos: ' + SUB + '/SitePages/Documentos.aspx)');
  log('Siguiente paso: arrastra tus dos carpetas a la biblioteca: ' + SUB + '/' + rutaBiblioteca.split('/').pop());
})().catch(e => console.error('[CustomerService Colombia] ERROR:', e));
