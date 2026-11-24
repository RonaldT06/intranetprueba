/*
 * PLANTILLA DE SITIO DE ÁREA (una sola página: Información · Documentos · Aplicaciones)
 * Ejemplo ya configurado: INFORMÁTICA, como SUBSITIO del Intranet (privado, con permisos propios):
 *   https://stensa.sharepoint.com/sites/Intranet/Informatica
 * (Con UBICACION = 'sitio' crea en cambio un sitio aparte en /sites/<slug>; ese caso exige subir el paquete al catálogo del tenant.)
 *
 * PARA OTRA ÁREA: copia este archivo, cambia SOLO el bloque "DATOS DEL ÁREA" (nombre, dirección, textos, aplicaciones,
 * equipo, miembros) y pégalo igual. Todo lo demás (diseño, menú, listas, páginas) sale solo y es idéntico en todas las áreas.
 *
 * ANTES
 *   Subsitio (lo normal): basta con que el paquete mi-webpart.sppkg (1.0.0.24 o superior) esté implementado en el catálogo del Intranet
 *   (npm run build -> subir a "Aplicaciones para SharePoint" del Intranet -> Implementar). Los subsitios lo ven solos.
 *   Sitio aparte (UBICACION = 'sitio'): además subir el paquete al catálogo del TENANT, "disponible para todos los sitios":
 *        https://stensa.sharepoint.com/sites/appcatalog  -> "Aplicaciones para SharePoint" -> arrastrar el .sppkg (Reemplazar si ya está)
 *      En el cuadro "¿Confía en…?" marcar  "Hacer que esta solución esté disponible para todos los sitios de la organización"  y pulsar Implementar.
 *      Sube también el MISMO .sppkg al catálogo del Intranet para que ambos tengan la misma versión.
 *
 * CÓMO USARLO
 *   2. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx  (con tu cuenta de propietario).
 *   3. F12 -> pestaña "Consola" -> escribir  allow pasting  + Enter (solo la primera vez).
 *   4. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO".
 *
 * QUÉ HACE (es seguro volver a ejecutarlo: lo que ya existe no se duplica)
 *   - Crea el subsitio (o sitio) PRIVADO: permisos propios, quien ejecuta queda como propietario; nadie más lo ve hasta que lo agregues.
 *     Si rellenas MIEMBROS, agrega a esas personas como miembros (pueden editar documentos, aplicaciones y equipo).
 *   - Biblioteca "Documentos" lista; lista "AplicacionesSTEN" con las aplicaciones; lista "EquipoArea" con el equipo.
 *   - Registra el menú rojo (en modo "una sola página": Información · Documentos · Aplicaciones · ← Intranet) y el pie.
 *   - Pone en Home.aspx, una debajo de otra: Información de área + Documentos + Aplicaciones.
 *     (Si ya existe y quieres volver a generarla con los textos de aquí, pon REHACER_PAGINA = true.)
 */
(async () => {
  // ================= 👇 DATOS DEL ÁREA (lo único que se cambia para otra área) 👇 =================
  const AREA = {
    slug: 'Informatica',                    // dirección: /sites/Intranet/<slug>  (sin espacios ni tildes)
    titulo: 'Informática',                  // nombre visible
    descripcion: 'Espacio de trabajo del área de Informática de STEN',
    subtitulo: 'Soporte, infraestructura y sistemas de STEN: todo lo que necesitas del área en un solo lugar.',
    introTitulo: 'Presentación',
    introTexto: 'El área de Informática se encarga de la infraestructura tecnológica, los sistemas y el soporte a todas las áreas de STEN.\n\n'
      + 'Aquí encontrarás los documentos de consulta del área, las aplicaciones que usamos a diario y las personas a quienes puedes acudir.',
    equipoTitulo: 'Equipo',
    // EQUIPO DESDE EL AD (recomendado): si pones jefeRaiz o departamentos, el equipo sale solo del AD de Microsoft 365 con dos pestañas
    // (Organigrama y Personas con banderas y filtro por país) y la lista «EquipoArea» deja de mostrarse.
    //   jefeRaiz      = correo del responsable del área: trae a todos los que cuelgan de él (reportes directos e indirectos)
    //   departamentos = palabras del campo Departamento del perfil, separadas por coma (ej. 'comercial, commercial, handlowy'); se unen a lo anterior
    // Si ambos quedan vacíos se usa la lista «EquipoArea» de abajo (equipo escrito a mano).
    equipoAD: { jefeRaiz: '', departamentos: '', arbolEnPersonas: true },  // arbolEnPersonas: false = la pestaña Personas usa solo los departamentos
    equipoIntro: 'Las personas del área y cómo contactarlas.',
    docsIntro: 'Las carpetas y archivos del área, tal como están organizados.',
    appsIntro: 'Las herramientas del área, a un clic.',
    // Correos de quienes deben ver el sitio como MIEMBROS. Ej.: ['ana@stenformwork.com', 'luis@stenformwork.com']
    miembros: [],
    grupos: ['Aplicaciones de uso general', 'Administración de TI'],
    // n = nombre, g = grupo, e = enlace, d = descripción (opcional), o = orden dentro del grupo
    apps: [
      { n: 'Outlook',  g: 'Aplicaciones de uso general', e: 'https://outlook.office.com/mail/', d: 'Correo y calendario', o: 10 },
      { n: 'Teams',    g: 'Aplicaciones de uso general', e: 'https://teams.microsoft.com/', d: 'Chat, reuniones y equipos', o: 20 },
      { n: 'OneDrive', g: 'Aplicaciones de uso general', e: 'https://office.com/onedrive', d: 'Tus archivos en la nube', o: 30 },
      { n: 'Centro de administración de Microsoft 365', g: 'Administración de TI', e: 'https://admin.microsoft.com', d: 'Usuarios, licencias y servicios', o: 10 }
    ],
    // n = nombre, c = cargo, m = correo (con él se usa su foto de Microsoft 365), t = teléfono (opcional), o = orden
    equipo: [
      { n: '[Ejemplo] Nombre Apellido', c: 'Jefe de Informática', m: '', t: '', o: 10 }
    ]
  };
  const REHACER_PAGINA = false;
  const UBICACION = 'subsitio';             // 'subsitio' = dentro del Intranet (recomendado)  |  'sitio' = sitio aparte en /sites/<slug>
  // ================= 👆 FIN DE LOS DATOS DEL ÁREA 👆 =================

  const ORIGEN = 'https://stensa.sharepoint.com';
  const SITE = ORIGEN + '/sites/Intranet';     // solo se usa para obtener permiso (digest) y crear el sitio
  const IDIOMA = 3082;                          // 3082 = español (España); da nombres como "Documentos" y "Páginas del sitio"
  const ES_SUBSITIO = UBICACION !== 'sitio';
  const SUBREL = ES_SUBSITIO ? `/sites/Intranet/${AREA.slug}` : `/sites/${AREA.slug}`;
  const SUB = `${ORIGEN}${SUBREL}`;
  const BIBLIOTECA = 'Documentos';
  const LISTA = 'AplicacionesSTEN';
  const LISTA_EQUIPO = 'EquipoArea';
  const USA_EQUIPO_AD = !!((AREA.equipoAD.jefeRaiz || '').trim() || (AREA.equipoAD.departamentos || '').trim());
  const EXTENSIONES = [
    { nombre: 'StenHeader', id: '7e209bf1-25e9-4ed3-9442-9eaf97464423', props: USA_EQUIPO_AD ? '{"modo":"pagina","equipo":true}' : '{"modo":"pagina"}' },
    { nombre: 'StenFooter', id: '746622ec-0f35-4dae-aff1-669cdae4ec2d', props: '{}' }
  ];
  const WP = {
    informacion: 'c4c52f7d-c188-455b-831f-cef5175b3b1d',
    documentos: 'c1b7a3d2-6f4e-4a58-9d1c-2e8b5a7f90d3',
    aplicaciones: '97e469eb-8b38-46a9-be28-782a7e4a2c99',
    equipoArea: '5d9a2f41-7c3b-4e86-b1a0-3f6e8c2d9b74'
  };

  const log = (...a) => console.log('%c[Sitio ' + AREA.titulo + ']', 'color:#D70D17;font-weight:bold', ...a);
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
  // Crea solo las columnas que falten (repetible aunque una ejecución anterior se haya cortado a medias)
  async function asegurarCampos(lista, defs) {
    const ya = (await get(`web/lists/getbytitle('${lista}')/fields?$select=InternalName`)).value.map(f => f.InternalName);
    for (const d of defs) {
      if (ya.indexOf(d[0]) >= 0) { continue; }
      try { await crearCampo(lista, d[1]); }
      catch (e1) { await nuevoDigest(); await espera(1500); await crearCampo(lista, d[1]); }   // un reintento con permiso nuevo
      log('Columna ' + d[0] + ' creada en ' + lista + '.');
    }
  }
  const existeSub = async () => (await fetch(`${SUB}/_api/web?$select=Id`, { headers: NM })).ok;   // 404 = aún no existe
  const existeLista = async (t) => (await fetch(`${SUB}/_api/web/lists/getbytitle('${t}')?$select=Id`, { headers: NM })).ok;

  // ---------- 1. Sitio ----------
  await nuevoDigest();
  if (!(await existeSub()) && ES_SUBSITIO) {
    // Subsitio dentro del Intranet (BASE = Intranet); permisos propios para que solo lo vea quien se agregue
    try {
      await post('web/webinfos/add', { parameters: { __metadata: { type: 'SP.WebInfoCreationInformation' }, Url: AREA.slug, Title: AREA.titulo,
        Description: AREA.descripcion, Language: IDIOMA, WebTemplate: 'SITEPAGEPUBLISHING#0', UseUniquePermissions: true } }, VB);
    } catch (e) {
      throw new Error('No se pudo crear el subsitio con el script (' + e.message.slice(0, 220) + '). Créalo a mano: en https://stensa.sharepoint.com/sites/Intranet/_layouts/15/viewlsts.aspx -> "Contenido del sitio" -> "Nuevo" -> "Subsitio" (o ' +
        'https://stensa.sharepoint.com/sites/Intranet/_layouts/15/newsbweb.aspx): título "' + AREA.titulo + '", dirección "' + AREA.slug + '", idioma español, plantilla "Sitio de comunicación" en blanco, '
        + 'permisos ÚNICOS, y vuelve a pegar este script.');
    }
    for (let i = 0; i < 40 && !(await existeSub()); i++) { await espera(3000); }
    if (!(await existeSub())) { throw new Error('El subsitio aún no está listo. Espera un minuto y vuelve a pegar el script.'); }
    log('Subsitio creado.');
  } else if (!(await existeSub())) {
    BASE = ORIGEN;
    await nuevoDigest();
    let r;
    try {
      r = await post('SPSiteManager/create', { request: { Title: AREA.titulo, Url: SUB, Description: AREA.descripcion, Lcid: IDIOMA,
        ShareByEmailEnabled: false, WebTemplate: 'SITEPAGEPUBLISHING#0' } });
    } catch (e) {
      throw new Error('No se pudo crear el sitio con el script (' + e.message.slice(0, 220) + '). Créalo a mano: en https://stensa.sharepoint.com/_layouts/15/sharepoint.aspx -> "+ Crear sitio" -> "Sitio de comunicación" -> '
        + 'plantilla en blanco, nombre "' + AREA.titulo + '", dirección "' + AREA.slug + '", idioma español, y vuelve a pegar este script.');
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
  const web = await get('web?$select=Title,Url,Language');
  log(`Trabajando en: ${web.Title} (${web.Url})`);

  // ---------- 2. Miembros ----------
  // El correo de una cuenta puede ser distinto de su nombre de inicio de sesión (UPN): Xavi tiene correo
  // xcastello@... pero UPN Xavi@... SharePoint solo reconoce el UPN, así que se resuelve con la búsqueda de personas.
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
  if (AREA.miembros.length) {
    const grupo = await get('web/associatedmembergroup?$select=Id,Title');
    for (const correo of AREA.miembros) {
      try {
        const login = await loginDe(correo);
        const u = await post('web/ensureuser', { logonName: `i:0#.f|membership|${login}` });
        await post(`web/sitegroups/getbyid(${grupo.Id})/users`, { __metadata: { type: 'SP.User' }, LoginName: u.LoginName }, VB);
        log('Miembro agregado: ' + correo + (login !== correo ? ' (' + login + ')' : ''));
      } catch (e) { log('No se pudo agregar a ' + correo + ':', e.message.slice(0, 400)); }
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
      await post('web/lists', { Title: BIBLIOTECA, BaseTemplate: 101, Description: 'Documentos del área ' + AREA.titulo, OnQuickLaunch: true });
      log(`Biblioteca "${BIBLIOTECA}" creada.`);
    }
  }
  const rutaBiblioteca = (await get(`web/lists/getbytitle('${BIBLIOTECA}')/rootfolder?$select=ServerRelativeUrl`)).ServerRelativeUrl;
  log('Biblioteca lista: ' + rutaBiblioteca);

  // ---------- 4. Lista de aplicaciones ----------
  if (!(await existeLista(LISTA))) {
    await post('web/lists', { Title: LISTA, BaseTemplate: 100, Description: 'Aplicaciones del área agrupadas por tipo' });
    log('Lista ' + LISTA + ' creada.');
  }
  await asegurarCampos(LISTA, [
    ['Grupo', '<Field Type="Choice" DisplayName="Grupo" Name="Grupo" StaticName="Grupo" Format="Dropdown"><CHOICES>' + AREA.grupos.map(c => `<CHOICE>${c}</CHOICE>`).join('') + '</CHOICES></Field>'],
    ['Enlace', '<Field Type="URL" DisplayName="Enlace" Name="Enlace" StaticName="Enlace" Format="Hyperlink" />'],
    ['Descripcion', '<Field Type="Note" DisplayName="Descripcion" Name="Descripcion" StaticName="Descripcion" NumLines="3" RichText="FALSE" />'],
    ['Logo', '<Field Type="URL" DisplayName="Logo" Name="Logo" StaticName="Logo" Format="Image" />'],
    ['Orden', '<Field Type="Number" DisplayName="Orden" Name="Orden" StaticName="Orden" Decimals="0" />']
  ]);
  const apps = (await get(`web/lists/getbytitle('${LISTA}')/items?$select=Id,Title&$top=500`)).value.map(x => x.Title.toLowerCase());
  let nuevas = 0;
  for (const a of AREA.apps) {
    if (apps.indexOf(a.n.toLowerCase()) < 0) {
      const cuerpo = { Title: a.n, Grupo: a.g, Enlace: { Description: a.n, Url: a.e }, Orden: a.o || 100 };
      if (a.d) { cuerpo.Descripcion = a.d; }
      await post(`web/lists/getbytitle('${LISTA}')/items`, cuerpo);
      nuevas++;
    }
  }
  log(`Aplicaciones cargadas: ${nuevas} nuevas de ${AREA.apps.length}.`);

  // ---------- 5. Lista del equipo ----------
  if (!(await existeLista(LISTA_EQUIPO))) {
    await post('web/lists', { Title: LISTA_EQUIPO, BaseTemplate: 100, Description: 'Personas del área y sus datos de contacto' });
    log('Lista ' + LISTA_EQUIPO + ' creada.');
  }
  await asegurarCampos(LISTA_EQUIPO, [
    ['Cargo', '<Field Type="Text" DisplayName="Cargo" Name="Cargo" StaticName="Cargo" />'],
    ['Correo', '<Field Type="Text" DisplayName="Correo" Name="Correo" StaticName="Correo" />'],
    ['Telefono', '<Field Type="Text" DisplayName="Telefono" Name="Telefono" StaticName="Telefono" />'],
    ['Foto', '<Field Type="URL" DisplayName="Foto" Name="Foto" StaticName="Foto" Format="Image" />'],
    ['Orden', '<Field Type="Number" DisplayName="Orden" Name="Orden" StaticName="Orden" Decimals="0" />']
  ]);
  const personas = (await get(`web/lists/getbytitle('${LISTA_EQUIPO}')/items?$select=Id,Title&$top=500`)).value.map(x => x.Title.toLowerCase());
  let nuevasP = 0;
  for (const p of AREA.equipo) {
    if (personas.indexOf(p.n.toLowerCase()) < 0) {
      await post(`web/lists/getbytitle('${LISTA_EQUIPO}')/items`, { Title: p.n, Cargo: p.c || '', Correo: p.m || '', Telefono: p.t || '', Orden: p.o || 100 });
      nuevasP++;
    }
  }
  log(`Equipo cargado: ${nuevasP} nuevas de ${AREA.equipo.length}.`);

  // ---------- 6. Menú rojo (modo una sola página) y pie ----------
  const acciones = (await get('web/usercustomactions?$select=Id,ClientSideComponentId,ClientSideComponentProperties')).value;
  for (const ext of EXTENSIONES) {
    const hallada = acciones.filter(a => (a.ClientSideComponentId || '').toLowerCase() === ext.id)[0];
    try {
      if (!hallada) {
        await post('web/usercustomactions', { Title: ext.nombre, Name: ext.nombre, Location: 'ClientSideExtension.ApplicationCustomizer',
          ClientSideComponentId: ext.id, ClientSideComponentProperties: ext.props });
        log(ext.nombre + ' registrado.');
      } else if ((hallada.ClientSideComponentProperties || '') !== ext.props) {
        await post(`web/usercustomactions('${hallada.Id}')`, { __metadata: { type: 'SP.UserCustomAction' }, ClientSideComponentProperties: ext.props }, VB,
          { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
        log(ext.nombre + ' actualizado (propiedades ' + ext.props + ').');
      } else { log(ext.nombre + ' ya estaba registrado.'); }
    } catch (e) { log('No se pudo registrar ' + ext.nombre + ':', e.message.slice(0, 200)); }
  }

  // ---------- 7. Página única (Home.aspx) ----------
  const uuid = () => (crypto.randomUUID ? crypto.randomUUID() : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); }));
  const zonaId = uuid();
  function control(index, wpId, title, desc, props) {
    const id = uuid();
    return {
      position: { layoutIndex: 1, zoneIndex: 1, zoneId: zonaId, sectionIndex: 1, sectionFactor: 12, controlIndex: index },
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

  try {
    const home = (await get(`${LISTA_PAGINAS}/items?$filter=FileLeafRef eq 'Home.aspx'&$select=Id`)).value[0];
    if (!home) { throw new Error('No se encontró Home.aspx'); }
    const pg = await get(`sitepages/pages(${home.Id})?$select=CanvasContent1`);
    const yaEsta = (pg.CanvasContent1 || '').indexOf(WP.informacion) !== -1;
    if (yaEsta && !REHACER_PAGINA) {
      log('Home.aspx ya tiene la página única (para regenerarla con los textos de aquí: REHACER_PAGINA = true).');
    } else {
      try { await post(`sitepages/pages(${home.Id})/checkoutpage`, undefined, VB); } catch (e) { log('checkoutpage:', e.message.slice(0, 120)); }
      await guardarYPublicar(home.Id, 'Inicio', [
        control(1, WP.informacion, 'Información de área', 'Portada, presentación y equipo',
          { titulo: AREA.titulo, subtitulo: AREA.subtitulo, textoBotonDocs: 'Ver documentos', textoBotonApps: 'Ver aplicaciones', imagenFondo: '',
            introTitulo: AREA.introTitulo, introTexto: AREA.introTexto, equipoTitulo: AREA.equipoTitulo, equipoIntro: AREA.equipoIntro, listaEquipo: USA_EQUIPO_AD ? '-' : LISTA_EQUIPO }),
        ...(USA_EQUIPO_AD ? [control(2, WP.equipoArea, 'Equipo del área', 'Equipo desde el AD',
          { titulo: AREA.equipoTitulo, intro: AREA.equipoIntro, jefeRaiz: AREA.equipoAD.jefeRaiz, departamentos: AREA.equipoAD.departamentos, arbolEnPersonas: AREA.equipoAD.arbolEnPersonas !== false,
            dominios: 'stenformwork.com,sten.es,stencolombia.com,sten.mx', urlOrganigrama: '', ancla: 'equipo', vistaInicial: 'organigrama' })] : []),
        control(USA_EQUIPO_AD ? 3 : 2, WP.documentos, 'Documentos', 'Documentos del área',
          { nombreLista: BIBLIOTECA, titulo: 'Documentos', textoIntro: AREA.docsIntro, ancla: 'documentos' }),
        control(USA_EQUIPO_AD ? 4 : 3, WP.aplicaciones, 'Aplicaciones', 'Aplicaciones del área',
          { nombreLista: LISTA, titulo: 'Aplicaciones', textoIntro: AREA.appsIntro, ancla: 'aplicaciones' }),
        ajustes
      ]);
      log('Home.aspx actualizado con la página única.');
    }
  } catch (e) { log('No se pudo preparar Home.aspx (puedes poner a mano los webparts "Información de área", "Documentos" y "Aplicaciones"):', e.message.slice(0, 200)); }

  const grupos = await get('web/sitegroups?$select=Title');
  log('Grupos del sitio: ' + grupos.value.map(g => g.Title).join(' | '));
  log('LISTO ✅  Abre: ' + SUB + '/SitePages/Home.aspx');
  log('Edita el equipo en: ' + SUB + '/Lists/' + LISTA_EQUIPO + '   ·   las aplicaciones en: ' + SUB + '/Lists/' + LISTA);
  log('Sube documentos a: ' + SUB + '/' + rutaBiblioteca.split('/').pop());
})().catch(e => console.error('[Sitio de área] ERROR:', e));
