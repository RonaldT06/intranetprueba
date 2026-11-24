/*
 * Pone el EQUIPO DESDE EL AD (pestañas Organigrama + Personas) en un sitio de área que YA existe
 * (ej. el subsitio de Informática). Para un sitio nuevo no hace falta: usa provision-area-sitio.js con AREA.equipoAD.
 *
 * ANTES: compilar (npm run build), subir mi-webpart.sppkg (1.0.0.39 o superior) al catálogo del Intranet -> Implementar.
 *
 * CÓMO USARLO
 *   1. Cambia el bloque DATOS (dirección del sitio, jefe raíz, departamentos).
 *   2. Abre https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx  (con tu cuenta de propietario).
 *   3. F12 -> «Consola» -> escribe  allow pasting  + Enter (solo la primera vez), pega TODO este archivo y Enter. Al final dice «LISTO».
 *
 * QUÉ HACE (repetible, no duplica)
 *   - En Home.aspx del sitio pone el webpart «Equipo del área» justo debajo de «Información de área».
 *   - A «Información de área» le pone la lista de equipo en «-» (así no muestra el bloque manual de la lista EquipoArea).
 *   - Al menú del sitio le agrega la opción «Equipo» (propiedad equipo:true de StenHeader).
 */
(async () => {
  // ================= 👇 DATOS 👇 =================
  const SUBREL = '/sites/Intranet/Informatica';        // dirección del sitio de área
  const JEFE_RAIZ = 'rbarrufet@stenformwork.com';                                 // correo del responsable del área (trae a todos los que cuelgan de él). Ej.: 'jefe.informatica@stenformwork.com'
  const DEPARTAMENTOS = 'informatica, sistemas';        // palabras del campo Departamento del perfil, separadas por coma (se unen al jefe raíz)
  const ARBOL_EN_PERSONAS = true;                       // false = la pestaña Personas usa solo los departamentos (si el jefe raíz es de muy alto nivel)
  const TITULO = 'Equipo';
  const INTRO = 'Las personas del área, cómo contactarlas y cómo está organizado el equipo.';
  // ================= 👆 FIN DE LOS DATOS 👆 =================

  const ORIGEN = 'https://stensa.sharepoint.com';
  const SUB = ORIGEN + SUBREL;
  const WP_INFO = 'c4c52f7d-c188-455b-831f-cef5175b3b1d';
  const WP_EQUIPO = '5d9a2f41-7c3b-4e86-b1a0-3f6e8c2d9b74';
  const ID_HEADER = '7e209bf1-25e9-4ed3-9442-9eaf97464423';
  const log = (...a) => console.log('%c[Equipo del área]', 'color:#D70D17;font-weight:bold', ...a);
  const NM = { 'Accept': 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata' };
  const VB = { 'Accept': 'application/json;odata=verbose',    'Content-Type': 'application/json;odata=verbose' };

  if (!JEFE_RAIZ.trim() && !DEPARTAMENTOS.trim()) { throw new Error('Indica JEFE_RAIZ o DEPARTAMENTOS.'); }
  const dig = await (await fetch(`${SUB}/_api/contextinfo`, { method: 'POST', headers: { 'Accept': 'application/json;odata=nometadata' } })).json();
  const digest = dig.FormDigestValue;
  async function get(path) {
    const r = await fetch(`${SUB}/_api/${path}`, { headers: { 'Accept': 'application/json;odata=nometadata' } });
    if (!r.ok) { throw new Error(`GET ${path} -> ${r.status} ${(await r.text()).slice(0, 200)}`); }
    return r.json();
  }
  async function post(path, body, headers, extra) {
    const r = await fetch(`${SUB}/_api/${path}`, { method: 'POST', headers: Object.assign({}, headers || NM, { 'X-RequestDigest': digest }, extra || {}),
      body: body === undefined ? undefined : JSON.stringify(body) });
    const t = await r.text();
    if (!r.ok) { throw new Error(`POST ${path} -> ${r.status} ${t.slice(0, 300)}`); }
    try { return JSON.parse(t); } catch (e) { return {}; }
  }
  const uuid = () => (crypto.randomUUID ? crypto.randomUUID() : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); }));

  // ---------- 1. Página Home.aspx ----------
  const home = (await get(`web/GetList('${SUBREL}/SitePages')/items?$filter=FileLeafRef eq 'Home.aspx'&$select=Id`)).value[0];
  if (!home) { throw new Error('No se encontró Home.aspx en ' + SUB); }
  const pg = await get(`sitepages/pages(${home.Id})?$select=CanvasContent1`);
  const ctrls = JSON.parse(pg.CanvasContent1);
  const iInfo = ctrls.findIndex(c => c.webPartId === WP_INFO);
  if (iInfo === -1) { throw new Error('Home.aspx no tiene el webpart «Información de área». Genera la página con provision-area-sitio.js primero.'); }

  const props = { titulo: TITULO, intro: INTRO, jefeRaiz: JEFE_RAIZ.trim(), departamentos: DEPARTAMENTOS.trim(), arbolEnPersonas: ARBOL_EN_PERSONAS,
    dominios: 'stenformwork.com,sten.es,stencolombia.com,sten.mx', urlOrganigrama: '', ancla: 'equipo', vistaInicial: JEFE_RAIZ.trim() ? 'organigrama' : 'personas' };

  const existente = ctrls.find(c => c.webPartId === WP_EQUIPO);
  if (existente) {
    existente.webPartData.properties = Object.assign({}, existente.webPartData.properties, props);
    log('El webpart Equipo ya estaba: se actualizaron sus datos.');
  } else {
    const base = ctrls[iInfo];
    const id = uuid();
    const nuevo = {
      position: Object.assign({}, base.position, { controlIndex: (base.position.controlIndex || 1) + 0.5 }),
      emphasis: { zoneEmphasis: 0 }, id: id, controlType: 3, isFromSectionTemplate: false, addedFromPersistedData: true, webPartId: WP_EQUIPO,
      webPartData: { id: WP_EQUIPO, instanceId: id, title: 'Equipo del área', description: 'Equipo desde el AD', audiences: [], hideOn: { mobile: false },
        serverProcessedContent: { htmlStrings: {}, searchablePlainTexts: {}, imageSources: {}, links: {} },
        dataVersion: '1.0', properties: props, containsDynamicDataSource: false }
    };
    ctrls.splice(iInfo + 1, 0, nuevo);
    // se renumeran los controles de contenido (los de tipo 3) para que queden 1, 2, 3...
    let n = 1;
    ctrls.forEach(c => { if (c.controlType === 3 && c.position) { c.position.controlIndex = n++; } });
  }
  ctrls[iInfo].webPartData.properties = Object.assign({}, ctrls[iInfo].webPartData.properties, { listaEquipo: '-' });

  try { await post(`sitepages/pages(${home.Id})/checkoutpage`, undefined, VB); } catch (e) { log('checkoutpage:', e.message.slice(0, 120)); }
  const cuerpo = { __metadata: { type: 'SP.Publishing.SitePage' }, Title: 'Inicio', CanvasContent1: JSON.stringify(ctrls) };
  try { await post(`sitepages/pages(${home.Id})/savepage`, cuerpo, VB, { 'IF-MATCH': '*' }); }
  catch (e1) { log('savepage falló, probando savepageasdraft...', e1.message.slice(0, 160)); await post(`sitepages/pages(${home.Id})/savepageasdraft`, cuerpo, VB, { 'IF-MATCH': '*' }); }
  await post(`sitepages/pages(${home.Id})/publish`, undefined, VB);
  log('Home.aspx actualizado: el Equipo va debajo de la Información.');

  // ---------- 2. Menú del sitio: opción «Equipo» ----------
  const acciones = (await get('web/usercustomactions?$select=Id,ClientSideComponentId,ClientSideComponentProperties')).value;
  const hdr = acciones.filter(a => (a.ClientSideComponentId || '').toLowerCase() === ID_HEADER)[0];
  const propsMenu = '{"modo":"pagina","equipo":true}';
  if (!hdr) { log('Este sitio no tiene registrado el menú StenHeader; la opción «Equipo» no se agregó al menú.'); }
  else if ((hdr.ClientSideComponentProperties || '') !== propsMenu) {
    await post(`web/usercustomactions('${hdr.Id}')`, { __metadata: { type: 'SP.UserCustomAction' }, ClientSideComponentProperties: propsMenu }, VB, { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
    log('Menú actualizado: ahora tiene la opción «Equipo».');
  } else { log('El menú ya tenía la opción «Equipo».'); }

  log('LISTO ✅  Abre: ' + SUB + '/SitePages/Home.aspx   (Ctrl+F5)');
})().catch(e => console.error('[Equipo del área] ERROR:', e));
