/*
 * Aprovisionamiento del BUZÓN DE SUGERENCIAS del Intranet de STEN.
 *
 * POR QUÉ: el botón flotante del buzón guarda cada mensaje en una lista llamada "Sugerencias" que nunca se había creado,
 * por eso no dejaba enviar nada. Este script la crea con sus columnas y con permisos de "solo agregar":
 * cualquier persona del sitio puede ENVIAR, pero solo los Propietarios del sitio pueden VER las sugerencias.
 *
 * CÓMO USARLO (no hace falta compilar ni subir paquetes; el botón ya está en el sitio)
 *   1. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx  (con tu cuenta de propietario)
 *   2. F12 -> pestaña "Consola" -> escribir  allow pasting  + Enter (solo la primera vez).
 *   3. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO".
 *
 * Es seguro volver a ejecutarlo (no duplica nada).
 */
(async () => {
  const SITE = 'https://stensa.sharepoint.com/sites/Intranet';
  const LISTA = 'Sugerencias';
  const NOMBRE_ROL = 'Solo agregar (Sugerencias)';

  const log = (...a) => console.log('%c[Sugerencias]', 'color:#D70D17;font-weight:bold', ...a);
  const NM = { 'Accept': 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata' };
  const VB = { 'Accept': 'application/json;odata=verbose',    'Content-Type': 'application/json;odata=verbose' };

  const dig = await (await fetch(`${SITE}/_api/contextinfo`, { method: 'POST', headers: { 'Accept': 'application/json;odata=nometadata' } })).json();
  const digest = dig.FormDigestValue;

  async function get(path) {
    const r = await fetch(`${SITE}/_api/${path}`, { headers: { 'Accept': 'application/json;odata=nometadata' } });
    if (!r.ok) { throw new Error(`GET ${path} -> ${r.status} ${(await r.text()).slice(0, 200)}`); }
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

  // ---------- 1. Lista ----------
  const existe = (await fetch(`${SITE}/_api/web/lists/getbytitle('${LISTA}')?$select=Id`, { headers: NM })).ok;
  if (!existe) {
    await post('web/lists', { Title: LISTA, BaseTemplate: 100, Description: 'Buzón de sugerencias del Intranet (solo lo leen los propietarios del sitio)', OnQuickLaunch: false });
    log('Lista creada.');
  }
  const campos = (await get(`web/lists/getbytitle('${LISTA}')/fields?$select=InternalName`)).value.map(f => f.InternalName);
  if (campos.indexOf('Tipo') < 0) {
    await crearCampo('<Field Type="Choice" DisplayName="Tipo" Name="Tipo" StaticName="Tipo" Format="Dropdown"><CHOICES>' +
      ['Sugerencia', 'Problema', 'Reconocimiento', 'Otro'].map(c => `<CHOICE>${c}</CHOICE>`).join('') + '</CHOICES></Field>');
    log('Columna Tipo creada.');
  }
  if (campos.indexOf('Comentario') < 0) {
    await crearCampo('<Field Type="Note" DisplayName="Comentario" Name="Comentario" StaticName="Comentario" NumLines="6" RichText="FALSE" />');
    log('Columna Comentario creada.');
  }
  // Que no aparezca en la búsqueda del sitio ni en el menú de navegación.
  try {
    await post(`web/lists/getbytitle('${LISTA}')`, { __metadata: { type: 'SP.List' }, NoCrawl: true, OnQuickLaunch: false }, VB, { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
  } catch (e) { log('No se pudo excluir de la búsqueda (no es grave):', e.message.slice(0, 120)); }

  // ---------- 2. Nivel de permisos "Solo agregar" ----------
  // Bits: AddListItems(2) + ViewFormPages(4096) + Open(65536) + ViewPages(131072) + BrowseUserInfo(134217728) = 134418434; High: UseClientIntegration(16) + UseRemoteAPIs(32)
  const LOW = 2 + 4096 + 65536 + 131072 + 134217728;
  const HIGH = 16 + 32;
  const roles = (await get('web/roledefinitions?$select=Id,Name,RoleTypeKind')).value;
  let rolAgregar = roles.filter(r => r.Name === NOMBRE_ROL)[0];
  if (!rolAgregar) {
    rolAgregar = await post('web/roledefinitions', {
      __metadata: { type: 'SP.RoleDefinition' }, Name: NOMBRE_ROL, Description: 'Puede enviar elementos a una lista pero no verlos, editarlos ni borrarlos.', Order: 5000,
      BasePermissions: { __metadata: { type: 'SP.BasePermissions' }, High: String(HIGH), Low: String(LOW) }
    }, VB);
    rolAgregar = rolAgregar.d || rolAgregar;
    log('Nivel de permisos creado: ' + NOMBRE_ROL);
  }
  const rolControlTotal = roles.filter(r => r.RoleTypeKind === 5)[0];
  if (!rolControlTotal) { throw new Error('No se encontró el nivel "Control total".'); }

  // ---------- 3. Permisos propios de la lista ----------
  const propietarios = await get('web/associatedownergroup?$select=Id,Title');
  const lista = await get(`web/lists/getbytitle('${LISTA}')?$select=HasUniqueRoleAssignments`);
  if (!lista.HasUniqueRoleAssignments) {
    await post(`web/lists/getbytitle('${LISTA}')/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)`);
    log('La lista dejó de heredar permisos del sitio.');
  }
  const base = `web/lists/getbytitle('${LISTA}')/roleassignments`;
  const actuales = (await get(`${base}?$expand=Member,RoleDefinitionBindings`)).value;

  // Quita todo lo que haya (menos Propietarios) y deja a todos los que tienen acceso al sitio con "solo agregar".
  for (const ra of actuales) {
    if (ra.PrincipalId !== propietarios.Id) {
      try { await post(`${base}/removeroleassignment(principalid=${ra.PrincipalId},roledefid=${ra.RoleDefinitionBindings[0] ? ra.RoleDefinitionBindings[0].Id : 0})`); } catch (e) { /* ya no estaba */ }
    }
  }
  await post(`${base}/addroleassignment(principalid=${propietarios.Id},roledefid=${rolControlTotal.Id})`).catch(() => {});

  const delSitio = (await get('web/roleassignments?$expand=Member,RoleDefinitionBindings')).value;
  let concedidos = 0;
  for (const ra of delSitio) {
    if (ra.PrincipalId === propietarios.Id) { continue; }
    const soloLimitado = ra.RoleDefinitionBindings.every(b => b.RoleTypeKind === 1 || b.RoleTypeKind === 9);
    if (soloLimitado) { continue; }
    await post(`${base}/addroleassignment(principalid=${ra.PrincipalId},roledefid=${rolAgregar.Id})`).catch(() => {});
    concedidos++;
    log('Solo agregar -> ' + (ra.Member.Title || ra.PrincipalId));
  }
  log(`Permisos aplicados: Propietarios = Control total; ${concedidos} grupo(s)/persona(s) del sitio = solo agregar.`);

  // ---------- 4. Verificación ----------
  const final = (await get(`${base}?$expand=Member,RoleDefinitionBindings`)).value;
  final.forEach(ra => log('  ' + ra.Member.Title + ' => ' + ra.RoleDefinitionBindings.map(b => b.Name).join(', ')));
  const total = (await get(`web/lists/getbytitle('${LISTA}')?$select=ItemCount`)).ItemCount;
  if (total === 0) {
    const prueba = await post(`web/lists/getbytitle('${LISTA}')/items`, { Title: '[Prueba] Configuración del buzón', Tipo: 'Otro', Comentario: 'Mensaje de prueba creado por el script. Puedes borrarlo.' });
    log('Envío de prueba OK (elemento ' + prueba.Id + '). Puedes borrarlo desde la lista.');
  }

  log('LISTO ✅  El buzón ya puede recibir sugerencias. Para leerlas: ' + SITE + '/Lists/' + LISTA + '/AllItems.aspx');
})().catch(e => console.error('[Sugerencias] ERROR:', e));
