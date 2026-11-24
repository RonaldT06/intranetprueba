/*
 * Aprovisionamiento de las REDES SOCIALES del pie de página del Intranet de STEN.
 *
 * CÓMO USARLO
 *   1. Primero: compilar (npm run build), subir el .sppkg 1.0.0.33 al catálogo y pulsar Implementar.
 *   2. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx
 *   3. F12 -> pestaña "Consola" -> (si hace falta) escribir  allow pasting  + Enter.
 *   4. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO".
 *
 * QUÉ HACE (es seguro volver a ejecutarlo: lo que ya existe no se duplica)
 *   - Crea la lista "RedesSociales" (Enlace, Icono, Logo, Orden) y carga LinkedIn, Instagram y YouTube (con los enlaces
 *     que figuran en stenformwork.com) y TikTok y Facebook SIN enlace (quedan "apagadas": no se ve el botón hasta que
 *     pegues su enlace en la lista).
 *
 *   PARA AGREGAR UNA RED: lista RedesSociales -> Nuevo -> Título (nombre), Enlace (dirección de la página) y Orden.
 *     Icono "Automático" reconoce LinkedIn, Instagram, TikTok, Facebook, YouTube y X por el nombre o la dirección;
 *     para cualquier otra red se muestra la inicial, o pon su propio ícono en la columna Logo (imagen cuadrada).
 *   PARA QUITAR UNA RED: borra la fila, o deja el Enlace vacío.
 */
(async () => {
  const SITE = 'https://stensa.sharepoint.com/sites/Intranet';
  const log = (...a) => console.log('%c[Redes]', 'color:#D70D17;font-weight:bold', ...a);
  const NM = { 'Accept': 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata' };
  const VB = { 'Accept': 'application/json;odata=verbose', 'Content-Type': 'application/json;odata=verbose' };

  // n = nombre, i = ícono, e = enlace ('' = apagada), o = orden
  const REDES = [
    { n: 'LinkedIn',  i: 'LinkedIn',  e: 'https://www.linkedin.com/company/stenformwork/', o: 10 },
    { n: 'Instagram', i: 'Instagram', e: 'https://www.instagram.com/sten_formwork/', o: 20 },
    { n: 'TikTok',    i: 'TikTok',    e: '', o: 30 },
    { n: 'Facebook',  i: 'Facebook',  e: '', o: 40 },
    { n: 'YouTube',   i: 'YouTube',   e: 'https://www.youtube.com/channel/UCvu3mrfqtEXkE11aE5OPLVw', o: 50 }
  ];
  const ICONOS = ['Automático', 'LinkedIn', 'Instagram', 'TikTok', 'Facebook', 'YouTube', 'X', 'Otra'];

  const dig = await (await fetch(`${SITE}/_api/contextinfo`, { method: 'POST', headers: { 'Accept': 'application/json;odata=nometadata' } })).json();
  let digest = dig.FormDigestValue;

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

  const LISTA = 'RedesSociales';
  const existe = (await fetch(`${SITE}/_api/web/lists/getbytitle('${LISTA}')?$select=Id`, { headers: NM })).ok;
  if (!existe) {
    await post('web/lists', { Title: LISTA, BaseTemplate: 100, Description: 'Redes sociales de STEN que se muestran en el pie de página del Intranet' });
    log('Lista ' + LISTA + ' creada.');
  }

  // Columnas (solo las que falten, para poder repetir el script sin problema).
  const ya = (await get(`web/lists/getbytitle('${LISTA}')/fields?$select=InternalName`)).value.map(f => f.InternalName);
  const campos = [
    ['Enlace', '<Field Type="URL" DisplayName="Enlace" Name="Enlace" StaticName="Enlace" Format="Hyperlink" />'],
    ['Icono', '<Field Type="Choice" DisplayName="Icono" Name="Icono" StaticName="Icono" Format="Dropdown"><Default>Automático</Default><CHOICES>' +
      ICONOS.map(c => `<CHOICE>${c}</CHOICE>`).join('') + '</CHOICES></Field>'],
    ['Logo', '<Field Type="URL" DisplayName="Logo" Name="Logo" StaticName="Logo" Format="Image" />'],
    ['Orden', '<Field Type="Number" DisplayName="Orden" Name="Orden" StaticName="Orden" Decimals="0" />']
  ];
  for (const c of campos) {
    if (ya.indexOf(c[0]) >= 0) { continue; }
    try { await crearCampo(LISTA, c[1]); }
    catch (e1) {
      const d = await (await fetch(`${SITE}/_api/contextinfo`, { method: 'POST', headers: { 'Accept': 'application/json;odata=nometadata' } })).json();
      digest = d.FormDigestValue; await new Promise(r => setTimeout(r, 1500));
      await crearCampo(LISTA, c[1]);
    }
    log('Columna ' + c[0] + ' creada.');
  }

  // Filas iniciales (no se duplican si ya existen por nombre).
  const tipo = (await get(`web/lists/getbytitle('${LISTA}')?$select=ListItemEntityTypeFullName`)).ListItemEntityTypeFullName;
  const filas = (await get(`web/lists/getbytitle('${LISTA}')/items?$select=Id,Title&$top=200`)).value.map(f => (f.Title || '').toLowerCase());
  for (const r of REDES) {
    if (filas.indexOf(r.n.toLowerCase()) >= 0) { continue; }
    const cuerpo = { __metadata: { type: tipo }, Title: r.n, Icono: r.i, Orden: r.o };
    if (r.e) { cuerpo.Enlace = { __metadata: { type: 'SP.FieldUrlValue' }, Url: r.e, Description: r.n }; }
    await post(`web/lists/getbytitle('${LISTA}')/items`, cuerpo, VB);
    log('Red agregada: ' + r.n + (r.e ? '' : '  (sin enlace: pega el enlace en la lista para que aparezca)'));
  }

  log('LISTO ✅  Lista: ' + SITE + '/Lists/' + LISTA + '   |   Recarga el Intranet con Ctrl+F5.');
})().catch(e => console.error('[Redes] ERROR:', e));
