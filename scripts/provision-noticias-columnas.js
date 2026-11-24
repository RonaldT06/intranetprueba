/*
 * Columnas nuevas de la lista Noticias (para la página Noticias a todo el ancho).
 *
 * CÓMO USARLO
 *   1. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx en el navegador.
 *   2. F12 -> pestaña "Consola" -> (si no lo hiciste antes) escribir  allow pasting  + Enter.
 *   3. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO".
 *
 * QUÉ HACE (es seguro volver a ejecutarlo)
 *   - Crea la columna  Destacada  (Sí/No): las noticias marcadas "Sí" salen en el slider grande de arriba (máximo 3).
 *     Si no marcas ninguna, el slider muestra las 3 más recientes.
 *   - Crea la columna  Etiquetas  (texto): palabras separadas por ; o , (ej.: Encofrado; Colombia). Se ven como
 *     "pastillas" en cada noticia y sirven de filtro en el botón "Filtrar".
 *   - TIP de títulos: las palabras entre asteriscos salen en rojo, ej.:  Nuevo *centro de formación* en Bogotá
 */
(async () => {
  const SITE = 'https://stensa.sharepoint.com/sites/Intranet';
  const log = (...a) => console.log('%c[Noticias+]', 'color:#D70D17;font-weight:bold', ...a);
  const NM = { 'Accept': 'application/json;odata=nometadata' };
  const VB = { 'Accept': 'application/json;odata=verbose', 'Content-Type': 'application/json;odata=verbose' };

  const dig = await (await fetch(`${SITE}/_api/contextinfo`, { method: 'POST', headers: NM })).json();
  const digest = dig.FormDigestValue;

  async function existeCampo(nombre) {
    const r = await fetch(`${SITE}/_api/web/lists/getbytitle('Noticias')/fields?$filter=InternalName eq '${nombre}'&$select=InternalName`, { headers: NM });
    if (!r.ok) { throw new Error('No se pudo leer la lista Noticias (' + r.status + '). ¿Existe en este sitio?'); }
    return (await r.json()).value.length > 0;
  }
  async function crearCampo(xml) {
    const r = await fetch(`${SITE}/_api/web/lists/getbytitle('Noticias')/fields/createfieldasxml`, {
      method: 'POST', headers: Object.assign({}, VB, { 'X-RequestDigest': digest }),
      body: JSON.stringify({ parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, SchemaXml: xml, Options: 24 } })
    });
    if (!r.ok) { throw new Error('Error creando columna: ' + r.status + ' ' + (await r.text()).slice(0, 300)); }
  }

  if (await existeCampo('Destacada')) { log('Destacada ya existe'); }
  else {
    await crearCampo('<Field Type="Boolean" DisplayName="Destacada" Name="Destacada" StaticName="Destacada"><Default>0</Default></Field>');
    log('Columna Destacada creada');
  }
  if (await existeCampo('Etiquetas')) { log('Etiquetas ya existe'); }
  else {
    await crearCampo('<Field Type="Text" DisplayName="Etiquetas" Name="Etiquetas" StaticName="Etiquetas" MaxLength="255" />');
    log('Columna Etiquetas creada');
  }
  log('LISTO. Entra a la lista Noticias, marca "Destacada" en las 1–3 noticias que quieras arriba y llena "Etiquetas".');
})().catch(e => console.error('[Noticias+] ERROR', e));
