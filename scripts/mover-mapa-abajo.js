/*
 * Baja el Mapa global al último lugar del Inicio; el resto de bloques sube un puesto.
 *
 * CÓMO USARLO (no requiere compilar ni subir paquete)
 *   1. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx
 *   2. F12 -> pestaña "Consola" -> (si hace falta) escribir  allow pasting  + Enter.
 *   3. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO". Recargar con Ctrl+F5.
 *
 * Orden final: Bienvenida · Noticias · Accesos rápidos · Directorio · Hero (CEO + video) · Avisos urgentes · Mapa global.
 * Es seguro volver a ejecutarlo. Si algo no te gusta: página -> Historial de versiones -> Restaurar.
 */
(async () => {
  const SITE = 'https://stensa.sharepoint.com/sites/Intranet';
  const MAPA = '34383a8a-2259-40aa-8712-10f590a459ee';
  const log = (...a) => console.log('%c[Mapa abajo]', 'color:#D70D17;font-weight:bold', ...a);
  const NM = { 'Accept': 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata' };
  const VB = { 'Accept': 'application/json;odata=verbose', 'Content-Type': 'application/json;odata=verbose' };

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

  const it = (await get(`web/lists/getbytitle('Páginas del sitio')/items?$filter=FileLeafRef eq 'TopicHome.aspx'&$select=Id`)).value[0];
  if (!it) { throw new Error('No encontré TopicHome.aspx'); }
  const ctrls = JSON.parse((await get(`sitepages/pages(${it.Id})?$select=CanvasContent1`)).CanvasContent1);

  const mapa = ctrls.find(c => c.webPartData && c.webPartData.id === MAPA);
  if (!mapa) { throw new Error('No encontré el Mapa global en el Inicio.'); }
  const zona = mapa.position.zoneIndex, secc = mapa.position.sectionIndex;

  // Bloques de la misma zona y sección, en su orden actual.
  const mismos = ctrls.filter(c => c.position && c.position.zoneIndex === zona && c.position.sectionIndex === secc)
                      .sort((a, b) => a.position.controlIndex - b.position.controlIndex);
  if (mismos[mismos.length - 1] === mapa) { log('El Mapa global ya es el último bloque.'); return; }

  const base = mismos[0].position.controlIndex;
  const orden = mismos.filter(c => c !== mapa).concat([mapa]);
  orden.forEach((c, i) => { c.position.controlIndex = base + i; });

  // El arreglo también se reordena: se saca el mapa y se coloca justo después del último bloque de esa zona.
  ctrls.splice(ctrls.indexOf(mapa), 1);
  const ultimo = orden[orden.length - 2];
  ctrls.splice(ctrls.indexOf(ultimo) + 1, 0, mapa);

  try { await post(`sitepages/pages(${it.Id})/checkoutpage`, undefined, VB); } catch (e) { log('checkoutpage:', e.message); }
  const cuerpo = { __metadata: { type: 'SP.Publishing.SitePage' }, Title: 'Inicio', CanvasContent1: JSON.stringify(ctrls) };
  try { await post(`sitepages/pages(${it.Id})/savepage`, cuerpo, VB, { 'IF-MATCH': '*' }); }
  catch (e1) {
    log('savepage falló, probando savepageasdraft...', e1.message);
    await post(`sitepages/pages(${it.Id})/savepageasdraft`, cuerpo, VB, { 'IF-MATCH': '*' });
  }
  await post(`sitepages/pages(${it.Id})/publish`, undefined, VB);
  log('LISTO ✅  Recarga con Ctrl+F5: ' + SITE + '/SitePages/TopicHome.aspx');
})().catch(e => console.error('[Mapa abajo] ERROR:', e));
