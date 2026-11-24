/*
 * Sube la sección Noticias del Inicio justo debajo de la portada (Bienvenida), antes de los Accesos rápidos.
 *
 * CÓMO USARLO
 *   1. Primero: compilar (npm run build), subir el .sppkg 1.0.0.29 al catálogo y pulsar Implementar.
 *   2. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx
 *   3. F12 -> pestaña "Consola" -> (si hace falta) escribir  allow pasting  + Enter.
 *   4. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO".
 *
 * QUÉ HACE (es seguro volver a ejecutarlo)
 *   - Mueve (no duplica) el webpart Noticias a la primera posición de la zona de contenido, después de Bienvenida.
 *   - Deja la cantidad de noticias del carrusel en 6 (si había menos).
 *   Orden final: Bienvenida · Noticias · Accesos rápidos · Mapa global · Directorio · Hero (CEO + video) · Avisos urgentes.
 *   Si algo no te gusta: página -> Historial de versiones -> Restaurar.
 */
(async () => {
  const SITE = 'https://stensa.sharepoint.com/sites/Intranet';
  const NOTICIAS = '29e1d256-e11c-4fd5-88dc-331078781632';
  const log = (...a) => console.log('%c[Noticias arriba]', 'color:#D70D17;font-weight:bold', ...a);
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
  const pg = await get(`sitepages/pages(${it.Id})?$select=CanvasContent1`);
  const ctrls = JSON.parse(pg.CanvasContent1);

  const iNot = ctrls.findIndex(c => c.webPartData && c.webPartData.id === NOTICIAS);
  if (iNot < 0) { throw new Error('No encontré el webpart Noticias en el Inicio.'); }
  const not = ctrls[iNot];
  const zona = not.position.zoneIndex, secc = not.position.sectionIndex;

  let cambio = false;

  // El carrusel necesita varias noticias: si la página tiene menos de 6 configuradas, se sube a 6.
  const props = not.webPartData.properties || (not.webPartData.properties = {});
  if ((parseInt(props.cantidad, 10) || 0) < 6) { props.cantidad = '6'; cambio = true; log('Cantidad de noticias del carrusel: 6.'); }
  if (props.modo !== 'compacto') { props.modo = 'compacto'; cambio = true; }

  // Controles de esa misma zona y sección, en su orden actual, sin Noticias.
  const mismos = ctrls.filter(c => c !== not && c.position && c.position.zoneIndex === zona && c.position.sectionIndex === secc)
                      .sort((a, b) => a.position.controlIndex - b.position.controlIndex);
  if (mismos.length && not.position.controlIndex > mismos[0].position.controlIndex) {
    const orden = [not].concat(mismos);
    const base = Math.min.apply(null, orden.map(c => c.position.controlIndex));
    orden.forEach((c, i) => { c.position.controlIndex = base + i; });
    // El arreglo también se reordena: Noticias justo antes del que antes era primero.
    ctrls.splice(iNot, 1);
    ctrls.splice(ctrls.indexOf(mismos[0]), 0, not);
    cambio = true;
    log('Noticias movida debajo de la portada.');
  } else {
    log('Noticias ya es el primer bloque de la zona.');
  }
  if (!cambio) { log('Nada que cambiar.'); return; }

  try { await post(`sitepages/pages(${it.Id})/checkoutpage`, undefined, VB); } catch (e) { log('checkoutpage:', e.message); }
  const cuerpo = { __metadata: { type: 'SP.Publishing.SitePage' }, Title: 'Inicio', CanvasContent1: JSON.stringify(ctrls) };
  try { await post(`sitepages/pages(${it.Id})/savepage`, cuerpo, VB, { 'IF-MATCH': '*' }); }
  catch (e1) {
    log('savepage falló, probando savepageasdraft...', e1.message);
    await post(`sitepages/pages(${it.Id})/savepageasdraft`, cuerpo, VB, { 'IF-MATCH': '*' });
  }
  await post(`sitepages/pages(${it.Id})/publish`, undefined, VB);
  log('LISTO ✅  Recarga con Ctrl+F5: ' + SITE + '/SitePages/TopicHome.aspx');
})().catch(e => console.error('[Noticias arriba] ERROR:', e));
