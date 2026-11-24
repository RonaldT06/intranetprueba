/*
 * Mueve los "Avisos urgentes" de la página Noticias al Inicio (debajo del mensaje del CEO + video).
 *
 * CÓMO USARLO
 *   1. Primero: compilar (npm run build), subir el .sppkg 1.0.0.19 al catálogo y pulsar Implementar.
 *   2. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx en el navegador.
 *   3. F12 -> pestaña "Consola" -> (si hace falta) escribir  allow pasting  + Enter.
 *   4. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO".
 *
 * QUÉ HACE (es seguro volver a ejecutarlo)
 *   - Inicio: agrega el webpart Avisos urgentes justo después de "Hero Bienvenida (mensaje + video + noticias)"
 *     y antes de Noticias (si ya está, no lo duplica).
 *   - Noticias: quita el webpart Avisos urgentes de la página, para que arranque directo con el slider.
 *   Si algo no te gusta: página -> Historial de versiones -> Restaurar.
 */
(async () => {
  const SITE = 'https://stensa.sharepoint.com/sites/Intranet';
  const AVISOS = '4b58d6dc-b8f7-4180-a50a-67b3459ab968';
  const HERO = 'a79aee99-9724-4681-8467-fadd396492f1';
  const log = (...a) => console.log('%c[Avisos]', 'color:#D70D17;font-weight:bold', ...a);
  const NM = { 'Accept': 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata' };
  const VB = { 'Accept': 'application/json;odata=verbose', 'Content-Type': 'application/json;odata=verbose' };

  const dig = await (await fetch(`${SITE}/_api/contextinfo`, { method: 'POST', headers: { 'Accept': 'application/json;odata=nometadata' } })).json();
  const digest = dig.FormDigestValue;
  const uuid = () => (crypto.randomUUID ? crypto.randomUUID() : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); }));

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
  async function guardarYPublicar(id, titulo, controles) {
    const cuerpo = { __metadata: { type: 'SP.Publishing.SitePage' }, Title: titulo, CanvasContent1: JSON.stringify(controles) };
    try { await post(`sitepages/pages(${id})/savepage`, cuerpo, VB, { 'IF-MATCH': '*' }); }
    catch (e1) {
      log('savepage falló, probando savepageasdraft...', e1.message);
      await post(`sitepages/pages(${id})/savepageasdraft`, cuerpo, VB, { 'IF-MATCH': '*' });
    }
    await post(`sitepages/pages(${id})/publish`, undefined, VB);
  }
  async function leerPagina(archivo) {
    const it = (await get(`web/lists/getbytitle('Páginas del sitio')/items?$filter=FileLeafRef eq '${archivo}'&$select=Id`)).value[0];
    if (!it) { throw new Error('No existe la página ' + archivo); }
    const pg = await get(`sitepages/pages(${it.Id})?$select=CanvasContent1`);
    return { id: it.Id, ctrls: JSON.parse(pg.CanvasContent1) };
  }
  async function guardar(id, titulo, ctrls) {
    try { await post(`sitepages/pages(${id})/checkoutpage`, undefined, VB); } catch (e) { log('checkoutpage:', e.message); }
    await guardarYPublicar(id, titulo, ctrls);
  }

  // ---------- Inicio: agregar Avisos debajo del hero ----------
  const ini = await leerPagina('TopicHome.aspx');
  if (ini.ctrls.some(c => c.webPartData && c.webPartData.id === AVISOS)) {
    log('El Inicio ya tiene los Avisos urgentes.');
  } else {
    const iHero = ini.ctrls.findIndex(c => c.webPartData && c.webPartData.id === HERO);
    if (iHero < 0) { throw new Error('No encontré el webpart Hero en el Inicio.'); }
    const hero = ini.ctrls[iHero];
    const pos = hero.position;
    // Los que van después del hero, en la misma zona y sección, bajan un puesto.
    ini.ctrls.forEach(c => {
      if (c.position && c.position.zoneId === pos.zoneId && c.position.sectionIndex === pos.sectionIndex && c.position.controlIndex > pos.controlIndex) {
        c.position.controlIndex += 1;
      }
    });
    const id = uuid();
    const nuevo = {
      position: { layoutIndex: pos.layoutIndex, zoneIndex: pos.zoneIndex, zoneId: pos.zoneId, sectionIndex: pos.sectionIndex, sectionFactor: pos.sectionFactor, controlIndex: pos.controlIndex + 1 },
      emphasis: { zoneEmphasis: 0 }, id: id, controlType: 3, isFromSectionTemplate: false, addedFromPersistedData: true, webPartId: AVISOS,
      webPartData: { id: AVISOS, instanceId: id, title: 'Avisos urgentes', description: 'Tarjetas deslizables de comunicados con fecha de vencimiento', audiences: [], hideOn: { mobile: false },
        serverProcessedContent: { htmlStrings: {}, searchablePlainTexts: {}, imageSources: {}, links: {} },
        dataVersion: '1.0', properties: { nombreLista: 'AvisosUrgentes', titulo: 'Avisos urgentes' }, containsDynamicDataSource: false }
    };
    ini.ctrls.splice(iHero + 1, 0, nuevo);
    await guardar(ini.id, 'Inicio', ini.ctrls);
    log('Inicio actualizado: Avisos urgentes ahora va debajo del mensaje del CEO + video.');
  }

  // ---------- Noticias: quitar Avisos ----------
  const not = await leerPagina('Noticias.aspx');
  if (!not.ctrls.some(c => c.webPartData && c.webPartData.id === AVISOS)) {
    log('La página Noticias ya no tiene los Avisos urgentes.');
  } else {
    const resto = not.ctrls.filter(c => !(c.webPartData && c.webPartData.id === AVISOS));
    // Lo que queda se acomoda como primera zona.
    let n = 0;
    resto.forEach(c => { if (c.position) { c.position.zoneIndex = ++n; } });
    await guardar(not.id, 'Noticias', resto);
    log('Noticias actualizado: sin Avisos urgentes.');
  }

  log('LISTO ✅  Inicio: ' + SITE + '/SitePages/TopicHome.aspx   |   Noticias: ' + SITE + '/SitePages/Noticias.aspx');
})().catch(e => console.error('[Avisos] ERROR:', e));
