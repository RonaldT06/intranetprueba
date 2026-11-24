/*
 * Aprovisionamiento de la sección SOPORTE TI del Intranet de STEN.
 *
 * CÓMO USARLO
 *   1. Primero: compilar (npm run build) y subir el .sppkg 1.0.0.7 al catálogo de aplicaciones.
 *   2. Abrir https://stensa.sharepoint.com/sites/Intranet/SitePages/TopicHome.aspx
 *   3. F12 -> pestaña "Consola" -> escribir  allow pasting  + Enter (solo la primera vez).
 *   4. Pegar TODO este archivo y pulsar Enter. Al final dice "LISTO".
 *
 * QUÉ HACE (es seguro volver a ejecutarlo: lo que ya existe no se duplica)
 *   - Crea la lista "PreguntasTI" (Respuesta, Categoria, Orden) y carga preguntas frecuentes de EJEMPLO (llevan "[Ejemplo]" en el título).
 *   - Crea y publica la página SoporteTI.aspx con el botón "Crear una incidencia" (abre el correo a incidencias.informatica@sten.es),
 *     el bloque "Contacto y horario de TI" y las preguntas frecuentes.
 *   - Corrige en el Inicio la dirección del acceso rápido "Soporte TI".
 *
 *   Teléfono y horario: rellena TELEFONO y HORARIO aquí abajo y vuelve a pegar el script (la página se actualiza),
 *   o edita el webpart en la página (lápiz -> panel derecho "Incidencias y contacto").
 *   Preguntas: edita la lista "PreguntasTI" (Contenido del sitio). Para quitar los ejemplos, bórralos desde la lista.
 */
(async () => {
  const SITE = 'https://stensa.sharepoint.com/sites/Intranet';
  const CREAR_EJEMPLOS = true;
  const PARCHAR_INICIO = true;

  const CORREO = 'incidencias.informatica@sten.es';
  const TELEFONO = '';   // ej.: '+34 000 000 000 (ext. 123)'  -> vacío = no se muestra
  const HORARIO = '';    // ej.: 'Lunes a viernes, 8:00 - 17:00' -> vacío = no se muestra

  const CATEGORIAS = ['Incidencias', 'Cuenta y contraseñas', 'Correo y Teams', 'Acceso remoto y Citrix', 'Equipos e impresoras', 'Aplicaciones', 'Seguridad'];

  // c = categoría, t = pregunta, r = respuesta (HTML sencillo), o = orden dentro de la categoría
  const PREGUNTAS = [
    { c: 'Incidencias', o: 10, t: '[Ejemplo] ¿Cómo creo una incidencia y qué datos debo incluir?',
      r: '<p>Pulsa el botón <b>Crear una incidencia</b> de esta página: se abrirá tu correo con una plantilla dirigida a Informática. Completa:</p>' +
         '<ul><li>Tu nombre y país / sede.</li><li>El equipo o la aplicación afectada.</li><li>Qué ocurre, desde cuándo y el mensaje de error exacto (una captura de pantalla ayuda mucho).</li><li>La urgencia: baja, media o alta.</li></ul>' +
         '<p>Cuantos más datos incluyas, más rápido se podrá resolver.</p>' },
    { c: 'Cuenta y contraseñas', o: 10, t: '[Ejemplo] He olvidado mi contraseña, ¿qué hago?',
      r: '<p>Crea una incidencia indicando tu nombre completo y tu usuario. Informática restablecerá la contraseña y te la hará llegar por un canal seguro.</p>' +
         '<p><b>Importante:</b> nunca compartas tu contraseña con nadie, tampoco con Informática.</p>' },
    { c: 'Cuenta y contraseñas', o: 20, t: '[Ejemplo] ¿Cómo elijo una contraseña segura?',
      r: '<ul><li>Usa frases largas, de 12 caracteres o más, fáciles de recordar para ti y difíciles de adivinar.</li><li>No reutilices la misma contraseña en varios servicios.</li><li>No uses datos personales evidentes (nombre, fecha de nacimiento…).</li><li>No la anotes en papeles ni en archivos sin protección.</li></ul>' },
    { c: 'Correo y Teams', o: 10, t: '[Ejemplo] No puedo enviar o recibir correos en Outlook',
      r: '<ol><li>Comprueba que tienes conexión a Internet.</li><li>Revisa la carpeta de correo no deseado.</li><li>Entra en Outlook desde el navegador (outlook.office.com): si allí funciona, cierra y vuelve a abrir la aplicación de Outlook.</li><li>Comprueba que tu buzón no esté lleno.</li></ol>' +
         '<p>Si el problema continúa, crea una incidencia adjuntando una captura del mensaje de error.</p>' },
    { c: 'Correo y Teams', o: 20, t: '[Ejemplo] En Teams no se oye o no se ve en las reuniones',
      r: '<ol><li>En Teams, abre Configuración → Dispositivos y verifica que el micrófono, los altavoces y la cámara seleccionados son los correctos.</li><li>Cierra otras aplicaciones que puedan estar usando la cámara o el micrófono.</li><li>Cierra Teams por completo y vuelve a abrirlo.</li><li>Prueba a unirte desde el navegador.</li></ol>' +
         '<p>Si no se soluciona, crea una incidencia indicando el dispositivo que usas (portátil, auriculares, etc.).</p>' },
    { c: 'Acceso remoto y Citrix', o: 10, t: '[Ejemplo] No consigo conectarme a Citrix',
      r: '<p>El acceso está en <a href="https://citrix.stentic.es">https://citrix.stentic.es</a>.</p>' +
         '<ol><li>Comprueba que tienes conexión a Internet estable.</li><li>Prueba con otro navegador o en una ventana de incógnito.</li><li>Cierra cualquier sesión anterior abierta y vuelve a intentarlo.</li></ol>' +
         '<p>Si sigue fallando, crea una incidencia con una captura del mensaje que aparece.</p>' },
    { c: 'Equipos e impresoras', o: 10, t: '[Ejemplo] Mi equipo va lento',
      r: '<ul><li>Reinicia el equipo (apagar y encender, no solo cerrar la tapa) al menos una vez por semana.</li><li>Cierra las aplicaciones y pestañas del navegador que no uses.</li><li>Comprueba que tienes espacio libre en el disco.</li></ul>' +
         '<p>Si continúa lento, crea una incidencia indicando el modelo de equipo y cuándo empezó el problema.</p>' },
    { c: 'Equipos e impresoras', o: 20, t: '[Ejemplo] No puedo imprimir',
      r: '<ol><li>Comprueba que la impresora está encendida, con papel y sin avisos en la pantalla.</li><li>Verifica que has seleccionado la impresora correcta al imprimir.</li><li>Revisa si hay documentos atascados en la cola de impresión.</li></ol>' +
         '<p>Si no se resuelve, crea una incidencia con el nombre y la ubicación de la impresora.</p>' },
    { c: 'Aplicaciones', o: 10, t: '[Ejemplo] No puedo acceder a una aplicación (SIC4, SIP4, etc.)',
      r: '<ol><li>Abre la aplicación desde la página <b>Aplicaciones</b> del Intranet para asegurarte de usar la dirección correcta.</li><li>Prueba con otro navegador y comprueba tu conexión.</li><li>Si te indica que no tienes permisos, solicita el acceso mediante una incidencia indicando la aplicación, tu nombre y para qué la necesitas.</li></ol>' },
    { c: 'Seguridad', o: 10, t: '[Ejemplo] He recibido un correo sospechoso',
      r: '<ul><li>No hagas clic en enlaces ni abras archivos adjuntos.</li><li>No respondas ni facilites datos personales o contraseñas.</li><li>Avisa a Informática reenviando el mensaje a <a href="mailto:' + CORREO + '">' + CORREO + '</a> y elimínalo.</li></ul>' +
         '<p>Si ya hiciste clic o introdujiste tus datos, avisa cuanto antes.</p>' },
    { c: 'Seguridad', o: 20, t: '[Ejemplo] He perdido o me han robado mi portátil o móvil',
      r: '<p>Avisa a Informática <b>de inmediato</b> (por correo o por teléfono) indicando qué dispositivo es, cuándo y dónde ocurrió. Cuanto antes se avise, antes se podrán proteger tu cuenta y la información de la empresa.</p>' }
  ];

  const WP = {
    paginaWp: 'f3a0cbd3-a957-4493-a048-6dd63790f26d',
    accesos: '540f557d-acf4-4fea-b6bd-f62e55709e3f'
  };
  const URL_SOPORTE = '/sites/Intranet/SitePages/SoporteTI.aspx';

  const log = (...a) => console.log('%c[Soporte TI]', 'color:#D70D17;font-weight:bold', ...a);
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
  async function crearCampo(lista, xml) {
    await post(`web/lists/getbytitle('${lista}')/fields/createfieldasxml`,
      { parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, SchemaXml: xml, Options: 24 } }, VB);
  }

  // ---------- 1. Lista PreguntasTI ----------
  const LISTA = 'PreguntasTI';
  const existe = (await fetch(`${SITE}/_api/web/lists/getbytitle('${LISTA}')?$select=Id`, { headers: NM })).ok;
  if (!existe) {
    await post('web/lists', { Title: LISTA, BaseTemplate: 100, Description: 'Preguntas frecuentes de soporte TI' });
    await crearCampo(LISTA, '<Field Type="Note" DisplayName="Respuesta" Name="Respuesta" StaticName="Respuesta" NumLines="8" RichText="TRUE" RichTextMode="FullHtml" />');
    await crearCampo(LISTA, '<Field Type="Choice" DisplayName="Categoria" Name="Categoria" StaticName="Categoria" Format="Dropdown"><CHOICES>' +
      CATEGORIAS.map(c => `<CHOICE>${c}</CHOICE>`).join('') + '</CHOICES></Field>');
    await crearCampo(LISTA, '<Field Type="Number" DisplayName="Orden" Name="Orden" StaticName="Orden" Decimals="0" />');
    log('Lista ' + LISTA + ' creada.');
  } else {
    try {
      const f = await get(`web/lists/getbytitle('${LISTA}')/fields/getbyinternalnameortitle('Categoria')?$select=Choices`);
      const actuales = f.Choices || [];
      const todos = actuales.concat(CATEGORIAS.filter(c => actuales.indexOf(c) < 0));
      if (todos.length !== actuales.length) {
        await post(`web/lists/getbytitle('${LISTA}')/fields/getbyinternalnameortitle('Categoria')`,
          { __metadata: { type: 'SP.FieldChoice' }, Choices: { __metadata: { type: 'Collection(Edm.String)' }, results: todos } }, VB, { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
        log('Categorías agregadas a la columna Categoria.');
      }
    } catch (e) { log('No se pudo ampliar la lista de categorías (no es grave):', e.message.slice(0, 120)); }
  }

  if (CREAR_EJEMPLOS) {
    const items = (await get(`web/lists/getbytitle('${LISTA}')/items?$select=Id,Title&$top=500`)).value;
    const existentes = items.map(x => x.Title.toLowerCase());
    let nuevas = 0;
    for (const p of PREGUNTAS) {
      if (existentes.indexOf(p.t.toLowerCase()) < 0) {
        await post(`web/lists/getbytitle('${LISTA}')/items`, { Title: p.t, Respuesta: p.r, Categoria: p.c, Orden: p.o });
        nuevas++;
      }
    }
    log(`Preguntas de ejemplo cargadas: ${nuevas} nuevas de ${PREGUNTAS.length}.`);
  }

  // ---------- 2. Página SoporteTI.aspx ----------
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
  async function asegurarNombre(id, archivo) {
    const it = await get(`web/lists/getbytitle('Páginas del sitio')/items(${id})?$select=FileLeafRef`);
    if (it.FileLeafRef === archivo) { return; }
    const dir = '/sites/Intranet/SitePages/';
    await post(`web/getfilebyserverrelativeurl('${dir}${it.FileLeafRef}')/moveto(newurl='${dir}${archivo}',flags=1)`);
    log(`Página renombrada: ${it.FileLeafRef} -> ${archivo}`);
  }
  async function crearPagina(titulo, archivo, controles) {
    const ya = await get(`web/lists/getbytitle('Páginas del sitio')/items?$filter=FileLeafRef eq '${archivo}' or Title eq '${titulo}'&$select=Id,Title`);
    let id;
    if (ya.value.length) {
      id = ya.value[0].Id;
      const actual = await get(`sitepages/pages(${id})?$select=CanvasContent1`);
      if ((actual.CanvasContent1 || '').indexOf(controles[0].webPartId) !== -1) {
        // La página ya existe con el webpart: se vuelve a guardar para aplicar teléfono/horario actualizados.
        try { await post(`sitepages/pages(${id})/checkoutpage`, undefined, VB); } catch (e) { log('checkoutpage:', e.message); }
        await guardarYPublicar(id, titulo, controles.concat([ajustes]));
        await asegurarNombre(id, archivo);
        log(`Página ${titulo} actualizada.`);
        return;
      }
      log(`Se reutiliza el borrador vacío de la página ${titulo} (Id ${id}).`);
    } else {
      const creada = await post('sitepages/pages', { __metadata: { type: 'SP.Publishing.SitePage' }, Title: titulo, PageLayoutType: 'Home' }, VB);
      id = (creada.d || creada).Id;
    }
    await guardarYPublicar(id, titulo, controles.concat([ajustes]));
    await asegurarNombre(id, archivo);
    log(`Página creada y publicada: ${titulo}`);
  }

  await crearPagina('Soporte TI', 'SoporteTI.aspx', [
    control(1, 1, uuid(), WP.paginaWp, 'Soporte TI', 'Incidencias por correo, contacto de TI y preguntas frecuentes',
      {
        titulo: 'Soporte TI',
        textoIntro: '¿Tienes un problema con tu equipo, tu cuenta o una aplicación? Crea una incidencia en un clic o consulta las preguntas frecuentes.',
        correoIncidencias: CORREO,
        asuntoIncidencia: 'Incidencia: ',
        telefono: TELEFONO,
        horario: HORARIO,
        nombreLista: LISTA,
        urlDocumentos: '/sites/Intranet/SitePages/Documentos.aspx'
      })
  ]);

  // ---------- 3. Ajuste en el Inicio ----------
  if (PARCHAR_INICIO) {
    try {
      const it = (await get(`web/lists/getbytitle('Páginas del sitio')/items?$filter=FileLeafRef eq 'TopicHome.aspx'&$select=Id`)).value[0];
      const pg = await get(`sitepages/pages(${it.Id})?$select=CanvasContent1`);
      const ctrls = JSON.parse(pg.CanvasContent1);
      let cambios = 0;
      ctrls.forEach(c => {
        const d = c.webPartData;
        if (d && d.id === WP.accesos && d.properties && d.properties.urlSoporteTI !== URL_SOPORTE) { d.properties.urlSoporteTI = URL_SOPORTE; cambios++; }
      });
      if (cambios) {
        try { await post(`sitepages/pages(${it.Id})/checkoutpage`, undefined, VB); } catch (e) { log('checkoutpage:', e.message); }
        await guardarYPublicar(it.Id, 'Inicio', ctrls);
        log('Inicio actualizado: el acceso rápido "Soporte TI" ya apunta a la página nueva.');
      }
    } catch (e) { log('No se pudo ajustar el Inicio (no es grave, se puede hacer a mano):', e.message); }
  }

  log('LISTO ✅  ' + SITE + '/SitePages/SoporteTI.aspx');
})().catch(e => console.error('[Soporte TI] ERROR:', e));
