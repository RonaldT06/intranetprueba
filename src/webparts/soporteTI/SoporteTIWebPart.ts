import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export interface ISoporteTIWebPartProps {
  titulo: string;
  textoIntro: string;
  correoIncidencias: string;
  asuntoIncidencia: string;
  telefono: string;
  horario: string;
  nombreLista: string;
  urlDocumentos: string;
}

interface IPregunta {
  Id: number;
  Title: string;
  Respuesta?: string;
  Categoria?: string;
  Orden?: number;
}

const SIN_CATEGORIA = 'Otras';
const TODAS = 'Todas';

export default class SoporteTIWebPart extends BaseClientSideWebPart<ISoporteTIWebPartProps> {

  // 👉 El botón "Crear una incidencia" abre el correo del usuario dirigido a la dirección de incidencias de Informática,
  //    con una plantilla lista para completar (así se crean las incidencias en STEN).
  // 👉 Las preguntas frecuentes son filas de la lista "PreguntasTI": Title (pregunta), Respuesta (texto enriquecido),
  //    Categoria (opción) y Orden. Para agregar una pregunta basta añadir una fila.

  private _preguntas: IPregunta[] = [];
  private _categorias: string[] = [];
  private _categoriaActiva = TODAS;
  private _consulta = '';

  private _esc(valor: unknown): string {
    const texto: string = (valor === undefined || valor === null) ? '' : String(valor);
    return texto
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  private _norm(t: string): string {
    return (t || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').trim();
  }

  private _correo(): string {
    const c = (this.properties.correoIncidencias || 'incidencias.informatica@sten.es').trim();
    return /^[^\s@<>"']+@[^\s@<>"']+$/.test(c) ? c : 'incidencias.informatica@sten.es';
  }

  private _urlSegura(url: string): string {
    const u = (url || '').trim();
    return (/^https?:\/\//i.test(u) || (u.charAt(0) === '/' && u.charAt(1) !== '/')) ? u : '';
  }

  // Enlace mailto con asunto y plantilla para que la incidencia llegue completa.
  private _enlaceIncidencia(): string {
    const nombre = (this.context.pageContext.user && this.context.pageContext.user.displayName) || '';
    const cuerpo = [
      'Hola equipo de Informática,',
      '',
      'Nombre y apellidos: ' + nombre,
      'País / sede:',
      'Equipo o aplicación afectada:',
      'Descripción del problema (qué ocurre, desde cuándo y qué mensaje de error aparece; si puedes, adjunta una captura de pantalla):',
      '',
      '',
      'Urgencia (baja / media / alta):',
      'Teléfono de contacto (opcional):',
      '',
      'Gracias.'
    ].join('\r\n');
    const asunto = this.properties.asuntoIncidencia || 'Incidencia: ';
    return 'mailto:' + this._correo() + '?subject=' + encodeURIComponent(asunto) + '&body=' + encodeURIComponent(cuerpo);
  }

  // Limpia el HTML de las respuestas: solo etiquetas de texto básicas y enlaces http(s)/mailto.
  private _limpiarHtml(html: string): string {
    const permitidas = ['P', 'BR', 'UL', 'OL', 'LI', 'B', 'STRONG', 'I', 'EM', 'U', 'A', 'SPAN', 'DIV', 'H3', 'H4', 'CODE'];
    const doc = new DOMParser().parseFromString('<div>' + (html || '') + '</div>', 'text/html');
    const raiz = doc.body.firstChild as HTMLElement | null;
    if (!raiz) { return ''; }

    const limpiar = (nodo: Element): void => {
      Array.prototype.slice.call(nodo.children).forEach((hijo: Element) => {
        const etiqueta = hijo.tagName.toUpperCase();
        if (etiqueta === 'SCRIPT' || etiqueta === 'STYLE' || etiqueta === 'IFRAME' || etiqueta === 'OBJECT' || etiqueta === 'EMBED') {
          if (hijo.parentNode) { hijo.parentNode.removeChild(hijo); }
          return;
        }
        limpiar(hijo);
        if (permitidas.indexOf(etiqueta) === -1) {
          if (hijo.parentNode) { hijo.parentNode.replaceChild(doc.createTextNode(hijo.textContent || ''), hijo); }
          return;
        }
        const href = etiqueta === 'A' ? (hijo.getAttribute('href') || '').trim() : '';
        Array.prototype.slice.call(hijo.attributes).forEach((at: Attr) => { hijo.removeAttribute(at.name); });
        if (etiqueta === 'A') {
          if (/^(https?:|mailto:)/i.test(href) || (href.charAt(0) === '/' && href.charAt(1) !== '/')) {
            hijo.setAttribute('href', href);
            hijo.setAttribute('target', '_blank');
            hijo.setAttribute('rel', 'noopener noreferrer');
          }
        }
      });
    };
    limpiar(raiz);
    return raiz.innerHTML;
  }

  public render(): void {
    const titulo = this.properties.titulo || 'Soporte TI';
    const intro = this.properties.textoIntro || '';
    const correo = this._correo();
    const telefono = (this.properties.telefono || '').trim();
    const horario = (this.properties.horario || '').trim();
    const urlDocs = this._urlSegura(this.properties.urlDocumentos);

    const filaContacto = (icono: string, etiqueta: string, valor: string): string => `
      <div class="sti-dato">
        <span class="sti-dato-ico" aria-hidden="true">${icono}</span>
        <span><span class="sti-dato-et">${this._esc(etiqueta)}</span><span class="sti-dato-val">${valor}</span></span>
      </div>`;

    this.domElement.innerHTML = `
      <style>
        .sti { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; max-width: 1100px; margin: 0 auto; padding: 24px 16px 44px; color: #282323; box-sizing: border-box; }
        .sti h2 { margin: 0; font-size: 40px; font-weight: 700; letter-spacing: -.01em; color: #313131; }
        .sti-intro { margin: 8px 0 0; font-size: 18px; color: #4a4a4a; line-height: 1.5; max-width: 760px; }
        .sti-top { display: grid; grid-template-columns: 1.6fr 1fr; gap: 16px; margin-top: 22px; }
        .sti-cta { position: relative; overflow: hidden; border-radius: 20px; padding: 28px 28px 24px; color: #fff; background: linear-gradient(135deg, #282323 0%, #3a3434 60%, #4a2326 100%); }
        .sti-cta::after { content: ''; position: absolute; right: -50px; top: -50px; width: 190px; height: 190px; border-radius: 50%; background: rgba(215,13,23,.35); }
        .sti-cta > * { position: relative; z-index: 1; }
        .sti-cta h3 { margin: 0 0 6px; font-size: 22px; line-height: 1.25; color: #fff; }
        .sti-cta p { margin: 0 0 18px; font-size: 14px; color: #e6e1e1; line-height: 1.5; max-width: 520px; }
        .sti-btn { display: inline-flex; align-items: center; gap: 10px; background: #D70D17; color: #fff; font-weight: 700; font-size: 16px; padding: 13px 24px; border-radius: 50px; text-decoration: none; box-shadow: 0 6px 16px rgba(0,0,0,.3); transition: background .2s ease, transform .2s ease; }
        .sti-btn:hover { background: #b50b13; transform: translateY(-2px); color: #fff; }
        .sti-btn:focus-visible { outline: 3px solid #fff; outline-offset: 3px; }
        .sti-pasos { display: flex; flex-wrap: wrap; gap: 8px 22px; margin: 20px 0 0; padding: 0; list-style: none; font-size: 13px; color: #e6e1e1; }
        .sti-pasos li { display: flex; align-items: center; gap: 8px; }
        .sti-pasos b { display: inline-flex; align-items: center; justify-content: center; width: 22px; height: 22px; border-radius: 50%; background: rgba(255,255,255,.18); font-size: 12px; color: #fff; }
        .sti-nota { margin: 14px 0 0; font-size: 12px; color: #cfc8c8; }
        .sti-nota a { color: #fff; }
        .sti-contacto { background: #fff; border: 1px solid transparent; border-radius: 20px; padding: 22px 22px 18px; }
        .sti-contacto h3 { margin: 0 0 14px; font-size: 18px; color: #282323; display: flex; align-items: center; gap: 10px; }
        .sti-contacto h3::before { content: ''; width: 6px; height: 20px; background: #D70D17; border-radius: 3px; }
        .sti-dato { display: flex; align-items: flex-start; gap: 12px; padding: 10px 0; border-top: 1px solid #f0f0f0; }
        .sti-dato:first-of-type { border-top: 0; padding-top: 0; }
        .sti-dato-ico { flex: 0 0 auto; width: 34px; height: 34px; border-radius: 9px; background: #fbe9ea; color: #D70D17; display: flex; align-items: center; justify-content: center; }
        .sti-dato-ico svg { width: 18px; height: 18px; fill: none; stroke: currentColor; stroke-width: 2; stroke-linecap: round; stroke-linejoin: round; }
        .sti-dato-et { display: block; font-size: 11px; font-weight: 700; letter-spacing: .04em; text-transform: uppercase; color: #767171; }
        .sti-dato-val { display: block; font-size: 15px; color: #282323; overflow-wrap: anywhere; line-height: 1.4; }
        .sti-dato-val a { color: #D70D17; text-decoration: none; font-weight: 600; }
        .sti-dato-val a:hover { text-decoration: underline; }
        .sti-copiar { margin-top: 6px; background: #f5f5f5; border: 1px solid #dcdcdc; border-radius: 6px; padding: 4px 10px; font-size: 12px; font-family: inherit; cursor: pointer; color: #282323; }
        .sti-copiar:hover { border-color: #D70D17; color: #D70D17; }
        .sti-faq-cab { display: flex; flex-wrap: wrap; align-items: flex-end; justify-content: space-between; gap: 12px; margin-top: 34px; }
        .sti-faq-cab h3 { margin: 0; font-size: 22px; color: #282323; display: flex; align-items: center; gap: 10px; }
        .sti-faq-cab h3::before { content: ''; width: 6px; height: 24px; background: #D70D17; border-radius: 3px; }
        .sti-buscar { width: 280px; max-width: 100%; box-sizing: border-box; padding: 9px 12px; font-size: 14px; font-family: inherit; border: 1px solid #cfcfcf; border-radius: 14px; }
        .sti-buscar:focus { outline: 2px solid #D70D17; outline-offset: 1px; border-color: #D70D17; }
        .sti-chips { display: flex; flex-wrap: wrap; gap: 8px; margin: 14px 0 6px; }
        .sti-chip { border: 1px solid #d5d5d5; background: #fff; color: #282323; border-radius: 18px; padding: 6px 14px; font-size: 13px; font-family: inherit; cursor: pointer; transition: all .15s ease; }
        .sti-chip:hover { border-color: #D70D17; color: #D70D17; }
        .sti-chip.activa { background: #D70D17; border-color: #D70D17; color: #fff; }
        .sti-chip:focus-visible { outline: 3px solid #D70D17; outline-offset: 2px; }
        .sti-lista { margin-top: 8px; display: flex; flex-direction: column; gap: 10px; }
        .sti-q { background: #fff; border: 1px solid transparent; border-radius: 20px; overflow: hidden; transition: border-color .2s ease, box-shadow .2s ease; }
        .sti-q[open] { border-color: #D70D17; box-shadow: 0 4px 14px rgba(0,0,0,.08); }
        .sti-q summary { cursor: pointer; list-style: none; padding: 14px 18px; display: flex; align-items: center; gap: 12px; font-size: 15px; font-weight: 700; color: #282323; }
        .sti-q summary::-webkit-details-marker { display: none; }
        .sti-q summary:focus-visible { outline: 3px solid #D70D17; outline-offset: -3px; }
        .sti-q-t { flex: 1; min-width: 0; }
        .sti-q-cat { flex: 0 0 auto; font-size: 11px; font-weight: 600; color: #767171; background: #ececec; border-radius: 10px; padding: 2px 9px; }
        .sti-q-mas { flex: 0 0 auto; color: #D70D17; font-size: 20px; line-height: 1; transition: transform .2s ease; }
        .sti-q[open] .sti-q-mas { transform: rotate(45deg); }
        .sti-q-r { padding: 0 18px 16px; font-size: 14px; line-height: 1.6; color: #3a3636; }
        .sti-q-r p { margin: 0 0 8px; }
        .sti-q-r ul, .sti-q-r ol { margin: 4px 0 8px; padding-left: 22px; }
        .sti-q-r li { margin: 3px 0; }
        .sti-q-r a { color: #D70D17; }
        .sti-estado { text-align: center; color: #767171; font-size: 14px; padding: 26px 0; }
        .sti-docs { margin-top: 26px; display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 10px 16px; background: #f7f7f7; border: 1px solid transparent; border-radius: 20px; padding: 14px 18px; font-size: 14px; }
        .sti-docs a { color: #D70D17; font-weight: 700; text-decoration: none; }
        .sti-docs a:hover { text-decoration: underline; }
        @media (max-width: 800px) {
          .sti { padding: 16px 12px 36px; }
          .sti h2 { font-size: 30px; }
          .sti-top { grid-template-columns: 1fr; }
          .sti-cta { padding: 22px 18px; }
          .sti-cta h3 { font-size: 19px; }
          .sti-btn { width: 100%; box-sizing: border-box; justify-content: center; }
          .sti-buscar { width: 100%; }
          .sti-q summary { padding: 12px 14px; font-size: 14px; }
          .sti-q-cat { display: none; }
          .sti-q-r { padding: 0 14px 14px; }
        }
      </style>
      <div class="sti">
        <h2>${this._esc(titulo)}</h2>
        ${intro ? `<p class="sti-intro">${this._esc(intro)}</p>` : ''}

        <div class="sti-top">
          <div class="sti-cta">
            <h3>¿Necesitas ayuda de Informática?</h3>
            <p>Crea una incidencia con un clic: se abrirá tu correo con un mensaje listo para completar y enviar al departamento de TI.</p>
            <a class="sti-btn" href="${this._esc(this._enlaceIncidencia())}">
              <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 7l9 6 9-6"/></svg>
              Crear una incidencia
            </a>
            <ul class="sti-pasos">
              <li><b>1</b> Pulsa el botón</li>
              <li><b>2</b> Completa los datos</li>
              <li><b>3</b> Envía el correo</li>
            </ul>
            <p class="sti-nota">¿No se abre tu correo? Escribe directamente a <a href="mailto:${this._esc(correo)}">${this._esc(correo)}</a>.</p>
          </div>

          <div class="sti-contacto">
            <h3>Contacto y horario de TI</h3>
            ${filaContacto('<svg viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 7l9 6 9-6"/></svg>', 'Incidencias por correo',
              `<a href="mailto:${this._esc(correo)}">${this._esc(correo)}</a><br /><button type="button" class="sti-copiar" id="sti-copiar">Copiar dirección</button>`)}
            ${telefono ? filaContacto('<svg viewBox="0 0 24 24"><path d="M22 16.9v3a2 2 0 0 1-2.2 2 19.8 19.8 0 0 1-8.6-3.1 19.5 19.5 0 0 1-6-6A19.8 19.8 0 0 1 2.1 4.2 2 2 0 0 1 4.1 2h3a2 2 0 0 1 2 1.7c.1 1 .4 1.9.7 2.8a2 2 0 0 1-.5 2.1L8.1 9.9a16 16 0 0 0 6 6l1.3-1.3a2 2 0 0 1 2.1-.4c.9.3 1.8.6 2.8.7a2 2 0 0 1 1.7 2z"/></svg>', 'Teléfono', this._esc(telefono)) : ''}
            ${horario ? filaContacto('<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></svg>', 'Horario de atención', this._esc(horario)) : ''}
          </div>
        </div>

        <div class="sti-faq-cab">
          <h3>Preguntas frecuentes y guías</h3>
          <input class="sti-buscar" id="sti-buscar" type="search" placeholder="Buscar una pregunta..." aria-label="Buscar en las preguntas frecuentes" />
        </div>
        <div class="sti-chips" id="sti-chips"></div>
        <div id="sti-faq"><p class="sti-estado">Cargando preguntas frecuentes...</p></div>

        ${urlDocs ? `<div class="sti-docs"><span>¿Buscas un manual o una guía paso a paso?</span><a href="${this._esc(urlDocs)}">Ver manuales en Documentos →</a></div>` : ''}
      </div>
    `;

    const q = this.domElement.querySelector('#sti-buscar') as HTMLInputElement | null;
    if (q) { q.addEventListener('input', () => { this._consulta = q.value; this._pintarFaq(); }); }

    const chips = this.domElement.querySelector('#sti-chips');
    if (chips) {
      chips.addEventListener('click', (ev: Event) => {
        const el = (ev.target as HTMLElement).closest('.sti-chip') as HTMLElement | null;
        if (el) {
          this._categoriaActiva = el.getAttribute('data-cat') || TODAS;
          this._pintarChips();
          this._pintarFaq();
        }
      });
    }

    const copiar = this.domElement.querySelector('#sti-copiar') as HTMLButtonElement | null;
    if (copiar) {
      copiar.addEventListener('click', () => {
        const restaurar = (): void => { window.setTimeout(() => { copiar.textContent = 'Copiar dirección'; }, 1800); };
        if (navigator.clipboard && navigator.clipboard.writeText) {
          navigator.clipboard.writeText(correo).then(() => { copiar.textContent = '¡Copiada!'; restaurar(); })
            .catch(() => { copiar.textContent = 'No se pudo copiar'; restaurar(); });
        } else {
          copiar.textContent = 'No se pudo copiar'; restaurar();
        }
      });
    }

    this._cargar();
  }

  private _get<T>(endpoint: string): Promise<T> {
    return this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1)
      .then((r: SPHttpClientResponse) => {
        if (!r.ok) { throw new Error(`${r.status} ${r.statusText}`); }
        return r.json();
      });
  }

  private _fetchPreguntas(conCampos: boolean): Promise<IPregunta[]> {
    const lista = this.properties.nombreLista || 'PreguntasTI';
    const campos = ['Id', 'Title'];
    if (conCampos) { campos.push('Respuesta', 'Categoria', 'Orden'); }
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${lista}')/items?$select=${campos.join(',')}&$top=500`;
    return this._get<{ value: IPregunta[] }>(endpoint).then(d => d.value);
  }

  private _fetchCategorias(): Promise<string[]> {
    const lista = this.properties.nombreLista || 'PreguntasTI';
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${lista}')/fields/getbyinternalnameortitle('Categoria')?$select=Choices`;
    return this._get<{ Choices?: string[] }>(endpoint).then(d => d.Choices || []).catch(() => []);
  }

  private _cargar(): void {
    Promise.all([
      this._fetchPreguntas(true).catch(() => this._fetchPreguntas(false)),
      this._fetchCategorias()
    ]).then(([preguntas, categorias]) => {
      this._preguntas = preguntas;
      const extra: string[] = [];
      preguntas.forEach(p => {
        const c = p.Categoria || SIN_CATEGORIA;
        if (categorias.indexOf(c) === -1 && extra.indexOf(c) === -1) { extra.push(c); }
      });
      this._categorias = categorias.concat(extra);
      this._pintarChips();
      this._pintarFaq();
    }).catch((error) => {
      const c = this.domElement.querySelector('#sti-faq');
      if (c) { c.innerHTML = '<p class="sti-estado">No se pudieron cargar las preguntas frecuentes.</p>'; }
      console.error('Error cargando preguntas de soporte TI:', error);
    });
  }

  private _pintarChips(): void {
    const caja = this.domElement.querySelector('#sti-chips') as HTMLDivElement | null;
    if (!caja) { return; }
    const usadas = this._categorias.filter(c => this._preguntas.some(p => (p.Categoria || SIN_CATEGORIA) === c));
    if (usadas.length < 2) { caja.innerHTML = ''; return; }
    caja.innerHTML = [TODAS].concat(usadas).map(c =>
      `<button type="button" class="sti-chip${c === this._categoriaActiva ? ' activa' : ''}" data-cat="${this._esc(c)}">${this._esc(c)}</button>`
    ).join('');
  }

  private _pintarFaq(): void {
    const caja = this.domElement.querySelector('#sti-faq') as HTMLDivElement | null;
    if (!caja) { return; }
    const q = this._norm(this._consulta);
    const filtradas = this._preguntas
      .filter(p => this._categoriaActiva === TODAS || (p.Categoria || SIN_CATEGORIA) === this._categoriaActiva)
      .filter(p => !q || this._norm([p.Title, (p.Respuesta || '').replace(/<[^>]*>/g, ' '), p.Categoria].join(' ')).indexOf(q) !== -1)
      .sort((a, b) => {
        const ia = this._categorias.indexOf(a.Categoria || SIN_CATEGORIA);
        const ib = this._categorias.indexOf(b.Categoria || SIN_CATEGORIA);
        if (ia !== ib) { return ia - ib; }
        const oa = typeof a.Orden === 'number' ? a.Orden : 9999;
        const ob = typeof b.Orden === 'number' ? b.Orden : 9999;
        return oa !== ob ? oa - ob : String(a.Title).localeCompare(String(b.Title), 'es');
      });

    if (!filtradas.length) {
      caja.innerHTML = `<p class="sti-estado">${this._preguntas.length ? 'Ninguna pregunta coincide con tu búsqueda. Si no encuentras la respuesta, crea una incidencia.' : 'Todavía no hay preguntas frecuentes cargadas.'}</p>`;
      return;
    }

    caja.innerHTML = `<div class="sti-lista">${filtradas.map(p => `
      <details class="sti-q">
        <summary>
          <span class="sti-q-t">${this._esc(p.Title)}</span>
          ${p.Categoria ? `<span class="sti-q-cat">${this._esc(p.Categoria)}</span>` : ''}
          <span class="sti-q-mas" aria-hidden="true">+</span>
        </summary>
        <div class="sti-q-r">${p.Respuesta ? this._limpiarHtml(p.Respuesta) : '<p>Sin respuesta todavía.</p>'}</div>
      </details>`).join('')}</div>`;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Configuración de Soporte TI' },
          groups: [
            {
              groupName: 'General',
              groupFields: [
                PropertyPaneTextField('titulo', { label: 'Título' }),
                PropertyPaneTextField('textoIntro', { label: 'Texto de introducción (opcional)', multiline: true }),
                PropertyPaneTextField('nombreLista', { label: 'Lista de preguntas frecuentes' }),
                PropertyPaneTextField('urlDocumentos', { label: 'Enlace "Ver manuales" (vacío = ocultar)' })
              ]
            },
            {
              groupName: 'Incidencias y contacto',
              groupFields: [
                PropertyPaneTextField('correoIncidencias', { label: 'Correo de incidencias' }),
                PropertyPaneTextField('asuntoIncidencia', { label: 'Asunto inicial del correo' }),
                PropertyPaneTextField('telefono', { label: 'Teléfono / extensión (opcional)' }),
                PropertyPaneTextField('horario', { label: 'Horario de atención (opcional)' })
              ]
            }
          ]
        }
      ]
    };
  }
}
