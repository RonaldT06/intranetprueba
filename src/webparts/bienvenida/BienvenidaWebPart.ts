import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';

import logoOutlook from './assets/outlook.png';
import logoTeams from './assets/teams.png';
import logoOneDrive from './assets/onedrive.png';
import logoSic4 from './assets/sic4.png';
import logoZoho from './assets/zoho.png';
import logoTickets from './assets/tickets.png';
import logoDocuware from './assets/docuware.png';
import fotoHero from './assets/hero-obra.jpg';

export interface IBienvenidaWebPartProps {
  description: string;
  subtitulo: string;
  textoBoton: string;
  urlBoton: string;
  imagenFondo: string;
  nombreLista: string;
}

interface IQuickLink {
  label: string;
  url: string;
  logo: string;
}

// Fila de la lista AplicacionesSTEN (solo las columnas que usa la portada)
interface IFilaPortada {
  Title: string;
  Enlace?: { Url?: string } | string | null;
  Logo?: { Url?: string } | string | null;
}

// Logos que vienen dentro del paquete; se detectan por el nombre de la aplicación (igual que en la página Aplicaciones)
const LOGOS_INCLUIDOS: Array<{ clave: string; logo: string }> = [
  { clave: 'sic4', logo: logoSic4 },
  { clave: 'zoho', logo: logoZoho },
  { clave: 'docuware', logo: logoDocuware },
  { clave: 'incidencias', logo: logoTickets },
  { clave: 'outlook', logo: logoOutlook },
  { clave: 'teams', logo: logoTeams },
  { clave: 'onedrive', logo: logoOneDrive }
];

export default class BienvenidaWebPart extends BaseClientSideWebPart<IBienvenidaWebPartProps> {

  // 👉 Portada del Inicio, al estilo de la web de STEN: foto de obra con velo oscuro, título grande,
  //    botón rojo redondeado y la fila de aplicaciones de uso diario. Las tarjetas de "Accesos rápidos"
  //    se montan sobre el borde inferior (margen negativo en ese webpart), por eso abajo queda un espacio libre.

  // 👉 Los accesos salen de la lista AplicacionesSTEN: se muestran las filas con "Portada" = Sí, en el orden de "OrdenPortada".
  //    Esta lista fija es el respaldo: se usa mientras carga, y si la lista falla, no existe o no tiene ninguna marcada.
  private quickLinks: IQuickLink[] = [
    { label: 'Outlook',     url: 'https://outlook.office.com/mail/', logo: logoOutlook },
    { label: 'Teams',       url: 'https://teams.microsoft.com/', logo: logoTeams },
    { label: 'OneDrive',    url: 'https://office.com/onedrive', logo: logoOneDrive },
    { label: 'SIC4',        url: 'https://sic4.sten.es', logo: logoSic4 },
    { label: 'ZOHO CRM',    url: 'https://crm.zoho.eu', logo: logoZoho },
    { label: 'Incidencias', url: 'https://stentic.atlassian.net/servicedesk/customer/portals', logo: logoTickets },
    { label: 'Docuware',    url: 'https://docuware.sten.es/Docuware/PlatformRO/WebClient', logo: logoDocuware },
  ];

  private _esc(valor: unknown): string {
    const texto: string = (valor === undefined || valor === null) ? '' : String(valor);
    return texto
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  private _urlSegura(url: string, porDefecto: string): string {
    const u = (url || '').trim();
    if (!u) { return porDefecto; }
    return (/^https?:\/\//i.test(u) || (u.charAt(0) === '/' && u.charAt(1) !== '/')) ? u : porDefecto;
  }

  private _norm(t: string): string {
    return (t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  }

  private _valorUrl(v: unknown): string {
    if (!v) { return ''; }
    if (typeof v === 'object') { return String((v as { Url?: string }).Url || '').trim(); }
    const t = String(v).trim();
    if (t.charAt(0) === '{') {
      try {
        const o = JSON.parse(t) as { serverRelativeUrl?: string; serverUrl?: string; fileName?: string };
        if (o.serverRelativeUrl) { return o.serverRelativeUrl; }
        if (o.serverUrl && o.fileName) { return o.serverUrl + '/' + o.fileName; }
      } catch (e) { return ''; }
      return '';
    }
    return t;
  }

  // Enlace de la aplicación: acepta http(s) o rutas del sitio; si viene sin https:// (ej. sic4.sten.es) se le agrega.
  private _enlaceDe(v: unknown): string {
    let u = this._valorUrl(v);
    if (!u) { return ''; }
    if (!/^https?:\/\//i.test(u) && u.charAt(0) !== '/' && u.indexOf('.') > 0 && !/^[a-z][a-z0-9+.-]*:/i.test(u)) { u = 'https://' + u; }
    return this._urlSegura(u, '');
  }

  // Si el logo se pegó como "vínculo para compartir" de SharePoint (https://…/:i:/s/Sitio/Token?e=…), esa dirección abre una
  // página, no la imagen (por eso se veía el ícono roto). Con download=1 devuelve el archivo de imagen.
  private _urlDeImagenCompartida(url: string): string {
    if (/^https?:\/\/[^/]+\/:[a-z]:\//i.test(url) && !/[?&]download=1/i.test(url)) {
      return url + (url.indexOf('?') >= 0 ? '&' : '?') + 'download=1';
    }
    return url;
  }

  private _logoDe(fila: IFilaPortada): string {
    const propio = this._urlSegura(this._valorUrl(fila.Logo), '');
    if (propio) { return this._urlDeImagenCompartida(propio); }
    const n = this._norm(fila.Title);
    for (let i = 0; i < LOGOS_INCLUIDOS.length; i++) {
      if (n.indexOf(LOGOS_INCLUIDOS[i].clave) !== -1) { return LOGOS_INCLUIDOS[i].logo; }
    }
    return '';
  }

  private _htmlAccesos(): string {
    return this.quickLinks
      .map(link => {
        const inicial = (link.label || '?').trim().charAt(0).toUpperCase();
        const logo = link.logo
          ? `<img class="bv-app-logo" src="${this._esc(link.logo)}" alt="" decoding="async" />`
          : `<span class="bv-app-ini" aria-hidden="true">${this._esc(inicial)}</span>`;
        return `
        <a class="bv-app" href="${this._esc(link.url)}" target="_blank" rel="noopener noreferrer">
          ${logo}
          <span class="bv-app-label">${this._esc(link.label)}</span>
        </a>`;
      })
      .join('');
  }

  private _pedidoAccesos: number = 0;

  // Caché de los accesos en el navegador: la portada los pinta al instante con lo de la visita anterior
  // y luego se actualizan en segundo plano si cambió algo en la lista.
  private _claveCache(): string {
    return 'sten-accesos:' + this.context.pageContext.web.absoluteUrl + ':' + (this.properties.nombreLista || 'AplicacionesSTEN');
  }

  private _leerCache(): IQuickLink[] {
    try {
      const txt = window.localStorage.getItem(this._claveCache());
      const dato = txt ? JSON.parse(txt) : null;
      if (!Array.isArray(dato)) { return []; }
      return dato.filter((a: IQuickLink) => a && typeof a.label === 'string' && typeof a.url === 'string' && /^(https?:\/\/|\/[^/])/i.test(a.url));
    } catch (e) { return []; }
  }

  private _guardarCache(accesos: IQuickLink[]): void {
    try {
      if (accesos.length) { window.localStorage.setItem(this._claveCache(), JSON.stringify(accesos)); }
      else { window.localStorage.removeItem(this._claveCache()); }
    } catch (e) { /* almacenamiento bloqueado: se sigue sin caché */ }
  }

  private _cargarAccesos(): void {
    const pedido = ++this._pedidoAccesos;
    const lista = (this.properties.nombreLista || 'AplicacionesSTEN').replace(/'/g, "''");
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(lista)}')/items`
      + `?$select=Title,Enlace,Logo&$filter=Portada eq 1&$orderby=OrdenPortada asc,Title asc&$top=24`;
    this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then(r => { if (!r.ok) { throw new Error('HTTP ' + r.status); } return r.json(); })
      .then((datos: { value?: IFilaPortada[] }) => {
        if (pedido !== this._pedidoAccesos) { return; }   // llegó una respuesta vieja
        const accesos: IQuickLink[] = [];
        (datos.value || []).forEach(f => {
          const enlace = this._enlaceDe(f.Enlace);
          if (f.Title && enlace) { accesos.push({ label: f.Title, url: enlace, logo: this._logoDe(f) }); }
        });
        if (!accesos.length) { this._guardarCache([]); return; }   // nada marcado: se queda la lista de respaldo
        const igual = JSON.stringify(accesos) === JSON.stringify(this.quickLinks);
        this._guardarCache(accesos);
        if (igual) { return; }                            // ya estaba pintado igual desde la caché: no se parpadea
        this.quickLinks = accesos;
        const cont = this.domElement.querySelector('.bv-apps');
        if (cont) { cont.innerHTML = this._htmlAccesos(); }
        this._ajustarAnchoCompleto();
      })
      .catch(() => { /* sin lista o sin columna Portada: se mantiene la lista de respaldo */ });
  }

  public render(): void {
    const nombre: string = this.context.pageContext.user.displayName;
    const primerNombre = (nombre || '').split(/\s+/)[0] || nombre;
    const subtitulo = this.properties.subtitulo !== undefined
      ? this.properties.subtitulo
      : 'Noticias, áreas, documentos y aplicaciones de STEN, en un solo lugar.';
    const textoBoton = this.properties.textoBoton !== undefined ? this.properties.textoBoton : 'Ver noticias';
    const urlBoton = this._urlSegura(this.properties.urlBoton, '/sites/Intranet/SitePages/Noticias.aspx');
    const fondo = this._urlSegura(this.properties.imagenFondo, fotoHero);

    const enCache = this._leerCache();
    if (enCache.length) { this.quickLinks = enCache; }
    const linksHtml = this._htmlAccesos();

    this.domElement.innerHTML = `
      <style>
        .bv { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; position: relative; box-sizing: border-box; }
        .bv-hero { position: relative; overflow: hidden; color: #fff; background-color: #231f1f; background-size: cover; background-position: center 35%;
          min-height: 620px; box-sizing: border-box; }
        .bv-hero::before { content: ''; position: absolute; inset: 0; background: linear-gradient(90deg, rgba(20,17,17,.92) 0%, rgba(20,17,17,.70) 48%, rgba(20,17,17,.28) 100%); }
        .bv-hero::after { content: ''; position: absolute; left: 0; right: 0; bottom: 0; height: 300px; background: linear-gradient(0deg, rgba(20,17,17,.88) 0%, rgba(20,17,17,.45) 55%, rgba(20,17,17,0) 100%); pointer-events: none; }
        .bv-in { position: relative; z-index: 1; max-width: 1268px; margin: 0 auto; padding: 96px 32px 200px; box-sizing: border-box; }
        .bv-eyebrow { margin: 0 0 14px; font-size: 16px; letter-spacing: .02em; color: rgba(255,255,255,.8); }
        .bv-titulo { margin: 0; font-size: clamp(34px, 5.4vw, 64px); line-height: 1.04; font-weight: 700; color: #fff; max-width: 760px; letter-spacing: -.01em; overflow-wrap: anywhere; }
        .bv-sub { margin: 16px 0 0; font-size: clamp(17px, 2vw, 24px); line-height: 1.35; color: rgba(255,255,255,.92); max-width: 640px; }
        .bv-boton { display: inline-block; margin-top: 28px; background: #DA1F26; color: #fff; font-size: 19px; font-weight: 500; text-decoration: none; padding: 15px 52px; border-radius: 50px; transition: background .2s ease, transform .2s ease; }
        .bv-boton:hover { background: #b50b13; color: #fff; transform: translateY(-2px); }
        .bv-boton:focus-visible { outline: 3px solid #fff; outline-offset: 3px; }
        .bv-apps { display: flex; flex-wrap: wrap; gap: 14px; margin-top: 38px; }
        .bv-app { display: flex; align-items: center; gap: 12px; background: rgba(255,255,255,.97); border-radius: 50px; padding: 10px 24px 10px 11px; text-decoration: none; color: #313131; font-size: 16px; font-weight: 600; box-shadow: 0 4px 14px rgba(0,0,0,.18); transition: transform .2s ease, box-shadow .2s ease; }
        .bv-app:hover { transform: translateY(-2px); box-shadow: 0 8px 18px rgba(0,0,0,.3); }
        .bv-app:focus-visible { outline: 3px solid #DA1F26; outline-offset: 2px; }
        .bv-app-logo { width: 38px; height: 38px; object-fit: contain; flex: 0 0 auto; }
        .bv-app-ini { width: 38px; height: 38px; border-radius: 50%; background: #D70D17; color: #fff; display: inline-flex; align-items: center; justify-content: center; font-size: 17px; font-weight: 700; flex: 0 0 auto; }
        @media (max-width: 700px) {
          .bv-hero { min-height: 0; }
          .bv-in { padding: 40px 20px 110px; }
          .bv-hero::before { background: linear-gradient(180deg, rgba(20,17,17,.80) 0%, rgba(20,17,17,.62) 100%); }
          .bv-boton { display: block; text-align: center; padding: 14px 20px; font-size: 17px; }
          .bv-apps { display: grid; grid-template-columns: repeat(2, 1fr); gap: 10px; margin-top: 24px; }
          .bv-app { border-radius: 16px; padding: 9px 12px 9px 10px; font-size: 14px; gap: 10px; }
          .bv-app-logo, .bv-app-ini { width: 32px; height: 32px; }
        }
        @media (prefers-reduced-motion: reduce) { .bv-boton, .bv-app { transition: none; } }
      </style>
      <div class="bv">
        <div class="bv-hero" style="background-image:url('${this._esc(fondo)}')">
         <div class="bv-in">
          <p class="bv-eyebrow">Intranet STEN</p>
          <h2 class="bv-titulo">Bienvenido, ${this._esc(primerNombre)}</h2>
          ${subtitulo ? `<p class="bv-sub">${this._esc(subtitulo)}</p>` : ''}
          ${textoBoton ? `<a class="bv-boton" href="${this._esc(urlBoton)}">${this._esc(textoBoton)}</a>` : ''}
          <div class="bv-apps">${linksHtml}</div>
         </div>
        </div>
      </div>
    `;
    this._ajustarAnchoCompleto();
    window.requestAnimationFrame(() => this._ajustarAnchoCompleto());
    window.setTimeout(() => this._ajustarAnchoCompleto(), 400);
    this._escucharCambiosDeTamano();
    this._cargarAccesos();
  }

  // 👉 Ancho completo: en modo lectura el hero se extiende de borde a borde de la página (como la web de STEN),
  //    aunque esté en una sección normal. Si ya está en una sección de "ancho completo" el ajuste es 0 y no molesta.
  //    En modo edición se queda en la columna para no tapar las barras de edición de SharePoint.
  private _regionDeContenido(): HTMLElement | null {
    return document.querySelector('[data-automation-id="contentScrollRegion"]') as HTMLElement | null;
  }

  private _ajustarAnchoCompleto(): void {
    const bv = this.domElement.querySelector('.bv') as HTMLElement | null;
    if (!bv) { return; }
    bv.style.marginLeft = '0';
    bv.style.width = 'auto';
    if (this.displayMode === DisplayMode.Edit) { return; }
    const region = this._regionDeContenido();
    if (!region) { return; }
    const izquierdaRegion = region.getBoundingClientRect().left;
    const izquierdaBv = bv.getBoundingClientRect().left;
    bv.style.marginLeft = (izquierdaRegion - izquierdaBv) + 'px';
    bv.style.width = region.clientWidth + 'px';
  }

  private _alCambiarTamano = (): void => { this._ajustarAnchoCompleto(); };
  private _observador: ResizeObserver | undefined;

  private _escucharCambiosDeTamano(): void {
    if (this._observador) { return; }
    window.addEventListener('resize', this._alCambiarTamano);
    const region = this._regionDeContenido();
    if (region && typeof ResizeObserver !== 'undefined') {
      this._observador = new ResizeObserver(() => this._ajustarAnchoCompleto());
      this._observador.observe(region);
    }
  }

  protected onDispose(): void {
    window.removeEventListener('resize', this._alCambiarTamano);
    if (this._observador) { this._observador.disconnect(); this._observador = undefined; }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Portada del Inicio' },
          groups: [
            {
              groupName: 'Contenido',
              groupFields: [
                PropertyPaneTextField('subtitulo', { label: 'Subtítulo', multiline: true }),
                PropertyPaneTextField('textoBoton', { label: 'Texto del botón (vacío = sin botón)' }),
                PropertyPaneTextField('urlBoton', { label: 'URL del botón' }),
                PropertyPaneTextField('imagenFondo', { label: 'Foto de fondo (URL, vacío = foto incluida)' })
              ]
            },
            {
              groupName: 'Accesos de la portada',
              groupFields: [
                PropertyPaneTextField('nombreLista', { label: 'Lista de aplicaciones (vacío = AplicacionesSTEN)' })
              ]
            }
          ]
        }
      ]
    };
  }
}
