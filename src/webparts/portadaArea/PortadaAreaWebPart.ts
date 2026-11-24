import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';

import logoOutlook from './assets/outlook.png';
import logoTeams from './assets/teams.png';
import logoOneDrive from './assets/onedrive.png';
import logoSic4 from './assets/sic4.png';
import logoZoho from './assets/zoho.png';
import fotoHero from './assets/hero-obra.jpg';
import fotoDocumentos from './assets/tile-documentos.jpg';
import fotoAplicaciones from './assets/tile-aplicaciones.jpg';

export interface IPortadaAreaWebPartProps {
  etiqueta: string;
  titulo: string;
  subtitulo: string;
  textoBoton: string;
  urlBoton: string;
  urlDocumentos: string;
  urlAplicaciones: string;
  imagenFondo: string;
  introTitulo: string;
  introTexto: string;
}

interface IQuickLink {
  label: string;
  url: string;
  logo: string;
}

export default class PortadaAreaWebPart extends BaseClientSideWebPart<IPortadaAreaWebPartProps> {

  // 👉 Portada reutilizable para el sitio de un área (por ejemplo Customer Service Colombia): hero a ancho completo
  //    con el mismo estilo del Inicio, dos tarjetas grandes (Documentos y Aplicaciones) montadas sobre el borde
  //    inferior y una tarjeta con el texto de introducción, que se edita desde el panel de propiedades.
  //    Las direcciones vacías se calculan solas a partir del sitio donde está la página.

  private quickLinks: IQuickLink[] = [
    { label: 'Outlook',   url: 'https://outlook.office.com/mail/', logo: logoOutlook },
    { label: 'Teams',     url: 'https://teams.microsoft.com/', logo: logoTeams },
    { label: 'OneDrive',  url: 'https://office.com/onedrive', logo: logoOneDrive },
    { label: 'SIC4',      url: 'https://sic4.sten.es', logo: logoSic4 },
    { label: 'Zoho Sign', url: 'https://sign.zoho.eu', logo: logoZoho },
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

  public render(): void {
    const p = this.properties;
    const sitio = this.context.pageContext.web.serverRelativeUrl.replace(/\/$/, '');
    const urlDocs = this._urlSegura(p.urlDocumentos, `${sitio}/SitePages/Documentos.aspx`);
    const urlApps = this._urlSegura(p.urlAplicaciones, `${sitio}/SitePages/Aplicaciones.aspx`);
    const urlBoton = this._urlSegura(p.urlBoton, urlDocs);
    const etiqueta = p.etiqueta !== undefined ? p.etiqueta : 'Intranet STEN';
    const titulo = p.titulo || this.context.pageContext.web.title;
    const textoBoton = p.textoBoton !== undefined ? p.textoBoton : 'Ver documentos';
    const fondo = this._urlSegura(p.imagenFondo, fotoHero);
    const introTitulo = p.introTitulo !== undefined ? p.introTitulo : 'Introducción';
    const parrafos = (p.introTexto || '').split(/\n\s*\n|\n/).map(t => t.trim()).filter(t => t);

    const pills = this.quickLinks
      .map(l => `<a class="pa-app" href="${this._esc(l.url)}" target="_blank" rel="noopener noreferrer">
          <img class="pa-app-logo" src="${this._esc(l.logo)}" alt="" /><span>${this._esc(l.label)}</span></a>`)
      .join('');

    const tarjeta = (eyebrow: string, label: string, texto: string, url: string, foto: string): string => `
      <a class="pa-card" href="${this._esc(url)}" style="background-image:url('${this._esc(foto)}')" aria-label="${this._esc(label)}">
        <span class="pa-velo" aria-hidden="true"></span>
        <span class="pa-card-txt">
          <span class="pa-card-eyebrow">${this._esc(eyebrow)}</span>
          <span class="pa-card-titulo">${this._esc(label)}</span>
          <span class="pa-card-sub">${this._esc(texto)}</span>
        </span>
        <span class="pa-mas" aria-hidden="true">+</span>
      </a>`;

    this.domElement.innerHTML = `
      <style>
        .pa { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; position: relative; box-sizing: border-box; color: #313131; }
        .pa-hero { position: relative; overflow: hidden; color: #fff; background-color: #231f1f; background-size: cover; background-position: center 35%; min-height: 560px; box-sizing: border-box; }
        .pa-hero::before { content: ''; position: absolute; inset: 0; background: linear-gradient(90deg, rgba(20,17,17,.92) 0%, rgba(20,17,17,.70) 48%, rgba(20,17,17,.28) 100%); }
        .pa-in { position: relative; max-width: 1268px; margin: 0 auto; padding: 92px 32px 190px; box-sizing: border-box; }
        .pa-eyebrow { margin: 0 0 14px; font-size: 16px; letter-spacing: .02em; color: rgba(255,255,255,.8); }
        .pa-titulo { margin: 0; font-size: clamp(34px, 5.4vw, 64px); line-height: 1.04; font-weight: 700; color: #fff; max-width: 820px; letter-spacing: -.01em; overflow-wrap: anywhere; }
        .pa-sub { margin: 16px 0 0; font-size: clamp(17px, 2vw, 24px); line-height: 1.35; color: rgba(255,255,255,.92); max-width: 660px; }
        .pa-boton { display: inline-block; margin-top: 28px; background: #DA1F26; color: #fff; font-size: 19px; font-weight: 500; text-decoration: none; padding: 15px 52px; border-radius: 50px; transition: background .2s ease, transform .2s ease; }
        .pa-boton:hover { background: #b50b13; color: #fff; transform: translateY(-2px); }
        .pa-boton:focus-visible { outline: 3px solid #fff; outline-offset: 3px; }
        .pa-apps { display: flex; flex-wrap: wrap; gap: 10px; margin-top: 36px; }
        .pa-app { display: flex; align-items: center; gap: 9px; background: rgba(255,255,255,.96); border-radius: 50px; padding: 7px 16px 7px 8px; text-decoration: none; color: #313131; font-size: 13px; font-weight: 600; transition: transform .2s ease, box-shadow .2s ease; }
        .pa-app:hover { transform: translateY(-2px); box-shadow: 0 8px 18px rgba(0,0,0,.3); }
        .pa-app:focus-visible { outline: 3px solid #DA1F26; outline-offset: 2px; }
        .pa-app-logo { width: 28px; height: 28px; object-fit: contain; flex: 0 0 auto; }
        .pa-cuerpo { position: relative; z-index: 3; max-width: 1268px; margin: -110px auto 0; padding: 0 32px 48px; box-sizing: border-box; }
        .pa-grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 20px; }
        .pa-card { position: relative; display: block; min-height: 340px; border-radius: 20px; overflow: hidden; background-color: #313131; background-size: cover; background-position: center; text-decoration: none; color: #fff; box-shadow: 0 10px 30px rgba(0,0,0,.18); transition: transform .3s ease, box-shadow .3s ease; }
        .pa-card:hover { transform: translateY(-6px); box-shadow: 0 18px 40px rgba(0,0,0,.24); }
        .pa-card:focus-visible { outline: 4px solid #D70D17; outline-offset: 3px; }
        .pa-velo { position: absolute; inset: 0; background: linear-gradient(180deg, rgba(20,17,17,0) 0%, rgba(20,17,17,.38) 45%, rgba(20,17,17,.92) 100%); transition: background .3s ease; }
        .pa-card:hover .pa-velo { background: linear-gradient(180deg, rgba(215,13,23,.12) 0%, rgba(140,8,14,.55) 45%, rgba(110,5,10,.94) 100%); }
        .pa-card-txt { position: absolute; left: 0; right: 76px; bottom: 0; padding: 24px; display: flex; flex-direction: column; gap: 6px; }
        .pa-card-eyebrow { font-size: 15px; color: rgba(255,255,255,.82); }
        .pa-card-titulo { font-size: 34px; line-height: 1.1; font-weight: 700; color: #fff; }
        .pa-card-sub { font-size: 15px; line-height: 1.4; color: rgba(255,255,255,.9); }
        .pa-mas { position: absolute; right: 20px; bottom: 22px; width: 44px; height: 44px; border-radius: 50%; background: #fff; color: #D70D17; font-size: 28px; line-height: 44px; text-align: center; transition: transform .3s ease, background .3s ease, color .3s ease; }
        .pa-card:hover .pa-mas { transform: rotate(90deg); background: #D70D17; color: #fff; }
        .pa-intro { margin-top: 20px; background: #fff; border-radius: 20px; padding: 36px 40px; }
        .pa-intro h2 { margin: 0 0 14px; font-size: 38px; font-weight: 700; letter-spacing: -.01em; color: #313131; }
        .pa-intro p { margin: 0 0 12px; font-size: 18px; line-height: 1.6; color: #4a4a4a; max-width: 880px; }
        .pa-intro p:last-child { margin-bottom: 0; }
        @media (max-width: 700px) {
          .pa-hero { min-height: 0; }
          .pa-in { padding: 40px 20px 110px; }
          .pa-boton { display: block; text-align: center; padding: 14px 20px; font-size: 17px; }
          .pa-apps { display: grid; grid-template-columns: repeat(2, 1fr); gap: 8px; margin-top: 24px; }
          .pa-app { border-radius: 14px; padding: 8px 10px; }
          .pa-cuerpo { margin-top: -60px; padding: 0 12px 32px; }
          .pa-grid { grid-template-columns: 1fr; gap: 14px; }
          .pa-card { min-height: 240px; }
          .pa-card-titulo { font-size: 28px; }
          .pa-intro { padding: 24px 20px; }
          .pa-intro h2 { font-size: 30px; }
          .pa-intro p { font-size: 16px; }
        }
        @media (prefers-reduced-motion: reduce) { .pa-boton, .pa-app, .pa-card, .pa-mas, .pa-velo { transition: none; } .pa-card:hover { transform: none; } }
      </style>
      <div class="pa">
        <div class="pa-hero" style="background-image:url('${this._esc(fondo)}')">
          <div class="pa-in">
            ${etiqueta ? `<p class="pa-eyebrow">${this._esc(etiqueta)}</p>` : ''}
            <h2 class="pa-titulo">${this._esc(titulo)}</h2>
            ${p.subtitulo ? `<p class="pa-sub">${this._esc(p.subtitulo)}</p>` : ''}
            ${textoBoton ? `<a class="pa-boton" href="${this._esc(urlBoton)}">${this._esc(textoBoton)}</a>` : ''}
            <div class="pa-apps">${pills}</div>
          </div>
        </div>
        <div class="pa-cuerpo">
          <div class="pa-grid">
            ${tarjeta('Recursos', 'Documentos', 'Las carpetas y archivos del equipo', urlDocs, fotoDocumentos)}
            ${tarjeta('Herramientas', 'Aplicaciones', 'Las aplicaciones que usamos, a un clic', urlApps, fotoAplicaciones)}
          </div>
          ${(introTitulo || parrafos.length) ? `
          <div class="pa-intro">
            ${introTitulo ? `<h2>${this._esc(introTitulo)}</h2>` : ''}
            ${parrafos.map(t => `<p>${this._esc(t)}</p>`).join('')}
          </div>` : ''}
        </div>
      </div>
    `;

    this._ajustarAnchoCompleto();
    window.requestAnimationFrame(() => this._ajustarAnchoCompleto());
    window.setTimeout(() => this._ajustarAnchoCompleto(), 400);
    this._escucharCambiosDeTamano();
  }

  // 👉 Ancho completo (igual que la portada del Inicio): en modo lectura se extiende de borde a borde de la página;
  //    en modo edición se queda en la columna para no tapar las barras de edición de SharePoint.
  private _regionDeContenido(): HTMLElement | null {
    return document.querySelector('[data-automation-id="contentScrollRegion"]') as HTMLElement | null;
  }

  private _ajustarAnchoCompleto(): void {
    const raiz = this.domElement.querySelector('.pa') as HTMLElement | null;
    if (!raiz) { return; }
    raiz.style.marginLeft = '0';
    raiz.style.width = 'auto';
    if (this.displayMode === DisplayMode.Edit) { return; }
    const region = this._regionDeContenido();
    if (!region) { return; }
    const izquierdaRegion = region.getBoundingClientRect().left;
    const izquierdaRaiz = raiz.getBoundingClientRect().left;
    raiz.style.marginLeft = (izquierdaRegion - izquierdaRaiz) + 'px';
    raiz.style.width = region.clientWidth + 'px';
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
          header: { description: 'Portada del sitio' },
          groups: [
            {
              groupName: 'Portada',
              groupFields: [
                PropertyPaneTextField('etiqueta', { label: 'Texto pequeño sobre el título' }),
                PropertyPaneTextField('titulo', { label: 'Título (vacío = nombre del sitio)' }),
                PropertyPaneTextField('subtitulo', { label: 'Subtítulo', multiline: true }),
                PropertyPaneTextField('textoBoton', { label: 'Texto del botón (vacío = sin botón)' }),
                PropertyPaneTextField('urlBoton', { label: 'URL del botón (vacío = Documentos)' }),
                PropertyPaneTextField('imagenFondo', { label: 'Foto de fondo (URL, vacío = foto incluida)' })
              ]
            },
            {
              groupName: 'Tarjetas',
              groupFields: [
                PropertyPaneTextField('urlDocumentos', { label: 'URL de Documentos (vacío = automática)' }),
                PropertyPaneTextField('urlAplicaciones', { label: 'URL de Aplicaciones (vacío = automática)' })
              ]
            },
            {
              groupName: 'Introducción',
              groupFields: [
                PropertyPaneTextField('introTitulo', { label: 'Título de la introducción' }),
                PropertyPaneTextField('introTexto', { label: 'Texto (una línea en blanco separa párrafos)', multiline: true, rows: 8 })
              ]
            }
          ]
        }
      ]
    };
  }
}
