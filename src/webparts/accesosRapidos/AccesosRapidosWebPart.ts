import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';

import fotoNoticias from './assets/tile-noticias.jpg';
import fotoAreas from './assets/tile-areas.jpg';
import fotoDocumentos from './assets/tile-documentos.jpg';
import fotoAplicaciones from './assets/tile-aplicaciones.jpg';
import fotoSoporte from './assets/tile-soporte.jpg';
import fotoDirectorio from './assets/tile-directorio.jpg';

export interface IAccesosRapidosWebPartProps {
  titulo: string;
  descripcion: string;
  urlNoticias: string;
  urlAreas: string;
  urlDocumentos: string;
  urlAplicaciones: string;
  urlSoporteTI: string;
  urlDirectorio: string;
  imgNoticias: string;
  imgAreas: string;
  imgDocumentos: string;
  imgAplicaciones: string;
  imgSoporteTI: string;
  imgDirectorio: string;
}

interface IAccesoItem {
  eyebrow: string;
  label: string;
  texto: string;
  url: string;
  foto: string;
}

export default class AccesosRapidosWebPart extends BaseClientSideWebPart<IAccesosRapidosWebPartProps> {

  // 👉 Tarjetas grandes con foto de fondo, al estilo de la web de STEN. Cada foto viene dentro del paquete
  //    (recortes de las fotos de obra) y se puede cambiar por otra pegando su URL en el panel de propiedades
  //    (por ejemplo una imagen subida a la biblioteca "Activos del sitio").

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
    return (/^https?:\/\//i.test(u) || (u.charAt(0) === '/' && u.charAt(1) !== '/') || u === '#') ? u : porDefecto;
  }

  private get _items(): IAccesoItem[] {
    const p = this.properties;
    return [
      { eyebrow: 'Comunicación', label: 'Noticias',     texto: 'Novedades y comunicados de STEN',        url: this._urlSegura(p.urlNoticias, '#'),     foto: this._urlSegura(p.imgNoticias, fotoNoticias) },
      { eyebrow: 'Organización', label: 'Áreas',        texto: 'El sitio de cada área de la empresa',     url: this._urlSegura(p.urlAreas, '#'),        foto: this._urlSegura(p.imgAreas, fotoAreas) },
      { eyebrow: 'Recursos',     label: 'Documentos',   texto: 'Políticas, procedimientos y formatos',    url: this._urlSegura(p.urlDocumentos, '#'),   foto: this._urlSegura(p.imgDocumentos, fotoDocumentos) },
      { eyebrow: 'Herramientas', label: 'Aplicaciones', texto: 'Las aplicaciones de cada área, a un clic', url: this._urlSegura(p.urlAplicaciones, '#'), foto: this._urlSegura(p.imgAplicaciones, fotoAplicaciones) },
      { eyebrow: 'Ayuda',        label: 'Soporte TI',   texto: 'Crea una incidencia o consulta las preguntas frecuentes', url: this._urlSegura(p.urlSoporteTI, '#'), foto: this._urlSegura(p.imgSoporteTI, fotoSoporte) },
      { eyebrow: 'Personas',     label: 'Directorio',   texto: 'Encuentra a cualquier compañero',         url: this._urlSegura(p.urlDirectorio, '#'),   foto: this._urlSegura(p.imgDirectorio, fotoDirectorio) }
    ];
  }

  public render(): void {
    // Sin configurar (undefined) se usan los textos por defecto; si se deja vacío a propósito, no se muestran.
    const titulo = (this.properties.titulo === undefined ? 'Navega por la intranet de STEN' : this.properties.titulo).trim();
    const descripcion = (this.properties.descripcion === undefined
      ? 'Todo lo que necesitas en un solo lugar: noticias, áreas, documentos, aplicaciones, soporte de TI y el directorio de tus compañeros.'
      : this.properties.descripcion).trim();
    const tarjetasHtml = this._items
      .map(item => `
        <a class="acc-card" href="${this._esc(item.url)}" style="background-image:url('${this._esc(item.foto)}')" aria-label="${this._esc(item.label)}">
          <span class="acc-velo" aria-hidden="true"></span>
          <span class="acc-contenido">
            <span class="acc-eyebrow">${this._esc(item.eyebrow)}</span>
            <span class="acc-titulo">${this._esc(item.label)}</span>
            <span class="acc-texto">${this._esc(item.texto)}</span>
          </span>
          <span class="acc-mas" aria-hidden="true">+</span>
        </a>
      `)
      .join('');

    this.domElement.innerHTML = `
      <style>
        .acc { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; margin: 0; padding: 64px 20px 72px; position: relative; z-index: 3; box-sizing: border-box; color: #313131; }
        .acc-in { max-width: 1560px; margin: 0 auto; }
        .acc-cab { text-align: center; max-width: 780px; margin: 0 auto 44px; }
        .acc-h { margin: 0; font-size: clamp(30px, 3.6vw, 46px); line-height: 1.1; font-weight: 700; letter-spacing: -.01em; color: #313131; }
        .acc-d { margin: 14px 0 0; font-size: clamp(16px, 1.5vw, 19px); line-height: 1.5; color: #4a4a4a; }
        .acc-grid { display: grid; grid-template-columns: repeat(6, minmax(0, 1fr)); gap: 20px; }
        .acc-card { position: relative; display: block; min-height: clamp(300px, 24vw, 400px); border-radius: 22px; overflow: hidden; background-color: #313131; background-size: cover; background-position: center; text-decoration: none; color: #fff; box-shadow: 0 8px 22px rgba(0,0,0,.12); transition: transform .3s ease, box-shadow .3s ease; }
        .acc-card:hover { transform: translateY(-5px); box-shadow: 0 16px 34px rgba(0,0,0,.22); }
        .acc-card:focus-visible { outline: 4px solid #D70D17; outline-offset: 3px; }
        .acc-velo { position: absolute; inset: 0; background: linear-gradient(180deg, rgba(20,17,17,0) 0%, rgba(20,17,17,.38) 45%, rgba(20,17,17,.92) 100%); transition: background .3s ease; }
        .acc-card:hover .acc-velo { background: linear-gradient(180deg, rgba(215,13,23,.12) 0%, rgba(140,8,14,.55) 45%, rgba(110,5,10,.94) 100%); }
        .acc-contenido { position: absolute; left: 0; right: 0; bottom: 0; padding: 22px 20px; display: flex; flex-direction: column; gap: 5px; }
        .acc-eyebrow { font-size: 14px; color: rgba(255,255,255,.82); }
        .acc-titulo { font-size: 25px; line-height: 1.1; font-weight: 700; color: #fff; overflow-wrap: anywhere; }
        .acc-texto { font-size: 14px; line-height: 1.4; color: rgba(255,255,255,.9); display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical; overflow: hidden; }
        .acc-mas { position: absolute; top: 16px; right: 16px; width: 38px; height: 38px; border-radius: 50%; background: #fff; color: #D70D17; font-size: 24px; line-height: 38px; text-align: center; font-weight: 400; transition: transform .3s ease, background .3s ease, color .3s ease; }
        .acc-card:hover .acc-mas { transform: rotate(90deg); background: #D70D17; color: #fff; }
        @media (max-width: 1200px) { .acc-grid { grid-template-columns: repeat(3, minmax(0, 1fr)); } .acc-card { min-height: 300px; } }
        @media (max-width: 620px) {
          .acc { padding: 40px 12px 48px; }
          .acc-cab { margin-bottom: 28px; }
          .acc-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 12px; }
          .acc-card { min-height: 230px; border-radius: 18px; }
          .acc-titulo { font-size: 20px; }
          .acc-texto { font-size: 13px; }
          .acc-contenido { padding: 16px; }
        }
        @media (prefers-reduced-motion: reduce) { .acc-card, .acc-mas, .acc-velo { transition: none; } .acc-card:hover { transform: none; } }
      </style>
      <div class="acc">
        <div class="acc-in">
          ${(titulo || descripcion) ? `<div class="acc-cab">
            ${titulo ? `<h2 class="acc-h">${this._esc(titulo)}</h2>` : ''}
            ${descripcion ? `<p class="acc-d">${this._esc(descripcion)}</p>` : ''}
          </div>` : ''}
          <div class="acc-grid">${tarjetasHtml}</div>
        </div>
      </div>
    `;
    this._ajustarAnchoCompleto();
    window.requestAnimationFrame(() => this._ajustarAnchoCompleto());
    window.setTimeout(() => this._ajustarAnchoCompleto(), 400);
    this._escucharCambiosDeTamano();
  }

  // 👉 Ancho completo (igual que la portada): en modo lectura las tarjetas se reparten de borde a borde de la página
  //    (6 en una fila en pantallas anchas, 3 + 3 en portátiles, 2 y 1 en móvil); en modo edición se quedan en la columna.
  private _regionDeContenido(): HTMLElement | null {
    return document.querySelector('[data-automation-id="contentScrollRegion"]') as HTMLElement | null;
  }

  private _ajustarAnchoCompleto(): void {
    const raiz = this.domElement.querySelector('.acc') as HTMLElement | null;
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
          header: { description: 'Accesos rápidos: dirección de cada acceso y foto de fondo (opcional)' },
          groups: [
            {
              groupName: 'Enlaces',
              groupFields: [
                PropertyPaneTextField('titulo', { label: 'Título sobre las tarjetas (vacío = sin título)' }),
                PropertyPaneTextField('descripcion', { label: 'Descripción bajo el título (vacío = sin descripción)', multiline: true, rows: 3 }),
                PropertyPaneTextField('urlNoticias', { label: 'URL de Noticias' }),
                PropertyPaneTextField('urlAreas', { label: 'URL de Áreas' }),
                PropertyPaneTextField('urlDocumentos', { label: 'URL de Documentos' }),
                PropertyPaneTextField('urlAplicaciones', { label: 'URL de Aplicaciones' }),
                PropertyPaneTextField('urlSoporteTI', { label: 'URL de Soporte TI' }),
                PropertyPaneTextField('urlDirectorio', { label: 'URL de Directorio' })
              ]
            },
            {
              groupName: 'Fotos de fondo (vacío = foto incluida)',
              groupFields: [
                PropertyPaneTextField('imgNoticias', { label: 'Foto de Noticias (URL)' }),
                PropertyPaneTextField('imgAreas', { label: 'Foto de Áreas (URL)' }),
                PropertyPaneTextField('imgDocumentos', { label: 'Foto de Documentos (URL)' }),
                PropertyPaneTextField('imgAplicaciones', { label: 'Foto de Aplicaciones (URL)' }),
                PropertyPaneTextField('imgSoporteTI', { label: 'Foto de Soporte TI (URL)' }),
                PropertyPaneTextField('imgDirectorio', { label: 'Foto de Directorio (URL)' })
              ]
            }
          ]
        }
      ]
    };
  }
}
