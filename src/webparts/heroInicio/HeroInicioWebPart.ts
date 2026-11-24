import { Version } from '@microsoft/sp-core-library';
import { anchoCompleto, IAnchoCompleto } from '../../common/anchoCompleto';
import { tituloPlano } from '../../common/noticiasUtil';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';


// Acepta: texto con URL, {Url}, o el JSON de la columna nativa "Imagen" (Thumbnail) con serverRelativeUrl.
function urlDeImagen(v: unknown): string {
  if (!v) { return ''; }
  if (typeof v === 'object') { return (v as { Url?: string }).Url || ''; }
  const s = String(v).trim();
  if (s.charAt(0) === '{') {
    try {
      const o = JSON.parse(s) as { serverRelativeUrl?: string; fileName?: string; serverUrl?: string };
      if (o.serverRelativeUrl) { return o.serverRelativeUrl; }
      if (o.serverUrl && o.fileName) { return o.serverUrl + '/' + o.fileName; }
    } catch (e) { return ''; }
    return '';
  }
  return s;
}

export interface IHeroInicioWebPartProps {
  etiquetaVideo: string;
  mensaje: string;
  textoBoton: string;
  urlBoton: string;
  videoUrl: string;
  nombreLista: string;
  cantidad: string;
  urlPaginaNoticias: string;
  urlPaginaDetalle: string;
  columnaImagen: string;
}

interface INoticiaItem {
  Id: number;
  Title: string;
  Resumen: string;
  Created: string;
  [key: string]: unknown;
}

export default class HeroInicioWebPart extends BaseClientSideWebPart<IHeroInicioWebPartProps> {

  private _ancho: IAnchoCompleto | undefined;

  private _esc(valor: unknown): string {
    const texto: string = (valor === undefined || valor === null) ? '' : String(valor);
    return texto.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  public render(): void {
    const embedUrl = this._obtenerEmbedUrl(this.properties.videoUrl);
    const videoHtml = embedUrl
      ? `<iframe class="hero-video-frame" src="${this._esc(embedUrl)}" title="Video" frameborder="0"
           allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture" allowfullscreen></iframe>`
      : `<div class="hero-video-vacio">Agrega el link de YouTube en el panel de propiedades</div>`;
    const urlTodas = this.properties.urlPaginaNoticias || '/sites/Intranet/SitePages/Noticias.aspx';

    this.domElement.innerHTML = `
      <style>
        .hero-wrapper {
          font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; box-sizing: border-box;
          padding: 0 20px; display: grid; gap: 16px; align-items: stretch;
          grid-template-columns: minmax(0, 1fr) minmax(0, 1.8fr) minmax(0, 1.1fr);
        }
        .hero-mensaje {
          position: relative; overflow: hidden; border-radius: 20px; background: #282323; color: #ffffff;
          padding: 44px 36px; display: flex; flex-direction: column; justify-content: center; gap: 18px; min-width: 0;
        }
        .hero-mensaje::before {
          content: '“'; position: absolute; right: 26px; top: -30px; font-family: Georgia, 'Times New Roman', serif;
          font-size: 240px; line-height: 1; color: rgba(215,13,23,.38); pointer-events: none;
        }
        .hero-mensaje-titulo { position: relative; font-size: 14px; font-weight: 700; letter-spacing: 0.06em; text-transform: uppercase; color: #ff6b6b; margin: 0; }
        .hero-mensaje-texto { position: relative; font-size: clamp(20px, 1.75vw, 34px); line-height: 1.3; margin: 0; font-style: italic; font-weight: 700; }
        .hero-mensaje-boton {
          position: relative; align-self: flex-start; margin-top: 10px; background: #DA1F26; color: #ffffff;
          border-radius: 50px; padding: 14px 34px; font-size: 16px; font-weight: 700;
          text-decoration: none; display: inline-block; transition: background 0.2s ease, transform 0.2s ease;
        }
        .hero-mensaje-boton:hover { background: #b30b13; color: #ffffff; transform: translateY(-1px); }
        .hero-video { border-radius: 20px; overflow: hidden; background: #000000; position: relative; min-width: 0; min-height: 220px; }
        .hero-video::before { content: ''; display: block; padding-top: 56.25%; }
        .hero-video-frame { position: absolute; inset: 0; width: 100%; height: 100%; display: block; border: 0; }
        .hero-video-vacio {
          position: absolute; inset: 0; display: flex; align-items: center; justify-content: center;
          color: #a0a0a0; font-size: 14px; text-align: center; padding: 20px;
        }
        .hero-noticias { border-radius: 20px; background: #ffffff; padding: 28px 28px 12px; display: flex; flex-direction: column; }
        .hero-noticias-cab { display: flex; align-items: baseline; justify-content: space-between; gap: 12px; margin-bottom: 6px; }
        .hero-noticias-cab h3 { margin: 0; font-size: 24px; font-weight: 700; letter-spacing: -.01em; color: #313131; }
        .hero-noticias-cab a { font-size: 14px; font-weight: 700; color: #DA1F26; text-decoration: none; white-space: nowrap; }
        .hero-noticias-cab a:hover { text-decoration: underline; }
        .hero-noticia-item {
          display: flex; gap: 16px; text-decoration: none; padding: 16px 0; border-top: 1px solid #ececee; align-items: flex-start;
        }
        .hero-noticias-cab + .hero-noticia-item { border-top: 0; }
        .hero-noticia-item:hover .hero-noticia-titulo { color: #D70D17; }
        .hero-noticia-imagen {
          flex: 0 0 92px; width: 92px; height: 92px; border-radius: 16px; background-color: #D70D17;
          background-image: linear-gradient(135deg, #282323, #D70D17); background-size: cover; background-position: center;
        }
        .hero-noticia-texto { flex: 1; min-width: 0; display: block; }
        .hero-noticia-fecha { display: block; font-size: 12px; color: #767171; margin-bottom: 4px; }
        .hero-noticia-titulo { display: block; margin: 0 0 6px; font-size: 18px; font-weight: 700; color: #282323; line-height: 1.25; transition: color .2s ease; }
        .hero-noticia-resumen { display: -webkit-box; margin: 0; font-size: 14px; color: #5b5b5b; line-height: 1.4; overflow: hidden; -webkit-line-clamp: 2; -webkit-box-orient: vertical; }
        .hero-noticias-cargando, .hero-noticias-vacio { font-size: 14px; color: #767171; padding: 16px 0; }
        /* Portátil: fila 1 = mensaje + video (16:9), fila 2 = noticias en 3 columnas */
        @media (max-width: 1599px) {
          .hero-wrapper { grid-template-columns: minmax(0, 1fr) minmax(0, 2fr); }
          .hero-noticias { grid-column: 1 / -1; padding-bottom: 20px; }
          #hero-noticias-lista { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 0 28px; }
          .hero-noticia-item, .hero-noticias-cab + .hero-noticia-item { border-top: 0; padding: 14px 0 6px; }
        }
        /* Tablet: el video ocupa todo el ancho; mensaje y noticias debajo */
        @media (max-width: 1100px) {
          .hero-wrapper { grid-template-columns: minmax(0, 1fr) minmax(0, 1fr); }
          .hero-video { grid-column: 1 / -1; order: -1; }
          .hero-noticias { grid-column: auto; }
          #hero-noticias-lista { display: block; }
          .hero-noticia-item { border-top: 1px solid #ececee; padding: 16px 0; }
          .hero-noticias-cab + .hero-noticia-item { border-top: 0; }
        }
        @media (max-width: 700px) {
          .hero-wrapper { grid-template-columns: minmax(0, 1fr); padding: 0 12px; gap: 12px; }
          .hero-mensaje { padding: 36px 24px; }
          .hero-noticias { padding: 22px 20px 8px; }
        }
      </style>
      <div class="hero-wrapper">
        <div class="hero-mensaje">
          <p class="hero-mensaje-titulo">${this._esc(this.properties.etiquetaVideo || 'Un mensaje del CEO')}</p>
          <p class="hero-mensaje-texto">"${this._esc(this.properties.mensaje || 'Escribe aquí la cita o el mensaje que quieres destacar.')}"</p>
          ${this.properties.urlBoton ? `<a class="hero-mensaje-boton" href="${this._esc(this.properties.urlBoton)}">${this._esc(this.properties.textoBoton || 'Conocer más')}</a>` : ''}
        </div>
        <div class="hero-video">${videoHtml}</div>
        <div class="hero-noticias">
          <div class="hero-noticias-cab"><h3>Noticias destacadas</h3><a href="${this._esc(urlTodas)}">Ver todas →</a></div>
          <div id="hero-noticias-lista"><p class="hero-noticias-cargando">Cargando noticias...</p></div>
        </div>
      </div>
    `;

    if (!this._ancho) { this._ancho = anchoCompleto(this.domElement, '.hero-wrapper', () => this.displayMode); }
    this._ancho.actualizar();
    this._cargarNoticias();
  }

  private _obtenerEmbedUrl(url: string): string {
    if (!url) { return ''; }
    const watchMatch = url.match(/[?&]v=([^&]+)/);
    if (watchMatch) { return `https://www.youtube.com/embed/${watchMatch[1]}`; }
    const shortMatch = url.match(/youtu\.be\/([^?&]+)/);
    if (shortMatch) { return `https://www.youtube.com/embed/${shortMatch[1]}`; }
    if (url.indexOf('/embed/') > -1) { return url; }
    if (/^[a-zA-Z0-9_-]{6,15}$/.test(url.trim())) { return `https://www.youtube.com/embed/${url.trim()}`; }
    return url;
  }

  private _colImagen(): string {
    return this.properties.columnaImagen || 'Imagen';
  }

  private _fetchNoticias(listName: string, top: number, conImagen: boolean): Promise<INoticiaItem[]> {
    const campos = ['Id', 'Title', 'Resumen', 'Created'];
    if (conImagen) { campos.push(this._colImagen()); }
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${listName}')/items`
      + `?$select=${campos.join(',')}&$orderby=Created desc&$top=${top}`;

    return this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        if (!response.ok) { throw new Error(`${response.status} ${response.statusText}`); }
        return response.json();
      })
      .then((data: { value: INoticiaItem[] }) => data.value);
  }

  private _cargarNoticias(): void {
    const listName = this.properties.nombreLista || 'Noticias';
    const top = parseInt(this.properties.cantidad, 10) || 3;

    // Si la columna de imagen todavía no existe en la lista, se reintenta sin ella.
    this._fetchNoticias(listName, top, true)
      .catch(() => this._fetchNoticias(listName, top, false))
      .then((items: INoticiaItem[]) => { this._renderNoticias(items); })
      .catch((error) => {
        this._renderErrorNoticias(listName);
        console.error('Error cargando noticias en HeroInicio:', error);
      });
  }

  private _obtenerImagenUrl(item: INoticiaItem): string {
    const campo = this._colImagen();
    return urlDeImagen(item[campo]);
  }

  private _renderNoticias(items: INoticiaItem[]): void {
    const contenedor = this.domElement.querySelector('#hero-noticias-lista');
    if (!contenedor) { return; }
    if (!items || items.length === 0) {
      contenedor.innerHTML = `<p class="hero-noticias-vacio">Todavía no hay noticias publicadas.</p>`;
      return;
    }
    const urlDetalle = this.properties.urlPaginaDetalle || '/sites/Intranet/SitePages/Noticia.aspx';
    contenedor.innerHTML = items.map(item => {
      const imagenUrl = this._obtenerImagenUrl(item);
      let fecha = '';
      try { fecha = new Date(item.Created).toLocaleDateString('es-ES', { day: 'numeric', month: 'long', year: 'numeric' }); } catch (e) { fecha = ''; }
      return `
        <a class="hero-noticia-item" href="${this._esc(urlDetalle)}?n=${item.Id}">
          <span class="hero-noticia-imagen" style="${imagenUrl ? `background-image:url('${this._esc(imagenUrl)}')` : ''}"></span>
          <span class="hero-noticia-texto">
            <span class="hero-noticia-fecha">${this._esc(fecha)}</span>
            <span class="hero-noticia-titulo">${this._esc(tituloPlano(item.Title))}</span>
            <span class="hero-noticia-resumen">${this._esc(item.Resumen || '')}</span>
          </span>
        </a>
      `;
    }).join('');
  }

  private _renderErrorNoticias(listName: string): void {
    const contenedor = this.domElement.querySelector('#hero-noticias-lista');
    if (!contenedor) { return; }
    contenedor.innerHTML = `<p class="hero-noticias-vacio">No se pudo cargar la lista "${this._esc(listName)}".</p>`;
  }

  protected onDispose(): void {
    if (this._ancho) { this._ancho.liberar(); this._ancho = undefined; }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: 'Configuración del bloque de Bienvenida (mensaje + video + noticias)' },
        groups: [
          {
            groupName: 'Mensaje y video',
            groupFields: [
              PropertyPaneTextField('etiquetaVideo', { label: 'Etiqueta sobre el mensaje', description: 'Ej: "Un mensaje del CEO"' }),
              PropertyPaneTextField('mensaje', { label: 'Mensaje / cita', multiline: true }),
              PropertyPaneTextField('textoBoton', { label: 'Texto del botón' }),
              PropertyPaneTextField('urlBoton', { label: 'URL del botón (dejar vacío para ocultarlo)' }),
              PropertyPaneTextField('videoUrl', {
                label: 'Link del video de YouTube',
                description: 'Pegá el link normal de YouTube (youtube.com/watch?v=... o youtu.be/...)'
              })
            ]
          },
          {
            groupName: 'Noticias destacadas (panel derecho)',
            groupFields: [
              PropertyPaneTextField('nombreLista', { label: 'Nombre de la lista de SharePoint' }),
              PropertyPaneTextField('cantidad', { label: 'Cantidad de noticias a mostrar' }),
              PropertyPaneTextField('urlPaginaNoticias', { label: 'URL de la página de Noticias' }),
              PropertyPaneTextField('urlPaginaDetalle', { label: 'URL de la página de detalle de una noticia' }),
              PropertyPaneTextField('columnaImagen', {
                label: 'Nombre de la columna de imagen (dejar vacío si no se usa)',
                description: 'La misma columna configurada en el webpart de Noticias'
              })
            ]
          }
        ]
      }]
    };
  }
}
