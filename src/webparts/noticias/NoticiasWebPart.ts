import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { anchoCompleto, IAnchoCompleto } from '../../common/anchoCompleto';
import { esc, urlDeImagen, tituloHtml, tituloPlano, etiquetasDe, fechaTexto, ESTILO_COMUN } from '../../common/noticiasUtil';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneToggle,
  PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export interface INoticiasWebPartProps {
  nombreLista: string;
  cantidad: string;
  mostrarVerTodas: boolean;
  urlPaginaNoticias: string;
  urlPaginaDetalle: string;
  modo: string;
  columnaImagen: string;
  columnaCategoria: string;
  sobrePortada?: boolean;
}

interface INoticiaItem {
  Id: number;
  Title: string;
  Resumen: string;
  Created: string;
  Destacada?: boolean;
  Etiquetas?: string;
  [key: string]: unknown;
}

// Cuántas noticias se muestran de entrada en la página Noticias, y cuántas más
// se agregan cada vez que se pulsa "Cargar más".
const TAMANO_PAGINA: number = 9;
// Cada cuántos milisegundos cambia sola la noticia destacada.
const TIEMPO_SLIDER: number = 7000;

export default class NoticiasWebPart extends BaseClientSideWebPart<INoticiasWebPartProps> {

  // 👉 Tres estilos:
  //    - compacto : tarjetas grandes en fila (para el Inicio), a todo el ancho.
  //    - destacado: noticia grande + grilla (cantidad fija).
  //    - pagina   : la página Noticias, a todo el ancho y con la estructura de stenformwork.com/es/noticias:
  //                 slider de noticias destacadas, botón "Filtrar" (categoría, fecha, texto y etiquetas)
  //                 y tarjetas en mosaico de 3 columnas con "Cargar más".
  //    Cada tarjeta abre la página de detalle: Noticia.aspx?n=<Id> (no usar ?id=: SharePoint lo reserva para el Id de la página y da error).
  //
  //    Columnas opcionales de la lista (si no existen, todo funciona igual):
  //      Destacada (Sí/No)  → las que salen en el slider de arriba (si ninguna está marcada, salen las 3 más recientes).
  //      Etiquetas (texto)  → palabras separadas por ; o ,  (se ven como "pastillas" y sirven de filtro).

  private _items: INoticiaItem[] = [];
  private _filtro = { categoria: '', fecha: 'todo', texto: '', etiquetas: [] as string[] };
  private _visibles: number = TAMANO_PAGINA;
  private _ancho: IAnchoCompleto | undefined;
  private _slide: number = 0;
  private _timer: number | undefined;
  private _ocultasHero: number[] = [];

  private _modo(): string {
    const m = this.properties.modo;
    return (m === 'destacado' || m === 'pagina') ? m : 'compacto';
  }

  private _colImagen(): string {
    return this.properties.columnaImagen || 'Imagen';
  }

  private _colCategoria(): string {
    return this.properties.columnaCategoria || 'Categoria';
  }

  private _urlDetalle(id: number): string {
    const base: string = this.properties.urlPaginaDetalle || '/sites/Intranet/SitePages/Noticia.aspx';
    return `${base}?n=${id}`;
  }

  public render(): void {
    const modo = this._modo();
    this._items = [];
    this._filtro = { categoria: '', fecha: 'todo', texto: '', etiquetas: [] };
    this._visibles = TAMANO_PAGINA;
    this._detenerCarrusel();

    const verTodasHtml = (this.properties.mostrarVerTodas && modo !== 'pagina')
      ? `<a class="noticias-vertodas" href="${esc(this.properties.urlPaginaNoticias)}">Ver todas →</a>`
      : '';

    const cabecera = modo === 'pagina' ? '' : `
        <div class="noticias-header">
          <h2>Noticias</h2>
          ${verTodasHtml}
        </div>`;

    const cuerpo = modo === 'pagina'
      ? `<div id="np-hero"></div>
         <div class="np-cont">
           <div class="np-filtrar" id="np-filtrar"></div>
           <div class="noticias-lista pagina" id="noticias-lista"><p class="noticias-cargando">Cargando noticias...</p></div>
         </div>`
      : `<div class="noticias-lista ${modo}" id="noticias-lista"><p class="noticias-cargando">Cargando noticias...</p></div>`;

    this.domElement.innerHTML = `
      <style>
        ${ESTILO_COMUN}
        .noticias { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; padding: 24px 16px; color: #313131; box-sizing: border-box; }
        .noticias-header { display: flex; align-items: center; justify-content: space-between; max-width: 1100px; margin: 0 auto 20px; }
        .noticias-header h2 { margin: 0; font-size: 34px; font-weight: 700; letter-spacing: -.01em; color: #313131; }
        .noticias-vertodas { color: #D70D17; font-weight: 600; text-decoration: none; font-size: 14px; white-space: nowrap; }
        .noticias-vertodas:hover { text-decoration: underline; }
        .noticias-cargando, .noticias-vacio, .noticias-error { color: #767171; font-size: 14px; text-align: center; width: 100%; }

        /* ================= modo compacto (Inicio): ancho completo, tarjetas grandes ================= */
        .noticias.compacto { padding: 8px 20px 48px; }
        .noticias.compacto .noticias-header { max-width: none; margin: 0 0 22px; }
        .noticias.compacto .noticias-header h2 { font-size: 44px; }
        /* Subida sobre la portada: el título queda sobre la foto oscura y las tarjetas montan el borde inferior de la portada. */
        .noticias.compacto.sobre { margin-top: -190px; position: relative; z-index: 3; }
        .noticias.compacto.sobre .noticias-header h2 { color: #ffffff; text-shadow: 0 2px 14px rgba(0,0,0,.45); }
        .noticias.compacto .noticias-vertodas {
          background: #DA1F26; color: #ffffff; border-radius: 50px; padding: 12px 26px; font-size: 15px; font-weight: 700; transition: background .2s ease;
        }
        .noticias.compacto .noticias-vertodas:hover { background: #b30b13; text-decoration: none; }
        .noticias-lista.compacto { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 24px; }
        .noticias-card {
          display: block; background: #ffffff; border: 1px solid transparent;
          border-radius: 20px; padding: 16px; text-decoration: none; transition: box-shadow 0.2s ease;
        }
        .noticias-card:hover { box-shadow: 0 4px 12px rgba(0,0,0,0.12); }
        .noticias-card.noticias-card-grande {
          display: flex; flex-direction: column; padding: 0; overflow: hidden; border-radius: 24px;
          box-shadow: 0 10px 30px rgba(20,17,17,.14);
          transition: transform .25s ease, box-shadow .25s ease;
        }
        .noticias-card-grande:hover { transform: translateY(-6px); box-shadow: 0 22px 44px rgba(20,17,17,.22); }
        .ng-img {
          position: relative; display: block; height: clamp(250px, 23vw, 400px); background-color: #282323;
          background-image: linear-gradient(135deg, #282323 0%, #D70D17 140%); background-size: cover; background-position: center;
          transition: transform .5s ease;
        }
        .ng-marco { display: block; overflow: hidden; }
        .noticias-card-grande:hover .ng-img { transform: scale(1.04); }
        .ng-tag {
          position: absolute; left: 22px; top: 22px; background: #D70D17; color: #ffffff; border-radius: 50px; padding: 8px 18px;
          box-shadow: 0 4px 12px rgba(0,0,0,.25); font-size: 13px; font-weight: 700; letter-spacing: .04em; text-transform: uppercase;
        }
        .ng-cuerpo { display: flex; flex-direction: column; gap: 10px; padding: 30px 34px 32px; flex: 1; }
        .noticias-card-fecha { font-size: 12px; color: #767171; }
        .ng-cuerpo .noticias-card-fecha { font-size: 14px; color: #767171; letter-spacing: .02em; }
        .noticias-card-titulo { margin: 6px 0; font-size: 16px; color: #282323; }
        .noticias-card-resumen { margin: 0; font-size: 13px; color: #4a4a4a; line-height: 1.4; }
        .ng-cuerpo .noticias-card-titulo { margin: 0; font-size: 28px; line-height: 1.18; font-weight: 700; letter-spacing: -.01em; }
        .ng-cuerpo .noticias-card-resumen { font-size: 17px; line-height: 1.5; color: #5b5b5b; display: -webkit-box; -webkit-line-clamp: 3; -webkit-box-orient: vertical; overflow: hidden; }
        .ng-mas { margin-top: auto; padding-top: 12px; font-size: 16px; font-weight: 700; color: #DA1F26; transition: letter-spacing .2s ease; }
        .noticias-card-grande:hover .ng-mas { letter-spacing: .03em; }
        /* ---- carrusel del Inicio: la noticia activa al centro y las vecinas asomando a los lados ---- */
        .noticias-lista.nc { display: block; }
        .nc-vp { overflow: hidden; touch-action: pan-y; margin: 0 -20px; padding: 14px 0 30px; cursor: grab; }
        .nc-track { display: flex; gap: 32px; position: relative; transition: transform .55s cubic-bezier(.22,.61,.36,1); will-change: transform; }
        .nc-track .noticias-card-grande { flex: 0 0 clamp(300px, 46vw, 800px); opacity: .72; transform: scale(.93); transform-origin: center bottom;
          transition: transform .55s cubic-bezier(.22,.61,.36,1), opacity .55s ease, box-shadow .25s ease; user-select: none; -webkit-user-drag: none; }
        .nc-track .noticias-card-grande.nc-act { opacity: 1; transform: scale(1); }
        .nc-track .noticias-card-grande.nc-act:hover { transform: translateY(-6px); }
        .nc-track .noticias-card-grande:not(.nc-act):hover { opacity: .9; transform: scale(.94); }
        .nc-track.nc-sin .noticias-card-grande { transition: none !important; }
        .nc-track .ng-img { height: clamp(220px, 20vw, 340px); }
        .nc-track .ng-cuerpo { padding: 28px 34px 30px; }
        .nc-track .ng-cuerpo .noticias-card-resumen { -webkit-line-clamp: 2; }
        .nc-nav { display: flex; align-items: center; justify-content: center; gap: 22px; }
        .nc-dots { display: flex; align-items: center; gap: 12px; }
        .nc-dot { width: 13px; height: 13px; padding: 0; border-radius: 50%; border: 2px solid #8a8a8a; background: transparent; cursor: pointer; transition: background .2s ease, border-color .2s ease, transform .2s ease; }
        .nc-dot:hover { border-color: #D70D17; }
        .nc-dot.nc-dot-on { background: #D70D17; border-color: #D70D17; transform: scale(1.15); }
        .nc-flecha { width: 46px; height: 46px; border-radius: 50%; border: none; background: #ffffff; color: #313131; font-size: 28px; line-height: 1; padding: 0 0 4px; cursor: pointer;
          box-shadow: 0 4px 14px rgba(20,17,17,.16); transition: background .2s ease, color .2s ease, transform .2s ease; }
        .nc-flecha:hover { background: #D70D17; color: #ffffff; transform: scale(1.06); }
        .nc-flecha:focus-visible, .nc-dot:focus-visible { outline: 3px solid #D70D17; outline-offset: 3px; }
        @media (max-width: 1000px) { .noticias-lista.compacto { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
        @media (max-width: 640px) {
          .noticias.compacto { padding: 8px 12px 32px; }
          .noticias.compacto.sobre { margin-top: -100px; }
          .noticias.compacto .noticias-header h2 { font-size: 32px; }
          .noticias-lista.compacto { grid-template-columns: minmax(0, 1fr); gap: 16px; }
          .nc-vp { margin: 0 -12px; padding-bottom: 22px; }
          .nc-track { gap: 14px; }
          .nc-track .noticias-card-grande { flex-basis: 82vw; }
          .nc-track .ng-img { height: 210px; }
          .nc-track .ng-cuerpo { padding: 22px; }
          .nc-flecha { display: none; }
          .ng-img { height: 230px; }
          .ng-cuerpo { padding: 22px; }
          .ng-cuerpo .noticias-card-titulo { font-size: 24px; }
        }

        /* ================= modo destacado (noticia grande + grilla) ================= */
        .noticias-lista.destacado { max-width: 1100px; margin: 0 auto; }
        .noticias-destacada {
          display: flex; gap: 24px; background: #ffffff; border-radius: 20px;
          overflow: hidden; text-decoration: none; margin-bottom: 20px; transition: box-shadow 0.2s ease;
        }
        .noticias-destacada:hover { box-shadow: 0 6px 18px rgba(0,0,0,0.12); }
        .noticias-destacada-imagen { flex: 0 0 320px; background: #D70D17; background-size: cover; background-position: center; min-height: 220px; }
        .noticias-destacada-texto { flex: 1; padding: 24px 24px 24px 0; display: flex; flex-direction: column; justify-content: center; }
        .noticias-destacada-texto h3 { margin: 6px 0 10px; font-size: 26px; color: #282323; line-height: 1.25; }
        .noticias-destacada-texto p { margin: 0; font-size: 15px; color: #4a4a4a; line-height: 1.5; }
        .noticias-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(260px, 1fr)); gap: 16px; }
        .noticias-card-imagen { display: block; width: calc(100% + 32px); margin: -16px -16px 12px; height: 140px; background: #D70D17; background-size: cover; background-position: center; border-radius: 20px 20px 0 0; }
        .noticias-tag { display: inline-block; font-size: 11px; font-weight: 700; color: #D70D17; text-transform: uppercase; letter-spacing: 0.03em; margin-bottom: 4px; }
        @media (max-width: 700px) {
          .noticias-destacada { flex-direction: column; gap: 0; }
          .noticias-destacada-imagen { flex: 0 0 180px; width: 100%; min-height: 180px; }
          .noticias-destacada-texto { padding: 20px; }
          .noticias-destacada-texto h3 { font-size: 21px; }
        }

        /* ================= modo pagina (Noticias): como stenformwork.com/es/noticias ================= */
        .noticias.pagina { padding: 0 0 72px; }
        .np-cont { max-width: 1680px; margin: 0 auto; padding: 0 clamp(16px, 3vw, 56px); box-sizing: border-box; }

        /* -- slider de destacadas -- */
        .np-hero { position: relative; background: #f8f8f9; margin-bottom: 44px; }
        .np-slides { display: grid; }
        .np-slide {
          grid-area: 1 / 1; display: grid; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr);
          min-height: clamp(440px, 36vw, 580px); opacity: 0; visibility: hidden; transition: opacity .6s ease, visibility .6s;
        }
        .np-slide.activo { opacity: 1; visibility: visible; }
        .np-txt { display: flex; flex-direction: column; align-items: flex-start; justify-content: center; gap: 16px; padding: 56px clamp(24px, 4vw, 80px) 84px clamp(24px, 6vw, 120px); }
        .np-eyebrow { font-size: 18px; font-weight: 500; letter-spacing: .02em; text-transform: uppercase; color: #313131; }
        .np-txt h2 { margin: 0; font-size: clamp(30px, 3.2vw, 50px); line-height: 1.05; font-weight: 500; letter-spacing: -.01em; color: #313131; }
        .np-txt p { margin: 0; font-size: clamp(16px, 1.3vw, 21px); line-height: 1.45; color: #313131; display: -webkit-box; -webkit-line-clamp: 4; -webkit-box-orient: vertical; overflow: hidden; }
        .np-vermas { font-size: 18px; font-weight: 500; color: #D70D17; text-decoration: none; }
        .np-vermas:hover { text-decoration: underline; }
        .np-img { display: block; background-color: #282323; background-image: linear-gradient(135deg, #282323 0%, #D70D17 140%); background-size: cover; background-position: center; }
        .np-dots { position: absolute; left: 25%; bottom: 28px; transform: translateX(-50%); display: flex; gap: 12px; }
        .np-dot { width: 16px; height: 16px; padding: 0; border-radius: 50%; border: 0; cursor: pointer; background: #d4d4d6; transition: background .2s ease, transform .2s ease; }
        .np-dot:hover { transform: scale(1.2); }
        .np-dot.activo { background: #D70D17; }

        /* -- botón Filtrar y panel -- */
        .np-filtrar { text-align: center; margin-bottom: 36px; }
        .np-toggle { display: inline-flex; align-items: center; gap: 12px; padding: 0; border: 0; background: none; cursor: pointer; font-family: inherit; font-size: 20px; font-weight: 700; color: #282323; }
        .np-toggle-ico { display: inline-flex; align-items: center; justify-content: center; width: 38px; height: 38px; border-radius: 50%; background: #D70D17; color: #ffffff; font-size: 24px; line-height: 1; font-weight: 400; transition: transform .25s ease, background .2s ease; }
        .np-toggle:hover .np-toggle-ico { background: #b30b13; }
        .np-toggle[aria-expanded="true"] .np-toggle-ico { transform: rotate(45deg); }
        .np-panel { text-align: left; margin: 24px auto 0; max-width: 1400px; background: #ffffff; border-radius: 20px; padding: 32px clamp(20px, 3vw, 44px); box-sizing: border-box; }
        .np-panel[hidden] { display: none; }
        .np-cols { display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 28px 40px; }
        .np-cols fieldset { border: 0; margin: 0; padding: 0; min-width: 0; }
        .np-cols legend, .np-cols .np-leyenda { display: block; padding: 0; margin-bottom: 12px; font-size: 17px; font-weight: 700; color: #282323; }
        .np-radio { display: flex; align-items: center; gap: 10px; padding: 5px 0; font-size: 16px; color: #313131; cursor: pointer; }
        .np-radio input { accent-color: #D70D17; width: 18px; height: 18px; margin: 0; }
        .np-texto { width: 100%; box-sizing: border-box; padding: 12px 18px; font-size: 16px; font-family: inherit; color: #282323; background: #f7f7f8; border: 1px solid #e1e1e3; border-radius: 50px; }
        .np-texto:focus { outline: none; border-color: #D70D17; box-shadow: 0 0 0 3px rgba(215,13,23,.15); }
        .np-etqs { display: flex; flex-wrap: wrap; gap: 8px; }
        .np-etq input { position: absolute; opacity: 0; pointer-events: none; }
        .np-etq span { display: inline-block; cursor: pointer; padding: 7px 16px 8px; font-size: 14px; border: .67px solid #282323; border-radius: 43px; color: #282323; transition: background .2s ease, color .2s ease, border-color .2s ease; }
        .np-etq span:hover { border-color: #D70D17; color: #D70D17; }
        .np-etq input:checked + span { background: #D70D17; border-color: #D70D17; color: #ffffff; }
        .np-etq input:focus-visible + span { outline: 2px solid #D70D17; outline-offset: 2px; }
        .np-acciones { display: flex; align-items: center; justify-content: center; gap: 20px; margin-top: 30px; }
        .np-buscar { padding: 13px 40px; font-family: inherit; font-size: 16px; font-weight: 700; color: #ffffff; background: #DA1F26; border: 0; border-radius: 50px; cursor: pointer; transition: background .2s ease; }
        .np-buscar:hover { background: #b30b13; }
        .np-limpiar { padding: 0; font-family: inherit; font-size: 15px; color: #767171; background: none; border: 0; text-decoration: underline; cursor: pointer; }
        .np-limpiar:hover { color: #D70D17; }
        .np-resultado { text-align: center; margin: 0 0 22px; font-size: 15px; color: #767171; }

        /* -- mosaico de tarjetas -- */
        .noticias-lista.pagina { column-count: 3; column-gap: 20px; }
        .noticias-lista.pagina > .noticias-cargando, .noticias-lista.pagina > .noticias-vacio, .noticias-lista.pagina > .noticias-error { column-span: all; padding: 30px 0; }
        .np-card { display: block; break-inside: avoid; margin: 0 0 20px; background: #ffffff; border-radius: 15px; overflow: hidden; text-decoration: none; color: #313131; transition: transform .25s ease, box-shadow .25s ease; }
        .np-card:hover { transform: translateY(-4px); box-shadow: 0 14px 30px rgba(0,0,0,.12); }
        .np-card-marco { display: block; overflow: hidden; }
        .np-card-img { display: block; height: 216px; background-color: #282323; background-image: linear-gradient(135deg, #282323 0%, #D70D17 140%); background-size: cover; background-position: center; transition: transform .5s ease; }
        .np-card:hover .np-card-img { transform: scale(1.04); }
        .np-card-cuerpo { display: flex; flex-direction: column; align-items: flex-start; gap: 10px; padding: 24px 26px 26px; }
        .np-card-meta { font-size: 13px; letter-spacing: .03em; color: #767171; text-transform: uppercase; }
        .np-card h3 { margin: 0; font-size: 22px; line-height: 1.2; font-weight: 500; color: #313131; }
        .np-card p { margin: 0; font-size: 15px; line-height: 1.45; color: #313131; }
        .np-card .np-vermas { font-size: 16px; }
        .np-mas { display: block; margin: 12px auto 0; padding: 14px 40px; font-family: inherit; font-size: 16px; font-weight: 700; color: #ffffff; background: #DA1F26; border: 0; border-radius: 50px; cursor: pointer; transition: background .2s ease; }
        .np-mas:hover { background: #b30b13; }
        @media (max-width: 1100px) { .noticias-lista.pagina { column-count: 2; } }
        @media (max-width: 860px) {
          .np-slide { grid-template-columns: minmax(0, 1fr); min-height: 0; }
          .np-img { order: -1; height: 240px; }
          .np-txt { padding: 28px 20px 64px; }
          .np-dots { left: 50%; bottom: 22px; }
          .np-eyebrow { font-size: 15px; }
          .np-hero { margin-bottom: 32px; }
        }
        @media (max-width: 640px) {
          .noticias-lista.pagina { column-count: 1; }
          .np-toggle { font-size: 18px; }
          .np-panel { padding: 24px 18px; }
        }
        @media (prefers-reduced-motion: reduce) { .np-slide, .noticias-card-grande, .ng-img, .ng-mas, .nc-track, .nc-track .noticias-card-grande { transition: none; } }
      </style>
      <div class="noticias ${modo}${(modo === 'compacto' && this.properties.sobrePortada !== false) ? ' sobre' : ''}">
        ${cabecera}
        ${cuerpo}
      </div>
    `;

    // Compacto (Inicio) y página Noticias van de borde a borde; "destacado" conserva su columna.
    if (modo === 'compacto' || modo === 'pagina') {
      if (!this._ancho) { this._ancho = anchoCompleto(this.domElement, '.noticias', () => this.displayMode); }
      this._ancho.actualizar();
    } else if (this._ancho) {
      this._ancho.liberar(); this._ancho = undefined;
    }

    this._loadNoticias();
  }

  protected onDispose(): void {
    this._detenerCarrusel();
    if (this._ancho) { this._ancho.liberar(); this._ancho = undefined; }
  }

  // Intenta traer las columnas opcionales; si alguna no existe todavía, reintenta con menos columnas.
  //   nivel 0: imagen + categoría + Destacada + Etiquetas   nivel 1: imagen + categoría   nivel 2: solo básicas
  private _fetchItems(listName: string, top: number, nivel: number): Promise<INoticiaItem[]> {
    const campos: string[] = ['Id', 'Title', 'Resumen', 'Created'];
    if (nivel <= 1) {
      campos.push(this._colImagen());
      campos.push(this._colCategoria());
    }
    if (nivel === 0) {
      campos.push('Destacada');
      campos.push('Etiquetas');
    }

    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${listName}')/items`
      + `?$select=${campos.join(',')}&$orderby=Created desc&$top=${top}`;

    return this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        if (!response.ok) {
          throw new Error(`${response.status} ${response.statusText}`);
        }
        return response.json();
      })
      .then((data: { value: INoticiaItem[] }) => data.value);
  }

  private _loadNoticias(): void {
    const listName = this.properties.nombreLista || 'Noticias';
    const pagina = this._modo() === 'pagina';
    const top = pagina ? 200 : (parseInt(this.properties.cantidad, 10) || (this._modo() === 'compacto' ? 6 : 3));

    this._fetchItems(listName, top, pagina ? 0 : 1)
      .catch(() => this._fetchItems(listName, top, pagina ? 1 : 2))
      .catch(() => this._fetchItems(listName, top, 2))
      .then((items: INoticiaItem[]) => {
        this._items = items || [];
        if (pagina) {
          this._pintarHero();
          this._pintarFiltros();
        }
        this._pintarLista();
        if (this._ancho) { this._ancho.actualizar(); }
      })
      .catch((error) => {
        this._renderError(listName);
        console.error('Error cargando noticias:', error);
      });
  }

  private _obtenerImagenUrl(item: INoticiaItem): string {
    return urlDeImagen(item[this._colImagen()]);
  }

  private _obtenerCategoria(item: INoticiaItem): string {
    const v = item[this._colCategoria()];
    return v ? String(v) : '';
  }

  private _estiloImagen(url: string): string {
    return url ? `background-image:url('${esc(url)}')` : '';
  }

  private _pildoras(item: INoticiaItem): string {
    const tags = etiquetasDe(item.Etiquetas);
    return tags.length ? `<span class="pildoras">${tags.map(t => `<span class="pildora">${esc(t)}</span>`).join('')}</span>` : '';
  }

  // ---------------------------------------------------------------- slider de destacadas

  private _detenerSlider(): void {
    if (this._timer !== undefined) { window.clearInterval(this._timer); this._timer = undefined; }
  }

  private _pintarHero(): void {
    const cont = this.domElement.querySelector('#np-hero') as HTMLDivElement | null;
    if (!cont) { return; }
    this._detenerSlider();
    this._ocultasHero = [];

    if (this._items.length === 0) { cont.innerHTML = ''; return; }

    const marcadas = this._items.filter(i => i.Destacada === true);
    const elegidas = (marcadas.length ? marcadas : this._items).slice(0, 3);
    this._ocultasHero = elegidas.map(i => i.Id);
    this._slide = 0;

    const slides = elegidas.map((item: INoticiaItem, idx: number) => {
      const url = this._urlDetalle(item.Id);
      const cat = this._obtenerCategoria(item);
      return `
        <article class="np-slide${idx === 0 ? ' activo' : ''}" data-idx="${idx}">
          <div class="np-txt">
            ${cat ? `<span class="np-eyebrow">${esc(cat)}</span>` : ''}
            <h2>${tituloHtml(item.Title)}</h2>
            ${item.Resumen ? `<p>${esc(item.Resumen)}</p>` : ''}
            <a class="np-vermas" href="${url}">Ver noticia ›</a>
            ${this._pildoras(item)}
          </div>
          <a class="np-img" href="${url}" tabindex="-1" aria-hidden="true" style="${this._estiloImagen(this._obtenerImagenUrl(item))}"></a>
        </article>`;
    }).join('');

    const puntos = elegidas.length > 1
      ? `<div class="np-dots">${elegidas.map((_i, idx) => `<button type="button" class="np-dot${idx === 0 ? ' activo' : ''}" data-idx="${idx}" aria-label="Noticia ${idx + 1}"></button>`).join('')}</div>`
      : '';

    cont.innerHTML = `<section class="np-hero" aria-label="Noticias destacadas"><div class="np-slides">${slides}</div>${puntos}</section>`;

    const hero = cont.querySelector('.np-hero') as HTMLElement;
    const ir = (n: number): void => {
      const total = elegidas.length;
      this._slide = (n + total) % total;
      const ss = hero.querySelectorAll('.np-slide');
      const dd = hero.querySelectorAll('.np-dot');
      for (let i = 0; i < ss.length; i++) { ss[i].classList.toggle('activo', i === this._slide); }
      for (let i = 0; i < dd.length; i++) { dd[i].classList.toggle('activo', i === this._slide); }
    };

    hero.addEventListener('click', (e: Event) => {
      const t = e.target as HTMLElement | null;
      if (t && t.classList.contains('np-dot')) {
        ir(parseInt(t.getAttribute('data-idx') || '0', 10));
        this._arrancarSlider(elegidas.length, ir);
      }
    });

    this._arrancarSlider(elegidas.length, ir);
    let pausado = false;
    hero.addEventListener('mouseenter', () => { pausado = true; this._detenerSlider(); });
    hero.addEventListener('mouseleave', () => { if (pausado) { pausado = false; this._arrancarSlider(elegidas.length, ir); } });
  }

  private _arrancarSlider(total: number, ir: (n: number) => void): void {
    this._detenerSlider();
    const quietos = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    if (total < 2 || quietos) { return; }
    this._timer = window.setInterval(() => { ir(this._slide + 1); }, TIEMPO_SLIDER);
  }

  // ---------------------------------------------------------------- filtros

  private _pintarFiltros(): void {
    const cont = this.domElement.querySelector('#np-filtrar') as HTMLDivElement | null;
    if (!cont) { return; }

    const categorias: string[] = [];
    const etiquetas: string[] = [];
    this._items.forEach((item: INoticiaItem) => {
      const c = this._obtenerCategoria(item);
      if (c && categorias.indexOf(c) === -1) { categorias.push(c); }
      etiquetasDe(item.Etiquetas).forEach(t => { if (etiquetas.indexOf(t) === -1) { etiquetas.push(t); } });
    });
    categorias.sort();
    etiquetas.sort();

    const radio = (nombre: string, valor: string, texto: string, marcado: boolean): string =>
      `<label class="np-radio"><input type="radio" name="np-${nombre}" value="${esc(valor)}"${marcado ? ' checked' : ''}/> ${esc(texto)}</label>`;

    const fechas: Array<[string, string]> = [['todo', 'Todo'], ['hoy', 'Hoy'], ['semana', 'Esta semana'], ['mes', 'Último mes'], ['anio', 'Último año']];

    const colCategorias = categorias.length
      ? `<fieldset><legend>Categoría</legend>${radio('cat', '', 'Todas', true)}${categorias.map(c => radio('cat', c, c, false)).join('')}</fieldset>`
      : '';
    const colEtiquetas = etiquetas.length
      ? `<div><span class="np-leyenda">Etiquetas</span><div class="np-etqs">${etiquetas.map(t => `<label class="np-etq"><input type="checkbox" value="${esc(t)}"/><span>${esc(t)}</span></label>`).join('')}</div></div>`
      : '';

    cont.innerHTML = `
      <button type="button" class="np-toggle" id="np-toggle" aria-expanded="false" aria-controls="np-panel">
        <span class="np-toggle-ico" aria-hidden="true">+</span><span>Filtrar</span>
      </button>
      <div class="np-panel" id="np-panel" hidden>
        <div class="np-cols">
          ${colCategorias}
          <fieldset><legend>Fecha de publicación</legend>${fechas.map((f, i) => radio('fecha', f[0], f[1], i === 0)).join('')}</fieldset>
          <div><label class="np-leyenda" for="np-texto">Buscar</label><input type="search" class="np-texto" id="np-texto" placeholder="buscar..." /></div>
          ${colEtiquetas}
        </div>
        <div class="np-acciones">
          <button type="button" class="np-buscar" id="np-buscar">buscar</button>
          <button type="button" class="np-limpiar" id="np-limpiar">Limpiar filtros</button>
        </div>
      </div>
      <p class="np-resultado" id="np-resultado" hidden></p>
    `;

    const boton = cont.querySelector('#np-toggle') as HTMLButtonElement;
    const panel = cont.querySelector('#np-panel') as HTMLDivElement;
    boton.addEventListener('click', () => {
      const abierto = boton.getAttribute('aria-expanded') === 'true';
      boton.setAttribute('aria-expanded', abierto ? 'false' : 'true');
      if (abierto) { panel.setAttribute('hidden', ''); } else { panel.removeAttribute('hidden'); }
      if (this._ancho) { this._ancho.actualizar(); }
    });

    const leer = (): void => {
      const rc = panel.querySelector('input[name="np-cat"]:checked') as HTMLInputElement | null;
      const rf = panel.querySelector('input[name="np-fecha"]:checked') as HTMLInputElement | null;
      const tx = panel.querySelector('#np-texto') as HTMLInputElement;
      const marcadas = panel.querySelectorAll('.np-etq input:checked');
      const tags: string[] = [];
      for (let i = 0; i < marcadas.length; i++) { tags.push((marcadas[i] as HTMLInputElement).value); }
      this._filtro = { categoria: rc ? rc.value : '', fecha: rf ? rf.value : 'todo', texto: tx.value.trim(), etiquetas: tags };
      this._visibles = TAMANO_PAGINA;
      this._pintarLista();
    };

    (cont.querySelector('#np-buscar') as HTMLButtonElement).addEventListener('click', leer);
    (cont.querySelector('#np-texto') as HTMLInputElement).addEventListener('keydown', (e: KeyboardEvent) => {
      if (e.key === 'Enter') { e.preventDefault(); leer(); }
    });
    (cont.querySelector('#np-limpiar') as HTMLButtonElement).addEventListener('click', () => {
      const rc = panel.querySelector('input[name="np-cat"]') as HTMLInputElement | null;
      const rf = panel.querySelector('input[name="np-fecha"]') as HTMLInputElement | null;
      if (rc) { rc.checked = true; }
      if (rf) { rf.checked = true; }
      (panel.querySelector('#np-texto') as HTMLInputElement).value = '';
      const cs = panel.querySelectorAll('.np-etq input');
      for (let i = 0; i < cs.length; i++) { (cs[i] as HTMLInputElement).checked = false; }
      leer();
    });
  }

  private _hayFiltros(): boolean {
    const f = this._filtro;
    return !!(f.categoria || f.texto || f.etiquetas.length || f.fecha !== 'todo');
  }

  private _filtrados(): INoticiaItem[] {
    const f = this._filtro;
    const texto = f.texto.toLowerCase();
    const ahora = new Date().getTime();
    const dias: { [k: string]: number } = { semana: 7, mes: 30, anio: 365 };

    return this._items.filter((item: INoticiaItem) => {
      if (f.categoria && this._obtenerCategoria(item) !== f.categoria) { return false; }
      if (texto) {
        const pajar = (tituloPlano(item.Title) + ' ' + (item.Resumen || '') + ' ' + (item.Etiquetas || '')).toLowerCase();
        if (pajar.indexOf(texto) === -1) { return false; }
      }
      if (f.etiquetas.length) {
        const propias = etiquetasDe(item.Etiquetas);
        if (!f.etiquetas.some(t => propias.indexOf(t) !== -1)) { return false; }
      }
      if (f.fecha !== 'todo') {
        const creada = new Date(item.Created);
        if (f.fecha === 'hoy') {
          if (creada.toDateString() !== new Date().toDateString()) { return false; }
        } else if (ahora - creada.getTime() > dias[f.fecha] * 86400000) {
          return false;
        }
      }
      return true;
    });
  }

  // ---------------------------------------------------------------- lista

  private _pintarLista(): void {
    const contenedor = this.domElement.querySelector('#noticias-lista') as HTMLDivElement | null;
    if (!contenedor) { return; }

    const modo = this._modo();
    let lista = this._filtrados();

    // Resultado de la búsqueda (solo página Noticias)
    const resultado = this.domElement.querySelector('#np-resultado') as HTMLElement | null;
    if (resultado) {
      if (this._hayFiltros()) {
        resultado.textContent = lista.length === 1 ? '1 noticia encontrada' : `${lista.length} noticias encontradas`;
        resultado.removeAttribute('hidden');
      } else {
        resultado.setAttribute('hidden', '');
      }
    }

    if (lista.length === 0) {
      contenedor.innerHTML = this._hayFiltros()
        ? `<p class="noticias-vacio">No hay noticias que coincidan con tu búsqueda.</p>`
        : `<p class="noticias-vacio">Todavía no hay noticias publicadas.</p>`;
      return;
    }

    if (modo === 'compacto') {
      this._pintarCarrusel(lista);
      return;
    }

    if (modo === 'pagina') {
      // Sin filtros, las que ya salen en el slider no se repiten abajo (salvo que no quede ninguna otra).
      if (!this._hayFiltros()) {
        const sinHero = lista.filter(i => this._ocultasHero.indexOf(i.Id) === -1);
        if (sinHero.length) { lista = sinHero; }
      }
      const mostradas = lista.slice(0, this._visibles);
      const faltan = lista.length - mostradas.length;
      contenedor.innerHTML = mostradas.map(item => this._tarjetaMosaicoHtml(item)).join('');

      // "Cargar más" va fuera del mosaico para no quedar dentro de las columnas.
      const previo = this.domElement.querySelector('#np-mas-cont');
      if (previo && previo.parentNode) { previo.parentNode.removeChild(previo); }
      if (faltan > 0 && contenedor.parentNode) {
        const div = document.createElement('div');
        div.id = 'np-mas-cont';
        div.innerHTML = `<button type="button" class="np-mas" id="np-mas">Cargar más (${faltan})</button>`;
        contenedor.parentNode.appendChild(div);
        (div.querySelector('#np-mas') as HTMLButtonElement).addEventListener('click', () => {
          this._visibles += TAMANO_PAGINA;
          this._pintarLista();
        });
      }
      if (this._ancho) { this._ancho.actualizar(); }
      return;
    }

    // destacado: primera noticia grande, el resto en grilla
    const primera = lista[0];
    const resto = lista.slice(1);
    const restoHtml = resto.length
      ? `<div class="noticias-grid">${resto.map(item => this._tarjetaHtml(item)).join('')}</div>`
      : '';
    contenedor.innerHTML = this._tarjetaDestacadaHtml(primera) + restoHtml;
  }

  // Tarjeta del mosaico (página Noticias): foto arriba, categoría y fecha, título con resalte, resumen, "Ver noticia" y pastillas.
  private _tarjetaMosaicoHtml(item: INoticiaItem): string {
    const cat = this._obtenerCategoria(item);
    const meta = [cat, fechaTexto(item.Created)].filter(x => !!x).map(x => esc(x)).join(' · ');
    return `
      <a class="np-card" href="${this._urlDetalle(item.Id)}">
        <span class="np-card-marco"><span class="np-card-img" style="${this._estiloImagen(this._obtenerImagenUrl(item))}"></span></span>
        <span class="np-card-cuerpo">
          <span class="np-card-meta">${meta}</span>
          <h3>${tituloHtml(item.Title)}</h3>
          ${item.Resumen ? `<p>${esc(item.Resumen)}</p>` : ''}
          <span class="np-vermas">Ver noticia ›</span>
          ${this._pildoras(item)}
        </span>
      </a>
    `;
  }

  private _tarjetaHtml(item: INoticiaItem): string {
    const imagenUrl = this._obtenerImagenUrl(item);
    const categoria = this._obtenerCategoria(item);
    return `
      <a class="noticias-card" href="${this._urlDetalle(item.Id)}">
        ${imagenUrl ? `<span class="noticias-card-imagen" style="${this._estiloImagen(imagenUrl)}"></span>` : ''}
        ${categoria ? `<span class="noticias-tag">${esc(categoria)}</span><br/>` : ''}
        <span class="noticias-card-fecha">${fechaTexto(item.Created)}</span>
        <h3 class="noticias-card-titulo">${esc(tituloPlano(item.Title))}</h3>
        <p class="noticias-card-resumen">${esc(item.Resumen)}</p>
      </a>
    `;
  }

  // Tarjeta grande del Inicio: imagen (o degradado de marca si no hay), categoría, fecha, título, resumen y "Leer más".
  // ---------------------------------------------------------------- carrusel (Inicio)
  // Tres copias de la lista en fila (para que no tenga principio ni fin): se parte de la copia del medio y, al terminar
  // cada desplazamiento, si se salió de ella se salta en seco a la posición equivalente.

  private _cIdx: number = 0;
  private _cOcupado: boolean = false;
  private _cArrastre: number = 0;
  private _cRO: ResizeObserver | undefined;

  private _detenerCarrusel(): void {
    this._detenerSlider();
    if (this._cRO) { this._cRO.disconnect(); this._cRO = undefined; }
  }

  private _pintarCarrusel(lista: INoticiaItem[]): void {
    const cont = this.domElement.querySelector('#noticias-lista') as HTMLDivElement | null;
    if (!cont) { return; }
    this._detenerCarrusel();
    const n = lista.length;
    const copias = n > 1 ? 3 : 1;
    this._cIdx = n > 1 ? n : 0;
    this._cOcupado = false;

    let tarjetas = '';
    for (let c = 0; c < copias; c++) {
      lista.forEach((item, k) => {
        const extra = c === 1 ? '' : ' tabindex="-1"';
        tarjetas += this._tarjetaGrandeHtml(item).replace('<a class="noticias-card', `<a data-i="${c * n + k}"${extra} class="noticias-card`);
      });
    }
    const nav = n > 1
      ? `<div class="nc-nav">
           <button type="button" class="nc-flecha" data-d="-1" aria-label="Noticia anterior">‹</button>
           <span class="nc-dots">${lista.map((_, k) => `<button type="button" class="nc-dot" data-k="${k}" aria-label="Ir a la noticia ${k + 1}"></button>`).join('')}</span>
           <button type="button" class="nc-flecha" data-d="1" aria-label="Noticia siguiente">›</button>
         </div>`
      : '';
    cont.className = 'noticias-lista nc';
    cont.innerHTML = `<div class="nc-vp"><div class="nc-track">${tarjetas}</div></div>${nav}`;

    const vp = cont.querySelector('.nc-vp') as HTMLElement;
    const track = cont.querySelector('.nc-track') as HTMLElement;

    const posicionar = (animar: boolean): void => {
      const cards = track.children;
      const act = cards[this._cIdx] as HTMLElement | undefined;
      if (!act) { return; }
      if (!animar) { track.classList.add('nc-sin'); track.style.transition = 'none'; }
      track.style.transform = `translateX(${Math.round(vp.clientWidth / 2 - (act.offsetLeft + act.offsetWidth / 2))}px)`;
      for (let i = 0; i < cards.length; i++) { cards[i].classList.toggle('nc-act', i === this._cIdx); }
      const puntos = cont.querySelectorAll('.nc-dot');
      for (let i = 0; i < puntos.length; i++) { puntos[i].classList.toggle('nc-dot-on', i === this._cIdx % n); }
      if (!animar) { void track.offsetWidth; track.style.transition = ''; track.classList.remove('nc-sin'); }
    };

    const ir = (destino: number): void => {
      if (n < 2 || this._cOcupado) { return; }
      this._cOcupado = true;
      this._cIdx = destino;
      posicionar(true);
      window.setTimeout(() => {
        if (this._cIdx < n) { this._cIdx += n; posicionar(false); }
        else if (this._cIdx >= 2 * n) { this._cIdx -= n; posicionar(false); }
        this._cOcupado = false;
      }, 580);
    };

    cont.addEventListener('click', (e: Event) => {
      const t = e.target as HTMLElement;
      const flecha = t.closest('.nc-flecha') as HTMLElement | null;
      if (flecha) { ir(this._cIdx + (flecha.getAttribute('data-d') === '-1' ? -1 : 1)); return; }
      const punto = t.closest('.nc-dot') as HTMLElement | null;
      if (punto) { ir(n + parseInt(punto.getAttribute('data-k') || '0', 10)); return; }
      const card = t.closest('.noticias-card-grande') as HTMLElement | null;
      if (!card) { return; }
      if (Date.now() - this._cArrastre < 450) { e.preventDefault(); return; }       // era un arrastre, no un clic
      const i = parseInt(card.getAttribute('data-i') || '-1', 10);
      if (n > 1 && i >= 0 && i !== this._cIdx) { e.preventDefault(); ir(i); }       // una vecina: primero se centra
    });

    // Deslizar con el dedo o arrastrando con el mouse.
    let x0 = 0; let abajo = false;
    vp.addEventListener('dragstart', (e: Event) => e.preventDefault());
    vp.addEventListener('pointerdown', (e: PointerEvent) => { x0 = e.clientX; abajo = true; });
    vp.addEventListener('pointercancel', () => { abajo = false; });
    vp.addEventListener('pointerup', (e: PointerEvent) => {
      if (!abajo) { return; }
      abajo = false;
      const dx = e.clientX - x0;
      if (Math.abs(dx) > 50) { this._cArrastre = Date.now(); ir(this._cIdx + (dx < 0 ? 1 : -1)); }
    });

    // Avance automático; se detiene mientras el mouse o el teclado están sobre el carrusel.
    const reducir = !!(window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches);
    if (n > 1 && !reducir && this.displayMode !== DisplayMode.Edit) {
      const arrancar = (): void => { this._detenerSlider(); this._timer = window.setInterval(() => ir(this._cIdx + 1), 6500); };
      cont.addEventListener('mouseenter', () => this._detenerSlider());
      cont.addEventListener('mouseleave', arrancar);
      cont.addEventListener('focusin', () => this._detenerSlider());
      cont.addEventListener('focusout', arrancar);
      arrancar();
    }

    posicionar(false);
    window.setTimeout(() => posicionar(false), 450);   // por si el ancho completo se ajustó después
    if (typeof ResizeObserver !== 'undefined') {
      this._cRO = new ResizeObserver(() => { if (!this._cOcupado) { posicionar(false); } });
      this._cRO.observe(vp);
    }
  }

  private _tarjetaGrandeHtml(item: INoticiaItem): string {
    const imagenUrl = this._obtenerImagenUrl(item);
    const categoria = this._obtenerCategoria(item);
    return `
      <a class="noticias-card noticias-card-grande" href="${this._urlDetalle(item.Id)}">
        <span class="ng-marco"><span class="ng-img" style="${this._estiloImagen(imagenUrl)}">${categoria ? `<span class="ng-tag">${esc(categoria)}</span>` : ''}</span></span>
        <span class="ng-cuerpo">
          <span class="noticias-card-fecha">${fechaTexto(item.Created)}</span>
          <h3 class="noticias-card-titulo">${esc(tituloPlano(item.Title))}</h3>
          <p class="noticias-card-resumen">${esc(item.Resumen)}</p>
          <span class="ng-mas">Leer más →</span>
        </span>
      </a>
    `;
  }

  private _tarjetaDestacadaHtml(item: INoticiaItem): string {
    const categoria = this._obtenerCategoria(item);
    return `
      <a class="noticias-destacada" href="${this._urlDetalle(item.Id)}">
        <span class="noticias-destacada-imagen" style="${this._estiloImagen(this._obtenerImagenUrl(item))}"></span>
        <span class="noticias-destacada-texto">
          ${categoria ? `<span class="noticias-tag">${esc(categoria)}</span>` : ''}
          <span class="noticias-card-fecha">${fechaTexto(item.Created)}</span>
          <h3>${esc(tituloPlano(item.Title))}</h3>
          <p>${esc(item.Resumen)}</p>
        </span>
      </a>
    `;
  }

  private _renderError(listName: string): void {
    const contenedor = this.domElement.querySelector('#noticias-lista');
    if (!contenedor) { return; }
    contenedor.innerHTML = `<p class="noticias-error">No se pudo cargar la lista "${esc(listName)}". Verificá que exista en este sitio.</p>`;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Configuración de Noticias' },
          groups: [
            {
              groupName: 'General',
              groupFields: [
                PropertyPaneTextField('nombreLista', { label: 'Nombre de la lista de SharePoint' }),
                PropertyPaneTextField('cantidad', { label: 'Cantidad de noticias a mostrar (no aplica al estilo Página completa)' }),
                PropertyPaneToggle('mostrarVerTodas', { label: 'Mostrar enlace "Ver todas"' }),
                PropertyPaneToggle('sobrePortada', { label: 'Subir sobre la portada (solo estilo Compacto, justo debajo de Bienvenida)', checked: this.properties.sobrePortada !== false }),
                PropertyPaneTextField('urlPaginaNoticias', { label: 'URL de la página de Noticias' }),
                PropertyPaneTextField('urlPaginaDetalle', { label: 'URL de la página de detalle de una noticia' }),
                PropertyPaneDropdown('modo', {
                  label: 'Estilo de la sección',
                  options: [
                    { key: 'compacto', text: 'Compacto (tarjetas en fila, para Inicio)' },
                    { key: 'destacado', text: 'Destacado (noticia grande + grilla)' },
                    { key: 'pagina', text: 'Página completa (slider + filtros + mosaico, ancho total)' }
                  ]
                })
              ]
            },
            {
              groupName: 'Columnas de la lista',
              groupFields: [
                PropertyPaneTextField('columnaImagen', {
                  label: 'Columna de imagen (por defecto "Imagen")',
                  description: 'Columna de tipo "Hipervínculo o imagen" en la lista Noticias'
                }),
                PropertyPaneTextField('columnaCategoria', {
                  label: 'Columna de categoría (por defecto "Categoria")',
                  description: 'Columna de tipo opción o texto'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
