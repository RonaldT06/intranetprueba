import { Version } from '@microsoft/sp-core-library';
import { anchoCompleto, IAnchoCompleto } from '../../common/anchoCompleto';
import { esc } from '../../common/noticiasUtil';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import fondoAreas from './assets/fondo-areas.jpg';
import logoSten from './assets/logo-sten-blanco.png';

export interface IAreasWebPartProps {
  nombreLista: string;
  titulo: string;
  textoIntro: string;
  imagenFondo: string;
}

interface IAreaItem {
  Id: number;
  Title: string;
  Descripcion?: string;
  Responsable?: string;
  Icono?: string;
  Orden?: number;
  Enlace?: { Url?: string } | string;
  [key: string]: unknown;
}

export default class AreasWebPart extends BaseClientSideWebPart<IAreasWebPartProps> {

  // 👉 Cada área es una fila de la lista "Areas":
  //    Title (nombre), Descripcion, Responsable, Icono (opción), Orden (número) y Enlace (dirección del sitio del área).
  //    Si Enlace está vacío, la tarjeta se muestra como "Próximamente".
  //
  //    Diseño (a todo el ancho, como el resto del Intranet): fondo oscuro con una foto real de encofrado STEN,
  //    una red de nodos que representa las áreas conectadas con STEN, y tarjetas-botón grandes encima.
  //    El fondo se puede cambiar desde el panel del webpart ("Imagen de fondo") pegando la dirección de otra imagen
  //    (por ejemplo, una generada con IA); si se deja vacío se usa la que viene en el paquete.

  private _areas: IAreaItem[] = [];
  private _ancho: IAnchoCompleto | undefined;

  // Solo se aceptan enlaces http(s) o rutas del propio sitio.
  private _urlSegura(valor: unknown): string {
    let url = '';
    if (valor && typeof valor === 'object') { url = (valor as { Url?: string }).Url || ''; }
    else if (valor) { url = String(valor); }
    url = url.trim();
    if (/^https?:\/\//i.test(url) || (url.charAt(0) === '/' && url.charAt(1) !== '/')) { return url; }
    return '';
  }

  private _icono(clave: string | undefined): string {
    const base = (d: string): string =>
      `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
    switch ((clave || '').toLowerCase()) {
      case 'personas':  return base('<circle cx="9" cy="8" r="3.2"/><path d="M3 20c0-3.3 2.7-6 6-6s6 2.7 6 6"/><circle cx="17" cy="9" r="2.4"/><path d="M16 14.2c2.7 0 5 2.2 5 5.1"/>');
      case 'engranaje': return base('<circle cx="12" cy="12" r="3.2"/><path d="M12 3v2.5M12 18.5V21M3 12h2.5M18.5 12H21M5.6 5.6l1.8 1.8M16.6 16.6l1.8 1.8M18.4 5.6l-1.8 1.8M7.4 16.6l-1.8 1.8"/>');
      case 'grafica':   return base('<path d="M4 20V5M4 20h16"/><path d="M8 16v-4M12 16V8M16 16v-6"/>');
      case 'moneda':    return base('<circle cx="12" cy="12" r="8.5"/><path d="M14.8 9.2c-.5-.9-1.5-1.4-2.8-1.4-1.6 0-2.7.8-2.7 2 0 3 5.6 1.3 5.6 4.3 0 1.2-1.2 2-2.9 2-1.4 0-2.5-.6-3-1.6M12 6.5v1.3M12 16.2v1.3"/>');
      case 'escudo':    return base('<path d="M12 3l7 3v5.5c0 4.4-3 7.8-7 9.5-4-1.7-7-5.1-7-9.5V6l7-3z"/><path d="M9 12l2.2 2.2L15.5 10"/>');
      case 'chip':      return base('<rect x="7" y="7" width="10" height="10" rx="1.5"/><path d="M10 3v4M14 3v4M10 17v4M14 17v4M3 10h4M3 14h4M17 10h4M17 14h4"/>');
      case 'check':     return base('<circle cx="12" cy="12" r="8.5"/><path d="M8.5 12.3l2.5 2.5 4.8-5"/>');
      case 'camion':    return base('<path d="M3 6h11v10H3zM14 9h4l3 3v4h-7"/><circle cx="7" cy="17.5" r="1.8"/><circle cx="17" cy="17.5" r="1.8"/>');
      case 'regla':     return base('<path d="M4 17L17 4l3 3L7 20H4v-3z"/><path d="M13 8l2 2M10 11l2 2M7 14l2 2"/>');
      case 'balanza':   return base('<path d="M12 4v16M7 20h10M5 7h14"/><path d="M5 7l-2.5 6a3 3 0 0 0 5 0L5 7zM19 7l-2.5 6a3 3 0 0 0 5 0L19 7z"/>');
      case 'carrito':   return base('<path d="M3 4h2.5l2 11h10l2-8H7"/><circle cx="9" cy="19" r="1.5"/><circle cx="17" cy="19" r="1.5"/>');
      case 'megafono':  return base('<path d="M4 10v4h3l8 4V6L7 10H4z"/><path d="M18.5 9.5a4 4 0 0 1 0 5"/>');
      case 'tablero':   return base('<rect x="4" y="4" width="16" height="16" rx="2"/><path d="M9 4v16M9 9h11M9 14h11"/>');
      case 'caja':      return base('<path d="M3.5 7.5L12 3l8.5 4.5v9L12 21l-8.5-4.5v-9z"/><path d="M3.5 7.5L12 12l8.5-4.5M12 12v9"/>');
      case 'fabrica':   return base('<path d="M3 20V10l6 3.5V10l6 3.5V5h3v15H3z"/><path d="M7 20v-3M11 20v-3M15 20v-3"/>');
      case 'matraz':    return base('<path d="M9.5 3h5M10.5 3v6L5 18.5A1.8 1.8 0 0 0 6.6 21h10.8a1.8 1.8 0 0 0 1.6-2.5L13.5 9V3"/><path d="M8 15h8"/>');
      case 'candado':   return base('<rect x="5" y="10.5" width="14" height="10" rx="2"/><path d="M8 10.5V8a4 4 0 0 1 8 0v2.5M12 14.5v2.5"/>');
      case 'tarjeta':   return base('<rect x="3" y="5.5" width="18" height="13" rx="2"/><path d="M3 10h18M7 15h4"/>');
      case 'grua':      return base('<path d="M6 21V8M3 21h6M6 8l12-4M18 4v6"/><path d="M6 8L3 11M16.2 10h3.6v3h-3.6z"/>');
      case 'organigrama': return base('<rect x="9" y="3.5" width="6" height="4.5" rx="1"/><rect x="3" y="15.5" width="6" height="4.5" rx="1"/><rect x="15" y="15.5" width="6" height="4.5" rx="1"/><path d="M12 8v3.5M6 15.5v-4h12v4"/>');
      case 'auriculares': return base('<path d="M4 15v-3a8 8 0 0 1 16 0v3"/><rect x="3" y="14" width="4" height="6" rx="1.5"/><rect x="17" y="14" width="4" height="6" rx="1.5"/><path d="M19 20c0 1-1.5 1.8-4 1.8"/>');
      case 'calendario': return base('<rect x="4" y="5.5" width="16" height="14.5" rx="2"/><path d="M4 10h16M8.5 3.5v4M15.5 3.5v4"/><path d="M8 14h2M14 14h2M8 17h2"/>');
      default:          return base('<path d="M4 21V9l8-5 8 5v12"/><path d="M9 21v-6h6v6M4 21h16"/>'); // Edificio
    }
  }

  public render(): void {
    const titulo = this.properties.titulo || 'Áreas';
    const intro = this.properties.textoIntro || '';
    const fondoPropio = this._urlSegura(this.properties.imagenFondo);
    const fondo = fondoPropio || fondoAreas;

    this.domElement.innerHTML = `
      <style>
        .areas { position: relative; font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; color: #ffffff; background: #231f1f; box-sizing: border-box; overflow: hidden; padding: clamp(36px, 4vw, 72px) 0 clamp(56px, 6vw, 96px); }
        .areas-fondo { position: absolute; left: 0; right: 0; top: 0; height: clamp(560px, 46vw, 940px); background-size: cover; background-position: center top; background-repeat: no-repeat; pointer-events: none; }
        .areas-cont { position: relative; max-width: 1680px; margin: 0 auto; padding: 0 clamp(16px, 3vw, 56px); box-sizing: border-box; }

        .areas-cab { max-width: 760px; margin: 0 0 clamp(32px, 4vw, 56px); }
        .areas-logo { display: block; height: 40px; width: auto; margin-bottom: 34px; }
        .areas-cab h2 { margin: 0; font-size: clamp(44px, 5.6vw, 84px); line-height: 1; font-weight: 700; letter-spacing: -.02em; color: #ffffff; }
        .areas-cab h2::after { content: ''; display: block; width: 84px; height: 6px; border-radius: 3px; background: #D70D17; margin-top: 22px; }
        .areas-intro { margin: 22px 0 0; font-size: clamp(17px, 1.4vw, 22px); line-height: 1.5; color: rgba(255,255,255,.88); max-width: 640px; }
        .areas-busq { display: flex; flex-wrap: wrap; align-items: center; gap: 14px 22px; margin-top: 30px; }
        .areas-buscar { width: 520px; max-width: 100%; box-sizing: border-box; height: 58px; padding: 0 26px; font-size: 17px; font-family: inherit; color: #282323; background: rgba(255,255,255,.96); border: 2px solid transparent; border-radius: 50px; }
        .areas-buscar::placeholder { color: #767171; }
        .areas-buscar:focus { outline: none; border-color: #D70D17; box-shadow: 0 0 0 4px rgba(215,13,23,.35); }
        .areas-cuenta { font-size: 16px; font-weight: 700; color: rgba(255,255,255,.85); }

        .areas-grid { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 22px; }
        .area-card { position: relative; display: flex; flex-direction: column; gap: 14px; min-height: 300px; padding: 30px 30px 30px; box-sizing: border-box; background: #ffffff; color: #282323; border-radius: 20px; overflow: hidden; text-decoration: none;
          box-shadow: 0 10px 30px rgba(0,0,0,.28); transition: transform .25s ease, box-shadow .25s ease; }
        a.area-card:hover { transform: translateY(-6px); box-shadow: 0 20px 44px rgba(0,0,0,.45), 0 0 0 3px #D70D17; }
        a.area-card:focus-visible { outline: 4px solid #ff6b73; outline-offset: 3px; }
        .area-marca { position: absolute; right: -26px; bottom: -26px; width: 170px; height: 170px; color: #D70D17; opacity: .07; pointer-events: none; }
        .area-marca svg { width: 100%; height: 100%; stroke-width: 1; }
        .area-icono { position: relative; flex: 0 0 auto; width: 68px; height: 68px; border-radius: 18px; background: #D70D17; color: #ffffff; display: flex; align-items: center; justify-content: center; transition: background .25s ease, transform .25s ease; }
        .area-icono svg { width: 36px; height: 36px; }
        a.area-card:hover .area-icono { background: #282323; transform: rotate(-6deg) scale(1.05); }
        .area-nombre { position: relative; margin: 6px 0 0; font-size: 26px; line-height: 1.15; font-weight: 700; color: #282323; }
        .area-desc { position: relative; margin: 0; font-size: 16px; line-height: 1.5; color: #5b5b5b; flex: 1; }
        .area-resp { position: relative; font-size: 14px; color: #767171; }
        .area-boton { position: relative; align-self: flex-start; display: inline-flex; align-items: center; gap: 10px; margin-top: 4px; padding: 14px 28px; border-radius: 50px; background: #DA1F26; color: #ffffff; font-size: 17px; font-weight: 700; transition: background .2s ease, gap .2s ease; }
        a.area-card:hover .area-boton { background: #b30b13; gap: 16px; }
        .area-card.pronto { background: rgba(35,31,31,.82); -webkit-backdrop-filter: blur(6px); backdrop-filter: blur(6px); color: #ffffff; box-shadow: inset 0 0 0 1px rgba(255,255,255,.16); }
        .area-card.pronto .area-icono { background: rgba(255,255,255,.18); }
        .area-card.pronto .area-nombre { color: #ffffff; }
        .area-card.pronto .area-desc, .area-card.pronto .area-resp { color: rgba(255,255,255,.7); }
        .area-card.pronto .area-marca { color: #ffffff; opacity: .05; }
        .area-chip { position: relative; align-self: flex-start; display: inline-block; font-size: 14px; font-weight: 700; color: rgba(255,255,255,.85); background: rgba(255,255,255,.14); border-radius: 50px; padding: 10px 22px; }
        .areas-estado { color: rgba(255,255,255,.8); font-size: 17px; text-align: center; padding: 40px 0; grid-column: 1 / -1; }

        @media (max-width: 1500px) { .areas-grid { grid-template-columns: repeat(3, minmax(0, 1fr)); } }
        @media (max-width: 1050px) { .areas-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
        @media (max-width: 700px) {
          .areas-fondo { height: 640px; background-position: 68% top; }
          .areas-fondo::after { content: ''; position: absolute; left: 0; right: 0; top: 0; bottom: 0; background: rgba(35,31,31,.5); }
          .areas-logo { height: 32px; margin-bottom: 20px; }
          .areas-buscar { height: 52px; font-size: 16px; }
          .areas-grid { grid-template-columns: minmax(0, 1fr); gap: 14px; }
          .area-card { min-height: 0; padding: 24px; }
          .area-icono { width: 58px; height: 58px; }
          .area-icono svg { width: 30px; height: 30px; }
          .area-nombre { font-size: 23px; }
        }
        @media (prefers-reduced-motion: reduce) { .area-card, .area-icono, .area-boton { transition: none; } }
      </style>
      <div class="areas">
        <div class="areas-fondo" style="background-image: linear-gradient(180deg, rgba(35,31,31,0) 70%, #231f1f 100%), url('${esc(fondo)}')"></div>
        <div class="areas-cont">
          <header class="areas-cab">
            <img class="areas-logo" src="${esc(logoSten)}" alt="STEN Formwork Systems" />
            <h2>${esc(titulo)}</h2>
            ${intro ? `<p class="areas-intro">${esc(intro)}</p>` : ''}
            <div class="areas-busq">
              <input class="areas-buscar" id="areas-buscar" type="search" placeholder="Buscar un área..." aria-label="Buscar un área" />
              <span class="areas-cuenta" id="areas-cuenta"></span>
            </div>
          </header>
          <div class="areas-grid" id="areas-grid"><p class="areas-estado">Cargando áreas...</p></div>
        </div>
      </div>
    `;

    const caja = this.domElement.querySelector('#areas-buscar') as HTMLInputElement | null;
    if (caja) { caja.addEventListener('input', () => this._pintar(caja.value)); }

    if (!this._ancho) { this._ancho = anchoCompleto(this.domElement, '.areas', () => this.displayMode); }
    this._ancho.actualizar();

    this._cargar();
  }

  protected onDispose(): void {
    if (this._ancho) { this._ancho.liberar(); this._ancho = undefined; }
  }

  private _fetch(conCampos: boolean): Promise<IAreaItem[]> {
    const lista = this.properties.nombreLista || 'Areas';
    const campos = ['Id', 'Title'];
    if (conCampos) { campos.push('Descripcion', 'Responsable', 'Icono', 'Orden', 'Enlace'); }
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${lista}')/items`
      + `?$select=${campos.join(',')}&$top=200`;
    return this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1)
      .then((r: SPHttpClientResponse) => {
        if (!r.ok) { throw new Error(`${r.status} ${r.statusText}`); }
        return r.json();
      })
      .then((d: { value: IAreaItem[] }) => d.value);
  }

  private _cargar(): void {
    this._fetch(true)
      .catch(() => this._fetch(false))
      .then((items) => {
        // Orden por la columna Orden (los vacíos al final) y luego por nombre.
        this._areas = items.sort((a, b) => {
          const oa = typeof a.Orden === 'number' ? a.Orden : 9999;
          const ob = typeof b.Orden === 'number' ? b.Orden : 9999;
          return oa !== ob ? oa - ob : String(a.Title).localeCompare(String(b.Title), 'es');
        });
        this._pintar('');
      })
      .catch((error) => {
        const g = this.domElement.querySelector('#areas-grid');
        if (g) { g.innerHTML = '<p class="areas-estado">No se pudieron cargar las áreas.</p>'; }
        console.error('Error cargando las áreas:', error);
      });
  }

  private _pintar(filtro: string): void {
    const grid = this.domElement.querySelector('#areas-grid') as HTMLDivElement | null;
    if (!grid) { return; }
    const q = filtro.trim().toLowerCase();
    const lista = this._areas.filter(a =>
      !q || (String(a.Title) + ' ' + (a.Descripcion || '') + ' ' + (a.Responsable || '')).toLowerCase().indexOf(q) !== -1);

    const cu = this.domElement.querySelector('#areas-cuenta');
    if (cu) { cu.textContent = this._areas.length ? (q ? `${lista.length} de ${this._areas.length} áreas` : `${this._areas.length} áreas`) : ''; }

    if (!lista.length) {
      grid.innerHTML = `<p class="areas-estado">${this._areas.length ? 'Ninguna área coincide con tu búsqueda.' : 'Todavía no hay áreas cargadas.'}</p>`;
      if (this._ancho) { this._ancho.actualizar(); }
      return;
    }

    grid.innerHTML = lista.map(a => {
      const url = this._urlSegura(a.Enlace);
      const ico = this._icono(a.Icono);
      const cuerpo = `
        <span class="area-marca">${ico}</span>
        <span class="area-icono">${ico}</span>
        <h3 class="area-nombre">${esc(a.Title)}</h3>
        <p class="area-desc">${esc(a.Descripcion || '')}</p>
        ${a.Responsable ? `<div class="area-resp">Responsable: ${esc(a.Responsable)}</div>` : ''}
        ${url ? '<span class="area-boton">Abrir sitio <span aria-hidden="true">→</span></span>' : '<span class="area-chip">Próximamente</span>'}`;
      return url
        ? `<a class="area-card" href="${esc(url)}">${cuerpo}</a>`
        : `<div class="area-card pronto">${cuerpo}</div>`;
    }).join('');
    if (this._ancho) { this._ancho.actualizar(); }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Configuración de Áreas' },
          groups: [
            {
              groupName: 'General',
              groupFields: [
                PropertyPaneTextField('titulo', { label: 'Título' }),
                PropertyPaneTextField('textoIntro', { label: 'Texto de introducción (opcional)', multiline: true }),
                PropertyPaneTextField('nombreLista', { label: 'Nombre de la lista de SharePoint' }),
                PropertyPaneTextField('imagenFondo', {
                  label: 'Imagen de fondo (opcional)',
                  description: 'Dirección (https://… o /sites/…) de otra imagen para el fondo, por ejemplo una generada con IA. Vacío = la de STEN incluida.'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
