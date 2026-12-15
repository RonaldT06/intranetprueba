import { override } from '@microsoft/decorators';
import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName
} from '@microsoft/sp-application-base';
import logoSten from './assets/logo-sten-rojo.png';
import { irA, seccionActiva } from '../../common/desplazar';
import { FUNCIONES } from '../../common/funciones';
import { leerFavoritas, alCambiarFavoritas, logoIncluidoDe } from '../../common/appsFavoritas';

export interface IStenHeaderApplicationCustomizerProperties {
  // 'pagina' = sitio de área de una sola hoja (Información · Documentos · Aplicaciones en la misma página).
  // Se pone al registrar la acción personalizada: ClientSideComponentProperties = {"modo":"pagina"}
  modo?: string;
  // Con {"modo":"pagina","equipo":true} el menú muestra también «Equipo» (sección con id «equipo»)
  equipo?: boolean;
}

export default class StenHeaderApplicationCustomizer
  extends BaseApplicationCustomizer<IStenHeaderApplicationCustomizerProperties> {

  private topPlaceholder: PlaceholderContent | undefined;
  private _clicOk = false;
  private _alDesplazar: (() => void) | undefined;
  private _quitarFav: (() => void) | undefined;

  // 👉 Reemplazar cada "#" por la URL real de cada página.
  private navItems = [
    { label: 'Inicio',       url: '/sites/Intranet/SitePages/TopicHome.aspx' },
    { label: 'Noticias',     url: '/sites/Intranet/SitePages/Noticias.aspx' },
    { label: 'Áreas',        url: '/sites/Intranet/SitePages/Areas.aspx' },
    { label: 'Documentos',   url: '/sites/Intranet/SitePages/Documentos.aspx' },
    { label: 'Aplicaciones', url: '/sites/Intranet/SitePages/Aplicaciones.aspx' },
    { label: 'Soporte TI',   url: '/sites/Intranet/SitePages/SoporteTI.aspx' },
    { label: 'Directorio',   url: '/sites/Intranet/SitePages/Directorio.aspx' },
    { label: 'Organigrama',  url: '/sites/Intranet/SitePages/Organigrama.aspx' },
  ].filter(i => FUNCIONES.organigrama || i.label !== 'Organigrama');

  // 👉 Otros sitios de área (por ejemplo Customer Service Colombia): menú propio con solo Inicio, Documentos y
  //    Aplicaciones del sitio, más un enlace de regreso al Intranet. Se activa solo: cualquier web que no sea el
  //    Intranet usa este menú, calculado con su propia dirección.
  private _itemsDelMenu(): { label: string; url: string; ancla?: string }[] {
    const web = (this.context.pageContext.web.serverRelativeUrl || '').replace(/\/$/, '');
    if (!web || web.toLowerCase() === '/sites/intranet') { return this.navItems; }
    if (this.properties && this.properties.modo === 'pagina') {
      // Sitio de una sola página: cada opción baja a su sección (Información, Documentos, Aplicaciones)
      const equipo = this.properties.equipo ? [{ label: 'Equipo', url: `${web}/SitePages/Home.aspx`, ancla: 'equipo' }] : [];
      return [
        { label: 'Información',  url: `${web}/SitePages/Home.aspx`, ancla: 'informacion' },
        ...equipo,
        { label: 'Documentos',   url: `${web}/SitePages/Home.aspx`, ancla: 'documentos' },
        { label: 'Aplicaciones', url: `${web}/SitePages/Home.aspx`, ancla: 'aplicaciones' },
        { label: '← Intranet',   url: '/sites/Intranet/SitePages/TopicHome.aspx' },
      ];
    }
    return [
      { label: 'Inicio',       url: `${web}/SitePages/Home.aspx` },
      { label: 'Documentos',   url: `${web}/SitePages/Documentos.aspx` },
      { label: 'Aplicaciones', url: `${web}/SitePages/Aplicaciones.aspx` },
      { label: '← Intranet',   url: '/sites/Intranet/SitePages/TopicHome.aspx' },
    ];
  }

  @override
  public onInit(): Promise<void> {
    this.context.placeholderProvider.changedEvent.add(this, this._renderPlaceHolder);
    // al navegar entre páginas sin recargar, se vuelve a pintar para marcar la opción activa
    this.context.application.navigatedEvent.add(this, this._renderPlaceHolder);
    this._renderPlaceHolder();
    this._hideNativeHeader();
    // la barra «Mis favoritas» se actualiza sola cuando se marca o desmarca una estrella (en esta pestaña o en otra)
    this._quitarFav = alCambiarFavoritas(() => { this._pintarFavoritas(); });
    if (this.properties && this.properties.modo === 'pagina') {
      this._alDesplazar = (): void => { this._marcarSeccion(); };
      document.addEventListener('scroll', this._alDesplazar, true);
    }
    return Promise.resolve();
  }

  protected onDispose(): void {
    if (this._quitarFav) { this._quitarFav(); this._quitarFav = undefined; }
    if (this._alDesplazar) { document.removeEventListener('scroll', this._alDesplazar, true); this._alDesplazar = undefined; }
  }

  // ---- páginas de una sola hoja: sección visible y desplazamiento suave ----
  private _idsSecciones(): string[] {
    return this._itemsDelMenu().filter(i => !!i.ancla).map(i => i.ancla as string);
  }

  private _seccionActual(): string {
    const ids = this._idsSecciones();
    return ids.length ? seccionActiva(ids, 170) : '';
  }

  private _marcarSeccion(): void {
    if (!this.topPlaceholder || !this.topPlaceholder.domElement) { return; }
    const id = this._seccionActual();
    const enlaces = this.topPlaceholder.domElement.querySelectorAll('a[data-ancla]');
    for (let i = 0; i < enlaces.length; i++) {
      const a = enlaces[i] as HTMLElement;
      const on = a.getAttribute('data-ancla') === id;
      a.classList.toggle('stenNav-activo', on);
      if (on) { a.setAttribute('aria-current', 'location'); } else { a.removeAttribute('aria-current'); }
    }
  }

  private _hideNativeHeader(): void {
    const styleId = 'sten-hide-native-header';
    if (document.getElementById(styleId)) {
      return;
    }
    const style = document.createElement('style');
    style.id = styleId;
    style.innerHTML = `.ms-compositeHeader { display: none !important; } #spSiteHeader { display: none !important; } .CanvasZone { background-color: #F7F7F8 !important; }`;
    document.head.appendChild(style);
  }

  // ---- barra «Mis favoritas»: las aplicaciones marcadas con la estrella, a un clic desde cualquier página ----
  private _pintarFavoritas(): void {
    if (!this.topPlaceholder || !this.topPlaceholder.domElement) { return; }
    const barra = this.topPlaceholder.domElement.querySelector('.stenFav') as HTMLElement | null;
    if (!barra) { return; }
    const usuario = this.context.pageContext.user.loginName || '';
    const favs = leerFavoritas(usuario);
    if (!favs.length) { barra.setAttribute('hidden', ''); barra.innerHTML = ''; return; }

    const esc = (t: string): string => (t || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    const chips = favs.map(f => {
      const logo = f.l || logoIncluidoDe(f.t);
      const inicial = esc((f.t || '?').trim().charAt(0).toUpperCase());
      const ico = logo ? `<img src="${esc(logo)}" alt="" />` : inicial;
      return `<li><a class="stenFav-chip" href="${esc(f.u)}" target="_blank" rel="noopener noreferrer" title="${esc(f.t)}">` +
             `<span class="stenFav-ico" data-inicial="${inicial}">${ico}</span><span>${esc(f.t)}</span></a></li>`;
    }).join('');

    // «Ver todas» lleva a Aplicaciones (en los sitios de una sola hoja, baja a esa sección)
    const apps = this._itemsDelMenu().filter(i => i.label === 'Aplicaciones')[0];
    const todas = apps
      ? `<a class="stenFav-todas" href="${esc(apps.url)}${apps.ancla ? '#' + apps.ancla : ''}"${apps.ancla ? ` data-fav-ancla="${apps.ancla}"` : ''}>Ver todas →</a>`
      : '';

    barra.innerHTML =
      `<div class="stenFav-label" role="img" aria-label="Mis favoritas"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 2l3.09 6.26L22 9.27l-5 4.87 1.18 6.88L12 17.77l-6.18 3.25L7 14.14 2 9.27l6.91-1.01L12 2z"/></svg><span class="stenFav-txt">Mis favoritas</span></div>` +
      `<ul class="stenFav-lista" aria-label="Mis aplicaciones favoritas">${chips}</ul>${todas}`;
    barra.removeAttribute('hidden');

    // con el ratón, la rueda desplaza la barra de lado a lado cuando las favoritas no caben
    const lista = barra.querySelector('.stenFav-lista') as HTMLElement | null;
    if (lista) {
      lista.addEventListener('wheel', (e: WheelEvent) => {
        if (lista.scrollWidth > lista.clientWidth + 1 && Math.abs(e.deltaY) > Math.abs(e.deltaX)) {
          lista.scrollLeft += e.deltaY;
          e.preventDefault();
        }
      }, { passive: false });
    }

    // si un logo no carga, se muestra la inicial de la aplicación
    const imgs = barra.querySelectorAll('.stenFav-ico img');
    for (let i = 0; i < imgs.length; i++) {
      const im = imgs[i] as HTMLImageElement;
      im.addEventListener('error', () => {
        const caja = im.parentElement;
        if (caja) { caja.textContent = caja.getAttribute('data-inicial') || ''; }
      });
    }
  }

  private _renderPlaceHolder(): void {
    if (!this.topPlaceholder) {
      this.topPlaceholder = this.context.placeholderProvider.tryCreateContent(
        PlaceholderName.Top,
        { onDispose: () => { /* no-op */ } }
      );
    }

    if (!this.topPlaceholder || !this.topPlaceholder.domElement) {
      return;
    }

    // Opción activa (la página en la que está la persona): se marca en rojo con subrayado, como en la web de STEN.
    const quitar = (u: string): string => decodeURIComponent(u).split('?')[0].split('#')[0].replace(/\/$/, '').toLowerCase();
    const actual = quitar(window.location.pathname);
    const raizWeb = quitar(this.context.pageContext.web.serverRelativeUrl || '');
    const items = this._itemsDelMenu();
    const itemsHtml = items
      .map((item, i) => {
        const destino = quitar(item.url);
        if (item.ancla) {
          // En una página de una sola hoja se marca la sección que se está viendo (se actualiza al desplazarse)
          const enHome = actual === destino || actual === raizWeb;
          const activa = enHome && item.ancla === this._seccionActual();
          return `<li class="stenNav-item"><a href="${item.url}#${item.ancla}" data-ancla="${item.ancla}"${activa ? ' class="stenNav-activo" aria-current="location"' : ''}>${item.label}</a></li>`;
        }
        const esActivo = actual === destino || (i === 0 && actual === raizWeb);
        return `<li class="stenNav-item"><a href="${item.url}"${esActivo ? ' class="stenNav-activo" aria-current="page"' : ''}>${item.label}</a></li>`;
      })
      .join('');

    this.topPlaceholder.domElement.innerHTML = `
      <style>
        .stenNav {
          display: grid;
          grid-template-columns: 1fr auto 1fr;
          align-items: center;
          width: 100%;
          background: #ffffff;
          border-bottom: 1px solid #ececee;
          font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif;
          box-sizing: border-box;
        }
        .stenNav-logo { grid-column: 1; display: flex; align-items: center; padding-left: 24px; }
        .stenNav-logo a { display: block; line-height: 0; }
        .stenNav-logo img { height: 34px; display: block; }
        .stenNav-list { grid-column: 2; display: flex; list-style: none; margin: 0; padding: 0; gap: 4px; }
        .stenNav-item a {
          position: relative; display: block; padding: 24px 18px; color: #313131; text-decoration: none;
          font-size: 16px; white-space: nowrap;
          transition: color 0.2s ease, background-color 0.2s ease, text-shadow 0.2s ease;
        }
        /* línea roja que crece desde el centro */
        .stenNav-item a::after {
          content: ''; position: absolute; left: 18px; right: 18px; bottom: 14px; height: 2px; background: #D70D17;
          transform: scaleX(0); transform-origin: center; transition: transform 0.25s ease;
        }
        /* al pasar el cursor: el texto se enciende en rojo, con un leve resplandor y la línea roja */
        .stenNav-item a:hover, .stenNav-item a:focus-visible {
          color: #D70D17; background-color: rgba(215, 13, 23, 0.07); text-shadow: 0 0 14px rgba(215, 13, 23, 0.35);
          outline: none;
        }
        .stenNav-item a:hover::after, .stenNav-item a:focus-visible::after { transform: scaleX(1); }
        .stenNav-item a.stenNav-activo { color: #D70D17; }
        .stenNav-item a.stenNav-activo::after { transform: scaleX(1); }
        @media (max-width: 900px) {
          .stenNav { display: flex; flex-direction: column; align-items: stretch; }
          .stenNav-logo { padding: 12px 16px 0; }
          .stenNav-logo img { height: 28px; }
          .stenNav-list { overflow-x: auto; -webkit-overflow-scrolling: touch; scrollbar-width: none; min-width: 0; gap: 0; }
          .stenNav-list::-webkit-scrollbar { display: none; }
          .stenNav-item a { padding: 14px 14px; }
          .stenNav-item a::after { left: 14px; right: 14px; bottom: 8px; }
        }
        @media (prefers-reduced-motion: reduce) { .stenNav-item a, .stenNav-item a::after { transition: none; } }

        /* ---- barra «Mis favoritas» (aplicaciones marcadas con la estrella) ---- */
        .stenFav {
          display: flex; align-items: center; gap: 14px; width: 100%; box-sizing: border-box; padding: 9px 24px;
          background: #faf9f9; border-bottom: 1px solid #ececee;
          font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif;
        }
        .stenFav[hidden] { display: none; }
        .stenFav-label {
          display: flex; align-items: center; gap: 6px; flex: none;
          font-size: 12px; font-weight: 700; letter-spacing: 0.06em; text-transform: uppercase; color: #6b6b72;
        }
        .stenFav-label svg { width: 16px; height: 16px; fill: #f2b01e; display: block; }
        .stenFav-lista {
          display: flex; align-items: center; gap: 8px; flex: 1; min-width: 0; margin: 0; padding: 3px 2px;
          list-style: none; overflow-x: auto; -webkit-overflow-scrolling: touch; scrollbar-width: none;
          /* si hay más favoritas de las que caben, el borde derecho se difumina para indicar que se puede deslizar */
          padding-right: 26px; -webkit-mask-image: linear-gradient(90deg, #000 calc(100% - 28px), transparent); mask-image: linear-gradient(90deg, #000 calc(100% - 28px), transparent);
        }
        .stenFav-lista::-webkit-scrollbar { display: none; }
        .stenFav-chip {
          display: inline-flex; align-items: center; gap: 8px; padding: 4px 14px 4px 5px; box-sizing: border-box;
          background: #ffffff; border: 1px solid #e4e4e7; border-radius: 999px;
          color: #313131; text-decoration: none; font-size: 14px; line-height: 1.2; white-space: nowrap;
          transition: border-color 0.18s ease, color 0.18s ease, transform 0.18s ease, box-shadow 0.18s ease;
        }
        .stenFav-chip:hover, .stenFav-chip:focus-visible {
          border-color: #D70D17; color: #D70D17; transform: translateY(-1px); box-shadow: 0 4px 12px rgba(215, 13, 23, 0.14); outline: none;
        }
        .stenFav-chip:focus-visible { box-shadow: 0 0 0 2px #ffffff, 0 0 0 4px #D70D17; }
        .stenFav-ico {
          flex: none; width: 26px; height: 26px; border-radius: 50%; background: #f4f4f5; overflow: hidden;
          display: flex; align-items: center; justify-content: center;
          font-size: 12px; font-weight: 700; color: #D70D17;
        }
        .stenFav-ico img { width: 18px; height: 18px; object-fit: contain; display: block; }
        .stenFav-todas {
          flex: none; font-size: 13px; font-weight: 700; color: #D70D17; text-decoration: none; white-space: nowrap;
        }
        .stenFav-todas:hover, .stenFav-todas:focus-visible { text-decoration: underline; outline: none; }
        @media (max-width: 900px) {
          .stenFav { padding: 8px 12px; gap: 10px; }
          .stenFav-txt, .stenFav-todas { display: none; }
        }
        @media (prefers-reduced-motion: reduce) { .stenFav-chip { transition: none; transform: none !important; } }
      </style>
      <nav class="stenNav">
        <div class="stenNav-logo"><a href="${items[0].url}"><img src="${logoSten}" alt="STEN" /></a></div>
        <ul class="stenNav-list">${itemsHtml}</ul>
      </nav>
      <div class="stenFav" hidden></div>
    `;
    this._pintarFavoritas();

    if (!this._clicOk) {
      this._clicOk = true;
      this.topPlaceholder.domElement.addEventListener('click', (e: Event) => {
        const t = e.target as HTMLElement | null;
        const a = t && t.closest ? t.closest('a[data-ancla],a[data-fav-ancla]') as HTMLElement | null : null;
        if (!a) { return; }
        if (irA(a.getAttribute('data-ancla') || a.getAttribute('data-fav-ancla') || '')) { e.preventDefault(); }   // si la sección no está en esta página, el enlace navega a Inicio
      });
    }
  }
}
