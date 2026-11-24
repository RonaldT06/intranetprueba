import { override } from '@microsoft/decorators';
import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName
} from '@microsoft/sp-application-base';
import logoSten from './assets/logo-sten-rojo.png';
import { irA, seccionActiva } from '../../common/desplazar';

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
  ];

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
    if (this.properties && this.properties.modo === 'pagina') {
      this._alDesplazar = (): void => { this._marcarSeccion(); };
      document.addEventListener('scroll', this._alDesplazar, true);
    }
    return Promise.resolve();
  }

  protected onDispose(): void {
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
      </style>
      <nav class="stenNav">
        <div class="stenNav-logo"><a href="${items[0].url}"><img src="${logoSten}" alt="STEN" /></a></div>
        <ul class="stenNav-list">${itemsHtml}</ul>
      </nav>
    `;

    if (!this._clicOk) {
      this._clicOk = true;
      this.topPlaceholder.domElement.addEventListener('click', (e: Event) => {
        const t = e.target as HTMLElement | null;
        const a = t && t.closest ? t.closest('a[data-ancla]') as HTMLElement | null : null;
        if (!a) { return; }
        if (irA(a.getAttribute('data-ancla') || '')) { e.preventDefault(); }   // si la sección no está en esta página, el enlace navega a Inicio
      });
    }
  }
}
