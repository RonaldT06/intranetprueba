import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { anchoCompleto, IAnchoCompleto } from '../../common/anchoCompleto';
import { esc } from '../../common/noticiasUtil';

import logoOutlook from './assets/outlook.png';
import logoTeams from './assets/teams.png';
import logoOneDrive from './assets/onedrive.png';
import logoSic4 from './assets/sic4.png';
import logoZoho from './assets/zoho.png';
import logoTickets from './assets/tickets.png';
import logoDocuware from './assets/docuware.png';

export interface IAplicacionesWebPartProps {
  nombreLista: string;
  titulo: string;
  textoIntro: string;
  ancla?: string;   // id de la sección para el menú de páginas de una sola hoja (por defecto 'aplicaciones')
}

interface IAplicacion {
  Id: number;
  Title: string;
  Grupo?: string;
  Descripcion?: string;
  Orden?: number;
  Enlace?: { Url?: string } | string;
  Logo?: { Url?: string } | string;
}

const SIN_GRUPO = 'Otras aplicaciones';
const FAVORITAS = '__fav';

// Logos que ya vienen dentro del paquete: se usan automáticamente si el nombre de la aplicación contiene la palabra clave
// y la fila no tiene su propio logo. Para una aplicación nueva basta poner su logo en la columna Logo de la lista.
const LOGOS_INCLUIDOS: Array<{ clave: string; logo: string }> = [
  { clave: 'sic4', logo: logoSic4 },
  { clave: 'zoho', logo: logoZoho },
  { clave: 'docuware', logo: logoDocuware },
  { clave: 'incidencias', logo: logoTickets },
  { clave: 'outlook', logo: logoOutlook },
  { clave: 'teams', logo: logoTeams },
  { clave: 'onedrive', logo: logoOneDrive }
];

const ESTRELLA = '<svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true"><path d="M12 2.6l2.9 6 6.6.9-4.8 4.6 1.2 6.5L12 17.4 6.1 20.6l1.2-6.5L2.5 9.5l6.6-.9z" stroke-linejoin="round"/></svg>';

export default class AplicacionesWebPart extends BaseClientSideWebPart<IAplicacionesWebPartProps> {

  // 👉 Cada aplicación es una fila de la lista "AplicacionesSTEN":
  //    Title (nombre), Grupo (opción: "Aplicaciones Comerciales"…), Enlace, Descripcion, Logo (imagen) y Orden.
  //    Las secciones salen en el orden de las opciones de la columna Grupo.
  //    Cada persona puede marcar sus favoritas con la estrella (se guardan en su navegador, no en la lista).

  private _apps: IAplicacion[] = [];
  private _grupos: string[] = [];
  private _consulta = '';
  private _grupoSel = '';
  private _favoritas: number[] = [];
  private _ancho: IAnchoCompleto | undefined;
  private _teclas: ((e: KeyboardEvent) => void) | undefined;
  private _clicOk = false;

  private _norm(t: string): string {
    return (t || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').trim();
  }

  private _urlDe(valor: unknown): string {
    let url = '';
    if (valor && typeof valor === 'object') { url = (valor as { Url?: string }).Url || ''; }
    else if (valor) { url = String(valor); }
    url = url.trim();
    if (url && !/^[a-z][a-z0-9+.-]*:/i.test(url) && url.charAt(0) !== '/') { url = 'https://' + url; } // "sic4.sten.es" -> https://sic4.sten.es
    return (/^https?:\/\//i.test(url) || (url.charAt(0) === '/' && url.charAt(1) !== '/')) ? url : '';
  }

  private _logoDe(app: IAplicacion): string {
    let propio = this._urlDe(app.Logo);
    // Vínculo para compartir de SharePoint (…/:i:/s/Sitio/Token): abre una página, no la imagen; con download=1 devuelve el archivo.
    if (propio && /^https?:\/\/[^/]+\/:[a-z]:\//i.test(propio) && !/[?&]download=1/i.test(propio)) {
      propio += (propio.indexOf('?') >= 0 ? '&' : '?') + 'download=1';
    }
    if (propio) { return propio; }
    const n = this._norm(app.Title);
    for (let i = 0; i < LOGOS_INCLUIDOS.length; i++) {
      if (n.indexOf(LOGOS_INCLUIDOS[i].clave) !== -1) { return LOGOS_INCLUIDOS[i].logo; }
    }
    return '';
  }

  private _hostDe(url: string): string {
    const m = /^https?:\/\/([^/?#]+)/i.exec(url);
    return m ? m[1].replace(/^www\./i, '') : '';
  }

  // ---------- favoritas (por persona, en este navegador) ----------
  private _claveFav(): string {
    let usuario = '';
    try { usuario = this.context.pageContext.user.loginName || ''; } catch (e) { usuario = ''; }
    return 'sten-apps-fav:' + usuario.toLowerCase();
  }

  private _leerFavoritas(): void {
    try {
      const v = JSON.parse(window.localStorage.getItem(this._claveFav()) || '[]') as unknown;
      this._favoritas = Array.isArray(v) ? (v as unknown[]).filter(x => typeof x === 'number') as number[] : [];
    } catch (e) { this._favoritas = []; }
  }

  private _guardarFavoritas(): void {
    try { window.localStorage.setItem(this._claveFav(), JSON.stringify(this._favoritas)); } catch (e) { /* sin almacenamiento: no pasa nada */ }
  }

  private _esFav(id: number): boolean { return this._favoritas.indexOf(id) !== -1; }

  private _alternarFav(id: number): void {
    const i = this._favoritas.indexOf(id);
    if (i === -1) { this._favoritas.push(id); } else { this._favoritas.splice(i, 1); }
    this._guardarFavoritas();
    if (this._grupoSel === FAVORITAS && !this._favoritas.length) { this._grupoSel = ''; }
    this._pintar();
  }

  public render(): void {
    const titulo = this.properties.titulo || 'Aplicaciones';
    const intro = this.properties.textoIntro || '';
    this._leerFavoritas();

    this.domElement.innerHTML = `
      <style>
        .apps { position: relative; font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; color: #282323; box-sizing: border-box;
          background: #fff; overflow: hidden; }
        .apps *, .apps *::before, .apps *::after { box-sizing: border-box; }
        /* Fondo claro y discreto: puntos muy suaves y un halo rojo casi imperceptible en la esquina */
        .apps::before { content: ''; position: absolute; inset: 0; pointer-events: none;
          background-image: radial-gradient(rgba(40,35,35,.07) 1.2px, transparent 1.3px); background-size: 26px 26px;
          -webkit-mask-image: linear-gradient(180deg, #000 0, rgba(0,0,0,.35) 340px, transparent 720px);
          mask-image: linear-gradient(180deg, #000 0, rgba(0,0,0,.35) 340px, transparent 720px); }
        .apps::after { content: ''; position: absolute; top: -220px; right: -160px; width: 640px; height: 640px; pointer-events: none;
          background: radial-gradient(closest-side, rgba(215,13,23,.055), rgba(215,13,23,0)); }
        .apps-cont { position: relative; z-index: 1; max-width: 1680px; margin: 0 auto; padding: clamp(28px,3.4vw,56px) clamp(16px,3vw,56px) clamp(40px,4vw,72px); }
        .apps-cab { display: flex; flex-wrap: wrap; align-items: flex-end; justify-content: space-between; gap: 18px 32px; }
        .apps h2 { margin: 0; font-size: clamp(34px,4vw,64px); line-height: 1.05; font-weight: 700; letter-spacing: -.02em; color: #313131; }
        .apps-intro { margin: 12px 0 0; font-size: clamp(16px,1.2vw,20px); color: #4a4a4a; line-height: 1.5; max-width: 760px; }
        .apps-busca { position: relative; width: min(460px, 100%); }
        .apps-busca svg { position: absolute; left: 20px; top: 50%; transform: translateY(-50%); width: 20px; height: 20px; fill: none; stroke: #767171; stroke-width: 2; stroke-linecap: round; pointer-events: none; }
        .apps-buscar { width: 100%; height: 56px; padding: 0 64px 0 52px; font-size: 16px; font-family: inherit; color: #282323; background: #fff;
          border: 1.5px solid #dcdcdc; border-radius: 60px; transition: border-color .2s ease, box-shadow .2s ease; }
        .apps-buscar:focus { outline: none; border-color: #D70D17; box-shadow: 0 0 0 4px rgba(215,13,23,.12); }
        .apps-tecla { position: absolute; right: 18px; top: 50%; transform: translateY(-50%); font-size: 12px; font-weight: 700; color: #767171; border: 1px solid #d0d0d0; border-bottom-width: 2px; border-radius: 6px; padding: 2px 8px; background: #fafafa; pointer-events: none; }

        .apps-chips { display: flex; gap: 10px; margin-top: 30px; padding-bottom: 4px; overflow-x: auto; scrollbar-width: none; flex-wrap: wrap; }
        .apps-chips::-webkit-scrollbar { display: none; }
        .apps-chip { flex: 0 0 auto; display: inline-flex; align-items: center; gap: 8px; height: 44px; padding: 0 18px; font: inherit; font-size: 15px; font-weight: 700; color: #282323;
          background: #fff; border: 1.5px solid #dcdcdc; border-radius: 60px; cursor: pointer; transition: background .2s ease, color .2s ease, border-color .2s ease; }
        .apps-chip:hover { border-color: #282323; }
        .apps-chip:focus-visible { outline: 3px solid #D70D17; outline-offset: 2px; }
        .apps-chip.activo { background: #DA1F26; border-color: #DA1F26; color: #fff; }
        .apps-chip .n { font-size: 12px; font-weight: 700; color: #767171; background: #f0f0f0; border-radius: 10px; padding: 2px 8px; }
        .apps-chip.activo .n { color: #DA1F26; background: #fff; }
        .apps-chip .est { width: 16px; height: 16px; fill: #f2b01e; stroke: #d99a0b; stroke-width: 1.6; }
        .apps-chip.activo .est { fill: #fff; stroke: #fff; }

        .apps-grupo { margin-top: clamp(28px,3vw,48px); }
        .apps-grupo h3 { margin: 0 0 16px; font-size: clamp(22px,1.8vw,28px); color: #282323; display: flex; align-items: center; gap: 12px; }
        .apps-grupo h3::before { content: ''; width: 6px; height: 28px; background: #D70D17; border-radius: 3px; }
        .apps-grupo.fav h3::before { background: #f2b01e; }
        .apps-n { font-size: 13px; font-weight: 700; color: #767171; background: #f0f0f0; border-radius: 12px; padding: 3px 11px; }
        .apps-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(min(100%, 330px), 1fr)); gap: 18px; }

        .app-wrap { position: relative; }
        .app-card { display: flex; align-items: center; gap: 18px; height: 100%; min-height: 108px; background: #fff; border: 1.5px solid #ececec; border-radius: 20px; padding: 18px 56px 18px 18px;
          text-decoration: none; color: inherit; box-shadow: 0 1px 2px rgba(0,0,0,.04); transition: box-shadow .2s ease, transform .2s ease, border-color .2s ease; }
        .app-card:hover { box-shadow: 0 14px 30px rgba(0,0,0,.10); transform: translateY(-3px); border-color: #D70D17; }
        .app-card:focus-visible { outline: 3px solid #D70D17; outline-offset: 2px; }
        .app-logo { flex: 0 0 auto; width: 68px; height: 68px; border-radius: 16px; background: #f6f6f7; border: 1px solid #efefef; display: flex; align-items: center; justify-content: center; overflow: hidden; }
        .app-logo img { width: 46px; height: 46px; object-fit: contain; }
        .app-logo span { font-size: 26px; font-weight: 700; color: #fff; background: #D70D17; width: 100%; height: 100%; display: flex; align-items: center; justify-content: center; }
        .app-texto { flex: 1; min-width: 0; }
        .app-nombre { font-size: 18px; font-weight: 700; color: #282323; overflow-wrap: anywhere; line-height: 1.25; }
        .app-desc { font-size: 13.5px; color: #4a4a4a; line-height: 1.4; margin-top: 4px; display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical; overflow: hidden; }
        .app-host { font-size: 12px; color: #8a8585; margin-top: 5px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
        .app-flecha { position: absolute; right: 18px; bottom: 16px; color: #D70D17; font-size: 20px; line-height: 1; transition: transform .2s ease; pointer-events: none; }
        .app-card:hover .app-flecha { transform: translate(3px, -3px); }
        .app-fav { position: absolute; top: 10px; right: 10px; width: 36px; height: 36px; display: flex; align-items: center; justify-content: center; padding: 0; border: 0; border-radius: 50%; background: transparent; cursor: pointer; transition: background .15s ease, transform .15s ease; }
        .app-fav svg { fill: none; stroke: #b4b0b0; stroke-width: 1.8; transition: fill .15s ease, stroke .15s ease; }
        .app-fav:hover { background: #f4f4f4; transform: scale(1.08); }
        .app-fav:hover svg { stroke: #d99a0b; }
        .app-fav:focus-visible { outline: 3px solid #D70D17; outline-offset: 1px; }
        .app-fav.on svg { fill: #f2b01e; stroke: #d99a0b; }
        .apps-estado { text-align: center; color: #767171; font-size: 16px; padding: 48px 0; }
        @media (max-width: 700px) {
          .apps-busca { width: 100%; }
          .apps-tecla { display: none; }
          .apps-chips { flex-wrap: nowrap; margin-right: calc(-1 * clamp(16px,3vw,56px)); padding-right: 16px; }
          .app-card { min-height: 96px; gap: 14px; }
          .app-logo { width: 58px; height: 58px; }
          .app-logo img { width: 40px; height: 40px; }
        }
      </style>
      <div class="apps" id="${esc((this.properties.ancla || 'aplicaciones').replace(/[^a-z0-9_-]/gi, '') || 'aplicaciones')}">
        <div class="apps-cont">
          <div class="apps-cab">
            <div>
              <h2>${esc(titulo)}</h2>
              ${intro ? `<p class="apps-intro">${esc(intro)}</p>` : ''}
            </div>
            <div class="apps-busca">
              <svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="11" cy="11" r="7"/><path d="M20 20l-3.5-3.5"/></svg>
              <input class="apps-buscar" id="apps-buscar" type="search" placeholder="Buscar una aplicación..." aria-label="Buscar una aplicación" />
              <span class="apps-tecla" aria-hidden="true">/</span>
            </div>
          </div>
          <div class="apps-chips" id="apps-chips" role="toolbar" aria-label="Filtrar por grupo"></div>
          <div id="apps-contenido"><p class="apps-estado">Cargando aplicaciones...</p></div>
        </div>
      </div>
    `;

    const q = this.domElement.querySelector('#apps-buscar') as HTMLInputElement | null;
    if (q) { q.addEventListener('input', () => { this._consulta = q.value; this._pintar(); }); }

    // Un solo manejador para chips y estrellas
    if (!this._clicOk) { this._clicOk = true; this.domElement.addEventListener('click', (e: Event) => {
      const t = e.target as HTMLElement | null;
      if (!t || !t.closest) { return; }
      const fav = t.closest('[data-fav]') as HTMLElement | null;
      if (fav) { e.preventDefault(); e.stopPropagation(); this._alternarFav(Number(fav.getAttribute('data-fav'))); return; }
      const chip = t.closest('[data-grupo]') as HTMLElement | null;
      if (chip) { this._grupoSel = chip.getAttribute('data-grupo') || ''; this._pintar(); }
    }); }

    // Atajo: "/" lleva el cursor al buscador (si no se está escribiendo en otro campo)
    if (!this._teclas) {
      this._teclas = (e: KeyboardEvent): void => {
        if (e.key !== '/' || e.ctrlKey || e.metaKey || e.altKey) { return; }
        const a = document.activeElement as HTMLElement | null;
        const tag = a ? a.tagName : '';
        if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || (a && a.isContentEditable)) { return; }
        const campo = this.domElement.querySelector('#apps-buscar') as HTMLInputElement | null;
        // en páginas de una sola hoja, solo cuando la sección de Aplicaciones está a la vista
        const r = campo ? campo.getBoundingClientRect() : undefined;
        if (!r || r.bottom < 0 || r.top > window.innerHeight) { return; }
        if (campo) { e.preventDefault(); campo.focus(); }
      };
      document.addEventListener('keydown', this._teclas);
    }

    if (!this._ancho) { this._ancho = anchoCompleto(this.domElement, '.apps', () => this.displayMode); }
    this._ancho.actualizar();

    this._cargar();
  }

  protected onDispose(): void {
    if (this._teclas) { document.removeEventListener('keydown', this._teclas); this._teclas = undefined; }
    if (this._ancho) { this._ancho.liberar(); this._ancho = undefined; }
  }

  private _get<T>(endpoint: string): Promise<T> {
    return this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1)
      .then((r: SPHttpClientResponse) => {
        if (!r.ok) { throw new Error(`${r.status} ${r.statusText}`); }
        return r.json();
      });
  }

  private _fetchApps(conCampos: boolean): Promise<IAplicacion[]> {
    const lista = this.properties.nombreLista || 'AplicacionesSTEN';
    const campos = ['Id', 'Title', 'Enlace'];
    if (conCampos) { campos.push('Grupo', 'Descripcion', 'Orden', 'Logo'); }
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${lista}')/items?$select=${campos.join(',')}&$top=500`;
    return this._get<{ value: IAplicacion[] }>(endpoint).then(d => d.value);
  }

  private _fetchGrupos(): Promise<string[]> {
    const lista = this.properties.nombreLista || 'AplicacionesSTEN';
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${lista}')/fields/getbyinternalnameortitle('Grupo')?$select=Choices`;
    return this._get<{ Choices?: string[] }>(endpoint).then(d => d.Choices || []).catch(() => []);
  }

  private _cargar(): void {
    Promise.all([
      this._fetchApps(true).catch(() => this._fetchApps(false)),
      this._fetchGrupos()
    ]).then(([apps, grupos]) => {
      this._apps = apps;
      const extra: string[] = [];
      apps.forEach(a => {
        const g = a.Grupo || SIN_GRUPO;
        if (grupos.indexOf(g) === -1 && extra.indexOf(g) === -1) { extra.push(g); }
      });
      this._grupos = grupos.concat(extra);
      this._pintar();
    }).catch((error) => {
      const c = this.domElement.querySelector('#apps-contenido');
      if (c) { c.innerHTML = '<p class="apps-estado">No se pudieron cargar las aplicaciones.</p>'; }
      console.error('Error cargando aplicaciones:', error);
    });
  }

  private _tarjeta(a: IAplicacion): string {
    const url = this._urlDe(a.Enlace);
    const logo = this._logoDe(a);
    const inicial = (a.Title || '?').trim().charAt(0).toUpperCase();
    const host = url && url.charAt(0) !== '/' ? this._hostDe(url) : '';
    const fav = this._esFav(a.Id);
    const cuerpo = `
      <span class="app-logo">${logo ? `<img src="${esc(logo)}" alt="" />` : `<span>${esc(inicial)}</span>`}</span>
      <span class="app-texto">
        <div class="app-nombre">${esc(a.Title)}</div>
        ${a.Descripcion ? `<div class="app-desc">${esc(a.Descripcion)}</div>` : ''}
        ${host ? `<div class="app-host">${esc(host)}</div>` : ''}
      </span>
      ${url ? '<span class="app-flecha" aria-hidden="true">↗</span>' : ''}`;
    const tarjeta = url
      ? `<a class="app-card" href="${esc(url)}" target="_blank" rel="noopener noreferrer">${cuerpo}</a>`
      : `<div class="app-card" style="opacity:.6">${cuerpo}</div>`;
    return `<div class="app-wrap">${tarjeta}<button type="button" class="app-fav${fav ? ' on' : ''}" data-fav="${a.Id}" aria-pressed="${fav}" aria-label="${fav ? 'Quitar de favoritas' : 'Marcar como favorita'}: ${esc(a.Title)}" title="${fav ? 'Quitar de favoritas' : 'Marcar como favorita'}">${ESTRELLA}</button></div>`;
  }

  private _orden(a: IAplicacion, b: IAplicacion): number {
    const oa = typeof a.Orden === 'number' ? a.Orden : 9999;
    const ob = typeof b.Orden === 'number' ? b.Orden : 9999;
    return oa !== ob ? oa - ob : String(a.Title).localeCompare(String(b.Title), 'es');
  }

  private _pintarChips(filtradas: IAplicacion[]): void {
    const caja = this.domElement.querySelector('#apps-chips') as HTMLElement | null;
    if (!caja) { return; }
    if (this._grupos.length < 2 && !this._favoritas.length) { caja.innerHTML = ''; return; }
    const cuenta = (g: string): number => filtradas.filter(a => (a.Grupo || SIN_GRUPO) === g).length;
    const chip = (valor: string, texto: string, n: number, estrella: boolean): string =>
      `<button type="button" class="apps-chip${this._grupoSel === valor ? ' activo' : ''}" data-grupo="${esc(valor)}" aria-pressed="${this._grupoSel === valor}">${estrella ? `<svg class="est" viewBox="0 0 24 24" aria-hidden="true"><path d="M12 2.6l2.9 6 6.6.9-4.8 4.6 1.2 6.5L12 17.4 6.1 20.6l1.2-6.5L2.5 9.5l6.6-.9z" stroke-linejoin="round"/></svg>` : ''}${esc(texto)}<span class="n">${n}</span></button>`;
    const favN = filtradas.filter(a => this._esFav(a.Id)).length;
    const partes: string[] = [chip('', 'Todas', filtradas.length, false)];
    if (this._favoritas.length) { partes.push(chip(FAVORITAS, 'Mis favoritas', favN, true)); }
    this._grupos.forEach(g => { const n = cuenta(g); if (n > 0 || this._grupoSel === g) { partes.push(chip(g, g, n, false)); } });
    caja.innerHTML = partes.join('');
  }

  private _pintar(): void {
    const caja = this.domElement.querySelector('#apps-contenido') as HTMLDivElement | null;
    if (!caja) { return; }
    const q = this._norm(this._consulta);
    const filtradas = this._apps.filter(a => !q || this._norm([a.Title, a.Descripcion, a.Grupo].join(' ')).indexOf(q) !== -1);
    this._pintarChips(filtradas);

    if (!filtradas.length) {
      caja.innerHTML = `<p class="apps-estado">${this._apps.length ? 'Ninguna aplicación coincide con tu búsqueda.' : 'Todavía no hay aplicaciones cargadas.'}</p>`;
      if (this._ancho) { this._ancho.actualizar(); }
      return;
    }

    const bloques: string[] = [];
    const sel = this._grupoSel;
    const favs = filtradas.filter(a => this._esFav(a.Id)).sort((a, b) => this._orden(a, b));
    if (this._favoritas.length && (sel === '' || sel === FAVORITAS) && favs.length) {
      bloques.push(`<section class="apps-grupo fav"><h3>Mis favoritas <span class="apps-n">${favs.length}</span></h3>
        <div class="apps-grid">${favs.map(a => this._tarjeta(a)).join('')}</div></section>`);
    }
    if (sel !== FAVORITAS) {
      this._grupos.forEach(g => {
        if (sel && sel !== g) { return; }
        const lista = filtradas.filter(a => (a.Grupo || SIN_GRUPO) === g).sort((a, b) => this._orden(a, b));
        if (!lista.length) { return; }
        bloques.push(`<section class="apps-grupo">
          <h3>${esc(g)} <span class="apps-n">${lista.length}</span></h3>
          <div class="apps-grid">${lista.map(a => this._tarjeta(a)).join('')}</div>
        </section>`);
      });
    }
    caja.innerHTML = bloques.join('') || '<p class="apps-estado">No hay aplicaciones en este grupo.</p>';
    if (this._ancho) { this._ancho.actualizar(); }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Configuración de Aplicaciones' },
          groups: [
            {
              groupName: 'General',
              groupFields: [
                PropertyPaneTextField('titulo', { label: 'Título' }),
                PropertyPaneTextField('textoIntro', { label: 'Texto de introducción (opcional)', multiline: true }),
                PropertyPaneTextField('nombreLista', { label: 'Nombre de la lista de SharePoint' })
              ]
            }
          ]
        }
      ]
    };
  }
}
