import { override } from '@microsoft/decorators';
import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName
} from '@microsoft/sp-application-base';
import { SPHttpClient } from '@microsoft/sp-http';

export interface IStenFooterApplicationCustomizerProperties {}

interface IZonaPais {
  pais: string;
  timeZone: string;
}

// Una red social ya lista para pintar.
interface IRed {
  nombre: string;
  url: string;
  tipo: string;      // linkedin | instagram | tiktok | facebook | youtube | x | otra
  logo: string;      // imagen propia (opcional)
}

// Fila de la lista RedesSociales (Title, Enlace, Icono, Logo, Orden).
interface IFilaRed {
  Title?: string;
  Enlace?: { Url?: string } | string | null;
  Icono?: string;
  Logo?: { Url?: string } | string | null;
}

// 👉 La lista de redes vive en el sitio principal del Intranet; así el pie la lee igual desde cualquier sitio (áreas incluidas).
const SITIO_REDES = '/sites/Intranet';
const LISTA_REDES = 'RedesSociales';
const CLAVE_CACHE = 'sten-redes-sociales';

// Íconos (viewBox 24×24, color = el del texto del botón).
const ICONOS: { [tipo: string]: string } = {
  linkedin: '<path d="M20.447 20.452h-3.554v-5.569c0-1.328-.027-3.037-1.852-3.037-1.853 0-2.136 1.445-2.136 2.939v5.667H9.351V9h3.414v1.561h.046c.477-.9 1.637-1.85 3.37-1.85 3.601 0 4.267 2.37 4.267 5.455v6.286zM5.337 7.433a2.062 2.062 0 1 1 0-4.125 2.062 2.062 0 0 1 0 4.125zm1.782 13.019H3.555V9h3.564v11.452zM22.225 0H1.771C.792 0 0 .774 0 1.729v20.542C0 23.227.792 24 1.771 24h20.451C23.2 24 24 23.227 24 22.271V1.729C24 .774 23.2 0 22.222 0h.003z"/>',
  facebook: '<path d="M24 12.073c0-6.627-5.373-12-12-12s-12 5.373-12 12c0 5.99 4.388 10.954 10.125 11.854v-8.385H7.078v-3.47h3.047V9.43c0-3.007 1.792-4.669 4.533-4.669 1.312 0 2.686.235 2.686.235v2.953H15.83c-1.491 0-1.956.925-1.956 1.874v2.25h3.328l-.532 3.47h-2.796v8.385C19.612 23.027 24 18.062 24 12.073z"/>',
  tiktok: '<path d="M12.525.02c1.31-.02 2.61-.01 3.91-.02.08 1.53.63 3.09 1.75 4.17 1.12 1.11 2.7 1.62 4.24 1.79v4.03c-1.44-.05-2.89-.35-4.2-.97-.57-.26-1.1-.59-1.62-.93-.01 2.92.01 5.84-.02 8.75-.08 1.4-.54 2.79-1.35 3.94-1.31 1.92-3.58 3.17-5.91 3.21-1.43.08-2.86-.31-4.08-1.03-2.02-1.19-3.44-3.37-3.65-5.71-.02-.5-.03-1-.01-1.49.18-1.9 1.12-3.72 2.58-4.96 1.66-1.44 3.98-2.13 6.15-1.72.02 1.48-.04 2.96-.04 4.44-.99-.32-2.15-.23-3.02.37-.63.41-1.11 1.04-1.36 1.75-.21.51-.15 1.07-.14 1.61.24 1.64 1.82 3.02 3.5 2.87 1.12-.01 2.19-.66 2.77-1.61.19-.33.4-.67.41-1.06.1-1.79.06-3.57.07-5.36.01-4.03-.01-8.05.02-12.07z"/>',
  x: '<path d="M18.901 1.153h3.68l-8.04 9.19L24 22.846h-7.406l-5.8-7.584-6.638 7.584H.474l8.6-9.83L0 1.154h7.594l5.243 6.932ZM17.61 20.644h2.039L6.486 3.24H4.298Z"/>',
  instagram: '<rect x="2.5" y="2.5" width="19" height="19" rx="5.5" fill="none" stroke="currentColor" stroke-width="2.2"/><circle cx="12" cy="12" r="4.4" fill="none" stroke="currentColor" stroke-width="2.2"/><circle cx="17.4" cy="6.6" r="1.35"/>',
  youtube: '<path d="M21.6 7.2a2.6 2.6 0 0 0-1.8-1.84C18.2 4.9 12 4.9 12 4.9s-6.2 0-7.8.46A2.6 2.6 0 0 0 2.4 7.2C1.95 8.8 1.95 12 1.95 12s0 3.2.45 4.8a2.6 2.6 0 0 0 1.8 1.84c1.6.46 7.8.46 7.8.46s6.2 0 7.8-.46a2.6 2.6 0 0 0 1.8-1.84c.45-1.6.45-4.8.45-4.8s0-3.2-.45-4.8zM10 15.2V8.8l5.4 3.2L10 15.2z"/>'
};

export default class StenFooterApplicationCustomizer
  extends BaseApplicationCustomizer<IStenFooterApplicationCustomizerProperties> {

  private bottomPlaceholder: PlaceholderContent | undefined;
  private _intervalId: number | undefined;

  private zonas: IZonaPais[] = [
    { pais: 'España',          timeZone: 'Europe/Madrid' },
    { pais: 'Portugal',        timeZone: 'Europe/Lisbon' },
    { pais: 'México',          timeZone: 'America/Mexico_City' },
    { pais: 'Guatemala',       timeZone: 'America/Guatemala' },
    { pais: 'Rep. Dominicana', timeZone: 'America/Santo_Domingo' },
    { pais: 'Colombia',        timeZone: 'America/Bogota' },
    { pais: 'Ecuador',         timeZone: 'America/Guayaquil' },
    { pais: 'Brasil',          timeZone: 'America/Sao_Paulo' },
    { pais: 'Estados Unidos',  timeZone: 'America/New_York' },
  ];

  @override
  public onInit(): Promise<void> {
    this._reservarEspacio();
    this.context.placeholderProvider.changedEvent.add(this, this._renderPlaceHolder);
    this._renderPlaceHolder();
    window.addEventListener('resize', this._alCambiarTamano);
    return Promise.resolve();
  }

  private _reservarEspacio(): void {
    const styleId = 'sten-footer-espacio';
    if (document.getElementById(styleId)) { return; }
    const style = document.createElement('style');
    style.id = styleId;
    style.innerHTML = `body { padding-bottom: 60px !important; }`;
    document.head.appendChild(style);
  }

  private _esc(valor: unknown): string {
    return String(valor === undefined || valor === null ? '' : valor)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  private _renderPlaceHolder(): void {
    if (!this.bottomPlaceholder) {
      this.bottomPlaceholder = this.context.placeholderProvider.tryCreateContent(
        PlaceholderName.Bottom,
        { onDispose: () => this._limpiarIntervalo() }
      );
    }

    if (!this.bottomPlaceholder || !this.bottomPlaceholder.domElement) { return; }

    const itemsHtml = this._mitadRelojes();

    this.bottomPlaceholder.domElement.innerHTML = `
      <style>
        .stenFooter {
          position: fixed; left: 0; right: 0; bottom: 0; z-index: 1000;
          background: #282323; color: #ffffff; font-family: 'Arimo', Arial, sans-serif;
          height: 60px; display: flex; align-items: stretch;
          box-shadow: 0 -4px 14px rgba(0,0,0,0.22); border-top: 2px solid #D70D17;
        }
        .stenFooter-relojes { flex: 1 1 auto; min-width: 0; display: flex; align-items: center; overflow: hidden; white-space: nowrap; }
        .stenFooter-pista { display: inline-flex; align-items: center; flex: 0 0 auto; }
        /* Si no caben todos los países, los relojes se desplazan solos (y se detienen al pasar el mouse). */
        .stenFooter-pista.corre { animation: stenFooterCorre var(--sten-dur, 40s) linear infinite; }
        .stenFooter-relojes:hover .stenFooter-pista.corre { animation-play-state: paused; }
        @keyframes stenFooterCorre { from { transform: translateX(0); } to { transform: translateX(-50%); } }
        .stenFooter-item { display: inline-flex; align-items: center; gap: 7px; padding: 0 14px; font-size: 15px; }
        .stenFooter-marca { color: #D70D17; font-weight: 700; letter-spacing: .02em; }
        .stenFooter-pais { color: #ffffff; font-weight: 600; }
        .stenFooter-hora { color: #d9d9d9; font-variant-numeric: tabular-nums; font-weight: 600; }
        .stenFooter-sep { color: rgba(255,255,255,0.3); }

        .stenFooter-redes {
          flex: 0 0 auto; display: flex; align-items: center; gap: 10px; padding: 0 22px 0 20px;
          border-left: 1px solid rgba(255,255,255,.16); background: rgba(255,255,255,.03);
        }
        .stenFooter-redes[hidden] { display: none; }
        .stenFooter-sigue { font-size: 14px; font-weight: 600; color: #d9d9d9; margin-right: 4px; white-space: nowrap; }
        .stenFooter-red {
          width: 38px; height: 38px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center;
          background: rgba(255,255,255,.12); color: #ffffff; text-decoration: none; font-size: 16px; font-weight: 700;
          transition: background .2s ease, transform .2s ease, box-shadow .2s ease;
        }
        .stenFooter-red:hover { background: #D70D17; color: #ffffff; transform: translateY(-3px); box-shadow: 0 6px 14px rgba(215,13,23,.45); }
        .stenFooter-red:focus-visible { outline: 3px solid #ffffff; outline-offset: 2px; }
        .stenFooter-red svg { width: 20px; height: 20px; fill: currentColor; display: block; }
        .stenFooter-red img { width: 22px; height: 22px; object-fit: contain; display: block; }
        @media (max-width: 760px) {
          .stenFooter-sigue { display: none; }
          .stenFooter-redes { padding: 0 12px; gap: 8px; }
          .stenFooter-red { width: 34px; height: 34px; }
          .stenFooter-item { font-size: 14px; padding: 0 10px; }
        }
        @media (prefers-reduced-motion: reduce) { .stenFooter-red { transition: none; } .stenFooter-red:hover { transform: none; } .stenFooter-pista.corre { animation: none; } .stenFooter-relojes { overflow-x: auto; } }
      </style>
      <div class="stenFooter">
        <div class="stenFooter-relojes" id="stenFooter-relojes"><div class="stenFooter-pista" id="stenFooter-pista">${itemsHtml}</div></div>
        <div class="stenFooter-redes" id="stenFooter-redes" hidden></div>
      </div>
    `;

    this._actualizarHoras();
    if (this._intervalId) {
      window.clearInterval(this._intervalId);
    }
    this._intervalId = window.setInterval(() => this._actualizarHoras(), 30000);

    this._cargarRedes();
    this._ajustarRelojes();
    window.setTimeout(() => this._ajustarRelojes(), 600);
  }

  // ------------------------------------------------------------------ relojes

  // Una "mitad" = todos los países seguidos de un separador; si hace falta desplazarlos se repite dos veces.
  private _mitadRelojes(): string {
    return this.zonas
      .map((z, i) => `
        <span class="stenFooter-item">
          <span class="stenFooter-marca">STEN</span> <span class="stenFooter-pais">${z.pais}</span>
          <span class="stenFooter-hora" data-hora="${i}">--:--</span>
        </span>`)
      .join('<span class="stenFooter-sep">·</span>') + '<span class="stenFooter-sep">·</span>';
  }

  private _ajustarRelojes(): void {
    if (!this.bottomPlaceholder || !this.bottomPlaceholder.domElement) { return; }
    const cont = this.bottomPlaceholder.domElement.querySelector('#stenFooter-relojes') as HTMLElement | null;
    const pista = this.bottomPlaceholder.domElement.querySelector('#stenFooter-pista') as HTMLElement | null;
    if (!cont || !pista) { return; }
    const mitad = this._mitadRelojes();
    pista.classList.remove('corre');
    pista.innerHTML = mitad;
    if (pista.scrollWidth > cont.clientWidth + 2) {
      pista.innerHTML = mitad + mitad;
      pista.style.setProperty('--sten-dur', Math.max(25, Math.round((pista.scrollWidth / 2) / 55)) + 's');
      pista.classList.add('corre');
    }
    this._actualizarHoras();
  }

  private _alCambiarTamano = (): void => { this._ajustarRelojes(); };

  // ------------------------------------------------------------------ redes sociales

  private _valorUrl(v: unknown): string {
    if (!v) { return ''; }
    if (typeof v === 'object') { return ((v as { Url?: string }).Url || '').trim(); }
    return String(v).trim();
  }

  private _enlaceSeguro(v: unknown): string {
    let u = this._valorUrl(v);
    if (!u) { return ''; }
    if (!/^[a-z][a-z0-9+.-]*:/i.test(u) && u.charAt(0) !== '/') { u = 'https://' + u; }   // "linkedin.com/company/sten" -> https://…
    return /^https?:\/\//i.test(u) ? u : '';
  }

  // Un vínculo para compartir de SharePoint (…/:i:/s/…) abre una página, no la imagen; con download=1 devuelve el archivo.
  private _logoSeguro(v: unknown): string {
    let u = this._valorUrl(v);
    if (!u || !(/^https?:\/\//i.test(u) || (u.charAt(0) === '/' && u.charAt(1) !== '/'))) { return ''; }
    if (/^https?:\/\/[^/]+\/:[a-z]:\//i.test(u) && !/[?&]download=1/i.test(u)) { u += (u.indexOf('?') >= 0 ? '&' : '?') + 'download=1'; }
    return u;
  }

  private _tipoDe(fila: IFilaRed, url: string): string {
    const elegido = (fila.Icono || '').toLowerCase().trim();
    if (ICONOS[elegido]) { return elegido; }
    if (elegido === 'otra') { return 'otra'; }
    const t = ((fila.Title || '') + ' ' + url).toLowerCase();           // "Automático": se deduce del nombre o del enlace
    if (t.indexOf('linkedin') !== -1) { return 'linkedin'; }
    if (t.indexOf('instagram') !== -1) { return 'instagram'; }
    if (t.indexOf('tiktok') !== -1) { return 'tiktok'; }
    if (t.indexOf('facebook') !== -1 || t.indexOf('fb.com') !== -1) { return 'facebook'; }
    if (t.indexOf('youtube') !== -1 || t.indexOf('youtu.be') !== -1) { return 'youtube'; }
    if (/(^|[\s/.])(twitter|x)\.com/.test(t) || /\bx\b/.test((fila.Title || '').toLowerCase())) { return 'x'; }
    return 'otra';
  }

  private _leerCacheRedes(): IRed[] {
    try {
      const txt = window.localStorage.getItem(CLAVE_CACHE);
      const dato = txt ? JSON.parse(txt) : null;
      return Array.isArray(dato) ? dato.filter((r: IRed) => r && typeof r.url === 'string' && /^https?:\/\//i.test(r.url)) : [];
    } catch (e) { return []; }
  }

  private _guardarCacheRedes(redes: IRed[]): void {
    try { window.localStorage.setItem(CLAVE_CACHE, JSON.stringify(redes)); } catch (e) { /* sin caché */ }
  }

  private _pintarRedes(redes: IRed[]): void {
    if (!this.bottomPlaceholder || !this.bottomPlaceholder.domElement) { return; }
    const cont = this.bottomPlaceholder.domElement.querySelector('#stenFooter-redes') as HTMLElement | null;
    if (!cont) { return; }
    if (!redes.length) { cont.setAttribute('hidden', ''); cont.innerHTML = ''; return; }
    cont.innerHTML = `<span class="stenFooter-sigue">Síguenos</span>` + redes.map(r => {
      const contenido = r.logo
        ? `<img src="${this._esc(r.logo)}" alt="" />`
        : (ICONOS[r.tipo]
          ? `<svg viewBox="0 0 24 24" aria-hidden="true">${ICONOS[r.tipo]}</svg>`
          : this._esc((r.nombre || '?').trim().charAt(0).toUpperCase()));
      return `<a class="stenFooter-red" href="${this._esc(r.url)}" target="_blank" rel="noopener noreferrer" title="${this._esc(r.nombre)}" aria-label="${this._esc(r.nombre)}">${contenido}</a>`;
    }).join('');
    cont.removeAttribute('hidden');
  }

  // Se pinta al instante lo de la última visita (caché) y luego se actualiza con la lista de SharePoint.
  private _cargarRedes(): void {
    this._pintarRedes(this._leerCacheRedes());

    const url = `${window.location.origin}${SITIO_REDES}/_api/web/lists/getbytitle('${LISTA_REDES}')/items`
      + `?$select=Title,Enlace,Icono,Logo&$orderby=Orden asc,Title asc&$top=12`;
    this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then(r => { if (!r.ok) { throw new Error('HTTP ' + r.status); } return r.json(); })
      .then((datos: { value?: IFilaRed[] }) => {
        const redes: IRed[] = [];
        (datos.value || []).forEach(f => {
          const enlace = this._enlaceSeguro(f.Enlace);
          if (!enlace) { return; }                                   // sin enlace no hay botón (así se dejan "apagadas")
          redes.push({ nombre: f.Title || enlace, url: enlace, tipo: this._tipoDe(f, enlace), logo: this._logoSeguro(f.Logo) });
        });
        if (JSON.stringify(redes) !== JSON.stringify(this._leerCacheRedes())) { this._guardarCacheRedes(redes); this._pintarRedes(redes); }
      })
      .catch(() => { /* sin lista o sin permiso: se queda lo que había en caché (o nada) */ });
  }

  private _actualizarHoras(): void {
    if (!this.bottomPlaceholder || !this.bottomPlaceholder.domElement) { return; }
    const ahora = new Date();

    this.zonas.forEach((z, i) => {
      const texto = new Intl.DateTimeFormat('es-ES', {
        timeZone: z.timeZone,
        hour: '2-digit',
        minute: '2-digit',
        hour12: false
      }).format(ahora);
      const els = this.bottomPlaceholder!.domElement!.querySelectorAll(`[data-hora="${i}"]`);
      for (let k = 0; k < els.length; k++) { els[k].textContent = texto; }
    });
  }

  private _limpiarIntervalo(): void {
    if (this._intervalId) {
      window.clearInterval(this._intervalId);
      this._intervalId = undefined;
    }
  }

  protected onDispose(): void {
    window.removeEventListener('resize', this._alCambiarTamano);
    this._limpiarIntervalo();
  }
}
