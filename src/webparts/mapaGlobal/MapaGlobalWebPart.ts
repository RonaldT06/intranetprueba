import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { geoPath, geoProjection } from 'd3-geo';
import { feature } from 'topojson-client';
import worldData from 'world-atlas/countries-110m.json';

export interface IMapaGlobalWebPartProps {
  titulo: string;
  cifra1: string;
  texto1: string;
  cifra2: string;
  texto2: string;
  cifra3: string;
  texto3: string;
}

interface IOficina {
  pais: string;
  ciudad: string;
  lat: number;
  lng: number;
  sede?: boolean;      // punto grande (país con más presencia)
  izquierda?: boolean; // la etiqueta prefiere ir a la izquierda del punto
}

export default class MapaGlobalWebPart extends BaseClientSideWebPart<IMapaGlobalWebPartProps> {

  // 👉 Para agregar o mover una oficina: editar esta lista (latitud/longitud) y volver a compilar.
  private oficinas: IOficina[] = [
    { pais: 'España',          ciudad: 'Barcelona',           lat: 41.3851,  lng: 2.1734,   sede: true },
    { pais: 'Portugal',        ciudad: 'Lisboa',              lat: 38.7223,  lng: -9.1393,  izquierda: true },
    { pais: 'México',          ciudad: 'Ciudad de México',    lat: 19.4326,  lng: -99.1332, sede: true },
    { pais: 'Guatemala',       ciudad: 'Ciudad de Guatemala', lat: 14.6349,  lng: -90.5069, izquierda: true },
    { pais: 'República Dominicana', ciudad: 'Santo Domingo',  lat: 18.4861,  lng: -69.9312 },
    { pais: 'Colombia',        ciudad: 'Bogotá',              lat: 4.7110,   lng: -74.0721, sede: true },
    { pais: 'Ecuador',         ciudad: 'Quito',               lat: -0.1807,  lng: -78.4678, izquierda: true },
    { pais: 'Brasil',          ciudad: 'São Paulo',           lat: -23.5505, lng: -46.6333 },
    { pais: 'EEUU',            ciudad: 'Estados Unidos',      lat: 40.7128,  lng: -74.0060 },
  ];

  private _paisesGeo: any;
  private _observador: ResizeObserver | undefined;
  private _pendiente = 0;

  private _esc(s: string): string {
    return String(s === undefined || s === null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  public render(): void {
    const p = this.properties;
    const titulo = p.titulo === undefined ? 'Presencia global de STEN' : p.titulo;
    const stats = [
      { n: p.cifra1 || String(this.oficinas.length), t: p.texto1 || 'Países' },
      { n: p.cifra2 || '30', t: p.texto2 || 'Delegaciones' },
      { n: p.cifra3 || '25', t: p.texto3 || 'Centros logísticos' }
    ];
    const statsHtml = stats.map(s =>
      `<div class="mg-st"><div class="mg-n">${this._esc(s.n)}</div><div class="mg-l">${this._esc(s.t)}</div></div>`
    ).join('');
    const leyenda = this.oficinas.map(o => `<span><i></i>${this._esc(o.pais)}</span>`).join('');

    this.domElement.innerHTML = `
      <style>
        .mg { position: relative; background: #fff; overflow: hidden; box-sizing: border-box; font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; color: #313131; }
        .mg-t { margin: 0; font-size: 34px; line-height: 1.1; font-weight: 700; letter-spacing: -.01em; color: #313131; }
        .mg-stats { display: block; }
        .mg-st { text-align: center; }
        .mg-n { font-weight: 700; line-height: 1; color: #D70D17; letter-spacing: -.02em; }
        .mg-l { color: #313131; }
        .mg-escena { position: relative; width: 100%; overflow: hidden; }
        .mg-escena svg { position: absolute; left: 0; top: 0; display: block; }
        .mg-vel { position: absolute; inset: 0; pointer-events: none;
          background:
            linear-gradient(90deg, rgba(255,255,255,0) 58%, #fff 97%),
            linear-gradient(180deg, rgba(255,255,255,0) 84%, #fff 100%); }
        .mg-pt { position: absolute; width: 0; height: 0; z-index: 2; }
        .mg-nucleo { position: absolute; width: 11px; height: 11px; margin: -5.5px 0 0 -5.5px; border-radius: 50%; background: #D70D17; }
        .mg-halo { position: absolute; width: 28px; height: 28px; margin: -14px 0 0 -14px; border-radius: 50%; background: rgba(215,13,23,.16); animation: mgPulso 3s ease-in-out infinite; }
        .mg-sede .mg-nucleo { width: 18px; height: 18px; margin: -9px 0 0 -9px; }
        .mg-sede .mg-halo { width: 42px; height: 42px; margin: -21px 0 0 -21px; }
        @keyframes mgPulso { 0%, 100% { transform: scale(.85); opacity: .9; } 50% { transform: scale(1.2); opacity: .45; } }
        .mg-lab { position: absolute; z-index: 3; white-space: nowrap; background: rgba(255,255,255,.92); padding: 2px 10px; border-radius: 8px; font-size: 15px; line-height: 20px; color: #313131; transition: background .2s ease, color .2s ease; }
        .mg-lab b { color: #D70D17; font-weight: 700; margin-right: 2px; transition: color .2s ease; }
        .mg-lab.mg-on { background: #D70D17; color: #fff; }
        .mg-lab.mg-on b { color: #fff; }
        .mg-leyenda { display: none; flex-wrap: wrap; justify-content: center; gap: 8px 14px; padding: 4px 16px 24px; }
        .mg-leyenda span { font-size: 13px; color: #313131; }
        .mg-leyenda i { display: inline-block; width: 8px; height: 8px; border-radius: 50%; background: #D70D17; margin-right: 6px; }

        @media (min-width: 901px) {
          .mg-t { position: absolute; left: 36px; top: 36px; z-index: 4; }
          .mg-stats { position: absolute; left: 36px; top: 116px; width: clamp(180px, 14vw, 250px); z-index: 4; }
          .mg-st { padding: clamp(14px, 1.9vw, 30px) 0; border-top: 1px solid #E1E1E4; }
          .mg-st:first-child { border-top: 0; padding-top: 0; }
          .mg-n { font-size: clamp(54px, 5.2vw, 96px); }
          .mg-l { font-size: clamp(18px, 1.5vw, 27px); margin-top: 4px; }
        }
        @media (max-width: 900px) {
          .mg-t { padding: 28px 20px 0; text-align: center; font-size: 28px; }
          .mg-stats { display: flex; justify-content: center; gap: 8px; padding: 18px 12px 4px; }
          .mg-st { flex: 1; max-width: 200px; }
          .mg-n { font-size: clamp(40px, 9vw, 64px); }
          .mg-l { font-size: clamp(13px, 2.6vw, 20px); margin-top: 4px; }
          .mg-lab { font-size: 13px; padding: 2px 8px; line-height: 18px; }
        }
        @media (max-width: 619px) { .mg-leyenda { display: flex; } }
        @media (prefers-reduced-motion: reduce) { .mg-halo { animation: none; } .mg-lab, .mg-lab b { transition: none; } }
      </style>
      <div class="mg">
        ${titulo ? `<h2 class="mg-t">${this._esc(titulo)}</h2>` : ''}
        <div class="mg-stats">${statsHtml}</div>
        <div class="mg-escena"></div>
        <div class="mg-leyenda">${leyenda}</div>
      </div>
    `;

    const escena = this.domElement.querySelector('.mg-escena') as HTMLElement;
    const resaltar = (e: Event, on: boolean): void => {
      const t = (e.target as HTMLElement).closest('[data-i]') as HTMLElement | null;
      if (!t) { return; }
      const i = t.getAttribute('data-i');
      const labs = escena.querySelectorAll('.mg-lab[data-i="' + i + '"]');
      for (let k = 0; k < labs.length; k++) { labs[k].classList.toggle('mg-on', on); }
    };
    escena.addEventListener('mouseover', e => resaltar(e, true));
    escena.addEventListener('mouseout', e => resaltar(e, false));

    this._actualizar();
    window.requestAnimationFrame(() => this._actualizar());
    window.setTimeout(() => this._actualizar(), 400);
    this._escucharCambiosDeTamano();
  }

  // 👉 Ancho completo (igual que la portada y los accesos): en modo lectura el mapa va de borde a borde de la página;
  //    en modo edición se queda en la columna para no tapar las barras de edición.
  private _regionDeContenido(): HTMLElement | null {
    return document.querySelector('[data-automation-id="contentScrollRegion"]') as HTMLElement | null;
  }

  private _ajustarAnchoCompleto(): void {
    const raiz = this.domElement.querySelector('.mg') as HTMLElement | null;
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

  private _actualizar = (): void => {
    this._ajustarAnchoCompleto();
    if (this._pendiente) { window.cancelAnimationFrame(this._pendiente); }
    this._pendiente = window.requestAnimationFrame(() => { this._pendiente = 0; this._dibujar(); });
  };

  private _escucharCambiosDeTamano(): void {
    if (this._observador) { return; }
    window.addEventListener('resize', this._actualizar);
    const region = this._regionDeContenido();
    if (region && typeof ResizeObserver !== 'undefined') {
      this._observador = new ResizeObserver(() => this._actualizar());
      this._observador.observe(region);
    }
  }

  private _paises(): any {
    if (!this._paisesGeo) {
      const w: any = worldData;
      const col: any = feature(w, w.objects.countries);
      // se quita la Antártida (id 010): ocuparía todo el borde inferior
      col.features = col.features.filter((f: any) => String(f.id) !== '010');
      this._paisesGeo = col;
    }
    return this._paisesGeo;
  }

  private _dibujar(): void {
    try {
      const raiz = this.domElement.querySelector('.mg') as HTMLElement | null;
      const escena = this.domElement.querySelector('.mg-escena') as HTMLElement | null;
      if (!raiz || !escena) { return; }
      const W = Math.round(raiz.clientWidth);
      if (W < 100) { return; }

      const rad = Math.PI / 180;
      const ancho = W > 900;
      const mundo = W >= 1700;
      // Pantalla muy ancha: mundo completo. Portátil: de Alaska a Asia occidental. Tablet/móvil: solo América + Iberia
      // (si no, los puntos quedarían minúsculos y las etiquetas se pisarían).
      const lng0 = mundo ? -170 : (ancho ? -150 : -125);
      const lng1 = mundo ? 180 : (ancho ? 75 : 15);
      const latArriba = mundo ? 76 : (ancho ? 72 : 60);
      const latAbajo = ancho ? -34 : -36;
      // Proyección Miller (como el mapa de la web de STEN): menos exageración en los polos que Mercator
      const ym = (lat: number): number => 1.25 * Math.log(Math.tan(Math.PI / 4 + 0.4 * lat * rad));
      const escala = W / ((lng1 - lng0) * rad);
      const x0 = -lng0 * rad * escala;
      const y0 = ym(latArriba) * escala + 6;
      const alto = mundo
        ? Math.min(880, Math.max(520, Math.round(W * 0.5)))
        : Math.round((ym(latArriba) - ym(latAbajo)) * escala);

      const proy = geoProjection((l: number, p: number) => [l, 1.25 * Math.log(Math.tan(Math.PI / 4 + 0.4 * p))]).scale(escala).translate([x0, y0]).precision(0.4)
        .clipExtent([[0, 0], [W, alto]]);
      const d = geoPath(proy)(this._paises()) || '';

      const mostrarEtiquetas = W >= 620;
      let puntos = '';
      let etiquetas = '';
      const pos: Array<{ x: number; y: number; sede: boolean; izq: boolean; i: number }> = [];
      this.oficinas.forEach((o, i) => {
        const c = proy([o.lng, o.lat]);
        if (!c) { return; }
        pos.push({ x: c[0], y: c[1], sede: !!o.sede, izq: !!o.izquierda, i });
        puntos += `<span class="mg-pt${o.sede ? ' mg-sede' : ''}" data-i="${i}" style="left:${c[0].toFixed(1)}px;top:${c[1].toFixed(1)}px" title="${this._esc(o.ciudad)}"><i class="mg-halo"></i><i class="mg-nucleo"></i></span>`;
        if (mostrarEtiquetas) {
          etiquetas += `<span class="mg-lab" data-i="${i}" style="left:0;top:0;visibility:hidden"><b>STEN</b> ${this._esc(o.pais)}</span>`;
        }
      });

      escena.style.height = alto + 'px';
      escena.innerHTML =
        `<svg width="${W}" height="${alto}" viewBox="0 0 ${W} ${alto}" aria-hidden="true">` +
        `<path d="${d}" fill="#E7E7EA" stroke="#fff" stroke-width="0.7" stroke-linejoin="round"/></svg>` +
        `<div class="mg-vel"></div>${puntos}${etiquetas}`;

      if (!mostrarEtiquetas) { return; }

      // Colocación de etiquetas sin que se pisen entre sí: se prueba el lado preferido, el contrario y desplazamientos verticales.
      const svgEl = escena.querySelector('svg');
      const colocadas: Array<{ l: number; t: number; r: number; b: number }> = [];
      const cifras = this.domElement.querySelector('.mg-stats') as HTMLElement | null;
      if (ancho && cifras) {
        // las cifras de la izquierda también cuentan como zona ocupada
        const a = cifras.getBoundingClientRect();
        const e = escena.getBoundingClientRect();
        colocadas.push({ l: a.left - e.left - 6, t: a.top - e.top - 6, r: a.right - e.left + 6, b: a.bottom - e.top + 6 });
      }
      const choca = (a: { l: number; t: number; r: number; b: number }): boolean =>
        colocadas.some(c => a.l < c.r + 4 && a.r > c.l - 4 && a.t < c.b && a.b > c.t);
      pos.slice().sort((a, b) => a.y - b.y).forEach(pt => {
        const el = escena.querySelector('.mg-lab[data-i="' + pt.i + '"]') as HTMLElement | null;
        if (!el) { return; }
        const w = el.offsetWidth;
        const h = el.offsetHeight;
        const r = pt.sede ? 12 : 8;
        const lados = pt.izq ? [true, false] : [false, true];
        let elegido: { l: number; t: number; r: number; b: number } | null = null;
        // primero cerca del punto (lado preferido, luego el contrario, con pequeños desplazamientos verticales); después más lejos
        const intentos: Array<[boolean, number]> = [];
        [[0], [h, -h], [2 * h, -2 * h]].forEach(grupo => {
          lados.forEach(izq => grupo.forEach(dy => intentos.push([izq, dy])));
        });
        for (let k = 0; k < intentos.length && !elegido; k++) {
          const izq = intentos[k][0];
          const l = izq ? pt.x - r - w : pt.x + r;
          const t = pt.y - h / 2 + intentos[k][1];
          const cand = { l, t, r: l + w, b: t + h };
          if (cand.l < 2 || cand.r > W - 2 || cand.t < 2 || cand.b > alto - 2) { continue; }
          if (!choca(cand)) { elegido = cand; }
        }
        if (!elegido) {
          const l = pt.x + r;
          const t = pt.y - h / 2;
          elegido = { l, t, r: l + w, b: t + h };
        }
        colocadas.push(elegido);
        el.style.left = Math.round(elegido.l) + 'px';
        el.style.top = Math.round(elegido.t) + 'px';
        el.style.visibility = 'visible';
        // Si la etiqueta quedó alejada de su punto (zona apretada), se une con una línea fina
        const cx = Math.max(elegido.l, Math.min(pt.x, elegido.r));
        const cy = Math.max(elegido.t, Math.min(pt.y, elegido.b));
        if (Math.sqrt((cx - pt.x) * (cx - pt.x) + (cy - pt.y) * (cy - pt.y)) > r + 6 && svgEl) {
          const ln = document.createElementNS('http://www.w3.org/2000/svg', 'line');
          ln.setAttribute('x1', String(pt.x)); ln.setAttribute('y1', String(pt.y));
          ln.setAttribute('x2', String(cx)); ln.setAttribute('y2', String(cy));
          ln.setAttribute('stroke', '#D70D17'); ln.setAttribute('stroke-width', '1'); ln.setAttribute('stroke-opacity', '.55');
          svgEl.appendChild(ln);
        }
      });
    } catch (error) {
      console.error('Error dibujando el mapa:', error);
    }
  }

  protected onDispose(): void {
    window.removeEventListener('resize', this._actualizar);
    if (this._observador) { this._observador.disconnect(); this._observador = undefined; }
    if (this._pendiente) { window.cancelAnimationFrame(this._pendiente); this._pendiente = 0; }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Mapa global: título y cifras de la izquierda' },
          groups: [
            {
              groupName: 'Textos',
              groupFields: [
                PropertyPaneTextField('titulo', { label: 'Título (vacío = sin título)' }),
                PropertyPaneTextField('cifra1', { label: 'Cifra 1 (por defecto: nº de países del mapa)' }),
                PropertyPaneTextField('texto1', { label: 'Texto 1' }),
                PropertyPaneTextField('cifra2', { label: 'Cifra 2' }),
                PropertyPaneTextField('texto2', { label: 'Texto 2' }),
                PropertyPaneTextField('cifra3', { label: 'Cifra 3' }),
                PropertyPaneTextField('texto3', { label: 'Texto 3' })
              ]
            }
          ]
        }
      ]
    };
  }
}
