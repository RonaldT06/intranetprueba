import { Version } from '@microsoft/sp-core-library';
import { anchoCompleto, IAnchoCompleto } from '../../common/anchoCompleto';
import { esc } from '../../common/noticiasUtil';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';

export interface IAvisosUrgentesWebPartProps {
  nombreLista: string;
  titulo: string;
}

interface IAvisoItem {
  Id: number;
  Title: string;
  FechaVencimiento: string;
  Severidad?: string;
  Detalle?: string;
  Imagen?: unknown;
  Enlace?: unknown;
}

export default class AvisosUrgentesWebPart extends BaseClientSideWebPart<IAvisosUrgentesWebPartProps> {

  // 👉 Distinto de Noticias (sección 14): esto es para comunicados cortos y con
  //    fecha de vencimiento (ej. "mantenimiento de sistemas el viernes"), pensados
  //    para desaparecer solos cuando ya no aplican, no para quedar archivados como
  //    una noticia. Si la lista no tiene avisos vigentes (o no existe todavía), el
  //    webpart no muestra nada — no tiene sentido un espacio en blanco con un error.
  //
  //    Va en el Inicio, debajo del mensaje del CEO + video, a todo el ancho (como el resto de
  //    secciones del Inicio). Los avisos se muestran como tarjetas grandes en una fila que se
  //    desliza hacia los lados (con el dedo en el celular, con las flechas o la rueda en el
  //    computador): 3 a la vez en pantalla grande, 2 en tablet, 1 en celular. Cada tarjeta puede
  //    llevar imagen; si no la tiene, se dibuja un fondo de color con un ícono según la severidad.
  //    Orden: primero los urgentes, luego advertencias e info; dentro de cada grupo, el que vence antes.

  private _onResize: (() => void) | undefined;
  private _ancho: IAnchoCompleto | undefined;

  // Acepta una URL simple, un hipervínculo de SharePoint ({ Url }) o el JSON de una columna "Imagen" nativa.
  private _urlDeCampo(valor: unknown): string {
    if (!valor) { return ''; }
    if (typeof valor === 'string') {
      if (valor.charAt(0) === '{') {
        try {
          const o = JSON.parse(valor) as { serverUrl?: string; serverRelativeUrl?: string };
          return o.serverRelativeUrl ? (o.serverUrl || '') + o.serverRelativeUrl : '';
        } catch (error) {
          return '';
        }
      }
      return valor;
    }
    const o = valor as { Url?: string };
    return o.Url || '';
  }

  // Solo se permiten enlaces http(s) o relativos al sitio (nada de javascript:).
  private _urlSegura(url: string): string {
    return (/^(https?:\/\/|\/)/i).test(url) ? url : '';
  }

  private _icono(severidad: string): string {
    const trazo = 'fill="none" stroke="#ffffff" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"';
    if (severidad === 'info') {
      return `<svg viewBox="0 0 48 48" width="84" height="84" ${trazo}><circle cx="24" cy="24" r="19"/><line x1="24" y1="22" x2="24" y2="34"/><circle cx="24" cy="15" r="1.2" fill="#ffffff"/></svg>`;
    }
    if (severidad === 'advertencia') {
      return `<svg viewBox="0 0 48 48" width="84" height="84" ${trazo}><path d="M24 6 L44 40 H4 Z"/><line x1="24" y1="19" x2="24" y2="30"/><circle cx="24" cy="35" r="1.2" fill="#ffffff"/></svg>`;
    }
    return `<svg viewBox="0 0 48 48" width="84" height="84" ${trazo}><path d="M10 18 H18 L32 8 V40 L18 30 H10 Z"/><path d="M38 17 C41 21 41 27 38 31"/></svg>`;
  }

  public render(): void {
    const titulo = this.properties.titulo || 'Avisos urgentes';

    this.domElement.innerHTML = `
      <style>
        .avisos { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; padding: 8px 20px 40px; box-sizing: border-box; color: #313131; }
        .av-header { display: flex; align-items: center; justify-content: space-between; gap: 16px; margin-bottom: 22px; }
        .av-header h2 { margin: 0; font-size: 44px; line-height: 1.1; font-weight: 700; letter-spacing: -.01em; color: #313131; display: flex; align-items: center; gap: 16px; }
        .av-punto { flex: 0 0 auto; width: 14px; height: 14px; border-radius: 50%; background: #D70D17; animation: av-pulso 1.8s ease-in-out infinite; }
        @keyframes av-pulso { 0% { box-shadow: 0 0 0 0 rgba(215,13,23,0.5); } 70% { box-shadow: 0 0 0 12px rgba(215,13,23,0); } 100% { box-shadow: 0 0 0 0 rgba(215,13,23,0); } }
        .av-flechas { display: flex; gap: 10px; }
        .av-flecha {
          width: 48px; height: 48px; border-radius: 50%; border: 1px solid #d4d4d6; background: #ffffff; color: #282323;
          font-size: 24px; line-height: 1; cursor: pointer; display: flex; align-items: center; justify-content: center;
          transition: background-color 0.2s ease, color 0.2s ease, border-color 0.2s ease;
        }
        .av-flecha:hover:not(:disabled) { background: #DA1F26; border-color: #DA1F26; color: #ffffff; }
        .av-flecha:disabled { opacity: 0.35; cursor: default; }

        .av-track {
          display: flex; gap: 16px; overflow-x: auto; scroll-snap-type: x mandatory; -webkit-overflow-scrolling: touch;
          padding: 4px 0 18px; scrollbar-width: thin; scrollbar-color: #D70D17 #e6e6e8;
        }
        .av-track::-webkit-scrollbar { height: 6px; }
        .av-track::-webkit-scrollbar-thumb { background: #D70D17; border-radius: 3px; }
        .av-track::-webkit-scrollbar-track { background: #e6e6e8; border-radius: 3px; }

        .av-card {
          flex: 0 0 calc((100% - 32px) / 3); min-width: 0; scroll-snap-align: start; display: flex; flex-direction: column;
          background: #ffffff; border-radius: 20px; overflow: hidden; transition: box-shadow .25s ease, transform .25s ease;
        }
        .av-card:hover { box-shadow: 0 14px 30px rgba(0,0,0,.12); transform: translateY(-4px); }
        .av-media { position: relative; height: clamp(200px, 15vw, 280px); background-size: cover; background-position: center; display: flex; align-items: center; justify-content: center; }
        .av-urgente .av-media-fondo { background: linear-gradient(135deg, #D70D17, #8f0910); }
        .av-advertencia .av-media-fondo { background: linear-gradient(135deg, #F5A623, #d9831f); }
        .av-info .av-media-fondo { background: linear-gradient(135deg, #282323, #4a4545); }
        .av-media-fondo svg { opacity: 0.92; }
        .av-chip {
          position: absolute; top: 18px; left: 18px; padding: 6px 14px; border-radius: 999px; font-size: 12px; font-weight: 700;
          letter-spacing: 0.05em; text-transform: uppercase; color: #ffffff; box-shadow: 0 1px 4px rgba(0,0,0,0.25);
        }
        .av-urgente .av-chip { background: #D70D17; }
        .av-advertencia .av-chip { background: #F5A623; color: #282323; }
        .av-info .av-chip { background: #282323; }
        .av-cuerpo { padding: 26px 28px 28px; display: flex; flex-direction: column; gap: 10px; flex: 1; }
        .av-titulo { margin: 0; font-size: 24px; line-height: 1.2; font-weight: 700; color: #282323; }
        .av-detalle { margin: 0; font-size: 16px; line-height: 1.5; color: #5b5b5b; flex: 1; }
        .av-pie { display: flex; align-items: center; justify-content: space-between; gap: 12px; font-size: 13px; color: #767171; padding-top: 6px; }
        .av-enlace { color: #DA1F26; font-weight: 700; font-size: 15px; text-decoration: none; white-space: nowrap; }
        .av-enlace:hover { text-decoration: underline; }

        @media (max-width: 1000px) { .av-card { flex-basis: calc((100% - 16px) / 2); } }
        @media (max-width: 640px) {
          .avisos { padding: 8px 12px 28px; }
          .av-header h2 { font-size: 32px; gap: 12px; }
          .av-flechas { display: none !important; }
          .av-card { flex-basis: 86%; }
          .av-media { height: 180px; }
          .av-cuerpo { padding: 20px; }
          .av-titulo { font-size: 21px; }
        }
        @media (prefers-reduced-motion: reduce) { .av-punto { animation: none; } .av-card { transition: none; } }
      </style>
      <div class="avisos" id="avisos-contenedor" style="display:none">
        <div class="av-header">
          <h2><span class="av-punto"></span>${esc(titulo)}</h2>
          <div class="av-flechas" id="av-flechas">
            <button type="button" class="av-flecha" id="av-prev" aria-label="Anterior">‹</button>
            <button type="button" class="av-flecha" id="av-next" aria-label="Siguiente">›</button>
          </div>
        </div>
        <div class="av-track" id="av-track"></div>
      </div>
    `;

    if (!this._ancho) { this._ancho = anchoCompleto(this.domElement, '.avisos', () => this.displayMode); }
    this._ancho.actualizar();

    this._cargarAvisos();
  }

  private _fetchAvisos(listName: string, conExtras: boolean): Promise<IAvisoItem[]> {
    const ahoraIso = new Date().toISOString().split('.')[0] + 'Z';
    const campos = conExtras
      ? 'Id,Title,FechaVencimiento,Severidad,Detalle,Imagen,Enlace'
      : 'Id,Title,FechaVencimiento,Severidad';
    const endpoint =
      `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${listName}')/items` +
      `?$select=${campos}` +
      `&$filter=FechaVencimiento ge datetime'${ahoraIso}'` +
      `&$orderby=FechaVencimiento asc`;

    return this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        if (!response.ok) {
          throw new Error(`${response.status} ${response.statusText}`);
        }
        return response.json();
      })
      .then((data: { value: IAvisoItem[] }) => data.value);
  }

  private _cargarAvisos(): void {
    const listName = this.properties.nombreLista || 'AvisosUrgentes';

    // Si las columnas Detalle / Imagen / Enlace todavía no existen en la lista, se reintenta sin ellas.
    this._fetchAvisos(listName, true)
      .catch(() => this._fetchAvisos(listName, false))
      .then((avisos: IAvisoItem[]) => { this._renderAvisos(avisos); })
      .catch((error) => {
        console.error('Error cargando avisos urgentes (¿existe la lista "' + listName + '"?):', error);
      });
  }

  private _rango(a: IAvisoItem): number {
    const s = (a.Severidad || 'Urgente').toLowerCase();
    return s === 'info' ? 2 : (s === 'advertencia' ? 1 : 0);
  }

  private _renderAvisos(avisos: IAvisoItem[]): void {
    const contenedor = this.domElement.querySelector('#avisos-contenedor') as HTMLDivElement | null;
    const track = this.domElement.querySelector('#av-track') as HTMLDivElement | null;
    if (!contenedor || !track) { return; }

    if (!avisos || avisos.length === 0) {
      contenedor.style.display = 'none';
      return;
    }

    const ordenados = avisos.slice().sort((a, b) => {
      const d = this._rango(a) - this._rango(b);
      return d !== 0 ? d : new Date(a.FechaVencimiento).getTime() - new Date(b.FechaVencimiento).getTime();
    });

    const etiquetas: { [clave: string]: string } = { urgente: 'Urgente', advertencia: 'Advertencia', info: 'Info' };

    track.innerHTML = ordenados.map(a => {
      const raw = (a.Severidad || 'Urgente').toLowerCase();
      const sev = raw === 'info' ? 'info' : (raw === 'advertencia' ? 'advertencia' : 'urgente');
      const imagen = this._urlSegura(this._urlDeCampo(a.Imagen));
      const enlace = this._urlSegura(this._urlDeCampo(a.Enlace));
      const hasta = new Date(a.FechaVencimiento).toLocaleDateString('es-ES', { day: 'numeric', month: 'long' });
      const media = imagen
        ? `<div class="av-media" style="background-image:url('${esc(imagen)}')"><span class="av-chip">${etiquetas[sev]}</span></div>`
        : `<div class="av-media av-media-fondo">${this._icono(sev)}<span class="av-chip">${etiquetas[sev]}</span></div>`;

      return `
        <article class="av-card av-${sev}">
          ${media}
          <div class="av-cuerpo">
            <h3 class="av-titulo">${esc(a.Title)}</h3>
            ${a.Detalle ? `<p class="av-detalle">${esc(a.Detalle)}</p>` : '<p class="av-detalle"></p>'}
            <div class="av-pie">
              <span>Vigente hasta el ${esc(hasta)}</span>
              ${enlace ? `<a class="av-enlace" href="${esc(enlace)}">Ver más →</a>` : ''}
            </div>
          </div>
        </article>
      `;
    }).join('');

    contenedor.style.display = 'block';
    // Ahora que el bloque es visible se puede medir para ponerlo de borde a borde.
    if (this._ancho) { this._ancho.actualizar(); }
    this._conectarFlechas(track);
  }

  private _conectarFlechas(track: HTMLDivElement): void {
    const flechas = this.domElement.querySelector('#av-flechas') as HTMLDivElement | null;
    const prev = this.domElement.querySelector('#av-prev') as HTMLButtonElement | null;
    const next = this.domElement.querySelector('#av-next') as HTMLButtonElement | null;
    if (!flechas || !prev || !next) { return; }

    const actualizar = (): void => {
      const max = track.scrollWidth - track.clientWidth;
      flechas.style.visibility = max > 4 ? 'visible' : 'hidden';
      prev.disabled = track.scrollLeft <= 4;
      next.disabled = track.scrollLeft >= max - 4;
    };

    prev.addEventListener('click', () => { track.scrollBy({ left: -track.clientWidth * 0.85, behavior: 'smooth' }); });
    next.addEventListener('click', () => { track.scrollBy({ left: track.clientWidth * 0.85, behavior: 'smooth' }); });
    track.addEventListener('scroll', actualizar);

    if (this._onResize) { window.removeEventListener('resize', this._onResize); }
    this._onResize = actualizar;
    window.addEventListener('resize', actualizar);
    window.setTimeout(actualizar, 60);
    window.setTimeout(actualizar, 500);
  }

  protected onDispose(): void {
    if (this._onResize) { window.removeEventListener('resize', this._onResize); }
    if (this._ancho) { this._ancho.liberar(); this._ancho = undefined; }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Configuración de Avisos urgentes' },
          groups: [
            {
              groupName: 'General',
              groupFields: [
                PropertyPaneTextField('nombreLista', { label: 'Nombre de la lista de SharePoint' }),
                PropertyPaneTextField('titulo', { label: 'Título de la sección' })
              ]
            }
          ]
        }
      ]
    };
  }
}
