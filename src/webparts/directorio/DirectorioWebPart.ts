import { Version } from '@microsoft/sp-core-library';
import { anchoCompleto, IAnchoCompleto } from '../../common/anchoCompleto';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse, MSGraphClientV3 } from '@microsoft/sp-http';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';

export interface IDirectorioWebPartProps {
  urlPaginaDirectorio: string;
}

interface IPersona {
  nombre: string;
  email: string;
  cargo: string;
  departamento: string;
  movil: string;
  telTrabajo: string;
  ubicacion: string;
}

interface ISearchCell {
  Key: string;
  Value: string;
}

interface ISearchRow {
  Cells: ISearchCell[];
}

interface ISearchResponse {
  PrimaryQueryResult?: {
    RelevantResults?: {
      Table?: {
        Rows?: ISearchRow[];
      };
    };
  };
}

const SVG = 'viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"';
const ICO_UBICACION = `<svg ${SVG}><path d="M12 21s7-6.2 7-11.5A7 7 0 0 0 5 9.5C5 14.8 12 21 12 21z"/><circle cx="12" cy="9.5" r="2.6"/></svg>`;
const ICO_MOVIL = `<svg ${SVG}><rect x="7" y="2.5" width="10" height="19" rx="2.4"/><path d="M11 18.5h2"/></svg>`;
const ICO_CORREO = `<svg ${SVG}><rect x="3" y="5" width="18" height="14" rx="2.4"/><path d="M3.5 7l8.5 6 8.5-6"/></svg>`;
const ICO_CHAT = `<svg ${SVG}><path d="M21 12a8 8 0 0 1-11.7 7.1L4 20.5l1.4-4.6A8 8 0 1 1 21 12z"/></svg>`;

export default class DirectorioWebPart extends BaseClientSideWebPart<IDirectorioWebPartProps> {

  // 👉 Nombre/cargo/departamento/email salen de la búsqueda de personas de SharePoint
  //    (`_api/search/query`, sourceid fijo de "Local People Results") — sin lista
  //    propia, así se mantiene solo con el perfil de usuario.
  //
  //    La FOTO sale de Microsoft Graph (`/users/{email}/photo/$value`), no de ninguna
  //    API nativa de SharePoint. Se probaron dos alternativas sin Graph primero —el
  //    campo "PictureURL" del buscador, y la API nativa "SP.UserProfiles.PeopleManager"—
  //    y las dos mostraron el mismo ícono gris genérico incluso para personas que sí
  //    tienen foto real cargada (confirmado comparándolo con el webpart nativo de
  //    Organigrama, que sí les mostraba la foto). La explicación: en un tenant moderno
  //    "cloud-only" como este, la foto real vive en Entra ID/Exchange (la que se carga
  //    desde Teams/Outlook/office.com), no en el repositorio clásico de fotos de perfil
  //    de SharePoint — y esa ubicación solo la puede leer Microsoft Graph. El propio
  //    Organigrama nativo de SharePoint, al ser un componente de Microsoft, ya viene con
  //    ese acceso a Graph aprobado de fábrica; el nuestro, al ser una solución custom,
  //    necesita que se apruebe una sola vez (ver sección 18 de la guía).

  private _timeoutBusqueda: number | undefined;
  private _graphClientPromise: Promise<MSGraphClientV3> | undefined;
  private _ancho: IAnchoCompleto | undefined;

  private _iconoPersonas(): string {
    return `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round">
      <circle cx="8.5" cy="8" r="3"/>
      <path d="M2.5 20c0-3.3 2.7-6 6-6s6 2.7 6 6"/>
      <circle cx="17" cy="8.5" r="2.4"/>
      <path d="M14.7 14.3c2.6.4 4.6 2.6 4.8 5.4"/>
    </svg>`;
  }

  public render(): void {
    this.domElement.innerHTML = `
      <style>
        .directorio { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; padding: 0 20px 24px; box-sizing: border-box; }
        .directorio-card {
          background: #ffffff; border-radius: 20px; padding: 48px 52px; min-height: 300px;
          display: grid; grid-template-columns: minmax(300px, 420px) minmax(0, 1fr); gap: 56px; align-items: start;
        }
        .directorio-panel-izq { min-width: 0; }
        .directorio-panel-der { min-width: 0; }

        .directorio-titulo { font-size: 44px; line-height: 1.05; font-weight: 700; letter-spacing: -.01em; color: #313131; margin: 0 0 12px; }
        .directorio-sub { font-size: 17px; line-height: 1.5; color: #5b5b5b; margin: 0 0 24px; }
        .directorio-buscador {
          display: flex; align-items: center; gap: 12px; border: 2px solid transparent; border-radius: 50px; padding: 16px 22px;
          background: #F4F4F6; transition: border-color .2s ease, background .2s ease;
        }
        .directorio-buscador:focus-within { border-color: #DA1F26; background: #ffffff; }
        .directorio-buscador svg { width: 22px; height: 22px; color: #8a8a8a; flex-shrink: 0; }
        .directorio-buscador input {
          border: none; outline: none; flex: 1; font-size: 17px; min-width: 0; background: transparent;
          font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; color: #282323;
        }
        .directorio-vertodas {
          display: inline-block; margin-top: 22px; padding: 13px 28px; font-size: 15px; color: #ffffff; background: #DA1F26;
          border-radius: 50px; text-decoration: none; font-weight: 700; transition: background .2s ease, transform .2s ease;
        }
        .directorio-vertodas:hover { background: #b30b13; color: #ffffff; transform: translateY(-1px); }

        .directorio-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(250px, 1fr)); gap: 16px; }
        .directorio-persona {
          display: flex; flex-direction: column; align-items: center; text-align: center; gap: 10px;
          text-decoration: none; padding: 24px 18px 20px; border-radius: 20px; background: #F7F7F8; min-width: 0;
          transition: background-color .2s ease, transform .2s ease, box-shadow .2s ease;
        }
        .directorio-persona:hover { background: #ffffff; transform: translateY(-3px); box-shadow: 0 10px 24px rgba(0,0,0,.10); }
        .directorio-persona-foto {
          width: 96px; height: 96px; border-radius: 50%; object-fit: cover; background: #D70D17;
          display: flex; align-items: center; justify-content: center; color: #fff;
          font-weight: 700; font-size: 32px; flex-shrink: 0;
        }
        .directorio-persona-nombre { font-size: 16px; font-weight: 700; color: #282323; line-height: 1.2; }
        .directorio-persona-cargo { font-size: 13px; color: #6a6a6a; line-height: 1.3; }
        .directorio-datos { width: 100%; display: flex; flex-direction: column; gap: 8px; margin-top: 6px; padding-top: 14px; border-top: 1px solid #e4e4e8; text-align: left; box-sizing: border-box; }
        .directorio-dato { display: flex; align-items: center; gap: 9px; min-width: 0; font-size: 13px; line-height: 1.3; color: #4a4a4a; text-decoration: none; }
        .directorio-dato[hidden] { display: none; }
        .directorio-dato svg { width: 17px; height: 17px; flex: 0 0 auto; color: #D70D17; }
        .directorio-dato span { min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
        a.directorio-dato:hover { color: #D70D17; }
        a.directorio-dato:hover span { text-decoration: underline; }
        .directorio-chat {
          display: inline-flex; align-items: center; justify-content: center; gap: 8px; margin-top: 12px; padding: 10px 20px; border-radius: 50px;
          background: #DA1F26; color: #ffffff; font-size: 13px; font-weight: 700; text-decoration: none; transition: background .2s ease, transform .2s ease;
        }
        .directorio-chat:hover { background: #b30b13; color: #ffffff; transform: translateY(-1px); }
        .directorio-chat:focus-visible, .directorio-dato:focus-visible { outline: 3px solid #D70D17; outline-offset: 2px; }
        .directorio-chat svg { width: 16px; height: 16px; }

        .directorio-vacio, .directorio-mensaje {
          display: flex; flex-direction: column; align-items: center; justify-content: center; text-align: center;
          gap: 14px; padding: 40px 10px; color: #8a8a8a; font-size: 16px; min-height: 200px;
        }
        .directorio-vacio svg { width: 72px; height: 72px; color: #e2c9c9; }
        @media (max-width: 900px) {
          .directorio-card { grid-template-columns: minmax(0, 1fr); gap: 24px; padding: 32px 24px; }
          .directorio-titulo { font-size: 34px; }
        }
        @media (max-width: 640px) { .directorio { padding: 0 12px 16px; } .directorio-grid { grid-template-columns: minmax(0, 1fr); } }
      </style>
      <div class="directorio">
        <div class="directorio-card">
          <div class="directorio-panel-izq">
            <h3 class="directorio-titulo">Directorio</h3>
            <p class="directorio-sub">Encuentra a cualquier persona de STEN y escríbele al instante.</p>
            <div class="directorio-buscador">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">
                <circle cx="11" cy="11" r="7"/><path d="M21 21l-4.3-4.3"/>
              </svg>
              <input type="text" id="directorio-input" placeholder="Buscar por nombre..." autocomplete="off" />
            </div>
            ${this.properties.urlPaginaDirectorio && this.properties.urlPaginaDirectorio !== '#'
              ? `<a class="directorio-vertodas" href="${this._esc(this.properties.urlPaginaDirectorio)}">Ver directorio completo →</a>`
              : ''}
          </div>
          <div class="directorio-panel-der" id="directorio-resultados">
            <div class="directorio-vacio">
              ${this._iconoPersonas()}
              <span>Escribe un nombre para ver las fotos y el contacto de esa persona.</span>
            </div>
          </div>
        </div>
      </div>
    `;

    const input = this.domElement.querySelector('#directorio-input') as HTMLInputElement | null;
    if (input) {
      input.addEventListener('input', () => this._onBuscar(input.value));
    }

    if (!this._ancho) { this._ancho = anchoCompleto(this.domElement, '.directorio', () => this.displayMode); }
    this._ancho.actualizar();
  }

  protected onDispose(): void {
    if (this._ancho) { this._ancho.liberar(); this._ancho = undefined; }
  }

  private _onBuscar(termino: string): void {
    if (this._timeoutBusqueda) {
      window.clearTimeout(this._timeoutBusqueda);
    }
    const contenedor = this.domElement.querySelector('#directorio-resultados') as HTMLDivElement | null;
    if (!contenedor) { return; }

    if (!termino || termino.trim().length < 2) {
      contenedor.innerHTML = `
        <div class="directorio-vacio">
          ${this._iconoPersonas()}
          <span>Escribe un nombre para ver las fotos y el contacto de esa persona.</span>
        </div>
      `;
      return;
    }

    this._timeoutBusqueda = window.setTimeout(() => {
      this._buscarPersonas(termino.trim())
        .then(personas => this._renderResultados(personas))
        .catch((error) => {
          contenedor.innerHTML = '<div class="directorio-mensaje">No se pudo completar la búsqueda.</div>';
          console.error('Error buscando en el directorio:', error);
        });
    }, 350);
  }

  private _buscarPersonas(termino: string): Promise<IPersona[]> {
    const consulta = encodeURIComponent(`${termino}*`);
    const propiedades = encodeURIComponent('PreferredName,WorkEmail,JobTitle,Department,CellPhone,WorkPhone,OfficeNumber');
    const url =
      `${this.context.pageContext.web.absoluteUrl}/_api/search/query?querytext='${consulta}'` +
      `&sourceid='b09a7990-05ea-4af9-81ef-edfab16c4e31'` +
      `&selectproperties='${propiedades}'&rowlimit=12`;

    return this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        if (!response.ok) {
          throw new Error(`${response.status} ${response.statusText}`);
        }
        return response.json();
      })
      .then((data: ISearchResponse) => {
        const filas: ISearchRow[] = data.PrimaryQueryResult?.RelevantResults?.Table?.Rows || [];
        return filas
          .map((fila: ISearchRow) => {
            const obtener = (clave: string): string => {
              const celda = fila.Cells.filter(c => c.Key === clave)[0];
              return celda ? celda.Value : '';
            };
            return {
              nombre: obtener('PreferredName'),
              email: obtener('WorkEmail'),
              cargo: obtener('JobTitle'),
              departamento: obtener('Department'),
              movil: obtener('CellPhone'),
              telTrabajo: obtener('WorkPhone'),
              ubicacion: this._ubicacionDe(obtener('OfficeNumber'))
            } as IPersona;
          })
          .filter((p: IPersona) => !!p.nombre);
      });
  }

  private _esc(valor: unknown): string {
    const texto: string = (valor === undefined || valor === null) ? '' : String(valor);
    return texto.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  private _iniciales(nombre: string): string {
    return nombre
      .split(/\s+/)
      .filter(Boolean)
      .slice(0, 2)
      .map(parte => parte.charAt(0).toUpperCase())
      .join('');
  }

  private _renderResultados(personas: IPersona[]): void {
    const contenedor = this.domElement.querySelector('#directorio-resultados') as HTMLDivElement | null;
    if (!contenedor) { return; }

    if (personas.length === 0) {
      contenedor.innerHTML = `
        <div class="directorio-vacio">
          ${this._iconoPersonas()}
          <span>No se encontraron personas con ese nombre.</span>
        </div>
      `;
      return;
    }

    const tarjetasHtml = personas
      .map((p, indice) => {
        const cargoTexto = [p.cargo, p.departamento].filter(Boolean).join(' · ');
        const mailOk = !!p.email && /^[^\s@<>"']+@[^\s@<>"']+$/.test(p.email);
        const telefono = p.movil || '';
        return `
          <div class="directorio-persona" title="${this._esc(p.nombre)}">
            <span class="directorio-persona-foto" id="directorio-foto-${indice}">${this._esc(this._iniciales(p.nombre))}</span>
            <span class="directorio-persona-nombre">${this._esc(p.nombre)}</span>
            ${cargoTexto ? `<span class="directorio-persona-cargo">${this._esc(cargoTexto)}</span>` : ''}
            <span class="directorio-datos">
              <span class="directorio-dato" id="directorio-ubic-${indice}"${p.ubicacion ? '' : ' hidden'} title="Ubicación">${ICO_UBICACION}<span>${this._esc(p.ubicacion)}</span></span>
              <a class="directorio-dato" id="directorio-tel-${indice}"${telefono ? ` href="${this._esc(this._hrefTel(telefono))}"` : ' hidden'} title="Celular">${ICO_MOVIL}<span>${this._esc(telefono)}</span></a>
              ${mailOk ? `<a class="directorio-dato" href="mailto:${this._esc(p.email)}" title="Correo">${ICO_CORREO}<span>${this._esc(p.email)}</span></a>` : ''}
            </span>
            ${mailOk ? `<a class="directorio-chat" href="https://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(p.email)}" target="_blank" rel="noopener noreferrer">${ICO_CHAT}Chat en Teams</a>` : ''}
          </div>
        `;
      })
      .join('');

    contenedor.innerHTML = `<div class="directorio-grid">${tarjetasHtml}</div>`;

    // Una vez pintadas las iniciales, se pide la foto real (si existe) a Microsoft
    // Graph para cada persona con email, y recién si aparece se reemplaza el círculo
    // de iniciales por la foto.
    personas.forEach((p, indice) => {
      if (p.email) {
        this._cargarFotoPersona(p.email, indice);
        this._cargarDetallePersona(p, indice);
      }
    });
  }

  private _obtenerClienteGraph(): Promise<MSGraphClientV3> {
    if (!this._graphClientPromise) {
      this._graphClientPromise = this.context.msGraphClientFactory.getClient('3');
    }
    return this._graphClientPromise;
  }

  // El celular (y, si hace falta, la ubicación o el teléfono del trabajo) no salen en el buscador de personas de SharePoint:
  // se piden a Microsoft Graph (mismo permiso User.Read.All que la foto). Si falla, la tarjeta se queda con lo que ya tiene.
  private _cargarDetallePersona(p: IPersona, indice: number): void {
    this._obtenerClienteGraph()
      .then(cliente =>
        cliente
          .api(`/users/${encodeURIComponent(p.email)}`)
          .select('mobilePhone,businessPhones,officeLocation,country')
          .get()
      )
      .then((u: { mobilePhone?: string; businessPhones?: string[]; officeLocation?: string; country?: string }) => {
        const movil = (u.mobilePhone || '').trim() || p.movil || '';
        const trabajo = ((u.businessPhones && u.businessPhones[0]) || '').trim() || p.telTrabajo || '';
        const ubicacion = (u.country || '').trim() || this._ubicacionDe(u.officeLocation || '') || p.ubicacion || '';
        this._fijarDato(`directorio-ubic-${indice}`, ubicacion, '');
        // Sin celular se muestra el teléfono del trabajo para que siempre haya un número a mano.
        const numero = movil || trabajo;
        this._fijarDato(`directorio-tel-${indice}`, numero, numero ? this._hrefTel(numero) : '', movil ? 'Celular' : 'Teléfono del trabajo');
      })
      .catch(() => {
        // Sin permiso de Graph o sin datos: se deja lo que trajo el buscador (ubicación y teléfono del trabajo).
        const numero = p.movil || p.telTrabajo;
        if (numero) { this._fijarDato(`directorio-tel-${indice}`, numero, this._hrefTel(numero), p.movil ? 'Celular' : 'Teléfono del trabajo'); }
      });
  }

  private _fijarDato(id: string, texto: string, href: string, titulo?: string): void {
    const el = this.domElement.querySelector(`#${id}`) as HTMLElement | null;
    if (!el) { return; }
    if (!texto) { el.setAttribute('hidden', ''); return; }
    const span = el.querySelector('span');
    if (span) { span.textContent = texto; }
    if (href) { el.setAttribute('href', href); }
    if (titulo) { el.setAttribute('title', titulo); }
    el.removeAttribute('hidden');
  }

  // "20 Colombia" (campo Oficina del perfil: código + país) -> "Colombia".
  private _ubicacionDe(valor: string): string {
    const v = (valor || '').trim();
    if (!v || v === 'null') { return ''; }
    return v.replace(/^\s*\d+\s*[-–.:]?\s*/, '').trim();
  }

  private _hrefTel(numero: string): string {
    const limpio = (numero || '').replace(/[^\d+]/g, '');
    return limpio ? `tel:${limpio}` : '';
  }

  private _cargarFotoPersona(email: string, indice: number): void {
    this._obtenerClienteGraph()
      .then(cliente =>
        cliente
          .api(`/users/${encodeURIComponent(email)}/photo/$value`)
          .responseType('blob' as unknown as never)
          .get()
      )
      .then((blob: Blob) => {
        const elemento = this.domElement.querySelector(`#directorio-foto-${indice}`) as HTMLElement | null;
        if (!elemento) { return; }
        const urlFoto = URL.createObjectURL(blob);
        const img = document.createElement('img');
        img.className = 'directorio-persona-foto';
        img.id = `directorio-foto-${indice}`;
        img.src = urlFoto;
        img.alt = '';
        elemento.replaceWith(img);
      })
      .catch(() => {
        // Sin foto en Microsoft 365 (404 de Graph), o el permiso todavía no fue
        // aprobado por un administrador — se deja el círculo de iniciales tal cual.
      });
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Configuración del buscador de Directorio' },
          groups: [
            {
              groupName: 'General',
              groupFields: [
                PropertyPaneTextField('urlPaginaDirectorio', {
                  label: 'URL de la página de Directorio completo (opcional, dejar vacío o "#" para ocultar el enlace)'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
