import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { anchoCompleto, IAnchoCompleto } from '../../common/anchoCompleto';
import { OrganigramaVista, ESTILO_ORGANIGRAMA } from '../../common/organigramaVista';

export interface IOrganigramaWebPartProps {
  titulo: string;
  textoIntro: string;
}

export default class OrganigramaWebPart extends BaseClientSideWebPart<IOrganigramaWebPartProps> {

  // 👉 Página Organigrama: el árbol sale del campo «Administrador» del AD (ver common/organigramaVista.ts).
  //    Arranca en la persona de la dirección (?u=correo, que usa el botón «Organigrama» del Directorio) o, si no hay, en quien abre la página.

  private _vista: OrganigramaVista | undefined;
  private _ancho: IAnchoCompleto | undefined;

  private _esc(valor: unknown): string {
    return String(valor === undefined || valor === null ? '' : valor)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  private _correoInicial(): string {
    let u = '';
    try { u = (new URLSearchParams(window.location.search).get('u') || '').trim(); } catch { u = ''; }
    return u || (this._vista ? this._vista.miCorreo() : '');
  }

  public render(): void {
    const titulo = this.properties.titulo || 'Organigrama';
    const intro = this.properties.textoIntro !== undefined
      ? this.properties.textoIntro
      : 'Conoce cómo está organizado el equipo de STEN: quién es el jefe de cada persona y quién forma parte de su equipo. Haz clic en una persona para ver su equipo.';

    if (this._vista) { this._vista.liberar(); }
    this._vista = new OrganigramaVista(this.context, {
      buscador: true, botonYo: true, soloAbajo: false,
      alCambiar: () => { if (this._ancho) { this._ancho.actualizar(); } }
    });

    this.domElement.innerHTML = `
      <style>
        ${ESTILO_ORGANIGRAMA}
        .org-pagina .org-cab { max-width: 1240px; margin: 0 auto; }
        .org-pagina h2 { margin: 0; font-size: clamp(30px, 3.4vw, 44px); line-height: 1.08; font-weight: 700; letter-spacing: -.01em; color: #313131; }
        .org-intro { margin: 10px 0 0; max-width: 780px; font-size: 17px; line-height: 1.5; color: #4a4a4a; }
      </style>
      <div class="org org-pagina">
        <div class="org-cab">
          <h2>${this._esc(titulo)}</h2>
          ${intro ? `<p class="org-intro">${this._esc(intro)}</p>` : ''}
        </div>
        <div id="org-montaje"></div>
      </div>
    `;

    const montaje = this.domElement.querySelector('#org-montaje') as HTMLElement | null;
    if (montaje) { this._vista.montar(montaje); }

    if (!this._ancho) { this._ancho = anchoCompleto(this.domElement, '.org', () => this.displayMode); }
    this._ancho.actualizar();

    const inicio = this._correoInicial();
    if (inicio && this.displayMode !== DisplayMode.Edit) {
      this._vista.mostrar(inicio);
    } else {
      this._vista.estado(inicio ? 'Vista de edición: el organigrama se muestra al publicar la página.' : 'No se pudo identificar al usuario.');
    }
  }

  protected onDispose(): void {
    if (this._vista) { this._vista.liberar(); this._vista = undefined; }
    if (this._ancho) { this._ancho.liberar(); this._ancho = undefined; }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Configuración del Organigrama' },
          groups: [
            {
              groupName: 'General',
              groupFields: [
                PropertyPaneTextField('titulo', { label: 'Título' }),
                PropertyPaneTextField('textoIntro', { label: 'Texto de introducción (vacío = sin texto)', multiline: true, rows: 3 })
              ]
            }
          ]
        }
      ]
    };
  }
}
