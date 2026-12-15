import { override } from '@microsoft/decorators';
import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { FUNCIONES } from '../../common/funciones';

export interface IStenBuzonSugerenciasApplicationCustomizerProperties {}

export default class StenBuzonSugerenciasApplicationCustomizer
  extends BaseApplicationCustomizer<IStenBuzonSugerenciasApplicationCustomizerProperties> {

  // 👉 Nombre de la lista de SharePoint donde se guardan las sugerencias.
  private readonly nombreLista: string = 'Sugerencias';

  private _panelAbierto: boolean = false;
  private _enviando: boolean = false;

  @override
  public onInit(): Promise<void> {
    if (!FUNCIONES.buzonSugerencias) { return Promise.resolve(); }
    this._inyectarWidget();
    return Promise.resolve();
  }

  private _inyectarWidget(): void {
    const idContenedor = 'sten-buzon-sugerencias';
    if (document.getElementById(idContenedor)) { return; }

    const contenedor = document.createElement('div');
    contenedor.id = idContenedor;
    contenedor.innerHTML = this._html();
    document.body.appendChild(contenedor);

    this._aplicarEventos();
  }

  private _iconoBuzon(): string {
    return `<svg width="26" height="26" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
      <path d="M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5z"
        stroke="#ffffff" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>
    </svg>`;
  }

  private _iconoCerrar(): string {
    return `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
      <path d="M6 6L18 18M18 6L6 18" stroke="#282323" stroke-width="2" stroke-linecap="round"/>
    </svg>`;
  }

  private _html(): string {
    return `
      <style>
        #sten-buzon-sugerencias * { box-sizing: border-box; font-family: 'Arimo', Arial, sans-serif; }
        .sbs-boton {
          position: fixed; right: 24px; bottom: 56px; z-index: 1001;
          width: 56px; height: 56px; border-radius: 50%;
          background: #D70D17; border: none; cursor: pointer;
          display: flex; align-items: center; justify-content: center;
          box-shadow: 0 4px 12px rgba(0,0,0,0.25);
          transition: transform 0.15s ease;
        }
        .sbs-boton:hover { transform: scale(1.06); }
        .sbs-panel {
          position: fixed; right: 24px; bottom: 122px; z-index: 1001;
          width: 300px; max-width: calc(100vw - 48px);
          background: #ffffff; border-radius: 10px;
          box-shadow: 0 6px 24px rgba(0,0,0,0.3);
          overflow: hidden; display: none;
        }
        .sbs-panel.sbs-abierto { display: block; }
        .sbs-panel-header {
          background: #282323; color: #ffffff; padding: 12px 14px;
          display: flex; align-items: center; justify-content: space-between;
          font-size: 14px; font-weight: 700;
        }
        .sbs-panel-cerrar {
          background: #ffffff; border: none; border-radius: 50%;
          width: 24px; height: 24px; display: flex; align-items: center; justify-content: center;
          cursor: pointer; padding: 0;
        }
        .sbs-panel-body { padding: 14px; }
        .sbs-label { font-size: 12px; color: #282323; font-weight: 700; display: block; margin-bottom: 4px; }
        .sbs-select, .sbs-textarea {
          width: 100%; border: 1px solid #cfcfcf; border-radius: 6px;
          padding: 8px; font-size: 13px; color: #282323; margin-bottom: 10px;
        }
        .sbs-textarea { resize: vertical; min-height: 70px; }
        .sbs-enviar {
          width: 100%; background: #D70D17; color: #ffffff; border: none;
          border-radius: 6px; padding: 10px; font-size: 13px; font-weight: 700;
          cursor: pointer;
        }
        .sbs-enviar:disabled { background: #e6a7ab; cursor: not-allowed; }
        .sbs-mensaje { font-size: 12px; margin-top: 8px; text-align: center; }
        .sbs-mensaje.sbs-ok { color: #1e7d34; }
        .sbs-mensaje.sbs-error { color: #D70D17; }
        .sbs-nota { font-size: 11px; color: #6b6b6b; margin-top: 8px; line-height: 1.4; }
      </style>

      <button type="button" class="sbs-boton" id="sbs-boton" title="Buzón de sugerencias" aria-label="Abrir buzón de sugerencias">
        ${this._iconoBuzon()}
      </button>

      <div class="sbs-panel" id="sbs-panel">
        <div class="sbs-panel-header">
          <span>Buzón de sugerencias</span>
          <button type="button" class="sbs-panel-cerrar" id="sbs-cerrar" aria-label="Cerrar">${this._iconoCerrar()}</button>
        </div>
        <div class="sbs-panel-body">
          <label class="sbs-label" for="sbs-tipo">Tipo</label>
          <select class="sbs-select" id="sbs-tipo">
            <option value="Sugerencia">Sugerencia</option>
            <option value="Problema">Problema</option>
            <option value="Reconocimiento">Reconocimiento</option>
            <option value="Otro">Otro</option>
          </select>

          <label class="sbs-label" for="sbs-comentario">Comentario</label>
          <textarea class="sbs-textarea" id="sbs-comentario" placeholder="Escribe aquí tu comentario..."></textarea>

          <button type="button" class="sbs-enviar" id="sbs-enviar">Enviar</button>
          <div class="sbs-mensaje" id="sbs-mensaje"></div>
          <div class="sbs-nota">Solo lo pueden ver los administradores del sitio.</div>
        </div>
      </div>
    `;
  }

  private _aplicarEventos(): void {
    const boton = document.getElementById('sbs-boton');
    const cerrar = document.getElementById('sbs-cerrar');
    const enviar = document.getElementById('sbs-enviar');

    if (boton) {
      boton.addEventListener('click', () => this._alternarPanel());
    }
    if (cerrar) {
      cerrar.addEventListener('click', () => this._cerrarPanel());
    }
    if (enviar) {
      enviar.addEventListener('click', () => this._enviarSugerencia());
    }
  }

  private _alternarPanel(): void {
    this._panelAbierto = !this._panelAbierto;
    const panel = document.getElementById('sbs-panel');
    if (!panel) { return; }
    if (this._panelAbierto) {
      panel.classList.add('sbs-abierto');
    } else {
      panel.classList.remove('sbs-abierto');
    }
  }

  private _cerrarPanel(): void {
    this._panelAbierto = false;
    const panel = document.getElementById('sbs-panel');
    if (panel) { panel.classList.remove('sbs-abierto'); }
  }

  private _mostrarMensaje(texto: string, tipo: 'ok' | 'error'): void {
    const mensaje = document.getElementById('sbs-mensaje');
    if (!mensaje) { return; }
    mensaje.textContent = texto;
    mensaje.className = `sbs-mensaje ${tipo === 'ok' ? 'sbs-ok' : 'sbs-error'}`;
  }

  private _enviarSugerencia(): void {
    if (this._enviando) { return; }

    const selectTipo = document.getElementById('sbs-tipo') as HTMLSelectElement | null;
    const textareaComentario = document.getElementById('sbs-comentario') as HTMLTextAreaElement | null;
    const botonEnviar = document.getElementById('sbs-enviar') as HTMLButtonElement | null;

    const tipo = selectTipo ? selectTipo.value : 'Sugerencia';
    const comentario = textareaComentario ? textareaComentario.value.trim() : '';

    if (!comentario) {
      this._mostrarMensaje('Escribe un comentario antes de enviar.', 'error');
      return;
    }

    this._enviando = true;
    if (botonEnviar) { botonEnviar.disabled = true; }
    this._mostrarMensaje('Enviando...', 'ok');

    const fecha = new Date().toLocaleDateString('es-ES');
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${this.nombreLista}')/items`;

    this.context.spHttpClient.post(endpoint, SPHttpClient.configurations.v1, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'Content-type': 'application/json;odata=nometadata'
      },
      body: JSON.stringify({
        Title: `${tipo} - ${fecha}`,
        Tipo: tipo,
        Comentario: comentario
      })
    })
      .then((respuesta: SPHttpClientResponse) => {
        this._enviando = false;
        if (botonEnviar) { botonEnviar.disabled = false; }

        if (!respuesta.ok) {
          this._mostrarMensaje('No se pudo enviar. Intenta de nuevo.', 'error');
          return;
        }

        this._mostrarMensaje('¡Gracias! Tu comentario fue enviado.', 'ok');
        if (textareaComentario) { textareaComentario.value = ''; }

        window.setTimeout(() => {
          this._cerrarPanel();
          this._mostrarMensaje('', 'ok');
        }, 2200);
      })
      .catch(() => {
        this._enviando = false;
        if (botonEnviar) { botonEnviar.disabled = false; }
        this._mostrarMensaje('No se pudo enviar. Intenta de nuevo.', 'error');
      });
  }
}
