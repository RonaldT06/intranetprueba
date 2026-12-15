import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneSlider
} from '@microsoft/sp-property-pane';
import { anchoCompleto, IAnchoCompleto } from '../../common/anchoCompleto';
import { esc } from '../../common/noticiasUtil';

import fotoHero from '../portadaArea/assets/hero-obra.jpg';
import logoBlanco from '../areas/assets/logo-sten-blanco.png';

export interface IPortalItinerariosWebPartProps {
  etiqueta: string;
  titulo: string;
  subtitulo: string;
  textoBoton: string;
  imagenFondo: string;
  formTitulo: string;
  formIntro: string;
  urlFormulario: string;
  alto: number;
  notasTitulo: string;
  notas: string;
  pie: string;
}

export default class PortalItinerariosWebPart extends BaseClientSideWebPart<IPortalItinerariosWebPartProps> {

  // 👉 Página única del sitio «Portal de Itinerarios Colombia»: mismo diseño que la intranet pero SIN menús.
  //    Portada a ancho completo (logo, título, botón que baja al formulario), tarjeta «Antes de empezar» y el formulario de
  //    Microsoft Forms incrustado en una tarjeta. El formulario se pega en el panel (enlace de Forms o el código «Insertar»).
  //    Oculta el encabezado nativo de SharePoint (título del sitio y navegación) para que no aparezca ningún menú.
  //    Nota: el contenido interno del formulario lo dibuja Forms; su color y fondo se ajustan en Forms → Tema.

  private _ancho: IAnchoCompleto | undefined;
  private _mq: MediaQueryList | undefined;
  private _mqFn: (() => void) | undefined;
  private _eraMovil: boolean | undefined;
  private static readonly ID_ESTILO = 'sten-portal-itinerarios-marco';

  private _urlSegura(url: string, porDefecto: string): string {
    const u = (url || '').trim();
    if (!u) { return porDefecto; }
    return (/^https:\/\//i.test(u) || (u.charAt(0) === '/' && u.charAt(1) !== '/')) ? u : porDefecto;
  }

  // Acepta el enlace de Forms o el código «Insertar» (<iframe src="…">). Solo se admiten los dominios de Microsoft Forms.
  private _urlForms(valor: string): { incrustar: string; abrir: string } | undefined {
    let u = (valor || '').trim();
    const m = u.match(/src\s*=\s*["']([^"']+)["']/i);
    if (m) { u = m[1]; }
    u = u.replace(/&amp;/gi, '&').trim();
    if (!/^https:\/\/(forms\.office\.com|forms\.microsoft\.com|forms\.cloud\.microsoft)\//i.test(u)) { return undefined; }
    const sinEmbed = u.replace(/([?&])embed=true&?/i, '$1').replace(/[?&]$/, '');
    const conEmbed = sinEmbed + (sinEmbed.indexOf('?') >= 0 ? '&' : '?') + 'embed=true';
    return { incrustar: conEmbed, abrir: sinEmbed };
  }

  // Oculta el encabezado nativo (nombre del sitio y barra de navegación) y deja el fondo gris de la intranet.
  private _ocultarMarcoNativo(): void {
    if (document.getElementById(PortalItinerariosWebPart.ID_ESTILO)) { return; }
    const estilo = document.createElement('style');
    estilo.id = PortalItinerariosWebPart.ID_ESTILO;
    estilo.innerHTML = '.ms-compositeHeader { display: none !important; } #spSiteHeader { display: none !important; } .CanvasZone { background-color: #F7F7F8 !important; }';
    document.head.appendChild(estilo);
  }

  public render(): void {
    this._ocultarMarcoNativo();
    const p = this.properties;
    const editando = this.displayMode === DisplayMode.Edit;
    const titulo = p.titulo || this.context.pageContext.web.title;
    const boton = p.textoBoton !== undefined ? p.textoBoton : 'Diligenciar el formulario';
    const fondo = this._urlSegura(p.imagenFondo, fotoHero);
    const formTitulo = p.formTitulo !== undefined ? p.formTitulo : 'Formulario de itinerarios';
    const notas = (p.notas || '').split(/\n+/).map(t => t.trim()).filter(t => t);
    const forms = this._urlForms(p.urlFormulario);
    const alto = Math.max(500, Math.min(3000, Number(p.alto) || 1100));
    const pie = p.pie !== undefined ? p.pie : 'STEN Formwork Systems · Colombia';
    const hayLateral = notas.length > 0;
    // En el celular Forms no inicia sesión dentro de un marco (los navegadores bloquean las cookies de terceros):
    // allí no se incrusta; se abre el formulario en una pestaña nueva, donde sí funciona.
    const movil = !!(window.matchMedia && window.matchMedia('(max-width: 700px)').matches) && !editando;
    this._eraMovil = movil;

    const iconoCheck = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M20 6 9 17l-5-5"/></svg>';
    const iconoFlecha = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 5v14M5 12l7 7 7-7"/></svg>';
    const iconoExterno = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M14 4h6v6M20 4l-9 9M18 14v5a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1h5"/></svg>';

    const marcoFormulario = (forms && movil)
      ? `<div class="pi-movil">
           <strong>Abre el formulario en una pestaña nueva</strong>
           <span>Se abrirá en la pantalla completa de tu celular. Inicia sesión con tu cuenta de STEN si te lo pide.</span>
           <a class="pi-btn pi-btn-form" href="${esc(forms.abrir)}" target="_blank" rel="noopener noreferrer">Abrir el formulario${iconoExterno}</a>
         </div>`
      : forms
      ? `<div class="pi-marco" style="height:${alto}px">
           <div class="pi-cargando" aria-hidden="true"><span class="pi-giro"></span>Cargando el formulario…</div>
           <iframe class="pi-iframe" title="${esc(formTitulo || titulo)}" src="${esc(forms.incrustar)}" allow="clipboard-write"></iframe>
         </div>
         <a class="pi-abrir" href="${esc(forms.abrir)}" target="_blank" rel="noopener noreferrer">${iconoExterno}<span>¿No se ve bien? Ábrelo en una pestaña nueva</span></a>`
      : `<div class="pi-vacio">
           <strong>${editando ? 'Falta pegar el enlace del formulario' : 'El formulario estará disponible muy pronto'}</strong>
           <span>${editando
             ? 'En Microsoft Forms abre tu formulario → Compartir → «Copiar vínculo» (o «Insertar»), y pégalo en el panel de este webpart, en «Enlace del formulario de Forms».'
             : 'Vuelve a entrar en unos días.'}</span>
         </div>`;

    this.domElement.innerHTML = `
      <style>
        .pi { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; position: relative; box-sizing: border-box; color: #313131; background: #F7F7F8; }
        .pi *, .pi *::before, .pi *::after { box-sizing: border-box; }
        .pi-hero { position: relative; overflow: hidden; color: #fff; background-color: #231f1f; background-size: cover; background-position: center 38%;
          min-height: clamp(380px, 32vw, 600px); display: flex; }
        .pi-hero::before { content: ''; position: absolute; inset: 0; background: linear-gradient(90deg, rgba(20,17,17,.93) 0%, rgba(20,17,17,.72) 46%, rgba(20,17,17,.28) 100%); }
        .pi-hero-in { position: relative; width: 100%; max-width: 1680px; margin: 0 auto; padding: clamp(30px,3.4vw,60px) clamp(16px,3vw,56px) clamp(60px,6vw,110px);
          display: flex; flex-direction: column; justify-content: center; }
        .pi-logo { height: 38px; width: auto; align-self: flex-start; margin-bottom: clamp(24px,3.4vw,56px); }
        .pi-etiqueta { margin: 0 0 14px; font-size: 15px; font-weight: 700; letter-spacing: .14em; text-transform: uppercase; color: #ff8a8f; }
        .pi-titulo { margin: 0; font-size: clamp(36px, 5vw, 80px); line-height: 1.04; font-weight: 700; color: #fff; max-width: 1000px; letter-spacing: -.02em; overflow-wrap: anywhere; }
        .pi-sub { margin: 18px 0 0; font-size: clamp(18px, 1.6vw, 26px); line-height: 1.4; color: rgba(255,255,255,.92); max-width: 760px; }
        .pi-btn { display: inline-flex; align-items: center; gap: 10px; align-self: flex-start; margin-top: clamp(22px,2.4vw,40px); font: inherit; font-size: 19px; font-weight: 500; text-decoration: none; cursor: pointer;
          padding: 15px 40px; border-radius: 50px; background: #DA1F26; color: #fff; border: 1.5px solid #DA1F26; transition: background .2s ease, transform .2s ease, border-color .2s ease; }
        .pi-btn:hover { background: #b50b13; border-color: #b50b13; transform: translateY(-2px); }
        .pi-btn:focus-visible { outline: 3px solid #fff; outline-offset: 3px; }
        .pi-btn svg { width: 18px; height: 18px; fill: none; stroke: currentColor; stroke-width: 2.4; stroke-linecap: round; stroke-linejoin: round; }

        .pi-cuerpo { max-width: 1680px; margin: 0 auto; padding: 0 clamp(16px,3vw,56px) clamp(28px,3vw,52px); margin-top: calc(-1 * clamp(40px,4vw,76px)); position: relative; }
        .pi-grid { display: grid; gap: 22px; align-items: start; grid-template-columns: ${hayLateral ? 'minmax(260px, 1fr) minmax(0, 2.6fr)' : 'minmax(0, 1fr)'}; }
        .pi-lateral { background: #fff; border-radius: 24px; padding: clamp(24px,2.4vw,40px); box-shadow: 0 12px 34px rgba(0,0,0,.08); position: sticky; top: 16px; }
        .pi h2 { margin: 0; font-size: clamp(26px, 2.4vw, 40px); line-height: 1.1; font-weight: 700; letter-spacing: -.02em; color: #313131; }
        .pi h2::after { content: ''; display: block; width: 56px; height: 5px; border-radius: 3px; background: #D70D17; margin-top: 14px; }
        .pi-notas { list-style: none; margin: 22px 0 0; padding: 0; display: flex; flex-direction: column; gap: 14px; }
        .pi-notas li { display: flex; gap: 12px; align-items: flex-start; font-size: clamp(16px,1.15vw,18px); line-height: 1.5; color: #4a4a4a; }
        .pi-notas svg { flex: 0 0 auto; width: 26px; height: 26px; padding: 5px; border-radius: 50%; background: rgba(215,13,23,.1); fill: none; stroke: #D70D17; stroke-width: 3; stroke-linecap: round; stroke-linejoin: round; margin-top: 1px; }
        .pi-form { background: #fff; border-radius: 24px; padding: clamp(18px,2.2vw,36px); box-shadow: 0 12px 34px rgba(0,0,0,.08); scroll-margin-top: 16px; }
        .pi-form-intro { margin: 14px 0 0; font-size: clamp(16px,1.2vw,19px); line-height: 1.55; color: #4a4a4a; max-width: 820px; }
        .pi-marco { position: relative; margin-top: 22px; border-radius: 16px; overflow: hidden; background: #fafafb; border: 1.5px solid #ececec; }
        .pi-iframe { position: absolute; inset: 0; width: 100%; height: 100%; border: 0; background: transparent; }
        .pi-cargando { position: absolute; inset: 0; display: flex; align-items: center; justify-content: center; gap: 12px; color: #6b6b6b; font-size: 16px; }
        .pi-giro { width: 22px; height: 22px; border-radius: 50%; border: 3px solid #ececec; border-top-color: #D70D17; animation: pi-gira 1s linear infinite; }
        @keyframes pi-gira { to { transform: rotate(360deg); } }
        .pi-abrir { display: inline-flex; align-items: center; gap: 8px; margin-top: 16px; font-size: 14.5px; font-weight: 700; color: #282323; text-decoration: none;
          border: 1.5px solid #dcdcdc; border-radius: 50px; padding: 9px 18px; transition: background .2s ease, color .2s ease, border-color .2s ease; }
        .pi-abrir:hover { background: #D70D17; color: #fff; border-color: #D70D17; }
        .pi-abrir:focus-visible { outline: 3px solid #D70D17; outline-offset: 2px; }
        .pi-abrir svg { width: 16px; height: 16px; fill: none; stroke: currentColor; stroke-width: 2.2; stroke-linecap: round; stroke-linejoin: round; }
        .pi-movil { margin-top: 22px; border: 1.5px solid #ececec; border-radius: 16px; background: #fafafb; padding: 24px 20px; display: flex; flex-direction: column; gap: 10px; text-align: center; }
        .pi-movil strong { font-size: 20px; color: #282323; line-height: 1.25; }
        .pi-movil span { font-size: 16px; line-height: 1.5; color: #4a4a4a; }
        .pi-movil .pi-btn { justify-content: center; align-self: stretch; margin-top: 8px; padding: 14px 20px; font-size: 17px; }
        .pi-movil .pi-btn:focus-visible { outline-color: #D70D17; }
        .pi-vacio { margin-top: 22px; border: 2px dashed #dcdcdc; border-radius: 16px; padding: clamp(28px,4vw,64px); text-align: center; display: flex; flex-direction: column; gap: 10px; color: #4a4a4a; }
        .pi-vacio strong { font-size: 22px; color: #282323; }
        .pi-vacio span { font-size: 16px; line-height: 1.5; max-width: 640px; margin: 0 auto; }
        .pi-pie { text-align: center; padding: 8px 16px 36px; font-size: 14px; color: #7a7a7a; }
        @media (max-width: 1000px) {
          .pi-grid { grid-template-columns: minmax(0, 1fr); }
          .pi-lateral { position: static; }
        }
        @media (max-width: 700px) {
          .pi-hero { min-height: 0; }
          .pi-btn { display: flex; justify-content: center; align-self: stretch; padding: 14px 20px; font-size: 17px; }
          .pi-cuerpo { padding-left: 12px; padding-right: 12px; }
          .pi-form, .pi-lateral { border-radius: 20px; }
        }
        @media (prefers-reduced-motion: reduce) { .pi-btn, .pi-abrir { transition: none; } .pi-btn:hover { transform: none; } .pi-giro { animation: none; } }
      </style>
      <div class="pi">
        <div class="pi-hero" style="background-image:url('${esc(fondo)}')">
          <div class="pi-hero-in">
            <img class="pi-logo" src="${logoBlanco}" alt="STEN Formwork Systems" />
            ${p.etiqueta ? `<p class="pi-etiqueta">${esc(p.etiqueta)}</p>` : ''}
            <h1 class="pi-titulo">${esc(titulo)}</h1>
            ${p.subtitulo ? `<p class="pi-sub">${esc(p.subtitulo)}</p>` : ''}
            ${boton ? ((forms && movil)
              ? `<a class="pi-btn" href="${esc(forms.abrir)}" target="_blank" rel="noopener noreferrer">${esc(boton)}${iconoExterno}</a>`
              : `<a class="pi-btn" href="#" data-ir="formulario">${esc(boton)}${iconoFlecha}</a>`) : ''}
          </div>
        </div>
        <div class="pi-cuerpo">
          <div class="pi-grid">
            ${hayLateral ? `<aside class="pi-lateral">
              <h2>${esc(p.notasTitulo !== undefined ? p.notasTitulo : 'Antes de empezar')}</h2>
              <ul class="pi-notas">${notas.map(t => `<li>${iconoCheck}<span>${esc(t)}</span></li>`).join('')}</ul>
            </aside>` : ''}
            <section class="pi-form" id="pi-formulario">
              ${formTitulo ? `<h2>${esc(formTitulo)}</h2>` : ''}
              ${p.formIntro ? `<p class="pi-form-intro">${esc(p.formIntro)}</p>` : ''}
              ${marcoFormulario}
            </section>
          </div>
        </div>
        ${pie ? `<div class="pi-pie">${esc(pie)}</div>` : ''}
      </div>
    `;

    const ir = this.domElement.querySelector('[data-ir="formulario"]') as HTMLElement | null;
    if (ir) {
      ir.addEventListener('click', (e: Event) => {
        e.preventDefault();
        const destino = this.domElement.querySelector('#pi-formulario') as HTMLElement | null;
        if (!destino) { return; }
        const reducir = !!(window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches);
        destino.scrollIntoView({ behavior: reducir ? 'auto' : 'smooth', block: 'start' });
      });
    }

    const marco = this.domElement.querySelector('.pi-iframe') as HTMLIFrameElement | null;
    if (marco) {
      marco.addEventListener('load', () => {
        const c = this.domElement.querySelector('.pi-cargando') as HTMLElement | null;
        if (c) { c.style.display = 'none'; }
      });
    }

    if (!this._mq && window.matchMedia) {
      this._mq = window.matchMedia('(max-width: 700px)');
      this._mqFn = () => {
        const ahora = !!(this._mq && this._mq.matches) && this.displayMode !== DisplayMode.Edit;
        if (ahora !== this._eraMovil) { this.render(); }
      };
      if (this._mq.addEventListener) { this._mq.addEventListener('change', this._mqFn); }
      else { const viejo = this._mq as unknown as { addListener?: (fn: () => void) => void }; if (viejo.addListener) { viejo.addListener(this._mqFn); } }
    }

    if (!this._ancho) {
      this._ancho = anchoCompleto(this.domElement, '.pi', () => this.displayMode);
    }
    this._ancho.actualizar();
  }

  protected onDispose(): void {
    if (this._mq && this._mqFn) {
      if (this._mq.removeEventListener) { this._mq.removeEventListener('change', this._mqFn); }
      else { const viejo = this._mq as unknown as { removeListener?: (fn: () => void) => void }; if (viejo.removeListener) { viejo.removeListener(this._mqFn); } }
    }
    this._mq = undefined; this._mqFn = undefined;
    if (this._ancho) { this._ancho.liberar(); this._ancho = undefined; }
    const estilo = document.getElementById(PortalItinerariosWebPart.ID_ESTILO);
    if (estilo && estilo.parentNode) { estilo.parentNode.removeChild(estilo); }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Portal de Itinerarios' },
          groups: [
            {
              groupName: 'Formulario',
              groupFields: [
                PropertyPaneTextField('urlFormulario', { label: 'Enlace del formulario de Forms (o código «Insertar»)', multiline: true, rows: 3 }),
                PropertyPaneSlider('alto', { label: 'Alto del formulario (px)', min: 600, max: 2400, step: 50, showValue: true }),
                PropertyPaneTextField('formTitulo', { label: 'Título sobre el formulario (vacío = ninguno)' }),
                PropertyPaneTextField('formIntro', { label: 'Texto bajo el título', multiline: true })
              ]
            },
            {
              groupName: 'Portada',
              groupFields: [
                PropertyPaneTextField('etiqueta', { label: 'Texto pequeño sobre el título' }),
                PropertyPaneTextField('titulo', { label: 'Título (vacío = nombre del sitio)' }),
                PropertyPaneTextField('subtitulo', { label: 'Subtítulo', multiline: true }),
                PropertyPaneTextField('textoBoton', { label: 'Texto del botón (vacío = sin botón)' }),
                PropertyPaneTextField('imagenFondo', { label: 'Foto de fondo (URL https, vacío = foto incluida)' })
              ]
            },
            {
              groupName: 'Antes de empezar',
              groupFields: [
                PropertyPaneTextField('notasTitulo', { label: 'Título de la tarjeta' }),
                PropertyPaneTextField('notas', { label: 'Puntos (una línea por punto; vacío = sin tarjeta)', multiline: true, rows: 6 }),
                PropertyPaneTextField('pie', { label: 'Texto del pie (vacío = ninguno)' })
              ]
            }
          ]
        }
      ]
    };
  }
}
