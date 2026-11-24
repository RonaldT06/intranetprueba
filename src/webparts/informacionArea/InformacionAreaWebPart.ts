import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { anchoCompleto, IAnchoCompleto } from '../../common/anchoCompleto';
import { esc, urlDeImagen } from '../../common/noticiasUtil';
import { irA } from '../../common/desplazar';

import fotoHero from '../portadaArea/assets/hero-obra.jpg';
import logoBlanco from '../areas/assets/logo-sten-blanco.png';

export interface IInformacionAreaWebPartProps {
  titulo: string;
  subtitulo: string;
  textoBotonDocs: string;
  textoBotonApps: string;
  imagenFondo: string;
  introTitulo: string;
  introTexto: string;
  equipoTitulo: string;
  equipoIntro: string;
  listaEquipo: string;
  ancla: string;
}

interface IPersona {
  Id: number;
  Title: string;
  Cargo?: string;
  Correo?: string;
  Telefono?: string;
  Foto?: unknown;
  Orden?: number;
}

const RE_CORREO = /^[^\s@<>"]+@[^\s@<>"]+\.[^\s@<>"]+$/;

export default class InformacionAreaWebPart extends BaseClientSideWebPart<IInformacionAreaWebPartProps> {

  // 👉 Primera sección de la página de un área (plantilla para todas las áreas): portada a ancho completo con botones que
  //    bajan a Documentos y Aplicaciones, la presentación del área (texto editable desde el panel) y el equipo con sus
  //    contactos (lista "EquipoArea" del sitio: Title = nombre, Cargo, Correo, Telefono, Foto opcional y Orden).
  //    Si una persona no tiene Foto, se usa su foto de Microsoft 365 a partir del correo.

  private _ancho: IAnchoCompleto | undefined;
  private _desplazar: (() => void) | undefined;
  private _clicOk = false;

  private _inicial(nombre: string): string {
    const p = (nombre || '?').trim().split(/\s+/);
    return ((p[0] || '?').charAt(0) + (p.length > 1 ? p[p.length - 1].charAt(0) : '')).toUpperCase();
  }

  private _urlSegura(url: string, porDefecto: string): string {
    const u = (url || '').trim();
    if (!u) { return porDefecto; }
    return (/^https?:\/\//i.test(u) || (u.charAt(0) === '/' && u.charAt(1) !== '/')) ? u : porDefecto;
  }

  public render(): void {
    const p = this.properties;
    const titulo = p.titulo || this.context.pageContext.web.title;
    const botonDocs = p.textoBotonDocs !== undefined ? p.textoBotonDocs : 'Ver documentos';
    const botonApps = p.textoBotonApps !== undefined ? p.textoBotonApps : 'Ver aplicaciones';
    const fondo = this._urlSegura(p.imagenFondo, fotoHero);
    const introTitulo = p.introTitulo !== undefined ? p.introTitulo : 'Presentación';
    const parrafos = (p.introTexto || '').split(/\n\s*\n|\n/).map(t => t.trim()).filter(t => t);
    const idRaiz = (p.ancla || 'informacion').replace(/[^a-z0-9_-]/gi, '') || 'informacion';
    const equipoTitulo = p.equipoTitulo !== undefined ? p.equipoTitulo : 'Equipo';

    this.domElement.innerHTML = `
      <style>
        .ia { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; position: relative; box-sizing: border-box; color: #313131; background: #F7F7F8; }
        .ia *, .ia *::before, .ia *::after { box-sizing: border-box; }
        .ia-hero { position: relative; overflow: hidden; color: #fff; background-color: #231f1f; background-size: cover; background-position: center 38%;
          min-height: clamp(460px, 38vw, 720px); display: flex; }
        .ia-hero::before { content: ''; position: absolute; inset: 0; background: linear-gradient(90deg, rgba(20,17,17,.93) 0%, rgba(20,17,17,.72) 46%, rgba(20,17,17,.25) 100%); }
        .ia-hero-in { position: relative; width: 100%; max-width: 1680px; margin: 0 auto; padding: clamp(36px,4vw,72px) clamp(16px,3vw,56px) clamp(48px,5vw,96px);
          display: flex; flex-direction: column; justify-content: center; }
        .ia-logo { height: 38px; width: auto; align-self: flex-start; margin-bottom: clamp(28px,4vw,64px); }
        .ia-titulo { margin: 0; font-size: clamp(38px, 5.6vw, 92px); line-height: 1.02; font-weight: 700; color: #fff; max-width: 1000px; letter-spacing: -.02em; overflow-wrap: anywhere; }
        .ia-sub { margin: 18px 0 0; font-size: clamp(18px, 1.7vw, 28px); line-height: 1.4; color: rgba(255,255,255,.92); max-width: 760px; }
        .ia-botones { display: flex; flex-wrap: wrap; gap: 14px; margin-top: clamp(24px,2.6vw,44px); }
        .ia-btn { display: inline-flex; align-items: center; gap: 10px; font: inherit; font-size: 19px; font-weight: 500; text-decoration: none; padding: 15px 44px; border-radius: 50px; cursor: pointer;
          transition: background .2s ease, color .2s ease, transform .2s ease, border-color .2s ease; }
        .ia-btn.rojo { background: #DA1F26; color: #fff; border: 1.5px solid #DA1F26; }
        .ia-btn.rojo:hover { background: #b50b13; border-color: #b50b13; transform: translateY(-2px); }
        .ia-btn.borde { background: transparent; color: #fff; border: 1.5px solid rgba(255,255,255,.75); }
        .ia-btn.borde:hover { background: #fff; color: #231f1f; transform: translateY(-2px); }
        .ia-btn:focus-visible { outline: 3px solid #fff; outline-offset: 3px; }
        .ia-btn svg { width: 18px; height: 18px; fill: none; stroke: currentColor; stroke-width: 2.2; stroke-linecap: round; stroke-linejoin: round; }

        .ia-cuerpo { max-width: 1680px; margin: 0 auto; padding: clamp(28px,3vw,52px) clamp(16px,3vw,56px) clamp(32px,3vw,56px); }
        .ia h2 { margin: 0; font-size: clamp(32px, 3.4vw, 56px); line-height: 1.08; font-weight: 700; letter-spacing: -.02em; color: #313131; }
        .ia h2::after { content: ''; display: block; width: 64px; height: 5px; border-radius: 3px; background: #D70D17; margin-top: 16px; }
        .ia-pres { background: #fff; border-radius: 20px; padding: clamp(26px,3.4vw,64px); display: grid; grid-template-columns: minmax(220px, 1fr) 2fr; gap: clamp(20px,4vw,72px); align-items: start; }
        .ia-pres p { margin: 0 0 16px; font-size: clamp(17px,1.35vw,22px); line-height: 1.65; color: #4a4a4a; max-width: 980px; }
        .ia-pres p:last-child { margin-bottom: 0; }
        .ia-equipo { margin-top: clamp(32px,3.4vw,64px); }
        .ia-equipo-intro { margin: 16px 0 0; font-size: clamp(16px,1.2vw,20px); color: #4a4a4a; line-height: 1.5; max-width: 760px; }
        .ia-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(min(100%, 300px), 1fr)); gap: 18px; margin-top: 28px; }
        .ia-pers { background: #fff; border: 1.5px solid #ececec; border-radius: 20px; padding: 24px; display: flex; flex-direction: column; gap: 14px; box-shadow: 0 1px 2px rgba(0,0,0,.04);
          transition: box-shadow .2s ease, transform .2s ease, border-color .2s ease; }
        .ia-pers:hover { box-shadow: 0 14px 30px rgba(0,0,0,.10); transform: translateY(-3px); border-color: #D70D17; }
        .ia-pers-cab { display: flex; align-items: center; gap: 16px; }
        .ia-avatar { position: relative; flex: 0 0 auto; width: 84px; height: 84px; border-radius: 50%; background: #D70D17; color: #fff; font-size: 28px; font-weight: 700; display: flex; align-items: center; justify-content: center;
          overflow: hidden; border: 3px solid #fff; box-shadow: 0 0 0 1.5px #ececec; }
        .ia-avatar img { position: absolute; inset: 0; width: 100%; height: 100%; object-fit: cover; }
        .ia-nombre { font-size: 20px; font-weight: 700; color: #282323; line-height: 1.2; overflow-wrap: anywhere; }
        .ia-cargo { margin-top: 4px; font-size: 14.5px; color: #4a4a4a; line-height: 1.35; }
        .ia-datos { display: flex; flex-direction: column; gap: 8px; font-size: 14.5px; }
        .ia-dato { display: flex; align-items: center; gap: 10px; color: #313131; text-decoration: none; min-width: 0; }
        .ia-dato span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
        .ia-dato svg { flex: 0 0 auto; width: 18px; height: 18px; fill: none; stroke: #D70D17; stroke-width: 2; stroke-linecap: round; stroke-linejoin: round; }
        a.ia-dato:hover { color: #D70D17; }
        a.ia-dato:focus-visible { outline: 3px solid #D70D17; outline-offset: 2px; border-radius: 6px; }
        .ia-chat { align-self: flex-start; display: inline-flex; align-items: center; gap: 8px; font-size: 13.5px; font-weight: 700; color: #282323; text-decoration: none; border: 1.5px solid #dcdcdc; border-radius: 50px; padding: 7px 16px; transition: background .2s ease, color .2s ease, border-color .2s ease; }
        .ia-chat:hover { background: #DA1F26; border-color: #DA1F26; color: #fff; }
        .ia-chat:focus-visible { outline: 3px solid #D70D17; outline-offset: 2px; }
        .ia-arriba { position: fixed; right: 22px; bottom: 64px; z-index: 900; width: 50px; height: 50px; border-radius: 50%; border: 0; background: #DA1F26; color: #fff; cursor: pointer; display: flex; align-items: center; justify-content: center;
          box-shadow: 0 8px 22px rgba(0,0,0,.28); opacity: 0; pointer-events: none; transform: translateY(10px); transition: opacity .25s ease, transform .25s ease, background .2s ease; }
        .ia-arriba.ver { opacity: 1; pointer-events: auto; transform: none; }
        .ia-arriba:hover { background: #b50b13; }
        .ia-arriba:focus-visible { outline: 3px solid #231f1f; outline-offset: 3px; }
        .ia-arriba svg { width: 22px; height: 22px; fill: none; stroke: #fff; stroke-width: 2.4; stroke-linecap: round; stroke-linejoin: round; }
        @media (max-width: 900px) { .ia-pres { grid-template-columns: 1fr; gap: 20px; } }
        @media (max-width: 700px) {
          .ia-hero { min-height: 0; }
          .ia-hero::before { background: linear-gradient(180deg, rgba(20,17,17,.9), rgba(20,17,17,.7)); }
          .ia-logo { height: 30px; }
          .ia-botones { flex-direction: column; }
          .ia-btn { justify-content: center; padding: 14px 20px; font-size: 17px; }
        }
        @media (prefers-reduced-motion: reduce) { .ia-btn, .ia-pers, .ia-chat, .ia-arriba { transition: none; } .ia-pers:hover, .ia-btn:hover { transform: none; } }
      </style>
      <div class="ia" id="${esc(idRaiz)}">
        <div class="ia-hero" style="background-image:url('${esc(fondo)}')">
          <div class="ia-hero-in">
            <img class="ia-logo" src="${esc(logoBlanco)}" alt="STEN" />
            <h1 class="ia-titulo">${esc(titulo)}</h1>
            ${p.subtitulo ? `<p class="ia-sub">${esc(p.subtitulo)}</p>` : ''}
            <div class="ia-botones">
              ${botonDocs ? `<a class="ia-btn rojo" href="#documentos" data-ir="documentos">${esc(botonDocs)}<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 5v14M6 13l6 6 6-6"/></svg></a>` : ''}
              ${botonApps ? `<a class="ia-btn borde" href="#aplicaciones" data-ir="aplicaciones">${esc(botonApps)}<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 5v14M6 13l6 6 6-6"/></svg></a>` : ''}
            </div>
          </div>
        </div>
        <div class="ia-cuerpo">
          ${(introTitulo || parrafos.length) ? `
          <div class="ia-pres">
            <div>${introTitulo ? `<h2>${esc(introTitulo)}</h2>` : ''}</div>
            <div>${parrafos.map(t => `<p>${esc(t)}</p>`).join('')}</div>
          </div>` : ''}
          <div class="ia-equipo" id="ia-equipo" hidden>
            ${equipoTitulo ? `<h2>${esc(equipoTitulo)}</h2>` : ''}
            ${p.equipoIntro ? `<p class="ia-equipo-intro">${esc(p.equipoIntro)}</p>` : ''}
            <div class="ia-grid" id="ia-grid"></div>
          </div>
        </div>
        <button type="button" class="ia-arriba" id="ia-arriba" aria-label="Volver arriba" title="Volver arriba"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 19V5M6 11l6-6 6 6"/></svg></button>
      </div>
    `;

    if (!this._clicOk) {
      this._clicOk = true;
      this.domElement.addEventListener('click', (e: Event) => {
        const t = e.target as HTMLElement | null;
        if (!t || !t.closest) { return; }
        const ir = t.closest('[data-ir]') as HTMLElement | null;
        if (ir) { e.preventDefault(); irA(ir.getAttribute('data-ir') || ''); return; }
        if (t.closest('#ia-arriba')) {
          const raiz = this.domElement.querySelector('.ia') as HTMLElement | null;
          if (raiz) { raiz.scrollIntoView({ behavior: 'smooth', block: 'start' }); }
        }
      });
      // Si una foto del equipo no existe, se muestran las iniciales
      this.domElement.addEventListener('error', (e: Event) => {
        const img = e.target as HTMLElement | null;
        if (img && img.tagName === 'IMG' && img.parentElement && img.parentElement.classList.contains('ia-avatar')) { img.style.display = 'none'; }
      }, true);
    }

    // Botón "volver arriba": aparece al bajar un poco (en cualquier contenedor con scroll de la página)
    if (!this._desplazar) {
      this._desplazar = (): void => {
        const b = this.domElement.querySelector('#ia-arriba') as HTMLElement | null;
        const raiz = this.domElement.querySelector('.ia') as HTMLElement | null;
        if (!b || !raiz) { return; }
        const ver = this.displayMode !== DisplayMode.Edit && raiz.getBoundingClientRect().top < -(window.innerHeight * 0.6);
        b.classList.toggle('ver', ver);
      };
      document.addEventListener('scroll', this._desplazar, true);
    }

    if (!this._ancho) { this._ancho = anchoCompleto(this.domElement, '.ia', () => this.displayMode); }
    this._ancho.actualizar();

    this._cargarEquipo();
  }

  protected onDispose(): void {
    if (this._desplazar) { document.removeEventListener('scroll', this._desplazar, true); this._desplazar = undefined; }
    if (this._ancho) { this._ancho.liberar(); this._ancho = undefined; }
  }

  // ---------- equipo ----------
  private _get<T>(endpoint: string): Promise<T> {
    return this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1)
      .then((r: SPHttpClientResponse) => {
        if (!r.ok) { throw new Error(`${r.status} ${r.statusText}`); }
        return r.json();
      });
  }

  private _fetchEquipo(conCampos: boolean): Promise<IPersona[]> {
    const lista = (this.properties.listaEquipo || 'EquipoArea').replace(/'/g, "''");
    const campos = ['Id', 'Title'];
    if (conCampos) { campos.push('Cargo', 'Correo', 'Telefono', 'Foto', 'Orden'); }
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(lista)}')/items?$select=${campos.join(',')}&$top=200`;
    return this._get<{ value: IPersona[] }>(endpoint).then(d => d.value);
  }

  private _cargarEquipo(): void {
    // listaEquipo = «-»: el equipo lo muestra otro bloque (webpart «Equipo del área», desde el AD); aquí no se muestra nada.
    if ((this.properties.listaEquipo || '').trim() === '-') { return; }
    this._fetchEquipo(true).catch(() => this._fetchEquipo(false)).then(personas => {
      const caja = this.domElement.querySelector('#ia-grid') as HTMLElement | null;
      const bloque = this.domElement.querySelector('#ia-equipo') as HTMLElement | null;
      if (!caja || !bloque) { return; }
      if (!personas.length) { bloque.hidden = true; if (this._ancho) { this._ancho.actualizar(); } return; }
      personas.sort((a, b) => {
        const oa = typeof a.Orden === 'number' ? a.Orden : 9999;
        const ob = typeof b.Orden === 'number' ? b.Orden : 9999;
        return oa !== ob ? oa - ob : String(a.Title).localeCompare(String(b.Title), 'es');
      });
      caja.innerHTML = personas.map(x => this._tarjetaPersona(x)).join('');
      bloque.hidden = false;
      if (this._ancho) { this._ancho.actualizar(); }
    }).catch(() => {
      const bloque = this.domElement.querySelector('#ia-equipo') as HTMLElement | null;
      if (bloque) { bloque.hidden = true; }   // la lista aún no existe: no se muestra el bloque
    });
  }

  private _tarjetaPersona(x: IPersona): string {
    const correo = (x.Correo || '').trim();
    const correoOk = RE_CORREO.test(correo);
    const tel = (x.Telefono || '').trim();
    const telNum = tel.replace(/[^\d+]/g, '');
    const foto = this._urlSegura(urlDeImagen(x.Foto), '') ||
      (correoOk ? `${this.context.pageContext.web.absoluteUrl}/_layouts/15/userphoto.aspx?size=L&accountname=${encodeURIComponent(correo)}` : '');
    const icoCorreo = '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 7l9 6 9-6"/></svg>';
    const icoTel = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 4h4l2 5-2.5 1.5a11 11 0 0 0 5 5L15 13l5 2v4a2 2 0 0 1-2 2A16 16 0 0 1 3 6a2 2 0 0 1 2-2z"/></svg>';
    const icoChat = '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 12a8 8 0 0 1-11.5 7.2L4 21l1.8-5.5A8 8 0 1 1 21 12z"/></svg>';
    return `<article class="ia-pers">
      <div class="ia-pers-cab">
        <span class="ia-avatar" aria-hidden="true">${esc(this._inicial(x.Title))}${foto ? `<img src="${esc(foto)}" alt="" loading="lazy" />` : ''}</span>
        <div><div class="ia-nombre">${esc(x.Title)}</div>${x.Cargo ? `<div class="ia-cargo">${esc(x.Cargo)}</div>` : ''}</div>
      </div>
      <div class="ia-datos">
        ${correoOk ? `<a class="ia-dato" href="mailto:${esc(correo)}">${icoCorreo}<span>${esc(correo)}</span></a>` : ''}
        ${tel && telNum ? `<a class="ia-dato" href="tel:${esc(telNum)}">${icoTel}<span>${esc(tel)}</span></a>` : ''}
      </div>
      ${correoOk ? `<a class="ia-chat" href="https://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(correo)}" target="_blank" rel="noopener noreferrer">${icoChat}Chatear en Teams</a>` : ''}
    </article>`;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Información del área' },
          groups: [
            {
              groupName: 'Portada',
              groupFields: [
                PropertyPaneTextField('titulo', { label: 'Título (vacío = nombre del sitio)' }),
                PropertyPaneTextField('subtitulo', { label: 'Subtítulo', multiline: true }),
                PropertyPaneTextField('textoBotonDocs', { label: 'Botón Documentos (vacío = sin botón)' }),
                PropertyPaneTextField('textoBotonApps', { label: 'Botón Aplicaciones (vacío = sin botón)' }),
                PropertyPaneTextField('imagenFondo', { label: 'Foto de fondo (URL, vacío = foto incluida)' })
              ]
            },
            {
              groupName: 'Presentación',
              groupFields: [
                PropertyPaneTextField('introTitulo', { label: 'Título de la presentación' }),
                PropertyPaneTextField('introTexto', { label: 'Texto (una línea en blanco separa párrafos)', multiline: true, rows: 8 })
              ]
            },
            {
              groupName: 'Equipo',
              groupFields: [
                PropertyPaneTextField('equipoTitulo', { label: 'Título del equipo (vacío = sin título)' }),
                PropertyPaneTextField('equipoIntro', { label: 'Texto bajo el título del equipo', multiline: true }),
                PropertyPaneTextField('listaEquipo', { label: 'Nombre de la lista del equipo' })
              ]
            }
          ]
        }
      ]
    };
  }
}
