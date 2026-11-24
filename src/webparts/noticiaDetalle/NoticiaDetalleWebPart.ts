import { Version } from '@microsoft/sp-core-library';
import { anchoCompleto, IAnchoCompleto } from '../../common/anchoCompleto';
import { esc, urlDeImagen, tituloHtml, tituloPlano, etiquetasDe, fechaTexto, ESTILO_COMUN } from '../../common/noticiasUtil';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export interface INoticiaDetalleWebPartProps {
  nombreLista: string;
  urlPaginaNoticias: string;
  columnaImagen: string;
  columnaCategoria: string;
  columnaContenido: string;
}

interface INoticiaDetalle {
  Id: number;
  Title: string;
  Resumen?: string;
  Created: string;
  Etiquetas?: string;
  [key: string]: unknown;
}

export default class NoticiaDetalleWebPart extends BaseClientSideWebPart<INoticiaDetalleWebPartProps> {

  // 👉 Esta página se abre desde las tarjetas del webpart Noticias:
  //    /sites/Intranet/SitePages/Noticia.aspx?n=<Id del elemento en la lista Noticias>  (SharePoint reserva ?id= para el Id de la página)
  //    Estructura igual a las noticias de stenformwork.com: título grande centrado (palabras *resaltadas* en rojo),
  //    foto a todo el ancho, texto en columna centrada, etiquetas y "Más noticias" al final.
  //    El texto largo va en la columna "Contenido" (texto enriquecido) de la lista.

  private _ancho: IAnchoCompleto | undefined;

  // El contenido es texto enriquecido escrito por el equipo; aun así se limpia (sin scripts,
  // sin manejadores onclick/onerror ni enlaces javascript:) antes de mostrarlo.
  private _limpiarHtml(html: string): string {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    const peligrosos = doc.querySelectorAll('script,style,iframe,object,embed,link,meta,form');
    for (let i = 0; i < peligrosos.length; i++) {
      const nodo = peligrosos[i];
      if (nodo.parentNode) { nodo.parentNode.removeChild(nodo); }
    }
    const todos = doc.body.querySelectorAll('*');
    for (let i = 0; i < todos.length; i++) {
      const el = todos[i];
      for (let j = el.attributes.length - 1; j >= 0; j--) {
        const nombre = el.attributes[j].name.toLowerCase();
        const valor = el.attributes[j].value.toLowerCase().replace(/\s/g, '');
        if (nombre.indexOf('on') === 0 || valor.indexOf('javascript:') === 0) {
          el.removeAttribute(el.attributes[j].name);
        }
      }
    }
    return doc.body.innerHTML;
  }

  public render(): void {
    this.domElement.innerHTML = `
      <style>
        ${ESTILO_COMUN}
        .nd { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; color: #313131; padding: 0 0 80px; box-sizing: border-box; }
        .nd-col { max-width: 950px; margin: 0 auto; padding: 0 20px; box-sizing: border-box; }
        .nd-cab { text-align: center; padding-top: clamp(28px, 4vw, 56px); padding-bottom: clamp(24px, 3.5vw, 48px); }
        .nd-volver-top { display: inline-block; margin-bottom: 22px; color: #767171; font-size: 15px; text-decoration: none; }
        .nd-volver-top:hover { color: #D70D17; }
        .nd-eyebrow { display: block; margin-bottom: 14px; font-size: 16px; font-weight: 500; letter-spacing: .04em; text-transform: uppercase; color: #767171; }
        .nd h1 { margin: 0; font-size: clamp(34px, 5.2vw, 75px); line-height: 1.05; font-weight: 500; letter-spacing: -.015em; color: #313131; }
        .nd-resumen { margin: 22px auto 0; max-width: 780px; font-size: clamp(18px, 1.7vw, 24px); line-height: 1.45; color: #4a4a4a; }
        .nd-foto { display: block; width: 100%; height: clamp(240px, 42vw, 771px); background-color: #282323; background-size: cover; background-position: center; }
        .nd-cuerpo { padding-top: clamp(32px, 4vw, 56px); font-size: 19px; line-height: 1.65; color: #313131; }
        .nd-cuerpo > :first-child { margin-top: 0; }
        .nd-cuerpo h2, .nd-cuerpo h3 { font-weight: 500; line-height: 1.15; color: #313131; margin: 1.6em 0 .5em; }
        .nd-cuerpo h2 { font-size: clamp(26px, 3vw, 40px); }
        .nd-cuerpo h3 { font-size: clamp(22px, 2.2vw, 28px); }
        .nd-cuerpo img { max-width: 100%; height: auto; border-radius: 15px; }
        .nd-cuerpo a { color: #D70D17; }
        .nd-cuerpo blockquote { margin: 1.4em 0; padding-left: 20px; border-left: 4px solid #D70D17; font-size: 1.1em; }
        .nd-pie { padding-top: 36px; display: flex; flex-direction: column; align-items: flex-start; gap: 28px; }
        .nd-volver { display: inline-block; padding: 14px 36px; border-radius: 50px; background: #DA1F26; color: #ffffff; font-size: 16px; font-weight: 700; text-decoration: none; transition: background .2s ease; }
        .nd-volver:hover { background: #b30b13; }
        .nd-cargando, .nd-error { text-align: center; color: #767171; font-size: 15px; padding: 60px 20px; }

        .nd-mas { max-width: 1680px; margin: 72px auto 0; padding: 0 clamp(16px, 3vw, 56px); box-sizing: border-box; }
        .nd-mas h2 { margin: 0 0 24px; font-size: clamp(28px, 3vw, 44px); font-weight: 500; color: #313131; }
        .nd-mas-grid { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 20px; }
        .nd-rel { display: block; background: #ffffff; border-radius: 15px; overflow: hidden; text-decoration: none; color: #313131; transition: transform .25s ease, box-shadow .25s ease; }
        .nd-rel:hover { transform: translateY(-4px); box-shadow: 0 14px 30px rgba(0,0,0,.12); }
        .nd-rel-marco { display: block; overflow: hidden; }
        .nd-rel-img { display: block; height: 216px; background-color: #282323; background-image: linear-gradient(135deg, #282323 0%, #D70D17 140%); background-size: cover; background-position: center; transition: transform .5s ease; }
        .nd-rel:hover .nd-rel-img { transform: scale(1.04); }
        .nd-rel-cuerpo { display: flex; flex-direction: column; align-items: flex-start; gap: 10px; padding: 24px 26px 26px; }
        .nd-rel-meta { font-size: 13px; letter-spacing: .03em; text-transform: uppercase; color: #767171; }
        .nd-rel h3 { margin: 0; font-size: 22px; line-height: 1.2; font-weight: 500; }
        .nd-rel p { margin: 0; font-size: 15px; line-height: 1.45; display: -webkit-box; -webkit-line-clamp: 3; -webkit-box-orient: vertical; overflow: hidden; }
        .nd-rel-mas { font-size: 16px; font-weight: 500; color: #D70D17; }
        @media (max-width: 1000px) { .nd-mas-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
        @media (max-width: 640px) {
          .nd-cuerpo { font-size: 17px; }
          .nd-mas-grid { grid-template-columns: minmax(0, 1fr); }
        }
      </style>
      <div class="nd">
        <div id="nd-cuerpo"><p class="nd-cargando">Cargando noticia...</p></div>
      </div>
    `;

    if (!this._ancho) { this._ancho = anchoCompleto(this.domElement, '.nd', () => this.displayMode); }
    this._ancho.actualizar();

    this._cargar();
  }

  protected onDispose(): void {
    if (this._ancho) { this._ancho.liberar(); this._ancho = undefined; }
  }

  private _leerId(): number {
    const m = /[?&]n=(\d+)/.exec(window.location.search);
    return m ? parseInt(m[1], 10) : 0;
  }

  private _fetchItem(id: number, nivel: number): Promise<INoticiaDetalle> {
    const listName = this.properties.nombreLista || 'Noticias';
    const campos: string[] = ['Id', 'Title', 'Resumen', 'Created'];
    if (nivel <= 1) {
      campos.push(this.properties.columnaImagen || 'Imagen');
      campos.push(this.properties.columnaCategoria || 'Categoria');
      campos.push(this.properties.columnaContenido || 'Contenido');
    }
    if (nivel === 0) { campos.push('Etiquetas'); }
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${listName}')/items(${id})`
      + `?$select=${campos.join(',')}`;

    return this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        if (!response.ok) {
          throw new Error(`${response.status} ${response.statusText}`);
        }
        return response.json();
      });
  }

  private _cargar(): void {
    const cuerpo = this.domElement.querySelector('#nd-cuerpo') as HTMLDivElement | null;
    if (!cuerpo) { return; }

    const id = this._leerId();
    if (!id) {
      cuerpo.innerHTML = `<p class="nd-error">No se indicó qué noticia mostrar. Vuelve a Noticias y elige una.</p>`;
      return;
    }

    this._fetchItem(id, 0)
      .catch(() => this._fetchItem(id, 1))
      .catch(() => this._fetchItem(id, 2))
      .then((item: INoticiaDetalle) => {
        this._pintar(item);
        this._cargarRelacionadas(id);
      })
      .catch((error) => {
        cuerpo.innerHTML = `<p class="nd-error">No se pudo cargar esta noticia. Puede que ya no exista.</p>`;
        console.error('Error cargando la noticia:', error);
      });
  }

  private _pintar(item: INoticiaDetalle): void {
    const cuerpo = this.domElement.querySelector('#nd-cuerpo') as HTMLDivElement | null;
    if (!cuerpo) { return; }

    const campoImg = this.properties.columnaImagen || 'Imagen';
    const campoCat = this.properties.columnaCategoria || 'Categoria';
    const campoCont = this.properties.columnaContenido || 'Contenido';
    const urlVolver = this.properties.urlPaginaNoticias || '/sites/Intranet/SitePages/Noticias.aspx';

    const imagenUrl = urlDeImagen(item[campoImg]);
    const categoria = item[campoCat] ? String(item[campoCat]) : '';
    const contenido = item[campoCont] ? this._limpiarHtml(String(item[campoCont])) : '';
    const etiquetas = etiquetasDe(item.Etiquetas);
    const meta = [categoria, fechaTexto(item.Created)].filter(x => !!x).map(x => esc(x)).join(' · ');

    document.title = tituloPlano(item.Title);

    cuerpo.innerHTML = `
      <header class="nd-col nd-cab">
        <a class="nd-volver-top" href="${esc(urlVolver)}">‹ Noticias</a>
        <span class="nd-eyebrow">${meta}</span>
        <h1>${tituloHtml(item.Title)}</h1>
        ${item.Resumen ? `<p class="nd-resumen">${esc(item.Resumen)}</p>` : ''}
      </header>
      ${imagenUrl ? `<div class="nd-foto" style="background-image:url('${esc(imagenUrl)}')" role="img" aria-label="${esc(tituloPlano(item.Title))}"></div>` : ''}
      <div class="nd-col">
        ${contenido ? `<div class="nd-cuerpo">${contenido}</div>` : ''}
        <div class="nd-pie">
          ${etiquetas.length ? `<div class="pildoras">${etiquetas.map(t => `<span class="pildora">${esc(t)}</span>`).join('')}</div>` : ''}
          <a class="nd-volver" href="${esc(urlVolver)}">← Volver a Noticias</a>
        </div>
      </div>
      <div id="nd-relacionadas"></div>
    `;
    if (this._ancho) { this._ancho.actualizar(); }
  }

  // "Más noticias": las 3 más recientes distintas de la que se está leyendo.
  private _cargarRelacionadas(idActual: number): void {
    const listName = this.properties.nombreLista || 'Noticias';
    const campoImg = this.properties.columnaImagen || 'Imagen';
    const campoCat = this.properties.columnaCategoria || 'Categoria';

    const pedir = (conCampos: boolean): Promise<INoticiaDetalle[]> => {
      const campos = ['Id', 'Title', 'Resumen', 'Created'].concat(conCampos ? [campoImg, campoCat] : []);
      const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${listName}')/items`
        + `?$select=${campos.join(',')}&$orderby=Created desc&$top=6`;
      return this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1)
        .then((r: SPHttpClientResponse) => {
          if (!r.ok) { throw new Error(`${r.status} ${r.statusText}`); }
          return r.json();
        })
        .then((d: { value: INoticiaDetalle[] }) => d.value);
    };

    pedir(true).catch(() => pedir(false)).then((items: INoticiaDetalle[]) => {
      const otras = (items || []).filter(i => i.Id !== idActual).slice(0, 3);
      const cont = this.domElement.querySelector('#nd-relacionadas') as HTMLDivElement | null;
      if (!cont || otras.length === 0) { return; }
      const base = window.location.pathname;
      cont.innerHTML = `
        <section class="nd-mas">
          <h2>Más noticias</h2>
          <div class="nd-mas-grid">
            ${otras.map((n: INoticiaDetalle) => {
              const cat = n[campoCat] ? String(n[campoCat]) : '';
              const img = urlDeImagen(n[campoImg]);
              const meta = [cat, fechaTexto(n.Created)].filter(x => !!x).map(x => esc(x)).join(' · ');
              return `
                <a class="nd-rel" href="${esc(base)}?n=${n.Id}">
                  <span class="nd-rel-marco"><span class="nd-rel-img" style="${img ? `background-image:url('${esc(img)}')` : ''}"></span></span>
                  <span class="nd-rel-cuerpo">
                    <span class="nd-rel-meta">${meta}</span>
                    <h3>${tituloHtml(n.Title)}</h3>
                    ${n.Resumen ? `<p>${esc(n.Resumen)}</p>` : ''}
                    <span class="nd-rel-mas">Ver noticia ›</span>
                  </span>
                </a>`;
            }).join('')}
          </div>
        </section>`;
      if (this._ancho) { this._ancho.actualizar(); }
    }).catch((e) => { console.error('Error cargando más noticias:', e); });
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Configuración de la noticia' },
          groups: [
            {
              groupName: 'General',
              groupFields: [
                PropertyPaneTextField('nombreLista', { label: 'Nombre de la lista de SharePoint' }),
                PropertyPaneTextField('urlPaginaNoticias', { label: 'URL de la página de Noticias (botón volver)' }),
                PropertyPaneTextField('columnaImagen', { label: 'Columna de imagen (por defecto "Imagen")' }),
                PropertyPaneTextField('columnaCategoria', { label: 'Columna de categoría (por defecto "Categoria")' }),
                PropertyPaneTextField('columnaContenido', { label: 'Columna del texto completo (por defecto "Contenido")' })
              ]
            }
          ]
        }
      ]
    };
  }
}
