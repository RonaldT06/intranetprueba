import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { SPHttpClient, SPHttpClientResponse, MSGraphClientV3 } from '@microsoft/sp-http';
import { anchoCompleto, IAnchoCompleto } from '../../common/anchoCompleto';
import { paisDe, banderaSvg, IPais } from '../../common/paises';
import { FUNCIONES } from '../../common/funciones';

export interface IDirectorioCompletoWebPartProps {
  titulo: string;
  textoIntro: string;
  dominios: string;
  urlOrganigrama: string;
}

interface IPersona {
  nombre: string;
  email: string;
  cargo: string;
  departamento: string;
  telefono: string;
  pais?: IPais;
  clave?: string;          // UPN (UserName de la búsqueda): el correo puede no coincidir con el UPN en Graph
  telGraph?: boolean;      // ya se consultó el celular en Graph
}

interface ISearchCell { Key: string; Value: string; }
interface ISearchRow { Cells: ISearchCell[]; }
interface ISearchResponse {
  PrimaryQueryResult?: {
    RelevantResults?: {
      TotalRows?: number;
      Table?: { Rows?: ISearchRow[] };
    };
  };
}

const PAGINA = 48;
const TODOS = '';

// Los perfiles de Microsoft 365 traen el departamento escrito de varias formas (y en varios idiomas).
// Aquí se unifican las variantes conocidas para que el filtro no muestre el mismo departamento repetido.
const DEPARTAMENTOS: Array<{ nombre: string; variantes: string[] }> = [
  { nombre: 'Logística y Almacén', variantes: ['logistica y almacen', 'almacen y logistica', 'logistica e armazem', 'logistics and warehouse', 'logistica'] },
  { nombre: 'Comercial', variantes: ['comercial', 'commercial', 'handlowy'] },
  { nombre: 'Compras y Producción', variantes: ['compras-produccion', 'compras & produccion', 'compras produccion', 'compras y produccion'] },
  { nombre: 'Recursos Humanos', variantes: ['rrhh', 'recursos humanos'] },
  { nombre: 'I + D', variantes: ['i+d', 'i + d', 'i+d+i'] },
  { nombre: 'Financiero', variantes: ['financiero', 'finanzas'] }
];

const COLORES = ['#D70D17', '#282323', '#8a1218', '#5b5555', '#b50b13'];

export default class DirectorioCompletoWebPart extends BaseClientSideWebPart<IDirectorioCompletoWebPartProps> {

  // 👉 Directorio completo: lee las personas de la búsqueda de SharePoint (perfil de Microsoft 365), sin lista propia.
  //    Se muestran solo cuentas con correo de la empresa (propiedad "dominios") y con cargo o departamento
  //    (así quedan fuera invitados externos, buzones compartidos y cuentas de servicio).
  //    La foto real se pide a Microsoft Graph solo para las tarjetas visibles (necesita el permiso User.Read.All aprobado).

  private _personas: IPersona[] = [];
  private _departamentos: Array<{ nombre: string; n: number }> = [];
  private _consulta = '';
  private _depto = TODOS;
  private _visibles = PAGINA;
  private _fotos: { [email: string]: string } = {};
  private _sinFoto: { [email: string]: boolean } = {};
  private _contactoPedido: { [email: string]: boolean } = {};
  private _graph: Promise<MSGraphClientV3> | undefined;
  private _timeout: number | undefined;
  private _ancho: IAnchoCompleto | undefined;

  private _esc(valor: unknown): string {
    const texto: string = (valor === undefined || valor === null) ? '' : String(valor);
    return texto
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  private _norm(t: string): string {
    return (t || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').trim();
  }

  private _depNormalizado(crudo: string): string {
    const limpio = (crudo || '').replace(/\s+/g, ' ').trim();
    if (!limpio) { return ''; }
    const n = this._norm(limpio);
    for (let i = 0; i < DEPARTAMENTOS.length; i++) {
      if (DEPARTAMENTOS[i].variantes.indexOf(n) !== -1) { return DEPARTAMENTOS[i].nombre; }
    }
    return limpio;
  }

  private _dominiosPermitidos(): string[] {
    return (this.properties.dominios || 'stenformwork.com,sten.es,stencolombia.com,sten.mx')
      .split(/[,;\s]+/).map(d => d.trim().toLowerCase().replace(/^@/, '')).filter(Boolean);
  }

  private _emailValido(e: string): boolean {
    return /^[^\s@<>"']+@[^\s@<>"']+$/.test(e);
  }

  private _pareceNombreDePersona(nombre: string): boolean {
    const n = this._norm(nombre);
    if (n.split(/\s+/).length < 2) { return false; }
    if (/[0-9_@]/.test(n)) { return false; }
    return !/\b(sten|formwork|systems|dpto|dep|departamento|licen[cs]es?|licence|power|bi|alertas?|canal|certific\w*|correo|empleo|admin\w*|test|usuario|buzon|soporte|info|proyectos?|montajes?|almacen|marketing|comercial|compras|cobros|logistica|calidad|rrhh|recursos|citrix|tekla|antiguo|incidencias?|incidents?|nominas?|oval|juntas?|facturacion|contabilidad|contacto|call|conferences?|prueba|pruebas|servicio|operadores?|proteccion|videoconferencia|dropbox|docuware|ricoh|gestion|atencion|reservas?|sugerencias?|denuncias?|noreply|no-reply|portes|industrializacion|organizacion|finanzas|gp|starlink|factura|notificaciones|peticiones|recepcion|estructuracion|transformacion|operaciones|comite|preliminar|configuracion|sistemas|encofrados)\b/.test(n);
  }

  private _iniciales(nombre: string): string {
    return nombre.split(/\s+/).filter(Boolean).slice(0, 2).map(p => p.charAt(0).toUpperCase()).join('');
  }

  private _color(nombre: string): string {
    let h = 0;
    for (let i = 0; i < nombre.length; i++) { h = (h * 31 + nombre.charCodeAt(i)) % 997; }
    return COLORES[h % COLORES.length];
  }

  // Número para el enlace tel: (toma solo el primer número si vienen varios, ej. "699504036 // 3778")
  private _telHref(tel: string): string {
    const primero = (tel || '').split(/\/\/|;|,/)[0];
    const limpio = primero.replace(/[^\d+]/g, '');
    return limpio.length >= 3 ? 'tel:' + limpio : '';
  }

  public render(): void {
    const titulo = this.properties.titulo || 'Directorio';
    const intro = this.properties.textoIntro || '';

    this.domElement.innerHTML = `
      <style>
        .dir { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; color: #282323; box-sizing: border-box; padding-bottom: 56px; }

        /* Cabecera oscura a todo el ancho, con resplandor rojo y trama tipo plano */
        .dir-hero { position: relative; overflow: hidden; color: #fff; padding: 64px 40px 112px;
          background:
            radial-gradient(900px 420px at 88% -10%, rgba(215,13,23,.55), transparent 62%),
            radial-gradient(700px 360px at -5% 110%, rgba(215,13,23,.22), transparent 60%),
            linear-gradient(135deg, #2b2626 0%, #171414 100%); }
        .dir-hero::before { content: ''; position: absolute; inset: 0; pointer-events: none; opacity: .5;
          background-image: linear-gradient(rgba(255,255,255,.05) 1px, transparent 1px), linear-gradient(90deg, rgba(255,255,255,.05) 1px, transparent 1px);
          background-size: 44px 44px; -webkit-mask-image: linear-gradient(180deg, #000 0%, transparent 85%); mask-image: linear-gradient(180deg, #000 0%, transparent 85%); }
        .dir-hero-in { position: relative; max-width: 1680px; margin: 0 auto; }
        .dir-eyebrow { display: inline-block; font-size: 13px; font-weight: 700; letter-spacing: .14em; text-transform: uppercase; color: #fff; background: #D70D17; border-radius: 50px; padding: 6px 16px; }
        .dir h2 { margin: 16px 0 0; font-size: clamp(38px, 4.6vw, 68px); line-height: 1.04; font-weight: 700; letter-spacing: -.02em; color: #fff; }
        .dir-intro { margin: 14px 0 0; font-size: clamp(16px, 1.3vw, 20px); color: rgba(255,255,255,.82); line-height: 1.55; max-width: 820px; }
        .dir-barra { display: flex; flex-wrap: wrap; gap: 14px; margin-top: 30px; align-items: center; max-width: 980px; }
        .dir-buscar { flex: 1 1 340px; min-width: 0; box-sizing: border-box; height: 58px; padding: 0 26px; font-size: 17px; font-family: inherit; color: #282323; border: 2px solid transparent; border-radius: 50px; background: #fff; box-shadow: 0 10px 28px rgba(0,0,0,.28); }
        .dir-depto { flex: 0 1 300px; box-sizing: border-box; height: 58px; padding: 0 22px; font-size: 16px; font-family: inherit; border: 2px solid transparent; border-radius: 50px; background: #fff; color: #282323; box-shadow: 0 10px 28px rgba(0,0,0,.28); }
        .dir-buscar:focus, .dir-depto:focus { outline: none; border-color: #DA1F26; }
        .dir-cuenta { margin: 16px 0 0; font-size: 14px; font-weight: 700; color: rgba(255,255,255,.7); letter-spacing: .02em; }

        /* Tarjetas: suben sobre la cabecera */
        .dir-cuerpo { position: relative; max-width: 1680px; margin: -64px auto 0; padding: 0 40px; }
        .dir-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(280px, 1fr)); gap: 24px; }
        .dir-card { display: flex; flex-direction: column; background: #fff; border-radius: 24px; overflow: hidden; box-shadow: 0 6px 22px rgba(0,0,0,.08); transition: box-shadow .25s ease, transform .25s ease; }
        .dir-card:hover { box-shadow: 0 18px 40px rgba(0,0,0,.18); transform: translateY(-5px); }
        .dir-banda { position: relative; height: 78px; flex: 0 0 auto; transition: filter .25s ease;
          background: radial-gradient(220px 110px at 90% -20%, rgba(215,13,23,.9), transparent 70%), linear-gradient(135deg, #3a3434, #1d1a1a); }
        .dir-card:hover .dir-banda { filter: saturate(1.4) brightness(1.1); }
        .dir-pais { position: absolute; top: 14px; left: 14px; display: inline-flex; align-items: center; gap: 8px; max-width: calc(50% - 58px); padding: 5px 12px 5px 6px; font-size: 12px; font-weight: 700; letter-spacing: .02em; color: #fff; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; background: rgba(255,255,255,.16); border: 1px solid rgba(255,255,255,.3); border-radius: 50px; -webkit-backdrop-filter: blur(4px); backdrop-filter: blur(4px); }
        .dir-bandera { width: 26px; height: 17px; flex: 0 0 auto; border-radius: 3px; box-shadow: 0 0 0 1px rgba(0,0,0,.25), 0 1px 3px rgba(0,0,0,.35); }
        .dir-av { display: flex; align-items: center; justify-content: center; flex: 0 0 auto; width: 96px; height: 96px; margin: -48px auto 0; border-radius: 50%; border: 4px solid #fff; box-sizing: border-box; object-fit: cover; color: #fff; font-weight: 700; font-size: 31px; background: #D70D17; box-shadow: 0 6px 16px rgba(0,0,0,.2); position: relative; }
        .dir-info { flex: 1; display: flex; flex-direction: column; align-items: center; text-align: center; padding: 14px 18px 22px; min-width: 0; }
        .dir-nombre { font-size: 18px; font-weight: 700; color: #282323; line-height: 1.2; overflow-wrap: anywhere; }
        .dir-cargo { font-size: 14px; color: #4a4a4a; margin-top: 5px; line-height: 1.4; }
        .dir-dep { display: inline-block; margin-top: 10px; font-size: 12px; font-weight: 700; color: #D70D17; background: rgba(215,13,23,.08); border-radius: 50px; padding: 4px 13px; }
        .dir-contacto { display: flex; flex-wrap: wrap; justify-content: center; gap: 8px; margin-top: auto; padding-top: 18px; width: 100%; }
        .dir-contacto a { display: inline-flex; align-items: center; justify-content: center; gap: 6px; height: 36px; box-sizing: border-box; font-size: 13px; font-weight: 700; color: #282323; text-decoration: none; border: 1.5px solid #dcdcdc; border-radius: 50px; padding: 0 14px; transition: background .2s ease, color .2s ease, border-color .2s ease; }
        .dir-contacto a:hover { border-color: #D70D17; color: #D70D17; }
        .dir-contacto a.dir-primario { background: #DA1F26; border-color: #DA1F26; color: #fff; }
        .dir-contacto a.dir-primario:hover { background: #b30b13; border-color: #b30b13; color: #fff; }
        .dir-contacto a:focus-visible, .dir-mas:focus-visible { outline: 3px solid #D70D17; outline-offset: 2px; }
        .dir-contacto svg { width: 15px; height: 15px; flex: 0 0 auto; fill: none; stroke: currentColor; stroke-width: 2; stroke-linecap: round; stroke-linejoin: round; }
        .dir-tel { display: inline-flex; align-items: center; gap: 6px; margin-top: 14px; font-size: 13px; color: #5b5b5b; text-decoration: none; }
        a.dir-tel:hover { color: #D70D17; }
        .dir-telbox { display: contents; }
        .dir-tel svg { width: 14px; height: 14px; fill: none; stroke: #D70D17; stroke-width: 2; stroke-linecap: round; stroke-linejoin: round; }
        .dir-mas { display: block; margin: 34px auto 0; background: #DA1F26; border: none; color: #fff; font-weight: 700; font-size: 16px; font-family: inherit; padding: 15px 38px; border-radius: 50px; cursor: pointer; transition: background .2s ease; }
        .dir-mas:hover { background: #b30b13; }
        .dir-estado { text-align: center; color: #767171; font-size: 15px; padding: 50px 0; background: #fff; border-radius: 24px; }
        @media (max-width: 700px) {
          .dir-hero { padding: 40px 18px 96px; }
          .dir-cuerpo { padding: 0 14px; }
          .dir-depto { flex: 1 1 100%; }
          .dir-grid { grid-template-columns: 1fr; gap: 18px; }
        }
        @media (prefers-reduced-motion: reduce) { .dir-card, .dir-banda, .dir-contacto a, .dir-mas { transition: none; } .dir-card:hover { transform: none; } }
      </style>
      <div class="dir">
        <div class="dir-hero"><div class="dir-hero-in">
          <span class="dir-eyebrow">Equipo STEN</span>
          <h2>${this._esc(titulo)}</h2>
          ${intro ? `<p class="dir-intro">${this._esc(intro)}</p>` : ''}
          <div class="dir-barra">
            <input class="dir-buscar" id="dir-buscar" type="search" placeholder="Buscar por nombre, cargo, departamento o correo..." aria-label="Buscar en el directorio" />
            <select class="dir-depto" id="dir-depto" aria-label="Filtrar por departamento"><option value="">Todos los departamentos</option></select>
          </div>
          <p class="dir-cuenta" id="dir-cuenta" aria-live="polite"></p>
        </div></div>
        <div class="dir-cuerpo"><div id="dir-contenido"><p class="dir-estado">Cargando el directorio...</p></div></div>
      </div>
    `;

    if (!this._ancho) { this._ancho = anchoCompleto(this.domElement, '.dir', () => this.displayMode); }
    this._ancho.actualizar();

    const q = this.domElement.querySelector('#dir-buscar') as HTMLInputElement | null;
    if (q) {
      q.addEventListener('input', () => {
        if (this._timeout) { window.clearTimeout(this._timeout); }
        this._timeout = window.setTimeout(() => { this._consulta = q.value; this._visibles = PAGINA; this._pintar(); }, 200);
      });
    }
    const d = this.domElement.querySelector('#dir-depto') as HTMLSelectElement | null;
    if (d) { d.addEventListener('change', () => { this._depto = d.value; this._visibles = PAGINA; this._pintar(); }); }

    const caja = this.domElement.querySelector('#dir-contenido');
    if (caja) {
      caja.addEventListener('click', (ev: Event) => {
        if ((ev.target as HTMLElement).closest('.dir-mas')) { this._visibles += PAGINA; this._pintar(); }
      });
    }

    this._cargar();
  }

  // Devuelve los correos (mail, UPN y alias) de las cuentas con accountEnabled = false, leídas de Microsoft Graph.
  // Si Graph no responde (permiso no aprobado, sin conexión…) devuelve vacío y se muestra todo, sin romper la página.
  private _cuentasDeshabilitadas(): Promise<{ [email: string]: boolean }> {
    const set: { [email: string]: boolean } = {};
    const agregar = (v: unknown): void => {
      if (typeof v === 'string' && v) { set[v.replace(/^smtp:/i, '').trim().toLowerCase()] = true; }
    };
    const leer = (cliente: MSGraphClientV3, url: string, vuelta: number): Promise<void> => {
      return cliente.api(url).get().then((r: { value?: Array<{ mail?: string; userPrincipalName?: string; proxyAddresses?: string[] }>; '@odata.nextLink'?: string }) => {
        (r.value || []).forEach(u => {
          agregar(u.mail);
          agregar(u.userPrincipalName);
          (u.proxyAddresses || []).forEach(agregar);
        });
        const siguiente = r['@odata.nextLink'];
        return (siguiente && vuelta < 20) ? leer(cliente, siguiente, vuelta + 1) : undefined;
      });
    };
    return this._obtenerGraph()
      .then(cliente => leer(cliente, "/users?$filter=accountEnabled eq false&$select=mail,userPrincipalName,proxyAddresses&$top=999", 0))
      .then(() => set)
      .catch((error) => { console.warn('No se pudo consultar las cuentas deshabilitadas (se muestran todas):', error); return {}; });
  }

  private _pagina(inicio: number): Promise<ISearchResponse> {
    const props = encodeURIComponent('PreferredName,WorkEmail,JobTitle,Department,WorkPhone,UserName,OfficeNumber');
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/search/query?querytext='*'` +
      `&sourceid='b09a7990-05ea-4af9-81ef-edfab16c4e31'&selectproperties='${props}'` +
      `&rowlimit=500&startrow=${inicio}&trimduplicates=false`;   // sin sortlist: PreferredName no es ordenable en este tenant (da error 400); se ordena en el navegador
    return this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((r: SPHttpClientResponse) => {
        if (!r.ok) { throw new Error(`${r.status} ${r.statusText}`); }
        return r.json();
      });
  }

  private _filas(d: ISearchResponse): IPersona[] {
    const filas: ISearchRow[] = (d.PrimaryQueryResult && d.PrimaryQueryResult.RelevantResults &&
      d.PrimaryQueryResult.RelevantResults.Table && d.PrimaryQueryResult.RelevantResults.Table.Rows) || [];
    return filas.map((fila: ISearchRow) => {
      const g = (k: string): string => {
        const c = fila.Cells.filter(x => x.Key === k)[0];
        return c ? (c.Value || '') : '';
      };
      // Hay perfiles sin "correo de trabajo" pero con cuenta (UserName) de la empresa: se usa como respaldo.
      const correo = g('WorkEmail').trim() || g('UserName').trim();
      return {
        nombre: g('PreferredName').trim(),
        email: correo,
        cargo: g('JobTitle').trim(),
        departamento: this._depNormalizado(g('Department')),
        telefono: g('WorkPhone').trim(),
        pais: paisDe(g('OfficeNumber'), correo),
        clave: g('UserName').trim()
      } as IPersona;
    });
  }

  private _cargar(): void {
    this._pagina(0).then(primera => {
      const total = (primera.PrimaryQueryResult && primera.PrimaryQueryResult.RelevantResults && primera.PrimaryQueryResult.RelevantResults.TotalRows) || 0;
      const resto: Array<Promise<ISearchResponse>> = [];
      for (let s = 500; s < Math.min(total, 4000); s += 500) { resto.push(this._pagina(s)); }
      return Promise.all(resto).then(otras => {
        let todas = this._filas(primera);
        otras.forEach(o => { todas = todas.concat(this._filas(o)); });
        return todas;
      });
    }).then(todas => {
      // Cuentas deshabilitadas en el directorio (Entra ID / AD sincronizado): se consultan antes de pintar para que no aparezcan ni un instante.
      return this._cuentasDeshabilitadas().then(deshabilitadas => ({ todas, deshabilitadas }));
    }).then(({ todas, deshabilitadas }) => {
      const permitidos = this._dominiosPermitidos();
      const vistos: { [email: string]: boolean } = {};
      this._personas = todas.filter(p => {
        if (!p.nombre || !this._emailValido(p.email)) { return false; }
        if (deshabilitadas[p.email.toLowerCase()]) { return false; } // cuenta deshabilitada
        if (/\((antiguo|antigua|baja)\)/i.test(p.nombre)) { return false; } // ex-empleados marcados en el nombre
        const dom = p.email.split('@')[1].toLowerCase();
        if (permitidos.indexOf(dom) === -1) { return false; }
        // Sin cargo ni departamento solo se aceptan nombres que parezcan de persona (se descartan buzones y cuentas de servicio).
        if (!p.cargo && !p.departamento && !this._pareceNombreDePersona(p.nombre)) { return false; }
        const k = p.email.toLowerCase();
        if (vistos[k]) { return false; }
        vistos[k] = true;
        return true;
      }).sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));

      const cuenta: { [d: string]: number } = {};
      this._personas.forEach(p => { if (p.departamento) { cuenta[p.departamento] = (cuenta[p.departamento] || 0) + 1; } });
      this._departamentos = Object.keys(cuenta).sort((a, b) => a.localeCompare(b, 'es')).map(n => ({ nombre: n, n: cuenta[n] }));

      const sel = this.domElement.querySelector('#dir-depto') as HTMLSelectElement | null;
      if (sel) {
        sel.innerHTML = '<option value="">Todos los departamentos</option>' +
          this._departamentos.map(d => `<option value="${this._esc(d.nombre)}">${this._esc(d.nombre)} (${d.n})</option>`).join('');
      }
      this._pintar();
    }).catch((error) => {
      const c = this.domElement.querySelector('#dir-contenido');
      if (c) { c.innerHTML = '<p class="dir-estado">No se pudo cargar el directorio.</p>'; }
      console.error('Error cargando el directorio:', error);
    });
  }

  private _obtenerGraph(): Promise<MSGraphClientV3> {
    if (!this._graph) { this._graph = this.context.msGraphClientFactory.getClient('3'); }
    return this._graph;
  }

  private _cargarFoto(email: string, clave?: string): void {
    const k = email.toLowerCase();
    if (this._fotos[k] || this._sinFoto[k]) { return; }
    this._sinFoto[k] = true; // marca "en curso / sin foto" para no repetir la consulta
    this._obtenerGraph()
      .then(cliente => cliente.api(`/users/${encodeURIComponent(clave || email)}/photo/$value`).responseType('blob' as unknown as never).get())
      .then((blob: Blob) => {
        this._fotos[k] = URL.createObjectURL(blob);
        delete this._sinFoto[k];
        const nodos = this.domElement.querySelectorAll('.dir-av[data-email]');
        for (let i = 0; i < nodos.length; i++) {
          const el = nodos[i] as HTMLElement;
          if ((el.getAttribute('data-email') || '').toLowerCase() === k) {
            const img = document.createElement('img');
            img.className = 'dir-av';
            img.alt = '';
            img.src = this._fotos[k];
            if (el.parentNode) { el.parentNode.replaceChild(img, el); }
          }
        }
      })
      .catch(() => { /* sin foto en Microsoft 365, o permiso de Graph pendiente: se queda el círculo con iniciales */ });
  }

  // Teléfono de la tarjeta: el CELULAR (Microsoft 365) si existe; si no, el teléfono del trabajo del perfil.
  private _telHtml(p: IPersona): string {
    if (!p.telefono) { return ''; }
    const icoTel = '<svg viewBox="0 0 24 24"><path d="M22 16.9v3a2 2 0 0 1-2.2 2 19.8 19.8 0 0 1-8.6-3.1 19.5 19.5 0 0 1-6-6A19.8 19.8 0 0 1 2.1 4.2 2 2 0 0 1 4.1 2h3a2 2 0 0 1 2 1.7c.1 1 .4 1.9.7 2.8a2 2 0 0 1-.5 2.1L8.1 9.9a16 16 0 0 0 6 6l1.3-1.3a2 2 0 0 1 2.1-.4c.9.3 1.8.6 2.8.7a2 2 0 0 1 1.7 2z"/></svg>';
    const tel = this._telHref(p.telefono);
    return tel
      ? `<a class="dir-tel" href="${this._esc(tel)}" title="Llamar">${icoTel}${this._esc(p.telefono)}</a>`
      : `<span class="dir-tel">${icoTel}${this._esc(p.telefono)}</span>`;
  }

  private _actualizarTel(p: IPersona): void {
    const nodos = this.domElement.querySelectorAll('.dir-telbox[data-tel]');
    for (let i = 0; i < nodos.length; i++) {
      const el = nodos[i] as HTMLElement;
      if ((el.getAttribute('data-tel') || '').toLowerCase() === p.email.toLowerCase()) { el.innerHTML = this._telHtml(p); }
    }
  }

  // Pide a Graph el celular (mobilePhone) de las tarjetas visibles, en lotes de 20. Sin celular se deja el teléfono del trabajo.
  private _cargarTelefonos(lista: IPersona[]): void {
    const pend = lista.filter(p => !p.telGraph && !this._contactoPedido[p.email.toLowerCase()]);
    if (!pend.length) { return; }
    pend.forEach(p => { this._contactoPedido[p.email.toLowerCase()] = true; });
    for (let i = 0; i < pend.length; i += 20) {
      const t = pend.slice(i, i + 20);
      void this._obtenerGraph()
        .then(c => c.api('/$batch').post({
          requests: t.map((p, k) => ({ id: String(k), method: 'GET', url: `/users/${encodeURIComponent(p.clave || p.email).replace(/%40/g, '@')}?$select=mobilePhone,businessPhones` }))
        }))
        .then((r: { responses?: Array<{ id: string; status: number; body?: { mobilePhone?: string; businessPhones?: string[] } }> }) => {
          (r.responses || []).forEach(x => {
            const p = t[parseInt(x.id, 10)];
            if (!p || x.status !== 200 || !x.body) { return; }
            const movil = (x.body.mobilePhone || '').trim();
            const trabajo = ((x.body.businessPhones && x.body.businessPhones[0]) || '').trim();
            p.telGraph = true;
            const nuevo = movil || p.telefono || trabajo;
            if (nuevo && nuevo !== p.telefono) { p.telefono = nuevo; this._actualizarTel(p); }
          });
        })
        .catch(() => { /* sin permiso de Graph o sin conexión: se queda el teléfono del trabajo */ });
    }
  }

  private _tarjeta(p: IPersona): string {
    const foto = this._fotos[p.email.toLowerCase()];
    const avatar = foto
      ? `<img class="dir-av" src="${this._esc(foto)}" alt="" />`
      : `<span class="dir-av" data-email="${this._esc(p.email)}" style="background:${this._color(p.nombre)}">${this._esc(this._iniciales(p.nombre))}</span>`;
    const icoMail = '<svg viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 7l9 6 9-6"/></svg>';
    const icoChat = '<svg viewBox="0 0 24 24"><path d="M21 12a8 8 0 0 1-11.6 7.1L4 20l1-4.6A8 8 0 1 1 21 12z"/></svg>';
    const urlOrg = (this.properties.urlOrganigrama || '/sites/Intranet/SitePages/Organigrama.aspx') + '?u=' + encodeURIComponent(p.email);
    const icoOrg = '<svg viewBox="0 0 24 24"><rect x="9" y="3" width="6" height="5" rx="1"/><rect x="3" y="16" width="6" height="5" rx="1"/><rect x="15" y="16" width="6" height="5" rx="1"/><path d="M12 8v4M6 16v-4h12v4"/></svg>';
    const telTexto = `<span class="dir-telbox" data-tel="${this._esc(p.email)}">${this._telHtml(p)}</span>`;
    return `
      <div class="dir-card">
        <div class="dir-banda">${p.pais ? `<span class="dir-pais" title="${this._esc(p.pais.nombre)}">${banderaSvg(p.pais.codigo)}${this._esc(p.pais.nombre)}</span>` : ''}</div>
        ${avatar}
        <div class="dir-info">
          <div class="dir-nombre">${this._esc(p.nombre)}</div>
          ${p.cargo ? `<div class="dir-cargo">${this._esc(p.cargo)}</div>` : ''}
          ${p.departamento ? `<span class="dir-dep">${this._esc(p.departamento)}</span>` : ''}
          ${telTexto}
          <div class="dir-contacto">
            <a class="dir-primario" href="https://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(p.email)}" target="_blank" rel="noopener noreferrer" title="Chatear en Teams">${icoChat}Teams</a>
            <a href="mailto:${this._esc(p.email)}" title="Enviar correo">${icoMail}Correo</a>
            ${FUNCIONES.organigrama ? `<a href="${this._esc(urlOrg)}" title="Ver en el organigrama">${icoOrg}Organigrama</a>` : ''}
          </div>
        </div>
      </div>`;
  }

  private _pintar(): void {
    const caja = this.domElement.querySelector('#dir-contenido') as HTMLDivElement | null;
    const cuenta = this.domElement.querySelector('#dir-cuenta') as HTMLElement | null;
    if (!caja) { return; }
    const q = this._norm(this._consulta);
    const lista = this._personas.filter(p =>
      (!this._depto || p.departamento === this._depto) &&
      (!q || this._norm([p.nombre, p.cargo, p.departamento, p.email].join(' ')).indexOf(q) !== -1));

    if (cuenta) { cuenta.textContent = `${lista.length} ${lista.length === 1 ? 'persona' : 'personas'}`; }
    if (!lista.length) {
      caja.innerHTML = `<p class="dir-estado">${this._personas.length ? 'Nadie coincide con tu búsqueda.' : 'No hay personas para mostrar.'}</p>`;
      return;
    }

    const visibles = lista.slice(0, this._visibles);
    caja.innerHTML = `<div class="dir-grid">${visibles.map(p => this._tarjeta(p)).join('')}</div>` +
      (lista.length > visibles.length ? `<button type="button" class="dir-mas">Mostrar más (${lista.length - visibles.length})</button>` : '');

    visibles.forEach(p => { this._cargarFoto(p.email, p.clave); });
    this._cargarTelefonos(visibles);
  }

  protected onDispose(): void {
    if (this._timeout) { window.clearTimeout(this._timeout); }
    if (this._ancho) { this._ancho.liberar(); this._ancho = undefined; }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Configuración del Directorio' },
          groups: [
            {
              groupName: 'General',
              groupFields: [
                PropertyPaneTextField('titulo', { label: 'Título' }),
                PropertyPaneTextField('textoIntro', { label: 'Texto de introducción (opcional)', multiline: true }),
                PropertyPaneTextField('urlOrganigrama', { label: 'Dirección de la página Organigrama (vacío = la estándar)' }),
                PropertyPaneTextField('dominios', { label: 'Dominios de correo de la empresa (separados por coma)' })
              ]
            }
          ]
        }
      ]
    };
  }
}
