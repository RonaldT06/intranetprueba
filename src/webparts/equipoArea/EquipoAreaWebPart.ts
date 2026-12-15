import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneDropdown,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { SPHttpClient, SPHttpClientResponse, MSGraphClientV3 } from '@microsoft/sp-http';
import { anchoCompleto, IAnchoCompleto } from '../../common/anchoCompleto';
import { OrganigramaVista, ESTILO_ORGANIGRAMA } from '../../common/organigramaVista';
import { paisDe, banderaSvg, IPais } from '../../common/paises';
import { FUNCIONES } from '../../common/funciones';

export interface IEquipoAreaWebPartProps {
  titulo: string;
  intro: string;
  jefeRaiz: string;        // correo del responsable del área: se trae a todos los que cuelgan de él en el AD
  departamentos: string;   // palabras del campo Departamento (separadas por coma): se trae a quien lo tenga
  arbolEnPersonas: boolean; // si es false, la pestaña Personas usa solo los departamentos (el jefe raíz queda solo para el organigrama)
  dominios: string;
  urlOrganigrama: string;
  ancla: string;
  vistaInicial: string;    // 'organigrama' | 'personas'
}

interface IPers {
  email: string;
  nombre: string;
  cargo: string;
  depto: string;
  tel: string;
  pais?: IPais;
  esJefe?: boolean;
  telGraph?: boolean;      // el teléfono ya viene de Graph (celular o, si no hay, el de trabajo)
  clave?: string;          // id de Graph o UPN: con ella se pide la foto (el correo puede no coincidir con el UPN)
}

interface IUsrGraph {
  id?: string;
  displayName?: string;
  jobTitle?: string;
  department?: string;
  mail?: string;
  userPrincipalName?: string;
  accountEnabled?: boolean;
  officeLocation?: string;
  country?: string;
  mobilePhone?: string;
  businessPhones?: string[];
  '@odata.type'?: string;
}

const SEL = 'id,displayName,jobTitle,department,mail,userPrincipalName,accountEnabled,officeLocation,country,mobilePhone,businessPhones';
const PAGINA = 40;
const COLORES = ['#D70D17', '#282323', '#8a1218', '#5b5555', '#b50b13'];

export default class EquipoAreaWebPart extends BaseClientSideWebPart<IEquipoAreaWebPartProps> {

  // 👉 Equipo del área, sacado del AD (Microsoft Entra ID) con Microsoft Graph y la búsqueda de personas de SharePoint:
  //    - «Jefe raíz» (correo): todos los que cuelgan de él, reportes directos e indirectos (se recorre el árbol por niveles con $batch).
  //    - «Departamentos» (palabras separadas por coma): todas las personas cuyo campo Departamento contiene alguna.
  //    Las dos fuentes se unen sin duplicados. Pestaña «Organigrama» (árbol desde el jefe raíz) y pestaña «Personas»
  //    (tarjetas con bandera del país, buscador y filtro por país; pensada para equipos grandes y repartidos por el mundo).

  private _personas: IPers[] = [];
  private _cargadas = false;
  private _consulta = '';
  private _pais = '';
  private _visibles = PAGINA;
  private _pestana = 'personas';
  private _vista: OrganigramaVista | undefined;
  private _vistaIniciada = false;
  private _fotos: { [email: string]: string } = {};
  private _contactoPedido: { [email: string]: boolean } = {};
  private _sinFoto: { [email: string]: boolean } = {};
  private _graph: Promise<MSGraphClientV3> | undefined;
  private _ancho: IAnchoCompleto | undefined;
  private _timeout: number | undefined;
  private _turno = 0;

  // ------------------------------------------------------------------ utilidades

  private _esc(valor: unknown): string {
    return String(valor === undefined || valor === null ? '' : valor)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  private _norm(t: string): string {
    return (t || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').trim();
  }

  private _iniciales(nombre: string): string {
    return nombre.split(/\s+/).filter(Boolean).slice(0, 2).map(p => p.charAt(0).toUpperCase()).join('');
  }

  private _color(nombre: string): string {
    let h = 0;
    for (let i = 0; i < nombre.length; i++) { h = (h * 31 + nombre.charCodeAt(i)) % 997; }
    return COLORES[h % COLORES.length];
  }

  private _lista(texto: string): string[] {
    return (texto || '').split(/[,;\n]/).map(x => x.trim()).filter(Boolean);
  }

  private _dominios(): string[] {
    return (this.properties.dominios || 'stenformwork.com,sten.es,stencolombia.com,sten.mx')
      .split(',').map(d => d.trim().toLowerCase()).filter(Boolean);
  }

  private _correoValido(c: string): boolean { return /^[^\s@<>"']+@[^\s@<>"']+\.[^\s@<>"']+$/.test(c); }

  private _telHref(tel: string): string {
    const primero = (tel || '').split(/\/\/|;|,/)[0];
    const limpio = primero.replace(/[^\d+]/g, '');
    return limpio.length >= 3 ? 'tel:' + limpio : '';
  }

  private _cliente(): Promise<MSGraphClientV3> {
    if (!this._graph) { this._graph = this.context.msGraphClientFactory.getClient('3'); }
    return this._graph;
  }

  // ------------------------------------------------------------------ datos

  // Todas las personas del directorio (búsqueda de SharePoint, 500 por página), con la oficina para sacar el país.
  private _paginaBusqueda(inicio: number): Promise<{ total: number; filas: IPers[] }> {
    const props = encodeURIComponent('PreferredName,WorkEmail,JobTitle,Department,WorkPhone,UserName,OfficeNumber');
    const url = `${this.context.pageContext.web.absoluteUrl}/_api/search/query?querytext='*'` +
      `&sourceid='b09a7990-05ea-4af9-81ef-edfab16c4e31'&selectproperties='${props}'&rowlimit=500&startrow=${inicio}&trimduplicates=false`;
    return this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((r: SPHttpClientResponse) => { if (!r.ok) { throw new Error(`${r.status} ${r.statusText}`); } return r.json(); })
      .then((d: { PrimaryQueryResult?: { RelevantResults?: { TotalRows?: number; Table?: { Rows?: Array<{ Cells: Array<{ Key: string; Value: string }> }> } } } }) => {
        const rr = d.PrimaryQueryResult && d.PrimaryQueryResult.RelevantResults;
        const filas = (rr && rr.Table && rr.Table.Rows) || [];
        return {
          total: (rr && rr.TotalRows) || 0,
          filas: filas.map(f => {
            const g = (k: string): string => { const c = f.Cells.filter(x => x.Key === k)[0]; return c ? (c.Value || '').trim() : ''; };
            const correo = g('WorkEmail') || g('UserName');
            return { email: correo, nombre: g('PreferredName'), cargo: g('JobTitle'), depto: g('Department'), tel: g('WorkPhone'), pais: paisDe(g('OfficeNumber'), correo), clave: g('UserName') } as IPers;
          })
        };
      });
  }

  private _porDepartamento(palabras: string[]): Promise<IPers[]> {
    if (!palabras.length) { return Promise.resolve([]); }
    const claves = palabras.map(p => this._norm(p));
    return this._paginaBusqueda(0).then(primera => {
      const resto: Array<Promise<{ total: number; filas: IPers[] }>> = [];
      for (let s = 500; s < Math.min(primera.total, 4000); s += 500) { resto.push(this._paginaBusqueda(s)); }
      return Promise.all(resto).then(otras => {
        let todas = primera.filas;
        otras.forEach(o => { todas = todas.concat(o.filas); });
        return todas.filter(p => { const d = this._norm(p.depto); return !!d && claves.some(k => d.indexOf(k) !== -1); });
      });
    }).catch((error) => { console.warn('No se pudo leer el directorio por departamento:', error); return []; });
  }

  // Recorre el árbol hacia abajo por niveles; cada nivel se pide con $batch (hasta 20 consultas por llamada).
  private _niveles(c: MSGraphClientV3, ids: string[], visto: { [id: string]: boolean }, acum: IUsrGraph[], nivel: number): Promise<IUsrGraph[]> {
    if (!ids.length || nivel > 8 || acum.length > 800) { return Promise.resolve(acum); }
    const trozos: string[][] = [];
    for (let i = 0; i < ids.length; i += 20) { trozos.push(ids.slice(i, i + 20)); }
    return Promise.all(trozos.map(t => c.api('/$batch').post({
      requests: t.map((id, k) => ({ id: String(k), method: 'GET', url: `/users/${id}/directReports?$select=${SEL}&$top=100` }))
    }).then((r: { responses?: Array<{ id: string; status: number; body?: { value?: IUsrGraph[] } }> }) =>
      (r.responses || []).map(x => (x.status === 200 && x.body && x.body.value) ? x.body.value : [] as IUsrGraph[])
    ).catch(() => [] as IUsrGraph[][]))).then(grupos => {
      const nuevos: IUsrGraph[] = [];
      grupos.forEach(g => g.forEach(lista => lista.forEach(u => {
        if (!u.id || visto[u.id] || (u['@odata.type'] && u['@odata.type'] !== '#microsoft.graph.user')) { return; }
        visto[u.id] = true; nuevos.push(u); acum.push(u);
      })));
      return this._niveles(c, nuevos.map(u => u.id as string), visto, acum, nivel + 1);
    });
  }

  private _aPers(u: IUsrGraph): IPers {
    const correo = (u.mail || u.userPrincipalName || '').trim();
    return {
      email: correo,
      nombre: (u.displayName || '').trim(),
      cargo: (u.jobTitle || '').trim(),
      depto: (u.department || '').trim(),
      tel: (u.mobilePhone || (u.businessPhones && u.businessPhones[0]) || '').trim(),
      pais: paisDe(`${u.officeLocation || ''} ${u.country || ''}`, correo),
      esJefe: false,
      telGraph: true,
      clave: u.id || ''
    };
  }

  private _porJefe(correo: string): Promise<IPers[]> {
    if (!correo) { return Promise.resolve([]); }
    // El correo y el UPN pueden ser distintos (correo rbarrufet@… / UPN ramon@…): si /users/{correo} falla se busca por el campo mail.
    return this._cliente().then(c => c.api(`/users/${encodeURIComponent(correo)}`).select(SEL).get()
      .catch(() => c.api('/users').filter(`mail eq '${correo.replace(/'/g, "''")}'`).select(SEL).get()
        .then((r: { value?: IUsrGraph[] }) => { if (!r.value || !r.value.length) { throw new Error('Usuario no encontrado: ' + correo); } return r.value[0]; }))
      .then((jefe: IUsrGraph) => {
      const visto: { [id: string]: boolean } = {};
      if (jefe.id) { visto[jefe.id] = true; }
      return this._niveles(c, jefe.id ? [jefe.id] : [], visto, [], 0).then(equipo => {
        const raiz = this._aPers(jefe); raiz.esJefe = true;
        return [raiz].concat(equipo.filter(u => u.accountEnabled !== false).map(u => this._aPers(u)));
      });
    })).catch((error) => { console.warn('No se pudo leer el equipo del jefe raíz:', error); return []; });
  }

  private _deshabilitadas(): Promise<{ [email: string]: boolean }> {
    const set: { [email: string]: boolean } = {};
    const agregar = (v: unknown): void => { if (typeof v === 'string' && v) { set[v.replace(/^smtp:/i, '').trim().toLowerCase()] = true; } };
    const leer = (c: MSGraphClientV3, url: string, vuelta: number): Promise<void> =>
      c.api(url).get().then((r: { value?: Array<{ mail?: string; userPrincipalName?: string; proxyAddresses?: string[] }>; '@odata.nextLink'?: string }) => {
        (r.value || []).forEach(u => { agregar(u.mail); agregar(u.userPrincipalName); (u.proxyAddresses || []).forEach(agregar); });
        const sig = r['@odata.nextLink'];
        return (sig && vuelta < 20) ? leer(c, sig, vuelta + 1) : undefined;
      });
    return this._cliente()
      .then(c => leer(c, '/users?$filter=accountEnabled eq false&$select=mail,userPrincipalName,proxyAddresses&$top=999', 0))
      .then(() => set)
      .catch(() => ({}));
  }

  private _cargarPersonas(): void {
    const turno = ++this._turno;
    const palabras = this._lista(this.properties.departamentos);
    const jefe = (this.properties.jefeRaiz || '').trim();
    if (!palabras.length && !jefe) { this._cargadas = true; this._personas = []; this._pintarPersonas(); return; }
    // Si el jefe raíz está muy arriba (ej. un General Manager) su árbol incluye a toda la empresa: con arbolEnPersonas = false la lista sale solo de los departamentos.
    const usarArbol = this.properties.arbolEnPersonas !== false || !palabras.length;
    Promise.all([this._porDepartamento(palabras), usarArbol ? this._porJefe(jefe) : Promise.resolve([] as IPers[]), palabras.length ? this._deshabilitadas() : Promise.resolve({} as { [e: string]: boolean })])
      .then(([porDepto, porJefe, deshab]) => {
        if (turno !== this._turno) { return; }
        const permitidos = this._dominios();
        const vistos: { [e: string]: IPers } = {};
        porJefe.concat(porDepto).forEach(p => {
          const k = (p.email || '').toLowerCase();
          if (!p.nombre || !this._correoValido(p.email) || deshab[k] || /\((antiguo|antigua|baja)\)/i.test(p.nombre)) { return; }
          if (permitidos.indexOf(k.split('@')[1]) === -1) { return; }
          const previo = vistos[k];
          if (!previo) { vistos[k] = p; }
          else {                                      // se completan los datos que falten con la otra fuente
            previo.esJefe = previo.esJefe || p.esJefe;
            previo.pais = previo.pais || p.pais; previo.tel = previo.tel || p.tel; previo.telGraph = previo.telGraph || p.telGraph; previo.cargo = previo.cargo || p.cargo; previo.depto = previo.depto || p.depto; previo.clave = previo.clave || p.clave;
          }
        });
        this._personas = Object.keys(vistos).map(k => vistos[k]).sort((a, b) =>
          (a.esJefe === b.esJefe) ? a.nombre.localeCompare(b.nombre, 'es') : (a.esJefe ? -1 : 1));
        this._cargadas = true;
        this._pintarPersonas();
      })
      .catch((error) => {
        console.error('Error cargando el equipo:', error);
        this._cargadas = true; this._personas = [];
        this._estadoPersonas('No se pudo cargar el equipo.');
      });
  }

  // ------------------------------------------------------------------ fotos

  private _cargarFoto(email: string, clave: string): void {
    const k = email.toLowerCase();
    if (this._fotos[k] || this._sinFoto[k]) { return; }
    this._sinFoto[k] = true;                                          // evita pedirla dos veces mientras llega
    this._cliente()
      .then(c => c.api(`/users/${encodeURIComponent(clave || email)}/photo/$value`).responseType('blob' as unknown as never).get())
      .then((blob: Blob) => {
        this._fotos[k] = URL.createObjectURL(blob); this._sinFoto[k] = false;
        const nodos = this.domElement.querySelectorAll('.eq-av[data-email]');
        for (let i = 0; i < nodos.length; i++) {
          const el = nodos[i] as HTMLElement;
          if ((el.getAttribute('data-email') || '').toLowerCase() === k) {
            const img = document.createElement('img');
            img.className = 'eq-av'; img.alt = ''; img.src = this._fotos[k];
            if (el.parentNode) { el.parentNode.replaceChild(img, el); }
          }
        }
      })
      .catch(() => { /* sin foto: se quedan las iniciales */ });
  }

  // ------------------------------------------------------------------ dibujo

  // Teléfono de la tarjeta: el CELULAR (Microsoft 365) si existe; si no, el teléfono del trabajo del perfil.
  private _telHtml(p: IPers): string {
    if (!p.tel) { return ''; }
    const icoTel = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M22 16.9v3a2 2 0 0 1-2.2 2 19.8 19.8 0 0 1-8.6-3.1 19.5 19.5 0 0 1-6-6A19.8 19.8 0 0 1 2.1 4.2 2 2 0 0 1 4.1 2h3a2 2 0 0 1 2 1.7c.1 1 .4 1.9.7 2.8a2 2 0 0 1-.5 2.1L8.1 9.9a16 16 0 0 0 6 6l1.3-1.3a2 2 0 0 1 2.1-.4c.9.3 1.8.6 2.8.7a2 2 0 0 1 1.7 2z"/></svg>';
    const tel = this._telHref(p.tel);
    return tel
      ? `<a class="eq-tel" href="${this._esc(tel)}" title="Llamar">${icoTel}${this._esc(p.tel)}</a>`
      : `<span class="eq-tel">${icoTel}${this._esc(p.tel)}</span>`;
  }

  private _actualizarTel(p: IPers): void {
    const nodos = this.domElement.querySelectorAll('.eq-telbox[data-tel]');
    for (let i = 0; i < nodos.length; i++) {
      const el = nodos[i] as HTMLElement;
      if ((el.getAttribute('data-tel') || '').toLowerCase() === p.email.toLowerCase()) { el.innerHTML = this._telHtml(p); }
    }
  }

  // Las personas que salen de la búsqueda por departamento solo traen el teléfono del trabajo: se pide a Graph su celular
  // (lotes de 20) solo para las tarjetas visibles. Sin celular se deja el teléfono del trabajo.
  private _cargarTelefonos(lista: IPers[]): void {
    const pend = lista.filter(p => !p.telGraph && !this._contactoPedido[p.email.toLowerCase()]);
    if (!pend.length) { return; }
    pend.forEach(p => { this._contactoPedido[p.email.toLowerCase()] = true; });
    for (let i = 0; i < pend.length; i += 20) {
      const t = pend.slice(i, i + 20);
      void this._cliente()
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
            const nuevo = movil || p.tel || trabajo;
            if (nuevo && nuevo !== p.tel) { p.tel = nuevo; this._actualizarTel(p); }
          });
        })
        .catch(() => { /* sin permiso de Graph o sin conexión: se queda el teléfono del trabajo */ });
    }
  }

  private _tarjeta(p: IPers): string {
    const foto = this._fotos[p.email.toLowerCase()];
    const avatar = foto
      ? `<img class="eq-av" src="${this._esc(foto)}" alt="" />`
      : `<span class="eq-av" data-email="${this._esc(p.email)}" style="background:${this._color(p.nombre)}">${this._esc(this._iniciales(p.nombre))}</span>`;
    const icoChat = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M21 12a8 8 0 0 1-11.6 7.1L4 20l1-4.6A8 8 0 1 1 21 12z"/></svg>';
    const icoMail = '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 7l9 6 9-6"/></svg>';
    const icoOrg = '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="9" y="3" width="6" height="5" rx="1"/><rect x="3" y="16" width="6" height="5" rx="1"/><rect x="15" y="16" width="6" height="5" rx="1"/><path d="M12 8v4M6 16v-4h12v4"/></svg>';
    const urlOrg = (this.properties.urlOrganigrama || '/sites/Intranet/SitePages/Organigrama.aspx') + '?u=' + encodeURIComponent(p.email);
    return `
      <article class="eq-card">
        <div class="eq-banda">
          ${p.pais ? `<span class="eq-pais" title="${this._esc(p.pais.nombre)}">${banderaSvg(p.pais.codigo)}${this._esc(p.pais.nombre)}</span>` : ''}
          ${p.esJefe ? '<span class="eq-resp">Responsable</span>' : ''}
        </div>
        ${avatar}
        <div class="eq-info">
          <div class="eq-nombre">${this._esc(p.nombre)}</div>
          ${p.cargo ? `<div class="eq-cargo">${this._esc(p.cargo)}</div>` : ''}
          <span class="eq-telbox" data-tel="${this._esc(p.email)}">${this._telHtml(p)}</span>
          <div class="eq-acc">
            <a class="eq-primario" href="https://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(p.email)}" target="_blank" rel="noopener noreferrer" title="Chatear en Teams">${icoChat}Teams</a>
            <a class="eq-ico" href="mailto:${this._esc(p.email)}" title="Enviar correo" aria-label="Enviar correo a ${this._esc(p.nombre)}">${icoMail}</a>
            ${FUNCIONES.organigrama ? `<a class="eq-ico" href="${this._esc(urlOrg)}" title="Ver en el organigrama" aria-label="Ver a ${this._esc(p.nombre)} en el organigrama">${icoOrg}</a>` : ''}
          </div>
        </div>
      </article>`;
  }

  private _estadoPersonas(texto: string): void {
    const caja = this.domElement.querySelector('#eq-contenido');
    if (caja) { caja.innerHTML = `<p class="eq-estado">${this._esc(texto)}</p>`; }
    if (this._ancho) { this._ancho.actualizar(); }
  }

  private _pintarPersonas(): void {
    const caja = this.domElement.querySelector('#eq-contenido') as HTMLElement | null;
    const cuenta = this.domElement.querySelector('#eq-cuenta') as HTMLElement | null;
    const chips = this.domElement.querySelector('#eq-chips') as HTMLElement | null;
    const pestana = this.domElement.querySelector('#eq-t-personas') as HTMLElement | null;
    if (!caja) { return; }
    if (!this._personas.length) {
      const config = !(this.properties.jefeRaiz || '').trim() && !this._lista(this.properties.departamentos).length;
      this._estadoPersonas(config ? 'Falta indicar el jefe raíz o los departamentos del equipo (panel de propiedades del webpart).' : 'No se encontraron personas para este equipo.');
      if (cuenta) { cuenta.textContent = ''; }
      if (chips) { chips.innerHTML = ''; }
      return;
    }

    // Chips de país con su contador (sobre todo el equipo, no solo lo filtrado)
    const porPais: { [c: string]: { pais: IPais; n: number } } = {};
    let sinPais = 0;
    this._personas.forEach(p => { if (p.pais) { const e = porPais[p.pais.codigo] || (porPais[p.pais.codigo] = { pais: p.pais, n: 0 }); e.n++; } else { sinPais++; } });
    const codigos = Object.keys(porPais).sort((a, b) => porPais[b].n - porPais[a].n || porPais[a].pais.nombre.localeCompare(porPais[b].pais.nombre, 'es'));
    if (chips) {
      chips.innerHTML = codigos.length > 1 || (codigos.length === 1 && sinPais)
        ? `<button type="button" class="eq-chip${this._pais === '' ? ' on' : ''}" data-pais="">Todos <b>${this._personas.length}</b></button>` +
          codigos.map(c => `<button type="button" class="eq-chip${this._pais === c ? ' on' : ''}" data-pais="${this._esc(c)}">${banderaSvg(c)}${this._esc(porPais[c].pais.nombre)} <b>${porPais[c].n}</b></button>`).join('') +
          (sinPais ? `<button type="button" class="eq-chip${this._pais === '-' ? ' on' : ''}" data-pais="-">Sin país <b>${sinPais}</b></button>` : '')
        : '';
    }
    if (pestana) { pestana.innerHTML = `Personas <b>${this._personas.length}</b>`; }

    const q = this._norm(this._consulta);
    const lista = this._personas.filter(p =>
      (!this._pais || (this._pais === '-' ? !p.pais : (!!p.pais && p.pais.codigo === this._pais))) &&
      (!q || this._norm([p.nombre, p.cargo, p.depto, p.email, p.pais ? p.pais.nombre : ''].join(' ')).indexOf(q) !== -1));

    if (cuenta) {
      cuenta.textContent = `${lista.length} ${lista.length === 1 ? 'persona' : 'personas'}` + (codigos.length > 1 ? ` · ${codigos.length} países` : '');
    }
    if (!lista.length) { caja.innerHTML = '<p class="eq-estado">Nadie coincide con tu búsqueda.</p>'; if (this._ancho) { this._ancho.actualizar(); } return; }

    const visibles = lista.slice(0, this._visibles);
    caja.innerHTML = `<div class="eq-grid">${visibles.map(p => this._tarjeta(p)).join('')}</div>` +
      (lista.length > visibles.length ? `<button type="button" class="eq-mas">Mostrar más (${lista.length - visibles.length})</button>` : '');
    visibles.forEach(p => { this._cargarFoto(p.email, p.clave || ''); });
    this._cargarTelefonos(visibles);
    if (this._ancho) { this._ancho.actualizar(); }
  }

  // ------------------------------------------------------------------ pestañas

  private _activar(nombre: string): void {
    this._pestana = nombre;
    ['organigrama', 'personas'].forEach(n => {
      const t = this.domElement.querySelector(`#eq-t-${n}`) as HTMLElement | null;
      const panel = this.domElement.querySelector(`#eq-p-${n}`) as HTMLElement | null;
      if (t) { t.setAttribute('aria-selected', n === nombre ? 'true' : 'false'); t.classList.toggle('on', n === nombre); }
      if (panel) { panel.hidden = n !== nombre; }
    });
    if (nombre === 'organigrama' && !this._vistaIniciada) {
      this._vistaIniciada = true;
      const montaje = this.domElement.querySelector('#eq-org') as HTMLElement | null;
      const jefe = (this.properties.jefeRaiz || '').trim();
      if (montaje && jefe) {
        this._vista = new OrganigramaVista(this.context, {
          buscador: false, botonYo: false, soloAbajo: true,
          alCambiar: () => { if (this._ancho) { this._ancho.actualizar(); } }
        });
        this._vista.montar(montaje);
        if (this.displayMode !== DisplayMode.Edit) { this._vista.mostrar(jefe); }
        else { this._vista.estado('Vista de edición: el organigrama se muestra al publicar la página.'); }
      }
    }
    if (this._ancho) { this._ancho.actualizar(); }
  }

  public render(): void {
    const p = this.properties;
    const titulo = p.titulo !== undefined ? p.titulo : 'Equipo';
    const intro = p.intro !== undefined ? p.intro : 'Las personas del área, cómo contactarlas y cómo está organizado el equipo.';
    const ancla = (p.ancla || 'equipo').replace(/[^a-z0-9_-]/gi, '') || 'equipo';
    // La pestaña «Organigrama» se oculta con el interruptor de src/common/funciones.ts (las personas siguen saliendo del jefe raíz).
    const hayJefe = !!(p.jefeRaiz || '').trim() && FUNCIONES.organigrama;
    this._pestana = (p.vistaInicial === 'personas' || !hayJefe) ? 'personas' : 'organigrama';
    this._vistaIniciada = false;
    if (this._vista) { this._vista.liberar(); this._vista = undefined; }

    this.domElement.innerHTML = `
      <style>
        .eq { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; color: #313131; box-sizing: border-box; scroll-margin-top: 70px; }
        .eq *, .eq *::before, .eq *::after { box-sizing: border-box; }
        .eq-in { max-width: 1680px; margin: 0 auto; padding: clamp(20px,2.4vw,40px) clamp(16px,3vw,56px) clamp(24px,3vw,48px); }
        .eq h2 { margin: 0; font-size: clamp(32px, 3.4vw, 56px); line-height: 1.08; font-weight: 700; letter-spacing: -.02em; color: #313131; }
        .eq h2::after { content: ''; display: block; width: 64px; height: 5px; border-radius: 3px; background: #D70D17; margin-top: 16px; }
        .eq-intro { margin: 16px 0 0; font-size: clamp(16px,1.2vw,20px); color: #4a4a4a; line-height: 1.5; max-width: 760px; }

        .eq-tabs { display: inline-flex; gap: 6px; margin-top: 26px; padding: 6px; background: #fff; border-radius: 50px; box-shadow: 0 2px 10px rgba(0,0,0,.07); }
        .eq-tab { border: none; background: transparent; font: inherit; font-size: 16px; font-weight: 700; color: #4a4a4a; padding: 11px 26px; border-radius: 50px; cursor: pointer; transition: background .2s ease, color .2s ease; }
        .eq-tab b { display: inline-block; margin-left: 6px; font-size: 12px; background: rgba(0,0,0,.08); border-radius: 50px; padding: 2px 8px; }
        .eq-tab:hover { color: #D70D17; }
        .eq-tab.on { background: #DA1F26; color: #fff; }
        .eq-tab.on b { background: rgba(255,255,255,.25); }
        .eq-tab:focus-visible, .eq-chip:focus-visible, .eq-mas:focus-visible, .eq-card a:focus-visible { outline: 3px solid #D70D17; outline-offset: 2px; }

        .eq-barra { display: flex; flex-wrap: wrap; gap: 12px; align-items: center; margin-top: 22px; }
        .eq-buscar { flex: 1 1 320px; max-width: 520px; height: 52px; padding: 0 24px; font: inherit; font-size: 16px; color: #282323; background: #fff; border: 2px solid transparent; border-radius: 50px; box-shadow: 0 2px 10px rgba(0,0,0,.08); }
        .eq-buscar:focus { outline: none; border-color: #DA1F26; }
        .eq-cuenta { font-size: 14px; font-weight: 700; color: #767171; }
        .eq-chips { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 16px; }
        .eq-chip { display: inline-flex; align-items: center; gap: 8px; border: 1.5px solid #dcdcdc; background: #fff; font: inherit; font-size: 14px; font-weight: 700; color: #282323; padding: 7px 14px 7px 9px; border-radius: 50px; cursor: pointer; transition: background .2s ease, color .2s ease, border-color .2s ease; }
        .eq-chip b { font-size: 12px; background: #ececec; border-radius: 50px; padding: 1px 8px; color: #5b5b5b; }
        .eq-chip:hover { border-color: #D70D17; }
        .eq-chip.on { background: #282323; border-color: #282323; color: #fff; }
        .eq-chip.on b { background: rgba(255,255,255,.2); color: #fff; }
        .dir-bandera { width: 24px; height: 16px; flex: 0 0 auto; border-radius: 3px; box-shadow: 0 0 0 1px rgba(0,0,0,.25), 0 1px 3px rgba(0,0,0,.3); }
        .eq-chip:not(.on):not(:has(.dir-bandera)) { padding-left: 14px; }

        .eq-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(250px, 1fr)); gap: 20px; margin-top: 22px; }
        .eq-card { display: flex; flex-direction: column; background: #fff; border-radius: 22px; overflow: hidden; box-shadow: 0 4px 16px rgba(0,0,0,.07); transition: box-shadow .25s ease, transform .25s ease; }
        .eq-card:hover { box-shadow: 0 16px 34px rgba(0,0,0,.16); transform: translateY(-4px); }
        .eq-banda { position: relative; height: 64px; flex: 0 0 auto; background: radial-gradient(200px 100px at 90% -20%, rgba(215,13,23,.9), transparent 70%), linear-gradient(135deg, #3a3434, #1d1a1a); }
        .eq-pais { position: absolute; top: 11px; left: 11px; display: inline-flex; align-items: center; gap: 7px; max-width: calc(50% - 46px); padding: 4px 11px 4px 5px; font-size: 11.5px; font-weight: 700; color: #fff; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
          background: rgba(255,255,255,.16); border: 1px solid rgba(255,255,255,.3); border-radius: 50px; }
        .eq-resp { position: absolute; top: 11px; right: 11px; font-size: 11px; font-weight: 700; letter-spacing: .06em; text-transform: uppercase; color: #fff; background: #DA1F26; border-radius: 50px; padding: 4px 10px; }
        .eq-av { display: flex; align-items: center; justify-content: center; flex: 0 0 auto; width: 80px; height: 80px; margin: -40px auto 0; position: relative; border-radius: 50%; border: 4px solid #fff; object-fit: cover; color: #fff; font-weight: 700; font-size: 26px; box-shadow: 0 6px 14px rgba(0,0,0,.2); }
        .eq-info { flex: 1; display: flex; flex-direction: column; align-items: center; text-align: center; padding: 12px 16px 18px; min-width: 0; }
        .eq-nombre { font-size: 17px; font-weight: 700; line-height: 1.2; color: #282323; overflow-wrap: anywhere; }
        .eq-cargo { margin-top: 5px; font-size: 13.5px; line-height: 1.4; color: #4a4a4a; }
        .eq-tel { display: inline-flex; align-items: center; gap: 6px; margin-top: 10px; font-size: 13px; color: #5b5b5b; text-decoration: none; }
        a.eq-tel:hover { color: #D70D17; }
        .eq-telbox { display: contents; }
        .eq-tel svg { width: 14px; height: 14px; fill: none; stroke: #D70D17; stroke-width: 2; stroke-linecap: round; stroke-linejoin: round; }
        .eq-acc { display: flex; justify-content: center; align-items: center; gap: 8px; margin-top: auto; padding-top: 16px; }
        .eq-acc a { display: inline-flex; align-items: center; justify-content: center; height: 36px; border-radius: 50px; text-decoration: none; font-size: 13px; font-weight: 700; transition: background .2s ease, color .2s ease, border-color .2s ease; }
        .eq-acc svg { width: 16px; height: 16px; fill: none; stroke: currentColor; stroke-width: 2; stroke-linecap: round; stroke-linejoin: round; }
        .eq-primario { gap: 6px; padding: 0 16px; background: #DA1F26; color: #fff; border: 1.5px solid #DA1F26; }
        .eq-primario:hover { background: #b30b13; border-color: #b30b13; }
        .eq-ico { width: 36px; color: #282323; border: 1.5px solid #dcdcdc; background: #fff; }
        .eq-ico:hover { color: #D70D17; border-color: #D70D17; }
        .eq-mas { display: block; margin: 30px auto 0; background: #DA1F26; border: none; color: #fff; font: inherit; font-size: 16px; font-weight: 700; padding: 14px 36px; border-radius: 50px; cursor: pointer; transition: background .2s ease; }
        .eq-mas:hover { background: #b30b13; }
        .eq-estado { text-align: center; color: #767171; font-size: 15px; padding: 46px 20px; background: #fff; border-radius: 22px; margin-top: 22px; }

        .eq .org-embebido { padding: 0; }
        .eq .org-embebido .org-lienzo { margin-top: 22px; }
        @media (max-width: 700px) { .eq-grid { grid-template-columns: 1fr; } .eq-tab { padding: 10px 18px; font-size: 15px; } }
        @media (prefers-reduced-motion: reduce) { .eq-card, .eq-tab, .eq-chip, .eq-mas, .eq-acc a { transition: none; } .eq-card:hover { transform: none; } }
        ${ESTILO_ORGANIGRAMA}
      </style>
      <section class="eq" id="${this._esc(ancla)}">
        <div class="eq-in">
          ${titulo ? `<h2>${this._esc(titulo)}</h2>` : ''}
          ${intro ? `<p class="eq-intro">${this._esc(intro)}</p>` : ''}
          <div class="eq-tabs" role="tablist" aria-label="Vistas del equipo">
            ${hayJefe ? '<button type="button" class="eq-tab" role="tab" id="eq-t-organigrama" data-t="organigrama">Organigrama</button>' : ''}
            <button type="button" class="eq-tab" role="tab" id="eq-t-personas" data-t="personas">Personas</button>
          </div>
          ${hayJefe ? '<div id="eq-p-organigrama" role="tabpanel" hidden><div class="org org-embebido" id="eq-org"></div></div>' : ''}
          <div id="eq-p-personas" role="tabpanel" hidden>
            <div class="eq-barra">
              <input class="eq-buscar" id="eq-buscar" type="search" placeholder="Buscar por nombre, cargo o país..." aria-label="Buscar en el equipo" autocomplete="off" />
              <span class="eq-cuenta" id="eq-cuenta" aria-live="polite"></span>
            </div>
            <div class="eq-chips" id="eq-chips" aria-label="Filtrar por país"></div>
            <div id="eq-contenido"><p class="eq-estado">Cargando el equipo...</p></div>
          </div>
        </div>
      </section>
    `;

    const raiz = this.domElement.querySelector('.eq') as HTMLElement | null;
    if (raiz) {
      raiz.addEventListener('click', (ev: Event) => {
        const t = ev.target as HTMLElement;
        const tab = t.closest('[data-t]') as HTMLElement | null;
        if (tab) { this._activar(tab.getAttribute('data-t') || 'personas'); return; }
        const chip = t.closest('[data-pais]') as HTMLElement | null;
        if (chip) { this._pais = chip.getAttribute('data-pais') || ''; this._visibles = PAGINA; this._pintarPersonas(); return; }
        if (t.closest('.eq-mas')) { this._visibles += PAGINA; this._pintarPersonas(); }
      });
    }
    const q = this.domElement.querySelector('#eq-buscar') as HTMLInputElement | null;
    if (q) {
      q.addEventListener('input', () => {
        if (this._timeout) { window.clearTimeout(this._timeout); }
        this._timeout = window.setTimeout(() => { this._consulta = q.value; this._visibles = PAGINA; this._pintarPersonas(); }, 200);
      });
    }

    if (!this._ancho) { this._ancho = anchoCompleto(this.domElement, '.eq', () => this.displayMode); }
    this._ancho.actualizar();

    this._activar(this._pestana);
    this._cargarPersonas();
  }

  protected onDispose(): void {
    this._turno++;
    if (this._timeout) { window.clearTimeout(this._timeout); }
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
          header: { description: 'Equipo del área (desde el AD de Microsoft 365)' },
          groups: [
            {
              groupName: 'Quiénes forman el equipo',
              groupFields: [
                PropertyPaneTextField('jefeRaiz', { label: 'Correo del jefe raíz (trae a todos los que cuelgan de él)' }),
                PropertyPaneTextField('departamentos', { label: 'Departamentos (palabras del perfil, separadas por coma; ej. comercial, commercial)', multiline: true, rows: 2 }),
                PropertyPaneToggle('arbolEnPersonas', { label: 'Pestaña Personas: incluir a todos los que cuelgan del jefe raíz (desactívalo si el jefe raíz es de muy alto nivel)' }),
                PropertyPaneTextField('dominios', { label: 'Dominios de correo de la empresa (separados por coma)' })
              ]
            },
            {
              groupName: 'Apariencia',
              groupFields: [
                PropertyPaneTextField('titulo', { label: 'Título (vacío = sin título)' }),
                PropertyPaneTextField('intro', { label: 'Texto bajo el título', multiline: true, rows: 2 }),
                PropertyPaneDropdown('vistaInicial', {
                  label: 'Pestaña con la que abre',
                  options: [{ key: 'organigrama', text: 'Organigrama' }, { key: 'personas', text: 'Personas' }]
                }),
                PropertyPaneTextField('urlOrganigrama', { label: 'Dirección de la página Organigrama del Intranet (vacío = la estándar)' }),
                PropertyPaneTextField('ancla', { label: 'Id de la sección para el menú (por defecto: equipo)' })
              ]
            }
          ]
        }
      ]
    };
  }
}
