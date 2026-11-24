import { SPHttpClient, SPHttpClientResponse, MSGraphClientV3 } from '@microsoft/sp-http';

// 👉 Organigrama reutilizable (lo usan la página Organigrama y la pestaña «Organigrama» del Equipo de cada sitio de área).
//    El árbol sale del campo «Administrador» de cada cuenta en Microsoft Entra ID / AD, leído con Microsoft Graph
//    (/users/{id}/manager y /users/{id}/directReports; permiso User.Read.All ya aprobado).
//    Dos modos:
//    - Sin `raiz`: arranca en la persona indicada (o en quien abre la página): se ve su cadena de jefes hasta la cima,
//      los compañeros de cada nivel y su equipo.
//    - Con `soloAbajo`: arranca en esa persona (el responsable del área) y baja; no sube a sus jefes.
//    Clic en una persona = abre o cierra su equipo (se consulta solo al abrir).

export interface IContextoOrganigrama {
  pageContext: { web: { absoluteUrl: string }; user: { email?: string; loginName?: string } };
  spHttpClient: SPHttpClient;
  msGraphClientFactory: { getClient(version: '3'): Promise<MSGraphClientV3> };
}

export interface IOpcionesOrganigrama {
  buscador: boolean;          // caja para saltar a cualquier persona
  botonYo: boolean;           // botón «Mi posición»
  soloAbajo: boolean;         // no subir por la cadena de jefes
  alCambiar?: () => void;     // se llama cuando cambia la altura (para ajustar el ancho completo)
}

interface INodo {
  id: string;
  nombre: string;
  cargo: string;
  depto: string;
  mail: string;
  hijos?: INodo[];
  abierto: boolean;
  cargando: boolean;
}

interface IUsuarioGraph {
  id?: string;
  displayName?: string;
  jobTitle?: string;
  department?: string;
  mail?: string;
  userPrincipalName?: string;
  accountEnabled?: boolean;
  '@odata.type'?: string;
}

const CAMPOS = 'id,displayName,jobTitle,department,mail,userPrincipalName,accountEnabled';
const COLORES = ['#D70D17', '#282323', '#8a1218', '#5b5555', '#b50b13'];
const MAX_NIVELES = 10;      // tope de la cadena de jefes (por si hubiera un ciclo en el directorio)

export const ESTILO_ORGANIGRAMA = `
        .org { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; padding: 28px 20px 48px; color: #282323; box-sizing: border-box; --alto: 26px; --linea: #c9c9cf; }
        .org-cab { max-width: 1240px; margin: 0 auto; }
        .org h2 { margin: 0; font-size: clamp(30px, 3.4vw, 44px); line-height: 1.08; font-weight: 700; letter-spacing: -.01em; color: #313131; }
        .org-intro { margin: 10px 0 0; max-width: 780px; font-size: 17px; line-height: 1.5; color: #4a4a4a; }
        .org-barra { display: flex; flex-wrap: wrap; gap: 12px; align-items: flex-start; margin-top: 22px; }
        .org-buscar-caja { position: relative; flex: 1 1 320px; max-width: 520px; }
        .org-buscar { width: 100%; box-sizing: border-box; padding: 14px 20px; font-size: 16px; font-family: inherit; border: 2px solid transparent; border-radius: 50px; background: #fff; box-shadow: 0 2px 10px rgba(0,0,0,.08); color: #282323; }
        .org-buscar:focus { outline: none; border-color: #DA1F26; }
        .org-resultados { position: absolute; z-index: 20; left: 0; right: 0; top: calc(100% + 6px); background: #fff; border-radius: 18px; box-shadow: 0 14px 34px rgba(0,0,0,.18); padding: 6px; max-height: 340px; overflow: auto; }
        .org-resultados[hidden] { display: none; }
        .org-res { display: flex; flex-direction: column; align-items: flex-start; gap: 2px; width: 100%; text-align: left; border: none; background: transparent; padding: 10px 14px; border-radius: 12px; cursor: pointer; font-family: inherit; color: #282323; }
        .org-res:hover, .org-res:focus-visible { background: #F4F4F6; outline: none; }
        .org-res b { font-size: 14px; } .org-res span { font-size: 12px; color: #6a6a6a; }
        .org-sin { margin: 0; padding: 12px 14px; font-size: 13px; color: #767171; }
        .org-yo { padding: 13px 24px; font-size: 14px; font-weight: 700; font-family: inherit; color: #fff; background: #DA1F26; border: none; border-radius: 50px; cursor: pointer; transition: background .2s ease; }
        .org-yo:hover { background: #b30b13; }
        .org-yo:focus-visible, .org-btn:focus-visible, .org-ico:focus-visible { outline: 3px solid #D70D17; outline-offset: 2px; }
        .org-ayuda { margin: 14px 0 0; font-size: 13px; color: #767171; }

        .org-lienzo { margin-top: 18px; overflow: auto; padding: 18px 8px 40px; background: #fff; border-radius: 24px; min-height: 260px; }
        .org-arbol { display: inline-block; min-width: 100%; }
        .org-estado { text-align: center; color: #767171; font-size: 15px; padding: 70px 20px; }

        /* Árbol: cada <li> es una persona; las líneas se dibujan con ::before/::after */
        .org-arbol ul { display: flex; justify-content: center; list-style: none; margin: 0; padding: var(--alto) 0 0; position: relative; }
        .org-arbol ul.org-raiz { padding-top: 0; }
        .org-arbol li { position: relative; display: flex; flex-direction: column; align-items: center; padding: var(--alto) 9px 0; }
        .org-arbol ul.org-raiz > li { padding-top: 0; }
        .org-arbol li::before, .org-arbol li::after { content: ''; position: absolute; top: 0; right: 50%; width: 50%; height: var(--alto); border-top: 2px solid var(--linea); }
        .org-arbol li::after { right: auto; left: 50%; border-left: 2px solid var(--linea); }
        .org-arbol ul.org-raiz > li::before, .org-arbol ul.org-raiz > li::after { display: none; }
        .org-arbol li:only-child::before { display: none; }
        .org-arbol li:only-child::after { width: 0; border-top: none; }
        .org-arbol li:first-child::before, .org-arbol li:last-child::after { border: 0 none; }
        .org-arbol li:last-child::before { border-right: 2px solid var(--linea); border-radius: 0 12px 0 0; }
        .org-arbol li:first-child::after { border-radius: 12px 0 0 0; }
        .org-arbol ul ul::before { content: ''; position: absolute; top: 0; left: 50%; height: var(--alto); border-left: 2px solid var(--linea); }

        .org-nodo { position: relative; width: 208px; box-sizing: border-box; display: flex; flex-direction: column; align-items: center; gap: 4px; text-align: center;
          background: #F7F7F8; border: 2px solid transparent; border-radius: 18px; padding: 16px 12px 22px; transition: box-shadow .2s ease, background .2s ease, transform .2s ease; }
        .org-nodo[data-act] { cursor: pointer; }
        .org-nodo:hover { background: #fff; box-shadow: 0 10px 24px rgba(0,0,0,.13); transform: translateY(-2px); }
        .org-foco { background: #fff; border-color: #D70D17; box-shadow: 0 10px 26px rgba(215,13,23,.22); }
        .org-av { width: 56px; height: 56px; border-radius: 50%; object-fit: cover; color: #fff; font-weight: 700; font-size: 19px; display: flex; align-items: center; justify-content: center; flex: 0 0 auto; }
        .org-nombre { font-size: 14px; font-weight: 700; line-height: 1.2; color: #282323; margin-top: 4px; overflow-wrap: anywhere; }
        .org-cargo { font-size: 12px; line-height: 1.3; color: #5b5b5b; display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical; overflow: hidden; }
        .org-dep { font-size: 11px; font-weight: 600; color: #767171; background: #ececec; border-radius: 10px; padding: 2px 9px; }
        .org-acc { display: flex; gap: 6px; margin-top: 6px; }
        .org-ico { width: 30px; height: 30px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; background: #fff; border: 1px solid #dcdcdc; color: #282323; transition: background .2s ease, color .2s ease, border-color .2s ease; }
        .org-ico:hover { background: #D70D17; border-color: #D70D17; color: #fff; }
        .org-ico svg { width: 15px; height: 15px; fill: none; stroke: currentColor; stroke-width: 2; stroke-linecap: round; stroke-linejoin: round; }
        .org-btn { position: absolute; left: 50%; bottom: -13px; transform: translateX(-50%); z-index: 2; display: inline-flex; align-items: center; gap: 5px; min-width: 28px; height: 28px; padding: 0 9px;
          border-radius: 50px; border: 2px solid #D70D17; background: #fff; color: #D70D17; font-size: 15px; font-weight: 700; font-family: inherit; line-height: 1; cursor: pointer; justify-content: center; transition: background .2s ease, color .2s ease; }
        .org-btn b { font-size: 12px; }
        .org-btn:hover, .org-btn[aria-expanded="true"] { background: #D70D17; color: #fff; }
        .org-btn-carga { cursor: default; letter-spacing: 1px; }

        @media (max-width: 700px) { .org { padding: 20px 12px 36px; } .org-nodo { width: 176px; } .org-yo { width: 100%; } }
        @media (prefers-reduced-motion: reduce) { .org-nodo, .org-btn, .org-ico, .org-yo { transition: none; } .org-nodo:hover { transform: none; } }
`;

export class OrganigramaVista {
  private _raiz: INodo | undefined;
  private _foco = '';
  private _fotos: { [id: string]: string } = {};
  private _pidiendoFoto: { [id: string]: boolean } = {};
  private _graph: Promise<MSGraphClientV3> | undefined;
  private _timeout: number | undefined;
  private _carga = 0;
  private _host: HTMLElement | undefined;

  private _ctx: IContextoOrganigrama;
  private _op: IOpcionesOrganigrama;

  public constructor(ctx: IContextoOrganigrama, op: IOpcionesOrganigrama) {
    this._ctx = ctx;
    this._op = op;
  }

  // ------------------------------------------------------------------ utilidades

  private _esc(valor: unknown): string {
    return String(valor === undefined || valor === null ? '' : valor)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  private _iniciales(nombre: string): string {
    return nombre.split(/\s+/).filter(Boolean).slice(0, 2).map(p => p.charAt(0).toUpperCase()).join('');
  }

  private _color(nombre: string): string {
    let h = 0;
    for (let i = 0; i < nombre.length; i++) { h = (h * 31 + nombre.charCodeAt(i)) % 997; }
    return COLORES[h % COLORES.length];
  }

  private _graphCliente(): Promise<MSGraphClientV3> {
    if (!this._graph) { this._graph = this._ctx.msGraphClientFactory.getClient('3'); }
    return this._graph;
  }

  private _aNodo(u: IUsuarioGraph): INodo {
    return {
      id: u.id || '',
      nombre: (u.displayName || '').trim(),
      cargo: (u.jobTitle || '').trim(),
      depto: (u.department || '').trim(),
      mail: (u.mail || u.userPrincipalName || '').trim(),
      abierto: false,
      cargando: false
    };
  }

  private _cambio(): void { if (this._op.alCambiar) { this._op.alCambiar(); } }

  public miCorreo(): string {
    return (this._ctx.pageContext.user.email || this._ctx.pageContext.user.loginName || '').trim();
  }

  // ------------------------------------------------------------------ Graph

  // Busca a la persona por UPN/id y, si no aparece, por su correo (en STEN el correo y el UPN pueden ser distintos:
  // p. ej. correo rbarrufet@… y UPN ramon@…, por eso /users/{correo} da 404).
  private _usuario(clave: string): Promise<INodo> {
    return this._graphCliente()
      .then(c => c.api(`/users/${encodeURIComponent(clave)}`).select(CAMPOS).get()
        .catch(() => c.api('/users').filter(`mail eq '${clave.replace(/'/g, "''")}'`).select(CAMPOS).get()
          .then((r: { value?: IUsuarioGraph[] }) => {
            if (!r.value || !r.value.length) { throw new Error('Usuario no encontrado: ' + clave); }
            return r.value[0];
          })))
      .then((u: IUsuarioGraph) => this._aNodo(u));
  }

  private _jefe(id: string): Promise<INodo | undefined> {
    return this._graphCliente()
      .then(c => c.api(`/users/${encodeURIComponent(id)}/manager`).select(CAMPOS).get())
      .then((u: IUsuarioGraph) => (u && u.id) ? this._aNodo(u) : undefined)
      .catch(() => undefined);                       // 404 = no tiene jefe (es la cima)
  }

  private _equipo(id: string): Promise<INodo[]> {
    return this._graphCliente()
      .then(c => c.api(`/users/${encodeURIComponent(id)}/directReports`).select(CAMPOS).top(100).get())
      .then((r: { value?: IUsuarioGraph[] }) => (r.value || [])
        .filter(u => (!u['@odata.type'] || u['@odata.type'] === '#microsoft.graph.user') && u.id && u.accountEnabled !== false && !!u.displayName
          && !/\((antiguo|antigua|baja)\)/i.test(u.displayName || ''))
        .map(u => this._aNodo(u))
        .sort((a, b) => a.nombre.localeCompare(b.nombre, 'es')))
      .catch(() => []);
  }

  // Sube por la cadena de jefes hasta la cima.
  private _cadena(acumulada: INodo[]): Promise<INodo[]> {
    if (acumulada.length > MAX_NIVELES) { return Promise.resolve(acumulada); }
    return this._jefe(acumulada[0].id).then(j => {
      if (!j || acumulada.some(n => n.id === j.id)) { return acumulada; }
      return this._cadena([j].concat(acumulada));
    });
  }

  // Carga el árbol de una persona.
  public mostrar(clave: string): void {
    const turno = ++this._carga;
    this._estado('Cargando el organigrama...');
    this._usuario(clave)
      .then(foco => (this._op.soloAbajo ? Promise.resolve([foco]) : this._cadena([foco])).then(cadena => ({ foco, cadena })))
      .then(({ foco, cadena }) => Promise.all(cadena.map(n => this._equipo(n.id))).then(equipos => ({ foco, cadena, equipos })))
      .then(({ foco, cadena, equipos }) => {
        if (turno !== this._carga) { return; }
        cadena.forEach((n, i) => {
          const siguiente = cadena[i + 1];
          let lista = equipos[i].map(h => (siguiente && h.id === siguiente.id) ? siguiente : h);
          if (siguiente && !lista.some(h => h.id === siguiente.id)) { lista = lista.concat([siguiente]); }
          n.hijos = lista;
          n.abierto = true;
        });
        this._foco = foco.id;
        this._raiz = cadena[0];
        this._pintar(true);
      })
      .catch((error) => {
        if (turno !== this._carga) { return; }
        console.error('Error cargando el organigrama:', error);
        this._estado('No se pudo cargar el organigrama de esa persona. Puede que su cuenta no tenga jefe o equipo asignado en el directorio.');
      });
  }

  private _buscarNodo(n: INodo | undefined, id: string): INodo | undefined {
    if (!n) { return undefined; }
    if (n.id === id) { return n; }
    for (let i = 0; n.hijos && i < n.hijos.length; i++) {
      const r = this._buscarNodo(n.hijos[i], id);
      if (r) { return r; }
    }
    return undefined;
  }

  private _alternar(id: string): void {
    const n = this._buscarNodo(this._raiz, id);
    if (!n || n.cargando) { return; }
    if (n.hijos !== undefined) {
      if (n.hijos.length) { n.abierto = !n.abierto; this._pintar(false); }
      return;
    }
    n.cargando = true;
    this._pintar(false);
    void this._equipo(n.id).then(lista => {
      n.hijos = lista;
      n.abierto = lista.length > 0;
      n.cargando = false;
      this._pintar(false);
    });
  }

  // ------------------------------------------------------------------ fotos

  private _cargarFoto(n: INodo): void {
    if (!this._host || this._fotos[n.id] || this._pidiendoFoto[n.id]) { return; }
    this._pidiendoFoto[n.id] = true;
    this._graphCliente()
      .then(c => c.api(`/users/${encodeURIComponent(n.id)}/photo/$value`).responseType('blob' as unknown as never).get())
      .then((blob: Blob) => {
        this._fotos[n.id] = URL.createObjectURL(blob);
        if (!this._host) { return; }
        const nodos = this._host.querySelectorAll('.org-av[data-id]');
        for (let i = 0; i < nodos.length; i++) {
          const el = nodos[i] as HTMLElement;
          if (el.getAttribute('data-id') === n.id) {
            const img = document.createElement('img');
            img.className = 'org-av';
            img.alt = '';
            img.src = this._fotos[n.id];
            if (el.parentNode) { el.parentNode.replaceChild(img, el); }
          }
        }
      })
      .catch(() => { /* sin foto: se queda el círculo con iniciales */ });
  }

  private _pedirFotos(n: INodo | undefined): void {
    if (!n) { return; }
    this._cargarFoto(n);
    if (n.abierto && n.hijos) { n.hijos.forEach(h => this._pedirFotos(h)); }
  }

  // ------------------------------------------------------------------ dibujo

  private _htmlNodo(n: INodo): string {
    const foto = this._fotos[n.id];
    const avatar = foto
      ? `<img class="org-av" src="${this._esc(foto)}" alt="" />`
      : `<span class="org-av" data-id="${this._esc(n.id)}" style="background:${this._color(n.nombre)}">${this._esc(this._iniciales(n.nombre))}</span>`;
    const total = n.hijos ? n.hijos.length : -1;
    let boton = '';
    if (n.cargando) {
      boton = `<span class="org-btn org-btn-carga" role="status" aria-label="Cargando equipo">···</span>`;
    } else if (total !== 0) {
      boton = `<button type="button" class="org-btn" data-act="alternar" data-id="${this._esc(n.id)}" aria-expanded="${n.abierto ? 'true' : 'false'}" ` +
        `title="${n.abierto ? 'Ocultar equipo' : 'Ver equipo'}">${n.abierto ? '−' : '+'}${total > 0 ? `<b>${total}</b>` : ''}</button>`;
    }
    const chat = n.mail
      ? `<a class="org-ico" href="https://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(n.mail)}" target="_blank" rel="noopener noreferrer" title="Chat en Teams" aria-label="Chat en Teams con ${this._esc(n.nombre)}">
           <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M21 12a8 8 0 0 1-11.6 7.1L4 20l1-4.6A8 8 0 1 1 21 12z"/></svg></a>
         <a class="org-ico" href="mailto:${this._esc(n.mail)}" title="Enviar correo" aria-label="Enviar correo a ${this._esc(n.nombre)}">
           <svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 7l9 6 9-6"/></svg></a>`
      : '';
    return `
      <div class="org-nodo${n.id === this._foco ? ' org-foco' : ''}" id="org-n-${this._esc(n.id)}"${total !== 0 ? ` data-act="alternar" data-id="${this._esc(n.id)}"` : ''}>
        ${avatar}
        <span class="org-nombre">${this._esc(n.nombre)}</span>
        ${n.cargo ? `<span class="org-cargo">${this._esc(n.cargo)}</span>` : ''}
        ${n.depto ? `<span class="org-dep">${this._esc(n.depto)}</span>` : ''}
        ${chat ? `<span class="org-acc">${chat}</span>` : ''}
        ${boton}
      </div>`;
  }

  private _htmlArbol(n: INodo): string {
    const hijos = (n.abierto && n.hijos && n.hijos.length) ? `<ul>${n.hijos.map(h => this._htmlArbol(h)).join('')}</ul>` : '';
    return `<li>${this._htmlNodo(n)}${hijos}</li>`;
  }

  private _estado(texto: string): void {
    const c = this._host ? this._host.querySelector('#org-lienzo') : null;
    if (c) { c.innerHTML = `<p class="org-estado">${this._esc(texto)}</p>`; }
    this._cambio();
  }

  private _pintar(centrar: boolean): void {
    const c = this._host ? this._host.querySelector('#org-lienzo') as HTMLElement | null : null;
    if (!c || !this._raiz) { return; }
    const x = c.scrollLeft, y = c.scrollTop;
    c.innerHTML = `<div class="org-arbol"><ul class="org-raiz">${this._htmlArbol(this._raiz)}</ul></div>`;
    c.scrollLeft = x; c.scrollTop = y;
    if (centrar && this._host) {
      const el = this._host.querySelector(`#org-n-${this._foco}`) as HTMLElement | null;
      if (el) {
        const r = el.getBoundingClientRect(), cr = c.getBoundingClientRect();
        c.scrollLeft = c.scrollLeft + (r.left - cr.left) - (c.clientWidth / 2) + (r.width / 2);
      }
    }
    this._pedirFotos(this._raiz);
    this._cambio();
  }

  // ------------------------------------------------------------------ buscador

  private _buscar(termino: string): void {
    const lista = this._host ? this._host.querySelector('#org-resultados') as HTMLElement | null : null;
    if (!lista) { return; }
    if (this._timeout) { window.clearTimeout(this._timeout); }
    if (termino.trim().length < 2) { lista.innerHTML = ''; lista.setAttribute('hidden', ''); return; }
    this._timeout = window.setTimeout(() => {
      const props = encodeURIComponent('PreferredName,WorkEmail,JobTitle,Department');
      const url = `${this._ctx.pageContext.web.absoluteUrl}/_api/search/query?querytext='${encodeURIComponent(termino.trim() + '*')}'` +
        `&sourceid='b09a7990-05ea-4af9-81ef-edfab16c4e31'&selectproperties='${props}'&rowlimit=8`;
      this._ctx.spHttpClient.get(url, SPHttpClient.configurations.v1)
        .then((r: SPHttpClientResponse) => { if (!r.ok) { throw new Error('HTTP ' + r.status); } return r.json(); })
        .then((d: { PrimaryQueryResult?: { RelevantResults?: { Table?: { Rows?: Array<{ Cells: Array<{ Key: string; Value: string }> }> } } } }) => {
          const filas = (d.PrimaryQueryResult && d.PrimaryQueryResult.RelevantResults && d.PrimaryQueryResult.RelevantResults.Table && d.PrimaryQueryResult.RelevantResults.Table.Rows) || [];
          const gente = filas.map(f => {
            const g = (k: string): string => { const c = f.Cells.filter(x => x.Key === k)[0]; return c ? (c.Value || '') : ''; };
            return { nombre: g('PreferredName'), mail: g('WorkEmail'), cargo: g('JobTitle'), depto: g('Department') };
          }).filter(p => !!p.nombre && /^[^\s@<>"']+@[^\s@<>"']+$/.test(p.mail));
          lista.innerHTML = gente.length
            ? gente.map(p => `<button type="button" class="org-res" data-act="ir" data-mail="${this._esc(p.mail)}"><b>${this._esc(p.nombre)}</b><span>${this._esc([p.cargo, p.depto].filter(Boolean).join(' · '))}</span></button>`).join('')
            : '<p class="org-sin">Nadie coincide con tu búsqueda.</p>';
          lista.removeAttribute('hidden');
        })
        .catch(() => { lista.innerHTML = '<p class="org-sin">No se pudo buscar.</p>'; lista.removeAttribute('hidden'); });
    }, 300);
  }

  // ------------------------------------------------------------------ montaje

  // Dibuja la barra (buscador / «Mi posición») y el lienzo dentro de `host`. No pide datos: después se llama a mostrar().
  public montar(host: HTMLElement): void {
    this._host = host;
    const barra = (this._op.buscador || this._op.botonYo) ? `
      <div class="org-barra">
        ${this._op.buscador ? `<div class="org-buscar-caja">
          <input class="org-buscar" id="org-buscar" type="search" placeholder="Buscar una persona para ver su lugar en el organigrama..." aria-label="Buscar una persona" autocomplete="off" />
          <div class="org-resultados" id="org-resultados" hidden></div>
        </div>` : ''}
        ${this._op.botonYo ? '<button type="button" class="org-yo" data-act="yo">Mi posición</button>' : ''}
      </div>` : '';
    host.innerHTML = `${barra}<div class="org-lienzo" id="org-lienzo"><p class="org-estado">Cargando el organigrama...</p></div>`;

    host.addEventListener('click', (ev: Event) => {
      const t = ev.target as HTMLElement;
      if (t.closest('a')) { return; }                                  // enlaces de chat y correo: se dejan pasar
      const el = t.closest('[data-act]') as HTMLElement | null;
      if (!el) {
        const res = host.querySelector('#org-resultados') as HTMLElement | null;
        if (res && !t.closest('.org-buscar-caja')) { res.setAttribute('hidden', ''); }
        return;
      }
      const acc = el.getAttribute('data-act');
      if (acc === 'alternar') { this._alternar(el.getAttribute('data-id') || ''); }
      else if (acc === 'yo') { this.mostrar(this.miCorreo()); }
      else if (acc === 'ir') {
        const res = host.querySelector('#org-resultados') as HTMLElement | null;
        if (res) { res.setAttribute('hidden', ''); }
        const q = host.querySelector('#org-buscar') as HTMLInputElement | null;
        if (q) { q.value = ''; }
        this.mostrar(el.getAttribute('data-mail') || '');
      }
    });
    const q = host.querySelector('#org-buscar') as HTMLInputElement | null;
    if (q) { q.addEventListener('input', () => this._buscar(q.value)); }
  }

  public estado(texto: string): void { this._estado(texto); }

  public liberar(): void {
    if (this._timeout) { window.clearTimeout(this._timeout); }
    this._carga++;
  }
}
