import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export interface IDocumentosCarpetasWebPartProps {
  nombreBiblioteca: string;
  carpetaInicial: string;
  titulo: string;
  textoIntro: string;
}

interface ICarpeta {
  Name: string;
  ServerRelativeUrl: string;
  ItemCount: number;
  TimeLastModified: string;
}

interface IArchivo {
  Name: string;
  ServerRelativeUrl: string;
  Length: string;
  TimeLastModified: string;
}

interface IResultadoBusqueda {
  titulo: string;
  ruta: string;
  ext: string;
  fecha: string;
  carpeta: string;
}

const POR_PAGINA = 60;

export default class DocumentosCarpetasWebPart extends BaseClientSideWebPart<IDocumentosCarpetasWebPartProps> {

  // 👉 Navegador de carpetas de una biblioteca de SharePoint: muestra la estructura TAL CUAL está
  //    (carpetas y subcarpetas), con migas de pan, buscador por carpeta y búsqueda en toda la biblioteca.
  //    No hace falta etiquetar ni clasificar nada: se suben las carpetas a la biblioteca y ya aparecen.

  private _raiz = '';            // ruta relativa al servidor de la carpeta inicial que se muestra
  private _raizNombre = '';
  private _ruta = '';            // carpeta que se está viendo
  private _carpetas: ICarpeta[] = [];
  private _archivos: IArchivo[] = [];
  private _consulta = '';
  private _orden = 'nombre';
  private _visibles = POR_PAGINA;
  private _global: IResultadoBusqueda[] | null = null;
  private _globalConsulta = '';
  private _globalCargando = false;
  private _cargandoRuta = '';
  private _error = '';
  private _clicRegistrado = false;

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

  // Codifica una ruta de servidor para usarla en una URL (conserva las barras, codifica espacios, #, &, %, tildes...).
  private _encRuta(ruta: string): string {
    return encodeURIComponent(ruta).replace(/%2F/gi, '/');
  }

  private _ext(nombre: string): string {
    const i = nombre.lastIndexOf('.');
    return i > 0 ? nombre.slice(i + 1).toLowerCase() : '';
  }

  private _colorExt(ext: string): string {
    const e = (ext || '').toLowerCase();
    if (e === 'pdf') { return '#D70D17'; }
    if (e === 'doc' || e === 'docx' || e === 'dotx' || e === 'rtf') { return '#2b579a'; }
    if (e === 'xls' || e === 'xlsx' || e === 'xlsm' || e === 'csv') { return '#217346'; }
    if (e === 'ppt' || e === 'pptx' || e === 'potx') { return '#c2491d'; }
    if (e === 'zip' || e === 'rar' || e === '7z') { return '#7a6a3a'; }
    if (e === 'png' || e === 'jpg' || e === 'jpeg' || e === 'gif') { return '#6b4c9a'; }
    return '#767171';
  }

  private _enlaceArchivo(rutaServidor: string): string {
    const ext = this._ext(rutaServidor);
    const office = ['doc', 'docx', 'xls', 'xlsx', 'xlsm', 'ppt', 'pptx', 'dotx', 'potx'].indexOf(ext) !== -1;
    const url = this._encRuta(rutaServidor);
    return office ? `${url}?web=1` : url;
  }

  private _fecha(iso: string): string {
    const d = new Date(iso);
    return isNaN(d.getTime()) ? '' : d.toLocaleDateString('es-ES', { day: 'numeric', month: 'short', year: 'numeric' });
  }

  private _tamano(bytes: string): string {
    const n = Number(bytes);
    if (!n || isNaN(n)) { return ''; }
    if (n < 1024) { return `${n} B`; }
    if (n < 1024 * 1024) { return `${Math.round(n / 1024)} KB`; }
    return `${(n / (1024 * 1024)).toFixed(1)} MB`;
  }

  private _comparar(a: string, b: string): number {
    return a.localeCompare(b, 'es', { numeric: true, sensitivity: 'base' });
  }

  private _iconoCarpeta(): string {
    return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 7a2 2 0 0 1 2-2h3l2 2h7a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V7z"/></svg>';
  }

  // ---------- armado ----------
  public render(): void {
    const titulo = this.properties.titulo || 'Documentos';
    const intro = this.properties.textoIntro || '';

    this.domElement.innerHTML = `
      <style>
        .dc { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; max-width: 1200px; margin: 0 auto; padding: 24px 16px 44px; color: #282323; box-sizing: border-box; }
        .dc h2 { margin: 0; font-size: 40px; font-weight: 700; letter-spacing: -.01em; color: #313131; }
        .dc-intro { margin: 8px 0 18px; font-size: 18px; color: #4a4a4a; line-height: 1.5; }
        .dc-buscador { display: flex; gap: 8px; margin: 16px 0 14px; flex-wrap: wrap; }
        .dc-buscador input { flex: 1; min-width: 200px; box-sizing: border-box; padding: 12px 14px; font-size: 15px; font-family: inherit; border: 1px solid #cfcfcf; border-radius: 14px; }
        .dc-buscador input:focus { outline: 2px solid #D70D17; outline-offset: 1px; border-color: #D70D17; }
        .dc-buscador select { padding: 0 12px; font-size: 14px; font-family: inherit; border: 1px solid #cfcfcf; border-radius: 14px; background: #fff; color: #313131; }
        .dc-btn { padding: 12px 20px; font-size: 14px; font-weight: 700; font-family: inherit; color: #fff; background: #D70D17; border: 0; border-radius: 50px; cursor: pointer; white-space: nowrap; }
        .dc-btn:hover { background: #282323; }
        .dc-migas { display: flex; flex-wrap: wrap; align-items: center; gap: 4px; margin: 0 0 16px; font-size: 14px; }
        .dc-miga { background: none; border: 0; padding: 4px 6px; font-family: inherit; font-size: 14px; color: #D70D17; font-weight: 700; cursor: pointer; border-radius: 8px; }
        .dc-miga:hover { background: #fdecec; }
        .dc-miga-actual { padding: 4px 6px; font-weight: 700; color: #313131; }
        .dc-sep { color: #9a9a9a; }
        .dc-carpetas { display: grid; grid-template-columns: repeat(auto-fill, minmax(260px, 1fr)); gap: 16px; margin-bottom: 28px; }
        .dc-carpeta { display: flex; align-items: center; gap: 14px; text-align: left; font-family: inherit; background: #fff; border: 0; border-radius: 20px; padding: 20px; cursor: pointer; text-decoration: none; color: inherit; transition: box-shadow .2s ease, transform .2s ease; }
        .dc-carpeta:hover { box-shadow: 0 8px 22px rgba(0,0,0,.14); transform: translateY(-3px); }
        .dc-carpeta:focus-visible { outline: 3px solid #D70D17; outline-offset: 2px; }
        .dc-carpeta-ico { flex: 0 0 auto; width: 52px; height: 52px; border-radius: 14px; background: #D70D17; color: #fff; display: flex; align-items: center; justify-content: center; }
        .dc-carpeta-ico svg { width: 28px; height: 28px; }
        .dc-carpeta-nombre { font-size: 18px; font-weight: 700; color: #282323; overflow-wrap: anywhere; line-height: 1.2; }
        .dc-carpeta-meta { font-size: 13px; color: #767171; margin-top: 4px; }
        .dc-cab { display: flex; flex-wrap: wrap; align-items: baseline; justify-content: space-between; gap: 8px; margin: 0 0 10px; }
        .dc-cab h3 { margin: 0; font-size: 20px; color: #282323; }
        .dc-link { background: none; border: 0; padding: 0; font-family: inherit; font-size: 13px; font-weight: 700; color: #D70D17; cursor: pointer; }
        .dc-link:hover { text-decoration: underline; }
        .dc-lista { background: #fff; border-radius: 20px; overflow: hidden; margin-bottom: 24px; }
        .dc-fila { display: flex; align-items: center; gap: 14px; padding: 12px 18px; text-decoration: none; color: inherit; border: 0; border-top: 1px solid #f0f0f0; width: 100%; box-sizing: border-box; background: none; font-family: inherit; text-align: left; cursor: pointer; }
        .dc-fila:first-child { border-top: 0; }
        .dc-fila:hover { background: #fdf3f3; }
        .dc-fila:focus-visible { outline: 3px solid #D70D17; outline-offset: -3px; }
        .dc-ext { flex: 0 0 auto; min-width: 42px; text-align: center; font-size: 11px; font-weight: 700; letter-spacing: .03em; color: #fff; border-radius: 5px; padding: 6px 4px; text-transform: uppercase; }
        .dc-fila-ico { flex: 0 0 auto; width: 42px; height: 30px; display: flex; align-items: center; justify-content: center; color: #D70D17; }
        .dc-fila-ico svg { width: 26px; height: 26px; }
        .dc-fila-texto { flex: 1; min-width: 0; }
        .dc-fila-nombre { font-size: 15px; font-weight: 600; color: #282323; overflow-wrap: anywhere; }
        .dc-fila-meta { font-size: 12px; color: #767171; margin-top: 3px; }
        .dc-chip { flex: 0 0 auto; font-size: 11px; font-weight: 700; color: #D70D17; background: #fdecec; border-radius: 10px; padding: 3px 10px; }
        .dc-estado { text-align: center; color: #767171; font-size: 14px; padding: 26px 12px; }
        .dc-mas { text-align: center; margin: -8px 0 24px; }
        @media (max-width: 700px) {
          .dc { padding: 16px 12px 36px; }
          .dc h2 { font-size: 30px; }
          .dc-carpetas { grid-template-columns: 1fr; gap: 10px; }
          .dc-carpeta { padding: 14px; }
          .dc-fila { padding: 10px 12px; gap: 10px; }
          .dc-chip { display: none; }
        }
      </style>
      <div class="dc">
        <h2>${this._esc(titulo)}</h2>
        ${intro ? `<p class="dc-intro">${this._esc(intro)}</p>` : ''}
        <div class="dc-buscador">
          <input id="dc-q" type="search" placeholder="Filtrar esta carpeta, o escribe y pulsa Enter para buscar en todo..." aria-label="Buscar documentos" />
          <select id="dc-orden" aria-label="Ordenar por"><option value="nombre">Ordenar: nombre</option><option value="fecha">Ordenar: más recientes</option></select>
          <button class="dc-btn" id="dc-global-btn" type="button">Buscar en todo</button>
        </div>
        <nav class="dc-migas" id="dc-migas" aria-label="Ruta"></nav>
        <div id="dc-contenido"><p class="dc-estado">Cargando documentos...</p></div>
      </div>
    `;

    const q = this.domElement.querySelector('#dc-q') as HTMLInputElement | null;
    if (q) {
      q.addEventListener('input', () => {
        this._consulta = q.value;
        this._global = null;
        this._visibles = POR_PAGINA;
        this._pintar();
      });
      q.addEventListener('keydown', (ev: KeyboardEvent) => { if (ev.key === 'Enter') { this._buscarGlobal(); } });
    }
    const btn = this.domElement.querySelector('#dc-global-btn');
    if (btn) { btn.addEventListener('click', () => this._buscarGlobal()); }
    const ord = this.domElement.querySelector('#dc-orden') as HTMLSelectElement | null;
    if (ord) {
      ord.addEventListener('change', () => { this._orden = ord.value; this._visibles = POR_PAGINA; this._pintar(); });
    }
    if (!this._clicRegistrado) {
      this._clicRegistrado = true;
      this.domElement.addEventListener('click', (ev: MouseEvent) => {
      const el = (ev.target as HTMLElement).closest('[data-ruta]') as HTMLElement | null;
      if (el && this.domElement.contains(el)) {
        ev.preventDefault();
        const ruta = el.getAttribute('data-ruta') || '';
        this._irA(ruta);
      }
      const mas = (ev.target as HTMLElement).closest('[data-mas]');
      if (mas) { this._visibles += POR_PAGINA; this._pintar(); }
      });
    }

    window.removeEventListener('hashchange', this._alCambiarHash);
    window.addEventListener('hashchange', this._alCambiarHash);

    this._iniciar();
  }

  // ---------- navegación ----------
  private _alCambiarHash = (): void => {
    const ruta = this._rutaDelHash() || this._raiz;
    if (ruta && ruta !== this._ruta) { this._abrir(ruta); }
  };

  private _rutaDelHash(): string {
    const m = /[#&]carpeta=([^&]+)/.exec(window.location.hash || '');
    if (!m) { return ''; }
    try {
      const ruta = decodeURIComponent(m[1]);
      return this._dentroDeRaiz(ruta) ? ruta : '';
    } catch (e) { return ''; }
  }

  private _dentroDeRaiz(ruta: string): boolean {
    const r = ruta.replace(/\/+$/, '').toLowerCase();
    const base = this._raiz.replace(/\/+$/, '').toLowerCase();
    return !!base && (r === base || r.indexOf(base + '/') === 0) && r.split('/').indexOf('..') === -1;
  }

  private _irA(ruta: string): void {
    if (!this._dentroDeRaiz(ruta)) { return; }
    if (this.displayMode !== DisplayMode.Edit) {
      const nuevo = ruta === this._raiz ? '' : '#carpeta=' + encodeURIComponent(ruta);
      if (nuevo !== (window.location.hash || '')) {
        // Cambiar el hash dispara "hashchange" y abre la carpeta; así el botón "Atrás" del navegador funciona.
        window.location.hash = nuevo;
        return;
      }
    }
    this._abrir(ruta);
  }

  private _get<T>(endpoint: string): Promise<T> {
    return this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1, {
      headers: { 'Accept': 'application/json;odata=nometadata' }
    }).then((r: SPHttpClientResponse) => {
      if (!r.ok) { throw new Error(String(r.status)); }
      return r.json() as Promise<T>;
    });
  }

  private _iniciar(): void {
    const web = this.context.pageContext.web.absoluteUrl;
    const nombre = (this.properties.nombreBiblioteca || 'Documentos').replace(/'/g, "''");
    this._get<{ ServerRelativeUrl: string }>(`${web}/_api/web/lists/getbytitle('${encodeURIComponent(nombre)}')/rootFolder?$select=ServerRelativeUrl`)
      .then(r => {
        const inicial = (this.properties.carpetaInicial || '').trim().replace(/^\/+|\/+$/g, '');
        this._raiz = inicial ? `${r.ServerRelativeUrl}/${inicial}` : r.ServerRelativeUrl;
        this._raizNombre = this.properties.titulo || 'Documentos';
        const deHash = this._rutaDelHash();
        this._abrir(deHash || this._raiz);
      })
      .catch(() => {
        this._error = `No se encontró la biblioteca «${this.properties.nombreBiblioteca || 'Documentos'}» en este sitio.`;
        this._pintar();
      });
  }

  private _abrir(ruta: string): void {
    const web = this.context.pageContext.web.absoluteUrl;
    const enc = encodeURIComponent(ruta.replace(/'/g, "''")).replace(/%2F/gi, '/');
    const base = `${web}/_api/web/GetFolderByServerRelativePath(decodedurl='${enc}')`;
    this._cargandoRuta = ruta;
    this._error = '';
    this._consulta = '';
    this._global = null;
    this._visibles = POR_PAGINA;
    const q = this.domElement.querySelector('#dc-q') as HTMLInputElement | null;
    if (q) { q.value = ''; }
    this._pintar();

    Promise.all([
      this._get<{ value: ICarpeta[] }>(`${base}/Folders?$select=Name,ServerRelativeUrl,ItemCount,TimeLastModified&$top=1000`),
      this._get<{ value: IArchivo[] }>(`${base}/Files?$select=Name,ServerRelativeUrl,Length,TimeLastModified&$top=2000`)
    ]).then(([c, a]) => {
      if (this._cargandoRuta !== ruta) { return; }   // se pidió otra carpeta mientras tanto
      this._ruta = ruta;
      this._carpetas = c.value.filter(f => f.Name !== 'Forms' && f.Name.charAt(0) !== '_' && f.Name.charAt(0) !== '.');
      this._archivos = a.value.filter(f => f.Name.charAt(0) !== '~');
      this._cargandoRuta = '';
      this._pintar();
    }).catch(() => {
      if (this._cargandoRuta !== ruta) { return; }
      this._cargandoRuta = '';
      this._error = 'No se pudo abrir la carpeta (puede que no exista o que no tengas permiso).';
      this._pintar();
    });
  }

  // ---------- pintado ----------
  private _pintarMigas(): void {
    const caja = this.domElement.querySelector('#dc-migas');
    if (!caja) { return; }
    if (!this._raiz || !this._ruta) { caja.innerHTML = ''; return; }
    const partes: { nombre: string; ruta: string }[] = [{ nombre: this._raizNombre, ruta: this._raiz }];
    const resto = this._ruta.slice(this._raiz.length).split('/').filter(x => x);
    let acumulada = this._raiz;
    resto.forEach(p => { acumulada += '/' + p; partes.push({ nombre: p, ruta: acumulada }); });
    caja.innerHTML = partes.map((p, i) => i === partes.length - 1
      ? `<span class="dc-miga-actual">${this._esc(p.nombre)}</span>`
      : `<button class="dc-miga" type="button" data-ruta="${this._esc(p.ruta)}">${this._esc(p.nombre)}</button><span class="dc-sep">›</span>`
    ).join('');
  }

  private _hrefCarpeta(ruta: string): string {
    return ruta === this._raiz ? '#' : '#carpeta=' + encodeURIComponent(ruta);
  }

  private _filtrar<T extends { Name: string }>(lista: T[]): T[] {
    const q = this._norm(this._consulta);
    return q ? lista.filter(x => this._norm(x.Name).indexOf(q) !== -1) : lista;
  }

  private _pintar(): void {
    const caja = this.domElement.querySelector('#dc-contenido');
    if (!caja) { return; }
    this._pintarMigas();

    if (this._error) { caja.innerHTML = `<p class="dc-estado">${this._esc(this._error)}</p>`; return; }
    if (this._global) { this._pintarGlobal(caja); return; }
    if (this._globalCargando) { caja.innerHTML = '<p class="dc-estado">Buscando...</p>'; return; }
    if (!this._ruta) { caja.innerHTML = '<p class="dc-estado">Cargando documentos...</p>'; return; }

    const enRaiz = this._ruta === this._raiz;
    const carpetas = this._filtrar(this._carpetas).sort((a, b) => this._orden === 'fecha'
      ? (b.TimeLastModified || '').localeCompare(a.TimeLastModified || '') : this._comparar(a.Name, b.Name));
    const archivos = this._filtrar(this._archivos).sort((a, b) => this._orden === 'fecha'
      ? (b.TimeLastModified || '').localeCompare(a.TimeLastModified || '') : this._comparar(a.Name, b.Name));

    let html = '';
    if (carpetas.length) {
      if (enRaiz && !this._consulta) {
        html += `<div class="dc-carpetas">${carpetas.map(c => `
          <a class="dc-carpeta" href="${this._esc(this._hrefCarpeta(c.ServerRelativeUrl))}" data-ruta="${this._esc(c.ServerRelativeUrl)}">
            <span class="dc-carpeta-ico">${this._iconoCarpeta()}</span>
            <span><div class="dc-carpeta-nombre">${this._esc(c.Name)}</div>
            <div class="dc-carpeta-meta">${c.ItemCount} elemento${c.ItemCount === 1 ? '' : 's'}${c.TimeLastModified ? ' · ' + this._esc(this._fecha(c.TimeLastModified)) : ''}</div></span>
          </a>`).join('')}</div>`;
      } else {
        html += `<div class="dc-cab"><h3>Carpetas</h3></div><div class="dc-lista">${carpetas.map(c => `
          <a class="dc-fila" href="${this._esc(this._hrefCarpeta(c.ServerRelativeUrl))}" data-ruta="${this._esc(c.ServerRelativeUrl)}">
            <span class="dc-fila-ico">${this._iconoCarpeta()}</span>
            <span class="dc-fila-texto"><div class="dc-fila-nombre">${this._esc(c.Name)}</div>
            <div class="dc-fila-meta">${c.ItemCount} elemento${c.ItemCount === 1 ? '' : 's'}${c.TimeLastModified ? ' · ' + this._esc(this._fecha(c.TimeLastModified)) : ''}</div></span>
          </a>`).join('')}</div>`;
      }
    }

    if (archivos.length) {
      const visibles = archivos.slice(0, this._visibles);
      html += `<div class="dc-cab"><h3>${enRaiz && carpetas.length ? 'Archivos sueltos' : 'Archivos'} <span style="font-weight:400;color:#767171;font-size:14px">(${archivos.length})</span></h3></div>
        <div class="dc-lista">${visibles.map(f => {
          const ext = this._ext(f.Name);
          const meta = [this._tamano(f.Length), this._fecha(f.TimeLastModified)].filter(x => x).join(' · ');
          return `<a class="dc-fila" href="${this._esc(this._enlaceArchivo(f.ServerRelativeUrl))}" target="_blank" rel="noopener">
            <span class="dc-ext" style="background:${this._colorExt(ext)}">${this._esc(ext.slice(0, 4) || 'file')}</span>
            <span class="dc-fila-texto"><div class="dc-fila-nombre">${this._esc(f.Name.replace(/\.[^.]+$/, ''))}</div><div class="dc-fila-meta">${this._esc(meta)}</div></span>
          </a>`;
        }).join('')}</div>`;
      if (archivos.length > visibles.length) {
        html += `<div class="dc-mas"><button class="dc-btn" type="button" data-mas="1">Mostrar más (${archivos.length - visibles.length})</button></div>`;
      }
    }

    if (!carpetas.length && !archivos.length) {
      html = this._consulta
        ? `<p class="dc-estado">Nada en esta carpeta coincide con «${this._esc(this._consulta)}». Pulsa Enter para buscar en toda la biblioteca.</p>`
        : '<p class="dc-estado">Esta carpeta está vacía.</p>';
    }
    caja.innerHTML = html;
  }

  // ---------- búsqueda en toda la biblioteca ----------
  private _buscarGlobal(): void {
    const consulta = (this._consulta || '').trim();
    if (!consulta || !this._raiz) { return; }
    this._globalCargando = true;
    this._globalConsulta = consulta;
    this._global = null;
    this._pintar();

    const web = this.context.pageContext.web.absoluteUrl;
    const origen = web.replace(/^(https?:\/\/[^/]+).*$/i, '$1');
    const texto = consulta.replace(/["']/g, ' ');
    const kql = encodeURIComponent(`'${texto} path:"${origen}${this._encRuta(this._raiz)}" IsDocument:true'`);
    const props = encodeURIComponent("'Title,Path,FileExtension,LastModifiedTime'");
    this._get<{ PrimaryQueryResult?: { RelevantResults?: { Table?: { Rows?: { Cells?: { Key: string; Value: string }[] }[] } } } }>(
      `${web}/_api/search/query?querytext=${kql}&selectproperties=${props}&rowlimit=40&trimduplicates=true`
    ).then(r => {
      const filas = (r.PrimaryQueryResult && r.PrimaryQueryResult.RelevantResults && r.PrimaryQueryResult.RelevantResults.Table && r.PrimaryQueryResult.RelevantResults.Table.Rows) || [];
      this._global = filas.map(f => {
        const m: { [k: string]: string } = {};
        (f.Cells || []).forEach(c => { m[c.Key] = c.Value; });
        let ruta = '';
        try { ruta = decodeURIComponent(new URL(m.Path || '').pathname); } catch (e) { ruta = ''; }
        const carpeta = ruta.slice(0, Math.max(0, ruta.lastIndexOf('/')));   // la carpeta que contiene el archivo
        return { titulo: m.Title || ruta.split('/').pop() || '', ruta: ruta, ext: (m.FileExtension || '').toLowerCase(), fecha: m.LastModifiedTime || '', carpeta: carpeta };
      }).filter(x => x.ruta);
      this._globalCargando = false;
      this._pintar();
    }).catch(() => {
      this._globalCargando = false;
      this._global = [];
      this._pintar();
    });
  }

  private _pintarGlobal(caja: Element): void {
    const lista = this._global || [];
    const filas = lista.map(x => {
      const dentro = x.carpeta && this._dentroDeRaiz(x.carpeta) ? x.carpeta : '';
      const donde = dentro ? dentro.slice(this._raiz.length).replace(/^\//, '') || this._raizNombre : '';
      return `<div class="dc-fila" style="cursor:default">
        <span class="dc-ext" style="background:${this._colorExt(x.ext)}">${this._esc(x.ext.slice(0, 4) || 'file')}</span>
        <span class="dc-fila-texto">
          <a class="dc-fila-nombre" style="text-decoration:none" href="${this._esc(this._enlaceArchivo(x.ruta))}" target="_blank" rel="noopener">${this._esc(x.titulo)}</a>
          <div class="dc-fila-meta">${this._esc(this._fecha(x.fecha))}${donde ? ` · en <a href="${this._esc(this._hrefCarpeta(dentro))}" data-ruta="${this._esc(dentro)}" style="color:#D70D17;font-weight:700;text-decoration:none">${this._esc(donde)}</a>` : ''}</div>
        </span>
      </div>`;
    }).join('');
    caja.innerHTML = `<div class="dc-cab"><h3>Resultados para «${this._esc(this._globalConsulta)}»</h3>
      <button class="dc-link" type="button" data-ruta="${this._esc(this._ruta)}">← Volver a la carpeta</button></div>`
      + (lista.length
        ? `<div class="dc-lista">${filas}</div><p class="dc-estado" style="padding-top:0">Los archivos recién cargados pueden tardar un rato en aparecer en la búsqueda.</p>`
        : '<p class="dc-estado">No se encontraron documentos. Los archivos recién cargados pueden tardar un rato en aparecer en la búsqueda; mientras tanto, navega por las carpetas.</p>');
  }

  protected onDispose(): void {
    window.removeEventListener('hashchange', this._alCambiarHash);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Configuración de Documentos por carpetas' },
          groups: [
            {
              groupName: 'General',
              groupFields: [
                PropertyPaneTextField('titulo', { label: 'Título' }),
                PropertyPaneTextField('textoIntro', { label: 'Texto de introducción (opcional)', multiline: true }),
                PropertyPaneTextField('nombreBiblioteca', { label: 'Nombre de la biblioteca de SharePoint' }),
                PropertyPaneTextField('carpetaInicial', { label: 'Mostrar solo esta subcarpeta (opcional, ej. Contratos)' })
              ]
            }
          ]
        }
      ]
    };
  }
}
