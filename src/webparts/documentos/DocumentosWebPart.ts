import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { anchoCompleto, IAnchoCompleto } from '../../common/anchoCompleto';
import { esc } from '../../common/noticiasUtil';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export interface IDocumentosWebPartProps {
  nombreLista: string;
  titulo: string;
  textoIntro: string;
  ancla?: string;   // id de la sección para el menú de páginas de una sola hoja (por defecto 'documentos')
}

interface IElemento {
  Id: number;
  Title?: string;
  FileLeafRef: string;
  FileRef: string;
  FileDirRef?: string;
  FSObjType?: number;
  File_x0020_Type?: string;
  Modified: string;
  Editor?: { Title?: string };
  FileSizeDisplay?: string;
  Categoria?: string;
  Descripcion?: string;
}

interface IResultadoBusqueda {
  titulo: string;
  url: string;
  ext: string;
  fecha: string;
  autor: string;
  sitio: string;
}

interface IHijos { carpetas: IElemento[]; archivos: IElemento[]; }

const SIN_CATEGORIA = 'Otros';
const POR_PAGINA = 100;
const MAX_PAGINAS = 6;      // páginas de 1000 elementos que se leen de la biblioteca (6.000 como máximo)

// Descripción corta de las categorías de partida (las categorías nuevas que se agreguen en SharePoint no la necesitan).
const DESCRIPCIONES: { [k: string]: string } = {
  'politicas y normativas': 'Políticas internas, normativas y protección de datos.',
  'procedimientos e instrucciones': 'Cómo se hacen las cosas: procedimientos paso a paso.',
  'formatos y plantillas': 'Formatos oficiales y plantillas de uso diario.',
  'manuales': 'Manuales de producto, montaje y uso de sistemas.',
  'seguridad y salud': 'Normas, fichas y guías de seguridad y salud.',
  'calidad y certificaciones': 'Sistema de calidad, auditorías y certificados.',
  'identidad de marca': 'Logos, plantillas de presentación y firmas de correo.',
  'organigramas y directorios': 'Estructura de la empresa y listados de contacto.'
};

const SVG_CARPETA = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 6.5A1.5 1.5 0 0 1 4.5 5h4.2c.4 0 .8.2 1.1.5L11 7h8.5A1.5 1.5 0 0 1 21 8.5v9a1.5 1.5 0 0 1-1.5 1.5h-15A1.5 1.5 0 0 1 3 17.5z" fill="#E9A21B"/><path d="M3 9.5h18v8a1.5 1.5 0 0 1-1.5 1.5h-15A1.5 1.5 0 0 1 3 17.5z" fill="#F7C95C"/></svg>';

export default class DocumentosWebPart extends BaseClientSideWebPart<IDocumentosWebPartProps> {

  // 👉 Explorador de documentos, con la forma familiar de OneDrive / SharePoint:
  //    - Árbol de carpetas a la izquierda (las carpetas REALES de la biblioteca), con "Recientes", "Todos" y "Categorías".
  //    - A la derecha: migas de pan, vista Lista (tabla con columnas ordenables) o Mosaico, y las carpetas primero.
  //    - Arriba: buscador (filtra toda la biblioteca al escribir), tarjetas de categoría y búsqueda en todo SharePoint.
  //    Todo sale de UNA lectura de la biblioteca "Documentos" (hasta 6.000 elementos): navegar es instantáneo.
  //    Cada archivo puede tener "Categoria" (opción) y "Descripcion"; las carpetas se crean/organizan en SharePoint.

  private _items: IElemento[] = [];
  private _archivos: IElemento[] = [];
  private _categorias: string[] = [];
  private _raiz = '';
  private _raizNombre = '';
  private _hijos: { [dir: string]: IHijos } = {};
  private _conteo: { [dir: string]: number } = {};
  private _tipo: 'carpeta' | 'cat' | 'recientes' | 'todos' = 'carpeta';
  private _ruta = '';
  private _cat = '';
  private _consulta = '';
  private _orden = 'nombre';
  private _asc = true;
  private _modo: 'lista' | 'mosaico' = 'lista';
  private _abiertas: { [k: string]: boolean } = {};
  private _catsAbiertas = true;
  private _visibles = POR_PAGINA;
  private _cargado = false;
  private _truncado = false;
  private _global: IResultadoBusqueda[] | null = null;
  private _globalConsulta = '';
  private _globalCargando = false;
  private _ancho: IAnchoCompleto | undefined;

  private _norm(t: string): string {
    return (t || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();
  }

  private _k(ruta: string): string {
    return (ruta || '').replace(/\/+$/, '').toLowerCase();
  }

  private _encRuta(ruta: string): string {
    return encodeURIComponent(ruta).replace(/%2F/gi, '/');
  }

  private _urlSegura(url: string): string {
    const u = (url || '').trim();
    return (/^https?:\/\//i.test(u) || (u.charAt(0) === '/' && u.charAt(1) !== '/')) ? u : '';
  }

  private _comparar(a: string, b: string): number {
    return a.localeCompare(b, 'es', { numeric: true, sensitivity: 'base' });
  }

  // ---------- iconos y formatos ----------
  private _iconoCategoria(nombre: string): string {
    const base = (d: string): string =>
      `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
    const n = this._norm(nombre);
    if (n.indexOf('polit') === 0 || n.indexOf('normativ') !== -1) { return base('<path d="M12 4v16M7 20h10M5 7h14"/><path d="M5 7l-2.5 6a3 3 0 0 0 5 0L5 7zM19 7l-2.5 6a3 3 0 0 0 5 0L19 7z"/>'); }
    if (n.indexOf('procedim') !== -1) { return base('<rect x="5" y="4" width="14" height="17" rx="2"/><path d="M9 4.5h6M9 10h6M9 14h6M9 18h3"/>'); }
    if (n.indexOf('formato') !== -1 || n.indexOf('plantilla') !== -1) { return base('<path d="M7 3h7l5 5v13H7z"/><path d="M14 3v5h5M10 13h6M10 17h6"/>'); }
    if (n.indexOf('manual') !== -1) { return base('<path d="M4 5.5C4 4.7 4.7 4 5.5 4H11v16H5.5A1.5 1.5 0 0 1 4 18.5v-13zM20 5.5c0-.8-.7-1.5-1.5-1.5H13v16h5.5a1.5 1.5 0 0 0 1.5-1.5v-13z"/>'); }
    if (n.indexOf('segur') !== -1 || n.indexOf('salud') !== -1) { return base('<path d="M12 3l7 3v5.5c0 4.4-3 7.8-7 9.5-4-1.7-7-5.1-7-9.5V6l7-3z"/><path d="M9 12l2.2 2.2L15.5 10"/>'); }
    if (n.indexOf('calidad') !== -1 || n.indexOf('certific') !== -1) { return base('<circle cx="12" cy="9" r="5.5"/><path d="M9 14l-2 7 5-3 5 3-2-7"/>'); }
    if (n.indexOf('marca') !== -1) { return base('<path d="M12 3.5l2.6 5.3 5.9.9-4.3 4.1 1 5.8L12 16.9l-5.2 2.7 1-5.8L3.5 9.7l5.9-.9L12 3.5z"/>'); }
    if (n.indexOf('organigrama') !== -1 || n.indexOf('directorio') !== -1) { return base('<rect x="9" y="3.5" width="6" height="4.5" rx="1"/><rect x="3" y="15.5" width="6" height="4.5" rx="1"/><rect x="15" y="15.5" width="6" height="4.5" rx="1"/><path d="M12 8v3.5M6 15.5v-4h12v4"/>'); }
    return base('<path d="M4 7a2 2 0 0 1 2-2h3l2 2h7a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V7z"/>');
  }

  private _icoSimple(d: string): string {
    return `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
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

  private _extDe(it: { FileLeafRef: string; File_x0020_Type?: string }): string {
    const n = it.FileLeafRef || '';
    const i = n.lastIndexOf('.');
    return (it.File_x0020_Type || (i > 0 ? n.slice(i + 1) : '')).toLowerCase();
  }

  private _enlaceDoc(ruta: string, ext: string, yaCodificada: boolean): string {
    const e = (ext || '').toLowerCase();
    const office = ['doc', 'docx', 'xls', 'xlsx', 'xlsm', 'ppt', 'pptx', 'dotx', 'potx'].indexOf(e) !== -1;
    const seguro = this._urlSegura(ruta);
    const url = seguro && !yaCodificada && seguro.charAt(0) === '/' ? this._encRuta(seguro) : seguro;
    return url && office ? `${url}?web=1` : url;
  }

  private _fecha(iso: string): string {
    const d = new Date(iso);
    return isNaN(d.getTime()) ? '' : d.toLocaleDateString('es-ES', { day: 'numeric', month: 'short', year: 'numeric' });
  }

  private _tamano(bytes: string | undefined): string {
    const n = Number(bytes);
    if (!n || isNaN(n)) { return ''; }
    if (n < 1024) { return `${n} B`; }
    if (n < 1024 * 1024) { return `${Math.round(n / 1024)} KB`; }
    return `${(n / (1024 * 1024)).toFixed(1)} MB`;
  }

  private _nombreDe(it: IElemento): string {
    if (it.FSObjType === 1) { return it.FileLeafRef; }
    return it.Title && it.Title.trim() ? it.Title : it.FileLeafRef.replace(/\.[^.]+$/, '');
  }

  // ---------- armado ----------
  public render(): void {
    const titulo = this.properties.titulo || 'Documentos';
    const intro = this.properties.textoIntro || '';

    this.domElement.innerHTML = `
      <style>
        .docs { font-family: 'Arimo', 'Helvetica Neue', Helvetica, Arial, sans-serif; color: #282323; box-sizing: border-box; padding: clamp(24px, 3vw, 48px) 0 72px; }
        .docs-cont { max-width: 1680px; margin: 0 auto; padding: 0 clamp(16px, 3vw, 56px); box-sizing: border-box; }
        .docs h2.docs-titulo { margin: 0; font-size: clamp(36px, 4.4vw, 64px); line-height: 1.05; font-weight: 700; letter-spacing: -.02em; color: #313131; }
        .docs-intro { margin: 14px 0 0; max-width: 760px; font-size: clamp(16px, 1.3vw, 20px); color: #4a4a4a; line-height: 1.5; }
        .docs-buscador { display: flex; flex-wrap: wrap; gap: 12px; margin: 28px 0 32px; }
        .docs-buscador input { flex: 1 1 360px; min-width: 0; box-sizing: border-box; height: 58px; padding: 0 26px; font-size: 17px; font-family: inherit; color: #282323; background: #ffffff; border: 2px solid #e1e1e3; border-radius: 50px; }
        .docs-buscador input:focus { outline: none; border-color: #D70D17; box-shadow: 0 0 0 4px rgba(215,13,23,.15); }
        .docs-btn { height: 58px; padding: 0 30px; font-size: 16px; font-weight: 700; font-family: inherit; color: #fff; background: #DA1F26; border: 0; border-radius: 50px; cursor: pointer; white-space: nowrap; transition: background .2s ease; }
        .docs-btn:hover { background: #b30b13; }

        .docs-bloque-titulo { margin: 0 0 14px; font-size: 22px; font-weight: 700; color: #313131; }
        .docs-cats { display: grid; grid-template-columns: repeat(auto-fill, minmax(280px, 1fr)); gap: 16px; margin-bottom: 40px; }
        .docs-cat { text-align: left; font-family: inherit; background: #fff; border: 0; border-radius: 20px; padding: 22px 24px 20px; cursor: pointer; display: flex; flex-direction: column; gap: 6px; transition: box-shadow .25s ease, transform .25s ease; }
        .docs-cat:hover { box-shadow: 0 14px 30px rgba(0,0,0,.12); transform: translateY(-4px); }
        .docs-cat:focus-visible { outline: 3px solid #D70D17; outline-offset: 2px; }
        .docs-cat.activa { background: #282323; }
        .docs-cat.activa .docs-cat-nombre, .docs-cat.activa .docs-cat-desc, .docs-cat.activa .docs-cat-n { color: #fff; }
        .docs-cat-ico { width: 52px; height: 52px; border-radius: 14px; background: #D70D17; color: #fff; display: flex; align-items: center; justify-content: center; margin-bottom: 8px; }
        .docs-cat-ico svg { width: 28px; height: 28px; }
        .docs-cat-nombre { font-size: 19px; font-weight: 700; color: #282323; line-height: 1.2; }
        .docs-cat-desc { font-size: 14px; color: #5b5b5b; line-height: 1.4; }
        .docs-cat-n { font-size: 13px; font-weight: 700; color: #D70D17; margin-top: 4px; }

        /* ---- explorador ---- */
        .dx { display: grid; grid-template-columns: 300px minmax(0, 1fr); background: #ffffff; border-radius: 20px; overflow: hidden; min-height: 560px; box-shadow: 0 2px 10px rgba(0,0,0,.05); }
        .dx-lado { background: #fafafb; border-right: 1px solid #ececee; padding: 18px 10px 24px; min-width: 0; }
        .dx-lado-btn { display: none; }
        .dx-nav, .dx-nodo-btn, .dx-grupo-btn { display: flex; align-items: center; gap: 10px; width: 100%; box-sizing: border-box; padding: 9px 12px; border: 0; background: none; border-radius: 10px; font-family: inherit; font-size: 15px; color: #313131; text-align: left; cursor: pointer; transition: background .15s ease, color .15s ease; }
        .dx-nav:hover, .dx-nodo-btn:hover, .dx-grupo-btn:hover { background: #f0f0f2; }
        .dx-nav svg { width: 20px; height: 20px; flex: 0 0 auto; color: #767171; }
        .dx-nav.activo, .dx-nodo.activo .dx-nodo-btn { background: #fdecec; color: #D70D17; font-weight: 700; }
        .dx-nav.activo svg { color: #D70D17; }
        .dx-n { margin-left: auto; font-size: 12px; color: #767171; font-weight: 400; }
        .dx-grupo { margin: 18px 0 6px; padding: 0 12px; font-size: 12px; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; color: #767171; }
        .dx-grupo-btn { padding: 6px 12px; margin-top: 12px; font-size: 12px; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; color: #767171; }
        .dx-grupo-btn .dx-chev { transform: none; }
        .dx-nodo { display: flex; align-items: center; }
        .dx-nodo-btn { flex: 1; min-width: 0; padding: 7px 10px 7px 4px; }
        .dx-nodo-nombre { min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
        .dx-chev { flex: 0 0 auto; width: 22px; height: 22px; padding: 0; border: 0; background: none; border-radius: 6px; font-size: 18px; line-height: 1; color: #767171; cursor: pointer; transition: transform .15s ease; }
        .dx-chev:hover { background: #eaeaec; }
        .dx-chev.abierto { transform: rotate(90deg); }
        .dx-chev-vacio { flex: 0 0 22px; }
        .dx-ico-carpeta { flex: 0 0 auto; display: inline-flex; width: 22px; height: 22px; }
        .dx-ico-carpeta svg { width: 100%; height: 100%; }
        .dx-catlado { padding-left: 26px; }
        .dx-catlado svg { width: 18px; height: 18px; }

        .dx-main { min-width: 0; display: flex; flex-direction: column; }
        .dx-barra { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 10px 16px; padding: 14px 22px; border-bottom: 1px solid #ececee; }
        .dx-migas { display: flex; flex-wrap: wrap; align-items: center; gap: 2px; min-width: 0; font-size: 16px; }
        .dx-miga { padding: 5px 9px; border: 0; background: none; border-radius: 8px; font-family: inherit; font-size: 16px; color: #5b5b5b; cursor: pointer; }
        .dx-miga:hover { background: #f0f0f2; color: #D70D17; }
        .dx-miga-actual { padding: 5px 9px; font-weight: 700; color: #282323; font-size: 17px; }
        .dx-sep { color: #b0acac; }
        .dx-herram { display: flex; align-items: center; gap: 10px; }
        .dx-cuenta { font-size: 13px; color: #767171; }
        .dx-modos { display: inline-flex; border: 1px solid #dcdcde; border-radius: 50px; overflow: hidden; }
        .dx-modo { width: 42px; height: 36px; padding: 0; border: 0; background: #fff; color: #767171; cursor: pointer; display: flex; align-items: center; justify-content: center; }
        .dx-modo svg { width: 19px; height: 19px; }
        .dx-modo.activo { background: #D70D17; color: #fff; }
        .dx-orden { display: none; height: 36px; padding: 0 12px; font-family: inherit; font-size: 14px; border: 1px solid #dcdcde; border-radius: 50px; background: #fff; color: #282323; }
        .dx.mosaico .dx-orden { display: inline-block; }

        .dx-cols { display: grid; grid-template-columns: minmax(0, 1fr) 190px 130px 180px 100px; gap: 0 14px; align-items: center; }
        .dx-th { padding: 10px 22px; border-bottom: 1px solid #ececee; font-size: 13px; font-weight: 700; color: #767171; }
        .dx-th button { padding: 4px 0; border: 0; background: none; font-family: inherit; font-size: 13px; font-weight: 700; color: #767171; text-align: left; cursor: pointer; }
        .dx-th button:hover, .dx-th button.activo { color: #D70D17; }
        .dx-fila { display: grid; grid-template-columns: minmax(0, 1fr) 190px 130px 180px 100px; gap: 0 14px; align-items: center; width: 100%; box-sizing: border-box; padding: 11px 22px; border: 0; border-top: 1px solid #f1f1f3; background: none; font-family: inherit; text-align: left; text-decoration: none; color: inherit; cursor: pointer; transition: background .15s ease; }
        .dx-fila:first-of-type { border-top: 0; }
        .dx-fila:hover { background: #fdf3f3; }
        .dx-fila:focus-visible { outline: 3px solid #D70D17; outline-offset: -3px; }
        .dx-c-nombre { display: flex; align-items: center; gap: 14px; min-width: 0; }
        .dx-ext { flex: 0 0 auto; min-width: 44px; text-align: center; font-size: 11px; font-weight: 700; letter-spacing: .03em; color: #fff; border-radius: 6px; padding: 7px 4px; text-transform: uppercase; }
        .dx-texto { min-width: 0; }
        .dx-nombre { font-size: 16px; font-weight: 600; color: #282323; overflow-wrap: anywhere; }
        .dx-desc { font-size: 13px; color: #5b5b5b; margin-top: 2px; }
        .dx-ubic { font-size: 12px; color: #9a9595; margin-top: 2px; }
        .dx-c-cat, .dx-c-fecha, .dx-c-autor, .dx-c-tam { font-size: 14px; color: #5b5b5b; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
        .dx-chip { display: inline-block; max-width: 100%; overflow: hidden; text-overflow: ellipsis; font-size: 12px; font-weight: 700; color: #D70D17; background: #fdecec; border-radius: 50px; padding: 4px 12px; }
        .dx-fila-carpeta .dx-nombre { font-weight: 700; }

        .dx-mosaico { display: none; grid-template-columns: repeat(auto-fill, minmax(210px, 1fr)); gap: 16px; padding: 22px; }
        .dx.mosaico .dx-mosaico { display: grid; }
        .dx.mosaico .dx-tabla { display: none; }
        .dx-tile { display: flex; flex-direction: column; text-align: left; font-family: inherit; text-decoration: none; color: inherit; background: #fafafb; border: 1px solid #ececee; border-radius: 16px; overflow: hidden; cursor: pointer; transition: transform .2s ease, box-shadow .2s ease, border-color .2s ease; padding: 0; }
        .dx-tile:hover { transform: translateY(-3px); box-shadow: 0 10px 22px rgba(0,0,0,.1); border-color: #D70D17; }
        .dx-tile-vista { display: flex; align-items: center; justify-content: center; height: 120px; background: #f3f3f5; }
        .dx-tile-vista .dx-ico-carpeta { width: 64px; height: 64px; }
        .dx-tile-vista .dx-ext { min-width: 68px; font-size: 15px; padding: 14px 8px; border-radius: 10px; }
        .dx-tile-cuerpo { padding: 12px 14px 14px; }
        .dx-tile .dx-nombre { font-size: 15px; }
        .dx-tile-meta { font-size: 12px; color: #767171; margin-top: 4px; }

        .dx-estado { text-align: center; color: #767171; font-size: 15px; padding: 48px 16px; }
        .dx-mas { text-align: center; padding: 18px; }
        .dx-link { background: none; border: 0; padding: 0; font-family: inherit; font-size: 14px; font-weight: 700; color: #D70D17; cursor: pointer; }
        .dx-link:hover { text-decoration: underline; }
        .dx-aviso { margin: 0; padding: 10px 22px; font-size: 13px; color: #8a6d00; background: #fff8e1; border-bottom: 1px solid #f3e3a6; }

        .docs-global { margin-top: 36px; }
        .docs-global .dx { display: block; min-height: 0; }
        .docs-global-cab { padding: 16px 22px; font-size: 18px; font-weight: 700; border-bottom: 1px solid #ececee; }

        @media (max-width: 1250px) {
          .dx-cols, .dx-fila { grid-template-columns: minmax(0, 1fr) 150px 120px 90px; }
          .dx-c-cat { display: none; }
        }
        @media (max-width: 960px) {
          .dx { grid-template-columns: minmax(0, 1fr); }
          .dx-lado { display: none; border-right: 0; border-bottom: 1px solid #ececee; }
          .dx.lado-abierto .dx-lado { display: block; }
          .dx-lado-btn { display: flex; align-items: center; gap: 10px; width: 100%; padding: 14px 20px; border: 0; border-bottom: 1px solid #ececee; background: #fafafb; font-family: inherit; font-size: 15px; font-weight: 700; color: #282323; cursor: pointer; }
          .dx-lado-btn svg { width: 20px; height: 20px; color: #D70D17; }
          .dx-cols, .dx-fila { grid-template-columns: minmax(0, 1fr) 110px; }
          .dx-c-autor, .dx-c-tam, .dx-th .dx-h-autor, .dx-th .dx-h-tam { display: none; }
        }
        @media (max-width: 640px) {
          .docs-buscador input, .docs-btn { height: 52px; }
          .docs-btn { flex: 1 1 100%; }
          .dx-barra { padding: 12px 14px; }
          .dx-th, .dx-fila { padding-left: 14px; padding-right: 14px; }
          .dx-cols, .dx-fila { grid-template-columns: minmax(0, 1fr); }
          .dx-c-fecha, .dx-th .dx-h-fecha { display: none; }
          .dx-mosaico { padding: 14px; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 10px; }
          .docs-cats { grid-template-columns: 1fr; }
        }
        @media (prefers-reduced-motion: reduce) { .docs-cat, .dx-tile, .dx-chev { transition: none; } }
      </style>
      <div class="docs" id="${esc((this.properties.ancla || 'documentos').replace(/[^a-z0-9_-]/gi, '') || 'documentos')}">
        <div class="docs-cont">
          <h2 class="docs-titulo">${esc(titulo)}</h2>
          ${intro ? `<p class="docs-intro">${esc(intro)}</p>` : ''}
          <div class="docs-buscador">
            <input id="docs-q" type="search" placeholder="Buscar un documento..." aria-label="Buscar un documento" />
            <button class="docs-btn" id="docs-global-btn" type="button">Buscar en todo SharePoint</button>
          </div>
          <div id="docs-catsbloque" style="display:none">
            <h3 class="docs-bloque-titulo">Explorar por categoría</h3>
            <div class="docs-cats" id="docs-cats"></div>
          </div>
          <div class="dx" id="dx">
            <button type="button" class="dx-lado-btn" data-lado="1">${this._icoSimple('<path d="M4 6h16M4 12h16M4 18h16"/>')}Carpetas y categorías</button>
            <nav class="dx-lado" id="dx-lado" aria-label="Carpetas"></nav>
            <section class="dx-main" aria-label="Documentos">
              <div class="dx-barra">
                <div class="dx-migas" id="dx-migas"></div>
                <div class="dx-herram">
                  <span class="dx-cuenta" id="dx-cuenta"></span>
                  <select class="dx-orden" id="dx-orden" aria-label="Ordenar por">
                    <option value="nombre:1">Nombre (A–Z)</option>
                    <option value="nombre:0">Nombre (Z–A)</option>
                    <option value="fecha:0">Más recientes</option>
                    <option value="fecha:1">Más antiguos</option>
                    <option value="tam:0">Más grandes</option>
                  </select>
                  <span class="dx-modos" role="group" aria-label="Vista">
                    <button type="button" class="dx-modo activo" data-modo="lista" aria-label="Vista de lista" title="Lista">${this._icoSimple('<path d="M8 6h12M8 12h12M8 18h12M4 6h.01M4 12h.01M4 18h.01"/>')}</button>
                    <button type="button" class="dx-modo" data-modo="mosaico" aria-label="Vista de mosaico" title="Mosaico">${this._icoSimple('<rect x="4" y="4" width="7" height="7" rx="1.5"/><rect x="13" y="4" width="7" height="7" rx="1.5"/><rect x="4" y="13" width="7" height="7" rx="1.5"/><rect x="13" y="13" width="7" height="7" rx="1.5"/>')}</button>
                  </span>
                </div>
              </div>
              <div id="dx-contenido"><p class="dx-estado">Cargando documentos...</p></div>
            </section>
          </div>
          <div class="docs-global" id="docs-global"></div>
        </div>
      </div>
    `;

    const raiz = this.domElement.querySelector('.docs') as HTMLElement;

    const q = this.domElement.querySelector('#docs-q') as HTMLInputElement | null;
    if (q) {
      q.addEventListener('input', () => {
        this._consulta = q.value;
        this._visibles = POR_PAGINA;
        this._pintarTodo();
      });
      q.addEventListener('keydown', (ev: KeyboardEvent) => { if (ev.key === 'Enter') { this._buscarGlobal(); } });
    }
    const btn = this.domElement.querySelector('#docs-global-btn');
    if (btn) { btn.addEventListener('click', () => this._buscarGlobal()); }

    const ord = this.domElement.querySelector('#dx-orden') as HTMLSelectElement | null;
    if (ord) {
      ord.addEventListener('change', () => {
        const p = ord.value.split(':');
        this._orden = p[0]; this._asc = p[1] === '1';
        this._pintarMain();
      });
    }

    raiz.addEventListener('click', (ev: Event) => this._alClic(ev));

    window.removeEventListener('hashchange', this._alCambiarHash);
    window.addEventListener('hashchange', this._alCambiarHash);

    if (!this._ancho) { this._ancho = anchoCompleto(this.domElement, '.docs', () => this.displayMode); }
    this._ancho.actualizar();

    this._cargado = false;
    this._cargar();
  }

  protected onDispose(): void {
    window.removeEventListener('hashchange', this._alCambiarHash);
    if (this._ancho) { this._ancho.liberar(); this._ancho = undefined; }
  }

  // ---------- eventos ----------
  private _alClic(ev: Event): void {
    const t = ev.target as HTMLElement;
    const cerca = (sel: string): HTMLElement | null => t.closest ? t.closest(sel) as HTMLElement | null : null;
    let el: HTMLElement | null;

    if ((el = cerca('[data-toggle]'))) {
      const k = this._k(el.getAttribute('data-toggle') || '');
      this._abiertas[k] = !this._abiertas[k];
      this._pintarLado();
      return;
    }
    if ((el = cerca('[data-ruta]'))) {
      this._navegar('carpeta', el.getAttribute('data-ruta') || '');
      return;
    }
    if ((el = cerca('[data-cat]'))) {
      this._navegar('cat', el.getAttribute('data-cat') || '');
      if (el.getAttribute('data-scroll')) {
        const dx = this.domElement.querySelector('#dx') as HTMLElement | null;
        if (dx && dx.scrollIntoView) { dx.scrollIntoView({ behavior: 'smooth', block: 'start' }); }
      }
      return;
    }
    if ((el = cerca('[data-vista]'))) {
      this._navegar((el.getAttribute('data-vista') as 'recientes' | 'todos') || 'recientes', '');
      return;
    }
    if ((el = cerca('[data-grupo]'))) {
      this._catsAbiertas = !this._catsAbiertas;
      this._pintarLado();
      return;
    }
    if ((el = cerca('[data-sort]'))) {
      const col = el.getAttribute('data-sort') || 'nombre';
      if (this._orden === col) { this._asc = !this._asc; } else { this._orden = col; this._asc = col === 'nombre' || col === 'autor'; }
      this._pintarMain();
      return;
    }
    if ((el = cerca('[data-modo]'))) {
      this._modo = el.getAttribute('data-modo') === 'mosaico' ? 'mosaico' : 'lista';
      this._pintarMain();
      return;
    }
    if (cerca('[data-mas]')) { this._visibles += POR_PAGINA; this._pintarMain(); return; }
    if (cerca('[data-lado]')) {
      const dx = this.domElement.querySelector('#dx');
      if (dx) { dx.classList.toggle('lado-abierto'); }
      return;
    }
    if (cerca('[data-limpiar]')) {
      this._consulta = ''; this._visibles = POR_PAGINA;
      const qi = this.domElement.querySelector('#docs-q') as HTMLInputElement | null;
      if (qi) { qi.value = ''; }
      this._pintarTodo();
    }
  }

  // ---------- navegación (el hash de la dirección guarda la vista: el botón Atrás y los enlaces compartidos funcionan) ----------
  private _alCambiarHash = (): void => {
    if (this._cargado) { this._aplicarVista(true); }
  };

  private _hashDe(tipo: string, valor: string): string {
    if (tipo === 'carpeta') { return this._k(valor) === this._k(this._raiz) ? '' : '#carpeta=' + encodeURIComponent(valor); }
    if (tipo === 'cat') { return '#cat=' + encodeURIComponent(valor); }
    return '#vista=' + tipo;
  }

  private _navegar(tipo: 'carpeta' | 'cat' | 'recientes' | 'todos', valor: string): void {
    this._consulta = '';
    const qi = this.domElement.querySelector('#docs-q') as HTMLInputElement | null;
    if (qi) { qi.value = ''; }
    if (this.displayMode !== DisplayMode.Edit) {
      const nuevo = this._hashDe(tipo, valor);
      const actual = window.location.hash || '';
      if (nuevo !== actual && !(nuevo === '' && actual === '#')) {
        window.location.hash = nuevo;
        if (nuevo === '') { this._aplicarVista(false); }   // "#" vacío puede no disparar hashchange en todos los navegadores
        return;
      }
    }
    this._fijarVista(tipo, valor);
    this._pintarTodo();
  }

  private _fijarVista(tipo: 'carpeta' | 'cat' | 'recientes' | 'todos', valor: string): void {
    this._tipo = tipo;
    this._visibles = POR_PAGINA;
    if (tipo === 'carpeta') { this._ruta = valor || this._raiz; this._expandirHasta(this._ruta); }
    if (tipo === 'cat') { this._cat = valor; this._catsAbiertas = true; }
    this._orden = tipo === 'carpeta' ? 'nombre' : 'fecha';
    this._asc = tipo === 'carpeta';
    this._sincronizarSelect();
    const dx = this.domElement.querySelector('#dx');
    if (dx) { dx.classList.remove('lado-abierto'); }
  }

  private _aplicarVista(desdeHash: boolean): void {
    const h = window.location.hash || '';
    let m: RegExpExecArray | null;
    let hecho = false;
    try {
      if ((m = /[#&]carpeta=([^&]+)/.exec(h))) {
        const ruta = decodeURIComponent(m[1]);
        if (this._k(ruta).indexOf(this._k(this._raiz)) === 0 && ruta.split('/').indexOf('..') === -1) { this._fijarVista('carpeta', ruta); hecho = true; }
      } else if ((m = /[#&]cat=([^&]+)/.exec(h))) {
        this._fijarVista('cat', decodeURIComponent(m[1])); hecho = true;
      } else if ((m = /[#&]vista=(recientes|todos)/.exec(h))) {
        this._fijarVista(m[1] as 'recientes' | 'todos', ''); hecho = true;
      }
    } catch (e) { hecho = false; }
    if (!hecho) {
      const hayCarpetas = (this._hijos[this._k(this._raiz)] || { carpetas: [] }).carpetas.length > 0;
      this._fijarVista(hayCarpetas ? 'carpeta' : 'recientes', this._raiz);
    }
    if (desdeHash) {
      this._consulta = '';
      const qi = this.domElement.querySelector('#docs-q') as HTMLInputElement | null;
      if (qi) { qi.value = ''; }
    }
    this._pintarTodo();
  }

  private _expandirHasta(ruta: string): void {
    const raiz = this._k(this._raiz);
    let k = this._k(ruta);
    this._abiertas[raiz] = true;
    while (k.length > raiz.length) {
      this._abiertas[k] = true;
      const i = k.lastIndexOf('/');
      if (i < 0) { break; }
      k = k.slice(0, i);
    }
  }

  private _sincronizarSelect(): void {
    const ord = this.domElement.querySelector('#dx-orden') as HTMLSelectElement | null;
    if (ord) { ord.value = `${this._orden === 'tam' ? 'tam' : this._orden}:${this._asc ? 1 : 0}`; }
  }

  // ---------- datos ----------
  private _get<T>(endpoint: string): Promise<T> {
    return this.context.spHttpClient.get(endpoint, SPHttpClient.configurations.v1)
      .then((r: SPHttpClientResponse) => {
        if (!r.ok) { throw new Error(`${r.status} ${r.statusText}`); }
        return r.json();
      });
  }

  // Lee TODA la biblioteca (carpetas y archivos) en páginas de 1000; así el árbol y la navegación no piden nada más.
  private _fetchTodo(conCampos: boolean): Promise<IElemento[]> {
    const lista = (this.properties.nombreLista || 'Documentos').replace(/'/g, "''");
    const campos = ['Id', 'Title', 'FileLeafRef', 'FileRef', 'FileDirRef', 'FSObjType', 'File_x0020_Type', 'Modified', 'Editor/Title', 'FileSizeDisplay'];
    if (conCampos) { campos.push('Categoria', 'Descripcion'); }
    const primera = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(lista)}')/items`
      + `?$select=${campos.join(',')}&$expand=Editor&$top=1000`;
    const acumulado: IElemento[] = [];
    const pagina = (url: string, n: number): Promise<IElemento[]> =>
      this._get<{ value: IElemento[]; [k: string]: unknown }>(url).then(d => {
        Array.prototype.push.apply(acumulado, d.value);
        const sig = (d['odata.nextLink'] || d['@odata.nextLink']) as string | undefined;
        if (sig && n >= MAX_PAGINAS) { this._truncado = true; }
        return (sig && n < MAX_PAGINAS) ? pagina(sig, n + 1) : acumulado;
      });
    return pagina(primera, 1);
  }

  private _fetchCategorias(): Promise<string[]> {
    const lista = (this.properties.nombreLista || 'Documentos').replace(/'/g, "''");
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${encodeURIComponent(lista)}')/fields/getbyinternalnameortitle('Categoria')?$select=Choices`;
    return this._get<{ Choices?: string[] }>(endpoint).then(d => d.Choices || []).catch(() => []);
  }

  private _cargar(): void {
    const lista = (this.properties.nombreLista || 'Documentos').replace(/'/g, "''");
    const web = this.context.pageContext.web.absoluteUrl;
    Promise.all([
      this._get<{ ServerRelativeUrl: string }>(`${web}/_api/web/lists/getbytitle('${encodeURIComponent(lista)}')/rootFolder?$select=ServerRelativeUrl`),
      this._fetchTodo(true).catch(() => { this._truncado = false; return this._fetchTodo(false); }),
      this._fetchCategorias()
    ]).then(([rf, items, cats]) => {
      this._raiz = rf.ServerRelativeUrl;
      this._raizNombre = this.properties.titulo || 'Documentos';
      this._items = items;
      this._indexar();
      const usadas: string[] = [];
      this._archivos.forEach(d => { if (d.Categoria && cats.indexOf(d.Categoria) === -1 && usadas.indexOf(d.Categoria) === -1) { usadas.push(d.Categoria); } });
      this._categorias = cats.concat(usadas);
      const hayCarpetas = (this._hijos[this._k(this._raiz)] || { carpetas: [] }).carpetas.length > 0;
      this._catsAbiertas = !hayCarpetas;
      this._abiertas[this._k(this._raiz)] = true;
      this._cargado = true;
      this._aplicarVista(false);
    }).catch((error) => {
      const r = this.domElement.querySelector('#dx-contenido');
      if (r) { r.innerHTML = '<p class="dx-estado">No se pudieron cargar los documentos.</p>'; }
      console.error('Error cargando documentos:', error);
    });
  }

  private _indexar(): void {
    this._hijos = {}; this._conteo = {}; this._archivos = [];
    const raizK = this._k(this._raiz);
    this._items.forEach(it => {
      const n = it.FileLeafRef || '';
      const c = n.charAt(0);
      if (c === '~' || c === '_' || c === '.') { return; }
      const dir = this._k(it.FileDirRef || this._raiz);
      const h = this._hijos[dir] || (this._hijos[dir] = { carpetas: [], archivos: [] });
      if (it.FSObjType === 1) { h.carpetas.push(it); return; }
      h.archivos.push(it);
      this._archivos.push(it);
      let d = dir;
      for (let guardia = 0; guardia < 40; guardia++) {
        this._conteo[d] = (this._conteo[d] || 0) + 1;
        if (d === raizK || d.length <= raizK.length) { break; }
        const i = d.lastIndexOf('/');
        if (i < 0) { break; }
        d = d.slice(0, i);
      }
    });
  }

  // ---------- pintado ----------
  private _pintarTodo(): void {
    this._pintarCats();
    this._pintarLado();
    this._pintarMain();
  }

  private _contarCat(cat: string): number {
    return this._archivos.filter(d => (d.Categoria || SIN_CATEGORIA) === cat).length;
  }

  private _categoriasVisibles(): string[] {
    const cats = this._categorias.slice();
    if (this._contarCat(SIN_CATEGORIA) > 0) { cats.push(SIN_CATEGORIA); }
    return cats;
  }

  private _pintarCats(): void {
    const bloque = this.domElement.querySelector('#docs-catsbloque') as HTMLElement | null;
    const caja = this.domElement.querySelector('#docs-cats') as HTMLDivElement | null;
    if (!caja || !bloque) { return; }
    // Sin columna Categoría (por ejemplo, en los sitios de área) no se muestra el bloque de tarjetas
    const cats = this._categorias.length ? this._categoriasVisibles() : [];
    bloque.style.display = cats.length ? 'block' : 'none';
    caja.innerHTML = cats.map(c => {
      const n = this._contarCat(c);
      const desc = DESCRIPCIONES[this._norm(c)] || '';
      const activa = this._tipo === 'cat' && this._cat === c && !this._consulta;
      return `<button type="button" class="docs-cat ${activa ? 'activa' : ''}" data-cat="${esc(c)}" data-scroll="1" aria-pressed="${activa}">
        <span class="docs-cat-ico">${this._iconoCategoria(c)}</span>
        <span class="docs-cat-nombre">${esc(c)}</span>
        ${desc ? `<span class="docs-cat-desc">${esc(desc)}</span>` : ''}
        <span class="docs-cat-n">${n} ${n === 1 ? 'documento' : 'documentos'}</span>
      </button>`;
    }).join('');
  }

  private _nodoHtml(ruta: string, nombre: string, nivel: number): string {
    const k = this._k(ruta);
    const h = this._hijos[k];
    const subs = h ? h.carpetas.slice().sort((a, b) => this._comparar(a.FileLeafRef, b.FileLeafRef)) : [];
    const abierto = !!this._abiertas[k];
    const activo = this._tipo === 'carpeta' && this._k(this._ruta) === k && !this._consulta;
    const n = this._conteo[k] || 0;
    const fila = `<div class="dx-nodo${activo ? ' activo' : ''}" style="padding-left:${4 + nivel * 18}px">
      ${subs.length
        ? `<button type="button" class="dx-chev${abierto ? ' abierto' : ''}" data-toggle="${esc(ruta)}" aria-label="${abierto ? 'Contraer' : 'Expandir'} ${esc(nombre)}" aria-expanded="${abierto}">›</button>`
        : '<span class="dx-chev-vacio"></span>'}
      <button type="button" class="dx-nodo-btn" data-ruta="${esc(ruta)}"${activo ? ' aria-current="page"' : ''}>
        <span class="dx-ico-carpeta">${SVG_CARPETA}</span><span class="dx-nodo-nombre">${esc(nombre)}</span>${n ? `<span class="dx-n">${n}</span>` : ''}
      </button></div>`;
    const hijos = (abierto && subs.length) ? subs.map(s => this._nodoHtml(s.FileRef, s.FileLeafRef, nivel + 1)).join('') : '';
    return fila + hijos;
  }

  private _pintarLado(): void {
    const lado = this.domElement.querySelector('#dx-lado') as HTMLElement | null;
    if (!lado) { return; }
    const sinBusqueda = !this._consulta;
    const act = (t: string): string => (this._tipo === t && sinBusqueda) ? ' activo' : '';
    const cats = this._categorias.length ? this._categoriasVisibles() : [];
    const catsHtml = cats.map(c => {
      const activo = this._tipo === 'cat' && this._cat === c && sinBusqueda;
      return `<button type="button" class="dx-nav dx-catlado${activo ? ' activo' : ''}" data-cat="${esc(c)}">${this._iconoCategoria(c)}<span class="dx-nodo-nombre">${esc(c)}</span><span class="dx-n">${this._contarCat(c)}</span></button>`;
    }).join('');

    lado.innerHTML = `
      <button type="button" class="dx-nav${act('recientes')}" data-vista="recientes">${this._icoSimple('<circle cx="12" cy="12" r="8.5"/><path d="M12 7.5V12l3 2"/>')}Recientes</button>
      <button type="button" class="dx-nav${act('todos')}" data-vista="todos">${this._icoSimple('<path d="M7 3h7l5 5v13H7z"/><path d="M14 3v5h5"/>')}Todos los documentos<span class="dx-n">${this._archivos.length}</span></button>
      ${cats.length ? `<button type="button" class="dx-grupo-btn" data-grupo="1" aria-expanded="${this._catsAbiertas}"><span class="dx-chev${this._catsAbiertas ? ' abierto' : ''}">›</span>Categorías</button>${this._catsAbiertas ? catsHtml : ''}` : ''}
      <div class="dx-grupo">Carpetas</div>
      ${this._nodoHtml(this._raiz, this._raizNombre, 0)}
    `;
  }

  private _comparador(): (a: IElemento, b: IElemento) => number {
    const tam = (x: IElemento): number => x.FSObjType === 1 ? (this._conteo[this._k(x.FileRef)] || 0) : (Number(x.FileSizeDisplay) || 0);
    return (a, b) => {
      let r: number;
      if (this._orden === 'fecha') { r = new Date(a.Modified).getTime() - new Date(b.Modified).getTime(); }
      else if (this._orden === 'autor') { r = this._comparar((a.Editor && a.Editor.Title) || '', (b.Editor && b.Editor.Title) || ''); }
      else if (this._orden === 'tam') { r = tam(a) - tam(b); }
      else { r = this._comparar(this._nombreDe(a), this._nombreDe(b)); }
      return this._asc ? r : -r;
    };
  }

  private _ubicacion(it: IElemento): string {
    const dir = (it.FileDirRef || '');
    const rel = dir.slice(this._raiz.length).replace(/^\/+/, '');
    return rel ? rel.split('/').join(' › ') : '';
  }

  private _filaHtml(it: IElemento, plano: boolean): string {
    const autor = (it.Editor && it.Editor.Title) || '';
    const fecha = this._fecha(it.Modified);
    if (it.FSObjType === 1) {
      const n = this._conteo[this._k(it.FileRef)] || 0;
      return `<button type="button" class="dx-fila dx-cols dx-fila-carpeta" data-ruta="${esc(it.FileRef)}">
        <span class="dx-c-nombre"><span class="dx-ico-carpeta" style="width:34px;height:34px">${SVG_CARPETA}</span><span class="dx-texto"><div class="dx-nombre">${esc(it.FileLeafRef)}</div></span></span>
        <span class="dx-c-cat"></span><span class="dx-c-fecha">${esc(fecha)}</span><span class="dx-c-autor">${esc(autor)}</span>
        <span class="dx-c-tam">${n} ${n === 1 ? 'archivo' : 'archivos'}</span></button>`;
    }
    const ext = this._extDe(it);
    const href = this._enlaceDoc(it.FileRef, ext, false);
    const ubic = plano ? this._ubicacion(it) : '';
    return `<a class="dx-fila dx-cols" href="${esc(href)}" target="_blank" rel="noopener">
      <span class="dx-c-nombre"><span class="dx-ext" style="background:${this._colorExt(ext)}">${esc(ext.slice(0, 4) || 'file')}</span>
        <span class="dx-texto"><div class="dx-nombre">${esc(this._nombreDe(it))}</div>${it.Descripcion ? `<div class="dx-desc">${esc(it.Descripcion)}</div>` : ''}${ubic ? `<div class="dx-ubic">en ${esc(ubic)}</div>` : ''}</span></span>
      <span class="dx-c-cat">${it.Categoria ? `<span class="dx-chip">${esc(it.Categoria)}</span>` : ''}</span>
      <span class="dx-c-fecha">${esc(fecha)}</span><span class="dx-c-autor">${esc(autor)}</span><span class="dx-c-tam">${esc(this._tamano(it.FileSizeDisplay))}</span></a>`;
  }

  private _tileHtml(it: IElemento): string {
    const fecha = this._fecha(it.Modified);
    if (it.FSObjType === 1) {
      const n = this._conteo[this._k(it.FileRef)] || 0;
      return `<button type="button" class="dx-tile" data-ruta="${esc(it.FileRef)}">
        <span class="dx-tile-vista"><span class="dx-ico-carpeta">${SVG_CARPETA}</span></span>
        <span class="dx-tile-cuerpo"><div class="dx-nombre">${esc(it.FileLeafRef)}</div><div class="dx-tile-meta">${n} ${n === 1 ? 'archivo' : 'archivos'}</div></span></button>`;
    }
    const ext = this._extDe(it);
    return `<a class="dx-tile" href="${esc(this._enlaceDoc(it.FileRef, ext, false))}" target="_blank" rel="noopener">
      <span class="dx-tile-vista"><span class="dx-ext" style="background:${this._colorExt(ext)}">${esc(ext.slice(0, 4) || 'file')}</span></span>
      <span class="dx-tile-cuerpo"><div class="dx-nombre">${esc(this._nombreDe(it))}</div><div class="dx-tile-meta">${esc([fecha, this._tamano(it.FileSizeDisplay)].filter(x => x).join(' · '))}</div></span></a>`;
  }

  private _migas(): string {
    const q = this._consulta.trim();
    const miga = (txt: string, attr: string): string => `<button class="dx-miga" type="button" ${attr}>${esc(txt)}</button><span class="dx-sep">›</span>`;
    const raiz = miga(this._raizNombre, `data-ruta="${esc(this._raiz)}"`);
    if (q) { return `<span class="dx-miga-actual">Resultados para «${esc(q)}»</span> <button type="button" class="dx-link" data-limpiar="1" style="margin-left:10px">Limpiar búsqueda</button>`; }
    if (this._tipo === 'recientes') { return `${raiz}<span class="dx-miga-actual">Recientes</span>`; }
    if (this._tipo === 'todos') { return `${raiz}<span class="dx-miga-actual">Todos los documentos</span>`; }
    if (this._tipo === 'cat') { return `${raiz}<span class="dx-miga-actual">${esc(this._cat)}</span>`; }
    const partes: string[] = [];
    const resto = this._ruta.slice(this._raiz.length).split('/').filter(x => x);
    let acumulada = this._raiz;
    partes.push(resto.length ? raiz : `<span class="dx-miga-actual">${esc(this._raizNombre)}</span>`);
    resto.forEach((p, i) => {
      acumulada += '/' + p;
      partes.push(i === resto.length - 1 ? `<span class="dx-miga-actual">${esc(p)}</span>` : miga(p, `data-ruta="${esc(acumulada)}"`));
    });
    return partes.join('');
  }

  private _pintarMain(): void {
    const caja = this.domElement.querySelector('#dx-contenido') as HTMLDivElement | null;
    const migas = this.domElement.querySelector('#dx-migas') as HTMLElement | null;
    const cuenta = this.domElement.querySelector('#dx-cuenta') as HTMLElement | null;
    const dx = this.domElement.querySelector('#dx') as HTMLElement | null;
    if (!caja || !this._cargado) { return; }

    const q = this._norm(this._consulta);
    let carpetas: IElemento[] = [];
    let archivos: IElemento[] = [];
    let plano = true;

    if (q) {
      archivos = this._archivos.filter(d => this._norm([d.Title, d.FileLeafRef, d.Descripcion, d.Categoria].join(' ')).indexOf(q) !== -1);
    } else if (this._tipo === 'carpeta') {
      const h = this._hijos[this._k(this._ruta)] || { carpetas: [], archivos: [] };
      carpetas = h.carpetas.slice(); archivos = h.archivos.slice(); plano = false;
    } else if (this._tipo === 'cat') {
      archivos = this._archivos.filter(d => (d.Categoria || SIN_CATEGORIA) === this._cat);
    } else if (this._tipo === 'recientes') {
      archivos = this._archivos.slice().sort((a, b) => new Date(b.Modified).getTime() - new Date(a.Modified).getTime()).slice(0, 20);
    } else {
      archivos = this._archivos.slice();
    }

    const cmp = this._comparador();
    carpetas.sort(cmp);
    archivos.sort(cmp);

    const total = carpetas.length + archivos.length;
    const todos = carpetas.concat(archivos);
    const mostrar = todos.slice(0, this._visibles);

    if (migas) { migas.innerHTML = this._migas(); }
    if (cuenta) { cuenta.textContent = `${total} ${total === 1 ? 'elemento' : 'elementos'}`; }
    if (dx) {
      dx.classList.toggle('mosaico', this._modo === 'mosaico');
      const bs = dx.querySelectorAll('.dx-modo');
      for (let i = 0; i < bs.length; i++) { bs[i].classList.toggle('activo', bs[i].getAttribute('data-modo') === this._modo); }
    }

    const aviso = this._truncado ? '<p class="dx-aviso">La biblioteca es muy grande: aquí se muestran los primeros 6.000 elementos. Usa «Buscar en todo SharePoint» para encontrar el resto.</p>' : '';

    if (!total) {
      const msg = q ? 'No hay documentos que coincidan.'
        : (this._tipo === 'carpeta' ? 'Esta carpeta está vacía.' : (this._archivos.length ? 'No hay documentos en esta vista.' : 'Todavía no hay documentos publicados.'));
      caja.innerHTML = `${aviso}<p class="dx-estado">${msg}</p>`;
      this._pintarLado(); this._pintarCats();
      return;
    }

    const flecha = (col: string): string => this._orden === col ? (this._asc ? ' ▲' : ' ▼') : '';
    const clase = (col: string): string => this._orden === col ? ' class="activo"' : '';
    const cabecera = `<div class="dx-th dx-cols">
      <button type="button" data-sort="nombre"${clase('nombre')}>Nombre${flecha('nombre')}</button>
      <span class="dx-c-cat">Categoría</span>
      <button type="button" class="dx-h-fecha" data-sort="fecha"${clase('fecha')}>Modificado${flecha('fecha')}</button>
      <button type="button" class="dx-h-autor" data-sort="autor"${clase('autor')}>Modificado por${flecha('autor')}</button>
      <button type="button" class="dx-h-tam" data-sort="tam"${clase('tam')}>Tamaño${flecha('tam')}</button></div>`;

    const mas = todos.length > mostrar.length
      ? `<div class="dx-mas"><button type="button" class="dx-link" data-mas="1">Mostrar más (${todos.length - mostrar.length})</button></div>` : '';

    caja.innerHTML = `${aviso}
      <div class="dx-tabla">${cabecera}${mostrar.map(it => this._filaHtml(it, plano)).join('')}</div>
      <div class="dx-mosaico">${mostrar.map(it => this._tileHtml(it)).join('')}</div>${mas}`;

    this._pintarLado();
    this._pintarCats();
    if (this._ancho) { this._ancho.actualizar(); }
  }

  // ---------- búsqueda en todo SharePoint (respeta permisos) ----------
  private _buscarGlobal(): void {
    const texto = this._consulta.trim();
    const caja = this.domElement.querySelector('#docs-global') as HTMLDivElement | null;
    if (!caja || this._globalCargando) { return; }
    if (!texto) {
      caja.innerHTML = '<p class="dx-estado">Escribe qué documento buscas y vuelve a pulsar «Buscar en todo SharePoint».</p>';
      return;
    }
    this._globalCargando = true;
    this._globalConsulta = texto;
    caja.innerHTML = '<p class="dx-estado">Buscando en todo SharePoint...</p>';

    const limpio = texto.replace(/["\\]/g, ' ').replace(/'/g, "''");
    const consulta = encodeURIComponent(`'${limpio} AND IsDocument:true'`);
    const props = encodeURIComponent("'Title,Path,FileExtension,LastModifiedTime,Author,SiteTitle'");
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/search/query?querytext=${consulta}&selectproperties=${props}&rowlimit=25&trimduplicates=true`;

    this._get<{ PrimaryQueryResult?: { RelevantResults?: { Table?: { Rows?: unknown } } } }>(endpoint)
      .then((data) => {
        const prim = data.PrimaryQueryResult;
        const rel = prim && prim.RelevantResults;
        const tabla = rel && rel.Table;
        let rows: unknown = tabla && tabla.Rows;
        if (rows && !Array.isArray(rows) && (rows as { results?: unknown }).results) { rows = (rows as { results: unknown }).results; }
        const lista = (Array.isArray(rows) ? rows : []) as Array<{ Cells: unknown }>;
        this._global = lista.map(r => {
          let celdas = r.Cells as unknown;
          if (celdas && !Array.isArray(celdas) && (celdas as { results?: unknown }).results) { celdas = (celdas as { results: unknown }).results; }
          const mapa: { [k: string]: string } = {};
          (celdas as Array<{ Key: string; Value: string }>).forEach(c => { mapa[c.Key] = c.Value; });
          return { titulo: mapa.Title || '', url: mapa.Path || '', ext: (mapa.FileExtension || '').toLowerCase(),
                   fecha: mapa.LastModifiedTime || '', autor: mapa.Author || '', sitio: mapa.SiteTitle || '' };
        });
      })
      .catch((error) => { this._global = []; console.error('Error en la búsqueda:', error); })
      .then(() => { this._globalCargando = false; this._pintarGlobal(); })
      .catch((error) => { this._globalCargando = false; console.error(error); });
  }

  private _pintarGlobal(): void {
    const caja = this.domElement.querySelector('#docs-global') as HTMLDivElement | null;
    if (!caja) { return; }
    const lista = this._global || [];
    const filas = lista.map(r => {
      const href = this._enlaceDoc(r.url, r.ext, true);
      const meta = [r.sitio, r.autor, this._fecha(r.fecha)].filter(x => x).join(' · ');
      return `<a class="dx-fila" style="grid-template-columns:minmax(0,1fr)" href="${esc(href)}" target="_blank" rel="noopener">
        <span class="dx-c-nombre"><span class="dx-ext" style="background:${this._colorExt(r.ext)}">${esc(r.ext.slice(0, 4) || 'file')}</span>
        <span class="dx-texto"><div class="dx-nombre">${esc(r.titulo || r.url)}</div><div class="dx-ubic">${esc(meta)}</div></span></span></a>`;
    }).join('');
    caja.innerHTML = `<div class="dx"><div><div class="docs-global-cab">En todo SharePoint: «${esc(this._globalConsulta)}»</div>`
      + (lista.length ? filas : '<p class="dx-estado">No se encontraron documentos (solo se muestran los que tienes permiso de ver).</p>') + '</div></div>';
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Configuración de Documentos' },
          groups: [
            {
              groupName: 'General',
              groupFields: [
                PropertyPaneTextField('titulo', { label: 'Título' }),
                PropertyPaneTextField('textoIntro', { label: 'Texto de introducción (opcional)', multiline: true }),
                PropertyPaneTextField('nombreLista', { label: 'Nombre de la biblioteca de SharePoint' })
              ]
            }
          ]
        }
      ]
    };
  }
}
