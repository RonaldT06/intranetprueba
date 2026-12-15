// 👉 Aplicaciones favoritas de cada persona: las comparten la página Aplicaciones (donde se marcan con la estrella)
//    y la barra «Mis favoritas» del encabezado (que las muestra en todas las páginas del Intranet y de los sitios de área).
//
//    Se guardan en el navegador (localStorage), una lista por usuario, y cada favorita lleva su nombre, su enlace y su logo,
//    de modo que la barra no necesita leer ninguna lista de SharePoint. La clave de identidad es el enlace (así «Outlook»
//    marcada en el Intranet también aparece marcada en el sitio de Comercial, aunque cada sitio tenga su propia lista).
//    Siempre dentro de try/catch: si el navegador no permite almacenamiento, simplemente no hay favoritas.

import logoOutlook from '../webparts/aplicaciones/assets/outlook.png';
import logoTeams from '../webparts/aplicaciones/assets/teams.png';
import logoOneDrive from '../webparts/aplicaciones/assets/onedrive.png';
import logoSic4 from '../webparts/aplicaciones/assets/sic4.png';
import logoZoho from '../webparts/aplicaciones/assets/zoho.png';
import logoTickets from '../webparts/aplicaciones/assets/tickets.png';
import logoDocuware from '../webparts/aplicaciones/assets/docuware.png';

export interface IFavorita {
  t: string;    // nombre de la aplicación
  u: string;    // enlace (https://… o /ruta)
  l?: string;   // logo propio de la fila (columna Logo), si lo tiene
}

const EVENTO = 'sten-favoritas-cambio';
const PREFIJO = 'sten-apps-fav2:';
export const CLAVE_VIEJA = 'sten-apps-fav:';   // versión 1: solo números (Id de la fila); se migra una vez desde el Intranet

// Logos que viajan dentro del paquete: se usan si el nombre contiene la palabra clave y la fila no trae logo propio.
const LOGOS_INCLUIDOS: Array<{ clave: string; logo: string }> = [
  { clave: 'sic4', logo: logoSic4 },
  { clave: 'zoho', logo: logoZoho },
  { clave: 'docuware', logo: logoDocuware },
  { clave: 'incidencias', logo: logoTickets },
  { clave: 'outlook', logo: logoOutlook },
  { clave: 'teams', logo: logoTeams },
  { clave: 'onedrive', logo: logoOneDrive }
];

function norm(t: string): string {
  return (t || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').trim();
}

export function logoIncluidoDe(titulo: string): string {
  const n = norm(titulo);
  for (let i = 0; i < LOGOS_INCLUIDOS.length; i++) {
    if (n.indexOf(LOGOS_INCLUIDOS[i].clave) !== -1) { return LOGOS_INCLUIDOS[i].logo; }
  }
  return '';
}

export function claveUrl(url: string): string {
  return (url || '').trim().toLowerCase().split('#')[0].replace(/\/+$/, '');
}

function claveUsuario(usuario: string): string {
  return PREFIJO + (usuario || '').toLowerCase();
}

function esUrlSegura(u: string): boolean {
  return /^https?:\/\//i.test(u) || (u.charAt(0) === '/' && u.charAt(1) !== '/');
}

export function leerFavoritas(usuario: string): IFavorita[] {
  try {
    const v = JSON.parse(window.localStorage.getItem(claveUsuario(usuario)) || '[]') as unknown;
    if (!Array.isArray(v)) { return []; }
    const salida: IFavorita[] = [];
    (v as unknown[]).forEach(x => {
      const o = x as { t?: unknown; u?: unknown; l?: unknown };
      if (o && typeof o.t === 'string' && typeof o.u === 'string' && esUrlSegura(o.u)) {
        salida.push({ t: o.t, u: o.u, l: typeof o.l === 'string' && esUrlSegura(o.l) ? o.l : undefined });
      }
    });
    return salida;
  } catch (e) { return []; }
}

export function guardarFavoritas(usuario: string, lista: IFavorita[]): void {
  try { window.localStorage.setItem(claveUsuario(usuario), JSON.stringify(lista)); } catch (e) { /* sin almacenamiento: no pasa nada */ }
  try { window.dispatchEvent(new CustomEvent(EVENTO)); } catch (e) { /* navegador muy antiguo */ }
}

export function esFavorita(lista: IFavorita[], url: string): boolean {
  const k = claveUrl(url);
  return !!k && lista.some(f => claveUrl(f.u) === k);
}

// Marca o desmarca una aplicación y avisa a la barra del encabezado. Devuelve la lista nueva.
export function alternarFavorita(usuario: string, fav: IFavorita): IFavorita[] {
  const lista = leerFavoritas(usuario);
  const k = claveUrl(fav.u);
  const i = lista.map(f => claveUrl(f.u)).indexOf(k);
  if (i === -1) { lista.push(fav); } else { lista.splice(i, 1); }
  guardarFavoritas(usuario, lista);
  return lista;
}

// Escucha los cambios (en esta pestaña y en otras). Devuelve la función para dejar de escuchar.
export function alCambiarFavoritas(fn: () => void): () => void {
  const aviso = (): void => { fn(); };
  const almacen = (e: StorageEvent): void => { if (e.key && e.key.indexOf(PREFIJO) === 0) { fn(); } };
  window.addEventListener(EVENTO, aviso);
  window.addEventListener('storage', almacen);
  return () => { window.removeEventListener(EVENTO, aviso); window.removeEventListener('storage', almacen); };
}

// Migración de la versión 1 (números = Id de la lista del Intranet) a la versión 2. Se llama solo desde el Intranet,
// que es donde se marcaron; después se borra la clave vieja para no repetirla.
export function migrarFavoritasViejas(usuario: string, apps: Array<{ id: number; t: string; u: string; l?: string }>): void {
  try {
    const crudo = window.localStorage.getItem(CLAVE_VIEJA + (usuario || '').toLowerCase());
    if (!crudo) { return; }
    const ids = JSON.parse(crudo) as unknown;
    window.localStorage.removeItem(CLAVE_VIEJA + (usuario || '').toLowerCase());
    if (!Array.isArray(ids) || !ids.length) { return; }
    const lista = leerFavoritas(usuario);
    apps.forEach(a => {
      if ((ids as unknown[]).indexOf(a.id) !== -1 && a.u && !esFavorita(lista, a.u)) { lista.push({ t: a.t, u: a.u, l: a.l }); }
    });
    guardarFavoritas(usuario, lista);
  } catch (e) { /* si algo falla, las favoritas se vuelven a marcar con la estrella */ }
}
