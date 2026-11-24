// 👉 Ayudantes comunes de las Noticias (listado, detalle y Inicio).
//
//    Convención de títulos: las palabras entre asteriscos se resaltan en rojo, como en stenformwork.com.
//    Ejemplo (en la columna Título de la lista):  Nuevo *centro de formación* en Bogotá
//    Si un sitio no puede mostrar el color (por ejemplo, el Inicio en una sola línea), se usan los asteriscos fuera.

export function esc(valor: unknown): string {
  const texto: string = (valor === undefined || valor === null) ? '' : String(valor);
  return texto
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

// Acepta: texto con URL, {Url}, o el JSON de la columna nativa "Imagen" (Thumbnail) con serverRelativeUrl.
export function urlDeImagen(v: unknown): string {
  if (!v) { return ''; }
  if (typeof v === 'object') { return (v as { Url?: string }).Url || ''; }
  const s = String(v).trim();
  if (s.charAt(0) === '{') {
    try {
      const o = JSON.parse(s) as { serverRelativeUrl?: string; fileName?: string; serverUrl?: string };
      if (o.serverRelativeUrl) { return o.serverRelativeUrl; }
      if (o.serverUrl && o.fileName) { return o.serverUrl + '/' + o.fileName; }
    } catch (e) { return ''; }
    return '';
  }
  return s;
}

// Título con las palabras *resaltadas* convertidas en <span class="rojo">…</span> (ya escapado).
export function tituloHtml(titulo: unknown): string {
  return esc(titulo).replace(/\*([^*]+)\*/g, '<span class="rojo">$1</span>');
}

// Título sin asteriscos (para listas pequeñas, título de la pestaña, etc.).
export function tituloPlano(titulo: unknown): string {
  const t: string = (titulo === undefined || titulo === null) ? '' : String(titulo);
  return t.replace(/\*([^*]+)\*/g, '$1').replace(/\*/g, '');
}

// Etiquetas separadas por ; o , → lista limpia y sin repetidos.
export function etiquetasDe(valor: unknown): string[] {
  if (!valor) { return []; }
  const salida: string[] = [];
  String(valor).split(/[;,]/).forEach((t: string) => {
    const limpio = t.trim();
    if (limpio && salida.indexOf(limpio) === -1) { salida.push(limpio); }
  });
  return salida;
}

export function fechaTexto(iso: string): string {
  return new Date(iso).toLocaleDateString('es-ES', { day: 'numeric', month: 'long', year: 'numeric' });
}

// Estilo (CSS) compartido: resalte rojo y "pastillas" de etiquetas.
export const ESTILO_COMUN: string = `
  .rojo { color: #D70D17; }
  .pildoras { display: flex; flex-wrap: wrap; gap: 8px; }
  .pildora {
    display: inline-block; padding: 7px 16px 8px; font-size: 14px; line-height: 1.2; color: #282323;
    border: .67px solid #282323; border-radius: 43px; background: transparent;
  }
`;
