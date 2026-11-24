// 👉 Países de STEN: detecta el país de una persona a partir de su campo "Oficina" (p. ej. "20 Colombia", "01 Barcelona",
//    "35 USA") y, si está vacío, del dominio de su correo. Las banderas son dibujos SVG sencillos dentro del código
//    (los emoji de bandera no se ven en Windows y no se pueden descargar imágenes externas).
export interface IPais { codigo: string; nombre: string; }

const PAISES: { [codigo: string]: string } = {
  ES: 'España', PT: 'Portugal', MX: 'México', GT: 'Guatemala', DO: 'R. Dominicana',
  CO: 'Colombia', EC: 'Ecuador', BR: 'Brasil', US: 'EE. UU.', PL: 'Polonia'
};

// Orden importa: lo más específico primero (ej. "Madrid Cundinamarca" es Colombia, no España).
const REGLAS: Array<[string, RegExp]> = [
  ['CO', /colombia|cundinamarca|bogota|medellin|cali\b|rionegro|soledad|barranquilla|cartagena|bucaramanga|antioquia/],
  ['MX', /mexico|cdmx|monterrey|guadalajara|queretaro|puebla/],
  ['PT', /portugal|lisboa|porto|oporto/],
  ['PL', /polonia|poland|polska|varsovia|warszawa/],
  ['US', /\busa\b|\beeuu\b|estados unidos|united states|\bu\.?s\.?a\.?\b|miami|houston|new york|nueva york/],
  ['BR', /brasil|brazil|sao paulo|rio de janeiro/],
  ['EC', /ecuador|quito|guayaquil/],
  ['GT', /guatemala/],
  ['DO', /dominicana|santo domingo/],
  ['ES', /espana|spain|barcelona|madrid|valencia|malaga|santander|mallorca|palma|tenerife|sevilla|casarrubios|galicia|las palmas|murcia|zaragoza|bilbao|vigo|coruna|alicante|granada|toledo|canarias|asturias|navarra|pamplona|girona|tarragona|lleida/]
];

const DOMINIOS: { [dominio: string]: string } = { 'stencolombia.com': 'CO', 'sten.mx': 'MX', 'sten.es': 'ES' };

function norm(t: string): string {
  return (t || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').trim();
}

export function paisDe(oficina: string, email: string): IPais | undefined {
  const o = norm(oficina);
  let codigo = '';
  if (o) {
    for (let i = 0; i < REGLAS.length && !codigo; i++) { if (REGLAS[i][1].test(o)) { codigo = REGLAS[i][0]; } }
  }
  if (!codigo) {
    const dom = ((email || '').split('@')[1] || '').toLowerCase();
    codigo = DOMINIOS[dom] || '';
  }
  return codigo ? { codigo, nombre: PAISES[codigo] } : undefined;
}

// Bandera en SVG (proporción 3:2). Dibujos simplificados, sin escudos.
export function banderaSvg(codigo: string): string {
  const r = (x: number, y: number, w: number, h: number, c: string): string => `<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="${c}"/>`;
  let d = '';
  switch (codigo) {
    case 'ES': d = r(0, 0, 30, 20, '#C60B1E') + r(0, 5, 30, 10, '#FFC400'); break;
    case 'PT': d = r(0, 0, 30, 20, '#FF0000') + r(0, 0, 12, 20, '#006600') + '<circle cx="12" cy="10" r="3.6" fill="#FFE000"/><circle cx="12" cy="10" r="2" fill="#FF0000"/>'; break;
    case 'MX': d = r(0, 0, 10, 20, '#006847') + r(10, 0, 10, 20, '#FFFFFF') + r(20, 0, 10, 20, '#CE1126') + '<circle cx="15" cy="10" r="2.6" fill="#8C6A2F"/>'; break;
    case 'GT': d = r(0, 0, 10, 20, '#4997D0') + r(10, 0, 10, 20, '#FFFFFF') + r(20, 0, 10, 20, '#4997D0') + '<circle cx="15" cy="10" r="2.4" fill="#5A9E57"/>'; break;
    case 'DO': d = r(0, 0, 30, 20, '#FFFFFF') + r(0, 0, 13, 8, '#002D62') + r(17, 0, 13, 8, '#CE1126') + r(0, 12, 13, 8, '#CE1126') + r(17, 12, 13, 8, '#002D62'); break;
    case 'CO': d = r(0, 0, 30, 10, '#FCD116') + r(0, 10, 30, 5, '#003893') + r(0, 15, 30, 5, '#CE1126'); break;
    case 'EC': d = r(0, 0, 30, 10, '#FFDD00') + r(0, 10, 30, 5, '#034EA2') + r(0, 15, 30, 5, '#ED1C24') + '<circle cx="15" cy="10" r="2.4" fill="#8B6B2F"/>'; break;
    case 'BR': d = r(0, 0, 30, 20, '#009C3B') + '<polygon points="15,2 27.5,10 15,18 2.5,10" fill="#FFDF00"/><circle cx="15" cy="10" r="4.4" fill="#002776"/>'; break;
    case 'US': {
      d = r(0, 0, 30, 20, '#FFFFFF');
      for (let i = 0; i < 7; i++) { d += r(0, i * 2 * (20 / 13), 30, 20 / 13, '#B22234'); }
      d += r(0, 0, 13, 20 * 7 / 13, '#3C3B6E');
      break;
    }
    case 'PL': d = r(0, 0, 30, 10, '#FFFFFF') + r(0, 10, 30, 10, '#DC143C'); break;
    default: return '';
  }
  return `<svg class="dir-bandera" viewBox="0 0 30 20" aria-hidden="true" focusable="false">${d}</svg>`;
}
