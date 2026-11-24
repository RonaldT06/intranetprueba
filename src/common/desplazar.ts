// 👉 Desplazamiento suave a una sección de la misma página (para el menú de las páginas de una sola hoja).
//    No toca la dirección (#) a propósito: la página de Documentos usa el # para recordar la carpeta abierta.
export function irA(id: string): boolean {
  const el = document.getElementById(id);
  if (!el) { return false; }
  const reducir = !!(window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches);
  el.scrollIntoView({ behavior: reducir ? 'auto' : 'smooth', block: 'start' });
  return true;
}

// Sección "activa": la última cuyo borde superior ya pasó la línea de referencia (en píxeles desde arriba).
export function seccionActiva(ids: string[], linea: number): string {
  let activa = ids.length ? ids[0] : '';
  ids.forEach(id => {
    const el = document.getElementById(id);
    if (el && el.getBoundingClientRect().top <= linea) { activa = id; }
  });
  return activa;
}
