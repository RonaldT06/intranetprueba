import { DisplayMode } from '@microsoft/sp-core-library';

// 👉 Ayudante común: hace que un bloque de un webpart ocupe todo el ancho de la página (de borde a borde) en modo lectura.
//    Misma técnica que la portada (Bienvenida), los Accesos rápidos y el Mapa: se mide el contenedor de desplazamiento
//    de la página (`contentScrollRegion`, usando clientWidth para no provocar scroll horizontal) y se fija un margen
//    izquierdo negativo y un ancho igual al suyo. En modo edición no se aplica (así no tapa las barras de edición).
export interface IAnchoCompleto {
  actualizar(): void;
  liberar(): void;
}

export function anchoCompleto(
  anfitrion: HTMLElement,
  selector: string,
  modoActual: () => DisplayMode
): IAnchoCompleto {
  let observador: ResizeObserver | undefined;

  const region = (): HTMLElement | null =>
    document.querySelector('[data-automation-id="contentScrollRegion"]') as HTMLElement | null;

  const ajustar = (): void => {
    const raiz = anfitrion.querySelector(selector) as HTMLElement | null;
    if (!raiz) { return; }
    raiz.style.marginLeft = '0';
    raiz.style.width = 'auto';
    if (modoActual() === DisplayMode.Edit) { return; }
    const r = region();
    if (!r) { return; }
    raiz.style.marginLeft = (r.getBoundingClientRect().left - raiz.getBoundingClientRect().left) + 'px';
    raiz.style.width = r.clientWidth + 'px';
  };

  const alCambiar = (): void => { ajustar(); };
  window.addEventListener('resize', alCambiar);
  const rg = region();
  if (rg && typeof ResizeObserver !== 'undefined') {
    observador = new ResizeObserver(alCambiar);
    observador.observe(rg);
  }

  return {
    actualizar: (): void => {
      ajustar();
      window.requestAnimationFrame(ajustar);
      window.setTimeout(ajustar, 400);
    },
    liberar: (): void => {
      window.removeEventListener('resize', alCambiar);
      if (observador) { observador.disconnect(); observador = undefined; }
    }
  };
}
