import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

export interface IZonasHorariasWebPartProps {
  titulo: string;
}

interface IZonaPais {
  pais: string;
  ciudad: string;
  timeZone: string;
}

export default class ZonasHorariasWebPart extends BaseClientSideWebPart<IZonasHorariasWebPartProps> {

  private _intervalId: number | undefined;

  // 👉 Estados Unidos tiene varias zonas horarias; se dejó "America/New_York" (hora del Este)
  //    por ser la más habitual en operaciones con Latinoamérica. Si STEN maneja otra
  //    (Central, Pacífico), cambiar el timeZone de ese ítem o duplicar la tarjeta.
  private zonas: IZonaPais[] = [
    { pais: 'Brasil',              ciudad: 'São Paulo',        timeZone: 'America/Sao_Paulo' },
    { pais: 'Colombia / Ecuador',    ciudad: 'Bogotá / Quito',           timeZone: 'America/Bogota' },
    { pais: 'Guatemala',           ciudad: 'Ciudad de Guatemala', timeZone: 'America/Guatemala' },
    { pais: 'Rep. Dominicana',     ciudad: 'Santo Domingo',    timeZone: 'America/Santo_Domingo' },
    { pais: 'México',              ciudad: 'Ciudad de México', timeZone: 'America/Mexico_City' },
    { pais: 'España',              ciudad: 'Barcelona',        timeZone: 'Europe/Madrid' },
    { pais: 'Portugal',            ciudad: 'Lisboa',           timeZone: 'Europe/Lisbon' },
    { pais: 'Estados Unidos',      ciudad: 'Nueva York (ET)',  timeZone: 'America/New_York' },
  ];

  public render(): void {
    const tarjetasHtml = this.zonas
      .map((zona, index) => `
        <div class="zh-card" data-tz="${zona.timeZone}" data-index="${index}">
          <div class="zh-titulo">
            <span class="zh-marca">STEN</span> <span class="zh-pais">${zona.pais}</span>
          </div>
          <div class="zh-ciudad">${zona.ciudad}<span class="zh-offset" id="zh-offset-${index}"></span></div>
          <div class="zh-hora" id="zh-hora-${index}">--:--:--</div>
          <div class="zh-fecha" id="zh-fecha-${index}"></div>
        </div>
      `)
      .join('');

    this.domElement.innerHTML = `
      <style>
        .zh-wrapper { font-family: 'Arimo', Arial, sans-serif; padding: 24px 16px; }
        .zh-header { max-width: 1100px; margin: 0 auto 16px; }
        .zh-header h2 { margin: 0; font-size: 24px; color: #282323; }
        .zh-grid {
          display: flex; flex-wrap: wrap; gap: 14px; max-width: 1100px; margin: 0 auto;
        }
        .zh-card {
          flex: 1 1 190px; max-width: 220px; background: #ffffff; border: 1px solid #e5e5e5;
          border-top: 4px solid #D70D17; border-radius: 8px; padding: 14px 16px; text-align: center;
          transition: box-shadow 0.2s ease;
        }
        .zh-card:hover { box-shadow: 0 4px 12px rgba(0,0,0,0.12); }
        .zh-titulo { font-size: 15px; font-weight: 700; margin-bottom: 2px; }
        .zh-marca { color: #D70D17; }
        .zh-pais { color: #282323; }
        .zh-ciudad { font-size: 12px; color: #767171; margin-bottom: 10px; }
        .zh-offset { margin-left: 4px; }
        .zh-hora { font-size: 26px; font-weight: 700; color: #282323; letter-spacing: 0.5px; font-variant-numeric: tabular-nums; }
        .zh-fecha { font-size: 11px; color: #767171; margin-top: 4px; text-transform: capitalize; }
      </style>
      <div class="zh-wrapper">
        <div class="zh-header"><h2>${this.properties.titulo || 'Nuestras oficinas'}</h2></div>
        <div class="zh-grid">${tarjetasHtml}</div>
      </div>
    `;

    this._actualizarHoras();
    if (this._intervalId) {
      window.clearInterval(this._intervalId);
    }
    this._intervalId = window.setInterval(() => this._actualizarHoras(), 1000);
  }

  private _actualizarHoras(): void {
    const ahora = new Date();

    this.zonas.forEach((zona, index) => {
      const horaEl = this.domElement.querySelector(`#zh-hora-${index}`);
      const fechaEl = this.domElement.querySelector(`#zh-fecha-${index}`);
      const offsetEl = this.domElement.querySelector(`#zh-offset-${index}`);

      if (horaEl) {
        horaEl.textContent = new Intl.DateTimeFormat('es-ES', {
          timeZone: zona.timeZone,
          hour: '2-digit',
          minute: '2-digit',
          second: '2-digit',
          hour12: false
        }).format(ahora);
      }

      if (fechaEl) {
        fechaEl.textContent = new Intl.DateTimeFormat('es-ES', {
          timeZone: zona.timeZone,
          weekday: 'short',
          day: 'numeric',
          month: 'short'
        }).format(ahora);
      }

      if (offsetEl) {
        const formatoOffset = new Intl.DateTimeFormat('en-US', {
          timeZone: zona.timeZone,
          timeZoneName: 'shortOffset'
        }).format(ahora);
        const offsetPart = formatoOffset.match(/(?:GMT|UTC)[+-].*$/);
        offsetEl.textContent = offsetPart ? ` · ${offsetPart[0]}` : '';
      }
    });
  }

  protected onDispose(): void {
    if (this._intervalId) {
      window.clearInterval(this._intervalId);
      this._intervalId = undefined;
    }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}