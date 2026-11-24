import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import styles from './HelloWorldWebPart.module.scss';
import logoSten from './assets/logo-sten-blanco.png';

export interface IHelloWorldWebPartProps {
}

export default class HelloWorldWebPart extends BaseClientSideWebPart<IHelloWorldWebPartProps> {
public render(): void {
  this.domElement.innerHTML = `
    <style>
      .stenNav {
        display: flex;
        align-items: center;
        background: #D70D17; /* Rojo Sten oficial */
        padding: 0 16px;
        font-family: 'Arimo', Arial, sans-serif;
      }
      .stenNav-logo img {
        height: 32px;
        display: block;
      }
      .stenNav-logo {
        margin-right: 24px;
        display: flex;
        align-items: center;
      }
      .stenNav-list {
        display: flex;
        list-style: none;
        margin: 0;
        padding: 0;
      }
      .stenNav-item a {
        display: block;
        padding: 14px 16px;
        color: #ffffff;
        text-decoration: none;
        font-size: 14px;
        transition: background-color 0.2s ease, box-shadow 0.2s ease;
      }
      .stenNav-item a:hover {
        background-color: #282323; /* Gris Sten oficial */
        box-shadow: inset 0 -3px 0 #ffffff;
      }
    </style>

    <nav class="stenNav">
      <div class="stenNav-logo">
        <img src="${logoSten}" alt="STEN" />
      </div>
      <ul class="stenNav-list">
        <li class="stenNav-item"><a href="#">Inicio</a></li>
        <li class="stenNav-item"><a href="#">Noticias</a></li>
        <li class="stenNav-item"><a href="#">Áreas</a></li>
        <li class="stenNav-item"><a href="#">Documentos</a></li>
        <li class="stenNav-item"><a href="#">Aplicaciones</a></li>
        <li class="stenNav-item"><a href="#">Soporte TI</a></li>
        <li class="stenNav-item"><a href="#">Directorio</a></li>
      </ul>
    </nav>
  `;
}

  

  protected onInit(): Promise<void> {
    return super.onInit();
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
