import * as React from 'react';
import * as ReactDom from 'react-dom';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import ExcelToSharePointListImporter from './components/ExcelToSharePointListImporter';
import { IExcelToSharePointListImporterProps } from './components/IExcelToSharePointListImporterProps';

export interface IExcelToSharePointListImporterWebPartProps {
  description: string;
}

export default class ExcelToSharePointListImporterWebPart extends BaseClientSideWebPart<IExcelToSharePointListImporterWebPartProps> {
    private loadMonaSansFont(): void {
    const fontLink = "https://fonts.googleapis.com/css2?family=Mona+Sans:ital,wght@0,200..900;1,200..900&display=swap";
    const linkId = "google-font-mona-sans";

    if (!document.getElementById(linkId)) {
      const link = document.createElement("link");
      link.id = linkId;
      link.rel = "stylesheet";
      link.href = fontLink;
      document.head.appendChild(link);
    }
  }

  public render(): void {
    this.loadMonaSansFont(); // 💡 Load font before rendering component
    const element: React.ReactElement<IExcelToSharePointListImporterProps> = React.createElement(
      ExcelToSharePointListImporter,
      {
        context: this.context,
        siteUrl: this.context.pageContext.web.absoluteUrl,
      }
    );
    ReactDom.render(element, this.domElement);
  }
}