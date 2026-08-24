import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'ReportBuilderWebPartStrings';
import ReportBuilder from './components/ReportBuilder';
import { IReportBuilderProps } from './components/IReportBuilderProps';

export interface IReportBuilderWebPartProps {
  description: string;
}

export default class ReportBuilderWebPart extends BaseClientSideWebPart<IReportBuilderWebPartProps> {

  private _isDarkTheme: boolean = false;

  public render(): void {
    const element: React.ReactElement<IReportBuilderProps> = React.createElement(
      ReportBuilder,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        context: this.context
      }
    );

    const spAppBar = document.getElementById("sp-appBar");
    const spCommandBar = document.getElementById("spCommandBar");
    const workbenchPageContent = document.getElementById("workbenchPageContent");
    const spSiteHeader = document.getElementById("spSiteHeader");
    const SuiteNavWrapper = document.getElementById("SuiteNavWrapper");
    const leftNav = document.getElementById("spLeftNav");

    if (spAppBar != null && spAppBar != undefined) {
      spAppBar.setAttribute("style", "display:none;");
    }

    if (spCommandBar != null && spCommandBar != undefined) {
      spCommandBar.setAttribute("style", "display:none;");
    }

    if (workbenchPageContent != null && workbenchPageContent != undefined) {
      workbenchPageContent.setAttribute("style", "max-width: 1800px;width:1500px");
    }

    if (spSiteHeader != null && spSiteHeader != undefined) {
      spSiteHeader.setAttribute("style", "display:none;");
    }

    if (leftNav != null && leftNav != undefined) {
      leftNav.setAttribute("style", "display:none;");
    }

    if (SuiteNavWrapper != null && SuiteNavWrapper != undefined) {
      SuiteNavWrapper.setAttribute("style", "display:none;");
    }

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    return Promise.resolve();
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }
    this._isDarkTheme = !!currentTheme.isInverted;
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
