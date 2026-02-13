import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

// IMPORTEZ strings et UTILISEZ-LE !
import * as strings from 'DashboardWebPartStrings';
import Dashboard from './components/Dashboard';
import { IDashboardProps } from './components/IDashboardProps';
import { getSP } from './pnpConfig';

export interface IDashboardWebPartProps {
  listName: string;
}

export default class DashboardWebPart extends BaseClientSideWebPart<IDashboardWebPartProps> {

  public async onInit(): Promise<void> {
    await super.onInit();
    getSP(this.context);
  }

  public render(): void {
    const element: React.ReactElement<IDashboardProps> = React.createElement(
      Dashboard,
      {
        listName: this.properties.listName || 'EmployeeSpfx',
        context: this.context
      }
    );

    ReactDom.render(element, this.domElement);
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
            description: strings.PropertyPaneDescription // UTILISÉ !
          },
          groups: [
            {
              groupName: strings.BasicGroupName, // UTILISÉ !
              groupFields: [
                PropertyPaneTextField('listName', {
                  label: 'SharePoint List Name',
                  value: 'EmployeeSpfx'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}