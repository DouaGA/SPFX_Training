import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'NotificationsWebPartStrings';
import Notifications from './components/Notifications';
import { INotificationsProps } from './components/INotificationsProps';
import { getSP } from './pnpConfig';

export interface INotificationsWebPartProps {
  listName: string;
}

export default class NotificationsWebPart extends BaseClientSideWebPart<INotificationsWebPartProps> {

  // SUPPRIMER ces lignes si non utilisées
  // private _isDarkTheme: boolean = false;
  // private _environmentMessage: string = '';

  public async onInit(): Promise<void> {
    await super.onInit();
    getSP(this.context);
  }

  public render(): void {
    const element: React.ReactElement<INotificationsProps> = React.createElement(
      Notifications,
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
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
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