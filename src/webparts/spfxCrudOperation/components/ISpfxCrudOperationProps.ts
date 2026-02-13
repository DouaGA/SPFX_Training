import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface ISpfxCrudOperationProps {
  description: string;
  listName: string;        // AJOUTÉ
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: WebPartContext; // AJOUTÉ
}