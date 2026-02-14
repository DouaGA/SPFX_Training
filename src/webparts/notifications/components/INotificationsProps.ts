import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface INotification {
  id: number;
  type: 'info' | 'success' | 'warning' | 'error';
  title: string;
  message: string;
  employeeName?: string;
  employeeId?: number;
  department?: string;
  timestamp: Date;
  read: boolean;
}

export interface INotificationsProps {
  listName: string;
  context: WebPartContext;
}