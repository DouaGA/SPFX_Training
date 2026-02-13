import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IDepartmentStat {
  name: string;
  count: number;
  activeCount: number;
  percentage: number;
  color: string;
}

export interface IActivityLog {
  id: number;
  action: 'add' | 'update' | 'delete';
  employeeName: string;
  department: string;
  timestamp: Date;
}

export interface IDashboardProps {
  listName: string;
  context: WebPartContext;
}