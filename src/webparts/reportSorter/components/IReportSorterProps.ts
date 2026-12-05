import { Graph } from '../services/graph';
import { IAppConfig } from '../services/config';

export interface IReportSorterProps {
  graph: Graph;
  config: IAppConfig;
  isDarkTheme: boolean;
}
