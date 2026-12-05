import { Graph } from '../services/graph';
import { IAppConfig } from '../services/config';

export interface IReportSorterProps {
  graph: Graph;
  config: IAppConfig;
  isDarkTheme: boolean;
  /** 담임 알림 채팅에 넣을 앱 바로가기 주소 */
  appLink?: string;
}
