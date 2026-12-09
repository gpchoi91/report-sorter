import { Graph } from '../services/graph';
import { IAppConfig } from '../services/config';

export interface IReportSorterProps {
  graph: Graph;
  config: IAppConfig;
  isDarkTheme: boolean;
  /** 담임 알림 채팅에 넣을 앱 바로가기 주소 */
  appLink?: string;
  /** 처음에 열 기능(딥링크 subEntityId 또는 ?feature=) */
  initialFeature?: string;
  /** 브라우저에서 열었을 때만: 이 컴퓨터에서 로그아웃(공용 PC) */
  onSignOut?: () => void;
}
