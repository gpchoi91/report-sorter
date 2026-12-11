import { Graph } from '../services/graph';
import { IAppConfig } from '../services/config';
import { SingleApp } from '../services/singleApp';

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
  /**
   * 이 기능만 여는 전용 Teams 앱(1.85.0, 'chat' = 「채팅 보내기」 앱, 주소 ?app=chat).
   * 처음 화면·다른 기능 타일 없이 그 기능 화면만 보이고, 앱 바로가기(appLink)도 그 전용 앱을 가리킨다.
   */
  only?: SingleApp;
}
