import * as React from 'react';
import { Graph } from '../services/graph';
import { IAppConfig, IAppData, featureState, isAdmin, myClasses } from '../services/config';
import { shortName } from '../services/classify';
import { appHomonyms, homonymLinks, permissionWho } from '../services/names';
import { isTestEnv } from '../services/env';
import { rosterYearFor } from '../services/clubRoster';
import { rosterRecordYearOf } from '../services/myClass';
import { featureLink } from '../services/enrollment';
import { ITellOptions, VolunteerStore, clsOfHr } from '../services/volunteerStore';
import { useSchoolAccounts } from './useSchoolAccounts';

/** 봉사활동 화면들이 함께 쓰는 것(저장소, 나, 담임 안내에 쓸 명단) */
export interface IVolCtx {
  graph: Graph;
  data: IAppData;
  year: number;
  store: VolunteerStore;
  me: { name: string; emails: string[]; admin: boolean; classes: string[] };
  tell: ITellOptions;
  /** 담임께 알릴 수 없는 까닭(담임이 볼 화면이 아직 선생님께 안 열림). 테스트 주소는 나와의 채팅으로만 가므로 막지 않는다 */
  tellOff?: string;
  appLink?: string;
}

/** 담임이 받을 채팅의 바로가기: 우리 반 › 봉사활동 탭 */
export const VOL_CLASS_LINK = 'myclass:volunteer';

export function useVolunteer(p: { graph: Graph; data: IAppData; config: IAppConfig; appLink?: string }): IVolCtx {
  const { graph, data, config, appLink } = p;
  const school = useSchoolAccounts();
  // 명단이 아직 지난 학년도 것이면 그 학년도(새 학년도 명단으로 바뀔 때 함께 넘어간다)
  const year = rosterRecordYearOf(rosterYearFor(data));
  // 학교 계정 목록이 늦게 와도 저장소는 그대로(적던 화면이 다시 열리지 않게)
  const store = React.useMemo(() => new VolunteerStore(graph, data.settingsLoc, data.driveId, year), [graph, data.settingsLoc, data.driveId, year]);
  return React.useMemo(() => {
    const mine = myClasses(data.homerooms, data.me, data.myClass, permissionWho(data, school ? { school } : {}));
    const open = featureState(data.settings, 'volunteer').mode === 'all' && featureState(data.settings, 'myclass').mode === 'all';
    const emails = [data.me.mail, data.me.userPrincipalName].map((x) => (x || '').trim().toLowerCase()).filter((x, i, a) => !!x && a.indexOf(x) === i);
    return {
      graph,
      data,
      year,
      store,
      tellOff: open || isTestEnv() ? undefined : '봉사활동 기록하기와 우리 반을 ‘모두 사용’으로 열어야 담임 선생님이 볼 수 있어, 지금은 채팅을 보내지 않습니다. 연 뒤에 ‘내가 기록한 활동’에서 알릴 수 있습니다.',
      me: { name: shortName(data.me.displayName), emails, admin: isAdmin(config, data), classes: mine.map(clsOfHr) },
      tell: { homerooms: data.homerooms, me: data.me, myClasses: mine, homonyms: appHomonyms(data), links: homonymLinks(data.settings), appLink: featureLink(appLink, VOL_CLASS_LINK) },
      appLink
    };
  }, [graph, data, config, appLink, school, store, year]);
}
