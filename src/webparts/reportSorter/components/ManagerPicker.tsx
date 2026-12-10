import * as React from 'react';
import { IAppConfig, IAppData, IAppSettings, IPerson, isAdmin, managerWho, noEmailPeople, saveSettingsAs } from '../services/config';
import { IMyName, isMeStrict } from '../services/names';
import { useSchoolAccounts } from './useSchoolAccounts';
import { Graph } from '../services/graph';
import { shortName } from '../services/classify';
import { addedPeople, notifyNewManagers, managerFeature } from '../services/handover';
import { featureLink } from '../services/enrollment';
import { audit } from '../services/audit';
import { ManagerRequestStore, notifyHandover } from '../services/managerRequest';
import { PersonPicker } from './PersonPicker';

/**
 * 담당자(관리자 포함) 바꾸기 창. 관리자와 그 기능의 담당자 본인이 쓸 수 있다(인수인계).
 * 저장하면 앱 설정 파일에 쓰고, 고르면 새로 들어온 사람에게 1:1 채팅으로 알린다.
 */
export function ManagerPicker(props: {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  /** 설정 항목 이름(변경 기록용) */
  settingsKey: string;
  /** 알림에 쓸 역할 이름(예: '수업 변경 안내 담당자') */
  role: string;
  current: IPerson[];
  apply: (s: IAppSettings, list: IPerson[]) => IAppSettings;
  onSettings: (s: IAppSettings) => void;
  onDismiss: () => void;
  onNotified?: (r: { sent: number; failed: string[] }) => void;
  /** 부모 화면이 권한 판정에 쓰는 나(같은 함수·같은 자료로 '나' 표시, C9). 없으면 처음 화면이 읽은 학교 계정 목록으로 */
  who?: IMyName;
}): React.ReactElement {
  const { graph, data, config } = props;
  const myMail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  const myName = shortName(data.me.displayName);
  const admin = isAdmin(config, data);
  // 이메일 항목은 이메일로, 이름만 적힌 항목은 담당자 판정과 같은 규칙(같은 이름 선생님이면 엄격하게)
  const school = useSchoolAccounts();
  const own = React.useMemo(() => managerWho(data, school ? { school } : {}), [data, school]);
  const who = props.who || own;
  const isMe = (p: IPerson): boolean => (p.email && p.email.trim() ? p.email.trim().toLowerCase() === myMail : who ? isMeStrict(p.name, who) : p.name === myName);
  const adminRole = props.settingsKey === 'admins';
  return (
    <PersonPicker
      graph={graph}
      data={data}
      config={config}
      title={`${props.role} 바꾸기`}
      subText={
        adminRole
          ? '관리자는 ⚙️ 관리 화면을 쓰고, 오류·개선 요청을 받습니다. 여러 명이면 요청이 모두에게 갑니다.'
          : `선생님을 넣거나 빼서 인수인계할 수 있습니다. 담당자가 없어도 관리자는 언제나 이 기능을 쓰고 담당자를 정할 수 있습니다.`
      }
      initial={props.current.slice()}
      minCount={adminRole ? 1 : 0}
      notifyLabel="새로 들어온 선생님께 채팅으로 알리기"
      flagNoEmail={adminRole}
      warn={(list) => {
        // 관리자 목록은 저장한 뒤의 실제 권한으로 판단한다(기본 관리자·이름만 항목 규칙 포함)
        const lose = adminRole
          ? admin && !isAdmin(config, { me: data.me, settings: props.apply(data.settings, list) })
          : props.current.some(isMe) && !list.some(isMe) && !admin;
        const self = lose ? `선생님 자신이 빠져 있어 저장하면 더는 ${adminRole ? '관리 화면을' : '이 기능을'} 쓸 수 없습니다.` : '';
        // 이메일 없이 이름만 있는 관리자 항목은 적용되지 않는다(동명이인 권한 상승 막기)
        const bare = adminRole ? noEmailPeople(list) : [];
        const noMail = bare.length
          ? `${bare.map((p) => p.name).join(', ')} 선생님은 이메일이 없어 관리자로 적용되지 않습니다. 목록에서 다시 골라 주세요.`
          : '';
        return [self, noMail].filter(Boolean).join(' ') || undefined;
      }}
      onSave={async (list, notify) => {
        const next = await saveSettingsAs(graph, data, props.apply(data.settings, list), props.settingsKey, myName);
        props.onSettings(next);
        const added = addedPeople(props.current, list);
        const removed = addedPeople(list, props.current);
        audit(
          'admin',
          `${props.role} 바꿈`,
          list.length,
          [added.length ? `넣음: ${added.map((p) => p.name).join(', ')}` : '', removed.length ? `뺌: ${removed.map((p) => p.name).join(', ')}` : '']
            .filter(Boolean)
            .join(' / ')
        );
        // 관리자가 아닌 담당자가 넣고 뺐으면 관리자에게 알린다(담당자 요청 허락 절차를 건너뛴 변경을 알 수 있게)
        if (!admin && !adminRole && (added.length || removed.length))
          await notifyHandover(
            { graph, data: { ...data, settings: next }, config, appName: props.appName, appLink: props.appLink, myName, myEmail: myMail, store: new ManagerRequestStore(graph, data.settingsLoc) },
            props.role,
            managerFeature(props.settingsKey),
            added,
            removed
          ).catch(() => undefined);
        if (notify && added.length) {
          const r = await notifyNewManagers(graph, data.me, added, { role: props.role, appName: props.appName, appLink: featureLink(props.appLink, managerFeature(props.settingsKey)), byName: myName });
          if (props.onNotified) props.onNotified(r);
        }
        props.onDismiss();
      }}
      onDismiss={props.onDismiss}
    />
  );
}
