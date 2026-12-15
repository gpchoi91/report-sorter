import * as React from 'react';
import { DefaultButton, Dialog, DialogFooter, DialogType, MessageBar, MessageBarType, PrimaryButton } from '@fluentui/react';
import { IAppConfig, IAppData, IAppSettings, IPerson, canWriteRoles, isAdmin, managerWho, noEmailPeople, roleEditBlock, roleStatus, saveSettingsAs } from '../services/config';
import { pendingRequestNote, pickerWarning } from '../services/roles';
import { IMyName, isMeStrict } from '../services/names';
import { useSchoolAccounts } from './useSchoolAccounts';
import { Graph } from '../services/graph';
import { shortName } from '../services/classify';
import { addedPeople, notifyNewManagers, managerFeature } from '../services/handover';
import { featureLink } from '../services/enrollment';
import { audit } from '../services/audit';
import { PersonPicker } from './PersonPicker';

/**
 * 담당자(관리자 포함) 바꾸기 창. 관리자와 그 기능의 담당자 본인이 쓸 수 있다(인수인계).
 * 관리자가 저장하면 권한 명단에 쓰고, 고르면 새로 들어온 사람에게 1:1 채팅으로 알린다.
 * 관리자가 아닌 담당자가 저장하면 인수인계 요청으로 남고 관리자가 반영할 때 바뀐다(R2F-7, 채팅 알림은 그때 하지 않음).
 * 권한 명단을 믿기 전(옮기기 전·없어짐·믿을 수 없음·읽기 실패)에는 열지 않는다(R2C-1).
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
  const block = roleEditBlock(data.me);
  const direct = canWriteRoles(data.me);
  // 이미 남긴 내 인수인계 요청(R3U-5: 다시 열었을 때 '요청 중'임을 알림)
  const pending = direct ? undefined : pendingRequestNote(roleStatus().requests, data.settings, (s, l) => props.apply(s, l), myMail);
  const [requested, setRequested] = React.useState(false);
  if (block)
    return (
      <Dialog hidden={false} onDismiss={props.onDismiss} dialogContentProps={{ type: DialogType.normal, title: `${props.role} 바꾸기` }}>
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {block}
        </MessageBar>
        <DialogFooter>
          <DefaultButton text="닫기" onClick={props.onDismiss} />
        </DialogFooter>
      </Dialog>
    );
  if (requested)
    return (
      <Dialog hidden={false} onDismiss={props.onDismiss} dialogContentProps={{ type: DialogType.normal, title: '인수인계 요청을 남겼습니다' }}>
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          관리자가 ⚙️ 관리 › 담당자·권한에서 확인해 반영하면 바뀝니다. 그때까지는 지금 명단 그대로입니다. 급하면 관리자에게 알려 주세요.
        </MessageBar>
        <DialogFooter>
          <PrimaryButton text="확인" onClick={props.onDismiss} />
        </DialogFooter>
      </Dialog>
    );
  return (
    <PersonPicker
      graph={graph}
      data={data}
      config={config}
      title={`${props.role} 바꾸기`}
      subText={
        adminRole
          ? '관리자는 ⚙️ 관리 화면을 쓰고, 오류·개선 요청을 받습니다. 여러 명이면 요청이 모두에게 갑니다.'
          : direct
            ? `선생님을 넣거나 빼서 인수인계할 수 있습니다. 담당자가 없어도 관리자는 언제나 이 기능을 쓰고 담당자를 정할 수 있습니다.`
            : '선생님을 넣거나 빼서 인수인계를 요청할 수 있습니다. 저장하면 요청으로 남고, 관리자가 확인해 반영하면 바뀝니다.'
      }
      initial={props.current.slice()}
      minCount={adminRole ? 1 : 0}
      saveText={direct ? undefined : '인수인계 요청 남기기'}
      busyText={direct ? undefined : '요청 남기는 중...'}
      forceText={direct ? undefined : '그래도 요청 남기기'}
      notice={pending}
      notifyLabel={direct ? '새로 들어온 선생님께 채팅으로 알리기' : undefined}
      flagNoEmail={adminRole}
      warn={(list) =>
        // 관리자 목록은 저장한 뒤의 실제 권한으로 판단한다(기본 관리자·이름만 항목 규칙 포함)
        pickerWarning({
          adminRole,
          admin,
          adminAfter: adminRole && isAdmin(config, { me: data.me, settings: props.apply(data.settings, list) }),
          meBefore: props.current.some(isMe),
          meAfter: list.some(isMe),
          noMail: adminRole ? noEmailPeople(list).map((p) => p.name) : []
        })
      }
      onSave={async (list, notify) => {
        const next = await saveSettingsAs(graph, data, props.apply(data.settings, list), props.settingsKey, myName);
        props.onSettings(next);
        if (!direct) {
          audit('admin', `${props.role} 인수인계 요청`, list.length);
          setRequested(true);
          return;
        }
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
