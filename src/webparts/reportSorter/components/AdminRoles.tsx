import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppData, IAppSettings, IPerson, adoptRoles, discardFileRoles, onRoleNote, resaveRoles, roleActions, roleStatus } from '../services/config';
import { IRoles, getAt, rolePaths } from '../services/adminRecord';
import { roleName } from '../services/roles';
import { Graph, friendlyError } from '../services/graph';
import { shortName } from '../services/classify';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';

/** 관리 › 담당자·권한 맨 위: 권한 명단 상태와 할 일(AdminView에서 나눔) */
export interface IRolesPanelProps {
  data: IAppData;
  graph: Graph;
  onSettings: (s: IAppSettings) => void;
}

function SaveMsg(p: { msg?: { ok: boolean; text: string } }): React.ReactElement {
  if (!p.msg) return <></>;
  return (
    <MessageBar messageBarType={p.msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
      {p.msg.text}
    </MessageBar>
  );
}

// ---------------------------------------------------------------- 담당자·권한

const peopleText = (l: IPerson[]): string => l.map((p) => p.name).join(', ') || '없음';

/** 명단 칸별 사람(옮기기 확인 화면) */
function RoleListView(p: { roles: IRoles; settings: IAppSettings }): React.ReactElement {
  const paths = rolePaths(p.roles);
  if (!paths.length) return <div className={styles.muted}>적힌 명단이 없습니다(기본 관리자만 남습니다).</div>;
  return (
    <ul style={{ margin: '4px 0', paddingLeft: 20 }}>
      {paths.map((path) => (
        <li key={path.join('.')}>
          <b>{roleName(path, p.settings)}</b>: {peopleText((getAt(p.roles, path) as IPerson[]) || [])}
        </li>
      ))}
    </ul>
  );
}

/**
 * 관리자·담당자 명단 보호(권한 명단) 상태와 할 일(N-1·R1F-1·R1F-12·R1F-13).
 *  - 아직 옮기기 전·파일 없어짐·믿을 수 없음: 기본 관리자가 설정 파일 명단을 보고 '명단 옮기기 확인'
 *  - 관리자가 아닌 분이 고친 흔적: '명단 다시 저장'
 *  - 설정 파일 명단이 권한 명단과 다름(옛 버전 화면·직접 고침): '설정 파일 명단 반영' 또는 '버리기'
 */
export function RolesPanel(props: IRolesPanelProps): React.ReactElement {
  const [, setTick] = React.useState(0);
  React.useEffect(() => onRoleNote(() => setTick((n) => n + 1)), []);
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [ask, askEl] = useConfirm();
  const st = roleStatus();
  const act = roleActions(props.data.me);
  if (st.kind === 'unread') return <></>;
  const by = shortName(props.data.me.displayName);
  const origin = st.origin.map((p) => p.name).join(', ') || '기본 관리자';
  const run = async (f: () => Promise<IAppSettings | void>, done: string): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const saved = await f();
      if (saved) props.onSettings(saved);
      audit('admin', done);
      setMsg({ ok: true, text: `${done}. 선생님들이 앱을 새로 열면 적용됩니다.` });
    } catch (e) {
      setMsg({ ok: false, text: `하지 못했습니다. ${friendlyError(e)}` });
    }
    setBusy(false);
    setTick((n) => n + 1);
  };
  const adopt = async (roles: IRoles, what: string): Promise<void> => {
    const ok = await ask(`${what}\n옮긴 뒤에는 이 명단에 든 관리자·담당자만 권한이 있고, 설정 파일에 적힌 명단은 믿지 않습니다. 잘못 들어간 분이 있으면 옮긴 뒤 아래 표에서 바로 고칠 수 있습니다.`, '명단 옮기기 확인', {
      cancelText: '옮기지 않기'
    });
    if (!ok) return;
    await run(() => adoptRoles(props.graph, props.data, roles, by), '관리자·담당자 명단을 권한 명단으로 옮겼습니다');
  };
  const body: React.ReactNode[] = [];
  if (st.kind === 'absent' || st.kind === 'untrusted') {
    const why =
      st.kind === 'untrusted'
        ? '권한 명단 파일을 관리자가 아닌 분만 고쳐 믿을 수 없습니다.'
        : st.since
          ? '권한 명단 파일이 없어졌습니다(지워졌거나 이름·위치가 바뀜).'
          : '관리자·담당자 명단 보호를 아직 시작하지 않았습니다.';
    body.push(
      <MessageBar key="state" messageBarType={MessageBarType.warning} isMultiline>
        {why} 지금은 {st.fromCache ? '이 기기에서 마지막으로 확인한 명단과 ' : ''}기본 관리자({origin})만 믿고, 다른 관리자·담당자 권한은 멈춰 있습니다.
        {act.adopt ? ' 아래 명단이 맞는지 확인한 뒤 옮겨 주세요.' : ` 기본 관리자(${origin})가 이 화면에서 명단을 확인하고 옮겨야 돌아옵니다.`}
      </MessageBar>
    );
    if (act.adopt) {
      body.push(
        <div key="file" style={{ margin: '8px 0' }}>
          <b>설정 파일에 적힌 명단</b>(모든 선생님이 고칠 수 있는 파일이라, 모르는 이름이 있으면 옮기기 전에 확인해 주세요)
          <RoleListView roles={st.fileRoles} settings={props.data.settings} />
          <PrimaryButton text="명단 옮기기 확인" disabled={busy} onClick={() => adopt(st.fileRoles, '설정 파일에 적힌 관리자·담당자 명단을 권한 명단으로 옮길까요?')} />
        </div>
      );
      if (st.fromCache)
        body.push(
          <div key="cache" style={{ margin: '8px 0' }}>
            <b>이 기기에서 마지막으로 확인한 명단</b>
            <RoleListView roles={st.roles} settings={props.data.settings} />
            <DefaultButton text="이 명단으로 다시 만들기" disabled={busy} onClick={() => adopt(st.roles, '이 기기에서 마지막으로 확인한 명단으로 권한 명단을 다시 만들까요?')} />
          </div>
        );
    }
  } else if (st.kind === 'error') {
    body.push(
      <MessageBar key="state" messageBarType={MessageBarType.warning} isMultiline>
        권한 명단을 읽지 못해 {st.fromCache ? '이 기기에서 마지막으로 확인한 명단' : `기본 관리자(${origin})만`}으로 열었습니다. 그동안 관리자·담당자 명단은 바꿀 수 없습니다. 잠시 뒤 앱을 다시 열어 주세요. ({st.why})
      </MessageBar>
    );
  } else {
    if (st.tampered && act.resave)
      body.push(
        <MessageBar
          key="tampered"
          messageBarType={MessageBarType.warning}
          isMultiline
          actions={<DefaultButton text="명단 다시 저장" disabled={busy} onClick={() => run(() => resaveRoles(props.graph, props.data), '권한 명단을 다시 저장했습니다')} />}
        >
          권한 명단 파일에 관리자가 아닌 분이 고친 흔적이 있어 그 부분은 무시했습니다. 아래 표가 지금 믿는 명단입니다. 맞으면 &apos;명단 다시 저장&apos;을 눌러 주세요.
        </MessageBar>
      );
    if (st.fileDiff.length && (act.adopt || act.discard))
      body.push(
        <div key="diff" style={{ margin: '8px 0' }}>
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            설정 파일에 적힌 명단이 권한 명단과 다릅니다(옛 버전 화면에서 바꿨거나 누가 파일을 직접 고침). 앱은 권한 명단만 씁니다.
          </MessageBar>
          <ul style={{ margin: '4px 0', paddingLeft: 20 }}>
            {st.fileDiff.map((d) => (
              <li key={d.path.join('.')}>
                <b>{roleName(d.path, props.data.settings)}</b>: 권한 명단 {peopleText(d.a)} / 설정 파일 {peopleText(d.b)}
              </li>
            ))}
          </ul>
          <DefaultButton
            text="설정 파일 명단 반영"
            disabled={busy || !act.adopt}
            onClick={async () => {
              if (!(await ask('위 칸들을 설정 파일에 적힌 명단으로 바꿀까요?', '반영하기', { cancelText: '그대로 두기' }))) return;
              await run(() => adoptRoles(props.graph, props.data, st.fileRoles, by), '설정 파일 명단을 권한 명단에 반영했습니다');
            }}
          />{' '}
          <DefaultButton text="버리기(권한 명단으로 다시 적기)" disabled={busy || !act.discard} onClick={() => run(() => discardFileRoles(props.graph, props.data), '설정 파일 명단을 권한 명단으로 다시 적었습니다')} />
        </div>
      );
  }
  if (!body.length && !msg) return <></>;
  return (
    <div style={{ marginBottom: 12 }}>
      {askEl}
      {body}
      {busy && <Spinner label="명단을 저장하는 중…" />}
      <SaveMsg msg={msg} />
    </div>
  );
}
