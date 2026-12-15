import * as React from 'react';
import { Checkbox, DefaultButton, IComboBoxOption, MessageBar, MessageBarType, PrimaryButton, SearchBox, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { AppComboBox } from './Combo';
import { DetailText } from './ViewBoundary';
import { ICenterData } from './M365Parts';
import { friendlyError } from '../services/graph';
import { CENTER_MAX_TARGETS, ICGroup, ICUser, isMailOnlyGroup, isStudent, loadGroupUserIds } from '../services/m365Center';
import { groupProblem } from '../services/studentAccounts';

/** 그룹 회원 빼기에서 막는 그룹(동적·학교 서버 동기화·관리자 역할 그룹). 메일 그룹은 실행기로 뺀다 */
export function memberRemoveBlock(g: ICGroup | undefined): string | undefined {
  if (!g) return '그룹을 찾지 못했습니다(그사이 지워졌을 수 있음).';
  if (g.isAssignableToRole) return `'${g.displayName}'은 관리자 역할을 줄 수 있는 그룹이라 앱에서 회원을 바꾸지 않습니다. Microsoft Entra 관리 센터에서 바꿔 주세요.`;
  return groupProblem(g);
}

/** 그룹 회원을 이름 순으로(학생 아닌 계정 먼저) */
export function sortMembers(list: ICUser[]): ICUser[] {
  return list.slice().sort((a, b) => Number(isStudent(a)) - Number(isStudent(b)) || (a.displayName || '').localeCompare(b.displayName || '', 'ko') || (a.userPrincipalName < b.userPrincipalName ? -1 : 1));
}

/**
 * 그룹 회원 빼기(1.95.0, 사용자 요청): 그룹을 고르면 지금 회원이 보이고, 뺄 사람을 골라
 * '계정 바꾸기' 탭의 '그룹 › 뺄 그룹'으로 넘긴다(미리 보기·한 명 먼저·메일 그룹 실행기·기록·되돌리기를 그대로 씀).
 */
export function GroupMembersTab(p: { data: ICenterData; disabled?: boolean; onPick: (g: ICGroup, users: ICUser[]) => void }): React.ReactElement {
  const { data } = p;
  const [gid, setGid] = React.useState<string | undefined>();
  const [members, setMembers] = React.useState<ICUser[] | undefined>();
  const [others, setOthers] = React.useState(0);
  const [pick, setPick] = React.useState<{ [id: string]: boolean }>({});
  const [q, setQ] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  const g = gid ? data.groupMap[gid] : undefined;
  const block = gid ? memberRemoveBlock(g) : undefined;

  const groupOptions: IComboBoxOption[] = React.useMemo(
    () =>
      data.groups
        .slice()
        .sort((a, b) => (a.displayName || '').localeCompare(b.displayName || '', 'ko'))
        .map((x) => ({ key: x.id, text: `${x.displayName}${x.mail ? ` (${x.mail})` : ''}` })),
    [data.groups]
  );

  const load = async (id: string): Promise<void> => {
    setBusy(true);
    setErr(undefined);
    setMembers(undefined);
    setPick({});
    setQ('');
    try {
      const ids = await loadGroupUserIds(data.call, id);
      const byId: { [k: string]: ICUser } = {};
      data.users.forEach((u) => (byId[u.id] = u));
      const list = ids.map((x) => byId[x]).filter((u) => !!u);
      setOthers(ids.length - list.length);
      setMembers(sortMembers(list));
    } catch (e) {
      setErr(`그룹 회원을 읽지 못했습니다. ${friendlyError(e)}`);
    } finally {
      setBusy(false);
    }
  };

  const ql = q.trim().toLowerCase();
  const shown = (members || []).filter(
    (u) => !ql || (u.displayName || '').toLowerCase().indexOf(ql) >= 0 || (u.userPrincipalName || '').toLowerCase().indexOf(ql) >= 0 || (u.department || '').toLowerCase().indexOf(ql) >= 0
  );
  const picked = (members || []).filter((u) => pick[u.id]);
  const over = picked.length > CENTER_MAX_TARGETS;
  // '모두 고르기'는 내 계정을 빼고(나를 빼면 이 그룹으로 받던 권한을 잃을 수 있어 직접 고르게)
  const setAll = (v: boolean): void => {
    const next = { ...pick };
    shown.forEach((u) => (next[u.id] = v && u.id !== data.me.id));
    setPick(next);
  };
  const LIMIT = 300;
  const rows = shown.slice(0, LIMIT);

  return (
    <div>
      <div className={styles.muted} style={{ wordBreak: 'keep-all', marginBottom: 6 }}>
        그룹을 고르면 지금 회원이 보입니다. 뺄 사람을 고른 뒤 &apos;빼기 미리 보기&apos;를 누르면 &apos;계정 바꾸기&apos;에서 미리 보고 뺍니다(한 명 먼저 해 보기·기록·되돌리기 그대로). 메일 그룹은 메일 그룹 자동 실행기가 맡는 그룹(반 그룹·허용 그룹)이면 앱에서 바로, 아니면 안내된 명령으로 뺍니다.
      </div>
      <div className={styles.mcPickRow}>
        <div style={{ flex: '1 1 320px', minWidth: 240 }}>
          <AppComboBox
            label="그룹"
            allowFreeform
            autoComplete="on"
            openOnType
            placeholder="그룹 이름·메일로 찾기"
            options={groupOptions}
            selectedKey={gid || null}
            disabled={p.disabled || busy}
            onChange={(_, o) => {
              const id = o ? String(o.key) : undefined;
              setGid(id);
              setMembers(undefined);
              setPick({});
              setErr(undefined);
              if (id && !memberRemoveBlock(data.groupMap[id])) load(id).catch(() => undefined);
            }}
          />
        </div>
      </div>
      {block && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 }, text: { wordBreak: 'keep-all' } }}>
          {block}
        </MessageBar>
      )}
      {busy && <Spinner size={SpinnerSize.small} label="그룹 회원을 읽는 중…" labelPosition="right" style={{ justifyContent: 'flex-start', marginTop: 8 }} />}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }} actions={gid ? <DefaultButton text="다시 시도" onClick={() => load(gid).catch(() => undefined)} /> : undefined}>
          <DetailText text={err} />
        </MessageBar>
      )}
      {g && !block && members && (
        <div style={{ marginTop: 8 }}>
          <div style={{ wordBreak: 'keep-all' }}>
            <b>{g.displayName}</b> 회원 {members.length}명{isMailOnlyGroup(g) ? ' · 메일 그룹' : ''}
            {others > 0 && <span className={styles.muted}> · 앱 계정 목록에 없는 회원 {others}명은 여기서 빼지 않습니다</span>}
          </div>
          {members.length === 0 ? (
            <p className={styles.muted}>회원이 없습니다.</p>
          ) : (
            <>
              <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center', marginTop: 6 }}>
                <div style={{ flex: '1 1 240px', minWidth: 200 }}>
                  <SearchBox placeholder="회원 찾기(이름·메일·부서)" value={q} onChange={(_, v) => setQ(v || '')} aria-label="회원 찾기" />
                </div>
                <DefaultButton text={ql ? `찾은 ${shown.length}명 모두 고르기` : '모두 고르기'} onClick={() => setAll(true)} disabled={!shown.length} />
                <DefaultButton text="고른 것 풀기" onClick={() => setPick({})} disabled={!picked.length} />
              </div>
              <div className={styles.tableWrap} style={{ marginTop: 6, maxHeight: 420, overflowY: 'auto' }}>
                <table className={styles.table}>
                  <thead style={{ position: 'sticky', top: 0, zIndex: 1 }}>
                    <tr>
                      <th style={{ width: 44 }}>
                        <span className={styles.srOnly}>고르기</span>
                      </th>
                      <th>이름</th>
                      <th>MS 계정</th>
                      <th>부서</th>
                    </tr>
                  </thead>
                  <tbody>
                    {rows.map((u) => (
                      <tr key={u.id}>
                        <td>
                          <Checkbox ariaLabel={`${u.displayName} 고르기`} checked={!!pick[u.id]} onChange={(_, v) => setPick({ ...pick, [u.id]: !!v })} />
                        </td>
                        <td style={{ wordBreak: 'keep-all' }}>
                          {u.displayName}
                          {u.id === data.me.id && <span className={styles.mcTag}>나</span>}
                        </td>
                        <td className={styles.mcMail} style={{ overflowWrap: 'anywhere' }}>
                          {u.userPrincipalName}
                        </td>
                        <td style={{ wordBreak: 'keep-all' }}>{u.department || ''}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              {shown.length > LIMIT && (
                <div className={styles.muted} style={{ marginTop: 4 }}>
                  {LIMIT}명까지 보입니다. 나머지는 위 찾기 칸으로 찾아 주세요(&apos;찾은 N명 모두 고르기&apos;는 보이지 않는 회원도 고릅니다).
                </div>
              )}
              {over && (
                <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 } }}>
                  한 번에 {CENTER_MAX_TARGETS}명까지 뺄 수 있습니다. 나눠서 해 주세요.
                </MessageBar>
              )}
              <div style={{ marginTop: 10 }}>
                <PrimaryButton text={`고른 ${picked.length}명 빼기 미리 보기`} disabled={!picked.length || over || p.disabled || !data.canWrite} onClick={() => p.onPick(g, picked)} />
              </div>
            </>
          )}
        </div>
      )}
    </div>
  );
}
