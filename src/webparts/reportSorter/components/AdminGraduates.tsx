import * as React from 'react';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { audit } from '../services/audit';
import { isTestEnv } from '../services/env';
import { readJson, writeJson } from '../services/store';
import { ICUser, loadCenterUsers } from '../services/m365Center';
import { resultFile } from '../services/graphRunner';
import {
  GRAD_DELETE_AFTER,
  GRAD_PATH,
  IGradBatch,
  IGradCandidate,
  IGradFile,
  IGradState,
  activeGradIds,
  addGradBatch,
  cancelBatch,
  cleanGradFile,
  gradCandidates,
  gradDateProblem,
  gradStateText,
  kstDay,
  removeFromBatch
} from '../services/graduates';
import { ConfirmRun } from './M365Parts';
import { SubTitle } from './AccountShared';
import { useConfirm } from './Confirm';

const canPick = (x: IGradCandidate): boolean => !x.inBatch && !x.inRoster;

function candNote(x: IGradCandidate): string {
  if (x.inBatch) return '이미 정리 명단에 있음';
  if (x.inRoster) return '지금 학생 명단에 있는 계정(재학생, 고를 수 없음)';
  if (x.nameInRoster) return '지금 명단에 같은 이름 학생이 있음(재학생인지 확인)';
  if (!x.likely) return '지난 학년도 3학년이 아님(옛 계정인지 확인)';
  return '';
}

/** 지금 학년도(3월 시작) */
const schoolYear = (now: Date): number => (now.getMonth() < 2 ? now.getFullYear() - 1 : now.getFullYear());

/**
 * ③ 졸업생 계정 정리: 후보 찾기 → 관리자가 명단을 하나씩 확인해 승인 → 실행기가 막는 날 막고, 지우는 날 지움.
 * 승인·명단 빼기·취소는 관리자만(실행기는 마지막으로 고친 분이 관리자인 명단만 믿음).
 */
const SAVING = '저장하는 중…';

export function AdminGraduates(p: { graph: Graph; data: IAppData; iAmAdmin: boolean; featureOn: boolean; onChanged?: () => void }): React.ReactElement {
  const { graph, data } = p;
  const [file, setFile] = React.useState<IGradFile>({ v: 1, batches: [] });
  const [states, setStates] = React.useState<{ [id: string]: IGradState }>({});
  const [cands, setCands] = React.useState<{ prefix: string; list: IGradCandidate[] } | undefined>();
  const [pick, setPick] = React.useState<{ [id: string]: boolean }>({});
  const today = kstDay(Date.now());
  const [blockOn, setBlockOn] = React.useState(kstDay(Date.now(), 7));
  const [deleteOn, setDeleteOn] = React.useState(kstDay(Date.now(), 7 + GRAD_DELETE_AFTER));
  const [ask, askEl] = useConfirm();
  const [busy, setBusy] = React.useState<string | undefined>();
  useLeaveGuard(busy === SAVING);
  const [note, setNote] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [confirm, setConfirm] = React.useState(false);
  const [checked, setChecked] = React.useState(false);

  const load = React.useCallback(async (): Promise<IGradFile> => {
    const [f, r] = await Promise.all([
      readJson<unknown>(graph, data.settingsLoc, GRAD_PATH).then(cleanGradFile),
      readJson<{ items?: { [id: string]: IGradState } }>(graph, data.settingsLoc, resultFile('graduates')).catch(() => undefined)
    ]);
    setFile(f);
    setStates((r && r.items) || {});
    return f;
  }, [graph, data.settingsLoc]);
  React.useEffect(() => {
    load().catch((e) => setNote({ ok: false, text: `졸업생 정리 명단을 읽지 못했습니다. ${friendlyError(e)}` }));
  }, [load]);

  const find = async (): Promise<void> => {
    setNote(undefined);
    if (data.rosterError || !data.students.length) {
      setNote({ ok: false, text: '학생 명단을 읽지 못해 재학생과 졸업생을 가를 수 없습니다. 학생 통합 자료를 먼저 확인해 주세요.' });
      return;
    }
    setBusy('학생 계정을 읽는 중…');
    try {
      const [users, f] = await Promise.all([loadCenterUsers((m, path, b, h, s) => graph.call(m, path, b, h, s)), load()]);
      const r = await readJson<{ items?: { [id: string]: IGradState } }>(graph, data.settingsLoc, resultFile('graduates')).catch(() => undefined);
      const st = (r && r.items) || {};
      const c = gradCandidates(
        users as ICUser[],
        schoolYear(new Date()),
        data.students.map((s) => s.name),
        f,
        data.students.map((s) => s.email || ''),
        st
      );
      setCands(c);
      const next: { [id: string]: boolean } = {};
      c.list.forEach((x) => (next[x.user.id] = canPick(x) && x.likely && !x.nameInRoster));
      setPick(next);
      setChecked(false);
      if (!c.list.length) setNote({ ok: true, text: `지금 학생 계정 앞자리(${c.prefix}_)보다 오래된 학생 계정이 없습니다. 학생 계정 학년 전환을 마친 뒤 다시 찾아 주세요.` });
    } catch (e) {
      setNote({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(undefined);
    }
  };

  /** 최신 파일을 다시 읽어 바꾸고 저장(다른 분이 그사이 바꾼 것 덮지 않게) */
  const change = async (fn: (f: IGradFile) => IGradFile, what: string): Promise<boolean> => {
    setBusy(SAVING);
    setNote(undefined);
    try {
      const cur = cleanGradFile(await readJson<unknown>(graph, data.settingsLoc, GRAD_PATH));
      const next = fn(cur);
      await writeJson(graph, data.settingsLoc, GRAD_PATH, next);
      setFile(next);
      audit('admin', `졸업생 계정 정리: ${what}`);
      if (p.onChanged) p.onChanged();
      return true;
    } catch (e) {
      const m = String((e as Error).message || '');
      setNote({ ok: false, text: `저장하지 못했습니다. ${m && !(e as { status?: number }).status && /[가-힣]/.test(m) ? m : friendlyError(e)}` });
      return false;
    } finally {
      setBusy(undefined);
    }
  };

  const chosen = cands ? cands.list.filter((x) => pick[x.user.id] && canPick(x)) : [];
  const dateErr = gradDateProblem(blockOn, deleteOn, today);
  const approve = async (): Promise<void> => {
    setConfirm(false);
    const ok = await change(
      (f) =>
        addGradBatch(f, {
          id: `${Date.now().toString(36)}`,
          approvedBy: data.me.displayName,
          approvedByMail: String(data.me.mail || data.me.userPrincipalName || '').toLowerCase(),
          approvedAt: new Date().toISOString(),
          blockOn,
          deleteOn,
          users: chosen.map((x) => ({ id: x.user.id, upn: String(x.user.userPrincipalName).toLowerCase(), name: x.user.displayName }))
        }, states),
      `${chosen.length}명 승인`
    );
    if (ok) {
      setCands(undefined);
      setNote({ ok: true, text: `${chosen.length}명을 정리 명단에 넣었습니다. ${blockOn}부터 실행기가 로그인을 막고 라이선스를 회수한 뒤, ${deleteOn}에 지웁니다.` });
    }
  };

  const active = activeGradIds(file, states);
  const live = file.batches.filter((b) => !b.cancelled);
  const disabled = !!busy || !p.iAmAdmin || isTestEnv();

  return (
    <div style={{ marginTop: 8 }}>
      {!p.iAmAdmin && <div className={styles.muted}>정리 명단 승인·빼기는 관리자만 할 수 있습니다(실행기가 관리자가 고친 명단만 믿음).</div>}
      {!p.featureOn && live.length > 0 && <div className={styles.badText}>기능이 꺼져 있어 실행기가 아래 명단을 처리하지 않습니다.</div>}
      {live.map((b) => (
        <Batch
          key={b.id}
          b={b}
          states={states}
          today={today}
          disabled={disabled}
          onRemove={async (id, name) => {
            if (await ask(`${name} 학생을 정리 명단에서 뺄까요?\n• 이미 막은 계정은 빼도 로그인이 다시 풀리지 않고 거둔 라이선스도 돌아오지 않습니다. 필요하면 간편 관리센터에서 풀고 라이선스를 다시 주세요.`, '명단에서 빼기'))
              await change((f) => removeFromBatch(f, b.id, id), '명단에서 빼기');
          }}
          onCancel={async () => {
            if (await ask(`${b.approvedBy} 선생님이 승인한 묶음(${b.users.length - b.removed.length}명)을 모두 취소할까요?\n• 아직 지우지 않은 계정은 지우지 않습니다.\n• 이미 막은 계정은 다시 풀리지 않고 거둔 라이선스도 돌아오지 않습니다.`, '묶음 취소', { cancelText: '닫기' }))
              await change((f) => cancelBatch(f, b.id, data.me.displayName, new Date().toISOString()), '묶음 취소');
          }}
        />
      ))}
      <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center', marginTop: 8 }}>
        <DefaultButton text={cands ? '졸업생 후보 다시 찾기' : '졸업생 후보 찾기'} disabled={disabled} onClick={find} />
        {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" />}
      </div>
      {cands && cands.list.length > 0 && (
        <div className={styles.mcRun} style={{ marginTop: 8 }}>
          <SubTitle>졸업생 후보 {cands.list.length}명 (지금 학생 계정 앞자리 {cands.prefix}_보다 오래된 계정)</SubTitle>
          <p className={styles.muted} style={{ marginTop: 0 }}>
            한 명씩 확인해 주세요. 처음에는 지난 학년도 3학년 계정만 골라 두었습니다. 지금 학생 명단에 같은 이름이 있는 계정(재학생일 수 있음)은 골라 두지 않았고,
            지금 명단에 있는 계정과 이미 정리 명단에 있는 계정은 고를 수 없습니다.
          </p>
          <div style={{ overflowX: 'auto' }}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>
                    <Checkbox
                      ariaLabel="모두 고르기"
                      disabled={!cands.list.some(canPick)}
                      checked={cands.list.some(canPick) && cands.list.filter(canPick).every((x) => pick[x.user.id])}
                      onChange={(_, c) => {
                        const n: { [id: string]: boolean } = {};
                        cands.list.forEach((x) => (n[x.user.id] = !!c && canPick(x)));
                        setPick(n);
                      }}
                    />
                  </th>
                  <th>이름</th>
                  <th>MS 계정</th>
                  <th>로그인</th>
                  <th>확인할 점</th>
                </tr>
              </thead>
              <tbody>
                {cands.list.map((x) => (
                  <tr key={x.user.id}>
                    <td>
                      <Checkbox ariaLabel={x.user.displayName} checked={!!pick[x.user.id] && canPick(x)} disabled={!canPick(x)} onChange={(_, c) => setPick({ ...pick, [x.user.id]: !!c })} />
                    </td>
                    <td style={{ wordBreak: 'keep-all', whiteSpace: 'nowrap' }}>{x.user.displayName}</td>
                    <td style={{ wordBreak: 'break-all', minWidth: 150 }}>{x.user.userPrincipalName}</td>
                    <td>{x.user.accountEnabled === false ? '막힘' : '가능'}</td>
                    <td className={x.inRoster || x.nameInRoster ? styles.badText : styles.muted} style={{ wordBreak: 'keep-all', minWidth: 160 }}>
                      {candNote(x)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div style={{ display: 'flex', gap: 12, flexWrap: 'wrap', alignItems: 'flex-end', marginTop: 8 }}>
            <TextField label="로그인 막는 날" type="date" value={blockOn} onChange={(_, v) => setBlockOn(v || '')} disabled={disabled} styles={{ root: { width: 170 } }} />
            <TextField label="계정 지우는 날" type="date" value={deleteOn} onChange={(_, v) => setDeleteOn(v || '')} disabled={disabled} styles={{ root: { width: 170 } }} />
          </div>
          <div className={styles.muted} style={{ wordBreak: 'keep-all' }}>
            막는 날부터 로그인이 막히고 라이선스를 거둡니다. 지우는 날(실제로 막은 날에서 7일 이상 지난 뒤)에 계정이 지워지고, 지운 뒤 30일 안에는 되살릴 수 있습니다. 승인해도 지우는 날 전까지는 이 화면에서 뺄 수 있습니다.
          </div>
          {dateErr && (
            <div className={styles.badText} role="alert">
              {dateErr}
            </div>
          )}
          <Checkbox
            styles={{ root: { marginTop: 8 } }}
            label={`위 ${chosen.length}명이 졸업생이 맞는지 명단을 확인했습니다.`}
            checked={checked}
            onChange={(_, c) => setChecked(!!c)}
            disabled={disabled || !chosen.length}
          />
          <PrimaryButton style={{ marginTop: 8 }} text={`${chosen.length}명 정리 승인하기`} disabled={disabled || !chosen.length || !!dateErr || !checked} onClick={() => setConfirm(true)} />
          {!checked && chosen.length > 0 && <div className={styles.muted}>위 확인란을 체크하면 누를 수 있습니다.</div>}
          {!p.featureOn && <div className={styles.badText}>이 기능이 꺼져 있어 승인해도 실행기가 처리하지 않습니다(위에서 켜고 저장해야 함).</div>}
        </div>
      )}
      {confirm && (
        <ConfirmRun
          title="졸업생 계정 정리 승인"
          danger
          typeCount={chosen.length}
          lines={[
            `${chosen.length}명: ${blockOn}부터 로그인 막기·직접 받은 라이선스 회수`,
            `${deleteOn}에 계정 삭제(지운 뒤 30일 안에는 Microsoft 365 관리 센터 › 삭제된 사용자에서 되살릴 수 있음)`,
            '지우는 날 전까지는 이 화면에서 한 명씩 빼거나 묶음을 취소할 수 있습니다. 이미 막은 계정은 빼도 다시 풀리지 않으니 필요하면 간편 관리센터에서 풀어 주세요.',
            '승인 뒤 계정 주소가 바뀐 계정, 관리자 역할이 있는 계정은 실행기가 건드리지 않습니다.'
          ]}
          okText="승인"
          onOk={approve}
          onDismiss={() => setConfirm(false)}
        />
      )}
      {askEl}
      {note && (
        <MessageBar messageBarType={note.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
          {note.text}
        </MessageBar>
      )}
      {Object.keys(active).length > 0 && <div className={styles.muted} style={{ marginTop: 4 }}>정리 명단에 있는 계정 모두 {Object.keys(active).length}명</div>}
    </div>
  );
}

function Batch(p: {
  b: IGradBatch;
  states: { [id: string]: IGradState };
  today: string;
  disabled: boolean;
  onRemove: (id: string, name: string) => void;
  onCancel: () => void;
}): React.ReactElement {
  const { b } = p;
  const users = b.users.filter((u) => b.removed.indexOf(u.id) < 0);
  const deleted = users.filter((u) => p.states[u.id] && (p.states[u.id].deletedAt || p.states[u.id].goneAt)).length;
  const done = deleted === users.length && users.length > 0;
  const blocked = users.filter((u) => p.states[u.id] && p.states[u.id].blockedAt && !p.states[u.id].deletedAt).length;
  const stopped = users.filter((u) => p.states[u.id] && p.states[u.id].error).length;
  const status = done
    ? '모두 지움'
    : [blocked ? `막음 ${blocked}명` : '', deleted ? `지움 ${deleted}명` : '', stopped ? `멈춤 ${stopped}명` : ''].filter(Boolean).join(' · ') || (p.today < b.blockOn ? '막기 전' : '처리 중');
  return (
    <details className={styles.mcRun} style={{ marginTop: 8 }}>
      <summary style={{ wordBreak: 'keep-all' }}>
        <span className={stopped ? styles.badText : undefined}>{status}</span> · {b.approvedBy} 선생님 승인({b.approvedAt.slice(0, 10)}) · {users.length}명 · {b.blockOn} 막기 → {b.deleteOn} 지우기
      </summary>
      <div style={{ overflowX: 'auto' }}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>이름</th>
              <th>MS 계정</th>
              <th>상태</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {users.map((u) => {
              const s = p.states[u.id];
              // 지운 계정을 되살렸다면 명단에서 빼야 실행기가 다시 지우지 않음
              const deletedOnly = !!(s && s.deletedAt);
              return (
                <tr key={u.id}>
                  <td style={{ wordBreak: 'keep-all', whiteSpace: 'nowrap' }}>{u.name}</td>
                  <td style={{ wordBreak: 'break-all', minWidth: 150 }}>{u.upn}</td>
                  <td style={{ wordBreak: 'keep-all' }}>{gradStateText(b, s, p.today)}</td>
                  <td>
                    <DefaultButton
                      text={deletedOnly ? '되살렸으면 명단에서 빼기' : '명단에서 빼기'}
                      ariaLabel={`${u.name} ${deletedOnly ? '되살렸으면 ' : ''}정리 명단에서 빼기`}
                      disabled={p.disabled}
                      onClick={() => p.onRemove(u.id, u.name)}
                    />
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      {!done && <DefaultButton style={{ marginTop: 6 }} text="이 묶음 모두 취소" disabled={p.disabled} onClick={p.onCancel} />}
    </details>
  );
}
