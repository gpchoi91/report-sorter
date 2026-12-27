import * as React from 'react';
import { MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { audit } from '../services/audit';
import { isTestEnv } from '../services/env';
import { useConfirm } from './Confirm';
import { Segment } from './LookupView';
import { exportClasses } from '../services/studentExport';
import { IAuRefused, auStudentRe, filterAuStudents, loadTenantAdminIds, readAuWant } from '../services/auWant';
import { readJson } from '../services/store';
import { ITaskConfig, TASK_FILE } from '../services/graphRunner';
import { IAuApplyResult, IAuPlan, IClassWant, ROLES, RoleKey, applyAu, loadAus, planAu, planIsEmpty, resolveIds, roleOf } from '../services/classPassword';

/** 지금 명단(학생 계정·담임 메일)으로 반별 할 일 목록 */
export function wantFromData(data: Pick<IAppData, 'students' | 'homerooms'>): { want: IClassWant[]; noTeacherMail: string[] } {
  const noTeacherMail: string[] = [];
  const want = exportClasses(data.students, data.homerooms).map(({ grade, cls }) => {
    const hrs = data.homerooms.filter((h) => h.grade === grade && h.cls === cls);
    hrs.filter((h) => !h.teacherEmail && h.teacherName).forEach((h) => noTeacherMail.push(`${grade}-${cls} ${h.teacherName}`));
    return {
      grade,
      cls,
      students: data.students.filter((s) => s.grade === grade && s.cls === cls && !!s.email).map((s) => s.email!),
      teachers: hrs.map((h) => h.teacherEmail || '').filter((e) => e.indexOf('@') > 0),
      blankEmail: data.students.filter((s) => s.grade === grade && s.cls === cls && !s.email).length
    };
  });
  return { want, noTeacherMail };
}

/**
 * 관리 › 새 학년도·학생 자료 › 학기 중 › 🔑 담임 비밀번호 권한(1.75.0).
 * 반마다 관리 단위를 만들고(이름 '학생 N학년 M반') 그 반 학생을 넣은 뒤 그 반 담임에게 그 범위 안 역할을 준다.
 * 새 학년도에 명단을 바꾼 뒤 다시 누르면 학생·담임이 새 반에 맞춰진다.
 */
export function AdminPasswordAu(props: { data: IAppData; graph: Graph }): React.ReactElement {
  const { data, graph } = props;
  const [role, setRole] = React.useState<RoleKey>('password');
  // 실행기 자동 맞추기에서 고른 역할과 같게 시작(다르면 밤마다 서로 되돌림). 그사이 직접 고르면 덮지 않음
  const touched = React.useRef(false);
  const [fromRunner, setFromRunner] = React.useState(false);
  React.useEffect(() => {
    let live = true;
    readAuWant(graph, data.settingsLoc)
      .then((w) => {
        const r = w && ROLES.find((x) => x.id === w.roleId);
        if (live && r && !touched.current) {
          setRole(r.key);
          setFromRunner(true);
        }
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, data.settingsLoc]);
  const [plan, setPlan] = React.useState<IAuPlan | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [res, setRes] = React.useState<IAuApplyResult | undefined>();
  /** 학생 계정 모양이 아니거나 관리자 역할이 있어 관리 단위에 넣지 않은 계정 */
  const [refused, setRefused] = React.useState<IAuRefused[]>([]);
  const [refusedAll, setRefusedAll] = React.useState(false);
  const [ask, askEl] = useConfirm();
  const inFlight = React.useRef(false);
  /** 권한을 맞추는 동안(끝난 뒤 다시 확인하기까지) */
  const [applying, setApplying] = React.useState(false);
  useLeaveGuard(applying);
  const lock = (v: boolean): void => {
    setApplying(v);
    inFlight.current = v;
  };
  const { want, noTeacherMail } = React.useMemo(() => wantFromData({ students: data.students, homerooms: data.homerooms }), [data.students, data.homerooms]);
  // 명단이 바뀌면 예전 확인 결과로 바꾸지 않게 비움
  React.useEffect(() => {
    setPlan(undefined);
    setRes(undefined);
    setRefused([]);
  }, [want]);

  const check = async (): Promise<IAuPlan | undefined> => {
    setErr(undefined);
    setBusy('관리 단위를 읽는 중...');
    try {
      const now = await loadAus(graph);
      // 실행기와 같은 학생 계정 판정(앱 모양 + 실행기 설정이 더한 모양, R15C-7)
      const tc = await readJson<ITaskConfig>(graph, data.settingsLoc, TASK_FILE).catch(() => undefined);
      const studentRe = auStudentRe(tc && tc.studentPattern);
      let admins: { [userId: string]: boolean };
      try {
        admins = await loadTenantAdminIds(graph);
      } catch (e) {
        // 403(권한 동의 필요)은 아래 공통 안내로. 그 밖의 실패는 왜 멈췄는지 따로 알린다
        if ((e as { status?: number }).status === 403) throw e;
        throw new Error(`관리자 역할 목록을 읽지 못해 확인을 멈췄습니다(관리자 계정이 담임 비밀번호 범위에 들어가지 않게 거르는 데 필요합니다). ${friendlyError(e)}`);
      }
      const emails: string[] = [];
      want.forEach((w) => w.students.concat(w.teachers).forEach((e) => emails.push(e)));
      const ids = await resolveIds(graph, emails, (d, n) => setBusy(`계정을 찾는 중... (${d}/${n})`));
      // 학생 계정 모양이 아니거나(선생님·직원 메일이 잘못 들어감) 관리자 역할이 있는 계정은 넣지 않는다(실행기와 같은 규칙)
      const f = filterAuStudents(want, ids, admins, studentRe);
      // 지금 관리 단위 회원·역할의 주소도 표시용으로
      now.forEach((a) => a.members.forEach((m) => ids[m.upn] === undefined && (ids[m.upn] = m.id)));
      const p = planAu(f.want, now, ids, roleOf(role).id);
      setRefused(f.refused);
      setRefusedAll(false);
      setPlan(p);
      return p;
    } catch (e) {
      const st = (e as { status?: number }).status;
      const t = friendlyError(e);
      setErr(
        st === 403
          ? `${t} 이 기능은 전역 관리자(또는 권한 있는 역할 관리자) 계정으로, 처음 한 번 앱 권한(관리 단위·역할 관리) 동의를 해야 쓸 수 있습니다.`
          : t
      );
      return undefined;
    } finally {
      setBusy(undefined);
    }
  };

  const applyInner = async (plan: IAuPlan): Promise<void> => {
    const t = plan.totals;
    const all = plan.classes.concat(plan.orphans);
    const list = (xs: string[]): string => (xs.length <= 50 ? xs.join(', ') : `${xs.slice(0, 50).join(', ')} 외 ${xs.length - 50}명`);
    const removed = list(all.reduce<string[]>((a, c) => a.concat(c.removeMembers.map((m) => `${c.grade}-${c.cls} ${m.upn}`)), []));
    const revoked = list(all.reduce<string[]>((a, c) => a.concat(c.removeRoles.map((r) => `${c.grade}-${c.cls} ${r.upn}`)), []));
    const ok = await ask(
      `반별 관리 단위와 담임 권한을 지금 명단에 맞춥니다.\n• 관리 단위 새로 만들기 ${t.create}개\n• 학생 넣기 ${t.add}명 · 빼기 ${t.remove}명${t.remove ? `: ${removed}` : ''}\n• 담임 권한(${roleOf(role).name}) 주기 ${t.addRoles}명 · 거두기 ${t.removeRoles}명${t.removeRoles ? `: ${revoked}` : ''}\n• 권한이 실제로 적용되기까지 몇 분 걸릴 수 있습니다.`,
      '권한 맞추기'
    );
    if (!ok) return;
    setRes(undefined);
    setBusy('맞추는 중...');
    try {
      const r = await applyAu(graph, plan, (d, n) => setBusy(`맞추는 중... (${d}/${n})`));
      setRes(r);
      audit('admin', '담임 비밀번호 권한 맞추기', r.ok, r.failed.length ? `실패 ${r.failed.length}` : undefined);
    } catch (e) {
      setErr(friendlyError(e));
    } finally {
      setBusy(undefined);
    }
    // 다시 읽어 확인(테스트 주소에서는 실제로 바뀌지 않으므로 하지 않음)
    if (!isTestEnv()) await check();
  };
  const apply = async (): Promise<void> => {
    if (!plan || planIsEmpty(plan) || inFlight.current) return;
    lock(true);
    try {
      await applyInner(plan);
    } finally {
      lock(false);
    }
  };

  const rows = plan
    ? plan.classes.concat(plan.orphans).filter((c) => c.create || c.addMembers.length || c.removeMembers.length || c.addRoles.length || c.removeRoles.length || c.missingStudents.length || c.missingTeachers.length)
    : [];

  return (
    <div>
      {askEl}
      <p className={styles.muted} style={{ marginTop: 0 }}>
        담임 선생님이 우리 반 › 계정 비밀번호에서 그 반 학생 비밀번호만 바꿀 수 있게, 반마다 Entra 관리 단위(&apos;학생 N학년 M반&apos;)를 만들고 그 반 학생을 넣은 뒤 담임에게 그 범위 안 역할을 줍니다.
        다른 반 학생이나 선생님 계정은 바꿀 수 없습니다. 새 학년도에 명단을 바꾼 날, 또는 담임·전입생이 바뀌면 바로 다시 눌러 맞춥니다(맞추기 전까지는 지난 담임이 옛 반 권한을 가짐). 앱이 만들지 않은 관리 단위와 다른 역할은 건드리지 않습니다. 명단의 학생 계정은 로그인 주소(UPN)여야 합니다.
      </p>
      <div className={styles.filterRow}>
        <span className={styles.muted}>담임에게 줄 역할:</span>
        <Segment
          items={ROLES.map((r) => ({ key: r.key, text: r.name }))}
          value={role}
          onChange={(k) => {
            touched.current = true;
            setRole(k as RoleKey);
            setPlan(undefined);
            setRes(undefined);
          }}
        />
      </div>
      <p className={styles.muted}>{roleOf(role).note}. 비밀번호 관리자로 바꾸기가 막히면(권한 없음) 기술 지원 관리자로 다시 맞춰 보세요.</p>
      {fromRunner && (
        <p className={styles.muted} style={{ wordBreak: 'keep-all' }}>
          관리 › 실행기 자동 작업에서 고른 역할로 시작했습니다. 여기서 다른 역할로 맞추면 밤마다 실행기가 그 역할로 되돌리니, 바꾸려면 실행기 쪽 역할도 함께 바꿔 주세요.
        </p>
      )}
      {noTeacherMail.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          담임 명단에 이메일이 없어 권한을 줄 수 없는 반: {noTeacherMail.join(', ')}. 담임 명단에 이메일을 넣어 주세요.
        </MessageBar>
      )}
      <div className={styles.row} style={{ marginTop: 6 }}>
        <button type="button" className={styles.folderBtn} disabled={!!busy || !want.length} onClick={() => check().catch(() => undefined)}>
          🔍 지금 상태 확인하기
        </button>
        {plan && !planIsEmpty(plan) && <PrimaryButton text={`🔑 권한 맞추기`} disabled={!!busy} onClick={() => apply().catch(() => undefined)} />}
      </div>
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 6 } }} />}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setErr(undefined)} styles={{ root: { marginTop: 6 } }}>
          {err}
        </MessageBar>
      )}
      {res && (
        <MessageBar messageBarType={res.failed.length ? MessageBarType.warning : MessageBarType.success} isMultiline styles={{ root: { marginTop: 6 } }}>
          {res.ok}건을 바꿨습니다{res.failed.length ? `. ${res.failed.length}건은 실패했습니다.` : '.'}
          {isTestEnv() && ' (테스트 주소라 실제로는 바꾸지 않았습니다)'}
          {res.failed.slice(0, 20).map((f, i) => (
            <div key={i}>
              • {f.what}: {f.error}
            </div>
          ))}
          {res.failed.length > 20 && <div>외 {res.failed.length - 20}건</div>}
        </MessageBar>
      )}
      {plan && plan.duplicates.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 6 } }}>
          같은 반 관리 단위가 둘 이상 있습니다: {plan.duplicates.join(', ')}. 앞의 것만 맞추니, Entra 관리 센터 › 관리 단위에서 나머지를 지워 주세요.
        </MessageBar>
      )}
      {plan && refused.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 6 } }}>
          학생 명단 계정 칸에 학생 계정이 아닌 주소가 있어 관리 단위에 넣지 않았습니다(그 반은 학생 빼기도 하지 않음):{' '}
          {(refusedAll ? refused : refused.slice(0, 30))
            .map((r) => `${r.grade}-${r.cls} ${r.upn}(${r.why === 'admin' ? '관리자 역할이 있는 계정' : '학생 계정 모양이 아님'})`)
            .join(', ')}
          {refused.length > 30 && !refusedAll ? ` 외 ${refused.length - 30}명` : ''}. 선생님·직원 계정이 담임 비밀번호 권한 범위에 들어가지 않게 막은 것입니다. 학생 명단의 계정 칸을 고친 뒤 다시 확인해 주세요.
          {refused.length > 30 && (
            <button type="button" className={styles.linkBtn} onClick={() => setRefusedAll(!refusedAll)}>
              {refusedAll ? '접기' : `모두 보기(${refused.length}명)`}
            </button>
          )}
        </MessageBar>
      )}
      {plan && plan.classes.some((c) => c.heldRemove > 0) && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginTop: 6 } }}>
          명단이 비었거나 MS 계정이 비어 있거나 찾지 못한 학생이 있는 반은 학생 빼기를 하지 않았습니다: {plan.classes.filter((c) => c.heldRemove > 0).map((c) => `${c.grade}-${c.cls}(${c.heldRemove}명)`).join(', ')}. 명단을 고친 뒤 다시 확인해 주세요.
        </MessageBar>
      )}
      {plan && (
        <div style={{ marginTop: 8 }}>
          <b>
            {planIsEmpty(plan) ? '✅ 모든 반이 지금 명단과 맞습니다.' : '바꿀 것'}
          </b>{' '}
          관리 단위 만들기 {plan.totals.create}개 · 학생 넣기 {plan.totals.add}명 · 빼기 {plan.totals.remove}명 · 담임 권한 주기 {plan.totals.addRoles}명 · 거두기 {plan.totals.removeRoles}명
          {plan.totals.missing > 0 && ` · MS 계정을 찾지 못함 ${plan.totals.missing}명`}
          {rows.length > 0 && (
            <div className={styles.tableWrap} style={{ marginTop: 6 }}>
              <table className={styles.table}>
                <thead>
                  <tr>
                    <th>반</th>
                    <th>관리 단위</th>
                    <th>학생</th>
                    <th>담임 권한</th>
                    <th>MS 계정을 찾지 못함</th>
                  </tr>
                </thead>
                <tbody>
                  {rows.map((c) => (
                    <tr key={`${c.grade}-${c.cls}-${c.auId || ''}`}>
                      <td>
                        {c.grade}-{c.cls}
                      </td>
                      <td>{c.create ? '새로 만듦' : plan.orphans.indexOf(c) >= 0 ? '명단에 없는 반(권한만 거둠)' : '있음'}</td>
                      <td>
                        {c.addMembers.length ? `+${c.addMembers.length}` : ''} {c.removeMembers.length ? `−${c.removeMembers.length}` : ''} {`(유지 ${c.keep})`}
                      </td>
                      <td>
                        {c.addRoles.map((r) => `+ ${r.upn}`).join(', ')}
                        {c.addRoles.length && c.removeRoles.length ? ', ' : ''}
                        {c.removeRoles.map((r) => `− ${r.upn}`).join(', ')}
                      </td>
                      <td>{c.missingStudents.concat(c.missingTeachers).join(', ')}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}
    </div>
  );
}
