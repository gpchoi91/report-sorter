import * as React from 'react';
import { Checkbox, MessageBar, MessageBarType, PrimaryButton, SearchBox, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { Graph, friendlyError } from '../services/graph';
import { IAppData } from '../services/config';
import { IStudent } from '../services/classify';
import { isTestEnv } from '../services/env';
import { audit } from '../services/audit';
import { IResetResult, checkPassword, resetErrorText, resetPasswords } from '../services/classPassword';
import { IMyGrant, PW_AUDIT_ACTION, auditDetail, classesText, clsKey, isoDay, nowSec, pwGrantOpen, sortClasses, untilText } from '../services/pwGrant';
import { loadMyGrants } from '../services/pwGrantStore';
import { exportClasses } from '../services/studentExport';
import { useConfirm } from './Confirm';
import { useLeaveGuard, useStayGate } from './useLeaveGuard';
import { ExternalFluentLink } from './ExternalLink';

/** 지금 내가 받은 권한(화면을 열 때 한 번 읽음). 닫힌 기능이면 파일도 읽지 않는다 */
export function useMyPwGrants(graph: Graph | undefined, data: IAppData): IMyGrant[] {
  const [list, setList] = React.useState<IMyGrant[]>([]);
  React.useEffect(() => {
    if (!graph || !pwGrantOpen()) return undefined;
    let live = true;
    loadMyGrants(graph, data.settingsLoc, data.me)
      .then((l) => live && setList(l))
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, data.settingsLoc, data.me]);
  return list;
}

const sidOf = (s: IStudent): string => `${s.grade}${String(s.cls).padStart(2, '0')}${String(s.num).padStart(2, '0')}`;
const keyOf = (s: IStudent): string => `${sidOf(s)}|${s.name}`;
const hasMail = (s: IStudent): boolean => !!s.email && s.email.indexOf('@') > 0;
/** 반이 든 권한 가운데 가장 늦게 끝나는 것 */
const grantFor = (l: IMyGrant[], cls: string, now: number): IMyGrant | undefined => l.filter((g) => now >= g.from && now < g.until && g.classes.indexOf(cls) >= 0).sort((a, b) => b.until - a.until)[0];
/** 한 묶음(이만큼 바꿀 때마다 기간이 남았는지 다시 본다) */
export const RESET_CHUNK = 30;
export const PERIOD_OVER = '권한 기간이 끝나 바꾸지 않았습니다.';

const grantErrorText = (e: unknown): string => {
  const t = resetErrorText(e);
  return /담임 비밀번호 권한 맞추기/.test(t) ? '아직 이 학생을 바꿀 권한이 M365에 없습니다. 방금 권한을 받았다면 몇 분 뒤 다시 해 보고, 계속되면 관리자 선생님께 말씀해 주세요.' : t;
};

/**
 * 수업·분반 조회 › 학생 비밀번호 변경: 관리자가 준 학년·반 학생의 MS 계정 비밀번호를, 받은 기간에만 바꾼다.
 * 비밀번호는 저장하지 않고 사용 기록에도 남기지 않는다(누가 언제 어느 학번을 바꿨는지만 남김).
 */
export function LookupPassword(props: { graph: Graph; data: IAppData; grants: IMyGrant[] }): React.ReactElement {
  const { graph, data } = props;
  const [grants, setGrants] = React.useState(props.grants);
  const [now, setNow] = React.useState(nowSec);
  React.useEffect(() => {
    const t = setInterval(() => setNow(nowSec()), 20000);
    return () => clearInterval(t);
  }, []);
  /** 관리자가 도중에 거둠 */
  const [taken, setTaken] = React.useState(false);
  const live = taken ? [] : grants.filter((g) => now < g.until);
  const all = React.useMemo(() => exportClasses(data.students, data.homerooms).map((c) => clsKey(c.grade, c.cls)), [data.students, data.homerooms]);
  const classes = sortClasses(live.reduce((a: string[], g) => a.concat(g.classes), []));
  const students = React.useMemo(
    () => data.students.filter((s) => classes.indexOf(clsKey(s.grade, s.cls)) >= 0).sort((a, b) => a.grade - b.grade || a.cls - b.cls || a.num - b.num),
    [data.students, classes.join()]
  );
  const [viewSel, setView] = React.useState<string>(classes[0] || '');
  // 받은 범위가 바뀌어 보던 반이 빠졌으면 첫 반으로
  const view = viewSel === 'all' || classes.indexOf(viewSel) >= 0 ? viewSel : classes[0] || '';
  const [query, setQuery] = React.useState('');
  const [pick, setPick] = React.useState<{ [k: string]: boolean }>({});
  const [pw, setPw] = React.useState('');
  const [show, setShow] = React.useState(false);
  const [force, setForce] = React.useState(true);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [results, setResults] = React.useState<IResetResult[] | undefined>();
  const [ask, askEl] = useConfirm();
  useLeaveGuard(!!busy);
  useStayGate('lookupPassword', busy ? 'busy' : undefined);
  const lock = React.useRef(false);

  const q = query.replace(/\s/g, '');
  const shown = q ? students.filter((s) => (sidOf(s) + s.name).indexOf(q) >= 0) : view === 'all' ? students : students.filter((s) => clsKey(s.grade, s.cls) === view);
  const can = shown.filter(hasMail);
  const chosen = students.filter((s) => hasMail(s) && pick[keyOf(s)]);
  const allOn = can.length > 0 && can.every((s) => pick[keyOf(s)]);
  const pwErr = pw ? checkPassword(pw) : undefined;
  const same = pw && !pwErr ? chosen.filter((s) => !!checkPassword(pw, s.email))[0] : undefined;
  const failed = (results || []).filter((r) => !r.ok);
  const done = (results || []).filter((r) => r.ok);

  const run = async (targets: IStudent[], retry: boolean): Promise<void> => {
    if (!targets.length || lock.current || checkPassword(pw) || targets.some((s) => !!checkPassword(pw, s.email))) return;
    lock.current = true;
    setErr(undefined);
    try {
      // 누르기 직전에 받은 권한을 다시 읽는다(관리자가 거뒀거나 기간을 바꿨을 수 있음)
      setBusy('받은 권한을 확인하는 중…');
      let fresh: IMyGrant[];
      try {
        fresh = await loadMyGrants(graph, data.settingsLoc, data.me);
      } catch (e) {
        setErr(`받은 권한을 확인하지 못해 바꾸지 않았습니다. ${friendlyError(e)}`);
        return;
      }
      setNow(nowSec());
      if (!fresh.length) {
        setTaken(true);
        return;
      }
      setGrants(fresh);
      const out = targets.filter((s) => !grantFor(fresh, clsKey(s.grade, s.cls), nowSec()));
      if (out.length) {
        setErr(`그사이 받은 범위가 바뀌어 ${out.length}명은 바꿀 수 없습니다. 학생을 다시 골라 주세요.`);
        return;
      }
      setBusy(undefined);
      const names = targets.slice(0, 50).map((s) => s.name).join(', ') + (targets.length > 50 ? ` 외 ${targets.length - 50}명` : '');
      const ok = await ask(
        `${retry ? '실패한 ' : ''}${targets.length}명의 비밀번호를 지금 적은 비밀번호로 바꿉니다.\n• ${names}\n• ${
          force ? '학생은 다음 로그인 때 새 비밀번호를 직접 정해야 합니다.' : '학생은 이 비밀번호를 그대로 씁니다. 같은 비밀번호를 아는 다른 학생도 로그인할 수 있습니다.'
        }\n• 로그인해 있던 기기에서는 다시 로그인해야 할 수 있습니다.`,
        '비밀번호 바꾸기'
      );
      if (!ok) return;
      const res: IResetResult[] = [];
      const used: { [id: string]: boolean } = {};
      for (let i = 0; i < targets.length; i += RESET_CHUNK) {
        const t0 = nowSec();
        const part = targets.slice(i, i + RESET_CHUNK);
        const go = part.filter((s) => {
          const g = grantFor(fresh, clsKey(s.grade, s.cls), t0);
          if (g) used[g.id] = true;
          return !!g;
        });
        const base = i;
        setBusy(`비밀번호를 바꾸는 중… (${base}/${targets.length})`);
        const r = await resetPasswords(graph, go.map((s) => ({ email: s.email!, name: s.name })), pw, force, (d) => setBusy(`비밀번호를 바꾸는 중… (${base + d}/${targets.length})`), 3, grantErrorText);
        const by: { [e: string]: IResetResult } = {};
        r.forEach((x) => (by[x.email] = x));
        part.forEach((s) => res.push(by[s.email!] || { email: s.email!, name: s.name, ok: false, error: PERIOD_OVER }));
      }
      const okMail = res.filter((x) => x.ok).map((x) => x.email);
      const size: { [k: string]: number } = {};
      data.students.forEach((s) => (size[clsKey(s.grade, s.cls)] = (size[clsKey(s.grade, s.cls)] || 0) + 1));
      audit(
        'lookup',
        PW_AUDIT_ACTION,
        okMail.length,
        auditDetail(
          Object.keys(used).length ? Object.keys(used) : fresh.map((g) => g.id),
          targets.filter((s) => okMail.indexOf(s.email!) >= 0).map((s) => ({ cls: clsKey(s.grade, s.cls), sid: sidOf(s) })),
          size,
          res.length - okMail.length
        )
      );
      setResults((prev) => {
        if (!retry || !prev) return res;
        const by: { [e: string]: IResetResult } = {};
        res.forEach((x) => (by[x.email] = x));
        return prev.map((x) => by[x.email] || x);
      });
      if (!retry) setPick({});
      setNow(nowSec());
    } finally {
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
      setBusy(undefined);
    }
  };

  const outcome = results && (
    <div style={{ marginTop: 10 }}>
      <MessageBar messageBarType={failed.length ? MessageBarType.warning : MessageBarType.success} isMultiline>
        {done.length}명의 비밀번호를 바꿨습니다{failed.length ? `. ${failed.length}명은 바꾸지 못했습니다(아래 표).` : '.'}
        {done.length > 0 && ' 학생에게 비밀번호를 직접 알려 주세요. 앱은 비밀번호를 저장하지 않습니다.'}
        {done.length > 0 && <div>바꾼 학생: {done.map((r) => r.name).join(', ')}</div>}
      </MessageBar>
      {failed.length > 0 && (
        <>
          <div className={styles.tableWrap} style={{ marginTop: 6 }}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>학생</th>
                  <th>이유</th>
                </tr>
              </thead>
              <tbody>
                {failed.map((f) => (
                  <tr key={f.email}>
                    <td>{f.name}</td>
                    <td>{f.error}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          {live.length > 0 && (
            <div className={styles.row} style={{ marginTop: 6 }}>
              <button
                type="button"
                className={styles.folderBtn}
                disabled={!!busy || !pw || !!pwErr}
                onClick={() => run(students.filter((s) => failed.some((f) => f.email === s.email)), true).catch((e) => setErr(friendlyError(e)))}
              >
                🔁 실패한 {failed.length}명만 다시
              </button>
            </div>
          )}
        </>
      )}
    </div>
  );

  if (!live.length) {
    const last = grants.slice().sort((a, b) => b.until - a.until)[0];
    return (
      <div>
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          <b>⏰ {taken ? '권한이 끝났습니다.' : '권한 기간이 끝났습니다.'}</b>
          <div>{taken || !last ? '관리자 선생님이 권한을 거뒀거나 기간을 바꿨습니다.' : `${untilText(last.until)}에 끝났습니다.`} 더 필요하면 관리자 선생님께 기간을 늘려 달라고 말씀해 주세요.</div>
        </MessageBar>
        {outcome}
      </div>
    );
  }

  const grades = Array.from(new Set(classes.map((k) => k.charAt(0))));
  const noMail = students.length - students.filter(hasMail).length;
  return (
    <div>
      {askEl}
      <MessageBar messageBarType={MessageBarType.success} isMultiline>
        {live.map((g) => (
          <div key={g.id}>
            <b>{classesText(g.classes, all)}</b> 학생의 비밀번호를 <b>{isoDay(g.until - 1) === isoDay(now) ? `오늘(${untilText(g.until)})` : untilText(g.until)}</b>까지 바꿀 수 있습니다.
          </div>
        ))}
      </MessageBar>
      {isTestEnv() && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          테스트 주소에서는 학생 비밀번호를 실제로 바꾸지 않고, 바뀐 것처럼만 보여 줍니다.
        </MessageBar>
      )}
      <h4 className={styles.mySetHead}>1. 학생 고르기</h4>
      {grades.map((g) => (
        <div key={g} className={styles.volGradeRow}>
          <b>{g}학년</b>
          {classes
            .filter((k) => k.charAt(0) === g)
            .map((k) => (
              <button
                key={k}
                type="button"
                className={`${styles.volClsBtn} ${view === k && !q ? styles.volOn : ''}`}
                aria-pressed={view === k && !q}
                onClick={() => {
                  setQuery('');
                  setView(k);
                }}
              >
                {k.slice(2)}반
              </button>
            ))}
        </div>
      ))}
      <div className={styles.filterRow}>
        {classes.length > 1 && (
          <button
            type="button"
            className={`${styles.volClsBtn} ${view === 'all' && !q ? styles.volOn : ''}`}
            aria-pressed={view === 'all' && !q}
            onClick={() => {
              setQuery('');
              setView('all');
            }}
          >
            받은 반 전체 {students.length}명
          </button>
        )}
        <SearchBox placeholder="이름이나 학번으로 찾기" value={query} onChange={(_, v) => setQuery(v || '')} styles={{ root: { width: 260 } }} />
      </div>
      <div className={styles.filterRow}>
        <Checkbox
          label={`${q ? '찾은 학생' : view === 'all' ? '받은 반 전체' : `${view.replace('-', '학년 ')}반`} 모두 고르기(${can.length}명)`}
          checked={allOn}
          indeterminate={!allOn && can.some((s) => pick[keyOf(s)])}
          disabled={!!busy || !can.length}
          onChange={(_, c) =>
            setPick((p) => {
              const n = { ...p };
              can.forEach((s) => (n[keyOf(s)] = !!c));
              return n;
            })
          }
        />
        <span className={styles.muted}>고른 학생 {chosen.length}명</span>
        {chosen.length > 0 && !busy && (
          <button type="button" className={styles.linkBtn} onClick={() => setPick({})}>
            모두 풀기
          </button>
        )}
      </div>
      {view === 'all' && !q ? (
        <p className={styles.muted}>학생을 따로 고르려면 위에서 반을 누르거나 이름으로 찾아 주세요.</p>
      ) : (
        <div className={styles.pwGrid}>
          {shown.map((s) => (
            <label key={keyOf(s)} className={styles.volCheck}>
              <input type="checkbox" checked={!!pick[keyOf(s)] && hasMail(s)} disabled={!hasMail(s) || !!busy} onChange={(e) => {
                const on = e.target.checked;
                setPick((p) => ({ ...p, [keyOf(s)]: on }));
              }} />
              {sidOf(s)} {s.name}
              {!hasMail(s) && <span className={styles.muted}>(계정 없음)</span>}
            </label>
          ))}
          {!shown.length && <span className={styles.muted}>{q ? '받은 반에서 찾는 학생이 없습니다.' : '학생이 없습니다.'}</span>}
        </div>
      )}
      {noMail > 0 && <p className={styles.muted}>학생 명단에 MS 계정이 없는 {noMail}명은 바꿀 수 없습니다.</p>}

      <h4 className={styles.mySetHead}>2. 새 비밀번호</h4>
      <div className={styles.filterRow} style={{ alignItems: 'flex-end' }}>
        <TextField
          label="바꿀 비밀번호"
          type={show ? 'text' : 'password'}
          value={pw}
          onChange={(_, v) => setPw(v || '')}
          autoComplete="off"
          errorMessage={pwErr || (same ? `${same.name} 학생 계정 이름이 비밀번호에 들어 있습니다.` : undefined)}
          styles={{ root: { width: 280 } }}
          disabled={!!busy}
        />
        <Checkbox label="비밀번호 보이기" checked={show} onChange={(_, c) => setShow(!!c)} styles={{ root: { marginBottom: 8 } }} />
      </div>
      <p className={styles.muted}>8자 이상, 대문자·소문자·숫자·기호 가운데 3가지 이상.</p>
      <Checkbox label="학생이 다음 로그인 때 비밀번호를 직접 바꾸게 하기(추천)" checked={force} onChange={(_, c) => setForce(!!c)} disabled={!!busy} />
      {!force && chosen.length > 1 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 4 } }}>
          여러 학생이 같은 비밀번호를 계속 쓰게 됩니다. 이 비밀번호를 아는 다른 학생이 친구 계정으로 로그인할 수 있으니 되도록 켜 두세요.
        </MessageBar>
      )}
      <p className={styles.muted}>
        센스쿨 계정(000@senedu.kr)은 여기서 바꾸지 않습니다. 학생이 직접 <ExternalFluentLink href="https://senedu.kr/">센스쿨(senedu.kr)</ExternalFluentLink>에서 비밀번호를 다시 정해야 합니다.
      </p>
      <div className={styles.row} style={{ marginTop: 8 }}>
        <PrimaryButton
          text={chosen.length ? `🔑 ${chosen.length}명 비밀번호 바꾸기` : '🔑 비밀번호 바꾸기'}
          disabled={!!busy || !chosen.length || !pw || !!pwErr || !!same}
          onClick={() => run(chosen, false).catch((e) => setErr(friendlyError(e)))}
        />
      </div>
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 6 } }} />}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setErr(undefined)}>
          {err}
        </MessageBar>
      )}
      {outcome}
    </div>
  );
}
