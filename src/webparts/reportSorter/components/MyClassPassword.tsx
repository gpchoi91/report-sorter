import * as React from 'react';
import { Checkbox, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IMyClassCtx } from './MyClassView';
import { isActive } from '../services/myClass';
import { useConfirm } from './Confirm';
import { useLeaveGuard, useStayGate } from './useLeaveGuard';
import { audit } from '../services/audit';
import { isTestEnv } from '../services/env';
import { IResetResult, checkPassword, resetPasswords } from '../services/classPassword';
import { ExternalFluentLink } from './ExternalLink';

/**
 * 우리 반 › 🔑 계정 비밀번호(1.75.0): 담임이 우리 반 학생 비밀번호를 학교 대표 비밀번호로 초기화.
 * 비밀번호는 저장하지 않는다(화면을 벗어나면 지워짐). 권한은 관리자가 '담임 비밀번호 권한 맞추기'로 반별 관리 단위에 준다.
 */
export function MyClassPassword({ ctx }: { ctx: IMyClassCtx }): React.ReactElement {
  const { graph, hr } = ctx;
  const list = ctx.students.filter((s) => isActive(s));
  // 명단에 계정이 없어 이름으로 찾아 붙인 계정(acctFound)은 다른 학생 계정일 수 있어 비밀번호 바꾸기에서 뺀다(C-6)
  const withMail = list.filter((s) => !!s.email && s.email.indexOf('@') > 0 && !(s as { acctFound?: boolean }).acctFound);
  const guessed = list.filter((s) => !!(s as { acctFound?: boolean }).acctFound);
  const [pick, setPick] = React.useState<{ [id: string]: boolean }>({});
  const [pw, setPw] = React.useState('');
  const [show, setShow] = React.useState(false);
  const [force, setForce] = React.useState(true);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [results, setResults] = React.useState<IResetResult[] | undefined>();
  const [ask, askEl] = useConfirm();
  // 바꾸는 동안 창을 닫으려 하면 한 번 묻는다(C-8)
  useLeaveGuard(!!busy);
  useStayGate('classPassword', busy ? 'busy' : undefined);
  /** 확인창이 떠 있는 동안 두 번 누르기 막기 */
  const inFlight = React.useRef(false);
  const [asking, setAsking] = React.useState(false);
  const lock = (v: boolean): void => {
    inFlight.current = v;
    setAsking(v);
  };
  // 반이 바뀌면 고른 것·결과·비밀번호를 비움
  React.useEffect(() => {
    setPick({});
    setResults(undefined);
    setPw('');
    setShow(false);
  }, [hr.grade, hr.cls]);
  const chosen = withMail.filter((s) => pick[s.id + '|' + s.name]);
  const allOn = withMail.length > 0 && chosen.length === withMail.length;
  const pwErr = pw ? checkPassword(pw) : undefined;
  const sameAsId = chosen.find((s) => !!checkPassword(pw, s.email) && !checkPassword(pw));
  const key = (s: { id: string; name: string }): string => s.id + '|' + s.name;

  const runInner = async (targets: { email: string; name: string }[], password: string, mustChange: boolean, retry: boolean): Promise<void> => {
    const names = targets.length <= 50 ? targets.map((t) => t.name).join(', ') : `${targets.slice(0, 50).map((t) => t.name).join(', ')} 외 ${targets.length - 50}명`;
    const ok = await ask(
      `${retry ? '실패한 ' : ''}${targets.length}명의 비밀번호를 지금 적은 비밀번호로 바꿉니다.\n• ${names}\n• ${
        mustChange ? '학생은 다음 로그인 때 새 비밀번호를 직접 정해야 합니다.' : '학생은 이 비밀번호를 그대로 씁니다. 같은 비밀번호를 아는 다른 학생도 로그인할 수 있습니다.'
      }\n• 로그인해 있던 기기에서는 다시 로그인해야 할 수 있습니다.`,
      '비밀번호 바꾸기'
    );
    if (!ok) return;
    setBusy(`비밀번호를 바꾸는 중... (0/${targets.length})`);
    try {
      const r = await resetPasswords(graph, targets, password, mustChange, (d, n) => setBusy(`비밀번호를 바꾸는 중... (${d}/${n})`));
      const okN = r.filter((x) => x.ok).length;
      audit('myclass', '학생 비밀번호 초기화', okN, `${hr.grade}-${hr.cls}${retry ? ' 다시' : ''}${r.length - okN ? ` 실패 ${r.length - okN}` : ''}`);
      setResults((prev) => {
        if (!retry || !prev) return r;
        const by: { [e: string]: IResetResult } = {};
        r.forEach((x) => (by[x.email] = x));
        return prev.map((x) => by[x.email] || x);
      });
    } finally {
      setBusy(undefined);
    }
  };
  const run = async (targets: { email: string; name: string }[], retry?: boolean): Promise<void> => {
    if (!targets.length || busy || inFlight.current) return;
    const err = checkPassword(pw) || targets.map((t) => checkPassword(pw, t.email)).find((x) => !!x);
    if (err) return;
    lock(true);
    try {
      await runInner(targets, pw, force, !!retry);
    } finally {
      lock(false);
    }
  };

  const failed = (results || []).filter((r) => !r.ok);
  const okCount = (results || []).filter((r) => r.ok).length;
  const noMail = list.length - withMail.length - guessed.length;

  return (
    <div>
      {askEl}
      <p className={styles.muted} style={{ marginTop: 0 }}>
        비밀번호를 잊은 학생의 MS 계정 비밀번호를 학교에서 정한 비밀번호로 바꿉니다. 한 명만 골라도 되고, &apos;모두 고르기&apos;로 반 전체를 한 번에 바꿀 수도 있습니다. 바꿀 수 있는 것은 우리 반 학생 계정뿐입니다.
      </p>
      {isTestEnv() && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          테스트 주소에서는 학생 비밀번호를 실제로 바꾸지 않고, 바뀐 것처럼만 보여 줍니다.
        </MessageBar>
      )}
      <div className={styles.filterRow} style={{ alignItems: 'flex-end' }}>
        <TextField
          label="바꿀 비밀번호"
          type={show ? 'text' : 'password'}
          value={pw}
          onChange={(_, v) => setPw(v || '')}
          autoComplete="off"
          errorMessage={pwErr || (sameAsId ? `${sameAsId.name} 학생 계정 이름이 비밀번호에 들어 있습니다.` : undefined)}
          styles={{ root: { width: 280 } }}
          disabled={!!busy || asking}
        />
        <Checkbox label="비밀번호 보이기" checked={show} onChange={(_, c) => setShow(!!c)} styles={{ root: { marginBottom: 8 } }} />
      </div>
      <Checkbox label="학생이 다음 로그인 때 비밀번호를 직접 바꾸게 하기(추천)" checked={force} onChange={(_, c) => setForce(!!c)} disabled={!!busy || asking} />
      {!force && chosen.length > 1 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 4 } }}>
          여러 학생이 같은 비밀번호를 계속 쓰게 됩니다. 이 비밀번호를 아는 다른 학생이 친구 계정으로 로그인할 수 있으니 되도록 켜 두세요.
        </MessageBar>
      )}
      <p className={styles.muted}>8자 이상, 대문자·소문자·숫자·기호 가운데 3가지 이상.</p>
      <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginTop: 4 } }}>
        학생들의 센스쿨 계정(000@senedu.kr)은 여기서 바꾸지 않습니다. 학생이 직접{' '}
        <ExternalFluentLink href="https://senedu.kr/">
          센스쿨(senedu.kr)
        </ExternalFluentLink>
        에 들어가 아이디 찾기와 비밀번호 재설정을 해 주세요.
      </MessageBar>

      <div className={styles.filterRow} style={{ marginTop: 8 }}>
        <Checkbox
          label={`모두 고르기(${withMail.length}명)`}
          checked={allOn}
          indeterminate={chosen.length > 0 && !allOn}
          disabled={!!busy || !withMail.length}
          onChange={(_, c) => {
            const next: { [id: string]: boolean } = {};
            if (c) withMail.forEach((s) => (next[key(s)] = true));
            setPick(next);
          }}
        />
        <span className={styles.muted}>고른 학생 {chosen.length}명</span>
      </div>
      <div className={styles.pwGrid}>
        {list.map((s) => {
          const mail = withMail.indexOf(s) >= 0;
          const why = guessed.indexOf(s) >= 0 ? '명단에 계정 없음' : ctx.acctNote(s);
          return (
            <Checkbox
              key={key(s)}
              label={`${s.num}번 ${s.name}${mail ? '' : ` (${why})`}`}
              checked={!!pick[key(s)]}
              disabled={!mail || !!busy}
              onChange={(_, c) => setPick((p) => ({ ...p, [key(s)]: !!c }))}
            />
          );
        })}
      </div>
      {guessed.length > 0 && (
        <p className={styles.muted}>
          명단에 계정이 없어 이름으로 찾은 학생 {guessed.length}명({guessed.map((s) => s.name).join(', ')})은 다른 학생 계정일 수 있어 여기서 바꾸지 않습니다. 관리자가 학생 명단에 계정을 넣으면 고를 수 있습니다.
        </p>
      )}
      {noMail > 0 && <p className={styles.muted}>MS 계정을 찾지 못한 학생 {noMail}명은 바꿀 수 없습니다. 관리자가 계정을 만들면(M365 간편 관리센터 › 학적변동 계정) 여기서 고를 수 있습니다.</p>}
      <div className={styles.row} style={{ marginTop: 8 }}>
        <PrimaryButton
          text={chosen.length ? `🔑 ${chosen.length}명 비밀번호 바꾸기` : '🔑 비밀번호 바꾸기'}
          disabled={!!busy || asking || !chosen.length || !pw || !!pwErr || !!sameAsId}
          onClick={() => run(chosen.map((s) => ({ email: s.email!, name: s.name }))).catch(() => undefined)}
        />
      </div>
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 6 } }} />}
      {results && (
        <div style={{ marginTop: 10 }}>
          <MessageBar messageBarType={failed.length ? MessageBarType.warning : MessageBarType.success} isMultiline>
            {okCount}명의 비밀번호를 바꿨습니다{failed.length ? `. ${failed.length}명은 바꾸지 못했습니다(아래 표).` : '.'}
            {okCount > 0 && ' 학생에게 비밀번호를 직접 알려 주세요. 앱은 비밀번호를 저장하지 않습니다.'}
            {okCount > 0 && <div>바꾼 학생: {(results || []).filter((r) => r.ok).map((r) => r.name).join(', ')}</div>}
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
              <div className={styles.row} style={{ marginTop: 6 }}>
                <button type="button" className={styles.folderBtn} disabled={!!busy || asking || !pw || !!pwErr || failed.some((f) => !!checkPassword(pw, f.email))} onClick={() => run(failed.map((f) => ({ email: f.email, name: f.name })), true).catch(() => undefined)}>
                  🔁 실패한 {failed.length}명만 다시
                </button>
              </div>
            </>
          )}
        </div>
      )}
    </div>
  );
}
