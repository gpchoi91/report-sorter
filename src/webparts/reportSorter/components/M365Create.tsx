import * as React from 'react';
import { Checkbox, ChoiceGroup, DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { useStay } from './useStay';
import { friendlyError, silentScopes } from '../services/graph';
import { CENTER_READ_SCOPES } from '../services/graphRunner';
import { audit } from '../services/audit';
import {
  GROUP_KIND_TEXT,
  ICApplyResult,
  ICRun,
  ICUser,
  INewGroup,
  INewUser,
  NewGroupKind,
  canRollback,
  createCenterGroup,
  createCenterUsers,
  ensureCenterScopes,
  isMailOnlyGroup,
  newGroupProblems,
  newGroupScript,
  newUserProblems,
  newUserDisplay,
  rollbackCenterRun,
  CENTER_SCOPES,
  CENTER_LOCK_MS,
  adminRolesOnly,
  loadRoleHolders
} from '../services/m365Center';
import { isStudentUpn } from '../services/studentAccounts';
import { ConfirmRun, GroupMulti, PasswordDialog, ScriptBox, SkuChecks, TargetPicker, UserPick, when } from './M365Parts';
import { ITabProps, ResultBox } from './M365CenterView';
import { DetailText } from './ViewBoundary';
import { MailRunBox } from './MailRun';
import { CREATED_DELETE_DAYS, IMailOp, RUNNER_MAX_PER_JOB } from '../services/exoRunner';
import { NewStudentBox } from './M365NewStudent';
import { MailAfterCreate } from './M365MailAfter';
import { IMailAfterItem } from '../services/m365Center';

/** 학교 계정 도메인 후보(교직원 계정에서 많이 쓰는 순) */
export function staffDomains(users: ICUser[]): string[] {
  const count: { [d: string]: number } = {};
  users.forEach((u) => {
    const d = (u.userPrincipalName.split('@')[1] || '').toLowerCase();
    if (!d || /onmicrosoft\.com$/.test(d) || /#ext#/i.test(u.userPrincipalName)) return;
    count[d] = (count[d] || 0) + (isStudentUpn(u.userPrincipalName) ? 0.01 : 1);
  });
  const all = Object.keys(count).sort((a, b) => count[b] - count[a]);
  users.forEach((u) => {
    const d = (u.userPrincipalName.split('@')[1] || '').toLowerCase();
    if (d && /onmicrosoft\.com$/.test(d) && all.indexOf(d) < 0) all.push(d);
  });
  return all;
}

/**
 * 테넌트의 확인(인증)된 도메인 가운데 아직 쓰는 계정이 없는 것(R2C-21): 새 학년도 새 도메인처럼 처음 만들 때 고를 수 있게.
 * 이미 쓰는 도메인·확인 안 된 도메인·onmicrosoft.com은 뺀다
 */
export function newDomainChoices(tenant: { id?: string; isVerified?: boolean }[], used: string[]): string[] {
  const have: { [d: string]: boolean } = {};
  used.forEach((d) => (have[String(d || '').toLowerCase()] = true));
  const out: string[] = [];
  tenant.forEach((x) => {
    const d = String((x && x.id) || '').trim().toLowerCase();
    if (!d || !x.isVerified || have[d] || /onmicrosoft\.com$/.test(d) || !/^[a-z0-9-]+(\.[a-z0-9-]+)+$/.test(d)) return;
    have[d] = true;
    out.push(d);
  });
  return out.sort();
}

const blank = (): INewUser => ({ surname: '', givenName: '', name: '', local: '', department: '', jobTitle: '', officeLocation: '', businessPhones: '' });
const filled = (r: INewUser): boolean => [r.surname, r.givenName, r.name, r.local, r.department, r.jobTitle, r.officeLocation, r.businessPhones].some((x) => !!String(x || '').trim());

/** 붙여 넣기 칸 순서(1.93.0): 성 ⇥ 이름(성 빼고) ⇥ 표시 이름 ⇥ 계정 ⇥ 부서 ⇥ 직함 ⇥ 사무실 ⇥ 사무실 전화. 머리글 줄이 있으면 머리글대로, 없고 4칸 이하면 예전 순서(표시 이름 ⇥ 계정 ⇥ 부서 ⇥ 직함) */
export const PASTE_COLS = ['성', '이름(성 빼고)', '표시 이름', '계정 주소', '부서', '직함', '사무실', '사무실 전화'];
const OLD_COLS = ['표시 이름', '계정 주소', '부서', '직함'];

type PasteKey = keyof INewUser;
const NEW_KEYS: PasteKey[] = ['surname', 'givenName', 'name', 'local', 'department', 'jobTitle', 'officeLocation', 'businessPhones'];
const OLD_KEYS: PasteKey[] = ['name', 'local', 'department', 'jobTitle'];
/** 머리글 칸 → 칸 이름('이름'은 성 칸이 같이 있으면 성 뺀 이름, 아니면 표시 이름) */
function headKey(h: string, withSurname: boolean): PasteKey | undefined {
  const k = String(h || '').replace(/[\s()（）·]/g, '');
  if (/^(성|성씨)$/.test(k)) return 'surname';
  if (/^(이름성빼고|이름성제외|성뺀이름|이름만)$/.test(k)) return 'givenName';
  if (/^(표시이름|표시명)$/.test(k)) return 'name';
  if (/^이름$/.test(k)) return withSurname ? 'givenName' : 'name';
  // 'MS 계정(로그인 주소)'(비밀번호 목록 새 머리글)와 예전 '계정(로그인 주소)'를 모두 읽는다(검토 6회차 G11)
  if (/^(ms)?(계정|계정주소|계정로그인주소|아이디|id|메일|메일주소|로그인주소|upn)$/i.test(k)) return 'local';
  if (/^(부서|소속부서)$/.test(k)) return 'department';
  if (/^(직함|직책|직위)$/.test(k)) return 'jobTitle';
  if (/^(사무실|사무실위치)$/.test(k)) return 'officeLocation';
  // '전화'·'전화번호'만 있는 칸은 휴대전화일 수 있어 읽지 않음(사무실 전화·내선만)
  if (/^(사무실전화|사무실전화내선|내선|내선번호)$/.test(k)) return 'businessPhones';
  return undefined;
}
/** 머리글 줄이면 칸마다 칸 이름(두 칸 이상 알아볼 때만 머리글로 봄) */
function headerOf(c: string[]): (PasteKey | undefined)[] | undefined {
  const withSurname = c.some((x) => headKey(x, false) === 'surname');
  const keys = c.map((x) => headKey(x, withSurname));
  return keys.filter((x) => !!x).length >= 2 ? keys : undefined;
}

/** 엑셀에서 붙여 넣은 줄 */
export function parsePasted(text: string, domain: string): INewUser[] {
  let lines = String(text || '')
    .split(/\r?\n/)
    .map((l) => {
      const c = l.split('\t').map((x) => x.trim());
      while (c.length && !c[c.length - 1]) c.pop(); // 끝의 빈 칸은 칸 수에 넣지 않음
      return c;
    })
    .filter((c) => c.some((x) => !!x))
    .filter((c) => !(c.length === 1 && /^(이름|표시\s*이름|성명)$/.test(c[0])));
  const firstHead = lines.length ? headerOf(lines[0]) : undefined;
  // 머리글 줄은 모두 빼고(여러 번 복사한 경우), 첫 줄이 머리글이면 그 순서로 읽음
  lines = lines.filter((c) => !headerOf(c));
  const keys: (PasteKey | undefined)[] = firstHead || (lines.some((c) => c.length > 4) ? NEW_KEYS : OLD_KEYS);
  const localOf = (a: string): string => {
    const acct = (a || '').toLowerCase();
    return acct.indexOf('@') > 0 && acct.split('@')[1] === domain.toLowerCase() ? acct.split('@')[0] : acct.replace(/@.*$/, '');
  };
  return lines.map((c) => {
    const r = blank();
    keys.forEach((k, i) => {
      if (!k || !c[i]) return;
      r[k] = k === 'local' ? localOf(c[i]) : c[i];
    });
    return r;
  });
}

function NewStaffBox(p: ITabProps): React.ReactElement {
  const { data } = p;
  const used = React.useMemo(() => staffDomains(data.users), [data.users]);
  /** 아직 쓰는 계정이 없는 확인된 도메인(읽지 못하면 없음) */
  const [fresh, setFresh] = React.useState<string[]>([]);
  React.useEffect(() => {
    let live = true;
    data
      .call<{ value: { id?: string; isVerified?: boolean }[] }>('GET', '/domains?$select=id,isVerified', undefined, undefined, silentScopes(CENTER_READ_SCOPES))
      .then((r) => live && setFresh(newDomainChoices((r && r.value) || [], used)))
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [data.call, used]);
  const domains = React.useMemo(() => used.concat(fresh.filter((d) => used.indexOf(d) < 0)), [used, fresh]);
  const [domain, setDomain] = React.useState(used[0] || '');
  /** 새 도메인(쓰는 계정 없음)으로 처음 만든다는 확인 */
  const isNewDomain = !!domain && used.indexOf(domain) < 0 && fresh.indexOf(domain) >= 0;
  const [newOk, setNewOk] = React.useState(false);
  const [rows, setRows] = React.useState<INewUser[]>([blank()]);
  const [paste, setPaste] = React.useState('');
  const [moreOpen, setMoreOpen] = React.useState(false);
  const [lic, setLic] = React.useState<string[]>([]);
  const [grp, setGrp] = React.useState<string[]>([]);
  const [mgr, setMgr] = React.useState<ICUser | undefined>();
  const [pwMode, setPwMode] = React.useState<'random' | 'same'>('random');
  const [pwSame, setPwSame] = React.useState('');
  const [force, setForce] = React.useState(true);
  const [ask, setAsk] = React.useState(false);
  const [busy, setBusy] = React.useState<string | undefined>();
  useLeaveGuard(!!busy);
  const [progress, setProgress] = React.useState<{ done: number; total: number } | undefined>();
  const [note, setNote] = React.useState<string | undefined>();
  const [result, setResult] = React.useState<ICApplyResult | undefined>();
  const [pwShow, setPwShow] = React.useState(false);
  const lock = React.useRef(false);
  React.useEffect(() => p.onBusy(!!busy), [busy]);

  const list = rows.filter(filled);
  // 적던 선생님이 있으면 떠나기 전에 묻는다(만든 줄은 저절로 비워지므로 남은 줄은 아직 안 만든 것)
  useLeaveGuard((list.length > 0 || !!paste.trim()) && 'dirty');
  /** 부서·직함·사무실·사무실 전화 칸(좁은 화면에서 표가 너무 넓어지지 않게 기본은 접음, 값이 있으면 펼침) */
  const moreFilled = rows.some((r) => [r.department, r.jobTitle, r.officeLocation, r.businessPhones].some((x) => !!String(x || '').trim()));
  const more = moreOpen || moreFilled;
  /** 메일 그룹은 앱(Graph)에서 못 넣어 만든 뒤 실행기로 넣는다(2.3.5) */
  const isMailId = (id: string): boolean => !!data.groupMap[id] && isMailOnlyGroup(data.groupMap[id]);
  const [mailAfter, setMailAfter] = React.useState<IMailAfterItem[] | undefined>();
  const opts = { domain, licenses: lic, groups: grp.filter((x) => !isMailId(x)), manager: mgr ? { id: mgr.id, name: mgr.displayName } : undefined, password: { mode: pwMode, same: pwSame, force }, newDomain: isNewDomain && newOk };
  const probs = newUserProblems(list, opts, data.users, data.skus, data.groupMap, data.noStudentTeams);
  const rowProbs = (i: number): string[] => {
    const at = list.indexOf(rows[i]);
    return at >= 0 ? probs[at] || [] : [];
  };
  const bad = probs.all.length > 0 || list.some((_, i) => (probs[i] || []).length > 0) || (isNewDomain && !newOk);
  const set = (i: number, k: keyof INewUser, v: string): void => setRows(rows.map((r, j) => (j === i ? { ...r, [k]: v } : r)));
  const editable = data.groups.filter((g) => !g.membershipRule);

  const create = async (): Promise<void> => {
    if (lock.current) return;
    lock.current = true;
    setAsk(false);
    setNote(undefined);
    setResult(undefined);
    setMailAfter(undefined);
    try {
      setBusy('권한을 확인하는 중… (처음이면 동의 창이 뜹니다)');
      await ensureCenterScopes(data.call);
      setBusy('계정을 만드는 중… 끝날 때까지 이 화면을 닫지 마세요.');
      const r = await createCenterUsers(p.deps((done, total) => setProgress({ done, total })), list, opts, { groups: data.groupMap, skus: data.skus });
      setResult(r);
      if (r.passwords.length) setPwShow(true);
      audit('m365', `관리센터 계정 만들기${data.test ? '(테스트)' : ''}`, r.passwords.length, r.failed ? `실패 ${r.failed}` : undefined);
      const made = r.run.rows.filter((x) => x.steps[0].result === 'ok' || x.steps[0].result === 'simulated').map((x) => x.upn);
      const mailGroups = grp.filter(isMailId).map((id) => data.groupMap[id]);
      if (mailGroups.length && made.length)
        setMailAfter(
          made.map((upn) => {
            const u = list.find((x) => `${x.local.trim().toLowerCase()}@${domain.toLowerCase()}` === upn.toLowerCase());
            return { upn: upn.toLowerCase(), name: u ? newUserDisplay(u) : upn, groups: mailGroups };
          })
        );
      setRows((cur) => {
        const left = cur.filter((x) => made.indexOf(`${x.local.trim().toLowerCase()}@${domain.toLowerCase()}`) < 0);
        return left.length ? left : [blank()];
      });
      await p.onDone();
    } catch (e) {
      setNote(friendlyError(e));
    } finally {
      setBusy(undefined);
      setProgress(undefined);
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
    }
  };

  return (
    <div>
      <div className={styles.mcPickRow}>
        <Dropdown
          label="계정 도메인"
          selectedKey={domain}
          options={domains.map((d) => ({ key: d, text: used.indexOf(d) >= 0 ? `@${d}` : `@${d} (아직 쓰는 계정 없음)` }))}
          onChange={(_, o) => {
            if (!o) return;
            setDomain(String(o.key));
            setNewOk(false);
          }}
          disabled={!!busy}
          styles={{ root: { minWidth: 240 } }}
        />
      </div>
      {isNewDomain && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { margin: '6px 0' }, text: { wordBreak: 'keep-all' } }}>
          @{domain}은(는) 우리 학교 Microsoft 365에서 확인된 도메인이지만 아직 이 주소를 쓰는 계정이 없습니다. 새 학년도 새 도메인처럼 처음 만드는 것이 맞는지 확인해 주세요(주소는 만든 뒤 바꾸기 번거롭습니다).
          <Checkbox label={`새 도메인(@${domain})으로 처음 만듭니다`} checked={newOk} onChange={(_, c) => setNewOk(!!c)} disabled={!!busy} styles={{ root: { marginTop: 6 } }} />
        </MessageBar>
      )}
      <h4 className={styles.mySetHead}>만들 계정</h4>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>성</th>
              <th>
                이름<span className={styles.muted} style={{ display: 'block', fontSize: 11, fontWeight: 400 }}>(성 빼고)</span>
              </th>
              <th>
                표시 이름<span className={styles.muted} style={{ display: 'block', fontSize: 11, fontWeight: 400 }}>(비우면 성+이름으로 만듦)</span>
              </th>
              <th>MS 계정 주소</th>
              {more && (
                <>
                  <th>부서</th>
                  <th>직함</th>
                  <th>사무실</th>
                  <th>사무실 전화</th>
                </>
              )}
              <th />
            </tr>
          </thead>
          <tbody>
            {rows.map((r, i) => (
              <tr key={i}>
                <td>
                  <TextField value={r.surname} ariaLabel={`${i + 1}번째 성`} onChange={(_, v) => set(i, 'surname', v || '')} disabled={!!busy} styles={{ root: { minWidth: 56 } }} />
                </td>
                <td>
                  <TextField value={r.givenName} ariaLabel={`${i + 1}번째 이름(성 빼고)`} onChange={(_, v) => set(i, 'givenName', v || '')} disabled={!!busy} styles={{ root: { minWidth: 80 } }} />
                </td>
                <td>
                  <TextField
                    value={r.name}
                    ariaLabel={`${i + 1}번째 표시 이름`}
                    placeholder={`${r.surname || ''}${r.givenName || ''}`}
                    onChange={(_, v) => set(i, 'name', v || '')}
                    disabled={!!busy}
                    styles={{ root: { minWidth: 110 } }}
                  />
                </td>
                <td>
                  <TextField value={r.local} ariaLabel={`${i + 1}번째 계정 주소`} suffix={`@${domain}`} onChange={(_, v) => set(i, 'local', (v || '').trim())} disabled={!!busy} styles={{ root: { minWidth: 220 } }} />
                  {rowProbs(i).map((x, j) => (
                    <div key={j} className={styles.mcErr}>
                      {x}
                    </div>
                  ))}
                </td>
                {more && (
                  <>
                    <td>
                      <TextField value={r.department} ariaLabel={`${i + 1}번째 부서`} onChange={(_, v) => set(i, 'department', v || '')} disabled={!!busy} />
                    </td>
                    <td>
                      <TextField value={r.jobTitle} ariaLabel={`${i + 1}번째 직함`} onChange={(_, v) => set(i, 'jobTitle', v || '')} disabled={!!busy} />
                    </td>
                    <td>
                      <TextField value={r.officeLocation} ariaLabel={`${i + 1}번째 사무실`} onChange={(_, v) => set(i, 'officeLocation', v || '')} disabled={!!busy} />
                    </td>
                    <td>
                      <TextField value={r.businessPhones} ariaLabel={`${i + 1}번째 사무실 전화`} onChange={(_, v) => set(i, 'businessPhones', v || '')} disabled={!!busy} styles={{ root: { minWidth: 100 } }} />
                    </td>
                  </>
                )}
                <td>
                  <button type="button" className={styles.chipX} aria-label={`${i + 1}번째 줄 지우기`} title="줄 지우기" disabled={!!busy || rows.length === 1} onClick={() => setRows(rows.filter((_, j) => j !== i))}>
                    ✕
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div style={{ marginTop: 6, display: 'flex', gap: 8, flexWrap: 'wrap' }}>
        <DefaultButton text="+ 줄 더하기" disabled={!!busy || rows.length >= 100} onClick={() => setRows(rows.concat([blank()]))} />
        <DefaultButton
          text={more ? '더 적는 칸 접기' : '부서·직함 등 더 적기'}
          disabled={!!busy || moreFilled}
          onClick={() => setMoreOpen(!more)}
        />
        {moreFilled && <span className={styles.muted} style={{ alignSelf: 'center' }}>부서·직함·사무실·사무실 전화에 적은 값이 있어 접을 수 없습니다.</span>}
      </div>
      <details style={{ marginTop: 6 }}>
        <summary>엑셀에서 여러 명 붙여 넣기</summary>
        <p className={styles.muted} style={{ margin: '4px 0' }}>
          엑셀에서 아래 순서의 칸을 복사해 붙여 넣습니다. 머리글 줄(성·이름·계정 주소 등)까지 함께 복사하면 그 머리글대로 읽습니다.
        </p>
        <ol style={{ margin: '0 0 4px', paddingLeft: 22 }}>
          {PASTE_COLS.map((c) => (
            <li key={c}>{c}</li>
          ))}
        </ol>
        <p className={styles.muted} style={{ margin: '0 0 4px' }}>
          예) 홍 · 길동 · 홍길동 · gildong · 교무부 · 교사 · 교무실 · 123. 머리글 없이 4칸 이하만 붙이면 예전 순서({OLD_COLS.join(' · ')})로 읽습니다. 붙인 뒤 표에서 칸이 맞는지 꼭 확인합니다.
        </p>
        <TextField
          multiline
          rows={4}
          value={paste}
          onChange={(_, v) => setPaste(v || '')}
          placeholder="여기에 붙여 넣기"
          disabled={!!busy}
        />
        <DefaultButton
          text="표에 넣기"
          disabled={!paste.trim() || !!busy}
          styles={{ root: { marginTop: 4 } }}
          onClick={() => {
            const add = parsePasted(paste, domain).slice(0, 100);
            const kept = rows.filter(filled);
            setRows(kept.concat(add).slice(0, 100));
            setPaste('');
          }}
        />
      </details>

      <h4 className={styles.mySetHead}>모두에게 함께</h4>
      <div className={styles.mcTasks}>
        <div className={styles.mcTask}>
          <div className={styles.mcSub}>🪪 라이선스</div>
          <SkuChecks skus={data.skus} value={lic} onChange={setLic} disabled={!!busy} onLoad={data.loadSkus} />
        </div>
        <div className={styles.mcTask}>
          <GroupMulti label="👥 넣을 그룹" groups={editable} value={grp} onChange={setGrp} disabled={!!busy} />
          {grp.some(isMailId) && <div className={styles.muted}>메일 그룹은 계정을 만든 뒤 실행기로 바로 넣습니다.</div>}
          <UserPick label="🧑‍💼 관리자(상사)" users={data.users} value={mgr && mgr.id} onChange={setMgr} disabled={!!busy} />
        </div>
        <div className={styles.mcTask}>
          <div className={styles.mcSub}>🔑 처음 비밀번호</div>
          <ChoiceGroup
            selectedKey={pwMode}
            disabled={!!busy}
            options={[
              { key: 'random', text: '사람마다 다른 임시 비밀번호(추천)' },
              { key: 'same', text: '모두 같은 비밀번호' }
            ]}
            onChange={(_, o) => o && setPwMode(o.key as 'random' | 'same')}
          />
          {pwMode === 'same' && <TextField type="password" canRevealPassword revealPasswordAriaLabel="비밀번호 보기" ariaLabel="비밀번호" value={pwSame} onChange={(_, v) => setPwSame(v || '')} disabled={!!busy} autoComplete="new-password" />}
          <Checkbox label="첫 로그인 때 새 비밀번호로 바꾸게 하기" checked={force} disabled={!!busy} onChange={(_, c) => setForce(!!c)} />
        </div>
      </div>
      {(list.length ? probs.all : []).map((x, i) => (
        <MessageBar key={i} messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 6 } }}>
          {x}
        </MessageBar>
      ))}
      <div style={{ marginTop: 10 }}>
        <PrimaryButton text={`계정 ${list.length}개 만들기`} disabled={!!busy || bad || !list.length || !data.canWrite} onClick={() => setAsk(true)} />
      </div>
      {busy && (
        <div style={{ marginTop: 8 }}>
          {progress ? <ProgressIndicator label={busy} description={`${progress.done} / ${progress.total}명`} percentComplete={progress.total ? progress.done / progress.total : 0} /> : <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" style={{ justifyContent: 'flex-start' }} />}
        </div>
      )}
      {note && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setNote(undefined)} styles={{ root: { marginTop: 8 } }}>
          <DetailText text={note} />
        </MessageBar>
      )}
      {result && <ResultBox r={result} onShowPw={() => setPwShow(true)} />}
      {mailAfter && p.runner && <MailAfterCreate key={mailAfter.map((x) => x.upn).join()} graph={p.runner.graph} app={p.runner.app} items={mailAfter} source="간편 관리센터 계정 만들기" allowed={p.runner.allowed} autoStart />}
      {ask && (
        <ConfirmRun
          title={`계정 ${list.length}개를 만들까요?`}
          lines={[
            list
              .slice(0, 5)
              .map((x) => `${newUserDisplay(x)}(${x.local.trim().toLowerCase()}@${domain})`)
              .join(', ') + (list.length > 5 ? ` 외 ${list.length - 5}명` : ''),
            lic.length ? `라이선스 ${lic.length}개를 함께 줍니다.` : '라이선스는 주지 않습니다(나중에 계정 바꾸기에서 줄 수 있음).',
            grp.length ? `넣을 그룹: ${grp.map((id) => (data.groupMap[id] ? `${data.groupMap[id].displayName}${isMailId(id) ? '(메일 그룹: 만든 뒤 실행기로 넣음)' : ''}` : id)).join(', ')}` : '',
            '만든 비밀번호는 다음 창에서 한 번만 보입니다.',
            ...(data.test ? ['테스트 주소라 실제로 만들지 않고 시험 기록만 남깁니다.'] : [])
          ].filter((x) => !!x)}
          okText="만들기"
          onOk={() => create().catch(() => undefined)}
          onDismiss={() => setAsk(false)}
        />
      )}
      {pwShow && result && <PasswordDialog list={result.passwords} force={force} onDismiss={() => setPwShow(false)} />}
    </div>
  );
}

/** 계정 만들기: 교사(교직원) / 학생 고르기. 학생은 학번·이름·동아리만 적으면 학생 계정 규칙대로 만든다 */
export function NewUserTab(p: ITabProps): React.ReactElement {
  const [kind, setKind] = React.useState<'staff' | 'student'>('staff');
  const [stay, stayEl] = useStay();
  const [busy, setBusy] = React.useState(false);
  const onBusy = (b: boolean): void => {
    setBusy(b);
    p.onBusy(b);
  };
  return (
    <div>
      <ChoiceGroup
        label="누구 계정을 만들까요?"
        selectedKey={kind}
        disabled={busy}
        options={[
          { key: 'staff', text: '교사·직원' },
          { key: 'student', text: '학생' }
        ]}
        onChange={(_, o) => o && o.key !== kind && stay(() => setKind(o.key as 'staff' | 'student'))}
        styles={{ flexContainer: { display: 'flex', gap: 16 } }}
      />
      {stayEl}
      {kind === 'student' ? <NewStudentBox {...p} onBusy={onBusy} /> : <NewStaffBox {...p} onBusy={onBusy} />}
    </div>
  );
}

export function NewGroupTab(p: ITabProps): React.ReactElement {
  const { data } = p;
  const [g, setG] = React.useState<INewGroup>({ kind: 'security', name: '', alias: '', description: '', privateGroup: true });
  const [members, setMembers] = React.useState<ICUser[]>([]);
  const [ask, setAsk] = React.useState(false);
  const [busy, setBusy] = React.useState<string | undefined>();
  useLeaveGuard(!!busy);
  const [note, setNote] = React.useState<string | undefined>();
  const [result, setResult] = React.useState<ICApplyResult | undefined>();
  const lock = React.useRef(false);
  React.useEffect(() => p.onBusy(!!busy), [busy]);
  const probs = newGroupProblems(g, data.groups, data.users);
  const mailOnly = g.kind === 'distribution' || g.kind === 'mailSecurity';
  const domain = staffDomains(data.users)[0] || '';
  /** 메일 그룹 만들기(1.95.0): 실행기로 만들고 처음 회원까지. 시작하면 그 내용으로 고정(만든 뒤 목록이 새로 읽혀도 결과가 남게) */
  const [mailRun, setMailRun] = React.useState<{ ops: IMailOp[]; name: string; kind: string } | undefined>();
  /** 메일 그룹 상자를 새로 시작할 때만 올림(실행 중 상자가 다시 만들어지지 않게) */
  const [boxN, setBoxN] = React.useState(0);
  const [runBusy, setRunBusy] = React.useState(false);
  /** 만들기 결과: true = 만들어짐(같은 주소로 다시 만들면 안 됨), false = 못 만듦·되돌려 지움 */
  const [made, setMade] = React.useState<boolean | undefined>();
  const locked = !!busy || !!mailRun;
  // 적던 그룹이 있으면 떠나기 전에 묻는다(만들면 칸이 저절로 비워지므로 남은 글은 아직 안 만든 것)
  useLeaveGuard(!mailRun && (!!g.name.trim() || !!(g.description || '').trim() || members.length > 0) && 'dirty');
  const mailOps = React.useMemo((): IMailOp[] => {
    if (!mailOnly || !domain) return [];
    const addr = `${g.alias.trim().toLowerCase()}@${domain}`;
    const owner = String(data.me.mail || '').toLowerCase();
    const name = g.name.trim();
    const first: IMailOp = { g: addr, m: owner, op: 'create', name: data.me.name, gName: name, kind: g.kind === 'mailSecurity' ? 'security' : 'distribution', desc: (g.description || '').trim() || undefined };
    return [first].concat(members.map((u): IMailOp => ({ g: addr, m: u.userPrincipalName.toLowerCase(), op: 'add', name: u.displayName, gName: name })));
  }, [mailOnly, domain, g.kind, g.alias, g.name, g.description, members, data.me.mail, data.me.name]);
  const shownOps = mailRun ? mailRun.ops : mailOps;
  const ownerMissing = mailOnly && !data.me.mail;
  const shownProbs = mailRun
    ? []
    : probs.concat(
        ownerMissing ? ['내 계정에 메일 주소가 없어 메일 그룹 소유자로 정할 수 없습니다. 메일이 있는 관리자 계정으로 만들어 주세요.'] : [],
        mailOnly && mailOps.length > RUNNER_MAX_PER_JOB ? [`메일 그룹은 처음 회원을 ${RUNNER_MAX_PER_JOB - 1}명까지 함께 넣을 수 있습니다. 나머지는 만든 뒤 학생·선생님 계정 화면에서 넣어 주세요.`] : []
      );

  const create = async (): Promise<void> => {
    if (lock.current) return;
    lock.current = true;
    setAsk(false);
    setNote(undefined);
    setResult(undefined);
    try {
      setBusy('권한을 확인하는 중… (처음이면 동의 창이 뜹니다)');
      await ensureCenterScopes(data.call);
      setBusy('그룹을 만드는 중…');
      const r = await createCenterGroup(
        p.deps(),
        g,
        members.map((u) => ({ id: u.id, name: u.displayName, upn: u.userPrincipalName }))
      );
      setResult(r);
      audit('m365', `관리센터 그룹 만들기${data.test ? '(테스트)' : ''}`, 1, g.name.slice(0, 40));
      if (r.run.rows[0].steps[0].result !== 'fail') {
        setG({ ...g, name: '', alias: '', description: '' });
        setMembers([]);
      }
      await p.onDone();
    } catch (e) {
      setNote(friendlyError(e));
    } finally {
      setBusy(undefined);
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
    }
  };

  return (
    <div>
      <ChoiceGroup
        label="그룹 종류"
        selectedKey={g.kind}
        disabled={locked}
        options={(Object.keys(GROUP_KIND_TEXT) as NewGroupKind[]).map((k) => ({ key: k, text: GROUP_KIND_TEXT[k] }))}
        onChange={(_, o) => o && setG({ ...g, kind: o.key as NewGroupKind })}
      />
      <div className={styles.mcTasks} style={{ marginTop: 8 }}>
        <div className={styles.mcTask}>
          <TextField label="그룹 이름" required value={g.name} onChange={(_, v) => setG({ ...g, name: v || '' })} disabled={locked} />
          {g.kind !== 'security' && (
            <TextField label="메일 주소" required value={g.alias} suffix={domain ? `@${domain}` : undefined} onChange={(_, v) => setG({ ...g, alias: (v || '').trim() })} disabled={locked} />
          )}
          <TextField label="설명(선택)" multiline rows={2} value={g.description} onChange={(_, v) => setG({ ...g, description: v || '' })} disabled={locked} />
          {g.kind === 'm365' && <Checkbox label="비공개(초대한 사람만 들어옴)" checked={g.privateGroup !== false} onChange={(_, c) => setG({ ...g, privateGroup: !!c })} disabled={locked} styles={{ root: { marginTop: 6 } }} />}
          <div className={styles.muted} style={{ fontSize: 12, marginTop: 6, wordBreak: 'keep-all' }}>
            소유자는 나({data.me.name})로 정해집니다. 동적 그룹(규칙으로 회원이 정해지는 그룹)은 Microsoft Entra 관리 센터에서 만들어 주세요.
          </div>
        </div>
      </div>
      <h4 className={styles.mySetHead}>처음 회원(선택)</h4>
      <TargetPicker data={data} list={members} onChange={setMembers} disabled={locked} />
      {(g.name.trim() || g.alias.trim() ? shownProbs : []).map((x, i) => (
        <MessageBar key={i} messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 6 } }}>
          {x}
        </MessageBar>
      ))}
      {mailOnly ? (
        (mailRun || !shownProbs.length) &&
        (p.runner ? (
          <MailRunBox
            key={boxN}
            graph={p.runner.graph}
            app={p.runner.app}
            allowed={p.runner.allowed}
            ops={shownOps}
            source="간편 관리센터"
            title={`메일 그룹 만들기: ${(mailRun ? mailRun.name : g.name.trim()).slice(0, 80)}`}
            heading="메일 그룹 만들기"
            runText={`앱에서 바로 만들기${shownOps.length > 1 ? ` (처음 회원 ${shownOps.length - 1}명)` : ''}`}
            confirmLines={[
              `'${shownOps[0] ? shownOps[0].gName : ''}' ${shownOps[0] && shownOps[0].kind === 'security' ? '메일 사용 보안 그룹' : '메일 그룹'}(${shownOps[0] ? shownOps[0].g : ''})을 만들고 처음 회원 ${Math.max(0, shownOps.length - 1)}명을 넣습니다. 소유자는 나(${data.me.name})입니다.`,
              `보통 1~3분 걸립니다. 되돌리면 넣은 회원을 빼고 만든 그룹을 지웁니다(만든 지 ${CREATED_DELETE_DAYS}일 안, 그 뒤 다른 회원이 없을 때만).`
            ]}
            scriptTitle="메일 그룹 만들기(Exchange PowerShell)"
            script={newGroupScript(
              g,
              members.map((u) => u.userPrincipalName),
              data.me.mail
            )}
            disabled={!data.canWrite}
            onStarted={() => setMailRun(mailRun || { ops: shownOps, name: g.name.trim(), kind: g.kind })}
            onBusy={(b) => {
              setRunBusy(b);
              p.onBusy(b);
            }}
            onDone={(rec) => {
              const ci = rec.ops.findIndex((o) => o.op === 'create' || o.op === 'delete');
              const r = ci >= 0 ? (rec.results || []).find((x) => x.i === ci) : undefined;
              if (r && ci >= 0) {
                const ok = r.r === 'ok' || r.r === 'already';
                setMade(rec.ops[ci].op === 'create' ? ok : !ok);
              }
              p.onDone().catch(() => undefined);
            }}
          />
        ) : (
          <ScriptBox
            title="메일 그룹은 Graph로 만들 수 없어 Exchange PowerShell로 만듭니다"
            script={newGroupScript(
              g,
              members.map((u) => u.userPrincipalName),
              data.me.mail
            )}
          />
        ))
      ) : (
        <div style={{ marginTop: 10 }}>
          <PrimaryButton text="그룹 만들기" disabled={!!busy || probs.length > 0 || !data.canWrite} onClick={() => setAsk(true)} />
        </div>
      )}
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" style={{ justifyContent: 'flex-start', marginTop: 8 }} />}
      {note && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setNote(undefined)} styles={{ root: { marginTop: 8 } }}>
          <DetailText text={note} />
        </MessageBar>
      )}
      {result && <ResultBox r={result} />}
      {mailRun && !busy && !runBusy && (
        <div style={{ marginTop: 8, display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
          {made === false && (
            <DefaultButton
              text="고쳐서 다시 만들기"
              onClick={() => {
                setMailRun(undefined);
                setMade(undefined);
                setBoxN(boxN + 1);
              }}
            />
          )}
          <DefaultButton
            text="다른 그룹 만들기"
            onClick={() => {
              setMailRun(undefined);
              setMade(undefined);
              setBoxN(boxN + 1);
              setG({ ...g, name: '', alias: '', description: '' });
              setMembers([]);
            }}
          />
          <span style={{ fontSize: 12, color: 'var(--rs-muted)' }}>다른 탭에 다녀오면 이 결과 상자는 사라집니다. 그 뒤 되돌리기는 관리 › 실행기 자동 작업의 실행 기록에서 할 수 있습니다.</span>
        </div>
      )}
      {ask && (
        <ConfirmRun
          title={`'${g.name.trim()}' 그룹을 만들까요?`}
          lines={[
            g.kind === 'm365' ? `Microsoft 365 그룹 · ${g.alias.toLowerCase()}@${domain}` : '보안 그룹(메일 없음)',
            `처음 회원 ${members.length}명`,
            ...(data.test ? ['테스트 주소라 실제로 만들지 않고 시험 기록만 남깁니다.'] : [])
          ]}
          okText="만들기"
          onOk={() => create().catch(() => undefined)}
          onDismiss={() => setAsk(false)}
        />
      )}
    </div>
  );
}

export function CenterLog(p: ITabProps & { runs?: ICRun[]; runsErr?: string; tamper?: string; onReset?: () => Promise<void> }): React.ReactElement {
  const { data } = p;
  const [open, setOpen] = React.useState<string | undefined>();
  const [ask, setAsk] = React.useState<ICRun | undefined>();
  const [delCreated, setDelCreated] = React.useState(false);
  const [busy, setBusy] = React.useState<string | undefined>();
  useLeaveGuard(!!busy);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const lock = React.useRef(false);
  React.useEffect(() => p.onBusy(!!busy), [busy]);

  const undo = async (run: ICRun): Promise<void> => {
    if (lock.current) return;
    lock.current = true;
    setAsk(undefined);
    setMsg(undefined);
    try {
      setBusy('권한을 확인하는 중…');
      await ensureCenterScopes(data.call);
      // 되돌리기에도 실행과 같은 보호: 관리자 역할 계정은 로그인을 다시 막거나 지우지 않는다
      const roles = await loadRoleHolders(data.call, CENTER_SCOPES)
        .then((x) => adminRolesOnly(x))
        .catch(() => undefined);
      if (!roles && !data.test)
        throw new Error('관리자 역할이 있는 계정을 확인하지 못해 멈췄습니다(아무것도 되돌리지 않음). 잠시 뒤 다시 해 주세요.');
      setBusy('되돌리는 중… 끝날 때까지 이 화면을 닫지 마세요.');
      const r = await rollbackCenterRun(p.deps(), run.at, { deleteCreated: run.kind !== 'change' && run.kind !== 'deleteGroup' && delCreated, roles, groups: data.groupMap });
      audit('m365', `관리센터 되돌리기${data.test ? '(테스트)' : ''}`, r.ok + r.simulated, r.failed ? `실패 ${r.failed}` : undefined);
      setMsg({
        ok: !r.failed,
        text: r.simulated
          ? `시험 기록 ${r.simulated}개를 되돌린 것으로 표시했습니다.`
          : `${r.ok}개를 되돌렸습니다.${r.skipped ? ` ${r.skipped}개는 그사이 바뀌었거나 보호하는 계정·그룹이라 그대로 두었습니다(자세히 보기).` : ''}${r.failed ? ` ${r.failed}개는 되돌리지 못했습니다(자세히 보기).` : ''}${r.saveFailed ? " 되돌린 결과를 기록에 저장하지 못했습니다. 위 '🔄 새로 고침'을 눌러 확인해 주세요." : ''}`
      });
      setOpen(run.at);
      await p.onDone();
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(undefined);
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
    }
  };

  if (p.runsErr) return <MessageBar messageBarType={MessageBarType.error}>{p.runsErr}</MessageBar>;
  if (!p.runs) return <Spinner size={SpinnerSize.small} label="기록을 읽는 중…" />;
  const resultText = (s: { result?: string }): string => (s.result === 'ok' ? '✅' : s.result === 'simulated' ? '🧪' : s.result === 'fail' ? '❌' : '…');
  const undoText = (u?: string): string => (u === 'ok' ? '↩ 되돌림' : u === 'simulated' ? '↩ 시험' : u === 'fail' ? '↩ 실패' : u === 'skipped' ? '↩ 건너뜀' : u === 'none' ? '↩ 할 것 없음' : '');
  return (
    <div>
      <p className={styles.muted} style={{ marginTop: 0, wordBreak: 'keep-all' }}>
        최근 20번까지 남습니다(시험 기록은 5번). 되돌리기는 그사이 누가 다시 바꾼 값을 덮어쓰지 않습니다. 비밀번호는 되돌릴 수 없고, 지운 계정은 30일 안에만 되살릴 수 있습니다.
      </p>
      {p.tamper && p.onReset && (
        <div style={{ marginBottom: 8 }}>
          <DefaultButton
            text="기록 새로 시작(지금 기록은 따로 보관)"
            disabled={!!busy}
            onClick={() => {
              setBusy('기록을 정리하는 중…');
              p.onReset!()
                .then(() => setMsg({ ok: true, text: "지금 기록을 '간편 관리센터 기록(의심 …).json'으로 따로 남기고 새로 시작했습니다." }))
                .catch((e) => setMsg({ ok: false, text: `정리하지 못했습니다. ${friendlyError(e)}` }))
                .finally(() => setBusy(undefined));
            }}
          />
        </div>
      )}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.warning} isMultiline onDismiss={() => setMsg(undefined)} styles={{ root: { marginBottom: 8 } }}>
          {msg.text}
        </MessageBar>
      )}
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" style={{ justifyContent: 'flex-start', marginBottom: 8 }} />}
      {!p.runs.length && <div className={styles.muted}>아직 기록이 없습니다.</div>}
      {p.runs.map((r) => {
        const all = r.rows.reduce((a, row) => a.concat(row.steps), [] as ICRun['rows'][number]['steps']);
        const fail = all.filter((s) => s.result === 'fail').length;
        return (
          <div key={r.at} className={styles.mcRun}>
            <div className={styles.mcRunHead}>
              <div style={{ flex: 1, minWidth: 0, wordBreak: 'keep-all' }}>
                <b>{r.summary || (r.kind === 'createUser' ? '계정 만들기' : r.kind === 'createGroup' ? '그룹 만들기' : r.kind === 'deleteGroup' ? '그룹 지우기' : '계정 바꾸기')}</b>
                {r.test && <span className={styles.mcTag}>시험</span>}
                {r.status === 'running' && !r.rolledBackAt && <span className={styles.mcTag}>진행 중이었음</span>}
                {r.rolledBackAt && <span className={styles.mcTag}>되돌림 · {r.rolledBackBy}</span>}
                <div className={styles.muted} style={{ fontSize: 12 }}>
                  {when(r.at)} · {r.by} · {r.rows.length}{r.kind === 'createGroup' || r.kind === 'deleteGroup' ? '개 그룹' : '명'} · 한 일 {all.length - fail}개{fail ? ` · 실패 ${fail}개` : ''}
                </div>
              </div>
              <DefaultButton text={open === r.at ? '접기' : '자세히'} onClick={() => setOpen(open === r.at ? undefined : r.at)} styles={{ root: { minWidth: 0, height: 28 } }} />
              {canRollback(r) && !p.tamper && !(r.status === 'running' && Date.now() - Date.parse(r.at) < CENTER_LOCK_MS) && <DefaultButton text="되돌리기" disabled={!!busy || !data.canWrite} onClick={() => {
                    setDelCreated(false);
                    setAsk(r);
                  }} styles={{ root: { minWidth: 0, height: 28 } }} />}
            </div>
            {open === r.at && (
              <div className={styles.tableWrap} style={{ maxHeight: 360, overflow: 'auto', marginTop: 6 }}>
                <table className={styles.table}>
                  <tbody>
                    {r.rows.map((row, i) => (
                      <tr key={i}>
                        <td className={styles.mcName}>
                          {row.name}
                          <div className={styles.muted} style={{ fontSize: 12, overflowWrap: 'anywhere' }}>
                            {row.upn}
                          </div>
                        </td>
                        <td>
                          {row.steps.map((s, j) => (
                            <div key={j} className={styles.mcStep}>
                              {resultText(s)} {s.label}
                              {s.after && <span className={styles.muted}> {s.before ? `${s.before} → ` : ''}{s.after}</span>}
                              {s.error && (
                                <div className={s.result === 'fail' ? styles.mcErr : styles.mcWarn}>
                                  <DetailText text={s.error} />
                                </div>
                              )}
                              {s.undo && (
                                <div className={styles.muted} style={{ fontSize: 12 }}>
                                  {undoText(s.undo)}
                                  {s.undoNote ? ` · ${s.undoNote}` : ''}
                                </div>
                              )}
                            </div>
                          ))}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        );
      })}
      {ask && (
        <ConfirmRun
          title="이 기록을 되돌릴까요?"
          lines={[
            `${when(ask.at)} · ${ask.summary}`,
            ask.kind === 'deleteGroup'
              ? '지운 Microsoft 365 그룹을 되살립니다(지운 지 30일 안). 회원·팀·사이트가 돌아오기까지 몇 분~하루 걸릴 수 있습니다.'
              : ask.kind === 'change'
              ? '넣은 그룹·라이선스는 빼고, 뺀 것은 다시 넣고, 바꾼 값은 바꾸기 전 값으로 돌립니다. 지운 계정은 되살립니다.'
              : ask.kind === 'createUser'
                ? '만든 계정을 지웁니다(함께 준 라이선스·그룹도 사라짐). 아래를 체크해야 되돌릴 수 있습니다.'
                : '만든 그룹을 지웁니다. 보안 그룹은 지우면 되살릴 수 없습니다. 아래를 체크해야 되돌릴 수 있습니다.',
            ...(ask.status === 'running' ? ['끝까지 기록되지 않은 작업이라, 결과가 안 적힌 것은 지금 값을 보고 한 것만 되돌립니다.'] : []),
            '그사이 누가 다시 바꾼 값은 덮어쓰지 않습니다.'
          ]}
          okDisabled={ask.kind !== 'change' && ask.kind !== 'deleteGroup' && !delCreated}
          typeCount={ask.rows.length >= 10 ? ask.rows.length : undefined}
          danger={ask.kind !== 'change' && ask.kind !== 'deleteGroup' && delCreated}
          extra={
            ask.kind !== 'change' && ask.kind !== 'deleteGroup' ? (
              <Checkbox label={ask.kind === 'createUser' ? '만든 계정 지우기(30일 안에 되살릴 수 있음)' : '만든 그룹 지우기'} checked={delCreated} onChange={(_, c) => setDelCreated(!!c)} styles={{ root: { marginTop: 8 } }} />
            ) : undefined
          }
          okText="되돌리기"
          onOk={() => undo(ask).catch(() => undefined)}
          onDismiss={() => setAsk(undefined)}
        />
      )}
    </div>
  );
}
