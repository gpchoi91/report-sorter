import * as React from 'react';
import { Checkbox, DefaultButton, Dialog, DialogFooter, DialogType, MessageBar, MessageBarType, PrimaryButton, Spinner } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import {
  IAppConfig,
  IAppData,
  IAppSettings,
  IPerson,
  DEFAULT_CONFIG,
  GUARD_FIELDS_TEXT,
  IRoleRequest,
  RequestAuthor,
  adoptRoles,
  adoptableGuard,
  applyGuard,
  approveRoleRequest,
  discardFileRoles,
  dropRoleRequest,
  guardDiffLines,
  guardSnapshot,
  guardSummary,
  migrationSources,
  onRoleNote,
  requestAuthorChecker,
  requestKey,
  requestResult,
  resaveRoles,
  roleActions,
  roleStatus,
  setSuccessor,
  startGuard
} from '../services/config';
import { IRoleGuard, IRoles, getAt, handoverGuessText, handoverRecorded, rolePaths, setAt } from '../services/adminRecord';
import { RequestRecheckError, guardPendingText } from '../services/roleGuard';
import { adoptConfirmText, requestWhoText, roleGainLose, roleName, successorAskText, unconfirmedKey, unconfirmedPeople } from '../services/roles';
import { featureLabel } from '../services/featureLabels';
import { Graph, friendlyError } from '../services/graph';
import { shortName } from '../services/classify';
import { audit } from '../services/audit';
import { ITeacher, loadTeacherList, mailLabeler, teacherSource } from '../services/teachers';
import { useConfirm } from './Confirm';
import { PersonPicker } from './PersonPicker';

/** 관리 › 담당자·권한 맨 위: 권한 명단 상태와 할 일(AdminView에서 나눔) */
export interface IRolesPanelProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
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
const listAt = (r: IRoles, path: string[]): IPerson[] => (getAt(r, path) as IPerson[]) || [];

/** 명단 칸별 사람(옮기기 확인 화면). doubt = '확인 필요'로 표시할 이름(unconfirmedKey, R2F-8) */
function RoleListView(p: { roles: IRoles; settings: IAppSettings; doubt?: string[] }): React.ReactElement {
  const paths = rolePaths(p.roles);
  if (!paths.length) return <div className={styles.muted}>적힌 명단이 없습니다(기본 관리자만 남습니다).</div>;
  return (
    <ul style={{ margin: '4px 0', paddingLeft: 20 }}>
      {paths.map((path) => {
        const list = listAt(p.roles, path);
        return (
          <li key={path.join('.')}>
            <b>{roleName(path, p.settings)}</b>:{' '}
            {list.length
              ? list.map((x, i) => (
                  <React.Fragment key={i}>
                    {i ? ', ' : ''}
                    {p.doubt && p.doubt.indexOf(unconfirmedKey(path, x)) >= 0 ? (
                      <span className={styles.trWarnText} title="확인된 명단에 없던 이름">
                        ⚠ {x.name}(확인 필요)
                      </span>
                    ) : (
                      x.name
                    )}
                  </React.Fragment>
                ))
              : '없음'}
          </li>
        );
      })}
    </ul>
  );
}

/** 인수인계 요청을 반영하면 명단이 어떻게 되는지(반영과 같은 계산, R3C-7) */
const afterRequest = (roles: IRoles, r: IRoleRequest): IRoles => setAt(roles, r.path, requestResult(roles, r));

/** 인수인계 요청 한 줄(R2F-7). 요청한 분은 설정 파일 버전 기록의 '고친 사람'과 견준 결과를 함께 보인다(R3F-4·R4F-4). 견주기가 끝나기 전에는 반영을 끈다(R4U-1) */
function RequestRow(p: {
  r: IRoleRequest;
  roles: IRoles;
  settings: IAppSettings;
  author?: RequestAuthor;
  checking: boolean;
  busy: boolean;
  onApprove: () => void;
  onDrop: () => void;
}): React.ReactElement {
  const now = listAt(p.roles, p.r.path);
  const next = afterRequest(p.roles, p.r);
  const gl = roleGainLose(p.roles, next, p.settings);
  const inList = now.some((x) => (x.email || '').trim().toLowerCase() === (p.r.byMail || '').toLowerCase());
  const who = requestWhoText(p.r, p.author, p.checking);
  return (
    <li style={{ marginBottom: 6 }}>
      <b>{roleName(p.r.path, p.settings)}</b> — 요청한 분:{' '}
      <span className={who.warn ? styles.trWarnText : undefined}>{who.text}</span>
      {p.r.at ? ` (${p.r.at.slice(0, 10)})` : ''}
      {!inList && <span className={styles.trWarnText}> ⚠ 요청한 분이 지금 이 명단에 없습니다. 확인해 주세요.</span>}
      {who.note && <div className={styles.muted}>{who.note}</div>}
      <div className={styles.muted}>
        지금: {peopleText(now)} → 반영하면: {peopleText(listAt(next, p.r.path))}
        {gl.gain.length ? ` / 새로 들어옴: ${gl.gain.join(', ')}` : ''}
        {gl.lose.length ? ` / 빠짐: ${gl.lose.join(', ')}` : ''}
      </div>
      <DefaultButton text="반영" disabled={p.busy || !who.ready || (!!p.author && p.author.state === 'other')} onClick={p.onApprove} />{' '}
      <DefaultButton text="반영하지 않고 지우기" disabled={p.busy} onClick={p.onDrop} />
    </li>
  );
}

/** 이미 보호 중인 학교에 새로 보호할 칸의 줄 수(guardSummary 끝: 지도 당번 선생님·학교 자료 링크·당번표 링크) */
const GUARD_NEW_LINES = 3;

/**
 * 보호하는 칸의 값과, 견줄 값(기본 관리자가 마지막으로 저장한 설정 파일 버전)보다 넓거나 다른 칸(R3F-5).
 * onlyLinks: 이미 보호 중인 학교에 링크 칸만 새로 보호할 때(나머지는 접어 둠, R4U-10). dropped: 받지 않은 값(R4F-1)
 */
function GuardValues(p: {
  settings: IAppSettings;
  refGuard?: IRoleGuard;
  refLabel?: string;
  loading: boolean;
  onlyLinks?: boolean;
  dropped?: string[];
  /** 견주는 동안 돌림표를 따로 보이지 않음(같은 화면 위쪽 돌림표 하나로, R5U-9) */
  noSpin?: boolean;
  /** 첫 묶음의 설정: 그 묶음과 같은 줄·같은 경고는 빼고 보임(두 번째 묶음은 다른 줄만, R5U-9) */
  except?: IAppSettings;
  /** 메일 → 이름(지도 당번 선생님의 뺀 분, R8U-5) */
  who?: (mail: string) => string;
}): React.ReactElement {
  const diffOf = (x: IAppSettings): string[] => (p.refGuard ? guardDiffLines(x, p.refGuard, featureLabel, p.who) : []);
  const not = (l: string[], drop: string[]): string[] => l.filter((x) => drop.indexOf(x) < 0);
  const diff = p.except ? not(diffOf(p.settings), diffOf(p.except)) : diffOf(p.settings);
  const all = guardSummary(p.settings, featureLabel, p.who);
  const lines = p.except ? not(all, guardSummary(p.except, featureLabel, p.who)) : all;
  // 이미 보호 중인 학교에 새로 보호할 칸: 지도 당번 선생님·학교 자료 링크·당번표 링크(요약의 끝 세 줄)
  const links = lines.slice(-GUARD_NEW_LINES);
  return (
    <>
      <ul style={{ margin: '4px 0', paddingLeft: 20 }}>
        {(p.onlyLinks ? links : lines).map((l) => (
          <li key={l}>{l}</li>
        ))}
      </ul>
      {p.onlyLinks && (
        <details className={styles.muted}>
          <summary>이미 보호 중인 값</summary>
          <ul style={{ margin: '4px 0', paddingLeft: 20 }}>
            {lines.slice(0, -GUARD_NEW_LINES).map((l) => (
              <li key={l}>{l}</li>
            ))}
          </ul>
        </details>
      )}
      {p.dropped && p.dropped.length > 0 && (
        <div className={styles.trWarnText}>⚠ 권한 명단 파일에 적혀 있었지만 받지 않은 값(지금 설정보다 넓거나 확인된 링크와 다름): {p.dropped.join(' / ')}</div>
      )}
      {p.except && !lines.length && <div className={styles.muted}>위 &apos;함께 보호를 시작할 값&apos;과 같습니다.</div>}
      {p.except && lines.length > 0 && <div className={styles.muted}>(나머지는 위 &apos;함께 보호를 시작할 값&apos;과 같음)</div>}
      {p.loading && !p.noSpin && <Spinner label="기본 관리자가 저장한 값과 견주는 중…" />}
      {!p.loading && !p.refGuard && !p.except && <div className={styles.muted}>견줄 기본 관리자 저장본이 없어 다른 값을 표시하지 못했습니다. 위 값을 한 줄씩 확인해 주세요.</div>}
      {diff.length > 0 && (
        <div className={styles.trWarnText}>
          ⚠ {p.refLabel || '기본 관리자가 마지막으로 저장한 설정'}과 다른 값(누가 바꿨는지 확인되지 않음): {diff.join(' / ')}
        </div>
      )}
    </>
  );
}

/**
 * 넘기기는 끝났는데 앞 기본 관리자를 알 수 없을 때(다음 기본 관리자를 예전 앱 버전에서 정함, R6C-3) 주의 막대 글(R8U-7).
 * '명단 다시 저장'으로는 이 기록이 생기지 않지만, 명단이 오래되었다는 다른 막대의 '명단 다시 저장'은 따로 해야 함을 함께 말한다.
 * guessWho(권한 명단 파일의 지난 버전으로 짐작한 앞 기본 관리자, '이름(메일)')가 있으면 막대 하나로 합친 글(R9U-6·R9C-4):
 * 위아래 두 막대가 서로 다른 말을 하고, '넘기기 기록 지우기'를 먼저 누르면 짐작한 분을 적을 기회가 사라지던 것을 막는다
 */
export function handoverUnknownText(name: string, guessWho?: string): string {
  if (guessWho)
    return (
      `넘기기를 마쳤습니다(지금 기본 관리자: ${name}). 앞 기본 관리자를 기록으로 확인할 수 없어, 권한 명단 파일의 지난 버전으로 짐작한 분이 있습니다: ${guessWho}. ` +
      "이분이 다음 기본 관리자를 정한 분이 맞으면 '앞 기본 관리자로 적기'를 눌러 주세요(명단을 다시 저장하며 넘기기 기록이 남아, 넘기기 전에 남긴 연수증 '확인'도 그대로 인정됩니다). " +
      "모르거나 다른 분이면 누르지 말고, 연수증에 '다시 확인 필요'가 보이면 그 연수 담당자가 한 번 더 확인해 주세요. " +
      "'넘기기 기록 지우기'를 누르면 이 안내와 짐작한 분이 함께 사라져 앞 기본 관리자를 더는 적을 수 없습니다."
    );
  return (
    `넘기기를 마쳤습니다(지금 기본 관리자: ${name}). 다만 다음 기본 관리자를 예전 앱 버전에서 정해, 앞 기본 관리자가 누구인지 앱이 알 수 없습니다. ` +
    "넘기기 전에 남긴 연수증 '확인'이 '다시 확인 필요'로 보이면 그 연수 담당자가 한 번 더 확인해 주세요. " +
    "(이 넘기기 기록은 '명단 다시 저장'으로도 생기지 않습니다. 위에 '명단 다시 저장' 안내가 따로 보이면 그것은 그대로 해 주세요.) " +
    "'넘기기 기록 지우기'로 이 안내를 닫을 수 있습니다."
  );
}

/**
 * 지도 당번 선생님에서 뺀 분(메일만 적힘)을 이름으로 보이기(R8U-5). 담임 명단·설정의 사람으로 먼저 찾고,
 * 뺀 분이 있을 때만 앱이 쓰는 선생님 목록(잠시 기억해 둔 것)을 읽어 더한다. 같은 이름이 둘 이상이면 '이름(메일)', 모르면 메일
 */
function useMailNames(props: IRolesPanelProps, guards: (IRoleGuard | undefined)[]): (mail: string) => string {
  const needed = guards.some((g) => !!g && !!g.dutyPool && Object.keys(g.dutyPool).some((k) => (g.dutyPool![k].exclude || []).length > 0));
  const [teachers, setTeachers] = React.useState<ITeacher[]>([]);
  React.useEffect(() => {
    if (!needed || !props.graph.canAskScopes) return undefined;
    let live = true;
    loadTeacherList(props.graph, teacherSource(props.config, props.data.settings, DEFAULT_CONFIG.teacherGroupMail), props.data.me.userPrincipalName || props.data.me.mail || '')
      .then((t) => {
        if (live) setTeachers(t);
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [needed]);
  return React.useMemo(() => {
    const s = props.data.settings || {};
    const people: { name?: string; email?: string; upn?: string }[] = [];
    teachers.forEach((t) => people.push({ name: t.name, email: t.email, upn: t.upn }));
    (props.data.homerooms || []).forEach((h) => people.push({ name: h.teacherName, email: h.teacherEmail }));
    (Array.isArray(s.deptGroups) ? s.deptGroups : []).forEach((d) => (d && Array.isArray(d.people) ? d.people : []).forEach((x) => x && people.push({ name: x.name, email: x.email })));
    (Array.isArray(s.homonyms) ? s.homonyms : []).forEach((h) => h && people.push({ name: h.name, email: h.email }));
    return mailLabeler(people);
  }, [teachers, props.data.settings, props.data.homerooms]);
}

/**
 * 관리자·담당자 명단 보호(권한 명단) 상태와 할 일(N-1·R1F-1·R1F-12·R1F-13, R2F-6·7·8·12·14, R2U-1·2·3).
 *  - 아직 옮기기 전·파일 없어짐·믿을 수 없음: 기본 관리자가 명단을 보고(확인되지 않은 이름은 빨갛게) '명단 옮기기 확인'
 *  - 관리자가 아닌 분이 고친 흔적: '명단 다시 저장'
 *  - 담당자 인수인계 요청: 반영·지우기
 *  - 다음 기본 관리자 정하기·인수 확인, 넓히는 칸 보호 시작
 *  - 설정 파일 명단이 권한 명단과 다름(옛 버전 화면·직접 고침): '설정 파일 명단 반영' 또는 '설정 파일 쪽 명단 버리기'
 */
export function RolesPanel(props: IRolesPanelProps): React.ReactElement {
  const [, setTick] = React.useState(0);
  React.useEffect(() => onRoleNote(() => setTick((n) => n + 1)), []);
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [pickSucc, setPickSucc] = React.useState(false);
  const [sources, setSources] = React.useState<{ label: string; roles: IRoles; guard?: IRoleGuard }[] | undefined>();
  const [authors, setAuthors] = React.useState<{ [id: string]: RequestAuthor }>({});
  const [checking, setChecking] = React.useState(false);
  /** 다음 기본 관리자 지정 지우기 창(R4U-22: 관리자에서도 뺄지는 같은 창의 체크 칸) */
  const [clearAsk, setClearAsk] = React.useState(false);
  const [clearDrop, setClearDrop] = React.useState(false);
  const [ask, askEl] = useConfirm();
  const st = roleStatus();
  const act = roleActions(props.data.me);
  const who = useMailNames(props, [props.data.settings ? guardSnapshot(props.data.settings) : undefined, st.latest && st.latest.guard].concat((sources || []).map((x) => x.guard)));
  // 옮기기(확인된 명단과 견주기)와 보호 시작(기본 관리자가 저장한 값과 견주기)에 쓴다
  const needSources = ((st.kind === 'absent' || st.kind === 'untrusted') && act.adopt) || act.guard;
  // 확인 결과는 요청 번호와 내용으로 기억한다(R5C-1): 같은 번호라도 내용이 바뀐 요청은 다시 확인하고 그동안 반영 단추를 끈다
  const reqKey = act.approve ? st.requests.map(requestKey).join('\n') : '';
  React.useEffect(() => {
    if (!reqKey) return;
    let live = true;
    // 요청한 분을 설정 파일 버전 기록과 견준다: 모든 요청을 하나씩, 버전 목록·내용은 한 번만 읽어 나눠 쓴다(R4C-4·R4U-1).
    // 확인이 끝나기 전에는 그 요청의 반영 단추가 꺼져 있다. 실패는 '확인하지 못함'(unknown)으로 끝난다
    const check = requestAuthorChecker(props.graph, props.data);
    setChecking(true);
    const done = (): void => {
      if (live) setChecking(false);
    };
    (async () => {
      for (const r of st.requests) {
        if (!live) return;
        const k = requestKey(r);
        if (authors[k]) continue;
        const a = await check(r);
        if (live) setAuthors((m) => ({ ...m, [k]: a }));
      }
    })().then(done, done);
    return () => {
      live = false;
    };
  }, [reqKey]);
  React.useEffect(() => {
    if (!needSources || sources) return;
    let live = true;
    migrationSources(props.graph, props.data)
      .then((s) => {
        if (live) setSources(s);
      })
      .catch(() => {
        if (live) setSources([]);
      });
    return () => {
      live = false;
    };
  }, [needSources]);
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
  // 견줄 확인된 명단이 하나도 없으면 이름마다 표시하지 않는다(모두 빨갛게 되어 경보처럼 보임, R3U-7)
  const doubtOf = (roles: IRoles): string[] | undefined =>
    sources && sources.length
      ? unconfirmedPeople(
          roles,
          sources.map((x) => x.roles)
        )
      : undefined;
  const ref = sources ? sources.filter((x) => !!x.guard)[0] : undefined;
  const trusted = (sources || []).filter((x) => !!x.guard).map((x) => x.guard!);
  /**
   * 함께 보호를 시작할 값(R3F-5·R4F-1): 지금 설정 값. 믿지 못한 권한 명단 파일 내용으로 다시 만들 때는 그 파일 보호값 가운데
   * 설정보다 좁은 값·확인된 링크와 같은 링크만 받는다(adoptRoles와 같은 계산). shown = 그 값을 끼운 설정(화면 표시용)
   */
  const guardFor = (fileGuard?: IRoleGuard): { shown: IAppSettings; dropped: string[] } => {
    const a = adoptableGuard(props.data.settings, fileGuard, trusted, featureLabel, who);
    return { shown: fileGuard ? applyGuard(props.data.settings, a.guard) : props.data.settings, dropped: a.dropped };
  };
  /** 옮기기 확인 글: 명단 + 위에 보인 보호값으로 시작한다는 말과 견줄 값보다 넓은 칸·받지 않은 값만(R4U-10 ③: 값은 화면에 이미 보임) */
  const adopt = async (roles: IRoles, what: string, fileGuard?: IRoleGuard): Promise<void> => {
    const doubt = doubtOf(roles) || [];
    const g = guardFor(fileGuard);
    const diff = ref && ref.guard ? guardDiffLines(g.shown, ref.guard, featureLabel, who) : [];
    const ok = await ask(
      [
        what,
        doubt.length ? `확인 필요로 표시된 이름이 ${doubt.length}개 있습니다. 모르는 분이면 옮긴 뒤 바로 빼 주세요.` : '',
        '옮긴 뒤에는 이 명단에 든 관리자·담당자만 권한이 있고, 설정 파일에 적힌 명단은 믿지 않습니다.',
        `${GUARD_FIELDS_TEXT}도 ${fileGuard ? "'이 내용으로 다시 만들 때 보호를 시작할 값'" : "'함께 보호를 시작할 값'"}으로 보호를 시작합니다.`,
        ...(diff.length ? [`⚠ ${ref!.label}과 다른 값(누가 바꿨는지 확인되지 않음). 모르는 값이면 옮기지 말고 그 설정부터 고쳐 주세요:`, ...diff.map((l) => `• ${l}`)] : []),
        ...(g.dropped.length ? ['권한 명단 파일에 적혀 있었지만 받지 않는 값:', ...g.dropped.map((l) => `• ${l}`)] : [])
      ]
        .filter(Boolean)
        .join('\n'),
      '명단 옮기기 확인',
      { cancelText: '옮기지 않기' }
    );
    if (!ok) return;
    await run(() => adoptRoles(props.graph, props.data, roles, by, fileGuard ? { fileGuard, trusted } : {}), '관리자·담당자 명단을 권한 명단으로 옮겼습니다');
  };
  const body: React.ReactNode[] = [];
  /** 짐작한 앞 기본 관리자를 '이름(메일)'로(명단에 이름이 없으면 메일) */
  const guessLabel = (mail: string): string => {
    const p = (st.kind === 'record' ? st.roles.admins || [] : []).filter((x) => String(x.email || '').toLowerCase() === mail)[0];
    return p && p.name ? `${p.name}(${mail})` : mail;
  };
  /** 짐작한 분을 앞 기본 관리자로 적고 권한 명단을 다시 저장(R8C-2) */
  const writeGuess = (mail: string): Promise<void> =>
    run(() => resaveRoles(props.graph, props.data, { confirmSetBy: mail }), '앞 기본 관리자를 적고 권한 명단을 다시 저장했습니다');
  /** 짐작한 분을 넘기기 막대에 합쳐 보였는가(R9U-6) */
  let guessShown = false;
  let clearRun: ((drop: boolean) => Promise<void>) | undefined;
  let clearInfo: { name: string; email: string; done: boolean; unknown?: boolean } | undefined;
  if (st.kind === 'absent' || st.kind === 'untrusted') {
    const why =
      st.kind === 'untrusted'
        ? '권한 명단 파일에 기본 관리자가 저장한 버전이 없어(관리자가 아닌 분이 새로 만들었거나 기본 관리자 계정이 바뀜) 이 파일은 믿지 않습니다.'
        : st.since
          ? "권한 명단 파일이 없어졌습니다(지워졌거나 이름·위치가 바뀜). 지워졌으면 새로 만들기 전에 SharePoint 사이트 휴지통에서 '권한 명단.json'을 복원해 주세요(버전 기록이 함께 돌아와 명단이 그대로 이어집니다)."
          : '관리자·담당자 명단 보호를 아직 시작하지 않았습니다.';
    body.push(
      <MessageBar key="state" messageBarType={MessageBarType.warning} isMultiline>
        {why} 지금은 {st.fromCache ? '이 기기에서 마지막으로 확인한 명단과 ' : ''}기본 관리자({origin})만 믿고, 다른 관리자·담당자 권한은 멈춰 있습니다.
        {act.adopt ? ' 아래 명단이 맞는지 확인한 뒤 옮겨 주세요.' : ` 기본 관리자(${origin})가 이 화면에서 명단을 확인하고 옮겨야 돌아옵니다.`}
      </MessageBar>
    );
    if (act.adopt) {
      const fileDoubt = doubtOf(st.fileRoles);
      body.push(
        <div key="file" style={{ margin: '8px 0' }}>
          <b>설정 파일에 적힌 명단</b>(모든 선생님이 고칠 수 있는 파일입니다)
          {!sources && <Spinner label="확인된 명단과 견주는 중…" />}
          {sources && (
            <div className={styles.muted}>
              {sources.length
                ? `⚠ 표시는 확인된 명단(${sources.map((x) => x.label).join(', ')})에 없던 이름입니다. 모르는 분이면 옮긴 뒤 바로 빼 주세요.`
                : '견줄 확인된 명단(기본 관리자가 저장한 설정 파일 버전, 이 기기의 기억)이 없어 이름마다 표시하지 못했습니다. 모든 이름을 한 분씩 확인해 주세요.'}
            </div>
          )}
          <RoleListView roles={st.fileRoles} settings={props.data.settings} doubt={fileDoubt} />
          <div style={{ margin: '6px 0' }}>
            <b>함께 보호를 시작할 값</b>({GUARD_FIELDS_TEXT})
            <GuardValues settings={props.data.settings} refGuard={ref && ref.guard} refLabel={ref && ref.label} loading={!sources} noSpin who={who} />
          </div>
          <PrimaryButton text="명단 옮기기 확인" disabled={busy || !sources} onClick={() => adopt(st.fileRoles, '설정 파일에 적힌 관리자·담당자 명단을 권한 명단으로 옮길까요?')} />
        </div>
      );
      if (st.fromCache)
        body.push(
          <div key="cache" style={{ margin: '8px 0' }}>
            <b>이 기기에서 마지막으로 확인한 명단</b>
            <RoleListView roles={st.roles} settings={props.data.settings} />
            <DefaultButton text="이 명단으로 다시 만들기" disabled={busy || !sources} onClick={() => adopt(st.roles, '이 기기에서 마지막으로 확인한 명단으로 권한 명단을 다시 만들까요?')} />
          </div>
        );
      const latest = st.latest;
      if (latest) {
        const lg = guardFor(latest.guard);
        const succMail = latest.successor ? String(latest.successor.email || '').toLowerCase() : '';
        const named = !!succMail && st.origin.some((o) => String(o.email || '').toLowerCase() === succMail);
        body.push(
          <div key="latest" style={{ margin: '8px 0' }}>
            <b>권한 명단 파일의 지금 내용</b>
            {named
              ? '(이전 기본 관리자가 선생님을 다음 기본 관리자로 정해 둔 명단입니다. 그 뒤 누가 고쳤는지는 확인하지 못했으니 이름을 꼭 확인해 주세요)'
              : '(누가 고쳤는지 확인하지 못한 내용입니다. 이름을 꼭 확인해 주세요)'}
            <RoleListView roles={latest.roles} settings={props.data.settings} doubt={doubtOf(latest.roles)} />
            {latest.guard && (
              <div style={{ margin: '6px 0' }}>
                <b>이 내용으로 다시 만들 때 보호를 시작할 값</b>(파일에 적힌 값 가운데 지금 설정보다 좁은 값과 확인된 링크만 받습니다)
                <GuardValues
                  settings={lg.shown}
                  refGuard={ref && ref.guard}
                  refLabel={ref && ref.label}
                  loading={!sources}
                  dropped={lg.dropped}
                  noSpin
                  except={props.data.settings}
                  who={who}
                />
              </div>
            )}
            <DefaultButton
              text="이 내용으로 다시 만들기"
              disabled={busy || !sources}
              onClick={() => adopt(latest.roles, '권한 명단 파일의 지금 내용으로 권한 명단을 다시 만들까요?', latest.guard)}
            />
          </div>
        );
      }
    }
  } else if (st.kind === 'error') {
    body.push(
      <MessageBar key="state" messageBarType={MessageBarType.warning} isMultiline>
        권한 명단을 읽지 못해 {st.fromCache ? '이 기기에서 마지막으로 확인한 명단' : `기본 관리자(${origin})만`}으로 열었습니다. 그동안 관리자·담당자 명단은 바꿀 수 없습니다. 잠시 뒤 앱을 다시 열어 주세요. ({st.why})
      </MessageBar>
    );
  } else {
    const succMail0 = st.successor ? String(st.successor.email || '').toLowerCase() : '';
    // 넘기기가 끝났는데(앱 구성의 기본 관리자 = 다음 기본 관리자) 아직 새 기본 관리자가 명단을 다시 저장하지 않음: 그 안내의 단추 하나만 보인다(R5U-5)
    const succResave = act.successor && !!succMail0 && st.origin.some((o) => String(o.email || '').toLowerCase() === succMail0) && !handoverRecorded(st.handover) && !(st.handover && st.handover.unknown);
    if (st.originStale && act.resave && !st.tampered && !succResave)
      body.push(
        <MessageBar
          key="stale"
          messageBarType={MessageBarType.warning}
          isMultiline
          actions={<DefaultButton text="명단 다시 저장" disabled={busy} onClick={() => run(() => resaveRoles(props.graph, props.data), '권한 명단을 다시 저장했습니다')} />}
        >
          권한 명단을 기본 관리자가 저장한 지 오래되었습니다. 오래된 저장 기록이 지워지면 다른 관리자·담당자 권한이 멈출 수 있습니다. 아래 명단이 맞으면 &apos;명단 다시 저장&apos;을 눌러 주세요(학기마다 한 번).
        </MessageBar>
      );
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
    if (st.versioningOff && act.approve)
      body.push(
        <MessageBar key="ver" messageBarType={MessageBarType.warning} isMultiline>
          앱 설정 폴더가 있는 문서 라이브러리의 버전 기록이 꺼져 있어, 지금은 기본 관리자({origin})만 관리자·담당자 명단을 바꿀 수 있습니다. 사이트 소유자가 라이브러리 설정 › 버전 관리 설정에서 &apos;주 버전 만들기&apos;를 켜 주세요.
        </MessageBar>
      );
    if (act.takeOver)
      body.push(
        <MessageBar
          key="take"
          messageBarType={MessageBarType.info}
          isMultiline
          actions={<PrimaryButton text="기본 관리자 인수 확인" disabled={busy} onClick={() => run(() => resaveRoles(props.graph, props.data), '기본 관리자 인수를 확인했습니다')} />}
        >
          선생님이 다음 기본 관리자로 정해졌습니다. &apos;기본 관리자 인수 확인&apos;을 누르면 선생님 이름으로 권한 명단이 한 번 저장됩니다. 그다음 앱을 관리하는 개발 담당에게 &apos;기본 관리자를 내 계정으로 바꿔 다시 배포해 달라&apos;고 알려 주세요(순서는 ⚙️ 관리 › 새 학년도 체크리스트 › 인수인계 문서(Word)에 있습니다).
        </MessageBar>
      );
    if (st.requests.length && act.approve)
      body.push(
        <div key="req" style={{ margin: '8px 0' }}>
          <MessageBar messageBarType={st.requestsMany ? MessageBarType.warning : MessageBarType.info} isMultiline>
            담당자 인수인계 요청이 {st.requests.length}건 있습니다. 요청한 분과 바뀌는 이름을 보고, 요청한 분께 한 번 확인한 뒤 반영해 주세요.
            {st.requestsMany ? ' 요청이 많아 더 쌓이면 오래된 요청부터 지워집니다. 먼저 처리해 주세요.' : ''}
          </MessageBar>
          <details className={styles.muted}>
            <summary>왜 요청으로 남나요?</summary>
            담당자는 권한 명단 파일을 고칠 수 없어(지우거나 누가 고쳤는지 속이지 못하게) 요청으로 남깁니다. 요청은 누구나 고칠 수 있는 설정 파일에 있어,
            앱이 설정 파일 버전 기록의 &apos;고친 사람&apos;과 견준 결과를 함께 보입니다. 이 기록도 꾸밀 수 있어 틀릴 수 있습니다.
          </details>
          <ul style={{ margin: '4px 0', paddingLeft: 20 }}>
            {st.requests.map((r) => (
              <RequestRow
                key={r.id}
                r={r}
                roles={st.roles}
                settings={props.data.settings}
                author={authors[requestKey(r)]}
                checking={checking}
                busy={busy}
                onApprove={async () => {
                  const gl = roleGainLose(st.roles, afterRequest(st.roles, r), props.data.settings);
                  const a = authors[requestKey(r)];
                  const text = [
                    `${roleName(r.path, props.data.settings)} 명단을 요청대로 바꿀까요?`,
                    `• 새로 권한을 얻는 분: ${gl.gain.join(', ') || '없음'}`,
                    `• 권한이 빠지는 분: ${gl.lose.join(', ') || '없음'}`,
                    a && a.state === 'ok'
                      ? `고친 사람 기록으로는 ${r.by || r.byMail} 선생님이 남긴 요청이지만 틀릴 수 있습니다. 요청한 분께 확인하셨을 때 반영해 주세요.`
                      : `⚠ 누가 남긴 요청인지 확인하지 못했습니다. ${r.by || r.byMail} 선생님께 직접 확인하셨을 때만 반영해 주세요.`
                  ].join('\n');
                  if (!(await ask(text, '이대로 반영', { cancelText: '그대로 두기' }))) return;
                  // 반영 직전에 지금 파일의 요청 내용과 고친 사람 기록을 한 번 더 본다(R5C-1)
                  await run(async () => {
                    try {
                      return await approveRoleRequest(props.graph, props.data, r.id, by, { key: requestKey(r), state: a ? a.state : 'unknown' });
                    } catch (e) {
                      // 거절되면 줄도 새 확인 결과로 바꾸고 '반영'을 끈다(R6U-2: 다른 분이 고쳤거나 내용이 바뀜)
                      const au = e instanceof RequestRecheckError ? e.author : undefined;
                      if (au) setAuthors((m) => ({ ...m, [requestKey(r)]: au }));
                      throw e;
                    }
                  }, '인수인계 요청을 반영했습니다');
                }}
                onDrop={async () => {
                  if (!(await ask('이 인수인계 요청을 반영하지 않고 지울까요? 요청한 분께는 따로 알려 주세요.', '지우기', { cancelText: '그대로 두기' }))) return;
                  await run(() => dropRoleRequest(props.graph, props.data, r.id), '인수인계 요청을 지웠습니다');
                }}
              />
            ))}
          </ul>
        </div>
      );
    if (act.guard)
      body.push(
        <div key="guard" style={{ margin: '8px 0' }}>
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            {guardPendingText(st.guard)} 아래 값이 맞으면 &apos;지금 값으로 보호 시작&apos;을 {st.guarded ? '한 번 더 ' : ''}눌러 주세요. 그 뒤로는 관리자가 앱에서 바꾼 값만 쓰고, 설정 파일을 직접 고쳐
            넓히거나 바꾼 값은 무시합니다.
          </MessageBar>
          <GuardValues settings={props.data.settings} refGuard={ref && ref.guard} refLabel={ref && ref.label} loading={!sources} onlyLinks={st.guarded} who={who} />
          <DefaultButton text="지금 값으로 보호 시작" disabled={busy} onClick={() => run(() => startGuard(props.graph, props.data), `${GUARD_FIELDS_TEXT} 보호를 시작했습니다`)} />
        </div>
      );
    if (act.successor) {
      const succ = st.successor;
      const succMail = succ ? String(succ.email || '').toLowerCase() : '';
      // 앱 구성의 기본 관리자를 이미 이 계정으로 바꿔 배포함(넘기기 끝)
      const done = !!succMail && st.origin.some((o) => String(o.email || '').toLowerCase() === succMail);
      const clear = (): void => {
        setClearDrop(false);
        setClearAsk(true);
      };
      clearRun = async (drop: boolean): Promise<void> => {
        setClearAsk(false);
        if (!succ) return;
        await run(
          () => setSuccessor(props.graph, props.data, undefined, { dropAdmin: !done && drop }),
          done ? '넘기기 기록을 지웠습니다' : drop ? '다음 기본 관리자 지정을 지우고 관리자 명단에서도 뺐습니다' : '다음 기본 관리자 지정을 지웠습니다(관리자 명단에는 남아 있습니다)'
        );
      };
      clearInfo = succ ? { name: succ.name, email: succ.email || '', done, unknown: !!(st.handover && st.handover.unknown) } : undefined;
      // 앞 기본 관리자를 알 수 없음: 흐린 줄이 아니라 주의 막대로(R8U-7). 위에 따로 보일 수 있는 '명단 다시 저장' 막대가 소용없게 읽히지 않게 말한다.
      // 지난 버전으로 짐작한 분(guess)이 있으면 이 막대 하나에 합치고 '앞 기본 관리자로 적기'를 주 단추로 앞에 둔다(R9U-6·R9C-4)
      if (succ && done && !handoverRecorded(st.handover) && st.handover && st.handover.unknown) {
        const g = act.successor ? st.handover.guess : undefined;
        guessShown = !!g;
        body.push(
          <MessageBar
            key="succ"
            messageBarType={MessageBarType.warning}
            isMultiline
            styles={{ root: { margin: '8px 0' }, text: { wordBreak: 'keep-all' } }}
            actions={
              <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
                {g && <PrimaryButton text="앞 기본 관리자로 적기" disabled={busy} onClick={() => writeGuess(g)} />}
                <DefaultButton text="넘기기 기록 지우기" disabled={busy} onClick={clear} />
              </div>
            }
          >
            {handoverUnknownText(succ.name, g ? guessLabel(g) : undefined)}
          </MessageBar>
        );
      } else
        body.push(
          <div key="succ" style={{ margin: '8px 0' }} className={styles.muted}>
            {succ && done && handoverRecorded(st.handover) ? (
              <>
                {`넘기기를 마쳤습니다(지금 기본 관리자: ${succ.name}, 명단 다시 저장 완료). '넘기기 기록 지우기'로 이 안내를 닫을 수 있습니다.`}{' '}
                <DefaultButton text="넘기기 기록 지우기" disabled={busy} onClick={clear} />
              </>
            ) : succ && done ? (
              <>
                기본 관리자 넘기기가 끝났습니다(지금 기본 관리자: {succ.name}). 아래 명단이 맞으면 &apos;명단 다시 저장&apos;을 눌러 주세요. 누르면 앞 기본 관리자와 넘긴 날이 권한 명단에
                남아, 넘기기 전에 남긴 연수증 &apos;확인&apos;도 그대로 인정됩니다. 앞 기본 관리자가 관리자로 더 필요 없으면 그다음에 관리자 명단에서 빼 주세요.{' '}
                <PrimaryButton text="명단 다시 저장" disabled={busy} onClick={() => run(() => resaveRoles(props.graph, props.data), '권한 명단을 다시 저장했습니다')} />
              </>
            ) : succ ? (
              <>
                다음 기본 관리자: <b>{succ.name}</b>({succ.email}) —{' '}
                {st.successorSaved
                  ? "인수 확인을 마쳤습니다. 이제 개발 담당에게 기본 관리자를 이 계정으로 바꿔 다시 배포해 달라고 해 주세요. 배포 뒤 새 기본 관리자가 담당자·권한 맨 위에서 명단을 확인하고 '명단 다시 저장'을 누릅니다."
                  : "아직 인수 확인 전입니다(지정한 뒤에 그분이 저장한 기록이 없음). 그분이 앱에서 '기본 관리자 인수 확인'을 누른 뒤에 개발 담당에게 배포를 부탁해 주세요."}{' '}
                <DefaultButton text="지정 지우기" disabled={busy} onClick={clear} />
              </>
            ) : (
              <>
                기본 관리자를 넘길 때는 먼저 다음 기본 관리자를 정하고, 그분이 인수 확인을 한 뒤에 개발 담당이 기본 관리자를 바꿔 다시 배포해야 권한이 멈추지 않습니다.{' '}
                <DefaultButton text="다음 기본 관리자 정하기" disabled={busy} onClick={() => setPickSucc(true)} />
              </>
            )}
          </div>
        );
    }
    // 앞 기본 관리자를 지난 버전 내용으로만 짐작한 분: 저절로 적지 않고 기본 관리자가 확인해 적는다(R8C-2).
    // 위 넘기기 막대에 이미 합쳐 보였으면 따로 그리지 않는다(R9U-6)
    const guess = act.successor && st.successor && st.handover && st.handover.unknown ? st.handover.guess : undefined;
    if (guess && !guessShown) {
      body.push(
        <MessageBar
          key="succGuess"
          messageBarType={MessageBarType.warning}
          isMultiline
          styles={{ root: { margin: '8px 0' }, text: { wordBreak: 'keep-all' } }}
          actions={<PrimaryButton text="앞 기본 관리자로 적기" disabled={busy} onClick={() => writeGuess(guess)} />}
        >
          {handoverGuessText(guessLabel(guess))}
        </MessageBar>
      );
    }
    if (st.orphans.length && act.approve)
      body.push(
        <div key="orph" className={styles.muted} style={{ margin: '8px 0' }}>
          설정에 없는 부서의 명단(부서를 지웠거나 설정 파일에서 빠져 화면에 보이지 않고 쓰이지 않음):{' '}
          {st.orphans.map((d) => `${roleName(d.path, props.data.settings)} ${peopleText(d.a)}`).join(' / ')}
        </div>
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
              if (!(await ask(adoptConfirmText(st.roles, st.fileRoles, props.data.settings), '이대로 반영', { cancelText: '그대로 두기' }))) return;
              await run(() => adoptRoles(props.graph, props.data, st.fileRoles, by), '설정 파일 명단을 권한 명단에 반영했습니다');
            }}
          />{' '}
          <DefaultButton
            text="설정 파일 쪽 명단 버리기"
            disabled={busy || !act.discard}
            onClick={async () => {
              const ok = await ask(
                '설정 파일에 적힌 다른 명단(위 목록)을 버리고, 지금 권한 명단으로 다시 적습니다. 옛 버전 화면에서 바꾼 내용이면 다시 넣어야 합니다. 버릴까요?',
                '버리기',
                { cancelText: '그대로 두기' }
              );
              if (!ok) return;
              await run(() => discardFileRoles(props.graph, props.data), '설정 파일 명단을 권한 명단으로 다시 적었습니다');
            }}
          />
        </div>
      );
  }
  if (!body.length && !msg) return <></>;
  return (
    <div style={{ marginBottom: 12 }}>
      {askEl}
      {body}
      {pickSucc && (
        <PersonPicker
          graph={props.graph}
          data={props.data}
          config={props.config}
          title="다음 기본 관리자 정하기"
          subText="한 분을 고릅니다. 고른 분은 관리자 명단에도 들어갑니다. 그분이 앱에서 '기본 관리자 인수 확인'을 누른 뒤에 개발 담당에게 기본 관리자를 바꿔 다시 배포해 달라고 해 주세요."
          initial={[]}
          minCount={1}
          single
          showEmail
          onSave={async (list: IPerson[]) => {
            setPickSucc(false);
            const p = list[0];
            if (!p) return;
            if (!(await ask(successorAskText(p), '정하기', { cancelText: '그대로 두기' }))) return;
            await run(() => setSuccessor(props.graph, props.data, p), '다음 기본 관리자를 정했습니다');
          }}
          onDismiss={() => setPickSucc(false)}
        />
      )}
      {clearAsk && clearInfo && clearRun && (
        <Dialog
          hidden={false}
          onDismiss={() => setClearAsk(false)}
          dialogContentProps={{ type: DialogType.normal, title: clearInfo.done ? '넘기기 기록 지우기' : '다음 기본 관리자 지정 지우기' }}
          modalProps={{ isBlocking: true }}
        >
          {clearInfo.done ? (
            <div>
              넘기기가 끝나 지워도 권한은 달라지지 않습니다.{' '}
              {clearInfo.unknown ? '' : '앞 기본 관리자와 넘긴 날은 권한 명단에 그대로 남고, '}담당자·권한 맨 위의 넘기기 안내만 사라집니다. 앞 기본 관리자가 관리자 명단에 남아
              있다면 더 필요 없을 때 따로 빼 주세요. 지울까요?
            </div>
          ) : (
            <>
              <div>
                다음 기본 관리자 지정({clearInfo.name})을 지울까요? 지우면 그분은 &apos;기본 관리자 인수 확인&apos;을 할 수 없습니다.
              </div>
              <Checkbox styles={{ root: { marginTop: 10 } }} label="관리자 명단에서도 빼기" checked={clearDrop} onChange={(_, v) => setClearDrop(!!v)} />
              <div className={styles.muted} style={{ marginLeft: 28 }}>
                {clearInfo.name}({clearInfo.email}). 잘못 고른 분이면 체크하고, 관리자로 계속 둘 분이면 그대로 두세요.
              </div>
            </>
          )}
          <DialogFooter>
            <PrimaryButton text={clearInfo.done ? '기록 지우기' : '지정 지우기'} onClick={() => clearRun!(clearDrop)} />
            <DefaultButton text="그대로 두기" onClick={() => setClearAsk(false)} />
          </DialogFooter>
        </Dialog>
      )}
      {busy && <Spinner label="명단을 저장하는 중…" />}
      <SaveMsg msg={msg} />
    </div>
  );
}
