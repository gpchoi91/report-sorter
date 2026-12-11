import * as React from 'react';
import { Checkbox, ChoiceGroup, DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { Graph, friendlyError } from '../services/graph';
import { IAppData } from '../services/config';
import { audit } from '../services/audit';
import { currentSchoolYear } from '../services/classify';
import { EnrollmentStore, isNoYearSheet } from '../services/enrollment';
import { loadPrimaryPassword, savePrimaryPassword } from '../services/primaryPassword';
import { classOfGroupName, skuName } from '../services/studentAccounts';
import { checkPassword } from '../services/classPassword';
import {
  ICApplyResult,
  ICGroup,
  ICRun,
  ICUser,
  INewUser,
  INewUserOpts,
  createCenterUsers,
  ensureCenterScopes,
  exchangeMemberScript,
  groupBlockReason,
  isMailOnlyGroup,
  loadGroupUserIds,
  newUserProblems
} from '../services/m365Center';
import {
  DELETE_WAIT_DAYS,
  EA_ACTION_TEXT,
  EaAction,
  IEaItem,
  IEaRow,
  IRosterCheck,
  classGroup,
  directSkus,
  enrollInIds,
  enrollKeys,
  enrollTodo,
  isClassMail,
  rosterCheck,
  rosterKey,
  studentDomain,
  studentNameFormat,
  studentPrefix,
  studentSku
} from '../services/enrollAccounts';
import { ConfirmRun, PasswordDialog, ScriptBox, Upn } from './M365Parts';
import { IChangePreset, ITabProps, ResultBox } from './M365CenterView';

type Prefill = Omit<IChangePreset, 'n'>;

const PREP_TEXT: Record<EaAction, string> = {
  create: '만들기',
  unblock: '로그인 풀기',
  block: '로그인 막기·라이선스 회수',
  hold: '로그인 막기',
  delete: '계정 삭제',
  wait: '',
  check: ''
};

interface IProps extends ITabProps {
  graph: Graph;
  app: IAppData;
  runs: ICRun[];
  enrollLink?: string;
  /** 관리자·담당자 메일(대표 비밀번호 폴더 권한) */
  allowed: string[];
  onPrefill: (x: Prefill) => void;
}

interface IEdit {
  local?: string;
  display?: string;
  groupId?: string;
}

/** 🔄 학적변동 계정(1.89.0): 학적변동 기록과 학교 계정을 견주어 만들기·막기·삭제할 계정을 채워 준다 */
export function EnrollTab(p: IProps): React.ReactElement {
  const { data, app, graph } = p;
  const year = currentSchoolYear();
  const [rows, setRows] = React.useState<IEaRow[] | undefined>();
  const [rowsErr, setRowsErr] = React.useState<string | undefined>();
  const [readN, setReadN] = React.useState(0);
  React.useEffect(() => {
    let live = true;
    setRowsErr(undefined);
    if (!p.enrollLink) {
      setRows([]);
      setRowsErr('학적변동 엑셀이 연결되어 있지 않습니다. ⚙️ 관리 › 파일·연결에서 학적변동 엑셀을 연결하면 전입·전출 학생이 여기에 저절로 뜹니다. 아래 「학생 명단과 맞춰 보기」는 그대로 쓸 수 있습니다.');
      return;
    }
    new EnrollmentStore(graph, p.enrollLink)
      .load(undefined, { year })
      .then((b) => live && setRows(b.rows.map((r) => ({ kind: r.kind, id: r.id, name: r.name, outDate: r.outDate, inDate: r.inDate, row: r.row }))))
      .catch((e) => {
        if (!live) return;
        setRows([]);
        setRowsErr(isNoYearSheet(e) ? `학적변동 엑셀에 ${year}학년도 시트가 아직 없습니다. 학적변동 기능에서 올해 기록을 시작하면 여기에 뜹니다.` : `학적변동 엑셀을 읽지 못했습니다. ${friendlyError(e)}`);
      });
    return () => {
      live = false;
    };
  }, [graph, p.enrollLink, year, readN]);

  const myDomain = (app.me.userPrincipalName || '').split('@')[1] || '';
  const prefix = React.useMemo(() => studentPrefix(data.users, year), [data.users, year]);
  const domain = React.useMemo(() => studentDomain(data.users, myDomain), [data.users, myDomain]);
  const nameFormat = React.useMemo(() => studentNameFormat(data.users), [data.users]);
  const input = { users: data.users, groups: data.groups, runs: p.runs, prefix, domain, nameFormat, now: Date.now(), test: data.test };
  const items = React.useMemo(() => (rows ? enrollTodo({ ...input, rows }) : []), [rows, data.users, data.groups, p.runs, prefix, domain, nameFormat, data.test]);
  // 주소 앞자리가 올해 학년도와 다르면(학생 계정 전환 전후) 만들기 전에 확인
  const yy = String(year % 100).padStart(2, '0');
  const prefixOff = !!prefix && prefix !== yy;
  const [prefixOk, setPrefixOk] = React.useState(false);

  // 명단 맞춰 보기
  const [roster, setRoster] = React.useState<IRosterCheck | undefined>();
  const [rosterBusy, setRosterBusy] = React.useState(false);
  const [rosterErr, setRosterErr] = React.useState<string | undefined>();
  const [rosterAll, setRosterAll] = React.useState(false);
  // 계정 목록을 다시 읽으면(만들기·바꾸기 뒤) 맞춰 본 결과는 옛것이라 지운다
  React.useEffect(() => setRoster(undefined), [data.users]);
  const checkRoster = async (): Promise<void> => {
    setRosterBusy(true);
    setRosterErr(undefined);
    setRosterAll(false);
    try {
      if (!app.students.length) throw new Error('학생 명단을 읽지 못했습니다(⚙️ 관리 › 파일·연결의 학생 명단을 확인해 주세요).');
      const keys: { [k: string]: ICGroup } = {};
      app.students.forEach((s) => {
        const g = classGroup(data.groups, s.grade, s.cls).group;
        if (g && !isMailOnlyGroup(g)) keys[g.id] = g;
      });
      const members: { [id: string]: string[] } = {};
      for (const id of Object.keys(keys)) members[id] = await loadGroupUserIds(data.call, id).catch(() => undefined as unknown as string[]);
      Object.keys(members).forEach((k) => !members[k] && delete members[k]);
      setRoster(rosterCheck(app.students, { ...input, rows: [] }, members, items.map((x) => rosterKey(x.id, x.name)).concat(enrollKeys(rows || [])), enrollInIds(rows || [])));
    } catch (e) {
      setRosterErr(e instanceof Error ? e.message : friendlyError(e));
    } finally {
      setRosterBusy(false);
    }
  };

  // 명단과 크게 다르면(새 학년도 전환 전 등) 한꺼번에 목록에 넣지 않고 물어본다
  const ROSTER_AUTO = 20;
  const rosterAdd = roster && (roster.missing.length <= ROSTER_AUTO || rosterAll) ? roster.missing : [];
  const all = items.concat(rosterAdd);
  const byAction = (a: EaAction): IEaItem[] => all.filter((x) => x.action === a);
  const creates = byAction('create');

  // 만들기 설정
  const [edit, setEdit] = React.useState<{ [key: string]: IEdit }>({});
  const [off, setOff] = React.useState<{ [key: string]: boolean }>({});
  const [sku, setSku] = React.useState<string | undefined>();
  const defSku = React.useMemo(() => studentSku(data.users, data.skus), [data.users, data.skus]);
  const skuNow = sku !== undefined ? sku : defSku || '';
  const [savedPw, setSavedPw] = React.useState('');
  const [pwMode, setPwMode] = React.useState<'same' | 'random'>('same');
  const [pwSame, setPwSame] = React.useState('');
  const [keepPw, setKeepPw] = React.useState(false);
  const [pwNote, setPwNote] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [force, setForce] = React.useState(true);
  React.useEffect(() => {
    let live = true;
    loadPrimaryPassword(graph, app.settingsLoc)
      .then((v) => {
        if (!live || !v) return;
        setSavedPw(v);
        setPwSame((cur) => cur || v);
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, app.settingsLoc]);

  const val = (x: IEaItem): Required<IEdit> => {
    const e = edit[x.key] || {};
    return { local: e.local !== undefined ? e.local : x.local || '', display: e.display !== undefined ? e.display : x.display || '', groupId: e.groupId !== undefined ? e.groupId : x.groupId || '' };
  };
  const setVal = (key: string, k: keyof IEdit, v: string): void => setEdit((cur) => ({ ...cur, [key]: { ...(cur[key] || {}), [k]: v } }));
  const chosen = creates.filter((x) => !off[x.key]);
  const opts = (gid: string): INewUserOpts => ({ domain, licenses: skuNow ? [skuNow] : [], groups: gid ? [gid] : [], password: { mode: pwMode, same: pwSame, force }, student: true });
  const asNew = (x: IEaItem): INewUser => ({ name: val(x).display, local: val(x).local, department: `${x.grade}학년 ${x.cls}반`, jobTitle: '학생' });
  // 검사는 모두 함께(주소 겹침·남은 라이선스·같은 비밀번호)
  const probs = newUserProblems(chosen.map(asNew), { ...opts(''), groups: [] }, data.users, data.skus, data.groupMap);
  const rowProb = (x: IEaItem): string[] => {
    const i = chosen.indexOf(x);
    return i >= 0 ? probs[i] || [] : [];
  };
  const groupErr = (x: IEaItem): string | undefined => {
    const g = val(x).groupId ? data.groupMap[val(x).groupId] : undefined;
    return g && !isMailOnlyGroup(g) ? groupBlockReason(g) : undefined;
  };
  const bad = !chosen.length || probs.all.length > 0 || chosen.some((x) => rowProb(x).length > 0 || !!groupErr(x)) || (prefixOff && !prefixOk);
  // 비밀번호를 아직 적지 않았을 때는 빨간 오류 대신 안내 한 줄
  const pwEmpty = pwMode === 'same' && !pwSame;
  const shownAll = probs.all.filter((m) => !(pwEmpty && m === checkPassword('')));

  const [ask, setAsk] = React.useState(false);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [progress, setProgress] = React.useState<{ done: number; total: number } | undefined>();
  const [note, setNote] = React.useState<string | undefined>();
  const [results, setResults] = React.useState<ICApplyResult[]>([]);
  const [pwShow, setPwShow] = React.useState<ICApplyResult['passwords'] | undefined>();
  const [scripts, setScripts] = React.useState<{ title: string; script: string }[]>([]);
  const lock = React.useRef(false);
  React.useEffect(() => p.onBusy(!!busy || rosterBusy), [busy, rosterBusy]);

  const create = async (): Promise<void> => {
    if (lock.current) return;
    lock.current = true;
    setAsk(false);
    setNote(undefined);
    setResults([]);
    setScripts([]);
    try {
      setBusy('권한을 확인하는 중… (처음이면 동의 창이 뜹니다)');
      await ensureCenterScopes(data.call);
      setPwNote(undefined);
      if (pwMode === 'same' && keepPw && pwSame !== savedPw) {
        await savePrimaryPassword(graph, app.settingsLoc, pwSame, app.me.displayName, p.allowed, app.me.mail || app.me.userPrincipalName || '').then(
          () => {
            setSavedPw(pwSame);
            setKeepPw(false);
            setPwNote({ ok: true, text: '대표 비밀번호를 저장했습니다. 다음부터 이 값이 미리 채워집니다.' });
          },
          (e) => setPwNote({ ok: false, text: `${e instanceof Error ? e.message : friendlyError(e)} (계정은 이번 비밀번호로 그대로 만듭니다)` })
        );
      }
      setBusy('계정을 만드는 중… 끝날 때까지 이 화면을 닫지 마세요.');
      // 반 그룹마다 한 번씩(그룹이 다르면 따로 기록). 메일 그룹은 앱에서 못 넣어 명령으로
      const batches: { [gid: string]: IEaItem[] } = {};
      chosen.forEach((x) => {
        const g = val(x).groupId ? data.groupMap[val(x).groupId] : undefined;
        const k = g && !isMailOnlyGroup(g) ? g.id : '';
        (batches[k] = batches[k] || []).push(x);
      });
      const out: ICApplyResult[] = [];
      const errs: string[] = [];
      let done = 0;
      // 한 묶음이 실패해도 앞 묶음 결과(임시 비밀번호)는 보여 준다
      for (const gid of Object.keys(batches)) {
        const list = batches[gid];
        try {
          const r = await createCenterUsers(
            p.deps((d) => setProgress({ done: done + d, total: chosen.length })),
            list.map(asNew),
            opts(gid),
            { groups: data.groupMap, skus: data.skus }
          );
          out.push(r);
        } catch (e) {
          errs.push(`${list.map((x) => x.name).join(', ')}: ${e instanceof Error ? e.message : friendlyError(e)}`);
        }
        done += list.length;
      }
      setResults(out);
      if (errs.length) setNote(`만들지 못한 학생이 있습니다.\n${errs.join('\n')}`);
      const made = out.reduce((a, r) => a.concat(r.run.rows.filter((x) => x.steps.length && (x.steps[0].result === 'ok' || x.steps[0].result === 'simulated')).map((x) => x.upn)), [] as string[]);
      const pws = out.reduce((a, r) => a.concat(r.passwords), [] as ICApplyResult['passwords']);
      if (pws.length) setPwShow(pws);
      // 메일 그룹(201@ 같은 배포 목록)은 Exchange 명령으로 넣는다
      const mail: { [gid: string]: string[] } = {};
      chosen.forEach((x) => {
        const g = val(x).groupId ? data.groupMap[val(x).groupId] : undefined;
        const upn = `${val(x).local.trim().toLowerCase()}@${domain}`;
        if (g && isMailOnlyGroup(g) && made.indexOf(upn) >= 0) (mail[g.id] = mail[g.id] || []).push(upn);
      });
      setScripts(Object.keys(mail).map((gid) => ({ title: `'${data.groupMap[gid].displayName}'에 넣기(Exchange PowerShell)`, script: exchangeMemberScript(data.groupMap[gid], mail[gid], true) })));
      audit('m365', `학적변동 계정 만들기${data.test ? '(테스트)' : ''}`, made.length);
    } catch (e) {
      setNote(e instanceof Error ? e.message : friendlyError(e));
    } finally {
      await p.onDone().catch(() => undefined);
      setBusy(undefined);
      setProgress(undefined);
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
    }
  };

  // 막기·풀기·삭제는 계정 바꾸기 탭에 채워 넘긴다(미리 보기·관리자 역할 확인·기록·되돌리기를 그대로 씀)
  const [pick, setPick] = React.useState<{ [key: string]: boolean }>({});
  const picked = (a: EaAction): IEaItem[] => byAction(a).filter((x) => x.user && pick[x.key] !== false);
  const prefill = (a: EaAction): void => {
    const list = picked(a);
    const targets = list.map((x) => x.user as ICUser);
    const who = `${list.length}명(${list.slice(0, 3).map((x) => x.name).join(', ')}${list.length > 3 ? ' 등' : ''})`;
    if (a === 'block') {
      const lic = Array.from(new Set(targets.reduce((acc, u) => acc.concat(directSkus(u)), [] as string[])));
      p.onPrefill({
        targets,
        on: { signIn: true, license: lic.length > 0 },
        t: { licRemove: lic },
        signIn: 'block',
        revoke: true,
        note: `학적변동(전출·자퇴) ${who}의 로그인 막기와 라이선스 회수를 채웠습니다. 미리 보기를 만든 뒤 실행해 주세요. 삭제는 막은 날부터 ${DELETE_WAIT_DAYS}일 뒤 학적변동 계정 탭에서 할 수 있습니다.`
      });
    } else if (a === 'hold') {
      p.onPrefill({ targets, on: { signIn: true }, signIn: 'block', revoke: true, note: `휴학 ${who}의 로그인 막기를 채웠습니다. 복학하면 같은 탭에서 '로그인 풀기'로 되돌려 주세요.` });
    } else if (a === 'unblock') {
      const need = targets.some((u) => !(u.assignedLicenses || []).length);
      p.onPrefill({
        targets,
        on: { signIn: true, license: need && !!skuNow },
        t: { licAdd: need && skuNow ? [skuNow] : [] },
        signIn: 'allow',
        note: `${who}의 로그인 풀기${need && skuNow ? '와 학생 라이선스 주기' : ''}를 채웠습니다. 미리 보기를 만든 뒤 실행해 주세요.`
      });
    } else if (a === 'delete') {
      p.onPrefill({ targets, on: { del: true }, note: `막은 지 ${DELETE_WAIT_DAYS}일이 지난 전출·자퇴 ${who}의 계정 삭제를 채웠습니다. 지운 계정은 30일 동안 Microsoft 365 관리 센터 › 삭제된 사용자에서 복원할 수 있습니다.` });
    }
  };
  const prefillExtra = (users: ICUser[]): void =>
    p.onPrefill({ targets: users, on: { signIn: true }, signIn: 'block', revoke: true, note: `명단에 없는 학생 계정 ${users.length}개의 로그인 막기를 채웠습니다. 전출·졸업 학생이 맞는지 확인한 뒤 실행해 주세요.` });
  const prefillGroup = (g: ICGroup, users: ICUser[]): void =>
    p.onPrefill({ targets: users, on: { group: true }, t: { groupAdd: [g.id] }, note: `'${g.displayName}' 그룹에 빠진 학생 ${users.length}명 넣기를 채웠습니다.` });

  if (!rows) return <Spinner size={SpinnerSize.medium} label="학적변동 기록을 읽는 중…" />;

  const actionList = (a: EaAction, desc: string): React.ReactNode => {
    const list = byAction(a);
    if (!list.length) return null;
    const n = picked(a).length;
    return (
      <div className={styles.mcTask} style={{ marginTop: 10 }}>
        <div className={styles.mcSub}>
          {EA_ACTION_TEXT[a]} <span className={styles.muted}>({list.length}명)</span>
        </div>
        <p className={styles.muted} style={{ margin: '2px 0 6px', wordBreak: 'keep-all' }}>
          {desc}
        </p>
        <ItemTable list={list} pick={pick} setPick={a === 'wait' ? undefined : (k, v) => setPick((c) => ({ ...c, [k]: v }))} />
        {a !== 'wait' && (
          <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap', marginTop: 6 }}>
            <DefaultButton text={`선택한 ${n}명 ${PREP_TEXT[a]} 준비 →`} disabled={!n || !!busy || !data.canWrite} onClick={() => prefill(a)} />
            <span className={styles.muted}>누르면 계정 바꾸기 탭으로 넘어가 미리 보기 → 실행합니다.</span>
          </div>
        )}
      </div>
    );
  };

  return (
    <div>
      {(() => {
        const sum = (['check', 'create', 'block', 'hold', 'unblock', 'delete', 'wait'] as EaAction[]).filter((a) => byAction(a).length).map((a) => `${EA_ACTION_TEXT[a]} ${byAction(a).length}`);
        return sum.length ? (
          <div className={styles.mcSub} style={{ marginBottom: 6, wordBreak: 'keep-all' }}>
            지금 할 일: {sum.join(' · ')}
          </div>
        ) : null;
      })()}
      <p className={styles.muted} style={{ marginTop: 0, wordBreak: 'keep-all' }}>
        학적변동 기능에 기록된 {year}학년도 전입·전출·자퇴·휴학 학생을 학교 계정과 견주어 할 일을 보여 줍니다. 처리하면 목록에서 저절로 빠집니다. 학생 계정 주소는 <b>{prefix ? `${prefix}_학번` : '학번'}@{domain}</b>로 만듭니다.
      </p>
      {rowsErr && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 }, text: { wordBreak: 'keep-all' } }} actions={p.enrollLink ? <DefaultButton text="다시 읽기" onClick={() => setReadN((n) => n + 1)} /> : undefined}>
          {rowsErr}
        </MessageBar>
      )}
      {!all.length && !rowsErr && (
        <MessageBar messageBarType={MessageBarType.success} isMultiline styles={{ root: { marginBottom: 8 } }}>
          지금은 할 일이 없습니다. 학적변동이 기록되면 여기에 뜹니다.
        </MessageBar>
      )}

      {byAction('check').length > 0 && (
        <div className={styles.mcTask} style={{ marginTop: 10 }}>
          <div className={styles.mcSub}>❗ 확인 필요 — 앱이 정하지 못한 것 ({byAction('check').length}명)</div>
          <ItemTable list={byAction('check')} pick={pick} />
        </div>
      )}
      {prefixOff && creates.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 }, text: { wordBreak: 'keep-all' } }}>
          지금 학생 계정 주소가 대부분 <b>{prefix}_</b>로 시작해, 올해({year}학년도) 앞자리 <b>{yy}_</b>와 다릅니다. 학생 계정 학년 전환(⚙️ 관리 › 새 학년도·학생 자료 › 학생 계정) 전후라면 전환을 먼저 마친 뒤 만드는 것이 맞습니다.
          <Checkbox styles={{ root: { marginTop: 6 } }} label={`확인했습니다. ${prefix}_ 주소로 만듭니다`} checked={prefixOk} onChange={(_, c) => setPrefixOk(!!c)} />
        </MessageBar>
      )}
      {creates.length > 0 && (
        <>
          <h4 className={styles.mySetHead}>① 🆕 만들 계정 ({creates.length}명)</h4>
          <div className={styles.tableWrap}>
            <table className={`${styles.table} ${styles.eaCards}`}>
              <thead>
                <tr>
                  <th>만들기</th>
                  <th>학생</th>
                  <th>계정 주소</th>
                  <th>표시 이름</th>
                  <th>반 그룹</th>
                </tr>
              </thead>
              <tbody>
                {creates.map((x) => {
                  const v = val(x);
                  const cands = classGroupOptions(data.groups, x.grade, x.cls);
                  return (
                    <tr key={x.key}>
                      <td>
                        <Checkbox label="만들기" ariaLabel={`${x.name} 만들기`} checked={!off[x.key]} disabled={!!busy} onChange={(_, c) => setOff((o) => ({ ...o, [x.key]: !c }))} />
                      </td>
                      <td style={{ wordBreak: 'keep-all', minWidth: 150 }}>
                        <b>{x.name}</b>
                        <div className={styles.muted}>
                          {x.kind} · {x.grade}학년 {x.cls}반 · {x.id}
                          {x.date ? ` · ${x.date}` : ''}
                        </div>
                      </td>
                      <td data-label="계정 주소">
                        <TextField value={v.local} ariaLabel={`${x.name} 계정 주소`} suffix={`@${domain}`} onChange={(_, t) => setVal(x.key, 'local', (t || '').trim())} disabled={!!busy} styles={{ root: { minWidth: 200 } }} />
                        {rowProb(x).map((m, i) => (
                          <div key={i} className={styles.mcErr}>
                            {m}
                          </div>
                        ))}
                      </td>
                      <td data-label="표시 이름">
                        <TextField value={v.display} ariaLabel={`${x.name} 표시 이름`} onChange={(_, t) => setVal(x.key, 'display', t || '')} disabled={!!busy} styles={{ root: { minWidth: 140 } }} />
                      </td>
                      <td data-label="반 그룹">
                        <Dropdown
                          ariaLabel={`${x.name} 반 그룹`}
                          selectedKey={v.groupId}
                          options={[{ key: '', text: '넣지 않음' }].concat(cands.map((g) => ({ key: g.id, text: `${g.displayName}${g.mail ? ` (${g.mail})` : ''}` })))}
                          onChange={(_, o) => o && setVal(x.key, 'groupId', String(o.key))}
                          disabled={!!busy}
                          styles={{ root: { minWidth: 200 }, dropdownItemsWrapper: { maxHeight: 300 } }}
                        />
                        {x.groupNote && !edit[x.key] && <div className={styles.mcWarn}>⚠ {x.groupNote}</div>}
                        {groupErr(x) && <div className={styles.mcErr}>{groupErr(x)}</div>}
                        {x.note && <div className={styles.mcWarn}>⚠ {x.note}</div>}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          <div className={styles.mcTasks} style={{ marginTop: 8 }}>
            <div className={styles.mcTask}>
              <Dropdown
                label="🪪 학생 라이선스"
                selectedKey={skuNow}
                options={[{ key: '', text: '주지 않음' }].concat(data.skus.map((s) => ({ key: s.skuId, text: `${skuName(s)} (남은 ${Math.max(0, (s.enabled || 0) - (s.consumed || 0))}개)` })))}
                onChange={(_, o) => o && setSku(String(o.key))}
                disabled={!!busy}
              />
              {!data.skus.length && data.loadSkus && <DefaultButton style={{ marginTop: 6 }} text="권한 받고 라이선스 목록 읽기" onClick={() => data.loadSkus && data.loadSkus().catch((e) => setNote(friendlyError(e)))} />}
            </div>
            <div className={styles.mcTask}>
              <div className={styles.mcSub}>🔑 처음 비밀번호</div>
              <ChoiceGroup
                selectedKey={pwMode}
                disabled={!!busy}
                options={[
                  { key: 'same', text: '학교 대표 비밀번호' },
                  { key: 'random', text: '사람마다 다른 임시 비밀번호' }
                ]}
                onChange={(_, o) => o && setPwMode(o.key as 'same' | 'random')}
              />
              {pwMode === 'same' && (
                <>
                  <TextField
                    type="password"
                    canRevealPassword
                    revealPasswordAriaLabel="비밀번호 보기"
                    ariaLabel="학교 대표 비밀번호"
                    placeholder="학교 대표 비밀번호"
                    value={pwSame}
                    onChange={(_, v) => setPwSame(v || '')}
                    disabled={!!busy}
                    autoComplete="new-password"
                  />
                  {savedPw && pwSame === savedPw && <div className={styles.muted}>✔ 저장해 둔 대표 비밀번호를 쓰는 중입니다. 다른 값을 쓰려면 고쳐 적으세요.</div>}
                  {!savedPw && !pwSame && <div className={styles.muted}>저장된 대표 비밀번호가 없습니다. 적은 뒤 &apos;다음에도 이 값 쓰기&apos;를 고르면 저장됩니다.</div>}
                  {!!pwSame && pwSame !== savedPw && (
                    <ChoiceGroup
                      styles={{ root: { marginTop: 4 } }}
                      selectedKey={keepPw ? 'save' : 'once'}
                      disabled={!!busy}
                      options={[
                        { key: 'once', text: '이번에만 이 값 쓰기' },
                        { key: 'save', text: savedPw ? '다음에도 이 값 쓰기(대표 비밀번호 바꿔 저장)' : '다음에도 이 값 쓰기(대표 비밀번호로 저장)' }
                      ]}
                      onChange={(_, o) => o && setKeepPw(o.key === 'save')}
                    />
                  )}
                  {pwNote && <div className={pwNote.ok ? styles.muted : styles.mcErr}>{pwNote.text}</div>}
                </>
              )}
              <Checkbox styles={{ root: { marginTop: 4 } }} label="첫 로그인 때 새 비밀번호로 바꾸게 하기" checked={force} disabled={!!busy} onChange={(_, c) => setForce(!!c)} />
            </div>
          </div>
          {pwEmpty && chosen.length > 0 && <p className={styles.muted}>학교 대표 비밀번호를 적으면 만들 수 있습니다.</p>}
          {chosen.length > 0 &&
            shownAll.map((m, i) => (
              <MessageBar key={i} messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 6 } }}>
                {m}
              </MessageBar>
            ))}
          <div style={{ marginTop: 10 }}>
            <PrimaryButton text={`계정 ${chosen.length}개 만들기`} disabled={!!busy || bad || !data.canWrite} onClick={() => setAsk(true)} />
          </div>
        </>
      )}
      {busy && (
        <div style={{ marginTop: 8 }}>
          {progress ? <ProgressIndicator label={busy} description={`${progress.done} / ${progress.total}명`} percentComplete={progress.total ? progress.done / progress.total : 0} /> : <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" style={{ justifyContent: 'flex-start' }} />}
        </div>
      )}
      {note && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setNote(undefined)} styles={{ root: { marginTop: 8 } }}>
          {note}
        </MessageBar>
      )}
      {results.map((r, i) => (
        <ResultBox key={i} r={r} onShowPw={() => setPwShow(results.reduce((a, x) => a.concat(x.passwords), [] as ICApplyResult['passwords']))} />
      ))}
      {scripts.map((s, i) => (
        <ScriptBox key={i} title={s.title} script={s.script} />
      ))}

      {(['block', 'hold', 'unblock', 'delete'] as EaAction[]).some((a) => byAction(a).length > 0) && <h4 className={styles.mySetHead}>{creates.length ? '②' : '①'} 🔒 막기·풀기·삭제</h4>}
      {actionList('block', '전출·자퇴 학생입니다. 먼저 로그인을 막고 라이선스를 회수합니다(자료는 남음). 막은 날부터 30일이 지나면 삭제할 수 있습니다.')}
      {actionList('hold', '휴학 학생입니다. 로그인만 막습니다(라이선스·자료는 그대로).')}
      {actionList('unblock', '전입·재입학했거나 명단에 있는데 로그인이 막혀 있는 계정입니다.')}
      {actionList('delete', `로그인을 막은 지 ${DELETE_WAIT_DAYS}일이 지난 전출·자퇴 학생 계정입니다. 지우면 메일·OneDrive 자료도 함께 지워집니다(30일 안에는 관리 센터에서 복원 가능).`)}
      {actionList('wait', `날짜가 되면 할 일로 바뀝니다(전출일 전이거나, 막은 날부터 ${DELETE_WAIT_DAYS}일을 기다리는 중).`)}

      <h4 className={styles.mySetHead}>{creates.length ? '③' : '②'} 📋 학생 명단과 맞춰 보기</h4>
      <p className={styles.muted} style={{ marginTop: 0, wordBreak: 'keep-all' }}>
        학적변동 기능에 기록하지 않은 경우도 찾도록, 지금 학생 명단과 학교 학생 계정을 한 번에 견줍니다(명단에 있는데 계정이 없음 · 계정이 있는데 명단에 없음 · 반 그룹이 다름).
      </p>
      <DefaultButton text={rosterBusy ? '맞춰 보는 중…' : roster ? '다시 맞춰 보기' : '학생 명단과 맞춰 보기'} disabled={rosterBusy || !!busy} onClick={() => checkRoster().catch(() => undefined)} />
      {rosterErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 6 } }}>
          {rosterErr}
        </MessageBar>
      )}
      {roster && (
        <div style={{ marginTop: 8 }}>
          {!roster.missing.length && !roster.extra.length && !roster.wrongGroup.length && (
            <MessageBar messageBarType={MessageBarType.success}>명단과 학교 계정이 모두 맞습니다.</MessageBar>
          )}
          {roster.missing.length > 0 && rosterAdd.length > 0 && <p style={{ wordBreak: 'keep-all' }}>명단에 있는데 계정이 없거나 막힌 학생 {roster.missing.length}명은 위 목록(만들 계정·로그인 풀기)에 넣었습니다.</p>}
          {roster.missing.length > 0 && !rosterAdd.length && (
            <MessageBar
              messageBarType={MessageBarType.warning}
              isMultiline
              styles={{ text: { wordBreak: 'keep-all' } }}
              actions={<DefaultButton text={`그래도 여기서 만들기(${roster.missing.length}명)`} onClick={() => setRosterAll(true)} />}
            >
              계정이 없거나 막힌 학생이 {roster.missing.length}명입니다. 새 학년도라면 ⚙️ 관리 › 새 학년도·학생 자료 › 학생 계정에서 한꺼번에 하세요.
            </MessageBar>
          )}
          {roster.extra.length > 0 && <ExtraList list={roster.extra} disabled={!!busy || !data.canWrite} onPrefill={prefillExtra} />}
          {roster.wrongGroup.length > 0 && (
            <div className={styles.mcTask} style={{ marginTop: 10 }}>
              <div className={styles.mcSub}>반 그룹에 빠진 학생 ({roster.wrongGroup.length}명)</div>
              {groupedWrong(roster.wrongGroup).map(({ group, users }) => (
                <div key={group.id} style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap', marginTop: 4 }}>
                  <span style={{ wordBreak: 'keep-all' }}>
                    <b>{group.displayName}</b>: {users.map((u) => u.displayName).join(', ')}
                  </span>
                  <DefaultButton text="반 그룹 넣기 준비 →" disabled={!!busy || !data.canWrite} onClick={() => prefillGroup(group, users)} />
                </div>
              ))}
            </div>
          )}
        </div>
      )}

      {ask && (
        <ConfirmRun
          title={`학생 계정 ${chosen.length}개를 만들까요?`}
          lines={[
            chosen
              .slice(0, 5)
              .map((x) => `${val(x).display}(${val(x).local.trim().toLowerCase()}@${domain})`)
              .join(', ') + (chosen.length > 5 ? ` 외 ${chosen.length - 5}명` : ''),
            skuNow ? `라이선스: ${skuName(data.skus.find((s) => s.skuId === skuNow) || { skuPartNumber: skuNow })}` : '라이선스는 주지 않습니다.',
            pwMode === 'same' ? '처음 비밀번호: 학교 대표 비밀번호' : '처음 비밀번호: 사람마다 다른 임시 비밀번호(만든 뒤 한 번만 보여 드림)',
            force ? '첫 로그인 때 학생이 새 비밀번호로 바꿉니다.' : '첫 로그인 때 비밀번호를 바꾸게 하지 않습니다.'
          ]}
          okText="만들기"
          onOk={() => create().catch(() => undefined)}
          onDismiss={() => setAsk(false)}
        />
      )}
      {pwShow && <PasswordDialog list={pwShow} force={force} onDismiss={() => setPwShow(undefined)} />}
    </div>
  );
}

/** 그 반의 그룹 후보(이름·메일로 찾은 것 먼저, 없으면 모든 그룹) */
function classGroupOptions(groups: ICGroup[], grade: number, cls: number): ICGroup[] {
  const cg = classGroup(groups, grade, cls).group;
  const near = groups.filter((g) => {
    const c = classOfGroupName(g.displayName);
    return isClassMail(g, grade, cls) || (!!c && c.grade === grade && c.cls === cls);
  });
  const list = (cg && near.indexOf(cg) < 0 ? [cg] : []).concat(near);
  return list.length ? list : groups.filter((g) => !g.membershipRule).sort((a, b) => a.displayName.localeCompare(b.displayName, 'ko'));
}

function groupedWrong(list: IRosterCheck['wrongGroup']): { group: ICGroup; users: ICUser[] }[] {
  const m: { [id: string]: { group: ICGroup; users: ICUser[] } } = {};
  list.forEach((x) => {
    (m[x.group.id] = m[x.group.id] || { group: x.group, users: [] }).users.push(x.user);
  });
  return Object.keys(m).map((k) => m[k]);
}

function ItemTable(p: { list: IEaItem[]; pick: { [key: string]: boolean }; setPick?: (key: string, v: boolean) => void }): React.ReactElement {
  return (
    <div className={styles.tableWrap}>
      <table className={styles.table}>
        <thead>
          <tr>
            {p.setPick && <th>고르기</th>}
            <th>학생</th>
            <th>계정</th>
            <th>설명</th>
          </tr>
        </thead>
        <tbody>
          {p.list.map((x) => (
            <tr key={x.key}>
              {p.setPick && (
                <td>
                  <Checkbox ariaLabel={`${x.name} 고르기`} checked={p.pick[x.key] !== false} onChange={(_, c) => p.setPick && p.setPick(x.key, !!c)} />
                </td>
              )}
              <td style={{ wordBreak: 'keep-all' }}>
                <b>{x.name}</b>
                <div className={styles.muted}>
                  {x.kind}
                  {x.grade ? ` · ${x.grade}학년 ${x.cls}반` : ''}
                  {x.id ? ` · ${x.id}` : ''}
                  {x.date ? ` · ${x.date}` : ''}
                </div>
              </td>
              <td>{x.user ? <Upn v={x.user.userPrincipalName} /> : x.local ? <Upn v={x.local} /> : '—'}</td>
              <td style={{ wordBreak: 'keep-all' }}>
                {x.problem && <div className={styles.mcErr}>{x.problem}</div>}
                {x.action === 'wait' && x.deleteFrom && <div>{x.deleteFrom}부터 삭제할 수 있습니다{x.since ? `(${x.since.slice(0, 10)}에 막음)` : ''}.</div>}
                {x.action === 'delete' && x.since && <div className={styles.muted}>{x.since.slice(0, 10)}에 막음</div>}
                {x.note && <div className={styles.mcWarn}>⚠ {x.note}</div>}
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function ExtraList(p: { list: IRosterCheck['extra']; disabled: boolean; onPrefill: (users: ICUser[]) => void }): React.ReactElement {
  // 이름만 다른 계정은 기본으로 고르지 않는다(표시 이름만 틀린 재학생일 수 있음)
  const [off, setOff] = React.useState<{ [id: string]: boolean }>(() => {
    const o: { [id: string]: boolean } = {};
    p.list.forEach((x) => x.nameOnly && (o[x.user.id] = true));
    return o;
  });
  const chosen = p.list.filter((x) => !off[x.user.id]).map((x) => x.user);
  return (
    <div className={styles.mcTask} style={{ marginTop: 10 }}>
      <div className={styles.mcSub}>명단에 없는 학생 계정 ({p.list.length}개)</div>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <tbody>
            {p.list.map((x) => (
              <tr key={x.user.id}>
                <td>
                  <Checkbox ariaLabel={`${x.user.displayName} 고르기`} checked={!off[x.user.id]} onChange={(_, c) => setOff((o) => ({ ...o, [x.user.id]: !c }))} />
                </td>
                <td style={{ wordBreak: 'keep-all' }}>
                  <b>{x.user.displayName}</b>
                </td>
                <td>
                  <Upn v={x.user.userPrincipalName} />
                </td>
                <td style={{ wordBreak: 'keep-all' }}>{x.why}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <DefaultButton style={{ marginTop: 6 }} text={`선택한 ${chosen.length}개 로그인 막기 준비 →`} disabled={!chosen.length || p.disabled} onClick={() => p.onPrefill(chosen)} />
    </div>
  );
}
