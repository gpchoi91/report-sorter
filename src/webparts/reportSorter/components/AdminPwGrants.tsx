import * as React from 'react';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, SearchBox, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { Graph, friendlyError } from '../services/graph';
import { failName } from '../services/limits';
import { DEFAULT_CONFIG, IAppConfig, IAppData, effectiveAdmins, featureState } from '../services/config';
import { shortName } from '../services/classify';
import { isTestEnv } from '../services/env';
import { IAuditEntry, audit } from '../services/audit';
import { ITeacher, loadTeacherList, messageHtml, searchTeachers, teacherSource } from '../services/teachers';
import { isStudentUpn } from '../services/noStudentGroups';
import { exportClasses } from '../services/studentExport';
import { shortStamp } from '../services/dates';
import { rosterYearFor } from '../services/clubRoster';
import { rosterSheetYearOf } from '../services/myClass';
import {
  GrantState,
  IPwGrant,
  IPwGrantFile,
  SPANS,
  Span,
  classesText,
  clsKey,
  dayStart,
  dayText,
  daysLeft,
  fromText,
  grantProblem,
  grantState,
  isoDay,
  isoTime,
  newGrantId,
  nowSec,
  secOf,
  sortClasses,
  spanEnd,
  untilText
} from '../services/pwGrant';
import { Given, ILastRun, IPwCtx, IPwResult, TAMPERED, endGrant, givenState, giveGrant, grantAudit, grantTamper, lastRun, loadGrantFile, resync } from '../services/pwGrantStore';
import { Segment } from './LookupView';
import { useConfirm } from './Confirm';
import { useLeaveGuard } from './useLeaveGuard';

interface IProps {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  appName: string;
  appLink?: string;
}

/** 예약은 이만큼 뒤부터(Azure가 가까운 시각을 받지 않음) */
export const RESERVE_AHEAD = 600;

const DAY = 86400;
const names = (g: Pick<IPwGrant, 'teachers'>): string => `${g.teachers.map((t) => t.name).join('·')} 선생님`;
const periodText = (g: Pick<IPwGrant, 'from' | 'until'>): string => {
  const a = dayText(g.from);
  const b = dayText(g.until - 1);
  return a === b ? `${a} 하루` : `${a} ~ ${b}`;
};
function stateText(g: IPwGrant, s: GrantState, now: number): string {
  if (s === 'on') {
    const n = daysLeft(g.until, now);
    return `쓰는 중 · ${n ? `${n}일 남음` : `오늘 ${untilText(g.until).replace(/^\S+ \S+ /, '')}까지`}`;
  }
  if (s === 'wait') return `⏰ 예약 · ${fromText(g.from)} 시작`;
  return s === 'over' ? '끝남 · 저절로 거둠' : s === 'cancelled' ? '예약 취소함' : '끝남 · 먼저 거둠';
}
const CARD: { [s in GrantState]: string } = { on: 'volDone', wait: 'volReady', over: '', ended: '', cancelled: '' };
const TAG: { [s in GrantState]: string } = { on: 'volTagOk', wait: 'volTag', over: 'volTag', ended: 'volTag', cancelled: 'volTag' };

/** 기간 안이지만 M365 권한이 다 가지 않은 때의 글(ok면 '쓰는 중' 그대로) */
const GIVEN_TEXT: { [s in Exclude<Given, 'ok'>]: string } = { no: '⚠ 권한이 가지 않음', part: '⚠ 일부 선생님만 받음', wait: '확인 중 · 권한이 갔는지 아직 모름' };
const GIVEN_TAG: { [s in Exclude<Given, 'ok'>]: string } = { no: 'volTagBad', part: 'volTagWarn', wait: 'volTagWarn' };
const GIVEN_CARD: { [s in Exclude<Given, 'ok'>]: string } = { no: 'volBad', part: 'volWait', wait: 'volWait' };

/** 권한을 받은 선생님께 보내는 채팅 */
export function noticeChat(o: { by: string; what: string; g: Pick<IPwGrant, 'from' | 'until'>; now: number; changed?: boolean; appLink?: string }): string {
  const when = o.g.from > o.now ? `${fromText(o.g.from)}부터 ${untilText(o.g.until)}까지` : `지금부터 ${untilText(o.g.until)}까지`;
  const where = '대진고 편의 기능 › 수업·분반 조회 › 학생 비밀번호 변경';
  const link = o.appLink ? `<a href="${messageHtml(o.appLink)}">${where}</a>` : where;
  return `<p>🔑 ${o.changed ? '학생 비밀번호 변경 권한이 바뀌었습니다' : '학생 비밀번호를 바꿀 수 있는 권한을 드렸습니다'}. (${messageHtml(o.by)} 선생님)</p><p><b>${messageHtml(o.what)}</b> · ${when}</p><p>👉 ${link}에서 바꿀 수 있습니다. 그 탭은 받은 기간에만 보입니다.</p>`;
}

/** 받은 선생님이 바꾸는 화면이 '수업·분반 조회' 안에 있어, 그 기능이 닫혀 있으면 채팅을 보내지 않는다(링크를 눌러도 열 수 없음) */
const pwTellOff = (data: IAppData): string | undefined =>
  isTestEnv() || featureState(data.settings, 'lookup').mode === 'all'
    ? undefined
    : "'수업·분반 조회'가 닫혀 있어 권한을 받은 선생님이 비밀번호를 바꿀 수 없습니다. 기능 켜기·끄기에서 먼저 열어 주세요. 그때까지 선생님께 알리는 채팅은 보내지 않습니다.";

/** 관리 › 학생 비밀번호 권한: 담임이 아닌 선생님께 정한 학년·반, 정한 기간만 */
export function AdminPwGrants(props: IProps): React.ReactElement {
  const { graph, data, config } = props;
  const [file, setFile] = React.useState<IPwGrantFile | undefined>();
  const [loadErr, setLoadErr] = React.useState<string | undefined>();
  const [bad, setBad] = React.useState<string | undefined>();
  /** 살펴봤다고 한 목록(목록이 달라지면 다시 살펴봐야 함) */
  const [seen, setSeen] = React.useState<string | undefined>();
  const [last, setLast] = React.useState<ILastRun | undefined>();
  const [form, setForm] = React.useState<{ edit?: IPwGrant } | undefined>();
  const [filter, setFilter] = React.useState<'all' | 'on' | 'bad' | 'wait' | 'off'>('all');
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [logs, setLogs] = React.useState<{ [id: string]: IAuditEntry[] | string }>({});
  const [now, setNow] = React.useState(nowSec);
  const [ask, askEl] = useConfirm();
  const lock = React.useRef(false);
  useLeaveGuard(!!busy);
  const admins = React.useMemo(() => effectiveAdmins(config, data.settings).map((p) => String(p.email).trim().toLowerCase()), [config, data.settings]);
  const sig = file ? JSON.stringify(file.grants) : '';
  const checked = !!bad && seen === sig;
  // 우리 반·봉사활동과 같은 명단 학년도(R2F-1). 달로 짐작한 것뿐이면 '명단이 바뀌었는지' 견주지 않는다
  const ry = rosterYearFor(data);
  const rosterYear = ry.guess ? undefined : rosterSheetYearOf(ry);
  const x: IPwCtx = { graph, loc: data.settingsLoc, admins, checked, ...(checked ? { seen } : {}), rosterYear, onStep: setBusy };
  const all = React.useMemo(() => exportClasses(data.students, data.homerooms).map((c) => clsKey(c.grade, c.cls)), [data.students, data.homerooms]);
  const me = shortName(data.me.displayName);
  const tellOff = pwTellOff(data);

  const load = React.useCallback(async (): Promise<void> => {
    setLoadErr(undefined);
    try {
      const [f, t] = await Promise.all([loadGrantFile(graph, data.settingsLoc), grantTamper({ graph, loc: data.settingsLoc, admins })]);
      setFile(f);
      setBad(t);
      setNow(nowSec());
      if (!isTestEnv()) setLast(await lastRun(graph, data.settingsLoc).catch(() => undefined));
    } catch (e) {
      setLoadErr(friendlyError(e));
    }
  }, [graph, data.settingsLoc, admins]);
  React.useEffect(() => {
    load().catch(() => undefined);
    const t = setInterval(() => setNow(nowSec()), 30000);
    return () => clearInterval(t);
  }, [load]);

  /** 하는 동안 잠그고, 끝나면 목록을 다시 읽는다 */
  const act = async (what: () => Promise<IPwResult>): Promise<boolean> => {
    if (lock.current) return false;
    lock.current = true;
    setMsg(undefined);
    setBusy('시작하는 중…');
    try {
      const r = await what();
      setMsg({ ok: r.ok, text: r.text });
      return r.ok;
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
      return false;
    } finally {
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
      setBusy(undefined);
      await load();
    }
  };

  const stop = async (g: IPwGrant): Promise<void> => {
    const wait = grantState(g, nowSec()) === 'wait';
    const ok = await ask(
      wait ? `${names(g)}의 예약을 취소합니다.\n• ${classesText(g.classes, all)} · ${periodText(g)}` : `${names(g)}의 권한을 지금 거둡니다.\n• ${classesText(g.classes, all)}\n• 바로 비밀번호를 바꿀 수 없게 됩니다.`,
      wait ? '예약 취소' : '지금 거두기',
      { cancelText: '닫기' }
    );
    if (!ok) return;
    await act(async () => {
      const r = await endGrant(x, g, me, data.students);
      audit('admin', wait ? '학생 비밀번호 권한 예약 취소' : '학생 비밀번호 권한 거둠', g.teachers.length, `${g.id} ${classesText(g.classes, all)}`);
      return r;
    });
  };

  const save = async (g: IPwGrant, change: boolean, notify: boolean): Promise<void> => {
    await act(async () => {
      const r = await giveGrant(x, g, me, data.students, change);
      const what = classesText(g.classes, all);
      if (r.saved) setForm(undefined);
      if (!r.saved) return r;
      audit('admin', change ? '학생 비밀번호 권한 바꿈' : g.from > nowSec() ? '학생 비밀번호 권한 예약' : '학생 비밀번호 권한 줌', g.teachers.length, `${g.id} ${what} ${periodText(g)}`);
      if (!r.ok || !notify || tellOff) return r;
      if (r.unsure) return { ...r, text: `${r.text} 권한이 갔는지 아직 몰라 선생님께 알리는 채팅은 보내지 않았습니다. 목록에 '쓰는 중'으로 나오면 직접 알려 주세요.` };
      setBusy('선생님께 알리는 중…');
      const miss: string[] = [];
      for (const t of g.teachers) {
        try {
          const u = await graph.findUser(t.email, undefined);
          if (!u) throw new Error('없음');
          await graph.sendOneOnOne(data.me.id, u.id, noticeChat({ by: me, what, g, now: nowSec(), changed: change, appLink: props.appLink }));
        } catch (e) {
          miss.push(failName(t.name, e));
        }
      }
      return { ...r, text: `${r.text} ${miss.length ? `다만 ${miss.join(', ')} 선생님께는 채팅으로 알리지 못했습니다.` : 'Teams 채팅으로도 알렸습니다.'}` };
    });
  };

  const showLog = async (g: IPwGrant): Promise<void> => {
    if (logs[g.id]) {
      setLogs((l) => {
        const n = { ...l };
        delete n[g.id];
        return n;
      });
      return;
    }
    setLogs((l) => ({ ...l, [g.id]: '읽는 중…' }));
    const r = await grantAudit(graph, data.settingsLoc, g).catch((e) => `기록을 읽지 못했습니다. ${friendlyError(e)}`);
    setLogs((l) => ({ ...l, [g.id]: r }));
  };

  const bar = (
    <>
      {isTestEnv() && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline>
          테스트 주소입니다. 여기서 권한을 주거나 거둬도 실제 M365 권한은 바뀌지 않고, 채팅은 나에게만 갑니다. 선생님 화면은 받는 분에 나를 넣으면 볼 수 있습니다.
        </MessageBar>
      )}
      {tellOff && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {tellOff}
        </MessageBar>
      )}
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', margin: '8px 0' } }} />}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
    </>
  );
  if (loadErr)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline actions={<DefaultButton text="다시 읽기" onClick={() => load().catch(() => undefined)} />}>
        준 권한을 읽지 못했습니다. {loadErr}
      </MessageBar>
    );
  if (!file) return <Spinner size={SpinnerSize.small} label="준 권한을 읽는 중…" labelPosition="right" styles={{ root: { justifyContent: 'flex-start' } }} />;
  if (form)
    return (
      <div>
        {askEl}
        {bar}
        <GrantForm {...props} key={form.edit ? form.edit.id : 'new'} edit={form.edit} all={all} busy={!!busy} locked={!!bad && !checked} onSave={save} onCancel={() => setForm(undefined)} />
      </div>
    );

  // 기간 안의 권한은 실행기 결과까지 보고 '쓰는 중'이라고 한다(테스트 주소에는 실행기가 없어 늘 쓰는 중)
  const rows = file.grants.map((g) => {
    const s = grantState(g, now);
    const v: Given = s === 'on' && !isTestEnv() ? givenState(g, last) : 'ok';
    return { g, s, v, k: s === 'on' ? (v === 'ok' || v === 'part' ? ('on' as const) : ('bad' as const)) : s === 'wait' ? ('wait' as const) : ('off' as const) };
  });
  const count = (k: 'on' | 'bad' | 'wait' | 'off'): number => rows.filter((r) => r.k === k).length;
  const order = (s: GrantState): number => (s === 'on' ? 0 : s === 'wait' ? 1 : 2);
  const list = rows
    .filter((r) => filter === 'all' || r.k === filter)
    .sort((a, b) => order(a.s) - order(b.s) || (order(a.s) < 2 ? a.g.until - b.g.until : (b.g.ended || b.g.until) - (a.g.ended || a.g.until)));
  const locked = !!busy || (!!bad && !checked);
  /** 학생 명단을 못 읽었으면 거두기만 된다 */
  const noRoster = !!data.rosterError || !data.students.length;
  return (
    <div>
      {askEl}
      <p className={styles.muted} style={{ marginTop: 0 }}>
        담임이 아닌 선생님도 정한 학년·반 학생의 비밀번호를 정한 기간에만 바꾸게 합니다. 기간이 끝나면 저절로 거둡니다. 담임 선생님이 우리 반에서 바꾸는 권한은 따로 있어 여기서 주지 않아도 됩니다.
      </p>
      {bar}
      {bad && (
        <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline>
          {TAMPERED}
          <Checkbox label="목록을 살펴봤습니다. 이대로 이어서 씁니다." checked={checked} onChange={(_, c) => setSeen(c ? sig : undefined)} styles={{ root: { marginTop: 6 } }} />
        </MessageBar>
      )}
      {!!data.rosterError && <MessageBar messageBarType={MessageBarType.error}>학생 명단을 읽지 못해 권한을 주거나 고칠 수 없습니다(거두기는 됩니다). {data.rosterError}</MessageBar>}
      <div className={styles.volFoot}>
        <Segment
          items={[
            { key: 'all' as const, text: `모두 ${rows.length}` },
            { key: 'on' as const, text: `쓰는 중 ${count('on')}` },
            ...(count('bad') || filter === 'bad' ? [{ key: 'bad' as const, text: `안 감·확인 중 ${count('bad')}` }] : []),
            { key: 'wait' as const, text: `예약 ${count('wait')}` },
            { key: 'off' as const, text: `끝남 ${count('off')}` }
          ]}
          value={filter}
          onChange={setFilter}
        />
        <button type="button" className={styles.volMain} disabled={locked || noRoster} onClick={() => { setMsg(undefined); setForm({}); }}>
          + 새로 권한 주기
        </button>
      </div>
      {!list.length && <p className={styles.muted}>{rows.length ? '여기에 해당하는 권한이 없습니다.' : "아직 준 권한이 없습니다. '새로 권한 주기'를 눌러 시작하세요."}</p>}
      {list.map(({ g, s, v }) => {
        const log = logs[g.id];
        const card = v === 'ok' ? CARD[s] : GIVEN_CARD[v];
        const run = last && last.grants[g.id];
        // 예약을 준비하다 실패한 것도 시작 전에 알린다
        const notReady = s === 'wait' && !!run && run.state === 'failed';
        const why = (v !== 'ok' || notReady) && run ? run.why : [];
        return (
          <div key={g.id} className={`${styles.volCard} ${card ? styles[card as 'volDone'] : ''}`}>
            <div className={styles.volCardRow}>
              <div className={styles.volCardMain}>
                <div>
                  <span className={styles[(v === 'ok' ? TAG[s] : GIVEN_TAG[v]) as 'volTag']}>{v === 'ok' ? stateText(g, s, now) : GIVEN_TEXT[v]}</span> <b className={styles.volName}>{names(g)}</b>
                </div>
                <div>
                  <b>{classesText(g.classes, all)}</b> · {periodText(g)}
                </div>
                <div className={styles.muted}>
                  {g.why ? `${g.why} · ` : ''}
                  {g.by} 선생님이 줌{g.endedBy ? ` · ${g.endedBy} 선생님이 ${s === 'cancelled' ? '취소함' : '거둠'}` : ''}
                </div>
                {(v !== 'ok' || notReady) && (
                  <div role="status">
                    {notReady ? '⚠ 예약을 준비하지 못했습니다. ' : ''}
                    {why.length ? why.slice(0, 2).join(' ') : "실행기가 아직 이 권한을 확인하지 않았습니다. 몇 분 뒤에도 그대로면 목록 아래 '지금 다시 맞추기'를 눌러 주세요."}
                    {v === 'no' ? " 쓰지 않으려면 '지금 거두기'를 누릅니다." : ''}
                  </div>
                )}
              </div>
              <div className={styles.volBtns}>
                {g.from <= now && (
                  <button type="button" className={styles.folderBtn} aria-expanded={!!log} onClick={() => showLog(g).catch(() => undefined)}>
                    {log ? '기록 닫기' : '바꾼 기록 보기'}
                  </button>
                )}
                {(s === 'on' || s === 'wait') && (
                  <>
                    <button type="button" className={styles.folderBtn} disabled={locked || noRoster} onClick={() => { setMsg(undefined); setForm({ edit: g }); }}>
                      {s === 'on' ? '기간 바꾸기' : '고치기'}
                    </button>
                    <button type="button" className={`${styles.folderBtn} ${styles.dangerLink}`} disabled={locked} onClick={() => stop(g).catch(() => undefined)}>
                      {s === 'on' ? '지금 거두기' : '예약 취소'}
                    </button>
                  </>
                )}
              </div>
            </div>
            {log && (
              <div className={styles.volOpen}>
                {typeof log === 'string' ? (
                  log
                ) : !log.length ? (
                  '아직 바꾼 학생이 없습니다.'
                ) : (
                  <>
                    <b>모두 {log.reduce((a, e) => a + (e.count || 0), 0)}명 바꿈</b>
                    <ul>
                      {log.map((e, i) => (
                        <li key={i}>
                          {shortStamp(new Date(e.at))} {e.by} · {e.count || 0}명 · {String(e.detail || '').replace(/^권한 [^:]*: /, '')}
                        </li>
                      ))}
                    </ul>
                  </>
                )}
              </div>
            )}
          </div>
        );
      })}
      <p className={styles.muted}>누가 언제 어느 학생(학번)의 비밀번호를 바꿨는지 기록에 남습니다. 비밀번호 자체는 기록하지 않습니다.</p>
      {!isTestEnv() && rows.length > 0 && (
        <div className={styles.volFoot}>
          <DefaultButton text="지금 다시 맞추기" disabled={locked || noRoster} onClick={() => act(() => resync(x, me, data.students)).catch(() => undefined)} />
          <span className={styles.muted}>
            목록과 M365 권한이 다르거나, 학생 명단이 바뀌었을 때 누릅니다.
            {last ? ` 마지막으로 맞춘 때: ${shortStamp(new Date(last.at))}${last.failed.length ? ' · ⚠ 다 맞추지 못함' : ''}` : ''}
          </span>
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 주기·고치기

function GrantForm(
  props: IProps & { edit?: IPwGrant; all: string[]; busy: boolean; /** 목록을 살펴보기 전이라 저장만 막음 */ locked?: boolean; onSave: (g: IPwGrant, change: boolean, notify: boolean) => Promise<void>; onCancel: () => void }
): React.ReactElement {
  const { graph, data, config, edit, all } = props;
  const [start0] = React.useState(nowSec);
  /** 이미 쓰는 중이면 끝나는 날과 이유만 바꾼다(선생님·반을 바꾸려면 거두고 새로) */
  const running = !!edit && edit.from <= start0;
  const [teachers, setTeachers] = React.useState(edit ? edit.teachers : []);
  const [list, setList] = React.useState<ITeacher[] | undefined>();
  const [listErr, setListErr] = React.useState<string | undefined>();
  const [tries, setTries] = React.useState(0);
  const [query, setQuery] = React.useState('');
  const [classes, setClasses] = React.useState<string[]>(edit ? edit.classes.filter((k) => all.indexOf(k) >= 0) : []);
  const [span, setSpan] = React.useState<Span>(edit ? 'custom' : 'd1');
  const [later, setLater] = React.useState(!!edit && !running);
  const [day, setDay] = React.useState(isoDay(edit ? edit.from : start0 + (isoTime(start0) >= '08' ? DAY : 0)));
  const [time, setTime] = React.useState(edit && !running ? isoTime(edit.from) : '08:00');
  const [endDay, setEndDay] = React.useState(isoDay(edit ? edit.until - 1 : start0));
  const [why, setWhy] = React.useState(edit ? edit.why || '' : '');
  const [notify, setNotify] = React.useState(true);
  const tellOff = pwTellOff(data);
  // 고친 것이 있으면 다른 탭·처음 화면으로 갈 때 묻는다(보내는 중은 목록 화면이 막음)
  const now0 = JSON.stringify([teachers, classes, span, later, later && day, later && time, span === 'custom' && endDay, why.trim()]);
  const [first] = React.useState(now0);
  useLeaveGuard(!props.busy && now0 !== first && 'dirty');

  React.useEffect(() => {
    if (running) return undefined;
    let live = true;
    setListErr(undefined);
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName || data.me.mail || '')
      .then((l) => live && setList(l))
      .catch((e) => live && setListErr(friendlyError(e)));
    return () => {
      live = false;
    };
  }, [graph, config, data.settings, data.me, running, tries]);

  const now = nowSec();
  // 바로 줄 때는 5분 앞서 시작한 것으로 적는다(이 기기 시계가 조금 빨라도 실행기가 '아직 시작 전'으로 보지 않게)
  const from = running ? edit!.from : later ? secOf(day, time) : Math.max(now - 300, dayStart(now));
  const endFixed = secOf(endDay);
  const until = from === undefined ? undefined : span === 'custom' ? (endFixed === undefined ? undefined : endFixed + DAY) : spanEnd(later ? from : now, span);
  const problem =
    from === undefined
      ? '시작하는 날과 시각을 확인해 주세요.'
      : until === undefined
        ? '끝나는 날을 확인해 주세요.'
        : later && !running && from < now + RESERVE_AHEAD
          ? "예약은 10분 뒤부터 할 수 있습니다. 바로 주려면 '지금 바로'를 골라 주세요."
          : grantProblem({ teachers, classes, from, until }, now, isStudentUpn);
  const grades = Array.from(new Set(all.map((k) => k.charAt(0))));
  const on = (k: string): boolean => classes.indexOf(k) >= 0;
  const ofGrade = (g: string): string[] => all.filter((k) => k.charAt(0) === g);
  const toggle = (ks: string[]): void => setClasses((c) => (ks.every((k) => c.indexOf(k) >= 0) ? c.filter((k) => ks.indexOf(k) < 0) : sortClasses(c.concat(ks))));
  const picked = data.students.filter((s) => on(clsKey(s.grade, s.cls)));
  const noMail = picked.filter((s) => !s.email).length;
  const found = list && query.trim() ? searchTeachers(list, query).filter((t) => !teachers.some((y) => y.email.toLowerCase() === t.email.toLowerCase())).slice(0, 8) : [];
  const gone = edit ? edit.teachers.filter((t) => !teachers.some((y) => y.email === t.email)).length : 0;

  const go = (): void => {
    if (problem || props.busy || props.locked || from === undefined || until === undefined) return;
    const g: IPwGrant = {
      id: edit ? edit.id : newGrantId(),
      teachers,
      classes: sortClasses(classes),
      from,
      until,
      ...(why.trim() ? { why: why.trim().slice(0, 100) } : {}),
      by: edit ? edit.by : shortName(data.me.displayName),
      byMail: edit ? edit.byMail : (data.me.mail || data.me.userPrincipalName || '').toLowerCase(),
      at: edit ? edit.at : new Date().toISOString()
    };
    props.onSave(g, !!edit, notify).catch(() => undefined);
  };

  return (
    <div>
      <h4 className={styles.mySetHead}>{running ? '⏳ 기간 바꾸기' : edit ? '⏰ 예약 고치기' : '🔑 새로 권한 주기'}</h4>
      {running ? (
        <p>
          <b>{names(edit!)}</b> · {classesText(classes, all)} · {dayText(edit!.from)}부터 쓰는 중
          <span className={styles.muted}> (선생님이나 반을 바꾸려면 거두고 새로 주세요)</span>
        </p>
      ) : (
        <>
          <div className={styles.txBox}>
            <div className={styles.panelTitle}>1. 누구에게 줄까요?</div>
            <p className={styles.muted} style={{ marginTop: 0 }}>담임이 아니어도 됩니다. 여러 분을 고를 수 있습니다.</p>
            <div className={styles.volNames}>
              {teachers.map((t) => (
                <span key={t.email} className={styles.volIn}>
                  {t.name} 선생님
                  <button type="button" className={styles.chipX} aria-label={`${t.name} 선생님 빼기`} disabled={props.busy} onClick={() => setTeachers((l) => l.filter((y) => y.email !== t.email))}>
                    ✕
                  </button>
                </span>
              ))}
            </div>
            <SearchBox placeholder="선생님 이름으로 찾아 더하기" value={query} onChange={(_, v) => setQuery(v || '')} disabled={props.busy} styles={{ root: { maxWidth: 340, marginTop: 8 } }} />
            {listErr && (
              <MessageBar messageBarType={MessageBarType.error} actions={<DefaultButton text="다시 시도" onClick={() => setTries((n) => n + 1)} />}>
                선생님 목록을 읽지 못했습니다. {listErr}
              </MessageBar>
            )}
            {!list && !listErr && query.trim() && <p className={styles.muted}>선생님 목록을 읽는 중…</p>}
            {found.length > 0 && (
              <div className={styles.volNames} style={{ marginTop: 8 }}>
                {found.map((t) => (
                  <button
                    key={t.id}
                    type="button"
                    className={styles.volClsBtn}
                    onClick={() => {
                      setTeachers((l) => l.concat([{ name: t.name, email: t.email }]));
                      setQuery('');
                    }}
                  >
                    + {t.name}
                    {t.dept ? ` · ${t.dept}` : ''}
                    {(list || []).filter((y) => y.name === t.name).length > 1 ? ` · ${t.email}` : ''}
                  </button>
                ))}
              </div>
            )}
            {list && query.trim() && !found.length && <p className={styles.muted}>찾는 선생님이 없거나 이미 골랐습니다.</p>}
          </div>
          <div className={styles.txBox}>
            <div className={styles.panelTitle}>2. 어느 학생까지인가요?</div>
            <div className={styles.volGradeRow}>
              <button type="button" className={`${styles.volClsBtn} ${all.length && all.every(on) ? styles.volOn : ''}`} aria-pressed={!!all.length && all.every(on)} disabled={props.busy} onClick={() => toggle(all)}>
                전체 학년
              </button>
              {grades.map((g) => (
                <button key={g} type="button" className={`${styles.volClsBtn} ${ofGrade(g).every(on) ? styles.volOn : ''}`} aria-pressed={ofGrade(g).every(on)} disabled={props.busy} onClick={() => toggle(ofGrade(g))}>
                  {g}학년 전체
                </button>
              ))}
            </div>
            {grades.map((g) => (
              <div key={g} className={styles.volGradeRow}>
                <b>{g}학년</b>
                {ofGrade(g).map((k) => (
                  <button key={k} type="button" className={`${styles.volClsBtn} ${on(k) ? styles.volOn : ''}`} aria-pressed={on(k)} aria-label={`${g}학년 ${k.slice(2)}반`} disabled={props.busy} onClick={() => toggle([k])}>
                    {k.slice(2)}반
                  </button>
                ))}
              </div>
            ))}
            <p className={styles.muted}>1·2학년 전체처럼 섞어 고를 수도 있습니다. 다시 누르면 꺼집니다.</p>
          </div>
        </>
      )}
      <div className={styles.txBox}>
        <div className={styles.panelTitle}>{running ? '언제까지로 바꿀까요?' : '3. 언제부터 언제까지인가요?'}</div>
        {!running && (
          <>
            <div className={styles.volGradeRow}>
              <b>시작</b>
              <Segment
                items={[
                  { key: 'now' as const, text: '지금 바로' },
                  { key: 'later' as const, text: '⏰ 예약' }
                ]}
                value={later ? 'later' : 'now'}
                onChange={(v) => setLater(v === 'later')}
              />
            </div>
            {later && (
              <div className={styles.filterRow}>
                <TextField label="시작하는 날" type="date" value={day} min={isoDay(now)} onChange={(_, v) => setDay(v || '')} disabled={props.busy} styles={{ root: { width: 170 } }} />
                <TextField label="시작 시각" type="time" step={600} value={time} onChange={(_, v) => setTime(v || '')} disabled={props.busy} styles={{ root: { width: 130 } }} />
              </div>
            )}
            <div className={styles.volGradeRow}>
              <b>기간</b>
              <Segment
                items={SPANS}
                value={span}
                onChange={(v) => {
                  // 직접 정하기로 바꾸면 지금 고른 기간의 끝에서 시작한다
                  if (v === 'custom' && until) setEndDay(isoDay(until - 1));
                  setSpan(v);
                }}
              />
            </div>
          </>
        )}
        <div className={styles.filterRow} style={{ alignItems: 'flex-end' }}>
          {span === 'custom' ? (
            <TextField label="끝나는 날" type="date" value={endDay} min={isoDay(from === undefined ? now : dayStart(Math.max(from, now)))} onChange={(_, v) => setEndDay(v || '')} disabled={props.busy} styles={{ root: { width: 170 } }} />
          ) : (
            <span>
              끝: <b>{until ? untilText(until) : '-'}</b>
            </span>
          )}
          <span className={styles.muted}>끝나는 날 밤 12시에 저절로 거둡니다.</span>
        </div>
        <TextField label="이유(안 적어도 됨)" placeholder="예: 1학년 디벗 활동 준비" value={why} maxLength={100} onChange={(_, v) => setWhy(v || '')} disabled={props.busy} styles={{ root: { maxWidth: 460 } }} />
      </div>
      {problem ? (
        <p className={styles.muted} role="status">
          {problem}
        </p>
      ) : (
        <div className={styles.eaSum} role="status">
          {names({ teachers })}이 {classesText(classes, all)} 학생 {picked.length - noMail}명의 비밀번호를 {from! > now ? fromText(from!) : '지금'}부터 {untilText(until!)}까지 바꿀 수 있습니다.
        </div>
      )}
      {!problem && noMail > 0 && <p className={styles.muted}>학생 명단에 MS 계정이 없는 {noMail}명은 빠집니다.</p>}
      <Checkbox label="선생님께 Teams 채팅으로 알리기(누르면 바로 보냄)" checked={notify && !tellOff} onChange={(_, c) => setNotify(!!c)} disabled={props.busy || !!tellOff} styles={{ root: { marginTop: 8 } }} />
      {gone > 0 && <p className={styles.muted}>뺀 선생님께는 알리지 않습니다.</p>}
      {props.locked && <p className={styles.muted}>권한 목록을 먼저 살펴봐야 저장할 수 있습니다. &apos;취소&apos;를 누르면 목록이 나옵니다(여기 적은 것은 저장되지 않습니다).</p>}
      <div className={styles.volFoot}>
        <button type="button" className={styles.volMain} disabled={!!problem || props.busy || props.locked} onClick={go}>
          {edit ? '바꾸기' : later ? '🔑 권한 예약하기' : '🔑 권한 주기'}
        </button>
        <button type="button" className={styles.folderBtn} disabled={props.busy} onClick={props.onCancel}>
          취소
        </button>
      </div>
    </div>
  );
}
