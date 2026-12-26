import * as React from 'react';
import { Checkbox, DefaultButton, Dropdown, Link, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { safeChatHtml } from './safeHtml';
import { Sheet, useSheetClose } from './Sheet';
import { IAppConfig, IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { ITeacher } from '../services/teachers';
import { shortName } from '../services/classify';
import { isoDate } from '../services/dates';
import { loadSchedule } from '../services/scheduleSource';
import { DAYS, IScheduleGrid } from '../services/schedule';
import { myRow, slotsOn } from '../services/today';
import { appTeacherNames, homonymLinks, resolveMyName } from '../services/names';
import { audit } from '../services/audit';
import { mayHaveArrived } from '../services/limits';
import { useLeaveWarning } from './useLeaveWarning';
import {
  Avail,
  DAY_COLUMNS,
  DAY_START,
  IDayColumn,
  IMeetingDraft,
  MAX_TITLE,
  STEP,
  busyAt,
  calendarErr,
  createMeeting,
  draftProblem,
  firstFree,
  fromMin,
  IAvailResult,
  loadAvailability,
  meetingHtml,
  meetingWhen,
  slotCount,
  slotsOf,
  toMin,
  weekdayIndex
} from '../services/meeting';
import { ExternalFluentLink } from './ExternalLink';

export interface INotifyResult {
  ok: number;
  fail: string[];
  /** 응답이 끊겨 이미 받았을 수 있는 분(다시 보내면 두 번 갈 수 있음) */
  maybe?: string[];
  /** 보내지 못한 분께만 다시 보내기 */
  retry?: () => Promise<INotifyResult>;
}

/** 보내지 못한 분께만 다시 보내기 단추. 이미 받았을 수 있는 분이 있으면 한 번 더 묻는다 */
export function RetryFailed(props: { sent: INotifyResult; onDone: (r: INotifyResult) => void; /** 보내는 중(창을 닫지 못하게) */ onBusy: (b: boolean) => void }): React.ReactElement {
  const { sent } = props;
  const [busy, setBusy] = React.useState(false);
  const [armed, setArmed] = React.useState(false);
  useLeaveWarning(busy);
  if (!sent.retry || !sent.fail.length) return <></>;
  const maybe = sent.maybe || [];
  const run = async (): Promise<void> => {
    if (maybe.length && !armed) {
      setArmed(true);
      return;
    }
    setBusy(true);
    props.onBusy(true);
    try {
      const r = await sent.retry!();
      props.onDone({ ...r, ok: sent.ok + r.ok });
    } finally {
      setBusy(false);
      props.onBusy(false);
      setArmed(false);
    }
  };
  return (
    <div style={{ marginTop: 10 }}>
      {armed && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }}>
          {maybe.join(', ')} 선생님은 응답이 끊겨 이미 받았을 수 있습니다. Teams 채팅에서 확인한 뒤, 받지 못한 것이 맞으면 다시 눌러 주세요.
        </MessageBar>
      )}
      <DefaultButton
        iconProps={{ iconName: 'Refresh' }}
        text={busy ? '보내는 중...' : armed ? '그래도 다시 보내기' : `보내지 못한 ${sent.fail.length}명께 다시 보내기`}
        disabled={busy}
        onClick={() => run()}
      />
    </div>
  );
}

interface IProps {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  attendees: ITeacher[];
  /** 채팅으로 알리기: 선생님 이름을 받아 글을 만드는 함수를 받아 보낸다 */
  notify: (html: (name: string) => string, onStep: (s: string) => void, withMessage: boolean) => Promise<INotifyResult>;
  /** 입력 칸에 써 둔 메시지(HTML)·파일 수: 있으면 '함께 보내기'를 보여 준다 */
  message?: string;
  fileCount?: number;
  /** 입력 칸 메시지를 함께 보낼 때 크기 문제(있으면 모임을 만들기 전에 막는다) */
  messageProblem?: () => string | undefined;
  onClose: () => void;
}

const LENGTHS = [10, 20, 30, 40, 50, 60, 90, 120];
const lenText = (m: number): string => (m < 60 ? `${m}분` : m % 60 ? `${Math.floor(m / 60)}시간 ${m % 60}분` : `${m / 60}시간`);
/** 한 사람씩 줄로 보여 줄 최대 인원(넘으면 합계 한 줄) */
const ROWS_MAX = 12;

/** 처음 고를 날짜·시각: 지금부터 30분 뒤(정시·반), 저녁·주말이면 다음 평일 15:00 */
function firstSlot(now: Date = new Date()): { date: string; start: string } {
  const t = now.getHours() * 60 + now.getMinutes();
  const next = Math.ceil((t + 30) / STEP) * STEP;
  const w = now.getDay();
  if (w >= 1 && w <= 5 && next <= 17 * 60) return { date: isoDate(now), start: fromMin(Math.max(next, 8 * 60)) };
  const d = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);
  while (d.getDay() === 0 || d.getDay() === 6) d.setDate(d.getDate() + 1);
  return { date: isoDate(d), start: '15:00' };
}

const AVAIL_TEXT: { [k: string]: string } = { '0': '비어 있음', '1': '미정', '2': '바쁨', '3': '부재중', '4': '다른 곳 근무', '?': '알 수 없음' };

export function MeetingSheet(props: IProps): React.ReactElement {
  const { graph, data, attendees } = props;
  const me = data.me;
  const myEmail = (me.mail || me.userPrincipalName || '').toLowerCase();
  const myName = shortName(me.displayName);
  const first = React.useMemo(() => firstSlot(), []);
  const [autoTitle] = React.useState(attendees.length === 1 ? `${attendees[0].name} 선생님과 협의` : '협의회');
  const [d, setD] = React.useState<IMeetingDraft>(() => ({
    title: autoTitle,
    date: first.date,
    start: first.start,
    minutes: 30,
    online: false,
    location: '',
    note: ''
  }));
  const [chat, setChat] = React.useState(true);
  const hasMessage = !!props.message || !!props.fileCount;
  const [withMessage, setWithMessage] = React.useState(true);
  const [grid, setGrid] = React.useState<IScheduleGrid | null>();
  const [availOn, setAvailOn] = React.useState(false);
  const [avail, setAvail] = React.useState<{ [email: string]: Avail[] }>();
  const [why, setWhy] = React.useState<Pick<IAvailResult, 'why' | 'code' | 'noMailbox'>>({ why: {}, code: {}, noMailbox: [] });
  const [availErr, setAvailErr] = React.useState<string>();
  const [availBusy, setAvailBusy] = React.useState(false);
  const [phase, setPhase] = React.useState<'edit' | 'saving' | 'done'>('edit');
  const [step, setStep] = React.useState('');
  const [err, setErr] = React.useState<string>();
  const [result, setResult] = React.useState<{ joinUrl?: string; webLink?: string; sent?: INotifyResult; notifyErr?: string }>();
  // 모임을 만들고 알리는 동안 창을 닫으면 일부만 알림이 가니 한 번 묻는다(M-29)
  useLeaveWarning(phase === 'saving');
  const [retrying, setRetrying] = React.useState(false);

  // 부모가 다시 그려질 때마다 새 배열이 와도 같은 사람이면 다시 읽지 않는다
  const who = attendees.map((t) => `${t.name}|${t.email.toLowerCase()}|${(t.upn || '').toLowerCase()}`).join(',');
  const people = React.useMemo(
    () =>
      [{ name: myName, email: myEmail, upn: (me.userPrincipalName || '').toLowerCase(), me: true }].concat(
        attendees.map((t) => ({ name: t.name, email: t.email.toLowerCase(), upn: (t.upn || '').toLowerCase(), me: false }))
      ),
    [who, myName, myEmail, me.userPrincipalName]
  );
  const set = (patch: Partial<IMeetingDraft>): void => setD((x) => ({ ...x, ...patch }));

  // 시간표(교사 시간표)
  React.useEffect(() => {
    loadSchedule(graph, props.config, data)
      .then((s) => setGrid(s.teacher || null))
      .catch(() => setGrid(null));
  }, [graph]);

  // Outlook 바쁜 시간: 한 번 켜면 날짜가 바뀔 때마다 다시 읽는다
  React.useEffect(() => {
    if (!availOn || !/^\d{4}-\d{2}-\d{2}$/.test(d.date)) return;
    let live = true;
    setAvailBusy(true);
    setAvailErr(undefined);
    loadAvailability(
      graph,
      people.map((p) => ({ email: p.email, upn: p.upn })),
      d.date
    )
      .then((a) => {
        if (!live) return;
        setAvail(a.avail);
        setWhy({ why: a.why, code: a.code, noMailbox: a.noMailbox });
      })
      .catch((e) => {
        if (!live) return;
        setAvail(undefined);
        setWhy({ why: {}, code: {}, noMailbox: [] });
        setAvailErr(calendarErr(e));
        setAvailOn(false);
      })
      .then(() => live && setAvailBusy(false))
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [availOn, d.date, people]);

  const problem = draftProblem(d);
  const day = weekdayIndex(d.date);
  const busyNow = avail ? busyAt(avail, d.start, d.minutes) : [];
  const nameOf = (email: string): string => (people.find((p) => p.email === email) || { name: email }).name;
  // 일정을 읽지 못한 분(이유와 함께)
  const unknownPeople = avail ? people.filter((p) => !!why.why[p.email]) : [];
  const allUnknown = unknownPeople.length > 0 && unknownPeople.length === people.length;
  // 이유별로 묶기(같은 이유는 한 줄)
  const byWhy: { why: string; names: string[] }[] = [];
  unknownPeople.forEach((p) => {
    const w = why.why[p.email];
    let g = byWhy.find((x) => x.why === w);
    if (!g) {
      g = { why: w, names: [] };
      byWhy.push(g);
    }
    g.names.push(p.me ? '나' : p.name);
  });
  const invitesMissed = people.filter((p) => !p.me && why.noMailbox.indexOf(p.email) >= 0);
  // 고른 시각 뒤로 가장 가까운 빈 시간, 없으면 아침 8시부터
  const suggest = avail && busyNow.length ? firstFree(avail, d.minutes, toMin(d.start)) || firstFree(avail, d.minutes, 8 * 60) : undefined;

  const create = async (): Promise<void> => {
    if (problem || phase !== 'edit') return;
    const msgProblem = chat && hasMessage && withMessage && props.messageProblem ? props.messageProblem() : undefined;
    if (msgProblem) {
      setErr(msgProblem);
      return;
    }
    setErr(undefined);
    setPhase('saving');
    setStep('모임을 만드는 중... (처음 한 번 권한 확인 창이 뜰 수 있습니다)');
    let r: Awaited<ReturnType<typeof createMeeting>>;
    try {
      r = await createMeeting(
        graph,
        d,
        attendees.map((t) => ({ name: t.displayName || t.name, email: t.email }))
      );
    } catch (e) {
      // 응답만 끊겼으면 일정·초대는 이미 갔을 수 있다: 그대로 다시 누르면 두 번 생긴다
      setErr(
        mayHaveArrived(e)
          ? '응답이 끊겨 모임이 이미 만들어졌을 수 있습니다(초대도 갔을 수 있음). Outlook 일정에서 확인한 뒤, 없을 때만 다시 눌러 주세요.'
          : calendarErr(e)
      );
      setPhase('edit');
      setStep('');
      return;
    }
    // 모임은 만들어졌다. 여기서부터 실패해도 '만들기' 화면으로 돌아가지 않는다(다시 누르면 일정이 두 번 생김)
    // 관리자 기록에 모임 제목은 남기지 않는다(M-38)
    audit('chat', '모임 예약', attendees.length, meetingWhen(d));
    let sent: INotifyResult | undefined;
    let notifyErr: string | undefined;
    if (chat) {
      setStep('채팅으로 알리는 중...');
      try {
        sent = await props.notify((name) => meetingHtml({ d, joinUrl: r.joinUrl, name, count: attendees.length + 1 }), setStep, hasMessage && withMessage);
      } catch (e) {
        notifyErr = friendlyError(e);
      }
    }
    setResult({ joinUrl: r.joinUrl, webLink: r.webLink, sent, notifyErr });
    setPhase('done');
    setStep('');
  };

  const many = people.length > ROWS_MAX;
  const shown = many ? [] : people;

  // ---------------- 시간표(교시별 수업)
  const periods = grid ? grid.periods : 0;
  // 같은 이름 선생님이면 이메일(담임 명단·연결표)로 괄호 이름을 정해 그 줄을 쓴다(모르면 줄 없음)
  const knownNames = grid ? appTeacherNames(data).concat(grid.rows.map((r) => r.name)) : [];
  const rowOf = (p: { name: string; email: string; upn?: string }): ReturnType<typeof myRow> => {
    if (!grid) return undefined;
    const w = resolveMyName({ displayName: p.name, mail: p.email, userPrincipalName: p.upn }, knownNames, data.homerooms, homonymLinks(data.settings));
    return w.unknown ? undefined : myRow(grid, w.name, w.homonyms);
  };
  const classes = (p: { name: string; email: string }): { [p: number]: string } => {
    const out: { [p: number]: string } = {};
    if (!grid || day < 0) return out;
    slotsOn(rowOf(p), day).forEach((s) => (out[s.period] = s.text));
    return out;
  };
  const table = grid && day >= 0 ? people.map((p) => ({ ...p, has: !!rowOf(p), cls: classes(p) })) : [];
  // 교시 칸과 Outlook 시간 칸을 위아래로 맞춘다(DAY_COLUMNS: 아침·1~4교시·점심·5~7교시, 30분 칸 기준)
  const hm = (m: number): string => `${Math.floor(m / 60)}:${String(m % 60).padStart(2, '0')}`;
  const span = (c: IDayColumn): number => (c.to - c.from) / STEP;
  const colGroup = (
    <colgroup>
      <col className={styles.mtWhoCol} />
      {Array.from({ length: slotCount() }, (_, i) => (
        <col key={i} />
      ))}
    </colgroup>
  );
  const colHead = (c: IDayColumn, free: boolean): React.ReactElement => (
    <th key={c.label} colSpan={span(c)} className={`${free ? styles.mtFreeHead : ''} ${c.period ? '' : styles.mtGapHead}`}>
      {c.label}
      <span className={styles.mtHourText}>
        {hm(c.from)}~<wbr />
        {hm(c.to)}
      </span>
    </th>
  );
  const freeAll = Array.from({ length: periods }, (_, i) => i + 1).filter((per) => table.every((r) => !r.cls[per]));

  // ---------------- Outlook 일정 칸
  const sel = slotsOf(d.start, d.minutes);
  const cols = Array.from({ length: slotCount() }, (_, i) => i);
  const cell = (a: Avail | undefined, i: number, key: string): React.ReactElement => (
    <td
      key={key}
      className={`${styles.mtSlot} ${styles[`mtA${a === '?' || !a ? 'x' : a}`] || ''} ${sel.indexOf(i) >= 0 ? styles.mtSel : ''}`}
      title={`${fromMin(DAY_START + i * STEP)} ${AVAIL_TEXT[a || '?']}`}
      onClick={() => phase === 'edit' && set({ start: fromMin(DAY_START + i * STEP) })}
    />
  );

  const typed = phase === 'edit' && !!((d.note || '').trim() || (d.location || '').trim() || d.title !== autoTitle);
  const [close, closeEl] = useSheetClose(typed, props.onClose);
  const footer =
    phase === 'done' ? (
      <PrimaryButton text="닫기" disabled={retrying} onClick={props.onClose} />
    ) : (
      <>
        <PrimaryButton text={phase === 'saving' ? '만드는 중...' : '📅 모임 만들기'} disabled={!!problem || phase !== 'edit'} onClick={() => create()} />
        <DefaultButton text="취소" disabled={phase === 'saving'} onClick={close} />
      </>
    );

  return (
    <Sheet title="📅 모임 예약" onClose={close} busy={phase === 'saving' || retrying} width={760} footer={footer}>
      {phase === 'done' && result ? (
        <div>
          <MessageBar messageBarType={(result.sent && result.sent.fail.length) || result.notifyErr ? MessageBarType.warning : MessageBarType.success} isMultiline>
            <b>{d.title}</b> 모임을 만들었습니다 ({meetingWhen(d)}). {attendees.length - invitesMissed.length}명께 Outlook 초대가 갔습니다.
            {invitesMissed.length > 0 && ` ${invitesMissed.map((p) => p.name).join(', ')} 선생님은 Outlook 메일함이 없어 초대가 가지 않았을 수 있습니다.`}
            {result.sent && ` 채팅 알림${hasMessage && withMessage ? '(입력 칸 메시지와 함께)' : ''} ${result.sent.ok}명.`}
            {result.sent && result.sent.fail.length > 0 && ` 채팅을 못 보낸 분: ${result.sent.fail.join(', ')}`}
            {result.notifyErr && ` 다만 채팅 알림은 보내지 못했습니다: ${result.notifyErr} 모임을 다시 만들지 말고, 필요하면 채팅으로 따로 알려 주세요.`}
          </MessageBar>
          {result.sent && <RetryFailed sent={result.sent} onDone={(sent) => setResult((x) => (x ? { ...x, sent } : x))} onBusy={setRetrying} />}
          <p>
            {result.joinUrl && (
              <ExternalFluentLink href={result.joinUrl}>
                🎥 Teams 모임 참가 링크
              </ExternalFluentLink>
            )}
            {result.joinUrl && result.webLink && ' · '}
            {result.webLink && (
              <ExternalFluentLink href={result.webLink}>
                📆 Outlook에서 일정 보기·고치기
              </ExternalFluentLink>
            )}
          </p>
          <p className={styles.muted}>시간을 바꾸거나 취소하려면 Outlook(또는 Teams 일정)에서 이 모임을 열어 주세요. 바꾸면 참석자에게 다시 알림이 갑니다.</p>
        </div>
      ) : (
        <div>
          <p className={styles.muted} style={{ marginTop: 0 }}>
            받는 분: <b>{attendees.map((t) => t.name).join(', ')}</b> ({attendees.length}명) · 내 Outlook 일정에 모임이 생기고 받는 분께 초대가 갑니다.
          </p>
          <TextField label="모임 제목" value={d.title} onChange={(_, v) => set({ title: v || '' })} disabled={phase !== 'edit'} maxLength={MAX_TITLE} />
          <div className={styles.mtRow}>
            <TextField label="날짜" type="date" value={d.date} onChange={(_, v) => set({ date: v || '' })} disabled={phase !== 'edit'} styles={{ root: { width: 160 } }} />
            <TextField label="시작" type="time" step={600} value={d.start} onChange={(_, v) => set({ start: v || '' })} disabled={phase !== 'edit'} styles={{ root: { width: 120 } }} />
            <Dropdown
              label="길이"
              selectedKey={d.minutes}
              options={LENGTHS.map((m) => ({ key: m, text: lenText(m) }))}
              onChange={(_, o) => o && set({ minutes: Number(o.key) })}
              disabled={phase !== 'edit'}
              styles={{ root: { width: 120 } }}
            />
            <TextField label="장소 (선택)" placeholder="예: 2층 협의실" value={d.location} onChange={(_, v) => set({ location: v || '' })} disabled={phase !== 'edit'} styles={{ root: { flex: '1 1 160px' } }} />
          </div>
          {!problem && <div className={styles.mtWhen}>🕒 {meetingWhen(d)}</div>}

          {/* ---------------- 시간표 ---------------- */}
          <div className={styles.mtSection}>
            <div className={styles.mtSecTitle}>
              🏫 그날 수업 {day >= 0 ? `(${DAYS[day]}요일, 교사 시간표)` : ''}
              {grid && day >= 0 && freeAll.length > 0 && (
                <span className={styles.mtHint}>
                  모두 수업 없는 교시: <b>{freeAll.map((p) => `${p}교시`).join(', ')}</b>
                </span>
              )}
            </div>
            {grid === undefined && <Spinner size={SpinnerSize.small} label="시간표를 읽는 중..." />}
            {grid === null && <p className={styles.muted}>시간표를 읽지 못했습니다. 시간 고르기에는 지장이 없습니다.</p>}
            {grid && day < 0 && <p className={styles.muted}>주말에는 수업이 없습니다.</p>}
            {grid && day >= 0 && (
              <div className={styles.tableWrap}>
                <table className={`${styles.table} ${styles.mtTable} ${styles.mtAligned}`}>
                  {colGroup}
                  <thead>
                    <tr>
                      <th>선생님</th>
                      {DAY_COLUMNS.map((c) => colHead(c, !!c.period && freeAll.indexOf(c.period) >= 0))}
                    </tr>
                  </thead>
                  <tbody>
                    {many ? (
                      <tr>
                        <td>수업 있는 분</td>
                        {DAY_COLUMNS.map((c) => {
                          if (!c.period) return <td key={c.label} colSpan={span(c)} className={styles.mtGapCell} />;
                          const per = c.period;
                          const who = table.filter((r) => r.cls[per]).map((r) => r.name);
                          return (
                            <td key={c.label} colSpan={span(c)} title={who.join(', ')} className={who.length ? styles.mtBusyCell : styles.mtFreeCell}>
                              {who.length ? `${who.length}명` : '—'}
                            </td>
                          );
                        })}
                      </tr>
                    ) : (
                      table.map((r) => (
                        <tr key={r.email}>
                          <td>
                            {r.me ? '나' : r.name}
                            {!r.has && <span className={styles.muted}> (시간표에 없음)</span>}
                          </td>
                          {DAY_COLUMNS.map((c) =>
                            c.period ? (
                              <td key={c.label} colSpan={span(c)} className={r.cls[c.period] ? styles.mtBusyCell : styles.mtFreeCell}>
                                {r.cls[c.period] || ''}
                              </td>
                            ) : (
                              <td key={c.label} colSpan={span(c)} className={styles.mtGapCell} />
                            )
                          )}
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            )}
          </div>

          {/* ---------------- Outlook 일정 ---------------- */}
          <div className={styles.mtSection}>
            <div className={styles.mtSecTitle}>
              📆 Outlook 일정 (08:00~17:00)
              {!availOn && !avail && (
                <button type="button" className={styles.pillBtn} disabled={phase !== 'edit'} onClick={() => setAvailOn(true)}>
                  바쁜 시간 보기
                </button>
              )}
              {availBusy && <Spinner size={SpinnerSize.xSmall} />}
            </div>
            {availErr && (
              <MessageBar messageBarType={MessageBarType.warning} isMultiline onDismiss={() => setAvailErr(undefined)}>
                {availErr}
              </MessageBar>
            )}
            {!avail && !availErr && !availOn && <p className={styles.muted}>누르면 선생님들의 Outlook 일정에서 바쁜 시간을 보여 줍니다(일정 내용은 보이지 않음).</p>}
            {avail && (
              <>
                <div className={styles.tableWrap}>
                  <table className={`${styles.mtTimeline} ${styles.mtAligned}`}>
                    {colGroup}
                    <thead>
                      <tr>
                        <th />
                        {DAY_COLUMNS.map((c) => colHead(c, false))}
                      </tr>
                    </thead>
                    <tbody>
                      {many ? (
                        <tr>
                          <td className={styles.mtWho}>바쁜 분</td>
                          {cols.map((i) => {
                            const n = people.filter((p) => avail[p.email] && ['1', '2', '3'].indexOf(avail[p.email][i]) >= 0).length;
                            return (
                              <td
                                key={i}
                                className={`${styles.mtSlot} ${n ? styles.mtA2 : styles.mtA0} ${sel.indexOf(i) >= 0 ? styles.mtSel : ''}`}
                                title={`${fromMin(DAY_START + i * STEP)} 바쁜 분 ${n}명`}
                                onClick={() => phase === 'edit' && set({ start: fromMin(DAY_START + i * STEP) })}
                              >
                                {n || ''}
                              </td>
                            );
                          })}
                        </tr>
                      ) : (
                        shown.map((p) => (
                          <tr key={p.email}>
                            <td
                              className={styles.mtWho}
                              title={why.why[p.email] ? `${p.email}\n${why.why[p.email]}${why.code[p.email] && why.code[p.email] !== 'empty' ? ` (${why.code[p.email]})` : ''}` : p.email}
                            >
                              {p.me ? '나' : p.name}
                              {why.why[p.email] && <span aria-label="일정을 읽지 못함"> ⚠</span>}
                            </td>
                            {cols.map((i) => cell(avail[p.email] ? avail[p.email][i] : '?', i, `${p.email}${i}`))}
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
                <div className={styles.mtLegend}>
                  <span className={`${styles.mtKey} ${styles.mtA2}`} /> 바쁨 <span className={`${styles.mtKey} ${styles.mtA1}`} /> 미정 <span className={`${styles.mtKey} ${styles.mtA3}`} /> 부재중{' '}
                  <span className={`${styles.mtKey} ${styles.mtAx}`} /> 알 수 없음{unknownPeople.length > 0 && !many && ' (이름 옆 ⚠ = 일정을 읽지 못한 분)'} <span className={`${styles.mtKey} ${styles.mtSel}`} /> 고른 시간 · 칸을 누르면 그 시각으로 바뀝니다.
                </div>
                {!problem &&
                  (busyNow.length ? (
                    <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                      이 시간에 일정이 있는 분: {busyNow.map(nameOf).join(', ')}
                      {suggest && (
                        <>
                          {' '}
                          · {unknownPeople.length ? '일정을 읽은 분 기준, 모두 비는 시간' : '모두 비는 시간'} <b>{suggest}</b> <Link onClick={() => set({ start: suggest })}>이 시간으로</Link>
                        </>
                      )}
                    </MessageBar>
                  ) : allUnknown ? undefined : (
                    <p className={styles.okText}>
                      {unknownPeople.length ? '일정을 확인한 분은 고른 시간에 모두 비어 있습니다.' : '✅ 고른 시간에 모두 Outlook 일정이 비어 있습니다.'}
                    </p>
                  ))}
                {unknownPeople.length > 0 && (
                  <MessageBar messageBarType={allUnknown ? MessageBarType.warning : MessageBarType.info} isMultiline>
                    <div>
                      <b>{allUnknown ? 'Outlook 일정을 하나도 읽지 못했습니다. 모두 직접 확인해 주세요.' : 'Outlook 일정을 확인하지 못한 분이 있습니다. 이 분들은 직접 확인해 주세요.'}</b>
                    </div>
                    {byWhy.map((g) => (
                      <div key={g.why}>
                        · {g.why}: <b>{g.names.slice(0, 8).join(', ')}</b>
                        {g.names.length > 8 ? ` 외 ${g.names.length - 8}명` : ''}
                      </div>
                    ))}
                    {invitesMissed.length > 0 && (
                      <div>
                        메일함이 없는 계정에는 Outlook 초대가 가지 않습니다. 받는 분을 다시 고를 때 같은 이름의 다른 계정(평소 쓰는 계정)이 있으면 그 계정을 골라 주세요.
                      </div>
                    )}
                  </MessageBar>
                )}
              </>
            )}
          </div>

          <TextField label="내용 (선택)" multiline rows={3} placeholder="예: 2학기 평가 계획 협의, 자료를 미리 봐 주세요." value={d.note} onChange={(_, v) => set({ note: v || '' })} disabled={phase !== 'edit'} />
          <div className={styles.mtRow} style={{ marginTop: 10 }}>
            <Checkbox label="Teams 온라인 모임으로 (참가 링크 만들기)" checked={d.online} onChange={(_, v) => set({ online: !!v })} disabled={phase !== 'edit'} />
            <Checkbox label={attendees.length > 1 ? '선생님마다 1:1 채팅으로도 알리기' : '채팅으로도 알리기'} checked={chat} onChange={(_, v) => setChat(!!v)} disabled={phase !== 'edit'} />
          </div>
          {chat && hasMessage && (
            <div style={{ marginTop: 10 }}>
              <Checkbox
                label={`입력 칸에 쓴 메시지${props.fileCount ? `·파일 ${props.fileCount}개` : ''}도 함께 보내기 (메시지 다음에 모임 안내가 갑니다)`}
                checked={withMessage}
                onChange={(_, v) => setWithMessage(!!v)}
                disabled={phase !== 'edit'}
              />
              {withMessage && props.message && (
                <div className={`${styles.chatPreviewBody} ${styles.pollMsg}`} dangerouslySetInnerHTML={{ __html: safeChatHtml(props.message) }} />
              )}
            </div>
          )}
          {problem && d.title.trim() && <p className={styles.badText}>{problem}</p>}
          {err && (
            <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 10 } }}>
              {err}
            </MessageBar>
          )}
          {step && <Spinner size={SpinnerSize.small} label={step} styles={{ root: { marginTop: 10, justifyContent: 'flex-start' } }} labelPosition="right" />}
          <p className={styles.muted}>처음 쓸 때 일정 권한(Calendars.ReadWrite)을 묻는 창이 뜰 수 있습니다. &lsquo;관리자 승인 필요&rsquo;가 보이면 관리자에게 알려 주세요.</p>
        </div>
      )}
      {closeEl}
    </Sheet>
  );
}
