import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, IAppConfig, IAppData } from '../services/config';
import { ITeacher, loadTeacherList, teacherSource } from '../services/teachers';
import { Graph, friendlyError } from '../services/graph';
import { loadSchedule } from '../services/scheduleSource';
import { ISlot } from '../services/schedule';
import { dayName, isCancelledLine, myChangeNotices, myDutiesView, myRowView, offEventName, slotsOn, targetDay, uncancelled } from '../services/today';
import { DutyStore, IMyDuty, dayLabel, rosterNames, slotDesc } from '../services/duty';
import { HOMONYM_ME_MSG, HOMONYM_SHARED_MSG, HOMONYM_TAG, myTeacherName } from '../services/names';
import { cardHomonym } from '../services/access';
import { userGet, userSet } from '../services/store';
import { IMeal, INeisEvent, hasNeis, loadMeals } from '../services/neis';
import { IStoredCal, directCalendarKey, hasCalendar, loadCalendarEvents, storedCalLoader } from '../services/schoolCal';
import { readJson } from '../services/store';
import { ITrainState, TrainingStore, dday, isTarget, needsAction, startedBy, statusOf } from '../services/training';
import { isoDate } from '../services/dates';
import { currentSchoolYear } from '../services/classify';

/** 처음 화면 맨 위 카드: 오늘(주말이면 다음 월요일) 내 수업·바뀐 수업·내 당번 */

/** who = 같은 이름 선생님이 있어 누구인지 모름 */
type Part<T> = { st: 'loading' } | { st: 'ok'; v: T } | { st: 'error' } | { st: 'none' } | { st: 'who' };

export interface ITodayCardProps {
  graph: Graph;
  config: IAppConfig;
  data: IAppData;
  myName: string;
  /** 지도 당번 기능을 쓸 수 있는 사람만 당번 칸을 본다 */
  showDuty: boolean;
  /** 쓸 수 있는 기능이면 '전체 보기' 단추 */
  canOpen: (key: string) => boolean;
  onOpen: (key: string) => void;
  /** 채팅 링크(today)로 열었으면 접혀 있어도 펼쳐서 보여 준다 */
  forceOpen?: boolean;
  /** 선생님이 닫아 둔 칸(처음 화면 ⚙️ 내 설정에서 고름) */
  hidden: string[];
  /**
   * 카드에 '⚠ 같은 이름'이 보이는지 알린다(unknown = 누구인지 몰라 '위 안내를 확인해 주세요', shared = 기본 이름만 적힌 칸).
   * 받으면 처음 화면 맨 위 안내에 그 문구를 띄운다(C4). 없으면 카드 아래에 직접 보인다
   */
  onHomonym?: (h: { unknown: boolean; shared: boolean }) => void;
}

/** 오늘 한눈에 칸(⚙️ 내 설정에서 켜고 끔) */
export const TODAY_BOXES: { k: string; t: string }[] = [
  { k: 'classes', t: '📚 내 수업' },
  { k: 'changes', t: '📅 바뀐 수업' },
  { k: 'duty', t: '🧹 내 당번' },
  { k: 'training', t: '📜 낼 연수증' },
  { k: 'week', t: '🏫 이번 주 학사일정' },
  { k: 'meal', t: '🍚 급식' }
];

/** 그날이 든 주 월~금 */
function weekOf(date: string): { from: string; to: string } {
  const d = new Date(`${date}T00:00:00`);
  const mon = new Date(d);
  mon.setDate(d.getDate() - ((d.getDay() + 6) % 7));
  const fri = new Date(mon);
  fri.setDate(mon.getDate() + 4);
  const f = (x: Date): string => `${x.getFullYear()}-${String(x.getMonth() + 1).padStart(2, '0')}-${String(x.getDate()).padStart(2, '0')}`;
  return { from: f(mon), to: f(fri) };
}

/** 기본 이름만 적힌 같은 이름 칸(두 분 모두에게 보임): 카드 안에서는 짧게, 긴 안내는 카드 아래 한 번 */
function SharedTag(): React.ReactElement {
  return (
    <span className={styles.muted} title={HOMONYM_SHARED_MSG}>
      {' '}
      {HOMONYM_TAG}
    </span>
  );
}

export function TodayCard(props: ITodayCardProps): React.ReactElement {
  const { graph, config, data, myName, showDuty } = props;
  const [folded, setFolded] = React.useState<boolean>(!props.forceOpen && !!userGet('todayFolded'));
  // 선생님마다 보고 싶은 칸만(처음 화면 ⚙️ 내 설정, 사용자 설정에 저장)
  const hidden = props.hidden;
  const shows = (k: string): boolean => hidden.indexOf(k) < 0;
  const target = React.useMemo(() => targetDay(), []);
  const [classes, setClasses] = React.useState<Part<{ slots: ISlot[]; shared?: boolean }>>({ st: 'loading' });
  const [changes, setChanges] = React.useState<Part<string[]>>({ st: 'loading' });
  const [duties, setDuties] = React.useState<Part<IMyDuty[]>>({ st: 'loading' });
  const [meals, setMeals] = React.useState<Part<IMeal[]> & { msg?: string }>({ st: 'loading' });
  const [week, setWeek] = React.useState<Part<INeisEvent[]> & { msg?: string }>({ st: 'loading' });
  const [certs, setCerts] = React.useState<Part<ITrainState[]>>({ st: 'loading' });
  const showTraining = props.canOpen('training');
  const neis = data.settings.neis;
  const showMeal = hasNeis(neis);
  const showWeek = hasCalendar(neis, data.settings.schoolCal);

  React.useEffect(() => {
    if (folded) return undefined;
    let alive = true;
    const put = <T,>(set: (p: Part<T>) => void): ((p: Part<T>) => void) => (p: Part<T>): void => {
      if (alive) set(p);
    };
    if (shows('classes')) loadSchedule(graph, config, data)
      .then((s) => {
        // 같은 이름 선생님이 있으면 괄호까지 같은 줄이 내 줄. 기본 이름만 적힌 줄은 놓치지 않게 두 분 모두에게 보인다(⚠ 같은 이름)
        const who = myTeacherName(data, s.teacher ? s.teacher.rows.map((r) => r.name) : []);
        const r = myRowView(s.teacher, who);
        put(setClasses)(r ? { st: 'ok', v: { slots: slotsOn(r.row, target.day), shared: r.shared } } : { st: who.unknown ? 'who' : 'none' });
      })
      .catch(() => put(setClasses)({ st: 'error' }));
    if (shows('changes')) myChangeNotices(graph, config, target.date, [data.me.mail || '', data.me.userPrincipalName])
      .then((v) => put(setChanges)({ st: 'ok', v }))
      .catch(() => put(setChanges)({ st: 'error' }));
    if (showMeal && neis && shows('meal')) {
      loadMeals(neis, target.date)
        .then((v) => put(setMeals)({ st: 'ok', v: v.filter((m) => m.kind !== '조식') }))
        .catch((e) => alive && setMeals({ st: 'error', msg: friendlyError(e) }));
    }
    // 휴업일이면 내 수업을 접으므로 '이번 주 학사일정' 칸을 닫아 두었어도 읽는다
    if (showWeek && (shows('week') || shows('classes'))) {
      const w = weekOf(target.date);
      loadCalendarEvents(neis, data.settings.schoolCal, w.from, w.to, storedCalLoader((rel) => readJson<IStoredCal>(graph, data.settingsLoc, rel), data.settings.schoolCal && data.settings.schoolCal.file))
        .then((r) => {
          const v = Object.keys(r.ev).sort().map((d) => r.ev[d]);
          if (alive) setWeek(!v.length && r.warn.length ? { st: 'error', msg: r.warn.join(' ') } : { st: 'ok', v, msg: r.warn.join(' ') || undefined });
        })
        .catch((e) => alive && setWeek({ st: 'error', msg: friendlyError(e) }));
    }
    if (showTraining && shows('training')) {
      const me = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
      // 처음 화면을 열 때마다 읽지 않게 몇 분 안에 읽은 목록은 그대로 쓴다. '모든 선생님' 대상은 연수증 제출 화면과 같은 선생님 명단으로 판단
      const year = currentSchoolYear();
      Promise.all([
        new TrainingStore(graph, data.settingsLoc, data.driveId).listOpen(year, true),
        loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName).catch(() => [] as ITeacher[])
      ])
        .then(([r, ts]) => {
          const all = ts.length ? ts.map((t) => t.email) : undefined;
          put(setCerts)({
            st: 'ok',
            v: r.items.filter((x) => x.t.required && !x.t.closed && startedBy(x.t, isoDate()) && isTarget(x.t, me, all) && needsAction(statusOf(x, me))).sort((a, b) => (a.t.end < b.t.end ? -1 : 1))
          });
        })
        .catch(() => put(setCerts)({ st: 'error' }));
    }
    if (showDuty && shows('duty')) {
      new DutyStore(graph, data.settingsLoc, data.settings.files && data.settings.files.duty)
        .load()
        .then((b) => {
          if (!b) return put(setDuties)({ st: 'none' });
          // 당번 '선생님' 시트의 괄호 이름+이메일도 '나' 정하기에 쓴다(C7)
          const who = myTeacherName(data, rosterNames(b.days).concat(b.teachers.map((t) => t.name)), b.teachers);
          const v = myDutiesView(b.days, who, target.date).filter((d) => d.date === target.date);
          put(setDuties)(who.unknown && !v.length ? { st: 'who' } : { st: 'ok', v });
        })
        .catch(() => put(setDuties)({ st: 'error' }));
    }
    return () => {
      alive = false;
    };
  }, [folded, graph, config, data, myName, showDuty, showMeal, showWeek, showTraining, target, hidden.join(','), directCalendarKey()]);

  // 맨 위 안내 조건(C4)은 서비스 함수 하나로(처음 화면과 같은 규칙, 테스트: homonymEdge)
  const hc = cardHomonym(folded, classes, duties);
  const homUnknown = hc.unknown;
  const homShared = hc.shared;
  const onHomonym = props.onHomonym;
  React.useEffect(() => {
    if (onHomonym) onHomonym({ unknown: homUnknown, shared: homShared });
  }, [onHomonym, homUnknown, homShared]);

  const fold = (v: boolean): void => {
    setFolded(v);
    userSet('todayFolded', v);
  };

  const dn = dayName(target);
  /** 학사일정에 쉬는 날(재량휴업일·방학)로 든 날이면 그 이름: 학기 시간표를 그날 수업으로 보이지 않는다 */
  const schoolOff = week.st === 'ok' ? offEventName(week.v, target.date) : undefined;
  const title = target.ahead ? `🗓️ ${dn} 미리 보기` : '📌 오늘 한눈에';
  if (folded) {
    return (
      <button type="button" className={styles.todayFolded} onClick={() => fold(false)} title="펼치기">
        {title} · {dayLabel(target.date)} <span className={styles.muted}>펼치기 ▾</span>
      </button>
    );
  }

  const more = (key: string, label: string): React.ReactNode =>
    props.canOpen(key) ? (
      <button type="button" className={styles.todayMore} onClick={() => props.onOpen(key)}>
        {label} →
      </button>
    ) : null;

  const wait = <span className={styles.muted}>불러오는 중…</span>;
  const failed = <span className={styles.muted}>불러오지 못했습니다.</span>;

  return (
    <section className={styles.today} aria-label={title}>
      <div className={styles.todayHead} onClick={() => fold(true)} title="누르면 접힙니다">
        <h3>
          {title} <span className={styles.todayDate}>{dayLabel(target.date)}</span>
        </h3>
        <span className={styles.todayHeadBtns}>
          <button type="button" className={styles.todayFold} onClick={() => fold(true)} title="접어 두면 다음에도 접힌 채로 보입니다">
            접기 ▴
          </button>
        </span>
      </div>
      {target.off && <div className={styles.muted} style={{ margin: '0 0 8px' }}>오늘은 쉬는 날({target.off})이라 다음 수업일을 보여 드립니다.</div>}
      <div className={styles.todayGrid}>
        {shows('classes') && (
        <div className={styles.todayBox}>
          <h4>📚 {target.ahead ? dn : '오늘'} 내 수업</h4>
          {schoolOff && <span className={styles.muted}>학사일정에 쉬는 날({schoolOff})이라 수업을 보이지 않습니다.</span>}
          {!schoolOff && classes.st === 'loading' && wait}
          {!schoolOff && classes.st === 'error' && failed}
          {!schoolOff && classes.st === 'none' && <span className={styles.muted}>교사 시간표에서 선생님 이름을 찾지 못했습니다.</span>}
          {!schoolOff && classes.st === 'who' && <span className={styles.muted} title={HOMONYM_ME_MSG}>{HOMONYM_TAG}: 위 안내를 확인해 주세요.</span>}
          {!schoolOff &&
            classes.st === 'ok' &&
            (classes.v.slots.length ? (
              <ul className={styles.todayList}>
                {classes.v.slots.map((s) => (
                  <li key={s.period}>
                    <b>{s.period}교시</b> {s.text.replace(/\s*\n\s*/g, ' ')}
                    {classes.v.shared && <SharedTag />}
                  </li>
                ))}
              </ul>
            ) : (
              <span className={styles.muted}>수업이 없습니다.</span>
            ))}
          {!schoolOff && classes.st === 'ok' && classes.v.slots.length > 0 && (
            <div className={styles.todayFoot}>
              수업 {classes.v.slots.length}시간 {more('schedule', '주간 시간표')}
            </div>
          )}
        </div>
        )}
        {shows('changes') && (
        <div className={styles.todayBox}>
          <h4>📅 바뀐 수업</h4>
          {changes.st === 'loading' && wait}
          {(changes.st === 'error' || changes.st === 'none') && failed}
          {changes.st === 'ok' &&
            (changes.v.length ? (
              <ul className={styles.todayList}>
                {changes.v.map((l) =>
                  // 보낸 뒤 고친 엑셀에서 빠진 수업(취소 표시)은 흐리게, 줄을 그어 보인다
                  isCancelledLine(l) ? (
                    <li key={l} className={styles.muted}>
                      (취소) <s>{uncancelled(l)}</s>
                    </li>
                  ) : (
                    <li key={l}>{l}</li>
                  )
                )}
              </ul>
            ) : (
              <span className={styles.muted}>{target.ahead ? dn : '오늘'} 선생님께 갈 수업 변경 당일 알림이 없습니다.</span>
            ))}
        </div>
        )}
        {showDuty && shows('duty') && (
          <div className={styles.todayBox}>
            <h4>🧹 내 당번</h4>
            {duties.st === 'loading' && wait}
            {duties.st === 'error' && failed}
            {duties.st === 'none' && <span className={styles.muted}>아직 당번표가 없습니다.</span>}
            {duties.st === 'who' && <span className={styles.muted} title={HOMONYM_ME_MSG}>{HOMONYM_TAG}: 위 안내를 확인해 주세요.</span>}
            {duties.st === 'ok' &&
              (duties.v.length ? (
                <ul className={styles.todayList}>
                  {duties.v.map((d) => {
                    const desc = slotDesc(data.settings, d.kind, d.slot);
                    return (
                      <li key={`${d.kind.key}/${d.slot}`}>
                        {d.kind.icon} <b>{d.kind.short}</b> {d.slot}
                        {desc && <span className={styles.muted}> · {desc}</span>}
                        {d.shared && <SharedTag />}
                      </li>
                    );
                  })}
                </ul>
              ) : (
                <span className={styles.muted}>당번이 없습니다.</span>
              ))}
            <div className={styles.todayFoot}>{more('duty', '지도 당번')}</div>
          </div>
        )}
        {showTraining && shows('training') && (
          <div className={styles.todayBox}>
            <h4>📜 낼 연수증</h4>
            {certs.st === 'loading' && wait}
            {certs.st === 'error' && failed}
            {certs.st === 'ok' &&
              (certs.v.length ? (
                <ul className={styles.todayList}>
                  {certs.v.slice(0, 4).map((x) => (
                    <li key={x.t.id}>
                      <b>{x.t.title}</b> <span className={styles.muted}>· {x.t.deptName} · {dday(x.t.end)}</span>
                    </li>
                  ))}
                  {certs.v.length > 4 && <li className={styles.muted}>외 {certs.v.length - 4}개</li>}
                </ul>
              ) : (
                <span className={styles.muted}>낼 필수 연수증이 없습니다.</span>
              ))}
            <div className={styles.todayFoot}>{more('training', '연수증 제출')}</div>
          </div>
        )}
        {showWeek && shows('week') && (
          <div className={styles.todayBox}>
            <h4>🏫 이번 주 학사일정</h4>
            {week.st === 'loading' && wait}
            {week.st === 'error' && <span className={styles.muted}>{week.msg || '불러오지 못했습니다.'}</span>}
            {week.st === 'ok' &&
              (week.v.length ? (
                <ul className={styles.todayList}>
                  {week.v.map((e) => (
                    <li key={e.date} className={e.date === target.date ? styles.todayNow : undefined}>
                      <b>{dayLabel(e.date)}</b> {e.name}
                      {e.off && <span className={styles.muted}> · 쉬는 날</span>}
                    </li>
                  ))}
                </ul>
              ) : (
                <span className={styles.muted}>이번 주 학사일정이 없습니다.</span>
              ))}
            {week.st === 'ok' && week.msg && <div className={styles.muted}>⚠️ {week.msg}</div>}
          </div>
        )}
        {showMeal && shows('meal') && (
          <div className={styles.todayBox}>
            <h4>🍚 {target.ahead ? dn : '오늘'} 급식</h4>
            {meals.st === 'loading' && wait}
            {meals.st === 'error' && <span className={styles.muted}>{meals.msg || '불러오지 못했습니다.'}</span>}
            {meals.st === 'ok' &&
              (meals.v.length ? (
                meals.v.map((m) => (
                  <div key={m.kind} className={styles.todayMeal}>
                    <b>{m.kind}</b>
                    <div>{m.dishes.join(' · ')}</div>
                    {m.kcal && <div className={styles.muted}>{m.kcal}</div>}
                  </div>
                ))
              ) : (
                <span className={styles.muted}>급식 정보가 없습니다.</span>
              ))}
          </div>
        )}
      </div>
      {homShared && !onHomonym && (
        <div className={styles.muted} style={{ marginTop: 6 }}>
          {HOMONYM_TAG}: {HOMONYM_SHARED_MSG}
        </div>
      )}
    </section>
  );
}
