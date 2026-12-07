import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { Graph } from '../services/graph';
import { loadSchedule } from '../services/scheduleSource';
import { ISlot } from '../services/schedule';
import { myChangeNotices, myRow, slotsOn, targetDay } from '../services/today';
import { DutyStore, IMyDuty, dayLabel, dutiesOf, slotDesc } from '../services/duty';
import { userGet, userSet } from '../services/store';
import { IMeal, INeisEvent, hasNeis, loadMeals } from '../services/neis';
import { IStoredCal, hasCalendar, loadCalendarEvents, storedCalLoader } from '../services/schoolCal';
import { readJson } from '../services/store';

/** 처음 화면 맨 위 카드: 오늘(주말이면 다음 월요일) 내 수업·바뀐 수업·내 당번 */

type Part<T> = { st: 'loading' } | { st: 'ok'; v: T } | { st: 'error' } | { st: 'none' };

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
  /** 머리줄 오른쪽(접기 앞)에 둘 단추: 아침 채팅 신청 */
  headExtra?: React.ReactNode;
}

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

export function TodayCard(props: ITodayCardProps): React.ReactElement {
  const { graph, config, data, myName, showDuty } = props;
  const [folded, setFolded] = React.useState<boolean>(!props.forceOpen && !!userGet('todayFolded'));
  // 선생님마다 보고 싶은 칸만(사용자 설정에 저장)
  const [hidden, setHidden] = React.useState<string[]>(() => userGet('todayHidden') || []);
  const [picking, setPicking] = React.useState(false);
  const shows = (k: string): boolean => hidden.indexOf(k) < 0;
  const toggleBox = (k: string): void => {
    const next = shows(k) ? hidden.concat(k) : hidden.filter((x) => x !== k);
    setHidden(next);
    userSet('todayHidden', next);
  };
  const target = React.useMemo(() => targetDay(), []);
  const [classes, setClasses] = React.useState<Part<{ slots: ISlot[] }>>({ st: 'loading' });
  const [changes, setChanges] = React.useState<Part<string[]>>({ st: 'loading' });
  const [duties, setDuties] = React.useState<Part<IMyDuty[]>>({ st: 'loading' });
  const [meals, setMeals] = React.useState<Part<IMeal[]> & { msg?: string }>({ st: 'loading' });
  const [week, setWeek] = React.useState<Part<INeisEvent[]> & { msg?: string }>({ st: 'loading' });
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
        const row = myRow(s.teacher, myName);
        put(setClasses)(row ? { st: 'ok', v: { slots: slotsOn(row, target.day) } } : { st: 'none' });
      })
      .catch(() => put(setClasses)({ st: 'error' }));
    if (shows('changes')) myChangeNotices(graph, config, target.date, [data.me.mail || '', data.me.userPrincipalName])
      .then((v) => put(setChanges)({ st: 'ok', v }))
      .catch(() => put(setChanges)({ st: 'error' }));
    if (showMeal && neis && shows('meal')) {
      loadMeals(neis, target.date)
        .then((v) => put(setMeals)({ st: 'ok', v: v.filter((m) => m.kind !== '조식') }))
        .catch((e) => alive && setMeals({ st: 'error', msg: (e as Error).message }));
    }
    if (showWeek && shows('week')) {
      const w = weekOf(target.date);
      loadCalendarEvents(neis, data.settings.schoolCal, w.from, w.to, storedCalLoader((rel) => readJson<IStoredCal>(graph, data.settingsLoc, rel), data.settings.schoolCal && data.settings.schoolCal.file))
        .then((r) => {
          const v = Object.keys(r.ev).sort().map((d) => r.ev[d]);
          if (alive) setWeek(!v.length && r.warn.length ? { st: 'error', msg: r.warn.join(' ') } : { st: 'ok', v, msg: r.warn.join(' ') || undefined });
        })
        .catch((e) => alive && setWeek({ st: 'error', msg: (e as Error).message }));
    }
    if (showDuty && shows('duty')) {
      new DutyStore(graph, data.settingsLoc)
        .load()
        .then((b) => put(setDuties)(b ? { st: 'ok', v: dutiesOf(b.days, myName, target.date).filter((d) => d.date === target.date) } : { st: 'none' }))
        .catch(() => put(setDuties)({ st: 'error' }));
    }
    return () => {
      alive = false;
    };
  }, [folded, graph, config, data, myName, showDuty, showMeal, showWeek, target, hidden.join(',')]);

  const fold = (v: boolean): void => {
    setFolded(v);
    userSet('todayFolded', v);
  };

  const title = target.ahead ? '🗓️ 월요일 미리 보기' : '📌 오늘 한눈에';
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
          {/* 아침 채팅 단추·창을 눌러도 접히지 않게 */}
          <span onClick={(e) => e.stopPropagation()}>{props.headExtra}</span>
          <button
            type="button"
            className={styles.todayFold}
            onClick={(e) => {
              e.stopPropagation();
              setPicking(!picking);
            }}
            title="오늘 한눈에에 보일 칸을 고릅니다(나에게만 적용)"
          >
            ⚙️ 보일 칸
          </button>
          <button type="button" className={styles.todayFold} onClick={() => fold(true)} title="접어 두면 다음에도 접힌 채로 보입니다">
            접기 ▴
          </button>
        </span>
      </div>
      {picking && (
        <div className={styles.todayPick}>
          <span className={styles.muted}>보일 칸(나에게만):</span>
          {[{ k: 'classes', t: '📚 내 수업', on: true }, { k: 'changes', t: '📅 바뀐 수업', on: true }, { k: 'duty', t: '🧹 내 당번', on: showDuty }, { k: 'week', t: '🏫 이번 주 학사일정', on: showWeek }, { k: 'meal', t: '🍚 급식', on: showMeal }].filter((b) => b.on).map((b) => (
            <label key={b.k} className={styles.todayPickItem}>
              <input type="checkbox" checked={shows(b.k)} onChange={() => toggleBox(b.k)} /> {b.t}
            </label>
          ))}
          <button type="button" className={styles.todayFold} onClick={() => setPicking(false)}>
            닫기
          </button>
        </div>
      )}
      <div className={styles.todayGrid}>
        {shows('classes') && (
        <div className={styles.todayBox}>
          <h4>📚 {target.ahead ? '월요일' : '오늘'} 내 수업</h4>
          {classes.st === 'loading' && wait}
          {classes.st === 'error' && failed}
          {classes.st === 'none' && <span className={styles.muted}>교사 시간표에서 선생님 이름을 찾지 못했습니다.</span>}
          {classes.st === 'ok' &&
            (classes.v.slots.length ? (
              <ul className={styles.todayList}>
                {classes.v.slots.map((s) => (
                  <li key={s.period}>
                    <b>{s.period}교시</b> {s.text.replace(/\s*\n\s*/g, ' ')}
                  </li>
                ))}
              </ul>
            ) : (
              <span className={styles.muted}>수업이 없습니다.</span>
            ))}
          {classes.st === 'ok' && classes.v.slots.length > 0 && (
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
                {changes.v.map((l) => (
                  <li key={l}>{l}</li>
                ))}
              </ul>
            ) : (
              <span className={styles.muted}>{target.ahead ? '월요일' : '오늘'} 선생님께 갈 수업 변경 당일 알림이 없습니다.</span>
            ))}
        </div>
        )}
        {showDuty && shows('duty') && (
          <div className={styles.todayBox}>
            <h4>🧹 내 당번</h4>
            {duties.st === 'loading' && wait}
            {duties.st === 'error' && failed}
            {duties.st === 'none' && <span className={styles.muted}>아직 당번표가 없습니다.</span>}
            {duties.st === 'ok' &&
              (duties.v.length ? (
                <ul className={styles.todayList}>
                  {duties.v.map((d) => {
                    const desc = slotDesc(data.settings, d.kind, d.slot);
                    return (
                      <li key={`${d.kind.key}/${d.slot}`}>
                        {d.kind.icon} <b>{d.kind.short}</b> {d.slot}
                        {desc && <span className={styles.muted}> · {desc}</span>}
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
            <h4>🍚 {target.ahead ? '월요일' : '오늘'} 급식</h4>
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
    </section>
  );
}
