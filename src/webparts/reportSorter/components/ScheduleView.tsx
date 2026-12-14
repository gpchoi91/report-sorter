import * as React from 'react';
import { DefaultButton, IComboBox, IComboBoxOption, Link, MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { AppComboBox } from './Combo';
import { FILE_LABEL, IAppConfig, IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { shortName } from '../services/classify';
import { clearScheduleCache, loadSchedule } from '../services/scheduleSource';
import {
  ISchedule,
  IScheduleGrid,
  blockList,
  busyBySlot,
  dayCount,
  dayNames,
  freeTeachers,
  slotError,
  IScheduleRow,
  parseClassName,
  parseClassSlot,
  parseTeacherSlot,
  roomToClass,
  slotTexts,
  todayIndex
} from '../services/schedule';
import { HOMONYM_ME_MSG, HOMONYM_SHARED_MSG, ambiguousName, findSameName, homonymBases, myTeacherName } from '../services/names';
import { myRowView } from '../services/today';
import { BlockBadge, GRADES, Segment } from './LookupView';
import { FeatureIntro, FeaturePivot, Guide, useFirstTab, FeatureTitle } from './Guide';
import { copyText } from './Confirm';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
}

type Tab = 'teacher' | 'class' | 'free' | 'cover';

/**
 * 이름 목록에서 같은 사람 찾기(완전히 같은 이름 먼저, 없으면 '최 가상(정보)'처럼 느슨하게).
 * 같은 이름 선생님(괄호만 다름)이 있으면 괄호까지 같아야 한다(공통 규칙)
 */
function findName(names: string[], n: string): string | undefined {
  return findSameName(names, n, homonymBases(names));
}

/** 찾지 못한 이름 안내(같은 이름 선생님이면 괄호까지 고르라고) */
function unknownText(names: string[], typed: string): string {
  return ambiguousName(typed, homonymBases(names))
    ? `'${typed}' 선생님은 같은 이름 선생님이 있습니다. 목록에서 괄호(과목)까지 골라 주세요.`
    : `'${typed}' 선생님은 시간표에 없습니다. 이름을 확인해 주세요.`;
}

/** 블록 배지(합반 'A/B'면 여러 개) */
function Blocks(props: { block?: string }): React.ReactElement {
  const list = blockList(props.block);
  return (
    <>
      {list.map((b) => (
        <BlockBadge key={b} block={b} />
      ))}
    </>
  );
}

export function ScheduleView(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const [sched, setSched] = React.useState<ISchedule | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const firstTab = useFirstTab('schedule') as Tab;
  const [tab, setTab] = React.useState<Tab>(firstTab);
  const myName = shortName(data.me.displayName);
  const [teacher, setTeacher] = React.useState<string>(myName);
  const [klass, setKlass] = React.useState<string>(data.myClass ? `${data.myClass.grade}학년 ${data.myClass.cls}반` : '');
  const [slow, setSlow] = React.useState(false);

  const load = React.useCallback(() => {
    setErr(undefined);
    setSched(undefined);
    setSlow(false);
    const timer = setTimeout(() => setSlow(true), 5000);
    (async () => {
      const s = await loadSchedule(graph, config, data);
      if (!s.teacher && !s.cls) throw new Error('교사시간표·학급시간표 표를 찾지 못했습니다.');
      // 시간표에 내 이름이 '최 가상(정보)'처럼 다르게 적혀 있어도 내 줄로(같은 이름 선생님이면 괄호까지, 모르면 고르지 않음)
      // 기본 이름만 적힌 같은 이름 줄은 두 분 모두에게 내 줄로 보인다(위에 안내). 누구인지 모르고 그런 줄도 없으면 이름 칸을 비운다
      const who = myTeacherName(data, s.teacher ? s.teacher.rows.map((r) => r.name) : []);
      const mv = myRowView(s.teacher, who);
      if (mv) setTeacher((cur) => (cur === myName ? mv.row.name : cur));
      else if (who.unknown) setTeacher((cur) => (cur === myName ? '' : cur));
      setSched(s);
    })()
      .catch((e) => setErr(friendlyError(e)))
      .then(() => clearTimeout(timer))
      .catch(() => undefined);
  }, [graph, config, data.rosterDriveId, data.settings.files]);
  React.useEffect(load, [load]);
  const reload = (): void => {
    clearScheduleCache();
    load();
  };

  if (err)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        시간표를 읽지 못했습니다: {err}
        <br />
        관리자에게 {FILE_LABEL.schedule} 위치(⚙️ 관리 › 파일·연결)를 확인해 달라고 해 주세요. <Link onClick={reload}>다시 시도</Link>
      </MessageBar>
    );
  if (!sched)
    return (
      <>
        <Spinner size={SpinnerSize.large} label="시간표를 불러오는 중..." />
        {slow && <p className={styles.muted} style={{ textAlign: 'center' }}>시간이 좀 걸리고 있습니다. 서버가 바쁘면 다시 시도하는 중일 수 있으니 잠시만 기다려 주세요.</p>}
      </>
    );

  const who = myTeacherName(data, sched.teacher ? sched.teacher.rows.map((r) => r.name) : []);
  const mv = myRowView(sched.teacher, who);
  const me = mv ? mv.row : undefined;
  const myInGrid = me ? me.name : who.unknown ? '' : myName;
  const classNames = sched.cls ? sched.cls.rows.map((r) => r.name) : [];
  const openTeacher = (n: string): void => {
    setTeacher(n);
    setTab('teacher');
  };
  const openClass = (n: string): void => {
    setKlass(n);
    setTab('class');
  };

  return (
    <div>
      <div className={styles.lookupHead}>
        <div>
          <FeatureTitle feature="schedule" icon="🗓️" name="시간표 확인" />
          <FeatureIntro feature="schedule" />
          <p className={styles.muted}>
            {(sched.teacher || sched.cls)!.title.replace(/\s*—.*$/, '').replace(/교사시간표|학급시간표/, '시간표')}
            {' · '}
            <Link onClick={reload} title={`관리자가 ${FILE_LABEL.schedule}를 바꿨으면 눌러 새로 읽습니다`}>
              다시 읽기
            </Link>
          </p>
        </div>
      </div>
      <Guide id="schedule" />
      {(who.unknown || (mv && mv.shared)) && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {who.unknown && <div>{HOMONYM_ME_MSG}</div>}
          {mv && mv.shared && (
            <div>
              교사 시간표에 &apos;{mv.row.name}&apos;(기본 이름)만 적혀 있어 내 시간표로 보입니다. {HOMONYM_SHARED_MSG}
            </div>
          )}
        </MessageBar>
      )}
      {sched.skipped && sched.skipped.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {FILE_LABEL.schedule}에 같은 종류의 시트가 더 있습니다({sched.skipped.join(', ')}). 지금은 앞쪽 시트(
          {[sched.teacher && sched.teacher.sheet, sched.cls && sched.cls.sheet].filter((x) => !!x).join(', ')})를 보여 줍니다. 지난 학기 시트라면 관리자에게 알려 주세요.
        </MessageBar>
      )}

      <FeaturePivot
        feature="schedule"
        selected={tab}
        onSelect={(k) => setTab(k as Tab)}
        icons={{ teacher: 'Contact', class: 'Group', free: 'Search', cover: 'AddFriend' }}
        overflow
      />
      <div className={styles.lookupBody}>
        {tab === 'teacher' &&
          (sched.teacher ? (
            <TeacherTab grid={sched.teacher} name={teacher} setName={setTeacher} myName={myInGrid} classNames={classNames} openClass={openClass} />
          ) : (
            <p className={styles.muted}>파일에 교사 시간표가 없습니다.</p>
          ))}
        {tab === 'class' &&
          (sched.cls ? (
            <ClassTab data={data} grid={sched.cls} name={klass} setName={setKlass} openTeacher={openTeacher} teacherNames={sched.teacher ? sched.teacher.rows.map((r) => r.name) : []} />
          ) : (
            <p className={styles.muted}>파일에 학급 시간표가 없습니다.</p>
          ))}
        {(tab === 'free' || tab === 'cover') && !sched.teacher && <p className={styles.muted}>파일에 교사 시간표가 없습니다.</p>}
        {tab === 'free' && sched.teacher && <FreeTab grid={sched.teacher} myName={myInGrid} openTeacher={openTeacher} />}
        {tab === 'cover' && sched.teacher && <CoverTab grid={sched.teacher} openTeacher={openTeacher} />}
      </div>
    </div>
  );
}

export function WeekTable(props: { grid: IScheduleGrid; row: IScheduleRow; cell: (text: string) => React.ReactNode }): React.ReactElement {
  const days = dayNames(props.grid);
  const today = todayIndex(new Date(), days.length);
  const periods: number[] = [];
  for (let p = 1; p <= props.grid.periods; p++) periods.push(p);
  const at = (d: number, p: number): string[] | undefined => {
    const s = props.row.slots.find((x) => x.day === d && x.period === p);
    return s && slotTexts(s);
  };
  return (
    <div className={styles.tableWrap}>
      <table className={styles.weekTable}>
        <thead>
          <tr>
            <th />
            {days.map((d, i) => (
              <th key={d} className={i === today ? styles.today : ''}>
                {d}
                {i === today && <span className={styles.todayTag}>오늘</span>}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {periods.map((p) => (
            <tr key={p}>
              <th className={styles.periodCell}>
                {p}
                <span className={styles.hideSm}>교시</span>
              </th>
              {days.map((d, i) => {
                const t = at(i, p);
                return (
                  <td key={d} className={`${i === today ? styles.today : ''} ${t ? styles.hasClass : ''}`}>
                    {t ? t.map((x, k) => <React.Fragment key={k}>{props.cell(x)}</React.Fragment>) : ''}
                  </td>
                );
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function perDay(grid: IScheduleGrid, row: IScheduleRow): number[] {
  const n = dayNames(grid).map(() => 0);
  row.slots.forEach((s) => n[s.day]++);
  return n;
}

function TeacherTab(props: {
  grid: IScheduleGrid;
  name: string;
  setName: (n: string) => void;
  myName: string;
  classNames: string[];
  openClass: (n: string) => void;
}): React.ReactElement {
  const { grid } = props;
  const names = grid.rows.map((r) => r.name).sort((a, b) => a.localeCompare(b, 'ko'));
  // 같은 이름이 둘이어도 고르는 칸에는 한 번만(동명이인 구분은 관리자 결정 대기)
  const options: IComboBoxOption[] = names.filter((n, i) => names.indexOf(n) === i).map((n) => ({ key: n, text: n }));
  const row = grid.rows.find((r) => r.name === props.name);
  const hasMe = names.indexOf(props.myName) >= 0;
  const days = row ? perDay(grid, row) : [];
  const [showAll, setShowAll] = React.useState(false);
  const [unknown, setUnknown] = React.useState<string | undefined>();
  return (
    <>
      <div className={styles.filterRow}>
        <AppComboBox
          placeholder="선생님 이름 (입력해서 찾기)"
          options={options}
          selectedKey={row ? row.name : null}
          allowFreeform
          autoComplete="on"
          onChange={(_: React.FormEvent<IComboBox>, o?: IComboBoxOption, __?: number, v?: string) => {
            const typed = o ? String(o.key) : (v || '').trim();
            const n = findName(names, typed);
            if (n) props.setName(n);
            setUnknown(n || !typed ? undefined : typed);
          }}
          useComboBoxAsMenuWidth
          styles={{ root: { width: 220 }, optionsContainerWrapper: { maxHeight: 360 } }}
        />
        {hasMe && props.name !== props.myName && <DefaultButton text="내 시간표" onClick={() => props.setName(props.myName)} />}
        <DefaultButton
          iconProps={{ iconName: showAll ? 'ChevronUp' : 'People' }}
          text={showAll ? '목록 접기' : `전체 선생님 (${names.length})`}
          onClick={() => setShowAll(!showAll)}
        />
      </div>
      {unknown && <p className={styles.muted}>{unknownText(names, unknown)}</p>}
      {showAll && (
        <div className={styles.nameGrid}>
          {names.map((n, i) => (
            <button
              key={`${n}-${i}`}
              type="button"
              className={n === props.name ? styles.pickOn : ''}
              onClick={() => {
                props.setName(n);
                setShowAll(false);
              }}
            >
              {n}
            </button>
          ))}
        </div>
      )}
      {!row ? (
        <p className={styles.muted}>{props.name ? unknownText(names, props.name) : '선생님을 골라 주세요.'}</p>
      ) : (
        <div className={styles.personCard}>
          <div className={styles.detailHead}>
            <div>
              <div className={styles.personName}>{row.name} 선생님</div>
              <div className={styles.personSub}>
                주당 <b>{row.slots.length}</b>시간 · {dayNames(grid).map((d, i) => `${d} ${days[i]}`).join(' · ')}
              </div>
            </div>
          </div>
          <WeekTable
            grid={grid}
            row={row}
            cell={(t) => {
              const s = parseTeacherSlot(t);
              const cls = roomToClass(s.room, props.classNames);
              return (
                <div className={styles.slot}>
                  {s.room &&
                    (cls ? (
                      <button type="button" className={styles.slotRoom} onClick={() => props.openClass(cls)} title={`${cls} 시간표 보기`}>
                        {s.room}
                      </button>
                    ) : (
                      <span className={styles.slotRoom}>{s.room}</span>
                    ))}
                  <span className={styles.slotSubj}>
                    <Blocks block={s.block} /> {s.subject}
                  </span>
                </div>
              );
            }}
          />
        </div>
      )}
    </>
  );
}

function ClassTab(props: {
  data: IAppData;
  grid: IScheduleGrid;
  name: string;
  setName: (n: string) => void;
  teacherNames: string[];
  openTeacher: (n: string) => void;
}): React.ReactElement {
  const { grid, data } = props;
  const parsed = grid.rows.map((r) => ({ row: r, gc: parseClassName(r.name) }));
  const want = parseClassName(props.name);
  const cur =
    parsed.find((x) => x.row.name === props.name) ||
    (want && parsed.find((x) => !!x.gc && x.gc.grade === want.grade && x.gc.cls === want.cls)) ||
    parsed[0];
  const hrName = cur && cur.gc ? data.homerooms.find((h) => h.grade === cur.gc!.grade && h.cls === cur.gc!.cls) : undefined;
  const hrInGrid = hrName ? findName(props.teacherNames, hrName.teacherName) : undefined;
  const grade = cur && cur.gc ? cur.gc.grade : 1;
  const inGrade = parsed.filter((x) => x.gc && x.gc.grade === grade);
  const hr = hrName;
  return (
    <>
      <div className={styles.filterRow}>
        <Segment
          items={GRADES}
          value={grade}
          onChange={(g) => {
            const first = parsed.find((x) => x.gc && x.gc.grade === g);
            if (first) props.setName(first.row.name);
          }}
        />
        <Segment
          items={inGrade.map((x) => ({ key: x.row.name, text: `${x.gc!.cls}반` }))}
          value={cur ? cur.row.name : ''}
          onChange={props.setName}
        />
      </div>
      {cur && (
        <div className={styles.personCard}>
          <div className={styles.detailHead}>
            <div>
              <div className={styles.personName}>{cur.row.name}</div>
              <div className={styles.personSub}>
                {hr && (
                  <>
                    담임{' '}
                    {hrInGrid ? (
                      <button type="button" className={styles.linkBtn} onClick={() => props.openTeacher(hrInGrid)}>
                        {hr.teacherName}
                      </button>
                    ) : (
                      hr.teacherName
                    )}{' '}
                    ·{' '}
                  </>
                )}
                주당 {cur.row.slots.length}시간
              </div>
            </div>
          </div>
          <WeekTable
            grid={grid}
            row={cur.row}
            cell={(t) => {
              const s = parseClassSlot(t, props.teacherNames);
              const tn = s.teacher ? findName(props.teacherNames, s.teacher) : undefined;
              return (
                <div className={styles.slot}>
                  <span className={styles.slotSubj}>
                    <Blocks block={s.block} /> {s.subject}
                  </span>
                  {s.teacher &&
                    (tn ? (
                      <button type="button" className={styles.slotTeacher} onClick={() => props.openTeacher(tn)} title={`${s.teacher} 선생님 시간표 보기`}>
                        {s.teacher}
                      </button>
                    ) : (
                      <span className={styles.slotTeacher}>{s.teacher}</span>
                    ))}
                </div>
              );
            }}
          />
        </div>
      )}
    </>
  );
}

function periodList(grid: IScheduleGrid): number[] {
  const out: number[] = [];
  for (let p = 1; p <= grid.periods; p++) out.push(p);
  return out;
}

/** 빈 시간 찾기: 고른 선생님 모두 수업이 없는 시간 */
function FreeTab(props: { grid: IScheduleGrid; myName: string; openTeacher: (n: string) => void }): React.ReactElement {
  const { grid } = props;
  const names = grid.rows.map((r) => r.name).sort((a, b) => a.localeCompare(b, 'ko'));
  const [picked, setPicked] = React.useState<string[]>(() => (names.indexOf(props.myName) >= 0 ? [props.myName] : []));
  const [box, setBox] = React.useState<string | undefined>();
  const [unknown, setUnknown] = React.useState<string | undefined>();
  const add = (typed: string): void => {
    const n = findName(names, typed);
    setUnknown(n || !typed ? undefined : typed);
    if (n && picked.indexOf(n) < 0) setPicked(picked.concat(n));
  };
  const days = dayNames(grid);
  const today = todayIndex(new Date(), days.length);
  const cells = busyBySlot(grid, picked);
  const at = (d: number, p: number): string[] => {
    const c = cells.find((x) => x.day === d && x.period === p);
    return c ? c.busy : [];
  };
  const allFree = cells.filter((c) => c.busy.length === 0);
  const options: IComboBoxOption[] = names.filter((n, i) => picked.indexOf(n) < 0 && names.indexOf(n) === i).map((n) => ({ key: n, text: n }));
  return (
    <>
      <div className={styles.filterRow}>
        <AppComboBox
          placeholder="선생님 더하기 (이름 입력)"
          options={options}
          selectedKey={box || null}
          allowFreeform
          autoComplete="on"
          onChange={(_: React.FormEvent<IComboBox>, o?: IComboBoxOption, __?: number, v?: string) => {
            add(o ? String(o.key) : (v || '').trim());
            setBox(undefined);
          }}
          useComboBoxAsMenuWidth
          styles={{ root: { width: 220 }, optionsContainerWrapper: { maxHeight: 360 } }}
        />
        {picked.length > 0 && (
          <button type="button" className={styles.pillBtn} onClick={() => setPicked([])}>
            ✕ 모두 지우기
          </button>
        )}
      </div>
      {unknown && <p className={styles.muted}>{unknownText(names, unknown)}</p>}
      {picked.length > 0 && (
        <div className={styles.groupRow}>
          {picked.map((n) => (
            <span key={n} className={styles.groupChip}>
              <button type="button" onClick={() => props.openTeacher(n)} title={`${n} 선생님 시간표 보기`}>
                {n}
              </button>
              <button type="button" onClick={() => setPicked(picked.filter((x) => x !== n))} title="빼기" aria-label={`${n} 빼기`}>
                ✕
              </button>
            </span>
          ))}
        </div>
      )}
      {picked.length < 2 ? (
        <p className={styles.muted}>선생님을 두 분 이상 고르면 모두 비는 시간이 초록색으로 나옵니다.</p>
      ) : (
        <p>
          {picked.length}분이 모두 비는 시간: <b>{allFree.length}칸</b>
          {allFree.length > 0 && allFree.length <= 12 && ` (${allFree.map((c) => `${days[c.day]} ${c.period}교시`).join(', ')})`}
        </p>
      )}
      {picked.length > 0 && (
        <div className={styles.tableWrap}>
          <table className={styles.weekTable}>
            <thead>
              <tr>
                <th />
                {days.map((d, i) => (
                  <th key={d} className={i === today ? styles.today : ''}>
                    {d}
                    {i === today && <span className={styles.todayTag}>오늘</span>}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {periodList(grid).map((p) => (
                <tr key={p}>
                  <th className={styles.periodCell}>
                    {p}
                    <span className={styles.hideSm}>교시</span>
                  </th>
                  {days.map((d, i) => {
                    const busy = at(i, p);
                    const free = busy.length === 0;
                    return (
                      <td key={d} className={`${i === today ? styles.today : ''} ${free ? styles.freeAll : styles.hasClass}`} title={busy.length ? `수업: ${busy.join(', ')}` : '모두 비어 있습니다'}>
                        {free ? (
                          <span className={styles.freeMark}>{picked.length > 1 ? '모두 빔' : '빔'}</span>
                        ) : (
                          <div className={styles.slot}>
                            <span className={styles.slotSubj}>
                              {picked.length - busy.length}/{picked.length} 빔
                            </span>
                            <span className={styles.freeBusy}>{busy.length <= 2 ? busy.join(', ') : `${busy[0]} 외 ${busy.length - 1}분`} 수업</span>
                          </div>
                        )}
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </>
  );
}

/** 보강 가능한 선생님: 그 시간에 수업이 없는 선생님 */
function CoverTab(props: { grid: IScheduleGrid; openTeacher: (n: string) => void }): React.ReactElement {
  const { grid } = props;
  const days = dayNames(grid);
  const t = todayIndex(new Date(), dayCount(grid));
  const [day, setDay] = React.useState<number>(t >= 0 ? t : 0);
  const [period, setPeriod] = React.useState<number>(1);
  const [copied, setCopied] = React.useState(false);
  // 시간표를 다시 읽어 교시 수가 줄었으면 빈 목록(화면이 깨지지 않게)
  const list = slotError(grid, day, period) ? [] : freeTeachers(grid, day, period);
  return (
    <>
      <div className={styles.filterRow}>
        <Segment items={days.map((d, i) => ({ key: i, text: i === t ? `${d}(오늘)` : d }))} value={day} onChange={setDay} />
        <Segment items={periodList(grid).map((p) => ({ key: p, text: `${p}교시` }))} value={period} onChange={setPeriod} />
      </div>
      <p>
        {days[day]}요일 {period}교시에 수업이 없는 선생님 <b>{list.length}분</b>
        <span className={styles.muted}> · 그날 수업이 적은 순(같으면 주당 수업이 적은 순), 수업이 하나도 없는 분은 뺐습니다.</span>{' '}
        {list.length > 0 && (
          <button
            type="button"
            className={styles.pillBtn}
            onClick={() => {
              copyText(list.map((x) => x.name).join(', '))
                .then((ok) => setCopied(ok))
                .catch(() => undefined);
            }}
          >
            {copied ? '✓ 복사함' : '📋 이름 복사'}
          </button>
        )}
      </p>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>선생님</th>
              <th>그날 수업</th>
              <th>주당 수업</th>
              <th>앞뒤 교시</th>
            </tr>
          </thead>
          <tbody>
            {list.map((x, i) => (
              <tr key={`${x.name}-${i}`}>
                <td>
                  <button type="button" className={styles.linkBtn} onClick={() => props.openTeacher(x.name)} title="시간표 보기">
                    {x.name}
                  </button>
                </td>
                <td>{x.dayCount}시간</td>
                <td>{x.weekCount}시간</td>
                <td>
                  {x.before && <span className={styles.roleTag}>앞 교시 수업</span>} {x.after && <span className={styles.roleTag}>뒤 교시 수업</span>}
                  {!x.before && !x.after && <span className={styles.muted}>앞뒤 비어 있음</span>}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </>
  );
}
