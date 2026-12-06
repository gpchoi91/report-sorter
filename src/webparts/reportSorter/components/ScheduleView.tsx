import * as React from 'react';
import { ComboBox, DefaultButton, IComboBox, IComboBoxOption, Link, MessageBar, MessageBarType, Pivot, PivotItem, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { Graph } from '../services/graph';
import { shortName } from '../services/classify';
import { loadSchedule } from '../services/scheduleSource';
import {
  DAYS,
  ISchedule,
  IScheduleGrid,
  busyBySlot,
  freeTeachers,
  IScheduleRow,
  parseClassName,
  parseClassSlot,
  parseTeacherSlot,
  roomToClass,
  todayIndex
} from '../services/schedule';
import { BlockBadge, GRADES, Segment } from './LookupView';
import { Guide } from './Guide';
import { copyText } from './Confirm';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
}

type Tab = 'teacher' | 'class' | 'free' | 'cover';

export function ScheduleView(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const [sched, setSched] = React.useState<ISchedule | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [tab, setTab] = React.useState<Tab>('teacher');
  const myName = shortName(data.me.displayName);
  const [teacher, setTeacher] = React.useState<string>(myName);
  const [klass, setKlass] = React.useState<string>(data.myClass ? `${data.myClass.grade}학년 ${data.myClass.cls}반` : '');

  const load = React.useCallback(() => {
    setErr(undefined);
    setSched(undefined);
    (async () => {
      const s = await loadSchedule(graph, config, data);
      if (!s.teacher && !s.cls) throw new Error('교사시간표·학급시간표 표를 찾지 못했습니다.');
      setSched(s);
    })().catch((e) => setErr((e as Error).message));
  }, [graph, config, data.rosterDriveId, data.settings.files]);
  React.useEffect(load, [load]);

  if (err)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        시간표를 읽지 못했습니다: {err}
        <br />
        관리자에게 시간표 파일 위치(⚙️ 관리 › 파일·연결)를 확인해 달라고 해 주세요. <Link onClick={load}>다시 시도</Link>
      </MessageBar>
    );
  if (!sched) return <Spinner size={SpinnerSize.large} label="시간표를 불러오는 중..." />;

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
          <h2 className={styles.sectionTitle}>🗓️ 시간표 확인</h2>
          <p className={styles.muted}>{(sched.teacher || sched.cls)!.title.replace(/\s*—.*$/, '').replace(/교사시간표|학급시간표/, '시간표')}</p>
        </div>
      </div>
      <Guide title="이렇게 쓰세요">
        <ul>
          <li>
            <b>교사 시간표</b>: 선생님 이름을 고르면 요일·교시별 수업과 강의실이 나옵니다. 처음에는 선생님 본인 시간표가 보입니다.
          </li>
          <li>
            <b>반 시간표</b>: 학년과 반을 고르면 그 반의 주간 시간표가 나옵니다. 담임 선생님은 처음에 우리 반이 보입니다.
          </li>
          <li>
            <b>빈 시간 찾기</b>: 선생님 여러 분을 고르면 모두 수업이 없는 요일·교시를 초록색으로 보여 줍니다. 회의·협의회 시간을 잡을 때 쓰세요.
          </li>
          <li>
            <b>보강 가능한 선생님</b>: 요일과 교시를 고르면 그 시간에 수업이 없는 선생님을 그날 수업이 적은 순으로 보여 줍니다.
          </li>
          <li>강의실 번호(예: 209)나 선생님 이름을 누르면 그 반·선생님 시간표로 넘어갑니다. 오늘 요일은 색으로 표시됩니다.</li>
        </ul>
      </Guide>

      <Pivot selectedKey={tab} onLinkClick={(i) => i && setTab(i.props.itemKey as Tab)}>
        <PivotItem headerText="교사 시간표" itemKey="teacher" itemIcon="Contact" />
        <PivotItem headerText="반 시간표" itemKey="class" itemIcon="Group" />
        <PivotItem headerText="빈 시간 찾기" itemKey="free" itemIcon="Search" />
        <PivotItem headerText="보강 가능한 선생님" itemKey="cover" itemIcon="AddFriend" />
      </Pivot>
      <div className={styles.lookupBody}>
        {tab === 'teacher' &&
          (sched.teacher ? (
            <TeacherTab grid={sched.teacher} name={teacher} setName={setTeacher} myName={myName} classNames={classNames} openClass={openClass} />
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
        {tab === 'free' && sched.teacher && <FreeTab grid={sched.teacher} myName={myName} openTeacher={openTeacher} />}
        {tab === 'cover' && sched.teacher && <CoverTab grid={sched.teacher} openTeacher={openTeacher} />}
      </div>
    </div>
  );
}

function WeekTable(props: { grid: IScheduleGrid; row: IScheduleRow; cell: (text: string) => React.ReactNode }): React.ReactElement {
  const today = todayIndex();
  const periods: number[] = [];
  for (let p = 1; p <= props.grid.periods; p++) periods.push(p);
  const at = (d: number, p: number): string | undefined => {
    const s = props.row.slots.find((x) => x.day === d && x.period === p);
    return s && s.text;
  };
  return (
    <div className={styles.tableWrap}>
      <table className={styles.weekTable}>
        <thead>
          <tr>
            <th />
            {DAYS.map((d, i) => (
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
              {DAYS.map((d, i) => {
                const t = at(i, p);
                return (
                  <td key={d} className={`${i === today ? styles.today : ''} ${t ? styles.hasClass : ''}`}>
                    {t ? props.cell(t) : ''}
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

function perDay(row: IScheduleRow): number[] {
  const n = DAYS.map(() => 0);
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
  const options: IComboBoxOption[] = names.map((n) => ({ key: n, text: n }));
  const row = grid.rows.find((r) => r.name === props.name);
  const hasMe = names.indexOf(props.myName) >= 0;
  const days = row ? perDay(row) : [];
  const [showAll, setShowAll] = React.useState(false);
  return (
    <>
      <div className={styles.filterRow}>
        <ComboBox
          placeholder="선생님 이름 (입력해서 찾기)"
          options={options}
          selectedKey={row ? row.name : null}
          allowFreeform
          autoComplete="on"
          onChange={(_: React.FormEvent<IComboBox>, o?: IComboBoxOption, __?: number, v?: string) => {
            const n = o ? String(o.key) : (v || '').trim();
            if (names.indexOf(n) >= 0) props.setName(n);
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
      {showAll && (
        <div className={styles.nameGrid}>
          {names.map((n) => (
            <button
              key={n}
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
        <p className={styles.muted}>{props.name ? `'${props.name}' 선생님은 시간표에 없습니다. 이름을 골라 주세요.` : '선생님을 골라 주세요.'}</p>
      ) : (
        <div className={styles.personCard}>
          <div className={styles.detailHead}>
            <div>
              <div className={styles.personName}>{row.name} 선생님</div>
              <div className={styles.personSub}>
                주당 <b>{row.slots.length}</b>시간 · {DAYS.map((d, i) => `${d} ${days[i]}`).join(' · ')}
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
                    {s.block && <BlockBadge block={s.block} />} {s.subject}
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
  const cur = parsed.find((x) => x.row.name === props.name) || parsed[0];
  const grade = cur && cur.gc ? cur.gc.grade : 1;
  const inGrade = parsed.filter((x) => x.gc && x.gc.grade === grade);
  const hr = cur && cur.gc ? data.homerooms.find((h) => h.grade === cur.gc!.grade && h.cls === cur.gc!.cls) : undefined;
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
                    {props.teacherNames.indexOf(hr.teacherName) >= 0 ? (
                      <button type="button" className={styles.linkBtn} onClick={() => props.openTeacher(hr.teacherName)}>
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
              const s = parseClassSlot(t);
              return (
                <div className={styles.slot}>
                  <span className={styles.slotSubj}>
                    {s.block && <BlockBadge block={s.block} />} {s.subject}
                  </span>
                  {s.teacher &&
                    (props.teacherNames.indexOf(s.teacher) >= 0 ? (
                      <button type="button" className={styles.slotTeacher} onClick={() => props.openTeacher(s.teacher!)} title={`${s.teacher} 선생님 시간표 보기`}>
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
  const add = (n: string): void => {
    if (names.indexOf(n) >= 0 && picked.indexOf(n) < 0) setPicked(picked.concat(n));
  };
  const today = todayIndex();
  const cells = busyBySlot(grid, picked);
  const at = (d: number, p: number): string[] => {
    const c = cells.find((x) => x.day === d && x.period === p);
    return c ? c.busy : [];
  };
  const allFree = cells.filter((c) => c.busy.length === 0);
  const options: IComboBoxOption[] = names.filter((n) => picked.indexOf(n) < 0).map((n) => ({ key: n, text: n }));
  return (
    <>
      <div className={styles.filterRow}>
        <ComboBox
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
          {allFree.length > 0 && allFree.length <= 12 && ` (${allFree.map((c) => `${DAYS[c.day]} ${c.period}교시`).join(', ')})`}
        </p>
      )}
      {picked.length > 0 && (
        <div className={styles.tableWrap}>
          <table className={styles.weekTable}>
            <thead>
              <tr>
                <th />
                {DAYS.map((d, i) => (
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
                  {DAYS.map((d, i) => {
                    const busy = at(i, p);
                    const free = busy.length === 0;
                    return (
                      <td key={d} className={`${i === today ? styles.today : ''} ${free ? styles.freeAll : styles.hasClass}`} title={busy.length ? `수업: ${busy.join(', ')}` : '모두 비어요'}>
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
  const t = todayIndex();
  const [day, setDay] = React.useState<number>(t >= 0 ? t : 0);
  const [period, setPeriod] = React.useState<number>(1);
  const [copied, setCopied] = React.useState(false);
  const list = freeTeachers(grid, day, period);
  return (
    <>
      <div className={styles.filterRow}>
        <Segment items={DAYS.map((d, i) => ({ key: i, text: i === t ? `${d}(오늘)` : d }))} value={day} onChange={setDay} />
        <Segment items={periodList(grid).map((p) => ({ key: p, text: `${p}교시` }))} value={period} onChange={setPeriod} />
      </div>
      <p>
        {DAYS[day]}요일 {period}교시에 수업이 없는 선생님 <b>{list.length}분</b>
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
            {list.map((x) => (
              <tr key={x.name}>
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
