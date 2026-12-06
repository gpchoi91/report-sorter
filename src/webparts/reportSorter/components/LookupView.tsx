import * as React from 'react';
import { DefaultButton, IconButton, MessageBar, MessageBarType, Pivot, PivotItem, SearchBox } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppData } from '../services/config';
import { shortName } from '../services/classify';
import {
  COMMON_BLOCK,
  ICourse,
  ITTStudent,
  ITimetable,
  blockOrder,
  countKinds,
  courseLabel,
  homeroomOf,
  sameTeacher,
  searchStudents
} from '../services/timetable';
import { Guide } from './Guide';
import { copyText, useCopyFallback } from './Confirm';
import { IRollRow, buildRollbook } from '../services/rollbook';
import { XLSX_TYPE, safeFileName, saveBlob } from '../services/download';
import { GridTab, OverviewTab, StatusTab } from './LookupOverview';

/** 명렬표 엑셀 내려받기 단추 */
function RollbookButton(props: { title: string; rows: IRollRow[] }): React.ReactElement {
  const [busy, setBusy] = React.useState(false);
  return (
    <DefaultButton
      iconProps={{ iconName: 'ExcelDocument' }}
      text={busy ? '만드는 중...' : '명렬표 엑셀'}
      title="번호·이름과 빈 체크 칸(수행평가·제출 확인용)이 있는 명렬표를 엑셀로 내려받습니다"
      disabled={busy || !props.rows.length}
      onClick={() => {
        setBusy(true);
        buildRollbook(props.title, props.rows)
          .then((buf) => saveBlob(new Blob([buf], { type: XLSX_TYPE }), `${safeFileName(props.title)}.xlsx`))
          .catch(() => undefined)
          .then(() => setBusy(false))
          .catch(() => undefined);
      }}
    />
  );
}

interface IProps {
  data: IAppData;
}

type Tab = 'student' | 'class' | 'course' | 'grid' | 'status' | 'overview' | 'homeroom';

const BLOCK_COLORS: { [b: string]: string } = {
  A: '#5b5fc7',
  B: '#0f9d58',
  C: '#d97706',
  D: '#c2410c',
  E: '#0891b2',
  F: '#9333ea',
  G: '#be185d',
  H: '#4d7c0f'
};

export function BlockBadge(props: { block: string }): React.ReactElement {
  const color = BLOCK_COLORS[props.block] || '#8a8886';
  return (
    <span className={styles.blockBadge} style={{ background: `${color}22`, color, borderColor: `${color}55` }}>
      {props.block === COMMON_BLOCK ? '공통' : props.block}
    </span>
  );
}

function Teacher(props: { name: string }): React.ReactElement {
  return props.name ? <>{props.name}</> : <span className={styles.muted}>(미입력)</span>;
}

export function Segment<T extends string | number>(props: {
  items: { key: T; text: string }[];
  value: T;
  onChange: (v: T) => void;
}): React.ReactElement {
  return (
    <div className={styles.segment}>
      {props.items.map((i) => (
        <button key={String(i.key)} type="button" className={i.key === props.value ? styles.segOn : ''} onClick={() => props.onChange(i.key)}>
          {i.text}
        </button>
      ))}
    </div>
  );
}

function classesOf(data: IAppData, tt: ITimetable, grade: number): number[] {
  const set: { [c: number]: boolean } = {};
  data.homerooms.filter((h) => h.grade === grade).forEach((h) => (set[h.cls] = true));
  tt.students.filter((s) => s.grade === grade).forEach((s) => (set[s.cls] = true));
  return Object.keys(set)
    .map(Number)
    .sort((a, b) => a - b);
}

export const GRADES = [1, 2, 3].map((g) => ({ key: g, text: `${g}학년` }));

export function LookupView(props: IProps): React.ReactElement {
  const { data } = props;
  const tt = data.timetable;
  const myName = shortName(data.me.displayName);

  const [tab, setTab] = React.useState<Tab>('student');
  const [msg, setMsg] = React.useState<string | undefined>();
  const [showCopy, copyEl] = useCopyFallback();

  // 학생 찾기
  const [query, setQuery] = React.useState('');
  const [studentId, setStudentId] = React.useState<string | undefined>();
  // 반별 조회
  const [cGrade, setCGrade] = React.useState<number>(data.myClass?.grade || 2);
  const [cCls, setCCls] = React.useState<number>(data.myClass?.cls || 1);
  const [cView, setCView] = React.useState<'courses' | 'grid'>('grid');
  // 분반 명단
  const myCourses = React.useMemo(() => (tt ? tt.courses.filter((c) => sameTeacher(c.teacher, myName)) : []), [tt, myName]);
  const [mine, setMine] = React.useState<boolean>(myCourses.length > 0);
  const [kGrade, setKGrade] = React.useState<number>(myCourses.length ? myCourses[0].grade : data.myClass?.grade || 2);
  const [kBlock, setKBlock] = React.useState<string>('');
  const [kFilter, setKFilter] = React.useState('');
  const [courseKey, setCourseKey] = React.useState<string | undefined>();
  // 편성표·분반 현황·한눈에 보기(함께 쓰는 학년)
  const [oGrade, setOGrade] = React.useState<number>(data.myClass?.grade || 2);

  if (!tt) {
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        수업·분반 정보를 읽지 못했습니다: {data.timetableError || '알 수 없는 오류'}
        <br />
        명단 엑셀의 &apos;이동반 편성(입력)&apos; 시트와 숨김 시트 &apos;학생편성현황(…)&apos;이 있는지 관리자에게 확인해 주세요.
      </MessageBar>
    );
  }

  const copy = async (title: string, text: string, done: string): Promise<void> => {
    if (await copyText(text)) setMsg(done);
    else showCopy(title, text);
  };

  const openStudent = (s: ITTStudent): void => {
    setStudentId(s.id);
    setQuery(s.id);
    setTab('student');
  };
  const openCourse = (c: ICourse): void => {
    setKGrade(c.grade);
    setKBlock('');
    setKFilter('');
    setMine(myCourses.indexOf(c) >= 0 && mine);
    setCourseKey(c.key);
    setTab('course');
  };
  const openClass = (grade: number, cls: number): void => {
    setCGrade(grade);
    setCCls(cls);
    setTab('class');
  };

  const title = `${tt.year ? `${tt.year}학년도 ` : ''}${tt.semester ? `${tt.semester}학기` : ''}`.trim();

  return (
    <div>
      <div className={styles.lookupHead}>
        <div>
          <h2 className={styles.sectionTitle}>📚 수업·분반 조회</h2>
          <p className={styles.muted}>
            {title && `${title} 기준 · `}학생 {tt.students.length.toLocaleString()}명 · 수업 {tt.courses.length.toLocaleString()}개
            {myCourses.length > 0 && ` · ${myName} 선생님 수업 ${myCourses.length}개`}
          </p>
        </div>
      </div>
      <Guide title="이렇게 쓰세요">
        <ul>
          <li>
            <b>학생 찾기</b>: 학번(20103), 학년-반-번호(2-1-3), 이름 중 하나를 넣으면 그 학생의 블록별 수업과 선생님이 나옵니다.
          </li>
          <li>
            <b>반별 조회</b>: 학년과 반을 고르면 그 반 학생들이 듣는 수업 전체와, 학생마다 블록별로 무엇을 듣는지 한 표로 볼 수 있습니다.
          </li>
          <li>
            <b>분반 명단</b>: 수업을 고르면 수강 학생 명단이 나오고, 이름이나 계정을 한 번에 복사할 수 있습니다. <b>내 수업만</b>을 누르면 선생님 수업만 보입니다.
          </li>
          <li>
            <b>이동반 편성표</b>: 학년의 블록 × 이동반 표로 어느 반에 무슨 수업·선생님·강의실이 있는지 봅니다. 엑셀로 내려받아 인쇄할 수 있습니다.
          </li>
          <li>
            <b>분반 현황</b>: 수업마다 인원과 어느 반 학생이 몇 명 오는지 봅니다. 블록 평균보다 너무 적거나 많은 수업에 색이 붙습니다.
          </li>
          <li>
            <b>한눈에 보기</b>: 학년 전체의 블록별·과목별 요약과, 반 학생들이 블록마다 몇 개 수업으로 흩어지는지 봅니다.
          </li>
          <li>
            <b>담임 명단</b>: 학년별 담임 선생님과 반 학생 수를 한눈에 봅니다. 이메일을 학년 단위로 한 번에 복사할 수 있습니다.
          </li>
          <li>
            반별 조회와 분반 명단의 <b>명렬표 엑셀</b>을 누르면 번호·이름과 빈 체크 칸이 있는 명렬표(수행평가·제출 확인용)를 내려받습니다.
          </li>
          <li>이름이나 수업을 누르면 해당 화면으로 바로 넘어갑니다. 자료는 교육정보부 명단 엑셀에서 읽어 오며, 앱에서는 고칠 수 없습니다.</li>
        </ul>
      </Guide>

      {msg && (
        <MessageBar messageBarType={MessageBarType.success} onDismiss={() => setMsg(undefined)}>
          {msg}
        </MessageBar>
      )}

      <Pivot selectedKey={tab} onLinkClick={(i) => i && setTab(i.props.itemKey as Tab)} overflowBehavior="menu">
        <PivotItem headerText="학생 찾기" itemKey="student" itemIcon="Search" />
        <PivotItem headerText="반별 조회" itemKey="class" itemIcon="Group" />
        <PivotItem headerText="분반 명단" itemKey="course" itemIcon="BulletedList" />
        <PivotItem headerText="이동반 편성표" itemKey="grid" itemIcon="Table" />
        <PivotItem headerText="분반 현황" itemKey="status" itemIcon="BarChartVertical" />
        <PivotItem headerText="한눈에 보기" itemKey="overview" itemIcon="ViewDashboard" />
        <PivotItem headerText="담임 명단" itemKey="homeroom" itemIcon="ContactList" />
      </Pivot>

      <div className={styles.lookupBody}>
        {tab === 'student' && (
          <StudentTab
            data={data}
            tt={tt}
            query={query}
            setQuery={setQuery}
            studentId={studentId}
            setStudentId={setStudentId}
            openCourse={openCourse}
            openClass={openClass}
            copy={copy}
          />
        )}
        {tab === 'class' && (
          <ClassTab
            data={data}
            tt={tt}
            grade={cGrade}
            cls={cCls}
            setGrade={(g) => {
              setCGrade(g);
              setCCls(classesOf(data, tt, g)[0] || 1);
            }}
            setCls={setCCls}
            view={cView}
            setView={setCView}
            openCourse={openCourse}
            openStudent={openStudent}
          />
        )}
        {tab === 'course' && (
          <CourseTab
            tt={tt}
            myCourses={myCourses}
            myName={myName}
            mine={mine}
            setMine={setMine}
            grade={kGrade}
            setGrade={(g) => {
              setKGrade(g);
              setKBlock('');
            }}
            block={kBlock}
            setBlock={setKBlock}
            filter={kFilter}
            setFilter={setKFilter}
            courseKey={courseKey}
            setCourseKey={setCourseKey}
            openStudent={openStudent}
            openClass={openClass}
            copy={copy}
          />
        )}
        {tab === 'grid' && <GridTab tt={tt} grade={oGrade} setGrade={setOGrade} openCourse={openCourse} openClass={openClass} />}
        {tab === 'status' && <StatusTab tt={tt} grade={oGrade} setGrade={setOGrade} openCourse={openCourse} openClass={openClass} />}
        {tab === 'overview' && <OverviewTab tt={tt} grade={oGrade} setGrade={setOGrade} openCourse={openCourse} openClass={openClass} />}
        {tab === 'homeroom' && <HomeroomTab data={data} tt={tt} openClass={openClass} copy={copy} />}
      </div>
      {copyEl}
    </div>
  );
}

// ---------------------------------------------------------------- 학생 찾기

function StudentTab(props: {
  data: IAppData;
  tt: ITimetable;
  query: string;
  setQuery: (q: string) => void;
  studentId?: string;
  setStudentId: (id: string | undefined) => void;
  openCourse: (c: ICourse) => void;
  openClass: (g: number, c: number) => void;
  copy: (title: string, text: string, done: string) => Promise<void>;
}): React.ReactElement {
  const { tt, data } = props;
  const results = React.useMemo(() => searchStudents(tt, props.query), [tt, props.query]);
  const my = data.myClass;
  const myStudents = my ? tt.students.filter((s) => s.grade === my.grade && s.cls === my.cls) : [];
  const chips = props.query.trim() ? results : myStudents;
  const sel = props.studentId ? tt.byId[props.studentId] : results.length === 1 ? results[0] : undefined;

  return (
    <>
      <SearchBox
        placeholder="학번(20103), 학년-반-번호(2-1-3) 또는 이름"
        value={props.query}
        onChange={(_, v) => {
          props.setQuery(v || '');
          props.setStudentId(undefined);
        }}
        className={styles.lookupSearch}
      />
      {props.query.trim() && results.length === 0 && <p className={styles.muted}>찾는 학생이 없습니다. 학번이나 이름을 다시 확인해 주세요.</p>}
      {chips.length > 0 && !(sel && results.length === 1) && (
        <>
          {!props.query.trim() && <p className={styles.muted}>우리 반 학생 ({my!.grade}학년 {my!.cls}반)</p>}
          <div className={styles.pickChips}>
            {chips.map((s) => (
              <button
                key={s.id}
                type="button"
                className={sel && sel.id === s.id ? styles.pickOn : ''}
                onClick={() => props.setStudentId(s.id)}
              >
                <span className={styles.pickId}>{s.id}</span> {s.name}
              </button>
            ))}
          </div>
        </>
      )}
      {!props.query.trim() && !my && (
        <div className={styles.empty}>
          <div className={styles.emptyIcon}>🔎</div>
          <p>학번이나 이름을 넣어 보세요.</p>
        </div>
      )}
      {sel && <StudentCard data={data} s={sel} openCourse={props.openCourse} openClass={props.openClass} copy={props.copy} />}
    </>
  );
}

function StudentCard(props: {
  data: IAppData;
  s: ITTStudent;
  openCourse: (c: ICourse) => void;
  openClass: (g: number, c: number) => void;
  copy: (title: string, text: string, done: string) => Promise<void>;
}): React.ReactElement {
  const { s } = props;
  const hr = homeroomOf(props.data.homerooms, s.grade, s.cls);
  const k = countKinds(s.courses);
  return (
    <div className={styles.personCard}>
      <div className={styles.personHead}>
        <div className={styles.personAvatar}>{s.name.slice(-2)}</div>
        <div className={styles.personMain}>
          <div className={styles.personName}>
            {s.name} <span className={styles.muted}>{s.id}</span>
          </div>
          <div className={styles.personSub}>
            <button type="button" className={styles.linkBtn} onClick={() => props.openClass(s.grade, s.cls)}>
              {s.grade}학년 {s.cls}반
            </button>{' '}
            {s.num}번{hr && ` · 담임 ${hr.teacherName}`}
          </div>
          <div className={styles.personSub}>
            {s.email ? (
              <>
                {s.email}
                <IconButton
                  iconProps={{ iconName: 'Copy' }}
                  title="계정 복사"
                  ariaLabel="계정 복사"
                  className={styles.tinyBtn}
                  onClick={() => props.copy('학생 계정', s.email!, `${s.name} 학생 계정을 복사했습니다.`)}
                />
              </>
            ) : (
              <span className={styles.muted}>계정 명단에 없는 학생입니다.</span>
            )}
          </div>
        </div>
        <div className={styles.personStat}>
          <b>{s.courses.length}</b>개 수업
          <span className={styles.muted}>
            선택 {k.elective} · 공통 {k.common}
          </span>
        </div>
      </div>
      {s.courses.length === 0 ? (
        <p className={styles.muted}>수강 정보가 없습니다(전입 등으로 아직 반영되지 않았을 수 있습니다).</p>
      ) : (
        <div className={styles.tableWrap}>
          <table className={`${styles.table} ${styles.clickRows}`}>
            <thead>
              <tr>
                <th>블록</th>
                <th>과목</th>
                <th>이동반</th>
                <th>담당 교사</th>
                <th className={styles.hideSm}>인원</th>
                <th className={styles.hideSm}>강의실</th>
              </tr>
            </thead>
            <tbody>
              {s.courses.map((c) => (
                <tr key={c.key} onClick={() => props.openCourse(c)} title="눌러서 이 수업 명단 보기">
                  <td>
                    <BlockBadge block={c.block} />
                  </td>
                  <td>
                    <b>{c.subject}</b>
                  </td>
                  <td>{c.section ? `${c.section}반` : ''}</td>
                  <td>
                    <Teacher name={c.teacher} />
                  </td>
                  <td className={styles.hideSm}>{c.students.length}명</td>
                  <td className={`${styles.muted} ${styles.hideSm}`}>{c.room}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------- 반별 조회

function ClassTab(props: {
  data: IAppData;
  tt: ITimetable;
  grade: number;
  cls: number;
  setGrade: (g: number) => void;
  setCls: (c: number) => void;
  view: 'courses' | 'grid';
  setView: (v: 'courses' | 'grid') => void;
  openCourse: (c: ICourse) => void;
  openStudent: (s: ITTStudent) => void;
}): React.ReactElement {
  const { tt, grade, cls } = props;
  const classes = classesOf(props.data, tt, grade);
  const students = tt.students.filter((s) => s.grade === grade && s.cls === cls);
  const hr = homeroomOf(props.data.homerooms, grade, cls);

  const rows: { c: ICourse; mine: number }[] = [];
  const seen: { [k: string]: { c: ICourse; mine: number } } = {};
  for (const s of students)
    for (const c of s.courses) {
      if (!seen[c.key]) rows.push((seen[c.key] = { c, mine: 0 }));
      seen[c.key].mine++;
    }
  rows.sort((a, b) => blockOrder(a.c.block) - blockOrder(b.c.block) || a.c.section - b.c.section || a.c.subject.localeCompare(b.c.subject));
  const k = countKinds(rows.map((r) => r.c));
  const blocks: string[] = [];
  rows.forEach((r) => r.c.block !== COMMON_BLOCK && blocks.indexOf(r.c.block) < 0 && blocks.push(r.c.block));
  blocks.sort((a, b) => blockOrder(a) - blockOrder(b));

  return (
    <>
      <div className={styles.filterRow}>
        <Segment items={GRADES} value={grade} onChange={props.setGrade} />
        <Segment items={classes.map((c) => ({ key: c, text: `${c}반` }))} value={cls} onChange={props.setCls} />
      </div>
      <div className={styles.stats}>
        <div className={styles.stat}>
          <span className={styles.statIcon}>🧑‍🏫</span>
          <div>
            <div className={styles.statValue}>{hr ? hr.teacherName : '—'}</div>
            <div className={styles.muted}>담임</div>
          </div>
        </div>
        <div className={styles.stat}>
          <span className={styles.statIcon}>👥</span>
          <div>
            <div className={styles.statValue}>{students.length}명</div>
            <div className={styles.muted}>학생 수</div>
          </div>
        </div>
        <div className={styles.stat}>
          <span className={styles.statIcon}>📖</span>
          <div>
            <div className={styles.statValue}>{rows.length}개</div>
            <div className={styles.muted}>
              수업 수 (선택 {k.elective} · 공통 {k.common})
            </div>
          </div>
        </div>
      </div>

      <div className={styles.filterRow}>
        <Segment
          items={[
            { key: 'grid', text: '🗓️ 학생별 블록 표' },
            { key: 'courses', text: '📖 듣는 수업' }
          ]}
          value={props.view}
          onChange={props.setView}
        />
        <RollbookButton title={`${grade}학년 ${cls}반 명렬표`} rows={students.map((s) => ({ id: s.id, name: s.name, email: s.email }))} />
      </div>

      {students.length === 0 && <p className={styles.muted}>이 반의 학생 정보가 없습니다.</p>}

      {props.view === 'courses' && rows.length > 0 && (
        <div className={styles.tableWrap}>
          <table className={`${styles.table} ${styles.clickRows}`}>
            <thead>
              <tr>
                <th>블록</th>
                <th>과목</th>
                <th>이동반</th>
                <th>담당 교사</th>
                <th>우리 반</th>
                <th>전체</th>
              </tr>
            </thead>
            <tbody>
              {rows.map(({ c, mine }) => (
                <tr key={c.key} onClick={() => props.openCourse(c)} title="눌러서 이 수업 명단 보기">
                  <td>
                    <BlockBadge block={c.block} />
                  </td>
                  <td>
                    <b>{c.subject}</b>
                  </td>
                  <td>{c.section ? `${c.section}반` : ''}</td>
                  <td>
                    <Teacher name={c.teacher} />
                  </td>
                  <td>
                    <span className={styles.countPill}>{mine}명</span>
                  </td>
                  <td className={styles.muted}>{c.students.length}명</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      {props.view === 'grid' && students.length > 0 && (
        <>
          {blocks.length === 0 ? (
            <p className={styles.muted}>{grade}학년 {cls}반은 선택 과목 블록이 없습니다. 모든 수업을 반 전체가 함께 듣습니다.</p>
          ) : (
            <div className={styles.tableWrap}>
              <table className={`${styles.table} ${styles.blockGrid}`}>
                <thead>
                  <tr>
                    <th className={styles.sticky}>번호 · 이름</th>
                    {blocks.map((b) => (
                      <th key={b}>
                        <BlockBadge block={b} />
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {students.map((s) => (
                    <tr key={s.id}>
                      <td className={styles.sticky}>
                        <button type="button" className={styles.linkBtn} onClick={() => props.openStudent(s)}>
                          {s.num}. {s.name}
                        </button>
                      </td>
                      {blocks.map((b) => {
                        const cs = s.courses.filter((c) => c.block === b);
                        return (
                          <td key={b}>
                            {cs.map((c) => (
                              <button
                                key={c.key}
                                type="button"
                                className={styles.cellBtn}
                                onClick={() => props.openCourse(c)}
                                title={`${c.subject} ${c.section}반 · ${c.teacher || '교사 미입력'}`}
                              >
                                {c.short}
                                <span>{c.teacher}</span>
                              </button>
                            ))}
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
      )}
    </>
  );
}

// ---------------------------------------------------------------- 분반 명단

function CourseTab(props: {
  tt: ITimetable;
  myCourses: ICourse[];
  myName: string;
  mine: boolean;
  setMine: (v: boolean) => void;
  grade: number;
  setGrade: (g: number) => void;
  block: string;
  setBlock: (b: string) => void;
  filter: string;
  setFilter: (f: string) => void;
  courseKey?: string;
  setCourseKey: (k: string | undefined) => void;
  openStudent: (s: ITTStudent) => void;
  openClass: (g: number, c: number) => void;
  copy: (title: string, text: string, done: string) => Promise<void>;
}): React.ReactElement {
  const { tt } = props;
  const sel = props.courseKey ? tt.courses.find((c) => c.key === props.courseKey) : undefined;

  const base = props.mine ? props.myCourses : tt.courses.filter((c) => c.grade === props.grade);
  const blocks: string[] = [];
  base.forEach((c) => blocks.indexOf(c.block) < 0 && blocks.push(c.block));
  blocks.sort((a, b) => blockOrder(a) - blockOrder(b));
  const f = props.filter.replace(/\s/g, '');
  const list = base.filter(
    (c) =>
      (!props.block || c.block === props.block) &&
      (!f || (c.subject + c.short + c.teacher + c.room).replace(/\s/g, '').indexOf(f) >= 0)
  );

  return (
    <>
      <div className={styles.filterRow}>
        {props.myCourses.length > 0 && (
          <Segment
            items={[
              { key: 'mine', text: `👩‍🏫 내 수업 (${props.myCourses.length})` },
              { key: 'all', text: '전체 수업' }
            ]}
            value={props.mine ? 'mine' : 'all'}
            onChange={(v) => {
              props.setMine(v === 'mine');
              props.setBlock('');
            }}
          />
        )}
        {!props.mine && <Segment items={GRADES} value={props.grade} onChange={props.setGrade} />}
      </div>
      <div className={styles.filterRow}>
        {blocks.length > 1 && (
          <Segment
            items={[{ key: '', text: '전체 블록' }].concat(blocks.map((b) => ({ key: b, text: b === COMMON_BLOCK ? '공통' : `${b}블록` })))}
            value={props.block}
            onChange={props.setBlock}
          />
        )}
        <SearchBox
          placeholder="과목·선생님 이름으로 거르기"
          value={props.filter}
          onChange={(_, v) => props.setFilter(v || '')}
          className={styles.lookupFilter}
        />
      </div>

      <div className={styles.lookupSplit}>
        <div className={styles.courseList}>
          {list.length === 0 && <p className={styles.muted}>맞는 수업이 없습니다.</p>}
          {list.map((c) => (
            <button
              key={c.key}
              type="button"
              className={`${styles.courseItem} ${sel && sel.key === c.key ? styles.courseOn : ''}`}
              onClick={() => props.setCourseKey(c.key)}
            >
              <BlockBadge block={c.block} />
              <span className={styles.courseMain}>
                <b>{c.subject}</b>
                <span className={styles.muted}>
                  {props.mine && `${c.grade}학년 · `}
                  {c.section}반 · {c.teacher || '(미입력)'}
                </span>
              </span>
              <span className={styles.countPill}>{c.students.length}명</span>
            </button>
          ))}
        </div>

        <div className={styles.courseDetail}>
          {!sel ? (
            <div className={styles.empty}>
              <div className={styles.emptyIcon}>👈</div>
              <p>왼쪽에서 수업을 고르면 수강 학생 명단이 나옵니다.</p>
            </div>
          ) : (
            <CourseDetail c={sel} openStudent={props.openStudent} openClass={props.openClass} copy={props.copy} />
          )}
        </div>
      </div>
    </>
  );
}

function CourseDetail(props: {
  c: ICourse;
  openStudent: (s: ITTStudent) => void;
  openClass: (g: number, c: number) => void;
  copy: (title: string, text: string, done: string) => Promise<void>;
}): React.ReactElement {
  const { c } = props;
  const emails = c.students.filter((s) => s.email).map((s) => s.email!);
  const byClass: { [cls: number]: number } = {};
  c.students.forEach((s) => (byClass[s.cls] = (byClass[s.cls] || 0) + 1));
  const name = `${c.subject} (${courseLabel(c)})`;
  return (
    <div className={styles.personCard}>
      <div className={styles.detailHead}>
        <div>
          <div className={styles.personName}>
            <BlockBadge block={c.block} /> {c.subject}
          </div>
          <div className={styles.personSub}>
            {courseLabel(c)} · 담당 <Teacher name={c.teacher} /> · {c.students.length}명
          </div>
          <div className={styles.muted}>
            강의실 {c.room}
            {c.remark && ` · ${c.remark}`}
          </div>
        </div>
        <div className={styles.detailBtns}>
          <DefaultButton
            iconProps={{ iconName: 'Copy' }}
            text="이름 복사"
            onClick={() =>
              props.copy(
                `${name} 명단`,
                c.students.map((s) => `${s.id} ${s.name}`).join('\n'),
                `${c.students.length}명 이름을 복사했습니다(한 줄에 한 명).`
              )
            }
          />
          <RollbookButton title={`${c.subject} ${courseLabel(c)} 명렬표`} rows={c.students.map((s) => ({ id: s.id, name: s.name, email: s.email }))} />
          <DefaultButton
            iconProps={{ iconName: 'Mail' }}
            text="계정 복사"
            disabled={!emails.length}
            onClick={() =>
              props.copy(
                `${name} 계정`,
                emails.join('; '),
                `${emails.length}명 계정을 복사했습니다. Teams·Outlook 받는 사람 칸에 붙여 넣을 수 있습니다.${
                  emails.length < c.students.length ? ` (계정 없는 학생 ${c.students.length - emails.length}명 제외)` : ''
                }`
              )
            }
          />
        </div>
      </div>
      <div className={styles.classMix}>
        {Object.keys(byClass)
          .map(Number)
          .sort((a, b) => a - b)
          .map((cls) => (
            <button key={cls} type="button" className={styles.mixChip} onClick={() => props.openClass(c.grade, cls)} title="이 반 보기">
              {cls}반 <b>{byClass[cls]}</b>
            </button>
          ))}
      </div>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>#</th>
              <th>학번</th>
              <th>이름</th>
              <th>계정</th>
            </tr>
          </thead>
          <tbody>
            {c.students.map((s, i) => (
              <tr key={s.id}>
                <td className={styles.muted}>{i + 1}</td>
                <td>{s.id}</td>
                <td>
                  <button type="button" className={styles.linkBtn} onClick={() => props.openStudent(s)}>
                    {s.name}
                  </button>
                </td>
                <td className={styles.muted}>{s.email || '—'}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------- 담임 명단

function HomeroomTab(props: {
  data: IAppData;
  tt: ITimetable;
  openClass: (g: number, c: number) => void;
  copy: (title: string, text: string, done: string) => Promise<void>;
}): React.ReactElement {
  const { data, tt } = props;
  const [filter, setFilter] = React.useState('');
  const f = filter.replace(/\s/g, '');
  const my = data.myClass;
  const count: { [k: string]: number } = {};
  tt.students.forEach((s) => (count[`${s.grade}-${s.cls}`] = (count[`${s.grade}-${s.cls}`] || 0) + 1));
  const all = data.homerooms
    .slice()
    .sort((a, b) => a.grade - b.grade || a.cls - b.cls)
    .filter((h) => !f || h.teacherName.indexOf(f) >= 0 || `${h.grade}-${h.cls}` === f || `${h.grade}${h.cls < 10 ? '0' : ''}${h.cls}` === f);

  return (
    <>
      <div className={styles.filterRow}>
        <SearchBox
          placeholder="선생님 이름이나 반(2-3)으로 거르기"
          value={filter}
          onChange={(_, v) => setFilter(v || '')}
          className={styles.lookupFilter}
        />
        <DefaultButton
          iconProps={{ iconName: 'Mail' }}
          text="전체 담임 이메일 복사"
          onClick={() => {
            const emails = data.homerooms.filter((h) => h.teacherEmail).map((h) => h.teacherEmail!);
            return props.copy('전체 담임 이메일', emails.join('; '), `담임 ${emails.length}명 이메일을 복사했습니다.`);
          }}
        />
      </div>
      {all.length === 0 && <p className={styles.muted}>맞는 담임 선생님이 없습니다.</p>}
      {[1, 2, 3].map((g) => {
        const list = all.filter((h) => h.grade === g);
        if (!list.length) return null;
        const emails = list.filter((h) => h.teacherEmail).map((h) => h.teacherEmail!);
        const total = list.reduce((n, h) => n + (count[`${h.grade}-${h.cls}`] || 0), 0);
        return (
          <div key={g} className={styles.hrGrade}>
            <div className={styles.hrGradeHead}>
              <h3 className={styles.h3}>
                {g}학년 <span className={styles.muted}>{list.length}개 반 · 학생 {total}명</span>
              </h3>
              <DefaultButton
                iconProps={{ iconName: 'Copy' }}
                text={`${g}학년 담임 이메일 복사`}
                disabled={!emails.length}
                onClick={() => props.copy(`${g}학년 담임 이메일`, emails.join('; '), `${g}학년 담임 ${emails.length}명 이메일을 복사했습니다.`)}
              />
            </div>
            <div className={styles.hrGrid}>
              {list.map((h) => {
                const mine = my && my.grade === h.grade && my.cls === h.cls;
                return (
                  <div key={`${h.grade}-${h.cls}`} className={`${styles.hrCard} ${mine ? styles.hrMine : ''}`}>
                    <div className={styles.hrClass}>
                      {h.cls}반{mine && <span className={styles.tag}>우리 반</span>}
                    </div>
                    <div className={styles.hrName}>{h.teacherName}</div>
                    <div className={styles.muted}>학생 {count[`${h.grade}-${h.cls}`] || 0}명</div>
                    <div className={styles.hrBtns}>
                      <button type="button" className={styles.linkBtn} onClick={() => props.openClass(h.grade, h.cls)}>
                        반 보기
                      </button>
                      {h.teacherEmail && (
                        <button
                          type="button"
                          className={styles.linkBtn}
                          title={h.teacherEmail}
                          onClick={() => props.copy(`${h.teacherName} 선생님 이메일`, h.teacherEmail!, `${h.teacherName} 선생님 이메일을 복사했습니다.`)}
                        >
                          이메일 복사
                        </button>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        );
      })}
    </>
  );
}
