import * as React from 'react';
import { DefaultButton, IconButton, Link, MessageBar, MessageBarType, SearchBox } from '@fluentui/react';
import { ACCOUNT_SEP, accountCell, courseListHead, msCopyDone, senCopy, showSenColumn } from '../services/accountCells';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { StudentExportButton } from './StudentExport';
import {
  COMMON_BLOCK,
  ICourse,
  ITTStudent,
  ITimetable,
  blockOrder,
  countKinds,
  courseLabel,
  homeroomOf,
  searchStudentsAll,
  teacherText
} from '../services/timetable';
import { FeatureIntro, FeaturePivot, Guide, useFirstTab, FeatureTitle } from './Guide';
import { ACCOUNTS_LOADING_MSG, HOMONYM_ME_MSG, HOMONYM_SHARED_MSG, HOMONYM_TAG, IPermCheck, cellPermission, gwaWa, mineOf, myTeacherName, nameKey, permissionWho } from '../services/names';
import { useSchoolAccounts } from './useSchoolAccounts';
import { copyText, useConfirm, useCopyFallback } from './Confirm';
import { askStay } from './useLeaveGuard';
import { IRollRow, buildRollbook } from '../services/rollbook';
import { XLSX_TYPE, safeFileName, saveBlob } from '../services/download';
import { GridTab, OverviewTab, StatusTab } from './LookupOverview';
import { PhotoCell, PhotoContext, StudentAvatar, usePhotoColumn, usePhotoCtx } from './StudentPhoto';
import { GroupChatButtons, GroupChatNote, TeamAddButton } from './CourseTeamTools';
import { noStudentTeamIds } from '../services/teamMembers';
import { ClubTab } from './LookupClubs';
import { LookupPassword, useMyPwGrants } from './LookupPassword';
import { readClubs } from '../services/myClassStore';
import { rosterYearFor, studentClubRoster } from '../services/clubRoster';
import { IClubGroup, clubGroups, clubText, clubsOfStudent } from '../services/clubView';
import { IClubRow, clubKey, rosterRecordYearOf } from '../services/myClass';

/** 계정 칸: 긴 주소는 칸 안에서 줄을 바꾸되 이만큼은 넓게(좁은 화면은 표를 옆으로 민다) */
const MAIL_CELL: React.CSSProperties = { minWidth: 150, overflowWrap: 'anywhere' };

/** 명렬표 엑셀 내려받기 단추 */
export function RollbookButton(props: { title: string; rows: IRollRow[] }): React.ReactElement {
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
  /** 학생 정보 엑셀(1.74.0, 관리자 전교생·담임 맡은 반만: C-1). 없으면 단추를 보이지 않음 */
  graph?: Graph;
  config?: IAppConfig;
}

type Tab = 'student' | 'class' | 'course' | 'club' | 'grid' | 'status' | 'overview' | 'password' | 'homeroom';

/**
 * 블록 색: [라이트 글자색, 다크 글자색, 바탕·테두리에 쓰는 원래 색].
 * 글자는 옅은 바탕 위에서 4.5:1 이상(라이트는 한 단계 어둡게, 다크는 흰색과 섞어 밝게).
 */
const BLOCK_COLORS: { [b: string]: [string, string, string] } = {
  A: ['#4a4eb5', '#bdbfe9', '#5b5fc7'],
  B: ['#08693a', '#9fd8bc', '#0f9d58'],
  C: ['#924600', '#f0c99b', '#d97706'],
  D: ['#a03409', '#e7b39e', '#c2410c'],
  E: ['#0c6580', '#9cd3e0', '#0891b2'],
  F: ['#7e22ce', '#d4adf7', '#9333ea'],
  G: ['#ab1553', '#e5a3be', '#be185d'],
  H: ['#3d640b', '#b8cb9f', '#4d7c0f']
};
const BLOCK_GRAY: [string, string, string] = ['#5f5d5b', '#d0cfcf', '#8a8886'];

export function BlockBadge(props: { block: string }): React.ReactElement {
  const [light, dark, base] = BLOCK_COLORS[props.block] || BLOCK_GRAY;
  const vars = { '--bb': light, '--bb-dark': dark, '--bb-bg': `${base}1f`, '--bb-bg-dark': `${base}33`, '--bb-line': `${base}55` } as React.CSSProperties;
  return (
    <span className={styles.blockBadge} style={vars}>
      {props.block === COMMON_BLOCK ? '공통' : props.block}
    </span>
  );
}

function Teacher(props: { c: ICourse }): React.ReactElement {
  return props.c.teacher ? <>{props.c.teacher}</> : <span className={styles.muted}>{teacherText(props.c)}</span>;
}

export function Segment<T extends string | number>(props: {
  items: { key: T; text: string }[];
  value: T;
  onChange: (v: T) => void;
}): React.ReactElement {
  return (
    <div className={styles.segment}>
      {props.items.map((i) => (
        <button key={String(i.key)} type="button" className={i.key === props.value ? styles.segOn : ''} aria-pressed={i.key === props.value} onClick={() => props.onChange(i.key)}>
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

/** 동아리 읽기 상태(처음 필요할 때 한 번 읽음). 읽기만 한다: 대기 중인 동아리를 시트에 넣지 않음 */
export interface IClubState {
  list?: IClubRow[];
  groups?: IClubGroup[];
  err?: string;
  retry: () => void;
}

/** 동아리 편성·동아리 목록 읽기. on이 처음 true가 될 때 읽는다(다른 탭만 쓰는 분은 파일을 더 읽지 않게) */
function useClubs(graph: Graph | undefined, config: IAppConfig | undefined, data: IAppData, on: boolean): IClubState {
  const [st, setSt] = React.useState<{ list?: IClubRow[]; groups?: IClubGroup[]; err?: string }>({});
  const [n, setN] = React.useState(0);
  // 우리 반과 같은 학년도: 3월에 명단을 바꾸기 전이면 지난 학년도 편성(R2H-4)
  const year = rosterRecordYearOf(rosterYearFor(data));
  const [want, setWant] = React.useState(false);
  React.useEffect(() => {
    if (on) setWant(true);
  }, [on]);
  React.useEffect(() => {
    if (!want || !graph || !config) return;
    let alive = true;
    setSt({});
    readClubs(graph, data.settingsLoc, year, studentClubRoster(graph, config, data))
      .then((r) => alive && setSt({ list: r ? r.list : [], groups: r ? clubGroups(r.list, r.dir) : [] }))
      .catch((e) => alive && setSt({ err: friendlyError(e) }));
    return () => {
      alive = false;
    };
  }, [want, graph, config, data.settingsLoc, year, n]);
  return { ...st, retry: () => setN((x) => x + 1) };
}

export const GRADES = [1, 2, 3].map((g) => ({ key: g, text: `${g}학년` }));

export function LookupView(props: IProps): React.ReactElement {
  const { data } = props;
  const tt = data.timetable;
  // 같은 이름 선생님이 있으면 내 이름은 괄호까지(담임 명단 이메일·연결표로 정함). 모르면 내 수업으로 단정하지 않는다
  const me = React.useMemo(() => myTeacherName(data), [data]);
  // 권한용 나(13회차 g2, R13C-4): 단체 채팅·팀에 구성원 넣기는 엄격 판정(permissionCheck)으로. 보기용 mineOf와 따로
  const school = useSchoolAccounts();
  const who = React.useMemo(() => permissionWho(data, { school }), [data, school]);
  const myName = me.name;

  // 동아리 탭은 파일을 읽을 수 있을 때만(미리보기·시험처럼 graph가 없으면 숨김)
  // 학생 비밀번호 변경 탭은 권한을 받은 선생님께만(받은 기간에만)
  const pwGrants = useMyPwGrants(props.graph, data);
  const showTabs = { club: !!props.graph && !!props.config, password: !!pwGrants.length };
  const firstTab = useFirstTab('lookup', showTabs) as Tab;
  const [tab, setTab] = React.useState<Tab>(firstTab);
  const [msg, setMsg] = React.useState<string | undefined>();
  const [showCopy, copyEl] = useCopyFallback();
  // 학생 사진(학생 찾기 카드·수업 명단). 사진이 하나도 없으면 undefined라 화면에 아무것도 생기지 않는다
  const photo = usePhotoCtx(props.graph, data);

  // 학생 찾기
  const [query, setQuery] = React.useState('');
  const [studentId, setStudentId] = React.useState<string | undefined>();
  // 반별 조회
  const [cGrade, setCGrade] = React.useState<number>(data.myClass?.grade || 2);
  const [cCls, setCCls] = React.useState<number>(data.myClass?.cls || 1);
  const [cView, setCView] = React.useState<'courses' | 'grid'>('grid');
  // 분반 명단
  // 기본 이름만 적힌 같은 이름 수업은 놓치지 않게 두 분 모두에게 보인다(과도기 안전, 위에 안내 한 줄)
  const myCourses = React.useMemo(() => (tt ? tt.courses.filter((c) => !!mineOf(c.teacher, me)) : []), [tt, me]);
  const sharedCourses = React.useMemo(() => myCourses.filter((c) => mineOf(c.teacher, me) === 'shared').length, [myCourses, me]);
  const [mine, setMine] = React.useState<boolean>(myCourses.length > 0);
  const [kGrade, setKGrade] = React.useState<number>(myCourses.length ? myCourses[0].grade : data.myClass?.grade || 2);
  const [kBlock, setKBlock] = React.useState<string>('');
  const [kFilter, setKFilter] = React.useState('');
  const [courseKey, setCourseKey] = React.useState<string | undefined>();
  // 동아리(동아리 탭, 학생 찾기 카드)
  const clubs = useClubs(props.graph, props.config, data, tab === 'club' || (tab === 'student' && (!!studentId || !!query.trim())));
  const [clubSel, setClubSel] = React.useState<string | undefined>();
  const [clubFilter, setClubFilter] = React.useState('');
  // 편성표·분반 현황·한눈에 보기(함께 쓰는 학년)
  const [oGrade, setOGrade] = React.useState<number>(data.myClass?.grade || 2);

  if (!tt) {
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        수업·분반 정보를 읽지 못했습니다: {data.timetableError || '알 수 없는 오류'}
        <br />
        선생님 통합 자료의 &apos;담당 수업&apos; 시트와 학생 통합 자료의 &apos;수강&apos; 시트가 있는지 관리자에게 확인해 주세요.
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
  const openClub = (club: string): void => {
    setClubFilter('');
    setClubSel(clubKey(club));
    setTab('club');
  };
  const [askTab, askTabEl] = useConfirm();
  const openClass = (grade: number, cls: number): void => {
    setCGrade(grade);
    setCCls(cls);
    setTab('class');
  };

  const title = `${tt.year ? `${tt.year}학년도 ` : ''}${tt.semester ? `${tt.semester}학기` : ''}`.trim();

  return (
    <PhotoContext.Provider value={photo}>
    <div>
      <div className={styles.lookupHead}>
        <div>
          <FeatureTitle feature="lookup" icon="📚" name="수업·분반 조회" />
          <FeatureIntro feature="lookup" />
          <p className={styles.muted}>
            {title && `${title} 기준 · `}학생 {tt.students.length.toLocaleString()}명 · 수업 {tt.courses.length.toLocaleString()}개
            {myCourses.length > 0 && ` · ${myName} 선생님 수업 ${myCourses.length}개`}
          </p>
        </div>
      </div>
      {props.graph && props.config && <StudentExportButton data={data} graph={props.graph} config={props.config} />}
      <Guide id="lookup" />

      {(me.unknown || sharedCourses > 0) && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {me.unknown && <div>{HOMONYM_ME_MSG}</div>}
          {sharedCourses > 0 && (
            <div>
              내 수업 가운데 {sharedCourses}개는 교사 칸에 기본 이름만 적혀 있습니다. {HOMONYM_SHARED_MSG}
            </div>
          )}
        </MessageBar>
      )}
      {tt.warnings.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {tt.warnings.map((w) => (
            <div key={w}>{w}</div>
          ))}
        </MessageBar>
      )}

      {msg && (
        <MessageBar messageBarType={MessageBarType.success} onDismiss={() => setMsg(undefined)}>
          {msg}
        </MessageBar>
      )}

      <FeaturePivot
        feature="lookup"
        selected={tab}
        onSelect={async (k) => {
          // 비밀번호를 바꾸는 중이면 끝날 때까지(누가 실패했는지 볼 수 있게)
          if (await askStay(askTab)) setTab(k as Tab);
        }}
        show={showTabs}
        icons={{ student: 'Search', class: 'Group', course: 'BulletedList', club: 'People', grid: 'Table', status: 'BarChartVertical', overview: 'ViewDashboard', password: 'Permissions', homeroom: 'ContactList' }}
      />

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
            openClub={openClub}
            clubs={showTabs.club ? clubs : undefined}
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
            shared={(c) => mineOf(c.teacher, me) === 'shared'}
            perm={(c) => cellPermission(c.teacher, who)}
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
            graph={props.graph}
            me={data.me}
            blocked={noStudentTeamIds(data.settings)}
          />
        )}
        {tab === 'club' && (
          <ClubTab
            tt={tt}
            state={clubs}
            filter={clubFilter}
            setFilter={setClubFilter}
            selected={clubSel}
            setSelected={setClubSel}
            openStudent={openStudent}
            openClass={openClass}
            copy={copy}
          />
        )}
        {tab === 'grid' && <GridTab tt={tt} grade={oGrade} setGrade={setOGrade} openCourse={openCourse} openClass={openClass} />}
        {tab === 'status' && <StatusTab tt={tt} grade={oGrade} setGrade={setOGrade} openCourse={openCourse} openClass={openClass} />}
        {tab === 'overview' && <OverviewTab tt={tt} grade={oGrade} setGrade={setOGrade} openCourse={openCourse} openClass={openClass} />}
        {tab === 'password' && pwGrants.length > 0 && props.graph && <LookupPassword graph={props.graph} data={data} grants={pwGrants} />}
        {tab === 'homeroom' && <HomeroomTab data={data} tt={tt} openClass={openClass} copy={copy} />}
      </div>
      {copyEl}
      {askTabEl}
    </div>
    </PhotoContext.Provider>
  );
}

// ---------------------------------------------------------------- 학생 찾기

/** 검색 결과를 한 번에 보이는 수 */
const LIMIT = 40;

function StudentTab(props: {
  data: IAppData;
  tt: ITimetable;
  query: string;
  setQuery: (q: string) => void;
  studentId?: string;
  setStudentId: (id: string | undefined) => void;
  openCourse: (c: ICourse) => void;
  openClass: (g: number, c: number) => void;
  openClub: (club: string) => void;
  /** 동아리 읽기 상태. 없으면 동아리 줄을 보이지 않음 */
  clubs?: IClubState;
  copy: (title: string, text: string, done: string) => Promise<void>;
}): React.ReactElement {
  const { tt, data } = props;
  const all = React.useMemo(() => searchStudentsAll(tt, props.query), [tt, props.query]);
  const results = all.length > LIMIT ? all.slice(0, LIMIT) : all;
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
      {props.query.trim() && all.length > LIMIT && (
        <p className={styles.muted}>
          {all.length}명 중 {LIMIT}명만 보입니다. 이름이나 학번을 더 넣어 주세요.
        </p>
      )}
      {!props.query.trim() && my && myStudents.length === 0 && (
        <p className={styles.muted}>
          우리 반({my.grade}학년 {my.cls}반) 학생이 수업 명단에 없습니다. 학번이나 이름으로 찾아 주세요.
        </p>
      )}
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
      {sel && <StudentCard key={sel.id} data={data} s={sel} openCourse={props.openCourse} openClass={props.openClass} openClub={props.openClub} clubs={props.clubs} copy={props.copy} />}
    </>
  );
}

/** 학생 찾기 카드의 동아리 줄: '동아리(선생님) · 수업 위치'. 누르면 동아리 탭의 그 동아리로 */
export function StudentClubLine(props: { s: ITTStudent; clubs: IClubState; openClub: (club: string) => void }): React.ReactElement {
  const { clubs } = props;
  const mine = clubs.list ? clubsOfStudent(clubs.list, props.s) : [];
  return (
    <div className={styles.personSub} data-student-club="1">
      <span className={styles.muted}>동아리</span>{' '}
      {clubs.err ? (
        <span className={styles.muted}>
          읽지 못했습니다. <Link onClick={clubs.retry}>다시 시도</Link>
        </span>
      ) : !clubs.list ? (
        <span className={styles.muted}>불러오는 중...</span>
      ) : !mine.length ? (
        <span className={styles.muted}>없음</span>
      ) : (
        mine.map((c, i) => (
          <span key={`${c.club}|${i}`}>
            <button type="button" className={styles.linkBtn} title="이 동아리 학생 보기" onClick={() => props.openClub(c.club)}>
              {clubText(c)}
            </button>
            {c.place && <span className={styles.muted}> · {c.place}</span>}
          </span>
        ))
      )}
    </div>
  );
}

function StudentCard(props: {
  data: IAppData;
  s: ITTStudent;
  openCourse: (c: ICourse) => void;
  openClass: (g: number, c: number) => void;
  openClub: (club: string) => void;
  clubs?: IClubState;
  copy: (title: string, text: string, done: string) => Promise<void>;
}): React.ReactElement {
  const { s } = props;
  const hr = homeroomOf(props.data.homerooms, s.grade, s.cls);
  const k = countKinds(s.courses);
  return (
    <div className={styles.personCard}>
      <div className={styles.personHead}>
        <StudentAvatar key={s.id} id={s.id} name={s.name}>
          <div className={styles.personAvatar}>{s.name.slice(-2)}</div>
        </StudentAvatar>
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
          {props.clubs && <StudentClubLine s={s} clubs={props.clubs} openClub={props.openClub} />}
          <div className={styles.personSub}>
            {s.email ? (
              <>
                <span className={styles.muted}>MS 계정</span> {s.email}
                <IconButton
                  iconProps={{ iconName: 'Copy' }}
                  title="MS 계정 복사"
                  ariaLabel="MS 계정 복사"
                  className={styles.tinyBtn}
                  onClick={() => props.copy('학생 MS 계정', s.email!, `${s.name} 학생 MS 계정을 복사했습니다.`)}
                />
              </>
            ) : (
              <span className={styles.muted}>학생 명단에 MS 계정이 없습니다.</span>
            )}
          </div>
          {s.senAccount && (
            <div className={styles.personSub}>
              <span className={styles.muted}>센스쿨 계정</span> {s.senAccount}
              <IconButton
                iconProps={{ iconName: 'Copy' }}
                title="센스쿨 계정 복사"
                ariaLabel="센스쿨 계정 복사"
                className={styles.tinyBtn}
                onClick={() => props.copy('학생 센스쿨 계정', s.senAccount!, `${s.name} 학생 센스쿨 계정을 복사했습니다.`)}
              />
            </div>
          )}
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
                    <Teacher c={c} />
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
        <RollbookButton title={`${grade}학년 ${cls}반 명렬표`} rows={students.map((s) => ({ id: s.id, name: s.name, email: s.email, senAccount: s.senAccount }))} />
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
                    <Teacher c={c} />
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
                                title={`${c.subject}${c.section ? ` ${c.section}반` : ''} · ${teacherText(c)}`}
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
  /** 기본 이름만 적힌 같은 이름 수업(두 분 모두에게 보임) */
  shared?: (c: ICourse) => boolean;
  /** 권한용 판정(R13C-4): 단체 채팅·팀에 구성원 넣기를 열지. 없으면 mine만 본다 */
  perm?: (c: ICourse) => IPermCheck;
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
  /** 팀에 구성원 넣기(11회차 g3). 없으면 단추 없음 */
  graph?: Graph;
  me?: IAppData['me'];
  /** 학생을 넣을 수 없는 팀 id(11회차 g4, noStudentTeamIds) */
  blocked: readonly string[];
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
                  {c.section ? `${c.section}반 · ` : ''}
                  {teacherText(c)}
                  {props.mine && props.shared && props.shared(c) && <span title={HOMONYM_SHARED_MSG}> {HOMONYM_TAG}</span>}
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
            <CourseDetail
              c={sel}
              mine={props.myCourses.some((x) => x.key === sel.key)}
              perm={props.perm ? props.perm(sel) : undefined}
              openStudent={props.openStudent}
              openClass={props.openClass}
              copy={props.copy}
              graph={props.graph}
              me={props.me}
              blocked={props.blocked}
            />
          )}
        </div>
      </div>
    </>
  );
}

/** 내 수업으로 보이지만 권한 판정을 못 했을 때 안내(R13C-4) */
export const COURSE_HOMONYM_DENY_MSG =
  "같은 이름 선생님이 있어 누구의 수업인지 확인하지 못해 팀즈 단체 채팅·팀에 구성원 넣기를 열지 않았습니다. 관리자에게 수업 편성표 교사 칸에 괄호로 과목을 적거나 관리 › 같은 이름 선생님에서 계정을 연결해 달라고 부탁해 주세요.";

/** 학교 계정 목록을 읽지 못해 괄호 이름 교사 칸을 내 계정으로 확인하지 못했을 때(R14C-7: 같은 이름 글이 아니라 다시 열기) */
export const COURSE_ACCOUNTS_FAILED_DENY_MSG =
  '학교 계정 목록을 읽지 못해 선생님 수업인지 확인하지 못했습니다. 팀즈 단체 채팅·팀에 구성원 넣기는 앱을 다시 연 뒤 쓸 수 있습니다.';
/** 내 수업 분반으로 보이지만 그 밖의 까닭으로 엄격 판정이 나지 않을 때 */
export const COURSE_NOT_MINE_MSG = '팀즈 단체 채팅·팀에 구성원 넣기는 선생님 수업 분반에서만 쓸 수 있습니다.';

/**
 * 열지 않은 까닭별 안내(R14U-4·R14C-7, names.ts denyMessage와 같은 갈래): 읽는 중·계정 목록 못 읽음·괄호 다름·예전 연결·같은 이름, 그 밖.
 * 수업용 '어디'는 수업 편성표 교사 칸
 */
export function courseDenyText(perm?: IPermCheck): string {
  const why = perm ? perm.why : undefined;
  const entry = perm && perm.name ? nameKey(perm.name) : '';
  if (why === 'loading') return ACCOUNTS_LOADING_MSG;
  if (why === 'failed') return COURSE_ACCOUNTS_FAILED_DENY_MSG;
  if (why === 'paren' && entry && perm && perm.mine)
    return `수업 편성표 교사 칸의 ‘${entry}’${gwaWa(entry)} 내 계정에 연결된 ‘${perm.mine}’의 괄호가 달라 팀즈 단체 채팅·팀에 구성원 넣기를 열지 않았습니다. 같은 분이면 관리자에게 관리 › 같은 이름 선생님에서 ‘${entry}’도 내 계정에 연결해 달라고 부탁해 주세요.`;
  if (why === 'linkOnly')
    return '관리 › 같은 이름 선생님에 남아 있는 예전 연결 때문에 누구의 수업인지 확인하지 못해 팀즈 단체 채팅·팀에 구성원 넣기를 열지 않았습니다. 떠난 분의 연결이면 관리자에게 그 연결을 지워 달라고 부탁해 주세요.';
  if (why === 'homonym' || why === 'paren') return COURSE_HOMONYM_DENY_MSG;
  return COURSE_NOT_MINE_MSG;
}

/** 분반 한 개의 명단(시험에서도 그림) */
export function CourseDetail(props: {
  c: ICourse;
  /** 내 수업 분반인지(myCourses와 같은 판정 mineOf). 단체 채팅·팀에 구성원 넣기는 내 수업에만(R12U-1·R12F-8·R12C-8) */
  mine: boolean;
  /**
   * 권한용 판정(13회차 g2, R13C-4, names.ts cellPermission). mine이어도 이것이 ok가 아니면(같은 이름 선생님이라 누구 수업인지 모름·계정 확인 중)
   * 단추 대신 안내를 보인다. 없으면 mine만 본다
   */
  perm?: IPermCheck;
  openStudent: (s: ITTStudent) => void;
  openClass: (g: number, c: number) => void;
  copy: (title: string, text: string, done: string) => Promise<void>;
  graph?: Graph;
  me?: IAppData['me'];
  blocked: readonly string[];
}): React.ReactElement {
  const { c } = props;
  const canAct = props.mine && (!props.perm || props.perm.ok);
  const emails = c.students.filter((s) => s.email).map((s) => s.email!);
  // 팀즈 단체 채팅·팀에 구성원 넣기(11회차 g3): 빈 계정 줄도 넘겨 몇 명 뺐는지 알린다.
  // 학생 명단에 없는 학생(전출 등)은 'MS 계정 없음'과 따로 세어 뺀다(R12F-10)
  const allMails = React.useMemo(() => c.students.filter((s) => !s.noRoster).map((s) => s.email), [c]);
  const gone = c.students.length - allMails.length;
  const myMail = props.me ? props.me.mail || props.me.userPrincipalName : undefined;
  // 센스쿨 계정: 한 학생이라도 있을 때만 열과 복사 단추를 둔다
  const anySen = showSenColumn(c.students);
  const senCp = senCopy(c.students);
  // 사진 칸도 한 학생이라도 사진이 있을 때만(이름 앞). 수강 시트 학번은 학년도가 어긋날 수 있어 학번·이름이 학생 시트와 같은 학생만 센다
  const anyPhoto = usePhotoColumn(c.students);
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
            {courseLabel(c)} · 담당 <Teacher c={c} /> · {c.students.length}명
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
            disabled={!c.students.length}
            onClick={() =>
              props.copy(
                `${name} 명단`,
                c.students.map((s) => `${s.id} ${s.name}`).join('\n'),
                `${c.students.length}명 이름을 복사했습니다(한 줄에 한 명).`
              )
            }
          />
          <RollbookButton title={`${c.subject} ${courseLabel(c)} 명렬표`} rows={c.students.map((s) => ({ id: s.id, name: s.name, email: s.email, senAccount: s.senAccount }))} />
          <DefaultButton
            iconProps={{ iconName: 'Mail' }}
            text="MS 계정 복사"
            disabled={!emails.length}
            onClick={() =>
              props.copy(
                `${name} MS 계정`,
                emails.join(ACCOUNT_SEP),
                msCopyDone(emails.length, c.students.length - emails.length)
              )
            }
          />
          {senCp && <DefaultButton iconProps={{ iconName: 'Copy' }} text="센스쿨 계정 복사" onClick={() => props.copy(`${name} 센스쿨 계정`, senCp.text, senCp.done)} />}
          {canAct && <GroupChatButtons emails={allMails} me={myMail} meId={props.me && props.me.id} topic={name} graph={props.graph} />}
          {canAct && props.graph && props.me && props.me.id && allMails.some((x) => !!x) && (
            <TeamAddButton graph={props.graph} emails={allMails} myId={props.me.id} title={name} blocked={props.blocked} feature="lookup" gone={gone} />
          )}
        </div>
      </div>
      {canAct ? (
        <GroupChatNote emails={allMails} me={myMail} topic={name} gone={gone} />
      ) : props.mine ? (
        <p className={styles.muted} data-homonym-deny="1">
          {courseDenyText(props.perm)}
        </p>
      ) : (
        <p className={styles.muted} data-not-mine="1">
          {COURSE_NOT_MINE_MSG}
        </p>
      )}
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
      {c.students.length === 0 && <p className={styles.muted}>이 수업을 듣는 학생이 없습니다.</p>}
      {c.students.length > 0 && (
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              {courseListHead(c.students, anyPhoto).map((h) => (
                <th key={h}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {c.students.map((s, i) => (
              <tr key={s.id}>
                <td className={styles.muted}>{i + 1}</td>
                <td>{s.id}</td>
                {anyPhoto && <PhotoCell id={s.id} name={s.name} />}
                <td>
                  <button type="button" className={styles.linkBtn} onClick={() => props.openStudent(s)}>
                    {s.name}
                  </button>
                </td>
                <td className={styles.muted} style={MAIL_CELL}>{accountCell(s.email)}</td>
                {anySen && <td className={styles.muted} style={MAIL_CELL}>{accountCell(s.senAccount)}</td>}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      )}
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
  const allEmails = data.homerooms.filter((h) => h.teacherEmail).map((h) => h.teacherEmail!);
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
          disabled={!allEmails.length}
          onClick={() => props.copy('전체 담임 이메일', allEmails.join('; '), `담임 ${allEmails.length}명 이메일을 복사했습니다.`)}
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
