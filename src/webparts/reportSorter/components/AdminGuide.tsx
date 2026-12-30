import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType } from '@fluentui/react';
import { REMIND_LIST } from '../services/classChange';
import { findRemindList, openRemindList } from '../services/remindList';
import { ensureRemindColumns } from '../services/dutyRemind';
import { SENT_AT_EXPR } from '../services/remindLog';
import { friendlyError, isStatus } from '../services/graph';
import styles from './ReportSorter.module.scss';
import { DATA_FOLDER, FILE_LABEL, IAppConfig, IAppData, configSheet, configuredFileUrl } from '../services/config';
import { Graph } from '../services/graph';
import { BACKUP_FOLDER } from '../services/processor';
import { HOMONYM_GUIDE } from '../services/names';
import { GRAPH_RUNBOOK_VERSION } from '../services/graphRunbook';
import { ORIGIN_STALE_DAYS, ROLE_RECORD_FILE } from '../services/adminRecord';
import { GUARD_FIELDS_TEXT } from '../services/roleGuard';
import { GRANT_FILE } from '../services/classFileLock';
import { PHOTO_FOLDER } from '../services/studentPhotos';
import { FORMAL_NAME_EXAMPLE } from '../services/studentName';
import {
  COURSE_HOMONYM_NOTE,
  EXAM_REPLACE_NOTE,
  LEGACY_PAGE_NOTE,
  NEXT_VERSION,
  NO_STUDENT_SCOPE_NOTE,
  REMIND_CANCEL_NOTE,
  RUNNER_REPREPARE_NOTE,
  RUNNER_NO_STUDENT_NOTE,
  STUDENT_UPN_NOTE,
  TEAM_CONSENT_RETRY_NOTE,
  TEAMS_TAB_NOTE
} from '../services/yearChecklist';
import { ROSTER_RUNBOOK_VERSION, RUNNER_MARK_FILE } from '../services/graphRunner';
import { HELPER_AGENT_NOTE } from '../services/helperAgent';
import { Rich } from './Guide';
import { ExternalFluentLink } from './ExternalLink';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
}

/** 관리 › 파일·연결 탭 아래 도움말: 통합 자료 두 파일 모양, 저장 위치, 새 학년도 할 일, 설정과 소스 */
export function AdminFilesHelp({ data, graph, config }: IProps): React.ReactElement {
  // undefined = 찾는 중, null = 찾지 못함
  const [roster, setRoster] = React.useState<string | null | undefined>();
  const [schedFile, setSchedFile] = React.useState<string | null | undefined>();
  React.useEffect(() => {
    let live = true;
    const find = (kind: 'roster' | 'schedule', set: (u: string | null | undefined) => void): void => {
      set(undefined);
      configuredFileUrl(graph, config, data, kind)
        .then((u) => live && set(u || null))
        .catch(() => live && set(null));
    };
    find('roster', setRoster);
    find('schedule', setSchedFile);
    return () => {
      live = false;
    };
  }, [graph, config, data.rosterDriveId, data.settings.files]);
  const noEmail = data.homerooms.filter((h) => !h.teacherEmail);
  const folder = data.settings.files && data.settings.files.roster ? '관리에서 정한 공유 링크' : config.rosterFilePath.split('/').slice(0, -1).join(' › ');
  const open = (url: string | null | undefined): React.ReactNode =>
    url ? (
      <ExternalFluentLink href={url}>(파일 열기)</ExternalFluentLink>
    ) : (
      <span className={styles.muted}>{url === null ? '(파일을 찾지 못함)' : '(링크를 찾는 중…)'}</span>
    );
  return (
    <details className={styles.admin}>
      <summary>📖 통합 자료 두 파일 모양과 새 학년도 할 일</summary>
      <div className={styles.adminBody}>
        <h4>1. 앱은 통합 자료 두 파일만 읽고 씁니다</h4>
        <p>
          <b>{FILE_LABEL.roster}</b> {open(roster)} · <b>{FILE_LABEL.schedule}</b> {open(schedFile)}
          <br />
          <span className={styles.muted}>위치: {folder}</span>
        </p>
        <ul>
          <li>
            <b>{FILE_LABEL.roster} &apos;{configSheet(config, 'homeroom')}&apos; 시트</b>: 열 이름 <code>학년 · 반 · 담임 · 담임 이메일</code>. 담임이 바뀌면 이 시트를 고칩니다. 앱은
            &apos;담임 이메일&apos;로 담임을 찾고, 비어 있으면 이름으로 찾습니다.
          </li>
          <li>
            <b>{FILE_LABEL.roster} &apos;{configSheet(config, 'student')}&apos; 시트</b>: 열 이름 <code>학번 · 학년 · 반 · 번호 · 이름 · MS 계정 · 센스쿨 계정 · 동아리 · 비고</code>. 전체 학생
            명단입니다. 학번은 글자로 적고, MS 계정·센스쿨 계정·동아리는 비워 두어도 됩니다(계정이 아직 없는 전입생, 동아리를 정하기 전). 한 학생이 두 동아리면 쉼표로 잇습니다.
            수강 시트에 외국 정식 이름으로 적히는 학생은 비고에 <code>{FORMAL_NAME_EXAMPLE}</code>처럼 적으면 두 이름 가운데 하나만 같아도 같은 학생으로 봅니다(화면에는 학생 시트 이름). 정식 이름은 콜론 뒤 같은 줄에, 쉼표 없이(성과 이름 사이는 띄어쓰기) 적습니다(&apos;-&apos;·&apos;없음&apos;처럼 비어 있음을 뜻하는 값은 읽지 않음). 정식 이름이 다른 학생 이름과 같으면 그 이름만 적힌 곳에서는 어느 학생인지 묻습니다. 새 학년도 명단 바꾸기·다시 올리기 때 올린 비고에 정식 이름이 없으면 지금 시트의 같은 학생 정식 이름을 이어받고, 실행기 학생 명단 맞추기(v{ROSTER_RUNBOOK_VERSION}부터)도 같은 규칙을 씁니다(피클·Claude 연결 API는 2.4.4부터 학생을 번호·학번으로만 찾고 이름은 쓰지 않음. 자세한 규칙은 새 학년도 체크리스트 &apos;학생 명단 바꾸기&apos; 항목).
            {(data.rosterWarnings || []).length > 0 && <div className={styles.badText}>이 파일에 알릴 것이 있습니다(이 화면 맨 위 노란 막대).</div>}
          </li>
          <li>
            <b>수업·분반 조회</b>는 {FILE_LABEL.schedule}의 &apos;{configSheet(config, 'course')}&apos; 시트(열 <code>학년 · 블록 · 이동반 · 과목명 · 교사 · 개설강의실 · 개설과목</code>)와
            {FILE_LABEL.roster}의 &apos;{configSheet(config, 'enroll')}&apos; 시트(나이스 학생편성현황 모양: <code>반 · 번호 · 성명 · 개설과목(학점) · 개설강의실</code>)를 읽어
            앱에서 계산합니다. 개설강의실이 빈 줄은 건너뜁니다. 학기가 바뀌면 두 시트만 새로 채우면 됩니다.
            {data.timetable &&
              ` (지금: 수업 ${data.timetable.courses.length}개, 학생 ${data.timetable.students.length}명${
                data.timetable.unmatchedRows ? `, 편성표에 없는 수업 줄 ${data.timetable.unmatchedRows}개` : ''
              }${data.timetable.emptyRows ? `, 수강 정보 없는 줄 ${data.timetable.emptyRows}개` : ''})`}
            {data.timetableError && <span className={styles.badText}> 읽기 오류: {data.timetableError}</span>}
          </li>
          <li>
            <b>시간표 확인</b>은 {FILE_LABEL.schedule}에서 첫 칸이 &apos;교사&apos;·&apos;학급&apos;인 격자(요일 줄 + 교시 줄) 시트(&apos;교사 시간표&apos;·&apos;학급 시간표&apos;)를
            읽습니다. 새 시간표를 올리면 이 두 시트만 바뀌고 선생님·담당 수업·시정표 같은 다른 시트는 그대로입니다.
          </li>
          <li>
            <b>선생님께 채팅 보내기</b>는 &apos;선생님 명단&apos; 탭에서 정한 그룹 구성원을 보여 주며, Entra 계정의 부서(department)로 묶고, 직함(jobTitle)에 &apos;부장&apos;이 들어간 선생님을 부장 묶음에 넣습니다.
          </li>
          <li>
            {HOMONYM_GUIDE} 괄호 이름마다 반·담임 시트의 담임 이메일이 없으면 &apos;같은 이름 선생님&apos; 탭에서 계정을 연결합니다. {COURSE_HOMONYM_NOTE}
          </li>
          <li>열 이름(첫 줄)은 바꾸지 마세요. 줄 순서나 다른 열은 자유롭게 바꿔도 됩니다. 고치면 앱을 다시 열 때 바로 반영됩니다.</li>
        </ul>
        <p className={styles.muted}>
          지금 읽은 명단: 담임 {data.homerooms.length}명, 학생 {data.students.length}명
          {noEmail.length > 0 && ` · 담임 이메일이 빈 반 ${noEmail.map((h) => `${h.grade}-${h.cls}`).join(', ')}`}
        </p>

        <h4>2. 보고서가 저장되는 곳</h4>
        <ul>
          <li>
            사이트 문서 › <b>{config.rootFolder}</b> › 2026학년도 › 104(담임 이름) › 활동명. 학년도는 3월에 자동으로 바뀝니다.
          </li>
          <li>반 폴더마다 <b>104 참여기록.xlsx</b>가 있고, 표(ParticipationLog)에 한 줄씩 쌓입니다. 열을 지우거나 이름을 바꾸지 마세요.</li>
          <li>
            담당 교사가 올린 원본은 학년도 폴더의 <b>{BACKUP_FOLDER}</b> › 활동명 › 일시 이름 폴더에 그대로 보관됩니다.
          </li>
        </ul>

        <h4>3. 새 학년도에 할 일</h4>
        <ol>
          <li>
            <b>새 학년도 바꾸기</b> 탭에 새 반·담임·학생·수업 자료(담당 수업, 나이스 학생편성현황)·시간표·동아리 목록·학생 동아리 편성 엑셀을 올리면, 검사와 미리 보기를 거쳐 두 통합 자료의 위 시트들을 한 번에 바꿉니다. 바꾸기 전 파일은 같은 폴더의 &apos;보관&apos; 폴더에 남고 되돌릴 수 있습니다.
          </li>
          <li>
            2월에는 두 통합 자료에 들어갈 자료(학생 통합 자료: 반·담임·학생·수강, 선생님 통합 자료: 담당 수업·교사 시간표·학급 시간표)를 새 학년도 바꾸기에 함께 올립니다. &apos;{configSheet(config, 'student')}&apos; 시트 열은 학번·학년·반·번호·이름·MS 계정·센스쿨 계정·동아리·비고입니다(MS 계정은 학년도 뒤 두 자리_지금 학번@daejin.sen.hs.kr 형식이고 학년 전환 때 바뀝니다. 센스쿨 계정은 받기 전이면 비워 둡니다. 비워 올리면 지금 시트에 있던 값을 &apos;지난 학번&apos;·&apos;지난 계정&apos; 열, 똑같은 MS 계정, 이름과 지난 학년(한 명뿐일 때) 순서로 같은 학생을 찾아 이어받고, 확실하지 않으면 비웁니다. 미리 보기의 &apos;비워짐&apos; 수를 확인하고 비워진 학생은 3월에 채웁니다. 아이디만 적고 비밀번호는 적지 않습니다). 학생 빈 양식의 &apos;지난 학번&apos;·&apos;지난 계정&apos; 열은 새 학년도로 바꿀 때만 씁니다. 지난해 학번이나 MS 계정을 적으면 센스쿨 계정을 정확히 이어받습니다. 모두 비워 두면 이름과 지난 학년으로 찾고, 한 명이라도 적으면 빈 학생은 새로 온 학생으로 봅니다. 두 열은 통합 자료에 저장되지 않습니다.
          </li>
          <li>
            3월에 학생들의 센스쿨 계정을 받으면 새 학년도 명단을 바꾼 뒤 학번·센스쿨 계정 두 칸만 있는 엑셀을 관리 › 학기 중 다시 올리기에 올립니다. 그 칸만 채워지고 빈 칸은 지금 값을 그대로 둡니다.
          </li>
          <li>
            3월에는 동아리를 M365 간편 관리센터 › 계정 바꾸기의 &apos;동아리 넣기·빼기·바꾸기&apos;나 관리 › 학기 중 다시 올리기로 넣습니다(우리 반 화면에서는 넣지 않습니다). 학생 줄이 아직 없는 학생의 동아리는 대기에 두었다가 그 학생 줄이 생기면 넣습니다.
          </li>
          <li>
            학생 사진은 관리 › 학생 사진에서 올립니다(관리자만). 사진 여러 장, 폴더, 압축 파일(zip)을 끌어 놓으면 되고, 리로스쿨·나이스에 쓰던 &apos;이름(번호).jpg&apos;도 이름을 바꾸지 않고 그대로 됩니다. 새 학년도 명단으로 바꾸면 재학생 사진은 새 학번으로 저절로 옮겨지니, 확인할 학생을 보고 신입생·전입생 사진만 올립니다. 앱은 앱 설정 폴더의 &apos;{PHOTO_FOLDER}&apos; 안 학년도 폴더(예: 2027)에 넣습니다(테스트 주소는 &apos;{PHOTO_FOLDER}(테스트)&apos;). 폴더에 직접 넣을 때는 &apos;학번_이름.jpg&apos; 또는 &apos;학번.jpg&apos; 이름(새 학년도 학번, 예: 10101_홍길동.jpg 또는 10101.jpg)으로 넣습니다. 학번과 이름 사이는 밑줄(_)로 잇습니다(띄어쓰기나 &apos;-&apos;로 이은 파일은 읽지 않음). 사진이 다른 학생에게 붙지 않도록 &apos;학번_이름.jpg&apos;로 올리기를 권합니다. 이름을 붙인 사진은 학생 시트의 이름과 같을 때만 보이고(이름 속 띄어쓰기는 상관없음), 같은 학번에 &apos;학번_이름.jpg&apos;가 하나라도 있으면 그 학번의 &apos;학번.jpg&apos;는 쓰지 않습니다. 그래서 파일 속 이름이 학생 시트와 다르면(오타·개명) 그 학생은 빈 칸으로 보이니 파일 이름을 고칩니다. 학기 중에는 전출생 사진은 바로 지우고, 반·학번이 바뀐 학생 사진은 새 학번으로 이름을 바꾸고, 전입생 사진은 &apos;학번_이름.jpg&apos;로 새로 올립니다. 학생이 개명하면 학생 시트 이름이 바뀔 때 사진 파일 이름도 같은 새 이름으로 바꿉니다. 폴더 권한은 선생님 그룹(지금은 &apos;01. 교직원 라이선스&apos;) 읽기, 관리자와 M365 간편 관리센터 담당자 편집입니다. 새 학년도 사진을 다 올린 뒤에는 지난 학년도 폴더를 졸업생 사진까지 통째로 지웁니다. 잠시 사진을 보이지 않게 하려면 학년도 폴더 이름을 바꿉니다(예: 2027 → 2027 쉼). 앱은 이름이 학년도 숫자와 똑같은 폴더만 읽으므로 10분쯤 뒤 사진이 보이지 않고, 이름을 되돌리면 다시 보입니다. 학교가 사진을 더 쓰지 않기로 하면 &apos;{PHOTO_FOLDER}&apos; 폴더를 안의 학년도 폴더째 모두 지우고, 사이트 휴지통과 두 번째 단계 휴지통(사이트 관리자에게 부탁)도 비웁니다. 앱은 지난 학년도 사진을 지우지 않으니 사람이 SharePoint에서 지웁니다.
          </li>
          <li>
            통합 자료로 바꿀 때는 운영 파일을 올리거나 바꾸기 전에 지금 운영 앱의 관리 › 실행기 자동 작업에서 &apos;학생 명단 맞추기&apos;를 끄고 저장합니다. 앱을 새 버전으로 올린 뒤 Azure 구독 소유자이면서 전역 관리자인 분이 &apos;자동 작업 다시 준비하기&apos;(v{GRAPH_RUNBOOK_VERSION})를 누르고 저장한 다음에야 학생 명단 맞추기를 다시 켭니다. 실행기가 예전 버전이면 관리 첫 화면 맨 위에 &apos;실행기가 예전 버전입니다&apos; 막대가 보입니다. 실행기에 옛 학생 파일이 저장되어 있으면 학생 명단 맞추기는 아무것도 고치지 않고 다시 저장하라고 알립니다. v{GRAPH_RUNBOOK_VERSION} 실행기는 앱처럼 권한 명단 파일이 없으면 기본 관리자만 믿고, 지도 당번 선생님 명단 맞추기는 권한 명단 파일로 보호한 당번표 링크를 씁니다. 그래서 새 버전을 올린 뒤에는 담당자·권한에서 &apos;명단 옮기기 확인&apos;(이미 옮겼으면 &apos;지금 값으로 보호 시작&apos;, 당번표 링크·지도 당번 선생님을 새로 보호)을 먼저 누르고 그다음 &apos;자동 작업 다시 준비하기&apos;를 누릅니다. 권한 명단을 확인하기 전에는 실행기의 폴더 권한 맞추기가 사람을 더하기만 하고 빼지 않습니다. 이 앱은 실행기를 준비·저장할 때마다 &apos;00. 앱 설정/{RUNNER_MARK_FILE}&apos;에 올린 버전과 저장한 때를 적어 두고(지우지 마세요),
            예전 버전 화면(SharePoint 페이지의 예전 웹 파트 등)이 실행기를 다시 준비하거나 저장한 것으로 보이면 &apos;실행기가 예전 버전입니다&apos; 대신 빨간 막대로 알립니다. 그때는 막대에 적힌 순서대로 합니다(보통 이 앱에서 &apos;자동 작업 다시 준비하기&apos;, 저장만 다른 곳에서 했으면 확인한 뒤 저장을 한 번 더).
          </li>
          <li>
            두 통합 자료는 &apos;{DATA_FOLDER}&apos; 폴더에 두고, 테스트 주소는 이름 뒤에 (테스트)가 붙은 폴더의 복사본을 씁니다. 예전 명단·시간표 파일은 그 자리에 그대로 두고, 앱은 그 파일과 연결되어 있지 않습니다(읽지도 쓰지도 않음. 다만 예전 학생 파일의 이름·고친 때·고친 분만 보고, 통합 자료로 바꾼 뒤 고쳐졌으면 관리 첫 화면에 주황 막대로 알림). 그래서 통합 자료 하나가 깨지면 모든 선생님 앱의 명단·시간표가 멈춥니다. 고친 뒤에는 꼭 &apos;연결 확인&apos;을 누릅니다. 지도별 당번표 세 파일은 앱 설정 폴더 바로 아래 지금 자리에 그대로 둡니다.
          </li>
          <li>손으로 고칠 때는 {FILE_LABEL.roster}의 &apos;{configSheet(config, 'homeroom')}&apos;·&apos;{configSheet(config, 'student')}&apos;·&apos;{configSheet(config, 'enroll')}&apos; 시트와 {FILE_LABEL.schedule}의 &apos;{configSheet(config, 'course')}&apos; 시트를 고칩니다. 시트 이름과 열 이름(머리글)은 바꾸지 마세요.</li>
          <li>학년도 폴더와 반 폴더는 첫 보고서를 올릴 때 자동으로 생깁니다.</li>
        </ol>

        <h4>4. 설정과 소스</h4>
        <ul>
          <li>
            사이트 주소와 보고서 최상위 폴더는 소스의 <code>src/webparts/reportSorter/services/config.ts</code>(DEFAULT_CONFIG)에 있습니다. 파일 위치·기능 켜기/끄기는 이 관리 화면에서 바꾸며 앱 설정 폴더의 &apos;편의 기능 설정.json&apos;에 저장됩니다.
            테넌트 속성 <code>ReportSorterConfig</code>는 예전 SharePoint 웹 파트(sppkg)만 읽고 Teams 앱·운영 웹 주소는 읽지 않으니, 사이트·폴더를 바꿀 때는 config.ts를 고쳐 배포합니다.
          </li>
          <li>
            운영 배포는 웹 앱과 API만 올립니다(GitHub › Actions › &apos;운영 배포 / 되돌리기&apos;, 순서는 새 학년도 체크리스트 › 인수인계 문서(Word)의 &apos;배포 권한 넘기기&apos; 항목). {TEAMS_TAB_NOTE} 올린 뒤 Teams를 완전히 닫았다 다시 열고(몇 분 걸릴 수 있음) 이 화면의
            점검·정보에서 앱 버전을 확인합니다(선생님은 처음 화면 &apos;⚙️ 내 설정&apos; 창 맨 아래 작은 글씨로 봄). 옛 버전이 보이면 다시 배포하지 말고 몇 분 뒤 한 번 더 닫았다 엽니다(그래도 옛 버전이면 Actions › &apos;Deploy web version to GitHub Pages&apos; 실행이 실패했는지 봄). {RUNNER_REPREPARE_NOTE} {RUNNER_NO_STUDENT_NOTE} {LEGACY_PAGE_NOTE}
          </li>
          <li>
            관리자·담당자 명단은 같은 폴더의 &apos;{ROLE_RECORD_FILE}&apos;에 따로 저장됩니다. &apos;편의 기능 설정.json&apos;에 남은 명단은 사본일 뿐 권한을 주지 않습니다. 앱은 기본 관리자(config.ts의 feedbackEmail, 지금{' '}
            {config.feedbackEmail || '없음'})가 저장한 버전부터 시작해 이미 믿은 관리자가 저장한 버전만 믿습니다. 담당자는 이 파일을 고칠 수 없어, 자기 명단을 넘기면 &apos;인수인계 요청&apos;으로 남고 관리자가
            담당자·권한 맨 위에서 &apos;반영&apos;합니다(관리자 명단 바꾸기는 요청으로 받지 않음). 요청한 분 이름 옆에는 설정 파일 버전 기록의 &apos;고친 사람&apos;과 견준 결과가 붙고, 견주기 전이거나 다른 분이 고친 요청이면 &apos;반영&apos;이 꺼집니다. 이 기록도 틀릴 수 있으니 반영 전에 요청한 분께 한 번 확인합니다(반영 직전에 앱이 한 번 더 보고, 그사이 요청 내용이 바뀌었거나 다른 분이 마지막으로 바꿨거나 다시 확인하지 못했으면 반영하지 않고 까닭을 알림. 그때는 앱을 다시 열거나 잠시 뒤 다시 누름). {GUARD_FIELDS_TEXT}도 이 파일로 보호됩니다(&apos;지금 값으로 보호 시작&apos;, 보호할 칸이 새로 생긴 버전(예: 지도 당번 선생님)을 올린 뒤에는 한 번 더 누름). &apos;명단 옮기기 확인&apos;으로 이 파일의 값을 받을 때 지금 설정보다 넓은 값과 확인되지 않은 링크는 받지 않고 &apos;⚠ 권한 명단 파일에 적혀 있었지만 받지 않은 값&apos;으로 보여 줍니다. 그래서 이 파일을 지우거나 이름·자리를 바꾸지 말고, 앱
            설정 문서 라이브러리의 버전 관리를 끄지 않습니다. 파일이 없거나 믿을 수 없으면 기본 관리자만 관리자가 되고, 기본 관리자가 담당자·권한에서 명단을 다시 저장합니다. 기본 관리자를 넘길 때는 ① 지금 기본 관리자가
            &apos;다음 기본 관리자 정하기&apos; ② 새 분이 &apos;기본 관리자 인수 확인&apos; ③ 소스를 고쳐 다시 배포하고 실행기 자동 작업을 다시 저장 ④ 새 기본 관리자가 &apos;기본 관리자 넘기기가 끝났습니다&apos; 옆 &apos;명단 다시 저장&apos;을 누르는 순서를 지킵니다(그 뒤 &apos;넘기기 기록 지우기&apos;로 안내를 지움). ④를 누르면 앞 기본 관리자와 넘긴 날, 다음 기본 관리자를 정한 분이 권한 명단에 남아 다음 넘기기 뒤에도 끝난 날과 함께 유지되고, 넘기기 전에 남긴 연수증 &apos;확인&apos; 표시는 판정이 그대로입니다. 다음 기본 관리자를 예전 앱 버전에서 정해 앞 기본 관리자를 알 수 없으면 노란 막대로 알리고, 지난 버전 기록으로 짐작한 분(앞 기본 관리자로 보이는 분)이 있으면
            같은 막대에 그분과 &apos;앞 기본 관리자로 적기&apos; 단추를 함께 보입니다(저절로 적지 않으니 맞을 때만 누름. &apos;넘기기 기록 지우기&apos;를 먼저 누르면 짐작한 분도 사라져 더는 적을 수 없음). 기본 관리자는 적어도 {ORIGIN_STALE_DAYS}일(약 4개월)마다, 늦어도 새 학년도 준비 때
            담당자·권한에서 명단을 한 번 다시 저장합니다(오래되면 &apos;명단 다시 저장&apos; 단추가 보임).
          </li>
          <li>
            관리자 기록 폴더의 &apos;{GRANT_FILE}&apos;은 앱이 파일 권한에 넣은 사람을 적어 두는 파일입니다. 지우지 마세요(지우면 연수증 파일에서는 손으로 넣은 권한도 앱이 넣은 것으로 보아 뺄 수 있고, 반별 학생 정보 파일에서는 처음 맞출 때처럼 이미 있던 분을 빼지 않고 &apos;반별로 남은 분&apos;으로 알려 옛 담임이 남을 수 있습니다. 지웠으면 사이트 휴지통에서 되살립니다). 관리자·간편 관리센터
            담당자가 아닌 분이 적은 기록이면 그 파일들은 &apos;보류&apos;로 두고 아무도 빼지 않습니다(화면에 &apos;앱이 전에 넣었을 수 있는 분&apos;이 아직 열 수 있다는 안내가 뜨고, 관리자가 그 화면을 한 번 더 열면 지금 열어야 할 분이 아닌 분은 빠집니다. 일부러 넣은 분이면 그 뒤 &apos;액세스 관리&apos;에서 다시 넣습니다). 권한 명단을 믿을 수 없는 동안에는 파일 권한을 맞추지 않고 기다립니다. 반별 학생 정보 파일을 이 기록으로 처음 맞출 때(이 앱 버전에서 처음이거나 기록 파일이 없을 때)만 기록에 줄이 없는 파일에 이미 열 수 있던 사람을 손으로 공유한 분으로 보아 빼지 않고, 결과를 정상으로 보이지 않으며 &apos;반별로 남은 분&apos;에 반마다 남은 분의 이름(모르면 메일)을 보여 주니, 담임과 확인해 필요 없는 분은 &apos;액세스 관리&apos;에서 뺍니다. 그 뒤에는 줄이 없는 반 파일의 사람을 앱이 넣은 분으로 보아 지금 담임·관리자가 아니면 빼고, 믿지 못하는 기록에 줄이 없으면 보류합니다. 처음 맞출 때 건너뛴 반(담임 메일을 정하지 못한 반)과 건너뛴 학년도(담임 명단을 읽지 못함·2월의 아직 끝나지 않은 학년도·오류로 멈춤)의 파일은 나중에 맞출 때도 처음 맞춤으로 봅니다(기록에 마친 학년도와 아직 맞추지 못한 파일을 적고, 모두 맞춘 뒤에야 &apos;모두 맞춤&apos; 표시를 남김). 기록을 저장하지 못하면 화면에 알립니다. 반별 학생 정보·연수증
            파일에 남은 이 사이트에 붙은 팀의 구성원 그룹·사이트 구성원·방문자 그룹·&apos;모든 사람&apos;은 앱이 늘 빼고(다른 팀(Microsoft 365 그룹)은 두고 알림), 그 밖의 공유 링크·그룹이 남으면 결과가 정상으로 보이지 않으니 SharePoint &apos;액세스 관리&apos;에서 지웁니다.
          </li>
          <li>
            웹 버전의 로그인 앱(Entra) ID는 <code>web/public/app-config.json</code>에 있습니다. 소스: GitHub 저장소 <code>gpchoi91/report-sorter</code>.
          </li>
          <li>
            웹 버전의 채널 기능(주간 계획·학적변동·시험 감독 채널 올리기, 알림 채널 고르기)은 처음 쓸 때 ChannelMessage.Send·Team.ReadBasic.All·Channel.ReadBasic.All 확인 창을 띄웁니다. 선생님이 두 번 거절하거나 창을 닫으면 앱은 까닭을 단정하지 않고 멈추며, 앱을
            닫았다 다시 열기 전까지 창을 다시 띄우지 않습니다. &apos;채널 기능에 필요한 권한을 학교 관리자가 승인해야 합니다&apos;는 관리자 승인 필요 오류가 실제로 왔을 때만 나옵니다. 그때 Entra 관리 센터 › 앱 등록 › 모든 애플리케이션에서 위 클라이언트 ID로 찾은 앱
            › API 사용 권한에서 세 권한에 &apos;관리자 동의 허용&apos;을 누릅니다(미리 해 두면 창이 뜨지 않음). 채널이 아닌 추가 권한 창을 닫았으면 같은 단추를 다시 누르면 됩니다.
          </li>
          <li>
            한 기능 화면에서 예상하지 못한 오류가 나면 그 화면에 한국어 안내와 &apos;🔄 다시 열기&apos; 카드가 뜨고, 오류 원문은 접힌 &apos;관리자용 자세히&apos; 안에 있습니다. 선생님이 알려 오면 그 안의 글도 함께 받아 봅니다.
          </li>
          <li>
            ✨ Copilot 버튼은 Microsoft 365 Copilot 라이선스가 있는 교사만 쓸 수 있고, Entra 앱에 Copilot 권한 7가지(Sites.Read.All, Mail.Read,
            People.Read.All, OnlineMeetingTranscript.Read.All, Chat.Read, ChannelMessage.Read.All, ExternalItem.Read.All)와 관리자 동의가 필요합니다.
          </li>
          <li>
            <Rich text={HELPER_AGENT_NOTE} /> 학교 계정으로 공유한 에이전트 주소라 에이전트를 다시 만들거나 공유 링크가 바뀌면 소스{' '}
            <code>src/webparts/reportSorter/services/helperAgent.ts</code>의 <code>HELPER_AGENT_URL</code>을 고쳐 다시 배포합니다.
          </li>
          <li>
            채팅 보내기의 1:1 대화는 위임 권한 Chat.Read, 📅 모임 예약(모임 만들기·Outlook 바쁜 시간 보기)은 위임 권한 Calendars.ReadWrite, 학교 학사력 바로 읽기(모든 선생님의 이번 주 학사일정·당번 비고·아침 채팅)와 ⚙️ 관리 › 학사력 일정 넣기·되돌리기는 위임 권한 Calendars.ReadWrite.Shared(관리자 동의 필요. 학사력 계정이 전 교직원에게 일정을 공유해 두어야 하고, 읽는 분은 보기·넣는 분은 편집 권한), 1:1 대화의 내 메시지 삭제와 Teams 안 읽음 숫자 지우기(앱에서 읽으면 Teams에서도 읽음 처리)는 위임 권한 Chat.ReadWrite가 필요합니다. Entra 관리 센터 › 앱 등록 ›
            모든 애플리케이션에서 위 클라이언트 ID로 찾은 앱 › API 사용 권한 › 권한 추가 › Microsoft Graph › 위임된 권한에서 추가하고 &apos;관리자 동의 허용&apos;을 한 번 누르면 선생님들은 따로 할 일이 없습니다.
          </li>
          <li>
            수업·분반 조회 › 분반 명단(내 수업 분반만)과 우리 반 › 학생의 &apos;팀에 구성원 넣기&apos;는 위임 권한 <b>TeamMember.ReadWrite.All</b>(관리자 동의 필요)과 <b>Team.ReadBasic.All</b>이 있어야 합니다. 그 창은 두 권한을 한 번에 받으므로 하나만 더하면 사용자 동의를 막아 둔 학교에서는 관리자 승인 필요 화면이 계속 뜹니다. 배포 전에 먼저 위 앱 › API 사용 권한에서 TeamMember.ReadWrite.All의 &apos;상태&apos; 칸을 봅니다(운영 배포 순서 ⓪-1. 이미 &apos;…에 대해 부여됨&apos;이면 ② 운영 배포가 끝나는 대로 곧바로 Teams를 다시 열어(③) 새 버전이 보이면 다른 일보다 먼저 아래 ③-2). {NEXT_VERSION} 운영 배포 날, 지금 있는 교직원 팀(학년 전체·부서·협의 팀, 형식과 상관없이)을 아래 &apos;🚫 학생을 넣을 수 없는 팀&apos;에 먼저 등록한 뒤(운영 배포 순서 ③-2) 위와 같은 곳(위 클라이언트 ID로 찾은 앱 › API 사용 권한 › 권한 추가 › Microsoft Graph › 위임된 권한)에서 두 권한을 더하고(이미 있으면 그대로) &apos;관리자 동의 허용&apos;을 누릅니다(운영 배포 순서 ⓪-2. 번호는 앞이지만 ③-2를 먼저 하고 돌아와서 함). 동의했는지는 Teams를 닫았다 다시 연 뒤 ⚙️ 관리 › 점검·정보의 &apos;🔑 앱 권한&apos; 표에서 TeamMember.ReadWrite.All 줄과 Team.ReadBasic.All 줄이 &apos;✅ 이 계정에 있음&apos;인지로 보고(&apos;❔ 확인하지 못함&apos;이 나오면 동의가 아니라 추가 로그인·연결 문제일 수 있습니다. 관리 화면은 권한 창을 띄우지 않으므로 앱을 닫았다 다시 열어 로그인하거나 수업이나 담임 반이 있으면 내 수업 분반·우리 반의 &apos;팀에 구성원 넣기&apos; 창을 한 번 연 뒤 다시 보거나, Entra &apos;상태&apos; 칸으로 확인합니다(계속 그러면 학교 네트워크(방화벽·프록시)를 확인)), 관리자 자신이 소유자인 수업 팀이 있으면 분반 명단에서 &apos;팀에 구성원 넣기&apos; 창을 열어 팀 목록이 나오는지 본 뒤 넣지 말고 취소합니다. 점검 표는 지금 로그인한 계정 기준이라, 학교 전체 동의인지는 위 앱 › API 사용 권한의 &apos;상태&apos; 칸이 &apos;…에 대해 부여됨&apos;인지(또는 엔터프라이즈 애플리케이션 › 그 앱 › 권한에 TeamMember.ReadWrite.All이 &apos;관리자 동의&apos;로 있는지)로 확인합니다. 관리자 본인 확인이 끝나면 선생님 한 분께 부탁해 그 계정으로 &apos;팀에 구성원 넣기&apos; 창을 열어 팀 목록이 나오는지 봅니다(넣지 말고 취소). 테스트 주소에서 팀에 구성원 넣기를 시험할 때 권한 창의 &apos;조직을 대신하여 동의&apos; 칸은 켜지 않습니다(조직 전체 동의는 ③-2 뒤 Entra에서). ⓪-1에서 이미 조직 전체 동의가 돼 있었으면 ② 운영 배포가 끝나는 대로 곧바로 Teams를 다시 열어 새 버전이 보이면 다른 일보다 먼저 ③-2를 합니다. 하지 않으면 그 단추를 눌러도 관리자에게 부탁하라는 안내와 &apos;관리자에게 보낼 글 복사&apos;(Entra 위치·클라이언트 ID·두 권한 이름이 든 글)만 보이고 아무것도 바꾸지 않습니다(다른 기능은 그대로). {TEAM_CONSENT_RETRY_NOTE} 학생은 선생님이 소유자인 &apos;수업&apos; 형식 팀에만 들어가고, 학생을 넣으면 안 되는 팀은 ⚙️ 관리 › 파일·연결 맨 아래 &apos;🚫 학생을 넣을 수 없는 팀&apos;에 더합니다(학교 전체 &apos;대진고등학교&apos; 팀은 늘 막힘). 학생이 들어가면 안 되는 교직원 팀(학년 전체·부서·협의 팀)은 형식과 상관없이 모두 더합니다(수업 형식이 아니어도 더해 두면 나중에 형식이 바뀌어도 막힘). 관리자가 구성원이 아닌 팀은 Teams 관리 센터 › 팀 › 팀 관리에서 그 팀을 연 주소를 통째로 붙여 넣거나(주소 끝의 팀 id를 씀), 그 팀 소유자에게 &apos;팀 링크 가져오기&apos; 주소를 받아 붙여 넣습니다. {NO_STUDENT_SCOPE_NOTE} {STUDENT_UPN_NOTE}
          </li>
        </ul>
      </div>
    </details>
  );
}

/** 흐름에 붙여 넣을 식(한 곳에서 관리) */
const FLOW_EXPR: { k: string; where: string; v: string }[] = [
  { k: '필터 쿼리', where: '② 항목 가져오기', v: "NotifyDate eq '@{formatDateTime(convertFromUtc(utcNow(),'Korea Standard Time'),'yyyy-MM-dd')}' and Sent eq 0" },
  {
    k: '시간 조건',
    where: '③ 조건 A = true',
    v: "lessOrEquals(if(empty(item()?['NotifyTime']),'07:30',item()?['NotifyTime']), formatDateTime(convertFromUtc(utcNow(),'Korea Standard Time'),'HH:mm'))"
  },
  { k: '채널 줄?', where: '조건 B = true', v: "startsWith(item()?['ToEmail'],'channel|')" },
  { k: '배너 본문 있음?', where: '조건 C = false', v: "empty(item()?['Body'])" },
  { k: '팀', where: '채널 게시·Graph URI', v: "split(item()?['ToEmail'],'|')[1]" },
  { k: '채널', where: '채널 게시·Graph URI', v: "split(item()?['ToEmail'],'|')[2]" },
  {
    k: 'Graph URI',
    where: 'Graph HTTP 요청',
    v: "https://graph.microsoft.com/v1.0/teams/@{split(item()?['ToEmail'],'|')[1]}/channels/@{split(item()?['ToEmail'],'|')[2]}/messages"
  },
  { k: 'Graph 본문', where: 'Graph HTTP 요청', v: "json(item()?['Body'])" },
  // 12회차 R12F-4: 목록의 제목은 필수 칸이라 보낸 시각 업데이트에도 제목을 넣고, 보냄 = 예도 한 번 더 적는다
  { k: '제목(Title)', where: '항목 업데이트(보낸 시각)', v: "item()?['Title']" },
  // 13회차 R13F-4: 첫 업데이트(보냄 = 예)와 실패 업데이트도 제목이 비면 막히므로 세 곳 모두 같은 식
  { k: '제목(Title)', where: '항목 업데이트(보냄 = 예·실패, 세 곳 모두)', v: "item()?['Title']" },
  { k: '보냄(Sent) = 예', where: '항목 업데이트(보낸 시각)', v: 'true' },
  { k: '보낸 시각(SentAt)', where: '항목 업데이트(보낸 시각)', v: SENT_AT_EXPR },
  { k: '실패 횟수(Tries)', where: '항목 업데이트(실패)', v: "add(coalesce(item()?['Tries'],0),1)" },
  { k: '보냄(Sent)', where: '항목 업데이트(실패)', v: "greaterOrEquals(add(coalesce(item()?['Tries'],0),1),3)" },
  { k: '못 보냄(SendError)', where: '항목 업데이트(실패)', v: "concat('실패 ', formatDateTime(convertFromUtc(utcNow(),'Korea Standard Time'),'HH:mm'))" }
];

const FLOW_TREE = `예약 알림 보내기
├ ① 반복: 1주, 매일(월~일 모두), 서울, 0~23시(하루 종일), 0·10·20·30·40·50분  (설정: 동시성 1)
├ ② SharePoint 항목 가져오기: '예약 알림' 목록, 필터 = 오늘·안 보냄
│    · 고급 옵션 › 상위 개수(Top Count) = 5000
│    · 설정 › 페이지 매김 켜기, 임계값 = 5000  ← 안 켜면 100건만 읽어 나머지는 그날 안 감
│    · 목록 설정 › 인덱싱된 열에 '알림 날'(NotifyDate) 더하기(목록이 커져도 빨리 읽게)
└ ③ 각각에 적용
   └ 조건 A: 보낼 시간이 됐나?
      └ 예
         ├ 조건 B: 채널 줄인가?
         │  ├ 예 → 조건 C: 배너 본문이 있나?
         │  │     ├ 예 → Graph HTTP 요청(배너)
         │  │     │      └ 실패하면 채널 메시지 게시(글)   ← 실행 후: 실패함·시간 초과됨
         │  │     └ 아니요 → 채널 메시지 게시(글)
         │  └ 아니요 → 흐름 봇과 1:1 채팅
         ├ 항목 업데이트: 보냄 = 예(제목도)               ← 실행 후: 조건 B 성공
         │  └ 항목 업데이트: 보낸 시각 = 지금(제목·보냄도 함께)   ← 실행 후: 앞 업데이트 성공
         └ 항목 업데이트: 실패 +1, 3번째면 보냄 = 예(제목도)  ← 실행 후: 조건 B 실패함·시간 초과됨 (병렬 분기)`;

/** 관리 › 알림·자동화 탭: 예약 알림 목록과 Power Automate 흐름 안내 */
export function AdminAutomation({ graph, config }: IProps): React.ReactElement {
  const [listState, setListState] = React.useState<{ busy?: boolean; url?: string; made?: boolean; name?: string; id?: string; error?: string; renamed?: boolean }>({});
  const [copied, setCopied] = React.useState<string | undefined>();
  const makeList = async (): Promise<void> => {
    setListState({ busy: true });
    try {
      const siteId = await graph.getSiteId(config.siteUrl);
      const found = await findRemindList(graph, siteId, config);
      const l = found || (await openRemindList(graph, siteId, config));
      await ensureRemindColumns(graph, siteId, l.id).catch(() => undefined);
      setListState({ url: l.webUrl, made: !found, name: l.name, id: l.id });
    } catch (e) {
      setListState({
        error: isStatus(e, 403) ? '목록을 만들 권한이 없습니다. 사이트 소유자 계정으로 시도해 주세요.' : friendlyError(e)
      });
    }
  };
  React.useEffect(() => {
    makeList().catch(() => undefined);
  }, []);
  const rename = async (): Promise<void> => {
    if (!listState.id) return;
    const st = listState;
    setListState({ ...st, busy: true });
    try {
      await graph.sp(config.siteUrl, 'POST', `web/lists(guid'${st.id}')`, { Title: REMIND_LIST }, { 'IF-MATCH': '*', 'X-HTTP-Method': 'MERGE' });
      setListState({ ...st, busy: false, name: REMIND_LIST, renamed: true });
    } catch (e) {
      setListState({ ...st, busy: false, error: `이름을 바꾸지 못했습니다(${friendlyError(e)}). 목록 열기 › ⚙ › 목록 설정 › 목록 이름, 설명 및 탐색에서 바꿔 주세요.` });
    }
  };
  const copy = (k: string, v: string): void => {
    navigator.clipboard
      .writeText(v)
      .then(() => setCopied(k))
      .catch(() => setCopied(undefined));
  };
  const oldName = listState.name && listState.name !== REMIND_LIST;
  return (
    <div>
      <h4>예약 알림 흐름(Power Automate) — 한 번만 만들기</h4>
      <p>
        수업 변경 당일 알림, 지도 당번 알림, 오늘 한눈에 아침 채팅, 연수 독촉, 시험 감독 알림은 모두 사이트의 <b>&apos;{REMIND_LIST}&apos; 목록</b>에 보낼 날짜·시간·받는 곳·메시지를 적어 둡니다. 흐름{' '}
        <b>&apos;예약 알림 보내기&apos;</b> 하나가 매일(토·일 포함) 10분마다 보낼 시간이 된 줄을 1:1 채팅이나 채널로 보냅니다.
      </p>
      <p className={styles.muted}>
        흐름은 매일(토·일 포함) 하루 종일(0시부터 밤 11시 50분까지) 10분마다 돕니다. 그래서 오늘 알림은 밤 11시 40분까지 건 것만 그날 가고(지도 당번 &apos;당일 아침&apos; 알림은 저녁 9시까지 건 것만 오늘 감), 토요 등교 같은 주말 당번의 당일 아침 알림이나 주말 시험 감독 예약도 그날 갑니다. 보낸 결과는 각 기능 화면의 &apos;📋 예약 확인·보낸 기록&apos;(모두 보기는 이 탭 아래)에서 봅니다. &apos;예약 중 · 곧 감&apos;은 예약 시각이 지나 다음 자동 보내기(10분마다) 때 갈 알림입니다(흐름이 늦게 돌면 몇 분 더 걸릴 수 있음). 그 뒤 20분이 지나도 보낸 기록이 없으면 &apos;안 감&apos;(흐름이 도는지 확인)으로 보입니다. 기록의 &apos;확인 필요&apos; 칸은 앱이 예약을 바꾸다 멈춘 줄(갔는지 모름)이라, 받는 분께 받았는지 확인한 뒤 필요하면 다시 걸어 주세요(&apos;못 보냄(3번 실패)&apos;과는 따로 셉니다). &apos;못 보낸 분께 다시 보내기&apos;는 저녁 9시가 지나면 오늘 아침·낮 알림을 다시 보내지 않고, 같은 알림의 못 보낸 줄이 여럿이면 가장 새로 건 줄 하나만 보냅니다. {REMIND_CANCEL_NOTE}
        시험 감독의 &apos;지금 바로 보내기&apos;나 이미 걸어 둔 예약의 &apos;지우고 새로 걸기&apos;는 {EXAM_REPLACE_NOTE}
      </p>
      <div className={styles.muted}>
        <b>할 일(이미 흐름을 만들어 둔 경우)</b>: 앱에서 예약 시각을 0시부터 밤 11시 50분까지 고를 수 있습니다. Power Automate에서 흐름 &apos;예약 알림 보내기&apos;를 열고 차례로 합니다.
        <ol style={{ margin: '4px 0', paddingLeft: 20 }}>
          <li>
            <b>반복</b>: 맨 위 반복의 <b>이 시간에</b>를 <b>0부터 23까지 모두</b>, 요일은 <b>월~일 모두</b>(토·일 포함) 고른 뒤 저장합니다. 예전처럼 6~18시로 두면 저녁·밤·새벽 시각으로 건 예약(예: 19:00, 05:30)은, 월~금만 두면 주말 예약은 흐름이 돌지 않아 가지 않습니다.
          </li>
          <li>
            <b>성공 쪽 업데이트</b>: <b>항목 업데이트(보냄 = 예)</b>는 <b>그대로 두고</b>, 그 아래에 <b>보낸 시각을 적는 항목 업데이트</b>를 따로 하나 더 둡니다(ID = ID, 제목 = 제목, 보냄 = 예, 보낸 시각 = 아래 표의 &apos;보낸 시각&apos; 식, 실패 횟수·못 보냄은 비움, 실행 후 구성 = 앞 업데이트 <b>성공</b>). 제목은 목록의 필수 칸이라 비우면 저장이나 실행이 막히니, 첫 <b>항목 업데이트(보냄 = 예)</b>와 실패 쪽 항목 업데이트에도 제목 = 제목이 있는지 봅니다(세 곳 모두). 보냄 = 예 업데이트에 SentAt을 함께 넣어 두었다면 거기서는 뺍니다. 한 업데이트에 함께 넣으면 SentAt 열 문제로 그 업데이트가 실패할 때 보냄 = 예가 안 적혀 같은 알림이 10분마다 다시 갑니다(넣기 전 기록은 보낸 시각이 &apos;—&apos;로 보입니다. 흐름에 SentAt 칸이 안 보이면 이 탭을 한 번 연 뒤 흐름 편집 창을 다시 엽니다. 이 탭을 열면 앱이 목록에 열을 만듭니다).
          </li>
          <li>
            <b>확인</b>: 자기에게 시험 알림을 하나 겁니다(예약 시각은 지금부터 10분쯤 뒤). 예약 시각 <b>20분 뒤</b>에 &apos;예약 확인·보낸 기록&apos;에서 그 줄이 &apos;보냄&apos;이고 보낸 시각이 적혔는지, 채팅이 한 번만 왔는지(10분 뒤 두 번째가 오지 않았는지), Power Automate 실행 기록에서 그 실행이 &apos;성공&apos;인지 봅니다.
          </li>
          <li>
            <b>언제</b>: 이 확인은 2.4.1부터 필요합니다(2.4.1은 2026-12-15 운영 반영). 배포 전마다, 흐름을 <b>새로 만들거나 넘겨받았을 때는 꼭</b> 합니다(새 학년도 체크리스트 › 인수인계 문서(Word)의 &apos;배포 권한 넘기기&apos; 운영 배포 순서 ⓪).
          </li>
        </ol>
      </div>
      <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap', margin: '6px 0' }}>
        <span>
          목록: <b>{listState.busy ? '확인 중…' : listState.name ? `'${listState.name}'` : '없음'}</b>
        </span>
        {!listState.name && <DefaultButton text={`📋 '${REMIND_LIST}' 목록 만들기`} disabled={listState.busy} onClick={makeList} />}
        {oldName && <DefaultButton text={`이름을 '${REMIND_LIST}'(으)로 바꾸기`} disabled={listState.busy} onClick={rename} />}
        {listState.url && (
          <ExternalFluentLink href={listState.url}>목록 열기</ExternalFluentLink>
        )}
      </div>
      {oldName && (
        <p className={styles.muted}>
          예전 이름입니다. 이름만 바꾸면 되고, 흐름은 목록을 이름이 아닌 고유 번호로 기억해서 그대로 돌아갑니다. 앱은 두 이름을 모두 찾습니다.
        </p>
      )}
      {listState.made && <MessageBar messageBarType={MessageBarType.success}>목록을 만들었습니다. 흐름의 목록 이름에서 &apos;{listState.name}&apos;을(를) 고르세요.</MessageBar>}
      {listState.renamed && <MessageBar messageBarType={MessageBarType.success}>목록 이름을 &apos;{REMIND_LIST}&apos;(으)로 바꿨습니다.</MessageBar>}
      {listState.error && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {listState.error}
        </MessageBar>
      )}

      <h4>흐름 구조</h4>
      <pre style={{ whiteSpace: 'pre', overflowX: 'auto', fontSize: 12, lineHeight: 1.5, padding: 10, background: 'var(--rs-sub)', borderRadius: 14 }}>{FLOW_TREE}</pre>

      <h4>붙여 넣을 식</h4>
      <p className={styles.muted}>
        &apos;복사&apos;를 누른 뒤 흐름의 그 칸에서 <b>식(fx)</b>에 붙여 넣습니다. 필터 쿼리와 Graph URI는 식이 아니라 칸에 그대로 붙여 넣습니다.
      </p>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>무엇</th>
              <th>넣는 곳</th>
              <th>값</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {FLOW_EXPR.map((x) => (
              <tr key={x.k}>
                <td style={{ whiteSpace: 'nowrap' }}>{x.k}</td>
                <td style={{ whiteSpace: 'nowrap' }} className={styles.muted}>
                  {x.where}
                </td>
                <td>
                  <code style={{ wordBreak: 'break-all' }}>{x.v}</code>
                </td>
                <td>
                  <DefaultButton text={copied === x.k ? '복사됨' : '복사'} onClick={() => copy(x.k, x.v)} />
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      <details style={{ marginTop: 10 }}>
        <summary>
          <b>자세히 보기</b> — 처음부터 만드는 순서
        </summary>
        <ol>
          <li>
            Teams <b>…(앱 더 보기) › Workflows</b> 또는 <code>make.powerautomate.com</code> › <b>만들기 › 예약된 클라우드 흐름</b>, 이름 <b>예약 알림 보내기</b>.
          </li>
          <li>
            <b>반복</b>: 간격 1주, 요일 <b>월~일 모두</b>(토·일 포함), 표준 시간대 <b>(UTC+09:00) 서울</b>, 시간(이 시간에) <b>0~23</b> 모두(하루 종일), 분 <b>0, 10, 20, 30, 40, 50</b>. ⋯ › 설정 › <b>동시성 제어 켜기, 1</b>.
          </li>
          <li>
            <b>SharePoint › 항목 가져오기</b>: 사이트 {config.siteUrl}, 목록 &apos;{listState.name || REMIND_LIST}&apos;, 필터 쿼리 = 위 표의 필터 쿼리. 고급 옵션 › <b>상위 개수 5000</b>, ⋯ › 설정 ›{' '}
            <b>페이지 매김 켜기, 임계값 5000</b>(안 켜면 100건까지만 읽어 나머지 알림이 그날 가지 않음). 목록 설정 › 인덱싱된 열에 <b>NotifyDate</b>를 더합니다.
          </li>
          <li>
            <b>각각에 적용</b>(value) 안에 <b>조건 A</b>(시간 조건 = true). 아래는 모두 조건 A의 <b>예</b> 쪽에 넣고, 아니요 쪽은 비워 둡니다.
          </li>
          <li>
            <b>조건 B</b>(채널 줄?). <b>아니요</b> 쪽: <b>Teams › 채팅 또는 채널에서 메시지 게시</b>, 게시자 흐름 봇, 게시 위치 흐름 봇과 채팅, 받는 사람 = <b>받는 사람 이메일</b>, 메시지 ={' '}
            <b>메시지</b>.
          </li>
          <li>
            조건 B <b>예</b> 쪽에 <b>조건 C</b>(배너 본문 있음? = false).
            <ul>
              <li>
                C <b>예</b>: <b>Teams › Microsoft Graph HTTP 요청 보내기</b>, URI = Graph URI, 메서드 POST, 본문 = Graph 본문, 콘텐츠 형식 application/json. 그 아래 <b>채널 메시지 게시</b>(흐름 봇,
                게시 위치 Channel, 팀·채널 = 위 표, 메시지 = 메시지), 실행 후 구성 = Graph 요청이 <b>실패함·시간 초과됨</b>일 때만.
              </li>
              <li>
                C <b>아니요</b>: 같은 <b>채널 메시지 게시</b>.
              </li>
            </ul>
          </li>
          <li>
            조건 B 아래에 <b>SharePoint › 항목 업데이트</b>(ID = ID, 제목 = 제목, 보냄 = 예), 실행 후 구성 = 조건 B <b>성공</b>만. 그 아래에 <b>항목 업데이트</b>를 하나 더(ID = ID, 제목 = 제목, 보냄 = 예, 보낸 시각 = 위 표의 보낸 시각 식, 실패 횟수·못 보냄은 비움), 실행 후 구성 = 앞 업데이트 <b>성공</b>. 제목은 목록의 필수 칸이라 비우면 막힙니다(항목 업데이트는 세 곳 모두 제목 = 제목). 보낸 시각을 따로 적어야 SentAt 열에 문제가 있어도 보냄 = 예는 적혀 같은 알림이 두 번 가지 않습니다. 보낸 시각은 앱의 &apos;예약 확인·보낸 기록&apos;에 &apos;실제 보낸 시각&apos;으로 보입니다.
          </li>
          <li>
            그 옆 <b>병렬 분기 추가</b> › <b>항목 업데이트</b>(ID = ID, 제목 = 제목, 실패 횟수·보냄·못 보냄 = 위 표), 실행 후 구성 = 조건 B <b>실패함·시간 초과됨</b>만. 실패하면 10분 뒤 다시 보내고, 3번째
            실패에서 멈춥니다. 앱 예약 목록에 &apos;⚠ 다시 시도 중&apos;·&apos;못 보냄&apos;으로 보이고, &apos;예약 확인·보낸 기록&apos;의 &apos;못 보낸 분께 다시 보내기&apos;로 다시 예약할 수 있습니다(두 번 가지 않게 알림 날이 지난 줄·같은 분께 같은 알림이 따로 걸려 있거나 이미 간 줄은 빼고 다시 보냄).
          </li>
          <li>저장 후 &apos;테스트&apos;로 한 번 돌려 봅니다. 자기에게 시험 알림을 하나 걸어 두고(예약 시각은 지금부터 10분쯤 뒤), 예약 시각 20분 뒤에 &apos;예약 확인·보낸 기록&apos;에서 &apos;보냄&apos;과 보낸 시각, 채팅이 한 번만 왔는지(10분 뒤 두 번째가 오지 않았는지), Power Automate 실행 기록에서 그 실행이 &apos;성공&apos;인지 확인합니다. 1:1 채팅은 &apos;Workflows&apos; 이름으로, 배너는 흐름을 만든 분 이름으로 올라갑니다.</li>
        </ol>
        <p className={styles.muted}>
          흐름 단계 이름이 &apos;각각에 적용&apos; 밖에서 쓰이면 <code>item()</code> 대신 <code>items(&apos;각각에_적용&apos;)</code>를 씁니다. 흐름을 만든 계정이 이 목록을 읽고 고칠 수 있어야 합니다. 목록
          열은 앱이 만듭니다(NotifyDate·NotifyTime·Body·ToEmail·Message·Sent·SendError·Tries·SentAt·Sender).
        </p>
      </details>
    </div>
  );
}
