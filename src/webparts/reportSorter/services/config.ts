import { Graph, friendlyError, isStatus } from './graph';
import { IHomeroom, IStudent, shortName } from './classify';
import { parseHomerooms, parseStudents, studentSheetWarnings } from './roster';
import { loadWorkbook, sheetToRows } from './excelSplit';
import { buildTimetable, enrollSheetYear, ITimetable } from './timetable';
import { IAccount, IMyName, INamedMail, ISchoolAccounts, deniedByHomonym, isMeStrict, permissionCheck, permissionWho, resolveMyName, waitsForAccounts } from './names';
import { IJsonTag, IStoreLocation, StoreConflictError, initUserData, isStoreConflict, mergeChanged, readJson, readJsonTagged, readText, stopUserSave, writeJson, writeJsonIf } from './store';
import { initAudit, stopAudit } from './audit';
import {
  IRoleChange,
  IRoleGuard,
  IRoleRecord,
  IRoles,
  ROLE_RECORD_FILE,
  RoleRead,
  applyRoles,
  cleanPeople,
  dismissNote,
  getAt,
  handoverFields,
  handoverState,
  lastGoodRoles,
  noteDismissed,
  originVersionOf,
  pickRoles,
  readRoleRecord,
  roleAtTime,
  roleDiff,
  roleLabel,
  roleMails,
  roleRecordPath,
  salvageAdmins,
  setAt,
  stripRoles,
  userIdOf,
  writeRoleRecord
} from './adminRecord';
import { secureAdminRecord } from './centerFolder';
import { setNoStudentReader, withNoStudentMerge } from './noStudentGroups';
import { withListMerge } from './settingsLists';
import type { IRoleRequest } from './roleGuard';
import { REQUESTS_MANY, adoptableGuard, applyGuard, cleanRequests, guardLinksMissing, guardPendingText, guardSnapshot, mergeGuard, mergePeople, recheckRequest, requestPathAllowed } from './roleGuard';
import { ITexts } from './guides';
import { INeisSettings } from './neis';
import { ISchoolCalSettings } from './schoolCal';
import { IAcademicSyncSettings } from './academicSync';
import { TEST_MARK, envName, isTestEnv } from './env';
import type { ITrainingSettings } from './training';
import type { IWeeklyPlanSettings } from './weeklyPlan';
import { deptOpens } from './deptSpace';
import type { IDeptSpaceSetting } from './deptSpace';
import type { INyHistory } from './newYearApply';

export interface IAppConfig {
  /** 보고서를 저장할 사이트 */
  siteUrl: string;
  /** 사이트 '문서' 라이브러리 안의 최상위 폴더 */
  rootFolder: string;
  /** 학생 통합 자료가 있는 사이트(비우면 siteUrl) */
  rosterSiteUrl?: string;
  /** '문서' 라이브러리 기준 학생 통합 자료 경로 */
  rosterFilePath: string;
  homeroomSheet: string;
  studentSheet: string;
  /** 수업·분반 조회: 선생님 통합 자료의 담당 수업(이동반 편성) 시트 */
  courseSheet?: string;
  /** 수업·분반 조회: 학생 통합 자료의 수강 시트 이름(같은 이름이 없으면 이 이름으로 시작하는 시트) */
  enrollSheetPrefix?: string;
  /** 선생님 통합 자료(담당 수업·교사 시간표·학급 시간표, '문서' 기준 경로. 비우면 학생 통합 자료와 같은 폴더의 '대진고 선생님 통합 자료.xlsx') */
  scheduleFilePath?: string;
  /** 선생님께 채팅 보내기: 이 그룹(메일 주소) 구성원만 목록에 보인다. 비우면 학교 계정 전체 */
  teacherGroupMail?: string;
  /** '오류·개선 요청'을 받을 관리자 */
  feedbackEmail?: string;
  feedbackName?: string;
  /** 수업 변경 안내 담당 기본값(이름 또는 이메일). 앱 설정 파일에 담당자가 저장되면 그것을 쓴다 */
  classChangeManagers?: string[];
  /** 예약 알림 목록 이름(siteUrl 사이트). 비우면 '예약 알림'·예전 이름 '수업변경 알림' 순으로 찾음 */
  remindListName?: string;
  /** 앱 설정 폴더('00. 앱 설정')를 둘 폴더의 SharePoint 공유 링크. 비우면 rootFolder 안 */
  settingsParentUrl?: string;
  /** 학적변동 엑셀의 SharePoint 공유 링크 */
  enrollFileUrl?: string;
}

/** 편의 기능이 쓰는 SharePoint 폴더('문서' 기준). 앱 설정(00. 앱 설정)·학교 자료(01. 학교 자료)가 이 안에 있다 */
export const APP_ROOT_FOLDER = '18. 대진고 편의 기능 설정 폴더(관계자 외 손대지 마시오)';
/** 통합 자료 두 파일이 있는 폴더('문서' 기준). 테스트 환경은 같은 이름 뒤에 (테스트)가 붙은 폴더(envConfig) */
export const DATA_FOLDER = `${APP_ROOT_FOLDER}/01. 학교 자료`;
/** 학생 통합 자료(학생·반·담임·수강) */
export const STUDENT_FILE_NAME = '대진고 학생 통합 자료.xlsx';
/** 선생님 통합 자료(선생님·담당 수업·교사 시간표·학급 시간표) */
export const TEACHER_FILE_NAME = '대진고 선생님 통합 자료.xlsx';

/**
 * 통합 자료로 바꾸기 전에 쓰던 파일 경로·시트 이름. 알아보기 전용이다.
 * 예전 파일은 그 자리에 그대로 두고 앱·API·실행기는 읽지도 쓰지도 않는다(열기·기본값·대신 읽기·안내 모두 없음).
 * 이 목록은 페이지·테넌트 속성이나 관리 › 파일·연결에 옛 값이 남아 있을 때 '연결 안 됨'으로 보고
 * 관리자에게 새 통합 자료를 연결하라고 알리는 데만 쓴다. 옛 경로·이름을 다른 곳에 적지 않는다(noLegacyRefs.test.ts가 막음).
 */
export const LEGACY_CONFIG_VALUES: string[] = [
  '00. DJ, Home/01. DJ/10. 교육정보부/학생계정/구글 및 MS 학생 계정(구글, MS 계정 동일함)/대진고 학생 계정 정리 및 선택과목 분반 정리(구글, MS).xlsx',
  '담임 명단',
  '계정',
  '이동반 편성(입력)',
  '학생편성현황(',
  // 옛 시간표 엑셀(옛 명단 엑셀과 같은 폴더)
  '00. DJ, Home/01. DJ/10. 교육정보부/학생계정/구글 및 MS 학생 계정(구글, MS 계정 동일함)/시간표(담임, 반별).xlsx',
  // 통합 자료를 처음 둔 폴더(18 폴더의 '01. 학교 자료'로 옮김)
  '00. DJ, Home/01. DJ/10. 교육정보부/대진고 편의 기능 통합 자료/대진고 학생 통합 자료.xlsx',
  '00. DJ, Home/01. DJ/10. 교육정보부/대진고 편의 기능 통합 자료/대진고 선생님 통합 자료.xlsx',
  '00. DJ, Home/01. DJ/10. 교육정보부/대진고 편의 기능 통합 자료(테스트)/대진고 학생 통합 자료.xlsx',
  '00. DJ, Home/01. DJ/10. 교육정보부/대진고 편의 기능 통합 자료(테스트)/대진고 선생님 통합 자료.xlsx'
];

/** 옛 값 가운데 파일 경로('.xlsx'로 끝남): 앞 폴더와 파일 이름 */
const legacyPaths = (): { dir: string; name: string }[] =>
  LEGACY_CONFIG_VALUES.filter((v) => /\.xlsx$/i.test(v)).map((v) => ({ dir: v.slice(0, v.lastIndexOf('/')), name: v.slice(v.lastIndexOf('/') + 1) }));
const pathKey = (v: string): string => String(v || '').replace(/\\/g, '/').replace(/^\/+|\/+$/g, '').replace(/\s+/g, ' ').trim();

/**
 * 옛 파일인가(알아보기 전용, 읽지 않음). name: 파일 이름, parentPath: '문서' 기준 폴더 경로(모르면 비움).
 * 통합 자료와 이름이 다른 옛 파일은 이름으로, 옛 통합 자료 폴더의 같은 이름 파일은 폴더 경로로 안다.
 */
export function isLegacyFile(name?: string, parentPath?: string): boolean {
  const n = pathKey(name || '');
  const d = pathKey(parentPath || '');
  return legacyPaths().some((x) => {
    const sameDir = !!d && (d === pathKey(x.dir) || d.slice(-(pathKey(x.dir).length + 1)) === `/${pathKey(x.dir)}`);
    if (x.name === STUDENT_FILE_NAME || x.name === TEACHER_FILE_NAME) return sameDir && (!n || n === x.name);
    return n === pathKey(x.name);
  });
}

/** 공유 주소(webUrl)에서 '문서' 아래 폴더 경로를 짐작한다(못 하면 ''). 끝부분이 같은지만 보므로 앞에 사이트·라이브러리 경로가 붙어도 된다 */
const dirOfUrl = (u?: string): string => {
  try {
    const p = decodeURIComponent(new URL(String(u || '')).pathname);
    return p.slice(0, Math.max(0, p.lastIndexOf('/')));
  } catch {
    return '';
  }
};

/**
 * 새 학년도 바꾸기 기록 가운데 보관본 대상이 예전(통합 자료로 바꾸기 전) 파일인 기록인가(검토 8회차 I13).
 * 이런 기록은 되돌리기·이어 하기 대상으로 내놓지 않고 명단 학년도에도 쓰지 않는다(앱은 예전 파일을 읽지도 쓰지도 않음)
 */
export function isLegacyHistory(h: { backups?: { target?: { name?: string; webUrl?: string } }[] } | undefined): boolean {
  return !!h && Array.isArray(h.backups) && h.backups.some((b) => !!b && !!b.target && isLegacyFile(b.target.name, dirOfUrl(b.target.webUrl)));
}

export const DEFAULT_CONFIG: IAppConfig = {
  siteUrl: 'https://sen1098.sharepoint.com/sites/2026_-wetab',
  rootFolder: '17. 학생보고서',
  rosterFilePath: `${DATA_FOLDER}/${STUDENT_FILE_NAME}`,
  // 선생님 통합 자료는 정하지 않으면 학생 통합 자료와 같은 폴더(scheduleFilePath()가 정함)
  scheduleFilePath: undefined,
  homeroomSheet: '반·담임',
  studentSheet: '학생',
  courseSheet: '담당 수업',
  enrollSheetPrefix: '수강',
  teacherGroupMail: 'd001@daejin.sen.hs.kr',
  feedbackEmail: 't077@daejin.sen.hs.kr',
  feedbackName: '최기쁨',
  classChangeManagers: ['김태완'],
  settingsParentUrl: 'https://sen1098.sharepoint.com/:f:/s/2026_-wetab/IgBvuqtJ2CvBR6v6oKtOW5dUAYlLG7G0bQJgvQsaD65ZxjI?e=JM1y9t',
  enrollFileUrl: 'https://sen1098.sharepoint.com/:x:/s/2026_-wetab/IQBpOXxQLqJYRYyBr1UNEoDBAQxBHRaM2shZ49Hp7CvToDk'
};

/** 테스트 환경의 통합 자료 폴더: '01. 학교 자료(테스트)'(이름이 (테스트)로 끝나 testGuard가 쓰기를 허락함) */
export const TEST_DATA_FOLDER = `${DATA_FOLDER}${TEST_MARK}`;

/**
 * 이 환경(운영·테스트)의 앱 구성. 웹 버전(web/main.tsx)과 API(api/src/context.ts)가 함께 쓴다.
 * 테스트 환경(setAppEnv('test'): 웹은 VITE_APP_ENV=test, API는 RS_APP_ENV=test)에서는
 * 보고서 폴더·예약 알림 목록을 (테스트) 이름으로, 기본 학생·선생님 통합 자료를 '01. 학교 자료(테스트)' 폴더의 사본으로 읽는다.
 * 기본값과 다르게 정한 경로는 그대로 둔다. 선생님 통합 자료는 기본값(비움)이면 학생 통합 자료와 같은 폴더(scheduleFilePath)
 */
export function envConfig(base: IAppConfig = DEFAULT_CONFIG): IAppConfig {
  if (!isTestEnv()) return base;
  return {
    ...base,
    rootFolder: envName(base.rootFolder),
    remindListName: envName(base.remindListName || '예약 알림'),
    rosterFilePath: base.rosterFilePath === DEFAULT_CONFIG.rosterFilePath ? `${TEST_DATA_FOLDER}/${STUDENT_FILE_NAME}` : base.rosterFilePath
  };
}

export interface IAppData {
  driveId: string;
  rosterDriveId: string;
  homerooms: IHomeroom[];
  students: IStudent[];
  me: { id: string; displayName: string; mail?: string; userPrincipalName: string };
  myClass?: IHomeroom;
  /** 수업·분반 조회 데이터(읽지 못하면 오류 문구만 담는다) */
  timetable?: ITimetable;
  timetableError?: string;
  /** 학생 통합 자료를 읽지 못했을 때 그 이유(이때 homerooms·students는 비어 있음) */
  rosterError?: string;
  /** 학생 통합 자료는 읽었지만 알릴 것('학생' 시트에 계정·동아리 열이 없음 등) */
  rosterWarnings?: string[];
  /**
   * 학생 통합 자료 '수강' 시트의 학년도(가장 많이 적힌 값). 새 학년도 바꾸기 기록이 없어도 '학생' 시트가
   * 어느 학년도 것인지 파일 자체로 알기 위해 쓴다(rosterYearFor). 읽지 못하면 없음
   */
  rosterYear?: number;
  /** 이 자료(학생 명단 등)를 읽은 때. 그 뒤 이 창에서 명단을 바꾸거나 되돌렸으면 기억한 명단은 옛것이다(rosterFileYearFor) */
  loadedAt?: number;
  /** 앱 안에서 바꾸는 설정(담당자 등) */
  settings: IAppSettings;
  /** 설정을 저장하는 폴더 */
  settingsLoc: IStoreLocation;
  /** 이 데이터를 읽을 때 쓴 앱 구성(동아리 칸처럼 통합 자료에 다시 쓸 때 같은 파일을 찾는다) */
  config?: IAppConfig;
}

export interface IPerson {
  name: string;
  email?: string;
}

export interface IDeptSetting {
  name: string;
  people: IPerson[];
  /** 부서 공간(2.1.0)에서 쓰는 바뀌지 않는 번호. 부서 이름을 바꿔도 부서 공간 설정·내용이 그대로 이어진다 */
  id?: string;
}

export interface ISubjectSetting {
  name: string;
  courses: { name: string; people: IPerson[] }[];
  /** true면 세부 교과 없이 교과 아래에 선생님을 바로 둔다(people) */
  direct?: boolean;
  people?: IPerson[];
}

/** 관리자가 앱 화면에서 바꾸는 설정. 사이트 문서에 JSON 파일로 저장한다 */
export interface IAppSettings {
  /** 수업 변경 안내 담당자(비어 있으면 config 기본값) */
  classChangeManagers?: IPerson[];
  /** 관리자(오류·개선 요청을 받고 담당자를 바꿀 수 있는 사람). 비어 있으면 config의 feedbackEmail */
  admins?: IPerson[];
  /** 수업 변경 안내 머리말·맺음말(담당자끼리 함께 씀) */
  classChangeTexts?: { head: string; foot: string };
  /** 기능별 켜기·끄기(없으면 모두 사용) */
  features?: { [key: string]: IFeatureState };
  /** 처음 화면 타일 순서(기능 key). 없거나 빠진 기능은 기본 순서대로 뒤에 */
  featureOrder?: string[];
  /**
   * 2.4.41부터 쓰는 처음 화면 기능 순서(묶음 안 차례). 없으면 묶음의 기본 차례(services/homeGroups.ts).
   * featureOrder는 묶음이 없던 때의 순서라 새 화면에는 쓰지 않고 값만 남겨 둔다
   */
  homeOrder?: string[];
  /** 받는 선생님 고르기 › 교과별: 관리자가 정한 교과 › 세부 교과 › 선생님. 없으면 교사 시간표로 자동 */
  subjectGroups?: ISubjectSetting[];
  /** 받는 선생님 고르기 › 부서별: 관리자가 정한 부서 › 선생님. 없으면 계정의 부서 */
  deptGroups?: IDeptSetting[];
  /** 부서 공간(2.1.0): 부서 묶음 id → 켜기·아이콘·부서 관리자 */
  deptSpaces?: { [id: string]: IDeptSpaceSetting };
  /** 같은 이름 선생님 연결표: 괄호 이름('김영수(국어)') → 계정. 담임 명단에 이메일이 없는 분을 관리자가 정한다 */
  homonyms?: { name: string; email: string; account?: string }[];
  /** 선생님 명단 출처(채팅 보내기·담당자 고르기). 없으면 config.teacherGroupMail */
  teacherSource?: ITeacherSource;
  /** 파일 위치(공유 링크). 비우면 config 기본 경로. duty = 지도별 당번표 엑셀 공유 링크(비우면 앱 설정 폴더의 '○○ 당번표.xlsx') */
  files?: { roster?: string; schedule?: string; enroll?: string; duty?: { [kind: string]: string } };
  /** 처음 화면 공지 */
  notice?: { text: string; tone?: 'info' | 'warning'; until?: string };
  /** '새 기능 준비 중' 카드 문구 */
  soon?: { next?: string; ask?: string };
  /** 항목별 마지막 변경(누가, 언제) */
  changes?: { [key: string]: { by: string; at: string } };
  /** 학적변동: 입력 담당자, 알림 채널, 알림 머리말 */
  enrollment?: {
    managers?: IPerson[];
    channel?: { teamId: string; channelId: string; teamName: string; channelName: string };
    head?: string;
    /** 생년월일·세부사유를 누구에게 보일지(1.62.0). 없으면 모든 선생님(예전 동작) */
    privacy?: IEnrollPrivacy;
  };
  /** 학생을 넣을 수 없는 팀 id(11회차 g4, 관리 › 파일·연결, 이름은 메모). 학교 전체 팀은 빼도 teamMembers.ALWAYS_BLOCKED_TEAMS가 늘 막음 */
  noStudentTeams?: { id: string; name?: string }[];
  /** 🧰 M365 간편 관리센터(1.86.0): 관리자 말고도 쓸 담당자(이메일로 판정) */
  m365?: { managers?: IPerson[] };
  /** 시간표 짜기를 쓰는 선생님(관리자는 늘 씀) */
  ttMake?: { managers?: IPerson[] };
  /** 반 배정을 쓰는 선생님(관리자는 늘 씀) */
  classAssign?: { managers?: IPerson[] };
  /** 시험 감독 알림(수업 변경 안내 안 탭, 담당자 같음): 감독배정표를 올릴 채널 */
  exam?: {
    channel?: { teamId: string; channelId: string; teamName: string; channelName: string };
  };
  /** 지도 당번: 지도별 담당자, 안내 문구, 자리(인원), 예약 알림 기본값 */
  duty?: {
    managers?: { [kind: string]: IPerson[] };
    notices?: { [kind: string]: string };
    /** 예약 알림에만 쓰는 안내 문구(비우면 notices를 씀) */
    remindNotices?: { [kind: string]: string };
    slots?: { [kind: string]: { name: string; desc?: string }[] };
    remind?: { [kind: string]: { days: number[]; cc: boolean } };
    /** 당번 없는 날(개교기념일 등, 공휴일 말고): 날짜 → 메모. 모든 지도에 적용 */
    offDays?: { [date: string]: string };
    /** 지도마다 들어가는 선생님(관리 › 지도 당번 선생님): 그룹 + 더한 분 − 뺀 분. 저장하면 그 지도 당번표 엑셀 '선생님' 시트에 반영 */
    pool?: { [kind: string]: ITeacherSource };
    /** 자동 허락(지도별): 켜면 바꿀 선생님을 정한 변경 요청은 담당자 확인 없이 바로 당번표에 반영하고 채팅으로 알린다 */
    autoAccept?: { [kind: string]: boolean };
  };
  /** 특별실 예약: 특별실 목록(번호·이름·설명), 하루 교시 수 */
  rooms?: { list: { id: string; name: string; desc?: string; /** 숨김(보관, 1.62.0) */ hidden?: boolean }[]; periods?: number; /** 교시 끝 시각('HH:mm', 1교시부터, 비면 지난 교시 막기 안 함) */ periodEnds?: string[] };
  /** NEIS 개방 포털(학사일정·급식). 인증키는 관리자만 넣음 */
  neis?: INeisSettings;
  /** 학교 학사력 예비(Outlook 게시 ICS 주소·학사력.json). 1.84.0부터 academicSync 계정을 Graph로 바로 읽고, 못 읽을 때만 씀 */
  schoolCal?: ISchoolCalSettings;
  /** 학사력 계정·일정: 학사력 일정 넣기(1.75.0)와 학교 학사력 바로 읽기(1.84.0) */
  academicSync?: IAcademicSyncSettings;
  /** 1.68~1.69에 있던 '담당자 요청 바로 허락'(없앰). 그 버전이 남은 기기에서 바로 담당자가 되지 않게 모두 끔으로 적어 둔다(ReportSorter) */
  requestAutoApprove?: { [group: string]: boolean };
  /** 연수증 제출: 부서·부서별 담당자 */
  training?: ITrainingSettings;
  /** 주간 업무 계획: 부서 순서·이름표·담당자, Word 저장 폴더, 마감 */
  weeklyPlan?: IWeeklyPlanSettings;
  /** 관리자가 고친 설명(처음 화면 타일·기능 안 안내 상자). 기본값과 다른 것만 */
  texts?: ITexts;
  /** 새 학년도 바꾸기 기록(최근 10개, 보관본 위치 포함 → 되돌리기) */
  newYear?: {
    history?: INyHistory[];
    /**
     * 지금 '학생' 시트 명단의 학년도(끝난·되돌리지 않은 가장 최근 '학생 명단' 바꾸기의 학년도, withHistory가 적음).
     * 실행기 '학생 명단 맞추기'가 읽어 이 값이 실행기 학년도보다 크면(2월에 새 학년도 명단으로 바꿈) 3월 1일 전에는 맞추지 않는다(검토 6회차 G5)
     */
    rosterYear?: number;
  };
  updatedBy?: string;
  updatedAt?: string;
  /** 권한 명단(권한 명단.json)을 만든 때. 있으면 그 파일이 없어졌을 때 '없어짐'으로 알린다(안내 문구만 다름) */
  rolesSince?: string;
  /**
   * 담당자 인수인계 요청(3회차, R2F-7): 권한 명단 파일은 관리자만 고칠 수 있어, 관리자가 아닌 담당자가 자기 명단을 바꾸면
   * 여기에 남기고 관리자가 ⚙️ 관리 › 담당자·권한에서 확인해 반영한다. 누구나 고칠 수 있는 칸이라 요청일 뿐 권한은 아니다.
   */
  roleRequests?: IRoleRequest[];
}

/** 인수인계 요청·넓히는 칸 보호(R2F-6·7)는 roleGuard.ts에 있다(여기서도 내보냄) */
export type { IRoleRequest } from './roleGuard';
export { GUARD_FIELDS_TEXT, GUARD_LINKS_TEXT, adoptableGuard, applyGuard, cleanRequests, guardDiffLines, guardSnapshot, guardSummary, linkLabel, mergeGuard, mergePeople, requestAuthor, requestAuthorChecker, requestKey, requestResult } from './roleGuard';
export type { RequestAuthor } from './roleGuard';
export { roleLabel, salvageAdmins } from './adminRecord';

/** all = 모두, managers = 관리자·담당자만(담당자가 있는 기능), admin = 관리자만(점검 중·숨김), off = 예전 값 */
export type FeatureMode = 'all' | 'managers' | 'admin' | 'off';
export interface IFeatureState {
  mode: FeatureMode;
  /** 일반 선생님께 보일 '점검 중' 이유 */
  note?: string;
  /** 관리자만·끔일 때 일반 선생님 화면에서 타일을 아예 숨김(기본: '점검 중' 회색 타일) */
  hide?: boolean;
}

export interface ITeacherSource {
  /** 그룹 메일 주소들(구성원을 합침) */
  groups: { mail: string; name?: string }[];
  /** 그룹 밖에서 더할 선생님 */
  include?: IPerson[];
  /** 뺄 계정(이메일, 소문자) */
  exclude?: string[];
}

export const SETTINGS_FOLDER = '00. 앱 설정';
export const SETTINGS_FILE = '편의 기능 설정.json';

/** 처음 읽은(또는 마지막으로 저장한) 학교 설정: 저장할 때 바뀐 칸만 최신 파일에 얹는 기준 */
let settingsBase: IAppSettings = {};
/** 설정 파일을 읽지 못한 채 열렸는지(이때 저장하면 설정이 통째로 지워지므로 막는다) */
let settingsReadFailed = false;
/** 설정 폴더 공유 링크를 열지 못했는지 */
let shareLinkFailed = false;
/**
 * 권한 명단('권한 명단.json', N-1·R1F-5) 상태. 관리자·담당자 명단은 이 파일의 판 사슬로만 믿는다(설정 파일의 명단 칸은 믿지 않음).
 * loadAppData가 정하고, 명단을 저장할 때 다시 읽는다. 'unread'는 앱 자료를 읽기 전(시험)뿐이다.
 */
interface IRoleState {
  read: RoleRead | { kind: 'unread' };
  /** 지금 믿는 명단 */
  roles: IRoles;
  /** 파일을 믿을 수 없어 이 기기(서버)가 마지막으로 확인한 명단으로 버티는 중 */
  fromCache: boolean;
  /** 설정 파일에 적힌 명단(믿지 않음: 차이 안내·옮기기에만) */
  fileRoles: IRoles;
  /** 설정 파일에 '권한 명단을 만든 적 있음' 표시가 있었는지(안내 문구만 다름) */
  since: boolean;
  /** 권한을 넓히는 설정 칸의 믿을 수 있는 값(R2F-6). 없으면 설정 파일 값 그대로 */
  guard?: IRoleGuard;
  /** 설정 파일의 명단 밖 모양(설정에 없는 부서의 명단 찾기, R2C-17) */
  fileShape: IAppSettings;
  /** 설정 파일의 인수인계 요청(R2F-7) */
  requests: IRoleRequest[];
}
const EMPTY_STATE: IRoleState = { read: { kind: 'unread' }, roles: {}, fromCache: false, fileRoles: {}, since: false, fileShape: {}, requests: [] };
let roleState: IRoleState = EMPTY_STATE;
/** 기본 관리자(앱 구성의 feedbackEmail): 권한 명단 믿음의 출발점 */
let roleOrigin: IPerson[] = [];
/** 권한 명단 파일 권한 맞추기 결과 안내(기다리지 않고 돌기 때문에 나중에 채워진다) */
let lockNote: { text: string; who: 'default' | 'admins' } | undefined;
const noteListeners: (() => void)[] = [];

/** 학교 설정을 제대로 읽지 못해 저장을 막고 있으면 true(처음 화면에 안내를 띄운다) */
export function settingsUnavailable(): boolean {
  return settingsReadFailed || shareLinkFailed;
}

/** 이 환경의 앱 설정 폴더 이름(테스트 환경은 '00. 앱 설정(테스트)') */
export function settingsFolderName(): string {
  return envName(SETTINGS_FOLDER);
}

/** 테스트 환경을 처음 열 때: 운영 설정 파일을 테스트 설정 폴더로 한 번 복사한다(그 뒤로는 따로 움직임) */
async function copyProductionSettings(graph: Graph, parent: { driveId: string; id: string }, testFolderId: string): Promise<void> {
  try {
    const prod = await graph.childAt(parent.driveId, parent.id, SETTINGS_FOLDER);
    if (!prod) return;
    const prev = await readJson<IAppSettings>(graph, { driveId: parent.driveId, folderId: prod.id }, SETTINGS_FILE).catch(() => undefined);
    if (prev) await writeJson(graph, { driveId: parent.driveId, folderId: testFolderId }, SETTINGS_FILE, prev);
  } catch {
    /* 복사하지 못하면 빈 설정으로 시작 */
  }
}

/** 앱 설정 폴더 찾기: 공유 링크 폴더 안 '00. 앱 설정'(없으면 예전 위치에서 옮기거나 새로 만듦). 실패하면 예전 위치 */
async function findSettingsFolder(graph: Graph, cfg: IAppConfig, driveId: string): Promise<IStoreLocation> {
  shareLinkFailed = false;
  const folderName = settingsFolderName();
  const oldPath = `${cfg.rootFolder}/${folderName}`;
  const shareUrl = cfg.settingsParentUrl !== undefined ? cfg.settingsParentUrl : DEFAULT_CONFIG.settingsParentUrl;
  if (shareUrl) {
    try {
      const parent = await graph.resolveShare(shareUrl);
      let f = await graph.childAt(parent.driveId, parent.id, folderName);
      if (!f && isTestEnv()) {
        f = await graph.createFolderIn(parent.driveId, parent.id, folderName);
        await copyProductionSettings(graph, parent, f.id);
      }
      if (!f) {
        const old = await graph.getItemByPath(driveId, oldPath).catch(() => undefined);
        if (old) {
          try {
            f = await graph.moveItem(driveId, old.id, parent.driveId, parent.id);
          } catch {
            /* 다른 드라이브면 옮기지 못한다: 아래에서 새로 만들고 설정 내용만 옮긴다 */
          }
        }
        if (!f) {
          f = await graph.createFolderIn(parent.driveId, parent.id, folderName);
          const prev = old ? await readJson<IAppSettings>(graph, { driveId, path: oldPath }, SETTINGS_FILE).catch(() => undefined) : undefined;
          if (prev) await writeJson(graph, { driveId: parent.driveId, folderId: f.id }, SETTINGS_FILE, prev);
        }
      }
      return { driveId: parent.driveId, folderId: f.id, webUrl: f.webUrl };
    } catch (e) {
      // 잠깐의 네트워크·권한 문제면 앱을 기본값으로 열지 않고 다시 시도하게 한다(점검 중 기능이 열리는 일 방지)
      if (!isStatus(e, 404) && !isStatus(e, 400) && !isStatus(e, 403)) throw new Error(`학교 설정 폴더를 열지 못했습니다. ${friendlyError(e)}`);
      // 링크가 없어졌거나 권한이 없으면 예전 위치에서 읽기만 한다(엉뚱한 곳에 설정을 새로 저장하지 않도록 저장은 막는다)
      shareLinkFailed = true;
    }
  }
  return { driveId, path: oldPath };
}

/** 지금 저장된 학교 설정만 읽어 본다(저장 기준값은 건드리지 않음). 명단 칸은 믿을 수 있는 명단으로 바꿔 준다. 못 읽으면 undefined */
export async function peekSettings(graph: Graph, loc: IStoreLocation): Promise<IAppSettings | undefined> {
  try {
    return withTrustedRoles((await readJson<IAppSettings>(graph, loc, SETTINGS_FILE)) || {});
  } catch {
    return undefined;
  }
}

const mailsOf = (list: IPerson[] | undefined): string[] =>
  (Array.isArray(list) ? list : []).map((p) => String((p && p.email) || '').trim().toLowerCase()).filter((m) => !!m);
const myMails = (me: Pick<IAppData['me'], 'mail' | 'userPrincipalName'>): string[] =>
  [me.mail, me.userPrincipalName].map((x) => String(x || '').trim().toLowerCase()).filter((x, i, a) => !!x && a.indexOf(x) === i);

/**
 * 지금 그 부서에 실제로 열려 있는 담당자용 기능: 설정 파일과 권한 명단 보호값을 모두 새로 읽는다
 * (앱을 열 때 읽은 보호값은 다른 관리자가 그 뒤에 연 것을 모른다). 못 읽으면 undefined
 */
export async function deptOpensNow(graph: Graph, loc: IStoreLocation, id: string): Promise<string[] | undefined> {
  try {
    const raw = (await readJson<IAppSettings>(graph, loc, SETTINGS_FILE)) || {};
    // 명단을 믿지 못하는 동안(보호 시작 전·읽기 실패)에는 화면과 같은 기준으로 본다(새로 고쳐도 늘 다르다고 막히지 않게)
    if (roleState.read.kind !== 'record') return deptOpens(withTrustedRoles(raw), id);
    const r = await readRoleRecord(graph, loc, { mails: mailsOf(roleOrigin) });
    return r.kind === 'record' ? deptOpens(applyGuard(raw, r.rec.guard), id) : undefined;
  } catch {
    return undefined;
  }
}

/** 앱 자료를 읽을 때 쓴 앱 구성(trustedSettingsNow의 기본 관리자) */
let loadedCfg: IAppConfig | undefined;

/**
 * 지금 믿을 수 있는 관리자 메일과 학교 설정(연수 확인 파일처럼 '누가 썼는지'를 확인할 때, U-3·R1C-1).
 * 관리자·담당자 명단은 권한 명단 기준. 앱 자료를 아직 읽지 않았으면 undefined.
 */
export function trustedSettingsNow(): { admins: string[]; settings: IAppSettings } | undefined {
  if (!loadedCfg) return undefined;
  const settings = withTrustedRoles(settingsBase);
  return { admins: mailsOf(effectiveAdmins(loadedCfg, settings)), settings };
}

/**
 * 설정의 관리자·담당자 명단 칸을 권한 명단(믿을 수 있는 명단)으로 바꿔 끼우고(설정 파일에 적힌 명단은 믿지 않음),
 * 권한을 넓히는 칸(기능 공개 범위·부서 인원·같은 이름 연결)은 믿을 수 있는 값보다 넓으면 그 값으로 좁힌다(R2F-6)
 */
function withTrustedRoles(s: IAppSettings): IAppSettings {
  if (roleState.read.kind === 'unread') return s;
  return applyGuard(applyRoles(s, roleState.roles), roleState.guard);
}

const personKey = (p: IPerson): string => ((p && p.email) || '').trim().toLowerCase() || `name:${((p && p.name) || '').trim()}`;

/**
 * 기본 관리자 + 마지막으로 확인한 명단(파일을 믿을 수 없을 때. 설정 파일로는 돌아가지 않는다: R1C-2·R1F-1).
 * 기억한 명단이 없거나 수업 변경 담당자를 정한 적이 없으면 수업 변경 담당자는 비운다(소스 기본값의 이름만 적힌 분에게 열리지 않게, R2F-15).
 * itemId: 지금 파일 id(있으면 다른 파일에서 확인한 기억은 버림, R2C-16)
 */
function fallbackRoles(loc: IStoreLocation, itemId?: string): { roles: IRoles; fromCache: boolean; guard?: IRoleGuard } {
  const good = lastGoodRoles(loc, itemId);
  const admins = roleOrigin.slice();
  if (!good) return { roles: { admins, classChangeManagers: [] }, fromCache: false };
  (good.roles.admins || []).forEach((p) => {
    if (!admins.some((x) => personKey(x) === personKey(p))) admins.push(p);
  });
  return { roles: { ...good.roles, admins, classChangeManagers: good.roles.classChangeManagers || [] }, fromCache: true, ...(good.guard ? { guard: good.guard } : {}) };
}

const isPlainObj = (v: unknown): v is Record<string, unknown> => !!v && typeof v === 'object' && !Array.isArray(v);

const itemOf = (read: RoleRead): string | undefined => (read.kind === 'untrusted' ? read.tag.itemId : undefined);

function setRoleState(read: RoleRead, loc: IStoreLocation, settings: IAppSettings): void {
  const file = { fileRoles: pickRoles(settings), since: !!settings.rolesSince, fileShape: stripRoles(settings), requests: cleanRequests(settings.roleRequests) };
  if (read.kind === 'record') roleState = { read, roles: read.rec.roles, fromCache: false, ...(read.rec.guard ? { guard: read.rec.guard } : {}), ...file };
  else roleState = { read, ...fallbackRoles(loc, itemOf(read)), ...file };
}

const isDefaultAdmin = (me: Pick<IAppData['me'], 'mail' | 'userPrincipalName'>): boolean => {
  const mine = myMails(me);
  return mailsOf(roleOrigin).some((m) => mine.indexOf(m) >= 0);
};
const isTrustedAdmin = (me: Pick<IAppData['me'], 'mail' | 'userPrincipalName'>): boolean =>
  !!loadedCfg && isAdmin(loadedCfg, { me, settings: applyRoles({}, roleState.roles) });

/** 다음 기본 관리자가 이미 지금 기본 관리자인가(앱 구성을 그분으로 바꿔 배포함: 넘기기 끝, R4F-3) */
const succIsOrigin = (rec: IRoleRecord | undefined): boolean => !!rec && !!rec.successor && mailsOf(roleOrigin).indexOf(personKey(rec.successor)) >= 0;

/** 권한 명단 상태(관리 화면 안내·옮기기 판단용) */
export interface IRoleStatus {
  kind: 'unread' | 'record' | 'absent' | 'untrusted' | 'error';
  /** 파일에 관리자가 아닌 분이 고친 흔적(그 부분은 무시함) */
  tampered: boolean;
  /** 마지막으로 확인한 명단으로 버티는 중 */
  fromCache: boolean;
  /** 권한 명단을 만든 적 있음(설정 파일 표시) */
  since: boolean;
  /** 설정 파일에 적힌 명단과 믿을 수 있는 명단이 다른 칸(설정에 없는 부서의 명단은 빼고) */
  fileDiff: IRoleChange[];
  /** 권한 명단에만 있고 설정 파일에는 그 부서가 없는 명단(화면에 안 보임, R2C-17) */
  orphans: IRoleChange[];
  /** 설정 파일에 적힌 명단(옮기기 확인 화면에 보여 줌) */
  fileRoles: IRoles;
  /** 믿고 있는 명단 */
  roles: IRoles;
  /** 기본 관리자 */
  origin: IPerson[];
  /** 담당자 인수인계 요청(R2F-7) */
  requests: IRoleRequest[];
  /** 넓히는 칸 보호를 시작했는지(R2F-6) */
  guarded: boolean;
  /** 지금 보호값(새로 보호할 칸 안내에 씀, R6U-4) */ guard?: IRoleGuard;
  /** 판 기록이 꺼져 있음(R2F-14) */
  versioningOff: boolean;
  /** 다음 기본 관리자와 그분의 인수 확인(R2F-12) */
  successor?: IPerson;
  successorSaved: boolean;
  /** 넘기기 기록(R5F-2·R5U-5). unknown = 앞 기본 관리자를 알 수 없음(예전 앱 버전에서 정함, R6C-3), guess = 판 내용으로만 짐작한 분(기본 관리자가 확인해야 적음, R8C-2) */ handover?: Pick<IRoleRecord, 'successorBy' | 'pastOrigins'> & { unknown?: boolean; guess?: string };
  /** 믿을 수 없는 파일의 지금 내용(기본 관리자가 보고 고를 때만, R2F-12) */
  latest?: IRoleRecord;
  /** 기본 관리자가 저장한 판이 오래되었거나 판 기록에서 밀려남: 기본 관리자가 '명단 다시 저장'(R3F-6) */
  originStale?: boolean;
  /** 인수인계 요청이 많아 오래된 것부터 빠질 수 있음(R3F-4) */
  requestsMany?: boolean;
  why?: string;
}

const isDeptPath = (p: string[]): boolean => p[0] === 'deptSpaces' || (p[0] === 'weeklyPlan' && p[1] === 'depts');
/** 설정 파일에 그 부서가 없어 설정에 끼울 수 없는 명단 칸 */
const orphanPath = (p: string[]): boolean => isDeptPath(p) && !isPlainObj(getAt(roleState.fileShape, p.slice(0, -1)));

/** 권한 명단을 믿기 전에 평소 화면에서 명단을 바꾸려 할 때(R2C-1) */
export const ROLES_ADOPT_FIRST_MSG =
  "관리자·담당자 명단 보호를 시작하기 전이라(또는 권한 명단 파일을 믿을 수 없어) 명단을 바꾸지 않았습니다. 지금 바꾸면 설정 파일에 적힌 다른 관리자·담당자가 모두 빠질 수 있습니다. 먼저 기본 관리자가 ⚙️ 관리 › 담당자·권한에서 '명단 옮기기 확인'을 눌러 주세요.";
/** 위와 같은 때 관리자가 아닌 담당자에게(R3U-6: 담당자는 관리 화면을 열 수 없고, 겁주는 말은 관리자 화면에만) */
export const rolesAdoptFirstTeacherMsg = (who: string): string =>
  `지금은 관리자·담당자 명단 보호를 시작하기 전이라 담당자를 바꿀 수 없습니다. 기본 관리자${who ? `(${who} 선생님)` : ''}에게 '명단 옮기기 확인'을 부탁해 주세요. 그 뒤 다시 열면 바꿀 수 있습니다.`;
/** 판 기록이 꺼져 있을 때 기본 관리자가 아닌 분이 명단을 쓰려 할 때(R2F-14) */
export const VERSIONING_OFF_MSG =
  "앱 설정 폴더 문서 라이브러리의 버전 기록이 꺼져 있어 기본 관리자만 관리자·담당자 명단을 바꿀 수 있습니다(다른 분이 저장하면 누가 고쳤는지 확인할 수 없어 모든 권한이 멈춥니다). 사이트 소유자가 라이브러리 설정 › 버전 관리 설정에서 '주 버전 만들기'를 켜거나, 기본 관리자가 바꿔 주세요.";

export function roleStatus(): IRoleStatus {
  const r = roleState.read;
  const diff = roleDiff(roleState.roles, roleState.fileRoles);
  const rec = r.kind === 'record' ? r.rec : undefined;
  return {
    kind: r.kind,
    tampered: r.kind === 'record' && !r.latestOk,
    fromCache: roleState.fromCache,
    since: roleState.since,
    fileDiff: diff.filter((d) => !orphanPath(d.path)),
    orphans: r.kind === 'record' ? diff.filter((d) => orphanPath(d.path) && d.a.length > 0) : [],
    fileRoles: roleState.fileRoles,
    roles: roleState.roles,
    origin: roleOrigin.slice(),
    requests: roleState.requests.slice(),
    guarded: !!roleState.guard,
    ...(roleState.guard ? { guard: roleState.guard } : {}),
    versioningOff: (r.kind === 'record' || r.kind === 'untrusted') && !!r.versioningOff,
    ...(rec && rec.successor ? { successor: rec.successor } : {}),
    // 기본 관리자를 그분으로 바꿔 배포한 뒤(그분이 이미 기본 관리자)에는 넘기기가 끝난 것(R4F-3)
    successorSaved: r.kind === 'record' && (!!r.successorSaved || succIsOrigin(rec)),
    ...(r.kind === 'untrusted' && r.latest ? { latest: r.latest } : {}),
    ...(rec ? { handover: handoverState(rec, mailsOf(roleOrigin), r.kind === 'record' ? r : undefined) } : {}),
    originStale: r.kind === 'record' && !!r.originStale,
    requestsMany: roleState.requests.length >= REQUESTS_MANY,
    ...(r.kind === 'error' ? { why: r.why } : {})
  };
}

/** 권한 명단을 믿고 있는가(옮기기 전·파일 없음·믿을 수 없음·읽기 실패가 아님). 다른 기능이 '지금 담당자'를 확인할 때 */
export function rolesTrusted(): boolean {
  return roleState.read.kind === 'record';
}

/**
 * 그때(at, ISO 시각) 이 메일이 이 명단 칸에 있었는가(R2C-2·R3C-6: '그때 담당자였나'를 보는 단 하나의 함수).
 * 판정은 판 사슬(adminRecord.trustRoles)과 같다: at 이전의 가장 최근 판까지 사슬을 따라 믿은 명단.
 * 앱을 열 때 따라간 사슬의 기록(history)으로 답하므로 그 사슬이 닿은 판만 안다(시험: adminRecord.test의 trustRoles 대조).
 *  - 관리자 칸(['admins'])에는 기본 관리자도 늘 든다(사슬의 출발점, trustRoles와 같음).
 *  - 모르면 undefined: 믿는 명단 없음(옮기기 전·믿지 못함·읽기 오류), 사슬이 닿기 전 시각(사슬 시작 판 앞), 시각이 이상함.
 *    false는 '그때 확인된 명단에 없었음'이다.
 */
export function wasInRoleAt(path: string[], mail: string, at: string): boolean | undefined {
  const r = roleState.read;
  return r.kind === 'record' ? roleAtTime(r.history || [], r.since, mailsOf(roleOrigin), path, mail, at) : undefined;
}

/** 내가 권한 명단에 바로 쓸 수 있는가(믿는 명단의 관리자 또는 기본 관리자). 아니면 명단 바꾸기는 인수인계 요청이 된다(R2F-7) */
export function canWriteRoles(me: Pick<IAppData['me'], 'mail' | 'userPrincipalName'>): boolean {
  return roleState.read.kind === 'record' && (isDefaultAdmin(me) || isTrustedAdmin(me));
}

/**
 * 지금 담당자·관리자 명단을 바꿀 수 있는 상태인가(R2C-1). 권한 명단을 믿기 전(옮기기 전·없어짐·믿을 수 없음·읽기 실패)에는
 * 아무도 평소 화면에서 명단을 바꿀 수 없다(설정 파일의 다른 관리자·담당자가 빠진 명단이 굳지 않게). 바꿀 수 없으면 그 까닭.
 */
export function roleEditBlock(me?: Pick<IAppData['me'], 'mail' | 'userPrincipalName'>): string | undefined {
  const k = roleState.read.kind;
  if (k === 'record' || k === 'unread') return undefined;
  if (k === 'error') return '권한 명단을 읽지 못해 지금은 관리자·담당자 명단을 바꿀 수 없습니다. 잠시 뒤 앱을 다시 열어 주세요.';
  // 관리 화면을 열 수 있는 분(기본 관리자·관리자)에게는 할 일을, 담당자에게는 누구에게 부탁할지를
  if (me && !isDefaultAdmin(me) && !(loadedCfg && isAdmin(loadedCfg, { me, settings: applyRoles({}, roleState.roles) })))
    return rolesAdoptFirstTeacherMsg(roleOrigin.map((p) => p.name).join(', '));
  return ROLES_ADOPT_FIRST_MSG;
}

/** 내가 이 상태에서 할 수 있는 명단 일(관리 화면 단추) */
export function roleActions(me: Pick<IAppData['me'], 'mail' | 'userPrincipalName'>): {
  adopt: boolean;
  resave: boolean;
  discard: boolean;
  approve: boolean;
  successor: boolean;
  takeOver: boolean;
  guard: boolean;
} {
  const r = roleState.read;
  const k = r.kind;
  const def = isDefaultAdmin(me);
  const admin = k === 'record' && isTrustedAdmin(me);
  const diff = roleDiff(roleState.roles, roleState.fileRoles).filter((d) => !orphanPath(d.path)).length > 0;
  const succ = r.kind === 'record' ? r.rec.successor : undefined;
  return {
    // 옮기기(없음·믿지 못함: 기본 관리자만) / 설정 파일 명단 반영(관리자)
    adopt: ((k === 'absent' || k === 'untrusted') && def) || (k === 'record' && (admin || def) && diff),
    // 고친 흔적이 있을 때(관리자), 또는 기본 관리자 판이 오래되었을 때(기본 관리자: 그 판이 다시 출발점이 됨, R3F-6)
    resave: r.kind === 'record' && (((admin || def) && !r.latestOk) || (def && !!r.originStale)),
    discard: k === 'record' && (admin || def) && diff,
    approve: k === 'record' && (admin || def),
    successor: k === 'record' && def,
    takeOver: r.kind === 'record' && !!succ && myMails(me).indexOf(String(succ.email || '').toLowerCase()) >= 0 && !r.successorSaved && !succIsOrigin(r.rec),
    // 보호를 시작하지 않았거나, 예전 보호값이라 학교 자료·당번표 링크가 빠져 있음(R3F-1·R4F-9)
    guard: k === 'record' && (admin || def) && (!roleState.guard || guardLinksMissing(roleState.guard))
  };
}

/** 권한 명단 안내 한 줄(관리 화면 막대): key = 닫음 기억에 쓰는 안내 종류, days = 닫아 두는 날 수 */
export interface IRoleNote {
  key: string;
  text: string;
  days: number;
}

/**
 * 권한 명단 안내(관리자·담당자·기본 관리자에게만, R1F-12·R1U-12).
 * 닫으면 안내 종류(key)별로 기억한다(오류 원문처럼 매번 바뀌는 글 때문에 다시 뜨지 않게, R2U-4).
 * 권한이 멈춘 상태(옮기기 전·없어짐·믿을 수 없음·읽기 실패)는 하루만, 나머지는 7일 동안 닫힌다.
 */
export function roleNoteInfo(me: Pick<IAppData['me'], 'mail' | 'userPrincipalName'>, opts: { all?: boolean } = {}): IRoleNote | undefined {
  const r = roleState.read;
  const k = r.kind;
  if (k === 'unread') return undefined;
  const mine = myMails(me);
  const def = isDefaultAdmin(me);
  const admin = isTrustedAdmin(me) || def;
  const related =
    def ||
    roleMails(roleState.roles)
      .concat(roleMails(roleState.fileRoles))
      .some((m) => mine.indexOf(m) >= 0);
  if (!related) return undefined;
  const who = roleOrigin.map((p) => p.name).join(', ') || '기본 관리자';
  const holding = roleState.fromCache ? '이 기기에서 마지막으로 확인한 명단과 기본 관리자로 엽니다.' : '기본 관리자만 관리자로 봅니다.';
  let note: IRoleNote | undefined;
  const stop = (key: string, text: string): IRoleNote => ({ key, text, days: 1 });
  const info = (key: string, text: string): IRoleNote => ({ key, text, days: 7 });
  const act = roleActions(me);
  if (k === 'absent' && !roleState.since && !roleState.fromCache)
    note = stop(
      'absent-first',
      def
        ? "관리자·담당자 명단 보호를 아직 시작하지 않았습니다. 지금은 기본 관리자만 관리자이고 다른 관리자·담당자 권한은 멈춰 있습니다. ⚙️ 관리 › 담당자·권한 맨 위에서 명단을 확인하고 '명단 옮기기 확인'을 눌러 주세요."
        : `관리자·담당자 명단 보호를 아직 시작하지 않아 관리자·담당자 권한이 잠시 멈춰 있습니다. 기본 관리자(${who})가 앱에서 '명단 옮기기 확인'을 누르면 돌아옵니다.`
    );
  else if (k === 'absent')
    note = stop(
      'absent',
      `권한 명단 파일('${ROLE_RECORD_FILE}')이 없어졌습니다(지워졌거나 이름·위치가 바뀜). ${holding} 지워졌으면 새로 만들지 말고 SharePoint 사이트 휴지통에서 '${ROLE_RECORD_FILE}'을 복원해 주세요(버전 기록이 함께 돌아와 그대로 이어집니다). 복원할 수 없으면 기본 관리자(${who})가 ⚙️ 관리 › 담당자·권한에서 명단을 다시 만들어 주세요.`
    );
  else if (k === 'untrusted')
    note = stop(
      'untrusted',
      `권한 명단 파일에 기본 관리자가 저장한 버전이 없어(관리자가 아닌 분이 새로 만들었거나 기본 관리자 계정이 바뀜) 이 파일은 믿지 않습니다. ${holding} 기본 관리자(${who})가 ⚙️ 관리 › 담당자·권한에서 명단을 확인하고 옮겨 주세요.`
    );
  else if (k === 'error')
    note = stop(
      'error',
      `권한 명단을 읽지 못했습니다(잠깐의 연결 문제일 수 있음). ${
        roleState.fromCache ? '이 기기에서 마지막으로 확인한 명단으로 엽니다.' : '기본 관리자만 관리자로 봅니다.'
      } 그동안 관리자·담당자 명단은 바꿀 수 없습니다. 잠시 뒤 앱을 다시 열어 주세요. (${(r as { why: string }).why})`
    );
  else if (admin && r.kind === 'record' && !r.latestOk)
    note = info(
      'tampered',
      "권한 명단 파일에 관리자가 아닌 분이 고친 흔적이 있어 그 부분은 무시했습니다. ⚙️ 관리 › 담당자·권한 맨 위에서 명단을 확인하고 '명단 다시 저장'을 눌러 주세요."
    );
  else if (def && r.kind === 'record' && r.originStale && !r.versioningOff)
    note = info(
      'stale',
      "권한 명단을 기본 관리자가 저장한 지 오래되었습니다. 오래된 저장 기록이 지워지면 다른 관리자·담당자 권한이 멈출 수 있습니다. ⚙️ 관리 › 담당자·권한 맨 위에서 명단을 확인하고 '명단 다시 저장'을 눌러 주세요(학기마다 한 번)."
    );
  else if (admin && r.kind === 'record' && r.versioningOff)
    note = info(
      'versioning',
      "앱 설정 폴더 문서 라이브러리의 버전 기록이 꺼져 있어, 지금은 기본 관리자만 관리자·담당자 명단을 바꿀 수 있습니다. 사이트 소유자가 라이브러리 설정 › 버전 관리 설정에서 '주 버전 만들기'를 켜 주세요."
    );
  else if (admin && roleState.requests.length)
    // 닫은 뒤 새 요청이 오면 다시 보이게 마지막 요청으로 열쇠를 만든다(R3F-4)
    note = info(
      `requests|${roleState.requests[roleState.requests.length - 1].id}`,
      `담당자 인수인계 요청이 ${roleState.requests.length}건 있습니다. ⚙️ 관리 › 담당자·권한 맨 위에서 확인하고 반영해 주세요.${
        roleState.requests.length >= REQUESTS_MANY ? ' 요청이 많아 더 쌓이면 오래된 요청부터 지워집니다. 먼저 처리해 주세요.' : ''
      }`
    );
  else if (act.takeOver)
    note = info(
      'successor',
      "선생님이 다음 기본 관리자로 정해졌습니다. ⚙️ 관리 › 담당자·권한 맨 위에서 '기본 관리자 인수 확인'을 눌러 주세요. 그다음 앱을 관리하는 개발 담당에게 '기본 관리자를 내 계정으로 바꿔 다시 배포해 달라'고 알려 주세요(순서는 ⚙️ 관리 › 새 학년도 체크리스트 › 인수인계 문서(Word)에 있습니다)."
    );
  else if (admin && roleStatus().fileDiff.length)
    note = info(
      'filediff',
      '설정 파일에 적힌 관리자·담당자 명단이 권한 명단과 다릅니다(옛 버전 화면에서 바꿨거나 누가 파일을 직접 고침). 앱은 권한 명단만 씁니다. ⚙️ 관리 › 담당자·권한 맨 위에서 확인해 주세요.'
    );
  else if (admin && act.guard)
    note = info(
      roleState.guard ? 'guard-files' : 'guard',
      `${guardPendingText(roleState.guard)} ⚙️ 관리 › 담당자·권한 맨 위에서 값을 확인하고 '지금 값으로 보호 시작'을 ${roleState.guard ? '한 번 더 ' : ''}눌러 주세요.`
    );
  else if (lockNote && (lockNote.who === 'admins' ? admin : def)) note = info('lock', lockNote.text);
  if (!note) return undefined;
  return opts.all || !noteDismissed(note.key, Date.now(), note.days) ? note : undefined;
}

/** 권한 명단 안내 글(roleNoteInfo의 글만) */
export function roleNote(me: Pick<IAppData['me'], 'mail' | 'userPrincipalName'>, opts: { all?: boolean } = {}): string | undefined {
  const n = roleNoteInfo(me, opts);
  return n && n.text;
}
/** @deprecated 2.4.x 1회차 이름: roleNote */
export const adminRecordNote = roleNote;

/** 권한 명단 안내가 바뀌면(파일 권한 맞추기 결과가 나중에 옴) 알려 준다. 돌려준 함수로 그만 듣는다 */
export function onRoleNote(fn: () => void): () => void {
  noteListeners.push(fn);
  return () => {
    const i = noteListeners.indexOf(fn);
    if (i >= 0) noteListeners.splice(i, 1);
  };
}
function emitRoleNote(): void {
  noteListeners.slice().forEach((f) => {
    try {
      f();
    } catch {
      /* 화면 오류는 무시 */
    }
  });
}
/** 안내 닫기(안내 종류 key별로 기억: roleNoteInfo의 days 동안 다시 띄우지 않음) */
export function dismissRoleNote(key: string): void {
  dismissNote(key);
  emitRoleNote();
}

/** 권한 명단 파일을 편집할 분(메일): 관리자·기본 관리자·다음 기본 관리자. 담당자는 읽기만(R2F-7) */
export function recordEditors(): string[] {
  const r = roleState.read;
  const succ = r.kind === 'record' && r.rec.successor ? [r.rec.successor] : [];
  return mailsOf(roleState.roles.admins)
    .concat(mailsOf(roleOrigin), mailsOf(succ))
    .filter((m, i, a) => a.indexOf(m) === i);
}

/**
 * 권한 명단 파일 권한을 관리자·기본 관리자(와 지정된 다음 기본 관리자)에게만 편집으로 맞춘다(사이트 소유자만 됨, 웹 버전만).
 * 담당자는 읽기만(R2F-7·R2C-7): 편집이 있으면 파일을 지우거나(권한 멈춤) 판의 '고친 분'을 다른 분으로 바꿔 적을 수 있다.
 * 담당자의 스스로 인수인계는 설정 파일의 인수인계 요청으로 관리자가 반영한다. 기본 관리자는 늘 편집(R1F-10).
 */
async function lockRoles(graph: Graph, loc: IStoreLocation, me: Pick<IAppData['me'], 'mail' | 'userPrincipalName'>): Promise<void> {
  if (!graph.canAskScopes) return;
  const editors = recordEditors();
  const res = await secureAdminRecord({ call: (m, p, b) => graph.call(m, p, b), sp: (u, m, p, b) => graph.sp(u, m, p, b) }, roleRecordPath(loc), editors);
  if (res.versioningOff) lockNote = { text: res.versioningOff, who: 'admins' };
  // 사이트 소유자가 아닌 관리자는 바꿀 수 없다: 기본 관리자에게만 알린다(다른 관리자에게 매번 띄우지 않음)
  else if (!res.ok && isDefaultAdmin(me))
    lockNote = {
      text: '권한 명단 파일을 관리자만 고칠 수 있게 잠그지 못했습니다. SharePoint 사이트 소유자인 관리자가 앱을 한 번 열면 저절로 잠깁니다. 그전까지는 설정 폴더를 고칠 수 있는 분이 파일을 지우거나 고친 사람 기록을 속일 수 있어 앱이 따로 확인합니다.',
      who: 'default'
    };
  else lockNote = undefined;
  emitRoleNote();
}

/**
 * 앱을 열 때(loadAppData): 권한 명단 파일을 읽어 믿을 수 있는 명단을 정하고, 명단 칸을 그 명단으로 바꾼 설정을 돌려준다.
 * 읽지 못해도 앱은 연다(R1F-9): 마지막으로 확인한 명단(없으면 기본 관리자만)으로 열고 관리자에게 안내한다.
 * 옮기기(처음 만들기)는 저절로 하지 않는다: 기본 관리자가 관리 화면에서 명단을 보고 '명단 옮기기 확인'을 누른다(R1C-2).
 */
export async function loadRoles(
  graph: Graph,
  cfg: IAppConfig,
  loc: IStoreLocation,
  settings: IAppSettings,
  me: Pick<IAppData['me'], 'mail' | 'userPrincipalName'>
): Promise<IAppSettings> {
  loadedCfg = cfg;
  lockNote = undefined;
  roleOrigin = adminList(cfg, {}).filter(hasMail);
  let read: RoleRead;
  try {
    read = await readRoleRecord(graph, loc, { mails: mailsOf(roleOrigin) });
  } catch (e) {
    read = { kind: 'error', why: friendlyError(e) };
  }
  setRoleState(read, loc, settings);
  // 사이트 소유자인 관리자(또는 기본 관리자)가 열면 파일 권한을 맞춘다(기다리지 않음)
  if (read.kind === 'record' && (isTrustedAdmin(me) || isDefaultAdmin(me))) lockRoles(graph, loc, me).catch(() => undefined);
  // 저장할 때 '내가 명단을 바꿨는지'를 믿을 수 있는 명단과 비교한다
  settingsBase = withTrustedRoles(settingsBase);
  return withTrustedRoles(settings);
}

/**
 * 옮기기 확인 화면에서 견줄 '확인된 명단'(R2F-8): 기본 관리자가 마지막으로 저장한 설정 파일 판의 명단과 이 기기에서 마지막으로 확인한 명단.
 * 이 둘에 없는 이름은 화면에서 '확인 필요'로 표시한다. 읽지 못하면 있는 것만.
 */
export async function migrationSources(graph: Graph, data: Pick<IAppData, 'settingsLoc'>): Promise<{ label: string; roles: IRoles; guard?: IRoleGuard }[]> {
  const out: { label: string; roles: IRoles; guard?: IRoleGuard }[] = [];
  const v = await originVersionOf(graph, data.settingsLoc, SETTINGS_FILE, { mails: mailsOf(roleOrigin) });
  // 넓히는 칸도 그 판 값을 견줄 값으로 준다(R3F-5: 그 뒤 누가 넓힌 칸을 옮기기 확인에 보이게)
  if (v && isPlainObj(v.body))
    out.push({ label: `기본 관리자가 마지막으로 저장한 설정 파일${v.at ? `(${v.at.slice(0, 10)})` : ''}`, roles: pickRoles(v.body), guard: guardSnapshot(v.body as IAppSettings) });
  const good = lastGoodRoles(data.settingsLoc);
  if (good) out.push({ label: '이 기기에서 마지막으로 확인한 명단', roles: good.roles, ...(good.guard ? { guard: good.guard } : {}) });
  return out;
}

async function loadSettings(graph: Graph, loc: IStoreLocation): Promise<IAppSettings> {
  try {
    const v = await readJson<IAppSettings>(graph, loc, SETTINGS_FILE);
    settingsReadFailed = false;
    settingsBase = v && typeof v === 'object' ? v : {};
    return settingsBase;
  } catch (e) {
    // 파일 내용이 깨진 경우(JSON 아님)만 기본값으로 열고 저장을 막는다. 네트워크·권한 문제는 다시 시도 화면으로
    if (!(e instanceof SyntaxError)) throw new Error(`학교 설정을 읽지 못했습니다. ${friendlyError(e)}`);
    settingsReadFailed = true;
    settingsBase = {};
    // 저장은 막고, 관리자 목록만 깨진 글에서 최대한 건져 관리 화면·복구 안내를 볼 수 있게 한다(기본 관리자는 늘 포함)
    const raw = await readText(graph, loc, SETTINGS_FILE).catch(() => undefined);
    const saved = salvageAdmins(raw || '');
    return saved.length ? { admins: saved } : {};
  }
}

/** 저장 직전 다시 읽은 설정 파일이 깨져 있을 때 */
export const SETTINGS_BROKEN_NOW_MSG =
  '학교 설정 파일이 그사이 손상되어(누군가 직접 고치다 깨졌을 수 있음) 저장하지 않았습니다. 다른 설정이 지워질 수 있어서입니다. 설정 파일을 확인한 뒤 다시 저장해 주세요.';
export const NO_ADMIN_MSG = '관리자를 한 명 이상 남겨 주세요. 관리자가 없으면 저장하지 않습니다.';

export const SETTINGS_READ_FAILED_MSG =
  '학교 설정 파일이 손상됐거나 설정 폴더 링크가 바뀌어, 지금 저장하면 다른 설정이 지워질 수 있어 저장하지 않았습니다. 관리자가 ⚙️ 관리 › 파일·연결에서 설정 폴더를 확인해 주세요.';

const ROLES_NOT_READY_MSG =
  '관리자·담당자 명단 보호가 아직 준비되지 않아(권한 명단을 믿을 수 없음) 명단을 바꾸지 않았습니다. 기본 관리자가 ⚙️ 관리 › 담당자·권한에서 명단을 확인한 뒤 해 주세요.';

interface ISaveRolesOpts {
  /** 기본 관리자의 옮기기(파일이 없거나 믿을 수 없을 때 새 출발점 쓰기). 이 길 말고는 'record'일 때만 쓴다(R2C-1) */
  adopt?: boolean;
  /** 바뀐 칸이 없어도 쓴다(다시 저장) */
  force?: boolean;
  /** 넓히는 칸: set = 통째로(보호 시작·옮기기), base·mine = 관리자가 바꾼 칸만(보호를 시작한 뒤에만) */
  guard?: { set: IRoleGuard } | { base: IRoleGuard; mine: IRoleGuard };
  /** 다음 기본 관리자(기본 관리자만, 'none' = 지우기) */
  successor?: IPerson | 'none';
  /** 다음 기본 관리자 지정을 지울 때 그분을 관리자 명단에서도 뺀다(R3F-14) */ dropSuccessorAdmin?: boolean;
  /** 기본 관리자가 화면에서 확인한 앞 기본 관리자(R8C-2: 저장할 때 다시 읽은 짐작 succGuess와 같을 때만 적음) */ confirmSetBy?: string;
}

/**
 * 권한 명단에 쓴다: 최신 믿을 수 있는 명단에 내가 넣고 뺀 차이만 얹고(mergePeople), 읽을 때의 판일 때만 쓴다(If-Match).
 * 쓴 뒤 다시 읽어 바꾼 칸이 받아들여졌는지 확인한다.
 *  - 파일을 읽지 못하면 쓰지 않는다(R1F-2: 다른 관리자가 모두 빠진 명단이 굳는 일 방지).
 *  - 파일이 없거나 믿을 수 없으면 기본 관리자의 옮기기(adopt)만 쓴다(그 판이 새 출발점, R2C-1).
 *  - 믿는 명단의 관리자·기본 관리자만 쓴다(담당자는 인수인계 요청, R2F-7). 판 기록이 꺼져 있으면 기본 관리자만(R2F-14).
 */
async function saveRoles(
  graph: Graph,
  loc: IStoreLocation,
  me: Partial<Pick<IAppData['me'], 'id' | 'mail' | 'userPrincipalName'>>,
  mine: IRoles,
  base: IRoles,
  changed: string[][],
  o: ISaveRolesOpts = {}
): Promise<void> {
  const who = { mail: me.mail, userPrincipalName: me.userPrincipalName || '' };
  const origin = { mails: mailsOf(roleOrigin) };
  const def = isDefaultAdmin(who);
  for (let n = 0; n < 4; n++) {
    const read = await readRoleRecord(graph, loc, origin);
    if (read.kind === 'error') throw new Error(`권한 명단을 확인하지 못해 저장하지 않았습니다. ${read.why}`);
    let cur: IRoleRecord;
    let tag: IJsonTag | undefined;
    if (read.kind === 'record') {
      cur = read.rec;
      tag = read.tag;
    } else {
      // 옮기기 말고는 믿는 명단이 없을 때 쓰지 않는다: 바탕이 기본 관리자(+ 기억한 명단)뿐이라 다른 관리자·담당자가 빠진 첫 판이 된다(R2C-1)
      if (!o.adopt) throw new Error(ROLES_ADOPT_FIRST_MSG);
      if (!def) throw new Error('명단 옮기기는 기본 관리자만 할 수 있습니다.');
      // 지난 기본 관리자 기록(R5F-2)은 이 기기가 판 사슬로 확인해 기억한 명단에서만 이어 받는다(R6F-1, 파일 칸은 꾸밀 수 있음)
      const good = lastGoodRoles(loc);
      cur = { v: 2, roles: roleState.roles, ids: {}, ...(good && good.pastOrigins ? { pastOrigins: good.pastOrigins } : {}) };
      tag = read.kind === 'untrusted' ? read.tag : undefined;
    }
    if (read.kind !== 'absent' && read.versioningOff && !def) throw new Error(VERSIONING_OFF_MSG);
    const writerIsAdmin = def || isAdmin(loadedCfg || DEFAULT_CONFIG, { me: who, settings: applyRoles({}, cur.roles) });
    if (!writerIsAdmin) throw new Error('관리자·담당자 명단은 관리자만 바로 바꿀 수 있습니다. 담당자 인수인계는 요청으로 남겨 관리자가 반영합니다.');
    let roles = cur.roles;
    let changedNow = changed;
    changed.forEach((path) => {
      const m = getAt(mine, path);
      if (!Array.isArray(m)) {
        roles = setAt(roles, path, undefined);
        return;
      }
      const b = getAt(base, path);
      const l = getAt(cur.roles, path);
      roles = setAt(roles, path, mergePeople(m as IPerson[], Array.isArray(b) ? (b as IPerson[]) : undefined, Array.isArray(l) ? (l as IPerson[]) : undefined));
    });
    // 다음 기본 관리자(기본 관리자만). 지정하면 관리자 명단에도 넣는다(인수 확인 판을 관리자 판으로 믿게)
    let successor = cur.successor;
    if (o.successor !== undefined) {
      if (!def) throw new Error('다음 기본 관리자는 기본 관리자만 정할 수 있습니다.');
      const was = cur.successor;
      successor = o.successor !== 'none' && hasMail(o.successor) ? { name: o.successor.name, email: o.successor.email!.trim().toLowerCase() } : undefined;
      // 지정을 지우면서 관리자에서도 빼기(R3F-14). 기본 관리자 자신은 빼지 않는다
      if (!successor && was && o.dropSuccessorAdmin && !mailsOf(roleOrigin).some((m) => m === personKey(was))) {
        roles = { ...roles, admins: (roles.admins || []).filter((p) => personKey(p) !== personKey(was)) };
        changedNow = changedNow.concat([['admins']]);
      }
    }
    // 다음 기본 관리자가 있는 동안에는 그분과 지금 기본 관리자를 관리자 명단에 둔다(R3F-2).
    // 앱 구성의 기본 관리자를 바꿔 배포하면 판 사슬은 새 기본 관리자의 판에서 다시 시작한다. 그때 앞 기본 관리자가 관리자 명단에
    // 있어야 인수 확인 뒤에 앞 기본 관리자가 고친 판도 이어서 믿는다(없으면 명단이 인수 확인 때로 되돌아감). 필요 없으면 넘긴 뒤 관리자에서 빼면 된다
    if (successor) {
      const keep = [successor].concat(roleOrigin.filter(hasMail));
      // 화면에서 그 두 분을 관리자에서 빼고 저장하면 다시 넣어져 '저장됨'인데 빠지지 않는다: 까닭을 알리고 거절(R4C-5)
      const gone = changedNow.some((p) => p[0] === 'admins') ? keep.filter((p) => mailsOf(cleanPeople(getAt(base, ['admins']))).indexOf(personKey(p)) >= 0 && mailsOf(mine.admins).indexOf(personKey(p)) < 0) : [];
      if (gone.length) throw new Error(`다음 기본 관리자를 정해 둔 동안에는 ${gone.map((p) => p.name).join(', ')} 선생님을 관리자에서 뺄 수 없습니다. 빼려면 담당자·권한 맨 위에서 다음 기본 관리자 지정을 먼저 지워 주세요.`);
      keep.forEach((p) => {
        if (!(roles.admins || []).some((x) => personKey(x) === personKey(p))) roles = { ...roles, admins: (roles.admins || []).concat({ name: p.name, email: p.email }) };
      });
    }
    // 관리자 목록을 바꾸는 저장이 관리자 0명이 되면 거절(기본 관리자로 몰래 되돌아가는 일 방지)
    if (changedNow.some((p) => p[0] === 'admins') && !(roles.admins || []).some(hasMail)) throw new Error(NO_ADMIN_MSG);
    let guard = cur.guard;
    if (o.guard) guard = 'set' in o.guard ? o.guard.set : cur.guard ? mergeGuard(cur.guard, o.guard.base, o.guard.mine) : undefined;
    const sameAll = !roleDiff(cur.roles, roles).length && JSON.stringify(guard || {}) === JSON.stringify(cur.guard || {}) && JSON.stringify(successor || {}) === JSON.stringify(cur.successor || {});
    if (!o.force && read.kind === 'record' && sameAll) {
      roleState = { ...roleState, read, roles: read.rec.roles, fromCache: false, ...(read.rec.guard ? { guard: read.rec.guard } : {}) };
      return;
    }
    // 고친 분 확인용 사용자 id(관리자·기본 관리자가 쓰므로 채운다)
    const ids = { ...(cur.ids || {}) };
    if (me.id) myMails(who).forEach((m) => (ids[m] = String(me.id).toLowerCase()));
    const need = roleMails(roles)
      .filter((m) => !ids[m])
      .slice(0, 40);
    const got = await Promise.all(need.map((m) => userIdOf(graph, m)));
    need.forEach((m, i) => {
      if (got[i]) ids[m] = got[i];
    });
    const rec: IRoleRecord = {
      v: 2,
      roles,
      ids,
      at: new Date().toISOString(),
      by: myMails(who)[0] || '',
      // 로그인 이름이 메일과 다르면 함께 적는다(판의 고친 분이 어느 쪽으로 적혀도 같은 분으로 보게, R3C-13)
      ...(myMails(who)[1] ? { byAlt: myMails(who)[1] } : {}),
      ...(me.id ? { byId: String(me.id).toLowerCase() } : {}),
      ...(guard ? { guard } : {}),
      ...(successor ? { successor } : {}),
      // 넘기기 기록: 다음 기본 관리자를 정한 분, 넘기기를 마치면 지난 기본 관리자로(R5F-2)
      ...handoverFields(cur, successor, { def, me: myMails(who)[0] || '', named: o.successor !== undefined, originMails: mailsOf(roleOrigin), ...(read.kind === 'record' ? { setBy: read.succSetBy, guess: read.succGuess } : {}), confirmed: o.confirmSetBy })
    };
    try {
      await writeRoleRecord(graph, loc, rec, tag);
    } catch (e) {
      if (isStoreConflict(e)) continue;
      if (isStatus(e, 403) || isStatus(e, 401))
        throw new Error(
          `권한 명단 파일('${ROLE_RECORD_FILE}')에 쓸 권한이 없어 저장하지 않았습니다. 새로 관리자가 되었다면, 사이트 소유자인 관리자가 앱을 한 번 연 뒤 다시 해 주세요.`
        );
      throw new Error(`권한 명단을 저장하지 못했습니다. ${friendlyError(e)}`);
    }
    const after = await readRoleRecord(graph, loc, origin);
    if (after.kind !== 'record') {
      roleState = { ...roleState, read: after, ...fallbackRoles(loc, itemOf(after)) };
      throw new Error('바꾼 명단이 적용되지 않았습니다. 관리자·담당자 명단은 지금 관리자만 바꿀 수 있습니다.');
    }
    // 저장한 판의 '고친 분'이 앱이 적은 쓴 분과 맞지 않아 받아들이지 않음(R3C-13): 까닭을 알린다
    if (after.latestMismatch)
      throw new Error(
        "저장은 했지만 SharePoint 버전 기록의 '고친 분'이 선생님 계정과 맞지 않아 이 버전을 받아들이지 않았습니다(계정의 메일과 로그인 이름이 다르면 생길 수 있음). 기본 관리자에게 알려 주세요."
      );
    roleState = { ...roleState, read: after, roles: after.rec.roles, fromCache: false, guard: after.rec.guard };
    const key = (p: string[]): string => p.join('\u0001');
    const want = changedNow.map(key);
    const bad = roleDiff(after.rec.roles, roles).filter((d) => want.indexOf(key(d.path)) >= 0);
    if (bad.length)
      throw new Error(
        `바꾼 명단 가운데 ${bad
          .map((d) => roleLabel(d.path))
          .filter((x, i, a) => a.indexOf(x) === i)
          .join(', ')}은(는) 적용되지 않았습니다. 이 명단은 관리자만 바꿀 수 있습니다.`
      );
    lockNote = undefined;
    lockRoles(graph, loc, who).catch(() => undefined);
    return;
  }
  throw new StoreConflictError(ROLE_RECORD_FILE);
}

const newRequestId = (): string => `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;

/**
 * 학교 설정 저장: 지금 파일을 다시 읽어, 이 화면에서 바꾼 칸만 얹어 저장한다(읽을 때의 판일 때만 쓰고, 그사이 누가 저장했으면 다시: N-3).
 * (두 선생님이 서로 다른 칸을 동시에 바꿔도 둘 다 남는다)
 * 관리자·담당자 명단 칸:
 *  - 권한 명단을 믿기 전에는 바꾸지 않는다(R2C-1: 오류). 설정 파일의 명단 칸도 건드리지 않는다(R1F-13②).
 *  - 관리자·기본 관리자는 권한 명단에 쓰고(saveRoles), 설정 파일에는 믿을 수 있는 명단의 사본만 적는다.
 *  - 관리자가 아닌 담당자는 설정 파일에 인수인계 요청으로 남긴다(R2F-7). 명단은 관리자가 반영할 때 바뀐다.
 * 넓히는 칸(기능 공개 범위·부서 인원·같은 이름 연결)을 관리자가 바꾸면 그 칸의 믿을 수 있는 값도 고친다(보호를 시작했을 때, R2F-6).
 */
export async function saveSettings(
  graph: Graph,
  data: Pick<IAppData, 'settingsLoc'> & { me?: Partial<Pick<IAppData['me'], 'id' | 'mail' | 'userPrincipalName'>> },
  settings: IAppSettings
): Promise<IAppSettings> {
  if (settingsUnavailable()) throw new Error(SETTINGS_READ_FAILED_MSG);
  const loaded = roleState.read.kind !== 'unread';
  const me = data.me || {};
  const who = { mail: me.mail, userPrincipalName: me.userPrincipalName || '' };
  const baseRoles = pickRoles(settingsBase);
  const mineRoles = pickRoles(settings);
  const changed = roleDiff(baseRoles, mineRoles).map((d) => d.path);
  const gBase = guardSnapshot(settingsBase);
  const gMine = guardSnapshot(settings);
  const guardChanged = JSON.stringify(gBase) !== JSON.stringify(gMine);
  let add: IRoleRequest[] = [];
  if (changed.length) {
    if (!loaded) throw new Error(ROLES_NOT_READY_MSG);
    const block = roleEditBlock(who);
    if (block) throw new Error(block);
    if (canWriteRoles(who)) {
      await saveRoles(graph, data.settingsLoc, me, mineRoles, baseRoles, changed, guardChanged && roleState.guard ? { guard: { base: gBase, mine: gMine } } : {});
    } else {
      if (changed.some((p) => !requestPathAllowed(p))) throw new Error('관리자 명단은 관리자만 바꿀 수 있습니다.');
      const at = new Date().toISOString();
      add = changed.map((path) => ({
        id: newRequestId(),
        path,
        base: cleanPeople(getAt(baseRoles, path)) || [],
        want: cleanPeople(getAt(mineRoles, path)) || [],
        by: String(settings.updatedBy || myMails(who)[0] || ''),
        byMail: myMails(who)[0] || '',
        at
      }));
    }
  } else if (guardChanged && roleState.guard && canWriteRoles(who)) {
    await saveRoles(graph, data.settingsLoc, me, {}, {}, [], { guard: { base: gBase, mine: gMine } });
  }
  return writeSettingsFile(graph, data.settingsLoc, settings, add.length ? { add } : {});
}

/** 설정 파일 쓰기(바꾼 칸만 최신 파일에 얹고, 명단 칸은 사본으로). 인수인계 요청은 따로 더하고(add) 빼서(drop) 겹쳐 쓰지 않는다 */
async function writeSettingsFile(graph: Graph, loc: IStoreLocation, settings: IAppSettings, req: { add?: IRoleRequest[]; drop?: string[] } = {}): Promise<IAppSettings> {
  for (let n = 0; n < 4; n++) {
    let latest: IAppSettings;
    let tag: IJsonTag | undefined;
    try {
      const v = await readJsonTagged<IAppSettings>(graph, loc, SETTINGS_FILE);
      latest = v.value && typeof v.value === 'object' && !Array.isArray(v.value) ? v.value : {};
      tag = v.tag;
    } catch (e) {
      if (e instanceof SyntaxError) throw new Error(SETTINGS_BROKEN_NOW_MSG);
      throw Object.assign(new Error(`학교 설정을 읽지 못해 저장하지 않았습니다. ${friendlyError(e)}`), { status: (e as { status?: number }).status });
    }
    // 인수인계 요청 칸은 화면 값으로 덮지 않는다. 학생을 넣을 수 없는 팀은 내가 더하거나 뺀 팀만 최신 목록에 얹는다(R12C-12)
    let next = withNoStudentMerge(mergeChanged({ ...settings, roleRequests: settingsBase.roleRequests }, settingsBase, latest), settings, settingsBase, latest);
    // 부서 묶음·교과 묶음·특별실·선생님 명단은 내가 고치고 더하고 뺀 줄만 최신 목록에 얹는다(R4H-1)
    next = withListMerge(next, settings, settingsBase, latest);
    const read = roleState.read;
    if (read.kind === 'record') {
      // 설정 파일의 명단 칸은 권한 명단의 사본(옛 버전 화면·사람이 읽기 쉽게). 누가 직접 고쳐 둔 값도 지운다
      next = applyRoles(next, roleState.roles);
      if (!next.rolesSince) next.rolesSince = latest.rolesSince || new Date().toISOString();
    } else if (read.kind !== 'unread') {
      // 믿을 수 있는 명단이 없을 때는 설정 파일 명단 칸을 그대로 둔다(옮기기 전에 사본을 지우지 않음, R2C-1·R1F-13)
      next = applyRoles(next, pickRoles(latest));
    }
    if (req.add || req.drop) {
      const drop = req.drop || [];
      const adds = req.add || [];
      // 같은 분이 같은 칸에 낸 앞 요청은 새 요청으로 바꾼다
      const reqs = cleanRequests(latest.roleRequests)
        .filter((r) => drop.indexOf(r.id) < 0)
        .filter((r) => !adds.some((x) => x.byMail && x.byMail === r.byMail && x.path.join('\u0001') === r.path.join('\u0001')))
        .concat(adds);
      next = { ...next, roleRequests: reqs.length ? reqs : undefined };
      if (!reqs.length) delete next.roleRequests;
    }
    // 누가 언제 바꿨는지 기록은 칸별로 합친다
    if (latest.changes || settings.changes) {
      const mineCh = settings.changes || {};
      const baseCh = settingsBase.changes || {};
      const merged = { ...(latest.changes || {}) };
      Object.keys(mineCh).forEach((k) => {
        if (JSON.stringify(mineCh[k]) !== JSON.stringify(baseCh[k])) merged[k] = mineCh[k];
      });
      next = { ...next, changes: merged };
    }
    try {
      await writeJsonIf(graph, loc, SETTINGS_FILE, next, tag);
    } catch (e) {
      if (isStoreConflict(e)) continue;
      throw Object.assign(new Error(friendlyError(e)), { status: (e as { status?: number }).status });
    }
    roleState = { ...roleState, fileRoles: pickRoles(next), since: !!next.rolesSince, fileShape: stripRoles(next), requests: cleanRequests(next.roleRequests) };
    // 화면들은 돌려받은 병합본을 그대로 상태로 쓴다 → 기준도 병합본(명단 칸은 믿을 수 있는 명단)
    // eslint-disable-next-line require-atomic-updates
    settingsBase = withTrustedRoles(next);
    return settingsBase;
  }
  throw new StoreConflictError(SETTINGS_FILE);
}

/**
 * 설정 파일에 적힌 명단을 권한 명단으로 옮긴다(관리 화면 '명단 옮기기 확인'·'설정 파일 명단 반영').
 *  - 파일이 없거나 믿을 수 없으면 기본 관리자만: 보여 준 명단(설정 파일 것, 이 기기에 남은 명단, 파일의 지금 내용 가운데 고른 것)을 그대로 새 출발점으로.
 *    이때 넓히는 칸(기능 공개 범위·부서 인원·같은 이름 연결)의 지금 값도 믿을 수 있는 값으로 적는다(R2F-6).
 *  - 믿을 수 있으면 관리자만: 설정 파일과 다른 칸을 설정 파일 값으로.
 * shown: 화면에 보여 준 명단(그사이 설정 파일이 바뀌었으면 보여 준 것만 옮긴다).
 */
export async function adoptRoles(
  graph: Graph,
  data: Pick<IAppData, 'settingsLoc' | 'me'>,
  shown: IRoles,
  byName: string,
  opts: { fileGuard?: IRoleGuard; trusted?: IRoleGuard[] } = {}
): Promise<IAppSettings> {
  if (settingsUnavailable()) throw new Error(SETTINGS_READ_FAILED_MSG);
  const k = roleState.read.kind;
  if (k === 'unread' || k === 'error') throw new Error(ROLES_NOT_READY_MSG);
  if (k !== 'record' && !isDefaultAdmin(data.me)) throw new Error('명단 옮기기는 기본 관리자만 할 수 있습니다.');
  const base = roleState.roles;
  const target = pickRoles(shown);
  // 옮기기: 관리자 칸이 비면 기본 관리자를 남긴다(관리자 0명 방지). 반영(믿을 수 있는 명단이 있음): 관리자가 비면 저장을 거절한다
  const mine: IRoles = k !== 'record' && !(target.admins || []).some(hasMail) ? { ...target, admins: roleOrigin.slice() } : target;
  // 반영에서는 설정에 없는 부서의 명단(설정 파일에 끼울 수 없어 비어 보임)을 지우지 않는다(R2C-17)
  const changed = roleDiff(base, mine)
    .filter((d) => k !== 'record' || !orphanPath(d.path))
    .map((d) => d.path);
  // 넓히는 칸: 지금 설정 값. 믿지 못한 권한 명단 파일의 보호값은 설정 값보다 좁은 값·확인된 링크와 같은 링크만 받는다(R4F-1·R4C-3, 화면과 같은 계산)
  const guardSet = adoptableGuard(settingsBase, opts.fileGuard, opts.trusted || []).guard;
  await saveRoles(graph, data.settingsLoc, data.me, mine, base, changed, k !== 'record' ? { adopt: true, force: true, guard: { set: guardSet } } : {});
  const at = new Date().toISOString();
  return writeSettingsFile(graph, data.settingsLoc, {
    ...withTrustedRoles(settingsBase),
    changes: { ...(settingsBase.changes || {}), roles: { by: byName, at } },
    updatedBy: byName,
    updatedAt: at
  });
}

/** 관리자가 지금 믿는 명단을 다시 저장한다(고친 흔적 지우기·다음 기본 관리자의 인수 확인: 그 판이 다시 출발점이 됨) */
export async function resaveRoles(graph: Graph, data: Pick<IAppData, 'settingsLoc' | 'me'>, o: { confirmSetBy?: string } = {}): Promise<void> {
  if (roleState.read.kind !== 'record') throw new Error(ROLES_NOT_READY_MSG);
  await saveRoles(graph, data.settingsLoc, data.me, roleState.roles, roleState.roles, [], { force: true, confirmSetBy: o.confirmSetBy });
}

/** 설정 파일에 적힌 다른 명단을 버리고 권한 명단 사본으로 다시 적는다 */
export async function discardFileRoles(graph: Graph, data: Pick<IAppData, 'settingsLoc'>): Promise<IAppSettings> {
  if (roleState.read.kind !== 'record') throw new Error(ROLES_NOT_READY_MSG);
  return writeSettingsFile(graph, data.settingsLoc, withTrustedRoles(settingsBase));
}

/** 담당자 인수인계 요청 반영(관리자, R2F-7): 요청한 분이 본 명단과 바꾼 명단의 차이만 지금 명단에 얹는다. shown이 있으면 반영 직전 다시 확인(R5C-1) */
export async function approveRoleRequest(graph: Graph, data: Pick<IAppData, 'settingsLoc' | 'me'>, id: string, byName: string, shown?: Parameters<typeof recheckRequest>[3]): Promise<IAppSettings> {
  if (settingsUnavailable()) throw new Error(SETTINGS_READ_FAILED_MSG);
  if (roleState.read.kind !== 'record') throw new Error(ROLES_NOT_READY_MSG);
  const r = roleState.requests.filter((x) => x.id === id)[0];
  if (!r) throw new Error('이 요청을 찾지 못했습니다(이미 반영했거나 지웠을 수 있음).');
  if (!requestPathAllowed(r.path)) throw new Error('관리자 명단은 요청으로 바꾸지 않습니다. 관리자 › 바꾸기에서 직접 바꿔 주세요.');
  if (shown) await recheckRequest(graph, data, r, shown);
  await saveRoles(graph, data.settingsLoc, data.me, setAt({}, r.path, r.want), setAt({}, r.path, r.base), [r.path]);
  const at = new Date().toISOString();
  return writeSettingsFile(
    graph,
    data.settingsLoc,
    { ...withTrustedRoles(settingsBase), changes: { ...(settingsBase.changes || {}), [r.path.join('.')]: { by: byName, at } }, updatedBy: byName, updatedAt: at },
    { drop: [id] }
  );
}

/** 담당자 인수인계 요청 지우기(반영하지 않음) */
export async function dropRoleRequest(graph: Graph, data: Pick<IAppData, 'settingsLoc' | 'me'>, id: string): Promise<IAppSettings> {
  if (settingsUnavailable()) throw new Error(SETTINGS_READ_FAILED_MSG);
  if (!canWriteRoles(data.me)) throw new Error('인수인계 요청은 관리자만 지울 수 있습니다.');
  return writeSettingsFile(graph, data.settingsLoc, withTrustedRoles(settingsBase), { drop: [id] });
}

/** 넓히는 칸 보호 시작(관리자, R2F-6): 지금 값(화면에 보이는 값)을 믿을 수 있는 값으로 권한 명단에 적는다 */
export async function startGuard(graph: Graph, data: Pick<IAppData, 'settingsLoc' | 'me'>): Promise<void> {
  if (roleState.read.kind !== 'record') throw new Error(ROLES_NOT_READY_MSG);
  await saveRoles(graph, data.settingsLoc, data.me, {}, {}, [], { force: true, guard: { set: guardSnapshot(settingsBase) } });
}

/**
 * 다음 기본 관리자 정하기(기본 관리자, R2F-12). 정하면 관리자 명단에도 들어간다.
 * 순서: ① 기본 관리자가 다음 분을 정함 ② 다음 분이 앱에서 '기본 관리자 인수 확인'(그분이 쓴 판이 생김) ③ 앱 구성의 기본 관리자를 바꿔 배포.
 * ③ 뒤에는 그분이 쓴 판이 믿음의 출발점이 되어 명단이 그대로 이어진다. undefined면 지정을 지운다.
 */
export async function setSuccessor(
  graph: Graph,
  data: Pick<IAppData, 'settingsLoc' | 'me'>,
  p: IPerson | undefined,
  opts: { dropAdmin?: boolean } = {}
): Promise<void> {
  if (roleState.read.kind !== 'record') throw new Error(ROLES_NOT_READY_MSG);
  if (p && !hasMail(p)) throw new Error('다음 기본 관리자는 이메일이 있는 계정으로 골라 주세요.');
  await saveRoles(graph, data.settingsLoc, data.me, {}, {}, [], { successor: p || 'none', ...(!p && opts.dropAdmin ? { dropSuccessorAdmin: true } : {}) });
}

export type FileKind = 'roster' | 'schedule' | 'enroll';
export const FILE_LABEL: Record<FileKind, string> = {
  roster: '학생 통합 자료',
  schedule: '선생님 통합 자료',
  enroll: '학적변동 엑셀'
};

/** 옛 파일이 연결되어 있을 때 알림(앱은 그 파일을 읽지 않음) */
export function legacyLinkedText(kind: FileKind): string {
  const want = kind === 'schedule' ? TEACHER_FILE_NAME : STUDENT_FILE_NAME;
  return `${FILE_LABEL[kind]} 자리에 통합 자료로 바꾸기 전의 옛 파일이 연결되어 있습니다. 앱은 옛 파일을 읽지 않습니다. ⚙️ 관리 › 파일·연결에서 '${want}'를 연결하거나 링크를 지워 기본 위치로 되돌려 주세요.`;
}

/** 오류 글(friendlyError)에 한국어가 없으면(엑셀 도구·브라우저의 영어 원문) 대신 쓸 글 */
const koreanError = (e: unknown, fallback: string): string => {
  const t = friendlyError(e);
  return /[가-힣]/.test(t) ? t : fallback;
};

export async function loadAppData(graph: Graph, cfg: IAppConfig): Promise<IAppData> {
  const loadedAt = Date.now();
  // 서로 기다릴 필요 없는 요청은 함께 보낸다
  const mePromise = graph.me();
  mePromise.catch(() => undefined); // 실패는 아래 Promise.all에서 받는다
  const siteId = await graph.getSiteId(cfg.siteUrl);
  const driveId = await graph.getDefaultDriveId(siteId);
  const otherSite = !!cfg.rosterSiteUrl && cfg.rosterSiteUrl !== cfg.siteUrl;
  const [rosterDriveId, settingsLoc, me] = await Promise.all([
    otherSite ? graph.getSiteId(cfg.rosterSiteUrl!).then((id) => graph.getDefaultDriveId(id)) : Promise.resolve(driveId),
    // 설정을 먼저 읽는다(관리자가 명단 파일 위치를 바꿨을 수 있음)
    findSettingsFolder(graph, cfg, driveId),
    mePromise
  ]);
  let [settings] = await Promise.all([
    loadSettings(graph, settingsLoc),
    initUserData(graph, settingsLoc, me.mail || me.userPrincipalName || me.id)
  ]);
  // 관리자·담당자 명단은 권한 명단(권한 명단.json)에서 읽는다(N-1·R1F-5: 설정 파일의 명단 칸은 모든 선생님이 고칠 수 있어 믿지 않음).
  // 설정 파일이 깨졌어도 권한 명단(또는 마지막으로 확인한 명단·기본 관리자)으로 관리 타일과 복구 안내를 본다(저장은 막혀 있음)
  // eslint-disable-next-line require-atomic-updates
  settings = await loadRoles(graph, cfg, settingsLoc, settings, me);
  setNoStudentReader(() => peekSettings(graph, settingsLoc)); // 학생을 그룹·팀에 넣기 직전에 최신 금지 팀 목록을 다시 읽음(보호값을 얹은 값, R12F-7)

  if (settingsUnavailable()) {
    // 설정 위치가 확실하지 않으면 개인 설정·사용 기록도 쓰지 않는다(두 곳으로 갈리는 일 방지)
    stopUserSave();
    stopAudit();
  } else initAudit(graph, settingsLoc, shortName(me.displayName), me.mail || me.userPrincipalName || me.id);

  // 학생 통합 자료를 못 읽어도(잠김·이름 바뀜·권한) 앱은 연다: 채팅·시간표처럼 명단이 필요 없는 기능은 그대로 쓴다
  // 학생 통합 자료(반·담임·학생·수강)와 선생님 통합 자료(담당 수업)는 함께 받는다
  let homerooms: IHomeroom[] = [];
  let students: IStudent[] = [];
  let rosterError: string | undefined;
  let timetableError: string | undefined;
  const files = { rosterDriveId, settings, me };
  const courseSheet = cfg.courseSheet || DEFAULT_CONFIG.courseSheet!;
  // 시트 이름은 모두 모아 둔다(필요한 시트만 해석하므로 없는 시트가 옛 파일 때문인지 알리는 데 씀)
  const rosterAll: string[] = [];
  const teacherAll: string[] = [];
  const [rosterBook, teacherBook] = await Promise.all([
    openConfiguredFile(graph, cfg, files, 'roster')
      // 앱이 쓰는 시트만 해석한다(작성 방법·보관용 시트는 건너뜀)
      .then((f) =>
        loadWorkbook('roster.xlsx', f.buf, (n) => {
          rosterAll.push(n);
          return sameSheetName(n, configSheet(cfg, 'homeroom')) || sameSheetName(n, configSheet(cfg, 'student')) || isEnrollSheetName(cfg, n);
        })
      )
      .then(
        (wb) => ({ wb, error: undefined as string | undefined, all: rosterAll }),
        (e) => ({ wb: undefined, error: friendlyError(e), all: rosterAll })
      ),
    openConfiguredFile(graph, cfg, files, 'schedule')
      .then((f) =>
        loadWorkbook('teacher.xlsx', f.buf, (n) => {
          teacherAll.push(n);
          return sameSheetName(n, courseSheet);
        })
      )
      .then(
        (wb) => ({ wb, error: undefined as string | undefined, all: teacherAll }),
        (e) => ({ wb: undefined, error: friendlyError(e), all: teacherAll })
      )
  ]);
  /** 설정 시트를 공백 차이 없이 찾아 읽는다(관리 화면·동아리·새 학년도 바꾸기와 같은 sheetOf) */
  const rowsIn = (book: typeof rosterBook, kind: SheetKind): string[][] => {
    const names = book.wb ? book.wb.worksheets.map((w) => w.name) : [];
    const at = sheetOf(cfg, kind, names);
    const ws = at && book.wb ? book.wb.getWorksheet(at) : undefined;
    if (!ws) throw new Error(missingConfiguredSheetText(cfg, settings, kind, book.all.length ? book.all : names));
    return sheetToRows(ws);
  };
  let rosterWarnings: string[] | undefined;
  let rosterYear: number | undefined;
  let enrollRows0: string[][] | undefined;
  try {
    // 수강 시트의 학년도(명단 학년도를 파일 자체로 알기 위해). 못 읽으면 없이 간다
    if (rosterBook.wb) {
      enrollRows0 = rowsIn(rosterBook, 'enroll');
      rosterYear = enrollSheetYear(enrollRows0);
    }
  } catch {
    rosterYear = undefined;
  }
  try {
    if (!rosterBook.wb) throw new Error(rosterBook.error);
    homerooms = sheetParse('roster', configSheet(cfg, 'homeroom'), () => parseHomerooms(rowsIn(rosterBook, 'homeroom')));
    const stRows = rowsIn(rosterBook, 'student');
    students = sheetParse('roster', configSheet(cfg, 'student'), () => parseStudents(stRows));
    const w = rosterWarningsOf(cfg, stRows, enrollRows0);
    if (w.length) rosterWarnings = w;
  } catch (e) {
    rosterError = `${FILE_LABEL.roster} 파일을 읽지 못했습니다. ${koreanError(e, '파일 내용을 읽을 수 없습니다(손상되었거나 엑셀 파일이 아닐 수 있음).')}`;
  }

  // 수업·분반 조회: 실패해도 보고서 기능은 그대로 쓰도록 따로 잡는다
  // 담당 수업은 선생님 통합 자료, 수강·학생은 학생 통합 자료에서 읽는다
  let timetable: ITimetable | undefined;
  try {
    if (!teacherBook.wb) throw new Error(`${FILE_LABEL.schedule} 파일을 읽지 못했습니다. ${teacherBook.error}`);
    if (!rosterBook.wb) throw new Error(rosterError || `${FILE_LABEL.roster} 파일을 읽지 못했습니다.`);
    const courseRows = rowsIn(teacherBook, 'course');
    const enrollRows = enrollRows0 || rowsIn(rosterBook, 'enroll');
    timetable = buildTimetable(courseRows, enrollRows, students);
    const ew = enrollSheetWarning(cfg, rosterBook.wb.worksheets.map((w) => w.name));
    if (ew) timetable.warnings = (timetable.warnings || []).concat([ew]);
  } catch (e) {
    timetableError = koreanError(e, '수업 편성(담당 수업·수강)을 읽지 못했습니다. 잠시 뒤 앱을 다시 열어 주세요.');
  }

  // 내 반: 담임 명단 이메일 먼저, 이름만 적힌 줄은 같은 이름 규칙(권한이라 엄격: 연결표까지 보고, 누구인지 모르면 넣지 않음)
  const myClass = myClasses(homerooms, me, undefined, permissionWho({ homerooms, timetable, settings, me }))[0];

  return { driveId, rosterDriveId, homerooms, students, me, myClass, timetable, timetableError, rosterError, ...(rosterWarnings ? { rosterWarnings } : {}), ...(rosterYear ? { rosterYear } : {}), loadedAt, settings, settingsLoc, config: cfg };
}

/** 수강 시트 학년도 칸이 비었을 때의 알림(관리 › 파일·연결 노란 막대·연결 확인·우리 반) */
export function yearBlankWarning(cfg: IAppConfig): string {
  return `${FILE_LABEL.roster} '${configSheet(cfg, 'enroll')}' 시트 학년도 칸이 비어 있어 명단이 어느 학년도 것인지 알 수 없습니다. 새 학년도 바꾸기 기록이 없으면 3·4월에는 학적변동을 반영하지 않으니 학년도 칸을 채워 주세요.`;
}

/**
 * 학생 통합 자료는 읽었지만 알릴 것: '학생' 시트에 계정·동아리 열이 없음, '수강' 시트 학년도 칸이 빔.
 * 앱 읽기(rosterWarnings)와 관리 › 파일·연결의 연결 확인이 같은 문구를 쓴다
 */
export function rosterWarningsOf(cfg: IAppConfig, studentRows: string[][], enrollRows?: string[][]): string[] {
  const out = studentSheetWarnings(studentRows).map((x) => `${FILE_LABEL.roster} '${configSheet(cfg, 'student')}' 시트: ${x}`);
  // 수강 시트는 읽었는데 학년도 칸이 비었으면 명단 학년도를 파일로 알 수 없다(3·4월에는 지난 학년도 명단일 수 있다고 봄)
  if (enrollRows && enrollSheetYear(enrollRows) === undefined) out.push(yearBlankWarning(cfg));
  return out;
}

/** 앱이 읽고 쓰는 시트 종류 */
export type SheetKind = 'homeroom' | 'student' | 'course' | 'enroll';
/** 시트 종류마다 들어 있는 파일: 담당 수업만 선생님 통합 자료, 나머지는 학생 통합 자료 */
export const SHEET_FILE: Record<SheetKind, 'roster' | 'schedule'> = { homeroom: 'roster', student: 'roster', enroll: 'roster', course: 'schedule' };

/** 시트 종류의 설정된 시트 이름(수강은 이름 또는 앞부분) */
export function configSheet(cfg: IAppConfig, kind: SheetKind): string {
  if (kind === 'homeroom') return cfg.homeroomSheet || DEFAULT_CONFIG.homeroomSheet;
  if (kind === 'student') return cfg.studentSheet || DEFAULT_CONFIG.studentSheet;
  if (kind === 'course') return cfg.courseSheet || DEFAULT_CONFIG.courseSheet!;
  return cfg.enrollSheetPrefix || DEFAULT_CONFIG.enrollSheetPrefix!;
}

function sheetKey(n: string): string {
  return String(n || '').replace(/\s/g, '');
}
/** 시트 이름이 같은가(공백 차이는 같게 봄: 공백만 다른 시트도 읽어 와 '이름을 고쳐 주세요'로 알린다) */
export function sameSheetName(a: string, b: string): boolean {
  return sheetKey(a) === sheetKey(b);
}

/** 수강 시트로 볼 이름인가: 설정 이름과 같거나(공백 무시), 그 이름으로 시작하고 '보관'·'인원'이 없는 시트 */
export function isEnrollSheetName(cfg: IAppConfig, name: string): boolean {
  const want = sheetKey(configSheet(cfg, 'enroll'));
  const n = sheetKey(name);
  return n === want || (n.indexOf(want) === 0 && n.indexOf('보관') < 0 && n.indexOf('인원') < 0);
}

/** 시트 이름들에서 수강 시트: 같은 이름이 먼저, 없으면 그 이름으로 시작하는 시트 가운데 파일에서 가장 앞 시트 */
export function enrollSheetOf(cfg: IAppConfig, names: string[]): string | undefined {
  const want = sheetKey(configSheet(cfg, 'enroll'));
  return names.find((n) => sheetKey(n) === want) || names.find((n) => isEnrollSheetName(cfg, n));
}

/** 같은 이름의 수강 시트가 없고 그 이름으로 시작하는 시트가 둘 이상이면 어느 시트를 읽는지 알림 */
export function enrollSheetWarning(cfg: IAppConfig, names: string[]): string | undefined {
  const want = sheetKey(configSheet(cfg, 'enroll'));
  if (names.some((n) => sheetKey(n) === want)) return undefined;
  const all = names.filter((n) => isEnrollSheetName(cfg, n));
  if (all.length < 2) return undefined;
  return `${FILE_LABEL.roster}에 '${configSheet(cfg, 'enroll')}' 시트가 없고 ${all.map((n) => `'${n}'`).join(', ')} 시트가 있어 맨 앞의 '${all[0]}' 시트를 수강으로 읽었습니다. 쓰는 시트 이름을 '${configSheet(
    cfg,
    'enroll'
  )}'로 바꾸거나 다른 시트 이름에서 '${configSheet(cfg, 'enroll')}'를 빼 주세요.`;
}

/** 시트 이름들에서 설정 시트(공백만 다르면 그 시트) */
export function sheetOf(cfg: IAppConfig, kind: SheetKind, names: string[]): string | undefined {
  if (kind === 'enroll') return enrollSheetOf(cfg, names);
  const want = configSheet(cfg, kind);
  return names.find((n) => n === want) || names.find((n) => sheetKey(n) === sheetKey(want));
}

/** 시트가 없을 때 알림: 파일·시트 이름과, 공백만 다른 비슷한 시트가 있으면 그 이름 */
export function missingSheetText(kind: FileKind, sheet: string, names: string[]): string {
  const near = names.find((n) => n !== sheet && sheetKey(n) === sheetKey(sheet));
  return `${FILE_LABEL[kind]} 파일에 '${sheet}' 시트가 없습니다.${near ? ` 비슷한 이름의 '${near}' 시트가 있으니 시트 이름을 '${sheet}'로 고쳐 주세요.` : ''}`;
}

/**
 * 설정 시트가 없을 때 알림. 학생 통합 자료에 '학생' 시트, 선생님 통합 자료에 '담당 수업' 시트가 없고
 * 관리 › 파일·연결에 링크가 저장되어 있으면 통합 자료로 바꾸기 전의 옛 파일을 연결해 둔 것으로 보고 다시 연결하라고 알린다(옛 파일을 대신 읽지는 않음)
 */
export function missingConfiguredSheetText(cfg: IAppConfig, settings: IAppSettings, kind: SheetKind, names: string[]): string {
  const file = SHEET_FILE[kind];
  const base = missingSheetText(file, configSheet(cfg, kind), names);
  const key = sheetKey(configSheet(cfg, kind));
  const near = names.some((n) => sheetKey(n) === key);
  const main = (file === 'roster' && kind === 'student') || (file === 'schedule' && kind === 'course');
  if (near || !main || !fileLink(cfg, settings, file)) return base;
  const want = file === 'roster' ? STUDENT_FILE_NAME : TEACHER_FILE_NAME;
  return `${base} 관리 › 파일·연결에 연결된 ${FILE_LABEL[file]} 파일이 통합 자료로 바꾸기 전의 옛 파일로 보입니다. ⚙️ 관리 › 파일·연결에서 '${want}'를 연결하거나 링크를 지워 기본 위치로 되돌려 주세요.`;
}

/** 시트를 읽다 난 오류에 파일·시트 이름을 붙인다(머리글 이름이 다를 때 어디를 고칠지 알게) */
export function sheetParse<T>(kind: FileKind, sheet: string, fn: () => T): T {
  try {
    return fn();
  } catch (e) {
    const m = (e as Error).message || '';
    if (m.indexOf(FILE_LABEL[kind]) >= 0) throw e;
    // 엑셀 도구의 영어 원문은 보이지 않는다(R4U-17)
    throw new Error(`${FILE_LABEL[kind]} '${sheet}' 시트: ${koreanError(e, '시트 내용을 읽지 못했습니다. 머리글·칸 모양을 확인해 주세요.')}`);
  }
}

/** 관리자가 정한 공유 링크(없으면 config 기본) */
export function fileLink(cfg: IAppConfig, settings: IAppSettings, kind: FileKind): string | undefined {
  const f = settings.files || {};
  if (kind === 'roster') return f.roster;
  if (kind === 'schedule') return f.schedule;
  return f.enroll || cfg.enrollFileUrl || DEFAULT_CONFIG.enrollFileUrl;
}

/**
 * 설정된 파일을 어디서 찾을지(파일을 읽지 않고 정한다).
 *  - link: 관리 › 파일·연결의 공유 링크
 *  - sibling: 선생님 통합 자료 링크는 없고 학생 통합 자료만 링크로 연결했으면, 그 학생 파일과 같은 폴더의 '대진고 선생님 통합 자료.xlsx'
 *  - path: 링크가 없으면 기본 경로(구성의 rosterFilePath·scheduleFilePath)
 */
export type ConfiguredPlace = { how: 'link'; link: string } | { how: 'sibling'; rosterLink: string } | { how: 'path'; path: string } | { how: 'none' };

export function configuredFilePlace(cfg: IAppConfig, settings: IAppSettings, kind: FileKind, linkOverride?: string): ConfiguredPlace {
  const link = (linkOverride !== undefined ? linkOverride : fileLink(cfg, settings, kind) || '').trim();
  if (link) return { how: 'link', link };
  if (kind === 'enroll') return { how: 'none' };
  if (kind === 'schedule' && !cfg.scheduleFilePath) {
    const rosterLink = (fileLink(cfg, settings, 'roster') || '').trim();
    if (rosterLink) return { how: 'sibling', rosterLink };
  }
  return { how: 'path', path: kind === 'roster' ? cfg.rosterFilePath : scheduleFilePath(cfg) };
}

/** 두 통합 자료 중 하나만 링크로 연결되어 있으면 그 안내(관리 › 파일·연결 노란 막대). 둘 다 링크이거나 둘 다 기본 경로면 없음 */
export function oneLinkedWarning(cfg: IAppConfig, settings: IAppSettings): string | undefined {
  const r = !!(fileLink(cfg, settings, 'roster') || '').trim();
  const t = !!(fileLink(cfg, settings, 'schedule') || '').trim();
  if (r && !t)
    return cfg.scheduleFilePath
      ? `${FILE_LABEL.roster}만 링크로 연결되어 있고 ${FILE_LABEL.schedule}는 기본 경로(${cfg.scheduleFilePath})에서 읽습니다. 두 파일이 다른 곳에 있으면 ${FILE_LABEL.schedule}도 연결해 주세요.`
      : `${FILE_LABEL.roster}만 링크로 연결되어 있어 ${FILE_LABEL.schedule}는 그 학생 파일과 같은 폴더의 '${TEACHER_FILE_NAME}'에서 찾습니다. 다른 곳에 있으면 ${FILE_LABEL.schedule}도 연결해 주세요.`;
  if (!r && t)
    return `${FILE_LABEL.schedule}만 링크로 연결되어 있고 ${FILE_LABEL.roster}는 기본 경로(${cfg.rosterFilePath})에서 읽습니다. 두 파일이 같은 폴더에 있으면 ${FILE_LABEL.roster}도 연결해 주세요.`;
  return undefined;
}

export interface IConfiguredItem {
  driveId: string;
  id: string;
  webUrl?: string;
  name?: string;
  /** 어떻게 찾았는지(configuredFilePlace) */
  how: 'link' | 'sibling' | 'path';
  /** 기본 경로로 찾았을 때 그 경로 */
  path?: string;
}

/** 설정된 파일을 찾을 때 쓰는 자료. me가 있으면 찾지 못했을 때 관리자에게 맞는 안내를 고른다(검토 7회차 H13) */
export type IFileData = Pick<IAppData, 'rosterDriveId' | 'settings'> & { me?: IAppData['me'] };
const viewerIsAdmin = (cfg: IAppConfig, data: IFileData): boolean => !!data.me && !!data.settings && isAdmin(cfg, { me: data.me, settings: data.settings });

/**
 * 설정된 파일의 위치(드라이브·항목 id). 앱 읽기·열기 링크·새 학년도 바꾸기·동아리 칸·자동 작업 설정이 모두 이것으로 같은 파일을 찾는다.
 * 찾지 못하면 오류(파일 이름·경로를 알림)
 */
export async function resolveConfiguredFile(
  graph: Graph,
  cfg: IAppConfig,
  data: IFileData,
  kind: FileKind,
  linkOverride?: string
): Promise<IConfiguredItem> {
  const place = configuredFilePlace(cfg, data.settings, kind, linkOverride);
  if (place.how === 'link') {
    const it = await graph.resolveShare(place.link).catch((e) => {
      if (kind !== 'enroll' && isStatus(e, 404)) throw missingDataError(kind, '관리 › 파일·연결에 넣은 링크', undefined, viewerIsAdmin(cfg, data));
      throw e;
    });
    // 옛 파일이 연결되어 있으면 내용을 받지 않고 '연결 안 됨'으로 본다
    if (kind !== 'enroll' && isLegacyFile(it.name, it.parentPath)) throw new Error(legacyLinkedText(kind));
    return { driveId: it.driveId, id: it.id, webUrl: it.webUrl, name: it.name, how: 'link' };
  }
  if (place.how === 'sibling') {
    const st = await graph.resolveShare(place.rosterLink);
    if (isLegacyFile(st.name, st.parentPath)) throw new Error(legacyLinkedText('roster'));
    const full = await graph.call<{ parentReference?: { id?: string } }>('GET', `/drives/${st.driveId}/items/${st.id}?$select=id,parentReference`);
    const parent = full.parentReference && full.parentReference.id;
    const it = parent ? await graph.childAt(st.driveId, parent, TEACHER_FILE_NAME) : undefined;
    if (!it)
      throw new Error(
        `${FILE_LABEL.schedule} 파일을 찾지 못했습니다(연결한 ${FILE_LABEL.roster}와 같은 폴더의 '${TEACHER_FILE_NAME}'). 관리 › 파일·연결에서 ${FILE_LABEL.schedule}도 연결해 주세요.`
      );
    return { driveId: st.driveId, id: it.id, webUrl: it.webUrl, name: it.name, how: 'sibling' };
  }
  if (place.how === 'none') throw new Error(`${FILE_LABEL[kind]} 링크가 없습니다. 관리 › 파일·연결에서 연결해 주세요.`);
  if (isLegacyFile(place.path.slice(place.path.lastIndexOf('/') + 1), place.path.slice(0, Math.max(0, place.path.lastIndexOf('/'))))) throw new Error(legacyLinkedText(kind));
  const it = await graph.getItemByPath(data.rosterDriveId, place.path);
  if (!it) throw missingDataError(kind, `기본 경로: ${place.path}`, dirOf(place.path), viewerIsAdmin(cfg, data));
  return { driveId: data.rosterDriveId, id: it.id, webUrl: it.webUrl, name: it.name, how: 'path', path: place.path };
}

/**
 * 학생·선생님 통합 자료를 찾지 못했을 때(404) 알림: 찾아본 경로(또는 링크)와, 선생님만 이 문구를 볼 때 확인할 폴더 권한.
 * 관리자는 열리는데 일반 교사만 404를 받으면 대개 그 폴더에 선생님 그룹 읽기 권한이 없는 것이다(검토 5회차 F7).
 * 상태 번호 404는 그대로 두어 다른 곳의 '없음' 판단이 바뀌지 않게 한다
 */
export function missingDataError(kind: FileKind, where: string, folder?: string, admin?: boolean): Error {
  const dir = folder || (isTestEnv() ? TEST_DATA_FOLDER : DATA_FOLDER);
  const name = dir.slice(dir.lastIndexOf('/') + 1);
  // 관리자는 직접 고칠 수 있으니 고칠 곳을, 선생님에게는 관리자에게 알리라고 한다(검토 7회차 H13)
  const tail = admin
    ? `관리 › 파일·연결에서 링크와 경로를 확인해 주세요. 선생님만 이 글이 보이면 '${name}' 폴더 읽기 권한 문제입니다.`
    : `관리자에게 알려 주세요. 관리자는 열리는데 선생님만 이 글이 보이면 '${name}' 폴더 읽기 권한 문제입니다.`;
  const e = new Error(`${FILE_LABEL[kind]} 파일을 찾지 못했습니다(${where}). ${tail}`) as Error & { status: number; plain: boolean };
  e.status = 404;
  e.plain = true;
  return e;
}

function dirOf(path: string): string {
  return path.slice(0, Math.max(0, path.lastIndexOf('/')));
}

/** 설정된 파일 내려받기: 공유 링크가 있으면 링크로, 없으면 기본 경로로(resolveConfiguredFile과 같은 규칙) */
export async function openConfiguredFile(
  graph: Graph,
  cfg: IAppConfig,
  data: IFileData,
  kind: FileKind,
  linkOverride?: string
): Promise<{ buf: ArrayBuffer; webUrl?: string; name?: string }> {
  const place = configuredFilePlace(cfg, data.settings, kind, linkOverride);
  if (place.how === 'path') {
    if (isLegacyFile(place.path.slice(place.path.lastIndexOf('/') + 1), place.path.slice(0, Math.max(0, place.path.lastIndexOf('/'))))) throw new Error(legacyLinkedText(kind));
    let buf: ArrayBuffer;
    try {
      buf = await graph.download(data.rosterDriveId, place.path);
    } catch (e) {
      if (kind !== 'enroll' && isStatus(e, 404)) throw missingDataError(kind, `기본 경로: ${place.path}`, dirOf(place.path), viewerIsAdmin(cfg, data));
      throw e;
    }
    const item = await graph.getItemByPath(data.rosterDriveId, place.path).catch(() => undefined);
    return { buf, webUrl: item && item.webUrl };
  }
  const it = await resolveConfiguredFile(graph, cfg, data, kind, linkOverride);
  const buf = await graph.call<ArrayBuffer>('GET', `/drives/${it.driveId}/items/${it.id}/content`, undefined, undefined, undefined, true);
  return { buf, webUrl: it.webUrl, name: it.name };
}

/** 파일 웹 주소만(열기 링크용) */
export async function configuredFileUrl(
  graph: Graph,
  cfg: IAppConfig,
  data: Pick<IAppData, 'rosterDriveId' | 'settings'>,
  kind: FileKind
): Promise<string | undefined> {
  const it = await resolveConfiguredFile(graph, cfg, data, kind).catch(() => undefined);
  if (!it) return undefined;
  if (it.how === 'path') return it.webUrl;
  const full = await graph.call<{ webUrl: string }>('GET', `/drives/${it.driveId}/items/${it.id}?$select=webUrl`).catch(() => undefined);
  return full ? full.webUrl : it.webUrl;
}

/** 기능 상태 */
/** 따로 정하지 않았을 때의 기능 상태 */
export const DEFAULT_FEATURE: { [key: string]: IFeatureState } = {
  // 수업 변경 안내는 관리자·담당자만
  classChange: { mode: 'managers' },
  // 시험 감독 알림은 관리자·담당자만
  // 새로 만든 기능은 시험이 끝날 때까지 숨김(관리자만)
  duty: { mode: 'admin', hide: true },
  circular: { mode: 'admin', hide: true },
  rooms: { mode: 'admin', hide: true },
  survey: { mode: 'admin', hide: true },
  training: { mode: 'admin', hide: true },
  myclass: { mode: 'admin', hide: true },
  volunteer: { mode: 'admin', hide: true },
  teamsWork: { mode: 'admin', hide: true },
  // 시간표 짜기는 관리자와 담당자만(사용자 요청 2026-12-27, 담당자가 없으면 관리자만)
  ttMake: { mode: 'managers' },
  // 반 배정은 관리자와 담당자만(성적과 분리 목록이 들어 있어 부서에 넣어도 열리지 않음, 2026-12-28)
  classAssign: { mode: 'managers' },
  // M365 간편 관리센터는 관리자·담당자만(사용자 요청 2026-12-11, '모두 사용'은 고를 수 없음)
  m365: { mode: 'managers' }
};

/** 관리자가 정한 순서대로(정하지 않은 기능은 기본 순서로 뒤에) */
export function orderFeatures<T extends { key: string }>(list: T[], order?: string[]): T[] {
  if (!order || !order.length) return list.slice();
  const rank = (k: string): number => {
    const i = order.indexOf(k);
    return i < 0 ? order.length + list.findIndex((x) => x.key === k) : i;
  };
  return list.slice().sort((a, b) => rank(a.key) - rank(b.key));
}

const MODES: FeatureMode[] = ['all', 'managers', 'admin', 'off'];
/** M365 간편 관리센터 담당자 */
export function m365Managers(settings: IAppSettings): IPerson[] {
  const l = settings.m365 && settings.m365.managers;
  return Array.isArray(l) ? l.filter((p) => p && typeof p === 'object') : [];
}
/** 내가 M365 간편 관리센터 담당자인지(이메일이 같아야 함. 이름만 같은 분은 아님) */
export function isM365Manager(settings: IAppSettings, myMail: string): boolean {
  const me = String(myMail || '').trim().toLowerCase();
  return !!me && m365Managers(settings).some((p) => String(p.email || '').trim().toLowerCase() === me);
}

/** 시간표 짜기 담당자 */
export function ttManagers(settings: IAppSettings): IPerson[] {
  const l = settings.ttMake && settings.ttMake.managers;
  return Array.isArray(l) ? l.filter((p) => p && typeof p === 'object') : [];
}
/** 내가 시간표 짜기 담당자인지(이메일이 같아야 함). 메일과 로그인 이름이 다른 계정도 맞게 둘 다 본다 */
export function isTtManager(settings: IAppSettings, me: { mail?: string; userPrincipalName?: string }): boolean {
  const mine = [me.mail, me.userPrincipalName].map((x) => String(x || '').trim().toLowerCase()).filter((x) => !!x);
  return ttManagers(settings).some((p) => mine.indexOf(String(p.email || '').trim().toLowerCase()) >= 0);
}

/** 반 배정 담당자 */
export function caManagers(settings: IAppSettings): IPerson[] {
  const l = settings.classAssign && settings.classAssign.managers;
  return Array.isArray(l) ? l.filter((p) => p && typeof p === 'object') : [];
}
/** 내가 반 배정 담당자인지(이메일이 같아야 함. 이름만 같은 분은 아님) */
export function isCaManager(settings: IAppSettings, me: { mail?: string; userPrincipalName?: string }): boolean {
  const mine = [me.mail, me.userPrincipalName].map((x) => String(x || '').trim().toLowerCase()).filter((x) => !!x);
  return caManagers(settings).some((p) => mine.indexOf(String(p.email || '').trim().toLowerCase()) >= 0);
}

/** 기능마다 고를 수 없는 상태('모두 사용' 등) */
export const FEATURE_NO_ALL = ['m365', 'ttMake', 'classAssign'];

/** 시간표 짜기를 운영에 열었는가. false면 테스트 주소에서만 보인다(운영에 올리라고 하시면 true로) */
export const TT_MAKE_LIVE: boolean = true;
/** 반 배정을 운영에 열었는가(2026-12-28 엶). false면 테스트 주소에서만 보인다. 열려도 관리자와 담당자만 쓴다 */
export const CLASS_ASSIGN_LIVE: boolean = true;
/** 아직 운영에 열지 않은 기능인가(기능 목록·도움말에서 뺌) */
export const notYetLive = (key: string): boolean => ((key === 'ttMake' && !TT_MAKE_LIVE) || (key === 'classAssign' && !CLASS_ASSIGN_LIVE)) && !isTestEnv();

export function featureState(settings: IAppSettings, key: string): IFeatureState {
  const saved = settings.features && settings.features[key];
  // 손으로 고치다 깨진 값({} 등, mode가 없거나 틀림)은 없는 것으로 본다
  const ok = !!saved && typeof saved === 'object' && MODES.indexOf(saved.mode) >= 0;
  const st = (ok ? saved : undefined) || DEFAULT_FEATURE[key] || { mode: 'all' };
  // 예전 '끔'은 '관리자만'으로 본다(끔 선택지는 1.9.3에서 뺌)
  if (st.mode === 'off') return { ...st, mode: 'admin' };
  // 관리자·담당자만 쓰는 기능은 '모두 사용'으로 저장돼 있어도 관리자·담당자만
  if (st.mode === 'all' && FEATURE_NO_ALL.indexOf(key) >= 0) return { ...st, mode: 'managers' };
  return st;
}

/** 설정 저장 + 바뀐 항목 기록 */
export async function saveSettingsAs(
  graph: Graph,
  data: Pick<IAppData, 'settingsLoc' | 'me'>,
  settings: IAppSettings,
  changedKey: string,
  byName: string
): Promise<IAppSettings> {
  const at = new Date().toISOString();
  const next: IAppSettings = {
    ...settings,
    changes: { ...(settings.changes || {}), [changedKey]: { by: byName, at } },
    updatedBy: byName,
    updatedAt: at
  };
  // 다른 분이 그사이 바꾼 칸까지 합친 최신 설정을 돌려준다
  return saveSettings(graph, data, next);
}

/** 선생님 통합 자료 경로(정하지 않았으면 학생 통합 자료와 같은 폴더의 '대진고 선생님 통합 자료.xlsx') */
export function scheduleFilePath(cfg: IAppConfig): string {
  if (cfg.scheduleFilePath) return cfg.scheduleFilePath;
  const p = cfg.rosterFilePath;
  const dir = p.lastIndexOf('/') >= 0 ? p.slice(0, p.lastIndexOf('/') + 1) : '';
  return `${dir}${TEACHER_FILE_NAME}`;
}

/** 지금 관리자 */
export function adminList(cfg: IAppConfig, settings: IAppSettings): IPerson[] {
  // 손으로 고치다 배열이 아닌 값이 들어가도 깨지지 않게(N-6)
  if (Array.isArray(settings.admins) && settings.admins.length) return settings.admins.filter((p) => !!p && typeof p === 'object');
  const email = cfg.feedbackEmail || DEFAULT_CONFIG.feedbackEmail;
  return email ? [{ name: cfg.feedbackName || DEFAULT_CONFIG.feedbackName || '관리자', email }] : [];
}

/** 이메일이 적힌(누구인지 정해지는) 관리자 항목인지 */
function hasMail(p: IPerson | undefined): p is IPerson {
  return !!p && !!p.email && !!p.email.trim();
}

/**
 * 지금 실제로 권한이 있는 관리자.
 * - 이메일이 적힌 항목만 인정한다(이름만 적힌 항목은 동명이인 권한 상승을 막으려고 인정하지 않는다).
 * - 관리자 목록이 비었거나(설정이 깨진 경우 포함) 모두 이름만이라 아무도 인정되지 않으면 기본 관리자(feedbackEmail)(잠김 방지).
 */
export function effectiveAdmins(cfg: IAppConfig, settings: IAppSettings): IPerson[] {
  const withMail = adminList(cfg, settings).filter(hasMail);
  return withMail.length ? withMail : adminList(cfg, {}).filter(hasMail);
}

/** 관리자인지: 인정되는 관리자 항목(effectiveAdmins)의 이메일로만 비교한다 */
export function isAdmin(cfg: IAppConfig, data: { me: Pick<IAppData['me'], 'mail' | 'userPrincipalName'>; settings: IAppSettings }): boolean {
  // 메일과 로그인 이름(UPN)이 다른 계정·메일함 없는 계정도 맞게 둘 다 본다(R1F-11)
  const mine = [data.me.mail, data.me.userPrincipalName].map((x) => String(x || '').trim().toLowerCase()).filter((x) => !!x);
  if (!mine.length) return false;
  return effectiveAdmins(cfg, data.settings).some((p) => mine.indexOf(p.email!.trim().toLowerCase()) >= 0);
}

/** 관리 화면 경고용: 이메일 없이 이름만 적혀 적용되지 않는 관리자 항목 */
export function unresolvedAdmins(cfg: IAppConfig, data: Pick<IAppData, 'settings'>): IPerson[] {
  return adminList(cfg, data.settings).filter((p) => !!p && !hasMail(p));
}

/**
 * 처음 화면 안내용: 관리자가 아닌데 내 이름이 '이름만 적힌 관리자 항목'과 같은지
 * (본인일 수 있으니 이메일로 다시 지정해 달라고 알린다)
 */
export function nameOnlyAdminMatch(cfg: IAppConfig, data: Pick<IAppData, 'me' | 'settings'>): boolean {
  if (isAdmin(cfg, data)) return false;
  const full = (data.me.displayName || '').trim();
  if (!full) return false;
  const mine = shortName(full);
  return unresolvedAdmins(cfg, data).some((p) => {
    const n = (p.name || '').trim();
    return !!n && (n === full || n === mine || shortName(n) === mine);
  });
}

/** 이메일이 없는(이름만 있는) 사람: 같은 이름 선생님이 있으면 헷갈릴 수 있어 저장할 때 알린다 */
export function noEmailPeople(list: IPerson[]): IPerson[] {
  return list.filter((p) => !p.email || !p.email.trim());
}

/** 처음 화면 타일 이름·설명 길이 상한 */
export const TILE_NAME_MAX = 20;
/** 기본 설명이 110자 안팎이라 그보다 조금 넉넉하게 */
export const TILE_DESC_MAX = 120;
export const TILE_WHO_MAX = 30;
/** 저장할 때 상한을 넘는 글은 뒤를 덜어 낸다(입력 칸도 같은 상한) */
export function clampText(s: string, max: number): string {
  return Array.from(s).slice(0, max).join('');
}

/** 지금 수업 변경 안내 담당자 */
export function classChangeManagers(cfg: IAppConfig, settings: IAppSettings): IPerson[] {
  // 한 번이라도 앱에서 정했으면(빈 목록 포함) 그것을 쓴다
  if (Array.isArray(settings.classChangeManagers)) return settings.classChangeManagers.filter((p) => !!p && typeof p === 'object');
  return (cfg.classChangeManagers || DEFAULT_CONFIG.classChangeManagers || []).map((x) => (x.indexOf('@') > 0 ? { name: x, email: x } : { name: x }));
}

/** 수업 변경 안내를 쓸 수 있는 선생님인지(관리자는 언제나) */
export type ManagerData = Pick<IAppData, 'me' | 'settings'> & Partial<Pick<IAppData, 'homerooms' | 'timetable'>>;

/** 담당자 판정에 더 쓸 자료(당번 화면: 당번표 이름·당번 선생님 시트 이메일, 계정 목록을 읽은 화면: 학교 계정) */
export interface IManagerExtra {
  names?: string[];
  people?: INamedMail[];
  accounts?: IAccount[];
  /** 앱 시작 때 한 번 읽은 학교 계정 목록(읽는 중·실패 상태 포함). 주면 accounts 대신 이것을 쓴다 */
  school?: ISchoolAccounts;
}

/**
 * 담당자 판정용 나(권한이라 엄격): 시간표·담임 명단·연결표 이름 + extra(당번표 이름·당번 선생님 시트 이메일·학교 계정 목록)까지 보고
 * 어느 근거로든 같은 이름이 둘 이상이면 같은 이름 묶음으로 판정한다(I1·C7). 앱 자료가 없으면 undefined(이름 글자 비교).
 */
export function managerWho(data: ManagerData, extra: IManagerExtra = {}): IMyName | undefined {
  if (!data.homerooms && !data.timetable && !extra.names && !extra.people && !extra.accounts && !extra.school) return undefined;
  return permissionWho({ homerooms: data.homerooms || [], timetable: data.timetable, settings: data.settings, me: data.me }, extra);
}

/**
 * 수업 변경 안내를 쓸 수 있는 선생님인지(관리자는 언제나). 이메일이 있는 항목은 이메일로,
 * 이름만 적힌 항목은 같은 이름 규칙(I6, 권한이라 엄격하게: 기본 이름만이거나 내가 누구인지 모르면 허용하지 않음)
 */
export function isClassChangeManager(cfg: IAppConfig, data: ManagerData, myName: string, who: IMyName | undefined = managerWho(data)): boolean {
  if (isAdmin(cfg, data)) return true;
  // 내 메일·UPN 어느 쪽과 맞아도 나(I3)
  const mails = [data.me.mail, data.me.userPrincipalName].map((x) => (x || '').trim().toLowerCase()).filter((x) => !!x);
  return classChangeManagers(cfg, data.settings).some((p) =>
    p.email && p.email.trim() ? mails.indexOf(p.email.trim().toLowerCase()) >= 0 : who ? isMeStrict(p.name, who) : p.name.trim() === myName
  );
}

/** 이름만 적힌 수업 변경 담당자 항목이 같은 이름 때문에 나인지 정하지 못한 것(안내용: HOMONYM_DENY_MSG) */
export function classChangeManagerDenied(cfg: IAppConfig, data: ManagerData, myName: string, who: IMyName | undefined = managerWho(data)): boolean {
  if (!who || isClassChangeManager(cfg, data, myName, who)) return false;
  return classChangeManagers(cfg, data.settings).some((p) => !(p.email || '').trim() && deniedByHomonym(p.name, who));
}

/** 이름만 적힌 수업 변경 담당자 항목에 내 이름이 있는데 학교 계정 목록을 읽는 중이라 아직 판정하지 않음(타일 '확인 중') */
export function classChangeManagerPending(cfg: IAppConfig, data: ManagerData, myName: string, who: IMyName | undefined): boolean {
  if (!who || isClassChangeManager(cfg, data, myName, who)) return false;
  return classChangeManagers(cfg, data.settings).some((p) => !(p.email || '').trim() && waitsForAccounts(p.name, who));
}

/** 이름만 적힌 항목들 가운데 판정 못 한 첫 까닭(안내 고르기용) */
export function firstDenial(names: string[], who: IMyName): { check: ReturnType<typeof permissionCheck>; name: string } | undefined {
  for (const n of names) {
    const c = permissionCheck(n, who);
    if (!c.ok && c.why && c.why !== 'other') return { check: c, name: n };
  }
  return undefined;
}

/** 지금 학적변동 입력 담당자(지정 전이면 빈 목록 → 관리자만) */
export function enrollManagers(settings: IAppSettings): IPerson[] {
  const l = settings.enrollment && settings.enrollment.managers;
  return Array.isArray(l) ? l.filter((p) => !!p && typeof p === 'object') : [];
}

type EnrollManagerData = Pick<IAppData, 'me' | 'settings'> & {
  homerooms?: { teacherName: string; teacherEmail?: string }[];
  /** 앱이 아는 교사 명단(선생님 계정, 담임이 아닌 담당자도 이름 → 이메일). undefined = 읽는 중·실패: 이름만 적힌 담당자는 통과시키지 않는다 */
  teachers?: { name: string; email: string }[];
};

/** 이름만 적힌 담당자 항목 가운데 내 이름과 같은 것이 있나 */
function nameOnlyMine(data: EnrollManagerData, myName: string): boolean {
  return enrollManagers(data.settings).some((p) => !p.email && p.name.trim() === myName);
}

/** 담임 명단 + 교사 명단에서 이 이름(괄호 뗀 이름)의 이메일들 */
function mailsOfName(data: EnrollManagerData, name: string): string[] {
  const out: string[] = [];
  const add = (n: string, m?: string): void => {
    const e = (m || '').trim().toLowerCase();
    if (e && shortName(n) === name && out.indexOf(e) < 0) out.push(e);
  };
  (data.homerooms || []).forEach((h) => add(h.teacherName, h.teacherEmail));
  (data.teachers || []).forEach((t) => add(t.name, t.email));
  return out;
}

/** 학적변동 입력 탭을 쓸 수 있는 선생님인지(관리자는 언제나) */
export function isEnrollManager(cfg: IAppConfig, data: EnrollManagerData, myName: string): boolean {
  if (isAdmin(cfg, data)) return true;
  const mail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  return enrollManagers(data.settings).some((p) => {
    if (p.email) return p.email.trim().toLowerCase() === mail;
    // 이름만 적힌 담당자: 담임 명단 + 교사 명단에서 그 이름이 한 분이면 그 이메일로 비교한다(동명이인 막기).
    // 같은 이름이 여러 분이면 누구인지 알 수 없어 통과시키지 않는다(enrollManagerAmbiguous로 관리자에게 안내).
    // 명단에 그 이름이 없으면(명단 밖 담당자) 이름으로 비교한다
    const name = p.name.trim();
    if (name !== myName) return false;
    // 교사 명단을 아직 못 읽었으면(읽는 중·실패) 동명이인을 가릴 수 없어 통과시키지 않는다(enrollManagerUnchecked로 안내)
    if (!data.teachers) return false;
    const mails = mailsOfName(data, name);
    if (mails.length === 0) return true;
    return mails.length === 1 && mails[0] === mail;
  });
}

/**
 * 이름만 적힌 담당자 항목에 내 이름이 있는데 교사 명단을 아직 못 읽어(읽는 중·실패) 담당자인지 확인하지 못한 상태인가.
 * 이메일로 등록된 담당자·관리자는 해당 없음
 */
export function enrollManagerUnchecked(cfg: IAppConfig, data: EnrollManagerData, myName: string): boolean {
  if (data.teachers || isEnrollManager(cfg, data, myName)) return false;
  return nameOnlyMine(data, myName);
}

/** 이름만 적혔는데 명단에 같은 이름이 여러 분이라 적용되지 않는 학적변동 담당자 이름(관리자 안내용) */
export function enrollManagerAmbiguous(data: EnrollManagerData): string[] {
  return enrollManagers(data.settings)
    .filter((p) => !p.email && mailsOfName(data, p.name.trim()).length > 1)
    .map((p) => p.name.trim());
}

/** 학적변동 현황의 생년월일·세부사유 공개 범위: 'all' 모든 선생님(기본) · 'managers' 담당자·관리자만 */
export type EnrollShow = 'all' | 'managers';
export interface IEnrollPrivacy {
  birth?: EnrollShow;
  reason?: EnrollShow;
}

/** 설정의 공개 범위(옛 설정·값이 이상하면 'all' — 말없이 숨기지 않는다) */
export function enrollPrivacy(settings: Pick<IAppSettings, 'enrollment'> | undefined): { birth: EnrollShow; reason: EnrollShow } {
  const p = (settings && settings.enrollment && settings.enrollment.privacy) || {};
  return { birth: p.birth === 'managers' ? 'managers' : 'all', reason: p.reason === 'managers' ? 'managers' : 'all' };
}

/** 이 사람 화면에서 숨길 칸(담당자·관리자는 모두 보임) */
export function enrollHiddenFields(settings: Pick<IAppSettings, 'enrollment'> | undefined, manager: boolean): ('birth' | 'reason')[] {
  if (manager) return [];
  const p = enrollPrivacy(settings);
  return (['birth', 'reason'] as ('birth' | 'reason')[]).filter((f) => p[f] === 'managers');
}

/**
 * 내가 담임인 반 모두(1.62.0: 두 반 담임). 담임 명단의 이메일이 같은 반을 먼저, 그다음 이메일 없는 줄은 이름이 나인 반.
 * 이름 줄은 권한 규칙(isMeStrict): 같은 이름 선생님이 있으면 괄호 이름까지 같아야 하고, 내가 누구인지 모르면(unknown) 이름만 적힌 줄은 넣지 않는다
 * (그 반의 미제출 취소·zip을 남이 쓰지 않게). who를 안 주면 담임 명단만으로 '나'를 정한다.
 * 첫 반은 loadData의 myClass와 같다(기존 호출 호환).
 */
export function myClasses(
  homerooms: IHomeroom[],
  me: { displayName: string; mail?: string; userPrincipalName?: string },
  myClass?: IHomeroom,
  who: IMyName = resolveMyName(me, [], homerooms)
): IHomeroom[] {
  // 담임 명단 이메일이 내 mail·UPN 어느 쪽과 맞아도 내 반(I3)
  const mails = [me.mail, me.userPrincipalName].map((x) => (x || '').trim().toLowerCase()).filter((x) => !!x);
  const out: IHomeroom[] = myClass ? [myClass] : [];
  const has = (h: IHomeroom): boolean => out.some((x) => x.grade === h.grade && x.cls === h.cls);
  const byMail = homerooms.filter((h) => !!h.teacherEmail && mails.indexOf(h.teacherEmail.trim().toLowerCase()) >= 0);
  const byName = homerooms.filter((h) => !(h.teacherEmail || '').trim() && isMeStrict(h.teacherName, who));
  [...byMail, ...byName].forEach((h) => {
    if (!has(h)) out.push(h);
  });
  return out;
}

/** 이메일 없이 이름만 적힌 담임 줄 가운데 같은 이름 때문에 내 반인지 정하지 못한 줄(안내용) */
export function homonymDeniedClasses(homerooms: IHomeroom[], who: IMyName): IHomeroom[] {
  return homerooms.filter((h) => !(h.teacherEmail || '').trim() && deniedByHomonym(h.teacherName, who));
}

/** 없앤 '담당자 요청 바로 허락'을 모두 끈 설정(예전 버전 화면이 남은 기기에서 스스로 담당자가 되지 않게) */
export const REQUEST_AUTO_OFF: { [group: string]: boolean } = { training: false, classChange: false, enrollment: false, duty: false };
export function needsRequestAutoOff(s: IAppSettings): boolean {
  const m = s.requestAutoApprove;
  return !m || typeof m !== 'object' || Object.keys(REQUEST_AUTO_OFF).some((k) => m[k] !== false);
}
