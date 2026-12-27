import { CENTER_FOLDER } from './centerFolder';
import { hasKorean, withDetail } from './errorDetail';
import { ARM, AUTOMATION_API, IRunnerConfig, IRunnerDeps, armBase, bufText, newJobId } from './exoRunner';
import { GRAPH_RUNBOOK_NAME, GRAPH_RUNBOOK_VERSION, graphRunbookScript } from './graphRunbook';
import { STUDENT_UPN_RE, studentPatternProblem } from './noStudentGroups';

/**
 * 실행기 자동 작업(2026-12-12 사용자 요청): 메일 그룹 실행기와 같은 Azure Automation 계정에 runbook을 하나 더(rs-graph-tasks) 두고
 * 관리 ID(앱 전용 Graph·SharePoint 권한)로 다음 일을 한다. 기능마다 켜기/끄기와 요일·시각(관리 › 실행기 자동 작업).
 *  ① au: 담임 비밀번호 권한(반별 관리 단위)을 '담임 비밀번호 권한 목표.json'에 맞춤(밤마다)
 *  ② folder: '관리자 기록' 폴더를 관리자·담당자만 편집하게(주 1회, 사이트 소유자 없이)
 *  ③ graduates: 관리자가 명단을 확인해 승인한 졸업생 계정만 막기 → 정한 날 삭제
 *  ④ calendar: 학사력 계정 일정(Calendars.Read, 1.97.1) 또는 공개 ICS를 읽어 설정 폴더 '학사력.json'에(Power Automate 흐름 대신)
 *  ⑤ center: 간편 관리센터 담당자가 Entra 관리자 역할 없이 쓰기(실행기가 관리자 계정은 막고 대신 바꿈)
 *  ⑥ duty: 지도 당번 선생님 명단(관리 › 지도 당번 선생님의 그룹·더한 분·뺀 분)을 지도별 당번표 '선생님' 시트에 맞춤(2.0.0, 예전 '하루 한 번 자동 반영' 대신)
 *  ⑦ roster: 학적변동 엑셀(그 학년도 시트)의 전입·편입·재입학은 학생 통합 자료 '학생' 시트에 넣고, 전출·자퇴는 빼기(휴학은 그대로)(2.3.2)
 *
 * 켜기/끄기·요일·시각은 Automation 변수 RsTaskConfig가 진짜 값(구독 소유자·기여자만 바꿀 수 있음, 실행기가 이 값을 봄).
 * 화면 표시용으로 같은 값을 '관리자 기록/실행기 자동 작업.json'에 둔다.
 */

export const TASK_VARIABLE = 'RsTaskConfig';
export const TASK_FILE = `${CENTER_FOLDER}/실행기 자동 작업.json`;
export const resultFile = (task: TaskKey): string => `${CENTER_FOLDER}/실행기 결과 - ${task}.json`;
/** 실행기 설정 studentPattern의 기본값 = 앱 학생 모양(noStudentGroups.STUDENT_UPN_RE 하나에서, 15회차 R15C-7). 실행기는 이 값과 상관없이 앱 모양을 늘 학생으로 본다 */
export const DEFAULT_STUDENT_PATTERN = STUDENT_UPN_RE.source;
/**
 * studentPattern을 쓸 수 없을 때 고치는 곳(화면에 칸이 없어 파일에서 고침, R16C-6).
 * 저장·준비가 누를 때마다 파일의 studentPattern을 다시 읽으므로(withFileStudentPattern) 고친 뒤 같은 단추를 다시 누르면 된다(R17U-3)
 */
export const STUDENT_PATTERN_FIX = `앱 설정 사이트의 '${TASK_FILE}' 파일에서 studentPattern을 고치거나 지운 뒤 같은 단추를 다시 눌러 주세요(누를 때 파일을 다시 읽음. 지우면 앱 모양만 씁니다).`;
/** Microsoft Graph 앱 */
export const GRAPH_APP_ID = '00000003-0000-0000-c000-000000000000';
/** Office 365 SharePoint Online 앱 */
export const SPO_APP_ID = '00000003-0000-0ff1-ce00-000000000000';
/** 실행기(관리 ID)에 주는 Graph 앱 권한 */
export const GRAPH_APP_ROLES = [
  'User.ReadWrite.All',
  'Group.ReadWrite.All',
  'AdministrativeUnit.ReadWrite.All',
  'RoleManagement.ReadWrite.Directory',
  'User-PasswordProfile.ReadWrite.All',
  'Directory.Read.All',
  'Sites.Selected',
  // ④ 학사력 계정 일정을 바로 읽기(1.97.1)
  'Calendars.Read'
];
export const SPO_APP_ROLES = ['Sites.Selected'];
const S = (x: string): string => `https://graph.microsoft.com/${x}`;
/** 설정 때만(전역 관리자): 관리 ID에 앱 권한 주기 + 사이트 하나에만 권한 주기 */
export const TASK_SETUP_SCOPES = [S('AppRoleAssignment.ReadWrite.All'), S('Application.Read.All'), S('Sites.FullControl.All')];
/** 한 작업에 보내는 간편 관리센터 요청 수 상한(runbook과 같게) */
export const CENTER_OPS_PER_JOB = 400;
/** 작업 매개변수 크기 상한(Azure 제한보다 넉넉히 작게) */
export const CENTER_BYTES_PER_JOB = 200 * 1024;

/** 지도 당번 명단 맞추기(duty)를 아는 runbook 버전(2.0.0) */
export const DUTY_RUNBOOK_VERSION = 9;
/**
 * 학생 명단 맞추기(roster)를 아는 runbook 버전. 통합 자료로 바꾸며 학생 파일·시트가 '대진고 학생 통합 자료' › '학생'이 되었고
 * 학번 칸 서식(@)을 보고 쓰므로 13부터(다시 준비해 저장해야 새 파일을 고침).
 * 14: 'MS 계정' 머리글, 실행 기록 UTF-8(한글 이름 깨짐 고침), 저장된 옛 학생 파일은 고치지 않음,
 *     설정의 명단 학년도(newYear.rosterYear)가 실행기 학년도보다 크면 3월 1일 전에는 맞추지 않음(검토 6회차 G5)
 * 15: 앱 설정을 읽지 못하면 맞추지 않고 그 기록은 이어지는 동안 한 줄만, 앱 설정 폴더 id가 없으면 따로 알림(검토 7회차 H3, 8회차 I9·I10)
 * 16: 설정의 명단 학년도가 실행기 학년도보다 작으면(새 학년도 명단으로 바꾸기 전) 맞추지 않음. 지난 명단에 새 학년도 전입생을 넣지 않게(검토 9회차 J2)
 * 17: 설정에 명단 학년도 표시가 없으면(앱에서 아직 명단을 바꾼 적이 없음, 첫 전환) 학생 시트 MS 계정 앞자리(절반 넘게),
 *     없으면 수강 시트 학년도로 명단 학년도를 정해 16과 같이 맞추지 않음(검토 10회차 K1)
 * 24: 학생 시트 비고의 '정식 이름: …'도 같은 학생 이름으로 봄(앱과 같은 규칙. 학적변동 성명이 정식 이름이어도 전출이면 그 줄을 빼고
 *     전입이면 줄을 하나 더 넣지 않음), 영문 대소문자 무시, 한 줄을 두 번 빼지 않음(9회차 R9F-2).
 *     같은 학생을 시트 이름과 정식 이름으로 적은 학적변동 두 줄은 늦은 줄만 보고, 전입생 계정 찾기도 영문 대소문자를 무시함
 *     (10회차 R10F-6. 운영은 아직 v23이라 v24 안에서 고침)
 */
export const ROSTER_RUNBOOK_VERSION = 24;

/** 2월에 새 학년도 명단으로 바꾼 뒤 3월 1일 전 실행기 '학생 명단 맞추기' 결과 글 */
export const ROSTER_WAIT_TEXT = '새 학년도 명단이라 3월 1일 전에는 맞추지 않습니다';
/** 실행기가 앱 설정 파일을 읽지 못해 학생 명단 맞추기를 멈춘 기록 줄(검토 7회차 H3) */
export const SETTINGS_UNREADABLE_TEXT = '앱 설정 파일을 읽지 못해 학생 명단을 맞추지 않았습니다';
/** 실행기에 앱 설정 폴더 id가 없어 학생 명단 맞추기를 멈춘 글(검토 8회차 I9) */
export const NO_SETTINGS_FOLDER_TEXT =
  "앱 설정 폴더가 실행기에 저장되어 있지 않아 학생 명단을 맞추지 않았습니다(아무것도 고치지 않음). Azure 구독 소유자이면서 전역 관리자인 분이 '자동 작업 다시 준비하기'를 눌러 주세요.";
/** 3월 1일이 지났는데 학생 명단이 아직 지난 학년도라 실행기가 학생 명단 맞추기를 멈춘 글(검토 9회차 J2) */
export const ROSTER_OLD_TEXT =
  "새 학년도 명단으로 바꾸기 전이라 학생 명단을 맞추지 않았습니다. ⚙️ 관리 › 새 학년도·학생 자료 › '🗓️ 새 학년도 한 번에 바꾸기'에서 명단을 바꾸면 다음 실행부터 맞춥니다.";

/**
 * 학생 명단 맞추기 결과의 '예전' 기록 줄(검토 8회차 I8). 이번 실행이 남긴 맨 앞 기록은 위 결과 줄에 이미 나오므로 건너뛴다:
 * 넣거나 뺀 학생이 있거나, 맨 앞 기록 시각이 결과 시각과 같거나(1분 안), 맨 앞 기록의 알림(명단 대기·지난 명단·설정 못 읽음·설정 폴더 없음)이 위 결과와 같을 때
 */
export function rosterPastLines(
  r: { at?: string; added?: unknown; removed?: unknown; error?: unknown; waitNewYear?: unknown; waitOldRoster?: unknown; history?: unknown },
  stamp: (iso: string) => string,
  max: number = 5
): string[] {
  const list = (x: unknown): string[] => (Array.isArray(x) ? (x as unknown[]).map(String) : []);
  const hist = (Array.isArray(r.history) ? r.history : []) as { at?: string; added?: string[]; removed?: string[]; note?: string }[];
  const err = String(r.error || '');
  const shown = r.waitNewYear ? 'newYearRoster' : r.waitOldRoster ? 'oldYearRoster' : /^settings unreadable/.test(err) ? 'settingsUnreadable' : /^no settings folder/.test(err) ? 'noSettingsFolder' : '';
  const h0 = hist[0];
  const near = (a?: string, b?: string): boolean => {
    const x = Date.parse(String(a || ''));
    const y = Date.parse(String(b || ''));
    return isFinite(x) && isFinite(y) && Math.abs(x - y) < 60000;
  };
  const skip =
    list(r.added).length + list(r.removed).length > 0 || (!!h0 && (near(h0.at, r.at) || (!!shown && h0.note === shown)));
  const out: string[] = [];
  hist.slice(skip ? 1 : 0, (skip ? 1 : 0) + max).forEach((h) => {
    if (!h || !h.at) return;
    if (h.note === 'newYearRoster') out.push(`예전 ${stamp(h.at)}: ${ROSTER_WAIT_TEXT}`);
    else if (h.note === 'oldYearRoster') out.push(`예전 ${stamp(h.at)}: ${ROSTER_OLD_TEXT}`);
    else if (h.note === 'settingsUnreadable') out.push(`예전 ${stamp(h.at)}: ${SETTINGS_UNREADABLE_TEXT}`);
    else if (h.note === 'noSettingsFolder') out.push(`예전 ${stamp(h.at)}: ${NO_SETTINGS_FOLDER_TEXT}`);
    else out.push(`예전 ${stamp(h.at)}: 넣음 ${list(h.added).join(', ') || '없음'} / 뺌 ${list(h.removed).join(', ') || '없음'}`);
  });
  return out;
}

export type TaskKey = 'au' | 'folder' | 'graduates' | 'calendar' | 'duty' | 'roster' | 'center';
export const TASK_KEYS: TaskKey[] = ['au', 'folder', 'graduates', 'calendar', 'duty', 'roster', 'center'];

export interface ITaskSched {
  on: boolean;
  /** 0=일 … 6=토 */
  days: number[];
  /** 'HH:MM'(한국 시각) */
  time: string;
}

export interface ITaskMeta {
  key: TaskKey;
  icon: string;
  name: string;
  desc: string;
  /** 예약 실행이 있는 기능(관리센터는 누를 때만) */
  scheduled: boolean;
  def: ITaskSched;
}

const EVERY = [0, 1, 2, 3, 4, 5, 6];
export const TASK_META: ITaskMeta[] = [
  {
    key: 'au',
    icon: '🔑',
    name: '담임 비밀번호 권한 맞추기',
    desc: '반별 관리 단위의 학생·담임 권한을 지금 학생 명단에 맞춥니다. 학생 계정을 못 찾은 반은 빼기를 미루고, 한 번에 많이 빠지면 멈춥니다.',
    scheduled: true,
    def: { on: false, days: EVERY, time: '02:00' }
  },
  {
    key: 'folder',
    icon: '🔒',
    name: '관리자 기록 폴더 권한 맞추기',
    desc: "'00. 앱 설정/관리자 기록' 폴더를 관리자·간편 관리센터 담당자만 편집하게 맞춥니다(사이트 소유자가 없어도).",
    scheduled: true,
    def: { on: false, days: [1], time: '02:30' }
  },
  {
    key: 'graduates',
    icon: '🎓',
    name: '졸업생 계정 정리',
    desc: '관리자가 명단을 확인하고 승인한 졸업생 계정만 정한 날 로그인을 막고 라이선스를 회수한 뒤, 삭제 날짜에 지웁니다(지운 뒤 30일 안에는 되살릴 수 있음).',
    scheduled: true,
    def: { on: false, days: EVERY, time: '03:00' }
  },
  {
    key: 'calendar',
    icon: '📅',
    name: '학사력 파일 만들기',
    desc: "학사력 계정 일정을 바로 읽어(없으면 학사력 공개 일정 주소) 앱 설정 폴더의 '학사력.json'을 새로 만듭니다(예전 Power Automate 흐름 대신).",
    scheduled: true,
    def: { on: false, days: EVERY, time: '06:30' }
  },
  {
    key: 'duty',
    icon: '🧑‍🏫',
    name: '지도 당번 선생님 명단 맞추기',
    desc: "관리 › 지도 당번 선생님에서 정한 그룹·더한 분·뺀 분으로 명단을 다시 만들어, 지도별 당번표 엑셀 '선생님' 시트와 다를 때만 고쳐 씁니다. 짜 둔 당번표는 바꾸지 않고, 명단이 비면 쓰지 않습니다.",
    scheduled: true,
    def: { on: false, days: EVERY, time: '05:30' }
  },
  {
    key: 'roster',
    icon: '📋',
    name: '학생 명단 맞추기(학적변동)',
    desc: "학적변동 엑셀의 올해 시트를 읽어, 날짜가 지난 전입·편입·재입학 학생은 학생 통합 자료의 학생 시트에 넣고(학번·MS 계정도 적음, 동아리·비고는 비움) 전출·자퇴 학생은 그 줄을 지웁니다. 휴학 학생은 그대로 둡니다.",
    scheduled: true,
    def: { on: false, days: EVERY, time: '05:00' }
  },
  {
    key: 'center',
    icon: '🧰',
    name: '간편 관리센터 대신 실행',
    desc: '간편 관리센터 담당자가 Entra 관리자 역할 없이도 바꿀 수 있게 실행기가 대신 바꿉니다. 관리자 역할이 있는 계정·역할 그룹은 실행기가 막습니다.',
    scheduled: false,
    def: { on: false, days: [], time: '00:00' }
  }
];
export const metaOf = (k: TaskKey): ITaskMeta => TASK_META.filter((m) => m.key === k)[0];

export interface ITaskConfig {
  v: 1;
  features: { [k in TaskKey]: ITaskSched };
  /** 실행기가 바꿀 수 있는 학생 계정 주소 모양 */
  studentPattern: string;
  /** 학사력 공개 ICS 주소 */
  icsUrl?: string;
  /** 학사력 계정(관리 › 학사력 일정 넣기에서 정한 계정)과 일정 id: 실행기가 바로 읽음(공개 주소보다 먼저) */
  calMailbox?: string;
  calId?: string;
  /** 공유 링크로 정한 당번표(관리 › 파일·연결): 저장 때 앱이 찾아 둔 파일 id. 링크가 바뀌면 다시 저장해야 함 */
  dutyFiles?: { [kind: string]: IDutyFileRef };
  /** ⑦ 학생 통합 자료(학생 시트 이름 포함)·학적변동 엑셀: 저장 때 앱이 찾아 둔 파일 id */
  rosterFile?: IRosterFileRef;
  enrollFile?: IRosterFileRef;
  /** 관리자(메일, 소문자): 졸업생 명단을 믿는 기준 */
  admins: string[];
  /** 간편 관리센터 담당자(메일, 소문자) */
  managers: string[];
  /** 기본 관리자(메일, 소문자): 앱이 배포된 구성(feedbackEmail)에서 적는다. 실행기가 권한 명단 판 사슬의 출발점으로 쓴다(R2C-12) */
  defAdmin?: string;
  /** 실행기가 대신 바꾸지 않을 계정(메일, 관리자·담당자 말고 더: Azure 구독 소유자 등) */
  protect: string[];
  driveId: string;
  /** '관리자 기록' 폴더 id */
  adminFolderId: string;
  /** 앱 설정 폴더 id(학사력.json) */
  settingsFolderId: string;
  runbookVersion?: number;
  savedAt?: string;
  savedBy?: string;
}

export interface IDutyFileRef {
  link: string;
  driveId: string;
  itemId: string;
}

/** ⑦ 학생 명단·학적변동 엑셀(저장 때 앱이 찾아 둔 파일 id). link는 공유 링크(기본 경로면 빈 글) */
export interface IRosterFileRef {
  link: string;
  driveId: string;
  itemId: string;
  /** 학생 명단 시트 이름(학적변동 파일은 비움: 실행기가 그 학년도 시트를 고름) */
  sheet?: string;
}

/**
 * 실행기에 저장한 학생 명단·학적변동 파일과 지금 파일 견주기.
 * 링크·드라이브·파일 id·명단 시트 이름이 하나라도 다르면 실행기가 옛 파일(또는 없는 시트)을 고치게 되니 다시 저장해야 한다.
 */
export function rosterSig(roster?: Partial<IRosterFileRef>, enroll?: Partial<IRosterFileRef>): string {
  // 시트 이름은 공백까지 그대로 견준다(실행기가 그 이름 그대로 연다)
  const one = (r?: Partial<IRosterFileRef>): string => (r ? [r.link, r.driveId, r.itemId].map((x) => String(x || '').trim()).concat(String(r.sheet || '')).join('|') : '-');
  return `${one(roster)}#${one(enroll)}`;
}

const ID_RE = /^[A-Za-z0-9!_.-]+$/;
export function cleanFileRef(x: unknown, needSheet: boolean): IRosterFileRef | undefined {
  if (!x || typeof x !== 'object') return undefined;
  const v = x as Partial<IRosterFileRef>;
  const link = String(v.link || '').trim();
  const driveId = String(v.driveId || '');
  const itemId = String(v.itemId || '');
  // 시트 이름은 앞뒤 공백까지 그대로 둔다(실행기가 그 이름 그대로 열고, rosterSig도 그대로 견줌). 빈 이름인지만 공백을 빼고 본다
  const sheet = String(v.sheet || '');
  if ((link && !/^https:\/\/\S+$/.test(link)) || !ID_RE.test(driveId) || !ID_RE.test(itemId)) return undefined;
  if (!sheet.trim()) {
    if (needSheet) return undefined;
    return { link, driveId, itemId };
  }
  return { link, driveId, itemId, sheet };
}

/** 당번표 연결 다듬기(지도 키 → 링크·파일 id, 모양이 이상한 값은 버림) */
export function cleanDutyFiles(x: unknown): { [kind: string]: IDutyFileRef } | undefined {
  if (!x || typeof x !== 'object') return undefined;
  const out: { [kind: string]: IDutyFileRef } = {};
  Object.keys(x as object)
    .sort()
    .forEach((k) => {
      const v = (x as { [k: string]: Partial<IDutyFileRef> })[k];
      if (!/^[a-z]{2,20}$/.test(k) || !v) return;
      const link = String(v.link || '').trim();
      const driveId = String(v.driveId || '');
      const itemId = String(v.itemId || '');
      if (/^https:\/\/\S+$/.test(link) && /^[A-Za-z0-9!_.-]+$/.test(driveId) && /^[A-Za-z0-9!_.-]+$/.test(itemId)) out[k] = { link, driveId, itemId };
    });
  return Object.keys(out).length ? out : undefined;
}

/** 견주기용: 지도 키 → 링크(빈 링크 뺌) */
export function dutyLinkSig(x: { [kind: string]: string | { link?: string } | undefined } | undefined): string {
  if (!x) return '';
  return Object.keys(x)
    .sort()
    .map((k) => {
      const v = x[k];
      const l = (typeof v === 'string' ? v : v && v.link ? v.link : '').trim();
      return l ? `${k}=${l}` : '';
    })
    .filter(Boolean)
    .join('|');
}

export const DAY_NAMES = ['일', '월', '화', '수', '목', '금', '토'];
const DAY_EN = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const lower = (s?: unknown): string => String(s || '').trim().toLowerCase();
const st = (e: unknown): number | undefined => (e as { status?: number })?.status;
const defaultSleep = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));

export function cleanTime(t: unknown): string {
  const m = /^(\d{1,2}):(\d{2})$/.exec(String(t || '').trim());
  if (!m) return '';
  const h = Number(m[1]);
  const mi = Number(m[2]);
  if (h > 23 || mi > 59) return '';
  return `${String(h).padStart(2, '0')}:${String(mi).padStart(2, '0')}`;
}

export function cleanSched(x: unknown, def: ITaskSched): ITaskSched {
  const o = (x && typeof x === 'object' ? x : {}) as Partial<ITaskSched>;
  const days = Array.isArray(o.days) ? Array.from(new Set(o.days.map(Number).filter((d) => d >= 0 && d <= 6 && Math.floor(d) === d))).sort() : def.days.slice();
  return { on: o.on === true, days, time: cleanTime(o.time) || def.time };
}

const cleanMails = (xs: unknown): string[] =>
  Array.from(new Set((Array.isArray(xs) ? xs : []).map(lower).filter((m) => /^[^@\s]+@[^@\s]+$/.test(m)))).sort();

/** 권한 명단을 확인하기 전에는 관리자 기록 폴더에서 사람을 빼지 않는 첫 실행 프로그램 버전(R5F-1) */
export const ROLE_SAFE_RUNBOOK_VERSION = 22;

/** 저장된 값 다듬기(모르는 값은 기본값, 꺼짐) */
/**
 * 저장된 실행기 설정의 실행 프로그램이 지금 앱보다 예전 버전이면 알림 글(아니면 undefined).
 * 관리 첫 화면 맨 위 막대와 실행기 자동 작업 탭이 같은 글을 보인다(검토 5회차 F5, 6회차 G7).
 * 관리 첫 화면(onlyWhenOn 기본값)은 자동 작업이 하나라도 켜져 있을 때만, 실행기 탭(onlyWhenOn false)은 켜진 것이 없어도 보인다
 */
export function oldRunnerText(saved: ITaskConfig | undefined, current: number = GRAPH_RUNBOOK_VERSION, onlyWhenOn: boolean = true): string | undefined {
  if (!saved || !saved.features) return undefined;
  const keys = Object.keys(saved.features) as TaskKey[];
  if (onlyWhenOn && !keys.some((k) => !!saved.features[k] && saved.features[k].on)) return undefined;
  const v = saved.runbookVersion || 0;
  if (v >= current) return undefined;
  const roster = !!saved.features.roster && saved.features.roster.on;
  return (
    `실행기가 예전 버전입니다(${v ? `v${v}` : '버전 모름'}, 지금 앱은 v${current}). Azure 구독 소유자이면서 전역 관리자인 계정으로 ${
      onlyWhenOn ? '관리 › 실행기 자동 작업에서' : '위'
    } '자동 작업 다시 준비하기'를 누릅니다(누르면 저장까지 됩니다). 그 전에는 새 기능이 동작하지 않습니다.` +
    // v22보다 낮으면 '켜기/끄기·요일·시각 저장'이 막혀 있어(runnerSaveBlock) '끄고 저장'을 시키지 않는다(R9U-5).
    // v22 이상(통합 자료를 아는 실행 프로그램)은 켠 그대로 다시 준비하면 된다: 예전 '먼저 끄고 저장'은 v17 이전용 글이었고,
    // 따르면 다시 준비할 사람이 없을 때 학생 명단 맞추기가 꺼진 채 남는다(10회차 R10F-1)
    (roster
      ? v >= ROLE_SAFE_RUNBOOK_VERSION
        ? " 학생 명단 맞추기는 끄지 않아도 됩니다(켠 그대로 '자동 작업 다시 준비하기'를 누르면 새 실행 프로그램으로 바뀌고, 그 전에는 예전 실행 프로그램으로 그대로 돎)." +
          // R10X-12: 체크리스트 RUNNER_REPREPARE_NOTE와 같은 위험을 한마디로(예전 실행 프로그램이 정식 이름 전입생 줄을 하나 더 넣을 수 있음)
          (v < ROSTER_RUNBOOK_VERSION ? ' 예전 실행 프로그램은 정식 이름으로 적힌 전입생 줄을 하나 더 넣을 수 있으니 되도록 오늘 다시 준비해 주세요.' : '')
        : ' 다시 준비한 뒤 학생 명단 맞추기 설정(학생 파일·시트)을 확인합니다.'
      : '')
  );
}

/** 실행기 탭 학생 명단 맞추기 칸: 꺼져 있는데 학적변동 엑셀이 연결되어 있을 때(10회차 R10F-1: 배포 날 잠시 끄고 다시 켜지 않은 채 남지 않게) */
export const ROSTER_OFF_NOTE =
  "⚠ 학생 명단 맞추기가 꺼져 있습니다(학적변동 엑셀은 연결되어 있음). 꺼져 있으면 학적변동의 전입·전출이 학생 시트에 저절로 들어가지 않습니다. 일부러 끈 것이 아니면(예: 실행기 안내를 보고 잠시 끔) 켜고 '켜기/끄기·요일·시각 저장'을 눌러 주세요. 명단을 손으로 맞추려고 일부러 끈 학교면 아래 '일부러 끈 채로 씀'을 누르면 이 안내가 닫힙니다(실행기 설정을 다시 저장하면 다시 보임).";

/** ROSTER_OFF_NOTE를 닫는 단추 글(11회차 R11F-11) */
export const ROSTER_OFF_KEEP_BUTTON = '일부러 끈 채로 씀';

// 학교 설정(편의 기능 설정.json)에 '일부러 끈 채로 씀' 기록을 더한다. config.ts는 max-lines(2000)에 닿아 있어 여기서 넓힌다
declare module './config' {
  interface IAppSettings {
    /** 실행기 학생 명단 맞추기를 일부러 끈 채로 쓴다고 관리자가 눌러 둔 기록(그때 실행기 설정의 savedAt. 실행기를 다시 저장하면 안내가 다시 보임, 11회차 R11F-11) */
    rosterOffKept?: { savedAt: string; by: string; at: string };
  }
}

/**
 * ROSTER_OFF_NOTE를 보일지(11회차 R11F-11): 학생 명단 맞추기가 꺼져 있고 학적변동 엑셀이 연결되어 있을 때.
 * 관리자가 '일부러 끈 채로 씀'을 눌러 학교 설정에 적어 둔 그 실행기 저장(savedAt)이면 닫아 둔다. 실행기 설정을 다시 저장하면(그때 꺼 둔 것일 수 있어) 다시 보인다
 */
export function rosterOffNoteShown(o: { saved?: { savedAt?: string }; on: boolean; enrollLinked: boolean; kept?: { savedAt?: string } }): boolean {
  if (!o.saved || o.on || !o.enrollLinked) return false;
  return !(o.kept && o.kept.savedAt && o.kept.savedAt === o.saved.savedAt);
}

/** 학생 명단 맞추기 '지금 실행'·'많아도 반영하기'를 막는 글(검토 9회차 J3) */
export const ROSTER_OLD_RUNNER_TEXT =
  "실행기가 예전 버전이라 옛 학생 파일이나 지난 학년도 명단을 고치거나, 비고에 정식 이름을 적은 학생을 다른 학생으로 보고 줄을 더 넣을 수 있어 막았습니다. Azure 구독 소유자이면서 전역 관리자인 분이 먼저 '자동 작업 다시 준비하기'를 눌러 주세요.";

/**
 * 저장된 실행 프로그램이 학생 명단 맞추기를 아는 버전보다 낮으면 그 까닭(검토 9회차 J3).
 * 예전 실행기는 옛 학생 파일이나 지난 학년도 명단을 고칠 수 있어 손으로 돌리는 것도 막는다. 저장된 설정이 없으면 undefined.
 */
export function rosterRunBlock(saved: { runbookVersion?: number } | undefined): string | undefined {
  if (!saved) return undefined;
  return (saved.runbookVersion || 0) < ROSTER_RUNBOOK_VERSION ? ROSTER_OLD_RUNNER_TEXT : undefined;
}

/** 실행기도 예전 버전일 때 명단 막기 글 끝에 붙이는 말(R8U-2: 빨간 막대 하나로 순서를 한 번만 말함) */
const SAVE_BLOCK_OLD_TOO =
  " (실행기도 예전 버전이라, 명단을 확인한 뒤 '자동 작업 다시 준비하기'를 누르면 함께 새 버전으로 바뀝니다.)";

/**
 * '켜기/끄기·요일·시각 저장'을 막는 까닭(R6F-2). 이 저장은 실행기 설정의 관리자·담당자 명단을 지금 화면 명단으로 덮는다.
 * 권한 명단을 믿기 전에는 화면 명단이 기본 관리자 한 명뿐이고, 예전 실행 프로그램(v22 앞)은 그 명단대로 관리자 기록 폴더에서
 * 다른 관리자·담당자를 뺀다. 그래서 명단을 확인하고 '자동 작업 다시 준비하기'(새 실행 프로그램을 올리며 저장)로 안내한다. 막지 않으면 undefined
 *  - roles: 믿는가(true/false) 또는 권한 명단 읽기 상태(roleStatus().kind). 'error'(잠깐 읽지 못함)는 담당자·권한 화면처럼
 *    '앱을 다시 열어 주세요'로 안내한다(R8U-2). 명단을 믿지 못하는데 실행기도 예전 버전이면 이 글 하나로 순서를 말한다.
 */
export function runnerSaveBlock(saved: { runbookVersion?: number } | undefined, roles: boolean | string): string | undefined {
  if (!saved) return undefined;
  const v = saved.runbookVersion || 0;
  if (roles !== true && roles !== 'record') {
    if (roles === 'error')
      return (
        "권한 명단을 지금 읽지 못해 '켜기/끄기·요일·시각 저장'을 잠시 막았습니다(지금 저장하면 실행기에 관리자가 기본 관리자 한 분만 적힐 수 있음). 잠시 뒤 앱을 닫았다 다시 열어 주세요." +
        (v < GRAPH_RUNBOOK_VERSION ? " (실행기도 예전 버전입니다. 앱을 다시 열어 이 안내가 사라진 뒤 '자동 작업 다시 준비하기'를 눌러 주세요.)" : '')
      );
    return (
      "관리자·담당자 권한 명단을 아직 확인하지 않아(명단 옮기기 전이거나 권한 명단을 믿을 수 없음) 지금 저장하면 실행기에 관리자가 기본 관리자 한 분만 적혀, 다른 관리자·담당자가 관리자 기록 폴더에서 빠질 수 있습니다. 그래서 '켜기/끄기·요일·시각 저장'을 막았습니다. 먼저 기본 관리자가 ⚙️ 관리 › 담당자·권한에서 '명단 옮기기 확인'(믿을 수 없다고 나오면 명단을 확인한 뒤 '이 내용으로 다시 만들기' 또는 '이 명단으로 다시 만들기')을 누르고, 그다음 위 '자동 작업 다시 준비하기'를 눌러 주세요(누르면 저장까지 됩니다)." +
      (v < GRAPH_RUNBOOK_VERSION ? SAVE_BLOCK_OLD_TOO : '')
    );
  }
  if (v < ROLE_SAFE_RUNBOOK_VERSION)
    return `실행기가 예전 버전(${saved.runbookVersion ? `v${saved.runbookVersion}` : '버전 모름'})이라, 여기서 저장하면 실행기가 관리자 기록 폴더에서 관리자·담당자를 잘못 뺄 수 있어 '켜기/끄기·요일·시각 저장'을 막았습니다. Azure 구독 소유자이면서 전역 관리자인 계정으로 위 '자동 작업 다시 준비하기'를 눌러 주세요(누르면 저장까지 됩니다).`;
  return undefined;
}

/** 저장 단추 옆 줄: 막혔을 때(R8U-2: 명단 확인 단계를 건너뛰지 않게 위 막대의 순서를 따르라고만) */
export const RUNNER_SAVE_BLOCKED_LINE = '지금은 이 단추로 저장할 수 없습니다. 위 빨간 안내의 순서대로 해 주세요.';

export function cleanTaskConfig(x: unknown): ITaskConfig {
  const o = (x && typeof x === 'object' ? x : {}) as Partial<ITaskConfig>;
  const f = (o.features || {}) as { [k: string]: unknown };
  const features = {} as ITaskConfig['features'];
  TASK_META.forEach((m) => (features[m.key] = cleanSched(f[m.key], m.def)));
  return {
    v: 1,
    features,
    studentPattern: String(o.studentPattern || '').trim() || DEFAULT_STUDENT_PATTERN,
    icsUrl: /^https:\/\/\S+$/.test(String(o.icsUrl || '').trim()) ? String(o.icsUrl).trim() : undefined,
    calMailbox: /^[^@\s/]+@[^@\s/]+$/.test(String(o.calMailbox || '').trim()) ? String(o.calMailbox).trim().toLowerCase() : undefined,
    calId: /^[A-Za-z0-9_=+/-]+$/.test(String(o.calId || '')) ? String(o.calId) : undefined,
    dutyFiles: cleanDutyFiles(o.dutyFiles),
    rosterFile: cleanFileRef(o.rosterFile, true),
    enrollFile: cleanFileRef(o.enrollFile, false),
    admins: cleanMails(o.admins),
    managers: cleanMails(o.managers),
    defAdmin: cleanMails([o.defAdmin])[0],
    protect: cleanMails(o.protect),
    driveId: String(o.driveId || ''),
    adminFolderId: String(o.adminFolderId || ''),
    settingsFolderId: String(o.settingsFolderId || ''),
    runbookVersion: typeof o.runbookVersion === 'number' ? o.runbookVersion : undefined,
    savedAt: o.savedAt ? String(o.savedAt) : undefined,
    savedBy: o.savedBy ? String(o.savedBy) : undefined
  };
}

/**
 * 저장 전 확인할 것. prev는 지금 실행기에 저장된 설정(있으면).
 * 학생 명단 맞추기는 실행 프로그램이 v{ROSTER_RUNBOOK_VERSION}보다 낮으면 새로 켜기만 막는다. 이미 켜 둔 채(같은 실행 프로그램, v{ROLE_SAFE_RUNBOOK_VERSION} 이상)
 * 다른 기능의 요일·시각을 저장하는 것은 막지 않는다: 저장해도 실행 프로그램은 그대로라 학생 명단 맞추기 동작이 바뀌지 않고, 막으면 배포 날
 * 다른 저장을 하려고 학생 명단 맞추기를 끄게 되어 꺼진 채 남을 수 있다(10회차 R10F-1)
 */
export function taskConfigProblems(c: ITaskConfig, prev?: ITaskConfig): string[] {
  const e: string[] = [];
  if (!c.driveId || !c.adminFolderId || !c.settingsFolderId) e.push('앱 설정 폴더를 찾지 못했습니다.');
  if (!c.admins.length) e.push('관리자 메일이 없습니다(관리 › 관리자에서 확인).');
  // 앱(JavaScript)과 실행기(.NET)가 같은 뜻으로 읽는 모양만(16회차 R16C-6: 한쪽만 맞는 모양이면 앱과 실행기의 학생 판정이 갈림)
  const sp = studentPatternProblem(c.studentPattern);
  // 아예 읽히지 않는 정규식도 화면에 칸이 없고 파일에서만 바뀌므로 고칠 곳을 함께 알림(앞말은 예전 글 그대로)
  if (sp === '올바른 정규식이 아닙니다') e.push(`학생 계정 주소 모양이 올바른 정규식이 아닙니다. ${STUDENT_PATTERN_FIX}`);
  else if (sp) e.push(`학생 계정 주소 모양(studentPattern): ${sp}. ${STUDENT_PATTERN_FIX}`);
  TASK_META.forEach((m) => {
    const s = c.features[m.key];
    if (m.scheduled && s.on && !s.days.length) e.push(`${m.name}: 요일을 하나 이상 골라 주세요.`);
  });
  if (c.features.duty.on && (c.runbookVersion || 0) < DUTY_RUNBOOK_VERSION)
    e.push("지도 당번 선생님 명단 맞추기: 실행기에 올라간 실행 프로그램이 옛 버전입니다. 먼저 '자동 작업 다시 준비하기'를 눌러 주세요(그때 함께 저장됩니다).");
  const rv = c.runbookVersion || 0;
  const rosterKept =
    !!prev && !!prev.features && !!prev.features.roster && prev.features.roster.on && (prev.runbookVersion || 0) === rv && rv >= ROLE_SAFE_RUNBOOK_VERSION;
  if (c.features.roster.on && rv < ROSTER_RUNBOOK_VERSION && !rosterKept)
    e.push("학생 명단 맞추기: 실행기에 올라간 실행 프로그램이 옛 버전입니다. 먼저 '자동 작업 다시 준비하기'를 눌러 주세요(그때 함께 저장됩니다).");
  if (c.features.roster.on && (!c.rosterFile || !c.enrollFile)) e.push('학생 명단 맞추기: 학생 통합 자료나 학적변동 엑셀을 찾지 못했습니다(관리 › 파일·연결에서 확인).');
  if (c.features.calendar.on && !c.icsUrl && !c.calMailbox)
    e.push('학사력 파일 만들기: 학사력 계정(관리 › 학사력 일정 넣기)이나 학사력 공개 일정 주소(관리 › 파일·연결의 학교 학사력)가 없습니다.');
  return e;
}

/**
 * 저장·준비 직전에 설정 파일의 studentPattern을 다시 읽어 쓴다(R17U-3). studentPattern은 화면에 칸이 없어 관리자가 파일에서 고치므로,
 * 화면을 연 뒤 파일을 고치고 다시 눌러도 화면을 열 때 읽어 둔 옛 값으로 계속 막히지 않게 한다. 파일에서 지웠으면 기본값(앱 모양).
 * 파일을 읽지 못했거나 아직 없으면 화면이 들고 있는 값 그대로
 */
export async function withFileStudentPattern(base: ITaskConfig, readFile: () => Promise<unknown>): Promise<ITaskConfig> {
  let onFile: unknown;
  try {
    onFile = await readFile();
  } catch {
    return base;
  }
  if (!onFile || typeof onFile !== 'object') return base;
  return { ...base, studentPattern: cleanTaskConfig(onFile).studentPattern };
}

/** '월·수·금 02:00' 같은 글 */
export function schedText(s: ITaskSched): string {
  if (!s.days.length) return '요일 없음';
  const days = s.days.length === 7 ? '매일' : s.days.length === 5 && [1, 2, 3, 4, 5].every((d) => s.days.indexOf(d) >= 0) ? '평일' : s.days.map((d) => DAY_NAMES[d]).join('·');
  return `${days} ${s.time}`;
}

// ---------------------------------------------------------------- Azure 예약

export const scheduleName = (k: TaskKey): string => `rs-task-${k}`;
/** 예약 설명에 요일·시각을 넣어 두고 바뀌었는지 본다 */
export const scheduleSig = (s: ITaskSched): string => `rs:${s.days.join('')}@${s.time}`;

/** 처음 실행 시각: 지금부터 10분 뒤 이후의 그 시각(한국 시각, +09:00) */
export function firstStart(s: ITaskSched, now: Date): string {
  const kst = new Date(now.getTime() + 9 * 3600e3);
  const [h, mi] = s.time.split(':').map(Number);
  for (let add = 0; add < 9; add++) {
    const d = new Date(Date.UTC(kst.getUTCFullYear(), kst.getUTCMonth(), kst.getUTCDate() + add, h, mi));
    const utc = d.getTime() - 9 * 3600e3;
    if (utc >= now.getTime() + 10 * 60e3) {
      const y = d.getUTCFullYear();
      const mo = String(d.getUTCMonth() + 1).padStart(2, '0');
      const da = String(d.getUTCDate()).padStart(2, '0');
      return `${y}-${mo}-${da}T${s.time}:00+09:00`;
    }
  }
  throw new Error('시작 시각을 정하지 못했습니다.');
}

export function scheduleBody(k: TaskKey, s: ITaskSched, now: Date, timeZone: string): unknown {
  return {
    name: scheduleName(k),
    properties: {
      description: scheduleSig(s),
      startTime: firstStart(s, now),
      interval: 1,
      frequency: 'Week',
      timeZone,
      advancedSchedule: { weekDays: s.days.map((d) => DAY_EN[d]) }
    }
  };
}

export const arm = <T>(d: IRunnerDeps, method: string, url: string, body?: unknown, headers?: Record<string, string>, raw?: boolean): Promise<T> =>
  d.call<T>(method, url, body, headers, ['https://management.azure.com/user_impersonation'], raw);

export interface IJobSchedule {
  properties?: { jobScheduleId?: string; schedule?: { name?: string }; runbook?: { name?: string }; parameters?: { [k: string]: string } };
}
interface ISchedule {
  properties?: { description?: string; isEnabled?: boolean; nextRun?: string; frequency?: string };
}

export async function listJobSchedules(d: IRunnerDeps, c: IRunnerConfig): Promise<IJobSchedule[]> {
  const out: IJobSchedule[] = [];
  let url: string | undefined = `${armBase(c)}/jobSchedules?api-version=${AUTOMATION_API}`;
  for (let i = 0; url && i < 20; i++) {
    const r: { value?: IJobSchedule[]; nextLink?: string } = await arm(d, 'GET', url);
    (r.value || []).forEach((x) => out.push(x));
    url = r.nextLink;
  }
  return out;
}

export interface ISchedState {
  exists: boolean;
  enabled: boolean;
  sig?: string;
  nextRun?: string;
  linked: boolean;
}

/** 예약 상태(실행 권한만 있어도 읽을 수 있음) */
export async function readSchedules(d: IRunnerDeps, c: IRunnerConfig): Promise<{ [k: string]: ISchedState }> {
  const links = await listJobSchedules(d, c);
  const out: { [k: string]: ISchedState } = {};
  for (const m of TASK_META.filter((x) => x.scheduled)) {
    const linked = links.some((l) => l.properties && l.properties.schedule && l.properties.schedule.name === scheduleName(m.key) && l.properties.runbook && l.properties.runbook.name === GRAPH_RUNBOOK_NAME);
    try {
      const s = await arm<ISchedule>(d, 'GET', `${armBase(c)}/schedules/${scheduleName(m.key)}?api-version=${AUTOMATION_API}`);
      const p = s.properties || {};
      out[m.key] = { exists: true, enabled: p.isEnabled !== false, sig: p.description, nextRun: p.nextRun, linked };
    } catch (e) {
      if (st(e) !== 404) throw e;
      out[m.key] = { exists: false, enabled: false, linked };
    }
  }
  return out;
}

/**
 * 예약 맞추기: 켠 기능은 요일·시각이 바뀌었으면 새로 만들고(옛 연결은 지움) 켬, 끈 기능은 예약을 끔(지우지 않음).
 * 요일·시각은 Azure가 바꾸기를 받지 않아 지우고 다시 만든다.
 */
export async function syncSchedules(d: IRunnerDeps, c: IRunnerConfig, tc: ITaskConfig, rand?: () => number): Promise<string[]> {
  const now = d.now ? d.now() : new Date();
  const notes: string[] = [];
  const links = await listJobSchedules(d, c);
  const cur = await readSchedules(d, c);
  for (const m of TASK_META.filter((x) => x.scheduled)) {
    const s = tc.features[m.key];
    const name = scheduleName(m.key);
    const url = `${armBase(c)}/schedules/${name}?api-version=${AUTOMATION_API}`;
    const now0 = cur[m.key];
    if (!s.on || !s.days.length) {
      if (now0.exists && now0.enabled) await arm(d, 'PATCH', url, { properties: { isEnabled: false } });
      continue;
    }
    const mine = links.filter((l) => l.properties && l.properties.schedule && l.properties.schedule.name === name);
    if (!now0.exists || now0.sig !== scheduleSig(s)) {
      for (const l of mine) {
        const id = l.properties && l.properties.jobScheduleId;
        if (id) await arm(d, 'DELETE', `${armBase(c)}/jobSchedules/${id}?api-version=${AUTOMATION_API}`).catch(() => undefined);
      }
      if (now0.exists) await arm(d, 'DELETE', url).catch((e) => (st(e) === 404 ? undefined : Promise.reject(e)));
      try {
        await arm(d, 'PUT', url, scheduleBody(m.key, s, now, 'Asia/Seoul'));
      } catch (e) {
        if (st(e) !== 400) throw e;
        await arm(d, 'PUT', url, scheduleBody(m.key, s, now, 'Korea Standard Time'));
      }
      await linkSchedule(d, c, m.key, rand);
      notes.push(`${m.name}: ${schedText(s)}`);
      continue;
    }
    if (!now0.linked) await linkSchedule(d, c, m.key, rand);
    if (!now0.enabled) await arm(d, 'PATCH', url, { properties: { isEnabled: true } });
  }
  return notes;
}

async function linkSchedule(d: IRunnerDeps, c: IRunnerConfig, k: TaskKey, rand?: () => number): Promise<void> {
  await arm(d, 'PUT', `${armBase(c)}/jobSchedules/${newJobId(rand)}?api-version=${AUTOMATION_API}`, {
    properties: { schedule: { name: scheduleName(k) }, runbook: { name: GRAPH_RUNBOOK_NAME }, parameters: { Task: k, Scheduled: '1' } }
  });
}

/** 예전 앱 2.3.6(그때의 SharePoint 페이지)이 올리던 실행 프로그램 버전(R8F-2) */
export const OLD_PAGE_RUNBOOK_VERSION = 11;
/**
 * 이 앱이 마지막으로 실행기를 준비·저장한 기록(R8F-2). 이 파일이 생기기 전 버전(2.3.6, SharePoint 페이지에 둔 2.4.0 웹 파트)은 이 파일을 모르므로 건드리지 않는다.
 * '실행기 자동 작업.json'은 예전 페이지도 같은 이름으로 덮어써서, 둘을 견주어 예전 페이지가 실행기를 다시 준비·저장했는지 안다
 */
export const RUNNER_MARK_FILE = `${CENTER_FOLDER}/실행기 준비 기록.json`;
export interface IRunnerMark {
  /** 이 앱이 마지막으로 올린(준비한) 실행 프로그램 버전 */
  runbookVersion: number;
  /** 그때 저장한 '실행기 자동 작업.json'의 savedAt(이 앱이 저장한 것인지 알아보는 표) */
  savedAt?: string;
}
export function cleanRunnerMark(x: unknown): IRunnerMark | undefined {
  const o = (x && typeof x === 'object' ? x : {}) as Partial<IRunnerMark>;
  if (typeof o.runbookVersion !== 'number' || !(o.runbookVersion > 0)) return undefined;
  return { runbookVersion: o.runbookVersion, ...(typeof o.savedAt === 'string' && o.savedAt ? { savedAt: o.savedAt } : {}) };
}
/** 준비 기록을 적지 못했을 때 결과 글 끝에 붙이는 말(R9F-12) */
export const RUNNER_MARK_FAIL_LINE =
  "다만 이 앱의 '실행기 준비 기록'을 적지 못해, 다음에 열 때 빨간 실행기 막대('…저장한 것으로 보입니다')가 잘못 뜰 수 있습니다. 그러면 '켜기/끄기·요일·시각 저장'을 한 번 더 눌러 주세요.";

/** 저장한 설정으로 남길 기록: 준비할 때는 그 버전, 저장만 할 때는 앞 기록의 버전을 넘지 않게 */
export function runnerMarkOf(tc: ITaskConfig, prev?: IRunnerMark): IRunnerMark | undefined {
  const v = Math.max(tc.runbookVersion || 0, prev ? prev.runbookVersion : 0);
  return v > 0 ? { runbookVersion: v, ...(tc.savedAt ? { savedAt: tc.savedAt } : {}) } : undefined;
}

/** 숫자 뒤 '로/으로'(끝자리 0·3·6은 받침이 있어 '으로': 십·삼·육) */
export function roAfter(n: number): string {
  return /[036]$/.test(String(n)) ? '으로' : '로';
}

export interface IRunnerDowngrade {
  text: string;
  /**
   * version: 실행 프로그램이 내려감 → '자동 작업 다시 준비하기'.
   * save: 버전은 그대로이고 설정 저장만 다른 곳에서 함 → '켜기/끄기·요일·시각 저장'을 한 번 더(다시 준비하기도 됨, R9F-12)
   */
  kind: 'version' | 'save';
}

/** 막대의 할 일 문장을 상황에 맞게(R9U-5): 권한 명단을 아직 믿지 못하면 '명단 옮기기 확인'을 먼저, 학생 명단 맞추기가 켜져 있으면 다시 준비 뒤 확인 */
export interface IRunnerDowngradeCtx {
  /** roleStatus().kind 또는 믿는지(true/false). 'record'·true가 아니면 명단 확인이 먼저 */
  roles?: boolean | string;
  /** 학생 명단 맞추기가 켜져 있는가 */
  rosterOn?: boolean;
  /** 실행기 설정을 마지막으로 저장한 분(메일)을 '이름(메일)'로 바꿈(R10U-3, 모르면 메일 그대로) */
  whoOf?: (mail: string) => string;
}

/** 메일 → '이름(메일)'(명단에 이름이 있으면), 모르면 메일(R10U-3: 다른 막대처럼 이름을 먼저) */
export function personWho(people: { name?: string; email?: string }[], mail: string): string {
  const m = String(mail || '').trim().toLowerCase();
  const p = m ? people.find((x) => !!x && String(x.email || '').trim().toLowerCase() === m && !!String(x.name || '').trim()) : undefined;
  return p ? `${String(p.name).trim()}(${mail})` : mail;
}

/** 빨간 막대 끝 문장(R10U-3): 체크리스트 LEGACY_PAGE_NOTE도 같은 말 */
export const RUNNER_OLD_SCREEN_LINE =
  "SharePoint 페이지의 예전 웹 파트 같은 예전 화면에서는 실행기 화면을 열지 마세요. 거기서 '다시 준비하기'를 누르면 실행 프로그램이 다시 예전 버전으로 바뀝니다.";

/** 빨간 막대의 머리 글(체크리스트·README가 이 글로 막대를 가리킴) */
export const RUNNER_DOWNGRADE_HEAD = '이 화면보다 예전 버전(SharePoint 페이지의 예전 웹 파트나 예전 앱 창 등)에서 실행기를 다시 준비하거나 저장한 것으로 보입니다';

/**
 * 이 화면보다 예전 버전(그때의 SharePoint 페이지 2.3.6, 지금 SharePoint 페이지에 남은 2.4.0 웹 파트, 열어 둔 예전 창 등)이
 * 실행기를 다시 준비(실행 프로그램을 내림)하거나 설정을 저장했는지 알아본다(R8F-2, 9회차 R9F-9: 버전 숫자를 박지 않음).
 * saved: '실행기 자동 작업.json', mark: 이 앱의 준비 기록, published: Azure에 올라가 있는 실행 프로그램 버전(읽지 못하면 undefined, 없으면 0),
 * defAdmin: 이 앱이 실행기에 적는 기본 관리자(2.3.6은 이 값을 지운다). 알아낸 것이 없으면 undefined
 */
export function runnerDowngrade(
  saved: ITaskConfig | undefined,
  mark: IRunnerMark | undefined,
  published?: number,
  defAdmin?: string,
  current: number = GRAPH_RUNBOOK_VERSION,
  ctx: IRunnerDowngradeCtx = {}
): IRunnerDowngrade | undefined {
  const sv = saved ? saved.runbookVersion || 0 : 0;
  const want = Math.max(mark ? mark.runbookVersion : 0, sv);
  let why = '';
  let low = 0;
  let kind: IRunnerDowngrade['kind'] = 'version';
  if (published && published < want && published < current) {
    // 'v21로, … 보다 낮습니다'처럼 끊긴 글 대신 한 문장으로(11회차 R11U-17)
    why = `Azure에 올라가 있는 실행 프로그램(v${published})이 ${mark && mark.runbookVersion >= want ? '이 앱이 마지막으로 준비한' : '저장된 설정의'} v${want}보다 낮습니다`;
    low = published;
  } else if (saved && mark && sv < mark.runbookVersion) {
    why = sv
      ? `실행기 설정의 실행 프로그램(v${sv})이 이 앱이 마지막으로 준비한 v${mark.runbookVersion}보다 낮습니다`
      : `실행기 설정에 실행 프로그램 버전이 적혀 있지 않습니다(이 앱이 마지막으로 준비한 것은 v${mark.runbookVersion})`;
    low = sv;
  } else if (saved && mark && mark.savedAt && saved.savedAt !== mark.savedAt) {
    why = '이 앱이 마지막으로 저장한 뒤에 다른 곳에서 실행기 설정을 다시 저장했습니다';
    kind = 'save';
  } else if (saved && !mark && sv > OLD_PAGE_RUNBOOK_VERSION && !saved.defAdmin && !!defAdmin) {
    why = '실행기 설정에 이 앱이 적는 기본 관리자가 빠져 있습니다';
    kind = 'save';
  } else return undefined;
  const who = saved && saved.savedBy ? ` 실행기 설정을 마지막으로 저장한 분: ${ctx.whoOf ? ctx.whoOf(saved.savedBy) : saved.savedBy}.` : '';
  const risk =
    low && low < ROLE_SAFE_RUNBOOK_VERSION
      ? ' 예전 실행 프로그램은 관리자 기록 폴더에서 예전 설정 명단에 없는 관리자·담당자를 빼고, 새 버전의 보호 장치(권한 명단 확인, 학적 학년도·옛 학생 파일 막기 등)가 없습니다.'
      : kind === 'version'
        ? ' 예전 실행 프로그램에는 이 화면의 새 기능·보호 장치가 없습니다.'
        : ' 예전 버전은 관리자 명단·학생 파일을 예전 방식으로 실행기에 적을 수 있습니다.';
  const rolesFirst = ctx.roles !== undefined && ctx.roles !== true && ctx.roles !== 'record';
  const owner = 'Azure 구독 소유자이면서 전역 관리자인 계정으로 이 앱의 ⚙️ 관리 › 실행기 자동 작업에서';
  let todo: string;
  if (rolesFirst)
    todo =
      ctx.roles === 'error'
        ? ` 권한 명단을 지금 읽지 못했습니다. 잠시 뒤 앱을 닫았다 다시 열어, 권한 명단을 읽은 뒤 ${owner} '자동 작업 다시 준비하기'를 눌러 주세요(누르면 저장까지 됩니다).`
        : ` 먼저 기본 관리자가 ⚙️ 관리 › 담당자·권한에서 '명단 옮기기 확인'(믿을 수 없다고 나오면 명단을 확인한 뒤 '이 내용으로 다시 만들기' 또는 '이 명단으로 다시 만들기')을 누르고, 그다음 ${owner} '자동 작업 다시 준비하기'를 눌러 주세요(누르면 저장까지 됩니다).`;
  else if (kind === 'save')
    todo = ` ${owner} 설정을 확인하고 '켜기/끄기·요일·시각 저장'을 한 번 더 눌러 주세요('자동 작업 다시 준비하기'를 눌러도 됩니다).`;
  else todo = ` ${owner} '자동 작업 다시 준비하기'를 눌러 주세요(누르면 저장까지 됩니다).`;
  const roster = ctx.rosterOn && kind === 'version' ? ' 다시 준비한 뒤 학생 명단 맞추기 설정(학생 파일·시트)을 확인해 주세요.' : '';
  // 할 일을 머리·까닭 바로 뒤에, 저장한 분·위험은 그 뒤에(R10U-3: 할 일 문장이 중간에 묻히지 않게)
  return {
    kind,
    text: `${RUNNER_DOWNGRADE_HEAD}: ${why}.` + todo + roster + who + risk + ` ${RUNNER_OLD_SCREEN_LINE}`
  };
}

/** runnerDowngrade의 글만(관리 첫 화면·안내에서 씀) */
export function runnerDowngradeText(
  saved: ITaskConfig | undefined,
  mark: IRunnerMark | undefined,
  published?: number,
  defAdmin?: string,
  current: number = GRAPH_RUNBOOK_VERSION,
  ctx: IRunnerDowngradeCtx = {}
): string | undefined {
  const r = runnerDowngrade(saved, mark, published, defAdmin, current, ctx);
  return r ? r.text : undefined;
}

// ---------------------------------------------------------------- 설정(구독 소유자 + 전역 관리자, 한 번)

export async function writeTaskVariable(d: IRunnerDeps, c: IRunnerConfig, tc: ITaskConfig): Promise<void> {
  const v = { ...tc };
  delete v.savedAt;
  delete v.savedBy;
  await arm(d, 'PUT', `${armBase(c)}/variables/${TASK_VARIABLE}?api-version=${AUTOMATION_API}`, {
    name: TASK_VARIABLE,
    properties: { value: JSON.stringify(JSON.stringify(v)), isEncrypted: false, description: '대진고 편의 기능: 실행기 자동 작업 켜기/끄기·요일·시각·관리자' }
  });
}

/** 실행기에 저장된 값(구독 소유자·기여자만 읽힘). 없으면 undefined */
export async function readTaskVariable(d: IRunnerDeps, c: IRunnerConfig): Promise<ITaskConfig | undefined> {
  try {
    const r = await arm<{ properties?: { value?: string } }>(d, 'GET', `${armBase(c)}/variables/${TASK_VARIABLE}?api-version=${AUTOMATION_API}`);
    let v: unknown = r.properties && r.properties.value;
    for (let i = 0; i < 2 && typeof v === 'string'; i++) v = JSON.parse(v as string);
    return v ? cleanTaskConfig(v) : undefined;
  } catch (e) {
    if (st(e) === 404) return undefined;
    throw e;
  }
}

/** 올라가 있는 자동 작업 runbook 버전(없으면 0) */
export async function graphRunbookVersion(d: IRunnerDeps, c: IRunnerConfig): Promise<number> {
  try {
    const buf = await arm<ArrayBuffer | string>(d, 'GET', `${armBase(c)}/runbooks/${GRAPH_RUNBOOK_NAME}/content?api-version=${AUTOMATION_API}`, undefined, undefined, true);
    const m = /RS_RUNBOOK_VERSION=(\d+)/.exec(bufText(buf));
    return m ? Number(m[1]) : 0;
  } catch (e) {
    if (st(e) === 404) return 0;
    throw e;
  }
}

export async function ensureGraphRunbook(d: IRunnerDeps, c: IRunnerConfig): Promise<void> {
  const sleep = d.sleep || defaultSleep;
  if ((await graphRunbookVersion(d, c)) === GRAPH_RUNBOOK_VERSION) return;
  const rb = `${armBase(c)}/runbooks/${GRAPH_RUNBOOK_NAME}`;
  await arm(d, 'PUT', `${rb}?api-version=${AUTOMATION_API}`, {
    location: c.location,
    properties: { runbookType: 'PowerShell', logVerbose: false, logProgress: false, draft: {}, description: `report-sorter runner tasks v${GRAPH_RUNBOOK_VERSION}` }
  });
  const script = graphRunbookScript();
  const body = typeof Blob !== 'undefined' ? new Blob([script], { type: 'text/powershell' }) : script;
  await arm(d, 'PUT', `${rb}/draft/content?api-version=${AUTOMATION_API}`, body, { 'Content-Type': 'text/powershell' });
  let lastErr: unknown;
  for (let i = 0; i < 6; i++) {
    await sleep(i ? 5000 : 2000);
    try {
      await arm(d, 'POST', `${rb}/publish?api-version=${AUTOMATION_API}`);
    } catch (e) {
      lastErr = e;
      continue;
    }
    for (let j = 0; j < 12; j++) {
      await sleep(5000);
      if ((await graphRunbookVersion(d, c)) === GRAPH_RUNBOOK_VERSION) return;
    }
  }
  throw lastErr || new Error('자동 작업 실행 프로그램을 게시하지 못했습니다. 잠시 뒤 다시 눌러 주세요.');
}

interface IAppRole {
  id: string;
  value?: string;
  allowedMemberTypes?: string[];
}
interface ISpFull {
  id: string;
  appId?: string;
  appRoles?: IAppRole[];
}

const setup = <T>(d: IRunnerDeps, method: string, path: string, body?: unknown): Promise<T> => d.call<T>(method, path, body, undefined, TASK_SETUP_SCOPES);

/** 관리 ID에 Graph·SharePoint 앱 권한 주기. 새로 준 권한 이름 */
export async function ensureTaskPermissions(d: IRunnerDeps, principalId: string): Promise<string[]> {
  const sleep = d.sleep || defaultSleep;
  let has: { value?: { appRoleId: string; resourceId: string }[] } | undefined;
  for (let i = 0; i < 12; i++) {
    try {
      has = await setup(d, 'GET', `/servicePrincipals/${principalId}/appRoleAssignments?$top=999`);
      break;
    } catch (e) {
      if (st(e) !== 404 || i === 11) throw e;
      await sleep(5000);
    }
  }
  const cur = (has && has.value) || [];
  const added: string[] = [];
  for (const [appId, roles] of [
    [GRAPH_APP_ID, GRAPH_APP_ROLES],
    [SPO_APP_ID, SPO_APP_ROLES]
  ] as [string, string[]][]) {
    const r = await setup<{ value?: ISpFull[] }>(d, 'GET', `/servicePrincipals?$filter=appId eq '${appId}'&$select=id,appId,appRoles`);
    const sp = r.value && r.value[0];
    if (!sp) throw new Error(appId === GRAPH_APP_ID ? '학교 테넌트에서 Microsoft Graph 앱을 찾지 못했습니다.' : '학교 테넌트에서 SharePoint Online 앱을 찾지 못했습니다.');
    for (const name of roles) {
      const role = (sp.appRoles || []).filter((x) => x.value === name && (!x.allowedMemberTypes || x.allowedMemberTypes.indexOf('Application') >= 0))[0];
      if (!role) throw new Error(`앱 권한 '${name}'을(를) 찾지 못했습니다.`);
      if (cur.some((a) => a.appRoleId === role.id && a.resourceId === sp.id)) continue;
      for (let i = 0; ; i++) {
        try {
          await setup(d, 'POST', `/servicePrincipals/${principalId}/appRoleAssignments`, { principalId, resourceId: sp.id, appRoleId: role.id });
          break;
        } catch (e) {
          const m = String((e as Error).message || '');
          if (/already exists|conflict/i.test(m)) break;
          if (i >= 11 || (st(e) !== 400 && st(e) !== 404)) throw e;
          await sleep(5000);
        }
      }
      added.push(name);
    }
  }
  return added;
}

/** 앱 설정 폴더가 있는 사이트 하나에만 실행기 권한(전체 제어) 주기 */
export async function ensureSiteGrant(d: IRunnerDeps, driveId: string, principalId: string): Promise<'added' | 'had'> {
  const drive = await setup<{ sharePointIds?: { siteId?: string }; parentReference?: { siteId?: string } }>(d, 'GET', `/drives/${driveId}?$select=sharePointIds,parentReference`);
  const raw = (drive.sharePointIds && drive.sharePointIds.siteId) || (drive.parentReference && drive.parentReference.siteId) || '';
  if (!raw) throw new Error('앱 설정 폴더가 있는 사이트를 찾지 못했습니다.');
  const siteId = encodeURIComponent(raw);
  const sp = await setup<{ appId?: string; displayName?: string }>(d, 'GET', `/servicePrincipals/${principalId}?$select=appId,displayName`);
  if (!sp.appId) throw new Error('실행기(관리 ID)를 찾지 못했습니다.');
  const cur = await setup<{ value?: { id: string; roles?: string[]; grantedToIdentitiesV2?: { application?: { id?: string } }[]; grantedToIdentities?: { application?: { id?: string } }[] }[] }>(
    d,
    'GET',
    `/sites/${siteId}/permissions`
  );
  const mine = (cur.value || []).filter((p) =>
    (p.grantedToIdentitiesV2 || p.grantedToIdentities || []).some((g) => g.application && lower(g.application.id) === lower(sp.appId))
  );
  if (mine.some((p) => (p.roles || []).indexOf('fullcontrol') >= 0)) return 'had';
  if (mine.length) {
    await setup(d, 'PATCH', `/sites/${siteId}/permissions/${mine[0].id}`, { roles: ['fullcontrol'] });
    return 'added';
  }
  await setup(d, 'POST', `/sites/${siteId}/permissions`, { roles: ['fullcontrol'], grantedToIdentities: [{ application: { id: sp.appId, displayName: sp.displayName || 'rs-mail-runner' } }] });
  return 'added';
}

// ---------------------------------------------------------------- 작업 실행·결과

export interface ITaskOut {
  ok: boolean;
  stage?: string;
  error?: string;
  [k: string]: unknown;
}

const b64 = (s: string): string => btoa(encodeURIComponent(s).replace(/%([0-9A-F]{2})/g, (_, h: string) => String.fromCharCode(parseInt(h, 16))));

export async function startTaskJob(d: IRunnerDeps, c: IRunnerConfig, task: TaskKey | 'check', input?: unknown, rand?: () => number): Promise<string> {
  const jobId = newJobId(rand);
  const parameters: { [k: string]: string } = { Task: task, Scheduled: '0' };
  if (input !== undefined) parameters.InputB64 = b64(JSON.stringify(input));
  await arm(d, 'PUT', `${armBase(c)}/jobs/${jobId}?api-version=${AUTOMATION_API}`, { properties: { runbook: { name: GRAPH_RUNBOOK_NAME }, parameters } });
  return jobId;
}

/** 출력에서 마지막 'RS_GRAPH:{…}' 줄 */
export function parseTaskOutput(text: string): ITaskOut | undefined {
  const lines = String(text || '').split(/\r?\n/);
  for (let i = lines.length - 1; i >= 0; i--) {
    const at = lines[i].indexOf('RS_GRAPH:');
    if (at < 0) continue;
    try {
      const j = JSON.parse(lines[i].slice(at + 'RS_GRAPH:'.length));
      return j && typeof j === 'object' ? ({ ...j, ok: !!j.ok } as ITaskOut) : undefined;
    } catch {
      return undefined;
    }
  }
  return undefined;
}

/**
 * 작업이 끝날 때까지 기다려 결과를 돌려준다. 마감까지 안 끝나면 undefined(작업은 Azure에서 계속 돎).
 */
export async function waitTaskJob(d: IRunnerDeps, c: IRunnerConfig, jobId: string, opts: { waitMs: number; every?: number; onTick?: (status: string, ms: number) => void }): Promise<ITaskOut | undefined> {
  const sleep = d.sleep || defaultSleep;
  const now = (): number => (d.now ? d.now() : new Date()).getTime();
  const start = now();
  let hard = 0;
  for (;;) {
    let status = '';
    try {
      const j = await arm<{ properties?: { status?: string; exception?: string } }>(d, 'GET', `${armBase(c)}/jobs/${jobId}?api-version=${AUTOMATION_API}`);
      hard = 0;
      status = String((j.properties && j.properties.status) || '');
      if (/^(Completed|Failed|Stopped|Suspended)$/.test(status)) {
        for (let t = 0; t < 4; t++) {
          if (t) await sleep(3000);
          try {
            const buf = await arm<ArrayBuffer | string>(d, 'GET', `${armBase(c)}/jobs/${jobId}/output?api-version=${AUTOMATION_API}`, undefined, undefined, true);
            const out = parseTaskOutput(bufText(buf));
            if (out) return out;
          } catch {
            // 다시
          }
        }
        const ex = j.properties && j.properties.exception;
        return { ok: false, stage: 'job', error: `작업이 '${status}' 상태로 끝나 결과를 읽지 못했습니다${ex ? `(${String(ex).slice(0, 200)})` : ''}.` };
      }
    } catch (e) {
      const s = st(e);
      if (s === 401 || s === 403 || s === 404) {
        hard++;
        if (hard >= 3) throw e;
      }
    }
    if (opts.onTick) opts.onTick(status, now() - start);
    if (now() - start >= opts.waitMs) return undefined;
    await sleep(opts.every || 5000);
  }
}

/** 실행기 결과 글(영어 까닭 → 한국어) */
export function taskErrorText(e?: string): string {
  const m = String(e || '');
  if (!m) return '';
  if (/feature off/.test(m)) return '이 기능이 꺼져 있습니다(관리 › 실행기 자동 작업에서 켜기).';
  if (/^config/.test(m)) return "실행기 설정 값을 읽지 못했습니다. 관리 › 실행기 자동 작업 › ② 예약 자동 작업의 '자동 작업 다시 준비하기'를 눌러 주세요.";
  if (/want file missing/.test(m)) return "담임 비밀번호 권한 목표 파일이 없습니다. 관리 화면을 한 번 열면 앱이 만듭니다.";
  if (/not an admin or manager|not an admin/.test(m)) return "목표·명단 파일을 관리자(담당자)가 아닌 분이 마지막으로 고쳐 실행하지 않았습니다. 관리 화면에서 다시 저장해 주세요(담임 비밀번호 권한은 '명단으로 목표 다시 쓰기').";
  if (/over the limit|too many accounts/.test(m)) return '졸업생 정리 명단이 너무 많습니다(진행 중 600명까지).';
  if (/calendar read/.test(m))
    return `학사력 계정 일정을 읽지 못했습니다. 방금 다시 준비했다면 권한이 퍼지는 데 길면 1시간 걸리니 그 뒤 '지금 실행'을 다시 해 보세요. 아직이라면 이 버전에서 실행기 권한(Calendars.Read)이 늘었으니 ⏰ 예약 자동 작업의 '자동 작업 다시 준비하기'를 눌러 주세요(구독 소유자·전역 관리자). 학사력 일정이 다른 계정에서 공유받은 일정이면 학사력 계정 자신의 일정을 골라 주세요. (${m.slice(0, 120)})`;
  if (/no calendar account/.test(m)) return '학사력 계정이 정해지지 않았습니다(관리 › 학사력 일정 넣기).';
  if (/calendar has no events/.test(m)) return '학사력에 일정이 하나도 없어 예전 파일을 그대로 두었습니다.';
  if (/no ics url/.test(m)) return "학사력 계정·공개 일정 주소가 없거나, 실행 프로그램이 옛 버전입니다. ② 예약 자동 작업의 '자동 작업 다시 준비하기'를 눌러 주세요.";
  if (/ics fetch/.test(m)) return `학사력 공개 일정 주소를 읽지 못했습니다(${m.slice(0, 120)}).`;
  if (/not a calendar/.test(m)) return '학사력 공개 일정 주소의 내용이 일정(ICS)이 아닙니다.';
  if (/unknown task/.test(m)) return "실행기에 올라간 실행 프로그램이 옛 버전이라 이 기능을 모릅니다. ② 예약 자동 작업의 '자동 작업 다시 준비하기'를 눌러 주세요(구독 소유자·전역 관리자).";
  if (/^no roster file/.test(m)) return "학생 통합 자료가 실행기에 저장되어 있지 않습니다. 관리 › 실행기 자동 작업에서 '저장'을 다시 눌러 주세요.";
  if (/^legacy roster file/.test(m)) return "실행기에 통합 자료로 바꾸기 전의 옛 학생 파일이 저장되어 있어 아무것도 고치지 않았습니다(옛 파일은 읽지도 쓰지도 않음). 관리 › 실행기 자동 작업에서 '자동 작업 다시 준비하기'로 새 학생 통합 자료를 다시 저장해 주세요.";
  if (/^no enroll file/.test(m)) return "학적변동 엑셀이 실행기에 저장되어 있지 않습니다. 관리 › 실행기 자동 작업에서 '저장'을 다시 눌러 주세요.";
  if (/^no roster sheet/.test(m)) return "학생 통합 자료에 '학생' 시트가 없습니다(시트 이름이 바뀌었으면 관리 › 실행기 자동 작업에서 다시 저장).";
  if (/^roster sheet protected/.test(m)) return "학생 통합 자료 '학생' 시트 보호에 암호가 걸려 있어 풀지 못해 바꾸지 않았습니다. 엑셀에서 암호 없이 보호를 다시 걸거나 보호를 풀어 주세요.";
  if (/^no roster header/.test(m)) return "학생 통합 자료 '학생' 시트에서 '학년·반·번호·이름' 머리글을 찾지 못해 바꾸지 않았습니다.";
  if (/^no enroll (header|sheet)/.test(m)) return "학적변동 시트에서 '구분·학번·성명' 머리글을 찾지 못해 바꾸지 않았습니다.";
  if (/EditModeCannotAcquireLock|resourceLocked|: 423/.test(m)) return '누가 엑셀을 고치는 중이라 쓰지 못했습니다. 다음 실행 때 다시 합니다.';
  if (/^no settings folder/.test(m)) return NO_SETTINGS_FOLDER_TEXT;
  if (/^settings unreadable/.test(m)) return "앱 설정 파일('편의 기능 설정.json')을 읽지 못해 명단 학년도를 알 수 없어 학생 명단을 맞추지 않았습니다(아무것도 고치지 않음). 다음 실행 때 다시 합니다.";
  if (/no settings file/.test(m)) return "앱 설정 파일('편의 기능 설정.json')을 읽지 못했습니다.";
  if (/Forbidden|403|Authorization_RequestDenied|accessDenied/i.test(m)) return `실행기 권한이 아직 퍼지지 않았거나 없습니다. 길면 1시간 뒤 다시 해 보고, 그래도 안 되면 ⏰ 예약 자동 작업의 '자동 작업 다시 준비하기'를 눌러 주세요. (${m.slice(0, 120)})`;
  return m.slice(0, 300);
}

/** ⑥ 지도 당번: 지도 하나의 실패 까닭(runbook 영어 → 한국어) */
export function dutyErrorText(e?: string): string {
  const m = String(e || '');
  const g = /^group not found: (.*)$/.exec(m);
  if (g) return `그룹(${g[1]})을 찾지 못해 바꾸지 않았습니다. 관리 › 지도 당번 선생님에서 그룹을 확인해 주세요.`;
  if (/^group without mail/.test(m)) return '주소가 없는 그룹이 들어 있어 바꾸지 않았습니다. 관리 › 지도 당번 선생님에서 그룹을 다시 골라 주세요.';
  const s = /^same file: (\w+)/.exec(m);
  if (s) return '다른 지도와 같은 엑셀 파일로 정해져 있어 바꾸지 않았습니다. 관리 › 파일·연결에서 지도마다 다른 파일을 골라 주세요.';
  if (/^link changed/.test(m)) return "당번표 공유 링크가 실행기에 저장된 것과 달라 바꾸지 않았습니다. 관리 › 실행기 자동 작업에서 '저장'을 다시 눌러 주세요(학교 Azure 구독 소유자).";
  if (/^no sheet/.test(m)) return "당번표에 '선생님' 시트가 없어 바꾸지 않았습니다.";
  if (/^no header/.test(m)) return "당번표 '선생님' 시트 첫 칸(A1)이 '이름'이 아니라 바꾸지 않았습니다. 머리글 줄을 되살려 주세요.";
  if (/^user read/.test(m)) return '더한 선생님 계정을 읽지 못해 이번에는 바꾸지 않았습니다. 다음 실행 때 다시 합니다.';
  if (/^(read|write) sheet: 423|EditModeCannotAcquireLock|resourceLocked/i.test(m)) return '누가 엑셀을 고치는 중이라 쓰지 못했습니다. 다음 실행 때 다시 합니다.';
  if (/Forbidden|403|accessDenied/i.test(m)) return "실행기가 이 당번표에 쓸 권한이 없습니다. 앱 설정 사이트 밖의 파일이면 앱 설정 폴더로 옮겨 주세요. 방금 '자동 작업 다시 준비하기'를 했다면 약 1시간 뒤 다시 해 보세요.";
  return "알 수 없는 까닭으로 바꾸지 않았습니다. '지금 실행'으로 다시 해 보세요.";
}

// ---------------------------------------------------------------- ⑤ 간편 관리센터 대신 실행

export interface ICenterOp {
  m: string;
  p: string;
  b?: unknown;
  /** 계정 만들기(POST /users): 관리자가 확인한 '아직 쓰는 계정이 없는 새 도메인'(실행기 Upn-Guard가 이 도메인만 허용, R2C-21) */
  nd?: string;
}

/**
 * 앱 안에서만 쓰는 머리글: 관리자가 확인한 새 도메인(아직 그 도메인을 쓰는 계정이 없음)으로 계정을 만든다.
 * 실행기로 보낼 때는 요청의 nd로 옮기고, 내 로그인으로 Graph에 보낼 때는 빼고 보낸다(withoutAppHeaders)
 */
export const NEW_DOMAIN_HEADER = 'x-rs-new-domain';

/** 머리글에서 앱 안에서만 쓰는 것을 뺀다(빈 머리글이면 undefined) */
export function withoutAppHeaders(h?: Record<string, string>): Record<string, string> | undefined {
  if (!h) return h;
  const out: Record<string, string> = {};
  let n = 0;
  Object.keys(h).forEach((k) => {
    if (k.toLowerCase() === NEW_DOMAIN_HEADER) return;
    out[k] = h[k];
    n++;
  });
  return n ? out : undefined;
}

/** 머리글의 새 도메인 확인 값 */
function newDomainOf(h?: Record<string, string>): string {
  if (!h) return '';
  const k = Object.keys(h).filter((x) => x.toLowerCase() === NEW_DOMAIN_HEADER)[0];
  return k ? String(h[k] || '').trim().toLowerCase() : '';
}
export interface ICenterOpResult {
  i: number;
  s: number;
  b?: unknown;
  e?: string;
}

/** 요청 묶음을 작업 크기에 맞게 나눈다(개수·크기) */
export function splitCenterOps(ops: ICenterOp[], maxOps: number = CENTER_OPS_PER_JOB, maxBytes: number = CENTER_BYTES_PER_JOB): number[][] {
  const out: number[][] = [];
  let cur: number[] = [];
  let bytes = 0;
  ops.forEach((o, i) => {
    const n = JSON.stringify(o).length * 4;
    if (cur.length && (cur.length >= maxOps || bytes + n > maxBytes)) {
      out.push(cur);
      cur = [];
      bytes = 0;
    }
    cur.push(i);
    bytes += n;
  });
  if (cur.length) out.push(cur);
  return out;
}

/** Graph 경로를 실행기가 받는 모양으로('/v1.0' 앞부분·주소 빼기). 실행기가 못 받는 모양이면 undefined */
export function centerPath(path: string): string | undefined {
  let p = String(path || '');
  p = p.replace(/^https:\/\/graph\.microsoft\.com\/v1\.0/i, '');
  if (!/^\//.test(p) || /^https?:/i.test(p)) return undefined;
  return p;
}

type AnyCall = <T>(method: string, path: string, body?: unknown, headers?: Record<string, string>, scopes?: string[]) => Promise<T>;

export interface IRunnerCenterOpts {
  /** 요청을 모으는 시간 */
  gatherMs?: number;
  /** 작업 하나 실행(결과는 ops 순서 번호 i) */
  run: (ops: ICenterOp[]) => Promise<ICenterOpResult[]>;
  /** 실행기 결과를 받지 못했을 때 오류 */
  makeError: (status: number, message: string) => Error;
  setTimer?: (fn: () => void, ms: number) => unknown;
}

/**
 * 간편 관리센터용 호출: 읽기(GET)는 내 로그인으로 그대로, 바꾸기는 잠깐 모아 실행기 작업 하나로 보낸다.
 * 실행기가 거절한 요청은 403(까닭은 '실행기가 막음: …')으로 돌려줘 기존 오류 처리를 그대로 쓴다.
 */
export function runnerCenterCall(base: AnyCall, o: IRunnerCenterOpts): AnyCall {
  let queue: { op: ICenterOp; ok: (v: unknown) => void; no: (e: unknown) => void }[] = [];
  let timer = false;
  const setT = o.setTimer || ((fn: () => void, ms: number) => setTimeout(fn, ms));
  const flush = async (): Promise<void> => {
    timer = false;
    const batch = queue;
    queue = [];
    if (!batch.length) return;
    let parts: number[][];
    try {
      parts = splitCenterOps(batch.map((x) => x.op));
    } catch (e) {
      batch.forEach((x) => x.no(e));
      return;
    }
    for (const idx of parts) {
      const part = idx.map((i) => batch[i]);
      let res: ICenterOpResult[];
      try {
        res = await o.run(part.map((x) => x.op));
      } catch (e) {
        part.forEach((x) => x.no(e));
        continue;
      }
      part.forEach((x, i) => {
        const r = res.filter((y) => y.i === i)[0];
        if (!r) x.no(o.makeError(0, '실행기 결과에 이 요청이 없습니다(바뀌었는지 모름).'));
        else if (r.s >= 200 && r.s < 300) x.ok(r.b === undefined ? {} : r.b);
        else x.no(o.makeError(r.s, String(r.e || `실행기 오류 ${r.s}`)));
      });
    }
  };
  return <T>(method: string, path: string, body?: unknown, headers?: Record<string, string>, scopes?: string[]): Promise<T> => {
    const m = String(method || 'GET').toUpperCase();
    if (m === 'GET') return base<T>(method, path, body, withoutAppHeaders(headers), scopes);
    const p = centerPath(path);
    if (!p) return Promise.reject(o.makeError(400, '실행기로 보낼 수 없는 요청입니다.'));
    const send = forceFirstChange(body);
    const nd = m === 'POST' && p === '/users' ? newDomainOf(headers) : '';
    return new Promise<T>((resolve, reject) => {
      queue.push({ op: { m, p, ...(send === undefined ? {} : { b: send }), ...(nd ? { nd } : {}) }, ok: resolve as (v: unknown) => void, no: reject });
      if (!timer) {
        timer = true;
        setT(() => {
          flush().catch(() => undefined);
        }, o.gatherMs === undefined ? 1500 : o.gatherMs);
      }
    });
  };
}

/**
 * 실행기로 보낸 비밀번호는 실행 권한이 있는 분이 Azure 작업 기록에서 볼 수 있어, 첫 로그인 때 꼭 바꾸게 한다.
 */
export function forceFirstChange(body: unknown): unknown {
  if (!body || typeof body !== 'object') return body;
  const b = body as { passwordProfile?: { password?: string } };
  if (!b.passwordProfile || !b.passwordProfile.password) return body;
  return { ...b, passwordProfile: { ...b.passwordProfile, forceChangePasswordNextSignIn: true } };
}

/** 실행기 결과 줄을 요청 결과로 */
export function centerResults(out: ITaskOut | undefined, n: number): ICenterOpResult[] {
  if (!out) throw new Error('실행기 작업이 아직 끝나지 않아 결과를 모릅니다(바뀌었는지 모름). 몇 분 뒤 계정을 다시 확인한 다음 필요한 것만 다시 해 주세요.');
  // 설정·입력·꺼짐 단계에서 멈춘 것만 '하지 않음'이 확실하다
  if (!out.ok && /^(config|input|off)$/.test(String(out.stage || ''))) throw new Error(`실행기가 실행하지 않았습니다(아무것도 바꾸지 않음): ${taskErrorText(out.error)}`);
  if (!out.ok) throw new Error(`실행기 작업이 중간에 끝나 바뀌었는지 모릅니다. 계정을 다시 확인한 다음 필요한 것만 다시 해 주세요. (${taskErrorText(out.error)})`);
  const raw = Array.isArray(out.results) ? (out.results as unknown[]) : out.results ? [out.results] : [];
  return raw
    .filter((r): r is { i: unknown; s: unknown; b?: unknown; e?: unknown } => !!r && typeof r === 'object')
    .map((r) => ({ i: Number(r.i), s: Number(r.s), ...(r.b ? { b: r.b } : {}), ...(r.e ? { e: String(r.e) } : {}) }))
    .filter((r) => isFinite(r.i) && r.i >= 0 && r.i < n);
}

/** ARM 주소인지(시험용) */
export const isArm = (u: string): boolean => String(u).indexOf(ARM) === 0;

export const armErrorText = (e: unknown): string => {
  const s = st(e);
  if (s === 403 || /AuthorizationFailed/i.test(String((e as Error).message || ''))) return "실행 권한이 없습니다. 관리자에게 '관리 › 실행기 자동 작업 › 실행 권한 맞추기'를 부탁해 주세요.";
  // 앱이 만든 한국어 글은 그대로, 영어 원문만 온 경우는 한국어 첫 줄 + 원문은 '관리자용 자세히'로(R5U-12)
  const raw = String((e && (e as Error).message) || e || '');
  if (hasKorean(raw)) return raw.slice(0, 200);
  // 간편 관리센터 담당자(관리자가 아닐 수 있음)도 보는 글이라 열 수 없는 관리 화면을 직접 가리키지 않고 관리자에게 부탁하게(R6U-8)
  return withDetail('Azure 실행기에서 예상하지 못한 오류가 났습니다. 잠시 뒤 다시 해 보고, 계속되면 관리자에게 ⚙️ 관리 › 실행기 자동 작업의 실행기 상태 확인을 부탁해 주세요.', raw, 200);
};

/** 간편 관리센터 바꾸기 묶음을 실행기 작업 하나로(끝날 때까지 기다림, 최대 15분) */
export async function runCenterJob(d: IRunnerDeps, c: IRunnerConfig, ops: ICenterOp[]): Promise<ICenterOpResult[]> {
  let job: string;
  try {
    job = await startTaskJob(d, c, 'center', ops);
  } catch (e) {
    throw new Error(`실행기에 작업을 보내지 못했습니다(아무것도 바꾸지 않음). ${armErrorText(e)}`);
  }
  let out: ITaskOut | undefined;
  try {
    out = await waitTaskJob(d, c, job, { waitMs: 15 * 60 * 1000 });
  } catch (e) {
    throw new Error(`실행기 결과를 읽지 못했습니다(바뀌었는지 모름). ${armErrorText(e)}`);
  }
  return centerResults(out, ops.length);
}


/** 실행기로 대신 바꿀 때 내 로그인으로 읽기만 하는 권한(쓰기 권한 동의를 받지 않게) */
export const CENTER_READ_SCOPES = [S('User.Read.All'), S('GroupMember.Read.All'), S('Directory.Read.All'), S('RoleManagement.Read.Directory')];
