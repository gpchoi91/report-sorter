/**
 * API로 여는 기능(작업) 목록. 앱 화면의 서비스 코드를 그대로 부른다.
 *
 * 권한(서버가 매번 직접 확인):
 *  - teacher   : 선생님용·관리자용 키 모두. 그 선생님에게 앱 처음 화면에서 열리는 기능만(featureOpen)
 *  - adminKey  : 관리자용 키만(비밀번호처럼 민감한 일). 앱 판정도 함께 본다
 *  - admin     : 관리자용 키 + 그 계정이 지금 앱 관리자일 때만
 */
// 날짜(오늘·요일·학년도)는 한국 시각으로: 서버가 UTC여도(tz.ts)
import './tz';
import { ApiError, ICtx, featureOpen, forgetAppData, needRoster, publicError } from './context';
import { chatSizeProblem } from '../../src/webparts/reportSorter/services/limits';
import { isTestEnv } from '../../src/webparts/reportSorter/services/env';
import { IHomeroom, IStudent, currentSchoolYear, isUsableName, toStudentId } from '../../src/webparts/reportSorter/services/classify';
import { subTabState } from '../../src/webparts/reportSorter/services/subFeatures';
import { ILogRow, activityKey, normStudentId, readLog } from '../../src/webparts/reportSorter/services/activities';
import { logKind } from '../../src/webparts/reportSorter/services/participants';
import { classFolderPath } from '../../src/webparts/reportSorter/services/classFolder';
import { checkPassword, resetPasswords } from '../../src/webparts/reportSorter/services/classPassword';
import { audit } from '../../src/webparts/reportSorter/services/audit';
import { ICourse, blockOrder, courseLabel, searchStudentsAll, splitTeachers, teacherText } from '../../src/webparts/reportSorter/services/timetable';
import { blockSummary, classBlockMatrix, classSpread, electives, subjectSummary } from '../../src/webparts/reportSorter/services/courseStats';
import { appHomonyms, homonymKnown, homonymLinks, mineOf, myTeacherName } from '../../src/webparts/reportSorter/services/names';
import { IActivityMeta, IPlanItem, RECORD_AREAS, backupOriginals, buildPlan, notifyTeachers, runPlan } from '../../src/webparts/reportSorter/services/processor';
import { TrainingReminders } from '../../src/webparts/reportSorter/services/trainingRemind';
import { DEFAULT_CONFIG, featureState } from '../../src/webparts/reportSorter/services/config';
import { featureLabel } from '../../src/webparts/reportSorter/services/featureLabels';
import { fitEnd, isoDate } from '../../src/webparts/reportSorter/services/dates';
import { loadMeals, loadSchoolEvents } from '../../src/webparts/reportSorter/services/neis';
import { ITeacher, clearTeacherCache, loadTeacherList, messageHtml, searchTeachers, teacherSource } from '../../src/webparts/reportSorter/services/teachers';
import { sameStudentName, studentNameKey } from '../../src/webparts/reportSorter/services/studentName';
import { clearScheduleCache, loadSchedule } from '../../src/webparts/reportSorter/services/scheduleSource';
import { IScheduleGrid, dayNames, freeTeachers } from '../../src/webparts/reportSorter/services/schedule';
import { DUTY_KINDS, DutyStore, dowOf, dutiesOf, kindOf, monthRange, rosterNames, slotsOf, sk } from '../../src/webparts/reportSorter/services/duty';
import { myDutiesView } from '../../src/webparts/reportSorter/services/today';
import { CircularStore, hasConfirmed, isRecipient, pool } from '../../src/webparts/reportSorter/services/circular';
import { PollStore, canSeeResults, cleanChoices, isOpen, isOwner, isVoter, myVote, tally } from '../../src/webparts/reportSorter/services/poll';
import { CERT_FILES_MAX, TrainingStore, certLabel, checkCertFile, isLate, isTarget, startedBy, statusOf, submittedAt, yearChoices } from '../../src/webparts/reportSorter/services/training';
import {
  HOMONYM_NOTICE_MSG,
  HomonymNoticeError,
  IBooking,
  RoomStore,
  adminCancelHtml,
  isBooker,
  mondayOf,
  periodsOf,
  sameEmail,
  sendCancelNotice,
  slotKey,
  splitSlot,
  visibleRooms
} from '../../src/webparts/reportSorter/services/rooms';
import { peekSettings } from '../../src/webparts/reportSorter/services/config';
import { DirectChat } from '../../src/webparts/reportSorter/services/directChat';
import { readAuditMonth } from '../../src/webparts/reportSorter/services/audit';
import { classRow, classTeachers, studentLines } from '../../src/webparts/reportSorter/services/myClass';
import { readClubs } from '../../src/webparts/reportSorter/services/myClassStore';
import { rosterYearFor, studentClubRoster } from '../../src/webparts/reportSorter/services/clubRoster';
import { classRoster } from './classRoster';
import { SetukAskStore, askClass, askProgress } from '../../src/webparts/reportSorter/services/setukAsk';
import {
  combinedRows,
  dayLabel,
  folderItem,
  listWeeks,
  loadWeek,
  missingDepts,
  mondayOfIso,
  schoolYearOf,
  validIso,
  weekDates,
  weekFileName,
  weekRangeText,
  weekRelPath,
  wordFolder,
  wpDepts
} from '../../src/webparts/reportSorter/services/weeklyPlan';

export type OpLevel = 'teacher' | 'adminKey' | 'admin';

export interface IParam {
  type: 'string' | 'integer' | 'boolean' | 'array';
  desc: string;
  required?: boolean;
  items?: 'string' | 'integer' | 'file';
}

export interface IOp {
  name: string;
  summary: string;
  /** 앱 기능 키(처음 화면 타일). 이 기능이 그 선생님에게 열려 있어야 한다 */
  feature?: string;
  level: OpLevel;
  /** 무언가를 바꾸거나 보내는 작업 */
  write?: boolean;
  /** 본문 한도(파일을 받는 작업). 없으면 서버 기본값 */
  maxBody?: number;
  /** 주소(?…)에 넣으면 안 되는 값(비밀번호 등). 본문으로만 */
  secret?: string[];
  params?: { [name: string]: IParam };
  run(ctx: ICtx, args: Args): Promise<unknown>;
}

export { ApiError };

type Args = Record<string, unknown>;

const str = (a: Args, k: string, required = false): string => {
  const v = a[k];
  if (v === undefined || v === null || v === '') {
    if (required) throw new ApiError(400, `'${k}' 값이 필요합니다.`);
    return '';
  }
  return String(v).trim();
};
const int = (a: Args, k: string, def?: number): number => {
  const v = a[k];
  if (v === undefined || v === null || v === '') {
    if (def === undefined) throw new ApiError(400, `'${k}' 값이 필요합니다.`);
    return def;
  }
  const n = Number(v);
  if (!Number.isInteger(n)) throw new ApiError(400, `'${k}'은(는) 정수여야 합니다.`);
  return n;
};
const list = (a: Args, k: string): string[] => {
  const v = a[k];
  if (Array.isArray(v)) return v.map((x) => String(x).trim()).filter((x) => !!x);
  if (typeof v === 'string') return v.split(/[,\n]/).map((x) => x.trim()).filter((x) => !!x);
  return [];
};
/**
 * 투표 보기 번호 받기: 0부터 시작하는 정수만(1.5·'a'·음수·보기 수 이상은 400).
 * 배열, '0,2' 같은 글, 숫자 하나 모두 받는다. 겹친 번호는 하나로
 */
export function choiceArgs(a: Args, k: string, optionCount: number, multi: boolean): number[] {
  if (!(optionCount > 0)) throw new ApiError(409, '이 투표에는 고를 보기가 없습니다. 투표를 만든 선생님께 알려 주세요.');
  const v = a[k];
  const raw: unknown[] = Array.isArray(v) ? v : typeof v === 'number' ? [v] : typeof v === 'string' ? v.split(/[,\n]/).filter((x) => x.trim() !== '') : [];
  const out: number[] = [];
  for (const x of raw) {
    const n = typeof x === 'number' ? x : typeof x === 'string' && /^\s*\d+\s*$/.test(x) ? Number(x) : NaN;
    if (!Number.isInteger(n) || n < 0 || n >= optionCount) throw new ApiError(400, `'${k}'은(는) 0부터 ${optionCount - 1}까지의 보기 번호(정수)여야 합니다.`);
    if (out.indexOf(n) < 0) out.push(n);
  }
  if (!out.length) throw new ApiError(400, '고른 보기가 없습니다.');
  if (!multi && out.length > 1) throw new ApiError(400, '이 투표는 하나만 고를 수 있습니다.');
  return out.sort((x, y) => x - y);
}

const DATE_RE = /^\d{4}-\d{2}-\d{2}$/;

/**
 * 회람·투표 id: 앱이 만드는 모양(보낸 날-시각-계정 앞부분[-임의 글자])만 받는다(M-37: 아무 글자나 저장 경로에 넣지 않게).
 * 예: 20261214-093005-kim.a-x7k
 */
export const ITEM_ID_RE = /^\d{8}-\d{6}-[A-Za-z0-9._+'!~-]{1,64}$/;
export function itemId(a: Args, k: string, what: string): string {
  const v = str(a, k, true);
  if (!ITEM_ID_RE.test(v) || v.indexOf('..') >= 0) throw new ApiError(400, `'${k}'이(가) ${what} id 모양이 아닙니다. ${what} 목록 결과의 id를 그대로 써 주세요.`);
  return v;
}
/** 목록 개수(1~최대, 기본 def). 너무 많이 읽지 않게 묶는다(M-37) */
export const LIST_LIMIT_MAX = 50;
export function listLimit(a: Args, def = 20, max = LIST_LIMIT_MAX): number {
  return Math.max(1, Math.min(max, int(a, 'limit', def)));
}
/** 회람·투표에서 '내 것'을 찾느라 읽을 폴더 수 한도 */
export const LIST_SCAN_MAX = 300;
/** 특별실 예약 '무엇' 길이(앱 입력 칸과 같음) */
export const ROOM_WHAT_MAX = 200;
const date = (a: Args, k: string): string => {
  const v = str(a, k) || isoDate();
  if (!DATE_RE.test(v)) throw new ApiError(400, `'${k}'은(는) YYYY-MM-DD 모양이어야 합니다.`);
  return v;
};

/**
 * 올리기·연수증에서 고를 수 있는 학년도(앱 보고서 올리기 연도 목록·연수 yearChoices와 같은 규칙, U-37):
 * 지난 학년도·올해·다음 학년도(3월 전에 새 학년도로 미리 올리기)
 */
export function writableYears(thisYear: number = currentSchoolYear()): number[] {
  return yearChoices(thisYear, []);
}

/** year가 writableYears 안인지 확인(아니면 400) */
export function checkWritableYear(year: number, thisYear: number = currentSchoolYear()): void {
  const ok = writableYears(thisYear);
  if (ok.indexOf(year) < 0) throw new ApiError(400, `학년도는 ${ok.slice().sort((x, y) => x - y).join(', ')}만 됩니다.`);
}

/** 연수 대상 판정(앱과 같이 '전체' 연수는 선생님 명단에 있는 분만, U-36). 명단을 못 읽으면 앱처럼 명단 없이 판정 */
async function trainingAllEmails(ctx: ICtx): Promise<string[] | undefined> {
  try {
    const all = await teachers(ctx);
    return all.length ? all.map((t) => t.email) : undefined;
  } catch {
    return undefined;
  }
}

async function teachers(ctx: ICtx): Promise<ITeacher[]> {
  return loadTeacherList(ctx.graph, teacherSource(ctx.cfg, ctx.data.settings, DEFAULT_CONFIG.teacherGroupMail), ctx.data.me.userPrincipalName);
}

/**
 * 이 선생님과 이미 있는 1:1 대화 id(없으면 undefined). 새로 만들지 않는다(M-19).
 * 최근 대화 목록에서 찾고, 없으면 Teams 1:1 대화 id 모양(19:{두 계정 id}@unq.gbl.spaces)으로 있는지만 물어본다
 */
export async function existingChat(ctx: Pick<ICtx, 'graph' | 'data'>, userId: string): Promise<string | undefined> {
  const me = ctx.data.me.id;
  const recents = await new DirectChat(ctx.graph, me).recents().catch(() => []);
  const hit = recents.find((r) => r.userId === userId);
  if (hit) return hit.chatId;
  for (const id of [`19:${me}_${userId}@unq.gbl.spaces`, `19:${userId}_${me}@unq.gbl.spaces`]) {
    try {
      const c = await ctx.graph.call<{ id?: string; chatType?: string }>('GET', `/chats/${encodeURIComponent(id)}`);
      if (c && c.id) return c.id;
    } catch (e) {
      // 없거나(404) 볼 수 없는(403) 대화는 없는 것으로. 그 밖의 오류는 알린다
      const st = (e as { status?: number }).status;
      if (st !== 404 && st !== 403 && st !== 400) throw e;
    }
  }
  return undefined;
}

/** 이메일 또는 이름으로 선생님 한 분. 여럿이면 후보를 알려 준다 */
async function resolveTeacher(ctx: ICtx, who: string): Promise<ITeacher> {
  const all = await teachers(ctx);
  const low = who.toLowerCase();
  const byMail = all.filter((t) => t.email.toLowerCase() === low || (t.upn || '').toLowerCase() === low);
  if (byMail.length === 1) return byMail[0];
  const byName = all.filter((t) => t.name === who || t.displayName === who);
  if (byName.length === 1) return byName[0];
  const hits = byName.length ? byName : searchTeachers(all, who);
  if (!hits.length) throw new ApiError(404, `'${who}' 선생님을 찾지 못했습니다.`);
  throw new ApiError(409, `'${who}'에 맞는 선생님이 여러 분입니다. 이메일로 정확히 적어 주세요: ${hits.slice(0, 8).map((t) => `${t.displayName}(${t.email})`).join(', ')}`);
}

/** 시간표 행 찾기. 반 시간표는 '1-4'·'104'·'1학년 4반'을 같은 반으로 본다 */
export function gridRows(g: IScheduleGrid | undefined, name: string, byClass = false): unknown[] {
  if (!g) return [];
  const days = dayNames(g);
  const want = byClass ? parseClass(name) : undefined;
  const sameClass = (rowName: string): boolean => {
    if (!want) return false;
    const c = parseClass(rowName);
    return !!c && c.grade === want.grade && c.cls === want.cls;
  };
  return g.rows
    .filter((r) => r.name === name || r.name.replace(/\s/g, '') === name.replace(/\s/g, '') || sameClass(r.name))
    .map((r) => ({
      name: r.name,
      periods: g.periods,
      slots: r.slots.filter((s) => s.text).map((s) => ({ day: days[s.day] || s.day, period: s.period, text: s.text }))
    }));
}

function neis(ctx: ICtx): NonNullable<ICtx['data']['settings']['neis']> {
  return ctx.data.settings.neis || {};
}

function personOf(ctx: ICtx): { name: string; email: string } {
  return { name: ctx.myName, email: ctx.myEmail };
}


const bool = (a: Args, k: string, def: boolean): boolean => {
  const v = a[k];
  if (v === undefined || v === null || v === '') return def;
  if (typeof v === 'boolean') return v;
  const t = String(v).trim().toLowerCase();
  if (['true', '1', 'yes', 'y', '예', '네'].indexOf(t) >= 0) return true;
  if (['false', '0', 'no', 'n', '아니오', '아니요'].indexOf(t) >= 0) return false;
  throw new ApiError(400, `'${k}'은(는) true 또는 false여야 합니다.`);
};

/** 파일을 받는 작업의 본문 한도(base64는 원본보다 약 4/3배) */
export const UPLOAD_FILE_MAX = 10 * 1024 * 1024;
export const UPLOAD_TOTAL_MAX = 15 * 1024 * 1024;
export const UPLOAD_FILES_MAX = 20;
export const UPLOAD_BODY_MAX = 21 * 1024 * 1024;

export interface IGotFile {
  /** 폴더 경로 없이 파일 이름 */
  name: string;
  /** 보낸 경로(폴더가 있으면 '1학년 4반/홍길동.hwp') */
  path: string;
  data: ArrayBuffer;
}

/**
 * files: [{ name, base64 }] (base64 대신 data·content도 받음. 'data:...;base64,' 머리는 떼어 냄).
 * 이름의 '..'·앞쪽 '/'는 지운다. 크기·개수 한도를 넘으면 413/400.
 */
export function decodeFiles(a: Args, k = 'files', limits = { file: UPLOAD_FILE_MAX, total: UPLOAD_TOTAL_MAX, count: UPLOAD_FILES_MAX }): IGotFile[] {
  const v = a[k];
  if (!Array.isArray(v) || !v.length) throw new ApiError(400, `'${k}'에 [{ "name": "파일 이름.pdf", "base64": "..." }] 모양으로 파일을 넣어 주세요.`);
  if (v.length > limits.count) throw new ApiError(400, `파일은 한 번에 ${limits.count}개까지 보낼 수 있습니다.`);
  let total = 0;
  return v.map((x, i) => {
    const o = (x || {}) as Record<string, unknown>;
    const raw = String(o.name || o.fileName || '').replace(/\\/g, '/');
    const path = raw
      .split('/')
      .map((p) => p.trim())
      .filter((p) => p && p !== '.' && p !== '..')
      .join('/');
    const name = path.split('/').pop() || '';
    if (!name) throw new ApiError(400, `${i + 1}번째 파일에 'name'(파일 이름)이 없습니다.`);
    let b64 = String(o.base64 || o.data || o.content || '').trim();
    const m = /^data:[^,]*;base64,/i.exec(b64);
    if (m) b64 = b64.slice(m[0].length);
    b64 = b64.replace(/\s+/g, '');
    if (!b64) throw new ApiError(400, `${name}: 'base64'(파일 내용)이 없습니다.`);
    if (!/^[A-Za-z0-9+/_-]+={0,2}$/.test(b64)) throw new ApiError(400, `${name}: 파일 내용이 base64 모양이 아닙니다.`);
    const buf = Buffer.from(b64.replace(/-/g, '+').replace(/_/g, '/'), 'base64');
    if (!buf.length) throw new ApiError(400, `${name}: 빈 파일입니다.`);
    if (buf.length > limits.file) throw new ApiError(413, `${name}: 파일 하나는 ${Math.round(limits.file / 1024 / 1024)}MB까지 보낼 수 있습니다.`);
    total += buf.length;
    if (total > limits.total) throw new ApiError(413, `파일을 모두 합쳐 ${Math.round(limits.total / 1024 / 1024)}MB까지 보낼 수 있습니다. 나눠서 보내 주세요.`);
    const data = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.length) as ArrayBuffer;
    return { name, path, data };
  });
}

/** '2-3', '2학년 3반', '203' → 학년·반 */
export function parseClass(t: string): { grade: number; cls: number } | undefined {
  const s = String(t || '').replace(/\s/g, '');
  let m = /^(\d)\D+(\d{1,2})\D*$/.exec(s);
  if (m) return { grade: Number(m[1]), cls: Number(m[2]) };
  m = /^(\d)(\d{2})$/.exec(s);
  if (m) return { grade: Number(m[1]), cls: Number(m[2]) };
  return undefined;
}

/** 담임 반 고르기. anyClass면(관리자 키+관리자) 담임 명단의 어느 반이든 */
export function pickHomeroom(ctx: Pick<ICtx, 'access' | 'data'>, want: string, anyClass = false): IHomeroom {
  // 담임 명단을 읽지 못했으면 '담임 반이 없습니다' 대신 까닭을 알린다
  needRoster(ctx, 'homerooms');
  const mine = ctx.access.myHomerooms || [];
  if (want) {
    const c = parseClass(want);
    if (!c) throw new ApiError(400, `'class'는 '학년-반'(예: 2-3) 모양으로 적어 주세요.`);
    const hit = mine.find((h) => h.grade === c.grade && h.cls === c.cls) || (anyClass ? ctx.data.homerooms.find((h) => h.grade === c.grade && h.cls === c.cls) : undefined);
    if (!hit) throw new ApiError(403, `${c.grade}학년 ${c.cls}반은 이 선생님의 담임 반이 아닙니다.`);
    return hit;
  }
  if (!mine.length) throw new ApiError(404, '담임 반이 없습니다.');
  if (mine.length > 1) throw new ApiError(409, `담임 반이 둘 이상입니다. 'class'에 반을 적어 주세요: ${mine.map((h) => `${h.grade}-${h.cls}`).join(', ')}`);
  return mine[0];
}

/** 다른 기능 안 탭(우리 반 › 보고서 등)이 이 선생님에게 열려 있는지 */
function subTabOpen(ctx: Pick<ICtx, 'access' | 'data'>, stateKey: string, label: string): void {
  const st = subTabState(featureState(ctx.data.settings, stateKey), ctx.access.admin);
  if (st.state === 'hidden') throw new ApiError(403, `앱에서 '${label}'이(가) 꺼져 있습니다.`);
  if (st.state === 'paused') throw new ApiError(403, `앱에서 '${label}'이(가) 점검 중입니다.${st.note ? ` (${st.note})` : ''}`);
}

const studentOut = (s: IStudent): { num: number; name: string } => ({ num: s.num, name: s.name });
/**
 * 정식 이름(학생 시트 비고)이 찾는 말과 맞는지: 전체가 같거나, 낱말 앞부분부터 3글자 이상 같을 때만(10회차 R10C-4).
 * 영문 두세 글자('ma', 'an')가 낱말 속 아무 곳에 걸려 엉뚱한 학생이 되지 않게 한다. 띄어쓰기·영문 대소문자 무시
 */
export function formalNameHas(formal: string | undefined, q: string): boolean {
  const k = studentNameKey(q);
  if (!k || !formal) return false;
  const words = String(formal).trim().split(/\s+/);
  return words.some((_, i) => {
    const rest = studentNameKey(words.slice(i).join(''));
    return rest === k || (k.length >= 3 && rest.indexOf(k) === 0);
  });
}

/** 학생 찾기 일부 일치: 학생 시트 이름은 아무 곳이나, 정식 이름은 낱말 앞부분부터(10회차 R10C-4) */
const nameHas = (s: IStudent, q: string): boolean => {
  const k = studentNameKey(q);
  return !!k && (studentNameKey(s.name).indexOf(k) >= 0 || formalNameHas(s.formalName, q));
};

/**
 * 지난 학년도 반 명단: 올해 명단과는 학번이 다르므로 그해 참여기록의 학번(5자리)·이름으로 만든다(C-13).
 * 이 반(학년·반)에 맞는 학번만, 같은 학번이 여러 줄이면 처음 이름을 쓴다.
 */
export function rosterFromLog(rows: ILogRow[], grade: number, cls: number): IStudent[] {
  const seen = new Map<string, IStudent>();
  rows.forEach((r) => {
    const id = normStudentId(r.studentId);
    if (!/^\d{5}$/.test(id) || seen.has(id)) return;
    const g = Number(id.slice(0, 1));
    const c = Number(id.slice(1, 3));
    const n = Number(id.slice(3, 5));
    if (g !== grade || c !== cls || !n) return;
    seen.set(id, { grade: g, cls: c, num: n, name: String(r.name || '').trim() });
  });
  return Array.from(seen.values()).sort((a, b) => a.num - b.num);
}

/**
 * 우리 반 › 보고서 표와 같은 셈(HomeroomView의 SubmissionMatrix).
 * 활동마다 낸 학생 수, 안 낸 학생, '활동 참여·보고서 미제출' 학생.
 */
export function reportMatrix(
  roster: IStudent[],
  logRows: ILogRow[]
): {
  students: number;
  activities: {
    name: string;
    done: number;
    /** 보고서 냄(앱 ✔) */
    submitted: { num: number; name: string }[];
    /** 미제출 표시: 활동은 했지만 보고서 안 냄(앱 🙋) */
    notSubmitted: { num: number; name: string }[];
    /** 기록 없음: 이 활동 참여기록에 아무 줄도 없음(앱 −) */
    noRecord: { num: number; name: string }[];
    files: { name: string; url?: string; students: number[]; when?: string }[];
    description?: string;
    areas?: string;
    teacher?: string;
  }[];
  notInRoster: number;
  noStudentId: number;
} {
  const students = roster.slice().sort((a, b) => a.num - b.num);
  const actName = new Map<string, string>();
  logRows.forEach((r) => {
    const k = activityKey(r.activity);
    if (!actName.has(k)) actName.set(k, r.activity);
  });
  const rows = logRows.map((r) => ({ ...r, activity: actName.get(activityKey(r.activity)) || r.activity }));
  const acts: string[] = [];
  rows.forEach((r) => {
    if (logKind(r.status, r.fileName) !== 'ignore' && acts.indexOf(r.activity) < 0) acts.push(r.activity);
  });
  const done = new Map<string, Set<string>>();
  const joined = new Map<string, Set<string>>();
  rows.forEach((r) => {
    if (!r.studentId) return;
    const kind = logKind(r.status, r.fileName);
    if (kind === 'ignore') return;
    const id = normStudentId(r.studentId);
    const m = kind === 'missing' ? joined : done;
    const set = m.get(r.activity) || new Set<string>();
    set.add(id);
    m.set(r.activity, set);
  });
  const rosterIds = new Set(students.map(toStudentId));
  const outside = new Set(
    rows.filter((r) => r.studentId && logKind(r.status, r.fileName) !== 'ignore' && !rosterIds.has(normStudentId(r.studentId))).map((r) => normStudentId(r.studentId))
  );
  return {
    students: students.length,
    activities: acts.map((a) => {
      const d = done.get(a) || new Set<string>();
      const j = joined.get(a) || new Set<string>();
      const info = rows.find((r) => r.activity === a && (r.description || r.areas));
      const by = rows.find((r) => r.activity === a && r.teacher);
      // 앱 표의 ✔ 칸에 걸린 파일 링크와 같은 것(파일 하나에 학생 여럿이면 한 번만)
      const numOf = new Map(students.map((s) => [toStudentId(s), s.num] as [string, number]));
      const files: { name: string; url?: string; students: number[]; when?: string }[] = [];
      rows.forEach((r) => {
        if (r.activity !== a || !r.fileName || logKind(r.status, r.fileName) !== 'submitted') return;
        const key = r.url || r.fileName;
        let f = files.find((x) => (x.url || x.name) === key);
        if (!f) {
          f = { name: r.fileName, ...(r.url ? { url: r.url } : {}), students: [], ...(r.when ? { when: r.when } : {}) };
          files.push(f);
        }
        const n = r.studentId ? numOf.get(normStudentId(r.studentId)) : undefined;
        if (n && f.students.indexOf(n) < 0) f.students.push(n);
      });
      files.forEach((f) => f.students.sort((x, y) => x - y));
      return {
        name: a,
        done: students.filter((s) => d.has(toStudentId(s))).length,
        submitted: students.filter((s) => d.has(toStudentId(s))).map(studentOut),
        notSubmitted: students.filter((s) => !d.has(toStudentId(s)) && j.has(toStudentId(s))).map(studentOut),
        noRecord: students.filter((s) => !d.has(toStudentId(s)) && !j.has(toStudentId(s))).map(studentOut),
        files,
        ...(info && info.description ? { description: info.description } : {}),
        ...(info && info.areas ? { areas: info.areas } : {}),
        ...(by ? { teacher: by.teacher } : {})
      };
    }),
    notInRoster: outside.size,
    noStudentId: rows.filter((r) => !r.studentId).length
  };
}

/**
 * 비밀번호 바꿀 학생 고르기: '전체', 번호(3), 학번(20103), 이름. 모르는 것은 400, 겹치는 것은 409.
 * 이름은 앱과 같은 규칙(studentName.ts): 학생 시트 이름이나 비고의 정식 이름과 같으면(띄어쓰기·영문 대소문자 무시) 그 학생.
 * 같은 이름이 없으면 이름 일부로 찾고(정식 이름은 낱말 앞부분부터 3글자 이상, 10회차 R10C-4), 둘 이상이면 409로 번호를 묻는다(9회차 R9F-4).
 * exact: 일부만 맞아 고른 학생도 409로 한 번 묻는다(비밀번호 바꾸기처럼 엉뚱한 학생이면 되돌리기 어려운 일, 10회차 R10C-4)
 */
export function pickStudents<T extends IStudent>(roster: T[], wants: string[], exact = false): T[] {
  if (!wants.length) throw new ApiError(400, "'students'에 학생(번호·학번·이름) 또는 '전체'를 적어 주세요.");
  if (wants.some((w) => /^(전체|모두|all)$/i.test(w.replace(/\s/g, '')))) return roster.slice();
  const out: T[] = [];
  const bad: string[] = [];
  const dup: string[] = [];
  const part: string[] = [];
  wants.forEach((w0) => {
    const w = w0.replace(/\s/g, '').replace(/번$/, '');
    let hits: T[];
    if (/^\d{1,2}$/.test(w)) hits = roster.filter((s) => s.num === Number(w));
    else if (/^\d{5}$/.test(w)) hits = roster.filter((s) => toStudentId(s) === w);
    else {
      hits = roster.filter((s) => sameStudentName(s, w));
      if (!hits.length) {
        hits = roster.filter((s) => nameHas(s, w));
        if (exact && hits.length === 1) {
          part.push(`${w0}(${hits[0].num}번 ${hits[0].name})`);
          return;
        }
      }
    }
    if (!hits.length) bad.push(w0);
    else if (hits.length > 1) dup.push(`${w0}(${hits.map((s) => `${s.num}번 ${s.name}`).join(', ')})`);
    else if (out.indexOf(hits[0]) < 0) out.push(hits[0]);
  });
  if (bad.length) throw new ApiError(400, `우리 반에서 찾지 못한 학생: ${bad.join(', ')}`);
  if (dup.length) throw new ApiError(409, `여러 학생에 맞습니다. 번호로 적어 주세요: ${dup.join('; ')}`);
  if (part.length) throw new ApiError(409, `이름 일부로만 찾았습니다. 이 학생이 맞으면 번호로 적어 다시 보내 주세요: ${part.join('; ')}`);
  return out;
}

/** 수업 하나를 돌려줄 모양(학생↔수업이 서로 가리켜 JSON으로 못 바꾸므로 평평하게) */
function courseOut(c: ICourse, withStudents: boolean): Record<string, unknown> {
  return {
    label: courseLabel(c),
    grade: c.grade,
    block: c.block,
    section: c.section,
    subject: c.subject,
    teacher: teacherText(c),
    room: c.room,
    students: c.students.length,
    classes: classSpread(c).map((x) => `${x.grade}-${x.cls}(${x.n}명)`),
    ...(withStudents ? { roster: c.students.slice().sort((a, b) => (a.id < b.id ? -1 : 1)).map((s) => ({ id: s.id, name: s.name, email: s.email, ...(s.senAccount ? { senAccount: s.senAccount } : {}) })) } : {})
  };
}

/** 피클이 보낸 파일을 앱의 '보고서 올리기'가 읽는 File 모양으로 */
/**
 * 보고서 올리기에서 한 번 확인이 필요한 분류(앱 '보고서 올리기'의 노란 글씨와 같음, 12회차 R12C-11·R11C-8).
 * 학번 없이 짧은 이름으로만 맞았거나(name-weak), 학번이 명단에 없거나(id-unknown), 같은 학번 학생이 둘(id-dup)이면
 * 다른 학생 반에 들어갈 수 있으니 부르는 쪽이 confirm에 파일 이름을 적었을 때만 올린다
 */
export const UPLOAD_CHECK_WHY: Partial<Record<IPlanItem['reason'], string>> = {
  'name-weak': '이름이 약하게 맞음(학번 없이 2글자 이름이나 짧은 영문 정식 이름으로만 찾음. 흔한 낱말일 수 있음)',
  'id-unknown': '학번이 학생 명단에 없음(전학생이거나 학번을 잘못 씀)',
  'id-dup': '학생 명단에 같은 학번 학생이 둘'
};
/**
 * 확인이 필요한 항목을 confirm에 든 것과 아닌 것으로 나눈다. 확인은 항목 하나 단위로만 한다(13회차 R13C-8):
 *  - 원래 경로(source, zip 안 파일은 'zip 이름 › 안 경로')가 같으면 그 항목만
 *  - 파일 이름(fileName)은 확인이 필요한 항목 가운데 그 이름이 하나뿐일 때만(zip 여러 폴더에 같은 이름이 있으면 source로 적어야 함)
 *  - zip 이름이나 폴더 이름만 적은 것은 어느 항목도 확인하지 않는다
 */
export function uploadChecks<T extends Pick<IPlanItem, 'fileName' | 'source' | 'reason'>>(
  items: T[],
  confirm: string[]
): { ok: T[]; held: { item: T; why: string; sameName: boolean }[] } {
  const ok: T[] = [];
  const held: { item: T; why: string; sameName: boolean }[] = [];
  const want = confirm.map((c) => String(c || '').trim()).filter((c) => !!c);
  const needs = items.filter((i) => !!UPLOAD_CHECK_WHY[i.reason]);
  const nameCount = (n: string): number => needs.filter((i) => i.fileName === n).length;
  items.forEach((i) => {
    const why = UPLOAD_CHECK_WHY[i.reason];
    const sameName = nameCount(i.fileName) > 1;
    if (!why || want.indexOf(i.source) >= 0 || (!sameName && want.indexOf(i.fileName) >= 0)) ok.push(i);
    else held.push({ item: i, why, sameName });
  });
  return { ok, held };
}

function asFile(f: IGotFile): File {
  return { name: f.name, size: f.data.byteLength, type: '', relPath: f.path, arrayBuffer: async () => f.data } as unknown as File;
}

export const OPS: IOp[] = [
  {
    name: 'me',
    summary: '이 키로 로그인한 선생님 정보와 열려 있는 기능',
    level: 'teacher',
    run: async (ctx) => ({
      name: ctx.data.me.displayName,
      email: ctx.myEmail,
      keyRole: ctx.keyRole,
      appAdmin: ctx.access.admin,
      myClasses: ctx.access.myClasses,
      managers: { classChange: ctx.access.classChange, duty: ctx.access.duty, m365: ctx.access.m365, training: ctx.access.training },
      operations: allowedOps(ctx).map((o) => o.name)
    })
  },
  {
    name: 'meals',
    summary: '그날 급식(NEIS). date 없으면 오늘',
    level: 'teacher',
    params: { date: { type: 'string', desc: 'YYYY-MM-DD' } },
    run: async (ctx, a) => {
      const d = date(a, 'date');
      const meals = await loadMeals(neis(ctx), d);
      return { date: d, meals, ...(meals.length ? {} : { note: 'NEIS에 그날 급식 자료가 없습니다(시험·방학·휴일처럼 급식이 없는 날일 수 있음). 학사일정은 school-events로 확인' }) };
    }
  },
  {
    name: 'school-events',
    summary: '학사일정(NEIS). from~to, 없으면 오늘부터 2주. to가 from보다 앞이면 to = from(그날 하루)',
    level: 'teacher',
    params: { from: { type: 'string', desc: 'YYYY-MM-DD' }, to: { type: 'string', desc: 'YYYY-MM-DD' } },
    run: async (ctx, a) => {
      const from = date(a, 'from');
      // 끝이 시작보다 앞이면 끝 = 시작(앱 날짜 칸과 같은 규칙, 10회차). 빈 결과로 조용히 돌려주지 않는다
      const to = str(a, 'to') ? fitEnd(from, date(a, 'to')) : isoDate(new Date(new Date(`${from}T00:00:00`).getTime() + 13 * 86400000));
      return { from, to, events: await loadSchoolEvents(neis(ctx), from, to) };
    }
  },
  {
    name: 'teachers',
    summary: '선생님 찾기(이름·부서·이메일 일부). q 없으면 전체',
    level: 'teacher',
    feature: 'chat',
    params: { q: { type: 'string', desc: '찾을 말' } },
    run: async (ctx, a) => {
      const all = await teachers(ctx);
      const q = str(a, 'q');
      return (q ? searchTeachers(all, q) : all).map((t) => ({ name: t.displayName, email: t.email, dept: t.dept, title: t.title }));
    }
  },
  {
    name: 'students',
    summary: '학생 찾기(이름 일부 또는 학년·반, 이름은 비고의 정식 이름으로도 찾음. 답의 name은 학생 시트 이름). 학생 통합 자료 기준. email=MS 계정, senAccount=센스쿨 계정(있을 때만)',
    level: 'teacher',
    feature: 'lookup',
    params: {
      q: { type: 'string', desc: '이름 일부' },
      grade: { type: 'integer', desc: '학년' },
      cls: { type: 'integer', desc: '반' }
    },
    run: async (ctx, a) => {
      const q = str(a, 'q');
      const grade = a.grade !== undefined && a.grade !== '' ? int(a, 'grade') : undefined;
      const cls = a.cls !== undefined && a.cls !== '' ? int(a, 'cls') : undefined;
      if (!q && grade === undefined) throw new ApiError(400, "'q'(이름) 또는 'grade'(학년)를 적어 주세요.");
      needRoster(ctx);
      return ctx.data.students
        .filter((s) => (!q || nameHas(s, q)) && (grade === undefined || s.grade === grade) && (cls === undefined || s.cls === cls))
        .slice(0, 200)
        // 정식 이름(비고)은 찾기에만 쓰고 답에는 넣지 않는다(앱 화면과 같게 학생 시트 이름만, 10회차 R10F-7)
        .map((s) => ({ grade: s.grade, cls: s.cls, num: s.num, name: s.name, email: s.email, ...(s.senAccount ? { senAccount: s.senAccount } : {}) }));
    }
  },
  {
    name: 'homerooms',
    summary: '담임 명단(학년·반·담임)',
    level: 'teacher',
    run: async (ctx) => {
      needRoster(ctx, 'homerooms');
      return ctx.data.homerooms.map((h) => ({ grade: h.grade, cls: h.cls, teacher: h.teacherName, email: h.teacherEmail }));
    }
  },
  {
    name: 'timetable',
    summary: "시간표. name에 선생님 이름 또는 반(1-3, 103, '1학년 3반' 모두 됨) — 없으면 내 시간표",
    level: 'teacher',
    feature: 'schedule',
    params: { name: { type: 'string', desc: '선생님 이름 또는 반(예: 1-3)' } },
    run: async (ctx, a) => {
      const s = await loadSchedule(ctx.graph, ctx.cfg, ctx.data);
      const name = str(a, 'name') || ctx.myName;
      const rows = [...gridRows(s.teacher, name), ...gridRows(s.cls, name, true)];
      if (!rows.length) throw new ApiError(404, `시간표에서 '${name}'을(를) 찾지 못했습니다.`);
      return rows;
    }
  },
  {
    name: 'free-teachers',
    summary: '그 요일·교시에 수업 없는 선생님. day: 0=월…4=금, period: 1부터',
    level: 'teacher',
    feature: 'schedule',
    params: { day: { type: 'integer', desc: '0=월 … 4=금', required: true }, period: { type: 'integer', desc: '교시(1부터)', required: true } },
    run: async (ctx, a) => {
      const s = await loadSchedule(ctx.graph, ctx.cfg, ctx.data);
      if (!s.teacher) throw new ApiError(404, '교사 시간표가 없습니다.');
      // 없는 요일·교시에 '모두 비어 있음'으로 답하지 않게(AI가 틀린 대체 교사를 고를 수 있음)
      const day = int(a, 'day');
      const period = int(a, 'period');
      const days = dayNames(s.teacher);
      if (day < 0 || day >= days.length) throw new ApiError(400, `'day'는 0(${days[0]})부터 ${days.length - 1}(${days[days.length - 1]})까지입니다.`);
      if (period < 1 || period > s.teacher.periods) throw new ApiError(400, `'period'는 1부터 ${s.teacher.periods}까지입니다.`);
      return freeTeachers(s.teacher, day, period);
    }
  },
  {
    name: 'duties',
    summary: '지도 당번(내 당번 또는 name 선생님). from 없으면 오늘부터',
    level: 'teacher',
    feature: 'duty',
    params: { name: { type: 'string', desc: '선생님 이름(없으면 나)' }, from: { type: 'string', desc: 'YYYY-MM-DD' } },
    run: async (ctx, a) => {
      const store = new DutyStore(ctx.graph, ctx.data.settingsLoc, ctx.data.settings.files && ctx.data.settings.files.duty);
      const book = await store.load();
      if (!book) return [];
      const from = date(a, 'from');
      const name = str(a, 'name');
      if (name) return dutiesOf(book.days, name, from).map((d) => ({ date: d.date, kind: d.kind.name, slot: d.slot, shared: !!d.shared }));
      // 내 당번: 앱 '내 당번'과 같은 '나' 정하기(당번표 이름·당번 선생님 시트의 괄호 이름·이메일, 같은 이름 선생님 처리).
      // 같은 이름 선생님이 있는데 칸에 기본 이름만 적혔으면 shared=true로 함께 보인다
      const names = [...rosterNames(book.days), ...book.teachers.map((t) => t.name)];
      Object.keys(book.kindTeachers).forEach((k) => (book.kindTeachers[k] || []).forEach((t) => names.push(t.name)));
      const people = book.teachers.concat(...Object.keys(book.kindTeachers).map((k) => book.kindTeachers[k] || []));
      const who = myTeacherName(ctx.data, names, people);
      return myDutiesView(book.days, who, from).map((d) => ({ date: d.date, kind: d.kind.name, slot: d.slot, shared: !!d.shared }));
    }
  },
  {
    name: 'duty-roster',
    summary: '지도 당번 › 당번표(달별, 전체 선생님). month 없으면 이번 달, kind로 한 지도만(경건반·중식지도·정문지도). days=날짜마다 지도별 자리→선생님',
    level: 'teacher',
    feature: 'duty',
    params: {
      month: { type: 'string', desc: 'YYYY-MM(없으면 이번 달)' },
      kind: { type: 'string', desc: '지도: chapel·lunch·gate 또는 경건반·중식지도·정문지도(없으면 전체)' }
    },
    run: async (ctx, a) => {
      const month = str(a, 'month') || isoDate().slice(0, 7);
      if (!/^\d{4}-\d{2}$/.test(month)) throw new ApiError(400, "'month'는 YYYY-MM 모양이어야 합니다.");
      const k = str(a, 'kind');
      const one = k ? kindOf(k) || DUTY_KINDS.find((x) => x.short === k) : undefined;
      if (k && !one) throw new ApiError(400, `'kind'를 알 수 없습니다: ${k} (경건반·중식지도·정문지도 중 하나)`);
      const kinds = (one ? [one] : DUTY_KINDS).map((x) => ({ kind: x, slots: slotsOf(ctx.data.settings, x) }));
      const store = new DutyStore(ctx.graph, ctx.data.settingsLoc, ctx.data.settings.files && ctx.data.settings.files.duty);
      const book = await store.load();
      const { from, to } = monthRange(month);
      const days = book ? book.days.filter((d) => d.date >= from && d.date <= to) : [];
      return {
        month,
        kinds: kinds.map((x) => ({ key: x.kind.key, name: x.kind.name, slots: x.slots.map((s) => (s.desc ? { name: s.name, desc: s.desc } : { name: s.name })) })),
        days: days.map((d) => {
          const row: { [kind: string]: { [slot: string]: string } } = {};
          for (const x of kinds) {
            const cells: { [slot: string]: string } = {};
            for (const s of x.slots) cells[s.name] = d.cells[sk(x.kind.key, s.name)] || '';
            row[x.kind.name] = cells;
          }
          return { date: d.date, dow: dowOf(d.date), duties: row, ...(d.note ? { note: d.note } : {}) };
        }),
        ...(!days.length ? { note: book ? '이 달에는 당번이 아직 없습니다.' : '당번표 파일이 아직 없습니다.' } : {})
      };
    }
  },
  {
    name: 'weekly-plan',
    summary:
      '주간 업무 계획 보기(읽기 전용). date가 든 주(토·일이면 다음 주, 없으면 이번 주). days=요일마다 부서별 계획 글, note=기타(비고), missing=마감 뒤 안 쓴 부서. weeks=true면 저장된 주 목록도',
    level: 'teacher',
    params: {
      date: { type: 'string', desc: 'YYYY-MM-DD(없으면 오늘)' },
      weeks: { type: 'boolean', desc: 'true면 저장된 주(월요일) 목록도 돌려줌' }
    },
    run: async (ctx, a) => {
      const d = str(a, 'date') || isoDate();
      if (!validIso(d)) throw new ApiError(400, "'date'는 YYYY-MM-DD 모양이어야 합니다.");
      const monday = mondayOfIso(d);
      const s = ctx.data.settings;
      const depts = wpDepts(s).filter((x) => !x.off);
      const entries = await loadWeek(ctx.graph, ctx.data, monday);
      const rows = combinedRows(depts, entries);
      const dates = weekDates(monday);
      const item = (x: { deptId: string; tag: string; text: string }): { dept: string; tag: string; text: string } => ({
        dept: (depts.find((y) => y.id === x.deptId) || { name: x.tag }).name,
        tag: x.tag,
        text: x.text
      });
      let word: { file: string; url?: string } = { file: weekFileName(monday) };
      try {
        const it = await folderItem(ctx.graph, await wordFolder(ctx.graph, ctx.data), weekRelPath(monday));
        if (it) word = { file: word.file, url: it.webUrl };
      } catch {
        /* Word 주소는 못 찾아도 내용은 돌려준다 */
      }
      const wantWeeks = a.weeks === true || a.weeks === 'true';
      return {
        monday,
        range: weekRangeText(monday),
        schoolYear: schoolYearOf(monday),
        depts: depts.map((x) => x.name),
        days: dates.map((date, i) => ({ date, label: dayLabel(monday, i), items: rows.days[i].map(item) })),
        note: rows.note.map(item),
        missing: missingDepts(s, monday, entries).map((x) => x.name),
        word,
        ...(wantWeeks ? { weeks: await listWeeks(ctx.graph, ctx.data.settingsLoc).catch(() => []) } : {}),
        ...(Object.keys(entries).length ? {} : { info: '이 주에는 아직 쓴 부서가 없습니다.' })
      };
    }
  },
  {
    name: 'send-chat',
    summary: '선생님께 Teams 1:1 채팅 보내기(내 이름으로). to: 이메일 또는 이름 목록(같은 분은 한 번만, 나 자신은 빠짐)',
    level: 'teacher',
    feature: 'chat',
    write: true,
    params: {
      to: { type: 'array', items: 'string', desc: '받는 선생님(이메일 또는 정확한 이름)', required: true },
      text: { type: 'string', desc: '보낼 글(줄바꿈 가능)', required: true },
      important: { type: 'boolean', desc: '중요 표시' }
    },
    run: async (ctx, a) => {
      const to = list(a, 'to');
      const text = str(a, 'text', true);
      const important = bool(a, 'important', false);
      if (!to.length) throw new ApiError(400, "'to'에 받는 선생님을 적어 주세요.");
      if (to.length > 50) throw new ApiError(400, '한 번에 50명까지 보낼 수 있습니다.');
      // 보내기 전에 크기부터(Teams 한 통 한도를 넘으면 아무에게도 보내지 않음, M-18)
      const html = messageHtml(text);
      const big = chatSizeProblem(html);
      if (big) throw new ApiError(413, big);
      // 같은 분을 이메일·이름으로 두 번 적어도 한 번만, 나 자신은 뺀다(나와의 1:1 대화는 만들 수 없음)
      const people: ITeacher[] = [];
      let self = false;
      for (const w of to) {
        const t = await resolveTeacher(ctx, w);
        if (t.id === ctx.data.me.id || sameEmail(t.email, ctx.myEmail) || sameEmail(t.upn || '', ctx.myEmail)) self = true;
        else if (!people.some((p) => p.id === t.id)) people.push(t);
      }
      if (!people.length) throw new ApiError(400, self ? '나 자신에게는 1:1 채팅을 보낼 수 없습니다. 받는 분을 적어 주세요.' : "'to'에 받는 선생님을 적어 주세요.");
      const sent: string[] = [];
      const failed: { to: string; error: string }[] = [];
      for (const t of people) {
        try {
          await ctx.graph.sendOneOnOne(ctx.data.me.id, t.id, html, [], important ? 'high' : 'normal');
          sent.push(`${t.displayName}(${t.email})`);
        } catch (e) {
          failed.push({ to: t.email, error: publicError(e, '보내지 못했습니다. 잠시 뒤에 다시 해 주세요.') });
        }
      }
      return { sent, failed, ...(self ? { note: '나 자신은 받는 분에서 뺐습니다.' } : {}) };
    }
  },
  {
    name: 'chats-recent',
    summary: '최근 1:1 채팅 목록(미리 보기)',
    level: 'teacher',
    feature: 'chat',
    run: async (ctx) => {
      const recents = await new DirectChat(ctx.graph, ctx.data.me.id).recents();
      const all = await teachers(ctx);
      return recents.map((r) => {
        const t = all.find((x) => x.id === r.userId);
        return { with: t ? `${t.displayName}(${t.email})` : r.userId, at: r.at, preview: r.preview, fromMe: r.fromMe, unread: r.unread };
      });
    }
  },
  {
    name: 'chat-messages',
    summary: '한 선생님과의 1:1 채팅 최근 글',
    level: 'teacher',
    feature: 'chat',
    params: { with: { type: 'string', desc: '선생님 이메일 또는 이름', required: true } },
    run: async (ctx, a) => {
      const t = await resolveTeacher(ctx, str(a, 'with', true));
      // 읽기 작업이라 대화방을 새로 만들지 않는다(M-19): 이미 있는 1:1 대화만 찾아 읽는다
      const chatId = await existingChat(ctx, t.id);
      if (!chatId) return [];
      return (await new DirectChat(ctx.graph, ctx.data.me.id).messages(chatId)).items;
    }
  },
  {
    name: 'circulars',
    summary: '회람 목록(내가 받은·보낸 회람과 확인 현황)',
    level: 'teacher',
    feature: 'circular',
    params: { limit: { type: 'integer', desc: '몇 개(기본 20, 최대 50)' } },
    run: async (ctx, a) => {
      const store = new CircularStore(ctx.graph, ctx.data.settingsLoc);
      const me = ctx.myEmail;
      // 앱과 같은 store.list(keep): 남의 회람이 많아도 나에게 온·내가 보낸 회람을 limit개까지 찾는다(M-10)
      const r = await store.list(listLimit(a), (s) => isRecipient(s.c, me) || s.c.byEmail.toLowerCase() === me, LIST_SCAN_MAX);
      return r.items.map((s) => ({
        id: s.c.id,
        title: s.c.title,
        body: s.c.body,
        by: s.c.by,
        at: s.c.at,
        due: s.c.due,
        closed: !!s.c.closed,
        files: s.c.files.map((f) => f.name),
        sentByMe: s.c.byEmail.toLowerCase() === me,
        confirmedByMe: hasConfirmed(s, me),
        confirmed: s.receipts.length,
        recipients: s.c.to.length
      }));
    }
  },
  {
    name: 'circular-confirm',
    summary: '회람 확인 표시(내 이름으로)',
    level: 'teacher',
    feature: 'circular',
    write: true,
    params: { id: { type: 'string', desc: '회람 id', required: true } },
    run: async (ctx, a) => {
      const s = await new CircularStore(ctx.graph, ctx.data.settingsLoc).confirm(itemId(a, 'id', '회람'), personOf(ctx));
      return { id: s.c.id, receipts: s.receipts.length };
    }
  },
  {
    name: 'polls',
    summary: '투표 목록(내가 받은 투표, 내 응답, 결과를 볼 수 있으면 결과)',
    level: 'teacher',
    feature: 'chat',
    params: { limit: { type: 'integer', desc: '몇 개(기본 20, 최대 50)' } },
    run: async (ctx, a) => {
      const store = new PollStore(ctx.graph, ctx.data.settingsLoc);
      const me = ctx.myEmail;
      // 앱과 같은 store.list: 나에게 온·내가 만든 투표만 limit개까지(M-10), 내 응답은 내 응답 파일만 읽어 채우고(me),
      // 결과를 볼 수 있는 투표만 응답 내용까지 읽는다(full, M-6)
      const r = await store.list(listLimit(a), {
        keep: (s) => isVoter(s.p, me) || isOwner(s.p, me),
        me,
        full: (s) => canSeeResults(s, me, ctx.access.admin),
        maxScan: LIST_SCAN_MAX
      });
      return r.items.map((s) => {
        const mine = myVote(s, me);
        return {
          id: s.p.id,
          question: s.p.question,
          options: s.p.options.map((text, i) => ({ no: i, text })),
          multi: s.p.multi,
          by: s.p.by,
          due: s.p.due,
          open: isOpen(s.p),
          voted: !!mine,
          myChoices: mine && mine.choices,
          tally: s.full && canSeeResults(s, me, ctx.access.admin) ? tally(s) : undefined
        };
      });
    }
  },
  {
    name: 'poll-vote',
    summary: '투표하기. choices: 고른 보기 번호(0부터)',
    level: 'teacher',
    feature: 'chat',
    write: true,
    params: { id: { type: 'string', desc: '투표 id', required: true }, choices: { type: 'array', items: 'integer', desc: '보기 번호(0부터)', required: true } },
    run: async (ctx, a) => {
      const store = new PollStore(ctx.graph, ctx.data.settingsLoc);
      const p = await store.meta(itemId(a, 'id', '투표'));
      if (!p) throw new ApiError(404, '그 투표를 찾지 못했습니다.');
      if (!isVoter(p, ctx.myEmail)) throw new ApiError(403, '이 투표의 대상이 아닙니다.');
      if (!isOpen(p)) throw new ApiError(409, '마감된 투표입니다.');
      const choices = cleanChoices(p, choiceArgs(a, 'choices', p.options.length, !!p.multi));
      if (!choices.length) throw new ApiError(400, '고른 보기가 없습니다.');
      await store.vote(p, personOf(ctx), choices);
      return { id: p.id, choices };
    }
  },
  {
    name: 'trainings',
    summary: '연수증 낼 연수(올해 열린 연수)와 내 제출 여부. forMe=false는 대상이 아니어도 스스로 낼 수 있는 연수',
    level: 'teacher',
    feature: 'training',
    params: {
      year: { type: 'integer', desc: '학년도(기본 올해)' },
      ahead: { type: 'boolean', desc: '다음 학년도로 미리 등록한 연수도 함께(기본 false)' }
    },
    run: async (ctx, a) => {
      const store = new TrainingStore(ctx.graph, ctx.data.settingsLoc, ctx.data.driveId);
      const year = int(a, 'year', currentSchoolYear());
      const r = await store.listOpen(year);
      const allEmails = await trainingAllEmails(ctx);
      const today = isoDate();
      const forMe = (s: (typeof r.items)[number]): boolean => isTarget(s.t, ctx.myEmail, allEmails) || !!submittedAt(s, ctx.myEmail);
      // listOpen은 다음 학년도 '미리' 연수도 붙여 준다: 기본은 고른 학년도(와 아직 열린 지난 학년도)만
      const ahead = bool(a, 'ahead', false);
      return r.items
        .filter((s) => ahead || !(typeof s.t.year === 'number' && s.t.year > year))
        .filter((s) => forMe(s) || s.t.target === 'all')
        .map((s) => ({
          ...(startedBy(s.t, today) ? {} : { notStarted: true }),
          forMe: forMe(s),
          id: s.t.id,
          title: s.t.title,
          dept: s.t.deptName,
          required: s.t.required,
          start: s.t.start,
          end: s.t.end,
          desc: s.t.desc,
          link: s.t.link,
          closed: !!s.t.closed,
          myStatus: statusOf(s, ctx.myEmail)
        }));
    }
  },
  {
    name: 'rooms',
    summary: '특별실 목록',
    level: 'teacher',
    feature: 'rooms',
    run: async (ctx) => visibleRooms(ctx.data.settings.rooms && ctx.data.settings.rooms.list).map((r) => ({ id: r.id, name: r.name, desc: r.desc }))
  },
  {
    name: 'room-week',
    summary: '특별실 한 주 예약 현황(date가 든 주)',
    level: 'teacher',
    feature: 'rooms',
    params: { room: { type: 'string', desc: '특별실 id(rooms 결과)', required: true }, date: { type: 'string', desc: 'YYYY-MM-DD' } },
    run: async (ctx, a) => new RoomStore(ctx.graph, ctx.data.settingsLoc).week(str(a, 'room', true), mondayOf(date(a, 'date')))
  },
  {
    name: 'room-book',
    summary: '특별실 예약(내 이름으로)',
    level: 'teacher',
    feature: 'rooms',
    write: true,
    params: {
      room: { type: 'string', desc: '특별실 id', required: true },
      date: { type: 'string', desc: 'YYYY-MM-DD', required: true },
      period: { type: 'integer', desc: '교시', required: true },
      what: { type: 'string', desc: '무엇(예: 2-3 과학 실험)', required: true }
    },
    run: async (ctx, a) => {
      const store = new RoomStore(ctx.graph, ctx.data.settingsLoc);
      // 예약 직전에 지금 저장된 특별실 설정을 다시 읽는다(서버가 들고 있는 설정은 묶음이라 관리자가 방을 숨겨도 늦게 반영됨).
      // 저장소에도 같은 설정을 넘겨 숨긴 방·교시 끝 시각을 판정하게 한다(앱 RoomsView와 같게)
      const fresh = await peekSettings(ctx.graph, ctx.data.settingsLoc).catch(() => undefined);
      const rs = (fresh && fresh.rooms) || ctx.data.settings.rooms;
      store.settings = rs;
      store.freshSettings = async () => rs;
      const roomId = str(a, 'room', true);
      const room = ((rs && rs.list) || []).find((r) => r.id === roomId);
      if (!room) throw new ApiError(404, `'${roomId}' 특별실이 없습니다. rooms 결과의 id를 써 주세요.`);
      const period = int(a, 'period');
      const max = periodsOf(rs);
      if (period < 1 || period > max) throw new ApiError(400, `'period'는 1부터 ${max}까지입니다.`);
      const what = str(a, 'what', true);
      if (what.length > ROOM_WHAT_MAX) throw new ApiError(400, `'what'은 ${ROOM_WHAT_MAX}자까지 적을 수 있습니다.`);
      // byId: 계정 메일이 바뀌어도 앱 '내 예약'에서 내 예약으로 보이게(M-28, 앱 예약과 같은 모양)
      return store.book(roomId, date(a, 'date'), period, { by: ctx.myName, byEmail: ctx.myEmail, byId: ctx.data.me.id, what, at: new Date().toISOString() });
    }
  },
  {
    name: 'room-mine',
    summary: '특별실 › 내 예약: 오늘부터 앞으로 잡힌 내 예약(숨긴 특별실 포함). 취소는 room-cancel에 room·date·period',
    level: 'teacher',
    feature: 'rooms',
    run: async (ctx) => {
      const store = new RoomStore(ctx.graph, ctx.data.settingsLoc);
      const rooms = (ctx.data.settings.rooms && ctx.data.settings.rooms.list) || [];
      const today = isoDate();
      const start = mondayOf(today);
      const me = { email: ctx.myEmail, id: ctx.data.me.id };
      const out: { room: string; roomName: string; date: string; dow: string; period: number; what: string; bookedAt: string }[] = [];
      const failed: string[] = [];
      // 앱 '내 예약'과 같게: 특별실마다 예약 폴더 목록을 한 번 읽고 이번 주부터 있는 주 파일만 읽는다(R2C-20: 17주를 하나씩 묻지 않음)
      await pool(rooms, 4, async (r) => {
        try {
          const got = await store.weeksIn(r.id, start, '9999-12-31');
          got.failed.forEach((w) => failed.push(`${r.name} ${w} 주`));
          for (const w of got.weeks)
            for (const key of Object.keys(w.slots)) {
              const b = w.slots[key];
              const sl = splitSlot(key);
              if (isBooker(b, me) && sl.date >= today) out.push({ room: r.id, roomName: r.name, date: sl.date, dow: dowOf(sl.date), period: sl.period, what: b.what, bookedAt: b.at });
            }
        } catch {
          failed.push(r.name);
        }
      });
      out.sort((x, y) => (x.date !== y.date ? (x.date < y.date ? -1 : 1) : x.period - y.period));
      return {
        from: today,
        bookings: out,
        ...(failed.length ? { failed, note: `일부 특별실 예약을 읽지 못했습니다: ${failed.join(', ')}` } : !out.length ? { note: '앞으로 잡힌 내 예약이 없습니다.' } : {})
      };
    }
  },
  {
    name: 'room-cancel',
    summary: '특별실 예약 취소(내 예약만. 관리자용 키+관리자는 남의 예약도 취소하고 예약한 분께 채팅으로 알림). 지난 날 예약은 못 지움',
    level: 'teacher',
    feature: 'rooms',
    write: true,
    params: {
      room: { type: 'string', desc: '특별실 id', required: true },
      date: { type: 'string', desc: 'YYYY-MM-DD', required: true },
      period: { type: 'integer', desc: '교시', required: true },
      reason: { type: 'string', desc: '(관리자가 남의 예약을 취소할 때) 예약한 분께 알릴 까닭' }
    },
    run: async (ctx, a) => {
      const store = new RoomStore(ctx.graph, ctx.data.settingsLoc);
      const roomId = str(a, 'room', true);
      const day = date(a, 'date');
      const period = int(a, 'period');
      // 지난 날 예약은 지우지 않는다(사용 기록이 사라지지 않게)
      if (day < isoDate()) throw new ApiError(409, '지난 날 예약은 취소할 수 없습니다.');
      const b: IBooking | undefined = (await store.week(roomId, mondayOf(day))).slots[slotKey(day, period)];
      if (!b) throw new ApiError(404, '그 칸에 예약이 없습니다(이미 취소됨).');
      const mine = isBooker(b, { email: ctx.myEmail, id: ctx.data.me.id });
      // 남의 예약 취소는 관리자용 키 + 지금 앱 관리자일 때만(선생님용 키로는 내 예약만)
      if (!mine && !(ctx.access.admin && ctx.keyRole === 'admin')) {
        throw new ApiError(403, ctx.access.admin ? '남의 예약 취소는 관리자용 키로만 할 수 있습니다.' : '내 예약만 취소할 수 있습니다.');
      }
      // 본 그 예약일 때만 지운다(그사이 다른 분이 새로 잡았으면 지우지 않음)
      const w = await store.cancel(roomId, day, period, { byEmail: b.byEmail, at: b.at, byId: b.byId });
      if (!w.removed) {
        // 저장이 겹쳐 다시 시도하는 사이 이미 비었으면(내 취소가 먼저 저장됐을 수 있음, R2C-8) 실패로 답하지 않는다
        if (!w.slots[slotKey(day, period)])
          return { ...w, removed: true, notified: false, note: mine ? '예약이 취소되어 있습니다.' : `예약이 취소되어 있습니다. 다만 누가 먼저 취소했는지 알 수 없어 ${b.by} 선생님께 알리지 않았습니다. 필요하면 직접 알려 주세요.` };
        throw new ApiError(409, '그사이 다른 선생님 예약으로 바뀌었습니다. room-week로 다시 확인해 주세요.');
      }
      if (mine) return { ...w, notified: false };
      // 관리자가 남의 예약을 취소: 앱과 같이 예약한 선생님께 1:1 채팅(실패해도 취소는 그대로)
      const rooms = (ctx.data.settings.rooms && ctx.data.settings.rooms.list) || [];
      const roomName = (rooms.find((r) => r.id === roomId) || { name: roomId }).name;
      const html = adminCancelHtml({ room: roomName, date: day, period, admin: ctx.myName, reason: str(a, 'reason') || undefined, booking: b, appName: '대진고 편의 기능' });
      try {
        await sendCancelNotice(ctx.graph, ctx.data.me.id, b, html, { homonyms: appHomonyms(ctx.data), ...homonymKnown(ctx.data) });
        return { ...w, notified: true };
      } catch (e) {
        const why = e instanceof HomonymNoticeError ? HOMONYM_NOTICE_MSG : publicError(e, '채팅을 보내지 못함');
        return { ...w, notified: false, note: `예약은 취소했습니다. 다만 ${b.by} 선생님께 알리지 못했습니다(${why}). 직접 알려 주세요.` };
      }
    }
  },
  {
    name: 'my-class',
    summary: '내 담임 반 학생 명단(name은 학생 시트 이름). email=MS 계정, senAccount=센스쿨 계정(있을 때만)',
    level: 'teacher',
    feature: 'myclass',
    run: async (ctx) => {
      needRoster(ctx, 'homerooms');
      if (!ctx.access.myClasses.length) throw new ApiError(404, '담임 반이 없습니다.');
      // 앱 우리 반과 같게: 학적변동(전입·전출)을 반영하고, 명단에 계정이 없는 학생은 학교 계정에서 찾는다
      const out: { grade: number; cls: number; num: number; name: string; email?: string; senAccount?: string; acctFound?: boolean }[] = [];
      const notes: string[] = [];
      for (const k of ctx.access.myClasses) {
        const [g, c] = k.split('-').map(Number);
        const r = await classRoster(ctx, g, c);
        // 정식 이름(비고)은 답에 넣지 않는다(10회차 R10F-7)
        r.list.forEach((s) => out.push({ grade: s.grade, cls: s.cls, num: s.num, name: s.name, email: s.email, ...(s.senAccount ? { senAccount: s.senAccount } : {}), ...(s.acctFound ? { acctFound: true } : {}) }));
        r.notes.forEach((n) => notes.indexOf(n) < 0 && notes.push(n));
      }
      return notes.length ? { students: out, notes } : out;
    }
  },
  {
    name: 'class-reports',
    summary: "우리 반 › 보고서(앱 표와 같은 세 상태). 활동마다 submitted=보고서 냄(✔), notSubmitted=미제출 표시(활동은 했지만 보고서 안 냄, 🙋), noRecord=기록 없음(참여기록에 줄이 없음, −. '미제출'이라고 말하지 말 것). done=낸 학생 수. files=낸 파일 링크, folders=반 폴더의 활동 폴더(파일 수), logUrl=참여기록 엑셀",
    level: 'teacher',
    feature: 'myclass',
    params: {
      class: { type: 'string', desc: '학년-반(담임 반이 둘 이상일 때, 예: 2-3)' },
      year: { type: 'integer', desc: '학년도(올해 또는 지난해, 기본 올해)' },
      activity: { type: 'string', desc: '이 활동만(이름 일부)' }
    },
    run: async (ctx, a) => {
      subTabOpen(ctx, 'homeroomTab', '우리 반 › 보고서');
      const hr = pickHomeroom(ctx, str(a, 'class'), ctx.keyRole === 'admin' && ctx.access.admin);
      const thisYear = currentSchoolYear();
      const year = int(a, 'year', thisYear);
      if (year !== thisYear && year !== thisYear - 1) throw new ApiError(400, `학년도는 ${thisYear} 또는 ${thisYear - 1}만 볼 수 있습니다.`);
      const rows = await readLog(ctx.graph, ctx.data.driveId, ctx.cfg.rootFolder, year, hr);
      // 지난 학년도는 올해 반 명단과 학번이 맞지 않으므로 그해 참여기록으로 명단을 만든다(C-13)
      const lastYear = year !== thisYear;
      const roster = lastYear ? rosterFromLog(rows, hr.grade, hr.cls) : (await classRoster(ctx, hr.grade, hr.cls)).list;
      const m = reportMatrix(roster, rows);
      const want = str(a, 'activity').replace(/\s/g, '');
      const activities = want ? m.activities.filter((x) => x.name.replace(/\s/g, '').indexOf(want) >= 0) : m.activities;
      // 앱 '활동 목록' 탭과 같은 것: 반 폴더 안 활동 폴더(최근 바뀐 순)와 파일 수, 참여기록 엑셀
      let folderUrl: string | undefined;
      let logUrl: string | undefined;
      let folders: { name: string; files: number; modified?: string; url?: string }[] | undefined;
      try {
        const it = await ctx.graph.getItemByPath(ctx.data.driveId, await classFolderPath(ctx.graph, ctx.data.driveId, ctx.cfg.rootFolder, year, hr));
        folderUrl = it && it.webUrl;
        if (it) {
          const kids = await ctx.graph.listChildren(ctx.data.driveId, it.id);
          const log = kids.find((k) => !!k.file && /참여기록\.xlsx$/.test(k.name));
          logUrl = log && log.webUrl;
          folders = kids
            .filter((k) => !!k.folder && (!want || k.name.replace(/\s/g, '').indexOf(want) >= 0))
            .sort((x, y) => String(y.lastModifiedDateTime || '').localeCompare(String(x.lastModifiedDateTime || '')))
            .map((k) => ({
              name: k.name,
              files: (k.folder && k.folder.childCount) || 0,
              ...(k.lastModifiedDateTime ? { modified: k.lastModifiedDateTime } : {}),
              ...(k.webUrl ? { url: k.webUrl } : {})
            }));
        }
      } catch {
        folderUrl = undefined;
      }
      return {
        class: `${hr.grade}-${hr.cls}`,
        year,
        students: m.students,
        activities,
        ...(m.notInRoster ? { notInRoster: m.notInRoster } : {}),
        ...(m.noStudentId ? { noStudentId: m.noStudentId } : {}),
        ...(folders ? { folders } : {}),
        ...(folderUrl ? { folderUrl } : {}),
        ...(logUrl ? { logUrl } : {}),
        ...(!m.activities.length
          ? { note: `아직 ${year}학년도 참여기록이 없습니다.` }
          : lastYear
            ? { note: `${year}학년도는 그해 참여기록에 나온 학번·이름으로 명단을 만들었습니다(기록이 하나도 없는 학생은 빠짐).` }
            : {})
      };
    }
  },
  {
    name: 'class-teachers',
    summary: "우리 반 › 수강·선생님. 기본은 선생님별(우리 반 학생이 듣는 수업·동아리 선생님과 듣는 학생). student에 번호·학번·이름을 주면 그 학생이 듣는 수업·선생님·강의실(학생별)",
    level: 'teacher',
    feature: 'myclass',
    params: {
      class: { type: 'string', desc: '학년-반(담임 반이 둘 이상일 때, 예: 2-3)' },
      student: { type: 'string', desc: '이 학생만(번호 3·학번 20103·이름)' }
    },
    run: async (ctx, a) => {
      const hr = pickHomeroom(ctx, str(a, 'class'), ctx.keyRole === 'admin' && ctx.access.admin);
      const roster = (await classRoster(ctx, hr.grade, hr.cls)).list;
      const tt = ctx.data.timetable;
      const notes: string[] = [];
      if (!tt) notes.push(`수업 명단(담당 수업·수강)을 읽지 못해 수업 선생님을 알 수 없습니다${ctx.data.timetableError ? `: ${ctx.data.timetableError}` : '.'}`);
      let clubs: Awaited<ReturnType<typeof readClubs>> | undefined;
      try {
        // 앱 우리 반과 같은 학년도(rosterYearFor: 새 학년도 바꾸기 기록과 학생 통합 자료 수강 시트의 학년도로 정함).
        // 3월이 됐는데 '학생' 시트가 아직 지난 학년도 명단이면 새 학년도 동아리를 앱 설정 폴더 파일에서 읽는다
        clubs = await readClubs(ctx.graph, ctx.data.settingsLoc, rosterYearFor(ctx.data).year, studentClubRoster(ctx.graph, ctx.cfg, ctx.data));
        if (!clubs) notes.push('학생 동아리 편성이 아직 없어 동아리 선생님은 빠졌습니다.');
      } catch {
        notes.push('동아리 목록·편성을 읽지 못해 동아리 선생님이 빠졌습니다.');
      }
      const clubList = clubs ? clubs.list : [];
      const want = str(a, 'student');
      if (want) {
        const s = pickStudents(roster, [want])[0];
        const lines = studentLines(tt, toStudentId(s), clubList);
        return {
          class: `${hr.grade}-${hr.cls}`,
          student: { num: s.num, name: s.name, id: toStudentId(s) },
          courses: lines.map((l) => ({ kind: l.kind, block: l.kind === 'club' ? '동아리' : l.course ? l.course.block : '', subject: l.subject, label: l.label, teacher: l.teacher, ...(l.room ? { room: l.room } : {}) })),
          ...(!lines.length ? { note: '수강 명단에 이 학생 수업이 없습니다(1학년·전입생은 반 시간표를 보세요).' } : {}),
          ...(notes.length ? { notes } : {})
        };
      }
      let sched: Awaited<ReturnType<typeof loadSchedule>> | undefined;
      try {
        sched = await loadSchedule(ctx.graph, ctx.cfg, ctx.data);
      } catch {
        notes.push('시간표를 읽지 못해 반 시간표로 채우는 선생님(1학년·전입생 수업)은 빠졌을 수 있습니다.');
      }
      const ids = roster.map((s) => toStudentId(s));
      const row = sched ? classRow(sched.cls, hr.grade, hr.cls) : undefined;
      const teacherNames = sched && sched.teacher ? sched.teacher.rows.map((r) => r.name) : [];
      const label = (id: string): string => {
        const s = roster.find((x) => toStudentId(x) === id);
        return s ? `${s.num} ${s.name}` : id;
      };
      const list = classTeachers(tt, ids, clubList, row, teacherNames);
      return {
        class: `${hr.grade}-${hr.cls}`,
        students: roster.length,
        teachers: list.map((t) => ({
          name: t.name,
          ...(t.email ? { email: t.email } : {}),
          duties: t.duties.map((d) => ({
            kind: d.kind,
            subject: d.subject,
            label: d.label,
            count: d.students.length,
            students: d.students.length === roster.length ? '반 전체' : d.students.map(label)
          }))
        })),
        ...(!list.length ? { note: '우리 반 학생이 듣는 수업을 찾지 못했습니다.' } : {}),
        ...(notes.length ? { notes } : {})
      };
    }
  },
  {
    name: 'course-overview',
    summary: '수업 조회 › 한눈에 보기(학년 전체 요약): 학생·반·선택 수업·블록·선생님 수, blocks=블록별(수업 수·듣는 학생·한 수업 평균·최소·최대), subjects=과목별(학생 많은 순), classBlocks=반×블록(그 반 학생들이 그 블록에서 듣는 서로 다른 수업 수·학생 수)',
    level: 'teacher',
    feature: 'lookup',
    params: { grade: { type: 'integer', desc: '학년(1~3)', required: true } },
    run: async (ctx, a) => {
      const tt = ctx.data.timetable;
      if (!tt) throw new ApiError(404, `수업·분반 정보를 읽지 못했습니다${ctx.data.timetableError ? `: ${ctx.data.timetableError}` : '.'}`);
      const grade = int(a, 'grade');
      const list = electives(tt, grade);
      const students = tt.students.filter((s) => s.grade === grade);
      const classes = students.map((s) => s.cls).filter((v, i, arr) => arr.indexOf(v) === i);
      const teachers = list.reduce((acc: string[], c) => acc.concat(splitTeachers(c.teacher)), []).filter((t, i, arr) => !!t && arr.indexOf(t) === i);
      const blocks = blockSummary(list);
      const m = classBlockMatrix(tt, grade);
      return {
        grade,
        totals: { students: students.length, classes: classes.length, electives: list.length, blocks: blocks.length, teachers: teachers.length },
        blocks,
        subjects: subjectSummary(list),
        classBlocks: m.classes.map((cls) => ({ class: `${grade}-${cls}`, blocks: m.blocks.map((b) => ({ block: b, ...m.cell(cls, b) })) })),
        ...(!list.length ? { note: `${grade}학년 선택 수업(담당 수업)이 없습니다.` } : {})
      };
    }
  },
  {
    name: 'class-setuk-asks',
    summary: '우리 반 › 세특 부탁 현황: 전출·전학 학생 세특을 부탁한 선생님마다 ✅ 작성했어요를 눌렀는지(done)·아직인지(pending). late=마감이 지났는데 아직인 선생님이 있음',
    level: 'teacher',
    feature: 'myclass',
    params: {
      class: { type: 'string', desc: '학년-반(담임 반이 둘 이상일 때)' },
      year: { type: 'integer', desc: '학년도(기본 올해)' }
    },
    run: async (ctx, a) => {
      const hr = pickHomeroom(ctx, str(a, 'class'), ctx.keyRole === 'admin' && ctx.access.admin);
      const r = await new SetukAskStore(ctx.graph, ctx.data.settingsLoc).ofClass(hr.grade, hr.cls, int(a, 'year', currentSchoolYear()));
      const today = isoDate();
      return {
        class: `${hr.grade}-${hr.cls}`,
        asks: r.items.map((st) => {
          const p = askProgress(st);
          return {
            id: st.ask.id,
            student: st.ask.student,
            kind: st.ask.kind,
            ...(st.ask.date ? { date: st.ask.date } : {}),
            due: st.ask.due,
            late: p.pending.length > 0 && st.ask.due < today,
            from: st.ask.from.name,
            done: p.done.map((t) => ({ name: t.name, subjects: t.subjects, at: t.at })),
            pending: p.pending.map((t) => ({ name: t.name, subjects: t.subjects }))
          };
        }),
        ...(r.failed ? { failed: r.failed } : {}),
        ...(!r.items.length ? { note: '아직 보낸 세특 부탁이 없습니다.' } : {})
      };
    }
  },
  {
    name: 'class-setuk-ask-delete',
    summary: '우리 반 세특 부탁 기록 지우기(받은 선생님 처음 화면에서도 사라짐, 이미 간 채팅은 그대로). id는 class-setuk-asks에서',
    level: 'teacher',
    feature: 'myclass',
    write: true,
    params: {
      id: { type: 'string', desc: '부탁 id(class-setuk-asks 결과)', required: true },
      class: { type: 'string', desc: '학년-반(담임 반이 둘 이상일 때)' }
    },
    run: async (ctx, a) => {
      const hr = pickHomeroom(ctx, str(a, 'class'), ctx.keyRole === 'admin' && ctx.access.admin);
      const id = str(a, 'id', true);
      const c = askClass(id);
      if (!c || c.grade !== hr.grade || c.cls !== hr.cls) throw new ApiError(403, `${hr.grade}학년 ${hr.cls}반의 세특 부탁이 아닙니다.`);
      const n = await new SetukAskStore(ctx.graph, ctx.data.settingsLoc).remove(id);
      if (!n) throw new ApiError(404, '그 세특 부탁을 찾지 못했습니다(이미 지워졌을 수 있음).');
      audit('myclass', '세특 부탁 지우기', 1, `${hr.grade}-${hr.cls} (API)`);
      return { id, removed: n };
    }
  },
  {
    name: 'setuk-asks-mine',
    summary: '나에게 온 세특 부탁(처음 화면 ✍️ 세특 부탁 칸): 반·학생·과목·마감과 내가 ✅ 작성했어요를 눌렀는지(doneAt)',
    level: 'teacher',
    params: { all: { type: 'boolean', desc: '작성 표시한 것도(기본: 아직 안 쓴 것만)' } },
    run: async (ctx, a) => {
      const upn = (ctx.data.me.userPrincipalName || '').toLowerCase();
      const r = await new SetukAskStore(ctx.graph, ctx.data.settingsLoc).mine([ctx.myEmail, upn], currentSchoolYear());
      const today = isoDate();
      const all = bool(a, 'all', false);
      return r.items
        .filter((x) => all || !x.doneAt)
        .map((x) => ({
          id: x.id,
          class: `${x.grade}-${x.cls}`,
          student: x.student.name,
          kind: x.kind,
          subjects: x.subjects,
          due: x.due,
          late: !x.doneAt && x.due < today,
          from: x.from.name,
          ...(x.doneAt ? { doneAt: x.doneAt } : {})
        }));
    }
  },
  {
    name: 'setuk-ask-done',
    summary: '나에게 온 세특 부탁에 ✅ 작성했어요 표시(done=false면 되돌리기). id는 setuk-asks-mine에서',
    level: 'teacher',
    write: true,
    params: {
      id: { type: 'string', desc: '부탁 id', required: true },
      done: { type: 'boolean', desc: '작성했어요(기본 true), false=되돌리기' }
    },
    run: async (ctx, a) => {
      const id = str(a, 'id', true);
      const upn = (ctx.data.me.userPrincipalName || '').toLowerCase();
      const me = { name: ctx.myName, email: ctx.myEmail, alt: upn };
      const store = new SetukAskStore(ctx.graph, ctx.data.settingsLoc);
      if (!bool(a, 'done', true)) {
        await store.undoDone(id, me);
        return { id, done: false };
      }
      let at: string;
      try {
        at = await store.markDone(id, me);
      } catch (e) {
        throw new ApiError(400, e instanceof Error ? e.message : String(e));
      }
      const c = askClass(id);
      audit('myclass', '세특 작성했어요', 1, `${c ? `${c.grade}-${c.cls}` : ''} (API)`);
      return { id, done: true, at };
    }
  },
  {
    name: 'class-password-reset',
    summary: '우리 반 학생 계정 비밀번호 바꾸기(담임 반 학생만). 새 비밀번호는 저장하지 않음',
    level: 'teacher',
    feature: 'myclass',
    write: true,
    secret: ['password'],
    params: {
      students: { type: 'array', items: 'string', desc: "번호(3)·학번(20103)·이름, 또는 '전체'. 이름 일부로만 맞으면 409로 번호를 다시 물음", required: true },
      password: { type: 'string', desc: '새 비밀번호(8자 이상, 대·소문자·숫자·기호 중 3가지). 본문(JSON)으로만', required: true },
      mustChange: { type: 'boolean', desc: '다음 로그인 때 학생이 직접 바꾸게(기본 true, 앱 추천과 같음)' },
      class: { type: 'string', desc: '학년-반(담임 반이 둘 이상일 때)' },
      includeFound: {
        type: 'boolean',
        desc: '명단에 없어 학교 계정에서 찾아 붙인 학생(acctFound)도 바꾸기. 다른 학생 계정일 수 있어 기본은 뺌 — 담임이 계정 주소를 확인한 뒤에만 true'
      }
    },
    run: async (ctx, a) => {
      const hr = pickHomeroom(ctx, str(a, 'class'));
      const roster = (await classRoster(ctx, hr.grade, hr.cls)).list;
      // 이름 일부로만 고른 학생은 비밀번호를 바꾸기 전에 409로 한 번 묻는다(10회차 R10C-4)
      const picked = pickStudents(roster, list(a, 'students'), true);
      const pw = typeof a.password === 'string' ? a.password : '';
      const pwErr = checkPassword(pw);
      if (pwErr) throw new ApiError(400, pwErr);
      const noMail = picked.filter((s) => !s.email || s.email.indexOf('@') < 0);
      // 이름·학번으로 짐작해 찾은 계정은 이미 떠난 학생이나 이름이 비슷한 다른 학생 계정일 수 있다(C-6): 확인 없이 바꾸지 않는다
      const guessed = bool(a, 'includeFound', false) ? [] : picked.filter((s) => noMail.indexOf(s) < 0 && s.acctFound);
      const targets = picked.filter((s) => noMail.indexOf(s) < 0 && guessed.indexOf(s) < 0);
      const idErr = targets.map((s) => (checkPassword(pw, s.email) ? `${s.num}번 ${s.name}` : '')).filter((x) => !!x);
      if (idErr.length) throw new ApiError(400, `비밀번호에 학생 계정 이름이 들어 있습니다: ${idErr.join(', ')}`);
      const force = bool(a, 'mustChange', true);
      const r = targets.length ? await resetPasswords(ctx.graph, targets.map((s) => ({ email: s.email as string, name: s.name })), pw, force) : [];
      const okN = r.filter((x) => x.ok).length;
      if (r.length) audit('myclass', '학생 비밀번호 초기화', okN, `${hr.grade}-${hr.cls} (API)${r.length - okN ? ` 실패 ${r.length - okN}` : ''}`);
      const numOf = (email: string): number => (targets.find((s) => s.email === email) || { num: 0 }).num;
      return {
        class: `${hr.grade}-${hr.cls}`,
        changed: okN,
        mustChange: force,
        results: [
          ...r.map((x) => ({ num: numOf(x.email), name: x.name, ok: x.ok, ...(x.error ? { error: x.error } : {}) })),
          ...noMail.map((s) => ({ num: s.num, name: s.name, ok: false, error: '학교 계정을 찾지 못했습니다(관리자가 학적변동 계정에서 만들면 됩니다).' })),
          ...guessed.map((s) => ({
            num: s.num,
            name: s.name,
            ok: false,
            account: s.email,
            error: '명단에 계정이 없어 학교 계정에서 짐작해 찾은 주소입니다. 이 학생 계정이 맞는지 확인한 뒤 includeFound=true로 다시 하세요.'
          }))
        ].sort((x, y) => x.num - y.num),
        ...(isTestEnv() ? { test: '테스트 모드라 실제 비밀번호는 바꾸지 않았습니다.' } : {})
      };
    }
  },
  {
    name: 'courses',
    summary: '수업·분반 조회. q=학생(학번·이름·2-1-3)이면 그 학생 수업, mine=true면 내 수업, 아니면 grade(+block·subject)로 분반 명단. roster의 email은 MS 계정, senAccount는 센스쿨 계정(있을 때만)',
    level: 'teacher',
    feature: 'lookup',
    params: {
      q: { type: 'string', desc: '학생 학번·이름·학년-반-번호' },
      mine: { type: 'boolean', desc: '내가 가르치는 수업' },
      grade: { type: 'integer', desc: '학년' },
      block: { type: 'string', desc: "블록(A~H 또는 '공통')" },
      subject: { type: 'string', desc: '과목·선생님·교실 이름 일부' },
      withStudents: { type: 'boolean', desc: '수업마다 학생 명단도(기본: 수업이 3개 이하일 때만)' }
    },
    run: async (ctx, a) => {
      const tt = ctx.data.timetable;
      if (!tt) throw new ApiError(404, `수업·분반 정보를 읽지 못했습니다${ctx.data.timetableError ? `: ${ctx.data.timetableError}` : '.'}`);
      const q = str(a, 'q');
      if (q) {
        const hits = searchStudentsAll(tt, q);
        return {
          found: hits.length,
          students: hits.slice(0, 40).map((s) => ({
            id: s.id,
            name: s.name,
            class: `${s.grade}-${s.cls}`,
            num: s.num,
            courses: s.courses
              .slice()
              .sort((x, y) => blockOrder(x.block) - blockOrder(y.block) || x.section - y.section)
              .map((c) => ({ label: courseLabel(c), block: c.block, section: c.section, subject: c.subject, teacher: teacherText(c), room: c.room }))
          }))
        };
      }
      const mine = bool(a, 'mine', false);
      const grade = a.grade !== undefined && a.grade !== '' ? int(a, 'grade') : undefined;
      if (!mine && grade === undefined) throw new ApiError(400, "'q'(학생), 'mine'(내 수업) 또는 'grade'(학년) 가운데 하나를 적어 주세요.");
      const me = myTeacherName(ctx.data);
      const block = str(a, 'block').replace(/블록$/, '').toUpperCase();
      const text = str(a, 'subject').replace(/\s/g, '');
      const courses = tt.courses
        .filter((c) => (mine ? !!mineOf(c.teacher, me) : true) && (grade === undefined || c.grade === grade))
        .filter((c) => !block || c.block.toUpperCase() === block)
        .filter((c) => !text || (c.subject + c.short + c.teacher + c.room).replace(/\s/g, '').indexOf(text) >= 0)
        .sort((x, y) => x.grade - y.grade || blockOrder(x.block) - blockOrder(y.block) || x.section - y.section || (x.subject < y.subject ? -1 : 1));
      const withStudents = bool(a, 'withStudents', courses.length <= 3);
      return { found: courses.length, courses: courses.slice(0, 60).map((c) => courseOut(c, withStudents)), ...(tt.warnings.length ? { warnings: tt.warnings.slice(0, 5) } : {}) };
    }
  },
  {
    name: 'report-upload',
    summary: '보고서 올리기: 학생 보고서 파일을 반 폴더에 나눠 저장하고 참여기록에 적은 뒤 담임께 알림(앱과 같음). preview=true면 저장하지 않고 나눌 반만 보여 줌. 이름이 약하게 맞은 파일 등(check)은 confirm에 적어야 올림',
    level: 'teacher',
    feature: 'upload',
    write: true,
    maxBody: UPLOAD_BODY_MAX,
    params: {
      activity: { type: 'string', desc: '활동명(반 폴더 안 폴더 이름)', required: true },
      files: { type: 'array', items: 'file', desc: '[{ name: "1학년 4반/30415 홍길동.hwp", base64: "..." }] 파일 하나 10MB, 모두 15MB, 20개까지. zip·엑셀(반별로 나눔)도 됨', required: true },
      preview: { type: 'boolean', desc: '저장하지 않고 어느 반·학생으로 나뉘는지만. 한 번 확인할 파일은 check에 나옴' },
      confirm: {
        type: 'array',
        items: 'string',
        desc: '확인한 파일(preview의 check[].confirmAs: 보통 파일 이름, 같은 이름이 여럿이면 zip 안 경로). 이름이 약하게 맞았거나 학번이 명단에 없거나 겹친 파일은 여기 적은 것만 올림(앱에서 노란 글씨를 보고 고르는 것과 같음). zip 이름만 적으면 아무 파일도 확인되지 않음'
      },
      year: { type: 'integer', desc: '학년도(기본 올해)' },
      description: { type: 'string', desc: '활동 설명(참여기록에 적음)' },
      areas: { type: 'array', items: 'string', desc: '생기부 영역(자율, 진로, 행동특성 및 특이사항)' },
      remark: { type: 'string', desc: '비고' },
      notify: { type: 'boolean', desc: '담임 선생님께 채팅 알림(기본 true, 앱과 같음)' },
      note: { type: 'string', desc: '담임 알림에 덧붙일 말' }
    },
    run: async (ctx, a) => {
      // 학생 통합 자료를 읽지 못했으면 반을 정할 수 없으니 '반을 알 수 없음' 대신 까닭을 알린다
      needRoster(ctx);
      needRoster(ctx, 'homerooms');
      const activity = str(a, 'activity', true);
      if (!isUsableName(activity)) throw new ApiError(400, `활동명 '${activity}'에는 폴더 이름으로 쓸 수 있는 글자가 없습니다.`);
      const thisYear = currentSchoolYear();
      const year = int(a, 'year', thisYear);
      checkWritableYear(year, thisYear);
      const files = decodeFiles(a);
      const plan = await buildPlan(files.map(asFile), ctx.data.students);
      const hasHr = (i: IPlanItem): boolean => !!i.grade && !!i.cls && ctx.data.homerooms.some((h) => h.grade === i.grade && h.cls === i.cls);
      const placed = plan.items.filter(hasHr);
      const skipped = plan.items.filter((i) => !hasHr(i)).map((i) => ({ file: i.fileName, why: !i.grade || !i.cls ? '반을 알 수 없음' : '담임 명단에 없는 반' }));
      // 약하게 맞은 것 등은 확인(confirm)한 것만 올린다(R12C-11). 미리보기에는 check로 알린다
      const checks = uploadChecks(placed, list(a, 'confirm'));
      const stuText = (s: IPlanItem['students'][number]): string => `${toStudentId(s)} ${(s as IStudent).name || ''}`.trim();
      // confirm에 적을 값(confirmAs): 이름이 겹치지 않으면 파일 이름, 겹치면(zip 안 여러 폴더 등) 원래 경로(R13C-8)
      const check = checks.held.map((h) => ({
        file: h.item.fileName,
        ...(h.item.source !== h.item.fileName ? { source: h.item.source } : {}),
        confirmAs: h.sameName ? h.item.source : h.item.fileName,
        class: `${h.item.grade}-${h.item.cls}`,
        students: h.item.students.map(stuText),
        why: h.why
      }));
      const isPreview = bool(a, 'preview', false);
      const ready = isPreview ? placed : checks.ok;
      if (!isPreview)
        check.forEach((c) => skipped.push({ file: c.file, why: `확인 필요: ${c.why}. 학생이 맞으면 confirm에 '${c.confirmAs}'를 넣어 다시 보내 주세요` }));
      const byClass = new Map<string, { class: string; files: number; students: string[] }>();
      ready.forEach((i) => {
        const k = `${i.grade}-${i.cls}`;
        const g = byClass.get(k) || { class: k, files: 0, students: [] };
        g.files++;
        i.students.forEach((s) => {
          const t = stuText(s);
          if (g.students.indexOf(t) < 0) g.students.push(t);
        });
        byClass.set(k, g);
      });
      // 앱과 같은 안내: 다른 학년도를 골라도 반 나누기는 지금 명단으로 한다
      const yearNote =
        year !== thisYear
          ? { yearNote: `${year}학년도를 골랐습니다. 반 나누기는 지금 명단(${thisYear}학년도)의 반·담임·학번으로 하니 학년이 바뀐 학생은 다른 반으로 갈 수 있습니다. preview로 반을 꼭 확인하세요.` }
          : {};
      const planOut = { classes: Array.from(byClass.values()), ...(skipped.length ? { skipped } : {}), ...(plan.warnings && plan.warnings.length ? { warnings: plan.warnings } : {}), ...yearNote };
      if (isPreview) return { preview: true, activity, year, ...planOut, ...(check.length ? { check, checkNote: '이 파일은 학생이 맞는지 확인한 뒤 confirm에 check[].confirmAs(파일 하나를 가리키는 이름)를 넣어야 올라갑니다. zip 이름만 넣으면 확인되지 않습니다.' } : {}) };
      if (!ready.length)
        throw new ApiError(
          400,
          check.length
            ? `올릴 파일이 없습니다. 확인이 필요한 파일 ${check.length}개(${check.map((c) => c.confirmAs).slice(0, 5).join(', ')})는 학생이 맞으면 confirm에 그 이름을 넣어 다시 보내 주세요.`
            : '반을 정할 수 있는 파일이 없습니다. 파일 이름에 학번이나 학생 이름을 넣거나, 반 이름 폴더 경로를 name에 적어 주세요.'
        );
      const areas = list(a, 'areas').filter((x) => RECORD_AREAS.indexOf(x) >= 0);
      const meta: IActivityMeta = { description: str(a, 'description') || undefined, areas: areas.length ? areas : undefined, remark: str(a, 'remark') || undefined };
      const log: string[] = [];
      const onLog = (t: string, l?: string): void => {
        if (l === 'error' || l === 'warn') log.push(t);
      };
      const results = await runPlan(ready, { graph: ctx.graph, driveId: ctx.data.driveId, rootFolder: ctx.cfg.rootFolder, year, activity, homerooms: ctx.data.homerooms, me: ctx.data.me, meta, onLog });
      try {
        await backupOriginals(
          { graph: ctx.graph, driveId: ctx.data.driveId, rootFolder: ctx.cfg.rootFolder, year, activity, me: ctx.data.me, onLog },
          files.map((f) => ({ path: f.path, data: async () => f.data }))
        );
      } catch (e) {
        log.push(`원본 백업 실패: ${(e as Error).message}`);
      }
      if (bool(a, 'notify', true)) {
        await notifyTeachers(
          {
            graph: ctx.graph,
            homerooms: ctx.data.homerooms,
            me: ctx.data.me,
            note: str(a, 'note') || undefined,
            onLog,
            myClasses: ctx.access.myHomerooms,
            homonyms: appHomonyms(ctx.data),
            links: homonymLinks(ctx.data.settings)
          },
          [{ activity, meta, results }]
        );
      }
      audit('upload', '보고서 올림', results.length, `${activity} (${results.length}개 반, API)`);
      return {
        activity,
        year,
        classes: results.map((r) => ({
          class: `${r.grade}-${r.cls}`,
          teacher: r.teacher,
          uploaded: r.uploaded,
          ...(r.already ? { already: r.already } : {}),
          students: r.students,
          notified: r.notified === 'self' ? '내 반이라 보내지 않음' : r.notifySkipped ? '새 파일이 없어 보내지 않음' : r.notified,
          ...(r.folderUrl ? { folderUrl: r.folderUrl } : {}),
          ...(r.errors.length ? { errors: r.errors } : {})
        })),
        ...(skipped.length ? { skipped } : {}),
        ...yearNote,
        ...(log.length ? { problems: log.slice(0, 30) } : {})
      };
    }
  },
  {
    name: 'training-submit',
    summary: '연수증 내기(PDF·jpg·png). id는 trainings에서. mode=add면 낸 파일에 더 붙이기',
    level: 'teacher',
    feature: 'training',
    write: true,
    maxBody: UPLOAD_BODY_MAX,
    params: {
      id: { type: 'string', desc: '연수 id(trainings 결과)', required: true },
      files: { type: 'array', items: 'file', desc: '[{ name: "연수증.pdf", base64: "..." }] 파일 하나 10MB, 10개까지', required: true },
      mode: { type: 'string', desc: "replace(기본, 예전 제출을 바꿈) 또는 add(더 붙이기)" },
      year: { type: 'integer', desc: '학년도(기본 올해)' }
    },
    run: async (ctx, a) => {
      const id = str(a, 'id', true);
      const mode = str(a, 'mode') === 'add' ? 'add' : 'replace';
      const files = decodeFiles(a, 'files', { file: UPLOAD_FILE_MAX, total: UPLOAD_TOTAL_MAX, count: CERT_FILES_MAX });
      for (const f of files) {
        const why = checkCertFile({ name: f.name, size: f.data.byteLength });
        if (why) throw new ApiError(400, why);
      }
      const store = new TrainingStore(ctx.graph, ctx.data.settingsLoc, ctx.data.driveId);
      const year = int(a, 'year', currentSchoolYear());
      checkWritableYear(year);
      const s = (await store.listOpen(year)).items.find((x) => x.t.id === id);
      if (!s) throw new ApiError(404, '그 연수를 찾지 못했습니다(지워졌거나 학년도가 다름). trainings로 다시 확인해 주세요.');
      const mineNow = isTarget(s.t, ctx.myEmail, await trainingAllEmails(ctx)) || !!submittedAt(s, ctx.myEmail);
      if (!mineNow && s.t.target !== 'all') throw new ApiError(403, '이 연수의 대상이 아닙니다.');
      if (s.t.closed) throw new ApiError(403, '담당자가 마감한 연수라 낼 수 없습니다.');
      // 시작일 전(다음 학년도로 미리 등록한 연수 등)에는 내지 않는다(U-24)
      if (!startedBy(s.t, isoDate())) throw new ApiError(409, `아직 시작하지 않은 연수입니다(${s.t.start || `${s.t.year}-03-01`}부터 낼 수 있습니다).`);
      if ((s.t.year || year) < currentSchoolYear() - 1) throw new ApiError(403, '지난 학년도 연수라 낼 수 없습니다.');
      const label = certLabel({ name: ctx.myName, email: ctx.myEmail }, (await teachers(ctx)).map((t) => ({ name: t.name, email: t.email })), homonymLinks(ctx.data.settings));
      let r: Awaited<ReturnType<TrainingStore['submit']>>;
      try {
        r = await store.submit(s.t, { name: ctx.myName, email: ctx.myEmail, label }, files.map((f) => ({ name: f.name, data: f.data })), mode);
      } catch (e) {
        throw new ApiError(400, (e as Error).message || '연수증을 내지 못했습니다.');
      }
      audit('training', '연수증 냄', files.length, s.t.title.slice(0, 40));
      try {
        const today = isoDate();
        const dates = (r.state.t.remindDates || []).filter((d) => d >= today);
        if (dates.length) await new TrainingReminders(ctx.graph, ctx.cfg).clear(s.t.id, dates, ctx.myEmail);
      } catch {
        /* 독촉 지우기는 다음에(앱과 같음) */
      }
      return {
        title: s.t.title,
        mode,
        files: r.sub.files.map((f) => ({ name: f.name, size: f.size })),
        at: r.sub.at,
        late: isLate(r.state.t, r.sub.at) || undefined,
        myStatus: statusOf(r.state, ctx.myEmail)
      };
    }
  },
  // ── 관리자 ──
  {
    name: 'admin-settings',
    summary: '앱 설정 전체(관리 탭에 저장된 값)',
    level: 'admin',
    run: async (ctx) => {
      const s = { ...ctx.data.settings } as Record<string, unknown>;
      if (s.neis && typeof s.neis === 'object') s.neis = { ...(s.neis as object), key: (s.neis as { key?: string }).key ? '(설정됨)' : undefined };
      return s;
    }
  },
  {
    name: 'admin-audit',
    summary: '앱 사용 기록(한 달). month: YYYY-MM, 없으면 이번 달',
    level: 'admin',
    params: { month: { type: 'string', desc: 'YYYY-MM' } },
    run: async (ctx, a) => {
      const month = str(a, 'month') || isoDate().slice(0, 7);
      if (!/^\d{4}-\d{2}$/.test(month)) throw new ApiError(400, "'month'는 YYYY-MM 모양이어야 합니다.");
      return readAuditMonth(ctx.graph, ctx.data.settingsLoc, month);
    }
  },
  {
    name: 'admin-keys',
    summary: '이 API의 접속 키 목록(키 원문은 없음, id·만든 사람·종류·마지막 사용 날짜). 목록에서 빠진 키는 admin-keys-reconcile로 찾음',
    level: 'admin',
    run: async () => {
      throw new ApiError(500, '서버가 처리하는 작업입니다.');
    }
  },
  {
    name: 'admin-keys-reconcile',
    summary:
      '키 목록 맞추기: 저장소의 키 기록(keys/)과 키 목록을 비교해 목록에서 빠진 키(admin-keys에 안 보이는 키)와 기록이 없는 줄을 알려 줌. fix=true면 빠진 키를 목록에 다시 넣고 빈 줄을 지움(그 뒤 admin-key-revoke로 지울 수 있음). 오래된 로그인 진행 기록도 정리',
    level: 'admin',
    write: true,
    params: { fix: { type: 'boolean', desc: 'true면 목록을 고침(기본 false: 보기만)' } },
    run: async () => {
      throw new ApiError(500, '서버가 처리하는 작업입니다.');
    }
  },
  {
    name: 'admin-key-revoke',
    summary: '접속 키 지우기(admin-keys의 id). 지운 키는 바로 못 씀',
    level: 'admin',
    write: true,
    params: { id: { type: 'string', desc: '키 id', required: true } },
    run: async () => {
      throw new ApiError(500, '서버가 처리하는 작업입니다.');
    }
  },
  {
    name: 'admin-reload',
    summary: '서버가 들고 있는 앱 설정·명단·선생님 명단·시간표를 다시 읽기',
    level: 'admin',
    run: async () => {
      forgetAppData();
      // 선생님 명단·시간표 캐시는 앱 자료와 따로 들고 있어 함께 비운다(전에는 서버를 다시 시작해야 바뀜)
      clearTeacherCache();
      clearScheduleCache();
      return { ok: true };
    }
  }
];

/**
 * 선생님용 키로 여는 작업(허용 목록). 여기 없는 작업은 관리자용 키로만 열린다.
 * 새 작업을 만들면 기본은 관리자용 키 전용이고, 선생님께 열어도 되는지 정한 뒤에만 여기에 이름을 넣는다(2026-12-13 선생님 결정).
 */
export const TEACHER_KEY_OPS = [
  'me',
  'meals',
  'school-events',
  'teachers',
  'students',
  'homerooms',
  'timetable',
  'free-teachers',
  'duties',
  'send-chat',
  'chats-recent',
  'chat-messages',
  'circulars',
  'circular-confirm',
  'polls',
  'poll-vote',
  'trainings',
  'rooms',
  'room-week',
  'room-book',
  'room-cancel',
  'my-class',
  'class-reports',
  // class-password-reset: 선생님용 키로는 막음(2026-12-13 선생님 요청). 관리자용 키로만
  'courses',
  'report-upload',
  'training-submit',
  // 2026-12-13 선생님 요청으로 엶(class-setuk-ask-delete는 관리자용 키로만)
  'class-teachers',
  'class-setuk-asks',
  'setuk-asks-mine',
  'setuk-ask-done',
  'course-overview',
  'duty-roster',
  'room-mine',
  // 2026-12-13 선생님 요청: 주간 업무 계획 보기(읽기 전용, 쓰기 작업은 없음)
  'weekly-plan'
];

/**
 * 선생님용 키로는 아예 안 여는 앱 기능(앱에서 열려 있는 선생님이라도).
 * 학적 변경(enrollment, 2026-12-13 선생님 요청), M365 간편 관리센터, 관리 탭.
 */
export const TEACHER_KEY_BLOCKED_FEATURES = ['enrollment', 'm365', 'admin'];

/** 이 키·이 선생님에게 열린 작업 */
export function opAllowed(ctx: ICtx, op: IOp): { ok: true } | { ok: false; status: number; why: string } {
  if (ctx.keyRole !== 'admin' && (op.level !== 'teacher' || TEACHER_KEY_OPS.indexOf(op.name) < 0)) {
    return { ok: false, status: 403, why: '선생님용 키로는 쓸 수 없는 작업입니다(관리자용 키 필요).' };
  }
  if (op.feature && ctx.keyRole !== 'admin' && TEACHER_KEY_BLOCKED_FEATURES.indexOf(op.feature) >= 0) {
    return { ok: false, status: 403, why: '선생님용 키로는 쓸 수 없는 기능입니다(관리자용 키 필요).' };
  }
  if (op.level === 'admin' && !ctx.access.admin) return { ok: false, status: 403, why: '이 키를 만든 계정이 지금 앱 관리자가 아닙니다.' };
  if (op.feature && !featureOpen(ctx, op.feature)) return { ok: false, status: 403, why: `이 선생님에게는 앱에서 '${featureLabel(op.feature)}' 기능이 열려 있지 않습니다.` };
  return { ok: true };
}

export function allowedOps(ctx: ICtx): IOp[] {
  return OPS.filter((o) => opAllowed(ctx, o).ok);
}

export function findOp(name: string): IOp | undefined {
  return OPS.find((o) => o.name === name);
}
