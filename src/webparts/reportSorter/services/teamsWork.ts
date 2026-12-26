import { Graph, IDriveItem, friendlyError, getAllPages, inWorkbookSession, isStatus } from './graph';
import { classFolderPath } from './classFolder';
import { rosterYearFor } from './clubRoster';
import { IHomeroom, IStudent, classKey, sanitizeName, shortName, toClassCode, toStudentId, yearFolderName } from './classify';
import { activityKey, normStudentId } from './activities';
import type { IAppData } from './config';
import { LOG_TABLE } from './excelSplit';
import { rosterSheetYearOf } from './myClass';
import { logKind } from './participants';
import { pool } from './pool';
import { BACKUP_FOLDER, IClassResult, INotifyOptions, IPlan, IPlanItem, IRunOptions, notifyTeachers, nowStamp, runPlan } from './processor';
import { WORK_PERM, WORK_SCOPES, workConsentText } from './teamsWorkPerm';
import { sameStudentName } from './studentName';
import { IClassTeams, isTeamPermError, listClassTeams } from './teamMembers';
import { hashText } from './volunteer';

/**
 * 보고서 올리기 '팀즈 과제에서 가져오기': 내가 교사(소유자)인 수업 팀의 과제에 학생이 낸 파일을 읽어
 * 지금 보고서 올리기 흐름(반별 저장·참여기록·담임 채팅)에 그대로 넘긴다.
 *  - 모두 로그인한 선생님 본인의 위임 권한으로만 읽는다(편의 기능 API 키로는 드나들지 않음).
 *  - 과제·제출물: GET /education/classes/{팀 id}/assignments, …/submissions?$expand=submittedResources (EduAssignments.ReadBasic, 관리자 동의 필요).
 *    그 수업의 교사는 모두, 학생은 자기 것만 볼 수 있다(공식 문서 'List submissions').
 *  - 낸 학생이 누구인지: 제출물의 userId → 팀 구성원 계정 → 학생 명단의 MS 계정. 파일 이름에 학번이 없어도 된다.
 *  - 파일 내용은 저장할 때 하나씩 받는다(제출 파일이 가리키는 드라이브 항목의 내용, 평소 권한 Sites.ReadWrite.All).
 * 학생 이름·계정은 로그·콘솔에 남기지 않는다. 권한 이름과 안내 글은 teamsWorkPerm.ts(로그인 코드도 씀)
 */

/** 이 기능의 권한 문제인지(관리자에게 보낼 글 단추를 보일지) */
export function isWorkPermError(e: unknown): boolean {
  return isTeamPermError(e) || (!!e && (e as { consentGroup?: string }).consentGroup === 'work');
}

/** 화면에 보일 오류 글 */
export function workErrorText(e: unknown): string {
  if (e && (e as { consentGroup?: string }).consentGroup === 'work') return (e as Error).message;
  if (isStatus(e, 403)) return `과제를 읽을 권한이 없습니다. 관리자가 과제 읽기 권한(${WORK_PERM})을 아직 승인하지 않았거나, 선생님이 이 수업 팀의 교사(소유자)가 아닐 수 있습니다.`;
  if (isStatus(e, 404)) return '이 수업 팀이나 과제를 찾지 못했습니다. 그사이 지워졌을 수 있으니 목록을 다시 불러와 주세요.';
  if (isTeamPermError(e)) return workConsentText();
  return friendlyError(e);
}

// ---------------------------------------------------------------- 읽기

type G = Pick<Graph, 'call'>;

/** excused·reassigned 상태를 그대로 받기 위한 머리글(없으면 unknownFutureValue로 옴) */
const ALL_STATUS = { Prefer: 'include-unknown-enum-members' };
const enc = encodeURIComponent;

export async function eduPages<V>(graph: G, path: string): Promise<V[]> {
  const out: V[] = [];
  let next: string | undefined = path;
  for (let i = 0; next && i < 100; i++) {
    const page: { value?: V[]; '@odata.nextLink'?: string } = await graph.call('GET', next, undefined, ALL_STATUS, WORK_SCOPES);
    out.push(...((page && page.value) || []));
    next = page && page['@odata.nextLink'];
  }
  return out;
}

/** 내가 교사(소유자)인 수업 팀 */
export function listWorkTeams(graph: G, myId: string): Promise<IClassTeams> {
  return listClassTeams(graph, myId, [], WORK_SCOPES);
}

export interface IWorkAssignment {
  id: string;
  title: string;
  /** 마감(ISO, 없으면 마감 없음) */
  due?: string;
  assigned?: string;
}

interface IRawAssignment {
  id: string;
  displayName?: string;
  dueDateTime?: string | null;
  assignedDateTime?: string | null;
  createdDateTime?: string | null;
  status?: string;
}

/** 학생에게 나간 과제만(초안·예약은 뺌), 최근 것부터 */
export async function listAssignments(graph: G, classId: string): Promise<IWorkAssignment[]> {
  const raw = await eduPages<IRawAssignment>(graph, `/education/classes/${enc(classId)}/assignments`);
  const when = (a: IRawAssignment): string => a.dueDateTime || a.assignedDateTime || a.createdDateTime || '';
  return raw
    .filter((a) => ['draft', 'scheduled', 'pending'].indexOf(String(a.status || '').toLowerCase()) < 0)
    .sort((a, b) => when(b).localeCompare(when(a)))
    .map((a) => ({ id: a.id, title: (a.displayName || '').trim() || '(제목 없음)', due: a.dueDateTime || undefined, assigned: a.assignedDateTime || undefined }));
}

export interface IWorkFile {
  name: string;
  /** Graph 드라이브 항목 주소(https://graph.microsoft.com/v1.0/drives/…/items/…) */
  url: string;
}

/**
 * 제출 상태: in = 냄, none = 안 냄, redo = 선생님이 다시 내라고 돌려줌(새로 내기 전), excused = 제출 면제
 */
export type WorkState = 'in' | 'none' | 'redo' | 'excused';

export interface IWorkSubmission {
  userId?: string;
  state: WorkState;
  /** 낸 때(ISO) */
  at?: string;
  late: boolean;
  files: IWorkFile[];
  /** 파일이 아닌 것(링크 등) 수 */
  links: number;
}

interface IRawResource {
  resource?: { '@odata.type'?: string; displayName?: string; fileUrl?: string; link?: string };
}
export interface IRawSubmission {
  id?: string;
  status?: string;
  submittedDateTime?: string | null;
  recipient?: { '@odata.type'?: string; userId?: string };
  submittedResources?: IRawResource[];
}

/** 토큰을 붙여 부르는 주소라 Graph 드라이브 항목 주소만 받는다(다른 곳으로 로그인 토큰이 나가지 않게) */
const FILE_URL = /^https:\/\/graph\.microsoft\.com\/(v1\.0|beta)\/drives\/[^/?#]+\/items\/[^/?#]+$/;

const TYPE_EXT: { [t: string]: string } = { educationWordResource: '.docx', educationExcelResource: '.xlsx', educationPowerPointResource: '.pptx' };

export function readSubmission(raw: IRawSubmission, due?: string): IWorkSubmission {
  const st = String(raw.status || '').toLowerCase();
  const at = raw.submittedDateTime || undefined;
  // 돌려준(returned) 것은 학생이 낸 적이 있을 때만 '냄'(안 낸 학생에게도 돌려주기를 할 수 있음)
  const state: WorkState = st === 'submitted' || (st === 'returned' && at) ? 'in' : st === 'excused' ? 'excused' : st === 'reassigned' ? 'redo' : 'none';
  const files: IWorkFile[] = [];
  let links = 0;
  if (state === 'in')
    (raw.submittedResources || []).forEach((r) => {
      const x = r.resource || {};
      const url = String(x.fileUrl || '');
      if (!FILE_URL.test(url)) {
        links++;
        return;
      }
      const type = String(x['@odata.type'] || '').split('.').pop() || '';
      const name = (x.displayName || '').trim() || '보고서';
      files.push({ name: /\.[a-z0-9]{1,8}$/i.test(name) ? name : `${name}${TYPE_EXT[type] || ''}`, url });
    });
  const id = raw.recipient && raw.recipient.userId;
  return { userId: id || undefined, state, at, late: state === 'in' && !!due && !!at && Date.parse(at) > Date.parse(due), files, links };
}

export async function listSubmissions(graph: G, classId: string, a: Pick<IWorkAssignment, 'id' | 'due'>): Promise<IWorkSubmission[]> {
  const raw = await eduPages<IRawSubmission>(graph, `/education/classes/${enc(classId)}/assignments/${enc(a.id)}/submissions?$expand=submittedResources`);
  return raw.map((r) => readSubmission(r, a.due));
}

/** 목록에 보일 '낸 학생 / 전체'(면제는 뺌). 파일 정보 없이 가볍게 */
export async function countSubmissions(graph: G, classId: string, assignmentId: string): Promise<{ done: number; total: number }> {
  const raw = await eduPages<IRawSubmission>(graph, `/education/classes/${enc(classId)}/assignments/${enc(assignmentId)}/submissions`);
  const all = raw.map((r) => readSubmission(r)).filter((s) => s.state !== 'excused');
  return { done: all.filter((s) => s.state === 'in').length, total: all.length };
}

export interface IClassPeople {
  /** 팀 구성원 id → 계정(소문자, 로그인 이름과 메일) */
  accounts: Map<string, string[]>;
  /** 팀 구성원 id → 팀즈에 보이는 이름(학생 명단에서 찾지 못한 구성원을 알아보게) */
  names: Map<string, string>;
}

/** 팀 구성원의 계정과 이름. 평소 권한(GroupMember.Read.All)으로 읽는다 */
export async function classPeople(graph: G, classId: string): Promise<IClassPeople> {
  const list = await getAllPages<{ id: string; displayName?: string; userPrincipalName?: string; mail?: string }>(
    graph,
    `/groups/${enc(classId)}/members/microsoft.graph.user?$select=id,displayName,userPrincipalName,mail&$top=999`
  );
  const out: IClassPeople = { accounts: new Map(), names: new Map() };
  list.value.forEach((u) => {
    const id = String(u.id).toLowerCase();
    out.accounts.set(id, [u.userPrincipalName, u.mail].map((x) => String(x || '').trim().toLowerCase()).filter((x) => !!x));
    out.names.set(id, String(u.displayName || '').trim());
  });
  return out;
}

// ---------------------------------------------------------------- 학생 맞추기·분류

const lower = (s: string | undefined): string => String(s || '').trim().toLowerCase();

/**
 * 계정으로 학생을 찾는다. 학생 명단의 MS 계정이 먼저이고, 그 칸이 빈 학생만 계정 모양('26_10101@…', 올해 앞자리)의 학번으로 찾는다.
 * 지난해 계정(앞자리가 다름)은 학번이 바뀌었을 수 있어 짐작하지 않는다
 */
export function studentFinder(roster: IStudent[], schoolYear: number): (accounts: string[]) => IStudent | undefined {
  const byMail = new Map<string, IStudent | undefined>();
  roster.forEach((s) => {
    const k = lower(s.email);
    if (!k) return;
    // 같은 계정이 두 학생에게 적혀 있으면 누구인지 정하지 않는다
    byMail.set(k, byMail.has(k) ? undefined : s);
  });
  const blank = new Map<string, IStudent>();
  roster.forEach((s) => !lower(s.email) && blank.set(toStudentId(s), s));
  return (accounts) => {
    for (const a of accounts) {
      const hit = byMail.get(a);
      if (hit) return hit;
    }
    for (const a of accounts) {
      const m = /^(\d{2})_(\d{5})@/.exec(a);
      if (m && Number(m[1]) === schoolYear % 100 && blank.has(m[2])) return blank.get(m[2]);
    }
    return undefined;
  };
}

/**
 * 계정의 앞자리 학년도와 견줄, 지금 학생 명단이 담은 학년도. 2월에 새 명단으로 바꾸면 달력보다 먼저 새 학년도가 된다.
 * 달로 짐작한 것뿐이면(guess) 달력 학년도 그대로
 */
export function workSchoolYear(data: Pick<IAppData, 'settings'> & { rosterYear?: number }, now: Date = new Date()): number {
  const r = rosterYearFor(data, now);
  return r.guess ? r.year : rosterSheetYearOf(r);
}

export interface IWorkResult {
  plan: IPlan;
  /** 과제를 받은 학생 수(명단에서 찾은 학생, 면제 뺌) */
  total: number;
  /** 낸 학생의 학번 → 낸 때(보낸 뒤 '새로 낸 것 확인'에 견줌) */
  sent: { [id: string]: string };
  /** 안 낸 학생의 학번 */
  missing: string[];
  /** 늦게 낸 학생 */
  late: IStudent[];
  /** 파일 없이 링크만(또는 아무것도 붙이지 않고) 낸 학생: 복사할 파일이 없음 */
  noFile: IStudent[];
  /** 파일도 있지만 링크도 함께 낸 학생 */
  extraLink: IStudent[];
  /** 다시 내라고 돌려준 학생(새로 내면 가져옴) */
  redo: IStudent[];
  /** 학생 명단에서 찾지 못한 구성원. 낸 파일은 반 미지정으로 분류에 들어 있어, 선생님이 반을 고르면 보낼 수 있다 */
  unknown: { name: string; state: WorkState; files: number }[];
}

let seq = 0;

export function buildWorkPlan(graph: G, title: string, subs: IWorkSubmission[], accounts: Map<string, string[]>, roster: IStudent[], schoolYear: number, names?: Map<string, string>): IWorkResult {
  const find = studentFinder(roster, schoolYear);
  const out: IWorkResult = { plan: { items: [], excels: [] }, total: 0, sent: {}, missing: [], late: [], noFile: [], extraLink: [], redo: [], unknown: [] };
  const seen = new Set<string>();
  subs.forEach((s) => {
    if (s.state === 'excused') return;
    const stu = s.userId ? find(accounts.get(s.userId.toLowerCase()) || []) : undefined;
    if (!stu) {
      const name = (s.userId && names && names.get(s.userId.toLowerCase())) || '(이름 모름)';
      out.unknown.push({ name, state: s.state, files: s.files.length });
      s.files.forEach((f) => out.plan.items.push(workItem(graph, title, undefined, f, name)));
      return;
    }
    const id = toStudentId(stu);
    if (seen.has(id)) return;
    seen.add(id);
    out.total++;
    if (s.state === 'none') {
      out.missing.push(id);
      return;
    }
    if (s.state === 'redo') {
      out.redo.push(stu);
      return;
    }
    out.sent[id] = s.at || '';
    if (s.late) out.late.push(stu);
    if (!s.files.length) out.noFile.push(stu);
    else if (s.links) out.extraLink.push(stu);
    s.files.forEach((f) => out.plan.items.push(workItem(graph, title, stu, f)));
  });
  out.missing.sort();
  return out;
}

/** 명단에서 찾지 못한 학생의 파일은 누구 것인지 알 수 있게 파일 이름 뒤에 팀즈 이름을 붙인다 */
const nameTagged = (file: string, name: string): string => {
  const m = /^(.*?)(\.[a-z0-9]{1,8})?$/i.exec(file)!;
  return file.indexOf(name) >= 0 ? file : `${m[1]}_${name}${m[2] || ''}`;
};

function workItem(graph: G, title: string, stu: IStudent | undefined, f: IWorkFile, name: string = ''): IPlanItem {
  return {
    id: `w${++seq}`,
    source: `팀즈 과제 › ${title} › ${stu ? `${toStudentId(stu)} ${stu.name}` : `${name}(학생 명단에 없음)`} › ${f.name}`,
    fileName: sanitizeName(stu ? f.name : nameTagged(f.name, name)) || '보고서',
    data: new ArrayBuffer(0),
    load: () => loadWorkFile(graph, f.url),
    grade: stu && stu.grade,
    cls: stu && stu.cls,
    students: stu ? [stu] : [],
    reason: stu ? 'account' : 'none'
  };
}

/** 제출 파일 내용 받기(드라이브 항목 내용). 빈 파일은 저장하지 않게 오류로 */
export async function loadWorkFile(graph: G, url: string): Promise<ArrayBuffer> {
  if (!FILE_URL.test(url)) throw new Error('파일 주소를 알아볼 수 없어 가져오지 않았습니다.');
  const buf = await graph.call<ArrayBuffer>('GET', `${url}/content`, undefined, undefined, undefined, true);
  if (!buf || !buf.byteLength) throw new Error('팀즈에서 받은 파일이 비어 있습니다. 팀즈 과제에서 그 학생의 파일을 확인해 주세요.');
  return buf;
}

/** 과제 하나의 제출물을 읽어 분류까지 */
export async function fetchWork(graph: G, classId: string, a: IWorkAssignment, roster: IStudent[], schoolYear: number): Promise<IWorkResult> {
  const [subs, people] = await Promise.all([listSubmissions(graph, classId, a), classPeople(graph, classId)]);
  return buildWorkPlan(graph, a.title, subs, people.accounts, roster, schoolYear, people.names);
}

// ---------------------------------------------------------------- 보낸 뒤 새로 낸 것

/** 올린 기록에 함께 두는 과제 정보. sent는 학번과 낸 때만(이름·계정은 두지 않음) */
export interface IWorkRecord {
  classId: string;
  team: string;
  assignmentId: string;
  title: string;
  due?: string;
  sent: { [id: string]: string };
  /** 학번 → 이 과제로 저장한 파일의 지문(파일 이름에 학생 이름이 있을 수 있어 이름 대신 둠). 예전 기록에는 없음 */
  files?: { [id: string]: string[] };
  /** 나중에 더 보낸 때와 학생 수 */
  more?: { at: string; n: number }[];
}

export interface IWorkChange {
  student: IStudent;
  /** new = 새로 냄, again = 고쳐서 다시 냄 */
  kind: 'new' | 'again';
  at: string;
  items: IPlanItem[];
}

/** 지난번에 보낸 것과 견줘 새로 냈거나 다시 낸 학생만(파일이 있는 학생만) */
export function workChanges(rec: Pick<IWorkRecord, 'sent'>, now: IWorkResult): IWorkChange[] {
  const byId = new Map<string, IWorkChange>();
  now.plan.items.forEach((i) => {
    const stu = i.students[0] as IStudent | undefined;
    // 명단에서 찾지 못한 학생은 누구인지 몰라 견주지 않는다
    if (!stu) return;
    const id = toStudentId(stu);
    const had = Object.prototype.hasOwnProperty.call(rec.sent, id);
    const at = now.sent[id] || '';
    if (had && !(at && Date.parse(at) > (Date.parse(rec.sent[id]) || 0))) return;
    const c = byId.get(id) || { student: stu, kind: had ? ('again' as const) : ('new' as const), at, items: [] };
    c.items.push(i);
    byId.set(id, c);
  });
  return Array.from(byId.values()).sort((a, b) => toStudentId(a.student).localeCompare(toStudentId(b.student)));
}

const fileMark = (name: string): string => hashText(name.trim().normalize('NFC'));

/** 이 학생들이 이번에 저장한 파일의 지문(올린 기록에 둠). 파일이 없는 학생은 빈 목록 */
export function savedMarks(results: Pick<IClassResult, 'files'>[], ids: string[]): { [id: string]: string[] } {
  const out: { [id: string]: string[] } = {};
  ids.forEach((id) => (out[id] = results.reduce<string[]>((a, r) => a.concat(((r.files || {})[id] || []).map(fileMark)), [])));
  return out;
}

/** 고쳐 낸 학생의 예전 줄에 적는 상태. '나중에 제출'로 시작해 예전 판의 앱도 이 줄을 세지 않는다(participants.logKind) */
export const STATUS_REPLACED = '나중에 제출함(고쳐 낸 파일로 바뀜)';

/**
 * 고쳐서 다시 낸 학생의 예전 파일을 원본 백업 폴더로 옮기고, 참여기록의 그 줄을 '고쳐 낸 파일로 바뀜'으로 바꾼다.
 * 내가 이 과제로 올린 줄만 옮긴다: 올린 기록에 지문(known.files)이 있으면 그 파일만, 없는 예전 기록이면 그 활동에 그 학생의
 * 줄이 하나일 때만(여럿이면 다른 과제의 파일일 수 있어 두고 onKept로 알림). 이름이 다른 학생의 줄은 그대로 둔다. 다른 학생 줄이 같은 파일을 쓰면 그 파일은 그대로 둔다. 새 파일을 다 받아 둔 뒤에 불러야 한다.
 * 돌려주는 값은 옮긴 파일 수
 */
export async function retireOld(
  o: Pick<IRunOptions, 'driveId' | 'rootFolder' | 'year' | 'activity' | 'me' | 'onLog'> & { graph: Graph },
  hr: IHomeroom,
  studentIds: string[],
  stamp: string = nowStamp(),
  known: { files?: IWorkRecord['files']; students?: IStudent[]; onKept?: (id: string) => void } = {}
): Promise<number> {
  const { graph, driveId } = o;
  const classPath = await classFolderPath(graph, driveId, o.rootFolder, o.year, hr);
  const act = sanitizeName(o.activity);
  const code = toClassCode(hr.grade, hr.cls);
  const log = await graph.getItemByPath(driveId, `${classPath}/${code} 참여기록.xlsx`);
  if (!log) return 0;
  const want = new Set(studentIds);
  const teacher = shortName(o.me.displayName);
  return inWorkbookSession(graph, driveId, log.id, async () => {
    const cols = await graph.tableColumns(driveId, log.id, LOG_TABLE);
    const stCol = cols.indexOf('제출 상태');
    if (stCol < 0) return 0;
    const rows = await getAllPages<{ index?: number; values: (string | number)[][] }>(
      graph,
      `/drives/${driveId}/items/${log.id}/workbook/tables/${enc(LOG_TABLE)}/rows?$select=index,values`
    );
    const cell = (v: (string | number)[], name: string): string => {
      const i = cols.indexOf(name);
      return i >= 0 && v[i] !== undefined ? String(v[i]).trim() : '';
    };
    const live = rows.value
      .map((r, i) => ({ v: (r.values && r.values[0]) || [], index: typeof r.index === 'number' ? r.index : i }))
      .filter((r) => activityKey(cell(r.v, '활동명')) === activityKey(o.activity) && !!cell(r.v, '파일 이름') && logKind(cell(r.v, '제출 상태'), 'x') === 'submitted');
    const idOf = (r: { v: (string | number)[] }): string => normStudentId(cell(r.v, '학번'));
    const mine = live.filter((r) => {
      if (!want.has(idOf(r)) || cell(r.v, '담당 교사') !== teacher) return false;
      const stu = (known.students || []).find((s) => toStudentId(s) === idOf(r));
      return !stu || !cell(r.v, '이름') || sameStudentName(stu, cell(r.v, '이름'));
    });
    const old = mine.filter((r) => {
      const marks = known.files && known.files[idOf(r)];
      return marks ? marks.indexOf(fileMark(cell(r.v, '파일 이름'))) >= 0 : mine.filter((x) => idOf(x) === idOf(r)).length === 1;
    });
    studentIds.forEach((id) => {
      if (known.onKept && !(known.files && known.files[id]) && mine.filter((r) => idOf(r) === id).length > 1) known.onKept(id);
    });
    let moved = 0;
    let folder: IDriveItem | undefined;
    for (const r of old) {
      const name = cell(r.v, '파일 이름');
      if (live.some((x) => old.indexOf(x) < 0 && cell(x.v, '파일 이름') === name)) continue;
      const item = await graph.getItemByPath(driveId, `${classPath}/${act}/${name}`);
      if (item) {
        if (!folder) folder = await graph.ensureFolder(driveId, `${o.rootFolder}/${yearFolderName(o.year)}/${BACKUP_FOLDER}/${act}/${stamp} ${sanitizeName(teacher)} (고쳐 내기 전)/${code}`);
        await graph.moveItem(driveId, item.id, driveId, folder.id);
        moved++;
      }
      await graph.setTableCell(driveId, log.id, LOG_TABLE, r.index, stCol, STATUS_REPLACED, (v) => cell(v, '파일 이름') === name && normStudentId(cell(v, '학번')) === normStudentId(cell(r.v, '학번')));
    }
    if (moved) o.onLog(`${hr.grade}학년 ${hr.cls}반: 고쳐 내기 전 파일 ${moved}개를 백업 폴더로 옮김`, 'info');
    return moved;
  });
}

/** 다시 낸 학생의 새 파일을 미리 다 받아 둔다(예전 파일을 옮긴 뒤 받기에 실패해 파일이 없어지는 일이 없게) */
export async function preload(items: IPlanItem[]): Promise<void> {
  const got = new Map<IPlanItem, ArrayBuffer>();
  await pool(items, 3, async (i) => {
    if (i.load) got.set(i, await i.load());
  });
  got.forEach((data, i) => {
    i.data = data;
    i.load = undefined;
  });
}

/** 반마다 묶기('1-3' → 변경들) */
export function changesByClass(list: IWorkChange[]): Map<string, IWorkChange[]> {
  const m = new Map<string, IWorkChange[]>();
  list.forEach((c) => {
    const k = classKey(c.student.grade, c.student.cls);
    m.set(k, [...(m.get(k) || []), c]);
  });
  return m;
}

/** 저장까지 잘 된 반인지(알림만 실패한 반은 파일은 간 것) */
export function savedOk(r: IClassResult): boolean {
  return !r.errors.some((e) => e.indexOf('알림 실패') !== 0);
}

/**
 * 새로 냈거나 고쳐 낸 학생만 저장하고 그 반 담임께만 알린다.
 * 고쳐 낸 학생은 새 파일을 먼저 다 받은 뒤 예전 파일을 백업 폴더로 옮긴다. 받기·옮기기에 실패한 반은 건너뛴다(예전 파일 그대로)
 */
export async function sendWorkChanges(
  o: Omit<IRunOptions, 'onLog' | 'onProgress' | 'missing'> & Pick<INotifyOptions, 'appLink' | 'myClasses' | 'homonyms' | 'links'> & Pick<IWorkRecord, 'files'>,
  list: IWorkChange[],
  onStatus: (s: string) => void = () => undefined
): Promise<{ sent: IWorkChange[]; errors: string[]; results: IClassResult[] }> {
  const errors: string[] = [];
  const ready: IWorkChange[] = [];
  const onLog = (): void => undefined;
  for (const [k, group] of Array.from(changesByClass(list).entries())) {
    const [grade, cls] = k.split('-').map(Number);
    const label = `${grade}학년 ${cls}반`;
    const hr = o.homerooms.find((h) => h.grade === grade && h.cls === cls);
    const again = group.filter((c) => c.kind === 'again');
    try {
      if (hr && again.length) {
        onStatus(`${label}: 고쳐 낸 파일을 받는 중...`);
        await preload(again.reduce<IPlanItem[]>((a, c) => a.concat(c.items), []));
        await retireOld({ ...o, onLog }, hr, again.map((c) => toStudentId(c.student)), undefined, {
          files: o.files,
          students: again.map((c) => c.student),
          onKept: (id) => errors.push(`${label}: ${id} 학생은 이 활동에 파일이 여럿 있어 예전 파일을 그대로 두고 새 파일만 더합니다. 필요 없는 예전 파일은 반 폴더에서 확인해 주세요.`)
        });
      }
      ready.push(...group);
    } catch (e) {
      errors.push(`${label}: 고쳐 낸 파일로 바꾸지 못했습니다(${friendlyError(e)}). 잠시 뒤 다시 확인해 주세요.`);
    }
  }
  if (!ready.length) return { sent: [], errors, results: [] };
  const results = await runPlan(
    ready.reduce<IPlanItem[]>((a, c) => a.concat(c.items), []),
    { ...o, onLog, onProgress: (d, t) => onStatus(`저장하는 중: ${d} / ${t}개`) }
  );
  onStatus('담임 선생님께 알림을 보내는 중...');
  await notifyTeachers(
    { graph: o.graph, homerooms: o.homerooms, me: o.me, appLink: o.appLink, onLog, myClasses: o.myClasses, homonyms: o.homonyms, links: o.links },
    [{ activity: o.activity, meta: o.meta, results }]
  );
  const bad = new Set(results.filter((r) => !savedOk(r)).map((r) => classKey(r.grade, r.cls)));
  results.forEach((r) => r.errors.forEach((e) => errors.push(`${r.grade}학년 ${r.cls}반: ${e}`)));
  return { sent: ready.filter((c) => !bad.has(classKey(c.student.grade, c.student.cls))), errors, results };
}
