import { Graph } from './graph';
import { IAppData } from './config';
import { IStoreLocation, readJson, updateJson } from './store';
import { CENTER_FOLDER } from './centerFolder';
import { AU_WANT_FILE } from './graphRunbook';
import { fileTamper } from './exoRunnerStore';
import { studentUpnRe } from './noStudentGroups';
import { AU_SCOPES, IClassWant, IGraphLike, ROLES } from './classPassword';

/**
 * ① 담임 비밀번호 권한 목표 파일: 앱이 지금 명단(학생 계정·담임 메일)으로 만들고, 실행기가 밤마다 이 파일에 맞춘다.
 * 관리자·담당자가 관리 화면을 열 때 명단이 바뀌었으면 다시 쓴다(실행기는 마지막으로 고친 분이 관리자·담당자일 때만 믿음).
 */
export const AU_WANT_PATH = `${CENTER_FOLDER}/${AU_WANT_FILE}`;

export interface IAuWantFile {
  v: 1;
  roleId: string;
  classes: IClassWant[];
  at?: string;
  by?: string;
}

const sig = (classes: IClassWant[]): string =>
  JSON.stringify(
    classes
      .map((c) => ({ g: c.grade, c: c.cls, s: c.students.map((x) => x.toLowerCase()).sort(), t: c.teachers.map((x) => x.toLowerCase()).sort(), b: c.blankEmail || 0 }))
      .sort((a, b) => a.g - b.g || a.c - b.c)
  );

export const defaultAuRole = (): string => ROLES.filter((r) => r.key === 'password')[0].id;

/** 파일을 새로 써야 하는지(명단이나 역할이 바뀜) */
export function auWantChanged(cur: IAuWantFile | undefined, classes: IClassWant[], roleId: string): boolean {
  return !cur || cur.roleId !== roleId || sig(cur.classes || []) !== sig(classes);
}

export async function readAuWant(graph: Graph, loc: IStoreLocation): Promise<IAuWantFile | undefined> {
  return readJson<IAuWantFile>(graph, loc, AU_WANT_PATH);
}

/**
 * 명단이 바뀌었으면 목표 파일을 쓴다. roleId를 주지 않으면 파일에 있던 역할(없으면 '비밀번호 관리자').
 * 명단을 못 읽었거나 비어 있으면 쓰지 않는다(빈 목표로 모두 빼지 않게).
 * who를 주면 마지막으로 쓴 분이 더는 관리자·담당자가 아닐 때 명단이 같아도 다시 쓴다(실행기가 그 파일을 믿지 않아 밤 작업이 계속 멈추므로).
 * 그때 파일에 적힌 역할은 믿지 않는다: 화면에서 보고 누른 역할(shown)이나 가장 좁은 역할일 때만 쓰고, 아니면 쓰지 않는다(held)
 */
export async function syncAuWant(
  graph: Graph,
  loc: IStoreLocation,
  data: Pick<IAppData, 'students' | 'rosterError' | 'me'>,
  classes: IClassWant[],
  roleId?: string,
  who?: { allowed: string[]; shown?: string }
): Promise<'written' | 'same' | 'skipped' | 'held'> {
  if (data.rosterError || !data.students.length || !classes.length) return 'skipped';
  // 판(ETag)을 보고 쓴다: 두 관리자가 거의 같이 열어도 서로 덮지 않고, 그사이 바뀌었으면 다시 읽어 다시 비교한다
  let wrote = false;
  let held = false;
  const mine = [data.me.mail, data.me.userPrincipalName].map((m) => String(m || '').trim().toLowerCase());
  const again = !!who && who.allowed.some((m) => mine.indexOf(m) >= 0) && !!(await fileTamper(graph, loc, AU_WANT_PATH, who.allowed, '담임 비밀번호 권한 목표'));
  await updateJson<IAuWantFile>(graph, loc, AU_WANT_PATH, (cur) => {
    wrote = false;
    const role = roleId || (cur && ROLES.some((r) => r.id === cur.roleId) ? cur.roleId : defaultAuRole());
    held = again && !roleId && role !== defaultAuRole() && role !== who!.shown;
    if (held || (!again && !auWantChanged(cur, classes, role))) return undefined;
    wrote = true;
    return { v: 1, roleId: role, classes, at: new Date().toISOString(), by: data.me.displayName };
  });
  return wrote ? 'written' : held ? 'held' : 'same';
}

// ---------------------------------------------------------------- 넣어도 되는 학생 거르기(수동 맞추기 = 실행기 Plan-Au와 같은 규칙)

/** 학생 계정 모양(noStudentGroups.STUDENT_UPN_RE 하나에서 만듦, 15회차 R15C-7). PowerShell -match처럼 대소문자를 가리지 않는다 */
export const DEFAULT_AU_STUDENT_RE = studentUpnRe();

/**
 * 실행기(Is-Student-Upn)와 같은 학생 계정 판정: 앱 모양(STUDENT_UPN_RE)은 늘 학생이고, 실행기 설정의 studentPattern은 학생으로 볼 모양을
 * 더할 뿐이다(좁히지 않음, 15회차 R15C-7). 앱의 학생 판정은 noStudentGroups.studentUpnRe 하나로 모았다(16회차 R16C-6):
 * 잘못됐거나 앱(JavaScript)·실행기(.NET)에서 뜻이 다른 모양(studentPatternProblem)이면 앱 모양만
 */
export function auStudentRe(pattern?: string): RegExp {
  return studentUpnRe(pattern);
}

export interface IAuRefused {
  grade: number;
  cls: number;
  upn: string;
  /** format: 학생 계정 모양이 아님(선생님·직원 메일 등) · admin: 학교 전체 관리자 역할(대기 포함)이 있는 계정 */
  why: 'format' | 'admin';
}

/**
 * 관리 단위(AU)에 넣을 학생 거르기. 수동 맞추기와 실행기(Task-Au의 Plan-Au)가 같은 규칙을 쓴다:
 *  - 학생 계정 모양(studentRe)이 아닌 주소는 넣지 않는다(명단 계정 칸에 선생님·직원 메일이 잘못 들어간 경우)
 *  - 학교 전체 관리자 역할이 있는 계정(admins: user id)은 넣지 않는다(담임이 관리자 비밀번호를 바꾸지 못하게)
 * 걸러진 학생이 있는 반은 빼기도 하지 않는다(실행기처럼): blankEmail에 더해 planAu가 빼기를 미루게 한다.
 */
export function filterAuStudents(
  want: IClassWant[],
  ids: { [email: string]: string | undefined },
  admins: { [userId: string]: boolean },
  studentRe: RegExp
): { want: IClassWant[]; refused: IAuRefused[] } {
  const refused: IAuRefused[] = [];
  const out = want.map((w) => {
    const keep: string[] = [];
    let held = 0;
    w.students.forEach((raw) => {
      const e = String(raw || '').trim().toLowerCase();
      if (!e) return;
      let why: IAuRefused['why'] | undefined;
      if (!studentRe.test(e)) why = 'format';
      else {
        const id = ids[e];
        if (id && admins[id]) why = 'admin';
      }
      if (why) {
        refused.push({ grade: w.grade, cls: w.cls, upn: e, why });
        held++;
      } else keep.push(raw);
    });
    return held ? { ...w, students: keep, blankEmail: (w.blankEmail || 0) + held } : w;
  });
  return { want: out, refused };
}

/** 학교 전체(directoryScopeId '/') 관리자 역할을 가진 user id(대기 포함). 실행기의 Tenant-Admins와 같은 방법 */
export async function loadTenantAdminIds(graph: IGraphLike): Promise<{ [userId: string]: boolean }> {
  const all = async (path: string): Promise<{ principalId?: string; directoryScopeId?: string }[]> => {
    const out: { principalId?: string; directoryScopeId?: string }[] = [];
    let next: string | undefined = path;
    let guard = 0;
    while (next && guard++ < 200) {
      const r: { value?: { principalId?: string; directoryScopeId?: string }[]; '@odata.nextLink'?: string } = await graph.call('GET', next, undefined, undefined, AU_SCOPES);
      (r.value || []).forEach((v) => out.push(v));
      next = r['@odata.nextLink'];
    }
    if (next) throw new Error('관리자 역할 목록이 너무 길어 끝까지 읽지 못했습니다. 다시 시도해 주세요.');
    return out;
  };
  const set: { [userId: string]: boolean } = {};
  const add = (list: { principalId?: string; directoryScopeId?: string }[]): void =>
    list.forEach((a) => {
      if (a.principalId && a.directoryScopeId === '/') set[a.principalId] = true;
    });
  add(await all('/roleManagement/directory/roleAssignments'));
  try {
    add(await all('/roleManagement/directory/roleEligibilitySchedules'));
  } catch (e) {
    // PIM(Entra ID P2)이 없는 학교는 대기 역할을 읽을 수 없다(실행기와 같이 그때만 넘어감)
    if (!/licen|P2|AadPremium|PIM/i.test(String((e as { message?: string }).message || ''))) throw e;
  }
  return set;
}
