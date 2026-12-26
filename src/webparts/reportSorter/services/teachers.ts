import { userGet, userSet } from './store';
import { Graph, IDirUser, isStatus } from './graph';
import { IHomeroom, shortName } from './classify';

/** 선생님께 채팅 보내기: 받는 사람 목록과 묶음 */

export const NO_DEPT = '부서 미지정';

export interface ITeacher {
  id: string;
  name: string;
  displayName: string;
  email: string;
  /** 로그인 주소(mail과 다를 수 있음: 담임 명단에 UPN이 적혀도 같은 계정으로 보려고) */
  upn?: string;
  dept: string;
  title: string;
}

export interface IGroup {
  key: string;
  label: string;
  icon: string;
  ids: string[];
}

function lower(s?: string): string {
  return (s || '').trim().toLowerCase();
}

/** 학교 계정 중 선생님만: 같은 도메인, 사용 중, 학번 계정(26_10101 등 숫자로 시작) 제외 */
export function pickTeachers(users: IDirUser[], domain: string): ITeacher[] {
  const d = lower(domain);
  return users
    .filter((u) => u.accountEnabled !== false)
    .filter((u) => {
      const upn = lower(u.userPrincipalName);
      const at = upn.lastIndexOf('@');
      if (at < 0) return false;
      if (d && upn.slice(at + 1) !== d) return false;
      return !/^\d/.test(upn) && upn.indexOf('#ext#') < 0;
    })
    .map((u) => ({
      id: u.id,
      name: shortName(u.displayName),
      displayName: u.displayName,
      email: u.mail || u.userPrincipalName,
      upn: u.userPrincipalName,
      dept: (u.department || '').trim() || NO_DEPT,
      title: (u.jobTitle || '').trim()
    }))
    .sort((a, b) => a.name.localeCompare(b.name, 'ko'));
}

/** 부서별로 묶기(부서 이름순, '부서 미지정'은 맨 뒤) */
export function byDepartment(teachers: ITeacher[]): { dept: string; teachers: ITeacher[] }[] {
  const map: { [d: string]: ITeacher[] } = {};
  teachers.forEach((t) => (map[t.dept] = map[t.dept] || []).push(t));
  return Object.keys(map)
    .sort((a, b) => (a === NO_DEPT ? 1 : b === NO_DEPT ? -1 : a.localeCompare(b, 'ko')))
    .map((dept) => ({ dept, teachers: map[dept] }));
}

/**
 * 담임 명단의 선생님을 계정에서 찾기(이메일 우선, 없으면 이름).
 * 이름으로만 찾을 때 같은 이름 선생님이 둘 이상이면 누구인지 모르므로 고르지 않는다(M-23: 엉뚱한 분께 가지 않게)
 */
export function matchHomeroom(h: IHomeroom, teachers: ITeacher[]): ITeacher | undefined {
  const e = lower(h.teacherEmail);
  const byMail = e ? teachers.find((t) => lower(t.email) === e || lower(t.upn) === e) : undefined;
  if (byMail) return byMail;
  const n = (h.teacherName || '').trim();
  if (!n) return undefined;
  const same = teachers.filter((t) => t.name === n);
  return same.length === 1 ? same[0] : undefined;
}

/** 이름으로만 찾은 분: 같은 이름 계정이 둘 이상이면 누구인지 모르므로 고르지 않는다(M-23과 같은 규칙) */
export function onlyNamed(teachers: ITeacher[], t: ITeacher | undefined): ITeacher | undefined {
  return t && teachers.filter((x) => x.name === t.name).length === 1 ? t : undefined;
}

/** 빠른 묶음: 1·2·3학년 담임, 부장(직함에 '부장') */
export function quickGroups(teachers: ITeacher[], homerooms: IHomeroom[]): IGroup[] {
  const out: IGroup[] = [];
  [1, 2, 3].forEach((g) => {
    const ids: string[] = [];
    homerooms
      .filter((h) => h.grade === g)
      .sort((a, b) => a.cls - b.cls)
      .forEach((h) => {
        const t = matchHomeroom(h, teachers);
        if (t && ids.indexOf(t.id) < 0) ids.push(t.id);
      });
    out.push({ key: `hr${g}`, label: `${g}학년 담임`, icon: '🧑‍🏫', ids });
  });
  out.push({ key: 'head', label: '부장', icon: '⭐', ids: teachers.filter((t) => t.title.indexOf('부장') >= 0).map((t) => t.id) });
  return out;
}

export function searchTeachers(teachers: ITeacher[], q: string): ITeacher[] {
  const t = q.replace(/\s/g, '').toLowerCase();
  if (!t) return [];
  return teachers.filter((x) => (x.name + x.dept + x.title + x.email).replace(/\s/g, '').toLowerCase().indexOf(t) >= 0);
}

/** 받는 분 이름 넣기: {이름} → 김마상 */
export function personalize(text: string, t: ITeacher): string {
  return text.replace(/\{\s*이름\s*\}/g, t.name);
}

function esc(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c] as string);
}

export function messageHtml(text: string): string {
  return esc(text).replace(/\r?\n/g, '<br>');
}

/** OneDrive 파일의 eTag "{GUID},3" → Teams 첨부 id(GUID) */
export function attachmentId(eTag?: string): string | undefined {
  const m = /\{?([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})\}?/i.exec(eTag || '');
  return m ? m[1] : undefined;
}

// ---- 저장해 둔 받는 사람 묶음(앱 설정 폴더의 내 설정 파일) ----

export interface ISavedGroup {
  name: string;
  ids: string[];
}

/** 앱 설정 폴더의 내 설정 파일에 저장(예전에는 브라우저) */
export function loadSavedGroups(_userId: string): ISavedGroup[] {
  const g = userGet('chatGroups');
  return Array.isArray(g) ? g : [];
}

export function storeSavedGroups(_userId: string, groups: ISavedGroup[]): void {
  userSet('chatGroups', groups);
}

/** 지금 설정의 선생님 명단 출처(그룹들 + 더한 사람 − 뺀 사람) */
export function teacherSource(
  cfg: { teacherGroupMail?: string },
  settings: { teacherSource?: { groups: { mail: string; name?: string }[]; include?: { name: string; email?: string }[]; exclude?: string[] } },
  defaultGroup?: string
): { groups: { mail: string; name?: string }[]; include: { name: string; email?: string }[]; exclude: string[] } {
  if (settings.teacherSource) {
    return {
      groups: settings.teacherSource.groups || [],
      include: settings.teacherSource.include || [],
      exclude: (settings.teacherSource.exclude || []).map((x) => x.toLowerCase())
    };
  }
  const g = cfg.teacherGroupMail !== undefined ? cfg.teacherGroupMail : defaultGroup;
  return { groups: g ? [{ mail: g }] : [], include: [], exclude: [] };
}

/** 그룹 여러 개를 합쳐 선생님 목록을 만든다(그룹이 없으면 학교 계정 전체, addedOnly면 더한 분만) */
type TeacherSrc = { groups: { mail: string }[]; include: { name: string; email?: string }[]; exclude: string[]; addedOnly?: boolean };

/** 지도 당번 선생님 명단: 앱 선생님 명단과 달리 그룹이 없으면 더한 분만 들어간다(몇 분만 더했는데 학교 계정 전체가 들어가지 않게, R6C-2) */
export function dutyTeacherSource(p: { groups?: { mail: string }[]; include?: { name: string; email?: string }[]; exclude?: string[] }): TeacherSrc {
  return { groups: p.groups || [], include: p.include || [], exclude: (p.exclude || []).map(lower), addedOnly: true };
}

/**
 * 같은 명단은 잠시 기억해 두고 다시 읽지 않는다(메모리에만, 실패하면 다음에 다시).
 * 오래 켜 둔 앱(API 서버 포함)이 새로 온 선생님을 못 찾거나 떠난 선생님께 계속 보내지 않게 10분이 지나면 새로 읽는다(M-11)
 */
export const TEACHER_CACHE_MS = 10 * 60 * 1000;
const listCache: { [key: string]: { p: Promise<ITeacher[]>; at: number } } = {};

export function loadTeacherList(graph: Graph, src: TeacherSrc, myUpn: string, now: number = Date.now()): Promise<ITeacher[]> {
  const key = JSON.stringify([src.groups.map((g) => lower(g.mail)), src.include.map((p) => lower(p.email)), src.exclude.map(lower), lower(myUpn), !!src.addedOnly]);
  const hit = listCache[key];
  if (!hit || now - hit.at > TEACHER_CACHE_MS || now < hit.at) {
    const p = fetchTeacherList(graph, src, myUpn);
    const entry = { p, at: now };
    listCache[key] = entry;
    p.catch(() => {
      if (listCache[key] === entry) delete listCache[key];
    });
  }
  return listCache[key].p;
}

async function fetchTeacherList(graph: Graph, src: TeacherSrc, myUpn: string): Promise<ITeacher[]> {
  const domain = myUpn.slice(myUpn.lastIndexOf('@') + 1);
  let users: IDirUser[] = [];
  if (src.groups.length) {
    const lists = await Promise.all(src.groups.map((g) => graph.listGroupUsers(g.mail)));
    users = ([] as IDirUser[]).concat(...lists);
  } else if (!src.addedOnly) {
    users = await graph.listUsers();
  }
  const seen: { [id: string]: boolean } = {};
  users = users.filter((u) => (seen[u.id] ? false : (seen[u.id] = true)));
  const wanted = src.include.filter((p) => p.email && !users.some((u) => lower(u.mail || u.userPrincipalName) === lower(p.email)));
  for (const p of wanted) {
    const u = await graph
      .call<IDirUser>('GET', `/users/${encodeURIComponent(p.email!)}?$select=id,displayName,mail,userPrincipalName,department,jobTitle,accountEnabled`)
      .catch((e) => {
        // 더한 분만으로 만드는 명단은 잠깐 못 읽은 분이 말없이 빠지지 않게 멈춘다(없어진 계정만 뺀다)
        if (src.addedOnly && !isStatus(e, 404)) throw e;
        return undefined;
      });
    if (u) users.push(u);
  }
  const ex = src.exclude.map(lower);
  const extra = src.include.map((p) => lower(p.email));
  // 더한 사람은 도메인·학생 계정 거르기와 상관없이 넣는다
  const base = pickTeachers(users, domain);
  // 더한 사람도 사용 중지된 계정은 뺀다(M-39: 떠난 선생님께 보내지 않게)
  const forced = users
    .filter((u) => u.accountEnabled !== false && extra.indexOf(lower(u.mail || u.userPrincipalName)) >= 0 && !base.some((t) => t.id === u.id))
    .map((u) => ({
      id: u.id,
      name: shortName(u.displayName),
      displayName: u.displayName,
      email: u.mail || u.userPrincipalName,
      upn: u.userPrincipalName,
      dept: (u.department || '').trim() || NO_DEPT,
      title: (u.jobTitle || '').trim()
    }));
  return base.concat(forced).filter((t) => ex.indexOf(lower(t.email)) < 0);
}

export const OTHER_DEPT = '그 밖의 선생님';

/** 부서별 목록: 관리자가 정한 묶음이 있으면 그것(이메일로 맞춤, 어느 부서에도 없는 선생님은 맨 끝 '그 밖의 선생님'), 없으면 계정의 부서 */
export function deptTree(teachers: ITeacher[], setting?: { name: string; people: { name: string; email?: string }[] }[]): { dept: string; teachers: ITeacher[] }[] {
  if (!setting || !setting.length) return byDepartment(teachers);
  const byMail: { [m: string]: ITeacher } = {};
  teachers.forEach((t) => t.email && (byMail[lower(t.email)] = t));
  const used: { [id: string]: boolean } = {};
  const out = setting
    .filter((d) => d && d.name)
    .map((d) => {
      const list: ITeacher[] = [];
      (d.people || []).forEach((p) => {
        const t = (p.email && byMail[lower(p.email)]) || onlyNamed(teachers, teachers.find((x) => x.name === p.name));
        if (t && list.indexOf(t) < 0) {
          list.push(t);
          used[t.id] = true;
        }
      });
      return { dept: d.name, teachers: list };
    })
    .filter((d) => d.teachers.length > 0);
  const rest = teachers.filter((t) => !used[t.id]);
  if (rest.length) out.push({ dept: OTHER_DEPT, teachers: rest });
  return out;
}

/** 계정 정보(부서 등)를 바꾼 뒤 이 앱에서 바로 새 값을 쓰게 명단 기억을 비운다(1.76.0) */
/**
 * 메일 → 보일 이름(R8U-5: 관리자 안내에서 메일만으로는 누군지 알아보기 어려움). 선생님 목록·담임 명단·설정의 사람으로 찾는다.
 * 같은 이름이 둘 이상이면 '이름(메일)', 이름을 모르면 메일 그대로.
 */
export function mailLabeler(people: { name?: string; email?: string; upn?: string }[]): (mail: string) => string {
  const byMail: { [mail: string]: string } = {};
  const mailsOf: { [name: string]: string[] } = {};
  people.forEach((p) => {
    const n = String((p && p.name) || '').trim();
    const ms = [p && p.email, p && p.upn].map((x) => lower(x).trim()).filter((x) => !!x);
    if (!n || !ms.length) return;
    ms.forEach((m) => {
      if (!byMail[m]) byMail[m] = n;
    });
    const l = mailsOf[n] || (mailsOf[n] = []);
    if (!ms.some((m) => l.indexOf(m) >= 0)) l.push(ms[0]);
  });
  return (mail: string): string => {
    const n = byMail[lower(mail).trim()];
    if (!n) return mail;
    return (mailsOf[n] || []).length > 1 ? `${n}(${mail})` : n;
  };
}

export function clearTeacherCache(): void {
  Object.keys(listCache).forEach((k) => delete listCache[k]);
}
