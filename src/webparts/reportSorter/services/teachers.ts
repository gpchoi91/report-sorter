import { IDirUser } from './graph';
import { IHomeroom, shortName } from './classify';

/** 선생님께 채팅 보내기: 받는 사람 목록과 묶음 */

export const NO_DEPT = '부서 미지정';

export interface ITeacher {
  id: string;
  name: string;
  displayName: string;
  email: string;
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

/** 담임 명단의 선생님을 계정에서 찾기(이메일 우선, 없으면 이름) */
export function matchHomeroom(h: IHomeroom, teachers: ITeacher[]): ITeacher | undefined {
  const e = lower(h.teacherEmail);
  return (e && teachers.find((t) => lower(t.email) === e)) || teachers.find((t) => t.name === h.teacherName.trim());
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

/** 받는 분 이름 넣기: {이름} → 김영연 */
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

// ---- 저장해 둔 받는 사람 묶음(브라우저에 저장) ----

export interface ISavedGroup {
  name: string;
  ids: string[];
}

const SAVED_KEY = 'reportSorter.chatGroups';

export function loadSavedGroups(userId: string): ISavedGroup[] {
  try {
    const all = JSON.parse(localStorage.getItem(SAVED_KEY) || '{}');
    return Array.isArray(all[userId]) ? all[userId] : [];
  } catch {
    return [];
  }
}

export function storeSavedGroups(userId: string, groups: ISavedGroup[]): void {
  try {
    const all = JSON.parse(localStorage.getItem(SAVED_KEY) || '{}');
    all[userId] = groups;
    localStorage.setItem(SAVED_KEY, JSON.stringify(all));
  } catch {
    /* 저장 못 해도 기능은 그대로 */
  }
}
