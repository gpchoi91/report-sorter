import { IClubInfo, IClubTeacher } from './myClass';

/**
 * 학생 한 명씩 동아리 넣기·빼기·바꾸기(M365 간편 관리센터 계정 만들기·계정 바꾸기·학적변동 계정, 2.3.0).
 * 학생 동아리는 '학생 동아리 편성' 파일 한 곳에만 둔다(우리 반·학생 정보 내보내기·API가 모두 읽음).
 * 담당 교사·수업 위치는 '동아리 목록'에서 붙으므로 학생 줄에는 동아리 이름만 적는다.
 */

export type ClubMode = 'set' | 'add' | 'remove';
export const CLUB_MODE_TEXT: Record<ClubMode, string> = {
  add: '넣기',
  remove: '빼기',
  set: '이것으로 바꾸기'
};

export interface IClubEdit {
  /** 학번 5자리 */
  id: string;
  name: string;
  mode: ClubMode;
  /** 동아리 이름. remove에서 비우면 그 학생의 동아리를 모두 뺀다 */
  clubs: string[];
}

export interface IClubEditChange {
  id: string;
  name: string;
  kind: 'add' | 'update' | 'same' | 'conflict';
  before: string[];
  after: string[];
  /** 동아리 목록에 없는 동아리(담당 교사 없음) */
  noTeacher: string[];
  other?: string;
}

const sq = (s: unknown): string => String(s || '').replace(/\s/g, '');
const key = (s: unknown): string => sq(s).toLowerCase();

/** 빈칸·겹침을 뺀 동아리 이름(쉼표로 여러 개 적어도 나눔). 가운뎃점은 '수학·과학 탐구반'처럼 이름에 들어가므로 나누지 않는다 */
export function cleanClubs(list: string[]): string[] {
  const out: string[] = [];
  list
    .reduce((a, x) => a.concat(String(x || '').split(/[,，、;\n]/)), [] as string[])
    .map((x) => x.trim().replace(/\s+/g, ' '))
    .filter((x) => !!x)
    .forEach((x) => {
      if (!out.some((o) => key(o) === key(x))) out.push(x);
    });
  return out;
}

/** 동아리 이름에 쓸 수 없는 글자: 학생 시트 한 칸에 여러 동아리를 쉼표로 잇기 때문(넣으면 두 동아리로 읽힘) */
export const CLUB_NAME_BAD = /[,，、]/;

/** 쓸 수 없는 글자(쉼표)가 든 동아리 이름(겹침 없이) */
export function badClubNames(list: string[]): string[] {
  const out: string[] = [];
  list.forEach((x) => {
    const v = String(x || '').trim();
    if (v && CLUB_NAME_BAD.test(v) && out.indexOf(v) < 0) out.push(v);
  });
  return out;
}

export function clubNameError(bad: string[]): string {
  return `동아리 이름에는 쉼표(, ， 、)를 쓸 수 없습니다(학생 시트 한 칸에 여러 동아리를 쉼표로 잇기 때문에 두 동아리로 읽힙니다): ${bad
    .slice(0, 5)
    .map((x) => `'${x}'`)
    .join(' ')}${bad.length > 5 ? ` 외 ${bad.length - 5}개` : ''}. 이름을 바꿔 주세요.`;
}

export interface IClubMember {
  id: string;
  name: string;
  club: string;
}

export interface IClubDirEntry extends IClubInfo {
  /** 학생 편성에 들어간 학생 수 */
  students: number;
  /** 동아리 목록에 있는 동아리인지(아니면 학생 편성에만 적힘) */
  listed: boolean;
}

/** 동아리 목록 + 학생 편성에만 적힌 동아리(이름 순) */
export function clubDirectory(dir: IClubInfo[], members: IClubMember[] = []): IClubDirEntry[] {
  const by: { [k: string]: IClubDirEntry } = {};
  dir.forEach((d) => {
    const k = key(d.club);
    if (k && !by[k]) by[k] = { club: d.club.trim(), teachers: d.teachers.map((t) => ({ ...t })), place: d.place || '', students: 0, listed: true };
  });
  members.forEach((m) => {
    const k = key(m.club);
    if (!k) return;
    const x = (by[k] = by[k] || { club: m.club.trim(), teachers: [], place: '', students: 0, listed: false });
    x.students++;
  });
  return Object.keys(by)
    .map((k) => by[k])
    .sort((a, b) => (a.club < b.club ? -1 : a.club > b.club ? 1 : 0));
}

/** 동아리 이름 → 목록에 적힌 이름(띄어쓰기·대소문자가 달라도 같은 동아리) */
export function canonicalClub(dir: IClubInfo[], club: string): { club: string; teachers: IClubTeacher[]; place: string; known: boolean } {
  const d = dir.filter((x) => key(x.club) === key(club))[0];
  return d ? { club: d.club, teachers: d.teachers, place: d.place || '', known: true } : { club: club.trim().replace(/\s+/g, ' '), teachers: [], place: '', known: false };
}

/**
 * 학생 동아리 바꾸기(순수 함수). 담당 교사·수업 위치는 동아리 목록에서 붙으므로 학생 편성에는 동아리 이름만 둔다.
 * 같은 학번에 다른 이름 학생이 있으면 건드리지 않음(conflict). newClubs: 목록에 없어 새로 넣어야 할 동아리
 */
export function applyClubEdits(prev: IClubMember[], dir: IClubInfo[], edits: IClubEdit[]): { members: IClubMember[]; changes: IClubEditChange[]; newClubs: string[] } {
  let list = prev.map((r) => ({ id: r.id, name: r.name, club: r.club }));
  const changes: IClubEditChange[] = [];
  const newClubs: string[] = [];
  for (const e of edits) {
    const id = String(e.id || '').replace(/\D/g, '').slice(-5);
    const name = String(e.name || '').trim();
    const rows = list.filter((r) => r.id === id);
    const mine = rows.filter((r) => !sq(r.name) || !sq(name) || sq(r.name) === sq(name));
    const others = rows.filter((r) => mine.indexOf(r) < 0);
    const before = mine.map((r) => r.club);
    if (id.length !== 5) {
      changes.push({ id, name, kind: 'conflict', before, after: before, noTeacher: [], other: '학번을 알 수 없습니다' });
      continue;
    }
    // 학번 자리마다 동아리를 읽는 곳(우리 반 등)이 있어, 같은 학번에 다른 학생 줄이 남아 있으면 섞이지 않게 멈춘다
    if (others.length) {
      changes.push({
        id,
        name,
        kind: 'conflict',
        before,
        after: before,
        noTeacher: [],
        other: `학생 동아리 편성에 같은 학번의 다른 학생(${Array.from(new Set(others.map((r) => r.name))).join(', ')}) 줄이 있어 바꾸지 않았습니다. 그 줄을 먼저 정리해 주세요`
      });
      continue;
    }
    const want = cleanClubs(e.clubs).map((c) => canonicalClub(dir, c).club);
    let after: string[];
    if (e.mode === 'set') after = want;
    else if (e.mode === 'add') after = before.concat(want.filter((w) => !before.some((b) => key(b) === key(w))));
    else after = want.length ? before.filter((b) => !want.some((w) => key(w) === key(b))) : [];
    const same = before.length === after.length && before.every((b, i) => key(b) === key(after[i]));
    if (same) {
      changes.push({ id, name, kind: 'same', before, after: before, noTeacher: [] });
      continue;
    }
    // 그 학생 줄이 있던 자리에 넣는다(파일 순서가 크게 바뀌지 않게)
    const at = mine.length ? list.indexOf(mine[0]) : -1;
    list = list.filter((r) => mine.indexOf(r) < 0);
    const pos = at >= 0 ? Math.min(at, list.length) : list.length;
    const nm = (mine[0] && mine[0].name) || name;
    list.splice(pos, 0, ...after.map((club) => ({ id, name: nm, club })));
    const unknown = after.filter((a) => !canonicalClub(dir, a).known && !prev.some((p) => key(p.club) === key(a)));
    unknown.forEach((u) => {
      if (!newClubs.some((n) => key(n) === key(u))) newClubs.push(u);
    });
    changes.push({ id, name, kind: mine.length ? 'update' : 'add', before, after, noTeacher: after.filter((a) => !canonicalClub(dir, a).known) });
  }
  return { members: list, changes, newClubs };
}

/** 미리 보기 한 줄 */
export function clubChangeText(c: IClubEditChange): string {
  const show = (l: string[]): string => (l.length ? l.join(', ') : '없음');
  if (c.kind === 'conflict') return `${c.name}(${c.id}): ${c.other || '바꾸지 않음'}`;
  if (c.kind === 'same') return `${c.name}(${c.id}): 그대로(${show(c.before)})`;
  return `${c.name}(${c.id}): ${show(c.before)} → ${show(c.after)}${c.noTeacher.length ? ` (동아리 목록에 없어 담당 교사 없음: ${c.noTeacher.join(', ')})` : ''}`;
}
