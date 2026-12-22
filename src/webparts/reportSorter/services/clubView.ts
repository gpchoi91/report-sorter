import { IClubInfo, IClubRow, IClubTeacher, clubKey } from './myClass';
import { INamedStudent, sameStudentName } from './studentName';

/**
 * 동아리를 화면에 보이는 규칙(우리 반 › 학생, 수업·분반 조회). 2026-12-22 사용자 요청: '동아리(선생님)' 모양.
 * 수업 위치는 괄호에 넣지 않는다(칸에 마우스를 올리거나 수업·분반 조회 › 동아리에서 봄)
 */

export const NO_CLUB_TEACHER = '담당 교사 없음';

/** 담당 교사 이름들('김가, 이나'). 없으면 '' */
export function clubTeacherNames(c: { teachers: IClubTeacher[] }): string {
  return c.teachers
    .map((t) => (t.name || '').trim())
    .filter((n) => !!n)
    .join(', ');
}

/** '동아리(선생님)'. 담당 교사를 모르면 동아리 이름만 */
export function clubText(c: Pick<IClubRow, 'club' | 'teachers'>): string {
  const t = clubTeacherNames(c);
  return t ? `${c.club}(${t})` : c.club;
}

/** 마우스를 올리면 보이는 글: 담당 교사가 없다는 것과 수업 위치. 알릴 것이 없으면 undefined */
export function clubHover(list: IClubRow[]): string | undefined {
  const t = list
    .map((c) => {
      const more = [clubTeacherNames(c) ? '' : NO_CLUB_TEACHER, c.place ? `수업 위치 ${c.place}` : ''].filter((x) => !!x);
      return more.length ? `${c.club}: ${more.join(' · ')}` : '';
    })
    .filter((x) => !!x);
  return t.length ? t.join('\n') : undefined;
}

/** 이 학생의 동아리 줄. 번호를 이어 쓴 전입생에게 옛 학생 동아리가 붙지 않게 이름(정식 이름 포함)까지 본다 */
export function clubsOfStudent(clubs: IClubRow[], s: INamedStudent & { id: string }): IClubRow[] {
  return clubs.filter((c) => c.id === s.id && (!c.name || !s.name || sameStudentName(s, c.name)));
}

export interface IClubGroup {
  key: string;
  club: string;
  teachers: IClubTeacher[];
  place: string;
  /** 학번 순 */
  members: { id: string; name: string }[];
}

/** 동아리마다 학생 묶음(이름 순). 학생이 없는 목록 동아리도 보이고, 목록에 없는 동아리는 담당 교사 없이 보인다 */
export function clubGroups(clubs: IClubRow[], dir: IClubInfo[] = []): IClubGroup[] {
  const by: { [k: string]: IClubGroup } = {};
  const at = (c: { club: string; teachers: IClubTeacher[]; place?: string }): IClubGroup | undefined => {
    const key = clubKey(c.club);
    if (!key) return undefined;
    return (by[key] = by[key] || { key, club: c.club.trim(), teachers: c.teachers, place: c.place || '', members: [] });
  };
  dir.forEach(at);
  clubs.forEach((c) => {
    const g = at(c);
    if (g && !g.members.some((m) => m.id === c.id && m.name === c.name)) g.members.push({ id: c.id, name: c.name });
  });
  return Object.keys(by)
    .map((k) => by[k])
    .map((g) => ({ ...g, members: g.members.slice().sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0)) }))
    .sort((a, b) => a.club.localeCompare(b.club, 'ko', { numeric: true }));
}

/** 동아리 이름·선생님·수업 위치·학생 이름·학번으로 거르기(띄어쓰기·대소문자 무시) */
export function filterClubs(groups: IClubGroup[], q: string): IClubGroup[] {
  const sq = (x: string): string => x.replace(/\s/g, '').toLowerCase();
  const f = sq(q);
  if (!f) return groups;
  return groups.filter((g) => sq(`${g.club}|${clubTeacherNames(g)}|${g.place}`).indexOf(f) >= 0 || g.members.some((m) => sq(m.name).indexOf(f) >= 0 || m.id === f));
}
