import { IScheduleGrid, parseTeacherSlot, slotTexts } from './schedule';
import { ITeacher, onlyNamed } from './teachers';
import { IHomonymLink, homonymBases, homonymEmail, sameName } from './names';
import type { IPerson, ISubjectSetting } from './config';

/**
 * 받는 선생님 고르기 › 교과별: 교사 시간표의 과목(약칭)으로 교과 › 과목 › 선생님 목록을 만든다.
 * 시간표에 교과 칸이 없어 과목 약칭을 아래 표로 교과에 넣는다. 표에 없는 과목은 '기타'.
 * 논술·심리·진로·창체처럼 여러 교과 선생님이 맡는 과목은 '교양·창체'로 따로 묶는다.
 */

export const SUBJECT_ORDER = ['국어', '수학', '영어', '사회', '과학', '체육', '예술', '정보', '제2외국어', '한문', '교양·창체', '기타'];

/** 약칭 → [교과, 풀이(모르면 '')] */
const COURSES: { [short: string]: [string, string] } = {
  국어: ['국어', ''],
  화언: ['국어', '화법과 언어'],
  화작: ['국어', '화법과 작문'],
  언매: ['국어', '언어와 매체'],
  독글: ['국어', '독서 토론과 글쓰기'],
  심국: ['국어', '심화 국어'],
  문학: ['국어', ''],
  독서: ['국어', ''],
  수학: ['수학', ''],
  미적: ['수학', '미적분'],
  미2: ['수학', '미적분Ⅱ'],
  확통: ['수학', '확률과 통계'],
  기하: ['수학', ''],
  심수: ['수학', '심화 수학'],
  영어: ['영어', ''],
  영어2: ['영어', '영어Ⅱ'],
  영독: ['영어', '영어 독해와 작문'],
  심영: ['영어', '심화 영어'],
  통사: ['사회', '통합사회'],
  국사: ['사회', '한국사'],
  한탐: ['사회', ''],
  동사: ['사회', '동아시아사'],
  세계: ['사회', '세계사'],
  사문: ['사회', '사회·문화'],
  정법: ['사회', '정치와 법'],
  경제: ['사회', ''],
  사탐법: ['사회', ''],
  한지: ['사회', '한국지리'],
  여행: ['사회', '여행지리'],
  생윤: ['사회', '생활과 윤리'],
  현윤: ['사회', '현대사회와 윤리'],
  고전: ['사회', '고전과 윤리'],
  윤사: ['사회', '윤리와 사상'],
  통과: ['과학', '통합과학'],
  실험: ['과학', '과학탐구실험'],
  융과: ['과학', '융합과학'],
  고급: ['과학', ''],
  역학: ['과학', '역학과 에너지'],
  물리: ['과학', '물리학'],
  물리2: ['과학', '물리학Ⅱ'],
  화학: ['과학', ''],
  화학2: ['과학', '화학Ⅱ'],
  생명: ['과학', '생명과학'],
  생명2: ['과학', '생명과학Ⅱ'],
  세포: ['과학', '세포와 물질대사'],
  지구: ['과학', '지구과학'],
  지구2: ['과학', '지구과학Ⅱ'],
  지스: ['과학', '지구시스템과학'],
  체육: ['체육', ''],
  체육2: ['체육', ''],
  체탐: ['체육', '체육 탐구'],
  스포: ['체육', '스포츠 생활'],
  음악: ['예술', ''],
  음비: ['예술', '음악 감상과 비평'],
  음연: ['예술', '음악 연주'],
  미술: ['예술', ''],
  미비: ['예술', ''],
  정보: ['정보', ''],
  인공: ['정보', '인공지능 기초'],
  데과: ['정보', '데이터 과학'],
  일본: ['제2외국어', '일본어'],
  일본2: ['제2외국어', '일본어Ⅱ'],
  중국: ['제2외국어', '중국어'],
  언한: ['한문', '언어생활과 한자'],
  한문: ['한문', ''],
  논술: ['교양·창체', ''],
  심리: ['교양·창체', '심리학'],
  진로: ['교양·창체', ''],
  창체: ['교양·창체', '창의적 체험활동']
};

/**
 * 과목 이름인지(약칭·풀이·교과 이름). 시간표에서 수업 칸이 없는 이름 줄이 교사가 아닌 구분 줄('국어'·'수학')인지 볼 때(3회차 C8)
 */
export function isSubjectWord(word: string): boolean {
  const t = (word || '').trim();
  if (!t) return false;
  if (Object.prototype.hasOwnProperty.call(COURSES, t) || SUBJECT_ORDER.indexOf(t) >= 0) return true;
  return Object.keys(COURSES).some((k) => COURSES[k][1] === t);
}

export function subjectOf(short: string): string {
  const c = COURSES[short];
  if (c) return c[0];
  // 합반 표기 '화작/문학': 나눠서 처음으로 아는 약칭의 교과
  const parts = short.split(/[/,·]/).map((x) => x.trim());
  if (parts.length > 1) for (const p of parts) if (COURSES[p]) return COURSES[p][0];
  return '기타';
}

export function courseLabel(short: string): string {
  const c = COURSES[short];
  return c && c[1] ? `${short} (${c[1]})` : short;
}

export interface ISubjectCourse {
  short: string;
  label: string;
  ids: string[];
}

export interface ISubjectGroup {
  subject: string;
  /** 세부 교과 없이 선생님을 바로 보이기 */
  direct?: boolean;
  /** 이 교과 과목을 하나라도 맡은 선생님 */
  ids: string[];
  courses: ISubjectCourse[];
}

/**
 * 교사 시간표 → 교과 › 과목 › 선생님(이름으로 명단과 맞춤, 명단에 없는 이름은 뺌).
 * 같은 이름 선생님(괄호만 다름)은 담임 명단 이메일·연결표(known)로 계정을 정하고, 못 정하면 명단에 없는 이름으로 둔다.
 * 시간표에 이름만 있고 같은 이름 계정이 둘 이상이어도 누구인지 몰라 명단에 없는 이름으로 둔다(엉뚱한 분께 가지 않게).
 */
export function subjectTree(
  grid: IScheduleGrid,
  teachers: ITeacher[],
  known: { homerooms?: { teacherName: string; teacherEmail?: string }[]; links?: IHomonymLink[]; names?: string[] } = {}
): { groups: ISubjectGroup[]; missing: string[] } {
  const byName: { [name: string]: ITeacher } = {};
  teachers.forEach((t) => {
    if (!byName[t.name]) byName[t.name] = t;
  });
  const courses: { [short: string]: string[] } = {};
  const missing: string[] = [];
  const hom = homonymBases(grid.rows.map((r) => r.name).concat(known.names || []));
  grid.rows.forEach((r) => {
    const h = homonymEmail(r.name, hom, known.homerooms, known.links);
    const t =
      h.kind === 'email'
        ? teachers.find((x) => x.email.toLowerCase() === h.email)
        : h.kind === 'unknown'
          ? undefined
          : onlyNamed(teachers, byName[r.name] || byName[r.name.replace(/\s+/g, '')] || teachers.find((x) => sameName(r.name, x.name, hom)));
    if (!t) {
      if (r.slots.some((s) => s.text) && missing.indexOf(r.name) < 0) missing.push(r.name);
      return;
    }
    r.slots.forEach((s) => {
      if (!s.text) return;
      for (const line of slotTexts(s)) {
        const short = parseTeacherSlot(line).subject.trim();
        if (!short) continue;
        const list = courses[short] || (courses[short] = []);
        if (list.indexOf(t.id) < 0) list.push(t.id);
      }
    });
  });
  const groups: { [subject: string]: ISubjectGroup } = {};
  Object.keys(courses).forEach((short) => {
    const subject = subjectOf(short);
    const g = groups[subject] || (groups[subject] = { subject, ids: [], courses: [] });
    g.courses.push({ short, label: courseLabel(short), ids: courses[short] });
    courses[short].forEach((id) => g.ids.indexOf(id) < 0 && g.ids.push(id));
  });
  const order = (s: string): number => {
    const i = SUBJECT_ORDER.indexOf(s);
    return i < 0 ? SUBJECT_ORDER.length : i;
  };
  const out = Object.keys(groups)
    .map((k) => groups[k])
    .sort((a, b) => order(a.subject) - order(b.subject));
  out.forEach((g) => g.courses.sort((a, b) => b.ids.length - a.ids.length || (a.short < b.short ? -1 : 1)));
  return { groups: out, missing };
}

/** 관리자가 정한 묶음 → 화면용(이메일로 명단과 맞춤, 없으면 이름으로. 같은 이름이 둘이면 고르지 않음) */
export function subjectTreeFromSetting(setting: ISubjectSetting[], teachers: ITeacher[]): { groups: ISubjectGroup[]; missing: string[]; admin: boolean } {
  const byMail: { [m: string]: ITeacher } = {};
  teachers.forEach((t) => t.email && (byMail[t.email.toLowerCase()] = t));
  const missing: string[] = [];
  const groups = setting
    .filter((g) => g && g.name)
    .map((g) => {
      const ids: string[] = [];
      const idsOf = (people: IPerson[] | undefined): string[] => {
        const out: string[] = [];
        (people || []).forEach((p) => {
          const t = (p.email && byMail[p.email.toLowerCase()]) || onlyNamed(teachers, teachers.find((x) => x.name === p.name));
          if (!t) {
            if (missing.indexOf(p.name) < 0) missing.push(p.name);
            return;
          }
          if (out.indexOf(t.id) < 0) out.push(t.id);
          if (ids.indexOf(t.id) < 0) ids.push(t.id);
        });
        return out;
      };
      if (g.direct) {
        idsOf(g.people);
        return { subject: g.name, ids, courses: [], direct: true };
      }
      const courses = (g.courses || []).map((c) => ({ short: c.name, label: c.name, ids: idsOf(c.people) }));
      return { subject: g.name, ids, courses };
    });
  return { groups, missing, admin: true };
}

/** 화면용 묶음 → 저장 형식(관리자가 시간표에서 불러와 고칠 때) */
export function settingFromTree(groups: ISubjectGroup[], teachers: ITeacher[]): ISubjectSetting[] {
  const byId: { [id: string]: ITeacher } = {};
  teachers.forEach((t) => (byId[t.id] = t));
  const person = (id: string): IPerson | undefined => (byId[id] ? { name: byId[id].name, email: byId[id].email } : undefined);
  return groups.map((g) => ({
    name: g.subject,
    courses: g.courses.map((c) => ({ name: c.label, people: c.ids.map(person).filter((p): p is IPerson => !!p) }))
  }));
}
