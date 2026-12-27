import type { ISubjectSetting } from './config';
import { IScheduleGrid, parseTeacherSlot, slotTexts } from './schedule';
import { ITeacher, NO_DEPT } from './teachers';
import { SUBJECT_ORDER, subjectOf } from './subjects';

/**
 * 시간표 짜기 › 명단에서 선생님 고르기(사용자 요청 2026-12-28 "명단에서 클릭으로 고를 수 있도록").
 * 이름은 학교 계정의 선생님 명단(채팅 보내기와 같은 것)과 지금 교사 시간표에서, 과목은 관리자가 묶은 교과(없으면 교사 시간표)에서 가져온다.
 */
export interface IRosterPerson {
  /** 시수에 들어갈 이름. 이름이 같은 분이 있으면 '이바다(음악)' */
  name: string;
  /** 찾기에 쓰는 글(과목 이름들) */
  find: string;
  /** 시간표에 이름이 같은 분이 있는데 누구인지 몰라, 같은 분일 수 있음 */
  same?: string;
}
export interface IRosterGroup {
  subject: string;
  people: IRosterPerson[];
}
/** 과목을 알 수 없는 분(올해 수업이 없거나 새로 오신 분) */
export const NO_SUBJECT = '과목 모름';
/** 여러 과목 선생님이 함께 맡아, 다른 과목이 있으면 그쪽에 넣을 것 */
const LOOSE = ['교양·창체', '기타'];
/** 이 교과는 교과 이름보다 과목 이름이 알아보기 쉽다 */
const WIDE = ['예술', '제2외국어'].concat(LOOSE);

const clean = (s: string): string => s.replace(/\s/g, '');
const base = (s: string): string => clean(s).replace(/\(.*\)$/, '');
const lower = (s?: string): string => (s || '').trim().toLowerCase();

interface IOne {
  name: string;
  subject: string;
  /** 가장 많이 맡은 과목 */
  course: string;
  courses: string[];
  dept: string;
  /** 지금 시간표에 적힌 이름 그대로라 바꾸지 않는다 */
  row?: boolean;
}

/** 시간표 한 줄에서 가장 많이 맡은 교과와 과목 */
function taught(grid: IScheduleGrid | undefined): { [row: string]: { subject: string; course: string; courses: string[] } } {
  const out: { [row: string]: { subject: string; course: string; courses: string[] } } = {};
  (grid ? grid.rows : []).forEach((r) => {
    const n: { [c: string]: number } = {};
    r.slots.forEach((s) =>
      slotTexts(s).forEach((t) => {
        const c = parseTeacherSlot(t).subject.trim();
        if (c) n[c] = (n[c] || 0) + 1;
      })
    );
    const courses = Object.keys(n).sort((a, b) => n[b] - n[a]);
    if (!courses.length) return;
    const by: { [s: string]: number } = {};
    courses.forEach((c) => (by[subjectOf(c)] = (by[subjectOf(c)] || 0) + n[c]));
    const all = Object.keys(by).sort((a, b) => by[b] - by[a]);
    const subject = all.filter((x) => LOOSE.indexOf(x) < 0)[0] || all[0];
    out[clean(r.name)] = { subject, course: courses.filter((c) => subjectOf(c) === subject)[0], courses };
  });
  return out;
}

export function rosterGroups(teachers: ITeacher[], grid: IScheduleGrid | undefined, setting?: ISubjectSetting[]): IRosterGroup[] {
  const rows = taught(grid);
  const rowsOf = (b: string): string[] => Object.keys(rows).filter((r) => base(r) === b);
  const accounts: { [b: string]: ITeacher[] } = {};
  teachers.forEach((t) => (accounts[base(t.name)] = accounts[base(t.name)] || []).push(t));
  /** 관리자가 묶은 교과: 이메일, 없으면 이름(이름이 같은 분이 없을 때만) */
  const set = (setting || []).filter((g) => g && g.name);
  const placed = (t: ITeacher): { subject: string; courses: string[] } | undefined => {
    const hit = (p: { name: string; email?: string }): boolean => (p.email ? [lower(t.email), lower(t.upn)].indexOf(lower(p.email)) >= 0 : clean(p.name) === clean(t.name) && accounts[base(t.name)].length === 1);
    for (const g of set) {
      const l = (g.courses || []).filter((c) => (c.people || []).some(hit)).map((c) => c.name);
      if (l.length || (g.people || []).some(hit)) return { subject: g.name, courses: l };
    }
    return undefined;
  };
  const all: IOne[] = [];
  Object.keys(accounts).forEach((b) => {
    const acc = accounts[b];
    const mine = rowsOf(b);
    // 시간표에 '이바다(국어)'·'이바다(음악)'처럼 갈라 적힌 분은 계정의 이름만으로 누구인지 몰라 시간표의 이름을 쓴다
    if (mine.length > 1 && mine.length >= acc.length) return;
    acc.forEach((t) => {
      const row = acc.length === 1 && mine.length === 1 ? rows[mine[0]] : undefined;
      const p = placed(t);
      all.push({
        name: row && /\(/.test(mine[0]) ? mine[0] : clean(t.name),
        subject: p ? p.subject : row ? row.subject : NO_SUBJECT,
        course: row ? row.course : p ? p.courses[0] || p.subject : '',
        courses: (p ? p.courses : []).concat(row ? row.courses : []),
        dept: t.dept === NO_DEPT ? '' : clean(t.dept)
      });
    });
  });
  // 계정 명단에 없지만 지금 시간표에 수업이 있는 분(시간강사 등)
  Object.keys(rows).forEach((r) => {
    const acc = accounts[base(r)] || [];
    const mine = rowsOf(base(r));
    // 이름이 같은 계정이 더 많으면 누가 시간표의 그분인지 몰라, 시간표의 이름도 그대로 함께 보여 준다
    if (acc.length === 1 && mine.length === 1) return;
    if (!all.some((x) => x.row && x.name === r)) all.push({ name: r, subject: rows[r].subject, course: rows[r].course, courses: rows[r].courses, dept: '', row: true });
  });
  // 이름이 같은 분은 괄호로 가른다: 과목 → 부서 → 번호
  const used: { [n: string]: boolean } = {};
  const count: { [n: string]: number } = {};
  all.forEach((x) => (count[x.name] = (count[x.name] || 0) + 1));
  all.forEach((x) => {
    if (x.row || count[x.name] < 2) return;
    const twins = all.filter((y) => y !== x && base(y.name) === x.name);
    twins.forEach((y) => y.row && (used[y.name] = true));
    const mark = (y: IOne): string => (y.subject === NO_SUBJECT ? '' : WIDE.indexOf(y.subject) >= 0 ? y.course || y.subject : y.subject);
    const tags = [mark(x), x.dept].filter((m) => !!m);
    const tag = tags.filter((m) => !twins.some((y) => mark(y) === m || y.dept === m) && !used[`${x.name}(${m})`])[0];
    const free = (n: number): string => (used[`${x.name}(${n})`] ? free(n + 1) : `${n}`);
    const name = `${x.name}(${tag || free(1)})`;
    used[name] = true;
    x.name = name;
  });
  const groups: { [s: string]: IRosterGroup } = {};
  all.forEach((x) => {
    const g = (groups[x.subject] = groups[x.subject] || { subject: x.subject, people: [] });
    const same = x.row ? [] : all.filter((y) => y.row && base(y.name) === base(x.name)).map((y) => y.name);
    g.people.push({ name: x.name, find: [x.subject].concat(x.courses).join(' '), ...(same.length ? { same: same.join(', ') } : {}) });
  });
  const names = set.map((g) => g.name).concat(SUBJECT_ORDER);
  const order = (s: string): number => (s === NO_SUBJECT ? 999 : names.indexOf(s) < 0 ? 998 : names.indexOf(s));
  Object.keys(groups).forEach((s) => groups[s].people.sort((a, b) => a.name.localeCompare(b.name, 'ko')));
  return Object.keys(groups)
    .map((s) => groups[s])
    .sort((a, b) => order(a.subject) - order(b.subject));
}
