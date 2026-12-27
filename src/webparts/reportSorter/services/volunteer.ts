import { IStudent, NOT_NUMBER, classKey, dropSerial, pad2, sanitizeName, toStudentId } from './classify';
import { isoDate } from './dates';
import { sameStudentName } from './studentName';

/**
 * 봉사활동 기록하기(사용자 요청 2026-12-24)의 순수 함수: 활동 한 개의 모양, 비어 있는 칸, 나이스에 넣을 묶음,
 * 넣은 뒤 바뀐 것, 학번 붙여넣기 읽기. Graph·화면에 기대지 않아 단위 시험 대상이다.
 */

export type VolKind = '학교' | '개인';

export interface IVolStudent {
  /** 5자리 학번(10407) */
  id: string;
  name: string;
  /** 이 학생만의 시간(없으면 활동의 시간) */
  h?: number;
}

export interface IVolCert {
  name: string;
  url: string;
  at: string;
}

/** 봉사활동 하나 */
export interface IVol {
  id: string;
  /** 활동 이름(폴더 이름이 됨) */
  name: string;
  /** 만든 때(ISO) */
  at: string;
  by: { name: string; email: string };
  /** 우리 반 활동·학생 한 명 봉사: 담임이 올린 반('1-4'). 없으면 학교 활동(담당 선생님이 올림) */
  own?: string;
  /** 학생 한 명 봉사(개인 봉사, 나이스에만 넣은 봉사) */
  single?: boolean;
  kind: VolKind;
  /** 시작일자·종료일자(YYYY-MM-DD, 아직 모르면 '') */
  from: string;
  to: string;
  /** 모두 같은 시간(아직 모르면 없음) */
  hours?: number;
  /** 장소 또는 주관기관명 */
  place: string;
  /** 봉사활동내용 */
  what: string;
  /** 영역구분(나이스 칸, 고르지 않으면 '') */
  area: string;
  /** 확인서의 활동 영역(환경보호 등, 기록에만 남김) */
  cat?: string;
  students: IVolStudent[];
  /** 확정한 때(없으면 아직) */
  fixedAt?: string;
  /** 마지막으로 고친 때와 분 */
  edited?: { at: string; name: string };
  certs?: IVolCert[];
  /** 확인서에 있었지만 아직 정하지 않은 학생(적힌 글 그대로). 남아 있으면 확정하지 못한다 */
  look?: string[];
  /** 담임께 알린 기록: 반 → 첫 안내를 보낸 때, 확정 안내를 보낸 내용의 표(sig) */
  told?: { [cls: string]: { first?: string; fixed?: string } };
}

/** 나이스 영역구분 */
export const VOL_AREAS = ['이웃돕기활동', '환경보호활동', '캠페인활동', '기타'];
/** 하루에 인정되는 봉사 시간 */
export const DAY_MAX = 8;
export const SCHOOL_PLACE = '(학교)대진고등학교';

/** 이름 견주기: 띄어쓰기·점을 뺀 이름 */
export const cleanName = (s: string): string => String(s || '').normalize('NFC').replace(/[\s·.]/g, '');
export const clsOf = (id: string): string => classKey(Number(id.charAt(0)), Number(id.slice(1, 3)));
export const numOf = (id: string): number => Number(id.slice(3));
export const clsLabel = (c: string): string => `${c.split('-')[0]}학년 ${c.split('-')[1]}반`;
/** '1-4'들을 반 순서대로 */
export function sortCls(list: string[]): string[] {
  const n = (c: string): number => Number(c.split('-')[0]) * 100 + Number(c.split('-')[1]);
  return list.slice().sort((a, b) => n(a) - n(b));
}

/** 이 학생의 시간(모르면 undefined) */
export function hoursOf(v: Pick<IVol, 'hours'>, s: IVolStudent): number | undefined {
  return s.h !== undefined ? s.h : v.hours;
}

export const okHours = (h: number | undefined): h is number => typeof h === 'number' && isFinite(h) && h > 0 && h <= 999 && Math.round(h) === h;

/** 칸에 적은 시간 글자 → 숫자(비었으면 undefined, 틀리면 NaN) */
export function readHours(t: string): number | undefined {
  const s = String(t || '').normalize('NFKC').replace(/시간/g, '').trim();
  if (!s) return undefined;
  const n = /^\d{1,3}$/.test(s) ? Number(s) : NaN;
  return n > 0 ? n : NaN;
}

/** 끝 날짜(비었으면 하루 활동으로 보고 시작일자) */
export const endOf = (v: Pick<IVol, 'from' | 'to'>): string => v.to || v.from;

/** 확정하려면 더 있어야 하는 칸 이름(비어 있으면 확정할 수 있음). 종료일자가 비면 하루 활동으로 본다 */
export function missingOf(v: IVol): string[] {
  const out: string[] = [];
  if (!v.name.trim()) out.push('활동 이름');
  if (!v.students.length) out.push('학생');
  if (!v.from) out.push('시작일자');
  const no = v.students.filter((s) => !okHours(hoursOf(v, s)));
  if (v.students.length ? no.length : !okHours(v.hours)) out.push(no.length && no.length < v.students.length ? `시간(${no.length}명)` : '시간');
  if (!v.place.trim()) out.push('장소');
  if (!v.what.trim()) out.push('봉사활동내용');
  if ((v.look || []).length) out.push(`확인할 학생 ${v.look!.length}명`);
  return out;
}

/** 저장할 수 없는 까닭(활동 이름·학생은 꼭, 날짜 순서). 없으면 undefined */
export function saveBlock(v: IVol): string | undefined {
  if (!v.name.trim()) return '활동 이름을 적어 주세요.';
  if (!sanitizeName(v.name)) return '활동 이름에 쓸 수 있는 글자가 없습니다. 이름을 바꿔 주세요.';
  if (!v.students.length) return '학생을 한 명 이상 골라 주세요.';
  if (v.from && v.to && v.to < v.from) return '종료일자가 시작일자보다 빠릅니다.';
  if (v.to && !v.from) return '시작일자도 적어 주세요.';
  if (v.hours !== undefined && !okHours(v.hours)) return '시간은 1부터 시작하는 숫자(정수)로 적어 주세요.';
  const odd = v.students.filter((s) => s.h !== undefined && !okHours(s.h));
  if (odd.length) return `${odd.slice(0, 3).map((s) => s.name).join(', ')}${odd.length > 3 ? ` 외 ${odd.length - 3}명` : ''} 학생의 시간을 1부터 시작하는 숫자(정수)로 적어 주세요. 참여하지 않은 학생은 ✕로 빼 주세요.`;
  return undefined;
}

const dayNo = (iso: string): number => Math.round(Date.UTC(Number(iso.slice(0, 4)), Number(iso.slice(5, 7)) - 1, Number(iso.slice(8, 10))) / 86400000);

/** 저장은 되지만 알릴 것(하루 8시간 넘음, 학년도 밖 날짜) */
export function warnsOf(v: IVol, year: number): string[] {
  const out: string[] = [];
  if (v.from) {
    const lo = `${year}-03-01`;
    const hi = `${year + 1}-02-29`;
    if (v.from < lo || endOf(v) > hi) out.push(`날짜가 ${year}학년도(${year}년 3월~${year + 1}년 2월) 밖입니다. 맞는지 봐 주세요.`);
    if (!v.to || v.to >= v.from) {
      const days = dayNo(endOf(v)) - dayNo(v.from) + 1;
      const over = v.students.filter((s) => (hoursOf(v, s) || 0) > days * DAY_MAX);
      const all = !v.students.length && (v.hours || 0) > days * DAY_MAX;
      if (over.length || all)
        out.push(`하루에 인정되는 시간은 ${DAY_MAX}시간까지인데, ${days}일 활동에 ${days * DAY_MAX}시간보다 많습니다${over.length ? `(${over.length}명)` : ''}.`);
    }
  }
  return out;
}

// ---------------------------------------------------------------- 날짜 글자

/** 나이스에 넣는 모양: 2026.03.09. */
export const neisDate = (iso: string): string => (iso ? `${iso.slice(0, 4)}.${iso.slice(5, 7)}.${iso.slice(8, 10)}.` : '');
/** 3. 9. (다른 해면 2027. 1. 8.) */
export function shortDate(iso: string, year?: number): string {
  if (!iso) return '';
  const y = Number(iso.slice(0, 4));
  return `${year !== undefined && y !== year ? `${y}. ` : ''}${Number(iso.slice(5, 7))}. ${Number(iso.slice(8, 10))}.`;
}
/** '3. 9. ~ 12. 18.' / '11. 20. 하루' / '기간 아직 모름' */
export function spanText(v: Pick<IVol, 'from' | 'to'>, year?: number): string {
  if (!v.from) return '기간 아직 모름';
  if (!v.to) return `${shortDate(v.from, year)} 시작`;
  return v.to === v.from ? `${shortDate(v.from, year)} 하루` : `${shortDate(v.from, year)} ~ ${shortDate(v.to, year)}`;
}

/** 시간 글자: '10시간 · 5시간' / '시간 아직 모름' (많은 학생이 하는 시간부터) */
export function hoursText(v: IVol, list: IVolStudent[] = v.students): string {
  const by: { [h: string]: number } = {};
  let none = 0;
  list.forEach((s) => {
    const h = hoursOf(v, s);
    if (okHours(h)) by[h] = (by[h] || 0) + 1;
    else none++;
  });
  const keys = Object.keys(by).sort((a, b) => by[b] - by[a] || Number(b) - Number(a));
  if (!keys.length) return list.length || !okHours(v.hours) ? '시간 아직 모름' : `${v.hours}시간`;
  return keys.map((k) => `${k}시간`).join(' · ') + (none ? ` · ${none}명 모름` : '');
}

// ---------------------------------------------------------------- 나이스에 넣은 기록

/** 나이스에 넣은 내용(넣은 뒤 바뀌었는지 견준다) */
export interface IVolSig {
  f: string;
  t: string;
  h: number;
  k: VolKind;
  p: string;
  w: string;
  a: string;
}

export interface IPutMark {
  at: string;
  /** 활동 이름·학생 이름(활동이 지워지거나 학생이 빠져도 무엇인지 알게) */
  v: string;
  n: string;
  sig: IVolSig;
  /** 나이스 엑셀에서 확인한 것이면 그 줄의 지문(at은 엑셀을 넣은 때) */
  x?: string;
}

/** 활동 id → 학번 → 넣은 기록 */
export interface IPutMap {
  [vol: string]: { [id: string]: IPutMark };
}

/** 한 반 파일: 우리 반 활동과 나이스에 넣은 기록(담임만 고친다) */
export interface IClassVol {
  acts: IVol[];
  put: IPutMap;
  /** 담임 화면(학적변동까지 본 명단)에서 다 넣은 활동 → 그때 내용의 표. 담당 화면의 '넣은 반'이 이것을 따른다 */
  ok?: { [vol: string]: string };
  /** 같은 학생·같은 날짜지만 다른 봉사라고 담임이 정한 활동 짝(다시 묻지 않는다) */
  apart?: { [pair: string]: boolean };
}

export function sigOf(v: IVol, s: IVolStudent): IVolSig {
  return { f: v.from, t: endOf(v), h: hoursOf(v, s) || 0, k: v.kind, p: v.place.trim(), w: v.what.trim(), a: v.area || '' };
}

const SIG_LABEL: { [k in keyof IVolSig]: string } = { f: '시작일자', t: '종료일자', h: '시간', k: '학교/개인 구분', p: '장소', w: '봉사활동내용', a: '영역구분' };
const sigText = (k: keyof IVolSig, v: string | number): string => (k === 'f' || k === 't' ? neisDate(String(v)) : k === 'h' ? `${v}시간` : String(v) || '빈칸');

/** 넣은 내용과 지금 내용이 다른 칸(옛 값 → 새 값). xl: 엑셀로 확인한 것이면 그때 앱에서 비어 있던 칸은 견주지 않는다(나이스에는 있었다) */
export function sigDiff(old: IVolSig, now: IVolSig, xl: boolean = false): { label: string; old: string; now: string }[] {
  return (Object.keys(SIG_LABEL) as (keyof IVolSig)[])
    .filter((k) => String(old[k] === undefined ? '' : old[k]) !== String(now[k]) && !(xl && !old[k]))
    .map((k) => ({ label: SIG_LABEL[k], old: sigText(k, old[k]), now: sigText(k, now[k]) }));
}

/** 반 전체 / 몇 명만 빼고 / 명단 */
export type PickMode = 'all' | 'except' | 'list';

/** 나이스에 한 번에 넣을 묶음(시간이 같은 학생끼리) */
export interface IVolGroup {
  h: number;
  students: IVolStudent[];
  mode: PickMode;
  /** except: 모두 체크한 뒤 뺄 학생 */
  out: IVolStudent[];
}

export type VolState = 'doing' | 'todo' | 'done';

export interface IClassVolView {
  vol: IVol;
  state: VolState;
  /** 우리 반 학생(명단에 있는 학생만, 번호순) */
  students: IVolStudent[];
  /** 전출 등으로 지금 명단에 없는 학생 */
  gone: IVolStudent[];
  /** 아직 넣지 않은 학생을 시간별로(많은 묶음부터) */
  groups: IVolGroup[];
  /** 넣은 뒤 내용이 바뀐 학생 */
  changed: { s: IVolStudent; diff: { label: string; old: string; now: string }[] }[];
  /** 넣었는데 활동에서 빠진 학생: 나이스에서 지워야 함 */
  removed: { id: string; mark: IPutMark }[];
  /** 이미 넣은 학생 수(지금 내용과 같음) */
  put: number;
  /** 마지막으로 넣은 때 */
  putAt?: string;
  /** 넣은 표시가 모두 나이스 엑셀에서 확인한 것 */
  xl?: boolean;
  /** 참여한 학생이 모두 명단에 없음(전출 등)이고 넣은 기록도 없음 */
  empty?: boolean;
}

const byId = (a: { id: string }, b: { id: string }): number => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0);

/** 묶음 학생을 나이스 명단에서 고르는 방법. 반의 80% 이상이고 뺄 학생이 6명 이하면 '모두 체크한 뒤 빼기' */
export function pickMode(list: IVolStudent[], roster: { id: string; name: string }[]): { mode: PickMode; out: IVolStudent[] } {
  const has: { [id: string]: boolean } = {};
  list.forEach((s) => (has[s.id] = true));
  const out = roster.filter((r) => !has[r.id]).map((r) => ({ id: r.id, name: r.name }));
  if (!out.length && list.length > 1) return { mode: 'all', out: [] };
  if (out.length > 0 && out.length <= 6 && list.length >= roster.length * 0.8 && list.length > out.length) return { mode: 'except', out };
  return { mode: 'list', out: [] };
}

export interface IRosterName {
  id: string;
  name: string;
  /** 정식 이름(외국 이름 등). 이름을 견줄 때만 */
  formalName?: string;
}
/** 학번과 이름이 모두 맞아야 같은 학생(전출한 학생의 번호를 다른 학생이 이어받을 수 있다) */
export function sameVolStudent(s: { id: string; name: string }, r: IRosterName | undefined): boolean {
  return !!r && r.id === s.id && (!s.name || sameStudentName({ name: r.name, formalName: r.formalName }, s.name));
}

/** 우리 반에서 본 활동 하나. roster = 지금 우리 반 학생 */
export function classView(vol: IVol, cls: string, roster: IRosterName[], put: IPutMap): IClassVolView {
  const inClass = vol.students.filter((s) => clsOf(s.id) === cls).sort(byId);
  const known: { [id: string]: IRosterName } = {};
  roster.forEach((r) => (known[r.id] = r));
  const students = inClass.filter((s) => sameVolStudent(s, known[s.id]));
  const gone = inClass.filter((s) => students.indexOf(s) < 0);
  const marks = put[vol.id] || {};
  // 번호를 다른 학생이 이어받았으면 옛 표시는 '나이스에서 지울 학생', 새 학생은 아직 넣지 않은 것으로 본다
  const mine = (s: IVolStudent): IPutMark | undefined => (marks[s.id] && (!marks[s.id].n || cleanName(marks[s.id].n) === cleanName(s.name)) ? marks[s.id] : undefined);
  const removed = Object.keys(marks)
    .filter((id) => !inClass.some((s) => s.id === id && !!mine(s)))
    .sort()
    .map((id) => ({ id, mark: marks[id] }));
  const base = { vol, students, gone, removed, ...(Object.keys(marks).length && Object.keys(marks).every((id) => !!marks[id].x) ? { xl: true } : {}) };
  const ats = Object.keys(marks).map((id) => marks[id].at).sort();
  const putAt = ats.length ? ats[ats.length - 1] : undefined;
  if (!vol.fixedAt) return { ...base, state: removed.length ? 'todo' : 'doing', groups: [], changed: [], put: 0, putAt };
  const changed: IClassVolView['changed'] = [];
  const left: IVolStudent[] = [];
  let done = 0;
  students.forEach((s) => {
    const m = mine(s);
    if (!m) {
      left.push(s);
      return;
    }
    const diff = sigDiff(m.sig, sigOf(vol, s), !!m.x);
    if (diff.length) changed.push({ s, diff });
    else done++;
  });
  const by: { [h: string]: IVolStudent[] } = {};
  left.forEach((s) => {
    const h = String(hoursOf(vol, s) || 0);
    (by[h] = by[h] || []).push(s);
  });
  const groups = Object.keys(by)
    .sort((a, b) => by[b].length - by[a].length || Number(b) - Number(a))
    .map((h) => ({ h: Number(h), students: by[h], ...pickMode(by[h], roster) }));
  return { ...base, state: groups.length || changed.length || removed.length ? 'todo' : 'done', groups, changed, put: done, putAt, ...(!students.length && !ats.length ? { empty: true } : {}) };
}

/** 담임 화면에서 다 넣은 활동들의 표(담당 화면이 전출생까지 세지 않게) */
export function okMap(vols: IVol[], cls: string, roster: IRosterName[], put: IPutMap): { [vol: string]: string } {
  const out: { [vol: string]: string } = {};
  vols.forEach((v) => {
    if (!v.fixedAt || v.own) return;
    const c = classView(v, cls, roster, put);
    if (c.state === 'done') out[v.id] = hashText(clsSig(v, cls));
  });
  return out;
}

/** 담당 화면에서 본 한 반: 다 넣었는지와 남은 학생(다시 알릴 때 그 학생만 적는다) */
export function classStatus(vol: IVol, cls: string, roster: IRosterName[], f: IClassVol): { done: boolean; at?: string; some: boolean; rest: string[] } {
  const c = classView(vol, cls, roster, f.put);
  const who = (l: IVolStudent[]): string => l.map((s) => `${numOf(s.id)}번 ${s.name}`).join(', ');
  const left = c.groups.reduce((a: IVolStudent[], g) => a.concat(g.students), []).sort(byId);
  const rest: string[] = [];
  if (left.length) rest.push(`아직 넣지 않은 학생: ${who(left)}`);
  if (c.changed.length) rest.push(`넣은 뒤 내용이 바뀐 학생: ${who(c.changed.map((x) => x.s))}`);
  if (c.removed.length) rest.push(`활동에서 빠져 나이스에서 지울 학생: ${c.removed.map((r) => `${numOf(r.id)}번 ${r.mark.n}`).join(', ')}`);
  const done = c.state === 'done' || (!!f.ok && f.ok[vol.id] === hashText(clsSig(vol, cls)));
  return { done, at: c.putAt, some: Object.keys(f.put[vol.id] || {}).length > 0, rest };
}

/** 지워진 활동인데 나이스에는 넣은 기록이 남은 것 */
export function orphanPuts(put: IPutMap, vols: IVol[]): { vol: string; name: string; marks: { id: string; mark: IPutMark }[] }[] {
  return Object.keys(put)
    .filter((id) => !vols.some((v) => v.id === id) && Object.keys(put[id] || {}).length)
    .map((id) => {
      const marks = Object.keys(put[id]).sort().map((s) => ({ id: s, mark: put[id][s] }));
      return { vol: id, name: marks[0].mark.v, marks };
    });
}

/** 이 반이 보는 활동(학교 활동 중 우리 반 학생이 있는 것 + 우리 반 활동 + 우리 반 학생이 빠졌지만 넣은 기록이 있는 것) */
export function volsOfClass(school: IVol[], cv: IClassVol, cls: string): IVol[] {
  const mine = school.filter((v) => v.students.some((s) => clsOf(s.id) === cls) || Object.keys(cv.put[v.id] || {}).length > 0);
  return mine.concat(cv.acts);
}

/** 넣음 표시를 더한 새 기록 */
export function markPut(put: IPutMap, vol: IVol, list: IVolStudent[], at: string): IPutMap {
  const cur = { ...(put[vol.id] || {}) };
  list.forEach((s) => (cur[s.id] = { at, v: vol.name, n: s.name, sig: sigOf(vol, s) }));
  return { ...put, [vol.id]: cur };
}

/** 넣음 표시를 뺀 새 기록(ids가 없으면 그 활동 전부) */
export function unmarkPut(put: IPutMap, vol: string, ids?: string[]): IPutMap {
  const next = { ...put };
  const cur = { ...(next[vol] || {}) };
  (ids || Object.keys(cur)).forEach((id) => delete cur[id]);
  if (Object.keys(cur).length) next[vol] = cur;
  else delete next[vol];
  return next;
}

// ---------------------------------------------------------------- 담임 안내

/** 이 반 학생들이 볼 내용의 표(확정 안내를 다시 보낼지 견준다). 활동 이름은 넣지 않는다 */
export function clsSig(vol: IVol, cls: string): string {
  return JSON.stringify(
    vol.students
      .filter((s) => clsOf(s.id) === cls)
      .sort(byId)
      .map((s) => {
        const g = sigOf(vol, s);
        return [s.id, s.name, g.f, g.t, g.h, g.k, g.p, g.w, g.a];
      })
  );
}

/** 짧은 지문(told에 넣는 값). 같은 내용이면 같다 */
export function hashText(t: string): string {
  let a = 0x811c9dc5;
  let b = 0x1000193 ^ t.length;
  for (let i = 0; i < t.length; i++) {
    a = Math.imul(a ^ t.charCodeAt(i), 0x1000193) >>> 0;
    b = Math.imul(b ^ t.charCodeAt(i), 0x5bd1e995) >>> 0;
  }
  return a.toString(36) + b.toString(36);
}

/** 우리 반 학생이 모두 빠졌다고 이미 알린 표시 */
export const GONE = '-';

/** left = 담당이 '안 넣은 반에 다시 알리기'를 눌렀고, 그 반은 일부를 이미 넣었음 */
export type TellKind = 'first' | 'fixed' | 'changed' | 'left';
export interface ITellTarget {
  cls: string;
  kind: TellKind;
  /** left: 남은 학생 */
  rest?: string[];
}

/**
 * 지금 알려야 할 반과 안내 종류.
 * 확정 전: 첫 안내를 아직 안 받은 반. 확정 뒤: 확정 안내를 안 받은 반(fixed), 받은 뒤 우리 반 내용이 바뀐 반(changed)
 */
export function toTell(vol: IVol): { cls: string; kind: TellKind }[] {
  if (vol.own) return [];
  const told = vol.told || {};
  const now = sortCls(uniq(vol.students.map((s) => clsOf(s.id))));
  const out: { cls: string; kind: TellKind }[] = [];
  now.forEach((cls) => {
    const t = told[cls] || {};
    if (!vol.fixedAt) {
      if (!t.first) out.push({ cls, kind: 'first' });
    } else if (!t.fixed) out.push({ cls, kind: 'fixed' });
    else if (t.fixed !== hashText(clsSig(vol, cls))) out.push({ cls, kind: 'changed' });
  });
  // 확정 안내를 받았는데 우리 반 학생이 모두 빠진 반
  if (vol.fixedAt) sortCls(Object.keys(told)).forEach((cls) => told[cls].fixed && told[cls].fixed !== GONE && now.indexOf(cls) < 0 && out.push({ cls, kind: 'changed' }));
  return out;
}

/** 알린 뒤 told에 적을 값 */
export function toldAfter(vol: IVol, cls: string, kind: TellKind, at: string): { first?: string; fixed?: string } {
  const old = (vol.told || {})[cls] || {};
  if (kind === 'first') return { ...old, first: at };
  const left = vol.students.some((s) => clsOf(s.id) === cls);
  return { ...old, fixed: left ? hashText(clsSig(vol, cls)) : GONE };
}

export function uniq<T>(list: T[]): T[] {
  return list.filter((x, i) => list.indexOf(x) === i);
}

const esc = (s: string): string => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** 담임께 가는 채팅(HTML). 미리보기도 같은 함수 */
export function volChatHtml(o: { vol: IVol; cls: string; kind: TellKind; who: string; year: number; appLink?: string; note?: string; rest?: string[] }): string {
  const { vol, cls, kind } = o;
  const list = vol.students.filter((s) => clsOf(s.id) === cls).sort(byId);
  const names = list.map((s) => `${numOf(s.id)}번 ${esc(s.name)}`);
  const link = o.appLink ? `👉 <a href="${esc(o.appLink)}">대진고 편의 기능 › 우리 반 › 봉사활동</a>` : '대진고 편의 기능 › 우리 반 › 봉사활동';
  const p = (t: string): string => `<p>${t}</p>`;
  const foot =
    (o.note && o.note.trim() ? p(`💬 ${esc(o.note.trim()).replace(/\n/g, '<br>')}`) : '') +
    p(`${link}에서 볼 수 있습니다.`) +
    '<p style="color:#888;font-size:12px">※ 이 메시지는 대진고 편의 기능 앱에서 자동으로 보낸 알림입니다. 답장하지 않으셔도 됩니다.</p>';
  const who = `담당: ${esc(o.who)} 선생님`;
  if (kind === 'first') {
    const know = [vol.from ? `기간 ${spanText(vol, o.year)}` : '', okHours(vol.hours) ? `${vol.hours}시간` : ''].filter((x) => x).join(' · ');
    return (
      p(`🤝 <b>[${esc(vol.name)}]</b> 봉사활동에 우리 반 ${list.length}명이 참여합니다.`) +
      p(`${names.join(', ')}<br>${who}${know ? ` · ${know}` : ''}`) +
      p('<b>지금은 나이스에 넣지 않으셔도 됩니다.</b> 활동이 끝나 내용이 확정되면 넣을 내용과 함께 다시 알려 드립니다.') +
      foot
    );
  }
  if (!list.length)
    return p(`🤝 <b>[${esc(vol.name)}]</b> 봉사활동에서 우리 반 학생이 빠졌습니다. 나이스에 이미 넣으셨으면 지워 주세요.`) + p(who) + foot;
  if (kind === 'left')
    return (
      p(`🤝 <b>[${esc(vol.name)}]</b> 봉사활동에 나이스에서 할 일이 남아 있습니다. <b>아래 학생만</b> 봐 주세요.`) +
      p((o.rest || []).map(esc).join('<br>') + `<br>${who}`) +
      p('이미 넣은 학생은 다시 넣지 않으셔도 됩니다.') +
      foot
    );
  const by: { [h: string]: string[] } = {};
  list.forEach((s) => {
    const h = String(hoursOf(vol, s) || 0);
    (by[h] = by[h] || []).push(`${numOf(s.id)}번 ${esc(s.name)}`);
  });
  const hs = Object.keys(by).sort((a, b) => Number(b) - Number(a));
  return (
    p(
      kind === 'changed'
        ? `🤝 <b>[${esc(vol.name)}]</b> 봉사활동 내용이 바뀌었습니다. 나이스를 확인해 주세요.`
        : `🤝 <b>[${esc(vol.name)}]</b> 봉사활동이 확정됐습니다. 나이스에 넣어 주세요.`
    ) +
    p(hs.map((h) => `<b>${h}시간</b>: ${by[h].join(', ')}`).join('<br>')) +
    p(
      `기간: ${neisDate(vol.from)} ~ ${neisDate(endOf(vol))}<br>장소: ${esc(vol.place)}<br>내용: ${esc(vol.what)}` +
        (vol.area ? `<br>영역구분: ${esc(vol.area)}` : '') +
        `<br>${who}`
    ) +
    foot
  );
}

// ---------------------------------------------------------------- 학번 붙여넣기

export type PasteKind = 'ok' | 'name' | 'none' | 'dup' | 'many';

export interface IPasteRow {
  raw: string;
  kind: PasteKind;
  student?: IStudent;
  h?: number;
  /** 붙여 넣은 이름(명단과 다를 때 보여 줌) */
  typed?: string;
  /** 같은 이름이 여럿일 때 후보 */
  many?: IStudent[];
  /** 시간처럼 보이지만 읽지 않은 글('4.5', '5시간 30분') */
  odd?: string;
}

const NOT_NAME = /^(학년|반|번|번호|학번|이름|성명|시간|학생|명|활동|남|여|선생님|담임)$/;
export const PASTE_SAMPLE = '예) 10105 홍길동\n1-4-7\n1학년 4반 20번\n10628 김철수 10  ← 끝의 10은 시간';

const sameName = (s: IStudent, t: string): boolean => cleanName(s.name) === cleanName(t) || (!!s.formalName && cleanName(s.formalName).toLowerCase() === cleanName(t).toLowerCase());

/** 한 줄에서 학번(학년·반·번호)과 이름·시간을 찾는다. noHour: 줄 끝 숫자가 시간이 아님(제목 줄로 앎) */
export function readIdLine(raw: string, noHour: boolean = false): { id?: string; name?: string; h?: number; odd?: string } {
  let t = String(raw || '')
    .normalize('NFKC')
    .replace(/←.*$/, '')
    .replace(/\s+/g, ' ')
    .trim();
  t = t.replace(/^예\)\s*/, '').replace(/^[-•*]\s+/, '');
  let id: string | undefined;
  let h: number | undefined;
  const take = (g: string, c: string, n: string, whole: string): boolean => {
    const cls = Number(c);
    const num = Number(n);
    if (cls < 1 || cls > 20 || num < 1) return false;
    id = `${g}${pad2(cls)}${pad2(num)}`;
    t = t.replace(whole, ' ').replace(/\s+/g, ' ').trim();
    return true;
  };
  const tries: RegExp[] = [
    // eslint-disable-next-line @rushstack/security/no-unsafe-regexp -- 코드에 박은 상수
    new RegExp(`([1-3])\\s*학년\\s*(\\d{1,2})\\s*반\\s*(\\d{1,2})(?!\\d)(?!${NOT_NUMBER})(?:\\s*번)?`),
    /(?:^|[^\d])([1-3])(\d{2})(\d{2})(?!\d)/,
    /(?:^|[^\d-])([1-3])\s*-\s*(\d{1,2})\s*-\s*(\d{1,2})(?!\d)/
  ];
  tries.some((re) => {
    const m = re.exec(t);
    return !!m && take(m[1], m[2], m[3], m[0].replace(/^[^\d]/, ''));
  });
  if (!id) {
    // 엑셀 칸: [연번] 학년 반 번호 이름 …
    const k = t.split(' ');
    let lead = 0;
    while (lead < k.length && /^\d{1,3}$/.test(k[lead])) lead++;
    const at = lead >= 4 && k.length > lead ? lead - 3 : 0;
    if (lead >= 3 && /^[1-3]$/.test(k[at])) {
      const whole = k.slice(0, at + 3).join(' ');
      take(k[at], k[at + 1], k[at + 2], whole);
    } else {
      const four = /(?:^|\s)([1-3])(\d)(\d{2})(?=\s|$)/.exec(t);
      // '이름 학년 반 번호' 차례의 칸(끝의 번호를 시간으로 읽지 않게, R6E-1)
      const tail = /[가-힣A-Za-z]\s([1-3]) (\d{1,2}) (\d{1,2})$/.exec(t);
      if (four) take(four[1], four[2], four[3], four[0].trim());
      else if (tail) take(tail[1], tail[2], tail[3], tail[0].slice(2));
    }
  }
  const words = t.split(/[ ,/()]+/).filter((x) => x);
  // 앞이 빈칸·괄호일 때만 시간으로 본다('4.5', '3/9', 전화번호의 끝 숫자는 시간이 아님)
  const hm = /(?:^|[\s(,])\(?(\d{1,3})\s*(?:시간|h|H)?\s*\)?$/.exec(t);
  let odd: string | undefined;
  if (noHour) h = undefined;
  else if (hm && Number(hm[1]) > 0 && (id || /[가-힣]/.test(t))) h = Number(hm[1]);
  else {
    const om = /(?:^|\s)(\S*\d\S*(?:\s*(?:시간|분))?(?:\s*\d+\s*분)?)$/.exec(t);
    if (om && (id || /[가-힣]{2}/.test(t))) odd = om[1].trim();
  }
  const han = words.filter((x) => /^[가-힣]{2,12}$/.test(x) && !NOT_NAME.test(x));
  // '김 철수'처럼 성과 이름을 띄어 쓴 줄
  const one = /(?:^|\s)([가-힣])\s([가-힣]{1,3})(?=\s|$)/.exec(t);
  let name = one && !NOT_NAME.test(one[1]) && !NOT_NAME.test(one[2]) ? one[1] + one[2] : han[0];
  if (!name) {
    const en = /[A-Za-z][A-Za-z .'-]{2,}/.exec(t.replace(/\d+\s*[hH]$/, ''));
    if (en) name = en[0].trim();
  }
  return { ...(id ? { id } : {}), ...(name ? { name } : {}), ...(h !== undefined ? { h } : {}), ...(odd ? { odd } : {}) };
}

/** 시간을 적는 칸의 제목('시작 시간'·'종료 시간'은 아님) */
const HOUR_HEAD = /^(?!.*(시작|종료|시간대)).*(시간|시수|인정)|^\(?h(ours?)?\)?$/i;

/**
 * 제목 줄('성명 | 학번 | 봉사시수')이 있으면 줄마다 학번·이름·시간을 그 칸에서만 읽는다(R6E-1, R7B-6). 제목 줄이 없거나 칸 수가 다르면 예전처럼 본다.
 * 시간 칸이 없으면: 번호 칸이 이름 뒤일 때는 끝 숫자를 시간으로 넣지 않고(번호 뒤에 다른 숫자 칸이 있으면 넣지 않았다고 알림), 앞일 때는 예전처럼 끝 숫자가 시간
 */
function pasteReader(lines: string[]): (line: string) => ReturnType<typeof readIdLine> {
  const plain = (line: string): ReturnType<typeof readIdLine> => readIdLine(line);
  const title = lines.filter((l) => !/\d/.test(l) && /이름|성명/.test(l) && /번호|학번|시간|시수/.test(l))[0];
  if (!title) return plain;
  const tab = (l: string): boolean => l.indexOf('\t') >= 0;
  const cells = (l: string): string[] => l.split(tab(l) ? '\t' : /\s+/).map((x) => x.trim());
  const heads = cells(title.replace(/^\s*(연번|순번|순|no\.?)[\t ]+/i, '')).map((x) => x.replace(/\s/g, ''));
  const at = (re: RegExp): number => heads.map((x) => re.test(x)).lastIndexOf(true);
  const [name, num, hour] = [at(/^(학생|봉사자|참가자|신청자)?(이름|성명)([(（].*)?$/), at(/^(번호|번|학번|출석번호)$/), at(HOUR_HEAD)];
  if (name < 0) return plain;
  const id = at(/^학번$/) >= 0 ? [at(/^학번$/)] : [at(/^학년$/), at(/^(반|학급|학반|학년반)$/), num].filter((i) => i >= 0);
  return (line) => {
    let c = cells(line);
    if (c.length > heads.length && !c[0]) c = c.slice(1); // 연번이 빈 줄
    // 엑셀에서 붙인 줄(탭)은 뒤쪽 빈칸이 없어도 칸 자리가 맞다
    if (c.length !== heads.length && !(tab(title) && tab(line) && c.length < heads.length)) return readIdLine(line, hour < 0 && num > name);
    const r = readIdLine(id.concat(name).map((i) => c[i] || '').join('\t'), true);
    if (hour < 0 && num < name) {
      const { h, odd } = plain(line);
      return { ...r, ...(h !== undefined ? { h } : {}), ...(odd ? { odd } : {}) };
    }
    const v = ((hour >= 0 ? c[hour] : c.slice(num + 1).filter((x) => /^\(?\d/.test(x)).pop()) || '').replace(/\s/g, '');
    const m = hour >= 0 ? /^\(?(\d{1,3})(?:시간|h)?\)?$/i.exec(v) : null;
    return { ...r, ...(m && Number(m[1]) > 0 ? { h: Number(m[1]) } : /\d/.test(v) ? { odd: v } : {}) };
  };
}

/** 붙여 넣은 글을 학생 명단과 맞춘다. 빈 줄과 제목 줄(글자만)은 뺀다 */
export function readPaste(text: string, roster: IStudent[]): IPasteRow[] {
  const map: { [id: string]: IStudent } = {};
  roster.forEach((s) => (map[toStudentId(s)] = s));
  const lines: string[] = [];
  dropSerial(text)
    .split('\n')
    .forEach((l) => {
      // '10105, 10106, 10107'처럼 한 줄에 학번만 여럿
      const parts = l.split(/[,;]/).map((x) => x.trim()).filter((x) => x);
      if (parts.length > 1 && parts.every((x) => !!readIdLine(x).id)) parts.forEach((x) => lines.push(x));
      else if (l.trim()) lines.push(l);
    });
  const seen: { [id: string]: boolean } = {};
  const rows: IPasteRow[] = [];
  const read = pasteReader(lines);
  lines.forEach((line, i) => {
    const raw = line.replace(/\s+/g, ' ').trim();
    const r = read(line);
    if (!r.id && !r.name) {
      // 학번도 이름도 없는 줄: 첫 줄의 제목(학년 반 번호 이름)은 말없이 넘긴다
      if (i > 0 || !/학년|학번|번호|이름|성명/.test(raw)) rows.push({ raw, kind: 'none' });
      return;
    }
    // 제목 없이 '이름 [시간] 학년 반 번호'로 적은 줄: 이름으로 찾은 학생의 번호를 시간으로 읽지 않는다
    const same = !r.id && r.h !== undefined ? roster.filter((x) => sameName(x, r.name!)) : [];
    const w = raw.split(' ');
    if (same.length === 1 && w.slice(-3).join(' ') === `${same[0].grade} ${same[0].cls} ${same[0].num}`) r.h = /^\d{1,3}$/.test(w[w.length - 4]) ? Number(w[w.length - 4]) : undefined;
    const h = { ...(r.h !== undefined ? { h: r.h } : {}), ...(r.odd ? { odd: r.odd } : {}) };
    let s: IStudent | undefined;
    let kind: PasteKind = 'ok';
    let typed: string | undefined;
    if (r.id) {
      s = map[r.id];
      if (!s) kind = 'none';
      else if (r.name && !sameName(s, r.name)) {
        kind = 'name';
        typed = r.name;
      }
    } else {
      const hits = roster.filter((x) => sameName(x, r.name!));
      if (hits.length === 1) s = hits[0];
      else if (hits.length > 1) {
        rows.push({ raw, kind: 'many', many: hits, typed: r.name, ...h });
        return;
      } else {
        if (i === 0 && !/\d/.test(raw) && /학번|이름|성명|명단|번호/.test(raw)) return;
        kind = 'none';
      }
    }
    if (s) {
      const id = toStudentId(s);
      if (seen[id]) kind = 'dup';
      else if (kind === 'ok') seen[id] = true;
    }
    rows.push({ raw, kind, ...(s ? { student: s } : {}), ...(typed ? { typed } : {}), ...h });
  });
  return rows;
}

/** 이름이 다른 줄에 '이 학생 맞음'을 고르면 앞뒤 두 번 적힘을 다시 세지 않도록 넣을 학생만 모은다(뒤에 적은 시간이 있으면 그 시간) */
export function pasteStudents(rows: IPasteRow[], yes: { [row: number]: string }): IVolStudent[] {
  const out: IVolStudent[] = [];
  rows.forEach((r, i) => {
    let s = r.kind === 'ok' ? r.student : undefined;
    if (yes[i]) s = r.kind === 'name' && r.student ? r.student : (r.many || []).filter((x) => toStudentId(x) === yes[i])[0];
    if (!s) return;
    const id = toStudentId(s);
    if (out.some((x) => x.id === id)) return;
    out.push({ id, name: s.name, ...(r.h !== undefined && okHours(r.h) ? { h: r.h } : {}) });
  });
  return out;
}

/** 학생 목록 합치기: 이미 있으면 시간만 새로 적힌 것으로 */
export function addStudents(cur: IVolStudent[], more: IVolStudent[]): IVolStudent[] {
  const out = cur.slice();
  more.forEach((s) => {
    const i = out.map((x) => x.id).indexOf(s.id);
    if (i < 0) out.push(s);
    // 같은 학번인데 이름이 다르면(전출한 학생의 번호를 이어받음) 지금 학생으로 바꾼다
    else if (cleanName(out[i].name) !== cleanName(s.name)) out[i] = s;
    else if (s.h !== undefined) out[i] = { ...out[i], h: s.h };
  });
  return out.sort(byId);
}

/** 모두 같은 시간이면 활동 시간으로 올리고, 활동 시간과 같은 학생별 시간은 지운다(화면에서 '다른 학생'만 보이게) */
export function tidyHours(v: IVol): IVol {
  let hours = v.hours;
  if (hours === undefined && v.students.length && v.students.every((s) => okHours(s.h) && s.h === v.students[0].h)) hours = v.students[0].h;
  if (hours === undefined) return v;
  return {
    ...v,
    hours,
    students: v.students.map((s) => (s.h === hours ? { id: s.id, name: s.name } : s))
  };
}

/** 활동 시간을 학생마다의 시간으로 풀어 적는다(시간을 모르는 학생을 더할 때 그 학생만 빈칸으로 남게) */
export function spreadHours(v: IVol): IVol {
  if (!okHours(v.hours)) return v;
  return { ...v, hours: undefined, students: v.students.map((s) => (s.h === undefined ? { ...s, h: v.hours } : s)) };
}

/** 새 활동 id: v + 시각(36진) + 글자 */
export function newVolId(now: Date = new Date(), rnd: number = Math.random()): string {
  return `v${now.getTime().toString(36)}${Math.floor(rnd * 1296 + 1296).toString(36).slice(-2)}`;
}

export function blankVol(by: IVol['by'], own?: string): IVol {
  return { id: '', name: '', at: '', by, ...(own ? { own } : {}), kind: '학교', from: '', to: '', place: SCHOOL_PLACE, what: '', area: '', students: [] };
}

/** 파일에서 읽은 값이 활동 모양인지(손으로 고치다 깨진 줄은 뺀다) */
export function validVol(x: unknown): x is IVol {
  const v = x as IVol;
  return !!v && typeof v === 'object' && typeof v.id === 'string' && !!v.id && typeof v.name === 'string' && Array.isArray(v.students) && v.students.every((s) => !!s && /^\d{5}$/.test(String(s.id)) && typeof s.name === 'string');
}

/** 빠진 칸을 채워 화면이 깨지지 않게 */
export function fillVol(v: IVol): IVol {
  return {
    ...v,
    by: { name: String((v.by && v.by.name) || ''), email: String((v.by && v.by.email) || '').toLowerCase() },
    kind: v.kind === '개인' ? '개인' : '학교',
    from: String(v.from || ''),
    to: String(v.to || ''),
    place: String(v.place || ''),
    what: String(v.what || ''),
    area: String(v.area || ''),
    ...(v.look ? { look: Array.isArray(v.look) ? v.look.map(String) : [] } : {})
  };
}

/** 시작일자순(모르면 뒤), 같으면 만든 순 */
export function byDate(a: IVol, b: IVol): number {
  const k = (v: IVol): string => (v.from || '9999') + v.at;
  return k(a) < k(b) ? -1 : k(a) > k(b) ? 1 : 0;
}

/** 두 활동 사이 학생이 달라진 것(확인서를 다시 올렸을 때 보여 줌) */
export function studentDiff(before: IVolStudent[], after: IVolStudent[]): { added: IVolStudent[]; gone: IVolStudent[] } {
  const has = (l: IVolStudent[], id: string): boolean => l.some((s) => s.id === id);
  return { added: after.filter((s) => !has(before, s.id)), gone: before.filter((s) => !has(after, s.id)) };
}

/** 저장한 때(ISO) → 이 기기 날짜로 '12. 24.' */
export function dayOf(at: string | undefined): string {
  const d = new Date(at || '');
  return isNaN(d.getTime()) ? '' : shortDate(isoDate(d));
}
