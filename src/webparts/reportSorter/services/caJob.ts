import { ICaDraft, ICaIn, ICaJobRow, ICaRange, ICaStudent, JOB_FIRST, putStudents, setRange, setSide, tidyCols } from './classAssign';

/**
 * 새 3학년 직업반(사용자 2026-12-28): 학번과 이름만 든 명단 엑셀을 따로 올리면, 성적 엑셀의 학생과 맞춰 직업반으로 보낸다.
 * 학번과 이름이 모두 맞을 때만 저절로 넣고, 하나라도 다르면 담당자가 고르게 한다.
 */
const bare = (n: string): string => n.normalize('NFC').replace(/\s/g, '');
const same = (a: { name: string }, b: { name: string }): boolean => bare(a.name) === bare(b.name);

/** none = 성적 엑셀에 없음, name = 학번은 같은데 이름이 다름, id = 이름은 같은데 학번이 다름, many = 학번이 없고 같은 이름이 여럿, out = 담당자가 직업반에서 뺌 */
export type JobOddKind = 'none' | 'name' | 'id' | 'many' | 'out';
export interface IJobOdd {
  /** 명단의 몇 번째 줄 */
  i: number;
  row: ICaJobRow;
  kind: JobOddKind;
  /** 이 학생일 수 있는 학생 */
  who: ICaStudent[];
}
function find(d: ICaDraft, r: ICaJobRow): { hit?: ICaStudent; kind: JobOddKind; who: ICaStudent[] } {
  const named = d.list.filter((s) => same(s, r));
  if (!r.id) return named.length === 1 ? { hit: named[0], kind: 'out', who: named } : { kind: named.length ? 'many' : 'none', who: named };
  const hit = named.filter((s) => s.id === r.id)[0];
  if (hit) return { hit, kind: 'out', who: [hit] };
  const other = d.list.filter((s) => s.id === r.id);
  return { kind: other.length ? 'name' : named.length ? 'id' : 'none', who: other.concat(named) };
}
/** 명단 가운데 직업반에 들어가지 않은 줄. 학생을 아직 안 넣었으면 견줄 것이 없다 */
export function jobOdds(d: ICaDraft): IJobOdd[] {
  if (!d.job || !d.list.length) return [];
  const out: IJobOdd[] = [];
  d.job.rows.forEach((row, i) => {
    const { hit, kind, who } = find(d, row);
    if (!hit || hit.side !== 'j') out.push({ i, row, kind, who });
  });
  return out;
}
/** 명단에 맞는 학생을 직업반으로. fresh면 담당자가 따로 정한 학생은 건드리지 않는다(성적 엑셀을 다시 넣었을 때) */
function send(d: ICaDraft, fresh: boolean): ICaDraft {
  if (!d.job) return d;
  const ks = d.job.rows.map((r) => find(d, r).hit).filter((s): s is ICaStudent => !!s && s.side !== 'j' && !(fresh && s.own)).map((s) => s.k);
  return ks.length ? setSide(d, ks, 'j') : d;
}
/** 직업반 명단을 넣는다(앞의 명단은 바뀐다). first = 새 반을 아직 안 골랐을 때 쓸 값 */
export function putJob(d: ICaDraft, rows: ICaIn[], file: string, first?: ICaRange): ICaDraft {
  const seen: { [k: string]: boolean } = Object.create(null);
  const l = rows
    .map((r): ICaJobRow => ({ name: r.name, ...(r.id ? { id: r.id } : {}) }))
    .filter((r) => {
      const k = `${r.id || ''}|${bare(r.name)}`;
      return !seen[k] && (seen[k] = true);
    });
  const next = { ...dropJob(d), job: { file, rows: l } };
  return send(setRange(next, 'j', d.range.j || first || { from: JOB_FIRST, to: JOB_FIRST }), false);
}
/** 직업반을 없앤다: 학생은 반 번호대로 돌아간다 */
export function dropJob(d: ICaDraft): ICaDraft {
  const next = setRange(setSide(d, d.list.filter((s) => s.side === 'j').map((s) => s.k), undefined), 'j', undefined);
  delete next.job;
  return next;
}
/** 성적 엑셀을 넣고, 올려 둔 직업반 명단과 다시 맞춘다 */
export const putScores = (d: ICaDraft, rows: ICaIn[], cols: string[], file?: string, keep?: boolean): ICaDraft => send(putStudents(d, rows, cols, file, keep), true);
const setRow = (d: ICaDraft, i: number, row?: ICaJobRow): ICaDraft => (d.job ? { ...d, job: { ...d.job, rows: d.job.rows.reduce((l: ICaJobRow[], r, n) => (n !== i ? l.concat(r) : row ? l.concat(row) : l), []) } } : d);
/** 이 줄이 이 학생이라고 담당자가 고름 */
export const pickJob = (d: ICaDraft, i: number, s: ICaStudent): ICaDraft => setSide(setRow(d, i, { name: s.name, ...(s.id ? { id: s.id } : {}) }), [s.k], 'j');
export const dropJobRow = (d: ICaDraft, i: number): ICaDraft => setRow(d, i);
/** 성적 엑셀에 없는 학생을 점수 없이 직업반에 더한다 */
export function addJob(d: ICaDraft, i: number): ICaDraft {
  const r = d.job && d.job.rows[i];
  if (!r) return d;
  const next = putStudents(d, [{ name: r.name, sc: {}, ...(r.id ? { id: r.id } : {}) }], [], undefined, true);
  const old: { [k: string]: boolean } = Object.create(null);
  d.list.forEach((s) => (old[s.k] = true));
  const more = next.list.filter((s) => !old[s.k]);
  return more.length === 1 ? setSide(tidyCols(next), [more[0].k], 'j') : d;
}
