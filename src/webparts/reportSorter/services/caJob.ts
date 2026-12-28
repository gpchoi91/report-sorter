import { ICaDraft, ICaIn, ICaJobRow, ICaRange, ICaStudent, JOB_FIRST, dropStudents, nextKey, oldClass, putStudents, setRange, setSide, tidyCols } from './classAssign';

/**
 * 새 3학년 직업반(사용자 2026-12-28): 학번과 이름만 든 명단 엑셀을 따로 올리면, 성적 엑셀의 학생과 맞춰 직업반으로 보낸다.
 * 학번과 이름이 모두 맞을 때(학번이 없으면 이름과 반이 맞고 한 명뿐일 때)만 저절로 넣고, 하나라도 다르면 담당자가 고르게 한다.
 */
const bare = (n: string): string => n.normalize('NFC').replace(/\s/g, '');
const same = (a: { name: string }, b: { name: string }): boolean => bare(a.name) === bare(b.name);

/** none = 성적 엑셀에 없음, name = 학번은 같은데 이름이 다름, id = 이름은 같은데 학번이 다름, cls = 이름은 같은데 반이 다름, many = 같은 이름이 여럿이라 누구인지 모름, twice = 다른 줄이 이미 그 학생임, out = 그 학생이 지금 직업반에 없음(담당자가 뺐거나 이제 한 명으로 정해짐) */
export type JobOddKind = 'none' | 'name' | 'id' | 'cls' | 'many' | 'twice' | 'out';
export interface IJobOdd {
  /** 명단의 몇 번째 줄 */
  i: number;
  row: ICaJobRow;
  kind: JobOddKind;
  /** 이 학생일 수 있는 학생 */
  who: ICaStudent[];
}
interface IFound {
  hit?: ICaStudent;
  kind: JobOddKind;
  who: ICaStudent[];
}
function find(d: ICaDraft, r: ICaJobRow): IFound {
  const named = d.list.filter((s) => same(s, r));
  const chosen = r.k ? named.filter((s) => s.k === r.k)[0] : undefined;
  if (chosen) return { hit: chosen, kind: 'out', who: [chosen] };
  if (r.id) {
    const hit = named.filter((s) => s.id === r.id)[0];
    if (hit) return { hit, kind: 'out', who: [hit] };
    const other = d.list.filter((s) => s.id === r.id);
    if (other.length || named.some((s) => s.id)) return { kind: other.length ? 'name' : 'id', who: other.concat(named) };
  }
  // 학번으로 못 견줄 때: 이름이 같고 반도 어긋나지 않는 학생이 한 명뿐이면 그 학생이다
  const cls = r.cls || (r.id && Number(r.id.slice(1, 3))) || 0;
  const fit = named.filter((s) => !cls || !oldClass(s) || oldClass(s) === cls);
  if (fit.length === 1) return { hit: fit[0], kind: 'out', who: fit };
  return fit.length ? { kind: 'many', who: fit } : { kind: named.length ? 'cls' : 'none', who: named };
}
/** 줄마다 누구인지. 한 학생을 두 줄이 가리키면 뒤의 줄(학번이 있는 줄이 먼저)은 정하지 않은 것으로 본다 */
function findAll(d: ICaDraft): IFound[] {
  const rows = d.job ? d.job.rows : [];
  const out = rows.map((r) => find(d, r));
  const taken: { [k: string]: boolean } = Object.create(null);
  const order = rows.map((_, i) => i).sort((a, b) => Number(!(rows[a].id || rows[a].k)) - Number(!(rows[b].id || rows[b].k)) || a - b);
  order.forEach((i) => {
    const { hit } = out[i];
    if (!hit) return;
    if (taken[hit.k]) out[i] = { kind: 'twice', who: [] };
    taken[hit.k] = true;
  });
  return out.map((x) => (x.hit ? x : { ...x, who: x.who.filter((s) => !taken[s.k]) }));
}
/** 명단 가운데 직업반에 들어가지 않은 줄. 학생을 아직 안 넣었으면 견줄 것이 없다 */
export function jobOdds(d: ICaDraft): IJobOdd[] {
  if (!d.job || !d.list.length) return [];
  const { rows } = d.job;
  return findAll(d).reduce((l: IJobOdd[], { hit, kind, who }, i) => (hit && hit.side === 'j' ? l : l.concat({ i, row: rows[i], kind, who })), []);
}
/** 명단을 보고 직업반으로 보낸다 */
function into(d: ICaDraft, ks: string[]): ICaDraft {
  if (!ks.length) return d;
  const next = setSide(d, ks, 'j');
  return { ...next, list: next.list.map((s) => (ks.indexOf(s.k) >= 0 ? { ...s, listed: true } : s)) };
}
/** 직업반 학생들을 되돌린다: 명단에만 있던 학생은 빼고, 따로 정했던 학생은 그쪽으로, 나머지는 반 번호대로 */
function back(d: ICaDraft, l: ICaStudent[]): ICaDraft {
  const ghost = l.filter((s) => s.added && !Object.keys(s.sc).length);
  let next = dropStudents(d, ghost.map((s) => s.k));
  const rest = l.filter((s) => ghost.indexOf(s) < 0);
  ([undefined, 'g', 's'] as const).forEach((side) => {
    const some = rest.filter((s) => s.was === side).map((s) => s.k);
    if (some.length) next = setSide(next, some, side);
  });
  return next;
}
/** 명단에 맞는 학생을 직업반으로. fresh면 담당자가 따로 정한 학생은 건드리지 않는다(성적 엑셀을 다시 넣었을 때) */
const send = (d: ICaDraft, fresh: boolean): ICaDraft =>
  into(
    d,
    findAll(d)
      .map((x) => x.hit)
      .filter((s): s is ICaStudent => !!s && s.side !== 'j' && !(fresh && s.own))
      .map((s) => s.k)
  );
/** 직업반 명단을 넣는다. 앞의 명단으로 간 학생은 되돌리고, 담당자가 손으로 보낸 학생은 그대로 둔다. first = 새 반을 아직 안 골랐을 때 쓸 값 */
export function putJob(d: ICaDraft, rows: ICaIn[], file: string, first?: ICaRange): ICaDraft {
  const seen: { [k: string]: boolean } = Object.create(null);
  // 학번이 없는 같은 이름은 다른 학생일 수 있어 합치지 않는다
  const l = rows
    .map((r): ICaJobRow => ({ name: r.name, ...(r.id ? { id: r.id } : r.cls ? { cls: r.cls } : {}) }))
    .filter((r) => {
      const k = `${r.id}|${bare(r.name)}`;
      return !r.id || (!seen[k] && (seen[k] = true));
    });
  // 성적 엑셀에 없어 명단만 보고 넣었던 학생이 새 명단에도 있으면 1순위 같은 것이 사라지지 않게 그대로 둔다.
  // 이름이 같은 진짜 학생이 있으면 그 학생이 먼저다
  const placed = d.list.filter((s) => s.side === 'j' && s.listed);
  const kept: { [k: string]: boolean } = Object.create(null);
  placed
    .filter((s) => s.added && !Object.keys(s.sc).length)
    .forEach((s) => {
      const alike = l.filter((r) => same(r, s) && r.id === s.id && r.cls === s.cls);
      const real = d.list.filter((x) => !x.added && same(x, s) && (s.id ? x.id === s.id : !s.cls || !oldClass(x) || oldClass(x) === s.cls)).length;
      const free = alike.slice(real).filter((r) => !r.k)[0];
      if (!free) return;
      free.k = s.k;
      kept[s.k] = true;
    });
  const next = { ...back(d, placed.filter((s) => !kept[s.k])), job: { file, rows: l } };
  return send(setRange(next, 'j', d.range.j || first || { from: JOB_FIRST, to: JOB_FIRST }), false);
}
/** 직업반을 없앤다 */
export function dropJob(d: ICaDraft): ICaDraft {
  const next = setRange(back(d, d.list.filter((s) => s.side === 'j')), 'j', undefined);
  delete next.job;
  return next;
}
/** 성적 엑셀을 넣고, 올려 둔 직업반 명단과 다시 맞춘다 */
export function putScores(d: ICaDraft, rows: ICaIn[], cols: string[], file?: string, keep?: boolean): ICaDraft {
  // 모두 바꿀 때는 학번 없이 골라 둔 것을 믿지 않고 다시 고르게 한다
  const job = d.job && !keep ? { ...d.job, rows: d.job.rows.map(({ name, id, cls }): ICaJobRow => ({ name, ...(id ? { id } : {}), ...(cls ? { cls } : {}) })) } : d.job;
  const next = send(putStudents(job ? { ...d, job } : d, rows, cols, file, keep), true);
  // 이름만으로 맞춰 둔 학생이 이제 누구인지 알 수 없게 됐으면(같은 이름이 더 들어옴) 되돌리고 다시 고르게 한다
  const sure: { [k: string]: boolean } = Object.create(null);
  findAll(next).forEach((x) => x.hit && (sure[x.hit.k] = true));
  return back(next, next.list.filter((s) => s.side === 'j' && s.listed && !sure[s.k]));
}
/** 학생을 뺀다. 직업반 명단에 있던 학생이면 명단에서도 뺀다 */
export function dropBoth(d: ICaDraft, ks: string[]): ICaDraft {
  const next = dropStudents(d, ks);
  if (!d.job) return next;
  const all = findAll(d);
  return { ...next, job: { ...d.job, rows: d.job.rows.filter((_, i) => !(all[i].hit && ks.indexOf(all[i].hit!.k) >= 0)) } };
}
const setRow = (d: ICaDraft, i: number, row?: ICaJobRow): ICaDraft => (d.job ? { ...d, job: { ...d.job, rows: d.job.rows.reduce((l: ICaJobRow[], r, n) => (n !== i ? l.concat(r) : row ? l.concat(row) : l), []) } } : d);
/** 이 줄이 이 학생이라고 담당자가 고름 */
export const pickJob = (d: ICaDraft, i: number, s: ICaStudent): ICaDraft => into(setRow(d, i, { name: s.name, ...(s.id ? { id: s.id } : { ...(s.cls ? { cls: s.cls } : {}), k: s.k }) }), [s.k]);
export const dropJobRow = (d: ICaDraft, i: number): ICaDraft => setRow(d, i);
/** 성적 엑셀에 없는 학생을 점수 없이 직업반에 더한다 */
export function addJob(d: ICaDraft, i: number): ICaDraft {
  const r = d.job && d.job.rows[i];
  if (!r) return d;
  const k = nextKey(d)(0);
  const s: ICaStudent = { k, name: r.name, sc: {}, ...(r.id ? { id: r.id } : {}), ...(r.cls ? { cls: r.cls } : {}), added: true };
  // 이름이 같은 학생이 늘어도 이미 정해진 줄이 흔들리지 않게 누구인지 적어 둔다
  const all = findAll(d);
  const rows = d.job!.rows.map((x, n) => (n === i ? { ...r, k } : all[n].hit ? { ...x, k: all[n].hit!.k } : x));
  return into(tidyCols({ ...d, list: d.list.concat(s), job: { ...d.job!, rows } }), [k]);
}
