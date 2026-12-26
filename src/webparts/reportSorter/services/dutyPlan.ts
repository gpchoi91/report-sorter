import { toIso } from './enrollment';
import { homonymBases, sameName } from './names';
import { isNoDuty, sk } from './dutyBase';

/** 당번 정하기 도우미: 당번 서는 계정·학년도·횟수·엑셀 입력·요청 번호(duty.ts에서 나눔. duty.ts가 그대로 다시 내보낸다) */

// ---------------------------------------------------------------- 당번을 서는 선생님

/** 지도 당번은 교사 계정(t000@…)만 선다. s000@… 등 다른 계정은 뺀다(사용자 2026-12-07). 이메일이 없으면 그대로 둔다 */
export function isDutyAccount(email?: string): boolean {
  return !email || /^t\d+@/i.test(email.trim());
}

export function dutyPool<T extends { email?: string }>(list: T[]): T[] {
  return list.filter((t) => isDutyAccount(t.email));
}

// ---------------------------------------------------------------- 당번 정하기: 횟수·엑셀 입력

/** 그 달이 든 학년도(3월 ~ 다음 해 2월) */
export function schoolYearRange(month: string): { from: string; to: string; label: string } {
  const [y, m] = month.split('-').map(Number);
  const sy = m >= 3 ? y : y - 1;
  return { from: `${sy}-03-01`, to: `${sy + 1}-02-31`, label: `${sy}학년도` };
}

export interface IDutyCount {
  name: string;
  /** 고른 기간(보통 이 달) */
  month: number;
  /** 학년도 전체 */
  year: number;
}

/**
 * 선생님별 당번 횟수. cells = [날짜, 이름] 목록(저장 전 고친 칸까지 반영한 값).
 * 명단(known)에 있는 선생님은 0번이어도 나오고, 이름은 명단 이름으로 맞춘다('김마상' = '김마상(사회)').
 * 적게 선 선생님부터(같으면 가나다순).
 */
export function dutyCounts(cells: { date: string; name: string }[], known: string[], month: { from: string; to: string }): IDutyCount[] {
  const by: { [name: string]: IDutyCount } = {};
  known.forEach((n) => (by[n] = by[n] || { name: n, month: 0, year: 0 }));
  // 같은 이름 선생님(괄호만 다름)은 괄호까지 같아야 같은 분, 기본 이름만 적힌 칸은 따로 센다
  const hom = homonymBases(known.concat(cells.map((c) => c.name)));
  for (const c of cells) {
    const v = c.name.trim();
    if (!v || isNoDuty(v)) continue;
    const name = known.find((k) => k === v) || known.find((k) => sameName(v, k, hom)) || v;
    const o = (by[name] = by[name] || { name, month: 0, year: 0 });
    o.year++;
    if (c.date >= month.from && c.date <= month.to) o.month++;
  }
  return Object.keys(by)
    .map((k) => by[k])
    .sort((a, b) => a.year - b.year || a.month - b.month || a.name.localeCompare(b.name, 'ko'));
}

export interface IPlanUpload {
  /** 날짜 → 자리 → 이름(빈 칸은 '' = 지우기) */
  cells: { [date: string]: { [slot: string]: string } };
  /** 표에 없는 자리 열(이 지도에 없는 자리) */
  extra: string[];
  /** 엑셀에 열이 없는 자리 */
  missing: string[];
  /** 날짜를 못 읽은 줄 수 */
  badDates: number;
}

/**
 * '당번 입력 양식' 엑셀(내려받은 양식) 읽기. 첫 열 근처의 '날짜' 머리글 줄을 찾고,
 * 머리글이 자리 이름인 열만 읽는다(요일·비고 등은 건너뜀).
 */
export function planFromRows(rows: string[][], slotNames: string[]): IPlanUpload {
  const norm = (x: string): string => (x || '').replace(/\s/g, '');
  const head = rows.findIndex((r) => r.some((c) => norm(c) === '날짜'));
  const out: IPlanUpload = { cells: {}, extra: [], missing: [], badDates: 0 };
  if (head < 0) {
    out.missing = slotNames.slice();
    return out;
  }
  const hr = rows[head];
  const dateCol = hr.findIndex((c) => norm(c) === '날짜');
  const cols: { col: number; slot: string }[] = [];
  hr.forEach((c, i) => {
    const h = norm(c);
    if (!h || i === dateCol || /^(요일|비고|메모)$/.test(h)) return;
    const slot = slotNames.find((s) => norm(s) === h);
    if (slot) cols.push({ col: i, slot });
    else out.extra.push(c.trim());
  });
  out.missing = slotNames.filter((s) => !cols.some((c) => c.slot === s));
  for (const r of rows.slice(head + 1)) {
    const raw = (r[dateCol] || '').trim();
    const vals = cols.map((c) => (r[c.col] || '').trim());
    if (!raw) {
      if (vals.some((v) => !!v)) out.badDates++;
      continue;
    }
    const date = toIso(/^\d+(\.\d+)?$/.test(raw) ? Number(raw) : raw);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
      out.badDates++;
      continue;
    }
    const day = (out.cells[date] = out.cells[date] || {});
    cols.forEach((c, i) => (day[c.slot] = vals[i]));
  }
  return out;
}

/** 요청 번호(시간 기반, 사람이 읽을 수 있게) */
export function newRequestId(now: Date = new Date()): string {
  const p = (n: number, w: number = 2): string => String(n).padStart(w, '0');
  // 끝의 임의 세 글자: 같은 0.1초에 두 분이 보내도 번호가 겹치지 않게
  const rand = Math.floor(Math.random() * 46656)
    .toString(36)
    .padStart(3, '0');
  return `R${now.getFullYear() % 100}${p(now.getMonth() + 1)}${p(now.getDate())}-${p(now.getHours())}${p(now.getMinutes())}${p(now.getSeconds())}${p(now.getMilliseconds(), 3).slice(0, 1)}-${rand}`;
}

// ---------------------------------------------------------------- 저장하지 않은 당번 칸 지켜 두기

/** 당번 정하기 표에 적고 아직 저장하지 않은 칸(날짜 → 칸 키 → 값) */
export type PlanCells = { [date: string]: { [key: string]: string } };

/** 창 안 저장소(sessionStorage 모양). 시험에서는 가짜를 넘긴다 */
export interface IDraftStore {
  /** sessionStorage는 없으면 null을 돌려준다(문자열이 아니면 없는 것으로 본다) */
  getItem(key: string): unknown;
  setItem(key: string, value: string): void;
  removeItem(key: string): void;
}

/**
 * 저장을 시작할 때 적혀 있던 칸(saved)을 뺀 나머지: 저장하는 동안 이어서 적은 칸은 남긴다.
 * 바뀌지 않은 칸도 뺀다(남으면 다른 분이 바꾼 당번을 옛 이름으로 되돌린다, R2C-3)
 */
export function draftAfterSave(draft: PlanCells, saved: PlanCells): PlanCells {
  const out: PlanCells = {};
  for (const d of Object.keys(draft))
    for (const k of Object.keys(draft[d])) {
      if (saved[d] && saved[d][k] !== undefined && saved[d][k].trim() === draft[d][k].trim()) continue;
      (out[d] = out[d] || {})[k] = draft[d][k];
    }
  return out;
}

/** 자리 설정을 바꾼 뒤의 저장 안 한 칸: 이름을 바꾼 자리는 새 이름으로 옮기고, 뺀 자리의 칸만 버린다 */
export function draftAfterSlots(draft: PlanCells, kindKey: string, renamed: { from: string; to: string }[], slots: { name: string }[]): PlanCells {
  const to: { [key: string]: string } = {};
  renamed.forEach((x) => (to[sk(kindKey, x.from)] = sk(kindKey, x.to)));
  const have = slots.map((s) => sk(kindKey, s.name));
  const out: PlanCells = {};
  for (const d of Object.keys(draft))
    for (const k of Object.keys(draft[d])) {
      const key = to[k] || k;
      if (have.indexOf(key) >= 0) (out[d] = out[d] || {})[key] = draft[d][k];
    }
  return out;
}

interface IKeptDraft {
  kind: string;
  month: string;
  /** 칸마다 적은 값(v)과 고치기 시작할 때 엑셀 값(base) */
  cells: { [date: string]: { [key: string]: { v: string; base: string } } };
}

/** 사람마다 따로(같은 창에서 다른 계정으로 바꿔 들어와도 섞이지 않게) */
export const planDraftKey = (user: string): string => `rs.dutyPlanDraft|${(user || '').toLowerCase()}`;

function read(store: IDraftStore | undefined, key: string): IKeptDraft | undefined {
  if (!store) return undefined;
  try {
    const raw = store.getItem(key);
    if (typeof raw !== 'string' || !raw) return undefined;
    const x = JSON.parse(raw) as IKeptDraft;
    return x && typeof x.kind === 'string' && typeof x.month === 'string' && x.cells && typeof x.cells === 'object' ? x : undefined;
  } catch {
    return undefined;
  }
}

/**
 * 저장하지 않은 칸을 창 안 저장소에 적어 둔다(당번 화면을 떠났다 돌아와도 남게).
 * changes가 비면 지운다. 저장소를 못 쓰면(막힌 브라우저) 조용히 넘어간다
 */
export function keepPlanDraft(store: IDraftStore | undefined, key: string, kind: string, month: string, changes: PlanCells, base: (date: string, cell: string) => string): void {
  if (!store) return;
  try {
    const cells: IKeptDraft['cells'] = {};
    let n = 0;
    for (const d of Object.keys(changes))
      for (const k of Object.keys(changes[d])) {
        (cells[d] = cells[d] || {})[k] = { v: changes[d][k], base: base(d, k) };
        n++;
      }
    if (!n) store.removeItem(key);
    else store.setItem(key, JSON.stringify({ kind, month, cells }));
  } catch {
    /* 저장소를 못 씀: 떠날 때 묻기(창 닫기)만 남는다 */
  }
}

/** 적어 둔 칸 수(당번 화면 위에 '저장하지 않은 칸이 남아 있음' 안내용). 없으면 0 */
export function keptPlanCount(store: IDraftStore | undefined, key: string): { kind: string; month: string; n: number } | undefined {
  const x = read(store, key);
  if (!x) return undefined;
  const n = Object.keys(x.cells).reduce((a, d) => a + Object.keys(x.cells[d] || {}).length, 0);
  return n ? { kind: x.kind, month: x.month, n } : undefined;
}

/**
 * 적어 둔 칸을 다시 불러온다. 그사이 엑셀의 그 칸이 바뀌었으면(다른 분이 저장) 그 칸은 버린다(dropped):
 * 모르고 덮어쓰지 않게. 이미 엑셀과 같아진 칸도 뺀다. kinds = 내가 정할 수 있는 지도(그 밖이면 불러오지 않음)
 */
export function restorePlanDraft(
  store: IDraftStore | undefined,
  key: string,
  kinds: string[],
  cur: (date: string, cell: string) => string
): { kind: string; month: string; draft: PlanCells; n: number; dropped: number } | undefined {
  const x = read(store, key);
  if (!x || kinds.indexOf(x.kind) < 0) return undefined;
  const draft: PlanCells = {};
  let n = 0;
  let dropped = 0;
  for (const d of Object.keys(x.cells))
    for (const k of Object.keys(x.cells[d] || {})) {
      const c = x.cells[d][k];
      if (!c || typeof c.v !== 'string') continue;
      const now = cur(d, k);
      if (now !== (c.base || '')) {
        if (now !== c.v.trim()) dropped++;
        continue;
      }
      if (c.v.trim() === now) continue;
      (draft[d] = draft[d] || {})[k] = c.v;
      n++;
    }
  if (!n && !dropped) return undefined;
  return { kind: x.kind, month: x.month, draft, n, dropped };
}
