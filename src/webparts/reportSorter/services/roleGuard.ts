import { GuardMode, IRoleGuard, cleanPeople, modeRank, rolePaths, setAt } from './adminRecord';
import { IAppSettings, IDeptSetting, IFeatureState, IPerson, featureState } from './config';

/**
 * 권한 명단 곁가지(R2F-6·R2F-7): 담당자 인수인계 요청과, 권한을 넓히는 설정 칸(기능 공개 범위·부서 인원·같은 이름 연결) 보호.
 * config.ts가 다시 내보낸다. featureState는 함수 안에서만 쓴다(config.ts와 서로 부르지만 불러올 때는 쓰지 않음).
 */

/** 담당자 인수인계 요청 한 건 */
export interface IRoleRequest {
  id: string;
  /** 권한 명단 칸 경로 */
  path: string[];
  /** 요청한 분이 화면에서 본 명단(병합 기준) */
  base: IPerson[];
  /** 바꾸고 싶은 명단 */
  want: IPerson[];
  /** 요청한 분 이름·메일(설정 파일에 적힌 값: 확인용) */
  by: string;
  byMail: string;
  at: string;
}

const personKey = (p: IPerson): string => ((p && p.email) || '').trim().toLowerCase() || `name:${((p && p.name) || '').trim()}`;

/** 설정 파일의 인수인계 요청(손으로 고치다 깨진 줄은 버림) */
export function cleanRequests(v: unknown): IRoleRequest[] {
  if (!Array.isArray(v)) return [];
  return v
    .filter((r): r is IRoleRequest => !!r && typeof r === 'object' && typeof (r as IRoleRequest).id === 'string' && Array.isArray((r as IRoleRequest).path))
    .filter((r) => r.path.every((k) => typeof k === 'string') && rolePaths(setAt({}, r.path, [])).length === 1)
    .map((r) => ({
      id: r.id,
      path: r.path.slice(),
      base: cleanPeople(r.base) || [],
      want: cleanPeople(r.want) || [],
      by: String(r.by || ''),
      byMail: String(r.byMail || '').trim().toLowerCase(),
      at: String(r.at || '')
    }))
    .slice(-50);
}

// ---------------------------------------------------------------- 권한을 넓히는 설정 칸(R2F-6)

const MODE_OF = (m: unknown): GuardMode | undefined => (m === 'off' ? 'admin' : m === 'all' || m === 'managers' || m === 'admin' ? m : undefined);
const deptKey = (d: IDeptSetting): string => (d.id ? `id:${d.id}` : `name:${String(d.name || '').trim()}`);
const homonymKey = (h: { name?: unknown; email?: unknown }): string => `${String(h.name || '').trim()}\u0001${String(h.email || '').trim().toLowerCase()}`;
const isPlainObj = (v: unknown): v is Record<string, unknown> => !!v && typeof v === 'object' && !Array.isArray(v);

/** 설정의 넓히는 칸 지금 값(관리자가 저장한 값을 권한 명단에 적을 때) */
export function guardSnapshot(s: IAppSettings): IRoleGuard {
  const features: { [key: string]: GuardMode } = {};
  if (isPlainObj(s.features))
    Object.keys(s.features).forEach((k) => {
      const st = (s.features as Record<string, unknown>)[k];
      const m = isPlainObj(st) ? MODE_OF(st.mode) : undefined;
      if (m) features[k] = m;
    });
  const depts: { [dept: string]: string[] } = {};
  (Array.isArray(s.deptGroups) ? s.deptGroups : []).forEach((d) => {
    if (!d || typeof d !== 'object' || typeof d.name !== 'string') return;
    depts[deptKey(d)] = (Array.isArray(d.people) ? d.people : []).filter((p) => !!p && typeof p === 'object').map(personKey).sort();
  });
  const homonyms = (Array.isArray(s.homonyms) ? s.homonyms : []).filter((h) => !!h && typeof h === 'object').map(homonymKey).sort();
  return { features, depts, homonyms };
}

/**
 * 넓히는 칸을 믿을 수 있는 값으로 좁힌다(R2F-6). guard가 없으면(보호 시작 전) 그대로.
 *  - 기능 공개 범위: 설정 파일 값이 더 넓으면(관리자만 → 모두 등, 칸을 지워 기본값이 더 넓어진 경우 포함) 믿는 값
 *  - 부서 인원: 믿는 값에 없는 분은 뺌(부서 공간이 열리지 않게)
 *  - 같은 이름 연결: 믿는 값에 없는 줄은 뺌(이름만 적힌 담당자 항목을 자기 계정에 잇지 못하게)
 */
export function applyGuard(s: IAppSettings, g: IRoleGuard | undefined): IAppSettings {
  if (!g) return s;
  let out = s;
  if (g.features) {
    const gf = g.features;
    const file = isPlainObj(s.features) ? (s.features as { [key: string]: IFeatureState }) : {};
    const f: { [key: string]: IFeatureState } = { ...file };
    let changed = false;
    Object.keys(file)
      .concat(Object.keys(gf))
      .filter((k, i, a) => a.indexOf(k) === i)
      .forEach((k) => {
        const now = featureState({ features: file }, k);
        const trusted: GuardMode = gf[k] || MODE_OF(featureState({}, k).mode) || 'all';
        const cur = MODE_OF(now.mode) || 'all';
        if (modeRank(cur) < modeRank(trusted)) {
          f[k] = { ...(isPlainObj(file[k]) ? file[k] : {}), mode: trusted };
          changed = true;
        }
      });
    if (changed) out = { ...out, features: f };
  }
  if (g.depts && Array.isArray(s.deptGroups)) {
    const gd = g.depts;
    let changed = false;
    const groups = s.deptGroups.map((d) => {
      if (!d || typeof d !== 'object' || !Array.isArray(d.people)) return d;
      const ok = Object.prototype.hasOwnProperty.call(gd, deptKey(d)) ? gd[deptKey(d)] : [];
      const people = d.people.filter((p) => !!p && typeof p === 'object' && ok.indexOf(personKey(p)) >= 0);
      if (people.length === d.people.length) return d;
      changed = true;
      return { ...d, people };
    });
    if (changed) out = { ...out, deptGroups: groups };
  }
  if (g.homonyms && Array.isArray(s.homonyms)) {
    const gh = g.homonyms;
    const list = s.homonyms.filter((h) => !!h && typeof h === 'object' && gh.indexOf(homonymKey(h)) >= 0);
    if (list.length !== s.homonyms.length) out = { ...out, homonyms: list.length ? list : undefined };
  }
  return out;
}

/** 관리자가 화면에서 바꾼 넓히는 칸만 믿는 값에 얹는다(base = 화면을 연 때, mine = 저장할 값) */
export function mergeGuard(cur: IRoleGuard, base: IRoleGuard, mine: IRoleGuard): IRoleGuard {
  const out: IRoleGuard = { features: { ...(cur.features || {}) }, depts: { ...(cur.depts || {}) }, homonyms: (cur.homonyms || []).slice() };
  const bf = base.features || {};
  const mf = mine.features || {};
  Object.keys(bf)
    .concat(Object.keys(mf))
    .forEach((k) => {
      if (bf[k] === mf[k]) return;
      if (mf[k]) out.features![k] = mf[k];
      else delete out.features![k];
    });
  const bd = base.depts || {};
  const md = mine.depts || {};
  Object.keys(bd)
    .concat(Object.keys(md))
    .forEach((k) => {
      if (JSON.stringify(bd[k]) === JSON.stringify(md[k])) return;
      if (md[k]) out.depts![k] = md[k];
      else delete out.depts![k];
    });
  const bh = base.homonyms || [];
  const mh = mine.homonyms || [];
  bh.filter((x) => mh.indexOf(x) < 0).forEach((x) => (out.homonyms = out.homonyms!.filter((y) => y !== x)));
  mh.filter((x) => bh.indexOf(x) < 0 && out.homonyms!.indexOf(x) < 0).forEach((x) => out.homonyms!.push(x));
  out.homonyms!.sort();
  return out;
}

/** 보호를 시작할 때 관리자에게 보여 줄 요약(모두에게 연 기능·부서 인원·같은 이름 연결) */
export function guardSummary(s: IAppSettings, name: (key: string) => string = (k) => k): string[] {
  const g = guardSnapshot(s);
  const open = Object.keys(g.features || {})
    .filter((k) => g.features![k] === 'all' && MODE_OF(featureState({}, k).mode) !== 'all')
    .map(name);
  const depts = Object.keys(g.depts || {}).filter((k) => (g.depts![k] || []).length > 0);
  const people = depts.reduce((n, k) => n + g.depts![k].length, 0);
  return [
    open.length ? `모든 선생님에게 연 기능: ${open.join(', ')}` : '모든 선생님에게 따로 연 기능 없음',
    `부서 인원: ${depts.length}개 부서 ${people}명`,
    `같은 이름 연결: ${(g.homonyms || []).length}줄`
  ];
}
