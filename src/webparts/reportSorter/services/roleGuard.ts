import { GUARD_FILE_KINDS, GuardFileKind, GuardMode, IGuardPool, IRoleGuard, IRoles, cleanPeople, cleanPool, getAt, modeRank, rolePaths, setAt, userIdOf } from './adminRecord';
import { DUTY_KINDS } from './dutyBase';
import { IAppData, IAppSettings, IDeptSetting, IFeatureState, IPerson, SETTINGS_FILE, featureState } from './config';
import type { Graph } from './graph';
import { cleanNoStudentTeams } from './noStudentGroups';
import { deptOpens } from './deptSpace';
import { mergePool } from './settingsLists';

/**
 * 권한 명단 곁가지(R2F-6·R2F-7): 담당자 인수인계 요청과, 권한을 넓히는 설정 칸(기능 공개 범위·부서 인원·같은 이름 연결·자료 링크) 보호.
 * config.ts가 다시 내보낸다. featureState·SETTINGS_FILE은 함수 안에서만 쓴다(config.ts와 서로 부르지만 불러올 때는 쓰지 않음).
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

/** 설정 파일에 남겨 두는 인수인계 요청 수(넘으면 오래된 것부터 빠짐). REQUESTS_MANY부터 관리자에게 서둘러 처리하라고 알린다(R3F-4) */
export const REQUESTS_MAX = 100;
export const REQUESTS_MANY = 50;

/**
 * 인수인계 요청으로 받지 않는 칸(R3F-4): 관리자 명단은 관리자가 직접 바꾼다(요청은 누구나 고칠 수 있는 설정 파일에 있어
 * 관리자가 '담당자의 요청'으로 믿고 반영하면 권한 올리기가 된다)
 */
export const requestPathAllowed = (path: string[]): boolean => path[0] !== 'admins';

/** 설정 파일의 인수인계 요청(손으로 고치다 깨진 줄, 관리자 명단 요청은 버림) */
export function cleanRequests(v: unknown): IRoleRequest[] {
  if (!Array.isArray(v)) return [];
  return v
    .filter((r): r is IRoleRequest => !!r && typeof r === 'object' && typeof (r as IRoleRequest).id === 'string' && Array.isArray((r as IRoleRequest).path))
    .filter((r) => r.path.every((k) => typeof k === 'string') && rolePaths(setAt({}, r.path, [])).length === 1 && requestPathAllowed(r.path))
    .map((r) => ({
      id: r.id,
      path: r.path.slice(),
      base: cleanPeople(r.base) || [],
      want: cleanPeople(r.want) || [],
      by: String(r.by || ''),
      byMail: String(r.byMail || '').trim().toLowerCase(),
      at: String(r.at || '')
    }))
    .slice(-REQUESTS_MAX);
}

/**
 * 사람 목록 3-way 병합: 내가 연 뒤 넣은 사람·뺀 사람만 최신 목록에 반영한다
 * (두 관리자가 동시에 서로 다른 사람을 넣어도 둘 다 남는다). config.ts가 다시 내보낸다
 */
export function mergePeople(mine: IPerson[], start: IPerson[] | undefined, latest: IPerson[] | undefined): IPerson[] {
  const base = (start || []).map(personKey);
  const mineKeys = mine.map(personKey);
  const removed = base.filter((k) => mineKeys.indexOf(k) < 0);
  const out = (latest || []).filter((p) => removed.indexOf(personKey(p)) < 0);
  mine.forEach((p) => {
    const k = personKey(p);
    const at = out.findIndex((x) => personKey(x) === k);
    if (base.indexOf(k) < 0) {
      if (at < 0) out.push(p);
      return;
    }
    // 같은 사람(같은 이메일)인데 내가 이름 등을 고쳤으면 내 값으로 바꾼다(내가 안 고친 사람은 최신 값 그대로)
    const was = (start || [])[base.indexOf(k)];
    if (at >= 0 && JSON.stringify(was) !== JSON.stringify(p)) out[at] = p;
  });
  return out;
}

/**
 * 인수인계 요청을 지금 명단에 반영하면 그 칸이 어떻게 되는지(R3C-7: 미리보기와 반영이 같은 계산).
 * 요청한 분이 본 명단(base)에서 바꾼 차이(want)만 지금 명단에 얹는다.
 */
export function requestResult(roles: IRoles, r: Pick<IRoleRequest, 'path' | 'base' | 'want'>): IPerson[] {
  return mergePeople(r.want, r.base, cleanPeople(getAt(roles, r.path)) || []);
}

// ---------------------------------------------------------------- 권한을 넓히는 설정 칸(R2F-6)

const MODE_OF = (m: unknown): GuardMode | undefined => (m === 'off' ? 'admin' : m === 'all' || m === 'managers' || m === 'admin' ? m : undefined);
const deptKey = (d: IDeptSetting): string => (d.id ? `id:${d.id}` : `name:${String(d.name || '').trim()}`);
const homonymKey = (h: { name?: unknown; email?: unknown }): string => `${String(h.name || '').trim()}\u0001${String(h.email || '').trim().toLowerCase()}`;
const isPlainObj = (v: unknown): v is Record<string, unknown> => !!v && typeof v === 'object' && !Array.isArray(v);
const SAFE_KEY = (k: string): boolean => /^[^.]{1,80}$/.test(k) && ['__proto__', 'constructor', 'prototype'].indexOf(k) < 0;
/** 기능의 보호 기준 공개 범위(적힌 값이 없으면 앱 기본값) */
const modeOf = (g: IRoleGuard | undefined, k: string): GuardMode => (g && g.features && g.features[k]) || MODE_OF(featureState({}, k).mode) || 'all';
const sortObj = (o: { [k: string]: string }): { [k: string]: string } => {
  const out: { [k: string]: string } = {};
  Object.keys(o)
    .sort()
    .forEach((k) => (out[k] = o[k]));
  return out;
};

/** 부서 공간에서 그 부서 선생님께 연 담당자용 기능(연 것이 있는 부서만) */
function deptOpenList(s: IAppSettings): { [dept: string]: string[] } {
  const out: { [dept: string]: string[] } = {};
  if (isPlainObj(s.deptSpaces))
    Object.keys(s.deptSpaces).forEach((id) => {
      const l = SAFE_KEY(id) ? deptOpens(s, id).slice().sort() : [];
      if (l.length) out[id] = l;
    });
  return out;
}

/** 설정 값을 권한 명단에 적을 모양으로(관리자가 저장한 값을 보호값으로 적을 때) */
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
  const opens = deptOpenList(s);
  return {
    features,
    depts,
    homonyms,
    files: fileLinks(s),
    dutyFiles: dutyLinks(s),
    dutyPool: dutyPools(s),
    noStudentTeams: noStudentList(s),
    ...(Object.keys(opens).length ? { deptOpens: opens } : {})
  };
}

/** 설정의 '학생을 넣을 수 없는 팀' id(소문자, 차례대로, R12C-12) */
function noStudentList(s: IAppSettings): string[] {
  return cleanNoStudentTeams(s.noStudentTeams)
    .map((t) => t.id.toLowerCase())
    .filter((x, i, a) => a.indexOf(x) === i)
    .sort();
}

/** 설정의 지도 당번 선생님(지도 종류 → 다듬은 값, 그룹·더한 분이 모두 없는 지도는 뺌, R5F-3) */
function dutyPools(s: IAppSettings): { [kind: string]: IGuardPool } {
  const d = isPlainObj(s.duty) && isPlainObj((s.duty as Record<string, unknown>).pool) ? ((s.duty as Record<string, unknown>).pool as Record<string, unknown>) : {};
  const out: { [kind: string]: IGuardPool } = {};
  Object.keys(d)
    .filter(SAFE_KEY)
    .sort()
    .forEach((k) => {
      const p = cleanPool(d[k]);
      if (p.groups.length || p.include.length) out[k] = p;
    });
  return out;
}
const poolSig = (o: { [kind: string]: IGuardPool } | undefined): string => JSON.stringify(sortPools(o || {}));
function sortPools(o: { [kind: string]: IGuardPool }): { [kind: string]: IGuardPool } {
  const out: { [kind: string]: IGuardPool } = {};
  Object.keys(o)
    .sort()
    .forEach((k) => (out[k] = o[k]));
  return out;
}

/** 설정의 학교 자료 링크(보호하는 세 가지, 없으면 빈 글) */
function fileLinks(s: IAppSettings): { [kind in GuardFileKind]?: string } {
  const f = isPlainObj(s.files) ? (s.files as Record<string, unknown>) : {};
  const out: { [kind in GuardFileKind]?: string } = {};
  GUARD_FILE_KINDS.forEach((k) => {
    out[k] = typeof f[k] === 'string' ? String(f[k]).trim() : '';
  });
  return out;
}

/** 설정의 지도 당번표 링크(적힌 종류만, 빈 칸은 뺌, R4F-9) */
function dutyLinks(s: IAppSettings): { [kind: string]: string } {
  const d = isPlainObj(s.files) && isPlainObj((s.files as Record<string, unknown>).duty) ? ((s.files as Record<string, unknown>).duty as Record<string, unknown>) : {};
  const out: { [kind: string]: string } = {};
  Object.keys(d).forEach((k) => {
    if (SAFE_KEY(k) && typeof d[k] === 'string' && String(d[k]).trim()) out[k] = String(d[k]).trim();
  });
  return sortObj(out);
}

/**
 * 넓히는 칸을 믿을 수 있는 값으로 좁힌다(R2F-6). guard가 없으면(보호 시작 전) 그대로.
 *  - 기능 공개 범위: 설정 파일 값이 더 넓으면(관리자만 → 모두 등, 칸을 지워 기본값이 더 넓어진 경우 포함) 믿는 값
 *  - 부서 인원: 믿는 값에 없는 분은 뺌(부서 공간이 열리지 않게)
 *  - 같은 이름 연결: 믿는 값에 없는 줄은 뺌(이름만 적힌 담당자 항목을 자기 계정에 잇지 못하게)
 *  - 학교 자료 링크(R3F-1): 믿는 값과 다르면 믿는 값(담임 명단을 자기 엑셀로 바꿔 담임이 되지 못하게). 링크는 넓고 좁음이 없어 다르면 모두 되돌린다
 *  - 당번표 링크(R4F-9): 학교 자료 링크와 같이 믿는 값과 다르면 믿는 값
 *  - 지도 당번 선생님(R5F-3): 믿는 값과 다르면 믿는 값(그룹·더한 분·뺀 분을 통째로)
 *  - 부서에 연 담당자용 기능: 믿는 값에 없는 것은 뺌(부서 관리자나 다른 선생님이 설정 파일을 고쳐 스스로 열지 못하게)
 */
export function applyGuard(s: IAppSettings, g: IRoleGuard | undefined): IAppSettings {
  if (!g) return s;
  let out = s;
  const files: NonNullable<IAppSettings['files']> = { ...(isPlainObj(s.files) ? s.files : {}) };
  let filesChanged = false;
  if (g.files) {
    const gf = g.files;
    const now = fileLinks(s);
    if (GUARD_FILE_KINDS.some((k) => (gf[k] || '') !== (now[k] || ''))) {
      GUARD_FILE_KINDS.forEach((k) => {
        if (gf[k]) files[k] = gf[k];
        else delete files[k];
      });
      filesChanged = true;
    }
  }
  if (g.dutyFiles && JSON.stringify(sortObj(g.dutyFiles)) !== JSON.stringify(dutyLinks(s))) {
    if (Object.keys(g.dutyFiles).length) files.duty = { ...g.dutyFiles };
    else delete files.duty;
    filesChanged = true;
  }
  if (filesChanged) out = { ...out, files };
  // 학생을 넣을 수 없는 팀(R12C-12): 막는 칸이라 믿는 값에 있는데 설정 파일에서 빠진 팀만 다시 넣는다(더 막는 팀은 그대로 둠)
  if (g.noStudentTeams) {
    const now = noStudentList(s);
    const back = g.noStudentTeams.filter((id) => now.indexOf(id) < 0);
    if (back.length) out = { ...out, noStudentTeams: cleanNoStudentTeams(s.noStudentTeams).concat(back.map((id) => ({ id }))) };
  }
  // 지도 당번 선생님(R5F-3): 실행기가 앱 권한으로 이 값대로 당번표를 쓰므로 믿는 값과 다르면 믿는 값(자기 이름 빼기·아무 그룹 더하기 막음)
  if (g.dutyPool && poolSig(g.dutyPool) !== poolSig(dutyPools(s))) {
    const duty = { ...(isPlainObj(s.duty) ? s.duty : {}) };
    const pool: { [kind: string]: IGuardPool } = {};
    Object.keys(g.dutyPool).forEach((k) => (pool[k] = { groups: g.dutyPool![k].groups.slice(), include: g.dutyPool![k].include.slice(), exclude: g.dutyPool![k].exclude.slice() }));
    if (Object.keys(pool).length) duty.pool = pool;
    else delete duty.pool;
    out = { ...out, duty };
  }
  if (g.features) {
    const file = isPlainObj(s.features) ? (s.features as { [key: string]: IFeatureState }) : {};
    const f: { [key: string]: IFeatureState } = { ...file };
    let changed = false;
    Object.keys(file)
      .concat(Object.keys(g.features))
      .filter((k, i, a) => a.indexOf(k) === i)
      .forEach((k) => {
        const now = featureState({ features: file }, k);
        const trusted = modeOf(g, k);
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
  const opens = deptOpenList(s);
  Object.keys(opens).forEach((id) => {
    const ok = (g.deptOpens && Object.prototype.hasOwnProperty.call(g.deptOpens, id) && g.deptOpens[id]) || [];
    const left = opens[id].filter((k) => ok.indexOf(k) >= 0);
    if (left.length < opens[id].length) out = { ...out, deptSpaces: { ...out.deptSpaces, [id]: { ...(out.deptSpaces || {})[id], opens: left } } };
  });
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
      const was = bd[k];
      const now = out.depts![k];
      // 다른 관리자가 그사이 같은 부서에 넣은 분을 지우지 않게 내가 넣고 뺀 분만 얹는다(설정 파일의 부서 묶음과 같은 규칙, R4H-1)
      if (md[k] && was && now) out.depts![k] = now.filter((x) => was.indexOf(x) < 0 || md[k].indexOf(x) >= 0).concat(md[k].filter((x) => was.indexOf(x) < 0 && now.indexOf(x) < 0)).sort();
      else if (md[k]) out.depts![k] = md[k];
      else delete out.depts![k];
    });
  const bh = base.homonyms || [];
  const mh = mine.homonyms || [];
  bh.filter((x) => mh.indexOf(x) < 0).forEach((x) => (out.homonyms = out.homonyms!.filter((y) => y !== x)));
  mh.filter((x) => bh.indexOf(x) < 0 && out.homonyms!.indexOf(x) < 0).forEach((x) => out.homonyms!.push(x));
  out.homonyms!.sort();
  // 학교 자료 링크: 예전 보호값(링크 칸 없음)이면 관리자가 저장한 화면 값 전부로 보호를 시작하고, 아니면 바꾼 칸만
  // (관리자가 파일·연결에서 링크를 바꿔 저장했을 때만: 그 화면에서 링크를 보고 저장한 것이므로)
  const bfl = base.files || {};
  const mfl = mine.files || {};
  if (!cur.files) {
    if (mine.files && GUARD_FILE_KINDS.some((k) => (bfl[k] || '') !== (mfl[k] || ''))) out.files = { ...mine.files };
  } else {
    const files = { ...cur.files };
    GUARD_FILE_KINDS.forEach((k) => {
      if ((bfl[k] || '') !== (mfl[k] || '')) files[k] = mfl[k] || '';
    });
    out.files = files;
  }
  // 당번표 링크(R4F-9): 학교 자료 링크와 같은 규칙
  const bdu = base.dutyFiles || {};
  const mdu = mine.dutyFiles || {};
  const keys = Object.keys(bdu)
    .concat(Object.keys(mdu))
    .filter((k, i, a) => a.indexOf(k) === i && (bdu[k] || '') !== (mdu[k] || ''));
  if (!cur.dutyFiles) {
    if (mine.dutyFiles && keys.length) out.dutyFiles = { ...mine.dutyFiles };
  } else {
    const d = { ...cur.dutyFiles };
    keys.forEach((k) => {
      if (mdu[k]) d[k] = mdu[k];
      else delete d[k];
    });
    out.dutyFiles = sortObj(d);
  }
  // 지도 당번 선생님(R5F-3): 링크와 같은 규칙(예전 보호값이면 관리자가 바꿔 저장할 때 화면 값 전부로 보호 시작, 아니면 바꾼 지도만)
  const bp = base.dutyPool || {};
  const mp = mine.dutyPool || {};
  const pk = Object.keys(bp)
    .concat(Object.keys(mp))
    .filter((k, i, a) => a.indexOf(k) === i && JSON.stringify(bp[k] || null) !== JSON.stringify(mp[k] || null));
  if (!cur.dutyPool) {
    if (mine.dutyPool && pk.length) out.dutyPool = sortPools({ ...mine.dutyPool });
  } else {
    const d = { ...cur.dutyPool };
    pk.forEach((k) => {
      // 다른 관리자가 그사이 같은 지도에서 더하고 뺀 분·그룹을 되돌리지 않게 내가 바꾼 것만 얹는다(설정 파일과 같은 계산, R5D-2)
      if (mp[k]) d[k] = d[k] ? cleanPool(mergePool(mp[k], bp[k], d[k])) : mp[k];
      else delete d[k];
    });
    out.dutyPool = sortPools(d);
  }
  // 학생을 넣을 수 없는 팀(R12C-12): 예전 보호값(칸 없음)이면 관리자가 저장한 화면 값으로 보호를 시작하고, 아니면 더하고 뺀 팀만
  const bn = base.noStudentTeams || [];
  const mn = mine.noStudentTeams || [];
  if (!cur.noStudentTeams) {
    if (mine.noStudentTeams) out.noStudentTeams = mn.slice();
  } else {
    out.noStudentTeams = cur.noStudentTeams
      .filter((id) => !(bn.indexOf(id) >= 0 && mn.indexOf(id) < 0))
      .concat(mn.filter((id) => bn.indexOf(id) < 0 && cur.noStudentTeams!.indexOf(id) < 0))
      .sort();
  }
  // 부서에 연 담당자용 기능: 내가 더하고 뺀 것만
  const opens: { [dept: string]: string[] } = { ...(cur.deptOpens || {}) };
  const bo = base.deptOpens || {};
  const mo = mine.deptOpens || {};
  Object.keys(bo)
    .concat(Object.keys(mo))
    .filter((k, i, a) => a.indexOf(k) === i)
    .forEach((k) => {
      const [b, m, c] = [bo[k] || [], mo[k] || [], opens[k] || []];
      const l = c.filter((x) => b.indexOf(x) < 0 || m.indexOf(x) >= 0).concat(m.filter((x) => b.indexOf(x) < 0 && c.indexOf(x) < 0));
      if (l.length) opens[k] = l.sort();
      else delete opens[k];
    });
  if (Object.keys(opens).length) out.deptOpens = opens;
  return out;
}

/** 예전 보호값이라 아직 보호하지 않는 칸이 있는가(학교 자료 링크·당번표 링크·지도 당번 선생님(R5F-3): 관리자에게 '지금 값으로 보호 시작'을 다시 알림) */
export const guardLinksMissing = (g: IRoleGuard | undefined): boolean => !!g && (!g.files || !g.dutyFiles || !g.dutyPool);

/** 보호하는 칸 이름(관리 탭 이름과 맞춤, R3U-8). 체크리스트·인수인계 문서·관리 안내도 이 글을 쓴다(R4U-9) */
export const GUARD_FIELDS_TEXT = '기능 켜기·끄기(누구에게 여는지)·부서 공간의 부서 인원·같은 이름 선생님 연결·지도 당번 선생님·학교 자료와 당번표 링크';
/** 링크 칸 이름(이미 보호를 시작한 학교에 다시 알릴 때). 끝이 '명단'이라 뒤에는 '은'(R6U-4) */
export const GUARD_LINKS_TEXT = '학교 자료 링크(학생 통합 자료·선생님 통합 자료·학적변동 엑셀)와 지도 당번표 링크·지도 당번 선생님 명단';

/** 받침이 있으면 a, 없으면 b(한글 끝 글자. 한글이 아니면 b) */
export function josa(word: string, a: string, b: string): string {
  const c = String(word || '').trim().slice(-1).charCodeAt(0);
  return c >= 0xac00 && c <= 0xd7a3 && (c - 0xac00) % 28 > 0 ? a : b;
}

/**
 * 아직 보호하지 않는 칸 안내 첫 문장(R6U-4). 보호 전이면 보호하는 칸 모두, 예전 보호값이면 새로 보호할 칸만 말하고
 * 이미 보호 중인 칸은 '이미 보호 중'으로 따로 적는다(링크 보호가 풀린 것처럼 읽히지 않게). 조사는 끝 글자에 맞춘다
 */
export function guardPendingText(g: IRoleGuard | undefined): string {
  if (!g) return `${GUARD_FIELDS_TEXT}${josa(GUARD_FIELDS_TEXT, '은', '는')} 아직 누구나 고칠 수 있는 설정 파일 값을 그대로 씁니다.`;
  const items: { name: string; missing: boolean }[] = [
    { name: '학교 자료 링크(학생 통합 자료·선생님 통합 자료·학적변동 엑셀)', missing: !g.files },
    { name: '지도 당번표 링크', missing: !g.dutyFiles },
    { name: '지도 당번 선생님 명단', missing: !g.dutyPool }
  ];
  const miss = items.filter((x) => x.missing).map((x) => x.name);
  const have = items.filter((x) => !x.missing).map((x) => x.name.replace(/\(.*\)$/, ''));
  if (!miss.length) return '';
  const subj = miss.join('·');
  const kept = have.join('·');
  return `이 버전부터 새로 보호하는 ${subj}${josa(subj, '은', '는')} 아직 누구나 고칠 수 있는 설정 파일 값을 그대로 씁니다(${
    kept ? `${kept}${josa(kept, '과', '와')} ` : ''
  }다른 칸은 이미 보호 중).`;
}

const FILE_NAME: Record<GuardFileKind, string> = { roster: '학생 통합 자료', schedule: '선생님 통합 자료', enroll: '학적변동 엑셀' };
const dutyName = (k: string): string => {
  const d = DUTY_KINDS.filter((x) => x.key === k)[0];
  return d ? d.name : k;
};

/**
 * 링크를 사람이 알아볼 모양으로(R4U-10): SharePoint 주소는 앞부분(사이트·라이브러리)이 모두 같아 앞을 자르면 서로 똑같이 보인다.
 * 파일 이름과 폴더 한 단계를 보이고, 파일 이름이 없는 공유 링크는 끝 글자로 가린다.
 */
export function linkLabel(u: string): string {
  const raw = String(u || '').trim();
  if (!raw) return '';
  let path = raw;
  try {
    path = new URL(raw).pathname;
  } catch {
    /* 주소 모양이 아니면 글 그대로 */
  }
  const segs = path
    .split('/')
    .filter(Boolean)
    .map((x) => {
      try {
        return decodeURIComponent(x);
      } catch {
        return x;
      }
    });
  const last = segs[segs.length - 1] || raw;
  if (!/\.[a-z0-9]{2,5}$/i.test(last)) return `공유 링크(…${last.slice(-8)})`;
  const dir = segs.length > 1 ? segs[segs.length - 2] : '';
  return dir ? `…/${dir}/${last}` : last;
}

/** 부서 열쇠 → 이름, 사람 열쇠 → 이름(설정에 있는 값으로) */
function namers(s: IAppSettings): { dept: (k: string) => string; person: (dept: string, k: string) => string } {
  const groups = Array.isArray(s.deptGroups) ? s.deptGroups.filter((d) => !!d && typeof d === 'object' && typeof d.name === 'string') : [];
  return {
    dept: (k) => {
      const d = groups.filter((x) => deptKey(x) === k)[0];
      return d ? d.name : k.replace(/^(id|name):/, '');
    },
    person: (dept, k) => {
      const d = groups.filter((x) => deptKey(x) === dept)[0];
      const p = d && Array.isArray(d.people) ? d.people.filter((x) => !!x && typeof x === 'object' && personKey(x) === k)[0] : undefined;
      return p && p.name ? p.name : k.replace(/^name:/, '');
    }
  };
}

/** 앞 몇 명만 보이고 나머지는 수로(관리자 화면 안내용) */
function fewNames(list: string[], max: number = 5): string {
  return list.length > max ? `${list.slice(0, max).join(', ')} 외 ${list.length - max}명` : list.join(', ');
}
/** 메일 → 보일 이름(R8U-5). 모르면 메일 그대로 */
type Who = (mail: string) => string;
const asMail: Who = (m) => m;
/**
 * 지도 당번 선생님 한 지도(그룹·더한 분·뺀 분). 뺀 분은 메일만 적혀 있어 who로 이름을 찾아 보인다(R6F-4·R8U-5: 누가 빠졌는지 관리자가 알아보게,
 * 같은 이름이 있으면 '이름(메일)', 모르면 메일)
 */
const poolText = (x: IGuardPool, who: Who = asMail): string =>
  `(그룹 ${x.groups.map((g) => g.name || g.mail).join(', ') || '없음'}${x.include.length ? ` · 더한 분 ${fewNames(x.include.map((q) => q.name))}` : ''}${
    x.exclude.length ? ` · 뺀 분 ${fewNames(x.exclude.map(who))}` : ''
  })`;
/** 견줄 값(ref)과 다른 곳만(R6F-4): 더해지거나 빠진 그룹·더한 분·뺀 분 */
function poolDiffText(x: IGuardPool | undefined, ref: IGuardPool | undefined, who: Who = asMail): string {
  if (!x) return '(정하지 않음)';
  if (!ref) return poolText(x, who);
  const gk = (g: { mail: string; name?: string }): string => g.mail;
  const gName = (g: { mail: string; name?: string }): string => g.name || g.mail;
  const pk = (p: IPerson): string => `${String(p.email || '').toLowerCase()}\u0001${p.name}`;
  const onlyIn = <T>(a: T[], b: T[], key: (v: T) => string): T[] => a.filter((v) => !b.some((w) => key(w) === key(v)));
  const id = (v: string): string => v;
  const parts = [
    onlyIn(x.groups, ref.groups, gk).map(gName),
    onlyIn(ref.groups, x.groups, gk).map(gName),
    onlyIn(x.include, ref.include, pk).map((p) => p.name),
    onlyIn(ref.include, x.include, pk).map((p) => p.name),
    onlyIn(x.exclude, ref.exclude, id).map(who),
    onlyIn(ref.exclude, x.exclude, id).map(who)
  ];
  const labels = ['그룹 더함', '그룹 빠짐', '더한 분 새로', '더한 분에서 빠짐', '뺀 분 새로', '뺀 분에서 다시 넣음'];
  const out = parts.map((l, i) => (l.length ? `${labels[i]} ${fewNames(l)}` : '')).filter(Boolean);
  return out.length ? `(${out.join(' · ')})` : poolText(x, who);
}
/** 지도 당번 선생님 요약 한 줄(지도마다 그룹 이름, 더한 분·뺀 분 이름) */
function poolLine(p: { [kind: string]: IGuardPool }, who: Who = asMail): string {
  const ks = Object.keys(p);
  if (!ks.length) return '지도 당번 선생님: 정한 지도 없음';
  return `지도 당번 선생님: ${ks.map((k) => `${dutyName(k)} ${poolText(p[k], who)}`).join(' / ')}`;
}

/**
 * 보호를 시작할 때·명단을 옮길 때 관리자에게 보여 줄 값(R3F-5·R3U-8): 모두에게 연 기능, 부서마다 인원 이름, 같은 이름 선생님 연결, 학교 자료·당번표 링크.
 * 개수만이 아니라 이름까지 보여 모르는 이름을 찾을 수 있게 한다.
 */
export function guardSummary(s: IAppSettings, name: (key: string) => string = (k) => k, who: Who = asMail): string[] {
  const g = guardSnapshot(s);
  const nm = namers(s);
  const open = Object.keys(g.features || {})
    .filter((k) => g.features![k] === 'all' && MODE_OF(featureState({}, k).mode) !== 'all')
    .map(name);
  const depts = Object.keys(g.depts || {}).filter((k) => (g.depts![k] || []).length > 0);
  const homonyms = (Array.isArray(s.homonyms) ? s.homonyms : []).filter((h) => !!h && typeof h === 'object');
  const files = g.files || {};
  const duty = g.dutyFiles || {};
  const opens = g.deptOpens || {};
  return [
    open.length ? `기능 켜기·끄기 › 모든 선생님에게 연 기능: ${open.join(', ')}` : '기능 켜기·끄기 › 모든 선생님에게 따로 연 기능 없음',
    depts.length
      ? `부서 공간의 부서 인원: ${depts.map((k) => `${nm.dept(k)}(${g.depts![k].map((p) => nm.person(k, p)).join(', ')})`).join(' / ')}`
      : '부서 공간의 부서 인원: 없음',
    ...(Object.keys(opens).length ? [`부서 선생님께 연 담당자용 기능: ${Object.keys(opens).map((k) => `${nm.dept(`id:${k}`)}(${opens[k].map(name).join(', ')})`).join(' / ')}`] : []),
    homonyms.length
      ? `같은 이름 선생님 연결 ${homonyms.length}명: ${homonyms.map((h) => `${String(h.name || '')} → ${String(h.email || '')}`).join(', ')}`
      : '같은 이름 선생님 연결: 없음',
    poolLine(g.dutyPool || {}, who),
    `학교 자료 링크: ${GUARD_FILE_KINDS.map((k) => `${FILE_NAME[k]} ${files[k] ? linkLabel(files[k]!) : '(링크 없음: 기본 위치)'}`).join(' / ')}`,
    Object.keys(duty).length
      ? `당번표 링크: ${Object.keys(duty)
          .map((k) => `${dutyName(k)} ${linkLabel(duty[k])}`)
          .join(' / ')}`
      : '당번표 링크: 없음(기본 위치)'
  ];
}


/** guardWider의 말(넓힌 값 = 'wide', 받지 않은 값 = 'drop') */
const WORDS = {
  wide: { open: '을(를) 더 넓게 엶', add: '더함', link: '링크가 다름' },
  drop: { open: '을(를) 더 넓게 연 값', add: '', link: '링크는 확인된 링크와 달라 받지 않음' }
};

/**
 * g가 ref보다 넓거나 다른 곳(이름까지 적은 줄). nm은 이름을 찾을 설정(부서·사람 이름).
 * how = 'wide': 지금 값이 견줄 값보다 넓은 곳, 'drop': 받지 않은 값(권한 명단 파일 값 가운데 걸러 낸 것)
 */
function guardWider(g: IRoleGuard, ref: IRoleGuard, s: IAppSettings, name: (key: string) => string, how: 'wide' | 'drop', who: Who = asMail): string[] {
  const w = WORDS[how];
  const nm = namers(s);
  const out: string[] = [];
  Object.keys(g.features || {}).forEach((k) => {
    if (modeRank(g.features![k]) < modeRank(modeOf(ref, k))) out.push(`기능 켜기·끄기: ${name(k)}${w.open}`);
  });
  const rd = ref.depts || {};
  Object.keys(g.depts || {}).forEach((k) => {
    const was = Object.prototype.hasOwnProperty.call(rd, k) ? rd[k] : [];
    const more = (g.depts![k] || []).filter((p) => was.indexOf(p) < 0);
    if (more.length) out.push(`부서 공간의 부서 인원: ${nm.dept(k)}에 ${more.map((p) => nm.person(k, p)).join(', ')}${w.add ? ` ${w.add}` : ''}`);
  });
  const ro = ref.deptOpens || {};
  Object.keys(g.deptOpens || {}).forEach((k) => {
    const more = g.deptOpens![k].filter((x) => (ro[k] || []).indexOf(x) < 0);
    if (more.length) out.push(`부서 선생님께 연 담당자용 기능: ${nm.dept(`id:${k}`)}에 ${more.map(name).join(', ')}${w.add ? ` ${w.add}` : ''}`);
  });
  const rh = ref.homonyms || [];
  const moreH = (g.homonyms || []).filter((h) => rh.indexOf(h) < 0);
  if (moreH.length) out.push(`같은 이름 선생님 연결: ${moreH.map((h) => h.replace('\u0001', ' → ')).join(', ')}${w.add ? ` ${w.add}` : ''}`);
  if (g.files) {
    const rfl = ref.files || {};
    GUARD_FILE_KINDS.forEach((k) => {
      const v = g.files![k] || '';
      if ((rfl[k] || '') !== v) out.push(`학교 자료 링크: ${FILE_NAME[k]} ${w.link}(${how === 'wide' ? '지금 ' : ''}${v ? linkLabel(v) : '링크 없음'})`);
    });
  }
  if (g.dutyFiles) {
    const rdu = ref.dutyFiles || {};
    const gdu = g.dutyFiles;
    Object.keys(gdu)
      .concat(Object.keys(rdu))
      .filter((k, i, a) => a.indexOf(k) === i && (gdu[k] || '') !== (rdu[k] || ''))
      .forEach((k) => out.push(`당번표 링크: ${dutyName(k)} ${w.link}(${how === 'wide' ? '지금 ' : ''}${gdu[k] ? linkLabel(gdu[k]) : '링크 없음'})`));
  }
  if (g.dutyPool) {
    const rp = ref.dutyPool || {};
    const gp = g.dutyPool;
    Object.keys(gp)
      .concat(Object.keys(rp))
      .filter((k, i, a) => a.indexOf(k) === i && JSON.stringify(gp[k] || null) !== JSON.stringify(rp[k] || null))
      .forEach((k) => out.push(`지도 당번 선생님: ${dutyName(k)} ${how === 'wide' ? '다름' : '확인된 값과 달라 받지 않음'}${how === 'wide' ? poolDiffText(gp[k], rp[k], who) : gp[k] ? poolText(gp[k], who) : '(정하지 않음)'}`));
  }
  // 학생을 넣을 수 없는 팀: 견줄 값에 있는데 빠진 팀(막던 팀이 풀림)
  if (how === 'wide' && g.noStudentTeams && ref.noStudentTeams) {
    const gone = ref.noStudentTeams.filter((id) => g.noStudentTeams!.indexOf(id) < 0);
    if (gone.length) out.push(`학생을 넣을 수 없는 팀: ${gone.length}개 빠짐(${fewNames(gone, 3)})`);
  }
  return out;
}

/**
 * 지금 설정 값이 견줄 값(ref: 기본 관리자가 마지막으로 저장한 설정 파일 판 등)보다 넓거나 다른 곳(R3F-5).
 * 옮기기·보호 시작 확인 창에 '확인 필요'로 보인다. 그사이 누가 설정 파일을 직접 고쳐 넓혔을 수 있는 칸이다.
 * ref에 당번표 링크가 없으면(예전 기록) 당번표 링크는 견주지 않는다.
 */
export function guardDiffLines(s: IAppSettings, ref: IRoleGuard, name: (key: string) => string = (k) => k, who: Who = asMail): string[] {
  const g = guardSnapshot(s);
  if (!ref.dutyFiles) delete g.dutyFiles;
  if (!ref.dutyPool) delete g.dutyPool;
  if (!ref.noStudentTeams) delete g.noStudentTeams;
  return guardWider(g, ref, s, name, 'wide', who);
}

const linkFrom = (now: string, file: string | undefined, trusted: (string | undefined)[]): string =>
  file !== undefined && (file || '') !== (now || '') && trusted.some((t) => t !== undefined && (t || '') === (file || '')) ? file || '' : now || '';

/**
 * 믿지 못한 권한 명단 파일의 보호값(누가 썼는지 모름)으로 명단을 다시 만들 때 받을 값(R4F-1·R4C-3).
 * 그 파일 값을 그대로 쓰지 않는다:
 *  - 기능 공개 범위·부서 인원·같은 이름 연결은 지금 설정 값보다 좁은 쪽만(넓히는 값은 버림)
 *  - 학교 자료·당번표 링크는 확인된 값(trusted: 기본 관리자가 저장한 설정 파일 버전·이 기기의 기억)과 같을 때만, 아니면 지금 설정 값
 * guard = 보호를 시작할 값, dropped = 받지 않은 값(확인 창·화면에 보임). file이 없으면 지금 설정 값 그대로.
 */
export function adoptableGuard(
  s: IAppSettings,
  file: IRoleGuard | undefined,
  trusted: IRoleGuard[],
  name: (key: string) => string = (k) => k,
  who: Who = asMail
): { guard: IRoleGuard; dropped: string[] } {
  const now = guardSnapshot(s);
  if (!file) return { guard: now, dropped: [] };
  const features: { [key: string]: GuardMode } = { ...(now.features || {}) };
  if (file.features)
    Object.keys(now.features || {})
      .concat(Object.keys(file.features))
      .forEach((k) => {
        const a = modeOf(now, k);
        const b = modeOf(file, k);
        features[k] = modeRank(a) >= modeRank(b) ? a : b;
      });
  const depts: { [dept: string]: string[] } = {};
  Object.keys(now.depts || {}).forEach((k) => {
    const mine = now.depts![k] || [];
    depts[k] = file.depts ? mine.filter((p) => (Object.prototype.hasOwnProperty.call(file.depts, k) ? file.depts![k] : []).indexOf(p) >= 0) : mine.slice();
  });
  const homonyms = file.homonyms ? (now.homonyms || []).filter((h) => file.homonyms!.indexOf(h) >= 0) : (now.homonyms || []).slice();
  const files: { [kind in GuardFileKind]?: string } = {};
  GUARD_FILE_KINDS.forEach((k) => {
    files[k] = linkFrom((now.files || {})[k] || '', file.files ? file.files[k] || '' : undefined, trusted.filter((t) => !!t.files).map((t) => t.files![k] || ''));
  });
  const dutyFiles: { [kind: string]: string } = {};
  const nd = now.dutyFiles || {};
  Object.keys(nd)
    .concat(Object.keys(file.dutyFiles || {}))
    .filter((k, i, a) => a.indexOf(k) === i)
    .forEach((k) => {
      const v = linkFrom(nd[k] || '', file.dutyFiles ? file.dutyFiles[k] || '' : undefined, trusted.filter((t) => !!t.dutyFiles).map((t) => t.dutyFiles![k] || ''));
      if (v) dutyFiles[k] = v;
    });
  // 지도 당번 선생님(R5F-3): 링크처럼 확인된 값과 같을 때만 파일 값, 아니면 지금 설정 값
  const dutyPool: { [kind: string]: IGuardPool } = {};
  const np = now.dutyPool || {};
  const fp = file.dutyPool;
  Object.keys(np)
    .concat(Object.keys(fp || {}))
    .filter((k, i, a) => a.indexOf(k) === i)
    .forEach((k) => {
      const sig = (x: IGuardPool | undefined): string => JSON.stringify(x || null);
      const take = !!fp && sig(fp[k]) !== sig(np[k]) && trusted.some((t) => !!t.dutyPool && sig(t.dutyPool[k]) === sig(fp[k]));
      const v = take ? fp![k] : np[k];
      if (v) dutyPool[k] = v;
    });
  // 학생을 넣을 수 없는 팀: 막는 칸이라 지금 값과 파일 값을 합친다(파일 값으로 막던 팀이 풀리지 않게)
  const noStudentTeams = (now.noStudentTeams || [])
    .concat(file.noStudentTeams || [])
    .filter((x, i, a) => a.indexOf(x) === i)
    .sort();
  // 부서에 연 담당자용 기능: 지금 값과 파일 값에 모두 있는 것만
  const opens: { [dept: string]: string[] } = {};
  Object.keys(now.deptOpens || {}).forEach((k) => {
    const l = now.deptOpens![k].filter((x) => ((file.deptOpens || {})[k] || []).indexOf(x) >= 0);
    if (l.length) opens[k] = l;
  });
  const guard: IRoleGuard = { features, depts, homonyms, files, dutyFiles: sortObj(dutyFiles), dutyPool: sortPools(dutyPool), noStudentTeams, ...(Object.keys(opens).length ? { deptOpens: opens } : {}) };
  return { guard, dropped: guardWider(file, guard, s, name, 'drop', who) };
}

/**
 * 요청을 남긴 분 확인 결과(R3F-4·R4C-1). 설정 파일 버전 기록의 '고친 사람'으로 본 것이라 틀릴 수 있다(편집 권한이 있는 분은 그 기록을 꾸밀 수 있음).
 * ok = 요청 내용이 마지막으로 바뀐 버전의 고친 사람이 요청에 적힌 분, other = 다른 분(by), unknown = 확인 못 함
 */
export type RequestAuthor = { state: 'ok' | 'other' | 'unknown'; by?: string; changed?: boolean };

/**
 * 요청 번호와 내용을 함께 쓴 열쇠(R5C-1). 화면은 확인 결과를 이 열쇠로 기억해, 같은 번호의 요청 내용이 바뀌면(누가 바꿀 명단을 넓혀 저장 등)
 * 앞서 받은 '확인 결과'를 쓰지 않고 다시 확인한다(그동안 반영 단추 꺼짐)
 */
export const requestKey = (r: IRoleRequest): string => `${r.id}\u0001${JSON.stringify(cleanRequests([r])[0] || null)}`;

/** 요청 하나를 확인할 때 거슬러 올라가 볼 버전 수(이보다 많이 바뀌었으면 '확인 못 함') */
export const REQUEST_CHECK_DEPTH = 30;

/**
 * 인수인계 요청을 정말 그분이 남겼는지 설정 파일 버전 기록(SharePoint가 적는 '고친 사람')으로 본다(R3F-4·R4C-1·R4C-4).
 * 요청 내용(칸·본 명단·바꿀 명단·이름·메일·때)이 지금과 같은 버전을 최근 것부터 거슬러 올라가, 그 내용이 처음 생긴 버전
 * (내용이 마지막으로 바뀐 버전)의 고친 사람을 요청에 적힌 메일과 견준다. 처음 넣은 분이 아니라 마지막으로 바꾼 분을 보므로
 * 남의 요청의 바꿀 명단을 고쳐 두면 'other'가 된다.
 * 돌려준 함수를 여러 요청에 쓰면 버전 목록·버전 내용을 한 번만 읽는다(R4C-4). 오류는 던지지 않고 unknown.
 */
export function requestAuthorChecker(graph: Graph, data: Pick<IAppData, 'settingsLoc'>, opts: { now?: boolean } = {}): (r: IRoleRequest) => Promise<RequestAuthor> {
  type Row = { id: string; lastModifiedBy?: { user?: { email?: string; id?: string } } };
  const loc = data.settingsLoc;
  let list: Promise<{ itemId: string; rows: Row[] } | undefined> | undefined;
  const bodies: { [i: number]: Promise<{ [id: string]: string }> } = {};
  const rowsOf = (): Promise<{ itemId: string; rows: Row[] } | undefined> =>
    (list =
      list ||
      (async () => {
        const f = encodeURIComponent(SETTINGS_FILE);
        const path = loc.folderId ? `/drives/${loc.driveId}/items/${loc.folderId}:/${f}:` : `/drives/${loc.driveId}/root:/${encodeURI(loc.path || '')}/${f}:`;
        const meta = await graph.call<{ id?: string }>('GET', `${path}?$select=id`);
        if (!meta || !meta.id) return undefined;
        let rows: Row[] = [];
        let next: string | undefined = `/drives/${loc.driveId}/items/${meta.id}/versions?$select=id,lastModifiedBy,lastModifiedDateTime`;
        for (let n = 0; next && n < 10; n++) {
          const page: { value?: Row[]; '@odata.nextLink'?: string } = await graph.call('GET', next);
          rows = rows.concat((page && page.value) || []);
          next = page && page['@odata.nextLink'];
        }
        return { itemId: meta.id, rows };
      })());
  /** i번째 버전의 요청들(id → 내용 JSON) */
  const requestsAt = (itemId: string, rows: Row[], i: number): Promise<{ [id: string]: string }> =>
    (bodies[i] =
      bodies[i] ||
      graph
        .call<unknown>(
          'GET',
          i === 0 ? `/drives/${loc.driveId}/items/${itemId}/content` : `/drives/${loc.driveId}/items/${itemId}/versions/${encodeURIComponent(rows[i].id)}/content`,
          undefined,
          undefined,
          undefined,
          true
        )
        .then((buf) => {
          let body: unknown = buf;
          if (buf instanceof ArrayBuffer) {
            const text = new TextDecoder('utf-8').decode(buf).trim();
            body = text ? JSON.parse(text) : undefined;
          }
          const out: { [id: string]: string } = {};
          cleanRequests(isPlainObj(body) ? body.roleRequests : undefined).forEach((x) => (out[x.id] = JSON.stringify(x)));
          return out;
        }));
  return async (r) => {
    if (!r.byMail) return { state: 'unknown' };
    try {
      const key = JSON.stringify(cleanRequests([r])[0] || null);
      const got = await rowsOf();
      if (!got || !got.rows.length) return { state: 'unknown' };
      const { itemId, rows } = got;
      const same = async (i: number): Promise<boolean> => (await requestsAt(itemId, rows, i))[r.id] === key;
      const depth = Math.min(rows.length, REQUEST_CHECK_DEPTH);
      // now(반영 바로 앞): 지금 파일의 요청 내용이 확인한 내용과 달라졌으면 그대로 알린다(R5C-1)
      if (opts.now && !(await same(0))) return { state: 'unknown', changed: true };
      // 지금 내용과 같은 가장 최근 버전(읽은 뒤 누가 또 바꿨으면 더 앞일 수 있음)
      let i = 0;
      while (i < depth && !(await same(i))) i++;
      if (i >= depth) return { state: 'unknown' };
      // 같은 내용이 이어지는 가장 오래된 버전 = 그 내용이 생긴 버전
      while (i + 1 < depth && (await same(i + 1))) i++;
      // 더 볼 수 없는 끝까지 같으면(오래된 버전이 정리되었거나 너무 많이 바뀜) 누가 만들었는지 모른다
      if (i + 1 >= rows.length || i + 1 >= depth) return { state: 'unknown' };
      const u = rows[i].lastModifiedBy && rows[i].lastModifiedBy!.user;
      const by = String((u && u.email) || '').trim().toLowerCase();
      const byId = String((u && u.id) || '').trim().toLowerCase();
      if (by && by === r.byMail) return { state: 'ok', by };
      if (byId && byId === (await userIdOf(graph, r.byMail))) return { state: 'ok', by: by || r.byMail };
      return { state: 'other', ...(by ? { by } : {}) };
    } catch {
      return { state: 'unknown' };
    }
  };
}

export const REQUEST_CHANGED_MSG = '그사이 이 요청의 내용이 바뀌어 반영하지 않았습니다. 앱을 다시 열어 바뀐 요청과 요청한 분을 확인한 뒤 반영해 주세요.';

/** 반영 직전 다시 확인이 거절한 까닭(R6U-2). author = 화면 줄에 새로 보일 확인 결과(없으면 줄은 그대로: 잠시 뒤 다시 누름) */
export class RequestRecheckError extends Error {
  public readonly author?: RequestAuthor;
  public constructor(message: string, author?: RequestAuthor) {
    super(message);
    this.name = 'RequestRecheckError';
    this.author = author;
    Object.setPrototypeOf(this, RequestRecheckError.prototype);
  }
}

/** 'other'로 거절할 때 글(다음 할 일까지) */
export const requestOtherMsg = (by?: string): string =>
  `고친 사람 기록으로는 다른 분${by ? `(${by})` : ''}이 마지막으로 바꾼 요청이라 반영하지 않았습니다. 요청한 분께 직접 확인하고, 모르는 요청이면 '반영하지 않고 지우기'를 눌러 주세요.`;

/**
 * 반영 바로 앞 다시 확인(R5C-1). shown = 화면이 확인한 요청 열쇠(requestKey)와 그때 확인 결과.
 * 지금 파일의 요청이 그 내용과 같고, 고친 사람 기록으로 다시 본 결과가 'other'가 아니며, 화면이 'ok'로 보였다면 여전히 'ok'일 때만 통과.
 * 아니면 RequestRecheckError를 던진다(반영하지 않음). 화면은 그 author로 줄을 바꾸고 '반영'을 끈다(R6U-2). check는 시험용
 */
export async function recheckRequest(
  graph: Graph,
  data: Pick<IAppData, 'settingsLoc'>,
  r: IRoleRequest,
  shown: { key: string; state: RequestAuthor['state'] },
  check: (r: IRoleRequest) => Promise<RequestAuthor> = requestAuthorChecker(graph, data, { now: true })
): Promise<void> {
  if (requestKey(r) !== shown.key) throw new RequestRecheckError(REQUEST_CHANGED_MSG, { state: 'unknown', changed: true });
  const a = await check(r);
  if (a.changed) throw new RequestRecheckError(REQUEST_CHANGED_MSG, { state: 'unknown', changed: true });
  if (a.state === 'other') throw new RequestRecheckError(requestOtherMsg(a.by), a);
  if (shown.state === 'ok' && a.state !== 'ok') throw new RequestRecheckError('반영 직전에 요청한 분을 다시 확인하지 못해 반영하지 않았습니다. 잠시 뒤 다시 눌러 주세요.');
}

/** 요청 하나만 볼 때(requestAuthorChecker를 한 번 쓰고 버림) */
export function requestAuthor(graph: Graph, data: Pick<IAppData, 'settingsLoc'>, r: IRoleRequest): Promise<RequestAuthor> {
  return requestAuthorChecker(graph, data)(r);
}
