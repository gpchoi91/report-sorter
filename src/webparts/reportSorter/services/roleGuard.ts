import { GUARD_FILE_KINDS, GuardFileKind, GuardMode, IRoleGuard, IRoles, cleanPeople, getAt, modeRank, rolePaths, setAt, userIdOf } from './adminRecord';
import { IAppData, IAppSettings, IDeptSetting, IFeatureState, IPerson, SETTINGS_FILE, featureState } from './config';
import type { Graph } from './graph';

/**
 * 권한 명단 곁가지(R2F-6·R2F-7): 담당자 인수인계 요청과, 권한을 넓히는 설정 칸(기능 공개 범위·부서 인원·같은 이름 연결) 보호.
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
  return { features, depts, homonyms, files: fileLinks(s) };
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

/**
 * 넓히는 칸을 믿을 수 있는 값으로 좁힌다(R2F-6). guard가 없으면(보호 시작 전) 그대로.
 *  - 기능 공개 범위: 설정 파일 값이 더 넓으면(관리자만 → 모두 등, 칸을 지워 기본값이 더 넓어진 경우 포함) 믿는 값
 *  - 부서 인원: 믿는 값에 없는 분은 뺌(부서 공간이 열리지 않게)
 *  - 같은 이름 연결: 믿는 값에 없는 줄은 뺌(이름만 적힌 담당자 항목을 자기 계정에 잇지 못하게)
 *  - 학교 자료 링크(R3F-1): 믿는 값과 다르면 믿는 값(담임 명단을 자기 엑셀로 바꿔 담임이 되지 못하게). 링크는 넓고 좁음이 없어 다르면 모두 되돌린다
 */
export function applyGuard(s: IAppSettings, g: IRoleGuard | undefined): IAppSettings {
  if (!g) return s;
  let out = s;
  if (g.files) {
    const gf = g.files;
    const now = fileLinks(s);
    if (GUARD_FILE_KINDS.some((k) => (gf[k] || '') !== (now[k] || ''))) {
      const files: NonNullable<IAppSettings['files']> = { ...(isPlainObj(s.files) ? s.files : {}) };
      GUARD_FILE_KINDS.forEach((k) => {
        if (gf[k]) files[k] = gf[k];
        else delete files[k];
      });
      out = { ...out, files };
    }
  }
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
  // 학교 자료 링크: 예전 보호값(링크 칸 없음)이면 관리자가 저장한 화면 값 전부로 보호를 시작하고, 아니면 바꾼 칸만
  // (관리자가 파일·연결에서 링크를 바꿔 저장했을 때만: 그 화면에서 링크를 보고 저장한 것이므로)
  if (!cur.files) {
    const bfl = base.files || {};
    const mfl = mine.files || {};
    if (mine.files && GUARD_FILE_KINDS.some((k) => (bfl[k] || '') !== (mfl[k] || ''))) out.files = { ...mine.files };
  } else {
    const files = { ...cur.files };
    const bfl = base.files || {};
    const mfl = mine.files || {};
    GUARD_FILE_KINDS.forEach((k) => {
      if ((bfl[k] || '') !== (mfl[k] || '')) files[k] = mfl[k] || '';
    });
    out.files = files;
  }
  return out;
}

/** 보호하는 칸 이름(관리 탭 이름과 맞춤, R3U-8) */
export const GUARD_FIELDS_TEXT = '기능 켜기·끄기(누구에게 여는지)·부서 공간의 부서 인원·같은 이름 선생님 연결·학교 자료 링크';

const FILE_NAME: Record<GuardFileKind, string> = { roster: '학생 통합 자료', schedule: '선생님 통합 자료', enroll: '학적변동 엑셀' };
const shortLink = (u: string): string => (u.length > 60 ? `${u.slice(0, 57)}…` : u);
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

/**
 * 보호를 시작할 때·명단을 옮길 때 관리자에게 보여 줄 값(R3F-5·R3U-8): 모두에게 연 기능, 부서마다 인원 이름, 같은 이름 선생님 연결, 학교 자료 링크.
 * 개수만이 아니라 이름까지 보여 모르는 이름을 찾을 수 있게 한다.
 */
export function guardSummary(s: IAppSettings, name: (key: string) => string = (k) => k): string[] {
  const g = guardSnapshot(s);
  const nm = namers(s);
  const open = Object.keys(g.features || {})
    .filter((k) => g.features![k] === 'all' && MODE_OF(featureState({}, k).mode) !== 'all')
    .map(name);
  const depts = Object.keys(g.depts || {}).filter((k) => (g.depts![k] || []).length > 0);
  const homonyms = (Array.isArray(s.homonyms) ? s.homonyms : []).filter((h) => !!h && typeof h === 'object');
  const files = g.files || {};
  return [
    open.length ? `기능 켜기·끄기 › 모든 선생님에게 연 기능: ${open.join(', ')}` : '기능 켜기·끄기 › 모든 선생님에게 따로 연 기능 없음',
    depts.length
      ? `부서 공간의 부서 인원: ${depts.map((k) => `${nm.dept(k)}(${g.depts![k].map((p) => nm.person(k, p)).join(', ')})`).join(' / ')}`
      : '부서 공간의 부서 인원: 없음',
    homonyms.length
      ? `같은 이름 선생님 연결 ${homonyms.length}명: ${homonyms.map((h) => `${String(h.name || '')} → ${String(h.email || '')}`).join(', ')}`
      : '같은 이름 선생님 연결: 없음',
    `학교 자료 링크: ${GUARD_FILE_KINDS.map((k) => `${FILE_NAME[k]} ${files[k] ? shortLink(files[k]!) : '(링크 없음: 기본 위치)'}`).join(' / ')}`
  ];
}

/**
 * 지금 설정 값이 견줄 값(ref: 기본 관리자가 마지막으로 저장한 설정 파일 판 등)보다 넓거나 다른 곳(R3F-5).
 * 옮기기·보호 시작 확인 창에 '확인 필요'로 보인다. 그사이 누가 설정 파일을 직접 고쳐 넓혔을 수 있는 칸이다.
 */
export function guardDiffLines(s: IAppSettings, ref: IRoleGuard, name: (key: string) => string = (k) => k): string[] {
  const g = guardSnapshot(s);
  const nm = namers(s);
  const out: string[] = [];
  const rf = ref.features || {};
  Object.keys(g.features || {}).forEach((k) => {
    const was: GuardMode = rf[k] || MODE_OF(featureState({}, k).mode) || 'all';
    if (modeRank(g.features![k]) < modeRank(was)) out.push(`기능 켜기·끄기: ${name(k)}을(를) 더 넓게 엶`);
  });
  const rd = ref.depts || {};
  Object.keys(g.depts || {}).forEach((k) => {
    const was = Object.prototype.hasOwnProperty.call(rd, k) ? rd[k] : [];
    const more = (g.depts![k] || []).filter((p) => was.indexOf(p) < 0);
    if (more.length) out.push(`부서 공간의 부서 인원: ${nm.dept(k)}에 ${more.map((p) => nm.person(k, p)).join(', ')} 더함`);
  });
  const rh = ref.homonyms || [];
  const moreH = (g.homonyms || []).filter((h) => rh.indexOf(h) < 0);
  if (moreH.length) out.push(`같은 이름 선생님 연결: ${moreH.map((h) => h.replace('\u0001', ' → ')).join(', ')} 더함`);
  const rfl = ref.files || {};
  const gfl = g.files || {};
  GUARD_FILE_KINDS.forEach((k) => {
    if ((rfl[k] || '') !== (gfl[k] || '')) out.push(`학교 자료 링크: ${FILE_NAME[k]} 링크가 다름(지금 ${gfl[k] ? shortLink(gfl[k]!) : '링크 없음'})`);
  });
  return out;
}

/** 요청을 남긴 분 확인 결과(R3F-4): ok = 설정 파일 판 기록상 요청을 처음 적은 분이 요청에 적힌 분, other = 다른 분(by), unknown = 확인 못 함 */
export type RequestAuthor = { state: 'ok' | 'other' | 'unknown'; by?: string };

/**
 * 인수인계 요청을 정말 그분이 남겼는지 설정 파일 판 기록(SharePoint가 적는 '고친 분')으로 확인한다(R3F-4).
 * 요청에 적힌 때 앞뒤의 판 가운데 이 요청이 처음 들어간 판(바로 앞 판에는 없음)의 고친 분을 요청에 적힌 메일과 견준다.
 * 요청의 이름·메일·때는 누구나 쓸 수 있는 값이라 이것으로만 믿는다. 오류는 던지지 않고 unknown.
 */
export async function requestAuthor(graph: Graph, data: Pick<IAppData, 'settingsLoc'>, r: Pick<IRoleRequest, 'id' | 'byMail' | 'at'>): Promise<RequestAuthor> {
  const t = Date.parse(r.at || '');
  if (!isFinite(t) || !r.byMail) return { state: 'unknown' };
  try {
    const loc = data.settingsLoc;
    const f = encodeURIComponent(SETTINGS_FILE);
    const path = loc.folderId ? `/drives/${loc.driveId}/items/${loc.folderId}:/${f}:` : `/drives/${loc.driveId}/root:/${encodeURI(loc.path || '')}/${f}:`;
    const meta = await graph.call<{ id?: string }>('GET', `${path}?$select=id`);
    if (!meta || !meta.id) return { state: 'unknown' };
    type Row = { id: string; lastModifiedBy?: { user?: { email?: string; id?: string } }; lastModifiedDateTime?: string };
    let rows: Row[] = [];
    let next: string | undefined = `/drives/${loc.driveId}/items/${meta.id}/versions?$select=id,lastModifiedBy,lastModifiedDateTime`;
    for (let n = 0; next && n < 10; n++) {
      const page: { value?: Row[]; '@odata.nextLink'?: string } = await graph.call('GET', next);
      rows = rows.concat((page && page.value) || []);
      next = page && page['@odata.nextLink'];
    }
    const has = async (i: number): Promise<boolean> => {
      const buf = await graph.call<unknown>(
        'GET',
        i === 0 ? `/drives/${loc.driveId}/items/${meta.id}/content` : `/drives/${loc.driveId}/items/${meta.id}/versions/${encodeURIComponent(rows[i].id)}/content`,
        undefined,
        undefined,
        undefined,
        true
      );
      let body: unknown = buf;
      if (buf instanceof ArrayBuffer) {
        const text = new TextDecoder('utf-8').decode(buf).trim();
        body = text ? JSON.parse(text) : undefined;
      }
      const reqs = isPlainObj(body) && Array.isArray(body.roleRequests) ? (body.roleRequests as unknown[]) : [];
      return reqs.some((x) => isPlainObj(x) && x.id === r.id);
    };
    // 요청에 적힌 때 앞 2분 ~ 뒤 15분(앱은 쓰기 직전에 때를 적는다). 오래된 판부터
    const win = rows.map((x, i) => ({ i, at: Date.parse(x.lastModifiedDateTime || '') })).filter((x) => isFinite(x.at) && x.at >= t - 2 * 60000 && x.at <= t + 15 * 60000);
    let loads = 0;
    for (let k = win.length - 1; k >= 0 && loads < 8; k--) {
      const i = win[k].i;
      loads++;
      if (!(await has(i))) continue;
      // 바로 앞 판에도 있으면 요청은 더 앞에 들어간 것(적힌 때가 맞지 않음): 확인 못 함
      if (i + 1 < rows.length && (await has(i + 1))) return { state: 'unknown' };
      const u = rows[i].lastModifiedBy && rows[i].lastModifiedBy!.user;
      const by = String((u && u.email) || '').trim().toLowerCase();
      const byId = String((u && u.id) || '').trim().toLowerCase();
      if (by && by === r.byMail) return { state: 'ok', by };
      if (byId && byId === (await userIdOf(graph, r.byMail))) return { state: 'ok', by: by || r.byMail };
      return { state: 'other', ...(by ? { by } : {}) };
    }
    return { state: 'unknown' };
  } catch {
    return { state: 'unknown' };
  }
}
