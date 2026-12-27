import { Graph, IDriveItem, isStatus, outcomeUnknown, readbackSleep } from './graph';
import { IStoreLocation, writeJson } from './store';
import { PUT_CONFLICT, putIfSame, sameJsonContent } from './guardedPut';
import { IAppSettings, IPerson, roleStatus, trustedSettingsNow, wasInRoleAt } from './config';
import { IPastOrigin, IRoleOrigin, IRoleRecord, IRoleVersion, IRoles, parseRoleRecord, roleRecordPath, trustRoles, userIdOf } from './adminRecord';
import { isoDate } from './dates';
import { envName } from './env';
import { dueLabel, excerpt, pool, safeName } from './circular';
import { ICertSyncResult, appGrantStore, syncCertFiles } from './classFileLock';

/**
 * 연수증 제출.
 *  - 부서·담당자: 학교 설정(settings.training)
 *  - 연수: 앱 설정 폴더 '연수/{학년도}/{번호}/연수.json'
 *  - 제출: 같은 폴더 '제출 {이메일}.json'(선생님 한 분에 하나, 본인만 씀)
 *  - 담당자 확인: '확인 {이메일}.json'(확인 완료) / '다시 {이메일}.json'(다시 제출 요청). 담당자만 씀.
 *    제출 파일보다 나중에 고친 확인 파일만 지금 제출에 대한 것으로 본다(다시 내면 '제출'로 돌아감)
 *    확인 파일은 모든 선생님이 쓸 수 있는 폴더에 있어, 마지막으로 고친 분(lastModifiedBy)이
 *    관리자·그 부서 연수 담당자인 것만 인정한다(U-3: 선생님이 직접 '확인 완료'를 만들어도 소용없게).
 *    지금 담당자가 아닌 분의 확인은 권한 명단 판 기록에서 '그 시각에 담당자·관리자였는지'로만 인정한다(R2C-2: 파일 안에 적힌 역할은 믿지 않음)
 *  - 부서 연수 담당자: 관리자가 지정(부서·담당자 탭 또는 관리 › 역할별 담당자)
 *  - 연수증 파일: 문서 '18. 연수증/{학년도}/{부서}/{번호}. {제목}/{이름}_{제목}.pdf'
 */

export const TRAIN_DIR = '연수';
export const META = '연수.json';
export const CERT_ROOT = '18. 연수증';
const SUB_PREFIX = '제출 ';
const OK_PREFIX = '확인 ';
const REDO_PREFIX = '다시 ';

/** 올릴 수 있는 파일 */
export const CERT_EXTS = ['pdf', 'jpg', 'jpeg', 'png'];
export const CERT_MAX = 30 * 1024 * 1024;
export const CERT_FILES_MAX = 10;
export const TITLE_MAX = 60;
export const DEPT_MAX = 20;
export const REMIND_BEFORE = [3, 1];

const lower = (s?: string): string => (s || '').trim().toLowerCase();

// ---------------------------------------------------------------- 부서·담당자(학교 설정)

export interface ITrainDept {
  id: string;
  name: string;
  /** 처음 화면에 보일 순서(작을수록 앞) */
  order?: number;
  /** 숨김(보관): 새 연수를 만들 수 없고 목록에서 빠진다 */
  hidden?: boolean;
}

export interface ITrainingSettings {
  /** 부서 번호 → 부서(객체라 두 분이 다른 부서를 동시에 고쳐도 둘 다 남는다) */
  depts?: { [id: string]: ITrainDept };
  /** 부서 번호 → 담당자 */
  managers?: { [id: string]: IPerson[] };
}

export function trainingSettings(s: IAppSettings): ITrainingSettings {
  const t = s.training;
  return t && typeof t === 'object' ? t : {};
}

/** 부서 목록(순서대로). hidden = 숨긴 부서도 */
export function deptList(s: IAppSettings, withHidden: boolean = false): ITrainDept[] {
  const d = trainingSettings(s).depts || {};
  return Object.keys(d)
    .map((id) => ({ ...d[id], id }))
    .filter((x) => !!x && typeof x.name === 'string' && x.name.trim() && (withHidden || !x.hidden))
    .sort((a, b) => (a.order || 0) - (b.order || 0) || (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
}

export function deptManagers(s: IAppSettings, deptId: string): IPerson[] {
  const m = trainingSettings(s).managers || {};
  const l = m[deptId];
  return Array.isArray(l) ? l.filter((p) => p && typeof p.name === 'string') : [];
}

/** 담당자인지: 이메일로만(이름만 적힌 항목은 같은 이름 선생님 때문에 권한을 주지 않는다) */
export function isDeptManager(s: IAppSettings, deptId: string, myEmail: string): boolean {
  const m = lower(myEmail);
  return !!m && deptManagers(s, deptId).some((p) => lower(p.email) === m);
}

/** 내가 맡은 부서(관리자면 모든 부서) */
export function myDepts(s: IAppSettings, myEmail: string, admin: boolean, withHidden: boolean = false): ITrainDept[] {
  return deptList(s, withHidden).filter((d) => admin || isDeptManager(s, d.id, myEmail));
}

/** 같은 이름의 부서가 이미 있는지(띄어쓰기·대소문자 무시) */
export function deptNameTaken(s: IAppSettings, name: string, exceptId?: string): boolean {
  const k = name.replace(/\s+/g, '').toLowerCase();
  return deptList(s, true).some((d) => d.id !== exceptId && d.name.replace(/\s+/g, '').toLowerCase() === k);
}

/** 부서 번호: 두 관리자가 동시에 만들어도 겹치지 않게 시각 + 무작위 */
export function newDeptId(s: IAppSettings, now: number = Date.now()): string {
  const used = Object.keys(trainingSettings(s).depts || {});
  for (;;) {
    const id = `d${now.toString(36)}${Math.floor(Math.random() * 36 * 36)
      .toString(36)
      .padStart(2, '0')}`;
    if (used.indexOf(id) < 0) return id;
  }
}

/** 설정에 부서 하나 넣거나 고친 결과 */
export function withDept(s: IAppSettings, d: ITrainDept): IAppSettings {
  const t = trainingSettings(s);
  return { ...s, training: { ...t, depts: { ...(t.depts || {}), [d.id]: d } } };
}

export function withManagers(s: IAppSettings, deptId: string, list: IPerson[]): IAppSettings {
  const t = trainingSettings(s);
  return { ...s, training: { ...t, managers: { ...(t.managers || {}), [deptId]: list } } };
}

/** 담당자로 넣기(이미 있으면 그대로) */
export function addManager(s: IAppSettings, deptId: string, p: IPerson): IAppSettings {
  const cur = deptManagers(s, deptId);
  if (cur.some((x) => lower(x.email) === lower(p.email))) return s;
  return withManagers(s, deptId, cur.concat({ name: p.name, email: lower(p.email) }));
}

// ---------------------------------------------------------------- 연수

export interface ITrainPerson {
  id: string;
  name: string;
  email: string;
}

export interface IExempt {
  email: string;
  name: string;
  reason: string;
  by: string;
  at: string;
}

export interface ITraining {
  id: string;
  /** 학년도(폴더) */
  year: number;
  deptId: string;
  /** 만들 때 부서 이름(부서 이름이 바뀌어도 SharePoint 폴더는 그대로) */
  deptName: string;
  /** 부서 안 번호(1, 2, …) */
  no: number;
  title: string;
  required: boolean;
  /** 기간(YYYY-MM-DD). start는 비어도 됨 */
  start?: string;
  end: string;
  desc?: string;
  /** 연수원 주소 등 */
  link?: string;
  /** 대상: all = 모든 선생님(앱 선생님 명단), 아니면 고른 분 */
  target: 'all' | 'pick';
  people?: ITrainPerson[];
  /** 공문 등 첨부(앱 설정 폴더 안) */
  files?: { name: string; url: string; size: number }[];
  /** 연수증이 저장되는 SharePoint 폴더 */
  folderId?: string;
  folderUrl?: string;
  folderPath?: string;
  /** 마감: 더는 받지 않음 */
  closed?: boolean;
  exempt?: IExempt[];
  /** 예약 독촉을 건 날(알림 목록에서 찾고 지울 때) */
  remindDates?: string[];
  by: string;
  byEmail: string;
  at: string;
  updatedBy?: string;
  updatedAt?: string;
}

export interface ICertFile {
  id: string;
  name: string;
  size: number;
}

export interface ISubmission {
  email: string;
  name: string;
  files: ICertFile[];
  at: string;
}

/** 폴더 목록에서 읽은 제출·확인 표시(파일 시각만, 내용은 열 때 읽음) */
export interface ISubMark {
  email: string;
  at: string;
  /** 파일을 마지막으로 고친 분 메일(소문자, SharePoint가 적는 값. 모르면 없음) */
  by?: string;
}

export interface ITrainState {
  t: ITraining;
  subs: ISubMark[];
  oks: ISubMark[];
  redos: ISubMark[];
  /** 앱 설정 폴더의 이 연수 폴더 */
  folderItemId?: string;
  /** 관리자·담당자가 아닌 분이 쓴 확인·다시 요청 파일 수(인정하지 않고 뺐음) */
  untrustedReviews?: number;
  /**
   * 선생님별 확인 표시 꼬리표(R1U-10):
   *  past = 그때 담당자·관리자였던 분이 확인(지금은 아님, 권한 명단 판 기록으로 확인함, 인정함)
   *  before = 권한 명단 보호를 시작하기 전에 남긴 확인인데, 남긴 분이 보호를 시작할 때(기본 관리자가 처음 믿은 명단)
   *           관리자·그 부서 담당자였음(인정, R2F-3·R3C-1)
   *  early = 보호 시작 전에 남긴 확인인데 남긴 분이 처음 믿은 명단에 없음(누가 남겼는지 확인할 수 없어 인정하지 않음, 다시 확인 필요, R3C-1)
   *  hold = 권한 명단을 지금 믿을 수 없거나 판 기록을 읽지 못해 판정을 미룸(확인 보류: 인정하지 않고 '제출'로 보임, R3C-1)
   *  recheck = 누가 남겼는지 확인할 수 없어 인정하지 않음('제출'로 보임, 다시 확인 필요)
   */
  reviewFlags?: { [email: string]: ReviewFlag };
  /** 판정을 미뤄(확인 보류) 아직 인정하지 않은 확인·다시 요청 수(R3C-1) */
  heldReviews?: number;
}

export type ReviewFlag = 'past' | 'before' | 'early' | 'hold' | 'recheck';
/**
 * 지금 담당자가 아닌 분이 쓴 확인·다시 요청 판정. past·before는 인정, early·hold는 인정하지 않고 꼬리표만(R3C-1),
 * undefined면 인정하지 않음(다시 확인 필요)
 */
export type PastVerdict = 'past' | 'before' | 'early' | 'hold';
/** 인정하는 판정 */
const ACCEPTED: PastVerdict[] = ['past', 'before'];

/**
 * 확인·다시 요청 파일 내용. byEmail·role은 화면에 보이려고 적을 뿐 인정 여부에는 쓰지 않는다
 * (누구나 쓸 수 있는 폴더라 쓴 쪽이 마음대로 적을 수 있음, R2C-2)
 */
export interface IReviewBody {
  /** 확인한 분 이름 */
  by?: string;
  /** 확인한 분 메일(소문자) */
  byEmail?: string;
  /** 확인할 때 맡은 역할(참고용) */
  role?: 'admin' | 'manager';
  at?: string;
  reason?: string;
  forSubAt?: string;
}

/**
 * 이 연수의 확인·다시 요청을 쓸 수 있는 분(관리자 + 그 부서 연수 담당자, 소문자 메일).
 * 학교 설정을 아직 읽지 않았으면 undefined(확인하지 않음: 시험·앱 자료 읽기 전)
 */
export function reviewersOf(t: Pick<ITraining, 'deptId'>, now: { admins: string[]; settings: IAppSettings } | undefined = trustedSettingsNow()): string[] | undefined {
  if (!now) return undefined;
  return now.admins.concat(deptManagers(now.settings, t.deptId).map((p) => lower(p.email))).filter((m) => !!m);
}

/** 이 부서 연수 담당자 중 메일 없이 이름만 적힌 분(확인 표시를 인정할 수 없음: 관리 화면에서 메일을 넣으라고 알림, R2F-3) */
export function nameOnlyManagers(s: IAppSettings, deptId: string): IPerson[] {
  return deptManagers(s, deptId).filter((p) => !/@/.test(p.email || ''));
}

/** 확인·다시 요청 판정을 찾을 열쇠 */
export const reviewKey = (kind: 'ok' | 'redo', email: string): string => `${kind}|${lower(email)}`;

/**
 * 관리자·담당자가 쓴 확인·다시 요청만 남긴다.
 *  - 마지막으로 고친 분(SharePoint가 적음)이 지금 관리자·그 부서 담당자면 인정
 *  - 아니면 verdicts(권한 명단 판 기록으로 본 판정: pastVerdict)가 past·before일 때만 인정한다. 파일 안에 적힌 역할은 보지 않는다(R2C-2)
 *  - early·hold는 인정하지 않고 꼬리표만 단다(확인한 것처럼 세지 않음: 명단을 못 믿는 동안 아무나 쓴 확인이 통과하지 않게, R3C-1)
 *  - 본인 연수증에 본인이 남긴 표시는 인정하지 않는다(U-29)
 * 인정하지 않은 표시는 그 선생님에게 'recheck' 꼬리표를 단다(다시 확인 필요)
 */
export function trustReviews(s: ITrainState, reviewers: string[] | undefined, verdicts: { [key: string]: PastVerdict | undefined } = {}): ITrainState {
  if (!reviewers) return s;
  const flags: { [email: string]: ReviewFlag } = {};
  let held = 0;
  const keep = (kind: 'ok' | 'redo'): ((m: ISubMark) => boolean) => (m: ISubMark): boolean => {
    if (!m.by || m.by === lower(m.email)) {
      flags[m.email] = 'recheck';
      return false;
    }
    if (reviewers.indexOf(m.by) >= 0) return true;
    const v = verdicts[reviewKey(kind, m.email)];
    if (v) {
      flags[m.email] = v;
      if (v === 'hold') held++;
      return ACCEPTED.indexOf(v) >= 0;
    }
    flags[m.email] = 'recheck';
    return false;
  };
  const oks = s.oks.filter(keep('ok'));
  const redos = s.redos.filter(keep('redo'));
  // 판정을 미룬 것(확인 보류)은 '인정하지 않음' 수에 넣지 않는다(명단을 확인하면 다시 판정, 따로 안내)
  const bad = s.oks.length - oks.length + (s.redos.length - redos.length) - held;
  return {
    ...s,
    oks,
    redos,
    untrustedReviews: bad || undefined,
    heldReviews: held || undefined,
    reviewFlags: Object.keys(flags).length ? flags : undefined
  };
}

/** 지금 담당자가 아닌 분이 쓴 확인·다시 요청(권한 명단 판 기록으로 그때 역할을 볼 것) */
export function reviewsToCheck(s: ITrainState, reviewers: string[] | undefined): { kind: 'ok' | 'redo'; m: ISubMark }[] {
  if (!reviewers) return [];
  const out: { kind: 'ok' | 'redo'; m: ISubMark }[] = [];
  const need = (m: ISubMark): boolean => !!m.by && m.by !== lower(m.email) && reviewers.indexOf(m.by) < 0;
  s.oks.filter(need).forEach((m) => out.push({ kind: 'ok', m }));
  s.redos.filter(need).forEach((m) => out.push({ kind: 'redo', m }));
  return out;
}

// ---------------------------------------------------------------- 권한 명단 판 기록(그때 담당자였는가, R2C-2)

/**
 * 권한 명단 파일의 판 기록으로 본 '그 시각에 믿은 명단'. 판 기록은 SharePoint가 적어 선생님이 고칠 수 없다.
 * (adminRecord.ts의 readRoleRecord와 같은 판 사슬(trustRoles)을 시각마다 다시 돌린다. 이 파일 안 도우미: 다른 파일을 바꾸지 않으려고)
 */
export interface IRoleHistory {
  /** 권한 명단을 처음 만든 때(ms). 이보다 앞서 쓴 확인 파일은 보호 시작 전 것 */
  start: number;
  /** 기본 관리자 메일(늘 관리자) */
  origin: string[];
  /**
   * 그 시각의 기본 관리자 메일(R5F-2): 지금 기본 관리자 + 그때 아직 넘기기 전이던 지난 기본 관리자(pastOrigins의 끝난 때 앞).
   * 없으면 origin
   */
  originAt?: (at: number) => string[];
  /** 그 시각에 믿은 명단(그 시각까지 믿을 판이 없으면 undefined). 읽기 오류는 던진다 */
  rolesAt: (at: number) => Promise<IRoles | undefined>;
  /**
   * 처음으로 믿은 명단(가장 오래된 판부터 판 사슬로 믿을 수 있는 첫 명단 = 기본 관리자가 보호를 시작하며 정한 명단).
   * 보호 시작 전 확인을 남긴 분이 그때 담당자였는지 볼 때(R3C-1). 없으면 undefined, 읽기 오류는 던진다.
   * 파일을 지우고 다시 만들어도 사슬은 기본 관리자 판에서만 시작하므로 선생님이 마음대로 바꿀 수 없다
   */
  firstRoles?: () => Promise<IRoles | undefined>;
}

interface IHistRow {
  id: string;
  lastModifiedBy?: { user?: { email?: string; id?: string } };
  lastModifiedDateTime?: string;
}

const msOf = (at?: string): number => {
  const n = at ? Date.parse(at) : NaN;
  return isFinite(n) ? n : NaN;
};

/** 권한 명단 판 기록 읽기. 파일이 없으면 undefined, 그 밖의 읽기 오류는 던진다 */
/**
 * past = 지난 기본 관리자와 넘기기를 마친 때(지금 믿는 권한 명단의 pastOrigins, R5F-2). 그때보다 앞 시각의 사슬은 그분이 저장한 판에서도
 * 시작할 수 있다(넘기기 전에는 그분이 기본 관리자였으므로). 그래서 넘기기 전에 남긴 확인이 넘긴 뒤에도 같은 판정을 받는다.
 */
export async function readRoleHistory(graph: Pick<Graph, 'call'>, loc: IStoreLocation, origin: IRoleOrigin, past: IPastOrigin[] = []): Promise<IRoleHistory | undefined> {
  let meta: (IHistRow & { createdDateTime?: string }) | undefined;
  try {
    meta = await graph.call('GET', `${roleRecordPath(loc)}?$select=id,createdDateTime,lastModifiedBy,lastModifiedDateTime`);
  } catch (e) {
    if (isStatus(e, 404)) return undefined;
    throw e;
  }
  if (!meta || !meta.id) return undefined;
  const itemId = meta.id;
  let rows: IHistRow[] = [];
  let next: string | undefined = `/drives/${loc.driveId}/items/${itemId}/versions?$select=id,lastModifiedBy,lastModifiedDateTime`;
  for (let n = 0; next && n < 50; n++) {
    const page: { value?: IHistRow[]; '@odata.nextLink'?: string } = await graph.call('GET', next);
    rows = rows.concat((page && page.value) || []);
    next = page && page['@odata.nextLink'];
  }
  if (!rows.length) rows = [{ id: '', lastModifiedBy: meta.lastModifiedBy, lastModifiedDateTime: meta.lastModifiedDateTime }];
  const versions: IRoleVersion[] = rows.map((r) => ({
    id: r.id,
    by: lower(r.lastModifiedBy && r.lastModifiedBy.user && r.lastModifiedBy.user.email),
    byId: lower(r.lastModifiedBy && r.lastModifiedBy.user && r.lastModifiedBy.user.id),
    at: r.lastModifiedDateTime
  }));
  const oMails = origin.mails.map(lower).filter((x) => !!x);
  const givenIds = (origin.ids || []).map(lower).filter((x) => !!x);
  const oIds =
    !givenIds.length && versions.some((v) => !!v.byId && oMails.indexOf(v.by) < 0)
      ? (await Promise.all(oMails.map((m) => userIdOf(graph, m)))).filter((x) => !!x)
      : givenIds;
  const o: IRoleOrigin = { mails: oMails, ids: oIds };
  // 지난 기본 관리자(R5F-2): 끝난 때까지만 출발점으로 본다
  const pasts = past.map((x) => ({ mail: lower(x.email), until: msOf(x.until) })).filter((x) => !!x.mail && isFinite(x.until) && oMails.indexOf(x.mail) < 0);
  const pIds: string[] = pasts.length && versions.some((v) => !!v.byId && !v.by) ? await Promise.all(pasts.map((x) => userIdOf(graph, x.mail))) : [];
  const originAt = (at: number): string[] => oMails.concat(pasts.filter((x) => at < x.until).map((x) => x.mail)).filter((x, i, a) => a.indexOf(x) === i);
  const originObjAt = (at: number): IRoleOrigin => {
    const extra = pasts.filter((x) => at < x.until);
    return extra.length ? { mails: originAt(at), ids: oIds.concat(extra.map((x) => pIds[pasts.indexOf(x)] || '').filter((x) => !!x)) } : o;
  };
  const loads: { [i: number]: Promise<IRoleRecord | undefined> } = {};
  const load = (i: number): Promise<IRoleRecord | undefined> =>
    (loads[i] =
      loads[i] ||
      graph
        .call<unknown>(
          'GET',
          i === 0 ? `/drives/${loc.driveId}/items/${itemId}/content` : `/drives/${loc.driveId}/items/${itemId}/versions/${encodeURIComponent(versions[i].id)}/content`,
          undefined,
          undefined,
          undefined,
          true
        )
        .then(
          (buf) => {
            if (!(buf instanceof ArrayBuffer)) return parseRoleRecord(buf);
            const text = new TextDecoder('utf-8').decode(buf).trim();
            try {
              return parseRoleRecord(text ? JSON.parse(text) : undefined);
            } catch {
              return undefined;
            }
          },
          (e) => {
            // 정리된 지난 판은 깨진 판처럼 건너뛴다
            if (isStatus(e, 404)) return undefined;
            delete loads[i];
            throw e;
          }
        ));
  const times = versions.map((v) => msOf(v.at));
  const firsts = times.concat(msOf(meta.createdDateTime)).filter((x) => isFinite(x));
  const start = firsts.length ? Math.min(...firsts) : NaN;
  const memo: { [k: number]: Promise<IRoles | undefined> } = {};
  let first: Promise<IRoles | undefined> | undefined;
  const h: IRoleHistory = {
    start,
    origin: oMails,
    originAt,
    firstRoles: (): Promise<IRoles | undefined> => {
      if (!first) {
        first = (async (): Promise<IRoles | undefined> => {
          // 가장 오래된 판부터 몇 개만(보통 첫 판이 기본 관리자의 '명단 옮기기 확인')
          const olds = times.map((t, i) => ({ t, i })).filter((x) => isFinite(x.t)).sort((a, b) => a.t - b.t).slice(0, 10);
          for (const x of olds) {
            const r = await h.rolesAt(x.t);
            if (r) return r;
          }
          return undefined;
        })();
        first.catch(() => {
          first = undefined;
        });
      }
      return first;
    },
    rolesAt: (at: number): Promise<IRoles | undefined> => {
      // 그 시각이나 그 앞의 가장 최근 판까지의 사슬(판은 최근 것부터)
      const k = times.findIndex((x) => isFinite(x) && x <= at);
      if (k < 0) return Promise.resolve(undefined);
      // 출발점은 그 판 시각의 기본 관리자(넘기기 전 판이면 지난 기본 관리자도). 같은 판까지의 사슬이면 같은 답이라 판 번호로 기억한다
      if (!memo[k])
        memo[k] = trustRoles(versions.slice(k), (i) => load(i + k), originObjAt(times[k])).then(
          (t) => (t ? t.rec.roles : undefined),
          (e) => {
            delete memo[k];
            throw e;
          }
        );
      return memo[k];
    }
  };
  return h;
}

const histCache: { [k: string]: { at: number; p: Promise<IRoleHistory | undefined> } } = {};

/** 같은 앱 안에서 몇 분 동안은 다시 읽지 않는다 */
function cachedRoleHistory(graph: Pick<Graph, 'call'>, loc: IStoreLocation, origin: IRoleOrigin, past: IPastOrigin[] = []): Promise<IRoleHistory | undefined> {
  const k = `${loc.driveId}|${loc.folderId || loc.path}|${origin.mails.join(',')}|${JSON.stringify(past)}`;
  const c = histCache[k];
  if (c && Date.now() - c.at < 5 * 60 * 1000) return c.p;
  const p = readRoleHistory(graph, loc, origin, past);
  histCache[k] = { at: Date.now(), p };
  p.catch(() => {
    if (histCache[k] && histCache[k].p === p) delete histCache[k];
  });
  return p;
}

/** 판 기록 기억 비우기(시험용·명단을 바꾼 뒤) */
export function clearRoleHistory(): void {
  Object.keys(histCache).forEach((k) => delete histCache[k]);
}

/** 그때 명단에서 관리자이거나 그 부서 연수 담당자였는가 */
function inRoles(roles: IRoles, origin: string[], deptId: string, by: string): boolean {
  const mails = (l?: IPerson[]): string[] => (Array.isArray(l) ? l : []).map((p) => lower(p && p.email)).filter((x) => !!x);
  const tm = roles.training && roles.training.managers;
  const ok = origin.concat(mails(roles.admins), mails(tm && Array.isArray(tm[deptId]) ? tm[deptId] : undefined));
  return ok.indexOf(lower(by)) >= 0;
}

/** '그때 이 칸에 있었나'(config.wasInRoleAt과 같은 모양). 앱이 믿는 권한 명단의 판 사슬로 답하고, 모르면 undefined */
export type RoleAtFn = (path: string[], mail: string, at: string) => boolean | undefined;

/**
 * 지금 담당자가 아닌 분(m.by)이 m.at에 쓴 확인·다시 요청을 인정할지(R2C-2·R2F-3·R3C-1).
 *  h = 'hold': 권한 명단을 지금 믿을 수 없음(옮기기 전·믿지 못함·읽기 오류) → hold(확인 보류: 인정하지 않음, 명단을 믿게 되면 다시 판정)
 *  쓴 때가 권한 명단을 처음 만든 때보다 앞 → 처음 믿은 명단(기본 관리자가 정한 명단)에서 관리자·그 부서 담당자면 before(인정),
 *    아니면 early(누가 남겼는지 확인할 수 없음: 인정하지 않음). 처음 명단을 읽지 못하면 hold
 *  그 시각에 믿은 명단에서 관리자이거나 그 부서 연수 담당자 → past. 아니면 undefined(다시 확인 필요)
 * known: 앱이 이미 읽은 권한 명단 판 사슬(config.wasInRoleAt, R3C-6). 답을 주면 그대로 쓰고, 모르면(사슬보다 앞 시각 등) h로 본다
 */
export async function pastVerdict(
  h: IRoleHistory | 'hold' | undefined,
  deptId: string,
  m: Pick<ISubMark, 'by' | 'at'>,
  known: RoleAtFn = wasInRoleAt
): Promise<PastVerdict | undefined> {
  if (!h || !m.by) return undefined;
  if (h === 'hold') return 'hold';
  const at = msOf(m.at);
  if (!isFinite(at)) return undefined;
  // 그 시각의 기본 관리자(넘기기 전이면 지난 기본 관리자도, R5F-2)
  const origin = h.originAt ? h.originAt(at) : h.origin;
  if (isFinite(h.start) && at < h.start) {
    const first = h.firstRoles ? await h.firstRoles() : undefined;
    if (!first) return h.firstRoles ? 'early' : 'hold';
    return inRoles(first, origin, deptId, m.by) ? 'before' : 'early';
  }
  if (origin.indexOf(lower(m.by)) >= 0) return 'past';
  const a = known(['admins'], m.by, m.at);
  const d = known(['training', 'managers', deptId], m.by, m.at);
  // 지금 사슬(넘긴 뒤 시작)이 '없었음'이라 해도 넘기기 전 시각이면 지난 기본 관리자의 사슬로 다시 본다(R5F-2)
  if (a !== undefined && d !== undefined && (a || d || origin.length === h.origin.length)) return a || d ? 'past' : undefined;
  const roles = await h.rolesAt(at);
  if (!roles) return undefined;
  return inRoles(roles, origin, deptId, m.by) ? 'past' : undefined;
}

/** 본인 연수증은 본인이 확인하지 못함(U-29) */
/** 시작일 전 제출(U-24) */
export const NOT_STARTED_MSG = (t: Pick<ITraining, 'start' | 'year'>): string =>
  `아직 시작하지 않은 연수라 낼 수 없습니다(${t.start ? `${dueLabel(t.start)}부터` : `${t.year}학년도 3월 1일부터`}).`;
/** 확인 뒤 제출 취소(U-27) */
export const WITHDRAW_AFTER_OK_MSG = '담당자가 확인을 마친 연수증은 취소할 수 없습니다. 바꿔야 하면 새로 내거나 담당자에게 문의해 주세요.';

export const SELF_REVIEW_MSG = '본인 연수증은 본인이 확인할 수 없습니다. 다른 담당자나 관리자에게 확인을 부탁해 주세요.';

export type CertStatus = 'exempt' | 'missing' | 'submitted' | 'ok' | 'redo';

export const STATUS_LABEL: Record<CertStatus, string> = {
  exempt: '해당 없음',
  missing: '미제출',
  submitted: '제출',
  ok: '확인 완료',
  redo: '다시 제출 요청'
};

export const subFile = (email: string): string => `${SUB_PREFIX}${safeName(lower(email))}.json`;
export const okFile = (email: string): string => `${OK_PREFIX}${safeName(lower(email))}.json`;
export const redoFile = (email: string): string => `${REDO_PREFIX}${safeName(lower(email))}.json`;

function markOf(prefix: string, fileName: string): string | undefined {
  if (fileName.indexOf(prefix) !== 0 || !/\.json$/i.test(fileName)) return undefined;
  return lower(fileName.slice(prefix.length).replace(/\.json$/i, ''));
}

const findMark = (list: ISubMark[], email: string): ISubMark | undefined => {
  const m = safeName(lower(email));
  return list.find((x) => x.email === m);
};

export function isExempt(t: ITraining, email: string): IExempt | undefined {
  const m = lower(email);
  return (t.exempt || []).find((x) => lower(x.email) === m);
}

export function isTarget(t: ITraining, email: string, allEmails?: string[]): boolean {
  const m = lower(email);
  if (!m) return false;
  if (t.target === 'all') return !allEmails || allEmails.some((x) => lower(x) === m);
  return (t.people || []).some((p) => lower(p.email) === m);
}

/** 파일 시각 → 숫자(읽지 못하면 아주 옛날) */
function timeOf(at: string | undefined): number {
  const n = at ? Date.parse(at) : NaN;
  return isFinite(n) ? n : -Infinity;
}

/** 선생님 한 분의 상태 */
export function statusOf(s: ITrainState, email: string): CertStatus {
  if (isExempt(s.t, email)) return 'exempt';
  const sub = findMark(s.subs, email);
  if (!sub) return 'missing';
  const ok = findMark(s.oks, email);
  const redo = findMark(s.redos, email);
  // 확인·다시 요청 중 나중 것이, 제출보다 나중이면 그 판정(시각은 숫자로 비교: '…00Z'와 '…00.5Z'처럼 꼴이 달라도 맞게)
  const last = [ok && { k: 'ok' as const, at: timeOf(ok.at) }, redo && { k: 'redo' as const, at: timeOf(redo.at) }]
    .filter((x): x is { k: 'ok' | 'redo'; at: number } => !!x)
    .sort((a, b) => b.at - a.at)[0];
  // 같은 시각이면 '제출'(담당자가 한 번 더 보게). 확인은 늘 제출을 읽은 뒤에 쓰므로 정상이면 더 나중이다
  if (last && last.at > timeOf(sub.at)) return last.k;
  return 'submitted';
}

export function submittedAt(s: ITrainState, email: string): string | undefined {
  const m = findMark(s.subs, email);
  return m && m.at;
}

/** 마감일 뒤에 냈는지 */
export function isLate(t: ITraining, at: string | undefined): boolean {
  return !!at && isoDate(new Date(at)) > t.end;
}

export function isOverdue(t: ITraining, today: string = isoDate()): boolean {
  return !!t.end && t.end < today;
}

/** 마감까지 남은 날(오늘 마감 = 0, 지났으면 음수) */
export function daysLeft(end: string, today: string = isoDate()): number {
  const a = new Date(`${today}T00:00:00`).getTime();
  const b = new Date(`${end}T00:00:00`).getTime();
  return Math.round((b - a) / 86400000);
}

/** 남은 날 글('3일 남음', '오늘 마감', '3일 지남') */
export function dday(end: string, today: string = isoDate()): string {
  const n = daysLeft(end, today);
  if (!isFinite(n)) return '마감일 없음';
  return n > 0 ? `${n}일 남음` : n === 0 ? '오늘 마감' : `${-n}일 지남`;
}

/** 할 일이 남았는지(제출하지 않았거나 다시 내 달라는 요청) */
export function needsAction(st: CertStatus): boolean {
  return st === 'missing' || st === 'redo';
}

/** 대상 선생님 목록(all이면 넘겨준 선생님 명단) + 대상은 아니지만 낸 분 */
export function rowsOf<T extends { email: string; name: string }>(s: ITrainState, all: T[], extra: (m: ISubMark) => T | undefined): T[] {
  const base = s.t.target === 'all' ? all : (s.t.people || []).map((p) => (all.find((x) => lower(x.email) === lower(p.email)) || (p as unknown as T)));
  // 같은 이메일이 두 번 있으면(명단·대상 중복) 한 줄만
  const seen: { [k: string]: true } = {};
  const out = base.filter((x) => {
    const k = lower(x.email);
    if (!k) return true;
    if (seen[k]) return false;
    seen[k] = true;
    return true;
  });
  const has = (e: string): boolean => out.some((x) => safeName(lower(x.email)) === e);
  for (const m of s.subs) {
    if (has(m.email)) continue;
    const x = extra(m);
    if (x) out.push(x);
  }
  return out;
}

/** 독촉 받을 분: 미제출·다시 요청(해당 없음 제외, 나 제외) */
export function remindTargets<T extends { email: string }>(s: ITrainState, rows: T[], myEmail: string): T[] {
  return rows.filter((r) => lower(r.email) !== lower(myEmail) && needsAction(statusOf(s, r.email)));
}

// ---------------------------------------------------------------- 이름

/**
 * 연수증 제출에서 고를 수 있는 학년도: 다음 학년도(미리 등록)·올해·지난 학년도 + 연수가 있는 학년도. 최근 것부터, 겹치지 않게
 */
export function yearChoices(thisYear: number, existing: number[]): number[] {
  // 숫자 꼴 글자('2026')도 받고, 올해 값이 망가졌으면 있는 학년도만 보인다(빈 선택 상자가 되지 않게)
  const toYear = (v: unknown): number => (typeof v === 'number' || (typeof v === 'string' && /^\s*\d{4}\s*$/.test(v)) ? Number(v) : NaN);
  const now = toYear(thisYear);
  const ok = isFinite(now) && Math.floor(now) === now;
  const out: number[] = [];
  (ok ? [now + 1, now, now - 1] : []).concat(Array.isArray(existing) ? existing.map(toYear) : []).forEach((y) => {
    if (isFinite(y) && Math.floor(y) === y && y >= 2000 && y <= (ok ? now + 1 : 9999) && out.indexOf(y) < 0) out.push(y);
  });
  return out.sort((a, b) => b - a);
}

/** 처음 화면·탭 건수에 셀 할 일인지: 시작일이 아직 안 된 연수(다음 학년도로 미리 등록한 것 등)는 빼고 목록에서만 보인다.
 *  시작일이 비었으면 그 연수 학년도의 3월 1일부터 할 일로 센다 */
export function startedBy(t: Pick<ITraining, 'start'> & { year?: number }, today: string): boolean {
  const from = t.start || (typeof t.year === 'number' && isFinite(t.year) ? `${t.year}-03-01` : '');
  return !from || from <= today;
}

/**
 * 낼 수 있는 날인가(U-24): 담당자가 적은 시작일 전에는 못 낸다.
 * 시작일을 비운 다음 학년도 연수는 미리 낼 수 있게 둔다(학년도 3월 1일로 막지 않음. 셈·알림은 startedBy)
 */
export function submitOpen(t: Pick<ITraining, 'start'>, today: string): boolean {
  return !t.start || t.start <= today;
}

/** 마감일이 그 학년도(3월 1일 ~ 다음 해 2월 말) 밖인지 */
export function endOutsideYear(end: string, year: number): boolean {
  return !!end && (end < `${year}-03-01` || end >= `${year + 1}-03-01`);
}

/** 학년도 종류: next = 다음 학년도(미리 등록), now = 올해, past = 지난 학년도 */
export function yearKind(year: number, thisYear: number): 'next' | 'now' | 'past' {
  return year > thisYear ? 'next' : year === thisYear ? 'now' : 'past';
}

/** 연수 번호(폴더 이름): 시각 + 계정 앞부분. 이름순 = 시간순 */
export function newTrainingId(email: string, now: Date = new Date()): string {
  const p = (n: number): string => String(n).padStart(2, '0');
  const t = `${now.getFullYear()}${p(now.getMonth() + 1)}${p(now.getDate())}-${p(now.getHours())}${p(now.getMinutes())}${p(now.getSeconds())}`;
  const r = Math.floor(Math.random() * 36 * 36 * 36)
    .toString(36)
    .padStart(3, '0');
  return `${t}-${safeName(lower(email).split('@')[0] || 'x').slice(0, 20)}-${r}`;
}

/** SharePoint 파일·폴더 이름에 쓸 수 있게(앞뒤 점·공백, 못 쓰는 글자, 너무 긴 이름) */
export function cleanName(s: string, max: number = 80): string {
  const t = s
    .replace(/[\\/:*?"<>|#%~&{}]/g, ' ')
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u001f]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^\.+|\.+$/g, '')
    .trim();
  const chars = Array.from(t);
  const cut = (chars.length > max ? chars.slice(0, max).join('').trim() : t).replace(/_vti_/gi, 'vti').replace(/\.+$/g, '').trim();
  // SharePoint가 받지 않는 이름(CON, AUX, COM1 …)
  if (/^(con|prn|aux|nul|com\d|lpt\d)$/i.test(cut)) return `${cut}_`;
  return cut || '이름 없음';
}

/** '3. 교원 성인지 연수' */
export function trainingFolderName(t: Pick<ITraining, 'no' | 'title'>): string {
  return `${t.no}. ${cleanName(t.title)}`;
}

export function certRootPath(): string {
  return envName(CERT_ROOT);
}

export function trainingFolderPath(t: Pick<ITraining, 'no' | 'title' | 'year' | 'deptName'>): string {
  return `${certRootPath()}/${t.year}학년도/${cleanName(t.deptName, 40)}/${trainingFolderName(t)}`;
}

/**
 * 부서 연수증 폴더 후보 경로: 이 학년도에 그 부서로 만든 연수 폴더의 윗 폴더(부서 이름을 바꿔도 예전 폴더 이름 그대로) →
 * 지금 부서 이름으로 만든 경로. 겹치지 않게
 */
export function deptFolderPaths(d: Pick<ITrainDept, 'id' | 'name'>, year: number, list: Pick<ITraining, 'deptId' | 'year' | 'no' | 'title' | 'deptName' | 'folderPath'>[]): string[] {
  const out: string[] = [];
  const add = (p: string): void => {
    if (p && out.indexOf(p) < 0) out.push(p);
  };
  for (const t of list) {
    if (t.deptId !== d.id || Number(t.year) !== year) continue;
    add((t.folderPath || trainingFolderPath(t)).replace(/\/[^/]+$/, ''));
  }
  add(`${certRootPath()}/${year}학년도/${cleanName(d.name, 40)}`);
  return out;
}

export function extOf(name: string): string {
  const m = /\.([a-z0-9]+)$/i.exec(name);
  return m ? m[1].toLowerCase() : '';
}

/** 저장할 파일 이름: '최가상_교원 성인지 연수.pdf', 두 번째부터 '_2' */
export function certFileName(label: string, title: string, ext: string, index: number): string {
  const base = `${cleanName(label, 30)}_${cleanName(title, 60)}`;
  return `${base}${index > 0 ? `_${index + 1}` : ''}.${ext || 'pdf'}`;
}

/** 파일 이름에 쓸 선생님 이름: 같은 이름이면 관리자가 정한 '김영수(국어)', 없으면 계정 앞부분을 괄호로 */
export function certLabel(me: { name: string; email: string }, teachers: { name: string; email: string }[], links: { name: string; email: string }[] = []): string {
  const m = lower(me.email);
  const link = links.find((l) => lower(l.email) === m);
  if (link && link.name) return link.name;
  const nm = (me.name || '').trim();
  const same = teachers.filter((t) => (t.name || '').trim() === nm && lower(t.email) !== m);
  return same.length ? `${me.name}(${m.split('@')[0]})` : me.name;
}

/** 올릴 파일 검사(문제가 있으면 까닭) */
export function checkCertFile(f: { name: string; size: number }): string | undefined {
  const ext = extOf(f.name);
  if (ext === 'heic' || ext === 'heif') return `${f.name}: 아이폰 사진(HEIC)은 올릴 수 없습니다. 연수증을 PDF로 받거나, 캡처(스크린샷)해서 올려 주세요.`;
  if (CERT_EXTS.indexOf(ext) < 0) return `${f.name}: PDF나 사진(jpg·png)만 올릴 수 있습니다.`;
  if (!f.size) return `${f.name}: 빈 파일입니다.`;
  if (f.size > CERT_MAX) return `${f.name}: 30MB보다 큽니다. 줄여서 올려 주세요.`;
  return undefined;
}

/** 번호(망가진 값은 0) */
function numNo(v: unknown): number {
  const n = Math.floor(Number(v));
  return isFinite(n) && n > 0 ? n : 0;
}

/** 다음 번호(부서 안에서 가장 큰 번호 + 1) */
export function nextNo(list: ITraining[], deptId: string): number {
  return list.filter((t) => t.deptId === deptId).reduce((m, t) => Math.max(m, numNo(t.no)), 0) + 1;
}

/** 연수 입력 검사 */
export function checkTraining(t: Pick<ITraining, 'title' | 'end' | 'start' | 'target' | 'people' | 'deptId' | 'link'>, today: string = isoDate()): string | undefined {
  if (!t.deptId) return '부서를 골라 주세요.';
  if (!t.title.trim()) return '연수 제목을 적어 주세요.';
  if (Array.from(t.title.trim()).length > TITLE_MAX) return `연수 제목은 ${TITLE_MAX}자까지 적을 수 있습니다.`;
  if (!/^\d{4}-\d{2}-\d{2}$/.test(t.end || '')) return '제출 마감일을 골라 주세요.';
  if (t.start && t.start > t.end) return '시작일이 마감일보다 늦습니다.';
  if (t.target === 'pick' && !(t.people || []).length) return '대상 선생님을 한 분 이상 골라 주세요.';
  if (t.link && t.link.trim() && !/^https?:\/\//i.test(t.link.trim())) return '연수 주소는 http:// 또는 https://로 시작해야 합니다.';
  return undefined;
}

// ---------------------------------------------------------------- 채팅 문구

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function periodText(t: ITraining): string {
  return t.start && t.start !== t.end ? `${dueLabel(t.start)} ~ ${dueLabel(t.end)}` : `${dueLabel(t.end)}까지`;
}

const FOOT = (app: string): string => `<p style="color:#888;font-size:12px">이 메시지는 ${esc(app)}에서 자동으로 보냈습니다.</p>`;

/** 안내·독촉 채팅. kind: notice = 안내, remind = 미제출 독촉, redo = 다시 제출 요청 */
export function trainingHtml(o: { t: ITraining; kind: 'notice' | 'remind' | 'redo'; name?: string; from: string; appName: string; link?: string; note?: string; reason?: string }): string {
  const { t } = o;
  const tag = t.required ? '필수' : '선택';
  const title = esc(excerpt(t.title, TITLE_MAX));
  const head =
    o.kind === 'notice'
      ? `📜 <b>[${esc(t.deptName)} ${tag} 연수 안내] ${title}</b>`
      : o.kind === 'remind'
        ? `⏰ <b>[연수증 제출 요청] ${title}</b>`
        : `↩️ <b>[연수증 다시 제출 요청] ${title}</b>`;
  const who = o.name ? `${esc(o.name)} 선생님, ` : '';
  const body =
    o.kind === 'notice'
      ? `${who}${esc(t.deptName)}에서 알려 드립니다. ${t.required ? '<b>꼭 들어야 하는 필수 연수</b>입니다.' : '희망하시는 분이 듣는 선택 연수입니다.'} 연수를 들은 뒤 <b>${dueLabel(t.end)}까지</b> 앱에서 연수증을 올려 주세요.`
      : o.kind === 'remind'
        ? isOverdue(t)
          ? `${who}아직 연수증이 제출되지 않았습니다. 마감(${dueLabel(t.end)})이 지났으니 <b>되도록 빨리</b> 연수를 듣고 앱에서 연수증을 올려 주세요.`
          : `${who}아직 연수증이 제출되지 않았습니다. <b>${dueLabel(t.end)}까지</b> 연수를 듣고 앱에서 연수증을 올려 주세요.`
        : `${who}${esc(o.from)} 선생님이 올리신 연수증을 다시 내 달라고 요청했습니다.${o.reason ? ` 까닭: ${esc(o.reason)}` : ''}`;
  const desc = o.kind === 'notice' && t.desc ? `<blockquote>${esc(excerpt(t.desc, 300)).replace(/\n/g, '<br>')}</blockquote>` : '';
  const note = o.note && o.note.trim() ? `<blockquote>${esc(excerpt(o.note, 300)).replace(/\n/g, '<br>')}</blockquote>` : '';
  const lines = [`🗓️ 기간: ${periodText(t)}`, t.link && /^https?:\/\//i.test(t.link.trim()) ? `🔗 <a href="${esc(t.link.trim())}">연수 바로 가기</a>` : ''].filter(Boolean).join('<br>');
  return [
    `<p>${head}</p>`,
    `<p>${body}</p>`,
    desc,
    note,
    `<p>${lines}</p>`,
    o.link ? `<p><a href="${esc(o.link)}">👉 연수증 올리기</a></p>` : '<p>앱의 <b>연수증 제출</b>에서 올려 주세요.</p>',
    FOOT(o.appName)
  ].join('');
}

// ---------------------------------------------------------------- 예약 독촉(예약 알림 목록)

export const REMIND_PREFIX = '연수|';

export function remindTitle(trainingId: string, email: string): string {
  return `${REMIND_PREFIX}${trainingId}|${lower(email)}`;
}

export function parseTrainRemind(title: string | undefined): { id: string; email: string } | undefined {
  const m = /^연수\|([^|]+)\|(.+)$/.exec((title || '').trim());
  return m ? { id: m[1], email: m[2] } : undefined;
}

/** 알림 날: 마감 n일 전(주말이면 그 앞 금요일). 오늘과 그 앞은 뺀다(오늘 아침 알림은 이미 지났을 수 있음) */
export function remindDays(end: string, today: string = isoDate(), befores: number[] = REMIND_BEFORE): string[] {
  const out: string[] = [];
  // 망가진 마감일('abc')은 'NaN-NaN-NaN'이 글자 비교로 끼어들지 않게 처음부터 뺀다
  if (!/^\d{4}-\d{2}-\d{2}$/.test(end || '') || !isFinite(new Date(`${end}T00:00:00`).getTime())) return out;
  for (const n of befores) {
    const d = new Date(`${end}T00:00:00`);
    d.setDate(d.getDate() - n);
    while (d.getDay() === 0 || d.getDay() === 6) d.setDate(d.getDate() - 1);
    const s = isoDate(d);
    if (s > today && s <= end && out.indexOf(s) < 0) out.push(s);
  }
  return out.sort();
}

/** 'x_옛 제목_2.pdf' → 'x_새 제목_2.pdf'. 끝부분('_제목', '_번호', 확장자)만 맞춰 바꾼다. 맞지 않으면 undefined */
export function renamedCert(name: string, oldPart: string, newPart: string): string | undefined {
  const ext = /\.[a-z0-9]+$/i.exec(name);
  if (!ext) return undefined;
  const base = name.slice(0, -ext[0].length);
  // '_번호'가 붙은 꼴을 먼저 본다(제목이 '2'처럼 숫자로 끝나면 'x_2_2'를 'x_2' + '_2'로 잘못 자르지 않게)
  const idx = /_\d+$/.exec(base);
  if (idx && base.slice(0, -idx[0].length).endsWith(oldPart)) return `${base.slice(0, -idx[0].length - oldPart.length)}${newPart}${idx[0]}${ext[0]}`;
  if (base.endsWith(oldPart)) return `${base.slice(0, -oldPart.length)}${newPart}${ext[0]}`;
  return undefined;
}

// ---------------------------------------------------------------- 저장소

function jsonBuf(obj: unknown): ArrayBuffer {
  const b = new TextEncoder().encode(JSON.stringify(obj, undefined, 2));
  return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
}

export const GONE_MSG = "담당자가 지운 연수입니다. 연수 화면 위 '🔄 새로 고침'을 눌러 주세요.";
export function isGone(e: unknown): boolean {
  return !!e && (e as { gone?: boolean }).gone === true;
}
const goneError = (): Error => Object.assign(new Error(GONE_MSG), { gone: true });

/** 망가진 JSON(읽기는 됐지만 해석이 안 됨) */
const isBroken = (e: unknown): boolean => e instanceof SyntaxError || (!!e && (e as Error).name === 'SyntaxError');

const arr = <X>(v: X[] | undefined): X[] => (Array.isArray(v) ? v.filter((x) => !!x && typeof x === 'object') : []);

/** 손으로 고쳤거나 망가진 연수.json도 화면이 멈추지 않게 모양을 맞춘다 */
export function cleanTraining(t: ITraining): ITraining {
  return {
    ...t,
    // 학년도가 글자('2026')로 적혀 있어도 숫자로(화면의 '다른 학년도' 표시·번호 세기가 맞게)
    year: Number(t.year) || t.year,
    no: numNo(t.no) || 1,
    end: typeof t.end === 'string' ? t.end : '',
    target: t.target === 'pick' ? 'pick' : 'all',
    people: t.people === undefined ? undefined : arr(t.people),
    exempt: arr(t.exempt),
    files: t.files === undefined ? undefined : arr(t.files),
    remindDates: t.remindDates === undefined ? undefined : (Array.isArray(t.remindDates) ? t.remindDates : []).filter((d) => typeof d === 'string')
  };
}

/** 제출 기록 모양 맞추기(파일 목록이 망가졌으면 빈 목록) */
function cleanSub(x: ISubmission | undefined): ISubmission | undefined {
  if (!x || typeof x !== 'object') return undefined;
  return { ...x, files: arr(x.files).filter((f) => typeof f.id === 'string' && typeof f.name === 'string') };
}

const listCache: { [k: string]: { at: number; p: Promise<{ items: ITrainState[]; failed: number }> } } = {};

/** 목록 캐시 비우기(시험용) */
export function clearTrainingCache(): void {
  Object.keys(listCache).forEach((k) => delete listCache[k]);
}

export class TrainingStore {
  constructor(
    private graph: Graph,
    private loc: IStoreLocation,
    /** 연수증 파일이 들어갈 문서 라이브러리 */
    private certDriveId: string
  ) {}

  /** 확인·다시 요청을 쓸 수 있는 분(정하지 않으면 지금 읽은 학교 설정의 관리자·부서 담당자: reviewersOf) */
  public reviewers?: (t: ITraining) => string[] | undefined;

  /** 권한 명단 판 기록(정하지 않으면 roleStatus를 보고 읽음). 'hold' = 지금 명단을 믿을 수 없어 판정 보류 */
  public history?: () => Promise<IRoleHistory | 'hold' | undefined>;

  private async roleHistory(): Promise<IRoleHistory | 'hold' | undefined> {
    if (this.history) return this.history();
    const st = roleStatus();
    if (st.kind === 'unread') return undefined;
    if (st.kind !== 'record') return 'hold';
    const origin = st.origin.map((p) => lower(p.email)).filter((x) => !!x);
    return (await cachedRoleHistory(this.graph, this.loc, { mails: origin }, (st.handover && st.handover.pastOrigins) || [])) || 'hold';
  }

  private async item(rel: string): Promise<IDriveItem | undefined> {
    if (this.loc.folderId) return this.graph.childAt(this.loc.driveId, this.loc.folderId, rel);
    return this.graph.getItemByPath(this.loc.driveId, `${this.loc.path}/${rel}`);
  }

  private async readJsonItem<T>(it: IDriveItem): Promise<T | undefined> {
    const buf = await this.graph.downloadItem(it, this.loc.driveId);
    if (!(buf instanceof ArrayBuffer)) return buf as T;
    const text = new TextDecoder('utf-8').decode(buf).trim();
    return text ? (JSON.parse(text) as T) : undefined;
  }

  private yearDir(year: number): string {
    return `${TRAIN_DIR}/${year}학년도`;
  }

  /**
   * 한 연수 폴더 읽기. year = 이 폴더가 들어 있는 학년도: 연수.json의 학년도가 비었거나 글자이거나
   * 다른 학년도에서 옮겨 온 것이면 폴더의 학년도로 맞춘다(쓰기가 다른 학년도 폴더로 가지 않게)
   */
  public async read(folder: IDriveItem, year?: number): Promise<ITrainState | undefined> {
    const kids = await this.graph.listChildren(this.loc.driveId, folder.id);
    const meta = kids.find((k) => k.name === META);
    if (!meta) return undefined;
    let t: ITraining | undefined;
    try {
      t = await this.readJsonItem<ITraining>(meta);
    } catch (e) {
      // 망가진 연수.json은 건너뛴다(네트워크 오류만 '읽지 못함'으로 센다. 그러지 않으면 새 연수를 영영 만들 수 없음)
      if (isBroken(e)) return undefined;
      throw e;
    }
    if (!t || typeof t !== 'object' || !t.id || typeof t.title !== 'string' || !t.title) return undefined;
    const subs: ISubMark[] = [];
    const oks: ISubMark[] = [];
    const redos: ISubMark[] = [];
    for (const k of kids) {
      const at = k.lastModifiedDateTime || '';
      const by = lower(k.lastModifiedBy && k.lastModifiedBy.user && k.lastModifiedBy.user.email) || undefined;
      const s = markOf(SUB_PREFIX, k.name);
      if (s) subs.push({ email: s, at });
      const o = markOf(OK_PREFIX, k.name);
      if (o) oks.push({ email: o, at, by });
      const r = markOf(REDO_PREFIX, k.name);
      if (r) redos.push({ email: r, at, by });
    }
    const clean = cleanTraining(t);
    const state = { t: year !== undefined && isFinite(year) ? { ...clean, year } : clean, subs, oks, redos, folderItemId: folder.id };
    const reviewers = this.reviewers ? this.reviewers(state.t) : reviewersOf(state.t);
    // 지금 담당자가 아닌 분이 쓴 표시만 권한 명단 판 기록에서 그때 역할을 본다(보통은 없음, R2C-2)
    const todo = reviewsToCheck(state, reviewers);
    const verdicts: { [key: string]: PastVerdict | undefined } = {};
    if (todo.length) {
      const h = await this.roleHistory().catch((): 'hold' => 'hold');
      for (const x of todo) verdicts[reviewKey(x.kind, x.m.email)] = await pastVerdict(h, state.t.deptId, x.m).catch((): PastVerdict => 'hold');
    }
    return trustReviews(state, reviewers, verdicts);
  }

  private cacheKey(year: number): string {
    return `${this.loc.driveId}|${this.loc.folderId || this.loc.path}|${year}`;
  }

  /** 쓴 뒤에는 캐시를 버린다(처음 화면이 낸 연수를 몇 분 동안 '미제출'로 보이지 않게) */
  private drop(year: number): void {
    delete listCache[this.cacheKey(year)];
  }

  /** 처음 화면처럼 자주 여는 곳: 몇 분 안에 읽은 목록이 있으면 그대로 */
  public listCached(year: number, maxAgeMs: number = 3 * 60 * 1000): Promise<{ items: ITrainState[]; failed: number }> {
    const c = listCache[this.cacheKey(year)];
    if (c && Date.now() - c.at < maxAgeMs) return c.p;
    return this.list(year);
  }

  /**
   * 이 학년도 연수 + 지난 학년도에 등록했지만 마감이 이 학년도(3월 1일 이후)이고 마감하지 않은 연수
   * + 다음 학년도로 미리 등록한 마감하지 않은 연수.
   * 2월에 등록한 신학기 연수가 3월에 '내 연수'·처음 화면에서 사라지지 않고, 미리 등록한 연수도 바로 보이게
   */
  public async listOpen(year: number, cached: boolean = false): Promise<{ items: ITrainState[]; failed: number }> {
    const get = (y: number): Promise<{ items: ITrainState[]; failed: number }> => (cached ? this.listCached(y) : this.list(y));
    // 앞뒤 학년도는 몇 분 안에 읽은 것이 있으면 그대로(올해 화면을 새로 고칠 때마다 다시 읽지 않게). 못 읽으면 1건 실패로 센다
    const side = (y: number): Promise<{ items: ITrainState[]; failed: number }> => this.listCached(y).catch(() => ({ items: [] as ITrainState[], failed: 1 }));
    const [a, b, c] = await Promise.all([get(year), side(year - 1), side(year + 1)]);
    const from = `${year}-03-01`;
    const has = (id: string, l: ITrainState[]): boolean => l.some((y) => y.t.id === id);
    const carry = b.items.filter((x) => !x.t.closed && x.t.end >= from && !has(x.t.id, a.items));
    const ahead = c.items.filter((x) => !x.t.closed && !has(x.t.id, a.items) && !has(x.t.id, carry));
    const sideFailed = (r: { items: ITrainState[]; failed: number }): number => (r.items.length ? 0 : r.failed);
    return { items: a.items.concat(carry, ahead), failed: a.failed + sideFailed(b) + sideFailed(c) };
  }

  /** 이 학년도 연수 모두. failed = 읽지 못한 연수 수 */
  public list(year: number): Promise<{ items: ITrainState[]; failed: number }> {
    const k = this.cacheKey(year);
    const p = this.listNow(year);
    listCache[k] = { at: Date.now(), p };
    p.catch(() => {
      if (listCache[k] && listCache[k].p === p) delete listCache[k];
    });
    return p;
  }

  private async listNow(year: number): Promise<{ items: ITrainState[]; failed: number }> {
    const root = await this.item(this.yearDir(year));
    if (!root) return { items: [], failed: 0 };
    const fs = (await this.graph.listChildren(this.loc.driveId, root.id)).filter((x) => !!x.folder);
    let failed = 0;
    const read = await pool(fs, 6, (f) =>
      this.read(f, year).catch(() => {
        failed++;
        return undefined;
      })
    );
    return { items: read.filter((x): x is ITrainState => !!x), failed };
  }

  /** 있는 학년도(최근 것부터) */
  public async years(): Promise<number[]> {
    const root = await this.item(TRAIN_DIR);
    if (!root) return [];
    const kids = await this.graph.listChildren(this.loc.driveId, root.id);
    return kids
      .map((k) => /^(\d{4})학년도$/.exec(k.name))
      .filter((m): m is RegExpExecArray => !!m)
      .map((m) => Number(m[1]))
      .sort((a, b) => b - a);
  }

  public async reload(t: Pick<ITraining, 'id' | 'year'>): Promise<ITrainState | undefined> {
    const f = await this.item(`${this.yearDir(t.year)}/${t.id}`);
    return f ? this.read(f, Number(t.year)) : undefined;
  }

  /**
   * 이 연수의 연수증 파일을 올린 분·관리자·그 부서 담당자만 보게 맞춘다(U-4, 사이트 소유자만 됨).
   * 이미 잠긴 파일도 담당자·관리자가 바뀌었으면 다시 맞춘다(R1F-16: 새 담당자는 열고 떠난 담당자는 빠지게).
   * 웹 버전에서만(SharePoint 권한 API 토큰이 필요). 아직 폴더가 없으면 할 일 없음
   */
  public async secureCerts(t: ITraining, reviewers: string[] | undefined = reviewersOf(t)): Promise<ICertSyncResult | undefined> {
    if (!t.folderId || !this.graph.canAskScopes) return undefined;
    // 권한 명단을 믿을 수 없으면 syncCertFiles가 아무것도 바꾸지 않고 안내만 돌려준다(R2F-1)
    return syncCertFiles(
      { call: (m, p, b) => this.graph.call(m, p, b), sp: (u, m, p, b) => this.graph.sp(u, m, p, b) },
      this.certDriveId,
      t.folderId,
      reviewers || [],
      appGrantStore(this.graph, this.loc)
    );
  }

  /** 연수증 폴더 만들기(있으면 그대로). 폴더 id·주소를 돌려준다 */
  public async ensureCertFolder(t: ITraining): Promise<{ folderId: string; folderUrl: string; folderPath: string }> {
    if (t.folderId) {
      try {
        const it = await this.graph.call<IDriveItem>('GET', `/drives/${this.certDriveId}/items/${t.folderId}?$select=id,webUrl,name,folder`);
        if (it && it.folder) return { folderId: it.id, folderUrl: it.webUrl, folderPath: t.folderPath || trainingFolderPath(t) };
      } catch (e) {
        if (!isStatus(e, 404)) throw e;
      }
    }
    const path = trainingFolderPath(t);
    const f = await this.graph.ensureFolder(this.certDriveId, path);
    return { folderId: f.id, folderUrl: f.webUrl, folderPath: path };
  }

  /**
   * 새 연수(폴더까지 만든 뒤 저장). 번호는 저장 직전에 서버 목록으로 다시 정하고,
   * 지운 연수가 남긴 같은 이름 폴더가 있으면 번호를 올려 다른 연수의 연수증과 섞이지 않게 한다.
   */
  public async create(t: ITraining): Promise<ITrainState> {
    const rel = `${this.yearDir(t.year)}/${t.id}/${META}`;
    if (await this.item(rel)) throw new Error('같은 번호의 연수가 이미 있습니다. 다시 저장해 주세요.');
    const now = await this.list(t.year);
    if (now.failed) throw new Error('연수 목록을 다 읽지 못해 번호를 정할 수 없습니다. 잠시 뒤 다시 해 주세요.');
    let no = Math.max(t.no || 1, nextNo(now.items.map((x) => x.t), t.deptId));
    for (let i = 0; i < 50; i++, no++) {
      if (!(await this.graph.getItemByPath(this.certDriveId, trainingFolderPath({ ...t, no })))) break;
    }
    const f = await this.ensureCertFolder({ ...t, no, folderId: undefined });
    const next = { ...t, no, ...f };
    await writeJson(this.graph, this.loc, rel, next);
    this.drop(t.year);
    return { t: next, subs: [], oks: [], redos: [] };
  }

  /**
   * 최신 연수를 다시 읽어 fn으로 바꾼 뒤 저장(그사이 다른 담당자가 바꾼 것을 되돌리지 않게, eTag로 막음).
   * fn이 undefined면 저장하지 않는다.
   */
  public async patch(
    ref: Pick<ITraining, 'id' | 'year'>,
    fn: (latest: ITraining, afterUnknown: boolean) => ITraining | undefined
  ): Promise<ITrainState> {
    const rel = `${this.yearDir(ref.year)}/${ref.id}/${META}`;
    /** 앞 저장이 결과를 모르게 끝남(R15C-4): 늦게라도 들어갔으면 fn을 한 번 더 적용하지 않는다(첨부가 두 번 붙지 않게) */
    let pending: string | undefined;
    let lastUnknown: unknown;
    for (let attempt = 0; attempt < 5; attempt++) {
      const meta = await this.item(rel);
      if (!meta) throw goneError();
      const cur = await this.reload(ref);
      if (!cur) throw goneError();
      if (pending !== undefined && JSON.stringify(cur.t) === pending) {
        this.drop(ref.year);
        return cur;
      }
      // afterUnknown(R16C-8): 앞 저장이 결과를 모르게 끝난 뒤 다시 적용함. '이미 됨'이 내 앞 저장 때문일 수 있다
      const next = fn(cur.t, pending !== undefined);
      if (!next) return cur;
      try {
        let guarded = !!meta.eTag;
        if (guarded)
          try {
            // 판을 건 저장은 저절로 다시 보내지 않는다(R15C-4: 들어간 뒤 502면 다시 보낸 저장이 412가 되어 fn을 두 번 적용)
            await this.graph.call('PUT', `/drives/${this.loc.driveId}/items/${meta.id}/content`, jsonBuf(next), { 'If-Match': meta.eTag as string }, undefined, undefined, {
              noRetry: true
            });
          } catch (e) {
            if (!isStatus(e, 400)) throw e;
            guarded = false;
          }
        if (!guarded) await writeJson(this.graph, this.loc, rel, next);
        this.drop(ref.year);
        return { ...cur, t: next };
      } catch (e) {
        if (meta.eTag && outcomeUnknown(e)) {
          pending = JSON.stringify(next);
          lastUnknown = e;
          await readbackSleep(0);
          continue;
        }
        if (isStatus(e, 412)) {
          lastUnknown = undefined;
          await new Promise((resolve) => setTimeout(resolve, 100 + Math.random() * 300));
          continue;
        }
        throw e;
      }
    }
    if (lastUnknown) throw lastUnknown;
    throw new Error('다른 화면에서 같은 연수를 동시에 고치고 있습니다. 잠시 뒤 다시 해 주세요.');
  }

  /** 공문 첨부 올리기 */
  public async uploadAttachment(t: Pick<ITraining, 'id' | 'year'>, name: string, data: ArrayBuffer): Promise<{ name: string; url: string; size: number }> {
    const rel = `${this.yearDir(t.year)}/${t.id}/첨부/${safeName(name)}`;
    const it = this.loc.folderId
      ? await this.graph.uploadIn(this.loc.driveId, this.loc.folderId, rel, data, 'rename')
      : await this.graph.upload(this.loc.driveId, `${this.loc.path}/${rel}`, data, 'rename');
    return { name: it.name, url: it.webUrl, size: data.byteLength };
  }

  /** 내 제출 기록 */
  public async mySubmission(t: Pick<ITraining, 'id' | 'year'>, email: string): Promise<ISubmission | undefined> {
    const it = await this.item(`${this.yearDir(t.year)}/${t.id}/${subFile(email)}`);
    return it ? cleanSub(await this.readJsonItem<ISubmission>(it)) : undefined;
  }

  /** 내 제출 기록: 망가진 기록은 없는 것으로(새로 내거나 취소할 수 있게). 네트워크 오류는 그대로 던진다 */
  private async mySubmissionSafe(t: Pick<ITraining, 'id' | 'year'>, email: string): Promise<ISubmission | undefined> {
    try {
      return await this.mySubmission(t, email);
    } catch (e) {
      if (isBroken(e)) return undefined;
      throw e;
    }
  }

  /** 다시 제출 요청 내용(까닭) */
  public async redoNote(t: Pick<ITraining, 'id' | 'year'>, email: string): Promise<{ reason?: string; by?: string; at?: string } | undefined> {
    const it = await this.item(`${this.yearDir(t.year)}/${t.id}/${redoFile(email)}`);
    return it ? this.readJsonItem(it) : undefined;
  }

  /**
   * 연수증 내기. 새 파일을 올린 뒤(같은 이름이면 바꿔 씀) 예전 제출에서 이번에 쓰지 않은 파일은 지운다.
   * mode add = 예전 파일에 더 붙이기.
   */
  public async submit(
    t: ITraining,
    me: { name: string; email: string; label: string },
    /** data는 올릴 때 하나씩 읽게 함수로 줘도 된다(큰 파일 여러 개를 한꺼번에 메모리에 올리지 않게) */
    files: { name: string; data: ArrayBuffer | (() => Promise<ArrayBuffer>) }[],
    mode: 'replace' | 'add',
    onStep?: (done: number, total: number) => void
  ): Promise<{ state: ITrainState; sub: ISubmission }> {
    if (!files.length) throw new Error('올릴 연수증 파일을 골라 주세요.');
    for (const f of files) {
      const ext = extOf(f.name);
      if (CERT_EXTS.indexOf(ext) < 0) throw new Error(checkCertFile({ name: f.name, size: 1 }) || `${f.name}: PDF나 사진(jpg·png)만 올릴 수 있습니다.`);
    }
    const fresh = await this.reload(t);
    if (!fresh) throw goneError();
    if (fresh.t.closed) throw new Error('담당자가 마감한 연수라 더는 낼 수 없습니다. 담당자에게 문의해 주세요.');
    // 시작일 전에는 낼 수 없다(U-24: 화면과 같은 규칙)
    if (!submitOpen(fresh.t, isoDate())) throw new Error(NOT_STARTED_MSG(fresh.t));
    // 예전 기록을 읽지 못했는데 없는 것으로 치면, 붙이기에서 낸 파일이 기록에서 빠지고 바꿔 내기에서 옛 파일이 남는다
    const prev = await this.mySubmissionSafe(t, me.email);
    const folder = await this.ensureCertFolder(fresh.t);
    if (folder.folderId !== fresh.t.folderId) {
      // 연수증 폴더가 지워졌거나 옮겨져 새로 만들었으면 연수에 적어 둔다(다른 분도 새 폴더로)
      await this.patch(t, (l) => ({ ...l, ...folder })).catch(() => undefined);
    }
    const keep = mode === 'add' && prev ? prev.files.slice() : [];
    if (keep.length + files.length > CERT_FILES_MAX) throw new Error(`연수증은 한 연수에 ${CERT_FILES_MAX}개까지 낼 수 있습니다. 낸 파일을 지우고 새로 내 주세요.`);
    // 예전 파일은 덮어쓰지 않고 새 이름으로 올린 뒤, 기록까지 쓰고 나서 지운다(U-26: 중간에 실패해도 옛 연수증이 남게)
    const mine: string[] = [];
    const used = keep.map((f) => f.name.toLowerCase());
    const out: ICertFile[] = keep.slice();
    const added: string[] = [];
    // 올릴 때 이미 있던 이름(다른 분 파일·내 옛 파일). 옛 파일을 지운 뒤 이름을 되돌릴 때 건너뛴다
    const taken: string[] = [];
    let i = 0;
    try {
      for (const f of files) {
        const data = typeof f.data === 'function' ? await f.data() : f.data;
        if (!data || !data.byteLength) throw new Error(`${f.name}: 빈 파일입니다.`);
        if (data.byteLength > CERT_MAX) throw new Error(`${f.name}: 30MB보다 큽니다. 줄여서 올려 주세요.`);
        // 몇 번째 연수증인지로 번호를 붙인다(화면 미리 보기와 같게). 겹치면 다음 번호
        let idx = out.length;
        let it: IDriveItem | undefined;
        for (let tries = 0; !it && tries < 30; tries++, idx++) {
          const name = certFileName(me.label, fresh.t.title, extOf(f.name), idx);
          if (used.indexOf(name.toLowerCase()) >= 0) continue;
          const own = mine.indexOf(name.toLowerCase()) >= 0;
          try {
            it = await this.graph.uploadIn(this.certDriveId, folder.folderId, name, data, own ? 'replace' : 'fail');
            used.push(name.toLowerCase());
            if (!own) added.push(it.id);
          } catch (e) {
            // 같은 이름 파일이 이미 있음(같은 이름 선생님, 직접 넣은 파일, 바꿔 내기 전 내 옛 파일) → 다음 번호
            if (!isStatus(e, 409)) throw e;
            taken.push(name.toLowerCase());
          }
        }
        if (!it) throw new Error('같은 이름 파일이 너무 많아 올리지 못했습니다. 담당자에게 문의해 주세요.');
        out.push({ id: it.id, name: it.name, size: data.byteLength });
        i++;
        if (onStep) onStep(i, files.length);
      }
    } catch (e) {
      // 이번에 새로 올린 파일은 기록 없이 남지 않게 지운다(예전 파일을 바꿔 쓴 것은 그대로)
      for (const id of added) await this.deleteCert(id).catch(() => undefined);
      throw e;
    }
    const sub: ISubmission = { email: lower(me.email), name: me.name, files: out, at: new Date().toISOString() };
    try {
      await writeJson(this.graph, this.loc, `${this.yearDir(t.year)}/${t.id}/${subFile(me.email)}`, sub);
    } catch (e) {
      // 기록을 못 남겼으면 새로 올린 파일도 지운다(기록 없는 파일이 폴더에 남지 않게)
      for (const id of added) await this.deleteCert(id).catch(() => undefined);
      throw e;
    }
    // 이번에 쓰지 않은 예전 파일 지우기(같은 이름으로 바꿔 쓴 것은 그대로)
    if (mode === 'replace' && prev) {
      const ids = out.map((x) => x.id);
      const gone: string[] = [];
      for (const old of prev.files)
        if (ids.indexOf(old.id) < 0)
          try {
            await this.deleteCert(old.id);
            gone.push(old.name.toLowerCase());
          } catch {
            // 못 지운 옛 파일은 그대로 둔다(이름도 그대로 막혀 있음)
          }
      // 옛 파일 때문에 '_2' 같은 새 이름으로 올렸으면, 옛 파일을 지운 뒤 이름 규칙대로 되돌린다(못 바꾸면 새 이름 그대로)
      const tidy = gone.length ? await this.tidyCertNames(out, me.label, fresh.t.title, taken.filter((n) => gone.indexOf(n) < 0)) : undefined;
      if (tidy) {
        out.splice(0, out.length, ...tidy);
        await writeJson(this.graph, this.loc, `${this.yearDir(t.year)}/${t.id}/${subFile(me.email)}`, sub).catch(() => undefined);
      }
    }
    this.drop(t.year);
    const after = (await this.reload(t).catch(() => undefined)) || fresh;
    return { state: after, sub };
  }

  /**
   * 바꿔 내기에서 옛 파일을 피해 붙은 번호를 앞 번호로 되돌린다(U-26). 하나라도 바꿨으면 바뀐 목록, 아니면 undefined.
   * 다른 분 파일 이름(taken)·이번 파일끼리 겹치는 이름은 건너뛰고, 그 이름이 그사이 생겼으면(409) 다음 번호
   */
  private async tidyCertNames(files: ICertFile[], label: string, title: string, taken: string[]): Promise<ICertFile[] | undefined> {
    const res: ICertFile[] = files.slice();
    let changed = false;
    for (let k = 0; k < res.length; k++) {
      const f = res[k];
      const ext = extOf(f.name);
      for (let idx = k; idx < k + 30; idx++) {
        const name = certFileName(label, title, ext, idx);
        const low = name.toLowerCase();
        if (low === f.name.toLowerCase()) break;
        if (taken.indexOf(low) >= 0 || res.some((o) => o.name.toLowerCase() === low)) continue;
        const it = await this.graph
          .call<IDriveItem>('PATCH', `/drives/${this.certDriveId}/items/${f.id}`, { name, '@microsoft.graph.conflictBehavior': 'fail' })
          .catch((e) => (isStatus(e, 409) ? 'taken' : undefined));
        if (it === 'taken') continue;
        if (it && it.name === name) {
          res.splice(k, 1, { ...f, id: it.id || f.id, name });
          changed = true;
        }
        break;
      }
    }
    return changed ? res : undefined;
  }

  /** 제출 취소: 파일과 기록을 지운다. 지우지 못한 파일이 있으면 그 파일만 기록에 남기고 알린다 */
  public async withdraw(t: ITraining, email: string): Promise<ITrainState | undefined> {
    const fresh = await this.reload(t);
    if (!fresh) throw goneError();
    if (fresh.t.closed) throw new Error('담당자가 마감한 연수라 취소할 수 없습니다. 담당자에게 문의해 주세요.');
    // 담당자가 확인을 마친 제출은 취소할 수 없다(U-27: 담당자 모르게 확인 완료 기록이 사라지지 않게)
    if (statusOf(fresh, email) === 'ok') throw new Error(WITHDRAW_AFTER_OK_MSG);
    const prev = await this.mySubmissionSafe(t, email);
    const left: ICertFile[] = [];
    if (prev)
      for (const f of prev.files)
        try {
          await this.deleteCert(f.id);
        } catch {
          left.push(f);
        }
    const rel = `${this.yearDir(t.year)}/${t.id}/${subFile(email)}`;
    if (left.length && prev) {
      await writeJson(this.graph, this.loc, rel, { ...prev, files: left });
      throw new Error(`연수증 ${left.length}개를 지우지 못했습니다. 잠시 뒤 다시 취소해 주세요.`);
    }
    const it = await this.item(rel);
    if (it)
      try {
        await this.graph.call('DELETE', `/drives/${this.loc.driveId}/items/${it.id}`);
      } catch (e) {
        // 다른 탭에서 먼저 취소함
        if (!isStatus(e, 404)) throw e;
      }
    this.drop(t.year);
    return this.reload(t);
  }

  private async deleteCert(id: string): Promise<void> {
    try {
      await this.graph.call('DELETE', `/drives/${this.certDriveId}/items/${id}`);
    } catch (e) {
      if (!isStatus(e, 404)) throw e;
    }
  }

  /** 부서 연수증 폴더 열기 주소: 후보 경로 중 처음 있는 폴더. 없으면 undefined */
  public async deptFolderUrl(paths: string[]): Promise<string | undefined> {
    for (const p of paths) {
      const it = await this.graph.getItemByPath(this.certDriveId, p);
      if (it && it.folder && it.webUrl) return it.webUrl;
    }
    return undefined;
  }

  /** 연수증 파일 정보(열기 주소). 지워졌으면 undefined */
  public async certItem(id: string): Promise<IDriveItem | undefined> {
    try {
      return await this.graph.call<IDriveItem>('GET', `/drives/${this.certDriveId}/items/${id}?$select=id,name,webUrl,size,file,@microsoft.graph.downloadUrl`);
    } catch (e) {
      if (isStatus(e, 404)) return undefined;
      throw e;
    }
  }

  /**
   * 담당자 확인: ok = 확인 완료, redo = 다시 제출 요청, undefined = 확인 지우기.
   * seenAt = 화면에서 본 제출 시각. 그사이 선생님이 다시 냈으면 확인하지 않고 알린다.
   * 새 판정을 먼저 쓰고 반대 판정을 지운다(중간에 끊겨도 '확인 완료'가 '제출'로 떨어지지 않게).
   */
  public async review(
    t: ITraining,
    email: string,
    state: 'ok' | 'redo' | undefined,
    by: string,
    reason?: string,
    seenAt?: string,
    /** 확인한 분 메일·그때 역할(파일에 적어 담당자가 바뀌어도 이 확인을 인정하게, R1F-15) */
    who?: { email: string; role: 'admin' | 'manager' }
  ): Promise<ITrainState> {
    if (state && who && lower(who.email) === lower(email)) throw new Error(SELF_REVIEW_MSG);
    const dir = `${this.yearDir(t.year)}/${t.id}`;
    const fresh = await this.reload(t);
    if (!fresh) throw goneError();
    if (state && seenAt !== undefined && submittedAt(fresh, email) !== seenAt)
      throw Object.assign(new Error('그사이 선생님이 연수증을 다시 냈거나 취소했습니다. 새로 읽었으니 다시 확인해 주세요.'), { changed: true, state: fresh });
    /** notAfter: 이 시각보다 나중에 쓴 판정은 지우지 않는다(두 담당자가 동시에 '확인'·'다시 요청'을 눌러도 둘 다 사라지지 않게) */
    const del = async (rel: string, notAfter?: number): Promise<void> => {
      const it = await this.item(`${dir}/${rel}`);
      if (!it) return;
      if (notAfter !== undefined && timeOf(it.lastModifiedDateTime) > notAfter) return;
      try {
        await this.graph.call('DELETE', `/drives/${this.loc.driveId}/items/${it.id}`);
      } catch (e) {
        if (!isStatus(e, 404)) throw e;
      }
    };
    let mine: number | undefined;
    if (state) {
      const rel = `${dir}/${state === 'ok' ? okFile(email) : redoFile(email)}`;
      const body: IReviewBody = { by, at: new Date().toISOString(), reason: reason || '', forSubAt: seenAt || '' };
      if (who) {
        body.byEmail = lower(who.email);
        body.role = who.role;
      }
      await writeJson(this.graph, this.loc, rel, body);
      const w = await this.item(rel).catch(() => undefined);
      mine = w && isFinite(timeOf(w.lastModifiedDateTime)) ? timeOf(w.lastModifiedDateTime) : undefined;
    }
    if (state !== 'ok') await del(okFile(email), mine);
    if (state !== 'redo') await del(redoFile(email), mine);
    this.drop(t.year);
    const s = await this.reload(t);
    if (!s) throw goneError();
    return s;
  }

  /** 제출한 분의 기록(담당자가 파일을 열 때) */
  public async submissionOf(t: ITraining, email: string): Promise<ISubmission | undefined> {
    return this.mySubmission(t, email);
  }

  /** 연수증 폴더의 파일 모두(zip 받기) */
  public async certFiles(t: ITraining): Promise<IDriveItem[]> {
    if (!t.folderId) return [];
    try {
      const list = await this.graph.listChildren(this.certDriveId, t.folderId);
      return list.filter((x) => !!x.file);
    } catch (e) {
      if (isStatus(e, 404)) return [];
      throw e;
    }
  }

  public async download(it: IDriveItem): Promise<ArrayBuffer> {
    return this.graph.downloadItem(it, this.certDriveId);
  }

  /**
   * 제목이 바뀌면 연수증 폴더 이름과 이미 낸 파일 이름도 바꾼다('_옛 제목' → '_새 제목').
   * folder = 바뀐 폴더 주소(연수에 다시 적을 것), folderFailed = 폴더 이름을 못 바꿈, failed = 못 바꾼 파일 수.
   * 제출 기록의 파일 이름도 새 이름으로 고친다. me = 지금 고치는 분 메일.
   */
  public async renameCerts(t: ITraining, oldTitle: string, me?: string): Promise<{ failed: number; folderFailed: boolean; listFailed?: boolean; folder?: { folderUrl: string; folderPath: string } }> {
    if (!t.folderId) return { failed: 0, folderFailed: false };
    let failed = 0;
    let folderFailed = false;
    let folder: { folderUrl: string; folderPath: string } | undefined;
    try {
      const it = await this.graph.call<IDriveItem>('PATCH', `/drives/${this.certDriveId}/items/${t.folderId}`, { name: trainingFolderName(t), '@microsoft.graph.conflictBehavior': 'rename' });
      if (it && it.webUrl) folder = { folderUrl: it.webUrl, folderPath: trainingFolderPath(t).replace(/[^/]+$/, it.name || trainingFolderName(t)) };
    } catch (e) {
      if (!isStatus(e, 404)) folderFailed = true;
    }
    const oldPart = `_${cleanName(oldTitle, 60)}`;
    const newPart = `_${cleanName(t.title, 60)}`;
    if (oldPart === newPart) return { failed, folderFailed, folder };
    let listFailed = false;
    const files = await this.certFiles(t).catch(() => {
      listFailed = true;
      return [] as IDriveItem[];
    });
    const renamed: { [id: string]: string } = {};
    await pool(files, 4, async (f) => {
      const name = renamedCert(f.name, oldPart, newPart);
      if (!name) return;
      try {
        const it = await this.graph.call<IDriveItem>('PATCH', `/drives/${this.certDriveId}/items/${f.id}`, { name, '@microsoft.graph.conflictBehavior': 'rename' });
        renamed[f.id] = (it && it.name) || name;
      } catch {
        failed++;
      }
    });
    // 제출 기록의 파일 이름(선생님 화면에 보이는 이름)
    if (Object.keys(renamed).length) {
      const st = await this.reload(t).catch(() => undefined);
      const dir = `${this.yearDir(t.year)}/${t.id}`;
      await pool((st && st.subs) || [], 4, async (m) => {
        const rel = `${dir}/${SUB_PREFIX}${m.email}.json`;
        const it = await this.item(rel).catch(() => undefined);
        const sub = it && cleanSub(await this.readJsonItem<ISubmission>(it).catch(() => undefined));
        if (!it || !sub || !sub.files.some((f) => renamed[f.id])) return;
        // 기록을 고치면 제출 시각이 바뀌어 '확인 완료'가 '제출'로 떨어진다 → 그 판정 파일을 뒤에 다시 써서 그대로 둔다
        const before = st ? statusOf(st, m.email) : 'submitted';
        // 판정을 받은 내 제출은 기록을 고치지 않는다: 판정 파일을 내가 다시 쓰면 본인 확인이 되어 인정되지 않는다(R4D-3). 파일은 번호로 열리므로 옛 이름이 보일 뿐이다
        if (me && lower(m.email) === lower(me) && (before === 'ok' || before === 'redo')) return;
        const wrote = await this.putJsonIfSame(it, rel, { ...sub, files: sub.files.map((f) => (renamed[f.id] ? { ...f, name: renamed[f.id] } : f)) }).catch(() => false);
        if (!wrote || (before !== 'ok' && before !== 'redo')) return;
        const markRel = `${dir}/${before === 'ok' ? OK_PREFIX : REDO_PREFIX}${m.email}.json`;
        const mark = await this.item(markRel).catch(() => undefined);
        const body = mark && (await this.readJsonItem<unknown>(mark).catch(() => undefined));
        if (body) await writeJson(this.graph, this.loc, markRel, body).catch(() => undefined);
      });
      this.drop(t.year);
    }
    return { failed, folderFailed, listFailed: listFailed || undefined, folder };
  }

  /**
   * 읽은 뒤 그사이 바뀌지 않았을 때만 쓴다(eTag). 바뀌었으면 false(선생님이 그사이 다시 낸 기록을 옛 기록으로 덮지 않게).
   * R16C-3: 저절로 다시 보내지 않고, 412·결과 모름이면 다시 읽어 내가 쓴 내용이면 true(확인·다시 판정 파일도 이어서 다시 씀)
   */
  private async putJsonIfSame(it: IDriveItem, rel: string, obj: unknown): Promise<boolean> {
    if (it.eTag)
      try {
        const r = await putIfSame(this.graph, this.loc.driveId, it.id, jsonBuf(obj), it.eTag, (now) => sameJsonContent(now, obj));
        return r !== PUT_CONFLICT;
      } catch (e) {
        if (!isStatus(e, 400)) throw e;
      }
    await writeJson(this.graph, this.loc, rel, obj);
    return true;
  }

  /** 연수 지우기: 앱 기록만(연수증 폴더는 남김) */
  public async remove(t: Pick<ITraining, 'id' | 'year'>): Promise<void> {
    const f = await this.item(`${this.yearDir(t.year)}/${t.id}`);
    if (f) await this.graph.call('DELETE', `/drives/${this.loc.driveId}/items/${f.id}`);
    this.drop(t.year);
  }
}
