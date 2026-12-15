/**
 * 요청 하나를 처리할 때의 환경: 그 키를 만든 선생님으로 로그인한 Graph + 앱 설정·명단(IAppData).
 * 앱의 서비스 코드에는 모듈 단위 상태(개인 설정·사용 기록·설정 기준값)가 있어, 요청을 한 번에 하나씩만 처리하고
 * 다른 선생님 키로 바뀌면 그분의 개인 설정·사용 기록 이름을 다시 맞춘다(앱 자료는 사람별로 10분 기억).
 */
import { DEFAULT_CONFIG, IAppConfig, IAppData, envConfig, featureState, isAdmin, loadAppData, peekSettings, settingsUnavailable } from '../../src/webparts/reportSorter/services/config';
import { AsyncLocalStorage } from 'async_hooks';
import { flushUserData, initUserData, stopUserSave, userGet, userSaveFailed, userSet } from '../../src/webparts/reportSorter/services/store';
import { initAudit, stopAudit } from '../../src/webparts/reportSorter/services/audit';
import { setAppEnv } from '../../src/webparts/reportSorter/services/env';
import { Graph, IGraphLimits, ITokenProvider, friendlyError, isStatus } from '../../src/webparts/reportSorter/services/graph';
import { roleRecordPath } from '../../src/webparts/reportSorter/services/adminRecord';
import { homeAccess } from '../../src/webparts/reportSorter/services/access';
import { IHomeroom, shortName } from '../../src/webparts/reportSorter/services/classify';
import { isM365Manager } from '../../src/webparts/reportSorter/services/config';
import { myDepts } from '../../src/webparts/reportSorter/services/training';
import { KeyRole } from './secret';

/** 사용자에게 보일 API 오류(상태 번호와 알기 쉬운 문구) */
export class ApiError extends Error {
  constructor(public status: number, message: string) {
    super(message);
  }
}

/** 속사정(영어 원문·상태 번호·저장소 오류)을 숨길 때 보이는 글 */
export const GENERIC_ERROR = '처리하지 못했습니다. 잠시 뒤에 다시 해 주세요. 계속되면 관리자에게 알려 주세요.';

const hasKorean = (t: string): boolean => /[가-힣]/.test(t);

/**
 * 선생님·피클에게 보일 오류 글(R2U-18·R1U-19·A-24). ApiError와 앱이 한국어로 적은 오류는 그대로,
 * 상태 번호가 있는 Graph 영어 원문은 앱과 같은 한국어 안내(friendlyError)로, 그 밖(TypeError·저장소 속사정 등)은 fallback.
 * 원문은 서버 기록에만 남긴다(부르는 쪽이 console.error).
 */
export function publicError(e: unknown, fallback: string = GENERIC_ERROR): string {
  if (e instanceof ApiError) return e.message;
  const err = e as { status?: number; message?: string; internal?: boolean };
  // 서버 저장소 속사정(상태 번호·ETag)은 숨긴다
  if (err && err.internal) return fallback;
  const raw = String((err && err.message) || '');
  if (raw && hasKorean(raw)) return raw;
  if (err && typeof err.status === 'number') {
    const f = friendlyError(e);
    if (hasKorean(f)) return f;
  }
  return fallback;
}

/**
 * 학생 통합 자료를 읽지 못해 명단이 비었으면 빈 결과(학생 0명) 대신 그 까닭을 알린다.
 * kind: students = 학생 명단, homerooms = 담임 명단
 */
export function needRoster(ctx: Pick<ICtx, 'data'>, kind: 'students' | 'homerooms' = 'students'): void {
  const list = kind === 'students' ? ctx.data.students : ctx.data.homerooms;
  if (ctx.data.rosterError && !(list && list.length)) {
    // 잠김처럼 잠깐의 실패일 수 있으니 다음 요청은 파일을 다시 읽는다
    forgetAppData();
    throw new ApiError(503, `학생 통합 자료를 읽지 못해 ${kind === 'students' ? '학생' : '담임'} 명단이 비어 있습니다: ${ctx.data.rosterError}`);
  }
}

export function appConfig(env: NodeJS.ProcessEnv = process.env): IAppConfig {
  setAppEnv(env.RS_APP_ENV === 'test' ? 'test' : 'production');
  // 웹 버전(web/main.tsx)과 같은 envConfig: 테스트 환경은 보고서 폴더·예약 알림 목록과 통합 자료('01. 학교 자료(테스트)')를 따로 쓴다
  return envConfig(DEFAULT_CONFIG);
}

export interface IAccess {
  admin: boolean;
  classChange: boolean;
  duty: boolean;
  m365: boolean;
  training: boolean;
  /** 담임 반(학년-반) */
  myClasses: string[];
  /** 담임 반(앱 명단의 줄 그대로) */
  myHomerooms: IHomeroom[];
}

export interface ICtx {
  keyRole: KeyRole;
  graph: Graph;
  cfg: IAppConfig;
  data: IAppData;
  myName: string;
  myEmail: string;
  access: IAccess;
}

/** 읽기 작업이 시간 한도를 넘겼을 때(줄에서 기다리다 넘긴 경우 포함) */
export const READ_LATE_MSG = '처리 시간이 너무 깁니다(학교 서버가 바쁘거나 앞선 요청이 길었음). 잠시 뒤에 다시 해 주세요.';

/**
 * 작업 하나의 시간 한도 상태(R4C-7). 전에는 전역 opUntil 하나라, 앞 작업이 남긴 백그라운드 저장(개인 설정 0.8초 타이머·사용 기록)이
 * 다른 '한도를 넘긴 읽기 작업' 도중에 토큰을 받으면 504로 실패하고 다시 하지 않았다.
 * 이제 한도는 작업마다 AsyncLocalStorage에 두므로, Graph 호출은 그 호출을 시작한(타이머·then을 건) 작업의 한도만 본다.
 * 작업이 끝나면 until을 지워, 그 작업이 남긴 저장은 뒤 작업 도중에 돌아도 한도에 걸리지 않는다.
 */
interface IOpState {
  until?: number;
  /** 이 작업 도중 한도 때문에 Graph 호출을 막은 적이 있는지 */
  expired?: boolean;
}
const opState = new AsyncLocalStorage<IOpState>();

/**
 * 시간 한도(until, ms)를 두고 작업 하나를 한다(server가 serial 안에서). undefined면 한도 없음(쓰기 작업).
 * 이미 한도가 지났으면(줄에서 기다리다 넘김) 시작하지 않고 504.
 * 끝나면 한도를 풀고, 이 작업에서 바꾼 개인 설정이 아직 저장을 기다리면 줄(serial) 안에서 한도 없이 바로 저장한다.
 * 한도에 걸려 개인 설정 저장이 실패했으면 한 번 다시 저장한다(그대로 두면 다시 보낼 계기가 없어 조용히 사라짐).
 */
export async function withOpDeadline<T>(until: number | undefined, fn: () => Promise<T>): Promise<T> {
  if (until !== undefined && Date.now() > until) throw new ApiError(504, READ_LATE_MSG);
  const st: IOpState = { until };
  try {
    return await opState.run(st, fn);
  } finally {
    st.until = undefined;
    await opState.run({}, async () => {
      if (st.expired && userSaveFailed()) userSet('help', userGet('help'));
      await flushUserData();
    }).catch(() => undefined);
  }
}

/** 지금(이 비동기 흐름의) 작업 한도가 지났는지. 시험용으로도 내보냄 */
export function opExpired(now: number = Date.now()): boolean {
  const st = opState.getStore();
  if (!st || st.until === undefined || now <= st.until) return false;
  st.expired = true;
  return true;
}

/**
 * 지금 작업의 시간 한도가 지나면 더 Graph를 부르지 않게 하는 토큰 공급자(R3F-7).
 * Graph는 요청(다시 보내기 포함)마다 토큰을 새로 받으므로, 한도를 넘긴 읽기 작업은 다음 호출에서 멈추고
 * 줄(serial)을 다음 선생님 요청에 넘긴다. 쓰기 작업에는 한도를 두지 않는다(보내다 말면 반쯤 보낸 채 남음).
 * 한도는 만들 때가 아니라 부를 때, 그 호출을 시작한 작업의 것(AsyncLocalStorage)을 본다(R4C-7):
 * 앱 서비스는 앞 요청의 Graph를 모듈에 들고 있다가(개인 설정·사용 기록) 다음 요청에도 쓴다.
 */
export function deadlineTokens(tokens: ITokenProvider): ITokenProvider {
  const check = (): void => {
    if (opExpired()) throw new ApiError(504, READ_LATE_MSG);
  };
  const out: ITokenProvider = {
    getToken: async (resource, force) => {
      check();
      return tokens.getToken(resource, force);
    }
  };
  if (tokens.getTokenFor) {
    const f = tokens.getTokenFor.bind(tokens);
    out.getTokenFor = async (scopes) => {
      check();
      return f(scopes);
    };
  }
  if (tokens.getTokenSilentFor) {
    const f = tokens.getTokenSilentFor.bind(tokens);
    out.getTokenSilentFor = async (scopes) => {
      check();
      return f(scopes);
    };
  }
  return out;
}

/** 한 번에 하나씩 */
let chain: Promise<unknown> = Promise.resolve();
export function serial<T>(fn: () => Promise<T>): Promise<T> {
  const run = chain.then(fn, fn);
  chain = run.catch(() => undefined);
  return run;
}

/**
 * API 서버가 Graph를 부를 때의 한도(R3C-5·R3F-7). 앱 기본값(요청 120초, 요청 과다 대기 합 300초)으로는
 * 호출 하나가 작업 시간 한도(200초)와 앞단(약 230초)을 넘길 수 있어 짧게 잡는다.
 * 요청 과다가 길게 이어지면 오래 기다리지 않고 실패해(그동안 다른 선생님 요청이 줄에서 막히지 않게) 잠시 뒤 다시 하게 한다.
 */
export const API_GRAPH_LIMITS: IGraphLimits = {
  requestMs: 45 * 1000,
  chunkMs: 60 * 1000,
  maxRetry: 2,
  throttleRetry: 4,
  maxWaitSec: 20,
  throttleBudgetSec: 60
};

/**
 * 읽은 앱 자료(사람별, 최근 쓴 몇 명분, A-16). 전에는 한 칸뿐이라 다른 선생님 키가 번갈아 오면 요청마다 설정·명단 엑셀을 다시 읽었다.
 * 앱 서비스의 사람별 모듈 상태(개인 설정 파일·사용 기록 이름)는 owner 한 사람 것만 들고 있으므로,
 * 다른 분의 자료를 캐시에서 꺼낼 때는 그 둘만 다시 맞춘다(reinit). 설정 파일·권한 명단처럼 모두 같은 자료는 그대로 쓴다.
 * mark: 읽을 때의 설정·권한 명단 표시값(settingsMark). 서버가 마지막으로 본 표시값(lastMark)과 다르면 그 자료는 버린다(R3C-4).
 */
interface ILoaded {
  at: number;
  data: IAppData;
  mark: string;
}
const loaded = new Map<string, ILoaded>();
/** 앱 서비스 모듈 상태가 지금 누구 것인지 */
let owner: string | undefined;
export const DATA_CACHE_PEOPLE = Math.max(1, Number(process.env.RS_DATA_CACHE_PEOPLE) || 16);
const DATA_TTL_MS = 10 * 60 * 1000;
/** 통합 자료를 읽지 못한 결과(잠김·일시 오류)는 짧게만 쓴다: 파일이 풀리면 곧 다시 읽는다 */
export const DATA_ERROR_TTL_MS = 30 * 1000;
/**
 * 기능 켜기·끄기·특별실 설정·관리자·담당자 명단이 바뀌었는지 설정 파일과 권한 명단 판(eTag)만 가볍게 다시 보는 간격
 * (A-16: 전에는 관리자가 기능을 꺼도 10분 동안 API로 열려 있었음. R3C-4·R3F-10: 담당자에서 뺀 분도 1분 안에).
 * 서버 전체에서 이 간격에 한 번만 읽고(모든 선생님이 같은 파일을 씀), 바뀌었으면 모든 분의 자료를 버린다.
 */
export const SETTINGS_CHECK_MS = 60 * 1000;
let settingsCheckedAt = 0;
/** 서버가 마지막으로 본 설정·권한 명단 표시값(없으면 아직 모름) */
let lastMark: string | undefined;
/** 앱 설정 폴더 위치(권한 명단 판을 읽기 전에 알아 두려고. 한 번 읽으면 바뀌지 않음) */
let knownLoc: IAppData['settingsLoc'] | undefined;
/** 권한 명단 판을 못 읽었을 때의 표시(어떤 표시값과도 같지 않아 다음 확인 뒤 다시 읽음) */
const UNKNOWN_TAG = '?';

/** 읽은 앱 자료를 얼마나 쓸지(통합 자료 오류가 있으면 30초, 없으면 10분) */
export function dataTtl(data: Pick<IAppData, 'rosterError' | 'timetableError'>): number {
  return data.rosterError || data.timetableError ? DATA_ERROR_TTL_MS : DATA_TTL_MS;
}

/** 앱 자료 다시 읽기를 강제(설정이 바뀌는 작업 뒤). 모든 사람 것을 버린다(설정·권한 명단은 모두 같은 파일) */
export function forgetAppData(): void {
  loaded.clear();
  owner = undefined;
  settingsCheckedAt = 0;
  lastMark = undefined;
}

/**
 * 권한·기능 열림 판정에 쓰는 설정 부분의 표시값(바뀌었으면 읽은 앱 자료를 모두 버린다).
 * 설정 파일은 선생님 누구나 쓰는 칸(인수인계 요청·고친 기록·알림 글)을 빼고 통째로 본다(기능 범위·특별실·부서·같은 이름·파일 위치 등).
 * roleTag: 권한 명단 파일 판(eTag). 설정 파일의 명단 칸은 믿지 않고 권한 명단으로 바꿔 끼우므로, 명단이 바뀐 것은 이 값으로 안다(R3C-4).
 * 권한도 바꾸지 않고 API가 내주는 자료에도 쓰지 않는 칸은 뺀다(R4F-14): 누가·언제 고쳤는지(updatedBy·updatedAt, 어떤 저장이든 바뀜),
 * 처음 화면 타일 순서(featureOrder), 화면 안내 글(texts). 이 칸만 바뀐 저장으로 모든 분의 자료를 버리지 않게.
 */
export const MARK_SKIP_FIELDS = ['roleRequests', 'changes', 'notice', 'soon', 'updatedBy', 'updatedAt', 'featureOrder', 'texts'] as const;
export function settingsMark(s: IAppData['settings'] | undefined, roleTag: string = ''): string {
  const pick: Record<string, unknown> = { ...((s || {}) as Record<string, unknown>) };
  for (const k of MARK_SKIP_FIELDS) delete pick[k];
  return `${roleTag}|${JSON.stringify(pick)}`;
}

/** 권한 명단 파일의 지금 판(eTag). 없으면 'absent'. 못 읽으면 오류 */
async function roleTagOf(graph: Graph, loc: IAppData['settingsLoc']): Promise<string> {
  try {
    const m = await graph.call<{ eTag?: string }>('GET', `${roleRecordPath(loc)}?$select=eTag`);
    return `e:${(m && m.eTag) || ''}`;
  } catch (e) {
    if (isStatus(e, 404)) return 'absent';
    throw e;
  }
}

/** 사람별 모듈 상태 다시 맞추기(개인 설정 파일·사용 기록 이름). loadAppData가 하는 것과 같게 */
async function reinitPerson(graph: Graph, data: IAppData): Promise<void> {
  const me = data.me;
  const account = me.mail || me.userPrincipalName || me.id;
  if (settingsUnavailable()) {
    stopUserSave();
    stopAudit();
    return;
  }
  await initUserData(graph, data.settingsLoc, account);
  if (settingsUnavailable()) stopUserSave();
  initAudit(graph, data.settingsLoc, shortName(me.displayName), account);
}

export interface IBuildParts {
  /** 앱 자료 읽기(기본 loadAppData) */
  load: (graph: Graph, cfg: IAppConfig) => Promise<IAppData>;
  /** 설정 파일만 다시 읽기(기본 peekSettings). 못 읽으면 undefined */
  peek: (graph: Graph, data: IAppData) => Promise<IAppData['settings'] | undefined>;
  /** 캐시에서 다른 분 자료를 꺼낼 때 사람별 모듈 상태 맞추기 */
  reinit: (graph: Graph, data: IAppData) => Promise<void>;
  /** 권한 명단 파일 판(eTag) 읽기. 못 읽으면 오류. 시험에서 부품을 바꿔 끼울 때 빠지면 늘 ''(Graph로 나가지 않음) */
  roleTag: (graph: Graph, loc: IAppData['settingsLoc']) => Promise<string>;
}

/**
 * 권한(관리자·담당자). data.settings의 관리자·담당자 명단은 loadAppData가 권한 명단('권한 명단.json', 판마다 고친 분 확인)으로
 * 바꿔 끼운 것이다. 설정 파일에 적힌 명단(모든 선생님이 고칠 수 있음)은 믿지 않는다(웹 앱과 같은 판정, N-1·R1F-5).
 * 명단을 읽지 못하면 이 서버가 마지막으로 확인한 명단(없으면 기본 관리자만)으로 판정한다.
 */
export function accessOf(cfg: IAppConfig, data: IAppData): IAccess {
  const myName = shortName(data.me.displayName);
  // 메일과 로그인 이름(UPN)이 다른 분도 웹과 같게 둘 다 본다(R2C-15, isAdmin과 같은 규칙)
  const mails = [data.me.mail, data.me.userPrincipalName].map((x) => String(x || '').trim().toLowerCase()).filter((x, i, arr) => !!x && arr.indexOf(x) === i);
  let a: ReturnType<typeof homeAccess> | undefined;
  try {
    a = homeAccess(cfg, data, myName);
  } catch {
    a = undefined;
  }
  const admin = isAdmin(cfg, data);
  let training = false;
  try {
    training = admin ? myDepts(data.settings, '', true).length > 0 : mails.some((m) => myDepts(data.settings, m, false).length > 0);
  } catch {
    training = false;
  }
  return {
    admin,
    classChange: !!a && a.classChange,
    duty: !!a && a.duty,
    m365: admin || mails.some((m) => isM365Manager(data.settings, m)),
    training,
    myClasses: ((a && a.myClasses) || []).map((h) => `${h.grade}-${h.cls}`),
    myHomerooms: (a && a.myClasses) || []
  };
}

export async function buildCtx(
  keyRole: KeyRole,
  who: string,
  tokens: ITokenProvider,
  cfg: IAppConfig,
  load: IBuildParts['load'] | Partial<IBuildParts> = loadAppData
): Promise<ICtx> {
  const custom = typeof load !== 'function';
  const parts: IBuildParts = {
    load: loadAppData,
    peek: (g, d) => peekSettings(g, d.settingsLoc),
    reinit: reinitPerson,
    // 부품을 바꿔 끼운 시험은 권한 명단 판을 따로 주지 않으면 늘 같은 값(진짜 Graph로 나가지 않게)
    roleTag: custom ? async () => '' : roleTagOf,
    ...(custom ? load : { load })
  };
  const graph = new Graph(deadlineTokens(tokens), API_GRAPH_LIMITS);
  const now = Date.now();
  let hit = loaded.get(who);
  if (hit && now - hit.at > dataTtl(hit.data)) {
    loaded.delete(who);
    hit = undefined;
  }
  // 설정·권한 명단이 바뀌었는지 서버 전체에서 1분에 한 번 본다(누구의 요청이든). 바뀌었으면 모든 분의 자료를 버린다(R3C-4).
  // 기억한 자료가 없는 분은 아래에서 새로 읽으며 같은 일을 한다
  if (hit && now - settingsCheckedAt > SETTINGS_CHECK_MS) {
    settingsCheckedAt = now;
    try {
      const [tag, latest] = await Promise.all([parts.roleTag(graph, hit.data.settingsLoc), parts.peek(graph, hit.data)]);
      if (latest) lastMark = settingsMark(latest, tag);
    } catch {
      // 못 읽으면 이번 확인은 건너뛴다(앞서 본 표시값으로 판정)
    }
  }
  if (lastMark !== undefined) {
    const mark = lastMark;
    loaded.forEach((v, k) => {
      if (v.mark !== mark) loaded.delete(k);
    });
    if (hit && hit.mark !== mark) hit = undefined;
  }
  if (!hit) {
    // 권한 명단 판은 앱 자료를 읽기 '전에' 본다: 읽는 사이 명단이 바뀌면 옛 판으로 적혀 다음 확인에서 버려진다
    const tagOf = (loc: IAppData['settingsLoc']): Promise<string> => parts.roleTag(graph, loc).catch(() => UNKNOWN_TAG);
    let tag = knownLoc ? await tagOf(knownLoc) : undefined;
    const data = await parts.load(graph, cfg);
    if (data.settingsLoc) knownLoc = data.settingsLoc;
    // 처음 읽을 때만(설정 폴더 위치를 몰라) 읽은 뒤에 본다
    if (tag === undefined) tag = await tagOf(data.settingsLoc);
    if (tag !== UNKNOWN_TAG) {
      // 방금 설정 파일·권한 명단까지 새로 읽었다: 이것이 가장 새 표시값(다른 분의 옛 자료는 버림)
      const mark = settingsMark(data.settings, tag);
      hit = { at: now, data, mark };
      lastMark = mark;
      settingsCheckedAt = now;
      loaded.forEach((v, k) => {
        if (v.mark !== mark) loaded.delete(k);
      });
    } else {
      // 판을 못 읽었으면 방금 읽은 자료를 지금 표시값의 것으로 둔다(다음 확인에서 바뀐 것이 보이면 버림).
      // 요청마다 다시 읽지 않게, 못 읽었다고 확인 간격을 당기지는 않는다
      hit = { at: now, data, mark: lastMark !== undefined ? lastMark : settingsMark(data.settings, UNKNOWN_TAG) };
    }
    owner = who;
  } else if (owner !== who) {
    await parts.reinit(graph, hit.data);
    owner = who;
  }
  // 최근에 쓴 순서로(가장 오래 안 쓴 분부터 버림)
  loaded.delete(who);
  loaded.set(who, hit);
  while (loaded.size > DATA_CACHE_PEOPLE) loaded.delete(loaded.keys().next().value as string);
  const data = hit.data;
  return {
    keyRole,
    graph,
    cfg,
    data,
    myName: shortName(data.me.displayName),
    myEmail: (data.me.mail || data.me.userPrincipalName || '').toLowerCase(),
    access: accessOf(cfg, data)
  };
}

/**
 * 앱 화면과 같은 기능 열림 판정(처음 화면 타일 기준). 관리자는 늘 열림.
 * mode: all = 모두, managers = 그 기능 담당자, admin = 관리자만
 */
export function featureOpen(ctx: Pick<ICtx, 'data' | 'access'>, key: string): boolean {
  if (ctx.access.admin) return true;
  const st = featureState(ctx.data.settings, key);
  if (st.mode === 'all') return true;
  if (st.mode === 'admin') return false;
  switch (key) {
    case 'classChange':
      return ctx.access.classChange;
    case 'duty':
      return ctx.access.duty;
    case 'm365':
      return ctx.access.m365;
    case 'training':
      return ctx.access.training;
    case 'myclass':
      return ctx.access.myClasses.length > 0;
    default:
      return false;
  }
}
