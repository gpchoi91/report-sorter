/**
 * 요청 하나를 처리할 때의 환경: 그 키를 만든 선생님으로 로그인한 Graph + 앱 설정·명단(IAppData).
 * 앱의 서비스 코드에는 모듈 단위 상태(개인 설정·사용 기록·설정 기준값)가 있어, 요청을 한 번에 하나씩만 처리하고
 * 다른 선생님 키로 바뀌면 그분의 개인 설정·사용 기록 이름을 다시 맞춘다(앱 자료는 사람별로 10분 기억).
 */
import { DEFAULT_CONFIG, IAppConfig, IAppData, envConfig, featureState, isAdmin, loadAppData, peekSettings, settingsUnavailable } from '../../src/webparts/reportSorter/services/config';
import { initUserData, stopUserSave } from '../../src/webparts/reportSorter/services/store';
import { initAudit, stopAudit } from '../../src/webparts/reportSorter/services/audit';
import { setAppEnv } from '../../src/webparts/reportSorter/services/env';
import { Graph, ITokenProvider, friendlyError } from '../../src/webparts/reportSorter/services/graph';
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

/** 한 번에 하나씩 */
let chain: Promise<unknown> = Promise.resolve();
export function serial<T>(fn: () => Promise<T>): Promise<T> {
  const run = chain.then(fn, fn);
  chain = run.catch(() => undefined);
  return run;
}

/**
 * 읽은 앱 자료(사람별, 최근 쓴 몇 명분, A-16). 전에는 한 칸뿐이라 다른 선생님 키가 번갈아 오면 요청마다 설정·명단 엑셀을 다시 읽었다.
 * 앱 서비스의 사람별 모듈 상태(개인 설정 파일·사용 기록 이름)는 owner 한 사람 것만 들고 있으므로,
 * 다른 분의 자료를 캐시에서 꺼낼 때는 그 둘만 다시 맞춘다(reinit). 설정 파일·권한 명단처럼 모두 같은 자료는 그대로 쓴다.
 */
const loaded = new Map<string, { at: number; data: IAppData }>();
/** 앱 서비스 모듈 상태가 지금 누구 것인지 */
let owner: string | undefined;
export const DATA_CACHE_PEOPLE = Math.max(1, Number(process.env.RS_DATA_CACHE_PEOPLE) || 16);
const DATA_TTL_MS = 10 * 60 * 1000;
/** 통합 자료를 읽지 못한 결과(잠김·일시 오류)는 짧게만 쓴다: 파일이 풀리면 곧 다시 읽는다 */
export const DATA_ERROR_TTL_MS = 30 * 1000;
/**
 * 기능 켜기·끄기·특별실 설정이 바뀌었는지 설정 파일만 가볍게 다시 보는 간격(A-16: 전에는 관리자가 기능을 꺼도 10분 동안 API로 열려 있었음).
 * 서버 전체에서 이 간격에 한 번만 읽는다(모든 선생님이 같은 설정 파일을 씀)
 */
export const SETTINGS_CHECK_MS = 60 * 1000;
let settingsCheckedAt = 0;

/** 읽은 앱 자료를 얼마나 쓸지(통합 자료 오류가 있으면 30초, 없으면 10분) */
export function dataTtl(data: Pick<IAppData, 'rosterError' | 'timetableError'>): number {
  return data.rosterError || data.timetableError ? DATA_ERROR_TTL_MS : DATA_TTL_MS;
}

/** 앱 자료 다시 읽기를 강제(설정이 바뀌는 작업 뒤). 모든 사람 것을 버린다(설정·권한 명단은 모두 같은 파일) */
export function forgetAppData(): void {
  loaded.clear();
  owner = undefined;
  settingsCheckedAt = 0;
}

/** 기능 열림·특별실 판정에 쓰는 설정 부분(바뀌었으면 읽은 앱 자료를 모두 버린다) */
export function settingsMark(s: IAppData['settings'] | undefined): string {
  const pick = s || {};
  return JSON.stringify({ features: pick.features || null, rooms: pick.rooms || null });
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
  const parts: IBuildParts = {
    load: loadAppData,
    peek: (g, d) => peekSettings(g, d.settingsLoc),
    reinit: reinitPerson,
    ...(typeof load === 'function' ? { load } : load)
  };
  const graph = new Graph(tokens);
  const now = Date.now();
  let hit = loaded.get(who);
  if (hit && now - hit.at > dataTtl(hit.data)) {
    loaded.delete(who);
    hit = undefined;
  }
  // 기능 켜기·끄기가 바뀌었는지 1분에 한 번 설정 파일만 본다. 바뀌었으면 모두 다시 읽는다
  if (hit && now - settingsCheckedAt > SETTINGS_CHECK_MS) {
    settingsCheckedAt = now;
    const latest = await parts.peek(graph, hit.data).catch(() => undefined);
    if (latest && settingsMark(latest) !== settingsMark(hit.data.settings)) {
      forgetAppData();
      hit = undefined;
    }
  }
  if (!hit) {
    hit = { at: now, data: await parts.load(graph, cfg) };
    owner = who;
    // 방금 설정 파일까지 새로 읽었다
    settingsCheckedAt = now;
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
