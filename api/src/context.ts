/**
 * 요청 하나를 처리할 때의 환경: 그 키를 만든 선생님으로 로그인한 Graph + 앱 설정·명단(IAppData).
 * 앱의 서비스 코드에는 모듈 단위 상태(개인 설정·사용 기록·설정 기준값)가 있어, 요청을 한 번에 하나씩만 처리하고
 * 다른 선생님 키로 바뀌면 앱 자료를 다시 읽는다(앱을 새로 연 것과 같게).
 */
import { DEFAULT_CONFIG, IAppConfig, IAppData, featureState, isAdmin, loadAppData } from '../../src/webparts/reportSorter/services/config';
import { envName, isTestEnv, setAppEnv } from '../../src/webparts/reportSorter/services/env';
import { Graph, ITokenProvider } from '../../src/webparts/reportSorter/services/graph';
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

/**
 * 학생 통합 자료를 읽지 못해 명단이 비었으면 빈 결과(학생 0명) 대신 그 까닭을 알린다.
 * kind: students = 학생 명단, homerooms = 담임 명단
 */
export function needRoster(ctx: Pick<ICtx, 'data'>, kind: 'students' | 'homerooms' = 'students'): void {
  const list = kind === 'students' ? ctx.data.students : ctx.data.homerooms;
  if (ctx.data.rosterError && !(list && list.length)) throw new ApiError(503, `학생 통합 자료를 읽지 못해 ${kind === 'students' ? '학생' : '담임'} 명단이 비어 있습니다: ${ctx.data.rosterError}`);
}

export function appConfig(env: NodeJS.ProcessEnv = process.env): IAppConfig {
  setAppEnv(env.RS_APP_ENV === 'test' ? 'test' : 'production');
  // 웹 버전(web/main.tsx)과 같게: 테스트 환경은 보고서 폴더·예약 알림 목록을 (테스트) 이름으로 따로 쓴다
  return isTestEnv() ? { ...DEFAULT_CONFIG, rootFolder: envName(DEFAULT_CONFIG.rootFolder), remindListName: envName('예약 알림') } : DEFAULT_CONFIG;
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

let loaded: { who: string; at: number; data: IAppData } | undefined;
const DATA_TTL_MS = 10 * 60 * 1000;

/** 앱 자료 다시 읽기를 강제(설정이 바뀌는 작업 뒤) */
export function forgetAppData(): void {
  loaded = undefined;
}

export function accessOf(cfg: IAppConfig, data: IAppData): IAccess {
  const myName = shortName(data.me.displayName);
  const mail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  let a: ReturnType<typeof homeAccess> | undefined;
  try {
    a = homeAccess(cfg, data, myName);
  } catch {
    a = undefined;
  }
  const admin = isAdmin(cfg, data);
  let training = false;
  try {
    training = myDepts(data.settings, mail, admin).length > 0;
  } catch {
    training = false;
  }
  return {
    admin,
    classChange: !!a && a.classChange,
    duty: !!a && a.duty,
    m365: admin || isM365Manager(data.settings, mail),
    training,
    myClasses: ((a && a.myClasses) || []).map((h) => `${h.grade}-${h.cls}`),
    myHomerooms: (a && a.myClasses) || []
  };
}

export async function buildCtx(keyRole: KeyRole, who: string, tokens: ITokenProvider, cfg: IAppConfig): Promise<ICtx> {
  const graph = new Graph(tokens);
  if (!loaded || loaded.who !== who || Date.now() - loaded.at > DATA_TTL_MS) {
    loaded = { who, at: Date.now(), data: await loadAppData(graph, cfg) };
  }
  const data = loaded.data;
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
