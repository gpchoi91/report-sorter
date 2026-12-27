import { IChatImage, hostedContents, imageTags } from './chatImage';
import { isTestEnv } from './env';
import { TestGuard } from './testGuard';
import { accountNameFits } from './myClass';
import { isStudentUpn } from './noStudentGroups';
/** SPFx의 AadTokenProvider, 웹 버전의 MSAL 래퍼 모두 이 모양을 따른다 */
export interface ITokenProvider {
  getToken(resource: string, forceRefresh?: boolean): Promise<string>;
  /** 추가 권한(scopes)이 필요한 호출용. 없으면 getToken을 쓴다 */
  getTokenFor?(scopes: string[]): Promise<string>;
  /** 추가 권한을 동의 창 없이만 받아 본다(없으면 실패). 화면을 보다가 갑자기 창이 뜨면 안 되는 호출용 */
  getTokenSilentFor?(scopes: string[]): Promise<string>;
}

/** 동의 창 없이 받을 권한 목록(이미 동의된 경우에만 동작) */
export type SilentScopes = string[] & { silent: true };
export function silentScopes(scopes: string[]): SilentScopes {
  return Object.assign(scopes.slice(), { silent: true as const });
}

const GRAPH = 'https://graph.microsoft.com/v1.0';
const SIMPLE_UPLOAD_LIMIT = 4 * 1024 * 1024;
/** 방금 올린 파일 내용을 기억해 두는 수와 한 파일 크기 상한(Graph.downloadItem: 쓴 직전 판을 옛 내용으로 받지 않게) */
const OWN_WRITE_MAX = 12;
const OWN_WRITE_BYTES = 2 * 1024 * 1024;
const CHUNK = 5 * 320 * 1024; // 320KiB 배수
/** 잠깐 기다렸다 다시 보내면 되는 응답(요청 과다·일시 장애·파일 잠김) */
const RETRY_STATUS = [423, 429, 502, 503, 504];
const MAX_RETRY = 4;
/** Retry-After가 없을 때 스스로 늘려 기다리는 시간의 상한(초) */
const MAX_WAIT_SEC = 30;
/** 서버가 Retry-After로 알려 준 대기의 상한(초). 대량 작업 throttling은 1~2분을 요구하기도 한다(E-13) */
const MAX_RETRY_AFTER_SEC = 120;
export const NETWORK_MSG = '인터넷 연결이 끊겼거나 서버에 닿지 않습니다. 연결을 확인하고 다시 시도해 주세요.';
export const TIMEOUT_MSG = 'Microsoft 서버의 응답이 너무 늦어 기다리지 않고 멈췄습니다. 잠시 뒤 다시 해 주세요.';

/**
 * 요청 한도(A-15·E-13). Graph마다 따로 바꿀 수 있다(API 서버는 앞단 시간 제한이 있어 더 짧게).
 * - requestMs: 요청 하나가 응답(머리글)을 줄 때까지 기다리는 시간. 넘으면 멈추고 'timeout' 오류(0이면 제한 없음)
 * - chunkMs: 큰 파일 조각 하나를 올리는 데 기다리는 시간
 * - maxRetry: 일시 오류(502·504·잠김·연결 끊김)에 다시 보내는 횟수
 * - throttleRetry: 요청 과다(429·503)에 다시 보내는 횟수(대량 작업은 여러 번 쉬어 가야 함)
 * - maxWaitSec: Retry-After를 따르는 한 번의 대기 상한(초)
 * - throttleBudgetSec: 요청 하나가 요청 과다로 기다리는 시간의 합 상한(초). 넘으면 더 기다리지 않고 실패
 */
export interface IGraphLimits {
  requestMs: number;
  chunkMs: number;
  maxRetry: number;
  throttleRetry: number;
  maxWaitSec: number;
  throttleBudgetSec: number;
}
export const DEFAULT_GRAPH_LIMITS: IGraphLimits = {
  requestMs: 120000,
  chunkMs: 180000,
  maxRetry: MAX_RETRY,
  throttleRetry: 8,
  maxWaitSec: MAX_RETRY_AFTER_SEC,
  throttleBudgetSec: 300
};

/** call 한 번에만 쓰는 선택 */
export interface ICallOpts {
  /** 파일이 잠겨 있으면(423) 기다렸다 다시 보내지 않고 바로 실패(주간 계획 Word처럼 '닫고 다시' 안내가 나은 곳, W-6) */
  noLockRetry?: boolean;
  /** 이 요청만 응답 기다리는 시간(ms). 없으면 limits.requestMs */
  timeoutMs?: number;
  /**
   * 판(If-Match)을 건 쓰기(R14C-1): 서버가 이미 처리했을 수도 있는 실패(502·503·504·연결 끊김)에 저절로 다시 보내지 않고 그대로 던진다.
   * 다시 보내면 방금 자기가 바꾼 판 때문에 412가 나 '그사이 다른 곳이 바꿈'으로 잘못 읽힌다. 부른 쪽이 줄을 다시 읽어 판정한다.
   * 처리 전에 거절된 응답(요청 과다 429·잠김 423·로그인 만료 401, Retry-After가 붙은 503 조절)은 그대로 기다렸다 다시 보낸다(R15C-2)
   */
  noRetry?: boolean;
}

/** 서버 시계 차이로 받아들일 범위(반나절). 그보다 크게 어긋난 값은 시각이 아닌 것(옛 응답·시험 가짜)으로 본다 */
const SKEW_SANE_MS = 12 * 3600 * 1000;

/** 응답의 고친 시각이 곧 서버의 지금인 쓰기: 파일 내용 올리기(PUT …/content), 목록 줄·폴더 만들기(POST …/items·…/children) */
function freshStampWrite(method: string, url: string): boolean {
  const m = method.toUpperCase();
  const p = url.split('?')[0];
  return (m === 'PUT' && /\/content$/.test(p)) || (m === 'POST' && /\/(items|children)$/.test(p));
}

/** g가 서버 시각을 알면 그것, 아니면 이 PC 시계(시험의 가짜 graph도 받음, R16C-5) */
export function serverNowOf(g: unknown, pc: Date = new Date()): Date {
  const x = g as { serverNow?: (pc?: Date) => Date } | undefined;
  return x && typeof x.serverNow === 'function' ? x.serverNow(pc) : pc;
}

/** g가 잰 서버 − PC 시계 차이(ms). 모르면 undefined */
export function clockSkewOf(g: unknown): number | undefined {
  const v = g ? (g as { clockSkewMs?: unknown }).clockSkewMs : undefined;
  return typeof v === 'number' && isFinite(v) ? v : undefined;
}

/**
 * 다시 보내기 전 기다릴 시간(ms).
 * Retry-After(초 또는 HTTP 날짜)가 있으면 그대로 따르되 maxSec(기본 120초)까지, 없으면 2^attempt초(30초까지).
 */
export function retryDelay(attempt: number, retryAfter?: string | null | undefined, maxSec: number = MAX_RETRY_AFTER_SEC): number {
  const s = (retryAfter || '').trim();
  let sec: number | undefined;
  if (s) {
    const n = Number(s);
    if (isFinite(n) && n >= 0) sec = n;
    else {
      const at = Date.parse(s);
      if (isFinite(at)) sec = Math.max(0, Math.ceil((at - Date.now()) / 1000));
    }
  }
  if (sec === undefined) return Math.min(2 ** attempt, MAX_WAIT_SEC, maxSec) * 1000;
  return Math.min(sec, maxSec) * 1000;
}

/** 시간 제한이 지나 멈춘 요청 표시 */
class FetchTimeout extends Error {
  constructor() {
    super(TIMEOUT_MSG);
    Object.setPrototypeOf(this, FetchTimeout.prototype);
  }
}

/** fetch에 시간 제한을 둔다(응답 머리글이 ms 안에 오지 않으면 끊고 FetchTimeout). ms가 0이거나 AbortController가 없으면 그냥 fetch */
export async function timedFetch(url: string, init: RequestInit, ms: number): Promise<Response> {
  if (!(ms > 0) || typeof AbortController === 'undefined') return fetch(url, init);
  const ac = new AbortController();
  let timedOut = false;
  const t = setTimeout(() => {
    timedOut = true;
    ac.abort();
  }, ms);
  try {
    return await fetch(url, { ...init, signal: ac.signal });
  } catch (e) {
    if (timedOut && ac.signal.aborted && (e as { name?: string } | undefined)?.name === 'AbortError') throw new FetchTimeout();
    throw e;
  } finally {
    clearTimeout(t);
  }
}

export interface IDriveItem {
  id: string;
  name: string;
  webUrl: string;
  size?: number;
  lastModifiedDateTime?: string;
  /** 마지막으로 고친 분(SharePoint가 적는 값: 연수 확인 파일처럼 누가 썼는지 확인할 때) */
  lastModifiedBy?: { user?: { email?: string; displayName?: string } };
  folder?: { childCount: number };
  file?: { mimeType: string };
  '@microsoft.graph.downloadUrl'?: string;
  eTag?: string;
  /** 내용 판(내용이 바뀔 때만 바뀜). 항목 정보를 받을 때 기본으로 온다(listChildren의 $select에는 없음) */
  cTag?: string;
}

export interface IDirUser {
  id: string;
  displayName: string;
  mail?: string;
  userPrincipalName: string;
  department?: string;
  jobTitle?: string;
  accountEnabled?: boolean;
}

/** Teams 채팅 첨부(OneDrive 파일 참조) */
export interface IChatAttachment {
  id: string;
  url: string;
  name: string;
}

/** 저절로 붙인 엑셀 세션이 만료·끊겼다는 응답인가(일반 404·5xx는 아님: 세션을 버리면 원래 문제로 돌아가고 POST가 두 번 갈 수 있음) */
export function isSessionGone(status: number, code: string, msg: string): boolean {
  if (status !== 400 && status !== 404 && status !== 410) return false;
  return /session/i.test(code) || (/session/i.test(msg) && !/itemNotFound/i.test(code));
}

export class GraphError extends Error {
  public status: number;
  public code?: string;
  /**
   * 요청 과다(429, Retry-After가 붙은 503)로 서버가 처리하지 않고 돌려보낸 오류(R15C-2). 기다리기를 다 쓰고 던졌다.
   * 처리되지 않은 것이 분명하니 outcomeUnknown(결과 모름)이 아니다
   */
  public throttled?: boolean;
  /**
   * 글이 서버가 돌려준 원문(영어나 SharePoint 지역 글)인지(R17U-1). 아니면 앱이 쓴 안내라 짧은 까닭(shortCause)에 그대로 보인다
   */
  public fromServer?: boolean;
  constructor(status: number, message: string, code?: string) {
    super(message);
    // TypeScript가 ES5로 컴파일하면 Error 상속 시 instanceof가 깨지므로 프로토타입을 바로잡는다
    Object.setPrototypeOf(this, GraphError.prototype);
    this.name = 'GraphError';
    this.status = status;
    this.code = code;
  }
}

/**
 * 요청이 서버에 닿아 실제로 됐는지 알 수 없는 실패(시간 초과·연결 끊김·5xx, R13C-3·R14C-1).
 * 요청 과다로 돌려보낸 것(throttled: 429, Retry-After가 붙은 503)은 처리되지 않은 것이라 빼고(R15C-2), 부른 쪽이 friendlyError의
 * '쉬어 가라' 안내를 그대로 보이게 한다
 */
export function outcomeUnknown(e: unknown): boolean {
  const x = (e || {}) as { status?: number; code?: string; throttled?: boolean };
  if (x.throttled) return false;
  return (x.status === 0 && (x.code === 'timeout' || x.code === 'network')) || (typeof x.status === 'number' && x.status >= 500);
}

/** instanceof에 기대지 않고 상태 코드로 판별 */
export function isStatus(e: unknown, status: number): boolean {
  return !!e && typeof e === 'object' && (e as { status?: number }).status === status;
}

/** Microsoft Graph 호출 래퍼 (로그인한 교사의 위임 권한으로 동작) */
const GRAPH_BETA = 'https://graph.microsoft.com/beta';

/** Copilot Chat API에 필요한 위임 권한(모두 있어야 함) */
export const COPILOT_SCOPES = [
  'Sites.Read.All',
  'Mail.Read',
  'People.Read.All',
  'OnlineMeetingTranscript.Read.All',
  'Chat.Read',
  'ChannelMessage.Read.All',
  'ExternalItem.Read.All'
];

export class Graph {
  /** 테스트 환경에서 쓰기 호출을 거르는 안전장치(처음 쓸 때 만든다) */
  private guard: TestGuard | undefined;

  /** 요청 한도(시간 제한·다시 보내기). 바꾸려면 만들 때 넘기거나 이 값을 고친다 */
  public limits: IGraphLimits;
  /** 요청 과다·잠김으로 잠시 기다릴 때 알림(진행 표시용, 초·상태 번호) */
  public onWait: ((sec: number, status: number) => void) | undefined;

  /**
   * Microsoft 서버 시계 − 이 PC 시계(ms, R16C-5·R16F-2). 응답의 Date 머리글(읽을 수 있을 때)이나 쓰기 응답의 고친 시각(lastModifiedDateTime)으로
   * 잰다. 모르면 undefined(그때 serverNow는 PC 시계). 잡힌 예약이 '다른 화면이 바꾸는 중'(15분 안)인지 볼 때 PC 시계가 틀려도 흔들리지 않게 쓴다
   */
  public clockSkewMs: number | undefined;

  constructor(private tokenProvider: ITokenProvider, limits?: Partial<IGraphLimits>) {
    this.limits = { ...DEFAULT_GRAPH_LIMITS, ...(limits || {}) };
  }

  /** 서버 시각으로 본 지금(차이를 모르면 이 PC 시계 그대로) */
  public serverNow(pc: Date = new Date()): Date {
    return new Date(pc.getTime() + (this.clockSkewMs || 0));
  }

  /** 서버가 알려 준 시각(serverMs)을 받은 때(gotAt, PC 시계)로 차이를 적는다. 반나절 넘게 어긋난 값(시험 가짜 응답 등)은 버린다 */
  private noteServerTime(serverMs: number, gotAt: number): void {
    const d = serverMs - gotAt;
    if (isFinite(d) && Math.abs(d) < SKEW_SANE_MS) this.clockSkewMs = d;
  }

  private testGuard(): TestGuard {
    if (!this.guard) this.guard = new TestGuard((p) => this.call('GET', p));
    return this.guard;
  }

  private async token(scopes?: string[], forceRefresh?: boolean): Promise<string> {
    if (scopes && (scopes as Partial<SilentScopes>).silent && this.tokenProvider.getTokenSilentFor) return this.tokenProvider.getTokenSilentFor(scopes);
    if (scopes && this.tokenProvider.getTokenFor) return this.tokenProvider.getTokenFor(scopes);
    return this.tokenProvider.getToken('https://graph.microsoft.com', forceRefresh);
  }

  /**
   * SharePoint REST 호출(파일 권한 바꾸기처럼 Graph에 없는 것).
   * 웹 버전은 Entra 앱에 SharePoint 위임 권한 AllSites.FullControl(관리자 동의)이 있어야 한다.
   */
  public async sp<T>(siteUrl: string, method: string, path: string, body?: unknown, extra?: Record<string, string>, silent?: boolean): Promise<T> {
    if (isTestEnv() && method.toUpperCase() !== 'GET') await this.testGuard().checkSp(method, path, (p) => this.sp(siteUrl, 'GET', p));
    const origin = new URL(siteUrl).origin;
    const scope = [`${origin}/AllSites.FullControl`];
    // silent: 동의 창을 띄우지 않는다(이미 동의된 경우에만, 화면을 보다가 갑자기 창이 뜨면 안 되는 호출)
    let token: string;
    if (silent && this.tokenProvider.getTokenSilentFor) token = await this.tokenProvider.getTokenSilentFor(scope);
    else if (silent && this.tokenProvider.getTokenFor) throw new GraphError(403, '동의 창 없이 SharePoint 권한을 받을 수 없습니다.');
    else if (this.tokenProvider.getTokenFor) token = await this.tokenProvider.getTokenFor(scope);
    else token = await this.tokenProvider.getToken(origin);
    let res: Response;
    try {
      res = await timedFetch(
        `${siteUrl.replace(/\/$/, '')}/_api/${path}`,
        {
          method,
          headers: {
            Authorization: `Bearer ${token}`,
            Accept: 'application/json;odata=nometadata',
            ...(body !== undefined ? { 'Content-Type': 'application/json;odata=nometadata' } : {}),
            ...(extra || {})
          },
          body: body !== undefined ? JSON.stringify(body) : undefined
        },
        this.limits.requestMs
      );
    } catch (e) {
      if (e instanceof FetchTimeout) throw new GraphError(0, TIMEOUT_MSG, 'timeout');
      throw new GraphError(0, NETWORK_MSG, 'network');
    }
    if (!res.ok) {
      let msg = `${res.status} ${res.statusText}`;
      try {
        const j = await res.json();
        const e = j['odata.error'] || j.error;
        msg = (e && e.message && (e.message.value || e.message)) || msg;
      } catch {
        /* 본문 없음 */
      }
      const err = new GraphError(res.status, String(msg));
      err.fromServer = true;
      throw err;
    }
    const ct = res.headers.get('Content-Type') || '';
    return (res.status !== 204 && ct.indexOf('json') >= 0 ? await res.json() : undefined) as T;
  }

  /** 기능을 쓸 때 추가 권한 동의를 받을 수 있는지(웹 버전 MSAL만. SharePoint 웹파트는 안 됨) */
  public get canAskScopes(): boolean {
    return !!this.tokenProvider.getTokenFor;
  }

  /**
   * 추가 권한을 지금 받아 둔다(필요하면 동의 창). 단추를 누르자마자(다른 await 전에) 불러, 브라우저가 동의 창을
   * '사용자 동작 없는 팝업'으로 막지 않게 한다(R4C-8). 받은 토큰은 MSAL이 기억해 뒤 호출은 조용히 받는다.
   * 거절·창 닫기 등은 그대로 오류로(화면이 까닭을 보임). 동의 창을 띄울 수 없는 곳(SharePoint 웹파트)에서는 아무것도 하지 않는다.
   */
  public async askScopes(scopes: string[]): Promise<void> {
    if (!this.tokenProvider.getTokenFor) return;
    await this.tokenProvider.getTokenFor(scopes);
  }

  /**
   * 진단용: 토큰에 들어 있는 위임 권한(scp) 목록. 못 받으면 빈 목록.
   * 화면을 열기만 해도 부르는 곳(관리 › 점검)에서는 silentScopes로 불러 동의 창이 뜨지 않게 한다(R4C-8·R4F-5).
   * strict: 토큰을 못 받은 오류는 던진다(점검 표가 '동의 없음'과 '확인 못 함'을 가리게, R14C-8). 토큰 풀기 실패는 그대로 빈 목록
   */
  public async grantedScopes(scopes?: string[], strict?: boolean): Promise<string[]> {
    let t: string;
    try {
      t = await this.token(scopes);
    } catch (e) {
      if (strict) throw e;
      return [];
    }
    try {
      const part = t.split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
      const json = decodeURIComponent(
        Array.prototype.map.call(atob(part), (c: string) => '%' + ('00' + c.charCodeAt(0).toString(16)).slice(-2)).join('')
      );
      return String(JSON.parse(json).scp || '').split(' ').filter((x) => x);
    } catch {
      return [];
    }
  }

  public async call<T>(
    method: string,
    path: string,
    body?: unknown,
    headers?: Record<string, string>,
    scopes?: string[],
    /** 파일 내용처럼 JSON이어도 그대로(ArrayBuffer) 받기 */
    raw?: boolean,
    opts?: ICallOpts
  ): Promise<T> {
    let url = path.indexOf('https://') === 0 ? path : GRAPH + path;
    if (isTestEnv() && method.toUpperCase() !== 'GET') {
      const g = await this.testGuard().check(method, url, body);
      if (g.kind === 'fake') return g.value as T;
      url = g.url;
      body = g.body;
    }
    const extraHeaders: Record<string, string> = {
      ...(body !== undefined && !isBinary(body) ? { 'Content-Type': 'application/json' } : {}),
      ...(headers || {})
    };
    // 그 엑셀 파일에 세션이 열려 있으면 같은 세션으로(방금 쓴 내용이 바로 보이게, 1.90.2)
    let ws: { id?: string } | undefined;
    if (!extraHeaders['workbook-session-id']) {
      const wm = /\/items\/([^/?]+)\/workbook\//.exec(url);
      if (wm) {
        let key = wm[1];
        try {
          key = decodeURIComponent(key);
        } catch {
          /* 그대로 */
        }
        ws = this.wbSessions[key];
      }
    }
    let sessionDropped = false;
    const payload = body === undefined ? undefined : isBinary(body) ? toBlob(body) : JSON.stringify(body);
    // 네트워크가 끊겼을 때 다시 보내도 안전한 요청.
    // POST(채팅·일정 만들기)와 '이름 바꿔 저장' 업로드는 두 번 처리되면 중복이 생겨 다시 보내지 않는다
    const isPost = method.toUpperCase() === 'POST';
    const noRetry = !!(opts && opts.noRetry);
    const idempotent = !isPost && !noRetry && url.indexOf('conflictBehavior=rename') < 0;
    // 서버가 처리했을 수도 있는 응답(502·504)은 다시 보내도 안전한 요청만 다시
    // 엑셀 세션 열기·닫기는 다시 보내지 않는다(못 열면 세션 없이 하면 되고, 잠김 안내가 두 배로 늦어지지 않게)
    const sessionOp = /\/workbook\/(createSession|closeSession)$/.test(url.split('?')[0]);
    // 503에 Retry-After가 붙었으면 서버가 조절(throttling)로 처리하지 않고 돌려보낸 것이라 판을 건 쓰기(noRetry)도 기다렸다 다시 보낸다(R15C-2).
    // Retry-After가 없는 503은 처리됐을 수도 있어 noRetry면 그대로 던진다
    const throttledRes = (r: Response): boolean => r.status === 429 || (r.status === 503 && !!r.headers.get('Retry-After'));
    const retryable = (r: Response): boolean =>
      !sessionOp &&
      (idempotent ? RETRY_STATUS.indexOf(r.status) >= 0 : r.status === 423 || r.status === 429 || (r.status === 503 && (!noRetry || throttledRes(r))));
    let refreshed = false;
    const L = this.limits;
    /** 요청 과다로 기다린 시간의 합(초) */
    let throttled = 0;
    for (let attempt = 0; ; attempt++) {
      // 토큰은 매번 새로 받는다(오래 기다리는 사이 만료될 수 있음)
      const token = await this.token(scopes, refreshed && attempt > 0);
      // 세션 머리글은 보낼 때마다 다시 본다(세션이 끊겨 세션 없이 바꿨을 수 있음)
      const autoSid = ws && ws.id ? ws.id : undefined;
      const sessHeader: Record<string, string> = autoSid ? { 'workbook-session-id': autoSid } : {};
      let res: Response;
      try {
        res = await timedFetch(
          url,
          { method, headers: { Authorization: `Bearer ${token}`, ...extraHeaders, ...sessHeader }, body: payload },
          // 파일을 올리는 요청(본문이 파일)은 보내는 데도 시간이 걸려 조각 하나만큼 기다린다
          opts && opts.timeoutMs !== undefined ? opts.timeoutMs : payload !== undefined && typeof payload !== 'string' ? L.chunkMs : L.requestMs
        );
      } catch (e) {
        // 시간 제한: 다시 보내지 않는다(같은 시간을 또 기다리게 됨. 쓰기는 서버가 처리했을 수도 있음)
        if (e instanceof FetchTimeout) throw new GraphError(0, TIMEOUT_MSG, 'timeout');
        if (idempotent && attempt < L.maxRetry) {
          await sleep(retryDelay(attempt));
          continue;
        }
        throw new GraphError(0, NETWORK_MSG, 'network');
      }
      // 서버 시각(R16C-5): Date 머리글은 초 단위로 잘려 오니 0.5초를 더한다. 머리글을 읽지 못하는 환경이면 아래 쓰기 응답으로 잰다
      try {
        const dh = res.headers && typeof res.headers.get === 'function' ? res.headers.get('Date') : null;
        const dms = dh ? Date.parse(dh) : NaN;
        if (!isNaN(dms)) this.noteServerTime(dms + 500, Date.now());
      } catch {
        /* 시각을 못 읽어도 요청은 그대로 */
      }
      // 로그인이 만료됐으면 토큰을 새로 받아 한 번만 다시
      if (res.status === 401 && !refreshed && !scopes) {
        refreshed = true;
        continue;
      }
      if (retryable(res) && !(res.status === 423 && opts && opts.noLockRetry)) {
        // 요청 과다(429·503)는 Retry-After를 따라 더 여러 번(합계 상한까지), 그 밖의 일시 오류는 maxRetry번
        const throttle = res.status === 429 || res.status === 503;
        const ms = retryDelay(attempt, res.headers.get('Retry-After'), L.maxWaitSec);
        if (attempt < (throttle ? Math.max(L.throttleRetry, L.maxRetry) : L.maxRetry) && (!throttle || throttled * 1000 + ms <= L.throttleBudgetSec * 1000)) {
          if (throttle) throttled += ms / 1000;
          if (this.onWait) {
            try {
              this.onWait(Math.round(ms / 1000), res.status);
            } catch {
              /* 알림 실패는 무시 */
            }
          }
          await sleep(ms);
          continue;
        }
      }
      if (!res.ok) {
        let msg = `${res.status} ${res.statusText}`;
        let code: string | undefined;
        let innerCode = '';
        try {
          const j = await res.json();
          code = j?.error?.code;
          if (j?.error?.innerError?.code) innerCode = j.error.innerError.code;
          msg = j?.error?.message || msg;
        } catch {
          /* 본문 없음 */
        }
        // 저절로 붙인 엑셀 세션이 만료·끊겼으면 세션 없이 한 번 다시(1.90.2)
        if (autoSid && ws && !sessionDropped && isSessionGone(res.status, `${code || ''} ${innerCode}`, msg)) {
          sessionDropped = true;
          if (ws.id === autoSid) ws.id = undefined;
          continue;
        }
        const err = new GraphError(res.status, msg, code);
        err.fromServer = true;
        if (throttledRes(res)) err.throttled = true;
        throw err;
      }
      if (res.status === 204) return undefined as unknown as T;
      const ct = res.headers.get('Content-Type') || '';
      const out = (!raw && ct.indexOf('json') >= 0 ? await res.json() : await res.arrayBuffer()) as T;
      // 방금 만들거나 내용을 올린 항목의 고친 시각은 그 순간의 서버 시각이다(R16C-5: Date 머리글을 읽지 못하는 브라우저에서도 시계 차이를 알게).
      // 고친 시각을 바꾸지 않을 수 있는 다른 쓰기(PATCH 등)는 재지 않는다
      if (freshStampWrite(method, url) && out && typeof out === 'object' && !(out instanceof ArrayBuffer)) {
        const lm = Date.parse(String((out as { lastModifiedDateTime?: unknown }).lastModifiedDateTime || ''));
        if (!isNaN(lm)) this.noteServerTime(lm, Date.now());
      }
      // 파일 내용을 올렸으면(항목 id·경로 어느 쪽이든) 그 판과 내용을 기억한다(downloadItem이 옛 내용을 받지 않게)
      if (method.toUpperCase() === 'PUT' && /\/content(\?|$)/.test(url) && !raw) this.rememberWrite(out, body);
      return out;
    }
  }

  // ---------- 사이트·드라이브 ----------

  /** https://tenant.sharepoint.com/sites/xxx → siteId */
  public async getSiteId(siteUrl: string): Promise<string> {
    const u = new URL(siteUrl);
    const path = u.pathname.replace(/\/$/, '');
    const site = await this.call<{ id: string }>('GET', `/sites/${u.hostname}:${encodePath(path)}`);
    return site.id;
  }

  /** 사이트의 기본 문서 라이브러리('문서' / Shared Documents) */
  public async getDefaultDriveId(siteId: string): Promise<string> {
    const d = await this.call<{ id: string }>('GET', `/sites/${siteId}/drive?$select=id`);
    return d.id;
  }

  public async getItemByPath(driveId: string, path: string): Promise<IDriveItem | undefined> {
    try {
      return await this.call<IDriveItem>('GET', `/drives/${driveId}/root:${encodePath('/' + path)}`);
    } catch (e) {
      if (isStatus(e, 404)) return undefined;
      throw e;
    }
  }

  public async listChildren(driveId: string, itemId: string): Promise<IDriveItem[]> {
    const out: IDriveItem[] = [];
    let next: string | undefined =
      `/drives/${driveId}/items/${itemId}/children?$top=200` +
      '&$select=id,name,webUrl,size,eTag,lastModifiedDateTime,lastModifiedBy,folder,file,@microsoft.graph.downloadUrl';
    while (next) {
      const page: { value: IDriveItem[]; '@odata.nextLink'?: string } = await this.call('GET', next);
      out.push(...page.value);
      next = page['@odata.nextLink'];
    }
    return out;
  }

  public async download(driveId: string, path: string): Promise<ArrayBuffer> {
    return this.call<ArrayBuffer>('GET', `/drives/${driveId}/root:${encodePath('/' + path)}:/content`, undefined, undefined, undefined, true);
  }

  /**
   * 항목 내용 받기. 방금 이 Graph로 올린 판이면 내려받지 않고 올린 내용을 쓴다(ownWrite: 올린 직후 옛 내용이 오는 일 막기).
   * 브라우저 캐시에서 옛 내용을 받지 않게 cache: 'no-store'로 받고, downloadUrl로 받은 크기가 항목 정보의 크기와 다르면
   * (다른 기기가 방금 고쳐 항목 정보는 새 판인데 내용은 옛 판) Graph content API로 한 번 더 받는다
   */
  public async downloadItem(item: IDriveItem, driveId: string): Promise<ArrayBuffer> {
    const mine = this.ownWrite(item);
    if (mine) return mine;
    const url = item['@microsoft.graph.downloadUrl'];
    if (url) {
      // 사내망·CORS 등으로 downloadUrl이 막히면(fetch 예외) Graph content API로 다시 받는다
      try {
        const res = await timedFetch(url, { cache: 'no-store' }, this.limits.requestMs);
        if (res.ok) {
          const buf = await res.arrayBuffer();
          if (typeof item.size !== 'number' || buf.byteLength === item.size) return buf;
        }
      } catch {
        /* 아래 대체 경로 */
      }
    }
    return this.call<ArrayBuffer>('GET', `/drives/${driveId}/items/${item.id}/content`, undefined, undefined, undefined, true);
  }

  /**
   * 경로에 파일 업로드. 상위 폴더가 없으면 자동 생성된다.
   * conflict: 'rename' → 같은 이름이 있으면 "이름 1.hwp"처럼 새 이름으로 둘 다 보관.
   */
  public async upload(
    driveId: string,
    path: string,
    data: ArrayBuffer,
    conflict: 'rename' | 'replace' | 'fail' = 'rename',
    opts?: ICallOpts
  ): Promise<IDriveItem> {
    const p = encodePath('/' + path);
    if (data.byteLength <= SIMPLE_UPLOAD_LIMIT) {
      return this.call<IDriveItem>(
        'PUT',
        `/drives/${driveId}/root:${p}:/content?@microsoft.graph.conflictBehavior=${conflict}`,
        data,
        undefined,
        undefined,
        undefined,
        opts
      );
    }
    const session = await this.call<{ uploadUrl: string }>(
      'POST',
      `/drives/${driveId}/root:${p}:/createUploadSession`,
      {
        item: { '@microsoft.graph.conflictBehavior': conflict }
      },
      undefined,
      undefined,
      undefined,
      opts
    );
    return this.uploadChunks(session.uploadUrl, data, opts);
  }

  /** 업로드 세션으로 큰 파일을 나눠 올린다(조각마다 몇 번 다시 시도, 끝내 실패하면 세션을 지운다) */
  private async uploadChunks(uploadUrl: string, data: ArrayBuffer, opts?: ICallOpts): Promise<IDriveItem> {
    const L = this.limits;
    let result: IDriveItem | undefined;
    try {
      for (let start = 0; start < data.byteLength; start += CHUNK) {
        const end = Math.min(start + CHUNK, data.byteLength);
        for (let attempt = 0; ; attempt++) {
          let res: Response | undefined;
          try {
            res = await timedFetch(
              uploadUrl,
              {
                method: 'PUT',
                headers: { 'Content-Range': `bytes ${start}-${end - 1}/${data.byteLength}` },
                body: data.slice(start, end)
              },
              L.chunkMs
            );
          } catch (e) {
            // 조각이 시간 안에 안 올라가면 멈춘다(같은 조각을 또 오래 기다리지 않게)
            if (e instanceof FetchTimeout) throw new GraphError(0, TIMEOUT_MSG, 'timeout');
            res = undefined;
          }
          if (res && res.ok) {
            if (res.status === 200 || res.status === 201) result = await res.json();
            break;
          }
          const status = res ? res.status : 0;
          const lockStop = status === 423 && !!opts && !!opts.noLockRetry;
          if (!lockStop && (status === 0 || RETRY_STATUS.indexOf(status) >= 0 || status === 500) && attempt < L.maxRetry) {
            await sleep(retryDelay(attempt, res && res.headers.get('Retry-After'), L.maxWaitSec));
            continue;
          }
          throw new GraphError(status, status ? `큰 파일 올리기 실패 (${status})` : NETWORK_MSG, status ? undefined : 'network');
        }
      }
    } catch (e) {
      fetch(uploadUrl, { method: 'DELETE' }).catch(() => undefined);
      throw e;
    }
    if (!result) throw new GraphError(500, '업로드 결과를 받지 못했습니다');
    return result;
  }

  /** 폴더 경로를 (없으면) 만든다 */
  public async ensureFolder(driveId: string, path: string): Promise<IDriveItem> {
    const existing = await this.getItemByPath(driveId, path);
    if (existing) return existing;
    const parts = path.split('/').filter(Boolean);
    const name = parts.pop() as string;
    const parent = parts.length ? await this.ensureFolder(driveId, parts.join('/')) : undefined;
    const parentRef = parent ? `/drives/${driveId}/items/${parent.id}` : `/drives/${driveId}/root`;
    try {
      return await this.call<IDriveItem>('POST', `${parentRef}/children`, {
        name,
        folder: {},
        '@microsoft.graph.conflictBehavior': 'fail'
      });
    } catch (e) {
      // 동시에 다른 교사가 만든 경우
      if (isStatus(e, 409)) {
        const again = await this.getItemByPath(driveId, path);
        if (again) return again;
      }
      throw e;
    }
  }

  // ---------- 엑셀(Workbook) ----------

  /** 열려 있는 엑셀 세션(파일 id → 세션). 같은 파일을 쓰는 일이 겹치면 하나를 같이 쓴다 */
  private wbSessions: { [itemId: string]: { id?: string; n: number; ready: Promise<string | undefined> } } = {};
  /** 닫는 중인 엑셀 세션(파일 id → 닫기). 파일 전체를 다시 쓰기 전에는 기다린다(세션이 늦게 저장해 덮지 않게) */
  private wbClosing: { [itemId: string]: Promise<void> } = {};

  /**
   * 이 Graph로 방금 올린(PUT …/content) 파일 내용: 항목 id → 그 판(eTag·cTag)과 올린 내용.
   * 올린 직후 다시 읽으면 SharePoint가 항목 정보(eTag)는 새 판을, 내용(downloadUrl)은 옛 판을 줄 때가 있다.
   * 그러면 '읽고 → 고쳐 → If-Match 저장'이 새 eTag로 통과해 옛 내용으로 덮어써, 방금 쓴 것이 사라진다(2.4.0 상담 기록 신고).
   * 받을 항목의 판이 내가 올린 판과 같으면 내려받지 않고 올린 내용을 그대로 쓴다(판이 같으면 그 뒤 아무도 고치지 않은 것)
   */
  private ownWrites: { id: string; eTag?: string; cTag?: string; data: ArrayBuffer }[] = [];

  /** 올린 응답(항목)과 올린 내용을 기억한다 */
  private rememberWrite(item: unknown, body: unknown): void {
    const it = item as IDriveItem | undefined;
    if (!it || typeof it !== 'object' || !it.id || (!it.eTag && !it.cTag)) return;
    if (!(body instanceof ArrayBuffer || ArrayBuffer.isView(body) || Object.prototype.toString.call(body) === '[object ArrayBuffer]')) return;
    const data = toArrayBuffer(body as ArrayBuffer | ArrayBufferView).slice(0);
    this.ownWrites = this.ownWrites.filter((w) => w.id !== it.id);
    if (data.byteLength > OWN_WRITE_BYTES) return;
    this.ownWrites.push({ id: it.id, eTag: it.eTag, cTag: it.cTag, data });
    if (this.ownWrites.length > OWN_WRITE_MAX) this.ownWrites.shift();
  }

  /** 이 항목의 지금 판이 이 Graph로 방금 올린 판이면 그 내용(복사본) */
  public ownWrite(item: IDriveItem): ArrayBuffer | undefined {
    const w = this.ownWrites.find((x) => x.id === item.id);
    if (!w) return undefined;
    const same = (!!item.cTag && !!w.cTag && item.cTag === w.cTag) || (!!item.eTag && !!w.eTag && item.eTag === w.eTag);
    return same ? w.data.slice(0) : undefined;
  }

  /**
   * 엑셀 파일 하나에 '바뀐 내용이 저장되는' 세션을 열고 fn을 실행한 뒤 닫는다(1.90.2).
   * 세션 없이 보내면 요청마다 다른 서버 사본을 볼 수 있어, 방금 쓴 줄이 안 보여 중복으로 쓰거나 잘못 실패로 볼 수 있다.
   * 그동안 그 파일의 workbook 요청에는 세션 머리글이 저절로 붙는다. 세션을 못 열면 세션 없이 한다.
   */
  public async withWorkbookSession<T>(driveId: string, itemId: string, fn: () => Promise<T>): Promise<T> {
    let s = this.wbSessions[itemId];
    if (!s) {
      const ns: { id?: string; n: number; ready: Promise<string | undefined> } = { n: 0, ready: Promise.resolve(undefined) };
      ns.ready = this.call<{ id?: string }>('POST', `/drives/${driveId}/items/${itemId}/workbook/createSession`, { persistChanges: true }).then(
        (r) => {
          ns.id = (r && r.id) || undefined;
          return ns.id;
        },
        () => undefined
      );
      s = ns;
      this.wbSessions[itemId] = s;
    }
    s.n++;
    const id = await s.ready;
    try {
      return await fn();
    } finally {
      s.n--;
      if (s.n === 0 && this.wbSessions[itemId] === s) {
        delete this.wbSessions[itemId];
        // 닫기는 여기서 기다리지 않는다(끝난 일의 단추가 늦게 풀리지 않게). 못 닫아도 몇 분 뒤 저절로 닫힌다.
        // 다만 같은 파일 내용을 통째로 다시 쓰는 일(replaceContent: 되돌리기·자동 복구)은 닫기가 끝난 뒤에 한다
        if (id) {
          const closing: Promise<void> = this.call('POST', `/drives/${driveId}/items/${itemId}/workbook/closeSession`, {}, { 'workbook-session-id': id }).then(
            () => undefined,
            () => undefined
          );
          this.wbClosing[itemId] = closing;
          closing
            .then(() => {
              if (this.wbClosing[itemId] === closing) delete this.wbClosing[itemId];
            })
            .catch(() => undefined);
        }
      }
    }
  }

  public async addTableRows(driveId: string, itemId: string, table: string, rows: (string | number)[][]): Promise<void> {
    await this.call('POST', `/drives/${driveId}/items/${itemId}/workbook/tables/${encodeURIComponent(table)}/rows/add`, {
      index: null,
      values: rows
    });
  }

  /**
   * 표의 한 줄(0부터, 머리글 제외)에서 칸 하나만 고친다. 다른 칸(링크 수식 등)은 건드리지 않는다.
   * 읽은 뒤 누가 줄을 정렬·삭제했을 수 있으니, 쓰기 직전에 그 줄을 다시 읽어 check가 참일 때만 쓴다.
   * 쓰면 true, 줄이 달라져 있으면 false.
   */
  public async setTableCell(
    driveId: string,
    itemId: string,
    table: string,
    index: number,
    col: number,
    value: string,
    check: (values: (string | number)[]) => boolean
  ): Promise<boolean> {
    const base = `/drives/${driveId}/items/${itemId}/workbook`;
    const r = await this.call<{ address: string; values: (string | number)[][] }>(
      'GET',
      `${base}/tables/${encodeURIComponent(table)}/rows/itemAt(index=${index})/range?$select=address,values`
    );
    if (!r || !r.values || !r.values[0] || !check(r.values[0])) return false;
    // '참여기록'!A5:K5 → 시트 이름, 첫 열, 행
    const m = /^(.*)!\$?([A-Z]+)\$?(\d+)/.exec(r.address || '');
    if (!m) return false;
    const sheet = m[1].replace(/^'|'$/g, '').replace(/''/g, "'");
    const colNum = (letters: string): number => letters.split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
    const colName = (n: number): string => {
      let out = '';
      for (let x = n; x > 0; x = Math.floor((x - 1) / 26)) out = String.fromCharCode(65 + ((x - 1) % 26)) + out;
      return out;
    };
    const addr = `${colName(colNum(m[2]) + col)}${m[3]}`;
    await this.call('PATCH', `${base}/worksheets/${encodeURIComponent(sheet)}/range(address='${addr}')`, { values: [[value]] });
    return true;
  }

  /** 표의 열 이름들(순서대로) */
  public async tableColumns(driveId: string, itemId: string, table: string): Promise<string[]> {
    const r = await this.call<{ value: { name: string }[] }>(
      'GET',
      `/drives/${driveId}/items/${itemId}/workbook/tables/${encodeURIComponent(table)}/columns?$select=name`
    );
    return r.value.map((c) => c.name);
  }

  /** 표 맨 오른쪽에 열을 하나 붙인다(기존 행은 빈칸) */
  public async addTableColumn(driveId: string, itemId: string, table: string, name: string): Promise<void> {
    const base = `/drives/${driveId}/items/${itemId}/workbook/tables/${encodeURIComponent(table)}`;
    const range = await this.call<{ rowCount: number }>('GET', `${base}/range?$select=rowCount`);
    const values: string[][] = [[name]];
    for (let i = 1; i < range.rowCount; i++) values.push(['']);
    await this.call('POST', `${base}/columns/add`, { index: null, values });
  }

  // ---------- Copilot (베타) ----------

  /** Microsoft 365 Copilot Chat API로 한 번 묻고 답을 받는다 */
  public async askCopilot(text: string, extra?: string): Promise<string> {
    const scopes = COPILOT_SCOPES.map((s) => `https://graph.microsoft.com/${s}`);
    const conv = await this.call<{ id: string }>('POST', `${GRAPH_BETA}/copilot/conversations`, {}, undefined, scopes);
    const tz = (Intl.DateTimeFormat().resolvedOptions().timeZone as string) || 'Asia/Seoul';
    const r = await this.call<{ messages: { text: string }[] }>(
      'POST',
      `${GRAPH_BETA}/copilot/conversations/${conv.id}/chat`,
      {
        message: { text },
        locationHint: { timeZone: tz },
        contextualResources: { webContext: { isWebEnabled: false } },
        ...(extra ? { additionalContext: [{ text: extra }] } : {})
      },
      undefined,
      scopes
    );
    const last = r.messages && r.messages[r.messages.length - 1];
    const answer = last ? last.text : '';
    // 라이선스가 없으면 오류 대신 '라이선스가 없다'는 답이 온다
    if (/valid license|라이선스가 없|check with your administrator/i.test(answer)) throw new Error('Copilot license required');
    return answer;
  }

  /**
   * 내 계정에 Microsoft 365 Copilot 라이선스가 있는지(읽기만). 읽지 못하면 undefined.
   * Copilot이 403으로 거절했을 때 라이선스가 없는 것인지 권한이 없는 것인지 가리는 데 쓴다
   */
  public async hasCopilotLicense(): Promise<boolean | undefined> {
    try {
      const r = await this.call<{ value: { skuPartNumber?: string; servicePlans?: { servicePlanName?: string; provisioningStatus?: string }[] }[] }>('GET', '/me/licenseDetails?$select=skuPartNumber,servicePlans');
      return r.value.some(
        (x) => /365_copilot/i.test(x.skuPartNumber || '') || (x.servicePlans || []).some((p) => /^M365_COPILOT_(BUSINESS_CHAT|APPS)/i.test(p.servicePlanName || '') && p.provisioningStatus !== 'Disabled')
      );
    } catch {
      return undefined;
    }
  }

  // ---------- 사용자·채팅 ----------

  public async me(): Promise<{ id: string; displayName: string; mail?: string; userPrincipalName: string }> {
    return this.call('GET', '/me?$select=id,displayName,mail,userPrincipalName');
  }

  public async findUser(email?: string, displayName?: string): Promise<{ id: string; displayName: string } | undefined> {
    if (email) {
      try {
        return await this.call('GET', `/users/${encodeURIComponent(email)}?$select=id,displayName`);
      } catch (e) {
        if (!isStatus(e, 404)) throw e;
      }
    }
    if (displayName) {
      const r = await this.call<{ value: { id: string; displayName: string; userPrincipalName?: string }[] }>(
        'GET',
        `/users?$select=id,displayName,userPrincipalName&$filter=displayName eq '${displayName.replace(/'/g, "''")}'`
      );
      // 이름이 같은 학생 계정(26_10415@… 처럼 숫자로 시작)에게 가지 않도록 뺀다
      const staff = r.value.filter((u) => !isStudentAccount(u.userPrincipalName));
      if (staff.length === 1) return { id: staff[0].id, displayName: staff[0].displayName };
    }
    return undefined;
  }

  /**
   * 명단에 계정이 없는 학생(전입생 등)의 학교 계정 찾기(읽기만).
   * guess(짐작한 주소)를 먼저 보고, 없으면 표시 이름이 학번·이름으로 시작하는 학생 계정 중 주소에 학번이 든 것.
   * 이름이 맞는 학생 계정이 꼭 하나일 때만 그 주소(mail, 없으면 UPN).
   * formalName(학생 시트 비고의 정식 이름)을 주면 표시 이름에 그 이름이 들어 있어도 이 학생으로 본다(9회차 R9F-5, 띄어쓰기·영문 대소문자 무시)
   */
  public async findStudentAccount(id: string, name: string, guess?: string, formalName?: string): Promise<string | undefined> {
    const fits = (d?: string): boolean => accountNameFits(d, name, formalName);
    type U = { displayName?: string; mail?: string; userPrincipalName?: string };
    if (guess) {
      try {
        const u = await this.call<U>('GET', `/users/${encodeURIComponent(guess)}?$select=displayName,mail,userPrincipalName`);
        if (fits(u.displayName)) return u.mail || u.userPrincipalName;
      } catch (e) {
        if (!isStatus(e, 404)) throw e;
      }
    }
    const q = (v: string): string => `startswith(displayName,'${v.replace(/'/g, "''")}')`;
    const formal = (formalName || '').trim();
    const r = await this.call<{ value: U[] }>(
      'GET',
      `/users?$select=displayName,mail,userPrincipalName&$top=50&$filter=${encodeURIComponent(`${q(name.trim())} or ${q(id)}${formal ? ` or ${q(formal)}` : ''}`)}`
    );
    const hit = r.value.filter((u) => isStudentAccount(u.userPrincipalName) && (u.userPrincipalName || '').split('@')[0].indexOf(id) >= 0 && fits(u.displayName));
    return hit.length === 1 ? hit[0].mail || hit[0].userPrincipalName : undefined;
  }

  /** 학교 계정 전체(부서·직함 포함, User.Read.All 필요) */
  public async listUsers(): Promise<IDirUser[]> {
    const out: IDirUser[] = [];
    let next: string | undefined =
      '/users?$select=id,displayName,mail,userPrincipalName,department,jobTitle,accountEnabled&$top=999';
    while (next) {
      const page: { value: IDirUser[]; '@odata.nextLink'?: string } = await this.call('GET', next);
      out.push(...page.value);
      next = page['@odata.nextLink'];
    }
    return out;
  }

  /** 메일 주소로 그룹을 찾아 구성원(하위 그룹 포함) 계정만 (GroupMember.Read.All 필요) */
  public async listGroupUsers(groupMail: string): Promise<IDirUser[]> {
    const g = await this.call<{ value: { id: string }[] }>(
      'GET',
      `/groups?$select=id&$filter=mail eq '${groupMail.replace(/'/g, "''")}'`
    );
    if (!g.value.length) throw new GraphError(404, `교사 그룹(${groupMail})을 찾지 못했습니다. 관리자에게 그룹 설정을 확인해 달라고 해 주세요.`);
    const out: IDirUser[] = [];
    let next: string | undefined =
      `/groups/${g.value[0].id}/transitiveMembers/microsoft.graph.user` +
      '?$select=id,displayName,mail,userPrincipalName,department,jobTitle,accountEnabled&$top=999';
    while (next) {
      const page: { value: IDirUser[]; '@odata.nextLink'?: string } = await this.call('GET', next);
      out.push(...page.value);
      next = page['@odata.nextLink'];
    }
    return out;
  }

  /** 그룹 찾기(메일 주소 또는 이름 앞부분) */
  public async searchGroups(q: string): Promise<{ id: string; displayName: string; mail?: string }[]> {
    const v = q.trim().replace(/'/g, "''");
    if (!v) return [];
    const filter = v.indexOf('@') > 0 ? `mail eq '${v}'` : `startswith(displayName,'${v}') or startswith(mail,'${v}')`;
    const r = await this.call<{ value: { id: string; displayName: string; mail?: string }[] }>(
      'GET',
      `/groups?$select=id,displayName,mail&$top=20&$filter=${encodeURIComponent(filter)}`
    );
    return r.value.filter((g) => !!g.mail);
  }

  /** 학교 계정 찾기(이름·메일 앞부분) */
  public async searchUsers(q: string): Promise<IDirUser[]> {
    const v = q.trim().replace(/'/g, "''");
    if (!v) return [];
    const filter = `startswith(displayName,'${v}') or startswith(mail,'${v}') or startswith(userPrincipalName,'${v}')`;
    const r = await this.call<{ value: IDirUser[] }>(
      'GET',
      `/users?$select=id,displayName,mail,userPrincipalName,department,jobTitle,accountEnabled&$top=20&$filter=${encodeURIComponent(filter)}`
    );
    return r.value;
  }

  /** 폴더 안 상대 경로의 항목 지우기(없으면 false) */
  public async deleteAt(driveId: string, folderId: string, rel: string): Promise<boolean> {
    const it = await this.childAt(driveId, folderId, rel);
    if (!it) return false;
    await this.call('DELETE', `/drives/${driveId}/items/${it.id}`);
    return true;
  }

  // ---------- 공유 링크로 폴더 찾기, 폴더 기준 파일 읽고 쓰기 ----------

  /** SharePoint 공유 링크 → 그 항목(드라이브 id, 항목 id) */
  public async resolveShare(url: string): Promise<{ id: string; driveId: string; webUrl: string; name?: string; parentPath?: string }> {
    const b64 = btoa(unescape(encodeURIComponent(url))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
    const it = await this.call<{ id: string; webUrl: string; name?: string; parentReference: { driveId: string; path?: string } }>(
      'GET',
      `/shares/u!${b64}/driveItem?$select=id,name,webUrl,parentReference`
    );
    // 폴더 경로('문서' 기준): 옛 파일인지 알아보는 데만 쓴다
    let parentPath: string | undefined;
    const raw = it.parentReference && it.parentReference.path;
    if (raw) {
      try {
        parentPath = decodeURIComponent(raw.replace(/^.*?root:/, ''));
      } catch {
        parentPath = raw.replace(/^.*?root:/, '');
      }
    }
    return { id: it.id, driveId: it.parentReference.driveId, webUrl: it.webUrl, name: it.name, parentPath };
  }

  /** 폴더 안 상대 경로의 항목(없으면 undefined) */
  public async childAt(driveId: string, folderId: string, rel: string): Promise<IDriveItem | undefined> {
    try {
      return await this.call<IDriveItem>('GET', `/drives/${driveId}/items/${folderId}:${encodePath('/' + rel)}`);
    } catch (e) {
      if (isStatus(e, 404)) return undefined;
      throw e;
    }
  }

  public async downloadAt(driveId: string, folderId: string, rel: string): Promise<ArrayBuffer> {
    return this.call<ArrayBuffer>('GET', `/drives/${driveId}/items/${folderId}:${encodePath('/' + rel)}:/content`, undefined, undefined, undefined, true);
  }

  /** 폴더 안 상대 경로에 저장(같은 이름이면 바꿈, 중간 폴더는 자동 생성, 4MB가 넘으면 나눠 올림: W-13) */
  public async uploadAt(driveId: string, folderId: string, rel: string, data: ArrayBuffer, opts?: ICallOpts): Promise<IDriveItem> {
    return this.uploadIn(driveId, folderId, rel, data, 'replace', opts);
  }

  /** 폴더 안 상대 경로에 파일 올리기(4MB가 넘으면 나눠 올림, 중간 폴더는 자동 생성) */
  public async uploadIn(
    driveId: string,
    folderId: string,
    rel: string,
    data: ArrayBuffer,
    conflict: 'rename' | 'replace' | 'fail' = 'rename',
    opts?: ICallOpts
  ): Promise<IDriveItem> {
    const p = `/drives/${driveId}/items/${folderId}:${encodePath('/' + rel)}`;
    if (data.byteLength <= SIMPLE_UPLOAD_LIMIT)
      return this.call<IDriveItem>('PUT', `${p}:/content?@microsoft.graph.conflictBehavior=${conflict}`, data, undefined, undefined, undefined, opts);
    const session = await this.call<{ uploadUrl: string }>(
      'POST',
      `${p}:/createUploadSession`,
      {
        item: { '@microsoft.graph.conflictBehavior': conflict }
      },
      undefined,
      undefined,
      undefined,
      opts
    );
    return this.uploadChunks(session.uploadUrl, data, opts);
  }

  /**
   * 있는 파일의 내용만 바꾼다(주소·공유·버전 기록은 그대로, 4MB가 넘으면 나눠 올림).
   * ifMatch: 이 판(eTag)일 때만 바꾼다(그사이 누가 고쳤으면 412). 그 파일의 엑셀 세션을 닫는 중이면 닫힌 뒤에 쓴다
   */
  public async replaceContent(driveId: string, itemId: string, data: ArrayBuffer, ifMatch?: string, opts?: ICallOpts): Promise<IDriveItem> {
    const closing = this.wbClosing[itemId];
    if (closing) await closing;
    const p = `/drives/${driveId}/items/${itemId}`;
    const headers = ifMatch ? { 'If-Match': ifMatch } : undefined;
    if (data.byteLength <= SIMPLE_UPLOAD_LIMIT) return this.call<IDriveItem>('PUT', `${p}/content`, data, headers, undefined, undefined, opts);
    const session = await this.call<{ uploadUrl: string }>(
      'POST',
      `${p}/createUploadSession`,
      {
        item: { '@microsoft.graph.conflictBehavior': 'replace' }
      },
      headers,
      undefined,
      undefined,
      opts
    );
    return this.uploadChunks(session.uploadUrl, data, opts);
  }

  public async createFolderIn(driveId: string, parentId: string, name: string): Promise<IDriveItem> {
    return this.call<IDriveItem>('POST', `/drives/${driveId}/items/${parentId}/children`, {
      name,
      folder: {},
      '@microsoft.graph.conflictBehavior': 'fail'
    });
  }

  /** 항목을 다른 폴더로 옮기기 */
  public async moveItem(driveId: string, itemId: string, toDriveId: string, toParentId: string): Promise<IDriveItem> {
    return this.call<IDriveItem>('PATCH', `/drives/${driveId}/items/${itemId}`, {
      parentReference: { driveId: toDriveId, id: toParentId }
    });
  }

  // ---------- SharePoint 목록(예약 알림) ----------

  /** 이름(또는 id)으로 목록 찾기, 없으면 undefined */
  public async getList(siteId: string, name: string): Promise<{ id: string; webUrl: string } | undefined> {
    try {
      return await this.call<{ id: string; webUrl: string }>('GET', `/sites/${siteId}/lists/${encodeURIComponent(name)}?$select=id,webUrl`);
    } catch (e) {
      if (isStatus(e, 404)) return undefined;
      throw e;
    }
  }

  public async createList(
    siteId: string,
    name: string,
    columns: Record<string, unknown>[]
  ): Promise<{ id: string; webUrl: string }> {
    // 목록 만들기는 Sites.Manage.All이 필요하다(관리자만, 처음 한 번 동의 창이 뜰 수 있음)
    return this.call<{ id: string; webUrl: string }>(
      'POST',
      `/sites/${siteId}/lists`,
      { displayName: name, columns, list: { template: 'genericList' } },
      undefined,
      ['https://graph.microsoft.com/Sites.Manage.All']
    );
  }

  public async addListItem(siteId: string, listId: string, fields: Record<string, unknown>): Promise<void> {
    await this.call('POST', `/sites/${siteId}/lists/${listId}/items`, { fields });
  }

  public async myDriveId(): Promise<string> {
    const d = await this.call<{ id: string }>('GET', '/me/drive?$select=id');
    return d.id;
  }

  /** 파일을 지정한 사람들만 볼 수 있게 공유(알림 메일은 보내지 않음) */
  public async shareWith(driveId: string, itemId: string, emails: string[]): Promise<void> {
    for (let i = 0; i < emails.length; i += 50) {
      await this.call('POST', `/drives/${driveId}/items/${itemId}/invite`, {
        recipients: emails.slice(i, i + 50).map((email) => ({ email })),
        requireSignIn: true,
        sendInvitation: false,
        roles: ['read']
      });
    }
  }

  /** 1:1 채팅 번호(없으면 만들고, 이미 있으면 그 채팅을 돌려받음) */
  public async oneOnOneChat(myId: string, otherId: string): Promise<string> {
    const chat = await this.call<{ id: string }>('POST', '/chats', {
      chatType: 'oneOnOne',
      members: [myId, otherId].map((id) => ({
        '@odata.type': '#microsoft.graph.aadUserConversationMember',
        roles: ['owner'],
        'user@odata.bind': `https://graph.microsoft.com/v1.0/users('${id}')`
      }))
    });
    return chat.id;
  }

  /** 1:1 채팅으로 보낸다. 긴급이 거절되면 중요로 다시 보내고, 실제로 붙은 중요도를 돌려준다 */
  public async sendOneOnOne(
    myId: string,
    otherId: string,
    html: string,
    attachments?: IChatAttachment[],
    importance: ChatImportance = 'normal',
    images: IChatImageBytes[] = []
  ): Promise<ChatImportance> {
    return postChatMessage(this, await this.oneOnOneChat(myId, otherId), html, attachments || [], importance, images);
  }
}

/** 카드 첨부 번호(32자리 16진수) */
export function cardAttachmentId(): string {
  let s = '';
  for (let i = 0; i < 32; i++) s += Math.floor(Math.random() * 16).toString(16);
  return s;
}

/**
 * 적응형 카드 한 통 보내기. 카드를 받지 않으면(400) 같은 내용의 글로 보낸다.
 * 무엇으로 보냈는지 돌려준다.
 */
export async function postCardMessage(
  graph: Pick<Graph, 'call'>,
  chatId: string,
  card: Record<string, unknown>,
  fallbackHtml: string
): Promise<'card' | 'html'> {
  const id = cardAttachmentId();
  try {
    await graph.call('POST', `/chats/${chatId}/messages`, {
      body: { contentType: 'html', content: `<attachment id="${id}"></attachment>` },
      attachments: [{ id, contentType: 'application/vnd.microsoft.card.adaptive', contentUrl: null, content: JSON.stringify(card) }]
    });
    return 'card';
  } catch (e) {
    if (!isStatus(e, 400)) throw e;
    await postChatMessage(graph, chatId, fallbackHtml, []);
    return 'html';
  }
}

export type ChatImportance = 'normal' | 'high' | 'urgent';

/** 메시지 안에 넣어 보낼 그림 */
export type IChatImageBytes = Pick<IChatImage, 'base64' | 'type' | 'width' | 'height'>;

/** 채팅 한 통 보내기(첨부·중요도). 긴급이 거절되면(400) 중요로 다시 보낸다 */
export async function postChatMessage(
  graph: Pick<Graph, 'call'>,
  chatId: string,
  html: string,
  attachments: IChatAttachment[],
  importance: ChatImportance = 'normal',
  images: IChatImageBytes[] = []
): Promise<ChatImportance> {
  const tags = attachments.map((a) => `<attachment id="${a.id}"></attachment>`).join('');
  const body = (imp: ChatImportance): unknown => ({
    body: { contentType: 'html', content: html + imageTags(images) + tags },
    ...(images.length ? { hostedContents: hostedContents(images) } : {}),
    ...(imp !== 'normal' ? { importance: imp } : {}),
    ...(attachments.length ? { attachments: attachments.map((a) => ({ id: a.id, contentType: 'reference', contentUrl: a.url, name: a.name })) } : {})
  });
  try {
    await graph.call('POST', `/chats/${chatId}/messages`, body(importance));
    return importance;
  } catch (e) {
    if (importance !== 'urgent' || !isStatus(e, 400)) throw e;
    await graph.call('POST', `/chats/${chatId}/messages`, body('high'));
    return 'high';
  }
}

/** ArrayBuffer, Uint8Array(Buffer 포함), Blob 모두 이진 데이터로 본다 */
export function isBinary(x: unknown): x is ArrayBuffer | ArrayBufferView | Blob {
  return (
    x instanceof ArrayBuffer ||
    ArrayBuffer.isView(x) ||
    (typeof Blob !== 'undefined' && x instanceof Blob) ||
    Object.prototype.toString.call(x) === '[object ArrayBuffer]'
  );
}

export function toArrayBuffer(x: ArrayBuffer | ArrayBufferView): ArrayBuffer {
  if (ArrayBuffer.isView(x)) return x.buffer.slice(x.byteOffset, x.byteOffset + x.byteLength) as ArrayBuffer;
  return x;
}

function toBlob(x: ArrayBuffer | ArrayBufferView | Blob): Blob | ArrayBuffer {
  return typeof Blob !== 'undefined' && x instanceof Blob ? x : toArrayBuffer(x as ArrayBuffer | ArrayBufferView);
}

export function encodePath(path: string): string {
  return path
    .split('/')
    .map((seg) => encodeURIComponent(seg))
    .join('/');
}

/** 오류를 선생님이 알아들을 말로(무엇이 문제이고 어떻게 하면 되는지) */
export function friendlyError(e: unknown): string {
  const err = e as { status?: number; message?: string; code?: string };
  const raw = (err && err.message) || String(e);
  const st = err && err.status;
  if (err && err.code === 'timeout') return TIMEOUT_MSG;
  if (st === 0 || (err && err.code === 'network') || /Failed to fetch|NetworkError|Load failed/i.test(raw)) return NETWORK_MSG;
  if (st === 401) return '로그인이 만료되었습니다. 앱을 닫았다 다시 열거나 다시 로그인해 주세요.';
  // 앱이 상태 번호와 함께 다 적어 둔 한국어 안내(통합 자료 404 등)는 그대로 보인다
  if ((err as { plain?: boolean }).plain && /[가-힣]/.test(raw)) return raw;
  // 영어 원문(Access denied 등)은 선생님께 보이지 않고, 앱이 만든 한국어 설명만 덧붙인다
  const extra = /[가-힣]/.test(raw) ? ` (${raw})` : '';
  if (st === 403) return `이 파일·폴더에 접근할 권한이 없습니다. 관리자에게 권한을 확인해 달라고 해 주세요.${extra}`;
  if (st === 404) return `파일이나 폴더를 찾지 못했습니다. 위치가 바뀌었는지 관리자에게 확인해 주세요.${extra}`;
  if (st === 423) return '다른 분이 파일을 열어 편집 중이라 잠겨 있습니다. 잠시 뒤 다시 해 주세요.';
  if (st === 429 || st === 503 || st === 504) return '요청이 많아 Microsoft 서버가 잠시 쉬어 가라고 합니다. 1~2분 뒤 다시 해 주세요.';
  // 그 밖의 Graph 오류에 영어 원문만 있으면 한국어로 바꾼다(앱이 만든 한국어 문구는 그대로)
  if (typeof st === 'number' && st > 0 && !extra) {
    if (st >= 500) return `Microsoft 서버에 잠시 문제가 생겼습니다. 잠시 뒤 다시 해 주세요. (오류 ${st})`;
    return `요청을 처리하지 못했습니다. 잠시 뒤 다시 해 주세요. 계속되면 관리자에게 알려 주세요. (오류 ${st})`;
  }
  return raw;
}

/** 학생 계정 모양(학번으로 시작: 26_10415@…, 10415@…). 13회차 g2(R13C-5): 학생 판정은 isStudentUpn 하나로(숫자로 시작하는 교직원 별칭은 학생 아님) */
export function isStudentAccount(upn?: string): boolean {
  return isStudentUpn(upn);
}

/** 엑셀 세션 안에서 fn(가짜 Graph처럼 세션을 모르면 그냥 fn) */
export function inWorkbookSession<T>(graph: unknown, driveId: string, itemId: string, fn: () => Promise<T>): Promise<T> {
  const g = graph as Partial<Pick<Graph, 'withWorkbookSession'>>;
  return typeof g.withWorkbookSession === 'function' ? g.withWorkbookSession(driveId, itemId, fn) : fn();
}

/**
 * 엑셀 시트(wsUrl: .../workbook/worksheets/{id}) 보호가 암호 없이 걸려 있으면 잠깐 풀고 fn을 한 뒤 같은 보호를 다시 건다.
 * 암호로 보호되어 있으면(400) 알기 쉬운 오류, 권한 없음(403)은 상태를 그대로 둔 채 다시 던진다. 다시 걸지 못하면 onWarn으로 알린다(학적변동·새 학년도 바꾸기·동아리 칸이 같이 씀)
 */
export async function withSheetUnprotected<T>(graph: Pick<Graph, 'call'>, wsUrl: string, sheet: string, fn: () => Promise<T>, onWarn?: (text: string) => void): Promise<T> {
  const prot = await graph.call<{ protected: boolean; options?: Record<string, unknown> }>('GET', `${wsUrl}/protection`).catch(() => undefined);
  if (!prot || !prot.protected) return fn();
  try {
    await graph.call('POST', `${wsUrl}/protection/unprotect`, {});
  } catch (e) {
    // 암호 보호(400)만 그 뜻으로 알린다. 권한 없음(403)·테스트 보호(testGuard)는 상태 그대로 넘겨 부른 쪽이 알맞게 알리게 한다
    const code = e && typeof e === 'object' ? (e as { code?: string }).code : undefined;
    if (code !== 'testGuard' && isStatus(e, 400)) throw new Error(`'${sheet}' 시트가 암호로 보호되어 있어 바꿀 수 없습니다. 엑셀에서 시트 보호를 푼 뒤 다시 해 주세요.`);
    throw e;
  }
  try {
    return await fn();
  } finally {
    await graph.call('POST', `${wsUrl}/protection/protect`, { options: prot.options || {} }).catch(() =>
      graph.call('POST', `${wsUrl}/protection/protect`, {}).catch(() => {
        if (onWarn) onWarn(`'${sheet}' 시트 보호를 다시 걸지 못했습니다. 엑셀에서 '시트 보호'를 다시 걸어 주세요.`);
      })
    );
  }
}

/** 단위 시험(jest) 중인지: 기다리는 시간을 줄인다 */
export const IN_UNIT_TEST = typeof process !== 'undefined' && !!process.env && !!process.env.JEST_WORKER_ID;
/** 쓴 줄이 덜 보일 때 다시 읽기 전 기다리는 시간(ms). 시험에서 줄인다 */
export const readback = { waitMs: IN_UNIT_TEST ? 1 : 800 };
export const readbackSleep = (i: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, readback.waitMs * (i + 1)));

/** 목록 조회를 @odata.nextLink 끝까지 따라가 모두 모은다({ value } 모양 그대로) */
export async function getAllPages<V>(
  graph: Pick<Graph, 'call'>,
  path: string,
  headers?: Record<string, string>
): Promise<{ value: V[] }> {
  const value: V[] = [];
  let next: string | undefined = path;
  for (let i = 0; next && i < 50; i++) {
    const page: { value: V[]; '@odata.nextLink'?: string } = await graph.call('GET', next, undefined, headers);
    value.push(...(page.value || []));
    next = page['@odata.nextLink'];
  }
  return { value };
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}
