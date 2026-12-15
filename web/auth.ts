import {
  AccountInfo,
  AuthenticationResult,
  IPublicClientApplication,
  InteractionRequiredAuthError,
  createNestablePublicClientApplication,
  createStandardPublicClientApplication
} from '@azure/msal-browser';
import { app } from '@microsoft/teams-js';
import { ITokenProvider } from '../src/webparts/reportSorter/services/graph';

/** 예전부터 로그인 때 받던 권한(채널 권한에 아직 동의하지 않은 학교도 이것만으로 조용히 로그인된다) */
export const BASE_GRAPH_SCOPES = [
  'https://graph.microsoft.com/User.Read',
  'https://graph.microsoft.com/User.ReadBasic.All',
  'https://graph.microsoft.com/Sites.ReadWrite.All',
  'https://graph.microsoft.com/Chat.Create',
  'https://graph.microsoft.com/ChatMessage.Send',
  'https://graph.microsoft.com/User.Read.All',
  'https://graph.microsoft.com/Files.ReadWrite',
  'https://graph.microsoft.com/GroupMember.Read.All'
];

/**
 * 채널 글쓰기·팀/채널 고르기 권한(W-48: 주간 계획 채널 올리기, 학적변동 채널 알림).
 * 로그인할 때 함께 받아 두어, 기능을 쓰는 중간에 동의 창(팝업 차단에 걸리기 쉬움)이 뜨지 않게 한다. REQUIRED_SCOPES(관리 화면 권한 목록)와 같다
 */
export const CHANNEL_GRAPH_SCOPES = [
  'https://graph.microsoft.com/ChannelMessage.Send',
  'https://graph.microsoft.com/Team.ReadBasic.All',
  'https://graph.microsoft.com/Channel.ReadBasic.All'
];

/** 로그인 때 받는 권한 전부 */
export const GRAPH_SCOPES = [...BASE_GRAPH_SCOPES, ...CHANNEL_GRAPH_SCOPES];

/** 관리자 동의가 필요하거나 아직 동의하지 않은 권한 때문에 실패했는지 */
export function isConsentError(e: unknown): boolean {
  const err = (e || {}) as { errorCode?: string; message?: string; subError?: string };
  return /consent_required|AADSTS65001|AADSTS90094|AADSTS90008/i.test(`${err.errorCode || ''} ${err.subError || ''} ${err.message || ''}`);
}

export interface IWebConfig {
  clientId: string;
  tenantId: string;
}

/** 앱 설정 파일(app-config.json)을 읽는다. 없거나 깨졌으면 알기 쉬운 오류(W-49) */
export async function loadWebConfig(): Promise<IWebConfig> {
  const res = await fetch(`./app-config.json?t=${Date.now()}`);
  if (!res.ok) throw new Error(`앱 설정 파일(app-config.json)을 찾지 못했습니다(오류 ${res.status}). 잠시 뒤 새로 고쳐 보고, 계속되면 관리자에게 알려 주세요.`);
  let cfg: Partial<IWebConfig>;
  try {
    cfg = (await res.json()) as Partial<IWebConfig>;
  } catch {
    throw new Error('앱 설정 파일(app-config.json)을 읽지 못했습니다(내용이 깨졌습니다). 관리자에게 알려 주세요.');
  }
  if (!cfg || typeof cfg.clientId !== 'string' || !cfg.clientId) throw new Error('app-config.json에 Entra 앱(클라이언트) ID가 아직 없습니다.');
  return { clientId: cfg.clientId, tenantId: typeof cfg.tenantId === 'string' ? cfg.tenantId : '' };
}

/** MSAL 오류를 선생님이 알아듣는 말로(W-46). 오류 코드는 errorCode로 남긴다 */
export function authErrorText(e: unknown): string {
  const err = (e || {}) as { errorCode?: string; message?: string };
  const all = `${err.errorCode || ''} ${err.message || String(e)}`;
  if (/popup_window_error|empty_window_error|popup.*block/i.test(all)) return '로그인 창(팝업)이 막혔습니다. 브라우저 주소창 오른쪽에서 팝업을 허용한 뒤 [다시 로그인]을 눌러 주세요.';
  if (/user_cancelled/i.test(all)) return '로그인 창이 닫혔습니다. [다시 로그인]을 눌러 주세요.';
  if (/interaction_in_progress/i.test(all)) return '다른 로그인 창이 이미 열려 있습니다. 그 창을 마친 뒤 다시 해 주세요.';
  if (/consent|AADSTS65001|AADSTS90094/i.test(all)) return '관리자 동의가 필요한 권한이 있습니다. 관리자에게 알려 주세요.';
  if (/no_network_connectivity|endpoints_resolution_error|network/i.test(all)) return '인터넷 연결을 확인한 뒤 다시 해 주세요.';
  if (/signed_out|no_account|login_required|interaction_required|no_tokens_found|token_renewal|monitor_window_timeout|AADSTS50058|AADSTS700082|AADSTS50173/i.test(all))
    return '로그인이 필요합니다. 화면 위의 [다시 로그인]을 눌러 주세요.';
  return `로그인 중 문제가 생겼습니다. [다시 로그인]을 눌러 주세요.${err.errorCode ? ` (오류: ${err.errorCode})` : ''}`;
}

/** MSAL 오류를 한국어 오류로 감싼다(plain: 화면에 그대로, errorCode는 남겨 Copilot 안내 등이 구분하게) */
export function authError(e: unknown, status?: number): Error {
  const err = (e || {}) as { errorCode?: string; name?: string };
  return Object.assign(new Error(authErrorText(e)), { plain: true, errorCode: err.errorCode || err.name, ...(status ? { status } : {}) });
}

/** Teams 안에서 열렸는지 확인 (밖이면 3초 안에 포기) */
export async function initTeams(): Promise<app.Context | undefined> {
  // 데스크톱·웹 Teams는 iframe, 모바일 Teams는 iframe이 아닌 앱 안 웹뷰라 따로 확인한다
  const w = window as unknown as { nativeInterface?: unknown; webkit?: { messageHandlers?: unknown } };
  const mobileHost = !!w.nativeInterface || !!(w.webkit && w.webkit.messageHandlers) || /Teams/i.test(navigator.userAgent);
  if (window.parent === window && !window.opener && !mobileHost) return undefined;
  try {
    await Promise.race([app.initialize(), new Promise((_, rej) => setTimeout(() => rej(new Error('timeout')), mobileHost && window.parent === window ? 6000 : 3000))]);
    return await app.getContext();
  } catch {
    return undefined;
  }
}

export class MsalTokenProvider implements ITokenProvider {
  private account: AccountInfo | undefined;
  /** 로그아웃 중·뒤에는 조용한 로그인·로그인 창을 띄우지 않는다(앞 선생님 계정으로 다시 들어가는 일 방지) */
  private signingOut = false;
  /** 열려 있는 로그인·동의 창(같은 요청이 겹치면 함께 기다린다: interaction_in_progress 방지, W-45) */
  private pending: { key: string; p: Promise<AuthenticationResult> } | undefined;
  /** 조용한 로그인이 안 되어 '다시 로그인'이 필요할 때 알릴 곳 */
  private needLogin = new Set<() => void>();

  private constructor(private pca: IPublicClientApplication, private loginHint?: string, private inTeams = false) {
    // NAA(특히 모바일 Teams)에서는 Teams가 아는 계정을 loginHint로 찾아야 조용한 로그인이 된다
    this.account =
      (loginHint ? pca.getAccount({ loginHint }) || undefined : undefined) || pca.getActiveAccount() || pca.getAllAccounts()[0] || undefined;
  }

  public static async create(cfg: IWebConfig, teams?: app.Context): Promise<MsalTokenProvider> {
    const conf = {
      auth: {
        clientId: cfg.clientId,
        authority: `https://login.microsoftonline.com/${cfg.tenantId || 'organizations'}`,
        // 테스트 주소(…/staging/)도 운영과 같은 출처의 운영 redirect.html을 쓴다(Entra 앱에 등록된 주소 하나로 둘 다 로그인)
        redirectUri: new URL('redirect.html', window.location.href.split('?')[0].replace(/\/staging\/.*$/, '/')).href,
        supportsNestedAppAuth: true
      },
      cache: { cacheLocation: 'localStorage' as const }
    };
    // Teams 안에서는 NAA(중첩 앱 인증)로 Teams가 로그인을 대신 처리한다
    const pca = teams ? await createNestablePublicClientApplication(conf) : await createStandardPublicClientApplication(conf);
    return new MsalTokenProvider(pca, teams?.user?.loginHint || teams?.user?.userPrincipalName, !!teams);
  }

  public get signedIn(): boolean {
    return !!this.account;
  }

  /** 조용한 로그인이 안 되어 사용자가 [다시 로그인]을 눌러야 할 때 부른다. 돌려준 함수로 그만 듣는다 */
  public onNeedLogin(fn: () => void): () => void {
    this.needLogin.add(fn);
    return () => {
      this.needLogin.delete(fn);
    };
  }

  /** 로그인·동의 창은 한 번에 하나만(같은 요청이면 함께 기다리고, 다른 요청이면 앞 창이 끝난 뒤) */
  private async interact(key: string, fn: () => Promise<AuthenticationResult>): Promise<AuthenticationResult> {
    const cur = this.pending;
    if (cur && cur.key === key) return cur.p;
    if (cur) await cur.p.catch(() => undefined);
    const p = fn();
    this.pending = { key, p };
    try {
      return await p;
    } finally {
      if (this.pending && this.pending.p === p) this.pending = undefined;
    }
  }

  /** 버튼 클릭 등 사용자 동작에서 호출 (팝업 차단 방지) */
  public async login(): Promise<void> {
    this.signingOut = false;
    // Teams(NAA)에서는 계정 고르기(prompt)를 쓰지 않는다: 모바일 Teams가 이를 '취소'로 돌려보내는 경우가 있다
    const open = (scopes: string[]): Promise<AuthenticationResult> =>
      this.interact(`login:${scopes.length}`, () =>
        this.inTeams
          ? this.pca.acquireTokenPopup({ scopes, loginHint: this.loginHint })
          : this.pca.loginPopup({ scopes, loginHint: this.loginHint, prompt: 'select_account' })
      );
    let r: AuthenticationResult;
    try {
      r = await open(GRAPH_SCOPES);
    } catch (e) {
      // 채널 권한에 관리자 동의가 아직 없는 학교: 예전 권한만으로 로그인(채널 기능을 쓸 때 다시 동의를 묻는다)
      if (!isConsentError(e)) throw e;
      r = await open(BASE_GRAPH_SCOPES);
    }
    this.account = r.account || undefined;
    if (this.account) this.pca.setActiveAccount(this.account);
  }

  /** 화면 없이 로그인 시도 (Teams 안에서는 대부분 성공) */
  public async trySilent(): Promise<boolean> {
    try {
      await this.getToken();
      return true;
    } catch {
      return false;
    }
  }

  /** Copilot처럼 추가 권한이 필요할 때: 조용히 시도하고 안 되면 동의 창을 띄운다 */
  public async getTokenFor(scopes: string[]): Promise<string> {
    if (this.signingOut) throw new InteractionRequiredAuthError('signed_out');
    const req = { scopes, account: this.account, loginHint: this.loginHint };
    try {
      if (!this.account) throw new InteractionRequiredAuthError('no_account');
      return (await this.pca.acquireTokenSilent({ ...req, account: this.account })).accessToken;
    } catch {
      try {
        const r = await this.interact(`for:${scopes.join(' ')}`, () => this.pca.acquireTokenPopup(req));
        this.remember(r.account);
        return r.accessToken;
      } catch (x) {
        throw authError(x);
      }
    }
  }

  /** 동의 창·로그인 창 없이만(이미 동의한 권한일 때) */
  public async getTokenSilentFor(scopes: string[]): Promise<string> {
    if (this.signingOut || !this.account) throw new InteractionRequiredAuthError('no_account');
    return (await this.pca.acquireTokenSilent({ scopes, account: this.account })).accessToken;
  }

  public async getToken(_resource?: string, forceRefresh?: boolean): Promise<string> {
    const req = { scopes: GRAPH_SCOPES, loginHint: this.loginHint };
    // 채널 권한(W-48)에 아직 동의하지 않은 학교도 예전 권한만으로 조용히 이어 쓴다
    const tries = [GRAPH_SCOPES, BASE_GRAPH_SCOPES];
    if (this.account) {
      for (const scopes of tries) {
        try {
          return (await this.pca.acquireTokenSilent({ ...req, scopes, account: this.account, forceRefresh: !!forceRefresh })).accessToken;
        } catch (e) {
          if (this.signingOut) throw e;
          /* 다음 권한 묶음, 그다음 아래에서 다시 시도 */
        }
      }
    }
    if (this.signingOut) throw authError(new InteractionRequiredAuthError('signed_out'), 401);
    try {
      let r: AuthenticationResult;
      try {
        r = await this.pca.ssoSilent(req);
      } catch (e) {
        if (!isConsentError(e)) throw e;
        r = await this.pca.ssoSilent({ ...req, scopes: BASE_GRAPH_SCOPES });
      }
      this.remember(r.account);
      return r.accessToken;
    } catch (e) {
      // 웹(Teams 밖): 사용자 클릭 없이 로그인 창을 띄우면 팝업 차단에 걸린다. [다시 로그인] 안내만 하고 멈춘다(W-45).
      // Teams 안(NAA)의 로그인 창은 Teams가 띄워 주므로 그대로 쓴다
      if (!this.inTeams) {
        this.needLogin.forEach((f) => f());
        throw authError(e, 401);
      }
      try {
        const r = await this.interact('graph', () => this.pca.acquireTokenPopup(req));
        this.remember(r.account);
        return r.accessToken;
      } catch (x) {
        throw authError(x, 401);
      }
    }
  }

  /**
   * 로그아웃(공용 PC): Microsoft 계정에서도 로그아웃하는 창을 띄우고, 이 브라우저에 남은 로그인 정보를 지운다.
   * 창이 막히면 로그인 정보만 지우고 false(다음에 열 때 계정을 고르는 창이 뜬다)
   */
  public async signOut(): Promise<boolean> {
    const account = this.account;
    // 계정은 로그아웃 창이 끝날 때까지 남겨 둔다: 함께 보내는 개인 설정 저장이 저장된 토큰으로 마무리되게
    this.signingOut = true;
    try {
      // 로그아웃 뒤 이 창은 그대로 둔다(새로 고치지 않음)
      await this.pca.logoutPopup({ account });
      this.account = undefined;
      return true;
    } catch {
      this.account = undefined;
      try {
        await this.pca.clearCache();
      } catch {
        /* 무시 */
      }
      return false;
    }
  }

  private remember(a: AccountInfo | null | undefined): void {
    if (!a) return;
    this.account = a;
    this.pca.setActiveAccount(a);
  }
}

/** 로그인 오류를 선생님이 이해할 수 있는 말로 */
export function loginErrorText(e: unknown): string {
  const err = e as { errorCode?: string; subError?: string; message?: string };
  const code = err.errorCode || '';
  const raw = err.message || String(e);
  if (code === 'user_cancelled' || /user_cancelled/.test(raw))
    return '로그인 창이 닫혔습니다. 아래 [다시 로그인]을 눌러 주세요. 계속 같으면 Teams 앱을 최신으로 업데이트하거나 [브라우저에서 열기]로 들어가 주세요.';
  if (/consent|AADSTS65001|AADSTS90094/.test(raw)) return '관리자 동의가 필요한 권한이 있습니다. 관리자에게 알려 주세요. (' + raw + ')';
  // 앱이 만든 한국어 문구(설정 파일 없음 등)는 그대로, MSAL 영어 원문은 한국어로(W-46)
  return /[가-힣]/.test(raw) ? raw : authErrorText(e);
}
