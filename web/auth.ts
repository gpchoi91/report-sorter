import {
  AccountInfo,
  IPublicClientApplication,
  InteractionRequiredAuthError,
  createNestablePublicClientApplication,
  createStandardPublicClientApplication
} from '@azure/msal-browser';
import { app } from '@microsoft/teams-js';
import { ITokenProvider } from '../src/webparts/reportSorter/services/graph';

export const GRAPH_SCOPES = [
  'https://graph.microsoft.com/User.Read',
  'https://graph.microsoft.com/User.ReadBasic.All',
  'https://graph.microsoft.com/Sites.ReadWrite.All',
  'https://graph.microsoft.com/Chat.Create',
  'https://graph.microsoft.com/ChatMessage.Send',
  'https://graph.microsoft.com/User.Read.All',
  'https://graph.microsoft.com/Files.ReadWrite',
  'https://graph.microsoft.com/GroupMember.Read.All'
];

export interface IWebConfig {
  clientId: string;
  tenantId: string;
}

export async function loadWebConfig(): Promise<IWebConfig> {
  const res = await fetch(`./app-config.json?t=${Date.now()}`);
  return res.json();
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

  /** 버튼 클릭 등 사용자 동작에서 호출 (팝업 차단 방지) */
  public async login(): Promise<void> {
    this.signingOut = false;
    // Teams(NAA)에서는 계정 고르기(prompt)를 쓰지 않는다: 모바일 Teams가 이를 '취소'로 돌려보내는 경우가 있다
    const r = this.inTeams
      ? await this.pca.acquireTokenPopup({ scopes: GRAPH_SCOPES, loginHint: this.loginHint })
      : await this.pca.loginPopup({ scopes: GRAPH_SCOPES, loginHint: this.loginHint, prompt: 'select_account' });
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
      const r = await this.pca.acquireTokenPopup(req);
      this.remember(r.account);
      return r.accessToken;
    }
  }

  /** 동의 창·로그인 창 없이만(이미 동의한 권한일 때) */
  public async getTokenSilentFor(scopes: string[]): Promise<string> {
    if (this.signingOut || !this.account) throw new InteractionRequiredAuthError('no_account');
    return (await this.pca.acquireTokenSilent({ scopes, account: this.account })).accessToken;
  }

  public async getToken(_resource?: string, forceRefresh?: boolean): Promise<string> {
    const req = { scopes: GRAPH_SCOPES, loginHint: this.loginHint };
    if (this.account) {
      try {
        return (await this.pca.acquireTokenSilent({ ...req, account: this.account, forceRefresh: !!forceRefresh })).accessToken;
      } catch (e) {
        if (this.signingOut) throw e;
        /* 아래에서 다시 시도 */
      }
    }
    if (this.signingOut) throw new InteractionRequiredAuthError('signed_out');
    try {
      const r = await this.pca.ssoSilent(req);
      this.remember(r.account);
      return r.accessToken;
    } catch {
      const r = await this.pca.acquireTokenPopup(req);
      this.remember(r.account);
      return r.accessToken;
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
  return raw;
}
