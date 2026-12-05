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
  if (window.parent === window && !window.opener) return undefined;
  try {
    await Promise.race([app.initialize(), new Promise((_, rej) => setTimeout(() => rej(new Error('timeout')), 3000))]);
    return await app.getContext();
  } catch {
    return undefined;
  }
}

export class MsalTokenProvider implements ITokenProvider {
  private account: AccountInfo | undefined;

  private constructor(private pca: IPublicClientApplication, private loginHint?: string) {
    this.account = pca.getActiveAccount() || pca.getAllAccounts()[0] || undefined;
  }

  public static async create(cfg: IWebConfig, teams?: app.Context): Promise<MsalTokenProvider> {
    const conf = {
      auth: {
        clientId: cfg.clientId,
        authority: `https://login.microsoftonline.com/${cfg.tenantId || 'organizations'}`,
        redirectUri: new URL('redirect.html', window.location.href).href,
        supportsNestedAppAuth: true
      },
      cache: { cacheLocation: 'localStorage' as const }
    };
    // Teams 안에서는 NAA(중첩 앱 인증)로 Teams가 로그인을 대신 처리한다
    const pca = teams ? await createNestablePublicClientApplication(conf) : await createStandardPublicClientApplication(conf);
    return new MsalTokenProvider(pca, teams?.user?.loginHint || teams?.user?.userPrincipalName);
  }

  public get signedIn(): boolean {
    return !!this.account;
  }

  /** 버튼 클릭 등 사용자 동작에서 호출 (팝업 차단 방지) */
  public async login(): Promise<void> {
    const r = await this.pca.loginPopup({ scopes: GRAPH_SCOPES, loginHint: this.loginHint, prompt: 'select_account' });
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
    const req = { scopes, account: this.account, loginHint: this.loginHint };
    try {
      if (!this.account) throw new InteractionRequiredAuthError('no_account');
      return (await this.pca.acquireTokenSilent({ ...req, account: this.account })).accessToken;
    } catch {
      return (await this.pca.acquireTokenPopup(req)).accessToken;
    }
  }

  public async getToken(_resource?: string): Promise<string> {
    const req = { scopes: GRAPH_SCOPES, account: this.account, loginHint: this.loginHint };
    try {
      if (this.account) return (await this.pca.acquireTokenSilent({ ...req, account: this.account })).accessToken;
      const r = await this.pca.ssoSilent(req);
      this.account = r.account || undefined;
      if (this.account) this.pca.setActiveAccount(this.account);
      return r.accessToken;
    } catch (e) {
      if (e instanceof InteractionRequiredAuthError || !this.account) {
        const r = await this.pca.acquireTokenPopup(req);
        this.account = r.account || undefined;
        if (this.account) this.pca.setActiveAccount(this.account);
        return r.accessToken;
      }
      throw e;
    }
  }
}
