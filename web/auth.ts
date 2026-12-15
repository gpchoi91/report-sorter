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

/** 로그인 때 받는 권한(모든 선생님). 채널 권한은 넣지 않는다(R3U-3·R3F-8) */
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
 * 채널 글쓰기·팀/채널 고르기 권한(W-48: 주간 계획 채널 올리기, 학적변동 채널 알림). REQUIRED_SCOPES(관리 화면 권한 목록)와 같다.
 * 로그인 때는 받지 않고, 채널에 올리거나 채널을 고를 때만 따로 받는다(services/enrollment CHANNEL_SCOPES → getTokenFor).
 * 전에는 로그인 때 함께 받아, 관리자 동의가 없는 학교에서는 올린 날 모든 선생님께 영어 동의 창이 뜨고
 * '거절'·창 닫기면 로그인 자체가 실패했다(R3U-3·R3F-8). 관리자가 미리 동의해 두면 창 없이 조용히 받는다.
 */
export const CHANNEL_GRAPH_SCOPES = [
  'https://graph.microsoft.com/ChannelMessage.Send',
  'https://graph.microsoft.com/Team.ReadBasic.All',
  'https://graph.microsoft.com/Channel.ReadBasic.All'
];

/** 로그인·보통 Graph 호출에 쓰는 권한(채널 권한 없음) */
export const GRAPH_SCOPES = BASE_GRAPH_SCOPES;

/** 이 권한 묶음에 채널 권한이 들어 있는지(동의 창 앞 안내용) */
export function wantsChannel(scopes: string[]): boolean {
  const ch = CHANNEL_GRAPH_SCOPES.map((x) => x.toLowerCase());
  return scopes.some((x) => ch.indexOf(String(x).toLowerCase()) >= 0);
}

/** 채널 기능에 쓰는 위임 권한 이름(관리자에게 부탁할 때 그대로 보이는 글) */
export const CHANNEL_PERM_NAMES = 'ChannelMessage.Send, Team.ReadBasic.All, Channel.ReadBasic.All';

/** 채널 권한 동의 창을 띄우기 직전 안내(화면 위에 고정된 막대, 브라우저) */
export const CHANNEL_CONSENT_NOTICE =
  "채널에 올리거나 채널을 고르려면 Microsoft 권한 확인 창이 한 번 뜹니다(영어일 수 있음). 창에서 '동의'(Accept)를 눌러 주세요. 창이 안 보이면 브라우저 주소창 오른쪽에서 이 사이트의 팝업을 허용해 주세요.";

/** 같은 안내, Teams 안(NAA): 창은 Teams가 띄우므로 브라우저 팝업 이야기는 하지 않는다(R4U-2) */
export const CHANNEL_CONSENT_NOTICE_TEAMS = "채널에 올리거나 채널을 고르려면 Teams가 Microsoft 권한 확인 창을 한 번 띄웁니다(영어일 수 있음). 창에서 '동의'(Accept)를 눌러 주세요.";

/** 채널 권한 확인 창에서 '동의'를 누르지 않았거나 창을 닫았을 때(처음 한 번, 그 기능만 멈춤, 로그인은 그대로) */
export const CHANNEL_DECLINED_TEXT =
  "Microsoft 권한 확인 창에서 '동의'를 누르지 않아(또는 창이 닫혀) 채널에 올리지 않았습니다. 다른 기능은 그대로 쓸 수 있습니다. 다시 하려면 같은 단추를 누르고 창에서 '동의'(Accept)를 눌러 주세요. " +
  `창에 '동의' 단추 대신 '관리자 승인 필요'(Need admin approval)가 보였다면 선생님이 직접 동의할 수 없는 학교 설정입니다. 관리자에게 이 앱의 위임 권한 ${CHANNEL_PERM_NAMES}에 관리자 동의를 부탁해 주세요.`;

/**
 * 웹 버전이 로그인하는 Entra 앱의 자리(관리자에게 전할 위치, R5U-1). Entra에 등록한 앱 이름은 저장소에 정해져 있지 않아(학교가 등록할 때 정함)
 * 이름을 단정하지 않고 클라이언트 ID로 찾게 한다(R6U-5)
 */
export function entraAppWhere(clientId?: string): string {
  const which = clientId ? `클라이언트 ID ${clientId}로 찾은 앱` : '웹 버전이 로그인하는 앱(클라이언트 ID는 웹 앱 설정 app-config.json에 있음)';
  return `Entra 관리 센터 › 앱 등록 › 모든 애플리케이션에서 ${which}(이 앱의 이름은 학교가 등록할 때 정한 이름. ⚙️ 관리 › 점검·정보의 '🔑 앱 권한' 표에 같은 권한이 보임) › API 사용 권한`;
}

/**
 * 관리자 승인이 있어야 하는 학교(R4F-8): 창에서 승인 필요 오류(AADSTS65001·90094 등)가 실제로 왔을 때만 이 글을 보이고,
 * 앱을 다시 열기 전까지는 동의 창을 다시 띄우지 않는다(같은 단추를 되풀이해도 같은 창이 뜨는 일이 없게). 관리자가 동의하면 조용히 받아진다.
 */
export function channelAdminText(clientId?: string): string {
  return (
    `채널 기능에 필요한 권한을 학교 관리자가 승인해야 합니다. 관리자에게 ${entraAppWhere(clientId)}에서 위임 권한 ${CHANNEL_PERM_NAMES}에 '관리자 동의 허용'을 눌러 달라고 부탁해 주세요. ` +
    '앱을 닫았다 다시 열기 전까지는 같은 단추를 눌러도 권한 확인 창을 다시 띄우지 않습니다(관리자가 승인한 뒤에는 그대로 됩니다). 다른 기능은 그대로 쓸 수 있습니다.'
  );
}

/** 클라이언트 ID 없이 쓴 같은 글(시험·안내용) */
export const CHANNEL_ADMIN_TEXT = channelAdminText();

/**
 * 채널 권한 창에서 두 번 '동의'를 누르지 않았을 때(거절·창 닫기, R5U-1). 실수로 닫았을 수도 있으니 관리자 승인이 필요하다고 단정하지 않는다.
 * 같은 창이 되풀이해 뜨지 않게 앱을 다시 열기 전까지는 멈추고, 그 사실과 다시 해 보는 방법(앱 다시 열기)을 함께 알린다.
 */
export function channelStoppedText(clientId?: string): string {
  return (
    "권한 확인 창에서 두 번 모두 '동의'를 누르지 않아(또는 창이 닫혀) 채널 기능을 멈췄습니다. 앱을 닫았다 다시 열기 전까지는 같은 단추를 눌러도 권한 확인 창이 다시 뜨지 않습니다. " +
    "실수로 닫았다면 앱을 닫았다 다시 연 뒤 같은 단추를 누르고 창에서 '동의'(Accept)를 눌러 주세요. " +
    `창에 '동의' 단추 대신 '관리자 승인 필요'(Need admin approval)가 보였다면 관리자에게 ${entraAppWhere(clientId)}에서 위임 권한 ${CHANNEL_PERM_NAMES}에 '관리자 동의 허용'을 부탁해 주세요. 다른 기능은 그대로 쓸 수 있습니다.`
  );
}

/** 클라이언트 ID 없이 쓴 같은 글(시험·안내용) */
export const CHANNEL_STOPPED_TEXT = channelStoppedText();

/** 채널이 아닌 추가 권한(웹 버전 SharePoint 권한 등) 확인 창에서 '동의'를 누르지 않았거나 창을 닫았을 때. 로그인 창이 아니라 [다시 로그인] 단추가 없다(R5U-6) */
export const SCOPE_DECLINED_TEXT =
  "Microsoft 권한 확인 창이 닫혀(또는 '동의'를 누르지 않아) 멈췄습니다. 다른 기능은 그대로 쓸 수 있습니다. 같은 단추를 다시 누르고 창에서 '동의'(Accept)를 눌러 주세요. 계속 안 되면 관리자에게 알려 주세요.";

/** 권한 확인 창이 팝업 차단에 막혔을 때(채널 기능 등, 로그인이 아니라 [다시 로그인] 단추가 없음, R4U-2) */
export function scopePopupBlockedText(inTeams: boolean): string {
  return inTeams
    ? 'Teams가 Microsoft 권한 확인 창을 띄우지 못했습니다. 같은 단추를 다시 눌러 주세요. 계속되면 Teams를 완전히 닫았다 다시 열어 주세요.'
    : 'Microsoft 권한 확인 창이 팝업 차단에 막혔습니다. 브라우저 주소창 오른쪽에서 이 사이트의 팝업을 허용한 뒤 같은 단추를 다시 눌러 주세요.';
}

/** 팝업이 막혀(또는 빈 창으로) 창을 띄우지 못했는지 */
export function isPopupBlocked(e: unknown): boolean {
  const err = (e || {}) as { errorCode?: string; message?: string };
  return /popup_window_error|empty_window_error|popup.*block/i.test(`${err.errorCode || ''} ${err.message || ''}`);
}

/** 권한 확인 창에서 '동의'를 누르지 않았는지(거절 AADSTS65004·access_denied, 창 닫기 user_cancelled) */
export function isDeclined(e: unknown): boolean {
  const err = (e || {}) as { errorCode?: string; message?: string; subError?: string };
  return /AADSTS65004|access_denied|user_cancelled|consent_declined/i.test(`${err.errorCode || ''} ${err.subError || ''} ${err.message || ''}`);
}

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
  if (!res.ok) throw new Error(`앱 설정 파일(app-config.json)을 찾지 못했습니다(오류 ${res.status}). 잠시 뒤 앱을 닫았다 다시 열어 보고, 계속되면 관리자에게 알려 주세요.`);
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
  if (/AADSTS65004|access_denied|consent_declined/i.test(all))
    return "Microsoft 권한 확인 창에서 '동의'를 누르지 않아 멈췄습니다. 다시 하려면 같은 단추를 누르고 창에서 '동의'(Accept)를 눌러 주세요. 계속 안 되면 관리자에게 알려 주세요.";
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
  /** 추가 권한(채널) 동의 창을 띄우기 직전·끝난 뒤 알릴 곳(화면 위 안내 막대). text가 없으면 막대를 닫음 */
  private consent = new Set<(text: string | undefined) => void>();
  /** 채널 권한 창에서 거절·창 닫기를 한 횟수(앱을 연 동안) */
  private channelDeclines = 0;
  /**
   * 채널 권한 창을 더 띄우지 않을 까닭(앱을 다시 열기 전까지, R4F-8·R5U-1).
   * 'admin': 승인 필요 오류가 실제로 옴, 'declined': 두 번 거절·창 닫기(까닭 모름)
   */
  private channelStop: 'admin' | 'declined' | undefined;

  private constructor(private pca: IPublicClientApplication, private loginHint?: string, private inTeams = false, private clientId?: string) {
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
    return new MsalTokenProvider(pca, teams?.user?.loginHint || teams?.user?.userPrincipalName, !!teams, cfg.clientId);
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

  /** 채널 권한 동의 창 안내를 들을 곳(text가 있으면 보이고, undefined면 닫는다). 돌려준 함수로 그만 듣는다 */
  public onConsentNotice(fn: (text: string | undefined) => void): () => void {
    this.consent.add(fn);
    return () => {
      this.consent.delete(fn);
    };
  }

  private tellConsent(text: string | undefined): void {
    this.consent.forEach((f) => {
      try {
        f(text);
      } catch {
        /* 알림 실패는 무시 */
      }
    });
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
    // 채널 권한은 여기서 받지 않는다: 채널 기능을 쓰는 분만 그때 동의(R3U-3). 거절·창 닫기가 로그인을 막지 않게
    const r = await open(GRAPH_SCOPES);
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
      const channel = wantsChannel(scopes);
      const plain = (text: string, x?: unknown): Error =>
        // 상태 번호는 붙이지 않는다(403이면 화면이 '팀 구성원인지 확인'처럼 엉뚱하게 안내함)
        Object.assign(new Error(text), { plain: true, errorCode: x ? (x as { errorCode?: string }).errorCode : undefined });
      // 관리자 승인 안내나 두 번 거절 안내를 이미 했으면 앱을 다시 열기 전까지는 창을 다시 띄우지 않는다(되풀이 막기, R4F-8·R5U-1)
      if (channel && this.channelStop) throw plain(this.channelStop === 'admin' ? channelAdminText(this.clientId) : channelStoppedText(this.clientId));
      // 채널 권한을 처음 받는 때(관리자 동의가 없는 학교): 영어 동의 창이 무엇인지 화면 위에 미리 알린다(R3U-3)
      if (channel) this.tellConsent(this.inTeams ? CHANNEL_CONSENT_NOTICE_TEAMS : CHANNEL_CONSENT_NOTICE);
      try {
        const r = await this.interact(`for:${scopes.join(' ')}`, () => this.pca.acquireTokenPopup(req));
        this.remember(r.account);
        if (channel) this.tellConsent(undefined);
        return r.accessToken;
      } catch (x) {
        // 거절·창 닫기: 로그인은 그대로 두고 이 기능만 멈춘다(안내 막대는 닫음, 오류 글이 까닭을 알림)
        if (channel) this.tellConsent(undefined);
        // 팝업 차단: 로그인이 끊긴 것이 아니라 [다시 로그인] 단추가 없으니 '같은 단추를 다시'로(R4U-2)
        if (isPopupBlocked(x)) throw plain(scopePopupBlockedText(this.inTeams), x);
        // 승인 필요 오류가 실제로 왔을 때만 '관리자가 승인해야 합니다'(R5U-1)
        if (channel && isConsentError(x)) {
          this.channelStop = 'admin';
          throw plain(channelAdminText(this.clientId), x);
        }
        if (channel && isDeclined(x)) {
          // 처음 한 번은 다시 해 볼 수 있게(실수로 닫았을 수 있음). 두 번째부터는 까닭을 단정하지 않고 멈추며, 앱을 다시 열면 된다고 알린다
          this.channelDeclines++;
          if (this.channelDeclines >= 2) {
            this.channelStop = 'declined';
            throw plain(channelStoppedText(this.clientId), x);
          }
          throw plain(CHANNEL_DECLINED_TEXT, x);
        }
        // 채널이 아닌 추가 권한 창을 닫거나 '동의'를 누르지 않음: 로그인 창이 아니라 [다시 로그인] 단추가 없으니 '같은 단추를 다시'로(R5U-6)
        if (isDeclined(x) && !isConsentError(x)) throw plain(SCOPE_DECLINED_TEXT, x);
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
    // 보통 호출은 로그인 권한만(채널 권한은 getTokenFor로 따로, R3U-3)
    const req = { scopes: GRAPH_SCOPES, loginHint: this.loginHint };
    if (this.account) {
      try {
        return (await this.pca.acquireTokenSilent({ ...req, account: this.account, forceRefresh: !!forceRefresh })).accessToken;
      } catch (e) {
        if (this.signingOut) throw e;
        /* 아래에서 다시 시도 */
      }
    }
    if (this.signingOut) throw authError(new InteractionRequiredAuthError('signed_out'), 401);
    try {
      const r = await this.pca.ssoSilent(req);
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
