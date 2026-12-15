/**
 * Microsoft 로그인(브라우저 리디렉션 + PKCE)과 키마다의 위임 토큰.
 * 장치 코드 로그인은 피싱에 쓰일 수 있어 뺐다(server.ts '키 만들기' 참고).
 * 리디렉션 주소({API}/setup/callback)는 앱 등록의 '모바일 및 데스크톱 애플리케이션' 플랫폼에 넣어야 한다(공용 클라이언트라 비밀 없이 코드를 바꾼다).
 * 편의 기능 웹 앱의 앱 등록(공용 클라이언트 흐름 허용 필요)을 그대로 쓴다 → 이미 관리자 동의된 권한 안에서만 움직인다.
 */
import { createHash, randomBytes } from 'crypto';
import { ITokenProvider } from '../../src/webparts/reportSorter/services/graph';

export interface IAuthConfig {
  tenantId: string;
  clientId: string;
}

const LOGIN = 'https://login.microsoftonline.com';
/**
 * 로그인 때 청하는 권한. 기본은 앱 등록에 이미 동의된 권한(.default).
 * 알아 둘 것: Microsoft 리프레시 토큰은 청한 범위에 묶이지 않고 그 앱 등록에 동의된 **모든** 권한의 토큰으로 바꿀 수 있다.
 * 그래서 여기서 범위를 좁혀도 저장하는 토큰의 힘은 줄지 않는다. 줄이려면 필요한 권한만 동의한 API 전용 앱 등록을 만들고
 * 함수 앱 설정 RS_CLIENT_ID로 그 앱을 쓴다(api/README.md '로그인 권한'). RS_SIGNIN_SCOPES로 로그인 범위를 바꿀 수도 있다.
 */
export const SIGNIN_SCOPES = 'https://graph.microsoft.com/.default offline_access openid profile';
export function signinScopes(env: NodeJS.ProcessEnv = process.env): string {
  const s = String(env.RS_SIGNIN_SCOPES || '').trim();
  if (!s) return SIGNIN_SCOPES;
  // 오래 쓰는 로그인(offline_access)과 사용자 확인(openid)은 늘 넣는다
  const parts = s.split(/\s+/);
  ['offline_access', 'openid', 'profile'].forEach((x) => parts.indexOf(x) < 0 && parts.push(x));
  return parts.join(' ');
}
/** Microsoft 로그인 서버 요청 하나의 시간 한도 */
export const LOGIN_TIMEOUT_MS = 30 * 1000;

export interface ITokenResult {
  access_token: string;
  refresh_token?: string;
  expires_in: number;
  scope?: string;
}

async function form(url: string, body: Record<string, string>): Promise<{ status: number; json: Record<string, unknown> }> {
  let r: Response;
  try {
    r = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams(body).toString(), signal: AbortSignal.timeout(LOGIN_TIMEOUT_MS) });
  } catch (e) {
    const err = new Error(`Microsoft 로그인 서버가 응답하지 않습니다(${(e as Error).name === 'TimeoutError' ? '시간 초과' : '연결 오류'}). 잠시 뒤에 다시 해 주세요.`);
    (err as Error & { status?: number }).status = 504;
    throw err;
  }
  let json: Record<string, unknown> = {};
  try {
    json = (await r.json()) as Record<string, unknown>;
  } catch {
    /* 본문 없음 */
  }
  return { status: r.status, json };
}

export interface IPkce {
  verifier: string;
  challenge: string;
}

export function newPkce(): IPkce {
  const verifier = randomBytes(32).toString('base64url');
  return { verifier, challenge: createHash('sha256').update(verifier).digest('base64url') };
}

/** 학교 계정 로그인 페이지 주소(인증 코드 흐름 + PKCE) */
export function authorizeUrl(cfg: IAuthConfig, redirectUri: string, state: string, challenge: string): string {
  const q = new URLSearchParams({
    client_id: cfg.clientId,
    response_type: 'code',
    redirect_uri: redirectUri,
    response_mode: 'query',
    scope: signinScopes(),
    state,
    code_challenge: challenge,
    code_challenge_method: 'S256',
    prompt: 'select_account'
  });
  return `${LOGIN}/${cfg.tenantId}/oauth2/v2.0/authorize?${q.toString()}`;
}

export async function redeemCode(cfg: IAuthConfig, code: string, redirectUri: string, verifier: string): Promise<ITokenResult> {
  const r = await form(`${LOGIN}/${cfg.tenantId}/oauth2/v2.0/token`, {
    client_id: cfg.clientId,
    grant_type: 'authorization_code',
    code,
    redirect_uri: redirectUri,
    code_verifier: verifier,
    scope: signinScopes()
  });
  if (r.status !== 200) throw new Error(`로그인을 마치지 못했습니다: ${String(r.json.error_description || r.json.error || r.status).split('\r\n')[0]}`);
  return r.json as unknown as ITokenResult;
}

export async function redeemRefresh(cfg: IAuthConfig, refreshToken: string, scope: string): Promise<ITokenResult> {
  const r = await form(`${LOGIN}/${cfg.tenantId}/oauth2/v2.0/token`, {
    client_id: cfg.clientId,
    grant_type: 'refresh_token',
    refresh_token: refreshToken,
    scope: `${scope} offline_access`
  });
  if (r.status !== 200) {
    const err = String(r.json.error || '');
    const msg = String(r.json.error_description || err || r.status);
    const e = new Error(
      err === 'invalid_grant'
        ? `Microsoft 로그인이 만료됐거나 취소됐습니다. 키 만들기 화면에서 다시 로그인해 새 키를 받아 주세요. (${msg.split('\r\n')[0]})`
        : `토큰을 받지 못했습니다: ${msg.split('\r\n')[0]}`
    );
    (e as Error & { status?: number }).status = err === 'invalid_grant' ? 401 : 502;
    throw e;
  }
  return r.json as unknown as ITokenResult;
}

/** 액세스 토큰에서 사용자 정보(서명 확인 없이 읽기만: Microsoft에서 방금 받은 토큰에만 쓴다) */
export function tokenClaims(accessToken: string): { oid?: string; upn?: string; name?: string; scp?: string; preferred_username?: string; email?: string; unique_name?: string } {
  try {
    return JSON.parse(Buffer.from(accessToken.split('.')[1], 'base64url').toString('utf8'));
  } catch {
    return {};
  }
}

/**
 * 한 키의 토큰 공급자. 리프레시 토큰으로 필요한 권한의 액세스 토큰을 받고, 메모리에 잠깐 둔다.
 * 새 리프레시 토큰이 오면 onRotate로 알린다(저장은 부르는 쪽이 하루 한 번 정도만).
 */
export class RefreshTokenProvider implements ITokenProvider {
  private cache: { [scope: string]: { token: string; until: number } } = {};

  constructor(
    private cfg: IAuthConfig,
    private refreshToken: string,
    private onRotate: (rt: string) => void
  ) {}

  private async forScope(scope: string, force = false): Promise<string> {
    const c = this.cache[scope];
    if (!force && c && c.until > Date.now()) return c.token;
    const r = await redeemRefresh(this.cfg, this.refreshToken, scope);
    if (r.refresh_token && r.refresh_token !== this.refreshToken) {
      this.refreshToken = r.refresh_token;
      this.onRotate(r.refresh_token);
    }
    this.cache[scope] = { token: r.access_token, until: Date.now() + Math.max(60, r.expires_in - 300) * 1000 };
    return r.access_token;
  }

  public getToken(resource: string, forceRefresh?: boolean): Promise<string> {
    return this.forScope(`${resource.replace(/\/$/, '')}/.default`, forceRefresh);
  }

  public getTokenFor(scopes: string[]): Promise<string> {
    return this.forScope(scopes.slice().sort().join(' '));
  }

  public getTokenSilentFor(scopes: string[]): Promise<string> {
    return this.forScope(scopes.slice().sort().join(' '));
  }
}
