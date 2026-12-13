/**
 * Microsoft 로그인(브라우저 리디렉션 + PKCE, 예비로 장치 코드)과 키마다의 위임 토큰.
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
export const SIGNIN_SCOPES = 'https://graph.microsoft.com/.default offline_access openid profile';

export interface IDeviceStart {
  device_code: string;
  user_code: string;
  verification_uri: string;
  expires_in: number;
  interval: number;
  message: string;
}

export interface ITokenResult {
  access_token: string;
  refresh_token?: string;
  expires_in: number;
  scope?: string;
}

async function form(url: string, body: Record<string, string>): Promise<{ status: number; json: Record<string, unknown> }> {
  const r = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams(body).toString() });
  let json: Record<string, unknown> = {};
  try {
    json = (await r.json()) as Record<string, unknown>;
  } catch {
    /* 본문 없음 */
  }
  return { status: r.status, json };
}

export async function startDeviceCode(cfg: IAuthConfig): Promise<IDeviceStart> {
  const r = await form(`${LOGIN}/${cfg.tenantId}/oauth2/v2.0/devicecode`, { client_id: cfg.clientId, scope: SIGNIN_SCOPES });
  if (r.status !== 200) throw new Error(`Microsoft 로그인을 시작하지 못했습니다: ${String(r.json.error_description || r.json.error || r.status)}`);
  return r.json as unknown as IDeviceStart;
}

/** 로그인이 끝났으면 토큰, 아직이면 'pending', 끝났지만 실패면 오류 */
export async function pollDeviceCode(cfg: IAuthConfig, deviceCode: string): Promise<ITokenResult | 'pending'> {
  const r = await form(`${LOGIN}/${cfg.tenantId}/oauth2/v2.0/token`, {
    client_id: cfg.clientId,
    grant_type: 'urn:ietf:params:oauth:grant-type:device_code',
    device_code: deviceCode
  });
  if (r.status === 200) return r.json as unknown as ITokenResult;
  const err = String(r.json.error || '');
  if (err === 'authorization_pending' || err === 'slow_down') return 'pending';
  if (err === 'expired_token') throw new Error('로그인 시간이 지났습니다. 처음부터 다시 해 주세요.');
  if (err === 'authorization_declined') throw new Error('로그인을 취소하셨습니다.');
  throw new Error(`로그인하지 못했습니다: ${String(r.json.error_description || err || r.status)}`);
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
    scope: SIGNIN_SCOPES,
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
    scope: SIGNIN_SCOPES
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
export function tokenClaims(accessToken: string): { oid?: string; upn?: string; name?: string; scp?: string } {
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
