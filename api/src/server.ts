/**
 * 대진고 편의 기능 API 서버(피클 같은 AI 비서가 부르는 HTTPS 주소).
 * Azure Functions 사용자 지정 처리기로 돌고, 로컬에서는 `node api-dist/server.js`로도 돈다.
 *
 * 키 두 가지:
 *  - rsa_… 관리자용: 모든 작업. 앱 관리자만 만들 수 있고, 관리자 작업은 매번 지금도 관리자인지 다시 본다
 *  - rst_… 선생님용: 선생님이 앱에서 쓰는 기능만(관리 탭·M365 관리센터·계정·새 학년도·실행기·비밀번호 바꾸기는 없음)
 * 어느 키든 만든 선생님 본인으로 움직이므로, 그 선생님에게 안 열린 기능은 API로도 안 열린다.
 */
import * as http from 'http';
import { IStore, storeFromEnv } from './blob';
import { IKeyRecord, KeyBook } from './keys';
import { IAuthConfig, ITokenResult, RefreshTokenProvider, authorizeUrl, newPkce, pollDeviceCode, redeemCode, redeemRefresh, startDeviceCode, tokenClaims } from './msauth';
import { KeyRole, hashKey, newId, roleOfKey, sameText, seal, tokenKeyFrom, unseal } from './secret';
import { appConfig, buildCtx, forgetAppData, serial } from './context';
import { ApiError, OPS, allowedOps, findOp, opAllowed } from './ops';
import { IOpInfo, handleRpc } from './mcp';
import { openApi } from './openapi';
import { connectHtml, guideText, keysHtml, setupDoneHtml, setupHtml } from './pages';
import { createHash } from 'crypto';
import { DEFAULT_CONFIG } from '../../src/webparts/reportSorter/services/config';
import { isTestEnv } from '../../src/webparts/reportSorter/services/env';
import { loadTeacherList, teacherSource } from '../../src/webparts/reportSorter/services/teachers';

export const API_VERSION = '1.0.0';

/** 웹 앱과 같은 앱 등록(web/public/app-config.json) */
const DEFAULT_AUTH: IAuthConfig = { clientId: 'b4d31b71-cc7d-41c4-9956-6c987f54624f', tenantId: '0ad4ee59-e973-44f1-b834-9bfe8346a2b4' };
const ROTATE_AFTER_MS = 24 * 60 * 60 * 1000;
const FLOW_TTL_MS = 15 * 60 * 1000;
const MAX_BODY = 256 * 1024;

export interface IServerDeps {
  store: IStore;
  tokenKey: Buffer;
  auth: IAuthConfig;
  /** 밖에서 보이는 주소(앱 등록의 리디렉션 주소와 같아야 함). 없으면 요청의 Host로 */
  publicUrl?: string;
  /** 테스트에서 Microsoft 로그인·앱 자료 읽기를 바꿔 끼운다 */
  hooks?: Partial<IHooks>;
}

interface IHooks {
  startDeviceCode: typeof startDeviceCode;
  pollDeviceCode: typeof pollDeviceCode;
  redeemCode: typeof redeemCode;
  /** 키를 만들어도 되는 사람인지(앱 관리자이거나 선생님 명단에 있어야 함)와 관리자인지. 안 되면 오류 */
  checkCreator(refreshToken: string, auth: IAuthConfig): Promise<{ email: string; name: string; oid?: string; admin: boolean }>;
  /** 작업 실행(키 확인이 끝난 뒤) */
  runOp(rec: IKeyRecord, hash: string, name: string, args: Record<string, unknown>): Promise<unknown>;
}

/** Claude 같은 MCP 클라이언트가 OAuth로 연결을 청한 내용 */
interface IOAuthReq {
  clientId: string;
  clientName?: string;
  redirectUri: string;
  state?: string;
  challenge: string;
}

/** 동적 등록한 MCP 클라이언트 */
interface IOAuthClient {
  name?: string;
  redirectUris: string[];
  /** client_secret을 달라고 한 클라이언트만(해시) */
  secretHash?: string;
  createdAt: string;
}

/** 우리 인증 코드(한 번만, 5분) */
interface IOAuthCode {
  key: string;
  clientId: string;
  redirectUri: string;
  challenge: string;
  until: number;
}

/** 커넥터가 돌아갈 수 있는 주소(Claude 웹·데스크톱). RS_MCP_REDIRECTS(쉼표)로 더할 수 있다 */
export const MCP_REDIRECTS = ['https://claude.ai/api/mcp/auth_callback', 'https://claude.com/api/mcp/auth_callback'];
const CODE_TTL_MS = 5 * 60 * 1000;
/** MCP 본문 한도(파일 올리기 작업 한도에 맞춤) */
const MCP_BODY = Math.max(MAX_BODY, ...OPS.map((o) => o.maxBody || 0)) + 64 * 1024;

interface IFlow {
  label?: string;
  /** Claude 커넥터 연결이면 그 요청 */
  oauth?: IOAuthReq;
  /** 키 목록 화면(/keys) 로그인이면 true: 키를 만들지 않고 관리 화면만 연다 */
  manage?: boolean;
  /** 장치 코드(예비 방식) */
  device?: string;
  /** 브라우저 로그인: PKCE verifier(봉인)와 리디렉션 주소 */
  verifier?: string;
  redirectUri?: string;
  until: number;
}

/** 로그인한 관리자가 키 종류를 고르기 전까지 잠깐 두는 것(리프레시 토큰은 봉인) */
interface IPending {
  label?: string;
  rt: string;
  email: string;
  name: string;
  oid?: string;
  /** 커넥터 연결: 관리자인지와 돌아갈 곳 */
  admin?: boolean;
  oauth?: IOAuthReq;
  until: number;
}
const PENDING_TTL_MS = 10 * 60 * 1000;

/** 키 목록 화면 로그인(리프레시 토큰은 봉인). 부를 때마다 지금도 앱 관리자인지 다시 본다 */
interface IManage {
  rt: string;
  email: string;
  name: string;
  until: number;
}
const MANAGE_TTL_MS = 30 * 60 * 1000;
/** 키를 마지막으로 쓴 때는 한 시간에 한 번만 적는다 */
const TOUCH_EVERY_MS = 60 * 60 * 1000;

const SETUP_CSP = "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; connect-src 'self'; frame-ancestors 'none'; form-action 'none'; base-uri 'none'";

class Limiter {
  private hits: { [k: string]: number[] } = {};
  constructor(private max: number, private windowMs: number) {}
  public ok(k: string): boolean {
    const now = Date.now();
    const list = (this.hits[k] || []).filter((t) => now - t < this.windowMs);
    list.push(now);
    this.hits[k] = list;
    if (Object.keys(this.hits).length > 5000) this.hits = { [k]: list };
    return list.length <= this.max;
  }
}

function send(res: http.ServerResponse, status: number, body: unknown, type = 'application/json; charset=utf-8', headers: Record<string, string> = {}): void {
  const text = typeof body === 'string' ? body : JSON.stringify(body, null, 1);
  res.writeHead(status, {
    'Content-Type': type,
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff',
    'Referrer-Policy': 'no-referrer',
    ...headers
  });
  res.end(text);
}

function fail(res: http.ServerResponse, status: number, message: string): void {
  send(res, status, { ok: false, error: message });
}

async function readBody(req: http.IncomingMessage, max = MAX_BODY): Promise<Record<string, unknown>> {
  const chunks: Buffer[] = [];
  let size = 0;
  for await (const c of req) {
    size += (c as Buffer).length;
    if (size > max) throw new ApiError(413, '보낸 내용이 너무 큽니다.');
    chunks.push(c as Buffer);
  }
  const text = Buffer.concat(chunks).toString('utf8').trim();
  if (!text) return {};
  const type = String(req.headers['content-type'] || '');
  if (type.indexOf('application/x-www-form-urlencoded') >= 0) return Object.fromEntries(new URLSearchParams(text));
  try {
    const v = JSON.parse(text);
    if (!v || typeof v !== 'object' || Array.isArray(v)) throw new Error('object');
    return v as Record<string, unknown>;
  } catch {
    throw new ApiError(400, '보낸 내용이 JSON 객체가 아닙니다.');
  }
}

function bearer(req: http.IncomingMessage): string {
  const h = String(req.headers.authorization || '');
  const m = /^Bearer\s+(\S+)$/i.exec(h);
  if (m) return m[1];
  return String(req.headers['x-api-key'] || '').trim();
}

function clientIp(req: http.IncomingMessage): string {
  const f = String(req.headers['x-forwarded-for'] || '').split(',')[0].trim();
  return f || req.socket.remoteAddress || '?';
}

function baseUrl(req: http.IncomingMessage): string {
  const host = String(req.headers['x-forwarded-host'] || req.headers.host || 'localhost');
  const proto = String(req.headers['x-forwarded-proto'] || (host.startsWith('localhost') ? 'http' : 'https')).split(',')[0];
  return `${proto}://${host.split(',')[0]}`;
}

/** 진짜 Microsoft·앱 자료를 쓰는 기본 동작 */
function realHooks(book: KeyBook, auth: IAuthConfig): IHooks {
  const providers: { [hash: string]: { p: RefreshTokenProvider; rec: IKeyRecord } } = {};
  return {
    startDeviceCode,
    pollDeviceCode,
    redeemCode,
    checkCreator: (refreshToken, a) =>
      serial(async () => {
        let rotated = refreshToken;
        const p = new RefreshTokenProvider(a, refreshToken, (rt) => (rotated = rt));
        const cfg = appConfig();
        forgetAppData();
        const ctx = await buildCtx('admin', `setup:${newId()}`, p, cfg);
        forgetAppData();
        void rotated;
        if (!ctx.access.admin) {
          const list = await loadTeacherList(ctx.graph, teacherSource(cfg, ctx.data.settings, DEFAULT_CONFIG.teacherGroupMail), ctx.data.me.userPrincipalName);
          const me = ctx.myEmail;
          if (!list.some((t) => t.email.toLowerCase() === me || (t.upn || '').toLowerCase() === me || t.id === ctx.data.me.id)) {
            throw new ApiError(403, '앱 선생님 명단에 있는 계정만 키를 만들 수 있습니다.');
          }
        }
        return { email: ctx.myEmail, name: ctx.data.me.displayName, oid: ctx.data.me.id, admin: !!ctx.access.admin };
      }),
    runOp: (rec, hash, name, args) =>
      serial(async () => {
        let entry = providers[hash];
        if (!entry) {
          const found = await book.findByHash(hash);
          if (!found) throw new ApiError(401, '지워진 키입니다.');
          let pending: string | undefined;
          const p = new RefreshTokenProvider(auth, found.refreshToken, (rt) => (pending = rt));
          entry = providers[hash] = { p, rec: found.record };
          // 새 리프레시 토큰은 하루에 한 번만 저장
          const save = async (): Promise<void> => {
            if (!pending) return;
            if (Date.now() - Date.parse(entry.rec.savedAt) < ROTATE_AFTER_MS) return;
            const rt = pending;
            pending = undefined;
            await book.rotate(hash, entry.rec, rt);
            entry.rec = { ...entry.rec, savedAt: new Date().toISOString() };
          };
          (entry as { save?: () => Promise<void> }).save = save;
        }
        const op = name === 'ops' ? undefined : findOp(name);
        if (name !== 'ops' && !op) throw new ApiError(404, `'${name}' 작업은 없습니다. GET /v1/ops 로 목록을 보세요.`);
        const ctx = await buildCtx(rec.role, hash, entry.p, appConfig());
        if (op) {
          const allowed = opAllowed(ctx, op);
          if (!allowed.ok) throw new ApiError(allowed.status, allowed.why);
        }
        try {
          if (name === 'admin-keys') return await book.listWithUse();
          if (name === 'admin-key-revoke') {
            const id = String(args.id || '').trim();
            if (!id) throw new ApiError(400, "'id' 값이 필요합니다.");
            const gone = await book.revoke(id);
            if (!gone) throw new ApiError(404, '그 id의 키가 없습니다.');
            Object.keys(providers).forEach((h) => h.startsWith(id) && delete providers[h]);
            return { revoked: gone };
          }
          if (name === 'ops') return allowedOps(ctx).map((o) => ({ name: o.name, summary: o.summary, write: !!o.write, params: o.params || {} }));
          return await (op as NonNullable<typeof op>).run(ctx, args);
        } finally {
          const s = (entry as { save?: () => Promise<void> }).save;
          if (s) await s().catch(() => undefined);
        }
      })
  };
}

export function createServer(deps: IServerDeps): http.Server {
  const book = new KeyBook(deps.store, deps.tokenKey);
  const hooks: IHooks = { ...realHooks(book, deps.auth), ...(deps.hooks || {}) };
  const setupLimit = new Limiter(20, 10 * 60 * 1000);
  const keyLimit = new Limiter(120, 60 * 1000);
  const badKeyLimit = new Limiter(30, 10 * 60 * 1000);
  const manageLimit = new Limiter(60, 10 * 60 * 1000);
  const touched: { [hash: string]: number } = {};

  const flowName = (id: string): string => `flows/${id.replace(/[^A-Za-z0-9_-]/g, '')}.json`;
  const publicBase = (req: http.IncomingMessage): string => (deps.publicUrl || baseUrl(req)).replace(/\/+$/, '');

  const pendingName = (id: string): string => `pending/${id.replace(/[^A-Za-z0-9_-]/g, '')}.json`;
  const manageName = (id: string): string => `manage/${id.replace(/[^A-Za-z0-9_-]/g, '')}.json`;

  /** 키 목록 화면: 로그인한 계정이 앱 관리자일 때만 관리 표(session)를 준다 */
  async function startManage(tok: ITokenResult): Promise<{ session: string; name: string; email: string }> {
    if (!tok.refresh_token) throw new ApiError(502, 'Microsoft가 오래 쓰는 로그인(리프레시 토큰)을 주지 않았습니다.');
    const who = await adminOnly(tok.refresh_token);
    const id = newId();
    const m: IManage = { rt: seal(tok.refresh_token, deps.tokenKey), email: who.email, name: who.name, until: Date.now() + MANAGE_TTL_MS };
    await deps.store.put(manageName(id), JSON.stringify(m));
    return { session: id, name: who.name, email: who.email };
  }

  /** 지금도 앱 관리자인지(아니면 403) */
  async function adminOnly(rt: string): Promise<{ email: string; name: string }> {
    let who;
    try {
      who = await hooks.checkCreator(rt, deps.auth);
    } catch (e) {
      // 선생님 명단에도 없는 계정이면 403이 온다: 관리자가 아니라는 뜻으로만 알린다
      if ((e as { status?: number }).status !== 403) throw e;
      who = undefined;
    }
    if (!who || !who.admin) throw new ApiError(403, '앱 관리자 계정만 키 목록을 보고 지울 수 있습니다.');
    return who;
  }

  /** 키 목록 화면에서 부를 때: 로그인 표 확인 + 관리자 다시 확인 */
  async function manageOf(req: http.IncomingMessage, body: Record<string, unknown>): Promise<{ id: string; m: IManage }> {
    if (!manageLimit.ok(`manage:${clientIp(req)}`)) throw new ApiError(429, '잠시 뒤에 다시 해 주세요.');
    const id = String(body.session || '');
    const raw = /^[A-Za-z0-9_-]{20,}$/.test(id) ? await deps.store.get(manageName(id)) : undefined;
    if (!raw) throw new ApiError(401, '로그인이 끝났습니다. 다시 로그인해 주세요.');
    const m = JSON.parse(raw) as IManage;
    if (m.until < Date.now()) {
      await deps.store.remove(manageName(id));
      throw new ApiError(401, '30분이 지나 로그인이 끝났습니다. 다시 로그인해 주세요.');
    }
    await adminOnly(unseal(m.rt, deps.tokenKey));
    return { id, m };
  }

  /**
   * 로그인 결과 처리. 키 종류는 서버가 정한다:
   * 일반 선생님은 선생님용 키가 바로 나오고, 앱 관리자만 선생님용·관리자용 중 고른다(10분 안에).
   */
  async function afterLogin(flow: IFlow, tok: ITokenResult): Promise<{ key: string } | { choose: string }> {
    if (!tok.refresh_token) throw new ApiError(502, 'Microsoft가 오래 쓰는 로그인(리프레시 토큰)을 주지 않았습니다.');
    const who = await hooks.checkCreator(tok.refresh_token, deps.auth);
    const oid = who.oid || tokenClaims(tok.access_token).oid;
    if (!who.admin) {
      const made = await book.create({ role: 'teacher', email: who.email, name: who.name, oid, label: flow.label, refreshToken: tok.refresh_token });
      return { key: made.key };
    }
    const id = newId();
    const pend: IPending = { label: flow.label, rt: seal(tok.refresh_token, deps.tokenKey), email: who.email, name: who.name, oid, until: Date.now() + PENDING_TTL_MS };
    await deps.store.put(pendingName(id), JSON.stringify(pend));
    return { choose: id };
  }

  const clientName = (id: string): string => `oauth-clients/${id.replace(/[^A-Za-z0-9_-]/g, '')}.json`;
  const codeName = (id: string): string => `oauth-codes/${id.replace(/[^A-Za-z0-9_-]/g, '')}.json`;
  const redirectsOk = (): string[] =>
    MCP_REDIRECTS.concat(
      String(process.env.RS_MCP_REDIRECTS || '')
        .split(',')
        .map((x) => x.trim())
        .filter((x) => /^https:\/\//.test(x))
    );
  const htmlPage = (res: http.ServerResponse, status: number, html: string): void => {
    res.setHeader('Content-Security-Policy', SETUP_CSP);
    send(res, status, html, 'text/html; charset=utf-8');
  };
  /** OAuth 오류(토큰·등록 주소용 JSON) */
  const oauthFail = (res: http.ServerResponse, status: number, error: string, description: string): void => send(res, status, { error, error_description: description });
  const backTo = (o: IOAuthReq, q: Record<string, string>): string => {
    const u = new URL(o.redirectUri);
    Object.keys(q).forEach((k) => u.searchParams.set(k, q[k]));
    if (o.state) u.searchParams.set('state', o.state);
    return u.toString();
  };

  /** 커넥터 연결: 학교 계정 로그인 뒤 허락 화면(관리자는 권한 종류를 고름) */
  async function connectPage(res: http.ServerResponse, flow: IFlow, o: IOAuthReq, tok: ITokenResult): Promise<void> {
    if (!tok.refresh_token) throw new ApiError(502, 'Microsoft가 오래 쓰는 로그인(리프레시 토큰)을 주지 않았습니다.');
    const who = await hooks.checkCreator(tok.refresh_token, deps.auth);
    const id = newId();
    const pend: IPending = {
      label: flow.label,
      rt: seal(tok.refresh_token, deps.tokenKey),
      email: who.email,
      name: who.name,
      oid: who.oid || tokenClaims(tok.access_token).oid,
      admin: who.admin,
      oauth: o,
      until: Date.now() + PENDING_TTL_MS
    };
    await deps.store.put(pendingName(id), JSON.stringify(pend));
    htmlPage(res, 200, connectHtml(isTestEnv(), { pendingId: id, name: who.name, email: who.email, admin: who.admin, client: o.clientName }));
  }

  /** 키로 누구인지 확인. 안 되면 답을 보내고 undefined */
  async function keyOf(req: http.IncomingMessage, res: http.ServerResponse, headers: Record<string, string> = {}): Promise<{ record: IKeyRecord; hash: string } | undefined> {
    const key = bearer(req);
    const ip = clientIp(req);
    const no = (status: number, msg: string): undefined => {
      send(res, status, { ok: false, error: msg }, undefined, headers);
      return undefined;
    };
    if (!key) return no(401, '접속 키가 없습니다. Authorization: Bearer <키> 로 보내 주세요.');
    if (!roleOfKey(key)) {
      badKeyLimit.ok(ip);
      return no(401, '접속 키 모양이 맞지 않습니다.');
    }
    const found = await book.find(key);
    if (!found) {
      if (!badKeyLimit.ok(ip)) return no(429, '잘못된 키가 너무 많았습니다. 잠시 뒤에 다시 해 주세요.');
      return no(401, '없는 키입니다(지웠거나 잘못 적음).');
    }
    if (!keyLimit.ok(found.hash)) return no(429, '요청이 너무 많습니다. 1분 뒤에 다시 해 주세요.');
    if (Date.now() - (touched[found.hash] || 0) > TOUCH_EVERY_MS) {
      touched[found.hash] = Date.now();
      await book.touch(found.hash).catch(() => undefined);
    }
    return found;
  }

  async function handle(req: http.IncomingMessage, res: http.ServerResponse): Promise<void> {
    const url = new URL(req.url || '/', 'http://x');
    const path = url.pathname.replace(/\/+$/, '') || '/';
    const method = (req.method || 'GET').toUpperCase();

    if (method === 'GET' && (path === '/' || path === '/v1')) {
      return send(res, 200, {
        name: '대진고 편의 기능 API',
        version: API_VERSION,
        env: isTestEnv() ? 'test' : 'production',
        openapi: `${baseUrl(req)}/openapi.json`,
        guide: `${baseUrl(req)}/guide`,
        setup: `${baseUrl(req)}/setup`,
        keys: `${baseUrl(req)}/keys`,
        mcp: `${baseUrl(req)}/mcp`
      });
    }
    if (method === 'GET' && path === '/health') return send(res, 200, { ok: true });
    if (method === 'GET' && path === '/openapi.json') return send(res, 200, openApi(baseUrl(req), API_VERSION));
    if (method === 'GET' && path === '/guide') return send(res, 200, guideText(baseUrl(req)), 'text/plain; charset=utf-8');
    if (method === 'GET' && path === '/setup') {
      res.setHeader('Content-Security-Policy', SETUP_CSP);
      return send(res, 200, setupHtml(isTestEnv()), 'text/html; charset=utf-8');
    }

    // ── 키 목록 화면(앱 관리자만) ──
    if (method === 'GET' && path === '/keys') {
      res.setHeader('Content-Security-Policy', SETUP_CSP);
      return send(res, 200, keysHtml(isTestEnv()), 'text/html; charset=utf-8');
    }
    if (method === 'POST' && path === '/keys/start') {
      if (!setupLimit.ok(`keys-start:${clientIp(req)}`)) return fail(res, 429, '잠시 뒤에 다시 해 주세요.');
      await readBody(req, 1024);
      const id = newId();
      const pk = newPkce();
      const redirectUri = `${publicBase(req)}/setup/callback`;
      const flow: IFlow = { manage: true, verifier: seal(pk.verifier, deps.tokenKey), redirectUri, until: Date.now() + FLOW_TTL_MS };
      await deps.store.put(flowName(id), JSON.stringify(flow));
      return send(res, 200, { ok: true, authorizeUrl: authorizeUrl(deps.auth, redirectUri, id, pk.challenge) });
    }
    if (method === 'POST' && (path === '/keys/list' || path === '/keys/revoke' || path === '/keys/logout')) {
      const body = await readBody(req, 4 * 1024);
      if (path === '/keys/logout') {
        const id = String(body.session || '');
        if (/^[A-Za-z0-9_-]{20,}$/.test(id)) await deps.store.remove(manageName(id));
        return send(res, 200, { ok: true });
      }
      await manageOf(req, body);
      if (path === '/keys/list') return send(res, 200, { ok: true, result: await book.listWithUse() });
      const id = String(body.id || '').trim();
      if (!/^[0-9a-f]{12}$/.test(id)) return fail(res, 400, "'id' 값이 맞지 않습니다.");
      const gone = await book.revoke(id);
      if (!gone) return fail(res, 404, '그 키가 없습니다(이미 지웠을 수 있음). 새로 보기를 눌러 주세요.');
      return send(res, 200, { ok: true, result: { revoked: gone } });
    }

    // ── 브라우저 로그인에서 돌아오는 곳 ──
    if (method === 'GET' && path === '/setup/callback') {
      res.setHeader('Content-Security-Policy', SETUP_CSP);
      const limited = !setupLimit.ok(`callback:${clientIp(req)}`);
      const id = url.searchParams.get('state') || '';
      const raw = id && !limited ? await deps.store.get(flowName(id)) : undefined;
      if (raw) await deps.store.remove(flowName(id));
      const isConnect = !!raw && !!(JSON.parse(raw) as IFlow).oauth;
      const isManage = !!raw && !!(JSON.parse(raw) as IFlow).manage;
      const page = (status: number, r: { key?: string; choose?: string; error?: string }): void =>
        send(
          res,
          status,
          isConnect
            ? connectHtml(isTestEnv(), { error: r.error || '연결하지 못했습니다.' })
            : isManage
              ? keysHtml(isTestEnv(), { error: r.error || '로그인하지 못했습니다.' })
              : setupDoneHtml(isTestEnv(), r),
          'text/html; charset=utf-8'
        );
      if (limited) return page(429, { error: '잠시 뒤에 다시 해 주세요.' });
      if (url.searchParams.get('error')) {
        const d = (url.searchParams.get('error_description') || url.searchParams.get('error') || '').split(/\r?\n/)[0].slice(0, 300);
        return page(400, { error: `Microsoft 로그인이 막혔거나 취소됐습니다. ${d}` });
      }
      if (!raw) return page(404, { error: '로그인 과정을 찾지 못했습니다(이미 썼거나 시간이 지남). 처음부터 다시 해 주세요.' });
      const flow = JSON.parse(raw) as IFlow;
      const code = url.searchParams.get('code') || '';
      if (flow.until < Date.now() || !flow.verifier || !flow.redirectUri || !code) return page(410, { error: '로그인 시간이 지났습니다. 처음부터 다시 해 주세요.' });
      try {
        const tok = await hooks.redeemCode(deps.auth, code, flow.redirectUri, unseal(flow.verifier, deps.tokenKey));
        if (flow.oauth) return await connectPage(res, flow, flow.oauth, tok);
        if (flow.manage) return send(res, 200, keysHtml(isTestEnv(), await startManage(tok)), 'text/html; charset=utf-8');
        return page(200, await afterLogin(flow, tok));
      } catch (e) {
        const status = e instanceof ApiError ? e.status : 400;
        return page(status, { error: (e as Error).message });
      }
    }

    // ── 키 만들기(기본은 브라우저 로그인, mode=device면 장치 코드) ──
    if (method === 'POST' && (path === '/setup/start' || path === '/setup/poll')) {
      if (!setupLimit.ok(`${path}:${clientIp(req)}`) && path === '/setup/start') return fail(res, 429, '잠시 뒤에 다시 해 주세요.');
      const body = await readBody(req);
      if (path === '/setup/start') {
        const label = String(body.label || '').trim().slice(0, 40) || undefined;
        if (body.mode !== 'device') {
          const id = newId();
          const pk = newPkce();
          const redirectUri = `${publicBase(req)}/setup/callback`;
          const flow: IFlow = { label, verifier: seal(pk.verifier, deps.tokenKey), redirectUri, until: Date.now() + FLOW_TTL_MS };
          await deps.store.put(flowName(id), JSON.stringify(flow));
          return send(res, 200, { ok: true, flowId: id, authorizeUrl: authorizeUrl(deps.auth, redirectUri, id, pk.challenge) });
        }
        const d = await hooks.startDeviceCode(deps.auth);
        const id = newId();
        const flow: IFlow = { label, device: seal(d.device_code, deps.tokenKey), until: Date.now() + Math.min(FLOW_TTL_MS, d.expires_in * 1000) };
        await deps.store.put(flowName(id), JSON.stringify(flow));
        return send(res, 200, { ok: true, flowId: id, userCode: d.user_code, verificationUri: d.verification_uri, interval: d.interval || 5, expiresIn: d.expires_in });
      }
      const id = String(body.flowId || '');
      const raw = id ? await deps.store.get(flowName(id)) : undefined;
      if (!raw) return fail(res, 404, '로그인 과정을 찾지 못했습니다. 처음부터 다시 해 주세요.');
      const flow = JSON.parse(raw) as IFlow;
      if (flow.until < Date.now()) {
        await deps.store.remove(flowName(id));
        return fail(res, 410, '로그인 시간이 지났습니다. 처음부터 다시 해 주세요.');
      }
      if (!flow.device) return fail(res, 400, '이 로그인 과정은 브라우저 로그인 방식입니다.');
      let tok;
      try {
        tok = await hooks.pollDeviceCode(deps.auth, unseal(flow.device, deps.tokenKey));
      } catch (e) {
        await deps.store.remove(flowName(id));
        throw new ApiError(400, (e as Error).message);
      }
      if (tok === 'pending') return send(res, 200, { ok: true, pending: true });
      await deps.store.remove(flowName(id));
      return send(res, 200, { ok: true, ...(await afterLogin(flow, tok)) });
    }

    // ── 관리자가 키 종류 고르기 ──
    if (method === 'POST' && path === '/setup/choose') {
      if (!setupLimit.ok(`choose:${clientIp(req)}`)) return fail(res, 429, '잠시 뒤에 다시 해 주세요.');
      const body = await readBody(req);
      const id = String(body.pendingId || '');
      const raw = id ? await deps.store.get(pendingName(id)) : undefined;
      if (!raw) return fail(res, 404, '로그인 정보를 찾지 못했습니다(이미 썼거나 시간이 지남). 처음부터 다시 해 주세요.');
      const pend = JSON.parse(raw) as IPending;
      // 커넥터 연결용 로그인은 여기서 키로 바꾸지 않는다(허락 화면에서만)
      if (pend.oauth) return fail(res, 404, '로그인 정보를 찾지 못했습니다. 처음부터 다시 해 주세요.');
      await deps.store.remove(pendingName(id));
      if (pend.until < Date.now()) return fail(res, 410, '10분이 지났습니다. 처음부터 다시 해 주세요.');
      const role: KeyRole = body.kind === 'admin' ? 'admin' : 'teacher';
      const made = await book.create({ role, email: pend.email, name: pend.name, oid: pend.oid, label: pend.label, refreshToken: unseal(pend.rt, deps.tokenKey) });
      return send(res, 200, { ok: true, key: made.key });
    }

    // ── Claude 커넥터(MCP + OAuth) ──
    if (method === 'GET' && (path === '/.well-known/oauth-protected-resource' || path === '/.well-known/oauth-protected-resource/mcp')) {
      const b = publicBase(req);
      return send(res, 200, { resource: `${b}/mcp`, authorization_servers: [b], bearer_methods_supported: ['header'], scopes_supported: ['rs'], resource_name: '대진고 편의 기능' });
    }
    if (method === 'GET' && (path === '/.well-known/oauth-authorization-server' || path === '/.well-known/oauth-authorization-server/mcp')) {
      const b = publicBase(req);
      return send(res, 200, {
        issuer: b,
        authorization_endpoint: `${b}/oauth/authorize`,
        token_endpoint: `${b}/oauth/token`,
        registration_endpoint: `${b}/oauth/register`,
        response_types_supported: ['code'],
        grant_types_supported: ['authorization_code'],
        code_challenge_methods_supported: ['S256'],
        token_endpoint_auth_methods_supported: ['none', 'client_secret_post', 'client_secret_basic'],
        scopes_supported: ['rs']
      });
    }
    if (method === 'POST' && path === '/oauth/register') {
      if (!setupLimit.ok(`register:${clientIp(req)}`)) return oauthFail(res, 429, 'slow_down', '잠시 뒤에 다시 해 주세요.');
      const body = await readBody(req, 16 * 1024);
      const uris = Array.isArray(body.redirect_uris) ? body.redirect_uris.map((u) => String(u)) : [];
      const allowed = redirectsOk();
      if (!uris.length || uris.some((u) => allowed.indexOf(u) < 0))
        return oauthFail(res, 400, 'invalid_redirect_uri', `돌아갈 주소는 ${allowed.join(', ')} 만 됩니다.`);
      const method0 = String(body.token_endpoint_auth_method || 'none');
      const id = `rsc_${newId()}`;
      const secret = method0 === 'none' ? undefined : `rss_${newId()}${newId()}`;
      const name = String(body.client_name || '').slice(0, 60) || undefined;
      const c: IOAuthClient = { name, redirectUris: uris, secretHash: secret ? hashKey(secret) : undefined, createdAt: new Date().toISOString() };
      await deps.store.put(clientName(id), JSON.stringify(c));
      return send(res, 201, {
        client_id: id,
        client_id_issued_at: Math.floor(Date.now() / 1000),
        ...(secret ? { client_secret: secret, client_secret_expires_at: 0 } : {}),
        client_name: name,
        redirect_uris: uris,
        grant_types: ['authorization_code'],
        response_types: ['code'],
        token_endpoint_auth_method: secret ? method0 : 'none'
      });
    }
    if (method === 'GET' && path === '/oauth/authorize') {
      const q = url.searchParams;
      const bad = (msg: string): void => htmlPage(res, 400, connectHtml(isTestEnv(), { error: msg }));
      if (!setupLimit.ok(`authorize:${clientIp(req)}`)) return bad('잠시 뒤에 다시 해 주세요.');
      const clientId = q.get('client_id') || '';
      const rawC = /^rsc_[A-Za-z0-9_-]+$/.test(clientId) ? await deps.store.get(clientName(clientId)) : undefined;
      if (!rawC) return bad('등록되지 않은 연결 요청입니다.');
      const client = JSON.parse(rawC) as IOAuthClient;
      const redirectUri = q.get('redirect_uri') || (client.redirectUris.length === 1 ? client.redirectUris[0] : '');
      if (client.redirectUris.indexOf(redirectUri) < 0 || redirectsOk().indexOf(redirectUri) < 0) return bad('돌아갈 주소가 맞지 않습니다.');
      const o: IOAuthReq = { clientId, clientName: client.name, redirectUri, state: q.get('state') || undefined, challenge: q.get('code_challenge') || '' };
      if (q.get('response_type') !== 'code') return send(res, 302, '', 'text/plain', { Location: backTo(o, { error: 'unsupported_response_type' }) });
      if (!/^[A-Za-z0-9_-]{43}$/.test(o.challenge) || (q.get('code_challenge_method') || 'plain') !== 'S256')
        return send(res, 302, '', 'text/plain', { Location: backTo(o, { error: 'invalid_request', error_description: 'PKCE(S256)가 필요합니다.' }) });
      const id = newId();
      const pk = newPkce();
      const msRedirect = `${publicBase(req)}/setup/callback`;
      const flow: IFlow = { label: `${o.clientName || 'Claude'} 커넥터`.slice(0, 40), oauth: o, verifier: seal(pk.verifier, deps.tokenKey), redirectUri: msRedirect, until: Date.now() + FLOW_TTL_MS };
      await deps.store.put(flowName(id), JSON.stringify(flow));
      return send(res, 302, '', 'text/plain', { Location: authorizeUrl(deps.auth, msRedirect, id, pk.challenge) });
    }
    if (method === 'POST' && path === '/oauth/approve') {
      if (!setupLimit.ok(`approve:${clientIp(req)}`)) return fail(res, 429, '잠시 뒤에 다시 해 주세요.');
      const body = await readBody(req);
      const id = String(body.pendingId || '');
      const raw = id ? await deps.store.get(pendingName(id)) : undefined;
      if (!raw) return fail(res, 404, '로그인 정보를 찾지 못했습니다(이미 썼거나 시간이 지남). Claude에서 처음부터 다시 연결해 주세요.');
      await deps.store.remove(pendingName(id));
      const pend = JSON.parse(raw) as IPending;
      if (!pend.oauth) return fail(res, 404, '로그인 정보를 찾지 못했습니다.');
      if (pend.until < Date.now()) return fail(res, 410, '10분이 지났습니다. Claude에서 처음부터 다시 연결해 주세요.');
      if (body.kind === 'deny') return send(res, 200, { ok: true, redirect: backTo(pend.oauth, { error: 'access_denied' }) });
      const role: KeyRole = pend.admin && body.kind === 'admin' ? 'admin' : 'teacher';
      const made = await book.create({ role, email: pend.email, name: pend.name, oid: pend.oid, label: pend.label, refreshToken: unseal(pend.rt, deps.tokenKey) });
      const code = `${newId()}${newId()}`;
      const c: IOAuthCode = { key: seal(made.key, deps.tokenKey), clientId: pend.oauth.clientId, redirectUri: pend.oauth.redirectUri, challenge: pend.oauth.challenge, until: Date.now() + CODE_TTL_MS };
      await deps.store.put(codeName(code), JSON.stringify(c));
      return send(res, 200, { ok: true, redirect: backTo(pend.oauth, { code }) });
    }
    if (method === 'POST' && path === '/oauth/token') {
      const body = await readBody(req, 16 * 1024);
      const basic = /^Basic\s+(\S+)$/i.exec(String(req.headers.authorization || ''));
      let clientId = String(body.client_id || '');
      let secret = body.client_secret === undefined ? undefined : String(body.client_secret);
      if (basic) {
        const [u, pw] = Buffer.from(basic[1], 'base64').toString('utf8').split(':');
        clientId = decodeURIComponent(u || '');
        secret = decodeURIComponent(pw || '');
      }
      if (body.grant_type !== 'authorization_code') return oauthFail(res, 400, 'unsupported_grant_type', '인증 코드 방식만 됩니다.');
      const code = String(body.code || '');
      const raw = /^[A-Za-z0-9_-]{20,}$/.test(code) ? await deps.store.get(codeName(code)) : undefined;
      if (raw) await deps.store.remove(codeName(code));
      if (!raw) return oauthFail(res, 400, 'invalid_grant', '코드가 없거나 이미 썼습니다.');
      const c = JSON.parse(raw) as IOAuthCode;
      const rawC = await deps.store.get(clientName(c.clientId));
      const client = rawC ? (JSON.parse(rawC) as IOAuthClient) : undefined;
      if (!client || clientId !== c.clientId) return oauthFail(res, 400, 'invalid_grant', '다른 클라이언트의 코드입니다.');
      if (client.secretHash && (!secret || !sameText(hashKey(secret), client.secretHash))) return oauthFail(res, 401, 'invalid_client', '클라이언트 비밀값이 맞지 않습니다.');
      if (c.until < Date.now()) return oauthFail(res, 400, 'invalid_grant', '코드 시간이 지났습니다.');
      if (body.redirect_uri !== undefined && String(body.redirect_uri) !== c.redirectUri) return oauthFail(res, 400, 'invalid_grant', '돌아갈 주소가 다릅니다.');
      const verifier = String(body.code_verifier || '');
      if (!verifier || !sameText(createHash('sha256').update(verifier).digest('base64url'), c.challenge)) return oauthFail(res, 400, 'invalid_grant', 'PKCE 확인에 실패했습니다.');
      return send(res, 200, { access_token: unseal(c.key, deps.tokenKey), token_type: 'Bearer', scope: 'rs' });
    }
    if (path === '/mcp') {
      if (method !== 'POST') return send(res, 405, { ok: false, error: 'POST로 불러 주세요.' }, undefined, { Allow: 'POST' });
      const found = await keyOf(req, res, { 'WWW-Authenticate': `Bearer resource_metadata="${publicBase(req)}/.well-known/oauth-protected-resource"` });
      if (!found) return;
      const chunks: Buffer[] = [];
      let size = 0;
      for await (const ch of req) {
        size += (ch as Buffer).length;
        if (size > MCP_BODY) return send(res, 413, { jsonrpc: '2.0', id: null, error: { code: -32600, message: '보낸 내용이 너무 큽니다.' } });
        chunks.push(ch as Buffer);
      }
      let msg: unknown;
      try {
        msg = JSON.parse(Buffer.concat(chunks).toString('utf8'));
      } catch {
        return send(res, 400, { jsonrpc: '2.0', id: null, error: { code: -32700, message: 'JSON이 아닙니다.' } });
      }
      const deps2 = {
        serverName: 'daejin-rs',
        version: API_VERSION,
        exists: (n: string) => !!findOp(n),
        listOps: async () => (await hooks.runOp(found.record, found.hash, 'ops', {})) as IOpInfo[],
        runOp: (n: string, a: Record<string, unknown>) => hooks.runOp(found.record, found.hash, n, a)
      };
      const list = Array.isArray(msg) ? msg : [msg];
      const out: Record<string, unknown>[] = [];
      for (const m of list) {
        const r = await handleRpc(m, deps2);
        if (r) out.push(r);
      }
      if (!out.length) {
        res.writeHead(202, { 'Cache-Control': 'no-store' });
        return void res.end();
      }
      return send(res, 200, Array.isArray(msg) ? out : out[0]);
    }

    // ── 키가 필요한 곳 ──
    if (path === '/v1/ops' || path.startsWith('/v1/ops/') || path === '/v1/key') {
      const found = await keyOf(req, res);
      if (!found) return;

      if (path === '/v1/key' && method === 'DELETE') {
        await book.revoke(found.record.id);
        return send(res, 200, { ok: true, result: { revoked: found.record.id } });
      }
      if (path === '/v1/key' && method === 'GET') {
        const r = found.record;
        return send(res, 200, { ok: true, result: { id: r.id, role: r.role, email: r.email, name: r.name, label: r.label, createdAt: r.createdAt } });
      }
      if (path === '/v1/ops' && method === 'GET') {
        return send(res, 200, { ok: true, result: await hooks.runOp(found.record, found.hash, 'ops', {}) });
      }
      const name = decodeURIComponent(path.slice('/v1/ops/'.length));
      if (method !== 'POST' && method !== 'GET') return fail(res, 405, 'GET 또는 POST로 불러 주세요.');
      const op = findOp(name);
      if (op && op.write && method !== 'POST') return fail(res, 405, '바꾸거나 보내는 작업은 POST로 불러 주세요.');
      if (op && op.secret && op.secret.some((k) => url.searchParams.has(k))) return fail(res, 400, `'${op.secret.join("', '")}'은(는) 주소에 넣지 말고 본문(JSON)으로 보내 주세요.`);
      const args: Record<string, unknown> = Object.fromEntries(url.searchParams);
      if (method === 'POST') Object.assign(args, await readBody(req, (op && op.maxBody) || MAX_BODY));
      const result = await hooks.runOp(found.record, found.hash, name, args);
      return send(res, 200, { ok: true, result });
    }

    return fail(res, 404, '없는 주소입니다. /guide 를 보세요.');
  }

  return http.createServer((req, res) => {
    handle(req, res).catch((e: unknown) => {
      const err = e as Error & { status?: number };
      const status = e instanceof ApiError ? e.status : typeof err.status === 'number' && err.status >= 400 && err.status < 600 ? err.status : 500;
      if (status >= 500) console.error(`[rs-api] ${req.method} ${(req.url || '').split('?')[0]}:`, err && err.message);
      if (!res.headersSent) fail(res, status, (err && err.message) || '처리하지 못했습니다.');
      else res.end();
    });
  });
}

export function depsFromEnv(env: NodeJS.ProcessEnv = process.env): IServerDeps {
  const tokenKey = tokenKeyFrom(env.RS_TOKEN_KEY);
  if (!tokenKey) throw new Error('RS_TOKEN_KEY(앱 설정)가 없거나 32바이트 base64가 아닙니다.');
  return {
    store: storeFromEnv(env),
    tokenKey,
    publicUrl: env.RS_PUBLIC_URL || undefined,
    auth: { tenantId: env.RS_TENANT_ID || DEFAULT_AUTH.tenantId, clientId: env.RS_CLIENT_ID || DEFAULT_AUTH.clientId }
  };
}

export { redeemRefresh };
