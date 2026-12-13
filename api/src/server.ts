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
import { KeyRole, newId, roleOfKey, seal, tokenKeyFrom, unseal } from './secret';
import { appConfig, buildCtx, forgetAppData, serial } from './context';
import { ApiError, allowedOps, findOp, opAllowed } from './ops';
import { openApi } from './openapi';
import { guideText, setupDoneHtml, setupHtml } from './pages';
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

interface IFlow {
  label?: string;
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
  until: number;
}
const PENDING_TTL_MS = 10 * 60 * 1000;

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

function send(res: http.ServerResponse, status: number, body: unknown, type = 'application/json; charset=utf-8'): void {
  const text = typeof body === 'string' ? body : JSON.stringify(body, null, 1);
  res.writeHead(status, {
    'Content-Type': type,
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff',
    'Referrer-Policy': 'no-referrer'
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
          if (name === 'admin-keys') return (await book.list()).map(({ hash: _h, ...k }) => k);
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

  const flowName = (id: string): string => `flows/${id.replace(/[^A-Za-z0-9_-]/g, '')}.json`;
  const publicBase = (req: http.IncomingMessage): string => (deps.publicUrl || baseUrl(req)).replace(/\/+$/, '');

  const pendingName = (id: string): string => `pending/${id.replace(/[^A-Za-z0-9_-]/g, '')}.json`;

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
        setup: `${baseUrl(req)}/setup`
      });
    }
    if (method === 'GET' && path === '/health') return send(res, 200, { ok: true });
    if (method === 'GET' && path === '/openapi.json') return send(res, 200, openApi(baseUrl(req), API_VERSION));
    if (method === 'GET' && path === '/guide') return send(res, 200, guideText(baseUrl(req)), 'text/plain; charset=utf-8');
    if (method === 'GET' && path === '/setup') {
      res.setHeader('Content-Security-Policy', SETUP_CSP);
      return send(res, 200, setupHtml(isTestEnv()), 'text/html; charset=utf-8');
    }

    // ── 브라우저 로그인에서 돌아오는 곳 ──
    if (method === 'GET' && path === '/setup/callback') {
      res.setHeader('Content-Security-Policy', SETUP_CSP);
      const page = (status: number, r: { key?: string; choose?: string; error?: string }): void => send(res, status, setupDoneHtml(isTestEnv(), r), 'text/html; charset=utf-8');
      if (!setupLimit.ok(`callback:${clientIp(req)}`)) return page(429, { error: '잠시 뒤에 다시 해 주세요.' });
      const id = url.searchParams.get('state') || '';
      const raw = id ? await deps.store.get(flowName(id)) : undefined;
      if (raw) await deps.store.remove(flowName(id));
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
      await deps.store.remove(pendingName(id));
      const pend = JSON.parse(raw) as IPending;
      if (pend.until < Date.now()) return fail(res, 410, '10분이 지났습니다. 처음부터 다시 해 주세요.');
      const role: KeyRole = body.kind === 'admin' ? 'admin' : 'teacher';
      const made = await book.create({ role, email: pend.email, name: pend.name, oid: pend.oid, label: pend.label, refreshToken: unseal(pend.rt, deps.tokenKey) });
      return send(res, 200, { ok: true, key: made.key });
    }

    // ── 키가 필요한 곳 ──
    if (path === '/v1/ops' || path.startsWith('/v1/ops/') || path === '/v1/key') {
      const key = bearer(req);
      const ip = clientIp(req);
      if (!key) return fail(res, 401, '접속 키가 없습니다. Authorization: Bearer <키> 로 보내 주세요.');
      if (!roleOfKey(key)) {
        badKeyLimit.ok(ip);
        return fail(res, 401, '접속 키 모양이 맞지 않습니다.');
      }
      const found = await book.find(key);
      if (!found) {
        if (!badKeyLimit.ok(ip)) return fail(res, 429, '잘못된 키가 너무 많았습니다. 잠시 뒤에 다시 해 주세요.');
        return fail(res, 401, '없는 키입니다(지웠거나 잘못 적음).');
      }
      if (!keyLimit.ok(found.hash)) return fail(res, 429, '요청이 너무 많습니다. 1분 뒤에 다시 해 주세요.');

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
