/**
 * 대진고 편의 기능 API 서버(피클 같은 AI 비서가 부르는 HTTPS 주소).
 * Azure Functions 사용자 지정 처리기로 돌고, 로컬에서는 `node api-dist/server.js`로도 돈다.
 *
 * 키 두 가지:
 *  - rsa_… 관리자용: 모든 작업. 앱 관리자만 만들 수 있고, 관리자 작업은 매번 지금도 관리자인지 다시 본다
 *  - rst_… 선생님용: 선생님이 앱에서 쓰는 기능만(관리 탭·M365 관리센터·계정·새 학년도·실행기·비밀번호 바꾸기는 없음)
 * 어느 키든 만든 선생님 본인으로 움직이므로, 그 선생님에게 안 열린 기능은 API로도 안 열린다.
 */
import './tz';
import * as http from 'http';
import { peopleOf, privacyGuard } from './privacyPolicy';
import { IStore, storeFromEnv } from './blob';
import { IKeyRecord, KeyBook, TOUCH_EVERY_MS, isOldConnectorKey, keyExpired, keyLastDay } from './keys';
import { IAuthConfig, ITokenResult, RefreshTokenProvider, authorizeUrl, newPkce, redeemCode, redeemRefresh, tokenClaims } from './msauth';
import { KeyRole, hashKey, newId, roleOfKey, sameText, seal, tokenKeyFrom, unseal } from './secret';
import { ICtx, appConfig, buildCtx, forgetAppData, publicError, serial, withOpDeadline } from './context';
import { ApiError, OPS, allowedOps, findOp, opAllowed, teacherNamesFor } from './ops';
import { IOpInfo, handleRpc } from './mcp';
import { openApi } from './openapi';
import { connectHtml, guideText, keysHtml, setupDoneHtml, setupHtml } from './pages';
import { createHash } from 'crypto';
import { DEFAULT_CONFIG } from '../../src/webparts/reportSorter/services/config';
import { isTestEnv } from '../../src/webparts/reportSorter/services/env';
import { clearTeacherCache, loadTeacherList, teacherSource } from '../../src/webparts/reportSorter/services/teachers';
import { clearScheduleCache } from '../../src/webparts/reportSorter/services/scheduleSource';
import { APP_VERSION } from '../../src/webparts/reportSorter/services/version';
import { ITokenProvider } from '../../src/webparts/reportSorter/services/graph';

/** 빌드 때 넣는 '앱 버전+커밋'(api/build.mjs). 없으면(시험·내 컴퓨터) 앱 버전-dev */
declare const RS_BUILD: string | undefined;
export const API_VERSION: string = typeof RS_BUILD === 'string' && RS_BUILD ? RS_BUILD : `${APP_VERSION}-dev`;

/** 웹 앱과 같은 앱 등록(web/public/app-config.json) */
const DEFAULT_AUTH: IAuthConfig = { clientId: 'b4d31b71-cc7d-41c4-9956-6c987f54624f', tenantId: '0ad4ee59-e973-44f1-b834-9bfe8346a2b4' };
const ROTATE_AFTER_MS = 24 * 60 * 60 * 1000;
const FLOW_TTL_MS = 15 * 60 * 1000;
const MAX_BODY = 256 * 1024;
/** 선생님 명단에 아직 있는지 다시 보는 간격(키마다) */
const ROSTER_TTL_MS = 10 * 60 * 1000;
/** 선생님 명단·시간표 캐시(앱 서비스가 프로세스 동안 들고 있음)를 비우는 간격 */
const CACHE_TTL_MS = 10 * 60 * 1000;
/** 작업 하나의 시간 한도: 앞단(약 230초)보다 먼저 답해, 끊긴 줄 모르고 다시 보내는 일을 막는다(RS_OP_TIMEOUT_MS로 바꿀 수 있음) */
const opLimitMs = (): number => Number(process.env.RS_OP_TIMEOUT_MS) || 200 * 1000;
/**
 * 결과를 못 받은 쓰기 작업(504·연결 끊김)의 결과를, 같은 요청이 다시 오면 돌려주는 동안(끝난 뒤부터, R4F-13).
 * 도는 중에 온 다시 보내기는 늘 흡수한다. 끝난 뒤 오래 지나 같은 값을 보내면 일부러 다시 보낸 것(같은 채팅 다시 보내기 등)일 수 있어
 * 짧게(기본 2분) 둔다. 더 길게 확실히 하려면 부르는 쪽이 Idempotency-Key를 붙인다. RS_LATE_KEEP_MS로 바꿀 수 있음
 */
const lateKeepMs = (): number => Number(process.env.RS_LATE_KEEP_MS) || 2 * 60 * 1000;
/** Idempotency-Key를 붙인 쓰기 작업 결과를 기억하는 동안 */
const IDEM_KEEP_MS = 24 * 60 * 60 * 1000;
/** 다 쓴(또는 버려진) 로그인 진행 기록(flows·pending·oauth-codes)을 지우는 나이 */
const STALE_MS = 60 * 60 * 1000;

export interface IServerDeps {
  store: IStore;
  tokenKey: Buffer;
  auth: IAuthConfig;
  /** 밖에서 보이는 주소(앱 등록의 리디렉션 주소와 같아야 함). 없으면 요청의 Host로 */
  publicUrl?: string;
  /** 테스트에서 Microsoft 로그인·앱 자료 읽기를 바꿔 끼운다 */
  hooks?: Partial<IHooks & IRealParts>;
}

interface IHooks {
  redeemCode: typeof redeemCode;
  /** 키를 만들어도 되는 사람인지(앱 관리자이거나 선생님 명단에 있어야 함)와 관리자인지. 안 되면 오류 */
  checkCreator(refreshToken: string, auth: IAuthConfig): Promise<{ email: string; name: string; oid?: string; admin: boolean }>;
  /** 작업 실행(키 확인이 끝난 뒤) */
  runOp(rec: IKeyRecord, hash: string, name: string, args: Record<string, unknown>): Promise<unknown>;
  /** '내 키 보기·지우기' 로그인: Microsoft가 준 토큰으로 누구인지(명단에서 빠진 분도 자기 키는 지울 수 있게 명단은 보지 않음) */
  identify(tok: ITokenResult): Promise<{ email: string; oid?: string; aliases?: string[] }>;
}

/** 실제 작업 실행(runOp)의 부품. 시험에서 가짜 앱 자료로 바꿔 끼워 진짜 권한 확인 경로를 돌린다 */
interface IRealParts {
  /** 요청 환경(그 키의 선생님으로 로그인한 Graph + 앱 자료) */
  ctxFor(role: KeyRole, who: string, tokens: ITokenProvider): Promise<ICtx>;
  /** 이 계정이 지금도 앱 선생님 명단에 있는지 */
  inRoster(ctx: ICtx): Promise<boolean>;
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

/**
 * 우리 인증 코드(한 번만, 5분). 키는 /oauth/token에서 코드를 바꿀 때 만든다
 * (허락만 하고 토큰 교환을 안 하면 키가 생기지 않게). 그때까지 리프레시 토큰은 봉인해 둔다.
 */
interface IOAuthCode {
  rt: string;
  role: KeyRole;
  email: string;
  name: string;
  oid?: string;
  label?: string;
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
  /** 키 목록 화면(/keys, 앱 관리자만) 로그인이면 true: 키를 만들지 않고 관리 화면만 연다('내 키'의 manage와 다름) */
  keysAdmin?: boolean;
  /** 브라우저 로그인: PKCE verifier(봉인)와 리디렉션 주소 */
  verifier?: string;
  redirectUri?: string;
  /** '내 키 보기·지우기' 로그인 */
  manage?: boolean;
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
  /** '내 키 보기·지우기' 화면(이 동안 본인 키만 보고 지울 수 있음) */
  manage?: boolean;
  /** 내 키 찾기에 같이 맞춰 볼 계정 이름(메일·로그인 이름) */
  aliases?: string[];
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
/** 키 목록 화면 로그인 흐름 id 앞머리: 돌아왔을 때 흐름 기록이 없어도(새로 고침·뒤로) 키 목록 화면으로 안내 */
const KEYS_FLOW_PREFIX = 'keys_';

const SETUP_CSP = "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; connect-src 'self'; frame-ancestors 'none'; form-action 'none'; base-uri 'none'";

/** 횟수 제한(인스턴스마다 따로 셈). 칸이 많아지면 지난 것부터 지운다(전에는 표 전체를 비워 제한이 풀렸음) */
export class Limiter {
  private hits = new Map<string, number[]>();
  constructor(private max: number, private windowMs: number, private maxKeys = 5000) {}
  public ok(k: string): boolean {
    const now = Date.now();
    const list = (this.hits.get(k) || []).filter((t) => now - t < this.windowMs);
    list.push(now);
    this.hits.delete(k);
    this.hits.set(k, list);
    if (this.hits.size > this.maxKeys) {
      this.hits.forEach((v, key) => {
        if (now - v[v.length - 1] >= this.windowMs) this.hits.delete(key);
      });
      // 그래도 많으면 가장 오래 안 온 것부터
      const it = this.hits.keys();
      while (this.hits.size > this.maxKeys) this.hits.delete(it.next().value as string);
    }
    return list.length <= this.max;
  }
}

/** 같은 내용이면 같은 글(키 순서와 상관없이): 같은 쓰기 요청을 알아보는 데 */
function stableJson(v: unknown): string {
  if (Array.isArray(v)) return `[${v.map(stableJson).join(',')}]`;
  if (v && typeof v === 'object')
    return `{${Object.keys(v as object)
      .sort()
      .map((k) => `${JSON.stringify(k)}:${stableJson((v as Record<string, unknown>)[k])}`)
      .join(',')}}`;
  return JSON.stringify(v === undefined ? null : v);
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

/** '1.2.3.4:5678'·'[::1]:443' → 주소만 */
function stripPort(a: string): string {
  const v6 = /^\[([^\]]+)\](?::\d+)?$/.exec(a);
  if (v6) return v6[1];
  if (/^\d{1,3}(\.\d{1,3}){3}:\d+$/.test(a)) return a.slice(0, a.lastIndexOf(':'));
  return a;
}

/**
 * 횟수 제한에 쓰는 보낸 쪽 주소. X-Forwarded-For는 보내는 쪽이 앞에 아무 값이나 넣을 수 있어(전에는 첫 값을 써서 제한을 비켜 갈 수 있었음)
 * 앞단(Azure)이 붙인 **마지막 값**을 쓰고, 앞단이 넣는 포트는 뗀다(연결마다 달라지지 않게). 없으면 X-Client-IP, 그다음 연결 주소.
 */
export function clientIp(req: Pick<http.IncomingMessage, 'headers' | 'socket'>): string {
  const xff = String(req.headers['x-forwarded-for'] || '')
    .split(',')
    .map((x) => x.trim())
    .filter((x) => !!x);
  const raw = xff.length ? xff[xff.length - 1] : String(req.headers['x-client-ip'] || '').trim();
  return stripPort(raw) || (req.socket && req.socket.remoteAddress) || '?';
}

function baseUrl(req: http.IncomingMessage): string {
  const host = String(req.headers['x-forwarded-host'] || req.headers.host || 'localhost');
  const proto = String(req.headers['x-forwarded-proto'] || (host.startsWith('localhost') ? 'http' : 'https')).split(',')[0];
  return `${proto}://${host.split(',')[0]}`;
}

/** 앱 서비스가 프로세스 동안 들고 있는 선생님 명단·시간표 캐시를 10분마다 비운다(새로 온·떠난 선생님, 바뀐 시간표) */
let cachesAt = Date.now();
function freshCaches(now = Date.now()): void {
  if (now - cachesAt < CACHE_TTL_MS) return;
  cachesAt = now;
  clearTeacherCache();
  clearScheduleCache();
}

/** 앱 선생님 명단에 이 계정이 있는지(키 만들 때와 매 요청에 같은 판정) */
async function inTeacherList(ctx: ICtx): Promise<boolean> {
  const list = await loadTeacherList(ctx.graph, teacherSource(ctx.cfg, ctx.data.settings, DEFAULT_CONFIG.teacherGroupMail), ctx.data.me.userPrincipalName);
  const me = ctx.myEmail;
  return list.some((t) => t.email.toLowerCase() === me || (t.upn || '').toLowerCase() === me || t.id === ctx.data.me.id);
}

/** Microsoft에서 방금 받은 토큰의 계정(서명 확인 없이 읽기만: 토큰 엔드포인트에서 직접 받은 것에만 쓴다) */
async function identifyFromToken(tok: ITokenResult): Promise<{ email: string; oid?: string; aliases: string[] }> {
  const c = tokenClaims(tok.access_token);
  const all = [c.upn, c.preferred_username, c.email, c.unique_name].map((x) => String(x || '').trim().toLowerCase()).filter((x, i, a) => !!x && /@/.test(x) && a.indexOf(x) === i);
  const email = all[0] || '';
  if (!email) throw new ApiError(502, 'Microsoft 로그인에서 계정을 알아내지 못했습니다. 다시 해 주세요.');
  // 키에 적힌 이메일은 '메일(없으면 로그인 이름)'이라, 메일과 로그인 이름이 다른 분의 옛 키(oid 없음)도 찾게 모두 둔다(R2C-11)
  return { email, oid: c.oid, aliases: all };
}

const REAL_PARTS: IRealParts = {
  ctxFor: (role, who, tokens) => buildCtx(role, who, tokens, appConfig()),
  inRoster: inTeacherList
};

interface IProviderEntry {
  p: RefreshTokenProvider;
  rec: IKeyRecord;
  /** 아직 저장하지 않은 새 리프레시 토큰 */
  pending?: string;
}

/** 진짜 Microsoft·앱 자료를 쓰는 기본 동작 */
function realHooks(book: KeyBook, auth: IAuthConfig, parts: IRealParts, sweep: (force: boolean) => Promise<number>): Omit<IHooks, 'identify'> & { forget(hash: string): void } {
  const providers: { [hash: string]: IProviderEntry } = {};
  /** 키마다 선생님 명단 확인 결과(10분) */
  const roster: { [hash: string]: { at: number; ok: boolean } } = {};
  const forget = (hash: string): void => {
    delete providers[hash];
    delete roster[hash];
  };
  return {
    forget,
    redeemCode,
    checkCreator: (refreshToken, a) =>
      serial(async () => {
        let rotated = refreshToken;
        const p = new RefreshTokenProvider(a, refreshToken, (rt) => (rotated = rt));
        forgetAppData();
        const ctx = await parts.ctxFor('admin', `setup:${newId()}`, p);
        forgetAppData();
        void rotated;
        if (!ctx.access.admin && !(await parts.inRoster(ctx))) throw new ApiError(403, '앱 선생님 명단에 있는 계정만 키를 만들 수 있습니다.');
        return { email: ctx.myEmail, name: ctx.data.me.displayName, oid: ctx.data.me.id, admin: !!ctx.access.admin };
      }),
    runOp: (rec, hash, name, args) => {
      // 읽기 작업은 받은 때부터 시간 한도까지만 한다(R3F-7): 줄에서 오래 기다렸거나 요청 과다로 늦어지면
      // 504를 받은 뒤에도 계속 Graph를 부르며 다른 선생님 요청을 막지 않게. 쓰기는 끝까지(504 뒤 다시 보내면 결과를 돌려줌)
      const op0 = name === 'ops' ? undefined : findOp(name);
      const until = op0 && op0.write ? undefined : Date.now() + opLimitMs();
      return serial(() =>
        withOpDeadline(until, async () => {
          freshCaches();
          let entry = providers[hash];
          if (!entry) {
            const found = await book.findByHash(hash);
            if (!found) throw new ApiError(401, '지워진 키입니다.');
            const made: IProviderEntry = { p: undefined as unknown as RefreshTokenProvider, rec: found.record };
            made.p = new RefreshTokenProvider(auth, found.refreshToken, (rt) => (made.pending = rt));
            entry = providers[hash] = made;
          }
          const e = entry;
          // 새 리프레시 토큰은 하루에 한 번만 저장. 그새 지운 키면 되살리지 않고 잊는다
          const save = async (): Promise<void> => {
            if (!e.pending) return;
            if (Date.now() - Date.parse(e.rec.savedAt) < ROTATE_AFTER_MS) return;
            const rt = e.pending;
            e.pending = undefined;
            if (!(await book.rotate(hash, rt))) return forget(hash);
            e.rec = { ...e.rec, savedAt: new Date().toISOString() };
          };
          const op = name === 'ops' ? undefined : findOp(name);
          if (name !== 'ops' && !op) throw new ApiError(404, `'${name}' 작업은 없습니다. GET /v1/ops 로 목록을 보세요.`);
          // 관리자 작업은 '지금도' 관리자인지 앱 자료를 새로 읽어 본다(10분 묶음 자료를 쓰면 관리자에서 빠져도 10분 동안 됨)
          if (op && op.level === 'admin') forgetAppData();
          try {
            const ctx = await parts.ctxFor(rec.role, hash, e.p);
            // 선생님 명단에서 빠진 계정(전출·퇴직·기간제 끝)은 키를 만든 뒤라도 못 쓴다(관리자는 앱 관리자 판정으로)
            if (!ctx.access.admin) {
              const c = roster[hash];
              if (!c || Date.now() - c.at > ROSTER_TTL_MS) {
                let ok: boolean;
                try {
                  ok = await parts.inRoster(ctx);
                } catch (err) {
                  if (!c) {
                    console.error('[rs-api] 선생님 명단 읽기 실패:', (err as Error).message);
                    throw new ApiError(503, '선생님 명단을 읽지 못했습니다. 잠시 뒤에 다시 해 주세요.');
                  }
                  ok = c.ok;
                }
                roster[hash] = { at: Date.now(), ok };
              }
              if (!roster[hash].ok) throw new ApiError(403, '이 키를 만든 계정이 지금 앱 선생님 명단에 없습니다(전출·퇴직 등). 명단에 다시 들어가면 쓸 수 있고, 필요 없는 키는 지워 주세요.');
            }
            if (op) {
              const allowed = opAllowed(ctx, op);
              if (!allowed.ok) throw new ApiError(allowed.status, allowed.why);
            }
            if (name === 'admin-keys') return (await book.listWithUse()).map(({ hash: _h, ...k }) => ({ ...k, lastDay: keyLastDay(k.createdAt), expired: keyExpired(k) }));
            if (name === 'admin-key-revoke') {
              const id = String(args.id || '').trim();
              if (!id) throw new ApiError(400, "'id' 값이 필요합니다.");
              const gone = await book.revoke(id);
              if (!gone) throw new ApiError(404, '그 id의 키가 없습니다. 목록에서 빠진 키는 admin-keys-reconcile(fix=true)로 목록에 넣은 뒤 지워 주세요.');
              Object.keys(providers).forEach((h) => h.startsWith(id) && forget(h));
              return { revoked: gone };
            }
            if (name === 'admin-keys-reconcile') {
              const fix = args.fix === true || /^(true|1|yes|예|네)$/i.test(String(args.fix || ''));
              const r = await book.reconcile(fix);
              const swept = await sweep(true).catch(() => 0);
              return {
                ...r,
                swept,
                note: r.orphans.length
                  ? fix
                    ? '목록에서 빠졌던 키를 다시 넣었습니다. admin-keys에서 보고 admin-key-revoke로 지울 수 있습니다.'
                    : '목록에서 빠진 키가 있습니다. fix=true로 다시 부르면 목록에 넣습니다.'
                  : '목록에서 빠진 키가 없습니다.'
              };
            }
            if (name === 'ops') return allowedOps(ctx).map((o) => ({ name: o.name, summary: o.summary, write: !!o.write, params: o.params || {} }));
            const out = await (op as NonNullable<typeof op>).run(ctx, args);
            // 개인정보 지침 마지막 검사: 금지 칸은 지우고, 학생은 번호만, 학생 이름·계정이 글에 있으면 가림(docs/api-privacy-policy.md)
            let g = privacyGuard(out, peopleOf(ctx.data));
            // 가린 글이 있으면 선생님 이름(학생과 이름이 같은 선생님)은 빼고 다시 본다. 선생님 명단은 이때만 읽음
            if (g.maskedText) g = privacyGuard(out, peopleOf(ctx.data, await teacherNamesFor(ctx)));
            if (g.removedFields || g.trimmedStudents || g.maskedText) {
              // 값은 찍지 않는다(공개 저장소·로그). 몇 개를 고쳤는지만
              console.error(`[rs-api] 개인정보 지침: ${name} 답에서 칸 ${g.removedFields}개 지움, 학생 ${g.trimmedStudents}명 번호만 남김, 글 ${g.maskedText}곳 가림`);
            }
            return g.value;
          } finally {
            await save().catch(() => undefined);
          }
        })
      );
    }
  };
}

export function createServer(deps: IServerDeps): http.Server {
  const book = new KeyBook(deps.store, deps.tokenKey);
  const over = deps.hooks || {};
  const parts: IRealParts = { ctxFor: over.ctxFor || REAL_PARTS.ctxFor, inRoster: over.inRoster || REAL_PARTS.inRoster };
  const real = realHooks(book, deps.auth, parts, (force) => sweep(force));
  const hooks: IHooks = {
    redeemCode: over.redeemCode || real.redeemCode,
    checkCreator: over.checkCreator || real.checkCreator,
    runOp: over.runOp || real.runOp,
    identify: over.identify || identifyFromToken
  };
  // 설정 화면(키 만들기·커넥터 연결)은 학교가 주소 하나(NAT)로 나가도 연수 날 한꺼번에 연결할 수 있게 넉넉히
  const setupLimit = new Limiter(200, 10 * 60 * 1000);
  const keyLimit = new Limiter(120, 60 * 1000);
  const badKeyLimit = new Limiter(100, 10 * 60 * 1000);
  /** 키 목록 화면(/keys) 부르기: 앱 관리자만 쓰는 화면이라 주소마다 10분에 60번 */
  const manageLimit = new Limiter(60, 10 * 60 * 1000);

  const flowName = (id: string): string => `flows/${id.replace(/[^A-Za-z0-9_-]/g, '')}.json`;
  const publicBase = (req: http.IncomingMessage): string => (deps.publicUrl || baseUrl(req)).replace(/\/+$/, '');

  const pendingName = (id: string): string => `pending/${id.replace(/[^A-Za-z0-9_-]/g, '')}.json`;
  /** 저장소 JSON 읽기(깨졌으면 없는 것으로) */
  const readJson = async <T>(name: string): Promise<T | undefined> => {
    const raw = await deps.store.get(name);
    if (!raw) return undefined;
    try {
      return JSON.parse(raw) as T;
    } catch {
      return undefined;
    }
  };

  /**
   * 다 쓰지 않고 버려진 로그인 진행 기록(flows·pending·oauth-codes, 봉인한 리프레시 토큰이 들어 있음)을 지운다.
   * 모두 15분 안에 끝나는 것이라 한 시간 넘은 것만. 한 시간에 한 번만(관리자 맞추기 작업은 바로)
   */
  let sweptAt = 0;
  async function sweep(force: boolean): Promise<number> {
    if (!force && Date.now() - sweptAt < STALE_MS) return 0;
    sweptAt = Date.now();
    const cutoff = Date.now() - STALE_MS;
    let n = 0;
    for (const prefix of ['flows/', 'pending/', 'oauth-codes/', 'manage/']) {
      for (const f of await deps.store.list(prefix)) {
        if (f.modified && f.modified < cutoff) {
          await deps.store.remove(f.name).catch(() => undefined);
          n++;
        }
      }
    }
    return n;
  }
  const sweepSoon = (): void => {
    if (Date.now() - sweptAt < STALE_MS) return;
    sweep(false).catch((e) => console.error('[rs-api] 오래된 로그인 기록 정리 실패:', (e as Error).message));
  };

  /**
   * 작업 실행 + 시간 한도 + 같은 쓰기 다시 보내기 막기.
   * - 시간 한도(opLimitMs)를 넘기면 앞단이 끊기 전에 504로 답한다. 작업은 서버에서 계속된다.
   * - 시간 한도로 결과를 못 받은 쓰기는 같은 키·같은 작업·같은 값이 다시 오면(504 안내대로) 새로 하지 않고 그 결과를 돌려준다
   *   (도는 중이거나 끝난 뒤 2분 안에 한 번, R4F-13). 그 밖의 같은 값 요청은 일부러 두 번 보낸 것일 수 있어 따로 한다(R2C-14).
   *   앞 결과를 돌려준 답에는 X-RS-Replayed: 1 머리글을 단다.
   * - Idempotency-Key 헤더가 있으면 그 값으로 24시간 같은 결과(도는 중이면 그 결과를 기다림, 실패는 기억하지 않음).
   *   같은 Idempotency-Key를 다른 값으로 다시 쓰면 422(앞 결과를 엉뚱하게 돌려주지 않게).
   */
  interface IRun {
    p: Promise<unknown>;
    done: boolean;
    late: boolean;
    idem: boolean;
    /** 보낸 값의 지문(Idempotency-Key를 다른 값에 다시 썼는지 보려고) */
    sum: string;
    at: number;
  }
  const runs = new Map<string, IRun>();
  const limited = (p: Promise<unknown>, write: boolean, r?: IRun): Promise<unknown> => {
    let timer: NodeJS.Timeout | undefined;
    const t = new Promise<never>((_res, rej) => {
      timer = setTimeout(() => {
        if (r) r.late = true;
        rej(
          new ApiError(
            504,
            write
              ? '처리 시간이 길어 먼저 답합니다. 작업은 서버에서 계속되고 있습니다. 1분쯤 뒤 같은 요청을 그대로 다시 보내면 두 번 하지 않고 결과를 받습니다(작업이 끝나고 2분이 지나면 새 요청으로 봅니다).'
              : '처리 시간이 너무 깁니다. 잠시 뒤에 다시 해 주세요.'
          )
        );
      }, opLimitMs());
    });
    return Promise.race([p, t]).finally(() => timer && clearTimeout(timer));
  };
  /**
   * 답을 받기 전에 연결이 끊긴 요청(부르는 쪽 시간 제한이 서버보다 짧음, 앞단이 먼저 끊음, 망 끊김)도 504처럼 '결과를 못 받음'으로 둔다(R3C-5).
   * 그래야 같은 요청을 다시 보내면 새로 하지 않고 앞 결과를 받는다(채팅이 두 번 가지 않게)
   */
  const waiting = new WeakMap<http.ServerResponse, IRun[]>();
  const lateOnClose = (r: IRun, res?: http.ServerResponse): void => {
    if (!res) return;
    if (res.destroyed) {
      if (!res.writableFinished) r.late = true;
      return;
    }
    // MCP 묶음 요청은 한 연결에 작업이 여럿이라 듣기는 하나만 단다
    const list = waiting.get(res);
    if (list) {
      list.push(r);
      return;
    }
    const mine = [r];
    waiting.set(res, mine);
    res.once('close', () => {
      if (!res.writableFinished) mine.forEach((x) => (x.late = true));
      waiting.delete(res);
    });
  };
  function runGuarded(found: { record: IKeyRecord; hash: string }, name: string, args: Record<string, unknown>, idem?: string, res?: http.ServerResponse): Promise<unknown> {
    const op = findOp(name);
    if (!op || !op.write) return limited(hooks.runOp(found.record, found.hash, name, args), false);
    const now = Date.now();
    runs.forEach((r, k) => {
      if (r.done && now - r.at > (r.idem ? IDEM_KEEP_MS : lateKeepMs())) runs.delete(k);
    });
    const sum = createHash('sha256').update(stableJson(args)).digest('base64url');
    const key = `${found.hash}|${name}|${idem ? `i:${idem}` : `a:${sum}`}`;
    const prev = runs.get(key);
    if (prev && prev.idem && prev.sum !== sum)
      return Promise.reject(new ApiError(422, '같은 Idempotency-Key를 다른 내용의 요청에 썼습니다. 새 요청에는 새 Idempotency-Key를 붙여 주세요.'));
    // Idempotency-Key가 없으면 504로 결과를 못 받은 요청(late)의 다시 보내기만 앞 결과로 답한다
    if (prev && (prev.idem || prev.late)) {
      // 결과를 못 받은 요청의 다시 보내기: 끝났으면 앞 결과를 한 번 주고 잊는다(그 뒤 같은 요청은 새 작업)
      if (prev.done && !prev.idem) runs.delete(key);
      else lateOnClose(prev, res);
      if (res && !res.headersSent) res.setHeader('X-RS-Replayed', '1');
      return limited(prev.p, true, prev);
    }
    const r: IRun = { p: Promise.resolve(), done: false, late: false, idem: !!idem, sum, at: now };
    r.p = hooks.runOp(found.record, found.hash, name, args).finally(() => {
      r.done = true;
      r.at = Date.now();
      if (!r.late && !r.idem && runs.get(key) === r) runs.delete(key);
    });
    // 실패한 작업은 기억하지 않는다(다시 하면 새로)
    r.p.catch(() => runs.get(key) === r && runs.delete(key));
    runs.set(key, r);
    lateOnClose(r, res);
    return limited(r.p, true, r);
  }
  const idemKey = (req: http.IncomingMessage): string | undefined => {
    const v = String(req.headers['idempotency-key'] || '').trim();
    return /^[A-Za-z0-9_.:-]{1,100}$/.test(v) ? v : undefined;
  };

  /** 키 목록 화면(/keys) 로그인 표. 봉인한 리프레시 토큰이 들어 있어 로그아웃·30분 지남·오래된 기록 정리(sweep)로 지운다 */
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
    const m = /^[A-Za-z0-9_-]{20,}$/.test(id) ? await readJson<IManage>(manageName(id)) : undefined;
    if (!m || !m.rt) throw new ApiError(401, '로그인이 끝났습니다. 다시 로그인해 주세요.');
    if (m.until < Date.now()) {
      await deps.store.remove(manageName(id)).catch(() => undefined);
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
      const rt = tok.refresh_token;
      const made = await serial(() => book.create({ role: 'teacher', email: who.email, name: who.name, oid, label: flow.label, refreshToken: rt }));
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

  /**
   * 키로 누구인지 확인. 안 되면 답을 보내고 undefined.
   * mcpMeta(커넥터 안내 주소)가 있으면 401에 WWW-Authenticate를 붙인다: 키가 없으면 로그인 안내, 지운·없는 키면 invalid_token(Claude가 다시 로그인을 띄움)
   */
  async function keyOf(req: http.IncomingMessage, res: http.ServerResponse, mcpMeta?: string): Promise<{ record: IKeyRecord; hash: string } | undefined> {
    const key = bearer(req);
    const ip = clientIp(req);
    const no = (status: number, msg: string, invalid = false): undefined => {
      const h: Record<string, string> = mcpMeta && status === 401 ? { 'WWW-Authenticate': `Bearer ${invalid ? 'error="invalid_token", ' : ''}resource_metadata="${mcpMeta}"` } : {};
      send(res, status, { ok: false, error: msg }, undefined, h);
      return undefined;
    };
    if (!key) return no(401, '접속 키가 없습니다. Authorization: Bearer <키> 로 보내 주세요.');
    if (!roleOfKey(key)) {
      badKeyLimit.ok(ip);
      return no(401, '접속 키 모양이 맞지 않습니다.', true);
    }
    let found: Awaited<ReturnType<KeyBook['find']>>;
    try {
      found = await book.find(key);
    } catch {
      // 기록을 풀지 못함(토큰 암호 키 RS_TOKEN_KEY가 바뀜 등)
      return no(401, '이 키를 더 쓸 수 없습니다(서버의 암호 키가 바뀌었거나 기록이 깨짐). 키를 다시 만들어 주세요.', true);
    }
    if (!found) {
      if (!badKeyLimit.ok(ip)) return no(429, '잘못된 키가 너무 많았습니다. 10분 뒤에 다시 해 주세요.');
      return no(401, '없는 키입니다(지웠거나 잘못 적음).', true);
    }
    if (!keyLimit.ok(found.hash)) return no(429, '요청이 너무 많습니다. 1분 뒤에 다시 해 주세요.');
    if (keyExpired(found.record)) return no(401, `이 키는 만든 학년도가 끝나(${keyLastDay(found.record.createdAt) || '만든 날 모름'}까지) 더 쓸 수 없습니다. 새 학년도에 키 만들기 화면에서 다시 만들거나 Claude 커넥터를 다시 연결해 주세요.`, true);
    // 마지막 사용 시각(TOUCH_EVERY_MS(하루)에 한 번만 실제로 씀, 기다리지 않음)
    const last = found.record.lastUsedAt ? Date.parse(found.record.lastUsedAt) : 0;
    if (!last || Date.now() - last > TOUCH_EVERY_MS) book.touch(found.hash).catch(() => undefined);
    return found;
  }

  /** '내 키 보기·지우기' 화면의 로그인 기록(10분) */
  async function manageSession(id: string): Promise<IPending | undefined> {
    const pend = /^[A-Za-z0-9_-]{10,}$/.test(id) ? await readJson<IPending>(pendingName(id)) : undefined;
    if (!pend || !pend.manage) return undefined;
    if (pend.until < Date.now()) {
      await deps.store.remove(pendingName(id)).catch(() => undefined);
      return undefined;
    }
    return pend;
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
      if (!setupLimit.ok(`keys-start:${clientIp(req)}`)) return fail(res, 429, '시도가 너무 많습니다. 10분 뒤에 다시 해 주세요.');
      await readBody(req, 1024);
      sweepSoon();
      const id = `${KEYS_FLOW_PREFIX}${newId()}`;
      const pk = newPkce();
      const redirectUri = `${publicBase(req)}/setup/callback`;
      const flow: IFlow = { keysAdmin: true, verifier: seal(pk.verifier, deps.tokenKey), redirectUri, until: Date.now() + FLOW_TTL_MS };
      await deps.store.put(flowName(id), JSON.stringify(flow));
      return send(res, 200, { ok: true, authorizeUrl: authorizeUrl(deps.auth, redirectUri, id, pk.challenge) });
    }
    if (method === 'POST' && (path === '/keys/list' || path === '/keys/revoke' || path === '/keys/logout')) {
      const body = await readBody(req, 4 * 1024);
      if (path === '/keys/logout') {
        const id = String(body.session || '');
        if (/^[A-Za-z0-9_-]{20,}$/.test(id)) await deps.store.remove(manageName(id)).catch(() => undefined);
        return send(res, 200, { ok: true });
      }
      await manageOf(req, body);
      // admin-keys와 같은 모양(해시는 빼고). 키 쓰기·지우기와 겹치지 않게 앱 작업 줄(serial)에서
      if (path === '/keys/list')
        return send(res, 200, { ok: true, result: (await serial(() => book.listWithUse())).map(({ hash: _h, ...k }) => ({ ...k, lastDay: keyLastDay(k.createdAt), ...(keyExpired(k) ? { expired: true } : {}), ...(isOldConnectorKey(k) ? { oldConnector: true } : {}) })) });
      const id = String(body.id || '').trim();
      if (!/^[0-9a-f]{12}$/.test(id)) return fail(res, 400, "'id' 값이 맞지 않습니다.");
      // 작업(/v1/ops)이 아니라 같은 요청 되돌려 주기(X-RS-Replayed)·시간 한도 대상이 아니다. 두 번 누르면 두 번째는 404
      const hit = (await book.list()).find((k) => k.id === id);
      if (!hit) return fail(res, 404, '그 키가 없습니다(이미 지웠을 수 있음). 새로 보기를 눌러 주세요.');
      await serial(() => book.revokeHash(hit.hash));
      // 이 키로 들고 있던 로그인·명단 확인 결과도 바로 잊는다(admin-key-revoke·내 키 지우기와 같게)
      real.forget(hit.hash);
      const { hash: _h, ...gone } = hit;
      return send(res, 200, { ok: true, result: { revoked: gone } });
    }

    // ── 브라우저 로그인에서 돌아오는 곳 ──
    if (method === 'GET' && path === '/setup/callback') {
      res.setHeader('Content-Security-Policy', SETUP_CSP);
      const limited = !setupLimit.ok(`callback:${clientIp(req)}`);
      const id = url.searchParams.get('state') || '';
      const raw = id && !limited ? await deps.store.get(flowName(id)) : undefined;
      if (raw) await deps.store.remove(flowName(id));
      let flow: IFlow | undefined;
      try {
        flow = raw ? (JSON.parse(raw) as IFlow) : undefined;
      } catch {
        flow = undefined;
      }
      // 커넥터 흐름은 id 앞머리(mcp_)로도 안다: 새로 고침·뒤로 가기로 흐름 기록이 없어도 커넥터 화면으로
      const isConnect = flow ? !!flow.oauth : id.startsWith('mcp_');
      // 키 목록 화면(/keys) 로그인도 같은 돌아오는 곳을 쓴다(Entra 설정을 바꾸지 않게). 앞머리 keys_로도 안다
      const isKeysAdmin = flow ? !!flow.keysAdmin : id.startsWith(KEYS_FLOW_PREFIX);
      const o = flow && flow.oauth;
      const page = (status: number, r: { key?: string; choose?: string; manage?: string; error?: string }): void => {
        if (isKeysAdmin && !isConnect) return send(res, status, keysHtml(isTestEnv(), { error: r.error || '로그인하지 못했습니다.' }), 'text/html; charset=utf-8');
        if (!isConnect) return send(res, status, setupDoneHtml(isTestEnv(), r), 'text/html; charset=utf-8');
        // 커넥터 연결이 막히면 Claude에도 알린다(돌아가기 버튼 → error=access_denied). 그래야 Claude가 기다리다 끝나지 않음
        const back = o ? backTo(o, { error: 'access_denied', error_description: 'sign-in failed' }) : undefined;
        return send(res, status, connectHtml(isTestEnv(), { error: r.error || '연결하지 못했습니다.', back }), 'text/html; charset=utf-8');
      };
      if (limited) return page(429, { error: '시도가 너무 많습니다. 10분 뒤에 다시 해 주세요.' });
      const msErr = url.searchParams.get('error');
      if (msErr) {
        // 커넥터: 선생님이 Microsoft 화면에서 취소했으면 바로 Claude로 돌려보낸다
        if (o && msErr === 'access_denied') return send(res, 302, '', 'text/plain', { Location: backTo(o, { error: 'access_denied' }) });
        const d = (url.searchParams.get('error_description') || msErr || '').split(/\r?\n/)[0].slice(0, 300);
        return page(400, { error: `Microsoft 로그인이 막혔거나 취소됐습니다. ${d}` });
      }
      if (!flow) return page(404, { error: '로그인 과정을 찾지 못했습니다(이미 썼거나 시간이 지남). 처음부터 다시 해 주세요.' });
      const code = url.searchParams.get('code') || '';
      if (flow.until < Date.now() || !flow.verifier || !flow.redirectUri || !code) return page(410, { error: '로그인 시간이 지났습니다. 처음부터 다시 해 주세요.' });
      try {
        const tok = await hooks.redeemCode(deps.auth, code, flow.redirectUri, unseal(flow.verifier, deps.tokenKey));
        if (flow.oauth) return await connectPage(res, flow, flow.oauth, tok);
        // 키 목록 화면: 앱 관리자일 때만 30분 관리 표(아니면 403 → 위 page가 키 목록 화면에 안내)
        if (flow.keysAdmin) return send(res, 200, keysHtml(isTestEnv(), await startManage(tok)), 'text/html; charset=utf-8');
        if (flow.manage) {
          // 내 키 보기·지우기: 명단에서 빠진 분도 자기 키는 지울 수 있게 명단은 보지 않는다
          const who = await hooks.identify(tok);
          const sid = newId();
          const pend: IPending = { rt: '', email: who.email, name: '', oid: who.oid, ...(who.aliases && who.aliases.length ? { aliases: who.aliases } : {}), manage: true, until: Date.now() + PENDING_TTL_MS };
          await deps.store.put(pendingName(sid), JSON.stringify(pend));
          return page(200, { manage: sid });
        }
        return page(200, await afterLogin(flow, tok));
      } catch (e) {
        // 선생님께는 쉬운 말만: ApiError(명단에 없음 등)와 앱이 적은 4xx 한국어 안내는 그대로, 저장소·로그인 속사정은 서버 기록에만(R1U-19·R2U-18)
        const st = (e as { status?: number }).status;
        const plain = e instanceof ApiError || (typeof st === 'number' && st >= 400 && st < 500 && /[가-힣]/.test(String((e as Error).message || '')));
        if (!plain) console.error('[rs-api] 키 만들기·연결 실패:', (e as Error).message);
        const status = e instanceof ApiError ? e.status : typeof st === 'number' && st >= 400 && st < 600 ? st : 400;
        const msg = plain
          ? (e as Error).message
          : isConnect
            ? '연결하지 못했습니다. 잠시 뒤에 Claude에서 처음부터 다시 연결해 주세요.'
            : isKeysAdmin
              ? '로그인하지 못했습니다. 잠시 뒤에 처음부터 다시 해 주세요.'
              : '키를 만들지 못했습니다. 잠시 뒤에 처음부터 다시 해 주세요.';
        return page(status, { error: msg });
      }
    }

    // ── 키 만들기(브라우저 로그인만) ──
    // 장치 코드(코드 로그인)는 껐다: 아무나 코드를 받아 선생님께 넣어 달라고 속이면, 선생님이 로그인하는 순간
    // 코드를 받은 쪽이 /setup/poll로 그 선생님의 키를 가져갈 수 있었다(장치 코드 피싱).
    // 브라우저 로그인은 키가 로그인한 그 브라우저(돌아오는 화면)에만 나온다.
    if (method === 'POST' && path === '/setup/poll') return fail(res, 410, '코드 로그인은 더 쓰지 않습니다. /setup 에서 학교 계정으로 로그인해 주세요.');
    if (method === 'POST' && path === '/setup/start') {
      if (!setupLimit.ok(`${path}:${clientIp(req)}`)) return fail(res, 429, '시도가 너무 많습니다. 10분 뒤에 다시 해 주세요.');
      const body = await readBody(req);
      if (body.mode === 'device') return fail(res, 410, '코드 로그인은 더 쓰지 않습니다. 키를 쓸 기기의 브라우저에서 /setup 을 열고 학교 계정으로 로그인해 주세요.');
      sweepSoon();
      const manage = body.purpose === 'manage';
      const label = manage ? undefined : String(body.label || '').trim().slice(0, 40) || undefined;
      const id = newId();
      const pk = newPkce();
      const redirectUri = `${publicBase(req)}/setup/callback`;
      const flow: IFlow = { label, verifier: seal(pk.verifier, deps.tokenKey), redirectUri, until: Date.now() + FLOW_TTL_MS, ...(manage ? { manage: true } : {}) };
      await deps.store.put(flowName(id), JSON.stringify(flow));
      return send(res, 200, { ok: true, flowId: id, authorizeUrl: authorizeUrl(deps.auth, redirectUri, id, pk.challenge) });
    }

    // ── 내 키 보기·지우기(로그인한 본인 키만) ──
    if (method === 'POST' && (path === '/setup/mykeys' || path === '/setup/mykeys/revoke')) {
      if (!setupLimit.ok(`mykeys:${clientIp(req)}`)) return fail(res, 429, '시도가 너무 많습니다. 10분 뒤에 다시 해 주세요.');
      const body = await readBody(req);
      const pend = await manageSession(String(body.session || ''));
      if (!pend) return fail(res, 404, '로그인한 지 10분이 지났거나 로그인 정보를 찾지 못했습니다. 처음부터 다시 해 주세요.');
      const who = { email: pend.email, oid: pend.oid, aliases: pend.aliases };
      const mine = await serial(() => book.ownedBy(who));
      if (path === '/setup/mykeys') {
        return send(res, 200, {
          ok: true,
          email: pend.email,
          keys: mine.map((k) => ({
            id: k.id,
            role: k.role,
            label: k.label,
            createdAt: k.createdAt,
            lastUsedAt: k.lastUsedAt,
            lastDay: keyLastDay(k.createdAt),
            ...(keyExpired(k) ? { expired: true } : {}),
            connector: k.via === 'connector',
            ...(k.legacy ? { legacy: true } : {}),
            ...(isOldConnectorKey(k) ? { oldConnector: true } : {})
          }))
        });
      }
      const kid = String(body.id || '').trim();
      const hit = mine.find((k) => k.id === kid);
      if (!hit) return fail(res, 404, '그 키가 없거나 내 키가 아닙니다.');
      await serial(() => book.revokeHash(hit.hash));
      real.forget(hit.hash);
      return send(res, 200, { ok: true, revoked: hit.id });
    }

    // ── 관리자가 키 종류 고르기 ──
    if (method === 'POST' && path === '/setup/choose') {
      if (!setupLimit.ok(`choose:${clientIp(req)}`)) return fail(res, 429, '시도가 너무 많습니다. 10분 뒤에 다시 해 주세요.');
      const body = await readBody(req);
      const id = String(body.pendingId || '');
      const pend = id ? await readJson<IPending>(pendingName(id)) : undefined;
      if (!pend) return fail(res, 404, '로그인 정보를 찾지 못했습니다(이미 썼거나 시간이 지남). 처음부터 다시 해 주세요.');
      // 커넥터 연결용·내 키 보기용 로그인은 여기서 키로 바꾸지 않는다
      if (pend.oauth || pend.manage) return fail(res, 404, '로그인 정보를 찾지 못했습니다. 처음부터 다시 해 주세요.');
      await deps.store.remove(pendingName(id));
      if (pend.until < Date.now()) return fail(res, 410, '10분이 지났습니다. 처음부터 다시 해 주세요.');
      const role: KeyRole = body.kind === 'admin' ? 'admin' : 'teacher';
      const made = await serial(() => book.create({ role, email: pend.email, name: pend.name, oid: pend.oid, label: pend.label, refreshToken: unseal(pend.rt, deps.tokenKey) }));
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
      const bad = (msg: string, status = 400): void => htmlPage(res, status, connectHtml(isTestEnv(), { error: msg }));
      if (!setupLimit.ok(`authorize:${clientIp(req)}`)) return bad('시도가 너무 많습니다. 10분 뒤에 다시 해 주세요.', 429);
      sweepSoon();
      const clientId = q.get('client_id') || '';
      const client = /^rsc_[A-Za-z0-9_-]+$/.test(clientId) ? await readJson<IOAuthClient>(clientName(clientId)) : undefined;
      if (!client) return bad('등록되지 않은 연결 요청입니다.');
      const redirectUri = q.get('redirect_uri') || (client.redirectUris.length === 1 ? client.redirectUris[0] : '');
      if (client.redirectUris.indexOf(redirectUri) < 0 || redirectsOk().indexOf(redirectUri) < 0) return bad('돌아갈 주소가 맞지 않습니다.');
      const o: IOAuthReq = { clientId, clientName: client.name, redirectUri, state: q.get('state') || undefined, challenge: q.get('code_challenge') || '' };
      if (q.get('response_type') !== 'code') return send(res, 302, '', 'text/plain', { Location: backTo(o, { error: 'unsupported_response_type' }) });
      if (!/^[A-Za-z0-9_-]{43}$/.test(o.challenge) || (q.get('code_challenge_method') || 'plain') !== 'S256')
        return send(res, 302, '', 'text/plain', { Location: backTo(o, { error: 'invalid_request', error_description: 'PKCE(S256)가 필요합니다.' }) });
      // 앞머리 mcp_: 돌아왔을 때 흐름 기록이 없어도(새로 고침·뒤로) 커넥터 흐름인 줄 안다
      const id = `mcp_${newId()}`;
      const pk = newPkce();
      const msRedirect = `${publicBase(req)}/setup/callback`;
      const flow: IFlow = { label: `${o.clientName || 'Claude'} 커넥터`.slice(0, 40), oauth: o, verifier: seal(pk.verifier, deps.tokenKey), redirectUri: msRedirect, until: Date.now() + FLOW_TTL_MS };
      await deps.store.put(flowName(id), JSON.stringify(flow));
      return send(res, 302, '', 'text/plain', { Location: authorizeUrl(deps.auth, msRedirect, id, pk.challenge) });
    }
    if (method === 'POST' && path === '/oauth/approve') {
      if (!setupLimit.ok(`approve:${clientIp(req)}`)) return fail(res, 429, '시도가 너무 많습니다. 10분 뒤에 다시 해 주세요.');
      const body = await readBody(req);
      const id = String(body.pendingId || '');
      const pend = id ? await readJson<IPending>(pendingName(id)) : undefined;
      if (!pend) return fail(res, 404, '로그인 정보를 찾지 못했습니다(이미 썼거나 시간이 지남). Claude에서 처음부터 다시 연결해 주세요.');
      if (!pend.oauth) return fail(res, 404, '로그인 정보를 찾지 못했습니다.');
      await deps.store.remove(pendingName(id));
      if (pend.until < Date.now()) return fail(res, 410, '10분이 지났습니다. Claude에서 처음부터 다시 연결해 주세요.');
      if (body.kind === 'deny') return send(res, 200, { ok: true, redirect: backTo(pend.oauth, { error: 'access_denied' }) });
      const role: KeyRole = pend.admin && body.kind === 'admin' ? 'admin' : 'teacher';
      // 키는 아직 만들지 않는다: Claude가 /oauth/token으로 코드를 바꿀 때 만든다
      const code = `${newId()}${newId()}`;
      const c: IOAuthCode = {
        rt: pend.rt,
        role,
        email: pend.email,
        name: pend.name,
        oid: pend.oid,
        label: pend.label,
        clientId: pend.oauth.clientId,
        redirectUri: pend.oauth.redirectUri,
        challenge: pend.oauth.challenge,
        until: Date.now() + CODE_TTL_MS
      };
      await deps.store.put(codeName(code), JSON.stringify(c));
      return send(res, 200, { ok: true, redirect: backTo(pend.oauth, { code }) });
    }
    if (method === 'POST' && path === '/oauth/token') {
      const body = await readBody(req, 16 * 1024);
      const basic = /^Basic\s+(\S+)$/i.exec(String(req.headers.authorization || ''));
      let clientId = String(body.client_id || '');
      let secret = body.client_secret === undefined ? undefined : String(body.client_secret);
      if (basic) {
        const pair = Buffer.from(basic[1], 'base64').toString('utf8');
        const at = pair.indexOf(':');
        try {
          clientId = decodeURIComponent(at >= 0 ? pair.slice(0, at) : pair);
          secret = decodeURIComponent(at >= 0 ? pair.slice(at + 1) : '');
        } catch {
          return oauthFail(res, 401, 'invalid_client', '클라이언트 인증 값이 맞지 않습니다.');
        }
      }
      if (body.grant_type !== 'authorization_code') return oauthFail(res, 400, 'unsupported_grant_type', '인증 코드 방식만 됩니다.');
      const code = String(body.code || '');
      const c = /^[A-Za-z0-9_-]{20,}$/.test(code) ? await readJson<IOAuthCode>(codeName(code)) : undefined;
      if (!c || !c.rt) return oauthFail(res, 400, 'invalid_grant', '코드가 없거나 이미 썼습니다.');
      if (c.until < Date.now()) {
        await deps.store.remove(codeName(code)).catch(() => undefined);
        return oauthFail(res, 400, 'invalid_grant', '코드 시간이 지났습니다.');
      }
      // 클라이언트·비밀값·돌아갈 주소·PKCE를 먼저 다 확인한다. 틀린 요청은 코드를 지우지 않는다
      // (전에는 먼저 지워서, 코드를 엿본 쪽이 틀린 값으로 불러 진짜 Claude의 코드를 못 쓰게 만들 수 있었음)
      const client = await readJson<IOAuthClient>(clientName(c.clientId));
      if (!client || clientId !== c.clientId) return oauthFail(res, 400, 'invalid_grant', '다른 클라이언트의 코드입니다.');
      if (client.secretHash && (!secret || !sameText(hashKey(secret), client.secretHash))) return oauthFail(res, 401, 'invalid_client', '클라이언트 비밀값이 맞지 않습니다.');
      if (body.redirect_uri !== undefined && String(body.redirect_uri) !== c.redirectUri) return oauthFail(res, 400, 'invalid_grant', '돌아갈 주소가 다릅니다.');
      const verifier = String(body.code_verifier || '');
      if (!verifier || !sameText(createHash('sha256').update(verifier).digest('base64url'), c.challenge)) return oauthFail(res, 400, 'invalid_grant', 'PKCE 확인 값이 맞지 않습니다.');
      // 한 번만: 먼저 '썼음' 표시를 없을 때만 쓰기로 남긴 쪽만 키를 받는다(동시에 두 번 와도 키는 하나).
      // 표시에는 이 요청만의 값을 적는다: 저장소가 다시 시도한 끝에 '이미 있음'이라 해도 내 표시면 내 것(R2C-9)
      const claim = codeName(code).replace(/\.json$/, '.used.json');
      if (!(await deps.store.putIf(claim, `${newId()}${Date.now()}`, null))) return oauthFail(res, 400, 'invalid_grant', '코드가 없거나 이미 썼습니다.');
      await deps.store.remove(codeName(code)).catch(() => undefined);
      const made = await serial(() =>
        book.create({ role: c.role, email: c.email, name: c.name, oid: c.oid, label: c.label, refreshToken: unseal(c.rt, deps.tokenKey), via: 'connector', clientId: c.clientId })
      );
      // 같은 계정이 같은 클라이언트(Claude 커넥터)로 다시 연결하면 예전 연결 키는 지운다(다시 연결할 때마다 키가 늘지 않게)
      const newHash = hashKey(made.key);
      // 지우는 것은 이번에 만든 키보다 먼저 만든 키만(R9C-6): 같은 분이 거의 동시에 두 번 연결해도 나중 요청이 만든 키를 앞 요청이 지우지 않게
      const madeAt = Date.parse(made.info.createdAt);
      const madeBefore = (k: { createdAt?: string }): boolean => {
        const t = Date.parse(String(k.createdAt || ''));
        return isFinite(t) && isFinite(madeAt) && t < madeAt;
      };
      // 앱 2.3.6 때 만든 Claude 커넥터 키(via·clientId 없음)는 지우지 않는다(10회차 R10C-3): 어느 Claude 연결(클라이언트)의 키인지 알 수 없어,
      // 같은 학교 계정을 두 Claude에서 쓰거나 이름표를 '… 커넥터'로 적은 보통 키면 지금 쓰는 키를 끊을 수 있다. 내 키·/keys에 표시만 한다(oldConnector)
      const old = (await book.ownedBy({ email: c.email, oid: c.oid })).filter(
        (k) => k.hash !== newHash && madeBefore(k) && k.via === 'connector' && !!k.clientId && k.clientId === c.clientId
      );
      for (const k of old) {
        await serial(() => book.revokeHash(k.hash)).catch((e) => console.error('[rs-api] 예전 커넥터 키를 지우지 못함:', (e as Error).message));
        real.forget(k.hash);
      }
      // '썼음' 표시는 지우지 않는다: 코드 파일을 지우기 전에 읽은 느린 두 번째 요청이 표시가 사라진 뒤 와서
      // 키를 하나 더 받는 일을 막는다(R2C-9). 한 시간 넘은 표시는 sweep이 oauth-codes/와 함께 지운다
      return send(res, 200, { access_token: made.key, token_type: 'Bearer', scope: 'rs' });
    }
    if (path === '/mcp') {
      if (method !== 'POST') return send(res, 405, { ok: false, error: 'POST로 불러 주세요.' }, undefined, { Allow: 'POST' });
      const meta = `${publicBase(req)}/.well-known/oauth-protected-resource`;
      const found = await keyOf(req, res, meta);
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
      // Microsoft 로그인이 만료·취소됐거나(invalid_grant) 키가 지워졌으면(401) 도구 오류 글(200)이 아니라 HTTP 401로 답한다.
      // 그래야 Claude가 커넥터 로그인을 다시 띄운다(전에는 선생님이 커넥터를 지우고 다시 넣어야 했음)
      let authFail: Error | undefined;
      const watch = async <T>(f: () => Promise<T>): Promise<T> => {
        try {
          return await f();
        } catch (e) {
          if ((e as { status?: number }).status === 401) authFail = e as Error;
          throw e;
        }
      };
      const deps2 = {
        serverName: 'daejin-rs',
        version: API_VERSION,
        exists: (n: string) => !!findOp(n),
        listOps: () => watch(async () => (await runGuarded(found, 'ops', {})) as IOpInfo[]),
        runOp: (n: string, a: Record<string, unknown>) => watch(() => runGuarded(found, n, a, undefined, res))
      };
      const list = Array.isArray(msg) ? msg : [msg];
      const out: Record<string, unknown>[] = [];
      for (const m of list) {
        let r: Record<string, unknown> | undefined;
        try {
          r = await handleRpc(m, deps2);
        } catch (e) {
          if (!authFail) throw e;
        }
        if (authFail) {
          return send(res, 401, { jsonrpc: '2.0', id: null, error: { code: -32001, message: authFail.message } }, undefined, {
            'WWW-Authenticate': `Bearer error="invalid_token", error_description="sign-in expired, please reconnect", resource_metadata="${meta}"`
          });
        }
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
        // 이 키의 해시를 이미 아니까 목록(index)에 없어도 기록을 바로 지운다. 못 지우면 오류(500)로 답한다
        try {
          await serial(() => book.revokeHash(found.hash));
          real.forget(found.hash);
        } catch (e) {
          console.error('[rs-api] 키 지우기 실패:', (e as Error).message);
          return fail(res, 500, '키를 지우지 못했습니다. 잠시 뒤에 다시 해 주세요.');
        }
        return send(res, 200, { ok: true, result: { revoked: found.record.id } });
      }
      if (path === '/v1/key' && method === 'GET') {
        const r = found.record;
        return send(res, 200, { ok: true, result: { id: r.id, role: r.role, email: r.email, name: r.name, label: r.label, createdAt: r.createdAt, lastDay: keyLastDay(r.createdAt), ...(r.via ? { connector: true } : {}) } });
      }
      if (path === '/v1/ops' && method === 'GET') {
        return send(res, 200, { ok: true, result: await runGuarded(found, 'ops', {}) });
      }
      if (path === '/v1/key' || path === '/v1/ops') return fail(res, 405, path === '/v1/key' ? 'GET(키 정보) 또는 DELETE(이 키 지우기)로 불러 주세요.' : 'GET으로 불러 주세요(작업은 /v1/ops/<작업 이름>).');
      let name: string;
      try {
        name = decodeURIComponent(path.slice('/v1/ops/'.length));
      } catch {
        return fail(res, 400, '주소의 작업 이름이 깨졌습니다(% 표기 확인).');
      }
      if (method !== 'POST' && method !== 'GET') return fail(res, 405, 'GET 또는 POST로 불러 주세요.');
      const op = findOp(name);
      if (op && op.write && method !== 'POST') return fail(res, 405, '바꾸거나 보내는 작업은 POST로 불러 주세요.');
      if (op && op.secret && op.secret.some((k) => url.searchParams.has(k))) return fail(res, 400, `'${op.secret.join("', '")}'은(는) 주소에 넣지 말고 본문(JSON)으로 보내 주세요.`);
      const args: Record<string, unknown> = Object.fromEntries(url.searchParams);
      if (method === 'POST') Object.assign(args, await readBody(req, (op && op.maxBody) || MAX_BODY));
      const result = await runGuarded(found, name, args, idemKey(req), res);
      return send(res, 200, { ok: true, result });
    }

    return fail(res, 404, '없는 주소입니다. /guide 를 보세요.');
  }

  return http.createServer((req, res) => {
    handle(req, res).catch((e: unknown) => {
      const err = e as Error & { status?: number };
      const status = e instanceof ApiError ? e.status : typeof err.status === 'number' && err.status >= 400 && err.status < 600 ? err.status : 500;
      const msg = publicError(e);
      if (status >= 500 || msg !== (err && err.message)) console.error(`[rs-api] ${req.method} ${(req.url || '').split('?')[0]}:`, err && err.message);
      if (!res.headersSent) fail(res, status, msg);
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
