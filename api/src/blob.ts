/**
 * 서버 저장소(접속 키 기록·로그인 진행 상태). 런타임 패키지 없이 REST로.
 * - RS_STORE_DIR가 있으면 그 폴더(로컬 시험용)
 * - 아니면 함수 앱의 스토리지 계정 Blob 컨테이너(RS_STORE_CONTAINER, 기본 rs-api)
 *   · AzureWebJobsStorage 연결 문자열(AccountKey) → 공유 키 서명
 *   · AzureWebJobsStorage__accountName(관리 ID 방식) → 관리 ID 토큰
 */
import { createHash, createHmac } from 'crypto';
import { promises as fs } from 'fs';
import * as path from 'path';

export interface IStore {
  get(name: string): Promise<string | undefined>;
  put(name: string, text: string): Promise<void>;
  remove(name: string): Promise<void>;
  /** 내용과 버전 표시(ETag). 없으면 undefined */
  getTagged(name: string): Promise<{ text: string; etag: string } | undefined>;
  /**
   * 조건부 쓰기: etag가 있으면 그 버전일 때만, null이면 파일이 없을 때만 쓴다.
   * 그새 다른 쪽이 바꿨으면 false(다시 읽고 다시 해야 함)
   */
  putIf(name: string, text: string, etag: string | null): Promise<boolean>;
  /** 이름이 prefix로 시작하는 파일 목록(이름과 마지막으로 바뀐 때, ms) */
  list(prefix: string): Promise<{ name: string; modified: number }[]>;
}

/** 저장소 속사정 오류(상태 번호·ETag 등). 서버 기록에만 남기고 선생님께는 일반 안내를 보인다(publicError, R1U-19) */
export function storeError(message: string): Error {
  return Object.assign(new Error(message), { internal: true });
}

/** 저장소 요청 하나의 시간 한도: 느린 저장소가 모든 요청을 막지 않게 */
export const STORE_TIMEOUT_MS = 20 * 1000;

/** 같은 내용이면 같은 표시(로컬 폴더 저장소용) */
const textTag = (t: string): string => `"${createHash('sha256').update(t, 'utf8').digest('hex').slice(0, 32)}"`;

export class DirStore implements IStore {
  constructor(private dir: string) {}
  private file(name: string): string {
    if (!/^[A-Za-z0-9._/-]+$/.test(name) || name.indexOf('..') >= 0) throw storeError('bad name');
    return path.join(this.dir, name);
  }
  public async get(name: string): Promise<string | undefined> {
    try {
      return await fs.readFile(this.file(name), 'utf8');
    } catch {
      return undefined;
    }
  }
  public async put(name: string, text: string): Promise<void> {
    const f = this.file(name);
    await fs.mkdir(path.dirname(f), { recursive: true });
    // 임시 파일에 쓰고 바꿔 끼움: 동시에 읽는 쪽이 반쯤 쓴 내용을 보지 않게
    const tmp = `${f}.${process.pid}.${Math.random().toString(36).slice(2)}.tmp`;
    await fs.writeFile(tmp, text, 'utf8');
    await fs.rename(tmp, f);
  }
  /**
   * 지우기도 putIf와 같은 차례로(40회차): 비교와 쓰기 사이에 지우면 putIf가 지운 기록을 되살렸음
   * (예: 지운 키의 마지막 사용 시각 적기). 진짜 저장소(Blob)는 If-Match로 한 번에 비교·씀
   */
  public remove(name: string): Promise<void> {
    const run = this.lock.then(() => fs.rm(this.file(name), { force: true }));
    this.lock = run.catch(() => undefined);
    return run;
  }
  public async getTagged(name: string): Promise<{ text: string; etag: string } | undefined> {
    const text = await this.get(name);
    return text === undefined ? undefined : { text, etag: textTag(text) };
  }
  private lock: Promise<unknown> = Promise.resolve();
  /** 로컬 시험용: 읽은 뒤 내용이 바뀌었으면 false. 비교와 쓰기는 이 저장소 안에서 하나씩 */
  public putIf(name: string, text: string, etag: string | null): Promise<boolean> {
    const run = this.lock.then(async () => {
      const cur = await this.get(name);
      if (etag === null ? cur !== undefined : cur === undefined || textTag(cur) !== etag) return false;
      await this.put(name, text);
      return true;
    });
    this.lock = run.catch(() => undefined);
    return run;
  }
  public async list(prefix: string): Promise<{ name: string; modified: number }[]> {
    const out: { name: string; modified: number }[] = [];
    const walk = async (rel: string): Promise<void> => {
      let names: string[];
      try {
        names = await fs.readdir(path.join(this.dir, rel));
      } catch {
        return;
      }
      for (const n of names) {
        if (n.endsWith('.tmp')) continue;
        const r = rel ? `${rel}/${n}` : n;
        const st = await fs.stat(path.join(this.dir, r)).catch(() => undefined);
        if (!st) continue;
        if (st.isDirectory()) await walk(r);
        else if (r.startsWith(prefix)) out.push({ name: r, modified: st.mtimeMs });
      }
    };
    // prefix의 폴더부터(예: 'keys/' → keys 폴더)
    const top = prefix.indexOf('/') >= 0 ? prefix.slice(0, prefix.lastIndexOf('/')) : '';
    await walk(top);
    return out.sort((a, b) => (a.name < b.name ? -1 : 1));
  }
}

const VERSION = '2023-11-03';

export function parseConnectionString(cs: string): { account: string; key?: string; suffix: string } | undefined {
  const m: Record<string, string> = {};
  cs.split(';').forEach((p) => {
    const i = p.indexOf('=');
    if (i > 0) m[p.slice(0, i).trim()] = p.slice(i + 1).trim();
  });
  if (!m.AccountName) return undefined;
  return { account: m.AccountName, key: m.AccountKey, suffix: m.EndpointSuffix || 'core.windows.net' };
}

/** Blob 공유 키 서명(문서: Authorize with Shared Key) */
export function sharedKeySignature(
  account: string,
  keyB64: string,
  method: string,
  pathname: string,
  headers: Record<string, string>,
  contentLength: number
): string {
  const h = (n: string): string => headers[n] || '';
  const canonHeaders = Object.keys(headers)
    .filter((k) => k.startsWith('x-ms-'))
    .sort()
    .map((k) => `${k}:${headers[k]}`)
    .join('\n');
  const toSign = [
    method,
    h('content-encoding'),
    h('content-language'),
    contentLength > 0 ? String(contentLength) : '',
    h('content-md5'),
    h('content-type'),
    '',
    h('if-modified-since'),
    h('if-match'),
    h('if-none-match'),
    h('if-unmodified-since'),
    h('range'),
    canonHeaders,
    `/${account}${pathname}`
  ].join('\n');
  return createHmac('sha256', Buffer.from(keyB64, 'base64')).update(toSign, 'utf8').digest('base64');
}

/** 관리 ID 토큰(App Service·Functions의 IDENTITY_ENDPOINT) */
export async function managedIdentityToken(resource: string, clientId?: string): Promise<string> {
  const ep = process.env.IDENTITY_ENDPOINT;
  const hdr = process.env.IDENTITY_HEADER;
  if (!ep || !hdr) throw storeError('관리 ID를 쓸 수 없습니다(IDENTITY_ENDPOINT 없음).');
  const u = new URL(ep);
  u.searchParams.set('resource', resource);
  u.searchParams.set('api-version', '2019-08-01');
  if (clientId) u.searchParams.set('client_id', clientId);
  const r = await fetch(u, { headers: { 'X-IDENTITY-HEADER': hdr }, signal: AbortSignal.timeout(STORE_TIMEOUT_MS) });
  if (!r.ok) throw storeError(`관리 ID 토큰을 받지 못했습니다(${r.status}).`);
  return ((await r.json()) as { access_token: string }).access_token;
}

export class BlobStore implements IStore {
  private ready = false;
  private miToken: { value: string; until: number } | undefined;

  constructor(
    private account: string,
    private container: string,
    private key: string | undefined,
    private suffix = 'core.windows.net',
    private miClientId?: string
  ) {}

  private async headers(method: string, pathname: string, extra: Record<string, string>, len: number): Promise<Record<string, string>> {
    const h: Record<string, string> = { 'x-ms-date': new Date().toUTCString(), 'x-ms-version': VERSION, ...extra };
    if (this.key) {
      h.Authorization = `SharedKey ${this.account}:${sharedKeySignature(this.account, this.key, method, pathname, h, len)}`;
    } else {
      if (!this.miToken || this.miToken.until < Date.now()) {
        this.miToken = { value: await managedIdentityToken('https://storage.azure.com/', this.miClientId), until: Date.now() + 30 * 60 * 1000 };
      }
      h.Authorization = `Bearer ${this.miToken.value}`;
    }
    return h;
  }

  private async req(
    method: string,
    name: string | undefined,
    body?: string,
    extra: Record<string, string> = {},
    query: Record<string, string> = {},
    tries?: { n: number }
  ): Promise<Response> {
    const pathname = `/${this.container}${name ? '/' + name.split('/').map(encodeURIComponent).join('/') : ''}`;
    const bytes = body === undefined ? undefined : Buffer.from(body, 'utf8');
    const len = bytes ? bytes.length : 0;
    const keys = Object.keys(query).sort();
    // 서명에는 값을 디코딩한 채로, 주소에는 인코딩해서
    const signPath = keys.length ? `${pathname}\n${keys.map((k) => `${k.toLowerCase()}:${query[k]}`).join('\n')}` : pathname;
    const qs = keys.length ? `?${keys.map((k) => `${k}=${encodeURIComponent(query[k])}`).join('&')}` : '';
    // 잠깐의 429·5xx·연결 끊김은 짧게 다시(최대 3번). 요청마다 시간 한도
    for (let i = 0; ; i++) {
      if (tries) tries.n = i + 1;
      const h = await this.headers(method, signPath, extra, len);
      if (bytes) h['content-length'] = String(len);
      try {
        const r = await fetch(`https://${this.account}.blob.${this.suffix}${pathname}${qs}`, { method, headers: h, body: bytes, signal: AbortSignal.timeout(STORE_TIMEOUT_MS) });
        if ((r.status === 429 || r.status >= 500) && i < 2) {
          await new Promise((res) => setTimeout(res, 300 * (i + 1)));
          continue;
        }
        return r;
      } catch (e) {
        if (i >= 2) throw storeError(`저장소에 닿지 못했습니다(${(e as Error).name === 'TimeoutError' ? '시간 초과' : '연결 오류'}).`);
        await new Promise((res) => setTimeout(res, 300 * (i + 1)));
      }
    }
  }

  private async ensure(): Promise<void> {
    if (this.ready) return;
    const r = await this.req('PUT', undefined, undefined, {}, { restype: 'container' });
    if (!r.ok && r.status !== 409) throw storeError(`저장소 컨테이너를 만들지 못했습니다(${r.status}).`);
    this.ready = true;
  }

  public async get(name: string): Promise<string | undefined> {
    await this.ensure();
    const r = await this.req('GET', name);
    if (r.status === 404) return undefined;
    if (!r.ok) throw storeError(`저장소를 읽지 못했습니다(${r.status}).`);
    return r.text();
  }

  public async put(name: string, text: string): Promise<void> {
    await this.ensure();
    const r = await this.req('PUT', name, text, { 'x-ms-blob-type': 'BlockBlob', 'content-type': 'application/json' });
    if (!r.ok) throw storeError(`저장소에 쓰지 못했습니다(${r.status}).`);
  }

  public async getTagged(name: string): Promise<{ text: string; etag: string } | undefined> {
    await this.ensure();
    const r = await this.req('GET', name);
    if (r.status === 404) return undefined;
    if (!r.ok) throw storeError(`저장소를 읽지 못했습니다(${r.status}).`);
    const etag = r.headers.get('etag');
    if (!etag) throw storeError('저장소가 버전 표시(ETag)를 주지 않았습니다.');
    return { text: await r.text(), etag };
  }

  public async putIf(name: string, text: string, etag: string | null): Promise<boolean> {
    await this.ensure();
    const cond: Record<string, string> = etag === null ? { 'if-none-match': '*' } : { 'if-match': etag };
    const tries = { n: 0 };
    const r = await this.req('PUT', name, text, { 'x-ms-blob-type': 'BlockBlob', 'content-type': 'application/json', ...cond }, {}, tries);
    // 412: 그새 바뀜, 409: 없을 때만 쓰려 했는데 이미 있음
    if (r.status === 412 || r.status === 409) {
      // 다시 시도한 끝의 거절이면 앞 시도가 실제로 저장됐을 수 있다(응답만 끊김, R2C-9): 지금 내용이 내가 쓴 것이면 성공
      if (tries.n > 1 && (await this.get(name).catch(() => undefined)) === text) return true;
      return false;
    }
    if (!r.ok) throw storeError(`저장소에 쓰지 못했습니다(${r.status}).`);
    return true;
  }

  public async remove(name: string): Promise<void> {
    await this.ensure();
    const r = await this.req('DELETE', name);
    if (!r.ok && r.status !== 404) throw storeError(`저장소에서 지우지 못했습니다(${r.status}).`);
  }

  public async list(prefix: string): Promise<{ name: string; modified: number }[]> {
    await this.ensure();
    const out: { name: string; modified: number }[] = [];
    let marker = '';
    for (let page = 0; page < 50; page++) {
      const q: Record<string, string> = { restype: 'container', comp: 'list', prefix };
      if (marker) q.marker = marker;
      const r = await this.req('GET', undefined, undefined, {}, q);
      if (!r.ok) throw storeError(`저장소 목록을 읽지 못했습니다(${r.status}).`);
      const xml = await r.text();
      parseBlobList(xml).forEach((b) => out.push(b));
      marker = (/<NextMarker>([^<]*)<\/NextMarker>/.exec(xml) || ['', ''])[1];
      if (!marker) break;
    }
    return out;
  }
}

/** Blob 목록(XML)에서 이름과 마지막으로 바뀐 때 */
export function parseBlobList(xml: string): { name: string; modified: number }[] {
  const out: { name: string; modified: number }[] = [];
  const unxml = (t: string): string => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  const re = /<Blob>([\s\S]*?)<\/Blob>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml))) {
    const name = /<Name>([^<]*)<\/Name>/.exec(m[1]);
    const lm = /<Last-Modified>([^<]*)<\/Last-Modified>/.exec(m[1]);
    if (name) out.push({ name: unxml(name[1]), modified: lm ? Date.parse(lm[1]) || 0 : 0 });
  }
  return out;
}

export function storeFromEnv(env: NodeJS.ProcessEnv = process.env): IStore {
  if (env.RS_STORE_DIR) return new DirStore(env.RS_STORE_DIR);
  const container = env.RS_STORE_CONTAINER || 'rs-api';
  const cs = env.AzureWebJobsStorage ? parseConnectionString(env.AzureWebJobsStorage) : undefined;
  if (cs && cs.key) return new BlobStore(cs.account, container, cs.key, cs.suffix);
  const acct = env.AzureWebJobsStorage__accountName || (cs && cs.account);
  if (acct) return new BlobStore(acct, container, undefined, 'core.windows.net', env.AzureWebJobsStorage__clientId);
  throw storeError('저장소 설정이 없습니다(AzureWebJobsStorage 또는 RS_STORE_DIR).');
}
