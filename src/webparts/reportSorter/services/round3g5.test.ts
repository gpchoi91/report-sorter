/**
 * 3차 고침(g5) 동작 시험: Graph 시간 제한·요청 과다·잠김 바로 실패·큰 파일 나눠 올리기·SharePoint 조용한 호출,
 * 내 설정 파일 동시 저장(N-4)·깨진 파일 복구(N-5), 사용 기록 덧붙이기·고친 흔적(E-31),
 * 주간 계획 충돌 안내(R1U-6·R2U-14)·서버 판(W-23)·올리기 실패 안내(R2U-15)·Word 잠김(W-6), 안내 글(투표·버전 정리).
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import { Graph, GraphError, friendlyError, timedFetch } from './graph';
import { auditTamperSigns, readAuditMonth } from './audit';
import { entryToSave, IWpEntry, uploadWord, weekStamp, withMine, wpConflictText, wpPostFail, wpPostFailText } from './weeklyPlan';
import { guideDef } from './guides';
import { LEGACY_VERSIONS_ADMIN_STEPS } from './savedMsgs';

const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

const wait = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));
const enc = (s: string): ArrayBuffer => {
  const b = new TextEncoder().encode(s);
  const out = new ArrayBuffer(b.length);
  new Uint8Array(out).set(b);
  return out;
};
const dec = (b: ArrayBuffer): string => new TextDecoder().decode(b);
const status = (s: number, m: string): Error => Object.assign(new Error(m), { status: s });

// ---------------------------------------------------------------- 가짜 fetch
type FakeRes = { status: number; body?: unknown; headers?: Record<string, string> };
function res(r: FakeRes): Response {
  const h = r.headers || {};
  return {
    ok: r.status >= 200 && r.status < 300,
    status: r.status,
    statusText: '',
    headers: { get: (k: string) => (k in h ? h[k] : r.body !== undefined && k === 'Content-Type' ? 'application/json' : null) },
    json: async () => r.body,
    arrayBuffer: async () => new ArrayBuffer(0)
  } as unknown as Response;
}
const tokens = { getToken: async () => 't' };

describe('Graph 시간 제한(A-15)', () => {
  const realFetch = global.fetch;
  afterEach(() => {
    global.fetch = realFetch;
  });

  /** 응답을 끝내 주지 않다가, 끊으면(abort) AbortError를 내는 fetch */
  const hangingFetch = (): jest.Mock =>
    jest.fn(
      (_u: string, init: RequestInit) =>
        new Promise((_resolve, reject) => {
          const s = init.signal;
          if (s)
            s.addEventListener('abort', () => {
              const e = new Error('aborted');
              e.name = 'AbortError';
              reject(e);
            });
        })
    );

  it('응답이 시간 안에 안 오면 끊고 다시 보내지 않는다(timeout 오류, 쉬운 안내)', async () => {
    const f = hangingFetch();
    global.fetch = f as unknown as typeof fetch;
    const g = new Graph(tokens, { requestMs: 30 });
    const err = await g.call('GET', '/me').catch((e) => e);
    expect(err).toBeInstanceOf(GraphError);
    expect(err).toMatchObject({ status: 0, code: 'timeout' });
    expect(f).toHaveBeenCalledTimes(1);
    expect(friendlyError(err)).toMatch(/응답이 너무 늦어/);
  });

  it('요청마다 시간을 따로 줄 수 있다(timeoutMs)', async () => {
    const f = hangingFetch();
    global.fetch = f as unknown as typeof fetch;
    const g = new Graph(tokens, { requestMs: 60000 });
    const t0 = Date.now();
    await expect(g.call('GET', '/me', undefined, undefined, undefined, undefined, { timeoutMs: 20 })).rejects.toMatchObject({ code: 'timeout' });
    expect(Date.now() - t0).toBeLessThan(5000);
  });

  it('파일을 올리는 요청은 조각 시간(chunkMs)만큼 기다린다', async () => {
    global.fetch = hangingFetch() as unknown as typeof fetch;
    const g = new Graph(tokens, { requestMs: 20, chunkMs: 300 });
    let err: unknown;
    const p = g.call('PUT', '/drives/d/items/i/content', enc('x')).catch((e) => {
      err = e;
    });
    await wait(100);
    expect(err).toBeUndefined();
    await p;
    expect(err).toMatchObject({ code: 'timeout' });
  });

  it('timedFetch: 시간 안에 온 응답은 그대로, 다른 오류도 그대로', async () => {
    global.fetch = jest.fn(async () => res({ status: 200, body: { a: 1 } })) as unknown as typeof fetch;
    await expect((await timedFetch('https://x', {}, 1000)).json()).resolves.toEqual({ a: 1 });
    global.fetch = jest.fn(async () => {
      throw new TypeError('Failed to fetch');
    }) as unknown as typeof fetch;
    await expect(timedFetch('https://x', {}, 1000)).rejects.toBeInstanceOf(TypeError);
  });

  it('SharePoint 호출도 시간 제한', async () => {
    global.fetch = hangingFetch() as unknown as typeof fetch;
    const g = new Graph({ ...tokens, getTokenFor: async () => 'sp' }, { requestMs: 20 });
    await expect(g.sp('https://school.sharepoint.com/sites/a', 'GET', 'web')).rejects.toMatchObject({ code: 'timeout' });
  });
});

describe('Graph 요청 과다(E-13)·잠김(W-6)', () => {
  const realFetch = global.fetch;
  afterEach(() => {
    global.fetch = realFetch;
  });

  it('요청 과다(429)는 보통 오류보다 더 여러 번 기다렸다 다시(Retry-After 따름), 기다림을 알린다', async () => {
    const codes = [429, 429, 429, 429, 429, 429, 200];
    const f = jest.fn(async () => res({ status: codes.shift()!, body: { ok: 1 }, headers: { 'Retry-After': '0' } }));
    global.fetch = f as unknown as typeof fetch;
    const g = new Graph(tokens);
    const waits: number[] = [];
    g.onWait = (_s, st) => waits.push(st);
    await expect(g.call('GET', '/me')).resolves.toEqual({ ok: 1 });
    expect(f).toHaveBeenCalledTimes(7);
    expect(waits).toEqual([429, 429, 429, 429, 429, 429]);
  });

  it('기다릴 시간의 합이 상한을 넘으면 기다리지 않고 바로 알린다', async () => {
    const f = jest.fn(async () => res({ status: 429, body: { error: { message: 'too many' } }, headers: { 'Retry-After': '200' } }));
    global.fetch = f as unknown as typeof fetch;
    const g = new Graph(tokens, { throttleBudgetSec: 100 });
    await expect(g.call('GET', '/me')).rejects.toMatchObject({ status: 429 });
    expect(f).toHaveBeenCalledTimes(1);
  });

  it('noLockRetry: 잠긴 파일(423)은 기다리지 않고 바로 실패, 없으면 기다렸다 다시', async () => {
    let f = jest.fn(async () => res({ status: 423, body: { error: { message: 'locked' } }, headers: { 'Retry-After': '0' } }));
    global.fetch = f as unknown as typeof fetch;
    const g = new Graph(tokens);
    await expect(g.call('PUT', '/drives/d/items/i/content', enc('x'), undefined, undefined, undefined, { noLockRetry: true })).rejects.toMatchObject({ status: 423 });
    expect(f).toHaveBeenCalledTimes(1);
    const codes = [423, 200];
    f = jest.fn(async () => res({ status: codes.shift()!, body: {}, headers: { 'Retry-After': '0' } }));
    global.fetch = f as unknown as typeof fetch;
    await expect(g.call('PUT', '/drives/d/items/i/content', enc('x'))).resolves.toEqual({});
    expect(f).toHaveBeenCalledTimes(2);
  });
});

describe('큰 파일 나눠 올리기(W-13)·SharePoint 조용한 호출', () => {
  const realFetch = global.fetch;
  afterEach(() => {
    global.fetch = realFetch;
  });

  it('uploadAt: 4MB가 넘으면 업로드 세션으로 조각내 올린다(같은 이름은 바꿈)', async () => {
    const calls: { url: string; method?: string; range?: string; body?: unknown }[] = [];
    const total = 5 * 1024 * 1024;
    global.fetch = jest.fn(async (url: string, init: RequestInit) => {
      const headers = (init.headers || {}) as Record<string, string>;
      calls.push({ url, method: init.method, range: headers['Content-Range'], body: init.body });
      if (/createUploadSession/.test(url)) return res({ status: 200, body: { uploadUrl: 'https://upload.example/s1' } });
      if (url.indexOf('https://upload.example/') === 0) {
        const end = Number((headers['Content-Range'] || '').split('-')[1].split('/')[0]);
        return end + 1 >= total ? res({ status: 201, body: { id: 'BIG', name: 'big.docx', webUrl: '' } }) : res({ status: 202, body: {} });
      }
      return res({ status: 500, body: {} });
    }) as unknown as typeof fetch;
    const g = new Graph(tokens);
    const it = await g.uploadAt('D', 'F', '주간/big.docx', new ArrayBuffer(total));
    expect(it.id).toBe('BIG');
    expect(calls[0].url).toMatch(/\/drives\/D\/items\/F:.*:\/createUploadSession$/);
    expect(String(calls[0].body)).toMatch(/"@microsoft.graph.conflictBehavior":"replace"/);
    expect(calls.filter((c) => /^https:\/\/upload\.example\//.test(c.url)).length).toBeGreaterThan(1);
    // 단순 업로드(:/content)는 쓰지 않음
    expect(calls.some((c) => /:\/content/.test(c.url))).toBe(false);
  });

  it('uploadAt: 4MB 이하는 한 번에(바꿈)', async () => {
    const urls: string[] = [];
    global.fetch = jest.fn(async (url: string) => {
      urls.push(url);
      return res({ status: 200, body: { id: 'S' } });
    }) as unknown as typeof fetch;
    await new Graph(tokens).uploadAt('D', 'F', 'a.json', enc('{}'));
    expect(urls).toHaveLength(1);
    expect(urls[0]).toMatch(/:\/content\?@microsoft\.graph\.conflictBehavior=replace$/);
  });

  it('sp(silent): 동의 창 없이 받을 수 없으면 보내지 않고 403, 조용히 받을 수 있으면 그 토큰으로', async () => {
    const f = jest.fn(async () => res({ status: 200, body: { ok: true } }));
    global.fetch = f as unknown as typeof fetch;
    const noisy = new Graph({ ...tokens, getTokenFor: async () => 'popup' });
    await expect(noisy.sp('https://school.sharepoint.com/sites/a', 'POST', 'x', undefined, undefined, true)).rejects.toMatchObject({ status: 403 });
    expect(f).not.toHaveBeenCalled();
    const asked: string[][] = [];
    const quiet = new Graph({
      ...tokens,
      getTokenFor: async () => 'popup',
      getTokenSilentFor: async (s: string[]) => {
        asked.push(s);
        return 'quiet';
      }
    });
    await expect(quiet.sp('https://school.sharepoint.com/sites/a', 'POST', 'x', undefined, undefined, true)).resolves.toEqual({ ok: true });
    expect(asked).toEqual([['https://school.sharepoint.com/AllSites.FullControl']]);
    const init = (f.mock.calls[0] as unknown as [string, RequestInit])[1];
    expect((init.headers as Record<string, string>).Authorization).toBe('Bearer quiet');
  });
});

// ---------------------------------------------------------------- 가짜 폴더(상대 경로마다 파일, 판 eTag는 쓸 때마다 바뀜)
class FakeFolder {
  public files = new Map<string, { text: string; ver: number }>();
  public versions: { [id: string]: unknown[] } = {};
  private meta(rel: string): { id: string; name: string; webUrl: string; eTag: string } {
    const f = this.files.get(rel)!;
    return { id: `I:${rel}`, name: rel.split('/').pop() || rel, webUrl: '', eTag: `"v${f.ver}"` };
  }
  private relOf(id: string): string {
    return id.replace(/^I:/, '');
  }
  private write(rel: string, buf: ArrayBuffer): { id: string; name: string; webUrl: string; eTag: string } {
    const f = this.files.get(rel);
    this.files.set(rel, { text: dec(buf), ver: f ? f.ver + 1 : 1 });
    return this.meta(rel);
  }
  /** 다른 기기가 저장한 것처럼 */
  public put(rel: string, text: string): void {
    const f = this.files.get(rel);
    this.files.set(rel, { text, ver: f ? f.ver + 1 : 1 });
  }
  public json(rel: string): unknown {
    const f = this.files.get(rel);
    return f ? JSON.parse(f.text) : undefined;
  }
  async downloadAt(_d: string, _f: string, rel: string): Promise<ArrayBuffer> {
    await wait(0);
    const f = this.files.get(rel);
    if (!f) throw status(404, 'itemNotFound');
    return enc(f.text);
  }
  async childAt(_d: string, _f: string, rel: string): Promise<unknown> {
    await wait(0);
    if (this.files.has(rel)) return this.meta(rel);
    // 폴더(그 아래 파일이 있으면)
    const pre = rel + '/';
    return Array.from(this.files.keys()).some((k) => k.indexOf(pre) === 0) ? { id: `DIR:${rel}`, name: rel, webUrl: '' } : undefined;
  }
  async listChildren(_d: string, id: string): Promise<unknown[]> {
    const pre = id.replace(/^DIR:/, '') + '/';
    return Array.from(this.files.keys())
      .filter((k) => k.indexOf(pre) === 0 && k.slice(pre.length).indexOf('/') < 0)
      .map((k) => this.meta(k));
  }
  async call(method: string, path: string): Promise<unknown> {
    await wait(0);
    const v = /\/items\/(.+)\/versions/.exec(path);
    if (method === 'GET' && v) return { value: this.versions[decodeURIComponent(v[1])] || [] };
    const m = /\/items\/(.+)\/content$/.exec(path);
    const rel = m ? this.relOf(decodeURIComponent(m[1])) : '';
    const f = this.files.get(rel);
    if (method !== 'GET' || !f) throw status(404, 'itemNotFound');
    return enc(f.text);
  }
  async replaceContent(_d: string, id: string, buf: ArrayBuffer, ifMatch?: string): Promise<unknown> {
    await wait(0);
    const rel = this.relOf(id);
    if (!this.files.has(rel)) throw status(404, 'itemNotFound');
    if (ifMatch && ifMatch !== this.meta(rel).eTag) throw status(412, 'precondition');
    return this.write(rel, buf);
  }
  async uploadIn(_d: string, _f: string, rel: string, buf: ArrayBuffer, conflict: string): Promise<unknown> {
    await wait(0);
    if (this.files.has(rel) && conflict === 'fail') throw status(409, 'nameAlreadyExists');
    let r = rel;
    if (this.files.has(rel) && conflict === 'rename') r = rel.replace(/(\.[^./]+)$/, ' 1$1');
    return this.write(r, buf);
  }
  async uploadAt(_d: string, _f: string, rel: string, buf: ArrayBuffer): Promise<unknown> {
    await wait(0);
    return this.write(rel, buf);
  }
}
const asGraph = (g: FakeFolder): Graph => g as unknown as Graph;
const LOC = { driveId: 'D', folderId: 'F' };

type StoreMod = typeof import('./store');
/** 앱 한 벌(전역 캐시가 따로인 store: 다른 창·기기) */
function session(): StoreMod {
  let m: StoreMod | undefined;
  jest.isolateModules(() => {
    // eslint-disable-next-line @typescript-eslint/no-require-imports
    m = require('./store') as StoreMod;
  });
  return m as StoreMod;
}

describe('내 설정 파일: 두 기기 동시 저장(N-4)', () => {
  const ACC = 'teacher@school.kr';
  beforeEach(() => window.localStorage.clear());

  it('다른 기기가 그사이 저장했으면 다시 읽어 바뀐 칸만 얹는다(덮어쓰지 않음)', async () => {
    const g = new FakeFolder();
    const A = session();
    const rel = A.userFileName(ACC);
    g.put(rel, JSON.stringify({ tileSize: 'large' }));
    await A.initUserData(asGraph(g), LOC, ACC);
    // 다른 기기(휴대폰)가 다른 칸을 저장
    g.put(rel, JSON.stringify({ tileSize: 'large', myHiddenTiles: ['chat'] }));
    A.userSet('tileSize', 'small');
    await wait(900);
    await A.flushUserData();
    expect(g.json(rel)).toEqual({ tileSize: 'small', myHiddenTiles: ['chat'] });
    expect(A.userSaveFailed()).toBe(false);
  });

  it('창을 닫는 중 저장(quick)이 다른 기기와 겹치면 덮지 않고, 바뀐 칸을 남겨 다음에 열 때 얹는다', async () => {
    const g = new FakeFolder();
    const phone = session();
    const pc = session();
    const rel = phone.userFileName(ACC);
    g.put(rel, JSON.stringify({}));
    await phone.initUserData(asGraph(g), LOC, ACC);
    await pc.initUserData(asGraph(g), LOC, ACC);
    phone.userSet('tileSize', 'small');
    await phone.flushUserData();
    expect(g.json(rel)).toEqual({ tileSize: 'small' });
    // PC는 옛 판을 들고 창을 닫음: 휴대폰 저장을 덮지 않는다
    pc.userSet('myHiddenTiles', ['weekly']);
    await pc.flushUserData();
    expect(g.json(rel)).toEqual({ tileSize: 'small' });
    // PC에서 앱을 다시 열면 남긴 칸을 최신 내용에 얹어 저장
    const pc2 = session();
    await pc2.initUserData(asGraph(g), LOC, ACC);
    await pc2.flushUserData();
    expect(g.json(rel)).toEqual({ tileSize: 'small', myHiddenTiles: ['weekly'] });
    expect(pc2.userGet('myHiddenTiles')).toEqual(['weekly']);
    expect(window.localStorage.getItem(`rs-user-pending:${rel}`)).toBeNull();
  });
});

describe('내 설정 파일이 깨졌을 때(N-5)', () => {
  const ACC = 'teacher@school.kr';
  beforeEach(() => window.localStorage.clear());

  it('저장을 멈추고 알리며, 고치기를 누르면 깨진 내용을 .bak으로 보관하고 새로 만든다', async () => {
    const g = new FakeFolder();
    const S = session();
    const rel = S.userFileName(ACC);
    g.put(rel, '{"tileSize": "small", ');
    await S.initUserData(asGraph(g), LOC, ACC);
    expect(S.userFileBroken()).toBe(true);
    expect(S.userCanSave()).toBe(false);
    expect(S.userSaveProblem()).toMatch(/손상/);
    S.userSet('tileSize', 'small');
    await expect(S.repairUserFile()).resolves.toMatchObject({ ok: true });
    const bak = Array.from(g.files.keys()).find((k) => /\.손상-\d{8}-\d{6}\.json\.bak$/.test(k));
    expect(bak).toBeDefined();
    expect(g.files.get(bak!)!.text).toBe('{"tileSize": "small", ');
    expect(g.json(rel)).toEqual({ tileSize: 'small' });
    expect(S.userFileBroken()).toBe(false);
    expect(S.userCanSave()).toBe(true);
    expect(S.userSaveProblem()).toBeUndefined();
  });

  it('보관 이름과 깨진 JSON 판정', () => {
    const S = session();
    expect(S.brokenBackupName('사용자 설정/a@b.kr.json', new Date(2026, 11, 14, 9, 30, 5))).toBe('사용자 설정/a@b.kr.손상-20261214-093005.json.bak');
    let err: unknown;
    try {
      JSON.parse('{x');
    } catch (e) {
      err = e;
    }
    expect(S.isBrokenJson(err)).toBe(true);
    expect(S.isBrokenJson(status(404, 'x'))).toBe(false);
  });

  it('읽기만 실패(네트워크)면 깨짐으로 보지 않는다', async () => {
    const g = new FakeFolder();
    g.childAt = async () => {
      throw status(503, 'busy');
    };
    const S = session();
    await S.initUserData(asGraph(g), LOC, ACC);
    expect(S.userFileBroken()).toBe(false);
    expect(S.userCanSave()).toBe(false);
  });
});

describe('사용 기록(E-31)', () => {
  it('고친 흔적: 판 사이에 줄어든 크기, 다른 계정이 고친 판, 다른 계정의 줄', () => {
    const signs = auditTamperSigns(
      'a@school.kr',
      [
        { id: '1.0', size: 100 },
        { id: '3.0', size: 150, lastModifiedBy: { user: { email: 'Other@school.kr' } } },
        { id: '2.0', size: 200, lastModifiedBy: { user: { email: 'A@school.kr' } } }
      ],
      [
        { at: '2026-12-01T00:00:00Z', by: 'ㄱ', email: 'a@school.kr', feature: 'chat', action: '보냄' },
        { at: '2026-12-01T00:01:00Z', by: 'ㄴ', email: 'b@school.kr', feature: 'chat', action: '보냄' }
      ]
    );
    expect(signs).toHaveLength(3);
    expect(signs[0]).toMatch(/^3\.0 버전\(파일 버전 기록\)에서 파일이 줄었습니다.*버전 기록에서 확인/);
    expect(signs[0]).not.toMatch(/판 3/);
    expect(signs[1]).toMatch(/other@school\.kr/);
    expect(signs[2]).toMatch(/1개/);
  });

  it('덧붙이기만 한 파일은 흔적 없음(판 번호 10.0도 순서대로)', () => {
    const vs = [{ id: '10.0', size: 1000 }, { id: '2.0', size: 200 }, { id: '9.0', size: 900 }];
    expect(auditTamperSigns('a@school.kr', vs, [])).toEqual([]);
  });

  it('R3H-3 readAuditMonth: 폴더나 파일을 못 읽으면 알리고, 없는 달은 알리지 않는다', async () => {
    const said: unknown[] = [];
    const busy = Object.assign(new Error('x'), { status: 503 });
    const base = {
      childAt: async () => ({ id: 'F' }),
      listChildren: async () => [{ id: '1', name: 'a@s.kr.json' }, { id: '2', name: 'b@s.kr.json' }],
      downloadAt: async (_d: string, _f: string, rel: string) => {
        if (/b@s/.test(rel)) throw busy;
        return [{ at: '2026-12-01T00:00:00Z', by: '가', feature: 'chat', action: 'x' }];
      },
      call: async () => ({ value: [] })
    };
    const run = (over: object): Promise<unknown[]> => readAuditMonth({ ...base, ...over } as never, { driveId: 'd', folderId: 'f' } as never, '2026-12', (f) => said.push(f));
    expect(await run({})).toHaveLength(1);
    expect(said.splice(0)).toEqual([{ files: 1 }]);
    expect(await run({ listChildren: async () => Promise.reject(busy) })).toEqual([]);
    expect(said.splice(0)).toEqual([{ folder: busy }]);
    expect(await run({ childAt: async () => undefined })).toEqual([]);
    expect(said).toEqual([]);
  });
  it('readAuditMonth: 흔적이 있는 파일은 ⚠️ 줄을 더하고, 판을 못 읽으면 그냥 기록만', async () => {
    const g = new FakeFolder();
    const rel = '사용 기록/2026-12/a@school.kr.json';
    g.put(rel, JSON.stringify([{ at: '2026-12-01T00:00:00Z', by: 'ㄱ', email: 'a@school.kr', feature: 'chat', action: '보냄' }]));
    g.versions[`I:${rel}`] = [
      { id: '1.0', size: 300 },
      { id: '2.0', size: 120 }
    ];
    const out = await readAuditMonth(asGraph(g), LOC, '2026-12');
    expect(out).toHaveLength(2);
    const warn = out.find((e) => e.feature === 'audit');
    expect(warn && warn.action).toMatch(/고친 흔적/);
    expect(warn && warn.detail).toMatch(/a@school\.kr\.json/);
    // 판 목록을 못 읽음
    g.call = async (method: string, path: string): Promise<unknown> => {
      if (/versions/.test(path)) throw status(403, 'denied');
      return FakeFolder.prototype.call.call(g, method, path);
    };
    const plain = await readAuditMonth(asGraph(g), LOC, '2026-12');
    expect(plain.map((e) => e.feature)).toEqual(['chat']);
  });

  it('audit(): 판을 보고 덧붙인다(두 줄 모두 남음)', async () => {
    let mod: typeof import('./audit') | undefined;
    jest.isolateModules(() => {
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      mod = require('./audit') as typeof import('./audit');
    });
    const A = mod!;
    const g = new FakeFolder();
    A.initAudit(asGraph(g), LOC, 'ㄱ', 'a@school.kr');
    A.audit('chat', '보냄', 1);
    A.audit('chat', '보냄', 2);
    await wait(50);
    const rel = Array.from(g.files.keys()).find((k) => /a@school\.kr\.json$/.test(k))!;
    expect((g.json(rel) as unknown[]).length).toBe(2);
    expect(A.auditFailures()).toBe(0);
  });
});

// ---------------------------------------------------------------- 주간 계획
const entry = (o: Partial<IWpEntry>): IWpEntry => ({
  v: 1,
  monday: '2026-12-14',
  deptId: 'd1',
  deptName: '교무',
  days: [],
  note: { text: '' } as unknown as IWpEntry['note'],
  ...o
});

describe('주간 계획 충돌 안내(R1U-6·R2U-14)', () => {
  it('내가 다른 창에서 저장했으면 내 이름 대신 "다른 창에서 내가"', () => {
    const t = wpConflictText(entry({ by: '나', byEmail: 'Me@School.kr' }), 'me@school.kr', '12/14 09:00');
    expect(t.kind).toBe('me');
    expect(t.head).toMatch(/다른 창\(또는 다른 기기\)에서 내가/);
    expect(t.head).toMatch(/\(12\/14 09:00\)/);
    expect(t.head).not.toMatch(/나 선생님/);
    expect(t.overwriteAsk).toMatch(/이 창의 내용으로/);
  });
  it('다른 분이 저장했으면 그분 이름', () => {
    const t = wpConflictText(entry({ by: '김교사', byEmail: 'k@school.kr' }), 'me@school.kr');
    expect(t.kind).toBe('other');
    expect(t.head).toMatch(/김교사 선생님이/);
    expect(t.show).toBe('김교사 선생님 내용 보기');
    expect(t.reloadAsk).toMatch(/김교사 선생님이 저장한 내용/);
  });
  it('파일이 지워졌거나 읽을 수 없으면 따로 알린다', () => {
    const t = wpConflictText(undefined, 'me@school.kr');
    expect(t.kind).toBe('gone');
    expect(t.head).toMatch(/지워졌습니다/);
    expect(t.overwriteAsk).toMatch(/새로 만듭니다/);
  });
});

describe('주간 계획 서버 판(W-23)', () => {
  it('저장할 때는 읽을 때 붙인 판을 뺀다', () => {
    const e = entryToSave(entry({ rev: '"v3"', revAt: '2026-12-14T00:00:00Z', at: 'x' }));
    expect('rev' in e).toBe(false);
    expect('revAt' in e).toBe(false);
    expect(e.at).toBe('x');
  });
  it('weekStamp는 기기 시각보다 서버 판을 쓴다', () => {
    const a = weekStamp({ d1: entry({ rev: '"v1"', at: '2030-01-01' }) });
    const b = weekStamp({ d1: entry({ rev: '"v2"', at: '2020-01-01' }) });
    expect(a).not.toBe(b);
    expect(weekStamp({ d1: entry({ at: 't' }) })).toBe('d1@t');
  });
  it('withMine: 기기 시계가 틀려도 서버 시각으로 더 새것을 고른다', () => {
    // 내 기기 시계가 미래(at)여도 목록의 서버 시각이 더 새것이면 목록 것
    const listed = entry({ by: '목록', revAt: '2026-12-14T10:00:00Z', at: '2026-12-14T01:00:00Z' });
    const mine = entry({ by: '나', revAt: '2026-12-14T09:00:00Z', at: '2027-01-01T00:00:00Z' });
    expect(withMine({ d1: listed }, mine).d1.by).toBe('목록');
    expect(withMine({ d1: { ...listed, revAt: '2026-12-14T08:00:00Z' } }, mine).d1.by).toBe('나');
    // 같은 판이면 목록 것 그대로
    expect(withMine({ d1: entry({ by: '목록', rev: '"v5"' }) }, entry({ by: '나', rev: '"v5"' })).d1.by).toBe('목록');
    // 목록에 없으면 내 것
    expect(withMine({}, mine).d1.by).toBe('나');
  });
});

describe('주간 계획 채널 올리기 실패 안내(R2U-15)', () => {
  const denied = new GraphError(403, 'Forbidden');
  it('권한이 토큰에 없으면 선생님 말과 관리자용 자세한 말을 나눈다', () => {
    const r = wpPostFail('post', denied, ['User.Read', 'Files.ReadWrite.All']);
    expect(r.text).toBe('채널에 올릴 권한이 앱에 아직 없습니다. 관리자에게 이 화면을 보여 주세요.');
    expect(r.admin).toMatch(/ChannelMessage\.Send/);
    expect(r.admin).toMatch(/User\.Read, Files\.ReadWrite\.All/);
    expect(r.text).not.toMatch(/ChannelMessage/);
    expect(wpPostFailText('post', denied, [])).toMatch(/\(관리자용: /);
  });
  it('권한이 있으면 팀 구성원·채널 관리 확인', () => {
    const r = wpPostFail('post', denied, ['ChannelMessage.Send']);
    expect(r.text).toMatch(/모더레이션/);
    expect(r.admin).toMatch(/로그인 토큰에 있습니다/);
  });
  it('채널이 없으면(404)·PDF·첨부 실패는 관리자용 없이', () => {
    expect(wpPostFail('post', new GraphError(404, 'x')).admin).toBeUndefined();
    expect(wpPostFail('pdf', new Error('x')).text).toMatch(/PDF 파일 링크/);
    expect(wpPostFail('attach', new Error('x'), undefined, 'a.hwp').text).toMatch(/‘a\.hwp’/);
  });
});

describe('주간 계획 Word 저장(W-6)', () => {
  it('Word를 열어 둔 잠김(423)은 기다리지 않도록 noLockRetry로 올린다', async () => {
    const seen: unknown[][] = [];
    const g = {
      uploadIn: async (...a: unknown[]) => {
        seen.push(a);
        return { id: 'W' };
      },
      upload: async (...a: unknown[]) => {
        seen.push(a);
        return { id: 'W' };
      }
    } as unknown as Graph;
    await uploadWord(g, { driveId: 'D', folderId: 'F' } as Parameters<typeof uploadWord>[1], '주간/a.docx', enc('x'));
    await uploadWord(g, { driveId: 'D', path: '주간계획' } as Parameters<typeof uploadWord>[1], '주간/a.docx', enc('x'));
    expect(seen[0][4]).toBe('replace');
    expect(seen[0][5]).toEqual({ noLockRetry: true });
    expect(seen[1][3]).toBe('replace');
    expect(seen[1][4]).toEqual({ noLockRetry: true });
  });
});

describe('안내 글', () => {
  it('익명 투표도 관리자는 파일에서 누가 무엇을 골랐는지 볼 수 있음을 알린다', () => {
    const d = guideDef('chatPoll');
    const text = (d ? d.lines : []).map((l) => l.text).join('\n');
    expect(text).toMatch(/익명 투표도 고른 표는 계정과 함께/);
    expect(text).toMatch(/Microsoft Forms/);
  });
  it('예전 판 정리: 관리자가 손으로 하는 길(버전 기록·휴지통·PowerShell)', () => {
    const steps = LEGACY_VERSIONS_ADMIN_STEPS.join('\n');
    expect(steps).toMatch(/모든 버전 삭제/);
    expect(steps).toMatch(/휴지통/);
    expect(steps).toMatch(/Remove-PnPFileVersion/);
  });
});
