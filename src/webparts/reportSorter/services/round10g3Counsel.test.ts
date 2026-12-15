// exceljs 가 쓰는 uuid 는 ESM 이라 jest 에서 못 읽는다 → 가짜로 대체
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';

const g0 = global as unknown as Record<string, unknown>;
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

/**
 * 10회차 g3: 상담 기록을 몇 개 쓴 뒤 하나를 지웠더니 모두 지워진 신고(2.4.0).
 * 올린 직후 SharePoint가 항목 정보(eTag)는 새 판을, 내려받기(downloadUrl)는 옛 내용을 주면
 * '읽고 → 고쳐 → If-Match 저장'이 새 eTag로 통과해 옛 내용으로 덮어썼다. 가짜 SharePoint(fetch)로 재현한다.
 * 학생 이름은 모두 지어낸 값이다.
 */
import { Graph, IDriveItem } from './graph';
import { IStoreLocation } from './store';
import { ICounsel, IStudentDetail, counselKey, removeOneCounsel } from './myClass';
import { DETAIL_BEHIND_STOP, DetailRead, detailBook, detailMissing, readDetail, readDetailForSave, saveDetail } from './myClassStore';

const loc: IStoreLocation = { driveId: 'd', folderId: 'ROOT' };
const stu: IStudentDetail[] = [
  { id: '20101', grade: 2, cls: 1, num: 1, name: '가나다' },
  { id: '20102', grade: 2, cls: 1, num: 2, name: '라마바' }
];
const C = (text: string, extra?: Partial<ICounsel>): ICounsel => ({ date: '2026-12-15', id: '20101', name: '가나다', kind: '학업', text, by: '담임', ...extra });

async function bodyBytes(b: unknown): Promise<ArrayBuffer> {
  // jest에서는 ArrayBuffer가 다른 세계(realm)에서 와 instanceof가 틀릴 수 있다
  if (b instanceof ArrayBuffer || Object.prototype.toString.call(b) === '[object ArrayBuffer]') return new Uint8Array(b as ArrayBuffer).slice().buffer;
  if (ArrayBuffer.isView(b)) return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
  const blob = b as Blob & { arrayBuffer?: () => Promise<ArrayBuffer> };
  if (typeof blob.arrayBuffer === 'function') return blob.arrayBuffer();
  return new Promise((resolve) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result as ArrayBuffer);
    r.readAsArrayBuffer(blob);
  });
}

interface IServer {
  /** 판마다의 내용(0판 = 처음) */
  versions: ArrayBuffer[];
  /** 내려받기(downloadUrl)가 이 판 내용을 준다(옛 내용). undefined면 지금 판 */
  staleAt?: number;
  /** true면 Graph content API(/items/F/content)도 staleAt 판을 준다(아니면 지금 판) */
  staleAll?: boolean;
  /** 항목 정보에 크기(size)를 넣는다 */
  withSize?: boolean;
  /** true면 GET 항목의 eTag·cTag가 PUT 응답과 다르게 보인다(올린 뒤 SharePoint가 속성을 고쳐 판이 바뀐 경우) */
  bumpAfterPut?: boolean;
  puts: number;
  downloads: { url: string; cache?: string }[];
}

const json = (body: unknown, status = 200): Response =>
  ({
    ok: status >= 200 && status < 300,
    status,
    statusText: '',
    headers: { get: (k: string) => (k === 'Content-Type' ? 'application/json' : null) },
    json: async () => body,
    arrayBuffer: async () => new ArrayBuffer(0)
  }) as unknown as Response;
const bin = (b: ArrayBuffer): Response =>
  ({
    ok: true,
    status: 200,
    statusText: '',
    headers: { get: (k: string) => (k === 'Content-Type' ? 'application/octet-stream' : null) },
    json: async () => ({}),
    arrayBuffer: async () => b.slice(0)
  }) as unknown as Response;

/** 학생 상세 2-1 파일 하나만 있는 가짜 SharePoint(Graph REST + downloadUrl) */
function fakeSharePoint(first: ArrayBuffer): { srv: IServer; fetch: jest.Mock } {
  const srv: IServer = { versions: [first], puts: 0, downloads: [] };
  const ver = (): number => srv.versions.length - 1;
  const tag = (): string => `${ver()}${srv.bumpAfterPut && ver() > 0 ? 'b' : ''}`;
  const item = (): IDriveItem => ({
    id: 'F',
    name: '학생 상세 2-1.xlsx',
    webUrl: '',
    ...(srv.withSize ? { size: srv.versions[ver()].byteLength } : {}),
    eTag: `"{F},${tag()}"`,
    cTag: `"c:{F},${tag()}"`,
    '@microsoft.graph.downloadUrl': `https://dl.example/F?v=${ver()}&t=${Math.random()}`
  });
  const f = jest.fn(async (u: unknown, init?: RequestInit) => {
    const url = String(u);
    const method = ((init && init.method) || 'GET').toUpperCase();
    if (url.indexOf('https://dl.example/F') === 0) {
      srv.downloads.push({ url, cache: init && init.cache });
      return bin(srv.versions[srv.staleAt !== undefined ? srv.staleAt : ver()]);
    }
    if (method === 'GET' && /\/items\/ROOT:/.test(url)) return /%ED%95%99%EC%83%9D%20%EC%83%81%EC%84%B8%202-1/.test(url) ? json(item()) : json({}, 404);
    if (method === 'GET' && /\/items\/F\/content$/.test(url)) {
      srv.downloads.push({ url: 'content' });
      return bin(srv.versions[srv.staleAll && srv.staleAt !== undefined ? srv.staleAt : ver()]);
    }
    if (method === 'PUT' && /\/items\/F\/content$/.test(url)) {
      const want = ((init && init.headers) as Record<string, string>)['If-Match'];
      if (want !== item().eTag) return json({ error: { code: 'notAllowed', message: 'precondition' } }, 412);
      srv.versions.push(await bodyBytes(init && init.body));
      srv.puts++;
      // PUT 응답은 속성 고치기 전 판(bumpAfterPut이면 GET은 다른 eTag를 줌)
      const v = ver();
      return json({ id: 'F', name: '학생 상세 2-1.xlsx', webUrl: '', eTag: `"{F},${v}"`, cTag: `"c:{F},${v}"` });
    }
    return json({ error: { message: `모르는 요청 ${method} ${url}` } }, 400);
  });
  return { srv, fetch: f };
}

/** 화면(CounselSheet)이 하는 대로: 저장 직전 다시 읽고(화면과 견줌), 고쳐 저장하고, 화면 목록을 저장한 것으로 바꾼다 */
async function counselWrite(graph: Graph, screen: DetailRead | undefined, fn: (l: ICounsel[]) => ICounsel[], waits: number[] = [0, 0]): Promise<DetailRead> {
  const latest = await readDetailForSave(graph, loc, 2026, 2, 1, 'counsel', screen, waits);
  if (latest.state !== 'ok') throw new Error('파일 없음');
  const next = fn(latest.counsels);
  const it = await saveDetail(graph, loc, 2026, 2, 1, latest.students, next, latest.item, { others: latest.others, raw: latest.raw });
  return { ...latest, counsels: next, item: it };
}

const texts = (d: DetailRead): string[] => (d.state === 'ok' ? d.counsels.map((c) => c.text).sort() : []);

describe('10회차 g3: 상담 기록 지우기가 다른 기록까지 지우지 않게', () => {
  const realFetch = global.fetch;
  afterEach(() => {
    global.fetch = realFetch;
  });

  it('올린 직후 내려받기가 옛 내용을 줘도(eTag는 새 판), 1~4를 쓰고 2를 지우면 1·3·4가 남는다', async () => {
    const { srv, fetch } = fakeSharePoint(await detailBook(stu, []));
    global.fetch = fetch as unknown as typeof global.fetch;
    const graph = new Graph({ getToken: async () => 't' });
    let screen = await readDetail(graph, loc, 2026, 2, 1);
    for (const t of ['1', '2', '3', '4']) screen = await counselWrite(graph, screen, (l) => [C(t)].concat(l));
    expect(texts(screen)).toEqual(['1', '2', '3', '4']);
    // 지우기 직전 읽기: SharePoint 내려받기가 처음(기록 없던) 판을 준다
    srv.staleAt = 0;
    const target = (screen.state === 'ok' ? screen.counsels : []).find((c) => c.text === '2')!;
    screen = await counselWrite(graph, screen, (l) => removeOneCounsel(l, target) || l);
    srv.staleAt = undefined;
    // 실제 파일 내용(가장 새 판)
    const disk = new Graph({ getToken: async () => 't' });
    expect(texts(await readDetail(disk, loc, 2026, 2, 1))).toEqual(['1', '3', '4']);
    expect(srv.puts).toBe(5);
  });

  it('화면과 견주지 않는 옛 호출이어도(2.4.0 그대로의 흐름) 지운 뒤 1·3·4가 남는다', async () => {
    const { srv, fetch } = fakeSharePoint(await detailBook(stu, []));
    global.fetch = fetch as unknown as typeof global.fetch;
    const graph = new Graph({ getToken: async () => 't' });
    await readDetail(graph, loc, 2026, 2, 1);
    for (const t of ['1', '2', '3', '4']) await counselWrite(graph, undefined, (l) => [C(t)].concat(l));
    srv.staleAt = 0;
    const target = C('2');
    // 2.4.0의 지우기(같은 기록 모두 거름)
    await counselWrite(graph, undefined, (l) => l.filter((x) => !(x.id === target.id && x.date === target.date && x.text === target.text && x.kind === target.kind)));
    srv.staleAt = undefined;
    expect(texts(await readDetail(new Graph({ getToken: async () => 't' }), loc, 2026, 2, 1))).toEqual(['1', '3', '4']);
  });

  it('다른 기기가 방금 고쳐 downloadUrl이 옛 내용(크기가 항목 정보와 다름)을 주면 Graph content API로 다시 받는다', async () => {
    const { srv, fetch } = fakeSharePoint(await detailBook(stu, []));
    global.fetch = fetch as unknown as typeof global.fetch;
    srv.withSize = true;
    const other = new Graph({ getToken: async () => 't' });
    const o = await readDetailForSave(other, loc, 2026, 2, 1, 'counsel');
    if (o.state !== 'ok') throw new Error('x');
    await saveDetail(other, loc, 2026, 2, 1, o.students, [C('다른 기기 기록')], o.item, { others: o.others, raw: o.raw });
    srv.staleAt = 0;
    const mine = new Graph({ getToken: async () => 't' });
    const n = srv.downloads.length;
    expect(texts(await readDetail(mine, loc, 2026, 2, 1))).toEqual(['다른 기기 기록']);
    expect(srv.downloads.slice(n).map((d) => (d.url === 'content' ? 'content' : 'dl'))).toEqual(['dl', 'content']);
  });

  it('내려받기는 브라우저 캐시를 쓰지 않는다(cache: no-store)', async () => {
    const { srv, fetch } = fakeSharePoint(await detailBook(stu, [C('옛')]));
    global.fetch = fetch as unknown as typeof global.fetch;
    const graph = new Graph({ getToken: async () => 't' });
    await readDetail(graph, loc, 2026, 2, 1);
    expect(srv.downloads.length).toBe(1);
    expect(srv.downloads[0].cache).toBe('no-store');
  });

  it('올린 판과 지금 판이 다르면(그사이 누가 고침) 기억한 내용을 쓰지 않고 새로 내려받는다', async () => {
    const graph = new Graph({ getToken: async () => 't' });
    const { srv, fetch } = fakeSharePoint(await detailBook(stu, []));
    global.fetch = fetch as unknown as typeof global.fetch;
    const screen = await readDetail(graph, loc, 2026, 2, 1);
    await counselWrite(graph, screen, (l) => [C('내 기록')].concat(l));
    // 다른 기기(다른 Graph)가 기록을 더함
    const other = new Graph({ getToken: async () => 't' });
    const o = await readDetailForSave(other, loc, 2026, 2, 1, 'counsel');
    if (o.state !== 'ok') throw new Error('x');
    await saveDetail(other, loc, 2026, 2, 1, o.students, [C('남의 기록')].concat(o.counsels), o.item, { others: o.others, raw: o.raw });
    const n = srv.downloads.length;
    const again = await readDetail(graph, loc, 2026, 2, 1);
    expect(srv.downloads.length).toBe(n + 1);
    expect(texts(again)).toEqual(['남의 기록', '내 기록']);
  });

  it('판이 바뀌어 기억한 내용을 못 쓰고 옛 내용이 오면: 화면에 있는 기록이 빠졌다고 보고 저장하지 않는다(파일 그대로)', async () => {
    const { srv, fetch } = fakeSharePoint(await detailBook(stu, []));
    global.fetch = fetch as unknown as typeof global.fetch;
    srv.bumpAfterPut = true;
    srv.staleAll = true;
    const graph = new Graph({ getToken: async () => 't' });
    let screen = await readDetail(graph, loc, 2026, 2, 1);
    for (const t of ['1', '2', '3']) screen = await counselWrite(graph, screen, (l) => [C(t)].concat(l));
    expect(texts(screen)).toEqual(['1', '2', '3']);
    srv.staleAt = 0;
    const puts = srv.puts;
    const target = (screen.state === 'ok' ? screen.counsels : []).find((c) => c.text === '2')!;
    await expect(counselWrite(graph, screen, (l) => removeOneCounsel(l, target) || l)).rejects.toThrow(DETAIL_BEHIND_STOP({ counsels: 3, students: 0 }));
    expect(srv.puts).toBe(puts);
    srv.staleAt = undefined;
    expect(texts(await readDetail(new Graph({ getToken: async () => 't' }), loc, 2026, 2, 1))).toEqual(['1', '2', '3']);
  });

  it('옛 내용이 한 번만 오면 조금 기다렸다 다시 읽어 저장한다', async () => {
    const { srv, fetch } = fakeSharePoint(await detailBook(stu, []));
    global.fetch = fetch as unknown as typeof global.fetch;
    srv.bumpAfterPut = true;
    srv.staleAll = true;
    const graph = new Graph({ getToken: async () => 't' });
    let screen = await readDetail(graph, loc, 2026, 2, 1);
    for (const t of ['1', '2']) screen = await counselWrite(graph, screen, (l) => [C(t)].concat(l));
    // 다음 내려받기 한 번만 옛 판
    srv.staleAt = 0;
    const realFetchInner = fetch.getMockImplementation()!;
    let first = true;
    fetch.mockImplementation(async (u: unknown, init?: RequestInit) => {
      if (String(u).indexOf('https://dl.example/F') === 0 && !first) srv.staleAt = undefined;
      if (String(u).indexOf('https://dl.example/F') === 0) first = false;
      return realFetchInner(u, init);
    });
    const target = (screen.state === 'ok' ? screen.counsels : []).find((c) => c.text === '1')!;
    await counselWrite(graph, screen, (l) => removeOneCounsel(l, target) || l);
    expect(texts(await readDetail(new Graph({ getToken: async () => 't' }), loc, 2026, 2, 1))).toEqual(['2']);
  });
});

describe('10회차 g3: 상담 기록 하나 지우기·화면과 견주기', () => {
  it('같은 기록이 둘 있으면 하나만 지운다', () => {
    const l = [C('같음'), C('다름'), C('같음')];
    const out = removeOneCounsel(l, C('같음'))!;
    expect(out.map((c) => c.text)).toEqual(['다름', '같음']);
    expect(l.length).toBe(3);
  });

  it('지울 기록이 없으면 undefined(아무것도 지우지 않음)', () => {
    expect(removeOneCounsel([C('1')], C('2'))).toBeUndefined();
  });

  it('적은 사람·이름이 다르면 다른 기록, 빈칸 차이는 같은 기록', () => {
    expect(removeOneCounsel([C('1', { by: '다른 담임' })], C('1'))).toBeUndefined();
    expect(counselKey(C('가 나'))).toBe(counselKey(C('가나 ')));
  });

  it('detailMissing: 화면에 있는데 파일에 없는 상담 기록·학생 수를 센다(같은 기록 여럿은 그 수만큼)', () => {
    const item: IDriveItem = { id: 'F', name: 'x', webUrl: '' };
    const ok = (counsels: ICounsel[], students: IStudentDetail[] = stu): DetailRead => ({ state: 'ok', students, counsels, item, warnings: [] });
    expect(detailMissing(undefined, ok([]))).toBeUndefined();
    expect(detailMissing({ state: 'none' }, ok([]))).toBeUndefined();
    expect(detailMissing(ok([C('1')]), ok([C('2'), C('1')]))).toBeUndefined();
    expect(detailMissing(ok([C('1'), C('1')]), ok([C('1')]))).toEqual({ counsels: 1, students: 0 });
    expect(detailMissing(ok([C('1')]), ok([], [stu[0]]))).toEqual({ counsels: 1, students: 1 });
    expect(detailMissing(ok([C('1')]), { state: 'none' })).toEqual({ counsels: 1, students: 2 });
  });
});
