/**
 * 판(eTag)을 보고 쓰기: 덮어쓰기(lost update) 막기.
 *  - E-3 store: readJsonTagged · writeJsonIf · updateJson (StoreConflictError)
 *  - W-1 주간 계획: 같은 부서를 둘이 고쳐 저장하면 나중 저장이 앞 저장을 덮지 않는다
 *  - W-2 주간 계획: 부서 칸을 못 읽으면 저장을 막는다
 *  - M-3 저장한 메시지: 공용 설정 폴더가 아닌 본인 OneDrive의 정해진 폴더에, 옛 목록은 옮기고 지운다
 *  - R1C-11 판(eTag)이 없는 파일: 보호를 끄지 않고 다시 읽어 내용이 같을 때만 쓴다
 *  - R1C-5 주간 계획 판은 부서·주마다 따로
 *  - R1F-6·7·8 저장한 메시지: 지난 판 지우기, 앱 폴더(approot)에서 옮기기, OneDrive 없는 분
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import type { Graph, IDriveItem } from './graph';
import type { ISavedMsg } from './directChat';
import { deleteOldVersions, isStoreConflict, jsonSum, readJson, readJsonTagged, StoreConflictError, updateJson, writeJson, writeJsonIf } from './store';
import { IWpEntry, WP_FOLDER, WpTagBook, readEntryTagged, saveEntryIf } from './weeklyPlan';
import { addSaved, isNoOneDrive, mergeSaved, OLD_APPROOT_REL, removeSaved, SAVED_DIR, SAVED_NAME, SavedMsgStore, savedItems } from './savedMsgs';
import type { IAppSettings } from './config';

const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

const status = (s: number, m: string = 'x'): Error => Object.assign(new Error(m), { status: s });
const enc = (s: string): ArrayBuffer => {
  const b = new TextEncoder().encode(s);
  const out = new ArrayBuffer(b.length);
  new Uint8Array(out).set(b);
  return out;
};
const dec = (b: ArrayBuffer): string => new TextDecoder().decode(b);

interface IFile {
  id: string;
  key: string;
  text: string;
  ver: number;
}

/** 파일 몇 개가 있는 가짜 드라이브(판 번호를 매기고 If-Match·conflictBehavior=fail을 지킨다) */
class FakeDrive {
  public files: { [key: string]: IFile } = {};
  public writes: string[] = [];
  /** 쓰기 직전에 한 번 부르는 끼어들기(다른 사람이 먼저 저장하는 상황) */
  public beforeWrite: (() => void) | undefined;
  /** 응답만 끊긴 저장: 쓰기는 되었는데 412가 온 것처럼 */
  public lostResponse = false;
  public readError: Error | undefined;
  public approotError: Error | undefined;
  /** 내 OneDrive 찾기 실패(OneDrive 없음 404, 권한 403 등) */
  public myDriveError: Error | undefined;
  /** 판(eTag)을 주지 않는 서버처럼 */
  public noETag = false;
  /** 지난 판 지우기를 막음(권한·지원 안 함) */
  public versionDeleteError: Error | undefined;
  /** 지운 지난 판(파일 id/판 번호) */
  public deletedVersions: string[] = [];
  public deleted: string[] = [];
  private seq = 0;

  public put(key: string, text: string): IFile {
    const cur = this.files[key];
    if (cur) {
      cur.text = text;
      cur.ver++;
      return cur;
    }
    const f = { id: `I${++this.seq}`, key, text, ver: 1 };
    this.files[key] = f;
    return f;
  }
  public text(key: string): string | undefined {
    return this.files[key] && this.files[key].text;
  }
  private meta(f: IFile): IDriveItem {
    return { id: f.id, name: f.key.split('/').pop() || '', webUrl: '', eTag: this.noETag ? undefined : `"{${f.id}},${f.ver}"` } as IDriveItem;
  }
  private byId(id: string): IFile | undefined {
    return Object.keys(this.files)
      .map((k) => this.files[k])
      .find((f) => f.id === id);
  }
  private hook(): void {
    const h = this.beforeWrite;
    this.beforeWrite = undefined;
    if (h) h();
  }

  async childAt(_d: string, folderId: string, rel: string): Promise<IDriveItem | undefined> {
    if (this.readError) throw this.readError;
    const f = this.files[`${folderId}/${rel}`];
    return f ? this.meta(f) : undefined;
  }
  async getItemByPath(_d: string, p: string): Promise<IDriveItem | undefined> {
    if (this.readError) throw this.readError;
    const f = this.files[`root/${p}`];
    return f ? this.meta(f) : undefined;
  }
  async call<T>(method: string, p: string): Promise<T> {
    if (method === 'GET' && p.indexOf('/me/drive/special/approot:') === 0) {
      if (this.approotError) throw this.approotError;
      const rel = decodeURIComponent(p.slice('/me/drive/special/approot:/'.length).split('?')[0]);
      const f = this.files[`APPROOT/${rel}`];
      if (!f) throw status(404);
      return { ...this.meta(f), parentReference: { driveId: 'MYDRIVE' } } as unknown as T;
    }
    const m = /^\/drives\/[^/]+\/items\/([^/]+)\/content$/.exec(p);
    if (method === 'GET' && m) {
      const f = this.byId(m[1]);
      if (!f) throw status(404);
      return enc(f.text) as unknown as T;
    }
    const v = /^\/drives\/[^/]+\/items\/([^/]+)\/versions(?:\/([^/]+))?$/.exec(p);
    if (v && method === 'GET' && !v[2]) {
      const f = this.byId(v[1]);
      if (!f) throw status(404);
      const value: { id: string }[] = [];
      for (let n = f.ver; n >= 1; n--) if (this.deletedVersions.indexOf(`${f.id}/${n}.0`) < 0) value.push({ id: `${n}.0` });
      return { value } as unknown as T;
    }
    if (v && method === 'DELETE' && v[2]) {
      if (this.versionDeleteError) throw this.versionDeleteError;
      this.deletedVersions.push(`${v[1]}/${decodeURIComponent(v[2])}`);
      return undefined as unknown as T;
    }
    // SharePoint 고유 번호(판 지우기는 SharePoint REST로, R2C-13)
    const sp = /^\/drives\/[^/]+\/items\/([^/?]+)\?\$select=id,sharepointIds$/.exec(p);
    if (method === 'GET' && sp) {
      const f = this.byId(sp[1]);
      if (!f) throw status(404);
      return { id: f.id, sharepointIds: { siteUrl: 'https://t.sharepoint.com/sites/s', listItemUniqueId: this.guidOf(f) } } as unknown as T;
    }
    const del = /^\/drives\/[^/]+\/items\/([^/]+)$/.exec(p);
    if (method === 'DELETE' && del) {
      const f = this.byId(del[1]);
      if (f) {
        delete this.files[f.key];
        this.deleted.push(f.key);
      }
      return undefined as unknown as T;
    }
    throw new Error(`예상하지 못한 호출 ${method} ${p}`);
  }
  public guidOf(f: IFile): string {
    return `00000000-0000-0000-0000-${f.id.replace(/\D/g, '').padStart(12, '0')}`;
  }
  /** SharePoint REST 호출 기록 */
  public spCalls: string[] = [];
  /** SharePoint REST: 파일 판 모두 지우기(DeleteAll)만 흉내 */
  async sp<T>(siteUrl: string, method: string, path: string): Promise<T> {
    this.spCalls.push(`${method} ${siteUrl} ${path}`);
    const m = /^web\/GetFileById\('([0-9a-f-]{36})'\)\/versions\/DeleteAll\(\)$/.exec(path);
    if (method !== 'POST' || !m) throw new Error(`예상하지 못한 SharePoint 호출 ${method} ${path}`);
    if (this.versionDeleteError) throw this.versionDeleteError;
    const f = Object.keys(this.files)
      .map((k) => this.files[k])
      .find((x) => this.guidOf(x) === m[1]);
    if (!f) throw status(404);
    for (let n = 1; n < f.ver; n++) if (this.deletedVersions.indexOf(`${f.id}/${n}.0`) < 0) this.deletedVersions.push(`${f.id}/${n}.0`);
    return undefined as unknown as T;
  }
  async replaceContent(_d: string, itemId: string, data: ArrayBuffer, ifMatch?: string): Promise<IDriveItem> {
    this.hook();
    const f = this.byId(itemId);
    if (!f) throw status(404);
    if (ifMatch && ifMatch !== this.meta(f).eTag) throw status(412, 'precondition');
    this.put(f.key, dec(data));
    this.writes.push(f.key);
    if (this.lostResponse) {
      this.lostResponse = false;
      throw status(412, 'precondition');
    }
    return this.meta(f);
  }
  async uploadIn(_d: string, folderId: string, rel: string, data: ArrayBuffer, conflict: string): Promise<IDriveItem> {
    this.hook();
    const key = `${folderId}/${rel}`;
    if (this.files[key] && conflict === 'fail') throw status(409, 'nameAlreadyExists');
    this.writes.push(key);
    return this.meta(this.put(key, dec(data)));
  }
  async upload(_d: string, p: string, data: ArrayBuffer, conflict: string): Promise<IDriveItem> {
    this.hook();
    const key = `root/${p}`;
    if (this.files[key] && conflict === 'fail') throw status(409, 'nameAlreadyExists');
    this.writes.push(key);
    return this.meta(this.put(key, dec(data)));
  }
  async uploadAt(_d: string, folderId: string, rel: string, data: ArrayBuffer): Promise<IDriveItem> {
    const key = `${folderId}/${rel}`;
    this.writes.push(key);
    return this.meta(this.put(key, dec(data)));
  }
  async downloadAt(_d: string, folderId: string, rel: string): Promise<ArrayBuffer> {
    if (this.readError) throw this.readError;
    const f = this.files[`${folderId}/${rel}`];
    if (!f) throw status(404);
    return enc(f.text);
  }
  async myDriveId(): Promise<string> {
    if (this.myDriveError) throw this.myDriveError;
    return 'MYDRIVE';
  }
}
const asGraph = (d: FakeDrive): Graph => d as unknown as Graph;
const LOC = { driveId: 'D', folderId: 'F' };

describe('E-3 판(eTag)을 보고 쓰기', () => {
  it('E3-01 없는 파일은 값·판 모두 없음, 있는 파일은 값과 판', async () => {
    const d = new FakeDrive();
    expect(await readJsonTagged(asGraph(d), LOC, 'a.json')).toEqual({ value: undefined, tag: undefined });
    d.put('F/a.json', '{"n":1}');
    const r = await readJsonTagged<{ n: number }>(asGraph(d), LOC, 'a.json');
    expect(r.value).toEqual({ n: 1 });
    expect(r.tag && r.tag.eTag).toBe('"{I1},1"');
  });
  it('E3-02 같은 판이면 쓰고 새 판을 돌려준다', async () => {
    const d = new FakeDrive();
    d.put('F/a.json', '{"n":1}');
    const r = await readJsonTagged(asGraph(d), LOC, 'a.json');
    const t = await writeJsonIf(asGraph(d), LOC, 'a.json', { n: 2 }, r.tag);
    expect(JSON.parse(d.text('F/a.json') || '')).toEqual({ n: 2 });
    expect(t.eTag).toBe('"{I1},2"');
    // 새 판으로 한 번 더 쓸 수 있다
    await writeJsonIf(asGraph(d), LOC, 'a.json', { n: 3 }, t);
    expect(JSON.parse(d.text('F/a.json') || '')).toEqual({ n: 3 });
  });
  it('E3-03 그사이 누가 저장했으면(412) StoreConflictError, 앞 사람 내용은 그대로', async () => {
    const d = new FakeDrive();
    d.put('F/a.json', '{"n":1}');
    const r = await readJsonTagged(asGraph(d), LOC, 'a.json');
    d.put('F/a.json', '{"n":"남의 저장"}');
    let err: unknown;
    try {
      await writeJsonIf(asGraph(d), LOC, 'a.json', { n: 2 }, r.tag);
    } catch (e) {
      err = e;
    }
    expect(err).toBeInstanceOf(StoreConflictError);
    expect(isStoreConflict(err)).toBe(true);
    expect((err as StoreConflictError).status).toBe(412);
    expect((err as Error).message).toMatch(/다른 분이 먼저 저장/);
    expect(JSON.parse(d.text('F/a.json') || '')).toEqual({ n: '남의 저장' });
  });
  it('E3-04 없던 파일인데 그사이 누가 만들었으면(409) 충돌', async () => {
    const d = new FakeDrive();
    const r = await readJsonTagged(asGraph(d), LOC, 'a.json');
    d.put('F/a.json', '{"n":"먼저"}');
    await expect(writeJsonIf(asGraph(d), LOC, 'a.json', { n: 2 }, r.tag)).rejects.toBeInstanceOf(StoreConflictError);
    expect(d.text('F/a.json')).toBe('{"n":"먼저"}');
  });
  it('E3-05 그사이 지워졌으면(404) 충돌(지운 것을 모르고 되살리지 않음)', async () => {
    const d = new FakeDrive();
    d.put('F/a.json', '{"n":1}');
    const r = await readJsonTagged(asGraph(d), LOC, 'a.json');
    delete d.files['F/a.json'];
    await expect(writeJsonIf(asGraph(d), LOC, 'a.json', { n: 2 }, r.tag)).rejects.toBeInstanceOf(StoreConflictError);
  });
  it('E3-06 응답만 끊겨 다시 보낸 내 저장이 412로 보여도 내용이 내 것이면 성공', async () => {
    const d = new FakeDrive();
    d.put('F/a.json', '{"n":1}');
    const r = await readJsonTagged(asGraph(d), LOC, 'a.json');
    d.lostResponse = true;
    const t = await writeJsonIf(asGraph(d), LOC, 'a.json', { n: 2 }, r.tag);
    expect(t.eTag).toBe('"{I1},2"');
  });
  it('E3-07 다른 오류(403 등)는 충돌로 바꾸지 않고 그대로', async () => {
    const d = new FakeDrive();
    d.put('F/a.json', '{"n":1}');
    const r = await readJsonTagged(asGraph(d), LOC, 'a.json');
    d.beforeWrite = (): void => {
      throw status(403, 'denied');
    };
    await expect(writeJsonIf(asGraph(d), LOC, 'a.json', { n: 2 }, r.tag)).rejects.toMatchObject({ status: 403 });
  });
  it('E3-08 updateJson: 그사이 다른 사람이 저장하면 다시 읽어 다시 적용(두 변경 모두 남음)', async () => {
    const d = new FakeDrive();
    d.put('F/list.json', '{"items":["a"]}');
    d.beforeWrite = (): void => {
      d.put('F/list.json', '{"items":["a","남"]}');
    };
    const calls: string[][] = [];
    const out = await updateJson<{ items: string[] }>(asGraph(d), LOC, 'list.json', (cur) => {
      calls.push((cur && cur.items) || []);
      return { items: ((cur && cur.items) || []).concat('나') };
    });
    expect(calls).toEqual([['a'], ['a', '남']]);
    expect(out).toEqual({ items: ['a', '남', '나'] });
    expect(JSON.parse(d.text('F/list.json') || '')).toEqual({ items: ['a', '남', '나'] });
  });
  it('E3-09 updateJson: 계속 충돌하면 정한 횟수 뒤 StoreConflictError', async () => {
    const d = new FakeDrive();
    d.put('F/list.json', '{"n":0}');
    let n = 0;
    const g = asGraph(d);
    const orig = d.replaceContent.bind(d);
    d.replaceContent = async (dr: string, id: string, data: ArrayBuffer, m?: string): Promise<IDriveItem> => {
      n++;
      d.put('F/list.json', `{"n":${100 + n}}`);
      return orig(dr, id, data, m);
    };
    await expect(updateJson<{ n: number }>(g, LOC, 'list.json', () => ({ n: 1 }), 3)).rejects.toBeInstanceOf(StoreConflictError);
    expect(n).toBe(3);
  });
  it('E3-10 updateJson: mutate가 undefined면 쓰지 않는다', async () => {
    const d = new FakeDrive();
    d.put('F/a.json', '{"n":1}');
    const out = await updateJson<{ n: number }>(asGraph(d), LOC, 'a.json', () => undefined);
    expect(out).toEqual({ n: 1 });
    expect(d.writes).toEqual([]);
  });
  it('E3-11 updateJson: 없는 파일은 만든다', async () => {
    const d = new FakeDrive();
    await updateJson<{ n: number }>(asGraph(d), LOC, 'new/a.json', (cur) => ({ n: cur ? cur.n + 1 : 1 }));
    expect(JSON.parse(d.text('F/new/a.json') || '')).toEqual({ n: 1 });
  });
  it('E3-12 폴더 id 없이 경로로 정한 위치도 같은 규칙', async () => {
    const d = new FakeDrive();
    const ploc = { driveId: 'D', path: '앱 설정' };
    await updateJson<{ n: number }>(asGraph(d), ploc, 'a.json', () => ({ n: 1 }));
    expect(d.text('root/앱 설정/a.json')).toBeDefined();
    const r = await readJsonTagged(asGraph(d), ploc, 'a.json');
    d.put('root/앱 설정/a.json', '{"n":9}');
    await expect(writeJsonIf(asGraph(d), ploc, 'a.json', { n: 2 }, r.tag)).rejects.toBeInstanceOf(StoreConflictError);
  });
  it('E3-13 옛 writeJson(판 없이 덮어쓰기)·readJson은 그대로 동작', async () => {
    const d = new FakeDrive();
    await writeJson(asGraph(d), LOC, 'a.json', { n: 1 });
    expect(await readJson(asGraph(d), LOC, 'a.json')).toEqual({ n: 1 });
    expect(d.writes).toEqual(['F/a.json']);
    // 판을 주면 판을 본다
    const r = await readJsonTagged(asGraph(d), LOC, 'a.json');
    d.put('F/a.json', '{"n":5}');
    await expect(writeJson(asGraph(d), LOC, 'a.json', { n: 2 }, { tag: r.tag })).rejects.toBeInstanceOf(StoreConflictError);
  });
  it('E3-14 빈 파일은 값 없음이지만 판은 있다(그사이 생긴 것과 구별)', async () => {
    const d = new FakeDrive();
    d.put('F/a.json', '  ');
    const r = await readJsonTagged(asGraph(d), LOC, 'a.json');
    expect(r.value).toBeUndefined();
    expect(r.tag).toBeDefined();
    await writeJsonIf(asGraph(d), LOC, 'a.json', { n: 1 }, r.tag);
    expect(JSON.parse(d.text('F/a.json') || '')).toEqual({ n: 1 });
  });
});

// ---------------------------------------------------------------- 주간 계획

const SETTINGS = {} as unknown as IAppSettings;
const DATA = { settingsLoc: LOC, settings: SETTINGS };
const MON = '2026-12-14';
const E = { html: '', text: '' };
const entryOf = (text: string, by: string): IWpEntry => ({
  v: 1,
  monday: MON,
  deptId: 'd1',
  deptName: '교무부',
  days: [{ html: `<p>${text}</p>`, text }, E, E, E, E],
  note: E,
  by,
  at: '2026-12-14T00:00:00.000Z'
});

describe('W-1 주간 계획 같은 부서 동시 저장', () => {
  it('W1-01 둘이 같이 열어 고치면 나중 저장은 충돌로 멈추고 앞 사람 내용이 남는다', async () => {
    const d = new FakeDrive();
    const a = await readEntryTagged(asGraph(d), DATA, MON, 'd1');
    const b = await readEntryTagged(asGraph(d), DATA, MON, 'd1');
    expect(a.entry).toBeUndefined();
    await saveEntryIf(asGraph(d), LOC, entryOf('부장 내용', '가'), a.tag);
    await expect(saveEntryIf(asGraph(d), LOC, entryOf('담당자 내용', '나'), b.tag)).rejects.toBeInstanceOf(StoreConflictError);
    const now = await readEntryTagged(asGraph(d), DATA, MON, 'd1');
    expect(now.entry && now.entry.days[0].html).toContain('부장 내용');
    expect(now.entry && now.entry.by).toBe('가');
  });
  it('W1-02 다시 불러온 판으로는 저장된다', async () => {
    const d = new FakeDrive();
    const a = await readEntryTagged(asGraph(d), DATA, MON, 'd1');
    const t1 = await saveEntryIf(asGraph(d), LOC, entryOf('첫 저장', '가'), a.tag);
    // 같은 화면에서 이어서 저장(돌려받은 판)
    const t2 = await saveEntryIf(asGraph(d), LOC, entryOf('둘째 저장', '가'), t1);
    const b = await readEntryTagged(asGraph(d), DATA, MON, 'd1');
    expect(b.tag).toEqual(t2);
    await saveEntryIf(asGraph(d), LOC, entryOf('다시 읽고 저장', '나'), b.tag);
    const now = await readEntryTagged(asGraph(d), DATA, MON, 'd1');
    expect(now.entry && now.entry.days[0].html).toContain('다시 읽고 저장');
  });
});

describe('W-2 부서 칸을 못 읽으면 저장 막기', () => {
  it('W2-01 읽기 실패는 예외로 알린다(빈 칸으로 보지 않음)', async () => {
    const d = new FakeDrive();
    d.readError = status(503, 'busy');
    await expect(readEntryTagged(asGraph(d), DATA, MON, 'd1')).rejects.toMatchObject({ status: 503 });
  });
  it('W2-02 판 장부: 읽는 중·읽지 못한 칸은 판을 모름(known=false)이라 화면이 저장하지 않는다', () => {
    const book = new WpTagBook();
    expect(book.get(MON, 'd1')).toEqual({ known: false, tag: undefined });
    // 읽었는데 아직 아무도 안 쓴 칸: 판은 없지만 안다(새로 만들기만 허용)
    book.set(MON, 'd1', undefined);
    expect(book.get(MON, 'd1')).toEqual({ known: true, tag: undefined });
    // 다시 읽기 시작: 잊는다
    book.forget(MON, 'd1');
    expect(book.get(MON, 'd1').known).toBe(false);
  });
});

describe('R1C-5 주간 계획 판은 부서·주마다 따로', () => {
  it('R1C5-01 부서를 바꿔도 앞 부서의 판으로 다른 부서 파일을 저장하지 않는다', async () => {
    const d = new FakeDrive();
    const book = new WpTagBook();
    // 교무부를 읽고 저장해 판을 받은 뒤, 연구부를 읽었다
    const a = await readEntryTagged(asGraph(d), DATA, MON, 'd1');
    book.set(MON, 'd1', a.tag);
    book.set(MON, 'd1', await saveEntryIf(asGraph(d), LOC, entryOf('교무', '가'), book.get(MON, 'd1').tag));
    d.put(`F/${WP_FOLDER}/${MON}/d2.json`, JSON.stringify({ ...entryOf('연구 원래', '나'), deptId: 'd2' }));
    const b = await readEntryTagged(asGraph(d), DATA, MON, 'd2');
    book.set(MON, 'd2', b.tag);
    // 연구부 저장은 연구부의 판으로(교무부 판이 섞이지 않음)
    expect(book.get(MON, 'd2').tag).toEqual(b.tag);
    expect(book.get(MON, 'd1').tag).not.toEqual(b.tag);
    const next = await saveEntryIf(asGraph(d), LOC, { ...entryOf('연구 고침', '나'), deptId: 'd2' }, book.get(MON, 'd2').tag);
    book.set(MON, 'd2', next);
    // 교무부 판은 그대로 쓸 수 있다
    await saveEntryIf(asGraph(d), LOC, entryOf('교무 둘째', '가'), book.get(MON, 'd1').tag);
    expect(d.text(`F/${WP_FOLDER}/${MON}/d1.json`)).toContain('교무 둘째');
    expect(d.text(`F/${WP_FOLDER}/${MON}/d2.json`)).toContain('연구 고침');
  });
  it('R1C5-02 다른 주의 판도 따로', () => {
    const book = new WpTagBook();
    book.set(MON, 'd1', { itemId: 'A', eTag: '1' });
    book.set('2026-12-21', 'd1', { itemId: 'B', eTag: '2' });
    expect(book.get(MON, 'd1').tag).toEqual({ itemId: 'A', eTag: '1' });
    expect(book.get('2026-12-21', 'd1').tag).toEqual({ itemId: 'B', eTag: '2' });
    expect(book.get(MON, 'd2').known).toBe(false);
  });
});

describe('R1C-11 판(eTag)이 없는 파일', () => {
  it('R1C11-01 판이 없으면 내용 지문(sum)을 두고, 그사이 바뀌었으면 충돌로 멈춘다(덮어쓰지 않음)', async () => {
    const d = new FakeDrive();
    d.noETag = true;
    d.put('F/a.json', '{"n":1}');
    const r = await readJsonTagged(asGraph(d), LOC, 'a.json');
    expect(r.tag && r.tag.eTag).toBe('');
    expect(r.tag && r.tag.sum).toBe(jsonSum({ n: 1 }));
    d.put('F/a.json', '{"n":"남의 저장"}');
    await expect(writeJsonIf(asGraph(d), LOC, 'a.json', { n: 2 }, r.tag)).rejects.toBeInstanceOf(StoreConflictError);
    expect(JSON.parse(d.text('F/a.json') || '')).toEqual({ n: '남의 저장' });
  });
  it('R1C11-02 판이 없어도 내용이 그대로면 쓴다', async () => {
    const d = new FakeDrive();
    d.noETag = true;
    d.put('F/a.json', '{"n":1}');
    const r = await readJsonTagged(asGraph(d), LOC, 'a.json');
    await writeJsonIf(asGraph(d), LOC, 'a.json', { n: 2 }, r.tag);
    expect(JSON.parse(d.text('F/a.json') || '')).toEqual({ n: 2 });
  });
  it('R1C11-03 지문(sum)도 없는 빈 판은 충돌로 본다(보호를 조용히 끄지 않음)', async () => {
    const d = new FakeDrive();
    d.put('F/a.json', '{"n":1}');
    const r = await readJsonTagged(asGraph(d), LOC, 'a.json');
    const bare = { itemId: (r.tag && r.tag.itemId) || '', eTag: '' };
    await expect(writeJsonIf(asGraph(d), LOC, 'a.json', { n: 2 }, bare)).rejects.toBeInstanceOf(StoreConflictError);
    expect(JSON.parse(d.text('F/a.json') || '')).toEqual({ n: 1 });
  });
  it('R1C11-04 jsonSum은 내용이 다르면 다르다', () => {
    expect(jsonSum({ a: 1 })).toBe(jsonSum({ a: 1 }));
    expect(jsonSum({ a: 1 })).not.toBe(jsonSum({ a: 2 }));
  });
});

describe('R1F-6 파일의 지난 판 지우기', () => {
  it('R1F6-01 지금 판만 남기고 지운다(done), 지울 판이 없으면 none, 파일이 없어도 none', async () => {
    const d = new FakeDrive();
    expect(await deleteOldVersions(asGraph(d), LOC, 'u.json')).toBe('none');
    const f = d.put('F/u.json', '{"n":1}');
    expect(await deleteOldVersions(asGraph(d), LOC, 'u.json')).toBe('none');
    d.put('F/u.json', '{"n":2}');
    d.put('F/u.json', '{"n":3}');
    expect(await deleteOldVersions(asGraph(d), LOC, 'u.json')).toBe('done');
    expect(d.deletedVersions.sort()).toEqual([`${f.id}/1.0`, `${f.id}/2.0`]);
    expect(await deleteOldVersions(asGraph(d), LOC, 'u.json')).toBe('none');
  });
  it('R1F6-02 지울 수 없으면 manual(관리자 안내)', async () => {
    const d = new FakeDrive();
    d.put('F/u.json', '{"n":1}');
    d.put('F/u.json', '{"n":2}');
    d.versionDeleteError = status(403, 'denied');
    expect(await deleteOldVersions(asGraph(d), LOC, 'u.json')).toBe('manual');
  });
  it('R2C13-01 Graph에 없는 판 DELETE는 쓰지 않고 SharePoint REST DeleteAll을 동의 창 없이 부른다', async () => {
    const d = new FakeDrive();
    const f = d.put('F/u.json', '{"n":1}');
    d.put('F/u.json', '{"n":2}');
    const spy = jest.spyOn(d, 'sp');
    const calls: string[] = [];
    const call0 = d.call.bind(d);
    d.call = (async (m: string, p: string) => {
      calls.push(`${m} ${p}`);
      return call0(m, p);
    }) as typeof d.call;
    expect(await deleteOldVersions(asGraph(d), LOC, 'u.json')).toBe('done');
    expect(calls.filter((c) => c.indexOf('DELETE') === 0)).toEqual([]);
    expect(spy).toHaveBeenCalledWith('https://t.sharepoint.com/sites/s', 'POST', `web/GetFileById('${d.guidOf(f)}')/versions/DeleteAll()`, undefined, undefined, true);
  });
  it('R2C13-02 SharePoint 고유 번호가 없으면(개인 OneDrive 등) 부르지 않고 manual', async () => {
    const d = new FakeDrive();
    d.put('F/u.json', '{"n":1}');
    d.put('F/u.json', '{"n":2}');
    d.guidOf = (): string => 'not-a-guid';
    expect(await deleteOldVersions(asGraph(d), LOC, 'u.json')).toBe('manual');
    expect(d.spCalls).toEqual([]);
  });
});

// ---------------------------------------------------------------- 저장한 메시지

const msg = (id: string, savedAt: string, text: string = '개인 대화'): ISavedMsg => ({
  chatId: 'c1',
  msgId: id,
  withId: 'u2',
  withName: '상대',
  fromName: '상대',
  at: savedAt,
  text,
  savedAt
});
const PRIVATE_KEY = `root/${SAVED_DIR}/${SAVED_NAME}`;
const OLD_KEY = `APPROOT/${OLD_APPROOT_REL}`;

describe('M-3 저장한 메시지를 본인 OneDrive의 정해진 폴더에', () => {
  it('M3-01 처음 열 때 옛 공용 목록을 본인 폴더로 옮긴다(migrated=true)', async () => {
    const d = new FakeDrive();
    const s = new SavedMsgStore(asGraph(d));
    const r = await s.load([msg('m1', '2026-12-01'), msg('m2', '2026-12-02')]);
    expect(r.migrated).toBe(true);
    expect(r.items.map((x) => x.msgId)).toEqual(['m2', 'm1']);
    expect(savedItems(JSON.parse(d.text(PRIVATE_KEY) || '')).length).toBe(2);
    // 공용 설정 폴더(F)에는 아무것도 쓰지 않았다
    expect(d.writes.every((k) => k === PRIVATE_KEY)).toBe(true);
  });
  it('M3-02 옛 목록이 없으면 읽기만(파일도 만들지 않음)', async () => {
    const d = new FakeDrive();
    const r = await new SavedMsgStore(asGraph(d)).load(undefined);
    expect(r).toEqual({ items: [], migrated: false });
    expect(d.writes).toEqual([]);
  });
  it('M3-03 다시 옮겨도(공용 쪽 지우기가 실패했던 경우) 겹치지 않는다', async () => {
    const d = new FakeDrive();
    const s = new SavedMsgStore(asGraph(d));
    await s.load([msg('m1', '2026-12-01')]);
    const r = await s.load([msg('m1', '2026-12-01')]);
    expect(r.items.length).toBe(1);
  });
  it('M3-04 다른 기기가 그사이 저장해도 둘 다 남는다', async () => {
    const d = new FakeDrive();
    const s = new SavedMsgStore(asGraph(d));
    await s.update((l) => addSaved(l, msg('m1', '2026-12-01')));
    d.beforeWrite = (): void => {
      const cur = savedItems(JSON.parse(d.text(PRIVATE_KEY) || '{}'));
      d.put(PRIVATE_KEY, JSON.stringify({ v: 1, items: addSaved(cur, msg('폰', '2026-12-03')) }));
    };
    const list = await s.update((l) => addSaved(l, msg('m2', '2026-12-02')));
    expect(list.map((x) => x.msgId).sort()).toEqual(['m1', 'm2', '폰']);
  });
  it('M3-05 본인 폴더를 못 쓰면 실패를 알리고 공용 폴더로 돌아가지 않는다', async () => {
    const d = new FakeDrive();
    d.myDriveError = status(403, 'denied');
    const s = new SavedMsgStore(asGraph(d));
    await expect(s.load([msg('m1', '2026-12-01')])).rejects.toMatchObject({ status: 403 });
    await expect(s.update((l) => addSaved(l, msg('m2', '2026-12-02')))).rejects.toMatchObject({ status: 403 });
    expect(d.writes).toEqual([]);
    // 다음에는 다시 찾는다
    d.myDriveError = undefined;
    await s.update((l) => addSaved(l, msg('m2', '2026-12-02')));
    expect(d.writes).toEqual([PRIVATE_KEY]);
  });
  it('M3-06 addSaved·removeSaved·mergeSaved', () => {
    const a = msg('a', '2026-12-01');
    const b = msg('b', '2026-12-02');
    expect(addSaved([a, b], b).map((x) => x.msgId)).toEqual(['b', 'a']);
    expect(addSaved([a], b, 1).map((x) => x.msgId)).toEqual(['b']);
    expect(removeSaved([a, b], 'c1', 'a').map((x) => x.msgId)).toEqual(['b']);
    expect(mergeSaved([a], [b, a, { bad: 1 } as unknown as ISavedMsg]).map((x) => x.msgId)).toEqual(['b', 'a']);
    expect(savedItems({ items: [a, null, 3] })).toEqual([a]);
    expect(savedItems(undefined)).toEqual([]);
  });
  it('M3-08 앱을 열 때 옛 목록을 옮기고 공용 사용자 설정 파일에서 지운다(옮기지 못하면 남겨 둔다)', async () => {
    type StoreMod = typeof import('./store');
    type SavedMod = typeof import('./savedMsgs');
    let st: StoreMod | undefined;
    let sv: SavedMod | undefined;
    jest.isolateModules(() => {
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      st = require('./store') as StoreMod;
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      sv = require('./savedMsgs') as SavedMod;
    });
    const store = st as StoreMod;
    const saved = sv as SavedMod;
    const d = new FakeDrive();
    const userKey = `F/${store.userFileName('a@b.kr')}`;
    d.put(userKey, JSON.stringify({ help: true, savedMsgs: [msg('m1', '2026-12-01', '비밀 대화')] }));
    await store.initUserData(asGraph(d), LOC, 'a@b.kr');
    // 본인 폴더를 못 쓰면 공용 쪽을 지우지 않는다(잃지 않게)
    d.myDriveError = status(500, 'down');
    await expect(saved.migrateLegacySaved(asGraph(d))).rejects.toMatchObject({ status: 500 });
    await store.flushUserData();
    expect(d.text(userKey)).toContain('비밀 대화');
    d.myDriveError = undefined;
    expect(await saved.migrateLegacySaved(asGraph(d))).toBe(true);
    await new Promise((resolve) => setTimeout(resolve, 900));
    await store.flushUserData();
    expect(d.text(userKey)).not.toContain('비밀 대화');
    expect(JSON.parse(d.text(userKey) || '{}').help).toBe(true);
    expect(d.text(PRIVATE_KEY)).toContain('비밀 대화');
    // 옛 내용이 남은 공용 파일의 지난 판도 지웠다(R1F-6)
    expect(d.deletedVersions.length).toBeGreaterThan(0);
    expect(saved.legacyCleanResult()).toBe('done');
    // 이제 옮길 것이 없으면 아무것도 부르지 않는다
    const before = d.writes.length;
    expect(await saved.migrateLegacySaved(asGraph(d))).toBe(false);
    expect(d.writes.length).toBe(before);
  });
  it('M3-07 공용 사용자 설정의 옛 목록은 빼기만 하고(새로 넣지 않음), 모두 지우기도 된다(R1F-8)', async () => {
    type StoreMod = typeof import('./store');
    type SavedMod = typeof import('./savedMsgs');
    let st: StoreMod | undefined;
    let sv: SavedMod | undefined;
    jest.isolateModules(() => {
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      st = require('./store') as StoreMod;
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      sv = require('./savedMsgs') as SavedMod;
    });
    const store = st as StoreMod;
    const saved = sv as SavedMod;
    const d = new FakeDrive();
    const userKey = `F/${store.userFileName('c@d.kr')}`;
    d.put(userKey, JSON.stringify({ savedMsgs: [msg('m1', '2026-12-01', '첫 대화'), msg('m2', '2026-12-02', '둘째 대화')] }));
    await store.initUserData(asGraph(d), LOC, 'c@d.kr');
    expect(saved.legacySaved().map((x) => x.msgId)).toEqual(['m1', 'm2']);
    // 새로 저장하려 해도 공용 쪽에는 넣지 않는다
    expect(saved.trimLegacySaved((l) => addSaved(l, msg('m3', '2026-12-03')))).toBe(false);
    // 저장 취소는 공용 쪽에서도 빠진다(OneDrive가 없는 분도)
    expect(saved.trimLegacySaved((l) => removeSaved(l, 'c1', 'm1'))).toBe(true);
    expect(saved.legacySaved().map((x) => x.msgId)).toEqual(['m2']);
    // 하나가 남아 있는 동안은 지난 판을 지워도 소용없어 하지 않는다
    expect(await saved.cleanLegacyVersions(asGraph(d))).toBeUndefined();
    expect(d.text(userKey)).not.toContain('첫 대화');
    // 모두 지우기 → 저장된 뒤 지난 판도 지운다
    expect(saved.clearLegacySaved()).toBe(true);
    expect(saved.clearLegacySaved()).toBe(false);
    expect(await saved.cleanLegacyVersions(asGraph(d))).toBe('done');
    expect(d.text(userKey)).not.toContain('둘째 대화');
    // 표시를 지웠으니 다음에는 아무것도 하지 않는다
    expect(await saved.cleanLegacyVersions(asGraph(d))).toBeUndefined();
  });
  it('M3-09 지난 판을 지울 수 없으면 manual(관리자 안내)이고 다음에 다시 해 본다', async () => {
    type StoreMod = typeof import('./store');
    type SavedMod = typeof import('./savedMsgs');
    let st: StoreMod | undefined;
    let sv: SavedMod | undefined;
    jest.isolateModules(() => {
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      st = require('./store') as StoreMod;
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      sv = require('./savedMsgs') as SavedMod;
    });
    const store = st as StoreMod;
    const saved = sv as SavedMod;
    const d = new FakeDrive();
    const userKey = `F/${store.userFileName('e@f.kr')}`;
    d.put(userKey, JSON.stringify({ savedMsgs: [msg('m1', '2026-12-01')] }));
    await store.initUserData(asGraph(d), LOC, 'e@f.kr');
    d.versionDeleteError = status(403, 'denied');
    expect(await saved.migrateLegacySaved(asGraph(d))).toBe(true);
    expect(saved.legacyCleanResult()).toBe('manual');
    // 못 지운 뒤 7일 안에는 앱을 열 때마다 다시 해 보지 않는다(관리자 안내는 그대로, R2C-13)
    d.versionDeleteError = undefined;
    const calls = d.spCalls.length;
    expect(await saved.migrateLegacySaved(asGraph(d))).toBe(false);
    expect(saved.legacyCleanResult()).toBe('manual');
    expect(d.spCalls.length).toBe(calls);
    // 7일이 지나면 다시 해 본다
    store.userSet('savedVersionsTriedAt', new Date(Date.now() - 8 * 86400000).toISOString());
    expect(await saved.migrateLegacySaved(asGraph(d))).toBe(false);
    expect(saved.legacyCleanResult()).toBe('done');
  });
  it('R4F-7 관리자가 일괄로 지난 판을 지운 뒤 평소처럼 저장해 새 판이 생겨도 선생님 안내가 사라진다', async () => {
    type StoreMod = typeof import('./store');
    type SavedMod = typeof import('./savedMsgs');
    let st: StoreMod | undefined;
    let sv: SavedMod | undefined;
    jest.isolateModules(() => {
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      st = require('./store') as StoreMod;
      // eslint-disable-next-line @typescript-eslint/no-require-imports
      sv = require('./savedMsgs') as SavedMod;
    });
    const store = st as StoreMod;
    const saved = sv as SavedMod;
    const d = new FakeDrive();
    const userKey = `F/${store.userFileName('g@h.kr')}`;
    d.put(userKey, JSON.stringify({ savedMsgs: [msg('m1', '2026-12-01', '옛 대화')] }));
    await store.initUserData(asGraph(d), LOC, 'g@h.kr');
    d.versionDeleteError = status(403, 'denied');
    expect(await saved.migrateLegacySaved(asGraph(d))).toBe(true);
    expect(saved.legacyCleanResult()).toBe('manual');
    // 7일 안: 아직 옛 판이 있으면 안내 그대로
    expect(await saved.migrateLegacySaved(asGraph(d))).toBe(false);
    expect(saved.legacyCleanResult()).toBe('manual');
    // 관리자가 일괄 정리(지금 판만 남김) → 선생님이 평소처럼 설정을 두 번 저장해 새 판이 생김
    const f = d.files[userKey];
    for (let n = 1; n < f.ver; n++) d.deletedVersions.push(`${f.id}/${n}.0`);
    store.userSet('help', true);
    await store.flushUserData();
    store.userSet('help', false);
    await store.flushUserData();
    expect(await saved.migrateLegacySaved(asGraph(d))).toBe(false);
    expect(saved.legacyCleanResult()).toBe('none');
    expect(store.userGet('savedVersionsLeft')).toBeUndefined();
    expect(store.userGet('savedVersionsCut')).toBeUndefined();
  });
  it('M3-10 OneDrive가 없는 분은 NoOneDriveError(공용 폴더로 돌아가지 않음)', async () => {
    const d = new FakeDrive();
    d.myDriveError = status(404, 'ResourceNotFound');
    const s = new SavedMsgStore(asGraph(d));
    let err: unknown;
    try {
      await s.load([msg('m1', '2026-12-01')]);
    } catch (e) {
      err = e;
    }
    expect(isNoOneDrive(err)).toBe(true);
    expect((err as Error).message).toMatch(/OneDrive/);
    expect(d.writes).toEqual([]);
  });
  it('M3-11 앱 폴더(approot)에 둔 2.4.0 목록은 정해진 폴더로 옮기고 지운다(R1F-7)', async () => {
    const d = new FakeDrive();
    d.put(PRIVATE_KEY, JSON.stringify({ v: 1, items: [msg('웹', '2026-12-05')] }));
    d.put(OLD_KEY, JSON.stringify({ v: 1, items: [msg('웹파트', '2026-12-04'), msg('웹', '2026-12-05')] }));
    const list = await new SavedMsgStore(asGraph(d)).list();
    expect(list.map((x) => x.msgId)).toEqual(['웹', '웹파트']);
    expect(d.text(OLD_KEY)).toBeUndefined();
    expect(d.deleted).toEqual([OLD_KEY]);
    // 다시 열어도 옛 자리는 없으니 그대로
    const again = await new SavedMsgStore(asGraph(d)).list();
    expect(again.map((x) => x.msgId)).toEqual(['웹', '웹파트']);
  });
  it('M3-12 앱 폴더를 못 열면 이번에는 건너뛰고 지금 목록은 보인다(옛 것은 지우지 않음)', async () => {
    const d = new FakeDrive();
    d.put(PRIVATE_KEY, JSON.stringify({ v: 1, items: [msg('웹', '2026-12-05')] }));
    d.put(OLD_KEY, JSON.stringify({ v: 1, items: [msg('웹파트', '2026-12-04')] }));
    d.approotError = status(503, 'busy');
    const s = new SavedMsgStore(asGraph(d));
    expect((await s.list()).map((x) => x.msgId)).toEqual(['웹']);
    expect(d.text(OLD_KEY)).toBeDefined();
    d.approotError = undefined;
    expect((await s.list()).map((x) => x.msgId)).toEqual(['웹', '웹파트']);
  });
});
