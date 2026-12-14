/**
 * 판(eTag)을 보고 쓰기: 덮어쓰기(lost update) 막기.
 *  - E-3 store: readJsonTagged · writeJsonIf · updateJson (StoreConflictError)
 *  - W-1 주간 계획: 같은 부서를 둘이 고쳐 저장하면 나중 저장이 앞 저장을 덮지 않는다
 *  - W-2 주간 계획: 부서 칸을 못 읽으면 저장을 막는다
 *  - M-3 저장한 메시지: 공용 설정 폴더가 아닌 본인 OneDrive 앱 폴더에, 옛 목록은 옮기고 지운다
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import * as fs from 'fs';
import * as path from 'path';
import type { Graph, IDriveItem } from './graph';
import type { ISavedMsg } from './directChat';
import { isStoreConflict, readJson, readJsonTagged, StoreConflictError, updateJson, writeJson, writeJsonIf } from './store';
import { IWpEntry, readEntryTagged, saveEntryIf } from './weeklyPlan';
import { addSaved, mergeSaved, removeSaved, SAVED_REL, SavedMsgStore, savedItems } from './savedMsgs';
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
    return { id: f.id, name: f.key.split('/').pop() || '', webUrl: '', eTag: `"{${f.id}},${f.ver}"` } as IDriveItem;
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
    if (method === 'GET' && p.indexOf('/me/drive/special/approot') === 0) {
      if (this.approotError) throw this.approotError;
      return { id: 'APPROOT', parentReference: { driveId: 'MYDRIVE' } } as unknown as T;
    }
    const m = /^\/drives\/[^/]+\/items\/([^/]+)\/content$/.exec(p);
    if (method === 'GET' && m) {
      const f = this.byId(m[1]);
      if (!f) throw status(404);
      return enc(f.text) as unknown as T;
    }
    throw new Error(`예상하지 못한 호출 ${method} ${p}`);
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
  it('W2-02 화면: 읽기 실패 상태가 있고, 저장·지난주·Copilot 단추와 저장 함수가 그 상태에서 막힌다', () => {
    const src = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/WeeklyPlanView.tsx'), 'utf8');
    expect(src).toMatch(/setLoadErr\(`\$\{dept\.name\} 계획을 읽지 못해/);
    // 저장 함수 첫머리에서 막는다(밖의 '저장하고 넘어가기'도 같은 함수)
    expect(src).toMatch(/const save = async \(\): Promise<boolean> => \{\s*\/\/[^\n]*\n\s*if \(loadErr \|\| entry === null\)/);
    expect((src.match(/entry === null \|\| !!loadErr\}/g) || []).length).toBe(3);
    // 판을 보고 저장하고, 판 없이 덮어쓰는 saveEntry는 쓰지 않는다
    expect(src).toMatch(/saveEntryIf\(graph, data\.settingsLoc, e, tagRef\.current\)/);
    expect(src).not.toMatch(/\bsaveEntry\(/);
    expect(src).toMatch(/다시 읽기/);
    expect(src).toMatch(/다시 불러오기/);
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
const PRIVATE_KEY = `APPROOT/${SAVED_REL}`;

describe('M-3 저장한 메시지를 본인 OneDrive 앱 폴더에', () => {
  it('M3-01 처음 열 때 옛 공용 목록을 본인 폴더로 옮긴다(migrated=true)', async () => {
    const d = new FakeDrive();
    const s = new SavedMsgStore(asGraph(d));
    const r = await s.load([msg('m1', '2026-12-01'), msg('m2', '2026-12-02')]);
    expect(r.migrated).toBe(true);
    expect(r.items.map((x) => x.msgId)).toEqual(['m2', 'm1']);
    expect(savedItems(JSON.parse(d.text(PRIVATE_KEY) || '')).length).toBe(2);
    // 공용 설정 폴더(F)에는 아무것도 쓰지 않았다
    expect(d.writes.every((k) => k.indexOf('APPROOT/') === 0)).toBe(true);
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
    d.approotError = status(403, 'denied');
    const s = new SavedMsgStore(asGraph(d));
    await expect(s.load([msg('m1', '2026-12-01')])).rejects.toMatchObject({ status: 403 });
    await expect(s.update((l) => addSaved(l, msg('m2', '2026-12-02')))).rejects.toMatchObject({ status: 403 });
    expect(d.writes).toEqual([]);
    // 다음에는 다시 찾는다
    d.approotError = undefined;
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
    d.approotError = status(500, 'down');
    await expect(saved.migrateLegacySaved(asGraph(d))).rejects.toMatchObject({ status: 500 });
    await store.flushUserData();
    expect(d.text(userKey)).toContain('비밀 대화');
    d.approotError = undefined;
    expect(await saved.migrateLegacySaved(asGraph(d))).toBe(true);
    await new Promise((resolve) => setTimeout(resolve, 900));
    await store.flushUserData();
    expect(d.text(userKey)).not.toContain('비밀 대화');
    expect(JSON.parse(d.text(userKey) || '{}').help).toBe(true);
    expect(d.text(PRIVATE_KEY)).toContain('비밀 대화');
    // 이제 옮길 것이 없으면 아무것도 부르지 않는다
    const before = d.writes.length;
    expect(await saved.migrateLegacySaved(asGraph(d))).toBe(false);
    expect(d.writes.length).toBe(before);
  });
  it('M3-07 화면: 저장한 메시지를 공용 사용자 설정에 새로 쓰지 않는다(옮긴 뒤 지우기만)', () => {
    const src = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/DirectChatView.tsx'), 'utf8');
    const sets = src.match(/userSet\('savedMsgs',[^)]*\)/g) || [];
    expect(sets).toEqual(["userSet('savedMsgs', undefined)"]);
    expect(src).toMatch(/savedStore\s*\.update\(/);
  });
});
