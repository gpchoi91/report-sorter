/**
 * 연수증 제출: 학년도 고르기(다음 학년도 미리 등록·지난 학년도 보기)의 오류 상황 시험(Y01~).
 * 도우미(G·setup·T·ctxOf)는 trainingEdge.test.ts와 같다.
 */
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import type { IDriveItem } from './graph';
import { ITrainState, ITraining, TrainingStore, clearTrainingCache, isTarget, needsAction, newTrainingId, nextNo, okFile, remindTitle, endOutsideYear, startedBy, statusOf, subFile, yearChoices, yearKind } from './training';
import { currentSchoolYear } from './classify';
import { armReminders, manageable, registerable, writable } from '../components/TrainingParts';

(global as unknown as { TextEncoder: unknown }).TextEncoder = (global as unknown as { TextEncoder?: unknown }).TextEncoder || TE;
(global as unknown as { TextDecoder: unknown }).TextDecoder = (global as unknown as { TextDecoder?: unknown }).TextDecoder || TD;

const T = (o: Partial<ITraining> = {}): ITraining => ({
  id: 'tr1',
  year: 2026,
  deptId: 'd1',
  deptName: '연구부',
  no: 1,
  title: '교원 성인지 연수',
  required: true,
  end: '2026-12-20',
  target: 'all',
  by: '최기쁨',
  byEmail: 't077@x.kr',
  at: '2026-12-10T00:00:00Z',
  ...o
});
const S = (o: Partial<ITrainState> = {}, t?: Partial<ITraining>): ITrainState => ({ t: T(t), subs: [], oks: [], redos: [], ...o });
const err = (status: number): Error => Object.assign(new Error(String(status)), { status });

/**
 * 메모리 드라이브: 설정 폴더(경로 = id, 'settings' 밑)와 문서 라이브러리.
 * hook(op, id)이 오류를 돌려주면 그 호출이 실패한다(네트워크·429·잠김 흉내).
 */
class G {
  files: { [p: string]: { data: Uint8Array; at: string; v: number } } = {};
  dirs = new Set<string>();
  clock = 0;
  calls: string[] = [];
  hook?: (op: string, id: string) => Error | undefined;
  private stamp(): string {
    return new Date(Date.UTC(2026, 11, 10, 0, 0, this.clock++)).toISOString().replace(/\.\d{3}Z$/, 'Z');
  }
  private check(op: string, id: string): void {
    this.calls.push(`${op} ${id}`);
    const e = this.hook && this.hook(op, id);
    if (e) throw e;
  }
  private isDir(p: string): boolean {
    if (this.dirs.has(p)) return true;
    return Object.keys(this.files).some((k) => k.indexOf(p + '/') === 0);
  }
  item(p: string, folder: boolean): IDriveItem {
    const f = this.files[p];
    return {
      id: p,
      name: p.split('/').pop() as string,
      webUrl: `https://x/${p}`,
      size: f ? f.data.length : 0,
      lastModifiedDateTime: folder ? '' : f.at,
      eTag: folder ? undefined : `"v${f.v}"`,
      folder: folder ? { childCount: 0 } : undefined,
      file: folder ? undefined : { mimeType: 'x' }
    } as unknown as IDriveItem;
  }
  put(p: string, data: Uint8Array): IDriveItem {
    const old = this.files[p];
    this.files[p] = { data, at: this.stamp(), v: old ? old.v + 1 : 1 };
    return this.item(p, false);
  }
  putJson(p: string, obj: unknown): void {
    this.put(p, new TE().encode(JSON.stringify(obj)));
  }
  putText(p: string, s: string): void {
    this.put(p, new TE().encode(s));
  }
  json<X>(p: string): X {
    return JSON.parse(new TD().decode(this.files[p].data)) as X;
  }
  async childAt(_d: string, _f: string, rel: string): Promise<IDriveItem | undefined> {
    this.check('get', rel);
    if (this.files[rel]) return this.item(rel, false);
    if (this.isDir(rel)) return this.item(rel, true);
    return undefined;
  }
  async getItemByPath(_d: string, path: string): Promise<IDriveItem | undefined> {
    this.check('get', path);
    if (this.files[path]) return this.item(path, false);
    if (this.isDir(path)) return this.item(path, true);
    return undefined;
  }
  async listChildren(_d: string, id: string): Promise<IDriveItem[]> {
    this.check('list', id);
    const out: IDriveItem[] = [];
    const seen = new Set<string>();
    Object.keys(this.files).forEach((p) => {
      if (p.indexOf(id + '/') !== 0) return;
      const rest = p.slice(id.length + 1).split('/');
      if (rest.length === 1) out.push(this.item(p, false));
      else if (!seen.has(rest[0])) {
        seen.add(rest[0]);
        out.push(this.item(id + '/' + rest[0], true));
      }
    });
    return out;
  }
  async downloadItem(it: IDriveItem): Promise<ArrayBuffer> {
    this.check('read', it.id);
    const b = this.files[it.id].data;
    const ab = new ArrayBuffer(b.length);
    new Uint8Array(ab).set(b);
    return ab;
  }
  async uploadAt(_d: string, _f: string, rel: string, data: ArrayBuffer): Promise<IDriveItem> {
    this.check('write', rel);
    return this.put(rel, new Uint8Array(data));
  }
  async uploadIn(_d: string, folderId: string, rel: string, data: ArrayBuffer, conflict: string = 'rename'): Promise<IDriveItem> {
    const p = folderId === 'settings' ? rel : `${folderId}/${rel}`;
    this.check('upload', p);
    if (conflict === 'fail' && this.files[p]) throw err(409);
    return this.put(p, new Uint8Array(data));
  }
  async ensureFolder(_d: string, path: string): Promise<IDriveItem> {
    this.check('mkdir', path);
    this.dirs.add(path);
    return this.item(path, true);
  }
  async call<R>(method: string, path: string, body?: unknown, headers?: { [k: string]: string }): Promise<R> {
    const id = decodeURIComponent(path.split('/items/')[1] || '')
      .split('?')[0]
      .split('/content')[0];
    this.check(method.toLowerCase(), id);
    if (method === 'DELETE') {
      if (!this.files[id] && !this.isDir(id)) throw err(404);
      Object.keys(this.files).forEach((p) => {
        if (p === id || p.indexOf(id + '/') === 0) delete this.files[p];
      });
      this.dirs.delete(id);
      return undefined as unknown as R;
    }
    if (method === 'GET') {
      if (this.files[id]) return this.item(id, false) as unknown as R;
      if (this.isDir(id)) return this.item(id, true) as unknown as R;
      throw err(404);
    }
    if (method === 'PUT') {
      const cur = this.files[id];
      if (headers && headers['If-Match'] && (!cur || `"v${cur.v}"` !== headers['If-Match'])) throw err(412);
      return this.put(id, new Uint8Array(body as ArrayBuffer)) as unknown as R;
    }
    if (method === 'PATCH') {
      const name = (body as { name: string }).name;
      if (this.isDir(id)) return { ...this.item(id, true), name, webUrl: `https://x/renamed/${name}` } as unknown as R;
      if (!this.files[id]) throw err(404);
      const to = id.replace(/[^/]+$/, name);
      this.files[to] = this.files[id];
      if (to !== id) delete this.files[id];
      return this.item(to, false) as unknown as R;
    }
    return undefined as unknown as R;
  }
}

const buf = (s: string): ArrayBuffer => {
  const b = new TE().encode(s);
  const ab = new ArrayBuffer(b.length);
  new Uint8Array(ab).set(b);
  return ab;
};

const setup = (): { g: G; store: TrainingStore } => {
  clearTrainingCache();
  const g = new G();
  return { g, store: new TrainingStore(g as unknown as never, { driveId: 'drv', folderId: 'settings' }, 'cert') };
};
const DIR = '연수/2026학년도/tr1';
const ME = { name: '최기쁨', email: 'a@x.kr', label: '최기쁨' };
const certNames = (g: G, folder: string): string[] =>
  Object.keys(g.files)
    .filter((p) => p.indexOf(folder + '/') === 0)
    .map((p) => p.slice(folder.length + 1))
    .sort();

/** 화면 묶음(ICtx) 흉내 */
interface IRem {
  added: { email: string; date: string }[];
  have: { email: string; notifyDate: string; sent: boolean; trainingId: string; id: string }[];
  failOn?: string;
}
const ctxOf = (o: { teachers?: { id: string; name: string; email: string; dept?: string; upn?: string }[]; me?: string; today?: string; year?: number; rem?: IRem } = {}): never => {
  const rem: IRem = o.rem || { added: [], have: [] };
  return {
    teachers: o.teachers,
    myEmail: o.me || 'me@x.kr',
    myName: '나',
    appName: '앱',
    today: o.today || '2026-12-10',
    year: o.year || currentSchoolYear(),
    link: () => undefined,
    reminders: {
      itemsOn: async () => rem.have,
      add: async (x: { email: string; date: string }) => {
        if (rem.failOn && x.email === rem.failOn) throw err(500);
        rem.added.push({ email: x.email, date: x.date });
      }
    }
  } as unknown as never;
};

/** 시스템 시각만 바꾼다(타이머·Promise는 그대로) */
const at = (y: number, m: number, d: number, h: number = 9, min: number = 0): void => {
  jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'clearImmediate', 'setTimeout', 'clearTimeout', 'setInterval', 'clearInterval', 'queueMicrotask'] });
  jest.setSystemTime(new Date(y, m - 1, d, h, min, 0));
};
afterEach(() => {
  jest.useRealTimers();
});
const N = (y: number, o: Partial<ITraining> = {}): ITraining => T({ year: y, end: `${y + 1}-01-20`, ...o });
const ids = (r: { items: ITrainState[] }): string[] => r.items.map((x) => x.t.id).sort();
const listCalls = (g: G, dir: string): number => g.calls.filter((c) => c === `list ${dir}`).length;

// ============================================================ 학년도 고르기(순수 함수)

describe('학년도 고르기: yearChoices·yearKind', () => {
  it('Y01 기본: 다음·올해·지난 학년도 셋(최근 것부터)', () => {
    expect(yearChoices(2026, [])).toEqual([2027, 2026, 2025]);
  });

  it('Y02 있는 학년도와 겹치면 한 번만, 최근 것부터', () => {
    expect(yearChoices(2026, [2025, 2026, 2026, 2023, 2027])).toEqual([2027, 2026, 2025, 2023]);
  });

  it('Y03 다다음 학년도·아주 먼 미래(시계가 틀린 PC가 만든 폴더)는 고를 수 없다', () => {
    expect(yearChoices(2026, [2028, 2099, 9999])).toEqual([2027, 2026, 2025]);
  });

  it('Y04 NaN·Infinity·소수·2000 전·음수는 버린다', () => {
    expect(yearChoices(2026, [NaN, Infinity, -Infinity, 2024.5, 1999, -2026, 0])).toEqual([2027, 2026, 2025]);
  });

  it('Y05 숫자 꼴 글자(\'2024\')는 학년도로, 아닌 글자는 버린다', () => {
    expect(yearChoices(2026, ['2024', 'abc', '', '20245'] as unknown as number[])).toEqual([2027, 2026, 2025, 2024]);
  });

  it('Y06 올해 값이 망가져도(NaN) 있는 학년도는 보인다(빈 선택 상자 아님)', () => {
    expect(yearChoices(NaN, [2025, 2026])).toEqual([2026, 2025]);
    expect(yearChoices(NaN, [])).toEqual([]);
  });

  it('Y07 올해 값이 글자(\'2026\')여도 2027·2026·2025(글자 이어 붙이기 \'20261\'이 아님)', () => {
    expect(yearChoices('2026' as unknown as number, [2024])).toEqual([2027, 2026, 2025, 2024]);
  });

  it('Y08 있는 학년도가 null·undefined·배열 아님이어도 기본 셋', () => {
    expect(yearChoices(2026, null as unknown as number[])).toEqual([2027, 2026, 2025]);
    expect(yearChoices(2026, undefined as unknown as number[])).toEqual([2027, 2026, 2025]);
    expect(yearChoices(2026, { 0: 2020 } as unknown as number[])).toEqual([2027, 2026, 2025]);
  });

  it('Y09 학년도 종류: 다음·올해·지난', () => {
    expect(yearKind(2027, 2026)).toBe('next');
    expect(yearKind(2026, 2026)).toBe('now');
    expect(yearKind(2025, 2026)).toBe('past');
    expect(yearKind(2020, 2026)).toBe('past');
  });

  it('Y10 3월이 되어 다음(2027)이 올해가 되어도 선택지에 겹침 없음', () => {
    const before = yearChoices(2026, [2026, 2027]);
    const after = yearChoices(2027, [2026, 2027]);
    expect(before).toEqual([2027, 2026, 2025]);
    expect(after).toEqual([2028, 2027, 2026]);
    expect(new Set(after).size).toBe(after.length);
  });
});

// ============================================================ 날짜 경계: 등록·쓰기·관리

describe('학년도 경계(가짜 시각)', () => {
  it('Y11 2월 28일 23:59는 아직 지난 학년도: 등록은 2026·2027만', () => {
    at(2027, 2, 28, 23, 59);
    expect(currentSchoolYear()).toBe(2026);
    expect(registerable({ year: 2027 })).toBe(true);
    expect(registerable({ year: 2026 })).toBe(true);
    expect(registerable({ year: 2028 })).toBe(false);
  });

  it('Y12 3월 1일 0시에 새 학년도: 2027·2028 등록, 2026은 막음', () => {
    at(2027, 3, 1, 0, 0);
    expect(currentSchoolYear()).toBe(2027);
    expect(registerable({ year: 2027 })).toBe(true);
    expect(registerable({ year: 2028 })).toBe(true);
    expect(registerable({ year: 2026 })).toBe(false);
  });

  it('Y13 1월에 다음 학년도(2027) 연수를 미리 등록할 수 있다', () => {
    at(2027, 1, 15);
    expect(registerable({ year: 2027 })).toBe(true);
    expect(yearKind(2027, currentSchoolYear())).toBe('next');
  });

  it('Y14 지난 학년도·지지난 학년도 화면에서는 등록 단추가 없다', () => {
    at(2026, 12, 10);
    expect(registerable({ year: 2025 })).toBe(false);
    expect(registerable({ year: 2024 })).toBe(false);
  });

  it('Y15 쓰기는 연수 자신의 학년도로: 지지난 막음, 지난·올해·다음 받음(어느 화면에서 보든)', () => {
    at(2026, 12, 10);
    for (const view of [2025, 2026, 2027]) {
      expect(writable({ year: view }, T({ year: 2024 }))).toBe(false);
      expect(writable({ year: view }, T({ year: 2025 }))).toBe(true);
      expect(writable({ year: view }, T({ year: 2026 }))).toBe(true);
      expect(writable({ year: view }, T({ year: 2027 }))).toBe(true);
    }
  });

  it('Y16 3월 1일이 되면 지지난 학년도가 된 연수는 쓰기가 막힌다', () => {
    at(2027, 2, 28, 23, 59);
    expect(writable({ year: 2026 }, T({ year: 2025 }))).toBe(true);
    at(2027, 3, 1, 0, 0);
    expect(writable({ year: 2027 }, T({ year: 2025 }))).toBe(false);
    expect(writable({ year: 2027 }, T({ year: 2026 }))).toBe(true);
  });

  it('Y17 마감한 다음 학년도 연수는 쓰기 막음', () => {
    at(2026, 12, 10);
    expect(writable({ year: 2026 }, T({ year: 2027, closed: true }))).toBe(false);
  });

  it('Y18 학년도가 빠진 옛 연수는 화면 학년도로 판단', () => {
    at(2026, 12, 10);
    expect(writable({ year: 2026 }, T({ year: undefined as unknown as number }))).toBe(true);
    expect(writable({ year: 2024 }, T({ year: undefined as unknown as number }))).toBe(false);
  });

  it('Y19 담당자 관리: 지난 학년도까지, 지지난은 막음, 다음 학년도는 됨', () => {
    at(2026, 12, 10);
    expect(manageable({ year: 2027 })).toBe(true);
    expect(manageable({ year: 2025 })).toBe(true);
    expect(manageable({ year: 2024 })).toBe(false);
  });

  it('Y20 윤년 2월 29일은 아직 지난 학년도', () => {
    at(2028, 2, 29, 12);
    expect(currentSchoolYear()).toBe(2027);
    expect(registerable({ year: 2028 })).toBe(true);
    expect(registerable({ year: 2029 })).toBe(false);
  });

  it('Y60 올해 화면에 함께 보이는 지난 학년도 연수(3월 마감)는 12월에도 낼 수 있다', () => {
    at(2026, 12, 10);
    expect(writable({ year: 2026 }, T({ year: 2025, end: '2026-03-10' }))).toBe(true);
  });
});

// ============================================================ 다음 학년도 연수 만들기

describe('다음 학년도 연수 만들기: 경로·번호', () => {
  it('Y21 설정 폴더는 연수/2027학년도/{id}/, 연수증 폴더는 18. 연수증/2027학년도/{부서}/{번호}. {제목}', async () => {
    const { g, store } = setup();
    const c = await store.create(N(2027, { id: 'n1' }));
    expect(g.files['연수/2027학년도/n1/연수.json']).toBeDefined();
    expect(g.files[`${DIR}/연수.json`]).toBeUndefined();
    expect(c.t.folderPath).toBe('18. 연수증/2027학년도/연구부/1. 교원 성인지 연수');
    expect(g.dirs.has('18. 연수증/2027학년도/연구부/1. 교원 성인지 연수')).toBe(true);
  });

  it('Y22 올해 연구부가 3번까지 있어도 다음 학년도 첫 연수는 1번', async () => {
    const { store } = setup();
    for (const id of ['a', 'b', 'c']) await store.create(N(2026, { id, title: `올해 ${id}` }));
    const c = await store.create(N(2027, { id: 'n1' }));
    expect(c.t.no).toBe(1);
  });

  it('Y23 다음 학년도 두 번째는 2번, 다른 부서는 다시 1번', async () => {
    const { store } = setup();
    await store.create(N(2027, { id: 'n1' }));
    expect((await store.create(N(2027, { id: 'n2', title: '둘째' }))).t.no).toBe(2);
    expect((await store.create(N(2027, { id: 'n3', title: '셋째', deptId: 'd2', deptName: '교육정보부' }))).t.no).toBe(1);
  });

  it('Y24 화면 번호 미리 보기: 올해 화면 목록에 섞인 다른 학년도 연수는 세지 않는다', () => {
    const mixed = [N(2026, { no: 3 }), N(2027, { id: 'n', no: 1 }), N(2025, { id: 'o', no: 7 })];
    expect(nextNo(mixed.filter((t) => t.year === 2026), 'd1')).toBe(4);
    expect(nextNo(mixed.filter((t) => t.year === 2027), 'd1')).toBe(2);
    // 거르지 않으면 지난 학년도 7번을 따라가 버린다
    expect(nextNo(mixed, 'd1')).toBe(8);
  });

  it('Y25 지운 연수 흔적 폴더는 같은 학년도 안에서만 번호를 올린다', async () => {
    const { g, store } = setup();
    g.dirs.add('18. 연수증/2026학년도/연구부/1. 교원 성인지 연수');
    expect((await store.create(N(2027, { id: 'n1' }))).t.no).toBe(1);
    g.dirs.add('18. 연수증/2027학년도/연구부/2. 교원 성인지 연수');
    const c = await store.create(N(2027, { id: 'n2' }));
    expect(c.t.no).toBe(3);
    expect(c.t.folderPath).toBe('18. 연수증/2027학년도/연구부/3. 교원 성인지 연수');
  });

  it('Y59 다음 학년도 등록은 올해 목록 읽기 실패(429)와 상관없이 된다, 다음 학년도 목록 실패면 막는다', async () => {
    const { g, store } = setup();
    await store.create(N(2026, { id: 'old' }));
    await store.create(N(2027, { id: 'n0' }));
    g.hook = (op, id) => (op === 'read' && id.indexOf('연수/2026학년도/') === 0 ? err(429) : undefined);
    await expect(store.create(N(2027, { id: 'n1' }))).resolves.toBeDefined();
    g.hook = (op, id) => (op === 'read' && id.indexOf('연수/2027학년도/n0/') === 0 ? err(429) : undefined);
    await expect(store.create(N(2027, { id: 'n2' }))).rejects.toThrow(/번호를 정할 수 없습니다/);
  });

  it('Y44 다음 학년도 화면(list 2027)에는 올해 연수가 섞이지 않는다', async () => {
    const { store } = setup();
    await store.create(N(2026, { id: 'now' }));
    await store.create(N(2027, { id: 'n1' }));
    expect(ids(await store.list(2027))).toEqual(['n1']);
  });
});

// ============================================================ 같은 id·학년도 값이 어긋난 연수

describe('학년도 값이 어긋난 연수', () => {
  it('Y26 같은 id가 두 학년도에 있어도 따로 저장되고, 올해 화면에는 한 번만', async () => {
    const { g, store } = setup();
    await store.create(N(2026, { id: 'tr1' }));
    await store.create(N(2027, { id: 'tr1', end: '2027-03-20' }));
    expect(g.files[`${DIR}/연수.json`]).toBeDefined();
    expect(g.files['연수/2027학년도/tr1/연수.json']).toBeDefined();
    const r = await store.listOpen(2026);
    expect(r.items.length).toBe(1);
    expect(r.items[0].t.year).toBe(2026);
  });

  it('Y27 연수.json에 학년도가 빠졌으면 폴더의 학년도로 읽는다', async () => {
    const { g, store } = setup();
    const raw = { ...N(2027, { id: 'ny' }) } as Partial<ITraining>;
    delete raw.year;
    g.putJson('연수/2027학년도/ny/연수.json', raw);
    expect((await store.list(2027)).items[0].t.year).toBe(2027);
  });

  it('Y28 학년도가 글자(\'2027\')로 적혀 있어도 숫자 2027(화면의 다른 학년도 표시가 잘못 붙지 않게)', async () => {
    const { g, store } = setup();
    g.putJson('연수/2027학년도/ns/연수.json', { ...N(2027, { id: 'ns' }), year: '2027' });
    const t = (await store.list(2027)).items[0].t;
    expect(t.year).toBe(2027);
    expect(t.year !== 2027).toBe(false);
  });

  it('Y29 지난 학년도 연수를 폴더째 복사해 온 연수: 마감하면 지금 폴더(2027)에 쓰고 2026에는 쓰지 않는다', async () => {
    const { g, store } = setup();
    g.putJson('연수/2027학년도/cp/연수.json', N(2026, { id: 'cp' }));
    const s = (await store.list(2027)).items[0];
    expect(s.t.year).toBe(2027);
    await store.patch(s.t, (l) => ({ ...l, closed: true }));
    expect(g.json<ITraining>('연수/2027학년도/cp/연수.json').closed).toBe(true);
    expect(g.json<ITraining>('연수/2027학년도/cp/연수.json').year).toBe(2027);
    expect(g.files['연수/2026학년도/cp/연수.json']).toBeUndefined();
  });

  it('Y30 다시 읽기(reload)도 폴더 학년도로 맞춘다', async () => {
    const { g, store } = setup();
    g.putJson('연수/2027학년도/cp/연수.json', N(2026, { id: 'cp' }));
    expect((await store.reload({ id: 'cp', year: 2027 }))!.t.year).toBe(2027);
  });
});

// ============================================================ listOpen: 앞뒤 학년도 함께

describe('올해 화면 목록(listOpen)', () => {
  it('Y31 올해 + 다음 학년도 미마감을 함께, 다음 학년도 마감한 것은 뺀다', async () => {
    const { store } = setup();
    await store.create(N(2026, { id: 'now' }));
    await store.create(N(2027, { id: 'n1' }));
    await store.create(N(2027, { id: 'n2', title: '마감', closed: true }));
    expect(ids(await store.listOpen(2026))).toEqual(['n1', 'now']);
  });

  it('Y32 지난 학년도: 2월 28일 마감은 빼고 3월 1일 마감은 넣는다', async () => {
    const { store } = setup();
    await store.create(T({ id: 'feb', year: 2026, end: '2027-02-28' }));
    await store.create(T({ id: 'mar', year: 2026, end: '2027-03-01', title: '삼월' }));
    expect(ids(await store.listOpen(2027))).toEqual(['mar']);
  });

  it('Y33 다음 학년도 목록 읽기가 429면 올해 연수는 보이고 1건 실패로 센다', async () => {
    const { g, store } = setup();
    await store.create(N(2026, { id: 'now' }));
    await store.create(N(2027, { id: 'n1' }));
    clearTrainingCache();
    g.hook = (op, id) => (op === 'list' && id === '연수/2027학년도' ? err(429) : undefined);
    const r = await store.listOpen(2026);
    expect(ids(r)).toEqual(['now']);
    expect(r.failed).toBe(1);
  });

  it('Y34 지난·다음 학년도 둘 다 못 읽으면 2건 실패', async () => {
    const { g, store } = setup();
    await store.create(N(2026, { id: 'now' }));
    clearTrainingCache();
    g.dirs.add('연수/2025학년도');
    g.dirs.add('연수/2027학년도');
    g.hook = (op, id) => (op === 'list' && (id === '연수/2025학년도' || id === '연수/2027학년도') ? err(503) : undefined);
    const r = await store.listOpen(2026);
    expect(ids(r)).toEqual(['now']);
    expect(r.failed).toBe(2);
  });

  it('Y35 다음 학년도 폴더가 없거나 비었으면 실패가 아니다', async () => {
    const { g, store } = setup();
    await store.create(N(2026, { id: 'now' }));
    expect((await store.listOpen(2026)).failed).toBe(0);
    clearTrainingCache();
    g.dirs.add('연수/2027학년도');
    expect((await store.listOpen(2026)).failed).toBe(0);
  });

  it('Y36 다음 학년도 연수 일부만 못 읽으면 지금은 경고 없이 읽은 것만 보인다(지난 학년도와 같은 규칙)', async () => {
    const { g, store } = setup();
    await store.create(N(2027, { id: 'n1' }));
    await store.create(N(2027, { id: 'n2', title: '둘째' }));
    clearTrainingCache();
    g.hook = (op, id) => (op === 'read' && id.indexOf('연수/2027학년도/n2/') === 0 ? err(429) : undefined);
    const r = await store.listOpen(2026);
    expect(ids(r)).toEqual(['n1']);
    expect(r.failed).toBe(0);
  });

  it('Y37 올해 목록을 못 읽으면 앞뒤 학년도만 보이지 않고 오류를 낸다', async () => {
    const { g, store } = setup();
    await store.create(N(2026, { id: 'now' }));
    await store.create(N(2027, { id: 'n1' }));
    clearTrainingCache();
    g.hook = (op, id) => (op === 'list' && id === '연수/2026학년도' ? err(500) : undefined);
    await expect(store.listOpen(2026)).rejects.toThrow();
  });

  it('Y42 3월 1일: 미리 등록한 2027 연수가 올해 연수가 되어도 한 번만, 지난 학년도 3월 마감은 따라온다', async () => {
    const { store } = setup();
    await store.create(T({ id: 'c1', year: 2026, end: '2027-03-05', title: '넘어옴' }));
    await store.create(T({ id: 'x', year: 2026, end: '2026-12-20', title: '지난' }));
    await store.create(T({ id: 'n1', year: 2027, end: '2027-03-20', title: '신학기' }));
    at(2027, 2, 28, 23, 59);
    expect(ids(await store.listOpen(currentSchoolYear()))).toEqual(['c1', 'n1', 'x']);
    clearTrainingCache();
    at(2027, 3, 1, 0, 0);
    const r = await store.listOpen(currentSchoolYear());
    expect(ids(r)).toEqual(['c1', 'n1']);
    expect(r.items.find((s) => s.t.id === 'n1')!.t.year).toBe(2027);
  });

  it('Y43 처음 화면(listOpen 캐시): 다음 학년도 필수 연수도 할 일로 보인다(선택·마감·해당 없음은 빼고)', async () => {
    const { store } = setup();
    const me = 'me@x.kr';
    await store.create(N(2027, { id: 'req' }));
    await store.create(N(2027, { id: 'opt', title: '선택', required: false }));
    await store.create(N(2027, { id: 'shut', title: '마감', closed: true }));
    await store.create(N(2027, { id: 'ex', title: '해당 없음', exempt: [{ email: me, name: '나', reason: '휴직', by: '', at: '' }] }));
    const r = await store.listOpen(2026, true);
    const todo = r.items.filter((x) => x.t.required && !x.t.closed && isTarget(x.t, me, [me]) && needsAction(statusOf(x, me)));
    expect(todo.map((x) => x.t.id)).toEqual(['req']);
    expect(statusOf(S({}, { year: 2027 }), me)).toBe('missing');
  });
});

// ============================================================ 캐시

describe('캐시(listCached)와 쓰기 뒤 캐시 버림', () => {
  it('Y38 처음 화면을 다시 열면(3분 안) 세 학년도 모두 다시 읽지 않는다', async () => {
    at(2026, 12, 10);
    const { g, store } = setup();
    await store.create(N(2026, { id: 'now' }));
    await store.create(N(2027, { id: 'n1' }));
    await store.listOpen(2026, true);
    g.calls = [];
    await store.listOpen(2026, true);
    expect(g.calls.filter((c) => c.indexOf('list ') === 0)).toEqual([]);
  });

  it('Y39 3분이 지나면 앞뒤 학년도도 다시 읽는다', async () => {
    at(2026, 12, 10, 9, 0);
    const { g, store } = setup();
    await store.create(N(2027, { id: 'n1' }));
    await store.listOpen(2026, true);
    g.calls = [];
    at(2026, 12, 10, 9, 2);
    await store.listOpen(2026, true);
    expect(listCalls(g, '연수/2027학년도')).toBe(0);
    at(2026, 12, 10, 9, 4);
    await store.listOpen(2026, true);
    expect(listCalls(g, '연수/2027학년도')).toBe(1);
  });

  it('Y40 다음 학년도 연수를 만들면 올해 화면 캐시에도 바로 보인다', async () => {
    const { store } = setup();
    await store.create(N(2026, { id: 'now' }));
    expect(ids(await store.listOpen(2026, true))).toEqual(['now']);
    await store.create(N(2027, { id: 'n1' }));
    expect(ids(await store.listOpen(2026, true))).toEqual(['n1', 'now']);
  });

  it('Y41 다음 학년도 연수에 내면 캐시를 버려 처음 화면에서 바로 \'제출\'로 보인다', async () => {
    const { store } = setup();
    const c = await store.create(N(2027, { id: 'n1' }));
    const before = await store.listOpen(2026, true);
    expect(statusOf(before.items[0], ME.email)).toBe('missing');
    await store.submit(c.t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    const after = await store.listOpen(2026, true);
    expect(statusOf(after.items[0], ME.email)).toBe('submitted');
  });

  it('Y61 다음 학년도 연수를 지우면 처음 화면 캐시에서도 바로 빠진다', async () => {
    const { store } = setup();
    const c = await store.create(N(2027, { id: 'n1' }));
    expect(ids(await store.listOpen(2026, true))).toEqual(['n1']);
    await store.remove(c.t);
    expect(ids(await store.listOpen(2026, true))).toEqual([]);
  });

  it('Y62 다음 학년도 연수를 마감하면 처음 화면 캐시에서도 바로 빠진다', async () => {
    const { store } = setup();
    const c = await store.create(N(2027, { id: 'n1' }));
    expect(ids(await store.listOpen(2026, true))).toEqual(['n1']);
    await store.patch(c.t, (l) => ({ ...l, closed: true }));
    expect(ids(await store.listOpen(2026, true))).toEqual([]);
  });
});

// ============================================================ 쓰기가 연수의 학년도 폴더로

describe('제출·확인·마감이 연수의 학년도 폴더로', () => {
  const made = async (): Promise<{ g: G; store: TrainingStore; t: ITraining; dir: string }> => {
    const { g, store } = setup();
    await store.create(N(2026, { id: 'tr1' }));
    const c = await store.create(N(2027, { id: 'tr1', end: '2027-03-20' }));
    return { g, store, t: c.t, dir: '연수/2027학년도/tr1' };
  };

  it('Y45 다음 학년도 연수에 내면 기록은 연수/2027학년도, 파일은 18. 연수증/2027학년도 아래', async () => {
    const { g, store, t, dir } = await made();
    await store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    expect(g.files[`${dir}/${subFile(ME.email)}`]).toBeDefined();
    expect(g.files[`${DIR}/${subFile(ME.email)}`]).toBeUndefined();
    expect(certNames(g, '18. 연수증/2027학년도/연구부/1. 교원 성인지 연수').length).toBe(1);
    expect(certNames(g, '18. 연수증/2026학년도/연구부/1. 교원 성인지 연수')).toEqual([]);
  });

  it('Y46 확인 완료는 2027 폴더에, 같은 id의 2026 연수는 그대로', async () => {
    const { g, store, t, dir } = await made();
    await store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    const s = await store.review(t, ME.email, 'ok', '담당');
    expect(g.files[`${dir}/${okFile(ME.email)}`]).toBeDefined();
    expect(g.files[`${DIR}/${okFile(ME.email)}`]).toBeUndefined();
    expect(statusOf(s, ME.email)).toBe('ok');
  });

  it('Y47 다시 요청과 그 까닭도 2027 폴더에서 읽힌다', async () => {
    const { store, t } = await made();
    await store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    await store.review(t, ME.email, 'redo', '담당', '흐림');
    expect((await store.redoNote(t, ME.email))!.reason).toBe('흐림');
    expect(await store.redoNote({ id: 'tr1', year: 2026 }, ME.email)).toBeUndefined();
  });

  it('Y48 마감·마감 풀기는 2027 연수.json만 바꾼다', async () => {
    const { g, store, t, dir } = await made();
    await store.patch(t, (l) => ({ ...l, closed: true }));
    expect(g.json<ITraining>(`${dir}/연수.json`).closed).toBe(true);
    expect(g.json<ITraining>(`${DIR}/연수.json`).closed).toBeUndefined();
    await store.patch(t, (l) => ({ ...l, closed: false }));
    expect(g.json<ITraining>(`${dir}/연수.json`).closed).toBe(false);
  });

  it('Y49 마감한 다음 학년도 연수에는 낼 수 없다(같은 id 2026 연수가 열려 있어도)', async () => {
    const { store, t } = await made();
    await store.patch(t, (l) => ({ ...l, closed: true }));
    await expect(store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace')).rejects.toThrow(/마감/);
  });

  it('Y50 제출 취소는 2027 기록·파일만 지운다', async () => {
    const { g, store, t, dir } = await made();
    const t26 = (await store.reload({ id: 'tr1', year: 2026 }))!.t;
    await store.submit(t26, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    await store.submit(t, ME, [{ name: 'b.pdf', data: buf('b') }], 'replace');
    await store.withdraw(t, ME.email);
    expect(g.files[`${dir}/${subFile(ME.email)}`]).toBeUndefined();
    expect(g.files[`${DIR}/${subFile(ME.email)}`]).toBeDefined();
    expect(certNames(g, '18. 연수증/2026학년도/연구부/1. 교원 성인지 연수').length).toBe(1);
  });

  it('Y51 다음 학년도 연수를 지워도 같은 id의 올해 연수는 남는다', async () => {
    const { g, store, t, dir } = await made();
    await store.remove(t);
    expect(g.files[`${dir}/연수.json`]).toBeUndefined();
    expect(g.files[`${DIR}/연수.json`]).toBeDefined();
  });

  it('Y52 공문 첨부도 2027 폴더에', async () => {
    const { g, store, t, dir } = await made();
    await store.uploadAttachment(t, '공문.pdf', buf('x'));
    expect(g.files[`${dir}/첨부/공문.pdf`]).toBeDefined();
  });

  it('Y55 제목을 바꾸면 2027 연수증 폴더 경로로 알려 준다', async () => {
    const { store, t } = await made();
    const r = await store.renameCerts({ ...t, title: '새 제목' }, t.title);
    expect(r.folder!.folderPath).toBe('18. 연수증/2027학년도/연구부/1. 새 제목');
  });

  it('Y56 2027 연수증 폴더를 누가 지웠으면 2027 아래에 다시 만든다', async () => {
    const { g, store, t } = await made();
    g.dirs.delete(t.folderId as string);
    g.calls = [];
    await store.submit(t, ME, [{ name: 'a.pdf', data: buf('a') }], 'replace');
    expect(g.calls).toContain('mkdir 18. 연수증/2027학년도/연구부/1. 교원 성인지 연수');
  });

  it('Y57 학년도 폴더 목록: \'2027학년도 사본\'·파일은 학년도가 아니다', async () => {
    const { g, store } = setup();
    g.putJson('연수/2025학년도/a/연수.json', N(2025, { id: 'a' }));
    g.putJson('연수/2027학년도/b/연수.json', N(2027, { id: 'b' }));
    g.putJson('연수/2027학년도 사본/c/연수.json', N(2027, { id: 'c' }));
    g.putText('연수/메모.txt', 'x');
    const ys = await store.years();
    expect(ys).toEqual([2027, 2025]);
    expect(yearChoices(2026, ys)).toEqual([2027, 2026, 2025]);
  });

  it('Y58 시계가 틀린 PC가 만든 2029학년도 폴더는 선택지에 나오지 않는다(결정 필요)', () => {
    expect(yearChoices(2026, [2029, 2027])).toEqual([2027, 2026, 2025]);
  });
});

// ============================================================ 예약 독촉

describe('예약 독촉(다음 학년도 연수)', () => {
  it('Y53 다음 학년도 연수의 독촉은 연수 id로, 내일부터 마감까지의 날만 건다', async () => {
    const rem = { added: [] as { email: string; date: string }[], have: [] };
    const t = N(2027, { id: 'n1', end: '2027-03-20', remindDates: ['2026-12-01', '2027-03-17', '2027-03-19', '2027-03-25'] });
    const r = await armReminders(ctxOf({ rem, today: '2026-12-10', year: 2026 }), t, [{ name: '나', email: 'b@x.kr' }]);
    expect(r).toEqual({ ok: 2, failed: 0 });
    expect(rem.added.map((x) => x.date)).toEqual(['2027-03-17', '2027-03-19']);
    expect(remindTitle(t.id, 'B@x.kr')).toBe('연수|n1|b@x.kr');
  });

  it('Y54 같은 분이 같은 초에 두 학년도 연수를 만들어도 id(=독촉 키)가 겹치지 않는다', () => {
    const d = new Date(2026, 11, 10, 9, 0, 0);
    const a = newTrainingId('t077@x.kr', d);
    const b = newTrainingId('t077@x.kr', d);
    expect(a).not.toBe(b);
    expect(remindTitle(a, 'x@x.kr')).not.toBe(remindTitle(b, 'x@x.kr'));
  });

  it('Y63 마감한 다음 학년도 연수에는 독촉을 걸지 않는다', async () => {
    const rem = { added: [] as { email: string; date: string }[], have: [] };
    const r = await armReminders(ctxOf({ rem, today: '2026-12-10' }), N(2027, { closed: true, end: '2027-03-20', remindDates: ['2027-03-17'] }), [{ name: '나', email: 'b@x.kr' }]);
    expect(r).toEqual({ ok: 0, failed: 0 });
  });
});

describe('학년도: 다듬기', () => {
  it('Y64 시작일이 아직 안 된 연수(미리 등록)는 할 일에 세지 않는다', () => {
    expect(startedBy({ start: '2027-03-02' }, '2026-12-10')).toBe(false);
    expect(startedBy({ start: '2026-12-10' }, '2026-12-10')).toBe(true);
    expect(startedBy({}, '2026-12-10')).toBe(true);
  });
  it('Y65 마감일이 그 학년도(3월~다음 해 2월) 밖이면 알린다', () => {
    expect(endOutsideYear('2027-02-28', 2027)).toBe(true);
    expect(endOutsideYear('2027-03-01', 2027)).toBe(false);
    expect(endOutsideYear('2028-02-29', 2027)).toBe(false);
    expect(endOutsideYear('2028-03-01', 2027)).toBe(true);
    expect(endOutsideYear('', 2027)).toBe(false);
  });
  it('Y66 시작일이 비었으면 그 연수 학년도 3월 1일부터 할 일로 센다', () => {
    expect(startedBy({ year: 2027 }, '2026-12-10')).toBe(false);
    expect(startedBy({ year: 2027 }, '2027-03-01')).toBe(true);
    expect(startedBy({ year: 2026 }, '2026-12-10')).toBe(true);
    expect(startedBy({ start: '', year: NaN }, '2026-12-10')).toBe(true);
  });
  it('Y67 시작일 전 날짜에는 예약 독촉을 걸지 않는다', async () => {
    const rem = { added: [] as { email: string; date: string }[], have: [] };
    await armReminders(ctxOf({ rem, today: '2026-12-10' }), N(2027, { start: '2027-03-05', end: '2027-03-20', remindDates: ['2027-03-02', '2027-03-17'] }), [{ name: '나', email: 'b@x.kr' }]);
    expect(rem.added.map((x) => x.date)).toEqual(['2027-03-17']);
  });
});
