import { TextDecoder as TD, TextEncoder as TE } from 'util';
import type { IDriveItem } from './graph';
import {
  ITrainState,
  ITraining,
  TrainingStore,
  addManager,
  certFileName,
  certLabel,
  checkCertFile,
  checkTraining,
  cleanName,
  dday,
  deptFolderPaths,
  deptList,
  deptManagers,
  deptNameTaken,
  isDeptManager,
  isLate,
  isTarget,
  myDepts,
  newDeptId,
  nextNo,
  parseTrainRemind,
  remindDays,
  remindTargets,
  remindTitle,
  rowsOf,
  statusOf,
  trainingFolderPath,
  trainingHtml,
  withDept,
  withManagers
} from './training';
import { isOtherReminder } from './remindQueue';
import { mergeChanged } from './store';
import type { IAppSettings } from './config';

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
  by: '최나상',
  byEmail: 't077@x.kr',
  at: '2026-12-10T00:00:00Z',
  ...o
});
const S = (o: Partial<ITrainState> = {}, t?: Partial<ITraining>): ITrainState => ({ t: T(t), subs: [], oks: [], redos: [], ...o });

describe('연수증 상태', () => {
  it('제출·확인·다시 요청은 파일 시각으로 정한다(다시 내면 제출로 돌아감)', () => {
    const s = S({ subs: [{ email: 'a@x.kr', at: '2026-12-11T01:00:00Z' }] });
    expect(statusOf(s, 'a@x.kr')).toBe('submitted');
    expect(statusOf(s, 'b@x.kr')).toBe('missing');
    s.oks = [{ email: 'a@x.kr', at: '2026-12-11T02:00:00Z' }];
    expect(statusOf(s, 'A@X.KR')).toBe('ok');
    s.redos = [{ email: 'a@x.kr', at: '2026-12-11T03:00:00Z' }];
    expect(statusOf(s, 'a@x.kr')).toBe('redo');
    // 다시 냄 → 확인 전
    s.subs = [{ email: 'a@x.kr', at: '2026-12-11T04:00:00Z' }];
    expect(statusOf(s, 'a@x.kr')).toBe('submitted');
  });

  it('해당 없음은 제출보다 앞선다', () => {
    const s = S({}, { exempt: [{ email: 'a@x.kr', name: '가', reason: '휴직', by: '최', at: '' }] });
    expect(statusOf(s, 'a@x.kr')).toBe('exempt');
  });

  it('대상: 모든 선생님(명단이 있으면 명단 안) / 고른 분', () => {
    expect(isTarget(T(), 'a@x.kr')).toBe(true);
    expect(isTarget(T(), 'a@x.kr', ['b@x.kr'])).toBe(false);
    expect(isTarget(T({ target: 'pick', people: [{ id: '1', name: '가', email: 'A@x.kr' }] }), 'a@x.kr')).toBe(true);
    expect(isTarget(T({ target: 'pick', people: [] }), 'a@x.kr')).toBe(false);
    expect(isTarget(T(), '')).toBe(false);
  });

  it('표의 줄: 대상 + 대상 밖이지만 낸 분, 독촉은 미제출·다시 요청만(나 빼고)', () => {
    const all = [
      { name: '가', email: 'a@x.kr' },
      { name: '나', email: 'b@x.kr' },
      { name: '나', email: 'me@x.kr' }
    ];
    const s = S({ subs: [{ email: 'a@x.kr', at: '2026-12-11T00:00:00Z' }, { email: 'z@x.kr', at: '2026-12-11T00:00:00Z' }] }, { target: 'pick', people: [{ id: '1', name: '가', email: 'a@x.kr' }, { id: '2', name: '나', email: 'b@x.kr' }, { id: '3', name: '나', email: 'me@x.kr' }] });
    const rows = rowsOf(s, all, (m) => ({ name: m.email, email: m.email }));
    expect(rows.map((r) => r.email)).toEqual(['a@x.kr', 'b@x.kr', 'me@x.kr', 'z@x.kr']);
    expect(remindTargets(s, rows, 'me@x.kr').map((r) => r.email)).toEqual(['b@x.kr']);
  });

  it('늦게 제출·D-day', () => {
    expect(isLate(T(), '2026-12-21T01:00:00')).toBe(true);
    expect(isLate(T(), '2026-12-20T23:00:00')).toBe(false);
    expect(dday('2026-12-20', '2026-12-17')).toBe('3일 남음');
    expect(dday('2026-12-20', '2026-12-20')).toBe('오늘 마감');
    expect(dday('2026-12-20', '2026-12-22')).toBe('2일 지남');
  });
});

describe('이름 규칙', () => {
  it("파일 이름 '이름_제목', 두 번째부터 _2, 못 쓰는 글자는 지움", () => {
    expect(certFileName('최나상', '교원 성인지 연수', 'pdf', 0)).toBe('최나상_교원 성인지 연수.pdf');
    expect(certFileName('최나상', '교원 성인지 연수', 'jpg', 1)).toBe('최나상_교원 성인지 연수_2.jpg');
    expect(certFileName('최나상', '1/2학기: "안전" 연수?', 'pdf', 0)).toBe('최나상_1 2학기 안전 연수.pdf');
    expect(cleanName('...')).toBe('이름 없음');
  });

  it('같은 이름 선생님: 관리자 연결 이름(괄호) → 없으면 계정 앞부분', () => {
    const ts = [
      { name: '김영수', email: 'a@x.kr' },
      { name: '김영수', email: 'b@x.kr' },
      { name: '최나상', email: 'c@x.kr' }
    ];
    expect(certLabel({ name: '최나상', email: 'c@x.kr' }, ts)).toBe('최나상');
    expect(certLabel({ name: '김영수', email: 'a@x.kr' }, ts, [{ name: '김영수(국어)', email: 'A@x.kr' }])).toBe('김영수(국어)');
    expect(certLabel({ name: '김영수', email: 'b@x.kr' }, ts)).toBe('김영수(b)');
  });

  it('폴더 경로: 18. 연수증/학년도/부서/번호. 제목', () => {
    expect(trainingFolderPath(T({ no: 3 }))).toBe('18. 연수증/2026학년도/연구부/3. 교원 성인지 연수');
  });

  it('파일 검사: PDF·사진만, 빈 파일·30MB 넘는 파일 막음', () => {
    expect(checkCertFile({ name: 'a.PDF', size: 10 })).toBeUndefined();
    expect(checkCertFile({ name: 'a.jpeg', size: 10 })).toBeUndefined();
    expect(checkCertFile({ name: 'a.hwp', size: 10 })).toMatch(/PDF/);
    expect(checkCertFile({ name: 'a.pdf', size: 0 })).toMatch(/빈/);
    expect(checkCertFile({ name: 'a.pdf', size: 31 * 1024 * 1024 })).toMatch(/30MB/);
  });

  it('연수 입력 검사', () => {
    const base = { deptId: 'd1', title: '연수', end: '2026-12-20', target: 'all' as const };
    expect(checkTraining(base)).toBeUndefined();
    expect(checkTraining({ ...base, title: ' ' })).toMatch(/제목/);
    expect(checkTraining({ ...base, end: '' })).toMatch(/마감/);
    expect(checkTraining({ ...base, start: '2026-12-21' })).toMatch(/시작일/);
    expect(checkTraining({ ...base, target: 'pick', people: [] })).toMatch(/대상/);
    expect(checkTraining({ ...base, link: 'ftp://x' })).toMatch(/http/);
    expect(checkTraining({ ...base, deptId: '' })).toMatch(/부서/);
  });

  it('번호: 부서 안에서 가장 큰 번호 + 1', () => {
    expect(nextNo([T({ no: 2 }), T({ no: 5, deptId: 'd2' })], 'd1')).toBe(3);
    expect(nextNo([], 'd1')).toBe(1);
  });
});

describe('채팅 문구', () => {
  it('제목·설명·이유의 HTML은 이스케이프한다', () => {
    const h = trainingHtml({ t: T({ title: '<b>x</b>', desc: '<script>' }), kind: 'notice', name: '가', from: '최', appName: '앱', link: 'https://a/?x="1"' });
    expect(h).not.toMatch(/<script>/);
    expect(h).toMatch(/&lt;b&gt;x&lt;\/b&gt;/);
    expect(h).toMatch(/필수 연수/);
    expect(h).toMatch(/&quot;1&quot;/);
    expect(trainingHtml({ t: T(), kind: 'redo', from: '최', appName: '앱', reason: '<i>흐림' })).toMatch(/&lt;i&gt;흐림/);
  });
});

describe('부서 연수증 폴더', () => {
  const t = (o: Partial<ITraining>): ITraining => ({ id: 'x', year: 2026, deptId: 'd1', deptName: '연구부', no: 1, title: '성인지', ...o }) as ITraining;
  test('예전 이름으로 만든 폴더가 먼저, 지금 이름 경로가 다음', () => {
    const l = [t({ folderPath: '18. 연수증/2026학년도/옛연구부/1. 성인지' }), t({ id: 'y', no: 2, deptName: '옛연구부' }), t({ id: 'z', deptId: 'd2' }), t({ id: 'w', year: 2025 })];
    expect(deptFolderPaths({ id: 'd1', name: '연구부' }, 2026, l)).toEqual(['18. 연수증/2026학년도/옛연구부', '18. 연수증/2026학년도/연구부']);
  });
  test('연수가 없으면 지금 이름 경로만', () => {
    expect(deptFolderPaths({ id: 'd1', name: '연구/부' }, 2027, [])).toEqual(['18. 연수증/2027학년도/연구 부']);
  });
});

describe('부서·담당자 설정', () => {
  it('부서 만들기·담당자 넣기(이메일로만 권한)', () => {
    let s: IAppSettings = {};
    const id = newDeptId(s);
    s = withDept(s, { id, name: '연구부' });
    expect(deptNameTaken(s, ' 연구 부')).toBe(true);
    s = addManager(s, id, { name: '김카온', email: 'K@x.kr' });
    s = addManager(s, id, { name: '김카온', email: 'k@x.kr' });
    expect(deptManagers(s, id)).toEqual([{ name: '김카온', email: 'k@x.kr' }]);
    expect(isDeptManager(s, id, 'K@X.KR')).toBe(true);
    s = withManagers(s, id, [{ name: '김카온' }]);
    expect(isDeptManager(s, id, 'k@x.kr')).toBe(false);
    expect(myDepts(s, 'k@x.kr', true).length).toBe(1);
    expect(newDeptId(s)).not.toBe(id);
    expect(newDeptId(s)).toMatch(/^d[0-9a-z]+$/);
    s = withDept(s, { id, name: '연구부', hidden: true });
    expect(deptList(s)).toEqual([]);
    expect(deptList(s, true).length).toBe(1);
  });

  it('두 분이 다른 부서를 동시에 고쳐도 둘 다 남는다(부서는 객체)', () => {
    const base: IAppSettings = withDept({}, { id: 'd1', name: '연구부' });
    const a = withDept(base, { id: 'd2', name: '교무부' });
    const b = addManager(base, 'd1', { name: '가', email: 'a@x.kr' });
    const merged = mergeChanged(a, base, b);
    expect(deptList(merged).map((d) => d.name).sort()).toEqual(['교무부', '연구부']);
    expect(deptManagers(merged, 'd1').length).toBe(1);
  });
});

describe('예약 독촉', () => {
  it('마감 3일·1일 전(주말이면 금요일), 지난 날은 뺌', () => {
    // 2026-12-21(월) 마감: 3일 전 = 12-18(금), 1일 전 = 12-20(일) → 12-18(금)
    expect(remindDays('2026-12-21', '2026-12-10')).toEqual(['2026-12-18']);
    expect(remindDays('2026-12-24', '2026-12-10')).toEqual(['2026-12-21', '2026-12-23']);
    expect(remindDays('2026-12-24', '2026-12-22')).toEqual(['2026-12-23']);
    // 오늘은 빼고 내일부터(오늘 아침 알림은 이미 지났을 수 있음)
    expect(remindDays('2026-12-24', '2026-12-23')).toEqual([]);
  });

  it('제목으로 구분하고 다른 알림 화면에서는 뺀다', () => {
    const t = remindTitle('tr1', 'A@x.kr');
    expect(t).toBe('연수|tr1|a@x.kr');
    expect(parseTrainRemind(t)).toEqual({ id: 'tr1', email: 'a@x.kr' });
    expect(parseTrainRemind('당번|a|b')).toBeUndefined();
    expect(isOtherReminder(t)).toBe(true);
  });
});

/** 메모리 드라이브: 설정 폴더(경로 = id)와 문서 라이브러리(cert) */
class FakeGraph {
  files: { [path: string]: { data: Uint8Array; at: string } } = {};
  clock = 0;
  private stamp(): string {
    return new Date(2026, 11, 10, 9, 0, this.clock++).toISOString();
  }
  private folders(): Set<string> {
    const s = new Set<string>();
    Object.keys(this.files).forEach((p) => {
      const parts = p.split('/');
      for (let i = 1; i < parts.length; i++) s.add(parts.slice(0, i).join('/'));
    });
    return s;
  }
  public dirs = new Set<string>();
  private item(p: string, folder: boolean): IDriveItem {
    return { id: p, name: p.split('/').pop() as string, webUrl: `https://x/${p}`, size: 1, lastModifiedDateTime: folder ? '' : this.files[p].at, folder: folder ? { childCount: 0 } : undefined, file: folder ? undefined : { mimeType: 'x' } } as unknown as IDriveItem;
  }
  async childAt(_d: string, _f: string, rel: string): Promise<IDriveItem | undefined> {
    if (this.files[rel]) return this.item(rel, false);
    if (this.folders().has(rel) || this.dirs.has(rel)) return this.item(rel, true);
    return undefined;
  }
  async listChildren(_d: string, id: string): Promise<IDriveItem[]> {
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
    const b = this.files[it.id].data;
    const ab = new ArrayBuffer(b.length);
    new Uint8Array(ab).set(b);
    return ab;
  }
  async downloadAt(_d: string, _f: string, rel: string): Promise<ArrayBuffer> {
    return this.downloadItem({ id: rel } as IDriveItem);
  }
  async uploadAt(_d: string, _f: string, rel: string, data: ArrayBuffer): Promise<IDriveItem> {
    this.files[rel] = { data: new Uint8Array(data), at: this.stamp() };
    return this.item(rel, false);
  }
  async getItemByPath(_d: string, path: string): Promise<IDriveItem | undefined> {
    if (this.files[path]) return this.item(path, false);
    if (this.dirs.has(path) || this.folders().has(path)) return this.item(path, true);
    return undefined;
  }
  async uploadIn(_d: string, folderId: string, rel: string, data: ArrayBuffer, conflict: string = 'rename'): Promise<IDriveItem> {
    const p = folderId === 'settings' ? rel : `${folderId}/${rel}`;
    if (conflict === 'fail' && this.files[p]) throw Object.assign(new Error('409'), { status: 409 });
    this.files[p] = { data: new Uint8Array(data), at: this.stamp() };
    return this.item(p, false);
  }
  async ensureFolder(_d: string, path: string): Promise<IDriveItem> {
    this.dirs.add(path);
    return this.item(path, true);
  }
  async call<R>(method: string, path: string, body?: unknown): Promise<R> {
    const id = decodeURIComponent(path.split('/items/')[1] || '').split('?')[0].split('/content')[0];
    // 이름 바꾸기(같은 이름이 있으면 409)
    if (method === 'PATCH' && this.files[id]) {
      const to = id.replace(/[^/]+$/, (body as { name: string }).name);
      if (to !== id && this.files[to]) throw Object.assign(new Error('409'), { status: 409 });
      this.files[to] = this.files[id];
      if (to !== id) delete this.files[id];
      return this.item(to, false) as unknown as R;
    }
    if (method === 'DELETE') {
      Object.keys(this.files).forEach((p) => {
        if (p === id || p.indexOf(id + '/') === 0) delete this.files[p];
      });
      return undefined as unknown as R;
    }
    if (method === 'GET') {
      if (this.files[id]) return this.item(id, false) as unknown as R;
      if (this.dirs.has(id)) return this.item(id, true) as unknown as R;
      throw Object.assign(new Error('404'), { status: 404 });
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

describe('저장소: 연수 등록·제출·확인', () => {
  const setup = (): { g: FakeGraph; store: TrainingStore } => {
    const g = new FakeGraph();
    const store = new TrainingStore(g as unknown as never, { driveId: 'drv', folderId: 'settings' }, 'cert');
    return { g, store };
  };

  it('등록하면 연수증 폴더를 만들고, 내면 이름 규칙으로 저장하고, 바꾸면 예전 파일을 지운다', async () => {
    const { g, store } = setup();
    const created = await store.create(T());
    expect(created.t.folderPath).toBe('18. 연수증/2026학년도/연구부/1. 교원 성인지 연수');
    const folder = created.t.folderId as string;
    const me = { name: '최나상', email: 'T077@x.kr', label: '최나상' };
    const r1 = await store.submit(created.t, me, [{ name: 'scan.PDF', data: buf('a') }, { name: 'p.jpg', data: buf('b') }], 'replace');
    expect(r1.sub.files.map((f) => f.name)).toEqual(['최나상_교원 성인지 연수.pdf', '최나상_교원 성인지 연수_2.jpg']);
    expect(statusOf(r1.state, 't077@x.kr')).toBe('submitted');
    // 더 붙이기: 번호가 이어진다
    const r2 = await store.submit(created.t, me, [{ name: 'c.pdf', data: buf('c') }], 'add');
    expect(r2.sub.files.map((f) => f.name)).toEqual(['최나상_교원 성인지 연수.pdf', '최나상_교원 성인지 연수_2.jpg', '최나상_교원 성인지 연수_3.pdf']);
    // 새로 내기: 쓰지 않은 예전 파일은 지움
    const r3 = await store.submit(created.t, me, [{ name: 'new.pdf', data: buf('d') }], 'replace');
    expect(r3.sub.files.map((f) => f.name)).toEqual(['최나상_교원 성인지 연수.pdf']);
    expect(Object.keys(g.files).filter((p) => p.indexOf(folder + '/') === 0)).toEqual([`${folder}/최나상_교원 성인지 연수.pdf`]);
    // 확인 → 다시 요청 → 다시 냄
    let s = await store.review(created.t, 't077@x.kr', 'ok', '김');
    expect(statusOf(s, 't077@x.kr')).toBe('ok');
    s = await store.review(created.t, 't077@x.kr', 'redo', '김', '흐림');
    expect(statusOf(s, 't077@x.kr')).toBe('redo');
    expect((await store.redoNote(created.t, 't077@x.kr'))!.reason).toBe('흐림');
    const r4 = await store.submit(created.t, me, [{ name: 'x.pdf', data: buf('e') }], 'replace');
    expect(statusOf(r4.state, 't077@x.kr')).toBe('submitted');
    // 제출 취소
    const w = await store.withdraw(created.t, 't077@x.kr');
    expect(statusOf(w!, 't077@x.kr')).toBe('missing');
    expect(Object.keys(g.files).filter((p) => p.indexOf(folder + '/') === 0)).toEqual([]);
  });

  it('마감한 연수·지운 연수에는 낼 수 없다', async () => {
    const { store } = setup();
    const c = await store.create(T());
    await store.patch(c.t, (l) => ({ ...l, closed: true }));
    await expect(store.submit(c.t, { name: '가', email: 'a@x.kr', label: '가' }, [{ name: 'a.pdf', data: buf('a') }], 'replace')).rejects.toThrow(/마감/);
    await store.remove(c.t);
    await expect(store.submit(c.t, { name: '가', email: 'a@x.kr', label: '가' }, [{ name: 'a.pdf', data: buf('a') }], 'replace')).rejects.toThrow(/지운 연수/);
    expect((await store.list(2026)).items).toEqual([]);
  });
});
