import { DUTY_KINDS, DutyConflictError, DutyStore, REQUEST_HEADERS, ROSTER_HEADERS, SlotRenameError, dutyFileOf, renameClashes, sk } from './duty';
import { Graph } from './graph';

type Cell = string | number;

interface IHooks {
  /** 호출마다 먼저 부름(그사이 다른 분이 고친 것 흉내) */
  before?: (method: string, path: string, rows: Cell[][]) => void;
  /** 정렬을 실패시킴 */
  failSort?: boolean;
}

const colIdx = (c: string): number => c.charCodeAt(0) - 65;

/** 지도별 엑셀 세 개를 흉내 내는 가짜 Graph(usedRange 읽기·range 읽기·쓰기·정렬만) */
function fakeGraph(
  files: { [name: string]: { [sheet: string]: Cell[][] } },
  hooks: IHooks = {}
): { graph: Graph; writes: { file: string; sheet: string; addr: string; values: Cell[][] }[] } {
  const writes: { file: string; sheet: string; addr: string; values: Cell[][] }[] = [];
  const idOf = (name: string): string => `id-${Object.keys(files).indexOf(name)}`;
  const nameOf = (id: string): string => Object.keys(files)[Number(id.slice(3))];
  const g = {
    childAt: async (_d: string, _f: string, name: string) => (files[name] ? { id: idOf(name), webUrl: `https://x/${name}` } : undefined),
    call: async (method: string, path: string, body?: { values: Cell[][]; fields?: { key: number; ascending: boolean }[] }) => {
      const m = /items\/([^/]+)\/workbook\/worksheets\/([^/]+)\/(.*)$/.exec(path)!;
      const file = nameOf(m[1]);
      const sheet = decodeURIComponent(m[2]);
      const rows = files[file][sheet];
      if (!rows) throw new Error('ItemNotFound');
      if (hooks.before) hooks.before(method, m[3], rows);
      if (method === 'GET' && m[3].indexOf('usedRange') === 0) return { address: `'${sheet}'!A1:Z${rows.length}`, values: rows };
      const a = /address='([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?'/.exec(m[3])!;
      const c0 = colIdx(a[1]);
      const r0 = Number(a[2]) - 1;
      const c1 = a[3] ? colIdx(a[3]) : c0;
      const r1 = a[4] ? Number(a[4]) - 1 : r0;
      if (method === 'GET') {
        const values: Cell[][] = [];
        for (let r = r0; r <= r1; r++) {
          const row: Cell[] = [];
          for (let c = c0; c <= c1; c++) row.push((rows[r] || [])[c] === undefined ? '' : (rows[r] || [])[c]);
          values.push(row);
        }
        return { values };
      }
      if (method === 'PATCH') {
        writes.push({ file, sheet, addr: `${a[1]}${a[2]}`, values: body!.values });
        body!.values.forEach((row, i) => {
          const tgt = rows[r0 + i] || (rows[r0 + i] = []);
          row.forEach((v, j) => (tgt[c0 + j] = v));
        });
        return {};
      }
      if (method === 'POST' && m[3].indexOf('sort/apply') >= 0) {
        if (hooks.failSort) throw new Error('정렬 실패');
        const part = rows.slice(r0, r1 + 1);
        const fields = body!.fields || [];
        part.sort((x, y) => {
          for (const f of fields) {
            const vx = String(x[c0 + f.key]);
            const vy = String(y[c0 + f.key]);
            if (vx !== vy) return (vx < vy ? -1 : 1) * (f.ascending ? 1 : -1);
          }
          return 0;
        });
        rows.splice(r0, part.length, ...part);
        return {};
      }
      return {};
    }
  };
  return { graph: g as unknown as Graph, writes };
}

const roster = (kindName: string, lines: [number, string, string][]): Cell[][] => [ROSTER_HEADERS, ...lines.map(([serial, slot, name]) => [serial, '', kindName, slot, name, ''])];
const teachers = (names: string[]): Cell[][] => [['이름', '이메일', '횟수'], ...names.map((n) => [n, `${n}@x`, ''])];
const requests = (): Cell[][] => [REQUEST_HEADERS];

describe('DutyStore(지도별 엑셀 세 개)', () => {
  const [chapel, lunch, gate] = DUTY_KINDS;
  const make = (): ReturnType<typeof fakeGraph> =>
    fakeGraph({
      [dutyFileOf(chapel)]: { 당번표: roster(chapel.name, [[46364, '감독 1', '김가']]), 선생님: teachers(['김가', '이나']), '변경 요청': requests() },
      [dutyFileOf(lunch)]: { 당번표: roster(lunch.name, [[46364, '지도 1', '박다']]), 선생님: teachers(['박다']), '변경 요청': requests() },
      [dutyFileOf(gate)]: { 당번표: roster(gate.name, [[46365, '정문', '최라']]), 선생님: teachers(['최라', '김가']), '변경 요청': requests() }
    });

  it('세 파일을 합쳐 읽고 지도별 엑셀 주소·선생님을 따로 가진다', async () => {
    const { graph } = make();
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    const b = (await s.load())!;
    expect(b.days.map((d) => d.date)).toEqual(['2026-12-08', '2026-12-09']);
    expect(b.days[0].cells[sk('chapel', '감독 1')]).toBe('김가');
    expect(b.days[0].cells[sk('lunch', '지도 1')]).toBe('박다');
    expect(b.files.gate!.webUrl).toContain(dutyFileOf(gate));
    expect(b.kindTeachers.chapel!.map((t) => t.name)).toEqual(['김가', '이나']);
    expect(b.kindTeachers.lunch!.map((t) => t.name)).toEqual(['박다']);
    expect(s.missing()).toEqual([]);
  });

  it('당번 칸 고치기는 그 지도 파일에만 쓴다', async () => {
    const { graph, writes } = make();
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    await s.setCells({ '2026-12-08': { [sk('lunch', '지도 1')]: '정마' } });
    expect(writes.map((w) => w.file)).toEqual([dutyFileOf(lunch)]);
    expect(s.book!.days[0].cells[sk('lunch', '지도 1')]).toBe('정마');
    expect(s.book!.days[0].cells[sk('chapel', '감독 1')]).toBe('김가');
  });

  it('변경 요청·지도 선생님은 그 지도 파일로 간다', async () => {
    const { graph, writes } = make();
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    await s.addRequest({
      id: 'R1', at: '2026-12-07 10:00', kind: gate.name, date: '2026-12-09', slot: '정문', from: '최라', fromEmail: '', to: '', toEmail: '',
      swapDate: '', reason: '출장', status: '대기', by: '', byAt: '', answer: ''
    });
    expect(writes.pop()!.file).toBe(dutyFileOf(gate));
    expect(s.book!.requests.map((r) => r.id)).toEqual(['R1']);
    await s.writeKindTeachers(chapel, [{ name: '이나', email: '이나@x' }]);
    const w = writes.pop()!;
    expect(w.file).toBe(dutyFileOf(chapel));
    expect(s.book!.kindTeachers.chapel!.map((t) => t.name)).toEqual(['이나']);
  });

  it('없는 지도 파일은 missing으로 알려 주고 그 지도에 쓰면 오류', async () => {
    const { graph } = fakeGraph({
      [dutyFileOf(chapel)]: { 당번표: roster(chapel.name, []), 선생님: teachers([]), '변경 요청': requests() }
    });
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    expect(s.missing().map((k) => k.key)).toEqual(['lunch', 'gate']);
    await expect(s.setCells({ '2026-12-08': { [sk('gate', '정문')]: '최라' } })).rejects.toThrow(dutyFileOf(gate));
  });
});

describe('당번 칸 쓰기: 다시 읽고 (날짜, 지도, 자리)로 찾기(D-1·D-2)', () => {
  const [chapel, lunch] = DUTY_KINDS;
  const K = sk('lunch', '지도 1');
  const files = (): { [name: string]: { [sheet: string]: Cell[][] } } => ({
    [dutyFileOf(lunch)]: {
      당번표: roster(lunch.name, [
        [46364, '지도 1', '박다'],
        [46365, '지도 1', '이나']
      ]),
      선생님: teachers(['박다', '이나', '최라', '정마']),
      '변경 요청': requests()
    }
  });
  const sheetOf = (f: ReturnType<typeof files>): Cell[][] => f[dutyFileOf(lunch)].당번표;

  it('화면을 연 뒤 다른 분이 위에 줄을 더해 행이 밀려도 맞는 날짜 줄에 쓴다', async () => {
    const f = files();
    const { graph } = fakeGraph(f);
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    // 다른 분이 12/7 줄을 맨 위에 넣고 정렬함 → 12/9 줄이 한 칸 밀림
    sheetOf(f).splice(1, 0, [46363, '', lunch.name, '지도 1', '정마', '']);
    const r = await s.setCells({ '2026-12-09': { [K]: '최라' } });
    expect(r.n).toBe(1);
    expect(sheetOf(f).map((x) => x[4])).toEqual(['선생님', '정마', '박다', '최라']);
    expect(s.book!.days.find((d) => d.date === '2026-12-09')!.cells[K]).toBe('최라');
  });

  it('고치는 동안 다른 분이 같은 칸을 바꿨으면 아무것도 쓰지 않고 바뀐 칸을 알린다', async () => {
    const f = files();
    const { graph, writes } = fakeGraph(f);
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    sheetOf(f)[1][4] = '정마';
    let err: unknown;
    try {
      await s.setCells({ '2026-12-08': { [K]: '최라' }, '2026-12-09': { [K]: '박다' } }, { '2026-12-08': { [K]: '박다' }, '2026-12-09': { [K]: '이나' } });
    } catch (e) {
      err = e;
    }
    expect(err).toBeInstanceOf(DutyConflictError);
    const c = (err as DutyConflictError).conflicts;
    expect(c).toEqual([{ date: '2026-12-08', key: K, old: '박다', now: '정마', mine: '최라' }]);
    expect((err as Error).message).toContain('12월 8일');
    expect(writes).toEqual([]);
    // 화면이 최신 표를 보이게 저장소도 다시 읽은 내용
    expect(s.book!.days[0].cells[K]).toBe('정마');
    // 지금 값을 알고 덮어쓰면 된다
    await s.setCells({ '2026-12-08': { [K]: '최라' } }, { '2026-12-08': { [K]: '정마' } });
    expect(sheetOf(f)[1][4]).toBe('최라');
  });

  it('base가 없으면 마지막으로 읽은 값과 비교한다', async () => {
    const f = files();
    const { graph } = fakeGraph(f);
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    sheetOf(f)[2][4] = '정마';
    await expect(s.setCells({ '2026-12-09': { [K]: '최라' } })).rejects.toBeInstanceOf(DutyConflictError);
    expect(sheetOf(f)[2][4]).toBe('정마');
  });

  it('다시 읽은 뒤 쓰기 직전에 줄이 밀리면 그 줄을 덮어쓰지 않고 다시 찾아 쓴다', async () => {
    const f = files();
    let shifted = false;
    const { graph } = fakeGraph(f, {
      before: (method, path, rows) => {
        // 첫 줄 확인(GET range) 바로 앞에 다른 분이 줄을 끼워 넣음
        if (!shifted && method === 'GET' && path.indexOf('range(') === 0) {
          shifted = true;
          rows.splice(1, 0, [46363, '', lunch.name, '지도 1', '정마', '']);
        }
      }
    });
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    await s.setCells({ '2026-12-08': { [K]: '최라' } });
    expect(sheetOf(f).map((x) => x[4])).toEqual(['선생님', '정마', '최라', '이나']);
  });

  it('정렬에 실패해도 숨기지 않고 알린다(칸은 저장됨)', async () => {
    const f = files();
    const { graph } = fakeGraph(f, { failSort: true });
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    const r = await s.setCells({ '2026-12-07': { [K]: '정마' } });
    expect(r.n).toBe(1);
    expect(r.warnings.length).toBe(1);
    expect(r.warnings[0]).toContain('정렬');
    expect(s.book!.days.find((d) => d.date === '2026-12-07')!.cells[K]).toBe('정마');
  });

  it('정렬이 되면 새 줄이 날짜 자리로 간다', async () => {
    const f = files();
    const { graph } = fakeGraph(f);
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    const r = await s.setCells({ '2026-12-07': { [K]: '정마' } });
    expect(r.warnings).toEqual([]);
    expect(sheetOf(f).slice(1).map((x) => x[0])).toEqual([46363, 46364, 46365]);
  });

  it('자리 이름 맞바꾸기(A↔B)는 두 자리를 합치지 않는다(D-4)', async () => {
    const f = {
      [dutyFileOf(chapel)]: {
        당번표: roster(chapel.name, [
          [46364, '감독 1', '김가'],
          [46364, '감독 2', '이나'],
          [46365, '감독 1', '박다']
        ]),
        선생님: teachers(['김가', '이나', '박다']),
        '변경 요청': requests()
      }
    };
    const { graph } = fakeGraph(f);
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    const n = await s.renameSlots(chapel, [
      { from: '감독 1', to: '감독 2' },
      { from: '감독 2', to: '감독 1' }
    ]);
    expect(n).toBe(3);
    const d8 = s.book!.days.find((d) => d.date === '2026-12-08')!;
    const d9 = s.book!.days.find((d) => d.date === '2026-12-09')!;
    expect(d8.cells[sk('chapel', '감독 2')]).toBe('김가');
    expect(d8.cells[sk('chapel', '감독 1')]).toBe('이나');
    expect(d9.cells[sk('chapel', '감독 2')]).toBe('박다');
    expect(d9.cells[sk('chapel', '감독 1')]).toBeUndefined();
    // 임시 이름은 남지 않는다
    expect(f[dutyFileOf(chapel)].당번표.slice(1).map((x) => x[3])).toEqual(['감독 2', '감독 1', '감독 2']);
  });

  it('이어 바꾸기(A→B, B→C)도 섞이지 않는다', async () => {
    const f = {
      [dutyFileOf(chapel)]: {
        당번표: roster(chapel.name, [
          [46364, '감독 1', '김가'],
          [46364, '감독 2', '이나']
        ]),
        선생님: teachers(['김가', '이나']),
        '변경 요청': requests()
      }
    };
    const { graph } = fakeGraph(f);
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    await s.renameSlots(chapel, [
      { from: '감독 1', to: '감독 2' },
      { from: '감독 2', to: '감독 3' }
    ]);
    expect(f[dutyFileOf(chapel)].당번표.slice(1).map((x) => [x[3], x[4]])).toEqual([
      ['감독 2', '김가'],
      ['감독 3', '이나']
    ]);
  });
});

describe('[2회차] 자리 이름 바꾸기 멈춤·이어서 하기·요청 시트·겹치는 이름(R1U-4, D-16)', () => {
  const chapelK = DUTY_KINDS[0];
  const book = (): { [name: string]: { [sheet: string]: Cell[][] } } => ({
    [dutyFileOf(chapelK)]: {
      당번표: roster(chapelK.name, [
        [46364, '감독 1', '김가'],
        [46364, '감독 2', '이나'],
        [46365, '감독 1', '박다'],
        [46365, '감독 9', '정마']
      ]),
      선생님: teachers(['김가', '이나', '박다', '정마']),
      '변경 요청': [REQUEST_HEADERS, ['R1', '', chapelK.name, 46365, '감독 1', '박다', '', '', '', '', '', '대기', '', '', '']]
    }
  });

  it('맞바꾸기가 중간에 멈추면 남은 일을 담은 오류를 주고, 그대로 이어서 하면 끝난다', async () => {
    const f = book();
    let patches = 0;
    let fail = true;
    const { graph } = fakeGraph(f, {
      before: (method, path) => {
        // 당번표 자리 칸 쓰기 세 번째(두 번째 단계 첫 번째)에서 멈춤
        if (fail && method === 'PATCH' && path.indexOf('range(') === 0 && ++patches === 3) throw new Error('429 TooManyRequests');
      }
    });
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    let err: unknown;
    try {
      await s.renameSlots(chapelK, [
        { from: '감독 1', to: '감독 2' },
        { from: '감독 2', to: '감독 1' }
      ]);
    } catch (e) {
      err = e;
    }
    expect(err).toBeInstanceOf(SlotRenameError);
    const left = (err as SlotRenameError).left;
    expect(left.some((x) => x.from.indexOf('~바꾸는 중') === 0)).toBe(true);
    expect((err as Error).message).not.toContain('엑셀에서');
    fail = false;
    await s.renameSlots(chapelK, left);
    expect(f[dutyFileOf(chapelK)].당번표.slice(1).map((x) => [x[3], x[4]])).toEqual([
      ['감독 2', '김가'],
      ['감독 1', '이나'],
      ['감독 2', '박다'],
      ['감독 9', '정마']
    ]);
  });

  it("진행 중인 변경 요청의 자리 이름도 '변경 요청' 시트에서 함께 바꾼다", async () => {
    const f = book();
    const { graph } = fakeGraph(f);
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    await s.renameSlots(chapelK, [{ from: '감독 1', to: '감독 A' }]);
    expect(f[dutyFileOf(chapelK)]['변경 요청'][1][4]).toBe('감독 A');
    expect(s.book!.requests[0].slot).toBe('감독 A');
  });

  it('새 이름이 엑셀에 남은 다른 자리(지운 자리) 이름이면 겹침으로 알린다(맞바꾸기는 괜찮음)', async () => {
    const f = book();
    const { graph } = fakeGraph(f);
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    const days = s.book!.days;
    expect(renameClashes(days, chapelK, [{ from: '감독 1', to: '감독 9' }])).toEqual([{ slot: '감독 9', cells: 1 }]);
    expect(
      renameClashes(days, chapelK, [
        { from: '감독 1', to: '감독 2' },
        { from: '감독 2', to: '감독 1' }
      ])
    ).toEqual([]);
    expect(renameClashes(days, chapelK, [{ from: '감독 1', to: '감독 5' }])).toEqual([]);
  });
});

describe('[2회차] 지도 파일 하나를 읽지 못해도 나머지는 보인다(D-13)', () => {
  const [chapel, lunch, gate] = DUTY_KINDS;
  const files = (): { [name: string]: { [sheet: string]: Cell[][] } } => ({
    [dutyFileOf(chapel)]: { 당번표: roster(chapel.name, [[46364, '감독 1', '김가']]), 선생님: teachers(['김가']), '변경 요청': requests() },
    // 중식지도 파일은 있는데 당번표 시트를 읽지 못함
    [dutyFileOf(lunch)]: { 선생님: teachers(['박다']), '변경 요청': requests() },
    [dutyFileOf(gate)]: { 당번표: roster(gate.name, [[46365, '정문', '최라']]), 선생님: teachers(['최라']), '변경 요청': requests() }
  });

  it('load는 그대로 던지고, loadSome은 읽은 지도만 돌려주며 못 읽은 지도를 failed에 둔다', async () => {
    const s = new DutyStore(fakeGraph(files()).graph, { driveId: 'd', folderId: 'f' });
    await expect(s.load()).rejects.toThrow();
    const b = (await s.loadSome())!;
    expect(b.days.map((d) => d.date)).toEqual(['2026-12-08', '2026-12-09']);
    expect(s.failed.map((f) => f.kind.key)).toEqual([lunch.key]);
    // 못 읽은 지도는 '없는 지도'가 아니다(새로 만들라고 하지 않음)
    expect(s.missing()).toEqual([]);
  });

  it('모두 읽지 못하면 loadSome도 던진다', async () => {
    const f = files();
    Object.keys(f).forEach((k) => delete f[k]['당번표']);
    const s = new DutyStore(fakeGraph(f).graph, { driveId: 'd', folderId: 'f' });
    await expect(s.loadSome()).rejects.toThrow();
  });
});
