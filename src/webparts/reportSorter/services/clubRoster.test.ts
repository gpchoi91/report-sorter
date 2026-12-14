import { clubMembersOf, planClubCells, readClubColumn, studentClubRoster } from './clubRoster';
import { DEFAULT_CONFIG } from './config';
import type { Graph } from './graph';

const HEAD = ['학번', '학년', '반', '번호', '이름', '계정', '동아리', '비고'];

describe('동아리 칸: 학생 통합 자료 학생 시트 읽기', () => {
  it('학번·이름·동아리 칸을 읽고, 빈 계정·빈 동아리 학생도 줄로 남긴다', () => {
    const c = readClubColumn([HEAD, ['10101', 1, 1, 1, '가', 'a@x', '축구부', ''], ['10102', 1, 1, 2, '나', '', '', '전입'], ['10103', 1, 1, 3, '다', '', '축구부, 독서부', '']])!;
    expect(c.col).toBe(6);
    expect(c.list.map((r) => [r.row, r.id, r.name, r.club])).toEqual([
      [2, '10101', '가', '축구부'],
      [3, '10102', '나', ''],
      [4, '10103', '다', '축구부, 독서부']
    ]);
    expect(clubMembersOf(c.list)).toEqual([
      { id: '10101', name: '가', club: '축구부' },
      { id: '10103', name: '다', club: '축구부' },
      { id: '10103', name: '다', club: '독서부' }
    ]);
  });

  it('학번 칸이 없으면 학년·반·번호로, 동아리 열이 없으면 col -1', () => {
    const c = readClubColumn([['학년', '반', '번호', '성명'], [2, 3, 4, '라']])!;
    expect(c.col).toBe(-1);
    expect(c.list[0].id).toBe('20304');
  });

  it('머리글이 없으면 undefined', () => {
    expect(readClubColumn([['아무', '것']])).toBeUndefined();
  });
});

describe('동아리 칸: 쓸 칸 계산', () => {
  const list = [
    { row: 2, id: '10101', name: '김가', club: '축구부' },
    { row: 3, id: '10102', name: '김가', club: '' },
    { row: 4, id: '10103', name: '이나', club: '' },
    // 전출 뒤 같은 학번으로 전입한 학생(두 줄)
    { row: 5, id: '10104', name: '박다', club: '' },
    { row: 6, id: '10104', name: '최라', club: '' }
  ];
  it('학번으로 찾고, 동명이인은 학번이 달라 섞이지 않는다', () => {
    const p = planClubCells(list, [
      { id: '10101', name: '김가', club: '축구부' },
      { id: '10102', name: '김가', club: '독서부' }
    ]);
    expect(p.missing).toEqual([]);
    expect(p.changes.map((c) => [c.row.row, c.text])).toEqual([[3, '독서부']]);
  });
  it('같은 학번이 두 줄이면 이름까지 같은 줄에만 쓴다', () => {
    const p = planClubCells(list, [{ id: '10104', name: '최라', club: '미술부' }]);
    expect(p.changes.map((c) => [c.row.row, c.text])).toEqual([
      [2, ''],
      [6, '미술부']
    ]);
  });
  it('학번은 같은데 이름이 다르면 쓰지 않고 mismatch(이름만으로는 찾지 않음)', () => {
    const p = planClubCells(list, [{ id: '10103', name: '김가', club: '축구부' }]);
    expect(p.missing).toEqual([]);
    expect(p.mismatch).toEqual([{ id: '10103', name: '김가', club: '축구부' }]);
    expect(p.changes.map((c) => c.row.row)).toEqual([2]);
  });
  it('학번·이름이 같은 줄이 둘이면 둘 다 쓰고, 이름이 다른 두 줄인 학번은 dupIds', () => {
    const two = [
      { row: 2, id: '10101', name: '김가', club: '' },
      { row: 3, id: '10101', name: '김 가', club: '' },
      { row: 4, id: '10104', name: '박다', club: '' },
      { row: 5, id: '10104', name: '최라', club: '' }
    ];
    const p = planClubCells(two, [
      { id: '10101', name: '김가', club: '축구부' },
      { id: '10104', name: '최라', club: '미술부' }
    ]);
    expect(p.changes.map((c) => [c.row.row, c.text])).toEqual([
      [2, '축구부'],
      [3, '축구부'],
      [5, '미술부']
    ]);
    expect(p.dupIds).toEqual(['10104']);
  });
  it('두 동아리는 한 칸에 쉼표로 잇고, 순서만 같은 칸은 바꾸지 않는다', () => {
    const p = planClubCells([{ row: 2, id: '10101', name: '김가', club: '축구부,독서부' }], [
      { id: '10101', name: '김가', club: '축구부' },
      { id: '10101', name: '김가', club: '독서부' }
    ]);
    expect(p.changes).toEqual([]);
  });
});

/** usedRange 읽기와 range PATCH(와 시트 보호)만 흉내 내는 Graph */
function fakeGraph(
  rows: (string | number)[][],
  opt: { protected?: boolean; patchStatus?: number; unprotectError?: Error; beforeFirstPatch?: (rows: (string | number)[][]) => void } = {}
): { graph: Graph; patches: { addr: string; values: string[][] }[]; rows: (string | number)[][]; log: string[] } {
  const patches: { addr: string; values: string[][] }[] = [];
  const log: string[] = [];
  let prot = !!opt.protected;
  const g = {
    getItemByPath: async () => ({ id: 'item' }),
    resolveShare: async () => ({ id: 'item', driveId: 'd' }),
    call: async (method: string, path: string, body?: { values: string[][] }) => {
      if (method === 'GET' && /worksheets\?\$select/.test(path)) return { value: [{ id: 'w1', name: '작성 방법' }, { id: 'w2', name: '학생 ' }] };
      if (method === 'GET' && path.indexOf('usedRange') >= 0) return { address: "'학생 '!A1:H9", values: rows.map((r) => r.slice()) };
      if (/\/protection$/.test(path)) return { protected: prot, options: { allowFormatCells: true } };
      if (/\/protection\/unprotect$/.test(path)) {
        log.push('unprotect');
        if (opt.unprotectError) throw opt.unprotectError;
        prot = false;
        return {};
      }
      if (/\/protection\/protect$/.test(path)) {
        log.push(`protect ${JSON.stringify(body)}`);
        prot = true;
        return {};
      }
      if (method === 'PATCH') {
        if (opt.patchStatus) throw Object.assign(new Error('거부'), { status: opt.patchStatus });
        if (opt.beforeFirstPatch) {
          opt.beforeFirstPatch(rows);
          opt.beforeFirstPatch = undefined;
        }
        log.push(`patch ${prot ? '보호중' : '풀림'}`);
        const m = /range\(address='G(\d+):G(\d+)'\)/.exec(path)!;
        patches.push({ addr: `G${m[1]}:G${m[2]}`, values: body!.values });
        body!.values.forEach((v, i) => {
          const r = (rows[Number(m[1]) - 1 + i] = rows[Number(m[1]) - 1 + i] || []);
          r[6] = v[0];
        });
        return {};
      }
      throw new Error(`모르는 요청 ${method} ${path}`);
    }
  };
  return { graph: g as unknown as Graph, patches, rows, log };
}

describe('동아리 칸: 학생 통합 자료에 쓰기', () => {
  const data = { rosterDriveId: 'd', settings: {} } as never;
  const sheet = (): (string | number)[][] => [HEAD, ['10101', 1, 1, 1, '가', '', '', ''], ['10102', 1, 1, 2, '나', '', '축구부', ''], ['10103', 1, 1, 3, '다', '', '', '']];

  it('시트 이름에 공백이 있어도 찾고, 바뀐 칸만 쓴다(이어진 줄은 한 번에)', async () => {
    const f = fakeGraph(sheet());
    const r = studentClubRoster(f.graph, DEFAULT_CONFIG, data, new Date(2026, 5, 1));
    expect(r.year).toBe(2026);
    const base = await r.read();
    expect(base.sheet).toBe('학생 ');
    const w = await r.write(base, [
      { id: '10101', name: '가', club: '독서부' },
      { id: '10102', name: '나', club: '축구부' },
      { id: '10103', name: '다', club: '=수식' }
    ]);
    expect(w.changed).toBe(2);
    expect(f.patches).toEqual([
      { addr: 'G2:G2', values: [['독서부']] },
      { addr: 'G4:G4', values: [["'=수식"]] }
    ]);
  });

  it('읽은 뒤 다른 곳에서 그 칸을 고쳤으면 쓰지 않는다', async () => {
    const f = fakeGraph(sheet());
    const r = studentClubRoster(f.graph, DEFAULT_CONFIG, data, new Date(2026, 5, 1));
    const base = await r.read();
    f.rows[1][6] = '미술부';
    await expect(r.write(base, [{ id: '10101', name: '가', club: '독서부' }])).rejects.toThrow('그사이');
    expect(f.patches).toEqual([]);
  });

  it('확인과 쓰기 사이에 줄이 끼어들면 쓴 칸을 되돌리고 알린다(검토 3회차 Z9)', async () => {
    // 확인 뒤, 쓰기 직전에 실행기가 2번 줄 앞에 전입생 줄을 넣음
    const f = fakeGraph(sheet(), { beforeFirstPatch: (rows) => rows.splice(1, 0, ['10109', 1, 1, 9, '전입', '', '', '']) });
    const r = studentClubRoster(f.graph, DEFAULT_CONFIG, data, new Date(2026, 5, 1));
    const base = await r.read();
    await expect(
      r.write(base, [
        { id: '10101', name: '가', club: '독서부' },
        { id: '10102', name: '나', club: '농구부' }
      ])
    ).rejects.toThrow('그사이');
    // 칸은 쓰기 전과 같다(전입생 빈 칸, 가 빈 칸, 나 축구부)
    expect(f.rows.slice(1, 5).map((x) => x[6])).toEqual(['', '', '축구부', '']);
  });

  it('시트에 없는 학생이 있으면 아무것도 쓰지 않는다(skipMissing이면 찾은 학생만)', async () => {
    const f = fakeGraph(sheet());
    const r = studentClubRoster(f.graph, DEFAULT_CONFIG, data, new Date(2026, 5, 1));
    const base = await r.read();
    const want = [
      { id: '10101', name: '가', club: '독서부' },
      { id: '10102', name: '나', club: '축구부' },
      { id: '20101', name: '전입', club: '축구부' }
    ];
    await expect(r.write(base, want)).rejects.toThrow('20101');
    expect(f.patches).toEqual([]);
    const w = await r.write(base, want, { skipMissing: true });
    expect(w.missing.map((m) => m.id)).toEqual(['20101']);
    expect(f.patches).toEqual([{ addr: 'G2:G2', values: [['독서부']] }]);
  });

  it('이름이 다른 학생은 학번을 알리고 쓰지 않는다(이름은 알리지 않음)', async () => {
    const f = fakeGraph(sheet());
    const r = studentClubRoster(f.graph, DEFAULT_CONFIG, data, new Date(2026, 5, 1));
    const base = await r.read();
    const e = await r.write(base, [{ id: '10103', name: '라', club: '축구부' }]).catch((x: Error) => x);
    expect((e as Error).message).toContain('10103');
    expect((e as Error).message).not.toContain('라,');
    expect(f.patches).toEqual([]);
    const w = await r.write(base, [{ id: '10103', name: '라', club: '축구부' }], { skipMissing: true });
    expect(w.mismatch.map((m) => m.id)).toEqual(['10103']);
  });

  it('보호된 시트는 잠깐 풀고 쓴 뒤 같은 설정으로 다시 건다', async () => {
    const f = fakeGraph(sheet(), { protected: true });
    const r = studentClubRoster(f.graph, DEFAULT_CONFIG, data, new Date(2026, 5, 1));
    const base = await r.read();
    await r.write(base, [
      { id: '10101', name: '가', club: '독서부' },
      { id: '10102', name: '나', club: '축구부' }
    ]);
    expect(f.log).toEqual(['unprotect', 'patch 풀림', 'protect {"options":{"allowFormatCells":true}}']);
  });

  it('편집 권한이 없으면(403) 권한 안내로 알린다', async () => {
    const f = fakeGraph(sheet(), { patchStatus: 403 });
    const r = studentClubRoster(f.graph, DEFAULT_CONFIG, data, new Date(2026, 5, 1));
    const base = await r.read();
    await expect(r.write(base, [{ id: '10101', name: '가', club: '독서부' }])).rejects.toThrow('편집 권한');
  });

  it("동아리 열이 없으면 읽기는 알림과 함께 비워 보이고, 쓰기는 막는다", async () => {
    const f = fakeGraph([['학번', '이름'], ['10101', '가']]);
    const r = studentClubRoster(f.graph, DEFAULT_CONFIG, data, new Date(2026, 5, 1));
    const base = await r.read();
    expect(base.members).toEqual([]);
    expect(base.warnings.join(' ')).toContain("'동아리' 열");
    await expect(r.write(base, [{ id: '10101', name: '가', club: '축구부' }])).rejects.toThrow("'동아리' 열");
  });

  it('보호를 풀 권한이 없으면(403) 암호 안내가 아니라 편집 권한 안내, 암호(400)면 암호 안내(검토 2회차 Y6)', async () => {
    const w = [{ id: '10101', name: '가', club: '독서부' }];
    const f403 = fakeGraph(sheet(), { protected: true, unprotectError: Object.assign(new Error('거부'), { status: 403 }) });
    const r403 = studentClubRoster(f403.graph, DEFAULT_CONFIG, data, new Date(2026, 5, 1));
    const e403 = (await r403.write(await r403.read(), w).catch((x: Error) => x)) as Error;
    expect(e403.message).toContain('편집 권한');
    expect(e403.message).not.toContain('암호');
    const f400 = fakeGraph(sheet(), { protected: true, unprotectError: Object.assign(new Error('암호'), { status: 400 }) });
    const r400 = studentClubRoster(f400.graph, DEFAULT_CONFIG, data, new Date(2026, 5, 1));
    await expect(r400.write(await r400.read(), w)).rejects.toThrow('암호로 보호');
    // 테스트 보호(testGuard)는 그 안내 그대로
    const tg = Object.assign(new Error('테스트 폴더 밖이라 막았습니다'), { status: 403, code: 'testGuard' });
    const ftg = fakeGraph(sheet(), { protected: true, unprotectError: tg });
    const rtg = studentClubRoster(ftg.graph, DEFAULT_CONFIG, data, new Date(2026, 5, 1));
    await expect(rtg.write(await rtg.read(), w)).rejects.toBe(tg);
  });

  it('기록이 없어도 학생 통합 자료 수강 시트가 지난 학년도면 시트 학년도는 지난 학년도(검토 2회차 Y1)', () => {
    const f = fakeGraph(sheet());
    const r = studentClubRoster(f.graph, DEFAULT_CONFIG, { rosterDriveId: 'd', settings: {}, rosterYear: 2026 } as never, new Date(2027, 2, 10));
    expect(r.year).toBe(2026);
    // 기록도 수강 학년도도 없으면 3월에는 아직 지난 학년도 명단일 수 있다고 본다(검토 3회차 Z11), 5월부터는 지금 학년도
    const r2 = studentClubRoster(f.graph, DEFAULT_CONFIG, { rosterDriveId: 'd', settings: {} } as never, new Date(2027, 2, 10));
    expect(r2.year).toBe(2026);
    const r3 = studentClubRoster(f.graph, DEFAULT_CONFIG, { rosterDriveId: 'd', settings: {} } as never, new Date(2027, 4, 10));
    expect(r3.year).toBe(2027);
  });

  it('3·4월에 아직 새 명단을 올리지 않았으면 시트 학년도는 지난 학년도', () => {
    const f = fakeGraph(sheet());
    const settings = { newYear: { history: [{ year: 2026, status: 'done', parts: ['학생 명단'] }] } };
    const r = studentClubRoster(f.graph, DEFAULT_CONFIG, { rosterDriveId: 'd', settings } as never, new Date(2027, 2, 10));
    expect(r.year).toBe(2026);
  });
});
