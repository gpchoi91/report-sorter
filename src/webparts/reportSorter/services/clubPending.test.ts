// exceljs가 쓰는 uuid(ESM)를 jest에서 대신한다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { IClubRoster, IClubRosterRead, IClubSheetRow, clubMembersOf, planClubCells } from './clubRoster';
import { loadExcelJS } from './excelSplit';
import { Graph } from './graph';
import {
  clubSaveCountText,
  clubSaveCounts,
  clubSaveTone,
  clubSnapshotMembers,
  editClubs,
  importClubFile,
  markClubFileImported,
  mergeClubs,
  nextClubPending,
  onlyIds,
  readClubs,
  saveClubSnapshot
} from './myClassStore';
import { IStoreLocation } from './store';

// 학기 중 동아리 저장: 학생 시트에 줄이 없는 학생(전입생)은 대기에 두고, 줄이 생기면 저절로 넣는다

const Y = 2026;
const LOC: IStoreLocation = { driveId: 'd', path: '설정' } as IStoreLocation;
const PENDING = `우리 반/${Y}학년도/동아리 대기.json`;
const MEMBER = `우리 반/${Y}학년도/학생 동아리 편성.xlsx`;
const LIST = `우리 반/${Y}학년도/동아리 목록.xlsx`;

/** 앱 설정 폴더 파일만 흉내 내는 Graph(경로 → 내용) */
function settingsGraph(files: Record<string, ArrayBuffer>, log: string[]): Graph {
  const ids: string[] = Object.keys(files);
  const idOf = (rel: string): string => {
    if (ids.indexOf(rel) < 0) ids.push(rel);
    return `i${ids.indexOf(rel)}`;
  };
  const relOf = (id: string): string => ids[Number(id.slice(1))];
  const g = {
    async getItemByPath(_d: string, path: string): Promise<unknown> {
      const rel = path.slice('설정/'.length);
      return files[rel] ? { id: idOf(rel), name: rel.split('/').pop(), eTag: `e-${rel}` } : undefined;
    },
    async downloadItem(it: { id: string }): Promise<ArrayBuffer> {
      return files[relOf(it.id)];
    },
    async upload(_d: string, path: string, buf: ArrayBuffer, conflict?: string): Promise<unknown> {
      let rel = path.slice('설정/'.length);
      if (files[rel] && conflict === 'fail') throw Object.assign(new Error('있음'), { status: 409 });
      if (files[rel] && conflict === 'rename') rel = rel.replace(/\.xlsx$/, ' 1.xlsx');
      log.push(`새 파일 ${rel}`);
      files[rel] = buf;
      return { id: idOf(rel), name: rel.split('/').pop() };
    },
    async call(method: string, url: string, body?: ArrayBuffer): Promise<unknown> {
      const m = /\/items\/(i\d+)\/content$/.exec(url);
      if (method === 'PUT' && m) {
        log.push(`덮어씀 ${relOf(m[1])}`);
        files[relOf(m[1])] = body!;
        return {};
      }
      throw new Error(`모르는 요청 ${method} ${url}`);
    }
  };
  return g as unknown as Graph;
}

/** 학생 시트 동아리 칸(메모리) */
function memRoster(rows: IClubSheetRow[], log: string[]): IClubRoster {
  const read = async (): Promise<IClubRosterRead> => ({
    members: clubMembersOf(rows),
    warnings: [],
    rows: rows.map((r) => ({ ...r })),
    sheet: '학생',
    col: 6,
    driveId: 'd',
    itemId: 'f'
  });
  return {
    year: Y,
    read,
    write: async (base, members, opts) => {
      const p = planClubCells(base.rows, members);
      if ((p.missing.length || p.mismatch.length) && !(opts && opts.skipMissing)) throw new Error('찾지 못한 학생');
      log.push(`동아리 칸 ${p.changes.length}칸`);
      p.changes.forEach((c) => (rows.find((r) => r.row === c.row.row)!.club = c.text));
      return { changed: p.changes.length, missing: p.missing, mismatch: p.mismatch, dupIds: p.dupIds };
    }
  };
}

const utf8 = (o: unknown): ArrayBuffer => {
  const b = Buffer.from(JSON.stringify(o), 'utf8');
  return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
};
const json = (buf: ArrayBuffer): { members: { id: string; name: string; club: string }[] } => JSON.parse(Buffer.from(buf).toString('utf8'));

async function memberBook(rows: string[][]): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('학생 동아리');
  ws.addRow(['학번', '이름', '동아리명']);
  rows.forEach((r) => ws.addRow(r));
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

const sheet = (): IClubSheetRow[] => [
  { row: 2, id: '10101', name: '가', club: '' },
  { row: 3, id: '10102', name: '나', club: '독서부' }
];

describe('동아리 저장: 학생 시트에 없는 학생은 대기에', () => {
  it('미리 보기는 대기에 둘 학생을 알려 주고 아무것도 쓰지 않는다', async () => {
    const log: string[] = [];
    const files: Record<string, ArrayBuffer> = {};
    const up = [
      { id: '10101', name: '가', club: '축구부', teachers: [] },
      { id: '10199', name: '전입', club: '축구부', teachers: [] }
    ];
    const r = await mergeClubs(settingsGraph(files, log), LOC, Y, up, memRoster(sheet(), log), true);
    expect(r.saved).toBe(false);
    expect(r.pending.map((m) => m.id)).toEqual(['10199']);
    expect(log).toEqual([]);
  });

  it('찾은 학생은 칸에 쓰고, 없는 학생은 대기 파일에 두며, 동아리 목록을 칸보다 먼저 쓴다', async () => {
    const log: string[] = [];
    const files: Record<string, ArrayBuffer> = {};
    const rows = sheet();
    const up = [
      { id: '10101', name: '가', club: '축구부', teachers: [] },
      { id: '10199', name: '전입', club: '축구부', teachers: [] }
    ];
    const r = await mergeClubs(settingsGraph(files, log), LOC, Y, up, memRoster(rows, log), false, [{ club: '축구부', teachers: [{ name: '김' }], place: '운동장' }]);
    expect(r.saved).toBe(true);
    expect(r.pending.map((m) => m.id)).toEqual(['10199']);
    expect(rows[0].club).toBe('축구부');
    // 순서: 동아리 목록 → 동아리 칸 → 대기
    expect(log).toEqual([`새 파일 ${LIST}`, '동아리 칸 1칸', `새 파일 ${PENDING}`]);
    expect(json(files[PENDING]).members).toEqual([{ id: '10199', name: '전입', club: '축구부' }]);
  });

  it('대기 중인 학생 줄이 학생 시트에 생기면 읽을 때 빈 칸에 넣고 대기에서 뺀다', async () => {
    const log: string[] = [];
    const files: Record<string, ArrayBuffer> = { [PENDING]: utf8({ members: [{ id: '10199', name: '전입', club: '축구부' }, { id: '10198', name: '라마', club: '독서부' }] }) };
    const rows = sheet().concat([{ row: 4, id: '10199', name: '전입', club: '' }]);
    const d = await readClubs(settingsGraph(files, log), LOC, Y, memRoster(rows, log), { applyPending: true });
    expect(rows[2].club).toBe('축구부');
    expect(json(files[PENDING]).members.map((m) => m.id)).toEqual(['10198']);
    expect(d!.pending!.map((m) => m.id)).toEqual(['10198']);
    expect(d!.warnings.join(' ')).toContain('대기 중이던 학생 1명');
    // 알림에는 이름을 넣지 않는다
    expect(d!.warnings.join(' ')).not.toContain('라마');
  });

  it('applyPending이 아니면(미리 보기 등) 대기만 읽고 칸은 그대로 둔다', async () => {
    const log: string[] = [];
    const files: Record<string, ArrayBuffer> = { [PENDING]: utf8({ members: [{ id: '10199', name: '전입', club: '축구부' }] }) };
    const rows = sheet().concat([{ row: 4, id: '10199', name: '전입', club: '' }]);
    const d = await readClubs(settingsGraph(files, log), LOC, Y, memRoster(rows, log));
    expect(rows[2].club).toBe('');
    expect(d!.pending!.length).toBe(1);
    expect(log).toEqual([]);
  });

  it('학번은 있는데 이름이 다른 학생은 넣지 않고 skipped로 알린다', async () => {
    const log: string[] = [];
    const r = await editClubs(settingsGraph({}, log), LOC, Y, [{ id: '10101', name: '다른', mode: 'set', clubs: ['축구부'] }], memRoster(sheet(), log));
    expect(r.skipped.map((m) => m.id)).toEqual(['10101']);
    expect(r.pending).toEqual([]);
  });

  it('학생 줄의 쉼표는 여러 동아리로 나눠 받고, 동아리 목록 이름의 쉼표만 막는다(검토 2회차 Y10)', async () => {
    const log: string[] = [];
    const rows = sheet();
    const up = [{ id: '10101', name: '가', club: '축구부，농구부', teachers: [] }];
    const r = await mergeClubs(settingsGraph({}, log), LOC, Y, up, memRoster(rows, log), false);
    expect(r.saved).toBe(true);
    expect(rows[0].club).toBe('축구부, 농구부');
    const log2: string[] = [];
    await expect(
      mergeClubs(settingsGraph({}, log2), LOC, Y, [], memRoster(sheet(), log2), false, [{ club: '축구，농구', teachers: [], place: '' }])
    ).rejects.toThrow('쉼표');
    expect(log2).toEqual([]);
  });

  it('대기 학생 줄이 이름이 다르게 생겨도 다른 학생을 저장할 때 대기에서 빼지 않고 알린다(검토 2회차 Y9)', async () => {
    const log: string[] = [];
    const files: Record<string, ArrayBuffer> = { [PENDING]: utf8({ members: [{ id: '10199', name: '전입', club: '축구부' }] }) };
    const rows = sheet().concat([{ row: 4, id: '10199', name: '다른이름', club: '' }]);
    const graph = settingsGraph(files, log);
    const r = await editClubs(graph, LOC, Y, [{ id: '10101', name: '가', mode: 'set', clubs: ['미술부'] }], memRoster(rows, log));
    expect(r.saved).toBe(true);
    expect(rows[0].club).toBe('미술부');
    expect(rows[2].club).toBe('');
    expect(json(files[PENDING]).members.map((m) => m.id)).toEqual(['10199']);
    const d = await readClubs(graph, LOC, Y, memRoster(rows, log));
    expect(d!.pendingMismatch!.map((m) => m.id)).toEqual(['10199']);
    expect(d!.warnings.join(' ')).toContain('이름이 달라 동아리 칸에 넣지 않은');
    // 고치는 화면에서 그 학생 동아리를 빼면(명시적으로 버림) 그때 대기에서 뺀다
    await editClubs(graph, LOC, Y, [{ id: '10199', name: '전입', mode: 'set', clubs: [] }], memRoster(rows, log));
    expect(json(files[PENDING]).members).toEqual([]);
  });

  it('읽기만 하는 곳도 줄이 생긴 대기 학생 동아리를 결과에 넣어 보이고, try는 한 번만 칸에 넣는다(검토 2회차 Y13)', async () => {
    const log: string[] = [];
    const files: Record<string, ArrayBuffer> = { [PENDING]: utf8({ members: [{ id: '10199', name: '전입', club: '축구부' }] }) };
    const rows = sheet().concat([{ row: 4, id: '10199', name: '전입', club: '' }]);
    const graph = settingsGraph(files, log);
    const ro = await readClubs(graph, LOC, Y, memRoster(rows, log));
    expect(ro!.list.some((x) => x.id === '10199' && x.club === '축구부')).toBe(true);
    expect(ro!.members.some((x) => x.id === '10199')).toBe(false);
    expect(log).toEqual([]);
    const t1 = await readClubs(graph, LOC, Y, memRoster(rows, log), { applyPending: 'try' });
    expect(rows[2].club).toBe('축구부');
    expect(t1!.list.some((x) => x.id === '10199' && x.club === '축구부')).toBe(true);
    expect(json(files[PENDING]).members).toEqual([]);
    // 같은 대기로는 이 창에서 다시 해 보지 않는다
    const files2: Record<string, ArrayBuffer> = { [PENDING]: utf8({ members: [{ id: '10199', name: '전입', club: '축구부' }] }) };
    const rows2 = sheet().concat([{ row: 4, id: '10199', name: '전입', club: '' }]);
    const log2: string[] = [];
    await readClubs(settingsGraph(files2, log2), LOC, Y, memRoster(rows2, log2), { applyPending: 'try' });
    expect(log2).toEqual([]);
  });
});

describe('동아리: 앱 설정 폴더 파일에만 있는 학생 가져오기', () => {
  it('칸이 빈 학생만 알리고, 가져오면 그 칸에 넣는다(칸에 있는 동아리가 이김)', async () => {
    const log: string[] = [];
    const files: Record<string, ArrayBuffer> = { [MEMBER]: await memberBook([['10101', '가', '미술부'], ['10102', '나', '농구부'], ['10197', '없음', '축구부']]) };
    const rows = sheet();
    const graph = settingsGraph(files, log);
    const d = await readClubs(graph, LOC, Y, memRoster(rows, log));
    // 10102는 칸에 동아리가 있어 알리지 않고, 10197은 학생 시트에 줄이 없어 수만 센다(단추 없음)
    expect(d!.fileOnly!.map((m) => m.id).sort()).toEqual(['10101']);
    expect(d!.fileOnlyAbsent).toBe(1);
    expect(d!.warnings.join(' ')).toContain('동아리 칸으로 가져오기');
    const r = await importClubFile(graph, LOC, Y, memRoster(rows, log));
    expect(rows[0].club).toBe('미술부');
    expect(rows[1].club).toBe('독서부');
    expect(r.added).toBe(1);
    expect(r.skipped).toEqual([]);
    expect(r.absent).toBe(1);
    // 한 번 가져오면 표시를 남기고(이름 없이) 같은 파일로는 다시 알리지 않는다. 관리자가 칸을 비워도 되살리지 않는다(검토 2회차 Y8)
    const mark = Buffer.from(files[`우리 반/${Y}학년도/동아리 칸으로 옮김.json`]).toString('utf8');
    expect(mark).not.toContain('가');
    rows[0].club = '';
    const d2 = await readClubs(graph, LOC, Y, memRoster(rows, log));
    expect(d2!.fileOnly).toEqual([]);
    expect(d2!.fileOnlyAbsent).toBe(0);
    expect(files[MEMBER]).toBeDefined();
  });
  it('지난 학년도 옮겨 두기는 파일에만 있는 학생도 넣고, 표시가 있으면 칸만 쓴다(검토 3회차 Z1·Z2)', async () => {
    const log: string[] = [];
    const files: Record<string, ArrayBuffer> = { [MEMBER]: await memberBook([['10101', '가', '미술부'], ['10102', '나', '농구부'], ['10197', '없음', '축구부']]) };
    const graph = settingsGraph(files, log);
    const s1 = await clubSnapshotMembers(graph, LOC, Y, sheet());
    // 10101(칸 빔)은 파일 것을 넣고, 10102는 칸이 이기며, 줄 없는 10197은 넣지 않는다
    expect(s1.fileOnly).toBe(1);
    expect(s1.members.map((m) => `${m.id}:${m.club}`).sort()).toEqual(['10101:미술부', '10102:독서부']);
    // 칸이 모두 비었으면 아무것도 옮기지 않는다(파일은 그대로)
    const empty = sheet().map((r) => ({ ...r, club: '' }));
    expect((await clubSnapshotMembers(graph, LOC, Y, empty)).members).toEqual([]);
    // 칸이 그 학년도 기준이 되면 표시를 남기고, 같은 파일이면 다시 쓰지 않는다
    expect(await markClubFileImported(graph, LOC, Y)).toBe(true);
    expect(await markClubFileImported(graph, LOC, Y)).toBe(false);
    const s2 = await clubSnapshotMembers(graph, LOC, Y, sheet());
    expect(s2.fileOnly).toBe(0);
    expect(s2.members.map((m) => m.id)).toEqual(['10102']);
    const d = await readClubs(graph, LOC, Y, memRoster(sheet(), log));
    expect(d!.fileOnly).toEqual([]);
    // 파일이 바뀌면 표시가 맞지 않아 다시 알린다
    files[MEMBER] = await memberBook([['10101', '가', '방송부']]);
    expect((await clubSnapshotMembers(graph, LOC, Y, sheet())).fileOnly).toBe(1);
    expect(Object.keys(files)).toContain(MEMBER);
    // 파일이 없으면 표시를 쓰지 않는다
    expect(await markClubFileImported(settingsGraph({}, log), LOC, Y)).toBe(false);
  });
});

describe('동아리: 새 학년도 전에 지난 학생 시트 동아리 옮겨 두기', () => {
  it('없으면 만들고, 같으면 쓰지 않고, 다르면 복사해 둔 뒤 덮어쓴다', async () => {
    const log: string[] = [];
    const files: Record<string, ArrayBuffer> = {};
    const graph = settingsGraph(files, log);
    const members = [{ id: '10101', name: '가', club: '미술부' }];
    expect(await saveClubSnapshot(graph, LOC, Y, members, '바꾸기 전')).toEqual({ wrote: true, copy: undefined });
    expect(log).toEqual([`새 파일 ${MEMBER}`]);
    expect(await saveClubSnapshot(graph, LOC, Y, members, '바꾸기 전')).toEqual({ wrote: false });
    const r = await saveClubSnapshot(graph, LOC, Y, [{ id: '10101', name: '가', club: '농구부' }], '바꾸기 전');
    expect(r.wrote).toBe(true);
    expect(r.copy).toBe('학생 동아리 편성(바꾸기 전).xlsx');
    expect(log.slice(1)).toEqual([`새 파일 우리 반/${Y}학년도/학생 동아리 편성(바꾸기 전).xlsx`, `덮어씀 ${MEMBER}`]);
  });
});

describe('동아리 저장 결과는 요청한 학번만 센다(검토 4회차 D10)', () => {
  it('다른 학생의 대기가 남아 있어도 이번 저장 결과에는 넣지 않는다', async () => {
    const log: string[] = [];
    const files: Record<string, ArrayBuffer> = { [PENDING]: utf8({ members: [{ id: '10140', name: '남', club: '축구부' }] }) };
    const rows = sheet();
    const r = await editClubs(settingsGraph(files, log), LOC, Y, [{ id: '10101', name: '가', mode: 'set', clubs: ['미술부'] }], memRoster(rows, log));
    expect(r.saved).toBe(true);
    expect(r.pending).toEqual([]);
    expect(json(files[PENDING]).members.map((m) => m.id)).toEqual(['10140']);
    const c = clubSaveCounts(r, ['10101']);
    expect(c).toEqual({ put: 1, pending: 0, skipped: 0 });
    expect(clubSaveTone(c)).toBe('success');
  });

  it('적음·대기·못 넣음을 나눠 세고 색을 정한다', () => {
    const sv = {
      pending: [{ id: '10199', name: '전입', club: '축구부' }, { id: '10199', name: '전입', club: '미술부' }, { id: '10140', name: '남', club: '축구부' }],
      skipped: [{ id: '10102', name: '다른', club: '축구부' }],
      dupIds: ['10102', '10150']
    };
    const mine = onlyIds(sv, ['10101', '10199', '10102']);
    expect(mine.pending.map((m) => m.id)).toEqual(['10199', '10199']);
    expect(mine.dupIds).toEqual(['10102']);
    const c = clubSaveCounts(sv, ['10101', '10199', '10102']);
    expect(c).toEqual({ put: 1, pending: 1, skipped: 1 });
    expect(clubSaveTone(c)).toBe('error');
    expect(clubSaveTone({ put: 1, pending: 1, skipped: 0 })).toBe('warning');
    expect(clubSaveCountText(c)).toBe('동아리 칸에 적음 1명, 대기 1명, 못 넣음 1명');
    expect(clubSaveCountText({ put: 2, pending: 0, skipped: 0 })).toBe('동아리 칸에 적음 2명');
  });
});

describe('같은 학년도 편성 전체로 대기 바꾸기(검토 4회차 D2)', () => {
  it('올린 학번은 올린 값으로, 올리지 않은 학번은 빼고, 이름이 다른 학생은 같은 값일 때만 남긴다', () => {
    const prev = [
      { id: '30101', name: '다', club: '독서부' },
      { id: '30102', name: '라', club: '미술부' },
      { id: '10102', name: '다른', club: '축구부' }
    ];
    const next = nextClubPending(prev, [{ id: '30101', name: '다', club: '축구부' }], [{ id: '10102', name: '다른', club: '축구부' }, { id: '10101', name: '딴', club: '농구부' }]);
    expect(next).toEqual([
      { id: '30101', name: '다', club: '축구부' },
      { id: '10102', name: '다른', club: '축구부' }
    ]);
  });
});

describe('동아리 칸으로 가져오기: 칸과 파일이 다른 학생(검토 4회차 D7)', () => {
  it('다른 학생 수를 알리고, 기본은 빈 칸만, 고르면 다른 학생도 파일 값으로 바꾼다', async () => {
    const make = async (): Promise<{ files: Record<string, ArrayBuffer>; rows: IClubSheetRow[]; log: string[] }> => ({
      files: { [MEMBER]: await memberBook([['10101', '가', '미술부'], ['10102', '나', '농구부']]) },
      rows: sheet(),
      log: []
    });
    const a = await make();
    const d = await readClubs(settingsGraph(a.files, a.log), LOC, Y, memRoster(a.rows, a.log));
    expect(d!.fileDiff!.map((m) => m.id)).toEqual(['10102']);
    expect(d!.warnings.join(' ')).toContain('칸과 파일이 다른 학생 1명');
    await importClubFile(settingsGraph(a.files, a.log), LOC, Y, memRoster(a.rows, a.log));
    expect(a.rows.map((r) => r.club)).toEqual(['미술부', '독서부']);
    const b = await make();
    const r = await importClubFile(settingsGraph(b.files, b.log), LOC, Y, memRoster(b.rows, b.log), true);
    expect(b.rows.map((x) => x.club)).toEqual(['미술부', '농구부']);
    expect(r.replaced).toBe(1);
  });
});
