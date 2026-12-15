/**
 * 8회차 g1 고침 시험(가짜 이름·가짜 SharePoint·가짜 Graph만 씀. 실제 학교 시스템에는 보내지 않는다)
 *  - R8C-1·R8F-1 학생 정보 파일: '모두 맞춤' 표시(classes)는 처음 맞춤이 건너뛴 것 없이 끝났을 때만.
 *    그 전에는 마친 학년도(classYears)·남은 파일(classPending)만 적어, 건너뛴 파일은 다음에도 '처음'(손 공유로 두고 알림)
 *  - R8F-2 예전 SharePoint 페이지가 실행기를 다시 준비(v11로 내림)·저장했는지 알아보기
 *  - R8F-3 예전 학생 파일이 통합 자료로 바꾼 뒤에 고쳐졌는지 알아보기(이름·고친 때만 읽음)
 *  - R8C-2 successorSetter: 판 내용으로만 찾은 앞 기본 관리자는 저절로 쓰지 않고 후보(guess)로, 지정 구간이 둘 이상이면 모름
 */
import * as store from './store';
import { ICenterFolderDeps } from './centerFolder';
import { IGrantStore, grantStore, lockAllClassFiles, lockClassFiles } from './classFileLock';
import { Graph, IDriveItem } from './graph';
import { GRAPH_RUNBOOK_VERSION } from './graphRunbook';
import { OLD_PAGE_RUNBOOK_VERSION, cleanRunnerMark, cleanTaskConfig, runnerDowngradeText, runnerMarkOf } from './graphRunner';
import { DEFAULT_CONFIG, IAppSettings } from './config';
import { LEGACY_STUDENT_PATH, LEGACY_SWITCH_AT, findLegacyEdits, legacyEditText, legacyEditsOf } from './legacyWatch';
import { IRoleRecord, IRoleVersion, handoverFields, handoverGuessText, handoverState, setRoleStore, successorSetter, successorSetterMemo } from './adminRecord';

const status = (s: number): Error => Object.assign(new Error(`e${s}`), { status: s });
const LOC = { driveId: 'D', path: 'S', folderId: 'F' };

interface IRow {
  PrincipalId: number;
  Member?: { Email?: string; PrincipalType?: number; LoginName?: string };
}
const person = (id: number, email: string): IRow => ({ PrincipalId: id, Member: { Email: email, PrincipalType: 1 } });

/** 학년도마다 반 파일이 든 가짜 SharePoint(모든 파일은 이미 잠겨 있음). fail = 권한 목록 읽기가 실패할 항목 번호 */
function fakeSp(years: { [y: number]: [string, string, IRow[]][] }, ensure: { [m: string]: number }, fail?: string[]): { d: ICenterFolderDeps; log: string[] } {
  const log: string[] = [];
  const roles: { [item: string]: IRow[] } = {};
  Object.keys(years).forEach((y) => years[Number(y)].forEach((f) => (roles[f[1]] = f[2])));
  const d: ICenterFolderDeps = {
    call: async <T>(_m: string, p: string): Promise<T> => {
      const dec = decodeURIComponent(p);
      const yd = /우리 반\/(\d{4})학년도\/학생 정보\?\$select=id$/.exec(dec);
      if (yd) {
        if (!years[Number(yd[1])]) throw status(404);
        return { id: `DIR${yd[1]}` } as unknown as T;
      }
      if (/:\/우리 반\?\$select=id$/.test(dec)) return { id: 'ROOT' } as unknown as T;
      if (dec.indexOf('/items/ROOT/children') >= 0) return { value: Object.keys(years).map((y) => ({ name: `${y}학년도`, folder: {} })) } as unknown as T;
      const ch = /\/items\/DIR(\d{4})\/children/.exec(dec);
      if (ch)
        return {
          value: years[Number(ch[1])].map((f) => ({ id: f[1], name: f[0], file: {}, sharepointIds: { siteUrl: 'https://s', listId: 'L', listItemId: f[1] } }))
        } as unknown as T;
      throw status(404);
    },
    sp: async <T>(_u: string, m: string, p: string, body?: unknown): Promise<T> => {
      if (m !== 'GET') {
        if (p === 'web/ensureuser') {
          const mail = String((body as { logonName: string }).logonName).split('|').pop()!;
          return { Id: ensure[mail] || 99 } as unknown as T;
        }
        log.push(`${m} ${p}`);
        return undefined as unknown as T;
      }
      if (p.indexOf('associatedownergroup') >= 0) return { Id: 1 } as unknown as T;
      if (p.indexOf('associatedmembergroup') >= 0) return { Id: 21 } as unknown as T;
      if (p.indexOf('associatedvisitorgroup') >= 0) return { Id: 22 } as unknown as T;
      if (p.indexOf('site?$select=GroupId') === 0) return { GroupId: '' } as unknown as T;
      if (p.indexOf('getbytype') >= 0) return { Id: 30 } as unknown as T;
      if (p.indexOf('HasUniqueRoleAssignments') >= 0) return { HasUniqueRoleAssignments: true } as unknown as T;
      const it = /items\((\d+)\)\/roleassignments\?/.exec(p);
      if (it) {
        if (fail && fail.indexOf(it[1]) >= 0) throw status(500);
        return { value: roles[it[1]] || [] } as unknown as T;
      }
      return {} as unknown as T;
    }
  };
  return { d, log };
}
const deletes = (log: string[]): number[] =>
  log
    .filter((x) => x.indexOf('DELETE') === 0)
    .map((x) => Number(/getbyprincipalid\((\d+)\)/.exec(x)![1]))
    .sort((a, b) => a - b);

/**
 * 진짜 grantStore + 가짜 기록 파일 하나(관리자 boss@x가 마지막으로 고침). 회차마다 새 저장소를 만들어 읽은 상태가 섞이지 않게.
 * file() = 지금 기록 파일 내용(없으면 undefined)
 */
function fileStore(): { marks: () => IGrantStore; file: () => Record<string, unknown> | undefined } {
  let body: Record<string, unknown> | undefined;
  jest.spyOn(store, 'updateJson').mockImplementation(async (_g, _l, _r, mutate) => {
    const next = (mutate as (c: unknown) => unknown)(body ? JSON.parse(JSON.stringify(body)) : undefined);
    if (next !== undefined) body = next as Record<string, unknown>;
    return next as never;
  });
  const graph: Pick<Graph, 'call'> = {
    call: (async (_m: string, p: string) => {
      if (!body) throw status(404);
      if (p.indexOf('$select=id,lastModifiedBy') >= 0) return { id: 'G', lastModifiedBy: { user: { email: 'boss@x' } } };
      if (p.indexOf('/content') >= 0) return JSON.parse(JSON.stringify(body));
      throw status(404);
    }) as unknown as Graph['call']
  };
  return { marks: () => grantStore(graph, LOC, ['boss@x']), file: () => body };
}

// 반 파일 1-1: 관리자 7, 담임 8, 손으로 넣은 부담임 10
const file11 = (): IRow[] => [{ PrincipalId: 1 }, person(7, 'boss@x'), person(8, 'ga@x'), person(10, 'co-teacher@x')];
const file12 = (): IRow[] => [{ PrincipalId: 1 }, person(7, 'boss@x'), person(11, 'na@x'), person(12, 'counsel@x')];
const ENS = { 'boss@x': 7, 'ga@x': 8, 'na@x': 11 };
const homeroom = (_g: number, c: number): string[] | undefined => [c === 1 ? 'ga@x' : 'na@x'];

describe('R8C-1·R8F-1 학생 정보 파일: 처음 맞춤이 다 끝나야 모두 맞춤 표시', () => {
  afterEach(() => jest.restoreAllMocks());

  it('① 담임 명단을 못 읽어 올해를 건너뛴 첫 실행: 표시를 남기지 않고, 다음 실행에서 올해 파일의 부담임을 빼지 않고 알림', async () => {
    const fs = fileStore();
    const years = (): { [y: number]: [string, string, IRow[]][] } => ({
      2025: [['학생 상세 2-1.xlsx', '5', [{ PrincipalId: 1 }, person(7, 'boss@x')]]],
      2026: [['학생 상세 1-1.xlsx', '1', file11()]]
    });
    const f1 = fakeSp(years(), ENS);
    const r1 = await lockAllClassFiles(f1.d, LOC, 2026, ['boss@x'], undefined, fs.marks());
    expect(r1.waitYears).toEqual([2026]);
    expect(fs.file()).toEqual({ v: 1, items: { 'l|5': [7] }, classYears: [2025] });

    const f2 = fakeSp(years(), ENS);
    const r2 = await lockAllClassFiles(f2.d, LOC, 2026, ['boss@x'], homeroom, fs.marks());
    expect(deletes(f2.log)).toEqual([]);
    expect(r2.firstKept).toBe(true);
    expect(r2.keptBy).toEqual({ '1-1': ['co-teacher@x'] });
    // 이제 모든 학년도를 마쳐 '모두 맞춤' 표시, 마친 학년도 목록은 지움
    expect(fs.file()).toEqual({ v: 1, items: { 'l|5': [7], 'l|1': [7, 8] }, classes: true });

    // 그다음: 줄이 있는 파일의 부담임은 손 공유로 계속 남음
    const f3 = fakeSp(years(), ENS);
    const r3 = await lockAllClassFiles(f3.d, LOC, 2026, ['boss@x'], homeroom, fs.marks());
    expect(deletes(f3.log)).toEqual([]);
    expect(r3.firstKept).toBeUndefined();
  });

  it('② 담임 메일을 정하지 못해 건너뛴 반: 그 파일만 남은 파일로 적고, 다음에 맞출 때 처음 맞춤으로 봄', async () => {
    const fs = fileStore();
    const years = (): { [y: number]: [string, string, IRow[]][] } => ({
      2026: [
        ['학생 상세 1-1.xlsx', '1', file11()],
        ['학생 상세 1-2.xlsx', '2', file12()]
      ]
    });
    const f1 = fakeSp(years(), ENS);
    const r1 = await lockAllClassFiles(f1.d, LOC, 2026, ['boss@x'], (g, c) => (c === 1 ? undefined : homeroom(g, c)), fs.marks());
    expect(r1.skipped).toEqual(['1-1']);
    expect(fs.file()).toEqual({ v: 1, items: { 'l|2': [7, 11] }, classYears: [2026], classPending: ['l|1'] });

    const f2 = fakeSp(years(), ENS);
    const r2 = await lockAllClassFiles(f2.d, LOC, 2026, ['boss@x'], homeroom, fs.marks());
    expect(deletes(f2.log)).toEqual([]);
    expect(r2.firstKept).toBe(true);
    expect(r2.keptBy).toEqual({ '1-1': ['co-teacher@x'], '1-2': ['counsel@x'] });
    expect(fs.file()).toEqual({ v: 1, items: { 'l|2': [7, 11], 'l|1': [7, 8] }, classes: true });
  });

  it('③ 2월 첫 실행에서 건너뛴 진행 중 학년도: 3월에 지난 학년도로 맞출 때 처음 맞춤으로 봄', async () => {
    const fs = fileStore();
    const years = (): { [y: number]: [string, string, IRow[]][] } => ({
      2026: [['학생 상세 1-1.xlsx', '1', file11()]],
      2027: [['학생 상세 1-2.xlsx', '2', file12()]]
    });
    // 2월: 명단은 2027학년도로 미리 바꿈, 2026학년도는 아직 진행 중
    const f1 = fakeSp(years(), ENS);
    await lockAllClassFiles(f1.d, LOC, 2027, ['boss@x'], homeroom, fs.marks(), 2026);
    expect(fs.file()).toEqual({ v: 1, items: { 'l|2': [7, 11] }, classYears: [2027] });
    // 3월: 2026학년도는 지난 학년도(관리자만)
    const f2 = fakeSp(years(), ENS);
    const r2 = await lockAllClassFiles(f2.d, LOC, 2027, ['boss@x'], homeroom, fs.marks(), 2027);
    expect(deletes(f2.log)).toEqual([]);
    expect(r2.firstKept).toBe(true);
    expect(r2.keptBy).toEqual({ '2026학년도 1-1': ['ga@x', 'co-teacher@x'], '1-2': ['counsel@x'] });
    expect(fs.file()).toMatchObject({ classes: true });
  });

  it('④ 오류로 멈춘 학년도: 마친 학년도에 넣지 않아, 다음에 맞추지 못한 파일을 처음 맞춤으로 봄', async () => {
    const fs = fileStore();
    const years = (): { [y: number]: [string, string, IRow[]][] } => ({
      2025: [['학생 상세 2-1.xlsx', '5', [{ PrincipalId: 1 }, person(7, 'boss@x')]]],
      2026: [
        ['학생 상세 1-2.xlsx', '2', file12()],
        ['학생 상세 1-1.xlsx', '1', file11()]
      ]
    });
    const f1 = fakeSp(years(), ENS, ['2']);
    const r1 = await lockAllClassFiles(f1.d, LOC, 2026, ['boss@x'], homeroom, fs.marks());
    expect(r1.ok).toBe(false);
    expect(fs.file()).toEqual({ v: 1, items: { 'l|5': [7] }, classYears: [2025] });

    const f2 = fakeSp(years(), ENS);
    const r2 = await lockAllClassFiles(f2.d, LOC, 2026, ['boss@x'], homeroom, fs.marks());
    expect(r2.ok).toBe(true);
    expect(deletes(f2.log)).toEqual([]);
    expect(r2.firstKept).toBe(true);
    expect(fs.file()).toMatchObject({ classes: true });
  });

  it('한 학년도만 맞추는 lockClassFiles: 오류면 그 학년도를 마친 것으로 적지 않음', async () => {
    const fs = fileStore();
    const years = (): { [y: number]: [string, string, IRow[]][] } => ({
      2026: [
        ['학생 상세 1-2.xlsx', '2', file12()],
        ['학생 상세 1-1.xlsx', '1', file11()]
      ]
    });
    const r1 = await lockClassFiles(fakeSp(years(), ENS, ['1']).d, LOC, 2026, ['boss@x'], homeroom, fs.marks());
    expect(r1.ok).toBe(false);
    expect(fs.file()).toEqual({ v: 1, items: { 'l|2': [7, 11] } });
    const f2 = fakeSp(years(), ENS);
    const r2 = await lockClassFiles(f2.d, LOC, 2026, ['boss@x'], homeroom, fs.marks());
    expect(deletes(f2.log)).toEqual([]);
    expect(r2.firstKept).toBe(true);
    expect(fs.file()).toEqual({ v: 1, items: { 'l|2': [7, 11], 'l|1': [7, 8] }, classYears: [2026] });
  });

  it('마친 학년도에 나중에 생긴 줄 없는 파일은 처음이 아님(앞 버전과 같이 앱이 넣은 분으로 봄)', async () => {
    const fs = fileStore();
    const f1 = fakeSp({ 2026: [['학생 상세 1-2.xlsx', '2', file12()]] }, ENS);
    // 한 학년도만 보는 lockClassFiles는 '모두 맞춤' 없이 마친 학년도만 적음
    await lockClassFiles(f1.d, LOC, 2026, ['boss@x'], homeroom, fs.marks());
    expect(fs.file()).toMatchObject({ classYears: [2026] });
    const f2 = fakeSp(
      {
        2026: [
          ['학생 상세 1-2.xlsx', '2', file12()],
          ['학생 상세 1-1.xlsx', '1', file11()]
        ]
      },
      ENS
    );
    const r2 = await lockClassFiles(f2.d, LOC, 2026, ['boss@x'], homeroom, fs.marks());
    expect(deletes(f2.log)).toEqual([10]);
    expect(r2.firstKept).toBeUndefined();
  });

  it('기록을 읽고 쓸 때 마친 학년도·남은 파일을 정리(숫자·키가 아닌 값은 버리고, 모두 맞춤이면 지움)', async () => {
    let body: Record<string, unknown> | undefined = { v: 1, items: {}, classYears: [2025, 'x', 1.5], classPending: ['l|1', 3, 'bad'] };
    jest.spyOn(store, 'updateJson').mockImplementation(async (_g, _l, _r, mutate) => {
      body = (mutate as (c: unknown) => unknown)(JSON.parse(JSON.stringify(body))) as Record<string, unknown>;
      return body as never;
    });
    const graph: Pick<Graph, 'call'> = {
      call: (async (_m: string, p: string) => {
        if (p.indexOf('$select=id,lastModifiedBy') >= 0) return { id: 'G', lastModifiedBy: { user: { email: 'boss@x' } } };
        return JSON.parse(JSON.stringify(body));
      }) as unknown as Graph['call']
    };
    const st = grantStore(graph, LOC, ['boss@x']);
    expect(await st.read!()).toEqual({ items: {}, classYears: [2025], classPending: ['l|1'] });
    await st.save({}, { classYears: [2026], classPending: ['l|2'], classCleared: ['l|1'] });
    expect(body).toEqual({ v: 1, items: {}, classYears: [2025, 2026], classPending: ['l|2'] });
    await st.save({}, { classes: true });
    expect(body).toEqual({ v: 1, items: {}, classes: true });
    // 모두 맞춤 표시가 있으면 마친 학년도는 읽지 않음
    expect(await st.read!()).toEqual({ items: {}, classes: true });
  });
});

describe('R8C-2 앞 기본 관리자: 판 내용으로만 찾은 분은 저절로 쓰지 않음', () => {
  const NEW = 'new-boss@x'; // 지금 기본 관리자(넘겨받은 분)
  const C = 'admin-c@x';
  const D = 'admin-d@x';
  const who = (m: string): { name: string; email: string } => ({ name: m.split('@')[0], email: m });
  /** 판 목록(최근 판부터): [고친 분, 그 판에 다음 기본 관리자가 적혀 있는가] */
  const chain = (rows: [string, boolean][]): { versions: IRoleVersion[]; load: (i: number) => Promise<IRoleRecord | undefined> } => ({
    versions: rows.map((r, i) => ({ id: String(rows.length - i), by: r[0], at: `2026-12-${String(10 + rows.length - i).padStart(2, '0')}T01:00:00Z` })),
    load: async (i) => ({ v: 2, roles: { admins: [who(C), who(D)] }, ids: {}, by: rows[i][0], ...(rows[i][1] ? { successor: who(NEW) } : {}) })
  });
  const trust = { rec: { v: 2, roles: { admins: [who(C), who(D), who(NEW)] }, ids: {}, successor: who(NEW) } as IRoleRecord, history: [] };
  const O = { mails: [NEW] };

  it('판 사슬에서 다음 기본 관리자가 처음 보인 판의 고친 분은 그대로 씀(by)', async () => {
    const c = chain([
      [NEW, true],
      [C, true],
      [C, false]
    ]);
    expect(await successorSetter(c.versions, c.load, { ...trust, succFrom: { id: c.versions[1].id, at: c.versions[1].at } }, O)).toEqual({ by: C });
  });

  it('판 내용으로만 찾은 분은 후보(guess)로만', async () => {
    const c = chain([
      [NEW, true],
      [D, true],
      [C, true],
      [C, false]
    ]);
    expect(await successorSetter(c.versions, c.load, trust, O)).toEqual({ guess: C });
  });

  it('관리자 판으로 지정 구간이 끊겼다 다시 생기면 모름(위조·예전 앱 저장)', async () => {
    // 관리자 D가 지정을 뺀 판 하나, 다시 넣은 판 하나를 저장함
    const c = chain([
      [NEW, true],
      [D, true],
      [D, false],
      [C, true],
      [C, false]
    ]);
    expect(await successorSetter(c.versions, c.load, trust, O)).toBeUndefined();
  });

  it('거슬러 본 판의 끝에 다른 지정 구간이 있으면 모름', async () => {
    const c = chain([
      [NEW, true],
      [C, true],
      [C, false],
      [D, true]
    ]);
    expect(await successorSetter(c.versions, c.load, trust, O)).toBeUndefined();
  });

  it('넘기기 기록: 짐작한 분은 기본 관리자가 확인했을 때만 앞 기본 관리자로 적음', () => {
    const rec = trust.rec;
    const base = { def: true, me: NEW, named: false, originMails: [NEW], now: '2026-12-15T00:00:00Z' };
    const past = (x: object): unknown => handoverFields(rec, rec.successor, { ...base, ...x });
    expect(past({ guess: C })).toEqual({});
    expect(past({ guess: C, confirmed: D })).toEqual({});
    expect(past({ guess: C, confirmed: 'ADMIN-C@x' })).toEqual({ successorBy: C, pastOrigins: [{ email: C, until: '2026-12-15T00:00:00Z' }] });
    expect(past({ guess: C, confirmed: C, def: false })).toEqual({});
    // 판 사슬로 찾은 분이 먼저
    expect(past({ setBy: D, guess: C, confirmed: C })).toEqual({ successorBy: D, pastOrigins: [{ email: D, until: '2026-12-15T00:00:00Z' }] });
    // 화면: 모를 때만 짐작한 분을 보임
    expect(handoverState(rec, [NEW], { succGuess: C })).toEqual({ successorBy: undefined, pastOrigins: undefined, unknown: true, guess: C });
    expect(handoverState(rec, [NEW], { succSetBy: D, succGuess: C })).toEqual({ successorBy: undefined, pastOrigins: undefined });
  });

  it('안내 글: 누구인지·저절로 적지 않은 까닭·단추 이름', () => {
    const t = handoverGuessText('관리자C(admin-c@x)');
    expect(t).toContain('관리자C(admin-c@x)');
    expect(t).toContain('저절로 적지 않았습니다');
    expect(t).toContain("'앞 기본 관리자로 적기'");
  });
});

// ---------------------------------------------------------------- R8F-2 예전 페이지가 실행기를 다시 준비·저장했는지

describe('R8F-2 runnerDowngradeText', () => {
  const cfg = (o: Record<string, unknown>): ReturnType<typeof cleanTaskConfig> =>
    cleanTaskConfig({ admins: ['a@x'], driveId: 'D', adminFolderId: 'A', savedBy: '관리자A', ...o });
  const NEW = GRAPH_RUNBOOK_VERSION;
  const ours = cfg({ runbookVersion: NEW, defAdmin: 'a@x', savedAt: '2026-12-16T01:00:00Z' });
  const mark = { runbookVersion: NEW, savedAt: '2026-12-16T01:00:00Z' };

  it('이 앱이 준비한 그대로면 알리지 않음', () => {
    expect(runnerDowngradeText(ours, mark, NEW, 'a@x')).toBeUndefined();
    expect(runnerDowngradeText(ours, mark, undefined, 'a@x')).toBeUndefined();
    // 처음 준비 전(설정 없음)·기록 없는 예전 설정(v11)은 이 막대가 아니라 예전 버전 알림으로
    expect(runnerDowngradeText(undefined, undefined, 0, 'a@x')).toBeUndefined();
    expect(runnerDowngradeText(cfg({ runbookVersion: 11 }), undefined, 11, 'a@x')).toBeUndefined();
  });

  it('예전 페이지가 다시 준비함(설정 v11, 기록 v23) → 빨간 막대: 빼기 위험과 이 앱에서 다시 준비하기', () => {
    const old = cfg({ runbookVersion: OLD_PAGE_RUNBOOK_VERSION, savedAt: '2026-12-16T02:00:00Z' });
    const t = runnerDowngradeText(old, mark, undefined, 'a@x') || '';
    expect(t).toContain(`실행 프로그램(v${OLD_PAGE_RUNBOOK_VERSION})이 이 앱이 마지막으로 준비한 v${NEW}보다 낮습니다`);
    expect(t).toContain('관리자·담당자를 빼고');
    expect(t).toContain("'자동 작업 다시 준비하기'");
    expect(t).toContain('예전 화면에서는 실행기 화면을 열지 마세요');
    expect(t).toContain('관리자A');
  });

  it('올라가 있는 실행 프로그램만 내려감(예전 페이지 준비가 중간에 멈춤) → 실행기 탭에서 알림', () => {
    const t = runnerDowngradeText(ours, mark, OLD_PAGE_RUNBOOK_VERSION, 'a@x') || '';
    expect(t).toContain(`Azure에 올라가 있는 실행 프로그램(v${OLD_PAGE_RUNBOOK_VERSION})이 이 앱이 마지막으로 준비한 v${NEW}보다 낮습니다`);
    expect(t).toContain('관리자·담당자를 빼고');
    // 기록이 없어도 저장된 설정보다 낮으면
    expect(runnerDowngradeText(ours, undefined, OLD_PAGE_RUNBOOK_VERSION, 'a@x')).toContain(`저장된 설정의 v${NEW}보다 낮습니다`);
    // 실행 프로그램이 없으면(0) 알 수 없음
    expect(runnerDowngradeText(ours, mark, 0, 'a@x')).toBeUndefined();
  });

  it('예전 페이지가 설정만 저장함(v23 그대로, 기본 관리자 빠짐·저장 표가 다름) → 빼기 위험 대신 예전 방식 설정', () => {
    const saved = cfg({ runbookVersion: NEW, savedAt: '2026-12-16T03:00:00Z' });
    const t = runnerDowngradeText(saved, mark, NEW, 'a@x') || '';
    expect(t).toContain('다른 곳에서 실행기 설정을 다시 저장했습니다');
    expect(t).toContain('예전 방식으로');
    expect(t).not.toContain('관리자·담당자를 빼고');
    // 이 앱의 기록이 없을 때(2.4.0에서 준비): 기본 관리자가 빠졌으면
    expect(runnerDowngradeText(saved, undefined, NEW, 'a@x')).toContain('기본 관리자가 빠져 있습니다');
    // 이 앱이 기본 관리자를 적지 않는 구성이면 그것으로는 알리지 않음
    expect(runnerDowngradeText(saved, undefined, NEW, '')).toBeUndefined();
  });

  it('준비 기록 다듬기·만들기', () => {
    expect(cleanRunnerMark(undefined)).toBeUndefined();
    expect(cleanRunnerMark({ runbookVersion: '23' })).toBeUndefined();
    expect(cleanRunnerMark({ runbookVersion: 23, savedAt: 5 })).toEqual({ runbookVersion: 23 });
    expect(runnerMarkOf(ours)).toEqual(mark);
    // 저장만 할 때 버전을 낮추지 않음
    expect(runnerMarkOf(cfg({ runbookVersion: undefined, savedAt: 'S' }), mark)).toEqual({ runbookVersion: NEW, savedAt: 'S' });
    expect(runnerMarkOf(cfg({ runbookVersion: undefined }))).toBeUndefined();
  });
});

// ---------------------------------------------------------------- R8F-3 예전 학생 파일이 바꾼 뒤에 고쳐졌는지(알아보기 전용)

describe('R8F-3 예전 학생 파일 고침 알아보기', () => {
  const OLD_NAME = '대진고 학생 계정 정리 및 선택과목 분반 정리(구글, MS).xlsx';
  it('예전 기본 경로는 2.3.6의 학생 파일 경로', () => {
    expect(LEGACY_STUDENT_PATH).toBe(`00. DJ, Home/01. DJ/10. 교육정보부/학생계정/구글 및 MS 학생 계정(구글, MS 계정 동일함)/${OLD_NAME}`);
  });

  const item = (id: string, at: string, name: string = OLD_NAME, who?: string): IDriveItem => ({
    id,
    name,
    webUrl: `https://x/${id}`,
    lastModifiedDateTime: at,
    ...(who ? { lastModifiedBy: { user: { displayName: who } } } : {})
  });

  it('바꾼 뒤에 고친 것만, 늦은 것부터, 같은 파일은 한 번', () => {
    const e = legacyEditsOf([item('1', '2026-12-15T05:00:00Z'), undefined, item('2', '2026-12-15T07:00:00Z', 'b.xlsx', '선생님B'), item('3', '2026-12-16T00:00:00Z'), item('3', '2026-12-16T00:00:00Z')]);
    expect(e.map((x) => x.webUrl)).toEqual(['https://x/3', 'https://x/2']);
    expect(e[1].by).toBe('선생님B');
    expect(Date.parse(LEGACY_SWITCH_AT)).toBe(Date.parse('2026-12-15T06:31:00Z'));
  });

  it('막대 글: 파일 이름·고친 분·통합 자료에 다시 반영, 없으면 없음', () => {
    expect(legacyEditText([])).toBeUndefined();
    const t = legacyEditText([{ name: OLD_NAME, at: '2026-12-16T00:00:00Z', by: '선생님B' }]) || '';
    // 파일 이름은 따옴표 없이(화면은 이름을 링크로 보임, R9U-7)
    expect(t).toContain(`${OLD_NAME}(12/16 00:00, 고친 분 선생님B)`);
    expect(t).toContain("'대진고 학생 통합 자료'");
    expect(t).toContain('다시 반영해 주세요');
    expect(t).toContain('내용은 읽거나 고치지 않습니다');
  });

  it('후보 셋(예전 기본 경로·남은 링크·실행기 설정)을 이름·고친 때만 읽고, GET만 보냄', async () => {
    const calls: string[] = [];
    const fake = {
      getItemByPath: async (d: string, p: string) => {
        calls.push(`path ${d} ${p}`);
        return item('P', '2026-12-16T01:00:00Z', OLD_NAME, '선생님C');
      },
      resolveShare: async (u: string) => {
        calls.push(`share ${u}`);
        return { id: 'L', driveId: 'D2', webUrl: 'w', name: OLD_NAME, parentPath: '어딘가' };
      },
      call: async (m: string, p: string) => {
        calls.push(`${m} ${p}`);
        if (p.indexOf('/items/R') >= 0) return { ...item('R', '2026-12-16T02:00:00Z', '대진고 학생 통합 자료.xlsx'), parentReference: { path: '/drive/root:/18. 새 폴더' } };
        return { ...item('L', '2026-12-14T00:00:00Z'), parentReference: { path: '/drive/root:/a' } };
      }
    } as unknown as Graph;
    const settings = { files: { roster: 'https://link/old' } } as unknown as IAppSettings;
    const e = await findLegacyEdits(fake, DEFAULT_CONFIG, settings, 'D', { driveId: 'D3', itemId: 'R' });
    // 링크 파일은 바꾸기 전에 고친 것, 실행기 파일은 새 통합 자료(예전 파일 아님) → 기본 경로 파일만
    expect(e).toEqual([{ name: OLD_NAME, webUrl: 'https://x/P', at: '2026-12-16T01:00:00Z', by: '선생님C' }]);
    expect(calls.filter((c) => !/^(GET|path|share) /.test(c))).toEqual([]);
    expect(calls.some((c) => c.indexOf('/content') >= 0)).toBe(false);
  });

  it('하나를 못 읽어도 나머지는 봄', async () => {
    const fake = {
      getItemByPath: async () => {
        throw status(403);
      },
      resolveShare: async () => {
        throw status(404);
      },
      call: async () => ({ ...item('R', '2026-12-17T00:00:00Z'), parentReference: { path: '/drive/root:/x' } })
    } as unknown as Graph;
    const e = await findLegacyEdits(fake, DEFAULT_CONFIG, { files: { roster: 'https://l' } } as unknown as IAppSettings, 'D', { driveId: 'D3', itemId: 'R' });
    expect(e.map((x) => x.at)).toEqual(['2026-12-17T00:00:00Z']);
  });
});

// ---------------------------------------------------------------- 9회차 g2(같은 가짜 SharePoint·가짜 기록 파일을 씀)

describe('R9C-3 지워진 반 파일이 남은 파일 목록에 영영 남지 않음', () => {
  afterEach(() => jest.restoreAllMocks());
  const two = (): { [y: number]: [string, string, IRow[]][] } => ({
    2026: [
      ['학생 상세 1-1.xlsx', '1', file11()],
      ['학생 상세 1-2.xlsx', '2', file12()]
    ]
  });

  it('건너뛴 반 파일이 지워진 뒤 모든 학년도를 끝까지 돌면 남은 목록에서 빼고 모두 맞춤 표시', async () => {
    const fs = fileStore();
    await lockAllClassFiles(fakeSp(two(), ENS).d, LOC, 2026, ['boss@x'], (g, c) => (c === 2 ? undefined : homeroom(g, c)), fs.marks());
    expect(fs.file()).toEqual({ v: 1, items: { 'l|1': [7, 8] }, classYears: [2026], classPending: ['l|2'] });
    // 1-2 파일이 지워짐(폴더에 없음)
    const f2 = fakeSp({ 2026: [['학생 상세 1-1.xlsx', '1', file11()]] }, ENS);
    await lockAllClassFiles(f2.d, LOC, 2026, ['boss@x'], homeroom, fs.marks());
    expect(fs.file()).toEqual({ v: 1, items: { 'l|1': [7, 8] }, classes: true });
  });

  it('학년도를 끝까지 돌지 못했으면(담임 명단 없음) 남은 파일을 그대로 둠', async () => {
    const fs = fileStore();
    await lockAllClassFiles(fakeSp(two(), ENS).d, LOC, 2026, ['boss@x'], (g, c) => (c === 2 ? undefined : homeroom(g, c)), fs.marks());
    const f2 = fakeSp({ 2026: [['학생 상세 1-1.xlsx', '1', file11()]] }, ENS);
    const r2 = await lockAllClassFiles(f2.d, LOC, 2026, ['boss@x'], undefined, fs.marks());
    expect(r2.waitYears).toEqual([2026]);
    expect(fs.file()).toMatchObject({ classPending: ['l|2'] });
    expect(fs.file()!.classes).toBeUndefined();
  });

  it('지워지지 않고 아직 건너뛰는 파일은 남은 목록에 그대로', async () => {
    const fs = fileStore();
    const skip2 = (g: number, c: number): string[] | undefined => (c === 2 ? undefined : homeroom(g, c));
    await lockAllClassFiles(fakeSp(two(), ENS).d, LOC, 2026, ['boss@x'], skip2, fs.marks());
    await lockAllClassFiles(fakeSp(two(), ENS).d, LOC, 2026, ['boss@x'], skip2, fs.marks());
    expect(fs.file()).toMatchObject({ classYears: [2026], classPending: ['l|2'] });
  });
});

describe('R9C-5 앞 기본 관리자 찾기: 지난 버전을 덜 받기', () => {
  const NEW = 'new-boss@x';
  const C = 'admin-c@x';
  const D = 'admin-d@x';
  const who = (m: string): { name: string; email: string } => ({ name: m.split('@')[0], email: m });
  const chain = (rows: [string, boolean][]): { versions: IRoleVersion[]; load: (i: number) => Promise<IRoleRecord | undefined>; loads: number[] } => {
    const loads: number[] = [];
    return {
      loads,
      versions: rows.map((r, i) => ({ id: String(rows.length - i), by: r[0], at: `2026-11-${String(10 + rows.length - i).padStart(2, '0')}T01:00:00Z` })),
      load: async (i) => {
        loads.push(i);
        return { v: 2, roles: { admins: [who(C), who(D)] }, ids: {}, by: rows[i][0], ...(rows[i][1] ? { successor: who(NEW) } : {}) };
      }
    };
  };
  const trust = { rec: { v: 2, roles: { admins: [who(C), who(D), who(NEW)] }, ids: {}, successor: who(NEW) } as IRoleRecord, history: [] };
  const O = { mails: [NEW] };
  afterEach(() => setRoleStore());

  it('지정 구간이 다시 시작되는 버전을 만나면 그 뒤 버전은 받지 않고 모름', async () => {
    const c = chain([
      [NEW, true],
      [C, true],
      [C, false],
      [D, true],
      [D, false],
      [C, false],
      [C, false]
    ]);
    expect(await successorSetter(c.versions, c.load, trust, O)).toBeUndefined();
    expect(c.loads).toEqual([0, 1, 2, 3]);
  });

  it('같은 버전 목록이면 지난 결과를 기억해 다시 받지 않고, 새 버전이 생기면 다시 봄', async () => {
    setRoleStore();
    const rows: [string, boolean][] = [
      [NEW, true],
      [D, true],
      [C, true],
      [C, false]
    ];
    const c1 = chain(rows);
    expect(await successorSetterMemo(c1.versions, c1.load, trust, O)).toEqual({ guess: C });
    expect(c1.loads.length).toBe(4);
    const c2 = chain(rows);
    expect(await successorSetterMemo(c2.versions, c2.load, trust, O)).toEqual({ guess: C });
    expect(c2.loads).toEqual([]);
    const c3 = chain([[NEW, true] as [string, boolean]].concat(rows));
    expect(await successorSetterMemo(c3.versions, c3.load, trust, O)).toEqual({ guess: C });
    expect(c3.loads.length).toBe(5);
  });

  it('읽기 오류는 기억하지 않음', async () => {
    setRoleStore();
    const c = chain([
      [NEW, true],
      [C, true],
      [C, false]
    ]);
    let fail = true;
    const load = async (i: number): Promise<IRoleRecord | undefined> => {
      if (fail) throw status(500);
      return c.load(i);
    };
    expect(await successorSetterMemo(c.versions, load, trust, O)).toBeUndefined();
    fail = false;
    expect(await successorSetterMemo(c.versions, load, trust, O)).toEqual({ guess: C });
  });
});
