/**
 * 3회차 g3 고침 시험(가짜 이름·가짜 드라이브·가짜 SharePoint만 씀. 실제 학교 시스템에는 보내지 않는다)
 *  - R2C-2·R2F-2 연수 '예전 담당자' 확인은 권한 명단 판 기록으로만 인정(파일 안에 적힌 역할은 믿지 않음)
 *  - R2F-3 명단 보호 전 확인은 그대로, 명단을 믿을 수 없을 때는 판정 보류, 이름만 적힌 담당자 찾기
 *  - R2F-1 권한 명단을 믿을 수 없으면 파일·폴더 권한을 맞추지 않음
 *  - R2C-3 담임 명단을 못 읽었거나 비면 반 파일을 건드리지 않음
 *  - R2C-4 앱이 넣지 않은 그룹·공유 링크·사람은 두고, 메일과 UPN이 다른 분은 id로 견줌
 *  - R2F-5 모든 학년도의 반 파일(명단 학년도 = 담임, 다른 학년도 = 관리자만)
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import * as config from './config';
import { ICenterFolderDeps, ROLES_READ_FAIL_NOTE, ROLES_WAIT_NOTE, secureCenterFolder } from './centerFolder';
import { IGrantMap, IGrantStore, classLockNote, classViewers, grantStore, lockAllClassFiles, lockClassFiles, siteCtx, syncCertFiles, syncItemRights } from './classFileLock';
import { IRoleHistory, ITrainState, ITraining, TrainingStore, nameOnlyManagers, pastVerdict, readRoleHistory, reviewKey, statusOf, trustReviews } from './training';
import { roleRecordPath } from './adminRecord';
import { Graph, IDriveItem } from './graph';

const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

const enc = (v: unknown): ArrayBuffer => {
  const b = new TextEncoder().encode(typeof v === 'string' ? v : JSON.stringify(v));
  const out = new ArrayBuffer(b.length);
  new Uint8Array(out).set(b);
  return out;
};
const status = (s: number): Error => Object.assign(new Error(`e${s}`), { status: s });
const roleKind = (kind: config.IRoleStatus['kind']): jest.SpyInstance =>
  jest.spyOn(config, 'roleStatus').mockReturnValue({ kind, tampered: false, fromCache: false, since: true, fileDiff: [], fileRoles: {}, roles: {}, origin: [{ name: '기본', email: 'boss@x' }], orphans: [], requests: [], guarded: false, versioningOff: false, successorSaved: false });

afterEach(() => jest.restoreAllMocks());

// ---------------------------------------------------------------- 권한 명단 판 기록(가짜)

const LOC = { driveId: 'D', path: 'S', folderId: 'F' };
const rec = (admins: string[], d1: string[]): unknown => ({
  v: 2,
  roles: { admins: admins.map((e) => ({ name: e, email: e })), training: { managers: { d1: d1.map((e) => ({ name: e, email: e })) } } }
});

/** 판(최근 것부터): v3 = 선생님 x@x가 스스로 담당자에 넣은 판(받아들이지 않음), v2 = 담당자 교체, v1 = 처음 */
function fakeRoleGraph(): { g: Pick<Graph, 'call'>; calls: string[] } {
  const calls: string[] = [];
  const versions = [
    { id: '3.0', by: 'x@x', at: '2026-08-01T00:00:00Z', body: rec(['boss@x'], ['new@x', 'x@x']) },
    { id: '2.0', by: 'boss@x', at: '2026-06-01T00:00:00Z', body: rec(['boss@x'], ['new@x']) },
    { id: '1.0', by: 'boss@x', at: '2026-03-01T00:00:00Z', body: rec(['boss@x'], ['old@x']) }
  ];
  const g = {
    call: async <T>(m: string, p: string): Promise<T> => {
      calls.push(`${m} ${p}`);
      if (p.indexOf(roleRecordPath(LOC)) === 0) return { id: 'R', createdDateTime: '2026-03-01T00:00:00Z' } as unknown as T;
      if (p.indexOf('/items/R/versions?') >= 0)
        return { value: versions.map((v) => ({ id: v.id, lastModifiedBy: { user: { email: v.by } }, lastModifiedDateTime: v.at })) } as unknown as T;
      if (p === '/drives/D/items/R/content') return enc(versions[0].body) as unknown as T;
      const m2 = /\/versions\/([^/]+)\/content$/.exec(p);
      if (m2) {
        const v = versions.find((x) => x.id === decodeURIComponent(m2[1]));
        if (!v) throw status(404);
        return enc(v.body) as unknown as T;
      }
      throw status(404);
    }
  } as unknown as Pick<Graph, 'call'>;
  return { g, calls };
}

describe('R2C-2·R2F-2 지금 담당자가 아닌 분의 확인은 권한 명단 판 기록으로만', () => {
  it('그 시각에 믿은 명단을 판 사슬로 구한다(선생님이 스스로 넣은 판은 받아들이지 않음)', async () => {
    const h = (await readRoleHistory(fakeRoleGraph().g, LOC, { mails: ['boss@x'] }))!;
    expect(h.start).toBe(Date.parse('2026-03-01T00:00:00Z'));
    const d1 = async (at: string): Promise<string[]> => (((await h.rolesAt(Date.parse(at)))!.training!.managers!.d1 || []) as { email: string }[]).map((p) => p.email);
    expect(await d1('2026-04-01T00:00:00Z')).toEqual(['old@x']);
    expect(await d1('2026-07-01T00:00:00Z')).toEqual(['new@x']);
    expect(await d1('2026-09-01T00:00:00Z')).toEqual(['new@x']);
    expect(await h.rolesAt(Date.parse('2026-01-01T00:00:00Z'))).toBeUndefined();
  });
  it('파일이 없으면 undefined', async () => {
    const g = { call: async (): Promise<never> => Promise.reject(status(404)) } as unknown as Pick<Graph, 'call'>;
    expect(await readRoleHistory(g, LOC, { mails: ['boss@x'] })).toBeUndefined();
  });
  it('판정: 그때 담당자 = past, 그 뒤 = 인정 안 함, 보호 전 = 처음 명단의 담당자면 before·아니면 early, 명단을 못 믿음 = hold, 시각 모름 = 인정 안 함', async () => {
    const h = (await readRoleHistory(fakeRoleGraph().g, LOC, { mails: ['boss@x'] }))!;
    expect(await pastVerdict(h, 'd1', { by: 'old@x', at: '2026-04-01T00:00:00Z' })).toBe('past');
    expect(await pastVerdict(h, 'd1', { by: 'old@x', at: '2026-07-01T00:00:00Z' })).toBeUndefined();
    // 다른 부서 담당자였던 것으로는 인정하지 않는다
    expect(await pastVerdict(h, 'd2', { by: 'old@x', at: '2026-04-01T00:00:00Z' })).toBeUndefined();
    // 스스로 명단에 넣은 판 뒤에 쓴 확인
    expect(await pastVerdict(h, 'd1', { by: 'x@x', at: '2026-08-02T00:00:00Z' })).toBeUndefined();
    // 보호 전 확인(R3C-1): 처음 믿은 명단(boss@x·old@x)에 없는 분 = early(인정 안 함), 있는 분 = before(인정)
    expect(await pastVerdict(h, 'd1', { by: 'x@x', at: '2026-02-01T00:00:00Z' })).toBe('early');
    expect(await pastVerdict(h, 'd1', { by: 'old@x', at: '2026-02-01T00:00:00Z' })).toBe('before');
    expect(await pastVerdict(h, 'd2', { by: 'old@x', at: '2026-02-01T00:00:00Z' })).toBe('early');
    expect(await pastVerdict(h, 'd2', { by: 'boss@x', at: '2026-02-01T00:00:00Z' })).toBe('before');
    expect(await pastVerdict('hold', 'd1', { by: 'x@x', at: '2026-08-02T00:00:00Z' })).toBe('hold');
    expect(await pastVerdict(h, 'd1', { by: 'old@x', at: '' })).toBeUndefined();
    expect(await pastVerdict(undefined, 'd1', { by: 'old@x', at: '2026-04-01T00:00:00Z' })).toBeUndefined();
  });

  const T: ITraining = { id: 't1', year: 2026, deptId: 'd1', deptName: '부', no: 1, title: '연수', required: true, end: '2026-12-31', target: 'all', by: 'm', byEmail: 'm@x', at: '' };
  /** 확인 파일 본문은 '그때 담당자'라고 적혀 있다(위조 가능) */
  function trainingGraph(by: string, at: string): Graph {
    const kids: IDriveItem[] = [
      { id: 'meta', name: '연수.json', webUrl: '' },
      { id: 's', name: '제출 t@x.json', webUrl: '', lastModifiedDateTime: '2026-01-10T00:00:00Z' },
      { id: 'o', name: '확인 t@x.json', webUrl: '', lastModifiedDateTime: at, lastModifiedBy: { user: { email: by } } }
    ];
    return {
      listChildren: async (): Promise<IDriveItem[]> => kids,
      downloadItem: async (it: IDriveItem): Promise<ArrayBuffer> => enc(it.id === 'meta' ? T : { by: '위조', byEmail: by, role: 'manager' })
    } as unknown as Graph;
  }
  const readAs = async (by: string, at: string, history: () => Promise<IRoleHistory | 'hold' | undefined>): Promise<ITrainState> => {
    const store = new TrainingStore(trainingGraph(by, at), LOC, 'C');
    store.reviewers = () => ['new@x', 'boss@x'];
    store.history = history;
    return (await store.read({ id: 'f', name: 't1', webUrl: '' }, 2026))!;
  };
  it('선생님이 본문에 담당자라고 적어 쓴 확인 파일은 인정하지 않는다(파일 본문은 읽지도 않음)', async () => {
    const h = await readRoleHistory(fakeRoleGraph().g, LOC, { mails: ['boss@x'] });
    const s = await readAs('x@x', '2026-08-02T00:00:00Z', async () => h);
    expect(statusOf(s, 't@x')).toBe('submitted');
    expect(s.reviewFlags).toEqual({ 't@x': 'recheck' });
    expect(s.untrustedReviews).toBe(1);
  });
  it('그때 이 부서 담당자였던 분의 확인은 인정(예전 담당자 꼬리표)', async () => {
    const h = await readRoleHistory(fakeRoleGraph().g, LOC, { mails: ['boss@x'] });
    const s = await readAs('old@x', '2026-04-01T00:00:00Z', async () => h);
    expect(statusOf(s, 't@x')).toBe('ok');
    expect(s.reviewFlags).toEqual({ 't@x': 'past' });
  });
  it('R3C-1 명단을 믿을 수 없을 때·판 기록을 못 읽을 때는 확인 보류: 확인 완료로 세지 않는다(위조 확인이 통과하지 않게)', async () => {
    const s = await readAs('x@x', '2026-08-02T00:00:00Z', async () => 'hold');
    expect(statusOf(s, 't@x')).toBe('submitted');
    expect(s.reviewFlags).toEqual({ 't@x': 'hold' });
    expect(s.heldReviews).toBe(1);
    // 보류는 '인정하지 않음' 안내 수에 넣지 않는다(따로 안내)
    expect(s.untrustedReviews).toBeUndefined();
    const s2 = await readAs('x@x', '2026-08-02T00:00:00Z', () => Promise.reject(status(503)));
    expect(statusOf(s2, 't@x')).toBe('submitted');
    expect(s2.reviewFlags).toEqual({ 't@x': 'hold' });
  });
  it('R3C-1 보호 전 확인: 처음 명단에 없는 분이 남긴 것은 인정하지 않고(다시 확인 필요), 처음 명단의 담당자 것은 인정', async () => {
    const h = await readRoleHistory(fakeRoleGraph().g, LOC, { mails: ['boss@x'] });
    const forged = await readAs('x@x', '2026-02-01T00:00:00Z', async () => h);
    expect(statusOf(forged, 't@x')).toBe('submitted');
    expect(forged.reviewFlags).toEqual({ 't@x': 'early' });
    expect(forged.untrustedReviews).toBe(1);
    const real = await readAs('old@x', '2026-02-01T00:00:00Z', async () => h);
    expect(statusOf(real, 't@x')).toBe('ok');
    expect(real.reviewFlags).toEqual({ 't@x': 'before' });
  });
  it('R3C-1 명단 파일을 지우고 선생님이 다시 만들면(기본 관리자 판이 없음) 앞선 확인은 보호 전이라도 인정하지 않는다', async () => {
    const g = {
      call: async <T>(_m: string, p: string): Promise<T> => {
        if (p.indexOf(roleRecordPath(LOC)) === 0) return { id: 'R', createdDateTime: '2026-09-01T00:00:00Z' } as unknown as T;
        if (p.indexOf('/items/R/versions?') >= 0) return { value: [{ id: '1.0', lastModifiedBy: { user: { email: 'x@x' } }, lastModifiedDateTime: '2026-09-01T00:00:00Z' }] } as unknown as T;
        return enc(rec(['x@x'], ['x@x'])) as unknown as T;
      }
    } as unknown as Pick<Graph, 'call'>;
    const h = await readRoleHistory(g, LOC, { mails: ['boss@x'] });
    const s = await readAs('x@x', '2026-08-02T00:00:00Z', async () => h);
    expect(statusOf(s, 't@x')).toBe('submitted');
    expect(s.reviewFlags).toEqual({ 't@x': 'early' });
  });
  it('R3C-6 앱이 이미 읽은 판 사슬(wasInRoleAt)이 답하면 그것을 쓰고, 모르면 판 기록으로 본다', async () => {
    const h = (await readRoleHistory(fakeRoleGraph().g, LOC, { mails: ['boss@x'] }))!;
    const asked: string[] = [];
    const yes = (p: string[], m: string): boolean => {
      asked.push(`${p.join('.')} ${m}`);
      return p[0] === 'training';
    };
    expect(await pastVerdict(h, 'd1', { by: 'z@x', at: '2026-07-01T00:00:00Z' }, yes)).toBe('past');
    expect(asked).toEqual(['admins z@x', 'training.managers.d1 z@x']);
    expect(await pastVerdict(h, 'd1', { by: 'old@x', at: '2026-04-01T00:00:00Z' }, () => false)).toBeUndefined();
    expect(await pastVerdict(h, 'd1', { by: 'old@x', at: '2026-04-01T00:00:00Z' }, () => undefined)).toBe('past');
    // 기본 관리자는 늘 관리자
    expect(await pastVerdict(h, 'd1', { by: 'boss@x', at: '2026-07-01T00:00:00Z' }, () => false)).toBe('past');
  });
  it('trustReviews는 판정만 믿는다(past·before만 인정, early·hold는 꼬리표만)', () => {
    const st: ITrainState = { t: T, subs: [{ email: 't@x', at: '2026-01-10T00:00:00Z' }], oks: [{ email: 't@x', at: '2026-04-01T00:00:00Z', by: 'old@x' }], redos: [] };
    expect(statusOf(trustReviews(st, ['new@x']), 't@x')).toBe('submitted');
    const ok = trustReviews(st, ['new@x'], { [reviewKey('ok', 't@x')]: 'before' });
    expect(statusOf(ok, 't@x')).toBe('ok');
    expect(ok.reviewFlags).toEqual({ 't@x': 'before' });
    (['early', 'hold'] as const).forEach((v) => {
      const no = trustReviews(st, ['new@x'], { [reviewKey('ok', 't@x')]: v });
      expect(statusOf(no, 't@x')).toBe('submitted');
      expect(no.reviewFlags).toEqual({ 't@x': v });
    });
  });
  it('R2F-3 이름만 적힌 연수 담당자를 찾는다', () => {
    expect(nameOnlyManagers({ training: { managers: { d1: [{ name: '가', email: 'a@x' }, { name: '나' }] } } }, 'd1').map((p) => p.name)).toEqual(['나']);
  });
});

// ---------------------------------------------------------------- 가짜 SharePoint

interface IRoleRow {
  PrincipalId: number;
  Member?: { Email?: string; PrincipalType?: number; LoginName?: string };
}
interface IFile {
  id: string;
  name: string;
  unique?: boolean;
  roles?: IRoleRow[];
  by?: string;
}

/** years: '우리 반' 아래 학년도 폴더. ensure: 메일 → id(없으면 새 번호) */
function fakeSp(o: { files: { [year: number]: IFile[] } | IFile[]; years?: number[]; ensure?: { [mail: string]: number } }): { d: ICenterFolderDeps; log: string[] } {
  const log: string[] = [];
  let uid = 500;
  const all = (): IFile[] => (Array.isArray(o.files) ? o.files : ([] as IFile[]).concat(...Object.keys(o.files).map((k) => (o.files as { [y: number]: IFile[] })[Number(k)])));
  const byItem = (p: string): IFile | undefined => {
    const m = /items\((\w+)\)/.exec(p);
    return m ? all().find((f) => f.id === m[1]) : undefined;
  };
  const d: ICenterFolderDeps = {
    call: async <T>(_m: string, p: string): Promise<T> => {
      log.push(`call ${p}`);
      if (/%EC%9A%B0%EB%A6%AC%20%EB%B0%98\?/.test(p)) return { id: 'ROOT' } as unknown as T;
      if (p.indexOf('/items/ROOT/children') >= 0) return { value: (o.years || []).map((y) => ({ name: `${y}학년도`, folder: {} })) } as unknown as T;
      const y = /(\d{4})%ED%95%99%EB%85%84%EB%8F%84/.exec(p);
      if (y && p.indexOf('?$select=id') > 0) return { id: `Y${y[1]}` } as unknown as T;
      const c = /\/items\/(Y(\d{4})|CERT)\/children/.exec(p);
      if (c) {
        const list = Array.isArray(o.files) ? o.files : (o.files as { [y: number]: IFile[] })[Number(c[2])] || [];
        return {
          value: list.map((f) => ({ id: f.id, name: f.name, file: {}, createdBy: f.by ? { user: { email: f.by } } : undefined, sharepointIds: { siteUrl: 'https://s', listId: 'L', listItemId: f.id } }))
        } as unknown as T;
      }
      throw status(404);
    },
    sp: async <T>(_u: string, m: string, p: string, body?: unknown): Promise<T> => {
      if (m !== 'GET') {
        if (p === 'web/ensureuser') {
          const mail = String((body as { logonName: string }).logonName).split('|').pop()!;
          log.push(`ensure ${mail}`);
          return { Id: (o.ensure && o.ensure[mail]) || uid++ } as unknown as T;
        }
        log.push(`${m} ${p}`);
        return undefined as unknown as T;
      }
      if (p.indexOf('associatedownergroup') >= 0) return { Id: 1 } as unknown as T;
      // 사이트 구성원 그룹 = 21, 방문자 그룹 = 22
      if (p.indexOf('associatedmembergroup') >= 0) return { Id: 21 } as unknown as T;
      if (p.indexOf('associatedvisitorgroup') >= 0) return { Id: 22 } as unknown as T;
      const k = /getbytype\((\d)\)/.exec(p);
      if (k) return { Id: Number(k[1]) * 10 } as unknown as T;
      const f = byItem(p);
      if (p.indexOf('HasUniqueRoleAssignments') >= 0) return { HasUniqueRoleAssignments: !!(f && f.unique) } as unknown as T;
      if (p.indexOf('/roleassignments?') >= 0) return { value: (f && f.roles) || [] } as unknown as T;
      return {} as unknown as T;
    }
  };
  return { d, log };
}
const person = (id: number, email: string, login?: string): IRoleRow => ({ PrincipalId: id, Member: { Email: email, PrincipalType: 1, LoginName: login } });
const group = (id: number, login: string): IRoleRow => ({ PrincipalId: id, Member: { PrincipalType: 8, LoginName: login } });
const changes = (log: string[]): string[] => log.filter((x) => /^(POST|DELETE) /.test(x));

describe('R2F-1 권한 명단을 믿을 수 없으면 파일·폴더 권한을 맞추지 않는다', () => {
  (['absent', 'untrusted', 'error'] as const).forEach((k) =>
    it(`명단 상태 ${k}`, async () => {
      roleKind(k);
      // 읽기 오류는 '명단 옮기기'를 시키지 않는다(R3U-11)
      const note = k === 'error' ? ROLES_READ_FAIL_NOTE : ROLES_WAIT_NOTE;
      const f = fakeSp({ files: { 2026: [{ id: '1', name: '학생 상세 1-1.xlsx', unique: true, roles: [{ PrincipalId: 1 }, person(7, 'other-admin@x')] }] }, years: [2026] });
      const a = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x']);
      expect(a).toMatchObject({ ok: false, waiting: true, error: note });
      const b = await lockAllClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x']);
      expect(b).toMatchObject({ ok: false, waiting: true });
      const c = await syncCertFiles(f.d, 'D', 'CERT', ['boss@x']);
      expect(c).toMatchObject({ ok: false, waiting: true });
      const e = await secureCenterFolder(f.d, LOC, ['boss@x']);
      expect(e).toMatchObject({ ok: false, error: note });
      expect(f.log).toEqual([]);
      expect(classLockNote(a)!.text).toBe(note);
      if (k === 'error') expect(note).not.toContain('명단 옮기기');
    })
  );
  it('명단을 믿을 수 있으면 맞춘다', async () => {
    roleKind('record');
    const f = fakeSp({ files: [{ id: '1', name: '학생 상세 1-1.xlsx' }] });
    expect((await lockClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x'])).locked).toBe(1);
  });
});

describe('R2C-3 담임 명단을 못 읽었거나 비면 명단 학년도 반 파일은 건드리지 않는다', () => {
  it('담임 줄이 없는 반은 undefined(관리자만으로 바꾸지 않음)', () => {
    expect(classViewers([], [], 1, 1)).toBeUndefined();
    expect(classViewers([{ grade: 1, cls: 2, teacherName: '가', teacherEmail: 'ga@x' }], [], 1, 1)).toBeUndefined();
  });
  it('빈 명단으로 돌려도 아무 권한도 바꾸지 않는다(담임 명단에 없는 반이라고 알림)', async () => {
    const f = fakeSp({ files: [{ id: '1', name: '학생 상세 1-1.xlsx', unique: true, roles: [{ PrincipalId: 1 }, person(7, 'boss@x'), person(8, 'ga@x')] }] });
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], (g, c) => classViewers([], [], g, c));
    expect(changes(f.log)).toEqual([]);
    expect(r.skipped).toEqual(['1-1']);
    expect(classLockNote(r)!.text).toContain('담임 명단에 없는 반');
  });
  it('담임 명단을 쓸 수 없으면(viewers 없음) 명단 학년도는 건너뛰고 알린다', async () => {
    const f = fakeSp({ files: { 2026: [{ id: '1', name: '학생 상세 1-1.xlsx', unique: true, roles: [{ PrincipalId: 1 }, person(8, 'ga@x')] }] }, years: [2026] });
    const r = await lockAllClassFiles(f.d, LOC, 2026, ['boss@x'], undefined);
    expect(changes(f.log)).toEqual([]);
    expect(r.waitYears).toEqual([2026]);
    expect(classLockNote(r)!.ok).toBe(false);
    expect(classLockNote(r)!.text).toContain('2026학년도');
  });
});

describe('R2F-5 모든 학년도의 반 파일', () => {
  it('명단 학년도는 담임까지, 지난·다음 학년도는 관리자만, 아직 끝나지 않은 학년도는 그대로', async () => {
    const f = fakeSp({
      files: {
        2025: [{ id: '25', name: '학생 상세 1-1.xlsx', unique: true, roles: [{ PrincipalId: 1 }, person(7, 'boss@x'), person(9, 'lastyear@x')] }],
        2026: [{ id: '26', name: '학생 상세 1-1.xlsx' }],
        2027: [{ id: '27', name: '학생 상세 1-1.xlsx' }],
        2028: [{ id: '28', name: '학생 상세 1-1.xlsx' }]
      },
      years: [2025, 2026, 2027, 2028],
      ensure: { 'boss@x': 7, 'ga@x': 8 }
    });
    const r = await lockAllClassFiles(f.d, LOC, 2027, ['boss@x'], () => ['ga@x'], undefined, 2026);
    expect(r.ok).toBe(true);
    expect(r.years).toEqual([2025, 2027, 2028]);
    // 지난 학년도: 예전 담임은 빠지고 관리자만
    expect(f.log).toContain("DELETE web/lists(guid'L')/items(25)/roleassignments/getbyprincipalid(9)");
    // 아직 끝나지 않은 2026학년도는 건드리지 않음
    expect(f.log.some((x) => /items\(26\)/.test(x))).toBe(false);
    // 명단 학년도: 담임 들어감 / 미리 올린 학년도: 관리자만
    expect(f.log).toContain("POST web/lists(guid'L')/items(27)/roleassignments/addroleassignment(principalid=8,roledefid=30)");
    expect(f.log.some((x) => /items\(28\)\/roleassignments\/addroleassignment\(principalid=8,/.test(x))).toBe(false);
    expect(f.log).toContain("POST web/lists(guid'L')/items(28)/roleassignments/addroleassignment(principalid=7,roledefid=30)");
  });
});

describe('R2C-4 앱이 넣은 사람만 뺀다', () => {
  const ITEM = { listId: 'L', listItemId: '5' };
  const ctx = async (f: { d: ICenterFolderDeps }): Promise<ReturnType<typeof siteCtx>> => siteCtx(f.d, 'https://s');
  it('기록이 없는 파일(앞 버전이 잠금): 사람은 앱이 넣은 것으로 보고 빼고, 사이트 구성원 그룹도 빼지만 다른 그룹·공유 링크는 둔다(R3C-2)', async () => {
    const f = fakeSp({
      files: [{ id: '5', name: 'x', unique: true, roles: [{ PrincipalId: 1 }, person(7, 'boss@x'), person(9, 'old@x'), group(20, 'SharingLinks.abc'), group(21, '구성원'), group(25, '학년부')] }]
    });
    const r = await syncItemRights(f.d, await ctx(f), ITEM, ['boss@x']);
    expect(r.removed).toEqual(['old@x', '구성원']);
    expect(r.kept).toEqual(['SharingLinks.abc', '학년부']);
    expect(r.keptGroups).toBe(2);
    expect(changes(f.log)).toEqual(["DELETE web/lists(guid'L')/items(5)/roleassignments/getbyprincipalid(9)", "DELETE web/lists(guid'L')/items(5)/roleassignments/getbyprincipalid(21)"]);
    expect(r.grants).toEqual([7]);
  });
  it('메일과 UPN이 다른 분은 SharePoint 사용자 id로 견줘 넣고 빼기를 되풀이하지 않는다', async () => {
    // 권한 목록에는 UPN(다른 모양)만 보이는 분: 명단 메일로 ensureuser 하면 같은 id(9)
    const f = fakeSp({ files: [{ id: '5', name: 'x', unique: true, roles: [{ PrincipalId: 1 }, person(7, 'boss@x'), person(9, '', 'i:0#.f|membership|t.upn@x')] }], ensure: { 'teacher.mail@x': 9 } });
    const r = await syncItemRights(f.d, await ctx(f), ITEM, ['boss@x', 'teacher.mail@x']);
    expect(changes(f.log)).toEqual([]);
    expect(r).toMatchObject({ fixed: false, added: [], removed: [] });
    expect(r.grants).toEqual([7, 9]);
  });
  it('기록이 있으면 기록에 있는 사람만 뺀다(사이트 소유자가 손으로 넣은 분은 둠), 기록을 못 읽으면 아무도 빼지 않는다', async () => {
    const roles = [{ PrincipalId: 1 }, person(7, 'boss@x'), person(9, 'old@x'), person(10, 'manual@x')];
    const f = fakeSp({ files: [{ id: '5', name: 'x', unique: true, roles }] });
    const r = await syncItemRights(f.d, await ctx(f), ITEM, ['boss@x'], [7, 9]);
    expect(r.removed).toEqual(['old@x']);
    expect(r.kept).toEqual(['manual@x']);
    const f2 = fakeSp({ files: [{ id: '5', name: 'x', unique: true, roles }] });
    const r2 = await syncItemRights(f2.d, await ctx(f2), ITEM, ['boss@x'], 'unreadable');
    expect(r2.removed).toEqual([]);
    expect(changes(f2.log)).toEqual([]);
  });
  it('반 파일 잠그기가 기록을 읽고, 바뀐 파일만 기록에 남긴다', async () => {
    let saved: IGrantMap | undefined;
    const marks: IGrantStore = {
      load: async () => ({ 'l|1': [7, 9] }),
      save: async (c) => {
        saved = c;
      }
    };
    const f = fakeSp({
      files: [
        { id: '1', name: '학생 상세 1-1.xlsx', unique: true, roles: [{ PrincipalId: 1 }, person(7, 'boss@x'), person(9, 'old@x'), group(20, 'SharingLinks.x')] },
        { id: '2', name: '학생 상세 1-2.xlsx' }
      ],
      ensure: { 'boss@x': 7, 'ga@x': 8, 'na@x': 11 }
    });
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], (_g, c) => [c === 1 ? 'ga@x' : 'na@x'], marks);
    expect(r).toMatchObject({ ok: true, locked: 1, fixed: 1, foreign: 1 });
    expect(saved).toEqual({ 'l|1': [7, 8], 'l|2': [7, 11] });
    expect(classLockNote(r)!.text).toContain('앱이 넣지 않은');
  });
  it('연수증 파일도 같은 규칙', async () => {
    const f = fakeSp({ files: [{ id: '1', name: 'a.pdf', by: 't@x', unique: true, roles: [{ PrincipalId: 1 }, person(7, 'old@x'), person(8, 't@x'), group(20, 'SharingLinks.y')] }] });
    const r = await syncCertFiles(f.d, 'D', 'CERT', ['boss@x']);
    expect(r).toMatchObject({ ok: true, fixed: 1, foreign: 1 });
    expect(f.log).toContain("DELETE web/lists(guid'L')/items(1)/roleassignments/getbyprincipalid(7)");
    expect(f.log.some((x) => /getbyprincipalid\((8|20)\)/.test(x))).toBe(false);
  });
  it('관리자 기록 폴더: 메일과 UPN이 다른 담당자를 빼지 않는다', async () => {
    roleKind('record');
    const sp: string[] = [];
    const d: ICenterFolderDeps = {
      call: async <T>(_m: string, p: string): Promise<T> => (p.indexOf('sharepointIds') >= 0 ? { sharepointIds: { siteUrl: 'https://s', listId: 'L', listItemId: '1' } } : { id: 'C' }) as unknown as T,
      sp: async <T>(_u: string, m: string, p: string, body?: unknown): Promise<T> => {
        if (p === 'web/ensureuser') return { Id: String((body as { logonName: string }).logonName).indexOf('mgr.mail@x') >= 0 ? 9 : 50 } as unknown as T;
        if (m !== 'GET') sp.push(`${m} ${p}`);
        if (p.indexOf('associatedownergroup') >= 0) return { Id: 1 } as unknown as T;
        if (p.indexOf('getbytype') >= 0) return { Id: 3 } as unknown as T;
        if (p.indexOf('HasUniqueRoleAssignments') >= 0) return { HasUniqueRoleAssignments: true } as unknown as T;
        if (p.indexOf('/roleassignments?') >= 0) return { value: [{ PrincipalId: 1 }, person(7, 'boss@x'), person(9, '', 'i:0#.f|membership|mgr.upn@x')] } as unknown as T;
        return {} as unknown as T;
      }
    };
    const r = await secureCenterFolder(d, LOC, ['boss@x', 'mgr.mail@x']);
    expect(r.ok).toBe(true);
    expect(sp).toEqual([]);
  });
});

describe('R2C-4 앱 권한 기록 파일', () => {
  function fakeGraph(by: string, items: IGrantMap | undefined): { g: Graph; written: unknown[] } {
    const written: unknown[] = [];
    const g = {
      call: async <T>(m: string, p: string): Promise<T> => {
        if (m === 'GET' && p.indexOf('lastModifiedBy') >= 0) {
          if (!items) throw status(404);
          return { id: 'G', lastModifiedBy: { user: { email: by } } } as unknown as T;
        }
        if (m === 'GET' && p === '/drives/D/items/G/content') return enc({ v: 1, items }) as unknown as T;
        throw status(404);
      }
    } as unknown as Graph;
    return { g, written };
  }
  it('믿을 수 있는 분이 쓴 기록만 읽는다(아니면 빈 기록), 없으면 빈 기록, 오류면 undefined', async () => {
    expect(await grantStore(fakeGraph('boss@x', { 'l|1': [7] }).g, LOC, ['BOSS@x']).load()).toEqual({ 'l|1': [7] });
    expect(await grantStore(fakeGraph('teacher@x', { 'l|1': [] }).g, LOC, ['boss@x']).load()).toEqual({});
    expect(await grantStore(fakeGraph('boss@x', undefined).g, LOC, ['boss@x']).load()).toEqual({});
    const bad = { call: async (): Promise<never> => Promise.reject(status(503)) } as unknown as Graph;
    expect(await grantStore(bad, LOC, ['boss@x']).load()).toBeUndefined();
  });
});
