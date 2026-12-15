/**
 * 4회차 g2 고침 시험(가짜 이름·가짜 드라이브·가짜 SharePoint만 씀. 실제 학교 시스템에는 보내지 않는다)
 *  - R3C-2 반·연수증 파일에 남은 사이트 구성원·방문자 그룹·모든 사용자 그룹은 빼고, 다른 그룹·링크가 남으면 '정상'으로 보이지 않음
 *  - R3C-3 믿지 못한 권한 기록은 보류(그 파일에서 아무도 빼지 않음), 다시 맞춘 파일부터 새 기록
 *  - R3F-13 권한 기록을 믿는 쓴 분 = 관리자·간편 관리센터 담당자·기본 관리자(+그때 관리자)
 *  - R3C-10 기록 폴더 잠김 확인은 ensureuser(쓰기)를 하지 않음
 *  - R3U-12 반 파일 잠금 실패에 영어 원문을 붙이지 않음
 */
import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import * as config from './config';
import * as store from './store';
import { ICenterFolderDeps, centerFolderLocked } from './centerFolder';
import { IClassLockResult, IGrantMap, appGrantStore, classLockNote, grantStore, isWideGroup, lockClassFiles, syncCertFiles } from './classFileLock';
import { Graph } from './graph';

const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

const enc = (v: unknown): ArrayBuffer => {
  const b = new TextEncoder().encode(typeof v === 'string' ? v : JSON.stringify(v));
  const out = new ArrayBuffer(b.length);
  new Uint8Array(out).set(b);
  return out;
};
const status = (s: number, message: string = `e${s}`): Error => Object.assign(new Error(message), { status: s });
const LOC = { driveId: 'D', path: 'S', folderId: 'F' };

afterEach(() => jest.restoreAllMocks());

interface IRow {
  PrincipalId: number;
  Member?: { Email?: string; PrincipalType?: number; LoginName?: string };
}
const person = (id: number, email: string): IRow => ({ PrincipalId: id, Member: { Email: email, PrincipalType: 1 } });
const group = (id: number, login: string, type: number = 8): IRow => ({ PrincipalId: id, Member: { PrincipalType: type, LoginName: login } });

/** 반 파일 하나가 든 가짜 SharePoint(구성원 그룹 21, 방문자 그룹 22). fail: 권한 목록 읽기에서 던질 오류 */
function fakeSp(roles: IRow[], o: { ensure?: { [m: string]: number }; fail?: Error } = {}): { d: ICenterFolderDeps; log: string[] } {
  const log: string[] = [];
  const d: ICenterFolderDeps = {
    call: async <T>(_m: string, p: string): Promise<T> => {
      if (p.indexOf('?$select=id') > 0 && p.indexOf('children') < 0) return { id: 'DIR' } as unknown as T;
      if (p.indexOf('/items/DIR/children') >= 0 || p.indexOf('/items/CERT/children') >= 0)
        return { value: [{ id: '1', name: '학생 상세 1-1.xlsx', file: {}, createdBy: { user: { email: 't@x' } }, sharepointIds: { siteUrl: 'https://s', listId: 'L', listItemId: '1' } }] } as unknown as T;
      throw status(404);
    },
    sp: async <T>(_u: string, m: string, p: string, body?: unknown): Promise<T> => {
      if (m !== 'GET') {
        if (p === 'web/ensureuser') {
          const mail = String((body as { logonName: string }).logonName).split('|').pop()!;
          return { Id: (o.ensure && o.ensure[mail]) || 99 } as unknown as T;
        }
        log.push(`${m} ${p}`);
        return undefined as unknown as T;
      }
      if (p.indexOf('associatedownergroup') >= 0) return { Id: 1 } as unknown as T;
      if (p.indexOf('associatedmembergroup') >= 0) return { Id: 21 } as unknown as T;
      if (p.indexOf('associatedvisitorgroup') >= 0) return { Id: 22 } as unknown as T;
      if (p.indexOf('getbytype') >= 0) return { Id: 30 } as unknown as T;
      if (p.indexOf('HasUniqueRoleAssignments') >= 0) return { HasUniqueRoleAssignments: true } as unknown as T;
      if (p.indexOf('/roleassignments?') >= 0) {
        if (o.fail) throw o.fail;
        return { value: roles } as unknown as T;
      }
      return {} as unknown as T;
    }
  };
  return { d, log };
}
const deletes = (log: string[]): number[] => log.filter((x) => x.indexOf('DELETE') === 0).map((x) => Number(/getbyprincipalid\((\d+)\)/.exec(x)![1]));

describe('R3C-2 상속이 끊긴 반 파일에 남은 사이트 그룹', () => {
  const ALL_USERS = 'c:0-.f|rolemanager|spo-grid-all-users/0000-tenant';
  it('구성원·방문자 그룹·모든 사용자·팀 구성원 그룹은 기록이 없어도 빼고, 다른 그룹·공유 링크·사람은 둔다', async () => {
    const roles = [
      { PrincipalId: 1 },
      person(7, 'boss@x'),
      person(8, 'ga@x'),
      group(21, '대진 구성원'),
      group(22, '대진 방문자'),
      group(23, ALL_USERS, 4),
      group(24, 'c:0o.c|federateddirectoryclaimprovider|1111-2222'),
      group(26, 'c:0o.c|federateddirectoryclaimprovider|1111-2222_o'),
      group(25, 'SharingLinks.abc.Flexible')
    ];
    const f = fakeSp(roles, { ensure: { 'boss@x': 7, 'ga@x': 8 } });
    // 기록을 읽을 수 없어도(사람은 빼지 않음) 모든 선생님에게 여는 그룹은 뺀다
    const marks = { load: async (): Promise<IGrantMap | undefined> => undefined, save: async (): Promise<void> => undefined };
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x'], marks);
    expect(deletes(f.log).sort()).toEqual([21, 22, 23, 24]);
    expect(r).toMatchObject({ ok: true, fixed: 1, foreign: 1, foreignGroups: 1 });
    // 공유 링크·팀 소유자 그룹이 남아 '정상'이 아님
    const note = classLockNote(r)!;
    expect(note.ok).toBe(false);
    expect(note.text).toContain('공유 링크·그룹·사람');
  });
  it('모든 선생님 그룹만 있었으면 빼고 결과는 정상', async () => {
    const f = fakeSp([{ PrincipalId: 1 }, person(7, 'boss@x'), person(8, 'ga@x'), group(21, '대진 구성원')], { ensure: { 'boss@x': 7, 'ga@x': 8 } });
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x']);
    expect(deletes(f.log)).toEqual([21]);
    expect(r.foreign).toBeUndefined();
    expect(classLockNote(r)!.ok).toBe(true);
  });
  it('사이트 소유자가 손으로 넣은 사람만 남았으면 안내만(정상)', () => {
    const r: IClassLockResult = { ok: true, locked: 0, fixed: 1, same: 0, skipped: [], unknown: [], foreign: 1 };
    const note = classLockNote(r)!;
    expect(note.ok).toBe(true);
    expect(note.text).toContain('앱이 넣지 않은 사람');
  });
  it('연수증 파일도 사이트 구성원 그룹을 뺀다', async () => {
    const f = fakeSp([{ PrincipalId: 1 }, person(7, 'mgr@x'), person(8, 't@x'), group(21, '대진 구성원')], { ensure: { 'mgr@x': 7, 't@x': 8 } });
    const r = await syncCertFiles(f.d, 'D', 'CERT', ['mgr@x']);
    expect(r.ok).toBe(true);
    expect(deletes(f.log)).toEqual([21]);
  });
  it('isWideGroup: 사람·다른 그룹은 아님', () => {
    const c = { wideIds: [21] };
    expect(isWideGroup(c, group(21, 'x'))).toBe(true);
    expect(isWideGroup(c, group(5, 'c:0(.s|true'))).toBe(true);
    expect(isWideGroup(c, group(5, '학년부'))).toBe(false);
    expect(isWideGroup(c, group(5, 'SharingLinks.a.OrganizationView'))).toBe(false);
    expect(isWideGroup(c, person(5, 'c:0(.s|true'))).toBe(false);
  });
});

describe('R3U-12 반 파일 잠금 실패 글', () => {
  it('Graph 영어 원문 대신 쉬운 말', async () => {
    const f = fakeSp([], { fail: status(429, 'Request failed with status 429') });
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x']);
    expect(r.ok).toBe(false);
    expect(r.error).not.toContain('Request failed');
    expect(r.error).toContain('잠시 쉬어 가라고');
    const c = await syncCertFiles(f.d, 'D', 'CERT', ['mgr@x']);
    expect(c.error).not.toContain('Request failed');
  });
});

// ---------------------------------------------------------------- 권한 기록(R3C-3·R3F-13)

/** 권한 기록 파일 하나(쓴 분·고친 때·내용) */
function grantGraph(file: { by: string; at?: string; body: unknown }): { g: Graph } {
  const g = {
    call: async <T>(m: string, p: string): Promise<T> => {
      if (m === 'GET' && p.indexOf('lastModifiedBy') >= 0) return { id: 'G', lastModifiedBy: { user: { email: file.by } }, lastModifiedDateTime: file.at } as unknown as T;
      if (m === 'GET' && p.indexOf('/items/G/content') >= 0) return enc(file.body) as unknown as T;
      throw status(404);
    }
  } as unknown as Graph;
  return { g };
}

describe('R3C-3 믿지 못한 권한 기록은 보류', () => {
  it('믿지 못하는 분이 고친 기록: 사람 목록은 버리고 적힌 파일은 모두 보류(그 파일에서는 아무도 빼지 않음)', async () => {
    const { g } = grantGraph({ by: 'teacher@x', body: { v: 1, items: { 'l|1': [7, 9] }, hold: ['l|3'] } });
    const st = grantStore(g, LOC, ['boss@x']);
    expect(await st.read!()).toEqual({ items: {}, hold: ['l|1', 'l|3'] });
    expect(await st.load()).toEqual({});
  });
  it('보류된 반 파일에서는 앱이 넣었던 분도 빼지 않고 남겨 알린다', async () => {
    const f = fakeSp([{ PrincipalId: 1 }, person(7, 'boss@x'), person(9, 'old@x')], { ensure: { 'boss@x': 7, 'ga@x': 8 } });
    let saved: IGrantMap | undefined;
    const marks = {
      load: async (): Promise<IGrantMap> => ({}),
      read: async () => ({ items: {}, hold: ['l|1'] }),
      save: async (c: IGrantMap): Promise<void> => {
        saved = c;
      }
    };
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x'], marks);
    expect(deletes(f.log)).toEqual([]);
    expect(r.foreign).toBe(1);
    // 다시 맞춘 파일은 새 기록(이번에 앱이 넣은 분)으로
    expect(saved).toEqual({ 'l|1': [7, 8] });
  });
  it('보류 파일을 다시 맞추면 보류에서 빠지고, 남은 파일은 보류로 이어진다(믿는 분이 다시 쓴 뒤에도)', async () => {
    const { g } = grantGraph({ by: 'teacher@x', body: { v: 1, items: { 'l|1': [7], 'l|2': [8] } } });
    let written: unknown;
    jest.spyOn(store, 'updateJson').mockImplementation(async (_g, _l, _r, mutate) => {
      written = (mutate as (c: unknown) => unknown)({ v: 1, items: { 'l|1': [7], 'l|2': [8] } });
      return written as never;
    });
    const st = grantStore(g, LOC, ['boss@x']);
    await st.read!();
    await st.save({ 'l|1': [7, 11] });
    expect(written).toEqual({ v: 1, items: { 'l|1': [7, 11] }, hold: ['l|2'] });
    // 믿는 분이 쓴 기록(보류 있음)을 이어서 쓸 때
    const t = grantGraph({ by: 'boss@x', body: { v: 1, items: { 'l|1': [7, 11] }, hold: ['l|2'] } });
    const st2 = grantStore(t.g, LOC, ['boss@x']);
    expect(await st2.read!()).toEqual({ items: { 'l|1': [7, 11] }, hold: ['l|2'] });
    jest.spyOn(store, 'updateJson').mockImplementation(async (_g, _l, _r, mutate) => {
      written = (mutate as (c: unknown) => unknown)({ v: 1, items: { 'l|1': [7, 11] }, hold: ['l|2'] });
      return written as never;
    });
    await st2.save({ 'l|2': [8, 12] });
    expect(written).toEqual({ v: 1, items: { 'l|1': [7, 11], 'l|2': [8, 12] } });
  });
});

describe('R3F-13 권한 기록을 믿는 쓴 분', () => {
  const status0 = (roles: config.IRoleStatus['roles']): void => {
    jest.spyOn(config, 'roleStatus').mockReturnValue({
      kind: 'record',
      tampered: false,
      fromCache: false,
      since: true,
      fileDiff: [],
      fileRoles: {},
      roles,
      origin: [{ name: '기본', email: 'boss@x' }],
      orphans: [],
      requests: [],
      guarded: false,
      versioningOff: false,
      successorSaved: false
    });
  };
  const roles = { admins: [{ name: '관', email: 'adm@x' }], m365: { managers: [{ name: '엠', email: 'm365@x' }] }, training: { managers: { d1: [{ name: '연', email: 'tr@x' }] } } };
  const body = { v: 1, items: { 'l|1': [7] } };
  it('관리자·간편 관리센터 담당자·기본 관리자는 믿고, 연수 담당자는 믿지 않는다', async () => {
    status0(roles);
    jest.spyOn(config, 'wasInRoleAt').mockReturnValue(undefined);
    for (const by of ['adm@x', 'M365@x', 'boss@x']) expect(await appGrantStore(grantGraph({ by, body }).g, LOC).load()).toEqual({ 'l|1': [7] });
    expect(await appGrantStore(grantGraph({ by: 'tr@x', body }).g, LOC).load()).toEqual({});
  });
  it('기록을 고친 그때 관리자였던 분(지금은 아님)의 기록은 믿는다(관리자가 바뀌어도 기록이 날아가지 않게)', async () => {
    status0(roles);
    const spy = jest.spyOn(config, 'wasInRoleAt').mockImplementation((p, m) => p[0] === 'admins' && m === 'former@x');
    expect(await appGrantStore(grantGraph({ by: 'former@x', at: '2026-05-01T00:00:00Z', body }).g, LOC).load()).toEqual({ 'l|1': [7] });
    expect(spy).toHaveBeenCalledWith(['admins'], 'former@x', '2026-05-01T00:00:00Z');
    expect(await appGrantStore(grantGraph({ by: 'other@x', at: '2026-05-01T00:00:00Z', body }).g, LOC).load()).toEqual({});
  });
});

describe('R3C-10 기록 폴더 잠김 확인은 읽기만', () => {
  it('메일과 UPN이 다른 분은 사이트 사용자를 찾아 견주고, ensureuser는 부르지 않는다', async () => {
    const calls: string[] = [];
    const d: ICenterFolderDeps = {
      call: async <T>(_m: string, p: string): Promise<T> => (p.indexOf('sharepointIds') >= 0 ? { sharepointIds: { siteUrl: 'https://s', listId: 'L', listItemId: '1' } } : { id: 'C' }) as unknown as T,
      sp: async <T>(_u: string, m: string, p: string): Promise<T> => {
        calls.push(`${m} ${p}`);
        if (p.indexOf('associatedownergroup') >= 0) return { Id: 1 } as unknown as T;
        if (p.indexOf('HasUniqueRoleAssignments') >= 0) return { HasUniqueRoleAssignments: true } as unknown as T;
        if (p.indexOf('/roleassignments?') >= 0)
          return { value: [{ PrincipalId: 1 }, person(7, 'boss@x'), { PrincipalId: 9, Member: { PrincipalType: 1, LoginName: 'i:0#.f|membership|mgr.upn@x' } }] } as unknown as T;
        if (p.indexOf("getbyemail('mgr.mail%40x')") >= 0) return { Id: 9 } as unknown as T;
        throw status(404);
      }
    };
    expect(await centerFolderLocked(d, LOC, ['boss@x', 'mgr.mail@x'])).toBe(true);
    expect(calls.some((c) => c.indexOf('ensureuser') >= 0 || c.indexOf('POST') === 0)).toBe(false);
    // 못 찾으면 '모름' = 잠겼다고 보지 않음
    expect(await centerFolderLocked(d, LOC, ['boss@x', 'nobody@x'])).toBe(false);
    expect(calls.some((c) => c.indexOf('ensureuser') >= 0)).toBe(false);
  });
});
