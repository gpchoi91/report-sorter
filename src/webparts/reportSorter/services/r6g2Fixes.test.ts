/**
 * 6회차 g2 고침 시험(가짜 이름·가짜 SharePoint만 씀. 실제 학교 시스템에는 보내지 않는다)
 *  - R5F-4 기록 없이 이미 잠긴 반 파일(손으로 공유한 부담임·상담 선생님 등)의 사람은 첫 잠금에서 빼지 않고 이름을 알린다
 *  - R5U-8 보류·그대로 둔 분 안내는 앞 5명 + '외 N명'
 */
import { ICenterFolderDeps } from './centerFolder';
import { IClassLockResult, IGrantMap, IGrantStore, certHeldNote, classLockNote, lockClassFiles, shortList, syncCertFiles } from './classFileLock';

const status = (s: number): Error => Object.assign(new Error(`e${s}`), { status: s });
const LOC = { driveId: 'D', path: 'S', folderId: 'F' };

interface IRow {
  PrincipalId: number;
  Member?: { Email?: string; PrincipalType?: number; LoginName?: string };
}
const person = (id: number, email: string): IRow => ({ PrincipalId: id, Member: { Email: email, PrincipalType: 1 } });
const group = (id: number, login: string): IRow => ({ PrincipalId: id, Member: { PrincipalType: 8, LoginName: login } });

/** 이미 잠긴 반 파일(또는 연수증 파일) 하나가 든 가짜 SharePoint(구성원 그룹 21) */
function fakeSp(roles: IRow[], ensure: { [m: string]: number }): { d: ICenterFolderDeps; log: string[] } {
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
      if (p.indexOf('/roleassignments?') >= 0) return { value: roles } as unknown as T;
      return {} as unknown as T;
    }
  };
  return { d, log };
}
const deletes = (log: string[]): number[] => log.filter((x) => x.indexOf('DELETE') === 0).map((x) => Number(/getbyprincipalid\((\d+)\)/.exec(x)![1]));

/** 기록 저장소(가짜). items = 읽어 줄 기록(기록 파일이 없던 학교는 {}) */
const fakeMarks = (items: IGrantMap): { marks: IGrantStore; saved: IGrantMap[] } => {
  const saved: IGrantMap[] = [];
  return {
    saved,
    marks: {
      load: async () => items,
      read: async () => ({ items }),
      save: async (c) => {
        saved.push(c);
      }
    }
  };
};

describe('R5F-4 첫 반 파일 잠금: 기록 없이 손으로 공유한 분은 빼지 않는다', () => {
  const roles = (): IRow[] => [{ PrincipalId: 1 }, person(7, 'boss@x'), person(8, 'ga@x'), person(9, 'co-teacher@x'), person(10, 'counsel@x'), group(21, '학교 구성원')];

  it('기록 파일이 없던 첫 잠금: 담임·관리자는 그대로, 손으로 공유한 두 분은 빼지 않고 이름과 함께 알린다(모든 선생님 그룹은 뺌)', async () => {
    const f = fakeSp(roles(), { 'boss@x': 7, 'ga@x': 8 });
    const m = fakeMarks({});
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x'], m.marks);
    expect(deletes(f.log)).toEqual([21]);
    expect(r).toMatchObject({ ok: true, foreign: 1, keptPeople: ['co-teacher@x', 'counsel@x'] });
    // 새 기록에는 앱이 맡을 분(관리자·담임)만: 손으로 공유한 분은 다음에도 빼지 않는다
    expect(m.saved).toEqual([{ 'l|1': [7, 8] }]);
    const note = classLockNote(r)!;
    expect(note.text).toContain('co-teacher@x, counsel@x');
    // 처음 맞춤(기록 파일 없음)으로 둔 분은 결과가 정상이 아니고 반별로 보인다(R6C-1·R6F-3)
    expect(note.text).toContain('손으로 공유한 분으로 보고 빼지 않았습니다');
    expect(note.ok).toBe(false);
    expect(note.detail).toBe('1-1: co-teacher@x, counsel@x');
  });

  it('다른 파일(연수증)의 기록만 있고 이 반 파일 줄이 없어도 같다', async () => {
    const f = fakeSp(roles(), { 'boss@x': 7, 'ga@x': 8 });
    const m = fakeMarks({ 'l|99': [7] });
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x'], m.marks);
    expect(deletes(f.log)).toEqual([21]);
    expect(r.keptPeople).toEqual(['co-teacher@x', 'counsel@x']);
  });

  it('기록이 생긴 뒤에는 앱이 넣은 옛 담임만 빠지고, 손으로 공유한 분은 계속 남는다', async () => {
    const f = fakeSp(roles(), { 'boss@x': 7, 'na@x': 11 });
    const m = fakeMarks({ 'l|1': [7, 8] });
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['na@x'], m.marks);
    expect(deletes(f.log).sort((a, b) => a - b)).toEqual([8, 21]);
    expect(r.keptPeople).toEqual(['co-teacher@x', 'counsel@x']);
  });

  it('연수증 파일은 앞 버전이 잠갔으므로 예전대로(기록 줄이 없으면 사람은 앱이 넣은 것으로 봄)', async () => {
    const f = fakeSp([{ PrincipalId: 1 }, person(7, 'mgr@x'), person(8, 't@x'), person(9, 'oldmgr@x')], { 'mgr@x': 7, 't@x': 8 });
    const m = fakeMarks({});
    await syncCertFiles(f.d, 'D', 'CERT', ['mgr@x'], m.marks);
    expect(deletes(f.log)).toEqual([9]);
  });
});

describe('R5U-8 안내에 나열하는 메일은 앞 5명 + 외 N명', () => {
  const many = ['a1@x', 'a2@x', 'a3@x', 'a4@x', 'a5@x', 'a6@x', 'a7@x', 'a8@x'];
  it('shortList', () => {
    expect(shortList(many)).toBe('a1@x, a2@x, a3@x, a4@x, a5@x 외 3명');
    expect(shortList(many.slice(0, 5))).toBe('a1@x, a2@x, a3@x, a4@x, a5@x');
    expect(shortList([])).toBe('');
  });
  it('반 파일 보류·그대로 둔 분, 연수증 보류 안내', () => {
    const r: IClassLockResult = { ok: true, locked: 0, fixed: 1, same: 0, skipped: [], unknown: [], held: many, heldFiles: 4, foreign: 2, keptPeople: many };
    const text = classLockNote(r)!.text;
    expect(text).toContain('a5@x 외 3명');
    expect(text).not.toContain('a6@x');
    const c = certHeldNote({ held: many })!;
    expect(c).toContain('a5@x 외 3명');
    expect(c).not.toContain('a8@x');
  });
});
