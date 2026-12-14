import { IClassWant, planAu } from './classPassword';
import { DEFAULT_AU_STUDENT_RE, auStudentRe, filterAuStudents, loadTenantAdminIds } from './auWant';
import { DEFAULT_STUDENT_PATTERN } from './graphRunner';
import { applyBlockedChanges, cleanEnrollMarks, ignoredAliases, manualBlockedIso } from './enrollMarks';
import { aliasesOf } from './enrollAccounts';
import { ICenterFolderDeps } from './centerFolder';
import { hidePassword, passwordOfFile, primaryPasswordBlock, primaryPasswordFile, showPassword } from './primaryPassword';

// ---------------------------------------------------------------- E-4 담임 비밀번호 관리 단위: 학생 계정만

describe('E-4 관리 단위 수동 맞추기는 학생 계정 모양·관리자 아닌 계정만 넣는다(실행기와 같은 규칙)', () => {
  const want: IClassWant[] = [{ grade: 1, cls: 1, students: ['26_10101@school.kr', 'Teacher@school.kr', '26_10102@school.kr'], teachers: ['hr@school.kr'] }];
  const ids = { '26_10101@school.kr': 's1', 'teacher@school.kr': 't1', '26_10102@school.kr': 'adm', 'hr@school.kr': 'h1' };
  it('기본 모양은 실행기 기본값과 같고, 잘못된 모양이면 기본값', () => {
    expect(DEFAULT_AU_STUDENT_RE.source).toBe(DEFAULT_STUDENT_PATTERN);
    expect(auStudentRe().test('26_10101@school.kr')).toBe(true);
    expect(auStudentRe().test('10101@school.kr')).toBe(true);
    expect(auStudentRe().test('teacher@school.kr')).toBe(false);
    expect(auStudentRe('([').test('26_10101@school.kr')).toBe(true);
    expect(auStudentRe('^s\\d+@').test('S123@school.kr')).toBe(true);
  });
  it('선생님 메일·관리자 역할 계정은 넣지 않고, 그 반은 빼기도 미룬다', () => {
    const f = filterAuStudents(want, ids, { adm: true }, auStudentRe());
    expect(f.want[0].students).toEqual(['26_10101@school.kr']);
    expect(f.want[0].blankEmail).toBe(2);
    expect(f.refused.map((r) => [r.upn, r.why])).toEqual([
      ['teacher@school.kr', 'format'],
      ['26_10102@school.kr', 'admin']
    ]);
    const now = [{ id: 'au1', grade: 1, cls: 1, members: [{ id: 'old', upn: '26_10199@school.kr' }], roles: [] }];
    const p = planAu(f.want, now as never, ids, 'role');
    expect(p.classes[0].addMembers.map((m) => m.id)).toEqual(['s1']);
    expect(p.classes[0].removeMembers).toEqual([]);
    expect(p.classes[0].heldRemove).toBe(1);
  });
  it('걸러진 것이 없으면 그대로', () => {
    const w: IClassWant[] = [{ grade: 1, cls: 2, students: ['26_10201@school.kr'], teachers: [] }];
    expect(filterAuStudents(w, {}, {}, auStudentRe()).want[0]).toBe(w[0]);
  });
  it('학교 전체 관리자 역할(대기 포함)만 모은다', async () => {
    const calls: string[] = [];
    const graph = {
      call: async <T,>(_m: string, p: string): Promise<T> => {
        calls.push(p);
        if (p.indexOf('roleAssignments') >= 0) return { value: [{ principalId: 'g', directoryScopeId: '/' }, { principalId: 'hr', directoryScopeId: '/administrativeUnits/x' }] } as unknown as T;
        throw Object.assign(new Error('The tenant needs an AAD Premium 2 license'), { status: 400 });
      }
    };
    expect(await loadTenantAdminIds(graph)).toEqual({ g: true });
    const bad = { call: async (): Promise<never> => Promise.reject(Object.assign(new Error('forbidden'), { status: 403 })) };
    await expect(loadTenantAdminIds(bad)).rejects.toThrow('forbidden');
  });
});

// ---------------------------------------------------------------- E-5 표시 파일의 별칭

describe('E-5 표시 파일의 다른 주소(upn)는 학생 계정 모양만 믿는다', () => {
  it('선생님·관리자 주소는 할 일에 쓰지 않고(파일에는 남김) 관리자에게 따로 보인다(R1F-19)', () => {
    const m = cleanEnrollMarks({
      marks: {
        a: { by: 'x', at: '2026-01-01', upn: 'teacher@school.kr' },
        b: { by: 'x', at: '2026-01-01', upn: '26_10101@school.kr' },
        c: { by: 'x', at: '2026-01-01' }
      },
      blocked: { u1: '2026-03-01T00:00:00.000Z', u2: 'nope' }
    });
    expect(m.marks.a.upn).toBe('teacher@school.kr');
    expect(aliasesOf(m.marks)).toEqual({ b: '26_10101@school.kr' });
    expect(ignoredAliases(m.marks).map((x) => x.upn)).toEqual(['teacher@school.kr']);
    // 학교 학생 계정 모양(설정)에도 맞아야 한다
    expect(aliasesOf(m.marks, (x) => /^s\d+@/.test(x))).toEqual({});
    expect(m.marks.b.upn).toBe('26_10101@school.kr');
    expect(m.marks.c).toEqual({ by: 'x', at: '2026-01-01' });
    expect(m.blocked).toEqual({ u1: '2026-03-01T00:00:00.000Z' });
    expect(cleanEnrollMarks(undefined)).toEqual({ marks: {} });
    expect(cleanEnrollMarks({ marks: [] })).toEqual({ marks: {} });
  });
});

// ---------------------------------------------------------------- E-7 대표 비밀번호

/** 기록 폴더 권한을 흉내 낸다. writable=false면 사이트 소유자가 아님(쓰기 403), noop이면 쓰기가 되는 척만 함 */
function fakeFolder(o: { unique: boolean; people: string[]; groups?: number[]; writable: boolean; noop?: boolean }): ICenterFolderDeps {
  let unique = o.unique;
  let assigns: { PrincipalId: number; Member: { Email?: string; PrincipalType: number; LoginName?: string } }[] = [
    { PrincipalId: 3, Member: { PrincipalType: 8, LoginName: 'owners' } },
    ...o.people.map((e, i) => ({ PrincipalId: 100 + i, Member: { Email: e, PrincipalType: 1 } })),
    ...(o.groups || []).map((id) => ({ PrincipalId: id, Member: { PrincipalType: 8, LoginName: `g${id}` } }))
  ];
  let next = 500;
  const deny = (): never => {
    throw Object.assign(new Error('denied'), { status: 403 });
  };
  return {
    call: async <T,>(_m: string, p: string): Promise<T> => {
      if (p.indexOf('sharepointIds') >= 0) return { sharepointIds: { siteUrl: 'https://s', listId: 'l', listItemId: '1' } } as unknown as T;
      return { id: 'cf' } as unknown as T;
    },
    sp: async <T,>(_u: string, m: string, p: string, b?: unknown): Promise<T> => {
      if (m === 'GET' && p.indexOf('associatedownergroup') >= 0) return { Id: 3 } as unknown as T;
      if (m === 'GET' && p.indexOf('roledefinitions') >= 0) return { Id: 7 } as unknown as T;
      if (m === 'GET' && p.indexOf('HasUniqueRoleAssignments') >= 0) return { HasUniqueRoleAssignments: unique } as unknown as T;
      if (m === 'GET' && p.indexOf('roleassignments') >= 0) return { value: assigns } as unknown as T;
      if (!o.writable) deny();
      if (o.noop) return { Id: next++ } as unknown as T;
      if (p.indexOf('breakroleinheritance') >= 0) {
        unique = true;
        assigns = assigns.filter((a) => a.PrincipalId === 3);
      } else if (m === 'DELETE') {
        const id = Number(/getbyprincipalid\((\d+)\)/.exec(p)![1]);
        assigns = assigns.filter((a) => a.PrincipalId !== id);
      } else if (p === 'web/ensureuser') {
        const mail = String((b as { logonName: string }).logonName).split('|').pop()!;
        const id = next++;
        assigns.push({ PrincipalId: id, Member: { Email: mail, PrincipalType: 1 } });
        return { Id: id } as unknown as T;
      }
      return undefined as unknown as T;
    }
  };
}

describe('E-7 대표 비밀번호: 폴더 잠김을 확인하지 못하면 저장하지 않고, 파일에는 가려서 둔다', () => {
  const loc = { driveId: 'd', folderId: 'f' };
  const allowed = ['admin@school.kr', 'mgr@school.kr'];
  it('사이트 소유자가 열린 폴더를 잠그면 저장해도 된다', async () => {
    expect(await primaryPasswordBlock(fakeFolder({ unique: false, people: [], writable: true }), loc, allowed, 'admin@school.kr')).toBeUndefined();
  });
  it('소유자가 아니고 폴더가 열려 있으면 저장하지 않는다(따로 보관 안내)', async () => {
    const why = await primaryPasswordBlock(fakeFolder({ unique: false, people: [], writable: false }), loc, allowed, 'mgr@school.kr');
    expect(why).toMatch(/저장하지 않았습니다/);
    expect(why).toMatch(/직접 입력/);
    expect(String(why).split('\n')).toHaveLength(2);
  });
  it('소유자가 아니어도 관리자·담당자이고 이미 잠겨 있으면 저장', async () => {
    expect(await primaryPasswordBlock(fakeFolder({ unique: true, people: allowed, writable: false }), loc, allowed, 'mgr@school.kr')).toBeUndefined();
    // 관리자·담당자가 아닌 분은 맞추기를 못 하면(다른 그룹이 남음) 저장하지 않음
    expect(await primaryPasswordBlock(fakeFolder({ unique: true, people: allowed, groups: [9], writable: false }), loc, allowed, 'someone@school.kr')).toMatch(/저장하지 않았습니다/);
    // 잠겼는지 다시 읽어 확인이 안 되면(다른 그룹이 있음) 관리자·담당자라도 저장하지 않음
    expect(await primaryPasswordBlock(fakeFolder({ unique: true, people: allowed, groups: [9], writable: false }), loc, allowed, 'mgr@school.kr')).toMatch(/저장하지 않았습니다/);
  });
  it('맞추기가 됐다고 해도 다시 읽어 다른 사람·그룹이 남아 있으면 저장하지 않는다', async () => {
    const why = await primaryPasswordBlock(fakeFolder({ unique: true, people: allowed, groups: [9], writable: true, noop: true }), loc, allowed, 'admin@school.kr');
    expect(why).toMatch(/잠겼는지 확인하지 못했습니다/);
  });
  it('파일에는 가린 값만, 예전 글자 그대로 파일도 읽는다', () => {
    const pw = 'Daejin!2027한';
    const f = primaryPasswordFile(pw, '관리자', '2026-12-01T00:00:00.000Z');
    expect(JSON.stringify(f)).not.toContain('Daejin');
    expect(f.password).toBeUndefined();
    expect(showPassword(hidePassword(pw))).toBe(pw);
    expect(passwordOfFile(f)).toEqual({ password: pw, by: '관리자', at: '2026-12-01T00:00:00.000Z' });
    expect(passwordOfFile({ password: 'Old!pass1', by: 'x' })).toEqual({ password: 'Old!pass1', by: 'x', at: undefined, legacy: true });
    expect(passwordOfFile({ pw: 'garbage' })).toBeUndefined();
    expect(passwordOfFile({ pw: 'rs1:@@@' })).toBeUndefined();
    expect(passwordOfFile(undefined)).toBeUndefined();
  });
});

// ---------------------------------------------------------------- 2회차 g5: 막은 날

describe('R1F-18 막은 날 직접 확인·표시 파일 바꾸기', () => {
  const now = '2026-12-14T03:00:00.000Z';
  it('한국 날짜를 그날 0시로, 잘못된 날·앞날은 거절', () => {
    expect(manualBlockedIso('2026-12-01', now)).toBe('2026-11-30T15:00:00.000Z');
    expect(() => manualBlockedIso('2026-02-30', now)).toThrow();
    expect(() => manualBlockedIso('12/01', now)).toThrow();
    expect(() => manualBlockedIso('2026-12-20', now)).toThrow();
  });
  it('바뀐 것이 없으면 쓰지 않고, 지운 계정의 직접 확인 표시도 함께 지운다', () => {
    const cur = { marks: {}, blocked: { u1: '2026-11-01T00:00:00.000Z' }, blockedManual: { u1: { by: '관리자', at: now } } };
    expect(applyBlockedChanges(cur, { u1: '2026-12-01T00:00:00.000Z' }, [])).toBeUndefined();
    const out = applyBlockedChanges(cur, {}, ['u1'])!;
    expect(out.blocked).toEqual({});
    expect(out.blockedManual || {}).toEqual({});
    expect(applyBlockedChanges(cur, { u2: now }, [])!.blocked).toEqual({ u1: '2026-11-01T00:00:00.000Z', u2: now });
  });
});
