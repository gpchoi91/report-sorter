/**
 * 관리자 명단 파일(N-1)·연수증 파일(U-4) 권한 맞추기. 실제 SharePoint에는 보내지 않고 부른 순서만 본다
 */
import { ICenterFolderDeps, secureAdminRecord, secureCertFiles } from './centerFolder';

const status = (s: number): Error => Object.assign(new Error(`e${s}`), { status: s });
const SP = { siteUrl: 'https://s', listId: 'L', listItemId: '7' };

function deps(opts: { unique?: boolean; assignments?: unknown[]; files?: unknown[]; deny?: boolean }): { d: ICenterFolderDeps; posts: string[] } {
  const posts: string[] = [];
  let uid = 100;
  const d: ICenterFolderDeps = {
    call: async <T>(_m: string, p: string): Promise<T> => {
      if (p.indexOf('/children') >= 0) return { value: opts.files || [] } as unknown as T;
      return { sharepointIds: SP } as unknown as T;
    },
    sp: async <T>(_u: string, m: string, p: string): Promise<T> => {
      if (m === 'POST') {
        if (opts.deny) throw status(403);
        posts.push(p);
        if (p === 'web/ensureuser') return { Id: uid++ } as unknown as T;
        return undefined as unknown as T;
      }
      if (p.indexOf('associatedownergroup') >= 0) return { Id: 1 } as unknown as T;
      const k = /getbytype\((\d)\)/.exec(p);
      if (k) return { Id: Number(k[1]) * 10 } as unknown as T;
      if (p.indexOf('HasUniqueRoleAssignments') >= 0) return { HasUniqueRoleAssignments: !!opts.unique } as unknown as T;
      if (p.indexOf('/roleassignments?') >= 0) return { value: opts.assignments || [] } as unknown as T;
      return {} as unknown as T;
    }
  };
  return { d, posts };
}

describe('secureAdminRecord(N-1)', () => {
  it('상속을 끊되 권한은 복사하고, 관리자가 아닌 편집 권한은 읽기로 낮춘다', async () => {
    const { d, posts } = deps({
      assignments: [
        { PrincipalId: 1, RoleDefinitionBindings: [{ Id: 50, RoleTypeKind: 5 }] },
        { PrincipalId: 5, Member: { PrincipalType: 8, LoginName: 'members' }, RoleDefinitionBindings: [{ Id: 30, RoleTypeKind: 3 }] },
        { PrincipalId: 6, Member: { PrincipalType: 1, Email: 'a@x' }, RoleDefinitionBindings: [{ Id: 20, RoleTypeKind: 2 }] },
        { PrincipalId: 7, Member: { PrincipalType: 1, Email: 'v@x' }, RoleDefinitionBindings: [{ Id: 20, RoleTypeKind: 2 }] }
      ]
    });
    const r = await secureAdminRecord(d, '/drives/D/items/F:/x:', ['A@x', 'b@x']);
    expect(r.ok).toBe(true);
    expect(posts[0]).toMatch(/breakroleinheritance\(copyRoleAssignments=true/);
    // 구성원 그룹: 읽기를 먼저 주고 편집을 뺀다
    const ri = posts.indexOf("web/lists(guid'L')/items(7)/roleassignments/addroleassignment(principalid=5,roledefid=20)");
    const rm = posts.indexOf("web/lists(guid'L')/items(7)/roleassignments/removeroleassignment(principalid=5,roledefid=30)");
    expect(ri).toBeGreaterThan(0);
    expect(rm).toBeGreaterThan(ri);
    // 관리자 a(읽기뿐) = 편집 더함, 새 관리자 b = 편집, 읽기만 있는 v는 그대로
    expect(posts).toContain("web/lists(guid'L')/items(7)/roleassignments/addroleassignment(principalid=6,roledefid=30)");
    expect(posts.filter((p) => p.indexOf('principalid=7') >= 0)).toEqual([]);
    expect(r.added).toEqual(['a@x', 'b@x']);
  });
  it('사이트 소유자가 아니면 한국어 까닭', async () => {
    const r = await secureAdminRecord(deps({ deny: true }).d, '/p:', ['a@x']);
    expect(r.ok).toBe(false);
    expect(r.error).toMatch(/소유자/);
  });
});

describe('secureCertFiles(U-4)', () => {
  const file = (id: string, by: string): unknown => ({ id, name: `${id}.pdf`, file: {}, createdBy: { user: { email: by } }, sharepointIds: { ...SP, listItemId: id } });
  it('파일마다 상속을 끊고(복사 안 함) 소유자·담당자·올린 분만 남긴다', async () => {
    const { d, posts } = deps({ files: [file('1', 't@x'), { id: 'dir', name: 'x', folder: {} }] });
    const r = await secureCertFiles(d, 'C', 'F', ['m@x', 'A@x']);
    expect(r).toEqual({ ok: true, locked: 1, already: 0 });
    expect(posts).toContain("web/lists(guid'L')/items(1)/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)");
    expect(posts).toContain("web/lists(guid'L')/items(1)/roleassignments/addroleassignment(principalid=1,roledefid=50)");
    expect(posts.filter((p) => p.indexOf('addroleassignment') >= 0 && p.indexOf('roledefid=30') >= 0).length).toBe(3);
  });
  it('이미 따로 잠긴 파일은 건너뛴다', async () => {
    const { d, posts } = deps({ unique: true, files: [file('1', 't@x')] });
    expect(await secureCertFiles(d, 'C', 'F', ['m@x'])).toEqual({ ok: true, locked: 0, already: 1 });
    expect(posts).toEqual([]);
  });
  it('못 맞추면 한국어 까닭(파일은 그대로)', async () => {
    const r = await secureCertFiles(deps({ deny: true, files: [file('1', 't@x')] }).d, 'C', 'F', ['m@x']);
    expect(r.ok).toBe(false);
    expect(r.error).toMatch(/연수증 파일 권한/);
  });
});
