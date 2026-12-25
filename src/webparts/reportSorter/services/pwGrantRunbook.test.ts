/**
 * 임시 권한 실행 프로그램(rs-password-grants) 시험. PowerShell 글을 그대로 잘라 psMiniRun으로 돌린다.
 * 바깥(Graph·파일·관리자 명단)만 가짜이고 아무 데도 요청하지 않는다. 이름·계정은 지어낸 값.
 */
import { GRAPH_RUNBOOK_VERSION, graphRunbookScript } from './graphRunbook';
import { AU_MARK, ROLES } from './classPassword';
import { PW_AU_NAME, PW_MARK, PW_NOTICE_FILE } from './pwGrant';
import { PW_RUNBOOK_NAME, PW_RUNBOOK_VERSION, pwGrantRunbookScript } from './pwGrantRunbook';
import { PsError, PsMini, psSlice } from './psMiniRun';

const SCRIPT = pwGrantRunbookScript();
const ROLE = ROLES.filter((r) => r.key === 'password')[0].id;
const T0 = 1_800_000_000;

interface IAu {
  id: string;
  displayName: string;
  description: string;
  members: string[];
}
interface IRole {
  id: string;
  principalId: string;
  roleDefinitionId: string;
  directoryScopeId: string;
}
type File = { missing?: boolean; by?: string; body?: unknown } | Error;
type Res = { ok: boolean; trusted: boolean; dropped: string[]; failed: string[]; grants: { id: string; state: string; students: number; missing: number; refused: number; given: string[]; failed: string[] }[] };

class World {
  public now = T0;
  public file: File = { missing: true };
  public aus: IAu[] = [{ id: 'home', displayName: '학생 1학년 1반', description: `${AU_MARK} 1-1`, members: ['s1', 's2'] }];
  public roles: IRole[] = [{ id: 'hr', principalId: 'teacher9', roleDefinitionId: ROLE, directoryScopeId: '/administrativeUnits/home' }];
  public notice: { grants: { id: string; emails: string[]; classes: string[]; until: number }[] } | undefined;
  public writes: string[] = [];
  public fail: { [k: string]: { s: number; e: string } } = {};
  /** 새 단위가 M365에 퍼졌는지(false면 못 기다림) */
  public ready = true;
  /** 이 글자가 든 목록 읽기는 실패 */
  public failList = '';
  private n = 0;
  private ps: PsMini;
  constructor() {
    const arr = (x: unknown): unknown[] => (Array.isArray(x) ? x : x === null || x === undefined ? [] : [x]);
    this.ps = new PsMini()
      .load(psSlice(SCRIPT, 'function Low(', 'function Kst('))
      .load(psSlice(SCRIPT, '# --- pwgrant core', '# --- pwgrant end'))
      .set('cfg', { adminFolderId: 'ADMIN', settingsFolderId: 'SETTINGS' })
      .set('PW_FILE', 'f')
      .set('PW_NOTICE', PW_NOTICE_FILE)
      .set('PW_MARK', PW_MARK)
      .set('PW_AU_NAME', PW_AU_NAME)
      .set('PW_ROLE', ROLE)
      .set('PW_MAX_SECONDS', 32 * 86400)
      .set('GRAPH', 'https://graph.microsoft.com')
      .stub('Pw-Now', () => this.now)
      .stub('Pw-Esc', (s) => encodeURIComponent(String(s)))
      .stub('Pw-Num', (s) => Number(s))
      .stub('Pw-Post', (p, b) => this.graph('POST', String(p), b))
      .stub('IsoNow', () => 'T')
      .stub('Trusted-Admins', () => ['adm@school.kr'])
      .stub('Who-Ok', (f, l) => arr(l).indexOf((f as { by: string }).by) >= 0)
      .stub('Tenant-Admins', () => ({ sadm: true }))
      .stub('Is-Student-Upn', (u) => /^(?:\d{2}_)?\d{3,5}@/.test(String(u)))
      .stub('Pw-Accounts', () => ({ '26_10101@school.kr': 's1', '26_10102@school.kr': 's2', '26_10201@school.kr': 's3', '26_10103@school.kr': 'sadm', 'tch1@school.kr': 't1', 'tch2@school.kr': 't2' }))
      .stub('Read-JsonFile', (folder) => {
        expect(folder).toBe('ADMIN');
        if (this.file instanceof Error) throw new PsError(this.file.message);
        return this.file;
      })
      .stub('Write-JsonFile', (folder, name, obj) => {
        expect([folder, name]).toEqual(['SETTINGS', PW_NOTICE_FILE]);
        this.notice = obj as World['notice'];
        return undefined;
      })
      .stub('G-All', (p) => this.list(String(p)))
      .stub('Pw-List', (p) => this.list(String(p)))
      .stub('Pw-Ready', () => this.ready)
      .stub('G', (m, p, b) => this.graph(String(m), String(p), b));
  }
  private list(path: string): unknown[] {
    const p = decodeURIComponent(path);
    if (this.failList && p.indexOf(this.failList) >= 0) throw new PsError(`GET ${p}: 503 busy`);
    const mem = /^\/directory\/administrativeUnits\/([^/]+)\/members/.exec(p);
    if (mem) return this.aus.filter((a) => a.id === mem[1])[0].members.map((id) => ({ id }));
    if (/^\/directory\/administrativeUnits\?/.test(p)) return this.aus.map((a) => ({ ...a }));
    const r = /directoryScopeId eq '([^']+)'/.exec(p);
    if (r) return this.roles.filter((x) => x.directoryScopeId === r[1]).map((x) => ({ ...x }));
    throw new Error(`모르는 목록 ${p}`);
  }
  private graph(m: string, p: string, body: unknown): unknown {
    this.writes.push(`${m} ${p}`);
    const hit = Object.keys(this.fail).filter((k) => `${m} ${p}`.indexOf(k) === 0)[0];
    if (hit) return this.fail[hit];
    const b = (body || {}) as { [k: string]: string };
    const seg = p.split('/');
    if (p === '/directory/administrativeUnits') {
      const id = `au${++this.n}`;
      this.aus.push({ id, displayName: b.displayName, description: b.description, members: [] });
      return { s: 201, b: { id } };
    }
    if (p === '/roleManagement/directory/roleAssignments') {
      this.roles.push({ id: `r${++this.n}`, principalId: b.principalId, roleDefinitionId: b.roleDefinitionId, directoryScopeId: b.directoryScopeId });
      return { s: 201, b: { id: 'x' } };
    }
    if (m === 'DELETE' && p.indexOf('/roleManagement') === 0) {
      this.roles = this.roles.filter((r) => r.id !== seg[4]);
      return { s: 204 };
    }
    const au = this.aus.filter((a) => a.id === seg[3])[0];
    if (m === 'PATCH') au.description = b.description;
    else if (m === 'POST') au.members.push(b['@odata.id'].split('/').pop()!);
    else if (seg[4] === 'members') au.members = au.members.filter((x) => x !== seg[5]);
    else this.aus = this.aus.filter((a) => a !== au);
    return { s: 204 };
  }
  public run(): Res {
    this.writes = [];
    const r = this.ps.call('Task-PwGrant') as Res;
    // 담임용 관리 단위와 그 역할은 어떤 경우에도 그대로
    expect(this.aus[0]).toEqual({ id: 'home', displayName: '학생 1학년 1반', description: `${AU_MARK} 1-1`, members: ['s1', 's2'] });
    expect(this.roles.filter((x) => x.id === 'hr').length).toBe(1);
    return r;
  }
  public mine(): IAu[] {
    return this.aus.slice(1);
  }
  public holders(): string[] {
    return this.roles.filter((r) => r.id !== 'hr').map((r) => r.principalId);
  }
}
const STUDENTS = { '1-1': ['26_10101@school.kr', '26_10102@school.kr', '26_10103@school.kr', '26_10199@school.kr', 'tch2@school.kr'], '1-2': ['26_10201@school.kr'] };
const grant = (o: object = {}): object => ({ id: 'abcdef1234', teachers: [{ name: 'n', email: 'TCH1@school.kr' }], classes: ['1-1'], from: T0 + 3600, until: T0 + 90000, ...o });
const file = (g: object[], by: string = 'adm@school.kr'): File => ({ missing: false, by, body: { v: 1, students: STUDENTS, grants: g } });

describe('실행 프로그램 글', () => {
  it('기존 자동 작업은 버전도 글도 그대로이고, 새 프로그램은 자기 일만 안다', () => {
    const old = graphRunbookScript();
    expect(old).not.toContain('pwgrant');
    expect(old).toContain(`RS_RUNBOOK_VERSION=${GRAPH_RUNBOOK_VERSION}`);
    expect(SCRIPT).toContain(`${PW_RUNBOOK_NAME}  RS_RUNBOOK_VERSION=${PW_RUNBOOK_VERSION}`);
    expect(SCRIPT).toContain("$known = @('pwgrant')");
    expect(SCRIPT.split('$known = @(').length - 1).toBe(1);
    // ASCII만(5.1이 파일 인코딩을 잘못 읽지 않게), 빈 자리 표시가 남지 않음
    expect(/^[\x00-\x7f]*$/.test(SCRIPT)).toBe(true); // eslint-disable-line no-control-regex
    expect(SCRIPT).not.toMatch(/__PW_/);
    expect(SCRIPT.replace(/\r\n/g, '')).not.toMatch(/\n/);
  });
  it('비밀번호를 바꾸는 호출이 이 작업에는 없다', () => {
    expect(psSlice(SCRIPT, '# --- pwgrant core', '# --- pwgrant end')).not.toMatch(/passwordProfile|changePassword|resetPassword/i);
  });
});

describe('주고 거두기', () => {
  it('예약 → 시작 → 그대로 → 끝', () => {
    const w = new World();
    w.file = file([grant()]);
    let r = w.run();
    expect(r.grants[0]).toMatchObject({ state: 'waiting', students: 2, missing: 1, refused: 2, given: [] });
    expect(w.mine()[0]).toMatchObject({ displayName: `${PW_AU_NAME}abcdef1234`, description: `${PW_MARK} abcdef1234 ${T0 + 90000}`, members: ['s1', 's2'] });
    expect(w.holders()).toEqual([]);
    expect(w.notice!.grants).toEqual([]);

    w.now = T0 + 3600;
    r = w.run();
    expect([r.ok, r.grants[0].state, r.grants[0].given]).toEqual([true, 'given', ['tch1@school.kr']]);
    expect(w.roles[1]).toMatchObject({ principalId: 't1', roleDefinitionId: ROLE, directoryScopeId: `/administrativeUnits/${w.mine()[0].id}` });
    expect(w.notice!.grants).toMatchObject([{ id: 'abcdef1234', emails: ['tch1@school.kr'], classes: ['1-1'], until: T0 + 90000 }]);

    r = w.run();
    expect([r.ok, w.writes]).toEqual([true, []]);

    w.now = T0 + 90000;
    r = w.run();
    expect([r.ok, r.dropped, w.mine(), w.holders(), w.notice!.grants]).toEqual([true, ['abcdef1234'], [], [], []]);
  });
  it('관리자가 거두면(또는 예약 취소) 바로 거둠', () => {
    const w = new World();
    w.now = T0 + 4000;
    w.file = file([grant()]);
    w.run();
    w.file = file([grant({ ended: T0 + 4100 })]);
    expect(w.run().dropped).toEqual(['abcdef1234']);
    expect([w.mine(), w.holders()]).toEqual([[], []]);
  });
  it('선생님·반·기간을 바꾸면 그대로 맞춤', () => {
    const w = new World();
    w.now = T0 + 4000;
    w.file = file([grant()]);
    w.run();
    w.file = file([grant({ teachers: [{ email: 'tch2@school.kr' }], classes: ['1-2'], until: T0 + 99000 })]);
    expect(w.run().ok).toBe(true);
    expect([w.holders(), w.mine()[0].members, w.mine()[0].description]).toEqual([['t2'], ['s3'], `${PW_MARK} abcdef1234 ${T0 + 99000}`]);
  });
  it('두 권한은 서로 건드리지 않음', () => {
    const w = new World();
    w.now = T0 + 4000;
    w.file = file([grant(), grant({ id: 'zzzzzz', teachers: [{ email: 'tch2@school.kr' }], classes: ['1-2'], until: T0 + 5000 })]);
    w.run();
    expect(w.holders().sort()).toEqual(['t1', 't2']);
    w.now = T0 + 5000;
    expect(w.run().dropped).toEqual(['zzzzzz']);
    expect(w.holders()).toEqual(['t1']);
  });
});

describe('권한을 몰래 만들 수 없음', () => {
  it('관리자가 아닌 분이 고친 파일이면 새로 주지 않고, 이미 준 것도 늘리지 않음', () => {
    const w = new World();
    w.now = T0 + 4000;
    w.file = file([grant()], 'tch2@school.kr');
    const r = w.run();
    expect([r.trusted, r.ok, w.mine(), w.holders(), w.notice]).toEqual([false, false, [], [], undefined]);
    w.file = file([grant()]);
    w.run();
    w.file = file([grant({ until: T0 + 200000, teachers: [{ email: 'tch2@school.kr' }] })], 'tch2@school.kr');
    w.run();
    expect(w.holders()).toEqual(['t1']);
    // 원래 끝 시각이 되면 거둠
    w.now = T0 + 90000;
    expect(w.run().dropped).toEqual(['abcdef1234']);
    expect(w.holders()).toEqual([]);
  });
  it('학생 계정은 권한을 받지 못하고, 선생님·관리자 계정은 바꿀 대상에 들어가지 않음', () => {
    const w = new World();
    w.now = T0 + 4000;
    w.file = file([grant({ teachers: [{ email: '26_10201@school.kr' }] })]);
    const r = w.run();
    expect([r.ok, r.grants[0].state, w.holders(), w.notice!.grants]).toEqual([false, 'failed', [], []]);
    expect(w.mine()[0].members).toEqual(['s1', 's2']);
  });
  it('너무 긴 기간·이상한 id는 받지 않음', () => {
    const w = new World();
    w.now = T0 + 4000;
    w.file = file([grant({ until: T0 + 40 * 86400 }), grant({ id: "x' or 1" })]);
    const r = w.run();
    expect([r.ok, w.mine(), r.failed.length]).toEqual([false, [], 2]);
  });
});

describe('새 관리 단위가 M365에 아직 퍼지지 않았을 때(2026-12-25 첫 시험)', () => {
  it('준비될 때까지 못 기다리면 까닭을 남기고, 다음 실행이 같은 단위로 이어서 줌', () => {
    const w = new World();
    w.now = T0 + 4000;
    w.file = file([grant()]);
    w.ready = false;
    let r = w.run();
    expect([r.ok, r.grants[0].state, r.grants[0].failed, r.failed]).toEqual([false, 'failed', ['unit not ready'], ['abcdef1234 unit not ready']]);
    expect([w.mine().length, w.mine()[0].members, w.holders(), w.notice!.grants]).toEqual([1, [], [], []]);
    r = w.run();
    expect([r.ok, r.grants[0].state, w.mine().length, w.mine()[0].members, w.holders()]).toEqual([true, 'given', 1, ['s1', 's2'], ['t1']]);
  });
  it('학생 넣기가 계속 404면 한 명에서 멈추고 역할도 주지 않음', () => {
    const w = new World();
    w.now = T0 + 4000;
    w.file = file([grant()]);
    w.fail = { 'POST /directory/administrativeUnits/': { s: 404, e: 'nf' } };
    const r = w.run();
    expect([r.grants[0].state, r.grants[0].failed, w.holders()]).toEqual(['failed', ['unit not ready'], []]);
    expect(w.writes.filter((x) => /members/.test(x)).length).toBe(1);
  });
  it('넣을 학생이 하나도 없으면 역할을 주지 않음. 뺀 선생님은 그때도 거둠', () => {
    const w = new World();
    w.now = T0 + 4000;
    w.file = file([grant()]);
    w.run();
    w.file = file([grant({ classes: ['9-9'], teachers: [{ email: 'tch2@school.kr' }] })]);
    const r = w.run();
    expect([r.grants[0].state, r.grants[0].failed, w.holders()]).toEqual(['failed', ['no students in unit'], []]);
  });
  it('도중에 멈추면 멈춘 까닭이 결과에 남음', () => {
    const w = new World();
    w.now = T0 + 4000;
    w.file = file([grant()]);
    w.failList = '/members';
    const r = w.run();
    expect(r.grants[0].state).toBe('failed');
    expect(r.grants[0].failed[0]).toMatch(/^stopped: .*503 busy/);
  });
  it('기다리는 부분: 새 단위는 두 번 이어서 읽혀야 하고, 404는 늘려 가며 다시', () => {
    const ready = psSlice(SCRIPT, 'function Pw-Ready(', 'function Pw-List(');
    expect(ready).toContain('/members?');
    expect(ready).toContain('$good -ge 2');
    expect(psSlice(SCRIPT, 'function Pw-Post(', '# wait until a new unit')).toContain('[Math]::Pow(2, $t)');
  });
});

describe('잘 안 될 때', () => {
  it.each([['못 읽음', new Error('x') as File], ['지워짐', { missing: true } as File]])('파일이 %s: 끝 시각 전에는 두고, 지나면 거둠', (_n, f) => {
    const w = new World();
    w.now = T0 + 4000;
    w.file = file([grant()]);
    w.run();
    w.file = f;
    w.run();
    expect(w.holders()).toEqual(['t1']);
    w.now = T0 + 90000;
    expect(w.run().dropped).toEqual(['abcdef1234']);
    expect([w.mine(), w.holders()]).toEqual([[], []]);
  });
  it('역할을 못 거두면 관리 단위를 남겨 두고 다음에 다시', () => {
    const w = new World();
    w.now = T0 + 4000;
    w.file = file([grant()]);
    w.run();
    w.now = T0 + 90000;
    w.fail = { 'DELETE /roleManagement': { s: 503, e: 'busy' } };
    const r = w.run();
    expect([r.ok, r.dropped, w.mine().length]).toEqual([false, [], 1]);
    expect(r.failed[0]).toContain('take away abcdef1234');
    w.fail = {};
    expect(w.run().dropped).toEqual(['abcdef1234']);
  });
  it('역할을 못 주면 failed이고 선생님 화면 안내에도 넣지 않음', () => {
    const w = new World();
    w.now = T0 + 4000;
    w.file = file([grant()]);
    w.fail = { 'POST /roleManagement': { s: 400, e: 'needs AadPremium license' } };
    const r = w.run();
    expect([r.ok, r.grants[0].state, w.notice!.grants]).toEqual([false, 'failed', []]);
  });
  it('같은 권한의 관리 단위가 둘이면 하나만 남김', () => {
    const w = new World();
    w.now = T0 + 4000;
    w.file = file([grant()]);
    w.run();
    w.aus.push({ id: 'dup', displayName: 'd', description: w.mine()[0].description, members: ['s1'] });
    w.roles.push({ id: 'rdup', principalId: 't2', roleDefinitionId: ROLE, directoryScopeId: '/administrativeUnits/dup' });
    w.run();
    expect([w.mine().length, w.holders()]).toEqual([1, ['t1']]);
  });
});
