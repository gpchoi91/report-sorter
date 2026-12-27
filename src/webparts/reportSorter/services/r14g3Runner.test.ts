/**
 * 14회차 g3 실행기 시험(R14C-5·R14C-6·R14F-3): runbook PowerShell 글을 그대로 잘라 psMiniRun으로 돌려 본다(pwsh가 없어도 실제 흐름).
 * 바깥(Graph 부르기 G, 파일 읽기 Read-JsonFile, 권한 명단 보호값 Trusted-Guard, Has-Key)만 가짜로 둔다. 이름·주소는 모두 가짜.
 */
import { GRAPH_RUNBOOK_VERSION, graphRunbookScript } from './graphRunbook';
import { ALWAYS_BLOCKED_TEAMS, STUDENT_UPN_RE, isStudentUpn } from './noStudentGroups';
import { DEFAULT_STUDENT_PATTERN } from './graphRunner';
import { DEFAULT_AU_STUDENT_RE } from './auWant';
import { runnerRefusedText } from './m365Center';
import { PsError, PsMini, psSlice, truthy } from './psMiniRun';

const SCRIPT = graphRunbookScript();
const CLASS_TEAM = 'aaaaaaaa-1111-2222-3333-444444444444';
const STAFF_TEAM = 'bbbbbbbb-1111-2222-3333-444444444444';
const MAIL_GROUP = 'cccccccc-1111-2222-3333-444444444444';
const STUDENT_ID = 'u-student';
const TEACHER_ID = 'u-teacher';
const UPN: { [id: string]: string } = { [STUDENT_ID]: '26_10101@school.kr', [TEACHER_ID]: 'tch1@school.kr' };

type Settings = { missing?: boolean; body?: unknown } | Error;

interface IRun {
  ps: PsMini;
  reads: () => number;
  rule: (gid: string, uid: string) => string;
}

/** 실행기 함수(Low·금지 팀 판정)를 runbook 글에서 그대로 불러온다. settings는 부를 때마다 하나씩(마지막 것은 계속) */
function runner(settings: Settings[], o: { guard?: unknown; pattern?: string; groups?: { [id: string]: unknown } } = {}): IRun {
  const ps = new PsMini()
    .load(psSlice(SCRIPT, 'function Low(', 'function Kst('))
    .load(psSlice(SCRIPT, '$NO_STUDENT_TEAMS = @(', "# A new account's address"))
    .set('cfg', { settingsFolderId: 'SETTINGS', studentPattern: o.pattern })
    .set('FILE_SETTINGS', '편의 기능 설정.json')
    .set(
      'groupInfo',
      o.groups || {
        [CLASS_TEAM]: { groupTypes: ['Unified'], resourceProvisioningOptions: ['Team'] },
        [STAFF_TEAM]: { groupTypes: ['Unified'], resourceProvisioningOptions: ['Team'] },
        [MAIL_GROUP]: { groupTypes: ['Unified'], resourceProvisioningOptions: [] }
      }
    );
  let n = 0;
  ps.stub('Read-JsonFile', (folder, name) => {
    expect(folder).toBe('SETTINGS');
    expect(name).toBe('편의 기능 설정.json');
    const s = settings[Math.min(n++, settings.length - 1)];
    if (s instanceof Error) throw new PsError(s.message);
    return s;
  })
    .stub('Trusted-Guard', () => (o.guard === undefined ? null : o.guard))
    .stub('Has-Key', (x, k) => !!x && typeof x === 'object' && Object.keys(x as object).some((y) => y.toLowerCase() === String(k).toLowerCase()))
    .stub('G', (m, p) => {
      expect(m).toBe('GET');
      const id = /^\/users\/([^?]+)\?/.exec(String(p))![1];
      return UPN[id] ? { s: 200, b: { userPrincipalName: UPN[id] } } : { s: 404, b: null };
    });
  return { ps, reads: () => n, rule: (gid, uid) => String(ps.call('No-Student-Rule', gid, uid)) };
}

const fileWith = (list: unknown[]): Settings => ({ missing: false, body: { noStudentTeams: list } });
const unreadable = (): Settings => new Error('read 편의 기능 설정.json: 503 busy');

describe('psMiniRun 자체(PowerShell처럼 도는지)', () => {
  it('함수 결과 풀기·@()·대소문자 비교', () => {
    const ps = new PsMini().load(
      [
        'function None() { return @() }',
        "function One() { return @('a') }",
        "function Two() { $o = @(); $o += 'a'; $o += 'B'; return @($o) }",
        "function Cnt() { $x = @(); $x += @(None); $x += @(One); $x += @(Two); return ($x -contains 'b') }",
        "function Try1() { try { throw 'x' } catch { return 'caught' } }",
        "function Ret() { try { return 'in' } catch { return 'no' } }"
      ].join('\n')
    );
    expect(ps.call('None')).toBeNull();
    expect(ps.call('One')).toBe('a');
    expect(ps.call('Two')).toEqual(['a', 'B']);
    expect(ps.call('Cnt')).toBe(true);
    expect(ps.call('Try1')).toBe('caught');
    expect(ps.call('Ret')).toBe('in');
    expect(truthy([])).toBe(false);
    expect(truthy([''])).toBe(false);
  });
  it('모르는 문법은 오류(잘못 해석한 채 통과하지 않음)', () => {
    // 실행기 글 전체를 돌리려고 큰따옴표 글(변수 없는 것)·파이프는 다루게 되어(R6D), 아직 다루지 않는 문법으로 확인
    expect(() => new PsMini().load('$a = "x $b"')).toThrow();
    expect(() => new PsMini().load('$a = 1..3')).toThrow();
    expect(() => new PsMini().load('do { $a } while ($b)')).toThrow();
    expect(() => new PsMini().load('$a | Group-Object')).toThrow();
  });
});

describe('R14C-5 설정 파일 금지 목록을 못 읽으면 그 실행 동안 빈 목록으로 기억하지 않음(막는 쪽)', () => {
  it('못 읽은 동안: 학생 계정은 어느 팀에도 넣지 않고, 교직원은 넣음', () => {
    const r = runner([unreadable()]);
    expect(r.rule(STAFF_TEAM, STUDENT_ID)).toBe('no-student team list unreadable');
    expect(r.rule(CLASS_TEAM, STUDENT_ID)).toBe('no-student team list unreadable');
    expect(r.rule(STAFF_TEAM, TEACHER_ID)).toBe('');
  });
  it('못 읽은 동안에도 메일 그룹(팀이 아닌 그룹)에는 학생을 넣음(사용자 결정)', () => {
    const r = runner([unreadable()]);
    expect(r.rule(MAIL_GROUP, STUDENT_ID)).toBe('');
  });
  it('그룹 정보를 모르는 그룹은 팀일 수 있어 막음', () => {
    const r = runner([unreadable()], { groups: {} });
    expect(r.rule(MAIL_GROUP, STUDENT_ID)).toBe('no-student team list unreadable');
  });
  it('실패는 기억하지 않고 다음에 다시 읽음 → 읽히면 목록대로, 그 뒤에는 기억', () => {
    const r = runner([unreadable(), fileWith([{ id: STAFF_TEAM.toUpperCase(), name: '1학년 전체' }])]);
    expect(r.rule(STAFF_TEAM, STUDENT_ID)).toBe('no-student team list unreadable');
    expect(r.reads()).toBe(1);
    expect(r.rule(STAFF_TEAM, STUDENT_ID)).toBe('students may not join this team');
    expect(r.reads()).toBe(2);
    expect(r.rule(CLASS_TEAM, STUDENT_ID)).toBe('');
    expect(r.rule(STAFF_TEAM, STUDENT_ID)).toBe('students may not join this team');
    expect(r.reads()).toBe(2);
    expect(r.ps.get('settingsNoStudentRead')).toBe(true);
  });
  it('설정 파일이 없거나 목록이 없으면 빈 목록(실패 아님, 한 번만 읽음)', () => {
    const r = runner([{ missing: true }]);
    expect(r.rule(CLASS_TEAM, STUDENT_ID)).toBe('');
    expect(r.rule(CLASS_TEAM, STUDENT_ID)).toBe('');
    expect(r.reads()).toBe(1);
    const r2 = runner([{ missing: false, body: { other: 1 } }]);
    expect(r2.rule(CLASS_TEAM, STUDENT_ID)).toBe('');
  });
  it('글 id·{id} 모두, 깨진 줄은 버림', () => {
    const r = runner([fileWith([STAFF_TEAM, { name: 'id 없음' }, 'not-a-guid', null])]);
    expect(r.rule(STAFF_TEAM, STUDENT_ID)).toBe('students may not join this team');
    expect(r.rule(CLASS_TEAM, STUDENT_ID)).toBe('');
  });
  it('학교 전체 팀·권한 명단 보호값의 팀은 파일과 상관없이 막음', () => {
    const school = ALWAYS_BLOCKED_TEAMS[0];
    const r = runner([fileWith([])], { guard: { noStudentTeams: [CLASS_TEAM.toUpperCase()] }, groups: { [school]: { resourceProvisioningOptions: ['Team'] } } });
    expect(r.rule(school, STUDENT_ID)).toBe('students may not join this team');
    expect(r.rule(CLASS_TEAM, STUDENT_ID)).toBe('students may not join this team');
    expect(r.rule(school, TEACHER_ID)).toBe('');
  });
  it('넣을 계정을 못 읽으면 넣지 않음', () => {
    const r = runner([fileWith([STAFF_TEAM])]);
    expect(r.rule(STAFF_TEAM, 'u-gone')).toBe('member unreadable');
  });
  it('팀인지 알려고 그룹 검사(Group-Guard)가 resourceProvisioningOptions를 읽음, 앱은 새 까닭을 우리말로', () => {
    expect(SCRIPT).toContain('createdDateTime,resourceProvisioningOptions');
    const t = runnerRefusedText('runner refused: no-student team list unreadable');
    expect(t).toContain("'학생을 넣을 수 없는 팀' 목록(설정 파일)을 읽지 못해");
    // 15회차 R15U-8: 팀(또는 팀인지 모르는 그룹)만 막고 팀이 아닌 메일 그룹에는 넣음
    expect(t).toContain('팀이 아닌 메일 그룹에는 그대로 넣습니다');
  });
});

describe('R14C-6 앱과 실행기의 학생 판정이 같은 규칙', () => {
  const upns = ['26_10101@school.kr', '10101@school.kr', '101@x.kr', '12345@x.kr', '123456@x.kr', '1_101@x.kr', 'tch1@x.kr', '2026teacher@x.kr', ' 26_30215@X.KR ', 's26_10101@x.kr', ''];
  it('정규식 하나(STUDENT_UPN_RE)를 runbook에 그대로 넣음, 실행기 기본 모양과도 같음', () => {
    expect(STUDENT_UPN_RE.source).toBe(DEFAULT_STUDENT_PATTERN);
    expect(DEFAULT_AU_STUDENT_RE.source).toBe(DEFAULT_STUDENT_PATTERN);
    expect(STUDENT_UPN_RE.source).not.toContain("'");
    expect(SCRIPT).toContain(`$NO_STUDENT_RE = '${STUDENT_UPN_RE.source}'`);
    expect(SCRIPT).not.toContain('__NO_STUDENT_RE__');
  });
  it('실행기 설정 studentPattern이 비었으면 실행기 판정 = 앱 isStudentUpn(같은 계정 목록을 실제로 돌려 봄)', () => {
    const r = runner([fileWith([])]);
    for (const u of upns) expect([u, r.ps.call('Is-Student-Upn', u)]).toEqual([u, isStudentUpn(u)]);
  });
  it('관리자가 studentPattern을 바꿔도 실행기는 앱이 학생으로 보는 계정을 늘 학생으로 봄(넓히기만)', () => {
    const narrow = runner([fileWith([])], { pattern: '^zzz@' });
    for (const u of upns) if (isStudentUpn(u)) expect([u, narrow.ps.call('Is-Student-Upn', u)]).toEqual([u, true]);
    expect(narrow.ps.call('Is-Student-Upn', 'zzz@x.kr')).toBe(true);
    const broken = runner([fileWith([])], { pattern: '(' });
    for (const u of upns) expect([u, broken.ps.call('Is-Student-Upn', u)]).toEqual([u, isStudentUpn(u)]);
  });
  it('금지 팀 판정(No-Student-Rule)도 그 함수를 씀', () => {
    const rule = psSlice(SCRIPT, 'function No-Student-Rule(', "# A new account's address");
    expect(rule).toContain('Is-Student-Upn ([string]$u.b.userPrincipalName)');
    expect(rule).not.toContain('studentPattern');
  });
});

describe('R14F-3 실행 프로그램 v26(15회차에 v27, 6회차 전체 점검에 v28)', () => {
  it('운영에 나간 적 없는 v25 대신 v26, 15회차 R15C-7·R15C-6에서 v27(개발 중 준비한 v25·v26도 앱이 새 버전으로 알아봄)', () => {
    expect(GRAPH_RUNBOOK_VERSION).toBe(28);
    expect(SCRIPT).toContain('RS_RUNBOOK_VERSION=28');
    // runbook 글은 ASCII(PowerShell 5.1)
    expect(SCRIPT.split('').every((c) => c.charCodeAt(0) < 128)).toBe(true);
  });
});
