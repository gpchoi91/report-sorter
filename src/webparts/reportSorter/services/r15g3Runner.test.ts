/**
 * 15회차 g3 실행기 시험(R15C-7·R15C-6·R15F-8·R15C-9·R15U-8). runbook PowerShell 글을 그대로 잘라 psMiniRun으로 돌린다.
 * 그룹 넣기는 실제 Check-Op → Group-Guard(그룹 정보 저장) → No-Student-Rule → Member-Rule 경로를 지난다. 바깥(Graph 부르기 G,
 * 파일 읽기, 계정 검사 User-Guard, 권한 명단 읽기 Role-Chain 등)만 가짜. 이름·주소·id는 모두 지어낸 값이고 아무 데도 요청하지 않는다.
 */
import { GRAPH_RUNBOOK_VERSION, graphRunbookScript } from './graphRunbook';
import { STUDENT_UPN_RE, isStudentUpn } from './noStudentGroups';
import { DEFAULT_STUDENT_PATTERN } from './graphRunner';
import { DEFAULT_AU_STUDENT_RE, auStudentRe } from './auWant';
import { runnerRefusedText } from './m365Center';
import { PsError, PsMini, netRegexSource, psSlice } from './psMiniRun';

const SCRIPT = graphRunbookScript();
const gid = (n: number): string => `${n}${n}${n}${n}${n}${n}${n}${n}-1111-2222-3333-444444444444`;
const uid = (n: number): string => `${n}${n}${n}${n}${n}${n}${n}${n}-aaaa-bbbb-cccc-dddddddddddd`;
const LONG_AGO = '2020-03-02T00:00:00Z';
const GROUPS: { [id: string]: unknown } = {
  // 수업 팀(팀), 교직원 팀(팀), 학생 메일 그룹(Microsoft 365 그룹, 팀 아님), 학생 보안 그룹(메일 사용 보안 그룹, 오래됨)
  [gid(1)]: { id: gid(1), groupTypes: ['Unified'], resourceProvisioningOptions: ['Team'], createdDateTime: LONG_AGO },
  [gid(2)]: { id: gid(2), groupTypes: ['Unified'], resourceProvisioningOptions: ['Team'], createdDateTime: LONG_AGO },
  [gid(3)]: { id: gid(3), groupTypes: ['Unified'], resourceProvisioningOptions: [], createdDateTime: LONG_AGO },
  [gid(4)]: { id: gid(4), groupTypes: [], resourceProvisioningOptions: [], mailEnabled: true, securityEnabled: true, createdDateTime: LONG_AGO }
};
const CLASS_TEAM = gid(1);
const STAFF_TEAM = gid(2);
const MAIL_GROUP = gid(3);
const SECURITY_GROUP = gid(4);
const STUDENT = uid(1);
const TEACHER = uid(2);
const UPN: { [id: string]: string } = { [STUDENT]: '26_10101@school.kr', [TEACHER]: 'tch1@school.kr' };

type Chain = { admins?: string[]; guard?: unknown; missing?: boolean; why?: string } | Error;

interface IOpts {
  settings?: unknown[];
  chain?: Chain[];
  pattern?: string;
}

/** 그룹 넣기 경로 전체(실제 runbook 글). chain: Role-Chain이 부를 때마다 돌려줄 것(마지막 것은 계속) */
function runner(o: IOpts = {}): { ps: PsMini; add: (g: string, u: string) => string; chainReads: () => number } {
  const ps = new PsMini()
    .load(psSlice(SCRIPT, 'function Low(', 'function Kst('))
    .load(psSlice(SCRIPT, 'function People(', '# user ids'))
    .load(psSlice(SCRIPT, 'function Trusted-People(', 'function Has-Key('))
    .load(psSlice(SCRIPT, '$script:groupGuard = @{}', 'function Who-Am-I('))
    .load(psSlice(SCRIPT, '$GUID = ', 'function Keys-Of('))
    .load(psSlice(SCRIPT, 'function Ref-Id(', '# Students never join'))
    .load(psSlice(SCRIPT, '$NO_STUDENT_TEAMS = @(', "# A new account's address"))
    .load(psSlice(SCRIPT, 'function Check-Op(', 'function Task-Center('))
    .set('cfg', { settingsFolderId: 'SETTINGS', studentPattern: o.pattern, admins: ['adm@school.kr'], managers: [] })
    .set('FILE_SETTINGS', '편의 기능 설정.json')
    .set('FILE_ROLES', '권한 명단.json');
  let s = 0;
  let c = 0;
  const settings = o.settings || [{ missing: false, body: { noStudentTeams: [] } }];
  const chain = o.chain || [{ admins: ['adm@school.kr'], guard: null }];
  ps.stub('Read-JsonFile', () => {
    const x = settings[Math.min(s++, settings.length - 1)];
    if (x instanceof Error) throw new PsError(x.message);
    return x;
  })
    .stub('Def-Admin', () => 'adm@school.kr')
    .stub('Role-Chain', () => {
      const x = chain[Math.min(c++, chain.length - 1)];
      if (x instanceof Error) throw new PsError(x.message);
      return x;
    })
    .stub('Narrow-To', (t) => t)
    .stub('Role-Latest', () => null)
    .stub('User-Guard', () => '')
    .stub('Has-Key', (x, k) => !!x && typeof x === 'object' && Object.keys(x as object).some((y) => y.toLowerCase() === String(k).toLowerCase()))
    .stub('G', (m, p) => {
      expect(m).toBe('GET');
      const path = String(p);
      const u = /^\/users\/([^?]+)\?\$select=userPrincipalName$/.exec(path);
      if (u) return UPN[u[1]] ? { s: 200, b: { userPrincipalName: UPN[u[1]] } } : { s: 404, b: null, e: 'nf' };
      const g = /^\/groups\/([^?]+)\?\$select=(.+)$/.exec(path);
      if (g) {
        // Group-Guard가 팀인지 알려고 resourceProvisioningOptions까지 읽는지
        expect(g[2]).toContain('resourceProvisioningOptions');
        return GROUPS[g[1]] ? { s: 200, b: GROUPS[g[1]] } : { s: 404, b: null, e: 'nf' };
      }
      throw new Error(`가짜 G가 모르는 주소: ${path}`);
    });
  const add = (g: string, u: string): string =>
    String(
      ps.call('Check-Op', {
        m: 'post',
        p: `/groups/${g}/members/$ref`,
        b: { '@odata.id': `https://graph.microsoft.com/v1.0/directoryObjects/${u}` }
      })
    );
  return { ps, add, chainReads: () => c };
}

describe('R15C-7 실행기의 모든 학생 판정이 한 규칙(Is-Student-Upn)', () => {
  it('studentPattern을 직접 쓰는 곳은 Is-Student-Upn 하나뿐(보안 그룹·담임 비밀번호·졸업생·명단 계정 찾기도 그 함수)', () => {
    expect(SCRIPT.split('$script:cfg.studentPattern').length - 1).toBe(1);
    expect(psSlice(SCRIPT, 'function Is-Student-Upn(', 'function No-Student-Rule(')).toContain('$script:cfg.studentPattern');
    expect(psSlice(SCRIPT, 'function Member-Rule(', '# Students never join')).toContain('Is-Student-Upn ([string]$u.b.userPrincipalName)');
    expect(psSlice(SCRIPT, 'function Plan-Au(', 'function Task-Au(')).toContain('if (-not (Is-Student-Upn $e))');
    expect(psSlice(SCRIPT, 'function Task-Graduates(', 'function Cal-FromMailbox(')).toContain('if (-not (Is-Student-Upn $upn))');
    expect(psSlice(SCRIPT, 'function Find-StudentAcct(', '# a roster file saved before')).toContain('(Is-Student-Upn ([string]$u.userPrincipalName))');
    // 실행기 안에 학생 모양 글이 앱에서 넣은 $NO_STUDENT_RE 한 곳뿐(글자 기본값이 따로 남지 않음)
    expect(SCRIPT.split(`'${STUDENT_UPN_RE.source}'`).length - 1).toBe(1);
  });
  it('앱 기본값도 STUDENT_UPN_RE 하나에서 만듦(한 곳만 고치면 됨)', () => {
    expect(DEFAULT_STUDENT_PATTERN).toBe(STUDENT_UPN_RE.source);
    expect(DEFAULT_AU_STUDENT_RE.source).toBe(STUDENT_UPN_RE.source);
    expect(DEFAULT_AU_STUDENT_RE.flags).toContain('i');
  });
  it('담임 비밀번호(수동 맞추기): 앱 모양은 늘 학생, 설정 모양은 더하기만, 잘못된 모양은 무시', () => {
    const narrow = auStudentRe('^s\\d+@');
    expect(narrow.test('26_10101@school.kr')).toBe(true);
    expect(narrow.test('s123@school.kr')).toBe(true);
    expect(narrow.test('tch1@school.kr')).toBe(false);
    expect(auStudentRe('a)(b').test('26_10101@school.kr')).toBe(true);
    expect(auStudentRe('a)(b').test('ab')).toBe(false);
    expect(auStudentRe(DEFAULT_STUDENT_PATTERN)).toBe(DEFAULT_AU_STUDENT_RE);
  });
  it('사용자 결정: 학생 메일 그룹(Microsoft 365 그룹)·학생 보안 그룹 넣기는 그대로 됨(실제 Check-Op 경로)', () => {
    const r = runner();
    expect(r.add(MAIL_GROUP, STUDENT)).toBe('');
    expect(r.add(SECURITY_GROUP, STUDENT)).toBe('');
    expect(r.add(CLASS_TEAM, STUDENT)).toBe('');
    // 보안 그룹에는 학생만(예전 규칙 그대로)
    expect(r.add(SECURITY_GROUP, TEACHER)).toBe('security group member must be a student');
    expect(r.add(MAIL_GROUP, TEACHER)).toBe('');
    // Group-Guard가 그룹 정보를 저장해 두고 Member-Rule·No-Student-Rule이 씀
    expect(r.ps.get('groupInfo')).toHaveProperty(SECURITY_GROUP);
  });
  it('저장된 studentPattern이 다른(좁은) 모양이어도 앱 모양 학생은 보안 그룹에 넣음(예전에는 막혀 메일 그룹 넣기가 끊겼음)', () => {
    const r = runner({ pattern: '^s\\d+@' });
    expect(r.add(SECURITY_GROUP, STUDENT)).toBe('');
    const broken = runner({ pattern: '(' });
    expect(broken.add(SECURITY_GROUP, STUDENT)).toBe('');
    expect(broken.add(SECURITY_GROUP, TEACHER)).toBe('security group member must be a student');
  });
  it('막은 팀에는 그대로 막음', () => {
    const r = runner({ settings: [{ missing: false, body: { noStudentTeams: [STAFF_TEAM] } }] });
    expect(r.add(STAFF_TEAM, STUDENT)).toBe('students may not join this team');
    expect(r.add(STAFF_TEAM, TEACHER)).toBe('');
    expect(r.add(MAIL_GROUP, STUDENT)).toBe('');
  });
});

describe('R15C-6·R15F-8 권한 명단(보호값)을 못 읽으면 조용히 넘어가지 않음', () => {
  const fail = (): Error => new Error('read role list: 503 busy');
  it('못 읽은 동안: 학생은 팀(또는 팀인지 모르는 그룹)에 넣지 않고, 메일 그룹·보안 그룹·교직원은 그대로', () => {
    const r = runner({ chain: [fail()] });
    expect(r.add(STAFF_TEAM, STUDENT)).toBe('protected no-student list unreadable');
    expect(r.add(CLASS_TEAM, STUDENT)).toBe('protected no-student list unreadable');
    expect(r.add(MAIL_GROUP, STUDENT)).toBe('');
    expect(r.add(SECURITY_GROUP, STUDENT)).toBe('');
    expect(r.add(STAFF_TEAM, TEACHER)).toBe('');
  });
  it('실패를 기억하지 않고 다음에 다시 읽음 → 읽히면 보호값 목록대로(설정 파일에서 지운 팀도 다시 막힘), 그 뒤에는 기억', () => {
    const r = runner({ chain: [fail(), { admins: ['adm@school.kr'], guard: { noStudentTeams: [STAFF_TEAM.toUpperCase()] } }] });
    expect(r.add(STAFF_TEAM, STUDENT)).toBe('protected no-student list unreadable');
    expect(r.chainReads()).toBe(1);
    expect(r.add(STAFF_TEAM, STUDENT)).toBe('students may not join this team');
    expect(r.add(CLASS_TEAM, STUDENT)).toBe('');
    expect(r.chainReads()).toBe(2);
    // 관리자·담당자 명단은 그 실행에서 처음 읽은 그대로(중간에 바뀌어 섞이지 않게)
    expect(String((r.ps.call('Trusted-People') as { source: string }).source)).toContain('role list unreadable');
  });
  it('한 실행에 3번까지만 다시 읽고(느려지지 않게), 그 뒤에도 막는 쪽', () => {
    const r = runner({ chain: [fail()] });
    for (let i = 0; i < 6; i++) expect(r.add(STAFF_TEAM, STUDENT)).toBe('protected no-student list unreadable');
    expect(r.chainReads()).toBe(1 + 3);
  });
  it('권한 명단이 없음·기본 관리자 판 없음·보호 시작 전은 읽기 실패가 아님(막지 않음)', () => {
    expect(runner({ chain: [{ missing: true, why: 'role list missing' }] }).add(STAFF_TEAM, STUDENT)).toBe('');
    expect(runner({ chain: [{ why: 'no version saved by the default admin' }] }).add(STAFF_TEAM, STUDENT)).toBe('');
    expect(runner({ chain: [{ admins: ['adm@school.kr'], guard: null }] }).add(STAFF_TEAM, STUDENT)).toBe('');
  });
  it('설정 파일도 못 읽으면 설정 파일 까닭(관리자가 볼 곳)', () => {
    const r = runner({ chain: [fail()], settings: [new Error('read 편의 기능 설정.json: 503 busy')] });
    expect(r.add(STAFF_TEAM, STUDENT)).toBe('no-student team list unreadable');
    expect(r.add(MAIL_GROUP, STUDENT)).toBe('');
  });
  it('지도 당번 맞추기는 보호값을 못 읽으면 예전처럼 설정 파일 값을 씀(던진 것을 잡음)', () => {
    expect(SCRIPT).toContain('try { $tg = Trusted-Guard } catch { $tg = $null }');
  });
});

describe('R15U-8 실행기 거부 글이 실제 동작만큼만 말함', () => {
  it('목록을 못 읽은 글: 팀(또는 팀인지 모르는 그룹)만 막고 메일 그룹은 넣음, 계속되면 볼 곳', () => {
    const t = runnerRefusedText('runner refused: no-student team list unreadable');
    expect(t).toContain('팀(또는 팀인지 알 수 없는 그룹)에는 학생 계정을 넣지 않았습니다');
    expect(t).toContain('팀이 아닌 메일 그룹에는 그대로 넣습니다');
    expect(t).toContain('⚙️ 관리 › 파일·연결의 설정 파일');
    const g = runnerRefusedText('runner refused: protected no-student list unreadable');
    expect(g).toContain('권한 명단(보호값)');
    expect(g).toContain('팀이 아닌 메일 그룹에는 그대로 넣습니다');
    expect(g).not.toContain('실행기가 막았습니다: protected');
  });
  it('막힌 팀 글은 팀·그룹(목록에 팀이 아닌 그룹도 넣을 수 있음)', () => {
    expect(runnerRefusedText('runner refused: students may not join this team')).toContain('학생을 넣을 수 없는 팀·그룹입니다');
  });
});

describe('R15C-9 시험 해석기가 진짜 PowerShell과 다르게 통과하지 않음', () => {
  const ps = (src: string): PsMini => new PsMini().load(src);
  it('try 안의 해석기 오류(없는 함수·다루지 않는 메서드)는 catch가 삼키지 않고 시험 실패', () => {
    const p = ps(
      [
        "function A() { $u = $false; try { $x = Not-Stubbed 'a' } catch { $u = $true }; return $u }",
        "function B() { try { $r = ('X'.Substring(1)) } catch { $r = 'caught' }; return $r }",
        "function C() { try { throw 'boom' } catch { return ('got ' + $_.Exception.Message) } }",
        "function D() { try { $x = ('a' -match '(') } catch { return 'bad pattern' }; return 'no' }"
      ].join('\n')
    );
    expect(() => p.call('A')).toThrow('없는 함수');
    expect(() => p.call('B')).toThrow('다루지 않는 메서드');
    // PowerShell 예외(throw·잘못된 정규식)는 그대로 잡고 $_ 도 있음
    expect(p.call('C')).toBe('got boom');
    expect(p.call('D')).toBe('bad pattern');
    // 가짜 함수가 PsError가 아닌 것(시험의 expect 실패 등)을 던지면 그대로 올라감
    const q = ps("function E() { try { Boom } catch { return 'swallowed' } }").stub('Boom', () => {
      throw new Error('expect 실패');
    });
    expect(() => q.call('E')).toThrow('expect 실패');
  });
  it('.NET 정규식: \\A·\\z·\\Z·$ 를 .NET처럼, 다르게 도는 것은 다루지 않는다고 오류', () => {
    const p = ps(
      [
        "function M([string]$u, [string]$re) { return ($u -match $re) }",
        "function X([string]$u, [string]$re) { $m = [regex]::Match($u, $re); if ($m.Success) { return $m.Groups[1].Value }; return 'no' }"
      ].join('\n')
    );
    expect(p.call('M', '12345@x.kr', '\\A\\d{5}@')).toBe(true);
    expect(p.call('M', 'A12345@x.kr', '\\A\\d{5}@')).toBe(false);
    expect(p.call('M', 'ab\n', '^ab$')).toBe(true);
    expect(p.call('M', 'ab\n', '^ab\\z')).toBe(false);
    expect(p.call('M', 'ab\n', '^ab\\Z')).toBe(true);
    expect(p.call('M', 'a$b', 'a\\$b')).toBe(true);
    // -match는 대소문자를 가리지 않고 [regex]::Match는 가림
    expect(p.call('M', 'ABC', '^abc$')).toBe(true);
    expect(p.call('X', '/groups/AB/x', '^/groups/(ab)/x\\z')).toBe('no');
    expect(p.call('X', '/groups/ab/x', '^/groups/(ab)/x\\z')).toBe('ab');
    expect(() => p.call('M', 'abc', '(?i)abc')).toThrow('다루지 않는 .NET 정규식');
    expect(() => p.call('M', 'abc', '\\Gabc')).toThrow('다루지 않는 .NET 정규식');
    expect(() => p.call('M', 'abc', '\\p{L}')).toThrow('다루지 않는 .NET 정규식');
    // .NET \d는 유니코드 숫자: ASCII가 아닌 글에는 쓰지 못하게
    expect(() => p.call('M', '٣٣٣@x', '^\\d{3}@')).toThrow('ASCII가 아닌 글');
    expect(netRegexSource('[\\]a]$').source).toBe('[\\]a](?=\\n?$)');
  });
  it('배열 -eq/-ne/-match는 맞는 것만 거른 배열(PowerShell처럼)', () => {
    const p = ps(
      [
        "function E1() { return (@('x') -eq 'x') }",
        "function E2() { $a = @('x', 'y', 'X'); return @($a -eq 'x') }",
        "function E3() { if (@('y') -eq 'x') { return 'hit' }; return 'miss' }",
        "function E4() { return @(@('a', 'b') -ne 'a') }",
        "function E5() { return @(@('10101@x', 'tch@x') -match '^\\d+@') }"
      ].join('\n')
    );
    expect(p.call('E1')).toBe('x');
    expect(p.call('E2')).toEqual(['x', 'X']);
    expect(p.call('E3')).toBe('miss');
    expect(p.call('E4')).toBe('b');
    expect(p.call('E5')).toBe('10101@x');
  });
  it('실행기 Is-Student-Upn은 해석기로 돌려도 앱 isStudentUpn과 같음(.NET 모양 바꾸기 뒤에도)', () => {
    const r = runner();
    for (const u of ['26_10101@school.kr', '10101@x.kr', 'tch1@x.kr', ' 26_30215@X.KR ', 's26_10101@x.kr', '12345@x.kr\n'])
      expect([u, r.ps.call('Is-Student-Upn', u)]).toEqual([u, isStudentUpn(u)]);
  });
});

describe('실행 프로그램 v27', () => {
  it('실행기 글이 바뀌어 버전을 올림(다시 준비하기 안내가 뜨게)', () => {
    expect(GRAPH_RUNBOOK_VERSION).toBe(27);
    expect(SCRIPT).toContain('RS_RUNBOOK_VERSION=27');
    expect(SCRIPT.split('').every((c) => c.charCodeAt(0) < 128)).toBe(true);
  });
});
