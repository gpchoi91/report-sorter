/**
 * 6회차 R6D-2·3·4 실행기 시험. 실행기 runbook 글 '전체'를 psMiniRun으로 그대로 돌린다(자르지 않음).
 * 바깥은 Graph·SharePoint 요청 한 자리(Invoke-Api)와 토큰·Automation 변수만 가짜이고, 아무 데도 요청하지 않는다. 이름·계정·id는 모두 지어낸 값.
 *  - 겹싸임: @(return ,$목록 하는 함수)가 어느 실행기 글에도 없음(정적) + 실제로 돌렸을 때 다른 관리자가 저장한 일이 됨
 *  - 넓어지지 않음: 실행기가 믿는 명단은 앱(trustRoles)과 똑같고, 명단에 없는 분·빠진 분·꾸민 판·M365 담당자가 넣은 분은 계속 거절
 */
import { ROLE_RECORD_FILE, IRoleRecord, IRoleVersion, parseRoleRecord, trustRoles } from './adminRecord';
import { SETTINGS_FILE } from './config';
import { DUTY_KINDS, TEACHER_SHEET, dutyFileOf } from './dutyBase';
import { AU_MARK, ROLES } from './classPassword';
import { AU_WANT_FILE, GRAD_FILE, GRAPH_RUNBOOK_VERSION, graphRunbookScript } from './graphRunbook';
import { cleanTaskConfig, oldRunnerText } from './graphRunner';
import { PW_GRANT_NAME } from './pwGrant';
import { PW_RUNBOOK_VERSION, PW_RUN_TASK, pwGrantRunbookScript } from './pwGrantRunbook';
import { runbookScript, runbookVersionOf } from './exoRunner';
import { PsMini, psJson, psWrapped } from './psMiniRun';

/** 매개변수(param) 뒤의 글 전체 */
const bodyOf = (s: string): string => s.slice(s.indexOf('\n)', s.indexOf('param(')) + 2);
const GRAPH = bodyOf(graphRunbookScript());
const PW = bodyOf(pwGrantRunbookScript());
const EXO = bodyOf(runbookScript());

type Json = { [k: string]: unknown };
interface IVer {
  id: string;
  by?: string;
  byId?: string;
  app?: string;
  body: unknown;
}
interface IFile {
  id: string;
  /** 최근 것부터 */
  vers: IVer[];
}
interface IUser {
  id: string;
  mail: string;
  name: string;
}

const NOW = Date.parse('2027-05-10T02:00:00Z');
const DEF = 'def@school.kr';
const U = (mail: string, name: string = mail.split('@')[0]): IUser => ({ id: `id-${mail.split('@')[0]}`, mail, name });
const USERS: IUser[] = [
  U(DEF),
  U('adm2@school.kr'),
  U('adm3@school.kr'),
  U('mgr@school.kr'),
  U('gone@school.kr'),
  U('out@school.kr'),
  U('t11@school.kr', '가나다'),
  U('t12@school.kr', '라마바'),
  U('t13@school.kr', '사아자'),
  { id: '10101000-0000-4000-8000-000000000001', mail: '26_10101@school.kr', name: '10101 홍가람' },
  { id: '10101000-0000-4000-8000-000000000002', mail: '26_10102@school.kr', name: '10102 홍나람' }
];
const P = (mail: string): Json => ({ name: mail.split('@')[0], email: mail });

/** 가짜 Graph(요청 한 자리) */
class World {
  public files: { [path: string]: IFile } = {};
  public writes: string[] = [];
  public sheets: { [key: string]: unknown[][] } = {};
  public aus: { id: string; description: string; members: string[] }[] = [];
  public groups: { [mail: string]: string[] } = {};
  /** 이 글자가 든 GET은 503 */
  public fail = '';
  public folderNow: { PrincipalId: number; Member: Json }[] = [];
  public cfg: Json = {
    driveId: 'D',
    adminFolderId: 'ADMIN',
    settingsFolderId: 'SET',
    defAdmin: DEF,
    admins: [DEF],
    managers: [],
    features: { au: { on: true }, folder: { on: true }, graduates: { on: true }, duty: { on: true }, roster: { on: true }, center: { on: true } }
  };
  private n = 0;
  /** 사용 중지된 계정 */
  public off: string[] = [];

  public put(folder: 'ADMIN' | 'SET', name: string, body: unknown, by: string = DEF, extra: Partial<IVer> = {}): void {
    const p = `${folder}/${name}`;
    const f = (this.files[p] = this.files[p] || { id: `f${++this.n}`, vers: [] });
    f.vers.unshift({ id: `${f.vers.length + 1}.0`, by, byId: `id-${by.split('@')[0]}`, body, ...extra });
  }
  /** 권한 명단 한 판(앱처럼 쓴 분을 내용에도 적음) */
  public roles(admins: string[], managers: string[] = [], by: string = DEF, more: Json = {}, extra: Partial<IVer> = {}): void {
    const all = admins.concat(managers, [DEF]);
    const ids: Json = {};
    all.forEach((m) => (ids[m] = `id-${m.split('@')[0]}`));
    this.put('SET', ROLE_RECORD_FILE, { v: 2, roles: { admins: admins.map(P), m365: { managers: managers.map(P) } }, ids, by, byId: `id-${by.split('@')[0]}`, ...more }, by, extra);
  }
  public result(task: string): Json {
    return this.files[`ADMIN/실행기 결과 - ${task}.json`].vers[0].body as Json;
  }

  private who(v: IVer): Json {
    return { lastModifiedBy: v.app ? { application: { id: v.app } } : { user: { email: v.by, id: v.byId } }, lastModifiedDateTime: '2027-05-01T00:00:00Z' };
  }
  private file(id: string): IFile {
    return Object.keys(this.files)
      .map((k) => this.files[k])
      .filter((f) => f.id === id)[0];
  }
  public api(method: string, url: string, body: unknown): Json {
    const p = decodeURIComponent(url.replace('https://graph.microsoft.com/v1.0', ''));
    const ok = (b: unknown): Json => ({ s: 200, b: psJson(b), raw: '' });
    const no = { s: 404, b: null, raw: '', e: 'not found' };
    if (method !== 'GET') this.writes.push(`${method} ${p}`);
    else if (this.fail && p.indexOf(this.fail) >= 0) return { s: 503, b: null, raw: '', e: 'busy' };
    let m = /^\/drives\/D\/items\/(SET|ADMIN):\/([^:?]+)(:\/content)?/.exec(p);
    if (m) {
      const f = this.files[`${m[1]}/${m[2]}`];
      if (method === 'PUT') {
        this.put(m[1] as 'SET', m[2], JSON.parse(String(body)), '', { by: undefined, byId: undefined, app: 'runner-app' });
        return ok({});
      }
      return f ? ok({ id: f.id, ...this.who(f.vers[0]) }) : no;
    }
    m = /^\/drives\/D\/items\/(f\d+)\/(versions\/([^/]+)\/content|versions|content)/.exec(p);
    if (m) {
      const vers = this.file(m[1]).vers;
      if (m[2] === 'content') return ok(vers[0].body);
      if (m[2] === 'versions') return ok({ value: vers.map((v) => ({ id: v.id, ...this.who(v) })) });
      return ok(vers.filter((v) => v.id === m![3])[0].body);
    }
    const user = (u: IUser): Json => ({ id: u.id, userPrincipalName: u.mail, mail: u.mail, displayName: u.name, accountEnabled: this.off.indexOf(u.mail) < 0 });
    m = /^\/users\/([^/?]+)(\/transitiveMemberOf)?/.exec(p);
    if (m && method === 'GET') {
      const u = USERS.filter((x) => x.mail === m![1] || x.id === m![1])[0];
      if (m[2]) return ok({ value: [] });
      return u ? ok(user(u)) : no;
    }
    if (/^\/users\/[^/]+(\/revokeSignInSessions)?$/.test(p)) return { s: 204, b: null, raw: '' };
    if (/^\/users\?/.test(p)) return ok({ value: USERS.map(user) });
    m = /^\/groups\?.*mail eq '([^']+)'/.exec(p);
    if (m) return ok({ value: this.groups[m[1]] ? [{ id: `g-${m[1]}` }] : [] });
    m = /^\/groups\/g-([^/]+)\/transitiveMembers/.exec(p);
    if (m) return ok({ value: USERS.filter((u) => this.groups[m![1]].indexOf(u.mail) >= 0).map(user) });
    if (/^\/roleManagement\/directory\/role(Assignments|EligibilitySchedules)/.test(p)) return method === 'GET' ? ok({ value: [] }) : { s: 201, b: psJson({ id: 'r1' }), raw: '' };
    m = /^\/directory\/administrativeUnits(?:\/([^/?]+)(\/members.*)?)?/.exec(p);
    if (m) {
      const at = m[1];
      const au = this.aus.filter((x) => x.id === at)[0];
      if (!at && method === 'GET') return ok({ value: this.aus.map((x) => ({ id: x.id, description: x.description })) });
      if (!at) {
        const id = `au${this.aus.length + 1}`;
        this.aus.push({ id, description: String((body as Json).description), members: [] });
        return { s: 201, b: psJson({ id }), raw: '' };
      }
      if (method === 'GET') return ok({ value: au.members.map((id) => ({ id, '@odata.type': '#microsoft.graph.user' })) });
      if (method === 'POST') au.members.push(String((body as Json)['@odata.id']).split('/').pop()!);
      return { s: 204, b: null, raw: '' };
    }
    m = /^\/drives\/(\w+)\/items\/(\w+)\/workbook\/worksheets(?:\/([^/?]+)(.*))?/.exec(p);
    if (m) return this.sheet(method, `${m[2]}/`, m[3], m[4] || '', body);
    if (/^\/drives\/\w+\/items\/ADMIN\/children/.test(p)) return ok({ value: [] });
    if (/^\/drives\/\w+\/items\/ADMIN\?\$select=(id,)?sharepointIds/.test(p)) return ok({ sharepointIds: { siteUrl: 'https://school.sharepoint.com/sites/x', listId: 'L', listItemId: '7' } });
    if (/^\/drives\/\w+\/items\/\w+\?\$select=name/.test(p)) return ok({ name: '학생 통합 자료.xlsx' });
    if (p.indexOf('https://school.sharepoint.com/') === 0) return this.sp(method, p, body);
    throw new Error(`모르는 요청 ${method} ${p}`);
  }
  private sp(method: string, p: string, body: unknown): Json {
    const ok = (b: unknown): Json => ({ s: 200, b: psJson(b), raw: '' });
    if (/\/web\?\$select=Title/.test(p)) return ok({ Title: 'x' });
    if (/associatedownergroup/.test(p)) return ok({ Id: 3 });
    if (/getbytype\((\d)\)/.test(p)) return ok({ Id: 100 });
    if (/HasUniqueRoleAssignments/.test(p)) return ok({ HasUniqueRoleAssignments: true });
    if (/roleassignments\?/.test(p)) return ok({ value: this.folderNow });
    if (/ensureuser/.test(p)) return ok({ Id: 50 });
    if (method !== 'GET') return ok({});
    throw new Error(`모르는 SharePoint 요청 ${p}`);
  }
  private sheet(method: string, item: string, name: string | undefined, tail: string, body: unknown): Json {
    const ok = (b: unknown): Json => ({ s: 200, b: psJson(b), raw: '' });
    if (!name)
      return ok({
        value: Object.keys(this.sheets)
          .filter((k) => k.indexOf(item) === 0)
          .map((k) => ({ name: k.slice(item.length) }))
      });
    const v = this.sheets[item + name];
    if (!v) return { s: 404, b: null, raw: '', e: 'no sheet' };
    if (/^\/protection/.test(tail)) return ok({ protected: false });
    if (/^\/usedRange/.test(tail)) return ok({ address: `${name}!A1:F${v.length}`, values: v });
    const r = /address='([A-Z]*)(\d+):([A-Z]*)(\d+)'\)(\/insert|\/delete)?/.exec(tail);
    if (/numberFormat/.test(tail)) return ok({ numberFormat: [['General']] });
    if (!r) throw new Error(`모르는 시트 요청 ${tail}`);
    const row = Number(r[2]) - 1;
    if (r[5] === '/insert') v.splice(row, 0, []);
    else if (r[5]) v.splice(row, 1);
    else if (method === 'GET') return ok({ values: v });
    else ((body as Json).values as unknown[][]).forEach((x, i) => (v[row + i] = x.slice()));
    return ok({});
  }

  /** 실행기 한 번(Automation 작업 하나). 출력의 결과와 그 실행의 해석기 */
  public run(script: string, task: string, input?: unknown): { res: Json; ps: PsMini } {
    const ps = new PsMini();
    ps.env.RS_RUNBOOK_TEST = '1';
    const claims = btoa(JSON.stringify({ appid: 'RUNNER-APP', oid: 'runner', roles: [] })).replace(/=+$/, '');
    ps.set('Task', task)
      .set('Scheduled', '1')
      .set('InputB64', input === undefined ? '' : btoa(unescape(encodeURIComponent(JSON.stringify(input)))))
      .stub('Get-Token', () => `h.${claims}.s`)
      .stub('Get-AutomationVariable', (o) => {
        expect((o as Json).name).toBe('RsTaskConfig');
        return JSON.stringify(this.cfg);
      })
      .stub('Invoke-Api', (m, u, b) => this.api(String(m), String(u), b))
      .load(script);
    const out = String(ps.call('Main'));
    expect(out.indexOf('RS_GRAPH:')).toBe(0);
    return { res: JSON.parse(out.slice(9)) as Json, ps };
  }
}

beforeEach(() => {
  jest.spyOn(Date, 'now').mockReturnValue(NOW);
});
afterEach(() => {
  jest.restoreAllMocks();
});

// ---------------------------------------------------------------- 해석기(진짜 PowerShell 5.1 뜻)

describe('psMiniRun: 목록이 싸이고 풀리는 것이 Windows PowerShell 5.1과 같음', () => {
  const p = new PsMini().load(
    [
      "function L([int]$n) { $o = @(); for ($i = 0; $i -lt $n; $i++) { $o += ('a' + $i) }; return ,$o }",
      "function U([int]$n) { $o = @(); for ($i = 0; $i -lt $n; $i++) { $o += ('a' + $i) }; return $o }",
      'function Deep([int]$n) { return ,(L $n) }',
      'function Same([int]$n) { return L $n }',
      'function Nothing() { }',
      'function NullOut() { return $null }',
      'function Cnt($x) { return $x.Count }',
      // @(함수): 나온 물건을 담기만
      'function A1([int]$n) { return @(L $n).Count }',
      'function A2([int]$n) { return @((L $n)).Count }',
      'function A3([int]$n) { $x = L $n; return @($x).Count }',
      'function A4([int]$n) { return @(U $n).Count }',
      'function A5([int]$n) { return @((U $n)).Count }',
      'function A6([int]$n) { return @(Deep $n).Count }',
      'function A7([int]$n) { return @(Same $n).Count }',
      // foreach·파이프·더하기·인수
      'function F1([int]$n) { $c = 0; foreach ($x in (L $n)) { $c++ }; return $c }',
      'function F2([int]$n) { $c = 0; foreach ($x in @(L $n)) { $c++ }; return $c }',
      'function F3([int]$n) { return @((L $n) | Where-Object { $_ }).Count }',
      'function F4([int]$n) { return @(L $n | ForEach-Object { $_.Count }) }',
      'function F5([int]$n) { $o = @(); $o += (L $n); return $o.Count }',
      'function F6([int]$n) { return (Cnt (L $n)) }',
      "function F7([int]$n) { return (@(L $n) -contains 'a0') }",
      "function F8([int]$n) { return (@((L $n)) -contains 'a0') }",
      // 빈 것
      'function E1() { $x = Nothing; return @($x).Count }',
      'function E2() { return @(Nothing).Count }',
      'function E3() { return @((Nothing)).Count }',
      'function E4() { return @($null).Count }',
      'function E5() { return @(NullOut).Count }',
      'function E6() { $c = 0; foreach ($x in $null) { $c++ }; return $c }',
      // 쉼표·ArrayList·JSON
      "function C1() { $a = @('x', 'y'); return @($a, 'z').Count }",
      "function C2() { $a = ,'x'; return ($a.Count + $a[0].Length) }",
      "function C3() { $v = @('x', 'y'); $w = @(,$v); return ($w.Count * 10 + $w[0].Count) }",
      'function C4([int]$n) { $l = New-Object System.Collections.ArrayList; for ($i = 0; $i -lt $n; $i++) { [void]$l.Add($i) }; return @($l).Count }',
      'function C5() { $l = New-Object System.Collections.ArrayList; $l.Add(7); return 1 }',
      'function J1([string]$s) { return @(ConvertFrom-Json -InputObject $s).Count }',
      'function J2([string]$s) { return @((ConvertFrom-Json -InputObject $s)).Count }',
      'function J3([string]$s) { $x = ConvertFrom-Json -InputObject $s; $c = 0; foreach ($y in $x) { $c++ }; return $c }',
      "function T1() { if (@(,@(''))) { return 'yes' }; return 'no' }",
      "function T2() { if (@('')) { return 'yes' }; return 'no' }"
    ].join('\n')
  );
  const n = (f: string, ...a: unknown[]): unknown => p.call(f, ...a);
  it('return ,$목록: @(함수)는 늘 한 개, @((함수))·@($변수)는 풀림(0·1·3개)', () => {
    for (const k of [0, 1, 3]) {
      expect([k, n('A1', k), n('A2', k), n('A3', k)]).toEqual([k, 1, k, k]);
      expect([k, n('A6', k), n('A7', k)]).toEqual([k, 1, 1]);
      // 쉼표 없이 돌려주는 함수는 어느 쪽이든 풀림
      expect([k, n('A4', k), n('A5', k)]).toEqual([k, k, k]);
    }
  });
  it('foreach·파이프·+=·함수 인수', () => {
    for (const k of [0, 1, 3]) {
      expect([k, n('F1', k), n('F2', k), n('F3', k), n('F5', k), n('F6', k)]).toEqual([k, k, 1, k, k, k]);
      expect([k, n('F4', k)]).toEqual([k, k]);
    }
    expect([n('F7', 1), n('F8', 1), n('F8', 0)]).toEqual([false, true, false]);
  });
  it('빈 결과: 아무것도 안 내보내면 0개, $null은 1개, foreach $null은 돌지 않음', () => {
    expect([n('E1'), n('E2'), n('E3'), n('E4'), n('E5'), n('E6')]).toEqual([0, 0, 0, 1, 1, 0]);
    expect(p.call('Nothing')).toBeNull();
  });
  it('쉼표는 배열(안의 배열은 그대로), ArrayList는 풀림, .Add의 번호가 새어 나옴, ConvertFrom-Json(5.1)은 배열을 한 개로', () => {
    expect([n('C1'), n('C2'), n('C3'), n('C4', 0), n('C4', 2)]).toEqual([2, 2, 12, 0, 2]);
    expect(n('C5')).toEqual([0, 1]);
    expect([n('J1', '[1,2,3]'), n('J2', '[1,2,3]'), n('J3', '[1,2,3]')]).toEqual([1, 3, 3]);
    expect([n('J1', '[]'), n('J2', '[]'), n('J2', '[5]'), n('J2', '{"a":1}')]).toEqual([1, 0, 1, 1]);
    expect([n('T1'), n('T2')]).toEqual(['yes', 'no']);
  });
  it('여러 겹 JSON은 -Depth보다 깊으면 글로 뭉개짐(지난 기록이 싸여 사라지던 까닭)', () => {
    const q = new PsMini().load('function D($x) { return ($x | ConvertTo-Json -Depth 3 -Compress) }');
    expect(q.call('D', { h: [['a', ['b', ['c', 'd']]]] })).toBe('{"h":[["a",["b","c d"]]]}');
  });
  it('JSON에서 온 물건에 없는 속성 쓰기·표 메서드, 형식이 다른 표 열쇠는 PowerShell처럼 안 됨', () => {
    const q = new PsMini().load(
      [
        "function W($o) { try { $o.x = 1; return 'set' } catch { return 'no' } }",
        "function K($o) { try { return $o.ContainsKey('a') } catch { return 'no' } }",
        "function H() { $h = @{}; $h[1] = 'a'; return $h.ContainsKey('1') }"
      ].join('\n')
    );
    expect(q.call('W', psJson({ a: 1 }))).toBe('no');
    expect(q.call('K', psJson({ a: 1 }))).toBe('no');
    expect(() => q.call('H')).toThrow('표 열쇠의 형식이 다름');
  });
});

// ---------------------------------------------------------------- 겹싸이는 자리(정적, 앱이 만드는 실행기 글 전부)

describe('앱이 만들어 올리는 실행기 글 전부에 목록이 겹싸이는 자리가 없음', () => {
  it('자동 작업·비밀번호 권한·메일 그룹 실행기', () => {
    const g = psWrapped(GRAPH);
    const w = psWrapped(PW);
    const e = psWrapped(EXO);
    expect(g.wrapped).toEqual([]);
    expect(w.wrapped).toEqual([]);
    expect(e.wrapped).toEqual([]);
    // 검사가 헛돌지 않는지: 목록을 한 개로 내보내는 함수와 부르는 자리를 실제로 알아봄
    expect(g.commas).toEqual(expect.arrayContaining(['g-all', 'people', 'ids-of', 'role-mails', 'role-managers', 'trusted-admins', 'allowed-editors', 'prev-history', 'duty-members', 'direct-licenses']));
    expect(g.commas).not.toContain('task-roster');
    expect(w.commas).toContain('pw-list');
    expect(g.calls).toBeGreaterThan(50);
    expect(e.calls).toBe(1);
  });
  it('검사 자체: 겹싸이는 자리를 찾아냄', () => {
    const src = ['function L() { return ,@(1) }', 'function M() { return L }', 'function X() { $a = @(L); $b = @((L)); L | Where-Object { $_ }; foreach ($c in (M)) { }; $d = @(M) }'].join('\n');
    expect(psWrapped(src).wrapped).toEqual(['x: @(l)', 'x: l |', 'x: @(m)']);
  });
});

// ---------------------------------------------------------------- 권한 명단(R6D-2)

const people = (w: World): { admins: string[]; managers: string[]; source: string; guard?: unknown } => {
  const r = w.run(GRAPH, 'check');
  const arr = (x: unknown): string[] => (Array.isArray(x) ? (x as string[]) : []);
  const t = r.ps.get('trusted') as { admins: unknown; managers: unknown; source: string; guard?: unknown };
  expect(r.res.people).toBe(t.source);
  return { admins: arr(t.admins), managers: arr(t.managers), source: t.source, guard: t.guard };
};

describe('R6D-2 권한 명단을 버전 기록대로 읽음', () => {
  it('버전 하나·여럿, 관리자 한 분·여러 분, 담당자 없음 모두 그대로(한 겹)', () => {
    const w = new World();
    w.roles([DEF]);
    expect(people(w)).toEqual({ admins: [DEF], managers: [], source: 'record', guard: null });
    w.roles([DEF, 'adm2@school.kr', 'adm3@school.kr'], ['mgr@school.kr'], DEF, { guard: { noStudentTeams: ['x'] } });
    expect(people(w)).toEqual({ admins: [DEF, 'adm2@school.kr', 'adm3@school.kr'], managers: ['mgr@school.kr'], source: 'record', guard: { noStudentTeams: ['x'] } });
    // 다른 관리자가 저장한 판도 통째로
    w.roles([DEF, 'adm2@school.kr'], [], 'adm2@school.kr');
    expect(people(w)).toEqual({ admins: [DEF, 'adm2@school.kr'], managers: [], source: 'record', guard: null });
    // 관리자 명단이 빈 판이면 기본 관리자만
    w.roles([], [], DEF);
    expect(people(w)).toEqual({ admins: [DEF], managers: [], source: 'record', guard: null });
  });
  it('명단에 없는 분·담당자·빠진 분·꾸민 판이 고친 명단은 받아들이지 않음', () => {
    const w = new World();
    w.roles([DEF, 'adm2@school.kr', 'gone@school.kr'], ['mgr@school.kr']);
    w.roles([DEF, 'adm2@school.kr'], ['mgr@school.kr'], 'adm2@school.kr');
    const good = { admins: [DEF, 'adm2@school.kr'], managers: ['mgr@school.kr'], source: 'record', guard: null };
    const tries: (() => void)[] = [
      () => w.roles([DEF, 'out@school.kr'], ['out@school.kr'], 'out@school.kr'),
      // M365 담당자는 앱에서도 M365 담당자 명단을 바꿀 수 없음(관리자만)
      () => w.roles([DEF, 'adm2@school.kr'], ['mgr@school.kr', 'out@school.kr'], 'mgr@school.kr'),
      () => w.roles([DEF, 'adm2@school.kr', 'gone@school.kr'], ['gone@school.kr'], 'gone@school.kr'),
      // 고친 분만 기본 관리자로 바꿔 적은 판(내용의 쓴 분은 다른 분)
      () => w.roles([DEF, 'out@school.kr'], ['out@school.kr'], 'out@school.kr', {}, { by: DEF, byId: `id-def` })
    ];
    for (const t of tries) {
      t();
      expect(people(w)).toEqual(good);
    }
    // 그 위에 관리자가 다시 저장하면 그 판부터 다시
    w.roles([DEF, 'adm2@school.kr'], [], 'adm2@school.kr');
    expect(people(w)).toEqual({ ...good, managers: [] });
  });
  it('기본 관리자 판이 없거나 못 읽으면: 저장해 둔 명단 가운데 지금 권한 명단에도 있는 분만, 파일이 없으면 기본 관리자만', () => {
    const w = new World();
    w.cfg = { ...w.cfg, admins: [DEF, 'adm2@school.kr', 'gone@school.kr'], managers: ['mgr@school.kr'] };
    w.roles([DEF, 'adm2@school.kr', 'out@school.kr'], ['mgr@school.kr', 'out@school.kr'], 'out@school.kr');
    const a = people(w);
    expect([a.admins, a.managers]).toEqual([[DEF, 'adm2@school.kr'], ['mgr@school.kr']]);
    expect(a.source).toContain('no version saved by the default admin');
    w.fail = '/versions';
    const b = people(w);
    expect([b.admins, b.managers]).toEqual([[DEF, 'adm2@school.kr'], ['mgr@school.kr']]);
    expect(b.source).toContain('role list unreadable');
    const none = new World();
    none.cfg = w.cfg;
    expect(people(none).admins).toEqual([DEF]);
    expect(people(none).managers).toEqual([]);
  });
  it('어떤 버전 기록이어도 실행기가 믿는 관리자·M365 담당자·보호값 = 앱(trustRoles)', async () => {
    // 정해 둔 차례로 도는 난수(늘 같은 기록)
    let seed = 7;
    const rnd = (n: number): number => {
      seed = (seed * 1103515245 + 12345) % 2147483648;
      return Math.floor((seed / 2147483648) * n);
    };
    const pool = [DEF, 'adm2@school.kr', 'adm3@school.kr', 'mgr@school.kr', 'gone@school.kr', 'out@school.kr'];
    const some = (): string[] => pool.filter(() => rnd(3) === 0);
    let records = 0;
    let wide = 0;
    for (let k = 0; k < 120; k++) {
      const w = new World();
      const size = 1 + rnd(7);
      for (let i = 0; i < size; i++) {
        const by = i === 0 ? DEF : pool[rnd(pool.length)];
        const forged = rnd(6) === 0 ? { by: pool[rnd(pool.length)], byId: undefined as string | undefined } : {};
        w.roles(some().concat(rnd(2) ? ['adm2@school.kr'] : []), some(), by, rnd(2) ? { guard: { noStudentTeams: [`${10000000 + i}-1111-2222-3333-444444444444`] } } : {}, forged);
      }
      const vers = w.files[`SET/${ROLE_RECORD_FILE}`].vers;
      const marks: IRoleVersion[] = vers.map((v) => ({ id: v.id, by: v.by || '', byId: v.byId || '' }));
      const app = await trustRoles(marks, (i) => Promise.resolve(parseRoleRecord(vers[i].body)), { mails: [DEF], ids: ['id-def'] });
      const mine = people(w);
      if (!app) {
        expect([k, mine.admins, mine.source !== 'record']).toEqual([k, [DEF], true]);
        continue;
      }
      records++;
      const rec: IRoleRecord = app.rec;
      const mails = (l: { email?: string }[] | undefined): string[] => (l || []).map((x) => x.email || '');
      const uniq = (l: string[]): string[] => l.filter((x, i) => l.indexOf(x) === i).sort();
      // 기본 관리자는 앱에서도 늘 관리자(명단이 비면 실행기는 기본 관리자를 적음)
      expect([k, uniq(mine.admins.concat([DEF]))]).toEqual([k, uniq(mails(rec.roles.admins).concat([DEF]))]);
      expect([k, uniq(mine.managers)]).toEqual([k, uniq(mails(rec.roles.m365 && rec.roles.m365.managers))]);
      expect([k, mine.guard || undefined]).toEqual([k, rec.guard]);
      if (mine.admins.length > 1) wide++;
    }
    expect(records).toBeGreaterThan(80);
    expect(wide).toBeGreaterThan(40);
  });
});

// ---------------------------------------------------------------- 저장한 분에 따라 받아들이고 거절하기

/** 관리자 adm2, 담당자 mgr. 'gone'은 빠진 관리자(예전 판에만 있음) */
const roleWorld = (): World => {
  const w = new World();
  w.roles([DEF, 'adm2@school.kr', 'gone@school.kr'], ['mgr@school.kr']);
  w.roles([DEF, 'adm2@school.kr'], ['mgr@school.kr']);
  return w;
};
const ROLE_ID = ROLES.filter((r) => r.key === 'password')[0].id;

describe('학생 비밀번호 임시 권한: 관리자가 저장한 파일만', () => {
  const T0 = NOW / 1000;
  const file = {
    v: 1,
    students: { '1-1': ['26_10101@school.kr', '26_10102@school.kr'] },
    grants: [{ id: 'abcdef1234', teachers: [{ name: 'n', email: 't11@school.kr' }], classes: ['1-1'], from: T0 - 60, until: T0 + 3600 }]
  };
  const run = (by: string, extra: Partial<IVer> = {}): { w: World; res: Json } => {
    const w = roleWorld();
    w.put('ADMIN', PW_GRANT_NAME, file, by, extra);
    return { w, res: w.run(PW, PW_RUN_TASK).res };
  };
  it('기본 관리자·다른 관리자(메일 없이 id만 적힌 판도)가 저장하면 줌', () => {
    for (const r of [run(DEF), run('adm2@school.kr'), run('adm2@school.kr', { by: '' })]) {
      expect(r.res).toMatchObject({ ok: true, trusted: true });
      expect((r.res.grants as Json[])[0]).toMatchObject({ state: 'given', students: 2 });
      expect(r.w.aus).toEqual([{ id: 'au1', description: expect.stringContaining('abcdef1234'), members: [USERS[9].id, USERS[10].id] }]);
    }
  });
  it('명단에 없는 분·M365 담당자·빠진 관리자·실행기 자신·누구인지 모르는 판은 거절(아무것도 만들지 않음)', () => {
    for (const r of [run('out@school.kr'), run('mgr@school.kr'), run('gone@school.kr'), run('', { app: 'runner-app' }), run('', { by: '', byId: '' })]) {
      expect(r.res).toMatchObject({ ok: false, trusted: false, grants: [] });
      expect(r.res.failed).toEqual(['grant file edited by someone who is not an admin']);
      expect(r.w.writes.filter((x) => /administrativeUnits|roleAssignments/.test(x))).toEqual([]);
    }
  });
  it('권한 명단 자체를 명단에 없는 분·담당자가 고쳐 자기를 넣어도 거절', () => {
    for (const by of ['out@school.kr', 'mgr@school.kr']) {
      const w = roleWorld();
      w.roles([DEF, 'adm2@school.kr', by], ['mgr@school.kr', by], by);
      w.put('ADMIN', PW_GRANT_NAME, file, by);
      expect(w.run(PW, PW_RUN_TASK).res).toMatchObject({ ok: false, trusted: false, grants: [] });
    }
  });
});

describe('담임 비밀번호 권한·졸업생 정리·관리자 기록 폴더', () => {
  const want = { roleId: ROLE_ID, classes: [{ grade: 1, cls: 1, students: ['26_10101@school.kr'], teachers: ['t11@school.kr'] }] };
  it('담임 권한: 관리자·M365 담당자가 저장한 목표만(앱에서 저장할 수 있는 분과 같음)', () => {
    for (const by of [DEF, 'adm2@school.kr', 'mgr@school.kr']) {
      const w = roleWorld();
      w.put('ADMIN', AU_WANT_FILE, want, by);
      expect([by, w.run(GRAPH, 'au').res]).toEqual([by, expect.objectContaining({ ok: true, created: 1, added: 1, rolesAdded: 1 })]);
      expect(w.aus[0].description).toBe(`${AU_MARK} 1-1`);
    }
    for (const by of ['out@school.kr', 'gone@school.kr']) {
      const w = roleWorld();
      w.put('ADMIN', AU_WANT_FILE, want, by);
      const r = w.run(GRAPH, 'au').res;
      expect([by, r]).toEqual([by, expect.objectContaining({ ok: false, error: 'want file edited by someone who is not an admin or manager', rolesPending: false })]);
      expect(w.writes.filter((x) => /administrativeUnits|roleAssignments/.test(x))).toEqual([]);
    }
  });
  const grad = (approvedByMail: string): Json => ({
    batches: [{ id: 'b1', blockOn: '2027-05-01', deleteOn: '2027-06-01', approvedByMail, users: [{ id: USERS[9].id, upn: '26_10101@school.kr' }] }]
  });
  it('졸업생 정리: 관리자가 저장하고 관리자가 승인한 묶음만', () => {
    const ok = roleWorld();
    ok.put('ADMIN', GRAD_FILE, grad('ADM2@school.kr'), 'adm2@school.kr');
    expect(ok.run(GRAPH, 'graduates').res).toMatchObject({ ok: true, counts: { blocked: 1, deleted: 0 } });
    // 저장은 관리자, 승인한 분은 명단에 없음 → 그 묶음은 건너뜀
    const other = roleWorld();
    other.put('ADMIN', GRAD_FILE, grad('out@school.kr'), 'adm2@school.kr');
    expect(other.run(GRAPH, 'graduates').res).toMatchObject({ ok: true, counts: { blocked: 0, waiting: 0 } });
    for (const by of ['mgr@school.kr', 'out@school.kr', 'gone@school.kr']) {
      const w = roleWorld();
      w.put('ADMIN', GRAD_FILE, grad(DEF), by);
      expect([by, w.run(GRAPH, 'graduates').res]).toEqual([by, expect.objectContaining({ ok: false, error: 'graduate list edited by someone who is not an admin' })]);
      expect(w.writes.filter((x) => /\/users\//.test(x))).toEqual([]);
    }
  });
  const person = (id: number, mail: string): { PrincipalId: number; Member: Json } => ({ PrincipalId: id, Member: { Email: mail, PrincipalType: 1, LoginName: `i:0#.f|membership|${mail}` } });
  it('폴더 권한: 명단을 확인했으므로 관리자·담당자는 두고(없으면 더하고) 명단에 없는 분만 뺌, 명단을 못 읽으면 빼지 않음', () => {
    const w = roleWorld();
    w.folderNow = [{ PrincipalId: 3, Member: { Email: '', PrincipalType: 8, LoginName: 'owners' } }, person(11, DEF), person(12, 'mgr@school.kr'), person(13, 'gone@school.kr')];
    expect(w.run(GRAPH, 'folder').res).toMatchObject({ ok: true, added: ['adm2@school.kr'], removed: ['gone@school.kr'], failed: [] });
    w.fail = '/versions';
    w.writes = [];
    expect(w.run(GRAPH, 'folder').res).toMatchObject({ ok: true, removed: [], heldRemove: 2, rolesPending: true });
    expect(w.writes.filter((x) => /^DELETE/.test(x))).toEqual([]);
  });
  it('간편 관리센터: 관리자·담당자 계정은 고치지 못하고(보호), 보호값의 팀 목록도 봄', () => {
    const w = roleWorld();
    const gid = '22222222-1111-2222-3333-444444444444';
    w.roles([DEF, 'adm2@school.kr'], ['mgr@school.kr'], 'adm2@school.kr', { guard: { noStudentTeams: [gid] } });
    const { ps } = w.run(GRAPH, 'check');
    expect(ps.call('Is-Protected', 'adm2@school.kr', '')).toBe(true);
    expect(ps.call('Is-Protected', 'mgr@school.kr', '')).toBe(true);
    expect(ps.call('Is-Protected', 'out@school.kr', '')).toBe(false);
    expect((ps.call('Trusted-Guard') as Json).noStudentTeams).toEqual([gid]);
    expect(ps.call('No-Student-Rule', gid, USERS[9].id)).toBe('students may not join this team');
  });
});

// ---------------------------------------------------------------- 지도 당번 선생님 명단(R6D-3)

describe('R6D-3 지도 당번 선생님 명단 맞추기가 지도마다 한 번씩', () => {
  const world = (): World => {
    const w = roleWorld();
    w.groups = { 'g1@school.kr': ['t11@school.kr', 't12@school.kr'], 'g2@school.kr': ['t13@school.kr'] };
    const pool: Json = {};
    DUTY_KINDS.forEach((k, i) => {
      w.put('SET', dutyFileOf(k), {});
      const id = w.files[`SET/${dutyFileOf(k)}`].id;
      w.sheets[`${id}/${TEACHER_SHEET}`] = [['이름', '이메일'], ['가나다', 't11@school.kr']];
      pool[k.key] = { groups: [{ mail: i === 0 ? 'g1@school.kr' : 'g2@school.kr' }], include: [], exclude: [] };
    });
    w.put('SET', SETTINGS_FILE, { duty: { pool } }, 'out@school.kr');
    return w;
  };
  const rows = (w: World, i: number): unknown[][] => w.sheets[`${w.files[`SET/${dutyFileOf(DUTY_KINDS[i])}`].id}/${TEACHER_SHEET}`].slice(1);
  it('그룹에 새로 들어온 선생님(한 분·여러 분)이 지도마다 자기 엑셀에 들어감', () => {
    const w = world();
    const r = w.run(GRAPH, 'duty').res;
    expect(r).toMatchObject({ ok: true, kinds: DUTY_KINDS.length, skipped: [], kindErrors: [] });
    expect((r.changes as Json[]).map((c) => c.kind)).toEqual(DUTY_KINDS.map((k) => k.key));
    expect(rows(w, 0)).toEqual([['가나다', 't11@school.kr'], ['라마바', 't12@school.kr']]);
    for (let i = 1; i < DUTY_KINDS.length; i++) expect(rows(w, i)).toEqual([['사아자', 't13@school.kr']]);
    expect((w.result('duty').history as Json[])[0].changes).toHaveLength(DUTY_KINDS.length);
    // 다시 돌면 바꿀 것 없음, 기록은 그대로 한 줄
    const again = w.run(GRAPH, 'duty').res;
    expect(again).toMatchObject({ ok: true, kinds: DUTY_KINDS.length, changes: [] });
    expect(w.result('duty').history).toHaveLength(1);
  });
  it('설정 파일을 아무나 고쳐도 관리자가 저장한 보호값(지도 당번 선생님)을 씀, 명단이 비면 비우지 않음', () => {
    const w = world();
    const k0 = DUTY_KINDS[0].key;
    w.roles([DEF, 'adm2@school.kr'], [], 'adm2@school.kr', { guard: { dutyPool: { [k0]: { groups: [], include: [P('t13@school.kr')], exclude: ['t11@school.kr', 't12@school.kr'] } }, dutyFiles: {} } });
    const r = w.run(GRAPH, 'duty').res;
    expect(r).toMatchObject({ ok: true, kinds: 1 });
    expect(rows(w, 0).filter((x) => x[0])).toEqual([['사아자', 't13@school.kr']]);
    expect(rows(w, 1)).toEqual([['가나다', 't11@school.kr']]);
  });
  it('그룹 없이 더한 분만 정한 지도는 그분들만(학교 계정 전체를 읽지 않음, R6C-2)', () => {
    const w = world();
    const k0 = DUTY_KINDS[0].key;
    w.roles([DEF, 'adm2@school.kr'], [], 'adm2@school.kr', { guard: { dutyPool: { [k0]: { groups: [], include: [P('t12@school.kr'), P('t13@school.kr')], exclude: [] } }, dutyFiles: {} } });
    expect(w.run(GRAPH, 'duty').res).toMatchObject({ ok: true, kinds: 1 });
    expect(rows(w, 0).filter((x) => x[0]).map((x) => x[1]).sort()).toEqual(['t12@school.kr', 't13@school.kr']);
  });
  it("그만둔 분(계정 사용 중지)은 '더한 분'에 남아 있어도 넣지 않음(앱과 같게, R7A-2)", () => {
    const w = world();
    const k0 = DUTY_KINDS[0].key;
    w.off = ['t12@school.kr'];
    w.roles([DEF, 'adm2@school.kr'], [], 'adm2@school.kr', { guard: { dutyPool: { [k0]: { groups: [], include: [P('t12@school.kr'), P('t13@school.kr')], exclude: [] } }, dutyFiles: {} } });
    expect(w.run(GRAPH, 'duty').res).toMatchObject({ ok: true, kinds: 1 });
    expect(rows(w, 0).filter((x) => x[0]).map((x) => x[1])).toEqual(['t13@school.kr']);
  });
});

// ---------------------------------------------------------------- 학생 명단 맞추기(R6D-4)

describe('R6D-4 학생 명단 맞추기의 지난 기록이 겹싸이지 않음', () => {
  const HEAD = ['학번', '학년', '반', '번호', '이름', '계정'];
  const world = (rosterYear?: number): World => {
    const w = roleWorld();
    w.cfg = { ...w.cfg, rosterFile: { driveId: 'D', itemId: 'ROSTER', sheet: '학생' }, enrollFile: { driveId: 'D', itemId: 'ENROLL' } };
    w.put('SET', SETTINGS_FILE, rosterYear ? { newYear: { rosterYear } } : {});
    w.sheets['ROSTER/학생'] = [HEAD, ['10102', 1, 1, 2, '홍나람', '26_10102@school.kr'], ['10103', 1, 1, 3, '홍다람', '26_10103@school.kr']];
    w.sheets['ENROLL/2027학년도 학적변동'] = [
      ['구분', '학번', '성명', '전입일', '전출일'],
      ['전입', '10101', '홍가람', '2027-04-01', ''],
      ['전출', '10103', '홍다람', '', '2027-04-02']
    ];
    return w;
  };
  it('넣고 뺀 뒤 기다리는 날이 이어져도 기록은 한 겹(까닭 셋 모두), 옛 기록이 그대로 남음', () => {
    const w = world(2027);
    // 두 줄짜리 명단이라 '많이 바뀜' 멈춤을 풀고(force)
    const r = w.run(GRAPH, 'roster', { force: true }).res;
    expect(r).toMatchObject({ ok: true, added: ['10101 홍가람'], removed: ['10103 홍다람'], failed: [], noAccount: [] });
    expect(w.sheets['ROSTER/학생'].slice(1).map((x) => [x[1], x[2], x[3], x[4], x[5]])).toEqual([
      [1, 1, 1, '홍가람', '26_10101@school.kr'],
      [1, 1, 2, '홍나람', '26_10102@school.kr']
    ]);
    const hist = (): Json[] => w.result('roster').history as Json[];
    expect(hist()).toHaveLength(1);
    const waits: [number | undefined, string][] = [
      [2028, 'newYearRoster'],
      [2026, 'oldYearRoster'],
      [undefined, 'noSettingsFolder']
    ];
    waits.forEach(([y, note], i) => {
      if (y) w.put('SET', SETTINGS_FILE, { newYear: { rosterYear: y } });
      else w.cfg = { ...w.cfg, settingsFolderId: '' };
      for (let day = 0; day < 3; day++) w.run(GRAPH, 'roster');
      // 기다림 한 줄씩만 늘고, 모두 한 겹
      expect(hist().map((x) => x.note)).toEqual(waits.slice(0, i + 1).map((x) => x[1]).reverse().concat([undefined as unknown as string]));
      expect(hist()[0].note).toBe(note);
      expect(hist().every((x) => !Array.isArray(x))).toBe(true);
      expect(hist()[hist().length - 1]).toMatchObject({ added: ['10101 홍가람'], removed: ['10103 홍다람'] });
    });
  });
  it('지난 기록이 없는 첫 기다림도 한 줄', () => {
    const w = world(2028);
    w.run(GRAPH, 'roster');
    w.run(GRAPH, 'roster');
    expect((w.result('roster').history as Json[]).map((x) => x.note)).toEqual(['newYearRoster']);
  });
});

describe('실행 프로그램 버전', () => {
  it('자동 작업 28·비밀번호 권한 3, 예전 실행기(v27)면 관리 화면이 다시 준비하기를 안내', () => {
    expect([GRAPH_RUNBOOK_VERSION, PW_RUNBOOK_VERSION]).toEqual([28, 3]);
    expect([runbookVersionOf(graphRunbookScript()), runbookVersionOf(pwGrantRunbookScript())]).toEqual([28, 3]);
    const saved = cleanTaskConfig({ runbookVersion: 27, features: { duty: { on: true, days: [1], time: '05:00' } } });
    const t = oldRunnerText(saved)!;
    expect(t).toContain('실행기가 예전 버전입니다(v27, 지금 앱은 v28)');
    expect(t).toContain("'자동 작업 다시 준비하기'를 누릅니다");
    expect(oldRunnerText({ ...saved, runbookVersion: 28 })).toBeUndefined();
  });
});
