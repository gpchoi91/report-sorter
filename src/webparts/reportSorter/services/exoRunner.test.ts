import {
  AUTOMATION_OPERATOR_ROLE,
  EXCHANGE_ADMIN_ROLE,
  EXO_MODULE_VERSION,
  IMailOp,
  IMailOpResult,
  IMailRunRec,
  IRunnerConfig,
  MANAGE_AS_APP_ROLE,
  RUNBOOK_VERSION,
  armBase,
  canDrop,
  bufText,
  armError,
  chunkIndexes,
  cleanAllow,
  ensureAllowVariable,
  groupAllowed,
  patternMatches,
  chunkOps,
  cleanLog,
  combineRecs,
  configProblems,
  conflictingOps,
  encodeOps,
  ensureExoPermission,
  ensureExoRole,
  ensureModule,
  ensureRunbook,
  failedOps,
  finalStatus,
  friendlyExo,
  isRunnerGroup,
  jobFinished,
  mergeResults,
  newJobId,
  normalizeOps,
  opProblem,
  parseJobOutput,
  runbookScript,
  runbookVersionOf,
  startJob,
  summarize,
  syncOperators,
  undoOps,
  upsertRun,
  waitJobs
} from './exoRunner';
import { opsErrors } from './exoRunnerStore';

const cfg: IRunnerConfig = { v: 1, subscriptionId: 'f47d55be-4970-4d9b-a9e2-000000000000', resourceGroup: 'rs-report-sorter', account: 'rs-mail-runner', location: 'koreacentral', organization: 'school.onmicrosoft.com' };
const add = (g: string, m: string): IMailOp => ({ g, m, op: 'add' });
const rem = (g: string, m: string): IMailOp => ({ g, m, op: 'remove' });
const fromB64 = (b: string): unknown => JSON.parse(decodeURIComponent(atob(b).replace(/[\s\S]/g, (c) => `%${c.charCodeAt(0).toString(16).padStart(2, '0')}`)));
const noSleep = (): Promise<void> => Promise.resolve();

describe('건 다듬기', () => {
  it('같은 건은 한 번만, 대소문자 무시, 넣기 먼저', () => {
    const r = normalizeOps([rem('110@s.kr', 'A@s.kr'), add('201@S.kr', 'a@s.kr'), add('201@s.kr', 'A@S.KR')]);
    expect(r).toEqual([add('201@s.kr', 'a@s.kr'), rem('110@s.kr', 'a@s.kr')]);
  });
  it.each([
    [add('110', 'a@s.kr'), '그룹 주소'],
    [add('110@s.kr', ''), '계정 주소'],
    [add("110@s.kr'; Remove-Mailbox x", 'a@s.kr'), '그룹 주소'],
    [add('110@s.kr', 'a@s.kr;b@s.kr'), '계정 주소'],
    [{ g: '110@s.kr', m: 'a@s.kr', op: 'x' } as unknown as IMailOp, '넣기·빼기']
  ])('이상한 건 막기 %#', (o, word) => expect(opProblem(o)).toContain(word));
  it('정상 건은 문제 없음', () => expect(opProblem(add('110@daejin.sen.hs.kr', '26_10101@daejin.sen.hs.kr'))).toBeUndefined());
  it('같은 그룹에 넣고 빼는 건은 오류', () => {
    expect(conflictingOps([add('a@s.kr', 'x@s.kr'), rem('A@s.kr', 'X@s.kr')])).toHaveLength(1);
    expect(opsErrors([add('a@s.kr', 'x@s.kr'), rem('a@s.kr', 'x@s.kr')]).join()).toContain('넣고 빼는');
    expect(opsErrors([add('a@s.kr', 'x@s.kr'), rem('b@s.kr', 'x@s.kr')])).toEqual([]);
  });
});

describe('작업 나누기', () => {
  it('한 학생의 넣기·빼기는 같은 작업에, 작업 안에서도 넣기 먼저', () => {
    const ops: IMailOp[] = [];
    for (let i = 0; i < 5; i++) ops.push(add('201@s.kr', `s${i}@s.kr`), rem('101@s.kr', `s${i}@s.kr`));
    const c = chunkOps(normalizeOps(ops), 4);
    expect(c.length).toBe(3);
    c.forEach((chunk) => {
      const members = chunk.map((o) => o.m);
      members.forEach((m) => expect(chunk.filter((o) => o.m === m)).toHaveLength(2));
      const firstRemove = chunk.findIndex((o) => o.op === 'remove');
      expect(chunk.slice(firstRemove).every((o) => o.op === 'remove')).toBe(true);
    });
    expect(c.reduce((n, x) => n + x.length, 0)).toBe(10);
  });
  it('한 학생 건이 크기보다 많아도 쪼개지 않는다', () => expect(chunkOps([add('a@s.kr', 'x@s.kr'), add('b@s.kr', 'x@s.kr'), add('c@s.kr', 'x@s.kr')], 2)).toHaveLength(1));
  it('빈 목록', () => expect(chunkOps([])).toEqual([]));
});

describe('매개변수·결과', () => {
  it('base64 JSON(한글 이름은 보내지 않음)', () => {
    const b = encodeOps([{ g: '110@S.kr', m: 'A@s.kr', op: 'add', name: '김학생' }]);
    expect(b).not.toMatch(/^[[{]/);
    expect(fromB64(b)).toEqual([{ g: '110@s.kr', m: 'a@s.kr', op: 'add' }]);
  });
  it('결과 줄 읽기(앞뒤 다른 출력 무시)', () => {
    const out = parseJobOutput('WARNING: x\r\nRS_RESULT:{"ok":true,"results":[{"i":0,"r":"ok"},{"i":1,"r":"fail","e":"nope"},{"i":"2","r":"weird"}]}\r\n');
    expect(out).toEqual({ ok: true, stage: undefined, error: undefined, results: [{ i: 0, r: 'ok' }, { i: 1, r: 'fail', e: 'nope' }, { i: 2, r: 'fail' }] });
  });
  it('결과가 하나면 PowerShell이 배열을 풀어도 읽는다', () => expect(parseJobOutput('RS_RESULT:{"ok":true,"results":{"i":0,"r":"already"}}')!.results).toEqual([{ i: 0, r: 'already' }]));
  it('결과 없음·깨짐', () => {
    expect(parseJobOutput('')).toBeUndefined();
    expect(parseJobOutput('RS_RESULT:{broken')).toBeUndefined();
    expect(parseJobOutput('RS_RESULT:{"ok":false,"stage":"connect","error":"x"}')).toEqual({ ok: false, stage: 'connect', error: 'x', results: [] });
  });
  it('쪼갠 결과를 전체 번호로 합치고, 끝나지 않은 작업은 비워 둔다', () => {
    const all = normalizeOps([add('2@s.kr', 'a@s.kr'), add('2@s.kr', 'b@s.kr'), rem('1@s.kr', 'a@s.kr'), rem('1@s.kr', 'b@s.kr')]);
    const chunks = chunkIndexes(all, 2);
    expect(chunks).toHaveLength(2);
    const r1 = mergeResults(chunks, [{ ok: true, results: [{ i: 0, r: 'ok' }, { i: 1, r: 'skipped' }] }, undefined]);
    expect(r1).toHaveLength(2);
    const r2 = mergeResults(chunks, [{ ok: true, results: [{ i: 0, r: 'ok' }] }, { ok: false, error: 'boom', results: [] }]);
    expect(r2).toHaveLength(4);
    expect(r2.filter((r) => r.r === 'fail').length).toBe(3);
    expect(r2.find((r) => r.r === 'fail' && r.e === 'boom')).toBeDefined();
  });
  it('요약·끝 상태', () => {
    const rec: { ops: IMailOp[]; results: IMailOpResult[] } = { ops: [add('a@s.kr', 'x@s.kr'), add('a@s.kr', 'y@s.kr'), rem('b@s.kr', 'z@s.kr')], results: [{ i: 0, r: 'ok' }, { i: 1, r: 'already' }] };
    expect(summarize(rec)).toEqual({ ok: 1, already: 1, fail: 0, skipped: 0, dry: 0, pending: 1 });
    expect(finalStatus(rec, [undefined])).toBe('running');
    expect(finalStatus({ ...rec, results: rec.results.concat([{ i: 2, r: 'ok' }]) }, [{ ok: true }])).toBe('done');
    expect(finalStatus({ ...rec, results: rec.results.concat([{ i: 2, r: 'fail' }]) }, [{ ok: true }])).toBe('failed');
  });
  it('작업 상태', () => {
    expect(jobFinished('Completed')).toBe('done');
    expect(jobFinished('Failed')).toBe('failed');
    expect(jobFinished('Suspended')).toBe('failed');
    expect(jobFinished('Running')).toBeUndefined();
    expect(jobFinished('Activating')).toBeUndefined();
  });
});

describe('되돌리기·다시', () => {
  const rec = {
    ops: [add('2@s.kr', 'a@s.kr'), add('2@s.kr', 'b@s.kr'), rem('1@s.kr', 'a@s.kr'), rem('1@s.kr', 'c@s.kr'), rem('1@s.kr', 'd@s.kr')],
    results: [
      { i: 0, r: 'ok' as const },
      { i: 1, r: 'already' as const },
      { i: 2, r: 'ok' as const },
      { i: 3, r: 'fail' as const },
      { i: 4, r: 'skipped' as const }
    ]
  };
  it('실제로 바뀐 것만 반대로, 다시 넣기 먼저', () => expect(undoOps(rec)).toEqual([add('1@s.kr', 'a@s.kr'), rem('2@s.kr', 'a@s.kr')]));
  it('실패·건너뜀만 다시', () => expect(failedOps(rec)).toEqual([rem('1@s.kr', 'c@s.kr'), rem('1@s.kr', 'd@s.kr')]));
  it('결과 없는 기록은 되돌릴 것 없음', () => expect(undoOps({ ops: rec.ops })).toEqual([]));
  it('처음 + 실패한 것만 다시를 합치면 가장 나중 결과, 바뀐 표시는 남는다', () => {
    const retry = { ops: [rem('1@s.kr', 'c@s.kr')], results: [{ i: 0, r: 'ok' as const }] };
    const c = combineRecs([rec, retry]);
    expect(c.ops).toHaveLength(5);
    expect(c.results.find((r) => r.i === 3)!.r).toBe('ok');
    expect(c.changed).toEqual([true, false, true, true, false]);
  });
});

describe('기록 파일', () => {
  const r = (id: string, at: string, status: 'running' | 'done' = 'done'): IMailRunRec => ({ id, at, by: 'x', email: 'x', source: 's', title: 't', ops: [], jobs: [], status });
  it('깨진 기록은 빈 기록', () => {
    expect(cleanLog(undefined)).toEqual({ v: 1, runs: [] });
    expect(cleanLog({ runs: [{ id: 1 }, null, r('a', '2026-01-01')] }).runs).toHaveLength(1);
  });
  it('최근 것부터, 같은 id는 바꾸고, 하는 중은 잘라 내지 않는다', () => {
    let log = cleanLog(undefined);
    log = upsertRun(log, r('old', '2026-01-01', 'running'), 2);
    log = upsertRun(log, r('b', '2026-01-02'), 2);
    log = upsertRun(log, r('c', '2026-01-03'), 2);
    expect(log.runs.map((x) => x.id)).toEqual(['c', 'b', 'old']);
    log = upsertRun(log, { ...r('old', '2026-01-01'), status: 'done' }, 2);
    expect(log.runs.map((x) => x.id)).toEqual(['c', 'b']);
  });
});

describe('그룹·설정 검사', () => {
  it.each([
    [{ mailEnabled: true, securityEnabled: false, groupTypes: [] }, true],
    [{ mailEnabled: true, securityEnabled: true, groupTypes: [] }, true],
    [{ mailEnabled: true, securityEnabled: false, groupTypes: ['Unified'] }, false],
    [{ mailEnabled: false, securityEnabled: true, groupTypes: [] }, false],
    [{ mailEnabled: true, securityEnabled: false, groupTypes: ['DynamicMembership'], membershipRule: 'x' }, false],
    [{ mailEnabled: true, securityEnabled: false, onPremisesSyncEnabled: true }, false]
  ])('메일 그룹·메일 사용 보안 그룹(동적·동기화·M365 제외) %#', (g, ok) => expect(isRunnerGroup(g)).toBe(ok));
  it('설정 값', () => {
    expect(configProblems(cfg)).toEqual([]);
    expect(configProblems({ ...cfg, subscriptionId: '' }).join()).toContain('구독');
    expect(configProblems({ ...cfg, account: '1abc' }).join()).toContain('Automation');
    expect(configProblems({ ...cfg, resourceGroup: 'a.' }).join()).toContain('리소스 그룹');
    expect(configProblems({ ...cfg, organization: 'daejin.sen.hs.kr' }).join()).toContain('도메인');
  });
  it('주소', () => expect(armBase(cfg)).toBe('https://management.azure.com/subscriptions/f47d55be-4970-4d9b-a9e2-000000000000/resourceGroups/rs-report-sorter/providers/Microsoft.Automation/automationAccounts/rs-mail-runner'));
  it('작업 이름은 GUID', () => {
    expect(newJobId()).toMatch(/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/);
  });
  it('오류 글', () => {
    expect(armError({ status: 403, message: 'AuthorizationFailed' })).toContain('실행 권한 맞추기');
    expect(armError({ status: 404, message: 'x' })).toContain('다시 설정');
    expect(armError(new Error('AADSTS65001 consent'))).toContain('동의');
    expect(friendlyExo("Couldn't find object \"x\"")).toContain('30분');
    expect(friendlyExo('not allowed type: MailUniversalSecurityGroup')).toContain('그룹 종류');
    expect(friendlyExo('group not allowed')).toContain('주소 모양');
    expect(friendlyExo('member not in school')).toContain('학교 도메인');
  });
});

describe('runbook', () => {
  const ps = runbookScript();
  it('버전 표시·읽기', () => {
    expect(runbookVersionOf(ps)).toBe(RUNBOOK_VERSION);
    expect(runbookVersionOf('nothing')).toBe(0);
  });
  it('관리 ID로 연결하고, 메일 그룹 종류만, 넣기 실패한 회원은 빼지 않는다', () => {
    expect(ps).toContain('Connect-ExchangeOnline -ManagedIdentity -Organization $Organization');
    expect(ps).toContain("@('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup') -contains");
    expect(ps).toContain("$addBad.ContainsKey(([string]$o.m).ToLower())");
    expect(ps).toContain('-BypassSecurityGroupManagerCheck');
    // 만드는 것은 메일 그룹뿐(1.95.0), 사서함·계정은 건드리지 않음
    expect(ps).not.toMatch(/Remove-Mailbox|Set-Mailbox|New-(?!DistributionGroup )|Invoke-Expression|iex /);
  });
  it('Windows PowerShell의 ConvertFrom-Json 배열 덩어리를 foreach로 푼다', () => {
    expect(ps).toContain('foreach ($x in $parsed) { $ops += $x }');
    expect(ps).not.toContain('@($json | ConvertFrom-Json)');
  });
  it('ASCII만(Automation이 인코딩을 잘못 읽어도 깨지지 않게)', () => expect(ps.split('').every((c) => c.charCodeAt(0) < 128)).toBe(true));
  it('학교 도메인을 못 읽으면 멈춘다·빼기에서 못 찾음은 이미 빠짐으로 적지 않는다', () => {
    expect(ps).toContain('accepted domains unreadable');
    expect(ps).not.toContain('$domains.Count -gt 0 -and');
    expect(ps).toMatch(/isn.t a member\|is not a member\|not a member of\"\) \{ Set-R \$i 'already'/);
  });
  it('결과 줄은 RS_RESULT: 로 시작', () => expect(ps).toContain("Write-Output ('RS_RESULT:'"));
  it('괄호·중괄호 짝이 맞다(문자열·주석 밖)', () => {
    const depth: { [k: string]: number } = { '{': 0, '(': 0 };
    let neg = false;
    for (let i = 0; i < ps.length; i++) {
      const c = ps[i];
      if (c === "'") {
        i++;
        while (i < ps.length && !(ps[i] === "'" && ps[i + 1] !== "'")) i += ps[i] === "'" ? 2 : 1;
      } else if (c === '"') {
        i++;
        while (i < ps.length && ps[i] !== '"') i += ps[i] === '`' ? 2 : 1;
      } else if (c === '<' && ps[i + 1] === '#') i = ps.indexOf('#>', i) + 1;
      else if (c === '#' && (i === 0 || ps[i - 1] === '\n' || ps[i - 1] === ' ')) while (i < ps.length && ps[i] !== '\n') i++;
      else if (c === '{' || c === '(') depth[c]++;
      else if (c === '}' || c === ')') {
        depth[c === '}' ? '{' : '(']--;
        if (depth['{'] < 0 || depth['('] < 0) neg = true;
      }
    }
    expect({ depth, neg }).toEqual({ depth: { '{': 0, '(': 0 }, neg: false });
  });
  it('한국어 응답도 글로 읽는다', () => {
    const bytes = Uint8Array.from(unescape(encodeURIComponent('RS_RESULT:{"ok":false,"error":"한글"}')), (c) => c.charCodeAt(0));
    expect(parseJobOutput(bufText(bytes.buffer))!.error).toBe('한글');
  });
});

// ---------------------------------------------------------------- Azure·Graph 호출(가짜)

interface ICallLog {
  method: string;
  path: string;
  body?: unknown;
  scopes?: string[];
}
function fake(handler: (c: ICallLog) => unknown): { calls: ICallLog[]; d: { call: <T>(m: string, p: string, b?: unknown, h?: Record<string, string>, s?: string[]) => Promise<T>; sleep: () => Promise<void> } } {
  const calls: ICallLog[] = [];
  return {
    calls,
    d: {
      sleep: noSleep,
      call: async <T,>(method: string, path: string, body?: unknown, _h?: Record<string, string>, scopes?: string[]): Promise<T> => {
        const c = { method, path, body, scopes };
        calls.push(c);
        const r = handler(c);
        if (r instanceof Error) throw r;
        return r as T;
      }
    }
  };
}
const err = (status: number, message = 'x'): Error => Object.assign(new Error(message), { status });

describe('설정 단계(가짜 Azure)', () => {
  it('모듈: 이미 같은 버전이면 아무것도 안 함', async () => {
    const f = fake(() => ({ properties: { provisioningState: 'Succeeded', version: EXO_MODULE_VERSION } }));
    await ensureModule(f.d, cfg);
    expect(f.calls.filter((c) => c.method === 'PUT')).toHaveLength(0);
  });
  it('모듈: 없으면 정해 둔 버전을 넣고 끝날 때까지 기다림', async () => {
    let n = 0;
    const f = fake((c) => {
      if (c.method === 'PUT') return {};
      n++;
      if (n === 1) return err(404);
      return { properties: { provisioningState: n < 4 ? 'Creating' : 'Succeeded', version: EXO_MODULE_VERSION } };
    });
    await ensureModule(f.d, cfg);
    const put = f.calls.find((c) => c.method === 'PUT')!;
    expect(JSON.stringify(put.body)).toContain(`ExchangeOnlineManagement/${EXO_MODULE_VERSION}`);
    expect(put.scopes).toEqual(['https://management.azure.com/user_impersonation']);
  });
  it('모듈: 실패면 까닭과 함께 멈춤', async () => {
    const f = fake((c) => (c.method === 'PUT' ? {} : c.path.indexOf('modules') >= 0 && f.calls.length === 1 ? err(404) : { properties: { provisioningState: 'Failed', error: { message: 'bad' } } }));
    await expect(ensureModule(f.d, cfg)).rejects.toThrow('bad');
  });
  it('runbook: 이미 같은 버전이 게시돼 있으면 그대로', async () => {
    const f = fake(() => runbookScript());
    await ensureRunbook(f.d, cfg);
    expect(f.calls.every((c) => c.method === 'GET')).toBe(true);
  });
  it('runbook: 만들고 초안 올리고 게시', async () => {
    let published = false;
    const f = fake((c) => {
      if (c.method === 'GET') return published ? runbookScript() : err(404);
      if (c.path.indexOf('/publish') >= 0) {
        published = true;
        return undefined;
      }
      return {};
    });
    await ensureRunbook(f.d, cfg);
    const kinds = f.calls.filter((c) => c.method !== 'GET').map((c) => `${c.method} ${c.path.split('?')[0].split('/').slice(-2).join('/')}`);
    expect(kinds).toEqual(['PUT runbooks/rs-mail-group-members', 'PUT draft/content', 'POST rs-mail-group-members/publish']);
  });
  it('Exchange 권한: 있으면 그대로, 없으면 Exchange.ManageAsApp', async () => {
    const had = fake((c) => (c.path.indexOf('appRoleAssignments') >= 0 ? { value: [{ appRoleId: MANAGE_AS_APP_ROLE, resourceId: 'exo' }] } : { value: [{ id: 'exo' }] }));
    expect(await ensureExoPermission(had.d, 'mi')).toBe('had');
    const f = fake((c) => (c.method === 'POST' ? {} : c.path.indexOf('appRoleAssignments') >= 0 ? { value: [] } : { value: [{ id: 'exo' }] }));
    expect(await ensureExoPermission(f.d, 'mi')).toBe('added');
    expect(f.calls.find((c) => c.method === 'POST')!.body).toEqual({ principalId: 'mi', resourceId: 'exo', appRoleId: MANAGE_AS_APP_ROLE });
  });
  it('Exchange 권한: 방금 만든 관리 ID가 아직 안 보이면 기다렸다 다시', async () => {
    let n = 0;
    const f = fake((c) => (c.method === 'POST' ? {} : c.path.indexOf('appRoleAssignments') >= 0 ? (++n < 3 ? err(404) : { value: [] }) : { value: [{ id: 'exo' }] }));
    expect(await ensureExoPermission(f.d, 'mi')).toBe('added');
  });
  it('Exchange 관리자 역할', async () => {
    const f = fake((c) => (c.method === 'POST' ? {} : { value: [] }));
    expect(await ensureExoRole(f.d, 'mi')).toBe('added');
    expect(f.calls.find((c) => c.method === 'POST')!.body).toEqual({ principalId: 'mi', roleDefinitionId: EXCHANGE_ADMIN_ROLE, directoryScopeId: '/' });
    const had = fake(() => ({ value: [{ roleDefinitionId: EXCHANGE_ADMIN_ROLE, directoryScopeId: '/' }] }));
    expect(await ensureExoRole(had.d, 'mi')).toBe('had');
  });
});

describe('실행 권한 맞추기', () => {
  const scope = armBase(cfg).slice('https://management.azure.com'.length);
  const a = (id: string, pid: string, role: string, sc = scope): { id: string; properties: { principalId: string; roleDefinitionId: string; scope: string } } => ({ id: `${sc}/providers/Microsoft.Authorization/roleAssignments/${id}`, properties: { principalId: pid, roleDefinitionId: `/x/roleDefinitions/${role}`, scope: sc } });
  it('빠진 분은 주고, 목록에 없는 직접 준 Operator만 뺀다(소유자·물려받은 것은 그대로)', async () => {
    const f = fake((c) =>
      c.method === 'GET'
        ? {
            value: [
              a('1', 'keep', AUTOMATION_OPERATOR_ROLE),
              a('2', 'gone', AUTOMATION_OPERATOR_ROLE),
              a('3', 'inherited', AUTOMATION_OPERATOR_ROLE, '/subscriptions/x'),
              a('4', 'owner', '8e3af657-a8ff-443c-a75c-2fe8c4bcb635')
            ]
          }
        : {}
    );
    const r = await syncOperators(f.d, cfg, ['keep', 'new']);
    expect(r).toEqual({ added: ['new'], removed: ['gone'], failed: [] });
    const put = f.calls.find((c) => c.method === 'PUT')!;
    expect(JSON.stringify(put.body)).toContain(AUTOMATION_OPERATOR_ROLE);
    expect(f.calls.filter((c) => c.method === 'DELETE')).toHaveLength(1);
  });
  it('이미 있음(409)은 실패가 아님', async () => {
    const f = fake((c) => (c.method === 'GET' ? { value: [] } : err(409)));
    expect(await syncOperators(f.d, cfg, ['x'])).toEqual({ added: [], removed: [], failed: [] });
  });
});

describe('작업 실행(가짜 Azure)', () => {
  it('작업 매개변수', async () => {
    const f = fake(() => ({}));
    await startJob(f.d, cfg, [add('110@s.kr', 'a@s.kr')], false, 'job1');
    const c = f.calls[0];
    expect(c.method).toBe('PUT');
    expect(c.path).toContain('/jobs/job1?');
    const body = c.body as { properties: { runbook: { name: string }; parameters: { OpsB64: string; Organization: string; DryRun: string } } };
    expect(body.properties.runbook.name).toBe('rs-mail-group-members');
    expect(body.properties.parameters.Organization).toBe('school.onmicrosoft.com');
    expect(body.properties.parameters.DryRun).toBe('0');
    expect(fromB64(body.properties.parameters.OpsB64)).toEqual([{ g: '110@s.kr', m: 'a@s.kr', op: 'add' }]);
  });
  it('끝날 때까지 기다려 결과를 읽는다', async () => {
    let n = 0;
    const f = fake((c) => {
      if (c.path.indexOf('/output') >= 0) return 'RS_RESULT:{"ok":true,"results":[{"i":0,"r":"ok"}]}';
      n++;
      return { properties: { status: n < 3 ? 'Running' : 'Completed' } };
    });
    const w = await waitJobs(f.d, cfg, ['j'], { every: 1 });
    expect(w.pending).toBe(false);
    expect(w.outs[0]).toEqual({ ok: true, stage: undefined, error: undefined, results: [{ i: 0, r: 'ok' }] });
  });
  it('실패로 끝나고 결과 줄이 없으면 작업 오류', async () => {
    const f = fake((c) => (c.path.indexOf('/output') >= 0 ? new ArrayBuffer(0) : { properties: { status: 'Failed', exception: 'module missing' } }));
    const w = await waitJobs(f.d, cfg, ['j']);
    expect(w.outs[0]!.ok).toBe(false);
    expect(w.outs[0]!.stage).toBe('job');
    expect(w.outs[0]!.error).toContain('module missing');
  });
  it('시간 안에 안 끝나면 pending(작업은 Azure에서 계속)', async () => {
    let t = 0;
    const f = fake(() => ({ properties: { status: 'Running' } }));
    const w = await waitJobs({ ...f.d, now: () => new Date((t += 60000)) }, cfg, ['j'], { waitMs: 120000 });
    expect(w.pending).toBe(true);
    expect(w.outs[0]).toBeUndefined();
  });
  it('잠깐의 읽기 오류는 다음 번에 다시', async () => {
    let n = 0;
    const f = fake((c) => {
      if (c.path.indexOf('/output') >= 0) return 'RS_RESULT:{"ok":true,"results":[]}';
      n++;
      return n === 1 ? err(503) : { properties: { status: 'Completed' } };
    });
    const w = await waitJobs(f.d, cfg, ['j']);
    expect(w.pending).toBe(false);
    expect(w.outs[0]!.ok).toBe(true);
  });
});

describe('1.92.0 허용 그룹(반 그룹 말고 바꿔도 되는 메일 그룹)', () => {
  const x = { cleanAllow, groupAllowed, patternMatches, ensureAllowVariable };
  it('cleanAllow: 소문자·주소 모양만·중복 없음·정렬', () => {
    expect(x.cleanAllow([' Teach@S.kr ', 'teach@s.kr', 'bad', "a'b@s.kr", '', undefined, 'art@s.kr'])).toEqual(['art@s.kr', 'teach@s.kr']);
  });
  it('groupAllowed: 반 그룹 모양 또는 허용 목록(v4 실행기부터)', () => {
    const c4 = { groupPattern: '^[0-9]{3,4}@', allowGroups: ['teach@s.kr'], runbookVersion: 4 };
    expect(x.groupAllowed(c4, '110@s.kr')).toBe(true);
    expect(x.groupAllowed(c4, 'Teach@S.kr')).toBe(true);
    expect(x.groupAllowed(c4, 'other@s.kr')).toBe(false);
    expect(x.groupAllowed({ ...c4, runbookVersion: 3 }, 'teach@s.kr')).toBe(false);
    expect(x.patternMatches(c4, 'teach@s.kr')).toBe(false);
    expect(x.patternMatches(c4, '201@s.kr')).toBe(true);
  });
  it('runbook v4: 허용 목록 변수를 읽고(없어도 계속) 그룹 검사에 씀, ASCII만', () => {
    const ps = runbookScript();
    expect(RUNBOOK_VERSION).toBeGreaterThanOrEqual(4);
    expect(ps).toContain("Get-AutomationVariable -Name 'RsGroupAllow'");
    expect(ps).toContain('$allow.ContainsKey($gk)');
    expect(ps.indexOf("Get-AutomationVariable -Name 'RsGroupAllow'")).toBeLessThan(ps.indexOf('function Test-Op'));
    expect(Array.from(ps).every((ch) => ch.charCodeAt(0) < 128)).toBe(true);
  });
  it('ensureAllowVariable: ;로 이은 값을 JSON 문자열로 저장(비면 빈 값)', async () => {
    const calls: { m: string; p: string; b: unknown }[] = [];
    const d = { call: async (m: string, p: string, b?: unknown) => { calls.push({ m, p, b }); return {}; } } as never;
    await x.ensureAllowVariable(d, { ...cfg, allowGroups: ['b@s.kr', 'A@s.kr'] });
    await x.ensureAllowVariable(d, { ...cfg });
    expect(calls[0].m).toBe('PUT');
    expect(calls[0].p).toContain('/variables/RsGroupAllow?');
    expect((calls[0].b as { properties: { value: string } }).properties.value).toBe(JSON.stringify('a@s.kr;b@s.kr'));
    expect((calls[1].b as { properties: { value: string } }).properties.value).toBe(JSON.stringify(''));
  });
});

describe('1.92.0 검토 2회차', () => {
  it('allowListed: 허용 목록만(반 그룹 모양은 아님), v4부터', async () => {
    const { allowListed } = await import('./exoRunner');
    const c4 = { allowGroups: ['teach@s.kr'], runbookVersion: 4 };
    expect(allowListed(c4, 'TEACH@s.kr')).toBe(true);
    expect(allowListed(c4, '110@s.kr')).toBe(false);
    expect(allowListed({ ...c4, runbookVersion: 3 }, 'teach@s.kr')).toBe(false);
    expect(allowListed(undefined, 'teach@s.kr')).toBe(false);
  });
  it('readAllowVariable: 실행기 변수 값을 읽고, 없거나 못 읽으면 빈 목록', async () => {
    const { readAllowVariable } = await import('./exoRunner');
    const ok = { call: async () => ({ properties: { value: JSON.stringify('b@s.kr;A@s.kr;bad') } }) } as never;
    expect(await readAllowVariable(ok, cfg)).toEqual(['a@s.kr', 'b@s.kr']);
    const missing = { call: async () => { throw Object.assign(new Error('nf'), { status: 404 }); } } as never;
    expect(await readAllowVariable(missing, cfg)).toEqual([]);
  });
});

describe('1.95.0 메일 그룹 만들기·지우기', () => {
  it('runbook 본문에 제어 문자가 없고, 다시 만들기·지우기 재확인이 있음', () => {
    const ps = runbookScript();
    // eslint-disable-next-line no-control-regex
    expect(ps).not.toMatch(/[\x00-\x08\x0b\x0c\x0e-\x1f]/);
    expect(ps).toContain("'[\\x00-\\x1f]'");
    expect(ps).toContain('tag not set, group left');
    expect(ps).toContain('$ge.name -eq $n');
    expect(ps).toContain("if ($gi.type -eq 'notfound') { $groups.Remove($gk); return $null }");
    expect(ps).toContain('Start-Sleep -Seconds 15');
    expect(friendlyExo('tag not set, group left')).toContain('Exchange 관리 센터');
    expect(friendlyExo('group not empty')).toContain('빼지 못한 회원');
  });
  const create: IMailOp = { g: 'club@s.kr', m: 'me@s.kr', op: 'create', gName: '동아리', kind: 'distribution', desc: '설명' };
  const add = (m: string): IMailOp => ({ g: 'club@s.kr', m, op: 'add' });
  it('opProblem: 이름·종류·주소 모양 검사', () => {
    expect(opProblem(create)).toBeUndefined();
    expect(opProblem({ ...create, gName: '' })).toContain('이름');
    expect(opProblem({ ...create, gName: 'a;b' })).toContain('쓸 수 없는');
    expect(opProblem({ ...create, kind: undefined })).toContain('종류');
    expect(opProblem({ ...create, g: '한글@s.kr' })).toBeDefined();
    expect(opProblem({ g: 'club@s.kr', m: 'me@s.kr', op: 'delete' })).toBeUndefined();
    expect(opProblem({ ...create, g: 'admin@s.kr' })).toContain('관리용');
    expect(opProblem({ ...create, gName: 'a*b' })).toContain('쓸 수 없는');
  });
  it('normalizeOps·chunkIndexes: 만들기 먼저, 지우기 나중, 한 작업에', () => {
    const ops = normalizeOps([add('a@s.kr'), { g: 'x@s.kr', m: 'b@s.kr', op: 'remove' }, { g: 'old@s.kr', m: 'me@s.kr', op: 'delete' }, create]);
    expect(ops.map((o) => o.op)).toEqual(['create', 'add', 'remove', 'delete']);
    const c = chunkIndexes(ops, 2);
    expect(c).toHaveLength(1);
    expect(c[0].map((i) => ops[i].op)).toEqual(['create', 'add', 'remove', 'delete']);
  });
  it('encodeOps: 만들기는 이름·종류·설명을 함께', () => {
    const b = encodeOps([create, add('a@s.kr')]);
    const json = JSON.parse(decodeURIComponent(Array.from(atob(b)).map((ch) => `%${ch.charCodeAt(0).toString(16).padStart(2, '0')}`).join('')));
    expect(json[0]).toEqual({ g: 'club@s.kr', m: 'me@s.kr', op: 'create', n: '동아리', k: 'distribution', d: '설명' });
    expect(json[1]).toEqual({ g: 'club@s.kr', m: 'a@s.kr', op: 'add' });
  });
  it('undoOps: 넣은 회원 빼고 만든 그룹 지우기(지운 것은 되살리지 않음)', () => {
    const ops = [create, add('a@s.kr'), { g: 'z@s.kr', m: 'me@s.kr', op: 'delete' as const }];
    const u = undoOps({ ops, results: [{ i: 0, r: 'ok' }, { i: 1, r: 'ok' }, { i: 2, r: 'ok' }] });
    expect(u.map((o) => `${o.op}:${o.g}:${o.m}`)).toEqual(['remove:club@s.kr:a@s.kr', 'delete:club@s.kr:me@s.kr']);
    expect(undoOps({ ops, results: [{ i: 0, r: 'fail' }, { i: 1, r: 'fail' }] })).toEqual([]);
  });
  it('runbook v5+: 만들기·표시·지우기 검사, ASCII만', () => {
    const ps = runbookScript();
    expect(RUNBOOK_VERSION).toBeGreaterThanOrEqual(5);
    expect(ps).toContain('New-DistributionGroup');
    expect(ps).toContain("-CustomAttribute15 'report-sorter'");
    expect(ps).toContain("return 'not created by app'");
    expect(ps).toContain("'group not empty'");
    expect(ps).toContain("'too old to delete'");
    expect(ps).toContain("'create failed'");
    expect(ps).toContain("Set-R $i 'fail' 'tag not set'");
    expect(ps).toContain('Remove-DistributionGroup');
    expect(ps.indexOf('Do-Create $i')).toBeLessThan(ps.indexOf('$p = Test-Op $o'));
    expect(ps.indexOf('foreach ($i in $deletes)')).toBeGreaterThan(ps.indexOf('foreach ($i in $removes)'));
    expect(Array.from(ps).every((ch) => ch.charCodeAt(0) < 128)).toBe(true);
  });
  it('friendlyExo: 이미 있음·앱이 만든 그룹 아님', () => {
    expect(friendlyExo('group exists')).toContain('이미 있습니다');
    expect(friendlyExo('not created by app')).toContain('앱이 만든 그룹이 아니라');
  });
  it('opsErrors: 만들기는 한 작업에 들어가는 만큼만', () => {
    const many = [create].concat(Array.from({ length: 600 }, (_, i) => add(`u${i}@s.kr`)));
    expect(opsErrors(many).join()).toContain('처음 회원');
    expect(opsErrors([create, add('a@s.kr')])).toEqual([]);
  });
});

describe('1.97.3 메일 그룹 지우기(drop, runbook v6)', () => {
  const drop: IMailOp = { g: 'Club@s.kr', m: 'Me@s.kr', op: 'drop', x: '11111111-2222-3333-4444-555555555555', gName: '동아리' };
  it('주소·id 검사, 인코딩에 id, 한 작업에 맨 뒤, 되돌리기 없음', () => {
    expect(opProblem(drop)).toBeUndefined();
    expect(opProblem({ ...drop, x: 'bad id' })).toContain('id');
    const json = JSON.parse(decodeURIComponent(escape(atob(encodeOps([drop])))));
    expect(json).toEqual([{ g: 'club@s.kr', m: 'me@s.kr', op: 'drop', x: '11111111-2222-3333-4444-555555555555' }]);
    const ops: IMailOp[] = [drop, { g: 'a@s.kr', m: 'b@s.kr', op: 'add' }];
    expect(normalizeOps(ops).map((o) => o.op)).toEqual(['add', 'drop']);
    expect(chunkIndexes(ops)).toEqual([[1, 0]]);
    expect(undoOps({ ops: [drop], results: [{ i: 0, r: 'ok' }] })).toEqual([]);
  });
  it('v6부터만, runbook에 동기화·id 확인과 Do-Drop', () => {
    expect(canDrop({ runbookVersion: 5 })).toBe(false);
    expect(canDrop({ runbookVersion: 6 })).toBe(true);
    const ps = runbookScript();
    expect(runbookVersionOf(ps)).toBe(6);
    expect(ps).toContain("return 'synced group'");
    expect(ps).toContain("return 'different group'");
    expect(ps).toContain('function Do-Drop');
    expect(ps.indexOf('foreach ($i in $deletes)')).toBeLessThan(ps.indexOf('foreach ($i in $drops)'));
    // eslint-disable-next-line no-control-regex
    expect(/[^\x00-\x7f]/.test(ps)).toBe(false);
    expect(friendlyExo('synced group')).toContain('동기화');
    expect(friendlyExo('different group')).toContain('다시 골라');
  });
});
