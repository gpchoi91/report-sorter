import * as fs from 'fs';
import * as path from 'path';
import { checkPassword } from './classPassword';
import { DEFAULT_CONFIG, IAppSettings, featureState, isM365Manager, m365Managers } from './config';
import { roleRows } from './roles';
import { FEATURE_TABS } from './guides';
import { YEAR_STEPS } from './yearChecklist';
import { secureCenterFolder } from './centerFolder';
import {
  CENTER_KEEP,
  CENTER_LOCK_MS,
  CENTER_MAX_TARGETS,
  ICContext,
  ICDeps,
  ICGroup,
  ICHistory,
  ICRun,
  ICTasks,
  ICUser,
  addTargets,
  adminRolesOnly,
  applyCenterPlan,
  buildCenterPlan,
  canRollback,
  centerError,
  contactBody,
  createCenterGroup,
  createCenterUsers,
  doRows,
  emptyTasks,
  exchangeMemberScript,
  groupBlockReason,
  isMailOnlyGroup,
  licenseGroupsFor,
  mailAfterOps,
  mailAfterScript,
  licenseSource,
  newGroupProblems,
  deleteGroupCheck,
  deleteCenterGroup,
  delGroupKind,
  dropGroupOp,
  newGroupScript,
  newUserBody,
  newUserDisplay,
  newUserProblems,
  othersRunning,
  planScripts,
  rollbackCenterRun,
  runsOf,
  samePlanShape,
  searchCenterUsers,
  matchPasted,
  loadRoleHolders,
  groupLicWarn,
  hasAccountName,
  historyTamper,
  isAlreadyExists,
  psq,
  pwLostRows,
  UNVERIFIED_CREATE,
  CENTER_MAX_DELETE,
  skuMismatch,
  summaryOf,
  taskErrors,
  tempPassword,
  trimRuns,
  upsertRun,
  mergeRun
} from './m365Center';

const COMPONENTS = path.join(__dirname, '../../../../src/webparts/reportSorter/components');

const SKU_A = 'sku-a';
const SKU_B = 'sku-b';
const skus = [
  { skuId: SKU_A, skuPartNumber: 'STANDARDWOFFPACK_FACULTY', enabled: 10, consumed: 8 },
  { skuId: SKU_B, skuPartNumber: 'M365EDU_A3_FACULTY', enabled: 5, consumed: 5 }
];
const u = (id: string, extra: Partial<ICUser> = {}): ICUser => ({
  id,
  displayName: `이름${id}`,
  userPrincipalName: `${id}@school.kr`,
  accountEnabled: true,
  usageLocation: 'KR',
  assignedLicenses: [],
  licenseAssignmentStates: [],
  businessPhones: [],
  ...extra
});
const g = (id: string, extra: Partial<ICGroup> = {}): ICGroup => ({ id, displayName: `그룹${id}`, securityEnabled: true, mailEnabled: false, groupTypes: [], ...extra });
const groups: { [id: string]: ICGroup } = {
  g1: g('g1'),
  g2: g('g2', { groupTypes: ['Unified'], mailEnabled: true, securityEnabled: false, resourceProvisioningOptions: ['Team'] }),
  dl: g('dl', { mailEnabled: true, securityEnabled: false, mail: 'dl@school.kr' }),
  dyn: g('dyn', { groupTypes: ['DynamicMembership'], membershipRule: 'x' }),
  role: g('role', { isAssignableToRole: true })
};
const ctx = (extra: Partial<ICContext> = {}): ICContext => ({ me: { id: 'me' }, groups, members: {}, owners: {}, skus, roles: {}, ...extra });
const tasks = (extra: Partial<ICTasks>): ICTasks => ({ ...emptyTasks(), ...extra });
const stepsOf = (plan: ReturnType<typeof buildCenterPlan>, id: string): { kind: string; state: string; note?: string; warn?: string; ref?: string }[] =>
  plan.rows.find((r) => r.user.id === id)!.steps;

// ---------------------------------------------------------------- 할 일 검사

describe('할 일 검사', () => {
  it('할 일이 없으면 막는다', () => {
    expect(taskErrors(emptyTasks(), { groups, skus })).toEqual(['할 일을 하나 이상 골라 주세요.']);
  });
  it('같은 그룹 넣기·빼기, 같은 라이선스 주기·회수를 막는다', () => {
    const e = taskErrors(tasks({ groupAdd: ['g1'], groupRemove: ['g1'], licAdd: [SKU_A], licRemove: [SKU_A] }), { groups, skus });
    expect(e.join()).toContain('그룹g1');
    expect(e.join()).toContain('라이선스');
  });
  it('삭제는 다른 할 일과 함께 못 한다', () => {
    expect(taskErrors(tasks({ del: true, groupAdd: ['g1'] }), { groups, skus }).join()).toContain('계정 삭제는 다른 할 일과');
    expect(taskErrors(tasks({ del: true }), { groups, skus })).toEqual([]);
  });
  it('연락처 글자 수·전화 모양, 같은 비밀번호 규칙', () => {
    expect(taskErrors(tasks({ contact: { department: 'x'.repeat(65) } }), { groups, skus }).join()).toContain('64자');
    expect(taskErrors(tasks({ contact: { mobilePhone: '공일공' } }), { groups, skus }).join()).toContain('숫자');
    expect(taskErrors(tasks({ contact: { businessPhones: '032-123-4567' } }), { groups, skus })).toEqual([]);
    expect(taskErrors(tasks({ password: { mode: 'same', same: 'abc', force: true } }), { groups, skus }).join()).toContain('8자');
    expect(taskErrors(tasks({ password: { mode: 'random', force: true } }), { groups, skus })).toEqual([]);
  });
  it('관리자 지우기(null)도 할 일이다', () => {
    expect(taskErrors(tasks({ manager: null }), { groups, skus })).toEqual([]);
  });
});

// ---------------------------------------------------------------- 미리 보기

describe('미리 보기: 그룹', () => {
  it('이미 회원은 그대로, 아니면 넣기. 팀 그룹은 경고', () => {
    const p = buildCenterPlan([u('a'), u('b')], tasks({ groupAdd: ['g1', 'g2'] }), ctx({ members: { g1: ['a'], g2: [] } }));
    expect(stepsOf(p, 'a').map((s) => `${s.ref}:${s.state}`)).toEqual(['g1:same', 'g2:do']);
    expect(stepsOf(p, 'b')[1].warn).toContain('Teams');
  });
  it('동적·역할·메일 그룹은 막고 메일 그룹은 PowerShell 명령을 만든다', () => {
    const t = tasks({ groupAdd: ['dyn', 'role', 'dl'] });
    const p = buildCenterPlan([u('a')], t, ctx({ members: {} }));
    expect(stepsOf(p, 'a').map((s) => s.state)).toEqual(['blocked', 'blocked', 'blocked']);
    expect(stepsOf(p, 'a')[1].note).toContain('관리자 역할');
    expect(p.warnings.join()).toContain('메일 그룹');
    const sc = planScripts(p, t, groups);
    expect(sc).toHaveLength(1);
    expect(sc[0]).toContain("Add-DistributionGroupMember -Identity 'dl@school.kr' -Member 'a@school.kr'");
  });
  it('빼기: 회원이 아니면 그대로, 소유자면 경고', () => {
    const p = buildCenterPlan([u('a'), u('b')], tasks({ groupRemove: ['g1'] }), ctx({ members: { g1: ['a'] }, owners: { g1: ['a'] } }));
    expect(stepsOf(p, 'a')[0].state).toBe('do');
    expect(stepsOf(p, 'a')[0].warn).toContain('소유자');
    expect(stepsOf(p, 'b')[0].state).toBe('same');
  });
  it('그룹 판정', () => {
    expect(groupBlockReason(undefined)).toContain('찾지 못');
    expect(groupBlockReason(groups.g1)).toBeUndefined();
    expect(groupBlockReason(groups.g2)).toBeUndefined();
    expect(isMailOnlyGroup(groups.dl)).toBe(true);
    expect(isMailOnlyGroup(g('ms', { mailEnabled: true, securityEnabled: true }))).toBe(true);
    expect(isMailOnlyGroup(groups.g2)).toBe(false);
    expect(isMailOnlyGroup(groups.dyn)).toBe(false);
  });
  it('PowerShell 명령은 작은따옴표를 이스케이프한다', () => {
    const s = exchangeMemberScript(g('x', { displayName: "O'Neil 그룹" }), ["o'n@school.kr"], false);
    expect(s).toContain("-Identity 'O''Neil 그룹' -Member 'o''n@school.kr' -BypassSecurityGroupManagerCheck -Confirm:$false");
    expect(s.split('\n')[0]).toBe('Connect-ExchangeOnline');
  });
});

describe('미리 보기: 라이선스', () => {
  it('남은 수만큼만 주고 나머지는 막는다', () => {
    const p = buildCenterPlan([u('a'), u('b'), u('c')], tasks({ licAdd: [SKU_A] }), ctx());
    expect(p.rows.map((r) => r.steps.find((s) => s.kind === 'licAdd')!.state)).toEqual(['do', 'do', 'blocked']);
  });
  it('이미 있으면 그대로(남은 수 쓰지 않음)', () => {
    const has = { assignedLicenses: [{ skuId: SKU_A }] };
    const p = buildCenterPlan([u('a', has), u('b'), u('c')], tasks({ licAdd: [SKU_A] }), ctx());
    expect(p.rows.map((r) => r.steps[0].state)).toEqual(['same', 'do', 'do']);
  });
  it('사용 위치가 없으면 먼저 넣는다(맨 앞)', () => {
    const p = buildCenterPlan([u('a', { usageLocation: null })], tasks({ licAdd: [SKU_A] }), ctx());
    expect(stepsOf(p, 'a').map((s) => s.kind)).toEqual(['usage', 'licAdd']);
  });
  it('사용 위치가 없어도 라이선스를 못 주면(모자람) 넣지 않는다', () => {
    const p = buildCenterPlan([u('a', { usageLocation: null })], tasks({ licAdd: [SKU_B] }), ctx());
    expect(stepsOf(p, 'a').map((s) => s.kind)).toEqual(['licAdd']);
  });
  it('그룹으로만 받은 라이선스는 회수 못 함, 직접+그룹이면 회수하되 경고', () => {
    const viaGroup = { assignedLicenses: [{ skuId: SKU_A }], licenseAssignmentStates: [{ skuId: SKU_A, assignedByGroup: 'g1' }] };
    const both = { assignedLicenses: [{ skuId: SKU_A, disabledPlans: ['p1'] }], licenseAssignmentStates: [{ skuId: SKU_A, assignedByGroup: 'g1' }, { skuId: SKU_A, assignedByGroup: null }] };
    const p = buildCenterPlan([u('a', viaGroup), u('b', both), u('c')], tasks({ licRemove: [SKU_A] }), ctx());
    expect(stepsOf(p, 'a')[0].state).toBe('blocked');
    expect(stepsOf(p, 'a')[0].note).toContain('그룹g1');
    expect(stepsOf(p, 'b')[0].state).toBe('do');
    expect(stepsOf(p, 'b')[0].warn).toContain('그룹으로도');
    expect((p.rows[1].steps[0] as { disabledPlans?: string[] }).disabledPlans).toEqual(['p1']);
    expect(stepsOf(p, 'c')[0].state).toBe('same');
  });
  it('licenseAssignmentStates를 못 읽었으면 직접 받은 것으로 본다', () => {
    expect(licenseSource(u('a', { assignedLicenses: [{ skuId: SKU_A }], licenseAssignmentStates: undefined }), SKU_A)).toEqual({ has: true, direct: true, groups: [] });
  });
  it('내 계정·관리자 역할 계정의 라이선스는 회수하지 않는다. 게스트에겐 주지 않는다', () => {
    const lic = { assignedLicenses: [{ skuId: SKU_A }] };
    const p = buildCenterPlan([u('me', lic), u('adm', lic)], tasks({ licRemove: [SKU_A] }), ctx({ roles: { adm: ['전역 관리자'] } }));
    expect(p.rows.map((r) => r.steps[0].state)).toEqual(['blocked', 'blocked']);
    const q = buildCenterPlan([u('x', { userType: 'Guest', userPrincipalName: 'x_gmail.com#EXT#@school.kr' })], tasks({ licAdd: [SKU_A] }), ctx());
    expect(q.rows[0].steps[0].state).toBe('blocked');
  });
  it('학교에 없는 라이선스', () => {
    const p = buildCenterPlan([u('a')], tasks({ licAdd: ['zzz'] }), ctx());
    expect(p.rows[0].steps[0].note).toContain('없습니다');
  });
});

describe('미리 보기: 연락처·관리자·로그인·비밀번호·삭제', () => {
  it('연락처: 같은 값은 빼고 바뀌는 칸만, 빈 값은 지우기', () => {
    const p = buildCenterPlan([u('a', { department: '교무부', jobTitle: '교사' })], tasks({ contact: { department: '교무부', jobTitle: '', officeLocation: '본관 2층' } }), ctx());
    const s = p.rows[0].steps[0] as { state: string; contactAfter?: object; contactBefore?: object; after?: string };
    expect(s.state).toBe('do');
    expect(s.contactAfter).toEqual({ jobTitle: '', officeLocation: '본관 2층' });
    expect(s.contactBefore).toEqual({ jobTitle: '교사', officeLocation: '' });
    expect(s.after).toContain('(지움)');
    const same = buildCenterPlan([u('a', { department: '교무부' })], tasks({ contact: { department: '교무부' } }), ctx());
    expect(same.rows[0].steps[0].state).toBe('same');
  });
  it('동기화 계정은 연락처·관리자·비밀번호·로그인을 막고 그룹·라이선스는 한다', () => {
    const p = buildCenterPlan(
      [u('s', { onPremisesSyncEnabled: true })],
      tasks({ groupAdd: ['g1'], licAdd: [SKU_A], contact: { department: 'x' }, manager: null, signIn: 'block', password: { mode: 'random', force: true } }),
      ctx({ managers: { s: { id: 'm', name: '상사' } } })
    );
    const st: { [k: string]: string } = {};
    p.rows[0].steps.forEach((x) => (st[x.kind] = x.state));
    expect(st).toEqual({ licAdd: 'do', groupAdd: 'do', contact: 'blocked', manager: 'blocked', signIn: 'blocked', password: 'blocked' });
    expect(p.rows[0].tags).toContain('학교 서버 동기화');
  });
  it('관리자: 지금과 같으면 그대로, 자기 자신은 막음, 지금 값을 모르면 하되 되돌리기 정보 없음', () => {
    const want = { id: 'm1', name: '김부장' };
    const p = buildCenterPlan([u('a'), u('b'), u('m1')], tasks({ manager: want }), ctx({ managers: { a: want, b: null, m1: null } }));
    expect(p.rows.map((r) => r.steps[0].state)).toEqual(['same', 'do', 'blocked']);
    expect((p.rows[1].steps[0] as { managerBefore?: unknown }).managerBefore).toBeNull();
    const q = buildCenterPlan([u('a')], tasks({ manager: null }), ctx({ managers: undefined }));
    expect(q.rows[0].steps[0].state).toBe('do');
    expect((q.rows[0].steps[0] as { managerBefore?: unknown }).managerBefore).toBeUndefined();
  });
  it('로그인 막기: 나·관리자 역할은 막음, 이미 막힘은 그대로, 풀기는 나도 됨', () => {
    const p = buildCenterPlan([u('me'), u('adm'), u('off', { accountEnabled: false }), u('a')], tasks({ signIn: 'block', revoke: true }), ctx({ roles: { adm: ['사용자 관리자'] } }));
    expect(p.rows.map((r) => r.steps[0].state)).toEqual(['blocked', 'blocked', 'same', 'do']);
    expect(p.warnings.join()).toContain('로그아웃');
    const q = buildCenterPlan([u('off', { accountEnabled: false }), u('a')], tasks({ signIn: 'allow' }), ctx());
    expect(q.rows.map((r) => r.steps[0].state)).toEqual(['do', 'same']);
  });
  it('비밀번호: 나·관리자·동기화·게스트 막음, 계정 이름 든 같은 비밀번호 막음', () => {
    const p = buildCenterPlan(
      [u('me'), u('adm'), u('syn', { onPremisesSyncEnabled: true }), u('gst', { userType: 'Guest' }), u('kim'), u('lee')],
      tasks({ password: { mode: 'same', same: 'Hello-kim-123', force: true } }),
      ctx({ roles: { adm: ['전역 관리자'] } })
    );
    expect(p.rows.map((r) => r.steps[0].state)).toEqual(['blocked', 'blocked', 'blocked', 'blocked', 'blocked', 'do']);
    expect(p.warnings.join()).toContain('되돌릴 수 없');
  });
  it('삭제: 혼자만, 나·관리자·동기화 막음', () => {
    const p = buildCenterPlan([u('me'), u('adm'), u('syn', { onPremisesSyncEnabled: true }), u('a')], tasks({ del: true }), ctx({ roles: { adm: ['전역 관리자'] } }));
    expect(p.rows.map((r) => `${r.steps.length}:${r.steps[0].state}`)).toEqual(['1:blocked', '1:blocked', '1:blocked', '1:do']);
  });
  it('관리자 역할을 아직 모르면 위험한 일에 경고를 붙인다', () => {
    const p = buildCenterPlan([u('a')], tasks({ del: true }), ctx({ roles: undefined }));
    expect(p.warnings.join()).toContain('관리자 역할');
    const q = buildCenterPlan([u('a')], tasks({ groupAdd: ['g1'] }), ctx({ roles: undefined, members: {} }));
    expect(q.warnings).toEqual([]);
  });
  it('대상 수 상한', () => {
    const many = Array.from({ length: CENTER_MAX_TARGETS + 1 }, (_, i) => u(`u${i}`));
    expect(buildCenterPlan(many, tasks({ signIn: 'block' }), ctx()).errors.join()).toContain(`${CENTER_MAX_TARGETS}명`);
  });
  it('doRows·samePlanShape(빼 둔 사람 제외)', () => {
    const t = tasks({ groupAdd: ['g1'] });
    const a = buildCenterPlan([u('a'), u('b')], t, ctx({ members: { g1: ['a'] } }));
    expect(doRows(a).map((r) => r.user.id)).toEqual(['b']);
    const b = buildCenterPlan([u('a'), u('b')], t, ctx({ members: { g1: [] } }));
    expect(samePlanShape(a, b)).toBe(false);
    expect(samePlanShape(a, b, { a: true })).toBe(true);
  });
  it('요약 글', () => {
    expect(summaryOf(tasks({ groupAdd: ['g1'], licAdd: [SKU_A], signIn: 'block', manager: null }), groups, skus)).toBe('그룹 넣기(그룹g1) · 라이선스 주기(Office 365 A1 (교직원)) · 관리자 지우기 · 로그인 막기');
    expect(summaryOf(tasks({ del: true }), groups, skus)).toBe('계정 삭제');
  });
});

describe('연락처 본문', () => {
  it('빈 값은 null(전화는 빈 목록), 전화 여러 개면 첫 번호가 같을 때 나머지를 지킨다', () => {
    expect(contactBody({ department: '', businessPhones: '' })).toEqual({ department: null, businessPhones: [] });
    expect(contactBody({ businessPhones: '111' }, ['111', '222'])).toEqual({ businessPhones: ['111', '222'] });
    expect(contactBody({ businessPhones: '333' }, ['111', '222'])).toEqual({ businessPhones: ['333'] });
  });
});

// ---------------------------------------------------------------- 실행

interface ICallLog {
  m: string;
  p: string;
  b?: unknown;
}
function fakeDeps(opts: { test?: boolean; fail?: (m: string, p: string, b?: unknown) => unknown; get?: (p: string) => unknown; hist?: ICHistory; now?: Date } = {}): ICDeps & { log: ICallLog[]; saved: ICHistory[] } {
  const log: ICallLog[] = [];
  const saved: ICHistory[] = [];
  let hist: ICHistory | undefined = opts.hist;
  const d = {
    log,
    saved,
    me: { id: 'me', name: '관리자', mail: 'me@school.kr' },
    test: !!opts.test,
    now: () => opts.now || new Date('2026-12-11T01:00:00Z'),
    sleep: async () => undefined,
    loadHistory: async () => (hist ? JSON.parse(JSON.stringify(hist)) : undefined),
    saveHistory: async (h: ICHistory) => {
      hist = JSON.parse(JSON.stringify(h));
      saved.push(hist!);
    },
    call: async <T,>(m: string, p: string, b?: unknown): Promise<T> => {
      log.push({ m, p, b });
      if (opts.fail) {
        const e = opts.fail(m, p, b);
        if (e) throw e;
      }
      if (m === 'GET') return (opts.get ? opts.get(p) : {}) as T;
      if (m === 'POST' && p === '/users') return { id: 'new-' + String((b as { userPrincipalName: string }).userPrincipalName) } as unknown as T;
      if (m === 'POST' && p === '/groups') return { id: 'grp-new' } as unknown as T;
      return undefined as unknown as T;
    }
  };
  return d;
}
const err = (status: number, message: string = ''): Error & { status: number } => Object.assign(new Error(message), { status });

describe('실행', () => {
  const t = tasks({ groupAdd: ['g1'], licAdd: [SKU_A], contact: { department: '연구부' }, signIn: 'block', password: { mode: 'random', force: true } });
  const plan = (): ReturnType<typeof buildCenterPlan> => buildCenterPlan([u('a', { usageLocation: null }), u('b')], t, ctx({ members: { g1: [] } }));

  it('기록(바꾸기 전 값)을 먼저 남기고, 순서대로 하고, 비밀번호는 기록에 없다', async () => {
    const d = fakeDeps();
    const r = await applyCenterPlan(d, plan(), t, { summary: 's' });
    expect(d.saved[0].runs[0].status).toBe('running');
    expect(d.log[0].p).toBe('/users/a');
    expect(d.log[0].b).toEqual({ usageLocation: 'KR' });
    const forA = d.log.filter((x) => x.p.indexOf('/users/a') === 0 || x.p.indexOf('/groups/g1') === 0).map((x) => `${x.m} ${x.p}`);
    expect(forA[1]).toBe('POST /users/a/assignLicense');
    expect(r.failed).toBe(0);
    expect(r.passwords).toHaveLength(2);
    r.passwords.forEach((p) => expect(checkPassword(p.password, p.upn)).toBeUndefined());
    const json = JSON.stringify(d.saved[d.saved.length - 1]);
    r.passwords.forEach((p) => expect(json).not.toContain(p.password));
    expect(d.log.some((x) => x.p === '/users/a/revokeSignInSessions')).toBe(false);
    expect(r.run.status).toBe('done');
  });
  it('로그인 막을 때 로그아웃도 고르면 세션을 끊고, 실패해도 막기는 성공', async () => {
    const tt = tasks({ signIn: 'block', revoke: true });
    const d = fakeDeps({ fail: (m, p) => (p.indexOf('revokeSignInSessions') > 0 ? err(500) : undefined) });
    const r = await applyCenterPlan(d, buildCenterPlan([u('a')], tt, ctx()), tt, { summary: 's' });
    expect(r.ok).toBe(1);
    expect(r.run.rows[0].steps[0].error).toContain('로그아웃');
  });
  it('테스트 주소에서는 아무것도 바꾸지 않는다', async () => {
    const d = fakeDeps({ test: true });
    const r = await applyCenterPlan(d, plan(), t, { summary: 's' });
    expect(d.log).toEqual([]);
    expect(r.simulated).toBeGreaterThan(0);
    expect(r.passwords).toEqual([]);
    expect(d.saved[d.saved.length - 1].runs[0].test).toBe(true);
  });
  it('기록을 못 남기면 아무것도 하지 않는다', async () => {
    const d = fakeDeps();
    d.saveHistory = async () => {
      throw err(403);
    };
    await expect(applyCenterPlan(d, plan(), t, { summary: 's' })).rejects.toThrow('아무것도 바꾸지 않았습니다');
    expect(d.log).toEqual([]);
  });
  it('다른 관리자가 30분 안에 시작한 작업이 있으면 막고, 30분 지나면 된다', async () => {
    const running: ICRun = { at: '2026-12-11T00:50:00Z', by: '다른', byMail: 'x@school.kr', kind: 'change', summary: '', status: 'running', rows: [] };
    const d = fakeDeps({ hist: { runs: [running] } });
    await expect(applyCenterPlan(d, plan(), t, { summary: 's' })).rejects.toThrow('30분 뒤');
    const d2 = fakeDeps({ hist: { runs: [running] }, now: new Date(Date.parse(running.at) + CENTER_LOCK_MS + 1000) });
    await expect(applyCenterPlan(d2, plan(), t, { summary: 's' })).resolves.toBeTruthy();
  });
  it('사용 위치를 못 넣으면 라이선스 주기는 건너뛰고 다른 일은 한다', async () => {
    const d = fakeDeps({ fail: (m, p, b) => (m === 'PATCH' && p === '/users/a' && b && (b as { usageLocation?: string }).usageLocation ? err(400, 'bad') : undefined) });
    const r = await applyCenterPlan(d, plan(), t, { summary: 's' });
    const a = r.run.rows.find((x) => x.userId === 'a')!;
    expect(a.steps.find((s) => s.kind === 'licAdd')!.error).toContain('사용 위치');
    expect(a.steps.find((s) => s.kind === 'groupAdd')!.result).toBe('ok');
    expect(d.log.some((x) => x.p === '/users/a/assignLicense')).toBe(false);
  });
  it('이미 회원(400 already exist)·없는 회원 빼기(404)는 성공으로 본다', async () => {
    const tt = tasks({ groupAdd: ['g1'], groupRemove: ['g2'] });
    const d = fakeDeps({ fail: (m, p) => (m === 'POST' && p.indexOf('/groups/g1') === 0 ? err(400, 'One or more added object references already exist') : m === 'DELETE' ? err(404) : undefined) });
    const r = await applyCenterPlan(d, buildCenterPlan([u('a')], tt, ctx({ members: { g1: [], g2: ['a'] } })), tt, { summary: 's' });
    expect(r.failed).toBe(0);
  });
  it('처음부터 권한 오류(403)가 3번 이어지면 나머지는 하지 않는다', async () => {
    const tt = tasks({ signIn: 'block' });
    const list = Array.from({ length: 8 }, (_, i) => u(`u${i}`));
    const d = fakeDeps({ fail: () => err(403) });
    const r = await applyCenterPlan(d, buildCenterPlan(list, tt, ctx()), tt, { summary: 's' });
    expect(r.stoppedForRights).toBe(true);
    expect(d.log.length).toBeLessThan(8);
    expect(r.run.status).toBe('failed');
    expect(r.run.rows[0].steps[0].error).toContain('권한');
  });
  it('막힌 일만 있으면 실행하지 않는다', async () => {
    const tt = tasks({ del: true });
    await expect(applyCenterPlan(fakeDeps(), buildCenterPlan([u('me')], tt, ctx()), tt, { summary: 's' })).rejects.toThrow('할 것이 없습니다');
  });
  it('빼 둔 사람(off)은 하지 않는다', async () => {
    const tt = tasks({ signIn: 'block' });
    const d = fakeDeps();
    const r = await applyCenterPlan(d, buildCenterPlan([u('a'), u('b')], tt, ctx()), tt, { summary: 's', off: { a: true } });
    expect(r.run.rows.map((x) => x.userId)).toEqual(['b']);
  });
  it('오류 문구', () => {
    expect(centerError(err(403), 'password')).toContain('비밀번호');
    expect(centerError(err(400, 'The specified password does not comply with password complexity requirements'), 'password')).toContain('비밀번호 규칙');
    expect(centerError(err(400, 'License assignment failed because service plans ... not enough licenses'), 'licAdd')).toContain('라이선스');
    expect(centerError(err(400, 'Another object with the same value for property userPrincipalName already exists.'))).toContain('이미 있');
    expect(centerError(err(404))).toContain('찾지 못');
  });
});

// ---------------------------------------------------------------- 되돌리기

describe('되돌리기', () => {
  const run = async (tt: ICTasks, list: ICUser[], c: ICContext, d = fakeDeps()): Promise<{ d: ReturnType<typeof fakeDeps>; at: string }> => {
    const r = await applyCenterPlan(d, buildCenterPlan(list, tt, c), tt, { summary: 's' });
    return { d, at: r.run.at };
  };
  it('넣은 그룹은 빼고 뺀 그룹은 넣고, 라이선스도 반대로(뺀 것은 disabledPlans 그대로)', async () => {
    const tt = tasks({ groupAdd: ['g1'], groupRemove: ['g2'], licAdd: [SKU_A], licRemove: [SKU_B] });
    const { d, at } = await run(tt, [u('a', { assignedLicenses: [{ skuId: SKU_B, disabledPlans: ['x'] }] })], ctx({ members: { g1: [], g2: ['a'] } }));
    d.log.length = 0;
    const r = await rollbackCenterRun(d, at);
    expect(r.failed).toBe(0);
    const calls = d.log.map((x) => `${x.m} ${x.p}`);
    expect(calls).toContain('DELETE /groups/g1/members/a/$ref');
    expect(calls).toContain('POST /groups/g2/members/$ref');
    expect(d.log.find((x) => x.p === '/users/a/assignLicense' && JSON.stringify(x.b).indexOf('"addLicenses":[{') >= 0)!.b).toEqual({ addLicenses: [{ skuId: SKU_B, disabledPlans: ['x'] }], removeLicenses: [] });
    expect(r.run.rolledBackAt).toBeTruthy();
    expect(canRollback(r.run)).toBe(false);
  });
  it('연락처: 지금 값이 바꾼 값일 때만 돌리고, 그사이 누가 바꾼 칸은 건너뛴다', async () => {
    const tt = tasks({ contact: { department: '연구부', jobTitle: '부장' } });
    const d = fakeDeps({ get: () => ({ id: 'a', department: '연구부', jobTitle: '교감', businessPhones: [] }) });
    const { at } = await run(tt, [u('a', { department: '교무부', jobTitle: '교사' })], ctx(), d);
    d.log.length = 0;
    const r = await rollbackCenterRun(d, at);
    const patch = d.log.find((x) => x.m === 'PATCH')!;
    expect(patch.b).toEqual({ department: '교무부' });
    expect(r.run.rows[0].steps[0].undoNote).toContain('직책');
  });
  it('연락처를 모두 누가 바꿔 두었으면 건너뜀 → 되돌림 표시를 하지 않아 다시 할 수 있다', async () => {
    const tt = tasks({ contact: { department: '연구부' } });
    const d = fakeDeps({ get: () => ({ id: 'a', department: '행정실', businessPhones: [] }) });
    const { at } = await run(tt, [u('a', { department: '교무부' })], ctx(), d);
    const r = await rollbackCenterRun(d, at);
    expect(r.skipped).toBe(1);
    expect(r.run.rolledBackAt).toBeUndefined();
  });
  it('관리자: 지금이 바꾼 값이면 예전으로(없었으면 지움)', async () => {
    const tt = tasks({ manager: { id: 'm2', name: '새' } });
    const d = fakeDeps({ get: (p) => (p.indexOf('/manager') > 0 ? { id: 'm2', displayName: '새' } : {}) });
    const { at } = await run(tt, [u('a')], ctx({ managers: { a: null } }), d);
    d.log.length = 0;
    await rollbackCenterRun(d, at);
    expect(d.log.map((x) => `${x.m} ${x.p}`)).toContain('DELETE /users/a/manager/$ref');
  });
  it('관리자: 바꾸기 전 값을 몰랐던 기록은 되돌리지 않는다', async () => {
    const tt = tasks({ manager: { id: 'm2', name: '새' } });
    const { d, at } = await run(tt, [u('a')], ctx({ managers: undefined }));
    const r = await rollbackCenterRun(d, at);
    expect(r.skipped).toBe(1);
  });
  it('로그인 막기를 풀고, 지운 계정은 되살린다', async () => {
    const tt = tasks({ signIn: 'block' });
    const d = fakeDeps({ get: () => ({ id: 'a', accountEnabled: false }) });
    const { at } = await run(tt, [u('a')], ctx(), d);
    d.log.length = 0;
    await rollbackCenterRun(d, at);
    expect(d.log.find((x) => x.m === 'PATCH')!.b).toEqual({ accountEnabled: true });
    const del = tasks({ del: true });
    const d2 = fakeDeps();
    const r2 = await run(del, [u('b')], ctx(), d2);
    d2.log.length = 0;
    await rollbackCenterRun(d2, r2.at);
    expect(d2.log.map((x) => `${x.m} ${x.p}`)).toEqual(['POST /directory/deletedItems/b/restore']);
  });
  it('비밀번호는 되돌리지 않는다(할 것 없음)', async () => {
    const tt = tasks({ password: { mode: 'random', force: true } });
    const { d, at } = await run(tt, [u('a')], ctx());
    d.log.length = 0;
    const r = await rollbackCenterRun(d, at);
    expect(d.log).toEqual([]);
    expect(r.run.rows[0].steps[0].undo).toBe('none');
    expect(canRollback({ ...r.run, rolledBackAt: undefined })).toBe(false);
  });
  it('시험 기록은 시험으로만 되돌린다', async () => {
    const tt = tasks({ signIn: 'block' });
    const d = fakeDeps({ test: true });
    const { at } = await run(tt, [u('a')], ctx(), d);
    const r = await rollbackCenterRun(d, at);
    expect(r.simulated).toBe(1);
    expect(d.log).toEqual([]);
  });
  it('이미 되돌린 기록·없는 기록', async () => {
    const tt = tasks({ signIn: 'block' });
    const d = fakeDeps({ get: () => ({ id: 'a', accountEnabled: false }) });
    const { at } = await run(tt, [u('a')], ctx(), d);
    await rollbackCenterRun(d, at);
    await expect(rollbackCenterRun(d, at)).rejects.toThrow('이미');
    await expect(rollbackCenterRun(d, 'nope')).rejects.toThrow('찾지 못');
  });
});

// ---------------------------------------------------------------- 만들기

describe('계정 만들기', () => {
  const users = [u('kim', { proxyAddresses: ['smtp:old@school.kr'] })];
  const base = { domain: 'school.kr', licenses: [SKU_A], groups: ['g1'], password: { mode: 'random' as const, force: true } };
  it('주소 모양·겹침·학번 주소 허용·라이선스 수를 검사한다', () => {
    const p = newUserProblems(
      [
        { name: '가', local: 'kim' },
        { name: '나', local: 'old' },
        { name: '', local: '-bad' },
        { name: '라', local: 'new1' },
        { name: '마', local: 'new1' },
        { name: '바', local: '26_10101' }
      ],
      base,
      users,
      skus
    );
    expect(p[0].join()).toContain('이미 있는');
    expect(p[1].join()).toContain('이미 있는');
    expect(p[2].join()).toContain('이름');
    expect(p[2].join()).toContain('영문');
    expect(p[3]).toBeUndefined();
    expect(p[4].join()).toContain('4번째 줄');
    expect(p[5]).toBeUndefined(); // 1.97.3: 학번 주소도 여기서 만든다
    expect(p.all.join()).toContain('2개만 남아');
  });
  it('1.93.0 성·이름·사무실·사무실 전화, 표시 이름을 비우면 성+이름', () => {
    const b = newUserBody({ name: '', surname: '홍', givenName: '길동', local: 'gd', officeLocation: '교무실', businessPhones: '123', jobTitle: '교사' }, base, 'Pw1!aaaa');
    expect(b).toMatchObject({ displayName: '홍길동', surname: '홍', givenName: '길동', officeLocation: '교무실', businessPhones: ['123'], jobTitle: '교사' });
    const p = newUserProblems([{ name: '', local: 'gd2' }], { ...base, licenses: [] }, [], []);
    expect(p[0].join()).toContain('표시 이름');
  });
  it('요청 본문', () => {
    const b = newUserBody({ name: ' 홍길동 ', local: 'Gildong', department: '교무부' }, base, 'Pw1!aaaa');
    expect(b).toEqual({
      accountEnabled: true,
      displayName: '홍길동',
      mailNickname: 'gildong',
      userPrincipalName: 'gildong@school.kr',
      usageLocation: 'KR',
      country: '대한민국',
      passwordProfile: { password: 'Pw1!aaaa', forceChangePasswordNextSignIn: true },
      department: '교무부'
    });
  });
  it('만들고 라이선스·그룹·관리자를 붙인다. 비밀번호는 결과에만', async () => {
    const d = fakeDeps();
    const r = await createCenterUsers(d, [{ name: '홍', local: 'hong' }], { ...base, manager: { id: 'm', name: '부장' } }, { groups, skus });
    expect(d.log.map((x) => `${x.m} ${x.p}`)).toEqual([
      'POST /users',
      'POST /users/new-hong%40school.kr/assignLicense',
      'POST /groups/g1/members/$ref',
      'PUT /users/new-hong%40school.kr/manager/$ref'
    ]);
    expect(r.passwords).toHaveLength(1);
    expect(JSON.stringify(d.saved)).not.toContain(r.passwords[0].password);
    expect(r.run.kind).toBe('createUser');
  });
  it('응답이 끊겼어도 방금 만들어진 계정이면 이어 간다, 오래된 같은 주소면 실패', async () => {
    const d = fakeDeps({
      fail: (m, p) => (m === 'POST' && p === '/users' ? err(0, 'network') : undefined),
      get: () => ({ id: 'found', createdDateTime: '2026-12-11T01:00:30Z' })
    });
    const r = await createCenterUsers(d, [{ name: '홍', local: 'hong' }], { ...base, licenses: [], groups: [] }, { groups, skus });
    expect(r.run.rows[0].userId).toBe('found');
    expect(r.passwords).toHaveLength(1);
    const d2 = fakeDeps({ fail: (m, p) => (m === 'POST' && p === '/users' ? err(0, 'network') : undefined), get: () => ({ id: 'old', createdDateTime: '2020-01-01T00:00:00Z' }) });
    const r2 = await createCenterUsers(d2, [{ name: '홍', local: 'hong' }], { ...base, licenses: [], groups: [] }, { groups, skus });
    expect(r2.run.rows[0].steps[0].result).toBe('fail');
    expect(r2.passwords).toEqual([]);
  });
  it('만들기 실패면 뒤 단계는 하지 않는다', async () => {
    const d = fakeDeps({ fail: (m, p) => (m === 'POST' && p === '/users' ? err(400, 'userPrincipalName already exists') : undefined) });
    const r = await createCenterUsers(d, [{ name: '홍', local: 'hong' }], base, { groups, skus });
    // '이미 있음'이면 방금 만든 것인지 읽어 보기만 한다(E-9)
    expect(d.log.filter((x) => x.m !== 'GET')).toHaveLength(1);
    expect(r.run.rows[0].steps.slice(1).every((s) => s.result === 'fail')).toBe(true);
    expect(r.run.status).toBe('failed');
  });
  it('되돌리기는 지우기를 골랐을 때만 만든 계정을 지운다', async () => {
    const d = fakeDeps();
    const r = await createCenterUsers(d, [{ name: '홍', local: 'hong' }], base, { groups, skus });
    d.log.length = 0;
    await expect(rollbackCenterRun(d, r.run.at, { deleteCreated: false })).rejects.toThrow('만든 것 지우기');
    expect(d.log.filter((x) => x.m !== 'GET')).toEqual([]);
  });
  it('되돌리기에서 지우기를 고르면 계정만 지운다', async () => {
    const d = fakeDeps();
    const r = await createCenterUsers(d, [{ name: '홍', local: 'hong' }], base, { groups, skus });
    d.log.length = 0;
    await rollbackCenterRun(d, r.run.at, { deleteCreated: true });
    expect(d.log.map((x) => `${x.m} ${x.p}`)).toEqual(['DELETE /users/new-hong%40school.kr']);
  });
  it('테스트 주소에서는 만들지 않는다', async () => {
    const d = fakeDeps({ test: true });
    const r = await createCenterUsers(d, [{ name: '홍', local: 'hong' }], base, { groups, skus });
    expect(d.log).toEqual([]);
    // 시험에서는 비밀번호를 만들지 않는다(진짜 계정이 없음)
    expect(r.passwords).toEqual([]);
    expect(r.simulated).toBe(3);
  });
});

describe('그룹 만들기', () => {
  it('이름·메일 겹침, 메일 모양', () => {
    expect(newGroupProblems({ kind: 'security', name: '그룹g1', alias: '' }, Object.values(groups), [])).toHaveLength(1);
    expect(newGroupProblems({ kind: 'm365', name: '새', alias: 'dl' }, Object.values(groups), []).join()).toContain('이미 쓰는');
    expect(newGroupProblems({ kind: 'm365', name: '새', alias: 'a' }, [], [u('a')]).join()).toContain('이미 쓰는');
    expect(newGroupProblems({ kind: 'm365', name: '새', alias: '' }, [], []).join()).toContain('메일 주소');
    expect(newGroupProblems({ kind: 'security', name: '새', alias: '' }, [], [])).toEqual([]);
  });
  it('M365 그룹: 비공개·소유자 나, 회원은 따로 넣는다', async () => {
    const d = fakeDeps();
    const r = await createCenterGroup(d, { kind: 'm365', name: '1학년 담임', alias: 'grade1', privateGroup: true }, [{ id: 'a', name: 'A', upn: 'a@school.kr' }]);
    expect(d.log[0].b).toEqual({
      displayName: '1학년 담임',
      mailNickname: 'grade1',
      mailEnabled: true,
      securityEnabled: false,
      groupTypes: ['Unified'],
      visibility: 'Private',
      'owners@odata.bind': ['https://graph.microsoft.com/v1.0/users/me']
    });
    expect(`${d.log[1].m} ${d.log[1].p}`).toBe('POST /groups/grp-new/members/$ref');
    expect(r.groupId).toBe('grp-new');
    d.log.length = 0;
    await rollbackCenterRun(d, r.run.at, { deleteCreated: true });
    expect(d.log.map((x) => `${x.m} ${x.p}`)).toEqual(['DELETE /groups/grp-new']);
  });
  it('보안 그룹 본문, 메일 그룹은 앱에서 만들지 않는다', async () => {
    const d = fakeDeps();
    await createCenterGroup(d, { kind: 'security', name: '프린터', alias: '' }, []);
    expect((d.log[0].b as { securityEnabled: boolean; mailEnabled: boolean }).mailEnabled).toBe(false);
    await expect(createCenterGroup(fakeDeps(), { kind: 'distribution', name: 'x', alias: 'x' }, [])).rejects.toThrow('PowerShell');
    expect(newGroupScript({ kind: 'mailSecurity', name: "교사's", alias: 'Teach' }, ['a@x.kr'], 'me@x.kr')).toContain("New-DistributionGroup -Name '교사''s' -Alias 'teach' -Type Security -ManagedBy 'me@x.kr' -Members 'a@x.kr'");
  });
});

// ---------------------------------------------------------------- 기록·도우미

describe('기록·도우미', () => {
  const r = (at: string, extra: Partial<ICRun> = {}): ICRun => ({ at, by: 'a', byMail: 'a@x', kind: 'change', summary: '', status: 'done', rows: [], ...extra });
  it('실제 20개·시험 5개까지, 진행 중은 남긴다', () => {
    const list = Array.from({ length: 30 }, (_, i) => r(`2026-01-${String(i + 1).padStart(2, '0')}`)).concat(Array.from({ length: 8 }, (_, i) => r(`2025-02-0${i + 1}`, { test: true })));
    const recent = new Date(Date.now() - 60 * 1000).toISOString();
    const out = trimRuns(list.concat([r(recent, { status: 'running' }), r('2020-01-01', { status: 'running' })]));
    expect(out.filter((x) => !x.test && x.status !== 'running')).toHaveLength(CENTER_KEEP);
    expect(out.filter((x) => x.test)).toHaveLength(5);
    expect(out.filter((x) => x.status === 'running').map((x) => x.at)).toEqual([recent]);
    expect(upsertRun(out, r('2026-01-30', { summary: 'new' })).filter((x) => x.at === '2026-01-30')).toHaveLength(1);
  });
  it('깨진 기록은 빈 목록', () => {
    expect(runsOf(undefined)).toEqual([]);
    expect(runsOf({ runs: [null as unknown as ICRun, { at: 'x' } as ICRun] })).toEqual([]);
  });
  it('내가 시작한 진행 중 기록은 막지 않는다', () => {
    const now = Date.parse('2026-12-11T01:00:00Z');
    expect(othersRunning([r('2026-12-11T00:59:00Z', { status: 'running', byMail: 'ME@x' })], 'me@x', now)).toBeUndefined();
    expect(othersRunning([r('2026-12-11T00:59:00Z', { status: 'running' })], 'me@x', now)).toBeTruthy();
  });
  it('찾기·넣기', () => {
    const list = [u('a', { displayName: '김 민수', department: '교무부' }), u('b', { displayName: '민지' })];
    expect(searchCenterUsers(list, '김민').map((x) => x.id)).toEqual(['a']);
    expect(searchCenterUsers(list, '민').map((x) => x.id)).toEqual(['b', 'a']);
    expect(searchCenterUsers(list, '교무').map((x) => x.id)).toEqual(['a']);
    const r1 = addTargets([list[0]], list);
    expect(r1.added).toBe(1);
    expect(r1.list).toHaveLength(2);
  });
  it('읽기 전용 역할은 보호 대상에서 뺀다', () => {
    expect(adminRolesOnly({ a: ['디렉터리 읽기 권한자'], b: ['전역 관리자', '디렉터리 읽기 권한자'] })).toEqual({ b: ['전역 관리자'] });
  });
  it('임시 비밀번호는 늘 학교 규칙에 맞고 헷갈리는 글자가 없다', () => {
    for (let i = 0; i < 300; i++) {
      const p = tempPassword();
      expect(checkPassword(p)).toBeUndefined();
      expect(p).not.toMatch(/[0O1lI]/);
      expect(p).toMatch(/^[A-Za-z0-9].*[A-Za-z0-9]$/);
    }
  });
});

// ---------------------------------------------------------------- 기능·담당자·체크리스트

describe('기능 설정', () => {
  it('관리센터는 기본 관리자·담당자만이고 모두 사용으로 저장돼 있어도 관리자·담당자만', () => {
    expect(featureState({}, 'm365').mode).toBe('managers');
    expect(featureState({ features: { m365: { mode: 'all' } } }, 'm365').mode).toBe('managers');
    expect(featureState({ features: { m365: { mode: 'admin', hide: true } } }, 'm365')).toEqual({ mode: 'admin', hide: true });
  });
  it('담당자는 이메일로만', () => {
    const s: IAppSettings = { m365: { managers: [{ name: '김', email: 'Kim@School.kr' }, { name: '이름만' }] } };
    expect(isM365Manager(s, 'kim@school.kr')).toBe(true);
    expect(isM365Manager(s, '이름만')).toBe(false);
    expect(isM365Manager({}, 'kim@school.kr')).toBe(false);
    expect(m365Managers({ m365: { managers: 'x' as unknown as [] } })).toEqual([]);
  });
  it('담당자·권한 표(인수인계 문서)에 관리센터 담당자가 있고 저장 칸이 맞다', () => {
    const row = roleRows(DEFAULT_CONFIG, { settings: {} }).find((x) => x.key === 'm365.managers')!;
    expect(row.role).toContain('M365 간편 관리센터');
    expect(row.apply({}, [{ name: 'a', email: 'a@x' }]).m365).toEqual({ managers: [{ name: 'a', email: 'a@x' }] });
  });
  it('기능 탭·새 학년도 체크리스트 항목이 있다', () => {
    expect(FEATURE_TABS.m365.map((x) => x.key)).toEqual(['change', 'enroll', 'groupMembers', 'newUser', 'newGroup', 'log']);
    expect(YEAR_STEPS.filter((s) => s.feature === 'm365').map((s) => s.id).sort()).toEqual(['enrollAccounts', 'graduates', 'staffM365']);
  });
  it('화면은 FEATURE_NO_ALL로 모두 사용 선택지를 숨기고, 처음 화면에 기능이 붙어 있다', () => {
    const rs = fs.readFileSync(path.join(COMPONENTS, 'ReportSorter.tsx'), 'utf8');
    expect(rs).toContain("key: 'm365'");
    expect(rs).toContain("role === 'm365' && <M365CenterView");
    expect(rs).toContain("key === 'm365' ? m365Manager");
    expect(fs.readFileSync(path.join(COMPONENTS, 'AdminView.tsx'), 'utf8')).toContain("!(c.key === 'all' && f.noAll)");
  });
});

// ---------------------------------------------------------------- 검토 1회차 보완

describe('검토 1회차 보완', () => {
  it('그룹 만들기 기록은 만든 것 지우기를 골라야만 되돌리고, 회원 되돌리기 경로는 그룹/회원 순서', async () => {
    const d = fakeDeps();
    const r = await createCenterGroup(d, { kind: 'security', name: '새그룹', alias: '' }, [{ id: 'a', name: 'A', upn: 'a@school.kr' }]);
    await expect(rollbackCenterRun(d, r.run.at)).rejects.toThrow('만든 것 지우기');
    // 만든 그룹 id가 회원 넣기 전에 기록된다
    expect(d.saved.some((h) => h.runs[0].rows[0].userId === 'grp-new' && !h.runs[0].rows[0].steps[1].result)).toBe(true);
  });
  it('끝 기록을 못 남긴 실행도 결과 없는 단계를 지금 값과 견주어 되돌린다', async () => {
    const tt = tasks({ groupAdd: ['g1'], licAdd: [SKU_A] });
    const d = fakeDeps();
    const p = buildCenterPlan([u('a'), u('b')], tt, ctx({ members: { g1: [] } }));
    const r = await applyCenterPlan(d, p, tt, { summary: 's' });
    // a는 끝났고 b는 결과가 안 적힌 채 '하는 중'으로 남았다고 치자
    const run: ICRun = JSON.parse(JSON.stringify(r.run));
    run.status = 'running';
    run.rows[1].steps.forEach((s) => delete s.result);
    await expect(rollbackCenterRun(fakeDeps({ hist: { runs: [run] } }), run.at)).rejects.toThrow('진행 중');
    const d2 = fakeDeps({ now: new Date(Date.parse(run.at) + CENTER_LOCK_MS + 1000), hist: { runs: [run] }, get: (pp) => (pp.indexOf('/users/b') === 0 ? { id: 'b', assignedLicenses: [] } : { id: 'a', assignedLicenses: [{ skuId: SKU_A }] }), fail: (m, pp) => (m === 'DELETE' && pp.indexOf('/members/b/') > 0 ? err(404) : undefined) });
    expect(canRollback(run)).toBe(true);
    const back = await rollbackCenterRun(d2, run.at);
    const calls = d2.log.map((x) => `${x.m} ${x.p}`);
    expect(calls).toContain('DELETE /groups/g1/members/a/$ref');
    expect(calls).toContain('DELETE /groups/g1/members/b/$ref');
    // b는 라이선스가 없으니(하기 전에 끊김) 회수하지 않는다
    expect(calls.filter((c) => c === 'POST /users/b/assignLicense')).toHaveLength(0);
    expect(back.run.rows[1].steps.every((s) => s.undo === 'none')).toBe(true);
    expect(back.run.status).toBe('done');
    expect(back.run.rolledBackAt).toBeTruthy();
  });
  it('한 사람이 끝날 때마다 기록한다', async () => {
    const tt = tasks({ signIn: 'block' });
    const d = fakeDeps();
    await applyCenterPlan(d, buildCenterPlan([u('a'), u('b'), u('c')], tt, ctx()), tt, { summary: 's' });
    expect(d.saved.length).toBeGreaterThanOrEqual(3);
  });
  it('되돌리기: 관리자 역할·내 계정은 로그인을 다시 막지 않는다', async () => {
    const tt = tasks({ signIn: 'allow' });
    const d = fakeDeps({ get: () => ({ id: 'a', accountEnabled: true }) });
    const r = await applyCenterPlan(d, buildCenterPlan([u('a', { accountEnabled: false })], tt, ctx()), tt, { summary: 's' });
    d.log.length = 0;
    const back = await rollbackCenterRun(d, r.run.at, { deleteCreated: false, roles: { a: ['사용자 관리자'] } });
    expect(back.skipped).toBe(1);
    expect(d.log.some((x) => x.m === 'PATCH')).toBe(false);
  });
  it('테스트 주소에서는 실제 기록을 되돌리지 않는다', async () => {
    const tt = tasks({ signIn: 'block' });
    const d = fakeDeps();
    const r = await applyCenterPlan(d, buildCenterPlan([u('a')], tt, ctx()), tt, { summary: 's' });
    const d2 = fakeDeps({ test: true, hist: { runs: [r.run] } });
    await expect(rollbackCenterRun(d2, r.run.at)).rejects.toThrow('테스트 주소');
  });
  it('여러 명에게 같은 비밀번호는 첫 로그인 바꾸기를 꼭 켠다', () => {
    const tt = tasks({ password: { mode: 'same', same: 'Daejin2027!', force: false } });
    expect(buildCenterPlan([u('a'), u('b')], tt, ctx()).errors.join()).toContain('첫 로그인');
    expect(buildCenterPlan([u('a')], tt, ctx()).errors).toEqual([]);
    expect(hasAccountName('xKim123!', 'kim@s.kr')).toBe(true);
    expect(hasAccountName('Daejin2027!', 'ab@s.kr')).toBe(false);
  });
  it('그룹 기반 라이선스 그룹·학생/교직원 라이선스 어긋남·관리자 전화 경고', () => {
    const lg = g('lg', { assignedLicenses: [{ skuId: SKU_A }] });
    expect(groupLicWarn(lg, skus, true)).toContain('라이선스');
    expect(groupLicWarn(lg, skus, false)).toContain('회수');
    expect(groupLicWarn(groups.g1, skus, true)).toBeUndefined();
    expect(skuMismatch(u('26_10101'), skus[0])).toContain('교직원용');
    expect(skuMismatch(u('kim'), { skuId: 's', skuPartNumber: 'STANDARDWOFFPACK_STUDENT', enabled: 1, consumed: 0 })).toContain('학생용');
    expect(skuMismatch(u('kim'), skus[0])).toBeUndefined();
    const p = buildCenterPlan([u('a')], tasks({ contact: { mobilePhone: '010-1234-5678' } }), ctx({ roles: { a: ['전역 관리자'] } }));
    expect(stepsOf(p, 'a')[0].warn).toContain('전역 관리자');
  });
  it('메일 그룹 명령은 소유자 확인을 건너뛴다', () => {
    expect(exchangeMemberScript(groups.dl, ['a@school.kr'], true)).toContain('-BypassSecurityGroupManagerCheck');
  });
  it('목록 붙여 넣기: 주소·학번·접두*·헷갈림', () => {
    const list = [u('kim'), u('26_30101'), u('25_30101'), u('24_30102'), u('24_30103'), u('lee', { mail: 'lee.t@school.kr' })];
    const r = matchPasted(list, 'kim@school.kr, lee.t@school.kr\n30101\n30102 24_*\nnobody');
    expect(r.found.map((x) => x.id)).toEqual(['kim', 'lee', '24_30102', '24_30103']);
    expect(r.ambiguous).toEqual(['30101']);
    expect(r.missing).toEqual(['nobody']);
  });
  it('관리자 역할: 역할마다 쪽 넘김, 역할 그룹은 회원까지, 대기 역할 표시', async () => {
    const pages: { [p: string]: unknown } = {
      '/directoryRoles?$select=id,displayName,roleTemplateId': { value: [{ id: 'r1', displayName: 'User Administrator', roleTemplateId: 't1' }] },
      '/directoryRoles/r1/members?$select=id': { value: [{ '@odata.type': '#microsoft.graph.user', id: 'u1' }, { '@odata.type': '#microsoft.graph.group', id: 'rg' }], '@odata.nextLink': 'next1' },
      next1: { value: [{ '@odata.type': '#microsoft.graph.user', id: 'u2' }] },
      '/groups/rg/transitiveMembers/microsoft.graph.user?$select=id&$top=999': { value: [{ id: 'u3' }] },
      '/roleManagement/directory/roleEligibilitySchedules?$select=principalId,roleDefinitionId&$expand=principal': { value: [{ principalId: 'u4', roleDefinitionId: 't1', principal: { id: 'u4', '@odata.type': '#microsoft.graph.user' } }] }
    };
    const call = async <T,>(m: string, p: string): Promise<T> => {
      if (!(p in pages)) throw err(404);
      return pages[p] as T;
    };
    const r = await loadRoleHolders(call);
    expect(r.u1).toEqual(['사용자 관리자']);
    expect(r.u2).toEqual(['사용자 관리자']);
    expect(r.u3).toEqual(['사용자 관리자']);
    expect(r.u4).toEqual(['사용자 관리자(대기)']);
    expect(adminRolesOnly({ x: ['디렉터리 읽기 권한자(대기)'] })).toEqual({});
  });
  it('관리자 역할: 쿼리 옵션을 받지 않아 400이 나면 더 단순한 주소로 다시 읽는다', async () => {
    const pages: { [p: string]: unknown } = {
      '/directoryRoles': { value: [{ id: 'r1', displayName: 'Global Administrator', roleTemplateId: 't1' }] },
      '/directoryRoles/r1/members': { value: [{ '@odata.type': '#microsoft.graph.user', id: 'u1' }, { '@odata.type': '#microsoft.graph.group', id: 'rg' }] },
      '/groups/rg/transitiveMembers?$select=id': { value: [{ '@odata.type': '#microsoft.graph.user', id: 'u3' }, { '@odata.type': '#microsoft.graph.group', id: 'g2' }] }
    };
    const seen: string[] = [];
    const call = async <T,>(m: string, p: string): Promise<T> => {
      seen.push(p);
      if (p.indexOf('roleEligibility') >= 0) throw err(403);
      if (!(p in pages)) throw err(400);
      return pages[p] as T;
    };
    const r = await loadRoleHolders(call);
    expect(r.u1).toEqual(['전역 관리자']);
    expect(r.u3).toEqual(['전역 관리자']);
    expect(r.g2).toBeUndefined();
    expect(seen).toContain('/directoryRoles/r1/members?$select=id');
  });
  it('관리자 역할: 400이 아닌 오류(권한 없음)는 다시 읽지 않고 그대로 알린다', async () => {
    const call = async <T,>(): Promise<T> => {
      throw err(403);
    };
    await expect(loadRoleHolders(call)).rejects.toMatchObject({ status: 403 });
  });
  it('계정 만들기: 처음부터 권한 오류가 3번 이어지면 멈춘다', async () => {
    const d = fakeDeps({ fail: (m, p) => (m === 'POST' && p === '/users' ? err(403) : undefined) });
    const list = Array.from({ length: 6 }, (_, i) => ({ name: `n${i}`, local: `n${i}` }));
    const r = await createCenterUsers(d, list, { domain: 'school.kr', licenses: [], groups: [], password: { mode: 'random', force: true } }, { groups, skus });
    expect(r.stoppedForRights).toBe(true);
    expect(d.log.filter((x) => x.p === '/users').length).toBe(3);
  });
});

describe('검토 2회차 보완', () => {
  it('계정 만들기: 같은 비밀번호 여러 명은 첫 로그인 바꾸기 필수, 막는 그룹은 오류', () => {
    const o = { domain: 'school.kr', licenses: [], groups: ['role', 'dl', 'g1'], password: { mode: 'same' as const, same: 'Daejin2027!', force: false } };
    const p = newUserProblems([{ name: '가', local: 'ga' }, { name: '나', local: 'na' }], o, [], skus, groups);
    expect(p.all.join()).toContain('첫 로그인');
    expect(p.all.join()).toContain('관리자 역할');
    expect(p.all.join()).toContain('메일 그룹');
    expect(p.all.join()).not.toContain('그룹g1');
  });
  it('되돌리기: 내 계정·관리자 라이선스는 회수하지 않고, 역할·동적 그룹에는 다시 넣지 않는다', async () => {
    const tt = tasks({ licAdd: [SKU_A], groupRemove: ['g1'] });
    const d = fakeDeps();
    const r = await applyCenterPlan(d, buildCenterPlan([u('a')], tt, ctx({ members: { g1: ['a'] } })), tt, { summary: 's' });
    d.log.length = 0;
    const back = await rollbackCenterRun(d, r.run.at, { deleteCreated: false, roles: { a: ['사용자 관리자'] }, groups: { g1: g('g1', { isAssignableToRole: true }) } });
    expect(back.skipped).toBe(2);
    expect(d.log.filter((x) => x.m !== 'GET')).toEqual([]);
  });
  it('사흘 지난 끊긴 기록은 결과 없는 단계를 되돌리지 않는다', () => {
    const run: ICRun = { at: '2020-01-01T00:00:00Z', by: 'a', byMail: 'a@x', kind: 'change', summary: '', status: 'running', rows: [{ userId: 'a', name: 'a', upn: 'a', steps: [{ kind: 'groupAdd', label: 'x', ref: 'g1' }] }] };
    expect(canRollback(run)).toBe(false);
  });
  it('되돌리기 끝 저장은 다시 읽은 목록에 이 기록만 바꾼다', async () => {
    const tt = tasks({ signIn: 'block' });
    const d = fakeDeps({ get: () => ({ id: 'a', accountEnabled: false }) });
    const r = await applyCenterPlan(d, buildCenterPlan([u('a')], tt, ctx()), tt, { summary: 's' });
    const other: ICRun = { at: '2026-12-11T00:30:00Z', by: 'b', byMail: 'b@x', kind: 'change', summary: '다른', status: 'done', rows: [] };
    const load0 = d.loadHistory;
    let calls = 0;
    // 되돌리는 사이 다른 관리자 기록이 더해졌다고 치자(두 번째 읽기부터 보임)
    d.loadHistory = async () => {
      const h = await load0();
      return calls++ === 0 ? h : { runs: [other].concat(h!.runs) };
    };
    await rollbackCenterRun(d, r.run.at);
    const last = d.saved[d.saved.length - 1].runs;
    expect(last.some((x) => x.summary === '다른')).toBe(true);
    expect(last.find((x) => x.at === r.run.at)!.rolledBackAt).toBeTruthy();
  });
  it('저장을 못 하면 알린다', async () => {
    const tt = tasks({ signIn: 'block' });
    const d = fakeDeps();
    let n = 0;
    const save0 = d.saveHistory;
    d.saveHistory = async (hh) => {
      if (n++ === 0) return save0(hh);
      throw err(503);
    };
    const r = await applyCenterPlan(d, buildCenterPlan([u('a')], tt, ctx()), tt, { summary: 's' });
    expect(r.saveFailed).toBe(true);
  });
  it('학생과 학생 아닌 계정이 섞이면 위험한 일에 알림', () => {
    const p = buildCenterPlan([u('26_10101'), u('kim')], tasks({ password: { mode: 'random', force: true } }), ctx());
    expect(p.warnings.join()).toContain('섞여');
    expect(buildCenterPlan([u('a')], tasks({ licRemove: [SKU_A] }), ctx()).warnings.join()).not.toContain('30일');
  });
});

describe('관리센터 기록 폴더 지키기', () => {
  const loc = { driveId: 'd1', folderId: 'f0' };
  const make = (unique: boolean, assigned: { PrincipalId: number; Member: { Email?: string; PrincipalType: number; LoginName?: string } }[], opts: { noFolder?: boolean; spFail?: number } = {}) => {
    const log: string[] = [];
    const d = {
      call: async <T,>(m: string, p: string): Promise<T> => {
        log.push(`${m} ${p}`);
        if (m === 'GET' && p.indexOf(encodeURIComponent('관리자 기록')) >= 0 && opts.noFolder) throw Object.assign(new Error('nf'), { status: 404 });
        if (m === 'POST') return { id: 'fnew' } as unknown as T;
        if (p.indexOf('sharepointIds') >= 0) return { sharepointIds: { siteUrl: 'https://s', listId: 'L', listItemId: '7' } } as unknown as T;
        return { id: 'f1' } as unknown as T;
      },
      sp: async <T,>(u: string, m: string, p: string, b?: unknown): Promise<T> => {
        log.push(`SP ${m} ${p}${b ? ' ' + JSON.stringify(b) : ''}`);
        if (opts.spFail && m !== 'GET') throw Object.assign(new Error('denied'), { status: opts.spFail });
        if (p.indexOf('associatedownergroup') >= 0) return { Id: 3 } as unknown as T;
        if (p.indexOf('getbytype(5)') >= 0) return { Id: 1073741829 } as unknown as T;
        if (p.indexOf('getbytype(3)') >= 0) return { Id: 1073741827 } as unknown as T;
        if (p.indexOf('HasUniqueRoleAssignments') >= 0) return { HasUniqueRoleAssignments: unique } as unknown as T;
        if (p.indexOf('/roleassignments?') >= 0) return { value: assigned } as unknown as T;
        if (p === 'web/ensureuser') return { Id: 50 } as unknown as T;
        return undefined as unknown as T;
      }
    };
    return { d, log };
  };
  it('처음: 폴더를 만들고 상속을 끊고(복사 안 함) 소유자 그룹·관리자·담당자만 넣는다', async () => {
    const { d, log } = make(false, [], { noFolder: true });
    const r = await secureCenterFolder(d, loc, ['Admin@school.kr', 'mgr@school.kr', 'admin@school.kr']);
    expect(r.ok).toBe(true);
    expect(r.broke).toBe(true);
    expect(log.some((x) => x.indexOf("POST /drives/d1/items/f0/children") === 0)).toBe(true);
    expect(log).toContain("SP POST web/lists(guid'L')/items(7)/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)");
    expect(log).toContain("SP POST web/lists(guid'L')/items(7)/roleassignments/addroleassignment(principalid=3,roledefid=1073741829)");
    expect(r.added).toEqual(['admin@school.kr', 'mgr@school.kr']);
  });
  it('명단이 바뀌면 빠진 분은 빼고 새 분은 넣고, 다른 그룹은 뺀다', async () => {
    const { d, log } = make(true, [
      { PrincipalId: 3, Member: { PrincipalType: 8 } },
      { PrincipalId: 10, Member: { Email: 'admin@school.kr', PrincipalType: 1 } },
      { PrincipalId: 11, Member: { Email: 'old@school.kr', PrincipalType: 1 } },
      { PrincipalId: 12, Member: { PrincipalType: 8, LoginName: '구성원' } }
    ]);
    const r = await secureCenterFolder(d, loc, ['admin@school.kr', 'new@school.kr']);
    expect(r.ok).toBe(true);
    expect(r.broke).toBeUndefined();
    expect(r.removed).toEqual(['old@school.kr', '구성원']);
    expect(r.added).toEqual(['new@school.kr']);
    expect(log.some((x) => x.indexOf('breakroleinheritance') >= 0)).toBe(false);
    expect(log.some((x) => x.indexOf('getbyprincipalid(3)') >= 0)).toBe(false);
  });
  it('사이트 소유자가 아니면(403) 까닭만 알린다', async () => {
    const { d } = make(false, [], { spFail: 403 });
    const r = await secureCenterFolder(d, loc, ['a@school.kr']);
    expect(r.ok).toBe(false);
    expect(r.error).toContain('사이트의 소유자');
  });
  it('기록을 마지막으로 고친 분이 관리자·담당자가 아니면 믿지 않는다', () => {
    expect(historyTamper({ lastModifiedBy: { user: { email: 'T1@school.kr', displayName: '김' } } }, ['t1@school.kr'])).toBeUndefined();
    expect(historyTamper({ lastModifiedBy: { user: { email: 'x@school.kr', displayName: '이' } } }, ['t1@school.kr'])).toContain('이');
    expect(historyTamper(undefined, ['t1@school.kr'])).toBeUndefined();
  });
  it('기록이 의심스러우면 실행·되돌리기를 하지 않는다', async () => {
    const tt = tasks({ signIn: 'block' });
    const d = fakeDeps();
    d.checkHistory = async () => '의심';
    await expect(applyCenterPlan(d, buildCenterPlan([u('a')], tt, ctx()), tt, { summary: 's' })).rejects.toThrow('의심');
    await expect(rollbackCenterRun(d, 'x')).rejects.toThrow('의심');
    expect(d.log).toEqual([]);
  });
});

describe('1.93.0 계정 만들기 붙여 넣기', () => {
  // eslint-disable-next-line @typescript-eslint/no-require-imports, @typescript-eslint/no-var-requires
  const { parsePasted } = require('../components/M365Create') as typeof import('../components/M365Create');
  test('8칸 새 순서', () => {
    const r = parsePasted('홍\t길동\t홍길동\tgildong@s.kr\t교무부\t교사\t교무실\t123', 's.kr');
    expect(r[0]).toMatchObject({ surname: '홍', givenName: '길동', name: '홍길동', local: 'gildong', department: '교무부', jobTitle: '교사', officeLocation: '교무실', businessPhones: '123' });
  });
  test('머리글 없이 4칸 이하는 예전 순서', () => {
    const r = parsePasted('홍길동\tgildong\t교무부\t교사', 's.kr');
    expect(r[0]).toMatchObject({ name: '홍길동', local: 'gildong', department: '교무부', jobTitle: '교사', surname: '' });
  });
  test('머리글 줄이 있으면 머리글대로(4칸이어도)', () => {
    const r = parsePasted('성\t이름\t표시 이름\t계정 주소\n홍\t길동\t홍길동\tgildong', 's.kr');
    expect(r).toHaveLength(1);
    expect(r[0]).toMatchObject({ surname: '홍', givenName: '길동', name: '홍길동', local: 'gildong' });
    const old = parsePasted('이름\t메일\t부서\n홍길동\tgildong@s.kr\t교무부', 's.kr');
    expect(old[0]).toMatchObject({ name: '홍길동', local: 'gildong', department: '교무부' });
  });
  test("성이 '성'인 분의 줄은 머리글로 버리지 않음", () => {
    const r = parsePasted('성\t민수\t성민수\tminsu\t교무부', 's.kr');
    expect(r).toHaveLength(1);
    expect(r[0]).toMatchObject({ surname: '성', givenName: '민수', local: 'minsu' });
  });
});

describe('1.93.0 검토 2회차: 계정 만들기', () => {
  // eslint-disable-next-line @typescript-eslint/no-require-imports, @typescript-eslint/no-var-requires
  const { parsePasted } = require('../components/M365Create') as typeof import('../components/M365Create');
  test("'전화번호' 머리글은 사무실 전화로 읽지 않음, 끝 빈 칸은 칸 수에서 뺌", () => {
    const r = parsePasted('성\t이름\t계정\t전화번호\n홍\t길동\tgildong\t010-1234-5678', 's.kr');
    expect(r[0]).toMatchObject({ surname: '홍', givenName: '길동', local: 'gildong', businessPhones: '' });
    const o = parsePasted('홍길동\tgildong\t교무부\t교사\t', 's.kr');
    expect(o[0]).toMatchObject({ name: '홍길동', local: 'gildong' });
    expect(parsePasted('이름\n홍길동', 's.kr')).toHaveLength(1);
  });
  test('표시 이름을 비우면 한글은 붙여, 영문은 이름 성 순서로', () => {
    expect(newUserDisplay({ name: '', surname: '홍', givenName: '길동' })).toBe('홍길동');
    expect(newUserDisplay({ name: '', surname: 'Smith', givenName: 'John' })).toBe('John Smith');
  });
});


describe('1.95.0 그룹 회원 빼기·메일 그룹 이름', () => {
  it('메일 그룹 이름은 64자·기호 제한', () => {
    expect(newGroupProblems({ kind: 'distribution', name: 'a'.repeat(65), alias: 'zz1' }, [], []).join()).toContain('64자');
    expect(newGroupProblems({ kind: 'mailSecurity', name: 'a;b', alias: 'zz1' }, [], []).join()).toContain('쓸 수 없습니다');
    expect(newGroupProblems({ kind: 'security', name: 'a;b', alias: '' }, [], [])).toEqual([]);
    expect(newGroupProblems({ kind: 'distribution', name: '관리', alias: 'admin' }, [], []).join()).toContain('관리용');
  });
});

describe('1.97.3 그룹 지우기', () => {
  const m365 = g('m1', { groupTypes: ['Unified'], mailEnabled: true, securityEnabled: false, mail: 'club@school.kr' });
  const sec = g('s1');
  const dl = g('d1', { mailEnabled: true, securityEnabled: false, mail: 'dl@school.kr' });
  it('막기·경고·되살림 여부', () => {
    expect(deleteGroupCheck(undefined).block).toBeTruthy();
    expect(deleteGroupCheck(g('x', { onPremisesSyncEnabled: true })).block).toContain('동기화');
    expect(deleteGroupCheck(g('x', { isAssignableToRole: true })).block).toContain('관리자 역할');
    expect(deleteGroupCheck(m365).restorable).toBe(true);
    expect(deleteGroupCheck(m365).warns.join()).toContain('30일');
    expect(deleteGroupCheck(sec).restorable).toBe(false);
    expect(deleteGroupCheck(dl).warns.join()).toContain('실행기');
    expect(delGroupKind(dl)).toBe('mail');
    const lic = deleteGroupCheck(g('l', { assignedLicenses: [{ skuId: SKU_A }] }), { members: 30 });
    expect(lic.strong.join()).toContain('30명');
    expect(deleteGroupCheck(sec, {}, () => true).strong.join()).toContain('반 그룹');
    expect(dropGroupOp(dl, { name: '나', mail: 'Me@school.kr' })).toEqual({ g: 'dl@school.kr', m: 'me@school.kr', op: 'drop', x: 'd1', name: '나', gName: '그룹d1' });
  });
  it('M365 그룹: 기록 먼저, 지우고, 되돌리기는 되살리기', async () => {
    const d = fakeDeps();
    const r = await deleteCenterGroup(d, m365, { members: 3 });
    expect(d.saved[0].runs[0].status).toBe('running');
    expect(d.log.map((x) => `${x.m} ${x.p}`)).toEqual(['DELETE /groups/m1']);
    expect(r.ok).toBe(1);
    expect(canRollback(r.run)).toBe(true);
    d.log.length = 0;
    await rollbackCenterRun(d, r.run.at);
    expect(d.log.map((x) => `${x.m} ${x.p}`)).toEqual(['POST /directory/deletedItems/m1/restore']);
  });
  it('보안 그룹은 되돌리기 없음, 메일 그룹은 Graph로 지우지 않음, 테스트는 시험만', async () => {
    const d = fakeDeps();
    const r = await deleteCenterGroup(d, sec);
    expect(canRollback(r.run)).toBe(false);
    await expect(deleteCenterGroup(fakeDeps(), dl)).rejects.toThrow('실행기');
    await expect(deleteCenterGroup(fakeDeps(), g('x', { onPremisesSyncEnabled: true }))).rejects.toThrow('동기화');
    const t = fakeDeps({ test: true });
    const rt = await deleteCenterGroup(t, m365);
    expect(t.log).toEqual([]);
    expect(rt.simulated).toBe(1);
  });
  it('지우기가 404면(먼저 보낸 요청이 지웠을 수 있음, E-12) 보안 그룹은 없어진 것으로, M365 그룹은 지운 목록에 없으면 실패', async () => {
    const d = fakeDeps({ fail: (m) => (m === 'DELETE' ? err(404, 'not found') : undefined) });
    const r = await deleteCenterGroup(d, sec);
    expect(r.ok).toBe(1);
    const d2 = fakeDeps({ fail: (m) => (m === 'DELETE' || m === 'GET' ? err(404, 'not found') : undefined) });
    const r2 = await deleteCenterGroup(d2, m365);
    expect(r2.failed).toBe(1);
    expect(r2.run.status).toBe('failed');
  });
});

describe('2.3.1 학생 계정 만들기 칸', () => {
  // eslint-disable-next-line @typescript-eslint/no-require-imports, @typescript-eslint/no-var-requires
  const { parseStudentPaste, studentNameParts } = require('../components/M365NewStudent') as typeof import('../components/M365NewStudent');
  test('머리글 없으면 학번 · 이름 · 동아리(예전 순서)', () => {
    const r = parseStudentPaste('20103\t홍길동\t방송부\n학번\t이름\n20104\t김철수', 's.kr');
    expect(r).toHaveLength(2);
    expect(r[0]).toMatchObject({ id: '20103', surname: '', givenName: '홍길동', club: '방송부' });
    expect(studentNameParts(r[0])).toEqual({ surname: '홍', givenName: '길동', full: '홍길동' });
  });
  test('머리글 줄이 있으면 머리글대로', () => {
    const r = parseStudentPaste('학번\t성\t이름\t표시 이름\t계정 주소\t직함\t사무실\t동아리\n20103\t남궁\t민수\t남궁민수(20103)\tminsu@s.kr\t반장\t2-1\t과학탐구', 's.kr');
    expect(r).toHaveLength(1);
    expect(r[0]).toEqual({ id: '20103', surname: '남궁', givenName: '민수', name: '남궁민수(20103)', local: 'minsu', jobTitle: '반장', office: '2-1', club: '과학탐구' });
    expect(studentNameParts(r[0]).full).toBe('남궁민수');
  });
  test('성 칸이 비고 나눌 수 없는 이름은 그대로', () => {
    expect(studentNameParts({ surname: '', givenName: 'Alex' })).toEqual({ surname: '', givenName: 'Alex', full: 'Alex' });
  });
});

describe('2.3.4 학생 라이선스를 주는 그룹을 더 넣을 그룹으로 미리 고르기', () => {
  const sec = (id: string, extra: Record<string, unknown> = {}): ICGroup =>
    ({ id, displayName: id, mailEnabled: false, securityEnabled: true, groupTypes: [], ...extra }) as unknown as ICGroup;
  const groups: ICGroup[] = [
    sec('lic', { assignedLicenses: [{ skuId: 'A3S' }] }),
    sec('other-lic', { assignedLicenses: [{ skuId: 'A1' }] }),
    sec('dyn', { assignedLicenses: [{ skuId: 'A3S' }], membershipRule: 'user.department -eq "x"', groupTypes: ['DynamicMembership'] }),
    sec('role', { assignedLicenses: [{ skuId: 'A3S' }], isAssignableToRole: true }),
    sec('mail', { assignedLicenses: [{ skuId: 'A3S' }], mailEnabled: true, securityEnabled: true }),
    sec('plain')
  ];
  test('그 라이선스를 주는 그룹(메일 그룹 포함), 동적·관리자 역할 그룹은 빼기', () => {
    expect(licenseGroupsFor(groups, 'A3S').map((g) => g.id)).toEqual(['lic', 'mail']);
    expect(licenseGroupsFor(groups, 'A1').map((g) => g.id)).toEqual(['other-lic']);
  });
  test('라이선스를 고르지 않으면 없음', () => {
    expect(licenseGroupsFor(groups, '')).toEqual([]);
  });
});

describe('2.3.5 계정을 만든 뒤 메일 그룹 넣기', () => {
  const cls = { id: 'c', displayName: '2학년 1반', mail: '201@x.kr', mailEnabled: true, securityEnabled: false, groupTypes: [] };
  const lic = { id: 'l', displayName: '09. 학생 그룹', mail: 'student@x.kr', mailEnabled: true, securityEnabled: false, groupTypes: [] };
  const synced = { id: 's', displayName: '동기화', mail: 'sync@x.kr', mailEnabled: true, onPremisesSyncEnabled: true, groupTypes: [] };
  it('만든 계정마다 메일 그룹 넣기 건을 만들고, 겹치면 한 번만', () => {
    const ops = mailAfterOps([
      { upn: 'A@x.kr', name: '가', groups: [cls, lic, lic] },
      { upn: 'b@x.kr', name: '나', groups: [lic, synced] }
    ]);
    expect(ops.map((o) => `${o.op} ${o.g} ${o.m}`)).toEqual(['add 201@x.kr a@x.kr', 'add student@x.kr a@x.kr', 'add student@x.kr b@x.kr']);
  });
  it('명령은 그룹마다 한 덩어리(실행기가 못 맡는 그룹도 포함)', () => {
    const s = mailAfterScript([
      { upn: 'a@x.kr', name: '가', groups: [lic] },
      { upn: 'b@x.kr', name: '나', groups: [lic, synced] }
    ]);
    expect(s.split('Connect-ExchangeOnline').length - 1).toBe(2);
    expect(s).toContain("Add-DistributionGroupMember -Identity 'student@x.kr' -Member 'a@x.kr'");
    expect(s).toContain("-Identity 'sync@x.kr' -Member 'b@x.kr'");
  });
});

describe('E-1 기록 병합 저장: 긴 작업 중 다른 관리자가 남긴 기록을 지우지 않는다', () => {
  const other: ICRun = { at: '2026-12-11T00:30:00.000Z', by: '다른관리자', byMail: 'other@school.kr', kind: 'change', summary: '다른 작업', status: 'done', rows: [] };
  /** 첫 Graph 호출 때 다른 관리자가 기록 파일에 자기 기록을 저장한다 */
  const withOtherSave = (d: ReturnType<typeof fakeDeps>): void => {
    const call = d.call;
    let done = false;
    d.call = (async (m: string, p: string, b?: unknown) => {
      if (!done) {
        done = true;
        const h = await d.loadHistory();
        await d.saveHistory({ runs: upsertRun(runsOf(h), other) });
      }
      return call(m, p, b);
    }) as typeof d.call;
  };
  it('mergeRun은 같은 at만 바꾸고 다른 기록은 둔다', () => {
    const mine: ICRun = { ...other, at: '2026-12-11T01:00:00.000Z', byMail: 'me@school.kr', status: 'running' };
    const out = mergeRun([other, mine], { ...mine, status: 'done' });
    expect(out.map((r) => [r.at, r.status])).toEqual([
      [mine.at, 'done'],
      [other.at, 'done']
    ]);
  });
  it('바꾸기(applyCenterPlan): 끝 저장에 다른 관리자의 기록이 남는다', async () => {
    const t = tasks({ contact: { department: '연구부' } });
    const d = fakeDeps();
    withOtherSave(d);
    const r = await applyCenterPlan(d, buildCenterPlan([u('a'), u('b')], t, ctx()), t, { summary: 's' });
    const last = d.saved[d.saved.length - 1].runs;
    expect(last.map((x) => x.at)).toContain(other.at);
    expect(last.find((x) => x.at === r.run.at)!.status).toBe('done');
  });
  it('계정 만들기(createCenterUsers)·그룹 만들기·그룹 지우기도 같다', async () => {
    const o = { domain: 'school.kr', licenses: [], groups: [], password: { mode: 'random' as const, force: true } };
    let d = fakeDeps();
    withOtherSave(d);
    await createCenterUsers(d, [{ name: '새사람', local: 'new1' }], o, { groups: {}, skus: [] });
    expect(d.saved[d.saved.length - 1].runs.map((x) => x.at)).toContain(other.at);
    d = fakeDeps();
    withOtherSave(d);
    await createCenterGroup(d, { kind: 'security', name: '새 그룹', alias: 'newg' }, [{ id: 'a', name: 'A', upn: 'a@school.kr' }]);
    expect(d.saved[d.saved.length - 1].runs.map((x) => x.at)).toContain(other.at);
    d = fakeDeps();
    withOtherSave(d);
    await deleteCenterGroup(d, { id: 'g9', displayName: '지울 그룹', securityEnabled: true, mailEnabled: false, groupTypes: [] } as ICGroup);
    expect(d.saved[d.saved.length - 1].runs.map((x) => x.at)).toContain(other.at);
  });
  it('되돌리기 끝 저장도 최신 기록에 이 기록만 바꿔 넣는다', async () => {
    const t = tasks({ contact: { department: '연구부' } });
    const d = fakeDeps({ get: () => ({ id: 'a', department: '연구부' }) });
    const r = await applyCenterPlan(d, buildCenterPlan([u('a')], t, ctx()), t, { summary: 's' });
    withOtherSave(d);
    await rollbackCenterRun(d, r.run.at);
    const last = d.saved[d.saved.length - 1].runs;
    expect(last.map((x) => x.at)).toContain(other.at);
    expect(last.find((x) => x.at === r.run.at)!.rollingBack).toBeUndefined();
  });
  it('최신 기록을 다시 읽지 못하면 옛 목록으로 덮어쓰지 않는다(끝 저장 실패로 알림)', async () => {
    const t = tasks({ contact: { department: '연구부' } });
    const d = fakeDeps();
    let reads = 0;
    const load = d.loadHistory;
    d.loadHistory = async () => {
      // 처음 확인·시작 기록(updateHistory가 없으면 읽고 쓰기)까지는 읽히고, 그 뒤부터 못 읽는다
      if (++reads > 2) throw err(503, 'read');
      return load();
    };
    const r = await applyCenterPlan(d, buildCenterPlan([u('a')], t, ctx()), t, { summary: 's' });
    expect(r.saveFailed).toBe(true);
    // 처음 '하는 중' 기록만 저장됨
    expect(d.saved).toHaveLength(1);
    expect(d.saved[0].runs[0].status).toBe('running');
  });
});

// ---------------------------------------------------------------- 2회차 g5

describe('E-8 시작 기록: 최신 기록을 다시 읽어 진행 중인 다른 작업이 있으면 멈춘다(updateHistory 안에서)', () => {
  const running: ICRun = { at: '2026-12-11T00:55:00.000Z', by: '다른관리자', byMail: 'other@school.kr', kind: 'change', summary: '다른 작업', status: 'running', rows: [] };
  /** 처음 읽을 때는 비었는데, 판을 보고 쓸 때(updateHistory) 보니 다른 관리자의 '하는 중' 기록이 있다 */
  const racing = (): ReturnType<typeof fakeDeps> => {
    const d = fakeDeps();
    let file: ICHistory = { runs: [running] };
    d.updateHistory = async (mutate) => {
      const next = mutate(JSON.parse(JSON.stringify(file)));
      if (next) file = next;
      return next;
    };
    return d;
  };
  it('바꾸기·계정 만들기·그룹 만들기·지우기 모두 아무것도 하지 않고 멈춘다', async () => {
    const t = tasks({ contact: { department: '연구부' } });
    let d = racing();
    await expect(applyCenterPlan(d, buildCenterPlan([u('a')], t, ctx()), t, { summary: 's' })).rejects.toThrow('다른관리자');
    expect(d.log.filter((x) => x.m !== 'GET')).toEqual([]);
    d = racing();
    await expect(createCenterUsers(d, [{ name: '새사람', local: 'new1' }], { domain: 'school.kr', licenses: [], groups: [], password: { mode: 'random', force: true } }, { groups: {}, skus: [] })).rejects.toThrow('다른관리자');
    expect(d.log.filter((x) => x.m !== 'GET')).toEqual([]);
    d = racing();
    await expect(createCenterGroup(d, { kind: 'security', name: '새 그룹', alias: 'newg' }, [])).rejects.toThrow('다른관리자');
    expect(d.log.filter((x) => x.m !== 'GET')).toEqual([]);
  });
  it('다른 관리자 기록이 없으면 최신 기록에 내 기록을 더해 저장한다', async () => {
    const d = fakeDeps();
    const done: ICRun = { ...running, status: 'done' };
    let file: ICHistory = { runs: [done] };
    d.updateHistory = async (mutate) => {
      const next = mutate(JSON.parse(JSON.stringify(file)));
      if (next) file = next;
      return next;
    };
    const t = tasks({ contact: { department: '연구부' } });
    const r = await applyCenterPlan(d, buildCenterPlan([u('a')], t, ctx()), t, { summary: 's' });
    expect(file.runs.map((x) => x.at)).toEqual([r.run.at, done.at]);
    expect(file.runs[0].status).toBe('done');
  });
});

describe('E-9·E-10 계정 만들기 응답이 끊겼을 때', () => {
  const o = { domain: 'school.kr', licenses: [], groups: [], password: { mode: 'random' as const, force: true } };
  it("'이미 있음' 오류 모양", () => {
    expect(isAlreadyExists(err(400, 'Another object with the same value for property userPrincipalName already exists.'))).toBe(true);
    expect(isAlreadyExists(err(400, 'Invalid value'))).toBe(false);
  });
  it("재시도가 '이미 있음'을 받았는데 방금 만들어진 계정이면 이어 간다", async () => {
    const d = fakeDeps({
      fail: (m, p) => (m === 'POST' && p === '/users' ? err(400, 'userPrincipalName already exists') : undefined),
      get: () => ({ id: 'found', createdDateTime: '2026-12-11T01:00:10Z' })
    });
    const r = await createCenterUsers(d, [{ name: '홍', local: 'hong' }], o, { groups: {}, skus: [] });
    expect(r.run.rows[0].userId).toBe('found');
    expect(r.passwords).toHaveLength(1);
  });
  it('끝내 못 찾고 응답이 끊긴 경우면 확인 필요를 적는다', async () => {
    const d = fakeDeps({ fail: (m, p) => (m === 'POST' && p === '/users' ? err(503, 'unavailable') : m === 'GET' ? err(404, 'nf') : undefined) });
    const r = await createCenterUsers(d, [{ name: '홍', local: 'hong' }], o, { groups: {}, skus: [] });
    expect(r.run.rows[0].steps[0].result).toBe('fail');
    expect(r.run.rows[0].steps[0].error).toContain(UNVERIFIED_CREATE);
  });
  it('400 검사 오류는 다시 읽지 않고 바로 실패', async () => {
    const d = fakeDeps({ fail: (m, p) => (m === 'POST' && p === '/users' ? err(400, 'Invalid value for password') : undefined) });
    await createCenterUsers(d, [{ name: '홍', local: 'hong' }], o, { groups: {}, skus: [] });
    expect(d.log.filter((x) => x.m === 'GET')).toEqual([]);
  });
});

describe('E-12·E-22 그룹 지우기', () => {
  const m365 = { id: 'm1', displayName: '동아리', groupTypes: ['Unified'], mailEnabled: true, securityEnabled: false, mail: 'club@school.kr' } as ICGroup;
  it('앱이 쓰는 그룹(선생님 명단 등)은 막는다', () => {
    expect(deleteGroupCheck(m365, {}, undefined, () => '선생님 명단').block).toContain('선생님 명단');
    expect(deleteGroupCheck(m365, {}, undefined, () => undefined).block).toBeUndefined();
  });
  it('지우기가 404여도 삭제된 항목에 있으면 지운 것으로 본다', async () => {
    const d = fakeDeps({ fail: (m, p) => (m === 'DELETE' && p === '/groups/m1' ? err(404, 'nf') : undefined), get: () => ({ id: 'm1' }) });
    const r = await deleteCenterGroup(d, m365);
    expect(r.ok).toBe(1);
    expect(d.log.some((x) => x.m === 'GET' && x.p.indexOf('/directory/deletedItems/m1') === 0)).toBe(true);
  });
});

describe('E-15 비밀번호를 끝까지 보여 주지 못했을 수 있는 계정', () => {
  const at = '2026-12-11T00:00:00.000Z';
  const now = Date.parse('2026-12-11T01:00:00.000Z');
  const row = (upn: string, kind: 'createUser' | 'password', result?: 'ok' | 'fail'): ICRun['rows'][0] => ({ userId: upn, name: upn, upn, steps: [{ kind, label: 'x', ...(result ? { result } : {}) }] });
  it('진행 중으로 남은 만들기·초기화만, 지금 돌고 있을 수 있는 것·시험·실패는 뺀다', () => {
    const runs: ICRun[] = [
      { at, by: 'a', byMail: 'a@school.kr', kind: 'createUser', summary: '', status: 'running', rows: [row('n1@school.kr', 'createUser', 'ok'), row('n2@school.kr', 'createUser', 'fail'), row('n3@school.kr', 'createUser')] },
      { at: '2026-12-11T00:50:00.000Z', by: 'a', byMail: 'a@school.kr', kind: 'change', summary: '', status: 'running', rows: [row('p1@school.kr', 'password', 'ok')] },
      { at, by: 'a', byMail: 'a@school.kr', kind: 'change', summary: '', status: 'done', rows: [row('p2@school.kr', 'password', 'ok')] },
      { at, by: 'a', byMail: 'a@school.kr', kind: 'change', summary: '', status: 'running', test: true, rows: [row('p3@school.kr', 'password', 'ok')] }
    ];
    expect(pwLostRows(runs, now).map((x) => x.upn)).toEqual(['n1@school.kr', 'n3@school.kr']);
  });
});

describe('E-23·E-24 계정 바꾸기 미리 보기 안전장치', () => {
  it('내 계정을 그룹에서 빼는 것은 막는다', () => {
    const t = tasks({ groupRemove: ['g1'] });
    const plan = buildCenterPlan([u('me')], t, ctx({ me: { id: 'me' }, members: { g1: ['me'] } }));
    const st = stepsOf(plan, 'me').find((x) => x.kind === 'groupRemove')!;
    expect(st.state).toBe('blocked');
    expect(st.note).toContain('내 계정');
  });
  it('계정 삭제는 한 번에 정해진 수까지', () => {
    const many = Array.from({ length: CENTER_MAX_DELETE + 1 }, (_, i) => u(`d${i}`));
    const plan = buildCenterPlan(many, tasks({ del: true }), ctx());
    expect(plan.errors.join()).toContain(`${CENTER_MAX_DELETE}개까지`);
  });
});

describe('E-27 PowerShell 따옴표', () => {
  it('곧은·굽은 작은따옴표를 모두 두 번 적고 줄바꿈은 빈칸으로', () => {
    expect(psq("O'Neil")).toBe("'O''Neil'");
    expect(psq('O’Neil')).toBe("'O’’Neil'");
    expect(psq('a\r\nb')).toBe("'a b'");
  });
});

describe('E-19 기록 파일을 고친 분을 확인할 수 없으면 믿지 않는다', () => {
  it('사람 정보가 없거나 메일이 없으면 막는다', () => {
    expect(historyTamper({ lastModifiedBy: { application: { displayName: '앱' } } }, ['me@school.kr'])).toContain('확인할 수 없습니다');
    expect(historyTamper({ lastModifiedBy: { user: { displayName: '누군가' } } }, ['me@school.kr'])).toContain('누군가');
    expect(historyTamper({ lastModifiedBy: { user: { email: 'Me@school.kr' } } }, ['me@school.kr'])).toBeUndefined();
  });
});
