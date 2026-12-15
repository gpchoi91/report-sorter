import * as fs from 'fs';
import * as path from 'path';
import {
  ALWAYS_BLOCKED_TEAMS,
  isNoStudentGroup,
  latestNoStudentTeamIds,
  mergeNoStudentTeams,
  noStudentGroupText,
  noStudentTeamIds,
  setNoStudentReader,
  studentGroupBlock,
  withNoStudentMerge
} from './noStudentGroups';
import * as teamMembers from './teamMembers';
import { IDirStudent, ISaGroup, ISaPlanInput, buildPlan } from './studentAccounts';
import { INyStudent } from './newYear';
import { ISaDeps, ISaHistory, ISaRun, applySaPlan, rollbackSaRun } from './studentAccountsApply';
import {
  ICContext,
  ICDeps,
  ICGroup,
  ICHistory,
  ICTasks,
  ICUser,
  applyCenterPlan,
  buildCenterPlan,
  createCenterUsers,
  emptyTasks,
  licenseGroupsFor,
  newUserProblems,
  planMailOps,
  planScripts,
  rollbackCenterRun,
  runnerRefusedText
} from './m365Center';
import { IAccessChange, IAccessData, IAcctGroup, indexGroups, planAccess, runAccess, undoAccess } from './m365Ops';
import { applyGuard, guardSnapshot, mergeGuard } from './roleGuard';
import { IAppSettings } from './config';
import { graphRunbookScript } from './graphRunbook';

// 12회차 g1: 학생을 넣을 수 없는 팀(학교 전체 팀·관리에서 적은 팀)에는 학생 계정을 넣는 모든 길에서 막는다(가짜 Graph)

const SCHOOL = ALWAYS_BLOCKED_TEAMS[0];
const LISTED = '11111111-2222-3333-4444-555555555555';
const OTHER = '99999999-8888-7777-6666-555555555555';
const D = 'school.kr';

afterEach(() => setNoStudentReader(undefined));

describe('공통 판정', () => {
  it('학교 전체 팀(기본 id)은 설정과 상관없이 늘 막고, 관리자가 적은 팀도 막는다', () => {
    expect(SCHOOL).toBe('0382de37-892d-40df-b144-0e0f3fb93966');
    expect(isNoStudentGroup(SCHOOL)).toBe(true);
    expect(isNoStudentGroup(SCHOOL.toUpperCase(), [])).toBe(true);
    expect(isNoStudentGroup(LISTED)).toBe(false);
    expect(isNoStudentGroup(LISTED, [LISTED])).toBe(true);
    expect(isNoStudentGroup(OTHER, [LISTED])).toBe(false);
    expect(isNoStudentGroup('')).toBe(false);
    expect(studentGroupBlock({ id: SCHOOL, displayName: '학교 전체' })).toContain("'학교 전체'");
    expect(studentGroupBlock(undefined)).toBeUndefined();
  });
  it('teamMembers는 같은 판정을 다시 내보낸다(한 곳에서만 정함)', () => {
    expect(teamMembers.ALWAYS_BLOCKED_TEAMS).toBe(ALWAYS_BLOCKED_TEAMS);
    expect(teamMembers.noStudentTeamIds).toBe(noStudentTeamIds);
  });
  it('넣기 직전 최신 목록: 늘 막는 팀 + 앱을 열 때 목록 + 다시 읽은 설정, 다시 읽지 못해도 아는 목록으로', async () => {
    expect(await latestNoStudentTeamIds()).toEqual([SCHOOL]);
    setNoStudentReader(async () => ({ noStudentTeams: [{ id: LISTED, name: '교직원 팀' }] }));
    expect(await latestNoStudentTeamIds([OTHER])).toEqual([SCHOOL, OTHER, LISTED]);
    setNoStudentReader(async () => {
      throw new Error('x');
    });
    expect(await latestNoStudentTeamIds([OTHER])).toEqual([SCHOOL, OTHER]);
  });
  it('동시 저장 합치기: 내가 더하고 뺀 팀만 바꾸고 다른 관리자가 그사이 더한 팀은 남긴다', () => {
    const a = { id: LISTED, name: 'A' };
    const b = { id: OTHER, name: 'B' };
    const c = { id: '22222222-2222-3333-4444-555555555555', name: 'C' };
    // 처음 [a], 나는 a를 빼고 c를 더함, 그사이 다른 분이 b를 더함
    expect(mergeNoStudentTeams([c], [a], [a, b]).map((x) => x.id)).toEqual([b.id, c.id]);
    // 다른 분이 a를 이미 뺐어도 내가 더한 c는 남음
    expect(mergeNoStudentTeams([a, c], [a], []).map((x) => x.id)).toEqual([c.id]);
    // 설정 저장: 이 칸을 바꾸지 않았으면 칸별로 합친 값(최신 파일 값) 그대로, 바꿨으면 더하고 뺀 팀만
    const next: Pick<IAppSettings, 'noStudentTeams'> = { noStudentTeams: [a, b] };
    expect(withNoStudentMerge(next, { noStudentTeams: [a] }, { noStudentTeams: [a] }, { noStudentTeams: [a, b] })).toBe(next);
    expect(withNoStudentMerge(next, { noStudentTeams: [a, c] }, { noStudentTeams: [a] }, { noStudentTeams: [a, b] }).noStudentTeams!.map((x) => x.id)).toEqual([a.id, b.id, c.id]);
  });
});

// ---------------------------------------------------------------- 학생 계정(M365) 학년 전환

const pad = (n: number): string => String(n).padStart(2, '0');
const sid = (g: number, c: number, n: number): string => `${g}${pad(c)}${pad(n)}`;
const ny = (g: number, c: number, n: number, name: string, raw: { [k: string]: string } = {}): INyStudent => ({ grade: g, cls: c, num: n, name, id: sid(g, c, n), row: g * 1000 + c * 50 + n, raw });
const acct = (upn: string, displayName: string): IDirStudent => ({ id: `u-${upn}`, userPrincipalName: upn, displayName });
const grp = (name: string, extra: Partial<ISaGroup> = {}): ISaGroup => ({ id: `g-${name}`, displayName: name, securityEnabled: true, mailEnabled: false, groupTypes: [], ...extra });
const mem = (d: IDirStudent): { id: string; userPrincipalName: string; displayName: string } => ({ id: d.id, userPrincipalName: d.userPrincipalName, displayName: d.displayName });
const input = (over: Partial<ISaPlanInput>): ISaPlanInput => ({ year: 2027, domain: D, nameFormat: 'name', list: [], current: [], dir: [], groupOf: {}, members: {}, acceptByName: true, ...over });
const schoolTeam = grp('학교 전체 팀', { id: SCHOOL, mail: `all@${D}`, mailEnabled: true, securityEnabled: false, groupTypes: ['Unified'] });
const listedTeam = grp('교직원 협의 팀', { id: LISTED, mail: `staff@${D}`, mailEnabled: true, securityEnabled: false, groupTypes: ['Unified'] });

describe('학생 계정 엑셀: 계획(buildPlan)', () => {
  const a = acct(`26_10101@${D}`, '김하나');
  const sec21 = grp('2학년 1반');
  it.each([
    ['학교 전체 팀(기본 id)', schoolTeam, `all@${D}`, undefined],
    ['관리자가 적은 팀', listedTeam, `staff@${D}`, [LISTED]]
  ])("'추가 그룹' 칸에 %s을 적으면 넣지 않고 까닭을 보인다", (_n, team, text, blocked) => {
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '추가 그룹': text as string })],
        dir: [a],
        allGroups: [sec21],
        extraGroups: [sec21, team as ISaGroup],
        groupOf: { '2-1': sec21 },
        members: { [sec21.id]: [], [(team as ISaGroup).id]: [] },
        noStudentTeams: blocked as string[] | undefined
      })
    );
    expect(p.groups.find((g) => g.groupId === (team as ISaGroup).id)).toBeUndefined();
    expect(p.columnIssues.some((x) => x.kind === 'extra' && x.text.indexOf('학생을 넣을 수 없는') >= 0)).toBe(true);
    // 반 그룹은 그대로 넣음
    expect(p.groups.find((g) => g.groupId === sec21.id)?.add.length).toBe(1);
  });
  it("'반 그룹' 칸에 금지 팀을 적으면 이 학생의 그룹은 바꾸지 않는다", () => {
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '반 그룹': `all@${D}` })],
        dir: [a],
        allGroups: [sec21, schoolTeam],
        groupOf: { '2-1': sec21 },
        members: { [sec21.id]: [], [SCHOOL]: [] }
      })
    );
    expect(p.groups.some((g) => g.groupId === SCHOOL)).toBe(false);
    expect(p.columnIssues.some((x) => x.kind === 'group' && x.text.indexOf('학생을 넣을 수 없는') >= 0)).toBe(true);
  });
  it('금지 팀을 반 그룹으로 골라도 그 반은 넣지도 빼지도 않고 까닭을 보인다', () => {
    const b = acct(`26_10102@${D}`, '박둘');
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName })],
        dir: [a, b],
        groupOf: { '2-1': listedTeam },
        members: { [LISTED]: [mem(b)] },
        noStudentTeams: [LISTED]
      })
    );
    expect(p.groups.some((g) => g.groupId === LISTED)).toBe(false);
    expect(p.groupIssues.some((x) => x.text.indexOf('학생을 넣을 수 없는') >= 0)).toBe(true);
  });
});

function saDeps(over: Partial<ISaDeps> = {}): ISaDeps & { calls: string[]; hist: { h?: ISaHistory } } {
  const calls: string[] = [];
  const hist: { h?: ISaHistory } = {};
  let t = Date.parse('2027-02-25T09:00:00Z');
  return {
    calls,
    hist,
    call: async <T,>(m: string, p: string): Promise<T> => {
      calls.push(`${m} ${p}`);
      return (m === 'GET' ? {} : undefined) as T;
    },
    loadHistory: async () => (hist.h ? JSON.parse(JSON.stringify(hist.h)) : undefined),
    saveHistory: async (h: ISaHistory) => {
      hist.h = JSON.parse(JSON.stringify(h));
    },
    me: { mail: 'admin@school.kr' },
    test: false,
    now: () => (t += 1000),
    waitMs: [0, 0, 0],
    ...over
  };
}

describe('학생 계정 엑셀: 실행·되돌리기', () => {
  const a = acct(`26_10101@${D}`, '김하나');
  const sec21 = grp('2학년 1반');
  const plan = (): ReturnType<typeof buildPlan> =>
    buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: `27_20101@${D}`, '추가 그룹': `staff@${D}` })],
        dir: [acct(`27_20101@${D}`, '김하나')],
        allGroups: [sec21],
        extraGroups: [sec21, listedTeam],
        groupOf: { '2-1': sec21 },
        members: { [sec21.id]: [], [LISTED]: [] }
      })
    );
  it('미리 본 뒤 관리자가 금지 팀에 더했으면 넣기 직전 다시 읽은 목록으로 막는다', async () => {
    const p = plan();
    expect(p.groups.some((g) => g.groupId === LISTED)).toBe(true);
    setNoStudentReader(async () => ({ noStudentTeams: [{ id: LISTED }] }));
    const d = saDeps();
    const run = await applySaPlan(d, p, { resetPassword: false });
    const it = run.items.find((x) => x.kind === 'groupAdd' && x.groupId === LISTED)!;
    expect(it.status).toBe('failed');
    expect(it.error).toBe(noStudentGroupText(listedTeam.displayName));
    expect(d.calls.some((c) => c === `POST /groups/${LISTED}/members/$ref`)).toBe(false);
    expect(d.calls.some((c) => c === `POST /groups/${sec21.id}/members/$ref`)).toBe(true);
  });
  it('되돌리기: 뺀 그룹이 학교 전체 팀이면 학생을 다시 넣지 않는다', async () => {
    const run: ISaRun = {
      at: '2027-02-25T08:00:00.000Z',
      updatedAt: '2027-02-25T08:01:00.000Z',
      by: 'admin@school.kr',
      year: 2027,
      resetPassword: false,
      status: 'done',
      items: [
        { kind: 'groupRemove', label: '학교 전체 팀', groupId: SCHOOL, userId: a.id, before: { upn: a.userPrincipalName }, status: 'done' },
        { kind: 'groupRemove', label: '1학년 1반', groupId: 'g-old', userId: a.id, before: { upn: a.userPrincipalName }, status: 'done' }
      ]
    };
    const d = saDeps();
    d.hist.h = { runs: [run] };
    const r = await rollbackSaRun(d, run.at, { deleteCreated: false });
    expect(d.calls).not.toContain(`POST /groups/${SCHOOL}/members/$ref`);
    expect(d.calls).toContain('POST /groups/g-old/members/$ref');
    expect(r.items[0].status).toBe('skipped');
    expect(r.items[0].note).toContain('다시 넣지 않음');
  });
});

// ---------------------------------------------------------------- M365 간편 관리센터

const cu = (id: string, upn: string): ICUser => ({
  id,
  displayName: `이름${id}`,
  userPrincipalName: upn,
  accountEnabled: true,
  usageLocation: 'KR',
  assignedLicenses: [],
  licenseAssignmentStates: [],
  businessPhones: []
});
const cg = (id: string, extra: Partial<ICGroup> = {}): ICGroup => ({ id, displayName: `그룹${id}`, securityEnabled: true, mailEnabled: false, groupTypes: [], ...extra });
const team = (id: string, name: string): ICGroup => cg(id, { displayName: name, groupTypes: ['Unified'], mailEnabled: true, securityEnabled: false, resourceProvisioningOptions: ['Team'] });
const cgroups: { [id: string]: ICGroup } = { [SCHOOL]: team(SCHOOL, '학교 전체 팀'), [LISTED]: team(LISTED, '교직원 협의 팀'), [OTHER]: team(OTHER, '1학년 1반 수업') };
const cctx = (extra: Partial<ICContext> = {}): ICContext => ({ me: { id: 'me' }, groups: cgroups, members: {}, owners: {}, skus: [], roles: {}, ...extra });
const tasks = (extra: Partial<ICTasks>): ICTasks => ({ ...emptyTasks(), ...extra });
const student = cu('s1', `26_10101@${D}`);
const teacher = cu('t1', `teacher@${D}`);

function cDeps(opts: { hist?: ICHistory } = {}): ICDeps & { log: string[] } {
  const log: string[] = [];
  let hist = opts.hist;
  return {
    log,
    me: { id: 'me', name: '관리자', mail: 'me@school.kr' },
    test: false,
    now: () => new Date('2026-12-11T01:00:00Z'),
    sleep: async () => undefined,
    loadHistory: async () => (hist ? JSON.parse(JSON.stringify(hist)) : undefined),
    saveHistory: async (h: ICHistory) => {
      hist = JSON.parse(JSON.stringify(h));
    },
    call: async <T,>(m: string, p: string, b?: unknown): Promise<T> => {
      log.push(`${m} ${p}`);
      if (m === 'GET') return {} as T;
      if (m === 'POST' && p === '/users') return { id: 'new-' + String((b as { userPrincipalName: string }).userPrincipalName) } as unknown as T;
      return undefined as unknown as T;
    }
  } as ICDeps & { log: string[] };
}
const stepOf = (p: ReturnType<typeof buildCenterPlan>, uid: string, gid: string): { state: string; note?: string } =>
  p.rows.find((r) => r.user.id === uid)!.steps.find((s) => s.ref === gid) as { state: string; note?: string };

describe('M365 간편 관리센터: 그룹 넣기', () => {
  it('미리 보기: 학생은 학교 전체 팀·관리자가 적은 팀에 넣지 않고, 선생님은 넣을 수 있다', () => {
    const t = tasks({ groupAdd: [SCHOOL, LISTED, OTHER] });
    const p = buildCenterPlan([student, teacher], t, cctx({ noStudentTeams: [LISTED] }));
    expect(stepOf(p, 's1', SCHOOL).state).toBe('blocked');
    expect(stepOf(p, 's1', SCHOOL).note).toContain('학생을 넣을 수 없는');
    expect(stepOf(p, 's1', LISTED).state).toBe('blocked');
    expect(stepOf(p, 's1', OTHER).state).not.toBe('blocked');
    expect(stepOf(p, 't1', SCHOOL).state).not.toBe('blocked');
    expect(stepOf(p, 't1', LISTED).state).not.toBe('blocked');
  });
  it('실행: 미리 본 뒤 금지 팀에 더했으면 넣기 직전 다시 읽어 학생만 막는다', async () => {
    const t = tasks({ groupAdd: [LISTED] });
    const plan = buildCenterPlan([student, teacher], t, cctx());
    expect(stepOf(plan, 's1', LISTED).state).not.toBe('blocked');
    setNoStudentReader(async () => ({ noStudentTeams: [{ id: LISTED }] }));
    const d = cDeps();
    const r = await applyCenterPlan(d, plan, t, { summary: 's' });
    const sRow = r.run.rows.find((x) => x.userId === 's1')!;
    expect(sRow.steps[0].result).toBe('fail');
    expect(sRow.steps[0].error).toContain('학생을 넣을 수 없는');
    expect(d.log.filter((x) => x === `POST /groups/${LISTED}/members/$ref`)).toHaveLength(1); // 선생님만
  });
  it('되돌리기: 학생을 뺀 학교 전체 팀에는 다시 넣지 않는다(선생님은 다시 넣음)', async () => {
    const t = tasks({ groupRemove: [SCHOOL] });
    const d = cDeps();
    const r = await applyCenterPlan(d, buildCenterPlan([student, teacher], t, cctx({ members: { [SCHOOL]: ['s1', 't1'] } })), t, { summary: 's' });
    expect(d.log.filter((x) => x.indexOf(`DELETE /groups/${SCHOOL}/members/`) === 0)).toHaveLength(2);
    d.log.length = 0;
    const rb = await rollbackCenterRun(d, r.run.at);
    expect(d.log.filter((x) => x === `POST /groups/${SCHOOL}/members/$ref`)).toHaveLength(1);
    const sStep = rb.run.rows.find((x) => x.userId === 's1')!.steps[0];
    expect(sStep.undo).toBe('none');
    expect(sStep.undoNote).toContain('다시 넣지 않음');
  });
  it('새 계정: 학생 탭이나 학번 모양 주소는 금지 팀을 고르면 문제로 보이고, 만들 때도 넣지 않는다', async () => {
    const base = { domain: D, licenses: [], password: { mode: 'random' as const, force: true } };
    expect(newUserProblems([{ name: '새학생', local: '10101' }], { ...base, groups: [SCHOOL], student: true }, [], [], cgroups).all.join()).toContain('학생을 넣을 수 없는');
    expect(newUserProblems([{ name: '새학생', local: '27_10101' }], { ...base, groups: [LISTED] }, [], [], cgroups, [LISTED])[0].join()).toContain('학생을 넣을 수 없는');
    expect(JSON.stringify(newUserProblems([{ name: '새선생', local: 'newteacher' }], { ...base, groups: [SCHOOL] }, [], [], cgroups))).not.toContain('학생을 넣을 수 없는');
    const d = cDeps();
    const r = await createCenterUsers(d, [{ name: '새학생', local: '10101' }], { ...base, groups: [SCHOOL, OTHER], student: true }, { groups: cgroups, skus: [] });
    expect(d.log).not.toContain(`POST /groups/${SCHOOL}/members/$ref`);
    expect(d.log).toContain(`POST /groups/${OTHER}/members/$ref`);
    expect(r.run.rows[0].steps.find((s) => s.ref === SCHOOL)!.result).toBe('fail');
  });
  it("라이선스 그룹을 '더 넣을 그룹'에 미리 고를 때 금지 팀은 고르지 않는다", () => {
    const lic = [{ skuId: 'sku' }];
    const list = [cg('lg', { assignedLicenses: lic }), { ...team(SCHOOL, '학교 전체 팀'), assignedLicenses: lic }];
    expect(licenseGroupsFor(list, 'sku').map((g) => g.id)).toEqual(['lg', SCHOOL]);
    expect(licenseGroupsFor(list, 'sku', []).map((g) => g.id)).toEqual(['lg']);
  });
  it('실행기가 막은 까닭을 쉬운 말로', () => {
    expect(runnerRefusedText('runner refused: students may not join this team')).toContain('학생을 넣을 수 없는 팀');
  });
});

// ---------------------------------------------------------------- 선생님 계정(엑셀) 그룹 바꾸기 m365Ops: 학생 계정이면 막는다

describe('선생님 계정 그룹 바꾸기(m365Ops): 학생 계정이 섞여도 막는다', () => {
  const sg: IAcctGroup = { id: SCHOOL, displayName: '학교 전체 팀', groupTypes: ['Unified'], mailEnabled: true, securityEnabled: false, resourceProvisioningOptions: ['Team'] };
  const data: IAccessData = { memberOf: { u1: [] }, groups: [sg], skus: [] };
  it('계획: 학생이면 오류, 선생님이면 그대로', () => {
    const idx = indexGroups([sg]);
    const u = { id: 'u1', assignedLicenses: [], licenseAssignmentStates: [] };
    expect(planAccess(u, { groups: ['학교 전체 팀'] }, data, idx, { student: true }).errors.join()).toContain('학생을 넣을 수 없는');
    expect(planAccess(u, { groups: ['학교 전체 팀'] }, data, idx, {}).errors.join()).not.toContain('학생을 넣을 수 없는');
  });
  it('실행·되돌리기: 학생이면 넣지 않는다', async () => {
    const calls: string[] = [];
    const call = async <T,>(m: string, p: string): Promise<T> => {
      calls.push(`${m} ${p}`);
      return undefined as unknown as T;
    };
    const a: IAccessChange = { groupsAdd: [{ id: SCHOOL, name: '학교 전체 팀' }], groupsRemove: [], licAdd: [], licRemove: [] };
    const r = await runAccess({ call: call as never, scopes: [], test: false, student: true }, 'u1', a);
    expect(r.failed).toBe(true);
    expect(a.groupsAdd[0].err).toContain('학생을 넣을 수 없는');
    expect(calls).toEqual([]);
    const t: IAccessChange = { groupsAdd: [{ id: SCHOOL, name: '학교 전체 팀' }], groupsRemove: [], licAdd: [], licRemove: [] };
    await runAccess({ call: call as never, scopes: [], test: false }, 't1', t);
    expect(calls).toEqual([`POST /groups/${SCHOOL}/members/$ref`]);
    calls.length = 0;
    const back: IAccessChange = { groupsAdd: [], groupsRemove: [{ id: SCHOOL, name: '학교 전체 팀', r: 'ok' }], licAdd: [], licRemove: [] };
    const u = await undoAccess({ call: call as never, scopes: [], test: false, student: true }, 'u1', back, { groups: [], user: { assignedLicenses: [], licenseAssignmentStates: [] } }, false);
    expect(calls).toEqual([]);
    expect(u.notes.join()).toContain('다시 넣지 않음');
  });
});

// ---------------------------------------------------------------- 수업 팀에 학생 넣기(teamMembers)

describe('수업 팀 학생 넣기: 넣기 직전 다시 읽은 목록', () => {
  it('앱을 연 뒤 관리자가 더한 팀이면 넣지 않는다', async () => {
    const calls: string[] = [];
    const graph = {
      call: async (m: string, p: string): Promise<unknown> => {
        calls.push(`${m} ${p}`);
        if (m === 'GET') return { id: OTHER, displayName: '수업', specialization: 'educationClass' };
        return { value: [] };
      }
    };
    setNoStudentReader(async () => ({ noStudentTeams: [{ id: OTHER }] }));
    await expect(teamMembers.addTeamMembers(graph as never, OTHER, [`26_10101@${D}`], [])).rejects.toMatchObject({ notClassTeam: true });
    expect(calls.some((c) => c.indexOf('POST') === 0)).toBe(false);
    setNoStudentReader(undefined);
    await expect(teamMembers.addTeamMembers(graph as never, SCHOOL, [`26_10101@${D}`], [])).rejects.toMatchObject({ notClassTeam: true });
  });
});

// ---------------------------------------------------------------- 권한 명단 보호(R12C-12)

describe('권한 명단 보호: 학생을 넣을 수 없는 팀', () => {
  const s = (ids: string[]): IAppSettings => ({ noStudentTeams: ids.map((id) => ({ id, name: id.slice(0, 4) })) }) as unknown as IAppSettings;
  it('보호값에 있는데 설정 파일에서 빠진 팀은 다시 넣고, 파일이 더한 팀은 그대로 둔다', () => {
    const g = guardSnapshot(s([LISTED]));
    expect(g.noStudentTeams).toEqual([LISTED]);
    const out = applyGuard(s([OTHER]), g);
    expect(noStudentTeamIds(out).sort()).toEqual([SCHOOL, LISTED, OTHER].sort());
    // 보호값이 없던(12회차 앞) 기록이면 파일 값 그대로
    const old = { ...g };
    delete old.noStudentTeams;
    expect(noStudentTeamIds(applyGuard(s([]), old))).toEqual([SCHOOL]);
  });
  it('관리자 저장은 내가 더하고 뺀 팀만 보호값에 반영한다', () => {
    const base = guardSnapshot(s([LISTED]));
    const mine = guardSnapshot(s([OTHER]));
    const cur = guardSnapshot(s([LISTED, '33333333-2222-3333-4444-555555555555']));
    expect(mergeGuard(cur, base, mine).noStudentTeams).toEqual(['33333333-2222-3333-4444-555555555555', OTHER].sort());
    const curOld = { ...cur };
    delete curOld.noStudentTeams;
    expect(mergeGuard(curOld, base, mine).noStudentTeams).toEqual([OTHER]);
  });
});

// ---------------------------------------------------------------- 실행기(runbook)

describe('실행기도 학생을 금지 팀에 넣지 않는다', () => {
  it('그룹 회원 넣기(POST)에만 검사가 있고, 기본 id와 보호값 목록을 쓴다', () => {
    const GRAPH_RUNBOOK_SCRIPT = graphRunbookScript();
    expect(GRAPH_RUNBOOK_SCRIPT).toContain(`$NO_STUDENT_TEAMS = @('${SCHOOL}')`);
    expect(GRAPH_RUNBOOK_SCRIPT).toContain("Has-Key $gd 'noStudentTeams'");
    expect(GRAPH_RUNBOOK_SCRIPT).toContain("$why = No-Student-Rule $x.Groups[1].Value $mid; if ($why) { return $why }");
    expect(GRAPH_RUNBOOK_SCRIPT).toContain('function No-Student-Rule(');
    expect((GRAPH_RUNBOOK_SCRIPT.match(/= No-Student-Rule /g) || []).length).toBe(1); // POST 한 곳만(DELETE는 막지 않음)
  });
});

// ---------------------------------------------------------------- 화면이 목록을 넘기는지(소스)

describe('화면이 금지 목록을 넘긴다', () => {
  const read = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter', f), 'utf8');
  it.each([
    ['components/AdminStudentAccounts.tsx', 'noStudentTeams: noStudentTeamIds(data.settings)'],
    ['components/M365CenterView.tsx', 'noStudentTeams: noStudentTeamIds(data.settings)'],
    ['components/M365NewStudent.tsx', 'data.noStudentTeams'],
    ['components/M365Enroll.tsx', 'studentGroupBlock(g, data.noStudentTeams)'],
    ['components/M365Create.tsx', 'data.noStudentTeams'],
    ['services/accountSync.ts', 'student: isStudentAccount(it.mail)'],
    ['services/config.ts', 'setNoStudentReader(() => peekSettings(graph, settingsLoc))']
  ])('%s', (f, s) => {
    expect(read(f)).toContain(s);
  });
});

// ---------------------------------------------------------------- 학생 + 일반 메일 그룹은 그대로(사용자 확인: 학생 계정은 메일 그룹에 넣을 수 있어야 함)

describe('학생 + 일반 메일 그룹 넣기는 그대로 된다(막는 건 금지 팀 목록뿐)', () => {
  // 배포 그룹(메일 그룹), 메일 사용 보안 그룹, 보안 그룹, Microsoft 365 그룹(Unified, 팀 아님), 팀이지만 목록에 없는 팀
  const dl = { id: 'aaaaaaaa-0000-0000-0000-000000000001', displayName: '2학년 메일', mail: `g2@${D}`, mailEnabled: true, securityEnabled: false, groupTypes: [] as string[] };
  const mailSec = { id: 'aaaaaaaa-0000-0000-0000-000000000002', displayName: '도서부 메일 보안', mail: `lib@${D}`, mailEnabled: true, securityEnabled: true, groupTypes: [] as string[] };
  const sec: { id: string; displayName: string; mail?: string; mailEnabled: boolean; securityEnabled: boolean; groupTypes: string[] } = {
    id: 'aaaaaaaa-0000-0000-0000-000000000003',
    displayName: '학생 와이파이',
    mailEnabled: false,
    securityEnabled: true,
    groupTypes: []
  };
  const uni = { id: 'aaaaaaaa-0000-0000-0000-000000000004', displayName: '동아리 공지', mail: `club@${D}`, mailEnabled: true, securityEnabled: false, groupTypes: ['Unified'] };
  const otherTeam = { ...uni, id: OTHER, displayName: '1학년 1반 수업', mail: `c11@${D}`, resourceProvisioningOptions: ['Team'] };
  const all = [dl, mailSec, sec, uni, otherTeam];
  const blocked = [LISTED];

  it('학생 계정 엑셀: 추가 그룹 칸의 배포·메일 보안·보안·Unified 그룹에 학생을 넣는다(금지 목록이 있어도)', () => {
    const a = acct(`26_10101@${D}`, '김하나');
    const sec21 = grp('2학년 1반');
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '추가 그룹': all.map((g) => g.mail || g.displayName).join(', ') })],
        dir: [a],
        allGroups: [sec21],
        extraGroups: [sec21, ...(all as ISaGroup[])],
        groupOf: { '2-1': sec21 },
        members: all.reduce((m: ISaPlanInput['members'], g) => ({ ...m, [g.id]: [] }), { [sec21.id]: [] }),
        noStudentTeams: blocked
      })
    );
    expect(p.columnIssues.filter((x) => x.text.indexOf('학생을 넣을 수 없는') >= 0)).toEqual([]);
    all.forEach((g) => expect(p.groups.find((x) => x.groupId === g.id)?.add.map((x) => x.userId)).toEqual([a.id]));
    // 배포 그룹·메일 사용 보안 그룹은 지금처럼 Exchange 명령으로, 보안·Unified 그룹은 앱이 바로
    expect(p.groups.find((x) => x.groupId === dl.id)?.exchange).toBe(true);
    expect(p.groups.find((x) => x.groupId === mailSec.id)?.exchange).toBe(true);
    expect(p.groups.find((x) => x.groupId === sec.id)?.exchange).toBeFalsy();
    expect(p.groups.find((x) => x.groupId === uni.id)?.exchange).toBeFalsy();
  });

  it('학생 계정 엑셀 실행: 보안·Unified 그룹에는 넣기 직전 최신 목록을 읽은 뒤에도 그대로 넣는다', async () => {
    setNoStudentReader(async () => ({ noStudentTeams: [{ id: LISTED }] }));
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: `27_20101@${D}`, '추가 그룹': `${sec.displayName}, club@${D}` })],
        dir: [acct(`27_20101@${D}`, '김하나')],
        allGroups: [grp('2학년 1반')],
        extraGroups: [grp('2학년 1반'), sec as ISaGroup, uni as ISaGroup],
        groupOf: { '2-1': grp('2학년 1반') },
        members: { 'g-2학년 1반': [], [sec.id]: [], [uni.id]: [] },
        noStudentTeams: blocked
      })
    );
    const d = saDeps();
    await applySaPlan(d, p, { resetPassword: false });
    expect(d.calls).toContain(`POST /groups/${sec.id}/members/$ref`);
    expect(d.calls).toContain(`POST /groups/${uni.id}/members/$ref`);
  });

  it('M365 간편 관리센터: 학생을 배포·메일 보안(실행기·명령)·보안·Unified·목록에 없는 팀에 넣는 계획은 지금과 같다', () => {
    const groups: { [id: string]: ICGroup } = {};
    all.forEach((g) => (groups[g.id] = g as ICGroup));
    const t = tasks({ groupAdd: all.map((g) => g.id) });
    const p = buildCenterPlan([student], t, cctx({ groups, noStudentTeams: blocked }));
    const st = (gid: string): { state: string; note?: string } => stepOf(p, 's1', gid);
    expect(st(sec.id).state).toBe('do');
    expect(st(uni.id).state).toBe('do');
    expect(st(OTHER).state).toBe('do');
    // 메일 그룹은 앱이 바로 못 바꿔 지금처럼 실행기 건·Exchange 명령으로 넘긴다(학생을 막은 것이 아님)
    [dl.id, mailSec.id].forEach((gid) => expect(st(gid).note || '').not.toContain('학생을 넣을 수 없는'));
    expect(planMailOps(p, t, groups).ops.map((o) => o.g).sort()).toEqual([dl.mail, mailSec.mail].sort());
    expect(planScripts(p, t, groups).join('\n')).toContain(`Add-DistributionGroupMember -Identity '${dl.mail}' -Member '${student.userPrincipalName}'`);
  });

  it('M365 간편 관리센터 실행: 학생을 보안·Unified 그룹에 실제로 넣는다', async () => {
    const groups: { [id: string]: ICGroup } = { [sec.id]: sec as ICGroup, [uni.id]: uni as ICGroup };
    const t = tasks({ groupAdd: [sec.id, uni.id] });
    setNoStudentReader(async () => ({ noStudentTeams: [{ id: LISTED }] }));
    const d = cDeps();
    const r = await applyCenterPlan(d, buildCenterPlan([student], t, cctx({ groups })), t, { summary: 's' });
    expect(r.failed).toBe(0);
    expect(d.log).toContain(`POST /groups/${sec.id}/members/$ref`);
    expect(d.log).toContain(`POST /groups/${uni.id}/members/$ref`);
  });

  it('새 학생 계정: 보안·Unified 그룹을 골라도 문제 없고 만들 때 넣으며, 라이선스 메일 그룹도 그대로 미리 고른다', async () => {
    const groups: { [id: string]: ICGroup } = { [sec.id]: sec as ICGroup, [uni.id]: uni as ICGroup };
    const base = { domain: D, licenses: [], password: { mode: 'random' as const, force: true } };
    expect(JSON.stringify(newUserProblems([{ name: '새학생', local: '10101' }], { ...base, groups: [sec.id, uni.id], student: true }, [], [], groups, blocked))).not.toContain('학생을 넣을 수 없는');
    const d = cDeps();
    await createCenterUsers(d, [{ name: '새학생', local: '10101' }], { ...base, groups: [sec.id, uni.id], student: true }, { groups, skus: [] });
    expect(d.log).toContain(`POST /groups/${sec.id}/members/$ref`);
    expect(d.log).toContain(`POST /groups/${uni.id}/members/$ref`);
    const lic = [{ skuId: 'sku' }];
    expect(licenseGroupsFor([{ ...(dl as ICGroup), assignedLicenses: lic }, { ...(uni as ICGroup), assignedLicenses: lic }], 'sku', blocked).map((g) => g.id)).toEqual([dl.id, uni.id]);
  });

  it('선생님 계정 그룹 바꾸기(m365Ops): 학생 계정도 Unified·보안 그룹에는 넣는다', async () => {
    const calls: string[] = [];
    const call = async <T,>(m: string, p: string): Promise<T> => {
      calls.push(`${m} ${p}`);
      return undefined as unknown as T;
    };
    setNoStudentReader(async () => ({ noStudentTeams: [{ id: LISTED }] }));
    const a: IAccessChange = { groupsAdd: [{ id: uni.id, name: uni.displayName }, { id: sec.id, name: sec.displayName }], groupsRemove: [], licAdd: [], licRemove: [] };
    const r = await runAccess({ call: call as never, scopes: [], test: false, student: true }, 'u1', a);
    expect(r.failed).toBeFalsy();
    expect(calls).toEqual([`POST /groups/${uni.id}/members/$ref`, `POST /groups/${sec.id}/members/$ref`]);
    const idx = indexGroups([uni as IAcctGroup]);
    const data: IAccessData = { memberOf: { u1: [] }, groups: [uni as IAcctGroup], skus: [] };
    expect(planAccess({ id: 'u1', assignedLicenses: [], licenseAssignmentStates: [] }, { groups: [uni.displayName] }, data, idx, { student: true, noStudentTeams: blocked }).errors).toEqual([]);
  });

  it('금지 목록에 든 메일 그룹이면 학생을 실행기 건·명령으로도 돌리지 않는다(막힌 단계는 막힘)', () => {
    const groups: { [id: string]: ICGroup } = { [dl.id]: dl as ICGroup };
    const t = tasks({ groupAdd: [dl.id] });
    const p = buildCenterPlan([student, teacher], t, cctx({ groups, noStudentTeams: [dl.id] }));
    expect(stepOf(p, 's1', dl.id).note).toContain('학생을 넣을 수 없는');
    expect(planMailOps(p, t, groups).ops.map((o) => o.m)).toEqual([teacher.userPrincipalName]);
    expect(planScripts(p, t, groups).join('\n')).not.toContain(student.userPrincipalName);
  });
});
