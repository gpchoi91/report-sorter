import {
  CENTER_OPS_PER_JOB,
  DEFAULT_STUDENT_PATTERN,
  ICenterOp,
  ICenterOpResult,
  ITaskConfig,
  TASK_KEYS,
  TASK_META,
  cleanDutyFiles,
  cleanFileRef,
  ROSTER_RUNBOOK_VERSION,
  dutyErrorText,
  dutyLinkSig,
  centerPath,
  centerResults,
  cleanTaskConfig,
  firstStart,
  forceFirstChange,
  parseTaskOutput,
  runnerCenterCall,
  scheduleBody,
  scheduleName,
  scheduleSig,
  schedText,
  splitCenterOps,
  syncSchedules,
  taskConfigProblems,
  rosterSig,
  taskErrorText
} from './graphRunner';
import { GRAPH_RUNBOOK_NAME, GRAPH_RUNBOOK_VERSION, RUNBOOK_TEXT, graphRunbookScript } from './graphRunbook';
import { IRunnerConfig, IRunnerDeps } from './exoRunner';
import { addGradBatch, activeGradIds, cancelBatch, cleanGradFile, gradCandidates, gradDateProblem, gradStateText, kstDay, removeFromBatch, IGradFile } from './graduates';
import { auWantChanged } from './auWant';
import { liveRosterSig, resultText, staleRun } from '../components/AdminGraphRunner';
import { storedEvents } from './schoolCal';
import { ICUser } from './m365Center';
import { centerError, runnerRefusedText } from './m365Center';

const base = (): ITaskConfig =>
  cleanTaskConfig({ admins: ['A@x.kr'], driveId: 'd', adminFolderId: 'f', settingsFolderId: 's', features: { au: { on: true, days: [1, 3], time: '2:00' } } });

describe('실행기 자동 작업 설정', () => {
  test('모르는 값은 기본값·꺼짐, 시각·요일 다듬기', () => {
    const c = base();
    expect(c.features.au).toEqual({ on: true, days: [1, 3], time: '02:00' });
    expect(c.features.folder.on).toBe(false);
    expect(c.features.folder.days).toEqual([1]);
    expect(c.admins).toEqual(['a@x.kr']);
    expect(c.studentPattern).toBe(DEFAULT_STUDENT_PATTERN);
    const bad = cleanTaskConfig({ features: { au: { on: 'yes', days: [9, -1, 2, 2, 1.5], time: '25:00' } }, icsUrl: 'http://x' });
    expect(bad.features.au).toEqual({ on: false, days: [2], time: '02:00' });
    expect(bad.icsUrl).toBeUndefined();
  });
  test('저장 전 확인', () => {
    const c = base();
    expect(taskConfigProblems(c)).toEqual([]);
    c.features.au.days = [];
    expect(taskConfigProblems(c).join()).toMatch(/요일/);
    const d = base();
    d.features.calendar.on = true;
    expect(taskConfigProblems(d).join()).toMatch(/학사력/);
    const e = base();
    e.admins = [];
    e.studentPattern = '(';
    expect(taskConfigProblems(e).length).toBe(2);
  });
  test('요일 글', () => {
    expect(schedText({ on: true, days: [0, 1, 2, 3, 4, 5, 6], time: '02:00' })).toBe('매일 02:00');
    expect(schedText({ on: true, days: [1, 2, 3, 4, 5], time: '06:30' })).toBe('평일 06:30');
    expect(schedText({ on: true, days: [1, 5], time: '03:00' })).toBe('월·금 03:00');
  });
  test('기능 6개(2.0.0 지도 당번 더함), 관리센터만 예약 없음, 폴더 기본은 주 1회', () => {
    expect(TASK_META.map((m) => m.key)).toEqual(['au', 'folder', 'graduates', 'calendar', 'duty', 'roster', 'center']);
    expect(TASK_KEYS).toEqual(TASK_META.map((m) => m.key));
    expect(TASK_META.filter((m) => !m.scheduled).map((m) => m.key)).toEqual(['center']);
    expect(TASK_META.filter((m) => m.key === 'folder')[0].def.days.length).toBe(1);
  });
});

describe('예약 시각', () => {
  test('처음 실행은 10분 뒤 이후의 그 한국 시각', () => {
    // 한국 2026-12-12 01:55 → 02:00은 10분이 안 남아 다음 날
    const now = new Date('2026-12-11T16:55:00Z');
    expect(firstStart({ on: true, days: [1], time: '02:00' }, now)).toBe('2026-12-13T02:00:00+09:00');
    expect(firstStart({ on: true, days: [1], time: '03:00' }, now)).toBe('2026-12-12T03:00:00+09:00');
    // 한국 23:00 → 06:30은 다음 날
    expect(firstStart({ on: true, days: [1], time: '06:30' }, new Date('2026-12-12T14:00:00Z'))).toBe('2026-12-13T06:30:00+09:00');
  });
  test('예약 내용: 매주·요일 영어 이름·설명에 요일·시각', () => {
    const b = scheduleBody('folder', { on: true, days: [1], time: '02:30' }, new Date('2026-12-12T00:00:00Z'), 'Asia/Seoul') as { properties: Record<string, unknown> };
    expect(b.properties.frequency).toBe('Week');
    expect(b.properties.advancedSchedule).toEqual({ weekDays: ['Monday'] });
    expect(b.properties.description).toBe('rs:1@02:30');
    expect(scheduleName('au')).toBe('rs-task-au');
  });
});

const rc: IRunnerConfig = { v: 1, subscriptionId: 'sub', resourceGroup: 'rg', account: 'acc', location: 'koreacentral', organization: 'x.onmicrosoft.com', principalId: 'pid' };

function fakeArm(state: { schedules: { [n: string]: { description: string; isEnabled: boolean } }; links: { id: string; schedule: string }[] }): { d: IRunnerDeps; log: string[] } {
  const log: string[] = [];
  const call = async <T,>(method: string, url: string, body?: unknown): Promise<T> => {
    const path = url.replace(/^https:\/\/management\.azure\.com\/subscriptions\/sub\/resourceGroups\/rg\/providers\/Microsoft\.Automation\/automationAccounts\/acc/, '').replace(/\?.*$/, '');
    log.push(`${method} ${path}`);
    let m = /^\/schedules\/([^/]+)$/.exec(path);
    if (m) {
      const n = m[1];
      if (method === 'GET') {
        if (!state.schedules[n]) throw Object.assign(new Error('nf'), { status: 404 });
        return { properties: state.schedules[n] } as unknown as T;
      }
      if (method === 'PUT') state.schedules[n] = { description: String((body as { properties: { description: string } }).properties.description), isEnabled: true };
      if (method === 'PATCH') state.schedules[n].isEnabled = !!(body as { properties: { isEnabled: boolean } }).properties.isEnabled;
      if (method === 'DELETE') {
        delete state.schedules[n];
        state.links = state.links.filter((l) => l.schedule !== n);
      }
      return {} as T;
    }
    if (path === '/jobSchedules' && method === 'GET')
      return { value: state.links.map((l) => ({ properties: { jobScheduleId: l.id, schedule: { name: l.schedule }, runbook: { name: GRAPH_RUNBOOK_NAME } } })) } as unknown as T;
    m = /^\/jobSchedules\/([^/]+)$/.exec(path);
    if (m) {
      if (method === 'PUT') state.links.push({ id: m[1], schedule: String((body as { properties: { schedule: { name: string } } }).properties.schedule.name) });
      if (method === 'DELETE') state.links = state.links.filter((l) => l.id !== m![1]);
      return {} as T;
    }
    throw new Error(`unexpected ${method} ${path}`);
  };
  return { d: { call: call as IRunnerDeps['call'], sleep: async () => undefined, now: () => new Date('2026-12-12T00:00:00Z') }, log };
}

describe('예약 맞추기', () => {
  test('켠 기능은 예약·연결을 만들고, 그대로면 다시 만들지 않음, 끄면 예약만 끔', async () => {
    const state = { schedules: {} as { [n: string]: { description: string; isEnabled: boolean } }, links: [] as { id: string; schedule: string }[] };
    const { d, log } = fakeArm(state);
    const c = base();
    await syncSchedules(d, rc, c);
    expect(state.schedules['rs-task-au']).toEqual({ description: scheduleSig(c.features.au), isEnabled: true });
    expect(state.links.filter((l) => l.schedule === 'rs-task-au').length).toBe(1);
    expect(state.schedules['rs-task-folder']).toBeUndefined();
    log.length = 0;
    await syncSchedules(d, rc, c);
    expect(log.filter((l) => /^(PUT|DELETE|PATCH)/.test(l))).toEqual([]);
    // 요일 바꾸면 지우고 새로(연결은 하나만)
    c.features.au.days = [2];
    await syncSchedules(d, rc, c);
    expect(state.schedules['rs-task-au'].description).toBe('rs:2@02:00');
    expect(state.links.filter((l) => l.schedule === 'rs-task-au').length).toBe(1);
    // 끄기
    c.features.au.on = false;
    await syncSchedules(d, rc, c);
    expect(state.schedules['rs-task-au'].isEnabled).toBe(false);
    // 다시 켜기(같은 요일·시각): 예약만 켬
    c.features.au.on = true;
    log.length = 0;
    await syncSchedules(d, rc, c);
    expect(state.schedules['rs-task-au'].isEnabled).toBe(true);
    expect(log.filter((l) => /^PUT/.test(l))).toEqual([]);
  });
});

describe('작업 결과', () => {
  test('마지막 RS_GRAPH 줄', () => {
    expect(parseTaskOutput('x\nRS_GRAPH:{"ok":true,"events":3}\n')).toEqual({ ok: true, events: 3 });
    expect(parseTaskOutput('RS_GRAPH:{"ok":1}\nRS_GRAPH:{"ok":false,"error":"feature off"}')).toEqual({ ok: false, error: 'feature off' });
    expect(parseTaskOutput('nothing')).toBeUndefined();
    expect(parseTaskOutput('RS_GRAPH:{broken')).toBeUndefined();
  });
  test('까닭 글', () => {
    expect(taskErrorText('feature off')).toMatch(/꺼져/);
    expect(taskErrorText('want file edited by someone who is not an admin or manager')).toMatch(/관리자/);
  });
});

describe('runbook', () => {
  test('ASCII만, 이름·버전·한글 base64 바꿔 넣음', () => {
    const s = graphRunbookScript();
    expect(s.split('').every((ch) => ch.charCodeAt(0) < 128)).toBe(true);
    expect(s).toContain(`${GRAPH_RUNBOOK_NAME}  RS_RUNBOOK_VERSION=${GRAPH_RUNBOOK_VERSION}`);
    expect(s).not.toMatch(/__K_|__NAME__|__VERSION__/);
    Object.keys(RUNBOOK_TEXT).forEach((k) => {
      const b = Buffer.from(RUNBOOK_TEXT[k], 'utf8').toString('base64');
      expect(s).toContain(b);
    });
    expect(s).toContain('\r\n');
    expect(GRAPH_RUNBOOK_VERSION).toBeGreaterThanOrEqual(6);
  });
});

describe('간편 관리센터 대신 실행', () => {
  test('경로 다듬기', () => {
    expect(centerPath('/users/1')).toBe('/users/1');
    expect(centerPath('https://graph.microsoft.com/v1.0/groups/1/members/$ref')).toBe('/groups/1/members/$ref');
    expect(centerPath('https://evil.example/x')).toBeUndefined();
  });
  test('나누기: 개수·크기', () => {
    const ops: ICenterOp[] = Array.from({ length: CENTER_OPS_PER_JOB + 5 }, (_, i) => ({ m: 'PATCH', p: `/users/${i}` }));
    const parts = splitCenterOps(ops);
    expect(parts.map((p) => p.length)).toEqual([CENTER_OPS_PER_JOB, 5]);
    const big: ICenterOp[] = [{ m: 'PATCH', p: '/a', b: 'x'.repeat(30000) }, { m: 'PATCH', p: '/b', b: 'x'.repeat(30000) }];
    expect(splitCenterOps(big, 400, 200000).length).toBe(2);
  });
  test('읽기는 그대로, 바꾸기는 모아서 작업 하나로·실패는 상태 코드로', async () => {
    const reads: string[] = [];
    const baseCall = async <T,>(m: string, p: string): Promise<T> => {
      reads.push(`${m} ${p}`);
      return { value: [] } as unknown as T;
    };
    const jobs: ICenterOp[][] = [];
    let fire: (() => void) | undefined;
    const call = runnerCenterCall(baseCall, {
      run: async (ops) => {
        jobs.push(ops);
        return ops.map((o, i): ICenterOpResult => (o.p === '/users/bad' ? { i, s: 403, e: 'runner refused: admin role' } : { i, s: o.m === 'POST' ? 201 : 204, b: o.m === 'POST' ? { id: 'new' } : undefined }));
      },
      makeError: (s, m) => Object.assign(new Error(m), { status: s }),
      setTimer: (fn) => {
        fire = fn;
      }
    });
    await call('GET', '/users?$top=1');
    expect(reads).toEqual(['GET /users?$top=1']);
    const a = call('PATCH', '/users/1', { department: 'x' });
    const b = call('POST', '/users', { displayName: 'n' });
    const c = call('PATCH', '/users/bad', { department: 'x' });
    expect(jobs.length).toBe(0);
    fire!();
    await expect(a).resolves.toEqual({});
    await expect(b).resolves.toEqual({ id: 'new' });
    await expect(c).rejects.toMatchObject({ status: 403 });
    expect(jobs.length).toBe(1);
    expect(jobs[0].map((o) => o.p)).toEqual(['/users/1', '/users', '/users/bad']);
  });
  test('작업이 실패하면 모두 실패, 결과가 빠진 건 상태 모름', async () => {
    let fire: (() => void) | undefined;
    const call = runnerCenterCall(async <T,>() => ({}) as T, {
      run: async () => [{ i: 0, s: 204 }],
      makeError: (s, m) => Object.assign(new Error(m), { status: s }),
      setTimer: (fn) => {
        fire = fn;
      }
    });
    const a = call('DELETE', '/users/1');
    const b = call('DELETE', '/users/2');
    fire!();
    await expect(a).resolves.toEqual({});
    await expect(b).rejects.toThrow(/모름/);
  });
  test('결과 줄 읽기', () => {
    expect(() => centerResults(undefined, 1)).toThrow(/끝나지/);
    expect(() => centerResults({ ok: false, error: 'feature off' }, 1)).toThrow(/꺼져/);
    expect(centerResults({ ok: true, results: { i: 0, s: 204 } }, 1)).toEqual([{ i: 0, s: 204 }]);
    expect(centerResults({ ok: true, results: [{ i: 5, s: 204 }, { i: 0, s: 403, e: 'x' }] }, 1)).toEqual([{ i: 0, s: 403, e: 'x' }]);
    expect(() => centerResults({ ok: false, stage: 'off', error: 'feature off' }, 1)).toThrow(/아무것도 바꾸지 않음/);
    expect(() => centerResults({ ok: false, stage: 'run', error: 'boom' }, 1)).toThrow(/바뀌었는지 모릅니다/);
  });
  test('실행기로 보내는 비밀번호는 첫 로그인 때 꼭 바꾸게', () => {
    expect(forceFirstChange({ passwordProfile: { password: 'Aa1!xxxx', forceChangePasswordNextSignIn: false } })).toEqual({
      passwordProfile: { password: 'Aa1!xxxx', forceChangePasswordNextSignIn: true }
    });
    expect(forceFirstChange({ department: 'x' })).toEqual({ department: 'x' });
    expect(forceFirstChange(undefined)).toBeUndefined();
  });
  test('실행기가 막은 까닭은 한국어로', () => {
    expect(runnerRefusedText('runner refused: admin role')).toMatch(/관리자 역할/);
    expect(centerError(Object.assign(new Error('runner refused: dynamic group'), { status: 403 }))).toMatch(/동적/);
  });
});

const u = (upn: string, name: string, extra: Partial<ICUser> = {}): ICUser => ({ id: `00000000-0000-0000-0000-${String(Math.abs(hash(upn))).padStart(12, '0').slice(0, 12)}`, displayName: name, userPrincipalName: upn, accountEnabled: true, ...extra });
function hash(s: string): number {
  let h = 0;
  for (let i = 0; i < s.length; i++) h = (h * 31 + s.charCodeAt(i)) | 0;
  return h;
}

describe('졸업생 계정 정리', () => {
  const users = [
    u('27_10101@x.kr', '김가'),
    u('27_10102@x.kr', '김나'),
    u('27_20101@x.kr', '이다'),
    u('26_30101@x.kr', '박졸'),
    u('26_30102@x.kr', '이다'),
    u('25_30101@x.kr', '오래'),
    u('teacher@x.kr', '선생'),
    u('26_30103@x.kr', '동기', { onPremisesSyncEnabled: true })
  ];
  test('지금 앞자리보다 오래된 학생 계정만, 같은 이름 재학생 표시', () => {
    const r = gradCandidates(users, 2027, ['김가', '김나', '이다'], { v: 1, batches: [] });
    expect(r.prefix).toBe('27');
    expect(r.list.map((x) => x.user.userPrincipalName)).toEqual(['25_30101@x.kr', '26_30101@x.kr', '26_30102@x.kr']);
    expect(r.list.filter((x) => x.nameInRoster).map((x) => x.user.userPrincipalName)).toEqual(['26_30102@x.kr']);
  });
  test('지난 학년도 3학년은 likely, 지금 명단 주소는 inRoster, 지운 계정은 빠짐', () => {
    const r = gradCandidates(users, 2027, [], { v: 1, batches: [] }, ['26_30102@X.kr']);
    const by = (upn: string) => r.list.find((x) => x.user.userPrincipalName === upn)!;
    expect(by('26_30101@x.kr').likely).toBe(true);
    expect(by('25_30101@x.kr').likely).toBe(false);
    expect(by('26_30102@x.kr').inRoster).toBe(true);
    const gone = users[3].id;
    const r2 = gradCandidates(users, 2027, [], { v: 1, batches: [] }, [], { [gone]: { deletedAt: '2027-03-01' } });
    expect(r2.list.some((x) => x.user.id === gone)).toBe(false);
  });
  test('지운 계정은 진행 중 명단에서 빠져 다시 담을 수 있음', () => {
    const b = { id: 'b1', approvedBy: '관리', approvedByMail: 'a@x', approvedAt: '2026-12-12', blockOn: '2026-12-12', deleteOn: '2027-01-11' };
    const us = users.slice(3, 4).map((x) => ({ id: x.id, upn: x.userPrincipalName, name: x.displayName }));
    const f = addGradBatch({ v: 1, batches: [] }, { ...b, users: us });
    const st = { [us[0].id]: { deletedAt: 'x' } };
    expect(activeGradIds(f, st)).toEqual({});
    expect(addGradBatch(f, { ...b, id: 'b2', users: us }, st).batches.length).toBe(2);
  });
  test('학년 전환 전(모두 같은 앞자리)에는 후보 없음', () => {
    expect(gradCandidates([u('26_10101@x.kr', 'a'), u('26_30101@x.kr', 'b')], 2026, [], { v: 1, batches: [] }).list).toEqual([]);
  });
  test('날짜 규칙', () => {
    expect(gradDateProblem('2026-12-12', '2027-01-11', '2026-12-12')).toBeUndefined();
    expect(gradDateProblem('2026-12-11', '2027-01-11', '2026-12-12')).toMatch(/오늘/);
    expect(gradDateProblem('2026-12-12', '2026-12-10', '2026-12-12')).toMatch(/뒤/);
    expect(gradDateProblem('2026-12-12', '2026-12-15', '2026-12-12')).toMatch(/7일/);
    expect(kstDay(Date.parse('2026-12-11T16:00:00Z'))).toBe('2026-12-12');
  });
  test('묶음 더하기·빼기·취소', () => {
    const b = { id: 'b1', approvedBy: '관리', approvedByMail: 'a@x', approvedAt: '2026-12-12', blockOn: '2026-12-12', deleteOn: '2027-01-11' };
    const us = users.slice(3, 5).map((x) => ({ id: x.id, upn: x.userPrincipalName, name: x.displayName }));
    let f: IGradFile = addGradBatch({ v: 1, batches: [] }, { ...b, users: us });
    expect(Object.keys(activeGradIds(f)).length).toBe(2);
    expect(() => addGradBatch(f, { ...b, id: 'b2', users: us })).toThrow(/이미/);
    f = removeFromBatch(f, 'b1', us[0].id);
    expect(Object.keys(activeGradIds(f))).toEqual([us[1].id]);
    f = cancelBatch(f, 'b1', '관리', 'now');
    expect(activeGradIds(f)).toEqual({});
    const again = cleanGradFile(JSON.parse(JSON.stringify(f)));
    expect(again.batches[0].cancelled).toBe(true);
    expect(cleanGradFile({ batches: [{ blockOn: 'x', deleteOn: '2027-01-01', users: [] }] }).batches).toEqual([]);
  });
  test('상태 글', () => {
    const b = { id: 'b', approvedBy: '', approvedByMail: '', approvedAt: '', blockOn: '2026-12-20', deleteOn: '2027-01-20', users: [], removed: [] };
    expect(gradStateText(b, undefined, '2026-12-12')).toMatch(/12-20 막기/);
    expect(gradStateText(b, { blockedAt: 'x' }, '2026-12-21')).toMatch(/지움 예정/);
    expect(gradStateText(b, { deletedAt: '2027-01-20T00:00:00Z' }, '2027-01-21')).toMatch(/되살리기/);
    expect(gradStateText(b, { error: 'address changed since approval' }, '2027-01-21')).toMatch(/주소가 바뀌어/);
  });
});

describe('담임 권한 목표·학사력 파일', () => {
  test('명단·역할이 바뀌었을 때만 다시 씀(순서·대소문자 무시)', () => {
    const cls = [{ grade: 1, cls: 1, students: ['A@x', 'b@x'], teachers: ['t@x'] }];
    expect(auWantChanged(undefined, cls, 'r')).toBe(true);
    const cur = { v: 1 as const, roleId: 'r', classes: [{ grade: 1, cls: 1, students: ['b@x', 'a@x'], teachers: ['T@x'] }] };
    expect(auWantChanged(cur, cls, 'r')).toBe(false);
    expect(auWantChanged(cur, cls, 'r2')).toBe(true);
    expect(auWantChanged(cur, [{ ...cls[0], students: ['a@x'] }], 'r')).toBe(true);
  });
  test('실행기가 저장한 ICS 학사력.json 읽기', () => {
    const ics = ['BEGIN:VCALENDAR', 'BEGIN:VEVENT', 'DTSTART;VALUE=DATE:20270302', 'DTEND;VALUE=DATE:20270303', 'SUMMARY:입학식', 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
    const ev = storedEvents({ v: 1, source: 'runner', at: 'x', ics });
    expect(ev).toEqual([{ start: '2027-03-02', end: '2027-03-02', name: '입학식' }]);
  });
});

describe('2회차: 예약 늦음·졸업생 지울 날', () => {
  test('예약 간격 2배보다 결과가 오래되면 늦음', () => {
    const now = Date.parse('2026-12-20T00:00:00Z');
    const saved = '2026-12-01T00:00:00Z';
    expect(staleRun({ days: [0, 1, 2, 3, 4, 5, 6] }, saved, '2026-12-19T17:00:00Z', now)).toBe(false);
    expect(staleRun({ days: [0, 1, 2, 3, 4, 5, 6] }, saved, '2026-12-15T00:00:00Z', now)).toBe(true);
    expect(staleRun({ days: [1] }, saved, '2026-12-08T00:00:00Z', now)).toBe(false);
    expect(staleRun({ days: [1] }, '2026-12-19T12:00:00Z', undefined, now)).toBe(false);
    expect(staleRun({ days: [1] }, saved, undefined, now)).toBe(true);
  });
  test('막은 날에서 7일 뒤가 지우는 날보다 늦으면 그날로 표시', () => {
    const b = { id: 'b', approvedBy: '', approvedByMail: '', approvedAt: '', blockOn: '2026-12-01', deleteOn: '2026-12-08', users: [], removed: [] };
    expect(gradStateText(b, { blockedAt: '2026-12-12T01:00:00Z' }, '2026-12-12')).toMatch(/2026-12-19 지움 예정/);
    expect(gradStateText(b, { blockedAt: '2026-11-20T01:00:00Z' }, '2026-12-01')).toMatch(/2026-12-08 지움 예정/);
  });
});


describe('runbook 함수 이름', () => {
  // Windows PowerShell 5.1 기본 별칭(별칭이 함수보다 먼저 불림: 'Sp' 함수가 Set-ItemProperty로 불린 사고, 1.97.3)
  const ALIASES = (
    '% ? ac asnp cat cd chdir clc clear clhy cli clp cls clv cnsn compare copy cp cpi cpp curl cvpa dbp del diff dir dnsn ebp echo epal epcsv epsn erase etsn exsn fc fhx fl foreach ft fw ' +
    'gal gbp gc gci gcm gcs gdr ghy gi gjb gl gm gmo gp gps gpv group gsn gsnp gsv gu gv gwmi h history icm iex ihy ii ipal ipcsv ipmo ipsn irm ise iwmi iwr kill lp ls man md measure mi mount move mp mv nal ndr ni nmo npssc nsn nv ogv oh popd ps pushd pwd r rbp rcjb rcsn rd rdr ren ri rjb rm rmdir rmo rni rnp rp rsn rsnp rujb rv rvpa rwmi sajb sal saps sasv sbp sc select set shcm si sl sleep sls sort sp spjb spps spsv start sujb sv swmi tee trcm type wget where wjb write'
  ).split(' ');
  test('기본 별칭과 같은 이름의 함수가 없음', () => {
    const names = (graphRunbookScript().match(/^function ([A-Za-z-]+)/gm) || []).map((x) => x.slice(9).toLowerCase());
    expect(names.length).toBeGreaterThan(10);
    expect(names.filter((n) => ALIASES.indexOf(n) >= 0)).toEqual([]);
  });
});

describe('2.0.0 지도 당번 선생님 명단 맞추기', () => {
  test('당번표 연결 다듬기: 모양이 이상한 값은 버림, 비면 undefined', () => {
    expect(cleanDutyFiles(undefined)).toBeUndefined();
    expect(cleanDutyFiles({ chapel: { link: 'https://x/s', driveId: 'b!abc', itemId: '01AB' }, lunch: { link: 'http://x', driveId: 'd', itemId: 'i' }, 'bad key': {} })).toEqual({
      chapel: { link: 'https://x/s', driveId: 'b!abc', itemId: '01AB' }
    });
    expect(cleanTaskConfig({ dutyFiles: { gate: { link: 'https://x', driveId: "d'x", itemId: 'i' } } }).dutyFiles).toBeUndefined();
  });
  test('지도 당번 결과 한 줄: 멈춤·건너뜀·같은 이름이 보임', () => {
    expect(resultText('duty', { ok: true, kinds: 0 })).toContain('할 일이 없습니다');
    const t = resultText('duty', {
      ok: false,
      kinds: 3,
      changes: [{ kind: 'chapel', added: ['가', '나'], removed: ['다'], renamed: 0 }],
      held: [{ kind: 'lunch', removed: 9, before: 20 }],
      kindErrors: [{ kind: 'gate', error: 'no header' }],
      unresolved: ['김영수(t1@x)']
    });
    expect(t.startsWith('✖')).toBe(true);
    expect(t).toContain('경건반 2명 더함·1명 뺌');
    expect(t).toContain('많이 빠져도 맞추기');
    expect(t).toContain('못 한 지도: 정문지도');
    expect(t).toContain('같은 이름 선생님 1명');
    expect(resultText('duty', { ok: true, kinds: 1, skipped: [{ kind: 'chapel', why: 'empty' }] }).startsWith('△')).toBe(true);
  });
  test('옛 실행 프로그램에서는 지도 당번을 켜고 저장할 수 없음', () => {
    const c = cleanTaskConfig({ driveId: 'd', adminFolderId: 'a', settingsFolderId: 's', admins: ['a@x'], features: { duty: { on: true, days: [1], time: '05:30' } }, runbookVersion: 8 });
    expect(taskConfigProblems(c).join(' ')).toContain('자동 작업 다시 준비하기');
    expect(taskConfigProblems({ ...c, runbookVersion: 9 }).join(' ')).not.toContain('지도 당번');
  });
  test('링크 견주기: 설정 링크와 저장한 링크가 같으면 같은 글', () => {
    expect(dutyLinkSig({ lunch: ' https://a ', chapel: '' })).toBe(dutyLinkSig({ lunch: { link: 'https://a' } }));
    expect(dutyLinkSig({ lunch: 'https://a' })).not.toBe(dutyLinkSig({ lunch: { link: 'https://b' } }));
    expect(dutyLinkSig(undefined)).toBe('');
  });
  test('지도 하나 실패 까닭은 한국어로', () => {
    expect(dutyErrorText('group not found: t@x')).toContain('t@x');
    expect(dutyErrorText('link changed')).toContain('다시');
    expect(dutyErrorText('no header')).toContain('이름');
    expect(dutyErrorText('something weird')).not.toContain('weird');
    expect(dutyErrorText('same file: lunch')).toContain('같은 엑셀');
    expect(taskErrorText('unknown task')).toContain('자동 작업 다시 준비하기');
  });
  test('runbook에 지도 당번 작업·한글 상수(base64)·행 수가 들어감', () => {
    const t = graphRunbookScript();
    expect(t).toContain("'duty' { $res = Task-Duty $inp }");
    expect(t).toContain('$DUTY_ROWS = 300');
    expect(t).not.toContain('__K_');
    expect(t).not.toContain('__DUTY_ROWS__');
    expect(Array.from(t).every((ch) => ch.charCodeAt(0) < 128)).toBe(true);
  });
});

describe('2.3.2 학생 명단 맞추기(학적변동)', () => {
  const base = { driveId: 'd', adminFolderId: 'a', settingsFolderId: 's', admins: ['a@x'] };
  test('파일 id 다듬기: 명단은 시트 이름이 있어야, 모양이 이상하면 버림', () => {
    expect(cleanFileRef({ link: '', driveId: 'b!1', itemId: 'X1', sheet: '계정' }, true)).toEqual({ link: '', driveId: 'b!1', itemId: 'X1', sheet: '계정' });
    expect(cleanFileRef({ link: '', driveId: 'b!1', itemId: 'X1' }, true)).toBeUndefined();
    // 검토 2회차 Y5: 공백이 붙은 시트 이름도 그대로 둔다(실행기가 그 이름으로 열고, 견주기도 늘 같게)
    const sp = cleanFileRef({ link: '', driveId: 'b!1', itemId: 'X1', sheet: '학생 ' }, true);
    expect(sp).toEqual({ link: '', driveId: 'b!1', itemId: 'X1', sheet: '학생 ' });
    expect(rosterSig(sp, undefined)).toBe(rosterSig({ link: '', driveId: 'b!1', itemId: 'X1', sheet: '학생 ' }, undefined));
    expect(cleanFileRef({ link: '', driveId: 'b!1', itemId: 'X1', sheet: '  ' }, true)).toBeUndefined();
    expect(cleanFileRef({ link: '', driveId: 'b!1', itemId: 'X1', sheet: '  ' }, false)).toEqual({ link: '', driveId: 'b!1', itemId: 'X1' });
    expect(cleanFileRef({ link: 'http://x', driveId: 'b', itemId: 'i' }, false)).toBeUndefined();
    expect(cleanFileRef({ link: 'https://x/y', driveId: "b'", itemId: 'i' }, false)).toBeUndefined();
    const c = cleanTaskConfig({ rosterFile: { driveId: 'b', itemId: 'i', sheet: '계정' }, enrollFile: { link: 'https://x/e', driveId: 'b', itemId: 'j' } });
    expect(c.rosterFile && c.rosterFile.sheet).toBe('계정');
    expect(c.enrollFile && c.enrollFile.link).toBe('https://x/e');
    expect(c.features.roster.on).toBe(false);
    expect(c.features.roster.time).toBe('05:00');
  });
  test('켜면 새 실행 프로그램·두 파일이 있어야 저장', () => {
    const c = cleanTaskConfig({ ...base, features: { roster: { on: true, days: [1], time: '05:00' } }, runbookVersion: 9 });
    const p = taskConfigProblems(c).join(' ');
    expect(p).toContain('자동 작업 다시 준비하기');
    expect(p).toContain('학적변동 엑셀');
    const ok = cleanTaskConfig({ ...base, features: { roster: { on: true, days: [1], time: '05:00' } }, runbookVersion: ROSTER_RUNBOOK_VERSION, rosterFile: { driveId: 'b', itemId: 'i', sheet: '계정' }, enrollFile: { driveId: 'b', itemId: 'j' } });
    expect(taskConfigProblems(ok)).toEqual([]);
    expect(GRAPH_RUNBOOK_VERSION).toBeGreaterThanOrEqual(ROSTER_RUNBOOK_VERSION);
  });
  test('결과 글', () => {
    expect(resultText('roster', { ok: true, added: ['10430 최학생30'], removed: ['10428 김학생'], noAccount: [] })).toBe('✔ 명단에 넣음 1명 · 뺌 1명');
    expect(resultText('roster', { ok: true, added: [], removed: [], kept: 1 })).toContain('휴학');
    expect(resultText('roster', { ok: true, added: ['a'], removed: [], noAccount: ['a'] })).toMatch(/^△/);
    expect(resultText('roster', { ok: true, held: { adds: 3, removes: 12 } })).toContain('멈춤');
    expect(resultText('roster', { ok: true, noSheet: true, year: 2027 })).toContain('2027학년도');
    expect(resultText('roster', { ok: false, error: 'no roster header' })).toContain('머리글');
    expect(taskErrorText('no enroll file')).toContain('저장');
    expect(taskErrorText('write row: 423 locked')).toContain('고치는 중');
  });
  test('2.3.3 실패가 있으면 바꿀 것 없음으로 보이지 않고, 보호를 못 다시 걸면 알림', () => {
    const t = resultText('roster', { ok: false, added: [], removed: [], failed: ['10430 최학생30: insert row: 403'] });
    expect(t).not.toContain('바꿀 것 없음');
    expect(t).toBe('✖ 넣거나 빼지 못함 · 실패 1건');
    expect(resultText('roster', { ok: true, added: ['a'], removed: [], relockFailed: true })).toMatch(/^✖.*시트 보호를 다시 걸어/);
    expect(resultText('roster', { ok: true, added: [], removed: [] })).toBe('✔ 바꿀 것 없음(명단이 학적변동과 맞음)');
    expect(taskErrorText('roster sheet protected: 400 x')).toContain('암호');
  });
  test('2.3.3 runbook은 시트 보호를 잠깐 풀고 쓰기 뒤에 반드시 다시 건다', () => {
    const t = graphRunbookScript();
    expect(t).toContain('function Wb-Unlock(');
    expect(t).toContain('function Wb-Relock(');
    const body = t.slice(t.indexOf('function Task-Roster('), t.indexOf('# ---------------------------------------------------------------- center'));
    const unlock = body.indexOf('$lock = Wb-Unlock $rf $sh');
    expect(unlock).toBeGreaterThan(0);
    expect(body.indexOf("/delete')")).toBeGreaterThan(unlock);
    expect(body.indexOf("/insert')")).toBeGreaterThan(unlock);
    const fin = body.indexOf('} finally {');
    expect(fin).toBeGreaterThan(body.indexOf("'write row'"));
    expect(body.indexOf('Wb-Relock $rf $sh $lock')).toBeGreaterThan(fin);
    expect(GRAPH_RUNBOOK_VERSION).toBe(27);
    // 학번 칸: 텍스트(@) 서식이면 '를 붙이지 않는다(붙이면 '까지 글자로 남음). 줄을 넣은 뒤 그 칸 서식을 본다
    const ins = body.indexOf("/insert')");
    const fmt = body.indexOf("?$select=numberFormat");
    expect(fmt).toBeGreaterThan(ins);
    expect(body).toContain('if ($idText) { $vals += [string]$a.id } else { $vals += ("\'" + [string]$a.id) }');
    expect(ROSTER_RUNBOOK_VERSION).toBeLessThanOrEqual(GRAPH_RUNBOOK_VERSION);
  });
  test('통합 자료: 저장한 학생 파일과 견주기는 링크·드라이브·파일 id·시트 이름 모두', () => {
    const r = { link: '', driveId: 'b!1', itemId: 'X1', sheet: '학생' };
    const e = { link: 'https://x/e', driveId: 'b!1', itemId: 'E1' };
    expect(rosterSig(r, e)).toBe(rosterSig({ ...r }, { ...e }));
    expect(rosterSig({ ...r, itemId: 'X2' }, e)).not.toBe(rosterSig(r, e));
    expect(rosterSig({ ...r, sheet: '학생 ' }, e)).not.toBe(rosterSig(r, e));
    expect(rosterSig({ ...r, sheet: '계정' }, e)).not.toBe(rosterSig(r, e));
    expect(rosterSig({ ...r, driveId: 'b!2' }, e)).not.toBe(rosterSig(r, e));
    expect(rosterSig(r, undefined)).not.toBe(rosterSig(r, e));
  });
  test('통합 자료: runbook은 학번 칸을 글자로 쓰고, 빈 학년·반·번호는 학번으로 채움', () => {
    const t = graphRunbookScript();
    const body = t.slice(t.indexOf('function Roster-Rows('), t.indexOf('# ---------------------------------------------------------------- center'));
    expect(body).toContain("if ($t -eq $RW.id -and -not $f.ContainsKey('i')) { $f.i = $c }");
    expect(body).toContain('$vals += ("\'" + [string]$a.id)');
    expect(body).toContain("$sid.Substring(0, 1)");
  });
  test('runbook에 명단 작업과 낱말(base64)이 들어감', () => {
    const t = graphRunbookScript();
    expect(t).toContain("'roster' { $res = Task-Roster $inp }");
    expect(t).toContain("$known = @('au', 'folder', 'graduates', 'calendar', 'duty', 'roster', 'center', 'check')");
    const words = JSON.parse(RUNBOOK_TEXT.ROSTERWORDS);
    expect(words.inKinds).toEqual(['전입', '편입', '재입학']);
    expect(words.keepKinds).toEqual(['휴학']);
    expect(words.outKinds).toContain('자퇴');
    // 줄 지우기는 아래부터, 넣기·지우기는 줄 단위(다른 칸이 어긋나지 않게)
    expect(t).toContain("Descending = $true })) {");
    expect(t).toContain("/delete') @{ shift = 'Up' }");
    expect(t).toContain("/insert') @{ shift = 'Down' }");
  });
});

describe('실행기 화면: 학생 파일 견주기(검토 2회차 Y7)', () => {
  it('파일을 잠깐 열지 못하면 견주지 않아 바뀜 알림을 띄우지 않는다', () => {
    const ref = { link: 'https://x', driveId: 'd', itemId: 'i', sheet: '학생' };
    expect(liveRosterSig({ roster: ref, failed: true })).toBeUndefined();
    expect(liveRosterSig({ failed: true })).toBeUndefined();
    const sig = liveRosterSig({ roster: ref, enroll: { ...ref, itemId: 'e' } })!;
    expect(sig.roster).toBe(rosterSig(ref));
    expect(sig.enroll).toBe(rosterSig(undefined, { ...ref, itemId: 'e' }));
    expect(sig.roster).not.toBe(rosterSig({ ...ref, sheet: '학생 ' }));
  });
});
