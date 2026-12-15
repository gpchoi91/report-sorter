import { ICGroup, ICRun, ICUser, newUserProblems } from './m365Center';
import {
  DELETE_WAIT_DAYS,
  IEaInput,
  IEaRow,
  actionable,
  aliasesOf,
  blockedAt,
  blockedSeenChanges,
  blockedSince,
  classGroup,
  classGroupsToCheck,
  enrollInIds,
  enrollKeys,
  enrollNotifyHtml,
  enrollTodo,
  latestRows,
  markKey,
  rowItemKey,
  notifyTargets,
  rosterCheck,
  studentDomain,
  studentNameFormat,
  studentPrefix,
  studentSku
} from './enrollAccounts';

const DAY = 24 * 60 * 60 * 1000;
const NOW = Date.parse('2026-06-10T03:00:00Z');
const u = (id: string, upn: string, name: string, x: Partial<ICUser> = {}): ICUser => ({ id, userPrincipalName: upn, displayName: name, accountEnabled: true, ...x });
const g = (id: string, name: string, x: Partial<ICGroup> = {}): ICGroup => ({ id, displayName: name, securityEnabled: true, mailEnabled: false, groupTypes: [], ...x });
const row = (kind: string, id: string, name: string, x: Partial<IEaRow> = {}): IEaRow => ({ kind, id, name, inDate: '', outDate: '', ...x });

const users: ICUser[] = [
  u('a', '26_10101@school.kr', '10101 김하나', { assignedLicenses: [{ skuId: 'STU' }] }),
  u('b', '26_20105@school.kr', '20105 이둘', { assignedLicenses: [{ skuId: 'STU' }] }),
  u('c', '26_20106@school.kr', '20106 박셋', { accountEnabled: false }),
  u('t', 'teacher@school.kr', '최선생', { assignedLicenses: [{ skuId: 'FAC' }] })
];
const groups: ICGroup[] = [g('g201', '2학년 1반', { mail: '201@school.kr', groupTypes: ['Unified'], mailEnabled: true }), g('g101', '1학년 1반')];
const base = (x: Partial<IEaInput> = {}): IEaInput => ({ rows: [], users, groups, runs: [], prefix: '26', domain: 'school.kr', nameFormat: 'idName', now: NOW, ...x });

describe('학적변동 계정: 학교 규칙 읽기', () => {
  it('주소 앞자리·도메인·표시 이름 형식·학생 라이선스를 지금 학생 계정에서 읽는다', () => {
    expect(studentPrefix(users, 2027)).toBe('26');
    expect(studentPrefix([], 2027)).toBe('27');
    expect(studentDomain(users, 'x.kr')).toBe('school.kr');
    expect(studentNameFormat(users)).toBe('idName');
    expect(studentNameFormat([u('a', '26_10101@s.kr', '김하나')])).toBe('name');
    expect(studentSku(users, [{ skuId: 'FAC', skuPartNumber: 'STANDARDWOFFPACK_FACULTY', enabled: 9, consumed: 1 }, { skuId: 'STU', skuPartNumber: 'STANDARDWOFFPACK_STUDENT', enabled: 9, consumed: 1 }])).toBe('STU');
  });
  it('반 그룹: 메일 주소가 반 모양(201@)인 그룹을 고르고, 메일 그룹이면 명령 안내', () => {
    expect(classGroup(groups, 2, 1).group!.id).toBe('g201');
    const dl = [g('d201', '2-1 반 메일', { mail: '201@school.kr', mailEnabled: true, securityEnabled: false })];
    const r = classGroup(dl, 2, 1);
    expect(r.group!.id).toBe('d201');
    expect(r.note).toMatch(/관리 센터/);
    expect(classGroup(groups, 3, 5).note).toMatch(/찾지 못했습니다/);
    const two = [g('x', '2학년 1반'), g('y', '2학년 1반 팀')];
    expect(classGroup(two, 2, 1).group).toBeUndefined();
  });
});

describe('학적변동 계정: 할 일 만들기', () => {
  it('전입: 계정이 없으면 26_학번 주소·반 그룹·표시 이름을 채운다', () => {
    const r = enrollTodo(base({ rows: [row('전입', '20128', '정넷', { inDate: '2026-06-01' })] }));
    expect(r).toHaveLength(1);
    expect(r[0]).toMatchObject({ action: 'create', local: '26_20128', display: '20128 정넷', groupId: 'g201', grade: 2, cls: 1, date: '2026-06-01' });
  });
  it('전입: 이미 계정이 있고 로그인 되면 할 일 없음, 막혀 있으면 풀기', () => {
    expect(enrollTodo(base({ rows: [row('전입', '20105', '이 둘')] }))).toHaveLength(0);
    const r = enrollTodo(base({ rows: [row('재입학', '20106', '박셋')] }));
    expect(r[0].action).toBe('unblock');
  });
  it('전입: 계정이 있어도 반 그룹(메일 그룹 포함) 회원이 아니면 반 그룹 넣기, 회원이면 할 일 없음(1.90.1)', () => {
    const rows = [row('전입', '20105', '이둘', { inDate: '2026-06-01' })];
    // 회원을 못 읽었으면(members 없음) 예전처럼 할 일 없음
    expect(enrollTodo(base({ rows }))).toHaveLength(0);
    const r = enrollTodo(base({ rows, members: { g201: ['x'] } }));
    expect(r).toHaveLength(1);
    expect(r[0]).toMatchObject({ action: 'group', groupId: 'g201' });
    expect(r[0].user!.id).toBe('b');
    expect(enrollTodo(base({ rows, members: { g201: ['b'] } }))).toHaveLength(0);
    // 메일 그룹 반 그룹도 같다
    const dl = [g('d201', '2-1 반 메일', { mail: '201@school.kr', mailEnabled: true, securityEnabled: false })];
    expect(enrollTodo(base({ rows, groups: dl, members: { d201: [] } }))[0]).toMatchObject({ action: 'group', groupId: 'd201' });
    // '이미 처리함'으로 표시하면 빠진다
    const k = `${markKey(rows[0])}#group`;
    expect(enrollTodo(base({ rows, members: { g201: [] }, done: [k] }))).toHaveLength(0);
    // 읽어 볼 그룹: 전입류 학생 반만
    expect(classGroupsToCheck([rows[0], row('전출', '10101', '김하나')], groups)).toEqual(['g201']);
  });
  it('지난 학년도에서 넘어온 줄은 막기·삭제·기다림만 남긴다(1.90.1)', () => {
    const r = enrollTodo(base({ rows: [row('전출', '10101', '김하나', { outDate: '2026-02-20', year: 2025 }), row('전입', '20128', '정넷', { inDate: '2026-02-01', year: 2025 })] }));
    expect(r).toHaveLength(1);
    expect(r[0]).toMatchObject({ action: 'block', year: 2025 });
  });
  it('지난 학년도 전출 뒤 재입학한 학생은 막으라고 하지 않는다(가장 나중 줄을 학년도부터 견줌)', () => {
    const rows = [row('전출', '10101', '김하나', { outDate: '2026-02-20', year: 2025, row: 80 }), row('재입학', '10101', '김하나', { row: 5 })];
    expect(enrollTodo(base({ rows }))).toHaveLength(0);
    // 날짜가 비어도 올해 줄이 이긴다
    expect(latestRows([row('휴학', '10101', '김하나', { year: 2025, row: 80 }), row('재입학', '10101', '김하나', { row: 5 })])['e:10101|김하나'].kind).toBe('재입학');
    // 날짜 없는 지난 학년도 줄의 표시 열쇠는 올해 같은 줄과 다르다
    expect(markKey(row('휴학', '10101', '김하나', { year: 2025 }))).not.toBe(markKey(row('휴학', '10101', '김하나')));
    expect(markKey(row('전출', '10101', '김하나', { outDate: '2026-02-20', year: 2025 }))).toBe(markKey(row('전출', '10101', '김하나', { outDate: '2026-02-20' })));
  });
  it('지난 학년도 전출 학생이 올해 새 학번으로 재입학했으면 막기 대신 확인 필요', () => {
    const rows = [row('전출', '10101', '김하나', { outDate: '2026-02-20', year: 2025, row: 80 }), row('재입학', '20107', '김하나', { row: 5 })];
    const r = enrollTodo(base({ rows })).filter((x) => x.id === '10101');
    expect(r[0].action).toBe('check');
    expect(r[0].problem).toMatch(/재입학/);
  });
  it('올해 전출 학생의 학번을 지난 학년도 전입생이 썼어도 올해 확인 필요는 그대로', () => {
    const rows = [row('전입', '20199', '옛학생', { inDate: '2025-09-01', year: 2025 }), row('전출', '20199', '새학생', { outDate: '2026-05-01' })];
    const us = users.concat([u('z', '26_20199@school.kr', '20199 엉뚱이')]);
    const r = enrollTodo(base({ rows, users: us })).filter((x) => x.name === '새학생');
    expect(r[0]).toMatchObject({ action: 'check' });
  });
  it('전입: 같은 주소를 다른 학생 계정이 쓰면 만들지 않고 확인 필요', () => {
    const r = enrollTodo(base({ rows: [row('전입', '20105', '새학생')] }));
    expect(r[0].action).toBe('check');
    expect(r[0].problem).toMatch(/이둘|20105 이둘/);
  });
  it('학번이 5자리가 아니면(전입·전출 모두) 확인 필요, 같은 이름 계정을 알려 줌', () => {
    const r = enrollTodo(base({ rows: [row('전입', '2128', '가'), row('전출', 'x', '김하나')] }));
    expect(r.map((x) => x.action)).toEqual(['check', 'check']);
    expect(r[1].problem).toMatch(/26_10101/);
  });
  it('모르는 구분(복학·퇴학·오타)은 막기·삭제로 가지 않고 확인 필요', () => {
    const r = enrollTodo(base({ rows: [row('퇴학', '10101', '김하나', { outDate: '2026-06-01' })] }));
    expect(r).toHaveLength(1);
    expect(r[0].action).toBe('check');
    expect(r[0].problem).toMatch(/구분/);
  });
  it('날짜를 못 읽으면 확인 필요, 전출일이 아직이면 기다림', () => {
    let r = enrollTodo(base({ rows: [row('전출', '10101', '김하나', { outDate: '3월2일' })] }));
    expect(r[0].action).toBe('check');
    r = enrollTodo(base({ rows: [row('전출', '10101', '김하나', { outDate: '2026-07-01' })] }));
    expect(r[0].action).toBe('wait');
    expect(actionable(r)).toHaveLength(0);
  });
  it('전출한 학생의 학번을 전입생이 받으면 두 학생 모두 할 일(앞 학생 막기 + 새 학생은 주소 겹침 확인)', () => {
    const r = enrollTodo(base({ rows: [row('전출', '20105', '이둘', { outDate: '2026-05-01', row: 3 }), row('전입', '20105', '새학생', { inDate: '2026-05-02', row: 4 })] }));
    expect(r.map((x) => [x.name, x.action]).sort()).toEqual([
      ['새학생', 'check'],
      ['이둘', 'block']
    ]);
  });
  it('휴학 뒤 관리센터에서 로그인을 풀었으면(복학) 다시 막자고 하지 않음', () => {
    const allow: ICRun = {
      at: '2026-06-05T00:00:00.000Z',
      by: 'a',
      byMail: 'a@s',
      kind: 'change',
      summary: '',
      status: 'done',
      rows: [{ userId: 'b', name: '이둘', upn: '26_20105@school.kr', steps: [{ kind: 'signIn', label: '로그인 풀기', after: '로그인 됨', result: 'ok' }] }]
    };
    expect(enrollTodo(base({ rows: [row('휴학', '20105', '이둘', { outDate: '2026-05-01' })] }))[0].action).toBe('hold');
    expect(enrollTodo(base({ rows: [row('휴학', '20105', '이둘', { outDate: '2026-05-01' })], runs: [allow] }))).toHaveLength(0);
  });
  it('전출·자퇴: 로그인 되면 막기, 휴학은 막기만', () => {
    const r = enrollTodo(base({ rows: [row('전출', '10101', '김하나', { outDate: '2026-06-01' }), row('휴학', '20105', '이둘', { outDate: '2026-06-01' })] }));
    expect(r.map((x) => [x.id, x.action])).toEqual([
      ['10101', 'block'],
      ['20105', 'hold']
    ]);
  });
  it('전출: 막혔지만 라이선스가 남아 있으면 다시 회수', () => {
    const us = users.map((x) => (x.id === 'c' ? { ...x, assignedLicenses: [{ skuId: 'STU' }] } : x));
    expect(enrollTodo(base({ users: us, rows: [row('자퇴', '20106', '박셋', { outDate: '2026-06-01' })] }))[0].action).toBe('block');
  });
  it('전출: 막은 날(관리센터 기록, 없으면 전출일자)부터 30일 뒤 삭제', () => {
    const run = (at: string, rolled?: boolean): ICRun => ({
      at,
      by: 'a',
      byMail: 'a@s',
      kind: 'change',
      summary: '',
      status: 'done',
      rolledBackAt: rolled ? at : undefined,
      rows: [{ userId: 'c', name: '박셋', upn: '26_20106@school.kr', steps: [{ kind: 'signIn', label: '로그인 막기', after: '막힘', result: 'ok' }] }]
    });
    const recent = new Date(NOW - 5 * DAY).toISOString();
    let r = enrollTodo(base({ rows: [row('전출', '20106', '박셋', { outDate: '2026-01-01' })], runs: [run(recent)] }));
    expect(r[0].action).toBe('wait');
    expect(r[0].deleteFrom).toBe(new Date(NOW + (DELETE_WAIT_DAYS - 5) * DAY).toISOString().slice(0, 10));
    // 되돌린 기록은 막은 날이 아님 → 막은 날을 모르면 전출일로 앞당기지 않고 삭제를 미룬다(E-6)
    r = enrollTodo(base({ rows: [row('전출', '20106', '박셋', { outDate: '2026-01-01' })], runs: [run(recent, true)] }));
    expect(r[0].action).toBe('wait');
    expect(r[0].blockUnknown).toBe(true);
    expect(r[0].deleteFrom).toBeUndefined();
    // 표시 파일에 남긴 막은 날이 30일 넘었으면 삭제
    r = enrollTodo(base({ rows: [row('전출', '20106', '박셋', { outDate: '2026-01-01' })], runs: [run(recent, true)], blockedSeen: { c: '2026-02-01T00:00:00.000Z' } }));
    expect(r[0].action).toBe('delete');
    expect(blockedAt([run(recent)], 'c')).toBe(recent);
    expect(actionable(enrollTodo(base({ rows: [row('전출', '20106', '박셋', { outDate: '2026-01-01' })], runs: [run(recent)] })))).toHaveLength(0);
    // 휴학으로 오래전에 막아 둔 학생이 전출하면 30일은 전출일부터
    const old = run('2026-01-01T00:00:00.000Z');
    r = enrollTodo(base({ rows: [row('전출', '20106', '박셋', { outDate: '2026-06-01' })], runs: [old] }));
    expect(r[0].action).toBe('wait');
    expect(r[0].deleteFrom).toBe('2026-07-01');
  });
  it('같은 학번은 가장 나중 기록만(전출 뒤 재입학)', () => {
    const r = enrollTodo(base({ rows: [row('전출', '20106', '박셋', { outDate: '2026-03-10', row: 3 }), row('재입학', '20106', '박셋', { inDate: '2026-05-01', row: 4 })] }));
    expect(r[0].action).toBe('unblock');
  });
  it('전출: 계정 이름이 기록과 다르면 확인 필요(다른 학생 계정을 막지 않음)', () => {
    const r = enrollTodo(base({ rows: [row('전출', '10101', '홍길동', { outDate: '2026-06-01' })] }));
    expect(r[0].action).toBe('check');
    expect(r[0].problem).toMatch(/다릅니다/);
  });
  it('만들기 검사: 학번 주소도 계정 만들기 탭에서 만들 수 있다(1.97.3)', () => {
    const o = { domain: 'school.kr', licenses: [], groups: [], password: { mode: 'random' as const, force: true } };
    const n = [{ name: '정넷', local: '26_20128' }];
    expect(newUserProblems(n, o, users, [])[0]).toBeUndefined();
    expect(newUserProblems(n, { ...o, student: true }, users, [])[0]).toBeUndefined();
  });
});

describe('학적변동 계정: 명단 맞춰 보기', () => {
  it('명단에 없는 계정, 계정 없는 학생, 반 그룹에 빠진 학생', () => {
    const students = [
      { grade: 1, cls: 1, num: 1, name: '김하나' },
      { grade: 2, cls: 1, num: 28, name: '정넷' },
      { grade: 2, cls: 1, num: 6, name: '박셋' }
    ];
    const r = rosterCheck(students, base(), { g101: [], g201: [] }, []);
    expect(r.missing.map((x) => [x.id, x.action])).toEqual([
      ['20106', 'unblock'],
      ['20128', 'create']
    ]);
    expect(r.extra.map((x) => x.user.id)).toEqual(['b']);
    // 반 그룹 메일 같은 3자리 주소 계정은 학생으로 보지 않음
    const r3 = rosterCheck(students, base({ users: users.concat([u('m', '26_101@school.kr', '1학년 1반')]) }), {}, []);
    expect(r3.extra.map((x) => x.user.id)).toEqual(['b']);
    expect(r.wrongGroup.map((x) => x.user.id)).toEqual(['a']);
    // 학적변동 할 일에 이미 있는 학번은 빼고, 읽지 않은 그룹은 판단하지 않음
    const r2 = rosterCheck(students, base(), {}, ['20128|정넷']);
    expect(r2.missing.map((x) => x.id)).toEqual(['20106']);
    expect(r2.wrongGroup).toHaveLength(0);
  });
});

describe('학적변동 계정: 알림', () => {
  it('담당자(없으면 관리자)에게, 나는 빼고', () => {
    expect(notifyTargets([{ email: 'M@s.kr' }, { email: 'me@s.kr' }], [{ email: 'adm@s.kr' }], 'ME@s.kr')).toEqual(['m@s.kr']);
    expect(notifyTargets([], [{ email: 'adm@s.kr' }], 'me@s.kr')).toEqual(['adm@s.kr']);
  });
  it('채팅 글: 반·이름·할 일·바로가기(글자는 이스케이프)', () => {
    const h = enrollNotifyHtml({ kind: '전입', id: '20128', name: '<정넷>' }, 'https://x/?feature=m365:enroll');
    expect(h).toMatch(/2학년 1반 &lt;정넷&gt;\(20128\)/);
    expect(h).toMatch(/계정을 만들어/);
    expect(h).toMatch(/href="https:\/\/x\//);
    expect(enrollNotifyHtml({ kind: '휴학', id: '20128', name: 'a' })).toMatch(/로그인을 막아/);
  });
});

describe('학적변동 계정: 2회차 검토 회귀', () => {
  it('한국 날짜 기준: 오늘(KST) 전출은 아침 9시 전에도 바로 막기', () => {
    const early = Date.parse('2026-06-09T16:00:00Z'); // 6월 10일 01시(KST)
    const r = enrollTodo(base({ now: early, rows: [row('전출', '20105', '이둘', { outDate: '2026-06-10' })] }));
    expect(r[0].action).toBe('block');
  });
  it('날짜를 못 읽는 줄은 날짜로 이기지 못하고 행 순서로 정한다', () => {
    const r = enrollTodo(base({ rows: [row('전출', '20105', '이둘', { outDate: '2026.03.02.', row: 2 }), row('재입학', '20105', '이둘', { inDate: '2026-05-01', row: 3 })] }));
    expect(r).toHaveLength(0);
    const r2 = enrollTodo(base({ rows: [row('전출', '20105', '이둘', { outDate: '2026-03-02', row: 2 }), row('재입학', '20105', '이둘', { inDate: '', row: 3 })] }));
    expect(r2).toHaveLength(0);
  });
  it('전출 학생 학번을 받은 전입생 계정이 있으면 옛 전출 줄은 묻지 않음', () => {
    const us = [u('n', '26_20105@school.kr', '20105 새학생')];
    const r = enrollTodo(base({ users: us, rows: [row('전출', '20105', '이둘', { outDate: '2026-03-02', row: 2 }), row('전입', '20105', '새학생', { inDate: '2026-04-01', row: 3 })] }));
    expect(r).toHaveLength(0);
  });
  it('관리센터에서 지운 전출 계정은 같은 이름 다른 학생이 있어도 다시 묻지 않음', () => {
    const run = { at: '2026-05-01T00:00:00Z', by: '관', byMail: 'a@s', kind: 'change', summary: '', status: 'done', rows: [{ userId: 'old', name: '김하나', upn: '26_10109@school.kr', steps: [{ kind: 'delete', label: '계정 삭제', result: 'ok' }] }] } as unknown as ICRun;
    const rows = [row('전출', '10109', '김하나', { outDate: '2026-03-02' })];
    expect(enrollTodo(base({ rows })).map((x) => x.action)).toEqual(['check']);
    expect(enrollTodo(base({ rows, runs: [run] }))).toHaveLength(0);
  });
  it('명단 맞춰 보기: 학번이 같아도 다른 학생이면 빼지 않고, 방금 전입한 학번은 막기 후보에서 뺌', () => {
    const students = [{ grade: 2, cls: 1, num: 28, name: '정넷' }];
    const rows = [row('전출', '20128', '옛학생', { outDate: '2026-03-02' })];
    expect(enrollKeys(rows)).toEqual(['20128|옛학생']);
    expect(rosterCheck(students, base(), {}, enrollKeys(rows)).missing.map((x) => x.id)).toEqual(['20128']);
    const us = users.concat([u('z', '26_30101@school.kr', '30101 전입생')]);
    const inRows = [row('전입', '30101', '전입생', { inDate: '2026-06-01' })];
    expect(enrollInIds(inRows)).toEqual(['30101']);
    expect(rosterCheck(students, base({ users: us }), {}, [], []).extra.map((x) => x.user.id)).toContain('z');
    expect(rosterCheck(students, base({ users: us }), {}, [], enrollInIds(inRows)).extra.map((x) => x.user.id)).not.toContain('z');
  });
});

describe('학적변동 계정: 이미 처리함 표시(1.90.0)', () => {
  it('표시한 줄은 할 일에서 빠지고, 같은 학생의 다른 학적변동 줄은 그대로', () => {
    const a = row('전입', '20128', '정넷', { inDate: '2026-06-01', row: 2 });
    expect(enrollTodo(base({ rows: [a] }))).toHaveLength(1);
    expect(enrollTodo(base({ rows: [a], done: [markKey(a)] }))).toHaveLength(1); // 단계 없이 줄만으로는 빼지 않음
    expect(enrollTodo(base({ rows: [a], done: [`${markKey(a)}#create`] }))).toHaveLength(0);
    // 날짜가 다른 줄(다른 학적변동)은 같은 표시로 빠지지 않음
    const b = { ...a, inDate: '2026-07-01' };
    expect(markKey(b)).not.toBe(markKey(a));
    expect(enrollTodo(base({ rows: [b], done: [`${markKey(a)}#create`] }))).toHaveLength(1);
    // 학번이 잘못된 줄(확인 필요)도 표시로 뺄 수 있음
    const bad = row('전입', '2128', '정넷', { inDate: '2026-06-01', row: 3 });
    expect(enrollTodo(base({ rows: [bad] }))).toHaveLength(1);
    expect(enrollTodo(base({ rows: [bad], done: [`${markKey(bad)}#check`] }))).toHaveLength(0);
  });
  it('가장 나중 줄을 표시해도 앞 줄(전입)이 되살아나지 않음', () => {
    const inn = row('전입', '20105', '이둘', { inDate: '2026-03-02', row: 2 });
    const out = row('전출', '20105', '이둘', { outDate: '2026-05-02', row: 5 });
    const r = enrollTodo(base({ rows: [inn, out] }));
    expect(r.map((x) => x.action)).toEqual(['block']);
    expect(enrollTodo(base({ rows: [inn, out], done: [`${markKey(out)}#block`] }))).toHaveLength(0);
  });
  it('막기를 표시해도 다음 단계(30일 뒤 삭제)는 다시 뜸', () => {
    const out = row('전출', '20106', '박셋', { outDate: '2026-03-02', row: 5 });
    const r = enrollTodo(base({ rows: [out], done: [`${markKey(out)}#block`], blockedSeen: { c: '2026-03-02T00:00:00.000Z' } }));
    expect(r.map((x) => x.action)).toEqual(['delete']);
  });
  it('목록 열쇠와 학생마다 가장 나중 줄', () => {
    const r1 = row('전출', '20105', '이둘', { outDate: '2026-03-02', row: 2 });
    const r2 = row('재입학', '20105', '이둘', { inDate: '2026-05-01', row: 3 });
    expect(rowItemKey(r1)).toBe(rowItemKey(r2));
    expect(rowItemKey(row('모름', '20105', '이둘', { row: 4 }))).toMatch(/^bad:/);
    const last = latestRows([r1, r2]);
    expect(last[rowItemKey(r1)].row).toBe(3);
    const items = enrollTodo(base({ rows: [row('전입', '20128', '정넷', { inDate: '2026-06-01', row: 2 })] }));
    expect(items[0].key).toBe(rowItemKey(row('전입', '20128', '정넷', { row: 9 })));
  });
});

describe('학적변동 계정: 다른 주소로 만든 계정(2회차 검토)', () => {
  it('표시에 적힌 주소로 만든 전입생이 전출하면 그 계정을 막자고 함', () => {
    const us = users.concat([u('h', 'hong1@school.kr', '홍길동')]);
    const inn = row('전입', '20130', '홍길동', { inDate: '2026-03-02', row: 2 });
    const out = row('전출', '20130', '홍길동', { outDate: '2026-05-02', row: 3 });
    expect(enrollTodo(base({ users: us, rows: [inn, out] }))).toHaveLength(0);
    // 학생 계정 모양이 아닌 주소(선생님·관리자일 수 있음)는 별칭으로 믿지 않는다(E-5)
    const marks = { [`${markKey(inn)}#create`]: { upn: 'hong1@school.kr' } };
    expect(aliasesOf(marks)).toEqual({});
    expect(enrollTodo(base({ users: us, rows: [inn, out], aliases: { '20130|홍길동': 'hong1@school.kr' } }))).toHaveLength(0);
    // 학생 계정 모양 주소(지난 학년도 앞자리 등)는 그대로
    const us2 = users.concat([u('h', '25_20130@school.kr', '홍길동')]);
    const marks2 = { [`${markKey(inn)}#create`]: { upn: '25_20130@school.kr' } };
    expect(aliasesOf(marks2)).toEqual({ '20130|홍길동': '25_20130@school.kr' });
    const r = enrollTodo(base({ users: us2, rows: [inn, out], aliases: aliasesOf(marks2) }));
    expect(r.map((x) => [x.action, x.user && x.user.id])).toEqual([['block', 'h']]);
  });
  it('E-5: 표시 파일에 선생님 주소를 심어도 선생님 계정이 막기·삭제 대상이 되지 않는다', () => {
    const out = row('전출', '20199', '최선생', { outDate: '2026-05-02', row: 3 });
    const r = enrollTodo(base({ rows: [out], aliases: { '20199|최선생': 'teacher@school.kr' } }));
    expect(r.filter((x) => x.user && x.user.id === 't')).toHaveLength(0);
  });
});

describe('E-6 막은 날을 표시 파일에 따로 남긴다(관리센터 기록이 잘려도)', () => {
  const blockRun = (at: string, after: string = '막힘'): ICRun => ({
    at,
    by: 'a',
    byMail: 'a@s',
    kind: 'change',
    summary: '',
    status: 'done',
    rows: [{ userId: 'c', name: '박셋', upn: '26_20106@school.kr', steps: [{ kind: 'signIn', label: '로그인', after, result: 'ok' }] }]
  });
  const out = row('전출', '20106', '박셋', { outDate: '2026-01-01' });
  it('기록도 남긴 날도 없으면 전출일로 앞당겨 지우지 않는다', () => {
    const r = enrollTodo(base({ rows: [out] }));
    expect(r[0].action).toBe('wait');
    expect(r[0].blockUnknown).toBe(true);
  });
  it('기록과 남긴 날 중 늦은 날부터 30일', () => {
    expect(blockedSince({ runs: [blockRun('2026-06-01T00:00:00.000Z')], blockedSeen: { c: '2026-05-01T00:00:00.000Z' } }, 'c')).toBe('2026-06-01T00:00:00.000Z');
    expect(blockedSince({ runs: [blockRun('2026-04-01T00:00:00.000Z')], blockedSeen: { c: '2026-05-01T00:00:00.000Z' } }, 'c')).toBe('2026-05-01T00:00:00.000Z');
    // 남긴 날 뒤에 앱으로 푼 기록이 있으면 옛 막기라 버림
    expect(blockedSince({ runs: [blockRun('2026-05-10T00:00:00.000Z', '로그인 됨')], blockedSeen: { c: '2026-05-01T00:00:00.000Z' } }, 'c')).toBeUndefined();
    const r = enrollTodo(base({ rows: [out], blockedSeen: { c: new Date(NOW - 10 * DAY).toISOString() } }));
    expect(r[0].action).toBe('wait');
    expect(r[0].deleteFrom).toBe(new Date(NOW + (DELETE_WAIT_DAYS - 10) * DAY).toISOString().slice(0, 10));
  });
  it('남길 것: 기록의 막은 날(잘리기 전에), 없으면 지금. 다시 로그인되는 계정은 지운다', () => {
    const nowIso = new Date(NOW).toISOString();
    const runs = [blockRun('2026-06-01T00:00:00.000Z')];
    let items = enrollTodo(base({ rows: [out], runs }));
    expect(blockedSeenChanges(items, { runs, users, blockedSeen: {} }, nowIso)).toEqual({ add: { c: '2026-06-01T00:00:00.000Z' }, remove: [] });
    items = enrollTodo(base({ rows: [out] }));
    expect(blockedSeenChanges(items, { runs: [], users, blockedSeen: {} }, nowIso)).toEqual({ add: { c: nowIso }, remove: [] });
    // 이미 남긴 날은 그대로(앞당기거나 늦추지 않음)
    expect(blockedSeenChanges(items, { runs: [], users, blockedSeen: { c: '2026-05-01T00:00:00.000Z' } }, nowIso)).toEqual({ add: {}, remove: [] });
    // 다시 로그인되는 계정(a)의 남긴 날은 지움
    expect(blockedSeenChanges([], { runs: [], users, blockedSeen: { a: '2026-05-01T00:00:00.000Z' } }, nowIso)).toEqual({ add: {}, remove: ['a'] });
  });
});
