import { AU_MARK, AU_SCOPES, IAuNow, IGraphLike, PASSWORD_SCOPES, ROLES, applyAu, auDescription, auName, checkPassword, loadAus, parseAuDescription, planAu, planIsEmpty, resetErrorText, resetPasswords, resolveIds, roleOf } from './classPassword';
import { TestGuard } from './testGuard';
import { wantFromData } from '../components/AdminPasswordAu';

// 1.75.0 담임 학생 비밀번호 초기화 + 반별 관리 단위: 오류 상황·회귀 테스트
const ROLE = ROLES[0].id;
const err = (status: number, message = ''): Error => Object.assign(new Error(message || String(status)), { status });

/** 기록하는 가짜 Graph */
function fakeGraph(handler: (m: string, p: string, b?: unknown) => unknown): IGraphLike & { calls: { m: string; p: string; b?: unknown; s?: string[] }[] } {
  const calls: { m: string; p: string; b?: unknown; s?: string[] }[] = [];
  return {
    calls,
    async call<T>(m: string, p: string, b?: unknown, _h?: Record<string, string>, s?: string[]): Promise<T> {
      calls.push({ m, p, b, s });
      return (await handler(m, p, b)) as T;
    }
  };
}

describe('비밀번호 규칙', () => {
  it.each([
    ['', '적어'],
    ['Ab1!', '8자'],
    ['abcdefgh', '3가지'],
    ['abcdefg1', '3가지'],
    ['ABCDEFG1', '3가지'],
    ['Abc def1!', '띄어쓰기'],
    ['대진Abc123!', '한글'],
    ['x'.repeat(257), '너무']
  ])('%s → 막음', (pw, w) => {
    expect(checkPassword(pw)).toContain(w);
  });
  it.each(['Daejin2027!', 'abcDEF12', 'abcd123!', 'ABCD123!', 'Abcdefg!'])('%s → 통과', (pw) => {
    expect(checkPassword(pw)).toBeUndefined();
  });
  it('계정 이름이 들어가면 막음', () => {
    expect(checkPassword('X27_20101x!', '27_20101@s.kr')).toContain('계정 이름');
    expect(checkPassword('Daejin2027!', '27_20101@s.kr')).toBeUndefined();
  });
  it('계정 이름이 너무 짧으면 검사하지 않음', () => {
    expect(checkPassword('Abc12345!', 'ab@s.kr')).toBeUndefined();
  });
});

describe('담임: 비밀번호 바꾸기', () => {
  it('PATCH passwordProfile + 최소 권한, 첫 로그인 변경', async () => {
    const g = fakeGraph(() => undefined);
    const r = await resetPasswords(g, [{ email: 'a@s.kr', name: '가' }], 'Daejin2027!', true);
    expect(r).toEqual([{ email: 'a@s.kr', name: '가', ok: true }]);
    expect(g.calls[0]).toEqual({ m: 'PATCH', p: '/users/a%40s.kr', b: { passwordProfile: { password: 'Daejin2027!', forceChangePasswordNextSignIn: true } }, s: PASSWORD_SCOPES });
  });
  it('첫 로그인 변경 끄기', async () => {
    const g = fakeGraph(() => undefined);
    await resetPasswords(g, [{ email: 'a@s.kr', name: '가' }], 'Daejin2027!', false);
    expect((g.calls[0].b as { passwordProfile: { forceChangePasswordNextSignIn: boolean } }).passwordProfile.forceChangePasswordNextSignIn).toBe(false);
  });
  it('한 명 실패해도 나머지는 계속, 순서 유지', async () => {
    const g = fakeGraph((m, p) => {
      if (p.indexOf('b%40') >= 0) throw err(403, 'Authorization_RequestDenied');
    });
    const list = ['a', 'b', 'c', 'd', 'e'].map((x) => ({ email: `${x}@s.kr`, name: x }));
    const r = await resetPasswords(g, list, 'Daejin2027!', true);
    expect(r.map((x) => x.name)).toEqual(['a', 'b', 'c', 'd', 'e']);
    expect(r.filter((x) => !x.ok).map((x) => x.name)).toEqual(['b']);
    expect(r[1].error).toContain('권한 맞추기');
  });
  it('계정 주소가 없으면 부르지 않고 실패', async () => {
    const g = fakeGraph(() => undefined);
    const r = await resetPasswords(g, [{ email: '', name: '가' }, { email: 'noat', name: '나' }], 'Daejin2027!', true);
    expect(g.calls).toHaveLength(0);
    expect(r.every((x) => !x.ok && x.error === '학생 계정 주소가 없습니다.')).toBe(true);
  });
  it('진행 표시가 끝까지 감', async () => {
    const g = fakeGraph(() => undefined);
    const steps: number[] = [];
    await resetPasswords(g, Array.from({ length: 30 }, (_, i) => ({ email: `s${i}@s.kr`, name: `${i}` })), 'Daejin2027!', true, (d) => steps.push(d));
    expect(steps).toHaveLength(30);
    expect(Math.max(...steps)).toBe(30);
  });
  it('동시에 3개까지만', async () => {
    let now = 0;
    let max = 0;
    const g = fakeGraph(async () => {
      now++;
      max = Math.max(max, now);
      await new Promise((resolve) => setTimeout(resolve, 2));
      now--;
    });
    await resetPasswords(g, Array.from({ length: 12 }, (_, i) => ({ email: `s${i}@s.kr`, name: `${i}` })), 'Daejin2027!', true);
    expect(max).toBeLessThanOrEqual(3);
  });
  it('빈 목록', async () => {
    expect(await resetPasswords(fakeGraph(() => undefined), [], 'Daejin2027!', true)).toEqual([]);
  });
  it.each([
    [err(403), '권한'],
    [err(400, 'Authorization_RequestDenied Insufficient privileges'), '권한'],
    [err(404), '찾지 못'],
    [err(400, 'The specified password does not comply with password complexity'), '규칙'],
    [err(429), '잠시'],
    [new Error('AADSTS65001: consent required'), '동의'],
    [err(500, '서버 오류'), '서버 오류']
  ])('오류 문구 %#', (e, w) => {
    expect(resetErrorText(e)).toContain(w);
  });
});

describe('관리 단위 설명', () => {
  it('만든 것을 다시 알아봄', () => {
    expect(parseAuDescription(auDescription(2, 10))).toEqual({ grade: 2, cls: 10 });
    expect(auName(1, 3)).toBe('학생 1학년 3반');
  });
  it.each([undefined, '', '학생 1-1', `${AU_MARK}`, `${AU_MARK} 4-1`, `${AU_MARK} 0-1`, `다른 설명 ${AU_MARK} 1-1`])('앱 표시가 없거나 잘못되면 무시 %#', (d) => {
    expect(parseAuDescription(d)).toBeUndefined();
  });
});

const au = (grade: number, cls: number, members: string[], roles: [string, string?][] = [], id = `AU${grade}${cls}`): IAuNow => ({
  id,
  grade,
  cls,
  members: members.map((m) => ({ id: `id-${m}`, upn: m })),
  roles: roles.map(([p, r], i) => ({ id: `RA-${id}-${i}`, principalId: `id-${p}`, roleDefinitionId: r || ROLE }))
});
const idsOf = (emails: string[], missing: string[] = []): { [e: string]: string | undefined } => {
  const o: { [e: string]: string | undefined } = {};
  emails.forEach((e) => (o[e] = missing.indexOf(e) >= 0 ? undefined : `id-${e}`));
  return o;
};

describe('관리 단위 맞추기 계획', () => {
  it('처음: 만들기 + 학생 모두 + 담임', () => {
    const p = planAu([{ grade: 1, cls: 1, students: ['a@s', 'b@s'], teachers: ['t@s'] }], [], idsOf(['a@s', 'b@s', 't@s']), ROLE);
    expect(p.totals).toEqual({ create: 1, add: 2, remove: 0, addRoles: 1, removeRoles: 0, missing: 0 });
  });
  it('다 맞으면 할 일 없음', () => {
    const p = planAu([{ grade: 1, cls: 1, students: ['a@s'], teachers: ['t@s'] }], [au(1, 1, ['a@s'], [['t@s']])], idsOf(['a@s', 't@s']), ROLE);
    expect(planIsEmpty(p)).toBe(true);
    expect(p.classes[0].keep).toBe(1);
  });
  it('진급: 다른 반으로 간 학생은 빼고 새 학생은 넣음', () => {
    const p = planAu([{ grade: 2, cls: 1, students: ['a@s', 'c@s'], teachers: [] }], [au(2, 1, ['a@s', 'b@s'])], idsOf(['a@s', 'c@s']), ROLE);
    expect(p.classes[0].addMembers.map((m) => m.upn)).toEqual(['c@s']);
    expect(p.classes[0].removeMembers.map((m) => m.upn)).toEqual(['b@s']);
  });
  it('담임이 바뀌면 옛 담임 권한을 거두고 새 담임에게 줌', () => {
    const p = planAu([{ grade: 1, cls: 1, students: [], teachers: ['new@s'] }], [au(1, 1, [], [['old@s']])], idsOf(['new@s', 'old@s']), ROLE);
    expect(p.classes[0].addRoles.map((r) => r.upn)).toEqual(['new@s']);
    expect(p.classes[0].removeRoles.map((r) => r.upn)).toEqual(['old@s']);
  });
  it('다른 역할 지정은 건드리지 않음', () => {
    const p = planAu([{ grade: 1, cls: 1, students: [], teachers: ['t@s'] }], [au(1, 1, [], [['x@s', 'OTHER'], ['t@s']])], idsOf(['t@s']), ROLE);
    expect(planIsEmpty(p)).toBe(true);
  });
  it('역할을 바꿔 고르면 새 역할을 주고 앱의 옛 역할은 거둠(넓은 역할이 남지 않게)', () => {
    const p = planAu([{ grade: 1, cls: 1, students: [], teachers: ['t@s'] }], [au(1, 1, [], [['t@s', ROLES[2].id]])], idsOf(['t@s']), ROLES[0].id);
    expect(p.totals.addRoles).toBe(1);
    expect(p.totals.removeRoles).toBe(1);
  });
  it('명단에 없는 반은 앱의 모든 역할을 거둠, 다른 역할은 그대로', () => {
    const p = planAu([], [au(1, 11, [], [['a@s', ROLES[1].id], ['b@s', 'OTHER']])], {}, ROLES[0].id);
    expect(p.totals.removeRoles).toBe(1);
  });
  it('명단이 빈 반은 학생을 빼지 않고 둠', () => {
    const p = planAu([{ grade: 1, cls: 1, students: [], teachers: [] }], [au(1, 1, ['a@s', 'b@s'])], {}, ROLE);
    expect(p.totals.remove).toBe(0);
    expect(p.classes[0].heldRemove).toBe(2);
  });
  it('계정을 못 찾은 학생이 있는 반은 빼기를 미룸', () => {
    const p = planAu([{ grade: 1, cls: 1, students: ['a@s', 'gone@s'], teachers: [] }], [au(1, 1, ['a@s', 'old@s'])], idsOf(['a@s', 'gone@s'], ['gone@s']), ROLE);
    expect(p.totals.remove).toBe(0);
    expect(p.classes[0].heldRemove).toBe(1);
  });
  it('같은 반 관리 단위가 둘이면 알려 줌', () => {
    const p = planAu([], [au(1, 1, [], [], 'A'), au(1, 1, [], [], 'B')], {}, ROLE);
    expect(p.duplicates).toEqual(['1-1']);
  });
  it('계정을 못 찾은 학생·담임은 따로 표시하고 넣지 않음', () => {
    const p = planAu([{ grade: 1, cls: 1, students: ['a@s', 'gone@s'], teachers: ['t@s'] }], [], idsOf(['a@s', 'gone@s', 't@s'], ['gone@s', 't@s']), ROLE);
    expect(p.classes[0].missingStudents).toEqual(['gone@s']);
    expect(p.classes[0].missingTeachers).toEqual(['t@s']);
    expect(p.totals.add).toBe(1);
    expect(p.totals.addRoles).toBe(0);
    expect(p.totals.missing).toBe(2);
  });
  it('대소문자·공백·중복 메일은 하나로', () => {
    const p = planAu([{ grade: 1, cls: 1, students: ['A@S', ' a@s ', 'a@s'], teachers: ['T@S', 't@s'] }], [], idsOf(['a@s', 't@s']), ROLE);
    expect(p.totals.add).toBe(1);
    expect(p.totals.addRoles).toBe(1);
  });
  it('빈 메일은 무시', () => {
    const p = planAu([{ grade: 1, cls: 1, students: ['', '  '], teachers: [''] }], [], {}, ROLE);
    expect(p.totals).toEqual({ create: 1, add: 0, remove: 0, addRoles: 0, removeRoles: 0, missing: 0 });
  });
  it('같은 반이 두 번 적혀도 한 번만', () => {
    const p = planAu(
      [
        { grade: 1, cls: 1, students: ['a@s'], teachers: [] },
        { grade: 1, cls: 1, students: ['b@s'], teachers: [] }
      ],
      [],
      idsOf(['a@s', 'b@s']),
      ROLE
    );
    expect(p.classes).toHaveLength(1);
  });
  it('같은 반 관리 단위가 둘이면 첫 것만 쓰고 둘째는 그대로', () => {
    const p = planAu([{ grade: 1, cls: 1, students: ['a@s'], teachers: [] }], [au(1, 1, ['a@s'], [], 'A'), au(1, 1, ['z@s'], [['x@s']], 'B')], idsOf(['a@s']), ROLE);
    expect(p.classes[0].auId).toBe('A');
    expect(p.orphans).toHaveLength(0);
    expect(planIsEmpty(p)).toBe(true);
  });
  it('명단에 없는 반(반 수가 줄어듦)은 담임 권한만 거둠, 학생은 그대로', () => {
    const p = planAu([{ grade: 1, cls: 1, students: [], teachers: [] }], [au(1, 1, []), au(1, 11, ['a@s'], [['t@s']])], idsOf(['t@s']), ROLE);
    expect(p.orphans).toHaveLength(1);
    expect(p.orphans[0].removeRoles).toHaveLength(1);
    expect(p.orphans[0].removeMembers).toHaveLength(0);
    expect(p.totals.removeRoles).toBe(1);
  });
  it('명단에 없는 반에 권한이 없으면 목록에 안 나옴', () => {
    const p = planAu([], [au(1, 11, ['a@s'])], {}, ROLE);
    expect(p.orphans).toHaveLength(0);
  });
  it('반 순서대로', () => {
    const p = planAu(
      [
        { grade: 2, cls: 1, students: [], teachers: [] },
        { grade: 1, cls: 10, students: [], teachers: [] },
        { grade: 1, cls: 2, students: [], teachers: [] }
      ],
      [],
      {},
      ROLE
    );
    expect(p.classes.map((c) => `${c.grade}-${c.cls}`)).toEqual(['1-2', '1-10', '2-1']);
  });
  it('한 학생이 두 반에 적혀 있으면 두 반 모두', () => {
    const p = planAu(
      [
        { grade: 1, cls: 1, students: ['a@s'], teachers: [] },
        { grade: 1, cls: 2, students: ['a@s'], teachers: [] }
      ],
      [],
      idsOf(['a@s']),
      ROLE
    );
    expect(p.totals.add).toBe(2);
  });
  it('담임 둘(같은 반)은 둘 다', () => {
    const p = planAu([{ grade: 1, cls: 1, students: [], teachers: ['t1@s', 't2@s'] }], [], idsOf(['t1@s', 't2@s']), ROLE);
    expect(p.totals.addRoles).toBe(2);
  });
  it('큰 학교(30반×30명) 새로 맞추기 수', () => {
    const want = [];
    const all: string[] = [];
    for (let g = 1; g <= 3; g++)
      for (let c = 1; c <= 10; c++) {
        const st = Array.from({ length: 30 }, (_, n) => `s${g}${c}-${n}@s`);
        st.forEach((x) => all.push(x));
        all.push(`t${g}${c}@s`);
        want.push({ grade: g, cls: c, students: st, teachers: [`t${g}${c}@s`] });
      }
    const p = planAu(want, [], idsOf(all), ROLE);
    expect(p.totals).toEqual({ create: 30, add: 900, remove: 0, addRoles: 30, removeRoles: 0, missing: 0 });
  });
  it('roleOf 기본은 비밀번호 관리자', () => {
    expect(roleOf(undefined).name).toBe('비밀번호 관리자');
    expect(roleOf('helpdesk').name).toBe('기술 지원 관리자');
    expect(roleOf('?').key).toBe('password');
  });
});

describe('관리 단위 맞추기 실행', () => {
  it('만들기 → 학생 넣기 → 담임 권한(범위 = 그 관리 단위)', async () => {
    const g = fakeGraph((m, p) => (m === 'POST' && p === '/directory/administrativeUnits' ? { id: 'NEW' } : undefined));
    const plan = planAu([{ grade: 1, cls: 1, students: ['a@s'], teachers: ['t@s'] }], [], idsOf(['a@s', 't@s']), ROLE);
    const r = await applyAu(g, plan);
    expect(r).toEqual({ ok: 3, failed: [] });
    expect(g.calls.map((c) => `${c.m} ${c.p}`)).toEqual([
      'POST /directory/administrativeUnits',
      'POST /directory/administrativeUnits/NEW/members/$ref',
      'POST /roleManagement/directory/roleAssignments'
    ]);
    expect(g.calls[0].b).toEqual({ displayName: '학생 1학년 1반', description: auDescription(1, 1) });
    expect(g.calls[1].b).toEqual({ '@odata.id': 'https://graph.microsoft.com/v1.0/directoryObjects/id-a@s' });
    expect(g.calls[2].b).toEqual({ roleDefinitionId: ROLE, principalId: 'id-t@s', directoryScopeId: '/administrativeUnits/NEW' });
    expect(g.calls.every((c) => c.s === AU_SCOPES)).toBe(true);
  });
  it('빼기·권한 거두기는 DELETE', async () => {
    const g = fakeGraph(() => undefined);
    const plan = planAu([{ grade: 1, cls: 1, students: ['a@s'], teachers: [] }], [au(1, 1, ['a@s', 'b@s'], [['old@s']])], idsOf(['a@s']), ROLE);
    await applyAu(g, plan);
    expect(g.calls.map((c) => `${c.m} ${c.p}`)).toEqual(['DELETE /directory/administrativeUnits/AU11/members/id-b@s/$ref', 'DELETE /roleManagement/directory/roleAssignments/RA-AU11-0']);
  });
  it('관리 단위를 못 만들면 그 반 나머지는 하지 않고 실패로', async () => {
    const g = fakeGraph((m, p) => {
      if (p === '/directory/administrativeUnits') throw err(403, 'Insufficient privileges');
    });
    const plan = planAu([{ grade: 1, cls: 1, students: ['a@s', 'b@s'], teachers: ['t@s'] }], [], idsOf(['a@s', 'b@s', 't@s']), ROLE);
    const steps: number[] = [];
    const r = await applyAu(g, plan, (d) => steps.push(d));
    expect(g.calls).toHaveLength(1);
    expect(r.ok).toBe(0);
    expect(r.failed).toHaveLength(2);
    expect(r.failed[1].what).toContain('3건');
    expect(steps[steps.length - 1]).toBe(4);
  });
  it('만들기 응답에 id가 없으면 실패', async () => {
    const g = fakeGraph(() => ({}));
    const plan = planAu([{ grade: 1, cls: 1, students: ['a@s'], teachers: [] }], [], idsOf(['a@s']), ROLE);
    const r = await applyAu(g, plan);
    expect(r.failed[0].error).toContain('번호');
  });
  it('한 학생 넣기 실패해도 계속', async () => {
    const g = fakeGraph((m, p, b) => {
      if (m === 'POST' && String((b as { '@odata.id'?: string })['@odata.id'] || '').indexOf('b@s') >= 0) throw err(400, '이미 있음');
    });
    const plan = planAu([{ grade: 1, cls: 1, students: ['a@s', 'b@s', 'c@s'], teachers: [] }], [au(1, 1, [])], idsOf(['a@s', 'b@s', 'c@s']), ROLE);
    const r = await applyAu(g, plan);
    expect(r.ok).toBe(2);
    expect(r.failed.map((f) => f.what)).toEqual(['1-1 학생 넣기 b@s']);
  });
  it('할 일이 없으면 부르지 않음', async () => {
    const g = fakeGraph(() => undefined);
    const plan = planAu([{ grade: 1, cls: 1, students: ['a@s'], teachers: [] }], [au(1, 1, ['a@s'])], idsOf(['a@s']), ROLE);
    expect(await applyAu(g, plan)).toEqual({ ok: 0, failed: [] });
    expect(g.calls).toHaveLength(0);
  });
  it('명단에 없는 반 권한 거두기도 함', async () => {
    const g = fakeGraph(() => undefined);
    const plan = planAu([], [au(3, 11, [], [['t@s']])], {}, ROLE);
    await applyAu(g, plan);
    expect(g.calls.map((c) => c.m)).toEqual(['DELETE']);
  });
});

describe('관리 단위 읽기', () => {
  it('앱이 만든 것만, 회원·역할·페이지 넘김', async () => {
    const g = fakeGraph((m, p) => {
      if (p.indexOf('/directory/administrativeUnits?') === 0)
        return {
          value: [
            { id: 'X', description: '다른 부서' },
            { id: 'B', description: auDescription(1, 2) },
            { id: 'A', description: auDescription(1, 1) }
          ]
        };
      if (p.indexOf('/directory/administrativeUnits/A/members') === 0) return { value: [{ id: '1', userPrincipalName: 'A@S' }], '@odata.nextLink': 'NEXT' };
      if (p === 'NEXT') return { value: [{ id: 'g', '@odata.type': '#microsoft.graph.group' }, { id: '2', mail: 'b@s' }] };
      if (p.indexOf('/directory/administrativeUnits/B/members') === 0) return { value: [] };
      if (p.indexOf('/roleManagement') === 0) return { value: p.indexOf('%2FA') >= 0 || p.indexOf('/A') >= 0 ? [{ id: 'r', principalId: 't', roleDefinitionId: ROLE }] : [] };
      throw err(404);
    });
    const r = await loadAus(g);
    expect(r.map((a) => a.id)).toEqual(['A', 'B']);
    expect(r[0].members).toEqual([
      { id: '1', upn: 'a@s' },
      { id: '2', upn: 'b@s' }
    ]);
    expect(r[0].roles).toHaveLength(1);
    expect(g.calls.every((c) => c.m === 'GET')).toBe(true);
  });
  it('계정 찾기: 404는 없음, 다른 오류는 멈춤', async () => {
    const g = fakeGraph((m, p) => {
      if (p.indexOf('gone') >= 0) throw err(404);
      return { id: `id:${decodeURIComponent(p.split('/')[2].split('?')[0])}` };
    });
    const r = await resolveIds(g, ['A@S', 'a@s', 'gone@s', 'bad', '']);
    expect(r).toEqual({ 'a@s': 'id:a@s', 'gone@s': undefined });
    const g2 = fakeGraph(() => {
      throw err(403);
    });
    await expect(resolveIds(g2, ['a@s'])).rejects.toMatchObject({ status: 403 });
  });
});

describe('명단 → 반별 할 일', () => {
  it('담임 메일 없는 반을 알려 주고, 계정 없는 학생은 뺌', () => {
    const r = wantFromData({
      students: [
        { grade: 1, cls: 1, num: 1, name: '가', email: 'a@s' },
        { grade: 1, cls: 1, num: 2, name: '나' }
      ],
      homerooms: [
        { grade: 1, cls: 1, teacherName: '김', teacherEmail: 'k@s' },
        { grade: 1, cls: 2, teacherName: '이' }
      ]
    });
    expect(r.want).toEqual([
      { grade: 1, cls: 1, students: ['a@s'], teachers: ['k@s'], blankEmail: 1 },
      { grade: 1, cls: 2, students: [], teachers: [], blankEmail: 0 }
    ]);
    expect(r.noTeacherMail).toEqual(['1-2 이']);
  });
});

describe('테스트 주소 안전장치', () => {
  const g = new TestGuard(async () => {
    throw err(404);
  });
  const G = 'https://graph.microsoft.com/v1.0';
  it('학생 비밀번호 바꾸기는 하지 않음', async () => {
    expect(await g.check('PATCH', `${G}/users/a%40s.kr`, { passwordProfile: { password: 'x' } })).toEqual({ kind: 'fake', value: undefined });
  });
  it('관리 단위 만들기는 가짜 id', async () => {
    const r = await g.check('POST', `${G}/directory/administrativeUnits`, { displayName: 'x' });
    expect(r.kind).toBe('fake');
    expect(String((r as { value: { id: string } }).value.id)).toMatch(/^test-/);
  });
  it.each([
    ['POST', '/directory/administrativeUnits/A/members/$ref'],
    ['DELETE', '/directory/administrativeUnits/A/members/1/$ref'],
    ['POST', '/roleManagement/directory/roleAssignments'],
    ['DELETE', '/roleManagement/directory/roleAssignments/R']
  ])('%s %s 는 하지 않음', async (m, p) => {
    expect((await g.check(m, `${G}${p}`, {})).kind).toBe('fake');
  });
});

describe('읽기 끊김', () => {
  it('다음 쪽이 끝없이 이어지면 멈추고 오류', async () => {
    const g = fakeGraph(() => ({ value: [], '@odata.nextLink': 'AGAIN' }));
    await expect(loadAus(g)).rejects.toThrow('끝까지');
  });
});

describe('계정 빈 학생', () => {
  it('명단에 계정이 빈 학생이 있으면 그 반 빼기를 미룸', () => {
    const p = planAu([{ grade: 1, cls: 1, students: ['a@s'], teachers: [], blankEmail: 1 }], [au(1, 1, ['a@s', 'b@s'])], idsOf(['a@s']), ROLE);
    expect(p.totals.remove).toBe(0);
    expect(p.classes[0].heldRemove).toBe(1);
  });
  it('같은 반 관리 단위가 둘이어도 둘째의 역할은 건드리지 않고 알려 줌', () => {
    const p = planAu([{ grade: 1, cls: 1, students: ['a@s'], teachers: [] }], [au(1, 1, ['a@s'], [], 'A'), au(1, 1, [], [['x@s']], 'B')], idsOf(['a@s']), ROLE);
    expect(p.duplicates).toEqual(['1-1']);
    expect(p.totals.removeRoles).toBe(0);
  });
});
