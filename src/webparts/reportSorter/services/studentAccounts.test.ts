import { IStudent } from './classify';
import { INyStudent } from './newYear';
import {
  IDirStudent,
  ISaGroup,
  ISaPlanInput,
  buildPlan,
  classOfGroupName,
  displayNameOf,
  groupEditable,
  guessDomain,
  guessNameFormat,
  hasPrevColumns,
  idOfUpn,
  matchGroups,
  passwordProblem,
  planCounts,
  renameDisplay,
  restrictPlan,
  skuLabel,
  sortSkus,
  rosterLooksNew,
  targetUpn
} from './studentAccounts';
import { ISaDeps, ISaHistory, SaCall, applySaPlan, createBody, itemsOf, othersRunning, pushRun, resultRows, rollbackSaRun, rollbackTargetRun } from './studentAccountsApply';

// 학생 계정(M365) 학년 전환: 미리 보기·바꾸기·되돌리기 오류 상황(회귀 테스트)

const D = 'daejin.sen.hs.kr';
const pad = (n: number): string => String(n).padStart(2, '0');
const ny = (g: number, c: number, n: number, name: string, raw: { [k: string]: string } = {}, email?: string, row = 2): INyStudent => ({
  grade: g,
  cls: c,
  num: n,
  name,
  id: `${g}${pad(c)}${pad(n)}`,
  email,
  row,
  raw
});
const cur = (g: number, c: number, n: number, name: string, yy = 26): IStudent => ({ grade: g, cls: c, num: n, name, email: `${yy}_${g}${pad(c)}${pad(n)}@${D}` });
const dirOf = (s: IStudent, id?: string): IDirStudent => ({ id: id || `u-${s.email}`, userPrincipalName: s.email as string, displayName: s.name });
const grp = (name: string, extra: Partial<ISaGroup> = {}): ISaGroup => ({ id: `g-${name}`, displayName: name, securityEnabled: true, mailEnabled: false, groupTypes: [], ...extra });

function input(over: Partial<ISaPlanInput>): ISaPlanInput {
  return { year: 2027, domain: D, nameFormat: 'name', list: [], current: [], dir: [], groupOf: {}, members: {}, acceptByName: true, ...over };
}

describe('그룹 이름 알아보기', () => {
  test.each([
    ['1학년 1반', 1, 1],
    ['2학년 10반', 2, 10],
    ['3학년 05반', 3, 5],
    ['1-1', 1, 1],
    ['2-10반', 2, 10],
    ['2026 1학년 3반', 1, 3],
    ['대진고 3_7', 3, 7]
  ])('%s → %i-%i', (n, g, c) => expect(classOfGroupName(n)).toEqual({ grade: g, cls: c }));
  test.each(['교직원', '2026-1', '4학년 1반', '1학년 0반', '1-25', '10101', ''])('%s는 반 그룹 아님', (n) => expect(classOfGroupName(n)).toBeUndefined());
  test('한 반에 그룹 둘이면 둘 다 후보', () => {
    const m = matchGroups([grp('1학년 1반'), grp('1-1'), grp('1학년 2반')]);
    expect(m['1-1'].length).toBe(2);
    expect(m['1-2'].length).toBe(1);
  });
  test('메일 그룹(배포 목록)은 앱에서 못 바꿈, M365·보안 그룹은 됨', () => {
    expect(groupEditable(grp('a', { groupTypes: ['Unified'], mailEnabled: true }))).toBe(true);
    expect(groupEditable(grp('a'))).toBe(true);
    expect(groupEditable(grp('a', { mailEnabled: true, securityEnabled: false }))).toBe(false);
    expect(groupEditable(grp('a', { mailEnabled: true, securityEnabled: true }))).toBe(false);
  });
});

describe('주소 규칙·도메인·표시 이름', () => {
  test('학년도 두 자리 + 학번', () => expect(targetUpn(2027, '20101', 'DaeJin.sen.hs.kr')).toBe('27_20101@daejin.sen.hs.kr'));
  test('2100년도도 두 자리', () => expect(targetUpn(2100, '10101', D)).toBe('00_10101@daejin.sen.hs.kr'));
  test('주소에서 학번', () => {
    expect(idOfUpn('26_10415@x')).toBe('10415');
    expect(idOfUpn('10415@x')).toBe('10415');
    expect(idOfUpn('t001@x')).toBeUndefined();
  });
  test('도메인은 가장 많이 쓰는 것, 없으면 내 계정', () => {
    expect(guessDomain([cur(1, 1, 1, '가')], [], 'me@other.kr')).toBe(D);
    expect(guessDomain([], [], 'me@other.kr')).toBe('other.kr');
  });
  test('표시 이름 형식 추정', () => {
    expect(guessNameFormat([{ id: '1', userPrincipalName: '26_10101@x', displayName: '10101 홍길동' }])).toBe('idName');
    expect(guessNameFormat([{ id: '1', userPrincipalName: '26_10101@x', displayName: '홍길동' }])).toBe('name');
    expect(guessNameFormat([])).toBe('name');
    expect(displayNameOf('idName', '10101', '홍')).toBe('10101 홍');
  });
  test('표시 이름 속 옛 학번만 바꿈(다른 숫자 안 건드림)', () => {
    expect(renameDisplay('10101 홍길동', '10101', '20101')).toBe('20101 홍길동');
    expect(renameDisplay('홍길동', '10101', '20101')).toBe('홍길동');
    expect(renameDisplay('110101 홍', '10101', '20101')).toBe('110101 홍');
    expect(renameDisplay('홍', undefined, '20101')).toBe('홍');
  });
});

describe('비밀번호 규칙', () => {
  test.each([
    ['', '입력'],
    ['Ab1!', '8자'],
    ['abcdefgh', '3가지'],
    ['abcd1234', '3가지'],
    ['Abcd 1234', '빈칸'],
    ['대진Abcd1234', '한글'],
    ['x'.repeat(257), '256']
  ])('%s → 문제', (pw, want) => expect(passwordProblem(pw)).toContain(want));
  test.each(['Daejin2027!', 'abcd1234!', 'ABCD1234a'])('%s → 통과', (pw) => expect(passwordProblem(pw)).toBeUndefined());
});

describe('학생 찾기(미리 보기)', () => {
  const a = cur(1, 1, 1, '김하나');
  const b = cur(1, 2, 3, '이둘');
  const dir = [dirOf(a), dirOf(b)];
  test('신입생은 새로 만들기', () => {
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새학생')] }));
    expect(p.students[0].action).toBe('create');
    expect(p.students[0].toUpn).toBe('27_10101@daejin.sen.hs.kr');
  });
  test("'지난 학번' 열로 찾아 주소 바꾸기", () => {
    const p = buildPlan(input({ list: [ny(2, 5, 7, '김하나', { 지난학번: '10101' })], current: [a, b], dir }));
    expect(p.students[0]).toMatchObject({ action: 'rename', fromUpn: a.email, toUpn: '27_20507@daejin.sen.hs.kr' });
  });
  test("'지난 학번'인데 이름이 다르면 확인 필요", () => {
    const p = buildPlan(input({ list: [ny(2, 5, 7, '박셋', { 지난학번: '10101' })], current: [a], dir }));
    expect(p.students[0].action).toBe('conflict');
  });
  test("'지난 학번' 학생 계정이 없으면 못 찾음", () => {
    const p = buildPlan(input({ list: [ny(2, 5, 7, '김하나', { 지난학번: '19999' })], current: [a], dir }));
    expect(p.students[0].action).toBe('unmatched');
  });
  test("'지난 계정' 열이 최우선", () => {
    const p = buildPlan(input({ list: [ny(2, 1, 1, '이둘', { 지난계정: b.email as string })], current: [a, b], dir }));
    expect(p.students[0].fromUpn).toBe(b.email);
  });
  test("'지난 계정'이 학교 계정에 없으면 못 찾음", () => {
    const p = buildPlan(input({ list: [ny(2, 1, 1, '이둘', { 지난계정: 'x@y.kr' })], current: [a, b], dir }));
    expect(p.students[0].action).toBe('unmatched');
  });
  test("'계정' 열에 지금 계정을 적어 오면 그 계정", () => {
    const p = buildPlan(input({ list: [ny(2, 3, 3, '김하나', {}, a.email)], current: [a], dir }));
    expect(p.students[0]).toMatchObject({ action: 'rename', fromUpn: a.email });
  });
  test('이미 새 주소면 그대로(중간에 끊긴 뒤 다시 해도 같은 계정)', () => {
    const done: IDirStudent = { id: 'u1', userPrincipalName: '27_20101@daejin.sen.hs.kr', displayName: '김하나' };
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], current: [a], dir: [done] }));
    expect(p.students[0].action).toBe('keep');
  });
  test('열이 없으면 한 학년 아래 같은 이름 한 명', () => {
    const p = buildPlan(input({ list: [ny(2, 4, 4, '이둘')], current: [a, b], dir }));
    expect(p.students[0]).toMatchObject({ action: 'rename', fromUpn: b.email });
  });
  test('같은 이름이 둘이면 고르지 않고 후보를 보임', () => {
    const b2 = cur(1, 7, 7, '이둘');
    const p = buildPlan(input({ list: [ny(2, 4, 4, '이둘')], current: [a, b, b2], dir: dir.concat(dirOf(b2)) }));
    expect(p.students[0].action).toBe('unmatched');
    expect((p.students[0].candidates || []).length).toBe(2);
  });
  test('같은 학년 같은 이름은 찾지 않음(한 학년 아래만)', () => {
    const p = buildPlan(input({ list: [ny(2, 4, 4, '이둘')], current: [cur(2, 1, 1, '이둘')], dir: [dirOf(cur(2, 1, 1, '이둘'))] }));
    expect(p.students[0].action).toBe('unmatched');
  });
  test('못 찾은 2학년: 전입생 만들기를 켜면 새로 만들기', () => {
    const p = buildPlan(input({ list: [ny(2, 4, 4, '전입')], createUnmatched: true }));
    expect(p.students[0].action).toBe('create');
  });
  test('관리자가 직접 고른 계정·새로 만들기·하지 않음', () => {
    const l = [ny(2, 4, 4, '이둘')];
    expect(buildPlan(input({ list: l, dir, manual: { '20404': `u-${b.email}` } })).students[0].fromUpn).toBe(b.email);
    expect(buildPlan(input({ list: l, dir, manual: { '20404': 'new' } })).students[0].action).toBe('create');
    expect(buildPlan(input({ list: l, dir, manual: { '20404': 'skip' } })).students[0].action).toBe('unmatched');
  });
  test('두 학생이 한 계정에 걸리면 둘 다 확인 필요', () => {
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' }), ny(2, 2, 2, '김하나', { 지난학번: '10101' })], current: [a], dir }));
    expect(p.students.map((s) => s.action)).toEqual(['conflict', 'conflict']);
  });
  test('새 주소를 다른 계정이 쓰고 있으면 확인 필요', () => {
    const other: IDirStudent = { id: 'zz', userPrincipalName: '27_10101@daejin.sen.hs.kr', displayName: '남' };
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새학생')], dir: [other] }));
    // 이름이 다른 계정이 새 주소를 쓰고 있으면 함부로 쓰지 않고 확인 필요
    expect(p.students[0].action).toBe('conflict');
    // 이름이 같으면 그 계정으로 본다(만들기 중복 없음)
    const same = buildPlan(input({ list: [ny(1, 1, 1, '남')], dir: [other] }));
    expect(same.students[0].action).toBe('keep');
  });
  test('새 주소가 겹치는 두 줄(학번 중복)은 확인 필요', () => {
    const p = buildPlan(input({ list: [ny(1, 1, 1, '가', {}, undefined, 2), ny(1, 1, 1, '나', {}, undefined, 3)] }));
    expect(p.students.every((s) => s.action === 'conflict')).toBe(true);
  });
  test('선생님 계정(숫자로 시작 안 함)을 찾으면 바꾸지 않음', () => {
    const t: IDirStudent = { id: 't', userPrincipalName: 't001@daejin.sen.hs.kr', displayName: '선생' };
    const p = buildPlan(input({ list: [ny(2, 1, 1, '선생', { 지난계정: 't001@daejin.sen.hs.kr' })], dir: [t] }));
    expect(p.students[0].action).toBe('conflict');
  });
  test('로그인 막힌 계정은 표시', () => {
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], current: [a], dir: [{ ...dirOf(a), accountEnabled: false }] }));
    expect(p.students[0].disabled).toBe(true);
  });
  test('표시 이름에 학번이 있으면 새 학번으로', () => {
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], current: [a], dir: [{ ...dirOf(a), displayName: '10101 김하나' }] }));
    expect(p.students[0].toDisplay).toBe('20101 김하나');
  });
  test('이름 칸 공백·괄호 차이는 같은 이름', () => {
    const p = buildPlan(input({ list: [ny(2, 4, 4, '이 둘')], current: [b], dir }));
    expect(p.students[0].action).toBe('rename');
  });
  test('같은 학년도로 다시 돌리면 주소가 꼬리를 무는 경우: 비키는 계정 별칭이 남아 막음', () => {
    // 2027학년도 안에서 반이 바뀐 경우: A(27_20101→27_20201), B(27_20201→27_20301)
    const A: IDirStudent = { id: 'A', userPrincipalName: '27_20101@daejin.sen.hs.kr', displayName: '가' };
    const B: IDirStudent = { id: 'B', userPrincipalName: '27_20201@daejin.sen.hs.kr', displayName: '나' };
    const p = buildPlan(input({ list: [ny(2, 2, 1, '가', { 지난계정: A.userPrincipalName }), ny(2, 3, 1, '나', { 지난계정: B.userPrincipalName })], dir: [A, B] }));
    // 나(B)가 비켜도 옛 주소 27_20201은 B의 별칭으로 남아 가(A)에게 줄 수 없음 → 미리 막음
    expect(p.students.map((s) => s.action)).toEqual(['conflict', 'rename']);
    expect(p.students[0].why).toContain('별칭');
    expect(itemsOf(p).filter((x) => x.kind === 'rename').map((x) => x.userId)).toEqual(['B']);
  });
  test('두 계정 주소를 맞바꾸면 막음', () => {
    const A: IDirStudent = { id: 'A', userPrincipalName: '27_20101@daejin.sen.hs.kr', displayName: '가' };
    const B: IDirStudent = { id: 'B', userPrincipalName: '27_20201@daejin.sen.hs.kr', displayName: '나' };
    const p = buildPlan(input({ list: [ny(2, 2, 1, '가', { 지난계정: A.userPrincipalName }), ny(2, 1, 1, '나', { 지난계정: B.userPrincipalName })], dir: [A, B] }));
    expect(p.students.map((s) => s.action)).toEqual(['conflict', 'conflict']);
  });
  test('지난 학번/계정 열 알아보기', () => {
    expect(hasPrevColumns([ny(2, 1, 1, '가', { 이전학번: '10101' })])).toEqual({ id: true, mail: false });
    expect(hasPrevColumns([ny(2, 1, 1, '가')])).toEqual({ id: false, mail: false });
  });
  test('지난 학번 칸이 5자리가 아니면 무시하고 이름으로', () => {
    const p = buildPlan(input({ list: [ny(2, 4, 4, '이둘', { 지난학번: '1-2-3' })], current: [b], dir }));
    expect(p.students[0].action).toBe('rename');
  });
});

describe('반 그룹 넣기·빼기', () => {
  const a = cur(1, 1, 1, '김하나');
  const t = { id: 'teacher', userPrincipalName: 't001@daejin.sen.hs.kr', displayName: '담임' };
  test('새 반 그룹에 넣고 옛 반 그룹에서 빼기, 선생님은 그대로', () => {
    const g11 = grp('1학년 1반');
    const g21 = grp('2학년 1반');
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' }), ny(1, 1, 1, '새')],
        current: [a],
        dir: [dirOf(a)],
        groupOf: { '1-1': g11, '2-1': g21 },
        members: { [g11.id]: [{ id: `u-${a.email}`, userPrincipalName: a.email as string }, t], [g21.id]: [t] }
      })
    );
    const op11 = p.groups.find((g) => g.groupId === g11.id);
    const op21 = p.groups.find((g) => g.groupId === g21.id);
    expect(op11 && op11.remove.map((x) => x.userId)).toEqual([`u-${a.email}`]);
    expect(op11 && op11.add.map((x) => x.upn)).toEqual(['27_10101@daejin.sen.hs.kr']);
    expect(op21 && op21.add.map((x) => x.userId)).toEqual([`u-${a.email}`]);
    expect([op11, op21].some((o) => o && o.remove.some((x) => x.userId === 'teacher'))).toBe(false);
  });
  test('새 명단에 없는 학년 그룹은 건드리지 않음', () => {
    const g31 = grp('3학년 1반');
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새')], groupOf: { '3-1': g31 }, members: { [g31.id]: [{ id: 'x', userPrincipalName: '26_30101@d' }] } }));
    expect(p.groups.find((g) => g.groupId === g31.id)).toBeUndefined();
  });
  test('반이 줄면(10반 없어짐) 그 학년 그룹은 비움', () => {
    const g110 = grp('1학년 10반');
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새')], groupOf: { '1-10': g110 }, members: { [g110.id]: [{ id: 'x', userPrincipalName: '26_11001@d' }] } }));
    expect((p.groups.find((g) => g.groupId === g110.id) || { remove: [] }).remove.length).toBe(1);
  });
  test('메일 그룹은 문제로만 알림', () => {
    const m = grp('1학년 1반', { mailEnabled: true, securityEnabled: false });
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새')], groupOf: { '1-1': m } }));
    expect(p.groups.length).toBe(0);
    expect(p.groupIssues[0].text).toContain('메일 그룹');
  });
  test('그룹을 못 찾은 반은 알림', () => {
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새')] }));
    expect(p.groupIssues[0].text).toContain('찾지 못했습니다');
  });
  test('못 찾은 학생의 지금 계정은 옛 그룹에서 빼지 않음', () => {
    const g11 = grp('1학년 1반');
    const x = cur(1, 1, 5, '모름');
    const p = buildPlan(
      input({
        list: [ny(1, 1, 1, '새'), ny(2, 9, 9, '?', { 지난계정: x.email as string, 지난학번: '' }), ny(2, 9, 8, '모름', { 지난학번: '10105' }), ny(2, 9, 7, '모름', { 지난학번: '10105' })],
        current: [x],
        dir: [dirOf(x)],
        groupOf: { '1-1': g11 },
        members: { [g11.id]: [{ id: `u-${x.email}`, userPrincipalName: x.email as string }] }
      })
    );
    const op = p.groups.find((g) => g.groupId === g11.id);
    expect(op && op.remove.length).toBe(0);
  });
  test('이미 들어 있는 학생은 다시 넣지 않음', () => {
    const g21 = grp('2학년 1반');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], current: [a], dir: [dirOf(a)], groupOf: { '2-1': g21 }, members: { [g21.id]: [{ id: `u-${a.email}`, userPrincipalName: a.email as string }] } }));
    expect(p.groups.length).toBe(0);
  });
  test('졸업생(3학년, 새 명단 없음)은 지우지 않고 목록만', () => {
    const s3 = cur(3, 1, 1, '졸업');
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새')], current: [s3], dir: [dirOf(s3)] }));
    expect(p.leaving.map((l) => l.upn)).toEqual([s3.email]);
  });
  test('다음 학년 명단을 안 올린 학년 학생은 졸업 목록에 넣지 않음', () => {
    const s1 = cur(1, 1, 1, '일학년');
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새')], current: [s1], dir: [dirOf(s1)] }));
    expect(p.leaving.length).toBe(0);
  });
});

describe('한 명 먼저·집계·라이선스', () => {
  const a = cur(1, 1, 1, '김하나');
  const g11 = grp('1학년 1반');
  const g21 = grp('2학년 1반');
  const plan = buildPlan(
    input({
      list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' }), ny(1, 1, 1, '새')],
      current: [a],
      dir: [dirOf(a)],
      groupOf: { '1-1': g11, '2-1': g21 },
      members: { [g11.id]: [{ id: `u-${a.email}`, userPrincipalName: a.email as string }], [g21.id]: [] }
    })
  );
  test('한 명만: 그 학생 작업과 그 학생 그룹만', () => {
    const r = restrictPlan(plan, '20101');
    expect(r.students.length).toBe(1);
    const c = planCounts(r);
    expect(c).toMatchObject({ rename: 1, create: 0, groupAdd: 1, groupRemove: 1 });
  });
  test('없는 학번이면 아무것도 안 함', () => expect(planCounts(restrictPlan(plan, '99999'))).toMatchObject({ rename: 0, create: 0, groupAdd: 0, groupRemove: 0 }));
  test('라이선스 이름·학생용 먼저', () => {
    const l = sortSkus([
      { skuId: 'f', skuPartNumber: 'STANDARDWOFFPACK_FACULTY', enabled: 100, consumed: 10 },
      { skuId: 's', skuPartNumber: 'STANDARDWOFFPACK_STUDENT', enabled: 1000, consumed: 1100 }
    ]);
    expect(l[0].skuId).toBe('s');
    expect(skuLabel(l[0])).toContain('남은 0개');
  });
  test('새 계정 만들기 본문: 첫 로그인 때 비밀번호 바꾸기·한국·학생', () => {
    const b = createBody({ toUpn: '27_10101@d', toDisplay: '새', grade: 1, cls: 1 }, 'Pw!12345', 'KR');
    expect(b).toMatchObject({ userPrincipalName: '27_10101@d', mailNickname: '27_10101', usageLocation: 'KR', jobTitle: '학생', passwordProfile: { forceChangePasswordNextSignIn: true } });
  });
});

// ---------------- 바꾸기·되돌리기(가짜 Graph) ----------------

interface IFake {
  users: { [id: string]: { userPrincipalName: string; displayName: string; mail?: string; proxyAddresses?: string[]; createdDateTime?: string } };
  members: { [gid: string]: string[] };
  calls: string[];
  fail?: (m: string, p: string, b?: unknown) => { status: number; message: string } | undefined;
  hist?: ISaHistory;
  saveFail?: boolean;
}
function fake(f: IFake): SaCall {
  let n = 0;
  return async <T,>(m: string, p: string, b?: unknown): Promise<T> => {
    f.calls.push(`${m} ${p}`);
    const bad = f.fail && f.fail(m, p, b);
    if (bad) throw Object.assign(new Error(bad.message), { status: bad.status });
    let mm: RegExpExecArray | null;
    if (m === 'PATCH' && (mm = /^\/users\/([^/?]+)$/.exec(p))) {
      const u = f.users[mm[1]];
      if (!u) throw Object.assign(new Error('nf'), { status: 404 });
      const body = b as { userPrincipalName?: string; mail?: string; displayName?: string };
      if (body.userPrincipalName) {
        if (Object.keys(f.users).some((k) => k !== mm![1] && f.users[k].userPrincipalName === body.userPrincipalName)) throw Object.assign(new Error('Another object with the same value for property userPrincipalName already exists.'), { status: 400 });
        u.proxyAddresses = (u.proxyAddresses || []).concat(`smtp:${u.userPrincipalName}`);
        u.userPrincipalName = body.userPrincipalName;
      }
      if (body.displayName) u.displayName = body.displayName;
      if (body.mail) u.mail = body.mail;
      return undefined as unknown as T;
    }
    if (m === 'GET' && (mm = /^\/users\/([^/?]+)\?/.exec(p))) {
      const key = decodeURIComponent(mm[1]);
      const id = f.users[key] ? key : Object.keys(f.users).find((k) => f.users[k].userPrincipalName === key);
      if (!id) throw Object.assign(new Error('nf'), { status: 404 });
      return { id, ...f.users[id] } as unknown as T;
    }
    if (m === 'POST' && p === '/users') {
      const body = b as { userPrincipalName: string; displayName: string };
      const id = `new${++n}`;
      f.users[id] = { userPrincipalName: body.userPrincipalName, displayName: body.displayName, createdDateTime: new Date().toISOString() };
      return { id } as unknown as T;
    }
    if (m === 'POST' && /assignLicense$/.test(p)) return undefined as unknown as T;
    if (m === 'DELETE' && (mm = /^\/users\/([^/]+)$/.exec(p))) {
      delete f.users[mm[1]];
      return undefined as unknown as T;
    }
    if ((mm = /^\/groups\/([^/]+)\/members\/\$ref$/.exec(p)) && m === 'POST') {
      const uid = String((b as { '@odata.id': string })['@odata.id']).split('/').pop() as string;
      const l = (f.members[mm[1]] = f.members[mm[1]] || []);
      if (l.indexOf(uid) >= 0) throw Object.assign(new Error('One or more added object references already exist'), { status: 400 });
      l.push(uid);
      return undefined as unknown as T;
    }
    if ((mm = /^\/groups\/([^/]+)\/members\/([^/]+)\/\$ref$/.exec(p)) && m === 'DELETE') {
      const l = f.members[mm[1]] || [];
      const i = l.indexOf(mm[2]);
      if (i < 0) throw Object.assign(new Error('nf'), { status: 404 });
      l.splice(i, 1);
      return undefined as unknown as T;
    }
    throw new Error(`unexpected ${m} ${p}`);
  };
}
function depsOf(f: IFake, over: Partial<ISaDeps> = {}): ISaDeps {
  return {
    call: fake(f),
    loadHistory: async () => f.hist,
    saveHistory: async (h) => {
      if (f.saveFail) throw new Error('save');
      f.hist = JSON.parse(JSON.stringify(h));
    },
    me: { mail: 'admin@d', name: '관리' },
    test: false,
    waitMs: [0, 0],
    ...over
  };
}

describe('바꾸기', () => {
  const a = cur(1, 1, 1, '김하나');
  const g11 = grp('1학년 1반');
  const g21 = grp('2학년 1반');
  const mk = (): { f: IFake; plan: ReturnType<typeof buildPlan> } => {
    const f: IFake = { users: { [`u-${a.email}`]: { userPrincipalName: a.email as string, displayName: '김하나' } }, members: { [g11.id]: [`u-${a.email}`], [g21.id]: [] }, calls: [] };
    const plan = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' }), ny(1, 1, 1, '새')],
        current: [a],
        dir: [dirOf(a)],
        groupOf: { '1-1': g11, '2-1': g21 },
        members: { [g11.id]: [{ id: `u-${a.email}`, userPrincipalName: a.email as string }], [g21.id]: [] }
      })
    );
    return { f, plan };
  };
  test('주소 바꾸기·만들기·그룹 이동이 끝나고 옛 주소 별칭 확인', async () => {
    const { f, plan } = mk();
    const r = await applySaPlan(depsOf(f), plan, { password: 'Daejin2027!', resetPassword: true, skuId: 'sku' });
    expect(r.status).toBe('done');
    expect(f.users[`u-${a.email}`].userPrincipalName).toBe('27_20101@daejin.sen.hs.kr');
    expect(f.members[g21.id]).toEqual([`u-${a.email}`]);
    expect(f.members[g11.id]).toEqual(['new1']);
    expect(r.items.find((x) => x.kind === 'rename')!.note).toContain('별칭 남음');
    expect(f.calls.some((c) => /assignLicense/.test(c))).toBe(true);
  });
  test('대표 비밀번호 없이 만들기·초기화는 시작하지 않음(아무것도 안 바꿈)', async () => {
    const { f, plan } = mk();
    await expect(applySaPlan(depsOf(f), plan, { resetPassword: false })).rejects.toThrow('대표 비밀번호');
    expect(f.calls.length).toBe(0);
  });
  test('초기화 켜면 주소 바꾸는 요청에 비밀번호·첫 로그인 변경이 함께', async () => {
    const { f, plan } = mk();
    const bodies: unknown[] = [];
    const d = depsOf(f);
    const c = d.call;
    d.call = async <T,>(m: string, p: string, b?: unknown): Promise<T> => {
      if (m === 'PATCH') bodies.push(b);
      return c<T>(m, p, b);
    };
    await applySaPlan(d, plan, { password: 'Daejin2027!', resetPassword: true });
    // 주소 바꾸기와 비밀번호 초기화는 따로 요청(비밀번호만 실패해도 주소는 바뀐 것으로 기록)
    expect(bodies[0]).toMatchObject({ userPrincipalName: '27_20101@daejin.sen.hs.kr' });
    expect(bodies[0]).not.toHaveProperty('passwordProfile');
    expect(bodies.some((b) => JSON.stringify(b).includes('"forceChangePasswordNextSignIn":true') && JSON.stringify(b).includes('Daejin2027!'))).toBe(true);
  });
  test('초기화 끄면 재학생 비밀번호는 그대로', async () => {
    const { f, plan } = mk();
    const bodies: unknown[] = [];
    const d = depsOf(f);
    const c = d.call;
    d.call = async <T,>(m: string, p: string, b?: unknown): Promise<T> => {
      if (m === 'PATCH') bodies.push(b);
      return c<T>(m, p, b);
    };
    await applySaPlan(d, plan, { password: 'Daejin2027!', resetPassword: false });
    expect(bodies.some((b) => !!(b as { passwordProfile?: unknown }).passwordProfile)).toBe(false);
  });
  test('비밀번호는 기록에 남지 않음', async () => {
    const { f, plan } = mk();
    await applySaPlan(depsOf(f), plan, { password: 'Daejin2027!', resetPassword: true });
    expect(JSON.stringify(f.hist)).not.toContain('Daejin2027!');
  });
  test('기록을 먼저 저장하지 못하면 아무것도 바꾸지 않음', async () => {
    const { f, plan } = mk();
    f.saveFail = true;
    await expect(applySaPlan(depsOf(f), plan, { password: 'Daejin2027!', resetPassword: true })).rejects.toThrow();
    expect(f.calls.length).toBe(0);
  });
  test('다른 관리자가 30분 안에 시작한 것이 있으면 막음, 내 것·오래된 것은 괜찮음', async () => {
    const now = Date.parse('2027-02-25T10:00:00Z');
    const h: ISaHistory = { runs: [{ at: '2027-02-25T09:50:00Z', by: 'other@d', year: 2027, resetPassword: false, status: 'running', items: [] }] };
    expect(othersRunning(h, 'admin@d', now)).toBeDefined();
    expect(othersRunning(h, 'other@d', now)).toBeUndefined();
    expect(othersRunning(h, 'admin@d', now + 31 * 60000)).toBeUndefined();
    const { f, plan } = mk();
    f.hist = h;
    await expect(applySaPlan(depsOf(f, { now: () => now }), plan, { password: 'Daejin2027!', resetPassword: true })).rejects.toThrow('진행 중');
  });
  test('테스트 주소: 아무것도 바꾸지 않고 시험으로 기록', async () => {
    const { f, plan } = mk();
    const r = await applySaPlan(depsOf(f, { test: true }), plan, { password: 'Daejin2027!', resetPassword: true });
    expect(f.calls.length).toBe(0);
    expect(r.items.every((x) => x.status === 'simulated')).toBe(true);
    expect(r.test).toBe(true);
    expect(rollbackTargetRun(f.hist)).toBeUndefined();
  });
  test('주소 바꾸기가 실패해도 반 그룹 이동은 함께 해서 어느 그룹에도 없는 학생이 생기지 않음', async () => {
    const { f, plan } = mk();
    f.fail = (m, p, b) => (m === 'PATCH' && (b as { userPrincipalName?: string }).userPrincipalName ? { status: 400, message: 'bad' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: 'Daejin2027!', resetPassword: true });
    expect(r.status).toBe('failed');
    expect(r.items.find((x) => x.kind === 'rename')!.status).toBe('failed');
    expect(f.members[g21.id]).toContain(`u-${a.email}`);
    expect(f.members[g11.id]).not.toContain(`u-${a.email}`);
  });
  test('메일 주소만 못 바꾸면 주소는 바뀐 것으로 하고 알림', async () => {
    const { f, plan } = mk();
    f.fail = (m, p, b) => (m === 'PATCH' && (b as { mail?: string }).mail ? { status: 400, message: 'mail' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: 'Daejin2027!', resetPassword: true });
    const it = r.items.find((x) => x.kind === 'rename')!;
    expect(it.status).toBe('done');
    expect(it.note).toContain('메일 기본 주소는 바로 바꾸지 못했습니다');
  });
  test('만들기 응답이 끊겼지만 실제로는 만들어진 경우 이어서', async () => {
    const { f, plan } = mk();
    let once = false;
    const d = depsOf(f);
    const c = d.call;
    d.call = async <T,>(m: string, p: string, b?: unknown): Promise<T> => {
      if (m === 'POST' && p === '/users' && !once) {
        once = true;
        await c(m, p, b);
        throw Object.assign(new Error('network'), { status: 0 });
      }
      return c<T>(m, p, b);
    };
    const r = await applySaPlan(d, plan, { password: 'Daejin2027!', resetPassword: true });
    const it = r.items.find((x) => x.kind === 'create')!;
    expect(it.status).toBe('done');
    expect(it.note).toContain('이어서');
  });
  test('만들기 실패(주소 중복 등)면 그 학생은 그룹에 넣지 않음', async () => {
    const { f, plan } = mk();
    f.fail = (m, p) => (m === 'POST' && p === '/users' ? { status: 400, message: 'already exists' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: 'Daejin2027!', resetPassword: true });
    expect(r.items.find((x) => x.kind === 'create')!.status).toBe('failed');
    expect(r.items.find((x) => x.kind === 'groupAdd' && x.groupId === g11.id)!.status).toBe('skipped');
  });
  test('새 계정이 아직 안 퍼져 라이선스가 404면 기다렸다 다시', async () => {
    const { f, plan } = mk();
    let n = 0;
    f.fail = (m, p) => (/assignLicense/.test(p) && n++ < 1 ? { status: 404, message: 'nf' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: 'Daejin2027!', resetPassword: true, skuId: 's' });
    expect(r.items.find((x) => x.kind === 'create')!.note).toBeUndefined();
  });
  test('라이선스가 모자라면 계정은 만들고 알림', async () => {
    const { f, plan } = mk();
    f.fail = (m, p) => (/assignLicense/.test(p) ? { status: 400, message: 'License quota exceeded' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: 'Daejin2027!', resetPassword: true, skuId: 's' });
    const it = r.items.find((x) => x.kind === 'create')!;
    expect(it.status).toBe('done');
    expect(it.note).toContain('라이선스');
  });
  test('그룹에 이미 들어 있으면 성공으로, 이미 빠져 있어도 성공으로', async () => {
    const { f, plan } = mk();
    f.members[g21.id] = [`u-${a.email}`];
    f.members[g11.id] = [];
    const r = await applySaPlan(depsOf(f), plan, { password: 'Daejin2027!', resetPassword: true });
    expect(r.items.filter((x) => x.kind === 'groupAdd' || x.kind === 'groupRemove').every((x) => x.status === 'done' || x.status === 'skipped')).toBe(true);
    // 이미 들어 있던 것은 '건너뜀'(되돌릴 때 안 뺌), 이미 빠져 있던 것은 응답 끊김일 수 있어 '완료'(되돌릴 때 다시 넣음)
    expect(r.items.filter((x) => x.status === 'skipped').length).toBe(1);
  });
  test('기록은 최근 10개만', () => {
    let h: ISaHistory | undefined;
    for (let i = 0; i < 15; i++) h = pushRun(h, { at: `2027-01-${pad(i + 1)}T00:00:00Z`, by: 'a', year: 2027, resetPassword: false, status: 'done', items: [] });
    expect(h!.runs.length).toBe(10);
    expect(h!.runs[0].at).toContain('01-15');
  });
  test('결과 엑셀 줄: 비밀번호 없음, 학년·반·번호 순', async () => {
    const { f, plan } = mk();
    const r = await applySaPlan(depsOf(f), plan, { password: 'Daejin2027!', resetPassword: true });
    const rows = resultRows(plan, r);
    expect(rows[0][0]).toBe('1');
    expect(rows.flat().join(' ')).not.toContain('Daejin2027!');
    expect(rows[1]).toEqual(expect.arrayContaining(['27_20101@daejin.sen.hs.kr', a.email, '주소 바꿈', '완료']));
  });
});

describe('되돌리기', () => {
  const a = cur(1, 1, 1, '김하나');
  const g11 = grp('1학년 1반');
  const g21 = grp('2학년 1반');
  const setup = async (): Promise<{ f: IFake; at: string }> => {
    const f: IFake = { users: { [`u-${a.email}`]: { userPrincipalName: a.email as string, displayName: '10101 김하나' } }, members: { [g11.id]: [`u-${a.email}`], [g21.id]: [] }, calls: [] };
    const plan = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' }), ny(1, 1, 1, '새')],
        current: [a],
        dir: [{ ...dirOf(a), displayName: '10101 김하나' }],
        groupOf: { '1-1': g11, '2-1': g21 },
        members: { [g11.id]: [{ id: `u-${a.email}`, userPrincipalName: a.email as string }], [g21.id]: [] }
      })
    );
    const r = await applySaPlan(depsOf(f), plan, { password: 'Daejin2027!', resetPassword: true });
    return { f, at: r.at };
  };
  test('주소·표시 이름·그룹을 되돌리고 만든 계정을 지움', async () => {
    const { f, at } = await setup();
    const r = await rollbackSaRun(depsOf(f), at, { deleteCreated: true });
    expect(f.users[`u-${a.email}`]).toMatchObject({ userPrincipalName: a.email, displayName: '10101 김하나' });
    expect(f.members[g11.id]).toEqual([`u-${a.email}`]);
    expect(f.members[g21.id]).toEqual([]);
    expect(f.users.new1).toBeUndefined();
    expect(r.rolledBackAt).toBeDefined();
    expect(rollbackTargetRun(f.hist)).toBeUndefined();
  });
  test('그사이 주소가 또 바뀐 계정은 건너뛰고 다시 되돌릴 수 있게 남김', async () => {
    const { f, at } = await setup();
    f.users[`u-${a.email}`].userPrincipalName = 'manual@d';
    const r = await rollbackSaRun(depsOf(f), at, { deleteCreated: false });
    expect(f.users[`u-${a.email}`].userPrincipalName).toBe('manual@d');
    expect(r.rolledBackAt).toBeUndefined();
    expect(r.items.find((x) => x.kind === 'rename')!.error).toContain('그사이');
  });
  test('그사이 표시 이름을 고쳤으면 표시 이름은 그대로', async () => {
    const { f, at } = await setup();
    f.users[`u-${a.email}`].displayName = '김하나(반장)';
    await rollbackSaRun(depsOf(f), at, { deleteCreated: false });
    expect(f.users[`u-${a.email}`].displayName).toBe('김하나(반장)');
  });
  test('없는 기록이면 오류', async () => {
    const { f } = await setup();
    await expect(rollbackSaRun(depsOf(f), 'nope', { deleteCreated: false })).rejects.toThrow('찾지 못했습니다');
  });
  test('이미 지워진 계정·이미 빠진 회원은 되돌린 것으로', async () => {
    const { f, at } = await setup();
    delete f.users.new1;
    f.members[g11.id] = f.members[g11.id].filter((x) => x !== 'new1');
    const r = await rollbackSaRun(depsOf(f), at, { deleteCreated: true });
    expect(r.rolledBackAt).toBeDefined();
  });
});

describe('앱 명단이 이미 새 학년도로 바뀐 경우', () => {
  test('지난 학번은 주소 규칙(26_학번)으로 바로 찾음', () => {
    const old: IDirStudent = { id: 'o', userPrincipalName: '26_10101@daejin.sen.hs.kr', displayName: '김하나' };
    // 앱 명단은 이미 새 학년도(10101이 다른 학생)
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], current: [cur(1, 1, 1, '신입생', 27)], dir: [old] }));
    expect(p.students[0]).toMatchObject({ action: 'rename', fromUpn: old.userPrincipalName });
  });
  test('주소 규칙으로 찾은 계정 이름이 다르면 확인 필요', () => {
    const old: IDirStudent = { id: 'o', userPrincipalName: '26_10101@daejin.sen.hs.kr', displayName: '박다른' };
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], dir: [old] }));
    expect(p.students[0].action).toBe('conflict');
  });
  test('표시 이름에 한글이 없으면(학번만) 이름 비교 없이 사용', () => {
    const old: IDirStudent = { id: 'o', userPrincipalName: '26_10101@daejin.sen.hs.kr', displayName: '26_10101' };
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], dir: [old] }));
    expect(p.students[0].action).toBe('rename');
  });
  test('명단이 이미 같은지 알아봄', () => {
    const l = [ny(1, 1, 1, '가'), ny(1, 1, 2, '나')];
    expect(rosterLooksNew(l, [{ grade: 1, cls: 1, num: 1, name: '가' }, { grade: 1, cls: 1, num: 2, name: '나' }])).toBe(true);
    expect(rosterLooksNew(l, [{ grade: 1, cls: 1, num: 1, name: '다' }])).toBe(false);
    expect(rosterLooksNew([], [])).toBe(false);
  });
  test('중간에 끊긴 뒤 다시: 지난 학번 계정이 이미 새 주소로 바뀌었으면 그대로', () => {
    const moved: IDirStudent = { id: 'o', userPrincipalName: '27_20101@daejin.sen.hs.kr', displayName: '김하나' };
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], current: [cur(1, 1, 1, '김하나')], dir: [moved] }));
    expect(p.students[0].action).toBe('keep');
  });
});
