jest.mock('uuid', () => ({ v4: () => 'u' }));

import { ICUser } from './m365Center';
import { rosterFileYearFor, IRosterYearData } from './clubRoster';
import { IEaRow, actionable, enrollTodo, studentPrefix } from './enrollAccounts';
import { gradCandidates } from './graduates';
import { rosterSheetYearOf } from './myClass';
import { clubsForSameYear, keptClub, lostClubsText, planSenCarry, readStudents, senCarryText } from './newYear';
import { ISaPlan, buildPlan } from './studentAccounts';

// 3회차 점검 R3B(새 학년도 명단)·R3C(계정). 이름·주소는 모두 지어낸 것. 바꾸기 → 되돌리기 → 다시 바꾸기 흐름은 components/newYearFlow.test.tsx

describe('R3B-5 확정 명단의 지난 학번에 지난해 학번을 적음', () => {
  const H = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고', '지난 학번'];
  const cur = [H, ['20105', '2', '1', '5', '가나다', '', 'sen5', '축구부', '정식 이름: 가 나다라', ''], ['20106', '2', '1', '6', '라마바', '', 'sen6', '미술부', '', '']];
  // 두 학생의 번호가 서로 바뀐 확정 명단
  const list = readStudents([H, ['20105', '2', '1', '5', '라마바', '', '', '', '', '10231'], ['20106', '2', '1', '6', '가나다', '', '', '', '', '10112']]).list;
  /** 올해 처음 바꿀 때 남긴 짝(지난해 학번 → 임시 학번) */
  const last = [{ a: '10112', b: '20105', bn: '가나다' }, { a: '10231', b: '20106', bn: '라마바' }];

  it('남긴 짝 목록으로 이어 센스쿨 계정·정식 이름·동아리도 사진처럼 따라감', () => {
    const c = planSenCarry(cur, list, true, last);
    expect(list.map((s) => c.senOf(s))).toEqual(['sen6', 'sen5']);
    expect(c.formalOf!(list[1])).toBe('가 나다라');
    expect(c.dropped).toBe(0);
    const clubs = clubsForSameYear(cur, list, last);
    expect(list.map((s) => keptClub(clubs.keep, s.id, s.name))).toEqual(['미술부', '축구부']);
    expect(clubs.lost).toEqual([]);
  });
  it('짝 목록이 없거나, 사람이 확인하지 않은 짝·이름이 다른 짝이면 잇지 않고 지금 시트의 학번을 적으라고 알림', () => {
    [undefined, last.map((p) => ({ ...p, ask: true })), last.map((p) => ({ ...p, no: true })), last.map((p) => ({ ...p, bn: '사아자' }))].forEach((l) => {
      const c = planSenCarry(cur, list, true, l);
      expect(c.dropped).toBe(2);
      expect(senCarryText(c)).toContain("'지난 학번'에 지금 '학생' 시트의 학번을 적으면");
      expect(senCarryText(c)).not.toContain('지난해 학번');
      expect(lostClubsText(clubsForSameYear(cur, list, l).lost)).toContain("'지난 학번'에 지금 학번을 적으면");
    });
    // 새 학년도로 바꿀 때는 지난해 학번 안내 그대로, 짝 목록을 쓰지 않음
    expect(senCarryText(planSenCarry(cur, list, false, last))).toContain('지난해 학번');
  });
});

describe('R3B-1·2 이 창에서 바꾸고 되돌렸을 때 파일 학년도', () => {
  const loadedAt = Date.parse('2027-05-06T00:00:00Z');
  const students = (yy: string): object[] => [1, 2, 3, 4].map((n) => ({ grade: 2, cls: 1, num: n, email: `${yy}_2010${n}@x.kr` }));
  const year = (h: object, yy: string): number =>
    rosterSheetYearOf(
      rosterFileYearFor(
        { settings: { newYear: { history: [{ by: 'x', year: 2027, backups: [], ...h }] } }, rosterYear: 2000 + Number(yy), students: students(yy), loadedAt } as unknown as IRosterYearData,
        new Date('2027-05-06T10:00:00')
      )
    );
  const done = { status: 'done', parts: ['학생 명단'], at: '2027-05-06T00:10:00.000Z' };
  it('바꾸기만 했으면 새 학년도, 다시 되돌렸으면 앱을 열 때 읽은 명단의 학년도(5월에도)', () => {
    expect(year(done, '26')).toBe(2027);
    expect(year({ ...done, rolledBackAt: '2027-05-06T00:20:00.000Z' }, '26')).toBe(2026);
  });
  it('끊겨 반쯤 바뀐 파일을 읽은 창에서 되돌렸으면 기억한 명단은 옛것', () => {
    const cut = { status: 'running', parts: [], at: '2027-02-25T00:00:00.000Z', backups: [{ kind: 'roster', rolledBackAt: '2027-02-25T02:00:00.000Z' }] };
    const d = { settings: { newYear: { history: [{ by: 'x', year: 2027, ...cut }] } }, rosterYear: 2026, students: students('27'), loadedAt: Date.parse('2027-02-25T01:00:00Z') } as unknown as IRosterYearData;
    expect(rosterSheetYearOf(rosterFileYearFor(d, new Date('2027-02-25T12:00:00')))).toBe(2026);
  });
});

describe('R3C-1 새 계정 만들기를 고른 학생을 만든 뒤', () => {
  const D = 'x.sen.hs.kr';
  const user = (id: string, local: string, displayName: string): object => ({ id, userPrincipalName: `${local}@${D}`, displayName, assignedLicenses: [], licenseAssignmentStates: [] });
  const g = { id: 'g', displayName: '1학년 1반', securityEnabled: true };
  const plan = (dir: object[]): ISaPlan =>
    buildPlan({
      year: 2027,
      domain: D,
      nameFormat: 'name',
      list: [{ grade: 1, cls: 1, num: 5, id: '10105', name: '최나래', row: 2, raw: {} }],
      current: [],
      dir,
      groupOf: { '1-1': g },
      members: { g: [] },
      allGroups: [g],
      manual: { '10105': 'new' },
      newSku: 's1',
      unlicensed: [`27_10105@${D}`]
    } as unknown as Parameters<typeof buildPlan>[0]);
  const old = user('o', '26_10207', '최나래');
  it('만들기 전에는 만들기, 만든 뒤에는 그대로이고 못 넣은 라이선스·반 그룹만 이어 넣음', () => {
    expect(plan([old]).students[0].action).toBe('create');
    const p = plan([old, user('n', '27_10105', '최나래')]);
    expect([p.students[0].action, p.students[0].userId, p.licenses.length, p.groups[0].add.length]).toEqual(['keep', 'n', 1, 1]);
  });
  it('그 주소를 다른 이름 계정이 쓰면 여전히 확인 필요', () => {
    const p = plan([old, user('n', '27_10105', '정마루')]);
    expect(p.students[0].action).toBe('conflict');
    expect(p.students[0].why).toContain('정마루');
  });
});

describe('R3C-2 2월에 졸업생 계정을 모두 막은 뒤', () => {
  const user = (id: string, local: string, displayName: string, accountEnabled: boolean = true): ICUser => ({ id, userPrincipalName: `${local}@s.kr`, displayName, accountEnabled, assignedLicenses: [], licenseAssignmentStates: [] }) as unknown as ICUser;
  const rows = [
    { kind: '전입', id: '20128', name: '정하늘', outDate: '', inDate: '2026-09-01', row: 3 },
    { kind: '전입', id: '10431', name: '박다솔', outDate: '', inDate: '2026-05-01', row: 4 },
    { kind: '전출', id: '10307', name: '윤여울', outDate: '2026-06-01', inDate: '', row: 5 }
  ] as IEaRow[];
  const users = (grad: boolean): ICUser[] => [
    user('g1', '26_30101', '김가람', grad),
    user('g2', '26_30102', '이나무', grad),
    user('b', '27_30215', '정하늘'),
    user('c', '27_20128', '최다른'),
    user('d', '27_20311', '박다솔'),
    user('e', '27_10307', '신입이')
  ];
  it('올해 앞자리를 그대로 써서 전입·전출 할 일이 다시 뜨지 않고, 졸업생 후보는 그대로', () => {
    [true, false].forEach((grad) => {
      const u = users(grad);
      const prefix = studentPrefix(u, 2026);
      const todo = enrollTodo({ rows, users: u, groups: [], runs: [], prefix, domain: 's.kr', nameFormat: 'name', now: Date.parse('2027-02-25T03:00:00Z'), roster: [] });
      expect([grad, prefix, actionable(todo).length, gradCandidates(u, 2026, [], { v: 1, batches: [] }).list.length]).toEqual([grad, '26', 0, 2]);
    });
    // 3월 1일부터는 새 앞자리
    expect(studentPrefix(users(false), 2027)).toBe('27');
  });
});
