/** 5회차 R5B-1·R5B-2: 번호가 바뀐 학생의 반 파일 옮기기 짝, 수강의 같은 번호가 다른 학생일 때 받는 선생님. 이름은 지어낸 것 */
import { IStudent } from './classify';
import { enrollRecipients } from './enrollNotify';
import { IEnrollEntry } from './enrollment';
import { attendRecipients, classTeachers, notEnrolled, studentLines } from './myClass';
import { mergePrevious, numberMoves } from './myClassStore';
import { buildTimetable } from './timetable';

const S = (id: string, name: string, formalName?: string): IStudent => ({ grade: Number(id[0]), cls: Number(id.slice(1, 3)), num: Number(id.slice(3)), name, ...(formalName ? { formalName } : {}) });
const pairs = (old: IStudent[], now: IStudent[]): string[] => {
  const r = numberMoves(old, now);
  return r.moves.map((m) => `${m.from}>${m.to}`).concat(r.unsure.map((m) => `${m.from}?`));
};

describe('번호가 바뀐 학생 찾기(numberMoves)', () => {
  it('번호를 맞바꾼 두 학생은 저마다 제 번호로', () => {
    expect(pairs([S('20101', '가나라'), S('20102', '다라마')], [S('20102', '가나라'), S('20101', '다라마')])).toEqual(['20101>20102', '20102>20101']);
  });
  it('같은 이름 학생이 번호를 바꾸면 그 이름은 모두 확인 대상', () => {
    // 20105 자리는 이름이 그대로여도 다른 학생일 수 있다
    expect(pairs([S('20102', '가나라'), S('20105', '가나라')], [S('20105', '가나라'), S('20106', '가나라')])).toEqual(['20102?', '20105?']);
    // 다른 반 같은 이름 학생과 반을 맞바꿨을 수 있다
    expect(pairs([S('20102', '가나라'), S('20305', '가나라')], [S('20103', '가나라'), S('20306', '가나라')])).toEqual(['20102?', '20305?']);
  });
  it('같은 이름 전입생이 더해지거나 둘 중 하나가 빠진 것은 번호가 바뀐 것이 아님', () => {
    expect(pairs([S('20102', '가나라')], [S('20102', '가나라'), S('20107', '가나라')])).toEqual([]);
    expect(pairs([S('20102', '가나라'), S('20107', '가나라')], [S('20102', '가나라')])).toEqual([]);
  });
  it('반이 바뀐 학생은 확인 대상, 학년이 다른 같은 이름은 다른 학생, 정식 이름도 같은 학생', () => {
    expect(pairs([S('20102', '가나라')], [S('20203', '가나라')])).toEqual(['20102?']);
    expect(pairs([S('20102', '가나라')], [S('30103', '가나라')])).toEqual([]);
    expect(pairs([S('20102', '단비', 'TEST NAME')], [S('20103', 'Test Name')])).toEqual(['20102>20103']);
  });
});

it('전화만 넣은 명단을 올려도 반 파일의 생년월일이 지워지지 않는다', () => {
  const d = (id: string, more: object): any => ({ id, grade: 2, cls: 1, num: 3, name: '가나라', ...more });
  expect(mergePrevious([d('20103', { birth: '', phone: '2' })], { students: [d('20102', { birth: '2010.01.01.', phone: '1' })], counsels: [] }).students[0]).toMatchObject({ birth: '2010.01.01.', phone: '2' });
});

describe('수강의 같은 번호가 다른 학생(R5B-2)', () => {
  // 수강은 옛 번호: 20102 정가차 = 물리학, 20103 윤가카 = 생명과학. 새 명단에서 정가차가 20103
  const course = [['학년도', '2027', '학기', '1'], ['학년', '블록', '이동반', '개설강의실', '과목', '교사'], ['2', 'A', '1', 'A201', '물리학', '물리쌤'], ['2', 'A', '2', 'A202', '생명과학', '생명쌤']];
  const enroll = [
    ['학년도', '학기', '학년', '반', '번호', '성명', '개설강의실', '개설과목'],
    ['2027', '1', '2', '1', '2', '정가차', 'A201', '물리학'],
    ['2027', '1', '2', '1', '3', '윤가카', 'A202', '생명과학']
  ];
  const tt = buildTimetable(course, enroll, [S('20103', '정가차'), S('20104', '윤가카')]);
  const row = { name: '2-1', slots: [{ day: 0, period: 1, text: 'A' }, { day: 0, period: 2, text: '국어 국어쌤' }] } as any;
  const clubs = [{ id: '20103', name: '윤가카', club: '생물부', teachers: [{ name: '생물부쌤' }] }];
  const jung = { id: '20103', name: '정가차' };
  const MON = '2027-03-08';

  it('결석: 옛 번호 학생의 선생님께 가지 않고 모르는 교시로 알린다', () => {
    const r = attendRecipients({ kind: '결석', students: [jung], dates: [MON], row, tt, teacherNames: ['국어쌤'] });
    expect(r.list.map((x) => x.name)).toEqual(['국어쌤']);
    expect(r.unknownSlots.map((x) => x.period)).toEqual([1]);
    // 수강과 번호·이름이 맞는 학생은 그대로
    expect(attendRecipients({ kind: '결석', students: [{ id: '20102', name: '정가차' }], dates: [MON], row, tt, teacherNames: ['국어쌤'] }).list.map((x) => x.name)).toEqual(['국어쌤', '물리쌤']);
  });

  it('전출: 전출생의 번호를 새 학생이 이어 써도 두 학생의 선생님이 섞이지 않는다', () => {
    const yoon = { id: '20103', name: '윤가카' };
    const classList = classTeachers(tt, [jung, yoon], clubs, row, ['국어쌤']);
    const go = (s: typeof jung, more: object = { classList }): string[] =>
      attendRecipients({ kind: '전출', students: [s], dates: [MON], tt, clubs, ...more }).list.map((x) => x.name);
    expect(go(yoon)).toEqual(['국어쌤', '생명쌤', '생물부쌤']);
    expect(go(jung)).toEqual(['국어쌤']);
    expect(go(yoon, {})).toEqual(['생명쌤', '생물부쌤']);
    expect(go(jung, {})).toEqual([]);
    expect([notEnrolled(tt, yoon), notEnrolled(tt, jung)]).toEqual([false, true]);
  });

  it('학생별 수업 목록에도 다른 학생의 수업·동아리가 나오지 않는다', () => {
    expect(studentLines(tt, jung, clubs)).toEqual([]);
    expect(studentLines(tt, { id: '20103', name: '윤가카' }, clubs).map((x) => x.subject)).toEqual(['생명과학', '생물부']);
  });

  it('수강에 정식 이름으로 적힌 학생은 같은 학생, 수강 자료가 없는 학년은 알리지 않는다', () => {
    expect(notEnrolled(tt, { id: '20103', name: '단비', formalName: '윤가카' })).toBe(false);
    expect(notEnrolled(tt, { id: '10103', name: '단비' })).toBe(false);
    expect(notEnrolled(undefined, jung)).toBe(false);
  });

  it('학적변동 1:1 알림도 이름이 다른 학생의 교과 선생님께 가지 않는다', () => {
    const e = (id: string, name: string): IEnrollEntry => ({ kind: '전출', id, name }) as unknown as IEnrollEntry;
    const hr = [{ grade: 2, cls: 1, teacherName: '담임쌤' }] as any;
    expect(enrollRecipients([e('20103', '정가차')], hr, tt).map((x) => x.name)).toEqual(['담임쌤']);
    expect(enrollRecipients([e('20103', '윤가카')], hr, tt).map((x) => x.name)).toEqual(['담임쌤', '생명쌤']);
  });
});
