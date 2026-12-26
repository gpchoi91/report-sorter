import { courseLabel, subjectOf, subjectTree, subjectTreeFromSetting } from './subjects';
import { IScheduleGrid } from './schedule';
import { ITeacher } from './teachers';

describe('교과별 묶기', () => {
  const t = (id: string, name: string): ITeacher => ({ id, name, displayName: name, email: `${id}@x`, dept: '', title: '' });
  const teachers = [t('a', '김바상'), t('b', '김바온'), t('c', '최나상'), t('d', '임다상')];
  const grid: IScheduleGrid = {
    sheet: 's', title: '', kind: 'teacher', periods: 7,
    rows: [
      { name: '김바상', slots: [{ day: 0, period: 1, text: '209 화언' }, { day: 0, period: 4, text: '309 논술' }] },
      { name: '김바온', slots: [{ day: 0, period: 1, text: '310 E_물리2' }, { day: 1, period: 1, text: '303 논술' }, { day: 1, period: 2, text: '' }] },
      { name: '최나상', slots: [{ day: 0, period: 2, text: '204 통과' }] },
      { name: '임다상', slots: [{ day: 2, period: 7, text: '창체' }] },
      { name: '홍길동', slots: [{ day: 2, period: 7, text: '새과목' }] }
    ]
  };
  it('과목 약칭으로 교과를 정한다', () => {
    expect(subjectOf('화언')).toBe('국어');
    expect(subjectOf('통과')).toBe('과학');
    expect(subjectOf('없는것')).toBe('기타');
    expect(courseLabel('미적')).toBe('미적 (미적분)');
    expect(courseLabel('경제')).toBe('경제');
  });
  it('교과 › 과목 › 선생님', () => {
    const r = subjectTree(grid, teachers);
    expect(r.groups.map((g) => g.subject)).toEqual(['국어', '과학', '교양·창체']);
    const sci = r.groups[1];
    expect(sci.ids.sort()).toEqual(['b', 'c']);
    expect(sci.courses.map((c) => c.short).sort()).toEqual(['물리2', '통과']);
    const common = r.groups[2];
    expect(common.courses.find((c) => c.short === '논술')!.ids).toEqual(['a', 'b']);
    expect(r.missing).toEqual(['홍길동']);
  });
  it('CHT-5 같은 이름 계정이 둘이면 앞 계정을 고르지 않고 찾지 못한 이름에 넣는다(시간표·관리자 묶음 모두)', () => {
    const two = teachers.concat(t('e', '최나상'));
    const r = subjectTree(grid, two);
    expect(r.groups[1].ids).toEqual(['b']);
    expect(r.missing).toEqual(['최나상', '홍길동']);
    const people = [{ name: '최나상', email: 'gone@x' }, { name: '김바상' }];
    expect(subjectTreeFromSetting([{ name: '과학', courses: [], direct: true, people }], two)).toMatchObject({ groups: [{ ids: ['a'] }], missing: ['최나상'] });
    expect(subjectTreeFromSetting([{ name: '과학', courses: [], direct: true, people: [{ name: '최나상', email: 'E@x' }] }], two)).toMatchObject({ groups: [{ ids: ['e'] }], missing: [] });
  });
});

describe('관리자 교과 묶음: 바로 넣기', () => {
  it('direct면 세부 교과 없이 선생님', () => {
    const tt: ITeacher[] = [{ id: 'a', name: '김가', displayName: '김가', email: 'a@x', dept: '', title: '' }];
    const r = subjectTreeFromSetting([{ name: '국어', courses: [], direct: true, people: [{ name: '김가', email: 'A@x' }, { name: '없음' }] }], tt);
    expect(r.groups[0]).toEqual({ subject: '국어', ids: ['a'], courses: [], direct: true });
    expect(r.missing).toEqual(['없음']);
  });
});
