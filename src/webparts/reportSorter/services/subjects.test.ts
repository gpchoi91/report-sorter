import { courseLabel, subjectOf, subjectTree, subjectTreeFromSetting } from './subjects';
import { IScheduleGrid } from './schedule';
import { ITeacher } from './teachers';

describe('교과별 묶기', () => {
  const t = (id: string, name: string): ITeacher => ({ id, name, displayName: name, email: `${id}@x`, dept: '', title: '' });
  const teachers = [t('a', '김곤선'), t('b', '김애숙'), t('c', '최기쁨'), t('d', '임지예')];
  const grid: IScheduleGrid = {
    sheet: 's', title: '', kind: 'teacher', periods: 7,
    rows: [
      { name: '김곤선', slots: [{ day: 0, period: 1, text: '209 화언' }, { day: 0, period: 4, text: '309 논술' }] },
      { name: '김애숙', slots: [{ day: 0, period: 1, text: '310 E_물리2' }, { day: 1, period: 1, text: '303 논술' }, { day: 1, period: 2, text: '' }] },
      { name: '최기쁨', slots: [{ day: 0, period: 2, text: '204 통과' }] },
      { name: '임지예', slots: [{ day: 2, period: 7, text: '창체' }] },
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
});

describe('관리자 교과 묶음: 바로 넣기', () => {
  it('direct면 세부 교과 없이 선생님', () => {
    const tt: ITeacher[] = [{ id: 'a', name: '김가', displayName: '김가', email: 'a@x', dept: '', title: '' }];
    const r = subjectTreeFromSetting([{ name: '국어', courses: [], direct: true, people: [{ name: '김가', email: 'A@x' }, { name: '없음' }] }], tt);
    expect(r.groups[0]).toEqual({ subject: '국어', ids: ['a'], courses: [], direct: true });
    expect(r.missing).toEqual(['없음']);
  });
});
