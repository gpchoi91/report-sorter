import { enrollRecipients } from './enrollNotify';
import { IEnrollEntry } from './enrollment';

const e = (kind: string, id: string, name: string): IEnrollEntry =>
  ({ kind, id, name, birth: '', from: '', to: '', outDate: '2026-12-01', inDate: '', reason: '', neis: '', teacher: '' }) as IEnrollEntry;

describe('enrollRecipients', () => {
  const homerooms = [{ grade: 2, cls: 3, teacherName: '김담임', teacherEmail: 'k@x' }] as never;
  const course = { key: 'c', grade: 2, block: 'B', section: 1, subject: '화작', short: '화작', teacher: '이교과, 박교과', room: '', course: '', remark: '', students: [] };
  const tt = { byId: { '20301': { id: '20301', courses: [course] } } } as never;
  it('담임과 수업 선생님', () => {
    const r = enrollRecipients([e('전출', '20301', '홍길동')], homerooms, tt);
    expect(r.map((x) => x.name)).toEqual(['김담임', '박교과', '이교과']);
    expect(r[0].items[0].why).toBe('담임');
    expect(r[1].items[0].why).toContain('화작');
  });
  it('수업 명단에 없는 학생은 담임만', () => {
    expect(enrollRecipients([e('전입', '20330', '새학생')], homerooms, tt).map((x) => x.name)).toEqual(['김담임']);
  });
});
