import { IScheduleGrid } from './schedule';
import { ITeacher } from './teachers';
import { NO_SUBJECT, rosterGroups } from './ttRoster';

/** 명단에서 선생님 고르기. 이름은 모두 지어낸 것 */
const acc = (name: string, dept: string = '', email: string = `${name}@x`): ITeacher => ({ id: email, name, displayName: name, email, dept: dept || '부서 미지정', title: '' });
const grid = (rows: { [name: string]: string[] }): IScheduleGrid => ({ sheet: 's', title: 't', kind: 'teacher', periods: 7, rows: Object.keys(rows).map((name) => ({ name, slots: rows[name].map((text, i) => ({ day: i % 5, period: 1 + Math.floor(i / 5), text })) })) }) as unknown as IScheduleGrid;
const text = (g: ReturnType<typeof rosterGroups>): string[] => g.map((x) => `${x.subject}: ${x.people.map((p) => p.name).join(' ')}`);

describe('명단에서 선생님 고르기', () => {
  it('교사 시간표에서 가장 많이 맡은 교과로 묶고, 창체·논술만 겹치면 본래 교과에 둔다. 과목을 모르는 분은 맨 뒤', () => {
    const g = rosterGroups([acc('한바람'), acc('새로미'), acc('김하늘')], grid({ 김하늘: ['101 국어', '102 논술', '103 논술'], 한바람: ['201 A_미적', '202 A_미적'], 강사별: ['101 음악'] }));
    expect(text(g)).toEqual(['국어: 김하늘', '수학: 한바람', '예술: 강사별', `${NO_SUBJECT}: 새로미`]);
    expect(g[1].people[0].find).toContain('미적');
  });
  it('관리자가 묶은 교과가 있으면 그것과 그 차례를 따른다', () => {
    const set = [{ name: '체육·예술', courses: [{ name: '음악', people: [{ name: '한바람', email: 'H@x' }] }] }, { name: '국어', direct: true, courses: [], people: [{ name: '김하늘' }] }];
    expect(text(rosterGroups([acc('김하늘'), acc('한바람', '', 'h@x')], grid({ 한바람: ['101 국어'] }), set))).toEqual(['체육·예술: 한바람', '국어: 김하늘']);
  });
  it('이름이 같은 분은 과목이나 부서로 가르고, 같은 이름이 두 번 나오지 않는다', () => {
    // 시간표에 갈라 적힌 이름이 있으면 그 이름 그대로
    expect(text(rosterGroups([acc('이바다', '', 'a@x'), acc('이바다', '', 'b@x')], grid({ '이바다(국어)': ['101 국어'], '이바다(음악)': ['101 음악'] })))).toEqual(['국어: 이바다(국어)', '예술: 이바다(음악)']);
    expect(text(rosterGroups([acc('이바다')], grid({ '이바다(국어)': ['101 국어'], '이바다(음악)': ['101 음악'] })))).toEqual(['국어: 이바다(국어)', '예술: 이바다(음악)']);
    // 관리자가 묶은 교과로
    const set = [{ name: '예술', courses: [{ name: '음악', people: [{ name: '이바다', email: 'b@x' }] }] }, { name: '국어', courses: [{ name: '문학', people: [{ name: '이바다', email: 'a@x' }] }] }];
    expect(text(rosterGroups([acc('이바다', '', 'a@x'), acc('이바다', '', 'b@x')], undefined, set))).toEqual(['예술: 이바다(음악)', '국어: 이바다(국어)']);
    // 계정이 더 많아 누가 시간표의 그분인지 모르면, 시간표의 이름은 그대로 두고 나머지에 같은 분일 수 있다고 적는다
    const mix = rosterGroups([acc('이바다', '교무부', 'a@x'), acc('이바다', '연구부', 'b@x')], grid({ '이바다(국어)': ['101 국어'] }));
    expect(text(mix)).toEqual(['국어: 이바다(국어)', `${NO_SUBJECT}: 이바다(교무부) 이바다(연구부)`]);
    expect(mix[1].people.map((p) => p.same)).toEqual(['이바다(국어)', '이바다(국어)']);
    expect(text(rosterGroups([acc('이바다', '교무부', 'a@x'), acc('이바다', '연구부', 'b@x')], grid({ 이바다: ['101 국어'] })))).toEqual(['국어: 이바다', `${NO_SUBJECT}: 이바다(교무부) 이바다(연구부)`]);
    // 과목을 모르면 부서, 부서도 같으면 번호
    expect(text(rosterGroups([acc('이바다', '교무부', 'a@x'), acc('이바다', '연구부', 'b@x')], undefined))).toEqual([`${NO_SUBJECT}: 이바다(교무부) 이바다(연구부)`]);
    expect(text(rosterGroups([acc('이바다', '교무부', 'a@x'), acc('이바다', '교무부', 'b@x')], undefined))).toEqual([`${NO_SUBJECT}: 이바다(1) 이바다(2)`]);
  });
  it('시간표도 묶음도 못 읽으면 이름만 보여 준다', () => {
    expect(text(rosterGroups([acc('한바람'), acc('김하늘')], undefined))).toEqual([`${NO_SUBJECT}: 김하늘 한바람`]);
    expect(rosterGroups([], undefined)).toEqual([]);
  });
});
