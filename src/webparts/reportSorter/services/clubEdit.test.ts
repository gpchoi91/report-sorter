import { IClubInfo, clubListRows, fillTeacherEmails, joinClubs, parseClubList, splitClubRows } from './myClass';
import { applyClubEdits, canonicalClub, cleanClubs, clubDirectory } from './clubEdit';

// 2.3.0 동아리 목록(동아리명·담당 교사·수업 위치) + 학생 동아리 편성(학번·이름·동아리명)

const t = (n: string): { name: string; email: string } => ({ name: n, email: `${n}@s.kr` });
const dir: IClubInfo[] = [
  { club: '로봇', teachers: [t('김로봇')], place: '과학실' },
  { club: '방송', teachers: [t('박방송')], place: '방송실' }
];
const m = (id: string, name: string, club: string): { id: string; name: string; club: string } => ({ id, name, club });
const prev = [m('10101', '가온', '로봇'), m('10102', '나래', '방송'), m('10103', '다온', '로봇'), m('10103', '다온', '방송')];

describe('동아리 이름 다듬기', () => {
  it('쉼표로 나누고 겹친 것·빈칸을 뺀다', () => {
    expect(cleanClubs(['로봇, 방송', ' 로봇 ', '', '방 송', '천문;  과학'])).toEqual(['로봇', '방송', '천문', '과학']);
  });
  it('이름에 가운뎃점이 든 동아리는 나누지 않는다', () => {
    const name = '수학·과학 탐구반';
    expect(cleanClubs([`${name}, 로봇`])).toEqual([name, '로봇']);
    const r = applyClubEdits([], [{ club: name, teachers: [], place: '' }], [{ id: '10104', name: '라희', mode: 'set', clubs: [name] }]);
    expect(r.members).toEqual([m('10104', '라희', name)]);
    expect(r.newClubs).toEqual([]);
  });
  it('목록과 학생 수, 목록에 없는 동아리', () => {
    const d = clubDirectory(dir, prev.concat([m('10104', '라희', '천문')]));
    expect(d.map((x) => `${x.club}:${x.students}:${x.listed}`)).toEqual(['로봇:2:true', '방송:2:true', '천문:1:false']);
    expect(d[0].place).toBe('과학실');
  });
  it('띄어쓰기가 달라도 목록에 적힌 이름으로', () => {
    expect(canonicalClub(dir, ' 로 봇').club).toBe('로봇');
    expect(canonicalClub(dir, '천문').known).toBe(false);
  });
});

describe('학생 동아리 바꾸기', () => {
  it('새 학생 넣기', () => {
    const r = applyClubEdits(prev, dir, [{ id: '10104', name: '라희', mode: 'set', clubs: ['로봇'] }]);
    expect(r.members.filter((x) => x.id === '10104')).toEqual([m('10104', '라희', '로봇')]);
    expect(r.changes[0].kind).toBe('add');
    expect(r.newClubs).toEqual([]);
  });
  it('목록에 없는 동아리는 새 동아리로 알려 준다', () => {
    const r = applyClubEdits(prev, dir, [{ id: '10104', name: '라희', mode: 'add', clubs: ['천문'] }]);
    expect(r.changes[0].noTeacher).toEqual(['천문']);
    expect(r.newClubs).toEqual(['천문']);
  });
  it('넣기: 있던 동아리는 그대로 두고 더함', () => {
    const r = applyClubEdits(prev, dir, [{ id: '10101', name: '가온', mode: 'add', clubs: ['방송', '로봇'] }]);
    expect(r.members.filter((x) => x.id === '10101').map((x) => x.club)).toEqual(['로봇', '방송']);
  });
  it('빼기: 고른 것만, 비우면 모두', () => {
    const one = applyClubEdits(prev, dir, [{ id: '10103', name: '다온', mode: 'remove', clubs: ['로봇'] }]);
    expect(one.members.filter((x) => x.id === '10103').map((x) => x.club)).toEqual(['방송']);
    const all = applyClubEdits(prev, dir, [{ id: '10103', name: '다온', mode: 'remove', clubs: [] }]);
    expect(all.members.filter((x) => x.id === '10103')).toHaveLength(0);
    expect(all.members).toHaveLength(2);
  });
  it('바꾸기: 그 학생 줄만 바뀌고 자리도 그대로', () => {
    const r = applyClubEdits(prev, dir, [{ id: '10102', name: '나래', mode: 'set', clubs: ['로 봇'] }]);
    expect(r.members.map((x) => `${x.id}${x.club}`)).toEqual(['10101로봇', '10102로봇', '10103로봇', '10103방송']);
  });
  it('같으면 그대로', () => {
    const r = applyClubEdits(prev, dir, [{ id: '10101', name: '가온', mode: 'set', clubs: ['로봇'] }]);
    expect(r.changes[0].kind).toBe('same');
    expect(r.members).toEqual(prev);
  });
  it('같은 학번에 다른 학생 줄이 있으면 바꾸지 않음', () => {
    const r = applyClubEdits(prev, dir, [{ id: '10101', name: '새학생', mode: 'set', clubs: ['방송'] }]);
    expect(r.changes[0].kind).toBe('conflict');
    expect(r.members).toEqual(prev);
  });
  it('원래 목록은 바꾸지 않는다', () => {
    const copy = JSON.stringify(prev);
    applyClubEdits(prev, dir, [{ id: '10101', name: '가온', mode: 'remove', clubs: [] }]);
    expect(JSON.stringify(prev)).toBe(copy);
  });
});

describe('두 파일 읽고 붙이기', () => {
  it('동아리 목록 읽기', () => {
    const r = parseClubList([
      ['동아리명', '담당 교사', '담당 교사 이메일', '수업 위치'],
      ['로봇', '김로봇, 이로봇', 'a@s.kr, b@s.kr', '과학실'],
      ['로 봇', '다른', '', ''],
      ['천문', '', '', '옥상'],
      ['', '', '', '빈칸']
    ]);
    expect(r.list.map((x) => x.club)).toEqual(['로봇', '천문']);
    expect(r.list[0].teachers).toEqual([{ name: '김로봇', email: 'a@s.kr' }, { name: '이로봇', email: 'b@s.kr' }]);
    expect(r.list[0].place).toBe('과학실');
    expect(r.unread).toBe(1);
    expect(r.warnings.join(' ')).toContain('두 번');
    expect(r.warnings.join(' ')).toContain('담당 교사가 비어');
  });
  it('목록 → 엑셀 줄', () => {
    expect(clubListRows(dir)[1]).toEqual(['로봇', '김로봇', '김로봇@s.kr', '과학실']);
  });
  it('학생 편성에 담당 교사·수업 위치를 붙인다', () => {
    const r = joinClubs([m('10101', '가온', ' 로봇'), m('10104', '라희', '천문')], dir);
    expect(r.list[0]).toEqual({ id: '10101', name: '가온', club: '로봇', teachers: [t('김로봇')], place: '과학실' });
    expect(r.list[1].teachers).toEqual([]);
    expect(r.unknown).toEqual(['천문']);
  });
  it('옛 한 파일을 목록과 편성으로 나눈다', () => {
    const r = splitClubRows([
      { id: '10101', name: '가온', club: '로봇', teachers: [] },
      { id: '10102', name: '나래', club: '로봇', teachers: [t('김로봇')] },
      { id: '10103', name: '다온', club: '로 봇', teachers: [t('다른')] },
      { id: '10104', name: '라희', club: '방송', teachers: [t('박방송')] }
    ]);
    expect(r.dir).toEqual([
      { club: '로봇', teachers: [t('김로봇')], place: '' },
      { club: '방송', teachers: [t('박방송')], place: '' }
    ]);
    expect(r.members.map((x) => x.club)).toEqual(['로봇', '로봇', '로봇', '방송']);
    expect(r.differ).toEqual(['로봇']);
  });
  it('담당 교사 이메일을 이름으로 채운다(같은 이름이 둘이면 비워 둠)', () => {
    const r = fillTeacherEmails(
      [{ club: '로봇', teachers: [{ name: '김로봇' }, { name: '이같음' }, { name: '없음' }], place: '' }],
      [{ name: '김 로봇', email: 'K@s.kr' }, { name: '이같음', email: 'a@s.kr' }, { name: '이같음', email: 'b@s.kr' }]
    );
    expect(r.dir[0].teachers).toEqual([{ name: '김로봇', email: 'k@s.kr' }, { name: '이같음' }, { name: '없음' }]);
    expect(r.filled).toBe(1);
    expect(r.notFound).toEqual(['이같음', '없음']);
  });
});
