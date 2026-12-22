import { IClubInfo, IClubRow, joinClubs } from './myClass';
import { NO_CLUB_TEACHER, clubGroups, clubHover, clubText, clubsOfStudent, filterClubs } from './clubView';
import { featureTabs } from './guides';

// 이름·동아리는 모두 지어낸 값
const row = (id: string, name: string, club: string, teachers: string[] = [], place?: string): IClubRow => ({ id, name, club, teachers: teachers.map((n) => ({ name: n })), ...(place ? { place } : {}) });

describe("동아리 글: '동아리(선생님)'", () => {
  it('선생님 이름을 괄호에, 두 분이면 쉼표로. 수업 위치는 괄호에 넣지 않는다', () => {
    expect(clubText(row('10101', '가나다', '별빛부', ['김하나'], '1-2반'))).toBe('별빛부(김하나)');
    expect(clubText(row('10101', '가나다', '별빛부', ['김하나', '이두리'], '1-2반'))).toBe('별빛부(김하나, 이두리)');
  });
  it('담당 교사를 모르면 동아리 이름만(빈 괄호나 장소를 보이지 않음), 마우스를 올리면 까닭과 위치', () => {
    const c = row('10101', '가나다', '별빛부', [], '1-2반');
    expect(clubText(c)).toBe('별빛부');
    expect(clubText(row('10101', '가나다', '별빛부', [' ']))).toBe('별빛부');
    expect(clubHover([c])).toBe(`별빛부: ${NO_CLUB_TEACHER} · 수업 위치 1-2반`);
    expect(clubHover([row('10101', '가나다', '별빛부', ['김하나'])])).toBeUndefined();
  });
});

describe('학생의 동아리', () => {
  const list = [row('10101', '가나다', '별빛부'), row('10101', '라마바', '바람부'), row('10102', '사아자', '별빛부'), row('10102', '사아자', '바람부')];
  it('학번이 같아도 이름이 다른 학생(번호를 이어 쓴 전입생)에게는 붙지 않는다', () => {
    expect(clubsOfStudent(list, { id: '10101', name: '라마바' }).map((c) => c.club)).toEqual(['바람부']);
    expect(clubsOfStudent(list, { id: '10101', name: '차카타' })).toEqual([]);
  });
  it('정식 이름으로도 찾고, 두 동아리면 둘 다', () => {
    expect(clubsOfStudent(list, { id: '10101', name: '별명', formalName: '가나다' }).map((c) => c.club)).toEqual(['별빛부']);
    expect(clubsOfStudent(list, { id: '10102', name: '사아자' }).map((c) => c.club)).toEqual(['별빛부', '바람부']);
  });
});

describe('동아리 묶음(수업·분반 조회 › 동아리)', () => {
  const dir: IClubInfo[] = [
    { club: '별빛부', teachers: [{ name: '김하나' }], place: '1-2반' },
    { club: '빈동아리', teachers: [{ name: '박세미' }], place: '' }
  ];
  const members = [
    { id: '20103', name: '가', club: '별 빛부' },
    { id: '10102', name: '나', club: '별빛부' },
    { id: '10102', name: '나', club: '별빛부' },
    { id: '10105', name: '다', club: '목록에없는부' }
  ];
  const groups = clubGroups(joinClubs(members, dir).list, dir);
  it('이름 순, 학생은 학번 순·겹침 없이, 학생이 없는 동아리와 목록에 없는 동아리도 보인다', () => {
    expect(groups.map((g) => [g.club, g.teachers.map((t) => t.name).join(), g.place, g.members.map((m) => m.id).join()])).toEqual([
      ['목록에없는부', '', '', '10105'],
      ['별빛부', '김하나', '1-2반', '10102,20103'],
      ['빈동아리', '박세미', '', '']
    ]);
  });
  it('동아리·선생님·위치·학생 이름·학번으로 거른다', () => {
    const f = (q: string): string[] => filterClubs(groups, q).map((g) => g.club);
    expect(f('')).toHaveLength(3);
    expect(f('별 빛')).toEqual(['별빛부']);
    expect(f('박세미')).toEqual(['빈동아리']);
    expect(f('10105')).toEqual(['목록에없는부']);
    expect(f('없는말')).toEqual([]);
  });
});

describe('동아리 탭 자리', () => {
  it('분반 명단 바로 뒤, 관리자가 저장한 예전 순서에도 분반 명단 뒤에', () => {
    const keys = (order?: string[]): string[] => featureTabs('lookup', order ? { tabs: { lookup: { order } } } : undefined).map((t) => t.key);
    expect(keys().slice(0, 4)).toEqual(['student', 'class', 'course', 'club']);
    expect(keys(['course', 'student', 'class', 'grid', 'status', 'overview', 'homeroom']).slice(0, 3)).toEqual(['course', 'club', 'student']);
  });
});
