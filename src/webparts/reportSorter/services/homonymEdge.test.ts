/**
 * 1.62.0 같은 이름 선생님 괄호 구분(공통 이름 비교 names.ts) 회귀 테스트.
 * - 같은 이름이 없으면 예전(sameTeacher, 괄호 무시)과 똑같다.
 * - 같은 이름(괄호만 다름)이 둘 이상이면 괄호까지 같아야 같은 분, 기본 이름만이면 누구인지 모름.
 * - '나'는 담임 명단 이메일 → 연결표 → 계정 표시 이름의 괄호 순으로 정하고, 모르면 단정하지 않는다.
 */
import {
  HOMONYM_CELL_MSG,
  HOMONYM_ME_MSG,
  ambiguousName,
  appHomonyms,
  appTeacherNames,
  findSameName,
  homonymBases,
  homonymEmail,
  homonymGroups,
  homonymLinks,
  myTeacherName,
  nameKey,
  resolveMyName,
  sameName,
  sameTeacher,
  splitNameCell
} from './names';
import { sameTeacher as ttSameTeacher, buildTimetable } from './timetable';
import { DUTY_KINDS, IDutyDay, dutiesOf, dutyCounts, emailOf, rotate, sk } from './duty';
import { myRow } from './today';
import { enrollRecipients } from './enrollNotify';
import { IEnrollEntry } from './enrollment';
import { subjectTree } from './subjects';
import { IScheduleGrid } from './schedule';
import { ITeacher } from './teachers';
import { FEATURE_TABS, GUIDES } from './guides';

const HOM = ['김영수(국어)', '김영수(수학)', '박철수'];

describe('같은 이름 선생님: 공통 이름 비교', () => {
  it('같은 이름이 없으면 sameName은 sameTeacher와 똑같다(회귀 금지)', () => {
    const pairs: [string, string][] = [
      ['김영연', '김영연'],
      ['김영연', '김영'],
      ['김영연', '김영연 선생님'],
      ['김영연', '김영연(국어)'],
      ['김영연(국어)', '김영연'],
      ['김영연, 이진', '이진'],
      ['김영연(국어)/박철수(수학)', '박철수'],
      ['김영연(국어)/박철수(수학)', '김영연'],
      ['김영연(국어)', '박철수(수학)'],
      ['김영연 박철수', '박철수'],
      ['남궁 민수', '남궁 철'],
      ['박 철수', '박철수'],
      ['김영수(수학)', '김영수(국어)'],
      ['김영연·박철수', '박철수'],
      ['', '김영연'],
      ['김영연', ''],
      ['홍길동', '홍길동 영어']
    ];
    for (const [a, b] of pairs) {
      expect(sameName(a, b)).toBe(sameTeacher(a, b));
      expect(sameName(a, b, [])).toBe(sameTeacher(a, b));
      // 다른 사람의 같은 이름 묶음은 영향 없음
      expect(sameName(a, b, ['최기쁨'])).toBe(sameTeacher(a, b));
    }
    // 예전 가져오기 경로(timetable)도 같은 함수
    expect(ttSameTeacher).toBe(sameTeacher);
  });

  it('같은 이름 묶음: 괄호까지 같아야 같은 분, 기본 이름만이면 누구와도 같지 않다', () => {
    const hom = homonymBases(HOM);
    expect(hom).toEqual(['김영수']);
    expect(sameName('김영수(국어)', '김영수(국어)', hom)).toBe(true);
    expect(sameName('김영수 (국어)', '김영수(국어) 선생님', hom)).toBe(true);
    expect(sameName('김영수(국어)', '김영수(수학)', hom)).toBe(false);
    expect(sameName('김영수(국어)', '김영수', hom)).toBe(false);
    expect(sameName('김영수', '김영수(국어)', hom)).toBe(false);
    expect(sameName('김영수', '김영수', hom)).toBe(false);
    // 여러 분이 적힌 칸
    expect(sameName('김영수(국어), 박철수', '박철수', hom)).toBe(true);
    expect(sameName('김영수(국어)/박철수', '김영수(국어)', hom)).toBe(true);
    expect(sameName('김영수(수학)/박철수', '김영수(국어)', hom)).toBe(false);
    // 묶음 밖 이름은 예전처럼 괄호 무시
    expect(sameName('박철수(체육)', '박철수', hom)).toBe(true);
  });

  it('homonymBases·homonymGroups·ambiguousName·splitNameCell', () => {
    expect(homonymBases(['김영수(국어)', '김영수(국어)', '김영수'])).toEqual([]);
    expect(homonymBases(['김영수(국어), 이진', '김영수(수학)'])).toEqual(['김영수']);
    expect(homonymGroups(['김영수(수학)', '김영수 (국어)', '박철수', '이진(영어)', '이진(과학)'])).toEqual([
      { base: '김영수', names: ['김영수(국어)', '김영수(수학)'] },
      { base: '이진', names: ['이진(과학)', '이진(영어)'] }
    ]);
    expect(ambiguousName('김영수', ['김영수'])).toBe(true);
    expect(ambiguousName('김영수 선생님', ['김영수'])).toBe(true);
    expect(ambiguousName('김영수(국어)', ['김영수'])).toBe(false);
    expect(ambiguousName('김영수', [])).toBe(false);
    expect(splitNameCell('김영수(국어), 박철수')).toEqual(['김영수(국어)', '박철수']);
    expect(nameKey(' 김영수 ( 국어 ) 선생님')).toBe('김영수(국어)');
  });

  it('findSameName: 같은 글자 먼저, 같은 이름 묶음이면 괄호까지', () => {
    const list = ['김영수(국어)', '김영수(수학)', '최 기쁨(정보)'];
    const hom = homonymBases(list);
    expect(findSameName(list, '김영수(수학)', hom)).toBe('김영수(수학)');
    expect(findSameName(list, '김영수', hom)).toBeUndefined();
    expect(findSameName(list, '최기쁨', hom)).toBe('최 기쁨(정보)');
    // 같은 이름이 없으면 예전처럼 느슨하게
    expect(findSameName(['김영수(국어)'], '김영수', [])).toBe('김영수(국어)');
  });
});

describe('같은 이름 선생님: 나는 누구인가', () => {
  const me = (displayName: string, mail: string): { displayName: string; mail: string; userPrincipalName: string } => ({ displayName, mail, userPrincipalName: mail });
  const homerooms = [
    { grade: 2, cls: 3, teacherName: '김영수(국어)', teacherEmail: 'kor@x' },
    { grade: 2, cls: 4, teacherName: '이진', teacherEmail: 'lee@x' }
  ];

  it('같은 이름이 없으면 예전 그대로(계정 표시 이름에서 괄호 뗀 이름)', () => {
    const r = resolveMyName(me('박철수 (대진고)', 'park@x'), HOM, homerooms, []);
    expect(r).toMatchObject({ name: '박철수', base: '박철수', unknown: false });
  });

  it('(a) 담임 명단 이메일 → 그 줄 이름', () => {
    expect(resolveMyName(me('김영수', 'KOR@x'), HOM, homerooms, [])).toMatchObject({ name: '김영수(국어)', unknown: false, via: 'homeroom' });
  });

  it('(b) 담임 명단에 없으면 관리자 연결표', () => {
    const links = [{ name: '김영수(수학)', email: 'math@x' }];
    expect(resolveMyName(me('김영수', 'math@x'), HOM, homerooms, links)).toMatchObject({ name: '김영수(수학)', unknown: false, via: 'link' });
  });

  it('(c) 계정 표시 이름 자체에 명단의 괄호가 있으면 그대로', () => {
    expect(resolveMyName(me('김영수(수학)', 'm2@x'), HOM, homerooms, [])).toMatchObject({ name: '김영수(수학)', via: 'display' });
    // 명단에 없는 괄호(소속 등)는 쓰지 않는다
    expect(resolveMyName(me('김영수(대진고)', 'm3@x'), HOM, homerooms, []).unknown).toBe(true);
  });

  it('모르면 단정하지 않는다: 기본 이름 그대로 + unknown, 어느 칸과도 같지 않음', () => {
    const r = resolveMyName(me('김영수', 'who@x'), HOM, homerooms, []);
    expect(r).toMatchObject({ name: '김영수', unknown: true });
    expect(sameName('김영수(국어)', r.name, r.homonyms)).toBe(false);
    expect(HOMONYM_ME_MSG).toBe('같은 이름 선생님이 있어 누구인지 확인하지 못했습니다. 관리자에게 계정 연결을 부탁해 주세요.');
  });

  it('앱 자료(수업 편성·담임 명단·연결표)로 판정하고, 화면이 아는 이름을 더할 수 있다', () => {
    const data = {
      me: { id: 'me', ...me('김영수', 'math@x') },
      homerooms: homerooms as never,
      timetable: { courses: [{ teacher: '김영수(국어)/박철수' }, { teacher: '김영수(수학)' }] } as never,
      settings: { homonyms: [{ name: '김영수(수학)', email: 'math@x' }, { name: '', email: 'x@x' }] }
    };
    expect(appTeacherNames(data)).toEqual(['김영수(국어)', '박철수', '김영수(수학)', '이진']);
    expect(homonymLinks(data.settings)).toEqual([{ name: '김영수(수학)', email: 'math@x' }]);
    expect(appHomonyms(data)).toEqual(['김영수']);
    expect(myTeacherName(data).name).toBe('김영수(수학)');
    // 같은 이름이 당번표에만 있어도(화면이 더한 이름) 판정
    const plain = { ...data, timetable: undefined, homerooms: [], settings: {} };
    expect(myTeacherName(plain).unknown).toBe(false);
    expect(myTeacherName(plain, ['김영수(국어)', '김영수(수학)']).unknown).toBe(true);
  });
});

describe('같은 이름 선생님: 이름 → 계정(채팅·알림)', () => {
  const homerooms = [{ teacherName: '김영수(국어)', teacherEmail: 'KOR@x' }];
  const links = [{ name: '김영수(수학)', email: 'math@x' }];
  const hom = ['김영수'];

  it('homonymEmail: 묶음 밖은 normal, 괄호 이름은 담임 명단·연결표, 기본 이름만·연결 없음은 unknown', () => {
    expect(homonymEmail('박철수', hom, homerooms, links)).toEqual({ kind: 'normal' });
    expect(homonymEmail('김영수(국어)', hom, homerooms, links)).toEqual({ kind: 'email', email: 'kor@x' });
    expect(homonymEmail('김영수 (수학)', hom, homerooms, links)).toEqual({ kind: 'email', email: 'math@x' });
    expect(homonymEmail('김영수(과학)', hom, homerooms, links)).toEqual({ kind: 'unknown' });
    expect(homonymEmail('김영수', hom, homerooms, links)).toEqual({ kind: 'unknown' });
    expect(homonymEmail('김영수', [], homerooms, links)).toEqual({ kind: 'normal' });
  });

  it('당번 emailOf: 같은 이름이 없으면 예전 그대로, 있으면 괄호 이름으로만', () => {
    const accounts = [
      { name: '김영수', email: 'kor@x' },
      { name: '김영수', email: 'math@x' },
      { name: '박철수', email: 'park@x' }
    ];
    expect(emailOf('박철수', [], accounts)).toBe('park@x');
    // 선생님 시트에 괄호 이름·이메일이 있으면 그것
    const sheet = [
      { name: '김영수(국어)', email: 'kor@x' },
      { name: '김영수(수학)', email: 'math@x' }
    ];
    expect(emailOf('김영수(수학)', sheet, accounts)).toBe('math@x');
    expect(emailOf('김영수', sheet, accounts)).toBeUndefined();
    // 시트에 이메일이 없으면 연결표
    const noMail = [
      { name: '김영수(국어)', email: '' },
      { name: '김영수(수학)', email: '' }
    ];
    expect(emailOf('김영수(수학)', noMail, accounts, undefined, { links })).toBe('math@x');
    expect(emailOf('김영수(수학)', noMail, accounts)).toBeUndefined();
  });

  const ent = (id: string): IEnrollEntry => ({ kind: '전출', id, name: '갑', birth: '', from: '', to: '', outDate: '2026-12-01', inDate: '', reason: '', neis: '', teacher: '' }) as IEnrollEntry;
  const course = (teacher: string): object => ({ key: teacher, grade: 2, block: 'B', section: 1, subject: '화작', short: '화작', teacher, room: '', course: '', remark: '', students: [] });

  it('학적변동 1:1 알림: 같은 이름 선생님은 괄호 이름 그대로, 계정은 담임 명단·연결표, 모르면 unknown(보내지 않음)', () => {
    const hrs = [{ grade: 2, cls: 3, teacherName: '김영수(국어)', teacherEmail: 'kor@x' }] as never;
    const tt = { byId: { '20301': { id: '20301', courses: [course('김영수(국어)'), course('김영수(수학)'), course('김영수')] } } } as never;
    const r = enrollRecipients([ent('20301')], hrs, tt, links);
    expect(r.map((x) => [x.name, x.email || '', !!x.unknown])).toEqual([
      ['김영수', '', true],
      ['김영수(국어)', 'kor@x', false],
      ['김영수(수학)', 'math@x', false]
    ]);
    // 담임이 같은 과목 수업도 하면 한 분(담임)으로
    expect(r[1].items.map((x) => x.why)).toEqual(['담임']);
  });

  it('학적변동 1:1 알림: 같은 이름이 없으면 예전처럼 괄호를 떼고 합친다', () => {
    const hrs = [{ grade: 2, cls: 3, teacherName: '김담임', teacherEmail: 'k@x' }] as never;
    const tt = { byId: { '20301': { id: '20301', courses: [course('이교과(국어)'), course('김담임(수학)')] } } } as never;
    const r = enrollRecipients([ent('20301')], hrs, tt);
    expect(r.map((x) => x.name)).toEqual(['김담임', '이교과']);
    expect(r.some((x) => 'unknown' in x)).toBe(false);
  });

  it('교과 묶음(subjectTree): 같은 이름 선생님은 담임 명단·연결표 이메일로 계정을 정하고, 모르면 명단에 없는 이름', () => {
    const teachers = [
      { id: 'k', name: '김영수', email: 'kor@x' },
      { id: 'm', name: '김영수', email: 'math@x' }
    ] as ITeacher[];
    const grid: IScheduleGrid = {
      sheet: 't',
      title: 't',
      kind: 'teacher',
      periods: 7,
      rows: [
        { name: '김영수(국어)', slots: [{ day: 0, period: 1, text: '209 화언' }] },
        { name: '김영수(수학)', slots: [{ day: 0, period: 2, text: '210 미적' }] },
        { name: '김영수(과학)', slots: [{ day: 0, period: 3, text: '204 통과' }] }
      ]
    };
    const r = subjectTree(grid, teachers, { homerooms, links });
    const ids = r.groups.reduce((a: string[], g) => a.concat(g.ids), []).sort();
    expect(ids).toEqual(['k', 'm']);
    expect(r.missing).toEqual(['김영수(과학)']);
  });
});

describe('같은 이름 선생님: 시간표·당번·수업 편성', () => {
  const grid: IScheduleGrid = {
    sheet: 't',
    title: 't',
    kind: 'teacher',
    periods: 7,
    rows: [
      { name: '김영수(국어)', slots: [] },
      { name: '김영수(수학)', slots: [] },
      { name: '최 기쁨(정보)', slots: [] }
    ]
  };

  it('myRow: 괄호까지 같은 줄, 기본 이름만이면 줄 없음, 같은 이름 없으면 예전처럼', () => {
    expect(myRow(grid, '김영수(수학)')!.name).toBe('김영수(수학)');
    expect(myRow(grid, '김영수')).toBeUndefined();
    expect(myRow(grid, '최기쁨')!.name).toBe('최 기쁨(정보)');
    expect(myRow({ ...grid, rows: [{ name: '김영수(국어)', slots: [] }] }, '김영수')!.name).toBe('김영수(국어)');
  });

  const chapel = DUTY_KINDS[0];
  const days: IDutyDay[] = [
    { date: '2026-12-10', cells: { [sk(chapel.key, '감독 1')]: '김영수(국어)', [sk(chapel.key, '감독 2')]: '김영수(수학)' }, rows: {}, note: '' },
    { date: '2026-12-11', cells: { [sk(chapel.key, '감독 1')]: '김영수', [sk(chapel.key, '감독 2')]: '박철수' }, rows: {}, note: '' }
  ];

  it('dutiesOf: 내 괄호 이름 칸만, 기본 이름만 적힌 칸은 누구 것도 아님', () => {
    expect(dutiesOf(days, '김영수(국어)').map((d) => `${d.date} ${d.slot}`)).toEqual(['2026-12-10 감독 1']);
    expect(dutiesOf(days, '김영수(수학)').map((d) => `${d.date} ${d.slot}`)).toEqual(['2026-12-10 감독 2']);
    expect(dutiesOf(days, '김영수')).toEqual([]);
    expect(dutiesOf(days, '박철수').map((d) => d.date)).toEqual(['2026-12-11']);
    // 당번표에는 한 분만 있어도 화면이 아는 같은 이름 목록(시간표 등)을 넘기면 그 규칙으로
    const one: IDutyDay[] = [{ date: '2026-12-10', cells: { [sk(chapel.key, '감독 1')]: '김영수' }, rows: {}, note: '' }];
    expect(dutiesOf(one, '김영수(국어)').length).toBe(1);
    expect(dutiesOf(one, '김영수(국어)', undefined, ['김영수']).length).toBe(0);
    expect(HOMONYM_CELL_MSG).toBe('같은 이름 선생님이 있어 괄호로 과목을 적어 주세요.');
  });

  it('당번 횟수: 기본 이름만 적힌 칸은 따로 센다, 같은 이름 없으면 예전처럼 명단 이름으로 맞춘다', () => {
    const cells = [
      { date: '2026-12-10', name: '김영수(국어)' },
      { date: '2026-12-11', name: '김영수' },
      { date: '2026-12-11', name: '최기쁨' }
    ];
    const c = dutyCounts(cells, ['김영수(국어)', '김영수(수학)', '최기쁨(정보)'], { from: '2026-12-01', to: '2026-12-31' });
    const by = (n: string): number => (c.find((x) => x.name === n) || { year: -1 }).year;
    expect(by('김영수(국어)')).toBe(1);
    expect(by('김영수(수학)')).toBe(0);
    expect(by('김영수')).toBe(1);
    expect(by('최기쁨(정보)')).toBe(1);
  });

  it('순번 이어 가기: 같은 이름 선생님은 괄호까지 같은 분 다음부터', () => {
    const out = rotate(['2026-12-14'], ['a'], ['김영수(국어)', '김영수(수학)', '박철수'], {}, false, '김영수(수학)');
    expect(out['2026-12-14'].a).toBe('박철수');
  });

  it('수업 편성: 같은 강의실 두 줄의 교사가 같은 이름 다른 분이면 둘 다 남긴다(같은 이름 없으면 예전처럼 합침)', () => {
    const CH = ['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목'];
    const EH = ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'];
    const crow = (teacher: string): (string | number)[] => [2, 'A', 1, '체육', '', teacher, 0, '', '', '체육관', '체육(2)', '체육'];
    const build = (a: string, b: string): string =>
      buildTimetable([['학년도', 2026], [], CH, crow(a), crow(b)], [['편성'], EH, [2026, 2, '2학년', '1반', 1, '홍길동', '', '체육(2)', '체육관']], []).courses[0].teacher;
    expect(build('김영수(국어)', '김영수(수학)')).toBe('김영수(국어), 김영수(수학)');
    expect(build('김영수', '김영수(체육)')).toBe('김영수');
  });
});

describe('같은 이름 선생님: 안내·관리 탭', () => {
  it('관리 › 같은 이름 선생님 탭이 교과·부서 묶음 옆에 있다', () => {
    const keys = FEATURE_TABS.admin.map((t) => t.key);
    expect(keys.indexOf('homonyms')).toBe(keys.indexOf('subjects') + 1);
    expect(FEATURE_TABS.admin.find((t) => t.key === 'homonyms')!.name).toBe('같은 이름 선생님');
  });

  it("사용 안내에 괄호로 과목을 적으라는 한 줄", () => {
    const home = GUIDES.find((g) => g.id === 'home')!;
    expect(home.lines.some((l) => l.text === "같은 이름 선생님은 시간표·명단에 '김영수(국어)'처럼 괄호로 과목을 적어 주세요.")).toBe(true);
  });
});
