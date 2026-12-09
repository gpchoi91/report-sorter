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
    // 2회차 I2: 기본 이름만 적힌 교과 '김영수'는 같은 이름 선생님 모두에게(알림 원칙) — 따로 '모름' 줄이 남지 않는다
    expect(r.map((x) => [x.name, x.email || '', !!x.unknown])).toEqual([
      ['김영수(국어)', 'kor@x', false],
      ['김영수(수학)', 'math@x', false]
    ]);
    // 담임이 같은 과목 수업도 하면 한 분(담임)으로
    expect(r[0].items.map((x) => x.why)).toEqual(['담임']);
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

// ---------------------------------------------------------------- 1.62 검토 1회차 반영(X팀)
import {
  HOMONYM_SENT_BOTH,
  HOMONYM_SHARED_MSG,
  homonymSentNote,
  applyHomonymEdits,
  deniedByHomonym,
  isMeStrict,
  mineOf,
  nameBase,
  nameParen,
  sharedEmails
} from './names';
import { DEFAULT_CONFIG, IAppConfig, homonymDeniedClasses, isClassChangeManager, myClasses } from './config';
import { isDutyManager, overlappingRequests, IDutyRequest } from './duty';
import { dutyManagerDenied, dutyPoolNames } from './dutyPoolSync';
import { myDutiesView, myRowView } from './today';
import { planReminders as planDutyReminders } from './dutyRemind';
import { noticeHtml, reminderHtml, splitSharedNotice, INotice } from './classChange';
import { folderTeacher, pickClassFolder, rosterMismatches, sameFolderTeacher } from './classFolder';
import { IHomeroom } from './classify';

describe('1회차 X팀: 이름 칸 나누기·전각 괄호(C 낮음)', () => {
  it('전각 괄호는 반각으로, 괄호 안 슬래시는 나누지 않고, 괄호 뒤 공백 + 다음 이름은 나눈다', () => {
    expect(splitNameCell('김영수（수학）')).toEqual(['김영수(수학)']);
    expect(nameParen('김영수（수학）')).toBe('수학');
    expect(nameBase('김영수（수학）')).toBe('김영수');
    expect(splitNameCell('김영수(국어) 박철수(수학)')).toEqual(['김영수(국어)', '박철수(수학)']);
    expect(splitNameCell('김영수(국어/문학)')).toEqual(['김영수(국어/문학)']);
    expect(splitNameCell('김영수(국어) 선생님')).toEqual(['김영수(국어)']);
    expect(splitNameCell('김영수 (국어)')).toEqual(['김영수(국어)']);
    // 예전 나누기는 그대로
    expect(splitNameCell('김영연, 이진/박철수·최기쁨')).toEqual(['김영연', '이진', '박철수', '최기쁨']);
    const hom = homonymBases(['김영수(국어)', '김영수（수학）']);
    expect(hom).toEqual(['김영수']);
    expect(sameName('김영수(국어) 박철수(수학)', '박철수', hom)).toBe(true);
    expect(sameName('김영수(국어) 박철수(수학)', '김영수(국어)', hom)).toBe(true);
    expect(sameName('김영수（수학）', '김영수(수학)', hom)).toBe(true);
    expect(sameName('김영수(국어/문학)', '김영수(수학)', homonymBases(['김영수(국어/문학)', '김영수(수학)']))).toBe(false);
  });
});

describe('1회차 X팀: 연결표·같은 분(C4·C5·C7)', () => {
  const me = { displayName: '김영수', mail: 'kor@x', userPrincipalName: 'kor@x' };
  it('C5: 지금 어떤 명단에도 없는 연결 이름은 같은 이름 묶음을 만들지 않는다(풀이에만 쓴다)', () => {
    const data = {
      me: { id: 'me', ...me },
      homerooms: [] as never,
      timetable: { courses: [{ teacher: '김영수' }] } as never,
      settings: { homonyms: [{ name: '김영수(국어)', email: 'kor@x' }, { name: '김영수(수학)', email: 'math@x' }] }
    };
    expect(appTeacherNames(data)).toEqual(['김영수']);
    expect(appHomonyms(data)).toEqual([]);
    const w = myTeacherName(data);
    expect(w).toMatchObject({ name: '김영수', unknown: false });
    // 전출 뒤에도 남은 분의 '김영수' 칸은 예전처럼 내 칸
    expect(mineOf('김영수', w)).toBe('mine');
  });
  it('C4: 한 계정에 괄호 이름 여러 개 연결 → 같은 분(어느 괄호 칸이든 내 칸)', () => {
    const names = ['김영수(국)', '김영수(국어)', '김영수(수학)'];
    const links = [{ name: '김영수(국)', email: 'kor@x' }, { name: '김영수(국어)', email: 'KOR@x' }];
    const w = resolveMyName(me, names, [], links);
    expect(w.unknown).toBe(false);
    expect(w.aliases).toEqual(['김영수(국)', '김영수(국어)']);
    expect(mineOf('김영수(국)', w)).toBe('mine');
    expect(mineOf('김영수(국어)', w)).toBe('mine');
    expect(mineOf('김영수(수학)', w)).toBeUndefined();
  });
  it('C7: 당번 선생님 시트의 괄호 이름+이메일도 나 정하기에 쓴다(담임 명단 → 당번 시트 → 연결표)', () => {
    const names = ['김영수(국어)', '김영수(수학)'];
    expect(resolveMyName(me, names, [], [], []).unknown).toBe(true);
    expect(resolveMyName(me, names, [], [], [{ name: '김영수(국어)', email: 'kor@x' }])).toMatchObject({ name: '김영수(국어)', via: 'sheet' });
    // 담임 명단이 먼저
    const hr = [{ teacherName: '김영수(수학)', teacherEmail: 'kor@x' }];
    expect(resolveMyName(me, names, hr, [{ name: '김영수(국어)', email: 'kor@x' }], [{ name: '김영수(국어)', email: 'kor@x' }]).name).toBe('김영수(수학)');
    // 이름 → 계정도 당번 시트 이메일로
    expect(homonymEmail('김영수(국어)', ['김영수'], [], [], [{ name: '김영수(국어)', email: 'K@x' }])).toEqual({ kind: 'email', email: 'k@x' });
  });
  it('I2: 저장 직전 다시 읽은 연결표에 내가 더하거나 뺀 것만 반영(다른 관리자가 더한 연결은 남는다)', () => {
    const latest = [{ name: '김영수(국어)', email: 'kor@x' }, { name: '이진(과학)', email: 'lee@x' }];
    expect(applyHomonymEdits(latest, [{ name: '김영수 (수학)', email: 'MATH@x', account: '김영수' }])).toEqual([
      { name: '김영수(국어)', email: 'kor@x' },
      { name: '이진(과학)', email: 'lee@x' },
      { name: '김영수(수학)', email: 'math@x', account: '김영수' }
    ]);
    // 마지막(내 화면의) 연결을 풀어도 그사이 남이 더한 줄은 그대로
    expect(applyHomonymEdits(latest, [{ name: '김영수(국어)' }])).toEqual([{ name: '이진(과학)', email: 'lee@x' }]);
    expect(applyHomonymEdits(undefined, [{ name: '김영수(국어)' }])).toEqual([]);
    // 같은 이름 다시 연결 = 바꾸기
    expect(applyHomonymEdits(latest, [{ name: '김영수(국어)', email: 'new@x' }]).filter((l) => l.name === '김영수(국어)')).toEqual([{ name: '김영수(국어)', email: 'new@x' }]);
  });
});

describe('1회차 X팀 핵심 원칙: 보기는 두 분 모두에게(C2)', () => {
  const chapel = DUTY_KINDS[0];
  const days: IDutyDay[] = [
    { date: '2026-12-10', cells: { [sk(chapel.key, '감독 1')]: '김영수', [sk(chapel.key, '감독 2')]: '박철수' }, rows: {}, note: '' },
    { date: '2026-12-11', cells: { [sk(chapel.key, '감독 1')]: '김영수(국어)', [sk(chapel.key, '감독 2')]: '김영수(수학)' }, rows: {}, note: '' }
  ];
  const kor = resolveMyName({ displayName: '김영수', mail: 'kor@x' }, ['김영수(국어)', '김영수(수학)'], [{ teacherName: '김영수(국어)', teacherEmail: 'kor@x' }]);
  const who = resolveMyName({ displayName: '김영수', mail: 'who@x' }, ['김영수(국어)', '김영수(수학)']);
  it('기본 이름만 적힌 같은 이름 칸은 두 분 모두에게 shared로 보인다(누구인지 모르는 나도)', () => {
    expect(mineOf('김영수', kor)).toBe('shared');
    expect(mineOf('김영수(국어)', kor)).toBe('mine');
    expect(mineOf('김영수(수학)', kor)).toBeUndefined();
    expect(mineOf('김영수', who)).toBe('shared');
    expect(mineOf('김영수(국어)', who)).toBeUndefined();
    expect(myDutiesView(days, kor).map((d) => `${d.date} ${d.slot} ${d.shared ? 'shared' : 'mine'}`)).toEqual(['2026-12-10 감독 1 shared', '2026-12-11 감독 1 mine']);
    expect(myDutiesView(days, who).map((d) => `${d.date} ${d.slot}`)).toEqual(['2026-12-10 감독 1']);
    // 같은 이름이 없으면 예전 dutiesOf와 같다
    const park = resolveMyName({ displayName: '박철수', mail: 'p@x' }, ['박철수']);
    expect(myDutiesView(days, park).map((d) => d.date)).toEqual(dutiesOf(days, '박철수').map((d) => d.date));
    // 3회차 D1: 사람 수와 상관없이 '같은 이름 선생님 모두에게'
    expect(HOMONYM_SHARED_MSG).toBe('같은 이름 선생님이 있어 모두에게 보입니다(괄호로 과목을 적어 주세요).');
  });
  it('시간표: 괄호까지 같은 줄이 없고 기본 이름 줄만 있으면 그 줄을 shared로', () => {
    const grid: IScheduleGrid = { sheet: 't', title: 't', kind: 'teacher', periods: 7, rows: [{ name: '김영수', slots: [] }, { name: '박철수', slots: [] }] };
    expect(myRowView(grid, kor)).toMatchObject({ row: { name: '김영수' }, shared: true });
    expect(myRowView(grid, who)).toMatchObject({ row: { name: '김영수' }, shared: true });
    const g2: IScheduleGrid = { ...grid, rows: [{ name: '김영수(국어)', slots: [] }, { name: '김영수', slots: [] }] };
    expect(myRowView(g2, kor)).toMatchObject({ row: { name: '김영수(국어)' }, shared: false });
  });
});

describe('1회차 X팀 핵심 원칙: 알림은 두 분 모두에게 + 끝에 한 줄(C2)', () => {
  const hr = [{ teacherName: '김영수(국어)', teacherEmail: 'kor@x' }];
  const links = [{ name: '김영수(수학)', email: 'math@x' }];
  it('sharedEmails: 기본 이름만 적힌 칸의 괄호 이름들 중 계정을 아는 분 모두', () => {
    expect(sharedEmails('김영수', ['김영수'], ['김영수(국어)', '김영수(수학)', '김영수(과학)'], hr, links)).toEqual({
      emails: ['kor@x', 'math@x'],
      names: ['김영수(국어)', '김영수(수학)'],
      missing: ['김영수(과학)']
    });
    expect(sharedEmails('김영수(국어)', ['김영수'], ['김영수(국어)'], hr, links).emails).toEqual([]);
    expect(sharedEmails('박철수', ['김영수'], ['박철수'], hr, links).emails).toEqual([]);
  });
  it('당번 예약 알림: 두 분 모두에게, 메시지 끝에 안내 한 줄, 확인창용 칸 수', () => {
    const plan = planDutyReminders({
      kind: DUTY_KINDS[0],
      days: [{ date: '2026-12-21', entries: [{ slot: '감독 1', name: '김영수', emails: ['kor@x', 'math@x'] }, { slot: '감독 2', name: '박철수', email: 'p@x' }] }],
      befores: [1, 2],
      cc: [],
      today: '2026-12-01',
      sender: '담당',
      html: (e) => `<p>${e.name}</p>`,
      ccHtml: () => ''
    });
    expect(plan.shared).toBe(1);
    expect(plan.missing).toEqual([]);
    // 2회차: 끝 문구는 사람 수에 맞게
    const note = homonymSentNote(2);
    expect(note).toBe('(같은 이름 선생님 2분께 함께 보냈습니다)');
    const both = plan.items.filter((x) => x.Message.indexOf(note) >= 0);
    expect(both.map((x) => x.ToEmail).sort()).toEqual(['kor@x', 'kor@x', 'math@x', 'math@x']);
    expect(plan.items.find((x) => x.ToEmail === 'p@x')!.Message.indexOf('같은 이름')).toBe(-1);
  });
  it('수업 변경: 기본 이름 안내를 괄호 이름별로 나누고(있으면 합침) 안내·당일 알림 끝에 한 줄', () => {
    const list: INotice[] = [
      { name: '김영수', roles: ['changed'], byDate: { '2026-12-21': ['2교시 1반'] }, classes: { '2026-12-21': [101] } },
      { name: '김영수(국어)', roles: ['original'], byDate: { '2026-12-22': ['3교시'] }, classes: {} }
    ];
    const out = splitSharedNotice(list, list[0], ['김영수(국어)', '김영수(수학)']);
    expect(out.map((n) => n.name)).toEqual(['김영수(국어)', '김영수(수학)']);
    expect(out[0]).toMatchObject({ shared: true, roles: ['original', 'changed'], byDate: { '2026-12-22': ['3교시'], '2026-12-21': ['2교시 1반'] } });
    expect(noticeHtml(out[1], '', '', '앱').indexOf(HOMONYM_SENT_BOTH)).toBeGreaterThan(0);
    expect(reminderHtml(out[1], '2026-12-21', '담당').indexOf(HOMONYM_SENT_BOTH)).toBeGreaterThan(0);
    expect(noticeHtml(list[1], '', '', '앱').indexOf('같은 이름')).toBe(-1);
  });
});

describe('1회차 X팀 핵심 원칙: 권한은 엄격하게(I1·C3·I6)', () => {
  const rows: IHomeroom[] = [
    { grade: 2, cls: 1, teacherName: '김영수(국어)' },
    { grade: 2, cls: 2, teacherName: '김영수(수학)' },
    { grade: 2, cls: 3, teacherName: '홍길동(담임)' }
  ];
  const meK = { displayName: '김영수', mail: 'kor@x', userPrincipalName: 'kor@x' };
  it('두 김영수가 이메일 없이 적혀 있고 내가 누구인지 모르면 이름 줄은 내 반이 아니다(+ 안내할 반)', () => {
    const w = resolveMyName(meK, [], rows);
    expect(w.unknown).toBe(true);
    expect(myClasses(rows, meK, undefined, w)).toEqual([]);
    expect(homonymDeniedClasses(rows, w).map((h) => h.cls)).toEqual([1, 2]);
    // 기본값(who 없이)도 같은 규칙
    expect(myClasses(rows, meK)).toEqual([]);
  });
  it('연결표로 정해지면 내 괄호 이름 반만, 이메일 줄이 먼저', () => {
    const links = [{ name: '김영수(수학)', email: 'kor@x' }];
    const w = resolveMyName(meK, [], rows, links);
    expect(myClasses(rows, meK, undefined, w).map((h) => h.cls)).toEqual([2]);
    const withMail: IHomeroom[] = [{ grade: 1, cls: 9, teacherName: '김영수', teacherEmail: 'KOR@x' }, ...rows];
    const w2 = resolveMyName(meK, [], withMail, links);
    expect(myClasses(withMail, meK, undefined, w2).map((h) => `${h.grade}-${h.cls}`)).toEqual(['1-9', '2-2']);
  });
  it('괄호 이름만 적힌 담임 줄(이메일 없음): 같은 이름이 둘 이상이면 확인됐을 때만, 한 분뿐이면 예전처럼 내 반(2회차 C2)', () => {
    const me = { displayName: '홍길동', mail: 'h@x' };
    // 같은 이름이 어디에도 없으면 이름으로 인정
    expect(myClasses(rows, me).map((h) => h.cls)).toEqual([3]);
    expect(homonymDeniedClasses(rows, resolveMyName(me, [], rows)).map((h) => h.cls)).toEqual([]);
    // 학교 계정 목록에 홍길동이 둘이면 확인 전까지 열지 않고 안내
    const two = resolveMyName(me, [], rows, [], [], { accounts: [{ name: '홍길동', email: 'h@x' }, { name: '홍길동', email: 'h2@x' }] });
    expect(two.homonyms).toContain('홍길동');
    expect(myClasses(rows, me, undefined, two).map((h) => h.cls)).toEqual([]);
    expect(homonymDeniedClasses(rows, two).map((h) => h.cls)).toEqual([3]);
    // 내 확인된 괄호 이름이 다르면 다른 분(3회차 C5: 표시 이름의 괄호는 명단에 있는 괄호일 때만 확인된 이름)
    expect(isMeStrict('홍길동(담임)', resolveMyName({ displayName: '홍길동(영어)', mail: 'h@x' }, ['홍길동(영어)'], rows))).toBe(false);
    expect(isMeStrict('홍길동(담임)', resolveMyName({ displayName: '홍길동(영어)', mail: 'h@x' }, [], rows))).toBe(true);
    // 연결표·계정 표시 이름의 괄호로 확인되면 내 반
    expect(myClasses(rows, me, undefined, resolveMyName(me, [], rows, [{ name: '홍길동(담임)', email: 'h@x' }])).map((h) => h.cls)).toEqual([3]);
    expect(myClasses(rows, { displayName: '홍길동(담임)', mail: 'h@x' }).map((h) => h.cls)).toEqual([3]);
    expect(isMeStrict('홍길동 영어', resolveMyName(me, []))).toBe(false);
  });
  it('담당자 판정: 이메일은 이메일로, 이름만이면 같은 이름 규칙(모르면 불허 + 안내)', () => {
    const cfg: IAppConfig = { ...DEFAULT_CONFIG, feedbackEmail: 'admin@x' };
    const base = { homerooms: [{ grade: 2, cls: 1, teacherName: '김영수(국어)', teacherEmail: 'kor@x' }, { grade: 2, cls: 2, teacherName: '김영수(수학)' }] as IHomeroom[], timetable: undefined };
    const meOf = (mail: string): { me: { id: string; displayName: string; mail: string; userPrincipalName: string } } => ({ me: { id: mail, displayName: '김영수', mail, userPrincipalName: mail } });
    const bare = { ...base, settings: { classChangeManagers: [{ name: '김영수' }], duty: { managers: { [DUTY_KINDS[0].key]: [{ name: '김영수' }] } } } };
    // 기본 이름만 적힌 담당자: 어느 김영수도 권한 없음 + 안내
    expect(isClassChangeManager(cfg, { ...bare, ...meOf('kor@x') }, '김영수')).toBe(false);
    expect(isDutyManager(cfg, { ...bare, ...meOf('kor@x') } as never, '김영수')).toBe(false);
    expect(dutyManagerDenied(cfg, { ...bare, ...meOf('kor@x') } as never, '김영수')).toBe(true);
    const paren = { ...base, settings: { classChangeManagers: [{ name: '김영수(국어)' }], duty: { managers: { [DUTY_KINDS[0].key]: [{ name: '김영수(국어)' }] } } } };
    expect(isClassChangeManager(cfg, { ...paren, ...meOf('kor@x') }, '김영수')).toBe(true);
    expect(isDutyManager(cfg, { ...paren, ...meOf('kor@x') } as never, '김영수')).toBe(true);
    // 누구인지 모르는 김영수(수학, 이메일 없음)는 불허
    expect(isClassChangeManager(cfg, { ...paren, ...meOf('math@x') }, '김영수')).toBe(false);
    expect(deniedByHomonym('김영수(국어)', resolveMyName({ displayName: '김영수', mail: 'math@x' }, [], base.homerooms))).toBe(true);
    // 이메일 항목은 이메일로
    const mail = { ...base, settings: { classChangeManagers: [{ name: '김영수', email: 'MATH@x' }] } };
    expect(isClassChangeManager(cfg, { ...mail, ...meOf('math@x') }, '김영수')).toBe(true);
    // 같은 이름이 없으면 예전 그대로(이름 비교)
    const plain = { homerooms: [] as IHomeroom[], settings: { classChangeManagers: [{ name: '박철수' }] } };
    expect(isClassChangeManager(cfg, { ...plain, me: { id: 'p', displayName: '박철수', mail: 'p@x', userPrincipalName: 'p@x' } }, '박철수')).toBe(true);
  });
});

describe('1회차 X팀: 당번 선생님 명단 괄호 이름(C1)·요청 겹침(C9)', () => {
  it('같은 이름 계정은 이메일로 괄호 이름(담임 명단 → 지금 시트 → 연결표), 모르면 기본 이름 + 안내', () => {
    const list = [
      { name: '김영수', email: 'kor@x' },
      { name: '김영수', email: 'math@x' },
      { name: '김영수', email: 'sci@x' },
      { name: '박철수', email: 'p@x' }
    ];
    const r = dutyPoolNames(list, {
      homerooms: [{ teacherName: '김영수(국어)', teacherEmail: 'KOR@x' }],
      sheet: [{ name: '김영수(수학)', email: 'math@x' }],
      links: []
    });
    expect(r.people.map((p) => `${p.name}/${p.email}`)).toEqual(['김영수/sci@x', '김영수(국어)/kor@x', '김영수(수학)/math@x', '박철수/p@x']);
    expect(r.unresolved).toEqual(['김영수(sci@x)']);
    // 같은 이름이 없으면 그대로
    expect(dutyPoolNames([{ name: '박철수', email: 'p@x' }]).people).toEqual([{ name: '박철수', email: 'p@x' }]);
    // 명단엔 한 분이어도 앱이 아는 같은 이름 묶음이면 괄호 이름으로
    expect(dutyPoolNames([{ name: '김영수', email: 'kor@x' }], { links: [{ name: '김영수(국어)', email: 'kor@x' }], homonyms: ['김영수'] }).people[0].name).toBe('김영수(국어)');
  });
  it('김영수(국어)·김영수(수학)의 같은 날 요청은 겹치지 않는다(같은 분이면 겹침)', () => {
    const req = (id: string, from: string): IDutyRequest => ({ id, kind: DUTY_KINDS[0].name, date: '2026-12-21', slot: '감독 1', from, to: '박철수', status: '대기' } as unknown as IDutyRequest);
    const a = req('a', '김영수(국어)');
    const b = { ...req('b', '김영수(수학)'), to: '이진' } as IDutyRequest;
    expect(overlappingRequests(a, [b])).toEqual([]);
    const c = { ...req('c', '김영수(국어)'), to: '이진' } as IDutyRequest;
    expect(overlappingRequests(a, [c]).map((x) => x.id)).toEqual(['c']);
  });
});

describe('1회차 X팀: 반 폴더 담임 비교는 괄호 뗀 이름(C 낮음)', () => {
  const hr: IHomeroom = { grade: 1, cls: 3, teacherName: '김영수(국어)' };
  it('명단에 괄호를 넣어도 폴더 103(김영수)는 같은 담임', () => {
    expect(folderTeacher('103(김영수(국어))')).toBe('김영수(국어)');
    expect(folderTeacher('103(김영수)')).toBe('김영수');
    expect(sameFolderTeacher('103(김영수)', hr)).toBe(true);
    expect(sameFolderTeacher('103(박옛날)', hr)).toBe(false);
    expect(pickClassFolder(['103(김영수)', '104(이진)'], hr, false)).toBe('103(김영수)');
    expect(rosterMismatches(['103(김영수)'], [hr])).toEqual([]);
    expect(rosterMismatches(['103(박옛날)'], [hr]).length).toBe(1);
  });
});

// ---------------------------------------------------------------- 1.62 검토 2회차 반영(X팀)
import { homonymMissingMsg, permissionWho, strictHomonyms } from './names';
import { managerWho } from './config';
import { sharedNote } from './classChange';
import { mergeExamTargets } from './examSend';
import { NOTIFY_HOMONYM_MSG, IClassResult, notifyTeachers } from './processor';
import { enrollChatHtml } from './enrollNotify';

describe('2회차 X팀 원칙 보강: 같은 이름 칸은 같은 이름 선생님 모두에게, 못 찾은 분은 결과에(C1)', () => {
  const hr = [{ teacherName: '김영수(국어)', teacherEmail: 'kor@x' }];
  const names = ['김영수(국어)', '김영수(수학)'];
  it('계정 목록을 못 읽었으면 아는 분께만 + 빠진 분(괄호 이름)', () => {
    expect(sharedEmails('김영수', ['김영수'], names, hr)).toEqual({ emails: ['kor@x'], names: ['김영수(국어)'], missing: ['김영수(수학)'] });
  });
  it('계정 목록을 읽었으면 같은 기본 이름의 선생님 계정 모두(괄호 없는 표시 이름도), 빠진 분 없음', () => {
    const accounts = [
      { name: '김영수', displayName: '김영수', email: 'kor@x' },
      { name: '김영수', displayName: '김영수', email: 'MATH@x' },
      { name: '박철수', displayName: '박철수', email: 'p@x' }
    ];
    expect(sharedEmails('김영수', ['김영수'], names, hr, [], [], accounts)).toEqual({ emails: ['kor@x', 'math@x'], names: ['김영수(국어)', '김영수'], missing: [] });
    // 3회차 C6: 계정 목록의 같은 기본 이름 계정을 모두 받는 분에 넣었으면 괄호 이름이 더 많아도 빠진 분으로 세지 않는다(한 분을 두 괄호로 적은 경우 등)
    expect(sharedEmails('김영수', ['김영수'], names.concat('김영수(과학)'), hr, [], [], accounts).missing).toEqual([]);
  });
  it('아무도 연결되지 않은 첫 과도기: 명단에 기본 이름 + 이메일로 적힌 줄도 받는 분(C6)', () => {
    const people = [{ name: '김영수', email: 'a@x' }, { name: '김영수', email: 'b@x' }];
    expect(sharedEmails('김영수', ['김영수'], names, [], [], people).emails).toEqual(['a@x', 'b@x']);
  });
  it('끝 문구는 사람 수에 맞게, 한 분께만 가면 붙이지 않음, 빠진 분은 결과 문구로', () => {
    expect(homonymSentNote(3)).toBe('(같은 이름 선생님 3분께 함께 보냈습니다)');
    expect(homonymSentNote(1)).toBe('');
    expect(homonymSentNote(1, 1)).toBe('(같은 이름 선생님 중 1분께는 계정을 찾지 못해 보내지 못했습니다)');
    expect(homonymSentNote(2, 1)).toBe('(같은 이름 선생님 2분께 함께 보냈습니다. 같은 이름 선생님 중 1분께는 계정을 찾지 못해 보내지 못했습니다)');
    expect(homonymMissingMsg(1)).toBe('같은 이름 선생님 중 1분께는 보내지 못했습니다(계정을 찾지 못함)');
    expect(homonymMissingMsg(0)).toBe('');
  });
  it('당번 예약 알림: 못 찾은 분은 결과의 빠진 분에 들어가고 문구는 사람 수대로', () => {
    const plan = planDutyReminders({
      kind: DUTY_KINDS[0],
      days: [{ date: '2026-12-21', entries: [{ slot: '감독 1', name: '김영수', emails: ['kor@x'], sharedMissing: ['김영수(수학)'] }] }],
      befores: [1],
      cc: [],
      today: '2026-12-01',
      sender: '담당',
      html: (e) => `<p>${e.name}</p>`,
      ccHtml: () => ''
    });
    expect(plan.items.map((x) => x.ToEmail)).toEqual(['kor@x']);
    expect(plan.missing).toEqual(['김영수(수학)']);
    expect(plan.items[0].Message).toContain('1분께는 계정을 찾지 못해');
    expect(plan.items[0].Message).not.toContain('두 분');
  });
  it('수업 변경: 계정을 못 찾은 괄호 이름은 받는 사람 표에 남고(지우지 않음), 계정이 정해진 분은 이메일로', () => {
    const base: INotice = { name: '김영수', roles: ['changed'], byDate: { '2026-12-21': ['2교시 1반'] }, classes: {} };
    const out = splitSharedNotice([base], base, [{ name: '김영수(국어)', email: 'kor@x' }, { name: '김영수(m@x)', email: 'm@x', greet: '김영수' }, '김영수(과학)'], { sent: 2, missing: 1 });
    expect(out.map((n) => [n.name, n.email || ''])).toEqual([
      ['김영수(과학)', ''],
      ['김영수(국어)', 'kor@x'],
      ['김영수(m@x)', 'm@x']
    ]);
    expect(noticeHtml(out[2], '{이름} 선생님께', '', '앱')).toContain('김영수 선생님께');
    expect(sharedNote(out[1])).toBe('(같은 이름 선생님 2분께 함께 보냈습니다. 같은 이름 선생님 중 1분께는 계정을 찾지 못해 보내지 못했습니다)');
  });
  it('수업 변경: 이미 있던 괄호 이름 안내에 합치면 문구가 그 사실을 말한다(중복 문구 정리)', () => {
    const own: INotice = { name: '김영수(국어)', roles: ['original'], byDate: { '2026-12-22': ['3교시'] }, classes: {} };
    const bare: INotice = { name: '김영수', roles: ['changed'], byDate: { '2026-12-21': ['2교시'] }, classes: {} };
    const out = splitSharedNotice([own, bare], bare, ['김영수(국어)', '김영수(수학)'], { sent: 2, missing: 0 });
    expect(sharedNote(out[0])).toBe('(같은 이름 선생님 칸(기본 이름만 적힌 칸)의 안내가 함께 들어 있습니다. 같은 이름 선생님 2분께 함께 보냈습니다)');
    expect(sharedNote(out[1])).toBe('(같은 이름 선생님 2분께 함께 보냈습니다)');
  });
  it('시험 감독: 같은 계정은 이메일로 하나(중복 발송·예약 제목 중복 없음), 감독 줄은 합침(I3)', () => {
    const t = (email: string): { email: string } => ({ email });
    const r = mergeExamTargets([
      { p: { name: '김영수', duties: [{ period: 1, text: '1교시 정감독' }] }, t: t('kor@x'), shared: { sent: 2, missing: 0 } },
      { p: { name: '김영수', duties: [{ period: 1, text: '1교시 정감독' }] }, t: t('math@x'), shared: { sent: 2, missing: 0 } },
      { p: { name: '김영수(국어)', duties: [{ period: 2, text: '2교시 부감독' }] }, t: t('KOR@x') },
      { p: { name: '이진', duties: [] } }
    ]);
    expect(r.map((x) => [x.p.name, x.t ? x.t.email : '', x.p.duties.length])).toEqual([
      ['김영수(국어)', 'kor@x', 2],
      ['김영수', 'math@x', 1],
      ['이진', '', 0]
    ]);
    expect(r[0].merged).toBe(true);
    // 확인창 '개인 채팅 N명' = 계정 수
    expect(r.filter((x) => !!x.t).length).toBe(2);
  });
});

describe('2회차 X팀: 권한 판정은 어느 근거로든 같은 이름이면 엄격(I1·C7·C2)', () => {
  const cfg: IAppConfig = { ...DEFAULT_CONFIG, feedbackEmail: 'admin@x' };
  const meOf = (mail: string): { id: string; displayName: string; mail: string; userPrincipalName: string } => ({ id: mail, displayName: '김영수', mail, userPrincipalName: mail });
  const bareMgr = { classChangeManagers: [{ name: '김영수' }], duty: { managers: { [DUTY_KINDS[0].key]: [{ name: '김영수' }] } } };
  it('같은 이름 근거 모으기: 연결표 이름·이메일 수·학교 계정 목록', () => {
    expect(strictHomonyms(['김영수(국어)'], [{ name: '김영수(수학)', email: 'm@x' }])).toEqual(['김영수']);
    expect(strictHomonyms(['김영수'], [], [], [], [{ name: '김영수', email: 'a@x' }, { name: '김영수', email: 'b@x' }])).toEqual(['김영수']);
    expect(strictHomonyms(['김영수'], [], [], [{ name: '김영수', email: 'a@x' }, { name: '김영수', email: 'A@x' }])).toEqual([]);
  });
  it('당번표에만 같은 이름이 있으면(괄호는 당번표) 이름만 적힌 담당자는 두 분 모두 불허 + 안내', () => {
    const data = { homerooms: [] as IHomeroom[], timetable: undefined, settings: bareMgr, me: meOf('kor@x') };
    const w = managerWho(data as never, { names: ['김영수(국어)', '김영수(수학)'] });
    expect(isDutyManager(cfg, data as never, '김영수', undefined, w)).toBe(false);
    expect(dutyManagerDenied(cfg, data as never, '김영수', w)).toBe(true);
    // 당번 선생님 시트 이메일로 내가 정해지면 괄호 이름 담당자는 허용
    const paren = { ...data, settings: { duty: { managers: { [DUTY_KINDS[0].key]: [{ name: '김영수(국어)' }] } } } };
    const w2 = managerWho(paren as never, { names: ['김영수(국어)', '김영수(수학)'], people: [{ name: '김영수(국어)', email: 'kor@x' }] });
    expect(isDutyManager(cfg, paren as never, '김영수', undefined, w2)).toBe(true);
  });
  it('연결표만 있고 파일은 모두 기본 이름: 이름만 적힌 담당자는 불허(D 시나리오)', () => {
    const data = {
      homerooms: [] as IHomeroom[],
      timetable: undefined,
      settings: { ...bareMgr, homonyms: [{ name: '김영수(국어)', email: 'kor@x' }, { name: '김영수(수학)', email: 'math@x' }] },
      me: meOf('kor@x')
    };
    expect(isClassChangeManager(cfg, data as never, '김영수')).toBe(false);
    expect(isDutyManager(cfg, data as never, '김영수')).toBe(false);
    // 학교 계정 목록에 같은 표시 이름이 둘 이상이어도 불허
    const plain = { homerooms: [] as IHomeroom[], timetable: undefined, settings: bareMgr, me: meOf('kor@x') };
    const accounts = [{ name: '김영수', email: 'kor@x' }, { name: '김영수', email: 'math@x' }];
    expect(isClassChangeManager(cfg, plain as never, '김영수', managerWho(plain as never, { accounts }))).toBe(false);
    // 같은 이름 근거가 없으면 예전 그대로
    expect(isClassChangeManager(cfg, plain as never, '김영수', managerWho(plain as never, { accounts: accounts.slice(0, 1) }))).toBe(true);
  });
  it('담임 명단에 한 분만 괄호로 적히고 이메일이 없으면: 같은 이름이 둘 이상일 때는 그 괄호 이름으로 확인된 분에게만 반이 열린다(C2)', () => {
    const rows: IHomeroom[] = [{ grade: 1, cls: 3, teacherName: '김영수(국어)' }];
    const tt = { courses: [{ teacher: '김영수' }] } as never;
    const links = [{ name: '김영수(수학)', email: 'math@x' }];
    const mathWho = permissionWho({ homerooms: rows, timetable: tt, settings: { homonyms: links } as never, me: meOf('math@x') });
    expect(myClasses(rows, meOf('math@x'), undefined, mathWho)).toEqual([]);
    // 같은 이름 근거가 하나도 없으면(연결표·계정 목록에 다른 김영수 없음) 예전처럼 이름으로 열린다
    const soloWho = permissionWho({ homerooms: rows, timetable: tt, settings: {} as never, me: meOf('x@x') });
    expect(myClasses(rows, meOf('x@x'), undefined, soloWho).map((h) => h.cls)).toEqual([3]);
    // 학교 계정 목록에 김영수가 둘이면 확인 전까지 열지 않고 안내
    const accounts = [{ name: '김영수', email: 'x@x' }, { name: '김영수', email: 'y@x' }];
    const noneWho = permissionWho({ homerooms: rows, timetable: tt, settings: {} as never, me: meOf('x@x') }, { accounts });
    expect(myClasses(rows, meOf('x@x'), undefined, noneWho)).toEqual([]);
    expect(homonymDeniedClasses(rows, noneWho).map((h) => h.cls)).toEqual([3]);
    // 국어 선생님이 연결표로 확인되면 열린다
    const korWho = permissionWho({ homerooms: rows, timetable: tt, settings: { homonyms: [{ name: '김영수(국어)', email: 'kor@x' }] } as never, me: meOf('kor@x') });
    expect(myClasses(rows, meOf('kor@x'), undefined, korWho).map((h) => h.cls)).toEqual([3]);
  });
});

describe('2회차 X팀: 학적 알림·보고서 올리기 알림·이름 칸 나누기(C5·I2·I4·C 낮음)', () => {
  const ent = (id: string): IEnrollEntry => ({ kind: '전출', id, name: '갑', birth: '', from: '', to: '', outDate: '2026-12-01', inDate: '', reason: '', neis: '', teacher: '' }) as IEnrollEntry;
  const course = (teacher: string): object => ({ key: teacher, grade: 2, block: 'B', section: 1, subject: '화작', short: '화작', teacher, room: '', course: '', remark: '', students: [] });
  it('학적 알림: 연결표 이름은 같은 이름 묶음을 만들지 않는다(C5)', () => {
    const hrs = [{ grade: 2, cls: 3, teacherName: '김영수(국어)', teacherEmail: 'kor@x' }] as never;
    const tt = { byId: { '20301': { id: '20301', courses: [course('김영수')] } } } as never;
    const r = enrollRecipients([ent('20301')], hrs, tt, [{ name: '김영수(수학)', email: 'old@x' }]);
    expect(r.every((x) => !x.unknown)).toBe(true);
  });
  it('학적 알림: 기본 이름만 적힌 교과 선생님은 같은 이름 선생님 모두에게 + 끝 문구, 못 찾은 분은 모름 줄(I2)', () => {
    const hrs = [{ grade: 1, cls: 1, teacherName: '박철수', teacherEmail: 'p@x' }] as never;
    const tt = { byId: { '20301': { id: '20301', courses: [course('김영수')] } }, courses: [course('김영수(국어)'), course('김영수(수학)'), course('김영수(과학)')] } as never;
    const r = enrollRecipients([ent('20301')], hrs, tt, [{ name: '김영수(국어)', email: 'kor@x' }, { name: '김영수(수학)', email: 'math@x' }]);
    expect(r.map((x) => [x.name, x.email || '', !!x.unknown])).toEqual([
      ['김영수(과학)', '', true],
      ['김영수(국어)', 'kor@x', false],
      ['김영수(수학)', 'math@x', false]
    ]);
    expect(enrollChatHtml(r[1], { appName: '앱', byName: '담당' })).toContain('같은 이름 선생님 2분께 함께 보냈습니다');
  });
  it('이름 칸 나누기: 괄호 앞 낱말이 여럿(3글자 이상)이면 나누고, 괄호 없는 여러 낱말은 낱말마다만', () => {
    expect(splitNameCell('김영수 박철수(수학)')).toEqual(['김영수', '박철수(수학)']);
    expect(splitNameCell('김영연 박철수')).toEqual(['김영연', '박철수']);
    expect(splitNameCell('김영수 (국어)')).toEqual(['김영수(국어)']);
  });
  it('보고서 올리기 담임 알림: 내 반(두 반 담임)은 보내지 않고, 이메일 없는 괄호 줄은 연결표로, 같은 이름이라 모르면 보내지 않음(I4·C 낮음)', async () => {
    const found: string[] = [];
    const sent: string[] = [];
    const graph = {
      findUser: async (email?: string, name?: string) => {
        found.push(`${email || ''}|${name || ''}`);
        return email || name ? { id: email || name || '', displayName: name || '' } : undefined;
      },
      sendOneOnOne: async (_me: string, other: string) => {
        sent.push(other);
      }
    };
    const homerooms: IHomeroom[] = [
      { grade: 1, cls: 1, teacherName: '김영수', teacherEmail: 'me@x' },
      { grade: 1, cls: 2, teacherName: '김영수' },
      { grade: 1, cls: 3, teacherName: '이진(국어)' },
      { grade: 1, cls: 4, teacherName: '박철수' }
    ];
    const res = (cls: number): IClassResult => ({ grade: 1, cls, uploaded: 1, students: ['a'], notified: false, errors: [] });
    const results = [res(1), res(2), res(3), res(4)];
    await notifyTeachers(
      {
        graph: graph as never,
        homerooms,
        me: { id: 'me', displayName: '김영수', mail: 'me@x', userPrincipalName: 'me@x' },
        onLog: () => undefined,
        myClasses: [{ grade: 1, cls: 1 }, { grade: 1, cls: 2 }],
        homonyms: ['박철수'],
        links: [{ name: '이진(국어)', email: 'jin@x' }]
      },
      [{ activity: '독서', results }]
    );
    expect(results.map((r) => r.notified)).toEqual(['self', 'self', true, false]);
    expect(found).toEqual(['jin@x|']);
    expect(sent).toEqual(['jin@x']);
    expect(results[3].errors[0]).toContain(NOTIFY_HOMONYM_MSG);
  });
});

// ---------------------------------------------------------------- 1.62 검토 3회차 반영(동작 테스트)
import {
  ACCOUNTS_FAILED_MSG,
  ACCOUNTS_LOADING,
  ACCOUNTS_LOADING_MSG,
  HOMONYM_FIX_HOMEROOM,
  accountsReady,
  adminHomonymGroups,
  denyMessage,
  goneLinks,
  managerDenyMsg,
  missingLabel,
  permissionCheck,
  waitsForAccounts
} from './names';
import { IAppData, classChangeManagerPending } from './config';
import { cardHomonym, homeAccess, homeHomonymLines, homeroomNotes } from './access';
import { poolSyncAllowed } from './dutyPoolSync';
import { homeroomLabeler } from './classChange';
import { examTargets } from './examSend';
import { enrollSendConfirm } from './enrollNotify';

describe('3회차: 학교 계정 목록을 모든 권한 판정에 같게(I1·I2·C1·C2)', () => {
  const cfg: IAppConfig = { ...DEFAULT_CONFIG, feedbackEmail: 'admin@x' };
  const kor = { id: 'kor', displayName: '김영수', mail: 'kor@x', userPrincipalName: 'kor@x' };
  const math = { id: 'math', displayName: '김영수', mail: 'math@x', userPrincipalName: 'math@x' };
  const acct = (...m: string[]): { id: string; name: string; displayName: string; email: string }[] => m.map((e) => ({ id: e, name: '김영수', displayName: '김영수', email: `${e}@x` }));
  const rows: IHomeroom[] = [{ grade: 1, cls: 3, teacherName: '김영수(국어)' }];
  const tt = { courses: [{ teacher: '김영수' }] } as never;
  const appData = (me: typeof kor, settings: object = {}, homerooms: IHomeroom[] = rows): IAppData =>
    ({ driveId: '', rosterDriveId: '', homerooms, students: [], me, timetable: tt, settings, settingsLoc: {} }) as unknown as IAppData;
  const cls = (me: typeof kor, school: Parameters<typeof permissionWho>[1], settings: object = {}, homerooms: IHomeroom[] = rows): number[] =>
    myClasses(homerooms, me, undefined, permissionWho({ homerooms, timetable: tt, settings: settings as never, me }, school)).map((h) => h.cls);

  it('C1: 이메일 없는 괄호 담임 줄 — 계정 목록에 같은 기본 이름이 둘이면 두 분 모두 닫고 안내(연결 전)', () => {
    const school = { school: accountsReady(acct('kor', 'math')) };
    expect(cls(math, school)).toEqual([]);
    expect(cls(kor, school)).toEqual([]);
    const w = permissionWho({ homerooms: rows, timetable: tt, settings: {} as never, me: math }, school);
    const n = homeroomNotes(rows, w, []);
    expect(n.denied.map((h) => h.cls)).toEqual([3]);
    expect(n.notes[0]).toContain(HOMONYM_FIX_HOMEROOM);
  });
  it('C1: 관리자가 김영수(국어)를 kor에 연결하면 kor에게만 열리고 math에게는 안내 없이 닫힘(계정 목록 읽기 실패여도)', () => {
    const links = { homonyms: [{ name: '김영수(국어)', email: 'kor@x' }] };
    for (const school of [{ school: accountsReady(acct('kor', 'math')) }, { school: accountsReady(undefined) }]) {
      expect(cls(kor, school, links)).toEqual([3]);
      expect(cls(math, school, links)).toEqual([]);
      const w = permissionWho({ homerooms: rows, timetable: tt, settings: links as never, me: math }, school);
      expect(permissionCheck('김영수(국어)', w).why).toBe('other');
      expect(deniedByHomonym('김영수(국어)', w)).toBe(false);
    }
  });
  it('C1: 다른 반 줄에 math 이메일이 있어도 계정 목록이 둘이면 1-3은 math의 반이 아님', () => {
    const hrs: IHomeroom[] = rows.concat({ grade: 2, cls: 4, teacherName: '김영수', teacherEmail: 'math@x' });
    expect(cls(math, { school: accountsReady(acct('kor', 'math')) }, {}, hrs)).toEqual([4]);
  });
  it('C1: 계정 목록에 같은 기본 이름이 나 하나뿐이면 예전처럼 내 반', () => {
    expect(cls(kor, { school: accountsReady(acct('kor')) })).toEqual([3]);
    // 내가 목록에 없고 다른 김영수 한 분만 있으면 '나 하나뿐'이 아니다
    expect(cls(kor, { school: accountsReady(acct('math')) })).toEqual([]);
  });
  it('읽는 중에는 이메일 없는 괄호 담임 줄·이름만 적힌 담당자를 열지 않고 확인 중(열렸다 닫히지 않게)', () => {
    const w = permissionWho({ homerooms: rows, timetable: tt, settings: {} as never, me: kor }, { school: ACCOUNTS_LOADING });
    expect(myClasses(rows, kor, undefined, w)).toEqual([]);
    expect(waitsForAccounts('김영수(국어)', w)).toBe(true);
    const n = homeroomNotes(rows, w, []);
    expect(n.pending.map((h) => h.cls)).toEqual([3]);
    expect(n.notes[0]).toBe(ACCOUNTS_LOADING_MSG);
    // 이메일로 정한 줄은 읽는 중에도 그대로
    const mailRows: IHomeroom[] = [{ grade: 1, cls: 5, teacherName: '김영수(국어)', teacherEmail: 'kor@x' }];
    expect(cls(kor, { school: ACCOUNTS_LOADING }, {}, mailRows)).toEqual([5]);
  });
  it('처음 화면 판정(homeAccess): 이름만 적힌 담당자는 읽는 중 확인 중 → 한 분뿐이면 열림 → 둘이면 닫고 안내', () => {
    const settings = { classChangeManagers: [{ name: '김영수' }], duty: { managers: { [DUTY_KINDS[0].key]: [{ name: '김영수' }] } } };
    const d = appData(kor, settings, []);
    const loading = homeAccess(cfg, d, '김영수', ACCOUNTS_LOADING);
    expect([loading.classChange, loading.duty, loading.pending.classChange, loading.pending.duty]).toEqual([false, false, true, true]);
    expect(classChangeManagerPending(cfg, d, '김영수', loading.who)).toBe(true);
    const solo = homeAccess(cfg, d, '김영수', accountsReady(acct('kor')));
    expect([solo.classChange, solo.duty, solo.pending.classChange]).toEqual([true, true, false]);
    const two = homeAccess(cfg, d, '김영수', accountsReady(acct('kor', 'math')));
    expect([two.classChange, two.duty]).toEqual([false, false]);
    expect(two.notes).toEqual([managerDenyMsg('지도 당번·수업 변경')]);
    // 하루 한 번 당번 시트 쓰기도 같은 판정
    expect(poolSyncAllowed(cfg, d, '김영수', ACCOUNTS_LOADING)).toBe(false);
    expect(poolSyncAllowed(cfg, d, '김영수', accountsReady(acct('kor')))).toBe(true);
    expect(poolSyncAllowed(cfg, d, '김영수', accountsReady(acct('kor', 'math')))).toBe(false);
  });
  it('읽기 실패: 앱이 아는 자료로만 판정 + 안내 한 줄, 그 이름이 연결표에서 다른 계정에 연결돼 있으면 이름만 적힌 담당자는 불허', () => {
    const settings = { classChangeManagers: [{ name: '김영수' }] };
    const failed = homeAccess(cfg, appData(kor, settings, []), '김영수', accountsReady(undefined));
    expect(failed.classChange).toBe(true);
    expect(failed.notes).toEqual([ACCOUNTS_FAILED_MSG]);
    const linked = homeAccess(cfg, appData(kor, { ...settings, homonyms: [{ name: '김영수(수학)', email: 'math@x' }] }, []), '김영수', accountsReady(undefined));
    expect(linked.classChange).toBe(false);
  });
  it('담당자 안내 문구: 마침표 뒤에 괄호를 붙이지 않고 문장으로(D 낮음)', () => {
    expect(managerDenyMsg('지도 당번')).toMatch(/^지도 당번 담당자 목록에 이름만 적혀 있어 누구인지 확인하지 못했습니다\. /);
    expect(managerDenyMsg('지도 당번')).not.toMatch(/\.\(/);
  });
});

describe('3회차: 계정 기준으로 세기·떠난 분 연결·괄호 다름(I3·C4·C5·C6·C7)', () => {
  const kor = { id: 'kor', displayName: '김영수', mail: 'kys@alias.x', userPrincipalName: 'kor@x' };
  it('I3: 담임 명단에 UPN, 계정 목록에 mail로 적혀도 한 분(같은 이름 아님, 이름만 적힌 항목 허용)', () => {
    const accounts = [{ id: 'kor', name: '김영수', displayName: '김영수', email: 'kys@alias.x', upn: 'kor@x' }];
    const hrs: IHomeroom[] = [{ grade: 1, cls: 1, teacherName: '김영수', teacherEmail: 'kor@x' }, { grade: 1, cls: 2, teacherName: '김영수' }];
    expect(strictHomonyms(['김영수'], [], hrs, [], accounts)).toEqual([]);
    const w = permissionWho({ homerooms: hrs, timetable: undefined, settings: {} as never, me: kor }, { school: accountsReady(accounts) });
    expect(w.homonyms).toEqual([]);
    expect(myClasses(hrs, kor, undefined, w).map((h) => h.cls)).toEqual([1, 2]);
    // 알림도 한 번만
    const sh = sharedEmails('김영수', ['김영수'], ['김영수(국어)', '김영수(수학)'], [{ teacherName: '김영수(국어)', teacherEmail: 'kor@x' }], [], [], accounts);
    expect(sh.emails).toEqual(['kor@x']);
  });
  it('C4: 연결표의 계정이 학교 계정 목록에 없으면(전출) 판정에서 무시 → 남은 분의 반이 다시 열림', () => {
    const hrs: IHomeroom[] = [{ grade: 1, cls: 3, teacherName: '김영수' }];
    const settings = { homonyms: [{ name: '김영수(국어)', email: 'kor@x' }, { name: '김영수(수학)', email: 'gone@x' }] } as never;
    const me = { id: 'kor', displayName: '김영수', mail: 'kor@x', userPrincipalName: 'kor@x' };
    const accounts = [{ id: 'kor', name: '김영수', email: 'kor@x' }];
    const ready = permissionWho({ homerooms: hrs, timetable: undefined, settings, me }, { school: accountsReady(accounts) });
    expect(myClasses(hrs, me, undefined, ready).map((h) => h.cls)).toEqual([3]);
    expect(goneLinks([{ name: '김영수(국어)', email: 'kor@x' }, { name: '김영수(수학)', email: 'gone@x' }], accounts).map((l) => l.name)).toEqual(['김영수(수학)']);
    // 목록을 못 읽었으면 알 수 없어 닫되, 안내는 실제 조치(예전 연결 지우기)
    const failed = permissionWho({ homerooms: hrs, timetable: undefined, settings, me }, { school: accountsReady(undefined) });
    expect(myClasses(hrs, me, undefined, failed)).toEqual([]);
    const c = permissionCheck('김영수', failed);
    expect(c.why).toBe('linkOnly');
    expect(denyMessage(c, '김영수', 'homeroom')).toContain('예전 연결');
    expect(homeroomNotes(hrs, failed, []).notes[0]).toContain('연결을 지워 달라고');
  });
  it('C5: 내 확인된 괄호 이름과 줄의 괄호가 다르면 닫되 두 이름을 보이는 안내', () => {
    const hrs: IHomeroom[] = [{ grade: 1, cls: 3, teacherName: '김영수(국)' }];
    const me = { id: 'kor', displayName: '김영수', mail: 'kor@x', userPrincipalName: 'kor@x' };
    const w = permissionWho({ homerooms: hrs, timetable: undefined, settings: { homonyms: [{ name: '김영수(국어)', email: 'kor@x' }] } as never, me }, { school: accountsReady(undefined) });
    expect(myClasses(hrs, me, undefined, w)).toEqual([]);
    const c = permissionCheck('김영수(국)', w);
    expect(c).toEqual({ ok: false, why: 'paren', mine: '김영수(국어)' });
    expect(deniedByHomonym('김영수(국)', w)).toBe(true);
    expect(denyMessage(c, '김영수(국)', 'homeroom')).toContain("'김영수(국)'와 내 계정에 연결된 '김영수(국어)'");
  });
  it('C6: 한 분을 두 괄호로 적었고 계정 목록을 읽었으면 못 보냈습니다가 붙지 않음', () => {
    const hr = [{ teacherName: '김영수(국)', teacherEmail: 'kor@x' }];
    const sh = sharedEmails('김영수', ['김영수'], ['김영수(국)', '김영수(국어)'], hr, [], [], [{ id: 'kor', name: '김영수', email: 'kor@x' }]);
    expect(sh).toEqual({ emails: ['kor@x'], names: ['김영수(국)'], missing: [] });
    expect(homonymSentNote(sh.emails.length, sh.missing.length)).toBe('');
  });
  it('C7: 학교 계정 목록에 없는 분(떠난 분) 계정으로는 보내지 않고 빠진 분으로', () => {
    const links = [{ name: '김영수(수학)', email: 'gone@x' }];
    const sh = sharedEmails('김영수', ['김영수'], ['김영수(국어)', '김영수(수학)'], [{ teacherName: '김영수(국어)', teacherEmail: 'kor@x' }], links, [], [{ id: 'kor', name: '김영수', email: 'kor@x' }]);
    expect(sh.emails).toEqual(['kor@x']);
    expect(sh.missing).toEqual(['김영수(수학)']);
  });
  it('I 낮음: 목록을 못 읽었고 일부만 찾았으면 이름을 추정하지 않고 수만(계정 못 찾은 같은 이름 선생님)', () => {
    const people = [{ name: '김영수', email: 'a@x' }];
    const sh = sharedEmails('김영수', ['김영수'], ['김영수(국어)', '김영수(수학)', '김영수(과학)'], [], [], people);
    expect(sh.emails).toEqual(['a@x']);
    expect(sh.missing).toEqual([missingLabel('김영수', 0, 2), missingLabel('김영수', 1, 2)]);
    expect(sh.missing.some((m) => /국어|수학|과학/.test(m))).toBe(false);
  });
});

describe('3회차: 관리 탭·학적 알림·수업 변경·시험 감독·처음 화면 안내(동작)', () => {
  it('관리 › 같은 이름 선생님: 괄호 이름이 하나뿐이어도 계정이 둘 이상이거나 이메일 없는 괄호 담임 줄이면 묶음으로', () => {
    expect(adminHomonymGroups(['김영수(국어)'], [])).toEqual([]);
    expect(adminHomonymGroups(['김영수(국어)'], [], [{ id: '1', name: '김영수', email: 'a@x' }, { id: '2', name: '김영수', email: 'b@x' }])).toEqual([
      { base: '김영수', names: ['김영수(국어)'], why: 'accounts', accounts: [{ name: '김영수', email: 'a@x' }, { name: '김영수', email: 'b@x' }] }
    ]);
    // 같은 계정(mail·UPN)은 한 분
    expect(adminHomonymGroups(['김영수(국어)'], [], [{ id: '1', name: '김영수', email: 'a@x', upn: 'b@x' }, { id: '1', name: '김영수', email: 'b@x' }])).toEqual([]);
    expect(adminHomonymGroups([], [{ teacherName: '이진(국어)' }])).toEqual([{ base: '이진', names: ['이진(국어)'], why: 'homeroom' }]);
    // 명단에 둘 이상이면 예전 묶음 그대로(why 없음)
    expect(adminHomonymGroups(['김영수(국어)', '김영수(수학)'])).toEqual([{ base: '김영수', names: ['김영수(국어)', '김영수(수학)'] }]);
  });
  it('학적 알림 확인창: 같은 이름 선생님께 함께 가는 줄이 있으면 N분 한 줄, 없으면 확인 없음(C3)', () => {
    const r = (name: string, email: string, shared?: { sent: number; missing: number }): never => ({ name, email, items: [], shared }) as never;
    expect(enrollSendConfirm([r('박철수', 'p@x')])).toBeUndefined();
    const q = enrollSendConfirm([r('김영수', 'a@x', { sent: 2, missing: 0 }), r('김영수', 'b@x', { sent: 2, missing: 0 }), r('박철수', 'p@x')])!;
    expect(q.split('\n')[0]).toBe('학적변동 안내를 3분께 1:1 채팅으로 보냅니다.');
    expect(q).toContain('• 같은 이름 선생님 2분께 함께 갑니다');
  });
  it('수업 변경: 두 김영수 모두 담임(이메일 다름)이면 담임 몫 이름표를 이메일로 따로(C3)', () => {
    const hrs = [
      { grade: 1, cls: 1, teacherName: '김영수', teacherEmail: 'KOR@x' },
      { grade: 1, cls: 2, teacherName: '김영수', teacherEmail: 'math@x' },
      { grade: 1, cls: 3, teacherName: '박철수', teacherEmail: 'p@x' },
      { grade: 1, cls: 4, teacherName: '이진' }
    ];
    const l = homeroomLabeler(hrs);
    expect([l.hrName(1, 1), l.hrName(1, 2), l.hrName(1, 3), l.hrName(1, 4), l.hrName(9, 9)]).toEqual(['김영수(kor@x)', '김영수(math@x)', '박철수', '이진', undefined]);
    expect(l.hrLabel['김영수(kor@x)']).toEqual({ email: 'kor@x', greet: '김영수' });
    expect(l.dupBases).toEqual(['김영수']);
  });
  it('시험 감독: 같은 이름 칸이 여러 교시에 있어도 못 보낸 분은 이름마다 한 번만 센다(I 낮음)', () => {
    const t = (email: string): { email: string } => ({ email });
    const people = [
      { name: '김영수', duties: [{ period: 1, text: '1교시 정감독' }] },
      { name: '김영수', duties: [{ period: 3, text: '3교시 부감독' }] },
      { name: '박철수', duties: [{ period: 2, text: '2교시' }] }
    ] as never[];
    const r = examTargets(
      people,
      (n) => (n === '박철수' ? t('p@x') : undefined),
      (n) => (n === '김영수' ? { emails: ['kor@x', 'math@x'], missing: ['김영수(과학)'] } : undefined),
      (m) => (m === 'kor@x' ? t('kor@x') : undefined)
    );
    // math@x는 계정은 알지만 선생님 명단에 없음 → 못 보내는 분. 과학 한 분 + math = 2(두 칸이라도 4가 아님)
    expect(r.lost).toBe(2);
    expect(r.nShared).toBe(2);
    expect(r.targets.map((x) => [x.p.name, x.t ? x.t.email : '', x.p.duties.length])).toEqual([
      ['김영수', 'kor@x', 2],
      ['박철수', 'p@x', 1]
    ]);
    expect(r.targets[0].shared).toEqual({ sent: 1, missing: 2 });
  });
  it('처음 화면 맨 위 안내: 카드가 같은 이름을 보이면 반드시, 권한 안내는 뒤에 한 번씩(C4 조건 통일)', () => {
    expect(cardHomonym(false, { st: 'ok', v: { shared: true, slots: [1] } }, { st: 'loading' })).toEqual({ unknown: false, shared: true });
    expect(cardHomonym(false, { st: 'ok', v: { shared: true, slots: [] } }, { st: 'ok', v: [{}] })).toEqual({ unknown: false, shared: false });
    expect(cardHomonym(false, { st: 'who' }, { st: 'ok', v: [{ shared: true }] })).toEqual({ unknown: true, shared: true });
    expect(cardHomonym(true, { st: 'who' }, { st: 'who' })).toEqual({ unknown: false, shared: false });
    const lines = homeHomonymLines({ meUnknown: false, card: { unknown: true, shared: true }, access: ['권한 안내'], meMsg: 'ME', sharedMsg: 'SH' });
    expect(lines).toEqual(['ME', 'SH', '권한 안내']);
    expect(homeHomonymLines({ meUnknown: false, card: { unknown: false, shared: false }, access: [], meMsg: 'ME', sharedMsg: 'SH' })).toEqual([]);
  });
  it('문구: 같은 이름 함께 보냄(사람 수 모를 때)은 같은 말을 겹치지 않는다(I 낮음)', () => {
    expect(HOMONYM_SENT_BOTH).toBe('(같은 이름 선생님이 있어 함께 보냈습니다)');
  });
});

// ---------------------------------------------------------------- 1.62 검토 4회차 반영(동작 테스트)
import { ACCOUNTS_FAILED_DENY_MSG, HOMONYM_FIX_HOMEROOM_MAIL, HOMONYM_FIX_MANAGER, IAccount } from './names';
import { ACCOUNTS_TIMEOUT_MS, localAccounts, readSchoolAccounts, tabAfterCheck } from './access';
import { enrollSharedShown } from './enrollNotify';

describe('4회차: 학교 계정 목록 읽기 연결(I1·I3·C4·I5)', () => {
  const list: IAccount[] = [{ id: 'kor', name: '김영수', email: 'kor@x' }];
  it('성공 → ready, 거부·빈 목록·undefined·던짐 → failed(loading으로 끝나지 않음)', async () => {
    expect(await readSchoolAccounts(() => Promise.resolve(list), 1000)).toEqual({ status: 'ready', list });
    expect((await readSchoolAccounts(() => Promise.reject(new Error('403')), 1000)).status).toBe('failed');
    expect((await readSchoolAccounts(() => Promise.resolve([]), 1000)).status).toBe('failed');
    expect((await readSchoolAccounts(() => Promise.resolve(undefined), 1000)).status).toBe('failed');
    expect(
      (
        await readSchoolAccounts(() => {
          throw new Error('x');
        }, 1000)
      ).status
    ).toBe('failed');
  });
  it('응답이 오지 않으면 시간 제한 뒤 failed(영영 확인 중 아님), 기본 제한은 20초', async () => {
    const never = (): Promise<IAccount[]> => new Promise<IAccount[]>(() => undefined);
    const r = await readSchoolAccounts(never, 10);
    expect(r).toEqual({ status: 'failed', list: [] });
    expect(ACCOUNTS_TIMEOUT_MS).toBe(20000);
    // 시간 안에 오면 그대로 ready
    const slow = (): Promise<IAccount[]> => new Promise<IAccount[]>((resolve) => setTimeout(() => resolve(list), 5));
    expect((await readSchoolAccounts(slow, 1000)).status).toBe('ready');
  });
  it('I5: 처음 화면 밖에서 화면이 직접 읽은 목록 — 읽는 중 loading, 실패 failed, 읽음 ready', () => {
    expect(localAccounts(undefined, false).status).toBe('loading');
    expect(localAccounts(undefined, true).status).toBe('failed');
    expect(localAccounts(list, false).status).toBe('ready');
    expect(localAccounts([], false).status).toBe('failed');
  });
});

describe('4회차: 읽기 실패 때 괄호 담임 줄·계정이 겹치는 이름(C1·C2·C6)', () => {
  const kor = { id: 'kor', displayName: '김영수', mail: 'kor@x', userPrincipalName: 'kor@x' };
  const math = { id: 'math', displayName: '김영수', mail: 'math@x', userPrincipalName: 'math@x' };
  const tt = { courses: [{ teacher: '김영수' }] } as never;
  const who = (me: typeof kor, homerooms: IHomeroom[], school: ReturnType<typeof accountsReady>, settings: object = {}): ReturnType<typeof permissionWho> =>
    permissionWho({ homerooms, timetable: tt, settings: settings as never, me }, { school });
  const failed = accountsReady(undefined);
  it('C1: 읽기 실패 + 이메일 없는 괄호 담임 줄(연결 없음) → 두 김영수 모두 닫힘, 안내는 다시 열기', () => {
    const rows: IHomeroom[] = [{ grade: 1, cls: 3, teacherName: '김영수(국어)' }];
    for (const me of [kor, math]) {
      const w = who(me, rows, failed);
      expect(myClasses(rows, me, undefined, w)).toEqual([]);
      const c = permissionCheck('김영수(국어)', w);
      expect(c).toEqual({ ok: false, why: 'failed' });
      expect(denyMessage(c, '김영수(국어)', 'homeroom')).toBe(ACCOUNTS_FAILED_DENY_MSG);
      expect(homeroomNotes(rows, w, []).notes).toEqual([`1학년 3반(김영수(국어)): ${ACCOUNTS_FAILED_DENY_MSG}`]);
    }
  });
  it('C1: 읽기 실패여도 내 계정으로 확인된 괄호 줄은 열림(연결표·표시 이름 괄호)', () => {
    const rows: IHomeroom[] = [{ grade: 1, cls: 3, teacherName: '김영수(국어)' }];
    const linked = { homonyms: [{ name: '김영수(국어)', email: 'kor@x' }] };
    expect(myClasses(rows, kor, undefined, who(kor, rows, failed, linked)).map((h) => h.cls)).toEqual([3]);
    const disp = { ...kor, displayName: '김영수(국어)' };
    expect(myClasses(rows, disp, undefined, who(disp, rows, failed)).map((h) => h.cls)).toEqual([3]);
  });
  it('C1: 읽기 실패여도 기본 이름 줄은 예전처럼 열림', () => {
    const rows: IHomeroom[] = [{ grade: 2, cls: 1, teacherName: '김영수' }];
    expect(myClasses(rows, kor, undefined, who(kor, rows, failed)).map((h) => h.cls)).toEqual([1]);
  });
  it('C6: 같은 이름 없는 학교의 홍길동(부장) 줄 — 읽었고 계정이 하나뿐이면 열리고 관리 탭에 나오지 않음', () => {
    const hong = { id: 'h', displayName: '홍길동', mail: 'hong@x', userPrincipalName: 'hong@x' };
    const rows: IHomeroom[] = [{ grade: 1, cls: 1, teacherName: '홍길동(부장)' }];
    const one: IAccount[] = [{ id: 'h', name: '홍길동', email: 'hong@x' }];
    expect(myClasses(rows, hong, undefined, who(hong, rows, accountsReady(one))).map((h) => h.cls)).toEqual([1]);
    expect(adminHomonymGroups([], rows, one)).toEqual([]);
    // 못 읽었을 때는 한 분뿐인지 몰라 연결할 수 있게 보인다
    expect(adminHomonymGroups([], rows)).toEqual([{ base: '홍길동', names: ['홍길동(부장)'], why: 'homeroom' }]);
  });
  it('C2: 계정이 겹치는 기본 이름 — 담임 줄·담당자는 닫히고 안내는 이메일 적기 하나', () => {
    const hong = { id: 'h1', displayName: '홍길동', mail: 'h1@x', userPrincipalName: 'h1@x' };
    const two: IAccount[] = [
      { id: 'h1', name: '홍길동', displayName: '홍길동', email: 'h1@x' },
      { id: 'h2', name: '홍길동', displayName: '홍길동', email: 'h2@x' }
    ];
    const rows: IHomeroom[] = [{ grade: 1, cls: 1, teacherName: '홍길동' }];
    const w = who(hong, rows, accountsReady(two));
    expect(myClasses(rows, hong, undefined, w)).toEqual([]);
    const c = permissionCheck('홍길동', w);
    expect(denyMessage(c, '홍길동', 'homeroom')).toBe(`같은 이름 선생님이 있어 누구의 반인지 확인하지 못했습니다. ${HOMONYM_FIX_HOMEROOM_MAIL}`);
    expect(HOMONYM_FIX_HOMEROOM_MAIL).toBe('담임 명단에 이메일을 적어 달라고 관리자에게 알려 주세요.');
    // 괄호 줄은 예전 안내(연결 또는 이메일)
    expect(denyMessage({ ok: false, why: 'homonym' }, '홍길동(부장)', 'homeroom')).toContain(HOMONYM_FIX_HOMEROOM);
    // 담당자: 안내 한 줄, 할 일 하나
    const cfg: IAppConfig = { ...DEFAULT_CONFIG, feedbackEmail: 'admin@x' };
    const settings = { classChangeManagers: [{ name: '홍길동' }], duty: { managers: { [DUTY_KINDS[0].key]: [{ name: '홍길동' }] } } };
    const d = { driveId: '', rosterDriveId: '', homerooms: [], students: [], me: hong, timetable: tt, settings, settingsLoc: {} } as unknown as IAppData;
    const a = homeAccess(cfg, d, '홍길동', accountsReady(two));
    expect([a.classChange, a.duty]).toEqual([false, false]);
    expect(a.notes).toEqual([managerDenyMsg('지도 당번·수업 변경')]);
    expect(a.notes[0]).toContain(HOMONYM_FIX_MANAGER);
    // 관리 탭: 괄호가 없어도 '계정이 겹치는 이름'으로, 계정 이메일과 함께
    const g = adminHomonymGroups(['홍길동'], [], two);
    expect(g).toEqual([{ base: '홍길동', names: [], why: 'bare', bare: true, accounts: [{ name: '홍길동', email: 'h1@x' }, { name: '홍길동', email: 'h2@x' }] }]);
    // 담당자 이름만 적힌 경우(명단에는 없음)도
    expect(adminHomonymGroups([], [], two, ['홍길동']).map((x) => x.why)).toEqual(['bare']);
    // 계정이 하나뿐이면 할 일 없음
    expect(adminHomonymGroups(['홍길동'], [], two.slice(0, 1))).toEqual([]);
    // 괄호 이름이 있는 묶음에 기본 이름 줄도 있으면 그 묶음에 bare 표시
    const mixed = adminHomonymGroups(['홍길동(국어)', '홍길동'], [], two);
    expect(mixed.map((x) => [x.why, x.bare])).toEqual([['accounts', true]]);
  });
});

describe('4회차: 처음 탭·학적 확인창·안내 한 번(I2·I4·D 낮음)', () => {
  it('I2: 확인이 끝나면 한 번, 사용자가 탭을 누르지 않았을 때만 처음 탭으로', () => {
    const base = { waited: true, pending: false, touched: false, tab: 'mine', first: 'requests' };
    expect(tabAfterCheck(base)).toBe('requests');
    expect(tabAfterCheck({ ...base, pending: true })).toBeUndefined();
    expect(tabAfterCheck({ ...base, touched: true })).toBeUndefined();
    expect(tabAfterCheck({ ...base, waited: false })).toBeUndefined();
    expect(tabAfterCheck({ ...base, first: 'mine' })).toBeUndefined();
  });
  it('I4: 한 분께만 가면 같은 이름 표시·확인창 없음, 사람(이메일) 기준으로 세기, 문구 짧게', () => {
    const r = (name: string, email: string, shared?: { sent: number; missing: number }): never => ({ name, email, items: [], shared }) as never;
    expect(enrollSharedShown(r('김영수', 'a@x', { sent: 1, missing: 1 }))).toBe(false);
    expect(enrollSharedShown(r('김영수', 'a@x', { sent: 2, missing: 0 }))).toBe(true);
    expect(enrollSendConfirm([r('김영수', 'a@x', { sent: 1, missing: 0 }), r('박철수', 'p@x')])).toBeUndefined();
    // 같은 분이 두 줄(담임·교과)로 잡혀도 한 분
    expect(enrollSendConfirm([r('김영수(국어)', 'a@x', { sent: 2, missing: 0 }), r('김영수', 'a@x', { sent: 2, missing: 0 })])).toBeUndefined();
    const q = enrollSendConfirm([r('김영수', 'a@x', { sent: 2, missing: 0 }), r('김영수', 'b@x', { sent: 2, missing: 0 })])!;
    expect(q).toBe('학적변동 안내를 2분께 1:1 채팅으로 보냅니다.\n• 같은 이름 선생님 2분께 함께 갑니다. 가르치지 않는 분은 끄고 보내 주세요.');
  });
  it('D 낮음: 담당자 판정 불가는 맨 위 안내 한 줄 + denied 표시(열 수 없다는 안내를 또 띄우지 않게)', () => {
    const cfg: IAppConfig = { ...DEFAULT_CONFIG, feedbackEmail: 'admin@x' };
    const me = { id: 'kor', displayName: '김영수', mail: 'kor@x', userPrincipalName: 'kor@x' };
    const settings = { duty: { managers: { [DUTY_KINDS[0].key]: [{ name: '김영수' }] } } };
    const d = { driveId: '', rosterDriveId: '', homerooms: [], students: [], me, timetable: undefined, settings, settingsLoc: {} } as unknown as IAppData;
    const two: IAccount[] = [
      { id: 'kor', name: '김영수', email: 'kor@x' },
      { id: 'math', name: '김영수', email: 'math@x' }
    ];
    const a = homeAccess(cfg, d, '김영수', accountsReady(two));
    expect(a.denied).toEqual({ classChange: false, duty: true });
    expect(a.notes).toEqual(['지도 당번 담당자 목록에 이름만 적혀 있어 누구인지 확인하지 못했습니다. 담당자에 이메일을 적어 달라고 관리자에게 알려 주세요.']);
    expect(homeAccess(cfg, d, '김영수', accountsReady(two.slice(0, 1))).denied).toEqual({ classChange: false, duty: false });
  });
});
